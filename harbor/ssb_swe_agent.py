"""This repo's SWE-agent fork (SWE-agent/) as a Harbor agent, run with the benchmark's own config.

    PYTHONPATH=harbor uv run --env-file .env harbor run -p tasks -a ssb_swe_agent:SpreadsheetSweAgent \\
        -m anthropic/claude-sonnet-5-5 --api-key-name ANTHROPIC_API_KEY --ak temperature=1

The config leaves SWE-agent's sampling defaults (temperature 0, top_p 1). Recent Claude models reject both: top_p is
left unset here (see run), the temperature is the caller's (``--ak temperature=1``; models that accept 0 keep the
benchmark's setting without it). ``--ak reasoning_effort=...`` and ``--ak completion_kwargs=...`` work as in Harbor's
agent.

Harbor's SWE-agent agent clones upstream SWE-agent and runs it in the task's sandbox (``--env.deployment.type=local``).
This subclass keeps its run command, kwargs (reasoning effort, completion kwargs, cost limits) and ATIF converter and
changes what differs for SpreadsheetBench (and the usage the parent misses, see populate_context_post_run):

- the local image includes this fork. On E2B the source is uploaded instead of cloned, and installed from its
  uv.lock with its Python (3.14, the image's). The sandbox reaches only the model APIs once the agent runs,
  so the harness is installed before the task starts,
  including LiteLLM's current price list (the native runs fetch it at run time; the bundled one has no price for
  recent models, so cost would read 0).
- the config is config/spreadsheet.yaml (call limit, tools view_xlsx and submit), unless SWEAGENT_CONFIG says otherwise.
- the prompt: a task's instruction.md is the config's instance template already rendered (harbor/make_tasks.py). It
  is parsed back into the runner's fields (instruction, spreadsheet_path, output_path, id = the dataset id), so
  SWE-agent renders the template once, from the same values as run_single.py's SpreadsheetProblemStatement.
- no repository: the workdir is not a git checkout, and the runner has none (the agent starts in /). Harbor's command
  always names a preexisting repo; it is pointed at / with its git reset turned off.
- the agent's shell inherits SWE-agent's environment, so the venv is not activated: ``python3`` there is the image's,
  with openpyxl 3.1.5 and pandas, as in the runner's Docker sandbox.
"""

from __future__ import annotations

import json
import re
import shutil
import tempfile
import uuid
from pathlib import Path
from typing import override

import yaml

from harbor.agents.installed.swe_agent import SWE_AGENT_REPO_PATH, SweAgent, convert_swe_agent_to_atif
from harbor.environments.base import BaseEnvironment
from harbor.models.agent.context import AgentContext
from ssb_preinstalled import ImageInstalledAgent

FORK = Path(__file__).resolve().parent.parent / "SWE-agent"
# Not needed to install or run the agent; build/ and the egg-info are left by local builds.
NOT_UPLOADED = (".venv", "trajectories", "assets", "docs", "tests", "__pycache__", ".git", "build", "*.egg-info")
VENV = "/opt/sweagent-venv"
CONFIGS = "/opt/sweagent-configs"
CONFIG = f"{SWE_AGENT_REPO_PATH}/config/spreadsheet.yaml"
INSTANCE_CONFIG = f"{CONFIGS}/instance.yaml"
MODEL_COSTS = f"{CONFIGS}/litellm_model_cost.json"


def parse_rendered(template: str, text: str) -> dict[str, str] | None:
    """Invert make_tasks.render: the placeholder values that turn ``template`` into ``text``, or None."""
    pattern, seen = "", set()
    for i, part in enumerate(re.split(r"{{(\w+)}}", template.strip())):
        if i % 2 == 0:
            pattern += re.escape(part)
        else:
            pattern += f"(?P={part})" if part in seen else f"(?P<{part}>.*?)"
            seen.add(part)
    match = re.fullmatch(pattern, text.strip(), re.DOTALL)
    return match.groupdict() if match else None


class SpreadsheetSweAgent(ImageInstalledAgent, SweAgent):
    """Harbor's SWE-agent agent on this repo's fork and its spreadsheet config (see the module docstring)."""

    @override
    def get_version_command(self) -> str:
        # Query the distribution without importing the agent (its __init__ logs on import).
        return f"{VENV}/bin/python -c 'from importlib.metadata import version; print(version(\"sweagent\"))'"

    @override
    def image_version_command(self) -> str:
        return f"command -v sweagent >/dev/null && test -r {CONFIG} && {self.get_version_command()}"

    @override
    def _get_env(self, key: str, *alternatives: str) -> str | None:
        value = super()._get_env(key, *alternatives)
        return value or (CONFIG if key == "SWEAGENT_CONFIG" else None)

    @override
    async def install_on_other_backends(self, environment: BaseEnvironment) -> None:
        await self.ensure_system_dependencies(environment, ("curl", "build_tools", "git", "tmux", "coreutils"))
        await self.exec_as_root(environment, command=f"rm -rf {SWE_AGENT_REPO_PATH} && mkdir -p {SWE_AGENT_REPO_PATH}")
        with tempfile.TemporaryDirectory(prefix="sweagent-src-") as staging:
            source = Path(staging) / "SWE-agent"
            shutil.copytree(FORK, source, ignore=shutil.ignore_patterns(*NOT_UPLOADED))
            await environment.upload_dir(source, SWE_AGENT_REPO_PATH)
        script = Path(__file__).with_name("install_swe_fork.sh")
        await environment.upload_file(script, "/tmp/ssb-install-swe-fork.sh")
        await self.exec_as_root(environment, command="bash /tmp/ssb-install-swe-fork.sh")

    @override
    def populate_context_post_run(self, context: AgentContext) -> None:
        """The parent reads usage from info.total_cost/input_tokens/output_tokens, which SWE-agent 1.x does not write
        (it keeps info.model_stats), so cost and tokens would read 0. Those are copied in before the ATIF conversion.
        The tokens are SWE-agent's own count: tokens_received counts message text only, not tool-call arguments, so
        under function calling it is near 0; the cost is LiteLLM's, from the API's usage, and is exact."""
        path = self._find_trajectory_file() or self.logs_dir / "swe-agent.trajectory.json"
        try:
            trajectory = json.loads(path.read_text())
        except Exception as e:
            self.logger.debug("No readable SWE-agent trajectory: %s", e)
            return
        info = trajectory.setdefault("info", {})
        stats = info.get("model_stats") or {}
        info.setdefault("model_name", self.model_name)
        info.setdefault("total_cost", stats.get("instance_cost"))
        info.setdefault("input_tokens", stats.get("tokens_sent"))
        info.setdefault("output_tokens", stats.get("tokens_received"))
        context.cost_usd = info["total_cost"] or 0.0
        context.n_input_tokens = info["input_tokens"] or 0
        context.n_output_tokens = info["output_tokens"] or 0
        atif = convert_swe_agent_to_atif(trajectory, session_id=str(uuid.uuid4()))
        (self.logs_dir / "trajectory.json").write_text(json.dumps(atif.to_json_dict(), indent=2) + "\n")

    @override
    def build_cli_flags(self) -> str:
        # Later --config files and repeated flags win: the instance's fields, no repository, the fetched price list.
        return " ".join([
            super().build_cli_flags(),
            f"--config={INSTANCE_CONFIG}",
            "--env.repo.repo_name=/",
            "--env.repo.reset=false",
            f"--agent.model.litellm_model_registry={MODEL_COSTS}",
        ]).strip()

    @override
    async def run(self, instruction: str, environment: BaseEnvironment, context: AgentContext) -> None:
        # The config the sandbox runs, read from its source here (a sandbox path under the repo maps to FORK).
        config_path = Path(str(self._get_env("SWEAGENT_CONFIG")).replace(SWE_AGENT_REPO_PATH, str(FORK), 1))
        config = (yaml.safe_load(config_path.read_text()) if config_path.is_file() else None) or {}
        agent = config.get("agent") or {}
        template = (agent.get("templates") or {}).get("instance_template")
        fields = parse_rendered(template, instruction) if template else None
        instance: dict = {"agent": {}}
        if fields and {"instruction", "spreadsheet_path", "output_path"} <= fields.keys():
            # As run_single.py's SpreadsheetProblemStatement: the template is rendered from these, and the problem
            # statement (the agent's $PROBLEM_STATEMENT) is the bare instruction.
            instance["problem_statement"] = {"extra_fields": fields}
            if task_id := re.fullmatch(r".*/(.+)_output\.xlsx", fields["output_path"]):
                instance["problem_statement"]["id"] = task_id.group(1)
            instruction = fields["instruction"]
        else:
            self.logger.warning("instruction is not the config's rendered instance template; passing it verbatim")
            instance["agent"]["templates"] = {"instance_template": "{{problem_statement}}"}
        if self.options.top_p is None and "top_p" not in (agent.get("model") or {}):
            # SWE-agent sends top_p=1.0 by default, which recent Claude models reject; unset, the API's own default
            # (also 1) applies. Harbor drops `--ak top_p=null`, hence here.
            instance["agent"]["model"] = {"top_p": None}
        await self._upload_config_text(
            environment,
            content=yaml.safe_dump(instance, sort_keys=False, allow_unicode=True),
            remote_path=INSTANCE_CONFIG,
            filename="instance.yaml",
        )
        await super().run(instruction, environment, context)
