"""Run Harbor tasks with explicitly selected local Docker images.

    python harbor/ssb_docker.py [--gsheets]                      (preflight: Docker, images, network support)
    harbor run -e ssb_docker:SSBDockerEnvironment --ek image=NAME:TAG ...  (xlsx tasks; PYTHONPATH=harbor)
    ssb_gsheets:SSBSheetsDockerEnvironment                       (Google Sheets tasks, built on this class)

The agent uses the requested image. A separate verifier uses the task's base image. Harbor enforces the per-phase
network policies with an egress sidecar, which needs nftables' CONFIG_NFT_FIB_INET in the Docker host kernel.
On a host that lacks it, SSB_DOCKER_PUBLIC_NETWORK=1 permits testing oracle runs on the public network.
"""

from __future__ import annotations

import json
import os
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import override

from harbor.agents.factory import AgentFactory
from harbor.environments.capabilities import EnvironmentCapabilities
from harbor.environments.docker.docker import DockerEnvironment
from harbor.models.task.config import EnvironmentConfig, NetworkMode, NetworkPolicy
from harbor.models.trial.config import AgentConfig
from harbor.models.trial.paths import TrialPaths

PUBLIC_ENV = "SSB_DOCKER_PUBLIC_NETWORK"

# These upstream adapters run an installer during setup. Their project counterparts check the baked tools.
LOCAL_ADAPTERS = {
    "mini-swe-agent": "ssb_mini_swe_agent:SpreadsheetMiniSweAgent",
    "swe-agent": "ssb_swe_agent:SpreadsheetSweAgent",
    "claude-code": "ssb_claude_code:PreinstalledClaudeCode",
    "codex": "ssb_preinstalled:PreinstalledCodex",
}


class SSBDockerEnvironment(DockerEnvironment):
    """DockerEnvironment, with the open-network fallback above."""

    def __init__(self, *, session_id: str, task_env_config: EnvironmentConfig, trial_paths: TrialPaths,
                 image: str | None = None,
                 network_policy: NetworkPolicy | None = None,
                 phase_network_policies: Sequence[NetworkPolicy] = (), **kwargs):
        # Harbor gives the main environment the __env suffix, including for tasks start-env.
        # A separate verifier always uses the base image declared in the task, even for older generated tasks.
        self._ssb_agent_env = session_id.endswith("__env")
        self._ssb_base_image = task_env_config.docker_image
        self.selected_image = image if self._ssb_agent_env else self._ssb_base_image
        self.selected_image_id: str | None = None
        self.preinstalled_harnesses: dict[str, str] = {}
        self._ssb_public = os.environ.get(PUBLIC_ENV) == "1"
        if not self._ssb_public and not self._egress_control_kernel_support():
            raise RuntimeError(
                "this Docker host's kernel cannot enforce the tasks' network policies (nftables "
                f"CONFIG_NFT_FIB_INET). Use a supported kernel or E2B, or set {PUBLIC_ENV}=1 "
                "to run every phase on the open network (oracle runs and tests only; harbor/ssb_docker.py)")
        if self._ssb_public:
            public = NetworkPolicy(network_mode=NetworkMode.PUBLIC)
            network_policy, phase_network_policies = public, [public for _ in phase_network_policies]
            print(f"[ssb-docker] {PUBLIC_ENV}=1: no network policy is enforced; every phase runs on the open network",
                  file=sys.stderr)
        super().__init__(session_id=session_id, trial_paths=trial_paths,
                         task_env_config=task_env_config.model_copy(
                             update={"docker_image": self.selected_image or self._ssb_base_image}),
                         network_policy=network_policy, phase_network_policies=phase_network_policies, **kwargs)

    def _select_local_image(self, force_build: bool) -> None:
        if force_build:
            raise ValueError("Build the Docker image manually, then run with --ek image=NAME:TAG.")
        if self.selected_image_id:
            return
        if not isinstance(self.selected_image, str) or not self.selected_image:
            raise ValueError("Select a local Docker image with --ek image=NAME:TAG.")

        detail = _docker("image", "inspect", "--format", "{{.ID}} {{json .Config.Labels}}", "--", self.selected_image)
        if not detail:
            raise RuntimeError(f"Cannot inspect local Docker image {self.selected_image!r}. "
                               "Check docker info and docker image ls, and build the image before running.")
        image_id, raw_labels = detail.split(" ", 1)
        labels = json.loads(raw_labels) or {}
        if self.selected_image != self._ssb_base_image:
            if labels.get("org.spreadsheetbench.base") != self._ssb_base_image:
                raise ValueError(f"Image {self.selected_image!r} must be built from the task base "
                                 f"{self._ssb_base_image!r}.")
            if not _docker("image", "inspect", "--format", "{{.ID}}", "--", self._ssb_base_image):
                raise RuntimeError(f"Build the task's local verifier base image {self._ssb_base_image!r} first.")
        try:
            harnesses = json.loads(labels.get("org.spreadsheetbench.harnesses", "{}"))
            if not isinstance(harnesses, dict) or not all(isinstance(v, str) and v for v in harnesses.values()):
                raise ValueError("expected a mapping of harness names to versions")
        except (TypeError, ValueError) as exc:
            raise ValueError(f"Invalid org.spreadsheetbench.harnesses label on {self.selected_image!r}: {exc}") from exc
        self.preinstalled_harnesses = harnesses
        if self.selected_image == self._ssb_base_image and self.preinstalled_harnesses:
            raise ValueError(f"Restore the task base {self._ssb_base_image!r} and use a separate tag for harnesses.")
        if self._ssb_agent_env and self.trial_paths.lock_path.is_file():
            lock = json.loads(self.trial_paths.lock_path.read_text())
            for role in ("agent", "user_agent"):
                config = lock.get(role)
                if not config:
                    continue
                agent_class = AgentFactory.get_agent_class_from_config(
                    AgentConfig(name=config.get("name"), import_path=config.get("import_path")))
                if agent_class.__module__.startswith("harbor.agents.installed."):
                    name = agent_class.name()
                    adapter = LOCAL_ADAPTERS.get(name)
                    hint = f"Use -a {adapter}." if adapter else "Select a preinstalled project adapter."
                    raise ValueError(f"The Harbor {name} installer runs per trial. {hint}")
        # Pin the inspected image even if another build moves its tag before Compose runs.
        self.selected_image_id = image_id
        self._env_vars.prebuilt_image_name = image_id
        self.logger.info("Using local Docker image %s (%s)", self.selected_image, image_id)

    @override
    async def start(self, force_build: bool):
        self._select_local_image(force_build)
        return await super().start(force_build=False)

    @property
    @override
    def _docker_compose_paths(self) -> list[Path]:
        paths = super()._docker_compose_paths
        if self._use_prebuilt:
            # Apply the chosen main image after task-authored and CLI-supplied Compose overlays.
            paths.append(Path(__file__).with_name("local-image.compose.yaml"))
        return paths

    @override
    async def _run_docker_compose_command(self, command, *args, **kwargs):
        if command[0] == "up":
            command = ["up", "--no-build", "--pull", "never", *command[1:]]
        return await super()._run_docker_compose_command(command, *args, **kwargs)

    @property
    @override
    def capabilities(self) -> EnvironmentCapabilities:
        caps = super().capabilities
        if not getattr(self, "_ssb_public", False):
            return caps
        # Accept the tasks' policies (Harbor plans the phases from them) and enforce none.
        return caps.model_copy(update={k: True for k in EnvironmentCapabilities.model_fields
                                       if k.startswith("network_allowlist")
                                       or k in ("disable_internet", "dynamic_network_policy")})

    @override
    def validate_network_policy_support(self, network_policy: NetworkPolicy | None = None) -> None:
        if not getattr(self, "_ssb_public", False):
            super().validate_network_policy_support(network_policy)

    @override
    async def set_network_policy(self, network_policy: NetworkPolicy) -> None:
        if not self._ssb_public:
            await super().set_network_policy(network_policy)


# ---- Preflight: python harbor/ssb_docker.py [--gsheets] ---------------------------------------------------------------

IMAGES = {"xlsx": "spreadsheetbench-v2:pinned", "gsheets": "spreadsheetbench-v2-gsheets:pinned"}
TRIAL_CPUS, TRIAL_MEMORY_GB = 4, 8  # the limits in task.toml [environment] (harbor/make_tasks.py, gsheets_tasks.py)
TRIAL_USE_CPUS, TRIAL_USE_GB = 2, 3  # what a trial uses at most in practice (Debugging 10's verifier: ~3 GB)


def _docker(*args: str) -> str | None:
    import subprocess
    try:
        r = subprocess.run(["docker", *args], capture_output=True, text=True, timeout=30)
    except (OSError, subprocess.TimeoutExpired):
        return None
    return r.stdout.strip() if r.returncode == 0 else None


def preflight(target: str = "xlsx") -> int:
    """Check this machine can run the tasks on local Docker; print what is missing and how to fix it. 0 = ready."""
    problems: list[str] = []

    def line(ok: bool | None, what: str, fix: str = "") -> None:
        mark = {True: "ok  ", False: "FAIL", None: "note"}[ok]
        print(f"[{mark}] {what}" + (f"\n       -> {fix}" if fix else ""))
        if ok is False:
            problems.append(what)

    try:
        DockerEnvironment.preflight()
    except SystemExit as exc:
        line(False, str(exc), "install Docker (Linux: Docker Engine; macOS: Docker Desktop or colima; Windows: Docker "
                              "Desktop with WSL integration, or Docker Engine in the WSL distro) and start it")
        return 1
    daemon_os = DockerEnvironment._detect_daemon_os()
    line(daemon_os == "linux", f"Docker daemon is up, {daemon_os or 'unknown'} containers",
         "" if daemon_os == "linux" else "switch Docker to Linux containers")

    info = (_docker("info", "--format", "{{.NCPU}} {{.MemTotal}}") or "0 0").split()
    cpus, mem_gb = int(info[0]), int(info[1]) / 2**30
    n = max(1, min(cpus // TRIAL_USE_CPUS, int((mem_gb - 2) // TRIAL_USE_GB)))
    line(None, f"Docker has {cpus} CPUs and {mem_gb:.0f} GB: about -n {n} trials at once (a container is capped at "
               f"{TRIAL_CPUS} CPUs / {TRIAL_MEMORY_GB} GB and uses up to ~{TRIAL_USE_GB} GB)")
    if target == "gsheets":
        line(None, "Sheets tasks are lighter (2 CPUs / 4 GB caps); there the Sheets API's 60 reads per minute is the "
                   "limit: about -n 4")

    wanted = ["xlsx"] + (["gsheets"] if target == "gsheets" else [])
    for kind, image in IMAGES.items():
        arch = _docker("image", "inspect", "--format", "{{.Architecture}}", image)
        if arch is None:
            if kind in wanted:
                line(False, f"image {image} is not built",
                     "harbor/build_local_images.sh" + (" --xlsx" if target == "xlsx" else ""))
            else:
                line(None, f"image {image} is not built (only the Sheets tasks need it)")
            continue
        line(True, f"image {image} ({arch})")
        if arch != "amd64":
            line(None, f"{image} runs the {arch} LibreOffice; E2B and the published runs use amd64. For comparable "
                       "scores: harbor/build_local_images.sh --platform linux/amd64 (emulated, slower)")

    if DockerEnvironment._egress_control_kernel_support():
        line(True, "the kernel can enforce the tasks' network policies (allowlist for the agent, none for the verifier)")
    elif os.environ.get(PUBLIC_ENV) == "1":
        line(None, f"the kernel cannot enforce the network policies; {PUBLIC_ENV}=1 runs every phase on the open "
                   "network. Fine for oracle runs and tests, not for results you report")
    else:
        line(False, "the kernel cannot enforce the tasks' network policies (nftables CONFIG_NFT_FIB_INET; WSL 2's "
                    "stock kernel lacks it)",
             f"run on Linux or macOS, or use E2B; for oracle runs and tests only, export {PUBLIC_ENV}=1")

    print("ready" if not problems else f"{len(problems)} problem(s): fix them and run this again")
    return 1 if problems else 0


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Check this machine can run the tasks on local Docker.")
    parser.add_argument("--gsheets", action="store_true", help="also require the Sheets image")
    sys.exit(preflight("gsheets" if parser.parse_args().gsheets else "xlsx"))
