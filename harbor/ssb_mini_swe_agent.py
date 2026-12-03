"""Harbor's built-in mini-swe-agent with the benchmark's spreadsheet prompt, 50 model calls, $30 and a 3-hour clock.

    PYTHONPATH=harbor uv run --env-file .env harbor run -p tasks \\
        -a ssb_mini_swe_agent:SpreadsheetMiniSweAgent -m anthropic/claude-opus-5-5 \\
        --api-key-name ANTHROPIC_API_KEY --ak reasoning_effort=xhigh

mini-swe-agent replaces SWE-agent 1.1.0 as the open harness. Local Docker reads its version from the user-selected
image. On E2B Harbor installs it with uv (pinned to VERSION by default). Both use the config
harbor/configs/mini-swe-agent-spreadsheet.yaml. Limits: 50 model calls
(SWE-agent's per_instance_call_limit in SWE-agent/config/spreadsheet.yaml), a cost limit of COST_LIMIT dollars per task
(set as Harbor's --cost-limit, which overrides the config file; --ak cost_limit=... changes
it), the task's 3-hour wall clock (mini stops itself at 2h55m to save its trajectory), 60 s per command.

A task's instruction.md is SWE-agent's instance template already rendered (harbor/make_tasks.py). It names SWE-agent's
tools (view_xlsx, submit), which mini-swe-agent does not have, so run() parses it back into its fields (instruction,
spreadsheet_path, output_path) and renders TEMPLATE below instead: the same task context with bash/python3 for
inspection and mini-swe-agent's submit command. A text that does not parse is passed through unchanged.
"""

from __future__ import annotations

from pathlib import Path
from typing import override

import yaml
from harbor.agents.installed.mini_swe_agent import MiniSweAgent
from harbor.environments.base import BaseEnvironment
from harbor.models.agent.context import AgentContext
from ssb_preinstalled import ImageInstalledAgent
from ssb_swe_agent import FORK, parse_rendered

VERSION = "2.4.6"
COST_LIMIT = "30"  # dollars per task
CONFIG = Path(__file__).resolve().parent / "configs" / "mini-swe-agent-spreadsheet.yaml"
SWE_CONFIG = FORK / "config" / "spreadsheet.yaml"

TEMPLATE = """<task_context>

## Important
- When completing spreadsheet tasks, strictly avoid altering any cells that already contain values unless explicitly instructed. Modify only the cells that are required for the task.
- You need to complete the instructions and ensure that the original formatting is preserved as much as possible.

## Tools
You have a bash shell. Every response must include exactly one bash tool call.
- Inspect `.xlsx` files with `python3` (openpyxl: sheet names, cell values, formulas, formats; pandas for tables).
- Edit them with a python3 script (openpyxl) or LibreOffice.
- When the output file is verified, finish by running `echo COMPLETE_TASK_AND_SUBMIT_FINAL_OUTPUT` on its own.

## Environment
You can complete the corresponding spreadsheet tasks using the following Python environment:
`Pandas`, `openpyxl`, `numpy` and `LibreOffice`
You can use these environments to manipulate the spreadsheet data.

## Recommended Workflow
1. **Inspect**: Use python3 with openpyxl to inspect the data, to understand the structure and contents of the spreadsheet.
   - List all sheets: `python3 -c "import openpyxl; print(openpyxl.load_workbook('{spreadsheet_path}').sheetnames)"`
   - View a sheet's cells (formulas as written): load the workbook with openpyxl and print the cells of a row range.
   - View computed values: load it with `data_only=True`.

2. **Plan**: Decide how to manipulate the data using `openpyxl` or `LibreOffice`.

3. **Implement**: Create a python script (e.g., `process_data.py`) that performs the edit.
   - You can write Python code directly with bash, e.g., cat > /tmp/script.py << 'EOF' ... EOF, which can then be used to verify syntax correctness.

4. **Execute**: Run the python script using `python3 /tmp/script.py`

5. **Verify**: Check the output file exists, ensure the answer is correct.
   - Do NOT combine verify and submit commands. Run them separately to ensure verification is complete before submission.
   - Ensure the existing structure, layout, and formatting of the model are preserved throughout the process.

6. **Submit**: When verification is successful, run `echo COMPLETE_TASK_AND_SUBMIT_FINAL_OUTPUT` and nothing else. After this command you cannot continue working on this task.

## Command Execution Rules
- Every action runs in a new subshell: directory or environment variable changes are not persistent; prefix a command with `cd /path && ...` when needed.
- A command that runs longer than 60 seconds is cancelled.

</task_context>

<instructions>

## Task instructions
You need to process a spreadsheet file based on specific instructions.
**Instruction:** {instruction}

## Input and Output
You are provided with an input spreadsheet file and you need to generate an output spreadsheet file based on the output_path.
**Input File:** {spreadsheet_path}
**Output Path:** {output_path}

</instructions>"""


class SpreadsheetMiniSweAgent(ImageInstalledAgent, MiniSweAgent):
    """mini-swe-agent with the spreadsheet prompt and limits (see the module docstring)."""

    remote_default_version = VERSION

    @override
    def image_version_command(self) -> str:
        return (
            "command -v mini-swe-agent >/dev/null && "
            "/opt/ssb-tools/mini-swe-agent/bin/python -c "
            "'from importlib.metadata import version; print(version(\"mini-swe-agent\"))'"
        )

    def __init__(self, *args, config_file: str | None = None, version: str | None = None, **kwargs):
        if kwargs.get("config") is None:
            config_file = config_file or str(CONFIG)
        if kwargs.get("cost_limit") is None:
            kwargs["cost_limit"] = COST_LIMIT
        super().__init__(*args, config_file=config_file, version=version, **kwargs)

    @override
    async def run(self, instruction: str, environment: BaseEnvironment, context: AgentContext) -> None:
        swe = yaml.safe_load(SWE_CONFIG.read_text())
        fields = parse_rendered(swe["agent"]["templates"]["instance_template"], instruction)
        if fields and {"instruction", "spreadsheet_path", "output_path"} <= fields.keys():
            instruction = TEMPLATE.format(**{k: fields[k] for k in ("instruction", "spreadsheet_path", "output_path")})
        else:
            self.logger.warning("instruction is not SWE-agent's rendered instance template; passing it verbatim")
        await super().run(instruction, environment, context)
