"""Harbor's Claude Code agent with a prompt written for Claude Code instead of SWE-agent.

    PYTHONPATH=harbor uv run --env-file .env harbor run -p tasks \\
        -e ssb_e2b:SSBE2BEnvironment -a ssb_claude_code:SpreadsheetClaudeCode -m anthropic/claude-opus-5-5 \\
        --api-key-name ANTHROPIC_API_KEY --ak reasoning_effort=max --ak disable_web_search=true

A task's instruction.md is SWE-agent's instance template (SWE-agent/config/spreadsheet.yaml) rendered for the task. It
tells the agent it has the tools bash, view_xlsx and submit, one call per response, and a fixed inspect / plan /
script / verify / submit workflow. None of that fits Claude Code: it has its own tools, works in parallel, and finishes
by stopping (submit only prints SWE-agent's end-of-episode marker). view_xlsx and submit stay on the image's PATH.

This agent parses instruction.md back into the template's fields (the task's instruction, input and output paths)
and hands Claude Code PROMPT instead. PROMPT keeps the task's own rules from the template (change only the cells the
task needs, keep formatting) and the environment, and adds nothing about the answer or the grading. An instruction
that is not the rendered template is passed verbatim.

Google Sheets tasks (tasks-gsheets/, instruction.md from harbor/gsheets_instruction.md) get SHEETS_PROMPT the same
way: the task's instruction, where the Sheet is, the `gsheet` command and the same rules.
"""

from __future__ import annotations

from pathlib import Path
from typing import override

import yaml

from harbor.agents.installed.claude_code import ClaudeCode
from harbor.environments.base import BaseEnvironment
from harbor.models.agent.context import AgentContext
from ssb_preinstalled import ImageInstalledAgent
from ssb_swe_agent import parse_rendered

TEMPLATE = (Path(__file__).resolve().parent.parent / "SWE-agent" / "config" / "spreadsheet.yaml")
SHEETS_TEMPLATE = Path(__file__).resolve().parent / "gsheets_instruction.md"

PROMPT = """\
{instruction}

The input workbook is {spreadsheet_path}. Save the finished workbook to {output_path}; that file is your answer.

- Do not change cells that already hold values unless the task requires it; change only the cells the task needs.
- Keep the workbook's existing structure, layout and formatting.
- Python 3 with openpyxl, pandas and numpy is installed, and LibreOffice (`soffice`). There is no internet access.
- Check the result before you finish.
"""

SHEETS_PROMPT = """{instruction}

The spreadsheet is a Google Sheet; its ID and URL are in {sheet_info_path}. Edit that Sheet in place through the
Google Sheets API. Every change is saved as you make it, and the Sheet as you leave it is your answer.

- Do not change cells that already hold values unless the task requires it; change only the cells the task needs.
- Keep the Sheet's existing structure, layout and formatting.
- `gsheet` reads and writes the Sheet (`gsheet --help`: info, read RANGE [--formulas], write, clear, font-color,
  batch-update). In Python, `from gsheets.agent_cli import service, sheet_id` gives a signed-in Sheets API client.
  Credentials are set up; the Sheet is the only file you can open. Only the model and Sheets APIs are reachable.
- Check the result in the Sheet before you finish.
"""


class PreinstalledClaudeCode(ImageInstalledAgent, ClaudeCode):
    """Harbor's unmodified Claude Code prompt with a version check for local images."""


class SpreadsheetClaudeCode(PreinstalledClaudeCode):
    """Claude Code with PROMPT in place of SWE-agent's rendered instance template (see the module docstring)."""

    @override
    async def run(self, instruction: str, environment: BaseEnvironment, context: AgentContext) -> None:
        template = yaml.safe_load(TEMPLATE.read_text())["agent"]["templates"]["instance_template"]
        fields = parse_rendered(template, instruction)
        sheets_fields = parse_rendered(SHEETS_TEMPLATE.read_text(), instruction)
        if fields and {"instruction", "spreadsheet_path", "output_path"} <= fields.keys():
            instruction = PROMPT.format(**fields)
        elif sheets_fields and {"instruction", "sheet_info_path"} <= sheets_fields.keys():
            instruction = SHEETS_PROMPT.format(**sheets_fields)
        else:
            self.logger.warning("instruction is not the rendered SWE-agent template; passing it verbatim")
        await super().run(instruction, environment, context)
