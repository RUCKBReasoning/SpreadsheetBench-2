"""Write the Google Sheets variant of the tasks (make_tasks.py --target gsheets), one directory per task with Sheets.

    python harbor/make_tasks.py --target gsheets [--category Template ...] [--id 13_01 ...] [--out tasks-gsheets]
                                [--local-manifest]

The Sheets of each task come from the extracted dataset's google_sheets.json.
--local-manifest takes them from gsheets/manifest/<category>.json instead, for Sheets you converted yourself
(python -m gsheets convert / manifest import). Needs the `main` login, which reads each task's input and golden
Sheet once to write the oracle's edits. Each task:

- task.json (task root, host only): {task_id, category, input_sheet_id}. harbor/ssb_gsheets.py copies that frozen
  input Sheet for every trial and shares the copy with the agent account.
- instruction.md: harbor/gsheets_instruction.md with the task's instruction; the Sheet's ID and URL are in
  /mnt/spreadsheet_data/sheet.json, written per trial.
- environment/: empty (the agent's input is the trial Sheet).
- tests/: task.json (ids of the frozen input and golden Sheets, answer_position, spreadsheet_path) and test.sh,
  which grades the trial Sheet with `python3 -m gsheets grade` signed in as the read-only grader profile. The
  verifier is a separate sandbox that reaches only the Google APIs.
- solution/: the oracle, picked with `--ae SOLUTION=<name>`: golden (default) turns the trial Sheet into the golden:
  every cell of every sheet whose entered value or font colour differs, graded or not, plus missing sheets and grid
  size (must score 1); unchanged leaves the Sheet as it is (must score 0).
"""

from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from gsheets import manifest as manifests  # noqa: E402
from gsheets.grader import compare, sheets_io  # noqa: E402

IMAGE = "spreadsheetbench-v2-gsheets:pinned"
DATA_MOUNT = "/mnt/spreadsheet_data"
SHEET_INFO = f"{DATA_MOUNT}/sheet.json"
GOOGLE_HOSTS = ["sheets.googleapis.com", "oauth2.googleapis.com"]
CATEGORIES = ("Debugging", "Financial_Model", "Template")


def _write(path: Path, text: str, executable: bool = False) -> None:
    """UTF-8 with LF line ends on every OS: the files run in Linux containers (bash rejects CRLF scripts)."""
    path.write_text(text.replace("\r\n", "\n"), encoding="utf-8", newline="\n")
    if executable:
        path.chmod(0o755)


def render(template: str, **values: str) -> str:
    out = template
    for name, value in values.items():
        out = out.replace("{{" + name + "}}", value)
    return out


WHOLE_FIELDS = ("sheets(properties(title,index,gridProperties(rowCount,columnCount)),"
                "data(startRow,startColumn,rowData/values(userEnteredValue,userEnteredFormat/textFormat/foregroundColorStyle)))")


def _cells(sheet: dict) -> dict[tuple[int, int], tuple]:
    """(row, col) -> (userEnteredValue, font colour style) for every cell with either, from whole-sheet grid data."""
    out = {}
    for grid in sheet.get("data") or []:
        r0, c0 = grid.get("startRow", 0), grid.get("startColumn", 0)
        for i, row in enumerate(grid.get("rowData") or []):
            for j, cell in enumerate(row.get("values") or []):
                value = cell.get("userEnteredValue")
                style = ((cell.get("userEnteredFormat") or {}).get("textFormat") or {}).get("foregroundColorStyle")
                if value is not None or style is not None:
                    out[(r0 + i, c0 + j)] = (value, style)
    return out


def golden_edits(sheets, task: dict) -> dict:
    """What turns the input Sheet into the golden: every cell of every sheet whose entered value or font colour
    differs (graded or not, as the xlsx oracle hands over the whole golden file), plus each golden sheet's grid size.

    {"sheets": {title: {"rows", "cols"}}, "edits": [{"sheet", "cell", "value", ["error"], ["font_color_style"]}]}.
    value is the golden's userEnteredValue (null clears the cell). The Sheets API cannot write an error value, so a
    literal error (#NUM! typed into the golden) also has "error": its text, which the oracle enters as typed."""
    def whole(sid: str) -> dict:
        return sheets_io.retry(lambda: sheets.spreadsheets().get(
            spreadsheetId=sid, includeGridData=True, fields=WHOLE_FIELDS).execute())

    golden, inp = whole(task["golden_sheet_id"]), whole(task["input_sheet_id"])
    in_sheets = {s["properties"]["title"]: s for s in inp.get("sheets", [])}
    grids, edits = {}, []
    for sheet in sorted(golden.get("sheets", []), key=lambda s: s["properties"].get("index", 0)):
        title = sheet["properties"]["title"]
        grid = sheet["properties"].get("gridProperties") or {}
        grids[title] = {"rows": grid.get("rowCount", 1000), "cols": grid.get("columnCount", 26)}
        after, before = _cells(sheet), _cells(in_sheets.get(title) or {})
        for (row, col) in sorted(after.keys() | before.keys()):
            value, style = after.get((row, col), (None, None))
            if (value, style) == before.get((row, col), (None, None)):
                continue
            edit = {"sheet": title, "cell": f"{compare.col_letters(col)}{row + 1}", "value": value}
            if value and "errorValue" in value:
                edit["error"] = compare.ERROR_TYPES.get(value["errorValue"].get("type"), "#ERROR!")
            if style != before.get((row, col), (None, None))[1]:
                edit["font_color_style"] = style  # None: back to the default colour
            edits.append(edit)
    return {"sheets": grids, "edits": edits}


def write_task(task: dict, out: Path, sheets, template: str, model_hosts: list[str]) -> Path:
    category, task_id = task["category"], task["id"]
    name = f"{category}-{task_id}".lower().replace("_", "-")
    root = out / name
    if root.exists():
        shutil.rmtree(root)
    (root / "environment").mkdir(parents=True)
    _write(root / "environment" / ".keep", "")
    _write(root / "task.json", json.dumps(
        {"task_id": task_id, "category": category, "input_sheet_id": task["input_sheet_id"]}, indent=1))
    _write(root / "instruction.md", render(template, instruction=task["instruction"],
                                                sheet_info_path=SHEET_INFO) + "\n")

    tests = root / "tests"
    tests.mkdir()
    _write(tests / "task.json", json.dumps({k: task.get(k) for k in (
        "id", "category", "input_sheet_id", "golden_sheet_id", "answer_position", "spreadsheet_path", "excel_bug",
        "known_differences") if task.get(k) is not None},
        indent=1, ensure_ascii=False))
    _write(tests / "test.sh", (HERE / "verifier" / "test_gsheets.sh").read_text(encoding="utf-8"), executable=True)

    solution = root / "solution"
    solution.mkdir()
    _write(solution / "golden_edits.json", json.dumps(golden_edits(sheets, task), ensure_ascii=False))
    _write(solution / "apply_gsheets.py", (HERE / "oracle" / "apply_gsheets.py").read_text(encoding="utf-8"))
    _write(solution / "solve.sh", """#!/bin/bash
# harbor run -a oracle [--ae SOLUTION=<name>]: golden must score 1, unchanged 0.
set -euo pipefail
export PYTHONPATH=/opt/ssb
case "${SOLUTION:-golden}" in
    golden) python3 /solution/apply_gsheets.py /solution/golden_edits.json ;;  # the golden's cells, written in
    unchanged) echo "leaving the Sheet as it is" ;;                            # wrong: nothing done
    *) echo "unknown SOLUTION=$SOLUTION" >&2; exit 2 ;;
esac
""")

    _write(root / "task.toml", f"""schema_version = "1.4"

[task]
name = "spreadsheetbench2-gsheets/{name}"
version = "1.0.0"
description = "SpreadsheetBench 2 Verified on Google Sheets - {category} {task_id}"
keywords = ["spreadsheetbench2", "{category.lower()}", "google-sheets"]

[metadata]
category = "{category}"
ssb_id = "{task_id}"
target = "gsheets"

[agent]
timeout_sec = 7200.0
# While the agent works: the model APIs and the Sheets API (its credentials open only its trial Sheet).
network_mode = "allowlist"
allowed_hosts = {json.dumps(model_hosts + GOOGLE_HOSTS)}

[environment]
# spreadsheet.Dockerfile + spreadsheet-gsheets.Dockerfile, as an E2B template (harbor/ssb_gsheets.py).
docker_image = "{IMAGE}"
workdir = "{DATA_MOUNT}"
network_mode = "public"
cpus = 2
memory_mb = 4096
storage_mb = 10240

[verifier]
# A fresh sandbox: tests/ (the golden's ID) never reaches the agent's. It reads the Sheets read-only.
environment_mode = "separate"
timeout_sec = 1800.0
network_mode = "allowlist"
allowed_hosts = {json.dumps(GOOGLE_HOSTS)}
""")
    return root


def main(args, model_hosts: list[str]) -> None:
    from gsheets.grader.sheets_io import sheets_service
    local = getattr(args, "local_manifest", False)
    if not local and not any(args.data_root.glob("*/google_sheets.json")):
        raise SystemExit(f"Extract the Sheets data to {args.data_root} with <category>/google_sheets.json inside it.")
    template = (HERE / "gsheets_instruction.md").read_text()
    sheets = sheets_service("main")
    out = args.out or ROOT / "tasks-gsheets"
    written = 0
    for category in CATEGORIES:
        if args.category and category not in args.category:
            continue
        listed = manifests.path_for(category) if local else manifests.links_path(category, args.data_root)
        if not listed.exists():
            if args.category:
                raise SystemExit(f"no Sheets listed for {category}: {listed} not found")
            continue
        doc = manifests.load(category, data_root=args.data_root, local=local)
        for task_id, entry in doc["tasks"].items():
            if args.id and task_id not in args.id:
                continue
            write_task({**entry, "id": task_id, "category": category}, out, sheets, template, model_hosts)
            written += 1
            print(f"{category} {task_id}", file=sys.stderr)
    print(f"wrote {written} task(s) to {out}")
