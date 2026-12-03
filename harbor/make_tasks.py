"""Write SpreadsheetBench 2 as Harbor tasks, one directory per dataset row.

    python harbor/make_tasks.py [--data-root INPUT_DATA/spreadsheetbench-2-verified] [--engine libreoffice|excel]
                                [--out tasks] [--category Debugging ...] [--id 01_01 ...] [--image IMAGE]
                                [--reuse-recalc] [--target xlsx|gsheets]

Extract the verified dataset before running. The packer reads each category's dataset.json and its native Excel
workbooks. Visualization is left out.

--target gsheets writes the Google Sheets variant instead (tasks-gsheets/; harbor/gsheets_tasks.py).

--engine picks what the agent is handed and what grades it:
    libreoffice (default, tasks/)  the agent gets the input recalculated in the image's LibreOffice; the verifier
                                   compares the output with the golden and input recalculated the same way.
    excel (tasks-excel/)           the agent gets the native input, not recalculated. Excel does not run in the
                                   Linux sandbox, so Harbor's verifier still reports the LibreOffice grade, and
                                   harbor/grade_excel.py re-grades the job afterwards with Excel on a Mac: the
                                   output, golden and input all recalculated by Excel.

Each task is what SWE-agent's runner gives the agent, in Harbor's layout:

- instruction.md: SWE-agent's instance template (config/spreadsheet.yaml), rendered with the runner's paths except the
  input's name: the input at /mnt/spreadsheet_data/input.xlsx (the dataset's file names give away the seeded bug,
  e.g. 'Double Counting_input.xlsx'), the output at /mnt/spreadsheet_output/<id>_output.xlsx.
- environment/input.xlsx: with --engine libreoffice, the input recalculated by evaluation/recalc.py in the image's
  LibreOffice (as upstream instructs; some shipped inputs carry no cached values), with its data tables' definitions
  put back; with --engine excel, the native input. Either way harbor/sanitize_input.py runs on it last: no saved
  cursor, scroll position or open tab, style tables in an order fixed by content, and (Financial_Model, Template)
  no formats on empty cells beyond fill and border. The task names
  the shared image (docker_image) and has no Dockerfile, so Harbor uploads environment/ into the workdir,
  /mnt/spreadsheet_data. Nothing else of the dataset is in the agent's sandbox: no golden, no original file name.
- tests/: the verifier. It runs in a separate sandbox from the same image with no network; Harbor uploads tests/ there
  only, after the agent is done. test.sh runs the benchmark's own evaluation, unchanged (evaluation/run.sh on a
  one-row copy of the category, tests/data/), with the golden and input recalculated once here (tests/recalced/, see
  ship_recalced); only the agent's output is recalculated per trial.
- solution/: Harbor's oracle. solve.sh hands in one of several solutions, picked with `--ae SOLUTION=<name>`:
    formulas (default)  the golden's formulas, cleared cells and formatting applied to the agent's input
                        (oracle/apply_edits.py); no value is copied from the golden, the verifier's recalc computes
                        them. Scores 1 where the golden's answer is formulas.
    edits               also the golden's plain values (every content difference). Must score 1.
    unchanged           the input handed back. Must score 0.
    blank-tables        formulas with every data-table cell emptied (data-table tasks only). Must score 0.
    swap-tables         formulas with each data table's row and column input cells swapped. Must score 0.
"""



import argparse
import json
import os
import re
import shutil
import sys
from pathlib import Path

import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
import sanitize_input  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
HERE = Path(__file__).resolve().parent
DATA_MOUNT = "/mnt/spreadsheet_data"  # SWE-agent's run_single.py: container_data_path; the task's workdir
AGENT_INPUT = f"{DATA_MOUNT}/input.xlsx"  # a neutral name: the dataset's file names give away the seeded bug
OUTPUT_MOUNT = "/mnt/spreadsheet_output"  # SWE-agent's run_single.py: container_output_root
DEFAULT_IMAGE = "spreadsheetbench-v2:pinned"
DEFAULT_DATA = ROOT / "INPUT_DATA" / "spreadsheetbench-2-verified"
ENGINES = {"libreoffice": "tasks", "excel": "tasks-excel"}  # engine -> default output directory
VISUALIZATION = "Visualization"
# While the agent works it reaches only the model APIs. Setup, i.e. installing an agent's CLI,
# runs on the public [environment] baseline.
MODEL_HOSTS = ["api.anthropic.com", "api.openai.com", "openrouter.ai", "generativelanguage.googleapis.com",
               "api.meta.ai"]


def instance_template(category: str) -> str:
    config = "visualisation.yaml" if category == VISUALIZATION else "spreadsheet.yaml"
    loaded = yaml.safe_load((ROOT / "SWE-agent" / "config" / config).read_text())
    return loaded["agent"]["templates"]["instance_template"]


def render(template: str, **values: str) -> str:
    """SWE-agent's Jinja rendering for the three plain placeholders the instance templates use."""
    out = template
    for name, value in values.items():
        out = out.replace("{{" + name + "}}", value)
    if leftover := re.findall(r"{{.*?}}", out):
        raise ValueError(f"unrendered placeholders: {leftover}")
    return out


def task_name(category: str, task_id: str) -> str:
    return re.sub(r"[^a-z0-9-]+", "-", f"{category}-{task_id}".lower()).strip("-")


def ship_grader(tests: Path) -> None:
    """The benchmark's evaluator (this repo's evaluation/), byte for byte, in tests/eval/: Harbor uploads tests/ only
    to the separate verifier sandbox, so the agent never has the grader. The image does not carry it."""
    dest = tests / "eval"
    if dest.exists():
        shutil.rmtree(dest)
    shutil.copytree(ROOT / "evaluation", dest, ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "test_*.py"))


def ship_recalced(row: dict, category: str, recalced: Path, tests: Path) -> None:
    """The row's golden and input as the grader's dataset recalc leaves them, computed once here instead of in every
    trial (86 s of a Debugging 10 verifier's 162 s): they depend only on the dataset and the image's LibreOffice.
    Laid out as a finished recalc mirror (dataset.json + .recalc_done), which run.sh --skip-dataset-recalc reuses."""
    mirror = tests / "recalced" / category
    for rel in {row["spreadsheet_path"], row["golden_response_path"]}:
        (mirror / rel).parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(recalced / rel, mirror / rel)
    (mirror / "dataset.json").write_text(json.dumps([row], indent=1, ensure_ascii=False))
    (mirror / ".recalc_done").touch()


def write_task(row: dict, category: str, source: Path, recalced: Path, out: Path, image: str,
               engine: str = "libreoffice") -> Path:
    task_id = str(row["id"])
    task = out / task_name(category, task_id)
    if task.exists():
        shutil.rmtree(task)
    output_name = f"{task_id}_output.xlsx"
    out_path = f"{OUTPUT_MOUNT}/{output_name}"
    (task / "environment").mkdir(parents=True)
    agent_input = task / "environment" / Path(AGENT_INPUT).name
    if engine == "excel":
        shutil.copy2(source / row["spreadsheet_path"], agent_input)  # native, as Excel saved it
    else:
        shutil.copy2(recalced / row["spreadsheet_path"], agent_input)
        # The recalc stored the data tables' computed bodies as values; put their definitions back, so the agent
        # sees the tables as Excel stores them.
        import datatables  # evaluation/, on the path main() set up
        datatables.reattach(str(source / row["spreadsheet_path"]), str(agent_input))
        # A table's text result now sits in its cell; its old shared string would be left without a user.
        from unused_strings import blank_unused  # harbor/, next to this file
        blank_unused(str(agent_input))
    # Last, after every re-save: cursors, scroll positions and the open tab reset, the style tables in an order
    # fixed by content, and (Financial_Model, Template) empty cells without the formats of what was cleared from
    # them. LibreOffice writes its own view state and style order, so a sanitized source is not enough.
    sanitize_input.sanitize(agent_input, category)

    (task / "instruction.md").write_text(
        render(
            instance_template(category),
            instruction=row["instruction"],
            spreadsheet_path=AGENT_INPUT,
            output_path=out_path,
        )
        + "\n"
    )

    tests = task / "tests"
    data = tests / "data" / category
    for rel in {row["spreadsheet_path"], row["golden_response_path"]}:
        (data / rel).parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source / rel, data / rel)
    (data / "dataset.json").write_text(json.dumps([row], indent=1, ensure_ascii=False))
    ship_recalced(row, category, recalced, tests)
    shutil.copy2(HERE / "verifier" / "test.sh", tests / "test.sh")
    shutil.copy2(HERE / "verifier" / "reward.py", tests / "reward.py")
    ship_grader(tests)
    (tests / "task.env").write_text(
        f"SSB_CATEGORY={category}\nSSB_TASK_ID={task_id}\nSSB_OUTPUT_DIR={OUTPUT_MOUNT}\nSSB_ENGINE={engine}\n"
    )

    (task / "solution").mkdir()
    shutil.copy2(source / row["golden_response_path"], task / "solution" / "golden.xlsx")
    shutil.copy2(source / row["spreadsheet_path"], task / "solution" / "shipped_input.xlsx")
    for script in ("apply_edits.py", "break_tables.py"):
        shutil.copy2(HERE / "oracle" / script, task / "solution" / script)
    # Financial_Model and Template inputs have no formats on empty cells: the oracle formats what it fills.
    filled = " --filled-formats-only" if category in sanitize_input.STRIP else ""
    apply = f"python3 /solution/apply_edits.py{filled} /solution/shipped_input.xlsx /solution/golden.xlsx {AGENT_INPUT} {out_path}"
    (task / "solution" / "solve.sh").write_text(f"""#!/bin/bash
# harbor run -a oracle [--ae SOLUTION=<name>]: correct solutions must score 1, known-wrong ones 0.
set -euo pipefail
case "${{SOLUTION:-formulas}}" in
    formulas) {apply} ;;                            # correct: the golden's formulas and formatting on the agent's input
    edits) {apply} --with-constants ;;              # correct: every edit, plain values included
    unchanged) cp {AGENT_INPUT} {out_path} ;;       # wrong: the input handed back, nothing done
    blank-tables|swap-tables) {apply} && python3 /solution/break_tables.py "$SOLUTION" {out_path} ;;  # wrong tables
    *) echo "unknown SOLUTION=$SOLUTION" >&2; exit 2 ;;
esac
""")

    name = task_name(category, task_id)
    (task / "task.toml").write_text(
        f"""schema_version = "1.4"
artifacts = ["{OUTPUT_MOUNT}"]

[task]
name = "spreadsheetbench2/{name}"
version = "1.0.0"
description = "SpreadsheetBench 2 Verified - {category} {task_id}"
keywords = ["spreadsheetbench2", "{category.lower()}", "xlsx", "excel"]

[metadata]
category = "{category}"
ssb_id = "{task_id}"
source = "{source.parent.name}"
engine = "{engine}"

[agent]
timeout_sec = 10800.0  # 3 hours of wall clock for the agent
# Offline while the agent works: only the model APIs are reachable.
network_mode = "allowlist"
allowed_hosts = {json.dumps(MODEL_HOSTS)}

[environment]
# The shared image (SWE-agent/spreadsheet.Dockerfile); environment/ (the input) is uploaded into the workdir.
docker_image = "{image}"
workdir = "{DATA_MOUNT}"
network_mode = "public"
cpus = 4
memory_mb = 8192
storage_mb = 10240

[verifier]
# A fresh sandbox from the same image: tests/ (golden included) never reaches the agent's.
environment_mode = "separate"
timeout_sec = 3600.0
network_mode = "no-network"
"""
    )
    # Excel saves workbooks readable by their owner only (0600) and copy2 keeps that; local Docker copies keep the
    # mode, so make every task file readable whoever the sandbox runs the agent or the verifier as.
    for f in task.rglob("*"):
        if f.is_file():
            f.chmod(f.stat().st_mode | 0o444)
    return task


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--data-root", type=Path, default=DEFAULT_DATA)
    parser.add_argument("--engine", choices=ENGINES, default="libreoffice",
                        help="what the agent gets and what grades it (see above)")
    parser.add_argument("--out", type=Path, help="default: tasks/ (libreoffice), tasks-excel/ (excel)")
    parser.add_argument("--category", action="append", help="limit to these category folders")
    parser.add_argument("--id", action="append", help="limit to these task ids")
    parser.add_argument("--image", default=DEFAULT_IMAGE, help="the spreadsheetbench-v2 image the tasks build on")
    parser.add_argument("--reuse-recalc", action="store_true",
                        help="reuse a finished recalculated mirror of the category (as run.sh --skip-dataset-recalc)")
    parser.add_argument("--target", choices=("xlsx", "gsheets"), default="xlsx",
                        help="gsheets: the Google Sheets tasks (tasks-gsheets/), for the Sheets listed in the "
                             "dataset's google_sheets.json, see harbor/gsheets_tasks.py; --engine, --image and "
                             "--reuse-recalc do not apply")
    parser.add_argument("--local-manifest", action="store_true",
                        help="--target gsheets: take the Sheets from gsheets/manifest/<category>.json (Sheets you "
                             "converted yourself) instead of the dataset's google_sheets.json")
    args = parser.parse_args()
    if args.target == "gsheets":
        import gsheets_tasks
        gsheets_tasks.main(args, MODEL_HOSTS)
        return
    args.out = args.out or ROOT / ENGINES[args.engine]
    manifests = sorted(p for p in args.data_root.glob("*/dataset.json") if p.is_file())
    if not manifests:
        parser.error(f"Extract the dataset to {args.data_root} with <category>/dataset.json directly inside it.")
    if args.category:
        missing = set(args.category) - {p.parent.name for p in manifests}
        if missing:
            parser.error(f"Missing categories in {args.data_root}: {', '.join(sorted(missing))}. Check the extracted dataset.")
    # The inputs are recalculated in the image the tasks build on, the engine the grader uses.
    os.environ.setdefault("SSB_RECALC_IMAGE", args.image)
    sys.path.insert(0, str(ROOT / "evaluation"))
    import recalc
    written = 0
    for manifest in manifests:
        category = manifest.parent.name
        # Visualization is left out for now; the verifier still handles it.
        if category == VISUALIZATION or (args.category and category not in args.category):
            continue
        rows = [row for row in json.loads(manifest.read_text()) if not args.id or str(row["id"]) in args.id]
        if not rows:
            continue
        # ponytail: recalcs the whole category even for a few --id rows; --reuse-recalc makes later runs free
        recalced = Path(recalc.recalc_dataset(str(manifest.parent), reuse=args.reuse_recalc))
        failed_list = recalced / recalc.RECALC_FAILED
        failed = set(json.loads(failed_list.read_text())) if failed_list.exists() else set()
        for row in rows:
            if Path(row["spreadsheet_path"]).as_posix() in failed:
                print(f"skipped {category} {row['id']}: LibreOffice could not recalculate its input", file=sys.stderr)
                continue
            write_task(row, category, manifest.parent, recalced, args.out, args.image, args.engine)
            written += 1
    print(f"wrote {written} task(s) to {args.out}")
    # The whole tree, not only what this run wrote: a task left from an earlier build must not keep a cursor.
    jobs = sanitize_input.task_inputs(args.out)
    dirty = sanitize_input.check_all(jobs, 6)
    for path, problems in sorted(dirty.items()):
        print(f"not sanitized: {path}\n    " + "\n    ".join(problems[:4]), file=sys.stderr)
    if dirty:
        sys.exit(f"{len(dirty)} of {len(jobs)} agent input(s) fail harbor/sanitize_input.py --check")


if __name__ == "__main__":
    main()
