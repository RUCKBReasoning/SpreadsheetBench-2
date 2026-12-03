"""Grade Google Sheets outputs of SpreadsheetBench 2 tasks.

    python -m gsheets grade --category Template --id 13_01 --output-sheet <Sheet ID>
    python -m gsheets grade --category Template --outputs outputs.json          # {"13_01": "<Sheet ID>", ...}
    python -m gsheets grade --input-sheet I --golden-sheet G --output-sheet O --answer-position "'S'!A1:B9" \
                            --category Debugging --spreadsheet-path "..." --reward-json /logs/verifier/reward.json

Input and golden Sheet IDs come from the dataset's google_sheets.json (INPUT_DATA/spreadsheetbench-2-verified/<category>/, see
gsheets/manifest.py) unless given; --manifest reads a local manifest instead. The results go to
results/<category>/gsheets_<category>_<timestamp>_regression.json, shaped like the local grader's.
--save-json DIR keeps the fetched JSON (DIR/<id>/{input,golden,output}.json); --from-json DIR re-grades from it
offline. Exit status: 0 graded, 2 when a task could not be graded (its input or golden could not be read).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path

from gsheets import manifest as manifests
from gsheets.grader import compare, sheets_io

ROOT = Path(__file__).resolve().parents[2]


class Ungradeable(RuntimeError):
    pass


def grade_task(task: dict, output_sheet: str | None, sheets=None, save_dir: Path | None = None,
               from_dir: Path | None = None) -> dict:
    """One task. `task` has id, category, input_sheet_id, golden_sheet_id, answer_position, spreadsheet_path, and
    excel_bug when the dataset row has one."""
    def book(role: str, sid: str | None, ranges) -> dict | None:
        if from_dir is not None:
            path = from_dir / task["id"] / f"{role}.json"
            return sheets_io.load(path) if path.exists() else None
        if not sid:
            return None
        got = sheets_io.fetch(sheets, sid, ranges)
        if save_dir is not None:
            sheets_io.save(got, save_dir / task["id"] / f"{role}.json")
        return got

    base = {"id": task["id"], "output_sheet_id": output_sheet}
    if save_dir is not None:  # what an offline re-grade (and the parity test) needs besides the Sheets
        (save_dir / task["id"]).mkdir(parents=True, exist_ok=True)
        (save_dir / task["id"] / "task.json").write_text(json.dumps(
            {k: task.get(k) for k in ("id", "category", "answer_position", "spreadsheet_path", "excel_bug",
                                      "input_sheet_id", "golden_sheet_id", "known_differences")}
            | {"output_sheet_id": output_sheet},
            indent=1, ensure_ascii=False, default=str),
            encoding="utf-8")
    try:
        # Unqualified ranges (sheet None) are on the golden's first sheet; the fetch resolves them.
        golden = book("golden", task.get("golden_sheet_id"),
                      [compare.split_range(p) for p in compare.split_answer_position(task["answer_position"])])
        if golden is None:
            raise Ungradeable("golden Sheet not found")
        ranges = compare.graded_ranges(task["answer_position"], golden)
        input_book = book("input", task.get("input_sheet_id"), ranges)
        if input_book is None:
            raise Ungradeable("input Sheet not found")
    except Ungradeable:
        raise
    except Exception as exc:  # noqa: BLE001 - an unreadable golden/input is the task's problem, not the agent's
        raise Ungradeable(f"input/golden: {type(exc).__name__}: {exc}") from exc
    try:
        output = book("output", output_sheet, ranges)
    except Exception as exc:  # noqa: BLE001 - an output gone or not readable scores 0
        if sheets_io.transient(exc):  # quota or server trouble after the retries: not the agent's doing
            raise Ungradeable(f"output: {type(exc).__name__} after retries: {exc}") from exc
        return {**base, "score": 0.0, "verdict": "FAIL", "regression_accuracy": 0.0,
                "modification_accuracy": 0.0, "error_message": f"output: {type(exc).__name__}: {exc}"}
    if output is None:
        return {**base, "score": 0.0, "verdict": "FAIL", "regression_accuracy": 0.0,
                "modification_accuracy": 0.0, "error_message": "no output Sheet"}
    known = task.get("known_differences") or []
    stale = sorted({k["cell"] for k in known
                    if k.get("sheet_id") and k["sheet_id"] != task.get(f"{k['role']}_sheet_id")})
    result = compare.grade(input_book, golden, output, task["answer_position"],
                           task.get("category", ""), task.get("spreadsheet_path", ""), known,
                           task.get("excel_bug"))
    if stale:
        result.messages.append(f"{len(stale)} known difference(s) were recorded for another Sheet than the one "
                               "graded (the Sheet was republished?)")
    return {**base, **result.as_dict()}


def summary(category: str, scores: list[dict], not_graded: list[dict]) -> dict:
    graded = [s for s in scores if "score" in s]
    n = len(graded)
    mean = (lambda key: round(sum(s.get(key, 0.0) for s in graded) / n, 4) if n else 0.0)
    return {"grader": "gsheets", "category": category, "total_tests": n + len(not_graded),
            "not_graded": len(not_graded), "missing_outputs": sum(1 for s in graded if not s.get("output_sheet_id")),
            "accuracy": mean("score"), "regression_accuracy": mean("regression_accuracy"),
            "modification_accuracy": mean("modification_accuracy"), "scores": scores + not_graded,
            "graded_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")}


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="python -m gsheets grade", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--category", help="Debugging, Financial_Model or Template")
    ap.add_argument("--task-json", type=Path, help="one task's {id, category, input_sheet_id, golden_sheet_id, "
                    "answer_position, spreadsheet_path} (the Harbor task's tests/task.json); no manifest needed")
    ap.add_argument("--id", action="append", help="task id(s) to grade with --output-sheet")
    ap.add_argument("--output-sheet", help="the output Sheet ID (one task)")
    ap.add_argument("--outputs", type=Path, help='JSON {"<task id>": "<output Sheet ID>"}')
    ap.add_argument("--manifest", type=Path, help="a local manifest (gsheets/manifest/<category>.json) instead of "
                    "the dataset's google_sheets.json")
    ap.add_argument("--data-root", type=Path, default=manifests.DATA_ROOT, help=f"local dataset root (default {manifests.DATA_ROOT})")
    ap.add_argument("--input-sheet", help="override the task list (one task)")
    ap.add_argument("--golden-sheet", help="override the task list (one task)")
    ap.add_argument("--answer-position", help="override the task list (one task)")
    ap.add_argument("--spreadsheet-path", help="override the task list (one task); decides Debugging's mode")
    ap.add_argument("--profile", default="main", help="login profile that reads the Sheets (default main)")
    ap.add_argument("--results-dir", type=Path, default=ROOT / "results")
    ap.add_argument("--reward-json", type=Path, help="also write {reward, ...} here (one task; Harbor's verifier)")
    ap.add_argument("--result-json", type=Path, help="also write the one task's full result here")
    ap.add_argument("--save-json", type=Path, help="keep the fetched Sheets JSON here")
    ap.add_argument("--from-json", type=Path, help="grade from JSON saved with --save-json, offline")
    args = ap.parse_args(argv)

    given_known: list[dict] = []
    if args.task_json:
        given = json.loads(args.task_json.read_text(encoding="utf-8"))
        args.category = args.category or given["category"]
        args.id = [str(given["id"])]
        args.input_sheet = args.input_sheet or given["input_sheet_id"]
        args.golden_sheet = args.golden_sheet or given["golden_sheet_id"]
        args.answer_position = args.answer_position or given["answer_position"]
        args.spreadsheet_path = args.spreadsheet_path or given.get("spreadsheet_path")
        given_known = given.get("known_differences") or []
    if not args.category:
        ap.error("give --category (or --task-json)")
    single_override = any([args.input_sheet, args.golden_sheet, args.answer_position])
    if args.outputs:
        outputs = json.loads(args.outputs.read_text(encoding="utf-8"))
    elif args.id and len(args.id) == 1:
        outputs = {args.id[0]: args.output_sheet}
    else:
        ap.error("give --id with --output-sheet, or --outputs")
    if single_override and len(outputs) != 1:
        ap.error("--input-sheet/--golden-sheet/--answer-position grade one task")

    tasks = {} if single_override and args.answer_position and args.golden_sheet else \
        manifests.load(args.category, args.manifest, args.data_root)["tasks"]
    sheets = None if args.from_json else sheets_io.sheets_service(args.profile)
    scores, not_graded = [], []
    for task_id, output_sheet in outputs.items():
        task = {"category": args.category, **tasks.get(task_id, {}), "id": task_id}
        for key, value in (("input_sheet_id", args.input_sheet), ("golden_sheet_id", args.golden_sheet),
                           ("answer_position", args.answer_position), ("spreadsheet_path", args.spreadsheet_path)):
            if value:
                task[key] = value
        if given_known and not task.get("known_differences"):
            task["known_differences"] = given_known
        if "answer_position" not in task:
            not_graded.append({"id": task_id, "graded": False, "error_message": "task has no Sheets in the task list"})
            continue
        try:
            scores.append(grade_task(task, output_sheet, sheets, args.save_json, args.from_json))
        except Ungradeable as exc:
            not_graded.append({"id": task_id, "graded": False, "error_message": str(exc)})
        line = scores[-1] if scores and scores[-1]["id"] == task_id else not_graded[-1]
        print(f"{task_id}: {line.get('verdict', 'NOT GRADED')} "
              f"reg={line.get('regression_accuracy', '-')} mod={line.get('modification_accuracy', '-')}"
              + (f" ({line['error_message']})" if line.get("error_message") else ""), file=sys.stderr)

    report = summary(args.category, scores, not_graded)
    out_dir = args.results_dir / args.category
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    out = out_dir / f"gsheets_{args.category}_{stamp}_regression.json"
    out.write_text(json.dumps(report, indent=1, ensure_ascii=False, default=str), encoding="utf-8")
    print(f"accuracy {report['accuracy']} over {report['total_tests'] - report['not_graded']} graded; {out}",
          file=sys.stderr)

    if len(outputs) == 1:
        one = (scores or not_graded)[0]
        if args.result_json:
            args.result_json.parent.mkdir(parents=True, exist_ok=True)
            args.result_json.write_text(json.dumps(one, indent=1, ensure_ascii=False, default=str), encoding="utf-8")
        if args.reward_json and "score" in one:
            args.reward_json.parent.mkdir(parents=True, exist_ok=True)
            args.reward_json.write_text(json.dumps({
                "reward": one["score"], "regression_accuracy": one["regression_accuracy"],
                "modification_accuracy": one["modification_accuracy"]}), encoding="utf-8")
    return 2 if not_graded else 0


if __name__ == "__main__":
    sys.exit(main())
