"""Re-grade a Harbor job's trials with Excel (tasks built with make_tasks.py --engine excel).

    uv run --with xlwings --with tqdm python harbor/grade_excel.py jobs/<job> [--tasks tasks-excel] [--workers 6]
                                                                   [--root-failures]

Harbor's verifier grades in the sandbox's LibreOffice; Excel needs a Mac with Excel installed. For every trial that
handed in an output, this recalculates the output, and once per task the task's native golden and input, with
Excel (evaluation/recalc.py's excel engine: stored values stripped, iteration on, data tables computed by Excel),
then grades with evaluation.py exactly as the verifier does. A golden or input Excel cannot recalculate leaves the
task not graded; an output it cannot recalculate scores 0.

Writes <trial>/verifier/excel/result.json (the benchmark's score entry) and reward.json (same fields as Harbor's)
next to Harbor's LibreOffice grade, and <job>/excel_grades.json with both grades per trial. The copies Excel
calculates live in Excel's own sandbox container (no macOS permission prompt); a rerun reuses finished ones.
"""

import argparse
import json
import os
import shutil
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "evaluation"))
import evaluation  # noqa: E402
import recalc  # noqa: E402


def task_env(task: Path) -> dict:
    return dict(line.split("=", 1) for line in (task / "tests" / "task.env").read_text().split())


def trials(job: Path, tasks: Path) -> list[dict]:
    """The job's trials that handed in an output, with their task's category, id and native dataset copy."""
    found = []
    for trial in sorted(p for p in job.iterdir() if p.is_dir() and "__" in p.name):
        task = tasks / trial.name.rsplit("__", 1)[0]
        if not task.is_dir():
            print(f"skipped {trial.name}: no task {task}", file=sys.stderr)
            continue
        env = task_env(task)
        output = trial / "artifacts" / "mnt" / "spreadsheet_output" / f"{env['SSB_TASK_ID']}_output.xlsx"
        found.append({"trial": trial, "task": task, "category": env["SSB_CATEGORY"], "id": env["SSB_TASK_ID"],
                      "output": output if output.exists() else None})
    return found


def stage(items: list[dict], work: Path) -> list[str]:
    """Copy each task's native golden and input and each output into the Excel work dir; return the copies that
    still need an Excel recalc (a finished copy carries recalc.py's .excel_done marker)."""
    todo = []
    for it in items:
        data = work / "dataset" / it["task"].name / it["category"]
        if not data.exists():
            shutil.copytree(it["task"] / "tests" / "data" / it["category"], data)
        it["dataset"] = data
        it["outputs"] = work / "outputs" / it["trial"].name
        it["outputs"].mkdir(parents=True, exist_ok=True)
        copies = [p for p in data.rglob("*.xlsx")]
        if it["output"]:
            dst = it["outputs"] / it["output"].name
            if not Path(str(dst) + ".excel_done").exists():
                shutil.copy2(it["output"], dst)
            copies.append(dst)
        todo += [str(p) for p in copies if not Path(str(p) + ".excel_done").exists()]
    return sorted(set(todo))


def grade(it: dict, root_failures: bool) -> dict:
    row = json.loads((it["dataset"] / "dataset.json").read_text())[0]
    # Data tables are scored by definition, read from the native golden (its tests/data copy).
    evaluation.DATA_ROOT = str(it["task"] / "tests" / "data")
    orig = str(it["output"].parent) if it["output"] else str(it["outputs"])
    score, _ = evaluation.process_single_item(row, str(it["dataset"]), str(it["outputs"]), {}, it["category"], True,
                                              False, orig, root_failures=root_failures)
    return score


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("job", type=Path)
    ap.add_argument("--tasks", type=Path, default=ROOT / "tasks-excel")
    ap.add_argument("--workers", type=int, default=6)
    ap.add_argument("--root-failures", action="store_true", help="list root failures (see evaluation.py)")
    args = ap.parse_args()

    items = trials(args.job, args.tasks)
    work = Path(recalc.workdir("excel", "excel_grade_" + args.job.name, clear=False))
    todo = stage(items, work)
    print(f"{len(items)} trial(s); Excel recalculates {len(todo)} workbook(s) in {work}", flush=True)
    failed = set(recalc.recalc_files_inplace(todo, "excel")) if todo else set()
    # Every copy that ends up without Excel's marker counts as not recalculated (also ones that failed in an
    # earlier run); evaluation.py reads these lists per directory.
    for d in {it["dataset"] for it in items} | {it["outputs"] for it in items}:
        failed |= {str(p) for p in d.rglob("*.xlsx") if not Path(str(p) + ".excel_done").exists()}
        recalc._record_failed(str(d), [f for f in failed if Path(f).is_relative_to(d)])

    with ProcessPoolExecutor(args.workers) as pool:
        scores = list(pool.map(grade, items, [args.root_failures] * len(items)))

    summary = []
    for it, score in zip(items, scores):
        out = it["trial"] / "verifier" / "excel"
        out.mkdir(parents=True, exist_ok=True)
        (out / "result.json").write_text(json.dumps(score, indent=1, ensure_ascii=False, default=str))
        graded = score.get("graded") is not False
        reward = {"reward": float(score["accuracy"]), "regression_accuracy": float(score["regression_accuracy"]),
                  "modification_accuracy": float(score["modification_accuracy"])} if graded else None
        (out / "reward.json").write_text(json.dumps(reward))
        try:
            lo = json.loads((it["trial"] / "verifier" / "reward.json").read_text())
        except (OSError, ValueError):
            lo = None
        summary.append({"trial": it["trial"].name, "task": it["task"].name,
                        "excel": reward, "libreoffice": lo,
                        "excel_error": None if graded and score["accuracy"] == 1 else score.get("error_message")})
    (args.job / "excel_grades.json").write_text(json.dumps(summary, indent=1))

    both = [s for s in summary if s["excel"] and s["libreoffice"]]
    differ = [s for s in both if s["excel"]["reward"] != s["libreoffice"]["reward"]]
    print(f"Excel: {sum(s['excel']['reward'] for s in summary if s['excel']):.0f} of "
          f"{sum(1 for s in summary if s['excel'])} graded trials pass; "
          f"{sum(1 for s in summary if not s['excel'])} not graded")
    print(f"Excel and LibreOffice disagree on {len(differ)} of {len(both)} trials graded by both")
    for s in differ:
        print(f"  {s['trial']}: LibreOffice {s['libreoffice']['reward']:.0f}, Excel {s['excel']['reward']:.0f}"
              f"  {(s['excel_error'] or '')[:100]}")


if __name__ == "__main__":
    main()
