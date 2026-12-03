"""Grader self-test over the dataset: every task's golden must pass and its input must fail, on xlsx and on Sheets.

    uv run python -m gsheets pipeline selftest [--category C] [--id ID] [--data-root DIR] [--links BUNDLE]
                                               [--only xlsx|sheets] [--offline] [--out DIR]

For each task, the graders grade two outputs:
- the golden itself, which must score 1;
- the unchanged input, which must score 0. Exception: a task whose golden changes no graded cell (not graded).

The two graders:
- xlsx: evaluation/evaluation.py's process_single_item, with the dataset's workbooks as they are (the Hugging Face
  files are recalculated by Excel, so there is no LibreOffice recalculation as in a Harbor run). The Debugging
  modes (colour, Embedded Hardcodes, anchors) are chosen the way a run chooses them.
- sheets: gsheets/grader, on the task's input and golden Sheets. By default the links come from the dataset's
  google_sheets.json; --links BUNDLE reads <BUNDLE>/<category>/google_sheets.json instead (a link bundle not yet
  uploaded). The fetched Sheets JSON is kept in <out>/sheets/<category>/<id>/; --offline re-grades from it.

The report (<out>/selftest.json) has, per category and grader, the counts and every exception with its failing
cells. It also lists the tasks where the two graders disagree on the input's verdict, and the cells in them that are
known Excel-vs-Sheets differences.
Exit status 0 when there is no exception.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
from pathlib import Path

from .common import CATEGORIES, DATA_ROOT, ROOT, WORK, jsave, log

FAILS_KEPT = 12  # failing cells kept per exception in the report


def _link(src: Path, dst: Path) -> None:
    """dst as a hard link of src (same drive), else a copy."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        dst.unlink()
    try:
        os.link(src, dst)
    except OSError:
        shutil.copy2(src, dst)


def _evaluation(data_root: Path):
    """evaluation/evaluation.py, imported with SSB_DATA_ROOT at the dataset (it reads Data Tables from there)."""
    os.environ["SSB_DATA_ROOT"] = str(data_root)
    sys.path.insert(0, str(ROOT / "evaluation"))
    import evaluation  # noqa: E402
    return evaluation


def _xlsx_fails(item: dict) -> list:
    cells = (item.get("modification_failures") or []) + (item.get("regression_failures") or [])
    return [{k: c.get(k) for k in ("cell", "criterion", "answer", "output")} for c in cells[:FAILS_KEPT]]


def xlsx(cat: str, rows: list, data_root: Path, out: Path) -> dict:
    ev = _evaluation(data_root)
    folder = data_root / cat
    res = {}
    for role, path_key in (("golden", "golden_response_path"), ("input", "spreadsheet_path")):
        outputs = out / "xlsx" / cat / role
        for r in rows:
            _link(folder / r[path_key], outputs / f"{r['id']}_output.xlsx")
        for r in rows:
            item, _ = ev.process_single_item(r, str(folder), str(outputs), {}, cat, emit_cells=True)
            res.setdefault(str(r["id"]), {})[role] = {
                "graded": item.get("graded", True), "score": item.get("accuracy"),
                "regression": item.get("regression_accuracy"), "modification": item.get("modification_accuracy"),
                **({"error": item["error_message"]} if item.get("error_message") else {}),
                "fails": _xlsx_fails(item)}
        log(f"  xlsx {cat} {role}: {len(rows)} graded")
    return res


def _links_root(cat: str, data_root: Path, links: Path | None, out: Path) -> Path:
    """A data root whose <cat>/google_sheets.json is the bundle's (dataset.json is the dataset's)."""
    if links is None:
        return data_root
    root = out / "links_root"
    (root / cat).mkdir(parents=True, exist_ok=True)
    shutil.copy2(data_root / cat / "dataset.json", root / cat / "dataset.json")
    shutil.copy2(links / cat / "google_sheets.json", root / cat / "google_sheets.json")
    return root


def sheets(cat: str, rows: list, data_root: Path, links: Path | None, out: Path, offline: bool) -> dict:
    from gsheets import manifest
    from gsheets.grader import grade as G
    from gsheets.grader import sheets_io

    tasks = manifest.load(cat, data_root=_links_root(cat, data_root, links, out))["tasks"]
    cache = out / "sheets" / cat
    service = None if offline else sheets_io.sheets_service("main")
    res = {}
    for r in rows:
        tid = str(r["id"])
        task = {"category": cat, **tasks.get(tid, {}), "id": tid}
        if "golden_sheet_id" not in task:
            res[tid] = {"golden": {"graded": False, "error": "no Sheets in the links"}}
            continue
        here = cache / tid
        got = {}
        try:
            if not offline and not (here / "output.json").exists():
                # golden as the output: fetches and keeps input, golden and output (= golden)
                G.grade_task(task, task["golden_sheet_id"], service, save_dir=cache)
            # both outputs graded from the kept JSON: the golden's, then the input's
            for role in ("golden", "input"):
                shutil.copy2(here / f"{role}.json", here / "output.json")
                one = G.grade_task(task, task[f"{role}_sheet_id"], from_dir=cache)
                got[role] = {"graded": True, "score": one.get("score"),
                             "regression": one.get("regression_accuracy"),
                             "modification": one.get("modification_accuracy"),
                             "no_modification_cells": one.get("no_modification_cells"),
                             "known_differences": (one.get("known_differences") or {}).get("graded", []),
                             "fails": [{k: f.get(k) for k in ("cell", "kind", "criterion", "answer", "output",
                                                              "known_difference") if f.get(k) is not None}
                                       for f in one.get("failures", [])[:FAILS_KEPT]]}
        except G.Ungradeable as exc:
            got = {"golden": {"graded": False, "error": str(exc)}}
        res[tid] = got
    log(f"  sheets {cat}: {len(rows)} task(s)")
    return res


def exceptions(per_task: dict, grader: str) -> dict:
    """Golden not passing, input passing; tasks the grader can't grade; tasks with nothing to change."""
    out = {"golden_not_passing": [], "input_passing": [], "not_graded": [], "nothing_to_change": []}
    for tid, roles in per_task.items():
        g, i = roles.get("golden") or {}, roles.get("input") or {}
        if not g.get("graded", True) or g.get("score") is None:
            # xlsx: the golden changes no gradeable cell; sheets: no Sheets / unreadable
            key = "nothing_to_change" if "changes no gradeable cell" in (g.get("error") or "") else "not_graded"
            out[key].append({"id": tid, "error": g.get("error")})
            continue
        if grader == "sheets" and i.get("no_modification_cells"):
            out["nothing_to_change"].append({"id": tid})
            continue
        if g.get("score") != 1.0:
            out["golden_not_passing"].append({"id": tid, **{k: g.get(k) for k in ("regression", "modification",
                                                                                   "error", "fails")}})
        if i.get("score") == 1.0:
            out["input_passing"].append({"id": tid, **{k: i.get(k) for k in ("regression", "modification")}})
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="gsheets pipeline selftest", description=__doc__.split("\n\n")[0],
                                 formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__.split("\n\n", 1)[1])
    ap.add_argument("--category", action="append", choices=CATEGORIES, help="repeatable; default all")
    ap.add_argument("--id", action="append", help="task id (repeatable)")
    ap.add_argument("--data-root", type=Path, default=DATA_ROOT)
    ap.add_argument("--links", type=Path, help="a link bundle: <BUNDLE>/<category>/google_sheets.json")
    ap.add_argument("--only", choices=("xlsx", "sheets"))
    ap.add_argument("--offline", action="store_true", help="Sheets: grade from the JSON kept by an earlier run")
    ap.add_argument("--out", type=Path, default=WORK / "selftest")
    a = ap.parse_args(argv)

    report = {"data_root": str(a.data_root), "links": str(a.links) if a.links else "dataset", "categories": {}}
    marker = a.data_root / ".hf-manifest.json"
    if marker.exists():
        report["hf_commit"] = json.loads(marker.read_text(encoding="utf-8")).get("commit")
    bad = 0
    for cat in a.category or CATEGORIES:
        rows = json.loads((a.data_root / cat / "dataset.json").read_text(encoding="utf-8"))
        if a.id:
            rows = [r for r in rows if str(r["id"]) in set(a.id)]
        log(f"{cat}: {len(rows)} task(s)")
        graded = {}
        if a.only != "sheets":
            graded["xlsx"] = xlsx(cat, rows, a.data_root, a.out)
        if a.only != "xlsx":
            graded["sheets"] = sheets(cat, rows, a.data_root, a.links, a.out, a.offline)
        entry = {"tasks": len(rows)}
        for grader, per_task in graded.items():
            exc = exceptions(per_task, grader)
            entry[grader] = {"golden_pass": sum(1 for r in per_task.values()
                                                if (r.get("golden") or {}).get("score") == 1.0),
                             "input_fail": sum(1 for r in per_task.values()
                                               if (r.get("input") or {}).get("score") == 0.0),
                             **{k: v for k, v in exc.items() if v}}
            bad += len(exc["golden_not_passing"]) + len(exc["input_passing"]) + len(exc["not_graded"])
        if len(graded) == 2:
            differ = []
            for tid in graded["xlsx"]:
                x, s = graded["xlsx"][tid], graded["sheets"].get(tid, {})
                for role in ("golden", "input"):
                    xs, ss = (x.get(role) or {}).get("score"), (s.get(role) or {}).get("score")
                    if xs is not None and ss is not None and xs != ss:
                        differ.append({"id": tid, "role": role, "xlsx": xs, "sheets": ss,
                                       "known_differences": len((s.get(role) or {}).get("known_differences", []))})
            entry["verdicts_differ"] = differ
        report["categories"][cat] = entry
        jsave(a.out / "selftest_tasks.json", {**(json.loads((a.out / "selftest_tasks.json").read_text("utf-8"))
                                                 if (a.out / "selftest_tasks.json").exists() else {}),
                                              cat: graded})
    report["exceptions"] = bad
    jsave(a.out / "selftest.json", report)
    for cat, e in report["categories"].items():
        line = [f"{cat}: {e['tasks']} task(s)"]
        for grader in ("xlsx", "sheets"):
            if grader in e:
                g = e[grader]
                line.append(f"{grader} golden pass {g['golden_pass']}, input fail {g['input_fail']}"
                            + "".join(f", {k.replace('_', ' ')} {len(v)}" for k, v in g.items() if isinstance(v, list)))
        if "verdicts_differ" in e:
            line.append(f"verdicts differ {len(e['verdicts_differ'])}")
        print(" | ".join(line))
    print(f"exceptions: {bad}; report {a.out / 'selftest.json'}")
    return 1 if bad else 0
