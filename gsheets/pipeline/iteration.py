"""Give every converted Sheet that iterates the pipeline's iteration setting, and record every Sheet written.

    uv run python -m gsheets pipeline iteration [--category C] [--id ID] [--only REGEX] [--dry-run]
    uv run python -m gsheets pipeline iteration --verify [--only REGEX]
    uv run python -m gsheets pipeline iteration --undo [--only REGEX] [--dry-run]

The fix step converts every workbook that iterates with one count and threshold (fix.ITERATION: 1,000 iterations
and 1e-7, what the xlsx grader recalculates with). A Sheet converted before that carries its workbook's own setting,
often Excel's defaults of 100 and 0.001. A trial copy inherits it, and a loop the agent's edit reaches then stops
while a balance that should be zero is still above the graders' 1e-6 near-zero band. This command brings such Sheets
up to date in place, under the same ID:
- the Sheets are the inputs and goldens the dataset's google_sheets.json lists, each once;
- a Sheet with iteration off, or at the standard already, is left alone;
- for any other Sheet the values are read, the setting is written, and the values are read again. A graded cell
  that moved, by the Sheets grader's rules, is a problem: the old setting is written back and the Sheet is reported.

Sheets does not recalculate when the setting is written. A loop iterates again, to the new threshold, when one of its
cells is edited (in the Sheet or in a copy of it) and when Sheets next loads the file. So the stored values of a
written Sheet do move later: in a loop that had settled, in the last digits. --verify measures it: for every logged
Sheet it compares the values the Sheet holds now with the Drive revision from before the write, and reports the
graded cells that differ by the grader's rules. Run it some time after the update, not right away. A revision is
read through its xlsx export, which rounds numbers to about ten digits, so moves below one part in a million are
not counted.

Record (<work>/iteration/): changes.jsonl, one line per Sheet written (time, action, Sheet, role, tasks, Drive
revision before the write, old and new setting); status.json, every Sheet looked at and its state; verify.json.
--undo writes the old setting back to the logged Sheets that still hold the new one, logged as action "undo". It
does not bring old values back: for those, restore the logged Drive revision (File > Version history).
"""

from __future__ import annotations

import argparse
import json
import re
import time
from pathlib import Path

from .align import append_log, head_revision, now
from .common import CATEGORIES, DATA_ROOT, WORK, jsave, log
from .fix import ITERATION

LOG_DIR = WORK / "iteration"
PACE = 1.05  # seconds between Sheets: the API allows 60 read requests a minute per user
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EXPORT_NOISE = 1e-6  # a revision's xlsx export rounds to about ten digits: a smaller relative move is not counted


def targets(categories, data_root: Path = DATA_ROOT, ids=None, only=None) -> dict[str, dict]:
    """{Sheet ID: {"category", "roles", "files", "tasks": {task id: answer_position}}} of the listed Sheets."""
    from gsheets import manifest
    out: dict[str, dict] = {}
    for cat in categories:
        if not manifest.links_path(cat, data_root).exists():
            continue
        for tid, t in manifest.load(cat, data_root=data_root)["tasks"].items():
            if ids and tid not in ids:
                continue
            for role, key in manifest.ROLES:
                file = f"{cat}/{t.get(key, '')}"
                if only and not re.search(only, file):
                    continue
                e = out.setdefault(t[f"{role}_sheet_id"], {"category": cat, "roles": set(), "files": set(), "tasks": {}})
                e["roles"].add(role)
                e["files"].add(file)
                e["tasks"][tid] = t.get("answer_position", "")
    return out


def read_setting(sheets, sid) -> tuple[int, float] | None:
    """(maxIterations, convergenceThreshold), or None when the Sheet does not iterate."""
    from gsheets.convert.google import retry
    props = retry(lambda: sheets.spreadsheets().get(
        spreadsheetId=sid, fields="properties(iterativeCalculationSettings)").execute()).get("properties", {})
    s = props.get("iterativeCalculationSettings")
    return (int(s.get("maxIterations", 0)), float(s.get("convergenceThreshold", 0))) if s else None


def write_setting(sheets, sid, setting) -> None:
    from gsheets.convert.google import set_iterative
    set_iterative(sheets, sid, *setting)


def read_values(sheets, sid) -> dict:
    from gsheets.convert.google import read_sheets
    return read_sheets(sheets, sid)


def first_title(sheets, sid) -> str:
    from gsheets.convert.google import retry
    meta = retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="sheets.properties(title,index)").execute())
    tabs = sorted(meta["sheets"], key=lambda s: s["properties"].get("index", 0))
    return tabs[0]["properties"]["title"] if tabs else ""


def standard(setting) -> bool:
    return setting is not None and setting[0] == ITERATION[0] and abs(setting[1] - ITERATION[1]) <= 1e-15


def state(setting) -> str:
    return "off" if setting is None else "standard" if standard(setting) else "update"


def graded_cells(tasks: dict[str, str], first: str) -> set[tuple[str, str]]:
    """(sheet title in lower case, A1) of every cell the tasks grade; an unqualified range is on the first sheet."""
    from gsheets.grader import compare as C
    out = set()
    for answer_position in tasks.values():
        for part in C.split_answer_position(answer_position or ""):
            sheet, rng = C.split_range(part)
            try:
                out |= {((sheet if sheet is not None else first).strip().lower(), a1) for a1 in C.cells_in(rng)}
            except ValueError:
                continue  # a whole row or column: not a range the graders read either
    return out


def moved(before: dict, after: dict, graded: set) -> tuple[int, list[str]]:
    """(cells whose value changed, the graded ones among them that the Sheets grader would call different)."""
    from gsheets.grader import compare as C
    changed = [k for k in before.keys() | after.keys() if before.get(k) != after.get(k)]
    bad = sorted(f"{t}!{c}" for t, c in changed
                 if (t.strip().lower(), c) in graded and not C.values_match(before.get((t, c)), after.get((t, c))))
    return len(changed), bad


def settle(sheets, sid, wait=5, limit=60) -> dict:
    """The Sheet's values once two reads `wait` seconds apart agree (or the last read at `limit`)."""
    t0 = time.time()
    time.sleep(wait)
    a = read_values(sheets, sid)
    while time.time() - t0 < limit:
        time.sleep(wait)
        b = read_values(sheets, sid)
        if b == a:
            return b
        a = b
    return a


def line(action, sid, e, old, new, **extra) -> dict:
    return {"time": now(), "action": action, "category": e["category"], "sheet_id": sid, "roles": sorted(e["roles"]),
            "files": sorted(e["files"]), "task_ids": sorted(e["tasks"]),
            "old": {"maxIterations": old[0], "convergenceThreshold": old[1]},
            "new": {"maxIterations": new[0], "convergenceThreshold": new[1]}, **extra}


def update_one(drive, sheets, sid: str, e: dict, rec: dict, log_dir: Path) -> None:
    """Write the standard to one Sheet and check its values; `rec` is its status entry. Whatever goes wrong once
    the setting is written (a graded cell moved, or the check could not be made) puts the old setting back."""
    cur = e["setting"]
    rev = head_revision(drive, sid)
    before = read_values(sheets, sid)
    graded = graded_cells(e["tasks"], first_title(sheets, sid))
    write_setting(sheets, sid, ITERATION)
    append_log(log_dir, [line("set", sid, e, cur, ITERATION, revision_before=rev)])
    try:
        changed, bad = moved(before, settle(sheets, sid), graded)
        problem = f"{len(bad)} graded cell(s) moved, e.g. {', '.join(bad[:5])}" if bad else None
    except Exception as exc:  # noqa: BLE001
        changed, bad, problem = None, [], f"values not read back: {type(exc).__name__}: {str(exc)[:200]}"
    if problem:
        write_setting(sheets, sid, cur)
        rec.update(state="problem", problem=problem + "; the old setting is back")
        append_log(log_dir, [line("restored", sid, e, ITERATION, cur, revision_before=None, reason=problem)])
    else:
        rec.update(state="updated", setting=list(ITERATION))
    rec.update(cells_moved=changed, graded_cells_moved=len(bad))
    log(f"{sorted(e['files'])[0]}: {cur[0]} / {cur[1]:g} -> {ITERATION[0]} / {ITERATION[1]:g}, "
        f"{changed} cell(s) moved" + (f"; PROBLEM {rec['problem']}" if problem else ""))


def update(drive, sheets, found: dict[str, dict], log_dir: Path = LOG_DIR, dry_run=False) -> dict:
    """Write the standard to every Sheet of `found` whose state is "update". Returns the status document, which is
    also saved after every Sheet written."""
    status = {}
    for sid, e in sorted(found.items(), key=lambda kv: sorted(kv[1]["files"])):
        cur = e["setting"]
        rec = status[sid] = {"category": e["category"], "roles": sorted(e["roles"]), "files": sorted(e["files"]),
                             "task_ids": sorted(e["tasks"]), "state": state(cur),
                             "setting": list(cur) if cur else None}
        if rec["state"] != "update" or dry_run:
            continue
        try:
            update_one(drive, sheets, sid, e, rec, log_dir)
        except Exception as exc:  # noqa: BLE001  (before the write, or the write itself: the next run retries)
            rec.update(state="error", problem=f"{type(exc).__name__}: {str(exc)[:200]}")
            log(f"{sorted(e['files'])[0]}: ERROR {rec['problem']}")
        jsave(Path(log_dir) / "status.json", status)
    return status


def logged(log_dir: Path, only=None) -> dict[str, dict]:
    """{Sheet ID: its last "set" line} of the Sheets that the record left with the new setting."""
    p = Path(log_dir) / "changes.jsonl"
    rows = [json.loads(x) for x in p.read_text(encoding="utf-8").splitlines() if x.strip()] if p.exists() else []
    last = {}
    for r in rows:  # the last line of a Sheet says what the record did to it
        last[r["sheet_id"]] = r
    return {sid: r for sid, r in last.items()
            if r["action"] == "set" and not (only and not any(re.search(only, f) for f in r["files"]))}


def revision_values(drive, sid: str, revision: str) -> dict:
    """{(sheet, A1): value} of a Sheet as a Drive revision holds it, read from the revision's xlsx export. Dates
    come back as serial numbers, like the values the Sheets API returns."""
    import datetime as dt
    import io

    import openpyxl
    from openpyxl.utils.datetime import to_excel

    from gsheets.convert.google import retry
    info = retry(lambda: drive.revisions().get(fileId=sid, revisionId=revision, fields="exportLinks").execute())
    resp, content = drive._http.request(info["exportLinks"][XLSX])
    if resp.status != 200:
        raise RuntimeError(f"the export of revision {revision} answered {resp.status}")
    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True, read_only=True)
    out = {}
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = getattr(c, "value", None)
                    if v is None or v == "":
                        continue
                    out[(ws.title, c.coordinate)] = to_excel(v) if isinstance(
                        v, (dt.datetime, dt.date, dt.time, dt.timedelta)) else v
    finally:
        wb.close()
    return out


def _number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _error(v) -> bool:
    return isinstance(v, str) and v.startswith("#")


def drift(old: dict, new: dict, graded: set) -> dict:
    """How far the values moved between two reads of a Sheet. Numbers and error values are compared; texts are not
    (an export formats some of them differently).
    {"compared", "moved" (numbers apart by more than EXPORT_NOISE), "beyond_tolerance" (cells the Sheets grader would
    call different, error changes included), "graded_beyond_tolerance": [cells], "largest": [[cell, old, new]]}."""
    from gsheets.grader import compare as C

    def code(v):  # the API reads an error back with an explanation: "#NUM! (POWER evaluates to ...)"
        return v.split(" ")[0] if _error(v) else v

    pairs = [(k, code(old.get(k)), code(new.get(k))) for k in old.keys() | new.keys()]
    pairs = [(k, a, b) for k, a, b in pairs
             if (_number(a) or _error(a) or a is None) and (_number(b) or _error(b) or b is None)
             and not (a is None and b is None)]
    moved, beyond = [], []
    for k, a, b in pairs:
        if _number(a) and _number(b):
            if a == b or (abs(a) < C.NEAR_ZERO and abs(b) < C.NEAR_ZERO):
                continue
            rel = abs(a - b) / max(abs(a), abs(b))
            if rel > EXPORT_NOISE:
                moved.append((rel, k, a, b))
                if not C.values_match(a, b):
                    beyond.append(k)
        elif _error(a) or _error(b):
            if a != b:
                beyond.append(k)  # an error appeared, went away or changed its code
        elif not C.values_match(a, b):
            beyond.append(k)  # a number appeared or went away (empty counts as 0)
    moved.sort(key=lambda m: m[0], reverse=True)
    return {"compared": len(pairs), "moved": len(moved), "beyond_tolerance": len(beyond),
            "graded_beyond_tolerance": sorted(f"{t}!{c}" for t, c in beyond if (t.strip().lower(), c) in graded),
            "largest": [[f"{k[0]}!{k[1]}", a, b] for _, k, a, b in moved[:5]]}


def verify(drive, sheets, log_dir: Path = LOG_DIR, data_root: Path = DATA_ROOT, only=None) -> dict:
    """Compare every logged Sheet's values now with the Drive revision from before its setting was written.
    Returns {Sheet ID: {"files", "roles", **drift()} or {"error"}}, also saved as verify.json after every Sheet."""
    from gsheets import manifest
    answers: dict[str, dict] = {}
    out_path = Path(log_dir) / "verify.json"
    result = {}
    for sid, r in sorted(logged(log_dir, only).items(), key=lambda kv: kv[1]["files"]):
        cat = r["category"]
        if cat not in answers:
            answers[cat] = manifest.load(cat, data_root=data_root)["tasks"]
        tasks = {tid: (answers[cat].get(tid) or {}).get("answer_position", "") for tid in r["task_ids"]}
        rec = result[sid] = {"files": r["files"], "roles": r["roles"], "revision_before": r.get("revision_before")}
        try:
            old = revision_values(drive, sid, r["revision_before"])
            rec.update(drift(old, read_values(sheets, sid), graded_cells(tasks, first_title(sheets, sid))))
            bad = rec["graded_beyond_tolerance"]
            log(f"{r['files'][0]}: {rec['moved']} of {rec['compared']} cell(s) moved, {rec['beyond_tolerance']} beyond "
                f"the grader's tolerance" + (f"; GRADED {len(bad)}, e.g. {', '.join(bad[:5])}" if bad else ""))
        except Exception as exc:  # noqa: BLE001
            rec["error"] = f"{type(exc).__name__}: {str(exc)[:200]}"
            log(f"{r['files'][0]}: ERROR {rec['error']}")
        jsave(out_path, result)
        time.sleep(PACE)
    return result


def undo(sheets, log_dir: Path = LOG_DIR, only=None, dry_run=False) -> int:
    """Write the old setting back to every logged Sheet that still holds the standard. Returns how many."""
    n = 0
    for sid, r in sorted(logged(log_dir, only).items(), key=lambda kv: kv[1]["files"]):
        old = (r["old"]["maxIterations"], r["old"]["convergenceThreshold"])
        cur = read_setting(sheets, sid)
        time.sleep(PACE)
        if not standard(cur):
            log(f"{r['files'][0]}: no longer holds the logged setting (left alone)")
            continue
        log(f"{r['files'][0]}: {'would be ' if dry_run else ''}set back to {old[0]} / {old[1]:g}")
        if not dry_run:
            write_setting(sheets, sid, old)
            e = {"category": r["category"], "roles": r["roles"], "files": r["files"], "tasks": dict.fromkeys(r["task_ids"])}
            append_log(Path(log_dir), [line("undo", sid, e, ITERATION, old, revision_before=None)])
        n += 1
    return n


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="gsheets pipeline iteration", description=__doc__.split("\n\n")[0],
                                 formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__.split("\n\n", 2)[2])
    ap.add_argument("--category", action="append", choices=CATEGORIES, help="repeatable; default all")
    ap.add_argument("--id", action="append", help="task id, e.g. 09_05 (repeatable)")
    ap.add_argument("--only", help="regex on the workbook's dataset path, e.g. 'Model #9/'")
    ap.add_argument("--data-root", type=Path, default=DATA_ROOT)
    ap.add_argument("--dry-run", action="store_true", help="list the Sheets and their settings; write nothing")
    ap.add_argument("--undo", action="store_true", help="write the logged old settings back")
    ap.add_argument("--verify", action="store_true",
                    help="compare the logged Sheets' values now with the Drive revision before the write")
    ap.add_argument("--log-dir", type=Path, default=LOG_DIR)
    a = ap.parse_args(argv)
    from gsheets.convert.google import services
    drive, sheets = services()
    if a.verify:
        result = verify(drive, sheets, a.log_dir, a.data_root, a.only)
        bad = {s: r for s, r in result.items() if r.get("graded_beyond_tolerance") or r.get("error")}
        log(f"verify: {len(result)} Sheet(s) compared with the revision before the write; "
            f"{sum(1 for r in result.values() if r.get('moved'))} with cells moved, "
            f"{sum(1 for r in result.values() if r.get('graded_beyond_tolerance'))} with graded cells beyond the "
            f"grader's tolerance, {sum(1 for r in result.values() if r.get('error'))} not compared")
        return 1 if bad else 0
    if a.undo:
        log(f"{undo(sheets, a.log_dir, a.only, a.dry_run)} Sheet(s) {'to set' if a.dry_run else 'set'} back")
        return 0
    found = targets(a.category or CATEGORIES, a.data_root, a.id, a.only)
    log(f"{len(found)} Sheet(s) listed; reading their iteration settings")
    for i, (sid, e) in enumerate(found.items(), 1):
        e["setting"] = read_setting(sheets, sid)
        time.sleep(PACE)
        if i % 100 == 0:
            log(f"{i} of {len(found)} read")
    status = update(drive, sheets, found, a.log_dir, a.dry_run)
    jsave(a.log_dir / f"status{'_dry' if a.dry_run else ''}.json", status)
    count = {}
    for rec in status.values():
        count[rec["state"]] = count.get(rec["state"], 0) + 1
    log("iteration: " + ", ".join(f"{k} {v}" for k, v in sorted(count.items()))
        + (" (dry run: nothing written)" if a.dry_run else ""))
    for rec in status.values():
        if rec["state"] in ("update", "problem", "error"):
            log(f"  {rec['state']}: {rec['files'][0]} ({', '.join(rec['roles'])}; tasks {', '.join(rec['task_ids'][:6])}"
                f"{'…' if len(rec['task_ids']) > 6 else ''}) at {rec['setting'][0]} / {rec['setting'][1]:g}"
                + (f": {rec['problem']}" if rec.get("problem") else ""))
    return 1 if count.get("problem") or count.get("error") else 0
