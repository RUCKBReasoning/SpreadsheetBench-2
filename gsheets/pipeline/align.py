"""Give every Sheet of a project the same blank-reference wrappers, and record every cell written.

    uv run python -m gsheets pipeline align --drive-folder <category folder ID> --category "Financial Modeling"
                                            [--only REGEX] [--dry-run] [--redo]
    uv run python -m gsheets pipeline align --undo [--only REGEX] [--dry-run]

The converter writes =IF(ISBLANK(r),0,r) for a formula that is just a reference r to a cell empty in that xlsx
(convert/translate.py blank_ref): Sheets shows blank there where Excel shows 0. A cell empty in an input is often filled
in its golden, so the input Sheet has the wrapper and the golden the bare =r, and grading input + edits against the
golden would see a formula difference that isn't one. The wrapper changes nothing when r is filled, so every Sheet of
a project gets it wherever any of them has it:
- a project is spreadsheet/<project> of a category (Debugging inputs sit in <project>/Corrupted Files/: one group);
- a cell holding the bare reference (=r or =+r, same reference text) where a sibling holds the wrapper is rewritten to
  that wrapper; nothing else is written;
- each written Sheet's values on the touched tabs are read before and after; a value change other than blank -> 0 is
  a problem: the rest of that project is left unwritten and reported.

Record (<work>/align/): changes.jsonl, one line per cell written (time, Sheet, Drive revision before the write, cell,
old and new formula, value before and after); CHANGELOG.md rebuilt from it; harmonise.json per project (resumable).
--undo writes the old formulas of the logged cells back, logged as action "undo".
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import time
from collections import defaultdict
from pathlib import Path

from .common import WORK
from .compare import same

WRAP_RE = re.compile(r"=IF\(ISBLANK\((.+)\),0,\1\)")
SHEET = "application/vnd.google-apps.spreadsheet"
FOLDER = "application/vnd.google-apps.folder"
LOG_DIR = WORK / "align"


def now():
    return f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}"


def project_of(drive_rel):
    """'Debugging/spreadsheet/Model #3/Corrupted Files/x' -> 'Debugging/spreadsheet/Model #3'."""
    return "/".join(drive_rel.split("/")[:3])


def walk(drive, folder, prefix=()):
    """[(path tuple, file)] of every file under a Drive folder."""
    from gsheets.convert.google import retry
    out, tok = [], None
    while True:
        r = retry(lambda: drive.files().list(q=f"'{folder}' in parents and trashed=false", pageToken=tok, pageSize=1000,
                                             fields="nextPageToken,files(id,name,mimeType)", supportsAllDrives=True,
                                             includeItemsFromAllDrives=True, corpora="allDrives").execute())
        for f in r["files"]:
            if f["mimeType"] == FOLDER:
                if not f["name"].startswith("replaced_"):
                    out += walk(drive, f["id"], prefix + (f["name"],))
            else:
                out.append((prefix, f))
        tok = r.get("nextPageToken")
        if not tok:
            return out


def groups_from_drive(drive, folder, category):
    groups = defaultdict(dict)
    for prefix, f in walk(drive, folder):
        if f["mimeType"] == SHEET:
            rel = "/".join((category,) + prefix + (f["name"],))
            groups[project_of(rel)][rel] = f["id"]
    return groups


def bare(formula):
    from gsheets.convert.translate import BARE_REF_RE
    m = BARE_REF_RE.match(formula.strip()) if isinstance(formula, str) else None
    return m.group("ref") if m else None


def settled(sheets, sid, only):
    from gsheets.convert.google import read_sheets
    prev = None
    for _ in range(6):
        time.sleep(10)
        cur = read_sheets(sheets, sid, only=only)
        if cur == prev:
            return cur
        prev = cur
    return prev


def head_revision(drive, sid):
    from gsheets.convert.google import retry
    try:
        revs, tok = [], None
        while True:
            r = retry(lambda: drive.revisions().list(fileId=sid, fields="nextPageToken,revisions(id,modifiedTime)",
                                                      pageSize=1000, pageToken=tok).execute())
            revs += r.get("revisions", [])
            tok = r.get("nextPageToken")
            if not tok:
                break
        return revs[-1]["id"] if revs else None
    except Exception as e:  # noqa: BLE001  (the record still has the old formulas)
        return f"unavailable: {type(e).__name__}"


def append_log(log_dir, lines):
    log_dir.mkdir(parents=True, exist_ok=True)
    with open(log_dir / "changes.jsonl", "a", encoding="utf-8") as fh:
        for ln in lines:
            fh.write(json.dumps(ln, default=str) + "\n")


def jsonable(v):
    return v if v is None or isinstance(v, (str, int, float, bool)) else str(v)


def write_changelog(log_dir):
    p = log_dir / "changes.jsonl"
    if not p.exists():
        return
    rows = [json.loads(x) for x in p.read_text(encoding="utf-8").splitlines() if x.strip()]
    per = defaultdict(lambda: {"cells": 0, "blank_to_zero": 0, "other_value_change": 0})
    for r in rows:
        k = (r["action"], r["drive_rel"], r["sheet_id"], r.get("revision_before"), r.get("reason", ""))
        e = per[k]
        e["cells"] += 1
        e["first"] = min(e.get("first", r["time"]), r["time"])
        if r.get("value_before") is None and r.get("value_after") == 0:
            e["blank_to_zero"] += 1
        elif not same(r.get("value_before"), r.get("value_after")):
            e["other_value_change"] += 1
    md = ["# Change record: Sheets written by the blank-reference alignment", "",
          f"{len(rows)} cells in `changes.jsonl` (one line per cell: old and new formula, value before and after). "
          "Restore with `uv run python -m gsheets pipeline align --undo [--only <path regex>]`, or from the Drive "
          "revision named here (File > Version history).", "",
          "| When | Action | Sheet (Drive path) | Cells | Blank -> 0 | Other value change | Revision before | Reason |",
          "|---|---|---|---|---|---|---|---|"]
    for (action, rel, sid, rev, reason), e in sorted(per.items(), key=lambda kv: (kv[1]["first"], kv[0][1])):
        md.append(f"| {e['first']} | {action} | [{rel}](https://docs.google.com/spreadsheets/d/{sid}/edit) | "
                  f"{e['cells']} | {e['blank_to_zero']} | {e['other_value_change']} | {rev} | {reason} |")
    (log_dir / "CHANGELOG.md").write_text("\n".join(md) + "\n", encoding="utf-8")


def harmonise(drive, sheets, groups, log_dir=LOG_DIR, only=None, dry_run=False, redo=False):
    from gsheets.convert.google import read_sheets, write_formulas
    log_dir = Path(log_dir)
    log_dir.mkdir(parents=True, exist_ok=True)
    out_path = log_dir / f"harmonise{'_dry' if dry_run else ''}.json"
    result = json.loads(out_path.read_text(encoding="utf-8")) if out_path.exists() and not dry_run else {}
    for project, files in sorted(groups.items()):
        if only and not re.search(only, project):
            continue
        if project in result and not redo:
            continue
        forms = {rel: read_sheets(sheets, sid, render="FORMULA") for rel, sid in files.items()}
        wraps, conflict, origin = {}, set(), {}
        for rel, f in sorted(forms.items()):
            for k, v in f.items():
                m = WRAP_RE.fullmatch(v) if isinstance(v, str) else None
                if m:
                    origin.setdefault(k, rel.split("/")[-1])
                    if wraps.setdefault(k, m.group(1)) != m.group(1):
                        conflict.add(k)
        rec = {"sheets_in_project": len(files), "wrapped_cells": len(wraps), "conflicts": sorted(map(str, conflict)),
               "sheets": {}, "problem": None}
        for rel, sid in sorted(files.items()):
            patch, other = {}, []
            for k, ref in wraps.items():
                if k in conflict:
                    continue
                v = forms[rel].get(k)
                if bare(v) == ref:
                    patch[k] = (v, f"=IF(ISBLANK({ref}),0,{ref})")
                elif isinstance(v, str) and v.startswith("=") and not WRAP_RE.fullmatch(v):
                    other.append(f"{k[0]}!{k[1]}: {v[:80]}")  # a different formula there: left alone
            r = {"sheet_id": sid, "patched": len(patch), "different_formula_left": len(other), "examples_left": other[:5]}
            if patch and not dry_run and rec["problem"] is None:
                tabs = {t for t, _ in patch}
                rev = head_revision(drive, sid)
                before = read_sheets(sheets, sid, only=tabs)
                write_formulas(sheets, sid, {k: new for k, (old, new) in patch.items()})
                after = settled(sheets, sid, tabs)
                changed = [(k, before.get(k), after.get(k)) for k in sorted(after.keys() | before.keys())
                           if not same(before.get(k), after.get(k))]
                b2z = [c for c in changed if c[0] in patch and c[1] is None and c[2] == 0]
                bad = [c for c in changed if c not in b2z]
                r.update(revision_before=rev, values_changed=len(changed), blank_to_zero=len(b2z),
                         other_changes=[f"{t}!{c}: {b0!r} -> {a0!r}" for (t, c), b0, a0 in bad[:20]])
                ts = now()
                append_log(log_dir, [{"time": ts, "action": "wrap", "category": rel.split("/")[0], "project": project,
                                      "drive_rel": rel, "sheet_id": sid, "revision_before": rev, "tab": t, "cell": c,
                                      "old": old, "new": new, "value_before": jsonable(before.get((t, c))),
                                      "value_after": jsonable(after.get((t, c))),
                                      "reason": f"blank-reference wrapper as in sibling {origin.get((t, c))}"}
                                     for (t, c), (old, new) in sorted(patch.items())])
                if bad:
                    rec["problem"] = f"{rel}: {len(bad)} values changed other than blank -> 0; rest of the project not written"
            elif patch and rec["problem"] is not None:
                r["not_written"] = "an earlier Sheet of the project had a value problem"
            rec["sheets"][rel] = r
            print(f"{project} | {rel.split('/')[-1]}: wrap {len(patch)}"
                  + (f", values changed {r['values_changed']} (blank->0 {r['blank_to_zero']})" if "values_changed" in r else "")
                  + (f", different formula left {len(other)}" if other else "")
                  + (" NOT WRITTEN" if "not_written" in r else ""), flush=True)
        if rec["problem"]:
            print(f"PROBLEM {project}: {rec['problem']}", flush=True)
        result[project] = rec
        out_path.write_text(json.dumps(result, indent=1), encoding="utf-8")
    write_changelog(log_dir)
    total = sum(s["patched"] for r in result.values() for s in r["sheets"].values())
    probs = [p for p, r in result.items() if r["problem"]]
    print(f"alignment: {len(result)} projects, {total} cells {'to wrap' if dry_run else 'wrapped'}, problems {len(probs)}")
    return result


def undo(sheets, log_dir=LOG_DIR, only=None, dry_run=False):
    from gsheets.convert.google import read_sheets, write_formulas
    log_dir = Path(log_dir)
    rows = [json.loads(x) for x in (log_dir / "changes.jsonl").read_text(encoding="utf-8").splitlines() if x.strip()]
    todo = defaultdict(dict)
    for r in rows:
        if r["action"] != "wrap" or (only and not re.search(only, r["drive_rel"])):
            continue
        todo[(r["sheet_id"], r["drive_rel"], r["category"], r["project"])][(r["tab"], r["cell"])] = r
    for (sid, rel, cat, project), cells in sorted(todo.items(), key=lambda kv: kv[0][1]):
        cur = read_sheets(sheets, sid, render="FORMULA", only={t for t, _ in cells})
        restore = {k: r["old"] for k, r in cells.items() if cur.get(k) == r["new"]}
        drift = len(cells) - len(restore)
        print(f"{rel}: {len(restore)} cells {'would be ' if dry_run else ''}restored"
              + (f", {drift} no longer hold the logged wrapper (left alone)" if drift else ""), flush=True)
        if restore and not dry_run:
            write_formulas(sheets, sid, restore)
            ts = now()
            append_log(log_dir, [{"time": ts, "action": "undo", "category": cat, "project": project, "drive_rel": rel,
                                  "sheet_id": sid, "revision_before": None, "tab": t, "cell": c,
                                  "old": cells[(t, c)]["new"], "new": f, "value_before": None, "value_after": None,
                                  "reason": "undo of the logged wrap"} for (t, c), f in sorted(restore.items())])
    write_changelog(log_dir)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="gsheets pipeline align", description=__doc__.split("\n\n")[1],
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--drive-folder", help="a category folder of the converted dataset (Drive ID)")
    ap.add_argument("--category", help="its name as it starts the paths, e.g. Financial Modeling")
    ap.add_argument("--only", help="regex on the project path (undo: on the Sheet's path)")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--redo", action="store_true", help="re-check projects already done")
    ap.add_argument("--undo", action="store_true")
    ap.add_argument("--log-dir", type=Path, default=LOG_DIR)
    a = ap.parse_args(argv)
    from gsheets.convert.google import services
    drive, sheets = services()
    if a.undo:
        return undo(sheets, a.log_dir, a.only, a.dry_run)
    if not (a.drive_folder and a.category):
        ap.error("give --drive-folder and --category (or --undo)")
    harmonise(drive, sheets, groups_from_drive(drive, a.drive_folder, a.category), a.log_dir, a.only, a.dry_run, a.redo)
