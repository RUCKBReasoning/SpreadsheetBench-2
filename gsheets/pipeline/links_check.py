"""Check a link bundle (export-links output) against the shared Drive folder and the dataset.

    uv run python -m gsheets pipeline check-links BUNDLE --folder <shared Drive ID> [--data-root DIR] [--out FILE]

For every task of the bundle:
- both Sheet IDs are in the folder at the workbook's dataset path;
- the Sheet's iterative calculation matches its workbook: a workbook that iterates (calcPr iterate, or an applied
  (calcPr) fix row that turns it on) gives a Sheet at fix.ITERATION (1,000 iterations, 1e-7), any other a Sheet with
  iteration off.
For the folder and the bundle:
- no Sheet under the category trees has a path outside the dataset (dropped files are retired);
- every dataset task is in the bundle once;
- manifest.json lists the sha256 of the three google_sheets.json files as they are on disk.
Writes the report to --out (default BUNDLE_check.json next to the bundle). Exit status 0 when nothing is wrong.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from .common import CATEGORIES, DATA_ROOT, DRIVE_NAME, FIXES
from .fix import ITERATION


def calc_iterate(xlsx: Path) -> bool:
    with zipfile.ZipFile(xlsx) as z:
        root = ET.fromstring(z.read("xl/workbook.xml"))
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] == "calcPr":
            return el.get("iterate") in ("1", "true")
    return False


def turned_on() -> set[str]:
    """Dataset keys whose applied (calcPr) fix row turns iteration on."""
    with (FIXES / "edits.csv").open(encoding="utf-8") as fh:
        return {x["file"] for x in csv.DictReader(fh)
                if x.get("cell") == "(calcPr)" and x.get("status") == "applied"
                and "iterate=1" in (x.get("new_formula") or "")}


def sheet_id(url: str) -> str:
    return url.split("/d/", 1)[1].split("/", 1)[0] if "/d/" in url else url


def _iteration(sh, fid: str):
    for attempt in range(5):
        try:
            p = sh.spreadsheets().get(spreadsheetId=fid, fields="properties.iterativeCalculationSettings").execute()
            return p.get("properties", {}).get("iterativeCalculationSettings")
        except Exception:  # noqa: BLE001 - quota: back off
            if attempt == 4:
                raise
            time.sleep(10 * (attempt + 1))


def check(bundle: Path, folder: str, data_root: Path = DATA_ROOT) -> dict:
    from googleapiclient.discovery import build
    from gsheets.auth import credentials
    from gsheets.drive import subfolders, walk
    from .publish import drive_rel
    from .source import select

    cr = credentials("main")
    drv = build("drive", "v3", credentials=cr, cache_discovery=False)
    sh = build("sheets", "v4", credentials=cr, cache_discovery=False)
    items = select(data_root)
    on = turned_on()
    want_rel = {drive_rel(k): k for k in items}
    want_count, want_threshold = ITERATION

    top = subfolders(drv, folder)
    on_drive = {}
    for cat in CATEGORIES:
        name = DRIVE_NAME[cat]
        if name in top:
            for rel, fid in walk(drv, top[name]).items():
                on_drive[f"{name}/{rel}"] = fid
    extra = sorted(p for p in on_drive if p not in want_rel)
    missing = sorted(p for p in want_rel if p not in on_drive)
    id_at = {fid: p for p, fid in on_drive.items()}

    ds = {}  # (cat, id) -> {role: key}
    for k, e in items.items():
        for tid in e["ids"]:
            ds.setdefault((e["cat"], str(tid)), {})[e["kind"]] = k

    problems, counts, checked, seen = [], {"iterating": 0, "off": 0}, 0, set()
    stale = {}
    for cat in CATEGORIES:
        for e in json.loads((bundle / cat / "google_sheets.json").read_text(encoding="utf-8")):
            tid = str(e["id"])
            task = f"{cat}/{tid}"
            if e.get("excel_changed_after_conversion"):
                stale[task] = e["excel_changed_after_conversion"]
            if (cat, tid) in seen:
                problems.append({"task": task, "problem": "listed twice"})
            seen.add((cat, tid))
            roles = ds.get((cat, tid))
            if not roles:
                problems.append({"task": task, "problem": "not a dataset task"})
                continue
            for role in ("input", "golden"):
                key, url = roles.get(role), e.get(role)
                if not key or not url:
                    problems.append({"task": task, "role": role, "problem": "no Sheet link" if key else "no workbook"})
                    continue
                fid, rel = sheet_id(url), drive_rel(key)
                if id_at.get(fid) != rel:
                    problems.append({"task": task, "role": role, "problem": "Sheet not at its path", "sheet": fid,
                                     "at": id_at.get(fid), "path": rel, "path_has": on_drive.get(rel)})
                ics = _iteration(sh, fid)
                checked += 1
                if key in on or calc_iterate(data_root / key):
                    counts["iterating"] += 1
                    got = (ics or {}).get("maxIterations"), (ics or {}).get("convergenceThreshold")
                    if ics is None or got[0] != want_count or abs((got[1] or 0) - want_threshold) > 1e-12:
                        problems.append({"task": task, "role": role, "problem": "iteration setting", "got": ics,
                                         "sheet": fid})
                else:
                    counts["off"] += 1
                    if ics is not None:
                        problems.append({"task": task, "role": role, "problem": "iteration on, workbook has it off",
                                         "got": ics, "sheet": fid})
    absent = sorted(f"{c}/{t}" for (c, t) in ds if (c, t) not in seen)

    files = json.loads((bundle / "manifest.json").read_text(encoding="utf-8")).get("files", {})
    sha_bad = []
    for cat in CATEGORIES:
        rel = f"{cat}/google_sheets.json"
        h = hashlib.sha256((bundle / rel).read_bytes()).hexdigest()
        rec = files.get(rel)
        rec_h = rec.get("sha256") if isinstance(rec, dict) else rec
        if rec_h != h:
            sha_bad.append({"file": rel, "manifest": rec_h, "disk": h})

    return {"bundle": str(bundle), "sheets_checked": checked, "iteration": counts, "tasks_in_bundle": len(seen),
            "dataset_tasks": len(ds), "tasks_absent": absent, "drive_extra_sheets": extra,
            "drive_missing_paths": missing, "manifest_sha_mismatch": sha_bad,
            "excel_changed_after_conversion": stale, "problems": problems}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="gsheets pipeline check-links", description=__doc__.split("\n\n")[0],
                                 formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__.split("\n\n", 1)[1])
    ap.add_argument("bundle", type=Path)
    ap.add_argument("--folder", required=True, help="the shared Drive folder the bundle's Sheets are in")
    ap.add_argument("--data-root", type=Path, default=DATA_ROOT)
    ap.add_argument("--out", type=Path)
    a = ap.parse_args(argv)
    rep = check(a.bundle, a.folder, a.data_root)
    out = a.out or a.bundle.parent / (a.bundle.name + "_check.json")
    out.write_text(json.dumps(rep, indent=1), encoding="utf-8")
    print(json.dumps({k: (len(v) if isinstance(v, (list, dict)) and k != "iteration" else v) for k, v in rep.items()},
                     indent=1))
    print("report:", out)
    bad = rep["problems"] or rep["drive_extra_sheets"] or rep["drive_missing_paths"] or rep["tasks_absent"] \
        or rep["manifest_sha_mismatch"]
    return 1 if bad else 0
