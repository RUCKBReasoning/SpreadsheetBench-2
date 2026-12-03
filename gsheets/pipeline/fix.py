"""Fix step: apply the recorded fix rows (gsheets/pipeline/fixes/edits.csv) to a copy of each workbook.

edits.csv columns:
    id, file, sheet, cell, old_formula, new_formula, flag, reason, status, note

- file is the dataset key (<Category>/spreadsheet/...);
- a row whose cell is "(calcPr)" sets iterative calculation: old/new_formula read "iterate=0 count=100 delta=0.001".
  A row that turns iteration on leaves a workbook that already iterates as it is; a row that changes the count or
  delta of an iterating workbook applies when the workbook holds the old settings;
- any other row replaces one cell's formula (or constant) old_formula -> new_formula.

Every workbook that iterates, by its own settings or by a row, leaves the step with one count and delta (ITERATION:
1000 and 1e-7, what the xlsx grader's recalculation uses). The converter copies them to the Sheet and the engine
recalculates the reference with them, so a loop settles to the same depth on both sides and well below the graders'
1e-6 near-zero band. Excel's defaults (100 and 0.001) stop a loop where a zero balance is still 1e-6 or more.

Each row is checked against the workbook first:
- the cell holds new_formula already -> "already applied" (the dataset carries the fix), nothing to do;
- it holds old_formula -> applied;
- anything else -> the file fails the step: the row was written for another version of the file.

Rows with status "rejected" are ignored. The edits are written by the engine (Excel: in the workbook, then a full
rebuild; LibreOffice: patched into the xlsx, then the verifier's recalculation), and afterwards every formula outside
the edited cells must be unchanged.
"""

from __future__ import annotations

import csv
import re
import shutil
from pathlib import Path

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from gsheets.engine import xlsxpatch

from .common import FIXES

CALC = "(calcPr)"
ITERATION = (1000, 1e-07)  # iterateCount and iterateDelta of every workbook that iterates


def load_rows(path: Path = FIXES / "edits.csv") -> dict[str, list[dict]]:
    """{file key: [rows]}, rejected rows left out."""
    out: dict[str, list[dict]] = {}
    if not path.exists():
        return out
    with open(path, encoding="utf-8", newline="") as fh:
        for r in csv.DictReader(fh):
            if (r.get("status") or "").strip().lower() == "rejected":
                continue
            out.setdefault(r["file"], []).append(r)
    return out


def parse_calc(s: str) -> tuple[bool, int, float]:
    a = dict(re.findall(r"(\w+)=([^\s]+)", s or ""))
    return a.get("iterate") in ("1", "true", "True"), int(a.get("count", 100)), float(a.get("delta", 0.001))


def _text(v):
    """A cell's content as text. An array formula is its text and range, a Data Table its definition: openpyxl
    hands both over as objects, which never compare equal between two loads of a file."""
    if isinstance(v, ArrayFormula):
        return f"{v.text} [array {v.ref}]"
    if isinstance(v, DataTableFormula):
        return "<DataTable " + " ".join(f"{k}={x}" for k, x in sorted(vars(v).items()) if x not in (None, False)) + ">"
    return v


def _formula(ws, a1):
    v = _text(ws[a1].value)
    if v is None:
        return ""
    return v if isinstance(v, str) else repr(v) if isinstance(v, float) else str(v)


def _same_formula(a: str, b: str) -> bool:
    norm = lambda s: re.sub(r"\s+", "", str(s or "")).lstrip("=+").upper()  # noqa: E731
    return norm(a) == norm(b)


def _as_edit(sheet, cell, text):
    if isinstance(text, str) and text.startswith("="):
        return {"sheet": sheet, "cell": cell, "formula": text}
    try:
        v = float(text)
        return {"sheet": sheet, "cell": cell, "value": int(v) if v.is_integer() and "." not in text else v}
    except (TypeError, ValueError):
        return {"sheet": sheet, "cell": cell, "value": text or None}


def plan(src: Path, rows: list[dict]) -> tuple[list[dict], tuple | None, list[dict]]:
    """(cell edits to make, calc settings to set or None, per-row results)."""
    edits, calc, results = [], None, []
    wb = openpyxl.load_workbook(src, read_only=False)
    try:
        for r in rows:
            res = {"id": r["id"], "cell": f"{r['sheet']}!{r['cell']}" if r["sheet"] else r["cell"]}
            if r["cell"] == CALC:
                cur, old, new = xlsxpatch.calc_settings(src), parse_calc(r["old_formula"]), parse_calc(r["new_formula"])
                if cur == new or (cur[0] and new[0] and not old[0]):
                    # a row that turns iteration on, and it is on already: the file keeps its own count and delta
                    res["status"] = "already applied"
                elif cur == old or not (cur[0] or old[0]):
                    res["status"] = "applied"
                    calc = new
                else:
                    res["status"] = f"mismatch: calcPr is {cur}, the row expects {old}"
            elif r["sheet"] not in wb.sheetnames:
                res["status"] = f"mismatch: no sheet {r['sheet']!r}"
            else:
                cur = _formula(wb[r["sheet"]], r["cell"])
                if _same_formula(cur, r["new_formula"]):
                    res["status"] = "already applied"
                elif _same_formula(cur, r["old_formula"]):
                    res["status"] = "applied"
                    edits.append(_as_edit(r["sheet"], r["cell"], r["new_formula"]))
                else:
                    res["status"] = f"mismatch: holds {cur[:80]!r}, the row expects {r['old_formula'][:80]!r}"
            results.append(res)
    finally:
        wb.close()
    return edits, calc, results


def formulas(path) -> dict:
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return {(ws.title, c.coordinate): _text(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row
                if getattr(c, "coordinate", None) and (c.data_type == "f" or
                                                      (isinstance(c.value, str) and c.value.startswith("=")))}
    finally:
        wb.close()


def fix_file(eng, src: Path, dst: Path, rows: list[dict]) -> dict:
    """Apply the rows to a copy of src at dst. {"status": "ok"|"failed", "rows": [...], "reason"?}."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    edits, calc, results = plan(src, rows) if rows else ([], None, [])
    bad = [r for r in results if r["status"].startswith("mismatch")]
    if bad:
        return {"status": "failed", "rows": results,
                "reason": f"{len(bad)} fix row(s) don't match the file, e.g. {bad[0]['id']} {bad[0]['status']}"}
    cur = xlsxpatch.calc_settings(src)
    target = calc if calc is not None else cur  # what the rows leave the workbook with
    if target[0] and tuple(target[1:]) != ITERATION:
        target = (True, *ITERATION)
        if cur[0]:  # it iterates already, with other settings; a row that turns iteration on reports itself
            results.append({"id": "iteration-standard", "cell": CALC, "status": "applied",
                            "old": f"count={cur[1]} delta={cur[2]:g}", "new": f"count={ITERATION[0]} delta={ITERATION[1]:g}"})
    if not edits and target[0] == cur[0]:
        # No cell changes and iteration neither switched on nor off: nothing to recalculate. Only the count and
        # delta may differ, which are two attributes of the file.
        shutil.copy2(src, dst)
        if target != cur:
            xlsxpatch.set_calc(dst, dst, *target)
        return {"status": "ok", "rows": results}
    info = eng.rebuild(src, dst, edits, target if target != cur else None)
    before, after = formulas(src), formulas(dst)
    touched = {(e["sheet"], e["cell"].replace("$", "").upper()) for e in edits}
    changed = sorted(k for k in before.keys() | after.keys()
                     if k not in touched and not _same_formula(before.get(k), after.get(k)))
    out = {"status": "ok", "rows": results, "engine": eng.name, **info}
    if changed:
        out.update(status="failed", reason=f"{len(changed)} formula(s) outside the fix rows changed, e.g. "
                                            f"{changed[0][0]}!{changed[0][1]}")
    return out
