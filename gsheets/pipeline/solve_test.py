"""Solve test: is a task solvable in its converted Sheets?

The golden's fix is applied to a copy of the input Sheet, the way the Harbor oracle applies it to the xlsx
(harbor/oracle/apply_edits.py), and the copy's values are graded with the benchmark's own grader
(evaluation/evaluation.py) against the engine's recalculation of the input and golden workbooks.

Variants, each on its own copy of the input Sheet in <parent>/solve_test:
    formulas      the golden's formulas as the converter wrote them in the golden Sheet, and the cells the golden
                  clears; Data Table blocks come whole from the golden Sheet (its rewritten formulas)    must pass
    edits         the same, with every constant the golden types                                         must pass
    unchanged     the input Sheet as it is                                                               must fail
    blank-tables  formulas, then every Data Table cell cleared (goldens with a Data Table only)          must fail

Grading is by value: every graded cell must match, which is stricter than the benchmark's 99.8% regression rule, and
Data Table cells are compared by value too. Formatting is not replayed, because nothing of it is graded by value.

Not a fault of the Sheet (verdict()):
- formulas fails only in cells the golden types as constants, or it fails while edits passes: the formulas-only fix
  leaves typed values out, like the benchmark's own formulas oracle;
- unchanged passes and the engine's own recalculation of the input passes too: the planted error cannot be seen by
  value (a font colour, for example).

The golden Sheet itself is graded as the answer first (the "ceiling"): if that fails, no fix can pass.

The pipeline runs the test after the edit test for the inputs listed under "solve_gate" in
fixes/known_differences.json, and for every task with --solve-test.
The converted Sheets are never edited: every variant works on a copy.
"""

from __future__ import annotations

import datetime as dt
import importlib.util
import re
import sys
import time
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.utils.datetime import to_excel

from .common import ROOT, jsave

VARIANTS = ("formulas", "edits", "unchanged")
EXPECT = {"formulas": True, "edits": True, "unchanged": False, "blank-tables": False}
STORAGE_PREFIX = re.compile(r"_xl(?:fn|ws|pm)\.", re.I)  # Excel's file spelling; Sheets answers #NAME? to it
PACE = 1.1  # seconds between value writes (the Sheets API's per-minute write quota)
_modules: dict = {}


def _load(name: str, path: Path):
    if name not in _modules:
        spec = importlib.util.spec_from_file_location(f"ssb_{name}", path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _modules[name] = mod
    return _modules[name]


def oracle():
    """harbor/oracle/apply_edits.py, the code the Harbor oracle runs: its diff() is the golden's fix."""
    return _load("apply_edits", ROOT / "harbor" / "oracle" / "apply_edits.py")


def grader():
    """evaluation/evaluation.py, the benchmark's grader."""
    folder = str(ROOT / "evaluation")
    if folder not in sys.path:
        sys.path.insert(0, folder)  # it imports its sibling modules by name
    return _load("evaluation", ROOT / "evaluation" / "evaluation.py")


def a1(key) -> str:
    """(row, column) -> "B3"."""
    return f"{get_column_letter(key[1])}{key[0]}"


def serial(v):
    """A date or time as the serial number the cell holds; anything else unchanged."""
    return to_excel(v) if isinstance(v, (dt.datetime, dt.date, dt.time, dt.timedelta)) else v


# ---------------------------------------------------------------- the fix, in Sheets terms
def deltas(inp, gold) -> tuple[dict, dict]:
    """(the formulas-only fix, the fix with constants): apply_edits.diff() of the input and golden workbooks."""
    diff = oracle().diff
    return diff(str(inp), str(gold), with_constants=False), diff(str(inp), str(gold), with_constants=True)


def changed_cells(edits: dict) -> set[str]:
    """"Sheet!A1" of every cell whose content the fix changes."""
    return {f"{title}!{a1(key)}" for title, _unmerge, _merge, values, _styles in edits["sheets"] for key, _v in values}


def fix_cells(inp, gold) -> set[str]:
    """"Sheet!A1" of every cell the golden's fix rewrites in the input: where the task's planted error sits."""
    return changed_cells(oracle().diff(str(inp), str(gold), with_constants=True))


def build(edits: dict, tables: list, golden_f: dict) -> tuple[dict, dict, list]:
    """The fix as writes to a Sheet: ({(sheet, A1): formula, or "" to clear}, {(sheet, A1): constant}, structure).

    edits: apply_edits.diff() of the input and golden workbooks. tables: the golden workbook's Data Tables.
    golden_f: the golden Sheet's formulas, {(sheet, A1): "=..."}. A formula is written as the converter wrote it in
    the golden Sheet (functions Sheets lacks are already rewritten there), and a Data Table block is written whole
    from it: the input's own block would not follow a changed model. structure: ("deleteSheet", title),
    ("unmerge", title, range) and ("merge", title, range)."""
    from gsheets.convert.datatables import cells_of

    is_formula = oracle().is_formula
    table_cells = {(t["sheet"], c) for t in tables for row in cells_of(t["ref"]) for c in row}
    user, raw = {}, {}
    struct = [("deleteSheet", name) for name in edits["drop"]]
    for title, unmerge, merge, values, _styles in edits["sheets"]:
        struct += [("unmerge", title, rng) for rng in unmerge] + [("merge", title, rng) for rng in merge]
        for key, gv in values:
            c = a1(key)
            if (title, c) in table_cells:
                continue
            if gv is None:
                user[(title, c)] = ""
            elif is_formula(gv):
                gs = golden_f.get((title, c))
                if isinstance(gs, str) and gs.startswith("="):
                    user[(title, c)] = gs
                else:  # no formula there in the golden Sheet: the workbook's own, without the storage prefixes
                    text = STORAGE_PREFIX.sub("", gv.text if hasattr(gv, "text") else str(gv))
                    user[(title, c)] = text if text.startswith("=") else "=" + text
            else:
                raw[(title, c)] = serial(gv)
    for t in tables:
        for row in cells_of(t["ref"]):
            for c in row:
                gs = golden_f.get((t["sheet"], c))
                if isinstance(gs, str) and gs.startswith("="):
                    user[(t["sheet"], c)] = gs
    return user, raw, struct


def grid(sheet_id: int, rng: str) -> dict:
    """"B2:C5" on a sheet -> the Sheets API's GridRange."""
    first, _, last = rng.replace("$", "").partition(":")
    (c0, r0), (c1, r1) = coordinate_from_string(first), coordinate_from_string(last or first)
    return {"sheetId": sheet_id, "startRowIndex": r0 - 1, "endRowIndex": r1,
            "startColumnIndex": column_index_from_string(c0) - 1, "endColumnIndex": column_index_from_string(c1)}


def covering(merges: list, cells) -> list:
    """The merged ranges (GridRanges) that cover one of `cells` ((row, column), 0-based) other than as their first
    cell: a value written there would be lost."""
    return [m for m in merges
            if any(m["startRowIndex"] <= r < m["endRowIndex"] and m["startColumnIndex"] <= c < m["endColumnIndex"]
                   and (r, c) != (m["startRowIndex"], m["startColumnIndex"]) for r, c in cells)]


def apply(sheets, sid: str, user: dict, raw: dict, struct: list) -> list[str]:
    """Write a fix into the Sheet `sid`, in apply_edits.py's order: sheets the golden drops or adds, the golden's
    unmerges, any merge over a cell about to be written, the values, then the golden's new merges. Returns the
    ranges unmerged for a write."""
    from gsheets.convert.google import retry, sheet_range

    def meta(fields):
        return retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields=fields).execute())["sheets"]

    def batch(reqs, size=2000):
        for i in range(0, len(reqs), size):
            part = reqs[i:i + size]
            retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": part}).execute())

    def sheet_ids():
        return {s["properties"]["title"]: s["properties"]["sheetId"] for s in meta("sheets.properties(sheetId,title)")}

    ids = sheet_ids()
    writes = list(user) + list(raw)
    reqs = [{"deleteSheet": {"sheetId": ids[op[1]]}} for op in struct if op[0] == "deleteSheet" and op[1] in ids]
    reqs += [{"addSheet": {"properties": {"title": t}}} for t in sorted({t for t, _ in writes} - set(ids))]
    if reqs:
        batch(reqs)
        ids = sheet_ids()
    batch([{"unmergeCells": {"range": grid(ids[op[1]], op[2])}}
           for op in struct if op[0] == "unmerge" and op[1] in ids])
    targets = defaultdict(set)
    for title, cell in writes:
        col, row = coordinate_from_string(cell)
        targets[title].add((row - 1, column_index_from_string(col) - 1))
    unmerged, reqs = [], []
    for s in meta("sheets(properties(sheetId,title),merges)"):
        title = s["properties"]["title"]
        for m in covering(s.get("merges", []), targets.get(title, ())):
            reqs.append({"unmergeCells": {"range": m}})
            unmerged.append(f"{title}!{get_column_letter(m['startColumnIndex'] + 1)}{m['startRowIndex'] + 1}:"
                            f"{get_column_letter(m['endColumnIndex'])}{m['endRowIndex']}")
    batch(reqs)
    for option, cells in (("RAW", raw), ("USER_ENTERED", user)):
        items = sorted(cells.items())
        for i in range(0, len(items), 2000):
            data = [{"range": sheet_range(t, c), "values": [[v]]} for (t, c), v in items[i:i + 2000]]
            retry(lambda: sheets.spreadsheets().values().batchUpdate(
                spreadsheetId=sid, body={"valueInputOption": option, "data": data}).execute())
            time.sleep(PACE)
    batch([{"mergeCells": {"range": grid(ids[op[1]], op[2]), "mergeType": "MERGE_ALL"}}
           for op in struct if op[0] == "merge" and op[1] in ids])
    return unmerged


# ---------------------------------------------------------------- grading
def values_xlsx(values: dict, path: Path, order: list[str]) -> Path:
    """A values-only workbook of a Sheet's values {(sheet, A1): value}, sheets in `order`: what the grader reads."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title in dict.fromkeys(list(order) + sorted({t for t, _ in values})):
        wb.create_sheet(title)
    for (title, cell), v in values.items():
        if title not in wb.sheetnames:
            continue
        if isinstance(v, str):
            v = ILLEGAL_CHARACTERS_RE.sub("", v)
            if v.startswith("#"):
                v = v.split(" (")[0]  # Sheets reads an error back with an explanation: "#DIV/0! (Function ...)"
        c = wb[title][cell]
        c.value = v
        if isinstance(v, str) and v.startswith("="):
            c.data_type = "s"  # a text, not a formula
    wb.save(path)
    return path


def recalculated(eng, src, out_dir: Path, cache: dict) -> Path:
    """The engine's full recalculation of a workbook, once per file (several tasks share a golden)."""
    key = str(Path(src).resolve())
    if key not in cache:
        cache[key] = eng.recalc(src, out_dir)
    return cache[key]


def grade(inp_r, gold_r, gold_src, proc, answer_position: str) -> dict:
    """The benchmark's grade of `proc` (a values-only xlsx) by value, against the recalculated input and golden.
    gold_src is the golden as converted: it names the Data Table cells, which are compared by value apart."""
    from gsheets.convert.datatables import cells_of, data_tables

    ev = grader()
    ok, msg, correct, total, reg, mod, cells = ev.compare_workbooks_with_regression(
        str(inp_r), str(gold_r), str(proc), answer_position, emit_cells=True, exclude_datatables=True,
        datatable_source=str(gold_src), datatable_out_source=str(proc))
    fails = cells.get("modification_failures", []) + cells.get("regression_failures", [])
    out = {"pass": bool(ok), "msg": str(msg)[:300], "correct": correct, "total": total,
           "regression": {k: reg.get(k, 0) for k in ("correct", "total")},
           "modification": {k: mod.get(k, 0) for k in ("correct", "total")},
           "failed_cells": [f.get("cell") for f in fails], "failures": fails[:15]}
    tables = data_tables(gold_src)
    if tables:
        gv = openpyxl.load_workbook(gold_r, data_only=True, read_only=True)
        pv = openpyxl.load_workbook(proc, data_only=True, read_only=True)
        try:
            bad, n = [], 0
            for t in tables:
                for row in cells_of(t["ref"]):
                    for c in row:
                        n += 1
                        want = gv[t["sheet"]][c].value
                        got = pv[t["sheet"]][c].value if t["sheet"] in pv.sheetnames else None
                        if not ev.compare_cell_value(want, got):
                            bad.append([t["sheet"], c, want, got])
        finally:
            gv.close()
            pv.close()
        out.update(datatable_cells=n, datatable_bad_count=len(bad), datatable_bad=bad[:10])
        out["pass"] = out["pass"] and not bad
    return out


def verdict(variants: dict) -> str | None:
    """None when the variants' results show a solvable task, else the first reason they don't. variants:
    {name: {"expected_pass", "grade": {"pass"}, ...}} as solve_task() records them."""
    if not variants:
        return "no results"
    edits_ok = bool(((variants.get("edits") or {}).get("grade") or {}).get("pass"))
    for name, r in variants.items():
        if "grade" not in r:
            if not str(r.get("status", "")).startswith("not applicable"):
                return f"{name}: {r.get('status', 'no result')}"
            continue
        want, ok = r.get("expected_pass"), r["grade"]["pass"]
        if want is None or ok == want:
            continue
        if name == "formulas" and (r.get("constants_only") or (r.get("constant_cells") and edits_ok)):
            continue  # the formulas-only fix leaves out typed values, and so their dependents
        if name == "unchanged" and ok and r.get("engine_unchanged_pass"):
            continue  # the planted error is not visible by value: the engine's own input passes too
        return f"{name} {'passed' if ok else 'failed'} (expected {'pass' if want else 'fail'})"
    return None


# ---------------------------------------------------------------- one task
def settle(sheets, sid, wait=10, limit=150):
    from .edit_test import settle as wait_until_stable
    return wait_until_stable(sheets, sid, wait, limit)


def sheet_titles(sheets, sid) -> list[str]:
    from gsheets.convert.google import retry
    meta = retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="sheets.properties.title").execute())
    return [s["properties"]["title"] for s in meta["sheets"]]


def solve_task(eng, drive, sheets, folder_id: str, task_id: str, answer_position: str, inp: Path, gold: Path,
               input_sheet: str, golden_sheet: str, work: Path, name: str | None = None,
               variants: tuple[str, ...] | None = None, recalc: dict | None = None) -> dict:
    """Run the solve test of one task and write <work>/solve.json.

    inp, gold: the workbooks the engine checks against (the fixed copies, Data Tables as Excel has them).
    input_sheet, golden_sheet: the converted Sheets. folder_id: the Drive folder for the variant copies.
    recalc: a cache shared between tasks, {workbook: its recalculated copy}.

    Returns {"task", "engine", "ceiling": grade, "variants": {name: {...}}, "verdict": None or the reason,
    "pass": bool}. "pass" needs the ceiling and the verdict."""
    from gsheets.convert.datatables import cells_of, data_tables
    from gsheets.convert.google import read_sheets, retry

    work.mkdir(parents=True, exist_ok=True)
    recalc = {} if recalc is None else recalc
    name = name or task_id
    inp_r = recalculated(eng, inp, work / "recalc" / "input", recalc)
    gold_r = recalculated(eng, gold, work / "recalc" / "golden", recalc)
    res = {"task": task_id, "engine": eng.name, "input_sheet": input_sheet, "golden_sheet": golden_sheet,
           "variants": {}}

    ceiling = values_xlsx(read_sheets(sheets, golden_sheet), work / "ceiling.xlsx", sheet_titles(sheets, golden_sheet))
    res["ceiling"] = grade(inp_r, gold_r, gold, ceiling, answer_position)

    golden_f = read_sheets(sheets, golden_sheet, render="FORMULA")
    formulas_only, with_constants = deltas(inp, gold)
    tables = data_tables(gold)
    constants = changed_cells(with_constants) - changed_cells(formulas_only)
    if variants is None:
        variants = VARIANTS + (("blank-tables",) if tables else ())
    for variant in variants:
        t0 = time.time()
        r = res["variants"][variant] = {"variant": variant, "expected_pass": EXPECT.get(variant)}
        user, raw, struct = ({}, {}, []) if variant == "unchanged" else \
            build(with_constants if variant == "edits" else formulas_only, tables, golden_f)
        if variant == "blank-tables":
            if not tables:
                r["status"] = "not applicable (no Data Table)"
                continue
            user.update({(t["sheet"], c): "" for t in tables for row in cells_of(t["ref"]) for c in row})
        cp = retry(lambda: drive.files().copy(fileId=input_sheet, supportsAllDrives=True, fields="id,webViewLink",
                                              body={"name": f"{name} {variant}", "parents": [folder_id]}).execute())
        sid = r["copy_id"] = cp["id"]
        r.update(copy_url=cp.get("webViewLink"), writes={"formulas": len(user), "constants": len(raw),
                                                         "structure": len(struct)})
        unmerged = apply(sheets, sid, user, raw, struct)
        if unmerged:
            r["unmerged_for_write"] = unmerged
        values, r["settled"] = settle(sheets, sid)
        proc = values_xlsx(values, work / f"{variant}.xlsx", sheet_titles(sheets, sid))
        r["grade"] = grade(inp_r, gold_r, gold, proc, answer_position)
        if variant == "unchanged" and r["grade"]["pass"]:
            # Does the benchmark tell this input from the golden by value at all? Grade the engine's own input.
            r["engine_unchanged_pass"] = grade(inp_r, gold_r, gold, inp_r, answer_position)["pass"]
        if variant == "formulas":
            failed = [str(c).replace("$", "") for c in r["grade"]["failed_cells"]]
            r["constant_cells"] = len(constants)
            r["constants_only"] = bool(failed) and all(c in constants for c in failed)
        r["seconds"] = round(time.time() - t0)
    res["verdict"] = verdict(res["variants"])
    res["pass"] = res["ceiling"]["pass"] and res["verdict"] is None
    jsave(work / "solve.json", res)
    return res
