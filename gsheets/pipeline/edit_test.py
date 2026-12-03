"""Edit test: does a converted Sheet follow an input edit the way the engine does?

1. Copy the Sheet into <parent>/edit_test (files.copy keeps hidden helper sheets and named ranges); the converted
   Sheet itself is never touched.
2. Pick 3 numeric inputs (the most-referenced constants, spread over sheets, ×1.1; switches, years and dates left out).
3. Engine: write the same values into a copy of the xlsx and recalculate it, and recalculate the unedited file.
4. Sheets: write the values into the copy, wait until two reads 10 s apart agree.
5. Compare every formula cell (Data Table results included). Cells that already differed before the edit are
   counted apart: "new" mismatches are the edit's.

With a rewritten Data Table workbook, pass the original xlsx as `excel_src`: a match then means the rewrite behaves
like Excel's own table.
"""

from __future__ import annotations

import time
from collections import Counter
from pathlib import Path

from gsheets.engine import xlsxpatch

from .common import SOFT_KINDS, jsave
from .compare import choose_edits, classify, compare, date_like, read_workbook, same


def settle(sheets, sid, wait=10, limit=120):
    from gsheets.convert.google import read_sheets
    t0 = time.time()
    time.sleep(wait)
    a = read_sheets(sheets, sid)
    while time.time() - t0 < limit:
        time.sleep(wait)
        b = read_sheets(sheets, sid)
        if b == a:
            return b, True
        a = b
    return a, False


def edit_test(eng, drive, sheets, folder_id: str, excel_src: Path, sheet_id: str, name: str, work: Path) -> dict:
    from gsheets.convert.cycles import loop_affected
    from gsheets.convert.datatables import cells_of, data_tables
    from gsheets.convert.google import read_sheets, retry, sheet_range

    work.mkdir(parents=True, exist_ok=True)
    res = {"engine": eng.name}
    t0 = time.time()
    formulas, values = read_workbook(excel_src)
    tables = {(t["sheet"], a1) for t in data_tables(excel_src) for row in cells_of(t["ref"]) for a1 in row}
    for k in tables:
        formulas.setdefault(k, "<DataTable result>")
    fcells = sorted(formulas)
    edits = choose_edits(formulas, {k: v for k, v in values.items() if not date_like(v)})
    iterate = xlsxpatch.calc_settings(excel_src)[0]
    res.update(edits=edits, formula_cells=len(fcells), datatable_cells=len(tables), iterate=iterate)
    if not edits:
        res["error"] = "no numeric input to edit"
        jsave(work / "edit.json", res)
        return res
    edited = work / f"{excel_src.stem}_edited.xlsx"
    xlsxpatch.set_cells(excel_src, edited, [{"sheet": e["sheet"], "cell": e["cell"], "value": e["new"]} for e in edits])
    _, xl_before = read_workbook(eng.recalc(excel_src, work / "recalc_before"))
    _, xl_after = read_workbook(eng.recalc(edited, work / "recalc_after"))
    cp = retry(lambda: drive.files().copy(fileId=sheet_id, supportsAllDrives=True, fields="id,webViewLink",
                                          body={"name": f"{name} (edit test)", "parents": [folder_id]}).execute())
    sid = res["copy_id"] = cp["id"]
    res["copy_url"] = cp["webViewLink"]
    gs_before = read_sheets(sheets, sid)
    data = [{"range": sheet_range(e["sheet"], e["cell"]), "values": [[e["new"]]]} for e in edits]
    retry(lambda: sheets.spreadsheets().values().batchUpdate(
        spreadsheetId=sid, body={"valueInputOption": "RAW", "data": data}).execute())
    gs_after, res["settled"] = settle(sheets, sid)
    got_f = read_sheets(sheets, sid, render="FORMULA")
    res["edits_landed"] = sum(1 for e in edits if same(gs_after.get((e["sheet"], e["cell"])), e["new"]))
    res["formulas_lost_after_edit"] = sum(1 for k in fcells if k not in tables and not str(got_f.get(k, "")).startswith("="))
    res["moved"] = {"engine": sum(1 for k in fcells if not same(xl_before.get(k), xl_after.get(k))),
                    "sheets": sum(1 for k in fcells if not same(gs_before.get(k), gs_after.get(k)))}
    in_loops = set() if iterate else loop_affected(formulas)
    _, rows = compare(fcells, xl_after, gs_after, formulas, "after edit")
    rows = classify(rows, in_loops)
    _, rows0 = compare(fcells, xl_before, gs_before, formulas, "before edit")
    before = {(x["sheet"], x["cell"]) for x in classify(rows0, in_loops) if x["kind"] not in SOFT_KINDS}
    real = [x for x in rows if x["kind"] not in SOFT_KINDS]
    new = [x for x in real if (x["sheet"], x["cell"]) not in before]
    res.update(kinds=dict(Counter(x["kind"] for x in rows)), real_after=len(real), already_before=len(before),
               new_mismatches=len(new), new_in_datatables=sum(1 for x in new if (x["sheet"], x["cell"]) in tables),
               new_cells=[f"{x['sheet']}!{x['cell']}" for x in new],
               examples=[{k: x.get(k) for k in ("sheet", "cell", "ref", "got", "kind", "formula")} for x in new[:25]],
               seconds=round(time.time() - t0))
    jsave(work / "edit.json", res)
    return res
