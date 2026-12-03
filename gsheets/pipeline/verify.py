"""Engine check: every formula cell of a converted Sheet against the engine's full recalculation of its xlsx.

Three comparisons per file (verify.json):
    Sheets vs <engine>-recalc         the verdict
    Sheets vs cached                  where the xlsx holds a cached value
    <engine>-recalc vs cached         where the engine itself changes the stored answer

Not counted as mismatches: blank vs 0 (=A1 on an empty cell), the same error under another code, volatile functions,
float residue under 1e-7, and cells in or reading a loop of a model whose iteration is off (no engine can compute
them). Data Table result cells are values in the Sheet by design, so they are not "lost" formulas.
"""

from __future__ import annotations

import re
from pathlib import Path

from gsheets.engine import xlsxpatch

from .common import SOFT_KINDS, jsave
from .compare import classify, compare, read_workbook

TABLE_RE = re.compile(r"^=?\s*TABLE\(", re.I)
MAX_ROWS = 5000


def verify_file(eng, sheets, src: Path, sheet_id: str, work: Path) -> dict:
    from gsheets.convert.cycles import loop_affected
    from gsheets.convert.google import read_sheets

    main = f"Sheets vs {eng.name}-recalc"
    formulas, cached = read_workbook(src)
    fcells = sorted(formulas)
    _, recalc = read_workbook(eng.recalc(src, work / "recalc"))
    got = read_sheets(sheets, sheet_id)
    got_f = read_sheets(sheets, sheet_id, render="FORMULA")
    tables = {k for k in fcells if formulas[k] == "<DataTableFormula>" or TABLE_RE.match(str(formulas[k]))}
    lost = [k for k in fcells if k not in tables and not str(got_f.get(k, "")).startswith("=")]
    in_loops = set() if xlsxpatch.calc_settings(src)[0] else loop_affected(formulas)
    res = {"engine": eng.name, "sheet_id": sheet_id, "formula_cells": len(fcells), "datatable_cells": len(tables),
           "loop_cells": len(in_loops), "cached_values": sum(1 for k in fcells if k in cached),
           "formulas_lost": len(lost), "formulas_lost_examples": [f"{s}!{c} {str(formulas[(s, c)])[:80]}"
                                                                  for s, c in lost[:20]]}
    rows = []
    checks = [(main, recalc, got, False), ("Sheets vs cached", cached, got, True),
              (f"{eng.name}-recalc vs cached", cached, recalc, True)]
    for label, ref, val, need in checks:
        s, r = compare(fcells, ref, val, formulas, label, ref_needs_value=need)
        classify(r, in_loops if label.startswith("Sheets") else frozenset())
        kinds = {}
        for x in r:
            kinds[x["kind"]] = kinds.get(x["kind"], 0) + 1
        res[label] = {"compared": s["compared"], "mismatches": sum(v for k, v in kinds.items() if k not in SOFT_KINDS),
                      "kinds": kinds}
        rows += r[:MAX_ROWS]
    res["main"] = main
    res["unverified"] = res[main]["compared"] == 0 and len(fcells) > 0
    res["rows"] = rows
    jsave(work / "verify.json", res)
    return res


def mismatched_cells(res: dict) -> set[str]:
    return {f"{r['sheet']}!{r['cell']}" for r in res.get("rows", [])
            if r["compare"] == res["main"] and r["kind"] not in SOFT_KINDS}
