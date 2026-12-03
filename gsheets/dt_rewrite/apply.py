"""Data Table rewrite, step 3: write an agent's rewrite.json into a copy of the workbook.

    uv run python -m gsheets.dt_rewrite.apply WORKDIR        # WORKDIR/{original.xlsx, brief.json, rewrite.json} → rewritten.xlsx

rewrite.json: {"<sheet>!<ref>": {"status": "rewritten" | "skip", "reason": "...",
                                 "cells": {"H60": "=LET(...)", ...}, "array": true}}

"array": true stores each result cell as a single-cell array formula (<f t="array" ref="H60">). Use it when a
formula does range arithmetic outside an array function (SUM(r1*r2), TOROW(a*b), MMULT of such products):
Excel evaluates it either way, but Google Sheets only evaluates it as an array inside ARRAYFORMULA, which is what
its import makes of an array formula. Without it Sheets answers #VALUE! (implicit intersection).

Only the sheet XML of a rewritten table changes: the <f t="dataTable" …/> is removed and each
result cell gets an ordinary <f>. Cached values stay (Excel and Sheets recalculate on load).
Formulas are stored the way Excel writes them: functions newer than Excel 2007 get "_xlfn."
and LET/LAMBDA parameter names get "_xlpm.". A skipped table is left as it is.
"""
import html
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path

from ..convert.datatables import _cell, cells_of, sheet_parts
from ..engine.xlsxpatch import stored_formula


def stored(formula):
    """'=LET(x,…)' → 'LET' text as Excel stores it in the file: '_xlfn.LET(_xlpm.x,…)' (no '=')."""
    return stored_formula(formula)


def cell_re(prefix, a1):
    return re.compile(rf'<{prefix}c\b(?=[^>]*\br="{a1}")[^>]*?(?:/>|>.*?</{prefix}c>)', re.S)


def patch_cell(xml, prefix, a1, f_text, array=False):
    """xml with cell a1's formula set to f_text (any dataTable/old formula removed); array=True stores it as a
    single-cell array formula."""
    m = cell_re(prefix, a1).search(xml)
    attrs = f' t="array" ref="{a1}"' if array else ""
    f_el = f"<{prefix}f{attrs}>{html.escape(f_text, quote=False)}</{prefix}f>"
    if not m:
        raise ValueError(f"cell {a1} not in the sheet XML")  # Data Table result cells always exist
    c = m.group(0)
    if c.endswith("/>"):
        open_tag = c[:-2] + ">"
        inner = ""
    else:
        open_tag = c[:c.index(">") + 1]
        inner = c[len(open_tag):-len(f"</{prefix}c>")]
    inner = re.sub(rf"<{prefix}f\b[^>]*?(?:/>|>.*?</{prefix}f>)", "", inner, flags=re.S)
    inner = re.sub(rf"<{prefix}is>.*?</{prefix}is>", "", inner, flags=re.S)
    # a cached inline/shared string can't carry a formula; drop the type so Excel recalculates
    if re.search(r'\bt="(?:s|inlineStr)"', open_tag):
        open_tag = re.sub(r'\s+t="(?:s|inlineStr)"', "", open_tag)
        inner = re.sub(rf"<{prefix}v>.*?</{prefix}v>", "", inner, flags=re.S)
    return xml[:m.start()] + open_tag + f_el + inner + f"</{prefix}c>" + xml[m.end():]


def apply(work):
    work = Path(work)
    brief = json.loads((work / "brief.json").read_text(encoding="utf-8"))
    rewrite = json.loads((work / "rewrite.json").read_text(encoding="utf-8"))
    src, dst = work / "original.xlsx", work / "rewritten.xlsx"
    by_sheet, log = {}, []
    for t in brief["tables"]:
        k = f"{t['sheet']}!{t['ref']}"
        r = rewrite.get(k)
        if not r or r.get("status") != "rewritten":
            log.append({"table": k, "applied": False, "status": (r or {}).get("status", "missing")})
            continue
        want = {a1 for row in cells_of(t["ref"]) for a1 in row}
        got = {a1.replace("$", "").upper(): f for a1, f in r["cells"].items()}
        if set(got) != want:
            raise ValueError(f"{k}: rewrite covers {sorted(set(got) ^ want)} wrongly (must be exactly the result block)")
        by_sheet.setdefault(t["sheet"], []).append((k, t["ref"], {a1: stored(f if f.startswith("=") else "=" + f) for a1, f in got.items()},
                                                    bool(r.get("array"))))
    with zipfile.ZipFile(src) as zin:
        parts = dict(sheet_parts(zin))
        patched = {}
        for sheet, items in by_sheet.items():
            part = parts[sheet]
            xml = zin.read(part).decode("utf-8")
            prefix = re.match(r"(?s).*?<(\w+:)?worksheet\b", xml).group(1) or ""
            for k, ref, cells, array in items:
                n = len(re.findall(rf'<{prefix}f\b[^>]*\bt="dataTable"[^>]*\bref="{ref}"', xml))
                for a1 in sorted(cells, key=lambda a: _cell(a)):
                    xml = patch_cell(xml, prefix, a1, cells[a1], array)
                log.append({"table": k, "applied": True, "cells": len(cells), "removed_dataTable": n, "array": array,
                            "longest": max(len(f) for f in cells.values())})
            patched[part] = xml.encode("utf-8")
        tmp = dst.with_suffix(".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = patched.get(info.filename)
                zout.writestr(info, data if data is not None else zin.read(info.filename))
    shutil.move(tmp, dst)
    (work / "apply.json").write_text(json.dumps(log, indent=1), encoding="utf-8")
    return log


if __name__ == "__main__":
    for line in apply(sys.argv[1]):
        print(json.dumps(line))
