"""Harbor oracle: the golden's edits, applied with openpyxl to the input the agent got, like a perfect agent would.

    python3 apply_edits.py [--with-constants] [--filled-formats-only] SHIPPED_INPUT GOLDEN AGENT_INPUT OUTPUT

By default only the golden's formulas (including data tables), the cells it clears, and its formatting are applied: a
correct answer is formulas over the input's own data, and the verifier recalculates it, so no number or text is copied
from the golden. --with-constants also writes the golden's plain values (every content difference).
--filled-formats-only copies formatting only onto cells the golden fills: Financial_Model and Template inputs have
the default format on every empty cell (harbor/sanitize_input.py), so against the golden every empty cell differs
in format, and an agent would format the cells it fills, not the blanks. Debugging runs without it: its inputs keep
their formats and the grader compares font colour on empty cells too.

The edits are what the grader looks at and an agent would change: cell contents that really differ, formatting
(font colour, bold/italic, fill, number format), sheets the golden adds or drops, merged ranges, and defined names. A difference that is only a
LibreOffice re-save (numbers rounded to 15 digits, formula spelling such as _xlfn. or TRUE(), restyled cells) is not
an edit: the HF goldens went through LibreOffice, the inputs did not. Handing in the golden itself only checks
the golden against itself; this checks that a correct answer, saved as an agent saves it, scores 1.
"""

import gc
import math
import os
import re
import sys
import tempfile
import zipfile
from copy import copy
from xml.etree.ElementTree import ParseError

import openpyxl
from openpyxl.cell.cell import MergedCell


def load(path):
    try:
        return openpyxl.load_workbook(path)
    except ParseError:
        # Some shipped workbooks (Financial_Model 06) carry a docProps/core.xml openpyxl cannot parse; it holds only
        # document metadata, so read a copy without it.
        fd, tmp = tempfile.mkstemp(suffix=".xlsx")
        os.close(fd)
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename != "docProps/core.xml":
                    zout.writestr(item, zin.read(item.filename))
        try:
            return openpyxl.load_workbook(tmp)
        finally:
            os.remove(tmp)


def cells(ws):
    # Only the cells stored in the file: iter_rows() would create every cell of the used range.
    return dict(ws._cells)


def same(a, b):
    if hasattr(a, "text") and hasattr(b, "text"):  # ArrayFormula objects compare by identity
        return one_cell(a.ref) == one_cell(b.ref) and same(a.text, b.text)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-12)
    if isinstance(a, str) and isinstance(b, str) and a.startswith("=") and b.startswith("="):
        return spelling(a) == spelling(b)
    return a == b


def one_cell(ref):
    a, _, b = str(ref).partition(":")
    return a if b in ("", a) else str(ref)  # LibreOffice writes a one-cell array as "A1:A1"


def spelling(formula):
    f = formula.upper().replace("_XLFN.", "").replace("=+", "=", 1)  # $ anchors kept: a Debugging bug class
    return re.sub(r"\b(TRUE|FALSE)\(\)", r"\1", f)


def is_formula(v):
    return (isinstance(v, str) and v.startswith("=")) or hasattr(v, "text") or type(v).__name__ == "DataTableFormula"


def fmt(cell):
    """The formatting an agent would set: font colour, bold/italic, fill colour, number format."""
    if cell is None:
        return None
    fill = cell.fill
    fg = fill.fgColor if fill is not None and fill.fill_type == "solid" else None
    fill_key = None if fg is None else (fg.type, fg.rgb if fg.type == "rgb" else fg.theme if fg.type == "theme" else fg.indexed, fg.tint)
    font = cell.font
    return (color(cell), bool(font and font.b), bool(font and font.i), fill_key, cell.number_format)


def color(cell):
    c = cell.font.color if cell is not None and cell.font is not None else None
    key = None if c is None else (c.type, c.rgb if c.type == "rgb" else c.theme if c.type == "theme" else c.indexed, c.tint)
    return None if key == ("theme", 1, 0.0) else key  # theme 1 = the default text colour, which LibreOffice writes out


def diff(shipped_path, golden_path, with_constants=False, filled_formats_only=False):
    """Every edit that turns the shipped input into the golden. Only these two workbooks are open here; the agent's
    input is opened after they are freed (three copies of the largest models do not fit in a verifier's memory)."""
    shipped, golden = load(shipped_path), load(golden_path)
    edits = {"drop": [n for n in shipped.sheetnames if n not in golden.sheetnames], "sheets": [], "names": {}, "unnames": []}
    for gws in golden.worksheets:
        if not hasattr(gws, "iter_rows"):  # chartsheet
            continue
        new = gws.title not in shipped.sheetnames
        sws = None if new else shipped[gws.title]
        gm = {str(r) for r in gws.merged_cells.ranges}
        sm = set() if new else {str(r) for r in sws.merged_cells.ranges}
        values, styles = [], []
        g, s = cells(gws), ({} if new else cells(sws))
        for key in g.keys() | s.keys():
            gc_, sc = g.get(key), s.get(key)
            gv = gc_.value if gc_ is not None else None
            sv = sc.value if sc is not None else None
            # Without --with-constants: the golden's formulas, and cells it clears (removing a stray value is a fix,
            # not a copied number).
            if (new or not same(gv, sv)) and (with_constants or is_formula(gv) or gv is None):
                values.append((key, gv))
            if gc_ is not None and (new or fmt(gc_) != fmt(sc)) and not (filled_formats_only and gv is None):
                styles.append((key, copy(gc_.font), copy(gc_.fill), gc_.number_format))
        edits["sheets"].append((gws.title, sorted(sm - gm), sorted(gm - sm), values, styles))
    for name, dn in golden.defined_names.items():
        sdn = shipped.defined_names.get(name)
        if sdn is None or sdn.value != dn.value:
            edits["names"][name] = copy(dn)
    edits["unnames"] = [n for n in shipped.defined_names if n not in golden.defined_names]
    return edits


def main(shipped_path, golden_path, agent_input_path, output_path, with_constants=False, filled_formats_only=False):
    edits = diff(shipped_path, golden_path, with_constants, filled_formats_only)
    gc.collect()
    out = load(agent_input_path)
    n = 0
    for name in edits["drop"]:
        if name in out.sheetnames:
            del out[name]
            n += 1
    for title, unmerge, merge, values, styles in edits["sheets"]:
        if title not in out.sheetnames:
            out.create_sheet(title)
        ows = out[title]
        have = {str(r) for r in ows.merged_cells.ranges}
        for rng in unmerge:  # merges the golden removed
            if rng in have:
                ows.unmerge_cells(rng)
                n += 1
        for key, value in values:
            if isinstance(ows.cell(*key), MergedCell):  # covered by a merge the golden does not have here
                for rng in list(ows.merged_cells.ranges):
                    if key[0] in range(rng.min_row, rng.max_row + 1) and key[1] in range(rng.min_col, rng.max_col + 1):
                        ows.unmerge_cells(str(rng))
            ows.cell(*key).value = value
            n += 1
        for key, font, fill, number_format in styles:
            oc = ows.cell(*key)
            if isinstance(oc, MergedCell):
                continue
            # The golden's colour, weight and slant on the agent's own font (name and size stay as the input has them)
            f = copy(oc.font)
            f.color, f.b, f.i = font.color, font.b, font.i
            oc.font = f
            oc.fill = fill
            oc.number_format = number_format
            n += 1
        have = {str(r) for r in ows.merged_cells.ranges}
        for rng in merge:  # merges the golden added
            if rng not in have:
                ows.merge_cells(rng)
                n += 1
    for name, dn in edits["names"].items():
        out.defined_names[name] = dn
        n += 1
        # LibreOffice's recalc of the agent's input turns a broken global name into a broken copy on every sheet
        # (Debugging 04_03: Mil), which would shadow the name the golden fixes.
        for ows in out.worksheets:
            if name in ows.defined_names and "#REF!" in (ows.defined_names[name].value or ""):
                del ows.defined_names[name]
                n += 1
    for name in edits["unnames"]:
        if name in out.defined_names:
            del out.defined_names[name]
            n += 1
    out.save(output_path)
    print(f"applied {n} edit(s)")


if __name__ == "__main__":
    args = sys.argv[1:]
    flags = {"--with-constants", "--filled-formats-only"}
    main(*[a for a in args if a not in flags][:4], with_constants="--with-constants" in args,
         filled_formats_only="--filled-formats-only" in args)
