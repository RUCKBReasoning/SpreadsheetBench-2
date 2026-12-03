"""Excel what-if data tables for the LibreOffice recalc (used by open_spreadsheet.py's batch script).

LibreOffice turns an Excel data table (<f t="dataTable" r1= r2=>) into MULTIPLE.OPERATIONS/TABLE() formulas. Its
evaluation is wrong in two ways (measured on LibreOffice 26.8.1.1): the body is often the base
case in every cell, and in a circular model the substitution leaks into ORDINARY formulas downstream of the input
cells (Debugging 01: 65 graded cells). So the recalc does what Excel does itself:

  detach(path)  -- before loading: parse every table (Excel anchor, openpyxl's open/close anchor, or LibreOffice's
                   own TABLE()/MULTIPLE.OPERATIONS cells) and delete the table formulas from the file.
  compute(doc, tables, settle) / write(doc, results) -- after the base recalc: for each table, in Excel's order (column by column, the top header
                   read per column, the left header per cell, no restore in between), put the two header values into the two input cells,
                   recalc until settled, read the corner formula; restore the input cells; write the results into
                   the body as constants. Reproduces Excel's cached bodies cell for cell, including the
                   path-dependent ones whose headers reference the input cell (Debugging 02 G10:K14).
"""
import os
import re
import zipfile

_ANCHOR = re.compile(rb'<f t="dataTable"[^>]*?(?:/>|></f>)')
_LO_TABLE = re.compile(rb'<f[^>]*>(?:TABLE|MULTIPLE\.OPERATIONS)\([^<]*</f>')
_CELL_ANCHOR = re.compile(rb'<c\b[^>]*?\br="([A-Z]+[0-9]+)"[^>]*?>\s*<f t="dataTable"([^>]*)')
_CELL_LO = re.compile(rb'<c\b[^>]*?\br="([A-Z]+[0-9]+)"[^>]*?>\s*<f[^>]*>(?:TABLE|MULTIPLE\.OPERATIONS)\(([^<)]*)\)</f>')
_ATTRS = re.compile(r'([\w:]+)="([^"]*)"')
_UNESC = [("&lt;", "<"), ("&gt;", ">"), ("&quot;", '"'), ("&apos;", "'"), ("&amp;", "&")]


def _col(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def _name(c, r):
    out = ""
    while c:
        c, k = divmod(c - 1, 26)
        out = chr(65 + k) + out
    return f"{out}{r}"


def _split(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref.replace("$", ""))
    return _col(m.group(1)), int(m.group(2))


def _sheets(z):
    rels = {}
    for m in re.finditer(r"<Relationship\b((?:\s+[\w:]+=\"[^\"]*\")+)", z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")):
        a = dict(_ATTRS.findall(m.group(1)))
        rels[a.get("Id")] = a.get("Target", "")
    for m in re.finditer(r"<sheet\b((?:\s+[\w:]+=\"[^\"]*\")+)", z.read("xl/workbook.xml").decode("utf-8", "replace")):
        a = dict(_ATTRS.findall(m.group(1)))
        t = rels.get(a.get("r:id"), "")
        name = a.get("name", "")
        for k, v in _UNESC:
            name = name.replace(k, v)
        yield name, (t.lstrip("/") if t.startswith("/") else "xl/" + t)


def _table(sheet, c1, r1, c2, r2, row_input, col_input):
    """Body c1..c2 x r1..r2; corner formula up-left of it; headers in the row above / the column left of it."""
    return dict(sheet=sheet, formula=_name(c1 - 1, r1 - 1), row_input=row_input, col_input=col_input,
                top=[_name(c, r1 - 1) for c in range(c1, c2 + 1)], left=[_name(c1 - 1, r) for r in range(r1, r2 + 1)])


def parse(path):
    """The 2-D what-if tables of an xlsx: [{sheet, formula, row_input, col_input, top, left}]."""
    out = []
    with zipfile.ZipFile(path) as z:
        for sheet, part in _sheets(z):
            if part not in z.namelist():
                continue
            xml = z.read(part)
            for m in _CELL_ANCHOR.finditer(xml):
                a = {k.decode(): v.decode() for k, v in re.findall(rb'(\w+)="([^"]*)"', m.group(2))}
                if a.get("dt2D") != "1" or not a.get("ref"):
                    continue  # ponytail: 1-D tables (none in SpreadsheetBench 2) are detached but not filled
                tl, br = a["ref"].split(":")
                (c1, r1), (c2, r2) = _split(tl), _split(br)
                out.append(_table(sheet, c1, r1, c2, r2, a.get("r1", ""), a.get("r2", "")))
            groups = {}
            for m in _CELL_LO.finditer(xml):
                # MULTIPLE.OPERATIONS(formula; column input cell; column header; row input cell; row header)
                args = [x.strip().replace("$", "") for x in m.group(2).decode().split(",")]
                if len(args) < 5:
                    continue
                groups.setdefault((args[0], args[1], args[3]), []).append(_split(m.group(1).decode()))
            for (formula, col_input, row_input), cells in groups.items():
                cs, rs = [c for c, _ in cells], [r for _, r in cells]
                out.append(_table(sheet, min(cs), min(rs), max(cs), max(rs), row_input, col_input))
    return out


def _body(t):
    return [_name(_split(top)[0], _split(left)[1]) for top in t["top"] for left in t["left"]]


def detach(path):
    """Parse the tables, then remove every table formula from the file and empty the table bodies: only compute()
    fills them, so a table it cannot compute (an input cell an agent deleted) comes out empty, never with values
    stored by whoever saved the file. Returns the parsed tables."""
    tables = parse(path)
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
        bodies = {}
        for sheet, part in _sheets(z):
            for t in tables:
                if t["sheet"] == sheet:
                    bodies.setdefault(part, set()).update(_body(t))
    if not any(_ANCHOR.search(b) or _LO_TABLE.search(b) for i, b in items if i.filename.startswith("xl/worksheets/")):
        return tables

    def empty(m):  # the cell keeps its style, loses its type and content
        return b"<c" + re.sub(rb'\s+t="\w+"', b"", m.group(1)) + b"/>"

    tmp = path + ".dtp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i, b in items:
            if i.filename.startswith("xl/worksheets/"):
                b = _LO_TABLE.sub(b"", _ANCHOR.sub(b"", b))
                for coord in bodies.get(i.filename, ()):
                    b = re.sub(rb'<c(\s[^>]*?\br="' + coord.encode() + rb'"[^>]*?)(?:/>|>.*?</c>)', empty, b, count=1, flags=re.S)
            z.writestr(i, b)
    os.replace(tmp, path)
    return tables


# ---------------------------------------------------------------------------------------------- UNO side
_ERRORS = {532: "#DIV/0!", 519: "#VALUE!", 524: "#REF!", 525: "#NAME?", 503: "#NUM!"}


def _read(cell):
    """(kind, value) of a cell's current content/result: value | string | error | empty."""
    t = cell.Type.value
    if t == "EMPTY":
        return "empty", None
    if t == "FORMULA":
        if cell.getError():
            return "error", cell.getError()
        return ("string", cell.getString()) if cell.FormulaResultType2 == 2 else ("value", cell.getValue())
    return ("string", cell.getString()) if t == "TEXT" else ("value", cell.getValue())


def _write(cell, kind, value):
    if kind == "value":
        cell.setValue(value)
    elif kind == "string":
        cell.setString(value)
    elif kind == "error":
        cell.setFormula("=" + _ERRORS.get(value, "#N/A"))
    else:
        cell.setFormula("")


def compute(doc, tables, settle, log=print):
    """Compute every table like Excel: [(sheet, body cell, (kind, value))]. ``settle()`` recalculates the document
    until its values stop moving (the caller's loop). The input cells are restored afterwards; the caller recalcs
    once more and then stores the results with write()."""
    out = []
    for t in tables:
        try:
            sh = doc.Sheets.getByName(t["sheet"])
            corner = sh.getCellRangeByName(t["formula"])
            rin, cin = sh.getCellRangeByName(t["row_input"]), sh.getCellRangeByName(t["col_input"])
        except Exception as e:  # a table an agent broke (unknown sheet/cell): its body stays as stored
            log(f"[datatable] skipped {t['sheet']}!{t['formula']}: {e}")
            continue
        orig = rin.getFormula(), cin.getFormula()
        # Excel's order (measured against Excel-written bodies whose headers reference an input cell, Debugging 02
        # G10:K14 and Financial_Model 14 K27:O31): column by column, the top header read once per column and the
        # left header per cell, both as they are right now (no restore in between).
        for top in t["top"]:
            top_value = _read(sh.getCellRangeByName(top))
            for left in t["left"]:
                _write(rin, *top_value)
                _write(cin, *_read(sh.getCellRangeByName(left)))
                settle()
                res = _read(corner)
                # Excel shows 0 where the corner formula cell is empty (Financial_Model 14_02: the corner is the cell to fix)
                out.append((t["sheet"], _name(_split(top)[0], _split(left)[1]), ("value", 0.0) if res[0] == "empty" else res))
        rin.setFormula(orig[0])
        cin.setFormula(orig[1])
    return out


def write(doc, results):
    """Store compute()'s results in the table bodies as constants."""
    for sheet, name, (kind, value) in results:
        _write(doc.Sheets.getByName(sheet).getCellRangeByName(name), kind, value)


# ------------------------------------------------------------------------------------------- agent input
_ANCHOR_IN_CELL = re.compile(rb'<c\b[^>]*?\br="([A-Z]+[0-9]+)"[^>]*?>\s*(<f t="dataTable"[^>]*?)(?:/>|></f>)')


def _shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    xml = z.read("xl/sharedStrings.xml")
    return [b"".join(re.findall(rb"<t[^>]*>([^<]*)</t>", si)) for si in re.findall(rb"<si>(.*?)</si>", xml, re.S)]


def reattach(original, saved):
    """Put the original's Excel table definitions back into ``saved``, the copy LibreOffice wrote after the recalc
    stored the computed bodies as constants: the result is a data table as Excel stores one (the definition on the
    body's first cell, the body as values), so an agent sees the tables with correct numbers. Returns the count."""
    with zipfile.ZipFile(original) as z:
        anchors = {}
        for sheet, part in _sheets(z):
            if part in z.namelist():
                for m in _ANCHOR_IN_CELL.finditer(z.read(part)):
                    anchors.setdefault(sheet, {})[m.group(1)] = m.group(2) + b"/>"
    if not anchors:
        return 0
    with zipfile.ZipFile(saved) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
        parts = {part: anchors[sheet] for sheet, part in _sheets(z) if sheet in anchors}
        strings = _shared_strings(z)
    n = 0

    def put(m, f):
        nonlocal n
        attrs, body = m.group(1), m.group(2) or b""
        body = re.sub(rb"<f\b[^>]*?(?:/>|>[^<]*</f>)", b"", body)  # an error result is stored as =#VALUE! etc.
        t = re.search(rb'\bt="(\w+)"', attrs)
        if t and t.group(1) == b"s":  # a shared string: a formula's text result is stored inline (t="str")
            v = re.search(rb"<v>(\d+)</v>", body)
            body = b"<v>" + (strings[int(v.group(1))] if v else b"") + b"</v>"
            attrs = attrs.replace(b't="s"', b't="str"')
        n += 1
        return b"<c" + attrs + b">" + f + body + b"</c>"

    out = []
    for i, b in items:
        for coord, f in parts.get(i.filename, {}).items():
            cell = re.compile(rb'<c(\s[^>]*?\br="' + coord + rb'"[^>]*?)(?:/>|>(.*?)</c>)', re.S)
            b = cell.sub(lambda m: put(m, f), b, count=1)
        out.append((i, b))
    tmp = saved + ".rt"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i, b in out:
            z.writestr(i, b)
    os.replace(tmp, saved)
    return n
