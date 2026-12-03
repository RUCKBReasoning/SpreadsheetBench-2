"""Excel what-if Data Tables ({=TABLE(r1, r2)}): read their definitions from an xlsx.

A Data Table is stored on its first result cell as <f t="dataTable" ref=… dt2D dtr r1 r2/>.
Semantics (checked against desktop Excel, library/tests/datatable_oracle.py):
- ref is the result block only, without the header row or column.
- Two-input (dt2D=1): the model formula sits in the corner, one row above and one column
  left of ref. The header row above ref feeds the row input, the header column left of ref
  feeds the column input. r1 is the row input and r2 the column input, whatever dtr says:
  17_FMCG's table is dtr="0" r1=E23 r2=E67, and Excel's cached results (and the TABLE() that
  LibreOffice wrote for it) put the header row into E23.
- One-input, values down a column (dt2D=0, dtr=0): r1 is the input, its values are in the
  column left of ref, and each result column has its formula in the row above ref.
- One-input, values across a row (dt2D=0, dtr=1): the values are in the row above ref and each
  result row has its formula in the column left of ref.
- del1/del2 mark an input cell that was deleted: Excel shows #REF! for the table.

Google's xlsx import keeps only the cached values, so the table goes dead. The library's
datatables feature (library/features/datatables.js) recomputes it the way Excel does.
"""

import re
import time
import zipfile
from xml.etree import ElementTree as ET

from .google import col_to_num, num_to_col

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
CELL_RE = re.compile(r"\$?([A-Z]+)\$?(\d+)")


def _cell(a1):
    m = CELL_RE.fullmatch(a1.strip())
    if not m:
        raise ValueError(f"not a cell reference: {a1!r}")
    return int(m.group(2)), col_to_num(m.group(1))


def _a1(row, col):
    return f"{num_to_col(col)}{row}"


def _rng(r0, c0, r1, c1):
    return _a1(r0, c0) if (r0, c0) == (r1, c1) else f"{_a1(r0, c0)}:{_a1(r1, c1)}"


def sheet_parts(z):
    """[(sheet name, part path)] in workbook order."""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = {r.get("Id"): r.get("Target") for r in rels.findall("rel:Relationship", NS)}
    out = []
    for s in wb.findall("m:sheets/m:sheet", NS):
        t = target.get(s.get(f"{{{NS['r']}}}id"), "")
        part = t.lstrip("/") if t.startswith("/") else "xl/" + t
        out.append((s.get("name"), part))
    return out


def spec(sheet, attrs):
    """One table definition from its <f t="dataTable"> attributes."""
    ref = attrs["ref"]
    a, b = (ref.split(":") + [ref])[:2]
    (r0, c0), (r1, c1) = _cell(a), _cell(b)
    two_d = attrs.get("dt2D") in ("1", "true")
    dtr = attrs.get("dtr") in ("1", "true")
    in1, in2 = attrs.get("r1"), attrs.get("r2")
    deleted = attrs.get("del1") in ("1", "true") or attrs.get("del2") in ("1", "true")
    t = {"sheet": sheet, "ref": ref, "deleted_input": deleted}
    if two_d:
        row_in, col_in = in1, in2  # dtr doesn't swap a two-input table (17_FMCG: dtr="0")
        t.update(kind="2d", corner=_a1(r0 - 1, c0 - 1), row_input=row_in, col_input=col_in,
                 row_values=_rng(r0 - 1, c0, r0 - 1, c1), col_values=_rng(r0, c0 - 1, r1, c0 - 1))
    elif dtr:
        t.update(kind="row", input=in1, values=_rng(r0 - 1, c0, r0 - 1, c1),
                 formulas=_rng(r0, c0 - 1, r1, c0 - 1))
    else:
        t.update(kind="column", input=in1, values=_rng(r0, c0 - 1, r1, c0 - 1),
                 formulas=_rng(r0 - 1, c0, r0 - 1, c1))
    return t


def data_tables(path):
    """Every Data Table in the workbook, in sheet order: Excel's, then LibreOffice's TABLE()."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        for sheet, part in sheet_parts(z):
            if part not in names:
                continue
            root = ET.fromstring(z.read(part))
            table_cells = {}
            for c in root.iter(f"{{{NS['m']}}}c"):
                f = c.find("m:f", NS)
                if f is None:
                    continue
                if f.get("t") == "dataTable":
                    out.append(spec(sheet, f.attrib))
                elif f.text and TABLE_FORMULA_RE.match(f.text):
                    table_cells[c.get("r")] = f.text
            out += formula_tables(sheet, table_cells)
    return out


# LibreOffice saves a two-input Data Table (MULTIPLE.OPERATIONS) as one formula per result
# cell: TABLE(formula, input1, value1, input2, value2), where each value is the cell's own
# header (the column left of the block, or the row above it). Excel can't open such files;
# Sheets shows #NAME?. One-input TABLE(formula, input, value) isn't in the dataset.
TABLE_FORMULA_RE = re.compile(r"^\s*TABLE\(([^,()]+),([^,()]+),([^,()]+),([^,()]+),([^,()]+)\)\s*$", re.I)


def formula_tables(sheet, cells):
    """{A1: 'TABLE(...)'} on one sheet → table specs, one per (formula, inputs) block."""
    blocks = {}
    for a1, text in cells.items():
        args = [a.replace("$", "").strip() for a in TABLE_FORMULA_RE.match(text).groups()]
        blocks.setdefault((args[0], args[1], args[3]), []).append((_cell(a1), args))
    out = []
    for (corner, in1, in2), members in blocks.items():
        rows = [rc[0] for rc, _ in members]
        cols = [rc[1] for rc, _ in members]
        r0, c0, r1, c1 = min(rows), min(cols), max(rows), max(cols)
        (r, c), args = members[0]
        # value1 in the header column (left of the block) → input1 takes the column's values
        col_in, row_in = (in1, in2) if _cell(args[2])[1] == c0 - 1 else (in2, in1)
        out.append({"sheet": sheet, "ref": _rng(r0, c0, r1, c1), "deleted_input": False, "kind": "2d",
                    "source": "TABLE()", "corner": corner, "row_input": row_in, "col_input": col_in,
                    "row_values": _rng(r0 - 1, c0, r0 - 1, c1), "col_values": _rng(r0, c0 - 1, r1, c0 - 1)})
    return out


def cells_of(rng):
    """'A1:B2' → [['A1', 'B1'], ['A2', 'B2']]."""
    a, b = (rng.split(":") + [rng])[:2]
    (r0, c0), (r1, c1) = _cell(a), _cell(b)
    return [[_a1(r, c) for c in range(c0, c1 + 1)] for r in range(r0, r1 + 1)]


def _error_code(v):
    # Sheets reads errors back with an explanation: "#DIV/0! (Evaluation of ...)"
    return v.split(" (")[0] if isinstance(v, str) and v.startswith("#") else v


def procedure(sheets, sid, t, pace=1.1):
    """Excel's Data Table procedure through the Sheets API; returns the result block.

    Same steps as library/features/datatables.js: resolve each header list on its own
    (formula headers are walked from the original input value), then for each result cell
    set the inputs, read the model formula; the inputs are put back at the end. Two-input
    tables only (all the dataset has). pace: seconds between calls, for the per-minute quota.
    """
    from .google import retry, sheet_range

    def get(a1, render="UNFORMATTED_VALUE"):
        time.sleep(pace)
        return retry(lambda: sheets.spreadsheets().values().get(
            spreadsheetId=sid, range=sheet_range(t["sheet"], a1), valueRenderOption=render).execute()).get("values", [[""]])

    def put(data):
        time.sleep(pace)
        body = {"valueInputOption": "USER_ENTERED",
                "data": [{"range": sheet_range(t["sheet"], a), "values": [[v]]} for a, v in data]}
        retry(lambda: sheets.spreadsheets().values().batchUpdate(spreadsheetId=sid, body=body).execute())

    if t["kind"] != "2d":
        raise NotImplementedError("one-input tables are covered by the unit tests; the dataset has only two-input ones")
    saved = [(a, (get(a, "FORMULA") or [[""]])[0][0]) for a in (t["row_input"], t["col_input"])]

    def resolve(inp, rng):
        """Excel's substitution values for one header list (datatables.js xlDtResolve_)."""
        flat = [v for row in get(rng) for v in row]
        if not any(f.startswith("=") for row in get(rng, "FORMULA") for f in map(str, row)):
            return flat
        out = []
        for k in range(len(flat)):
            v = [x for row in get(rng) for x in row][k]
            put([(inp, v)])
            out.append(v)
        return out

    out = []
    try:
        rows = resolve(t["row_input"], t["row_values"])
        put([saved[0]])
        cols = resolve(t["col_input"], t["col_values"])
        put([saved[1]])
        for cv in cols:
            out.append([])
            for rv in rows:
                put([(t["row_input"], rv), (t["col_input"], cv)])
                out[-1].append(_error_code((get(t["corner"]) or [[""]])[0][0]))
    finally:
        put(saved)
    return out


def first_values(sheets, sid, path, tables):
    """Give each table its values in the Sheet, as Excel shows them on opening the file.

    The import keeps Excel's Data Table values, except an error in the table's first cell
    (the one holding <f t="dataTable">, left blank: 19_05_Transformer DCF!L8), and not
    LibreOffice's TABLE() formulas (#NAME?); a file written without cached values has an
    empty block. Cached values are written as they are; an empty block gets one run of the
    procedure. After that the bound datatables feature keeps them up to date.
    """
    from .google import write_values
    from .verify import excel_cached, is_error

    done = {"cached": 0, "computed": 0, "errors": 0, "skipped": []}
    for t in tables:
        keys = [(t["sheet"], a1) for row in cells_of(t["ref"]) for a1 in row]
        cached = excel_cached(path, keys)
        if all(cached.get(k) is not None for k in keys):
            if t.get("source") == "TABLE()":
                write_values(sheets, sid, cached)
                done["cached"] += 1
            elif any(is_error(v) for v in cached.values()):
                write_values(sheets, sid, {k: v for k, v in cached.items() if is_error(v)})
                done["errors"] += 1
            continue
        if t["deleted_input"]:  # Excel shows #REF! for the whole table
            write_values(sheets, sid, {k: "#REF!" for k in keys})
            done["computed"] += 1
            continue
        if t["kind"] != "2d":
            done["skipped"].append(f"{t['sheet']}!{t['ref']}")
            continue
        block = procedure(sheets, sid, t)
        write_values(sheets, sid, dict(zip(keys, (v for row in block for v in row))))
        done["computed"] += 1
    return done
