"""Linked data types (Stocks, Geography, add-in entities) read from the xlsx, and the
snapshot rewrite of FIELDVALUE and the A1.Field dot syntax onto them.

Sheets has no entity values, and Microsoft's refresh service isn't reachable from a
Sheet, so each field is frozen at the value the xlsx holds. How Excel stores an entity
(MS-XLSX richdata schemas; checked on Stocks cells made by desktop Excel,
library/tests/fieldvalue_oracle.py, 2026-10-30):
- The cell carries vm="n", its fallback value (#VALUE!) and no formula. valueMetadata
  bk[n-1] has <rc t v>: t is the 1-based index of the XLRICHVALUE metadataType, v indexes
  futureMetadata XLRICHVALUE, whose <xlrd:rvb i> is the rich value.
- xl/richData/rdrichvalue.xml: <rv s> rich values, one <v> per key of structure s.
- xl/richData/rdrichvaluestructure.xml: <s t> structures with <k n t> keys. t defaults to
  d (number); s text, b boolean, i integer, r another rich value, spb a property bag,
  a array, e error.
- _linkedentity holds only %cvi, the rich value with the fields (_linkedentitycore).
  Fields whose name starts with %, _, ` or ^ are internal; _DisplayString is the text
  the cell shows.
- A1.Price is stored as _FV(A1,"Price"), A1.[52 week high] as _FV(A1,"52 week high",TRUE),
  and FIELDVALUE(A1,"Price") as _xlfn.FIELDVALUE. Field names match case-insensitively. A
  missing field, or a cell that isn't an entity, gives #FIELD!.
"""

import functools
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile

SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)"
REF_RE = re.compile(rf"^(?:({SHEET})!)?\$?([A-Z]{{1,3}})\$?(\d+)$", re.I)
INTERNAL = ("%", "_", "`", "^")
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NESTED = object()  # a field holding another rich value (image, link, sub-entity): no scalar to freeze


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _children(el, name):
    return [c for c in el if _local(c.tag) == name]


def _parts(z):
    """{relationship type suffix: part path} for the workbook, and {sheet title: part path}."""
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    by_id, by_type = {}, {}
    for r in rels:
        target = r.get("Target", "")
        path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
        by_id[r.get("Id")] = path
        by_type[r.get("Type", "").rsplit("/", 1)[-1]] = path
    book = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = {}
    for el in book.iter():
        if _local(el.tag) == "sheet":
            sheets[el.get("name")] = by_id.get(el.get(f"{{{REL}}}id"))
    return by_type, sheets


def _scalar(text, t):
    if t in ("d", "i"):
        return float(text) if t == "d" else int(text)
    if t == "s":
        return text
    if t == "b":
        return text.strip() in ("1", "true")
    return NESTED


@functools.lru_cache(maxsize=8)
def entities(path):
    """{(sheet title, "A1"): {"_display": text, "fields": {field name: value}, "formula": bool}}.

    Values are numbers, text or booleans; a field that holds another rich value is NESTED.
    Empty when the workbook has no linked data types.
    """
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        by_type, sheets = _parts(z)
        meta = by_type.get("sheetMetadata", "xl/metadata.xml")
        rv_part = by_type.get("rdRichValue", "xl/richData/rdrichvalue.xml")
        st_part = by_type.get("rdRichValueStructure", "xl/richData/rdrichvaluestructure.xml")
        if not {meta, rv_part, st_part} <= names:
            return {}
        md = ET.fromstring(z.read(meta))
        structures = [(s.get("t"), [(k.get("n"), k.get("t", "d")) for k in _children(s, "k")])
                      for s in _children(ET.fromstring(z.read(st_part)), "s")]
        values = [(int(rv.get("s")), [v.text or "" for v in _children(rv, "v")])
                  for rv in _children(ET.fromstring(z.read(rv_part)), "rv")]
        sheet_xml = {t: z.read(p).decode("utf-8") for t, p in sheets.items() if p in names}

    types = [t.get("name") for el in md if _local(el.tag) == "metadataTypes" for t in el]
    rich = next((i + 1 for i, n in enumerate(types) if n == "XLRICHVALUE"), None)
    future = next((el for el in md if _local(el.tag) == "futureMetadata" and el.get("name") == "XLRICHVALUE"), None)
    vmeta = next((el for el in md if _local(el.tag) == "valueMetadata"), None)
    if rich is None or future is None or vmeta is None:
        return {}
    blocks = [next((int(x.get("i")) for x in bk.iter() if _local(x.tag) == "rvb"), None) for bk in _children(future, "bk")]
    vm_to_rv = {}
    for n, bk in enumerate(_children(vmeta, "bk"), start=1):
        rc = next((x for x in bk if _local(x.tag) == "rc"), None)
        if rc is not None and int(rc.get("t")) == rich and int(rc.get("v")) < len(blocks):
            vm_to_rv[n] = blocks[int(rc.get("v"))]

    def record(i, depth=0):
        """{key: (text, type)} of rich value i, following _linkedentity's %cvi."""
        if i is None or i >= len(values) or depth > 4:
            return None
        s, vs = values[i]
        _, keys = structures[s]
        rec = {n: (v, t) for (n, t), v in zip(keys, vs)}
        if "%cvi" in rec and rec["%cvi"][1] == "r":
            return record(int(rec["%cvi"][0]), depth + 1)
        return rec

    out = {}
    for title, xml in sheet_xml.items():
        for m in re.finditer(r"<(?:\w+:)?c\b([^>]*\bvm=[^>]*?)(?:/>|>(.*?)</(?:\w+:)?c>)", xml, re.S):
            attrs = dict(re.findall(r'\b(\w+)="([^"]*)"', m.group(1)))
            rec = record(vm_to_rv.get(int(attrs["vm"])))
            if not rec or "_DisplayString" not in rec or "r" not in attrs:
                continue  # not an entity: e.g. a stored #FIELD! (_error) or an image in a cell
            fields = {n: _scalar(v, t) for n, (v, t) in rec.items() if not n.startswith(INTERNAL)}
            out[(title, attrs["r"])] = {"_display": rec["_DisplayString"][0], "fields": fields,
                                        "formula": bool(re.search(r"<(?:\w+:)?f\b", m.group(2) or ""))}
    return out


def displays(path):
    """{(sheet title, "A1"): display text} for the entity cells without a formula. Google's
    import shows them as their stored fallback, #VALUE!; the converter writes this text in."""
    return {k: e["_display"] for k, e in entities(str(path)).items() if not e["formula"]}


def _literal(v):
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return repr(int(v)) if float(v).is_integer() and abs(v) < 1e15 else repr(float(v)).upper()
    return '"' + str(v).replace('"', '""') + '"'


def _string(arg):
    """The text of a string literal argument, or None for an expression."""
    m = re.fullmatch(r'\s*"((?:[^"]|"")*)"\s*', arg)
    return m.group(1).replace('""', '"') if m else None


def fieldvalue(args, scope, book):
    """Snapshot rewrite of FIELDVALUE(ref, field) / _FV(ref, field[, bracketed]); None to leave it."""
    if not book or len(args) < 2 or len(args) > 3:
        return None
    m = REF_RE.match(args[0].strip())
    if not m:
        return None  # a range, a name or an expression: the entity isn't known from the text
    sheet = m.group(1)
    if sheet:
        sheet = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
    sheet = sheet or scope
    if sheet is None:
        return None
    ents = entities(str(book["xlsx"]))
    ent = ents.get((sheet, f"{m.group(2).upper()}{m.group(3)}"))
    field = _string(args[1])
    if ent is None:
        # #FIELD! in Excel; Sheets has no such error, so the nearest is #N/A (IFERROR still catches it)
        return "NA()" if field is not None else None
    fields = {k.upper(): v for k, v in ent["fields"].items()}
    if field is not None:
        v = fields.get(field.upper())
        if v is NESTED:
            return None
        return "NA()" if v is None else _literal(v)
    pairs = [f"{_literal(k)},{_literal(v)}" for k, v in fields.items() if v is not NESTED]
    return f"SWITCH(UPPER({args[1].strip()}),{','.join(pairs)},NA())"
