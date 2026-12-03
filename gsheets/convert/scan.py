"""Find the functions a workbook uses and classify each one for the converter."""

import functools
import html
import json
import re
import zipfile
from collections import Counter
from pathlib import Path

from .formula import function_names
from .translate import KNOWN_DIFFS, RULES

# Offline snapshot of the published Google Sheets function list, with its source URL in the JSON.
KB_SOURCES = Path(__file__).resolve().parent.parent / "data"

# (?<!/) skips self-closing <f t="shared" si="3"/> (shared-formula children have no text).
F_RE = re.compile(r"<(?:\w+:)?f\b[^>]*(?<!/)>(.*?)</(?:\w+:)?f>", re.S)
DEFINED_NAME_RE = re.compile(r"<(?:\w+:)?definedName\b[^>]*>(.*?)</(?:\w+:)?definedName>", re.S)
LAMBDA_NAME_RE = re.compile(r"^\s*=?\s*(?:_xlfn\.)?LAMBDA\s*\(", re.I)
SHEET_PART_RE = re.compile(r"xl/(?:worksheets|chartsheets|macrosheets)/[^/]+\.xml$")

# Not functions to port: ANCHORARRAY and SINGLE are the storage form of the A1# and @
# operators (Sheets' import handles those). TABLE is how Excel displays a what-if Data
# Table; the library's datatables feature recomputes those (convert/datatables.py).
NOT_FUNCTIONS = {"ANCHORARRAY", "SINGLE"}


# Built into Sheets, matching Excel, but missing from Google's published function list
# (checked in a live Sheet with the probe workbook, 2026-10-29). Sheets' BAHTTEXT is
# built in too but differs, so the library keeps its own (XL_BAHTTEXT).
NATIVE_UNLISTED = {"XMATCH", "BINOM.DIST.RANGE"}


def sheets_functions():
    """Names in the latest Google Sheets function list snapshot from the KB, plus NATIVE_UNLISTED."""
    snap = sorted(KB_SOURCES.glob("sheets-functions-*.json"))[-1]
    data = json.loads(snap.read_text(encoding="utf-8"))
    return {f["name"].upper() for f in data["functions"]} | NATIVE_UNLISTED


def calc_settings(path):
    """Return (iterate, iterateCount, iterateDelta) from the workbook's <calcPr>, with Excel's defaults."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/workbook.xml").decode("utf-8", "replace")
    m = re.search(r"<(?:\w+:)?calcPr\b[^>]*>", xml)
    attrs = dict(re.findall(r'\b(\w+)="([^"]*)"', m.group(0))) if m else {}
    return (attrs.get("iterate") in ("1", "true"), int(attrs.get("iterateCount", 100)),
            float(attrs.get("iterateDelta", 0.001)))


def defined_names(path):
    """{(sheet title or None, NAME): definition without '='}; None scope = workbook-wide."""
    with zipfile.ZipFile(path) as z:
        if "xl/workbook.xml" not in z.namelist():
            return {}
        xml = z.read("xl/workbook.xml").decode("utf-8", "replace")
    sheets = [html.unescape(n) for n in re.findall(r'<(?:\w+:)?sheet\b[^>]*\bname="([^"]*)"', xml)]
    out = {}
    for m in re.finditer(r"<(?:\w+:)?definedName\b([^>]*)>(.*?)</(?:\w+:)?definedName>", xml, re.S):
        attrs = dict(re.findall(r'\b(\w+)="([^"]*)"', m.group(1)))
        local = attrs.get("localSheetId")
        scope = sheets[int(local)] if local is not None and int(local) < len(sheets) else None
        out[(scope, html.unescape(attrs.get("name", "")).upper())] = html.unescape(m.group(2)).strip()
    return out


CELL_FILENAME_RE = re.compile(r'<f[^>]*>[^<]*CELL\(&quot;filename&quot;[^<]*</f>\s*<v>([^<]*)</v>', re.I)


def book_info(path):
    """{"prefix", "name", "xlsx"} for CELL("filename"): the folder and file name Excel last
    reported (from a cached CELL("filename") value), else the saved absPath and the file name."""
    path = Path(path)
    prefix, name = None, None
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/workbook.xml").decode("utf-8", "replace") if "xl/workbook.xml" in z.namelist() else ""
        for n in z.namelist():
            if prefix is not None or not SHEET_PART_RE.match(n):
                continue
            part = z.read(n).decode("utf-8", "replace")
            if "filename" not in part.lower():
                continue
            for v in CELL_FILENAME_RE.findall(part):
                m = re.match(r"^(.*)\[([^\]]+)\]", html.unescape(v))
                if m:
                    prefix, name = m.group(1), m.group(2)
                    break
    if prefix is None:
        m = re.search(r'absPath\b[^>]*\burl="([^"]*)"', xml)
        prefix, name = (html.unescape(m.group(1)) if m else ""), path.name
    return {"prefix": prefix, "name": name, "xlsx": path}


def filled_cells(path):
    """{(sheet title, A1)} of every cell holding a value or a formula."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return {(ws.title, c.coordinate) for ws in wb.worksheets for row in ws.iter_rows() for c in row
                if getattr(c, "coordinate", None) and c.value is not None}
    finally:
        wb.close()


@functools.lru_cache(maxsize=4)
def _text_cells(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return {(ws.title, c.coordinate): c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row
                if getattr(c, "coordinate", None) and c.data_type == "s" and isinstance(c.value, str)}
    finally:
        wb.close()


def text_cells(path):
    """{(sheet title, A1): text} of every cell holding a text constant. A label such as
    "= Cash Flows from Operations" (05_AIF) is text here, though the Sheet's FORMULA render
    can't tell it from a formula."""
    return _text_cells(str(path))


def workbook_formulas(path):
    """Every formula text in the workbook (cells and defined names), each as '=...'."""
    out = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if SHEET_PART_RE.match(n):
                out += F_RE.findall(z.read(n).decode("utf-8", "replace"))
        if "xl/workbook.xml" in z.namelist():
            out += DEFINED_NAME_RE.findall(z.read("xl/workbook.xml").decode("utf-8", "replace"))
    return ["=" + html.unescape(f) for f in out if f.strip()]


def scan(path):
    """Counter of function names (prefixes stripped) over all formulas.

    Calls of the workbook's own LAMBDAs aren't functions to port: defined names whose
    definition is a LAMBDA, and LET/LAMBDA locals (stored as _xlpm.f(...))."""
    lambdas = {n for (_, n), d in defined_names(path).items() if LAMBDA_NAME_RE.match(d)}
    used = Counter()
    # Models repeat the same formula text thousands of times; tokenize each once.
    for f, n in Counter(workbook_formulas(path)).items():
        for name in function_names(f):
            if name not in lambdas and not name.startswith("_XLPM."):
                used[name] += n
    return used


def classify(used, library_names, native=None):
    """{name: class}: translate | library | native | differs | datatable | not_function | unsupported."""
    native = sheets_functions() if native is None else native
    out = {}
    for name in used:
        if name in RULES:
            out[name] = "translate"
        elif name in library_names:
            out[name] = "library"
        elif name in KNOWN_DIFFS:
            out[name] = "differs"
        elif name in native:
            out[name] = "native"
        elif name == "TABLE":
            out[name] = "datatable"
        elif name in NOT_FUNCTIONS:
            out[name] = "not_function"
        else:
            out[name] = "unsupported"
    return out
