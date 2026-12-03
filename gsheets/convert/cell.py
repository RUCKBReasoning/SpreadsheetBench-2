"""Excel CELL(info_type, [reference]) as native Sheets formulas.

Sheets' CELL already answers col, row, contents, type and same-sheet address as Excel does.
The rest is rebuilt, checked against desktop Excel in library/tests/cell_oracle.py:
- address of a reference on another sheet: Excel names the workbook too,
  [Book.xlsx]data!$B$3, quoting '[Book.xlsx]my sheet'!$C$4 when the sheet name needs it.
  Built live from CELL("sheet", ref), which Sheets has and Excel doesn't.
- filename: "<path>[<Book.xlsx>]<sheet>", the original xlsx's path and name with the live
  sheet name. Without a reference Excel uses the sheet active at recalculation, which a
  formula can't know; the formula's own sheet is used instead.
- prefix: Sheets gives "" for text with the default alignment where Excel gives "'".
- format, parentheses, protect, color, width describe formatting no Sheets formula can
  read, so Excel's answer is worked out from the xlsx (number format, lock flag, column
  width) and written as a constant: exact until the cell is reformatted in Sheets.
"""

import math
import re
from functools import lru_cache

SAME = "same"  # translate.SAME, without the import cycle; translate.py maps it
OWN = "$A$1"  # any cell on the formula's own sheet (a self-reference isn't circular here)
REF_RE = re.compile(r"^(?:('(?:[^']|'')+'|[^'!:(),\"]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?[A-Z]{1,3}\$?\d+)?$", re.I)
SAME_TYPES = {"col", "row", "contents", "type"}
FORMAT_TYPES = {"format", "parentheses", "protect", "color", "width"}

# Excel's D codes for its built-in date/time formats (openpyxl's spelling of the built-ins included)
# '-' and '/' interchange: under a locale whose date separator is '/', Excel saves d-mmm-yy as d/mmm/yy
DATES = [("D1", r"d{1,2}[-/]mmm[-/]yy(yy)?"), ("D2", r"d{1,2}[-/]mmm"), ("D3", r"mmm[-/]yy(yy)?"),
         ("D4", r"m{1,2}[/-]d{1,2}[/-]yy(yy)?( h{1,2}:mm)?"), ("D5", r"m{1,2}[/-]d{1,2}"),
         ("D6", r"h{1,2}:mm:ss am/pm"), ("D7", r"h{1,2}:mm am/pm"), ("D8", r"h{1,2}:mm:ss"), ("D9", r"h{1,2}:mm")]


def _sections(fmt):
    """Number format sections, split at ';' outside quotes and escapes."""
    out, cur, quoted, esc = [], "", False, False
    for ch in fmt:
        if esc:
            cur, esc = cur + ch, False
        elif ch == "\\":
            cur, esc = cur + ch, True
        elif ch == '"':
            cur, quoted = cur + ch, not quoted
        elif ch == ";" and not quoted:
            out.append(cur)
            cur = ""
        else:
            cur += ch
    return out + [cur]


def _bare(section):
    """A section without quoted literals, padding/fill and [..] tokens. Escaped characters
    are kept: Excel saves (0.00) as \\(0.00\\) and m/d/yyyy as m\\/d\\/yyyy."""
    s = re.sub(r'"[^"]*"', "", section)
    s = re.sub(r"_.|\*.", "", s)
    s = re.sub(r"\\(.)", r"\1", s)
    return re.sub(r"\[[^\]]*\]", "", s)


def format_code(fmt):
    """(CELL("format") code, CELL("parentheses")) for a number format, as desktop Excel answers."""
    secs = _sections(fmt or "General")
    first = _bare(secs[0]).strip()
    paren = "(" in first
    low = first.lower()
    if low in ("general", "", "@") or "/" in low and "?" in low:
        code = "G"
    elif re.search(r"[dmyhs]", low) and not re.search(r"[0#]", low):
        code = next((c for c, rx in DATES if re.fullmatch(rx, low.replace("(", "").replace(")", "").strip())), "G")
    else:
        m = re.search(r"\.([0#?]+)", first)
        dec = len(m.group(1)) if m else 0
        if "%" in first:
            code = f"P{dec}"
        elif re.search(r"e[+-]", low):
            code = f"S{dec}"
        elif re.search(r"[0#?],[0#?]", first):
            code = f",{dec}"
        else:
            code = f"F{dec}"
    if len(secs) > 1 and re.search(r"\[(red|black|blue|cyan|green|magenta|white|yellow|color\s*\d+)\]", secs[1], re.I):
        code += "-"
    if paren:
        code += "()"
    return code, int(paren)


@lru_cache(maxsize=8)
def _workbook(path):
    import openpyxl
    return openpyxl.load_workbook(path, data_only=False)


def _col_width(ws, col):
    """Excel's CELL("width") pair {width, is_default} for a column (Calibri/Aptos 11: 7 px digits)."""
    from openpyxl.utils import column_index_from_string
    idx = column_index_from_string(col)
    for dim in ws.column_dimensions.values():
        if dim.min and dim.max and dim.min <= idx <= dim.max and dim.customWidth and dim.width:
            chars = round(math.trunc((dim.width * 7 - 5) / 7 * 100 + 0.5) / 100, 2)
            return math.floor(chars + 0.5), False
    fmt = ws.sheet_format
    if fmt.defaultColWidth:
        chars = round(math.trunc((fmt.defaultColWidth * 7 - 5) / 7 * 100 + 0.5) / 100, 2)
        return math.floor(chars), True
    return int(fmt.baseColWidth or 8), True


def _formatting(info, ref, book, scope):
    """Constant for a formatting info_type over a literal reference, or None."""
    m = REF_RE.match(ref)
    if not m or not book or not book.get("xlsx"):
        return None
    sheet = _unquote(m.group(1)) if m.group(1) else scope
    try:
        wb = _workbook(str(book["xlsx"]))
    except Exception:
        return None
    if sheet not in wb.sheetnames:
        return None
    ws = wb[sheet]
    if info == "width":
        w, default = _col_width(ws, m.group(2).upper())
        return f"{{{w},{'TRUE' if default else 'FALSE'}}}"
    if info == "color":
        return "#VALUE!"  # desktop Excel (2026-10) answers #VALUE! for every format
    c = ws[f"{m.group(2).upper()}{m.group(3)}"]
    if info == "protect":
        return "1" if c.protection is None or c.protection.locked is not False else "0"
    code, paren = format_code(c.number_format)
    return f'"{code}"' if info == "format" else str(paren)


def _lit(s):
    return '"' + s.replace('"', '""') + '"'


def cell(args, names=None, scope=None, book=None):
    """CELL(...) argument texts → Sheets formula text, SAME, or None (left as is, reported)."""
    if not args or len(args) > 2:
        return None
    m = re.fullmatch(r'\s*"([A-Za-z]+)"\s*', args[0])
    if not m:
        return None  # a computed info_type
    info = m.group(1).lower()
    ref = args[1].strip() if len(args) > 1 and args[1].strip() else None
    name = (book or {}).get("name", "")
    if info in SAME_TYPES and ref:
        return SAME
    if info == "address" and ref:
        r = REF_RE.match(ref)
        if r and (r.group(1) is None or _unquote(r.group(1)) == scope):
            return SAME
        quote = "FALSE" if re.fullmatch(r"[A-Za-z0-9_.]+", name) else "TRUE"  # e.g. a space in the book name
        s = f'CELL("sheet",{ref})'
        return (f'IF({s}=CELL("sheet",{OWN}),CELL("address",{ref}),'
                f'IF(OR({quote},NOT(REGEXMATCH({s},"^[A-Za-z_][A-Za-z0-9_.]*$")),REGEXMATCH({s},"^[A-Za-z]{{1,3}}[0-9]+$")),'
                f'"\'["&{_lit(name)}&"]"&SUBSTITUTE({s},"\'","\'\'")&"\'",{_lit("[" + name + "]")}&{s})'
                f'&"!"&ADDRESS(MIN(ROW({ref})),MIN(COLUMN({ref}))))')
    if info == "filename":
        if not book:
            return None
        return f'{_lit(book.get("prefix", "") + "[" + name + "]")}&CELL("sheet",{ref or OWN})'
    if info == "prefix" and ref:
        p = f'CELL("prefix",{ref})'
        return f'IF(AND({p}="",CELL("type",{ref})="l"),"\'",{p})'
    if info in FORMAT_TYPES and ref:
        return _formatting(info, ref, book, scope)
    return None


def _unquote(sheet):
    return sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
