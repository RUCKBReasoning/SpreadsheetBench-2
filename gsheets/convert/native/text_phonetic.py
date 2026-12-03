"""Furigana readings of a workbook, for the native PHONETIC (the XL_PHONETIC per-workbook block).

Google's import drops furigana, so the readings are taken from the xlsx at conversion time:

- every shared string that carries <rPh> runs (the reading typed through a Japanese IME): its
  text with each annotated run replaced by the run's reading, the rest kept, converted to the
  string's <phoneticPr type> (full-width katakana unless it says otherwise);
- Excel's cached result of every =PHONETIC(ref) cell whose reference is a plain cell or range:
  the reading of the reference's top-left text exactly as Excel computed it. These win over the
  readings built from <rPh>.

The table maps text → reading, so a native PHONETIC follows its cell's text: an edit to another
text with a known reading shows that reading, and any other text gives #N/A, as Excel does for a
cell without furigana.
"""

import re
import zipfile
import xml.etree.ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
M = "{%s}" % NS["m"]
FORMULA_RE = re.compile(r"^=\s*(?:_xlfn\.)?PHONETIC\(\s*(.+?)\s*\)\s*$", re.I)
REF_RE = re.compile(r"^(?:(?:'((?:[^']|'')+)'|([^'!:()\s,]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?[A-Z]{1,3}\$?\d+)?$", re.I)
ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!"}


def _text(el):
    """A shared string's text: its <t> and rich-text runs' <t>, without the <rPh> readings."""
    if el.find("m:t", NS) is not None:
        return el.find("m:t", NS).text or ""
    return "".join(t.text or "" for r in el.findall("m:r", NS) for t in r.findall("m:t", NS))


def to_type(s, kind):
    """Kana conversion of <phoneticPr type>: Hiragana, fullwidthKatakana (default), halfwidthKatakana, noConversion."""
    kind = (kind or "fullwidthKatakana").lower()
    if kind == "noconversion":
        return s
    if kind == "hiragana":
        return "".join(chr(ord(c) - 0x60) if 0x30A1 <= ord(c) <= 0x30F6 else c for c in s)
    s = "".join(chr(ord(c) + 0x60) if 0x3041 <= ord(c) <= 0x3096 else c for c in s)
    if kind == "halfwidthkatakana":
        from .text_kana import kana_rows
        back = {full: half for half, full in kana_rows() if ord(half[0]) >= 0xFF61}
        s = "".join(back.get(c, c) for c in s)
    return s


def shared_readings(z):
    """{text: reading} for the shared strings that have <rPh> runs."""
    try:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    except KeyError:
        return {}
    out = {}
    for si in root.findall("m:si", NS):
        runs = si.findall("m:rPh", NS)
        if not runs:
            continue
        text = _text(si)
        pr = si.find("m:phoneticPr", NS)
        parts, pos = [], 0
        for r in sorted(runs, key=lambda r: int(r.get("sb", 0))):
            sb, eb = int(r.get("sb", 0)), int(r.get("eb", 0))
            if sb < pos:
                continue
            parts.append(text[pos:sb])
            parts.append("".join(t.text or "" for t in r.findall("m:t", NS)))
            pos = max(eb, sb)
        parts.append(text[pos:])
        reading = to_type("".join(parts), pr.get("type") if pr is not None else None)
        if text and reading:
            out.setdefault(text, reading)
    return out


def _cell_text(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def cached_readings(path):
    """{text: Excel's cached PHONETIC result} for =PHONETIC(ref) cells with a plain reference."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False)
    todo = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    m = FORMULA_RE.match(c.value)
                    if m:
                        todo.append((ws.title, c.coordinate, m.group(1)))
    if not todo:
        return {}
    vals = openpyxl.load_workbook(path, data_only=True)
    names = {n.lower(): n for n in vals.sheetnames}
    out = {}
    for sheet, a1, ref in todo:
        m = REF_RE.match(ref)
        if not m:
            continue
        tgt = (m.group(1) or "").replace("''", "'") or m.group(2) or sheet
        if tgt.lower() not in names:
            continue
        text = _cell_text(vals[names[tgt.lower()]][f"{m.group(3).upper()}{m.group(4)}"].value)
        got = vals[sheet][a1].value
        if text and isinstance(got, str) and got and got.upper() not in ERRORS:
            out[text] = got
    return out


def readings(ctx):
    """{text: reading} for the workbook at ctx.path, read once per conversion."""
    if "phonetic" not in ctx.cache:
        out = {}
        if ctx.path is not None:
            try:
                with zipfile.ZipFile(ctx.path) as z:
                    out.update(shared_readings(z))
            except (OSError, zipfile.BadZipFile, ET.ParseError):
                pass
            try:  # best effort: a workbook openpyxl can't read keeps the <rPh> readings
                out.update(cached_readings(ctx.path))
            except Exception:  # noqa: BLE001
                pass
        ctx.cache["phonetic"] = out
    return ctx.cache["phonetic"]
