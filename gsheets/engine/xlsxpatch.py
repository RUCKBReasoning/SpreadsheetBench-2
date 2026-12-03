"""Edit cells and calculation settings of an xlsx by patching its XML, so nothing else in the file changes.

openpyxl rewrites the whole workbook on save and drops what it does not model (charts, images, some extensions),
so the engines never save through it. These helpers touch only the cells they are given:

    set_cells(src, dst, [{"sheet": "Model", "cell": "I121", "formula": "=IFERROR(...)"},
                         {"sheet": "Inputs", "cell": "C4", "value": 0.07}])
    set_calc(src, dst, iterate=True, count=100, delta=0.001)

A formula edit drops the cell's cached value and the workbook's calcChain, so the next recalculation computes it.
Editing the master cell of a shared formula first writes every member of the group out as its own formula. Array
formulas spanning several cells and Data Table cells are refused: change those in Excel.
"""

from __future__ import annotations

import html
import os
import re
import zipfile
from pathlib import Path

from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


class PatchError(RuntimeError):
    pass


def sheet_parts(z: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name -> worksheet part path inside the zip."""
    # Parsed as XML: a sheet name may hold ">" unescaped (legal in an attribute value).
    import xml.etree.ElementTree as ET

    def local(tag: str) -> str:
        return tag.rsplit("}", 1)[-1]

    targets = {}
    for el in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")).iter():
        if local(el.tag) == "Relationship":
            targets[el.get("Id")] = el.get("Target", "")
    parts = {}
    for el in ET.fromstring(z.read("xl/workbook.xml")).iter():
        if local(el.tag) != "sheet":
            continue
        rid = el.get(f"{{{NS_R}}}id") or next((v for k, v in el.attrib.items() if local(k) == "id"), None)
        t = targets[rid]
        parts[el.get("name")] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return parts


def _col_row(ref: str) -> tuple[int, int]:
    col, row = coordinate_from_string(ref.replace("$", ""))
    return column_index_from_string(col), row


def _cell_re(ref: str) -> re.Pattern:
    return re.compile(r'<c\b[^>]*\br="%s"[^>]*?(?:/>|>.*?</c>)' % re.escape(ref), re.S)


def _attrs(tag: str) -> dict[str, str]:
    return dict(re.findall(r'\b([\w:]+)="([^"]*)"', tag))


def _esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


PARAM_FUNCS = {"LET", "LAMBDA"}
CELLISH = re.compile(r"^\$?[A-Z]{1,3}\$?\d+$|^R\d*C\d*$", re.I)


def stored_formula(formula: str) -> str:
    """A formula as Excel stores it in the file, without '=': functions newer than Excel 2007 get "_xlfn." and
    LET/LAMBDA parameter names "_xlpm.", also where a LET-bound LAMBDA is called
    ('=LET(x,A1,x*2)' -> '_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)')."""
    from openpyxl.formula import Tokenizer
    from openpyxl.formula.tokenizer import Token
    from openpyxl.utils.formulas import FORMULAE

    tok = Tokenizer(formula if formula.startswith("=") else "=" + formula)
    params, stack, items = set(), [], tok.items
    for i, t in enumerate(items):  # pass 1: LET/LAMBDA parameter names
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            stack.append([t.value[:-1].upper().split(".")[-1], 0, i + 1])
        elif t.type == Token.SEP and t.subtype == Token.ARG and stack:
            fn, k, start = stack[-1]
            arg = [x for x in items[start:i] if x.type != Token.WSPACE]
            if fn in PARAM_FUNCS and (fn == "LAMBDA" or k % 2 == 0) and len(arg) == 1:
                n = arg[0]
                if n.type == Token.OPERAND and n.subtype == Token.RANGE and not CELLISH.match(n.value):
                    params.add(n.value.upper())
            stack[-1][1] += 1
            stack[-1][2] = i + 1
        elif t.type == Token.FUNC and t.subtype == Token.CLOSE and stack:
            stack.pop()
    for t in items:
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            name = t.value[:-1]
            if name.upper() in params:
                t.value = "_xlpm." + t.value  # a call of a LET-bound LAMBDA: Excel stores _xlpm.f(2), not _xlfn.f(2)
            elif not name.startswith("_xl") and name.upper() not in FORMULAE:
                t.value = "_xlfn." + t.value
        elif t.type == Token.OPERAND and t.subtype == Token.RANGE and t.value.upper() in params:
            t.value = "_xlpm." + t.value
    out = tok.render()
    return out[1:] if out.startswith("=") else out


def _new_cell(ref: str, style: str | None, edit: dict) -> str:
    s = f' s="{style}"' if style else ""
    if "formula" in edit:
        return f'<c r="{ref}"{s}><f>{_esc(stored_formula(edit["formula"]))}</f></c>'
    v = edit.get("value")
    if v is None:
        return f'<c r="{ref}"{s}/>'
    if isinstance(v, bool):
        return f'<c r="{ref}"{s} t="b"><v>{int(v)}</v></c>'
    if isinstance(v, (int, float)):
        return f'<c r="{ref}"{s}><v>{v!r}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{_esc(str(v))}</t></is></c>'


def _expand_shared(xml: str, master_ref: str, si: str, text: str) -> str:
    """Write every member of shared group `si` out as its own formula (translated from the master's text)."""
    origin = master_ref

    def repl(m):
        cell = m.group(0)
        ref = _attrs(re.match(r"<c\b[^>]*>", cell).group(0))["r"]
        if ref == origin:
            return cell
        own = Translator("=" + html.unescape(text), origin=origin).translate_formula(ref)[1:]
        cell = re.sub(r'<f\b[^>]*\bt="shared"[^>]*\bsi="%s"[^>]*?(?:/>|>[^<]*</f>)' % si,
                      f"<f>{_esc(own)}</f>", cell)
        return re.sub(r"<v>[^<]*</v>", "", cell, count=1)

    # an opening <c ...> that is not self-closing, then its body up to </c>, holding a member of group si
    pat = re.compile(r'<c\b[^>]*(?<!/)>(?:(?!</c>).)*?<f\b[^>]*\bt="shared"[^>]*\bsi="%s"[^>]*?(?:/>|>[^<]*</f>)'
                     r'(?:(?!</c>).)*</c>' % si, re.S)
    return pat.sub(repl, xml)


def _patch_sheet(xml: str, edits: list[dict]) -> str:
    for e in edits:
        ref = e["cell"].replace("$", "").upper()
        m = _cell_re(ref).search(xml)
        if m:
            cell = m.group(0)
            tag = re.match(r"<c\b[^>]*>", cell).group(0)
            fm = re.search(r"<f\b([^>]*?)(?:/>|>([^<]*)</f>)", cell)
            if fm:
                fa = _attrs(fm.group(1))
                kind = fa.get("t")
                if kind == "dataTable":
                    raise PatchError(f"{e['sheet']}!{ref} is a Data Table cell; change it in Excel")
                if kind == "array" and fa.get("ref", ref).replace("$", "") not in (ref, f"{ref}:{ref}"):
                    raise PatchError(f"{e['sheet']}!{ref} anchors a multi-cell array formula; change it in Excel")
                if kind == "shared" and "ref" in fa:  # the master of a shared group
                    xml = _expand_shared(xml, ref, fa["si"], fm.group(2) or "")
                    m = _cell_re(ref).search(xml)
                elif kind == "shared":
                    pass  # a member: replacing it simply leaves the group
            new = _new_cell(ref, _attrs(tag).get("s"), e)
            xml = xml[:m.start()] + new + xml[m.end():]
            continue
        # the cell does not exist yet: insert it into its row, in column order
        col, row = _col_row(ref)
        new = _new_cell(ref, None, e)
        rm = re.search(r'<row\b[^>]*\br="%d"[^>]*?(?:/>|>.*?</row>)' % row, xml, re.S)
        if rm:
            rtxt = rm.group(0)
            if rtxt.endswith("/>"):
                rtxt = rtxt[:-2] + ">" + new + "</row>"
            else:
                body_start = rtxt.index(">") + 1
                cells = list(re.finditer(r'<c\b[^>]*\br="([A-Z]+)\d+"', rtxt))
                at = len(rtxt) - len("</row>")
                for c in cells:
                    if column_index_from_string(c.group(1)) > col:
                        at = c.start()
                        break
                at = max(at, body_start)
                rtxt = rtxt[:at] + new + rtxt[at:]
            xml = xml[:rm.start()] + rtxt + xml[rm.end():]
            continue
        rows = list(re.finditer(r'<row\b[^>]*\br="(\d+)"', xml))
        at = None
        for r in rows:
            if int(r.group(1)) > row:
                at = r.start()
                break
        if at is None:
            sd = re.search(r"<sheetData\s*/>", xml)
            if sd:
                xml = xml[:sd.start()] + f'<sheetData><row r="{row}">{new}</row></sheetData>' + xml[sd.end():]
                continue
            at = xml.index("</sheetData>")
        xml = xml[:at] + f'<row r="{row}">{new}</row>' + xml[at:]
    return xml


def _drop_calc_chain(contents: dict[str, bytes]) -> None:
    if "xl/calcChain.xml" not in contents:
        return
    del contents["xl/calcChain.xml"]
    rels = contents["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rels = re.sub(r"<Relationship\b[^>]*calcChain[^>]*/>", "", rels)
    contents["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    ct = contents["[Content_Types].xml"].decode("utf-8")
    ct = re.sub(r'<Override\b[^>]*PartName="/xl/calcChain.xml"[^>]*/>', "", ct)
    contents["[Content_Types].xml"] = ct.encode("utf-8")


def _rewrite(src, dst, change) -> None:
    with zipfile.ZipFile(src) as z:
        infos = z.infolist()
        contents = {i.filename: z.read(i.filename) for i in infos}
        parts = sheet_parts(z)
    change(contents, parts)
    tmp = str(dst) + ".patch"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for i in infos:
            if i.filename in contents:
                zo.writestr(i, contents[i.filename])
    os.replace(tmp, dst)


def set_cells(src, dst, edits: list[dict]) -> None:
    """Write formulas ({"formula": "=..."}) or values ({"value": x}) into cells; src may equal dst."""
    by_sheet: dict[str, list[dict]] = {}
    for e in edits:
        by_sheet.setdefault(e["sheet"], []).append(e)
    formulas = any("formula" in e for e in edits)

    def change(contents, parts):
        for sheet, es in by_sheet.items():
            if sheet not in parts:
                raise PatchError(f"no sheet named {sheet!r}")
            part = parts[sheet]
            contents[part] = _patch_sheet(contents[part].decode("utf-8"), es).encode("utf-8")
        if formulas:
            _drop_calc_chain(contents)
            wb = contents["xl/workbook.xml"].decode("utf-8")
            m = re.search(r"<calcPr\b[^>]*?/>", wb)
            if m and "fullCalcOnLoad" not in m.group(0):
                wb = wb[:m.start()] + m.group(0)[:-2] + ' fullCalcOnLoad="1"/>' + wb[m.end():]
                contents["xl/workbook.xml"] = wb.encode("utf-8")

    _rewrite(src, dst, change)


def set_calc(src, dst, iterate: bool, count: int = 100, delta: float = 0.001) -> None:
    """Set the workbook's iterative-calculation settings (<calcPr iterate iterateCount iterateDelta>)."""

    def change(contents, parts):
        wb = contents["xl/workbook.xml"].decode("utf-8")
        want = {"iterate": "1" if iterate else "0", "iterateCount": str(count), "iterateDelta": repr(float(delta))}
        m = re.search(r"<calcPr\b([^>]*?)/>", wb)
        if m:
            attrs = m.group(1)
            for k, v in want.items():
                if re.search(r'\b%s="' % k, attrs):
                    attrs = re.sub(r'\b%s="[^"]*"' % k, f'{k}="{v}"', attrs)
                else:
                    attrs += f' {k}="{v}"'
            wb = wb[:m.start()] + f"<calcPr{attrs}/>" + wb[m.end():]
        elif "<calcPr" not in wb:
            extra = " ".join(f'{k}="{v}"' for k, v in want.items())
            wb = wb.replace("</workbook>", f'<calcPr calcId="0" {extra}/></workbook>', 1)
        else:
            raise PatchError("unexpected <calcPr> form")
        contents["xl/workbook.xml"] = wb.encode("utf-8")

    _rewrite(src, dst, change)


def calc_settings(path) -> tuple[bool, int, float]:
    """(iterate, iterateCount, iterateDelta) from <calcPr>, with Excel's defaults."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/workbook.xml").decode("utf-8", "replace")
    m = re.search(r"<(?:\w+:)?calcPr\b[^>]*>", xml)
    a = _attrs(m.group(0)) if m else {}
    return (a.get("iterate") in ("1", "true"), int(a.get("iterateCount", 100)), float(a.get("iterateDelta", 0.001)))


def copy(src, dst) -> Path:
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with open(src, "rb") as a, open(dst, "wb") as b:
        b.write(a.read())
    return dst
