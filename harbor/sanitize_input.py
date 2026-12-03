"""Remove what an input workbook says about where its answer is, beyond what a person sees in the sheets.

    python3 harbor/sanitize_input.py --sources [--category Debugging ...] [--dry-run] [--jobs N]
    python3 harbor/sanitize_input.py --check [--sources | TASKS_DIR | FILE.xlsx --as Financial_Model ...]

Four things are rewritten, as an edit of the package's XML (no openpyxl round-trip; every other part is copied as is):

1. View state (all categories). Excel saves each sheet's cursor and scroll position and the open tab; the cursors sat
   on the cells that were cleared to make the task. Now: the first visible sheet is the active and only selected tab,
   every cursor is on A1, nothing is scrolled. Frozen panes stay: the frozen band's origin (the sheetView's
   topLeftCell) and xSplit/ySplit are kept, the scrollable pane is put back at the freeze cell.
2. Formats on empty cells (Financial_Model and Template). A cleared answer cell kept its number format, font and
   alignment, which no person sees on an empty cell but a program reads. Every empty cell, and every row and column
   style (which only empty cells inherit), gets the workbook's default cell format with its own fill and border kept.
   Not in Debugging: the grader compares font colour there cell by cell, empty cells included.
3. Style tables (all categories). Fonts, fills, borders, custom number formats and cell formats are put in an order
   fixed by their content (the hash of each entry, see order()) with duplicates merged and unused entries dropped,
   so a format's position says nothing about when it was added; the recently-used colours list is dropped.

4. Editing history in the package (all categories; harbor/sanitize_package.py): the calculation chain is removed,
   the shared strings are put in the order the cells first use them, and Excel's revision identifiers are removed.

The published inputs are already in this state. make_tasks.py runs sanitize() as the last step on the agent's input
(LibreOffice's re-save writes its own view state and style order) and check() on the whole task tree. --sources
rewrites the input workbooks of the extracted dataset (INPUT_DATA/spreadsheetbench-2-verified; goldens are not touched): an
original is backed up once (INPUT_DATA/spreadsheetbench-2-verified-backup-<date>-sanitize/) and replaced only if verify() finds
every cell's content byte-identical and every cell's resolved format identical (or, for 2, the default with the same
fill and border), and check() passes.

check() reads the package with its own parser (ElementTree for the workbook, views and styles) and reports every
violation of the state above; it exits 1 if there is any.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import posixpath
import re
import shutil
import sys
import zipfile
from datetime import date
from multiprocessing import Pool
from pathlib import Path
from xml.etree import ElementTree as ET

import sanitize_package  # harbor/, next to this file

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "INPUT_DATA" / "spreadsheetbench-2-verified"
CATEGORIES = ("Debugging", "Financial_Model", "Template")
STRIP = {"Financial_Model", "Template"}  # categories whose empty cells lose their invisible formats
TASK_PREFIX = {"debugging": "Debugging", "financial-model": "Financial_Model", "template": "Template"}
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

ATTRS = r"""(?:[^>"']|"[^"]*"|'[^']*')*"""  # a tag's attributes; a quoted value may hold '>' (sheet "Support >>")
SHEET_VIEWS = re.compile(r"<sheetViews>(.*?)</sheetViews>", re.S)
SHEET_DATA = re.compile(r"<sheetData>(.*)</sheetData>", re.S)
CELL = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
ROW = re.compile(r"<row\b[^>]*>")
COL = re.compile(r"<col\b[^>]*/>")
S_ATTR = re.compile(r'\ss="(\d+)"')
STYLE_ATTR = re.compile(r'\sstyle="(\d+)"')
# Parts that point into the style tables in ways this does not remap; none of the dataset's inputs has them.
UNSUPPORTED_PARTS = ("xl/tables/", "xl/pivotTables/", "xl/chartsheets/", "xl/dialogsheets/", "xl/macrosheets/")


def order(entry: str) -> str:
    """Where a style entry goes in its table: by the hash of its content. Fixed by content alone, like an
    alphabetical order, but entries that look alike (one number format, one colour) do not end up side by side, so
    "the last few formats" is no better than a random handful."""
    return hashlib.sha256(entry.encode("utf-8")).hexdigest()


class Unsupported(Exception):
    """A shape this tool does not know: refuse instead of guessing."""


# ---------------------------------------------------------------------------------------------------------------
# small helpers

def attr(tag: str, name: str) -> str | None:
    m = re.search(rf'\s{name}="([^"]*)"', tag)
    return m.group(1) if m else None


def set_attr(tag: str, name: str, value: str | None) -> str:
    """The open tag with the attribute set, or removed (None)."""
    new, n = re.subn(rf'\s{name}="[^"]*"', "" if value is None else f' {name}="{value}"', tag, count=1)
    if n or value is None:
        return new
    end = "/>" if tag.endswith("/>") else ">"
    return tag[: -len(end)].rstrip() + f' {name}="{value}"' + end


def col_number(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def offset(ref: str, dx: int, dy: int) -> str:
    m = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", ref)
    if not m:
        raise Unsupported(f"cell reference {ref!r}")
    return col_letters(col_number(m.group(1)) + dx) + str(int(m.group(2)) + dy)


def is_empty(body: str | None) -> bool:
    return body is None or not ("<v" in body or "<f" in body or "<is" in body)


def sheet_parts(workbook: str, rels: str) -> list[tuple[str, bool, str]]:
    """(name, visible, part) per sheet, in tab order."""
    target = {}
    for tag in re.findall(rf"<Relationship\b{ATTRS}>", rels):
        target[attr(tag, "Id")] = (attr(tag, "Target"), attr(tag, "Type") or "")
    block = re.search(r"<sheets>(.*?)</sheets>", workbook, re.S)
    if not block:
        raise Unsupported("no <sheets> in xl/workbook.xml")
    out = []
    for tag in re.findall(rf"<sheet\b{ATTRS}>", block.group(1)):
        t, kind = target[attr(tag, "r:id")]
        if not kind.endswith("/worksheet"):
            raise Unsupported(f"sheet {attr(tag, 'name')!r} is a {kind.rsplit('/', 1)[-1]}")
        part = t.lstrip("/") if t.startswith("/") else posixpath.normpath("xl/" + t)
        out.append((attr(tag, "name"), attr(tag, "state") not in ("hidden", "veryHidden"), part))
    return out


def first_visible(sheets) -> int:
    for i, (_, visible, _) in enumerate(sheets):
        if visible:
            return i
    raise Unsupported("no visible sheet")


# ---------------------------------------------------------------------------------------------------------------
# 1. view state

def reset_workbook_views(workbook: str, first: int) -> str:
    if "<customWorkbookViews" in workbook:
        raise Unsupported("custom workbook views")
    pattern = re.compile(rf"<workbookView\b{ATTRS}>")
    if not pattern.search(workbook):
        if first:
            raise Unsupported("no workbookView and the first sheet is hidden")
        return workbook

    def fix(m):
        tag = m.group(0)
        for name in ("activeTab", "firstSheet"):
            tag = set_attr(tag, name, str(first) if first else None)
        return tag

    return pattern.sub(fix, workbook)


def freeze(pane: str, origin: str) -> tuple[str, str, list[str]]:
    """(the scrollable pane's unscrolled top-left cell, the active pane, the panes besides topLeft) of a frozen
    pane. LibreOffice writes xSplit="0" for a row-only freeze, so the axes are told by value."""
    if attr(pane, "state") not in ("frozen", "frozenSplit"):
        raise Unsupported(f"pane state {attr(pane, 'state')!r} (a split that is not frozen)")
    xs, ys = (int(float(attr(pane, k) or 0)) for k in ("xSplit", "ySplit"))
    if not xs and not ys:
        raise Unsupported("frozen pane without a split")
    active = "bottomRight" if xs and ys else "topRight" if xs else "bottomLeft"
    panes = [name for name, there in (("topRight", xs), ("bottomLeft", ys), ("bottomRight", xs and ys)) if there]
    return offset(origin, xs, ys), active, panes


def reset_sheet_views(head: str, selected: bool) -> str:
    """The part of a worksheet before <sheetData>, with the view state neutral."""
    m = SHEET_VIEWS.search(head)
    if not m:
        raise Unsupported("no <sheetViews>")
    inner = m.group(1)
    tags = re.findall(rf"<sheetView\b{ATTRS}>", inner)
    if len(tags) != 1:
        raise Unsupported(f"{len(tags)} sheetViews")
    rest = inner.replace(tags[0], "", 1).replace("</sheetView>", "")
    unknown = set(re.findall(r"<([\w:]+)", rest)) - {"pane", "selection"}
    if unknown:
        raise Unsupported(f"sheetView holds {sorted(unknown)}")
    view = tags[0][:-2].rstrip() + ">" if tags[0].endswith("/>") else tags[0]
    view = set_attr(view, "tabSelected", "1" if selected else None)
    pane = re.search(rf"<pane\b{ATTRS}/>", rest)
    if pane:
        # The sheetView's topLeftCell is where the frozen band starts (a sheet scrolled before it was frozen): part
        # of the freeze, kept. Only the scrollable pane is moved back, to the cell right below and after the band.
        top_left, active, panes = freeze(pane.group(0), attr(view, "topLeftCell") or "A1")
        body = set_attr(set_attr(pane.group(0), "topLeftCell", top_left), "activePane", active)
        body += "".join(f'<selection pane="{name}" activeCell="A1" sqref="A1"/>' for name in panes)
    elif "<pane" in rest:
        raise Unsupported("a <pane> with content")
    else:
        view = set_attr(view, "topLeftCell", None)
        body = '<selection activeCell="A1" sqref="A1"/>'
    return head[: m.start(1)] + view + body + "</sheetView>" + head[m.end(1):]


# ---------------------------------------------------------------------------------------------------------------
# 2 + 3. formats on empty cells, style tables

def section(xml: str, tag: str):
    """(start, end, open tag, inner) of a top-level list of styles.xml, or None."""
    m = re.search(rf"<{tag}\b[^>]*?(?:/>|>(.*?)</{tag}>)", xml, re.S)
    if not m:
        return None
    return m.start(), m.end(), xml[m.start(): xml.index(">", m.start()) + 1], m.group(1) or ""


def children(inner: str, child: str) -> list[str]:
    return re.findall(rf"<{child}\b[^>]*?/>|<{child}\b[^>]*?>.*?</{child}>", inner, re.S)


def open_tag(item: str) -> tuple[str, str]:
    i = item.index(">") + 1
    return item[:i], item[i:]


def ids_of(xf: str) -> dict[str, int]:
    tag, _ = open_tag(xf)
    return {k: int(attr(tag, k) or 0) for k in ("numFmtId", "fontId", "fillId", "borderId")}


def with_ids(xf: str, **ids: int) -> str:
    tag, rest = open_tag(xf)
    for k, v in ids.items():
        if attr(tag, k) is not None or v:
            tag = set_attr(tag, k, str(v))
    return tag + rest


def neutral(default: str, xf: str) -> str:
    """The workbook's default cell format (cellXfs[0]: what an untouched cell has) with xf's fill and border."""
    mine, base = ids_of(xf), ids_of(default)
    tag, rest = open_tag(with_ids(default, fillId=mine["fillId"], borderId=mine["borderId"]))
    for flag, key in (("applyFill", "fillId"), ("applyBorder", "borderId")):
        tag = set_attr(tag, flag, None)
        if mine[key] != base[key]:
            tag = set_attr(tag, flag, "1")
    return tag + rest


def rebuild_styles(styles: str, used: set[tuple[int, bool]]) -> tuple[str, dict[tuple[int, bool], int]]:
    """styles.xml with its tables in content order, and (old cell format, stripped?) -> new cell format."""
    sec = {tag: section(styles, tag) for tag in ("numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs")}
    for tag in ("fonts", "fills", "borders", "cellXfs"):
        if sec[tag] is None:
            raise Unsupported(f"styles.xml has no <{tag}>")
    fonts, fills, borders = (children(sec[t][3], c) for t, c in (("fonts", "font"), ("fills", "fill"), ("borders", "border")))
    xfs = children(sec["cellXfs"][3], "xf")
    style_xfs = children(sec["cellStyleXfs"][3], "xf") if sec["cellStyleXfs"] else []
    formats = {int(attr(t, "numFmtId")): t for t in (children(sec["numFmts"][3], "numFmt") if sec["numFmts"] else [])}
    if not xfs or len(fills) < 2:
        raise Unsupported("styles.xml without a default cell format or the two built-in fills")
    if max((i for i, _ in used), default=0) >= len(xfs):
        raise Unsupported("a cell names a cell format that is not in styles.xml")

    # The cell formats that stay, still with the old table positions.
    wanted = {(i, strip): (neutral(xfs[0], xfs[i]) if strip else xfs[i]) for i, strip in used | {(0, False)}}
    refs = [ids_of(x) for x in list(wanted.values()) + style_xfs]

    def remap(items: list[str], key: str, fixed: int) -> tuple[list[str], dict[int, int]]:
        """Entries 0..fixed-1 stay (the default font and border, the two built-in fills); the others in use follow
        in content order, each content once."""
        if any(r[key] >= len(items) for r in refs):
            raise Unsupported(f"a cell format names a {key} that is not in styles.xml")
        head = items[:fixed]
        tail = sorted({items[r[key]] for r in refs} - set(head), key=order)
        table = head + tail
        return table, {i: table.index(items[i]) for i in {r[key] for r in refs} | set(range(fixed))}

    fonts, font_map = remap(fonts, "fontId", 1)
    fills, fill_map = remap(fills, "fillId", 2)
    borders, border_map = remap(borders, "borderId", 1)

    # Custom number formats (164 and up) are renumbered by format code; built-in ids keep their number.
    used_formats = {r["numFmtId"] for r in refs}
    custom = sorted({attr(formats[i], "formatCode") for i in used_formats if i >= 164 and i in formats}, key=order)
    if any(i >= 164 and i not in formats for i in used_formats):
        raise Unsupported("a cell format names a custom number format that is not defined")
    by_code = {code: 164 + k for k, code in enumerate(custom)}
    format_map = {i: (by_code[attr(formats[i], "formatCode")] if i >= 164 else i) for i in used_formats}
    kept = [formats[i] for i in sorted(used_formats) if i < 164 and i in formats]
    seen = set()
    for i in sorted(used_formats):
        if i >= 164 and format_map[i] not in seen:
            seen.add(format_map[i])
            kept.append((format_map[i], set_attr(formats[i], "numFmtId", str(format_map[i]))))
    kept = [k for k in kept if isinstance(k, str)] + [t for _, t in sorted(k for k in kept if isinstance(k, tuple))]

    def move(xf: str) -> str:
        r = ids_of(xf)
        return with_ids(xf, numFmtId=format_map[r["numFmtId"]], fontId=font_map[r["fontId"]],
                        fillId=fill_map[r["fillId"]], borderId=border_map[r["borderId"]])

    moved = {key: move(xf) for key, xf in wanted.items()}
    default = moved[(0, False)]
    table = [default] + sorted(set(moved.values()) - {default}, key=order)
    position = {xf: i for i, xf in enumerate(table)}
    xf_map = {key: position[xf] for key, xf in moved.items()}

    new = {"fonts": fonts, "fills": fills, "borders": borders, "cellXfs": table, "numFmts": kept,
           "cellStyleXfs": [move(x) for x in style_xfs]}
    for tag in sorted((t for t in sec if sec[t]), key=lambda t: -sec[t][0]):  # from the end, so offsets stay valid
        start, end, head, _ = sec[tag]
        items = new[tag]
        if not items:
            block = ""
        else:
            head = head[:-2].rstrip() + ">" if head.endswith("/>") else head
            block = set_attr(head, "count", str(len(items))) + "".join(items) + f"</{tag}>"
        styles = styles[:start] + block + styles[end:]
    # The colours the author picked last: on a colour-coding task they can be the planted ones.
    styles = re.sub(r"<mruColors>.*?</mruColors>", "", styles, flags=re.S)
    styles = re.sub(r"<colors>\s*</colors>|<colors\s*/>", "", styles)
    return styles, xf_map


def split_sheet(xml: str) -> tuple[str, str, str]:
    """(before the rows, the rows, after the rows) of a worksheet part."""
    m = SHEET_DATA.search(xml)
    if m:
        return xml[: m.start(1)], m.group(1), xml[m.end(1):]
    i = xml.find("<sheetData")
    if i < 0:
        raise Unsupported("no <sheetData>")
    return xml[:i], "", xml[i:]


def formats_used(head: str, rows: str, strip: bool) -> set[tuple[int, bool]]:
    """(cell format, on something empty?) for every cell, row and column of a sheet. A row or column style only
    shows on cells that have no entry of their own, so it counts as empty."""
    used = {(int(m.group(1)), strip) for tag in COL.findall(head) for m in [STYLE_ATTR.search(tag)] if m}
    used |= {(int(m.group(1)), strip) for tag in ROW.findall(rows) for m in [S_ATTR.search(tag)] if m}
    for m in CELL.finditer(rows):
        s = S_ATTR.search(m.group(1))
        used.add((int(s.group(1)) if s else 0, strip and is_empty(m.group(2))))
    return used


def restyle(head: str, rows: str, strip: bool, xf_map: dict) -> tuple[str, str]:
    def col(m):
        tag = m.group(0)
        s = STYLE_ATTR.search(tag)
        return tag if not s else tag[: s.start()] + f' style="{xf_map[(int(s.group(1)), strip)]}"' + tag[s.end():]

    def row(m):
        tag = m.group(0)
        s = S_ATTR.search(tag)
        return tag if not s else tag[: s.start()] + f' s="{xf_map[(int(s.group(1)), strip)]}"' + tag[s.end():]

    def cell(m):
        attrs, body = m.group(1), m.group(2)
        s = S_ATTR.search(attrs)
        old = int(s.group(1)) if s else 0
        new = xf_map[(old, strip and is_empty(body))]
        if new == old:
            return m.group(0)
        attrs = attrs[: s.start()] + f' s="{new}"' + attrs[s.end():] if s else attrs + f' s="{new}"'
        return "<c" + attrs + ("/>" if body is None else ">" + body + "</c>")

    return COL.sub(col, head), CELL.sub(cell, ROW.sub(row, rows))


# ---------------------------------------------------------------------------------------------------------------
# the package

def read_package(path) -> tuple[list[zipfile.ZipInfo], dict[str, bytes]]:
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        return infos, {i.filename: z.read(i.filename) for i in infos}


def sanitize(path, category: str, out=None, package: bool = True) -> dict:
    """Rewrite the workbook at path (or into out) and return what changed. package=False leaves out step 4, so that
    verify() can compare the result with the original part by part."""
    path = Path(path)
    strip = category in STRIP
    infos, files = read_package(path)
    bad = [n for n in files if n.startswith(UNSUPPORTED_PARTS)]
    if bad:
        raise Unsupported(f"parts this does not remap: {bad[:3]}")
    text = lambda name: files[name].decode("utf-8")  # noqa: E731
    workbook = text("xl/workbook.xml")
    sheets = sheet_parts(workbook, text("xl/_rels/workbook.xml.rels"))
    first = first_visible(sheets)
    files["xl/workbook.xml"] = reset_workbook_views(workbook, first).encode("utf-8")

    split, used = {}, set()
    for i, (_, _, part) in enumerate(sheets):
        head, rows, tail = split_sheet(text(part))
        if "<customSheetViews" in tail:
            raise Unsupported("custom sheet views")
        split[part] = (reset_sheet_views(head, i == first), rows, tail)
        used |= formats_used(head, rows, strip)
    styles = text("xl/styles.xml")
    before = len(children(section(styles, "cellXfs")[3], "xf"))
    styles, xf_map = rebuild_styles(styles, used)
    files["xl/styles.xml"] = styles.encode("utf-8")
    for part, (head, rows, tail) in split.items():
        head, rows = restyle(head, rows, strip, xf_map)
        files[part] = (head + rows + tail).encode("utf-8")

    target = Path(out) if out else path
    tmp = target.with_name(target.name + ".sanitize")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for info in infos:
            z.writestr(info, files[info.filename])
    os.replace(tmp, target)
    info = {"sheets": len(sheets), "cell_formats": [before, len(set(xf_map.values()))],
            "stripped_formats": sum(1 for (i, s) in xf_map if s and i)}
    if package:
        info["package"] = sanitize_package.clean(target)
    return info


# ---------------------------------------------------------------------------------------------------------------
# check: the state above, read with its own parser

def _styles(data: bytes) -> dict:
    root = ET.fromstring(data)

    def items(tag):
        el = root.find(NS + tag)
        return [] if el is None else list(el)

    text = lambda el: ET.tostring(el, encoding="unicode")  # noqa: E731
    custom = {int(e.get("numFmtId")): e.get("formatCode") for e in items("numFmts")}

    def xf(el):
        ids = {k: int(el.get(k, 0)) for k in ("numFmtId", "fontId", "fillId", "borderId")}
        rest = tuple(sorted((k, v) for k, v in el.attrib.items()
                            if k not in ids and k not in ("applyFill", "applyBorder")))
        return ids, rest, tuple(text(c) for c in el)

    return {"fonts": [text(e) for e in items("fonts")], "fills": [text(e) for e in items("fills")],
            "borders": [text(e) for e in items("borders")], "custom": custom,
            "xfs": [xf(e) for e in items("cellXfs")], "xf_text": [text(e) for e in items("cellXfs")],
            "style_xfs": [xf(e) for e in items("cellStyleXfs")],
            "mru": root.find(f"{NS}colors/{NS}mruColors") is not None}


def _resolved(st: dict, xf) -> tuple:
    """A cell format by content: (number format, font, fill, border, the rest)."""
    ids, rest, kids = xf
    code = st["custom"].get(ids["numFmtId"], ids["numFmtId"])
    return (code, st["fonts"][ids["fontId"]], st["fills"][ids["fillId"]], st["borders"][ids["borderId"]], rest, kids)


def _bool(v) -> bool:
    return v in ("1", "true")


def _check_views(part: str, data: bytes, selected: bool) -> list[str]:
    out, views = [], None
    for _, el in ET.iterparse(io.BytesIO(data), events=("end",)):
        if el.tag == NS + "sheetViews":
            views = el
            break
        if el.tag == NS + "sheetData":
            break
    if views is None or len(views) != 1:
        return [f"{part}: expected one sheetView"]
    view = views[0]
    if _bool(view.get("tabSelected")) != selected:
        out.append(f"{part}: tabSelected is {view.get('tabSelected')!r}, the sheet is {'' if selected else 'not '}the first visible one")
    panes, selections = view.findall(NS + "pane"), view.findall(NS + "selection")
    if len(view) != len(panes) + len(selections):
        out.append(f"{part}: sheetView holds more than a pane and selections")
    for s in selections:
        if s.get("activeCell", "A1") != "A1" or s.get("sqref", "A1") != "A1":
            out.append(f"{part}: cursor on {s.get('activeCell')} ({s.get('sqref')})")
    if not panes:
        if view.get("topLeftCell"):
            out.append(f"{part}: scrolled to {view.get('topLeftCell')}")
        if len(selections) != 1 or selections[0].get("pane", "topLeft") != "topLeft":
            out.append(f"{part}: expected one selection")
        return out
    pane = panes[0]
    xs, ys = (int(float(pane.get(k, 0))) for k in ("xSplit", "ySplit"))
    if len(panes) != 1 or pane.get("state") not in ("frozen", "frozenSplit") or not (xs or ys):
        return out + [f"{part}: a pane that is not a frozen one"]
    origin = re.fullmatch(r"([A-Z]+)(\d+)", view.get("topLeftCell", "A1"))
    want = col_letters(col_number(origin.group(1)) + xs) + str(int(origin.group(2)) + ys)
    if pane.get("topLeftCell") != want:
        out.append(f"{part}: frozen sheet scrolled to {pane.get('topLeftCell')}, the freeze cell is {want}")
    active = "bottomRight" if xs and ys else "topRight" if xs else "bottomLeft"
    if pane.get("activePane") != active:
        out.append(f"{part}: activePane {pane.get('activePane')!r}, expected {active}")
    expected = {n for n, there in (("topRight", xs), ("bottomLeft", ys), ("bottomRight", xs and ys)) if there}
    if {s.get("pane", "topLeft") for s in selections} != expected or len(selections) != len(expected):
        out.append(f"{part}: selections for {sorted(s.get('pane', 'topLeft') for s in selections)}, expected {sorted(expected)}")
    return out


def check(path, category: str) -> list[str]:
    """Every way the workbook differs from the sanitized state; empty if it is clean."""
    strip = category in STRIP
    try:
        _, files = read_package(path)
        out = [f"{n}: a part this tool does not handle" for n in files if n.startswith(UNSUPPORTED_PARTS)]
        wb = ET.fromstring(files["xl/workbook.xml"])
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(files["xl/_rels/workbook.xml.rels"])}
        sheets = [(s.get("state") not in ("hidden", "veryHidden"),
                   rels[s.get(RID)].lstrip("/") if rels[s.get(RID)].startswith("/") else posixpath.normpath("xl/" + rels[s.get(RID)]))
                  for s in wb.find(NS + "sheets")]
        first = next(i for i, (visible, _) in enumerate(sheets) if visible)
        if wb.find(NS + "customWorkbookViews") is not None:
            out.append("workbook: custom workbook views")
        for v in wb.iter(NS + "workbookView"):
            for k in ("activeTab", "firstSheet"):
                if int(v.get(k, 0)) != first:
                    out.append(f"workbook: {k} is {v.get(k, 0)}, the first visible sheet is {first}")
        st = _styles(files["xl/styles.xml"])
        if st["mru"]:
            out.append("styles: recently-used colours list")
        # The order sanitize() writes is by the hash of the entries' own XML, so that is read from the
        # file's text; duplicates and unused entries are told from the parsed tables.
        styles = files["xl/styles.xml"].decode("utf-8")
        for name, fixed in (("fonts", 1), ("fills", 2), ("borders", 1)):
            raw = children(section(styles, name)[3], name[:-1])
            if raw[fixed:] != sorted(raw[fixed:], key=order):
                out.append(f"styles: {name} not in content order")
            if len(set(st[name])) != len(st[name]):
                out.append(f"styles: duplicate {name}")
            ids = {x[0][name[:-1] + "Id"] for x in st["xfs"] + st["style_xfs"]}
            if set(range(fixed, len(st[name]))) - ids:
                out.append(f"styles: unused {name}")
        formats = section(styles, "numFmts")
        raw = [(int(attr(t, "numFmtId")), attr(t, "formatCode")) for t in (children(formats[3], "numFmt") if formats else [])]
        codes = [code for i, code in raw if i >= 164]
        if codes != sorted(set(codes), key=order) or [i for i, _ in raw if i >= 164] != list(range(164, 164 + len(codes))):
            out.append("styles: custom number formats not in content order or with duplicates")
        if set(st["custom"]) - {x[0]["numFmtId"] for x in st["xfs"] + st["style_xfs"]}:
            out.append("styles: unused number formats")
        tail = st["xf_text"][1:]
        if len(set(st["xf_text"])) != len(st["xf_text"]):
            out.append("styles: duplicate cell formats")
        raw = children(section(styles, "cellXfs")[3], "xf")
        if raw[1:] != sorted(raw[1:], key=order):
            out.append("styles: cell formats not in content order")
        plain = (st["xfs"][0][0]["numFmtId"], st["xfs"][0][0]["fontId"], st["xfs"][0][1], st["xfs"][0][2])
        dressed = {i for i, (ids, rest, kids) in enumerate(st["xfs"]) if (ids["numFmtId"], ids["fontId"], rest, kids) != plain}
        used = {0}
        for i, (_, part) in enumerate(sheets):
            xml = files[part].decode("utf-8")
            out += _check_views(part, files[part], i == first)
            if "<customSheetViews" in xml:
                out.append(f"{part}: custom sheet views")
            head, rows, _ = split_sheet(xml)
            here = formats_used(head, rows, strip)
            used |= {s for s, _ in here}
            bad = sorted(s for s, empty in here if empty and s in dressed)
            if bad:
                out.append(f"{part}: empty cells, rows or columns with a number format, font or alignment (cell formats {bad[:5]})")
        if set(range(len(tail) + 1)) - used:
            out.append("styles: unused cell formats")
        return out + sanitize_package.check_files(files)
    except Exception as e:  # a file check() cannot read is not a clean file
        return [f"unreadable: {e!r}"]


# ---------------------------------------------------------------------------------------------------------------
# verify: nothing but the intended changed

def _mask_head(head: str) -> str:
    head = SHEET_VIEWS.sub("<sheetViews/>", head)
    return COL.sub(lambda m: STYLE_ATTR.sub("", m.group(0)), head)


def verify(before, after, category: str) -> list[str]:
    """Differences between a workbook and its sanitized copy other than the intended ones."""
    strip = category in STRIP
    (bi, b), (ai, a) = read_package(before), read_package(after)
    out = []
    if [i.filename for i in bi] != [i.filename for i in ai]:
        return ["package members differ"]
    wb = b["xl/workbook.xml"].decode("utf-8")
    parts = [p for _, _, p in sheet_parts(wb, b["xl/_rels/workbook.xml.rels"].decode("utf-8"))]
    for name in b:
        if name not in parts and name not in ("xl/workbook.xml", "xl/styles.xml") and a[name] != b[name]:
            out.append(f"{name}: changed")
    cut = lambda x: re.sub(rf"<workbookView\b{ATTRS}>", "", x)  # noqa: E731
    if cut(wb) != cut(a["xl/workbook.xml"].decode("utf-8")):
        out.append("xl/workbook.xml: changed outside the workbook view")
    sb, sa = _styles(b["xl/styles.xml"]), _styles(a["xl/styles.xml"])
    def keep(x):
        x = re.sub(r"<(numFmts|fonts|fills|borders|cellStyleXfs|cellXfs)\b.*?</\1>|<numFmts\b[^>]*/>|<mruColors>.*?</mruColors>", "", x, flags=re.S)
        return re.sub(r"<colors>\s*</colors>|<colors\s*/>", "", x)

    if keep(b["xl/styles.xml"].decode("utf-8")) != keep(a["xl/styles.xml"].decode("utf-8")):
        out.append("xl/styles.xml: changed outside the rebuilt tables")
    if [_resolved(sb, x) for x in sb["style_xfs"]] != [_resolved(sa, x) for x in sa["style_xfs"]]:
        out.append("xl/styles.xml: a named cell style changed")
    pairs = set()
    for part in parts:
        (hb, rb, tb), (ha, ra, ta) = split_sheet(b[part].decode("utf-8")), split_sheet(a[part].decode("utf-8"))
        if _mask_head(hb) != _mask_head(ha) or tb != ta:
            out.append(f"{part}: changed outside the views, cells and styles")
        cols_b, cols_a = COL.findall(hb), COL.findall(ha)
        rows_b, rows_a = ROW.findall(rb), ROW.findall(ra)
        if len(cols_b) != len(cols_a) or len(rows_b) != len(rows_a):
            out.append(f"{part}: rows or columns differ")
            continue
        for x, y in zip(cols_b, cols_a):
            sx, sy = STYLE_ATTR.search(x), STYLE_ATTR.search(y)
            if (sx is None) != (sy is None):
                out.append(f"{part}: a column gained or lost its style")
            elif sx:
                pairs.add((int(sx.group(1)), int(sy.group(1)), strip))
        for x, y in zip(rows_b, rows_a):
            sx, sy = S_ATTR.search(x), S_ATTR.search(y)
            if S_ATTR.sub("", x) != S_ATTR.sub("", y) or (sx is None) != (sy is None):
                out.append(f"{part}: a row changed")
                break
            if sx:
                pairs.add((int(sx.group(1)), int(sy.group(1)), strip))
        cb, ca = CELL.finditer(rb), CELL.finditer(ra)
        n = 0
        for x, y in zip(cb, ca):
            n += 1
            ax, ay = x.group(1), y.group(1)
            sx, sy = S_ATTR.search(ax), S_ATTR.search(ay)
            if x.group(2) != y.group(2) or S_ATTR.sub("", ax) != S_ATTR.sub("", ay):
                out.append(f"{part}: cell {attr(ax, 'r')} changed")
                break
            pairs.add((int(sx.group(1)) if sx else 0, int(sy.group(1)) if sy else 0, strip and is_empty(x.group(2))))
        if next(cb, None) is not None or next(ca, None) is not None:
            out.append(f"{part}: cell count differs")
    default = _resolved(sa, sa["xfs"][0])
    for old, new, stripped in sorted(pairs):
        was, now = _resolved(sb, sb["xfs"][old]), _resolved(sa, sa["xfs"][new])
        want = (default[0], default[1], was[2], was[3], default[4], default[5]) if stripped else was
        if now != want:
            out.append(f"cell format {old} -> {new}{' (empty)' if stripped else ''}: resolved format differs")
    return out


# ---------------------------------------------------------------------------------------------------------------
# command line

def source_inputs(categories) -> list[tuple[str, Path]]:
    out, goldens = {}, set()
    if not any((SOURCE / cat / "dataset.json").is_file() for cat in categories):
        raise SystemExit(f"Extract the selected categories to {SOURCE} with <category>/dataset.json inside it.")
    for cat in categories:
        if not (SOURCE / cat / "dataset.json").is_file():
            continue
        for row in json.loads((SOURCE / cat / "dataset.json").read_text()):
            out[SOURCE / cat / row["spreadsheet_path"]] = cat
            goldens.add(SOURCE / cat / row["golden_response_path"])
    shared = goldens & set(out)
    if shared:
        raise SystemExit(f"an input is also a golden, which must not change: {sorted(map(str, shared))[:3]}")
    return sorted((cat, p) for p, cat in out.items())


def task_inputs(tree: Path) -> list[tuple[str, Path]]:
    out = []
    for f in sorted(tree.glob("*/environment/input.xlsx")):
        prefix = next((p for p in TASK_PREFIX if f.parent.parent.name.startswith(p + "-")), None)
        if prefix is None:
            raise SystemExit(f"cannot tell the category of {f.parent.parent.name}")
        out.append((TASK_PREFIX[prefix], f))
    return out


def _check_one(job):
    cat, path = job
    return str(path), check(path, cat)


def check_all(jobs, workers: int) -> dict[str, list[str]]:
    with Pool(workers) as pool:
        return {p: v for p, v in pool.imap_unordered(_check_one, jobs, chunksize=1) if v}


def _sanitize_source(job):
    cat, path, backup, dry = job
    work = path.with_name(path.name + ".work")
    try:
        if not check(path, cat):
            return str(path), "clean", {}
        styled = path.with_name(path.name + ".styled")
        try:
            info = sanitize(path, cat, out=styled, package=False)
            info["package"] = sanitize_package.clean(styled, out=work)
            problems = verify(path, styled, cat) + sanitize_package.verify(styled, work) + check(work, cat)
        finally:
            if styled.exists():
                styled.unlink()
        if problems:
            return str(path), "failed", {"problems": problems[:8]}
        if not dry:
            keep = backup / path.relative_to(SOURCE)
            if not keep.exists():
                keep.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(path, keep)
            os.replace(work, path)
        return str(path), "sanitized", info
    except Exception as e:
        return str(path), "failed", {"problems": [repr(e)]}
    finally:
        if work.exists():
            work.unlink()


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("paths", nargs="*", type=Path, help="with --check: task trees or workbooks")
    ap.add_argument("--sources", action="store_true", help=f"the input workbooks of {SOURCE.relative_to(ROOT)}")
    ap.add_argument("--check", action="store_true", help="report violations, change nothing")
    ap.add_argument("--category", action="append", choices=CATEGORIES)
    ap.add_argument("--as", dest="as_category", choices=CATEGORIES, help="the category of workbooks given by path")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--jobs", type=int, default=6)
    ap.add_argument("--report", type=Path, default=ROOT / "results" / "harbor" / "sanitize-input" / "sources.json")
    args = ap.parse_args()
    categories = args.category or CATEGORIES
    if args.check:
        jobs = source_inputs(categories) if args.sources else []
        for p in args.paths:
            if p.is_dir():
                jobs += task_inputs(p)
            elif args.as_category:
                jobs.append((args.as_category, p))
            else:
                raise SystemExit(f"{p}: --as CATEGORY is needed for a single workbook")
        bad = check_all(jobs, args.jobs)
        for path, problems in sorted(bad.items()):
            print(path)
            for line in problems[:6]:
                print("   ", line)
        print(f"{len(jobs) - len(bad)} of {len(jobs)} workbook(s) clean")
        raise SystemExit(1 if bad else 0)
    if not args.sources:
        raise SystemExit("--sources or --check")
    backup = SOURCE.with_name(f"{SOURCE.name}-backup-{date.today().isoformat()}-sanitize")
    jobs = [(cat, p, backup, args.dry_run) for cat, p in source_inputs(categories)]
    with Pool(args.jobs) as pool:
        results = list(pool.imap_unordered(_sanitize_source, jobs, chunksize=1))
    report = {p: {"status": s, **info} for p, s, info in sorted(results)}
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, indent=1))
    counts = {s: sum(1 for _, x, _ in results if x == s) for s in ("sanitized", "clean", "failed")}
    for p, s, info in sorted(results):
        if s == "failed":
            print(p, *info["problems"][:4], sep="\n    ")
    print(("would sanitize" if args.dry_run else "sanitized"), counts, "report:", args.report)
    raise SystemExit(1 if counts["failed"] else 0)


if __name__ == "__main__":
    main()
