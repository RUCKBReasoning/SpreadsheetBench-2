"""The colour Excel shows for a cell fill, and the requests that give a converted Sheet the same.

Google's import gets three kinds of fill wrong (checked against desktop Excel with
scripts/fill_oracle.py and scripts/fill_live.py, 2026-10-30):
- pattern fills (mediumGray, lightHorizontal, ...) become one of their two colours. Excel
  shows the pattern colour over the background, which at normal zoom reads as their mix in
  proportion to how much of the cell the pattern covers (COVERAGE);
- gradient fills are dropped;
- tinted colours come out up to 3/255 off: Excel tints in Windows' integer HLS space
  (tinted below), which the import doesn't reproduce.
RGB, indexed and untinted theme colours import exactly, so those cells are left alone. (A
centre-across-selection span becomes a merge in the import, drawn in its first cell's fill,
so it shows the same band as Excel without a patch.)

Sheets has no pattern or gradient fills, so a solid colour of the mix is the closest it gets.
"""

import re
import zipfile
from collections import Counter
from xml.etree import ElementTree

import openpyxl
from openpyxl.cell.cell import MergedCell

# Fraction of the cell drawn in the pattern colour, measured from Excel's own rendering
# (black on white, scripts/fill_oracle.py). The navy-on-yellow cases confirm a linear mix.
COVERAGE = {
    "darkGray": 0.7216, "mediumGray": 0.4980, "lightGray": 0.2784, "gray125": 0.1529, "gray0625": 0.0745,
    "darkHorizontal": 0.4980, "darkVertical": 0.4980, "darkDown": 0.4980, "darkUp": 0.4980, "darkGrid": 0.5020,
    "darkTrellis": 0.7333, "lightHorizontal": 0.2667, "lightVertical": 0.2745, "lightDown": 0.2902,
    "lightUp": 0.2902, "lightGrid": 0.4588, "lightTrellis": 0.3882,
}
# Theme colour order in SpreadsheetML: index 0/1 and 2/3 are swapped against the clrScheme order
THEME_ORDER = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
               "hlink", "folHlink"]
HLSMAX = 240  # Windows ColorRGBToHLS / ColorHLSToRGB scale
BLACK, WHITE = (0, 0, 0), (255, 255, 255)


# ---- colours ---------------------------------------------------------------------------------

def _div(a, b):  # C integer division, as in the Windows routines
    q = abs(a) // abs(b)
    return q if (a >= 0) == (b > 0) else -q


def _rgb_to_hls(r, g, b):
    M = HLSMAX
    mx, mn = max(r, g, b), min(r, g, b)
    lum = _div((mx + mn) * M + 255, 510)
    if mx == mn:
        return _div(2 * M, 3), lum, 0
    d = mx - mn
    sat = (_div(d * M + _div(mx + mn, 2), mx + mn) if lum <= M // 2
           else _div(d * M + _div(510 - mx - mn, 2), 510 - mx - mn))
    rd, gd, bd = (_div((mx - c) * (M // 6) + d // 2, d) for c in (r, g, b))
    hue = bd - gd if r == mx else M // 3 + rd - bd if g == mx else 2 * M // 3 + gd - rd
    return hue % M if hue < 0 or hue > M else hue, lum, sat


def _hue(n1, n2, h):
    M = HLSMAX
    h = h + M if h < 0 else h - M if h > M else h
    if h < M // 6:
        return n1 + _div((n2 - n1) * h + M // 12, M // 6)
    if h < M // 2:
        return n2
    if h < 2 * M // 3:
        return n1 + _div((n2 - n1) * (2 * M // 3 - h) + M // 12, M // 6)
    return n1


def _hls_to_rgb(h, lum, sat):
    M = HLSMAX
    if sat == 0:
        v = _div(lum * 255 + M // 2, M)
        return v, v, v
    m2 = _div(lum * (M + sat) + M // 2, M) if lum <= M // 2 else lum + sat - _div(lum * sat + M // 2, M)
    m1 = 2 * lum - m2
    return tuple(max(0, min(255, _div(_hue(m1, m2, hh) * 255 + M // 2, M))) for hh in (h + M // 3, h, h - M // 3))


def tinted(rgb, tint):
    """Excel's tint: lightness scaled in Windows' integer HLS, the tint to 3 decimals (it is
    stored as n/32767), the result truncated. Exact on all 132 oracle cases."""
    t = round(tint or 0, 3)
    if t == 0:
        return rgb  # no HLS round trip, which would lose a step
    h, lum, sat = _rgb_to_hls(*rgb)
    lum = int(lum * (1 + t)) if t < 0 else int(lum * (1 - t) + (HLSMAX - HLSMAX * (1 - t)))
    return _hls_to_rgb(h, lum, sat)


def theme_colors(wb):
    """The workbook theme's 12 colours in SpreadsheetML index order."""
    xml = wb.loaded_theme.decode("utf-8") if isinstance(wb.loaded_theme, bytes) else (wb.loaded_theme or "")
    out = []
    for name in THEME_ORDER:
        m = re.search(rf"<a:{name}>.*?(?:srgbClr val|lastClr)=\"([0-9A-Fa-f]{{6}})\"", xml, re.S)
        out.append(tuple(int(m.group(1)[i:i + 2], 16) for i in (0, 2, 4)) if m else None)
    return out


def color(c, theme, palette, auto):
    """An openpyxl Color as (r, g, b); `auto` for automatic and system colours."""
    if c is None:
        return auto
    if c.type == "rgb" and isinstance(c.rgb, str):
        base = tuple(int(c.rgb[-6:][i:i + 2], 16) for i in (0, 2, 4))
    elif c.type == "theme" and c.theme is not None and c.theme < len(theme) and theme[c.theme]:
        base = theme[c.theme]
    elif c.type == "indexed" and c.indexed is not None and c.indexed < min(len(palette), 64):
        v = palette[c.indexed]
        base = tuple(int(v[-6:][i:i + 2], 16) for i in (0, 2, 4))
    else:
        return auto  # auto, system foreground/background (indexed 64/65)
    return tinted(base, c.tint)


def _mix(a, b, t):
    """a with fraction t of b over it."""
    return tuple(round(x + (y - x) * t) for x, y in zip(a, b))


def _ramp(stops, theme, palette):
    """Gradient stops as a function of position 0..1 (piecewise linear, flat past the ends)."""
    pts = sorted((s.position, color(s.color, theme, palette, WHITE)) for s in stops)

    def f(x):
        if x <= pts[0][0]:
            return pts[0][1]
        for (p0, c0), (p1, c1) in zip(pts, pts[1:]):
            if x <= p1:
                return _mix(c0, c1, (x - p0) / (p1 - p0) if p1 > p0 else 1)
        return pts[-1][1]
    return f


def _mean(cols):
    cols = list(cols)
    return tuple(round(sum(c[k] for c in cols) / len(cols)) for k in range(3))


def displayed(fill, theme, palette, present=(True, True)):
    """(rgb, kind) for the colour Excel shows for a fill, or None for no fill.

    kind says why the import gets it wrong: "pattern", "gradient", "tint"; None when the
    import already shows this colour. present: whether the patternFill has fgColor/bgColor
    elements; a missing one is automatic (openpyxl reads it as black, 00000000).
    """
    if fill is None:
        return None
    if fill.tagname == "gradientFill":
        if not fill.stop:
            return None
        f = _ramp(fill.stop, theme, palette)
        n = 24
        steps = [(i + .5) / n for i in range(n)]
        if fill.type == "path":  # stop 0 on the inner rectangle (left..right, top..bottom), the last on the edges
            l, r, t, b = fill.left or 0, fill.right or 0, fill.top or 0, fill.bottom or 0

            def d(x, lo, hi):
                return (lo - x) / lo if x < lo and lo else (x - hi) / (1 - hi) if x > hi and hi < 1 else 0
            return _mean(f(max(d(x, l, r), d(y, t, b))) for x in steps for y in steps), "gradient"
        return _mean(f(x) for x in steps), "gradient"  # linear: the mean is the same at any angle
    kind = fill.fill_type
    if kind in (None, "none"):
        return None
    fg = color(fill.fgColor, theme, palette, BLACK) if present[0] else BLACK  # the pattern (solid: the colour)
    if kind == "solid":
        return fg, ("tint" if present[0] and round(fill.fgColor.tint or 0, 3) else None)
    bg = color(fill.bgColor, theme, palette, WHITE) if present[1] else WHITE  # the cell behind it
    return _mix(bg, fg, COVERAGE.get(kind, 0.5)), "pattern"


# ---- requests ---------------------------------------------------------------------------------

def _rect_runs(cells):
    """{(row, col): rgb} (0-based) → [(r0, r1, c0, c1, rgb)] half-open rectangles: runs of one
    colour along each row, then identical runs on consecutive rows merged."""
    by_row = {}
    for (r, c), rgb in cells.items():
        by_row.setdefault(r, {})[c] = rgb
    runs = []
    for r in sorted(by_row):
        run = None
        for c in sorted(by_row[r]):
            rgb = by_row[r][c]
            if run and c == run[1] and rgb == run[2]:
                run[1] += 1
            else:
                if run:
                    runs.append((r, *run))
                run = [c, c + 1, rgb]
        runs.append((r, *run))
    open_, out = {}, []
    for r, c0, c1, rgb in runs:
        k = (c0, c1, rgb)
        if k in open_ and open_[k][1] == r:
            open_[k][1] = r + 1
            continue
        if k in open_:
            out.append((*open_[k], c0, c1, rgb))
        open_[k] = [r, r + 1]
    out += [(r0, r1, c0, c1, rgb) for (c0, c1, rgb), (r0, r1) in open_.items()]
    return sorted(out)


def _colour_elements(path):
    """[(has fgColor, has bgColor)] per fill in styles.xml order (openpyxl keeps that order)."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    try:
        with zipfile.ZipFile(path) as z:
            root = ElementTree.fromstring(z.read("xl/styles.xml"))
    except (KeyError, ElementTree.ParseError):
        return []
    fills, out = root.find(f"{ns}fills"), []
    for f in (fills if fills is not None else []):
        pf = f.find(f"{ns}patternFill")
        out.append((pf is None or pf.find(f"{ns}fgColor") is not None, pf is None or pf.find(f"{ns}bgColor") is not None))
    return out


def resolver(path):
    """(workbook, cell → (rgb, kind) or None): each cell's fill as Excel shows it."""
    wb = openpyxl.load_workbook(path)
    theme, palette, present, memo = theme_colors(wb), wb._colors, _colour_elements(path), {}

    def resolve(cell):
        if isinstance(cell, MergedCell) or not cell.has_style:
            return None
        fid = cell._style.fillId
        if fid not in memo:
            memo[fid] = displayed(wb._fills[fid], theme, palette, present[fid] if fid < len(present) else (True, True))
        return memo[fid]
    return wb, resolve


def fill_patches(path):
    """{sheet title: [(r0, r1, c0, c1, rgb)]} for the cells whose fill the import gets wrong,
    and Counter of their kinds (cells)."""
    wb, resolve = resolver(path)
    kinds, out = Counter(), {}
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for cell in row:
                d = resolve(cell)
                if d and d[1]:
                    cells[(cell.row - 1, cell.column - 1)] = d[0]
                    kinds[d[1]] += 1
        if cells:
            out[ws.title] = _rect_runs(cells)
    wb.close()
    return out, kinds


def fill_requests(patches, sheet_ids):
    reqs = []
    for title, rects in patches.items():
        if title not in sheet_ids:
            continue
        for r0, r1, c0, c1, rgb in rects:
            reqs.append({"repeatCell": {
                "range": {"sheetId": sheet_ids[title], "startRowIndex": r0, "endRowIndex": r1,
                          "startColumnIndex": c0, "endColumnIndex": c1},
                "cell": {"userEnteredFormat": {"backgroundColorStyle": {"rgbColor": {
                    k: v / 255 for k, v in zip(("red", "green", "blue"), rgb)}}}},
                "fields": "userEnteredFormat.backgroundColorStyle"}})
    return reqs


def patch_fills(sheets, sid, path, chunk=500):
    """Recolour the cells whose fill the import gets wrong; returns counts for the record."""
    from .google import retry
    patches, kinds = fill_patches(path)
    if not patches:
        return {"cells": 0, "ranges": 0}
    meta = retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="sheets.properties(sheetId,title)").execute())
    ids = {s["properties"]["title"]: s["properties"]["sheetId"] for s in meta["sheets"]}
    reqs = fill_requests(patches, ids)
    for i in range(0, len(reqs), chunk):
        body = {"requests": reqs[i:i + chunk]}
        retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body=body).execute())
    return {"cells": sum(kinds.values()), "ranges": len(reqs), "kinds": dict(kinds)}
