"""Hidden data sheets for native rules: tables a formula reads instead of Apps Script code.

One hidden sheet, _xl_native, holds every block a workbook's rules asked for (ctx.data),
side by side with an empty column between them; each block gets a workbook-level named
range (XL_KANA, XL_EURO, ...) so formulas stay readable and survive the block moving.

A block is either static (built from the library's own tables, the same data the Apps Script
functions use) or per workbook (ctx.rows[name], filled in by rules while they translate, e.g.
PHONETIC readings or FORECAST.ETS calibrations).
"""

DATA_SHEET = "_xl_native"
BLOCKS = {}  # name → callable(ctx) → rows (list of lists), registered by the rule modules


def block(name):
    def register(fn):
        BLOCKS[name] = fn
        return fn
    return register


def rows_of(name, ctx):
    if name in BLOCKS:
        return BLOCKS[name](ctx)
    return [list(r) for r in ctx.rows.get(name, {}).values()]


def layout(ctx):
    """[(name, top-left column index (0-based), rows)] for every block the rules used."""
    out, col = [], 0
    for name in sorted(ctx.data):
        rows = rows_of(name, ctx)
        if not rows:
            continue
        out.append((name, col, rows))
        col += max(len(r) for r in rows) + 1
    return out


def write(sheets, sid, ctx):
    """Create _xl_native (hidden), write the blocks, name them. Returns {name: A1 range}."""
    from ..google import add_named_ranges, add_sheet, num_to_col, write_block
    blocks = layout(ctx)
    if not blocks:
        return {}
    width = max(c + max(len(r) for r in rows) for _, c, rows in blocks)
    height = max(len(rows) for _, _, rows in blocks)
    sheet_id = add_sheet(sheets, sid, DATA_SHEET, rows=max(height, 10), cols=max(width, 5))
    out, ranges = {}, {}
    for name, c0, rows in blocks:
        w = max(len(r) for r in rows)
        grid = [list(r) + [""] * (w - len(r)) for r in rows]
        write_block(sheets, sid, DATA_SHEET, 0, c0, grid)
        ranges[name] = (sheet_id, 0, c0, len(grid), c0 + w)
        out[name] = f"{num_to_col(c0 + 1)}1:{num_to_col(c0 + w)}{len(grid)}"
    add_named_ranges(sheets, sid, ranges)
    return out
