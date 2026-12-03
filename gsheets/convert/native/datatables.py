"""Native Data Tables: live what-if tables with no Apps Script (--library native).

A Data Table shows its model re-evaluated once per result cell, with the input cell(s) set to
that cell's headers (convert/datatables.py has the definitions). Sheets has nothing that
re-evaluates a model with substituted inputs, so the converter builds the scenarios itself:

- helper:  a hidden sheet _xl_dt_<n> per table holds one copy per scenario of the part of the
           model that depends on the inputs (the closure, closure.py), laid out exactly like
           the original so ranges keep working. Each copy reads its scenario's header cells
           where the original reads the inputs, its own copies for closure cells, and the
           original cells for everything else. Each result cell then reads its scenario's copy
           of the model cell. Live: editing an input, a header or the model's data recalculates
           the table, as in Excel. Loops in the closure iterate like the original (the import's
           iteration setting is restored before this runs).
- model:   the model cell doesn't depend on the inputs (closure empty): every result cell is the
           model's value (=IF(ISBLANK(m),0,m), as Excel shows 0 for an empty corner).
- deleted: an input cell was deleted (del1/del2): Excel shows #REF! everywhere.
- static:  anything else (too large for a helper sheet): left to convert/datatables.first_values,
           Excel's cached values.

Each copied cell is IF(ISFORMULA(original), copy, original): a value typed over one of the
model's formulas (or a header formula) is picked up, as Excel would. A formula changed into a
different formula isn't: the copies are fixed at conversion. In an iterative workbook, a copy
of a loop cell is the original's error while the original shows one: an error stuck in a loop
stays in every scenario in Excel (each scenario iterates from the current state), while a fresh
copy would iterate its way to a value. OFFSET/INDIRECT targets and names that aren't plain references
can't be redirected into a copy: such tables are marked risky in the record.
"""

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

from ..cycles import _a1_rc, _area, components, graph
from ..datatables import cells_of
from ..google import add_sheet, num_to_col, sheet_range, write_block, write_formulas
from ..scan import calc_settings, defined_names
from .closure import affected, areas_of

MAX_COLUMNS = 18000  # Sheets allows 18,278 columns per sheet
HELPER_LIMIT = 2_000_000  # helper cells per workbook


def scenarios(t):
    """(model cells, header lists [(input A1, [header A1])], scenarios) for one table. A scenario is
    (assignments {input A1: ("hdr", list, k)}, [(result A1, model A1)])."""
    grid = cells_of(t["ref"])
    if t["kind"] == "2d":
        rows, cols = [r[0] for r in cells_of(t["col_values"])], cells_of(t["row_values"])[0]
        ri, ci = t["row_input"].replace("$", ""), t["col_input"].replace("$", "")
        out = [({ri: ("hdr", 0, j), ci: ("hdr", 1, i)}, [(grid[i][j], t["corner"])])
               for i in range(len(grid)) for j in range(len(grid[0]))]
        return [t["corner"]], [(ri, cols), (ci, rows)], out
    inp = t["input"].replace("$", "")
    if t["kind"] == "column":  # values down the left column, one formula per result column in the row above
        values, formulas = [r[0] for r in cells_of(t["values"])], cells_of(t["formulas"])[0]
        out = [({inp: ("hdr", 0, i)}, [(grid[i][j], formulas[j]) for j in range(len(formulas))]) for i in range(len(grid))]
    else:  # values across the row above, one formula per result row in the left column
        values, formulas = cells_of(t["values"])[0], [r[0] for r in cells_of(t["formulas"])]
        out = [({inp: ("hdr", 0, j)}, [(grid[i][j], formulas[i]) for i in range(len(formulas))]) for j in range(len(grid[0]))]
    return formulas, [(inp, values)], out


def qualified(sheet, a1):
    return sheet_range(sheet, a1)


def extents(cells):
    """{sheet: (max row, max col)} of the formula cells, to bound whole-row/column references."""
    out = {}
    for s, a1 in cells:
        r, c = _a1_rc(a1)
        mr, mc = out.get(s, (1, 1))
        out[s] = (max(mr, r), max(mc, c))
    return out


def clamp(area, ext):
    """A whole-row/column area cut to the sheet's used extent; a bounded area is left alone, so
    plan()'s copy box and retarget() agree on which references fall inside it."""
    s, r0, c0, r1, c1 = area
    if r1 < 10 ** 7 and c1 < 10 ** 7:
        return area
    mr, mc = ext.get(s, (r0, c0))
    return (s, r0, c0, min(r1, max(mr, r0)), min(c1, max(mc, c0)))


def used_extents(path, cells):
    """extents() of the formula cells, widened to each sheet's used range (constants included),
    so a whole-column reference keeps the values below the last formula."""
    import openpyxl
    out = extents(cells)
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        for ws in wb.worksheets:
            mr, mc = out.get(ws.title, (1, 1))
            out[ws.title] = (max(mr, ws.max_row or 1), max(mc, ws.max_column or 1))
    finally:
        wb.close()
    return out


def plan(t, cells, deps, names, memo, ext):
    """The route for one table, with what the build needs."""
    s = t["sheet"]
    if t["deleted_input"]:
        return {"route": "deleted"}
    models, lists, main = scenarios(t)
    inputs = [i for i, _ in lists]
    hit, opaque = affected(cells, deps, names, [(s, m) for m in models], [(s, i) for i in inputs], memo)
    if not hit:
        return {"route": "model", "scen": main}
    # Header cells that are formulas of their own input: Excel resolves such a list in order, each
    # header evaluated with the input set to the previous header's value (the first with the
    # input's own value; library/features/datatables.js xlDtResolve_). One chained copy per header.
    chain, chain_start, extra = [], {}, set()
    for lid, (inp, hdrs) in enumerate(lists):
        h_hit, _ = affected(cells, deps, names, [(s, h) for h in hdrs], [(s, inp)], memo)
        if not h_hit:
            continue
        hit |= h_hit
        extra |= {(s, h) for h in hdrs}
        chain_start[lid] = len(chain)
        for k in range(len(hdrs)):
            chain.append(({inp: ("orig", inp) if k == 0 else ("chain", lid, k - 1)}, []))
    scen = chain + main
    inputs_k = {(s, i) for i in inputs}
    boxes = {}

    def grow(sheet, r0, c0, r1, c1):
        b = boxes.get(sheet)
        boxes[sheet] = (r0, c0, r1, c1) if b is None else (min(b[0], r0), min(b[1], c0), max(b[2], r1), max(b[3], c1))

    for k in hit | inputs_k | extra:
        r, c = _a1_rc(k[1])
        grow(k[0], r, c, r, c)
    touch = hit | inputs_k
    for k in hit:
        for a in areas_of(cells, names, k, memo)[0]:
            a = clamp(a, ext)
            if any(a[0] == q[0] and a[1] <= _a1_rc(q[1])[0] <= a[3] and a[2] <= _a1_rc(q[1])[1] <= a[4] for q in touch):
                grow(a[0], a[1], a[2], a[3], a[4])
    order = sorted(boxes)
    width = max(b[3] - b[1] + 1 for b in boxes.values())
    heights = [boxes[n][2] - boxes[n][0] + 1 for n in order]
    if (width + 1) * len(scen) > MAX_COLUMNS:
        return {"route": "static", "reason": "too wide", "closure": len(hit)}
    offsets, r = {}, 0
    for n, h in zip(order, heights):
        offsets[n] = r
        r += h + 1
    return {"route": "helper", "scen": scen, "hit": hit, "boxes": boxes, "offsets": offsets, "width": width,
            "height": r - 1, "opaque": sorted(opaque), "models": models, "lists": lists, "chain_start": chain_start,
            "chained": len(chain), "names": names}


def source(p, title, sheet, value):
    """The reference an input copy reads: a header cell, the previous header in a chain, or the input itself."""
    kind, *rest = value
    if kind == "orig":
        return qualified(sheet, rest[0])
    lid, k = rest
    h = p["lists"][lid][1][k]
    if kind == "hdr" and lid not in p["chain_start"]:
        return qualified(sheet, h)
    r, c = _a1_rc(h)
    hr, hc = helper_ref(p, title, sheet, r, c, p["chain_start"][lid] + k)
    return qualified(title, f"${num_to_col(hc)}${hr}")


def helper_ref(p, title, sheet, r, c, s_idx):
    """Address of original (sheet, r, c) in scenario s_idx's copy on the helper sheet."""
    r0, c0 = p["boxes"][sheet][0], p["boxes"][sheet][1]
    return p["offsets"][sheet] + (r - r0) + 1, s_idx * (p["width"] + 1) + (c - c0) + 1


def _touches(p, area):
    b = p["boxes"].get(area[0])
    return b is not None and not (area[3] < b[0] or area[1] > b[2] or area[4] < b[1] or area[2] > b[3])


def inside(p, area):
    b = p["boxes"].get(area[0])
    return b is not None and b[0] <= area[1] and area[3] <= b[2] and b[1] <= area[2] and area[4] <= b[3]


def retarget(formula, sheet, p, title, s_idx, ext):
    """The formula of `sheet`'s cell for one scenario's copy: references inside the copied area
    point into the copy, everything else to the original sheet. None if it can't be parsed."""
    try:
        tok = Tokenizer(formula)
    except TokenizerError:
        return None
    for t in tok.items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        a = _area(t.value, sheet)
        if a is None:  # a defined name that is a plain reference into the copy is redirected too
            n = t.value.split("!")[-1].upper()
            d = (p.get("names") or {}).get((sheet, n)) or (p.get("names") or {}).get((None, n))
            if not d:
                continue  # structured or error reference, or not a name: left as is
            parts = [_area(x.strip(), sheet) for x in d.split(",")]
            if not all(parts):
                continue  # not a plain reference (opaque; reported by plan)
            if len(parts) > 1:
                if any(inside(p, clamp(x, ext)) or _touches(p, clamp(x, ext)) for x in parts):
                    return None  # a multi-area name into the copy can't be rewritten in place
                continue
            a = clamp(parts[0], ext)
            if inside(p, a):
                r0, c0 = helper_ref(p, title, a[0], a[1], a[2], s_idx)
                r1, c1 = helper_ref(p, title, a[0], a[3], a[4], s_idx)
                t.value = qualified(title, f"${num_to_col(c0)}${r0}" + ("" if (r0, c0) == (r1, c1) else f":${num_to_col(c1)}${r1}"))
            continue
        a = clamp(a, ext)
        if inside(p, a):
            r0, c0 = helper_ref(p, title, a[0], a[1], a[2], s_idx)
            r1, c1 = helper_ref(p, title, a[0], a[3], a[4], s_idx)
            a1 = f"${num_to_col(c0)}${r0}" + ("" if (r0, c0) == (r1, c1) else f":${num_to_col(c1)}${r1}")
            t.value = qualified(title, a1)
        else:
            bare = t.value.split("!")[-1]
            t.value = qualified(a[0], bare)
    return tok.render()


def build_tables(sheets, sid, path, tables, cells):
    """Build every table natively; returns the record {live, tables: [{sheet, ref, route, ...}]}."""
    names = defined_names(path)
    iterate = calc_settings(path)[0]
    deps = graph(cells)
    looped = set().union(*components(deps)) if iterate and deps else set()
    memo, ext = {}, used_extents(path, cells)
    out, writes, total = [], {}, 0
    for n, t in enumerate(tables, start=1):
        rec = {"sheet": t["sheet"], "ref": t["ref"], "kind": t["kind"]}
        p = plan(t, cells, deps, names, memo, ext)
        rec["route"] = p["route"]
        s = t["sheet"]
        if p["route"] == "deleted":
            for row in cells_of(t["ref"]):
                for a1 in row:
                    writes[(s, a1)] = "=#REF!"
        elif p["route"] == "model":
            for _, results in p["scen"]:
                for res, m in results:
                    writes[(s, res)] = f"=IF(ISBLANK({m}),0,{m})"
        elif p["route"] == "helper":
            title = f"_xl_dt_{n}"
            n_s = len(p["scen"])
            size = (p["height"]) * n_s * (p["width"] + 1)
            if total + size > HELPER_LIMIT:
                rec.update(route="static", reason="helper cell budget")
                out.append(rec)
                continue
            total += size
            grid = [[""] * (n_s * (p["width"] + 1)) for _ in range(p["height"])]
            own = {(s, a1) for row in cells_of(t["ref"]) for a1 in row}  # the table's own results: no passthrough (a loop)
            bad = 0
            for s_idx, (assign, results) in enumerate(p["scen"]):
                for sheet, (r0, c0, r1, c1) in p["boxes"].items():
                    for r in range(r0, r1 + 1):
                        for c in range(c0, c1 + 1):
                            a1 = f"{num_to_col(c)}{r}"
                            hr, hc = helper_ref(p, title, sheet, r, c, s_idx)
                            if sheet == s and a1 in assign:
                                f = "=" + source(p, title, s, assign[a1])
                            elif (sheet, a1) in own:
                                f = ""
                            elif (sheet, a1) in p["hit"]:
                                f = retarget(cells[(sheet, a1)], sheet, p, title, s_idx, ext)
                                orig = qualified(sheet, a1)
                                if f is None:
                                    bad += 1
                                    f = "=" + orig
                                elif (sheet, a1) in looped:  # an error stuck in the original loop stays, as in Excel
                                    f = f"=IF(ISFORMULA({orig}),IF(ISERROR({orig}),{orig},{f[1:]}),{orig})"
                                else:  # a value typed over the original formula wins, as it would in Excel
                                    f = f"=IF(ISFORMULA({orig}),{f[1:]},{orig})"
                            else:
                                f = "=" + qualified(sheet, a1)
                            grid[hr - 1][hc - 1] = f
                for res, m in results:
                    if (s, m) in p["hit"]:
                        mr, mc = _a1_rc(m)
                        hr, hc = helper_ref(p, title, s, mr, mc, s_idx)
                        writes[(s, res)] = "=" + qualified(title, f"${num_to_col(hc)}${hr}")
                    else:
                        writes[(s, res)] = f"=IF(ISBLANK({m}),0,{m})"
            add_sheet(sheets, sid, title, rows=max(p["height"], 1), cols=max(len(grid[0]), 1))
            write_block(sheets, sid, title, 0, 0, grid)
            rec.update(helper=title, closure=len(p["hit"]), helper_cells=size, sheets=sorted(p["boxes"]), chained=p["chained"],
                       unparsed=bad, opaque_names=p["opaque"], iterate=iterate)
        else:
            rec.update({k: v for k, v in p.items() if k in ("reason", "closure")})
        out.append(rec)
    if writes:
        write_formulas(sheets, sid, writes)
    live = [r for r in out if r["route"] in ("helper", "model", "deleted")]
    return {"live": bool(live) and len(live) == len(out), "tables": out, "helper_cells": total}
