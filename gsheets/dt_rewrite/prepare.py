"""Data Table rewrite, step 1: a brief per workbook for the rewriting agent.

For every Data Table ({=TABLE()}) in the workbook, the brief lists what a subagent needs to
replace the table with ordinary formulas: the result block, model (corner) cell(s), headers,
input cells, the closure (formula cells between the inputs and the model, in dependency order),
loop membership, the route the native converter would take today, and Excel's cached values.

    uv run python -m gsheets.dt_rewrite.prepare --scan FILE.xlsx...     # one line per table, no output files
    uv run python -m gsheets.dt_rewrite.prepare --out DIR FILE.xlsx...  # DIR/<stem>/{original.xlsx, brief.json}

Tables whose closure contains a loop (circular references) are rewritten as well. The brief lists the loops
(`loops`, and `loop` on each closure cell), and the agent iterates them inside the formula.
"""
import argparse
import json
import shutil
from pathlib import Path

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

from ..convert.cycles import _a1_rc, _area, components, graph
from ..convert.datatables import data_tables
from ..convert.google import num_to_col
from ..convert.native.datatables import plan, scenarios, used_extents
from ..convert.scan import calc_settings, defined_names
from .cells import cached_values, load_cells

MAX_PERTURB = 3  # constant precedents nudged by the verifier, per table


def jsonable(v):
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    return str(v)


def topo(nodes, deps):
    """nodes in dependency order (precedents first); None if they contain a loop."""
    order, state = [], {}
    for root in sorted(nodes):
        if root in state:
            continue
        stack = [(root, iter(sorted(deps.get(root, set()) & nodes)))]
        state[root] = 1
        while stack:
            v, it = stack[-1]
            w = next(it, None)
            if w is None:
                stack.pop()
                state[v] = 2
                order.append(v)
            elif state.get(w) == 1:
                return None
            elif w not in state:
                state[w] = 1
                stack.append((w, iter(sorted(deps.get(w, set()) & nodes))))
    return order


def loop_order(nodes, deps):
    """(cells, loops) of a closure with circular references: the cells in dependency order with every loop (a group of
    cells that read each other) kept together and sorted, and the loops as lists of cells, in that order."""
    groups = [frozenset(c & nodes) for c in components(deps, nodes)]
    rep = {k: ("~loop", f"{n:04d}") for n, g in enumerate(groups) for k in g}
    node = lambda k: rep.get(k, k)  # noqa: E731 - a loop collapses into one node
    members = {("~loop", f"{n:04d}"): sorted(g) for n, g in enumerate(groups)}
    deps2 = {}
    for k in nodes:
        deps2.setdefault(node(k), set()).update(node(w) for w in deps.get(k, set()) & nodes if node(w) != node(k))
    order = topo(set(deps2), deps2) or sorted(deps2)
    cells, loops = [], []
    for n in order:
        if n in members:
            cells += members[n]
            loops.append(members[n])
        else:
            cells.append(n)
    return cells, loops


def operands(formula, sheet):
    """[(sheet, r0, c0, r1, c1)] of the formula's cell/range operands (names left out)."""
    try:
        tok = Tokenizer(formula)
    except TokenizerError:
        return []
    out = []
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            a = _area(t.value, sheet)
            if a:
                out.append(a)
    return out


def key(s, a1):
    return f"{s}!{a1}"


def table_brief(t, cells, deps, names, memo, ext, looped, values, iterate):
    s = t["sheet"]
    p = plan(t, cells, deps, names, memo, ext)
    rec = {"sheet": s, "ref": t["ref"], "kind": t["kind"], "route_today": p["route"],
           "deleted_input": t["deleted_input"], "source": t.get("source", "xlsx")}
    if t["kind"] == "2d":
        rec.update(corner=t["corner"], row_input=t["row_input"].replace("$", ""), col_input=t["col_input"].replace("$", ""),
                   row_headers=t["row_values"], col_headers=t["col_values"])
    else:
        rec.update(input=t["input"].replace("$", ""), headers=t["values"], formulas=t["formulas"])
    models, lists, main = scenarios(t)
    rec["model_cells"] = models
    # what each result cell is: its model cell and its header assignment
    hdr = {lid: h for lid, (_, h) in enumerate(lists)}
    rec["results"] = {res: {"model": m, "inputs": {inp: hdr[a[1]][a[2]] for inp, a in assign.items()},
                            "excel_value": jsonable(values.get((s, res)))}
                      for assign, results in main for res, m in results}
    inputs = [i for i, _ in lists]
    rec["inputs"] = {i: {"formula": cells.get((s, i)), "excel_value": jsonable(values.get((s, i)))} for i in inputs}
    hdr_cells = sorted({h for _, hs in lists for h in hs})
    rec["header_cells"] = {h: {"formula": cells.get((s, h)), "excel_value": jsonable(values.get((s, h)))} for h in hdr_cells}
    if p["route"] in ("deleted", "model"):
        rec["status"] = p["route"]
        rec["model_formulas"] = {m: cells.get((s, m)) for m in models}
        return rec
    if p["route"] == "static":
        rec.update(status="skip", reason=f"static today ({p.get('reason')})")
        return rec
    hit = p["hit"]
    loop = sorted(key(*k) for k in hit & looped)
    order = topo(hit, deps)
    rec["closure_size"] = len(hit)
    rec["closure_sheets"] = sorted({k[0] for k in hit})
    rec["chained_headers"] = p["chained"]
    rec["opaque_names"] = p["opaque"]
    rec["iterative_workbook"] = iterate
    rec["loop_cells"] = loop
    group = {}
    if loop or order is None:
        # A closure with circular references: the cells are listed with each loop kept together, precedents first,
        # and the replacement formula iterates each loop.
        order, loops = loop_order(hit, deps)
        rec["loops"] = [[key(*k) for k in g] for g in loops]
        group = {k: n for n, g in enumerate(loops, 1) for k in g}
    rec["status"] = "rewrite"
    in_set = {(s, i) for i in inputs}
    closure = []
    for k in order:
        f = cells[k]
        ops = operands(f, k[0])
        partial = []
        for a in ops:
            if a[1] == a[3] and a[2] == a[4]:
                continue
            members = [q for q in hit | in_set if q[0] == a[0] and a[1] <= _a1_rc(q[1])[0] <= a[3] and a[2] <= _a1_rc(q[1])[1] <= a[4]]
            if members:
                partial.append(f"{a[0]}!{num_to_col(a[2])}{a[1]}:{num_to_col(min(a[4], 18278))}{min(a[3], 10 ** 6)}"
                               f" holds {len(members)} closure/input cell(s)")
        closure.append({"cell": key(*k), "formula": f, "excel_value": jsonable(values.get(k)),
                        "reads_input": any(a[0] == q[0] and a[1] <= _a1_rc(q[1])[0] <= a[3] and a[2] <= _a1_rc(q[1])[1] <= a[4]
                                           for a in ops for q in in_set),
                        "ranges_over_closure": partial, **({"loop": group[k]} if k in group else {})})
    rec["closure"] = closure
    # constants the closure reads (not formulas, not inputs, not headers): the verifier nudges a few
    consts = []
    for k in order:
        for a in operands(cells[k], k[0]):
            if a[1] != a[3] or a[2] != a[4]:
                continue
            q = (a[0], f"{num_to_col(a[2])}{a[1]}")
            v = values.get(q)
            if q in cells or q in in_set or (q[0] == s and q[1] in hdr_cells) or not isinstance(v, (int, float)) \
                    or isinstance(v, bool) or v == 0 or q in consts:
                continue
            consts.append(q)
    rec["perturb"] = [key(*q) for q in consts[:MAX_PERTURB]]
    return rec


def brief(path):
    cells = load_cells(path)
    deps = graph(cells)
    names = defined_names(path)
    iterate, count, delta = calc_settings(path)
    looped = set().union(*components(deps)) if deps else set()
    ext = used_extents(path, cells)
    values = cached_values(path)
    memo = {}
    tables = [table_brief(t, cells, deps, names, memo, ext, looped, values, iterate) for t in data_tables(path)]
    return {"file": str(path), "iterate": iterate, "iterate_count": count, "iterate_delta": delta,
            "defined_names": {f"{sc or ''}!{n}": d for (sc, n), d in names.items()}, "tables": tables}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("--out")
    ap.add_argument("--scan", action="store_true")
    a = ap.parse_args()
    for n, f in enumerate(a.files):
        path = Path(f)
        b = brief(path)
        for t in b["tables"]:
            print(f"{path.parent.name[:28]:28} {path.stem[:34]:34} {t['sheet'][:20]:20} {t['ref']:10} {t['kind']:6} "
                  f"today={t['route_today']:7} status={t['status']:7} closure={t.get('closure_size', '-')} "
                  f"loops={len(t.get('loop_cells', []))} chained={t.get('chained_headers', 0)} iter={b['iterate']}")
        if a.out and not a.scan:
            d = Path(a.out) / path.stem
            d.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(path, d / "original.xlsx")
            (d / "brief.json").write_text(json.dumps(b, indent=1, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
