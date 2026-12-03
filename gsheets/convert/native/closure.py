"""The formula cells a Data Table re-evaluates per scenario: its "closure".

A what-if table recomputes its model cell(s) once per result cell with the input cells set to
that cell's headers. Only the model's precedents that depend on an input change between
scenarios; that set is the closure. Used by the native Data Table build (datatables.py) and
measured for every dataset table by scripts/native_audit.py.

References are read with convert/cycles.py (cells and ranges, with or without a sheet);
defined names that are plain references are followed, other names, OFFSET and INDIRECT
targets aren't (reported as opaque/unfollowed: a native copy can't be redirected through them).
"""

from collections import Counter, defaultdict, deque

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

from ..cycles import _a1_rc, _area, components, references
from ..formula import calls, parse

VOLATILE = {"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "OFFSET", "INDIRECT", "CELL", "INFO"}
UNFOLLOWED = {"OFFSET", "INDIRECT"}


def name_refs(formula, sheet, names):
    """Areas reached through defined names that are plain references; and names we can't follow."""
    try:
        items = Tokenizer(formula).items
    except TokenizerError:
        return [], []
    areas, opaque = [], []
    for t in items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE and _area(t.value, sheet) is None:
            n = t.value.split("!")[-1].upper()
            d = (names or {}).get((sheet, n)) or (names or {}).get((None, n))
            if d is None:
                continue
            hit = [_area(x.strip(), sheet) for x in d.split(",")]
            if hit and all(hit):
                areas += hit
            else:
                opaque.append(n)
    return areas, opaque


def contains(area, sheet, a1):
    r, c = _a1_rc(a1.replace("$", ""))
    s, r0, c0, r1, c1 = area
    return s == sheet and r0 <= r <= r1 and c0 <= c <= c1


def areas_of(cells, names, k, memo):
    """(areas, opaque names) cell k's formula reads, memoised."""
    if k not in memo:
        f = cells[k]
        extra, op = name_refs(f, k[0], names)
        memo[k] = (references(f, k[0]) + extra, op)
    return memo[k]


def name_deps(cells, names, k, memo):
    """Formula cells cell k reads through plain-reference names (convert/cycles.graph only sees
    direct references), memoised."""
    key = ("names", k)
    if key not in memo:
        areas, _ = name_refs(cells[k], k[0], names) if names else ([], [])
        out = set()
        for s, r0, c0, r1, c1 in areas:
            if (r1 - r0 + 1) * (c1 - c0 + 1) <= 4096:
                out.update((s, f"{_col(c)}{r}") for r in range(r0, r1 + 1) for c in range(c0, c1 + 1))
            else:
                out.update(q for q in cells if q[0] == s and r0 <= _a1_rc(q[1])[0] <= r1 and c0 <= _a1_rc(q[1])[1] <= c1)
        memo[key] = {q for q in out if q in cells}
    return memo[key]


def _col(c):
    s = ""
    while c:
        c, m = divmod(c - 1, 26)
        s = chr(65 + m) + s
    return s


def _deps(cells, deps, names, k, memo):
    d = deps.get(k, set())
    return d | name_deps(cells, names, k, memo) if names else d


def affected(cells, deps, names, model_cells, inputs, memo):
    """(closure cells, opaque names): precedents of the model cells that read an input, directly or not."""
    back, todo = set(), deque(k for k in model_cells if k in cells)
    while todo:
        k = todo.popleft()
        if k in back:
            continue
        back.add(k)
        todo.extend(_deps(cells, deps, names, k, memo))
    direct, opaque = set(), set()
    for k in back:
        areas, op = areas_of(cells, names, k, memo)
        opaque.update(op)
        if any(contains(a, s, a1) for a in areas for s, a1 in inputs):
            direct.add(k)
    rev = defaultdict(set)
    for k in back:
        for d in _deps(cells, deps, names, k, memo):
            if d in back:
                rev[d].add(k)
    out, todo = set(), deque(direct)
    while todo:
        k = todo.popleft()
        if k in out:
            continue
        out.add(k)
        todo.extend(rev[k])
    return out, opaque


def closure(cells, deps, names, sheet, model_cells, inputs, memo):
    """Metrics of a table's closure (scripts/native_audit.py)."""
    back, todo = set(), deque(k for k in model_cells if k in cells)
    while todo:
        k = todo.popleft()
        if k in back:
            continue
        back.add(k)
        todo.extend(deps.get(k, ()))
    hit, opaque = affected(cells, deps, names, model_cells, inputs, memo)
    direct = {k for k in hit if any(contains(a, s, a1) for a in areas_of(cells, names, k, memo)[0] for s, a1 in inputs)}
    funcs = Counter()
    for k in hit:
        try:
            funcs.update(c.name for c in calls(parse(cells[k])))
        except ValueError:
            pass
    loops = components({k: deps.get(k, set()) & hit for k in hit}, hit)
    return {
        "precedents": len(back), "cells": len(hit), "direct": len(direct),
        "sheets": sorted({k[0] for k in hit}),
        "loop_cells": sum(len(c) for c in loops), "loops": len(loops),
        "volatile": sorted(set(funcs) & VOLATILE), "unfollowed": sorted(set(funcs) & UNFOLLOWED),
        "opaque_names": sorted(opaque),
        "let_chars": sum(len(cells[k]) + 12 for k in hit),
        "longest_formula": max((len(cells[k]) for k in hit), default=0),
        "functions": dict(funcs.most_common(12)),
    }


LET_LIMIT = 40000  # stay well under Sheets' 50,000-character formula limit
HELPER_LIMIT = 200000  # helper cells per table


def feasible(m, scenarios, iterate):
    """Native routes a closure allows: 'let' (one LET per result cell), 'helper' (a helper sheet
    with one copy of the closure per scenario), 'constant' (the model ignores the inputs), and
    'snapshot' always."""
    out = []
    risky = m["unfollowed"] or m["opaque_names"]
    if m["cells"] and not m["loops"] and m["let_chars"] <= LET_LIMIT:
        out.append("let")
    if m["cells"] and (not m["loops"] or iterate) and m["cells"] * scenarios <= HELPER_LIMIT:
        out.append("helper")
    if not m["cells"]:
        out.append("constant")
    out.append("snapshot")
    return {"routes": out, "risky": bool(risky)}
