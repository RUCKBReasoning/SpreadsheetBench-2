"""Circular references in a workbook: which formula cells form loops, and where to cut them.

Some iterative models have loops where every value is a fixed point (07_Real Estate:
D27 = SUM(K27:BH27)*1e7 while each of K27:BH27 is D27/10/1e7). Excel iterates from the
values the file holds, so it keeps them; Sheets iterates from 0 when a whole loop is
entered in one write, and the model collapses to 0. Checked in scripts/fix_probe.py: with
Excel's values written first, entering every formula of a loop except one "cut" cell, then
the cut cell, keeps the values. cut_cells() picks such a set: every loop passes through it.
Only the cut cells need Excel's value: the rest of each loop is computed from them.

References are read with openpyxl's tokenizer: cells and ranges, with or without a sheet.
Defined names, whole rows/columns beyond the formula cells, INDIRECT and OFFSET targets
aren't followed; a loop only through those is missed and stays as it is today.
"""

import re
from collections import defaultdict

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

from .google import col_to_num

REF_RE = re.compile(r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!:]+)!)?"
                    r"\$?(?P<c0>[A-Z]{1,3})?\$?(?P<r0>\d+)?(?::\$?(?P<c1>[A-Z]{1,3})?\$?(?P<r1>\d+)?)?$")


def _area(text, sheet):
    """(sheet, r0, c0, r1, c1) for a cell or range operand, or None for anything else."""
    m = REF_RE.match(text)
    if not m or not (m.group("c0") or m.group("r0")):
        return None
    s = m.group("sheet")
    if s:
        s = s[1:-1].replace("''", "'") if s.startswith("'") else s
    c0, r0, c1, r1 = m.group("c0"), m.group("r0"), m.group("c1"), m.group("r1")
    if ":" not in text and not (c0 and r0):
        return None
    c1, r1 = (c1, r1) if ":" in text else (c0, r0)
    inf = 10 ** 7
    return (s or sheet,
            int(r0) if r0 else 1, col_to_num(c0) if c0 else 1,
            int(r1) if r1 else inf, col_to_num(c1) if c1 else inf)


def references(formula, sheet):
    """Areas a formula reads: [(sheet, r0, c0, r1, c1)]."""
    try:
        items = Tokenizer(formula).items
    except TokenizerError:
        return []
    out = []
    for t in items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            a = _area(t.value, sheet)
            if a:
                out.append(a)
    return out


def _a1_rc(a1):
    m = re.match(r"([A-Z]+)(\d+)$", a1)
    return int(m.group(2)), col_to_num(m.group(1))


def graph(cells):
    """cells: {(sheet, A1): formula} → {cell: set of formula cells it reads}."""
    rows = defaultdict(lambda: defaultdict(list))  # sheet → row → [(col, cell)]
    for k in cells:
        r, c = _a1_rc(k[1])
        rows[k[0]][r].append((c, k))
    deps = {}
    for k, f in cells.items():
        d = set()
        for s, r0, c0, r1, c1 in references(f, k[0]):
            by_row = rows.get(s)
            if not by_row:
                continue
            row_keys = range(r0, r1 + 1) if r1 - r0 < len(by_row) else [r for r in by_row if r0 <= r <= r1]
            for r in row_keys:
                for c, other in by_row.get(r, ()):
                    if c0 <= c <= c1:
                        d.add(other)
        deps[k] = d
    return deps


def components(deps, nodes=None):
    """Strongly connected components with a loop (size > 1, or a cell reading itself)."""
    nodes = set(deps) if nodes is None else nodes
    index, low, on, stack, out, n = {}, {}, set(), [], [], 0
    for root in nodes:
        if root in index:
            continue
        work = [(root, iter(deps[root] & nodes))]
        index[root] = low[root] = n
        n += 1
        stack.append(root)
        on.add(root)
        while work:
            v, it = work[-1]
            w = next(it, None)
            if w is not None:
                if w not in index:
                    index[w] = low[w] = n
                    n += 1
                    stack.append(w)
                    on.add(w)
                    work.append((w, iter(deps[w] & nodes)))
                elif w in on:
                    low[v] = min(low[v], index[w])
                continue
            work.pop()
            if work:
                low[work[-1][0]] = min(low[work[-1][0]], low[v])
            if low[v] == index[v]:
                comp = set()
                while True:
                    w = stack.pop()
                    on.discard(w)
                    comp.add(w)
                    if w == v:
                        break
                if len(comp) > 1 or v in deps[v]:
                    out.append(comp)
    return out


def loop_affected(cells):
    """Formula cells in a loop, and every formula cell that reads one, directly or not."""
    deps = graph(cells)
    readers = defaultdict(set)
    for v, ds in deps.items():
        for w in ds:
            readers[w].add(v)
    seen = set().union(*components(deps)) if deps else set()
    todo = list(seen)
    while todo:
        for r in readers[todo.pop()]:
            if r not in seen:
                seen.add(r)
                todo.append(r)
    return seen


def cut_cells(cells):
    """A set of formula cells that every loop passes through (greedy, not minimal)."""
    deps = graph(cells)
    cut = set()
    todo = components(deps)
    while todo:
        comp = todo.pop()
        readers = defaultdict(int)
        for v in comp:
            for w in deps[v] & comp:
                readers[w] += 1
        # the cell the most loop cells read, and that reads the most: D27 in Real Estate
        pick = max(comp, key=lambda v: (readers[v] * len(deps[v] & comp), str(v)))
        cut.add(pick)
        todo += components(deps, comp - {pick})
    return cut


def enter_iterative(sheets, sid, path, cells):
    """Re-enter every formula of an iterative workbook so its loops keep Excel's values.

    Each cut cell gets Excel's cached value first (errors as formulas that produce them:
    K3=K4-$K$3 stays #N/A as in Excel), then every other formula is entered, then the cut
    cells' formulas. Without cached values (files written by openpyxl) the order is the
    same and Sheets iterates from 0, as Excel would on such a file.
    """
    from .google import write_formulas, write_values
    from .verify import excel_cached

    cut = cut_cells(cells)
    cached = {k: v for k, v in excel_cached(path, list(cut)).items() if v is not None}
    if cached:
        write_values(sheets, sid, cached)
    write_formulas(sheets, sid, {k: f for k, f in cells.items() if k not in cut})
    if cut:
        write_formulas(sheets, sid, {k: cells[k] for k in cut})
    return {"cut_cells": len(cut), "seeded": len(cached)}
