"""Data Table rewrite, step 2: constants the checker nudges, per table → WORKDIR/perturb.json.

    uv run python -m gsheets.dt_rewrite.perturb WORKDIR...

A rewrite is only proven where the perturbations move Excel's own table. For each table this
picks up to N numeric constants anywhere upstream of the model cell(s): read by a closure cell
or by any formula the model depends on, directly or inside a range. Input and header cells are
left out (the checker changes those separately). Half come from what the closure reads, half from
deeper precedents, spread over the candidates in sheet/row/column order, so different
parts of the model are exercised. Model-route tables get them too: their model's precedents.
"""
import json
import sys
from collections import deque
from pathlib import Path

from ..convert.cycles import _a1_rc, graph
from ..convert.datatables import cells_of
from ..convert.google import num_to_col
from ..convert.native.datatables import clamp, used_extents
from .cells import cached_values, load_cells
from .prepare import operands

N = 6
MAX_AREA = 20000


def spread(xs, n):
    if len(xs) <= n:
        return list(xs)
    return [xs[round(i * (len(xs) - 1) / (n - 1))] for i in range(n)] if n > 1 else xs[:1]


def constants_read(formula_cells, cells, ext, values, exclude):
    out = []
    seen = set()
    for k in sorted(formula_cells):
        for a in operands(cells[k], k[0]):
            s, r0, c0, r1, c1 = clamp(a, ext)
            if (r1 - r0 + 1) * (c1 - c0 + 1) > MAX_AREA:
                continue
            for r in range(r0, r1 + 1):
                for c in range(c0, c1 + 1):
                    q = (s, f"{num_to_col(c)}{r}")
                    v = values.get(q)
                    if q in seen or q in cells or q in exclude or isinstance(v, bool) or not isinstance(v, (int, float)) or v == 0:
                        continue
                    seen.add(q)
                    out.append(q)
    return sorted(out, key=lambda q: (q[0], _a1_rc(q[1])))


def run(work):
    work = Path(work)
    brief = json.loads((work / "brief.json").read_text(encoding="utf-8"))
    path = work / "original.xlsx"
    cells = load_cells(path)
    deps = graph(cells)
    ext = used_extents(path, cells)
    values = cached_values(path)
    out = {}
    for t in brief["tables"]:
        k = f"{t['sheet']}!{t['ref']}"
        if t["status"] in ("skip", "deleted"):
            continue
        s = t["sheet"]
        exclude = {(s, i) for i in t["inputs"]} | {(s, h) for h in t["header_cells"]} \
            | {(s, a1) for row in cells_of(t["ref"]) for a1 in row}
        back, todo = set(), deque((s, m) for m in t["model_cells"] if (s, m) in cells)
        while todo:
            q = todo.popleft()
            if q in back:
                continue
            back.add(q)
            todo.extend(deps.get(q, ()))
        closure = {tuple(c["cell"].rsplit("!", 1)) for c in t.get("closure", [])}
        near = constants_read(closure, cells, ext, values, exclude) if closure else []
        far = [q for q in constants_read(back, cells, ext, values, exclude) if q not in set(near)]
        pick = spread(near, N // 2) + spread(far, N - min(len(near), N // 2))
        out[k] = [f"{q[0]}!{q[1]}" for q in pick[:N]]
    (work / "perturb.json").write_text(json.dumps(out, indent=1, ensure_ascii=False), encoding="utf-8")
    return out


def main():
    for w in sys.argv[1:]:
        for k, v in run(w).items():
            print(Path(w).name[:34], k, v)


if __name__ == "__main__":
    main()
