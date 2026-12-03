"""Data Table rewrite, step 4: does the rewritten workbook compute what the Data Table does?

    uv run python -m gsheets.dt_rewrite.check WORKDIR [--engine auto|excel|libreoffice] [--no-apply]
                                                       # → WORKDIR/check.json, prints a summary

1. Applies WORKDIR/rewrite.json (gsheets.dt_rewrite.apply) → rewritten.xlsx.
2. Static checks on every rewritten formula: it reads the result cell's own header cells (and,
   for a model-route table, the corner); no TABLE()/INDIRECT(); no literal equal to Excel's
   cached result (a hardcoded answer).
3. The engine (gsheets.engine: desktop Excel where installed, the reference; else LibreOffice running
   the verifier's recalculation, which computes Data Tables the way Excel does) computes the original
   and the rewritten copy under the same scenarios and compares every result cell of every rewritten
   table:
     base            as opened, after a full recalculation
     headers:<list>  one header list scaled (x1.1 / x0.9), constants only
     input:<cell>    the input cell itself changed (the table must not read it)
     nudge:<cell>    a constant the closure reads, x1.05 (brief "perturb")
     all             every change above at once
   Numbers match within 1e-9 relative; errors must be the same error.

check.json records the engine; "pass": true is what the pipeline looks for.
"""
import argparse
import json
import re
from pathlib import Path

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

from .. import engine as engines
from ..convert.cycles import references
from ..convert.datatables import _cell, cells_of
from .apply import apply
from .cells import cached_values

TOL = 1e-9
XL_ERR = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
          -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!", -2146826215: "#SPILL!",
          -2146826220: "#CALC!", -2146826238: "#GETTING_DATA"}


def norm(v):
    if isinstance(v, int) and v in XL_ERR:
        return XL_ERR[v]
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    return v


def same(a, b):
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) <= TOL * max(1.0, abs(a), abs(b))
    if a in (None, "") and b in (None, ""):
        return True
    return a == b


def split(k):
    s, a1 = k.rsplit("!", 1)
    return s, a1


def covers(refs, sheet, a1):
    r, c = _cell(a1)
    return any(s == sheet and r0 <= r <= r1 and c0 <= c <= c1 for s, r0, c0, r1, c1 in refs)


def static(t, cells):
    """Problems with one rewritten table's formulas."""
    out = []
    s = t["sheet"]
    for a1, f in cells.items():
        a1 = a1.replace("$", "").upper()
        f = f if f.startswith("=") else "=" + f
        up = f.upper()
        if re.search(r"\b(TABLE|INDIRECT)\(", up):
            out.append(f"{a1}: uses TABLE/INDIRECT")
        refs = references(f, s)
        res = t["results"].get(a1)
        if res is None:
            out.append(f"{a1}: not a result cell")
            continue
        if t["status"] == "deleted":
            if up.replace(" ", "") != "=#REF!":
                out.append(f"{a1}: deleted-input table must be =#REF!")
            continue
        if t["status"] == "model":
            if not covers(refs, s, res["model"]):
                out.append(f"{a1}: doesn't read the model cell {res['model']}")
            continue
        for inp, h in res["inputs"].items():
            ok = covers(refs, s, h)
            if not ok and t.get("chained_headers"):
                # headers that are formulas of their own input: Excel substitutes a chain of values,
                # not the displayed header, so reading any header of the same list is enough
                lst = t["row_headers"] if inp == t.get("row_input") else t.get("col_headers") or t.get("headers")
                ok = any(covers(refs, s, c) for row in cells_of(lst) for c in row)
            if not ok:
                out.append(f"{a1}: doesn't read its header {h} (input {inp})")
        v = res.get("excel_value")
        if isinstance(v, (int, float)) and not isinstance(v, bool) and v not in (0, 1):
            try:
                for tk in Tokenizer(f).items:
                    if tk.type == Token.OPERAND and tk.subtype == Token.NUMBER and abs(float(tk.value) - v) <= 1e-6 * max(1, abs(v)):
                        out.append(f"{a1}: literal {tk.value} equals Excel's cached result")
            except (TokenizerError, ValueError):
                out.append(f"{a1}: formula doesn't parse")
    return out


def scenarios(brief, tables):
    """[(name, {sheet!A1: new value})] from the original's constants."""
    out = [("base", {})]
    everything = {}
    for t in tables:
        s = t["sheet"]
        lists = ([("row", t["row_headers"]), ("col", t["col_headers"])] if t["kind"] == "2d" else [("hdr", t["headers"])])
        for n, (name, rng) in enumerate(lists):
            change = {}
            for row in cells_of(rng):
                for a1 in row:
                    h = t["header_cells"].get(a1, {})
                    v = h.get("excel_value")
                    if h.get("formula") is None and isinstance(v, (int, float)) and not isinstance(v, bool):
                        change[f"{s}!{a1}"] = v * (1.1 if n == 0 else 0.9) if v else 0.01 * (n + 1)
            if change:
                out.append((f"headers:{s}!{rng}", change))
                everything.update(change)
        for inp, i in t["inputs"].items():
            v = i.get("excel_value")
            if i.get("formula") is None and isinstance(v, (int, float)) and not isinstance(v, bool):
                change = {f"{s}!{inp}": v * 1.37 if v else 0.37}
                out.append((f"input:{s}!{inp}", change))
                everything.update(change)
        for k in t.get("perturb", []):
            out.append((f"nudge:{k}", {k: None}))  # resolved against the opened workbook
            everything[k] = None
    if len(out) > 2:
        out.append(("all", everything))
    return out


def resolve(scen, original):
    """Nudges (value None) become the constant x1.05, from the original workbook's stored values."""
    values = cached_values(original)
    out = []
    for name, change in scen:
        sets = {}
        for k, v in change.items():
            if v is None:
                base = values.get(split(k))
                if not isinstance(base, (int, float)) or isinstance(base, bool):
                    raise ValueError(f"nudge {k}: not a numeric constant ({base!r})")
                v = base * 1.05
            sets[k] = v
        out.append({"name": name, "sets": sets})
    return out


def run_engine(eng, path, scen, tables, timeout):
    """{scenario: {table key: [[values]]}} computed by the engine."""
    keys = [f"{t['sheet']}!{t['ref']}" for t in tables]
    got = eng.scenarios(path, scen, [_quoted(k) for k in keys], calc=None, timeout=timeout)
    return {name: {k: [[norm(v) for v in row] for row in got[name][_quoted(k)]] for k in keys} for name in got}


def _quoted(k):
    s, a1 = split(k)
    return "'" + s.replace("'", "''") + "'!" + a1


def compare(orig, new, tables):
    out = {}
    for t in tables:
        k = f"{t['sheet']}!{t['ref']}"
        grid = cells_of(t["ref"])
        per = {}
        for name in orig:
            a, b = orig[name][k], new[name][k]
            bad = [(grid[i][j], a[i][j], b[i][j]) for i in range(len(grid)) for j in range(len(grid[0])) if not same(a[i][j], b[i][j])]
            moved = sum(1 for i in range(len(grid)) for j in range(len(grid[0])) if not same(a[i][j], orig["base"][k][i][j]))
            per[name] = {"cells": len(grid) * len(grid[0]), "mismatch": len(bad), "moved_vs_base": moved,
                         "examples": [{"cell": c, "excel_table": x, "rewrite": y} for c, x, y in bad[:5]]}
        out[k] = per
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("work")
    ap.add_argument("--no-apply", action="store_true")
    ap.add_argument("--timeout", type=int, default=900)
    ap.add_argument("--engine", default=None, choices=engines.NAMES,
                    help="excel (reference, Windows) | libreoffice | auto (default; or SSB_ENGINE)")
    a = ap.parse_args()
    work = Path(a.work)
    brief = json.loads((work / "brief.json").read_text(encoding="utf-8"))
    rewrite = json.loads((work / "rewrite.json").read_text(encoding="utf-8"))
    if (work / "perturb.json").exists():  # dt_rewrite.perturb: constants upstream of the model
        extra = json.loads((work / "perturb.json").read_text(encoding="utf-8"))
        for t in brief["tables"]:
            t["perturb"] = extra.get(f"{t['sheet']}!{t['ref']}", t.get("perturb", []))
    if not a.no_apply:
        apply(work)
    done = []
    eng = engines.get(a.engine)
    report = {"engine": eng.name, "tables": {}}
    for t in brief["tables"]:
        k = f"{t['sheet']}!{t['ref']}"
        r = rewrite.get(k, {})
        entry = {"status": r.get("status", "missing"), "brief_status": t["status"], "reason": r.get("reason")}
        if r.get("status") == "rewritten":
            entry["static"] = static(t, r["cells"])
            done.append(t)
        report["tables"][k] = entry
    if eng.name == "libreoffice":
        # The verifier's Data Table emulation (evaluation/datatables.py) computes 2-D tables only; a 1-D table would
        # come out empty and fail for the engine's sake, not the rewrite's.
        for t in [t for t in done if t["kind"] != "2d"]:
            report["tables"][f"{t['sheet']}!{t['ref']}"]["unsupported"] = (
                f"LibreOffice cannot compute {t['kind']} Data Tables here; check with --engine excel")
            done.remove(t)
    if done:
        scen = resolve(scenarios(brief, done), work / "original.xlsx")
        orig = run_engine(eng, (work / "original.xlsx").resolve(), scen, done, a.timeout)
        new = run_engine(eng, (work / "rewritten.xlsx").resolve(), scen, done, a.timeout)
        cmp = compare(orig, new, done)
        for k, per in cmp.items():
            report["tables"][k]["excel"] = per  # key kept for compatibility: the engine's comparison
    ok = True
    for k, e in report["tables"].items():
        if e["status"] == "rewritten":
            e["pass"] = not e["static"] and not e.get("unsupported") and all(
                p["mismatch"] == 0 for p in (e.get("excel") or {}).values())
            ok &= e["pass"]
        elif e["status"] == "skip":
            e["pass"] = e["brief_status"] == "skip"  # only a table the brief marks skip may be skipped
            ok &= e["pass"]
        else:
            e["pass"] = False
            ok = False
    report["pass"] = ok
    (work / "check.json").write_text(json.dumps(report, indent=1, ensure_ascii=False, default=str), encoding="utf-8")
    for k, e in report["tables"].items():
        line = f"{'PASS' if e['pass'] else 'FAIL'} {k} status={e['status']}"
        if e.get("static"):
            line += f" static={e['static'][:3]}"
        if e.get("unsupported"):
            line += f" | {e['unsupported']}"
        for name, p in (e.get("excel") or {}).items():
            if p["mismatch"]:
                line += f" | {name}: {p['mismatch']}/{p['cells']} mismatch e.g. {p['examples'][:2]}"
        print(line)
        moved = [n for n, p in (e.get("excel") or {}).items() if n != "base" and p["moved_vs_base"]]
        if e.get("excel"):
            print(f"     {len(moved)} scenario(s) moved the {eng.name} table: {moved}")
            if not moved:
                print("     WARNING: no scenario moved this table; the check only proves the base values")
    print("OVERALL", "PASS" if ok else "FAIL", f"(engine: {eng.name})")


if __name__ == "__main__":
    main()
