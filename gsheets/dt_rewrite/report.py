"""Data Table rewrite, step 5: WORKROOT/report.md (and report.json) over every work folder in WORKROOT.

    uv run python -m gsheets.dt_rewrite.report WORKROOT

Per table:
- the status and approach;
- the longest formula;
- the engine check: as opened, perturbed, how many scenarios moved the table, and static;
- the helper cells today's native route needs, compared with what remains after the rewrite.

Optionally, per file, the converted Sheet against the engine's recalculation of the rewritten copy, read from
WORKROOT/_sheets/<name>/{record.json, verify.json} when a conversion run left them there.
"""
import json
import sys
from pathlib import Path

from ..convert.cycles import graph
from ..convert.datatables import data_tables
from ..convert.native.datatables import plan, used_extents
from ..convert.scan import defined_names
from .cells import load_cells


def helper_today(path):
    """{sheet!ref: helper cells the native converter builds today} for the original workbook."""
    cells = load_cells(path)
    deps, names, ext, memo = graph(cells), defined_names(path), used_extents(path, cells), {}
    out = {}
    for t in data_tables(path):
        p = plan(t, cells, deps, names, memo, ext)
        out[f"{t['sheet']}!{t['ref']}"] = p["height"] * len(p["scen"]) * (p["width"] + 1) if p["route"] == "helper" else 0
    return out


def sheets_results(pilot):
    """{work folder name: verify summary} from the conversion run of the rewritten copies."""
    out = {}
    for rec_path in sorted((pilot / "_sheets").glob("*/record.json")):
        rec = json.loads(rec_path.read_text(encoding="utf-8"))
        v = rec_path.parent / "verify.json"
        name = Path(rec["file"]).stem.replace("__dtrw", "")
        entry = {"url": rec.get("url"), "tables_left": [(t["sheet"], t["ref"], t.get("route")) for t in
                                                         ((rec.get("datatables") or {}).get("native") or {}).get("tables", [])]}
        if v.exists():
            vr = json.loads(v.read_text(encoding="utf-8"))
            m = next((vr[k] for k in vr if k.startswith("Sheets vs ")), None)
            if m is None:
                out[name] = entry
                continue
            entry.update(reference=vr["reference"], compared=m["compared"], mismatches=m["mismatches"],
                         error_code=m.get("error_code", 0), float_noise=m.get("float_noise", 0),
                         circular=m.get("circular_source", 0), lost=vr["formulas_lost"], kinds=m.get("kinds", {}),
                         table_rows=[r for r in vr.get("rows", []) if r.get("table_cell")])
        out[name] = entry
    return out


def main():
    if len(sys.argv) != 2:
        raise SystemExit("usage: python -m gsheets.dt_rewrite.report WORKROOT")
    pilot = Path(sys.argv[1])
    sheets = sheets_results(pilot)
    rows, files = [], []
    for work in sorted(p for p in pilot.iterdir() if p.is_dir() and (p / "brief.json").exists()):
        brief = json.loads((work / "brief.json").read_text(encoding="utf-8"))
        rw, ck = work / "rewrite.json", work / "check.json"
        rewrite = json.loads(rw.read_text(encoding="utf-8")) if rw.exists() else {}
        check = json.loads(ck.read_text(encoding="utf-8")) if ck.exists() else {"pass": None, "tables": {}}
        today = helper_today(work / "original.xlsx")
        for t in brief["tables"]:
            k = f"{t['sheet']}!{t['ref']}"
            r, c = rewrite.get(k, {}), check["tables"].get(k, {})
            ex = c.get("excel") or {}
            longest = max((len(f) for f in r.get("cells", {}).values()), default=0)
            rows.append({
                "file": work.name, "table": k, "kind": t["kind"], "brief": t["status"], "status": r.get("status"),
                "approach": r.get("approach") or r.get("reason") or "", "closure": t.get("closure_size"),
                "chained": t.get("chained_headers", 0), "longest": longest,
                "base_ok": ex.get("base", {}).get("mismatch") == 0 if ex else None,
                "perturbed_ok": all(p["mismatch"] == 0 for n, p in ex.items() if n != "base") if ex else None,
                "moved": sum(1 for n, p in ex.items() if n != "base" and p["moved_vs_base"]),
                "scenarios": max(len(ex) - 1, 0), "static": c.get("static", []), "pass": c.get("pass"),
                "helper_today": today.get(k, 0), "helper_after": today.get(k, 0) if r.get("status") == "skip" else 0})
        files.append((work.name, check["pass"], sheets.get(work.name)))
    (pilot / "report.json").write_text(json.dumps({"tables": rows, "files": files}, indent=1, default=str), encoding="utf-8")

    yes = lambda b: "—" if b is None else ("yes" if b else "**no**")  # noqa: E731
    rw = [r for r in rows if r["status"] == "rewritten"]
    md = ["# Data Table rewrite", "",
          f"{len(files)} files, {len(rows)} tables: {len(rw)} rewritten as ordinary formulas, "
          f"{sum(1 for r in rows if r['status'] == 'skip')} skipped (not rebuilt: the converter keeps Excel's values).",
          f"Engine check: {sum(1 for r in rows if r['pass'])}/{len(rows)} tables pass. "
          f"Helper cells: {sum(r['helper_today'] for r in rows):,} today → {sum(r['helper_after'] for r in rows):,} after the rewrite.", "",
          "## Tables", "",
          "| File | Table | Route | Status | Closure | Chained | Longest formula | As opened | Perturbed | Scenarios that moved the table | Static | Helper cells today → after |",
          "|---|---|---|---|---|---|---|---|---|---|---|---|"]
    for r in rows:
        md.append(f"| {r['file']} | {r['table']} | {r['brief']} | {r['status']} | {r['closure'] or '—'} | {r['chained'] or '—'} | "
                  f"{r['longest'] or '—'} | {yes(r['base_ok'])} | {yes(r['perturbed_ok'])} | "
                  f"{r['moved']}/{r['scenarios'] if r['scenarios'] else '—'} | {'ok' if not r['static'] else '; '.join(r['static'][:2])} | "
                  f"{r['helper_today']:,} → {r['helper_after']:,} |")
    if not sheets:
        (pilot / "report.md").write_text("\n".join(md) + "\n", encoding="utf-8")
        print("\n".join(md))
        return
    md += ["", "## Converted Sheets vs the engine (rewritten copies, `--library native`)", "",
           "| File | Engine check | Formula cells compared | Real mismatches | Error-code only | Float noise | Circular source | Formulas lost | Tables still Data Tables (route) |",
           "|---|---|---|---|---|---|---|---|---|"]
    for name, ok, s in files:
        if not s:
            md.append(f"| {name} | {yes(ok)} | not converted | | | | | | |")
            continue
        left = ", ".join(f"{a}!{b} ({c})" for a, b, c in s["tables_left"]) or "none"
        md.append(f"| [{name}]({s.get('url')}) | {yes(ok)} | {s.get('compared', '—')} | {s.get('mismatches', '—')} | "
                  f"{s.get('error_code', '—')} | {s.get('float_noise', '—')} | {s.get('circular', '—')} | {s.get('lost', '—')} | {left} |")
    (pilot / "report.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    print("\n".join(md))


if __name__ == "__main__":
    main()
