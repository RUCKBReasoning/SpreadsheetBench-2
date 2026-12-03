"""report.md for a converter run."""

import datetime as dt
from collections import Counter


def _names(d):
    return ", ".join(f"{k}×{v}" for k, v in sorted(d.items())) if d else ""


def write_report(out, run):
    files = run["files"]
    ok = [f for f in files if "error" not in f]
    lines = [
        "# Conversion report", "",
        f"Generated {dt.datetime.now():%Y-%m-%d %H:%M}. Library mode **{run['mode']}**, "
        f"translation {'on' if run['translate'] else 'off'}{', dry run (no Google calls)' if run['dry_run'] else ''}.",
        "",
    ]
    if run.get("drive_folder"):
        lines += [f"Drive folder: https://drive.google.com/drive/folders/{run['drive_folder']}", ""]

    need_lib = [f for f in ok if f["library"]["used"]]
    need_tr = [f for f in ok if f.get("translate", {}).get("formulas")]
    unsupported = Counter(n for f in ok for n in f["unsupported"])
    lines += [
        f"- {len(files)} files, {len(files) - len(ok)} errors",
        f"- {len(need_lib)} use library functions; {len(need_tr)} had formulas translated",
        f"- {sum(1 for f in ok if f['unsupported'])} still use unsupported functions",
        f"- {sum(1 for f in ok if f.get('fills', {}).get('cells'))} {'have fills to recolour' if run['dry_run'] else 'had fills recoloured'} to Excel's colours "
        f"({sum(f.get('fills', {}).get('cells', 0) for f in ok)} cells: pattern, gradient and tinted fills)",
        "",
    ]
    if unsupported:
        lines += ["## Unsupported functions", "", "| Function | Files |", "|---|---|"]
        lines += [f"| {n} | {c} |" for n, c in unsupported.most_common()]
        lines.append("")

    lines += ["## Files", "",
              "| # | File | Library bundled | Library left as is | Library cells match Excel | Data tables | Translated | Not translated | Unsupported |",
              "|---|---|---|---|---|---|---|---|---|"]
    for f in files:
        if "error" in f:
            lines.append(f"| {f['index']} | {f['file']} | ERROR: {f['error']} | | | | | | |")
            continue
        tbl = f.get("datatables", {})
        if not (f["library"]["used"] or tbl.get("count") or f.get("translate", {}).get("formulas")
                or f.get("translate", {}).get("left_as_is") or f["unsupported"]):
            continue  # nothing for the converter to do: keep the table to files that matter
        name = f"[{f['file']}]({f['url']})" if f.get("url") else f["file"]
        tr = f.get("translate", {})
        chk = f.get("library_check")
        chk = f"{chk['checked'] - len(chk['still_different'])}/{chk['checked']}" if chk else ""
        lines.append(
            f"| {f['index']} | {name} | {', '.join(f['library']['bundled'])} | "
            f"{', '.join(f['library'].get('left_as_is', []))} | {chk} | "
            f"{(str(tbl['count']) + (' live' if tbl['live'] else ' static')) if tbl.get('count') else ''} | {_names(tr.get('translated'))} | "
            f"{_names(tr.get('left_as_is'))} | {', '.join(f['unsupported'])} |")
    diffs = [(f, d) for f in ok for d in f.get("library_check", {}).get("still_different", [])]
    if diffs:
        lines += ["", "## Library cells that still differ from Excel", "",
                  "| File | Cell | Excel | Sheets | Formula |", "|---|---|---|---|---|"]
        lines += [f"| {f['file']} | {d['cell']} | {d['excel']} | {d['sheets']} | `{d['formula'][:80]}` |" for f, d in diffs]
    lines.append("")
    (out / "report.md").write_text("\n".join(lines), encoding="utf-8")
