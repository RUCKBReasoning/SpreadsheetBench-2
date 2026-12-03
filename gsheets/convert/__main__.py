"""xlsx → Google Sheets converter with an Apps Script library for missing Excel functions.

Passes, per workbook:
  1. scan       functions used, classified (native / library / translate / unsupported)
  2. library    bundle Code.gs: every function (full), just the ones used (required), or none
  3. upload     xlsx → native Google Sheet; recolour the fills the import draws wrong
                (pattern, gradient and tinted fills, convert/fills.py)
  4. translate  rewrite built-ins Sheets lacks or runs differently into native formulas
  5. attach     bind Code.gs to the Sheet and re-enter the cells that call it
  6. check      compare those cells with Excel's cached values; clear and retry failures
  7. report     convert_out/<run>/manifest.json and report.md

With --library none, functions the library would provide stay as they are and show
#NAME? in Sheets. --no-translate also leaves the built-ins as they are, --no-fills the fills.

With --library native there is no Apps Script either: the library's functions become native
formulas (convert/native/), reading a hidden data sheet where they need tables; Data Tables
are rebuilt natively; built-ins Sheets runs differently get wrappers; functions that need an
external service are frozen at Excel's value. The cells it rewrites are checked like library
cells (step 6).

Vendored from the ExcelToGSheet_Converter repo (SpreadSheet-GSheet/convert). Here it signs in with the project's
own login (python -m gsheets login; gsheets/auth.py) and writes into a Drive folder you name.

Usage (from the repo root):
    python -m gsheets.convert FILE.xlsx ... --parent-folder <Drive folder ID> [--folder NAME]
                              [--library full|required|none|native] [--no-translate] [--no-fills]
    python -m gsheets.convert --dataset --dry-run   # coverage only, no Google calls
For SpreadsheetBench tasks use `python -m gsheets convert`, which also writes the task manifest.
"""

import argparse
import datetime as dt
import json
import os
from pathlib import Path

from gsheets.manifest import DATA_ROOT as DATASET
from . import library
from .report import write_report
from .datatables import data_tables
from .formula import function_names
from .repair import repaired
from .richdata import displays
from .scan import (book_info, calc_settings, classify, defined_names, filled_cells, scan, sheets_functions,
                   text_cells, workbook_formulas)
from .translate import BARE_REF_RE, RULES, blank_ref, sumproduct_text, translate

ROOT = Path(__file__).resolve().parent.parent.parent  # the repo root


def resolve_inputs(args):
    paths = []
    if args.dataset:
        paths += sorted(DATASET.rglob("*.xlsx"))
    for f in args.files:
        p = Path(f)
        paths.append(p if p.exists() else DATASET / f)
    missing = [str(p) for p in paths if not p.exists()]
    if missing:
        raise SystemExit("not found: " + ", ".join(missing))
    return paths


def translate_cells(cells, renames, available, names=None, book=None, native=None):
    """{cell: formula} → ({cell: new formula}, translated counts, left-as-is counts).

    Keys are (sheet, A1) for a live Sheet; names are the workbook's defined names, resolved
    in the cell's sheet first (AREAS of a sheet-level name). native is a NativeContext for
    --library native; formulas calling a rule that needs its own cell are translated per cell.
    """
    changed, done, skipped, memo = {}, {}, {}, {}
    per_cell = set()
    if native is not None:
        from .native import native_rules
        per_cell = {n for n, r in native_rules().items() if r.cell}
    # A sheet-level LAMBDA name can be called from any formula (ISOMITTED folding inlines it).
    scoped_lambdas = any(s is not None and "LAMBDA" in d.upper() for (s, _), d in (names or {}).items())
    for k, f in cells.items():
        if not isinstance(f, str) or not f.startswith("="):
            continue
        up = f.upper()
        needs_scope = scoped_lambdas or any(t in up for t in ("AREAS", "CELL(", "FIELDVALUE(", "_FV("))
        if native is not None:
            needs_scope = True
            own = bool(per_cell) and bool(per_cell & set(function_names(f)))
            native.cell = k if own and isinstance(k, tuple) else None
        scope = k[0] if isinstance(k, tuple) and needs_scope else None
        key = (scope, f, native.cell if native is not None else None)
        if key not in memo:
            memo[key] = translate(f, renames, available, names, scope, book, native)
        new, d, s = memo[key]
        if new != f:
            changed[k] = new
        for src, dst in ((d, done), (s, skipped)):
            for n, c in src.items():
                dst[n] = dst.get(n, 0) + c
    return changed, done, skipped


def folder_filled(path):
    """Cells filled in every xlsx of path's folder (a project: its inputs and golden): the intersection of
    scan.filled_cells. A reference to a cell empty in any of them gets the wrapper in all of them, so the
    project's Sheets carry the same formulas (the wrapper changes nothing where the cell is filled)."""
    files = sorted(p for p in Path(path).parent.glob("*.xlsx") if not p.name.startswith("~$"))
    out = None
    for f in files:
        s = filled_cells(f)
        out = s if out is None else out & s
    return out if out is not None else filled_cells(path)


def blank_refs(cells, changed, path, scope="file"):
    """{cell: rewrite} for formulas that are just a reference to a cell empty in the xlsx
    (translate.blank_ref); cells already translated are left to their translation.
    scope "folder": empty in any xlsx of the same folder (folder_filled)."""
    todo = {k: f for k, f in cells.items() if k not in changed and BARE_REF_RE.match(f.strip())}
    if not todo:
        return {}
    filled = folder_filled(path) if scope == "folder" else filled_cells(path)
    titles = {t for t, _ in filled} | {t for t, _ in cells}
    out = {}
    for k, f in todo.items():
        new = blank_ref(f, k[0], filled, titles)
        if new:
            out[k] = new
    return out


def text_sumproducts(cells, changed, text):
    """{cell: rewrite} for SUMPRODUCTs over cells holding text in the xlsx
    (translate.sumproduct_text), applied on top of any translation already made."""
    out = {}
    for k, f in cells.items():
        f = changed.get(k, f)
        if "SUMPRODUCT" in f.upper():
            new = sumproduct_text(f, k[0], text)
            if new:
                out[k] = new
    return out


def status_line(rec):
    s = f"library {rec['library']['bundled'] or '-'}, translated {rec.get('translate', {}).get('formulas', 0)} formulas"
    if rec["unsupported"]:
        s += f", unsupported {rec['unsupported']}"
    dt = rec.get("datatables", {})
    if dt.get("count"):
        s += f", {dt['count']} data tables ({'live' if dt['live'] else 'static'})"
    f = rec.get("fills", {})
    if f.get("cells"):
        s += f", {f['cells']} fills {'recoloured' if rec.get('file_id') else 'to recolour'}"
    c = rec.get("library_check")
    if c:
        s += f", library cells {c['checked'] - len(c['still_different'])}/{c['checked']} match Excel"
        s += f" ({c['retried']} retried)" if c["retried"] else ""
        s += f", {c['volatile']} volatile (only failed calls checked)" if c.get("volatile") else ""
    return s


def convert_one(path, idx, args, mods, native, work, svc):
    rel = str(path.relative_to(DATASET) if path.is_relative_to(DATASET) else path)
    # Malformed XML parts (undeclared namespace prefixes) stop openpyxl, Excel and Google's
    # import alike: read and upload a repaired copy instead.
    path, fixed = repaired(path, work)
    used = scan(path)
    classes = classify(used, library.functions(mods), native)
    lib_used = {n for n, c in classes.items() if c == "library"}
    if not args.no_translate:  # library functions that translations call (A1:.B9 → TRIMRANGE)
        lib_used |= {r for n, c in classes.items() if c == "translate" for r in RULES[n].requires}
    lib_used = sorted(lib_used)
    rec = {
        "index": idx, "file": rel, "repaired_parts": fixed,
        "functions": dict(sorted(used.items())), "classes": dict(sorted(classes.items())),
        "unsupported": sorted(n for n, c in classes.items() if c == "unsupported"),
        "library": {"mode": args.library, "used": lib_used},
    }

    # 2. library
    # Data Tables become live through the datatables feature; without it they stay static values.
    tables = data_tables(path)
    native_mode = args.library == "native"
    rec["datatables"] = {"count": len(tables), "live": bool(tables) and args.library not in ("none", "native"),
                         "tables": tables}
    modules = library.select(mods, args.library, lib_used, ["datatables"] if tables else [])
    code = library.bundle(modules, args.library, {"XL_DATA_TABLES_": tables}
                          if any(m.feature == "datatables" for m in modules) else None)
    if code:
        (work / "Code.gs").write_text(code, encoding="utf-8")
        (work / "appsscript.json").write_text(json.dumps(library.manifest(), indent=2), encoding="utf-8")
    rec["library"].update({"bundled": [m.excel for m in modules if not m.helper],
                           "features": [m.feature for m in modules if m.feature],
                           "modules": [m.name for m in modules], "bytes": len(code or "")})
    if args.library == "none":
        rec["library"]["left_as_is"] = lib_used
    renames = library.renames(mods) if code else {}
    available = {m.excel for m in modules if not m.helper}
    names = defined_names(path)
    book = book_info(path)
    ctx = None
    if native_mode:
        from .native import NativeContext
        ctx = NativeContext(names=names, book=book, path=path)
    if args.dry_run:
        if not args.no_fills:
            from .fills import fill_patches
            _, kinds = fill_patches(path)
            rec["fills"] = {"cells": sum(kinds.values()), "kinds": dict(kinds)}
        if not args.no_translate:
            cells = dict(enumerate(workbook_formulas(path)))
            changed, done, skipped = translate_cells(cells, renames, available, names, book, ctx)
            rec["translate"] = {"formulas": len(changed), "translated": done, "left_as_is": skipped,
                                "entity_cells": len(displays(path))}
            if ctx is not None:
                rec["native"] = native_summary(ctx, done, skipped)
        return rec

    # 3. upload; the import drops iterative calculation, so restore it
    from .google import read_sheets, set_iterative, upload_new, write_formulas
    drive, sheets, folder_id = svc["drive"], svc["sheets"], svc["folder"]
    up = upload_new(drive, path, f"{idx:02d}__{path.stem}__{args.library}", folder_id)
    sid = rec["file_id"] = up["id"]
    rec["url"] = up["webViewLink"]
    iterate, max_iter, delta = calc_settings(path)
    rec["iterate"] = iterate
    if iterate:
        set_iterative(sheets, sid, max_iter, delta)
    # pattern and gradient fills, and tinted colours, come out in another colour: set Excel's
    if not args.no_fills:
        from .fills import patch_fills
        rec["fills"] = patch_fills(sheets, sid, path)
    # Text constants like "= Cash Flows from Operations" read back the same as formulas
    text = text_cells(path)
    cells = {k: f for k, f in read_sheets(sheets, sid, render="FORMULA").items()
             if isinstance(f, str) and f.startswith("=") and k not in text}

    # 4. translate (native mode: freeze external-service cells first, and write the data sheet
    # the rewrites read before the rewrites themselves)
    written = {}
    native_cells = {}
    frozen = {}
    if native_mode:
        frozen = freeze(sheets, sid, path, cells)
        for k in frozen:
            cells.pop(k)
    if not args.no_translate:
        changed, done, skipped = translate_cells(cells, renames, available, names, book, ctx)
        if ctx is not None:
            from .native import data as native_data
            rec["native"] = native_summary(ctx, done, skipped)
            rec["native"]["data_sheet"] = native_data.write(sheets, sid, ctx)
            rec["native"]["frozen"] = {f"{t}!{a1}": fn for (t, a1), fn in frozen.items()}
            lib = set(rec["library"]["used"])
            native_keys = [k for k in changed if lib & set(function_names(cells[k]))]
        blanks = blank_refs(cells, changed, path, args.blank_scope)
        changed.update(blanks)
        sumproducts = text_sumproducts(cells, changed, text)
        changed.update(sumproducts)
        if ctx is not None:
            native_cells = {k: changed[k] for k in native_keys}  # as written, after the fixes above
        if changed:
            write_formulas(sheets, sid, changed)
        written = changed
        rec["translate"] = {"formulas": len(changed), "translated": done, "left_as_is": skipped,
                            "blank_refs": len(blanks), "sumproduct_text": len(sumproducts),
                            "examples": [{"cell": f"{t}!{a1}", "from": cells[(t, a1)], "to": f}
                                         for (t, a1), f in list(changed.items())[:5]]}
        # Linked data type cells (Stocks, ...) import as #VALUE!: show the entity's name instead.
        shown = displays(path)
        if shown:
            from .google import retry, sheet_range
            body = {"valueInputOption": "RAW",
                    "data": [{"range": sheet_range(t, a1), "values": [[v]]} for (t, a1), v in shown.items()]}
            retry(lambda: sheets.spreadsheets().values().batchUpdate(spreadsheetId=sid, body=body).execute())
        rec["translate"]["entity_cells"] = len(shown)
        if ctx is not None and ctx.notes:
            from .google import add_notes
            add_notes(sheets, sid, ctx.notes)
    cells.update(written)

    # 5. attach, then re-enter what still shows import-time errors: cells calling library
    # functions, or every formula when iteration had to be switched back on (loops seeded
    # with Excel's values, convert/cycles.py)
    lib_cells = {}
    if code:
        from .attach import attach
        rec["script_id"] = attach(svc["script"], sheets, sid, code, f"Excel functions ({path.stem})")
        bundled = {m.name for m in modules if not m.helper}
        lib_cells = {k: f for k, f in cells.items() if bundled & set(function_names(f))}
    if iterate:
        # Translated cells too: a loop through one must be entered in loop order
        from .cycles import enter_iterative
        rec["loops"] = enter_iterative(sheets, sid, path, cells)
        rec["reentered"] = len(cells)
    else:
        reenter = {k: f for k, f in lib_cells.items() if k not in written}  # freshly written already
        if reenter:
            write_formulas(sheets, sid, reenter)
        rec["reentered"] = len(reenter)
    if tables and native_mode:  # rebuilt natively; tables it can't rebuild keep Excel's values
        from .native.datatables import build_tables
        built = build_tables(sheets, sid, path, tables, cells)
        rec["datatables"].update(native=built, live=bool(built.get("live")))
        done_refs = {(b["sheet"], b["ref"]) for b in built.get("tables", []) if b.get("route") != "static"}
        tables = [t for t in tables if (t["sheet"], t["ref"]) not in done_refs]
    if tables:  # LibreOffice TABLE() blocks show #NAME?, files without cached values an empty block
        from .datatables import first_values
        rec["datatables"]["first_values"] = first_values(sheets, sid, path, tables)

    # 6. check library cells (or their native rewrites) against Excel's cached values; retry transient failures
    if lib_cells:
        from .verify import settle
        rec["library_check"] = settle(sheets, sid, path, lib_cells)
    if native_cells:
        from .verify import settle
        rec["native_check"] = settle(sheets, sid, path, native_cells)
    return rec


def native_summary(ctx, done, skipped):
    from .native import native_rules, native_wrappers
    rules, wraps = native_rules(), native_wrappers()
    return {"rules": {n: c for n, c in done.items() if n in rules},
            "wrappers": {n: c for n, c in done.items() if n in wraps},
            "left_as_is": {n: c for n, c in skipped.items() if n in rules or n in wraps},
            "data": sorted(ctx.data), "notes": len(ctx.notes)}


def freeze(sheets, sid, path, cells):
    """Native mode: cells calling a function that needs an external service get Excel's cached
    value and a note (convert/native/frozen.py). Returns {(sheet, A1): first frozen function}."""
    from .native.frozen import NOTE, frozen_in
    hits = {}
    for k, f in cells.items():
        fns = frozen_in(function_names(f))
        if fns:
            hits[k] = fns[0]
    if hits:
        from .google import add_notes, write_values
        from .verify import excel_cached
        write_values(sheets, sid, excel_cached(path, list(hits)))
        add_notes(sheets, sid, {k: NOTE.format(fn=fn) for k, fn in hits.items()})
    return hits


def main():
    ap = argparse.ArgumentParser(prog="python -m gsheets.convert", description=__doc__.split("\n\n")[0])
    ap.add_argument("files", nargs="*", help="xlsx paths (absolute, or relative to the dataset)")
    ap.add_argument("--library", choices=library.MODES, default="required")
    ap.add_argument("--no-translate", action="store_true", help="leave built-ins Sheets runs differently as they are")
    ap.add_argument("--no-fills", action="store_true", help="leave pattern, gradient and tinted fills as the import draws them")
    ap.add_argument("--blank-scope", choices=("file", "folder"), default="file",
                    help="wrap =ref as IF(ISBLANK(ref),0,ref) where the cell is empty in this xlsx (file) or in any xlsx "
                         "of its folder (folder: a project's inputs and golden get the same formulas)")
    ap.add_argument("--dataset", action="store_true", help="add every xlsx in the dataset")
    ap.add_argument("--dry-run", action="store_true", help="scan and bundle only; no Google calls")
    ap.add_argument("--out-dir", type=Path, help="default convert_out/<timestamp>")
    ap.add_argument("--folder", help="Drive folder name to create (or reuse) under --parent-folder")
    ap.add_argument("--parent-folder", default=os.environ.get("SSB_DRIVE_PARENT"),
                    help="Drive folder ID the run folder goes in (default: $SSB_DRIVE_PARENT)")
    args = ap.parse_args()

    paths = resolve_inputs(args)
    if not paths:
        ap.error("no input files (give paths or --dataset)")
    if not args.dry_run and not args.parent_folder:
        ap.error("give --parent-folder <Drive folder ID> or set SSB_DRIVE_PARENT")
    stamp = f"{dt.datetime.now():%Y%m%d-%H%M%S}"
    out = args.out_dir or ROOT / "convert_out" / f"{stamp}_{args.library}{'_dry' if args.dry_run else ''}"
    out.mkdir(parents=True, exist_ok=True)
    mods = library.load_registry()
    native = sheets_functions()

    svc = None
    if not args.dry_run:
        from .google import ensure_folder, script_service, services
        drive, sheets = services()
        svc = {"drive": drive, "sheets": sheets, "script": script_service() if args.library not in ("none", "native") else None,
               "folder": ensure_folder(drive, args.folder or f"convert_{stamp}_{args.library}", args.parent_folder)}
        print("Drive folder:", f"https://drive.google.com/drive/folders/{svc['folder']}")

    records = []
    for idx, path in enumerate(paths):
        work = out / f"{idx:03d}__{path.stem}"
        work.mkdir(exist_ok=True)
        try:
            rec = convert_one(path, idx, args, mods, native, work, svc)
        except Exception as e:  # keep going so one bad file doesn't sink the run
            rec = {"index": idx, "file": str(path), "error": f"{type(e).__name__}: {e}"}
        (work / "record.json").write_text(json.dumps(rec, indent=2), encoding="utf-8")
        records.append(rec)
        print(f"[{idx}] {rec['file']}: {rec.get('error') or status_line(rec)}")

    run = {"mode": args.library, "translate": not args.no_translate, "dry_run": args.dry_run,
           "drive_folder": svc and svc["folder"], "files": records}
    (out / "manifest.json").write_text(json.dumps(run, indent=2), encoding="utf-8")
    write_report(out, run)
    print(f"\nReport: {out / 'report.md'}")


if __name__ == "__main__":
    main()
