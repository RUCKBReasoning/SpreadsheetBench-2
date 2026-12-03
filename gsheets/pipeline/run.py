"""Convert dataset workbooks to Google Sheets and prove each one behaves like the spreadsheet engine.

    uv run python -m gsheets pipeline run --category Template [--id 01_01 ...] [--only REGEX]
                                          [--engine auto|excel|libreoffice] [--parent-folder <Drive ID>]
                                          [--publish <Drive ID>] [--no-edit-test] [--solve-test] [--no-align]
                                          [--data-root DIR]

Steps, per file of the selected tasks (each input and golden once):
  1. fix        the recorded fix rows (fixes/edits.csv) applied to a copy: iteration settings, loop guards, golden
                corrections; each row must match the file (or be in it already)
  2. tables     Excel Data Tables: converted from an agent-rewritten copy (LET formulas); without a passing rewrite
                the file is reported needs-agent with a prepared work folder for its rewrite.json
  3. convert    native Google Sheets formulas, no Apps Script, into <parent>/pipeline_<run>
  4. check      every formula cell of the Sheet against the engine's full recalculation of the xlsx
  5. edit test  3 inputs changed in a copy of the Sheet and in the xlsx; both must move the same way
  6. solve test the golden's fix applied to a copy of the input Sheet must grade as the golden, and the unchanged
                copy must fail (solve_test.py). Run for the inputs listed under solve_gate in
                fixes/known_differences.json, which do not pass without it, and for every task with --solve-test
  7. publish    (--publish only) passing Sheets moved into <publish folder>/<Category>/spreadsheet/...; a Sheet
                already there goes to replaced_<date>/; then the blank-reference alignment of the touched projects
                (logged, undoable: `pipeline align --undo`), the local manifest and the run's known differences

An input whose golden fails, is held or needs an agent in the same run is held: a published pair always matches.
Cells listed in fixes/known_differences.json may differ without failing a file (accepted Excel-vs-Sheets behaviour).

Writes <work>/runs/<run>/report.md and results.json (work: SSB_WORK_DIR, default convert_out/pipeline).
"""

from __future__ import annotations

import argparse
import os
import shutil
from collections import Counter, defaultdict
from pathlib import Path

from gsheets import engine as engines

from . import fix as fixstep
from .common import (AGENT, DRIVE_NAME, FAIL, FIXES, HELD, PASS, PY, WORK, jload, jsave, log, run, slug, stamp)
from .source import revision, select


class Run:
    def __init__(self, a):
        self.a = a
        self.name = a.name or stamp()
        self.dir = WORK / "runs" / self.name
        self.dir.mkdir(parents=True, exist_ok=True)
        self.logs = self.dir / "logs"
        self.items = select(a.data_root, a.category, a.id, a.only)
        self.eng = engines.get(a.engine)
        self.known = jload(FIXES / "known_differences.json", {})
        self.res = {k: {"status": None, "reasons": [], "sheet": None} for k in self.items}
        self.conv: dict[str, Path] = {}        # key -> staged xlsx to convert
        self.excel_src: dict[str, Path] = {}   # key -> xlsx the engine checks against (the fixed file)
        self.drive = self.sheets = None

    # ------------------------------------------------------------ helpers
    def set(self, key, status, reason=None):
        r = self.res[key]
        if r["status"] != FAIL:  # a failure is final
            r["status"] = status
        if reason:
            r["reasons"].append(reason)

    def live(self):
        return [k for k in self.items if self.res[k]["status"] is None]

    def services(self):
        if self.drive is None:
            from gsheets.convert.google import services
            self.drive, self.sheets = services()
        return self.drive, self.sheets

    # ------------------------------------------------------------ 1. fix
    def fix(self):
        rows = fixstep.load_rows()
        for k in self.items:
            dst = self.dir / "fixed" / k
            try:
                r = fixstep.fix_file(self.eng, self.items[k]["file"], dst, rows.get(k, []))
            except Exception as e:  # noqa: BLE001
                r = {"status": "failed", "reason": f"{type(e).__name__}: {str(e)[:300]}"}
            self.res[k]["fix"] = {x: r.get(x) for x in ("status", "rows", "engine", "repair", "removed") if r.get(x)}
            if r["status"] != "ok":
                self.set(k, FAIL, f"fix: {r.get('reason')}")
            else:
                self.excel_src[k] = dst
        n = sum(1 for k in self.items if any(x["status"] == "applied" for x in self.res[k]["fix"].get("rows", [])))
        log(f"fix: {n} file(s) changed by fix rows")

    # ------------------------------------------------------------ 2. Data Tables
    def tables(self):
        from .tables import table_step
        dt_root = WORK / "dt"
        for k in self.live():
            r = table_step(k, self.excel_src[k], dt_root, self.logs)
            self.res[k]["tables"] = r.get("tables")
            if "error" in r:
                self.set(k, FAIL, r["error"])
            elif "agent" in r:
                self.res[k]["workdir"] = r["agent"]
                self.set(k, AGENT, f"{r['tables']} Data Table(s) need a rewrite in {r['agent']}")
            else:
                staged = self.dir / "stage" / k  # converted under the dataset's own file name
                staged.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(r["convert"], staged)
                self.conv[k] = staged
                if r.get("workdir"):
                    self.res[k]["workdir"] = r["workdir"]
                if r.get("reused"):  # a recorded rewrite (fixes/datatables/) passed its check here
                    self.res[k]["dt_reused"] = r["reused"]
        log(f"tables: {len(self.conv)} file(s) ready to convert, "
            f"{sum(1 for k in self.items if self.res[k]['status'] == AGENT)} need the Data Table rewrite")

    # ------------------------------------------------------------ 3. convert
    def convert(self):
        keys = [k for k in self.live() if k in self.conv]
        if not keys:
            return
        out = self.dir / "convert"
        code = run([PY, "-m", "gsheets.convert", *[self.conv[k] for k in keys], "--library", "native",
                    "--parent-folder", self.a.parent_folder, "--folder", f"pipeline_{self.name}", "--out-dir", out],
                   self.logs / "convert.log")
        by_file = {os.path.normcase(str(Path(self.conv[k]).resolve())): k for k in keys}
        seen = set()
        for p in sorted(out.glob("*/record.json")):
            r = jload(p)
            k = by_file.get(os.path.normcase(str(Path(r["file"]).resolve())))
            if k is None:
                continue
            seen.add(k)
            if r.get("file_id") and not r.get("error"):
                self.res[k]["sheet"] = r["file_id"]
                self.res[k]["url"] = r.get("url")
                self.res[k]["record_dir"] = str(p.parent)
            else:
                self.set(k, FAIL, f"convert: {r.get('error', 'no Sheet')}")
        for k in set(keys) - seen:
            self.set(k, FAIL, f"convert produced no record (exit {code}; see logs/convert.log)")
        log(f"convert: {sum(1 for k in keys if self.res[k]['sheet'])} of {len(keys)} converted")

    # ------------------------------------------------------------ 4. engine check
    def check(self):
        from .verify import mismatched_cells, verify_file
        _, sheets = self.services()
        allowed_all = self.known.get("verify", {})
        for k in [k for k in self.live() if self.res[k]["sheet"]]:
            try:
                v = verify_file(self.eng, sheets, self.conv[k], self.res[k]["sheet"], Path(self.res[k]["record_dir"]))
            except Exception as e:  # noqa: BLE001
                self.set(k, FAIL, f"check: {type(e).__name__}: {str(e)[:300]}")
                continue
            m = v[v["main"]]
            cells = mismatched_cells(v)
            allowed = set(allowed_all.get(k, []))
            planted = (cells - allowed) & self.planted_cells(k) if cells - allowed else set()
            new = sorted(cells - allowed - planted)
            self.res[k]["check"] = {"engine": v["engine"], "compared": m["compared"], "mismatches": m["mismatches"],
                                    "known": len(cells & allowed), "planted": len(planted),
                                    "formulas_lost": v["formulas_lost"]}
            if v["formulas_lost"]:
                self.set(k, FAIL, f"check: {v['formulas_lost']} formulas lost, e.g. {v['formulas_lost_examples'][:2]}")
            elif v["unverified"]:
                self.set(k, FAIL, "check: no reference values (the engine could not recalculate the file)")
            elif new:
                self.set(k, FAIL, f"check: {len(new)} cell(s) differ from {v['engine']}, e.g. {', '.join(new[:8])}")
        log("check done")

    def planted_cells(self, k) -> set[str]:
        """The cells of a solve-gated input that its golden's fix rewrites: the task's planted error. Where the two
        engines calculate a planted formula differently, that is not held against the Sheet, because the solve test
        proves the fixed Sheet instead. Derived from the two workbooks, so no list of planted cells is kept."""
        e = self.items[k]
        g = e.get("golden")
        if e["kind"] != "input" or k not in self.known.get("solve_gate", {}) or g not in self.excel_src:
            return set()
        from .solve_test import fix_cells
        try:
            return fix_cells(self.excel_src[k], self.excel_src[g])
        except Exception as exc:  # noqa: BLE001
            log(f"planted cells of {k} not read: {type(exc).__name__}: {str(exc)[:200]}")
            return set()

    # ------------------------------------------------------------ 5. edit test
    def edit(self):
        if self.a.no_edit_test:
            return
        from gsheets.convert.google import ensure_folder
        from .edit_test import edit_test
        drive, sheets = self.services()
        keys = [k for k in self.live() if self.res[k]["sheet"]]
        if not keys:
            return
        folder = ensure_folder(drive, "edit_test", self.a.parent_folder)
        for k in keys:
            try:
                r = edit_test(self.eng, drive, sheets, folder, self.excel_src[k], self.res[k]["sheet"],
                              Path(k).stem, self.dir / "edit" / slug(k))
            except Exception as e:  # noqa: BLE001
                self.set(k, FAIL, f"edit test: {type(e).__name__}: {str(e)[:300]}")
                continue
            self.res[k]["edit"] = {x: r.get(x) for x in ("edits_landed", "new_mismatches", "error", "copy_url")}
            if r.get("error") and "no numeric input" not in r["error"]:
                self.set(k, FAIL, f"edit test: {r['error'][:200]}")
            elif r.get("new_mismatches") and k not in self.known.get("edit_test", {}):
                self.set(k, FAIL, f"edit test: {r['new_mismatches']} cell(s) follow the edit differently, "
                                  f"e.g. {', '.join(r['new_cells'][:6])}")
        log("edit test done")

    # ------------------------------------------------------------ 6. solve test
    def solve(self):
        gate = self.known.get("solve_gate", {})
        tasks = []  # (input key, golden key, task id)
        for k in self.live():
            e = self.items[k]
            if e["kind"] != "input" or not self.res[k]["sheet"] or not (self.a.solve_test or k in gate):
                continue
            g = e.get("golden")
            if g not in self.res:
                self.res[k]["solve"] = {tid: "not run: its golden is not in this run" for tid in e["ids"]}
                if k in gate:
                    self.set(k, FAIL, "solve test: its golden is not in this run (select the task with --id)")
                continue
            tasks += [(k, g, tid) for tid in e["ids"]]
        if not tasks:
            return
        from gsheets import manifest
        from gsheets.convert.google import ensure_folder
        from .solve_test import solve_task
        drive, sheets = self.services()
        folder = ensure_folder(drive, "solve_test", self.a.parent_folder)
        recalc: dict = {}
        ran = 0
        for k, g, tid in tasks:
            if self.res[g]["status"] is not None or not self.res[g]["sheet"]:
                continue  # the golden failed or is held: hold() keeps the input back
            cat = self.items[k]["cat"]
            try:
                row = manifest.dataset_rows(cat, self.a.data_root, [tid])[1][0]
                r = solve_task(self.eng, drive, sheets, folder, tid, row["answer_position"], self.excel_src[k],
                               self.excel_src[g], self.res[k]["sheet"], self.res[g]["sheet"],
                               self.dir / "solve" / f"{cat}_{tid}", name=f"{cat} {tid} ({self.name})", recalc=recalc)
            except Exception as e:  # noqa: BLE001
                self.res[k].setdefault("solve", {})[tid] = f"{type(e).__name__}: {str(e)[:200]}"
                self.set(k, FAIL, f"solve test {tid}: {type(e).__name__}: {str(e)[:300]}")
                continue
            ran += 1
            self.res[k].setdefault("solve", {})[tid] = r["verdict"] or "ok"
            self.res[g].setdefault("solve", {})[tid] = "ok" if r["ceiling"]["pass"] else "fails as the answer"
            if not r["ceiling"]["pass"]:
                self.set(g, FAIL, f"solve test {tid}: the golden Sheet graded as the answer fails: "
                                  f"{r['ceiling']['msg'][:150]}")
            elif r["verdict"]:
                self.set(k, FAIL, f"solve test {tid}: {r['verdict']}")
        log(f"solve test done ({ran} task(s))")

    # ------------------------------------------------------------ hold inputs of failed goldens
    def hold(self):
        for k, e in self.items.items():
            g = e.get("golden")
            if e["kind"] == "input" and g in self.res and self.res[g]["status"] not in (None, PASS):
                if self.res[k]["status"] is None:
                    self.set(k, HELD, f"its golden is {self.res[g]['status']}")
        for k in self.live():
            if self.res[k]["sheet"]:
                self.res[k]["status"] = PASS
            else:
                self.set(k, FAIL, "no converted Sheet")

    # ------------------------------------------------------------ 7. publish, align, local manifest, known differences
    def publish(self):
        from .publish import Publisher, drive_rel
        drive, sheets = self.services()
        pub = Publisher(drive, self.a.publish, self.name)
        projects = defaultdict(set)
        for k in self.items:
            r = self.res[k]
            if r["status"] != PASS:
                continue
            rel = drive_rel(k)
            r["replaced"] = pub.publish(r["sheet"], rel)
            r["published"] = rel
            projects[DRIVE_NAME[self.items[k]["cat"]]].add("/".join(rel.split("/")[:3]))
        log(f"published {sum(1 for k in self.items if self.res[k].get('published'))} Sheet(s) into {self.a.publish}")
        if not self.a.no_align:
            import re

            from .align import groups_from_drive, harmonise
            for cat, projs in sorted(projects.items()):
                only = "^(" + "|".join(re.escape(p) for p in sorted(projs)) + ")$"
                harmonise(drive, sheets, groups_from_drive(drive, pub.tree.folder((cat,)), cat), WORK / "align",
                          only=only, redo=True)
        if not self.a.no_manifest:
            self.manifest()

    def manifest(self):
        from gsheets import manifest
        rev = revision(self.a.data_root)
        by_cat = defaultdict(dict)
        for k, e in self.items.items():
            if e["kind"] != "golden" or self.res[k]["status"] != PASS:
                continue
            folder, rows = manifest.dataset_rows(e["cat"], self.a.data_root, e["ids"])
            for r in rows:
                ik = f"{e['cat']}/{r['spreadsheet_path']}"
                if self.res.get(ik, {}).get("status") != PASS:
                    continue
                by_cat[e["cat"]][str(r["id"])] = {
                    "input_sheet_id": self.res[ik]["sheet"], "golden_sheet_id": self.res[k]["sheet"],
                    **{x: r[x] for x in manifest.ROW_KEYS if x in r},
                    "input_sha256": manifest._sha256(folder / r["spreadsheet_path"]),
                    "golden_sha256": manifest._sha256(folder / r["golden_response_path"])}
        for cat, tasks in by_cat.items():
            src = f"pipeline run {self.name} ({rev.get('repo')}@{(rev.get('commit') or '')[:10]})"
            log(f"manifest: {len(tasks)} task(s) recorded in {manifest.save(cat, tasks, src)}")

    def known_differences(self):
        """Accepted differences of the passing Sheets, with their Sheet IDs, for the run folder."""
        files = []
        for k, cells in sorted(self.known.get("verify", {}).items()):
            r = self.res.get(k)
            if not r or r["status"] != PASS:
                continue
            e = self.items[k]
            files.append({"category": e["cat"], "file": e["path"], "sheet_id": r["sheet"], "role": e["kind"],
                          "task_ids": e["ids"], "reason": self.known.get("reasons", {}).get(k, ""),
                          "cells": [{"cell": c} for c in cells]})
        doc = {"_about": "Cells where a converted Sheet differs from the engine's recalculation and the difference was "
                         "accepted (fixes/known_differences.json); one entry per passing file of this run.",
               "run": self.name, "engine": self.eng.name, "files": files}
        jsave(self.dir / "known_differences.json", doc)
        return doc

    # ------------------------------------------------------------ report
    def report(self):
        cnt = Counter(self.res[k]["status"] for k in self.items)
        rev = revision(self.a.data_root)
        md = [f"# Pipeline run {self.name}", "",
              f"Engine: **{self.eng.name}**. Dataset: {rev.get('repo', self.a.data_root)}"
              f"{'@' + rev['commit'][:10] if rev.get('commit') else ''}. "
              f"Files {len(self.items)}: " + ", ".join(f"{s} {n}" for s, n in sorted(cnt.items(), key=str)) + ".", "",
              "| File | Status | Fix rows | Data Tables | Check (mismatches / compared) | Edit test (new) | Solve test "
              "| Sheet | Reasons |",
              "|---|---|---|---|---|---|---|---|---|"]
        for k in self.items:
            r = self.res[k]
            c = r.get("check") or {}
            fx = sum(1 for x in (r.get("fix") or {}).get("rows", []) if x["status"] == "applied")
            sheet = f"[open]({r['url']})" if r.get("url") else ""
            sv = r.get("solve") or {}
            bad = "; ".join(f"{t}: {v}" for t, v in sv.items() if v != "ok")
            solve = bad[:120] or ("ok" if sv else "")
            md.append(f"| {k} | {r['status']} | {fx or ''} | {r.get('tables') or ''} | "
                      f"{str(c.get('mismatches', '')) + ' / ' + str(c.get('compared', '')) if c else ''}"
                      f"{' (known %d)' % c['known'] if c.get('known') else ''}"
                      f"{' (planted %d)' % c['planted'] if c.get('planted') else ''} | "
                      f"{(r.get('edit') or {}).get('new_mismatches', '')} | {solve} | {sheet} | "
                      f"{'; '.join(r['reasons'])[:300]} |")
        agents = [k for k in self.items if self.res[k]["status"] == AGENT]
        if agents:
            md += ["", "## Needs the Data Table rewrite", "",
                   "In each work folder, write `rewrite.json` from `brief.json` using the schema in "
                   "`gsheets.dt_rewrite.apply`. Run `uv run python -m gsheets.dt_rewrite.check WORKDIR` "
                   "and rerun the pipeline after the check passes.", ""]
            md += [f"- `{self.res[k]['workdir']}` ({k})" for k in agents]
        (self.dir / "report.md").write_text("\n".join(md) + "\n", encoding="utf-8")
        jsave(self.dir / "results.json", {"run": self.name, "engine": self.eng.name, "dataset": rev,
                                          "items": {k: {**self.res[k], "ids": self.items[k]["ids"]} for k in self.items}})
        return cnt

    def go(self):
        log(f"run {self.name}: {len(self.items)} file(s), engine {self.eng.name} -> {self.dir}")
        self.fix()
        self.tables()
        if self.a.no_convert:
            for k in self.live():
                self.set(k, HELD, "--no-convert")
        else:
            self.convert()
            self.check()
            self.edit()
            self.solve()
        self.hold()
        if self.a.publish:
            self.publish()
        self.known_differences()
        cnt = self.report()
        log("result: " + ", ".join(f"{s} {n}" for s, n in sorted(cnt.items(), key=str)) + f"; {self.dir / 'report.md'}")
        return 0 if not cnt.get(FAIL) else 1


def main(argv=None) -> int:
    from .common import DATA_ROOT, CATEGORIES
    ap = argparse.ArgumentParser(prog="gsheets pipeline run", description=__doc__.split("\n\n")[0],
                                 formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__.split("\n\n", 2)[2])
    ap.add_argument("--category", action="append", choices=CATEGORIES, help="repeatable; default all")
    ap.add_argument("--id", action="append", help="task id, e.g. 01_01 (repeatable)")
    ap.add_argument("--only", help="regex on the file key, e.g. 'Model #9/'")
    ap.add_argument("--data-root", type=Path, default=DATA_ROOT)
    ap.add_argument("--engine", choices=engines.NAMES, default=os.environ.get("SSB_ENGINE", "auto"))
    ap.add_argument("--parent-folder", default=os.environ.get("SSB_DRIVE_PARENT"),
                    help="Drive folder for the converted Sheets and edit-test copies (default $SSB_DRIVE_PARENT)")
    ap.add_argument("--publish", metavar="DRIVE_ID", help="move passing Sheets into this dataset folder")
    ap.add_argument("--no-edit-test", action="store_true")
    ap.add_argument("--solve-test", action="store_true",
                    help="run the solve test for every task, not only for the inputs listed under solve_gate")
    ap.add_argument("--no-align", action="store_true", help="with --publish: skip the blank-reference alignment")
    ap.add_argument("--no-manifest", action="store_true",
                    help="with --publish: don't record the tasks in gsheets/manifest/ (e.g. a test folder)")
    ap.add_argument("--no-convert", action="store_true", help="fix and Data Table steps only (no Google calls)")
    ap.add_argument("--name", help="run folder name (default: a timestamp)")
    a = ap.parse_args(argv)
    if not a.no_convert and not a.parent_folder:
        ap.error("--parent-folder (or SSB_DRIVE_PARENT in .env) is needed to convert")
    return Run(a).go()
