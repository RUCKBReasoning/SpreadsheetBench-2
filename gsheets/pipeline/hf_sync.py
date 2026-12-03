"""Rebuild the shared Google Sheets from a manually extracted local dataset, one resumable stage at a time.

    uv run python -m gsheets pipeline sync --folder <shared Drive ID> [--state-dir DIR] [--links-root DIR]
    uv run python -m gsheets pipeline sync --folder ID --dry-run       what a tick would do; no writes
    uv run python -m gsheets pipeline sync --status                    the state in short
    uv run python -m gsheets pipeline sync --folder ID --undo-retire SHA8   move that upload's retired Sheets back

Meant for a scheduled task (every 15 minutes; Excel needs the user logged on). Each tick runs the current stage and
the ones after it until it is done or has to wait; a killed tick resumes at its stage. Stages (state.json "stage"):

    idle       read all three local categories and compare workbook hashes with the previous rebuild.
               Wait for --quiet-min minutes after the latest file change before starting.
    preflight  gsheets pipeline run --no-convert: fix rows and Data Tables; a Data Table file reuses its recorded
               rewrite (fixes/datatables/) when its check passes. Golden groups whose golden and inputs did not change
               since the baseline keep their Sheets ("unchanged", not rebuilt)
    convert    one gsheets pipeline run --publish per golden group, Template, Financial_Model, Debugging
    retire     Sheets under the folder's category trees whose path is no file of the dataset move to replaced_<date>/,
               renamed "<name> [removed hf-<sha8>]", each logged in runs/<sha8>/retired.jsonl (--undo-retire)
    links      gsheets manifest export-links -> <links-root>/hf_google_sheets_links_<date>_<sha8>/ for the dataset's
               author; a task whose Sheet was not rebuilt from this revision is marked excel_changed_after_conversion
    done       runs/<sha8>/report.md, baseline := target, back to idle

The state directory holds state.json, lock, sync.log, STATUS.md and runs/<sha8>/ (logs, report, retired.jsonl). A
first run with no state starts at idle with no baseline, so it rebuilds the local dataset in full. Check a link bundle
with `gsheets pipeline check-links`.
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

from .common import CATEGORIES, DATA_ROOT, DRIVE_NAME, PY, ROOT, WORK

ORDER = ["Template", "Financial_Model", "Debugging"]
assert sorted(ORDER) == sorted(CATEGORIES)
ONLINE = ("convert", "retire", "links")  # stages that need the Google login


class Config:
    folder = ""
    state_dir = WORK / "hf_sync"
    links_root = WORK / "links"
    quiet_min = 45

    @property
    def state(self) -> Path:
        return self.state_dir / "state.json"

    @property
    def lock(self) -> Path:
        return self.state_dir / "lock"

    @property
    def log(self) -> Path:
        return self.state_dir / "sync.log"

    @property
    def runs(self) -> Path:
        return self.state_dir / "runs"


C = Config()


# ---------------------------------------------------------------- small helpers
def now() -> dt.datetime:
    return dt.datetime.now()


def log(msg: str) -> None:
    line = f"[{now():%Y-%m-%d %H:%M:%S}] {msg}"
    print(line, flush=True)
    try:
        C.state_dir.mkdir(parents=True, exist_ok=True)
        with C.log.open("a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError:
        pass


def jload(p: Path, default=None):
    try:
        return json.loads(Path(p).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default


def jsave(p: Path, obj) -> None:
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(json.dumps(obj, indent=1, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, p)


def env() -> dict:
    """Use the repo's .env as defaults for the Drive publishing commands."""
    e = dict(os.environ)
    envfile = ROOT / ".env"
    if envfile.exists():
        for line in envfile.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip().removeprefix("export ").strip()
            v = v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            e.setdefault(k, v)
    e["PYTHONIOENCODING"] = "utf-8"
    return e


def sh(args: list, logfile: Path, timeout: int | None = None) -> int:
    """Run a command in the repo, its output appended to logfile."""
    logfile.parent.mkdir(parents=True, exist_ok=True)
    with logfile.open("a", encoding="utf-8") as fh:
        fh.write(f"\n=== {now():%Y-%m-%d %H:%M:%S} {' '.join(map(str, args))}\n")
        fh.flush()
        p = subprocess.run([str(a) for a in args], cwd=ROOT, env=env(), stdout=fh, stderr=subprocess.STDOUT,
                           timeout=timeout)
    return p.returncode


def pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH", "/FO", "CSV"], capture_output=True, text=True)
        return f'"{pid}"' in out.stdout
    try:
        os.kill(pid, 0)
    except OSError:
        return False
    return True


class Lock:
    """One tick at a time: a running tick's pid in the lock file; a lock of a dead pid is removed."""

    def __enter__(self):
        C.state_dir.mkdir(parents=True, exist_ok=True)
        if C.lock.exists():
            info = jload(C.lock, {}) or {}
            if pid_alive(int(info.get("pid", 0))):
                raise SystemExit(0)  # a tick is running: quiet exit
            log(f"stale lock of pid {info.get('pid')} removed")
            C.lock.unlink(missing_ok=True)
        fd = os.open(C.lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, json.dumps({"pid": os.getpid(), "since": f"{now():%Y-%m-%d %H:%M:%S}"}).encode())
        os.close(fd)
        return self

    def __exit__(self, *exc):
        C.lock.unlink(missing_ok=True)


def state() -> dict:
    s = jload(C.state, None) or {"baseline": None, "stage": "idle"}
    if s["stage"] != "idle" and "target_files" not in s:
        # A run started by a previous version targeted a remote commit. Start from the local files.
        s["stage"] = "idle"
    return s


def save(s: dict) -> None:
    s["updated"] = f"{now():%Y-%m-%d %H:%M:%S}"
    jsave(C.state, s)


def sha8(s: dict) -> str:
    return (s.get("target") or "")[:8]


def rundir(s: dict) -> Path:
    d = C.runs / sha8(s)
    d.mkdir(parents=True, exist_ok=True)
    return d


def git_head() -> str:
    p = subprocess.run(["git", "-C", str(ROOT), "rev-parse", "--short", "HEAD"], capture_output=True, text=True)
    return p.stdout.strip()


# ---------------------------------------------------------------- local dataset
def local_snapshot() -> tuple[str, float, dict[str, str]]:
    """Hash the complete set of local workbooks before publishing or retiring shared Sheets."""
    keys = list(items())
    if not keys:
        raise SystemExit(f"No workbooks found in {DATA_ROOT}. Extract the full dataset before syncing Drive.")
    keys.extend(f"{cat}/dataset.json" for cat in ORDER)
    files = {}
    newest = 0.0
    for key in keys:
        path = DATA_ROOT / key
        with path.open("rb") as workbook:
            files[key] = hashlib.file_digest(workbook, "sha256").hexdigest()
        newest = max(newest, path.stat().st_mtime)
    target = hashlib.sha256(json.dumps(files, sort_keys=True).encode()).hexdigest()
    return target, newest, files


def changed_files(new: dict, old: dict) -> list[str]:
    """Dataset files whose manifest entry differs between two revisions (the JSON files left out)."""
    return sorted(k for k in set(new) | set(old) if new.get(k) != old.get(k) and not k.endswith(".json"))


# ---------------------------------------------------------------- the dataset
def items() -> dict:
    """{key: entry} of the dataset in DATA_ROOT (the pipeline's own selection)."""
    from .source import select
    return select(DATA_ROOT, categories=ORDER)


def plan_groups(its: dict) -> dict:
    """{golden key: {"cat", "ids", "status"}}: one group per golden, in ORDER."""
    groups = {}
    for cat in ORDER:
        for k, e in its.items():
            if e["kind"] == "golden" and e["cat"] == cat:
                groups[k] = {"cat": cat, "ids": sorted(e["ids"]), "status": "pending"}
    return groups


def carry_unchanged(s: dict, its: dict) -> int:
    """Mark the groups whose golden and inputs are unchanged since the baseline "unchanged", keeping the run of the
    rebuild that published them (its results feed the link export). A group without such a run is rebuilt."""
    changed = s.get("changed")
    if changed is None:
        return 0
    changed = set(changed)
    prev = s.get("prev_groups") or {}
    n = 0
    for g, v in s["groups"].items():
        keys = [g] + list(its.get(g, {}).get("inputs", []))
        p = prev.get(g)
        if p and p.get("run") and not any(k in changed for k in keys):
            v.update({"status": "unchanged", "run": p["run"], "counts": p.get("counts", {})})
            n += 1
    return n


# ---------------------------------------------------------------- stages
def st_idle(s: dict, dry: bool) -> bool:
    head, newest, files = local_snapshot()
    if head == s.get("baseline"):
        log(f"waiting: local dataset {head[:8]} is the baseline")
        return False
    age = (now().timestamp() - newest) / 60
    if age < C.quiet_min:
        log(f"waiting: local files changed {age:.0f} min ago; starting after {C.quiet_min} quiet min")
        return False
    changed = None
    if s.get("baseline_files"):
        changed = changed_files(files, s["baseline_files"])
        if not changed:
            log(f"local dataset {head[:8]}: no workbook changed since {s['baseline'][:8]}")
            if not dry:
                s.update(baseline=head, baseline_files=files)
                save(s)
            return False
        log(f"local dataset {head[:8]}: {len(changed)} workbook(s) changed since {s['baseline'][:8]}")
    if dry:
        log(f"dry run: would start the rebuild for local dataset {head[:8]}")
        return False
    prev = {g: v for g, v in s.get("groups", {}).items() if v.get("status") in ("done", "unchanged")}
    s.update({"target": head, "target_files": files, "stage": "preflight", "started": f"{now():%Y-%m-%d %H:%M:%S}",
              "groups": {}, "preflight": {}, "changed": changed, "prev_groups": prev})
    save(s)
    log(f"rebuild started for local dataset {head[:8]}")
    return True


def st_preflight(s: dict, dry: bool) -> bool:
    if dry:
        log("dry run: would run the no-convert pre-flight")
        return False
    name = f"pre-{sha8(s)}"
    out = WORK / "runs" / name
    if not (out / "results.json").exists():
        code = sh([PY, "-m", "gsheets", "pipeline", "run", "--no-convert", "--name", name],
                  rundir(s) / "preflight.log")
        if not (out / "results.json").exists():
            log(f"pre-flight failed (exit {code}); see {rundir(s) / 'preflight.log'}; will retry")
            return False
    res = (jload(out / "results.json", {}) or {}).get("items", {})
    reused = [{"key": k, "from": r["dt_reused"]} for k, r in sorted(res.items()) if r.get("dt_reused")]
    still = sorted(k for k, r in res.items() if r.get("status") == "needs-agent")
    failed = {k: r.get("reasons") for k, r in res.items() if r.get("status") == "failed"}
    s["preflight"] = {"run": name, "files": len(res), "dt_reused": reused, "dt_needs_agent": still,
                      "failed": failed}
    log(f"pre-flight: {len(res)} file(s); Data Table rewrites reused {len(reused)}, still need an agent "
        f"{len(still)}; fix/scan failures {len(failed)}")
    its = items()
    s["groups"] = plan_groups(its)
    carried = carry_unchanged(s, its)
    if carried:
        log(f"{carried} group(s) unchanged since {s['baseline'][:8]}: their published Sheets stay, not rebuilt")
    s["stage"] = "convert"
    save(s)
    return True


def st_convert(s: dict, dry: bool) -> bool:
    groups = s["groups"]
    todo = [g for g, v in groups.items() if v["status"] in ("pending", "running")]
    # Groups with a Data Table file still waiting for its rewrite go last, so the agent work can finish meanwhile.
    waiting = set(s.get("preflight", {}).get("dt_needs_agent", []))
    its = items()
    todo.sort(key=lambda g: any(k in waiting for k in [g] + list(its.get(g, {}).get("inputs", []))))
    if dry:
        log(f"dry run: {len(todo)} of {len(groups)} golden group(s) left to convert and publish")
        return False
    for i, g in enumerate(todo):
        v = groups[g]
        v["attempt"] = v.get("attempt", 0) + 1
        if v["attempt"] > 3:
            v["status"] = "gave up"
            save(s)
            continue
        name = f"hf-{sha8(s)}-{list(groups).index(g):03d}-a{v['attempt']}"
        v.update({"status": "running", "run": name, "pid": os.getpid()})
        save(s)
        args = [PY, "-m", "gsheets", "pipeline", "run", "--category", v["cat"]]
        for tid in v["ids"]:
            args += ["--id", tid]
        args += ["--publish", C.folder, "--name", name]
        log(f"convert {len(todo) - i} left: {g} ({len(v['ids'])} task(s)) -> run {name}")
        code = sh(args, rundir(s) / "convert.log")
        r = jload(WORK / "runs" / name / "results.json", None)
        if r is None:
            log(f"  run {name} wrote no results (exit {code}); retried next tick")
            v["status"] = "pending"
            save(s)
            return False
        counts = {}
        for x in r.get("items", {}).values():
            counts[x.get("status")] = counts.get(x.get("status"), 0) + 1
        v.update({"status": "done", "counts": counts, "exit": code})
        save(s)
        log(f"  {g}: " + ", ".join(f"{k} {n}" for k, n in sorted(counts.items(), key=str)))
        # Circuit breaker: three groups in a row with no file passing and a convert/tool error is a systemic fault
        # (missing file, login, quota): put them back and stop instead of failing every group.
        reasons = " ".join(" ".join(x.get("reasons", [])) for x in r.get("items", {}).values())
        systemic = not counts.get("passed") and ("convert produced no record" in reasons or "convert:" in reasons
                                                 or "Traceback" in reasons)
        streak = s.setdefault("fail_streak", [])
        if systemic:
            streak.append(g)
        else:
            streak.clear()
        if len(streak) >= 3:
            for x in streak:
                groups[x]["status"] = "pending"
            log(f"  STOPPED: {len(streak)} groups in a row failed completely ({reasons[:200]}); put back to "
                f"pending, next tick retries")
            s["fail_streak"] = []
            save(s)
            return False
        save(s)
    s["stage"] = "retire"
    save(s)
    return True


def drive():
    os.environ.setdefault("httplib2_decode_limit_ratio", "1000")
    from gsheets.drive import drive_service
    return drive_service("main")


def to_retire(drv, its: dict) -> list[dict]:
    """Sheets under the folder's category trees whose path is no file of the dataset."""
    from gsheets.drive import subfolders, walk
    from .publish import drive_rel
    want = {drive_rel(k) for k in its}
    top = subfolders(drv, C.folder)
    out = []
    for cat in ORDER:
        name = DRIVE_NAME[cat]
        if name not in top:
            continue
        for rel, fid in sorted(walk(drv, top[name]).items()):
            path = f"{name}/{rel}"
            if path not in want:
                out.append({"id": fid, "path": path})
    return out


def st_retire(s: dict, dry: bool) -> bool:
    drv = drive()
    gone = to_retire(drv, items())
    if dry:
        log(f"dry run: {len(gone)} Sheet(s) to retire")
        for g in gone:
            print("   retire", g["path"])
        return False
    from gsheets.convert.google import retry
    from .publish import Publisher
    pub = Publisher(drv, C.folder, f"hf-{sha8(s)}")
    rec = rundir(s) / "retired.jsonl"
    for g in gone:
        meta = retry(lambda: drv.files().get(fileId=g["id"], fields="id,name,parents",
                                             supportsAllDrives=True).execute())
        new = f"{meta['name']} [removed hf-{sha8(s)}]"
        pub._move(g["id"], pub.replaced_folder(), new)
        with rec.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps({"id": g["id"], "path": g["path"], "old_name": meta["name"],
                                 "old_parents": meta.get("parents", []), "new_name": new,
                                 "at": f"{now():%Y-%m-%d %H:%M:%S}"}, ensure_ascii=False) + "\n")
    s["retired"] = len(gone)
    s["stage"] = "links"
    save(s)
    log(f"retired {len(gone)} Sheet(s) of dropped files -> replaced_{now():%Y-%m-%d}/ (record {rec})")
    return True


def latest_results(s: dict) -> dict:
    """{key: result} from the last run of every group of this rebuild."""
    out = {}
    for g in s.get("groups", {}).values():
        r = jload(WORK / "runs" / g.get("run", "-") / "results.json", {}) or {}
        out.update(r.get("items", {}))
    return out


def mark_stale(out: Path, res: dict, its: dict) -> list[str]:
    """In an exported bundle, mark the roles of tasks whose Sheet was not rebuilt (passed) from this revision as
    excel_changed_after_conversion, and update the bundle's manifest.json sha256s. Returns "cat/id:roles"."""
    ds = {}
    for k, e in its.items():
        for tid in e["ids"]:
            ds.setdefault((e["cat"], str(tid)), {})[e["kind"]] = k
    stale_tasks = []
    man = jload(out / "manifest.json", None)
    for cat in ORDER:
        p = out / cat / "google_sheets.json"
        if not p.exists():
            continue
        entries = jload(p, [])
        for e in entries:
            roles = ds.get((cat, str(e["id"])), {})
            stale = sorted(role for role, k in roles.items() if (res.get(k) or {}).get("status") != "passed")
            if stale:
                e["excel_changed_after_conversion"] = sorted(set(e.get("excel_changed_after_conversion", []))
                                                             | set(stale))
                stale_tasks.append(f"{cat}/{e['id']}:{'/'.join(stale)}")
        p.write_text(json.dumps(entries, indent=1, ensure_ascii=False) + "\n", encoding="utf-8", newline="\n")
        if man is not None:
            man.setdefault("files", {})[f"{cat}/google_sheets.json"] = hashlib.sha256(p.read_bytes()).hexdigest()
    if man is not None:
        (out / "manifest.json").write_text(json.dumps(man, indent=1, ensure_ascii=False), encoding="utf-8",
                                           newline="\n")
    return stale_tasks


def st_links(s: dict, dry: bool) -> bool:
    if dry:
        log("dry run: would export the link files")
        return False
    out = C.links_root / f"hf_google_sheets_links_{now():%Y-%m-%d}_{sha8(s)}"
    code = sh([PY, "-m", "gsheets", "manifest", "export-links", "--folder", C.folder, "--out", out],
              rundir(s) / "links.log")
    if code != 0:
        log(f"export-links failed (exit {code}); see {rundir(s) / 'links.log'}; will retry")
        return False
    stale_tasks = mark_stale(out, latest_results(s), items())
    s.update({"links": str(out), "links_stale": stale_tasks, "stage": "done"})
    save(s)
    log(f"links exported to {out} ({len(stale_tasks)} task(s) keep an older Sheet)")
    return True


def st_done(s: dict, dry: bool) -> bool:
    if dry:
        return False
    res = latest_results(s)
    counts = {}
    for r in res.values():
        counts[r.get("status")] = counts.get(r.get("status"), 0) + 1
    rd = rundir(s)
    md = [f"# Sheets rebuild for local dataset {sha8(s)}", "",
          f"- Dataset fingerprint: `{s['target']}`",
          f"- Started {s.get('started')}, finished {now():%Y-%m-%d %H:%M}",
          f"- Code: {ROOT} (`{git_head()}`)",
          "- Files: " + ", ".join(f"{k} {n}" for k, n in sorted(counts.items(), key=str)),
          "- Groups carried over unchanged from the previous rebuild (not reconverted): "
          f"{sum(1 for v in s.get('groups', {}).values() if v['status'] == 'unchanged')}",
          f"- Retired (dropped from the dataset): {s.get('retired', 0)}, record `{rd / 'retired.jsonl'}`",
          f"- Link files for the dataset's author: `{s.get('links')}`", ""]
    pf = s.get("preflight", {})
    md += [f"Pre-flight: Data Table rewrites reused {len(pf.get('dt_reused', []))}, "
           f"still needing an agent {len(pf.get('dt_needs_agent', []))}.", ""]
    bad = {k: r for k, r in res.items() if r.get("status") != "passed"}
    if bad:
        md += ["## Files not rebuilt (their earlier Sheet stays in place)", "", "| File | Status | Reason |",
               "|---|---|---|"]
        for k, r in sorted(bad.items()):
            md.append(f"| {k} | {r.get('status')} | {'; '.join(r.get('reasons', []))[:300].replace('|', '/')} |")
        md.append("")
    gave_up = [g for g, v in s.get("groups", {}).items() if v["status"] == "gave up"]
    if gave_up:
        md += ["## Groups that crashed three times", ""] + [f"- {g}" for g in gave_up] + [""]
    (rd / "report.md").write_text("\n".join(md), encoding="utf-8")
    with (C.state_dir / "STATUS.md").open("a", encoding="utf-8") as fh:
        fh.write(f"- {now():%Y-%m-%d %H:%M} local dataset {sha8(s)}: "
                 + ", ".join(f"{k} {n}" for k, n in sorted(counts.items(), key=str))
                 + f"; retired {s.get('retired', 0)} -> {rd / 'report.md'}\n")
    s.setdefault("history", []).append({"target": s["target"], "finished": f"{now():%Y-%m-%d %H:%M:%S}",
                                        "counts": counts, "retired": s.get("retired", 0),
                                        "report": str(rd / "report.md")})
    s.update({"baseline": s["target"], "baseline_files": s.pop("target_files"), "stage": "idle"})
    save(s)
    log(f"rebuild done for local dataset {sha8(s)}: {counts}; report {rd / 'report.md'}")
    return False


STAGES = {"idle": st_idle, "preflight": st_preflight, "convert": st_convert,
          "retire": st_retire, "links": st_links, "done": st_done}


def google_ok() -> bool:
    try:
        import google.auth.transport.requests as gr
        from gsheets.auth import credentials
        c = credentials("main")
        c.refresh(gr.Request())
        return True
    except Exception as e:  # noqa: BLE001
        log(f"Google login problem ({type(e).__name__}: {str(e)[:150]}): run `python -m gsheets login` in {ROOT}")
        return False


def undo_retire(tag: str) -> None:
    rows = [json.loads(x) for x in (C.runs / tag / "retired.jsonl").read_text(encoding="utf-8").splitlines()
            if x.strip()]
    drv = drive()
    from gsheets.convert.google import retry
    for r in rows:
        meta = retry(lambda: drv.files().get(fileId=r["id"], fields="parents", supportsAllDrives=True).execute())
        retry(lambda: drv.files().update(fileId=r["id"], body={"name": r["old_name"]},
                                         addParents=",".join(r["old_parents"]),
                                         removeParents=",".join(meta.get("parents", [])),
                                         supportsAllDrives=True, fields="id").execute())
        log(f"restored {r['path']}")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="gsheets pipeline sync", description=__doc__.split("\n\n")[0],
                                 formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__.split("\n\n", 1)[1])
    ap.add_argument("--folder", help="the shared Drive folder (one subfolder per category); needed except --status")
    ap.add_argument("--state-dir", type=Path, default=C.state_dir)
    ap.add_argument("--links-root", type=Path, default=C.links_root, help="where the link bundles are written")
    ap.add_argument("--quiet-min", type=int, default=C.quiet_min)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--status", action="store_true")
    ap.add_argument("--undo-retire", metavar="SHA8")
    ap.add_argument("--until", choices=list(STAGES), help="stop when this stage is reached (manual runs)")
    a = ap.parse_args(argv)
    C.folder, C.state_dir, C.links_root = a.folder or "", a.state_dir, a.links_root
    C.quiet_min = a.quiet_min
    os.chdir(ROOT)  # gsheets.auth finds .secrets/ in the repo
    if a.status:
        s = state()
        g = s.get("groups", {})
        print(json.dumps({k: v for k, v in s.items() if k not in
                          ("groups", "history", "preflight", "prev_groups", "target_files", "baseline_files")},
                         indent=1))
        print("groups:", {st: sum(1 for v in g.values() if v["status"] == st) for st in {v["status"] for v in g.values()}})
        return 0
    if not a.folder:
        ap.error("--folder is required")
    if a.undo_retire:
        with Lock():
            undo_retire(a.undo_retire)
        return 0
    if a.dry_run:
        s = state()
        log(f"dry run at stage {s['stage']} (baseline {str(s.get('baseline'))[:8]}, target {sha8(s) or '-'})")
        STAGES[s["stage"]](s, True)
        if s["stage"] != "retire":
            st_retire(s, True)  # always show what would be retired against the local dataset
        return 0
    with Lock():
        s = state()
        if s["stage"] != "idle" and local_snapshot()[0] != s["target"]:
            log("local dataset changed during the rebuild; starting from the current extracted files")
            s["stage"] = "idle"
            save(s)
        if s["stage"] in ONLINE and not google_ok():
            return 3
        while s["stage"] != a.until and STAGES[s["stage"]](s, False):
            s = state()
            if s["stage"] == a.until:
                log(f"stopped at stage {a.until} (--until)")
                return 0
            if s["stage"] in ONLINE and not google_ok():
                return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())
