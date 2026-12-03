"""Data Table step. A workbook with Excel Data Tables ({=TABLE()}) is converted from a rewritten copy whose table
results are ordinary LET formulas (gsheets/dt_rewrite). This step:

- finds the work folder <work>/dt/<file slug>/<stem>/ for the file;
- if it holds a passing check (check.json "pass": true, rewritten.xlsx, rewrite.json) made from this very file
  (same sha256 as original.xlsx), returns rewritten.xlsx to convert;
- otherwise prepares the folder (prepare + perturb) and tries the recorded rewrites (below) in it: the file's own,
  then those of other files of the same model (Debugging inputs share their golden's tables). The first whose check
  passes is used, with no agent;
- if none passes, reports the file as needs-agent with the work folder for its rewrite.json. The next run
  picks up the rewrite once its gsheets.dt_rewrite.check result passes.

Recorded rewrites: fixes/datatables/<file slug>.json, the rewrite.json of the file's last passing check. A passing
check writes its rewrite there, so a new or changed rewrite shows in git and the next checkout or upload of the
dataset reuses it (an engine save changes a workbook's bytes, the layout of its tables usually not).
"""

from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

from .common import FIXES, PY, jload, run, slug

STORE = FIXES / "datatables"
TRIES = 3  # recorded rewrites tried per file (each check recalculates the model several times)


def _sha(p: Path) -> str:
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def _content(p: Path) -> str:
    """sha256 of the workbook without what an engine save changes every time: docProps (save time), the
    calcChain (cell order) and the head of workbook.xml (Excel build, save folder, documentId, window position;
    from <sheets> on it is kept: sheets, defined names, calcPr). The fix step recalculates files with fix rows in
    the engine, so their bytes differ from run to run while every cell is the same."""
    import zipfile
    h = hashlib.sha256()
    with zipfile.ZipFile(p) as z:
        for n in sorted(z.namelist()):
            if n.startswith("docProps/") or n == "xl/calcChain.xml":
                continue
            data = z.read(n)
            if n == "xl/workbook.xml":
                i = data.find(b"<sheets>")
                data = data[i:] if i >= 0 else data
            h.update(n.encode() + b"\0" + data + b"\0")
    return h.hexdigest()


def same_file(a: Path, b: Path) -> bool:
    if _sha(a) == _sha(b):
        return True
    try:
        return _content(a) == _content(b)
    except Exception:  # noqa: BLE001
        return False


def ready(workdir: Path, src: Path) -> Path | None:
    c = jload(workdir / "check.json", {})
    rw, orig = workdir / "rewritten.xlsx", workdir / "original.xlsx"
    if c.get("pass") and rw.exists() and (workdir / "rewrite.json").exists() and orig.exists() and same_file(orig, src):
        return rw
    return None


def recorded(key: str) -> Path:
    return STORE / f"{slug(key)}.json"


def candidates(key: str) -> list[Path]:
    """The recorded rewrites to try for a file: its own, then other files of the same model (the slug's first two
    parts, e.g. Debugging__M2, Financial_Model__08_Project_Seafood_Model), each distinct content once."""
    own = recorded(key)
    model = "__".join(slug(key).split("__")[:2]) + "__"
    others = sorted(p for p in STORE.glob("*.json") if p != own and (p.stem + "__").startswith(model))
    out, seen = [], set()
    for p in ([own] if own.exists() else []) + others:
        digest = _sha(p)
        if digest not in seen:
            seen.add(digest)
            out.append(p)
    return out[:TRIES]


def record(key: str, workdir: Path) -> None:
    """Keep the passing rewrite of `workdir` as the file's recorded rewrite (only when it differs)."""
    src, dst = workdir / "rewrite.json", recorded(key)
    if src.exists() and not (dst.exists() and dst.read_bytes() == src.read_bytes()):
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)


def reuse(key: str, wd: Path, fixed: Path, logs: Path) -> tuple[Path, Path] | None:
    """Try the recorded rewrites in a prepared work folder that has none of its own: (rewritten.xlsx, the recorded
    file used) for the first whose check passes, else None (the folder is left without a rewrite)."""
    if (wd / "rewrite.json").exists():  # an agent's rewrite in progress: not overwritten
        return None
    for cand in candidates(key):
        shutil.copy2(cand, wd / "rewrite.json")
        run([PY, "-m", "gsheets.dt_rewrite.check", wd], logs / "dt_check.log", timeout=1800)
        rw = ready(wd, fixed)
        if rw:
            return rw, cand
    (wd / "rewrite.json").unlink(missing_ok=True)
    (wd / "check.json").unlink(missing_ok=True)
    return None


def table_step(key: str, fixed: Path, dt_root: Path, logs: Path) -> dict:
    """{"tables": n} plus either {"convert": path} or {"agent": workdir} or {"error": ...}."""
    from gsheets.convert.datatables import data_tables
    try:
        tables = data_tables(fixed)
    except Exception as e:  # noqa: BLE001
        return {"tables": None, "error": f"Data Table scan failed: {e}"}
    if not tables:
        return {"tables": 0, "convert": fixed}
    parent = dt_root / slug(key)
    wd = parent / fixed.stem
    rw = ready(wd, fixed)
    if rw:
        record(key, wd)
        return {"tables": len(tables), "convert": rw, "workdir": str(wd)}
    if wd.exists() and (wd / "original.xlsx").exists() and not same_file(wd / "original.xlsx", fixed):
        # prepared for an older version of the file: kept (its rewrite is often a good start for the new one)
        import time
        old = dt_root / "_superseded" / time.strftime("%Y%m%d-%H%M%S") / slug(key) / wd.name
        old.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(wd), str(old))
    if not (wd / "brief.json").exists():
        run([PY, "-m", "gsheets.dt_rewrite.prepare", "--out", parent, fixed], logs / "dt_prepare.log")
        run([PY, "-m", "gsheets.dt_rewrite.perturb", wd], logs / "dt_perturb.log")
    if not (wd / "brief.json").exists():
        return {"tables": len(tables), "error": "Data Table prepare failed (see logs/dt_prepare.log)"}
    got = reuse(key, wd, fixed, logs)
    if got:
        record(key, wd)
        return {"tables": len(tables), "convert": got[0], "workdir": str(wd), "reused": got[1].name}
    return {"tables": len(tables), "agent": str(wd)}
