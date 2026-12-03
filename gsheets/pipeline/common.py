"""Paths and small helpers shared by the pipeline steps."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import subprocess
import sys
from pathlib import Path

from gsheets.manifest import DATA_ROOT

ROOT = Path(__file__).resolve().parents[2]
WORK = Path(os.environ.get("SSB_WORK_DIR") or ROOT / "convert_out" / "pipeline")
FIXES = Path(__file__).resolve().parent / "fixes"
PY = sys.executable

CATEGORIES = ("Debugging", "Financial_Model", "Template")
# Drive folder name per category, as in the shared converted dataset
DRIVE_NAME = {"Debugging": "Debugging", "Financial_Model": "Financial Modeling", "Template": "Template"}

# Sheets-vs-engine difference kinds that are not counted as mismatches
SOFT_KINDS = {"blank_vs_zero", "error_code", "float_noise", "volatile", "circular_source"}
VOLATILE_RE = re.compile(r"\b(?:_xlfn\.)?(?:RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|WEBSERVICE|XL_WEBSERVICE)\s*\(", re.I)
FLOAT_NOISE = 1e-7

FAIL, HELD, AGENT, PASS = "failed", "held", "needs-agent", "passed"


def now() -> dt.datetime:
    return dt.datetime.now()


def stamp() -> str:
    return f"{now():%Y%m%d-%H%M%S}"


def log(*a) -> None:
    print(f"[{now():%H:%M:%S}]", *a, flush=True)


def jload(p, default=None):
    p = Path(p)
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default


def jsave(p, obj) -> None:
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(json.dumps(obj, indent=1, sort_keys=True, default=str, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, p)


def run(cmd, logfile, cwd=ROOT, timeout=None) -> int:
    """Run cmd (a list), stdout+stderr appended to logfile; return the exit code."""
    logfile = Path(logfile)
    logfile.parent.mkdir(parents=True, exist_ok=True)
    log("run:", " ".join(f'"{c}"' if " " in str(c) else str(c) for c in cmd[:6]), "..." if len(cmd) > 6 else "",
        "->", logfile.name)
    env = dict(os.environ, PYTHONUNBUFFERED="1", PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    with open(logfile, "a", encoding="utf-8") as fh:
        fh.write(f"\n=== {now():%Y-%m-%d %H:%M:%S} {[str(c) for c in cmd]}\n")
        fh.flush()
        try:
            return subprocess.run([str(c) for c in cmd], cwd=str(cwd), stdout=fh, stderr=subprocess.STDOUT,
                                  env=env, timeout=timeout).returncode
        except subprocess.TimeoutExpired:
            fh.write("TIMEOUT\n")
            return -9


def slug(key: str) -> str:
    """A folder name for a dataset file key that stays unique (Debugging models share file names). Kept short
    ("Debugging__M7__CF__<name>"): the file's name repeats inside the folder, and Excel cannot save a path longer
    than 259 characters."""
    parts = [p for p in Path(key).with_suffix("").parts if p != "spreadsheet"]
    parts = ["CF" if p == "Corrupted Files" else re.sub(r"^Excel Debugging Model #", "M", p) for p in parts]
    return "__".join(parts).replace(" ", "_").replace("#", "")
