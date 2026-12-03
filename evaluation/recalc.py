"""Recalculate spreadsheets on disposable copies, never touching originals.

The comparison only ever *reads* files; recalc happens on copies. To keep the
golden vs. output comparison fair, the eval recalcs the golden + corrupted
inputs with the SAME engine as the AI outputs (see run.sh), so any engine quirk
cancels on both sides.

Work-dir choice:
  - Excel engine -> a folder inside Excel's own sandbox container
    (~/Library/Containers/com.microsoft.Excel/Data/ssb_recalc). Excel can read
    its own container with NO macOS permission prompt.
  - LibreOffice -> ~/.cache/ssb_recalc (override with SSB_RECALC_DIR).

Engines:
  libreoffice  socket-free `soffice --convert-to` with forced recalc-on-load
  excel        the real Excel app via xlwings (macOS/Windows, Excel required)
  both         recalc with each (callers compare them)
"""

import argparse
import json
import sys
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from collections import defaultdict


def _env_flag(name: str) -> bool:
    return os.environ.get(name, "").lower() in {"1", "true", "yes"}


# Files per docker recalc batch. Each batch is a SEPARATE container with a fresh
# LibreOffice, so one huge/broken workbook can't OOM the session and leave later
# files uncached. Override with SSB_RECALC_CHUNK.
_RECALC_CHUNK = int(os.environ.get("SSB_RECALC_CHUNK", "12"))

# Per-invocation timeouts (seconds). Heavy financial models can hang LibreOffice
# indefinitely; bounding these keeps a single bad workbook from stalling the whole
# eval for ~20 min apiece. Override with SSB_RECALC_TIMEOUT / SSB_HOST_TIMEOUT.
_DOCKER_TIMEOUT = int(os.environ.get("SSB_RECALC_TIMEOUT", "1200"))
_HOST_TIMEOUT = int(os.environ.get("SSB_HOST_TIMEOUT", "900"))
_EXCEL_APPLEEVENT_TIMEOUT = int(os.environ.get("SSB_EXCEL_APPLEEVENT_TIMEOUT", "1800"))
_EXCEL_REPAIR_DIALOGS = _env_flag("SSB_EXCEL_REPAIR_DIALOGS")
_EXCEL_REPAIR_DIALOG_TIMEOUT = int(os.environ.get("SSB_EXCEL_REPAIR_DIALOG_TIMEOUT", "120"))
_RECALC_RESUME = _env_flag("SSB_RECALC_RESUME")

ITERATE_COUNT = 1000  # match the financial models' own calcPr; plenty for convergence
# Tight convergence threshold for the EXCEL recalc only — set on the Excel app
# (see _set_excel_iteration), matching open_spreadsheet.py's LibreOffice
# IterationEpsilon (0.0000001). NOTE: do NOT write this into the file's calcPr as
# iterateDelta — Excel ignores the file value anyway, and LibreOffice's recalc of
# the AI OUTPUT (but not the golden) converges to a different fixed point when the
# file carries an iterateDelta, which breaks golden/output symmetry and turns
# correct cells into spurious failures.
ITERATE_DELTA = "0.0000001"


_CACHED_V_RE = re.compile(r"(<c\b[^>]*>)(<f\b[^>]*>[^<]*</f>|<f\b[^>]*/>)<v>[^<]*</v>")
_STRIP_CACHE = os.environ.get("SSB_KEEP_CACHED_VALUES") != "1"


def _strip_cached_values(path):
    """Drop the cached <v> of every formula cell so the recalc starts from the
    same state an agent output (openpyxl writes no cached values) starts from.
    Iterative models converge to a different fixed point from Excel's cached
    values than from empty cells, so goldens and inputs must be stripped too or
    a correct output never matches. SSB_KEEP_CACHED_VALUES=1 disables this."""
    tmp = path + ".strip"
    n = 0
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                txt = data.decode("utf-8")
                txt, k = _CACHED_V_RE.subn(r"\1\2", txt)
                n += k
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, path)
    return n


def _ensure_iterative(path, count=ITERATE_COUNT):
    """Force iterative calculation ON for an xlsx by patching its calcPr.

    Circular models (LBO debt schedules etc.) only compute correctly with
    iteration enabled. We patch the copy's xl/workbook.xml surgically (nothing
    else in the file is touched) so EVERY recalc engine iterates, regardless of
    whether the file already carried the flag. We deliberately do NOT set
    iterateDelta here (see ITERATE_DELTA note above).
    """
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            if "xl/workbook.xml" not in names:
                return
            infos = z.infolist()
            contents = {i.filename: z.read(i.filename) for i in infos}
    except Exception:
        return
    data = contents["xl/workbook.xml"].decode("utf-8")

    m = re.search(r"<calcPr\b([^>]*?)/>", data)
    if m:
        attrs = m.group(1)
        if "iterate=" in attrs:
            attrs = re.sub(r'iterate="[^"]*"', 'iterate="1"', attrs)
        else:
            attrs += ' iterate="1"'
        if "iterateCount=" not in attrs:
            attrs += f' iterateCount="{count}"'
        new = data[:m.start()] + f"<calcPr{attrs}/>" + data[m.end():]
    elif "<calcPr" not in data:
        new = data.replace("</workbook>", f'<calcPr calcId="0" iterate="1" iterateCount="{count}"/></workbook>', 1)
    else:
        return  # non-self-closing calcPr (rare) — leave as-is

    if new == data:
        return
    contents["xl/workbook.xml"] = new.encode("utf-8")
    tmp = path + ".itp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i in infos:
            z.writestr(i, contents[i.filename])
    os.replace(tmp, path)


_NAME_TOKEN_RE = re.compile(r"[A-Za-z_\\][A-Za-z0-9_.\\]*")
_DEFINED_NAME_RE = re.compile(r"<definedName\b[^>]*>.*?</definedName>", re.S)
_PRUNE_NAMES_ABOVE = int(os.environ.get("SSB_PRUNE_NAMES_ABOVE", "1000"))


def _prune_unused_defined_names(path):
    """Drop defined names that nothing in the workbook references.

    Some models carry a junk name list (the IR model: 101,317 names, ~1,700
    used). LibreOffice copes with that in the golden (7 s) but not in an
    openpyxl re-saved output, where the shared formulas have been expanded into
    individual ones: name resolution then makes the load take >15 min per file.
    Pruning names that occur nowhere (as an identifier token in any sheet/chart/
    table part or in another name's definition) cannot change a computed value,
    and is applied to every copy (golden, input, output) alike. Only workbooks
    with more than SSB_PRUNE_NAMES_ABOVE names are touched. We also drop
    fullCalcOnLoad/forceFullCalc: the recalc calculates explicitly anyway, and
    the flags multiply the load cost on such files.
    """
    try:
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            contents = {i.filename: z.read(i.filename) for i in infos}
    except Exception:
        return
    wb = contents.get("xl/workbook.xml", b"").decode("utf-8", "ignore")
    names = _DEFINED_NAME_RE.findall(wb)
    new = re.sub(r'\s(fullCalcOnLoad|forceFullCalc)="[^"]*"', "", wb)
    if len(names) > _PRUNE_NAMES_ABOVE:
        corpus = [contents[n].decode("utf-8", "ignore") for n in contents
                  if n.startswith("xl/") and n != "xl/workbook.xml"]
        corpus.append(" ".join(re.sub(r"<[^>]+>", " ", x) for x in names))  # refersTo texts
        tokens = {t.lower() for t in _NAME_TOKEN_RE.findall(" ".join(corpus))}

        def keep(m):
            nm = re.search(r'name="([^"]+)"', m.group(0))
            return m.group(0) if nm and nm.group(1).lower() in tokens else ""
        new = _DEFINED_NAME_RE.sub(keep, new)
        print(f"[recalc] {os.path.basename(path)}: pruned {len(names) - new.count('<definedName ')} of "
              f"{len(names)} unreferenced defined names", file=sys.stderr)
    if new == wb:
        return
    contents["xl/workbook.xml"] = new.encode("utf-8")
    tmp = path + ".pnp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i in infos:
            z.writestr(i, contents[i.filename])
    os.replace(tmp, path)


_HOME = os.path.expanduser("~")
EXCEL_CONTAINER = os.path.join(_HOME, "Library", "Containers", "com.microsoft.Excel", "Data")
_CACHE_DIR = os.path.expanduser(os.environ.get("SSB_RECALC_DIR", "~/.cache/ssb_recalc"))

_RECALC_PROFILE = None  # cached forced-recalc LibreOffice profile dir

DOCKER_IMAGE = os.environ.get("SSB_RECALC_IMAGE", "spreadsheetbench-v2")
# Set (to 1) inside the spreadsheetbench-v2 image itself (its Dockerfile does), e.g. in a Harbor verifier: the same
# per-chunk UNO snippet runs as a local process instead of in a nested `docker run`, which is not available there.
_IN_IMAGE = os.environ.get("SSB_RECALC_IN_IMAGE") == "1"
# Inside the image: how many chunks recalc at once, each its own LibreOffice (own UNO port and profile).
_PARALLEL = max(1, int(os.environ.get("SSB_RECALC_PARALLEL", "1")))
# The host LibreOffice is never used unless explicitly allowed: silently falling
# back to it mixes engines/versions between the two sides of the comparison.
_ALLOW_HOST_LO = os.environ.get("SSB_ALLOW_HOST_LO") == "1"
REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

_REGMOD_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def _base(engine: str) -> str:
    # Excel is sandboxed: files inside its own container need no permission grant.
    if engine in ("excel", "both") and os.path.isdir(EXCEL_CONTAINER):
        return os.path.join(EXCEL_CONTAINER, "ssb_recalc")
    return _CACHE_DIR


def workdir(engine: str, sub: str, clear: bool = True) -> str:
    """Return (creating) a recalc work dir <base>/<sub>, cleared by default."""
    d = os.path.join(_base(engine), sub)
    if clear and not _RECALC_RESUME and os.path.isdir(d):
        shutil.rmtree(d)
    os.makedirs(d, exist_ok=True)
    return d


def find_soffice() -> str:
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "soffice",
    ]
    for c in candidates:
        if c and (os.path.isfile(c) or shutil.which(c)):
            return c
    raise RuntimeError(
        "Cannot find LibreOffice. Install it:\n"
        "  - macOS: brew install --cask libreoffice\n"
        "  - Linux: sudo apt install libreoffice"
    )


def _recalc_profile() -> str:
    """A LibreOffice user profile that forces recalculate-on-load."""
    global _RECALC_PROFILE
    if _RECALC_PROFILE and os.path.isdir(_RECALC_PROFILE):
        return _RECALC_PROFILE
    prof = tempfile.mkdtemp(prefix="lo_recalc_profile_")
    user_dir = os.path.join(prof, "user")
    os.makedirs(user_dir, exist_ok=True)
    with open(os.path.join(user_dir, "registrymodifications.xcu"), "w") as f:
        f.write(_REGMOD_XCU)
    _RECALC_PROFILE = prof
    return prof


def _docker_available() -> bool:
    if _IN_IMAGE:
        return True
    if not shutil.which("docker"):
        return False
    try:
        r = subprocess.run(["docker", "image", "inspect", DOCKER_IMAGE],
                           capture_output=True, timeout=30)
        return r.returncode == 0
    except Exception:
        return False


def _docker_recalc_paths(root, eval_dir, host_files):
    """One docker run that recalcs exactly ``host_files`` (a small batch).
    Returns the subset of host_files that FAILED (empty list = full success).
    Passes explicit container paths (not a glob) so the batch is bounded and
    reproducible — paths with spaces / '#' survive via JSON.

    batch_open_files catches per-file exceptions, prints ``Error [<path>]: ...``
    and keeps going (so the container usually exits 0 even when LibreOffice
    crashed mid-batch and every later file got "bridge already disposed").
    Failure detection must therefore parse those Error lines, not exit codes, and a file
    the batch never reached (LibreOffice did not start, the batch died) prints nothing at
    all: a recalculated file is moved over its original, so one whose inode is unchanged
    was not recalculated."""
    inodes = {f: os.stat(f).st_ino for f in host_files}
    failed = _recalc_batch(root, eval_dir, host_files)
    unreached = [f for f in host_files if f not in failed and os.stat(f).st_ino == inodes[f]]
    if unreached:
        print(f"[recalc] {len(unreached)} file(s) never recalculated in batch: "
              f"{[os.path.basename(f) for f in unreached]}", file=sys.stderr)
    return failed + unreached


def _recalc_batch(root, eval_dir, host_files):
    if _IN_IMAGE:
        cpaths = [os.path.abspath(f) for f in host_files]
    else:
        cpaths = ["/work/" + os.path.relpath(f, root).replace(os.sep, "/") for f in host_files]
    by_cpath = dict(zip(cpaths, host_files))
    snippet = (
        "import sys, json; sys.path.insert(0, " + repr(eval_dir if _IN_IMAGE else "/eval") + "); "
        "import open_spreadsheet as los; "
        "fs=json.loads(r'''" + json.dumps(cpaths) + "'''); "
        "los.start_libreoffice_service(); los.batch_open_files(fs); los.stop_libreoffice_service()"
    )
    if _IN_IMAGE:
        return _local_recalc_paths(snippet, cpaths, by_cpath, host_files)
    # Named container: a timeout only kills the `docker run` CLIENT, the container
    # would keep calculating (and eating CPU) forever — so kill it by name.
    name = f"ssb_recalc_{os.getpid()}_{int(time.time() * 1000)}"
    cmd = [
        "docker", "run", "--rm", "--name", name,
        "-v", f"{root}:/work",
        "-v", f"{eval_dir}:/eval:ro",
        DOCKER_IMAGE, "python3", "-c", snippet,
    ]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=_DOCKER_TIMEOUT)
    except Exception as e:
        print(f"[recalc] docker batch failed ({e})", file=sys.stderr)
        subprocess.run(["docker", "rm", "-f", name], capture_output=True, timeout=60)
        return list(host_files)
    out = (r.stdout or "") + (r.stderr or "")
    if r.returncode != 0:
        print(f"[recalc] docker batch exited {r.returncode}", file=sys.stderr)
        return list(host_files)
    _report_passes(out)
    failed = [by_cpath[c] for c in cpaths if f"Error [{c}]" in out]
    if failed:
        print(f"[recalc] {len(failed)} file(s) errored in batch: "
              f"{[os.path.basename(f) for f in failed]}", file=sys.stderr)
    return failed


def _report_passes(out):
    for line in out.splitlines():
        if line.startswith(("[recalc] PASSES ", "[recalc] DATATABLES ", "[recalc] WARN ")):
            print(line, file=sys.stderr)


_slots = None  # inside the image with SSB_RECALC_PARALLEL > 1: free (port, profile) pairs


def _local_recalc_paths(snippet, cpaths, by_cpath, host_files):
    """``_docker_recalc_paths`` inside the image: the same snippet as a local process (its own session, so a
    timeout kills the LibreOffice it started too), the same timeout and the same failure detection. With
    SSB_RECALC_PARALLEL > 1 each running chunk gets its own UNO port and LibreOffice profile."""
    env, slot = os.environ.copy(), None
    if _slots is not None:
        slot = _slots.get()
        env["SSB_UNO_PORT"], env["SSB_UNO_PROFILE"] = str(slot[0]), slot[1]
    try:
        return _run_local_snippet(snippet, cpaths, by_cpath, host_files, env)
    finally:
        if slot is not None:
            _slots.put(slot)


def _run_local_snippet(snippet, cpaths, by_cpath, host_files, env):
    proc = subprocess.Popen([sys.executable, "-c", snippet], stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, text=True, start_new_session=True, env=env)
    try:
        stdout, stderr = proc.communicate(timeout=_DOCKER_TIMEOUT)
    except subprocess.TimeoutExpired:
        os.killpg(proc.pid, 9)
        proc.communicate()
        print("[recalc] local batch timed out", file=sys.stderr)
        return list(host_files)
    out = (stdout or "") + (stderr or "")
    if proc.returncode != 0:
        print(f"[recalc] local batch exited {proc.returncode}", file=sys.stderr)
        return list(host_files)
    _report_passes(out)
    failed = [by_cpath[c] for c in cpaths if f"Error [{c}]" in out]
    if failed:
        print(f"[recalc] {len(failed)} file(s) errored in batch: "
              f"{[os.path.basename(f) for f in failed]}", file=sys.stderr)
    return failed


def _docker_lo_recalc(files, chunk_size=None):
    """Run the proven UNO recalc (open_spreadsheet: calculateAll + iteration)
    inside the spreadsheetbench Docker image. Processed in SMALL CHUNKS, each a
    SEPARATE container (fresh LibreOffice), so one huge/broken workbook can't
    OOM/crash the session and silently leave later files uncached — which is what
    produced None-valued (uncached) goldens on the big OLD models. A chunk that
    fails is retried one file at a time to isolate the offending workbook."""
    files = [os.path.abspath(f) for f in files if f]
    if not files:
        return
    chunk_size = chunk_size or _RECALC_CHUNK
    root = os.path.commonpath(files) if len(files) > 1 else os.path.dirname(files[0])
    eval_dir = os.path.dirname(os.path.abspath(__file__))
    failed_files = []
    chunks = [files[i:i + chunk_size] for i in range(0, len(files), chunk_size)]
    if _IN_IMAGE and _PARALLEL > 1:
        global _slots
        import queue
        from concurrent.futures import ThreadPoolExecutor
        _slots = queue.Queue()
        for k in range(_PARALLEL):
            _slots.put((2002 + k, tempfile.mkdtemp(prefix=f"lo_profile_{k}_")))
        with ThreadPoolExecutor(_PARALLEL) as pool:
            for failed in pool.map(lambda chunk: _docker_recalc_paths(root, eval_dir, chunk), chunks):
                failed_files.extend(failed)
    else:
        for chunk in chunks:
            failed_files.extend(_docker_recalc_paths(root, eval_dir, chunk))
    # Retry failures one file at a time in a fresh container (a single bad file
    # can't take down the rest). Files that crash LibreOffice even alone (e.g.
    # the IR-Model outputs kill the UNO bridge) get the host --convert-to
    # fallback, which handles them; report anything that still won't recalc.
    still_failed = []
    for f in failed_files:
        if _docker_recalc_paths(root, eval_dir, [f]):
            still_failed.append(f)
    if still_failed and not _ALLOW_HOST_LO:
        print(f"[recalc] {len(still_failed)} file(s) failed in the container and host LibreOffice is "
              f"disabled (set SSB_ALLOW_HOST_LO=1 to mix engines): "
              f"{[os.path.basename(f) for f in still_failed]}", file=sys.stderr)
        return still_failed
    if still_failed:
        print(f"[recalc] host soffice fallback for {len(still_failed)} file(s): "
              f"{[os.path.basename(f) for f in still_failed]}", file=sys.stderr)
        print("[recalc] WARNING: these files are recalced by the HOST LibreOffice, not the "
              "container's — a different engine/version from the other side of the comparison.",
              file=sys.stderr)
        try:
            _convert_recalc_inplace(still_failed)
        except Exception as e:
            print(f"[recalc] HOST FALLBACK FAILED ({e}) — these files remain uncached: "
                  f"{[os.path.basename(f) for f in still_failed]}", file=sys.stderr)
            return still_failed
    return []


def _convert_recalc_inplace(files):
    """Fallback host recalc: socket-free `soffice --convert-to` with forced
    recalc-on-load. Iteration comes from each file's own calcPr (the models carry
    iterate=True). Grouped by directory so one soffice invocation handles each."""
    files = [os.path.abspath(f) for f in files if f]
    if not files:
        return
    soffice = find_soffice()
    profile = _recalc_profile()
    by_dir = defaultdict(list)
    for f in files:
        # A LibreOffice that crashed on this file (e.g. in the docker recalc)
        # leaves a stale .~lock.<name># behind; the host LO then aborts the
        # overwrite (impl_store Io Abort 27) while still exiting 0.
        lock = os.path.join(os.path.dirname(f), f".~lock.{os.path.basename(f)}#")
        if os.path.exists(lock):
            os.unlink(lock)
        by_dir[os.path.dirname(f)].append(f)
    # One soffice invocation PER FILE: heavy workbooks (e.g. the IR model) can
    # SIGABRT LibreOffice mid-batch, which would leave every later file in the
    # batch unconverted. Per-file runs isolate crashes; lock files are cleared
    # above so a crashed predecessor can't block the next attempt's save.
    failed = []
    for d, fs in by_dir.items():
        for f in fs:
            # Convert into a scratch dir, then move over the original: LibreOffice
            # 26.x refuses to overwrite the document it is converting
            # (SfxBaseModel::impl_store ... Class:Write, still exit 0).
            outdir = tempfile.mkdtemp(prefix="lo_convert_", dir=d)
            cmd = [
                soffice, "--headless", "--norestore", "--nofirststartwizard",
                "--nologo", "--nolockcheck",
                f"-env:UserInstallation=file://{profile}",
                "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                "--outdir", outdir, f,
            ]
            try:
                r = subprocess.run(cmd, check=True, capture_output=True, text=True, timeout=_HOST_TIMEOUT)
                out = os.path.join(outdir, os.path.basename(f))
                # impl_store failures still exit 0 — detect them from stderr / missing output.
                if "impl_store" in (r.stderr or "") or not os.path.exists(out):
                    failed.append(f)
                else:
                    os.replace(out, f)
            except Exception:
                failed.append(f)
            shutil.rmtree(outdir, ignore_errors=True)
            lock = os.path.join(d, f".~lock.{os.path.basename(f)}#")
            if os.path.exists(lock):
                os.unlink(lock)
    if failed:
        print(f"[recalc] host convert failed for {len(failed)} file(s): "
              f"{[os.path.basename(f) for f in failed]}", file=sys.stderr)
        raise RuntimeError(f"host recalc failed for {len(failed)} file(s)")


def _lo_recalc_inplace(files):
    """LibreOffice recalc. Prefer the proven UNO logic (open_spreadsheet) run in
    the Docker image (works reliably on Linux); fall back to host --convert-to
    when Docker/image is unavailable."""
    if _docker_available():
        return _docker_lo_recalc(files)
    if not _ALLOW_HOST_LO:
        raise SystemExit(
            f"[recalc] Docker image '{DOCKER_IMAGE}' not available. Build it "
            "(docker build -f SWE-agent/spreadsheet.Dockerfile -t spreadsheetbench-v2 .) — "
            "or set SSB_ALLOW_HOST_LO=1 to recalc with the HOST LibreOffice (a different "
            "engine/version; scores are then not comparable).")
    print("[recalc] WARNING: no Docker image, recalcing with the HOST LibreOffice "
          "(SSB_ALLOW_HOST_LO=1)", file=sys.stderr)
    _convert_recalc_inplace(files)  # raises on failure
    return []


def _set_excel_iteration(app, count, delta):
    """Enable iterative calc on the Excel application with a tight max-change.

    Tries Windows COM property names first (Iteration/MaxIterations/MaxChange),
    then the macOS appscript style (iteration/max_iterations/max_change). Failures
    are non-fatal — we just warn, since recalc still runs (just less precisely).
    """
    try:  # Windows COM
        app.api.Iteration = True
        app.api.MaxIterations = count
        app.api.MaxChange = delta
        return
    except Exception:
        pass
    try:  # macOS appscript
        app.api.iteration.set(True)
        app.api.max_iterations.set(count)
        app.api.max_change.set(delta)
    except Exception as e:
        print(f"[recalc] could not set Excel iteration settings ({e}); "
              "circular cells may drift from LibreOffice.", file=sys.stderr)


def _excel_calculate(app):
    """Full rebuild calculation (Ctrl+Alt+Shift+F9), with no AppleEvent timeout on macOS.

    A plain calculate only recomputes cells Excel thinks are dirty. A workbook Excel
    saved carries its calc chain, so the formula cells whose stored values were
    stripped are not dirty and stay empty (Financial_Model 20's Summary sheet),
    while an openpyxl output has no chain and is computed in full: the golden and
    the output would then be calculated differently.

    xlwings' mac backend passes timeout=-1 for open/save, but its app.calculate()
    wrapper uses appscript's default 60-second timeout. Some financial models
    legitimately need longer, so call the underlying appscript command directly.
    """
    try:  # macOS appscript
        app.api.calculate_full_rebuild(timeout=_EXCEL_APPLEEVENT_TIMEOUT)
    except AttributeError:  # Windows COM
        app.api.CalculateFullRebuild()


_EXCEL_REPAIR_CLICKER_SCRIPT = r'''
on run argv
    set stopAt to (current date) + ((item 1 of argv) as integer)
    set clickedButtons to ""
    set repairButtons to {"Yes", "Delete", "OK", "Close"}
    repeat while (current date) < stopAt
        tell application "System Events"
            if exists process "Microsoft Excel" then
                tell process "Microsoft Excel"
                    set frontmost to true
                    repeat with w in windows
                        repeat with buttonName in repairButtons
                            try
                                if exists button (buttonName as text) of w then
                                    click button (buttonName as text) of w
                                    set clickedButtons to clickedButtons & (buttonName as text) & linefeed
                                    delay 0.6
                                end if
                            end try
                        end repeat
                    end repeat
                end tell
            end if
        end tell
        delay 0.2
    end repeat
    return clickedButtons
end run
'''


def _start_excel_repair_clicker():
    """Start a short-lived macOS UI script that accepts Excel repair dialogs."""
    if sys.platform != "darwin":
        raise RuntimeError("Excel repair dialogs are only automated on macOS")
    return subprocess.Popen(
        ["osascript", "-e", _EXCEL_REPAIR_CLICKER_SCRIPT, str(_EXCEL_REPAIR_DIALOG_TIMEOUT)],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )


def _stop_excel_repair_clicker(proc):
    if proc is None:
        return
    try:
        out, err = proc.communicate(timeout=1)
    except subprocess.TimeoutExpired:
        proc.terminate()
        try:
            out, err = proc.communicate(timeout=3)
        except subprocess.TimeoutExpired:
            proc.kill()
            out, err = proc.communicate()
    if out.strip():
        clicked = [line for line in out.splitlines() if line.strip()]
        print(f"[recalc] Excel repair dialog buttons clicked: {clicked}", file=sys.stderr)
    if err.strip():
        print(f"[recalc] Excel repair dialog automation warning: {err.strip()}", file=sys.stderr)


def _open_excel_with_repair_dialogs(app, f, name):
    """Open a workbook through Excel's interactive repair prompts.

    This accepts the "try to recover as much as we can" prompt with Yes and the
    repaired-content/log prompt with Delete/OK/Close. It intentionally requires
    SSB_EXCEL_REPAIR_DIALOGS=1 because Excel may remove unreadable workbook
    content during this flow.
    """
    print(f"[recalc] Excel repair-open {name} (Yes/Delete dialogs enabled)", file=sys.stderr, flush=True)
    clicker = _start_excel_repair_clicker()
    try:
        try:
            app.visible = True
            app.display_alerts = True
            app.screen_updating = True
        except Exception:
            pass
        bk = app.books.open(f)
        time.sleep(2)
        return bk
    finally:
        _stop_excel_repair_clicker(clicker)
        try:
            app.display_alerts = False
            app.screen_updating = False
        except Exception:
            pass


def _open_excel_workbook(app, f, name):
    try:
        return app.books.open(f, update_links=False, add_to_mru=False)
    except Exception as open_error:
        if "-50" not in str(open_error):
            raise
        print(
            f"[recalc] Excel retry {name} with default open after -50",
            file=sys.stderr,
            flush=True,
        )
        try:
            return app.books.open(f)
        except Exception as default_error:
            if _EXCEL_REPAIR_DIALOGS and "-50" in str(default_error):
                return _open_excel_with_repair_dialogs(app, f, name)
            raise


def _save_excel_book(bk, path):
    """Save a workbook, falling back to Save As when repaired files reject save()."""
    try:
        bk.save()
        bk.close()
        return
    except Exception as save_error:
        if "-50" not in str(save_error):
            raise
        tmp = path + ".excel_save_as_tmp.xlsx"
        if os.path.exists(tmp):
            os.remove(tmp)
        print(
            f"[recalc] Excel retry save as {os.path.basename(tmp)} after -50",
            file=sys.stderr,
            flush=True,
        )
        bk.save(tmp)
        bk.close()
        os.replace(tmp, path)


def repair_with_excel(files):
    """Repair-open files in place with Excel and save them, without calculating."""
    files = [os.path.abspath(f) for f in files if f]
    if not files:
        return True
    try:
        import xlwings as xw
    except ImportError:
        print("[recalc] xlwings not installed - Excel repair unavailable (skipped).")
        return False
    if not _EXCEL_REPAIR_DIALOGS:
        raise RuntimeError("Set SSB_EXCEL_REPAIR_DIALOGS=1 to allow Excel to remove unreadable content")
    try:
        app = xw.App(visible=True, add_book=False)
    except Exception as e:
        print(f"[recalc] Excel unavailable ({e}) - skipped.", file=sys.stderr)
        return False
    failed = []
    try:
        for idx, f in enumerate(files, start=1):
            name = os.path.basename(f)
            print(f"[recalc] Excel repair {idx}/{len(files)}: {name}", file=sys.stderr, flush=True)
            try:
                bk = _open_excel_with_repair_dialogs(app, f, name)
                _save_excel_book(bk, f)
                open(f + ".excel_repaired", "w").close()
                print(f"[recalc] Excel repaired {name}", file=sys.stderr, flush=True)
            except Exception as e:
                failed.append(name)
                print(f"[recalc] Excel repair failed on {name}: {e}", file=sys.stderr, flush=True)
                try:
                    for b in list(app.books):
                        b.close()
                except Exception:
                    pass
    finally:
        try:
            app.quit()
        except Exception:
            pass
    if failed:
        print(f"[recalc] Excel repair skipped {len(failed)} file(s): {failed}", file=sys.stderr)
    return True


def recalc_with_excel(files):
    """Recalc each file in place with the real Excel app via xlwings. Returns the
    files Excel did not recalculate (every file if xlwings/Excel is unavailable):
    they hold no computed values, so they must not be graded."""
    files = [os.path.abspath(f) for f in files if f]
    if not files:
        return []
    try:
        import xlwings as xw
    except ImportError:
        print("[recalc] xlwings not installed — Excel recalc unavailable (skipped).")
        return files
    try:
        app = xw.App(visible=False, add_book=False)
    except Exception as e:  # Excel not installed / not licensed
        print(f"[recalc] Excel unavailable ({e}) — skipped.", file=sys.stderr)
        return files
    try:
        app.display_alerts = False
        app.screen_updating = False
    except Exception:
        pass
    # Force iterative calc with the SAME tight threshold LibreOffice uses
    # (IterationEpsilon = 0.0000001). Excel does NOT honor the file's calcPr
    # iterateDelta on app.calculate(); iteration is an application-level setting,
    # so it must be set on the app object or circular cells stop short of the
    # LibreOffice fixed point and drift.
    _set_excel_iteration(app, ITERATE_COUNT, float(ITERATE_DELTA))
    failed = []
    try:
        skip_re = os.environ.get("SSB_EXCEL_SKIP_REGEX")
        total = len(files)
        for idx, f in enumerate(files, start=1):
            name = os.path.basename(f)
            done_marker = f + ".excel_done"
            if _RECALC_RESUME and os.path.exists(done_marker):
                print(f"[recalc] Excel done {name} (resume)", file=sys.stderr, flush=True)
                continue
            if skip_re and re.search(skip_re, f):
                print(f"[recalc] Excel skip {name} (SSB_EXCEL_SKIP_REGEX)", file=sys.stderr, flush=True)
                continue
            start = time.time()
            print(f"[recalc] Excel {idx}/{total}: {name}", file=sys.stderr, flush=True)
            try:
                bk = _open_excel_workbook(app, f, name)
                _excel_calculate(app)
                _save_excel_book(bk, f)
                open(done_marker, "w").close()
                print(f"[recalc] Excel done {name} ({time.time() - start:.1f}s)", file=sys.stderr, flush=True)
            except Exception as e:
                failed.append(f)
                print(f"[recalc] Excel failed on {name}: {e} — skipping", file=sys.stderr, flush=True)
                try:
                    for b in list(app.books):  # close any half-open book so the next file is clean
                        b.close()
                except Exception:
                    pass
    finally:
        try:
            app.quit()
        except Exception:
            pass
    if failed:
        print(f"[recalc] Excel skipped {len(failed)} file(s): {[os.path.basename(f) for f in failed]}", file=sys.stderr)
    return failed


def recalc_files_inplace(files, engine="libreoffice"):
    """Recalc the given (already-copied) files in place with the chosen engine.

    Iterative calculation is force-enabled on every copy first, so circular
    models converge regardless of engine or the file's original setting.

    Excel data tables are computed during the LibreOffice recalc (datatables.py).
    """
    # A killed LibreOffice leaves .~lock.<name># behind and the next open then
    # fails instantly with "Failed to open document"; clear them first.
    for f in files:
        lock = os.path.join(os.path.dirname(f), ".~lock." + os.path.basename(f) + "#")
        if os.path.exists(lock):
            os.remove(lock)
    for f in files:
        if f:
            _ensure_iterative(os.path.abspath(f))
            if _STRIP_CACHE:
                _strip_cached_values(os.path.abspath(f))
            _prune_unused_defined_names(os.path.abspath(f))
    failed = []
    if engine in ("libreoffice", "both"):
        failed = _lo_recalc_inplace(files)
    if engine in ("excel", "both"):
        failed = sorted(set(failed) | set(recalc_with_excel(files)))
    return failed  # files that are still uncached after every recalc attempt


RECALC_FAILED = ".recalc_failed.json"  # in a work dir: the files no recalc could compute (relative paths)


def _record_failed(work_dir, failed):
    """List the copies left uncomputed in ``work_dir`` (evaluation.py reports their tasks as not graded); a clean
    recalc removes a stale list."""
    path = os.path.join(work_dir, RECALC_FAILED)
    names = sorted(os.path.relpath(os.path.abspath(f), work_dir) for f in failed or [])
    if names:
        with open(path, "w") as fp:
            json.dump(names, fp, indent=1)
    elif os.path.exists(path):
        os.unlink(path)


def _find(src_dir, suffix):
    out = []
    for root, _, files in os.walk(src_dir):
        for fn in files:
            if fn.endswith(suffix) and not fn.startswith("~$"):
                out.append(os.path.join(root, fn))
    return sorted(out)


def recalc_outputs(src_dir, engine="libreoffice", work_dir=None, suffix="output.xlsx"):
    """Copy ``*<suffix>`` files from ``src_dir`` into a work dir (flat — output
    basenames like ``<id>_output.xlsx`` are unique), recalc the COPIES, return
    the work dir. Originals in ``src_dir`` are never modified.

    The work dir is keyed by the last two path components of ``src_dir``
    (e.g. ``outputs_Debugging_gpt-5.5``) so evaluations of different runs can
    execute concurrently without clearing each other's copies."""
    if not work_dir:
        p = os.path.abspath(os.path.normpath(src_dir))
        tag = "_".join(x for x in (os.path.basename(os.path.dirname(p)), os.path.basename(p)) if x)
        work_dir = workdir(engine, "outputs_" + re.sub(r"[^A-Za-z0-9._-]+", "_", tag))
    os.makedirs(work_dir, exist_ok=True)
    copies = []
    for src in _find(src_dir, suffix):
        dst = os.path.join(work_dir, os.path.basename(src))
        if not (_RECALC_RESUME and os.path.exists(dst)):
            shutil.copy2(src, dst)
        copies.append(dst)
    _record_failed(work_dir, recalc_files_inplace(copies, engine))
    return work_dir


def _copytree_missing(src_dir, dst_dir):
    for root, dirs, files in os.walk(src_dir):
        rel = os.path.relpath(root, src_dir)
        out_root = dst_dir if rel == "." else os.path.join(dst_dir, rel)
        os.makedirs(out_root, exist_ok=True)
        for d in dirs:
            os.makedirs(os.path.join(out_root, d), exist_ok=True)
        for fn in files:
            src = os.path.join(root, fn)
            dst = os.path.join(out_root, fn)
            if not os.path.exists(dst):
                shutil.copy2(src, dst)


def mirror_name(src_data_dir):
    """The recalc mirror's folder name for a data/<Category> dir: dataset_<Category>. A data
    root other than <root>/data (e.g. a subset folder) gets its own mirror, so it can never
    be confused with the full dataset's: dataset_<root>_<Category>."""
    src_data_dir = os.path.abspath(os.path.normpath(src_data_dir))
    root_name = os.path.basename(os.path.dirname(src_data_dir))
    if root_name == "data":
        return "dataset_" + os.path.basename(src_data_dir)
    return "dataset_" + re.sub(r"[^A-Za-z0-9._-]+", "_", root_name) + "_" + os.path.basename(src_data_dir)


def mirror_dir(src_data_dir, engine="libreoffice"):
    """Where recalc_dataset keeps the recalculated mirror of src_data_dir."""
    return os.path.join(_base(engine), mirror_name(src_data_dir))


def recalc_dataset(src_data_dir, engine="libreoffice", work_dir=None, reuse=False):
    """Mirror a data/<Category> dir into a work dir and recalc every xlsx copy
    (golden + corrupted inputs) in place with ``engine``. Returns the work dir,
    which has the same layout (dataset.json + spreadsheet/...) so evaluation can
    use it as the dataset dir. Originals are never modified.

    The mirror only depends on the dataset + engine (not on the model being
    scored), so it is keyed per category (``dataset_<Category>``) and stamped
    with a ``.recalc_done`` marker when the recalc finished. ``reuse=True``
    returns an already-stamped mirror untouched instead of recalcing again
    (delete the mirror to force a redo)."""
    src_data_dir = os.path.abspath(os.path.normpath(src_data_dir))
    sub = mirror_name(src_data_dir)
    default_dir = os.path.join(_base(engine), sub)
    work_dir = work_dir or default_dir
    marker = os.path.join(work_dir, ".recalc_done")
    if reuse and os.path.exists(marker) and os.path.exists(os.path.join(work_dir, "dataset.json")):
        print(f"[recalc] reusing recalced dataset {work_dir} (delete it to force a redo)", file=sys.stderr)
        return work_dir
    if work_dir == default_dir:
        workdir(engine, sub)  # clears (unless SSB_RECALC_RESUME) + creates
    if os.path.exists(marker):
        os.unlink(marker)  # a run that dies half-way must not look finished
    if _RECALC_RESUME and os.path.isdir(work_dir):
        _copytree_missing(src_data_dir, work_dir)
    else:
        shutil.copytree(src_data_dir, work_dir, dirs_exist_ok=True)
    xlsx = _find(work_dir, ".xlsx")
    if not xlsx:
        raise SystemExit(f"[recalc] no .xlsx found under {work_dir} — refusing to stamp an empty mirror")
    failed = recalc_files_inplace(xlsx, engine)
    _record_failed(work_dir, failed)
    if failed:
        print(f"[recalc] {len(failed)} file(s) uncached — mirror NOT marked done, "
              f"--skip-dataset-recalc will not reuse it: {[os.path.basename(f) for f in failed]}",
              file=sys.stderr)
    else:
        open(marker, "w").close()
    return work_dir


def main():
    ap = argparse.ArgumentParser("recalc spreadsheets into a work dir (originals untouched)")
    ap.add_argument("--mode", choices=["outputs", "dataset"], default="outputs")
    ap.add_argument("--path", help="outputs dir (mode=outputs) or data/<Category> (mode=dataset)")
    ap.add_argument("--file", action="append", default=[],
                    help="explicit workbook path for --repair-only; may be repeated")
    ap.add_argument("--engine", default="libreoffice", choices=["libreoffice", "excel", "both"])
    ap.add_argument("--repair-only", action="store_true",
                    help="with --engine excel, accept Excel repair dialogs and save explicit --path file(s) without calculating")
    ap.add_argument("--reuse", action="store_true",
                    help="mode=dataset: skip the recalc when this category was already recalced into the work dir")
    a = ap.parse_args()
    if a.repair_only:
        paths = list(a.file)
        if a.path:
            paths.extend(p for p in a.path.split(os.pathsep) if p)
        if not paths:
            ap.error("--repair-only requires --file or --path")
        repair_with_excel(paths)
        return
    if not a.path:
        ap.error("--path is required unless --repair-only is used with --file")
    if a.mode == "outputs":
        print(recalc_outputs(a.path, a.engine))
    else:
        print(recalc_dataset(a.path, a.engine, reuse=a.reuse))


if __name__ == "__main__":
    main()
