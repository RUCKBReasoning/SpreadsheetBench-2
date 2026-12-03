import os
import argparse
import shutil
import subprocess
import time
from pathlib import Path

try:
    from tqdm import tqdm
except ImportError:  # e.g. inside the recalc Docker image, which has no tqdm
    class tqdm:  # minimal no-op shim supporting the usage in this module
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

        def update(self, *a, **k):
            pass

        @staticmethod
        def write(msg, *a, **k):
            print(msg)


def find_libreoffice() -> str:
    """Locate the LibreOffice binary."""
    # Check the .app bundle first on macOS — Homebrew's soffice symlink
    # resolves to a wrapper script whose directory is NOT the real program
    # dir, so we prefer the direct .app path.
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",  # macOS
        "libreoffice",
        "soffice",
    ]
    for candidate in candidates:
        if os.path.isfile(candidate):
            return candidate
        path = shutil.which(candidate)
        if path:
            return path
    return None


def _find_libreoffice_program_dir() -> str:
    """Auto-detect the LibreOffice program directory."""
    soffice = find_libreoffice()
    if soffice is None:
        raise RuntimeError(
            "Cannot find LibreOffice. Please install it:\n"
            "  - macOS: brew install --cask libreoffice\n"
            "  - Linux: sudo apt install libreoffice (or equivalent)"
        )
    # Resolve symlinks to get the real path (e.g. /usr/lib/libreoffice/program/soffice)
    real = os.path.realpath(soffice)
    return os.path.dirname(real)


LIBREOFFICE_PROGRAM_DIR = _find_libreoffice_program_dir()

# The UNO port, and a private LibreOffice profile, for one of several services running at once in one
# container (recalc.py, SSB_RECALC_PARALLEL); unset, the single service on port 2002 with the default profile.
UNO_PORT = int(os.environ.get("SSB_UNO_PORT", "2002"))
UNO_PROFILE = os.environ.get("SSB_UNO_PROFILE")

# Full-recalc passes per workbook (see batch_open_files): repeated until no value moves by more than CALC_TOL
# (relative, absolute below 1) between checks CALC_CHECK_EVERY passes apart, at most CALC_PASSES. A circular model
# moves about one damped step per pass (Debugging 10: x -0.94 per pass); the slowest public workbooks settle after
# 320 passes, so the cap leaves 3x headroom.
# Overrides: SSB_CALC_PASSES, SSB_CALC_TOL, SSB_CALC_CHECK_EVERY.
CALC_PASSES = int(os.environ.get("SSB_CALC_PASSES", "1000"))
CALC_TOL = float(os.environ.get("SSB_CALC_TOL", "1e-7"))
CALC_CHECK_EVERY = int(os.environ.get("SSB_CALC_CHECK_EVERY", "10"))

# Global variable to hold the LibreOffice process
_libreoffice_process = None


def _env_for_lo_python() -> dict:
    env = os.environ.copy()
    env["PYTHONPATH"] = LIBREOFFICE_PROGRAM_DIR + os.pathsep + env.get("PYTHONPATH", "")
    env["UNO_PATH"] = LIBREOFFICE_PROGRAM_DIR
    # macOS .app bundles put fundamentalrc in Contents/Resources/, not next to soffice; Windows calls it fundamental.ini
    fundamentalrc = os.path.join(LIBREOFFICE_PROGRAM_DIR, "fundamentalrc")
    for alt in (os.path.join(LIBREOFFICE_PROGRAM_DIR, "..", "Resources", "fundamentalrc"),
                os.path.join(LIBREOFFICE_PROGRAM_DIR, "fundamental.ini")):
        if not os.path.exists(fundamentalrc) and os.path.exists(alt):
            fundamentalrc = alt
    env["URE_BOOTSTRAP"] = f"vnd.sun.star.pathname:{fundamentalrc}"
    return env


def _lo_python() -> str:
    """Return the Python interpreter that can import uno.

    The standalone (tarball) install ships its own `program/python`;
    the system package relies on the system python3 instead.
    """
    # Try bundled Python (Windows uses python.exe). NOTE: the macOS .app bundle's
    # Contents/Resources/python is deliberately NOT used — bootstrapping the
    # LibreOffice runtime through it on the host coincided with a WindowServer
    # watchdog kernel panic (2026-09-04). Do host UNO work inside Docker instead.
    for bundled_name in ["python", "python.exe"]:
        bundled = os.path.join(LIBREOFFICE_PROGRAM_DIR, bundled_name)
        if os.path.isfile(bundled) and os.access(bundled, os.X_OK):
            return bundled
    # Fall back to system python3 (works for apt-installed LibreOffice)
    return "/usr/bin/python3"


def _soffice_bin() -> str:
    return os.path.join(LIBREOFFICE_PROGRAM_DIR, "soffice")


def _check_service_ready() -> bool:
    """Check whether the LibreOffice UNO service is ready."""
    check_code = f'''
import uno
try:
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    resolver.resolve("uno:socket,host=localhost,port={UNO_PORT};urp;StarOffice.ComponentContext")
    print("OK")
except:
    print("FAIL")
'''
    import tempfile
    with tempfile.NamedTemporaryFile(prefix="lo_check_", suffix=".py", delete=False, mode='w') as fp:
        temp_path = fp.name
        fp.write(check_code)

    try:
        proc = subprocess.run(
            [_lo_python(), temp_path],
            capture_output=True,
            text=True,
            env=_env_for_lo_python(),
            timeout=10
        )
        return "OK" in proc.stdout
    except:
        return False
    finally:
        try:
            os.remove(temp_path)
        except:
            pass


def start_libreoffice_service() -> bool:
    """Start the LibreOffice headless service."""
    global _libreoffice_process

    if _libreoffice_process is not None:
        print("LibreOffice service is already running")
        return True

    soffice = _soffice_bin()
    cmd = [
        soffice,
        "--headless",
        f"--accept=socket,host=127.0.0.1,port={UNO_PORT};urp;",
        "--norestore",
        "--nofirststartwizard"
    ]
    if UNO_PROFILE:
        cmd.insert(2, f"-env:UserInstallation=file://{UNO_PROFILE}")

    try:
        _libreoffice_process = subprocess.Popen(
            cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            env=_env_for_lo_python(),
        )
        # Wait for service to be ready, max 30 seconds
        max_wait = 30
        for i in range(max_wait):
            time.sleep(1)
            if _check_service_ready():
                print(f"LibreOffice service started (ready after {i+1}s)")
                return True
            print(f"Waiting for LibreOffice service... ({i+1}/{max_wait})")

        print("LibreOffice service failed to become ready")
        stop_libreoffice_service()
        return False
    except Exception as e:
        print(f"Failed to start LibreOffice service: {e}")
        return False


def stop_libreoffice_service() -> None:
    """Stop the LibreOffice service."""
    global _libreoffice_process

    if _libreoffice_process is None:
        return

    try:
        _libreoffice_process.terminate()
        _libreoffice_process.wait(timeout=10)
        print("LibreOffice service stopped")
    except subprocess.TimeoutExpired:
        _libreoffice_process.kill()
        print("LibreOffice service killed")
    except Exception as e:
        print(f"Error stopping LibreOffice service: {e}")
    finally:
        _libreoffice_process = None


def batch_open_files(files: list) -> None:
    """Batch process multiple Excel files, reusing UNO connection for better performance."""
    if not files:
        return

    import tempfile
    import shutil
    import json

    # Write file list to a temporary JSON file
    with tempfile.NamedTemporaryFile(prefix="lo_files_", suffix=".json", delete=False, mode='w') as fp:
        files_json_path = fp.name
        json.dump([os.path.abspath(f) for f in files], fp)

    # Batch processing script - establish UNO connection only once
    code = f'''
import uno
import json
import sys
from com.sun.star.beans import PropertyValue
sys.path.insert(0, {os.path.dirname(os.path.abspath(__file__))!r})
import datatables

def _snapshot(doc):
    out = []
    for i in range(doc.Sheets.Count):
        sh = doc.Sheets.getByIndex(i)
        cur = sh.createCursor()
        cur.gotoEndOfUsedArea(False)
        a = cur.RangeAddress
        out.append(sh.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray())
    return out

def _settled(prev, cur):
    # Every value within CALC_TOL of the previous check (relative, absolute below 1). Exact equality is not enough:
    # a converged circular model keeps flipping its last bits (~1e-14) forever.
    if prev is None or len(prev) != len(cur):
        return False
    for sa, sb in zip(prev, cur):
        if len(sa) != len(sb):
            return False
        for ra, rb in zip(sa, sb):
            if ra == rb:
                continue
            if len(ra) != len(rb):
                return False
            for x, y in zip(ra, rb):
                if x == y:
                    continue
                if not (isinstance(x, float) and isinstance(y, float)):
                    return False
                if abs(x - y) > {CALC_TOL} * max(1.0, abs(x), abs(y)):
                    return False
    return True

def process_file(desktop, filename):
    # Use UNO's path->URL converter, NOT f"file://{{filename}}": naive concat
    # breaks on paths containing '#' (a URL fragment delimiter, e.g.
    # "Excel Debugging Model #4/...") and spaces, yielding "type detection failed"
    # and silently leaving the file un-recalced (uncached).
    file_url = uno.systemPathToFileUrl(filename)
    temp_output = filename + ".tmp.xlsx"
    temp_output_url = uno.systemPathToFileUrl(temp_output)

    try:
        tables = datatables.detach(filename)  # the copy loads without table formulas; see datatables.py
        doc = desktop.loadComponentFromURL(file_url, "_blank", 0, ())
        if doc:
            # Enable iterative calculation. Use a high iteration count + tight
            # epsilon (the financial models' own calcPr specifies iterateCount=1000)
            # so circular chains (LBO debt schedule, IRR) converge to the same
            # fixed point Excel reaches — otherwise LibreOffice stops short and the
            # circular cells drift from the golden.
            doc.IsIterationEnabled = True
            doc.IterationCount = 1000
            doc.IterationEpsilon = 0.0000001

            # Recalculate until the values settle. Every copy starts WITHOUT cached
            # values (recalc.py strips them, as agent outputs written by openpyxl
            # have none). LibreOffice moves a circular model about one damped step
            # per calculateAll, whatever IterationCount says, so the passes do the
            # converging. Checks: after passes 1-3 (a stable model, e.g. a large
            # one at ~1 min per pass, stops after 2), then every CALC_CHECK_EVERY
            # passes (a check reads every sheet, so not after each 0.1 s pass).
            # Unsettled after CALC_PASSES: reported as an error, never compared.
            def _settle():
                prev, n = None, 0
                while n < {CALC_PASSES}:
                    doc.calculateAll()
                    n += 1
                    if n <= 3 or n % {CALC_CHECK_EVERY} == 0:
                        cur = _snapshot(doc)
                        if n >= 2 and _settled(prev, cur):
                            return n, True
                        prev = cur
                return n, False

            n, settled = _settle()
            print(f"PASSES {{n}} {{'settled' if settled else 'unsettled'}} {{filename}}")
            sys.stdout.flush()
            if not settled:
                doc.close(True)
                return ("FAIL", f"values still moving after {{n}} recalculation passes (tolerance {CALC_TOL})")
            if tables:
                # Excel what-if tables: LibreOffice's TABLE() is wrong and leaks the what-if values into
                # ordinary cells (see datatables.py); compute them like Excel and store the bodies as constants.
                # A model that settled after 2 passes does not iterate: one full calc per what-if step is enough.
                before = _snapshot(doc)
                results = datatables.compute(doc, tables, doc.calculateAll if n == 2 else _settle)
                _settle()
                if not _settled(before, _snapshot(doc)):
                    print(f"WARN data-table inputs restored but the model did not return to its base values {{filename}}")
                datatables.write(doc, results)
                _settle()
                print(f"DATATABLES {{len(results)}} cells in {{len(tables)}} table(s) {{filename}}")
                sys.stdout.flush()
            save_props = [PropertyValue(Name="FilterName", Value="Calc MS Excel 2007 XML")]
            doc.storeToURL(temp_output_url, tuple(save_props))
            doc.close(True)
            return ("OK", temp_output)
        else:
            return ("FAIL", "Failed to open document")
    except Exception as e:
        return ("FAIL", str(e))

try:
    # Establish UNO connection (only once)
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    context = resolver.resolve("uno:socket,host=localhost,port={UNO_PORT};urp;StarOffice.ComponentContext")
    desktop = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.frame.Desktop", context
    )

    # Read file list
    with open({files_json_path!r}, "r") as f:
        files = json.load(f)

    # Process each file in batch
    for filename in files:
        status, result = process_file(desktop, filename)
        # Output format: STATUS|filename|result
        print(f"{{status}}|{{filename}}|{{result}}")
        sys.stdout.flush()

except Exception as e:
    print(f"INIT_FAIL|{{e}}")
'''

    with tempfile.NamedTemporaryFile(prefix="lo_batch_", suffix=".py", delete=False, mode='w') as fp:
        script_path = fp.name
        fp.write(code)

    lo_python = _lo_python()
    env = _env_for_lo_python()

    try:
        proc = subprocess.Popen(
            [lo_python, script_path],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            env=env,
            bufsize=1,
            universal_newlines=True
        )

        # Read output in real-time and update progress
        processed = 0
        with tqdm(total=len(files), desc="Processing spreadsheets") as pbar:
            for line in proc.stdout:
                line = line.strip()
                if not line:
                    continue

                if line.startswith(("PASSES ", "DATATABLES ", "WARN ")):  # per-file recalc diagnostics
                    tqdm.write("[recalc] " + line)
                    continue
                if line.startswith("INIT_FAIL"):
                    tqdm.write(f"Initialization failed: {line}")
                    break

                parts = line.split("|", 2)
                if len(parts) >= 3:
                    status, filename, result = parts
                    if status == "OK":
                        # Move temporary file to replace original
                        temp_output = result
                        if os.path.exists(temp_output):
                            shutil.move(temp_output, filename)
                    else:
                        tqdm.write(f"Error [{filename}]: {result}")
                        # Clean up possible temporary file
                        temp_output = filename + ".tmp.xlsx"
                        if os.path.exists(temp_output):
                            try:
                                os.remove(temp_output)
                            except:
                                pass

                    processed += 1
                    pbar.update(1)

        proc.wait(timeout=30)

    except Exception as e:
        tqdm.write(f"Batch processing error: {e}")
    finally:
        # Clean up temporary files
        for temp_file in [script_path, files_json_path]:
            try:
                os.remove(temp_file)
            except:
                pass


def open_all_spreadsheet_in_dir(dir_path: str, recursive: bool = True) -> None:
    """Open all Excel files in a directory and save them.

    Args:
        dir_path: Directory path
        recursive: Whether to recursively traverse subdirectories, defaults to True
    """
    if not os.path.isdir(dir_path):
        print(f"Not a valid dir path: {dir_path}")
        return

    # Start LibreOffice service
    if not start_libreoffice_service():
        print("Cannot start LibreOffice service, aborting")
        return

    try:
        # First collect all files to be processed
        files_to_process = []
        if recursive:
            for root, dirs, files in os.walk(dir_path):
                for filename in files:
                    if filename.endswith("output.xlsx"):
                        files_to_process.append(os.path.join(root, filename))
        else:
            for filename in os.listdir(dir_path):
                if filename.endswith("output.xlsx"):
                    files_to_process.append(os.path.join(dir_path, filename))

        print(f"Found {len(files_to_process)} files to process")

        # Batch process all files (reusing UNO connection)
        batch_open_files(files_to_process)
    finally:
        # Ensure service is stopped
        stop_libreoffice_service()


if __name__ == '__main__':
    parser = argparse.ArgumentParser("command line arguments for open spreadsheets.")

    parser.add_argument('--dir_path', type=str, help='the dir path of spreadsheets')
    parser.add_argument('--no-recursive', action='store_true',
                        help='do not recursively process subdirectories')

    opt = parser.parse_args()

    if opt.dir_path:
        open_all_spreadsheet_in_dir(opt.dir_path, recursive=not opt.no_recursive)
    else:
        parser.print_help()
