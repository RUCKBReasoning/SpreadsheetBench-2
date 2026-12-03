"""Desktop Excel (Windows only) through COM (pywin32): the reference engine for the Sheets checks.

Every call runs in a private, hidden Excel instance that is killed when the call ends or overruns its timeout, so a
modal dialog or a runaway calculation can't hang the pipeline. Keep COM objects inside one function frame: a proxy that
outlives its instance (e.g. a loop variable rebound by the next `with app()`) breaks the next instance with
"The interface is unknown".
"""

from __future__ import annotations

import contextlib
import glob
import os
import re
import subprocess
import sys
import threading
from pathlib import Path

from . import xlsxpatch

XL_AUTOMATIC, XL_MANUAL = -4105, -4135
XLSX = 51  # xlOpenXMLWorkbook


def available() -> tuple[bool, str]:
    if sys.platform != "win32":
        return False, "not Windows"
    try:
        import pythoncom  # noqa: F401, PLC0415
        import win32com.client  # noqa: F401, PLC0415
    except ImportError:
        return False, "pywin32 is not installed (uv sync --extra excel)"
    try:
        import winreg  # noqa: PLC0415
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application"))
    except OSError:
        return False, "Excel is not installed"
    return True, ""


@contextlib.contextmanager
def app(timeout: int = 600):
    """A private hidden Excel instance that is killed on exit or after `timeout` seconds."""
    import pythoncom  # noqa: PLC0415
    import win32com.client  # noqa: PLC0415
    import win32process  # noqa: PLC0415

    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    kill = ["taskkill", "/F", "/PID", str(pid)]
    watchdog = threading.Timer(timeout, lambda: subprocess.run(kill, capture_output=True))
    watchdog.start()
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        xl.EnableEvents = False
        xl.AutomationSecurity = 3  # msoAutomationSecurityForceDisable: never run macros
        yield xl
    except Exception as e:
        if not watchdog.is_alive():
            raise RuntimeError(f"Excel timed out after {timeout}s") from e
        raise
    finally:
        watchdog.cancel()
        try:
            xl.Quit()
        except Exception:  # noqa: BLE001
            pass
        del xl
        pythoncom.CoUninitialize()
        subprocess.run(kill, capture_output=True)  # no-op if it exited


def open_book(xl, path, repair: bool = False):
    """Workbooks.Open read-only; with repair=True (or if Excel refuses a normal open) in repair mode."""
    if not repair:
        try:
            return xl.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
        except Exception as e:  # noqa: BLE001
            if "Open method" not in str(e):
                raise
    # positional: win32com drops the CorruptLoad keyword; the 15th argument is xlRepairFile
    return xl.Workbooks.Open(str(path), 0, True, 5, "", "", True, 2, ",", False, False, 0, False, False, 1)


def _settings(xl, calc):
    iterate, count, delta = calc
    # Iteration settings are application-wide, so set them from this workbook explicitly.
    xl.Iteration = bool(iterate)
    xl.MaxIterations = int(count)
    xl.MaxChange = float(delta)
    xl.Calculation = XL_AUTOMATIC  # semi-automatic would skip Data Tables


def recovery_logs() -> list[str]:
    return glob.glob(os.path.join(os.environ.get("TEMP", "."), "error*.xml"))


def removed(logs) -> list[str]:
    """What Excel's recovery logs say it removed or repaired."""
    what = []
    for p in logs:
        try:
            x = Path(p).read_text(encoding="utf-8", errors="replace")
        except OSError:
            continue
        what += re.findall(r"<(?:removedRecord|removedPart|repairedRecord|repairedPart)>([^<]*)<", x)
    return what or ["file-level validation and repair, nothing listed as removed"]


class Excel:
    name = "excel"

    def recalc(self, src, out_dir, timeout: int = 600) -> Path:
        """Full rebuild with the file's own iteration settings; saved as out_dir/<stem>.xlsx."""
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        out = (out_dir / (Path(src).stem + ".xlsx")).resolve()
        if out.exists():
            out.unlink()
        src = Path(src).resolve()
        calc = xlsxpatch.calc_settings(src)
        with app(timeout) as xl:
            wb = open_book(xl, src)
            _settings(xl, calc)
            xl.CalculateFullRebuild()
            wb.SaveAs(str(out), FileFormat=XLSX)
            wb.Close(False)
            del wb
        if not out.exists():
            raise RuntimeError(f"Excel produced no output for {src}")
        return out

    def recalc_many(self, files, out_dir, timeout: int = 600) -> dict[str, Path | Exception]:
        res = {}
        for f in files:
            try:
                res[str(f)] = self.recalc(f, out_dir, timeout)
            except Exception as e:  # noqa: BLE001
                res[str(f)] = e
        return res

    def rebuild(self, src, dst, edits: list[dict], calc=None, timeout: int = 1800) -> dict:
        """Write formulas/values into a copy in Excel, set iteration (calc = (iterate, count, delta) or None to
        keep the file's), recalculate fully and save to dst. Returns {"repair": ...} when Excel needed repair mode."""
        src, dst = Path(src).resolve(), Path(dst).resolve()
        dst.parent.mkdir(parents=True, exist_ok=True)
        if dst.exists():
            dst.unlink()
        calc = calc or xlsxpatch.calc_settings(src)
        info: dict = {}
        before = set(recovery_logs())
        with app(timeout) as xl:
            try:
                wb = open_book(xl, src)
            except Exception as e:  # noqa: BLE001
                info["repair"] = str(e)[:300]
                wb = open_book(xl, src, repair=True)
            xl.Calculation = XL_MANUAL  # no recalculation while the edits go in
            for e in edits:
                rng = wb.Worksheets(e["sheet"]).Range(e["cell"])
                if "formula" in e:
                    rng.Formula = e["formula"]
                else:
                    rng.Value = e.get("value")
                del rng
            _settings(xl, calc)
            xl.CalculateFullRebuild()
            wb.SaveAs(str(dst), FileFormat=XLSX)
            wb.Close(False)
            del wb
        if "repair" in info:
            info["removed"] = removed([p for p in recovery_logs() if p not in before])
        if not dst.exists():
            raise RuntimeError(f"Excel produced no output for {src}")
        if calc is not None:  # Excel writes calcPr from the application settings; make the file say what we set
            xlsxpatch.set_calc(dst, dst, *calc)
        return info

    def scenarios(self, src, scenarios: list[dict], reads: list[str], calc=None, timeout: int = 1800) -> dict:
        """For each {"name", "sets": {"Sheet!A1": value}}: set the values, recalculate, read every "Sheet!A1:B2" in
        reads (2-D lists), then restore. Data Tables are calculated (automatic mode)."""
        src = Path(src).resolve()
        calc = calc or xlsxpatch.calc_settings(src)
        out = {}
        with app(timeout) as xl:
            wb = open_book(xl, src)
            _settings(xl, calc)
            for sc in scenarios:
                old = {}
                for ref, v in sc.get("sets", {}).items():
                    s, a1 = _split(ref)
                    rg = wb.Worksheets(s).Range(a1)
                    old[ref] = rg.Formula
                    rg.Value = v
                    del rg
                xl.CalculateFull()
                got = {}
                for ref in reads:
                    s, a1 = _split(ref)
                    got[ref] = _grid(wb.Worksheets(s).Range(a1).Value2)
                out[sc["name"]] = got
                for ref, f in old.items():
                    s, a1 = _split(ref)
                    rg = wb.Worksheets(s).Range(a1)
                    rg.Formula = f
                    del rg
            wb.Close(False)
            del wb
        return out


def _split(ref: str) -> tuple[str, str]:
    s, a1 = ref.rsplit("!", 1)
    if s.startswith("'") and s.endswith("'"):
        s = s[1:-1].replace("''", "'")
    return s, a1.replace("$", "")


def _grid(v):
    """Excel's Value2: a scalar for one cell, a tuple of row tuples for a range; errors come back as ints."""
    if not isinstance(v, tuple):
        v = ((v,),)
    return [[_err(x) for x in row] for row in v]


_ERRORS = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
           -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!"}


def _err(x):
    if isinstance(x, int) and not isinstance(x, bool) and x in _ERRORS:
        return _ERRORS[x]
    return x
