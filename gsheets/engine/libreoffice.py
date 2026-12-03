"""LibreOffice: the engine for machines without desktop Excel. It runs the verifier's own recalculation
(evaluation/open_spreadsheet.py through evaluation/recalc.py's preparation), so its numbers are the ones the xlsx
grader computes:

- cached values are stripped first and iteration is forced on (1000 passes max, settle to 1e-7);
- the model is recalculated until no value moves;
- Excel Data Tables are computed the way Excel does (evaluation/datatables.py) and stored as values.

It differs from Excel where LibreOffice's functions or its circular-loop behaviour differ, so reports record which
engine produced each verdict. Edits are written into the xlsx with xlsxpatch, then the copy is recalculated.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

from . import xlsxpatch

ROOT = Path(__file__).resolve().parents[2]
EVAL = ROOT / "evaluation"

_WINDOWS_DIRS = [r"C:\Program Files\LibreOffice\program", r"C:\Program Files (x86)\LibreOffice\program"]


def _program_dir() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return os.path.dirname(os.path.realpath(p))
    for d in _WINDOWS_DIRS + ["/Applications/LibreOffice.app/Contents/MacOS"]:
        if os.path.isfile(os.path.join(d, "soffice.exe" if os.name == "nt" else "soffice")):
            return d
    return None


def available() -> tuple[bool, str]:
    return (True, "") if _program_dir() else (False, "LibreOffice is not installed")


def _modules():
    """evaluation.recalc and evaluation.open_spreadsheet, with LibreOffice on PATH (open_spreadsheet looks it up at
    import time)."""
    d = _program_dir()
    if not d:
        raise RuntimeError("LibreOffice is not installed (https://www.libreoffice.org/download/)")
    if d not in os.environ.get("PATH", "").split(os.pathsep):
        os.environ["PATH"] = d + os.pathsep + os.environ.get("PATH", "")
    if str(EVAL) not in sys.path:
        sys.path.insert(0, str(EVAL))
    import open_spreadsheet  # noqa: PLC0415
    import recalc  # noqa: PLC0415
    return recalc, open_spreadsheet


def recalc_inplace(files: list) -> list[str]:
    """Recalculate xlsx files in place, as the verifier does. Returns the files LibreOffice could not compute."""
    files = [str(Path(f).resolve()) for f in files]
    if not files:
        return []
    recalc, los = _modules()
    for f in files:
        lock = os.path.join(os.path.dirname(f), ".~lock." + os.path.basename(f) + "#")
        if os.path.exists(lock):
            os.remove(lock)
        recalc._ensure_iterative(f)
        recalc._strip_cached_values(f)
        recalc._prune_unused_defined_names(f)
    stamp = {f: os.stat(f).st_mtime_ns for f in files}
    if not los.start_libreoffice_service():
        return files
    try:
        los.batch_open_files(files)
    finally:
        los.stop_libreoffice_service()
    return [f for f in files if os.stat(f).st_mtime_ns == stamp[f]]  # a recalculated file is moved over its copy


class LibreOffice:
    name = "libreoffice"

    def recalc(self, src, out_dir, timeout: int = 600) -> Path:
        res = self.recalc_many([src], out_dir, timeout)[str(src)]
        if isinstance(res, Exception):
            raise res
        return res

    def recalc_many(self, files, out_dir, timeout: int = 600) -> dict[str, Path | Exception]:
        out_dir = Path(out_dir)
        outs = {str(f): xlsxpatch.copy(f, out_dir / (Path(f).stem + ".xlsx")) for f in files}
        failed = set(recalc_inplace(list(outs.values())))
        return {f: (RuntimeError(f"LibreOffice could not recalculate {f}") if str(o.resolve()) in failed else o)
                for f, o in outs.items()}

    def rebuild(self, src, dst, edits: list[dict], calc=None, timeout: int = 1800) -> dict:
        dst = Path(dst)
        xlsxpatch.copy(src, dst)
        if edits:
            xlsxpatch.set_cells(dst, dst, edits)
        if calc is not None:
            xlsxpatch.set_calc(dst, dst, *calc)
        keep = dst.with_suffix(".settings.xlsx")
        shutil.copyfile(dst, keep)  # recalc_inplace forces iteration on; the file keeps the settings we set
        if recalc_inplace([dst]):
            raise RuntimeError(f"LibreOffice could not recalculate {src}")
        xlsxpatch.set_calc(dst, dst, *xlsxpatch.calc_settings(keep))
        keep.unlink()
        return {}

    def scenarios(self, src, scenarios: list[dict], reads: list[str], calc=None, timeout: int = 1800) -> dict:
        """One patched copy per scenario, recalculated together; values read back with openpyxl."""
        import openpyxl  # noqa: PLC0415

        tmp = Path(tempfile.mkdtemp(prefix="ssb_scen_"))
        try:
            paths = {}
            for i, sc in enumerate(scenarios):
                p = xlsxpatch.copy(src, tmp / f"s{i:03d}.xlsx")
                sets = [{"sheet": _split(r)[0], "cell": _split(r)[1], "value": v} for r, v in sc.get("sets", {}).items()]
                if sets:
                    xlsxpatch.set_cells(p, p, sets)
                if calc is not None:
                    xlsxpatch.set_calc(p, p, *calc)
                paths[sc["name"]] = p
            failed = set(recalc_inplace(list(paths.values())))
            out = {}
            for name, p in paths.items():
                if str(p.resolve()) in failed:
                    raise RuntimeError(f"LibreOffice could not recalculate scenario {name}")
                wb = openpyxl.load_workbook(p, data_only=True)
                got = {}
                for ref in reads:
                    s, a1 = _split(ref)
                    rng = wb[s][a1]
                    if not isinstance(rng, tuple):
                        rng = ((rng,),)
                    elif rng and not isinstance(rng[0], tuple):
                        rng = (rng,)
                    got[ref] = [[c.value for c in row] for row in rng]
                out[name] = got
                wb.close()
            return out
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


def _split(ref: str) -> tuple[str, str]:
    s, a1 = ref.rsplit("!", 1)
    if s.startswith("'") and s.endswith("'"):
        s = s[1:-1].replace("''", "'")
    return s, a1.replace("$", "")
