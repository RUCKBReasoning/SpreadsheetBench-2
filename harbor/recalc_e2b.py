"""Recalculate a category's golden and input workbooks on E2B, into the mirror evaluation/recalc.py would write.

    PYTHONPATH=harbor uv run --env-file <file with E2B_API_KEY> python harbor/recalc_e2b.py \
        [--data-root INPUT_DATA/spreadsheetbench-2-verified] [--category Debugging ...] [--workers 48]

Same recalc, same code (evaluation/recalc.py recalc_files_inplace, uploaded to /work/eval), one workbook per sandbox from the
tasks' shared template (ssb_e2b.py). Two reasons to run it there rather than in local Docker: the verifier
recalculates the agent's output on E2B's x86_64 build of LibreOffice, so the golden and input it is compared with
come from the same build; and the circular models take hundreds of passes each (one Debugging category is hours
sequentially). Afterwards `make_tasks.py --reuse-recalc` uses the mirror as if recalc.py had written it.
"""

import argparse
import asyncio
import json
import os
import shlex
import shutil
import sys
from pathlib import Path

os.environ.setdefault("E2B_HTTP_VERSION", "1.1")

from e2b import AsyncSandbox

import ssb_e2b

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "evaluation"))
import recalc  # noqa: E402

DEFAULT_DATA = ROOT / "INPUT_DATA" / "spreadsheetbench-2-verified"
EVAL_FILES = sorted(p for p in (ROOT / "evaluation").iterdir()
                    if p.is_file() and p.suffix in (".py", ".sh") and not p.name.startswith("test_"))
SANDBOX_TIMEOUT = 2 * 3600
# In the sandbox: recalc the one copy in place and print the files recalc_files_inplace could not compute.
SNIPPET = ("import json, sys; sys.path.insert(0, '/work/eval'); import recalc; "
           "print('FAILED=' + json.dumps(recalc.recalc_files_inplace(sys.argv[1:], 'libreoffice')))")


async def recalc_one(path: Path, template: str, sem: asyncio.Semaphore, log) -> bool:
    """Recalculate ``path`` (a mirror copy) in a sandbox and write the result back over it. True if it failed."""
    async with sem:
        for attempt in range(3):
            sbx = await AsyncSandbox.create(template, timeout=SANDBOX_TIMEOUT)
            try:
                remote = f"/work/{path.name}"
                await sbx.files.write(remote, path.read_bytes(), user="root")
                for f in EVAL_FILES:  # the image has no grader (tasks ship it in tests/eval/); bring our copy
                    await sbx.files.write(f"/work/eval/{f.name}", f.read_bytes(), user="root")
                cmd = f"cd /work && SSB_RECALC_IN_IMAGE=1 python3 -c {shlex.quote(SNIPPET)} {shlex.quote(remote)}"
                res = await sbx.commands.run(cmd, user="root", timeout=SANDBOX_TIMEOUT - 300)
                failed = next((json.loads(line[7:]) for line in res.stdout.splitlines()
                               if line.startswith("FAILED=")), None)
                if failed is None:
                    raise RuntimeError(f"no result: {res.stdout[-500:]} {res.stderr[-500:]}")
                path.write_bytes(bytes(await sbx.files.read(remote, format="bytes", user="root")))
                tail = [line for line in (res.stdout + res.stderr).splitlines() if "PASSES" in line or "fail" in line.lower()]
                log(f"{'FAILED' if failed else 'ok'} {path.name}: {tail[-1] if tail else ''}")
                return bool(failed)
            except Exception as exc:  # noqa: BLE001 - a sandbox or transfer error: retry on a fresh sandbox
                log(f"retry {attempt + 1} {path.name}: {type(exc).__name__}: {str(exc)[:200]}")
            finally:
                try:
                    await sbx.kill()
                except Exception:  # noqa: BLE001
                    pass
        return True


async def recalc_category(src: Path, workers: int) -> Path:
    mirror = Path(recalc.workdir("libreoffice", recalc.mirror_name(str(src))))  # recalc_dataset's, so --reuse-recalc finds it
    (mirror / ".recalc_done").unlink(missing_ok=True)
    shutil.copytree(src, mirror, dirs_exist_ok=True)
    files = [Path(f) for f in recalc._find(str(mirror), ".xlsx")]
    # Biggest first: the long circular models start early instead of trailing at the end.
    files.sort(key=lambda p: p.stat().st_size, reverse=True)
    template = await ssb_e2b.ensure_template()
    sem = asyncio.Semaphore(workers)
    log = lambda msg: print(f"[{src.name}] {msg}", flush=True)  # noqa: E731
    log(f"{len(files)} workbooks -> {mirror} on {template}")
    results = await asyncio.gather(*(recalc_one(f, template, sem, log) for f in files))
    failed = [str(f) for f, bad in zip(files, results) if bad]
    recalc._record_failed(str(mirror), failed)
    if failed:
        log(f"{len(failed)} not recalculated, mirror not marked done: {[Path(f).name for f in failed]}")
    else:
        (mirror / ".recalc_done").touch()
        log("done")
    return mirror


async def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--data-root", type=Path, default=DEFAULT_DATA)
    ap.add_argument("--category", action="append", help="default: those of Debugging, Financial_Model, Template in --data-root")
    ap.add_argument("--workers", type=int, default=48, help="sandboxes at once, across categories")
    args = ap.parse_args()
    cats = args.category or [c for c in ("Debugging", "Financial_Model", "Template")
                             if (args.data_root / c / "dataset.json").is_file()]
    if not cats:
        ap.error(f"Extract the dataset to {args.data_root} with <category>/dataset.json directly inside it.")
    for category in cats:
        if not (args.data_root / category / "dataset.json").is_file():
            ap.error(f"Missing {args.data_root / category / 'dataset.json'}. Check the extracted dataset.")
    per = max(1, args.workers // len(cats))
    for mirror in await asyncio.gather(*(recalc_category(args.data_root.resolve() / c, per) for c in cats)):
        print(mirror)


if __name__ == "__main__":
    asyncio.run(main())
