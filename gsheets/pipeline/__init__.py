"""The xlsx -> Google Sheets pipeline: fix, Data Tables, convert, engine check, edit test, solve test, publish,
alignment.

    uv run python -m gsheets pipeline run ...        (gsheets/pipeline/run.py)
    uv run python -m gsheets pipeline align ...      (gsheets/pipeline/align.py)
    uv run python -m gsheets pipeline iteration ...  (gsheets/pipeline/iteration.py)
    uv run python -m gsheets pipeline selftest ...   (gsheets/pipeline/selftest.py)
    uv run python -m gsheets pipeline sync ...       (gsheets/pipeline/hf_sync.py)
    uv run python -m gsheets pipeline check-links ...  (gsheets/pipeline/links_check.py)

The fixes/ directory holds the recorded fixes applied by the pipeline.
"""


def main(argv) -> int:
    if not argv or argv[0] in ("-h", "--help"):
        print(__doc__)
        return 0
    cmd, rest = argv[0], argv[1:]
    if cmd == "run":
        from .run import main as run_main
        return run_main(rest)
    if cmd == "align":
        from .align import main as align_main
        align_main(rest)
        return 0
    if cmd == "iteration":
        from .iteration import main as iteration_main
        return iteration_main(rest)
    if cmd == "selftest":
        from .selftest import main as selftest_main
        return selftest_main(rest)
    if cmd == "sync":
        from .hf_sync import main as sync_main
        return sync_main(rest)
    if cmd == "check-links":
        from .links_check import main as links_main
        return links_main(rest)
    raise SystemExit(f"unknown pipeline command {cmd!r}: run | align | iteration | selftest | sync | check-links")
