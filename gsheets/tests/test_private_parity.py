"""Local only: our Sheets grader and the unmodified private grader files must agree.

Skipped unless SSB_PRIVATE_SCRIPTS points at the folder holding the two private files (never committed). Cases:
the hand-built ones below, plus every task saved with `python -m gsheets grade --save-json DIR` when
SSB_PARITY_JSON=DIR (DIR/<id>/{task,input,golden,output}.json). Only verdicts and counts are compared and printed;
nothing of the private files' content is.

Four rules are ours alone, all taken from the xlsx grader (evaluation/evaluation.py):
- two numbers below 1e-6 in magnitude are equal (compare.NEAR_ZERO);
- next to an exact 0 the allowed difference is 1e-6, not 0.01 (compare.ZERO_TOLERANCE);
- Embedded Hardcodes is graded by value and by the removed literal, not by formula text (compare.EMBEDDED_BY_VALUE);
- Relative vs. Absolute References: cells whose input differs from the golden only in $ anchors are graded on their
  anchors (compare.ANCHORS).
The two graders are compared with all four off. The near-zero rule may only turn a failed cell into a passed one;
the other three may go either way, and test_compare.py checks them on the xlsx grader's own cases.
"""

import json
import os
from pathlib import Path

import pytest

from gsheets.grader import compare as C
from gsheets.tests.sheets_json import book, boolean, colored, error, num, text

PRIVATE = os.environ.get("SSB_PRIVATE_SCRIPTS")
pytestmark = pytest.mark.skipif(not PRIVATE, reason="SSB_PRIVATE_SCRIPTS not set (local parity test only)")


@pytest.fixture(scope="module")
def private():
    from gsheets.tests import private_shim
    core, _, digests = private_shim.load(Path(PRIVATE))
    print("private files:", json.dumps(digests))
    return core


def _cases():
    inp = book("in", {"Model": {"A1": text("Revenue"), "B1": num(100), "B2": num(5, "=B1*0.05"),
                                "C1": error(), "C2": text("N/A"), "D1": boolean(True)}})
    gold = book("gold", {"Model": {"A1": text("Revenue"), "B1": num(100), "B2": num(10, "=B1*0.1"),
                                   "C1": num(0, "=IFERROR(1/0,0)"), "C2": text("NM"), "D1": boolean(False)}})
    near = book("out", {"Model": {"A1": text(" Revenue "), "B1": num(100.5), "B2": num(10.05, "=B1*0.1"),
                                  "C1": num(0, "=iferror(1/0,0)"), "C2": text("—"), "D1": num(0)}})
    missing = book("out", {"Other": {"A1": num(1)}})
    yield "template-golden", "Template", "", "Model!A1:D2", inp, gold, gold
    yield "template-input", "Template", "", "Model!A1:D2", inp, gold, inp
    yield "template-near", "Template", "", "'Model'!A1:D2", inp, gold, near
    yield "template-missing-sheet", "Template", "", "Model!A1:B2", inp, gold, missing
    yield "unqualified", "Financial_Model", "", "A1:B2", inp, gold, near
    yield "no-input", "Template", "", "Model!A1:B2", None, gold, gold
    color_in = book("i", {"S": {"A1": colored(num(5), rgb={"red": 1}), "A2": colored(num(1), theme="ACCENT1")}})
    color_gold = book("g", {"S": {"A1": colored(num(5), rgb={"blue": 1}), "A2": colored(num(1), theme="ACCENT1")}})
    path = "spreadsheet/M/Corrupted Files/Inconsistent Color Coding - Corrupted Model.xlsx"
    yield "color-input", "Debugging", path, "S!A1:A2", color_in, color_gold, color_in
    yield "color-golden", "Debugging", path, "S!A1:A2", color_in, color_gold, color_gold
    hard_in = book("i", {"S": {"A1": num(10), "A2": num(3, "=1+2")}})
    hard_gold = book("g", {"S": {"A1": num(10, "=5*2"), "A2": num(3, "=1+2")}})
    path = "spreadsheet/M/Corrupted Files/Embedded Hardcodes - Corrupted Model.xlsx"
    yield "embedded-input", "Debugging", path, "S!A1:A2", hard_in, hard_gold, hard_in
    yield "embedded-golden", "Debugging", path, "S!A1:A2", hard_in, hard_gold, hard_gold
    saved = os.environ.get("SSB_PARITY_JSON")
    if saved:
        # Saved tasks are loaded one at a time inside the test (large models: keep memory flat).
        for task_file in sorted(Path(saved).glob("*/task.json")):
            if (task_file.parent / "golden.json").exists() and (task_file.parent / "output.json").exists():
                yield f"saved-{task_file.parent.name}", task_file


def _load_saved(task_file: Path):
    task = json.loads(task_file.read_text(encoding="utf-8"))
    load = (lambda role: json.loads((task_file.parent / f"{role}.json").read_text(encoding="utf-8"))
            if (task_file.parent / f"{role}.json").exists() else None)
    return (f"saved-{task['id']}", task.get("category") or "", task.get("spreadsheet_path") or "",
            task["answer_position"], load("input"), load("golden"), load("output"))


CASES = list(_cases()) if PRIVATE else []


@pytest.mark.parametrize("case", CASES, ids=[c[0] for c in CASES])
def test_same_result(private, case, monkeypatch):
    from gsheets.tests import private_shim
    if isinstance(case[1], Path):
        case = _load_saved(case[1])
    name, category, path, answer_position, inp, gold, out = case
    # the reference has none of the four rules
    monkeypatch.setattr(C, "ZERO_TOLERANCE", C.TOLERANCE)
    monkeypatch.setattr(C, "EMBEDDED_BY_VALUE", False)
    monkeypatch.setattr(C, "ANCHORS", False)
    with_rule = C.grade(inp, gold, out, answer_position, category, path)
    monkeypatch.setattr(C, "NEAR_ZERO", 0.0)
    ours = C.grade(inp, gold, out, answer_position, category, path)
    theirs = private_shim.score(private, name, category, path, answer_position, inp, gold, out)
    assert (ours.regression_correct, ours.regression_total, ours.modification_correct,
            ours.modification_total) == tuple(theirs["counts"])
    assert ours.as_dict()["score"] == theirs["score"]
    assert ours.regression_accuracy == theirs["regression_accuracy"]
    assert ours.modification_accuracy == theirs["modification_accuracy"]
    # The near-zero rule only forgives: no cell that matched without it fails with it.
    assert (with_rule.regression_correct + with_rule.modification_correct
            >= ours.regression_correct + ours.modification_correct)
    assert with_rule.passed or not ours.passed
