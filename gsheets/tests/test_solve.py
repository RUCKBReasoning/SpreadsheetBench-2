"""The solve test's local parts: the fix as Sheet writes, the write order, the grade and the verdict rules.
No Google calls and no spreadsheet engine (a recording fake stands in for the Sheets service)."""

import openpyxl
import pytest

from gsheets.pipeline import solve_test as S


def book(path, sheets, merges=()):
    """{title: {A1: value}} -> an xlsx; merges: [(title, "A5:B5")]."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, cells in sheets.items():
        ws = wb.create_sheet(title)
        for a1, v in cells.items():
            ws[a1] = v
    for title, rng in merges:
        wb[title].merge_cells(rng)
    wb.save(path)
    return path


@pytest.fixture
def pair(tmp_path):
    inp = book(tmp_path / "input.xlsx",
               {"S": {"A1": 1, "A2": 2, "A3": "=A1-A2", "A4": 7, "B1": "stray", "C1": 5}, "Old": {"A1": 1}},
               merges=[("S", "A5:B5")])
    gold = book(tmp_path / "golden.xlsx",
                {"S": {"A1": 1, "A2": 2, "A3": "=A1+A2", "A4": 9, "C1": "=_xlfn.XLOOKUP(1,A:A,A:A)"}},
                merges=[("S", "A6:B6")])
    return inp, gold


def test_fix_cells_are_the_cells_the_golden_rewrites(pair):
    # A3 (formula), A4 (constant), B1 (cleared) and C1 (constant -> formula): where a planted error can sit
    assert S.fix_cells(*pair) == {"S!A3", "S!A4", "S!B1", "S!C1"}


def test_build_turns_the_fix_into_sheet_writes(pair):
    formulas_only, with_constants = S.deltas(*pair)
    golden_f = {("S", "A3"): "=SUM(A1:A2)"}  # the converter's own spelling of the golden's A3
    user, raw, struct = S.build(formulas_only, [], golden_f)
    assert user == {("S", "A3"): "=SUM(A1:A2)",        # as the golden Sheet holds it
                    ("S", "B1"): "",                   # a cell the golden clears
                    ("S", "C1"): "=XLOOKUP(1,A:A,A:A)"}  # not in the golden Sheet: the xlsx formula, prefix removed
    assert raw == {}                                   # typed constants are left out of the formulas-only fix
    assert sorted(struct) == [("deleteSheet", "Old"), ("merge", "S", "A6:B6"), ("unmerge", "S", "A5:B5")]

    user, raw, _ = S.build(with_constants, [], golden_f)
    assert raw == {("S", "A4"): 9} and user[("S", "A3")] == "=SUM(A1:A2)"
    assert S.changed_cells(with_constants) - S.changed_cells(formulas_only) == {"S!A4"}


def test_build_writes_a_data_table_block_from_the_golden_sheet(pair):
    formulas_only, _ = S.deltas(*pair)
    table = {"sheet": "S", "ref": "A3:B3"}
    user, _, _ = S.build(formulas_only, [table], {("S", "A3"): "=LET(v_x,A1,v_x*2)", ("S", "B3"): "=LET(v_x,A2,v_x*2)"})
    assert user[("S", "A3")] == "=LET(v_x,A1,v_x*2)" and user[("S", "B3")] == "=LET(v_x,A2,v_x*2)"


def test_grid_and_covering_merges():
    assert S.grid(7, "B2:C5") == {"sheetId": 7, "startRowIndex": 1, "endRowIndex": 5, "startColumnIndex": 1,
                                  "endColumnIndex": 3}
    assert S.grid(7, "$D$4")["endColumnIndex"] == 4
    merge = {"sheetId": 7, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 3}
    assert S.covering([merge], {(0, 1)}) == [merge]   # B1 lies under the merge A1:C1: a write there would be lost
    assert S.covering([merge], {(0, 0)}) == []        # its first cell takes the value
    assert S.covering([merge], {(1, 1)}) == []


class Call:
    def __init__(self, log, kind, kw, result=None):
        self.log, self.kind, self.kw, self.result = log, kind, kw, result

    def execute(self):
        if self.kind != "get":
            self.log.append((self.kind, self.kw["body"]))
        return self.result


class FakeSheets:
    """Records batchUpdate and values.batchUpdate bodies; get() answers with the sheets given."""

    def __init__(self, sheets):
        self.sheets, self.log = sheets, []

    def spreadsheets(self):
        return self

    def values(self):
        return Values(self.log)

    def get(self, **kw):
        return Call(self.log, "get", kw, {"sheets": self.sheets})

    def batchUpdate(self, **kw):  # noqa: N802 - the API's name
        return Call(self.log, "structure", kw)


class Values:
    def __init__(self, log):
        self.log = log

    def batchUpdate(self, **kw):  # noqa: N802
        return Call(self.log, "values", kw)


def test_apply_writes_in_the_oracles_order(monkeypatch):
    monkeypatch.setattr(S.time, "sleep", lambda s: None)
    under = {"sheetId": 1, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 2}
    fake = FakeSheets([{"properties": {"sheetId": 1, "title": "S"}, "merges": [under]},
                       {"properties": {"sheetId": 2, "title": "Old"}}])
    unmerged = S.apply(fake, "sid", {("S", "B1"): "=A1*2", ("S", "C9"): ""}, {("S", "D4"): 9},
                       [("deleteSheet", "Old"), ("unmerge", "S", "A5:B5"), ("merge", "S", "A6:B6"),
                        ("deleteSheet", "Not there")])
    assert unmerged == ["S!A1:B1"]  # B1 is written and lay under the merge A1:B1
    kinds = [kind for kind, _ in fake.log]
    assert kinds == ["structure", "structure", "structure", "values", "values", "structure"]
    first = lambda body: next(iter(body["requests"][0]))  # noqa: E731
    assert [first(body) for kind, body in fake.log if kind == "structure"] == \
        ["deleteSheet", "unmergeCells", "unmergeCells", "mergeCells"]
    writes = [body for kind, body in fake.log if kind == "values"]
    assert writes[0] == {"valueInputOption": "RAW", "data": [{"range": "'S'!D4", "values": [[9]]}]}
    assert writes[1]["valueInputOption"] == "USER_ENTERED"
    assert writes[1]["data"] == [{"range": "'S'!B1", "values": [["=A1*2"]]}, {"range": "'S'!C9", "values": [[""]]}]


def test_values_xlsx_keeps_texts_and_error_codes(tmp_path):
    path = S.values_xlsx({("S", "A1"): 3, ("S", "A2"): "#DIV/0! (Function DIVIDE parameter 2 cannot be zero.)",
                          ("S", "A3"): "=== total ===", ("T", "B2"): True}, tmp_path / "v.xlsx", ["S"])
    wb = openpyxl.load_workbook(path, data_only=True)
    assert wb.sheetnames == ["S", "T"]
    assert [wb["S"][c].value for c in ("A1", "A2", "A3")] == [3, "#DIV/0!", "=== total ==="]
    assert wb["T"]["B2"].value is True


def test_grade_uses_the_benchmark_grader_by_value(tmp_path):
    inp = book(tmp_path / "input.xlsx", {"S": {"A1": 1, "A2": 2, "A3": 99, "A4": 5}})
    gold = book(tmp_path / "golden.xlsx", {"S": {"A1": 1, "A2": 2, "A3": 3, "A4": 5}})
    good = S.values_xlsx({("S", "A1"): 1, ("S", "A2"): 2, ("S", "A3"): 3, ("S", "A4"): 5}, tmp_path / "good.xlsx",
                         ["S"])
    g = S.grade(inp, gold, gold, good, "'S'!A1:A4")
    assert g["pass"] and (g["correct"], g["total"]) == (4, 4) and g["modification"] == {"correct": 1, "total": 1}
    g = S.grade(inp, gold, gold, inp, "'S'!A1:A4")  # the unchanged input
    assert not g["pass"] and g["failed_cells"] == ["S!A3"]


def result(ok, expected, **extra):
    return {"expected_pass": expected, "grade": {"pass": ok}, **extra}


def test_verdict_rules():
    solved = {"formulas": result(True, True), "edits": result(True, True), "unchanged": result(False, False)}
    assert S.verdict(solved) is None
    assert S.verdict({}) == "no results"
    assert S.verdict({**solved, "edits": result(False, True)}) == "edits failed (expected pass)"
    assert S.verdict({**solved, "unchanged": result(True, False)}) == "unchanged passed (expected fail)"
    # the planted error is not visible by value: the engine's own unchanged input passes too
    assert S.verdict({**solved, "unchanged": result(True, False, engine_unchanged_pass=True)}) is None
    # the formulas-only fix misses typed constants: fine when only those cells fail, or when edits passes
    assert S.verdict({**solved, "formulas": result(False, True, constants_only=True)}) is None
    assert S.verdict({**solved, "formulas": result(False, True, constant_cells=3)}) is None
    assert S.verdict({"formulas": result(False, True, constant_cells=3), "edits": result(False, True)}) == \
        "formulas failed (expected pass)"
    assert S.verdict({**solved, "formulas": result(False, True)}) == "formulas failed (expected pass)"
    # a variant that could not run is a reason, unless it does not apply to the task
    assert S.verdict({**solved, "blank-tables": {"status": "not applicable (no Data Table)"}}) is None
    assert S.verdict({**solved, "blank-tables": {"status": "copy failed"}}) == "blank-tables: copy failed"
    assert S.verdict({**solved, "blank-tables": result(True, False)}) == "blank-tables passed (expected fail)"


def gated_run(tmp_path, monkeypatch, outcome, with_golden=True, solve_test=False, gated=True):
    """A Run after the edit test, with one Debugging task whose input and golden both have Sheets; solve_task is
    replaced by `outcome` (a result dict, or an exception to raise)."""
    import json
    from types import SimpleNamespace

    import gsheets.convert.google as G
    from gsheets.pipeline import run as R

    (tmp_path / "Debugging").mkdir(exist_ok=True)
    (tmp_path / "Debugging" / "dataset.json").write_text(json.dumps([{
        "id": "05_03", "spreadsheet_path": "spreadsheet/M/in.xlsx", "golden_response_path": "spreadsheet/M/gold.xlsx",
        "answer_position": "'S'!A1:A4", "instruction": "fix it"}]), encoding="utf-8")
    inp, gold = "Debugging/spreadsheet/M/in.xlsx", "Debugging/spreadsheet/M/gold.xlsx"
    r = R.Run.__new__(R.Run)
    r.a = SimpleNamespace(solve_test=solve_test, parent_folder="parent", data_root=tmp_path)
    r.name, r.dir, r.eng = "t", tmp_path / "run", SimpleNamespace(name="fake")
    r.known = {"solve_gate": {inp: "accepted on the solve test"}} if gated else {}
    r.items = {inp: {"cat": "Debugging", "kind": "input", "ids": ["05_03"], "golden": gold}}
    if with_golden:
        r.items[gold] = {"cat": "Debugging", "kind": "golden", "ids": ["05_03"], "inputs": [inp]}
    r.res = {k: {"status": None, "reasons": [], "sheet": f"sheet-{n}"} for n, k in enumerate(r.items)}
    r.excel_src = {k: tmp_path / k for k in r.items}
    r.services = lambda: (None, None)
    calls = []

    def fake_solve(*args, **kw):
        calls.append(args)
        if isinstance(outcome, Exception):
            raise outcome
        return outcome

    monkeypatch.setattr(G, "ensure_folder", lambda drive, name, parent: f"{parent}/{name}")
    monkeypatch.setattr(S, "solve_task", fake_solve)
    r.solve()
    return r, inp, gold, calls


def outcome(verdict=None, ceiling=True):
    return {"verdict": verdict, "pass": ceiling and verdict is None, "ceiling": {"pass": ceiling, "msg": "A3 differs"}}


def test_run_gates_listed_inputs_on_the_solve_test(tmp_path, monkeypatch):
    r, inp, gold, calls = gated_run(tmp_path, monkeypatch, outcome())
    assert r.res[inp]["status"] is None and r.res[inp]["solve"] == {"05_03": "ok"}
    assert r.res[gold]["solve"] == {"05_03": "ok"}
    assert calls[0][3:6] == ("parent/solve_test", "05_03", "'S'!A1:A4")  # the Drive work folder, the task, its range


def test_run_fails_the_input_on_a_bad_verdict_and_the_golden_on_its_ceiling(tmp_path, monkeypatch):
    r, inp, gold, _ = gated_run(tmp_path, monkeypatch, outcome("edits failed (expected pass)"))
    assert r.res[inp]["status"] == "failed" and "edits failed" in r.res[inp]["reasons"][0]
    assert r.res[gold]["status"] is None
    r, inp, gold, _ = gated_run(tmp_path, monkeypatch, outcome(ceiling=False))
    assert r.res[gold]["status"] == "failed" and "graded as the answer fails" in r.res[gold]["reasons"][0]
    assert r.res[inp]["status"] is None  # held with its golden by the next step
    r, inp, gold, _ = gated_run(tmp_path, monkeypatch, RuntimeError("quota"))
    assert r.res[inp]["status"] == "failed" and "RuntimeError: quota" in r.res[inp]["reasons"][0]


def test_run_needs_the_golden_for_a_gated_input_and_skips_other_inputs(tmp_path, monkeypatch):
    r, inp, _, calls = gated_run(tmp_path, monkeypatch, outcome(), with_golden=False)
    assert not calls and r.res[inp]["status"] == "failed" and "golden is not in this run" in r.res[inp]["reasons"][0]
    r, inp, _, calls = gated_run(tmp_path, monkeypatch, outcome(), gated=False)
    assert not calls and r.res[inp]["status"] is None and "solve" not in r.res[inp]  # not listed, not asked for
    r, inp, _, calls = gated_run(tmp_path, monkeypatch, outcome(), gated=False, solve_test=True)
    assert len(calls) == 1 and r.res[inp]["solve"] == {"05_03": "ok"}  # --solve-test: every task
