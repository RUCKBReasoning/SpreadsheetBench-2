"""The pipeline's local parts: xlsx patching, task selection, fix-row planning, comparison, alignment.
No Google calls and no spreadsheet engine (the alignment uses an in-memory fake of the Sheets helpers)."""

import csv
import json
import zipfile
from pathlib import Path

import openpyxl
import pytest

from gsheets.engine import xlsxpatch
from gsheets.pipeline import align as A
from gsheets.pipeline import fix, source
from gsheets.pipeline.compare import choose_edits, classify, compare, same


def book(path, cells, iterate=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for a1, v in cells.items():
        ws[a1] = v
    wb.calculation.iterate = iterate
    wb.save(path)
    return path


def shared_book(path):
    """B1:B3 = A1:A3 * 2 as one shared formula (openpyxl writes none, so build the XML by hand)."""
    book(path, {"A1": 1, "A2": 2, "A3": 3, "B1": "=A1*2"})
    with zipfile.ZipFile(path) as z:
        items = {i.filename: z.read(i.filename) for i in z.infolist()}
    xml = items["xl/worksheets/sheet1.xml"].decode()
    xml = xml.replace('<c r="B1"><f>A1*2</f><v /></c>', '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f></c>')
    xml = xml.replace('<c r="A2" t="n"><v>2</v></c>', '<c r="A2" t="n"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c>')
    xml = xml.replace('<c r="A3" t="n"><v>3</v></c>', '<c r="A3" t="n"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c>')
    items["xl/worksheets/sheet1.xml"] = xml.encode()
    with zipfile.ZipFile(path, "w") as z:
        for k, v in items.items():
            z.writestr(k, v)
    return path


def formula(path, a1, sheet="S"):
    return openpyxl.load_workbook(path)[sheet][a1].value


# ------------------------------------------------------------------ xlsxpatch
def test_set_cells_formula_value_and_new_cell(tmp_path):
    src = book(tmp_path / "a.xlsx", {"A1": 1, "A2": "=A1+1", "C5": "x"})
    xlsxpatch.set_cells(src, tmp_path / "b.xlsx", [
        {"sheet": "S", "cell": "A2", "formula": "=IFERROR(A1*3,0)"},
        {"sheet": "S", "cell": "A1", "value": 2.5},
        {"sheet": "S", "cell": "B5", "value": "new"},     # missing cell, existing row
        {"sheet": "S", "cell": "D9", "formula": "=A1"},   # missing row
    ])
    out = tmp_path / "b.xlsx"
    assert formula(out, "A2") == "=IFERROR(A1*3,0)"
    assert formula(out, "A1") == 2.5
    assert formula(out, "B5") == "new" and formula(out, "C5") == "x"
    assert formula(out, "D9") == "=A1"
    assert formula(src, "A2") == "=A1+1"  # the source is untouched


def test_set_cells_expands_a_shared_formula_master(tmp_path):
    src = shared_book(tmp_path / "s.xlsx")
    assert formula(src, "B3") == "=A3*2"
    xlsxpatch.set_cells(src, src, [{"sheet": "S", "cell": "B1", "formula": "=A1*10"}])
    assert [formula(src, c) for c in ("B1", "B2", "B3")] == ["=A1*10", "=A2*2", "=A3*2"]


def test_set_calc_round_trip(tmp_path):
    src = book(tmp_path / "a.xlsx", {"A1": 1})
    xlsxpatch.set_calc(src, src, True, 100, 0.001)
    assert xlsxpatch.calc_settings(src) == (True, 100, 0.001)
    xlsxpatch.set_calc(src, src, False, 50, 0.01)
    assert xlsxpatch.calc_settings(src) == (False, 50, 0.01)


def test_set_cells_refuses_unknown_sheet(tmp_path):
    src = book(tmp_path / "a.xlsx", {"A1": 1})
    with pytest.raises(xlsxpatch.PatchError):
        xlsxpatch.set_cells(src, src, [{"sheet": "Nope", "cell": "A1", "value": 1}])


# ------------------------------------------------------------------ source
def dataset(root):
    cat = root / "Template"
    for p in ("spreadsheet/01_x/01_01_input.xlsx", "spreadsheet/01_x/01_01_golden.xlsx",
              "spreadsheet/02_y/02_01_input.xlsx", "spreadsheet/02_y/02_01_golden.xlsx"):
        (cat / p).parent.mkdir(parents=True, exist_ok=True)
        book(cat / p, {"A1": 1})
    rows = [{"id": "01_01", "spreadsheet_path": "spreadsheet/01_x/01_01_input.xlsx",
             "golden_response_path": "spreadsheet/01_x/01_01_golden.xlsx"},
            {"id": "02_01", "spreadsheet_path": "spreadsheet/02_y/02_01_input.xlsx",
             "golden_response_path": "spreadsheet/02_y/02_01_golden.xlsx"}]
    (cat / "dataset.json").write_text(json.dumps(rows))
    return root


def test_select_ids_only_and_pairs(tmp_path):
    root = dataset(tmp_path)
    assert len(source.select(root)) == 4
    two = source.select(root, ids=["01_01"])
    assert sorted(two) == ["Template/spreadsheet/01_x/01_01_golden.xlsx", "Template/spreadsheet/01_x/01_01_input.xlsx"]
    assert two["Template/spreadsheet/01_x/01_01_input.xlsx"]["golden"] == "Template/spreadsheet/01_x/01_01_golden.xlsx"
    one = source.select(root, only="02_01_golden")  # a file regex keeps just that file
    assert list(one) == ["Template/spreadsheet/02_y/02_01_golden.xlsx"]
    both = source.select(root, only="^Template/02_01$")  # Category/id brings both files
    assert len(both) == 2


# ------------------------------------------------------------------ fix rows
def row(**kw):
    base = dict(id="R1", file="Template/x.xlsx", sheet="S", cell="A2", old_formula="", new_formula="", flag="",
                reason="", status="applied", note="")
    return {**base, **kw}


def test_plan_applied_already_and_mismatch(tmp_path):
    src = book(tmp_path / "a.xlsx", {"A1": 1, "A2": "=A1+1", "A3": "=A1"})
    edits, calc, res = fix.plan(src, [
        row(id="apply", cell="A2", old_formula="=A1+1", new_formula="=IFERROR(A1+1,0)"),
        row(id="done", cell="A3", old_formula="=A1*9", new_formula="=A1"),
        row(id="bad", cell="A1", old_formula="7", new_formula="8"),
        row(id="calc", sheet="", cell="(calcPr)", old_formula="iterate=0 count=100 delta=0.001",
            new_formula="iterate=1 count=100 delta=0.001"),
    ])
    st = {r["id"]: r["status"] for r in res}
    assert st["apply"] == "applied" and st["done"] == "already applied" and st["bad"].startswith("mismatch")
    assert st["calc"] == "applied" and calc == (True, 100, 0.001)
    assert edits == [{"sheet": "S", "cell": "A2", "formula": "=IFERROR(A1+1,0)"}]


def test_plan_keeps_the_settings_of_a_workbook_that_already_iterates(tmp_path):
    src = book(tmp_path / "a.xlsx", {"A1": 1})
    xlsxpatch.set_calc(src, src, True, 1000, 1e-07)
    _, calc, res = fix.plan(src, [row(id="calc", sheet="", cell="(calcPr)", old_formula="iterate=0 count=100 delta=0.0001",
                                      new_formula="iterate=1 count=100 delta=0.0001")])
    assert res[0]["status"] == "already applied" and calc is None


def test_plan_changes_the_tolerance_of_an_iterating_workbook(tmp_path):
    src = book(tmp_path / "a.xlsx", {"A1": 1})
    xlsxpatch.set_calc(src, src, True, 100, 0.001)
    tighter = row(id="calc", sheet="", cell="(calcPr)", old_formula="iterate=1 count=100 delta=0.001",
                  new_formula="iterate=1 count=1000 delta=0.0000001")
    _, calc, res = fix.plan(src, [tighter])
    assert res[0]["status"] == "applied" and calc == (True, 1000, 1e-07)
    xlsxpatch.set_calc(src, src, True, 50, 0.01)  # neither the old nor the new settings: another version of the file
    assert fix.plan(src, [tighter])[2][0]["status"].startswith("mismatch")


class PatchEngine:
    """The engine's rebuild as an xlsx patch: what fix_file hands over is recorded, nothing is recalculated."""
    name = "patch"

    def __init__(self):
        self.calls = []

    def rebuild(self, src, dst, edits, calc=None, timeout=0):
        self.calls.append((edits, calc))
        xlsxpatch.copy(src, dst)
        if edits:
            xlsxpatch.set_cells(dst, dst, edits)
        if calc is not None:
            xlsxpatch.set_calc(dst, dst, *calc)
        return {}


STANDARD = (True, *fix.ITERATION)


def test_fix_file_gives_an_iterating_workbook_the_standard_count_and_delta(tmp_path):
    eng = PatchEngine()
    src = book(tmp_path / "a.xlsx", {"A1": 1, "A2": "=A1+1"})
    xlsxpatch.set_calc(src, src, True, 100, 0.001)  # Excel's defaults: no fix row names this workbook
    res = fix.fix_file(eng, src, tmp_path / "out" / "a.xlsx", [])
    assert res["status"] == "ok" and xlsxpatch.calc_settings(tmp_path / "out" / "a.xlsx") == STANDARD
    assert [r["id"] for r in res["rows"]] == ["iteration-standard"] and res["rows"][0]["status"] == "applied"
    assert eng.calls == []  # two attributes of the file: nothing to rebuild
    assert xlsxpatch.calc_settings(src) == (True, 100, 0.001)  # the source is not touched
    again = fix.fix_file(eng, tmp_path / "out" / "a.xlsx", tmp_path / "out2" / "a.xlsx", [])
    assert again == {"status": "ok", "rows": []}  # at the standard already


def test_fix_file_leaves_a_workbook_that_does_not_iterate(tmp_path):
    eng = PatchEngine()
    src = book(tmp_path / "a.xlsx", {"A1": 1})
    res = fix.fix_file(eng, src, tmp_path / "out" / "a.xlsx", [])
    assert res == {"status": "ok", "rows": []} and eng.calls == []
    assert not xlsxpatch.calc_settings(tmp_path / "out" / "a.xlsx")[0]


def test_fix_file_switches_iteration_on_at_the_standard(tmp_path):
    eng = PatchEngine()
    src = book(tmp_path / "a.xlsx", {"A1": 1})
    on = row(id="calc", sheet="", cell="(calcPr)", old_formula="iterate=0 count=100 delta=0.0001",
             new_formula="iterate=1 count=100 delta=0.0001")  # a row written with another count and delta
    res = fix.fix_file(eng, src, tmp_path / "out" / "a.xlsx", [on])
    assert res["status"] == "ok" and [r["id"] for r in res["rows"]] == ["calc"]
    assert eng.calls == [([], STANDARD)]  # switched on: the engine recalculates, with the standard settings
    assert xlsxpatch.calc_settings(tmp_path / "out" / "a.xlsx") == STANDARD


def test_fix_file_rebuilds_an_edited_iterating_workbook_at_the_standard(tmp_path):
    eng = PatchEngine()
    src = book(tmp_path / "a.xlsx", {"A1": 1, "A2": "=A1+1"})
    xlsxpatch.set_calc(src, src, True, 100, 0.0001)
    edit = row(id="e", cell="A2", old_formula="=A1+1", new_formula="=IFERROR(A1+1,0)")
    res = fix.fix_file(eng, src, tmp_path / "out" / "a.xlsx", [edit])
    assert res["status"] == "ok" and {r["id"] for r in res["rows"]} == {"e", "iteration-standard"}
    assert eng.calls == [([{"sheet": "S", "cell": "A2", "formula": "=IFERROR(A1+1,0)"}], STANDARD)]


def test_formulas_reads_array_formulas_and_data_tables_as_text(tmp_path):
    from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 1
    ws["B1"] = ArrayFormula("B1:B2", "=TRANSPOSE(A1:A2)")
    ws["C1"] = DataTableFormula(ref="C1:D2", dt2D=True, r1="A1", r2="A2")
    ws["E1"] = "=A1+1"
    p = tmp_path / "a.xlsx"
    wb.save(p)
    first, second = fix.formulas(p), fix.formulas(p)
    assert first == second  # two loads of the same file agree: nothing reads as changed
    assert first[("S", "B1")] == "=TRANSPOSE(A1:A2) [array B1:B2]"
    assert first[("S", "C1")].startswith("<DataTable ") and "r1=A1" in first[("S", "C1")]
    assert first[("S", "E1")] == "=A1+1"


def test_load_rows_skips_rejected(tmp_path):
    p = tmp_path / "edits.csv"
    with open(p, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(row()))
        w.writeheader()
        w.writerow(row(id="a"))
        w.writerow(row(id="b", status="rejected"))
    assert [r["id"] for r in fix.load_rows(p)["Template/x.xlsx"]] == ["a"]


def test_shipped_fix_rows_are_well_formed():
    if not (fix.FIXES / "edits.csv").exists():
        pytest.skip("no fix rows shipped yet (synced from the conversion)")
    rows = [r for rs in fix.load_rows().values() for r in rs]
    assert rows, "gsheets/pipeline/fixes/edits.csv is empty"
    for r in rows:
        assert r["file"].split("/")[0] in ("Debugging", "Financial_Model", "Template"), r["id"]
        assert r["cell"] == "(calcPr)" or (r["sheet"] and r["new_formula"]), r["id"]
        if r["cell"] == "(calcPr)":
            assert fix.parse_calc(r["new_formula"])[0] is True, r["id"]


# ------------------------------------------------------------------ comparison
def test_same_and_classify():
    assert same(1.0, 1.0 + 1e-12) and same("#DIV/0! (Function DIVIDE)", "#DIV/0!") and not same(1, 2)
    cells = [("S", f"A{n}") for n in range(1, 6)]
    _, rows = compare(cells,
                      dict(zip(cells, (0.0, "#REF!", 0, -1.8e-12, 0.5))),
                      dict(zip(cells, (5e-8, "#ERROR!", None, "Yes", "Yes"))),
                      dict(zip(cells, ("=B1", "=X", "=C1", '=IF(B1=B2,"Yes",B2-B1)', "=D1"))), "t")
    kinds = {r["cell"]: r["kind"] for r in classify(rows)}
    # A4: a balance check that lands on either side of an exact comparison by float residue; A5: a real difference
    assert kinds == {"A1": "float_noise", "A2": "error_code", "A3": "blank_vs_zero", "A4": "float_noise",
                     "A5": "type/blank"}


def test_slug_is_short_and_unique():
    from gsheets.pipeline.common import slug
    a = slug("Debugging/spreadsheet/Excel Debugging Model #7/Corrupted Files/Errors - Corrupted Model.xlsx")
    assert a == "Debugging__M7__CF__Errors_-_Corrupted_Model"
    assert slug("Debugging/spreadsheet/Excel Debugging Model #7/Golden Model.xlsx") == "Debugging__M7__Golden_Model"
    assert slug("Template/spreadsheet/13_x/13_07_input.xlsx") == "Template__13_x__13_07_input"


def test_choose_edits_skips_switches_years_and_dates():
    formulas = {("S", "B1"): "=A1+A2+A3+A4+A5", ("S", "B2"): "=A1*A5"}
    values = {("S", "A1"): 1, ("S", "A2"): 2025, ("S", "A3"): 45000, ("S", "A4"): 12.5, ("S", "A5"): 300.0}
    picked = {(e["sheet"], e["cell"]) for e in choose_edits(formulas, values)}
    assert picked == {("S", "A4"), ("S", "A5")}


# ------------------------------------------------------------------ alignment
class Fake:
    """{sid: {(tab, a1): formula}}; a filled reference keeps its number, an empty one is blank (as in Sheets)."""

    def __init__(self, books):
        self.books = books

    def read(self, sheets, sid, render="UNFORMATTED_VALUE", only=None):
        cells = {k: v for k, v in self.books[sid].items() if only is None or k[0] in only}
        if render == "FORMULA":
            return dict(cells)
        out = {}
        for k, f in cells.items():
            if isinstance(f, str) and f.startswith("=IF(ISBLANK("):
                out[k] = 0
            elif not (isinstance(f, str) and f.startswith("=")):
                out[k] = f
        return out

    def write(self, sheets, sid, cells):
        self.books[sid].update(cells)


@pytest.fixture
def fake(monkeypatch):
    import gsheets.convert.google as G
    f = Fake({"in1": {("S", "B2"): "=IF(ISBLANK(A1),0,A1)"},
              "gold": {("S", "B2"): "=A1", ("S", "A1"): 5, ("S", "C3"): "=SUM(A1)"},
              "in2": {("S", "B2"): "=+A1", ("S", "C3"): "=A1"}})
    monkeypatch.setattr(G, "read_sheets", f.read)
    monkeypatch.setattr(G, "write_formulas", f.write)
    monkeypatch.setattr(A, "settled", lambda sheets, sid, only: f.read(None, sid, only=only))
    monkeypatch.setattr(A, "head_revision", lambda drive, sid: f"rev-{sid}")
    return f


def test_align_wraps_logs_and_undoes(fake, tmp_path):
    assert A.project_of("Debugging/spreadsheet/Model #3/Corrupted Files/x") == "Debugging/spreadsheet/Model #3"
    groups = {"C/spreadsheet/P": {"C/spreadsheet/P/in1": "in1", "C/spreadsheet/P/gold": "gold",
                                  "C/spreadsheet/P/in2": "in2"}}
    A.harmonise(None, None, groups, tmp_path)
    assert fake.books["gold"][("S", "B2")] == "=IF(ISBLANK(A1),0,A1)"
    assert fake.books["in2"][("S", "B2")] == "=IF(ISBLANK(A1),0,A1)"
    assert fake.books["in2"][("S", "C3")] == "=A1"  # no sibling wraps C3
    rows = [json.loads(x) for x in (tmp_path / "changes.jsonl").read_text().splitlines()]
    assert {(r["sheet_id"], r["old"]) for r in rows} == {("gold", "=A1"), ("in2", "=+A1")}
    assert (tmp_path / "CHANGELOG.md").exists()
    A.undo(None, tmp_path)
    assert fake.books["gold"][("S", "B2")] == "=A1" and fake.books["in2"][("S", "B2")] == "=+A1"


def test_align_dry_run_writes_nothing(fake, tmp_path):
    groups = {"C/spreadsheet/P": {"C/spreadsheet/P/in1": "in1", "C/spreadsheet/P/gold": "gold"}}
    A.harmonise(None, None, groups, tmp_path, dry_run=True)
    assert fake.books["gold"][("S", "B2")] == "=A1"
    assert not (tmp_path / "changes.jsonl").exists()


# ------------------------------------------------------------------ iteration setting of converted Sheets
class FakeSettings:
    """{sid: (maxIterations, threshold) or None} and {sid: {(tab, a1): value}}; `recalc` names Sheets whose values
    change when their setting is written (which Sheets does not do: the guard under test)."""

    def __init__(self, settings, values, recalc=()):
        self.settings, self.values, self.recalc, self.writes = settings, values, dict(recalc), []

    def write(self, sheets, sid, setting):
        self.settings[sid] = tuple(setting)
        self.writes.append((sid, tuple(setting)))
        if sid in self.recalc and tuple(setting) == fix.ITERATION:
            self.values[sid] = {**self.values[sid], **self.recalc[sid]}


@pytest.fixture
def settings(monkeypatch):
    from gsheets.pipeline import iteration as I
    f = FakeSettings({"in": (100, 0.001), "gold": (100, 0.0001), "plain": None, "done": fix.ITERATION},
                     {s: {("S", "A1"): 10.0, ("S", "A2"): 2e-9, ("S", "B9"): 5.0} for s in ("in", "gold", "plain", "done")})
    monkeypatch.setattr(I, "write_setting", f.write)
    monkeypatch.setattr(I, "read_setting", lambda sheets, sid: f.settings[sid])
    monkeypatch.setattr(I, "read_values", lambda sheets, sid: dict(f.values[sid]))
    monkeypatch.setattr(I, "settle", lambda sheets, sid: dict(f.values[sid]))
    monkeypatch.setattr(I, "first_title", lambda sheets, sid: "S")
    monkeypatch.setattr(I, "head_revision", lambda drive, sid: f"rev-{sid}")
    monkeypatch.setattr(I, "PACE", 0)
    return f


def _found(f, *sids):
    return {s: {"category": "C", "roles": {"golden" if s == "gold" else "input"}, "files": {f"C/spreadsheet/{s}.xlsx"},
                "tasks": {"01_01": "S!A1:A2"}, "setting": f.settings[s]} for s in sids}


def test_iteration_updates_only_sheets_that_iterate_with_another_setting(settings, tmp_path):
    from gsheets.pipeline import iteration as I
    status = I.update(None, None, _found(settings, "in", "gold", "plain", "done"), tmp_path)
    assert {s: r["state"] for s, r in status.items()} == {"in": "updated", "gold": "updated", "plain": "off",
                                                           "done": "standard"}
    assert settings.settings == {"in": fix.ITERATION, "gold": fix.ITERATION, "plain": None, "done": fix.ITERATION}
    assert status["in"]["cells_moved"] == 0 and status["in"]["setting"] == list(fix.ITERATION)
    assert json.loads((tmp_path / "status.json").read_text())["gold"]["state"] == "updated"
    rows = [json.loads(x) for x in (tmp_path / "changes.jsonl").read_text().splitlines()]
    assert [(r["action"], r["sheet_id"], r["old"]["convergenceThreshold"]) for r in rows] == \
        [("set", "gold", 0.0001), ("set", "in", 0.001)]
    assert rows[0]["revision_before"] == "rev-gold" and rows[0]["new"] == {"maxIterations": 1000,
                                                                          "convergenceThreshold": 1e-07}
    assert I.undo(None, tmp_path) == 2
    assert settings.settings["in"] == (100, 0.001) and settings.settings["gold"] == (100, 0.0001)
    assert I.undo(None, tmp_path) == 0  # the record's last line of each Sheet is the undo


def test_iteration_dry_run_writes_nothing(settings, tmp_path):
    from gsheets.pipeline import iteration as I
    status = I.update(None, None, _found(settings, "in", "plain"), tmp_path, dry_run=True)
    assert status["in"]["state"] == "update" and status["in"]["setting"] == [100, 0.001]
    assert settings.writes == [] and not (tmp_path / "changes.jsonl").exists()


def test_iteration_puts_the_old_setting_back_when_a_graded_cell_moves(settings, tmp_path):
    from gsheets.pipeline import iteration as I
    # "in": a graded cell moves beyond the grader's tolerance. "gold": only an ungraded cell and a near-zero residue.
    settings.recalc = {"in": {("S", "A1"): 12.0}, "gold": {("S", "B9"): 7.0, ("S", "A2"): -3e-10}}
    status = I.update(None, None, _found(settings, "in", "gold"), tmp_path)
    assert status["in"]["state"] == "problem" and "S!A1" in status["in"]["problem"]
    assert settings.settings["in"] == (100, 0.001)  # set back
    assert status["gold"]["state"] == "updated" and status["gold"]["cells_moved"] == 2
    assert status["gold"]["graded_cells_moved"] == 0 and settings.settings["gold"] == fix.ITERATION
    actions = [json.loads(x)["action"] for x in (tmp_path / "changes.jsonl").read_text().splitlines()]
    assert actions == ["set", "set", "restored"]
    assert I.undo(None, tmp_path) == 1  # only the Sheet that kept the new setting


def test_iteration_puts_the_old_setting_back_when_the_values_cannot_be_read(settings, tmp_path, monkeypatch):
    from gsheets.pipeline import iteration as I

    def fail(sheets, sid):
        raise TimeoutError("no answer")
    monkeypatch.setattr(I, "settle", fail)
    status = I.update(None, None, _found(settings, "in"), tmp_path)
    assert status["in"]["state"] == "problem" and "values not read back" in status["in"]["problem"]
    assert settings.settings["in"] == (100, 0.001) and settings.writes == [("in", fix.ITERATION), ("in", (100, 0.001))]


def test_iteration_drift_counts_what_the_grader_would_call_different():
    from gsheets.pipeline import iteration as I
    old = {("S", "A1"): 100.0, ("S", "A2"): -6.1e-13, ("S", "A3"): 2304.051250858, ("S", "A4"): 50.0,
           ("S", "A5"): "#REF!", ("S", "A6"): "Revenue", ("S", "B1"): 7.0, ("S", "B2"): 1.0,
           ("S", "A7"): "#NUM!", ("S", "A8"): "#N/A"}
    new = {("S", "A1"): 100.0004, ("S", "A2"): 0, ("S", "A3"): 2304.0512508583693, ("S", "A4"): 52.0,
           ("S", "A5"): 12.0, ("S", "A6"): "Revenues", ("S", "B1"): 7.0, ("S", "B2"): 1.5,
           ("S", "A7"): "#NUM! (POWER evaluates to an imaginary number.)", ("S", "A8"): "#N/A ()"}
    d = I.drift(old, new, {("s", f"A{i}") for i in range(1, 9)})
    assert d["compared"] == 9  # numbers and errors (the same error read back with an explanation is the same)
    assert d["moved"] == 3  # A1 (4 parts in a million), A4 and B2; A3 is the export's rounding, A2 a zero residue
    assert d["beyond_tolerance"] == 3 and d["graded_beyond_tolerance"] == ["S!A4", "S!A5"]  # B2 is not graded
    assert d["largest"][0][0] == "S!B2"


def test_iteration_verify_compares_logged_sheets_with_their_revision(settings, tmp_path, monkeypatch):
    from gsheets import manifest
    from gsheets.pipeline import iteration as I
    I.update(None, None, _found(settings, "in", "gold"), tmp_path)
    monkeypatch.setattr(manifest, "load", lambda cat, data_root=None: {"tasks": {"01_01": {"answer_position": "S!A1:A2"}}})
    before = {s: dict(v) for s, v in settings.values.items()}
    monkeypatch.setattr(I, "revision_values", lambda drive, sid, rev: before[sid])
    settings.values["in"][("S", "A1")] = 10.0000000001  # a loop settling further: last digits
    settings.values["gold"][("S", "A1")] = 12.0         # a graded value that really moved
    result = I.verify(None, None, tmp_path)
    assert result["in"]["moved"] == 0 and result["in"]["graded_beyond_tolerance"] == []
    assert result["gold"]["graded_beyond_tolerance"] == ["S!A1"] and result["gold"]["revision_before"] == "rev-gold"
    assert json.loads((tmp_path / "verify.json").read_text())["gold"]["beyond_tolerance"] == 1
    I.undo(None, tmp_path)
    assert I.verify(None, None, tmp_path) == {}  # nothing is left with the new setting


def test_stored_formula_prefixes_new_functions():
    assert xlsxpatch.stored_formula("=LET(x,A1,x*2)") == "_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)"
    assert xlsxpatch.stored_formula("=IFERROR(SUM(A1:A3),0)") == "IFERROR(SUM(A1:A3),0)"
    assert xlsxpatch.stored_formula("=XLOOKUP(A1,B:B,C:C)") == "_xlfn.XLOOKUP(A1,B:B,C:C)"
    # a call of a LET-bound LAMBDA is a parameter name, not a new function
    assert xlsxpatch.stored_formula("=LET(v_f,LAMBDA(v_x,v_x*2),v_f(A1))") == \
        "_xlfn.LET(_xlpm.v_f,_xlfn.LAMBDA(_xlpm.v_x,_xlpm.v_x*2),_xlpm.v_f(A1))"


def test_loop_order_keeps_each_loop_together():
    from gsheets.dt_rewrite.prepare import loop_order
    a1, a2, a3, a4 = (("S", f"A{n}") for n in range(1, 5))
    deps = {a1: set(), a2: {a1, a3}, a3: {a2}, a4: {a3}}  # A2 and A3 read each other
    assert loop_order({a1, a2, a3, a4}, deps) == ([a1, a2, a3, a4], [[a2, a3]])


# ------------------------------------------------------------------ recorded Data Table rewrites (tables.py)

def test_recorded_rewrites_own_first_then_same_model(tmp_path, monkeypatch):
    from gsheets.pipeline import tables as T
    monkeypatch.setattr(T, "STORE", tmp_path)
    golden = "Debugging/spreadsheet/Excel Debugging Model #2/Golden Model.xlsx"
    inp = "Debugging/spreadsheet/Excel Debugging Model #2/Corrupted Files/Errors - Corrupted Model.xlsx"
    other = "Debugging/spreadsheet/Excel Debugging Model #2/Corrupted Files/Double Counting - Corrupted Model.xlsx"
    copy = "Debugging/spreadsheet/Excel Debugging Model #2/Corrupted Files/Wrong Ranges - Corrupted Model.xlsx"
    far = "Debugging/spreadsheet/Excel Debugging Model #12/Golden Model.xlsx"
    for key, body in ((golden, "g"), (other, "o"), (copy, "o"), (far, "f")):
        T.recorded(key).write_text(body, encoding="utf-8")
    assert [p.read_text() for p in T.candidates(golden)] == ["g", "o"]  # own; Model #2 only; same content once
    assert [p.read_text() for p in T.candidates(inp)][0] in ("g", "o")
    assert "f" not in [p.read_text() for p in T.candidates(inp)]
    assert [p.read_text() for p in T.candidates(far)] == ["f"]


def test_reuse_takes_the_first_recorded_rewrite_that_passes(tmp_path, monkeypatch):
    from gsheets.pipeline import tables as T
    store, wd = tmp_path / "store", tmp_path / "wd"
    store.mkdir()
    wd.mkdir()
    monkeypatch.setattr(T, "STORE", store)
    key = "Financial_Model/spreadsheet/08_Project Seafood Model/08_Seafood_golden.xlsx"
    sib = "Financial_Model/spreadsheet/08_Project Seafood Model/08_01_Seafood_input.xlsx"
    T.recorded(key).write_text('{"bad": 1}', encoding="utf-8")
    T.recorded(sib).write_text('{"good": 1}', encoding="utf-8")
    src = book(tmp_path / "src.xlsx", {"A1": 1})
    (wd / "original.xlsx").write_bytes(src.read_bytes())
    (wd / "rewritten.xlsx").write_bytes(src.read_bytes())

    def fake_check(cmd, logfile, **kw):  # the check passes only for the sibling's rewrite
        good = "good" in (wd / "rewrite.json").read_text()
        (wd / "check.json").write_text(json.dumps({"pass": good}), encoding="utf-8")
        return 0
    monkeypatch.setattr(T, "run", fake_check)
    rw, used = T.reuse(key, wd, src, tmp_path)
    assert rw == wd / "rewritten.xlsx" and used == T.recorded(sib)
    T.record(key, wd)  # the passing rewrite becomes the file's own
    assert T.recorded(key).read_text() == '{"good": 1}'
    # an agent's rewrite in the folder is never overwritten
    (wd / "rewrite.json").write_text('{"agent": 1}', encoding="utf-8")
    assert T.reuse(key, wd, src, tmp_path) is None and (wd / "rewrite.json").read_text() == '{"agent": 1}'


def test_reuse_leaves_no_rewrite_when_none_passes(tmp_path, monkeypatch):
    from gsheets.pipeline import tables as T
    store, wd = tmp_path / "store", tmp_path / "wd"
    store.mkdir()
    wd.mkdir()
    monkeypatch.setattr(T, "STORE", store)
    key = "Template/spreadsheet/x/a.xlsx"
    T.recorded(key).write_text("{}", encoding="utf-8")
    monkeypatch.setattr(T, "run", lambda cmd, logfile, **kw: (wd / "check.json").write_text('{"pass": false}'))
    assert T.reuse(key, wd, tmp_path / "a.xlsx", tmp_path) is None
    assert not (wd / "rewrite.json").exists() and not (wd / "check.json").exists()


# ------------------------------------------------------------------ shared Drive sync (hf_sync.py)

def _sync_items():
    return {
        "Template/spreadsheet/a/g.xlsx": {"cat": "Template", "kind": "golden", "ids": ["1"],
                                          "inputs": ["Template/spreadsheet/a/i.xlsx"]},
        "Template/spreadsheet/a/i.xlsx": {"cat": "Template", "kind": "input", "ids": ["1"]},
        "Debugging/spreadsheet/M/g.xlsx": {"cat": "Debugging", "kind": "golden", "ids": ["2", "3"],
                                           "inputs": ["Debugging/spreadsheet/M/i2.xlsx", "Debugging/spreadsheet/M/i3.xlsx"]},
        "Debugging/spreadsheet/M/i2.xlsx": {"cat": "Debugging", "kind": "input", "ids": ["2"]},
        "Debugging/spreadsheet/M/i3.xlsx": {"cat": "Debugging", "kind": "input", "ids": ["3"]},
    }


def test_sync_groups_and_unchanged_carry_over():
    from gsheets.pipeline import hf_sync as S
    its = _sync_items()
    groups = S.plan_groups(its)
    assert list(groups) == ["Template/spreadsheet/a/g.xlsx", "Debugging/spreadsheet/M/g.xlsx"]  # Template first
    assert groups["Debugging/spreadsheet/M/g.xlsx"]["ids"] == ["2", "3"]
    prev = {g: {"status": "done", "run": f"old-{n}", "counts": {"passed": 2}} for n, g in enumerate(groups)}
    s = {"groups": groups, "changed": ["Debugging/spreadsheet/M/i3.xlsx"], "prev_groups": prev}
    assert S.carry_unchanged(s, its) == 1  # one input of the Debugging group changed: only Template carries over
    assert groups["Template/spreadsheet/a/g.xlsx"] == {"cat": "Template", "ids": ["1"], "status": "unchanged",
                                                       "run": "old-0", "counts": {"passed": 2}}
    assert groups["Debugging/spreadsheet/M/g.xlsx"]["status"] == "pending"
    # a first rebuild (no baseline: changed None) carries nothing
    assert S.carry_unchanged({"groups": S.plan_groups(its), "changed": None, "prev_groups": prev}, its) == 0


def test_sync_changed_files_ignores_json():
    from gsheets.pipeline import hf_sync as S
    old = {"Template/dataset.json": "a", "Template/spreadsheet/x.xlsx": "1", "Template/spreadsheet/y.xlsx": "1"}
    new = {"Template/dataset.json": "b", "Template/spreadsheet/x.xlsx": "2", "Template/spreadsheet/z.xlsx": "1"}
    assert S.changed_files(new, old) == ["Template/spreadsheet/x.xlsx", "Template/spreadsheet/y.xlsx",
                                         "Template/spreadsheet/z.xlsx"]


def test_sync_idle_waits_then_starts(tmp_path, monkeypatch):
    from gsheets.pipeline import hf_sync as S
    monkeypatch.setattr(S.C, "state_dir", tmp_path / "state")
    monkeypatch.setattr(S, "DATA_ROOT", tmp_path)
    row = {"id": "1", "spreadsheet_path": "input.xlsx", "golden_response_path": "golden.xlsx"}
    for cat in S.ORDER:
        folder = tmp_path / cat
        folder.mkdir()
        (folder / "dataset.json").write_text(json.dumps([row]))
        (folder / "input.xlsx").write_bytes(b"input")
        (folder / "golden.xlsx").write_bytes(b"gold")
    old, _, previous = S.local_snapshot()
    (tmp_path / "Template" / "input.xlsx").write_bytes(b"updated")
    target, _, current = S.local_snapshot()
    s = {"baseline": old, "baseline_files": previous, "stage": "idle", "groups": {"G": {"status": "done", "run": "r"}}}
    assert not S.st_idle(s, False) and s["stage"] == "idle"
    monkeypatch.setattr(S.C, "quiet_min", 0)
    assert not S.st_idle(s, True) and s["stage"] == "idle"
    assert S.st_idle(s, False)
    assert s["stage"] == "preflight" and s["target"] == target and s["changed"] == ["Template/input.xlsx"]
    assert s["prev_groups"] == {"G": {"status": "done", "run": "r"}}
    assert S.state()["stage"] == "preflight"
    s2 = {"baseline": target, "baseline_files": current, "stage": "idle"}
    (folder / "dataset.json").write_text(json.dumps([row], indent=2))
    assert not S.st_idle(s2, False) and s2["baseline"] != target and s2["stage"] == "idle"


def test_sync_marks_tasks_whose_sheet_was_not_rebuilt(tmp_path):
    from gsheets.pipeline import hf_sync as S
    its = _sync_items()
    (tmp_path / "Debugging").mkdir()
    (tmp_path / "Debugging" / "google_sheets.json").write_text(json.dumps(
        [{"id": "2", "input": "i2", "golden": "g"}, {"id": "3", "input": "i3", "golden": "g"}]), encoding="utf-8")
    (tmp_path / "manifest.json").write_text(json.dumps({"files": {}}), encoding="utf-8")
    res = {"Debugging/spreadsheet/M/g.xlsx": {"status": "passed"}, "Debugging/spreadsheet/M/i2.xlsx":
           {"status": "passed"}, "Debugging/spreadsheet/M/i3.xlsx": {"status": "failed"}}
    assert S.mark_stale(tmp_path, res, its) == ["Debugging/3:input"]
    got = json.loads((tmp_path / "Debugging" / "google_sheets.json").read_text(encoding="utf-8"))
    assert got[1]["excel_changed_after_conversion"] == ["input"] and "excel_changed_after_conversion" not in got[0]
    import hashlib
    man = json.loads((tmp_path / "manifest.json").read_text(encoding="utf-8"))
    assert man["files"]["Debugging/google_sheets.json"] == hashlib.sha256(
        (tmp_path / "Debugging" / "google_sheets.json").read_bytes()).hexdigest()


def test_sync_lock_removes_a_dead_tick(tmp_path, monkeypatch):
    from gsheets.pipeline import hf_sync as S
    monkeypatch.setattr(S.C, "state_dir", tmp_path)
    S.C.lock.write_text(json.dumps({"pid": 999999}), encoding="utf-8")
    monkeypatch.setattr(S, "pid_alive", lambda pid: False)
    with S.Lock():
        assert json.loads(S.C.lock.read_text())["pid"] != 999999
    assert not S.C.lock.exists()
    S.C.lock.write_text(json.dumps({"pid": 1}), encoding="utf-8")
    monkeypatch.setattr(S, "pid_alive", lambda pid: True)
    with pytest.raises(SystemExit):  # a tick is running: this one leaves quietly
        with S.Lock():
            pass
