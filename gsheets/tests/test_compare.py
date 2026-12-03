"""The Sheets grader's rules, on hand-built Sheets API JSON (no Google access)."""

import pytest

from gsheets.grader import compare as C
from gsheets.tests.sheets_json import book, boolean, colored, error, num, text


# ------------------------------------------------------------------ values

@pytest.mark.parametrize("a,b,same", [
    (100.0, 100.9, True),            # within 1%
    (100.0, 102.0, False),
    (0, 1e-6, True),                 # absolute 1e-6 next to an exact zero, as evaluation/evaluation.py
    (-1e-6, 0, True),
    (0, 1.01e-6, False),
    (0.008, 0, False),
    (0, 0.02, False),
    (1.4210854715202004e-14, -1.4210854715202004e-14, True),  # both below 1e-6: residue around zero
    (-5.96e-8, -2.98e-8, True),
    (9e-7, -9e-7, True),
    (2e-6, 1e-6, False),             # above the band the 1% rule applies
    (1e-6, 5e-7, False),             # one side at the band's edge
    ("12.004", 12.0, True),          # numeric text is a number
    ("", None, True),
    (None, 0, True),                 # empty equals 0
    ("", 0.0, True),
    (True, 1, False),                # booleans only equal booleans
    (True, True, True),
    ("N/A", "#DIV/0!", True),        # not-meaningful placeholders
    ("NM", "—", True),
    ("  Revenue ", "Revenue", True),  # trimmed
    ("Revenue", "revenue", False),
    ("=SUM($A$1:A2)", "=sum(a1:a2)", True),
    ("abc", 0, False),
])
def test_values_match(a, b, same):
    assert C.values_match(a, b) is same


def test_shown_and_entered_values():
    assert C.shown_value(num(5, "=2+3")) == 5
    assert C.entered_value(num(5, "=2+3")) == "=2+3"
    assert C.shown_value(error()) == "#DIV/0!"
    assert C.shown_value({"effectiveValue": {"errorValue": {"type": "REF"}}}) == "#REF!"
    assert C.shown_value(None) is None and C.shown_value({}) is None
    assert C.shows_error(error()) and not C.shows_error(num(1))
    assert C.shows_error(text("#N/A"))


def test_font_rgb():
    assert C.font_rgb(num(1)) == "000000"
    assert C.font_rgb(colored(num(1), rgb={"red": 1})) == "FF0000"
    assert C.font_rgb(colored(num(1), rgb={})) == "000000"
    assert C.font_rgb(colored(num(1), theme="ACCENT1")) == "4472C4"
    assert C.font_rgb(colored(num(1), rgb={"blue": 1}, where="effectiveFormat")) == "0000FF"
    legacy = {**num(1), "userEnteredFormat": {"textFormat": {"foregroundColor": {"green": 1}}}}
    assert C.font_rgb(legacy) == "00FF00"


def test_error_compares_formulas():
    assert C.graded_match(error(formula="=A1/B1"), error(formula="=a1/b1"), False, False)
    assert not C.graded_match(error(formula="=A1/B1"), num(3, "=A1/B2"), False, False)


# ------------------------------------------------------------------ ranges

def test_answer_position_parsing():
    assert C.split_answer_position("'ACC,Dil'!B2:K52,Sheet2!A1") == ["'ACC,Dil'!B2:K52", "Sheet2!A1"]
    assert C.split_range("'My Sheet'!$A$1:B2") == ("My Sheet", "$A$1:B2")
    assert C.split_range("A1:B2") == (None, "A1:B2")
    assert C.cells_in("A1:B2") == ["A1", "B1", "A2", "B2"]
    assert C.cells_in("$C$3") == ["C3"]
    assert C.col_letters(C.col_index("AB")) == "AB"
    with pytest.raises(ValueError):
        C.cells_in("A:A")


def test_unqualified_range_uses_golden_first_sheet():
    golden = book("g", {"First": {"A1": num(1)}, "Second": {}})
    assert C.graded_ranges("A1:A2", golden) == [("First", "A1:A2")]


# ------------------------------------------------------------------ whole task

INPUT = book("in", {"Model": {"A1": text("Revenue"), "B1": num(100), "B2": num(5, "=B1*0.05")}})
GOLDEN = book("gold", {"Model": {"A1": text("Revenue"), "B1": num(100), "B2": num(10, "=B1*0.1")}})


def test_golden_passes_and_input_fails():
    ok = C.grade(INPUT, GOLDEN, GOLDEN, "Model!A1:B2", "Template")
    assert ok.passed and (ok.regression_total, ok.modification_total) == (3, 1)  # A2 is empty in both
    bad = C.grade(INPUT, GOLDEN, INPUT, "Model!A1:B2", "Template")
    assert not bad.passed and bad.modification_accuracy == 0.0 and bad.regression_accuracy == 1.0
    assert bad.as_dict()["failures"][0]["cell"] == "Model!B2"


def test_near_zero_residue_stays_a_regression_cell():
    # A2 is zero in all three Sheets, each with its own float residue: untouched by the task, so a regression cell.
    inp = book("in", {"S": {"A1": num(5, "=2+3"), "A2": num(1.42e-14, "=A1-5")}})
    gold = book("gold", {"S": {"A1": num(6, "=2+4"), "A2": num(-1.42e-14, "=A1-6")}})
    out = book("out", {"S": {"A1": num(6, "=3+3"), "A2": num(2.0e-13, "=A1-6")}})
    res = C.grade(inp, gold, out, "S!A1:A2", "Financial_Model")
    assert (res.regression_total, res.modification_total) == (1, 1) and res.passed
    off = book("out", {"S": {"A1": num(6), "A2": num(3e-6)}})  # above the band: not zero any more
    assert not C.grade(inp, gold, off, "S!A1:A2", "Financial_Model").passed


def test_missing_output_sheet_and_sheet_name_case():
    out = book("out", {"Other": {"A1": num(1)}})
    res = C.grade(INPUT, GOLDEN, out, "Model!A1:B2", "Template")
    assert not res.passed and res.regression_correct == 0 and res.regression_total == 3
    renamed = book("out", {"model": {"A1": text("Revenue"), "B1": num(100), "B2": num(10)}})
    assert C.grade(INPUT, GOLDEN, renamed, "'MODEL'!A1:B2", "Template").passed


def test_regression_promotion():
    cells_in = {f"A{i}": num(i) for i in range(1, 1001)}
    cells_gold = {**cells_in, "B1": num(1)}
    cells_out = {**cells_gold, "A7": num(-1)}  # 1 of 1000 regression cells wrong: 0.999 -> 1.0
    res = C.grade(book("i", {"S": cells_in}), book("g", {"S": cells_gold}), book("o", {"S": cells_out}),
                  "S!A1:B1000", "Financial_Model")
    assert res.regression_correct == 1999 - 1 and res.regression_accuracy == 1.0 and res.passed


def row_path(name):
    return f"spreadsheet/01_Debugging/input_files/{name}_input.xlsx"


def test_debugging_modes():
    # evaluation/test_comparison_mode.py's cases: the file name, spelled several ways, when there is no excel_bug
    assert C.comparison_mode("Debugging", row_path("Inconsistent Color Coding")) == (True, False, False)
    assert C.comparison_mode("Debugging", row_path("Embedded Hardcodes")) == (False, True, False)
    assert C.comparison_mode("Debugging", row_path("Embedded Hardcode")) == (False, True, False)
    assert C.comparison_mode("Debugging", row_path("Relative vs Absolute References")) == (False, False, True)
    assert C.comparison_mode("Debugging", row_path("Relative vs Absolute DIfference")) == (False, False, True)
    assert C.comparison_mode("Debugging", row_path("Double Counting")) == (False, False, False)
    # excel_bug wins over the file name
    assert C.comparison_mode("Debugging", row_path("Double Counting"), "",
                             "Relative vs. Absolute References") == (False, False, True)
    assert C.comparison_mode("Debugging", row_path("Inconsistent Color Coding"), "",
                             "Double Counting") == (False, False, False)
    # no file name: the input Sheet's title
    assert C.comparison_mode("Debugging", "", "Inconsistent Color Coding - Corrupted Model") == (True, False, False)
    assert C.comparison_mode("Template", "Color Coding Hardcode Relative vs") == (False, False, False)
    # Colour mode: right value, wrong colour fails.
    inp = book("i", {"S": {"A1": colored(num(5), rgb={"red": 1})}})
    gold = book("g", {"S": {"A1": colored(num(5), rgb={"blue": 1})}})
    out = book("o", {"S": {"A1": colored(num(5), rgb={"red": 1})}})
    path = "Model/Inconsistent Color Coding - Corrupted Model.xlsx"
    assert not C.grade(inp, gold, out, "S!A1", "Debugging", path).passed
    assert C.grade(inp, gold, gold, "S!A1", "Debugging", path).passed
    # Formula mode: a hard-coded value with the right result fails.
    inp = book("i", {"S": {"A1": num(10)}})
    gold = book("g", {"S": {"A1": num(10, "=5*2")}})
    path = "Model/Embedded Hardcodes - Corrupted Model.xlsx"
    assert not C.grade(inp, gold, inp, "S!A1", "Debugging", path).passed
    assert C.grade(inp, gold, gold, "S!A1", "Debugging", path).passed


def test_no_input_makes_everything_modification():
    res = C.grade(None, GOLDEN, GOLDEN, "Model!A1:B2")
    assert res.regression_total == 0 and res.modification_total == 4 and res.passed


def test_booleans_and_empty_cells():
    inp = book("i", {"S": {"A1": boolean(False)}})
    gold = book("g", {"S": {"A1": boolean(True), "A2": num(0)}})
    out = book("o", {"S": {"A1": num(1)}})  # 1 is not TRUE; empty A2 equals 0
    res = C.grade(inp, gold, out, "S!A1:A2")
    assert res.modification_correct == 0 and res.regression_correct == 1


def test_known_differences_are_reported_not_scored():
    known = [{"role": "input", "cell": "Model!B1", "excel": "#REF!", "sheets": 100},
             {"role": "golden", "cell": "'model'!$B$2", "excel": 11, "sheets": 10},
             {"role": "input", "cell": "Model!Z99", "excel": 1, "sheets": 2}]
    plain = C.grade(INPUT, GOLDEN, INPUT, "Model!A1:B2", "Template")
    res = C.grade(INPUT, GOLDEN, INPUT, "Model!A1:B2", "Template", known=known)
    assert (res.passed, res.regression_accuracy, res.modification_accuracy) == \
        (plain.passed, plain.regression_accuracy, plain.modification_accuracy)
    kd = {k["cell"]: k for k in res.as_dict()["known_differences"]["graded"]}
    assert kd["Model!B1"]["kind"] == "regression" and kd["Model!B1"]["output_matches"]
    assert kd["Model!B2"]["kind"] == "modification" and not kd["Model!B2"]["output_matches"]
    assert kd["Model!B1"]["excel"] == {"input": "#REF!"} and "reasons" not in kd["Model!B1"]
    assert res.as_dict()["known_differences"]["outside_graded_ranges"] == 1
    assert [f.get("known_difference") for f in res.failures] == [True]
    # a record with only a reason (the task list's, from the conversion's accepted differences)
    res = C.grade(INPUT, GOLDEN, INPUT, "Model!A1:B2", "Template",
                  known=[{"role": "input", "cell": "Model!B1", "reason": "a loop settles differently"}])
    assert res.as_dict()["known_differences"]["graded"] == [
        {"cell": "Model!B1", "kind": "regression", "output_matches": True, "roles": ["input"],
         "reasons": ["a loop settles differently"]}]


# ------------------------------------------------------------------ Embedded Hardcodes, as evaluation/evaluation.py

EMBEDDED = "Model/Embedded Hardcodes - Corrupted Model.xlsx"


def _embedded(original, golden, output, output_value):
    cell = lambda f, v: num(v, f) if isinstance(f, str) else num(f)  # noqa: E731
    return C.embedded_failure(cell(original, 80), cell(golden, 80), cell(output, output_value))


@pytest.mark.parametrize("output,value,want", [
    ("=A1-A1*B1", 80, None),          # an equivalent formula without the literal
    ("=A1*(1-B1)", 79, "value"),
    ("=A1*(1-0.2)", 80, "formula"),   # the input formula, unchanged
    ("=A1*(1-20%)", 80, "formula"),   # the planted literal, spelled as a percent
    ("=80", 80, "formula"),           # no cell reference left
    (80, 80, "formula"),              # the value typed in
])
def test_embedded_edit(output, value, want):
    # the cases of evaluation/test_comparison_mode.py
    assert _embedded("=A1*(1-0.2)", "=A1*(1-B1)", output, value) == want


def test_embedded_regression_by_value():
    # evaluation/test_comparison_mode.py's workbook case: A1:A3 regression cells, B1:B2 seeded cells.
    inp = book("i", {"S": {"A1": num(80, "=C1+D1"), "A2": num(80, "=C1+D1"), "A3": num(80, "=C1+D1"),
                           "B1": num(80, "=C1+60"), "B2": num(80, "=C1+60")}})
    gold = book("g", {"S": {"A1": num(80, "=C1+D1"), "A2": num(80, "=C1+D1"), "A3": num(80, "=C1+D1"),
                            "B1": num(80, "=C1+D1"), "B2": num(80, "=C1+D1")}})
    out = book("o", {"S": {"A1": num(80, "=SUM(C1:D1)"),   # equivalent formula
                           "A2": num(80),                  # formula replaced with its value
                           "A3": num(78, "=C1+D1"),        # same formula, different result
                           "B1": num(80, "=SUM(C1:D1)"),   # a valid fix
                           "B2": num(80, "=C1+60")}})      # the seeded literal still there
    res = C.grade(inp, gold, out, "S!A1:A3,S!B1:B2", "Debugging", EMBEDDED)
    assert (res.regression_correct, res.regression_total, res.modification_correct, res.modification_total) ==         (2, 3, 1, 2)
    fails = {f["cell"]: (f["kind"], f.get("criterion")) for f in res.failures}
    assert fails == {"S!A3": ("regression", None), "S!B2": ("modification", "formula")}
    assert not res.passed and C.grade(inp, gold, gold, "S!A1:A3,S!B1:B2", "Debugging", EMBEDDED).passed


def test_embedded_needs_every_seeded_cell():
    # 4-place rounding would call 99999 of 100000 "1.0"; Embedded Hardcodes needs them all, as the xlsx grader.
    res = C.Result(modification_correct=99999, modification_total=100000, formula=True)
    assert res.modification_accuracy == 1.0 and not res.passed
    assert C.Result(modification_correct=99999, modification_total=100000).passed


def test_embedded_formula_only_mode(monkeypatch):
    # EMBEDDED_BY_VALUE off: the formulas only (the private grader's rule, used by the parity test).
    monkeypatch.setattr(C, "EMBEDDED_BY_VALUE", False)
    inp = book("i", {"S": {"B1": num(80, "=C1+60")}})
    gold = book("g", {"S": {"B1": num(80, "=C1+D1")}})
    out = book("o", {"S": {"B1": num(80, "=SUM(C1:D1)")}})
    assert not C.grade(inp, gold, out, "S!B1", "Debugging", EMBEDDED).passed
    monkeypatch.setattr(C, "EMBEDDED_BY_VALUE", True)
    assert C.grade(inp, gold, out, "S!B1", "Debugging", EMBEDDED).passed


@pytest.mark.parametrize("formula,refs", [
    ("=A1*2", True), ("=SUM($B$2:C9)", True), ("='My Sheet'!B4+1", True), ("=SUM(A:C)", True),
    ("=SUM(3:7)", True), ("=Rate*2", False), ("=80", False), ("=[1]Sheet1!A1", False), ("=LOG10(100)", False),
])
def test_cell_references(formula, refs):
    assert C.has_cell_reference(formula) is refs


# ------------------------------------------------------------------ Relative vs. Absolute References ($ anchors)

ANCHOR_PATH = "spreadsheet/M/Corrupted Files/Relative vs Absolute References - Corrupted Model.xlsx"


def _anchor_books():
    # A1: anchor-only defect (same value). A2: a drifted reference (value differs). A3: unchanged formula.
    inp = book("i", {"S": {"A1": num(5, "=B1*C1"), "A2": num(7, "=B2*D1"), "A3": num(1, "=B3")}})
    gold = book("g", {"S": {"A1": num(5, "=B1*$C$1"), "A2": num(6, "=B2*$C$1"), "A3": num(1, "=B3")}})
    return inp, gold


@pytest.mark.parametrize("a1,a2,a3,counts,passed", [
    ("=B1*$C$1", "=B2*$C$1", "=B3", (1, 1, 2, 2), True),        # the golden
    ("=b1*$c$1", "=+B2*$C$1", "=B3", (1, 1, 2, 2), True),       # case and =+ ignored
    ("=B1*C1", "=B2*$C$1", "=B3", (1, 1, 1, 2), False),         # value right, anchor not fixed
    ("=B1*C$1", "=B2*$C$1", "=B3", (1, 1, 1, 2), False),        # a different anchor form
    ("=B1*$C$1", "=B2*$C$1", "=$B$3", (1, 1, 2, 2), True),      # regression cells are graded by value
])
def test_anchor_mode(a1, a2, a3, counts, passed):
    inp, gold = _anchor_books()
    out = book("o", {"S": {"A1": num(5, a1), "A2": num(6, a2), "A3": num(1, a3)}})
    res = C.grade(inp, gold, out, "S!A1:A3", "Debugging", ANCHOR_PATH)
    assert res.anchors
    assert (res.regression_correct, res.regression_total, res.modification_correct, res.modification_total) == counts
    assert res.passed is passed
    if not passed:
        assert [(f["cell"], f.get("criterion")) for f in res.failures] == [("S!A1", "anchors")]


def test_anchor_mode_input_fails_and_value_only_without_it(monkeypatch):
    inp, gold = _anchor_books()
    assert not C.grade(inp, gold, inp, "S!A1:A3", "Debugging", ANCHOR_PATH).passed
    fixed_values_only = book("o", {"S": {"A1": num(5, "=B1*C1"), "A2": num(6, "=B2*$C$1"), "A3": num(1, "=B3")}})
    assert not C.grade(inp, gold, fixed_values_only, "S!A1:A3", "Debugging", ANCHOR_PATH).passed
    # only in the anchor task: elsewhere the same output passes on values
    assert C.grade(inp, gold, fixed_values_only, "S!A1:A3", "Debugging", row_path("Double Counting")).passed
    monkeypatch.setattr(C, "ANCHORS", False)
    res = C.grade(inp, gold, fixed_values_only, "S!A1:A3", "Debugging", ANCHOR_PATH)
    assert res.passed and not res.anchors
