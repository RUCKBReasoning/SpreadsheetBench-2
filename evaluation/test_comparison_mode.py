"""python evaluation/test_comparison_mode.py — the Debugging comparison mode, with and without excel_bug; dates."""

import datetime

from openpyxl import Workbook

from evaluation import (
    _ValueCell, _embedded_modification_failure, cell_level_compare_with_classification,
    comparison_mode, compare_cell_value,
)


def row(name):
    return {"spreadsheet_path": f"spreadsheet/01_Debugging/input_files/{name}_input.xlsx"}


# Public dataset: no excel_bug, the bug only in the filename, spelled several ways.
assert comparison_mode(row("Inconsistent Color Coding")) == (True, False, False)
assert comparison_mode(row("Embedded Hardcodes")) == (False, True, False)
assert comparison_mode(row("Embedded Hardcode")) == (False, True, False)
assert comparison_mode(row("Relative vs Absolute References")) == (False, False, True)
assert comparison_mode(row("Relative vs Absolute DIfference")) == (False, False, True)
assert comparison_mode(row("Double Counting")) == (False, False, False)
# excel_bug wins over the filename.
assert comparison_mode({**row("Double Counting"), "excel_bug": "Relative vs. Absolute References"}) == (False, False, True)
# A number in a date-formatted cell reads back as a datetime: 3.67 shown as 1900-01-03 16:09 is still 3.67.
assert compare_cell_value(3.6729920255753, datetime.datetime(1900, 1, 3, 16, 9, 6, 511000))
assert not compare_cell_value(4.67, datetime.datetime(1900, 1, 3, 16, 9, 6, 511000))
# Exact zero uses an absolute tolerance, while nonzero pairs keep their relative tolerance.
assert compare_cell_value(0, 1e-6) and compare_cell_value(-1e-6, 0)
assert not compare_cell_value(0, 1.01e-6) and not compare_cell_value(0.008, 0)
assert not compare_cell_value("0", "0.008")
assert compare_cell_value(-7e-7, 8e-7) and compare_cell_value(1, 1.009)
# A boolean only equals the same boolean.
assert compare_cell_value(True, True) and compare_cell_value(False, False)
assert not compare_cell_value(True, False)
assert not compare_cell_value(True, 1) and not compare_cell_value(1.0, True)
assert not compare_cell_value(False, 0) and not compare_cell_value(False, None)
# A whitespace-only cell is empty; a label's text still has to match.
assert compare_cell_value("   ", None) and compare_cell_value(None, "\xa0") and compare_cell_value("  ", "")
assert compare_cell_value("   ", 0)
assert not compare_cell_value("   ", 5) and not compare_cell_value("   ", "x")


def embedded_failure(original, golden, output, output_value):
    return _embedded_modification_failure(_ValueCell(original), _ValueCell(golden), _ValueCell(output),
                                           80, output_value)


assert embedded_failure('=A1*(1-0.2)', '=A1*(1-B1)', '=A1-A1*B1', 80) is None
assert embedded_failure('=A1*(1-0.2)', '=A1*(1-B1)', '=A1*(1-B1)', 79) == 'value'
assert embedded_failure('=A1*(1-0.2)', '=A1*(1-B1)', '=A1*(1-0.2)', 80) == 'formula'
assert embedded_failure('=A1*(1-0.2)', '=A1*(1-B1)', '=A1*(1-20%)', 80) == 'formula'
assert embedded_failure('=A1*(1-0.2)', '=A1*(1-B1)', '=80', 80) == 'formula'
assert embedded_failure('=A1*(1-0.2)', '=A1*(1-B1)', 80, 80) == 'formula'

# Embedded Hardcodes regression follows the standard value comparison.
original, golden, output, golden_values, output_values = (Workbook() for _ in range(5))
for cell, golden_formula, output_formula, output_value in (
    ('A1', '=C1+D1', '=SUM(C1:D1)', 80),  # Equivalent formula.
    ('A2', '=C1+D1', 80, 80),             # Formula replaced with its value.
    ('A3', '=C1+D1', '=C1+D1', 78),        # Same formula, different result.
    ('B1', '=C1+D1', '=SUM(C1:D1)', 80),  # Valid seeded fix.
    ('B2', '=C1+D1', '=C1+60', 80),       # Seeded literal still present.
):
    golden.active[cell] = golden_formula
    output.active[cell] = output_formula
    golden_values.active[cell] = 80
    output_values.active[cell] = output_value
original.active['B1'] = original.active['B2'] = '=C1+60'
score = cell_level_compare_with_classification(
    golden, output, 'Sheet', ['A1', 'A2', 'A3'], ['B1', 'B2'], with_formula=True,
    wb_input_formula=original, wb_answer_formula=golden, wb_output_formula=output,
    embedded_modification_values=(golden_values, output_values),
)
assert score[:4] == (2, 3, 1, 2)
assert [(failure['cell'], failure['criterion']) for failure in score[5]] == [('Sheet!A3', 'value')]
assert [(failure['cell'], failure['criterion']) for failure in score[6]] == [('Sheet!B2', 'formula')]
print("ok")
