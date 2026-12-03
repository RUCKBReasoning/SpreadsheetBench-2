"""Formula cells of a workbook, as the Data Table tools read them."""
import openpyxl
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula


def load_cells(path):
    """{(sheet, A1): formula text} for every formula cell (shared formulas expanded by openpyxl)."""
    wb = openpyxl.load_workbook(path, data_only=False, keep_links=False)
    cells = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, ArrayFormula):
                    v = v.text
                if isinstance(v, DataTableFormula) or not isinstance(v, str) or not v.startswith("="):
                    continue
                cells[(ws.title, c.coordinate)] = v
    return cells


def cached_values(path):
    """{(sheet, A1): stored value} for every non-empty cell (Excel's cached results for formulas)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    values = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and hasattr(c, "coordinate"):
                    values[(ws.title, c.coordinate)] = c.value
    wb.close()
    return values
