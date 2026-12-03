"""Harbor oracle, wrong answers that only break the data tables: the verifier must score them 0.

    python3 break_tables.py blank-tables|swap-tables OUTPUT

blank-tables empties every data-table cell. swap-tables swaps each table's row and column input cells, the classic
data-table mistake: the table still fills, with the wrong sensitivity. Both edit OUTPUT, a correct answer, in place.
A workbook without data tables exits 2: the variant does not apply to its task.
"""

import re
import sys

import openpyxl

TABLE = re.compile(r"(TABLE|MULTIPLE\.OPERATIONS)\(([^,()]+),([^,()]+),([^,()]+),([^,()]+),([^,()]+)\)", re.I)


def tables(wb):
    """Every data-table cell: LibreOffice's TABLE() formulas, or the body of an Excel data table (its anchor holds
    a DataTableFormula over the body's ref)."""
    out = []
    for ws in wb.worksheets:
        for cell in list(ws._cells.values()):
            v = cell.value
            if type(v).__name__ == "DataTableFormula":
                out += [c for row in ws[v.ref] for c in row]
            elif isinstance(v, str) and TABLE.search(v):
                out.append(cell)
    return out


def main(variant, path):
    wb = openpyxl.load_workbook(path)
    cells = tables(wb)
    if not cells:
        sys.exit(f"{variant}: no data table in {path}")
    for c in cells:
        v = c.value
        if variant == "blank-tables":
            c.value = None
        elif type(v).__name__ == "DataTableFormula":
            v.r1, v.r2 = v.r2, v.r1
        elif isinstance(v, str):
            c.value = TABLE.sub(lambda m: f"{m[1]}({m[2]},{m[5]},{m[4]},{m[3]},{m[6]})", v)
    wb.save(path)
    print(f"{variant}: {len(cells)} data-table cell(s)")


if __name__ == "__main__":
    main(*sys.argv[1:3])
