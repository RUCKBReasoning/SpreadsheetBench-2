"""Build Sheets API JSON (spreadsheets.get with grid data) for tests, from {sheet: {"B2": cell}}."""

from __future__ import annotations

from gsheets.grader.compare import parse_cell


def num(v, formula=None, **extra):
    cell = {"effectiveValue": {"numberValue": v}, "formattedValue": str(v)}
    cell["userEnteredValue"] = {"formulaValue": formula} if formula else {"numberValue": v}
    return {**cell, **extra}


def text(v, formula=None, **extra):
    cell = {"effectiveValue": {"stringValue": v}, "formattedValue": v}
    cell["userEnteredValue"] = {"formulaValue": formula} if formula else {"stringValue": v}
    return {**cell, **extra}


def boolean(v):
    return {"effectiveValue": {"boolValue": v}, "userEnteredValue": {"boolValue": v},
            "formattedValue": "TRUE" if v else "FALSE"}


def error(kind="DIVIDE_BY_ZERO", shown="#DIV/0!", formula="=1/0"):
    return {"effectiveValue": {"errorValue": {"type": kind, "message": ""}}, "formattedValue": shown,
            "userEnteredValue": {"formulaValue": formula}}


def colored(cell, rgb=None, theme=None, where="userEnteredFormat"):
    style = {"rgbColor": rgb} if rgb is not None else {"themeColor": theme}
    return {**cell, where: {"textFormat": {"foregroundColorStyle": style}}}


def book(title: str, sheets: dict[str, dict[str, dict]]) -> dict:
    """One GridData block per sheet covering its cells (sparse rows padded with {} like the API)."""
    out = {"properties": {"title": title}, "sheets": []}
    for index, (name, cells) in enumerate(sheets.items()):
        sheet = {"properties": {"title": name, "sheetId": index, "index": index}}
        if cells:
            coords = {parse_cell(a1): c for a1, c in cells.items()}
            r0 = min(r for r, _ in coords)
            c0 = min(c for _, c in coords)
            r1 = max(r for r, _ in coords)
            c1 = max(c for _, c in coords)
            rows = []
            for r in range(r0, r1 + 1):
                values = [coords.get((r, c), {}) for c in range(c0, c1 + 1)]
                while values and not values[-1]:
                    values.pop()
                rows.append({"values": values} if values else {})
            grid = {"rowData": rows}
            if r0:
                grid["startRow"] = r0
            if c0:
                grid["startColumn"] = c0
            sheet["data"] = [grid]
        out["sheets"].append(sheet)
    return out
