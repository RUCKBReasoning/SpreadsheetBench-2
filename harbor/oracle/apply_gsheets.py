"""Oracle for Google Sheets tasks: turn the trial Sheet into the golden.

    python3 apply_gsheets.py golden_edits.json

golden_edits.json (harbor/gsheets_tasks.py golden_edits): {"sheets": {title: {"rows", "cols"}}, "edits": [{"sheet",
"cell": "B5", "value": <golden userEnteredValue or null>, "error": "#NUM!" (literal errors), "font_color_style":
<golden foregroundColorStyle or null>}]}. Through the same Sheets API and credentials the agent uses, it

1. adds the golden's sheets the trial Sheet lacks, and grows each sheet's grid to the golden's size;
2. writes every edit exactly as the golden has it (formula, number, text or boolean; null clears the cell; a font
   colour style, or null for the default colour);
3. types the literal errors (#NUM!, #REF! ...) as the user would, since the API cannot write an error value.
"""

import json
import sys
from pathlib import Path

from gsheets.agent_cli import _retry, service, sheet_id
from gsheets.grader.compare import parse_cell

CHUNK = 500
META = "sheets/properties(title,sheetId,gridProperties(rowCount,columnCount))"


def _props(sheets, sid: str) -> dict[str, dict]:
    meta = _retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields=META).execute())
    return {s["properties"]["title"]: s["properties"] for s in meta["sheets"]}


def _batch(sheets, sid: str, requests: list[dict]) -> None:
    for i in range(0, len(requests), CHUNK):
        chunk = requests[i:i + CHUNK]
        _retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": chunk}).execute())


def main(path: str) -> None:
    doc = json.loads(Path(path).read_text(encoding="utf-8"))
    edits, grids = (doc, {}) if isinstance(doc, list) else (doc["edits"], doc.get("sheets", {}))
    sheets, sid = service(), sheet_id()

    # 1. Sheets and grid sizes.
    props = _props(sheets, sid)
    need: dict[str, list[int]] = {t: [g["rows"], g["cols"]] for t, g in grids.items()}
    for e in edits:
        row, col = parse_cell(e["cell"])
        n = need.setdefault(e["sheet"], [1, 1])
        n[0], n[1] = max(n[0], row + 1), max(n[1], col + 1)
    added = [{"addSheet": {"properties": {"title": t, "gridProperties": {"rowCount": r, "columnCount": c}}}}
             for t, (r, c) in need.items() if t not in props]
    if added:
        _batch(sheets, sid, added)
        props = _props(sheets, sid)
    grow = []
    for title, (rows, cols) in need.items():
        grid = props[title].get("gridProperties") or {}
        for dim, want, have in (("ROWS", rows, grid.get("rowCount", 0)), ("COLUMNS", cols, grid.get("columnCount", 0))):
            if want > have:
                grow.append({"appendDimension": {"sheetId": props[title]["sheetId"], "dimension": dim,
                                                 "length": want - have}})
    _batch(sheets, sid, grow)

    # 2. Cells (literal errors are typed in step 3; their font colour is set here).
    requests, typed = [], []
    for e in edits:
        row, col = parse_cell(e["cell"])
        cell, fields = {}, []
        if e.get("error"):
            typed.append({"range": f"'{e['sheet'].replace(chr(39), chr(39) * 2)}'!{e['cell']}",
                          "values": [[e["error"]]]})
        else:
            fields.append("userEnteredValue")
            if e.get("value"):
                cell["userEnteredValue"] = e["value"]
        if "font_color_style" in e:
            fields.append("userEnteredFormat.textFormat.foregroundColorStyle")
            if e["font_color_style"]:
                cell["userEnteredFormat"] = {"textFormat": {"foregroundColorStyle": e["font_color_style"]}}
        if fields:
            requests.append({"updateCells": {
                "start": {"sheetId": props[e["sheet"]]["sheetId"], "rowIndex": row, "columnIndex": col},
                "rows": [{"values": [cell]}], "fields": ",".join(fields)}})
    _batch(sheets, sid, requests)

    # 3. Literal errors, entered as typed.
    for i in range(0, len(typed), CHUNK):
        chunk = typed[i:i + CHUNK]
        _retry(lambda: sheets.spreadsheets().values().batchUpdate(
            spreadsheetId=sid, body={"valueInputOption": "USER_ENTERED", "data": chunk}).execute())
    print(f"wrote {len(edits)} golden cell(s) ({len(typed)} typed errors); added {len(added)} sheet(s), "
          f"grew {len(grow)} dimension(s)")


if __name__ == "__main__":
    main(sys.argv[1])
