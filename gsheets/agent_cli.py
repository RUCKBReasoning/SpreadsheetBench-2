"""`gsheet`: the agent's command for its Google Sheet (installed in the Sheets image as /usr/local/bin/gsheet).

    gsheet info                                   title, tabs and their sizes
    gsheet read "Sheet1!A1:H40" [--formulas]      non-empty cells, one per line: B5 = 1234.5  [=SUM(B1:B4)]
    gsheet write "Sheet1!B5" "=SUM(B1:B4)" ...    values/formulas as typed (a row of cells from the start cell)
    gsheet write --json cells.json                {"Sheet1!B5": "=SUM(B1:B4)", "Sheet1!C5": 3, ...}
    gsheet clear "Sheet1!B5:B9"
    gsheet font-color "Sheet1!B5:B9" 0000FF       font colour as RRGGBB
    gsheet batch-update requests.json             raw Sheets API batchUpdate requests ([{...}, ...])

The Sheet is the one in $SSB_SHEET_ID or /mnt/spreadsheet_data/sheet.json; credentials come from the environment
(SSB_GOOGLE_AGENT_*). From Python:

    from gsheets.agent_cli import service, sheet_id
    sheets = service()          # googleapiclient Sheets v4 resource
    sheets.spreadsheets().values().get(spreadsheetId=sheet_id(), range="Sheet1!A1:C3").execute()
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path

SHEET_JSON = Path("/mnt/spreadsheet_data/sheet.json")


def sheet_id() -> str:
    if os.environ.get("SSB_SHEET_ID"):
        return os.environ["SSB_SHEET_ID"]
    if SHEET_JSON.exists():
        return json.loads(SHEET_JSON.read_text())["id"]
    raise SystemExit("no Sheet: SSB_SHEET_ID is unset and /mnt/spreadsheet_data/sheet.json is missing")


def service(profile: str | None = None):
    os.environ.setdefault("httplib2_decode_limit_ratio", "1000")
    from googleapiclient.discovery import build

    from gsheets.auth import credentials
    return build("sheets", "v4", credentials=credentials(profile or os.environ.get("SSB_GSHEET_PROFILE", "agent")),
                 cache_discovery=False)


def _retry(fn):
    from gsheets.grader.sheets_io import retry
    return retry(fn)


def _parse(value: str):
    """A command-line value as Sheets should take it: numbers as numbers, everything else as typed."""
    if re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", value.strip()):
        return float(value) if any(c in value for c in ".eE") else int(value)
    return value


def cmd_info(sheets, sid, a) -> None:
    meta = _retry(lambda: sheets.spreadsheets().get(
        spreadsheetId=sid, fields="properties/title,sheets/properties(title,index,gridProperties)").execute())
    print(f"title: {meta['properties']['title']}")
    for s in meta["sheets"]:
        p, g = s["properties"], s["properties"].get("gridProperties", {})
        print(f"- {p['title']!r}: {g.get('rowCount')} rows x {g.get('columnCount')} columns")


def _a1(row: int, col: int) -> str:
    from gsheets.grader.compare import col_letters
    return f"{col_letters(col)}{row + 1}"


def cmd_read(sheets, sid, a) -> None:
    def get(render):
        return _retry(lambda: sheets.spreadsheets().values().get(
            spreadsheetId=sid, range=a.range, valueRenderOption=render, dateTimeRenderOption="FORMATTED_STRING"
        ).execute())
    shown = get("UNFORMATTED_VALUE")
    formulas = get("FORMULA").get("values", []) if a.formulas else []
    start = shown.get("range", a.range).split("!")[-1].split(":")[0]
    from gsheets.grader.compare import parse_cell
    r0, c0 = parse_cell(start)
    if a.json:
        print(json.dumps({"range": shown.get("range"), "values": shown.get("values", []),
                          **({"formulas": formulas} if a.formulas else {})}, ensure_ascii=False))
        return
    for i, row in enumerate(shown.get("values", [])):
        for j, v in enumerate(row):
            f = formulas[i][j] if a.formulas and i < len(formulas) and j < len(formulas[i]) else None
            if v in ("", None) and not (isinstance(f, str) and f.startswith("=")):
                continue
            extra = f"  [{f}]" if isinstance(f, str) and f.startswith("=") else ""
            print(f"{_a1(r0 + i, c0 + j)} = {v!r}{extra}" if isinstance(v, str) else f"{_a1(r0 + i, c0 + j)} = {v}{extra}")


def cmd_write(sheets, sid, a) -> None:
    if a.json:
        cells = json.loads(Path(a.json).read_text())
        data = [{"range": k, "values": [[v]]} for k, v in cells.items()]
    else:
        if not a.range or not a.values:
            raise SystemExit("gsheet write RANGE VALUE [VALUE ...]  or  gsheet write --json cells.json")
        data = [{"range": a.range, "values": [[_parse(v) for v in a.values]]}]
    res = _retry(lambda: sheets.spreadsheets().values().batchUpdate(
        spreadsheetId=sid, body={"valueInputOption": "USER_ENTERED", "data": data}).execute())
    print(f"updated {res.get('totalUpdatedCells', 0)} cell(s)")


def cmd_clear(sheets, sid, a) -> None:
    _retry(lambda: sheets.spreadsheets().values().clear(spreadsheetId=sid, range=a.range, body={}).execute())
    print(f"cleared {a.range}")


def _grid_range(sheets, sid, a1: str) -> dict:
    from gsheets.grader.compare import parse_cell, split_range
    sheet, rng = split_range(a1)
    meta = _retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="sheets/properties(title,sheetId,index)"
                                                    ).execute())
    props = [s["properties"] for s in meta["sheets"]]
    target = next((p for p in props if sheet is None and p.get("index", 0) == 0 or p["title"] == sheet), None)
    if target is None:
        raise SystemExit(f"no sheet {sheet!r}")
    ends = rng.replace("$", "").split(":")
    (r1, c1), (r2, c2) = parse_cell(ends[0]), parse_cell(ends[-1])
    return {"sheetId": target.get("sheetId", 0), "startRowIndex": min(r1, r2), "endRowIndex": max(r1, r2) + 1,
            "startColumnIndex": min(c1, c2), "endColumnIndex": max(c1, c2) + 1}


def cmd_font_color(sheets, sid, a) -> None:
    rgb = a.rgb.lstrip("#")
    color = {k: int(rgb[i:i + 2], 16) / 255 for k, i in (("red", 0), ("green", 2), ("blue", 4))}
    req = {"repeatCell": {"range": _grid_range(sheets, sid, a.range),
                          "cell": {"userEnteredFormat": {"textFormat": {"foregroundColorStyle": {"rgbColor": color}}}},
                          "fields": "userEnteredFormat.textFormat.foregroundColorStyle"}}
    _retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": [req]}).execute())
    print(f"font colour of {a.range} set to {rgb.upper()}")


def cmd_batch_update(sheets, sid, a) -> None:
    requests = json.loads(Path(a.file).read_text())
    res = _retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": requests}).execute())
    print(f"applied {len(res.get('replies', []))} request(s)")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="gsheet", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("info").set_defaults(fn=cmd_info)
    p = sub.add_parser("read")
    p.add_argument("range")
    p.add_argument("--formulas", action="store_true", help="also show each cell's formula")
    p.add_argument("--json", action="store_true", help="raw rows as JSON")
    p.set_defaults(fn=cmd_read)
    p = sub.add_parser("write")
    p.add_argument("range", nargs="?")
    p.add_argument("values", nargs="*")
    p.add_argument("--json", help='file with {"Sheet!A1": value, ...}')
    p.set_defaults(fn=cmd_write)
    p = sub.add_parser("clear")
    p.add_argument("range")
    p.set_defaults(fn=cmd_clear)
    p = sub.add_parser("font-color")
    p.add_argument("range")
    p.add_argument("rgb", help="RRGGBB")
    p.set_defaults(fn=cmd_font_color)
    p = sub.add_parser("batch-update")
    p.add_argument("file")
    p.set_defaults(fn=cmd_batch_update)
    a = ap.parse_args(argv)
    a.fn(service(), sheet_id(), a)
    return 0


if __name__ == "__main__":
    sys.exit(main())
