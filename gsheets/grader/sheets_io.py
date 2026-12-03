"""Fetch the graded ranges of a Google Sheet as Sheets API JSON (what gsheets/grader/compare.py reads)."""

from __future__ import annotations

import json
import os
import random
import time
from pathlib import Path

# Only what the grader reads: values, formulas, shown text and font colour.
CELL_FIELDS = "userEnteredValue,effectiveValue,formattedValue,userEnteredFormat/textFormat,effectiveFormat/textFormat"
DATA_FIELDS = (f"properties/title,sheets(properties(title,sheetId,index),"
               f"data(startRow,startColumn,rowData/values({CELL_FIELDS})))")
META_FIELDS = "properties/title,sheets/properties(title,sheetId,index)"


def sheets_service(profile: str = "main"):
    os.environ.setdefault("httplib2_decode_limit_ratio", "1000")  # large grids expand >100x when gunzipped
    from googleapiclient.discovery import build

    from gsheets.auth import credentials
    return build("sheets", "v4", credentials=credentials(profile), cache_discovery=False)


def transient(exc: BaseException) -> bool:
    """A rate limit, server error or dropped connection: worth retrying, and not the Sheet's fault."""
    from googleapiclient.errors import HttpError
    if isinstance(exc, HttpError):
        limited = exc.status_code == 403 and b"ratelimitexceeded" in (exc.content or b"").lower()
        return exc.status_code in (429, 500, 502, 503, 504) or limited
    return isinstance(exc, (ConnectionError, TimeoutError))


def retry(fn, tries: int = 8):
    """Retry transient errors, backing off 2, 4, ... 60 s (with jitter): about 3 minutes in all, so a per-minute
    quota (Sheets: 60 reads per minute per user) has time to refill."""
    for attempt in range(tries):
        try:
            return fn()
        except Exception as exc:  # noqa: BLE001 - re-raised unless transient
            if not transient(exc) or attempt == tries - 1:
                raise
            time.sleep(min(2 ** attempt * 2, 60) * (1 + random.random() / 4))


def quote_sheet(title: str) -> str:
    return "'" + title.replace("'", "''") + "'"


def fetch(sheets, spreadsheet_id: str, ranges: list[tuple[str | None, str]]) -> dict:
    """The spreadsheet's title and sheets, with grid data for the (sheet, A1 range) pairs whose sheet exists.

    A sheet of None means the first sheet. Sheet names are matched like the grader does (exact, else ignoring case
    and quotes); a range on a sheet the spreadsheet lacks is left out, so the grader sees the sheet as missing."""
    from gsheets.grader.compare import find_sheet, first_sheet_title

    meta = retry(lambda: sheets.spreadsheets().get(spreadsheetId=spreadsheet_id, fields=META_FIELDS).execute())
    wanted = []
    for sheet, rng in ranges:
        found = find_sheet(meta, sheet if sheet is not None else first_sheet_title(meta))
        if found is not None:
            wanted.append(f"{quote_sheet(found['properties']['title'])}!{rng.replace('$', '')}")
    if not wanted:
        return meta
    data = retry(lambda: sheets.spreadsheets().get(spreadsheetId=spreadsheet_id, ranges=sorted(set(wanted)),
                                                   includeGridData=True, fields=DATA_FIELDS).execute())
    # Keep every sheet's properties (the data response lists only the sheets the ranges touch).
    have = {s["properties"]["title"] for s in data.get("sheets", [])}
    data.setdefault("sheets", []).extend(s for s in meta.get("sheets", []) if s["properties"]["title"] not in have)
    return data


def save(book: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(book, ensure_ascii=False), encoding="utf-8")


def load(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))
