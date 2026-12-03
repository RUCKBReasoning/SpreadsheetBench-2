"""Drive, Sheets and Apps Script API helpers shared by the converter and the pilot."""

import datetime
import os
import re
import time

from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaFileUpload


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
GSHEET_MIME = "application/vnd.google-apps.spreadsheet"
WRITE_PAUSE = 1.1  # seconds between write chunks: Sheets allows 60 write requests a minute per user


def services(profile="main"):
    """(drive v3, sheets v4) clients signed in as the project login's profile (python -m gsheets login)."""
    # httplib2 refuses a gzip response that expands over 100x (DecodeRatioError); a full-grid read of a large
    # model (07, 11, 15, 19, 20 Financial Modeling) expands ~150x. Read at Http() creation, so set it first.
    os.environ.setdefault("httplib2_decode_limit_ratio", "1000")
    from gsheets.auth import credentials
    creds = credentials(profile)
    return (build("drive", "v3", credentials=creds, cache_discovery=False),
            build("sheets", "v4", credentials=creds, cache_discovery=False))


def script_service(profile="main"):
    """Apps Script API client. Needs `python -m gsheets login --with-apps-script` (the script.projects scope)."""
    from gsheets.auth import credentials
    return build("script", "v1", credentials=credentials(profile), cache_discovery=False)


def retry(fn, tries=8):  # backs off 2+4+...+128 s: rides out a per-minute quota reset and short outages
    for i in range(tries):
        try:
            return fn()
        except HttpError as e:
            if e.status_code in (429, 500, 502, 503) and i < tries - 1:
                time.sleep(2 ** i * 2)
                continue
            raise
        except (ConnectionError, TimeoutError):  # connection reset or dropped mid-request
            if i < tries - 1:
                time.sleep(2 ** i * 2)
                continue
            raise


def ensure_folder(drive, name, parent):
    """Folder `name` under the Drive folder `parent` (an ID), created if missing."""
    q = (f"'{parent}' in parents and name='{name}' and trashed=false "
         f"and mimeType='application/vnd.google-apps.folder'")
    found = drive.files().list(q=q, supportsAllDrives=True, includeItemsFromAllDrives=True,
                               fields="files(id)").execute()["files"]
    if found:
        return found[0]["id"]
    body = {"name": name, "parents": [parent], "mimeType": "application/vnd.google-apps.folder"}
    return drive.files().create(body=body, supportsAllDrives=True, fields="id").execute()["id"]


def upload_new(drive, path, name, folder_id):
    body = {"name": name, "parents": [folder_id], "mimeType": GSHEET_MIME}
    media = MediaFileUpload(str(path), mimetype=XLSX_MIME, resumable=True)
    return retry(lambda: drive.files().create(body=body, media_body=media, supportsAllDrives=True,
                                              fields="id,webViewLink").execute())


def upload_version(drive, file_id, path):
    media = MediaFileUpload(str(path), mimetype=XLSX_MIME, resumable=True)
    return retry(lambda: drive.files().update(fileId=file_id, media_body=media, supportsAllDrives=True,
                                              fields="id,mimeType,modifiedTime,version").execute())


def set_iterative(sheets, sid, max_iterations, threshold):
    """Turn on iterative calculation, which Google's xlsx import drops."""
    req = {"updateSpreadsheetProperties": {
        "properties": {"iterativeCalculationSettings": {"maxIterations": max_iterations,
                                                        "convergenceThreshold": threshold}},
        "fields": "iterativeCalculationSettings"}}
    retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": [req]}).execute())


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def sheet_range(title, a1=None):
    q = "'%s'" % title.replace("'", "''")
    return f"{q}!{a1}" if a1 else q


def read_sheets(sheets, sid, render="UNFORMATTED_VALUE", only=None):
    """{(sheet, A1): value} of every non-empty cell; only: read just these sheet titles."""
    meta = retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="sheets.properties.title").execute())
    titles = [s["properties"]["title"] for s in meta["sheets"]]
    if only is not None:
        titles = [t for t in titles if t in only]
    ranges = [sheet_range(t) for t in titles]
    res = retry(lambda: sheets.spreadsheets().values().batchGet(
        spreadsheetId=sid, ranges=ranges, valueRenderOption=render,
        dateTimeRenderOption="SERIAL_NUMBER").execute())
    out = {}
    for title, vr in zip(titles, res.get("valueRanges", [])):
        start = vr["range"].split("!")[-1].split(":")[0]
        m = re.match(r"([A-Z]+)(\d+)", start)
        c0, r0 = (col_to_num(m.group(1)), int(m.group(2))) if m else (1, 1)
        for i, row in enumerate(vr.get("values", [])):
            for j, v in enumerate(row):
                if v != "":
                    out[(title, f"{num_to_col(c0 + j)}{r0 + i}")] = v
    return out


# Error values can't be written as values, so write formulas that produce them
# (as library/features/datatables.js does).
ERROR_FORMULAS = {"#DIV/0!": "=1/0", "#N/A": "=NA()", "#NUM!": "=SQRT(-1)", "#REF!": "=#REF!",
                  "#VALUE!": '=VALUE("x")', "#NULL!": "=ERROR.TYPE(1)/0", "#NAME?": "=XL_NO_SUCH_FUNCTION()"}
EPOCH = datetime.datetime(1899, 12, 30)


def as_cell_value(v):
    """An openpyxl cached value as the Sheets API takes it: dates as serial numbers."""
    if isinstance(v, datetime.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, datetime.date):
        return (v - EPOCH.date()).days
    if isinstance(v, datetime.time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    if isinstance(v, datetime.timedelta):
        return v.total_seconds() / 86400
    return v


def write_values(sheets, sid, cells, chunk=2000):
    """cells: {(sheet title, A1): value} written as Excel had them, errors included. None → empty."""
    errors = {k: ERROR_FORMULAS[v] for k, v in cells.items() if isinstance(v, str) and v in ERROR_FORMULAS}
    plain = sorted((k, "" if v is None else as_cell_value(v)) for k, v in cells.items() if k not in errors)
    for i in range(0, len(plain), chunk):
        if i:
            time.sleep(WRITE_PAUSE)
        data = [{"range": sheet_range(t, a1), "values": [[v]]} for (t, a1), v in plain[i:i + chunk]]
        body = {"valueInputOption": "RAW", "data": data}
        retry(lambda: sheets.spreadsheets().values().batchUpdate(spreadsheetId=sid, body=body).execute())
    if errors:
        write_formulas(sheets, sid, errors)


def write_formulas(sheets, sid, cells, chunk=2000):
    """cells: {(sheet title, A1): formula}.

    Also how formulas are re-entered: Sheets keeps errors from import (#NAME? before the
    script existed, circular-reference errors before iteration was on) until a formula is
    entered again. Don't use findReplace "^=" for that: it corrupts some references
    (=V33/$V$33 became =#REF!/$V$33 in 03_04_Banking 'Macro sheet'!X33).
    """
    items = sorted(cells.items())
    for i in range(0, len(items), chunk):
        if i:
            time.sleep(WRITE_PAUSE)  # big models need dozens of chunks; the quota is 60 writes a minute
        data = [{"range": sheet_range(t, a1), "values": [[f]]} for (t, a1), f in items[i:i + chunk]]
        body = {"valueInputOption": "USER_ENTERED", "data": data}
        retry(lambda: sheets.spreadsheets().values().batchUpdate(spreadsheetId=sid, body=body).execute())


def add_sheet(sheets, sid, title, hidden=True, rows=100, cols=26):
    """Add a sheet (hidden by default) and return its sheetId."""
    req = {"addSheet": {"properties": {"title": title, "hidden": hidden,
                                       "gridProperties": {"rowCount": rows, "columnCount": cols}}}}
    r = retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": [req]}).execute())
    return r["replies"][0]["addSheet"]["properties"]["sheetId"]


def add_named_ranges(sheets, sid, ranges):
    """ranges: {name: (sheetId, r0, c0, r1, c1)}, 0-based, end exclusive."""
    reqs = [{"addNamedRange": {"namedRange": {"name": n, "range": {
        "sheetId": s, "startRowIndex": r0, "startColumnIndex": c0, "endRowIndex": r1, "endColumnIndex": c1}}}}
        for n, (s, r0, c0, r1, c1) in ranges.items()]
    if reqs:
        retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={"requests": reqs}).execute())


def write_block(sheets, sid, title, r0, c0, rows, input_option="USER_ENTERED", chunk_cells=40000):
    """Write a rectangle of values or formulas at 0-based (r0, c0), one range per chunk of rows
    of at most chunk_cells cells (write_formulas' one range per cell is far too slow for helper
    sheets; one request for a whole wide helper sheet can pass the API's request size limit)."""
    w = max((len(r) for r in rows), default=0)
    chunk_rows = max(1, chunk_cells // max(w, 1))
    for i in range(0, len(rows), chunk_rows):
        if i:
            time.sleep(WRITE_PAUSE)
        part = rows[i:i + chunk_rows]
        a1 = f"{num_to_col(c0 + 1)}{r0 + i + 1}:{num_to_col(c0 + w)}{r0 + i + len(part)}"
        body = {"valueInputOption": input_option, "data": [{"range": sheet_range(title, a1), "values": part}]}
        retry(lambda: sheets.spreadsheets().values().batchUpdate(spreadsheetId=sid, body=body).execute())


def add_notes(sheets, sid, notes):
    """notes: {(sheet title, A1): text} set as cell notes."""
    if not notes:
        return
    meta = retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="sheets.properties(sheetId,title)").execute())
    ids = {s["properties"]["title"]: s["properties"]["sheetId"] for s in meta["sheets"]}
    reqs = []
    for (t, a1), text in notes.items():
        m = re.match(r"([A-Z]+)(\d+)$", a1)
        r, c = int(m.group(2)) - 1, col_to_num(m.group(1)) - 1
        reqs.append({"updateCells": {"range": {"sheetId": ids[t], "startRowIndex": r, "endRowIndex": r + 1,
                                                "startColumnIndex": c, "endColumnIndex": c + 1},
                                     "rows": [{"values": [{"note": text}]}], "fields": "note"}})
    for i in range(0, len(reqs), 500):
        body = {"requests": reqs[i:i + 500]}
        retry(lambda: sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body=body).execute())
