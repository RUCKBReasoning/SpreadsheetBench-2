"""Bind the bundled library to a converted Sheet as a container-bound Apps Script project."""

import json

from .google import retry
from .library import manifest


def spreadsheet_time_zone(sheets, sid):
    props = retry(lambda: sheets.spreadsheets().get(spreadsheetId=sid, fields="properties.timeZone").execute())
    return props["properties"].get("timeZone")


def attach(script, sheets, sid, code, title):
    """Create the bound project and upload Code.gs and the manifest; returns the script ID.

    Formulas imported as #NAME? only pick up the custom functions once re-entered, which
    the caller does (google.write_formulas).
    """
    files = [
        {"name": "appsscript", "type": "JSON",
         "source": json.dumps(manifest(spreadsheet_time_zone(sheets, sid)), indent=2)},
        {"name": "Code", "type": "SERVER_JS", "source": code},
    ]
    proj = retry(lambda: script.projects().create(body={"title": title, "parentId": sid}).execute())
    retry(lambda: script.projects().updateContent(scriptId=proj["scriptId"], body={"files": files}).execute())
    return proj["scriptId"]
