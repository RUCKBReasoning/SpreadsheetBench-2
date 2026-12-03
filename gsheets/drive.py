"""Drive operations for Sheets runs: copy a frozen Sheet per trial, share it with the agent, freeze, clean up."""

from __future__ import annotations

import os

FOLDER_MIME = "application/vnd.google-apps.folder"
SHEET_MIME = "application/vnd.google-apps.spreadsheet"


def drive_service(profile: str = "main"):
    os.environ.setdefault("httplib2_decode_limit_ratio", "1000")
    from googleapiclient.discovery import build

    from gsheets.auth import credentials
    return build("drive", "v3", credentials=credentials(profile), cache_discovery=False)


def _retry(fn):
    from gsheets.grader.sheets_io import retry
    return retry(fn)


def ensure_folder(drive, name: str, parent: str) -> str:
    """ID of the folder `name` under `parent`, created if missing."""
    escaped = name.replace("\\", "\\\\").replace("'", "\\'")
    q = f"'{parent}' in parents and name='{escaped}' and trashed=false and mimeType='{FOLDER_MIME}'"
    found = _retry(lambda: drive.files().list(q=q, supportsAllDrives=True, includeItemsFromAllDrives=True,
                                              fields="files(id)").execute())["files"]
    if found:
        return found[0]["id"]
    body = {"name": name, "parents": [parent], "mimeType": FOLDER_MIME}
    return _retry(lambda: drive.files().create(body=body, supportsAllDrives=True, fields="id").execute())["id"]


def copy(drive, file_id: str, name: str, parent: str) -> dict:
    body = {"name": name, "parents": [parent]}
    return _retry(lambda: drive.files().copy(fileId=file_id, body=body, supportsAllDrives=True,
                                             fields="id,name,webViewLink").execute())


def share(drive, file_id: str, email: str, role: str = "writer") -> str:
    """Give `email` access without a notification email; returns the permission ID (for unshare)."""
    from googleapiclient.errors import HttpError
    body = {"type": "user", "role": role, "emailAddress": email}
    try:
        return _retry(lambda: drive.permissions().create(fileId=file_id, body=body, sendNotificationEmail=False,
                                                         supportsAllDrives=True, fields="id").execute())["id"]
    except HttpError as exc:
        if exc.resp.status in (400, 403):
            raise RuntimeError(
                f"Drive refused to share {file_id} with {email} ({exc.resp.status}: {exc.reason}). If {email} is "
                "outside your workspace, the workspace may block sharing outside the organization: try sharing any "
                "Sheet with that address in the Drive UI.") from exc
        raise


def unshare(drive, file_id: str, permission_id: str) -> None:
    from googleapiclient.errors import HttpError
    try:
        _retry(lambda: drive.permissions().delete(fileId=file_id, permissionId=permission_id,
                                                  supportsAllDrives=True).execute())
    except HttpError as exc:
        if exc.status_code != 404:  # already gone
            raise


def trash(drive, file_id: str) -> None:
    _retry(lambda: drive.files().update(fileId=file_id, body={"trashed": True}, supportsAllDrives=True).execute())


def walk(drive, folder_id: str, prefix: str = "", times: dict[str, str] | None = None) -> dict[str, str]:
    """{"sub/folder/name": file ID} for every Google Sheet under the folder, recursively. `times`, when given, is
    filled with {file ID: Drive's modifiedTime}."""
    out: dict[str, str] = {}
    token = None
    while True:
        page = _retry(lambda: drive.files().list(
            q=f"'{folder_id}' in parents and trashed=false", supportsAllDrives=True, includeItemsFromAllDrives=True,
            fields="nextPageToken,files(id,name,mimeType,modifiedTime)", pageSize=1000, pageToken=token).execute())
        for f in page["files"]:
            path = f"{prefix}{f['name']}"
            if f["mimeType"] == FOLDER_MIME:
                out.update(walk(drive, f["id"], path + "/", times))
            elif f["mimeType"] == SHEET_MIME:
                out[path] = f["id"]
                if times is not None:
                    times[f["id"]] = f.get("modifiedTime", "")
        token = page.get("nextPageToken")
        if not token:
            return out


def subfolders(drive, folder_id: str) -> dict[str, str]:
    """{name: folder ID} of the folder's direct subfolders."""
    q = f"'{folder_id}' in parents and trashed=false and mimeType='{FOLDER_MIME}'"
    page = _retry(lambda: drive.files().list(q=q, supportsAllDrives=True, includeItemsFromAllDrives=True,
                                             fields="files(id,name)", pageSize=1000).execute())
    return {f["name"]: f["id"] for f in page["files"]}
