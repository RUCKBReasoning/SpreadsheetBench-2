"""Publish step (only with --publish FOLDER): move each passing Sheet into a Drive folder that mirrors the dataset,
<FOLDER>/<category Drive name>/<path of the xlsx without .xlsx>, e.g.
    <FOLDER>/Template/spreadsheet/01_bond_accounting/01_01_golden

A Sheet already at that path is not deleted: it moves to <FOLDER>/replaced_<date>/ with a tag in its name, and
published.json in the run folder records both IDs, so a publish can be undone by moving them back.
"""

from __future__ import annotations

from pathlib import PurePosixPath

from .common import DRIVE_NAME, now

FOLDER = "application/vnd.google-apps.folder"


def _q(s: str) -> str:
    return s.replace("\\", "\\\\").replace("'", "\\'")


class Tree:
    """Folder IDs by path under a Drive folder, created on demand."""

    def __init__(self, drive, top):
        self.drive, self.cache = drive, {(): top}

    def find(self, parent, name, folder=None):
        from gsheets.convert.google import retry
        cond = f"'{parent}' in parents and name='{_q(name)}' and trashed=false"
        if folder is True:
            cond += f" and mimeType='{FOLDER}'"
        elif folder is False:
            cond += f" and mimeType!='{FOLDER}'"
        return retry(lambda: self.drive.files().list(q=cond, fields="files(id,name,mimeType)", supportsAllDrives=True,
                                                     includeItemsFromAllDrives=True, corpora="allDrives").execute())["files"]

    def folder(self, parts) -> str:
        from gsheets.convert.google import retry
        parts = tuple(parts)
        if parts not in self.cache:
            parent = self.folder(parts[:-1])
            found = self.find(parent, parts[-1], folder=True)
            if found:
                self.cache[parts] = found[0]["id"]
            else:
                body = {"name": parts[-1], "parents": [parent], "mimeType": FOLDER}
                self.cache[parts] = retry(lambda: self.drive.files().create(
                    body=body, supportsAllDrives=True, fields="id").execute())["id"]
        return self.cache[parts]


def drive_rel(key: str) -> str:
    """Dataset key -> path under the publish folder (category Drive name, no .xlsx)."""
    cat, rest = key.split("/", 1)
    return f"{DRIVE_NAME[cat]}/{PurePosixPath(rest).with_suffix('')}"


class Publisher:
    def __init__(self, drive, top: str, tag: str):
        from gsheets.convert.google import retry
        self.drive, self.retry, self.tree, self.tag = drive, retry, Tree(drive, top), tag
        self._replaced = None

    def _move(self, fid, dest, name):
        meta = self.retry(lambda: self.drive.files().get(fileId=fid, fields="id,name,parents",
                                                         supportsAllDrives=True).execute())
        if meta.get("parents") == [dest] and meta["name"] == name:
            return
        self.retry(lambda: self.drive.files().update(
            fileId=fid, body={"name": name}, addParents=dest,
            removeParents=",".join(p for p in meta.get("parents", []) if p != dest),
            supportsAllDrives=True, fields="id").execute())

    def replaced_folder(self):
        if self._replaced is None:
            self._replaced = self.tree.folder((f"replaced_{now():%Y-%m-%d}",))
        return self._replaced

    def publish(self, sheet_id: str, rel: str) -> str | None:
        """Move the Sheet to <top>/<rel>; returns the ID of a Sheet it replaced there, if any."""
        parts = rel.split("/")
        dest = self.tree.folder(parts[:-1])
        old = [f["id"] for f in self.tree.find(dest, parts[-1], folder=False) if f["id"] != sheet_id]
        for fid in old:
            self._move(fid, self.replaced_folder(), f"{parts[-1]} [replaced {self.tag}]")
        self._move(sheet_id, dest, parts[-1])
        return old[0] if old else None
