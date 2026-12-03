"""Harbor environments for Google Sheets tasks (tasks-gsheets/, built by make_tasks.py --target gsheets).

- ``ssb_gsheets:SSBSheetsEnvironment``: on E2B (harbor/configs/oracle-gsheets.yaml, sweep-*-gsheets.yaml).
  Pre-build the template with ``python harbor/ssb_gsheets.py``.
- ``ssb_gsheets:SSBSheetsDockerEnvironment``: on local Docker, no E2B (harbor/configs/oracle-gsheets-docker.yaml),
  from the local image harbor/build_local_images.sh builds.

Both need ``PYTHONPATH=harbor``, and both do the same per trial (TrialSheetMixin, below).

The image is spreadsheet.Dockerfile plus SWE-agent/spreadsheet-gsheets.Dockerfile (the Sheets API client, the
grader and the agent's `gsheet` command), built as one E2B template. Per trial, on the host, signed in as the
`main` login profile:

- agent sandbox start: Drive-copies the task's frozen input Sheet into <SSB_DRIVE_PARENT>/runs/<job>/, names the
  copy after the trial, shares it (writer, no email) with the agent account, writes /mnt/spreadsheet_data/sheet.json
  ({id, url}) into the sandbox and gives it the agent profile's credentials (SSB_GOOGLE_AGENT_*). The agent account
  sees nothing but Sheets shared with it, and only this one while the trial runs.
- agent sandbox stop (Harbor stops it before a separate verifier starts): removes the agent's access, so the Sheet
  is frozen as the agent left it.
- verifier sandbox start: gives it the trial Sheet's ID (SSB_OUTPUT_SHEET_ID) and the read-only grader profile's
  credentials (SSB_GOOGLE_GRADER_*). The ID comes from the host's record, not from anything the agent wrote.

The record is <trial dir>/gsheets.json; `python -m gsheets cleanup --job jobs/<job>` trashes a job's copies.
Credentials: SSB_GOOGLE_AGENT_* / SSB_GOOGLE_GRADER_* from the environment (.env, `python -m gsheets export-env`),
else the token files in .secrets/.
"""

from __future__ import annotations

import asyncio
import datetime as dt
import json
import os
import sys
import tempfile
import threading
from pathlib import Path
from typing import override

from ssb_docker import SSBDockerEnvironment
from ssb_e2b import COPIED, DOCKERFILE, ROOT, SSBE2BEnvironment, _built, ensure_template, template_name

sys.path.insert(0, str(ROOT))  # the gsheets package (host side)

from gsheets import auth  # noqa: E402

LOCAL_IMAGE = "spreadsheetbench-v2-gsheets:pinned"
LAYER = ROOT / "SWE-agent" / "spreadsheet-gsheets.Dockerfile"
# Kept out of the build context on top of .dockerignore, and out of the template hash.
IGNORE = [".secrets", "gsheets/manifest", "gsheets/pipeline/fixes", "**/private_scripts", "convert_out"]
SKIP = ("gsheets/manifest", "gsheets/pipeline/fixes")
SHEET_JSON = "/mnt/spreadsheet_data/sheet.json"
RECORD = "gsheets.json"

_folder_lock = threading.Lock()
_folders: dict[str, str] = {}


def dockerfile_text() -> str:
    return DOCKERFILE.read_text() + "\n" + LAYER.read_text()


def gsheets_template_name() -> str:
    return template_name(dockerfile_text(), [*COPIED, ROOT / "gsheets"], prefix="ssb2-gsheets", skip=SKIP)


async def ensure_gsheets_template(log=print) -> str:
    return await ensure_template(log, gsheets_template_name(), dockerfile_text(), IGNORE)


def _profile_env(profile: str) -> dict[str, str]:
    """SSB_GOOGLE_<PROFILE>_* for a sandbox: from the host environment, else from the profile's token file."""
    prefix = f"SSB_GOOGLE_{profile.upper()}_"
    keys = [prefix + k for k in ("CLIENT_ID", "CLIENT_SECRET", "REFRESH_TOKEN", "EMAIL")]
    if all(os.environ.get(k) for k in keys[:3]):
        return {k: os.environ.get(k, "") for k in keys}
    return auth.export_env(profile)


def _runs_folder(drive, job: str) -> str:
    """<SSB_DRIVE_PARENT>/runs/<job>, created once per process."""
    from gsheets.drive import ensure_folder
    parent = os.environ.get("SSB_DRIVE_PARENT")
    if not parent:
        raise RuntimeError("set SSB_DRIVE_PARENT (the Drive folder ID for trial copies) in .env")
    with _folder_lock:
        if job not in _folders:
            _folders[job] = ensure_folder(drive, job, ensure_folder(drive, "runs", parent))
        return _folders[job]


def _create_trial_sheet(spec: dict, job: str, trial: str, agent_email: str) -> dict:
    from gsheets.drive import copy, drive_service, share
    drive = drive_service("main")
    copied = copy(drive, spec["input_sheet_id"], f"{trial}", _runs_folder(drive, job))
    # login --profile agent --allow-same-account (testing): the agent is the owner, nothing to share or revoke.
    same = agent_email.lower() == auth.account("main").lower()
    permission = None if same else share(drive, copied["id"], agent_email, "writer")
    return {"task_id": spec["task_id"], "category": spec["category"], "job": job, "trial": trial,
            "frozen_input_sheet_id": spec["input_sheet_id"], "sheet_id": copied["id"],
            "url": copied.get("webViewLink"), "agent": agent_email, "permission_id": permission,
            "created_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")}


def _revoke(record: dict) -> None:
    from gsheets.drive import drive_service, unshare
    if not record.get("permission_id"):  # the agent is the owner (--allow-same-account)
        return
    unshare(drive_service("main"), record["sheet_id"], record["permission_id"])


class TrialSheetMixin:
    """The per-trial Sheet (see the module docstring), for any Harbor environment class it is mixed into."""

    @property
    def _is_agent(self) -> bool:
        return self.session_id.endswith("__env")

    @property
    def _record_path(self) -> Path:
        return Path(self.trial_paths.trial_dir) / RECORD

    @override
    async def start(self, force_build: bool):
        if self._is_agent:
            record = await self._trial_sheet()
            self._persistent_env.update({**_profile_env("agent"), "SSB_SHEET_ID": record["sheet_id"],
                                         "SSB_SHEET_URL": record.get("url") or ""})
        else:
            if not self._record_path.exists():
                raise RuntimeError(f"no trial Sheet recorded at {self._record_path}")
            record = json.loads(self._record_path.read_text())
            self._persistent_env.update({**_profile_env("grader"), "SSB_OUTPUT_SHEET_ID": record["sheet_id"]})
        await super().start(force_build)
        if self._is_agent:
            with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False) as fh:
                json.dump({"id": record["sheet_id"], "url": record.get("url")}, fh)
            try:
                await self.upload_file(fh.name, SHEET_JSON)
            finally:
                os.unlink(fh.name)

    async def _trial_sheet(self) -> dict:
        if self._record_path.exists():  # a restarted environment keeps its Sheet
            record = json.loads(self._record_path.read_text())
            if not record.get("revoked_at"):
                return record
        spec = json.loads((Path(self.environment_dir).parent / "task.json").read_text())  # gsheets_tasks.py
        trial = Path(self.trial_paths.trial_dir).name
        job = Path(self.trial_paths.trial_dir).parent.name
        agent_email = _profile_env("agent").get("SSB_GOOGLE_AGENT_EMAIL") or auth.account("agent")
        record = await asyncio.to_thread(_create_trial_sheet, spec, job, trial, agent_email)
        self._record_path.write_text(json.dumps(record, indent=1))
        self.logger.info(f"trial Sheet {record['sheet_id']} " + (f"shared with {agent_email}" if record["permission_id"]
                         else f"not shared: the agent is the owner {agent_email} (--allow-same-account)"))
        return record

    @override
    async def stop(self, delete: bool):
        try:
            await super().stop(delete)
        finally:
            if self._is_agent and self._record_path.exists():
                record = json.loads(self._record_path.read_text())
                if not record.get("revoked_at"):
                    try:
                        await asyncio.to_thread(_revoke, record)
                        record["revoked_at"] = dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")
                        self._record_path.write_text(json.dumps(record, indent=1))
                    except Exception as exc:  # noqa: BLE001 - the trial still grades; say the access remains
                        self.logger.error(f"could not remove the agent's access to {record['sheet_id']}: {exc}")


class SSBSheetsEnvironment(TrialSheetMixin, SSBE2BEnvironment):
    """On E2B: SSBE2BEnvironment on the Sheets template, with a trial Sheet per trial."""

    @override
    async def _does_template_exist(self) -> bool:
        if self.task_env_config.docker_image != LOCAL_IMAGE:
            raise ValueError(f"SSBSheetsEnvironment expects docker_image {LOCAL_IMAGE!r}, "
                             f"got {self.task_env_config.docker_image!r}")
        self._template_name = gsheets_template_name()
        return self._template_name in _built

    @override
    async def _create_template(self):
        self._template_name = await ensure_gsheets_template(log=self.logger.info)


class SSBSheetsDockerEnvironment(TrialSheetMixin, SSBDockerEnvironment):
    """A trial Sheet on the selected local agent image, scored using the task's Sheets base image."""

    @override
    async def start(self, force_build: bool):
        # Validate the selection before creating or sharing a real Sheet.
        self._select_local_image(force_build)
        await super().start(force_build)


if __name__ == "__main__":
    print(asyncio.run(ensure_gsheets_template()))
