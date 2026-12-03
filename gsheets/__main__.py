"""Google Sheets runs of SpreadsheetBench 2 Verified: login, conversion, manifest, grading, cleanup.

    uv run python -m gsheets login [--profile main|grader|agent] [--no-browser] [--with-apps-script]
                                   [--allow-same-account]
    uv run python -m gsheets whoami [--profile P]
    uv run python -m gsheets logout [--profile P] [--revoke]
    uv run python -m gsheets export-env --profile grader|agent [--env-file .env]
    uv run python -m gsheets manifest show --category C [--local]
    uv run python -m gsheets grade --category C --id T --output-sheet <Sheet ID>   (--help for the rest)
    uv run python -m gsheets convert --category C --parent-folder <Drive ID> [--id ...] [--library native]
    uv run python -m gsheets manifest import-dataset --folder <Drive ID of a converted dataset> [--category C]
    uv run python -m gsheets manifest import --category C --folder <Drive ID> [--id ...]
    uv run python -m gsheets manifest export-links --folder <Drive ID of the converted dataset> [--out DIR] [--upload]
                                                   [--refreshed CATEGORY/ID ...]
    uv run python -m gsheets cleanup --job jobs/<job> [--dry-run]
    uv run python -m gsheets pipeline run --category C [--id ...] [--engine auto|excel|libreoffice] [--publish <ID>]
    uv run python -m gsheets pipeline align --drive-folder <ID> --category NAME [--dry-run] | --undo
    uv run python -m gsheets pipeline iteration [--category C] [--dry-run] | --undo

The Running Code section of the root README walks through it from adding the OAuth client to a Harbor run.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

from gsheets import auth
from gsheets.manifest import DATA_ROOT

ROOT = Path(__file__).resolve().parent.parent


def _profile(p: argparse.ArgumentParser, default: str = "main") -> None:
    p.add_argument("--profile", default=default, choices=list(auth.PROFILES))


def cmd_login(a) -> int:
    info = auth.login(a.profile, open_browser=not a.no_browser, apps_script=a.with_apps_script, port=a.port,
                      allow_same_account=a.allow_same_account)
    print(f"signed in as {info.get('email')} (profile {a.profile}); token: {auth.token_path(a.profile)}")
    return 0


def cmd_whoami(a) -> int:
    print(json.dumps(auth.whoami(a.profile), indent=1))
    return 0


def cmd_logout(a) -> int:
    auth.logout(a.profile, revoke=a.revoke)
    print(f"logged out of profile {a.profile}" + (" (grant revoked)" if a.revoke else ""))
    return 0


def cmd_export_env(a) -> int:
    values = auth.export_env(a.profile)
    if a.env_file:
        auth.write_env_file(values, a.env_file)
        print(f"wrote {', '.join(values)} to {a.env_file}")
    else:
        print("\n".join(f"{k}={v}" for k, v in values.items()))
    return 0


def cmd_convert(a) -> int:
    from gsheets import manifest
    manifest.convert(a.category, a.parent_folder, a.data_root, a.id, a.library, a.folder)
    return 0


def cmd_manifest(a) -> int:
    from gsheets import manifest
    if a.action == "import-dataset":
        if not a.folder:
            raise SystemExit("manifest import-dataset needs --folder <Drive folder ID of the converted dataset>")
        for category, path in manifest.import_dataset(a.folder, a.data_root, [a.category] if a.category else None,
                                                      a.id, a.profile).items():
            print(f"{category}: {path}")
        return 0
    if a.action == "export-links":
        if not a.folder:
            raise SystemExit("manifest export-links needs --folder <Drive folder ID of the converted dataset>")
        out = a.out or ROOT / "convert_out" / "links"
        for category, path in manifest.export_links(a.folder, out, a.data_root, [a.category] if a.category else None,
                                                    a.profile, a.refreshed).items():
            print(f"{category}: {path}")
        if a.upload:
            token = next((os.environ[v] for v in ("HF_TOKEN", "HF_ACCESS_TOKEN") if os.environ.get(v)), None)
            print(f"uploaded: dataset commit {manifest.upload_links(out, a.data_root, token, a.message)}")
        return 0
    if not a.category:
        raise SystemExit(f"manifest {a.action} needs --category")
    if a.action == "import":
        if not a.folder:
            raise SystemExit("manifest import needs --folder <Drive folder ID>")
        manifest.import_folder(a.category, a.folder, a.data_root, a.id, a.profile)
    else:
        doc = manifest.load(a.category, data_root=a.data_root, local=a.local)
        print(f"{doc['category']}: {len(doc['tasks'])} task(s), source {doc.get('source')}"
              + (f", updated {doc['updated']}" if doc.get("updated") else ""))
        for tid, t in doc["tasks"].items():
            kd = len(t.get("known_differences") or [])
            print(f"  {tid}  input {t['input_sheet_id']}  golden {t['golden_sheet_id']}"
                  + (f"  known differences: {kd}" if kd else ""))
    return 0


def cmd_cleanup(a) -> int:
    from gsheets.drive import drive_service, trash, unshare
    records = sorted(Path(a.job).glob("*/gsheets.json"))
    if not records:
        print(f"no trial Sheets recorded under {a.job}")
        return 0
    drive = None if a.dry_run else drive_service("main")
    for path in records:
        rec = json.loads(path.read_text(encoding="utf-8"))
        print(f"{'would trash' if a.dry_run else 'trash'} {rec['sheet_id']}  ({path.parent.name})")
        if drive is not None:
            if rec.get("permission_id"):
                unshare(drive, rec["sheet_id"], rec["permission_id"])
            trash(drive, rec["sheet_id"])
            rec["trashed"] = True
            path.write_text(json.dumps(rec, indent=1), encoding="utf-8")
    return 0


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if argv[:1] == ["grade"]:  # its own parser
        from gsheets.grader.grade import main as grade_main
        return grade_main(argv[1:])
    if argv[:1] == ["pipeline"]:  # its own parsers (gsheets/pipeline)
        from gsheets.pipeline import main as pipeline_main
        return pipeline_main(argv[1:])
    ap = argparse.ArgumentParser(prog="python -m gsheets", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("login", help="sign in a profile in the browser; token saved in .secrets/")
    _profile(p)
    p.add_argument("--no-browser", action="store_true", help="print the sign-in URL instead of opening a browser")
    p.add_argument("--with-apps-script", action="store_true", help="also the script.projects scope (converter "
                   "--library required|full)")
    p.add_argument("--port", type=int, default=0, help="local redirect port (default: any free port)")
    p.add_argument("--allow-same-account", action="store_true", help="testing only: let the agent profile be your "
                   "own account (no separate agent account); trial Sheets are then not shared")
    p.set_defaults(fn=cmd_login)

    p = sub.add_parser("whoami", help="the profile's account and granted scopes")
    _profile(p)
    p.set_defaults(fn=cmd_whoami)

    p = sub.add_parser("logout", help="delete the profile's token")
    _profile(p)
    p.add_argument("--revoke", action="store_true", help="also revoke the grant at Google. This signs out every "
                   "profile of the same account (main and grader share one)")
    p.set_defaults(fn=cmd_logout)

    p = sub.add_parser("export-env", help="SSB_GOOGLE_<PROFILE>_* variables for sandboxes (.env)")
    _profile(p, "grader")
    p.add_argument("--env-file", type=Path, help="write them into this file instead of printing")
    p.set_defaults(fn=cmd_export_env)

    p = sub.add_parser("convert", help="convert a category's inputs and goldens to Sheets; record them in the local manifest")
    p.add_argument("--category", required=True)
    p.add_argument("--parent-folder", required=True, help="Drive folder ID; a frozen_<category>_<time> folder is "
                   "created in it")
    p.add_argument("--folder", help="name of the folder to create instead")
    p.add_argument("--id", action="append", help="only these task ids")
    p.add_argument("--library", default="native", choices=["native", "none", "required", "full"])
    p.add_argument("--data-root", type=Path, default=DATA_ROOT)
    p.set_defaults(fn=cmd_convert)

    p = sub.add_parser("manifest", help="show each task's Sheets; record Sheets already in Drive in the local "
                       "manifest; write the dataset's google_sheets.json from a converted dataset in Drive")
    p.add_argument("action", choices=["show", "import-dataset", "import", "export-links"])
    p.add_argument("--category", help="the category (show, import; import-dataset, export-links: only this one)")
    p.add_argument("--local", action="store_true", help="show: the local manifest (gsheets/manifest/), not the "
                   "dataset's google_sheets.json")
    p.add_argument("--folder", help="import-dataset, export-links: the Drive folder with one subfolder per category; "
                   "import: one category's folder, laid out like the dataset (spreadsheet/.../<name>)")
    p.add_argument("--out", type=Path, help="export-links: where to write <category>/google_sheets.json "
                   "(default convert_out/links)")
    p.add_argument("--upload", action="store_true", help="export-links: also commit the files to the dataset on "
                   "Hugging Face (HF_TOKEN with write access)")
    p.add_argument("--message", default="Update the Google Sheets links", help="export-links --upload: the "
                   "commit message")
    p.add_argument("--refreshed", action="append", metavar="CATEGORY/ID", help="export-links: a task whose Sheets "
                   "were brought up to date in place (same IDs), e.g. Financial_Model/04_04; its "
                   "excel_changed_after_conversion list is emptied (repeatable)")
    p.add_argument("--id", action="append")
    p.add_argument("--data-root", type=Path, default=DATA_ROOT)
    _profile(p)
    p.set_defaults(fn=cmd_manifest)

    p = sub.add_parser("cleanup", help="trash a Harbor job's trial Sheets")
    p.add_argument("--job", required=True, help="the job directory, e.g. jobs/oracle-gsheets")
    p.add_argument("--dry-run", action="store_true")
    p.set_defaults(fn=cmd_cleanup)

    a = ap.parse_args(argv)
    try:
        return a.fn(a)
    except auth.LoginRequired as exc:
        print(exc, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
