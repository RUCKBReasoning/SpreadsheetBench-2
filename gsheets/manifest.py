"""Which Google Sheets are each task's input and golden.

The published Sheets are listed in the dataset, one file per category next to dataset.json
(<data root>/<category>/google_sheets.json):
    [{"id": "13_01", "input": "https://docs.google.com/spreadsheets/d/<ID>/edit", "golden": "https://...",
      "sheets_modified": "2026-11-12T10:20Z", "excel_changed_after_conversion": []}, ...]

load() joins that list with the rows of dataset.json into the task list the task builder and the grader use:
    {"category": "Template", "source": {...},
     "tasks": {"13_01": {"input_sheet_id": "...", "golden_sheet_id": "...", "answer_position": "...",
                         "spreadsheet_path": "...", "golden_response_path": "...", "instruction": "...",
                         "known_differences": [...]}}}

Sheets you converted yourself (`python -m gsheets convert`, `manifest import`, `pipeline run --publish`) are recorded
in a local manifest of the same shape, gsheets/manifest/<category>.json. It is not committed, and it is used only when
asked for (`make_tasks.py --local-manifest`, `grade --manifest`, `manifest show --local`).

The frozen Sheets are never edited: runs work on copies. Both files name the golden Sheets, so neither reaches the
agent's image (.dockerignore); a task carries only its own row.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MANIFEST_DIR = ROOT / "gsheets" / "manifest"
DATA_ROOT = ROOT / "INPUT_DATA" / "spreadsheetbench-2-verified"
KNOWN = ROOT / "gsheets" / "pipeline" / "fixes" / "known_differences.json"
LINKS = "google_sheets.json"
ROW_KEYS = ("answer_position", "spreadsheet_path", "golden_response_path", "instruction", "excel_bug")
ROLES = (("input", "spreadsheet_path"), ("golden", "golden_response_path"))


def path_for(category: str) -> Path:
    """The local manifest of a category (Sheets converted here)."""
    return MANIFEST_DIR / f"{category}.json"


def links_path(category: str, data_root: Path = DATA_ROOT) -> Path:
    """The dataset's list of a category's published Sheets."""
    return data_root / category / LINKS


def sheet_id(link: str) -> str:
    """The Sheet ID in a docs.google.com link (a bare ID is returned as it is)."""
    m = re.search(r"/d/([A-Za-z0-9_-]+)", link or "")
    return m.group(1) if m else (link or "")


def sheet_url(sid: str) -> str:
    return f"https://docs.google.com/spreadsheets/d/{sid}/edit"


def dataset_rows(category: str, data_root: Path = DATA_ROOT, ids: list[str] | None = None) -> tuple[Path, list]:
    folder = data_root / category
    rows = json.loads((folder / "dataset.json").read_text(encoding="utf-8"))
    if ids:
        rows = [r for r in rows if str(r["id"]) in set(ids)]
    return folder, rows


def dataset_source(data_root: Path = DATA_ROOT) -> dict:
    """Identify local data by its path, or by its recorded release revision when available."""
    marker = data_root / ".hf-manifest.json"
    if not marker.exists():
        return {"data_root": str(data_root)}
    info = json.loads(marker.read_text(encoding="utf-8"))
    return {"hf_repo": info.get("repo"), "hf_commit": info.get("commit")}


def from_dataset(category: str, data_root: Path = DATA_ROOT) -> dict:
    """The category's tasks with the Sheets the dataset publishes for them. A row without both Sheets is reported
    and left out."""
    path = links_path(category, data_root)
    for required in (path, data_root / category / "dataset.json"):
        if not required.is_file():
            raise SystemExit(f"{required} not found. Extract the dataset under {data_root}. For Sheets you "
                             "converted yourself, use the local manifest (--local-manifest, --manifest).")
    links = {str(e["id"]): e for e in json.loads(path.read_text(encoding="utf-8"))}
    _, rows = dataset_rows(category, data_root)
    tasks, missing = {}, []
    for r in rows:
        e = links.get(str(r["id"])) or {}
        if not (e.get("input") and e.get("golden")):
            missing.append(str(r["id"]))
            continue
        tasks[str(r["id"])] = {"input_sheet_id": sheet_id(e["input"]), "golden_sheet_id": sheet_id(e["golden"]),
                               **{k: r[k] for k in ROW_KEYS if k in r},
                               **{k: e[k] for k in ("sheets_modified", "excel_changed_after_conversion") if e.get(k)}}
    if missing:
        print(f"{category}: no Sheets in {LINKS} for {len(missing)} task(s): {', '.join(missing[:20])}",
              file=sys.stderr)
    return {"category": category, "source": {**dataset_source(data_root), "file": f"{category}/{LINKS}"},
            "tasks": tasks}


def known_differences(category: str, file: Path | None = None) -> dict[str, list[dict]]:
    """{workbook path in the category: [{"cell", "reason"}]}: the accepted Excel-vs-Sheets cell differences of the
    converted files (gsheets/pipeline/fixes/known_differences.json)."""
    file = file or KNOWN
    if not file.exists():
        return {}
    doc = json.loads(file.read_text(encoding="utf-8"))
    out = {}
    for key, cells in (doc.get("verify") or {}).items():
        cat, _, rel = key.partition("/")
        if cat == category:
            out[rel] = [{"cell": c, "reason": (doc.get("reasons") or {}).get(key, "")} for c in cells]
    return out


def load(category: str, path: Path | None = None, data_root: Path = DATA_ROOT, local: bool = False) -> dict:
    """The category's tasks and their Sheets: from the dataset, or from a local manifest (`path`, or `local` for
    gsheets/manifest/<category>.json). Each task gets the known differences of its input and golden workbook. The
    grader changes no score for them: Sheets is graded against Sheets. It reports them, because they can move a cell
    between regression and modification compared with the Excel grading (an input cell that is #REF! in Excel but 0
    in Sheets, like the golden, is a regression cell only in Sheets)."""
    if path or local:
        path = path or path_for(category)
        if not path.exists():
            raise SystemExit(f"{path} not found: build it with `python -m gsheets convert --category {category} ...` "
                             f"or `python -m gsheets manifest import --category {category} --folder <Drive ID>`")
        doc = json.loads(path.read_text(encoding="utf-8"))
    else:
        doc = from_dataset(category, data_root)
    known = known_differences(category)
    for task in doc["tasks"].values():
        found = [{"role": role, "file": task[key], **cell}
                 for role, key in ROLES for cell in known.get(task.get(key, ""), [])]
        if found and not task.get("known_differences"):
            task["known_differences"] = found
    return doc


def save(category: str, tasks: dict, source: str | dict, path: Path | None = None) -> Path:
    """Merge `tasks` into the category's local manifest (same ids replaced)."""
    path = path or path_for(category)
    current = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {"tasks": {}}
    doc = {**{k: v for k, v in current.items() if k not in ("tasks", "category", "source", "updated")},
           "category": category, "source": source,
           "updated": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
           "tasks": dict(sorted({**current.get("tasks", {}), **tasks}.items()))}
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(doc, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    return path


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def convert(category: str, parent_folder: str, data_root: Path = DATA_ROOT, ids: list[str] | None = None,
            library: str = "native", folder_name: str | None = None, extra: list[str] | None = None) -> Path:
    """Convert the category's inputs and goldens (each file once) into Sheets and record them in the local manifest."""
    folder, rows = dataset_rows(category, data_root, ids)
    files = sorted({r[k] for r in rows for k in ("spreadsheet_path", "golden_response_path")})
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    out_dir = ROOT / "convert_out" / f"{category}_{stamp}_{library}"
    cmd = [sys.executable, "-m", "gsheets.convert", *[str(folder / f) for f in files], "--library", library,
           "--parent-folder", parent_folder, "--folder", folder_name or f"frozen_{category}_{stamp}",
           "--out-dir", str(out_dir), *(extra or [])]
    print("converting", len(files), "file(s):", " ".join(cmd[:4]), "...", file=sys.stderr)
    subprocess.run(cmd, check=True, cwd=ROOT)
    run = json.loads((out_dir / "manifest.json").read_text(encoding="utf-8"))
    by_file: dict[str, str] = {}
    failed = []
    for rec, rel in zip(run["files"], files):
        if rec.get("file_id") and not rec.get("error"):
            by_file[rel] = rec["file_id"]
        else:
            failed.append(f"{rel}: {rec.get('error', 'no Sheet')}")
    tasks = {}
    for r in rows:
        inp, gold = by_file.get(r["spreadsheet_path"]), by_file.get(r["golden_response_path"])
        if not (inp and gold):
            continue
        tasks[str(r["id"])] = {"input_sheet_id": inp, "golden_sheet_id": gold,
                               **{k: r[k] for k in ROW_KEYS if k in r},
                               "input_sha256": _sha256(folder / r["spreadsheet_path"]),
                               "golden_sha256": _sha256(folder / r["golden_response_path"])}
    for line in failed:
        print("conversion failed:", line, file=sys.stderr)
    path = save(category, tasks, f"converted {data_root.name}/{category} ({out_dir.name})")
    print(f"{len(tasks)}/{len(rows)} task(s) recorded in {path}; conversion report {out_dir / 'report.md'}",
          file=sys.stderr)
    return path


def _pairs(rows: list, found: dict[str, str]) -> tuple[dict[str, tuple[str, str]], list[str]]:
    """({task id: (input Sheet ID, golden Sheet ID)}, ids without both) for a Drive folder laid out like the
    dataset: the xlsx paths without .xlsx."""
    have, missing = {}, []
    for r in rows:
        inp, gold = (found.get(r[k].removesuffix(".xlsx")) for k in ("spreadsheet_path", "golden_response_path"))
        if inp and gold:
            have[str(r["id"])] = (inp, gold)
        else:
            missing.append(str(r["id"]))
    return have, missing


def import_folder(category: str, folder_id: str, data_root: Path = DATA_ROOT, ids: list[str] | None = None,
                  profile: str = "main", source: str | dict | None = None) -> Path:
    """Record Sheets already in a Drive folder that mirrors the dataset's layout (<folder>/spreadsheet/.../<name>,
    the xlsx paths without .xlsx) in the local manifest."""
    from gsheets.drive import drive_service, walk

    folder, rows = dataset_rows(category, data_root, ids)
    have, missing = _pairs(rows, walk(drive_service(profile), folder_id))
    tasks = {}
    for r in rows:
        if str(r["id"]) not in have:
            continue
        inp, gold = have[str(r["id"])]
        entry = {"input_sheet_id": inp, "golden_sheet_id": gold, **{k: r[k] for k in ROW_KEYS if k in r}}
        for role, key in ROLES:
            if (folder / r[key]).exists():
                entry[f"{role}_sha256"] = _sha256(folder / r[key])
        tasks[str(r["id"])] = entry
    if missing:
        print(f"no Sheet pair for {len(missing)} task(s): {', '.join(missing[:20])}", file=sys.stderr)
    path = save(category, tasks, source or f"drive folder {folder_id}")
    print(f"{len(tasks)}/{len(rows)} task(s) recorded in {path}", file=sys.stderr)
    return path


# The dataset's category names, and the folder names a converted copy in Drive may use for them.
CATEGORY_FOLDERS = {"Debugging": ("Debugging",), "Financial_Model": ("Financial_Model", "Financial Modeling"),
                    "Template": ("Template",)}


def _category_folders(drive, folder_id: str, data_root: Path, categories: list[str] | None) -> dict[str, str]:
    """{category: its Drive folder ID} for a converted dataset: a folder with one subfolder per category."""
    from gsheets.drive import subfolders

    found = subfolders(drive, folder_id)
    out = {}
    for category, names in CATEGORY_FOLDERS.items():
        if categories and category not in categories:
            continue
        folder = next((found[n] for n in names if n in found), None)
        if folder is None:
            print(f"{category}: no subfolder {' or '.join(map(repr, names))} in {folder_id}", file=sys.stderr)
        elif not (data_root / category / "dataset.json").exists():
            print(f"{category}: missing {data_root / category / 'dataset.json'}. Extract the dataset under {data_root}.",
                  file=sys.stderr)
        else:
            out[category] = folder
    unknown = sorted(set(found) - {n for names in CATEGORY_FOLDERS.values() for n in names})
    if unknown:
        print(f"subfolders not matched to a category: {', '.join(unknown)}", file=sys.stderr)
    return out


def import_dataset(folder_id: str, data_root: Path = DATA_ROOT, categories: list[str] | None = None,
                   ids: list[str] | None = None, profile: str = "main") -> dict[str, Path]:
    """Record a whole converted dataset in Drive in the local manifests: a folder with one subfolder per category
    (e.g. "Debugging", "Financial Modeling", "Template"), each laid out like the dataset. The rows (ids,
    instructions, answer_position) come from the local dataset under data_root.

    The Sheets do not record which xlsx they were converted from: the manifest says which Drive folder and which
    dataset commit were paired, and the oracle runs check that each pair is consistent."""
    from gsheets.drive import drive_service

    rows_from = dataset_source(data_root)
    return {category: import_folder(category, folder, data_root, ids, profile,
                                    source={"drive_dataset": folder_id, "drive_folder": folder, **rows_from})
            for category, folder in _category_folders(drive_service(profile), folder_id, data_root, categories).items()}


def export_links(folder_id: str, out_dir: Path, data_root: Path = DATA_ROOT, categories: list[str] | None = None,
                 profile: str = "main", refreshed: list[str] | None = None) -> dict[str, Path]:
    """Write each category's google_sheets.json for the dataset from a converted dataset in Drive (the layout
    import_dataset reads): out_dir/<category>/google_sheets.json, one entry per row that has both Sheets.

    sheets_modified is the later of the two Sheets' modification times in Drive. excel_changed_after_conversion
    (the roles whose workbook was edited after its Sheet was converted) is kept from data_root's current file for a
    task whose two Sheets are unchanged, and empty for new or replaced Sheets: export the links only for Sheets
    converted from the dataset revision in data_root. `refreshed` names tasks ("<category>/<id>") whose Sheets
    were brought up to date in place, under the same IDs: their list is emptied too.

    If the release includes manifest.json, out_dir/manifest.json also includes each new file's SHA-256."""
    from gsheets.drive import drive_service, walk

    drive = drive_service(profile)
    out = {}
    for category, folder in _category_folders(drive, folder_id, data_root, categories).items():
        times: dict[str, str] = {}
        _, rows = dataset_rows(category, data_root)
        have, missing = _pairs(rows, walk(drive, folder, times=times))
        current = links_path(category, data_root)
        old = {str(e["id"]): e for e in json.loads(current.read_text(encoding="utf-8"))} if current.exists() else {}
        entries, kept = [], 0
        for tid, (inp, gold) in have.items():
            prev = old.get(tid) or {}
            same = (sheet_id(prev.get("input", "")), sheet_id(prev.get("golden", ""))) == (inp, gold)
            kept += same
            keep_flag = same and f"{category}/{tid}" not in (refreshed or [])
            entries.append({"id": tid, "input": sheet_url(inp), "golden": sheet_url(gold),
                            "sheets_modified": max(times.get(inp, ""), times.get(gold, ""))[:16] + "Z",
                            "excel_changed_after_conversion": prev.get("excel_changed_after_conversion", [])
                            if keep_flag else []})
        path = out_dir / category / LINKS
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(entries, indent=1, ensure_ascii=False) + "\n", encoding="utf-8", newline="\n")
        print(f"{category}: {len(entries)}/{len(rows)} task(s) in {path} ({kept} with unchanged Sheets, "
              f"{len(entries) - kept} new or replaced)"
              + (f"; no Sheet pair for {', '.join(missing[:20])}" if missing else ""), file=sys.stderr)
        out[category] = path
    marker = data_root / "manifest.json"
    if not marker.exists():
        marker = data_root / ".hf-manifest.json"
    if out and marker.exists():
        # The dataset's manifest.json with the new files' hashes: the four files belong in one dataset commit.
        manifest = {k: v for k, v in json.loads(marker.read_text(encoding="utf-8")).items()
                    if k not in ("repo", "commit")}
        for category, path in out.items():
            manifest.setdefault("files", {})[f"{category}/{LINKS}"] = _sha256(path)
        (out_dir / "manifest.json").write_text(json.dumps(manifest, indent=1, ensure_ascii=False), encoding="utf-8",
                                               newline="\n")
    return out


def upload_links(out_dir: Path, data_root: Path = DATA_ROOT, token: str | None = None,
                 message: str = "Update the Google Sheets links") -> str:
    """Commit out_dir/<category>/google_sheets.json to the recorded dataset, with their sha256
    in the dataset's manifest.json. Needs a token that may write to the dataset,
    and data_root at the dataset's latest revision. Returns the new commit."""
    source = dataset_source(data_root)
    repo, commit = source.get("hf_repo"), source.get("hf_commit")
    if not (repo and commit):
        raise SystemExit(f"No publishing repository and revision recorded for {data_root}. "
                         f"The exported links are available at {out_dir} for manual publication.")
    files = sorted(out_dir.glob(f"*/{LINKS}"))
    if not files:
        raise SystemExit(f"no <category>/{LINKS} in {out_dir}")
    from huggingface_hub import CommitOperationAdd, HfApi
    api = HfApi(token=token)
    head = api.repo_info(repo, repo_type="dataset").sha
    if head != commit:
        raise SystemExit(f"{repo} is at {head[:10]}, {data_root} at {commit[:10]}. Extract the current release "
                         "and export the links again.")
    release = data_root / "manifest.json"
    if release.is_file():
        original = release.read_bytes()
    else:
        legacy = json.loads((data_root / ".hf-manifest.json").read_text(encoding="utf-8"))
        original = json.dumps({k: v for k, v in legacy.items() if k not in ("repo", "commit")},
                              indent=1, ensure_ascii=False).encode("utf-8")
    entries = api.get_paths_info(repo, ["manifest.json"], repo_type="dataset", revision=head)
    # The legacy provenance file stored parsed JSON, losing the release's final newline.
    candidates = [original] if release.is_file() else [original, original + b"\n"]
    for body in candidates:
        blob_id = hashlib.sha1(f"blob {len(body)}\0".encode() + body).hexdigest()
        if entries and blob_id == entries[0].blob_id:
            break
    else:
        raise SystemExit(f"Cannot verify the local release manifest against {repo}@{head[:10]}. "
                         f"Manually place that revision's original manifest.json at {release} and retry.")
    manifest = json.loads(body)
    for f in files:
        manifest["files"][f"{f.parent.name}/{LINKS}"] = _sha256(f)
    new_text = json.dumps(manifest, indent=1, ensure_ascii=False) + ("\n" if body.endswith(b"\n") else "")
    operations = [CommitOperationAdd(path_in_repo=f"{f.parent.name}/{LINKS}", path_or_fileobj=str(f)) for f in files]
    operations.append(CommitOperationAdd(path_in_repo="manifest.json", path_or_fileobj=new_text.encode("utf-8")))
    done = api.create_commit(repo, operations, commit_message=message, repo_type="dataset", parent_commit=head)
    return done.oid
