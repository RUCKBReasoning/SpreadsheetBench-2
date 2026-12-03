"""The task list: the dataset's google_sheets.json, local manifests, and the links exported from Drive (fake Drive)."""

import hashlib
import json
import sys
from types import SimpleNamespace

import pytest

from gsheets import drive, manifest

ROWS = [{"id": "01_01", "spreadsheet_path": "spreadsheet/01_P/01_01_input.xlsx",
         "golden_response_path": "spreadsheet/01_P/01_golden.xlsx", "answer_position": "A1:B2",
         "instruction": "do it"},
        {"id": "01_02", "spreadsheet_path": "spreadsheet/01_P/01_02_input.xlsx",
         "golden_response_path": "spreadsheet/01_P/01_golden.xlsx", "answer_position": "A1", "instruction": "x"}]


def url(sheet_id):
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/edit"


def dataset(tmp_path, links=None):
    data = tmp_path / "data"
    (data / "Financial_Model").mkdir(parents=True)
    (data / "Financial_Model" / "dataset.json").write_text(json.dumps(ROWS), encoding="utf-8")
    (data / ".hf-manifest.json").write_text(json.dumps({"repo": "org/ds", "commit": "abc123"}), encoding="utf-8")
    if links is not None:
        (data / "Financial_Model" / "google_sheets.json").write_text(json.dumps(links), encoding="utf-8")
    return data


def test_load_reads_the_datasets_links(tmp_path, monkeypatch, capsys):
    data = dataset(tmp_path, [{"id": "01_01", "input": url("S-in"), "golden": url("S-gold"),
                               "sheets_modified": "2026-11-12T10:20Z", "excel_changed_after_conversion": []}])
    known = tmp_path / "known.json"
    known.write_text(json.dumps({
        "verify": {"Financial_Model/spreadsheet/01_P/01_golden.xlsx": ["Model!C5"],
                   "Template/spreadsheet/01_P/01_golden.xlsx": ["Model!C9"]},
        "reasons": {"Financial_Model/spreadsheet/01_P/01_golden.xlsx": "XIRR does not converge"}}), encoding="utf-8")
    monkeypatch.setattr(manifest, "KNOWN", known)

    doc = manifest.load("Financial_Model", data_root=data)
    assert doc["source"] == {"hf_repo": "org/ds", "hf_commit": "abc123", "file": "Financial_Model/google_sheets.json"}
    task = doc["tasks"]["01_01"]
    assert (task["input_sheet_id"], task["golden_sheet_id"]) == ("S-in", "S-gold")
    assert task["answer_position"] == "A1:B2" and task["instruction"] == "do it"
    assert task["known_differences"] == [{"role": "golden", "file": "spreadsheet/01_P/01_golden.xlsx",
                                          "cell": "Model!C5", "reason": "XIRR does not converge"}]
    assert "01_02" not in doc["tasks"]  # no Sheets listed for it: reported, not in the task list
    assert "01_02" in capsys.readouterr().err


def test_load_reads_a_local_manifest_on_request(tmp_path, monkeypatch):
    monkeypatch.setattr(manifest, "MANIFEST_DIR", tmp_path / "manifest")
    monkeypatch.setattr(manifest, "KNOWN", tmp_path / "none.json")
    manifest.save("Template", {"13_01": {"input_sheet_id": "I", "golden_sheet_id": "G", "answer_position": "A1",
                                         "spreadsheet_path": "spreadsheet/a.xlsx"}}, "converted here")
    doc = manifest.load("Template", local=True)
    assert doc["source"] == "converted here" and doc["tasks"]["13_01"]["golden_sheet_id"] == "G"
    assert manifest.load("Template", path=tmp_path / "manifest" / "Template.json")["tasks"].keys() == {"13_01"}


def test_load_from_manually_extracted_data(tmp_path):
    data = dataset(tmp_path, [{"id": "01_01", "input": "I", "golden": "G"}])
    (data / ".hf-manifest.json").unlink()
    doc = manifest.load("Financial_Model", data_root=data)
    assert doc["source"]["data_root"] == str(data)
    assert doc["tasks"]["01_01"]["golden_sheet_id"] == "G"


def test_upload_updates_only_links_from_verified_local_manifest(tmp_path, monkeypatch):
    data = dataset(tmp_path)
    release = data / "manifest.json"
    release.write_bytes(b'{"files":{"old.xlsx":"original"}}\n')
    original = release.read_bytes()
    blob = hashlib.sha1(f"blob {len(original)}\0".encode() + original).hexdigest()
    out = tmp_path / "links"
    links = out / "Template" / manifest.LINKS
    links.parent.mkdir(parents=True)
    links.write_bytes(b"[]")
    sent = []

    def commit(repo, operations, **kw):
        assert repo == "org/ds" and kw["parent_commit"] == "abc123"
        sent.extend(operations)
        return SimpleNamespace(oid="next")

    api = SimpleNamespace(repo_info=lambda *a, **kw: SimpleNamespace(sha="abc123"),
                          get_paths_info=lambda *a, **kw: [SimpleNamespace(blob_id=blob)],
                          create_commit=commit)
    monkeypatch.setitem(sys.modules, "huggingface_hub",
                        SimpleNamespace(HfApi=lambda token: api, CommitOperationAdd=SimpleNamespace))
    assert manifest.upload_links(out, data) == "next"
    assert json.loads(sent[1].path_or_fileobj)["files"] == {
        "old.xlsx": "original", "Template/google_sheets.json": hashlib.sha256(b"[]").hexdigest()}
    release.write_text('{"files": {}}')
    with pytest.raises(SystemExit, match="Cannot verify"):
        manifest.upload_links(out, data)
    assert len(sent) == 2


def test_import_dataset_maps_category_folders(tmp_path, monkeypatch, capsys):
    data = dataset(tmp_path)
    folders = {"root": {"Financial Modeling": "fm", "Notes": "n"}}
    sheets = {"fm": {"spreadsheet/01_P/01_01_input": "S-in", "spreadsheet/01_P/01_golden": "S-gold"}}
    monkeypatch.setattr(drive, "drive_service", lambda profile="main": object())
    monkeypatch.setattr(drive, "subfolders", lambda d, fid: folders[fid])
    monkeypatch.setattr(drive, "walk", lambda d, fid, times=None: sheets[fid])
    monkeypatch.setattr(manifest, "MANIFEST_DIR", tmp_path / "manifest")

    out = manifest.import_dataset("root", data)
    assert list(out) == ["Financial_Model"]
    doc = json.loads(out["Financial_Model"].read_text(encoding="utf-8"))
    assert doc["source"] == {"drive_dataset": "root", "drive_folder": "fm", "hf_repo": "org/ds", "hf_commit": "abc123"}
    assert doc["tasks"]["01_01"]["input_sheet_id"] == "S-in"
    assert doc["tasks"]["01_01"]["golden_sheet_id"] == "S-gold"
    assert doc["tasks"]["01_01"]["answer_position"] == "A1:B2"
    assert "01_02" not in doc["tasks"]  # its input Sheet is missing: reported, not recorded
    err = capsys.readouterr().err
    assert "01_02" in err and "Notes" in err


def test_export_links_keeps_the_flag_of_unchanged_sheets(tmp_path, monkeypatch):
    data = dataset(tmp_path, [
        {"id": "01_01", "input": url("S-in"), "golden": url("S-gold"), "sheets_modified": "2026-11-10T08:07Z",
         "excel_changed_after_conversion": ["input"]},
        {"id": "01_02", "input": url("S-old"), "golden": url("S-gold"), "sheets_modified": "2026-11-10T08:07Z",
         "excel_changed_after_conversion": ["input"]}])
    sheets = {"spreadsheet/01_P/01_01_input": "S-in", "spreadsheet/01_P/01_02_input": "S-new",
              "spreadsheet/01_P/01_golden": "S-gold"}
    stamps = {"S-in": "2026-11-10T08:07:11.000Z", "S-new": "2026-11-12T10:20:59.123Z",
              "S-gold": "2026-11-11T05:43:00.000Z"}

    def walk(d, fid, times=None):
        times.update(stamps)
        return sheets

    monkeypatch.setattr(drive, "drive_service", lambda profile="main": object())
    monkeypatch.setattr(drive, "subfolders", lambda d, fid: {"Financial_Model": "fm"})
    monkeypatch.setattr(drive, "walk", walk)

    out = manifest.export_links("root", tmp_path / "links", data)
    entries = json.loads(out["Financial_Model"].read_text(encoding="utf-8"))
    assert entries == [
        {"id": "01_01", "input": url("S-in"), "golden": url("S-gold"), "sheets_modified": "2026-11-11T05:43Z",
         "excel_changed_after_conversion": ["input"]},   # both Sheets as published: the flag stays
        {"id": "01_02", "input": url("S-new"), "golden": url("S-gold"), "sheets_modified": "2026-11-12T10:20Z",
         "excel_changed_after_conversion": []}]           # a replaced Sheet: converted from the current workbook
    # a Sheet brought up to date in place keeps its ID; the flag is cleared on request
    again = manifest.export_links("root", tmp_path / "links2", data, refreshed=["Financial_Model/01_01"])
    assert json.loads(again["Financial_Model"].read_text(encoding="utf-8"))[0]["excel_changed_after_conversion"] == []
    # the dataset's manifest.json, with the new file's hash, goes with the links
    listed = json.loads((tmp_path / "links" / "manifest.json").read_text(encoding="utf-8"))
    assert listed == {"files": {"Financial_Model/google_sheets.json": manifest._sha256(out["Financial_Model"])}}
