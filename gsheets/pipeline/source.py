"""The files a run works on: rows of the local dataset's dataset.json, each input and golden once.

A file's key is <Category>/<path in the category folder>, e.g.
"Template/spreadsheet/01_bond_accounting/01_01_golden.xlsx" — the same keys the fix rows and known differences use.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

from .common import CATEGORIES, DATA_ROOT


def revision(data_root: Path = DATA_ROOT) -> dict:
    """Return release provenance when present in a local dataset."""
    m = data_root / ".hf-manifest.json"
    if not m.exists():
        return {}
    d = json.loads(m.read_text(encoding="utf-8"))
    return {"repo": d.get("repo"), "commit": d.get("commit")}


def select(data_root: Path = DATA_ROOT, categories=None, ids=None, only: str | None = None) -> dict[str, dict]:
    """{key: {"cat", "path", "file", "kind", "ids", "golden" (inputs) / "inputs" (goldens)}}.

    categories: category names (default all present); ids: task ids ("01_01"); only: a regex on the key."""
    items: dict[str, dict] = {}
    cats = categories or [c for c in CATEGORIES if (data_root / c / "dataset.json").exists()]
    for cat in cats:
        ds = data_root / cat / "dataset.json"
        if not ds.exists():
            raise SystemExit(f"{ds} not found. Extract the dataset under {data_root}.")
        for row in json.loads(ds.read_text(encoding="utf-8")):
            tid = str(row["id"])
            if ids and tid not in ids:
                continue
            g = f"{cat}/{row['golden_response_path']}"
            i = f"{cat}/{row['spreadsheet_path']}"
            # --only: a task (Category/id) brings both its files; otherwise only the files whose key matches
            keep = (g, i) if not only or re.search(only, f"{cat}/{tid}") else \
                tuple(k for k in (g, i) if re.search(only, k))
            for key, kind in ((g, "golden"), (i, "input")):
                if key not in keep:
                    continue
                e = items.setdefault(key, {"cat": cat, "path": key.split("/", 1)[1], "file": data_root / key,
                                           "kind": kind, "ids": []})
                if tid not in e["ids"]:
                    e["ids"].append(tid)
                if kind == "input":
                    e["golden"] = g
                else:
                    e.setdefault("inputs", [])
                    if i not in e["inputs"]:
                        e["inputs"].append(i)
    missing = [k for k, e in items.items() if not Path(e["file"]).exists()]
    if missing:
        raise SystemExit(f"{len(missing)} dataset file(s) missing locally, e.g. {missing[:3]}. Check the extracted dataset.")
    return dict(sorted(items.items()))
