"""Run the private Sheets grader files, unmodified, for the local parity test only.

The private files are not in this repo and never will be (private parity tests require a local copy). They expect
protobuf messages for the public Google Sheets API data model and an evaluation example, and they leave out their
own imports. This shim supplies exactly that, so the files are executed as they are:

- model_pb2: a protobuf copy of the public Sheets API resources the grader reads (Spreadsheet, Sheet, GridData,
  RowData, CellData, ExtendedValue, ErrorValue, CellFormat, TextFormat, ColorStyle, Color), built at runtime from
  descriptors, so Sheets API JSON parses into it with json_format and HasField / WhichOneof / enums behave like
  real messages;
- example_pb2: a stub Example with id, tags and eval_reservoir_metadata.tags;
- load(dir): executes the two files in fresh modules whose namespaces already hold the names they use.
"""

from __future__ import annotations

import datetime
import hashlib
import logging
import re
import types
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from google.protobuf import descriptor_pb2, descriptor_pool, json_format, message_factory

UTILS_FILE = "sheets_v2_comparison_utils.py"
CORE_FILE = "spreadsheetbench_v2_execution_core.py"

_F = descriptor_pb2.FieldDescriptorProto
_TYPES = {"double": _F.TYPE_DOUBLE, "float": _F.TYPE_FLOAT, "int32": _F.TYPE_INT32, "string": _F.TYPE_STRING,
          "bool": _F.TYPE_BOOL}

# message -> [(field, number, type or .Message / .Enum, repeated, oneof)]
_MESSAGES = {
    "Color": [("red", 1, "float"), ("green", 2, "float"), ("blue", 3, "float"), ("alpha", 4, "float")],
    "ColorStyle": [("rgb_color", 1, ".ssb.sheets.Color", False, "kind"),
                   ("theme_color", 2, "enum:.ssb.sheets.ThemeColorType", False, "kind")],
    "TextFormat": [("foreground_color", 1, ".ssb.sheets.Color"),
                   ("foreground_color_style", 2, ".ssb.sheets.ColorStyle")],
    "CellFormat": [("text_format", 1, ".ssb.sheets.TextFormat")],
    "ErrorValue": [("type", 1, "enum:.ssb.sheets.ErrorType"), ("message", 2, "string")],
    "ExtendedValue": [("number_value", 1, "double", False, "value"), ("string_value", 2, "string", False, "value"),
                      ("bool_value", 3, "bool", False, "value"), ("formula_value", 4, "string", False, "value"),
                      ("error_value", 5, ".ssb.sheets.ErrorValue", False, "value")],
    "CellData": [("user_entered_value", 1, ".ssb.sheets.ExtendedValue"),
                 ("effective_value", 2, ".ssb.sheets.ExtendedValue"), ("formatted_value", 3, "string"),
                 ("user_entered_format", 4, ".ssb.sheets.CellFormat"),
                 ("effective_format", 5, ".ssb.sheets.CellFormat")],
    "RowData": [("values", 1, ".ssb.sheets.CellData", True)],
    "GridData": [("start_row", 1, "int32"), ("start_column", 2, "int32"),
                 ("row_data", 3, ".ssb.sheets.RowData", True)],
    "SheetProperties": [("sheet_id", 1, "int32"), ("title", 2, "string"), ("index", 3, "int32")],
    "Sheet": [("properties", 1, ".ssb.sheets.SheetProperties"), ("data", 2, ".ssb.sheets.GridData", True)],
    "SpreadsheetProperties": [("title", 1, "string")],
    "Spreadsheet": [("spreadsheet_id", 1, "string"), ("properties", 2, ".ssb.sheets.SpreadsheetProperties"),
                    ("sheets", 3, ".ssb.sheets.Sheet", True)],
}
# The public API's enum values, in its order.
_ENUMS = {
    "ThemeColorType": ["THEME_COLOR_TYPE_UNSPECIFIED", "TEXT", "BACKGROUND", "ACCENT1", "ACCENT2", "ACCENT3",
                       "ACCENT4", "ACCENT5", "ACCENT6", "LINK"],
    "ErrorType": ["ERROR_TYPE_UNSPECIFIED", "ERROR", "NULL_VALUE", "DIVIDE_BY_ZERO", "VALUE", "REF", "NAME", "NUM",
                  "N_A", "LOADING"],
}


def _camel(name: str) -> str:
    head, *rest = name.split("_")
    return head + "".join(p.title() for p in rest)


def build_model_pb2() -> types.ModuleType:
    fdp = descriptor_pb2.FileDescriptorProto(name="ssb_sheets_model.proto", package="ssb.sheets", syntax="proto3")
    for name, values in _ENUMS.items():
        enum = fdp.enum_type.add(name=name)
        for number, value in enumerate(values):
            enum.value.add(name=value, number=number)
    for name, fields in _MESSAGES.items():
        msg = fdp.message_type.add(name=name)
        oneofs: dict[str, int] = {}
        for spec in fields:
            fname, number, ftype = spec[:3]
            repeated = len(spec) > 3 and spec[3]
            oneof = spec[4] if len(spec) > 4 else None
            f = msg.field.add(name=fname, number=number, json_name=_camel(fname),
                              label=_F.LABEL_REPEATED if repeated else _F.LABEL_OPTIONAL)
            if ftype.startswith("enum:"):
                f.type, f.type_name = _F.TYPE_ENUM, ftype[5:]
            elif ftype.startswith("."):
                f.type, f.type_name = _F.TYPE_MESSAGE, ftype
            else:
                f.type = _TYPES[ftype]
            if oneof:
                if oneof not in oneofs:
                    oneofs[oneof] = len(msg.oneof_decl)
                    msg.oneof_decl.add(name=oneof)
                f.oneof_index = oneofs[oneof]
    pool = descriptor_pool.DescriptorPool()
    file_desc = pool.Add(fdp)
    module = types.ModuleType("model_pb2")
    for name in _MESSAGES:
        setattr(module, name, message_factory.GetMessageClass(pool.FindMessageTypeByName(f"ssb.sheets.{name}")))
    del file_desc
    return module


model_pb2 = build_model_pb2()


def to_proto(book: dict | None):
    if book is None:
        return None
    return json_format.ParseDict(book, model_pb2.Spreadsheet(), ignore_unknown_fields=True)


@dataclass
class _Metadata:
    tags: dict = field(default_factory=dict)


@dataclass
class Example:
    id: str = ""
    tags: list = field(default_factory=list)
    eval_reservoir_metadata: _Metadata = field(default_factory=_Metadata)


example_pb2 = types.SimpleNamespace(Example=Example)


def example(task_id: str, category: str, spreadsheet_path: str) -> Example:
    return Example(id=task_id, tags=[category],
                   eval_reservoir_metadata=_Metadata({"category": category, "spreadsheet_path": spreadsheet_path}))


def _exec(path: Path, name: str, extra: dict) -> types.ModuleType:
    module = types.ModuleType(name)
    module.__file__ = str(path)
    module.__dict__.update({"re": re, "logging": logging, "datetime": datetime, "Any": Any,
                            "model_pb2": model_pb2, "example_pb2": example_pb2, **extra})
    exec(compile(path.read_text(encoding="utf-8"), str(path), "exec"), module.__dict__)
    return module


def load(directory: Path) -> tuple[types.ModuleType, types.ModuleType, dict[str, str]]:
    """(core, utils, {file: sha256}) from the directory holding the two unmodified files."""
    utils_path, core_path = directory / UTILS_FILE, directory / CORE_FILE
    utils = _exec(utils_path, "sheets_v2_comparison_utils", {})
    core = _exec(core_path, "spreadsheetbench_v2_execution_core", {"sheets_v2_comparison_utils": utils})
    digests = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in (utils_path, core_path)}
    return core, utils, digests


def score(core, task_id: str, category: str, spreadsheet_path: str, answer_position: str,
          input_book: dict | None, golden: dict, output: dict) -> dict:
    """The private score for Sheets JSON, plus the raw counts."""
    ranges = core._parse_target_ranges(answer_position) or []
    result = core.score_spreadsheets(example(task_id, category, spreadsheet_path), to_proto(input_book),
                                     to_proto(golden), to_proto(output), ranges, answer_position)
    counts = core.sheets_v2_comparison_utils.compare_spreadsheets_with_regression(
        to_proto(input_book), to_proto(golden), to_proto(output), ranges,
        *core._detect_comparison_mode(example(task_id, category, spreadsheet_path),
                                      ((input_book or {}).get("properties") or {}).get("title", "")))
    return {**result, "counts": counts[:4]}
