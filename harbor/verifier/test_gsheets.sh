#!/bin/bash
# Harbor verifier for Google Sheets tasks: grade the trial Sheet against the frozen input and golden Sheets.
# harbor/ssb_gsheets.py gives this sandbox SSB_OUTPUT_SHEET_ID (the trial's Sheet, from the host's record) and the
# read-only grader login (SSB_GOOGLE_GRADER_*). Exit 2 (Harbor: verifier error, not a score) when the input or
# golden cannot be read.
set -euo pipefail
export PYTHONPATH=/opt/ssb
mkdir -p /logs/verifier
if [[ -z "${SSB_OUTPUT_SHEET_ID:-}" ]]; then
    echo "SSB_OUTPUT_SHEET_ID is not set: run Sheets tasks with ssb_gsheets:SSBSheetsEnvironment" >&2
    exit 2
fi
python3 -m gsheets grade --profile grader --task-json /tests/task.json --output-sheet "$SSB_OUTPUT_SHEET_ID" \
    --results-dir /logs/verifier/results --save-json /logs/verifier/sheets \
    --result-json /logs/verifier/result.json --reward-json /logs/verifier/reward.json
