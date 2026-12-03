#!/usr/bin/env bash
# Build Harbor tasks from the dataset extracted to INPUT_DATA/spreadsheetbench-2-verified/.
#
#   harbor/setup_tasks.sh [--excel] [--local]
#   harbor/setup_tasks.sh --gsheets [--import-dataset <Drive folder ID>] [--convert <Category|all> ...]
#                         [--local]
#
# Each category contains dataset.json and the referenced workbooks in spreadsheet/.
# Build the base image before using --local. E2B requires E2B_API_KEY.
# For Google Sheets, see Running Code in README.md for account setup and conversion options.
# Local XLSX setup needs no credentials. To load backend credentials, use .env or set ENV_FILE.
set -euo pipefail
cd "$(dirname "$0")/.."

env_file="${ENV_FILE:-.env}"
data_root=INPUT_DATA/spreadsheetbench-2-verified
excel=0
gsheets=0
local=0
dataset=""
converts=()
while [[ $# -gt 0 ]]; do
  case "$1" in
    --excel) excel=1; shift ;;
    --gsheets) gsheets=1; shift ;;
    --local) local=1; shift ;;
    --import-dataset) dataset="$2"; shift 2 ;;
    --convert) converts+=("$2"); shift 2 ;;
    -h|--help) sed -n '2,/^set -/ { /^#/s/^# \{0,1\}//p; }' "$0"; exit 0 ;;
    *) echo "unknown option: $1 (see --help)" >&2; exit 2 ;;
  esac
done
if [[ $gsheets == 0 && ( -n $dataset || ${#converts[@]} -gt 0 ) ]]; then
  echo "--import-dataset and --convert are for --gsheets" >&2; exit 2
fi
manifests=("$data_root"/*/dataset.json)
if [[ ! -f "${manifests[0]}" ]]; then
  echo "Extract the dataset to $data_root/ with <category>/dataset.json directly inside it." >&2
  exit 1
fi
env_args=()
if [[ -f "$env_file" ]]; then
  env_args=(--env-file "$env_file")
elif [[ -n "${ENV_FILE:-}" ]]; then
  echo "ENV_FILE does not exist: $env_file" >&2; exit 1
fi
if [[ $local == 0 && -z "${E2B_API_KEY:-}" ]] && ! grep -qs '^E2B_API_KEY=.' "$env_file"; then
  echo "no E2B_API_KEY in $env_file: set it for E2B sandboxes, or pass --local to use local Docker instead" >&2; exit 1
fi

export PYTHONPATH=harbor
run() { uv run ${env_args[@]+"${env_args[@]}"} "$@"; }

if [[ $local == 1 ]]; then
  base_image=spreadsheetbench-v2:pinned
  build_cmd="bash harbor/build_local_images.sh --xlsx"
  if [[ $gsheets == 1 ]]; then
    base_image=spreadsheetbench-v2-gsheets:pinned
    build_cmd="bash harbor/build_local_images.sh"
  fi
  if ! docker image inspect "$base_image" >/dev/null; then
    echo "Local Docker image $base_image is required. Build it with: $build_cmd" >&2
    exit 1
  fi
fi

echo "== 1/4 install project dependencies"
uv sync
if [[ $gsheets == 1 ]]; then
  for profile in main grader agent; do
    run python -m gsheets whoami --profile "$profile" >/dev/null \
      || { echo "log in first: uv run python -m gsheets login --profile $profile (Running Code in the root README)" >&2; exit 1; }
  done
  sheets_from=()
  if [[ -z $dataset && ${#converts[@]} -eq 0 ]]; then
    echo "== 2/4 read Sheet links from the local dataset"
  else
    echo "== 2/4 prepare local manifests for your Sheets"
    sheets_from=(--local-manifest)
  fi
  if [[ -n $dataset ]]; then
    run python -m gsheets manifest import-dataset --folder "$dataset"
  fi
  if [[ ${#converts[@]} -gt 0 ]]; then
    if [[ -z "${SSB_DRIVE_PARENT:-}" ]] && ! grep -qs '^SSB_DRIVE_PARENT=.' "$env_file"; then
      echo "set SSB_DRIVE_PARENT (a Drive folder ID) in $env_file" >&2; exit 1
    fi
    parent="${SSB_DRIVE_PARENT:-$(grep '^SSB_DRIVE_PARENT=' "$env_file" | tail -1 | cut -d= -f2-)}"
    for category in "${converts[@]}"; do
      if [[ $category == all ]]; then set -- Debugging Financial_Model Template; else set -- "$category"; fi
      for c in "$@"; do run python -m gsheets convert --category "$c" --parent-folder "$parent"; done
    done
  fi
  if [[ ${#sheets_from[@]} -gt 0 ]]; then
    ls gsheets/manifest/*.json >/dev/null 2>&1 \
      || { echo "no manifest in gsheets/manifest/: the import or conversion recorded no task" >&2; exit 1; }
    for m in gsheets/manifest/*.json; do
      run python -m gsheets manifest show --local --category "$(basename "$m" .json)" | head -1
    done
  fi
  if [[ $local == 1 ]]; then
    echo "== 3/4 check local Docker images"
    run python harbor/ssb_docker.py --gsheets || echo "(see above before running on local Docker)" >&2
  else
    echo "== 3/4 E2B template (Sheets)"
    run python harbor/ssb_gsheets.py
  fi
  echo "== 4/4 build the Sheets tasks"
  run python harbor/make_tasks.py --target gsheets ${sheets_from[@]+"${sheets_from[@]}"}
  echo "done: tasks-gsheets/ ready; run them as in the Running Code section of the root README$([[ $local == 1 ]] && echo     ', with configs/oracle-gsheets-docker.yaml and sweep-anthropic-max-gsheets-docker.yaml')"
  exit 0
fi
if [[ $local == 1 ]]; then
  echo "== 2/4 check local Docker images"
  run python harbor/ssb_docker.py || echo "(see above before running on local Docker)" >&2
  echo "== 3/4 inputs and goldens will be recalculated while building the tasks"
else
  echo "== 2/4 E2B template"
  run python harbor/ssb_e2b.py
  echo "== 3/4 recalculate goldens and inputs on E2B"
  run python harbor/recalc_e2b.py
fi
echo "== 4/4 build the tasks"
engines=(libreoffice)
[[ $excel == 1 ]] && engines+=(excel)
reuse=(--reuse-recalc)
[[ $local == 1 ]] && reuse=()
for engine in "${engines[@]}"; do
  (cd SWE-agent && uv run --extra eval --with pyyaml python ../harbor/make_tasks.py ${reuse[@]+"${reuse[@]}"} --engine "$engine")
done
if [[ $local == 1 ]]; then
  echo "done: tasks/$([[ $excel == 1 ]] && echo ' and tasks-excel/') ready; run them as in the local Docker example under Running Code in the root README"
else
  echo "done: tasks/$([[ $excel == 1 ]] && echo ' and tasks-excel/') ready; run them as in the E2B example under Running Code in the root README"
fi
