#!/usr/bin/env bash
# Build the local Docker images for Harbor runs without E2B (Harbor's own Docker environment).
#
#   harbor/build_local_images.sh [--xlsx] [--platform linux/amd64]
#       --xlsx      only the first image (default: both)
#       --platform  build for another architecture. Default: the machine's own. E2B and the published runs use
#                   linux/amd64 (x86_64 LibreOffice); on Apple Silicon, --platform linux/amd64 gives comparable
#                   recalculations, emulated and slower.
#
#   spreadsheetbench-v2:pinned          SWE-agent/spreadsheet.Dockerfile (the xlsx tasks)
#   spreadsheetbench-v2-gsheets:pinned  the same plus SWE-agent/spreadsheet-gsheets.Dockerfile (the Sheets tasks)
#
# Needs Docker with Linux containers: Linux, macOS (Docker Desktop, colima ...) or Windows through WSL 2 (run it in
# the WSL shell). The build context is a copy of what the Dockerfiles COPY (SWE-agent/tools/, gsheets/
# without local manifests, fix files and tests), with LF line ends. So any checkout, including a Windows one with
# core.autocrlf, builds the same image. Logins (.secrets/) and the conversion's fix files never enter the context.
set -euo pipefail
cd "$(dirname "$0")/.."

gsheets=1
platform=()
while [[ $# -gt 0 ]]; do
  case "$1" in
    --xlsx) gsheets=0; shift ;;
    --platform) platform=(--platform "$2"); shift 2 ;;
    -h|--help) sed -n '2,16p' "$0" | sed 's/^# \{0,1\}//'; exit 0 ;;
    *) echo "unknown option: $1 (see --help)" >&2; exit 2 ;;
  esac
done

ctx="$(mktemp -d)"
trap 'rm -rf "$ctx"' EXIT
tar --exclude='__pycache__' --exclude='gsheets/manifest' --exclude='gsheets/pipeline/fixes' --exclude='gsheets/tests' --exclude='*/private_scripts' \
    -cf - SWE-agent/tools gsheets SWE-agent/spreadsheet.Dockerfile SWE-agent/spreadsheet-gsheets.Dockerfile \
  | tar -xf - -C "$ctx"
# CRLF -> LF in every text file (grep -I skips binaries); perl -pi behaves the same on Linux and macOS.
find "$ctx" -type f -print0 | while IFS= read -r -d '' f; do
  if grep -Iq . "$f"; then perl -pi -e 's/\r$//' "$f"; fi
done

echo "== spreadsheetbench-v2:pinned"
docker build ${platform[@]+"${platform[@]}"} -f "$ctx/SWE-agent/spreadsheet.Dockerfile" -t spreadsheetbench-v2:pinned "$ctx"
if [[ $gsheets == 1 ]]; then
  echo "== spreadsheetbench-v2-gsheets:pinned"
  cat "$ctx/SWE-agent/spreadsheet.Dockerfile" "$ctx/SWE-agent/spreadsheet-gsheets.Dockerfile" \
    | docker build ${platform[@]+"${platform[@]}"} -f - -t spreadsheetbench-v2-gsheets:pinned "$ctx"
fi
docker image ls --format '{{.Repository}}:{{.Tag}}  {{.Size}}' | grep '^spreadsheetbench-v2'
echo "next: PYTHONPATH=harbor uv run python harbor/ssb_docker.py$([[ $gsheets == 1 ]] && echo ' --gsheets')  (preflight)"
