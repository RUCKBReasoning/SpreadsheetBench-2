#!/bin/bash
# Usage: bash run.sh --model <model_name> --dataset <dataset_name> --outputs-dir <path> [--workers N] [--recalc-engine libreoffice|excel|both] [--skip-dataset-recalc]
#
# Example:
#   bash run.sh --model gpt4o --dataset Debugging --outputs-dir /path/to/output_excel
#   bash run.sh --model gpt4o --dataset Financial_Model --outputs-dir /path/to/output_excel
#   bash run.sh --model claude --dataset Debugging --outputs-dir /other/outputs --skip-dataset-recalc
#
# Recalc safety + fairness:
#   - AI output files are NEVER modified in place. They're copied into a work dir
#     and recalculated there.
#   - The golden + corrupted-input files are recalculated with the SAME engine
#     (into a mirrored work dir) so the comparison is symmetric — any engine
#     quirk cancels on both sides. Original workbooks are only ever read.
#   - The golden + input recalc (step 1b) depends only on the dataset and the
#     engine, not on the model, so it only has to happen ONCE per category.
#     --skip-dataset-recalc reuses the mirror from a previous finished run
#     (recalc.py stamps it with .recalc_done); the outputs (step 1a) are
#     always recalced. Delete the mirror to force a redo.

set -eo pipefail   # a failing recalc.py must abort (its stdout is piped through tail)

# Match evaluation.py's default and allow a separately extracted release via SSB_DATA_ROOT.
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(dirname "$SCRIPT_DIR")"
DATA_ROOT="${SSB_DATA_ROOT:-$ROOT_DIR/INPUT_DATA/spreadsheetbench-2-verified}"

OUTPUTS_DIR=""
ENGINE="libreoffice"
DATASET=""
REUSE=()
EVAL_ARGS=()
ARGS=("$@")
for i in "${!ARGS[@]}"; do
    case "${ARGS[$i]}" in
        --outputs-dir)   OUTPUTS_DIR="${ARGS[$((i+1))]}" ;;
        --recalc-engine) ENGINE="${ARGS[$((i+1))]}" ;;
        --dataset)       DATASET="${ARGS[$((i+1))]}" ;;
        --skip-dataset-recalc) REUSE=(--reuse); continue ;;  # run.sh-only flag, not forwarded
    esac
    EVAL_ARGS+=("${ARGS[$i]}")
done

if [[ -z "$OUTPUTS_DIR" || -z "$DATASET" ]]; then
    echo "Error: --outputs-dir and --dataset are required"
    echo "Usage: bash run.sh --model <name> --dataset <name> --outputs-dir <path> [--workers N] [--recalc-engine libreoffice|excel|both] [--skip-dataset-recalc]"
    exit 1
fi
if [[ ! -f "$DATA_ROOT/$DATASET/dataset.json" ]]; then
    echo "Error: dataset not found: $DATA_ROOT/$DATASET/dataset.json"
    echo "Extract the dataset so $DATA_ROOT/$DATASET/ contains dataset.json and spreadsheet/."
    exit 1
fi

# Step 1a: recalc AI outputs on copies (originals untouched). Always runs.
echo "=== Step 1a: Recalc outputs into work dir (engine=$ENGINE) ==="
TMP_OUT=$(python "$SCRIPT_DIR/recalc.py" --mode outputs --path "$OUTPUTS_DIR" --engine "$ENGINE" | tail -n 1)
echo "Recalced outputs: $TMP_OUT"

# Step 1b: recalc golden + corrupted inputs with the SAME engine (mirrored copy).
# Once per category: --skip-dataset-recalc reuses a finished mirror.
echo "=== Step 1b: Recalc golden+inputs ($DATA_ROOT/$DATASET) with same engine ==="
TMP_DATA=$(python "$SCRIPT_DIR/recalc.py" --mode dataset --path "$DATA_ROOT/$DATASET" --engine "$ENGINE" "${REUSE[@]}" | tail -n 1)
echo "Recalced dataset: $TMP_DATA"

# Step 2: evaluate the recalced outputs against the recalced golden (symmetric).
# --orig-outputs-dir is the PRE-recalc outputs, so data-table (=TABLE()) markers
# (which recalc engines strip) can be read from the original agent output.
echo "=== Step 2: Running evaluation (recalced output vs recalced golden) ==="
python "$SCRIPT_DIR/evaluation.py" "${EVAL_ARGS[@]/$OUTPUTS_DIR/$TMP_OUT}" --dataset-dir "$TMP_DATA" --orig-outputs-dir "$OUTPUTS_DIR"

# Work dirs are reused (cleared at the start of the next run) and intentionally
# not deleted, so the Excel-container path keeps working without re-prompting.

echo "=== Done ==="
