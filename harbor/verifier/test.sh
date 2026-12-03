#!/bin/bash
# Harbor verifier: the benchmark's own evaluation, unchanged, on this task's one-row dataset copy.
set -euo pipefail
set -a; source /tests/task.env; set +a
# The Dockerfile sets this, but E2B templates do not carry ENV into commands: recalc in this sandbox, not via docker.
export SSB_RECALC_IN_IMAGE=1
# The grader ships with the task (tests/eval, uploaded to this sandbox only); the image has no copy of it.
EVAL=/tests/eval
mkdir -p /logs/verifier
WORK=/tmp/ssb
rm -rf "$WORK" && mkdir -p "$WORK/outputs"
# As SWE-agent's runner publishes it: only <id>_output.xlsx leaves the agent's output directory.
if [[ -f "$SSB_OUTPUT_DIR/${SSB_TASK_ID}_output.xlsx" ]]; then
    cp "$SSB_OUTPUT_DIR/${SSB_TASK_ID}_output.xlsx" "$WORK/outputs/"
fi
export SSB_DATA_ROOT=/tests/data SSB_RECALC_DIR="$WORK/recalc"
cd "$WORK"
if [[ "$SSB_CATEGORY" == "Visualization" ]]; then
    # The judge: Claude Sonnet 5.5 through Anthropic's OpenAI-compatible endpoint (the script's own client).
    # Sonnet 5.5 accepts only the default temperature, 1.
    python3 "$EVAL"/run_visual_vlm_checklist_eval.py \
        --base-url "https://api.anthropic.com/v1/" --model claude-sonnet-5-5 --temperature 1 \
        --tasks-json "/tests/data/Visualization/dataset.json" \
        --output-dir "$WORK/outputs" \
        --report-path "$WORK/visualization_report.json" \
        --task-ids "$SSB_TASK_ID"
else
    # The golden and input were recalculated when the task was built (make_tasks.py ship_recalced).
    mkdir -p "$WORK/recalc"
    cp -r "/tests/recalced/$SSB_CATEGORY" "$WORK/recalc/dataset_$SSB_CATEGORY"
    bash "$EVAL/run.sh" --model harbor --dataset "$SSB_CATEGORY" --outputs-dir "$WORK/outputs" --workers 1 \
        --skip-dataset-recalc
fi
python3 /tests/reward.py "$WORK"
