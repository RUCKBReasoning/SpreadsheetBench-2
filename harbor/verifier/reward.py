"""Turn the benchmark's own result for this task into /logs/verifier/reward.json, and keep what it graded.

reward = the benchmark's accuracy (1 pass, 0 fail). A task the benchmark reports as not graded (a workbook
LibreOffice could not recalculate) exits non-zero: Harbor records a verifier error, never a score. A chart task
with no output, or whose output holds no chart, scores 0 as the benchmark's own summary counts it; any other
judge failure (including a chart that exists but could not be exported) is not judged.
Kept under /logs/verifier/: the benchmark's result JSON, and the recalculated workbooks it compared."""

import json
import os
import shutil
import sys
import zipfile
from pathlib import Path

work = Path(sys.argv[1])
category, task_id = os.environ["SSB_CATEGORY"], os.environ["SSB_TASK_ID"]
logs = Path("/logs/verifier")

if category == "Visualization":
    report = json.loads((work / "visualization_report.json").read_text())
    shutil.copy2(work / "visualization_report.json", logs / "visualization_report.json")
    (result,) = [r for r in report["results"] if str(r.get("task_id", r.get("id"))) == task_id] or [{}]
    output = work / "outputs" / f"{task_id}_output.xlsx"
    error = str(result.get("error") or "")
    no_chart = error.startswith("XLSX has no chart objects") and not any(
        name.startswith("xl/charts/chart") for name in zipfile.ZipFile(output).namelist()
    )
    if error.startswith("No output file found") or no_chart:
        result = {"status": "success", "acc": 0, "score": 0}
    if result.get("status") != "success":
        # The judge failed after the script's own retries (an error, a refusal, no chart image): unjudged.
        print(f"not judged: {result.get('status')}: {result.get('error')}", file=sys.stderr)
        sys.exit(2)
    reward = {"reward": float(result.get("acc", 0) or 0), "score": float(result.get("score", 0) or 0)}
else:
    path = work / "results" / category / f"harbor_{category}__regression.json"
    shutil.copy2(path, logs / "result.json")
    (score,) = json.loads(path.read_text())["scores"]
    recalc = work / "recalc"
    if recalc.is_dir():
        shutil.copytree(recalc, logs / "recalculated", dirs_exist_ok=True)
    if score.get("graded") is False:
        print(score["error_message"], file=sys.stderr)
        sys.exit(2)
    reward = {
        "reward": float(score["accuracy"]),
        "regression_accuracy": float(score["regression_accuracy"]),
        "modification_accuracy": float(score["modification_accuracy"]),
    }
(logs / "reward.json").write_text(json.dumps(reward))
print(json.dumps(reward))
