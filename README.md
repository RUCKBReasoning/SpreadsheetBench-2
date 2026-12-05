<div align="center">
  <h1>SpreadsheetBench 2: Evaluating Agents on End-to-End Business Spreadsheet Workflows</h1>
  <p>
    <a href="https://spreadsheetbench.github.io/">💻 <strong>Website</strong></a> |
    <a href="https://arxiv.org/abs/2606.29955">📄 <strong>Paper (arXiv)</strong></a> |
    <a href="https://huggingface.co/datasets/KAKA22/SpreadsheetBench-v2">📦 <strong>Dataset</strong></a> |
  </p>
</div>

<p align="center">
  <img src="images/overview.png" alt="SpreadsheetBench 2 overview" width="90%">
</p>

SpreadsheetBench 2 is a benchmark for evaluating agents on end-to-end business spreadsheet workflows. Unlike existing benchmarks that focus on isolated manipulations, SpreadsheetBench 2 requires agents to (1) complete workflow-level goals through multi-step coordinated operations, (2) perform cross-sheet reasoning within complex multi-sheet workbooks, (3) produce deliverable-level outcomes including structured models, repaired spreadsheets, and accurate visualizations.

## 📢 News

- **2026-12** 🤝 We released **SpreadsheetBench 2 Verified** in collaboration with Ant Group and Aptura AI. See the [blog post](https://spreadsheetbench.github.io/blog/spreadsheetbench-2-verified/) for details.
- **2026-12** 🛠️ We refactored the **SpreadsheetBench 2** repository to use Harbor's task format for benchmark evaluations.
- **2026-9**: 🎉SpreadsheetBench 2 has been accepted by Neurips 2026!
- **2026-6**: 🔥Released the SpreadsheetBench 2 dataset, paper, and code.

## 📦 Dataset Introduction

Place the dataset under the `data/` directory. SpreadsheetBench 2 contains four categories:

> **IMPORTANT:** After downloading the dataset and before running any experiments, use `open_spreadsheet` to recalculate both the input and golden files before testing.

| Category            | Description                              |
| ------------------- | ---------------------------------------- |
| `Debugging`       | Formula debugging and error correction.  |
| `Financial_Model` | Financial modeling and calculation.      |
| `Template`        | Template-based spreadsheet operations.   |
| `Visualization`   | Chart generation and data visualization. |

Each category folder should contain a `dataset.json` file and the corresponding spreadsheet files under `spreadsheet/`.

Expected layout:

* `id`: The unique id of the data point.
* `instruction`: The question about spreadsheet manipulation.
* `spreadsheet_path`: The folder path that stores the input file.
* `golden_response_path`: The folder path that stores the answer file.

## 🚀 Running Code

The default workflow runs mini-SWE-agent on the **Verified** XLSX release with local Docker. Run these commands from the repository root. The `data/` layout in Dataset Introduction applies to the original four-category public release.

### 1. Download and extract the data manually

Download the Verified release and extract its category folders directly into `INPUT_DATA/spreadsheetbench-2-verified/`. If you already have the extracted dataset, copy the category folders here. [SpreadsheetBench 2 dataset](https://huggingface.co/datasets/KAKA22/SpreadsheetBench-v2)

```text
INPUT_DATA/spreadsheetbench-2-verified/
├── Debugging/
│   ├── dataset.json
│   └── spreadsheet/
├── Financial_Model/
│   ├── dataset.json
│   └── spreadsheet/
└── Template/
    ├── dataset.json
    └── spreadsheet/
```

Each `dataset.json` contains an array of tasks. Each row supplies `id`, `instruction`, `spreadsheet_path` (input workbook), `golden_response_path` (reference workbook), and `answer_position` (cells to grade). Workbook paths are relative to the category folder. Task preparation reads the local release without a Hugging Face token. If it finds no `<category>/dataset.json`, it stops and shows the expected path.

> **Custom data directory.** In `harbor/setup_tasks.sh`, set `data_root` to the absolute path containing the category folders, for example `data_root="/datasets/ssb2"` if your file is `/datasets/ssb2/Template/dataset.json`. The script uses this variable for its initial check. Add `--data-root "$data_root"` to the `make_tasks.py` call for your workflow so it packs the same data. For E2B XLSX runs, also pass it to `recalc_e2b.py`. For Google Sheets imports or conversions, pass it to `gsheets manifest import-dataset` or `gsheets convert` as applicable.

### 2. Install the tools and build the images

Install uv and start Docker Engine with Compose v2. Check `docker info` and `docker compose version` in the shell you will use for Harbor. The base image builder also uses `tar` and `perl`. [uv installation](https://docs.astral.sh/uv/getting-started/installation/) · [Docker Engine installation](https://docs.docker.com/engine/install/)

```bash
uv sync --locked
test -f .env || cp .env.example .env
export PYTHONPATH="$PWD/harbor"

bash harbor/build_local_images.sh --xlsx
uv run python harbor/build_harness_image.py --image ssb-mini:2.4.6 --harness mini-swe-agent=2.4.6
```

Build each image once. The base image `spreadsheetbench-v2:pinned` contains LibreOffice and the grading tools. The named image `ssb-mini:2.4.6` adds mini-SWE-agent and its dependencies. In a new shell, set `PYTHONPATH` again.

### 3. Pack the local workbooks into Harbor tasks

Choose the tasks to evaluate. If you already have `tasks-template-three/` packed, run `export TASKS_DIR=tasks-template-three` and continue to step 4.

**Three Template tasks**

```bash
export TASKS_DIR=tasks-template-three
uv run python harbor/make_tasks.py --category Template \
  --id 01_03 --id 13_04 --id 16_02 --out "$TASKS_DIR"
```

**All available Verified XLSX tasks**

```bash
export TASKS_DIR=tasks
bash harbor/setup_tasks.sh --local
```

The packer recalculates copies and writes one Harbor task directory per selected row. Even with `--id`, it first recalculates the selected category. To pack from a smaller extracted dataset, pass `--data-root /path/to/extracted-data` to `harbor/make_tasks.py`. Repacking replaces the generated directories for the selected tasks.

### 4. Run the model and read the scores

For an OpenAI-compatible Chat Completions endpoint, edit these four values in the project's `.env`. Use the model ID expected by the provider. `CONCURRENCY=3` runs up to three tasks at a time.

```dotenv
MODEL_BASE_URL=https://your-gateway.example/v1
MODEL_NAME=your-model-id
MODEL_API_KEY=your-key
CONCURRENCY=3
```

Run the selected tasks with the named image. Harbor grades each submitted workbook automatically in a separate container using the base image.

```bash
export JOB_NAME="mini-$(date +%Y%m%d-%H%M%S)"
uv run --env-file .env bash -c 'exec harbor run -p "$TASKS_DIR" --job-name "$JOB_NAME" -n "$CONCURRENCY" \
  -e ssb_docker:SSBDockerEnvironment --ek image=ssb-mini:2.4.6 \
  -a ssb_mini_swe_agent:SpreadsheetMiniSweAgent -m "$MODEL_NAME" \
  --base-url "$MODEL_BASE_URL" --api-key-name MODEL_API_KEY \
  --api-format openai_chat_completions --skip-model-parsing-and-provider-mapping'
uv run python harbor/summarize_results.py "jobs/$JOB_NAME" --out "results/$JOB_NAME"
```

Read `results/<job>.md` for the summary, `results/<job>-per-task.csv` for individual scores, and `jobs/<job>/<trial>/verifier/reward.json` for each trial's original reward. The summary lists trials with missing rewards separately.

During XLSX runs, setup has public network access, the agent can reach allowlisted model endpoints, and the verifier uses `no-network`. Leave `SSB_DOCKER_PUBLIC_NETWORK` unset for reported scores. To check local image availability and network policy support, run `uv run python harbor/ssb_docker.py`.

### Optional workflows

<details>
<summary>Check grading with the Oracle</summary>

Run one packed task with its reference solution. Use the `TASKS_DIR` from step 3. Expect `"reward": 1` in `jobs/xlsx-check/<trial>/verifier/reward.json` for `edits`. Use `unchanged` to submit the original workbook as a negative control.

```bash
tasks=("$TASKS_DIR"/*/)
uv run harbor run -p "$TASKS_DIR" -i "$(basename "${tasks[0]}")" \
  -e ssb_docker:SSBDockerEnvironment --ek image=spreadsheetbench-v2:pinned \
  -a oracle --ae SOLUTION=edits --job-name xlsx-check
```

</details>

<details>
<summary>Use other harnesses, versions, or extra Python libraries</summary>

Choose a different tag to keep another environment alongside the first. Repeat `--harness NAME=VERSION` to include more than one harness and `--package NAME==VERSION` to add Python libraries. Extra packages are installed into the spreadsheet shell's Python and each selected Python harness. The following command builds a second image with an extra library.

```bash
uv run python harbor/build_harness_image.py --image ssb-mini:2.4.6-extra \
  --harness mini-swe-agent=2.4.6 --package 'tabulate==0.9.0'
docker image ls 'ssb-mini'
```

| Build-time harness name | Local Harbor agent (`-a`)                                                                                                                |
| ----------------------- | ------------------------------------------------------------------------------------------------------------------------------------------ |
| `mini-swe-agent`      | `ssb_mini_swe_agent:SpreadsheetMiniSweAgent`                                                                                             |
| `swe-agent`           | `ssb_swe_agent:SpreadsheetSweAgent` (the bundled fork is version `1.1.0`)                                                              |
| `claude-code`         | `ssb_claude_code:PreinstalledClaudeCode` for the standard prompt or `ssb_claude_code:SpreadsheetClaudeCode` for the spreadsheet prompt |
| `codex`               | `ssb_preinstalled:PreinstalledCodex`                                                                                                     |

For faster downloads, the builder accepts `--index-url` for a Python package mirror and `--build-network host` for a local HTTP proxy already configured in the build shell. Supply model credentials when running tasks.

Select a local image with `--ek image=NAME:TAG` (or `environment.kwargs.image` in YAML). Each task starts in a fresh container and checks the preinstalled harness version. A missing image or harness stops setup. The trial log records the image tag and ID, and the tag remains available after the job finishes.

**Use SWE-agent with Harbor.** Build the bundled fork's image once and select it when running XLSX tasks.

```bash
uv run python harbor/build_harness_image.py --image ssb-swe:1.1.0 --harness swe-agent=1.1.0
uv run --env-file .env harbor run -p tasks -e ssb_docker:SSBDockerEnvironment --ek image=ssb-swe:1.1.0 \
  -a ssb_swe_agent:SpreadsheetSweAgent -m anthropic/claude-sonnet-5-5 \
  --api-key-name ANTHROPIC_API_KEY --ak temperature=1
```

For the local Claude sweep, build `ssb-claude:xlsx` with `--harness "claude-code=$CLAUDE_VERSION"`, set `ANTHROPIC_API_KEY` in `.env`, and run `uv run --env-file .env harbor run -c harbor/configs/sweep-anthropic-max-docker.yaml -y`.

</details>

<details>
<summary>Run on E2B or compare against desktop Excel</summary>

E2B reads the same manually extracted dataset. Set `E2B_API_KEY` in `.env`. Add `ANTHROPIC_API_KEY` for the Claude sweep.

```bash
bash harbor/setup_tasks.sh
uv run --env-file .env harbor run -c harbor/configs/oracle-e2b.yaml -y --ae SOLUTION=edits
uv run --env-file .env harbor run -c harbor/configs/sweep-anthropic-max.yaml -y
```

To compare with desktop Excel, add `--excel` when preparing the tasks and point Harbor at `tasks-excel/`. On a Mac with desktop Excel and access to the completed job and tasks, run `uv run --with xlwings python harbor/grade_excel.py "jobs/$JOB_NAME" --tasks tasks-excel`.

</details>

<details>
<summary>Run and evaluate Google Sheets tasks</summary>

**Connect Google accounts.** Enable the Sheets and Drive APIs and create a **Desktop app** OAuth client. Run `mkdir -p .secrets` and save the client as `.secrets/client_secret.json`. If the OAuth app is in Testing, add both accounts as test users. [Google OAuth setup](https://developers.google.com/workspace/guides/configure-oauth-consent)

Use your account for `main` and the read-only `grader`. Both need access to the published input and golden Sheets. Use a separate account for `agent` and open its printed login URL while signed in to that account.

Set `SSB_DRIVE_PARENT` in `.env` to the ID of a Drive folder where `main` can create and share trial copies and `grader` can read them.

```bash
uv run python -m gsheets login
uv run python -m gsheets login --profile grader
uv run python -m gsheets login --profile agent --no-browser
uv run python -m gsheets export-env --profile grader --env-file .env
uv run python -m gsheets export-env --profile agent --env-file .env
```

**Prepare the tasks.** Keep each category's `google_sheets.json` beside its local `dataset.json`. For local Docker, first run `bash harbor/build_local_images.sh` to build the Sheets base image. Then choose the setup command and configs for your backend.

| Backend      | Setup                                            | Oracle config                  | Agent config                                |
| ------------ | ------------------------------------------------ | ------------------------------ | ------------------------------------------- |
| E2B          | `bash harbor/setup_tasks.sh --gsheets`         | `oracle-gsheets.yaml`        | `sweep-anthropic-max-gsheets.yaml`        |
| Local Docker | `bash harbor/setup_tasks.sh --gsheets --local` | `oracle-gsheets-docker.yaml` | `sweep-anthropic-max-gsheets-docker.yaml` |

Setup reads the published `google_sheets.json` files and writes `tasks-gsheets/`. To use your own Sheets, add `--import-dataset <Drive-folder-ID>` for existing conversions. To convert XLSX inputs and goldens with `--convert <Category>`, first place the converter's Google Sheets function-list snapshot (`sheets-functions-*.json`) in `gsheets/data/`.

**Check and run.** The oracle should score `1` for `golden` and `0` for `unchanged`. The examples use local Docker. For E2B, use the configs from the table.

```bash
uv run --env-file .env harbor run -c harbor/configs/oracle-gsheets-docker.yaml -y \
  --ae SOLUTION=golden --job-name sheets-golden
uv run --env-file .env harbor run -c harbor/configs/oracle-gsheets-docker.yaml -y \
  --ae SOLUTION=unchanged --job-name sheets-unchanged
uv run python harbor/build_harness_image.py --base spreadsheetbench-v2-gsheets:pinned \
  --image ssb-claude:gsheets --harness "claude-code=${CLAUDE_VERSION:?set CLAUDE_VERSION}"
uv run --env-file .env harbor run -c harbor/configs/sweep-anthropic-max-gsheets-docker.yaml -y \
  --ek image=ssb-claude:gsheets --job-name sheets-agents
uv run python harbor/summarize_results.py jobs/sheets-agents --out results/sheets-agents
```

**Grade an existing Sheet.** Give `grader` read access to the submission and use `tests/task.json` from the matching generated task.

```bash
task_dir="tasks-gsheets/your-task-directory"
sheet_id="your-submitted-sheet-id"
uv run python -m gsheets grade --profile grader --task-json "$task_dir/tests/task.json" \
  --output-sheet "$sheet_id" --result-json results/sheet-result.json
```

After a Harbor run, preview trial copies eligible for cleanup with `uv run python -m gsheets cleanup --job jobs/sheets-agents --dry-run`.

</details>

<details>
<summary>Run native SWE-agent or grade existing outputs, including charts</summary>

For Verified workbooks, use the local release from step 1. For the original public release, including `Visualization/`, manually extract that release and set `SSB_DATA_ROOT` to its root. The runner and standalone graders use the Python 3.14 environment in `SWE-agent/`. [Public dataset files](https://huggingface.co/datasets/KAKA22/SpreadsheetBench-v2/tree/main)

```bash
export SSB_DATA_ROOT="$PWD/INPUT_DATA/spreadsheetbench-2-verified"  # or your extracted public release
mkdir -p SWE-agent/trajectories
uv sync --project SWE-agent --locked --extra eval
test -f .env || cp .env.example .env
```

For native runs or workbook scoring, set `SSB_RECALC_IMAGE` and build the image once. You can reuse it from local Harbor setup. For chart scoring, go directly to [Grade existing outputs](#grade-existing-outputs) after setting up the public data and Python.

```bash
export SSB_RECALC_IMAGE=spreadsheetbench-v2:pinned
bash harbor/build_local_images.sh --xlsx
```

#### Run the agent on a category

Set `OPENROUTER_API_KEY` in `.env`. For a fresh download, prepare a working copy of the category. This recalculates inputs and goldens and restores Excel data-table definitions on the copied inputs. Keep `SSB_DATA_ROOT` pointing at the download for grading.

```bash
export CATEGORY=Debugging
export RUN_DATA="$(mktemp -d)/$CATEGORY"
PYTHONPATH=evaluation uv run --project SWE-agent --extra eval python - <<'PY'
import json
import os
from pathlib import Path
from recalc import recalc_dataset
from datatables import reattach

source = Path(os.environ["SSB_DATA_ROOT"]) / os.environ["CATEGORY"]
prepared = Path(os.environ["RUN_DATA"])
recalc_dataset(str(source), work_dir=str(prepared))
if not (prepared / ".recalc_done").exists():
    raise SystemExit(f"Recalculation incomplete. Check {prepared}/.recalc_failed.json")
rows = json.loads((source / "dataset.json").read_text(encoding="utf-8"))
for name in {row["spreadsheet_path"] for row in rows}:
    reattach(str(source / name), str(prepared / name))
PY
```

Run SWE-agent on the prepared data. To reuse an existing copy, set `RUN_DATA` to its absolute path. Use `config/visualisation.yaml` for Visualization.

```bash
(
  cd SWE-agent
  uv run --env-file ../.env --extra eval sweagent run \
    --config config/spreadsheet.yaml \
    --env.deployment.image "$SSB_RECALC_IMAGE" \
    --agent.model.name openrouter/z-ai/glm-5 \
    --agent.model.api_key '$OPENROUTER_API_KEY' \
    --num_workers 4 --dataset_path "$RUN_DATA"
)
```

Each worker has its own container. The example collects model submissions under `SWE-agent/trajectories/output_excel/Debugging/<run>/`.

#### Grade existing outputs

**Workbooks.** For **Debugging**, **Financial_Model** or **Template**, use the pinned image above. Set `OUTPUT_DIR` to the directory containing `<id>_output.xlsx` submissions. This grader compares workbooks locally.

```bash
OUTPUT_DIR="/path/to/your/submitted/workbooks"
uv run --project SWE-agent --extra eval bash evaluation/run.sh \
  --model my-model --dataset Debugging --outputs-dir "$OUTPUT_DIR" --workers 4
```

`--model` labels the submissions and `--dataset` selects the category. The grader recalculates copies of inputs, goldens and submissions with the same engine. Find `accuracy`, `not_graded` and per-task `scores` in `results/<category>/*_regression.json`. Use `--skip-dataset-recalc` to reuse a completed mirror for the same data and engine.

**Charts.** Put `<id>_output.png` or `<id>_output.xlsx` files in the output directory. Set `GEMINI_API_KEY` in `.env` for `gemini-3.5-flash`, or supply another judge's `--base-url`, `--model` and key. PNGs go directly to the judge. For XLSX, install LibreOffice Calc with Python UNO on the host (`sudo apt install libreoffice-calc python3-uno` on apt systems), or use Excel/WPS on Windows with `--with pywin32`.

```bash
CHART_DIR="/path/to/your/submitted/charts"
uv run --project SWE-agent --env-file .env --extra eval python evaluation/run_visual_vlm_checklist_eval.py \
  --tasks-json "$SSB_DATA_ROOT/Visualization/dataset.json" --output-dir "$CHART_DIR" \
  --report-path results/visualization.json
```

Read the checklist scores and aggregate accuracy in `results/visualization.json`. If you omit `--report-path`, the evaluator writes `<model>_evaluation_report_<output-directory-name>.json` **inside** the output directory.

</details>

## 🙏 Acknowledgements

 We thank the [SWE-agent](https://github.com/SWE-agent/SWE-agent) for their open-source infrastructure.

## 📚 Citation

```bibtex
@article{zhu2026spreadsheetbench,
  title={SpreadsheetBench 2: Evaluating Agents on End-to-End Business Spreadsheet Workflows},
  author={Zhu, Jian and Zhang, Yuzheng and Ma, Zeyao and Zhang, Bohan and Schoepf, Armin and Woloch, Daniel and Wang, Peter Yiliu and Yang, Guangyu Robert and Jacob, Samuel and Nagisetty, Siddharth and others},
  journal={arXiv preprint arXiv:2606.29955},
  year={2026}
}
```
