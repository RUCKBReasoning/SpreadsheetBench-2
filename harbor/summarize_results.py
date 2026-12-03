"""Summarize Harbor jobs on these tasks: pass rate per agent config, overall and per category, and per task.

    uv run python harbor/summarize_results.py jobs/<job> [jobs/<job> ...] [--out results/harbor/<name>]

Writes <out>.md (one row per config: pass rate +- standard error, per category, errors, median agent minutes,
tokens, cost) and <out>-per-task.csv (one row per task, one reward column per config). A trial whose verifier
did not produce a reward (an infrastructure or verifier error) is counted as an error, not as a fail, and left out
of the pass rate; the table says how many there were.
"""

import argparse
import csv
import json
import math
import statistics
from collections import defaultdict
from datetime import datetime
from pathlib import Path

CATEGORIES = ("Debugging", "Financial_Model", "Template")


def config_label(result: dict) -> str:
    agent = result["config"]["agent"]
    name = agent.get("name") or agent.get("import_path") or "?"
    model = (agent.get("model_name") or "").split("/")[-1]
    effort = (agent.get("kwargs") or {}).get("reasoning_effort")
    solution = (agent.get("env") or {}).get("SOLUTION")
    # Google Sheets tasks (spreadsheetbench2-gsheets/...) are labelled so they never pool with xlsx runs.
    target = "gsheets" if result.get("task_name", "").startswith("spreadsheetbench2-gsheets/") else None
    return " · ".join(x for x in (name, model, effort, solution and f"SOLUTION={solution}", target) if x)


def category(task_name: str) -> str:
    slug = task_name.split("/")[-1]
    return next((c for c in CATEGORIES if slug.startswith(c.lower().replace("_", "-") + "-")), "?")


def minutes(span: dict | None) -> float | None:
    if not span or not span.get("started_at") or not span.get("finished_at"):
        return None
    parse = lambda s: datetime.fromisoformat(s.replace("Z", "+00:00"))  # noqa: E731
    return (parse(span["finished_at"]) - parse(span["started_at"])).total_seconds() / 60


def load(job_dirs: list[Path]) -> list[dict]:
    trials = []
    for job in job_dirs:
        for path in sorted(job.glob("*/result.json")):
            r = json.loads(path.read_text())
            rewards = (r.get("verifier_result") or {}).get("rewards") or {}
            agent = r.get("agent_result") or {}
            exc = r.get("exception_info") or {}
            trials.append({
                "job": job.name, "trial": r["trial_name"], "task": r["task_name"].split("/")[-1],
                "category": category(r["task_name"]), "config": config_label(r),
                "reward": rewards.get("reward"), "error": exc.get("exception_type"),
                "agent_minutes": minutes(r.get("agent_execution")),
                "input_tokens": agent.get("n_input_tokens"), "cache_tokens": agent.get("n_cache_tokens"),
                "output_tokens": agent.get("n_output_tokens"), "cost_usd": agent.get("cost_usd"),
            })
    return trials


def rate(rewards: list[float]) -> str:
    if not rewards:
        return "-"
    p = sum(rewards) / len(rewards)
    se = math.sqrt(p * (1 - p) / len(rewards)) if len(rewards) > 1 else 0.0
    return f"{100 * p:.1f}% ± {100 * se:.1f} ({len(rewards)})"


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("jobs", nargs="+", type=Path)
    ap.add_argument("--out", type=Path, default=Path("results/harbor/summary"))
    args = ap.parse_args()
    trials = load(args.jobs)
    by_config = defaultdict(list)
    for t in trials:
        by_config[t["config"]].append(t)

    lines = ["| Config | Pass rate (n) | " + " | ".join(CATEGORIES) + " | No reward (errors) | Agent errors | "
             "Median agent min | Median in/out tokens (k) | Cost $ |",
             "|---|---|" + "---|" * len(CATEGORIES) + "---|---|---|---|---|"]
    for cfg, ts in sorted(by_config.items()):
        graded = [t for t in ts if t["reward"] is not None]
        no_reward = [t for t in ts if t["reward"] is None]
        errors = defaultdict(int)
        for t in ts:
            if t["error"]:
                errors[t["error"]] += 1
        mins = [t["agent_minutes"] for t in ts if t["agent_minutes"] is not None]
        tin = [t["input_tokens"] or 0 for t in ts if t["input_tokens"] is not None]
        tout = [t["output_tokens"] or 0 for t in ts if t["output_tokens"] is not None]
        cost = sum(t["cost_usd"] or 0 for t in ts)
        cats = [rate([t["reward"] for t in graded if t["category"] == c]) for c in CATEGORIES]
        no_reward_note = f"{len(no_reward)}" + (
            f" ({', '.join(sorted({t['error'] or 'none' for t in no_reward}))})" if no_reward else "")
        lines.append(
            f"| {cfg} | {rate([t['reward'] for t in graded])} | " + " | ".join(cats) + f" | {no_reward_note} | "
            + (", ".join(f"{k} {v}" for k, v in sorted(errors.items())) or "0") + " | "
            + (f"{statistics.median(mins):.1f}" if mins else "-") + " | "
            + (f"{statistics.median(tin) / 1000:.0f} / {statistics.median(tout) / 1000:.0f}" if tin else "-")
            + f" | {cost:.2f} |"
        )
    args.out.parent.mkdir(parents=True, exist_ok=True)
    md = args.out.with_suffix(".md")
    md.write_text(f"# Results: {', '.join(j.name for j in args.jobs)}\n\nPass = reward 1 (every graded cell "
                  "right). ± is the binomial standard error.\n\n" + "\n".join(lines) + "\n")

    configs = sorted(by_config)
    per_task = defaultdict(dict)
    for t in trials:
        per_task[(t["category"], t["task"])][t["config"]] = "" if t["reward"] is None else t["reward"]
    csv_path = args.out.parent / f"{args.out.name}-per-task.csv"
    with csv_path.open("w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["category", "task", *configs])
        for (cat, task), row in sorted(per_task.items()):
            w.writerow([cat, task, *(row.get(c, "") for c in configs)])
    with (args.out.parent / f"{args.out.name}-trials.json").open("w") as fh:
        json.dump(trials, fh, indent=1)
    print(md.read_text())
    print(f"wrote {md}, {csv_path}")


if __name__ == "__main__":
    main()
