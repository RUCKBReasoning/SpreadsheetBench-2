#!/usr/bin/env bash
# Install the checked-out fork from its own lockfile, in Docker builds and in E2B setup.
set -euo pipefail
repo=/opt/sweagent-repo
venv=/opt/sweagent-venv
config_dir=/opt/sweagent-configs
if ! command -v uv >/dev/null; then
  curl -LsSf https://astral.sh/uv/0.13.1/install.sh | sh
  export PATH="$HOME/.local/bin:$PATH"
fi
UV_PROJECT_ENVIRONMENT="$venv" uv sync --frozen --no-dev --no-editable --project "$repo"
site="$("$venv/bin/python" -c 'import sysconfig; print(sysconfig.get_paths()["purelib"])')"
cp -r "$repo/config" "$site/config"
cp -r "$repo/tools" "$site/tools"
mkdir -p "$site/trajectories" "$config_dir"
prices="$config_dir/litellm_model_cost.json"
if ! curl -fsSL https://raw.githubusercontent.com/BerriAI/litellm/main/model_prices_and_context_window.json -o "$prices"; then
  echo "Could not fetch current LiteLLM prices; using the bundled price list." >&2
  cp "$site/litellm/model_prices_and_context_window_backup.json" "$prices"
fi
cat > /usr/local/bin/sweagent <<'WRAPPER'
#!/bin/bash
export LITELLM_LOCAL_MODEL_COST_MAP=True
exec /opt/sweagent-venv/bin/python -m sweagent.run.run "$@"
WRAPPER
chmod +x /usr/local/bin/sweagent
