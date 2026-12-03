#!/usr/bin/env bash
# Called only during an explicit Docker build, with package names/versions validated by the builder.
set -euo pipefail
harness="$1"
shift
export PIP_INDEX_URL="${SSB_INDEX_URL:?}" UV_DEFAULT_INDEX="$SSB_INDEX_URL"

ensure_commands() {
  local missing=() command pkg
  while (( $# )); do
    command="$1"; pkg="$2"; shift 2
    command -v "$command" >/dev/null || missing+=("$pkg")
  done
  if (( ${#missing[@]} )); then
    apt-get update
    DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends "${missing[@]}"
    rm -rf /var/lib/apt/lists/*
  fi
}

if [[ "$harness" == packages ]]; then
  python3 -m pip install --no-cache-dir "$@"
  exit
fi
version="$1"; shift
case "$harness" in
  mini-swe-agent)
    ensure_commands git git cc build-essential make make
    python3 -m pip install --no-cache-dir uv==0.13.1
    export UV_TOOL_DIR=/opt/ssb-tools UV_TOOL_BIN_DIR=/usr/local/bin UV_PYTHON_INSTALL_DIR=/opt/ssb-python
    uv python install 3.12
    extra=(--with litellm --with orjson --with fastapi)
    for package in "$@"; do extra+=(--with "$package"); done
    uv tool install --no-cache --python 3.12 "${extra[@]}" "mini-swe-agent==$version"
    "$UV_TOOL_DIR/mini-swe-agent/bin/python" -c 'import sys; from importlib.metadata import version; assert version("mini-swe-agent") == sys.argv[1]' "$version"
    mini-swe-agent --help >/dev/null
    ;;
  swe-agent)
    ensure_commands git git tmux tmux cc build-essential make make
    bash /opt/ssb-build/install_swe_fork.sh
    if (( $# )); then uv pip install --no-cache --python /opt/sweagent-venv/bin/python "$@"; fi
    /opt/sweagent-venv/bin/python -c 'import sweagent, sys; assert sweagent.__version__ == sys.argv[1], "requested version differs from the checked-out SWE-agent fork"' "$version"
    ;;
  claude-code|codex)
    ensure_commands node nodejs npm npm
    if [[ "$harness" == codex ]]; then
      ensure_commands rg ripgrep
      npm install --global --prefix /usr/local "@openai/codex@$version"
      [[ "$(codex --version)" == "codex-cli $version" ]]
    else
      ensure_commands ps procps
      npm install --global --prefix /usr/local "@anthropic-ai/claude-code@$version"
      [[ "$(claude --version | awk '{print $1}')" == "$version" ]]
    fi
    npm cache clean --force
    ;;
  *) echo "Unknown harness: $harness" >&2; exit 2 ;;
esac
