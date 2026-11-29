#!/usr/bin/env bash
# One-step Linux & macOS setup for biovia-draw-mcp (RDKit + LibreOffice backend).
# Usage:
#   ./install.sh                  # Install RDKit in local .venv and print MCP configs
#   ./install.sh --configure-codex  # Also register in ~/.codex/config.toml

set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CONFIGURE_CODEX=false

for arg in "$@"; do
  case "$arg" in
    --configure-codex) CONFIGURE_CODEX=true ;;
  esac
done

PYTHON_BIN="${PYTHON_BIN:-$(command -v python3 || command -v python || true)}"
if [ -z "$PYTHON_BIN" ]; then
  echo "Error: Python 3.9+ is required." >&2
  exit 1
fi

echo "=== [1/3] Creating virtual environment and installing RDKit ==="
VENV_DIR="$ROOT_DIR/.venv"
"$PYTHON_BIN" -m venv "$VENV_DIR"
VENV_PY="$VENV_DIR/bin/python"
"$VENV_PY" -m pip install --upgrade pip >/dev/null
"$VENV_PY" -m pip install rdkit

echo ""
echo "=== [2/3] Running health check (RDKit + LibreOffice) ==="
"$VENV_PY" -c "
import sys, json
sys.path.insert(0, '$ROOT_DIR/src')
from biovia_draw_mcp.engine_bridge import run_engine
print(json.dumps(run_engine('health'), indent=2, ensure_ascii=False))
"

SERVER_PY="$ROOT_DIR/server.py"

if [ "$CONFIGURE_CODEX" = true ]; then
  echo ""
  echo "=== Registering in OpenAI Codex CLI (~/.codex/config.toml) ==="
  CODEX_DIR="$HOME/.codex"
  CODEX_TOML="$CODEX_DIR/config.toml"
  mkdir -p "$CODEX_DIR"
  touch "$CODEX_TOML"
  if grep -q '^\[mcp_servers\.biovia-draw\]' "$CODEX_TOML"; then
    echo "Entry [mcp_servers.biovia-draw] already exists in $CODEX_TOML"
  else
    cat >> "$CODEX_TOML" <<EOF

[mcp_servers.biovia-draw]
command = "$VENV_PY"
args = [
  "-u",
  "$SERVER_PY"
]
startup_timeout_sec = 30
tool_timeout_sec = 180
EOF
    echo "Added [mcp_servers.biovia-draw] to $CODEX_TOML"
  fi
fi

echo ""
echo "=== [3/3] Client configuration snippets ==="
echo ""
echo "--- Antigravity / Claude Desktop / Cursor (JSON) ---"
cat <<EOF
{
  "mcpServers": {
    "biovia-draw": {
      "command": "$VENV_PY",
      "args": [
        "-u",
        "$SERVER_PY"
      ]
    }
  }
}
EOF

echo ""
echo "--- OpenAI Codex CLI (~/.codex/config.toml) ---"
cat <<EOF
[mcp_servers.biovia-draw]
command = "$VENV_PY"
args = [
  "-u",
  "$SERVER_PY"
]
startup_timeout_sec = 30
tool_timeout_sec = 180
EOF

echo ""
echo "Or via Codex CLI:"
echo "  codex mcp add biovia-draw -- \"$VENV_PY\" -u \"$SERVER_PY\""
echo ""
echo "Optional PDF export: install LibreOffice (macOS: brew install --cask libreoffice | Ubuntu: sudo apt install libreoffice)"
