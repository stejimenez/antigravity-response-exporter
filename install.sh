#!/usr/bin/env bash
set -euo pipefail

# Antigravity Response Exporter: Installer & Upgrader
# Installs the standalone plugin into ~/.gemini/config/plugins/response-exporter/
# with its own isolated Python virtualenv while preserving existing user config.json.

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PLUGIN_NAME="response-exporter"
TARGET_DIR="${ANTIGRAVITY_PLUGINS_DIR:-$HOME/.gemini/config/plugins}/$PLUGIN_NAME"
UPGRADE=false
SKIP_PIP=false

for arg in "$@"; do
  case "$arg" in
    --upgrade) UPGRADE=true ;;
    --skip-pip) SKIP_PIP=true ;;
    -h|--help)
      cat <<'EOF'
Usage: ./install.sh [--upgrade] [--skip-pip]

Options:
  --upgrade   Refresh plugin code and manifests while preserving config.json and .venv
  --skip-pip  Skip pip install/upgrade when .venv already exists
EOF
      exit 0
      ;;
    *)
      echo "Unknown option: $arg" >&2
      exit 1
      ;;
  esac
done

echo "==> Installing $PLUGIN_NAME to: $TARGET_DIR"
mkdir -p "$TARGET_DIR/app" "$TARGET_DIR/assets"

# Copy plugin source & manifests cleanly (never overwrite user config.json)
cp "$SCRIPT_DIR/plugin.json" "$TARGET_DIR/plugin.json"
cp "$SCRIPT_DIR/mcp_config.json" "$TARGET_DIR/mcp_config.json"
cp "$SCRIPT_DIR/assets/logo.svg" "$TARGET_DIR/assets/logo.svg"
cp "$SCRIPT_DIR/app/exporter_core.py" "$TARGET_DIR/app/exporter_core.py"
cp "$SCRIPT_DIR/app/server.py" "$TARGET_DIR/app/server.py"
cp "$SCRIPT_DIR/app/app.html" "$TARGET_DIR/app/app.html"
chmod 755 "$TARGET_DIR/app/server.py"

# Set up or update isolated virtualenv
if [ ! -x "$TARGET_DIR/.venv/bin/python" ]; then
  echo "==> Creating isolated Python virtualenv..."
  python3 -m venv "$TARGET_DIR/.venv"
  SKIP_PIP=false
fi

if [ "$SKIP_PIP" = false ]; then
  echo "==> Installing Python dependencies..."
  "$TARGET_DIR/.venv/bin/pip" install --quiet --upgrade pip
  "$TARGET_DIR/.venv/bin/pip" install --quiet -r "$SCRIPT_DIR/requirements.txt"
fi

# Byte-compile, write approved integrity lockfile, and run self-check
echo "==> Byte-compiling, pinning integrity lockfile, and running self-check..."
"$TARGET_DIR/.venv/bin/python" -m py_compile \
  "$TARGET_DIR/app/exporter_core.py" \
  "$TARGET_DIR/app/server.py"

"$TARGET_DIR/.venv/bin/python" "$TARGET_DIR/app/server.py" --write-lock
RESPONSE_EXPORTER_REQUIRE_LOCK=1 "$TARGET_DIR/.venv/bin/python" "$TARGET_DIR/app/server.py" --verify

"$TARGET_DIR/.venv/bin/python" - "$TARGET_DIR/app" <<'PY'
import sys
sys.path.insert(0, sys.argv[1])
import server

mcp = server.build_server(verify_lock=True, require_lock=True)
html = server._load_app_html()
assert "MiniMcpApp" in html, "UI asset missing MiniMcpApp bridge"
print(f"Self-check OK: {mcp.name} v{server.VERSION}")
PY

echo ""
echo "Done! Installed $PLUGIN_NAME to $TARGET_DIR."
if [ "$UPGRADE" = true ]; then
  echo "Tip: In Antigravity Settings -> MCP Servers, click Restart on response-exporter_exporter to pick up changes."
else
  echo "Tip: Click '+' in the Antigravity side pane and select 'Export Response'."
fi
