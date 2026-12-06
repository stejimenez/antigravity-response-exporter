#!/usr/bin/env bash
set -euo pipefail

# Antigravity Response Exporter: Uninstaller
# Removes ~/.gemini/config/plugins/response-exporter/ cleanly.

PLUGIN_NAME="response-exporter"
TARGET_DIR="${ANTIGRAVITY_PLUGINS_DIR:-$HOME/.gemini/config/plugins}/$PLUGIN_NAME"
KEEP_CONFIG=false

for arg in "$@"; do
  case "$arg" in
    --keep-config) KEEP_CONFIG=true ;;
    -h|--help)
      echo "Usage: ./uninstall.sh [--keep-config]"
      exit 0
      ;;
    *)
      echo "Unknown option: $arg" >&2
      exit 1
      ;;
  esac
done

if [ ! -d "$TARGET_DIR" ]; then
  echo "Plugin not installed at $TARGET_DIR."
  exit 0
fi

BACKUP_CFG=""
if [ "$KEEP_CONFIG" = true ] && [ -f "$TARGET_DIR/config.json" ]; then
  BACKUP_CFG="$(mktemp)"
  cp "$TARGET_DIR/config.json" "$BACKUP_CFG"
fi

rm -rf "$TARGET_DIR"

if [ -n "$BACKUP_CFG" ]; then
  mkdir -p "$TARGET_DIR"
  mv "$BACKUP_CFG" "$TARGET_DIR/config.json"
  chmod 600 "$TARGET_DIR/config.json"
  echo "Removed $PLUGIN_NAME (preserved config.json)."
else
  echo "Removed $PLUGIN_NAME from $TARGET_DIR."
fi
