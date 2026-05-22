#!/usr/bin/env bash
# ─────────────────────────────────────────────────────────────────────────────
# setup_venv.sh
# Creates a Python venv and installs dependencies.
# Run ONCE:  bash setup_venv.sh
# ─────────────────────────────────────────────────────────────────────────────

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="${SCRIPT_DIR}/venv"

echo "=== Creating Python venv ==="
python3 -m venv "$VENV_DIR"
echo "venv  → $VENV_DIR"

echo ""
echo "=== Installing dependencies ==="
"$VENV_DIR/bin/pip" install --upgrade pip
"$VENV_DIR/bin/pip" install -r "$SCRIPT_DIR/requirements.txt"

echo ""
echo "=== Installing Chromium browser for Playwright ==="
"$VENV_DIR/bin/playwright" install chromium

echo ""
echo "Done. Activate the venv with:"
echo "  source $VENV_DIR/bin/activate"
