#!/usr/bin/env bash
# ─────────────────────────────────────────────────────────────────────────────
# setup_and_run.sh
# Creates a virtual environment, installs all dependencies, then runs the
# Sales Report Pipeline.
#
# Usage:
#   chmod +x setup_and_run.sh
#   ./setup_and_run.sh
# ─────────────────────────────────────────────────────────────────────────────

set -e  # exit on any error

VENV_DIR="venv"
PYTHON="${VENV_DIR}/bin/python"
PIP="${VENV_DIR}/bin/pip"

echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo " Sales Report Pipeline — Setup & Run"
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"

# 1. Create venv if it doesn't already exist
if [ ! -d "$VENV_DIR" ]; then
    echo "[1/3] Creating virtual environment..."
    python3 -m venv "$VENV_DIR"
else
    echo "[1/3] Virtual environment already exists — skipping creation."
fi

# 2. Install / upgrade dependencies
echo "[2/3] Installing dependencies from requirements.txt..."
"$PIP" install --upgrade pip --quiet
"$PIP" install -r requirements.txt --quiet
echo "      ✓ openpyxl, Jinja2, reportlab, matplotlib, pandas installed."

# 3. Run pipeline
echo "[3/3] Running pipeline..."
echo ""
"$PYTHON" sales_pipeline.py

echo ""
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo " Done! Reports are in the reports/ folder."
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
