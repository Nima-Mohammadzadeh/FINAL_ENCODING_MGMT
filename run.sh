#!/usr/bin/env bash
# Job Manager — macOS / Linux launcher
# ─────────────────────────────────────────────────────────────────────────────
set -euo pipefail
cd "$(dirname "$0")"

echo ""
echo " ============================================================"
echo "  Job Manager"
echo " ============================================================"
echo ""

# ── Find Python ───────────────────────────────────────────────────────────────
PYTHON=""
for cmd in python3 python; do
  if command -v "$cmd" &>/dev/null; then PYTHON="$cmd"; break; fi
done
if [ -z "$PYTHON" ]; then
  echo " [ERROR] Python not found."
  echo "  Mac:   brew install python  OR  https://python.org"
  echo "  Linux: sudo apt install python3"
  read -p "Press Enter to close..."
  exit 1
fi
echo " Python: $($PYTHON --version)"
echo ""

# ── Dependencies ──────────────────────────────────────────────────────────────
"$PYTHON" -c "import flask"   2>/dev/null || { echo " [SETUP] Installing Flask...";   "$PYTHON" -m pip install flask   --quiet; }
"$PYTHON" -c "import openpyxl" 2>/dev/null || { echo " [SETUP] Installing openpyxl..."; "$PYTHON" -m pip install openpyxl --quiet; }
echo " Dependencies OK."
echo ""

# ── Config protection ─────────────────────────────────────────────────────────
# config.ini is NEVER overwritten by updates.
# On first run create it from the example template.
if [ ! -f "config.ini" ] && [ -f "config.ini.example" ]; then
  cp "config.ini.example" "config.ini"
  echo " [CFG] Created config.ini from template."
fi

# ── Open browser ──────────────────────────────────────────────────────────────
(
  sleep 1.8
  if command -v open &>/dev/null; then
    open "http://127.0.0.1:5050"
  elif command -v xdg-open &>/dev/null; then
    xdg-open "http://127.0.0.1:5050"
  fi
) &

echo " Starting server..."
echo " Browser: http://127.0.0.1:5050"
echo ""
echo " Press Ctrl+C to stop."
echo " ============================================================"
echo ""

"$PYTHON" app.py

echo ""
echo " Server stopped."
