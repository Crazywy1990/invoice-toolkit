#!/bin/bash
# Double-click to start the Invoice Toolkit (first run sets things up, 1-2 minutes).
cd "$(dirname "$0")" || exit 1
HOME_DIR="$HOME/.invoice-toolkit"; VENV="$HOME_DIR/venv"
mkdir -p "$HOME_DIR"

PY=""
for c in python3.14 python3.13 python3.12 python3.11 python3.10 python3; do
  if command -v "$c" >/dev/null 2>&1 && "$c" -c 'import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)' 2>/dev/null; then PY="$c"; break; fi
done
if [ -z "$PY" ]; then
  osascript -e 'display dialog "Invoice Toolkit needs Python 3.10 or newer. Install it from python.org, then double-click Start again." buttons {"OK"} default button 1'
  open "https://www.python.org/downloads/macos/"; exit 1
fi

if [ ! -x "$VENV/bin/python" ]; then
  echo "First run: setting up Invoice Toolkit (1-2 minutes)..."
  "$PY" -m venv "$VENV" || { echo "Could not create the Python environment."; read -r -p "Press Return to close."; exit 1; }
fi
if ! cmp -s requirements.txt "$VENV/installed.txt"; then
  echo "Installing components..."
  "$VENV/bin/python" -m pip install --disable-pip-version-check -q --upgrade pip >/dev/null 2>&1
  if "$VENV/bin/python" -m pip install --disable-pip-version-check -q -r requirements.txt; then
    cp requirements.txt "$VENV/installed.txt"
  else
    echo "Install failed (internet connection needed the first time)."; read -r -p "Press Return to close."; exit 1
  fi
fi
exec "$VENV/bin/python" app.py
