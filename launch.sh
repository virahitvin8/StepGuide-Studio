#!/usr/bin/env bash
set -euo pipefail
APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

# Prefer miniforge3 Python if present, otherwise fall back to python3 on PATH
if [ -x "/home/akshit/miniforge3/bin/python3" ]; then
    PYTHON_BIN="/home/akshit/miniforge3/bin/python3"
else
    PYTHON_BIN="$(command -v python3)"
fi

exec "$PYTHON_BIN" "$APP_DIR/app.py" "$@"
