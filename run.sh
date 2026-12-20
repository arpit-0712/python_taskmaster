#!/usr/bin/env sh
# Cross-platform POSIX launcher: Linux, macOS, WSL and Git Bash on Windows.
# Native cmd/PowerShell users should use run.bat or run.ps1 instead.
set -eu

SCRIPT_DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)

if command -v python3 >/dev/null 2>&1; then
    PYTHON=python3
elif command -v python >/dev/null 2>&1; then
    PYTHON=python
else
    echo "[error] Python 3.11+ is required but not found on PATH." >&2
    exit 1
fi

exec "$PYTHON" "$SCRIPT_DIR/run.py" "$@"
