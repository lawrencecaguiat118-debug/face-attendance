#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
PYTHON="$SCRIPT_DIR/.venv/bin/python"

if [[ ! -x "$PYTHON" ]]; then
    echo "Virtual environment not found. Run $SCRIPT_DIR/setup_linux.sh first." >&2
    exit 1
fi

exec "$PYTHON" "$SCRIPT_DIR/enroll.py" "$@"
