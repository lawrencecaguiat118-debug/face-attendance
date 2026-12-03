#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="$SCRIPT_DIR/.venv"

if ! command -v python3 >/dev/null 2>&1; then
    echo "Error: python3 not found. Install it with: sudo dnf install -y python3" >&2
    exit 1
fi

missing_rpms=()
if ! python3 -c "import tkinter" >/dev/null 2>&1; then
    missing_rpms+=(python3-tkinter)
fi
if ! python3 -c "from PIL import ImageTk" >/dev/null 2>&1; then
    missing_rpms+=(python3-pillow-tk)
fi
if ! command -v xdg-open >/dev/null 2>&1; then
    missing_rpms+=(xdg-utils)
fi

if ((${#missing_rpms[@]} > 0)); then
    echo "Installing missing Fedora/Nobara system packages: ${missing_rpms[*]}"
    if command -v dnf >/dev/null 2>&1; then
        sudo dnf install -y "${missing_rpms[@]}"
    else
        echo "Please install: ${missing_rpms[*]}" >&2
        exit 1
    fi
fi

if [[ ! -d "$VENV_DIR" ]]; then
    python3 -m venv --system-site-packages "$VENV_DIR"
fi

"$VENV_DIR/bin/python" -m pip install --upgrade pip
"$VENV_DIR/bin/pip" install "setuptools<81" numpy openpyxl opencv-python dlib-bin face-recognition-models Click Pillow
"$VENV_DIR/bin/pip" install --no-deps face-recognition

echo
echo "Setup complete. Launch the app with:"
echo "  $SCRIPT_DIR/run.sh"
