#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")"
DIR="$(pwd -P)"
umask 077
export PYTHONNOUSERSITE=1 PYTHONDONTWRITEBYTECODE=1
unset PYTHONPATH PYTHONHOME
test "$(uname -s)" = Darwin || { echo "Use macOS with Python 3.12." >&2; exit 1; }
case "${1:-}" in
    ""|--check|--files-only) ;;
    *) echo "Usage: bash install.sh [--check|--files-only]" >&2; exit 2 ;;
esac
PY="$DIR/.venv/bin/python"
if [[ "${1:-}" != --check ]]; then
    if [[ ! -x "$PY" ]]; then
        if [[ -e .venv ]]; then echo "Preserved a broken .venv. Move it aside and run again." >&2; exit 1; fi
        BASE="${PYTHON_BIN:-$(command -v python3.12 || true)}"
        [[ -x "$BASE" ]] || { echo "Install Python 3.12 or set PYTHON_BIN." >&2; exit 1; }
        "$BASE" -m venv .venv
    fi
    "$PY" -B -m pip install --disable-pip-version-check --only-binary=:all: -r requirements.lock
    if [[ "${1:-}" != --files-only && ! -d 'Numbers Actions.app' ]]; then
        if ! bash native/build.sh; then
            echo 'Optional native helper could not be built. Direct file tools will still work.' >&2
        fi
    fi
fi
"$PY" -B -m pip check --disable-pip-version-check
"$PY" -B server.py --check
if [[ -d 'Numbers Actions.app' ]]; then
    /usr/bin/codesign --verify --strict 'Numbers Actions.app'
fi
cat <<EOF

Lumo Desktop  /  Local (command)
ID            apple-numbers
Display name  Apple Numbers
Command       $PY
Args          $DIR/server.py

Leave both environment fields blank. No Terminal window or login item is needed.
EOF
