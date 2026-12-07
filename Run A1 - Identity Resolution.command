#!/bin/bash
# Mac version of "Run A1 - Identity Resolution.bat". Double-click it in Finder.
# First time only: if macOS refuses to open it, right-click it -> Open -> Open.

cd "$(dirname "$0")" || exit 1
printf '\033]0;CCB Pipeline - Step A1 (Identity Resolution)\007'

# ------------------------------------------------------------------
# If you're running a NEW batch, change the line below to that
# file's name (an .xlsx in this folder), or give its full path,
# e.g. "Training Demo/0 Input - Summer 2023 - Summer 2026 (Training Demo).xlsx"
# Everything else can be left alone.
# ------------------------------------------------------------------
SOURCE_FILE="Summer 2023 - Summer 2026.xlsx"

echo "============================================================"
echo "  STEP A1 - PDL Identity Resolution"
echo "============================================================"
echo "  Source file: $SOURCE_FILE"
echo
echo "  This calls the PDL API and can spend credits."
echo "  Before it spends anything, it will show you how many rows"
echo "  are new (rows it has already done before cost nothing to"
echo "  repeat) and ask:"
echo
echo "      Proceed? [y/N]"
echo
echo "  Type Y and press Enter to continue, or just press Enter"
echo "  (or type N) to cancel safely without spending anything."
echo "============================================================"
echo

# Use the project's own environment (.venv) if it exists, else the system python3.
if [ -x ".venv/bin/python" ]; then
    PY=".venv/bin/python"
elif command -v python3 >/dev/null 2>&1; then
    PY="python3"
else
    PY=""
fi

if [ -n "$PY" ] && ! "$PY" -c "import pandas, openpyxl, requests" >/dev/null 2>&1; then
    echo "  ERROR: the Python packages this script needs are not installed."
    echo "  In this folder, run once:"
    echo "      python3 -m pip install -r requirements.txt"
    echo "  If that says 'externally-managed-environment', run instead:"
    echo "      python3 -m venv .venv && .venv/bin/python -m pip install -r requirements.txt"
elif [ -n "$PY" ]; then
    "$PY" pdl_a1_enrich.py --source "$SOURCE_FILE"
else
    echo
    echo "  ERROR: Python 3 was not found on this Mac."
    echo "  Install it from https://www.python.org/downloads/ and then run,"
    echo "  in this folder:  python3 -m pip install -r requirements.txt"
fi

echo
echo "============================================================"
echo "  A1 step finished. Read the messages above for the result."
echo "  Press Enter to close this window."
echo "============================================================"
read -r _
