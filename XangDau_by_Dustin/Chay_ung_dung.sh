#!/usr/bin/env bash
set -e
cd -- "$(dirname -- "${BASH_SOURCE[0]}")"
if [ -x release/Linux/XangDau_by_Dustin/XangDau_by_Dustin ]; then
    exec release/Linux/XangDau_by_Dustin/XangDau_by_Dustin
fi
if [ -x ../.venv/bin/python ]; then
    if ../.venv/bin/python -c 'import customtkinter, openpyxl, lxml' 2>/dev/null; then
        exec ../.venv/bin/python app.py
    fi
fi
if [ ! -x .venv/bin/python ]; then
    python3 -m venv .venv
fi
if ! .venv/bin/python -c 'import customtkinter, openpyxl, lxml' 2>/dev/null; then
    .venv/bin/python -m pip install -r requirements.txt
fi
exec .venv/bin/python app.py
