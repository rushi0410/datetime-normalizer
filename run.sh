#!/usr/bin/env bash
cd "$(dirname "$0")"
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install -r requirements.txt
exec python3 dt_helper.py "$@"
