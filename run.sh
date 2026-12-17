#!/usr/bin/env bash
# One entry point; first run sets up a Python venv outside the repo.
#   ./run.sh                      start the UI (http://127.0.0.1:8765); ./run.sh --port 9000 for another port
#   ./run.sh fa ITR.pdf...        any fastds_pack.py subcommand (scan, check, dividends, fa, statement, zip, selftest)
set -euo pipefail
S="$(cd "$(dirname "$0")" && pwd)/scripts"  # no cd: relative file arguments stay relative to where you run it
VENV="${XDG_CACHE_HOME:-$HOME/.cache}/fastds-venv"
if ! "$VENV/bin/python" -c "import openpyxl, pypdf, reportlab" 2>/dev/null; then
  echo "First run: installing openpyxl, pypdf, reportlab into $VENV ..." >&2
  python3 -m venv "$VENV"
  "$VENV/bin/pip" -q install openpyxl pypdf reportlab
fi
if [[ $# -gt 0 && $1 != -* ]]; then
  exec "$VENV/bin/python" "$S/fastds_pack.py" "$@"
fi
exec "$VENV/bin/python" "$S/fastds_ui.py" "$@"
