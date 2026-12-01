#!/usr/bin/env bash
# One-time setup after cloning: Python env, readable xlsx diffs, data guard.
# Run from Git Bash on Windows, or a terminal on macOS/Linux:  bash tools/setup.sh
set -euo pipefail
cd "$(git rev-parse --show-toplevel)"

if command -v python3 >/dev/null 2>&1 && python3 --version >/dev/null 2>&1; then py=python3; else py=python; fi
[ -d .venv ] || "$py" -m venv .venv
# Windows puts the env's programs in Scripts/, macOS and Linux in bin/.
if [ -x .venv/Scripts/python.exe ]; then venv_py=.venv/Scripts/python.exe; else venv_py=.venv/bin/python; fi
"$venv_py" -m pip install -q -r tools/requirements.txt

git config diff.xlsx.textconv "$venv_py tools/xlsx2txt.py"
git config diff.xlsx.cachetextconv true
git config core.hooksPath tools/hooks
chmod +x tools/hooks/pre-commit

echo "Done: xlsx diffs readable, pre-commit data guard active."
