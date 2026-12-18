#!/bin/bash
# Builds "dist/Excel Agent.app" and "dist/Excel-Agent-mac.zip". Run on a Mac from the project folder.
set -euo pipefail
cd "$(dirname "$0")/.."
PY="${PYTHON:-$(command -v python3.12 || command -v python3)}"
"$PY" -m venv .build-venv
.build-venv/bin/pip install --upgrade pip
.build-venv/bin/pip install -r requirements-build.txt
.build-venv/bin/pyinstaller --noconfirm --clean ExcelAgent.spec
cd dist && ditto -c -k --keepParent "Excel Agent.app" Excel-Agent-mac.zip
echo "Built dist/Excel Agent.app and dist/Excel-Agent-mac.zip"
