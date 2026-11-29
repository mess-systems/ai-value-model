#!/usr/bin/env bash
# Rebuild the workbook from data/inputs.yaml, recalculate, verify against Python, export CSV.
set -euo pipefail
cd "$(dirname "$0")/.."
python3 tools/build_xlsx.py
tools/recalc.sh
python3 tools/verify.py | tail -4
python3 tools/export_csv.py
