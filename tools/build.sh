#!/usr/bin/env bash
# Rebuild the workbook from data/inputs.yaml, recalculate, verify against Python, export CSV.
set -euo pipefail
# Route case builds before changing directory so caller-relative private paths work.
if [[ ${1:-} == --case && ${2:-} == self-hosted-model ]]; then
    shift 2
    exec python3 "$(dirname "$0")/../cases/self-hosted-model/build.py" "$@"
fi
if (( $# )); then
    echo "Usage: $0 [--case self-hosted-model [--inputs FILE --output-dir DIR]]" >&2
    exit 2
fi
cd "$(dirname "$0")/.."
python3 tools/build_xlsx.py
tools/recalc.sh
python3 tools/verify.py | tail -4
python3 tools/export_csv.py
