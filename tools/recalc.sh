#!/usr/bin/env bash
# Recalculate all formulas with LibreOffice headless and store computed values in the xlsx.
set -euo pipefail
cd "$(dirname "$0")/.."
tmp=$(mktemp -d)
soffice --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$tmp" ai-value-model.xlsx >/dev/null 2>&1
mv "$tmp/ai-value-model.xlsx" ai-value-model.xlsx
rmdir "$tmp"
echo recalculated
