#!/usr/bin/env bash
# Rebuild everything from the raw downloads. Requires: python3 (pandas, openpyxl,
# geopandas, mapclassify, matplotlib, python-docx), LibreOffice (to recalc the
# workbook), node + `npm install`.
set -euo pipefail
cd "$(dirname "$0")"
python3 src/01_build_dataset.py
python3 src/02_score.py
python3 src/03_build_model.py
# Cache formula values so pandas/the deck can read the model (Excel recalcs on open anyway)
if [ -n "${XLSX_RECALC:-}" ]; then python3 "$XLSX_RECALC" outputs/market_model.xlsx 60
else soffice --headless --convert-to xlsx --outdir /tmp/recalc outputs/market_model.xlsx >/dev/null && cp /tmp/recalc/market_model.xlsx outputs/; fi
python3 src/04_charts.py
python3 src/05_facts.py
node src/06_deck.js
python3 src/07_memo.py
