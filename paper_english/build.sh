#!/usr/bin/env bash
# Build "Bitcoin as Return Sleeve, Not Diversifier".
#   1. regenerate fig1-9 from the data workbook (if present)
#   2. compile the PDF with the passes the manual bibliography + refs need
#   3. fail loudly if any citation/reference is still undefined
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
cd "$HERE"

TEX="bitcoin_diversification_paper_v3.tex"
BASE="${TEX%.tex}"

# --- 1. regenerate fig1-9 (fig10-14 are pre-built; see README) ---
if [[ -f bitcoin_risk_attribution_master.xlsx ]]; then
  echo ">> Running compute_all.py (regenerates fig1-9 + tables)"
  python3 compute_all.py
  cp -f output/figures/fig[1-9]_*.png figures/
else
  echo ">> Workbook not found - using pre-built fig1-9 in figures/"
fi

# --- 2. compile (>=2 passes required) ---
echo ">> Compiling LaTeX"
if command -v latexmk >/dev/null 2>&1; then
  latexmk -pdf -interaction=nonstopmode -halt-on-error "$TEX"
else
  for i in 1 2 3; do
    pdflatex -interaction=nonstopmode -halt-on-error "$TEX" || true
  done
fi

# --- 3. verify ---
if grep -qE 'Citation .* undefined|Reference .* undefined|There were undefined references' "$BASE.log"; then
  echo "!! Undefined citations/references remain - check $BASE.log"
  exit 1
fi
echo ">> OK: $BASE.pdf ($(grep -c . /dev/null >/dev/null; pdfinfo "$BASE.pdf" 2>/dev/null | awk '/Pages/{print $2" pages"}'))"
