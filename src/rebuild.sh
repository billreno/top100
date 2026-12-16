#!/bin/bash
# Rebuild every output of the Everybody Soccer top-100 / Year-by-Year project from the sources in this folder.
# Run from anywhere:  bash rebuild.sh            (uses the CSVs saved in by-year/data/pub)
#                     bash rebuild.sh --fetch   (first re-downloads the published Google Sheet CSVs)
# Needs: python3 with openpyxl, and node (used by build_age_team.py).
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
SRC="$ROOT/by-year/real-src"
DATA="$ROOT/by-year/data"
PUB="https://docs.google.com/spreadsheets/d/e/2PACX-1vS-OrvLV6H-UAItT_ABqu7E7RShHaLzjHqwGGhTx-prTY2Pt8BjzyM4X0IdUoYZCnWQt6CtWgSXKbZC/pub"

if [ "${1:-}" = "--fetch" ]; then
  curl -sL "$PUB?gid=0&single=true&output=csv" -o "$DATA/pub/gid0.csv"
  curl -sL "$PUB?gid=838428733&single=true&output=csv" -o "$DATA/pub/gid838428733.csv"
  cp "$DATA/pub/gid0.csv" "$DATA/pub/USMNT_gid0.csv"
  cp "$DATA/pub/gid838428733.csv" "$DATA/pub/USWNT_gid838428733.csv"
fi

cd "$SRC"
# 1. weighted yearly rankings (men 1920-2012 from the Excel 'yearly' sheet; 2013+ / women 2015+ from monthly CSVs)
python3 build_data.py
# 2. 2026 only: replace with the latest populated monthly column
python3 apply-2026-latest.py
# 3. yearly-only embed
python3 build-real.py
# 4. Squarespace block: original top-100 code + Year-by-Year view
python3 patch-nav.py "$ROOT/reference/100-best-goalkeepers.txt" "$ROOT/100-best-goalkeepers-with-year-by-year.txt" integrate
# 5. age/team lookup (reads the block from step 4), embed it in the template, rebuild 3 and 4
python3 build_age_team.py
python3 embed-age-team.py
python3 embed-checked.py   # Round 7: embed data/checked.json for the hidden Check tab
python3 build-real.py
python3 patch-nav.py "$ROOT/reference/100-best-goalkeepers.txt" "$ROOT/100-best-goalkeepers-with-year-by-year.txt" integrate
# 6. GitHub Pages index.html
python3 build-index.py
echo "rebuild complete"
