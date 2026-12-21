#!/bin/bash
# Amphenol 個股模型 v0.1：敏感度 → 建置 → LibreOffice 重算 → 核對 → HTML。需要 python3＋openpyxl、LibreOffice。
#   bash amphenol/make_v01.sh            # 沿用已提交的敏感度快照（快照與模型不一致時建置會停）
#   SENS=1 bash amphenol/make_v01.sh     # 改了輸入或算式後重跑敏感度（整本重算，純程式，約數秒）
#   WD=/tmp/aph/wd bash ...               # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" amphenol/dist
LOP="${LO_PROFILE:-$WD/lo}"; VDATE="${VDATE:-20261221}"
S=amphenol/data/sens_v01.json
OUT=amphenol/dist/${VDATE}_Amphenol個股模型_v0.1.xlsx
if [ "${SENS:-0}" = "1" ]; then python3 amphenol/sens_amphenol.py "$S"; fi
python3 amphenol/build_amphenol.py "$WD/raw.xlsx" "$WD/expected.json" "$WD/rowmap.json" --sens "$S"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LOP --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
cp "$WD/expected.json" amphenol/data/expected_v01.json
python3 amphenol/gen_html_json.py "$WD/rowmap.json" amphenol/html.json
python3 tools/company_html/build_company_html.py amphenol
python3 amphenol/check_amphenol.py "$OUT" amphenol/data/expected_v01.json amphenol/data/inputs/in.csv amphenol/data/facts_amphenol.csv amphenol/README.md "${OUT%.xlsx}.html" \
  markets/stock_pages/site/amphenol.html markets/stock_pages/ledger/amphenol.json
