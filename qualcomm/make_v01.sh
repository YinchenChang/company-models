#!/bin/bash
# Qualcomm 個股模型 v0.1.1：敏感度 → 建置 → LibreOffice 重算 → 核對 → HTML。需要 python3＋openpyxl、LibreOffice。
#   bash qualcomm/make_v01.sh            # 沿用已提交的敏感度快照（快照與模型不一致時建置會停）
#   SENS=1 bash qualcomm/make_v01.sh     # 改了輸入或算式後重跑敏感度（整本重算，純程式，約數秒）
#   WD=/tmp/qc/wd bash ...               # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" qualcomm/dist
LOP="${LO_PROFILE:-$WD/lo}"; VDATE="${VDATE:-20261222}"
S=qualcomm/data/sens_v01.json
OUT=qualcomm/dist/${VDATE}_Qualcomm個股模型_v0.1.1.xlsx
if [ "${SENS:-0}" = "1" ]; then python3 qualcomm/sens_qualcomm.py "$S"; fi
python3 qualcomm/build_qualcomm.py "$WD/raw.xlsx" "$WD/expected.json" "$WD/rowmap.json" --sens "$S"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LOP --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
cp "$WD/expected.json" qualcomm/data/expected_v01.json
python3 qualcomm/gen_html_json.py "$WD/rowmap.json" qualcomm/html.json
python3 tools/company_html/build_company_html.py qualcomm
python3 qualcomm/check_qualcomm.py "$OUT" qualcomm/data/expected_v01.json qualcomm/data/inputs/in.csv qualcomm/data/facts_qualcomm.csv qualcomm/README.md "${OUT%.xlsx}.html" \
  markets/stock_pages/site/qualcomm.html markets/stock_pages/ledger/qualcomm.json
