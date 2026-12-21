#!/bin/bash
# Celestica 個股模型 v0.1：敏感度 → 建置 → LibreOffice 重算 → 核對 → HTML。需要 python3＋openpyxl、LibreOffice。
#   bash celestica/make_v01.sh            # 沿用已提交的敏感度快照（快照與模型不一致時建置會停）
#   SENS=1 bash celestica/make_v01.sh     # 改了輸入或算式後重跑敏感度（整本重算，純程式，約數秒）
#   改了輸入或算式後，先重跑兩讀數快照 celestica/coord_alt.json（tools/coord/alt_run.py celestica；workflow targets 尚未列 celestica 時見 README「建置」）
#   WD=/tmp/cls/wd bash ...               # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" celestica/dist
LOP="${LO_PROFILE:-$WD/lo}"; VDATE="${VDATE:-20261221}"
S=celestica/data/sens_v01.json
OUT=celestica/dist/${VDATE}_Celestica個股模型_v0.1.xlsx
if [ "${SENS:-0}" = "1" ]; then python3 celestica/sens_celestica.py "$S"; fi
python3 celestica/build_celestica.py "$WD/raw.xlsx" "$WD/expected.json" "$WD/rowmap.json" --sens "$S"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LOP --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
cp "$WD/expected.json" celestica/data/expected_v01.json
python3 celestica/gen_html_json.py "$WD/rowmap.json" celestica/html.json "$OUT"
python3 tools/company_html/build_company_html.py celestica
python3 celestica/check_celestica.py "$OUT" celestica/data/expected_v01.json celestica/data/inputs/in.csv celestica/data/facts_celestica.csv celestica/README.md "${OUT%.xlsx}.html" \
  markets/stock_pages/site/celestica.html markets/stock_pages/ledger/celestica.json
