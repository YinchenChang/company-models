#!/bin/bash
# Salesforce 個股模型 v0.3：建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/salesforce/make_v03.sh            # 沿用已提交的敏感度與反解
#   SENS=1 bash software_ai/salesforce/make_v03.sh     # 改了輸入或公式後重跑敏感度（約 77 案）與反解（約 30 次重算）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" software_ai/salesforce/dist
export LO_PROFILE="${LO_PROFILE:-$WD/lo}"   # LibreOffice 設定檔路徑（多代理同時建置時各用各的）
S=software_ai/salesforce/data/sens_v03_20261203.json; K=software_ai/salesforce/data/kreq_v03.json
OUT=software_ai/salesforce/dist/20261203_Salesforce個股模型_v0.3.xlsx
python3 software_ai/salesforce/build_salesforce.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then
  python3 software_ai/salesforce/sens_salesforce.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" "${JOBS:-1}"
  python3 software_ai/salesforce/kreq_salesforce.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$K"
fi
python3 software_ai/salesforce/build_salesforce.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S" --kreq "$K"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LO_PROFILE --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --fix "$OUT"   # G11-8：最後一次重算存檔後修具名範圍
python3 software_ai/salesforce/gen_html_json.py "$OUT" "$WD/rowmap.json" software_ai/salesforce/html.json
python3 tools/segment_check/check_segments.py software_ai/salesforce
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py software_ai/salesforce
python3 tools/company_html/check_company_html.py software_ai/salesforce
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/excel_names.py --check "$OUT"
