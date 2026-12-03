#!/bin/bash
# Palo Alto Networks 個股模型 v0.3：建置（含敏感度整本重算）→ LibreOffice 重算 → html.json → HTML → 全部核對。
#   bash software_ai/paloalto/make_paloalto.sh      # 約 1.5 分鐘；需要 python3＋openpyxl、LibreOffice
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
P=software_ai/paloalto
# 多代理同時建置時：export SWAI_LO_PROFILE=<各自的 LibreOffice 設定檔資料夾>（build_paloalto.py 的 recalc 讀它）
python3 $P/build_paloalto.py
OUT="$P/dist/20261203_Palo Alto Networks個股模型_v0.3.xlsx"
# Excel 具名範圍相容（Gemini S01-747-01、G-T07）：像儲存格位址的名稱前加底線；只改名稱與公式文字，數值不變
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 $P/gen_html_json.py "$OUT" $P/html.json
python3 tools/segment_check/check_segments.py $P
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $P
python3 tools/company_html/check_company_html.py $P
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/tokenomics/import_tokenomics.py --check $P/../unit_economics/data/tk_snapshot.json

! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
