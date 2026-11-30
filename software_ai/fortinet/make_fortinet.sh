#!/bin/bash
# Fortinet 個股模型 v0.1：建置（含敏感度整本重算）→ LibreOffice 重算 → html.json → HTML → 全部核對。
#   bash software_ai/fortinet/make_fortinet.sh      # 約 4 分鐘；需要 python3＋openpyxl、LibreOffice
#   環境變數 WD（暫存目錄，預設 /home/claude/scratch/fortinet/wd）、JOBS（敏感度並行數，本建置為逐批重算，保留此名以對齊工作單）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
P=software_ai/fortinet
python3 $P/build_fortinet.py
OUT="$P/dist/20261129_Fortinet個股模型_v0.1.xlsx"
python3 $P/gen_html_json.py "$OUT" $P/html.json
python3 tools/segment_check/check_segments.py $P
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $P
python3 tools/company_html/check_company_html.py $P
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/tokenomics/import_tokenomics.py --check $P/data/tokenomics_snapshot_v22.0.json
python3 $P/data/check_clause8.py "$OUT"

! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
