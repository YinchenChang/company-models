#!/bin/bash
# Tesla 個股模型：建置（含 Sens 整本重算快照）→ HTML → 核對。每週換價（tools/weekly_px/run_buyers.sh）也呼叫本腳本（2026-12-18）。
#   bash physical_ai/tesla/make_tesla.sh
# 底稿：physical_ai/tesla/data/base_post3Q26.xlsx（由成品還原，見 make_base.py）；現價依 px_inputs.json 換到 markets/prices/closes_latest.csv。
set -euo pipefail
cd "$(dirname "$0")/../.."
python3 physical_ai/tesla/build_tesla.py
X=$(ls physical_ai/tesla/dist/*Tesla個股模型_v*.xlsx)
bash physical_ai/check_excel_names.sh
python3 physical_ai/tesla/gen_html_json.py "$X" physical_ai/tesla/html.json
python3 tools/company_html/build_company_html.py physical_ai/tesla
python3 tools/company_html/check_company_html.py physical_ai/tesla
python3 tools/segment_check/check_segments.py physical_ai/tesla
