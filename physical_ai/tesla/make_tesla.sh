#!/bin/bash
# Tesla 個股模型：建置（含 Sens 整本重算快照）→ HTML → 核對。每週換價（tools/weekly_px/run_buyers.sh）也呼叫本腳本（2026-12-18）。
#   bash physical_ai/tesla/make_tesla.sh
# 底稿：physical_ai/tesla/data/base/ 的文字檔（原檔 10 張工作表的常數、公式、格式；base_text.py）；In 頁輸入：data/inputs/in.csv。
# 不讀任何 xlsx 底稿（2026-12-19）。現價依 px_inputs.json 換到 markets/prices/closes_latest.csv。
set -euo pipefail
cd "$(dirname "$0")/../.."
python3 physical_ai/tesla/build_tesla.py
X=$(ls physical_ai/tesla/dist/*Tesla個股模型_v*.xlsx)
# 只查 Tesla 自己的成品（2026-12-19）：原本掃 physical_ai 全部成品，12-19 別家（Symbotic 的 r12）不相容就讓 Tesla 換價失敗。
# 全部 physical_ai 成品改在 PR 階段由 zero-rows-check 的「Excel 具名範圍相容檢查」掃。
python3 tools/model_governance/excel_names.py --check "$X"
python3 physical_ai/tesla/gen_html_json.py "$X" physical_ai/tesla/html.json
python3 tools/company_html/build_company_html.py physical_ai/tesla
python3 tools/company_html/check_company_html.py physical_ai/tesla
python3 tools/segment_check/check_segments.py physical_ai/tesla
