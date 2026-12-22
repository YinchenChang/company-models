#!/bin/bash
# CrowdStrike 個股模型 v0.3.1：建置（含敏感度整本重算）→ 反解 → 影響拆解 → 建置 → HTML → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   多個建置同時跑時，先 export LO_PROFILE=/tmp/<專屬資料夾>/lo（LibreOffice 設定檔隔離；build_crowdstrike.py 的 recalc 讀此變數）與 TMPDIR。
#   bash software_ai/crowdstrike/make_crowdstrike.sh            # 沿用已存的敏感度與反解（--quick）
#   SENS=1 bash software_ai/crowdstrike/make_crowdstrike.sh     # 改了輸入或公式後重跑敏感度與反解
# 注意：建置會把 dist/ 內既有成品（含同版號）搬進 dist/_待刪除/；重跑後須刪掉 _待刪除/ 內多出的同版複本。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
N=software_ai/crowdstrike; SCR="${TMPDIR:-/tmp}/scratch/crowdstrike"; mkdir -p $SCR
if [ "${SENS:-0}" = "1" ]; then
  python3 $N/build_crowdstrike.py > /dev/null
  python3 $N/build_crowdstrike.py --reverse > /dev/null
  [ "${WEEKLY_PX:-0}" = 1 ] || python3 $N/impact_v03.py > /dev/null      # 影響拆解（讀 dist/_待刪除/ 內的前一版成品；第一次建置已把它搬進去），寫 data/impact_v03.json
  python3 $N/build_crowdstrike.py
else
  python3 $N/build_crowdstrike.py --quick
fi
OUT=$(ls $N/dist/*_CrowdStrike個股模型_v0.3.1.xlsx)
# Excel 具名範圍相容（Gemini S01-747-01、G-T07）：像儲存格位址的名稱前加底線；只改名稱與公式文字，數值不變
python3 tools/model_governance/excel_names.py --fix "$OUT"
rm -f "$N/dist/_待刪除/$(basename "$OUT")" "$N/dist/_待刪除/$(basename "${OUT%.xlsx}.html")"
python3 $N/gen_html_json.py "$OUT" $SCR/layout.json $N/html.json
python3 tools/company_html/build_company_html.py $N
python3 tools/segment_check/check_segments.py $N
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/check_company_html.py $N
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html" --display $N
! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
