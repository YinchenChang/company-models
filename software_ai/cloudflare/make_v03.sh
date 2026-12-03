#!/bin/bash
# Cloudflare 個股模型 v0.3（G14）：建置（含敏感度與 G14 影響拆解整本重算）→ LibreOffice 重算 → 錯誤值掃描 → Excel 具名相容 → html.json → HTML → 全部核對。
#   bash software_ai/cloudflare/make_v03.sh                      # 沿用已提交的 data/sens_v03.json（含 G14 影響拆解快照）
#   SENS=1 JOBS=1 WD=/tmp/g14/cloudflare/wd LO_PROFILE=/tmp/g14/cloudflare/lo TOKENOMICS_DIR=<Tokenomics clone> bash software_ai/cloudflare/make_v03.sh
#       改了輸入或公式後重跑敏感度與影響拆解（整本重算，JOBS 控制並行；多個代理同時建置時各用各的 LO_PROFILE）
# 市場輸入（現價、rf、同業 P/S、相對倍數）一律讀 software_ai/data 的資料檔（tools/px.py）；換價時只換資料檔，不改本程式。
# 需要 python3＋openpyxl、LibreOffice（soffice）；WD 指定暫存資料夾。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
P=software_ai/cloudflare
export WD="${WD:-$(mktemp -d)}"
export LO_PROFILE="${LO_PROFILE:-$WD/lo}"
python3 $P/build_cloudflare.py
# 舊版移到 dist/_待刪除/：必須是 git 上的原始檔（不是重建的複本），且不留新版號的複本；既有的（v0.1）不動
mkdir -p $P/dist/_待刪除
for f in 20261202_Cloudflare個股模型_v0.2.xlsx 20261202_Cloudflare個股模型_v0.2.html; do
  [ -e "$P/dist/$f" ] || continue          # 已在 _待刪除/（v0.3 合併後即是如此；每週換價重建時不需再搬）
  git show "origin/main:$P/dist/$f" > "$P/dist/_待刪除/$f" 2>/dev/null || git show "HEAD:$P/dist/$f" > "$P/dist/_待刪除/$f"
  rm -f "$P/dist/$f"
done
rm -f $P/dist/_待刪除/*v0.3.*
OUT="$P/dist/20261203_Cloudflare個股模型_v0.3.xlsx"
# G11-8：具名範圍不得像儲存格位址（最後一次重算存檔後修正，已有的保留）
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 $P/gen_html_json.py "$OUT" $P/html.json
python3 tools/segment_check/check_segments.py $P
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $P
python3 tools/company_html/check_company_html.py $P
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/tokenomics/import_tokenomics.py --check $P/data/tokenomics_snapshot_v22.0.json --tokenomics "${TOKENOMICS_DIR:-${TOKENOMICS:-/home/claude/tokenomics}}"
! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
echo "全部核對完成"
