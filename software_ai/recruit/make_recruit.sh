#!/bin/bash
# Recruit 個股模型 v0.2：建置 → LibreOffice 重算 → 核對 → HTML。市場輸入（現價、rf、同業 P/S、相對倍數）由建置程式讀 software_ai/data/ 的共用檔。
#   bash software_ai/recruit/make_recruit.sh              # 沿用 data/sens_v02_20261203.json
#   SENS=1 bash software_ai/recruit/make_recruit.sh       # 重跑敏感度（整本重算；JOBS 預設 1）
#   WD=/tmp/g14/recruit/wd bash ...                       # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD"
VDATE="${VDATE:-20261203}"; VER="${VER:-0.2}"
OUTNAME="${VDATE}_Recruit個股模型_v${VER}.xlsx"
SJ="software_ai/recruit/data/sens_v${VER//./}_${VDATE}.json"
TKD="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
export LO_PROFILE="$WD/lo"
[ -d "$TKD/model" ] || { echo "找不到 Tokenomics clone：$TKD（Tokenomics 快照核對不得略過）" >&2; exit 1; }
python3 software_ai/recruit/facts_recruit.py > /dev/null
python3 tools/tokenomics/import_tokenomics.py --check software_ai/recruit/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKD"
if [ "${SENS:-0}" = "1" ]; then python3 software_ai/recruit/sens_recruit.py "$WD/sens" "$SJ" "${JOBS:-1}"; fi
ROWMAP="$WD/rowmap.json" python3 software_ai/recruit/build_recruit.py "$WD/raw.xlsx" --sens "$SJ"
mkdir -p "$WD/out" software_ai/recruit/dist
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" > /dev/null 2>&1
cp "$WD/out/raw.xlsx" "software_ai/recruit/dist/$OUTNAME"
# G11-8：具名範圍不得像儲存格位址（最後一次重算存檔後修正，已有的保留）
python3 tools/model_governance/excel_names.py --fix "software_ai/recruit/dist/$OUTNAME"
python3 tools/model_governance/excel_names.py --check "software_ai/recruit/dist/$OUTNAME"
python3 - "software_ai/recruit/dist/$OUTNAME" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 software_ai/recruit/check_recruit.py "software_ai/recruit/dist/$OUTNAME"
python3 tools/model_governance/check_rating_gate.py "software_ai/recruit/dist/$OUTNAME" --strict
python3 tools/in_layout/check_in_layout.py "software_ai/recruit/dist/$OUTNAME"
python3 tools/sens_coverage/check_sens_coverage.py "software_ai/recruit/dist/$OUTNAME" --require-keycol
python3 tools/segment_check/check_segments.py software_ai/recruit
python3 software_ai/recruit/gen_html_json.py "software_ai/recruit/dist/$OUTNAME" "$WD/rowmap.json" software_ai/recruit/html.json
python3 tools/company_html/build_company_html.py software_ai/recruit
python3 tools/company_html/check_company_html.py software_ai/recruit
python3 tools/company_html/check_layout_v13.py "software_ai/recruit/dist/${OUTNAME%.xlsx}.html" --xlsx "software_ai/recruit/dist/$OUTNAME"
python3 tools/model_governance/check_governance.py "software_ai/recruit/dist/$OUTNAME" --html "software_ai/recruit/dist/${OUTNAME%.xlsx}.html"
