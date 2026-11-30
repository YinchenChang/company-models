#!/bin/bash
# CyberAgent 個股模型 v0.1：建置 → LibreOffice 重算 → 核對 → HTML。
#   bash software_ai/cyberagent/make_cyberagent.sh              # 沿用 data/sens_v010_20261116.json
#   SENS=1 bash software_ai/cyberagent/make_cyberagent.sh       # 重跑敏感度（約 1 分鐘）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD"
VDATE="${VDATE:-20261129}"; VER="${VER:-0.1}"
OUTNAME="${VDATE}_CyberAgent個股模型_v${VER}.xlsx"
SJ="software_ai/cyberagent/data/sens_v${VER//./}_${VDATE}.json"
TKD="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKD/model" ] || { echo "找不到 Tokenomics clone：$TKD（Tokenomics 快照核對不得略過）" >&2; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check software_ai/cyberagent/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKD"
if [ "${SENS:-0}" = "1" ]; then python3 software_ai/cyberagent/sens_cyberagent.py "$WD/sens" "$SJ" "${JOBS:-2}"; fi
ROWMAP="$WD/rowmap.json" python3 software_ai/cyberagent/build_cyberagent.py "$WD/raw.xlsx" --sens "$SJ"
mkdir -p "$WD/out" software_ai/cyberagent/dist
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" > /dev/null 2>&1
cp "$WD/out/raw.xlsx" "software_ai/cyberagent/dist/$OUTNAME"
python3 software_ai/cyberagent/check_cyberagent.py "software_ai/cyberagent/dist/$OUTNAME"
python3 tools/model_governance/check_rating_gate.py "software_ai/cyberagent/dist/$OUTNAME" --strict
python3 tools/in_layout/check_in_layout.py "software_ai/cyberagent/dist/$OUTNAME"
python3 tools/sens_coverage/check_sens_coverage.py "software_ai/cyberagent/dist/$OUTNAME" --require-keycol
python3 tools/segment_check/check_segments.py software_ai/cyberagent
python3 software_ai/cyberagent/gen_html_json.py "software_ai/cyberagent/dist/$OUTNAME" "$WD/rowmap.json" software_ai/cyberagent/html.json
python3 tools/company_html/build_company_html.py software_ai/cyberagent
python3 tools/company_html/check_company_html.py software_ai/cyberagent
python3 tools/company_html/check_layout_v13.py "software_ai/cyberagent/dist/${OUTNAME%.xlsx}.html" --xlsx "software_ai/cyberagent/dist/$OUTNAME"
python3 tools/model_governance/check_governance.py "software_ai/cyberagent/dist/$OUTNAME" --html "software_ai/cyberagent/dist/${OUTNAME%.xlsx}.html"
