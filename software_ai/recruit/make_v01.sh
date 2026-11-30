#!/bin/bash
# Recruit 個股模型 v0.1：建置 → LibreOffice 重算 → 核對 → HTML。
#   bash software_ai/recruit/make_v01.sh              # 沿用 data/sens_v01_20261129.json
#   SENS=1 bash software_ai/recruit/make_v01.sh       # 重跑敏感度（JOBS=2；約 10 分鐘）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD"
VDATE="${VDATE:-20261129}"; VER="${VER:-0.1}"
OUTNAME="${VDATE}_Recruit個股模型_v${VER}.xlsx"
SJ="software_ai/recruit/data/sens_v${VER//./}_${VDATE}.json"
python3 software_ai/recruit/facts_recruit.py > /dev/null
python3 tools/tokenomics/import_tokenomics.py --check software_ai/recruit/data/tokenomics_snapshot_v22.0.json --tokenomics "${TOKENOMICS_DIR:-/home/claude/tokenomics}"
if [ "${SENS:-0}" = "1" ]; then python3 software_ai/recruit/sens_recruit.py "$WD/sens" "$SJ" "${JOBS:-2}"; fi
ROWMAP="$WD/rowmap.json" python3 software_ai/recruit/build_recruit.py "$WD/raw.xlsx" --sens "$SJ"
mkdir -p "$WD/out" software_ai/recruit/dist
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" > /dev/null 2>&1
cp "$WD/out/raw.xlsx" "software_ai/recruit/dist/$OUTNAME"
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
