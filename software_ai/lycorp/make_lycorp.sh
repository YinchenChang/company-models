#!/bin/bash
# LY 個股模型 v0.3.1：建置 → LibreOffice 重算 → 核對 → HTML。市場輸入（現價、匯率、rf、同業 P/S、相對倍數）由建置程式讀 software_ai/data/ 的共用檔。
#   bash software_ai/lycorp/make_lycorp.sh              # 沿用 data/sens_v031_20261222.json
#   SENS=1 bash software_ai/lycorp/make_lycorp.sh       # 重跑敏感度（整本重算約 90 次；JOBS 預設 1）
#   WD=/tmp/g14/lycorp/wd bash ...                      # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD"
VDATE="${VDATE:-20261222}"; VER="${VER:-0.3.1}"
OUTNAME="${VDATE}_LY個股模型_v${VER}.xlsx"
SJ="software_ai/lycorp/data/sens_v${VER//./}_${VDATE}.json"
export LO_PROFILE="$WD/lo"
python3 tools/tokenomics/import_tokenomics.py --check software_ai/lycorp/data/tokenomics_snapshot_v22.6.json
if [ "${SENS:-0}" = "1" ]; then python3 software_ai/lycorp/sens_lycorp.py "$WD/sens" "$SJ" "${JOBS:-1}"; fi
ROWMAP="$WD/rowmap.json" python3 software_ai/lycorp/build_lycorp.py "$WD/raw.xlsx" --sens "$SJ"
mkdir -p "$WD/out" software_ai/lycorp/dist
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" > /dev/null 2>&1
cp "$WD/out/raw.xlsx" "software_ai/lycorp/dist/$OUTNAME"
# G11-8：具名範圍不得像儲存格位址（最後一次重算存檔後修正，已有的保留）
python3 tools/model_governance/excel_names.py --fix "software_ai/lycorp/dist/$OUTNAME"
python3 tools/model_governance/excel_names.py --check "software_ai/lycorp/dist/$OUTNAME"
python3 - "software_ai/lycorp/dist/$OUTNAME" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 software_ai/lycorp/check_lycorp.py "software_ai/lycorp/dist/$OUTNAME"
python3 tools/model_governance/check_rating_gate.py "software_ai/lycorp/dist/$OUTNAME" --strict
python3 tools/in_layout/check_in_layout.py "software_ai/lycorp/dist/$OUTNAME"
python3 tools/sens_coverage/check_sens_coverage.py "software_ai/lycorp/dist/$OUTNAME" --require-keycol
python3 tools/segment_check/check_segments.py software_ai/lycorp
python3 software_ai/lycorp/gen_html_json.py "software_ai/lycorp/dist/$OUTNAME" "$WD/rowmap.json" software_ai/lycorp/html.json
python3 tools/company_html/build_company_html.py software_ai/lycorp
python3 tools/company_html/check_company_html.py software_ai/lycorp
python3 tools/company_html/check_layout_v13.py "software_ai/lycorp/dist/${OUTNAME%.xlsx}.html"
python3 tools/model_governance/check_governance.py "software_ai/lycorp/dist/$OUTNAME" --html "software_ai/lycorp/dist/${OUTNAME%.xlsx}.html"
