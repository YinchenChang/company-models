#!/bin/bash
# ServiceNow 個股模型 v0.1：建置 →（敏感度與反解）→ LibreOffice 重算 → 核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/servicenow/make_v01.sh            # 沿用已提交的 data/sens_v01.json 與 data/kreq_v01.json
#   SENS=1 bash software_ai/servicenow/make_v01.sh     # 改了輸入或公式後重跑敏感度與反解（約 75 次整本重算，JOBS 控制並行）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
# Tokenomics 重現檢查：找不到 clone 就失敗，不得靜默略過
TKDIR="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check software_ai/servicenow/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKDIR"
F=software_ai/servicenow
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" $F/dist
OUT=$F/dist/20261129_ServiceNow個股模型_v0.1.xlsx
if [ "${SENS:-0}" = "1" ]; then JOBS="${JOBS:-4}" python3 $F/sens_servicenow.py "$WD/sens" --kreq; fi
ROWMAP="$WD/rowmap.json" python3 $F/build_servicenow.py "$WD/raw.xlsx" --sens $F/data/sens_v01.json --kreq $F/data/kreq_v01.json
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 $F/gen_html_json.py "$OUT" "$WD/rowmap.json" $F/html.json
python3 tools/segment_check/check_segments.py $F
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $F
python3 tools/company_html/check_company_html.py $F
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/version_table.py $F --update
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html" --display $F
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
