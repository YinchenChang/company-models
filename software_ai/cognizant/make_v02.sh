#!/bin/bash
# Cognizant 個股模型 v0.2.1：建置 → （敏感度與反解）→ LibreOffice 重算 → 核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/cognizant/make_v02.sh            # 沿用已提交的 data/sens_v021_20261224.json 與 data/rev_solve_v021.json
#   SENS=1 bash software_ai/cognizant/make_v02.sh     # 改了輸入或公式後重跑敏感度與反解（約 90 次整本重算）
#   WD=/tmp/g14/cognizant/wd TMPDIR=/tmp/g14/cognizant/tmp JOBS=1 SENS=1 bash ...   # 指定暫存與 LibreOffice 設定檔位置（$WD/lo；敏感度的設定檔在 TMPDIR 下）、敏感度並行數
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
F=software_ai/cognizant
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" $F/dist
S=$F/data/sens_v021_20261224.json; RV=$F/data/rev_solve_v021.json
OUT=$F/dist/20261224_Cognizant個股模型_v0.2.1.xlsx
# Tokenomics 重現檢查：找不到目錄就失敗，不得靜默略過
TKDIR="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check $F/data/tokenomics_snapshot_v22.6.json --tokenomics "$TKDIR"
python3 $F/build_cognizant.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then python3 $F/sens_cognizant.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" "$RV" "${JOBS:-2}"; fi
python3 $F/build_cognizant.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S" --rev "$RV"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
# G11-8：具名範圍不得像儲存格位址（最後一次重算存檔後修正，已有的保留）
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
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
