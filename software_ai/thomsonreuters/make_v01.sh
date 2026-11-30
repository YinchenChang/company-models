#!/bin/bash
# ThomsonReuters 個股模型 v0.1：建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/thomsonreuters/make_v01.sh            # 沿用已提交的敏感度與反解
#   SENS=1 bash software_ai/thomsonreuters/make_v01.sh     # 改了輸入或公式後重跑敏感度（約 80 案）與反解（約 25 次重算）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
# Tokenomics 重現檢查：找不到 clone 就失敗，不得靜默略過
TKDIR="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check software_ai/thomsonreuters/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKDIR"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" software_ai/thomsonreuters/dist
S=software_ai/thomsonreuters/data/sens_v01_20261129.json; K=software_ai/thomsonreuters/data/kreq_v01.json
OUT=software_ai/thomsonreuters/dist/20261129_ThomsonReuters個股模型_v0.1.xlsx
python3 software_ai/thomsonreuters/build_thomsonreuters.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then
  python3 software_ai/thomsonreuters/sens_thomsonreuters.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" 2
  python3 software_ai/thomsonreuters/kreq_thomsonreuters.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$K"
fi
python3 software_ai/thomsonreuters/build_thomsonreuters.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S" --kreq "$K"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 software_ai/thomsonreuters/gen_readme_md.py "$OUT" "$WD/rowmap.json"
python3 software_ai/thomsonreuters/gen_html_json.py "$OUT" "$WD/rowmap.json" software_ai/thomsonreuters/html.json
python3 tools/segment_check/check_segments.py software_ai/thomsonreuters
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py software_ai/thomsonreuters
python3 tools/company_html/check_company_html.py software_ai/thomsonreuters
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
