#!/bin/bash
# Samsung SDS 個股模型 v0.2：建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/samsungsds/make_v02.sh            # 沿用已存的敏感度與反解
#   SENS=1 bash software_ai/samsungsds/make_v02.sh     # 改了輸入、公式或 facts 後重跑敏感度與反解
#   WD=/tmp/g14/samsungsds/wd JOBS=1 SENS=1 bash ...    # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）、敏感度並行數
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-${TMPDIR:-/tmp}/scratch/samsungsds/make}"; mkdir -p "$WD/out" software_ai/samsungsds/dist; export ROWMAP="$WD/rowmap.json"
N=software_ai/samsungsds; S=$N/data/sens_v02_20261203.json; K=$N/data/kreq_v02.json
OUT=$N/dist/20261203_SamsungSDS個股模型_v0.2.xlsx
python3 $N/facts_samsungsds.py
TK="${TOKENOMICS_DIR:-/home/claude/yinchenchang/tokenomics}"   # Tokenomics clone；找不到就失敗，不得略過 --check
[ -d "$TK" ] || { echo "找不到 Tokenomics clone：$TK（設 TOKENOMICS_DIR 或 clone 到該路徑）" >&2; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check $N/data/tokenomics_snapshot_v22.0.json --tokenomics "$TK"
python3 $N/build_samsungsds.py "$WD/raw0.xlsx"
if [ "${SENS:-0}" = "1" ]; then
  LO_PROFILE="$WD/lo" python3 $N/sens_samsungsds.py "$WD/raw0.xlsx" "$ROWMAP" "$S" "${JOBS:-1}"
  LO_PROFILE="$WD/lo" python3 $N/kreq_samsungsds.py "$WD/raw0.xlsx" "$ROWMAP" "$K"
fi
python3 $N/build_samsungsds.py "$WD/raw.xlsx" --sens "$S" --kreq "$K"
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
python3 $N/gen_html_json.py "$OUT" "$ROWMAP" $N/html.json
python3 tools/segment_check/check_segments.py $N
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py $N
python3 tools/company_html/check_company_html.py $N
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/version_table.py $N --update
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html" --display $N
python3 $N/scan_excel_compat.py "$OUT"
