#!/bin/bash
# Autodesk 個股模型 v0.1：事實總帳 → Tokenomics --check →（敏感度與反解）→ 建置 → LibreOffice 重算 → 具名範圍修正 → 全部核對 → HTML → 治理。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/autodesk/make_v01.sh                  # 沿用已提交的 data/sens_v01.json 與 data/kreq_v01.json
#   SENS=1 JOBS=1 bash software_ai/autodesk/make_v01.sh     # 改了輸入或公式後重跑敏感度與反解（約 90 案＋反解，整本重算）
# 市場輸入（現價、rf、同業 P/S、相對倍數）建置時讀 software_ai/data 與 markets/invest_map/data 下的檔案，不寫死。
# 輸入值的事實來源為 data/inputs/in.csv（一個輸入一列）；autodesk_inputs.py 只放公式列與結構。
# WD 指定工作目錄；LibreOffice 設定檔放 $WD/lo（或由 LO_PROFILE 指定）；TOKENOMICS_DIR 指定 Tokenomics clone；BANNED_WORDS_FILE 指定非公開字樣清單（不進 repo）。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
F=software_ai/autodesk
python3 $F/facts_autodesk.py
# Tokenomics 重現檢查：找不到 clone 就失敗，不得靜默略過
TKDIR="${TOKENOMICS_DIR:-/tmp/tk_autodesk}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check $F/data/tokenomics_snapshot_v22.5.json --tokenomics "$TKDIR"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" $F/dist
export LO_PROFILE="${LO_PROFILE:-$WD/lo}"
VDATE="${VDATE:-20261221}"; export VDATE
OUT=$F/dist/${VDATE}_Autodesk個股模型_v0.1.xlsx
if [ "${SENS:-0}" = "1" ]; then (cd $F && JOBS="${JOBS:-1}" python3 sens_autodesk.py "$WD/sens" --kreq); fi
ROWMAP="$WD/rowmap.json" python3 $F/build_autodesk.py "$WD/raw.xlsx" --sens $F/data/sens_v01.json --kreq $F/data/kreq_v01.json
rm -rf "$WD/out"; LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LO_PROFILE --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --fix "$OUT"      # 最後一次重算存檔後修具名範圍（已有的保留）
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 $F/check_autodesk.py "$OUT" "$WD/rowmap.json"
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
python3 tools/model_governance/excel_names.py --check "$OUT"
python3 tools/textdb/check_inputs_vs_dist.py $F
