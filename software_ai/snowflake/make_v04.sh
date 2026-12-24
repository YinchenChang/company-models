#!/bin/bash
# Snowflake 個股模型 v0.5（腳本檔名沿用 v04，換價程式以此名呼叫）：（影響拆解）→ 建置 → LibreOffice 重算 → Excel 具名相容 → 核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/snowflake/make_v04.sh                 # 沿用已存的影響拆解、敏感度與反解 data/decomp_v03_20261203.json、data/sens_v05_20261224.json、data/kreq_v05.json
#   DECOMP=1 bash software_ai/snowflake/make_v04.sh        # 重跑影響拆解（工作單 G14 第 3 節；每步整本重算，約 8 次）
#   SENS=1 bash software_ai/snowflake/make_v04.sh          # 重跑敏感度與反解（約 130 案＋28 次反解；並行數固定 1）
#   WD=工作資料夾；LO＝LibreOffice 設定檔資料夾（預設 $WD/lo；多個代理同時建置時各用各的）
# 市場輸入（現價、rf、同業 P/S、相對倍數）一律讀 software_ai/data 的資料檔（px.py）；換價時只換資料檔，不改本程式。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
D=software_ai/snowflake
WD="${WD:-$(mktemp -d)}"; LO="${LO:-$WD/lo}"; mkdir -p "$WD/out" $D/dist "${TMPDIR:-/tmp}/scratch/snowflake"
export LO_PROFILE="$LO"
S=$D/data/sens_v05_20261224.json
K=$D/data/kreq_v05.json
OUT=$D/dist/20261224_Snowflake個股模型_v0.5.xlsx
if [ "${DECOMP:-0}" = "1" ]; then
  python3 $D/decomp_snowflake.py "$WD/dec" "$LO"
fi
python3 $D/build_snowflake.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then
  python3 $D/sens_snowflake.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" 1
  python3 $D/sens_snowflake.py --kreq "$WD/raw0.xlsx" "$WD/rowmap.json" "$K"
fi
python3 $D/build_snowflake.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LO --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True); n = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or "Err:" in c.value): n += 1; print("錯誤值", ws.title, c.coordinate, c.value)
print("錯誤值格數", n); sys.exit(1 if n else 0)
PY
python3 $D/gen_html_json.py "$OUT" "$WD/rowmap.json" $D/html.json
python3 tools/segment_check/check_segments.py $D
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $D
python3 tools/company_html/check_company_html.py $D
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/model_governance/excel_names.py --check "$OUT"
