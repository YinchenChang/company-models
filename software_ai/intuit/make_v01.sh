#!/bin/bash
# Intuit 個股模型 v0.1：建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/intuit/make_v01.sh            # 沿用已提交的敏感度與反解
#   SENS=1 bash software_ai/intuit/make_v01.sh     # 改了輸入或公式後重跑敏感度與反解（整本重算）
#   WD=/tmp/g14/intuit/wd JOBS=1 SENS=1 bash ...    # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）、敏感度並行數
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" software_ai/intuit/dist
LOP="${LO_PROFILE:-$WD/lo}"; VDATE="${VDATE:-20261207}"
S=software_ai/intuit/data/sens_v01.json; K=software_ai/intuit/data/kreq_v01.json
OUT=software_ai/intuit/dist/${VDATE}_Intuit個股模型_v0.1.xlsx
# Tokenomics 重現檢查：找不到 clone 就失敗，不得靜默略過
TKD="${TOKENOMICS_DIR:-${TOKENOMICS:-/home/claude/yinchenchang/tokenomics}}"
if [ ! -d "$TKD" ]; then echo "失敗：找不到 Tokenomics clone：$TKD（設 TOKENOMICS_DIR）；--check 不得略過" >&2; exit 1; fi
python3 tools/tokenomics/import_tokenomics.py --check software_ai/intuit/data/tokenomics_snapshot_v22.5.json --tokenomics "$TKD"
python3 software_ai/intuit/build_intuit.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then
  python3 software_ai/intuit/sens_intuit.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" "${JOBS:-2}"
  python3 software_ai/intuit/kreq_intuit.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$K"
fi
python3 software_ai/intuit/build_intuit.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S" --kreq "$K"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LOP --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
# G11-8：具名範圍不得像儲存格位址（最後一次重算存檔後修正，已有的保留）
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True); bad = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")): bad.append((ws.title, c.coordinate, c.value))
print("錯誤值掃描：", "無" if not bad else bad[:10]); sys.exit(1 if bad else 0)
PY
python3 software_ai/intuit/gen_html_json.py "$OUT" "$WD/rowmap.json" software_ai/intuit/html.json
python3 tools/segment_check/check_segments.py software_ai/intuit
# G11 第 8 條掃描（Excel 相容）：具名範圍不得像儲存格位址（英文字母 1–3 個接數字）、不得以 R／C 接數字開頭或只有 R／C；公式內字串常值 ≤ 255 字元
python3 - "$WD/raw.xlsx" "$OUT" <<'PY'
import sys, re, openpyxl
bad = []; nn = nf = nlit = 0
for fn in sys.argv[1:]:
    wb = openpyxl.load_workbook(fn)
    for nm in wb.defined_names:
        nn += 1
        if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", nm) or re.match(r"[RrCc][0-9]", nm) or re.fullmatch(r"[RrCc]", nm): bad.append(f"{fn.split('/')[-1]} 名稱 {nm}")
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    nf += 1
                    for m in re.finditer(r'"((?:[^"]|"")*)"', v):
                        nlit += 1
                        if len(m.group(1).replace('""', '"')) > 255: bad.append(f"{fn.split('/')[-1]} {ws.title}!{c.coordinate} 字串常值 {len(m.group(1))} 字元")
print(f"G11-8 掃描：具名範圍 {nn}（兩檔合計）、公式 {nf}、字串常值 {nlit}；違規 {len(bad)}", bad[:8]); sys.exit(1 if bad else 0)
PY
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py software_ai/intuit
python3 tools/company_html/check_company_html.py software_ai/intuit
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
