#!/bin/bash
# Adobe 個股模型 v0.2：建置 →（敏感度與反解）→ LibreOffice 重算 → 核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/adobe/make_v02.sh            # 沿用已提交的 data/sens_v02_20261203.json 與 data/kreq_v02.json
#   SENS=1 JOBS=1 bash software_ai/adobe/make_v02.sh   # 改了輸入或公式後重跑敏感度與反解（約 75 次整本重算；JOBS＝並行數，預設 1）
# 市場輸入（現價、rf、同業 P/S、相對倍數）建置時讀 software_ai/data 下的檔案，不寫死（工作單 G14）。
# WD 指定工作目錄；LibreOffice 設定檔放 $WD/lo（或由 LO_PROFILE 指定），多個建置同時進行時請各用不同的 WD。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
F=software_ai/adobe
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" $F/dist
export LO_PROFILE="${LO_PROFILE:-$WD/lo}"
OUT=$F/dist/20261203_Adobe個股模型_v0.2.xlsx
# Tokenomics 重現檢查：預設 /home/claude/tokenomics；找不到 clone 就失敗，不得靜默略過（import_tokenomics.py 找不到 clone 時只警告並略過，故先自行檢查）
TKD="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
if [ ! -d "$TKD" ]; then echo "失敗：找不到 Tokenomics clone：$TKD（設 TOKENOMICS_DIR）；--check 不得略過" >&2; exit 1; fi
python3 tools/tokenomics/import_tokenomics.py --check $F/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKD"
python3 $F/facts_adobe.py
if [ "${SENS:-0}" = "1" ]; then JOBS="${JOBS:-1}" python3 $F/sens_adobe.py "$WD/sens" --kreq; fi
ROWMAP="$WD/rowmap.json" python3 $F/build_adobe.py "$WD/raw.xlsx" --sens $F/data/sens_v02_20261203.json --kreq $F/data/kreq_v02.json
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LO_PROFILE --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --fix "$OUT"      # G11-8：最後一次重算存檔後修具名範圍（已有的保留）
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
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
