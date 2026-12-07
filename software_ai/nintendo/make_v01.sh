#!/bin/bash
# 任天堂個股模型 v0.1：事實總帳 → Tokenomics --check → （敏感度與反解）→ 建置 → LibreOffice 重算 → 核對 → HTML → 治理。
#   bash software_ai/nintendo/make_v01.sh          # 沿用 data/sens_v01.json
#   SENS=1 bash software_ai/nintendo/make_v01.sh   # 重跑敏感度與反解
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"; T=software_ai/nintendo
WD="${WD:-${TMPDIR:-/tmp}/scratch/nintendo}"; mkdir -p "$WD" $T/dist
VDATE="${VDATE:-20261207}"; OUT="${VDATE}_任天堂個股模型_v0.1.xlsx"
LO="${LO_PROFILE:-$WD/lo}"          # LibreOffice 設定檔；多代理同機時由環境變數指定專屬路徑
python3 $T/facts_nintendo.py
# Tokenomics 重現檢查：預設 /home/claude/tokenomics；找不到 clone 就失敗，不得靜默略過（import_tokenomics.py 找不到 clone 時只警告並略過，故先自行檢查）
TKD="${TOKENOMICS_DIR:-/home/claude/yinchenchang/tokenomics}"
if [ ! -d "$TKD" ]; then echo "失敗：找不到 Tokenomics clone：$TKD（設 TOKENOMICS_DIR）；--check 不得略過" >&2; exit 1; fi
python3 tools/tokenomics/import_tokenomics.py --check $T/data/tokenomics_snapshot_v22.5.json --tokenomics "$TKD"
# WEEKLY_PX：本模型無「成品＝改版影響拆解最後一步」型檢查，換價重建不需另行略過
python3 $T/build_nintendo.py "$WD/probe.xlsx" >/dev/null
if [ "${SENS:-0}" = "1" ]; then JOBS="${JOBS:-4}" LO_PROFILE="${LO_PROFILE:-}" python3 $T/sens_nintendo.py "$WD/sens" $T/data/sens_v01.json; fi
ROWMAP="$WD/rowmap.json" python3 $T/build_nintendo.py "$WD/raw.xlsx" --sens $T/data/sens_v01.json
rm -rf "$WD/out"; LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LO --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$T/dist/$OUT"
# Excel 具名範圍相容（G14-8）：像儲存格位址的名稱前加底線；只改名稱與公式文字，數值不變
python3 tools/model_governance/excel_names.py --fix "$T/dist/$OUT"
python3 - "$T/dist/$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True); bad = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")): bad.append(f"{ws.title}!{c.coordinate}={c.value}")
print("重算後錯誤格：", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
# G11 第 8 條掃描（Excel 相容）：具名範圍不得像儲存格位址（英文字母 1–3 個接數字）、不得以 R／C 接數字開頭或只有 R／C；公式內字串常值 ≤ 255 字元
python3 - "$WD/raw.xlsx" "$T/dist/$OUT" <<'PY'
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
python3 tools/in_layout/check_in_layout.py "$T/dist/$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$T/dist/$OUT" --require-keycol
python3 tools/segment_check/check_segments.py $T
python3 tools/model_governance/check_rating_gate.py "$T/dist/$OUT" --strict
python3 $T/gen_html_json.py "$T/dist/$OUT" "$WD/rowmap.json" $T/html.json
python3 tools/company_html/build_company_html.py $T
python3 tools/company_html/check_company_html.py $T
python3 tools/company_html/check_layout_v13.py "$T/dist/${OUT%.xlsx}.html" --xlsx "$T/dist/$OUT"
python3 tools/model_governance/version_table.py $T --update
python3 tools/model_governance/check_governance.py "$T/dist/$OUT" --html "$T/dist/${OUT%.xlsx}.html" --display $T
python3 tools/model_governance/excel_names.py --check "$T/dist/$OUT"
