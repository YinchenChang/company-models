#!/bin/bash
# 美團個股模型 v0.1：事實總帳 → Tokenomics --check → （敏感度與反解）→ 建置 → 重算 → 具名範圍修正 → 核對 → HTML → 治理。
#   bash software_ai/meituan/make_v01.sh                # 沿用 data/sens_v01_<VDATE>.json
#   SENS=1 JOBS=1 bash software_ai/meituan/make_v01.sh   # 重跑敏感度與反解（JOBS＝並行數，預設 1）
# 市場輸入（現價、匯率、rf、同業 P/S、相對倍數）建置時讀 software_ai/data 下的檔案，不寫死（G14）。
# 重算：tools/textdb/bin 放在 PATH 最前面，soffice 由 tools/textdb/recalc.py 代替（規則第 28 條「計算由程式執行」）；要改回 LibreOffice，設 USE_LO=1。
# WD 指定工作目錄（預設 mktemp -d 新建暫存目錄）；LO_PROFILE 指定 LibreOffice 設定檔路徑；TOKENOMICS_DIR（或 TOKENOMICS）指定 Tokenomics clone。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
[ "${USE_LO:-0}" = "1" ] || export PATH="$ROOT/tools/textdb/bin:$PATH"
T=software_ai/meituan
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD" $T/dist
LO="${LO_PROFILE:-$WD/lo}"
VDATE="${VDATE:-20261219}"; VER="${VER:-0.1}"; export VDATE
OUT="${VDATE}_美團個股模型_v${VER}.xlsx"
SJ="$T/data/sens_v${VER//./}_${VDATE}.json"
python3 $T/facts_meituan.py
# Tokenomics 重現檢查：clone 在才跑 --check；clone 不在時明確警告並略過這一步（其餘步驟照跑），README「建置」一節有說明。
TKD="${TOKENOMICS_DIR:-${TOKENOMICS:-}}"
if [ -n "$TKD" ] && [ -d "$TKD" ]; then
  python3 tools/tokenomics/import_tokenomics.py --check $T/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKD"
else
  echo "警告：找不到 Tokenomics clone（未設 TOKENOMICS_DIR／TOKENOMICS，或路徑不存在：${TKD:-未設}）——略過 import_tokenomics.py --check。快照 $T/data/tokenomics_snapshot_v22.0.json 未在本次建置重現核對。" >&2
fi
python3 $T/build_meituan.py "$WD/probe.xlsx" >/dev/null
if [ "${SENS:-0}" = "1" ]; then python3 $T/sens_meituan.py "$WD/sens" "$SJ" "${JOBS:-1}"; fi
SARG=(); [ -f "$SJ" ] && SARG=(--sens "$SJ")
ROWMAP="$WD/rowmap.json" python3 $T/build_meituan.py "$WD/raw.xlsx" "${SARG[@]}"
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
# G11 第 8 條掃描（Excel 相容）：具名範圍不得像儲存格位址、不得以 R／C 接數字開頭或只有 R／C；公式內字串常值 ≤ 255 字元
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
python3 $T/check_meituan.py "$T/dist/$OUT"
python3 tools/in_layout/check_in_layout.py "$T/dist/$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$T/dist/$OUT" --require-keycol
python3 tools/segment_check/check_segments.py $T
python3 tools/model_governance/check_rating_gate.py "$T/dist/$OUT" --strict
python3 $T/gen_html_json.py "$T/dist/$OUT" "$WD/rowmap.json" $T/html.json
python3 tools/company_html/build_company_html.py $T
python3 tools/company_html/check_company_html.py $T
python3 tools/company_html/check_layout_v13.py "$T/dist/${OUT%.xlsx}.html" --xlsx "$T/dist/$OUT"
python3 tools/model_governance/check_governance.py "$T/dist/$OUT" --html "$T/dist/${OUT%.xlsx}.html"
python3 tools/model_governance/excel_names.py --check "$T/dist/$OUT"
python3 tools/textdb/check_inputs_vs_dist.py $T
python3 tools/textdb/engine.py "$T/dist/$OUT" --show 5
