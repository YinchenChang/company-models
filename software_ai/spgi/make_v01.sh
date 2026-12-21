#!/bin/bash
# S&P Global（SPGI）個股模型 v0.1：建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/spgi/make_v01.sh            # VDATE 預設 20261221； 沿用已提交的敏感度與反解
#   SENS=1 bash software_ai/spgi/make_v01.sh     # 改了輸入或公式後重跑敏感度與反解（整本重算）
#   PAGE=0 bash ...                              # 不重出閱讀頁（markets/stock_pages/site/spgi.html、ledger/spgi.json）
#   BANNED_WORDS_FILE=<一行一詞的檔案> bash ...    # 專屬核對掃描非公開情境字樣（清單不放進 repo）
#   WD=/tmp/spgi_wd TMPDIR=... JOBS=1 SENS=1 bash ...   # 指定暫存與 LibreOffice 設定檔位置（$WD/lo）、敏感度並行數（敏感度與反解腳本的暫存在 $TMPDIR）
set -euo pipefail
VDATE="${VDATE:-20261221}"
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
# Tokenomics 重現檢查：找不到 clone 就失敗，不得靜默略過
TKDIR="${TOKENOMICS_DIR:-/tmp/tk_spgi}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check software_ai/spgi/data/tokenomics_snapshot_v22.5.json --tokenomics "$TKDIR"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" software_ai/spgi/dist
S=software_ai/spgi/data/sens_v01_${VDATE}.json; K=software_ai/spgi/data/kreq_v01.json
OUT=software_ai/spgi/dist/${VDATE}_SPGlobal個股模型_v0.1.xlsx
python3 software_ai/spgi/build_spgi.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then
  python3 software_ai/spgi/sens_spgi.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" "${JOBS:-2}"
  python3 software_ai/spgi/kreq_spgi.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$K"
fi
python3 software_ai/spgi/build_spgi.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S" --kreq "$K"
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
python3 software_ai/spgi/gen_readme_md.py "$OUT" "$WD/rowmap.json"
python3 software_ai/spgi/gen_facts_spgi.py >/dev/null
# 閱讀頁 v2.0（markets/stock_pages/src/pai.py＋pai_cfg/spgi.py）：src 的 stocklib.py 把 REPO 寫死在主目錄，故複製到暫存並改成本 repo 根目錄後執行
if [ "${PAGE:-1}" = "1" ]; then
  rm -rf "$WD/pagesrc" && cp -r markets/stock_pages/src "$WD/pagesrc"
  sed -i "s#^REPO = .*#REPO = \"$ROOT\"#" "$WD/pagesrc/stocklib.py" "$WD/pagesrc/pai.py"
  FACTS="$WD/page_facts.json" python3 "$WD/pagesrc/pai.py" spgi markets/stock_pages/site/spgi.html markets/stock_pages/ledger/spgi.json
fi
python3 software_ai/spgi/check_spgi.py "$OUT" "$WD/rowmap.json" markets/stock_pages/site/spgi.html markets/stock_pages/ledger/spgi.json markets/stock_pages/src/pai_cfg/spgi.py
python3 software_ai/spgi/gen_html_json.py "$OUT" "$WD/rowmap.json" software_ai/spgi/html.json
python3 tools/segment_check/check_segments.py software_ai/spgi
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py software_ai/spgi
python3 tools/company_html/check_company_html.py software_ai/spgi
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/textdb/check_inputs_vs_dist.py software_ai/spgi
