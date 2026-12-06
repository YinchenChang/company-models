#!/bin/bash
# Microsoft 個股模型 v0.3.11（v0.3.11：外部稽核優化第三波〔W3-7 同業換價分離淨負債、W3-5 Tokenomics 快照 v22.0〕；v0.3.10：只換現價 2026-11-20 收盤與同業倍數〔工作單 px1120〕；v0.3.9：只換現價 2026-11-13 收盤〔工作單 px1113〕；v0.3.8：個股 HTML 版面規格 v1.3＋Coord 頁三層協調；v0.3.4：Tokenomics 快照 v21.9；v0.3.5：Tokenomics 快照 v21.10；v0.3.6：只改展示層〔個股 HTML 版面規格 v1.0〕）：一次跑完 建置 → LibreOffice 重算 → 核對 → segment_check → 版面轉換 → HTML。
#   bash microsoft/make_v03.sh            # 用已提交的變動拆解 microsoft/data/attrib_v031_20261029.json（Recon 第 5、6 節）
#   SENS=1 bash microsoft/make_v03.sh     # 先重跑 C10 重解與變動拆解（microsoft/attrib_v031.py --solve，約 15 次整本重算），
#                                          再重跑 Sens 整本重算案例（microsoft/sens_v033.py，約 60 次整本重算 → data/sens_v0311_20261124.json）
# 敏感度（Sens 頁）：原有案例在同一本 xlsx 內以完整引擎區塊計算；v0.3.3 補的案例（原則第 9 節）為整本重算的數值。需要：python3＋openpyxl、python-docx、LibreOffice（soffice）。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD"
OUTNAME="20261206_Microsoft個股模型_v0.3.12.xlsx"
python3 microsoft/facts_fy27q1.py
if [ "${SENS:-0}" = "1" ]; then
  python3 microsoft/attrib_v031.py --solve
  python3 microsoft/sens_v033.py
fi
ROWMAP="$WD/rowmap.json" python3 microsoft/build_microsoft.py "$WD/raw.xlsx"
mkdir -p "$WD/out"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file:///tmp/lo_microsoft --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" > /dev/null 2>&1
cp "$WD/out/raw.xlsx" "microsoft/dist/$OUTNAME"
python3 tools/model_governance/excel_names.py --fix "microsoft/dist/$OUTNAME"   # Excel 不接受像儲存格位址的名稱（G-T07；2026-12-06 補進本腳本：v0.3.12 新增 wc27 觸發）
python3 microsoft/check_v03.py "microsoft/dist/$OUTNAME"
python3 mag/check_in_layout.py "microsoft/dist/$OUTNAME"
python3 tools/sens_coverage/check_sens_coverage.py "microsoft/dist/$OUTNAME" --require-keycol   # v0.3.3：敏感度覆蓋（原則第 9 節）
python3 tools/segment_check/check_segments.py microsoft
python3 tools/company_html/relayout.py microsoft "microsoft/dist/$OUTNAME"   # v0.3.6：html.json 轉成個股 HTML 版面規格 v1.0（讀 microsoft/layout_spec.py；須在重算後）
python3 microsoft/gen_html_v13.py "microsoft/dist/$OUTNAME" "$WD/rowmap.json" microsoft/html.json   # v0.3.8：html.json 轉 v1.3（讀 v038_post 的列號）
python3 tools/company_html/build_company_html.py microsoft
python3 tools/company_html/check_company_html.py microsoft
python3 tools/company_html/check_layout_v13.py microsoft/dist/*v0.3.12.html --xlsx "microsoft/dist/$OUTNAME"
