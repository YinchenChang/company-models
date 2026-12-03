#!/bin/bash
# Fortinet 個股模型 v0.2：建置（含敏感度整本重算）→ LibreOffice 重算 → html.json → HTML → 全部核對。
#   bash software_ai/fortinet/make_fortinet.sh      # 約 4 分鐘；需要 python3＋openpyxl、LibreOffice
#   環境變數 WD（暫存目錄，預設 /tmp/g14/fortinet/wd）、SWAI_LO_PROFILE（LibreOffice 設定檔資料夾；多代理同時建置時各自指定）、JOBS（敏感度並行數，本建置為逐批重算，保留此名以對齊工作單）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
P=software_ai/fortinet
python3 $P/build_fortinet.py
OUT="$P/dist/20261203_Fortinet個股模型_v0.2.xlsx"
# Excel 具名範圍相容（工作單 G11-8、G14 第 2 節第 8 點）：最後一次重算存檔後修正，已有的保留
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 $P/gen_html_json.py "$OUT" $P/html.json
python3 tools/segment_check/check_segments.py $P
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $P
python3 tools/company_html/check_company_html.py $P
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
# Tokenomics 重現檢查：預設 /home/claude/tokenomics（TOKENOMICS_DIR 可覆寫）；找不到就失敗，不得靜默略過
TKLOG="$(mktemp)"
TKDIR="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check $P/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKDIR" 2>&1 | tee "$TKLOG"
! grep -q "略過" "$TKLOG" || { echo "Tokenomics --check 被略過"; exit 1; }
python3 $P/data/check_clause8.py "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
# LibreOffice 重算後錯誤值掃描（成品 xlsx 為 LibreOffice 重算版，含各頁公式結果）
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("重算後錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY

! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
