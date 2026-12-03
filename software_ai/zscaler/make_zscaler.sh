#!/bin/bash
# Zscaler 個股模型 v0.3：建置（含敏感度整本重算）→ LibreOffice 重算 → 錯誤值與 Excel 相容掃描 → html.json → HTML → 全部核對。整支可一次跑完。
#   bash software_ai/zscaler/make_zscaler.sh      # 需要 python3＋openpyxl、LibreOffice（soffice）
#   SENS=0 bash ...  只重建不跑敏感度（除錯用；成品的 Sens 頁會是空的，不可交付）
#   ZS_SCRATCH=<資料夾>  建置暫存位置（預設 /home/claude/scratch/zscaler）
#   SWAI_LO_PROFILE=<資料夾>  LibreOffice 設定檔位置（多人同機時各用各的）
#   DECOMP=1  先重跑拆解（data/make_decomp.py → data/decomp_v03.json；約多跑 10 次基準建置）；預設沿用已存的 decomp_v03.json
#   TOKENOMICS_DIR=<Tokenomics clone>  未設定時預設 /home/claude/tokenomics；找不到該資料夾即失敗（不靜默略過）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
P=software_ai/zscaler
TKD="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKD" ] || { echo "找不到 Tokenomics clone：$TKD（設定 TOKENOMICS_DIR）"; exit 1; }
SCR="${ZS_SCRATCH:-/home/claude/scratch/zscaler}"
[ "${DECOMP:-0}" = "1" ] && python3 $P/data/make_decomp.py
if [ "${SENS:-1}" = "0" ]; then python3 $P/build_zscaler.py --no-sens; else python3 $P/build_zscaler.py; fi
OUT="$P/dist/20261203_Zscaler個股模型_v0.3.xlsx"
# LibreOffice 重算後錯誤值掃描（build 已以 LibreOffice 重算成品）＋ G11 第 8 條 Excel 相容掃描（建置原檔與成品各一次）
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True); n = 0; nf = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or "Err:" in c.value): n += 1; print("錯誤值", ws.title, c.coordinate, c.value)
print("錯誤值格數", n); sys.exit(1 if n else 0)
PY
[ -f "$SCR/run/$(basename "$OUT")" ] && python3 $P/scan_excel_compat.py "$SCR/run/$(basename "$OUT")"
python3 $P/scan_excel_compat.py "$OUT"
python3 $P/gen_html_json.py "$OUT" $P/html.json
python3 tools/segment_check/check_segments.py $P
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $P
python3 tools/company_html/check_company_html.py $P
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/excel_names.py --fix "$OUT"
python3 tools/model_governance/excel_names.py --check "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/tokenomics/import_tokenomics.py --check $P/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKD"

! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
echo "make_zscaler.sh 全部通過"
