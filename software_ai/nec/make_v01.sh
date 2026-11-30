#!/bin/bash
# NEC 個股模型 v0.1：建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/nec/make_v01.sh            # 沿用已存的敏感度與反解
#   SENS=1 bash software_ai/nec/make_v01.sh     # 改了輸入、公式或 facts 後重跑敏感度與反解（JOBS=2）
#   RELMULT=1 bash software_ai/nec/make_v01.sh  # 在暫存副本重跑相對倍數與同業 P/S（不改共用 CSV），只把 NEC 的兩個 json 拷回 data/relmult_hist/out/
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
# Tokenomics 重現檢查：找不到 clone 就失敗，不得靜默略過
TKDIR="${TOKENOMICS_DIR:-/home/claude/tokenomics}"
[ -d "$TKDIR" ] || { echo "找不到 Tokenomics clone：$TKDIR（設 TOKENOMICS_DIR）；--check 不得略過"; exit 1; }
python3 tools/tokenomics/import_tokenomics.py --check software_ai/nec/data/tokenomics_snapshot_v22.0.json --tokenomics "$TKDIR"
WD="${WD:-${TMPDIR:-/tmp}/scratch/nec/wd}"; mkdir -p "$WD/out" software_ai/nec/dist; export ROWMAP="$WD/rowmap.json"
N=software_ai/nec; S=$N/data/sens_v01_20261129.json; K=$N/data/kreq_v01.json
OUT=$N/dist/20261129_NEC個股模型_v0.1.xlsx
if [ "${RELMULT:-0}" = "1" ]; then
  RM="${RM:-${TMPDIR:-/tmp}/scratch/nec/rm}"; rm -rf "$RM"; mkdir -p "$RM"; cp -r software_ai "$RM/software_ai"
  (cd "$RM/software_ai" && python3 data/tools/relmult_hist.py --company nec && python3 data/tools/peer_ps_current.py --date 20261127 --company nec)
  cp "$RM/software_ai/data/relmult_hist/out/nec.json" "$RM/software_ai/data/relmult_hist/out/peer_ps_20261127_nec.json" software_ai/data/relmult_hist/out/
fi
cp software_ai/data/relmult_hist/out/nec.json $N/data/relmult_hist_nec.json
cp software_ai/data/relmult_hist/out/peer_ps_20261127_nec.json $N/data/peer_ps_20261127_nec.json
python3 $N/facts_nec.py
python3 $N/build_nec.py "$WD/raw0.xlsx"
if [ "${SENS:-0}" = "1" ]; then
  python3 $N/sens_nec.py "$WD/raw0.xlsx" "$ROWMAP" "$S" 2
  python3 $N/kreq_nec.py "$WD/raw0.xlsx" "$ROWMAP" "$K"
fi
python3 $N/build_nec.py "$WD/raw.xlsx" --sens "$S" --kreq "$K"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$WD/lo --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 $N/gen_html_json.py "$OUT" "$ROWMAP" $N/html.json
python3 tools/segment_check/check_segments.py $N
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py $N
python3 tools/company_html/check_company_html.py $N
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/version_table.py $N --update
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html" --display $N
