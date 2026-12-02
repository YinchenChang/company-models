#!/bin/bash
# Cloudflare 個股模型 v0.2：建置（含敏感度整本重算）→ LibreOffice 重算 → 錯誤值掃描 → html.json → HTML → 全部核對。
#   bash software_ai/cloudflare/make_v02.sh            # 沿用已提交的 data/sens_v02.json
#   SENS=1 JOBS=2 bash software_ai/cloudflare/make_v02.sh   # 改了輸入或公式後重跑敏感度（整本重算，JOBS 控制並行）
# 需要 python3＋openpyxl、LibreOffice（soffice）；WD 指定暫存資料夾。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
P=software_ai/cloudflare
export WD="${WD:-$(mktemp -d)}"
python3 $P/build_cloudflare.py
# 舊版移到 dist/_待刪除/：必須是 git 上的原始檔（不是重建的複本），且不留新版號的複本
mkdir -p $P/dist/_待刪除
for f in 20261129_Cloudflare個股模型_v0.1.xlsx 20261129_Cloudflare個股模型_v0.1.html; do
  git show "origin/main:$P/dist/$f" > "$P/dist/_待刪除/$f" 2>/dev/null || git show "HEAD:$P/dist/$f" > "$P/dist/_待刪除/$f"
  rm -f "$P/dist/$f"
done
rm -f $P/dist/_待刪除/*v0.2.*
OUT="$P/dist/20261202_Cloudflare個股模型_v0.2.xlsx"
python3 - "$OUT" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = [(w.title, c.coordinate, c.value) for w in wb for r in w.iter_rows() for c in r if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
print("錯誤值格數", len(bad), bad[:5]); sys.exit(1 if bad else 0)
PY
python3 $P/gen_html_json.py "$OUT" $P/html.json
python3 tools/segment_check/check_segments.py $P
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/company_html/build_company_html.py $P
python3 tools/company_html/check_company_html.py $P
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/tokenomics/import_tokenomics.py --check $P/data/tokenomics_snapshot_v22.0.json --tokenomics "${TOKENOMICS:-/home/claude/tokenomics}"
! grep -qE 'https?://' "${OUT%.xlsx}.html" || { echo "HTML 含外部網址"; exit 1; }
echo "全部核對完成"
