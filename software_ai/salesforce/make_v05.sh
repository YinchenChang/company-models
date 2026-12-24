#!/bin/bash
# Salesforce 個股模型 v0.6（檔名 make_v05.sh 不變，方便每週換價）：影響拆解（整本重算）→ 建置 → 敏感度與反解 → 重算 → 全部核對。需要 python3＋openpyxl、LibreOffice。
#   bash software_ai/salesforce/make_v05.sh            # 沿用已提交的敏感度與反解
#   SENS=1 bash software_ai/salesforce/make_v05.sh     # 改了輸入或公式後重跑敏感度與反解
# 影響拆解（data/impact_v04.json）每次都重跑（約 8 次整本重算），README 頁與資料夾 README.md 的拆解表由它產生；
# build_salesforce.py 的環境變數 G15_STEPS 為分組開關（預設全開＝v0.4；設為空字串＝以 v0.3 的輸入重建，用來確認回復方式）。
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"; cd "$ROOT"
WD="${WD:-$(mktemp -d)}"; mkdir -p "$WD/out" software_ai/salesforce/dist
export LO_PROFILE="${LO_PROFILE:-$WD/lo}"   # LibreOffice 設定檔路徑（多代理同時建置時各用各的）
S=software_ai/salesforce/data/sens_v06_20261224.json; K=software_ai/salesforce/data/kreq_v06.json; IMP=software_ai/salesforce/data/impact_v04.json
OUT=software_ai/salesforce/dist/20261224_Salesforce個股模型_v0.6.xlsx
V03=software_ai/salesforce/dist/_待刪除/20261203_Salesforce個股模型_v0.3.xlsx
# v0.5 起預設不重跑（IMPACT=1 才跑；輸入已改用 Q3 10-Q，不能再重現 v0.3）：影響拆解是 v0.4 建置當時（2026-12-02 市場輸入）的紀錄，沿用已提交的 json
[ "${IMPACT:-0}" = 0 ] || python3 software_ai/salesforce/impact_v04.py "$WD/impact" "$IMP" "$V03"
python3 - "$IMP" <<'PY'
import json, sys
d = json.load(open(sys.argv[1], encoding="utf-8"))
assert d.get("v03_reproduced") is True, "以 v0.3 輸入餵 v0.4 程式未重現 v0.3 數字（回復方式失效）"
print("影響拆解檢查：v0.3 回復重現通過；v0.4 加權目標價 %.4f" % d["rows"][-1]["tp"])
PY
python3 software_ai/salesforce/build_salesforce.py "$WD/raw0.xlsx" --rowmap "$WD/rowmap.json"
if [ "${SENS:-0}" = "1" ]; then
  python3 software_ai/salesforce/sens_salesforce.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$S" "${JOBS:-1}"
  python3 software_ai/salesforce/kreq_salesforce.py "$WD/raw0.xlsx" "$WD/rowmap.json" "$K"
fi
python3 software_ai/salesforce/build_salesforce.py "$WD/raw.xlsx" --rowmap "$WD/rowmap.json" --sens "$S" --kreq "$K"
LC_ALL=C.UTF-8 soffice -env:UserInstallation=file://$LO_PROFILE --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$WD/out" "$WD/raw.xlsx" >/dev/null 2>&1
cp "$WD/out/raw.xlsx" "$OUT"
python3 tools/model_governance/excel_names.py --fix "$OUT"   # G11-8：最後一次重算存檔後修具名範圍
# 每週換價（WEEKLY_PX=1）時略過：影響拆解停在 v0.4 建置當時的市場輸入，換價後成品的數字本來就不會等於它的最後一步
[ "${IMPACT:-0}" = 0 ] || python3 - "$OUT" "$IMP" "$WD/rowmap.json" <<'PY'
import json, sys, openpyxl
out, imp, rm = sys.argv[1:4]
VR = json.load(open(rm, encoding="utf-8"))["VR"]; V = openpyxl.load_workbook(out, data_only=True)["Val"]
d = json.load(open(imp, encoding="utf-8"))["rows"][-1]
for k, kk in (("dcf", "dcf_tp"), ("comp", "comp_tp"), ("tp", "tp"), ("up", "up")):
    assert abs(V.cell(VR[kk], 2).value - d[k]) < 1e-6, (k, V.cell(VR[kk], 2).value, d[k])
print("影響拆解檢查：最後一步與成品 Val 頁一致（DCF／Comparable／加權／上檔）")
PY
python3 software_ai/salesforce/gen_html_json.py "$OUT" "$WD/rowmap.json" software_ai/salesforce/html.json
python3 tools/segment_check/check_segments.py software_ai/salesforce
python3 tools/in_layout/check_in_layout.py "$OUT"
python3 tools/sens_coverage/check_sens_coverage.py "$OUT" --require-keycol
python3 tools/model_governance/check_rating_gate.py "$OUT" --strict
python3 tools/company_html/build_company_html.py software_ai/salesforce
python3 tools/company_html/check_company_html.py software_ai/salesforce
python3 tools/company_html/check_layout_v13.py "${OUT%.xlsx}.html" --xlsx "$OUT"
python3 tools/model_governance/check_governance.py "$OUT" --html "${OUT%.xlsx}.html"
python3 tools/model_governance/excel_names.py --check "$OUT"
