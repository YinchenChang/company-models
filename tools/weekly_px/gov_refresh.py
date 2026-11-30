"""每週換價後更新「治理快照」gov_snapshot.json（目前只有英特爾 intc/ 用）。

這類模型在 Sens 頁末比對「輸入指紋（本檔即時重算）」與「輸入指紋（建置快照）」、加權目標價與快照，不一致就顯示 STALE。
現價屬 In 頁輸入，換價後指紋必然改變；本程式從 LibreOffice 重算後的成品讀出新指紋與加權目標價寫回快照，
之後再建置一次即回到 CURRENT（run.sh 在 cascade 第 1 輪後呼叫，再跑兩輪 cascade）。
用法：python3 tools/weekly_px/gov_refresh.py → 印出更新的資料夾
"""
import glob
import json
import os

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def main():
    for p in sorted(glob.glob(os.path.join(ROOT, "*", "gov_snapshot.json"))):
        f = os.path.basename(os.path.dirname(p))
        xs = glob.glob(os.path.join(ROOT, f, "dist", "*.xlsx"))
        if len(xs) != 1:
            continue
        wb = openpyxl.load_workbook(xs[0], data_only=True)
        se, v = wb["Sens"], wb["Val"]
        fp = next((se.cell(r, 4).value for r in range(1, se.max_row + 1)
                   if str(se.cell(r, 1).value or "").startswith("輸入指紋（本檔即時重算")), None)
        tp = next((v.cell(r, 2).value for r in range(1, v.max_row + 1)
                   if str(v.cell(r, 1).value or "").startswith("目標價（DCF 與 Comparable 加權）")), None)
        if not isinstance(fp, (int, float)) or not isinstance(tp, (int, float)):
            print(f"{f}：讀不到指紋或目標價，未更新"); continue
        old = json.load(open(p, encoding="utf-8"))
        if abs(old.get("fp", 0) - fp) <= 1e-9 * max(1, abs(fp)) and abs(old.get("tp", 0) - tp) < 0.005:
            continue
        json.dump({"fp": fp, "tp": tp}, open(p, "w", encoding="utf-8"))
        print(f"{f}：治理快照更新 fp {old.get('fp')} → {fp}，tp {old.get('tp')} → {tp}")


if __name__ == "__main__":
    main()
