# -*- coding: utf-8 -*-
"""由現行成品還原建置底稿（2026-12-18；每週換價接入用）。

原本的底稿 20261028_TeslaTSLA.US_post_3Q26.xlsx 在 repo 外（含個人字樣，不放公開 repo），GitHub Actions 無法重建本模型。
成品已保留原檔全部工作表（且已清除個人字樣），所以把成品裡 build_tesla.py 新增的工作表與具名範圍拿掉、
把 build() 改過的 Non-GAAP 格放回原式，就得到可公開的底稿 data/base_post3Q26.xlsx。
驗收：以此底稿、錨點收盤（2026-11-20）重建，與原成品逐格相同（只差 build_id）。

用法：python3 physical_ai/tesla/make_base.py <成品 xlsx> [輸出，預設 physical_ai/tesla/data/base_post3Q26.xlsx]
"""
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
NEW_SHEETS = ["README", "In", "Hist", "Optimus", "PL", "DCF", "SOTP", "Val", "Sens", "Recon", "對帳", "風險登錄"]
# build() 的 (1)(2)：改版紀錄頁第 14–24 列記載的原式（原檔值）
ORIG = {"CI34": "=AVERAGE(AA34:AD34)", "CI51": "=SUM(AA51:AD51)", "CI52": "=SUM(AA52:AD52)", "CI147": "=AVERAGE(AA147:AD147)",
        "CI149": "=AVERAGE(AA149:AD149)", "CJ78": "=SUM(S78:V78)", "CK78": "=SUM(W78:Z78)", "CL78": "=SUM(AA78:AD78)",
        "CM78": "=SUM(AE78:AH78)", "AN86": 0, "AO86": "=AN86"}


def main():
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "data", "base_post3Q26.xlsx")
    wb = openpyxl.load_workbook(src)
    ch = next(s for s in wb.sheetnames if s.startswith("改版紀錄_v"))
    scrubbed = wb[ch]["A1"].value.split("個人字樣改動儲存格：", 1)[1]   # 原檔清除個人字樣時改過的儲存格（只有位置，不含原文）
    new = set(NEW_SHEETS) | {s for s in wb.sheetnames if s.startswith("改版紀錄_v")}
    for nm in list(wb.defined_names):
        dests = list(wb.defined_names[nm].destinations)
        if not dests or any(sh in new for sh, _ in dests):
            del wb.defined_names[nm]
    for ws in wb.worksheets:
        for nm in list(ws.defined_names):
            del ws.defined_names[nm]
    for s in [s for s in wb.sheetnames if s in new]:
        del wb[s]
    ng = wb["Non-GAAP"]
    for c, v in ORIG.items():
        ng[c] = v
        if c in ("AN86", "AO86"):
            ng[c].comment = None
    wb.active = 0
    wb.save(out)
    open(os.path.join(os.path.dirname(out), "base_post3Q26_scrubbed.txt"), "w", encoding="utf-8").write(scrubbed + "\n")
    print("底稿：", out, wb.sheetnames, "具名範圍", len(wb.defined_names))


if __name__ == "__main__":
    main()
