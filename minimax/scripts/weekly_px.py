#!/usr/bin/env python3
"""MiniMax 每週換價（2026-12-24 接入 tools/weekly_px；由 tools/weekly_px/run_buyers.sh 呼叫，也可單獨執行）。

只換三個價格：MiniMax（0100.HK）、同業智譜（2513.HK）與對照用 Anthropic（ANT）的收盤，取 markets/prices/closes_latest.csv。
目標時點與同業法營收（目標時點起算 12 個月）的年度權重由 px.py 依現價日自動算；Anthropic 的股數與淨現金讀本專案模型。其餘輸入不動。
兩檔港股收盤日不同（例如其中一檔被 ±40% 隔離而沿用舊價）就停下，不用不同天的價格算同業倍數。
之後照 build_all.sh 重算情境、敏感度、活頁簿與網頁並核對，覆寫 dist 現行檔。
用法（repo 根目錄）：python3 minimax/scripts/weekly_px.py
"""
import csv
import re
import subprocess
import sys
from pathlib import Path

M = Path(__file__).resolve().parent.parent
SYMS = ("0100.HK", "2513.HK", "ANT")


def main():
    latest = {r["symbol"]: r for r in csv.DictReader(open(M.parent / "markets/prices/closes_latest.csv", encoding="utf-8"))}
    days = {s: latest[s]["date"] for s in SYMS[:2]}   # ANT 是美股，休市日可不同（px.py 容許差 5 天）
    if len(set(days.values())) != 1:
        sys.exit(f"收盤日不同 {days}：有代號被隔離或缺值，查明後在 markets/prices/px_move_ok.csv 放行")
    with open(M / "data/inputs/px.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(["symbol", "date", "close", "source"])
        w.writerows([s, latest[s]["date"], latest[s]["close"], "Yahoo Finance 日線收盤（markets/prices/closes_latest.csv）"] for s in SYMS)
    books = list((M / "dist").glob("*_MiniMax收支模型_v*.xlsx"))
    if len(books) != 1:
        sys.exit(f"dist 應只有一本活頁簿，目前 {len(books)} 本")
    day, ver = re.match(r"(\d{8})_MiniMax收支模型_(v[\d_]+)\.xlsx", books[0].name).groups()
    subprocess.run(["bash", str(M / "scripts/build_all.sh"), day, ver, "dist"], check=True)
    print("minimax weekly_px OK", days["0100.HK"])


if __name__ == "__main__":
    main()
