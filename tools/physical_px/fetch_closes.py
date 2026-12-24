"""實體 AI 地圖每週換價：抓 physical_ai/map/data/prices.csv 與 tools/physical_px/peer_prices.csv 每個 Yahoo 代號最近一個交易日的收盤。

在 GitHub Actions 執行（雲端工作環境連不到 Yahoo）。輸出 tools/physical_px/out/closes.csv（symbol,date,close）。
未還原股利的日線收盤，取迄日以前最後一筆；抓不到的代號不寫（update_prices.py 會沿用原值並列出，不臆造）。
另寫 out/splits.csv：各代號原收盤日之後有股票分割者（update_prices.py 遇到會沿用原值並列出，需人工處理）。

用法：python3 tools/physical_px/fetch_closes.py [迄日 YYYY-MM-DD，預設＝UTC 現在減 22 小時的日期（美股收盤約 21:00 UTC，避免盤中價）]
"""
import csv
import datetime as dt
import os
import sys
import time

import yfinance as yf

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
PRICES = os.path.join(ROOT, "physical_ai", "map", "data", "prices.csv")
PEERS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "peer_prices.csv")   # 只在模型裡當同業或子公司的代號
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def main():
    end = sys.argv[1] if len(sys.argv) > 1 and sys.argv[1] else (dt.datetime.now(dt.timezone.utc) - dt.timedelta(hours=22)).date().isoformat()
    rows = list(csv.DictReader(open(PRICES, encoding="utf-8"))) + list(csv.DictReader(open(PEERS, encoding="utf-8")))
    rows = [r for r in rows if r["source"].startswith("Yahoo")]   # 非 Yahoo 來源（例：宇樹）不抓，update_prices 沿用
    syms = sorted({r["yahoo"] for r in rows})
    since_of = {r["yahoo"]: r["date"] for r in rows}            # 各代號原收盤日；之後的分割要列出
    since = min(since_of.values())
    start = min((dt.date.fromisoformat(end) - dt.timedelta(days=14)).isoformat(), since)
    end1 = (dt.date.fromisoformat(end) + dt.timedelta(days=1)).isoformat()
    got, splits = {}, []

    def grab(batch):
        df = yf.download(batch, start=start, end=end1, interval="1d", auto_adjust=False, actions=True,
                         group_by="ticker", threads=False, progress=False)
        for s in batch:
            try:
                sub = df[s] if len(batch) > 1 else df
                if hasattr(sub.columns, "nlevels") and sub.columns.nlevels > 1:
                    sub = sub[s]
                c = sub["Close"].dropna()
                if len(c):
                    got[s] = (c.index[-1].strftime("%Y-%m-%d"), repr(round(float(c.iloc[-1]), 6)))
                if "Stock Splits" in sub:
                    for d, v in sub["Stock Splits"].dropna().items():
                        if float(v) != 0 and d.strftime("%Y-%m-%d") > since_of[s]:
                            splits.append((s, d.strftime("%Y-%m-%d"), v))
            except Exception as e:  # noqa: BLE001
                print("ERR", s, repr(e)[:120])

    for i in range(0, len(syms), 25):
        grab(syms[i:i + 25]); time.sleep(2)
    for _ in range(2):                                         # 抓不到的再試兩次
        miss = [s for s in syms if s not in got]
        if not miss:
            break
        time.sleep(20)
        grab(miss)
    # 批次下載偶爾漏最後一根日線（2026-12-18 的 ASML、ABB、SAP 就是這樣停在前一日）：落後迄日的代號逐檔重抓一次，抓到較新的才換
    late = [s for s in syms if s in got and got[s][0] < end and dt.date.fromisoformat(end).weekday() < 5]
    if len(late) <= 60:      # 多數都落後＝當天休市，不必重抓
        for s in late:
            try:
                c = yf.Ticker(s).history(start=start, end=end1, interval="1d", auto_adjust=False)["Close"].dropna()
                if len(c) and c.index[-1].strftime("%Y-%m-%d") > got[s][0]:
                    print("補最後一日", s, got[s][0], "→", c.index[-1].strftime("%Y-%m-%d"))
                    got[s] = (c.index[-1].strftime("%Y-%m-%d"), repr(round(float(c.iloc[-1]), 6)))
            except Exception as e:  # noqa: BLE001
                print("ERR 補抓", s, repr(e)[:120])
            time.sleep(1)
    os.makedirs(OUT, exist_ok=True)
    with open(os.path.join(OUT, "closes.csv"), "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f); w.writerow(["symbol", "date", "close"])
        for s in syms:
            if s in got:
                w.writerow([s, *got[s]])
    with open(os.path.join(OUT, "splits.csv"), "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f); w.writerow(["symbol", "date", "ratio"]); w.writerows(sorted(set(splits)))
    miss = [s for s in syms if s not in got]
    print(f"收盤：{len(got)}／{len(syms)} 檔；缺 {len(miss)}：{' '.join(miss)}；分割 {len(set(splits))} 筆")


if __name__ == "__main__":
    main()
