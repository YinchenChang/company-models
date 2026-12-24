"""抓每個代號最近一個交易日的收盤 → markets/prices/closes_latest.csv（在 GitHub Actions 執行；雲端工作環境連不到 Yahoo）。

用法：python3 tools/weekly_px/fetch_latest.py [迄日 YYYY-MM-DD，預設今天]
代號清單＝markets/prices/anchor_20261120.csv（錨點檔，與各模型 px_inputs.json 同一組代號）。
未還原股利的日線收盤（交易所當地日期），取迄日以前最後一筆；抓不到的代號沿用上一份 closes_latest.csv 並列在
closes_latest.missing.txt（不臆造）。錨點日之後有股票分割的代號寫入 splits_since_anchor.csv（hook.py 遇到會停下，需人工處理）。
"""
import csv
import datetime as dt
import os
import sys
import time

import yfinance as yf

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
D = os.path.join(ROOT, "markets", "prices")
ANCHOR_DATE = "2026-11-20"


def main():
    # 預設迄日＝昨天（UTC）：避免手動觸發時抓到亞洲盤中價；排程在週五 22:17 UTC 執行時另傳當天日期
    end = sys.argv[1] if len(sys.argv) > 1 and sys.argv[1] else (dt.datetime.utcnow().date() - dt.timedelta(days=1)).isoformat()
    anchor = list(csv.DictReader(open(os.path.join(D, "anchor_20261120.csv"), encoding="utf-8")))
    prev = {r["symbol"]: r for r in csv.DictReader(open(os.path.join(D, "closes_latest.csv"), encoding="utf-8"))}
    import shutil
    shutil.copyfile(os.path.join(D, "closes_latest.csv"), os.path.join(D, "closes_prev.csv"))   # 上週收盤，供 verify.py 檢查週變幅
    syms = [r["symbol"] for r in anchor]
    cur = {r["symbol"]: r["currency"] for r in anchor}
    start = (dt.date.fromisoformat(end) - dt.timedelta(days=14)).isoformat()
    end1 = (dt.date.fromisoformat(end) + dt.timedelta(days=1)).isoformat()
    split_start = (dt.date.fromisoformat(ANCHOR_DATE) + dt.timedelta(days=1)).isoformat()
    got, splits = {}, []

    def grab(batch):
        df = yf.download(batch, start=min(start, split_start), end=end1, interval="1d", auto_adjust=False, actions=True,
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
                        if float(v) != 0 and d.strftime("%Y-%m-%d") > ANCHOR_DATE:
                            splits.append((s, d.strftime("%Y-%m-%d"), v))
            except Exception as e:  # noqa: BLE001
                print("ERR", s, repr(e)[:120])

    for i in range(0, len(syms), 25):
        grab(syms[i:i + 25]); time.sleep(2)
    for _ in range(2):
        miss = [s for s in syms if s not in got]
        if not miss:
            break
        time.sleep(20)
        for s in miss:
            grab([s]); time.sleep(1)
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
    missing = []
    with open(os.path.join(D, "closes_latest.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["symbol", "currency", "date", "close"])
        for s in syms:
            if s in got:
                w.writerow([s, cur[s], got[s][0], got[s][1]])
            else:
                missing.append(s)
                p = prev.get(s) or next(r for r in anchor if r["symbol"] == s)
                w.writerow([s, cur[s], p["date"], p["close"]])
    open(os.path.join(D, "closes_latest.missing.txt"), "w", encoding="utf-8").write("\n".join(missing) + ("\n" if missing else ""))
    hp = os.path.join(D, "splits_handled.csv")      # 已人工處理（錨點已改分割後）的分割：symbol,date
    handled = {(r["symbol"], r["date"]) for r in csv.DictReader(open(hp, encoding="utf-8"))} if os.path.exists(hp) else set()
    splits = [x for x in splits if (x[0], x[1]) not in handled]
    with open(os.path.join(D, "splits_since_anchor.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["symbol", "date", "ratio"])
        w.writerows(splits)
    print(f"收盤 {len(got)}/{len(syms)}；缺 {missing}；錨點後分割 {splits}")


if __name__ == "__main__":
    main()
