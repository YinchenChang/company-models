"""閱讀頁每日收盤（2026-12-21，Andy 同意：每個交易日更新現價、上檔空間、評等；目標價維持每週重算）。

在 GitHub Actions 執行（要連 Yahoo）。輸出 markets/stock_pages/px_daily.csv：folder, map, symbol, base_date, base_close, date, close。
做法：以地圖現值（每週換價後查核過的收盤與日期）為基準，同一來源取「基準日」與「最近一日」兩個收盤，
  新收盤＝地圖收盤 × 最近收盤 ÷ 基準日收盤。這樣不必處理便士／英鎊等單位差異。
不更新、沿用地圖收盤並印出原因（不臆造）：抓不到、沒有基準日收盤、相對基準變動超過 ±40%、基準日後有股票分割、非 Yahoo 來源。
抓不到的超過一成就停下（結束碼 1），不寫檔。三張地圖與模型的收盤檔（closes_*.csv、prices.csv）都不動：那是每週換價的事。
用法：python3 markets/stock_pages/daily_px.py [迄日，預設＝UTC 現在減 22 小時的日期，避免盤中價]
      python3 markets/stock_pages/daily_px.py --symbols   只列代號對照（不連網）
"""
import csv, datetime as dt, glob, json, os, re, sys, time

import refresh_px as R

LIMIT, SYSTEMIC = 0.40, 0.10
SYM = re.compile(r"Yahoo Finance [^（]*(?:（[^）]*）)?（([^；（）]+)；")
rd = lambda p: list(csv.DictReader(open(os.path.join(R.ROOT, p), encoding="utf-8-sig")))


def symbols():
    """{(地圖, 資料夾): Yahoo 代號或 None}；只列有價格框的頁。"""
    hw = {r["ticker"]: (SYM.search(r["source"]) or [None, None])[1] for r in rd("markets/invest_map/data/prices.csv")}
    hwf = {v["mfolder"]: hw.get(v["tk"]) for v in R.load("markets/invest_map/dist/data.json")["valuation"]}
    pp = {r["tk"]: r["yahoo"] if r["source"].startswith("Yahoo") else None for r in rd("physical_ai/map/data/prices.csv")}
    phf = {m["folder"]: pp.get(tk) for tk, m in R.load("physical_ai/map/dist/data.json")["models"].items()}
    code = {}
    for p in sorted(glob.glob(os.path.join(R.ROOT, "software_ai/data/px/closes_*.csv"))):
        for r in csv.DictReader(open(p, encoding="utf-8-sig")):
            code[r["代號"]] = r["Yahoo 代號"]
    swf = {f: code.get(t["code"]) for f, t in R.load("software_ai/data/tools/weekly/targets.json")["targets"].items()}
    maps = {"AI 算力地圖": hwf, "實體 AI 地圖": phf, "AI 軟體地圖": swf}
    obs = {r["folder"] for r in rd("markets/prices/observe_list.csv")}
    Q = R.quotes()
    return {(m["home"], m["folder"]): maps[m["home"]].get(m["folder"]) for m in rd("markets/stock_pages/manifest.csv")
            if m["folder"] in Q[m["home"]] and m["folder"] not in obs}, Q


def decide(base_date, base_close, series, splits):
    """series：[(日期, 收盤)] 由舊到新。回傳 (日期, 收盤, None) 或 (None, None, 原因)。"""
    if not series:
        return None, None, "抓不到"
    at = dict(series).get(base_date)
    if not at:
        return None, None, f"沒有基準日 {base_date} 的收盤"
    d, c = series[-1]
    if any(x > base_date for x in splits):
        return None, None, "基準日後有股票分割，等每週換價處理"
    if abs(c / at - 1) > LIMIT:
        return None, None, f"相對 {base_date} 變動 {c / at - 1:+.1%}，超過 ±{LIMIT:.0%}，待查證"
    return d, base_close * c / at, None


def fetch(syms, start, end):
    import yfinance as yf
    got, sp = {}, {}
    end1 = (dt.date.fromisoformat(end) + dt.timedelta(days=1)).isoformat()

    def grab(batch):
        df = yf.download(batch, start=start, end=end1, interval="1d", auto_adjust=False, actions=True, group_by="ticker", threads=False, progress=False)
        for s in batch:
            try:
                sub = df[s]
                c = sub["Close"].dropna()
                if len(c):
                    got[s] = [(i.strftime("%Y-%m-%d"), float(v)) for i, v in c.items()]
                sp[s] = [i.strftime("%Y-%m-%d") for i, v in sub["Stock Splits"].dropna().items() if float(v)] if "Stock Splits" in sub else []
            except Exception as e:  # noqa: BLE001
                print("ERR", s, repr(e)[:100])
    for i in range(0, len(syms), 25):
        grab(syms[i:i + 25]); time.sleep(2)
    for _ in range(2):
        miss = [s for s in syms if s not in got]
        if miss:
            time.sleep(20); grab(miss)
    return got, sp


def main():
    S, Q = symbols()
    if "--symbols" in sys.argv:
        print(len(S), "頁；無代號：", [k[1] for k, v in S.items() if not v]); return 0
    end = sys.argv[1] if len(sys.argv) > 1 and sys.argv[1] else (dt.datetime.now(dt.timezone.utc) - dt.timedelta(hours=22)).date().isoformat()
    start = (dt.date.fromisoformat(min(Q[h][f][2] for h, f in S)) - dt.timedelta(days=3)).isoformat()
    got, sp = fetch(sorted({v for v in S.values() if v}), start, end)
    out, miss = [], 0
    for (h, f), s in S.items():
        q = Q[h][f]
        d, c, why = decide(q[2], q[1], got.get(s, []), sp.get(s, [])) if s else (None, None, "非 Yahoo 來源")
        if why:
            miss += why == "抓不到"
            print(f"沿用地圖收盤 {f}（{s}）：{why}")
        elif d > q[2]:
            out.append([f, h, s, q[2], q[1], d, round(c, 6)])
    if miss > SYSTEMIC * len(S):
        print(f"抓不到 {miss}／{len(S)} 檔，超過一成：停下，不更新"); return 1
    with open(os.path.join(R.HERE, "px_daily.csv"), "w", encoding="utf-8", newline="") as fo:
        w = csv.writer(fo, lineterminator="\n")
        w.writerow(["folder", "map", "symbol", "base_date", "base_close", "date", "close"]); w.writerows(out)
    print(f"每日收盤：{len(out)}／{len(S)} 檔比地圖新；迄日 {end}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
