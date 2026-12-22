"""實體 AI 地圖每週換價：收盤價、版號與日期（只改這幾處，地圖程式邏輯不動）。

用法：
  python3 tools/physical_px/update_prices.py          換價（讀 tools/physical_px/out/closes.csv）
  python3 tools/physical_px/update_prices.py --prune  重建後只留 dist 現行版活頁簿

換價做的事：
  1. physical_ai/map/data/prices.csv 與 tools/physical_px/peer_prices.csv（模型的同業與子公司，不在地圖上）：每列依 yahoo 欄換成新收盤與日期，出處改寫本次抓取日
  2. physical_ai/map/build_xlsx.py：VERSION 小版號 +1、DATE＝今天（台北）
  3. physical_ai/map/build_html.py：CLOSE_DATE＝本次最新收盤日、BUILT＝今天
不換、沿用原值並列在 out/held.csv 的情況（不臆造）：收盤檔沒有該代號；原收盤日之後有股票分割；
單週（相對原收盤）變動超過 ±50%（疑似資料錯誤，人工確認後再換）；新收盤日早於原收盤日；出處不是 Yahoo 的列（人工更新，不計入門檻）。
沿用超過一成就整份停下（結束碼 2）。
收盤日與價格都沒變時不做任何事、結束碼 3。
個股模型本身不重算：目標價仍是最新一份模型的值，只有收盤（上檔空間的分母）換新；跨圖公司的目標價讀 AI 算力地圖
（其中硬體供應鏈模型每週以新收盤重算）。
"""
import csv
import datetime as dt
import glob
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
MAP = os.path.join(ROOT, "physical_ai", "map")
PRICES = os.path.join(MAP, "data", "prices.csv")
PEERS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "peer_prices.csv")
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
MAX_MOVE = 0.5


def today_tpe():
    return (dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=8)).date()


def prune():
    books = sorted(glob.glob(os.path.join(MAP, "dist", "*_實體AI地圖_資料_*.xlsx")),
                   key=lambda p: [int(x) for x in re.search(r"_v([\d.]+)\.xlsx$", p).group(1).split(".")])
    for p in books[:-1]:
        os.remove(p); print("移除舊版", os.path.basename(p))


def main():
    if "--prune" in sys.argv:
        prune(); return 0
    new = {r["symbol"]: r for r in csv.DictReader(open(os.path.join(OUT, "closes.csv"), encoding="utf-8"))}
    split = {r["symbol"] for r in csv.DictReader(open(os.path.join(OUT, "splits.csv"), encoding="utf-8"))}
    rows = list(csv.DictReader(open(PRICES, encoding="utf-8")))
    fields = list(rows[0].keys())
    peers = list(csv.DictReader(open(PEERS, encoding="utf-8")))   # 模型用的同業與子公司，不在地圖上
    run = today_tpe().isoformat()
    held, changed, manual = [], 0, 0
    # 觀察名單（markets/prices/observe_list.csv；2026-12-19）：停止每週換價，收盤維持列入名單時的值（不計入一成門檻）
    op = os.path.join(ROOT, "markets", "prices", "observe_list.csv")
    obs = {r["map_ticker"] for r in csv.DictReader(open(op, encoding="utf-8")) if r["map"] == "實體 AI 地圖"} if os.path.exists(op) else set()
    for r in rows + peers:
        s = r["yahoo"]
        if r["tk"] in obs:
            held.append((r["tk"], s, "觀察名單，停止每週換價")); manual += 1; continue
        if not r["source"].startswith("Yahoo"):
            held.append((r["tk"], s, "非 Yahoo 來源，人工更新")); manual += 1; continue
        if s not in new:
            held.append((r["tk"], s, "收盤檔沒有")); continue
        if s in split:
            held.append((r["tk"], s, "原收盤日後有股票分割")); continue
        n = new[s]
        if n["date"] < r["date"]:
            held.append((r["tk"], s, f"新收盤日 {n['date']} 早於原收盤日 {r['date']}")); continue
        move = float(n["close"]) / float(r["close"]) - 1
        if abs(move) > MAX_MOVE:
            held.append((r["tk"], s, f"變動 {move:+.1%} 超過 ±{MAX_MOVE:.0%}")); continue
        if n["date"] == r["date"] and float(n["close"]) == float(r["close"]):
            continue
        r["close"], r["date"] = n["close"], n["date"]
        r["source"] = f"Yahoo Finance 日線（https://finance.yahoo.com/quote/{s}/history/；每週換價 tools/physical_px，{run} 抓取）"
        changed += 1
    os.makedirs(OUT, exist_ok=True)
    with open(os.path.join(OUT, "held.csv"), "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f); w.writerow(["tk", "yahoo", "原因"]); w.writerows(held)
    for h in held:
        print("沿用原值", *h)
    if len(held) - manual > (len(rows) + len(peers)) / 10:
        print(f"停止：沿用 {len(held) - manual}／{len(rows) + len(peers)} 檔（不含人工更新），超過一成"); return 2
    if not changed:
        print("收盤沒變"); return 3
    with open(PRICES, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields, lineterminator="\n"); w.writeheader(); w.writerows(rows)
    with open(PEERS, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(peers[0].keys()), lineterminator="\n"); w.writeheader(); w.writerows(peers)
    close_date = max(r["date"] for r in rows)
    ymd = today_tpe().strftime("%Y%m%d")
    p = os.path.join(MAP, "build_xlsx.py"); s = open(p, encoding="utf-8").read()
    v = re.search(r'^VERSION = "v(\d+)\.(\d+)\.(\d+)"', s, re.M)
    ver = f"v{v.group(1)}.{v.group(2)}.{int(v.group(3)) + 1}"
    s = s.replace(v.group(0), f'VERSION = "{ver}"', 1)
    s = re.sub(r'^DATE = "\d{8}"', f'DATE = "{ymd}"', s, count=1, flags=re.M)
    open(p, "w", encoding="utf-8").write(s)
    p = os.path.join(MAP, "build_html.py"); s = open(p, encoding="utf-8").read()
    s = re.sub(r'^BUILT = "[^"]*"', f'BUILT = "{run}"', s, count=1, flags=re.M)
    s = re.sub(r'^CLOSE_DATE = "[^"]*"', f'CLOSE_DATE = "{close_date}"', s, count=1, flags=re.M)
    open(p, "w", encoding="utf-8").write(s)
    print(f"換價 {changed}／{len(rows) + len(peers)} 檔（含模型同業 {len(peers)} 檔）；最新收盤日 {close_date}；版號 {ver}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
