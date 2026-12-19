"""每週換價：AI 算力地圖的收盤價、版號與說明文字（只改這三處，地圖程式邏輯不動）。

用法：python3 tools/weekly_px/update_map.py
  1. markets/invest_map/data/prices.csv：每列依出處欄的 Yahoo 代號換成 markets/prices/closes_latest.csv 的收盤與日期
  2. markets/invest_map/build_xlsx.py：VERSION 小版號 +1、DATE＝今天（台北）
  3. markets/invest_map/build_html.py：LAST_CLOSE、PRICE_NOTE 改為本週收盤日，BUILT 改為今天
  4. markets/invest_map/README.md「版本」節最上方加一列
之後照 README「重建」節跑 extract_models.py → build_xlsx.py → build_html.py。
收盤檔沒有的代號維持原值並印出（不臆造）。收盤日都沒變時不做任何事、結束碼 3。
"""
import csv
import datetime as dt
import io
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
M = os.path.join(ROOT, "markets", "invest_map")
LATEST = os.path.join(ROOT, "markets", "prices", "closes_latest.csv")
SYM = re.compile(r"Yahoo Finance [^（]*(?:（[^）]*）)?（([^；（）]+)；")   # 「日線收盤（SNDK；」或「報價中繼資料最近成交價（…）（ASML.AS；」


def main():
    px = {r["symbol"]: r for r in csv.DictReader(open(LATEST, encoding="utf-8"))}
    p = os.path.join(M, "data", "prices.csv")
    rows = list(csv.DictReader(open(p, encoding="utf-8")))
    fields = list(rows[0].keys())
    changed, missing, dates = 0, [], set()
    # 觀察名單（markets/prices/observe_list.csv；2026-12-19）：停止每週換價，該列收盤維持列入名單時的值
    obs = set()
    op = os.path.join(ROOT, "markets", "prices", "observe_list.csv")
    if os.path.exists(op):
        obs = {r["map_ticker"] for r in csv.DictReader(open(op, encoding="utf-8")) if r["map"] == "AI 算力地圖"}
    for r in rows:
        if r["ticker"] in obs:
            continue
        m = SYM.search(r["source"])
        s = m.group(1) if m else None
        if s not in px:                       # 出處格式不同時：在出處文字裡找收盤檔有的代號
            cand = [x for x in re.findall(r"[（(]([A-Z0-9.=^-]+)；", r["source"]) if x in px]
            s = cand[0] if len(cand) == 1 else s
        if not s or s not in px:
            missing.append(r["ticker"]); continue
        n = px[s]
        dates.add(n["date"])
        if n["date"] == r["date"] and float(n["close"]) == float(r["close"]):
            continue
        r["close"] = n["close"]
        r["date"] = n["date"]
        r["source"] = f"Yahoo Finance 日線收盤（{s}；每週換價，GitHub Actions yfinance，markets/prices/closes_latest.csv）"
        changed += 1
    if not changed:
        print("收盤與上次相同，不更新"); sys.exit(3)
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=fields, lineterminator="\n")
    w.writeheader(); w.writerows(rows)
    open(p, "w", encoding="utf-8").write(buf.getvalue())
    last = max(dates)
    stale = sorted({r["ticker"] + "（" + r["date"] + "）" for r in rows if r["date"] < last and r["ticker"] not in obs})   # 收盤缺值、沿用舊收盤者（觀察名單另註）
    today = (dt.datetime.utcnow() + dt.timedelta(hours=8)).strftime("%Y%m%d")
    # 版號
    bx = os.path.join(M, "build_xlsx.py")
    s = open(bx, encoding="utf-8").read()
    old = re.search(r'^VERSION = "v(\d+)\.(\d+)\.(\d+)"', s, re.M)
    new = f"v{old.group(1)}.{old.group(2)}.{int(old.group(3)) + 1}"
    s = s.replace(old.group(0), f'VERSION = "{new}"', 1)
    s = re.sub(r'^DATE = "\d{8}"', f'DATE = "{today}"', s, count=1, flags=re.M)
    open(bx, "w", encoding="utf-8").write(s)
    # 說明文字
    bh = os.path.join(M, "build_html.py")
    s = open(bh, encoding="utf-8").read()
    s = re.sub(r'^LAST_CLOSE = "[^"]*"', f'LAST_CLOSE = "{last}"', s, count=1, flags=re.M)
    # 頁首「資料建置」日期（Gemini S01-729-02，2026-12-03）
    s = re.sub(r'^BUILT = "[^"]*"', f'BUILT = "{today[:4]}-{today[4:6]}-{today[6:]}"', s, count=1, flags=re.M)
    note = (f"上市公司一律用 {last} 收盤（Yahoo Finance；每週六自動更新，tools/weekly_px）；硬體供應鏈個股模型的現價、同業報價與目標價"
            f"同步以該收盤重算（模型價與收盤同日）；算力買賣方模型的換價接入前，上檔空間仍以最新收盤計（模型目標價 ÷ 最新收盤 − 1）"
            + (f"；例外：{'、'.join(stale)} 當週收盤未取得或待確認（自動隔離），沿用括號內日期的收盤" if stale else "")
            + (f"；觀察名單 {'、'.join(sorted(obs))} 停止每週換價（2026-12-19 起），收盤停在列入名單當週" if obs else ""))
    s = re.sub(r'^PRICE_NOTE = \(.*?\)\n', f'PRICE_NOTE = ("{note}")\n', s, count=1, flags=re.M | re.S)
    open(bh, "w", encoding="utf-8").write(s)
    # README 版本列
    rd = os.path.join(M, "README.md")
    s = open(rd, encoding="utf-8").read()
    line = (f"- {new}（{today[:4]}-{today[4:6]}-{today[6:]}）：**每週換價（自動）**：收盤改 {last}（`markets/prices/closes_latest.csv`，{changed} 檔更新"
            + (f"；收盤檔缺 {', '.join(missing)}，維持原值" if missing else "") + "）；各模型依 `tools/weekly_px/` 以新收盤重算後重抽。"
            "Andy 2026-11-30 常設授權每週自動發布（限價格與近期重點）。\n")
    i = s.index("## 版本")
    j = s.index("\n- ", i) + 1
    s = s[:j] + line + s[j:]
    open(rd, "w", encoding="utf-8").write(s)
    print(f"地圖 {new}：收盤 {last}，更新 {changed} 檔，缺 {len(missing)} 檔 {missing}")


if __name__ == "__main__":
    main()
