"""每週換價：收盤篩檢與隔離（Andy 2026-11-30：「一檔有問題只隔離那一檔，不擋整週發布」）。

在 fetch_latest.py 之後、建置之前執行。對 closes_latest.csv 每個代號與上週收盤（closes_prev.csv）比：
  - 單週變動超過 ±40%（可能是抓錯價或未標記的分割），且未在 px_move_ok.csv 以「代號,收盤日」放行
  - 收盤缺值（fetch_latest 沿用舊值者，見 closes_latest.missing.txt）
→ 隔離：該代號沿用上週確認過的收盤與日期，寫進 markets/prices/quarantine.csv（代號、沿用值與日期、抓到的值與日期、原因）。
其他代號照常換價、發布。只有系統性問題才整週停下：隔離＋缺值超過全部代號的 10%（結束碼 1）。
被隔離的代號由人工（或下一次對話、或 Gemini G-W02 查證後由 Claude）查明：確認屬實就把「代號,收盤日,收盤」加進 px_move_ok.csv。
  - 放行該日：同一收盤日再抓到時不再隔離。
  - 查證過的收盤（第三欄 close，2026-12-07 起）：比上週沿用值新時，下週改以它為比較基準，
    所以下週抓到新日期的收盤也只和查證值比，不會一直拿舊的沿用值比而永遠解不開。
用法：python3 tools/weekly_px/screen.py
"""
import csv
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
D = os.path.join(ROOT, "markets", "prices")
LIMIT = 0.40
SYSTEMIC = 0.10


def rows(p):
    return list(csv.DictReader(open(p, encoding="utf-8"))) if os.path.exists(p) else []


def main():
    latest = rows(os.path.join(D, "closes_latest.csv"))
    prev = {r["symbol"]: r for r in rows(os.path.join(D, "closes_prev.csv"))}
    ok_rows = rows(os.path.join(D, "px_move_ok.csv"))
    ok = {(r["symbol"], r.get("date", "")) for r in ok_rows}
    verified = {}  # 代號 → 查證過的最新（日期, 收盤），作比較基準
    for r in ok_rows:
        c = (r.get("close") or "").strip()
        if c and float(c) and (r["symbol"] not in verified or r["date"] > verified[r["symbol"]]["date"]):
            verified[r["symbol"]] = dict(date=r["date"], close=c)
    missing = set()
    mp = os.path.join(D, "closes_latest.missing.txt")
    if os.path.exists(mp):
        missing = {x.strip() for x in open(mp, encoding="utf-8") if x.strip()}
    q = []
    for r in latest:
        s = r["symbol"]
        p = prev.get(s)
        v = verified.get(s)
        if v and (not p or v["date"] > p["date"]):
            p = v  # 查證過的收盤比上週沿用值新：改用它當比較基準
        if s in missing:
            q.append(dict(symbol=s, kept_close=r["close"], kept_date=r["date"], fetched_close="", fetched_date="", reason="收盤缺值"))
            continue
        if not p or not float(p["close"]):
            continue
        chg = float(r["close"]) / float(p["close"]) - 1
        if abs(chg) > LIMIT and (s, r["date"]) not in ok:
            q.append(dict(symbol=s, kept_close=p["close"], kept_date=p["date"], fetched_close=r["close"], fetched_date=r["date"],
                          reason=f"單週變動 {chg:+.1%} 超過 ±{LIMIT:.0%}，待確認（錯價或未標記分割）"))
            r["close"], r["date"] = p["close"], p["date"]
    with open(os.path.join(D, "closes_latest.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["symbol", "currency", "date", "close"], lineterminator="\n")
        w.writeheader(); w.writerows(latest)
    with open(os.path.join(D, "quarantine.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["symbol", "kept_close", "kept_date", "fetched_close", "fetched_date", "reason"], lineterminator="\n")
        w.writeheader(); w.writerows(q)
    share = len(q) / max(1, len(latest))
    for x in q:
        print(f"隔離 {x['symbol']}：沿用 {x['kept_date']} 收盤 {x['kept_close']}（抓到 {x['fetched_date']} {x['fetched_close']}；{x['reason']}）")
    print(f"隔離 {len(q)}／{len(latest)} 檔（{share:.1%}）")
    if share > SYSTEMIC:
        print(f"隔離超過 {SYSTEMIC:.0%}：屬系統性問題（收盤抓取大面積失敗），本週停下")
        sys.exit(1)


if __name__ == "__main__":
    main()
