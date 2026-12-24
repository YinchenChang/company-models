#!/usr/bin/env python3
"""每週換價（software_ai）：產生新一份市場輸入資料檔，個股建置程式經 data/tools/px.py 自動讀最新一份。

寫出（<日期>＝本次各代號價格日的最大值，YYYYMMDD）：
  data/px/closes_<日期>.csv              收盤與匯率（欄位同前一份）
  data/px/peer_fundamentals_<日期>.csv   同業股數與 TTM 營收：沿用前一份（每週換價不更新基本資料）
  data/market_params_<日期>.json         無風險利率：沿用前一份（每週換價只換價格，與 tools/weekly_px 相同；rf 於全批更新時換）
  data/px/weekly_quarantine_<日期>.csv   被隔離的代號（沿用前一份收盤）與原因
  data/relmult_hist/out/peer_ps_<日期>_<公司>.json 等（呼叫 make_peer_ps_batch.py）
並把更早的「每週產生」衍生檔移除（收盤檔保留；清單記在 data/px/weekly_dates.txt）。全批更新人工建立的日期不在清單內，不會被移除。

模式：
  --fetch [--end YYYY-MM-DD]     用 yfinance 抓各代號迄日以前最後一筆日線收盤（GitHub Actions 執行；雲端工作環境連不到 Yahoo）
  --synthetic 係數 --date YYYYMMDD   試跑用：前一份收盤 × 係數（來源欄標明是合成價，不得提交到 main）
隔離規則（與 tools/weekly_px/screen.py 相同）：單週變動超過 ±40% 且未在 data/px/px_move_ok.csv（代號,價格日）放行、抓不到收盤、
或前一份價格日之後有股票分割（股數與每股數字尚未人工調整）→ 該代號沿用前一份收盤與價格日。隔離超過一成 → 結束碼 1（系統性問題，本週停下）。
收盤沒有比前一份新 → 結束碼 3。
"""
import argparse, csv, datetime as dt, glob, json, os, re, shutil, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.dirname(os.path.dirname(HERE))
PXD = os.path.join(DATA, "px")
LIMIT, SYSTEMIC = 0.40, 0.10


def latest_date():
    ds = sorted(m.group(1) for m in (re.search(r"closes_(\d{8})\.csv$", p) for p in glob.glob(os.path.join(PXD, "closes_*.csv"))) if m)
    return ds[-1]


def read(p):
    return list(csv.DictReader(open(p, encoding="utf-8-sig")))


def fetch(rows, end):
    import time
    import yfinance as yf
    syms = sorted({r["Yahoo 代號"] for r in rows})
    start = (dt.date.fromisoformat(end) - dt.timedelta(days=14)).isoformat()
    end1 = (dt.date.fromisoformat(end) + dt.timedelta(days=1)).isoformat()
    got, splits = {}, {}

    def grab(batch):
        df = yf.download(batch, start=start, end=end1, interval="1d", auto_adjust=False, actions=True, group_by="ticker", threads=False, progress=False)
        for s in batch:
            try:
                sub = df[s] if len(batch) > 1 else df
                if hasattr(sub.columns, "nlevels") and sub.columns.nlevels > 1:
                    sub = sub[s]
                c = sub["Close"].dropna()
                if len(c):
                    got[s] = (c.index[-1].strftime("%Y-%m-%d"), round(float(c.iloc[-1]), 6))
                if "Stock Splits" in sub:
                    for d, v in sub["Stock Splits"].dropna().items():
                        if float(v) != 0:
                            splits.setdefault(s, []).append((d.strftime("%Y-%m-%d"), float(v)))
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
    # 批次下載偶爾漏最後一根日線（2026-12-18 的 SAP 停在前一日）：落後迄日的代號逐檔重抓一次，抓到較新的才換
    late = [s for s in syms if s in got and got[s][0] < end and dt.date.fromisoformat(end).weekday() < 5]
    if len(late) <= 60:
        for s in late:
            try:
                c = yf.Ticker(s).history(start=start, end=end1, interval="1d", auto_adjust=False)["Close"].dropna()
                if len(c) and c.index[-1].strftime("%Y-%m-%d") > got[s][0]:
                    got[s] = (c.index[-1].strftime("%Y-%m-%d"), round(float(c.iloc[-1]), 6))
            except Exception as e:  # noqa: BLE001
                print("ERR 補抓", s, repr(e)[:120])
            time.sleep(1)
    return got, splits


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--fetch", action="store_true"); ap.add_argument("--end")
    ap.add_argument("--synthetic", type=float); ap.add_argument("--date")
    ap.add_argument("--run", default="", help="來源欄註記（例：GitHub Actions run 編號）")
    A = ap.parse_args()
    prev_d = latest_date()
    prev = read(os.path.join(PXD, f"closes_{prev_d}.csv"))
    hdr = list(prev[0].keys())
    okp = os.path.join(PXD, "px_move_ok.csv")
    ok = {(r["代號"], r["價格日"]) for r in read(okp)} if os.path.exists(okp) else set()
    new, quar = [], []
    if A.synthetic:
        if not re.fullmatch(r"\d{8}", A.date or ""):
            sys.exit("--date 需為 YYYYMMDD")
        iso = f"{A.date[:4]}-{A.date[4:6]}-{A.date[6:]}"
        for r in prev:
            n = dict(r); n["收盤價"] = repr(round(float(r["收盤價"]) * A.synthetic, 6)); n["價格日"] = iso
            n["來源"] = f"試跑用合成價（{prev_d} 收盤 × {A.synthetic}），不是市場資料"; new.append(n)
    else:
        end = A.end or (dt.datetime.now(dt.timezone.utc).date() - dt.timedelta(days=1)).isoformat()
        got, splits = fetch(prev, end)
        src = "Yahoo Finance 日線收盤（未還原股利、交易所當地日期；software_ai/data/tools/weekly/new_px_date.py 於 GitHub Actions 執行" + (f"，run {A.run}" if A.run else "") + "）"
        for r in prev:
            n = dict(r); y = r["Yahoo 代號"]; why = None
            if y not in got:
                why = "收盤缺值"
            else:
                d, c = got[y]
                chg = c / float(r["收盤價"]) - 1
                sp = [x for x in splits.get(y, []) if x[0] > r["價格日"]]
                if d < r["價格日"]:
                    why = f"抓到的價格日 {d} 早於前一份 {r['價格日']}"
                elif sp:
                    why = f"前一份價格日後有股票分割 {sp}（股數與每股數字待人工調整）"
                elif abs(chg) > LIMIT and (r["代號"], d) not in ok:
                    why = f"單週變動 {chg:+.1%} 超過 ±{LIMIT:.0%}，待確認（錯價或未標記分割）"
                else:
                    n["收盤價"], n["價格日"], n["來源"] = repr(c), d, src
            if why:
                g = got.get(y, ("", ""))
                quar.append({"代號": r["代號"], "沿用收盤": r["收盤價"], "沿用價格日": r["價格日"], "抓到收盤": g[1], "抓到價格日": g[0], "原因": why})
            new.append(n)
    equity = [r for r in new if not r["代號"].startswith("FX_")]
    new_d = max(r["價格日"] for r in equity).replace("-", "")
    if new_d <= prev_d:
        print(f"收盤沒有比前一份（{prev_d}）新：最大價格日 {new_d}"); sys.exit(3)
    with open(os.path.join(PXD, f"closes_{new_d}.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=hdr, lineterminator="\n"); w.writeheader(); w.writerows(new)
    with open(os.path.join(PXD, f"weekly_quarantine_{new_d}.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["代號", "沿用收盤", "沿用價格日", "抓到收盤", "抓到價格日", "原因"], lineterminator="\n"); w.writeheader(); w.writerows(quar)
    shutil.copyfile(os.path.join(PXD, f"peer_fundamentals_{prev_d}.csv"), os.path.join(PXD, f"peer_fundamentals_{new_d}.csv"))
    shutil.copyfile(os.path.join(DATA, f"market_params_{prev_d}.json"), os.path.join(DATA, f"market_params_{new_d}.json"))
    # 更早的每週衍生檔移除（收盤檔保留）
    wd = os.path.join(PXD, "weekly_dates.txt")
    olds = [x.strip() for x in open(wd, encoding="utf-8")] if os.path.exists(wd) else []
    for d in [x for x in olds if x and x != new_d]:
        for p in glob.glob(os.path.join(DATA, "relmult_hist", "out", f"peer_ps_{d}_*.json")) + [os.path.join(PXD, f"peer_fundamentals_{d}.csv"), os.path.join(DATA, f"market_params_{d}.json")]:
            if os.path.exists(p):
                os.remove(p)
        shutil.rmtree(os.path.join(DATA, "relmult_hist", "peer_ps.d", d), ignore_errors=True)
    open(wd, "w", encoding="utf-8").write(new_d + "\n")
    subprocess.run([sys.executable, os.path.join(DATA, "tools", "make_peer_ps_batch.py"), "--date", new_d], check=True, cwd=os.path.dirname(DATA))
    for q in quar:
        print(f"隔離 {q['代號']}：沿用 {q['沿用價格日']} 收盤 {q['沿用收盤']}（{q['原因']}）")
    share = len(quar) / len(new)
    print(f"新資料日 {new_d}（前一份 {prev_d}）；代號 {len(new)}；隔離 {len(quar)}（{share:.1%}）")
    if share > SYSTEMIC:
        print("隔離超過一成：屬系統性問題，本週停下"); sys.exit(1)


if __name__ == "__main__":
    main()
