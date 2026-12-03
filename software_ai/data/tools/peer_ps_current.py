#!/usr/bin/env python3
"""同業現價 P/S 中位數（2026-11-13）。

讀 data/relmult_hist/peer_ps_20261113.csv，依 relmult_hist.py 的 COMPANIES 同業名單，
對 14 家各群組輸出同業中位 P/S 與家數，另列對照資料庫最近一季同業中位數的變動。
輸出：data/relmult_hist/out/peer_ps_20261113.json

用法（在 software_ai/ 下）：python3 tools/peer_ps_current.py
口徑：P/S＝市值÷TTM 營收（Derived）；同業少於 MIN_PEERS(2) 家有值記 N/M；
價格日不是 2026-11-13 者仍納入，但在 JSON 內列 n_stale 與清單；缺口（無價格）不納入。
2026-11-30 起（--date --company）：同代號多列取價格日最新者；同一價格日資料夾內其他公司檔有同代號且價格日較新者，改取該列並在 JSON 記 taken_from_other_file。
"""
import csv, importlib.util, json, os, statistics as st

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))      # software_ai/（本檔在 software_ai/data/tools/）
DATA = os.path.join(ROOT, "data", "relmult_hist")
OUT = os.path.join(DATA, "out")
TARGET = "2026-11-13"
MIN_PEERS = 2
FIRST_BATCH = {"accenture", "fujitsu", "nri", "salesforce", "hubspot", "lycorp", "naver", "applovin", "snowflake",
               "datadog", "palantir", "crowdstrike", "paloalto", "trendmicro"}

spec = importlib.util.spec_from_file_location("relmult_hist", os.path.join(HERE, "relmult_hist.py"))
RH = importlib.util.module_from_spec(spec); spec.loader.exec_module(RH)


def load():
    d = {}
    for r in csv.DictReader(open(os.path.join(DATA, "peer_ps_20261113.csv"), encoding="utf-8-sig")):
        ps = r["P/S"].strip()
        d[r["代號"]] = dict(ps=float(ps) if ps else None, date=r["價格日"], cur=r["幣別"], flag=r["標記"])
    return d


def db_last_median(name):
    """資料庫最近一季（有同業中位數者）的同業中位 P/S，取 out/<公司>.json 各群組 ps_series。"""
    p = os.path.join(OUT, name + ".json")
    if not os.path.exists(p):
        return {}
    J = json.load(open(p, encoding="utf-8"))
    res = {}
    for g, G in J.get("groups", {}).items():
        last = [r for r in G.get("ps_series", []) if r.get("peer_median") is not None]
        if last:
            res[g] = dict(q=last[-1]["q"], median=last[-1]["peer_median"], n_peers=last[-1]["n_peers"])
    return res


def read_latest(path):
    """讀一個同業現價檔；同代號多列時取價格日最新者（同日取後列）。2026-11-30 起。"""
    D = {}
    for r in csv.DictReader(open(path, encoding="utf-8-sig")):
        ps = r["P/S"].strip()
        x = dict(ps=float(ps) if ps else None, date=r["價格日"], cur=r["幣別"], flag=r["標記"])
        t = r["代號"]
        if t not in D or x["date"] >= D[t]["date"]:
            D[t] = x
    return D


def main_company(date, name):
    """第二批起（工作單 G11）：單一公司、指定價格日。
    讀 data/relmult_hist/peer_ps.d/<date>/<name>.csv（欄位同 peer_ps_20261113.csv），
    寫 out/peer_ps_<date>_<name>.json（結構同 peer_ps_20261113.json，只含這一家）。一家一檔，平行建置互不覆寫。"""
    target = f"{date[:4]}-{date[4:6]}-{date[6:]}"
    src = os.path.join(DATA, "peer_ps.d", date, name + ".csv")
    D = read_latest(src)
    # 2026-11-30：同一價格日資料夾內，同代號在其他公司檔有較新價格日者，取最新（同日以本公司檔為準）；記 from_file
    for p in sorted(os.listdir(os.path.dirname(src))):
        if not p.endswith(".csv") or p == name + ".csv":
            continue
        for t, x in read_latest(os.path.join(os.path.dirname(src), p)).items():
            if t in D and x["ps"] is not None and x["date"] > D[t]["date"]:
                D[t] = dict(x, from_file=p)
    tk, groups = RH.COMPANIES[name]
    # 2026-12-03（每週換價）：基準日取本公司自己的價格日。各市場休市日不同時，同一份收盤檔內各代號的價格日可能差一天；
    # 以本公司價格日為準，只有價格日「早於」基準日的同業才算逾期（較新的不算）。各代號價格日相同時與原做法結果相同。
    if tk in D and D[tk].get("date"):
        target = D[tk]["date"]
    db = db_last_median(name)
    co = dict(ticker=tk, own_ps=D.get(tk, {}).get("ps"), groups={})
    for g, plist in groups.items():
        used = [(t, D[t]) for t in plist if t in D and D[t]["ps"] is not None]
        miss = [t for t in plist if t not in D or D[t]["ps"] is None]
        vals = [x["ps"] for _, x in used]
        stale = [f"{t}({x['date']})" for t, x in used if x["date"] < target]
        m = st.median(vals) if len(vals) >= MIN_PEERS else None
        dbm = db.get(g)
        co["groups"][g] = dict(peer_median_ps=m, n_peers=len(vals), n_listed=len(plist), missing=miss,
                               n_stale=len(stale), stale=stale, peers={t: x["ps"] for t, x in used},
                               **({"taken_from_other_file": {t: f"{x['from_file']}（{x['date']}）" for t, x in used if x.get("from_file")}}
                                  if any(x.get("from_file") for _, x in used) else {}),
                               db_last_quarter=dbm, change_vs_db=(m / dbm["median"] - 1) if (m and dbm) else None,
                               note="N/M（有值同業 < %d）" % MIN_PEERS if m is None else "")
    out = dict(as_of=target, source=f"data/relmult_hist/peer_ps.d/{date}/{name}.csv（Derived）", min_peers=MIN_PEERS,
               companies={name: co})
    dst = os.path.join(OUT, f"peer_ps_{date}_{name}.json")
    json.dump(out, open(dst, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(dst); print(json.dumps(co, ensure_ascii=False, indent=1))


def main():
    import argparse
    ap = argparse.ArgumentParser(); ap.add_argument("--date"); ap.add_argument("--company"); A = ap.parse_args()
    if A.date or A.company:
        if not (A.date and A.company):
            raise SystemExit("--date YYYYMMDD 與 --company <slug> 須同時給")
        return main_company(A.date, A.company)
    D = load()
    os.makedirs(OUT, exist_ok=True)
    out = dict(as_of=TARGET, source="data/relmult_hist/peer_ps_20261113.csv（StockAnalysis，WebFetch；Derived）",
               min_peers=MIN_PEERS, companies={})
    for name, (tk, groups) in RH.COMPANIES.items():
        if not os.path.exists(os.path.join(OUT, name + ".json")) or name not in FIRST_BATCH:
            continue      # 2026-11-13 檔只含第一批 14 家；第二批起用 --date --company
        db = db_last_median(name)
        co = dict(ticker=tk, own_ps=D.get(tk, {}).get("ps"), groups={})
        for g, plist in groups.items():
            used = [(t, D[t]) for t in plist if t in D and D[t]["ps"] is not None]
            miss = [t for t in plist if t not in D or D[t]["ps"] is None]
            vals = [x["ps"] for _, x in used]
            stale = [f"{t}({x['date']})" for t, x in used if x["date"] != TARGET]
            m = st.median(vals) if len(vals) >= MIN_PEERS else None
            dbm = db.get(g)
            chg = (m / dbm["median"] - 1) if (m and dbm) else None
            co["groups"][g] = dict(peer_median_ps=m, n_peers=len(vals), n_listed=len(plist), missing=miss,
                                   n_stale=len(stale), stale=stale,
                                   peers={t: x["ps"] for t, x in used},
                                   db_last_quarter=dbm, change_vs_db=chg,
                                   note="N/M（有值同業 < %d）" % MIN_PEERS if m is None else "")
        out["companies"][name] = co
    json.dump(out, open(os.path.join(OUT, "peer_ps_20261113.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"{'公司':12s}{'群組':10s}{'同業中位P/S':>12s}{'家數':>6s}{'DB季':>12s}{'DB中位':>8s}{'變動':>8s}  缺／非11-13")
    for n, c in out["companies"].items():
        for g, G in c["groups"].items():
            f = lambda x, k=2: "N/M" if x is None else f"{x:.{k}f}"
            d = G["db_last_quarter"]
            print(f"{n:12s}{g:10s}{f(G['peer_median_ps']):>12s}{G['n_peers']:>3d}/{G['n_listed']:<2d}"
                  f"{(d['q'] if d else '—'):>12s}{f(d['median']) if d else '—':>8s}"
                  f"{('%+.1f%%' % (G['change_vs_db']*100)) if G['change_vs_db'] is not None else '—':>8s}  "
                  f"{','.join(G['missing']) or '-'}／{G['n_stale']}")


if __name__ == "__main__":
    main()
