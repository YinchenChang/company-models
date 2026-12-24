"""價格更新是否完整（評等檢查關卡的第一關）：逐檔列出現價日、現價是否正確、上檔空間是否用同一個現價算、目標價是否跟著重算、沒更新的原因。

只讀、只報告：不改模型、地圖或任何收盤檔。
對照收盤 data/closes_ref.csv 是另外從 Yahoo 重抓的一份（tools/px_closes，GitHub Actions），用來核對地圖上的現價，不是同一份檔自己比自己。
用法：python3 tools/rating_gate/px_audit.py [--site 已發布閱讀頁資料夾] [--out 輸出.csv]
"""
import csv, datetime as dt, os, re, sys

import facts as X

D = os.path.join(X.HERE, "data")
SYM = re.compile(r"Yahoo Finance [^（]*(?:（[^）]*）)?（([^；（）]+)；")
TOL = 0.005      # 現價與對照收盤的容許差：0.5%（Yahoo 事後小幅修正與四捨五入）
NEAR = 5.0       # 距評等邊界幾個百分點內，目標價落後就可能改評等


def symbols():
    hw = {r["ticker"]: (SYM.search(r["source"]) or [None, None])[1] for r in X.rd(os.path.join(X.ROOT, "markets/invest_map/data/prices.csv"))}
    ph = {r["tk"]: r["yahoo"] for r in X.rd(os.path.join(X.ROOT, "physical_ai/map/data/prices.csv"))}
    code = {}
    d = os.path.join(X.ROOT, "software_ai/data/px")
    for p in sorted(os.listdir(d)):
        if p.startswith("closes_"):
            code.update({r["代號"]: r["Yahoo 代號"] for r in X.rd(os.path.join(d, p))})
    sw = {f: code.get(t["code"]) for f, t in X.R.load("software_ai/data/tools/weekly/targets.json")["targets"].items()}
    obs = {(r["map"], r["folder"]): r["yahoo"] for r in X.rd(os.path.join(X.ROOT, "markets/prices/observe_list.csv"))}
    alt = {("software_ai/sap", "EUR"): "SAP.DE"}      # 地圖以美國 ADR 代號列名，模型現價是法蘭克福歐元價
    return lambda f: alt.get((f["key"], f["ccy"])) or obs.get((f["map"], f["folder"])) or {"AI 算力地圖": hw.get(f["tk"]), "實體 AI 地圖": ph.get(f["tk"]), "AI 軟體地圖": sw.get(f["folder"])}[f["map"]]


def closes():
    c = {}
    for r in X.rd(os.path.join(D, "closes_ref.csv")):
        c.setdefault(r["symbol"], {})[r["date"]] = float(r["close"])
    for r in X.rd(os.path.join(X.ROOT, "markets/prices/closes_latest.csv")):      # 對照檔還沒更新到的日期，先用每週換價的收盤（不獨立，只夠判斷過期）
        s = c.get(r["symbol"])
        if s and r["date"] > max(s):
            s[r["date"]] = float(r["close"])
    return c


def last_friday(day):
    d = dt.date.fromisoformat(day)
    return (d - dt.timedelta(days=(d.weekday() - 4) % 7)).isoformat()


def edge(u):
    return min(abs(u - b) for b in (0.5, 0.25, -0.25, -0.5)) * 100


def site_box(folder, d):
    p = os.path.join(d, folder + ".html")
    if not os.path.exists(p):
        return None
    m = re.search(r"PXNOW-->.*?收盤 <b>([\d,.]+)</b> [^（]*（([\d-]+)）｜目標價 <b>([\d,.]+)</b>.*?上檔空間 <b>([+−\d.]+)%</b>｜評等 <b[^>]*>([^<]+)<", open(p, encoding="utf-8").read(), re.S)
    n = lambda s: float(s.replace(",", "").replace("−", "-"))
    return (n(m[1]), m[2], n(m[3]), n(m[4]) / 100, m[5]) if m else None


def audit(F, site=None):
    C, S = closes(), symbols()
    asof = max(max(v) for v in C.values())
    fri = last_friday(asof)
    obs = {(r["map"], r["folder"]) for r in X.rd(os.path.join(X.ROOT, "markets/prices/observe_list.csv"))}
    quar = {r["symbol"]: r for r in X.rd(os.path.join(X.ROOT, "markets/prices/quarantine.csv"))}
    skip = {r["folder"] for r in X.rd(os.path.join(X.ROOT, "markets/prices/model_skipped.csv"))}
    buy = set(re.search(r'^ALL="([^"]+)"', open(os.path.join(X.ROOT, "tools/weekly_px/run_buyers.sh"), encoding="utf-8").read(), re.M)[1].split())
    out = []
    for f in F:
        r = dict(key=f["key"], map=f["map"], name=f["name"], tk=f["tk"], ccy=f["ccy"], px=f["px"], px_date=f["px_date"], tp=f["tp"], tp_date=f["model_date"],
                 upside=None, rating=f["rating"], week=None, status="", reason="", latest=None, latest_date=None, up_latest=None, rating_latest=None, site="")
        out.append(r)
        if not f["px"]:
            r["status"], r["reason"] = "不適用", "未上市或沒有目標價"
            continue
        u = r["upside"] = f["tp"] / f["px"] - 1
        sym = S(f)
        c = C.get(sym) or {}
        bad, why = [], []
        if c:
            r["week"] = max(d for d in c if d <= fri)
            r["latest_date"], r["latest"] = max(c.items())
            r["up_latest"] = f["tp"] / r["latest"] - 1
            r["rating_latest"] = X.rating(r["up_latest"])
        frozen = (f["map"], f["folder"]) in obs
        full = os.path.join(X.ROOT, f["key"])
        if not c:
            bad.append("無法核對"); why.append(f"對照收盤沒有 {sym}")
        elif not frozen:
            if f["px_date"] < r["week"]:
                bad.append("現價過期")
                q = quar.get(sym)
                why.append(f"被隔離未放行：{q['reason'].split('，')[0]}，沿用 {q['kept_date']} 舊價" if q else
                           f"換價當時來源還缺 {r['week']} 那一天的收盤，流程沿用前一日而沒有補抓")
            if f["px_date"] in c and abs(f["px"] / c[f["px_date"]] - 1) > TOL:
                bad.append("現價錯誤"); why.append(f"地圖 {f['px']:g}，{f['px_date']} 實際收盤 {c[f['px_date']]:g}")
            hooked = f["map"] == "AI 軟體地圖" or os.path.exists(os.path.join(full, "px_inputs.json")) or f["folder"] in buy
            if (f["model_date"] or "") < max(r["week"], f["px_date"]):      # 地圖現價比模型現價新，也算落後（2026-12-25：Oracle、尼得科原本漏報）
                bad.append("目標價落後")
                why.append("模型換價失敗被隔離" if f["key"] in skip else
                           f"模型沒有接上每週重算，目標價仍用 {f['model_date']} 的股價" if not hooked else
                           f"模型停在 {f['model_date']}，地圖現價已是 {f['px_date']}：查最近一次換價紀錄，多半是重建失敗後沿用舊版")
            elif not hooked:
                bad.append("沒有接上每週重算"); why.append("這次的目標價是新的，但下一次換價不會跟著更新")
        if f["model_px"] and f["model_px_date"] == f["px_date"] and abs(f["model_px"] / f["px"] - 1) > 1e-4:
            bad.append("現價不一致"); why.append(f"模型 {f['model_px']:g}、地圖 {f['px']:g}，同一天")
        if site:
            b = site_box(f["folder"], site)
            if b:
                ok = abs(b[2] / b[0] - 1 - b[3]) < 0.006 and (b[4] in ("收支不足", X.rating(b[2] / b[0] - 1)) or edge(b[3]) < 0.6)
                ref = c.get(b[1])
                r["site"] = f"{b[0]:g}（{b[1]}）{b[3]:+.1%}"
                if not ok:
                    bad.append("網站上檔空間算錯"); why.append(r["site"])
                if ref and abs(b[0] / ref - 1) > TOL + (0.05 / b[0]):
                    bad.append("網站現價錯誤"); why.append(f"網站 {b[0]:g}，{b[1]} 實際 {ref:g}")
        if frozen:
            bad, why = [x for x in bad if x != "目標價落後"], ["觀察名單：依 2026-12-19 決定停止換價"] + why
        r["status"] = "、".join(bad) or ("凍結" if frozen else "正常")
        r["reason"] = "；".join(why)
        if "目標價落後" in bad and edge(u) < NEAR:
            r["reason"] += f"；距評等邊界只有 {edge(u):.1f} 個百分點"
    return out, dict(asof=asof, friday=fri)


def main():
    a = sys.argv
    out, meta = audit(X.all_facts(), a[a.index("--site") + 1] if "--site" in a else None)
    import collections
    print(meta, collections.Counter(r["status"] for r in out))
    for r in out:
        if r["status"] not in ("正常", "凍結", "不適用"):
            print(f"{r['key']:30s} {r['rating']:5s} {r['status']}｜{r['reason']}｜最新 {r['latest_date']} {r['up_latest'] if r['up_latest'] is None else round(r['up_latest'], 3)} {r['rating_latest']}")
    if "--out" in a:
        tw = lambda r: r["map"] == "實體 AI 地圖" and r["ccy"] == "TWD"      # 台股依地圖規格不公開目標價
        with open(a[a.index("--out") + 1], "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, list(out[0]), lineterminator="\n"); w.writeheader()
            w.writerows([{**r, "tp": ""} if tw(r) else r for r in out])


if __name__ == "__main__":
    main()
