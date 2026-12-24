#!/usr/bin/env python3
"""公司層的相對倍數與同業現價 P/S（2026-12-24；七家使用：HubSpot、CrowdStrike、Palo Alto、Datadog、Palantir、Cloudflare、Intuit）。

不改共用的 relmult_hist.py、peer_fundamentals_*.csv 與 out/*.json，只在讀取後修正四件事：
1. 同業名單可移除被收購對象或增列直接對手，歷史相對值以同一份名單重算；
2. 同業最近四季營收若晚於共用檔（target_growth_*.json 的 ttm_fix），改用新值；
3. PSG 讀數的成長比兩邊都用「目標日往前四季」年增（同一時點），另附兩邊都用今日往前四季的讀數；
4. 基準、低、高與單讀數都夾在本公司最近 20 季實際相對 P/S 的範圍內。
"""
import csv, glob, importlib.util, json, os, statistics as st

HERE = os.path.dirname(os.path.abspath(__file__)); DATA = os.path.dirname(HERE)
TG = json.load(open(sorted(glob.glob(os.path.join(DATA, "relmult_hist", "target_growth_*.json")))[-1], encoding="utf-8"))


def _rows(p):
    return {r["代號"]: r for r in csv.DictReader(open(p, encoding="utf-8-sig"))}


def load(company, ticker, peers, date):
    s = importlib.util.spec_from_file_location("relmult_hist", os.path.join(HERE, "relmult_hist.py")); RH = importlib.util.module_from_spec(s); s.loader.exec_module(RH)
    RH.write_csv = lambda *a, **k: None                       # 只算、不改共用 CSV
    G = RH.analyse(company, ticker, {"all": list(peers)}, "v2")[0]["groups"]["all"]
    px, fu = _rows(os.path.join(DATA, "px", f"closes_{date}.csv")), _rows(os.path.join(DATA, "px", f"peer_fundamentals_{date}.csv"))
    fixed = []

    def ps(t):
        rev, fx = float(fu[t]["最新 TTM 營收（百萬）"]), TG["ttm_fix"].get(t)
        if fx and fu[t]["TTM 營收季末"][:10] < fx["q"]:
            rev = fx["ttm"]; fixed.append(t)
        return float(px[t]["收盤價"]) * float(fu[t]["股數（百萬）"]) / rev
    own = ps(ticker); P = {t: ps(t) for t in peers}
    lo, hi = G["ps_stats"]["min"], G["ps_stats"]["max"]
    clip = lambda x: min(hi, max(lo, x))
    g, prox = {}, []
    for t in peers:
        if t in TG["growth"]:
            g[t] = TG["growth"][t]["g"]
        else:
            g[t] = list(csv.DictReader(open(os.path.join(DATA, "relmult_hist", t + ".csv"), encoding="utf-8-sig")))[-1]
            g[t] = float(next(v for k, v in g[t].items() if k and "年增" in k)); prox.append(t)
    use = {t: v for t, v in g.items() if v >= 0.02}           # 與共用庫同：年增低於 2% 不進成長中位
    med = st.median(use.values()); og = TG.get("growth_core", {}).get(ticker, TG["growth"][ticker])["g"]   # 同業法只套核心營收的公司，成長比也用核心
    old = dict(base=clip(G["geo_base"]), value=G["growth_ratio"]["value"], company_g=G["growth_ratio"]["company_g"], peer_g=G["growth_ratio"]["peer_median_g"], psg=G["psg_reading"])
    v = og / med; a = G["ps_reading"]; m = G["psg_stats"]
    b = m["median"] * v
    G["today"] = old
    G["growth_ratio"] = {**G["growth_ratio"], "value": v, "basis": "目標日往前四季（兩邊同口徑）", "quarter": "2027-12-31", "company_g": og, "peer_median_g": med, "n_peers": len(use), "peers_used": sorted(use), "proxy": prox}
    G["psg_reading"] = b; G["geo_base"] = clip((a * b) ** 0.5)
    G["base_source"] = "PS 與 PSG 兩讀數幾何平均；成長比兩邊都用目標日往前四季；夾在自身近 20 季範圍（Derived）"
    G["sens"] = {**G["sens"], "low": clip((lo * m["min"] * v) ** 0.5), "high": clip((hi * m["max"] * v) ** 0.5), "ps_only": clip(a), "psg_only": clip(b), "psg_low": m["min"] * v, "psg_high": m["max"] * v}
    G["divergence"] = abs(b / a - 1); G["divergence_gt_30pct"] = G["divergence"] > 0.3
    G["peer_ps"], G["peer_median_ps"], G["own_ps"], G["rel_now"], G["ttm_fixed"] = P, st.median(P.values()), own, own / st.median(P.values()), sorted(set(fixed))
    L = [q for q in G["ps_series"] if q["peer_median"]][-1]; G["db_last_quarter"] = {"q": L["q"], "median": L["peer_median"]}
    G["valid_points"] = G.get("valid_points") or {"ps": G["ps_stats"]["n"], "psg": m["n"]}
    return G


SET = {"intuit": ("INTU", "SAP CRM NOW ADBE WDAY ADSK"), "cloudflare": ("NET", "CRWD PANW FTNT OKTA DDOG S"), "hubspot": ("HUBS", "CRM NOW WDAY ADBE INTU TEAM MNDY DOCU TWLO ZM DDOG"), "crowdstrike": ("CRWD", "PANW FTNT OKTA S CHKP"), "paloalto": ("PANW", "CRWD FTNT OKTA S CHKP"),
       "datadog": ("DDOG", "SNOW NET MDB DT ESTC"), "palantir": ("PLTR", "SNOW DDOG NET MDB NOW BAH LDOS CACI")}


def get(company, date):
    t, p = SET[company]
    return load(company, t, p.split(), date)


if __name__ == "__main__":
    import sys
    for c in SET:
        G = get(c, sys.argv[1]); print(c, "現價同業中位 %.3f 係數 %.3f（今日口徑 %.3f） 範圍 %.2f–%.2f 低高 %.2f–%.2f 成長比 %.2f（今日 %.2f） 現況 %.2f PS %.3f PSG %.3f" % (
            G["peer_median_ps"], G["geo_base"], G["today"]["base"], G["ps_stats"]["min"], G["ps_stats"]["max"], G["sens"]["low"], G["sens"]["high"], G["growth_ratio"]["value"], G["today"]["value"], G["rel_now"], G["ps_reading"], G["psg_reading"]), G["ttm_fixed"], G["growth_ratio"]["proxy"], round(G["growth_ratio"]["peer_median_g"],4))
