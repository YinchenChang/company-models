# Oracle 同業倍數：收盤價換成 markets/prices/closes_latest.csv 的最新收盤，寫入 oracle/data/peers_sw_latest.json（固定檔名）。
# build_oracle.py、scripts/sens_v04.py 都讀這一份；建置時檢查 asOf＝現價日，不同就停。每週換價由 scripts/weekly_px.py 呼叫。
# 方法：MSFT 市值法、CRM 分離淨負債（W3-7）、SAP／ADBE／NOW 倍數 × 收盤比（近似）；neocloud（CRWV、NBIS）只調市值、淨負債不變（近似 [Derived]）。
# 未來 12 個月 EBITDA：兩個會計年度的共識（2026-10-07 擷取）依收盤日重新加權（v0.7.0；原本權重停在 2026-10-07，股價卻每週更新）。
# 用法（repo 根目錄）：python3 oracle/px_peers.py
import csv, datetime, json, os, statistics
HERE = os.path.dirname(os.path.abspath(__file__))
D = os.path.join(HERE, "data")
def load(fn):
    return {r["symbol"]: (r["date"], float(r["close"])) for r in csv.DictReader(open(os.path.join(HERE, "..", "markets", "prices", fn), encoding="utf-8"))}
A, L = load("anchor_20261120.csv"), load("closes_latest.csv")
OLD = "2026-11-20"; NEW = L["MSFT"][0]
# 共識 EBITDA（MarketScreener，2026-10-07 擷取；SAP 為歐元，其餘美元，百萬）與第一個年度的結束日。出處：oracle/data/oracle_facts_20261007.json val.peer.*
CONS = {"MSFT": (239322, 295599, "2027-06-30", 253391), "SAP": (12772, 14681, "2026-12-31", 14204), "CRM": (18870, 20366, "2027-01-31", 19867),
        "ADBE": (12722, 13817, "2026-11-30", 13634), "NOW": (6060, 7311, "2026-12-31", 6998)}
def ntm(t, day):
    """收盤日起未來 12 個月的共識 EBITDA。第一年結束後只剩第二年的共識：用第二年值，不外推（偏保守：倍數略高）。"""
    y1, y2, end, _ = CONS[t]
    w = min(1.0, max(0.0, (datetime.date.fromisoformat(end) - datetime.date.fromisoformat(day)).days / 365))
    return w * y1 + (1 - w) * y2
P20 = json.load(open(os.path.join(D, "peers_sw_20261120.json"), encoding="utf-8"))
CRM_EV_1007, CRM_SH_M = 214520.0, 823.0
out = {}
for t in ("MSFT", "SAP", "CRM", "ADBE", "NOW"):
    p = P20["peers"][t]; cur = p["new"]; (da, a), (db, b) = A[t], L[t]; k = b / a
    assert da == OLD and db == NEW, (t, da, db)
    assert abs(a - p["closeNew"]) < 1e-4, (t, a, p["closeNew"])      # 現行報價日收盤與 px1120 檔一致
    if t == "MSFT":
        k1 = p["priceRatio"]; k0 = P20["peers"][t]["closeOld"]
        # 11-20 的 EV、市值：由 px1120 的 11-13 值依價格比推得（同 px1120 做法鏈）
        k13 = json.load(open(os.path.join(D, "peers_sw_20261113.json"), encoding="utf-8"))["peers"]["MSFT"]["priceRatio"]
        EV13 = 3990000.0 + 3930000.0 * (k13 - 1); MC13 = 3930000.0 * k13
        EV20 = EV13 + MC13 * (k1 - 1); MC20 = MC13 * k1
        f = (EV20 + MC20 * (k - 1)) / EV20
        how = f"EV 新＝EV（11-20）＋市值（11-20）×（價格比−1）；EV、市值 11-20 值由 10-07 的 3,990,000、3,930,000 M 依 11-13、11-20 價格比推得（{EV20:,.0f}、{MC20:,.0f}）；EBITDA 不變"
    elif t == "CRM":
        c07 = 224.56   # CRM 2026-10-07 收盤（px1120 同值）
        mc07 = CRM_SH_M * c07; ev_new = CRM_EV_1007 + mc07 * (b / c07 - 1)
        f = p["old1007"] * ev_new / CRM_EV_1007 / cur
        how = f"分離淨負債（W3-7）：EV 新＝EV（10-07）{CRM_EV_1007:,.0f}＋市值（10-07）{mc07:,.0f}（823.0 百萬股 × {c07}）×（{b} ÷ {c07} − 1）＝{ev_new:,.0f}；淨負債 {CRM_EV_1007 - mc07:,.0f} 與 EBITDA 不變；倍數＝10-07 原值 {p['old1007']} × EV 新 ÷ EV 舊"
    else:
        f = k; how = "倍數 × 收盤比——仍為整體縮放（近似）：repo 內沒有市值或淨負債，等於假設淨負債隨股價等比例變動"
    e = CONS[t][3] / ntm(t, NEW)      # 共識權重由 2026-10-07 移到收盤日
    how += f"；再 × {e:.4f}（未來 12 個月 EBITDA 由 {CONS[t][3]:,} 移到 {ntm(t, NEW):,.0f}）"
    out[t] = dict(old=cur, new=round(cur * f * e, 2), newOldWeight=round(cur * f, 2), newScaled=round((cur * k if t != "MSFT" else cur * f) * e, 2), refDate=OLD, closeOld=a, closeNew=b, priceRatio=round(k, 6), method=how,
                  separated=t in ("MSFT", "CRM"), tag="[Derived]" if t in ("MSFT", "CRM") else "[Derived]（近似）", old1007=p["old1007"], old1120=cur)
vals = sorted(v["new"] for v in out.values()); old_vals = sorted(v["old"] for v in out.values())
neo = {}
for t in ("CRWV", "NBIS"):
    q = P20["neocloud"][t]; (da, a), (db, b) = A[t], L[t]
    assert abs(a - q["closeNew"]) < 1e-3, (t, a, q["closeNew"])
    ev20 = q["evNew"]; mc20 = q["mcOld"] * a / q["closeOld"]
    neo[t] = dict(evOld=ev20, evNew=round(ev20 + mc20 * (b / a - 1), 2), mcOld=round(mc20, 2), closeOld=a, closeNew=b)
res = dict(asOf=NEW, priceSource="markets/prices/anchor_20261120.csv → markets/prices/closes_latest.csv（" + NEW + "）", peers=out, neocloud=neo,
           median=round(statistics.median(vals), 2), medianOld=round(statistics.median(old_vals), 2),
           lo=out["CRM"]["new"], hi=out["MSFT"]["new"], loOld=out["CRM"]["old"], hiOld=out["MSFT"]["old"],
           medianScaled=round(statistics.median(v["newScaled"] for v in out.values()), 2), loScaled=out["CRM"]["newScaled"],
           legacyMedianScaled=round(statistics.median([out["CRM"]["newScaled"], out["ADBE"]["newScaled"]]), 2),
           legacyMedian=round(statistics.median([out["CRM"]["new"], out["ADBE"]["new"]]), 2), legacyMedianOld=round(statistics.median([out["CRM"]["old"], out["ADBE"]["old"]]), 2))
json.dump(res, open(os.path.join(D, "peers_sw_latest.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print({t: (v["old"], v["new"]) for t, v in out.items()}, neo, "median", res["medianOld"], "->", res["median"], "lo/hi", res["lo"], res["hi"], "legacy", res["legacyMedianOld"], res["legacyMedian"])
