#!/usr/bin/env python3
"""Adoptonomics 核對程式：python3 check_adoptonomics.py <xlsx>（讀已重算的快取值；CI 不需 LibreOffice）。

檢查：(1) 沒有錯誤值格；(2) 公式格都有快取值（防空轉）；(3) Checks 頁全部 OK；
(4) 由 data/*.csv 與 Tokenomics 快照獨立重算關鍵輸出，與活頁簿相符；(5) 公開檔不含人名與個人情境字樣。
"""
import csv, json, sys
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
xlsx = Path(sys.argv[1]) if len(sys.argv) > 1 else sorted((HERE / "dist").glob("*.xlsx"))[-1]
wf = load_workbook(xlsx)                    # 公式
wv = load_workbook(xlsx, data_only=True)    # 快取值
bad = []


def ok(cond, msg):
    print(("OK  " if cond else "NG  ") + msg)
    if not cond:
        bad.append(msg)


# (1)(2)
err, empty, nform = [], [], 0
for ws in wf:
    for row in ws.iter_rows():
        for c in row:
            v = wv[ws.title][c.coordinate].value
            if isinstance(v, str) and v in ("#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!") or (isinstance(v, str) and v.startswith("Err:")):
                err.append(f"{ws.title}!{c.coordinate}")
            if isinstance(c.value, str) and c.value.startswith("="):
                nform += 1
                if v is None:
                    empty.append(f"{ws.title}!{c.coordinate}")
ok(not err, f"錯誤值格 0（實際 {len(err)}：{err[:5]}）")
ok(not empty and nform > 100, f"公式格 {nform} 個皆有快取值（缺 {len(empty)}：{empty[:5]}）")


def name(n):
    dn = wv.defined_names[n]
    sh, ref = dn.attr_text.split("!")
    return wv[sh.strip("'")][ref.replace("$", "")].value


# (3)
ok(name("CHK_NG") == 0 and name("CHK_Total") >= 20, f"Checks 頁：{name('CHK_Total')} 項，NG {name('CHK_NG')}")

# (4) 獨立重算
def rd(f):
    return list(csv.DictReader(open(HERE / "data" / f, encoding="utf-8")))


B = {r["name"]: float(r["值"]) for r in rd("bridge_inputs.csv")}
I = {r["id"]: r for r in rd("indicators.csv")}
tk = json.load(open(HERE / "data" / "tk_snapshot.json", encoding="utf-8"))["items"]


def close(a, b, what, tol=1e-9):
    ok(isinstance(a, (int, float)) and abs(a - b) <= tol * max(1, abs(b)), f"{what}：活頁簿 {a!r}，獨立重算 {b!r}")


s = float(I["R1_RPS_TS"]["值"]) / 100
V = s * B["BR_Wage"]
close(name("OUT_SavedValue"), V, "節省工時的薪資價值")
close(name("OUT_BreakevenS1"), B["BR_MenloApp"] / V, "打平實現率 S1")
close(name("OUT_BreakevenS2"), B["BR_Menlo"] / V, "打平實現率 S2")
close(name("OUT_BreakevenS3"), B["BR_Menlo"] * B["BR_IndirectK"] / V, "打平實現率 S3")
gt = B["BR_GoogleTok"] / B["BR_GoogleTokPrev"]
close(name("OUT_GapTokVsUsers"), gt / (B["BR_GeminiMAU"] / B["BR_GeminiMAUPrev"]), "token 成長 ÷ 人頭成長")
close(name("OUT_GapTokVsHours"), gt / (float(I["E3_RPS_HRS"]["值"]) / next(float(r["值"]) for r in rd("timeseries.csv") if r["id"] == "E3_RPS_HRS" and r["期間"] == "2025Q4")), "token 成長 ÷ 工時占比成長", 1e-9)
tiers = ["Luna", "Terra", "Sol", "Astra"]
pr = {t: tk[f"IF_PriceRef_{t}"]["values"] / tk["IF_PriceRef_Sol"]["values"] for t in tiers}
paid = sum(tk[f"IF_MixPaid_{t}"]["values"] * pr[t] for t in tiers)
free = sum(tk[f"IF_MixFree_{t}"]["values"] * pr[t] for t in tiers)
fs = tk["IF_FreeShare"]["values"]
close(name("OUT_SolEqPaid"), paid, "Sol 當量係數（付費組合）")
close(name("OUT_SolEqFree"), free, "Sol 當量係數（免費組合）")
close(name("OUT_SolEqMix"), paid * (1 - fs) + free * fs, "Sol 當量係數（加權組合）")
close(name("OUT_TierSpread"), paid / free, "層級校準倍數")
per_hr = [(tk["IF_TaskTokFresh"]["values"][i] + tk["IF_TaskTokCached"]["values"][i] + tk["IF_TaskTokDec"]["values"][i])
          / tk["IF_TaskSucc_Sol"]["values"][i] / tk["IF_TaskLen"]["values"][i] for i in range(5)]
grid = [B["BR_GoogleTok"] * 1000 * k / p / B["BR_KWHours"] for p in per_hr for k in (1, paid, paid * (1 - fs) + free * fs, free)]
lo, hi = min(grid) * B["BR_KWHours"] / B["BR_KWHoursHi"], max(grid) * B["BR_KWHours"] / B["BR_KWHoursLo"]
close(name("OUT_TokMin"), lo, "token 橋試算最低讀數（含工時區間）")
close(name("OUT_TokMax"), hi, "token 橋試算最高讀數（含工時區間）")
close(name("OUT_TokSpread"), hi / lo, "token 橋試算區間寬度")
close(name("OUT_BreakevenK"), V / B["BR_Menlo"], "間接投入倍數打平門檻")
T = rd("timeseries.csv")
tv = lambda i, p: next(float(r["值"]) for r in T if r["id"] == i and r["期間"] == p)
close(name("OUT_CMvsAllLast"), tv("R1_RPS_TS_CM", "2026Q4") / tv("R1_RPS_TS", "2026Q4"), "電腦與數學 ÷ 全體（2026Q4）")
close(name("OUT_MGvsAllLast"), tv("R1_RPS_TS_MG", "2026Q4") / tv("R1_RPS_TS", "2026Q4"), "管理 ÷ 全體（2026Q4）")
ok(tv("R1_RPS_TS", "2026Q4") == float(I["R1_RPS_TS"]["值"]) and tv("E3_RPS_HRS", "2026Q4") == float(I["E3_RPS_HRS"]["值"]), "TS 最新一季與 In 最新值一致")
# (4a) Vendors：由兩家個股模型的來源表獨立重算
VS = {}
for r in rd("vendor_refs.csv"):
    src = {x["id"]: x for x in csv.DictReader(open(HERE.parent.parent / r["檔案"], encoding="utf-8-sig"))}
    VS[r["name"]] = float(src[r["來源id"]]["value"])
    close(name(r["name"]), VS[r["name"]], f"Vendors {r['name']}")
_eq = 4 * (VS["VR_ANT_26Q3"] * VS["VR_ANT_ENT"] + VS["VR_OAI_26Q3"] * VS["VR_OAI_ENT"])
_er = VS["VR_ANT_RR"] * VS["VR_ANT_ENT"] + VS["VR_OAI_RR"] * VS["VR_OAI_ENT"]
close(name("OUT_VendorQ"), VS["VR_ANT_26Q3"] + VS["VR_OAI_26Q3"], "兩家合計單季營收")
close(name("OUT_VendorEntQ"), _eq, "兩家企業端年化營收（季）")
close(name("OUT_VendorEntRR"), _er, "兩家企業端年化營收（年化值）")
close(name("OUT_MenloVsVendorQ"), B["BR_MenloLabs"] / _eq, "Menlo ÷ 兩家（季）")
close(name("OUT_MenloVsVendorRR"), B["BR_MenloLabs"] / _er, "Menlo ÷ 兩家（年化值）")
close(name("OUT_AntYoY"), VS["VR_ANT_26Q3"] / VS["VR_ANT_25Q3"], "Anthropic 一年倍數")
close(name("OUT_OaiYoY"), VS["VR_OAI_26Q3"] / ((VS["VR_OAI_FY25"] - B["BR_OaiH1_2025"]) / 2), "OpenAI 一年倍數")
ws = wv["In"]
got = {}
for row in ws.iter_rows(min_row=1, values_only=True):
    if row[0] in I:
        got[row[0]] = row[6]
ok(len(got) == len(I), f"In 頁列數與 indicators.csv 相同（{len(got)}／{len(I)}）")
for iid, exp in (("E4_COPILOT", B["BR_CopilotSeats"] / B["BR_M365Seats"] * 100), ("E5_NOW", B["BR_NowAI"] / B["BR_NowSubs"] * 100),
                 ("E5_CRM", B["BR_CrmAI"] / B["BR_CrmRev"] * 100), ("C10_META", B["BR_MetaAdv"] / B["BR_MetaAds"] * 100),
                 ("C4_PAID", B["BR_GptPaid"] / B["BR_GptWAU"] * 100), ("E5_WDAY", B["BR_WdayAI"] / B["BR_WdayRev"] * 100)):
    close(got[iid], exp, f"In {iid}")

# (4b) Velocity：由 velocity.csv、Wattonomics 快照獨立重算
wd = HERE.parent.parent / "wattonomics" / "data"
wt = json.load(open(wd / (wd / "CURRENT_SNAPSHOT").read_text().strip(), encoding="utf-8"))["names"]
YE = {y: wt[f"WIF_MktGW_YE_{y}"] for y in range(2024, 2029)}
close(name("OUT_SupplyYE2026"), YE[2026] / YE[2025], "2026 供給倍數（年底口徑）")
close(name("OUT_SupplyAvg2026"), wt["WIF_MktGW_Avg_2026"] / wt["WIF_MktGW_Avg_2025"], "2026 供給倍數（年平均口徑）")
PREV = {r["id"]: r["前值"] for r in rd("indicators.csv")}


def ref(spec):
    k, _, rest = spec.partition(":")
    if k == "BR":
        return B[rest]
    if k == "TS":
        i, p = rest.split(":")
        return tv(i, p)
    if k == "NUM":
        return float(rest)
    if k == "BAS":
        i, p = rest.split(":")
        return next(float(b["值"]) for b in rd("ai_rev_basket.csv") if b["id"] == i and b["季末"] == p)
    v = I[rest]["值"] if k == "IN" else PREV[rest]
    return eval(v[1:], {}, dict(B)) if v.startswith("=") else float(v)


# v0.4：同一涵蓋範圍的鏈結指數（2024 年底＝1）；年倍數＝（前一年底＋當年新增毛額）÷ 前一年底
IDX = {2024: 1.0}
for _y in range(2025, 2029):
    IDX[_y] = IDX[_y - 1] * (YE[_y - 1] + wt[f"WIF_MktGW_Add_{_y}"]) / YE[_y - 1]
for _y in range(2026, 2029):
    close((YE[_y - 1] + wt[f"WIF_MktGW_Add_{_y}"]) / YE[_y - 1], YE[_y] / YE[_y - 1], f"{_y} 年沒有新納入存量（同一涵蓋範圍倍數＝年底口徑倍數）", 1e-6)


def gwat(ym):
    y, m = map(int, ym.split("-"))
    if m == 12:
        return IDX[y]
    return IDX[y - 1] * (IDX[y] / IDX[y - 1]) ** (m / 12)


def months(a, b):
    (y1, m1), (y0, m0) = (map(int, a.split("-")), map(int, b.split("-")))
    return (y1 - y0) * 12 + (m1 - m0)


import statistics
gro, mis, cell, kx = [], [], {}, {}
for r in rd("velocity.csv"):
    n = months(r["本期年月"], r["前期年月"])
    ok(n > 0, f"velocity {r['id']}：間隔 {n} 個月")
    x = (ref(r["本期"]) / ref(r["前期"])) ** (12 / n)
    kx[r["id"]] = x
    early = tuple(map(int, r["前期年月"].split("-"))) < (2024, 12)
    q = None if (early or r["計量"] == "占比") else x / (gwat(r["本期年月"]) / gwat(r["前期年月"])) ** (12 / n)
    g = "非" if r["計量"] in ("人數", "企業家數", "工時") else "金" if r["計量"] in ("金額", "席位", "付費訂閱") else None
    if g == "非":
        gro.append(x)
        if q is not None:
            mis.append(q)
    if g and q is not None:
        cell.setdefault((r["端"], g), []).append(q)
close(name("OUT_VelN"), len(mis), "非金額指標（有錯配比）個數")
close(name("OUT_VelAbove"), sum(1 for q in mis if q > 1), "非金額指標錯配比大於 1 的個數")
close(name("OUT_VelMedian"), statistics.median(gro), "非金額指標年化倍數中位數")
close(name("OUT_VelMismMedian"), statistics.median(mis), "非金額指標錯配比中位數")
close(name("OUT_VelNonMoneyMax"), max(mis), "非金額指標錯配比最高值")
close(name("OUT_VelMonet"), 1 / statistics.median(mis), "所需每單位付費倍數（中位數列）")
close(name("OUT_VelMonetLo"), 1 / max(mis), "所需每單位付費倍數（低端）")
close(name("OUT_EntNonMax"), max(cell[("企業", "非")]), "企業 × 非金額：錯配比最高")
close(name("OUT_EntMoneyMin"), min(cell[("企業", "金")]), "企業 × 金額：錯配比最低")
close(name("OUT_EntMoneyN"), len(cell[("企業", "金")]), "企業 × 金額：指標數")
close(name("OUT_ConNonMax"), max(cell[("消費", "非")]), "消費 × 非金額：錯配比最高")
close(name("OUT_ConMoneyMax"), max(cell[("消費", "金")]), "消費 × 金額：錯配比最高")
close(name("OUT_ConMoneyN"), len(cell[("消費", "金")]), "消費 × 金額：指標數")
close(name("OUT_PerFirm"), kx["V_MENLO"] / kx["V_RAMP"], "每家付費企業支出年化倍數")
ok(name("OUT_EntMoneyMinAlt") <= name("OUT_EntMoneyMin") and name("OUT_TokMism") > 0, "敏感度列與 token 列有值")

# (4c) Basket：由 ai_rev_basket.csv 獨立重算
BAS = sorted(rd("ai_rev_basket.csv"), key=lambda b: (b["id"], b["季末"]))
MONEY = {"ARR", "年化營收", "合約值ACV", "新簽約", "季營收"}
byq = {}
for i, b in enumerate(BAS):
    p = BAS[i - 1] if i and BAS[i - 1]["id"] == b["id"] else None
    if not p or b["計量類型"] not in MONEY or p["單位"] != b["單位"] or tuple(map(int, p["季末"].split("-"))) < (2024, 12):
        continue
    if b["同源"] == "是" or b["納入彙總"] != "是":
        continue
    n = months(b["季末"], p["季末"])
    x = (float(b["值"]) / float(p["值"])) ** (12 / n)
    q = x / (gwat(b["季末"]) / gwat(p["季末"])) ** (12 / n)
    y, m = map(int, b["季末"].split("-"))
    byq.setdefault(f"{y}Q{(m + 2) // 3}", []).append(q)
from collections import Counter
dup = [k for k, v in Counter((b["company"], b["季末"]) for b in BAS if b["納入彙總"] == "是" and b["同源"] != "是").items() if v > 1]
ok(not dup, f"Basket：同公司同季納入彙總至多一個序列（重複 {dup[:3]}）")
lq = max(byq)
close(name("OUT_BasketLastQMism"), statistics.median(byq[lq]), f"Basket 最近一季（{lq}）錯配比中位數")
close(name("OUT_BasketLastQN"), len(byq[lq]), "Basket 最近一季序列數")
lat = {}
for b in BAS:
    if b["納入彙總"] == "是" and b["同源"] != "是" and (b["計量類型"] in MONEY | {"營收占比"}) and (b["分母值"] or b["計量類型"] == "營收占比"):
        sh = float(b["值"]) if b["計量類型"] == "營收占比" else float(b["值"]) / float(b["分母值"]) * 100
        if b["company"] not in lat or b["季末"] > lat[b["company"]][0]:
            lat[b["company"]] = (b["季末"], sh)
close(name("OUT_BasketShareMed"), statistics.median(v for _, v in lat.values()), "Basket 最新占比中位數（每家一個）")
close(name("OUT_BasketN"), len(lat), "Basket 有分母的公司數")

html = sorted((HERE / "dist").glob("*.html"))
if html:
    h = html[-1].read_text(encoding="utf-8")
    miss = [b["id"] + " " + b["季末"] for b in BAS if f'{float(b["值"]):g}' not in h]
    ok(not miss, f"展示頁含 Basket 每一列的值（未見 {miss[:3]}）")

# (4d) 替代風險軸：分數與等級照規則
SRK = rd("subst_risk.csv")
for d in SRK:
    sc = int(d["R1"]) + int(d["R2"]) - int(d["R3"])
    lv = "高" if sc >= 2 else ("中" if sc == 1 else "低")
    ok(all(d[k] in ("0", "1") for k in ("R1", "R2", "R3")), f"替代風險 {d['代號']}：R1–R3 只能是 0 或 1")
    ok(d["等級"] == lv and int(d["分數"]) == sc, f"替代風險 {d['代號']}：分數與等級照規則（{sc}、{lv}）")
close(name("OUT_RiskHigh") + name("OUT_RiskMid") + name("OUT_RiskLow"), len(SRK), "替代風險：三級家數合計")
import re
SWA = HERE.parent
for d in SRK:
    for k in ("R1依據", "R2依據", "R3依據"):
        for path in re.findall(r"[A-Za-z0-9_./-]+\.(?:md|csv|xlsx)", d[k]):
            cand = [SWA / path, SWA / d["資料夾"] / path, SWA.parent / path]
            ok(any(c.exists() for c in cand), f"替代風險 {d['代號']} {k}：引用檔案存在（{path}）")

# (4e) Excel 相容：IF 套用在範圍上的公式必須是陣列公式（否則 Excel 只取單格，結果與 LibreOffice 不同）
import re as _re
_wbf = wf
_bad = []
for _ws in _wbf:
    for _row in _ws.iter_rows():
        for _c in _row:
            _v = _c.value
            if isinstance(_v, str) and _v.startswith("=") and _re.search(r"(?<![A-Z])IF\((?:[^()]|\([^()]*\))*\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+", _v):
                _bad.append(f"{_ws.title}!{_c.coordinate}")
ok(not _bad, f"Excel 相容：IF 套用在範圍上的公式皆為陣列公式（違反 {_bad[:5]}）")

# (5) 公開檔字樣
ban = ["Andy", "玉山", "E.SUN"]
hits = []
for ws in wv:
    for row in ws.iter_rows(values_only=True):
        for v in row:
            if isinstance(v, str) and any(b in v for b in ban):
                hits.append(f"{ws.title}：{v[:30]}")
for f in list((HERE / "data").glob("*.csv")) + [HERE / "README.md"] + list((HERE / "dist").glob("*.html")):
    if f.exists() and any(b in f.read_text(encoding="utf-8") for b in ban):
        hits.append(f.name)
ok(not hits, f"公開檔不含人名與個人情境字樣（{hits[:3]}）")

print("全部通過" if not bad else f"未通過 {len(bad)} 項")
sys.exit(1 if bad else 0)
