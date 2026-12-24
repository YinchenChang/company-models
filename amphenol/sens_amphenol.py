# Amphenol 個股模型 v0.2：敏感度（整本重算：每案改輸入後由 model_amphenol.py 從頭算全部情境與估值）。
# 用法：python3 amphenol/sens_amphenol.py amphenol/data/sens_v01.json
# 案例的幅度（×0.85、−3pt 等）是測試設定，不是模型參數；單一輸入的低／高一律讀 in.csv 的 low、high 欄。
import json, sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_amphenol import Model, rating, YF, SC, MK

m = Model()
B = m.base
ROWS = {r["name"]: r for r in m.rows}


def scen(keys, f):
    return {f"{k}_{s}": f(B[f"{k}_{s}"]) for k in keys for s in SC}


def res(ov=None, ex=None):
    O = m.run(ov, ex); V = O["V"]
    return dict(tp=V["tp"].v, dcf=V["dcf_tp"].v, comp=V["comp_adj"].v, eps28=O["S"]["B"]["eps_adj"][2028].v, rate=V["rate"].v, gate=O["gateB"].v)


base = res()
_SD = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "siliconomics", "data")
alt = json.load(open(os.path.join(_SD, open(os.path.join(_SD, "CURRENT_SNAPSHOT")).read().strip())))["names"]
C = []
def pair(name, lo_txt, hi_txt, lo, hi, kind="營運"):
    C.append((name, "低", lo_txt, lo[0], lo[1], kind)); C.append((name, "高", hi_txt, hi[0], hi[1], kind))
def one(name, txt, ov, ex=None, kind="營運"):
    C.append((name, "單", txt, ov, ex or {}, kind))

CU = ["cush27", "cush28", "cush29"]; CP = ["cpo27", "cpo28", "cpo29"]; OT = ["oth27", "oth28", "oth29"]
HI = lambda k, s: float(ROWS[f"{k}_{s}"]["high"])
def scen_hi(keys, f):
    return {f"{k}_{s}": min(f(B[f"{k}_{s}"]), HI(k, s)) for k in keys for s in SC}
pair("銅互連份額（三情境、各年） ×0.85／×1.15（上限為 in.csv 高值 1.1）", "×0.85", "×1.15", (scen(CU, lambda v: v * 0.85), {}), (scen_hi(CU, lambda v: v * 1.15), {}))
pair("銅轉光額外折減（三情境、各年） 再 ×0.85／取 in.csv 高值（1.1，轉光慢於網通模型）", "×0.85", "高值 1.1", (scen(CP, lambda v: v * 0.85), {}), (scen_hi(CP, lambda v: 9.9), {}))
pair("銅互連份額與轉光折減（三情境、各年） 全取 in.csv 低值／高值", "低值", "高值 1.1", ({f"{k}_{s}": float(ROWS[f"{k}_{s}"]["low"]) for k in CU + CP for s in SC}, {}), (scen_hi(CU + CP, lambda v: 9.9), {}))
pair("其他 AI 內容（電源、光纖、連接器；三情境、各年） ×0.85／×1.15", "×0.85", "×1.15", (scen(OT, lambda v: v * 0.85), {}), (scen(OT, lambda v: v * 1.15), {}))
pair("AI 營收（2027–2032） ×0.8／×1.2", "×0.8", "×1.2", ({}, {"ai_k": {y: 0.8 for y in YF}}), ({}, {"ai_k": {y: 1.2 for y in YF}}), "量")
one("AI 營收 2027 年 ×0.85（訂單延後交貨；2028 年起不變）", "2027 ×0.85", {}, {"ai_k": {y: (0.85 if y == 2027 else 1.0) for y in YF}}, "量")
pair("AI IT 資本支出 CY2027–CY2029 ×0.8／×1.2（Siliconomics 部署量）", "×0.8", "×1.2", ({}, {"cy_k": {y: 0.8 for y in (2027, 2028, 2029)}}), ({}, {"cy_k": {y: 1.2 for y in (2027, 2028, 2029)}}), "量")
cyb = m.run()["cy"]
flat = {y: cyb[2026].v / cyb[y].v for y in range(2027, 2033)}
one("AI IT 資本支出 2027 年起持平在 2026 年（AI 出貨放慢的極端案）", "持平", {}, {"cy_k": flat}, "量")
dk = {y: (alt[f"SIF_DeployGW_AltRatio_{min(y, 2029)}"] / alt["SIF_DeployGW_AltRatio_2026"]) for y in YF}
one("產業部署 GW 改用另一側讀數（Wattonomics 換算；AI 營收 × 讀數比 ÷ 2026 讀數比）", "×AltRatio", {}, {"ai_k": dk}, "量")
for k, lab, d in [("nai", "非 AI IT datacom", 0.03), ("def", "國防", 0.03), ("air", "商用航太", 0.03), ("ind", "工業", 0.03), ("auto", "汽車", 0.03), ("mob", "行動裝置", 0.04), ("comm", "通訊網路", 0.04)]:
    ks = [f"g27_{k}", f"glt_{k}"]
    pair(f"{lab}年增（三情境、各年） −{d * 100:.0f}pt／+{d * 100:.0f}pt", f"−{d * 100:.0f}pt", f"+{d * 100:.0f}pt", (scen(ks, lambda v, d=d: v - d), {}), (scen(ks, lambda v, d=d: v + d), {}))
allk = [f"{p}_{k}" for k in MK for p in ("g27", "glt")]
pair("非 AI 終端市場年增（全部、三情境、各年） −3pt／+3pt", "−3pt", "+3pt", (scen(allk, lambda v: v - 0.03), {}), (scen(allk, lambda v: v + 0.03), {}))
pair("增量營業利益率（三情境） −3pt／+3pt", "−3pt", "+3pt", (scen(["im"], lambda v: v - 0.03), {}), (scen(["im"], lambda v: v + 0.03), {}))
SINGLE = [("ai_sh26", "量"), ("cu_mix26", "營運"), ("mkt_g30", "量"), ("q4_opm", "營運"), ("acq_27", "營運"), ("acq_g", "營運"), ("acqc", "營運"), ("int_exp", "估值"), ("oinc", "估值"),
          ("tax_r", "營運"), ("nci_r", "營運"), ("bb_r", "營運"), ("dps_g", "估值"), ("da_r", "營運"), ("cx_r", "營運"), ("nwc_r", "營運"), ("stub_fcf", "估值"), ("acq_pend", "估值")]
for k, kind in SINGLE:
    r = ROWS[k]; lo, hi = float(r["low"]), float(r["high"])
    nm = r["note_zh"].split("（")[0]
    pair(f"{nm} 低／高（{r['low']}／{r['high']}）", r["low"], r["high"], ({k: lo}, {}), ({k: hi}, {}), kind)
pair("折現率（WACC） −1pt／+1pt", "−1pt", "+1pt", ({"wacc_adj": -0.01}, {}), ({"wacc_adj": 0.01}, {}), "估值")
pair("無槓桿 β −0.3／+0.3（重新加槓桿）", "−0.3", "+0.3", ({"beta_adj": -0.3}, {}), ({"beta_adj": 0.3}, {}), "估值")
pair("股權風險溢酬 4%／6%", "4%", "6%", ({"erp": 0.04}, {}), ({"erp": 0.06}, {}), "估值")
one("永續成長率 −1pt", "−1pt", {"g_adj": -0.01}, kind="估值")
one("永續期 RONIC 高於 WACC 5pt", "+5pt", {"ronic_sp": 0.05}, kind="估值")
one("WACC 用稅率 21%（美國聯邦法定）", "21%", {"tax_w": 0.21}, kind="估值")
pair("DCF 權重 30%／70%", "30%", "70%", ({"tp_w_dcf": 0.3}, {}), ({"tp_w_dcf": 0.7}, {}), "估值")
pair("情境權重 全押C／全押A", "C 100%", "A 100%", ({"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}, {}), ({"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}, {}), "估值")
cr = m.run(); k28 = B["cons_rev28"]
def _ai28(t):   # 2028 年起 AI 營收乘同一倍數，使情境 B 2028 年營收＝共識
    R = cr["S"]["B"]; return 1 + (t - R["rev"][2028].v) / R["ai"][2028].v
one("FY2028 營收照共識（AI 營收 2028 年起乘同一倍數，三情境）", "＝共識", {}, {"ai_k": {y: (1.0 if y == 2027 else _ai28(k28)) for y in YF}}, "量")
one("同業比較法：同業不含 Credo（TE、Corning、嘉澤中位數）", "3 家", {}, {"peer_set": ["pe_tel", "pe_glw", "pe_lotes"]}, "估值")
one("同業比較法：同業不含嘉澤（TE、Corning、Credo 中位數）", "3 家", {}, {"peer_set": ["pe_tel", "pe_glw", "pe_crdo"]}, "估值")
one("同業比較法：只用美股連接器與光纖（TE、Corning）", "2 家", {}, {"peer_set": ["pe_tel", "pe_glw"]}, "估值")
one("同業比較法：改用本公司現價前瞻 P/E（共識）", "本公司", {}, {"peer_set": ["pe_own"]}, "估值")

out = []
for name, side, txt, ov, ex, kind in C:
    r = res(ov, ex)
    out.append(dict(group=name, side=side, setting=txt, kind=kind, tp=r["tp"], rel=r["tp"] / base["tp"] - 1, eps28=r["eps28"], eps_rel=r["eps28"] / base["eps28"] - 1,
                    rate=r["rate"], dcf=r["dcf"], comp=r["comp"], gate=r["gate"], ov={k: v for k, v in ov.items()}, ex={k: (v if not isinstance(v, dict) else {str(a): b for a, b in v.items()}) for k, v in ex.items()}))
flip = [o for o in out if o["rate"] != base["rate"]]
J = dict(base=base, cases=out, n=len(out), n_flip=len(flip), flips=[(o["group"], o["side"], o["rate"]) for o in flip],
         note="整本重算：每案只改所列輸入（或特殊設定），由 model_amphenol.py 從頭重算三情境、DCF、Comparable 與評等。")
json.dump(J, open(sys.argv[1], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("cases", len(out), "flips", len(flip), [(a, b, c) for a, b, c in J["flips"]])
for o in sorted(out, key=lambda o: -abs(o["rel"]))[:20]: print(f"{o['rel']:+.3f} {o['tp']:.2f} {o['rate']} {o['group']} {o['side']}")
