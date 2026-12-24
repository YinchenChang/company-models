# Celestica 個股模型 v0.2：敏感度（整本重算：每案改輸入後由 model_celestica.py 從頭算全部情境與估值）。
# 用法：python3 celestica/sens_celestica.py celestica/data/sens_v01.json
# 案例的幅度（×0.85、−3pt 等）是測試設定，不是模型參數；單一輸入的低／高一律讀 in.csv 的 low、high 欄。
import json, sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_celestica import Model, rating, YF, SC

m = Model()
B = m.base
ROWS = {r["name"]: r for r in m.rows}
LO = lambda k: float(ROWS[k]["low"]); HIv = lambda k: float(ROWS[k]["high"])


def scen(keys, f):
    return {f"{k}_{s}": f(B[f"{k}_{s}"]) for k in keys for s in SC}


def scen_clip(keys, f):
    return {f"{k}_{s}": min(max(f(B[f"{k}_{s}"]), LO(f"{k}_{s}")), HIv(f"{k}_{s}")) for k in keys for s in SC}


def res(ov=None, ex=None):
    O = m.run(ov, ex); V = O["V"]
    return dict(tp=V["tp"].v, dcf=V["dcf_tp"].v, comp=V["comp_adj"].v, eps28=O["S"]["B"]["eps_adj"][2028].v, rate=V["rate"].v, gate=O["gateB"].v)


base = res()
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "siliconomics"))
import reader as SIL  # noqa: E402
alt = SIL.NAMES
C = []
def pair(name, lo_txt, hi_txt, lo, hi, kind="營運"):
    C.append((name, "低", lo_txt, lo[0], lo[1], kind)); C.append((name, "高", hi_txt, hi[0], hi[1], kind))
def one(name, txt, ov, ex=None, kind="營運"):
    C.append((name, "單", txt, ov, ex or {}, kind))

CP = ["cpk27", "cpk28", "cpk29"]; SW = ["swk27", "swk28", "swk29"]; MC = ["mccs27", "mccs28", "mccs29"]
pair("ASIC 系統份額（三情境、各年） ×0.85／×1.15（夾在 in.csv 低／高）", "×0.85", "×1.15", (scen_clip(CP, lambda v: v * 0.85), {}), (scen_clip(CP, lambda v: v * 1.15), {}))
pair("AI 交換器份額（三情境、各年） ×0.85／×1.15（夾在 in.csv 低／高）", "×0.85", "×1.15", (scen_clip(SW, lambda v: v * 0.85), {}), (scen_clip(SW, lambda v: v * 1.15), {}))
pair("ASIC 系統與交換器份額（三情境、各年） 全取 in.csv 低值／高值", "低值", "高值", ({f"{k}_{s}": LO(f"{k}_{s}") for k in CP + SW for s in SC}, {}), ({f"{k}_{s}": HIv(f"{k}_{s}") for k in CP + SW for s in SC}, {}))
one("2028 年起份額不再增加（2028、2029 份額＝2027 年）", "＝2027", {f"{k}{t}_{s}": B[f"{k}27_{s}"] for k in ("cpk", "swk") for t in ("28", "29") for s in SC})
pair("AI 營收（2027–2032） ×0.8／×1.2", "×0.8", "×1.2", ({}, {"ai_k": {y: 0.8 for y in YF}}), ({}, {"ai_k": {y: 1.2 for y in YF}}), "量")
one("AI 營收 2027 年 ×0.9（指引落空一成；2028 年起不變）", "2027 ×0.9", {}, {"ai_k": {y: (0.9 if y == 2027 else 1.0) for y in YF}}, "量")
pair("AI IT 資本支出 CY2027–CY2029 ×0.8／×1.2（交換器市場跟著變）", "×0.8", "×1.2", ({}, {"cy_k": {y: 0.8 for y in (2027, 2028, 2029)}}), ({}, {"cy_k": {y: 1.2 for y in (2027, 2028, 2029)}}), "量")
pair("ASIC 系統市場 CY2027–CY2029 ×0.8／×1.2", "×0.8", "×1.2", ({}, {"as_k": {y: 0.8 for y in (2027, 2028, 2029)}}), ({}, {"as_k": {y: 1.2 for y in (2027, 2028, 2029)}}), "量")
UB = {f"um{t2}_{s}": 1.0 for t2 in ("28", "29") for s in "BC"}
UO = {f"um{t2}_{s}": B[f"um{t2}_B"] for t2 in ("28", "29") for s in "AC"}
one("2028、2029 年產業量三個情境都不打折（顆數係數＝1）", "係數＝1", UB, kind="量")
one("2028、2029 年產業量三個情境都用基準係數（v0.1 口徑：樂觀情境也打折）", "同基準", UO, kind="量")
one("樂觀情境只有 ASIC 市場不打折，交換器市場仍用基準", "只改 ASIC", {}, {"sw_disc_A": True}, "量")
one(f"ASIC 系統市場改用非 NVIDIA 平台的顆數係數（基準 2028 年 {B['asic_uc28']:g}、2029 年 {B['asic_uc29']:g}；保守同比例；交換器市場不變）", f"{B['asic_uc28']:g}／{B['asic_uc29']:g}", {}, {"asic_uc": {2028: B["asic_uc28"], 2029: B["asic_uc29"]}}, "量")
one("樂觀情境的份額與利益率改用基準值（只留產業量不打折）", "A＝B", {f"{k}_A": B[f"{k}_B"] for k in ("cpk27", "cpk28", "cpk29", "swk27", "swk28", "swk29", "mccs27", "mccs28", "mccs29", "mats")})
one("每顆 ASIC 的 IT 資本支出取上游低值（TPU 15、其他 12 千美元；2026 份額重新校準）", "低值", {"it_tpu": 15.0, "it_asic": 12.0}, kind="量")
asb = m.run()["asm"]; cyb = m.run()["cy"]
one("AI 兩個市場 2027 年起持平在 2026 年（極端案）", "持平", {}, {"cy_k": {y: cyb[2026].v / cyb[y].v for y in range(2027, 2033)}, "as_k": {y: asb[2026].v / asb[y].v for y in range(2027, 2033)}}, "量")
# 三層協調 C4 另一側讀數（tools/coord/README.md 固定規格）：情境 B、C 的產業量 CY2027 起 × 另一側讀數比值（只在對帳中年份），情境 A 不縮放，2026 年校準份額不重算。
# 與 Coord 頁兩讀數表（coord_alt.json 整本重建）同一算法，建置時核對兩者相等。
ar = {y: (alt[f"SIF_DeployGW_AltRatio_{y}"] if alt[f"SIF_RecoFlag_{y}"] == 1 else 1.0) for y in (2027, 2028, 2029)}
one("產業部署 GW 改用另一側讀數（情境 B、C 的產業量 CY2027 起 × 另一側讀數比值；三層協調 C4 規格，＝Coord 頁另一側讀數）", "×AltRatio（B、C）", {f"wta_{y % 100}": ar[y] for y in ar}, kind="量")
ak = {y: ar[min(y, 2029)] for y in YF}
one("三個情境（含樂觀）的產業量都乘另一側讀數（情境 A 也縮放；只供對照，不是 C4 規格）", "×AltRatio（A、B、C）", {}, {"cy_k": ak, "as_k": ak}, "量")
pair("CCS 分部利益率（三情境、各年） −0.5pt／+0.5pt", "−0.5pt", "+0.5pt", (scen(MC, lambda v: v - 0.005), {}), (scen(MC, lambda v: v + 0.005), {}))
pair("CCS 分部利益率（三情境、各年） −1pt／+1pt", "−1pt", "+1pt", (scen(MC, lambda v: v - 0.01), {}), (scen(MC, lambda v: v + 0.01), {}))
pair("ATS 分部利益率（三情境） −1pt／+1pt", "−1pt", "+1pt", (scen(["mats"], lambda v: v - 0.01), {}), (scen(["mats"], lambda v: v + 0.01), {}))
for k, lab, d in [("gno", "Networking 非 AI", 0.03), ("gst", "儲存", 0.03), ("g27_ats", "2027 年 ATS", 0.03), ("glt_ats", "2028 年起 ATS", 0.02)]:
    pair(f"{lab}年增（三情境） −{d * 100:.0f}pt／+{d * 100:.0f}pt", f"−{d * 100:.0f}pt", f"+{d * 100:.0f}pt", (scen([k], lambda v, d=d: v - d), {}), (scen([k], lambda v, d=d: v + d), {}))
SINGLE = [("ai_net26", "營運"), ("ai_cs26", "營運"), ("mkt_g30", "量"), ("q4_opm", "營運"), ("q4_rev", "營運"), ("sbc_r", "營運"), ("restr", "營運"), ("nfin", "估值"),
          ("tax_r", "營運"), ("bb_r", "營運"), ("da_r", "營運"), ("cx_27", "營運"), ("cx_r", "營運"), ("nwc_r", "營運"), ("stub_fcf", "估值"), ("kd", "估值")]
for k, kind in SINGLE:
    r = ROWS[k]; lo, hi = float(r["low"]), float(r["high"])
    nm = r["note_zh"].split("（")[0]
    pair(f"{nm} 低／高（{r['low']}／{r['high']}）", r["low"], r["high"], ({k: lo}, {}), ({k: hi}, {}), kind)
pair("折現率（WACC） −1pt／+1pt", "−1pt", "+1pt", ({"wacc_adj": -0.01}, {}), ({"wacc_adj": 0.01}, {}), "估值")
pair("無槓桿 β −0.3／+0.3（重新加槓桿）", "−0.3", "+0.3", ({"beta_adj": -0.3}, {}), ({"beta_adj": 0.3}, {}), "估值")
pair("股權風險溢酬 4%／6%", "4%", "6%", ({"erp": 0.04}, {}), ({"erp": 0.06}, {}), "估值")
one("永續成長率 −1pt", "−1pt", {"g_adj": -0.01}, kind="估值")
one("永續期 RONIC 高於 WACC 5pt", "+5pt", {"ronic_sp": 0.05}, kind="估值")
pair("DCF 權重 30%／70%", "30%", "70%", ({"tp_w_dcf": 0.3}, {}), ({"tp_w_dcf": 0.7}, {}), "估值")
pair("情境權重 全押C／全押A", "C 100%", "A 100%", ({"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}, {}), ({"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}, {}), "估值")
one("同業比較法：只用美股 EMS（Flex、Jabil）", "2 家", {}, {"peer_set": ["pe_flex", "pe_jbl"]}, "估值")
one("同業比較法：只用台灣伺服器代工（鴻海、廣達、緯穎）", "3 家", {}, {"peer_set": ["pe_hh", "pe_qci", "pe_wiw"]}, "估值")
one("同業比較法：不加智邦（v0.1 的 5 家）", "5 家", {}, {"peer_set": ["pe_flex", "pe_jbl", "pe_hh", "pe_qci", "pe_wiw"]}, "估值")
one("情境權重改 30／50／20（智邦、Arista、奇鋐、Dell 用的權重）", "30／50／20", {"tp_wA": 0.3, "tp_wB": 0.5, "tp_wC": 0.2}, kind="估值")
one("現金流折現單獨看（權重 100%）", "DCF 100%", {"tp_w_dcf": 1.0}, kind="估值")
one("同業比較法單獨看（權重 100%；含歷史倍數調整）", "同業 100%", {"tp_w_dcf": 0.0}, kind="估值")
one("同業比較法不加歷史倍數調整（係數 1）", "係數 1", {}, {"rm_off": True}, "估值")
one(f"同業比較法：改用本公司現價前瞻 P/E（{B['pe_own']:.2f} 倍；不調整）", "本公司", {}, {"peer_set": ["pe_own"], "rm_off": True}, "估值")

out = []
for name, side, txt, ov, ex, kind in C:
    r = res(ov, ex)
    out.append(dict(group=name, side=side, setting=txt, kind=kind, tp=r["tp"], rel=r["tp"] / base["tp"] - 1, eps28=r["eps28"], eps_rel=r["eps28"] / base["eps28"] - 1,
                    rate=r["rate"], dcf=r["dcf"], comp=r["comp"], gate=r["gate"], ov={k: v for k, v in ov.items()}, ex={k: (v if not isinstance(v, dict) else {str(a): b for a, b in v.items()}) for k, v in ex.items()}))
flip = [o for o in out if o["rate"] != base["rate"]]
J = dict(base=base, cases=out, n=len(out), n_flip=len(flip), flips=[(o["group"], o["side"], o["rate"]) for o in flip],
         note="整本重算：每案只改所列輸入（或特殊設定），由 model_celestica.py 從頭重算三情境、DCF、Comparable 與評等。")
json.dump(J, open(sys.argv[1], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("cases", len(out), "flips", len(flip), [(a, b, c) for a, b, c in J["flips"]])
for o in sorted(out, key=lambda o: -abs(o["rel"]))[:25]: print(f"{o['rel']:+.3f} {o['tp']:.2f} {o['rate']} {o['group']} {o['side']}")
