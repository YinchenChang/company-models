# Qualcomm 個股模型 v0.2：敏感度（整本重算：每案改輸入後由 model_qualcomm.py 從頭算全部情境與估值）。
# 用法：python3 qualcomm/sens_qualcomm.py qualcomm/data/sens_v01.json
# 案例的幅度（×0.6、−5pt 等）是測試設定，不是模型參數；單一輸入的低／高一律讀 in.csv 的 low、high 欄。
import json, sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_qualcomm import Model, rating, snapshot, YF, SC

m = Model()
B = m.base
ROWS = {r["name"]: r for r in m.rows}


def scen(keys, f):
    """對三個情境的同一組輸入套用 f。"""
    return {f"{k}_{s}": f(B[f"{k}_{s}"]) for k in keys for s in SC}


def res(ov=None, ex=None):
    O = m.run(ov, ex); V = O["V"]
    return dict(tp=V["tp"].v, dcf=V["dcf_tp"].v, comp=V["comp_adj"].v, eps28=O["S"]["B"]["eps_ng"][2028].v, rate=V["rate"].v, gate=O["gateB"].v)


base = res()
alt = snapshot()[1]
# 案例：(群組名, 側名, 設定說明, ov, ex, 類別)
C = []
def pair(name, lo_txt, hi_txt, lo, hi, kind="營運"):
    C.append((name, "低", lo_txt, lo[0], lo[1], kind)); C.append((name, "高", hi_txt, hi[0], hi[1], kind))
def one(name, txt, ov, ex=None, kind="營運"):
    C.append((name, "單", txt, ov, ex or {}, kind))

pair("資料中心份額（三情境、各年） ×0.6／×1.4", "×0.6", "×1.4", (scen(["dc_s27", "dc_s28", "dc_s29"], lambda v: v * 0.6), {}), (scen(["dc_s27", "dc_s28", "dc_s29"], lambda v: v * 1.4), {}))
pair("資料中心份額 FY2027 ×0.6／×1.4", "×0.6", "×1.4", (scen(["dc_s27"], lambda v: v * 0.6), {}), (scen(["dc_s27"], lambda v: v * 1.4), {}))
pair("資料中心份額 FY2029 起 ×0.6／×1.4", "×0.6", "×1.4", (scen(["dc_s29"], lambda v: v * 0.6), {}), (scen(["dc_s29"], lambda v: v * 1.4), {}))
dk = {y: (alt[f"SIF_DeployGW_AltRatio_{min(y, 2029)}"] if y <= 2029 else 1.0) for y in YF}
dk[2027] = 0.25 * alt["SIF_DeployGW_AltRatio_2026"] + 0.75 * alt["SIF_DeployGW_AltRatio_2027"]
one("產業部署 GW 改用另一側讀數（Wattonomics 換算；FY2027–FY2029 資料中心營收 × 讀數比）", "×AltRatio", {}, {"dc_k": dk}, "量")
pair("資料中心毛利率 −10pt／+10pt", "−10pt", "+10pt", ({**scen(["gdc"], lambda v: v - 0.10), "gdc_27": B["gdc_27"] - 0.10, "gdc_28": B["gdc_28"] - 0.10}, {}),
     ({**scen(["gdc"], lambda v: v + 0.10), "gdc_27": B["gdc_27"] + 0.10, "gdc_28": B["gdc_28"] + 0.10}, {}))
pair("車用年增（三情境、各年） −5pt／+5pt", "−5pt", "+5pt", (scen(["au_g27", "au_g28", "au_g29", "au_glt"], lambda v: v - 0.05), {}), (scen(["au_g27", "au_g28", "au_g29", "au_glt"], lambda v: v + 0.05), {}))
pair("車用 FY2027 年增 −10pt／+10pt", "−10pt", "+10pt", (scen(["au_g27"], lambda v: v - 0.10), {}), (scen(["au_g27"], lambda v: v + 0.10), {}))
pair("IoT 年增（三情境、各年） −4pt／+4pt", "−4pt", "+4pt", (scen(["io_g27", "io_g28", "io_g29", "io_glt"], lambda v: v - 0.04), {}), (scen(["io_g27", "io_g28", "io_g29", "io_glt"], lambda v: v + 0.04), {}))
pair("手機（不含 Apple）年增（三情境、各年） −4pt／+4pt", "−4pt", "+4pt", (scen(["hs_g27", "hs_g28", "hs_g29", "hs_glt"], lambda v: v - 0.04), {}), (scen(["hs_g27", "hs_g28", "hs_g29", "hs_glt"], lambda v: v + 0.04), {}))
pair("手機（不含 Apple） FY2027 年增 −6pt／+6pt", "−6pt", "+6pt", (scen(["hs_g27"], lambda v: v - 0.06), {}), (scen(["hs_g27"], lambda v: v + 0.06), {}))
pair("Apple 晶片營收留存 歸零／加倍", "×0", "×2", (scen(["ap_r27", "ap_r28"], lambda v: 0.0), {}), (scen(["ap_r27", "ap_r28"], lambda v: v * 2), {}))
pair("QCT 毛利率（三情境、各年） −1.5pt／+1.5pt", "−1.5pt", "+1.5pt", (scen(["gq27", "gq28"], lambda v: v - 0.015), {}), (scen(["gq27", "gq28"], lambda v: v + 0.015), {}))
pair("QCT 毛利率 FY2027 −2pt／+2pt", "−2pt", "+2pt", (scen(["gq27"], lambda v: v - 0.02), {}), (scen(["gq27"], lambda v: v + 0.02), {}))
pair("QCT 毛利率 FY2028 起 −2pt／+2pt", "−2pt", "+2pt", (scen(["gq28"], lambda v: v - 0.02), {}), (scen(["gq28"], lambda v: v + 0.02), {}))
pair("IoT FY2027 年增 −6pt／+6pt", "−6pt", "+6pt", (scen(["io_g27"], lambda v: v - 0.06), {}), (scen(["io_g27"], lambda v: v + 0.06), {}))
pair("資料中心份額 FY2028 ×0.6／×1.4", "×0.6", "×1.4", (scen(["dc_s28"], lambda v: v * 0.6), {}), (scen(["dc_s28"], lambda v: v * 1.4), {}))
pair("QTL 授權年增 −2pt／+2pt", "−2pt", "+2pt", (scen(["qtl_g"], lambda v: v - 0.02), {}), (scen(["qtl_g"], lambda v: v + 0.02), {}))
# 單一輸入：低／高讀 in.csv
SINGLE = [("ap_fy26", "營運"), ("mkt_g30", "量"), ("gdc_27", "營運"), ("gdc_28", "營運"), ("opx_g27", "營運"), ("phi", "營運"), ("opx_gmin", "營運"), ("sbc_r", "營運"), ("amort", "營運"),
          ("int_inc", "估值"), ("int_exp", "估值"), ("tax_r", "估值"), ("tax_ng", "營運"), ("bb_pay", "營運"), ("bb_px", "營運"), ("dps_g", "估值"), ("da_r", "營運"), ("cx_r", "營運"), ("nwc_r", "營運")]
NAMES = {"int_inc": "營業外：利息收入", "int_exp": "營業外：利息費用", "tax_r": "有效稅率（GAAP）", "dps_g": "每股股利年增"}
for k, kind in SINGLE:
    r = ROWS[k]; lo, hi = float(r["low"]), float(r["high"])
    nm = NAMES.get(k, r["note_zh"].split("（")[0])
    pair(f"{nm} 低／高（{r['low']}／{r['high']}）", r["low"], r["high"], ({k: lo}, {}), ({k: hi}, {}), kind)
# 估值
pair("折現率（WACC） −1pt／+1pt", "−1pt", "+1pt", ({"wacc_adj": -0.01}, {}), ({"wacc_adj": 0.01}, {}), "估值")
pair("無槓桿 β −0.3／+0.3（重新加槓桿）", "−0.3", "+0.3", ({"beta_adj": -0.3}, {}), ({"beta_adj": 0.3}, {}), "估值")
pair("股權風險溢酬 4%／6%", "4%", "6%", ({"erp": 0.04}, {}), ({"erp": 0.06}, {}), "估值")
one("永續成長率 −1pt", "−1pt", {"g_adj": -0.01}, kind="估值")
one("永續期 RONIC 高於 WACC 5pt", "+5pt", {"ronic_sp": 0.05}, kind="估值")
pair("DCF 權重 30%／70%", "30%", "70%", ({"tp_w_dcf": 0.3}, {}), ({"tp_w_dcf": 0.7}, {}), "估值")
pair("情境權重 全押C／全押A", "C 100%", "A 100%", ({"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}, {}), ({"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}, {}), "估值")
one("同業比較法：同業加回 Arm、AMD（前版五家；相對倍數調整用聯發科、Broadcom、AMD）", "5 家", {}, {"peer_set": ["pe_mtk", "pe_arm", "pe_nxpi", "pe_avgo", "pe_amd"]}, "估值")
one("同業比較法：同業加回 Arm（只去掉 AMD；聯發科、Arm、NXP、Broadcom）", "4 家", {}, {"peer_set": ["pe_mtk", "pe_arm", "pe_nxpi", "pe_avgo"]}, "估值")
one("同業比較法：同業加回 AMD（只去掉 Arm）", "4 家", {}, {"peer_set": ["pe_mtk", "pe_nxpi", "pe_avgo", "pe_amd"]}, "估值")
one("同業比較法：同業再去掉 Broadcom（只剩聯發科、NXP；相對倍數調整只用聯發科）", "2 家", {}, {"peer_set": ["pe_mtk", "pe_nxpi"]}, "估值")
one("同業比較法：目標倍數改用高通自己十年中位數", "自己十年", {}, {"own_mult": "h10_own"}, "估值")
one("同業比較法：目標倍數改用高通現在的倍數", "自己現況", {}, {"own_mult": "pe_own"}, "估值")
one("同業比較法不加歷史倍數調整", "係數 1", {}, {"rm_off": True}, "估值")
one("Amazon 認股權證 25 百萬股全額計入（不用庫藏股法）", "履約價視為 0", {"amzn_k": 0.0}, kind="估值")
one("買回：每年股數淨減 2.5%（前版假設，不看現金夠不夠）", "淨減 2.5%", {}, {"bb_fix": 0.025})
one("買回：股數持平（買回只抵銷股票薪酬）", "淨減 0%", {}, {"bb_fix": 0.0})
_mk27 = m.run()["mk"][2027].v
one("公司說法：FY2027 資料中心營收 50 億美元、IoT 年增 16%（三情境）", "公司目標", {**{f"dc_s27_{s}": max(B["co_dc27"] / _mk27, B[f"dc_s27_{s}"]) for s in SC}, **{f"io_g27_{s}": B["io_g27_A"] for s in SC}})
one("β 改用高通自己的（不用產業 β）", "β_u 1.385", {"beta_u": B["beta_own"]}, kind="估值")
one("淨現金不含非上市權益投資（inv_v＝0）", "0", {"inv_v": 0.0}, kind="估值")

out = []
for name, side, txt, ov, ex, kind in C:
    r = res(ov, ex)
    out.append(dict(group=name, side=side, setting=txt, kind=kind, tp=r["tp"], rel=r["tp"] / base["tp"] - 1, eps28=r["eps28"], eps_rel=r["eps28"] / base["eps28"] - 1,
                    rate=r["rate"], dcf=r["dcf"], comp=r["comp"], gate=r["gate"], ov={k: v for k, v in ov.items()}, ex={k: (v if not isinstance(v, dict) else {str(a): b for a, b in v.items()}) for k, v in ex.items()}))
flip = [o for o in out if o["rate"] != base["rate"]]
J = dict(base=base, cases=out, n=len(out), n_flip=len(flip), flips=[(o["group"], o["side"], o["rate"]) for o in flip],
         note="整本重算：每案只改所列輸入（或特殊設定），由 model_qualcomm.py 從頭重算三情境、DCF、Comparable 與評等。")
json.dump(J, open(sys.argv[1], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("cases", len(out), "flips", len(flip), [(a, b, c) for a, b, c in J["flips"]])
