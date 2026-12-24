"""CoreWeave v5.0 敏感度：一次動一個輸入（In 頁低／高），整本重建＋LibreOffice 重算 → data/sens_v50.json（建置時寫入 Sens 頁）。
用法：python3 coreweave/scripts/sens_v50.py [--jobs 2]"""
import datetime, json, os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import runner_v50 as RN

JOBS = int(sys.argv[sys.argv.index("--jobs") + 1]) if "--jobs" in sys.argv else 2
RG = RN.in_ranges()
GEN = ("h100", "gb200", "gb300", "vr200")
# (鍵欄, 標籤, 設定說明, 低 ovr, 高 ovr)
def one(k, lab, note=None):
    lo, b, hi = RG[k]
    f = lambda v: None if v is None else {k: v}
    fmt = lambda v: "—" if v is None else (f"{v:.4g}" if isinstance(v, (int, float)) else str(v))
    return (k, lab, note or f"{fmt(lo)}／{fmt(hi)}（基準 {fmt(b)}）", f(lo), f(hi))
CASES = [
    ("he_all", "IF_HoldEcon 四世代同時（Tokenomics 低／高成本）", "Tokenomics 低成本／高成本", {f"he_{g}": RG[f"he_{g}"][0] for g in GEN}, {f"he_{g}": RG[f"he_{g}"][2] for g in GEN}),
    one("k_adj", "定價倍數 k 調整"),
    one("p_own_q4", "每 MW 年收入（公司自己的數據）：第三季實績／第四季指引換算", "9.95／11.85（基準 10.90＝兩者中點；FY2027 起）"),
    ("k_src", "舊法對照：每 MW 年收入借 IREN–Microsoft 合約（v5.0.9 以前的基準）", "0／—", {"k_src": 0}, None),
    ("ret_opt", "舊法對照：設備到期一律換新（不允許停止汰換）", "0／—", {"ret_opt": 0}, None),
    one("p_tier", "分批定價：2027 年底在役量以上的新增產能與 2027、2028 年到期續約改用新長約價（舊約不動；低 15／高＝公司宣稱中點 22.5；兩案都高於基準）"),
    ("p_tier", "分批定價對照：續約不加價（只有新增產能用新長約價）", "15／22.5，ren27_mw＝ren28_mw＝0", {"p_tier": 15, "ren27_mw": 0, "ren28_mw": 0}, {"p_tier": 22.5, "ren27_mw": 0, "ren28_mw": 0}),
    one("p_new_ovr", "J4 上限對照：2026-09-30 後新增 MW 一次全換成公司宣稱中點（Interested-party）"), one("rent_mw", "每 MW 年租金（高＝Q2 實際租賃費用比率，A11）"),
    one("sga_r", "管銷與研發費用率（扣 SBC）"), one("sbc_r", "股票薪酬 ÷ 營收"), one("lam", "成長型資本支出提前比例 λ"),
    one("life_ai", "AI 設備折舊年限（會計，Tokenomics）"),
    ("life_ai", "AI 設備經濟汰換壓力（低於 Tokenomics 區間；Assumed，待 Tokenomics 登錄）", "4 年／—", {"life_ai": 4}, None),
    one("om_h100", "2026-06-30 世代占比：H100（差額由 GB300 吸收）"), one("om_gb200", "2026-06-30 世代占比：GB200（差額由 GB300 吸收）"),
    one("nm27_gb300", "2027 年新增 GB300 占比"), one("nm28_gb300", "2028 年起新增 GB300 占比"),
    one("q4cx_ovr", "J5：Q4 資本支出改用指引隱含值"), one("pp_q4", "Q4 額外客戶預付（公司稱逾 10.5）"),
    one("prepay_cov", "客戶預付覆蓋比"), one("nwc_r", "營運資金增加 ÷ 營收增量（A12）"), one("eq_cap", "每年新股上限占市值（A12、原則 62）"),
    one("r_junk", "高息債利率（A12）"), one("lev_max", "投資級債上限（借款 ÷ EBITDA）"), one("kd", "稅前債務成本 kd（WACC 與新債利率）"),
    one("tax_lt", "長期現金稅率（B3）"), one("rsu_net", "選擇權、RSU、認股權證淨股數（低＝只計 RSU、高＝三項全額）", "0.03／0.057（基準 0.05577，庫藏股法）"),
    one("beta_u", "無槓桿 β（自算產業 β ±0.3）"), one("erp", "股權風險溢酬"), one("wacc_adj", "WACC ±1pt"), one("ronic_adj", "RONIC − WACC"), one("tp_g", "永續成長率 g"),
    one("w_dcf", "DCF 權重（A1）"), one("peer_nd_mode", "同業淨負債改用 MarketScreener 當年度預估（替代口徑）"), one("mult_adj", "Comparable 倍數 ±20%"),
    one("atm_sh", "第四季市價發行股數（平均價 60／40 美元）", "0.0108／0.0163（基準 0.013）"),
    ("p_own_q4", "對照：每 MW 年收入改用今年新增產能平均（增量除以增量，雜訊大）", "—／14.11", None, {"p_own_q4": "=p_inc"}),
    ("eq12_sh eq12_cash atm_sh atm_cash", "對照：不計 12 月增資與第四季市價發行", "0／—", {"eq12_sh": 0, "eq12_cash": 0, "atm_sh": 0, "atm_cash": 0}, None),
    ("pn_eb ir_eb po_eb", "對照：同業共識的年度權重停在 2026-11-13（舊版算法）", "—／舊權重", None, {"pn_eb": "=1.348*1.6/12+6.556*10.4/12", "ir_eb": "=1.395*7.6/12+5.123*4.4/12", "po_eb": "=52.09*6.6/12+74.148*5.4/12"}),
    ("sga_r", "對照：FY2027 調整後 EBITDA 率停在第三季實績 61.6%（以費用率調整）", "—／0.116", None, {"sga_r": 0.116}),
    ("mwB_27 mwB_28 mwB_29 mwB_30", "融資受限：建置延後一年（情境 B 路徑後移；原則 9）", "B 路徑 2,475／3,100／4,000／4,800", {"mwB_27": 2475, "mwB_28": 3100, "mwB_29": 4000, "mwB_30": 4800}, None),
]
runs = [("base", {}, {})]
for i, (k, lab, st, lo, hi) in enumerate(CASES):
    if lo: runs.append((f"{i}lo", lo, {}))
    if hi: runs.append((f"{i}hi", hi, {}))
GRID = [(w, g) for w in (-0.01, 0.0, 0.01) for g in (0.02, 0.03, 0.04)]
for w, g in GRID: runs.append((f"g{w}_{g}", {"wacc_adj": w, "tp_g": g}, {}))
res = RN.run(runs, JOBS)
b = res["base"]
out = {"date": datetime.date.today().isoformat(), "base": {"tp": b["tp"], "fp": b["fp"], "dcf": b["dcf"]}, "cases": [], "grid": []}
out["cases"].append({"key": "rel_mult", "label": "相對倍數係數＝1（原則 47；基準即為 1，未調整）", "setting": "1.00／—", "lo": {k: b[k] for k in ("tp", "dcf", "gate", "rec")}})
for i, (k, lab, st, lo, hi) in enumerate(CASES):
    c = {"key": k, "label": lab, "setting": st}
    for side in ("lo", "hi"):
        x = res.get(f"{i}{side}")
        if x: c[side] = {kk: x[kk] for kk in ("tp", "dcf", "gate", "rec")}
    out["cases"].append(c)
out["grid"] = [[res[f"g{w}_{g}"]["tp"] for g in (0.02, 0.03, 0.04)] for w in (-0.01, 0.0, 0.01)]
json.dump(out, open(os.path.join(RN.HERE, "data", "sens_v50.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("sens done: base", b["tp"], "cases", len(CASES))
