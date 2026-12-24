"""Nebius v0.6 敏感度（CoreWeave v5.0 樣板）：一次動一個輸入（In 頁低／高），整本重建＋LibreOffice 重算 → data/sens_v50.json（建置時寫入 Sens 頁）。
用法：python3 nebius/scripts/sens_v50.py [--jobs 2]"""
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
    # v0.6.7：本公司自己的證據（基準不改，Andy 2026-11-15 決定比照 CoreWeave）。微軟合約 174 億美元 ÷ 5 年 ÷ 容量；容量公司未證實
    ("p_long", "第二種讀法：本公司微軟合約 174 億美元 ÷ 5 年，300 MW 當 IT 電力／當設施電力（250 MW）", "11.60／13.92（基準 9.70）", {"p_long": 11.6}, {"p_long": 13.92}),
    ("p_long", "第二種讀法：本公司微軟合約，容量照約 10 萬顆 GB300 換算 205 MW", "—／16.96（基準 9.70）", None, {"p_long": 16.96}),
    ("k_adj", "第二種讀法：對齊公司 2027 年營收指引中值 125 億美元（不是獨立推導）", "—／1.565（基準 1.00）", None, {"k_adj": 1.565}),
    ("he_all", "IF_HoldEcon 四世代同時（Tokenomics 低／高成本）", "Tokenomics 低成本／高成本", {f"he_{g}": RG[f"he_{g}"][0] for g in GEN}, {f"he_{g}": RG[f"he_{g}"][2] for g in GEN}),
    one("k_adj", "定價倍數 k 調整"), one("p_long", "長約價格證據（IREN–Microsoft，Analogy）"), one("od_share", "隨需占計費產能比例"), one("u_bill", "計費比例"),
    one("p_new_ovr", "新增 MW 每 MW 年收入改用公司宣稱 ACV（Interested-party）"), one("k_claim", "定價倍數改以公司說法：全部在役 MW 的長約價改用公司宣稱 ACV（Interested-party）"), one("mw_q3", "2026-09-30 在役 MW 假設"),
    one("rent_mw", "每 MW 年租金"), one("own_share", "自建機房比例"),
    one("sga_r", "營業費用率（研發＋管銷，扣 SBC）"), one("sbc_r", "股票薪酬 ÷ 營收"), one("lam", "成長型資本支出提前比例 λ"),
    one("life_ai", "AI 設備折舊年限（會計；改前 4 年／Tokenomics 6 年）"),
    one("om_h100", "2026-06-30 世代占比：H100（差額由 GB300 吸收）"), one("om_gb200", "2026-06-30 世代占比：GB200（差額由 GB300 吸收）"),
    one("nm27_gb300", "2027 年新增 GB300 占比"), one("nm28_gb300", "2028 年起新增 GB300 占比"),
    one("q4cx_ovr", "Q4 資本支出改用指引隱含值"), one("pp_q4", "Q4 客戶預付流入"),
    one("prepay_cov", "客戶預付覆蓋比（FY2027 起）"), one("nwc_r", "營運資金增加 ÷ 營收增量"), one("eq_cap", "每年新股上限占市值（原則 62）"),
    one("r_junk", "高息債利率"), one("lev_max", "投資級債上限（借款 ÷ EBITDA）"), one("kd", "稅前債務成本 kd（WACC 與新債利率）"),
    one("tax_lt", "長期現金稅率"), one("nol0", "NOL 可用餘額"), one("rsu_net", "未歸屬 RSU＋選擇權淨股數（高＝選擇權全額）"), ("debt_q3", "可轉債以到期累加本金計（附註 12 Principal 合計 16.478；Andy 2026-12-06 只放 Sens）", "16.478／—（基準 14.350）", {"debt_q3": 16.478}, None), one("hold", "非上市權益證券投資（ClickHouse 估值）"),
    one("beta_u", "無槓桿 β（自算產業 β ±0.3）"), one("erp", "股權風險溢酬"), one("wacc_adj", "WACC ±1pt"), one("ronic_adj", "RONIC − WACC"), one("tp_g", "永續成長率 g"),
    one("w_dcf", "DCF 權重"), one("peer_nd_mode", "同業淨負債改用共識年底預估（替代口徑）"), one("mult_adj", "Comparable 倍數 ±20%"),
    ("mwB_27 mwB_28 mwB_29 mwB_30", "融資受限：建置延後一年（情境 B 路徑後移；原則 9）", "B 路徑 900／1,250／1,950／2,650", {"mwB_27": 900, "mwB_28": 1250, "mwB_29": 1950, "mwB_30": 2650}, None),
    one("mw_q2", "2026-06-30 在役 MW 假設"), one("mw_ye26", "2026 年底在役 MW"), one("nm26_gb300", "2026 下半年新增 GB300 占比"), ("v25_h100 v25_gb200", "2025 年新增批次世代占比（H100 與 GB200 合計維持 1）", "H100 45%／75%（GB200 55%／25%）", {"v25_h100": 0.45, "v25_gb200": 0.55}, {"v25_h100": 0.75, "v25_gb200": 0.25}), one("v26_gb300", "2026 年新增 GB300 占比"), one("fac_life", "機房折舊年限"), one("min_cash", "最低現金"), one("eq_disc", "新股發行折價"), one("prepay_yrs", "預付認列年數"),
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
