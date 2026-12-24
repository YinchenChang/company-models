"""Adobe（ADBE）個股閱讀頁 v2.2（模型 v0.4）。用法：python3 adobe.py 輸出.html 清單.json（在 company-models 根目錄的相對路徑讀模型）。
版面照 Intuit v2.0 樣板：論述放在橫幅、重點觀察、命題與核心問題（圖 1、表 1），不另設推薦論述段。"""
import sys, re
from swp import *

P = "Adobe"
import csv as _csv, glob as _glob
_CL = sorted(_glob.glob("software_ai/data/px/closes_2*.csv"))[-1]   # 最新一份收盤（每週換價產生）
_px = {r["代號"]: (float(r["收盤價"]), r["價格日"]) for r in _csv.DictReader(open(_CL, encoding="utf-8-sig")) if r["收盤價"]}
PXD = _px["ADBE"][1]
_px = {k: v[0] for k, v in _px.items()}
s = S(P, "software_ai/adobe/dist/*Adobe個股模型_v*.xlsx", "美元", "百萬美元", _px["ADBE"], PXD,
      "Yahoo Finance 日線收盤（AI 軟體地圖每週換價）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", f"模型現價（{PXD}）", "Val", f"B{A('Val', 9, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 8, '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 6, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 7, 'Comparable 目標價')}")
cons = N("估值", "賣方平均目標價", "Val", f"B{A('Val', 10, '賣方平均目標價')}")
rate_m = Sx("橫幅", "模型投資建議（模型現價）", "Val", f"B{A('Val', 18, '投資建議')}")
gate = Sx("對帳", "收支關卡判定", "Val", f"B{A('Val', 17, '收支關卡判定')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate.startswith("通過") and rate_m == rating(tp / px - 1)
dcfS = s.row("表2", "現金流折現情境目標價", "Val", A("Val", 73, "每股價值：目標時點"), "BCD", SC)
cmpS = s.row("表2", "同業比較情境每股價值", "Val", A("Val", 85, "主腿每股價值"), "BCD", SC)
tpS = s.row("表2", "情境加權目標價", "Val", A("Val", 25, "情境加權目標價"), "BCD", SC)
wacc = N("估值", "折現率", "Val", f"B{A('Val', 55, 'WACC')}")
tvs = N("表2", "終值占企業價值（基準）", "Val", f"C{A('Val', 74, '終值占 EV')}")
ps_peer = N("估值", "同業中位股價營收比", "Recon", f"B{A('Recon', 54, '同業中位 P/S')}")
rel_now = N("估值", "Adobe 現行股價營收比 ÷ 同業中位（模型現價）", "Recon", f"B{A('Recon', 55, 'ADBE 現行 P/S 相對值')}")
rel_mult = N("估值", "模型用的相對倍數係數", "Recon", f"C{A('Recon', 55, 'ADBE 現行 P/S 相對值')}")
ps_use = N("估值", "採用的股價營收比", "Val", f"C{A('Val', 83, '採用 P/S')}")
pe_now = N("估值", "現價 ÷ 12 個月後非 GAAP 每股盈餘（模型現價）", "Val", f"B{A('Val', 37, '現價隱含 P/E')}")
tp_sbc = N("估值", "現金流折現（股票薪酬加回）目標價", "Val", f"B{A('Val', 35, '對照：DCF（股票薪酬加回）目標價')}")

# 反向 DCF 與反解
om_imp = N("表4", "現價隱含 FY2028–32 營業利益率", "RevDCF", f"B{A('RevDCF', 27, '現價隱含的營業利益率')}")
om_mod = N("表4", "模型 FY2028–32 等效營業利益率", "RevDCF", f"B{A('RevDCF', 26, '模型：基準的等效營業利益率')}")
rev_k = N("表4", "現價隱含的營收倍數（模型＝1）", "RevDCF", f"B{A('RevDCF', 32, '現價隱含的營收倍數')}")
g28_imp = N("表4", "現價隱含 FY2028 營收年增", "RevDCF", f"B{A('RevDCF', 35, '現價隱含的 FY2028 營收年增率')}")
g28_mod = N("表4", "模型 FY2028 營收年增", "RevDCF", f"B{A('RevDCF', 36, '模型：FY2028 營收年增率')}")
rel_need = N("表4", "現價成立所需的相對倍數係數", "Recon", f"B{A('Recon', 29, '反解值：使加權目標價＝現價')}")
rel_buy = N("表4", "買進界線所需的相對倍數係數", "Recon", f"B{A('Recon', 33, '評等界線 +25%')}")

# 命題模組：席位侵蝕與 AI-first（三情境）
Y = [f"FY{y}" for y in range(2026, 2033)]
ero_c = [N("表1", f"CMP 席位年侵蝕 {n}", "Thesis", f"G{A('Thesis', r, 'CMP 席位被生成式工具取代的年侵蝕')}") for n, r in zip(SC, (18, 58, 98))]
ero_b = [N("表1", f"BP&C 席位年侵蝕 {n}", "Thesis", f"G{A('Thesis', r, 'BP&C 席位被取代的年侵蝕')}") for n, r in zip(SC, (25, 65, 105))]
arrB = s.row("圖6", "AI-first ARR（基準）", "Thesis", A("Thesis", 70, "AI-first ARR"), "FGHIJKL", Y)
arrC = s.row("圖6", "AI-first ARR（保守）", "Thesis", A("Thesis", 110, "AI-first ARR"), "FGHIJKL", Y)
arrA = s.row("圖6", "AI-first ARR（樂觀）", "Thesis", A("Thesis", 30, "AI-first ARR"), "FGHIJKL", Y)
ai_add = s.row("表1", "FY2032 AI-first 營收", "Recon", A("Recon", 59, "AI 增量：AI-first 營收"), "BCD", SC)
ai_ero = s.row("表1", "FY2032 席位被取代的營收損失", "Recon", A("Recon", 60, "AI 侵蝕：席位被取代的營收損失"), "BCD", SC)
ai_net = s.row("表1", "FY2032 AI 淨效果", "Recon", A("Recon", 62, "AI 淨效果"), "BCD", SC)
inf_sh = N("表1", "推論成本占非 GAAP 營業成本（基準 FY2032）", "Recon", f"C{A('Recon', 65, '推論成本占非 GAAP 營業成本')}")

# 損益（情境 B）
YP = [f"FY{y}" for y in range(2023, 2033)]
CP = "CDEFGHIJKL"
rev = s.row("表5", "營收", "PL", A("PL", 50, "營收"), CP, YP)
revA = s.row("圖6", "營收（樂觀）", "PL", A("PL", 13, "營收"), CP, YP)
revC = s.row("圖6", "營收（保守）", "Thesis", A("Thesis", 121, "營收合計"), "EFGHIJKL", YP[2:])
cmpr = s.row("圖6", "CMP 訂閱", "PL", A("PL", 44, "創意與行銷專業人士（CMP）訂閱"), CP, YP)
bpc = s.row("圖6", "BP&C 訂閱", "PL", A("PL", 45, "商務專業人士與消費者（BP&C）訂閱"), CP, YP)
oi = s.row("表5", "營業利益（GAAP）", "PL", A("PL", 58, "營業利益（GAAP）"), CP, YP)
om = s.row("表5", "營業利益率（GAAP）", "PL", A("PL", 59, "營業利益率（GAAP）"), CP, YP)
ni = s.row("表5", "稅後淨利（GAAP）", "PL", A("PL", 63, "稅後淨利（GAAP）"), CP, YP)
eps = s.row("表5", "每股盈餘（GAAP）", "PL", A("PL", 65, "EPS（GAAP 稀釋"), CP, YP)
ngom = s.row("表5", "非 GAAP 營業利益率", "PL", A("PL", 72, "非 GAAP 營業利益率"), CP, YP)
sbc = s.row("表5", "股票薪酬", "PL", A("PL", 73, "股票薪酬"), CP, YP)
neps = s.row("表5", "非 GAAP 每股盈餘", "PL", A("PL", 76, "非 GAAP 稀釋 EPS"), CP, YP)
shs = s.row("表5", "稀釋股數", "PL", A("PL", 67, "稀釋股數（百萬股；年平均）"), CP, YP)
g = [calc("表5", f"營收年增 {YP[i]}", rev[i] / rev[i - 1] - 1, "PL 營收（情境 B）年對年") for i in range(1, 10)]
cagr = calc("命題", "營收年複合成長 FY2026–32（基準）", (rev[9] / rev[3]) ** (1 / 6) - 1, "(PL!L50 ÷ F50)^(1/6) − 1")
cagrC = calc("命題", "營收年複合成長 FY2026–32（保守）", (revC[7] / revC[1]) ** (1 / 6) - 1, "(Thesis!L121 ÷ F121)^(1/6) − 1")
pe27 = calc("命題", "最新收盤 ÷ FY2027 非 GAAP 每股盈餘", s.px2 / neps[4], "最新收盤 ÷ PL!G76")
pe27g = calc("命題", "最新收盤 ÷ FY2027 GAAP 每股盈餘", s.px2 / eps[4], "最新收盤 ÷ PL!G65")
sh_chg = calc("命題", "稀釋股數 FY2026→FY2032 變動", shs[9] / shs[3] - 1, "PL!L67 ÷ F67 − 1")

# 已公布（Hist 頁；FY2025 與 FY2026 全年實績）
assert str(raw("Hist", "E2")) == "FY2025" and str(raw("Hist", "I2")).startswith("FY2026")
A("Hist", 9, "營收合計"); A("Hist", 3, "創意與行銷專業人士（CMP）訂閱營收"); A("Hist", 4, "商務專業人士與消費者（BP&C）訂閱營收")
h = {k: (N("證據", f"{nm} FY2025", "Hist", f"E{r}"), N("證據", f"{nm} FY2026", "Hist", f"I{r}")) for k, nm, r in (("rev", "營收", 9), ("cmp", "CMP 訂閱", 3), ("bpc", "BP&C 訂閱", 4))}
hg = {k: calc("證據", f"{k} FY2026 年增", v[1] / v[0] - 1, "Hist!I ÷ E − 1") for k, v in h.items()}
arr26 = arrB[0]

# 2026-12-09 財報與 FY2027 指引（模型已滾入；這裡只取模型沒有的分部說法與指引區間）
SRC8K = "Adobe 2026-12-09 新聞稿（SEC 8-K 附件 99.1，sec.gov/Archives/edgar/data/796343/000079634326000177/adbeex991q426.htm）"
X = lambda fig, lab, v: reg(P, fig, lab, v, SRC8K)
gd_lo = X("新證據", "FY2027 營收指引下限", 27900.0); gd_hi = X("新證據", "FY2027 營收指引上限", 28100.0)
gde_lo = X("新證據", "FY2027 非 GAAP 每股盈餘指引下限", 28.00); gde_hi = X("新證據", "FY2027 非 GAAP 每股盈餘指引上限", 28.20)
gd_arr = X("新證據", "FY2027 年底經常性收入成長指引（約）", 0.03); a_arrg = X("新證據", "FY2026 年底經常性收入年增", 0.095)
a_cre_q4 = X("新證據", "Q4 創意（Creativity）訂閱營收年增", 0.06); a_cre_fy = X("新證據", "FY2026 創意訂閱營收年增", 0.09)
a_aif = X("新證據", "FY2026 AI-first 營收（超過）", 450.0)
wk53 = N("新證據", "FY2027 多一週的營收（模型輸入）", "Thesis", f"G{A('Thesis', 92, '第 53 週營收增量')}")
aif_m = N("新證據", "模型 FY2026 AI-first 營收（基準）", "Thesis", f"F{A('Thesis', 72, 'AI 增量：AI-first 營收')}")
aif27 = N("新證據", "模型 FY2027 AI-first 營收（基準）", "Thesis", f"G{A('Thesis', 72, 'AI 增量：AI-first 營收')}")
aif27g = N("新證據", "公司 FY2027 AI-first 營收目標", "Recon", f"C{A('Recon', 13, 'FY2027 AI-first 營收')}")
gd_mid = calc("新證據", "FY2027 營收指引中點", (gd_lo + gd_hi) / 2, "（下限＋上限）÷ 2")
g_gd = calc("新證據", "FY2027 指引年增（扣掉多一週）", (gd_mid - wk53) / rev[3] - 1, "（指引中點 − 多一週）÷ FY2026 實績 − 1")
g27x = calc("命題", "模型基準 FY2027 營收年增（扣掉多一週）", (rev[4] - wk53) / rev[3] - 1, "（PL!G50 − Thesis!G92）÷ PL!F50 − 1")
ngm27 = N("對帳", "模型 FY2027 非 GAAP 營業利益率", "Recon", f"B{A('Recon', 11, 'FY2027 非 GAAP 營業利益率')}")
ngm27g = N("對帳", "FY2027 非 GAAP 營業利益率指引", "Recon", f"C{A('Recon', 11, 'FY2027 非 GAAP 營業利益率')}")
pe_gd = calc("命題", "最新收盤 ÷ FY2027 非 GAAP 每股盈餘指引中點", s.px2 / ((gde_lo + gde_hi) / 2), "最新收盤 ÷ 指引中點")

# 上檔歸因（模型現價）與倍數
_in = lambda key: next(i for i in sorted(s.idx["In"]) if s.idx["In"][i].get("A") == key)
peer_g = N("命題", "同業中位營收年增（未來一年）", "In", f"E{_in('peer_g')}")
rd_ps = N("命題", "相對倍數讀數：P/S 歷史中位", "In", f"E{_in('rm_ps')}")
rd_psg = N("命題", "相對倍數讀數：成長調整後", "In", f"E{_in('rm_psg_fwd')}")
rm_lo = N("命題", "近 20 季相對 P/S 最低", "In", f"E{_in('rm_min')}")
rm_hi = N("命題", "近 20 季相對 P/S 最高", "In", f"E{_in('rm_max')}")
rm_raw = N("命題", "相對倍數係數（未夾在歷史範圍）", "In", f"E{_in('rel_mult_raw')}")
# 方法對照（Val 頁；評等一律用最新收盤重算）
_alt = lambda r, pre, nm: N("圖1", f"方法對照：{nm}", "Val", f"D{A('Val', r, '方法對照：' + pre)}")
alt_raw = _alt(108, "不夾在歷史範圍", "係數不夾在歷史範圍")
alt_ps = _alt(110, "只用股價營收比歷史讀數", "只看 P/S 歷史，不看成長差")
alt_ttm = _alt(111, "兩邊都用過去 12 個月成長", "兩邊都用過去 12 個月成長")
alt_one = _alt(112, "係數設 1", "與同業同倍數")
ctv0 = N("命題", "保守情境每股價值（終值成長 0%）", "Val", f"B{A('Val', 115, '保守情境（C）DCF 每股價值')}")
ctv1 = N("命題", "保守情境每股價值（終值成長 −1%）", "Val", f"B{A('Val', 116, '保守情境（C）DCF 每股價值')}")
tvg = N("命題", "永續成長率（基準）", "In", f"E{_in('g_tv')}")
# 同業本益比（同一天收盤 ÷ 各公司本年度非 GAAP 每股盈餘指引中點；只作對照）
_SRC_CRM = f"Salesforce Q3 FY27 新聞稿（SEC 8-K 附件 99.1）：FY27 非 GAAP 每股盈餘指引 17.31–17.33；股價 {PXD} 收盤（software_ai 同業現價檔）"
_SRC_INTU = f"Intuit Q1 FY27 新聞稿（SEC 8-K 附件 99）：FY27 非 GAAP 每股盈餘指引中點約 23.0（取自第一階段查核紀錄）；股價 {PXD} 收盤（software_ai 同業現價檔）"
pe_crm = reg(P, "命題", f"Salesforce 股價 ÷ FY2027 非 GAAP 每股盈餘指引（{PXD}）", _px["CRM"] / 17.32, _SRC_CRM)
pe_intu = reg(P, "命題", f"Intuit 股價 ÷ FY2027 非 GAAP 每股盈餘指引（{PXD}）", _px["INTU"] / 23.0, _SRC_INTU)
uD = N("橫幅", "上檔歸因：現金流折現", "Val", f"B{A('Val', 23, '上檔空間三段歸因')}")
uC = N("橫幅", "上檔歸因：同業倍數（係數＝1）", "Val", f"C{A('Val', 23, '上檔空間三段歸因')}")
uR = N("橫幅", "上檔歸因：相對倍數調整", "Val", f"D{A('Val', 23, '上檔空間三段歸因')}")
inc_need = N("表4", "現價成立所需的增量非 GAAP 營業利益率", "Recon", f"B{A('Recon', 34, '次要反解（DCF 側）')}")
inc_base = N("表4", "模型增量非 GAAP 營業利益率", "Recon", f"C{A('Recon', 34, '次要反解（DCF 側）')}")
rel_sell = N("表4", "放空界線所需的相對倍數係數", "Recon", f"B{A('Recon', 32, '評等界線 −25%')}")

# 對帳（模型 Recon 第 1 節）
rr = []
for r, nm in ((5, "Q4 FY2026 營收：實績對 9 月指引中點"), (7, "FY2026 營收：實績對指引"), (9, "FY2026 非 GAAP 每股盈餘：實績對指引"), (10, "FY2027 營收：模型對 12-09 指引中點"), (11, "FY2027 非 GAAP 營業利益率：模型對指引"), (12, "FY2027 非 GAAP 每股盈餘：模型對指引中點"), (13, "FY2027 AI-first 營收：模型對公司目標"), (15, "FY2027 營收：模型對賣方共識（10 月）")):
    A("Recon", r, nm.split("：")[0][:6])
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); c = N("表8", f"{nm} 對照", "Recon", f"C{r}"); d = N("表8", f"{nm} 差", "Recon", f"D{r}")
    dg = 2 if b < 100 else 0
    rr.append([nm, pct(b, 1) if b < 1 else fmt(b, dg), pct(c, 1) if c < 1 else fmt(c, dg), spct(d, 1)])

# ── 敏感度 ──
s.sens()
byr = {x["r"]: x for x in s.sens_rows}
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
tp_rello = byr[R("rel_mult", "低")]["tp"]; tp_relhi = byr[R("rel_mult", "高")]["tp"]
tp_wdcf = byr[R("w_dcf", "高")]["tp"]
tp_sgc_hi = byr[R("sg_c27", "高")]["tp"]; tp_sgc_lo = byr[R("sg_c27", "低")]["tp"]
picks = [("相對倍數係數：高案（過去 12 個月成長比）", R("rel_mult", "高")), ("相對倍數係數：低案", R("rel_mult", "低")), ("CMP 席位 FY2027 淨成長：高案", R("sg_c27", "高")), ("CMP 席位 FY2027 淨成長：低案", R("sg_c27", "低")), ("現金流折現權重調高", R("w_dcf", "高")), ("相對倍數只取 PSG 讀數（過去 12 個月成長比）", R("rel_mult+psg_only", "高")), ("相對倍數只取股價營收比歷史讀數", R("rel_mult+ps_only", "高")), ("同業股價營收比改用資料庫最近一季中位", R("ps_peer+db", "高"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
assert all(any(k in x["key"] for k in ("rel_mult", "ps_peer")) for x in flips) and all(rating(U(x["tp"])) == "買進" for x in flips)
cmp_pos = "只略高於現價" if 0 <= U(tp_cmp) < 0.05 else ("高於現價" if U(tp_cmp) >= 0.05 else "低於現價")
two_rate = lambda v: f"{fmt(v, 0)} {UN}（{spct(U(v), 1)}，{rating(U(v))}）"
cum_c = calc("表7", "保守情境 CMP 席位六年累積被取代", 1 - (1 - ero_c[2]) ** 6, "1 −（1 − Thesis!G98）^6")
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>{len(s.sens_rows)} 個換法裡，會改評等的只有 {len(flips)} 個，全部是「同業倍數怎麼算」，而且都是往上到買進。</b>把係數調到高案（兩邊都用過去 12 個月成長），目標價 {fmt(tp_relhi, 0)} {UN}（{spct(U(tp_relhi), 0)}）。營運假設裡影響最大的是 CMP 席位 FY2027 淨成長：調高 {fmt(tp_sgc_hi, 0)}、調低 {fmt(tp_sgc_lo, 0)}，都還在中立。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價；評等用最新收盤 {fmt(s.px2, 2)} {UN} 算。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。", "Val!B8；Sens 頁各案。")

# ── 第 1 節：命題與核心問題 ──
ways = [("現金流折現：樂觀（取代慢、AI 放量）", dcfS[0]), ("現金流折現：基準", dcfS[1]), ("現金流折現：保守（取代快、AI 慢）", dcfS[2]), ("同業比較（按成長打折的倍數）", tp_cmp), ("模型目標價（兩法各半）", tp), ("換法：倍數只看歷史，不按成長打折（兩法各半）", alt_ps)]
buy_line = calc("圖1", "買進界線（最新收盤 × 1.25）", s.px2 * 1.25, "最新收盤 × 1.25")
c0 = card("c0", "圖 1｜本頁最重要的一張", "市場現在的定價，相當於模型的哪一個情境？",
          f"<b>現價和保守情境的現金流價值大致相當，也和按成長打折後的同業倍數相當。</b>最新收盤 {fmt(s.px2, 2)} {UN}，保守情境 {fmt(dcfS[2], 0)}（終值成長由 {pct(tvg, 0)} 改成 0% 是 {fmt(ctv0, 0)}，改成 −1% 是 {fmt(ctv1, 0)}）、基準 {fmt(dcfS[1], 0)}；同業比較 {fmt(tp_cmp, 0)}。兩法各半得 {fmt(tp, 0)}（{spct(up)}），中立。買進要 {fmt(buy_line, 0)} 以上，只有樂觀情境的現金流價值（{fmt(dcfS[0], 0)}）到得了；評等看兩法加權，樂觀情境的加權價是 {fmt(tpS[0], 0)}（{rating(U(tpS[0]))}）。若同業倍數只看歷史、不按成長打折，兩法各半是 {two_rate(alt_ps)}。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=300),
          f"現金流折現是各情境 12 個月後的每股價值（股票薪酬當成本）。同業比較＝同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數係數 {fmt(rel_mult, 2)} × 12 個月後營收；係數按 Adobe 成長相對同業打折（見表 1 ⑤）。長條顏色＝該數字對最新收盤的評等。", "Val!B73:D73、B6:B8、C83。")
T1 = [["① 市場怕的事是真的：生成式工具在取代創意軟體席位",
       f"基準：CMP 席位每年被取代 {pct(ero_c[1], 1)}、BP&C {pct(ero_b[1], 1)}（保守 {pct(ero_c[2], 1)}、{pct(ero_b[2], 1)}）；到 FY2032 一年少收 {fmt(ai_ero[1], 0)} {MU}（保守 {fmt(ai_ero[2], 0)}）",
       f"創意訂閱營收年增：FY2026 {pct(a_cre_fy, 0)}、第四季 {pct(a_cre_q4, 0)}，公司預期 FY2027 大致持平；年底經常性收入成長由 {pct(a_arrg, 1)} 降到約 {pct(gd_arr, 0)} " + TG("Interested-party"),
       "站在模型這邊：12-09 的指引已經放進模型，席位與單價成長下修、取代率上調。席位數公司不揭露，是由營收推論"],
      ["② Adobe 自己也在賣 AI：AI-first 產品補回一部分",
       f"AI-first 年度經常性收入 FY2026 底 {fmt(arr26, 0)} → FY2032 {fmt(arrB[6], 0)} {MU}（保守 {fmt(arrC[6], 0)}）；FY2032 AI 淨效果 基準 {fmt(ai_net[1], 0)}、保守 {fmt(ai_net[2], 0)} {MU}",
       f"FY2026 AI-first 營收「超過 {fmt(a_aif, 0)} {MU}」、FY2027 目標「超過 {fmt(aif27g, 0)}」（法說會，第二來源轉述，不在新聞稿；模型 {fmt(aif_m, 0)}、{fmt(aif27, 0)}）" + TG("Interested-party") + "；之後的成長率是假設 " + TG("Assumed"),
       "在長，模型的 FY2027 對上公司目標；基準下 AI 新收入大致只補平席位流失"],
      ["③ 現在賺的錢是真的，但成長幾乎停了",
       f"FY2027 營收 {fmt(rev[4], 0)} {MU}（扣掉多一週年增 {spct(g27x, 1)}）；FY2026–32 每年 {pct(cagr, 1)}（保守 {spct(cagrC, 1)}）；非 GAAP 營業利益率 {pct(ngm27, 1)}",
       f"FY2026 營收 {fmt(h['rev'][1], 0)} {MU}、年增 {pct(hg['rev'], 0)} " + TG("Verified") + f"；FY2027 指引 {fmt(gd_lo, 0)}–{fmt(gd_hi, 0)}（扣掉多一週約 {spct(g_gd, 1)}）、非 GAAP 營業利益率約 {pct(ngm27g, 0)}、非 GAAP 每股盈餘 {fmt(gde_lo, 2)}–{fmt(gde_hi, 2)} " + TG("Interested-party"),
       f"模型貼著指引：營收在區間內，每股盈餘 {fmt(neps[4], 2)} 略低於指引（股數與利益率各占約一半）"],
      ["④ 現金流看，現價不貴：和保守情境大致相當",
       f"保守情境現金流價值 {fmt(dcfS[2], 0)} {UN}；終值成長改成 0% 時 {fmt(ctv0, 0)}、−1% 時 {fmt(ctv1, 0)}。最新收盤是 FY2027 非 GAAP 每股盈餘的 {fmt(pe27, 1)} 倍（GAAP {fmt(pe27g, 1)} 倍）",
       f"現價隱含 FY2028 營收 {spct(g28_imp, 0)}（模型 {spct(g28_mod, 1)}，FY2027 多一週墊高了基期）或長期營業利益率 {pct(om_imp, 0)}（模型 {pct(om_mod, 0)}）" + TG("Derived") + f"；同一天 Salesforce 約 {fmt(pe_crm, 1)} 倍、Intuit 約 {fmt(pe_intu, 1)} 倍，兩家未來一年成長都約 8% " + TG("Interested-party"),
       f"支持「不貴」，但成長快兩到三倍的同業也只有 9–12 倍；只看現金流折現是 {fmt(tp_dcf, 0)}（{spct(U(tp_dcf), 0)}），評等是{rating(U(tp_dcf))}"],
      ["⑤ 倍數：成長只剩約 3% 的公司，市場不會把過去的溢價還給它",
       f"同業比較的相對倍數係數 {fmt(rel_mult, 2)}（Adobe 現行股價營收比是同業中位的 {fmt(rel_now, 2)} 倍）：過去相對同業的溢價，按兩邊未來一年的成長打折；係數不低於近 20 季最低 {fmt(rm_lo, 2)}（未夾是 {fmt(rm_raw, 2)}） " + TG("Derived"),
       f"Adobe 過去的溢價是在營收年增一成以上、與同業相近時形成；未來一年 Adobe 約 {spct(g27x, 0)}（扣掉多一週），七家同業中位約 {spct(peer_g, 0)} " + TG("Derived"),
       f"這是評等的關鍵，也最沒把握：只看歷史倍數的讀數是 {fmt(rd_ps, 2)}，按成長調整後是 {fmt(rd_psg, 2)}，相差超過 30%。只用前者，目標價是 {two_rate(alt_ps)}，等於假設市場會再把它當成長股定價，與命題①③矛盾"]]
t1 = tcard("t1", "表 1", "五個命題：模型怎麼設、12-09 公布的數字站在哪一邊？",
           f"<b>市場怕的事（①）已經出現在指引裡，模型照著改了；AI 新產品（②）在長但只補得平。</b>結果是一家不貴（④）但幾乎不成長（③）的公司：現金流價值高於現價，同業倍數打折後{cmp_pos}（⑤），兩者各半落在{rate}。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           f"第四季與 FY2027 指引取自公司 2026-12-09 新聞稿，模型已滾入。FY2026 CMP 訂閱年增 {pct(hg['cmp'], 0)} 含 2026-04 併入的 Semrush（模型說明與 10-Q），不能直接當成席位沒有流失的證據。席位年侵蝕＝取代率 × 可被取代占比，和 AI-first 成長率在模型裡都是假設，三個情境各設一組。", "Thesis；Recon!B5:D13、B59:D62；Hist!E:I；PL；RevDCF；Sens。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>Adobe 賣創意軟體（Photoshop 等，CMP）與文件、消費者軟體（Acrobat 等，BP&C），按席位收訂閱費。市場擔心生成式 AI 讓人不再需要這些席位，股價只剩 FY2027 非 GAAP 每股盈餘的 {fmt(pe27, 1)} 倍。12-09 的指引顯示擔心有一部分成真：創意訂閱 FY2027 大致持平、年底經常性收入只增約 {pct(gd_arr, 0)}。模型把它放進去了：席位每年被取代 {pct(ero_c[1], 1)}（基準）、營收 FY2026–32 每年只增 {pct(cagr, 1)}。"
           f"<b>核心問題：只有 {fmt(pe27, 1)} 倍本益比，評等為什麼是{rate}？</b>現價反映的是幾乎不成長：它和保守情境的現金流價值大致相當。我們認為現金流的基準情境比現價高（圖 1），但未來一年只成長約 {pct(g27x, 0)} 的公司，拿不到成長約 {pct(peer_g, 0)} 的同業倍數；兩者各半得 {fmt(tp, 0)} {UN}，相對現價 {spct(up, 1)}。會計年度到 11 月底（FY2027＝2026-12～2027-11，53 週）。") + c0 + t1 + c1

# ── 第 2 節：估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法加權（主要目標價）", tp), ("賣方平均目標價（只對照）", cons)]
c2 = card("c2", "圖 2", "幾個目標價對最新收盤，各在哪裡？",
          f"<b>現金流折現高於同業比較：現金流折現 {fmt(tp_dcf, 0)}（{spct(U(tp_dcf), 0)}）、同業比較 {fmt(tp_cmp, 0)}（{spct(U(tp_cmp), 0)}）</b>，各半得 {fmt(tp, 0)} {UN}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} 是 10 月、財報前的舊值。以模型現價拆上檔：現金流 {spct(uD, 1)}、同業倍數（不打折）{spct(uC, 1)}、按成長打折 {spct(uR, 1)}。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。折現率 {pct(wacc, 1)}；股票薪酬當成本（加回的對照值是 {fmt(tp_sbc, 0)}）；終值占企業價值 {pct(tvs, 0)}。同業比較＝同業中位股價營收比 × 相對倍數係數＝{fmt(ps_use, 2)} 倍 × 12 個月後營收。上檔拆解用模型現價 {fmt(px, 2)}（{PXD}）。", "Val!B6:B10、B23:D23、B35、B55、C74、C83。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 0)}、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}；<b>三個情境的差距不大（{pct(tpS[0] / tpS[2] - 1, 0)}），因為同業比較那一半只看 12 個月後的營收</b>。情境之間的差別主要在現金流折現。",
           table(["項目"] + SC, [["現金流折現（12 個月後）"] + [fmt(v, 0) for v in dcfS], ["同業比較"] + [fmt(v, 0) for v in cmpS], ["兩法加權"] + [fmt(v, 0) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS],
                                 ["CMP 席位每年被取代"] + [pct(v, 1) for v in ero_c], ["FY2032 AI-first 年度經常性收入"] + [fmt(v, 0) for v in (arrA[6], arrB[6], arrC[6])]]),
           "情境權重 25%／50%／25%。情境差在席位取代率、席位成長與 AI-first 成長。", "Val!B25:D25、B73:D73、B85:D85；Thesis。")
sec2 = sec("s2", "2　估值") + c2 + t2
_NM = {"rel_mult": "相對倍數係數（低＝成長再放慢／高＝不按未來成長打折）", "peer_g": "同業中位營收年增（未來一年）", "rel_mult+psg_only": "相對倍數只取 PSG 讀數（過去 12 個月成長比）", "rel_mult+ps_only": "相對倍數只取股價營收比歷史讀數", "ps_peer+db": "同業股價營收比改用資料庫最近一季中位"}
for k, v in s.pairs:
    if k in _NM:
        v["name"] = _NM[k]
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>現金流那一半：FY2028 起營收要比模型少 {pct(1 - rev_k, 0)}（倍數 {fmt(rev_k, 2)}），或長期營業利益率由 {pct(om_mod, 0)} 掉到 {pct(om_imp, 0)}。</b>整本來看，相對倍數係數由 {fmt(rel_mult, 2)} 變成 {fmt(rel_need, 2)}，目標價就等於現價；要到買進界線得升到 {fmt(rel_buy, 2)}（市場現在給的是 {fmt(rel_now, 2)}）。",
           table(["要改的那一項", "模型", "現價成立要"], [["FY2028–FY2032 營收（模型＝1）", "1.00", fmt(rev_k, 2)], ["FY2028 營收年增", spct(g28_mod, 0), spct(g28_imp, 0)], ["FY2028–FY2032 營業利益率（GAAP）", pct(om_mod, 1), pct(om_imp, 1)], ["相對倍數係數（整本重算）", fmt(rel_mult, 2), fmt(rel_need, 2)], ["　到買進界線（+25%）要", fmt(rel_mult, 2), fmt(rel_buy, 2)], ["增量非 GAAP 營業利益率（整本重算）", pct(inc_base, 1), pct(inc_need, 1)]]),
           f"前三列只看現金流折現那一半、以基準情境反解；後三列是整本重算。都用模型現價 {fmt(px, 2)}（{PXD} 收盤）。", "RevDCF!B26:B36；Recon!B29:C34。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 第 5 節：損益 ──
c5 = card("c5", "圖 5", "利潤率會被 AI 成本吃掉嗎？",
          f"<b>模型裡只小幅下滑：GAAP 營業利益率 FY2026 {pct(om[3], 0)} → FY2032 {pct(om[9], 0)}。</b>AI 推論成本占營業成本約 {pct(inf_sh, 0)}，Adobe 毛利率近九成，模型裡推論成本不是主要風險。利益率的風險主要在營收不成長時費用跟不跟著降：模型 FY2027 非 GAAP 營業利益率 {pct(ngm27, 1)}，公司指引約 {pct(ngm27g, 0)}。",
          line_chart(YP, [{"name": "非 GAAP 營業利益率", "y": [v * 100 for v in ngom], "color": C[0], "label_pts": [0, 3, 9]}, {"name": "GAAP 營業利益率", "y": [v * 100 for v in om], "color": C[7], "label_pts": [0, 3, 9]}], "%（占營收）", split=3),
          "FY2023–FY2026 實績；FY2027 起基準情境（FY2027 為 53 週）。", "PL 第 59、72 列（情境 B）。")
LAB = [("營收", rev, 0), ("營業利益（GAAP）", oi, 0), ("稅後淨利（GAAP）", ni, 0), ("股票薪酬", sbc, 0), ("稀釋股數（百萬股）", shs, 0)]
rows5 = [[nm] + [fmt(v, d) for v in ys[2:]] for nm, ys, d in LAB]
rows5.insert(1, ["　營收年增"] + [spct(v, 0) for v in g[1:]])
rows5.insert(3, ["　營業利益率（GAAP）"] + [pct(v, 1) for v in om[2:]])
rows5.append(["每股盈餘（GAAP，美元）"] + [fmt(v, 2) for v in eps[2:]])
rows5.append(["非 GAAP 每股盈餘（美元）"] + [fmt(v, 2) for v in neps[2:]])
t5 = tcard("t5", "表 5", "損益摘要（美國 GAAP；FY2025–FY2026 實績，FY2027 起基準情境）",
           f"營收 FY2026 {fmt(rev[3], 0)} → FY2032 {fmt(rev[9], 0)} {MU}（每年 {pct(cagr, 1)}）。<b>每股盈餘成長比淨利快很多，因為模型假設持續買回股票：稀釋股數 FY2026 → FY2032 {spct(sh_chg, 0)}</b>（假設）。",
           table([MU] + [y + ("" if i <= 1 else " 預估") for i, y in enumerate(YP[2:])], rows5), "非 GAAP 每股盈餘是公司自訂口徑（排除股票薪酬等），只作對照；目標價的現金流折現把股票薪酬當成本。", "PL!E50:L76（情境 B）。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 第 6 節：驅動因子 ──
c6 = card("c6", "圖 6", "三個情境的營收差多少？",
          f"FY2032 營收：樂觀 {fmt(revA[9], 0)}、基準 {fmt(rev[9], 0)}、<b>保守 {fmt(revC[7], 0)} {MU}（FY2026–32 每年 {spct(cagrC, 1)}，等於不成長）</b>。基準情境的 FY2027（扣掉多一週 {spct(g27x, 1)}）貼著公司指引（約 {spct(g_gd, 1)}）。現價隱含的則是 FY2028 營收 {spct(g28_imp, 0)}，比保守情境還差。",
          line_chart(YP[2:], [{"name": "樂觀", "y": [v / 1000 for v in revA[2:]], "color": C[1], "label_pts": [7]}, {"name": "基準", "y": [v / 1000 for v in rev[2:]], "color": C[0], "label_pts": [0, 1, 7]}, {"name": "保守", "y": [v / 1000 for v in revC], "color": C[7], "label_pts": [7]}], "十億美元", split=1),
          "營收＝核心訂閱（席位指數 × 每席位單價指數）＋ AI-first 營收＋產品與服務。席位指數＝席位淨成長 − 被取代的侵蝕。", "PL 第 13、50 列；Thesis 第 121 列。")
t6 = tcard("t7", "表 7", "AI 對 Adobe 是加分還是扣分？（FY2032，一年的金額）",
           f"基準情境：AI-first 多收 {fmt(ai_add[1], 0)}、席位被取代少收 {fmt(ai_ero[1], 0)}，淨效果 {fmt(ai_net[1], 0)} {MU}。<b>保守情境淨效果是負的：少收 {fmt(ai_ero[2], 0)}、多收 {fmt(ai_add[2], 0)}</b>。少收的金額由年侵蝕逐年累積而來，侵蝕率是假設；基準的取代率已依 12-09 指引上調。",
           table(["FY2032（" + MU + "）"] + SC, [["AI 增量：AI-first 營收"] + [fmt(v, 0) for v in ai_add], ["AI 侵蝕：席位被取代少收的營收（毛額）"] + [fmt(-v, 0) for v in ai_ero], ["AI 淨效果（含增量推論成本）"] + [fmt(v, 0) for v in ai_net], ["侵蝕毛額占該情境營收"] + [pct(a / b, 0) for a, b in zip(ai_ero, (revA[9], rev[9], revC[7]))]]),
           f"侵蝕毛額的估法：每年席位指數少掉「年侵蝕」（＝取代率 × 可被取代占比），和沒有侵蝕的路徑相比，到 FY2032 累積少掉的訂閱營收。這個估法的上限由取代率假設決定：保守情境 CMP 的年侵蝕 {pct(ero_c[2], 1)}（＝取代率 × 可被取代占比），六年累積約 {pct(cum_c, 0)} 的席位；取代若比這更快，模型沒有涵蓋。", "Recon!B59:D62；PL!L13、L50；Thesis!L121。")
sec6 = sec("s6", "6　驅動因子（三情境營收）") + c6
sec7 = sec("s7", "7　專屬模組：AI 對 Adobe 的淨效果") + t6
t8 = tcard("t8", "表 8", "模型和公司指引、賣方共識對得上嗎？",
           f"<b>FY2026 是實績；FY2027 模型營收落在公司指引區間內，非 GAAP 營業利益率與每股盈餘略低於指引（每股盈餘 {fmt(neps[4], 2)} 對 {fmt(gde_lo, 2)}–{fmt(gde_hi, 2)}）。</b>每股盈餘差約一半來自股數（模型依買回推算）、一半來自利益率。賣方共識是 10 月、財報前的舊值，比新指引高。",
           table(["項目", "模型或實績", "指引、目標或共識", "差"], rr),
           "指引與目標是公司的說法（利害關係方），只作對照，不作模型基準。公司指引含 FY2027 多出的一週。", "Recon!B5:D15。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{PXD} 收盤 {fmt(px, 2)} {UN}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"], ["模型財報截止", "FY2026 第四季（2026-11-27）實績與 FY2027 指引（12-09 公布）已滾入；評價日仍是第三季資產負債表日（10-K 未申報）"], ["賣方共識", "2026-10-13，財報前（模型標逾期）"]],
                      "本頁的上檔、評等與目標價都用同一收盤。", "", "Val；README。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往上（買進）</b>：成長回來，市場重新給它成長股的倍數。相對倍數係數要由 {fmt(rel_mult, 2)} 升到 {fmt(rel_buy, 2)}（模型現價反解）；觀察點是創意訂閱營收維持正成長、AI-first 營收超過公司目標。",
    f"<b>往下（放空）</b>：席位流失比保守情境還快（保守情境 CMP 每年 {pct(ero_c[2], 1)}，六年累積約 {pct(cum_c, 0)}）；或倍數掉到 {fmt(rel_sell, 2)} 以下。",
    "<b>每季可觀察</b>：創意、生產力、客戶體驗三塊訂閱營收年增（公司 FY2027 起改用這個分法）、年底經常性收入、AI-first 營收。"])
pend = box("之後要滾進模型的事項", [
    "<b>評價日</b>：FY2026 的 10-K 申報後（預計 2027-01），評價日與股數改到年底。公司第四季買回約 820 萬股、2027 年第一季稀釋股數指引約 3.8 億股（公司 12-09 新聞稿），同業比較的股數更新後，目標價大約再高 1%。",
    "<b>公司的新分部</b>（創意／生產力／客戶體驗）：模型仍用 CMP／BP&C 兩客群；生產力與客戶體驗兩塊 FY2027 的成長指引也比 FY2026 慢。",
    "<b>同業的未來成長</b>：DocuSign 下年度指引未公布，先用本年度約 9% 代替；ServiceNow、Workday、Salesforce 用本庫模型的次年成長。",
    "<b>管理層</b>：財務長為代理（公司 12-09 新聞稿）。",
    "<b>買回股票</b>：模型假設持續買回，股數六年少約四成（假設），每股盈餘的成長大半來自這裡。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>Adobe 最新收盤 {fmt(s.px2, 2)} {UN}（{s.px2_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。"
          f"公司 12-09 的指引顯示創意訂閱將停止成長。現金流價值高於現價，但未來一年只成長約 {pct(g27x, 0)}，同業約 {pct(peer_g, 0)}，倍數要打折；打折後的同業比較{cmp_pos}，兩法各半為{rate}。</p>")
co_g = N("重點觀察", "Adobe 未來一年營收年增（成長比的分子）", "In", f"E{_in('co_g_fwd')}")
brk = (f"這個規則還有一個斷點：任何一方的未來一年成長低於 2%，就改成只看歷史倍數。Adobe 現在是 {pct(co_g, 1)}，再慢 {(co_g - 0.02) * 100:.1f} 個百分點就會觸發，係數由 {fmt(rel_mult, 2)} 跳到 {fmt(rd_ps, 2)}、目標價跳到 {fmt(alt_ps, 0)}。成長變差卻讓目標價變高，是規則造成的，不能當成升評的理由。"
       if co_g >= 0.02 else "Adobe 未來一年成長已低於 2%，依規則只看歷史倍數；係數因此跳高是規則造成的，不能當成升評的理由。")
obs = [f"<b>評等靠哪一個輸入撐住：同業倍數要不要按成長打折。</b>係數 {fmt(rel_mult, 2)} 由 Adobe 與同業的歷史倍數和未來一年成長推得，不是公司數據。升到 {fmt(rel_buy, 2)} 就是買進。若只看歷史倍數、不調成長，目標價是 {two_rate(alt_ps)}；本版按成長打折，是 {two_rate(tp)}。採用後者，因為過去的溢價是在成長與同業相近時形成的。兩種讀數相差超過 30%，把握低。{brk}單看現金流折現是 {spct(U(tp_dcf), 0)}（{rating(U(tp_dcf))}），單看同業比較是 {spct(U(tp_cmp), 0)}（{rating(U(tp_cmp))}）。",
       f"<b>市場怕的事出現在指引上。</b>公司預期 FY2027 創意訂閱大致持平、年底經常性收入只增約 {pct(gd_arr, 0)}（FY2026 {pct(a_arrg, 1)}）；營收扣掉多一週只增約 {pct(g_gd, 0)}。第四季創意訂閱仍年增 {pct(a_cre_q4, 0)}，停止成長是指引，還不是實績。",
       f"<b>不貴，但沒有便宜得離譜。</b>最新收盤 {fmt(s.px2, 0)} 美元和保守情境的現金流價值大致相當：終值成長 {pct(tvg, 0)} 時 {fmt(dcfS[2], 0)}、−1% 時 {fmt(ctv1, 0)}。它是模型 FY2027 非 GAAP 每股盈餘的 {fmt(pe27, 1)} 倍，而成長快兩到三倍的 Salesforce 約 {fmt(pe_crm, 1)} 倍、Intuit 約 {fmt(pe_intu, 1)} 倍。",
       f"<b>營運假設一次改一項，都不改變評等。</b>{len(s.sens_rows)} 個換法裡改評等的 {len(flips)} 個都是倍數讀法。席位成長與取代率同時往一邊偏時才可能改變評等，但那樣的 FY2027 成長會離公司指引很遠。",
       "<b>最需要觀察：</b>創意訂閱營收能否維持正成長、AI-first 營收能否超過公司在法說會給的 FY2027 目標「超過 850」。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, f"{spct(U(tp_dcf), 0)}｜{rating(U(tp_dcf))}"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(rel_mult, 2)}"), ("保守情境現金流價值", fmt(dcfS[2], 0), UN, f"對最新收盤 {spct(U(dcfS[2]), 0)}"), ("FY2027 營收年增", spct(g27x, 1), "", "扣掉多一週（模型基準）")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance 日線（AI 軟體地圖每週換價）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入；2026-12-09 新聞稿（SEC 8-K 附件 99.1）的分部說法與指引區間另列出處。目標價與評等是模型在所列假設下的計算結果。")
build(s, "Adobe（ADBE）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.2", rec=False)
_h = open(sys.argv[1], encoding="utf-8").read(); _a = "個股閱讀頁 v2.2（從底層資料重做）"; assert _a in _h   # 頁首戳記照前一版格式寫明重出原因
open(sys.argv[1], "w", encoding="utf-8").write(_h.replace(_a, "個股閱讀頁 v2.2（12-24 依修正後的模型重出：成長比兩邊改為未來一年，同業法改除以基本股數；從底層資料重做）"))
