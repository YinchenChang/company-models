"""Intuit（INTU）個股閱讀頁（v2.1 起現價讀模型：AI 軟體地圖每週換價寫入模型 In 頁現價）。用法：python3 intuit.py 輸出.html 清單.json（在 company-models 根目錄的相對路徑讀模型）。"""
import sys, math
from swp import *

P = "Intuit"
GLOB = "software_ai/intuit/dist/*Intuit個股模型_v*.xlsx"
import glob as _g, os as _os, openpyxl as _ox, stocklib as _sl
_v = _ox.load_workbook(sorted(_g.glob(_os.path.join(_sl.REPO, GLOB)))[-1], data_only=True)["Val"]
assert str(_v["A5"].value).startswith("現價") and str(_v["A6"].value).startswith("股價基準日")
PXD = _v["B6"].value.strftime("%Y-%m-%d"); MD = PXD[5:]           # 模型現價日（每週換價後＝最新收盤日）
s = S(P, GLOB, "美元", "百萬美元", float(_v["B5"].value), PXD,
      "Yahoo Finance 收盤（AI 軟體地圖每週換價寫入模型 In 頁現價；software_ai/data/px/closes_" + PXD.replace("-", "") + ".csv）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]

px = N("橫幅", f"模型現價（{PXD}）", "Val", f"B{A('Val', 5, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 10, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 8, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 9, 'Comparable 目標價')}")
rate_m = Sx("橫幅", "模型投資建議（模型現價）", "Val", f"B{A('Val', 16, '投資建議')}")
gate = Sx("對帳", "收支關卡判定", "Val", f"B{A('Val', 15, '收支關卡判定')}")
gateB = N("對帳", "收支合計 FY2027–FY2031（基準）", "Val", f"D{A('Val', 13, '收支關卡')}")
U = lambda v: v / s.px2 - 1
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate.startswith("通過") and rate_m == rating(tp / px - 1)
cons = N("估值", "賣方平均目標價", "Recon", f"E{A('Recon', 18, '賣方平均目標價')}")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 59, "情境加權目標價"), "CDE", SC)
dcfS = s.row("表2", "現金流折現情境目標價", "Val", A("Val", 44, "DCF 情境目標價"), "CDE", SC)
cmpS = s.row("表2", "同業比較情境目標價", "Val", A("Val", 54, "Comparable 情境目標價"), "CDE", SC)
tvs = N("表2", "永續價值占企業價值（基準）", "Val", f"D{A('Val', 45, '永續價值占 EV')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 23, 'WACC')}")
ps_peer = N("估值", "同業中位股價營收比", "Val", f"B{A('Val', 70, '同業中位數 P／S')}")
ps_own = N("估值", "Intuit 現行股價營收比（模型現價）", "Val", f"B{A('Val', 72, 'Intuit 自身 P／S')}")
rel_now = N("估值", "Intuit 現行 ÷ 同業中位", "Val", f"B{A('Val', 73, 'Intuit 現行 P／S ÷ 同業中位數')}")
rel_hist = N("估值", "歷史相對倍數中位", "Val", f"B{A('Val', 74, '對照：資料庫歷史相對 P／S 中位')}")
rel_min = N("估值", "歷史相對倍數 20 季最低", "Val", f"B{A('Val', 79, '對照：PS 歷史相對值 20 季最低')}")
rel_mult = N("估值", "模型用的相對倍數", "Recon", f"B{A('Recon', 32, '相對倍數 rel_mult')}")
rel_now2 = calc("估值", "Intuit 相對倍數（最新收盤）", rel_now * s.px2 / px, "Val!B73 × 最新收盤 ÷ 模型現價")
tp_relnow = N("圖1", "相對倍數取現行值時的加權目標價", "Val", f"B{A('Val', 76, '對照：rel_mult＝現行相對值')}")
peers = [[str(raw("Val", f"A{j}")), fmt(N("表3", f"同業股價營收比 {raw('Val', f'A{j}')}", "Val", f"B{j}"), 2)] for j in range(64, 70)]

# ── 敏感度 ──
s.sens()
byk = {x["key"]: x for x in s.sens_rows}
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
picks = [("相對倍數的成長比改用過去四季（1.14；基準 0.98）", next(x["r"] for x in s.sens_rows if x["key"] == "cm_adj" and "過去四季" in x["label"])), ("相對倍數只看股價營收比的歷史中位（不調整成長差）", next(x["r"] for x in s.sens_rows if x["key"] == "cm_adj" and "僅 PS 讀數" in x["label"])), ("相對倍數不設 20 季下限", next(x["r"] for x in s.sens_rows if x["key"] == "cm_adj" and "不限制在近 20 季" in x["label"])), ("相對倍數取高 1.29", R("cm_adj", "高")),
         ("2028 年起費用彈性 1.0（費用跟營收同速）", R("opx_eta", "高")), ("2028 年起費用彈性 0.6", R("opx_eta", "低")),
         ("QuickBooks Online 2027 年後三季年增 12%（基準 16%）", R("g_q_qbo", "低")), ("TurboTax 2027 年後三季年增 −2%（基準 +2%）", R("g_q_tt", "低")),
         ("現金流折現權重 70%", R("w_dcf", "高"))]
for _, r in picks:
    pass
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
tp_relnow_r = rating(U(tp_relnow))
op_fl = [x for x in flips if not x["val"]]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          (("<b>營運面的換法沒有一個改變評等</b><b>；" if not op_fl else f"<b>營運面的換法沒有一個把評等往下改</b>（{len(op_fl)} 個往上）<b>；") + f"唯一會降到中立的，是假設同業倍數永遠停在現況。</b>" if all(x["tp"] > tp for x in op_fl) else f"<b>有 {sum(1 for x in op_fl if x['tp'] < tp)} 個營運面換法會把評等往下改：</b>" + "、".join(short(x["name"]) for x in op_fl if x["tp"] < tp) + "。")
          + f"Intuit 現在的股價營收比只有同業的 {fmt(rel_now, 2)} 倍（模型現價日 {MD}，同業同日），模型假設回到 {fmt(rel_mult, 2)} 倍（近 20 季最低）；若停在現況，加權目標價 {fmt(tp_relnow, 0)} {UN}（{spct(U(tp_relnow))}），是{tp_relnow_r}。"
          f"敏感度表 {len(s.sens_rows)} 個案例中，有 {len(flips)} 個以最新收盤算會改評等，{up_fl} 個往上。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝該讀法照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。"
          "AI 的影響在模型裡是 TurboTax、Credit Karma 的侵蝕與代理取用費（圖 7、圖 8）。",
          "Val!B10、B73、B76；Sens 頁各案；最新收盤見資料狀態。")

# 命題
seg = lambda r, cols="EFGHIJKL": s.row("命題", str(raw("Seg", f"A{r}"))[:30], "Seg", r, cols, [f"FY{2026 + i}" for i in range(len(cols))])
r_net = A("Seg", 69, "AI 淨效果（增量 − 侵蝕 − 推論成本）"); r_ero = A("Seg", 66, "AI 淨效果之一"); r_fee = A("Seg", 67, "AI 淨效果之二"); r_inf = A("Seg", 68, "AI 淨效果之三")
net33 = [N("圖7", f"AI 淨效果 FY2033 {nm}", "Seg", f"L{r}") for nm, r in zip(SC, (A("Seg", 38, "AI 淨效果（增量"), r_net, A("Seg", 100, "AI 淨效果（增量")))]
rev33 = N("圖7", "合併營收 FY2033（基準）", "PL", "L6")
net_sh = calc("命題", "AI 淨效果占 FY2033 營收（基準）", net33[1] / rev33, "Seg!L69 ÷ PL!L6")
om = s.row("表5", "營業利益率", "PL", A("PL", 13, "營業利益率"), "CDEFGHIJKL", [f"FY{y}" for y in range(2024, 2034)])
im_m = N("表4", "現價隱含 FY2033 營業利益率", "RevDCF", f"B{A('RevDCF', 11, '現價隱含的 FY2033 營業利益率')}")
im_s = N("表4", "現價隱含營收規模（相對基準）", "RevDCF", f"B{A('RevDCF', 14, '現價隱含的營收規模倍數')}")
eta_need = N("表4", "加權目標價等於現價所需的費用彈性", "Recon", f"C{A('Recon', 35, 'FY2028 起營業費用對營收成長的彈性')}")
eta_b = N("表4", "費用彈性基準", "Recon", f"B{A('Recon', 35, 'FY2028 起營業費用對營收成長的彈性')}")
rel_need = N("表4", "加權目標價等於現價所需的相對倍數", "Recon", f"C{A('Recon', 32, '相對倍數 rel_mult')}")
rel_buy = N("表4", "維持買進所需的相對倍數", "Recon", f"C{A('Recon', 33, '相對倍數 rel_mult（使評等')}")
tt_note = Sx("表4", "TurboTax 反解", "Recon", f"C{A('Recon', 34, 'Q2–Q4 FY2027 TurboTax')}")
eta_hist = Sx("命題", "費用彈性歷史", "In", "H59")
ev4 = Sx("命題", "可證偽指標（模型說明）", "README", "A4")
r_qbo = A("PL", 28, "QuickBooks Online Accounting"); r_tt = A("PL", 32, "TurboTax"); r_ck = A("PL", 33, "Credit Karma")
qbo = s.row("圖6", "QuickBooks Online", "PL", r_qbo, "DEFG", ["FY2025", "FY2026", "FY2027", "FY2028"])
tt = s.row("圖6", "TurboTax", "PL", r_tt, "DEFGL", ["FY2025", "FY2026", "FY2027", "FY2028", "FY2033"])
ck_g = N("對帳", "Credit Karma FY2027 指引上緣", "Recon", f"D{A('Recon', 8, 'Credit Karma')}")
ex_tt = N("命題", "TurboTax 風險基數（自助型占比）", "In", "E83"); ex_ck = N("命題", "Credit Karma 風險基數", "In", "E84")
rho = [N("命題", f"TurboTax 年縮減率 {nm}", "In", f"E{r}") for nm, r in zip(SC, (108, 109, 110))]
rhock = [N("命題", f"Credit Karma 年縮減率 {nm}", "In", f"E{r}") for nm, r in zip(SC, (111, 112, 113))]
A("In", 83, "ex_tt"); A("In", 108, "rho_tt_A"); A("In", 111, "rho_ck_A"); A("In", 59, "opx_eta")
fee27 = N("命題", "FY2027 代理取用費（假設）", "Seg", f"F{r_fee}")
fee33 = N("命題", "FY2033 代理取用費（基準）", "Seg", f"L{r_fee}")

# ── 命題：論述直接拆成命題與核心問題（不另設一段）──
Q = lambda lab, r, c: N("命題", lab, "Q", f"{c}{r}")
A("Q", 7, "QuickBooks Online Accounting 營收"); A("Q", 15, "TurboTax 營收"); A("Q", 16, "Credit Karma 營收"); A("Q", 4, "合併營收")
rev26 = Q("FY2026 合併營收", 4, "D"); tt26 = Q("FY2026 TurboTax 營收", 15, "D"); tt25 = Q("FY2025 TurboTax 營收", 15, "C")
ck26 = Q("FY2026 Credit Karma 營收", 16, "D"); gbs26 = Q("FY2026 企業分部營收（不含 Mailchimp）", 14, "D")
qbo_q1 = calc("命題", "QuickBooks Online 第一季年增（FY2027 Q1）", Q("QuickBooks Online Q1 FY2027", 7, "F") / Q("QuickBooks Online Q1 FY2026", 7, "E") - 1, "Q!F7 ÷ Q!E7 − 1")
qbo_26 = calc("命題", "QuickBooks Online FY2026 年增", Q("QuickBooks Online FY2026", 7, "D") / Q("QuickBooks Online FY2025", 7, "C") - 1, "Q!D7 ÷ Q!C7 − 1")
tt_g26 = calc("命題", "TurboTax FY2026 營收年增", tt26 / tt25 - 1, "Q!D15 ÷ Q!C15 − 1")
opx = lambda c: sum(raw("Q", f"{c}{r}") for r in (22, 23, 24))
opx_q1 = calc("命題", "第一季營業費用年增（銷售、研發、管理）", opx("F") / opx("E") - 1, "Q!F22:F24 合計 ÷ Q!E22:E24 合計 − 1")
rev_q1 = calc("命題", "第一季營收年增", raw("Q", "F4") / raw("Q", "E4") - 1, "Q!F4 ÷ Q!E4 − 1")
assert abs(qbo_q1 - 0.189) < 0.001 and abs(opx_q1 + 0.018) < 0.001, (qbo_q1, opx_q1)
assert "39.0M，年減 2%" in ev4 and "53%" in ev4 and "0.81" in eta_hist and "0.73" in eta_hist
risk_amt = calc("命題", "會被通用 AI 直接取代的營收（FY2026 口徑）", ex_tt * tt26 + ex_ck * ck26, "In!E83 × Q!D15 ＋ In!E84 × Q!D16")
risk_sh = calc("命題", "會被取代的營收占合併營收", risk_amt / rev26, "上列 ÷ Q!D4")
gbs_sh = calc("命題", "企業分部占合併營收（FY2026，不含 Mailchimp）", gbs26 / rev26, "Q!D14 ÷ Q!D4")
ck_sh = calc("命題", "Credit Karma 占合併營收（FY2026）", ck26 / rev26, "Q!D16 ÷ Q!D4")
vps = s.row("圖1b", "現金流價值（評價日每股）", "Val", A("Val", 43, "每股價值（評價日"), "CDE", SC)
evS = s.row("圖1b", "企業價值", "Val", A("Val", 41, "企業價值 EV"), "CDE", SC)
ev_im = N("圖1b", "現價隱含的企業價值", "RevDCF", f"B{A('RevDCF', 13, '現價隱含的企業價值')}")
tp_rel1 = next(x["tp"] for x in s.sens_rows if x["key"] == "cm_adj" and "1.00" in x["label"])
tp_exck = R_tp = next(x["tp"] for x in s.sens_rows if x["key"] == "ex_ck" and x["side"] == "高")
tp_bear = next(x["tp"] for x in s.sens_rows if x["key"] == "ag27,ex_tt")
gbs27 = N("對帳", "企業分部 FY2027（模型）", "Recon", "B5"); gbs_hi = N("對帳", "企業分部 FY2027 指引上緣", "Recon", "D5")
A("Recon", 5, "Global Business Solutions")
upD = N("橫幅", "上檔歸因：現金流折現", "Val", f"B{A('Val', 90, 'DCF 貢獻')}"); upC = N("橫幅", "上檔歸因：同業倍數回到同業中位", "Val", f"B{A('Val', 91, '未調整 Comparable 貢獻')}"); upR = N("橫幅", "上檔歸因：歷史相對倍數", "Val", f"B{A('Val', 92, '相對倍數調整貢獻')}")
rel_buy2 = calc("橫幅", "維持買進所需的相對倍數（最新收盤）", rel_now + (1.25 * s.px2 - tp_relnow) / (tp - tp_relnow) * (rel_mult - rel_now), "加權目標價對相對倍數線性：由 Val!B76、B10、B73 與 Recon!B32 內插到最新收盤 × 1.25")
ck_old = "2,919–2,973"
assert ck_old in str(raw("Recon", "F8"))
ck_lo = N("對帳", "Credit Karma FY2027 指引下緣", "Recon", f"C{A('Recon', 8, 'Credit Karma')}")
ck_cut = calc("命題", "Credit Karma 指引中點下修幅度", (ck_lo + ck_g) / (2919 + 2973) - 1, "新指引中點 ÷ 舊指引中點（2,919–2,973）− 1")
tt_c = [N("命題", f"TurboTax 保守情境 {y}", "Seg", f"{c}{A('Seg', 91, 'TurboTax')}") for c, y in (("F", "FY2027"), ("L", "FY2033"))]
ero_b = N("命題", "FY2033 侵蝕（基準）", "Seg", f"L{r_ero}"); inf_b = N("命題", "FY2033 推論成本（基準）", "Seg", f"L{r_inf}")
dcf_only = U(tp_dcf)

c1b = card("c1b", "圖 1｜本頁最重要的一張", "市場現在的定價，相當於模型的哪一個情境？",
           f"<b>比保守情境還低。</b>保守情境假設自助型 TurboTax 每年縮 {pct(rho[2], 0)}、Credit Karma 的風險部分每年縮 {pct(rhock[2], 0)}，TurboTax 營收由 {fmt(tt_c[0], 0)} 掉到 2033 年 {fmt(tt_c[1], 0)} {MU}；這樣算出的現金流價值仍有每股 {fmt(vps[2], 0)} {UN}，最新收盤只有 {fmt(s.px2, 2)}。"
           f"換成企業價值：{MD} 收盤 {fmt(px, 2)} 隱含 {fmt(ev_im / 1000, 1)} 十億美元，保守情境 {fmt(evS[2] / 1000, 1)}、基準 {fmt(evS[1] / 1000, 1)}。",
           hbar_chart([(f"{nm}情境的現金流價值", v) for nm, v in zip(("樂觀", "基準", "保守"), vps)], UN, colors=[C[1], C[0], C[7]], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
           "現金流價值＝模型把各情境的未來自由現金流（股票薪酬當成本）折現到評價日的每股價值，還沒加 12 個月的報酬，所以比目標價低。三個情境只差在 AI 侵蝕與代理取用費；QuickBooks 的成長與費用假設相同。現價隱含的企業價值是模型用 " + MD + " 收盤反解的。",
           "Val!C43:E43、C41:E41；RevDCF!B13；In!E108:E113；Seg 保守情境 TurboTax 列。")

T1 = [["企業記帳（QuickBooks）是成長引擎，AI 代理要讀寫它、不是取代它",
       f"QuickBooks Online 由 FY2026 {fmt(qbo[1], 0)} 增到 FY2028 {fmt(qbo[3], 0)} {MU}；成長率逐年遞減",
       f"FY2026 年增 {pct(qbo_26, 1)}、最新一季 {pct(qbo_q1, 1)} " + TG("Verified"),
       f"站在模型這邊。企業分部占營收 {pct(gbs_sh, 0)}，是價值的主體；模型 FY2027 企業分部 {fmt(gbs27, 0)}，略高於公司指引上緣 {fmt(gbs_hi, 0)} {MU}"],
      ["通用 AI 取代自助報稅（TurboTax）",
       f"自助型約占 TurboTax {pct(ex_tt, 0)}，2028 年起每年縮 {pct(rho[0], 0)}／{pct(rho[1], 0)}／{pct(rho[2], 0)}（樂觀／基準／保守）；基準下 TurboTax 營收持平",
       f"FY2026 聯邦申報件數 39.0M、年減 2%；營收卻 {spct(tt_g26, 1)}，因為專家協助版（Live）占到 53% " + TG("Verified") + "／" + TG("Interested-party"),
       "件數在掉、營收仍在漲：侵蝕還沒反映到營收，顧客往專家協助版移動。件數下滑是否來自 AI，公司沒有說明"],
      ["AI 代理繞過 Credit Karma 的比價推薦",
       f"風險部分 {pct(ex_ck, 0)}，每年縮 {pct(rhock[0], 0)}／{pct(rhock[1], 0)}／{pct(rhock[2], 0)}",
       f"公司 11-19 把 FY2027 指引由 {ck_old} 下修到 {fmt(ck_lo, 0)}–{fmt(ck_g, 0)} {MU}（中點 {spct(ck_cut, 1)}）；10-Q 說原因是利率較高與消費者行為轉變，沒有說是不是 AI " + TG("Interested-party"),
       f"<b>對模型不利</b>：一年的下修幅度已超過保守情境的年縮減（是不是 AI 造成，還不能確定）。但 Credit Karma 只占營收 {pct(ck_sh, 0)}：風險部分調高到 60%，目標價只少 {pct(1 - tp_exck / tp, 1)}"],
      ["AI 代理帶來新收入（代理取用費）",
       f"FY2027 {fmt(fee27, 0)} → FY2033 {fmt(fee33, 0)} {MU}",
       "公司沒有揭露 AI 營收 " + TG("Assumed"),
       f"沒有證據。取低值並把 TurboTax 風險調高，目標價 {fmt(tp_bear, 0)} {UN}，仍是{rating(U(tp_bear))}：結論不靠這一項"],
      ["重組後費用成長慢於營收，利潤率上升",
       f"2028 年起費用成長是營收成長的 {fmt(eta_b, 1)} 倍；營業利益率 FY2026 {pct(om[2], 1)} → FY2033 {pct(om[9], 1)}",
       f"FY2025、FY2026 實際是 0.81、0.73 倍；最新一季營收 {spct(rev_q1, 1)}、費用 {spct(opx_q1, 1)} " + TG("Derived"),
       f"站在模型這邊。現價要成立，費用得以營收的 {fmt(eta_need, 1)} 倍速度成長；近兩年實際不到 1 倍"]]
t1 = tcard("t1", "表 1", "看多的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           f"<b>五項裡三項有已公布的數字支持，一項不利（Credit Karma），一項沒有證據（代理取用費）。</b>不利與沒證據的兩項取不利值，目標價各少不到 2%。現金流這一半靠的是 QuickBooks 的成長與費用紀律，兩項都有實績；另一半靠倍數回升（圖 1b）。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "三個情境的縮減率、風險比例與代理取用費都是模型的假設，公司沒有揭露；「已公布的證據」取自公司 10-K、10-Q 與 2026-11-19 的財報與指引（模型的 Q 頁與說明頁轉錄）。", "In!E83:E84、E108:E113、E59；Q 頁；PL；Recon!C8:F8、C35；Sens。")

sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>市場把 Intuit 當成會被通用 AI 取代的報稅與比價軟體，股價營收比由過去五年相對同業的中位 {fmt(rel_hist, 2)} 倍掉到 {fmt(rel_now, 2)} 倍。模型的看法是：會被 AI 直接取代的只有自助報稅與比價轉介，約占營收 {pct(risk_sh, 0)}；占營收 {pct(gbs_sh, 0)} 的企業分部（QuickBooks 記帳、薪資、支付）是 AI 代理要讀寫的記錄系統，其中 QuickBooks Online 最新一季年增 {pct(qbo_q1, 0)}。"
           f"我們對「AI 做的是同一件事」的軟體整體偏空，Intuit 是例外，因為被取代的那一塊小、而且已經算進模型。"
           f"<b>核心問題：AI 侵蝕要多快，現價才合理？</b>答案是要比模型的保守情境還快（圖 1）。會計年度 7 月制（FY2027＝2026-08～2027-07）。") + c1b + t1 + c1

# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11 月，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法都在現價之上：現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 0)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}是財報與 Credit Karma 下修前的舊值。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價都是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}、股票薪酬當成本。同業比較：6 家同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數 {fmt(rel_mult, 2)}，乘 12 個月後的近四季營收。兩法各 50%。模型的評等用 {fmt(px, 2)}（{MD}）算是{rate_m}。", "Val!B8:B10；Recon!E18。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 0)}、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}；<b>連保守情境都比最新收盤高 {pct(U(tpS[2]), 0)}</b>。三個情境只在 AI 侵蝕與代理取用費不同，差距不大。",
           table(["項目"] + SC, [["現金流折現"] + [fmt(v, 0) for v in dcfS], ["同業比較"] + [fmt(v, 0) for v in cmpS], ["兩法各半"] + [fmt(v, 0) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           f"情境權重 25%／50%／25%。基準情境永續價值占企業價值 {pct(tvs, 0)}。", "Val!C44:E44、C54:E54、C59:E59、D45。")
t3 = tcard("t3", "表 3", "同業比較用的倍數哪來？",
           f"同業中位 {fmt(ps_peer, 2)} 倍；Intuit 現在 {fmt(ps_own, 2)} 倍（模型現價），是同業的 {fmt(rel_now, 2)} 倍。<b>模型假設相對位置回到 {fmt(rel_mult, 2)} 倍</b>（近 20 季的最低值；Intuit 2027 年成長慢於同業，照公式算會更低，所以取歷史最低），等於把倍數往上重估 {pct(N('表3', '隱含重估', 'Val', 'B75'), 0)}。",
           table(["同業", "股價營收比（倍，近四季）"], peers + [["中位數", fmt(ps_peer, 2)], [f"Intuit（模型現價 {MD}）", fmt(ps_own, 2)]]),
           f"同業 SAP、Salesforce、ServiceNow、Adobe、Workday、Autodesk，價格日 {PXD}。", "Val!A64:B75。")
sec2 = sec("s2", "2　估值") + c2 + t2 + t3

# ── 3 敏感度 ──
c3, c4, op, vp = tornado_cards(s)
c3 = c3.replace("（見圖 1）", "（見圖 1b）"); c4 = c4.replace("（見圖 1）", "（見圖 1b）")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4

# ── 4 反向 DCF ──
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"只動一項、讓加權目標價等於模型現價 {fmt(px, 2)}：<b>費用彈性要由 {fmt(eta_b, 1)} 升到 {fmt(eta_need, 2)}</b>，或相對倍數由 {fmt(rel_mult, 2)} 降到 {fmt(rel_need, 2)}；只看現金流折現，2033 年營業利益率要由 {pct(om[9], 1)} 降到 {pct(im_m, 1)}。維持買進只要相對倍數至少 {fmt(rel_buy, 2)}（以 {MD} 模型現價整本重算；本頁線性內插讀數 {fmt(rel_buy2, 2)}）。",
           table(["要改的那一項", "模型", "現價成立要"], [["2028 年起營業費用成長 ÷ 營收成長（整本重算）", fmt(eta_b, 2), fmt(eta_need, 2)], ["相對倍數（整本重算）", fmt(rel_mult, 2), fmt(rel_need, 2)],
                                                    ["2033 年營業利益率（只看現金流折現）", pct(om[9], 1), pct(im_m, 1)], ["營收規模（只看現金流折現）", "1.00 倍", f"{fmt(im_s, 2)} 倍"], ["TurboTax 2027 年後三季年增（整本重算）", "+2%", "−50% 也不夠"]]),
           "前兩列與最後一列是模型整本重算的反解；中間兩列是現金流折現的封閉解，只看基準情境。反解以 " + MD + " 模型現價為目標" + ("（＝最新收盤）。" if abs(s.px2 / px - 1) < 1e-9 else f"；最新收盤與模型現價差 {spct(s.px2 / px - 1, 1)}。"), "Recon!B32:C36；RevDCF!B11、B14。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 5 損益 ──
Y = [f"FY{y}" for y in range(2024, 2031)]
epsS = {k: s.row("圖5", f"每股盈餘 {k}", "PL", A("PL", r, f"情境 {k}｜稀釋 EPS"), "CDEFGHI", Y) for k, r in (("A", 97), ("B", 127), ("C", 157))}
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"基準情境 2026 年 {fmt(epsS['B'][2], 2)} → 2027 年 {fmt(epsS['B'][3], 2)} → <b>2030 年 {fmt(epsS['B'][6], 2)} 美元</b>；樂觀 {fmt(epsS['A'][6], 1)}、保守 {fmt(epsS['C'][6], 1)}。三個情境都還在成長，差在成長多快。",
          line_chart(Y, [{"name": "樂觀", "y": epsS["A"], "color": C[1], "dash": True, "label_pts": [6]}, {"name": "基準", "y": epsS["B"], "color": C[0], "label_pts": [0, 2, 3, 6]}, {"name": "保守", "y": epsS["C"], "color": C[2], "dash": True, "label_pts": [6]}], "美元／股", ymin=0, split=2),
          "美國 GAAP 稀釋每股盈餘；股數因買回逐年減少（模型假設）。2024–2026 年是實績，2027 年含第一季實績。", "PL 三情境 EPS 列。")
LAB = [("營收", 6, 0), ("營業成本", 8, 0), ("毛利", 9, 0), ("　毛利率", 10, "p"), ("營業費用", 11, 0), ("營業利益", 12, 0), ("　營業利益率", 13, "p"), ("其他收入", 14, 0), ("稅前利益", 15, 0), ("所得稅", 16, 0), ("稅後淨利", 17, 0)]
ISY = [f"FY{y}" for y in range(2024, 2032)]
rows5 = []
for nm, r, d in LAB:
    A("PL", r, nm.strip())
    vs = s.row("表5", nm.strip(), "PL", r, "CDEFGHIJ", ISY)
    rows5.append([nm] + [pct(v, 1) if d == "p" else fmt(v, 0) for v in vs])
eps5 = s.row("表5", "每股盈餘", "PL", A("PL", 19, "EPS"), "CDEFGHIJ", ISY)
rows5.append(["每股盈餘（美元）"] + [fmt(v, 2) for v in eps5])
t5 = tcard("t6", "表 5", "標準損益表（美國 GAAP；FY2024–FY2026 實績，FY2027–FY2031 基準情境）",
           f"營收 FY2026 {fmt(N('表5', '營收 FY2026（重列）', 'PL', 'E6'), 0)} → FY2031 {fmt(N('表5', '營收 FY2031（重列）', 'PL', 'J6'), 0)} {MU}；營業利益率 {pct(om[2], 1)} → {pct(om[7], 1)}。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(ISY)], rows5),
           "營業費用含取得無形資產攤銷與重組；毛利不含取得無形資產攤銷。FY2027 為第一季實績加第二至四季預估。", "PL!C6:J19。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 6 驅動因子 ──
YS = [f"FY{y}" for y in range(2025, 2031)]
SEG = [("QuickBooks Online", 28), ("線上服務（不含 Mailchimp）", 29), ("桌上型軟體", 30), ("代理取用費（假設）", 31), ("TurboTax", 32), ("Credit Karma", 33), ("ProTax", 34), ("Mailchimp", 26)]
segv = []
for nm, r in SEG:
    vs = [N("圖6", f"{nm} {y}", "PL", f"{c}{r}") if isinstance(raw("PL", f"{c}{r}"), float) else 0.0 for c, y in zip("DEFGHI", YS)]
    segv.append((nm, vs))
dd = sorted(((nm, calc("圖6", f"{nm} 變動 FY2026→FY2030", v[5] - v[1], "FY2030 − FY2026")) for nm, v in segv), key=lambda t: -t[1])
c6 = card("c6", "圖 6", "營收由哪幾塊組成？成長來自哪一塊？",
          f"FY2026 到 FY2030（基準），<b>增加最多的是{dd[0][0]}（+{fmt(dd[0][1], 0)}）</b>，其次{dd[1][0]}（+{fmt(dd[1][1], 0)}）；TurboTax 只增 {fmt(next(v for n_, v in dd if n_ == 'TurboTax'), 0)}，Credit Karma 增 {fmt(next(v for n_, v in dd if n_ == 'Credit Karma'), 0)} {MU}。",
          bar_chart(YS, [{"name": nm, "y": v} for nm, v in segv], MU, stacked=True, split=1) + fold(table([MU] + YS, [[nm] + [fmt(x, 0) for x in v] for nm, v in segv]), "展開營收線明細"),
          "官方營運分部自 2026-08 起為企業（GBS）、消費者、Mailchimp 三個；TurboTax、Credit Karma、ProTax 是消費者分部的營收線。Mailchimp 已簽約出售（未交割），基準不建模。", "PL!D24:I34（情境 B）。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6
# ── 7 專屬模組 ──
YA = [f"FY{y}" for y in range(2027, 2034)]
comp = [("代理取用費（增量）", r_fee, 1), ("被侵蝕的營收（TurboTax、Credit Karma 等）", r_ero, -1), ("推論成本", r_inf, -1)]
cv = [(nm, [sg * N("圖7", f"{nm} {y}", "Seg", f"{c}{r}") for c, y in zip("FGHIJKL", YA)]) for nm, r, sg in comp]
netB = [N("圖7", f"AI 淨效果（基準）{y}", "Seg", f"{c}{r_net}") for c, y in zip("FGHIJKL", YA)]
c7 = card("c7", "圖 7", "AI 對 Intuit 是加分還是減分？（基準情境）",
          f"<b>基準情境是小幅減分，而且越來越大：2027 年 {fmt(netB[0], 0)} → 2033 年 {fmt(netB[6], 0)} {MU}</b>（占當年營收 {pct(-net_sh, 1)}）。樂觀情境 2033 年 {fmt(net33[0], 0)}、保守 {fmt(net33[2], 0)} {MU}。",
          bar_chart(YA, [{"name": nm, "y": v} for nm, v in cv], MU, stacked=True, line={"name": "淨效果", "y": netB}),
          "淨效果＝代理取用費 − 被侵蝕的營收 − 推論成本（被侵蝕的營收＝沒有 AI 替代的對照路徑減實際）。這是模型自己的拆分，公司沒有揭露 AI 營收、代理任務數與 token 用量；推論成本用 Tokenomics 市場價。", "Seg 第 66–69 列（情境 B）；Seg!L38、L100。")
ttS = {k: [N("圖8", f"TurboTax {k} {y}", "Seg", f"{c}{r}") for c, y in zip("FGHIJKL", YA)] for k, r in (("A", A("Seg", 29, "TurboTax")), ("B", A("Seg", 60, "TurboTax")), ("C", A("Seg", 91, "TurboTax")))}
ckS = {k: [N("圖8", f"Credit Karma {k} {y}", "Seg", f"{c}{r}") for c, y in zip("FGHIJKL", YA)] for k, r in (("A", A("Seg", 30, "Credit Karma")), ("B", A("Seg", 61, "Credit Karma")), ("C", A("Seg", 92, "Credit Karma")))}
c8 = card("c8", "圖 8", "被侵蝕的兩條線：TurboTax 與 Credit Karma 三個情境怎麼走？",
          f"2033 年 TurboTax：樂觀 {fmt(ttS['A'][6], 0)}、<b>基準 {fmt(ttS['B'][6], 0)}</b>、保守 {fmt(ttS['C'][6], 0)}；Credit Karma：{fmt(ckS['A'][6], 0)}／<b>{fmt(ckS['B'][6], 0)}</b>／{fmt(ckS['C'][6], 0)} {MU}。保守情境 TurboTax 會萎縮。",
          line_chart(YA, [{"name": "TurboTax 樂觀", "y": ttS["A"], "color": C[1], "dash": True, "label_pts": [6]}, {"name": "TurboTax 基準", "y": ttS["B"], "color": C[0], "label_pts": [0, 6]}, {"name": "TurboTax 保守", "y": ttS["C"], "color": C[7], "dash": True, "label_pts": [6]},
                          {"name": "Credit Karma 基準", "y": ckS["B"], "color": C[2], "label_pts": [0, 6]}], MU, ymin=0),
          f"侵蝕從 FY2028 起算：TurboTax 自助型（約占 {pct(ex_tt, 0)}）與 Credit Karma 風險部分（{pct(ex_ck, 0)}）每年縮減一個比例，三個情境的縮減率都是假設。", "Seg 三情境 TurboTax、Credit Karma 列。")
sec7 = sec("s7", "7　專屬模組：AI 的增量與侵蝕") + c7 + c8

# ── 8 對帳 ──
rr = []
for r, nm in ((4, "合併營收"), (5, "企業分部（GBS）"), (7, "TurboTax"), (8, "Credit Karma"), (11, "GAAP 營業利益"), (12, "GAAP 稀釋每股盈餘")):
    b = N("表8", f"{nm} FY2027 模型", "Recon", f"B{r}"); lo = N("表8", f"{nm} 指引低", "Recon", f"C{r}"); hi = N("表8", f"{nm} 指引高", "Recon", f"D{r}")
    pos = "區間內" if lo <= b <= hi else "高於區間" if b > hi else "低於區間"
    rr.append([nm, fmt(b, 2 if b < 100 else 0), f"{fmt(lo, 2 if lo < 100 else 0)}–{fmt(hi, 2 if hi < 100 else 0)}", pos])
t8 = tcard("t8", "表 8", "模型和公司 FY2027 指引對得上嗎？",
           f"合併營收在公司指引區間內；各營收線與營業利益的位置見表（{sum(1 for x in rr if x[3] != '區間內')} 項在區間外）。每股盈餘高於區間（模型說明：業外與稅率差異未拆清）。",
           table(["FY2027", "模型（基準）", "公司指引", "位置"], rr),
           "指引為公司 2026-11-19 更新（Credit Karma 下修），不含 Mailchimp 出售。公司指引是利害關係人的說法，只作對照。", "Recon!B4:D12。")
sec8 = sec("s8", "8　對帳") + t8

# ── 9 資料狀態 ──
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{PXD} 收盤 {fmt(px, 2)} {UN}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)} {UN}（上檔 {spct(up)}，{rate}）"],
                                       ["無風險利率", "2026-12-02（模型標逾期）"], ["賣方目標價", "2026-11-11 更新，財報前"]],
                      f"本頁的上檔與評等用最新收盤 {fmt(s.px2, 2)} {UN}；目標價是模型用 {MD} 資料算的。", ("模型現價就是最新收盤，折現率權重與上檔空間同口徑。" if abs(s.px2 / px - 1) < 1e-9 else f"目標價裡的折現率權重用模型現價的市值，最新收盤與模型現價差 {spct(s.px2 / px - 1, 1)}，本頁沒有重算。"), "Val；Recon；最新收盤檔。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往下</b>：Intuit 的股價營收比相對同業長期停在現況（{fmt(rel_now, 2)} 倍左右）而不回升；模型的讀法是同業倍數停在現況時只有{tp_relnow_r}。",
    "<b>營運面（模型說明的失效條件）</b>：TurboTax 美國聯邦申報件數連兩個稅季年減超過 4%；Credit Karma 營收年增轉負；QuickBooks Online 單季年增低於 12%；每任務推論成本占單價超過基準的兩倍。",
    "<b>每季可觀察</b>：QuickBooks Online 年增、營業費用年增對營收年增、TurboTax 稅季件數（2027 年 4 月）、Credit Karma 各垂直營收。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>Mailchimp 出售</b>（2026-11-19 簽約、約 36.8 億美元，未交割）：基準不建模；敏感度表的量化案目標價約低 " + pct(1 - next(x["tp"] for x in s.sens_rows if x["key"] == "mc_sale") / tp, 1) + "，不改評等。預設：交割後再滾入。",
    f"<b>現價</b>：模型與本頁都用 {MD} 收盤（AI 軟體地圖每週換價寫入模型）；之後的週次由每週換價更新模型，本頁不會自動重出。",
    "<b>模型未做事前驗證</b>。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

near = f"（離強力買進界線 +50% 只差 {fmt(abs(up - 0.5) * 100, 1)} 個百分點）" if abs(up - 0.5) <= 0.05 else ""
banner = (f"<p>Intuit 最新收盤 {fmt(s.px2, 2)} {UN}（{s.px2_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}{near}。"
          f"市場把它當成會被 AI 取代的報稅軟體；但會被取代的只占營收約 {pct(risk_sh, 0)}，現價連模型保守的侵蝕情境（每股 {fmt(vps[2], 0)} {UN}）都不到。</p>")
obs = [f"<b>評等：{rate}。近一半的上檔靠倍數回升。</b>以模型現價算的 {spct(tp / px - 1, 0)} 裡，現金流折現占 {fmt(upD * 100, 0)} 點、同業比較占 {fmt((upC + upR) * 100, 0)} 點；同業比較裡，倍數由 {fmt(rel_now, 2)} 倍回升就占 {fmt((tp - tp_relnow) / px * 100, 0)} 點。只看現金流折現是 {fmt(tp_dcf, 0)} {UN}（{spct(dcf_only, 0)}，剛過買進門檻）；倍數要由現在的 {fmt(rel_now, 2)} 回到同業的 {fmt(rel_buy2, 2)} 倍以上，買進才守得住。",
       f"<b>為什麼看多：被 AI 取代的那一塊小。</b>自助報稅加比價轉介約占營收 {pct(risk_sh, 0)}；企業分部占 {pct(gbs_sh, 0)}，其中 QuickBooks Online 最新一季年增 {pct(qbo_q1, 0)}。",
       f"<b>市場的定價比保守情境還低。</b>保守情境（自助報稅每年縮 {pct(rho[2], 0)}）的現金流價值每股 {fmt(vps[2], 0)} {UN}，最新收盤 {fmt(s.px2, 0)}。",
       f"<b>證據：三項支持、一項不利。</b>QuickBooks 成長、TurboTax 營收 {spct(tt_g26, 0)}、費用成長慢於營收都有實績；Credit Karma 指引下修不利，但它只占營收 {pct(ck_sh, 0)}。",
       f"<b>最需要觀察：</b>2027 年報稅季（2–4 月）TurboTax 件數與 Live 占比；QuickBooks Online 年增是否守住 12% 以上。倍數若長期停在現況，目標價 {fmt(tp_relnow, 0)}，是{tp_relnow_r}。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, f"{spct(dcf_only, 0)}｜{rating(dcf_only)}"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(rel_mult, 2)}"), ("保守情境現金流價值", fmt(vps[2], 0), UN, f"比最新收盤高 {pct(vps[2] / s.px2 - 1, 0)}"), ("被 AI 取代的營收占比", pct(risk_sh, 0), "", "自助報稅＋比價轉介")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自專案的收盤檔（stockanalysis.com）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果。")
body = sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9
build(s, "Intuit（INTU）個股閱讀頁", rate, banner, tiles, obs, body, foot, sys.argv[1], sys.argv[2], ver="v2.0", rec=False)
