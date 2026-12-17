"""Adobe（ADBE）個股閱讀頁 v1.0。用法：python3 adobe.py 輸出.html 清單.json（在 company-models 根目錄的相對路徑讀模型）。
版面照 Intuit v2.0 樣板：論述放在橫幅、重點觀察、命題與核心問題（圖 1、表 1），不另設推薦論述段。"""
import sys, re
from swp import *

P = "Adobe"
s = S(P, "software_ai/adobe/dist/*Adobe個股模型_v*.xlsx", "美元", "百萬美元", 201.28, "2026-12-16",
      "stockanalysis.com 歷史頁 ADBE 收盤（2026-12-17 抓取）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "模型現價（2026-12-11）", "Val", f"B{A('Val', 9, '現價')}")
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
ps_peer = N("估值", "同業中位股價營收比", "Recon", f"B{A('Recon', 50, '同業中位 P/S')}")
rel_now = N("估值", "Adobe 現行股價營收比 ÷ 同業中位（模型現價）", "Recon", f"B{A('Recon', 51, 'ADBE 現行 P/S 相對值')}")
rel_mult = N("估值", "模型用的相對倍數係數", "Recon", f"C{A('Recon', 51, 'ADBE 現行 P/S 相對值')}")
ps_use = N("估值", "採用的股價營收比", "Val", f"C{A('Val', 83, '採用 P/S')}")
pe_now = N("估值", "現價 ÷ 12 個月後非 GAAP 每股盈餘（模型現價）", "Val", f"B{A('Val', 37, '現價隱含 P/E')}")
tp_sbc = N("估值", "現金流折現（股票薪酬加回）目標價", "Val", f"B{A('Val', 35, '對照：DCF（股票薪酬加回）目標價')}")

# 反向 DCF 與反解
om_imp = N("表4", "現價隱含 FY2028–32 營業利益率", "RevDCF", f"B{A('RevDCF', 27, '現價隱含的營業利益率')}")
om_mod = N("表4", "模型 FY2028–32 等效營業利益率", "RevDCF", f"B{A('RevDCF', 26, '模型：基準的等效營業利益率')}")
rev_k = N("表4", "現價隱含的營收倍數（模型＝1）", "RevDCF", f"B{A('RevDCF', 32, '現價隱含的營收倍數')}")
g28_imp = N("表4", "現價隱含 FY2028 營收年增", "RevDCF", f"B{A('RevDCF', 35, '現價隱含的 FY2028 營收年增率')}")
g28_mod = N("表4", "模型 FY2028 營收年增", "RevDCF", f"B{A('RevDCF', 36, '模型：FY2028 營收年增率')}")
rel_need = N("表4", "現價成立所需的相對倍數係數", "Recon", f"B{A('Recon', 25, '反解值：使加權目標價＝現價')}")
rel_buy = N("表4", "買進界線所需的相對倍數係數", "Recon", f"B{A('Recon', 29, '評等界線 +25%')}")

# 命題模組：席位侵蝕與 AI-first（三情境）
Y = [f"FY{y}" for y in range(2026, 2033)]
ero_c = [N("表1", f"CMP 席位年侵蝕 {n}", "Thesis", f"G{A('Thesis', r, 'CMP 席位被生成式工具取代的年侵蝕')}") for n, r in zip(SC, (18, 58, 98))]
ero_b = [N("表1", f"BP&C 席位年侵蝕 {n}", "Thesis", f"G{A('Thesis', r, 'BP&C 席位被取代的年侵蝕')}") for n, r in zip(SC, (25, 65, 105))]
arrB = s.row("圖6", "AI-first ARR（基準）", "Thesis", A("Thesis", 70, "AI-first ARR"), "FGHIJKL", Y)
arrC = s.row("圖6", "AI-first ARR（保守）", "Thesis", A("Thesis", 110, "AI-first ARR"), "FGHIJKL", Y)
arrA = s.row("圖6", "AI-first ARR（樂觀）", "Thesis", A("Thesis", 30, "AI-first ARR"), "FGHIJKL", Y)
ai_add = s.row("表1", "FY2032 AI-first 營收", "Recon", A("Recon", 55, "AI 增量：AI-first 營收"), "BCD", SC)
ai_ero = s.row("表1", "FY2032 席位被取代的營收損失", "Recon", A("Recon", 56, "AI 侵蝕：席位被取代的營收損失"), "BCD", SC)
ai_net = s.row("表1", "FY2032 AI 淨效果", "Recon", A("Recon", 58, "AI 淨效果"), "BCD", SC)
inf_sh = N("表1", "推論成本占非 GAAP 營業成本（基準 FY2032）", "Recon", f"C{A('Recon', 61, '推論成本占非 GAAP 營業成本')}")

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

# 已公布（Hist 頁）
A("Hist", 9, "營收合計"); A("Hist", 15, "營業利益（GAAP）"); A("Hist", 3, "創意與行銷專業人士（CMP）訂閱營收"); A("Hist", 4, "商務專業人士與消費者（BP&C）訂閱營收")
assert str(raw("Hist", "F2")) == "9M25" and str(raw("Hist", "G2")) == "9M26"
h = {k: (N("證據", f"{nm} 9M FY2025", "Hist", f"F{r}"), N("證據", f"{nm} 9M FY2026", "Hist", f"G{r}")) for k, nm, r in (("rev", "營收", 9), ("oi", "GAAP 營業利益", 15), ("cmp", "CMP 訂閱", 3), ("bpc", "BP&C 訂閱", 4))}
hg = {k: calc("證據", f"{k} 前三季年增", v[1] / v[0] - 1, "Hist!G ÷ F − 1") for k, v in h.items()}
arr26 = arrB[0]

# 12-09 已公布、模型還沒滾入的第四季財報與 FY2027 指引（公司新聞稿；SEC 8-K 附件 99.1）
SRC8K = "Adobe 2026-12-09 新聞稿（SEC 8-K 附件 99.1，sec.gov/Archives/edgar/data/796343/000079634326000177/adbeex991q426.htm）"
X = lambda fig, lab, v: reg(P, fig, lab, v, SRC8K)
a_rev26 = X("新證據", "FY2026 營收實績", 26640.0); a_q4 = X("新證據", "Q4 FY2026 營收實績", 6870.0)
a_neps26 = X("新證據", "FY2026 非 GAAP 每股盈餘實績", 24.52); a_eps26 = X("新證據", "FY2026 GAAP 每股盈餘實績", 18.27)
gd_lo = X("新證據", "FY2027 營收指引下限", 27900.0); gd_hi = X("新證據", "FY2027 營收指引上限", 28100.0); wk53 = X("新證據", "FY2027 多一週的營收貢獻（約）", 520.0)
gde_lo = X("新證據", "FY2027 非 GAAP 每股盈餘指引下限", 28.00); gde_hi = X("新證據", "FY2027 非 GAAP 每股盈餘指引上限", 28.20)
gd_arr = X("新證據", "FY2027 年底經常性收入成長指引（約）", 0.03); a_arrg = X("新證據", "FY2026 年底經常性收入年增", 0.095)
a_cre_q4 = X("新證據", "Q4 創意（Creativity）訂閱營收年增", 0.06); a_cre_fy = X("新證據", "FY2026 創意訂閱營收年增", 0.09); a_cre = X("新證據", "FY2026 創意訂閱營收", 11890.0)
a_aif = X("新證據", "FY2026 AI-first 營收（超過）", 450.0)
c_q4 = X("新證據", "Q4 FY2026 訂閱營業成本", 681.0); c_q4p = X("新證據", "Q4 FY2025 訂閱營業成本", 522.0)
cg_q4 = calc("新證據", "Q4 訂閱營業成本年增", c_q4 / c_q4p - 1, "681 ÷ 522 − 1")
pe_gd = calc("新證據", "最新收盤 ÷ FY2027 非 GAAP 每股盈餘指引中點", s.px2 / ((gde_lo + gde_hi) / 2), "最新收盤 ÷ 指引中點")
gd_mid = calc("新證據", "FY2027 營收指引中點", (gd_lo + gd_hi) / 2, "（下限＋上限）÷ 2")
gd_52 = calc("新證據", "FY2027 營收指引中點（扣掉多一週）", gd_mid - wk53, "指引中點 − 多一週約 520")
g_gd = calc("新證據", "FY2027 指引年增（扣掉多一週）", gd_52 / a_rev26 - 1, "（指引中點 − 520）÷ FY2026 實績 − 1")
aif_m = N("新證據", "模型 FY2026 AI-first 營收（基準）", "Thesis", f"F{A('Thesis', 72, 'AI 增量：AI-first 營收')}")
d_B = calc("新證據", "模型基準 FY2027 營收 ÷ 指引中點 − 1", rev[4] / gd_mid - 1, "PL!G50 ÷ 指引中點 − 1")
d_C = calc("新證據", "模型保守 FY2027 營收 ÷ 指引中點 − 1", revC[2] / gd_mid - 1, "Thesis!G121 ÷ 指引中點 − 1")
d_B52 = calc("新證據", "模型基準 FY2027 營收 ÷ 指引中點（扣掉多一週）− 1", rev[4] / gd_52 - 1, "PL!G50 ÷（指引中點 − 520）− 1")
assert revC[2] > gd_mid and rev[4] > gd_mid

# 對帳
rr = []
for r, nm in ((5, "Q4 FY2026 營收"), (7, "FY2026 營收"), (9, "FY2026 非 GAAP 每股盈餘"), (11, "FY2027 營收（對賣方共識）"), (12, "FY2027 非 GAAP 每股盈餘（對賣方共識）")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); c = N("表8", f"{nm} 對照", "Recon", f"C{r}"); d = N("表8", f"{nm} 差", "Recon", f"D{r}")
    rr.append([nm, fmt(b, 2 if b < 100 else 0), fmt(c, 2 if c < 100 else 0), spct(d, 1)])
A("Recon", 5, "Q4 FY2026 營收"); A("Recon", 12, "FY2027 非 GAAP EPS")

# ── 敏感度 ──
s.sens()
byr = {x["r"]: x for x in s.sens_rows}
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
tp_rello = byr[R("rel_mult", "低")]["tp"]
tp_wdcf = byr[R("w_dcf", "高")]["tp"]
thesis_rows = [x for x in s.sens_rows if any(k in x["name"] for k in ("取代", "侵蝕", "AI-first"))]
worst_th = min(thesis_rows, key=lambda x: x["tp"]) if thesis_rows else None
picks = [("相對倍數係數取歷史低值", R("rel_mult", "低")), ("現金流折現權重調高", R("w_dcf", "高")), ("折現率 +1 點", R("wacc_adj", "高"))] + ([(short(worst_th["name"], 22) + "（最不利）", worst_th["r"])] if worst_th else [])
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
lowest = min(s.sens_rows, key=lambda x: x["tp"])
assert lowest["key"] == "rel_mult" and rating(U(lowest["tp"])) == "中立" and sum(1 for x in s.sens_rows if rating(U(x["tp"])) == "中立") == 1 and rating(U(tp_dcf)) == "買進"
rel_lo = float(re.search(r"＝([\d.]+)", str(raw("Sens", f"B{lowest['r']}"))).group(1))
cum_c = calc("表7", "保守情境 CMP 席位六年累積被取代", 1 - (1 - ero_c[2]) ** 6, "1 −（1 − Thesis!G98）^6")
c1 = card("c1", "圖 1c", "把關鍵假設換掉，評等會變嗎？（模型未更新）",
          f"<b>只有一個換法會掉到中立：相對倍數停在歷史低值（{fmt(rel_lo, 2)}，和現在的 {fmt(rel_now, 2)} 差不多），目標價 {fmt(lowest['tp'], 0)} {UN}（{spct(U(lowest['tp']))}），剛好在買進界線 +25% 之下。</b>其餘換法都在買進以上；只看現金流折現是 {fmt(tp_dcf, 0)}（{spct(U(tp_dcf), 0)}，買進）。{len(s.sens_rows)} 個換法裡，會改評等的有 {len(flips)} 個。上檔 {spct(up)} 離強力買進的界線 +50% 不遠，所以小幅變動就會在買進與強力買進之間換級。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價；評等用最新收盤 {fmt(s.px2, 2)} {UN} 算。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。", "Val!B8；Sens 頁各案。")

# ── 第 1 節：命題與核心問題 ──
ways = [("現金流折現：樂觀（取代慢、AI 放量）", dcfS[0]), ("現金流折現：基準", dcfS[1]), ("現金流折現：保守（取代快、AI 慢）", dcfS[2]), ("同業比較（股價營收比）", tp_cmp), ("模型目標價（兩法各半）", tp)]
dn_c = calc("圖1", "最新收盤相對保守情境現金流價值", s.px2 / dcfS[2] - 1, "最新收盤 ÷ Val!D73 − 1")
gways = [("模型：樂觀情境", revA[4]), ("模型：基準情境", rev[4]), ("模型：保守情境", revC[2]), ("公司指引中點（含多一週）", gd_mid), ("公司指引中點（扣掉多一週）", gd_52)]
cg = card("c0", "圖 1｜本頁最重要的一張", "公司 12-09 給的 FY2027 營收指引，落在模型的哪一個情境？",
          f"<b>比保守情境還低：指引 {fmt(gd_lo / 1000, 1)}–{fmt(gd_hi / 1000, 1)} 十億美元，模型保守情境 {fmt(revC[2] / 1000, 1)}、基準 {fmt(rev[4] / 1000, 1)}。</b>指引還含多出的一週（約 {fmt(wk53, 0)} {MU}）；扣掉後 FY2027 只成長約 {pct(g_gd, 0)}，模型基準是 {spct(g[3], 0)}。公司說創意訂閱營收 FY2027 大致持平。<b>模型還沒滾入這份指引，下面的目標價與評等是舊的，偏高。</b>",
          hbar_chart(gways, MU, colors=[C[1], C[0], C[7], "#ec4647", "#ec4647"], ml=280),
          "模型的 FY2027 營收是 52 週口徑、資料只到第三季；公司指引是 53 週口徑。指引是公司的說法（利害關係方），過去是否偏保守本頁沒有檢驗。", "PL!G13、G50；Thesis!G121；公司 2026-12-09 新聞稿。")
c0 = card("c0b", "圖 1b", "市場現在的定價，相當於（未更新的）模型哪一個情境？",
          f"<b>以還沒更新的模型看，比保守情境還低：最新收盤 {fmt(s.px2, 2)} {UN}，比保守情境的現金流價值 {fmt(dcfS[2], 0)} 低 {pct(-dn_c, 0)}。</b>保守情境已經假設創意軟體席位每年被生成式工具取代 {pct(ero_c[2], 1)}、AI 新產品成長很慢。以模型現價反解，現價等於假設 FY2028 營收比前一年少 {pct(-g28_imp, 0)}（模型 {spct(g28_mod, 0)}），或長期營業利益率只有 {pct(om_imp, 0)}（模型 {pct(om_mod, 0)}）。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=300),
          f"現金流折現是各情境 12 個月後的每股價值（股票薪酬當成本）。同業比較＝同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數係數 {fmt(rel_mult, 2)} × 12 個月後營收。反解用模型現價 {fmt(px, 2)}（12-11）；最新收盤更低，隱含的條件更悲觀。長條顏色＝該數字對最新收盤的評等。", "Val!B73:D73、B6:B8；RevDCF!B27、B35。")
T1 = [["① 市場怕的事是真的：生成式工具會取代一部分創意軟體席位",
       f"基準：CMP 席位每年被取代 {pct(ero_c[1], 1)}、BP&C {pct(ero_b[1], 1)}；到 FY2032 一年少收 {fmt(ai_ero[1], 0)} {MU}（保守情境 {fmt(ai_ero[2], 0)}）",
       f"開始看得到：第四季創意訂閱營收年增 {pct(a_cre_q4, 0)}（全年 {pct(a_cre_fy, 0)}）" + TG("Verified") + f"，公司預期 FY2027 持平、年底經常性收入只增約 {pct(gd_arr, 0)}（FY2026 {pct(a_arrg, 1)}）" + TG("Interested-party"),
       "營收面的跡象出現了，比模型基準快；席位數公司不揭露，是由營收推論"],
      ["② 但 Adobe 自己也在賣 AI：AI-first 產品補回一部分",
       f"AI-first 年度經常性收入 FY2026 底 {fmt(arr26, 0)} → FY2032 {fmt(arrB[6], 0)} {MU}（保守 {fmt(arrC[6], 0)}）；FY2032 AI 淨效果 基準 {fmt(ai_net[1], 0)}、保守 {fmt(ai_net[2], 0)} {MU}",
       f"公司說 FY2026 AI-first 營收「超過 {fmt(a_aif, 0)} {MU}」、年增超過三倍 " + TG("Interested-party") + f"；模型假設 {fmt(aif_m, 0)}（口徑不完全相同）；之後的成長率是假設 " + TG("Assumed"),
       "在長，但還小；補不補得回創意那一塊還沒有證據"],
      ["③ 現在賺的錢是真的，而且還在成長",
       f"FY2027 營收 {spct(g[3], 0)}（公司指引扣掉多一週約 {spct(g_gd, 0)}）、GAAP 營業利益率 {pct(om[4], 0)}；營收 FY2026–32 每年 {pct(cagr, 0)}（保守 {pct(cagrC, 0)}）",
       f"FY2026 全年營收 {fmt(a_rev26, 0)} {MU}（模型 {fmt(rev[3], 0)}）、非 GAAP 每股盈餘 {fmt(a_neps26, 2)}（模型 {fmt(neps[3], 2)}）" + TG("Verified") + f"；FY2027 每股盈餘指引 {fmt(gde_lo, 2)}–{fmt(gde_hi, 2)}（含多一週；模型 {fmt(neps[4], 2)}）" + TG("Interested-party"),
       "獲利是真的；成長比模型慢"],
      ["④ 市場的定價比模型的保守情境還低",
       f"保守情境現金流價值 {fmt(dcfS[2], 0)} {UN}；最新收盤是 FY2027 非 GAAP 每股盈餘的 {fmt(pe27, 1)} 倍（GAAP {fmt(pe27g, 1)} 倍）",
       f"現價隱含 FY2028 營收 {spct(g28_imp, 0)}；Adobe 的股價營收比是同業中位的 {fmt(rel_now, 2)} 倍 " + TG("Derived"),
       "方向仍在：現價隱含的比新指引悲觀得多；幅度要等模型更新"],
      ["⑤ 倍數：上檔有一半以上要靠市場把倍數還給它",
       f"同業比較假設相對倍數回到歷史的 {fmt(rel_mult, 2)}（現在 {fmt(rel_now, 2)}）" + TG("Analogy") + f"；停在歷史低值（約等於現在），目標價 {fmt(tp_rello, 0)}（{spct(U(tp_rello), 0)}，{rating(U(tp_rello))}）",
       f"只看現金流折現是 {fmt(tp_dcf, 0)} {UN}（{spct(U(tp_dcf), 0)}，{rating(U(tp_dcf))}），不靠倍數回升",
       "倍數不回來，舊模型就只到中立邊緣；成長下修後更需要重算"]]
t1 = tcard("t1", "表 1", "五個命題：模型怎麼設、12-09 公布的數字站在哪一邊？",
           f"<b>新數字站在市場那一邊的比較多。</b>①創意訂閱營收放慢得比模型基準快、②AI 新產品在長但還小、③成長比模型慢；只有④現價隱含的情境比新指引還悲觀很多，仍支持「便宜」。模型要先更新，才知道便宜多少。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           f"第四季與指引取自公司 2026-12-09 新聞稿，模型還沒滾入。前三季 CMP 訂閱年增 {spct(hg['cmp'], 0)} 含 2026-04 併入的 Semrush，不能直接當成席位沒有流失的證據。席位年侵蝕＝取代率 × 可被取代占比，和 AI-first 成長率在模型裡都是假設，三個情境各設一組。", "Thesis；Recon!B55:D58；Hist!F:G；PL；RevDCF；Sens。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>Adobe 賣創意軟體（Photoshop 等，CMP）與文件、消費者軟體（Acrobat 等，BP&C），按席位收訂閱費。市場擔心生成式 AI 讓人不再需要這些席位，股價跌到非 GAAP 每股盈餘的 {fmt(pe27, 0)} 倍。模型把這個擔心放進去了：三個情境都有席位被取代，保守情境每年 {pct(ero_c[2], 1)}。<b>核心問題：12-09 公布的新指引比模型的保守情境還低，現價還算便宜嗎？</b>方向上仍是（現價隱含 FY2028 起的營收只有舊模型的 {fmt(rev_k, 2)} 倍，新指引的 FY2027 只比舊模型基準低 {pct(d_B52 / (1 + d_B52), 0)}），但模型的目標價偏高，要先更新（圖 1）。會計年度到 11 月底（FY2026＝2025-12～2026-11）。") + cg + c0 + t1 + c1

# ── 第 2 節：估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法加權（主要目標價）", tp), ("賣方平均目標價（只對照）", cons)]
c2 = card("c2", "圖 2", "幾個目標價對最新收盤，各在哪裡？",
          f"（模型未更新，數字偏高。）<b>兩個方法都高於現價：現金流折現 {fmt(tp_dcf, 0)}（{spct(U(tp_dcf), 0)}）、同業比較 {fmt(tp_cmp, 0)}（{spct(U(tp_cmp), 0)}）</b>，加權 {fmt(tp, 0)} {UN}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)}。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。折現率 {pct(wacc, 1)}；股票薪酬當成本（加回的對照值是 {fmt(tp_sbc, 0)}）；終值占企業價值 {pct(tvs, 0)}。同業比較＝同業中位股價營收比 × 相對倍數係數＝{fmt(ps_use, 2)} 倍 × 12 個月後營收。賣方目標價是 10 月的舊值。", "Val!B6:B10、B35、B55、C74、C83。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 0)}、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}；<b>三個情境的差距不大（{pct(tpS[0] / tpS[2] - 1, 0)}），因為同業比較那一半只看 12 個月後的營收</b>。情境之間的差別主要在現金流折現。",
           table(["項目"] + SC, [["現金流折現（12 個月後）"] + [fmt(v, 0) for v in dcfS], ["同業比較"] + [fmt(v, 0) for v in cmpS], ["兩法加權"] + [fmt(v, 0) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS],
                                 ["CMP 席位每年被取代"] + [pct(v, 1) for v in ero_c], ["FY2032 AI-first 年度經常性收入"] + [fmt(v, 0) for v in (arrA[6], arrB[6], arrC[6])]]),
           "情境權重 25%／50%／25%。情境差在席位取代率、席位成長與 AI-first 成長。", "Val!B25:D25、B73:D73、B85:D85；Thesis。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>FY2028 起營收要比模型少約三成（倍數 {fmt(rev_k, 2)}），或長期營業利益率由 {pct(om_mod, 0)} 掉到 {pct(om_imp, 0)}</b>；或同業比較的相對倍數係數由 {fmt(rel_mult, 2)} 掉到 {fmt(rel_need, 2)}（現在是 {fmt(rel_now, 2)}）。",
           table(["要改的那一項", "模型", "現價成立要"], [["FY2028–FY2032 營收（模型＝1）", "1.00", fmt(rev_k, 2)], ["FY2028 營收年增", spct(g28_mod, 0), spct(g28_imp, 0)], ["FY2028–FY2032 營業利益率（GAAP）", pct(om_mod, 1), pct(om_imp, 1)], ["相對倍數係數（整本重算）", fmt(rel_mult, 2), fmt(rel_need, 2)], ["　掉到買進界線以下要", fmt(rel_mult, 2), fmt(rel_buy, 2)]]),
           f"前三列只看現金流折現那一半、以基準情境反解；後兩列是整本重算。都用模型現價 {fmt(px, 2)}（12-11）；最新收盤低 {pct(1 - s.px2 / px, 0)}，所需條件更悲觀。", "RevDCF!B26:B36；Recon!B24:B29。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 第 5 節：損益 ──
c5 = card("c5", "圖 5", "利潤率會被 AI 成本吃掉嗎？",
          f"<b>模型裡只小幅下滑：GAAP 營業利益率 FY2026 {pct(om[3], 0)} → FY2032 {pct(om[9], 0)}。</b>AI 推論成本占營業成本約 {pct(inf_sh, 0)}，Adobe 毛利率近九成，模型裡推論成本不是主要風險。<b>但 12-09 公布的第四季訂閱營業成本年增 {pct(cg_q4, 0)}（{fmt(c_q4p, 0)} → {fmt(c_q4, 0)} {MU}），比營收快，這一點模型還沒反映。</b>",
          line_chart(YP, [{"name": "非 GAAP 營業利益率", "y": [v * 100 for v in ngom], "color": C[0], "label_pts": [0, 3, 9]}, {"name": "GAAP 營業利益率", "y": [v * 100 for v in om], "color": C[7], "label_pts": [0, 3, 9]}], "%（占營收）", split=3),
          "FY2023–FY2025 實績；FY2026 是前三季實績加第四季預估；FY2027 起基準情境。", "PL 第 59、72 列（情境 B）。")
LAB = [("營收", rev, 0), ("營業利益（GAAP）", oi, 0), ("稅後淨利（GAAP）", ni, 0), ("股票薪酬", sbc, 0), ("稀釋股數（百萬股）", shs, 0)]
rows5 = [[nm] + [fmt(v, d) for v in ys[2:]] for nm, ys, d in LAB]
rows5.insert(1, ["　營收年增"] + [spct(v, 0) for v in g[1:]])
rows5.insert(3, ["　營業利益率（GAAP）"] + [pct(v, 1) for v in om[2:]])
rows5.append(["每股盈餘（GAAP，美元）"] + [fmt(v, 2) for v in eps[2:]])
rows5.append(["非 GAAP 每股盈餘（美元）"] + [fmt(v, 2) for v in neps[2:]])
t5 = tcard("t5", "表 5", "損益摘要（美國 GAAP；FY2025 實績，FY2026 含第四季預估，FY2027 起基準情境）",
           f"以下是還沒更新的模型。營收 FY2026 {fmt(rev[3], 0)} → FY2032 {fmt(rev[9], 0)} {MU}（每年 {pct(cagr, 0)}）。<b>每股盈餘成長比淨利快很多，因為模型假設持續買回股票：稀釋股數 FY2026 → FY2032 {spct(sh_chg, 0)}</b>（假設）。",
           table([MU] + [y + ("" if i == 0 else " 預估") for i, y in enumerate(YP[2:])], rows5), "非 GAAP 每股盈餘是公司自訂口徑（排除股票薪酬等），只作對照；目標價的現金流折現把股票薪酬當成本。", "PL!E50:L76（情境 B）。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 第 6 節：驅動因子 ──
c6 = card("c6", "圖 6", "三個情境的營收差多少？",
          f"FY2032 營收：樂觀 {fmt(revA[9], 0)}、基準 {fmt(rev[9], 0)}、<b>保守 {fmt(revC[7], 0)} {MU}（FY2026–32 每年仍成長 {pct(cagrC, 0)}）</b>。保守情境下營收是成長變慢，不是衰退；公司新指引（扣掉多一週約 {spct(g_gd, 0)}）已經比保守情境的 FY2027（{spct(revC[2] / revC[1] - 1, 0)}）慢。現價隱含的則是 FY2028 營收 {spct(g28_imp, 0)}。",
          line_chart(YP[2:], [{"name": "樂觀", "y": [v / 1000 for v in revA[2:]], "color": C[1], "label_pts": [7]}, {"name": "基準", "y": [v / 1000 for v in rev[2:]], "color": C[0], "label_pts": [0, 1, 7]}, {"name": "保守", "y": [v / 1000 for v in revC], "color": C[7], "label_pts": [7]}], "十億美元", split=1),
          "營收＝核心訂閱（席位指數 × 每席位單價指數）＋ AI-first 營收＋產品與服務。席位指數＝席位淨成長 − 被取代的侵蝕。", "PL 第 13、50 列；Thesis 第 121 列。")
t6 = tcard("t7", "表 7", "AI 對 Adobe 是加分還是扣分？（FY2032，一年的金額）",
           f"基準情境：AI-first 多收 {fmt(ai_add[1], 0)}、席位被取代少收 {fmt(ai_ero[1], 0)}，淨效果 {fmt(ai_net[1], 0)} {MU}。<b>保守情境淨效果是負的：少收 {fmt(ai_ero[2], 0)}、多收 {fmt(ai_add[2], 0)}</b>。少收的金額由年侵蝕逐年累積而來，侵蝕率是假設；12-09 的新指引暗示實際可能比基準快。",
           table(["FY2032（" + MU + "）"] + SC, [["AI 增量：AI-first 營收"] + [fmt(v, 0) for v in ai_add], ["AI 侵蝕：席位被取代少收的營收（毛額）"] + [fmt(-v, 0) for v in ai_ero], ["AI 淨效果（含增量推論成本）"] + [fmt(v, 0) for v in ai_net], ["侵蝕毛額占該情境營收"] + [pct(a / b, 0) for a, b in zip(ai_ero, (revA[9], rev[9], revC[7]))]]),
           f"侵蝕毛額的估法：每年席位指數少掉「年侵蝕」（＝取代率 × 可被取代占比），和沒有侵蝕的路徑相比，到 FY2032 累積少掉的訂閱營收。這個估法的上限由取代率假設決定：保守情境 CMP 的年侵蝕 {pct(ero_c[2], 1)}（＝取代率 × 可被取代占比），六年累積約 {pct(cum_c, 0)} 的席位；取代若比這更快，模型沒有涵蓋。", "Recon!B55:D58；PL!L13、L50；Thesis!L121。")
sec6 = sec("s6", "6　驅動因子（三情境營收）") + c6
sec7 = sec("s7", "7　專屬模組：AI 對 Adobe 的淨效果") + t6
t8 = tcard("t8", "表 8", "模型和公司指引、賣方共識對得上嗎？",
           f"<b>FY2026 實績和模型幾乎一樣；FY2027 模型營收比公司新指引中點高 {pct(d_B, 0)}（扣掉多一週後高 {pct(d_B52, 0)}），每股盈餘接近指引上限（指引含多一週，同口徑下模型略高）。</b>上半是模型建置時的對照（9 月指引、10 月共識），下半是 12-09 公布、還沒滾入的數字。",
           table(["項目", "模型（基準）", "指引、共識或實績", "差"], rr + [["FY2026 營收：實績（12-09）", fmt(rev[3], 0), fmt(a_rev26, 0), spct(rev[3] / a_rev26 - 1, 1)], ["FY2026 非 GAAP 每股盈餘：實績", fmt(neps[3], 2), fmt(a_neps26, 2), spct(neps[3] / a_neps26 - 1, 1)],
                                                            ["FY2027 營收：新指引中點（53 週）", fmt(rev[4], 0), fmt(gd_mid, 0), spct(d_B, 1)], ["FY2027 營收：新指引扣掉多一週", fmt(rev[4], 0), fmt(gd_52, 0), spct(d_B52, 1)],
                                                            ["FY2027 非 GAAP 每股盈餘：新指引中點", fmt(neps[4], 2), fmt((gde_lo + gde_hi) / 2, 2), spct(neps[4] / ((gde_lo + gde_hi) / 2) - 1, 1)]]), "前五列：公司指引 2026-09-10、賣方共識 2026-10-13（舊值）。後五列：公司 2026-12-09 新聞稿；模型每股盈餘和指引接近而營收較高，差在模型的利益率與股數假設。", "Recon!B5:D12；PL!F50、G50、F76、G76；公司新聞稿。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"2026-12-11 收盤 {fmt(px, 2)}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"], ["模型財報截止", "FY2026 第三季（2026-08-28）；第四季是模型預估，12-09 已公布的實績與指引未滾入"]],
                      "本頁的上檔與評等用最新收盤；目標價是模型用 12-11 資料算的。", "", "Val；README。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>創意訂閱由持平轉為衰退</b>：公司對 FY2027 的說法是大致持平；若實際轉負，侵蝕就比模型保守情境還快。",
    f"<b>AI-first 沒有長出來</b>：FY2026 營收只說超過 {fmt(a_aif, 0)} {MU}（模型假設 {fmt(aif_m, 0)}，年底經常性收入 {fmt(arr26, 0)} 是假設）。",
    f"<b>倍數不回來</b>：相對倍數停在現在的 {fmt(rel_now, 2)}，加權目標價 {fmt(tp_rello, 0)} {UN}（{spct(U(tp_rello), 0)}），掉到中立邊緣；只看現金流折現仍是 {spct(U(tp_dcf), 0)}。",
    "<b>每季可觀察</b>：創意、生產力、客戶體驗三塊訂閱營收年增（公司 FY2027 起改用這個分法）、年底經常性收入、AI-first 營收。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    f"<b>第四季 FY2026 財報與 FY2027 指引（2026-12-09 已公布，模型還沒滾入）</b>：這是本頁最大的缺口。要改的有：FY2026 換成實績、FY2027 起的席位成長與侵蝕（指引扣掉多一週約 {spct(g_gd, 0)}，模型 {spct(g[3], 0)}）、AI-first 起點、53 週口徑、公司的新分部（創意／生產力／客戶體驗）。", "<b>12-09 新聞稿裡頁面沒有展開的</b>：生產力與客戶體驗兩塊的 FY2027 成長指引也比 FY2026 慢（高個位數、低雙位數）；公司目標 FY2027 營運現金流約 110 億美元、非 GAAP 營業利益率約 45%。", "<b>模型自己的旗標</b>：估值頁因評等是強力買進而標示「須先診斷輸入或口徑」。", "<b>管理層</b>：執行長 2026-12-01 交接、財務長為代理。", "<b>賣方共識</b>是 10 月的舊值；無風險利率資料日 12-02。", "<b>買回股票</b>：模型假設持續買回，股數六年少約一半（假設），每股盈餘的成長大半來自這裡。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>Adobe 最新收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。<b>但模型還沒滾入 12-09 的財報</b>：公司 FY2027 營收指引比模型的保守情境還低、創意訂閱持平，這個目標價偏高，評等待更新。</p>")
obs = [f"<b>評等：模型算出{rate}，是舊的。</b>模型資料只到第三季；12-09 公布的 FY2027 營收指引中點 {fmt(gd_mid, 0)} {MU}，比模型基準低 {pct(d_B / (1 + d_B), 0)}、也低於保守情境。",
       f"<b>市場怕的事開始出現在營收上。</b>第四季創意訂閱營收年增 {pct(a_cre_q4, 0)}，公司預期 FY2027 持平；年底經常性收入成長由 {pct(a_arrg, 1)} 降到約 {pct(gd_arr, 0)}。",
       f"<b>仍然便宜的理由：</b>現價隱含 FY2028 起營收只有舊模型的 {fmt(rev_k, 2)} 倍；新指引的 FY2027（扣掉多一週）只比舊模型基準低 {pct(d_B52 / (1 + d_B52), 0)}。現價是 FY2027 每股盈餘指引的約 {fmt(pe_gd, 1)} 倍。",
       f"<b>最弱的兩環：</b>席位侵蝕會多快（模型保守情境 FY2032 一年少收 {fmt(ai_ero[2], 0)} {MU}，新指引暗示可能更快）；每股盈餘靠買回股票撐住。",
       "<b>最需要觀察：</b>模型滾入第四季與指引後的新目標價；之後每季的創意訂閱營收與年底經常性收入。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, spct(U(tp_dcf), 0)),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(rel_mult, 2)}"), ("保守情境現金流價值", fmt(dcfS[2], 0), UN, "模型未更新"), ("FY2027 營收指引中點", fmt(gd_mid, 0), MU, f"模型基準 {fmt(rev[4], 0)}")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 stockanalysis.com。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入；2026-12-09 的財報與指引取自公司新聞稿（SEC 8-K 附件 99.1），只作對照，尚未進模型。目標價與評等是模型在所列假設下的計算結果。")
build(s, "Adobe（ADBE）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v1.0", rec=False)
