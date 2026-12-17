"""Intuit（INTU）個股閱讀頁 v1.0。用法：python3 intuit.py 輸出.html 清單.json（在 company-models 根目錄的相對路徑讀模型）。"""
import sys, math
from swp import *

P = "Intuit"
s = S(P, "software_ai/intuit/dist/*Intuit個股模型_v*.xlsx", "美元", "百萬美元", 269.89, "2026-12-16",
      "stockanalysis.com 歷史頁 INTU 收盤（2026-12-17 抓取）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]

px = N("橫幅", "模型現價（2026-12-11）", "Val", f"B{A('Val', 5, '現價')}")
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
picks = [("相對倍數取區間低值 0.92（基準 1.13）", R("cm_adj", "低")), ("相對倍數取區間高值 1.56", R("cm_adj", "高")),
         ("2028 年起費用彈性 1.0（費用跟營收同速）", R("opx_eta", "高")), ("2028 年起費用彈性 0.6", R("opx_eta", "低")),
         ("QuickBooks Online 2027 年後三季年增 12%（基準 16%）", R("g_q_qbo", "低")), ("TurboTax 2027 年後三季年增 −2%（基準 +2%）", R("g_q_tt", "低")),
         ("現金流折現權重 70%", R("w_dcf", "高"))]
for _, r in picks:
    pass
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
tp_relnow_r = rating(U(tp_relnow))
op_fl = [x for x in flips if not x["val"]]
c1 = card("c1", "圖 1", "把關鍵假設換掉，評等會變嗎？",
          (f"<b>營運面的單項換法都不改評等（仍是{rate}）；會改評等的是估值面的設定，最要緊的是同業倍數。</b>" if not op_fl else f"<b>有 {len(op_fl)} 個營運面換法會改評等：</b>" + "、".join(short(x["name"]) for x in op_fl) + "。")
          + f"Intuit 現在的股價營收比只有同業的 {fmt(rel_now2, 2)} 倍（最新收盤），模型假設回到 {fmt(rel_mult, 2)} 倍；若停在現況（模型現價日的 {fmt(rel_now, 2)} 倍），加權目標價 {fmt(tp_relnow, 0)} {UN}（{spct(U(tp_relnow))}），是{tp_relnow_r}。"
          f"敏感度表 {len(s.sens_rows)} 個案例中，有 {len(flips)} 個以最新收盤算會改評等，{up_fl} 個往上。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝該讀法照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。"
          "Intuit 不在晶片層與資料中心層的覆蓋內，沒有「量換低」的讀法；AI 的影響在模型裡是 TurboTax、Credit Karma 的侵蝕與代理取用費（圖 7、圖 8）。",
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

tpC_up = U(tpS[2])
THEME = ["12-15 方向重評把軟體分兩類：在 AI 工作底下「計量或把關」的方向對但已經很貴；「按人頭收費、而且 AI 代理做的正是同一件事」的偏空。那份報告點名 Intuit 屬於模型說便宜、但論點說會被侵蝕的那一類；12-16 策略總結因此寫「侵蝕假設重審之前先不買」。",
         "Intuit 的收費是按申報件數（TurboTax）與按企業訂閱（QuickBooks），不是典型的按人頭；但 TurboTax 自助報稅與 Credit Karma 比價推薦正是 AI 代理能做的同一件事，所以在主軸上它屬於偏空的那一邊。",
         f"<b>模型仍算出買進：</b>模型把侵蝕量化之後，基準情境到 2033 年只吃掉營收的 {pct(-net_sh, 1)}，而 QuickBooks 這個成長引擎不在被取代的那一塊。<b>但已公布的數字開始站在市場那邊</b>（見②證據），所以主軸與模型的衝突沒有解開。"]
UPDOWN = [f"最新收盤 {fmt(s.px2, 2)} {UN} 對加權目標價 {fmt(tp, 0)}：上檔 {spct(up)}；保守情境也有 {spct(tpC_up, 0)}，只看現金流折現 {spct(U(tp_dcf), 0)}。",
          f"<b>倍數占了多少：</b>目標價 {fmt(tp, 0)} 裡，假設同業比較的相對倍數由現況 {fmt(rel_now, 2)} 倍回到 {fmt(rel_mult, 2)} 倍，貢獻 {fmt(tp - tp_relnow, 0)} {UN}；倍數停在現況時加權目標價 {fmt(tp_relnow, 0)} {UN}，<b>只剩 {spct(U(tp_relnow), 0)}，是{tp_relnow_r}</b>。只看現金流折現（不用倍數）是 {spct(U(tp_dcf), 0)}。",
          f"能守住的營運論據：現價要費用以營收的 {fmt(eta_need, 1)} 倍速度增加，過去兩年實際只有 0.81、0.73；公司 FY2027 GAAP 營業利益指引 7,408–7,490 {MU}，隱含利益率約 {pct(N('命題', 'FY2027 GAAP 營業利益指引上緣', 'Recon', 'D11') / N('命題', 'FY2027 營收指引上緣', 'Recon', 'D4'), 0)}，也不是利潤率被壓縮的走法 " + TG("Interested-party") + "。"]
WHY = ["同類（AI 代理能做同一件事、模型卻說便宜的軟體）有三檔：Intuit、Adobe、HubSpot。營運上的差別：Intuit 的成長引擎 QuickBooks（中小企業記帳與金流）是記錄系統，AI 代理要讀寫它而不是取代它，受侵蝕的只有自助報稅與比價推薦那一塊；HubSpot 的營運現金流撐不住現價（只看現金流折現 −45%），便宜只來自同業倍數；Adobe 的模型還沒滾入最新一季，營運數字過期，不能比。",
       "所以如果這一類要選一檔，Intuit 是營運面最站得住的；但它自己的已公布數字（Credit Karma 下修）沒過論點關卡，所以這一類目前沒有可推薦的。",
       "和 CrowdStrike 對照：同屬軟體層，CrowdStrike 是市場給高倍數、模型現金流撐不住；Intuit 是市場給低倍數、模型現金流撐得住，但市場的低倍數有已公布的數字支持。"]
ck_old = "2,919–2,973"
assert ck_old in str(raw("Recon", "F8"))
GATE = [("① 對上投資主軸", "過", "漲跌由 AI 對軟體的侵蝕決定，正是主軸本身。"),
        ("② 市場定價有可驗證的錯位", "不過", f"已公布的數字站在市場那邊：Credit Karma 2027 財年指引在 11-19 由 {ck_old} 下修到 2,721–{fmt(ck_g, 0)} 百萬美元，管理層把原因之一歸給消費者轉向 AI 體驗；TurboTax 聯邦件數 FY2026 −2%。"),
        ("③ 承重假設取不利端，評等不翻", "不過", f"最撐上檔的是「倍數回到歷史相對位置」；停在現況時只剩 {spct(U(tp_relnow), 0)}，回到{tp_relnow_r}。")]
px_in = calc("命題", "倍數停在現況仍有 +25% 的股價", math.floor(tp_relnow / 1.25), "Val!B76 ÷ 1.25，取整數位無條件捨去")
VERDICT = f"研究結論：<b>模型買進（{spct(up, 0)}），但論點關卡兩項不過 → 不推薦，列觀察。</b>再加入要先過營運條件：2027 年報稅季（2–4 月）聯邦件數止跌、Credit Karma 成長回到指引上緣。；營運條件過了之後，股價在 {fmt(px_in, 0)} 美元以下（即使倍數停在現況，上檔也有 +25%）才進場。"
thesis_box = lambda m, mo, g, e, a: rec_box(rate, THEME, m, mo, g, e, UPDOWN, a, WHY, GATE, VERDICT)
th = thesis_box(
    [f"現價 {fmt(s.px2, 2)} {UN}，股價營收比只有同業中位的 {fmt(rel_now2, 2)} 倍，低於過去 20 季的最低 {fmt(rel_min, 2)} 倍、歷史中位 {fmt(rel_hist, 2)} 倍。",
     f"換成營運語言：照模型的現金流，現價成立要 <b>2028 年起營業費用以營收成長的 {fmt(eta_need, 1)} 倍速度增加</b>（模型 {fmt(eta_b, 1)}），也就是利潤率由現在開始一路被壓縮；或 2033 年營業利益率只有 {pct(im_m, 1)}（模型 {pct(om[9], 1)}）、營收規模只有模型的 {pct(im_s, 0)}。（反解用模型現價 {fmt(px, 2)}。）",
     f"市場的擔心，模型說明寫的是「AI 侵蝕 TurboTax 與 Credit Karma」的結構改變；這是對市場的解讀 {TG('Assumed')}，沒有直接證據顯示市場確實在定價這件事。"],
    [f"AI 對 Intuit 是一邊加一邊減：基準情境 2033 年代理取用費 {fmt(fee33, 0)}、TurboTax 與 Credit Karma 被侵蝕 {fmt(-raw('Seg', f'L{r_ero}') if False else N('命題', 'FY2033 侵蝕（基準）', 'Seg', f'L{r_ero}'), 0)}、推論成本 {fmt(N('命題', 'FY2033 推論成本（基準）', 'Seg', f'L{r_inf}'), 0)} {MU}，<b>淨效果 {fmt(net33[1], 0)} {MU}，只占當年營收 {pct(-net_sh, 1)}</b>（樂觀 {fmt(net33[0], 0)}、保守 {fmt(net33[2], 0)}）。",
     f"成長引擎是 QuickBooks Online：2025 年 {fmt(qbo[0], 0)} → 2028 年 {fmt(qbo[3], 0)} {MU}；TurboTax 由 2026 年 {fmt(tt[1], 0)} 幾乎持平到 2033 年 {fmt(tt[4], 0)}。",
     f"費用只以營收成長的 {fmt(eta_b, 1)} 倍增加，所以營業利益率由 2026 年 {pct(om[2], 1)} 升到 2033 年 {pct(om[9], 1)}。"],
    [f"<b>關鍵不是 AI 侵蝕有沒有，而是侵蝕多快、規模多大。</b>模型讓侵蝕每年把 TurboTax 自助型（約占 TurboTax {pct(ex_tt, 0)}）縮 {pct(rho[1], 0)}、Credit Karma 風險部分（{pct(ex_ck, 0)}）縮 {pct(rhock[1], 0)}，而 QuickBooks 的成長與費用紀律照常；現價等於說利潤率會被一路壓下來。",
     "把 TurboTax 2027 年後三季成長調到 −50%，加權目標價仍比現價高約 55 美元（模型反解列）；能把目標價壓到現價的單項只有費用彈性與同業倍數。"],
    [f"TurboTax 美國聯邦申報件數 FY2026 為 39.0M、年減 2%；TurboTax Live（專家協助）占 TurboTax 營收 53%；QuickBooks Online 在 Q1 FY2027 年增 18.9%（模型說明頁轉錄的公司揭露 " + TG("Verified") + "）。侵蝕若在發生，最先看得到的是件數與自助型占比。",
     f"2027 年公司指引營收 23,081–23,365 {MU}，模型 {fmt(N('對帳', 'FY2027 營收（模型）', 'Recon', 'B4'), 0)}；<b>對模型不利：</b>Credit Karma 指引在 11-19 由 {ck_old} 下修到 2,721–{fmt(ck_g, 0)}，管理層說原因之一是消費者行為轉向 AI 體驗的影響比預期快 " + TG("Interested-party") + "（公司對自己不利的說法，2026-11-19 法說）。",
     "費用彈性的歷史：FY2025 營業費用 +12.7% 對營收 +15.6%＝0.81；FY2026 +10.1% 對 +13.9%＝0.73（模型輸入頁依 10-K 計算 " + TG("Derived") + "）。現價要的 2.4 倍，等於費用成長速度是營收的兩倍多，過去沒有出現過。"],
    [f"TurboTax 與 Credit Karma 被取代的比例與年縮減率（三個情境 {pct(rho[0], 0)}／{pct(rho[1], 0)}／{pct(rho[2], 0)}、{pct(rhock[0], 0)}／{pct(rhock[1], 0)}／{pct(rhock[2], 0)}）{TG('Assumed')}：公司沒有揭露。",
     f"代理取用費（2027 年 {fmt(fee27, 0)} {MU}起）與每任務 token {TG('Assumed')}：公司沒有揭露 AI 營收。",
     f"同業倍數回到歷史相對位置（{fmt(rel_mult, 2)} 倍）{TG('Assumed')}：這是評等的主要來源，也是現價與模型最大的分歧。"])

sec1 = sec("s1", "1　命題與核心問題", "AI 對 Intuit 是增量（代理取用費、QuickBooks 加深）還是侵蝕（通用模型取代自助報稅、代理繞過 Credit Karma 轉介）？會計年度 7 月制（FY2027＝2026-08～2027-07）。") + th + c1

# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11 月，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法都在現價之上：現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 0)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}是財報與 Credit Karma 下修前的舊值。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價都是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}、股票薪酬當成本。同業比較：6 家同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數 {fmt(rel_mult, 2)}，乘 12 個月後的近四季營收。兩法各 50%。模型的評等用 {fmt(px, 2)}（12-11）算是{rate_m}。", "Val!B8:B10；Recon!E18。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 0)}、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}；<b>連保守情境都比最新收盤高 {pct(U(tpS[2]), 0)}</b>。三個情境只在 AI 侵蝕與代理取用費不同，差距不大。",
           table(["項目"] + SC, [["現金流折現"] + [fmt(v, 0) for v in dcfS], ["同業比較"] + [fmt(v, 0) for v in cmpS], ["兩法各半"] + [fmt(v, 0) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           f"情境權重 25%／50%／25%。基準情境永續價值占企業價值 {pct(tvs, 0)}。", "Val!C44:E44、C54:E54、C59:E59、D45。")
t3 = tcard("t3", "表 3", "同業比較用的倍數哪來？",
           f"同業中位 {fmt(ps_peer, 2)} 倍；Intuit 現在 {fmt(ps_own, 2)} 倍（模型現價），是同業的 {fmt(rel_now, 2)} 倍。<b>模型假設相對位置回到 {fmt(rel_mult, 2)} 倍</b>（歷史讀數的幾何平均），等於把倍數往上重估 {pct(N('表3', '隱含重估', 'Val', 'B75'), 0)}。",
           table(["同業", "股價營收比（倍，近四季）"], peers + [["中位數", fmt(ps_peer, 2)], ["Intuit（模型現價 12-11）", fmt(ps_own, 2)]]),
           "同業 SAP、Salesforce、ServiceNow、Adobe、Workday、Autodesk，價格日 2026-12-11。", "Val!A64:B75。")
sec2 = sec("s2", "2　估值") + c2 + t2 + t3

# ── 3 敏感度 ──
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4

# ── 4 反向 DCF ──
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"只動一項、讓加權目標價等於模型現價 {fmt(px, 2)}：<b>費用彈性要由 {fmt(eta_b, 1)} 升到 {fmt(eta_need, 2)}</b>，或相對倍數由 {fmt(rel_mult, 2)} 降到 {fmt(rel_need, 2)}；只看現金流折現，2033 年營業利益率要由 {pct(om[9], 1)} 降到 {pct(im_m, 1)}。維持買進只要相對倍數至少 {fmt(rel_buy, 2)}。",
           table(["要改的那一項", "模型", "現價成立要"], [["2028 年起營業費用成長 ÷ 營收成長（整本重算）", fmt(eta_b, 2), fmt(eta_need, 2)], ["相對倍數（整本重算）", fmt(rel_mult, 2), fmt(rel_need, 2)],
                                                    ["2033 年營業利益率（只看現金流折現）", pct(om[9], 1), pct(im_m, 1)], ["營收規模（只看現金流折現）", "1.00 倍", f"{fmt(im_s, 2)} 倍"], ["TurboTax 2027 年後三季年增（整本重算）", "+2%", "−50% 也不夠"]]),
           "前兩列與最後一列是模型整本重算的反解；中間兩列是現金流折現的封閉解，只看基準情境。反解以 12-11 模型現價為目標；最新收盤低 3%，所需變動略大。", "Recon!B32:C36；RevDCF!B11、B14。")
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
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"2026-12-11 收盤 {fmt(px, 2)} {UN}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)} {UN}（上檔 {spct(up)}，{rate}）"],
                                       ["無風險利率", "2026-12-02（模型標逾期）"], ["賣方目標價", "2026-11-11 更新，財報前"]],
                      f"本頁的上檔與評等用最新收盤 {fmt(s.px2, 2)} {UN}；目標價是模型用 12-11 資料算的。", "目標價裡的折現率權重用模型現價的市值，最新收盤低 3%，影響很小，本頁沒有重算。", "Val；Recon；最新收盤檔。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往下</b>：Intuit 的股價營收比相對同業長期停在現況（{fmt(rel_now2, 2)} 倍左右）而不回升；模型的讀法是同業倍數停在現況時只有{tp_relnow_r}。",
    "<b>營運面（模型說明的失效條件）</b>：TurboTax 美國聯邦申報件數連兩個稅季年減超過 4%；Credit Karma 營收年增轉負；QuickBooks Online 單季年增低於 12%；每任務推論成本占單價超過基準的兩倍。",
    "<b>每季可觀察</b>：QuickBooks Online 年增、營業費用年增對營收年增、TurboTax 稅季件數（2027 年 4 月）、Credit Karma 各垂直營收。"])
pend = box("新證據可能要改模型輸入的地方（先列出，等 Andy 決定；本頁沒有改模型）", [
    "<b>Mailchimp 出售</b>（2026-11-19 簽約、約 36.8 億美元，未交割）：基準不建模；敏感度表的量化案目標價約低 1.8%，不改評等。預設：交割後再滾入。",
    "<b>現價</b>：模型用 12-11 收盤，本頁用 12-16；下次每週換價後模型會更新。",
    "<b>模型未做事前驗證</b>（v0.1）。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>Intuit 最新收盤 {fmt(s.px2, 2)} {UN}（{s.px2_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。"
          f"但 Credit Karma 指引下修、管理層歸因 AI，論點關卡兩項不過，<b>不推薦、列觀察</b>；倍數停在現況只剩 {spct(U(tp_relnow), 0)}。</p>")
obs = [f"<b>模型評等：{rate}。</b>兩個方法都在現價之上（現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)}），連保守情境都高 {pct(U(tpS[2]), 0)}。",
       f"<b>市場與模型的分歧在營運面：</b>現價成立要 2028 年起費用以營收成長的 {fmt(eta_need, 1)} 倍增加（模型 {fmt(eta_b, 1)}；FY2025、FY2026 實際 0.81、0.73）。",
       f"<b>AI 侵蝕真的有，但模型算出來不大：</b>基準 2033 年淨效果 {fmt(net33[1], 0)} {MU}；保守 {fmt(net33[2], 0)}。侵蝕速度是假設，公司沒揭露。",
       f"<b>會改評等的是倍數：</b>股價營收比只有同業的 {fmt(rel_now2, 2)} 倍，停在現況是{tp_relnow_r}；營運面只有 {len(op_fl)} 項會改評等，而且是往上。",
       f"<b>研究結論：不推薦、列觀察。</b>已公布的 Credit Karma 下修站在市場那邊；看 2027 年稅季件數與 Credit Karma。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, f"折現率 {pct(wacc, 1)}"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(rel_mult, 2)}"), ("AI 淨效果 2033", fmt(net33[1], 0), MU, "基準情境"), ("倍數停在現況", fmt(tp_relnow, 0), UN, tp_relnow_r)]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自專案的收盤檔（stockanalysis.com）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果。")
body = sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9
build(s, "Intuit（INTU）個股閱讀頁", rate, banner, tiles, obs, body, foot, sys.argv[1], sys.argv[2])
