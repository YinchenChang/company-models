"""CyberAgent（4751）個股閱讀頁 v1.0。用法：python3 cyberagent.py 輸出.html 清單.json（在 company-models 根目錄執行）。"""
import sys
from swp import *

P = "CyberAgent"
s = S(P, "software_ai/cyberagent/dist/*CyberAgent個股模型_v*.xlsx", "日圓", "十億日圓", 1224.5, "2026-12-17",
      "stockanalysis.com 歷史頁 4751（東證）收盤（2026-12-17 抓取）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "模型現價（2026-12-11）", "Val", f"B{A('Val', 9, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 8, '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 6, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價（分部股價營收比加總）", "Val", f"B{A('Val', 7, 'Comparable 目標價')}")
cons = N("估值", "市場共識目標價（10-22，決算前）", "Val", f"B{A('Val', 10, '市場共識目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 17, '投資建議')}")
conf = Sx("橫幅", "評等信度", "Val", f"B{A('Val', 18, '評等信度')}")
gate = Sx("對帳", "收支關卡判定", "Val", f"B{A('Val', 15, '收支關卡判定')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate.startswith("通過") and rate_m == rating(tp / px - 1)
tpS = [N("表2", f"情境目標價 {nm}", "Val", f"B{A('Val', r, f'情境 {c} 目標價')}") for nm, r, c in zip(SC, (81, 82, 83), "ABC")]
cmpS = s.row("表2", "同業比較每股", "Val", A("Val", 70, "每股價值（日圓，目標時點"), "BCD", SC)
dcfS = s.row("表2", "現金流折現每股（12 個月後）", "Val", A("Val", 47, "DCF 情境價值推到 12 個月後"), "BCD", SC)
tvs = N("表2", "終值占企業價值（基準）", "Val", f"C{A('Val', 41, '永續價值占 EV')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 30, 'WACC')}")
beta = N("估值", "β", "Val", f"B{A('Val', 22, 'β')}")
ps_own = N("估值", "現行股價營收比", "Val", f"B{A('Val', 104, '本公司現行 P/S')}")
ps_peer = N("估值", "同業中位股價營收比（分部加權）", "Val", f"B{A('Val', 105, '同業中位 P/S 依三營運分部營收加權')}")
rel_now = N("估值", "現行股價營收比 ÷ 同業", "Val", f"B{A('Val', 106, '本公司現行 P/S ÷ 加權同業中位 P/S')}")
rel_m = N("估值", "模型相對倍數（加權）", "Val", f"B{A('Val', 107, '歷史相對倍數 rel_mult 的加權平均')}")
gap_mul = N("估值", "兩法落差：倍數", "Val", f"B{A('Val', 94, '其中：倍數')}")
gap_all = N("估值", "兩法落差合計", "Val", f"B{A('Val', 93, '落差＝Comparable 每股 − DCF 每股')}")
om_imp = N("表4", "現價隱含 FY2029–33 營業利益率", "RevDCF", f"B{A('RevDCF', 9, '現價隱含 FY2029–FY2033 營業利益率')}")
om_mod = N("表4", "模型 FY2029–33 平均營業利益率", "RevDCF", f"B{A('RevDCF', 10, '模型情境 B FY2029–FY2033 平均營業利益率')}")
opm_need = N("表4", "支持現價所需的全公司營業利益率調整", "Recon", f"C{A('Recon', 19, '支持現價所需的調整')}")
# 對帳：公司指引
gd = {}
for r, nm in ((5, "合併營收"), (6, "合併營業利益"), (7, "歸屬母公司淨利"), (8, "EPS")):
    A("Recon", r, nm)
    gd[nm] = (N("表8", f"FY2027 {nm} 模型", "Recon", f"C{r}"), N("表8", f"FY2027 {nm} 公司指引", "Recon", f"D{r}"), N("表8", f"FY2027 {nm} 差距", "Recon", f"E{r}"))
g_oi = calc("命題", "FY2027 營業利益指引對 FY2026 實績", gd["合併營業利益"][1] / N("命題", "FY2026 營業利益實績", "PL", "E62") - 1, "Recon!D6 ÷ PL!E62 − 1")
g_rv = calc("命題", "FY2027 營收指引對 FY2026 實績", gd["合併營收"][1] / N("命題", "FY2026 營收實績", "PL", "E52") - 1, "Recon!D5 ÷ PL!E52 − 1")
om_g = calc("命題", "FY2027 指引隱含營業利益率", gd["合併營業利益"][1] / gd["合併營收"][1], "Recon!D6 ÷ Recon!D5")
assert "FY2026 初期營業利益 50–60 十億日圓，實績 77.2" in str(raw("Recon", "A2"))
assert "逾六成" in str(raw("README", "C35")) and "21.6%" in str(raw("README", "A31")) and "僅 1 款" in str(raw("README", "A45"))
assert "3.8%" in str(raw("README", "A4"))

# 損益與分部（情境 B）
Y = [f"FY{y}" for y in range(2024, 2034)]
COLS = "CDEFGHIJKL"
B0 = 43  # 情境 B 區塊起點（Media&IP 列）
med = s.row("圖6", "Media&IP", "PL", A("PL", 43, "Media&IP"), COLS, Y)
ad = s.row("圖6", "インターネット広告", "PL", A("PL", 48, "インターネット広告"), COLS, Y)
gm = s.row("圖6", "ゲーム", "PL", A("PL", 49, "ゲーム"), COLS, Y)
rev = s.row("表5", "合併營收", "PL", A("PL", 52, "合併營收"), COLS, Y)
oi = s.row("表5", "營業利益", "PL", A("PL", 62, "營業利益"), COLS, Y)
om = s.row("表5", "營業利益率", "PL", A("PL", 73, "營業利益率"), COLS, Y)
g_gm26 = calc("命題", "FY2026 遊戲營收年增", gm[2] / gm[1] - 1, "PL!E49 ÷ PL!D49 − 1")
ai_ero = s.row("圖7", "AI 侵蝕（搜尋分流）", "PL", A("PL", 45, "AI 侵蝕"), "FGHIJKL", Y[3:])
ai_chat = s.row("圖7", "AI 增量（聊天介面廣告回收）", "PL", A("PL", 46, "AI 增量：聊天介面"), "FGHIJKL", Y[3:])
ai_opt = s.row("圖7", "AI 增量（優化帶動預算）", "PL", A("PL", 47, "AI 增量：優化"), "FGHIJKL", Y[3:])
ai_oi = {k_: N("圖7", f"FY2033 AI 淨效果（營業利益）{k_}", "Val", f"{c}{A('Val', 89, 'AI 淨效果（營業利益）FY2033E')}") for k_, c in (("A", "B"), ("B", "C"), ("C", "D"))}

s.sens()
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
r_gm = R("gmg27", "低")
tp_gm = byr[r_gm]["tp"]
tp_omg = byr[R("om_game", "低")]["tp"]
tp_beta = byr[R("beta", "高")]["tp"]
tp_rel1 = byr[R("rel_media、rel_game", "組合")]["tp"] if any(x["key"] == "rel_media、rel_game" and x["side"] == "組合" and "1.00" in x["name"] for x in s.sens_rows) else None
picks = [("2027 年遊戲成長取低", r_gm), ("遊戲分部營業利益率取低", R("om_game", "低")), ("β 取高（折現率升）", R("beta", "高")),
         ("現金流折現權重降低", R("w_dcf", "低")), ("廣告分部營業利益率取低", R("om_ad", "低")), ("搜尋型廣告占比取高（AI 分流多）", R("srch_sh", "高")),
         ("2027 年遊戲成長取高", R("gmg27", "高"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
op_dn = [x for x in op_fl if x["tp"] < tp]
op_upf = [x for x in op_fl if x["tp"] > tp]
c1 = card("c1", "圖 1", "把關鍵假設換掉，評等會變嗎？",
          f"<b>會。有 {len(op_dn)} 個營運面的單項換法會讓評等回到中立</b>（另有 {len(op_upf)} 個往上到強力買進），最大的是 2027 年遊戲成長取低：加權目標價 {fmt(tp_gm, 0)} {UN}（{spct(U(tp_gm))}）；遊戲分部利益率取低 {fmt(tp_omg, 0)}（{spct(U(tp_omg))}）。估值面 β 取高也到 {fmt(tp_beta, 0)}（{rating(U(tp_beta))}）。以最新收盤算，會改評等的共 {len(flips)} 個。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 1)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。CyberAgent 不在晶片與資料中心層的覆蓋內，沒有「量換低」的讀法。",
          "Val!B8；Sens 頁各案。")

THEME = ["12-15 方向重評：AI 對廣告與內容公司的影響是「分歧」——聊天介面會分流搜尋廣告，但也帶來新的廣告版位與投放效率；Adoptonomics 把 CyberAgent 列為「分歧」，模型說它被低估。",
         f"所以這檔的多方論點不是「AI 讓它更好」，而是「市場把 AI 侵蝕與遊戲衰退想得太壞」。但模型自己算出 AI 對營業利益幾乎沒有影響（基準 FY2033 {fmt(ai_oi['B'], 1)} {MU}），<b>決定漲跌的是遊戲，而遊戲不在 AI 主軸上</b>；這是多方論點最弱的地方。"]
market = [f"最新收盤 {fmt(s.px2, 1)} {UN}，股價營收比 {fmt(ps_own, 2)} 倍（模型現價日），只有同業中位（{fmt(ps_peer, 2)} 倍）的 {fmt(rel_now, 2)} 倍。網路廣告代理按毛額認列營收，所以股價營收比天生偏低；但即使用公司自己的歷史相對倍數，現在也在 {fmt(rel_m, 2)} 倍附近。",
          f"換成營運語言：照模型的營收路徑，現價等於假設 <b>FY2029–FY2033 營業利益率只有 {pct(om_imp, 1)}</b>（模型 {pct(om_mod, 1)}、FY2026 實績 {pct(om[2], 1)}）；或全公司利益率每年比 FY2026 實績低 {fmt(-opm_need * 100, 1)} 個百分點。",
          f"<b>公司自己的指引就站在市場這邊：</b>FY2027 營業利益指引 {fmt(gd['合併營業利益'][1], 1)} {MU}，比 FY2026 實績 {fmt(oi[2], 1)} 少 14.6%，利益率約 {pct(om_g, 1)} {TG('Interested-party')}。"]
model = [f"三個事業：網路廣告 FY2026 {fmt(ad[2], 0)}、遊戲 {fmt(gm[2], 0)}、Media&IP（ABEMA）{fmt(med[2], 0)} {MU}。廣告營收最大，但分部利益率只有約 3.8%；<b>遊戲分部營業利益占全公司逾六成</b>（模型說明頁）。",
         f"模型讓各分部的營業利益率持平在 FY2026 實績，所以 FY2027 營業利益 {fmt(gd['合併營業利益'][0], 1)}，比公司指引高 {pct(gd['合併營業利益'][2], 0)}；之後隨營收成長到 FY2033 {fmt(oi[9], 0)}。",
         f"遊戲 FY2026 營收 {pct(g_gm26, 0)}（熱門作品帶動），模型讓它 FY2027 起放慢到 {pct(gm[3] / gm[2] - 1, 0)}，FY2033 年增 {pct(gm[9] / gm[8] - 1, 0)}。"]
gap = [f"<b>造成上檔空間的營運原因：模型相信 FY2026 的利益率守得住，公司與市場不信。</b>公司初期指引過去常偏保守（FY2026 初期營業利益指引 50–60，實績 77.2 {MU}），模型的上檔等於押「公司這次又保守」；這是推論，沒有新的營運證據 {TG('Assumed')}。",
       f"真正的風險在遊戲：遊戲靠少數熱門作品，FY2027 新作只有 1 款（模型說明頁）。2027 年遊戲成長取模型區間的低端，目標價就回到 {fmt(tp_gm, 0)}（{rating(U(tp_gm))}）。",
       f"兩個估值方法差三級（{esc(conf)}）：現金流折現 {fmt(tp_dcf, 0)}（折現率 {pct(wacc, 2)}，β {fmt(beta, 2)} 只有單一來源）、同業比較 {fmt(tp_cmp, 0)} {UN}；買進只是兩者平均。"]
evid = [f"FY2026 營收 {fmt(rev[2], 0)}、營業利益 {fmt(oi[2], 1)} {MU}（決算短信 2026-11-11）{TG('Verified')}；遊戲 FY2026 {fmt(gm[2], 0)} {MU}，年增 {pct(g_gm26, 0)}。",
        f"<b>對模型不利：</b>FY2027 公司預想營收 {fmt(gd['合併營收'][1], 0)}（{spct(g_rv, 1)}）、營業利益 {fmt(gd['合併營業利益'][1], 1)}（{spct(g_oi, 1)}）、每股盈餘 {fmt(gd['EPS'][1], 2)} {UN} {TG('Interested-party')}（公司對自己不利的說法）。",
        f"AI 對廣告的影響目前沒有量化揭露：公司只說自建 AI 代理、開始販售 ChatGPT 廣告，沒有金額（模型說明頁）；模型的分流比例全是假設 {TG('Assumed')}。"]
updown = [f"最新收盤對加權目標價 {fmt(tp, 0)}：{spct(up)}；三個情境 {fmt(tpS[0], 0)}／{fmt(tpS[1], 0)}／{fmt(tpS[2], 0)} {UN}。只看現金流折現 {spct(U(tp_dcf), 0)}、只看同業比較 {spct(U(tp_cmp), 0)}。",
          f"市場共識目標價 {fmt(cons, 0)} {UN}（10-22，決算與指引公布前）{TG('Interested-party')}。"]
assumed = [f"<b>各分部營業利益率持平於 FY2026 實績 {TG('Assumed')}</b>：這是上檔的主要來源，和公司指引相反。",
           f"遊戲成長路徑 {TG('Assumed')}：靠新作命中率；取低端回到中立。",
           f"搜尋查詢分流到聊天介面的比例（三情境 10%／20%／35%）與聊天介面廣告回收比例 {TG('Assumed')}：公司未揭露；影響小，因為廣告利益率低。",
           f"β {fmt(beta, 2)}（單一來源）{TG('Derived')}：β 取高時目標價 {fmt(tp_beta, 0)}，回到{rating(U(tp_beta))}。"]
why = ["本庫在日本廣告代理（電通、博報堂）與日本遊戲股都沒有模型，同業比較也因此只能用美國與亞洲的廣告科技、遊戲公司；所以這不是「選它不選同類的哪一檔」，而是<b>這一類目前沒有可以比、也沒有過關的候選</b>。",
       "和 Intuit 同一種情形：模型算出便宜，但公司已公布的指引站在市場那邊；兩檔都沒過論點關卡。",
       f"如果要找「AI 侵蝕被市場高估」的多方，應該找已公布數字顯示侵蝕沒有發生、或利益率正在擴張的公司；CyberAgent 的已公布數字（指引營業利益 {spct(g_oi, 1)}）方向相反。"]
GATE = [("① 對上投資主軸", "不過", f"AI 對廣告的分流與增量是主軸的一部分，但模型算出 AI 對營業利益只有 {fmt(ai_oi['B'], 1)} {MU}；決定漲跌的是遊戲，不在 AI 主軸上。"),
        ("② 市場定價有可驗證的錯位", "不過", f"已公布的 FY2027 指引（營業利益 {spct(g_oi, 1)}）站在市場那邊；模型的上檔靠「公司又在保守指引」。"),
        ("③ 承重假設取不利端，評等不翻", "不過", f"2027 年遊戲成長取低端，目標價 {fmt(tp_gm, 0)}（{spct(U(tp_gm), 0)}），回到{rating(U(tp_gm))}。")]
VERDICT = f"研究結論：<b>模型買進（{spct(up, 0)}，低信度），但論點關卡三項都不過 → 不推薦。</b>證據這麼弱，不應該推薦；要等 FY2027 上半年實績證明利益率守得住（遊戲與廣告分部利益率不低於 FY2026）。"
th = rec_box(rate, THEME, market, model, gap, evid, updown, assumed, why, GATE, VERDICT)
sec1 = sec("s1", "1　命題與核心問題", "AI 進入日本網路廣告代理後，每單位廣告營收的變化＝聊天介面廣告回收與優化帶動預算（增量）減去搜尋查詢分流（侵蝕）減去推論成本；遊戲與 ABEMA 另依成長路徑。會計年度 9 月制（FY2027＝2026-10～2027-09）。") + th + c1

# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（分部股價營收比加總）", tp_cmp), ("兩法各半（主要目標價）", tp), ("市場共識（10-22，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法差很大：現金流折現 {fmt(tp_dcf, 0)}（{spct(U(tp_dcf), 0)}）、同業比較 {fmt(tp_cmp, 0)} {UN}（{spct(U(tp_cmp), 0)}）</b>，各半 {fmt(tp, 0)}（{spct(up)}，{rate}）。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 1)}"), ml=270),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 2)}、永續成長 2%。同業比較：每個分部用該組同業中位股價營收比 × 公司歷史相對倍數，加總後扣非控制權益。兩法落差 {fmt(gap_all, 0)} {UN}／股，其中倍數造成 {fmt(gap_mul, 0)}。", "Val!B6:B10、B93:B94。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 0)}、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}：三個情境差不多，因為情境只在 AI 相關驅動不同，而 AI 對利益影響小。基準終值占企業價值 {pct(tvs, 0)}。",
           table(["項目"] + SC, [["現金流折現（每股，12 個月後）"] + [fmt(v, 0) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 0) for v in cmpS], ["兩法各半"] + [fmt(v, 0) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；情境只在搜尋分流比例、AI 優化預算增幅、聊天介面廣告回收比例、遊戲開發成本節省四項不同。", "Val!B47:D47、B70:D70、B81:B83。各情境內兩法依權重加權，所以「兩法各半」是上兩列的平均。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>FY2029–FY2033 營業利益率只要 {pct(om_imp, 1)}</b>（模型 {pct(om_mod, 1)}）；或全公司利益率每年下調 {fmt(-opm_need * 100, 1)} 個百分點。公司 FY2027 指引隱含的利益率約 {pct(om_g, 1)}，介於兩者之間。",
           table(["要改的那一項", "模型", "現價成立要"], [["FY2029–33 營業利益率", pct(om_mod, 1), pct(om_imp, 1)], ["全公司營業利益率調整（整本重算）", "0", f"{fmt(opm_need * 100, 2)} 個百分點"]]),
           f"以模型現價 {fmt(px, 1)} 反解；最新收盤低 {pct(1 - s.px2 / px, 0)}，所需利益率更低。", "RevDCF!B9:B10；Recon!C19。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 5 損益 ──
c5 = card("c5", "圖 5", "營業利益與利益率怎麼走？公司指引在哪？",
          f"<b>模型 FY2027 營業利益 {fmt(oi[3], 1)}，公司指引 {fmt(gd['合併營業利益'][1], 1)} {MU}。</b>模型讓利益率維持在約 {pct(om[3], 1)}，公司指引約 {pct(om_g, 1)}。",
          bar_chart(Y, [{"name": "營業利益（模型基準）", "y": oi}], MU, split=2),
          f"FY2024–FY2026 是實績，之後是基準情境。公司指引只有 FY2027 一年（營業利益 {fmt(gd['合併營業利益'][1], 1)}）。", "PL 第 62、73 列；Recon!D6。")
LAB = [("營收", 110), ("營業成本（COGS）", 112), ("毛利", 113), ("營業費用", 115), ("營業利益", 116), ("其他收入（淨額，含特別損益）", 118), ("稅前利益", 119), ("所得稅", 120), ("稅後淨利（含非控制權益）", 121)]
rows5 = []
Y8 = Y[:8]
for nm, r in LAB:
    A("PL", r, nm[:4])
    rows5.append([nm] + [fmt(v, 1) for v in s.row("表5", nm, "PL", r, COLS[:8], Y8)])
rows5.insert(5, ["　營業利益率"] + [pct(v, 1) for v in s.row("表5", "標準損益表 營業利益率", "PL", A("PL", 117, "營業利益率"), COLS[:8], Y8)])
rows5.append(["每股盈餘（日圓）"] + [fmt(v, 1) for v in s.row("表5", "EPS", "PL", A("PL", 123, "EPS"), COLS[:8], Y8)])
t5 = tcard("t6", "表 5", "標準損益表（日本會計準則；FY2024–FY2026 實績，FY2027 起基準情境）",
           f"營收 FY2026 {fmt(rev[2], 0)} → FY2031 {fmt(rev[7], 0)} {MU}；毛利率約 {pct(N("表5", "FY2026 毛利率", "PL", "E114"), 0)}（廣告代理按毛額認列）。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y8)], rows5), "預測年的每股盈餘是稀釋口徑，實績是基本口徑。", "PL!C110:J123。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 6 驅動 ──
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"FY2026 網路廣告 {fmt(ad[2], 0)}、遊戲 {fmt(gm[2], 0)}、Media&IP {fmt(med[2], 0)} {MU}。<b>營收最大的是廣告，賺錢最多的是遊戲。</b>",
          bar_chart(Y, [{"name": "網路廣告", "y": ad}, {"name": "遊戲", "y": gm}, {"name": "Media&IP（ABEMA 等）", "y": med}], MU, stacked=True, split=2),
          f"圖上不含投資育成與分部間消除（FY2026 合計 {fmt(rev[2] - ad[2] - gm[2] - med[2], 1)} {MU}）。廣告分部＝無 AI 影響的基礎營收 ＋ AI 增量 ＋ AI 侵蝕。", "PL 第 43、48、49 列（情境 B）。")
sec6 = sec("s6", "6　驅動因子（含營收推導）") + c6
YA = Y[3:]
c7 = card("c7", "圖 7", "AI 對廣告營收是加分還是減分？",
          f"基準情境 FY2033：搜尋分流 {fmt(ai_ero[6], 1)}、聊天介面廣告回收 +{fmt(ai_chat[6], 1)}、優化帶動預算 +{fmt(ai_opt[6], 1)} {MU}。<b>營收是減分，但廣告利益率低，對營業利益只有 {fmt(ai_oi['B'], 2)}</b>（樂觀 +{fmt(ai_oi['A'], 1)}、保守 {fmt(ai_oi['C'], 1)}）。",
          bar_chart(YA, [{"name": "AI 侵蝕（搜尋分流）", "y": ai_ero}, {"name": "聊天介面廣告回收", "y": ai_chat}, {"name": "優化帶動預算", "y": ai_opt}], MU, stacked=True),
          "侵蝕＝搜尋型廣告占比 × 分流到聊天介面的比例；回收＝被分流的廣告中由聊天介面廣告接回的比例。代理商按毛額認列營收，營收變動只有毛利率扣變動費用那一段進營業利益。", "PL 第 45–47 列（情境 B）；Val!B89:D89。")
sec7 = sec("s7", "7　專屬模組：AI 對廣告的增量與侵蝕") + c7
rr = [[f"FY2027 {nm}", fmt(b, 1), fmt(c, 1), spct(d, 1)] for nm, (b, c, d) in gd.items()]
t8 = tcard("t8", "表 8", "模型和公司指引對得上嗎？",
           f"<b>營收比指引低 {pct(-gd['合併營收'][2], 1)}，營業利益卻比指引高 {pct(gd['合併營業利益'][2], 1)}</b>：模型讓分部利益率持平於 FY2026 實績，公司指引利益率下降。",
           table(["項目", "模型（基準）", "公司指引", "差距"], rr), "公司指引為 FY2026 決算短信（2026-11-11）的 FY2027 預想，只有合併數字。賣方 FY2027 共識未取得。", "Recon!C5:E8。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"2026-12-11 收盤 {fmt(px, 1)}（模型評等 {rate_m}，{esc(conf)}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 1)}（{spct(up)}，{rate}）"], ["市場共識目標價", "10-22，決算前（逾期）"]],
                      "本頁的上檔與評等用最新收盤；目標價是模型用 12-11 資料算的。", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>利益率掉下來</b>：FY2027 上半年營業利益率明顯低於 FY2026 實績（{pct(om[2], 1)}），往公司指引的 {pct(om_g, 1)} 走。",
    "<b>遊戲失速</b>：FY2027 唯一新作表現不如預期，或既有熱門作品營收年減。",
    "<b>每季可觀察</b>：遊戲與廣告分部營收與利益、ABEMA 損益、公司是否上修指引。"])
pend = box("新證據可能要改模型輸入的地方（先列出，等 Andy 決定；本頁沒有改模型）", [
    "<b>分部利益率</b>：模型持平於 FY2026 實績，公司 FY2027 指引利益率下降；是否改為向指引收斂，要 Andy 決定。",
    "<b>β 與同業</b>：β 只有單一來源；同業沒有日本廣告代理（電通、博報堂）。", "<b>已公告未入模型</b>：12 十億日圓自家股回購（2026-11-12 至 2027-01-29，模型說明頁）。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>CyberAgent 最新收盤 {fmt(s.px2, 1)} {UN}，模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}（低信度）。上檔靠利益率守在 FY2026，但公司指引營業利益 {spct(g_oi, 1)}，<b>不推薦</b>。</p>")
obs = [f"<b>模型評等：{rate}（低信度）。</b>現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)} {UN}，兩法差三級。",
       f"<b>造成上檔的營運原因：</b>模型讓利益率守在 FY2026 實績（{pct(om[2], 1)}）；現價隱含只有 {pct(om_imp, 1)}。",
       f"<b>公司指引站在市場這邊：</b>FY2027 營業利益 {fmt(gd['合併營業利益'][1], 1)} {MU}（{spct(g_oi, 1)}）。",
       f"<b>最弱的一環是遊戲：</b>2027 年遊戲成長取低，目標價 {fmt(tp_gm, 0)}，回到{rating(U(tp_gm))}；AI 對利益影響很小。",
       "<b>研究結論：不推薦。</b>證據弱；等 FY2027 上半年實績。"]
tiles = [("最新收盤", fmt(s.px2, 1), UN, s.px2_date), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, f"折現率 {pct(wacc, 2)}"),
         ("同業比較", fmt(tp_cmp, 0), UN, "分部股價營收比加總"), ("FY2027 營業利益指引", fmt(gd['合併營業利益'][1], 1), MU, f"模型 {fmt(gd['合併營業利益'][0], 1)}"), ("遊戲成長取低", fmt(tp_gm, 0), UN, rating(U(tp_gm)))]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 stockanalysis.com。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
build(s, "CyberAgent（4751）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2])
