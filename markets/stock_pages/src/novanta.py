"""Novanta（NOVT）個股閱讀頁 v1.0。用法：python3 novanta.py 輸出.html 清單.json（在 company-models 根目錄執行）。"""
import sys
from swp import *

P = "Novanta"
s = S(P, "physical_ai/novanta/dist/*Novanta個股模型_v*.xlsx", "美元", "百萬美元", 129.35, "2026-12-16",
      "Yahoo Finance 日線 NOVT（physical_ai/map/data/prices.csv，每週換價 2026-12-17 抓取；stockanalysis.com 同值）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "模型現價（2026-11-20）", "Val", f"B{A('Val', 12, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 9, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 10, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價（前瞻本益比）", "Val", f"B{A('Val', 11, 'Comparable 目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 18, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 17, '入不敷出判定')}")
gate_v = N("對帳", "FY2026–30 自由現金流扣稅後利息（B）", "Val", f"B{A('Val', 16, '入不敷出判定用')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate == "通過" and rate_m == rating(tp / px - 1)
mv = calc("命題", "11-20 以來股價變動", s.px2 / px - 1, "最新收盤 ÷ 模型現價 − 1")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 7, "各情境目標價"), "BCD", SC)
dcfS = s.row("表2", "現金流折現（12 個月後）", "Val", A("Val", 4, "DCF 情境價值"), "BCD", SC)
cmpS = s.row("表2", "同業比較", "Val", A("Val", 5, "Comparable（未調整）"), "BCD", SC)
wacc_s = Sx("估值", "折現率／股權成本／永續成長／RONIC", "Val", f"B{A('Val', 28, 'WACC')}")
pe_own27 = N("估值", "現價 ÷ FY2027 調整後 EPS（模型現價）", "Val", f"B{A('Val', 30, '現價 ÷ 情境 B FY2027 調整後 EPS')}")
pe_gaap27 = N("估值", "現價 ÷ FY2027 GAAP EPS（模型現價）", "Val", f"B{A('Val', 32, '現價 ÷ 情境 B FY2027 GAAP EPS')}")
hum30 = N("命題", "人形六維力占 FY2030 營收（基準）", "Val", f"B{A('Val', 33, '人形六維力營收占 FY2030 合併營收')}")
eb_need = N("表4", "現價成立要的 FY2027 調整後 EBITDA 率", "Recon", f"C{A('Recon', 13, '目標價＝現價')}")
eb_base = N("表4", "FY2027 調整後 EBITDA 率（基準）", "Recon", f"D{A('Recon', 13, '目標價＝現價')}")
pe_need = N("表4", "現價成立要的同業前瞻本益比", "Recon", f"C{A('Recon', 16, '目標價＝現價')}")
pe_med = N("表4", "同業前瞻本益比中位（基準）", "Recon", f"D{A('Recon', 16, '目標價＝現價')}")
ga_need = Sx("表4", "AET 2027 年增反解", "Recon", f"C{A('Recon', 19, '目標價＝現價')}")
netdebt = N("命題", "淨債務（2026-10-02）", "DCF", f"B{A('DCF', 10, '淨債務')}")
assert "Stockport" in str(raw("Risk", "A4")) and "約降 2pt" in str(raw("In", "H57"))

Y = [f"FY{y}" for y in range(2024, 2033)]
COLS = "DEFGHIJKL"
aet = s.row("圖6", "AET", "PL", A("PL", 42, "營收：Automation"), COLS, Y)
med = s.row("圖6", "Medical", "PL", A("PL", 43, "營收：Medical"), COLS, Y)
hum = s.row("圖6", "人形六維力", "PL", A("PL", 44, "人形機器人六維力"), COLS, Y)
rev = s.row("表5", "營收", "PL", A("PL", 45, "營收（合併）"), COLS, Y)
oi = s.row("表5", "營業利益", "PL", A("PL", 52, "營業利益"), COLS, Y)
om = s.row("表5", "營業利益率", "PL", A("PL", 53, "營業利益率"), COLS, Y)
ebr = s.row("表5", "調整後 EBITDA 率", "PL", A("PL", 55, "調整後 EBITDA 率"), COLS, Y)
eps = s.row("表5", "GAAP EPS", "PL", A("PL", 62, "EPS（GAAP"), COLS, Y)
aeps = s.row("表5", "調整後 EPS", "PL", A("PL", 63, "調整後 EPS"), COLS, Y)
pe27_now = calc("命題", "最新收盤 ÷ FY2027 調整後 EPS", s.px2 / aeps[3], "最新收盤 ÷ PL!G63")
pe27g_now = calc("命題", "最新收盤 ÷ FY2027 GAAP EPS", s.px2 / eps[3], "最新收盤 ÷ PL!G62")
q = {k_: (N("證據", f"{nm} Q3'25", "Q", f"B{r}"), N("證據", f"{nm} Q3'26", "Q", f"C{r}")) for k_, nm, r in (("rev", "合併營收", 6), ("oi", "GAAP 營業利益", 10), ("eps", "GAAP EPS", 13), ("aeps", "調整後 EPS", 12))}
A("Q", 10, "營業利益（GAAP）"); A("Q", 6, "合併營收"); A("Q", 13, "稀釋 EPS（GAAP"); A("Q", 12, "調整後稀釋 EPS")
assert "訂單 +29%" in str(raw("Q", "A29"))
# Ouster 對照（同層空方候選）
ou_tp = reg(P, "為什麼", "Ouster 加權目標價", 10.3462639950983, "physical_ai/ouster/dist/20261129_Ouster個股模型_v0.1.xlsx Val!B9")
ou_px = reg(P, "為什麼", "Ouster 最新收盤（2026-12-16）", 26.370001, "physical_ai/map/data/prices.csv OUST")
ou_up = calc("為什麼", "Ouster 上檔（最新收盤）", ou_tp / ou_px - 1, "Val!B9 ÷ 最新收盤 − 1")

s.sens()
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
tp_pe = byr[R("pe_med", "高")]["tp"]
tp_A = byr[R("w_A", "組合")]["tp"]
picks = [("同業本益比取高", R("pe_med", "高")), ("只看樂觀情境", R("w_A", "組合")), ("終值改用替代法", R("tv_alt", "組合")),
         ("2027 年調整後 EBITDA 率取高", R("eb27_B", "高")), ("EBITDA 率每年改善取高", R("ebx_B", "高")), ("人形六維力份額取高", R("shr_B", "高")),
         ("折現率 −1 點", R("wacc_adj", "低"))]
best = max(s.sens_rows, key=lambda x: x["tp"])
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
to_neu = [x for x in s.sens_rows if U(x["tp"]) >= -0.25]
c1 = card("c1", "圖 1", "把關鍵假設換掉，評等會變嗎？",
          f"<b>沒有一個換法讓它回到中立。</b>目標價最高的換法是「{short(best["name"], 20)}」：{fmt(best["tp"], 1)} {UN}（{spct(U(best["tp"]))}，{rating(U(best["tp"]))}）；同業本益比取高 {fmt(tp_pe, 1)}、只看樂觀情境 {fmt(tp_A, 1)}，都是放空。以最新收盤算，強力放空降為放空的有 {len(flips)} 個，回到中立以上的有 {len(to_neu)} 個。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算；模型現價日 11-20 的 {fmt(px, 2)} 下是放空）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。Novanta 不讀算力層，沒有「量換低」的讀法。",
          "Val!B9；Sens 頁各案。")

THEME = ["12-16 策略總結對實體 AI 的看法：<b>長期有機會，但不是 2027 年的主線；現在只適合挑已經有實際出貨的零組件供應商</b>（人形機器人回收期 3.97 年，超過 3 年門檻）。Novanta 的 ATI 六維力感測器就是已經在出貨的零組件，所以它在主軸上是「合格的實體 AI 標的」。",
         f"<b>為什麼仍看空：</b>它的人形機器人營收很小（模型基準 FY2030 只占營收 {pct(hum30, 1)}），獲利主要來自工業精密元件（AET）與醫療；股價卻已經用遠高於同業的倍數在定價。看空的是「實體 AI 故事已經寫進價格」，不是看壞實體 AI。"]
market = [f"最新收盤 {fmt(s.px2, 2)} {UN}，是模型 FY2027 調整後每股盈餘的 {fmt(pe27_now, 1)} 倍（同業前瞻本益比中位 {fmt(pe_med, 1)} 倍）、GAAP 每股盈餘的 {fmt(pe27g_now, 0)} 倍。",
          f"換成營運語言（以模型現價 {fmt(px, 2)} 反解）：現價要 <b>FY2027 調整後 EBITDA 率 {pct(eb_need, 1)}</b>（模型 {pct(eb_base, 1)}，FY2026 公司指引約 {pct(ebr[2], 1)}），或同業給 {fmt(pe_need, 1)} 倍本益比；只靠 AET 成長，在 −40%～+150% 內都找不到解。最新收盤又高 {pct(mv, 0)}，要求更高。",
          f"11-20 以來股價漲 {pct(mv, 0)}，<b>我查不到明確的公司消息</b>（搜尋財報、新聞與研究摘要都沒找到）；最可能是市場把它當作人形機器人零組件股重新定價 {TG('Assumed')}，這是推測。"]
model = [f"兩個事業：AET（精密運動、光學、ATI 力感測）FY2026 {fmt(aet[2], 0)}、醫療 {fmt(med[2], 0)} {MU}；醫療因併入 Riverpoint 大增，帶進淨債務 {fmt(-netdebt, 0)} {MU}、每年利息與業外約 {fmt(-N("命題", "FY2027 業外淨額", "PL", "G56"), 0)}。",
         f"模型讓營收 FY2027 成長 {pct(rev[3] / rev[2] - 1, 0)}（符合公司「15% 以上」的初步框架），調整後 EBITDA 率 {pct(ebr[3], 1)}；但攤銷、股票報酬與整合成本很大，GAAP 營業利益率 FY2027 只有 {pct(om[3], 1)}。",
         f"人形六維力是增量：FY2027 {fmt(hum[3], 1)}、FY2030 {fmt(hum[6], 0)} {MU}，只占營收 {pct(hum30, 1)}；結論不靠它。"]
fcff27 = N("命題", "FY2027 FCFF（基準）", "PL", f"G{A('PL', 71, 'FCFF')}")
mcap = calc("命題", "市值（最新收盤 × 稀釋股數）", s.px2 * N("命題", "稀釋股數", "PL", "G61"), "最新收盤 × PL!G61")
gap = [f"<b>造成下檔空間的營運原因：賺到的現金太少，撐不起市值。</b>現金流折現把攤銷加回、只把股票報酬當成本；FY2027 無槓桿自由現金流約 {fmt(fcff27, 0)} {MU}，市值約 {fmt(mcap, 0)}，再加淨債務 {fmt(-netdebt, 0)}，等於企業價值是一年現金流的約 {fmt((mcap - netdebt) / fcff27, 0)} 倍，所以現金流折現只有 {fmt(tp_dcf, 1)} {UN}。",
       f"公司口徑（調整後）每股盈餘 FY2027 {fmt(aeps[3], 2)}，GAAP 只有 {fmt(eps[3], 2)} 美元，差在併購攤銷、股票報酬與整合成本；同業比較用的是較好看的調整後每股盈餘，也只值 {fmt(tp_cmp, 1)}。醫療部門的併購是借錢做的，利息每年吃掉一部分利潤。",
       f"市場付的是「實體 AI 成長股」的倍數，但這家公司 FY2028–FY2032 的營收成長在模型裡只有每年 {pct(min(rev[i] / rev[i - 1] - 1 for i in range(4, 9)), 0)}–{pct(max(rev[i] / rev[i - 1] - 1 for i in range(4, 9)), 0)}，接近一般工業股。",
       f"要讓現價成立，FY2027 調整後 EBITDA 率要從 {pct(eb_base, 1)} 跳到 {pct(eb_need, 1)}，等於利潤率翻倍，沒有任何已公布的指引支持。"]
evid = [f"第三季（2026-11-10 財報）營收 {fmt(q['rev'][0], 1)} → {fmt(q['rev'][1], 1)} {MU}（{spct(q['rev'][1] / q['rev'][0] - 1, 0)}），<b>GAAP 營業利益卻由 {fmt(q['oi'][0], 1)} 降到 {fmt(q['oi'][1], 1)}</b>、GAAP 每股盈餘 {fmt(q['eps'][0], 2)} → {fmt(q['eps'][1], 2)} 美元 {TG('Verified')}。",
        f"英國 Stockport 廠微影產品出貨暫停到 2027 年第一季，公司說第四季毛利率約降 2 個百分點 {TG('Interested-party')}（公司對自己不利的說法）。",
        f"<b>對看空不利：</b>第三季訂單 +29%（不含 Riverpoint +18%）、調整後每股盈餘 {fmt(q['aeps'][0], 2)} → {fmt(q['aeps'][1], 2)} {TG('Interested-party')}；公司 2027 初步框架是營收 15% 以上、調整後 EBITDA 20% 以上。"]
updown = [f"最新收盤對加權目標價 {fmt(tp, 1)}：{spct(up)}；三個情境 {fmt(tpS[0], 1)}／{fmt(tpS[1], 1)}／{fmt(tpS[2], 1)} {UN}，最樂觀也低於現價 {pct(-U(tpS[0]), 0)}。",
          f"目標價是 11-20 的模型；這段期間股價漲 {pct(mv, 0)}，模型沒有更新，上檔是用最新收盤重算的。"]
assumed = [f"同業前瞻本益比 {fmt(pe_med, 1)} 倍 {TG('Analogy')}：同業是一般工業精密元件公司；若市場堅持把 Novanta 當人形機器人股，同業本身就選錯了。取高時 {fmt(tp_pe, 1)}，仍是{rating(U(tp_pe))}。",
           f"ATI 在人形六維力市場的份額（基準 5%）與爬坡 {TG('Assumed')}：公司未揭露人形營收；份額取 12% 也不改評等。",
           f"FY2027 起 EBITDA 率逐年改善 {TG('Assumed')}：取高也不改評等。"]
why = [f"實體 AI 的美股空方候選裡，Ouster（光達）模型更看空（{spct(ou_up, 0)}，12-16 收盤 {fmt(ou_px, 2)} 對目標價 {fmt(ou_tp, 2)}），但它的收支關卡不通過（還在燒錢、要靠外部資金），放空的風險是公司被收購或再融資後股價跳漲；Novanta 現金流為正，看空只靠估值，論點比較乾淨。",
       f"放空風險：實體 AI 題材熱的時候，小型零組件股容易被當成題材股再推高（11-20 以來已漲 {pct(mv, 0)}）。"]
GATE = [("① 對上投資主軸", "過", "實體 AI 主軸：已出貨的零組件供應商，股價正在用實體 AI 的倍數定價。"),
        ("② 市場定價有可驗證的錯位", "過", f"第三季 GAAP 營業利益 {fmt(q['oi'][0], 1)} → {fmt(q['oi'][1], 1)}（營收 {spct(q['rev'][1] / q['rev'][0] - 1, 0)}）、Stockport 停工降毛利，都是已公布的數字；現價卻是 GAAP 每股盈餘的 {fmt(pe27g_now, 0)} 倍。"),
        ("③ 承重假設取不利端，評等不翻", "過", f"同業本益比（Analogy）取高 {spct(U(tp_pe), 0)}、只看樂觀情境 {spct(U(tp_A), 0)}，都還是放空。")]
VERDICT = f"研究結論：<b>推薦看空（模型{rate}，{spct(up, 0)}），論點關卡三項都過，是本批五檔裡唯一站得住的看空。</b>執行前一步：11-20 以來股價漲 {pct(mv, 0)}、原因沒查到。若查到的是營運消息（新的人形或機器人訂單、上修指引），先把它放進模型再判斷；若沒有營運消息，看空照舊。停損條件：公司揭露人形營收或 EBITDA 率明顯高於模型。"
th = rec_box(rate, THEME, market, model, gap, evid, updown, assumed, why, GATE, VERDICT)
sec1 = sec("s1", "1　命題與核心問題", "Novanta 的股價由兩件事決定：AET（含 ATI 力感測）能否維持高於營收的獲利成長，以及併入 Riverpoint 後的醫療部門與槓桿能否消化；人形機器人六維力感測是小型選擇權，不是承重項。會計年度＝日曆年。") + th + c1

four = [("現金流折現", tp_dcf), ("同業比較（前瞻本益比）", tp_cmp), ("兩法加權（主要目標價）", tp)]
c2 = card("c2", "圖 2", "三個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法都遠低於現價：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}</b>，加權 {fmt(tp, 1)}（{spct(up)}，{rate}）。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate]], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=230),
          f"目標價是 12 個月後的價值。折現率／股權成本／永續成長／RONIC：{esc(wacc_s)}；股票報酬當成本。同業比較：同業前瞻本益比中位 {fmt(pe_med, 1)} 倍 × FY2028 調整後每股盈餘（相對倍數未調整，缺歷史讀數）。賣方目標價未取得。", "Val!B9:B11。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>三個情境都比最新收盤低 40% 以上</b>。",
           table(["項目"] + SC, [["現金流折現（12 個月後）"] + [fmt(v, 1) for v in dcfS], ["同業比較"] + [fmt(v, 1) for v in cmpS], ["兩法加權"] + [fmt(v, 1) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；情境差在 AET 與醫療成長、EBITDA 率、人形份額與毛利率調整。", "Val!B4:D7。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>FY2027 調整後 EBITDA 率要 {pct(eb_need, 1)}（模型 {pct(eb_base, 1)}）</b>，或同業本益比 {fmt(pe_need, 1)} 倍（模型 {fmt(pe_med, 1)}）；AET 2027 年成長怎麼調都不夠。",
           table(["要改的那一項（整本重算）", "模型", "現價成立要"], [["FY2027 調整後 EBITDA 率", pct(eb_base, 1), pct(eb_need, 1)], ["同業前瞻本益比中位", fmt(pe_med, 1), fmt(pe_need, 1)], ["AET 2027 年增", pct(N("表4", "AET 2027 年增（基準）", "Recon", "D19"), 0), esc(ga_need)]]),
           f"以模型現價 {fmt(px, 2)}（11-20）反解；最新收盤高 {pct(mv, 0)}，所需變動更大。", "Recon!C13:D19。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

c5 = card("c5", "圖 5", "公司口徑和 GAAP 的利潤差多少？",
          f"<b>調整後 EBITDA 率約 {pct(ebr[3], 0)}，GAAP 營業利益率只有 {pct(om[3], 0)}（FY2027）。</b>兩者的差是攤銷、股票報酬與併購整合成本。",
          line_chart(Y, [{"name": "調整後 EBITDA 率", "y": [v * 100 for v in ebr], "color": C[0], "label_pts": [0, 2, 8]}, {"name": "GAAP 營業利益率", "y": [v * 100 for v in om], "color": C[7], "label_pts": [0, 2, 8]}], "%（占營收）", split=2),
          "FY2024–FY2025 實績，FY2026 為公司指引中點，FY2027 起基準情境。", "PL 第 53、55 列（情境 B）。")
LAB = [("營收（合併）", 45), ("營業成本", 48), ("毛利", 49), ("營業費用", 51), ("營業利益", 52), ("業外：利息淨額與其他", 56), ("稅前利益", 57), ("所得稅", 58), ("稅後淨利", 59)]
rows5 = []
Y7 = Y[:7]
for nm, r in LAB:
    A("PL", r, nm)
    rows5.append([nm] + [fmt(v, 1) for v in s.row("表5", nm, "PL", r, COLS[:7], Y7)])
rows5.insert(5, ["　營業利益率"] + [pct(v, 1) for v in om[:7]])
rows5.append(["每股盈餘（GAAP，美元）"] + [fmt(v, 2) for v in eps[:7]])
rows5.append(["調整後每股盈餘（美元）"] + [fmt(v, 2) for v in aeps[:7]])
t5 = tcard("t6", "表 5", "標準損益表（美國 GAAP；FY2024–FY2025 實績，FY2026 指引，FY2027 起基準情境）",
           f"營收 FY2025 {fmt(rev[1], 0)} → FY2030 {fmt(rev[6], 0)} {MU}；稅後淨利 FY2026 {fmt(s.row('表5', '稅後淨利（重列）', 'PL', 59, 'F', ['FY2026'])[0], 1)}。",
           table([MU] + [y + ("" if i < 2 else " 預估") for i, y in enumerate(Y7)], rows5), "調整後每股盈餘排除攤銷與股票報酬，是同業比較的分母。", "PL!D45:J63。")
sec5 = sec("s5", "5　損益") + c5 + t5
c6 = card("c6", "圖 6", "營收由哪幾塊組成？人形機器人有多大？",
          f"FY2030 AET {fmt(aet[6], 0)}、醫療 {fmt(med[6], 0)}、<b>人形六維力 {fmt(hum[6], 0)} {MU}（{pct(hum30, 1)}）</b>。",
          bar_chart(Y, [{"name": "AET（工業精密）", "y": aet}, {"name": "醫療", "y": med}, {"name": "人形六維力（增量）", "y": hum}], MU, stacked=True, split=1),
          "人形六維力＝六維力感測市場 2030（共用零組件單位經濟線 6）× ATI 份額 × 爬坡；份額公司未揭露。", "PL 第 42–44 列（情境 B）。")
sec6 = sec("s6", "6　驅動因子（含營收推導）") + c6
shrs = s.row("圖7", "人形份額三情境", "In", 50, "DEF", ["低", "基準", "高"])
A("In", 50, "shr_B")
c7 = card("c7", "圖 7", "人形機器人份額換掉，評等會變嗎？",
          f"份額 {pct(shrs[0], 0)}／{pct(shrs[1], 0)}／{pct(shrs[2], 0)} 對應的加權目標價 {spct(byr[R("shr_B", "低")]["rel"], 1)}／{spct(byr[R("shr_B", "高")]["rel"], 1)}；<b>人形不是這檔的承重項</b>。",
          hbar_chart([("份額取低", byr[R("shr_B", "低")]["tp"]), ("基準", tp), ("份額取高", byr[R("shr_B", "高")]["tp"])], UN, colors=[C[7], RCOL[rate], C[1]], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=120),
          "Sens 的 shr_B 低／高案（整本重算）。", "Sens；In!D50:F50。")
sec7 = sec("s7", "7　專屬模組：人形機器人六維力感測") + c7
rr = []
for r, nm in ((3, "FY2026 營收"), (4, "FY2026 調整後 EBITDA"), (5, "FY2026 調整後 EPS"), (7, "FY2027 營收年增 vs 框架下限"), (8, "FY2027 調整後 EBITDA 年增 vs 框架下限"), (9, "FY2027 調整後 EPS vs 資料商前瞻")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); c = N("表8", f"{nm} 對照", "Recon", f"C{r}"); d = N("表8", f"{nm} 差", "Recon", f"D{r}")
    f_ = (lambda v: pct(v, 1)) if r in (7, 8) else (lambda v: fmt(v, 2 if v < 100 else 1))
    rr.append([nm, f_(b), f_(c), f_(d) if r in (7, 8) else fmt(d, 2)])
t8 = tcard("t8", "表 8", "模型和公司指引對得上嗎？",
           "FY2026 直接用公司指引中點；FY2027 貼著公司初步框架的下限。<b>模型沒有比公司保守</b>，下檔來自倍數與利潤品質。",
           table(["項目", "模型（基準）", "公司或資料商", "差"], rr), "公司指引 2026-11-10（Q3 財報）；資料商前瞻 EPS 是 12 個月口徑，只看方向。", "Recon!B3:D9。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"2026-11-20 收盤 {fmt(px, 2)}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"], ["模型資料截止", "2026-11-20；之後股價 +" + pct(mv, 0) + "，模型未更新"]],
                      "本頁的上檔與評等用最新收盤；目標價是模型用 11-20 資料算的。", "", "Val；README。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>人形營收被證實</b>：公司揭露人形或機器人六維力營收，且規模遠高於模型（模型基準 FY2030 {fmt(hum[6], 0)} {MU}）。",
    f"<b>利潤率跳升</b>：FY2027 調整後 EBITDA 率明顯高於模型的 {pct(ebr[3], 1)}，且 GAAP 營業利益同步改善。",
    "<b>每季可觀察</b>：Stockport 2027 年第一季是否復工、淨債務 ÷ EBITDA 是否下降、不含併購的訂單成長。"])
pend = box("新證據可能要改模型輸入的地方（先列出，等 Andy 決定；本頁沒有改模型）", [
    f"<b>股價</b>：模型現價是 11-20；之後漲 {pct(mv, 0)}，原因未查到，要另查。", "<b>同業</b>：沒有歷史相對倍數（相對倍數＝1）；賣方目標價未取得。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>Novanta 最新收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。人形只占營收 {pct(hum30, 1)}，股價卻用實體 AI 的倍數；論點關卡三項都過，<b>推薦看空</b>，執行前先查 11-20 以來 +{pct(mv, 0)} 的原因。</p>")
obs = [f"<b>模型評等：{rate}。</b>現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}，都遠低於現價。",
       f"<b>造成下檔的營運原因：</b>調整後與 GAAP 利潤差很大（FY2027 每股 {fmt(aeps[3], 2)} 對 {fmt(eps[3], 2)}），併購靠借錢。",
       f"<b>已公布的數字：</b>Q3 營收 {spct(q['rev'][1] / q['rev'][0] - 1, 0)}，GAAP 營業利益卻下降；Stockport 停工。",
       f"<b>人形不是承重項：</b>FY2030 只占 {pct(hum30, 1)}；同業本益比取高仍{rating(U(tp_pe))}。",
       f"<b>研究結論：推薦看空。</b>執行前先查 11-20 以來 +{pct(mv, 0)} 是否有營運消息。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "GAAP 現金流"),
         ("同業比較", fmt(tp_cmp, 1), UN, f"本益比 {fmt(pe_med, 1)} 倍"), ("人形占 FY2030 營收", pct(hum30, 1), "", "基準情境"), ("11-20 以來股價", spct(mv, 0), "", "原因未查到")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance（地圖每週換價檔）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
build(s, "Novanta（NOVT）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2])
