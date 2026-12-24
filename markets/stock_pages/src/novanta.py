"""Novanta（NOVT）個股閱讀頁 v1.0。用法：python3 novanta.py 輸出.html 清單.json（在 company-models 根目錄執行）。"""
import sys
from swp import *

P = "Novanta"
# 2026-12-21：最新收盤改讀實體 AI 地圖收盤檔（原寫死 12-16 收盤 129.35）；模型改為隨每週收盤重算（tools/physical_px/build_with_px.py）
import csv as _csv, glob as _glob, json as _json, openpyxl as _ox
_q = {r["tk"]: r for r in _csv.DictReader(open("physical_ai/map/data/prices.csv", encoding="utf-8"))}["NOVT"]
s = S(P, "physical_ai/novanta/dist/*Novanta個股模型_v*.xlsx", "美元", "百萬美元", float(_q["close"]), _q["date"],
      f"Yahoo Finance 日線 NOVT（physical_ai/map/data/prices.csv，每週換價；{_q['date']} 收盤）")
_pd = [r[4].value for r in _ox.load_workbook(_glob.glob("physical_ai/novanta/dist/*Novanta個股模型_v*.xlsx")[0], data_only=True)["In"].iter_rows() if r[0].value == "px_date"][0]
MD, MDF = _pd.strftime("%m-%d"), _pd.strftime("%Y-%m-%d")
PX1120 = [i for i in _json.load(open("physical_ai/novanta/px_inputs.json", encoding="utf-8"))["items"] if i["kind"] == "value" and i["sheet"] == "In"][0]["anchor_close"]
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", f"模型現價（{MDF}）", "Val", f"B{A('Val', 12, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 9, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 10, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價（前瞻本益比）", "Val", f"B{A('Val', 11, 'Comparable 目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 18, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 17, '入不敷出判定')}")
gate_v = N("對帳", "FY2026–30 自由現金流扣稅後利息（B）", "Val", f"B{A('Val', 16, '入不敷出判定用')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate == "通過" and rate_m == rating(tp / px - 1)
mv = calc("命題", "11-20 以來股價變動", s.px2 / PX1120 - 1, "最新收盤 ÷ 2026-11-20 收盤 − 1（換價清單錨點）")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 7, "各情境目標價"), "BCD", SC)
dcfS = s.row("表2", "現金流折現（12 個月後）", "Val", A("Val", 4, "DCF 情境價值"), "BCD", SC)
cmpS = s.row("表2", "同業比較", "Val", A("Val", 5, "Comparable（未調整）"), "BCD", SC)
wacc_s = Sx("估值", "折現率／股權成本／永續成長／RONIC", "Val", f"B{A('Val', 28, 'WACC')}")
pe_own27 = N("估值", "現價 ÷ FY2027 調整後 EPS（模型現價）", "Val", f"B{A('Val', 30, '現價 ÷ 情境 B FY2027 調整後 EPS')}")
pe_gaap27 = N("估值", "現價 ÷ FY2027 GAAP EPS（模型現價）", "Val", f"B{A('Val', 32, '現價 ÷ 情境 B FY2027 GAAP EPS')}")
hum30 = N("命題", "人形六維力占 FY2030 營收（基準）", "Val", f"B{A('Val', 33, '人形六維力營收占 FY2030 合併營收')}")
# 反解列的位置隨評等級距變（邊界列數不同）：依「目標價＝現價」與鍵找列（2026-12-21）
def RR(key):
    for r in range(1, 80):
        if str(raw("Recon", f"A{r}") or "").startswith("目標價＝現價") and raw("Recon", f"B{r}") == key:
            return r
    raise AssertionError(("Recon 找不到反解列", key))
eb_need = Sx("表4", "現價成立要的 FY2027 調整後 EBITDA 率", "Recon", f"C{RR('eb27_B')}")
eb_base = N("表4", "FY2027 調整後 EBITDA 率（基準）", "Recon", f"D{RR('eb27_B')}")
pe_need = N("表4", "現價成立要的同業前瞻本益比", "Recon", f"C{RR('pe_med')}")
pe_med = N("表4", "同業前瞻本益比中位（基準）", "Recon", f"D{RR('pe_med')}")
try: eb_need = float(eb_need)   # 換價後反解有數值時以百分比顯示
except ValueError: pass
ga_need = Sx("表4", "AET 2027 年增反解", "Recon", f"C{RR('ga27_B')}")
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

s.sens()
for x in s.sens_rows: x["val"] = x["val"] or x["key"] == "tv_am"   # 終值算法屬估值面
for k, v in s.pairs: v["val"] = v["val"] or k == "tv_am"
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
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>沒有一個換法讓它回到中立。</b>目標價最高的換法是「{short(best["name"], 20)}」：{fmt(best["tp"], 1)} {UN}（{spct(U(best["tp"]))}，{rating(U(best["tp"]))}）；同業本益比取高 {fmt(tp_pe, 1)}（{rating(U(tp_pe))}）、只看樂觀情境 {fmt(tp_A, 1)}（{rating(U(tp_A))}）。以最新收盤算，因為基準剛好在 −50% 界線上，{len(s.sens_rows)} 個換法裡有 {len(flips)} 個由強力放空變放空，回到中立以上的有 {len(to_neu)} 個。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。Novanta 不讀算力層，沒有「量換低」的讀法。",
          "Val!B9；Sens 頁各案。")

shrs_b = N("命題", "ATI 人形份額（基準）", "In", "E50"); shrs_h = N("命題", "ATI 人形份額（高）", "In", "F50")
fcff27 = N("命題", "FY2027 FCFF（基準）", "PL", f"G{A('PL', 71, 'FCFF')}")
mcap = calc("命題", "市值（最新收盤 × 稀釋股數）", s.px2 * N("命題", "稀釋股數", "PL", "G61"), "最新收盤 × PL!G61")
evx = calc("命題", "企業價值 ÷ FY2027 FCFF", (mcap - netdebt) / fcff27, "（市值 − 淨債務格）÷ PL!G71")
tp_shr = byr[R("shr_B", "高")]["tp"]
g27 = calc("命題", "FY2027 營收年增（基準）", rev[3] / rev[2] - 1, "PL!G45 ÷ F45 − 1")
qg = calc("證據", "Q3 營收年增", q['rev'][1] / q['rev'][0] - 1, "Q!C6 ÷ B6 − 1")
ways = [("現金流折現", tp_dcf), ("同業比較（調整後每股盈餘，扣股票報酬）", tp_cmp), ("模型目標價（兩法加權）", tp), ("人形份額取高", tp_shr),
        ("同業本益比取高", tp_pe), ("終值改用替代法", byr[R("tv_alt", "組合")]["tp"]), ("只看樂觀情境（所有換法裡最高）", tp_A)]
assert best["tp"] == tp_A
c0 = card("c0", "圖 1｜本頁最重要的一張", "用哪一種算法，Novanta 才值現在的股價？",
          f"<b>沒有。最寬鬆的換法是 {fmt(best['tp'], 0)} {UN}，最新收盤 {fmt(s.px2, 0)}。</b>現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)}；把人形機器人份額取高也只有 {fmt(tp_shr, 0)}。企業價值（含負債）是 FY2027 預估自由現金流的約 {fmt(evx, 0)} 倍。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=280),
          f"每一列是模型在那個算法或換法下整本重算的 12 個月目標價；長條顏色＝用最新收盤算的評等。共試了 {len(s.sens_rows)} 個換法，最高的是只看樂觀情境。", "Val!B9:B11；Sens 頁各案。")
T1 = [["① 生意方向是對的：已在出貨的實體 AI 零組件，訂單在成長",
       f"FY2027 營收 {spct(g27, 0)}、調整後 EBITDA 率 {pct(ebr[3], 1)}，取公司初步框架（15% 以上、20% 以上）的下限",
       f"第三季營收 {spct(qg, 0)}、訂單 +29%（不含 Riverpoint +18%）{TG('Interested-party')}",
       "成立。看空的不是生意"],
      ["② 公司口徑的獲利比 GAAP 好看很多",
       f"FY2027 調整後每股盈餘 {fmt(aeps[3], 2)}，GAAP {fmt(eps[3], 2)} 美元；GAAP 營業利益率 {pct(om[3], 1)}",
       f"第三季 GAAP 營業利益 {fmt(q['oi'][0], 1)} → {fmt(q['oi'][1], 1)} {MU}、GAAP 每股盈餘 {fmt(q['eps'][0], 2)} → {fmt(q['eps'][1], 2)}，營收卻在成長 {TG('Verified')}；Stockport 廠停工到 2027 年第一季",
       "支持看空"],
      ["③ 賺到的現金撐不起市值",
       f"FY2027 自由現金流 {fmt(fcff27, 0)} {MU}；市值 {fmt(mcap, 0)}、淨債務 {fmt(-netdebt, 0)}，企業價值是它的約 {fmt(evx, 0)} 倍",
       f"現價要 FY2027 調整後 EBITDA 率 {(pct(eb_need, 1) if isinstance(eb_need, float) else esc(eb_need))}（模型 {pct(eb_base, 1)}，FY2026 指引約 {pct(ebr[2], 1)}）；公司沒有給過這種指引",
       "支持看空，是主要理由"],
      ["④ 人形機器人營收太小，撐不起實體 AI 的倍數",
       f"六維力感測 FY2030 {fmt(hum[6], 0)} {MU}，占營收 {pct(hum30, 1)}；ATI 份額基準 {pct(shrs_b, 0)} {TG('Assumed')}",
       f"公司沒有揭露人形營收；份額取 {pct(shrs_h, 0)} 目標價 {fmt(tp_shr, 0)}（{spct(U(tp_shr))}，只多 {fmt(tp_shr - tp, 1)} {UN}）",
       "方向成立，數字是假設"],
      ["⑤ 倍數：市場可以繼續當它是題材股",
       f"同業前瞻本益比 {fmt(pe_med, 1)} 倍 {TG('Analogy')}（11 家：自動化與傳動 6、視覺與量測 3、醫療器材 2）；取高 {fmt(tp_pe, 0)}，評等是{rating(U(tp_pe))}",
       f"現價是 FY2027 調整後每股盈餘的 {fmt(pe27_now, 0)} 倍；11-20 以來股價 {spct(mv, 0)}，沒查到公司消息",
       "放空的主要風險"]]
t1 = tcard("t1", "表 1", "看空的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           "<b>看空的是價格，不是生意。</b>②③有已公布的數字支持；④的方向對、數字是假設；⑤是放空的主要風險，股價近一個月的漲幅還沒有解釋。",
           table(["命題", "模型怎麼設", "已公布的證據與反解", "判讀"], T1, num_from=9),
           "第三季數字取自 2026-11-10 財報（模型的季度頁轉錄）；訂單與框架是公司的說法，只作對照。現價成立條件以模型現價反解（模型已用最新收盤重算）。", "PL；Q；Recon!C13:D16；Sens；Val!B33。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>Novanta 做工業精密元件（AET，含 ATI 六維力感測器）與醫療元件，力感測器是已經在出貨的人形機器人零組件，生意方向沒問題。但人形只占 FY2030 營收 {pct(hum30, 1)}，股價卻是調整後每股盈餘的 {fmt(pe27_now, 0)} 倍；模型看空的是價格。<b>核心問題：有沒有任何合理算法，讓它值現在的股價？</b>會計年度＝日曆年。") + c0 + t1 + c1

four = [("現金流折現", tp_dcf), ("同業比較（前瞻本益比）", tp_cmp), ("兩法加權（主要目標價）", tp)]
c2 = card("c2", "圖 2", "三個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法都遠低於現價：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}</b>，加權 {fmt(tp, 1)}（{spct(up)}，{rate}）。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate]], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=230),
          f"目標價是 12 個月後的價值。折現率／股權成本／永續成長／RONIC：{esc(wacc_s)}；股票報酬當成本；終值把併購無形資產攤銷加回（非現金）。同業比較：同業前瞻本益比中位 {fmt(pe_med, 1)} 倍 × FY2028 調整後每股盈餘扣稅後股票報酬（相對倍數未調整，缺歷史讀數）。賣方目標價未取得。", "Val!B9:B11。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>三個情境都比最新收盤低 {fmt(-max(U(v) for v in tpS) * 100, 0)}% 以上</b>。",
           table(["項目"] + SC, [["現金流折現（12 個月後）"] + [fmt(v, 1) for v in dcfS], ["同業比較"] + [fmt(v, 1) for v in cmpS], ["兩法加權"] + [fmt(v, 1) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；情境差在 AET 與醫療成長、EBITDA 率、人形份額與毛利率調整。", "Val!B4:D7。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>FY2027 調整後 EBITDA 率要 {(pct(eb_need, 1) if isinstance(eb_need, float) else esc(eb_need))}（模型 {pct(eb_base, 1)}）</b>，或同業本益比 {fmt(pe_need, 1)} 倍（模型 {fmt(pe_med, 1)}）；AET 2027 年成長怎麼調都不夠。",
           table(["要改的那一項（整本重算）", "模型", "現價成立要"], [["FY2027 調整後 EBITDA 率", pct(eb_base, 1), (pct(eb_need, 1) if isinstance(eb_need, float) else esc(eb_need))], ["同業前瞻本益比中位", fmt(pe_med, 1), fmt(pe_need, 1)], ["AET 2027 年增", pct(N("表4", "AET 2027 年增（基準）", "Recon", f"D{RR('ga27_B')}"), 0), esc(ga_need)]]),
           f"以模型現價 {fmt(px, 2)}（{MDF} 收盤）反解；寫「無解」表示在搜尋區間內怎麼調都不夠。", "Recon!C13:D19。")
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
           table([MU] + [y + ("" if i < 2 else " 預估") for i, y in enumerate(Y7)], rows5), "調整後每股盈餘是公司口徑，排除攤銷與股票報酬；同業比較再扣掉稅後股票報酬，因為多數同業的盈餘已把它列為費用。", "PL!D45:J63。")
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
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{MDF} 收盤 {fmt(px, 2)}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"], ["模型重算", f"{MDF}（每週隨收盤重算；11-20 以來股價 {spct(mv, 0)}）"]],
                      f"本頁的上檔與評等用最新收盤；目標價是模型用 {MDF} 收盤重算的。", "", "Val；README。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>人形營收被證實</b>：公司揭露人形或機器人六維力營收，且規模遠高於模型（模型基準 FY2030 {fmt(hum[6], 0)} {MU}）。",
    f"<b>利潤率跳升</b>：FY2027 調整後 EBITDA 率明顯高於模型的 {pct(ebr[3], 1)}，且 GAAP 營業利益同步改善。",
    "<b>每季可觀察</b>：Stockport 2027 年第一季是否復工、淨債務 ÷ EBITDA 是否下降、不含併購的訂單成長。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    f"<b>股價</b>：11-20 以來漲 {pct(mv, 0)}，原因未查到，要另查。", "<b>同業</b>：視覺與量測、醫療器材五家是資料商頁面值，沒有隨收盤換價；沒有歷史相對倍數（相對倍數＝1）；賣方目標價未取得。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>Novanta 最新收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。看空的是價格不是生意：人形機器人只占 FY2030 營收 {pct(hum30, 1)}，企業價值（含負債）卻是 FY2027 預估自由現金流的約 {fmt(evx, 0)} 倍。</p>")
obs = [f"<b>評等：{rate}。看空價格，不看空生意。</b>上檔 {spct(up)}，離強力放空與放空的界線（−50%）只有 {fmt(abs(up + 0.5) * 100, 1)} 個百分點；{'同業多一家少一家就會換級，方向（放空）穩定、級數不穩定。' if abs(up + 0.5) < 0.05 else '同業改用本益比較高的一群會變成放空，方向（看空）穩定。'}模型的營收與利潤率取公司自己框架的下限。",
       f"<b>為什麼看空：現金撐不起市值。</b>FY2027 自由現金流 {fmt(fcff27, 0)} {MU}，企業價值是它的約 {fmt(evx, 0)} 倍；GAAP 每股盈餘只有 {fmt(eps[3], 2)}（調整後 {fmt(aeps[3], 2)}）。",
       f"<b>證據：</b>第三季營收 {spct(qg, 0)}，GAAP 營業利益卻由 {fmt(q['oi'][0], 1)} 降到 {fmt(q['oi'][1], 1)} {MU}；最寬鬆的換法目標價 {fmt(best['tp'], 0)}，仍遠低於現價。",
       f"<b>放空的主要風險：題材。</b>11-20 以來股價 {spct(mv, 0)}，沒查到公司消息；市場可能繼續把它當人形機器人股定價。",
       f"<b>最需要觀察：</b>公司是否揭露人形營收（模型 FY2030 {fmt(hum[6], 0)} {MU}）；FY2027 調整後 EBITDA 率是否明顯高於 {pct(ebr[3], 1)}。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "股票報酬當成本"),
         ("同業比較", fmt(tp_cmp, 1), UN, f"本益比 {fmt(pe_med, 1)} 倍"), ("人形占 FY2030 營收", pct(hum30, 1), "", "基準情境"), ("11-20 以來股價", spct(mv, 0), "", "原因未查到")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance（地圖每週換價檔）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
build(s, "Novanta（NOVT）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.2", rec=False)
