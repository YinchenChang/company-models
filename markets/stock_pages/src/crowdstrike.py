"""CrowdStrike（CRWD）個股閱讀頁 v1.0。用法：python3 crowdstrike.py 輸出.html 清單.json（在 company-models 根目錄執行）。"""
import sys
from swp import *
from pai import model_close, reclass

P = "CrowdStrike"
GLOB = "software_ai/crowdstrike/dist/*CrowdStrike個股模型_v*.xlsx"
_px, _pxd, _ = model_close(GLOB)
s = S(P, GLOB, "美元", "百萬美元", _px, _pxd, "Yahoo Finance 日線收盤（AI 軟體地圖每週換價寫入模型 Val 頁現價）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", f"模型現價（{_pxd}）", "Val", f"B{A('Val', 9, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 8, '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 6, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 7, 'Comparable 目標價')}")
cons = N("估值", "賣方平均目標價（11-03，財報前）", "Val", f"B{A('Val', 10, '賣方平均目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 14, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 27, '入不敷出判定')}")
gate_v = N("對帳", "五年自由現金流（三情境最小）", "Val", f"B{A('Val', 16, '收支關卡')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate == "通過" and rate_m == rating(tp / px - 1)
rel_now = N("估值", "現行股價營收比 ÷ 同業中位", "Val", f"B{A('Val', 19, '現價 P/S')}")
rel_now2 = calc("估值", "現行相對倍數（最新收盤）", rel_now * s.px2 / px, "Val!B19 × 最新收盤 ÷ 模型現價")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 67, "情境加權目標價"), "BCD", SC)
dcfS = s.row("表2", "現金流折現每股（目標時點）", "Val", A("Val", 55, "加權用每股價值"), "BCD", SC)
cmpS = s.row("表2", "同業比較每股", "Val", A("Val", 64, "每股價值（目標時點，US$）"), "BCD", SC)
tvs = N("表2", "終值占企業價值（基準）", "Val", f"B{A('Val', 18, 'DCF 終值占 EV')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 39, 'WACC')}")
ps_own = N("表4", "現價股價營收比", "RevDCF", f"B{A('RevDCF', 16, '現價 P/S')}")
ps_peer = N("表4", "同業中位股價營收比", "RevDCF", f"B{A('RevDCF', 17, '同業 P/S 中位數')}")
relm = N("表4", "模型相對倍數", "RevDCF", f"B{A('RevDCF', 19, '模型相對倍數係數')}")
k = N("表4", "現價要成立的現金流倍數", "RevDCF", f"B{A('RevDCF', 13, '反解係數 k')}")
rel_need = N("表4", "現價要成立的相對倍數（整本重算）", "RevDCF", f"C{A('RevDCF', 29, '相對倍數係數 rel_mult')}")
ps_need = N("表4", "支持現價所需的股價營收比（目標時點營收）", "RevDCF", f"B{A('RevDCF', 21, '支持現價所需的 P/S')}")
gu_need = Sx("表4", "人類端單位年增反解", "RevDCF", f"C{A('RevDCF', 30, '人類端受保護單位年增')}")

s.sens()
reclass(s, {"rm_today", "rm_now", "rm_ps", "rm_psg", "peer_inzs"})   # 同業倍數口徑的案例歸估值面
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
tp_sbc = byr[R("sbc_ab", "高")]["tp"]
picks = [("股票薪酬加回（不當成本）", R("sbc_ab", "高")), ("相對倍數取區間高值", R("rel_mult", "高")), ("只用股價營收比讀數的相對倍數", R("rm_ps", "高")),
         ("FY2027 人類端單位年增取高", R("gu_27", "高")), ("FY2027 每單位模組數年增取高", R("gm_27", "高")), ("延伸期營業利益率再提高", R("ext_d", "高")),
         ("現金流折現權重 30%", R("w_dcf", "低"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
best = max(s.sens_rows, key=lambda x: x["tp"])
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          (f"<b>營運面的單項換法都不改評等（仍是{rate}）。</b>" if not op_fl else f"<b>有 {len(op_fl)} 個營運面換法會改評等。</b>")
          + f"把股票薪酬加回、不當成本，加權目標價也只有 {fmt(tp_sbc, 1)} {UN}（{spct(U(tp_sbc))}）。敏感度表 {len(s.sens_rows)} 個案例裡最高的是「{short(best['name'], 30)}」{fmt(best['tp'], 1)}（{spct(U(best['tp']))}，{rating(U(best['tp']))}）；以最新收盤算，會改評等的有 {len(flips)} 個。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。",
          "Val!B8；Sens 頁各案。")

# 命題的數字
r42 = A("PL", 42, "營收"); r53 = A("PL", 53, "營業利益（GAAP）"); r54 = A("PL", 54, "營業利益率（GAAP）"); r66 = A("PL", 66, "Non-GAAP 營業利益率"); r67 = A("PL", 67, "SBC"); r65 = A("PL", 65, "Non-GAAP 營業利益")
Y = [f"FY{y}" for y in range(2024, 2033)]
rev = s.row("表5", "營收", "PL", r42, "CDEFGHIJK", Y)
gom = s.row("表5", "GAAP 營業利益率", "PL", r54, "CDEFGHIJK", Y)
ngom = s.row("表5", "Non-GAAP 營業利益率", "PL", r66, "CDEFGHIJK", Y)
sbc = s.row("表5", "股票薪酬", "PL", r67, "CDEFGHIJK", Y)
sbc_sh = [calc("圖8", f"股票薪酬占營收 {y}", a / b, "PL 股票薪酬 ÷ 營收") for a, b, y in zip(sbc, rev, Y)]
fcf26 = N("命題", "FY2026 公司口徑自由現金流", "Hist", "F29"); sbc26 = N("命題", "FY2026 股票薪酬", "Hist", "F22")
A("Hist", 29, "自由現金流"); A("Hist", 22, "股票薪酬費用")
ai = {k_: N("圖7", f"FY2032 {nm}", "Recon", f"{c}{r}") for k_, nm, c, r in (("inc", "AI 代理防護增量營收（基準）", "C", 21), ("ero", "定價侵蝕（基準）", "C", 22), ("inf", "增量推論成本（基準）", "C", 23), ("net", "AI 淨效果（基準）", "C", 24), ("netA", "AI 淨效果（樂觀）", "B", 24), ("netC", "AI 淨效果（保守）", "D", 24))}
A("Recon", 24, "AI 淨效果")
arr = s.row("圖6", "期末 ARR", "Thesis", A("Thesis", 48, "合計期末 ARR"), "EFGHIJK", [f"FY{y}" for y in range(2026, 2033)])
arr_ai = s.row("圖6", "AI 代理防護 ARR", "Thesis", A("Thesis", 47, "AI 代理防護 ARR"), "EFGHIJK", [f"FY{y}" for y in range(2026, 2033)])
arr_g = s.row("圖6", "ARR 年增率", "Thesis", A("Thesis", 50, "ARR 年增率"), "EFGHIJK", [f"FY{y}" for y in range(2026, 2033)])
g_arr = N("對帳", "FY2027 期末 ARR 指引中點", "Recon", f"C{A('Recon', 6, 'FY2027 期末 ARR')}")
nrr = "美元淨留存率 FY2026 為 115%、Falcon Flex 轉換 ARR 增幅 Q2 FY2027 逾 40%"
assert "115%" in str(raw("README", "A29"))

sh26 = N("命題", "評價用稀釋股數（拆股後）", "In", "E10")
mcap = calc("命題", "市值（最新收盤 × FY2026 稀釋股數）", s.px2 * sh26, "最新收盤 × In!E10")
pfcf = calc("命題", "市值 ÷ FY2026 公司口徑自由現金流", mcap / fcf26, "市值 ÷ Hist!F29")
fcf_m = calc("命題", "FY2026 公司口徑自由現金流率", fcf26 / rev[2], "Hist!F29 ÷ PL!E42")
pl_om = reg(P, "為什麼", "Palantir FY2026 GAAP 營業利益率", 3985.07 / 8511.74, "software_ai/palantir/dist Palantir 個股模型 v0.3 PL!F30 ÷ PL!F25")
tp_relhi = byr[R("rel_mult", "高")]["tp"]
tp_exzs = byr[R("peer_inzs", "高")]["tp"]
arr_q3 = "Q3 FY2027 期末 ARR 6.26B（+27%）"
assert "6.26" in open("software_ai/crowdstrike/README.md", encoding="utf8").read()
ways = [("現金流折現（股票薪酬當成本）", tp_dcf), ("樂觀情境的目標價", tpS[0]), ("模型目標價（兩法各半）", tp), ("股票薪酬加回、不當成本", tp_sbc), ("只看同業比較", tp_cmp), ("同業倍數取歷史區間高值", tp_relhi)]
for nm, v in ways:
    calc("圖1", f"{nm} 相對最新收盤", U(v), "該值 ÷ 最新收盤 − 1")
c0 = card("c0", "圖 1｜本頁最重要的一張", "用哪一種算法，CrowdStrike 才值現在的股價？",
          f"<b>都不值。</b>最嚴格的算法（股票薪酬當成本的現金流折現）每股 {fmt(tp_dcf, 1)} {UN}；單項換法裡最寬鬆的（同業倍數取歷史區間高值，仍和現金流折現各半）也只有 {fmt(tp_relhi, 0)} {UN}，比最新收盤 {fmt(s.px2, 2)} 低 {pct(-U(tp_relhi), 0)}。"
          f"只有完全不看現金流、只用同業倍數取高值這一種算法會高於現價；所以結論取決於現金流要不要算一半。現價要成立，FY2028 起每年的自由現金流要是模型基準的 {fmt(k, 0)} 倍。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=280),
          f"長條顏色＝該算法照評等規則的評等。現金流折現把股票薪酬當成本；「股票薪酬加回」是把它當成不用付的錢，是對公司最寬的算法之一。同業倍數：模型用同業中位股價營收比 {fmt(ps_peer, 1)} 倍 × 相對倍數 {fmt(relm, 2)}，高值是歷史讀數區間的上緣。反解的 {fmt(k, 0)} 倍用模型現價 {fmt(px, 2)}。",
          "Val!B6:B8、B67；Sens 頁 sbc_ab、rel_mult 案；RevDCF!B13。")
pf0 = N("命題", "合併後每股價值（不計協同）", "Val", f"B{A('Val', 75, '合併後每股價值，不計協同')}")
pf1 = N("命題", "合併後每股價值（計入公司協同目標全額）", "Val", f"B{A('Val', 77, '合併後每股價值，計入公司協同')}")
rel_flip = calc("命題", "離開強力放空需要的相對倍數", (s.px2 - tp_dcf) / tp_cmp * relm, "使兩法各半＝收盤的一半")
tp_now = calc("命題", "相對倍數停在現況的目標價", (tp_dcf + tp_cmp * rel_now2 / relm) / 2, "同業比較按現況相對倍數換算後與現金流折現各半")
T1 = [["生意方向對：AI 代理越多，要保護的東西越多",
       f"期末 ARR 由 FY2026 {fmt(arr[0], 0)} 長到 FY2032 {fmt(arr[6], 0)} {MU}；FY2032 AI 淨效果 +{fmt(ai['net'], 0)}",
       f"{arr_q3}；FY2027 ARR 指引 {fmt(g_arr, 0)}，模型 {fmt(arr[1], 0)} {MU} " + TG("Verified") + "／" + TG("Interested-party"),
       "站在模型這邊。<b>我們不看壞這門生意</b>，模型和公司指引幾乎一樣"],
      ["股票薪酬是真成本，扣掉後幾乎不賺錢",
       f"股票薪酬占營收約 {pct(sbc_sh[3], 0)}；GAAP 營業利益率到 FY2032 仍是 {pct(gom[8], 1)}",
       f"GAAP 營業利益率 FY2024–FY2026 是 {pct(gom[0], 1)}、{pct(gom[1], 1)}、{pct(gom[2], 1)}；FY2026 自由現金流 {fmt(fcf26, 0)}、股票薪酬 {fmt(sbc26, 0)} {MU}，股票薪酬占營收 FY2024–FY2026 連三年上升 " + TG("Verified"),
       "站在模型這邊。公司口徑的現金流，幾乎等於用股票付給員工的薪水"],
      ["股票薪酬占比以後會降（對公司有利的假設）",
       "FY2033 起由約 23% 收斂到 11.5%",
       "只有 2 家成熟同業可類比；本公司占比近三年是上升的 " + TG("Analogy"),
       f"沒有證據。這個假設已經讓現金流折現變高；即使整個加回，目標價也只有 {fmt(tp_sbc, 0)} {UN}"],
      ["市場現在給的倍數會回到歷史相對位置",
       f"同業中位 {fmt(ps_peer, 1)} 倍 × {fmt(relm, 2)}；現在是同業的 {fmt(rel_now, 1)} 倍",
       f"市值約 {fmt(mcap / 1000, 0)} 十億美元，是 FY2026 自由現金流的約 {fmt(pfcf, 0)} 倍 " + TG("Derived"),
       f"倍數是放空最大的風險。停在現況，目標價是 {fmt(tp_now, 0)} {UN}（{spct(U(tp_now), 0)}，{rating(U(tp_now))}）；相對倍數高於約 {fmt(rel_flip, 2)} 就不再是強力放空"],
      ["Zscaler 全股票合併（11-23 公告，未交割）",
       "不進目標價，另算對照",
       "約 439 億美元、每股 Zscaler 換 1.135 股 " + TG("Verified"),
       f"合併後每股價值不計協同約 {fmt(pf0, 0)} {UN}（{spct(U(pf0), 0)}），把公司的協同目標全額算進去也只有 {fmt(pf1, 0)}（{spct(U(pf1), 0)}），{"評等不變" if rating(U(pf0)) == rate == rating(U(pf1)) else f"會由{rate}變成{rating(U(pf1))}"}（Zscaler 價值取本庫模型，偏高）。Zscaler 股價跟著本公司走，已不再當同業；若放回同業，目標價 {fmt(tp_exzs, 1)} {UN}"]]
t1 = tcard("t1", "表 1", "看空的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           f"<b>看空的是價格，不是生意。</b>前兩項有已公布的數字支持；第三項是對公司有利的假設；第四項（倍數）是放空的主要風險；第五項（Zscaler 合併）不進目標價，另算對照：合併後每股 {fmt(pf0, 0)}～{fmt(pf1, 0)} {UN}{"，評等相同" if rating(U(pf0)) == rate == rating(U(pf1)) else f"，會變成{rating(U(pf1))}"}。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "ARR、營業利益率與股票薪酬取自公司 10-K 與 2026-11-23 的第三季財報（模型的歷史頁轉錄）；指引是公司的說法，只作對照。", "Thesis；PL；Hist!F22、F29；Recon；Sens；RevDCF。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>資安是 AI 的受惠者，CrowdStrike 的生意會繼續成長，這一點模型和市場沒有分歧。分歧在價格：市場用不扣股票薪酬的利潤定價，市值是 FY2026 自由現金流的約 {fmt(pfcf, 0)} 倍；模型把占營收約 {pct(sbc_sh[3], 0)} 的股票薪酬當成本，這門生意到 FY2032 幾乎不賺 GAAP 的錢。"
           f"<b>核心問題：這門生意能產生的現金流，撐得起多少股價？</b>答案是撐不起：只要現金流占一半權重，單項換法裡最寬鬆的也比現價低 {pct(-U(tp_relhi), 0)}（圖 1）。會計年度 2 月制（FY2027＝2026-02～2027-01）。") + c0 + t1 + c1



# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11-03，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法都遠低於現價：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}接近現價。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}，股票薪酬當成本、不加回。同業比較：同業中位股價營收比 {fmt(ps_peer, 1)} 倍 × 相對倍數 {fmt(relm, 2)}，乘一年後的近四季營收。兩法各 50%。", "Val!B6:B10。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>三個情境都比最新收盤低 {pct(-max(U(v) for v in tpS), 0)} 以上</b>。基準情境終值占企業價值 {pct(tvs, 0)}。",
           table(["項目"] + SC, [["現金流折現（每股）"] + [fmt(v, 1) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 1) for v in cmpS], ["兩法各半"] + [fmt(v, 1) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；三個情境只在 AI 代理防護放量與價格侵蝕不同。", "Val!B55:D55、B64:D64、B67:D67。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>現金流要是模型的 {fmt(k, 1)} 倍</b>，或同業比較的相對倍數由 {fmt(relm, 2)} 升到 {fmt(rel_need, 2)}（整本重算）。只靠營運面的人類端單位成長，在 0%–90% 的搜尋範圍內找不到能讓目標價等於現價的值。",
           table(["要改的那一項", "模型", "現價成立要"], [["FY2028 起自由現金流與終值（倍數）", "1 倍", f"{fmt(k, 1)} 倍"], ["相對倍數（整本重算）", fmt(relm, 2), fmt(rel_need, 2)],
                                                    ["一年後營收的股價營收比", f"{fmt(relm * ps_peer, 1)} 倍", f"{fmt(ps_need, 1)} 倍"], ["FY2027 人類端單位年增（整本重算）", "15%", "0%–90% 內無解"]]),
           f"以模型現價 {fmt(px, 2)} 反解（即最新收盤）。", "RevDCF!B13、B19:B21、C29:C30。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 5 損益 ──
Y5 = Y[:7]
c5 = card("c5", "圖 5", "利潤率：公司口徑和 GAAP 差在哪裡？",
          f"<b>公司口徑營業利益率約 {pct(ngom[3], 0)}，GAAP 約 0；兩條線的差距幾乎就是股票薪酬占營收（{pct(sbc_sh[3], 0)}）。</b>模型基準到 FY2032 這個差距都沒有縮小。",
          line_chart(Y5, [{"name": "公司口徑營業利益率", "y": [v * 100 for v in ngom[:7]], "color": C[0], "label_pts": [0, 2, 6]}, {"name": "股票薪酬占營收", "y": [v * 100 for v in sbc_sh[:7]], "color": C[1], "label_pts": [0, 2, 6]}, {"name": "GAAP 營業利益率", "y": [v * 100 for v in gom[:7]], "color": C[7], "label_pts": [0, 2, 6]}], "%（占營收）", split=2),
          "公司口徑（non-GAAP）不扣股票薪酬、攤銷與一次性項目。FY2024–FY2026 是實績。", "PL 第 54、66、67 列（情境 B）。")
LAB = [("營收", 42), ("營業成本（GAAP）", 49), ("毛利（GAAP）", 50), ("營業費用（GAAP）", 52), ("營業利益（GAAP）", 53), ("其他收入（淨利息與其他）", 55), ("稅前利益", 56), ("所得稅", 57), ("稅後淨利（GAAP，歸屬 CrowdStrike）", 58)]
Y8 = Y[:8]
rows5 = []
for nm, r in LAB:
    A("PL", r, nm)
    vs = s.row("表5", nm, "PL", r, "CDEFGHIJ", Y8)
    rows5.append([nm] + [fmt(v, 0) for v in vs])
rows5.insert(5, ["　GAAP 營業利益率"] + [pct(v, 1) for v in gom[:8]])
rows5.append(["每股盈餘（GAAP，美元）"] + [fmt(v, 2) for v in s.row("表5", "EPS GAAP", "PL", A("PL", 60, "EPS（GAAP"), "CDEFGHIJ", Y8)])
rows5.append(["股票薪酬"] + [fmt(v, 0) for v in sbc[:8]])
rows5.append(["公司口徑營業利益"] + [fmt(v, 0) for v in s.row("表5", "Non-GAAP 營業利益", "PL", r65, "CDEFGHIJ", Y8)])
t5 = tcard("t6", "表 5", "標準損益表（美國 GAAP；FY2024–FY2026 實績，FY2027–FY2031 基準情境）",
           f"營收 FY2026 {fmt(rev[2], 0)} → FY2031 {fmt(rev[7], 0)} {MU}；GAAP 營業利益一直在 0 附近，稅後淨利主要來自利息收入。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y8)], rows5), "4 比 1 拆股後的每股數字。", "PL!C42:J68。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 6 驅動 ──
YT = [f"FY{y}" for y in range(2026, 2033)]
core = [a - b for a, b in zip(arr, arr_ai)]
c6 = card("c6", "圖 6", "ARR 由什麼組成？AI 代理防護有多大？",
          f"期末 ARR FY2032 {fmt(arr[6], 0)} {MU}，其中 <b>AI 代理防護 {fmt(arr_ai[6], 0)}（{pct(arr_ai[6] / arr[6], 0)}）</b>；ARR 年增由 FY2027 {pct(arr_g[1], 0)} 降到 FY2032 {pct(arr_g[6], 0)}。",
          bar_chart(YT, [{"name": "核心（人類端單位 × 模組 × 年費）", "y": [calc("圖6", f"核心 ARR {y}", v, "合計 ARR − AI 代理防護 ARR") for v, y in zip(core, YT)]}, {"name": "AI 代理防護", "y": arr_ai}], MU, stacked=True, split=0),
          "核心 ARR＝人類端受保護單位 × 每單位模組數 × 每模組年費；AI 代理防護＝AI 代理（非人類身分）單位 × 模組 × 價格保留率。單位數、模組數是模型自己的拆分，公司沒有揭露。", "Thesis 第 47、48、50 列（情境 B）。")
sec6 = sec("s6", "6　驅動因子（含營收推導）") + c6
# ── 7 專屬：AI 淨效果 ──
netS = {k_: s.row("圖7", f"AI 淨效果 {k_}", "Thesis", A("Thesis", r, "AI 淨效果"), "FGHIJK", YT[1:]) for k_, r in (("A", 30), ("B", 62), ("C", 94))}
c7 = card("c7", "圖 7", "AI 對 CrowdStrike 是加分還是減分？",
          f"FY2032：樂觀 +{fmt(ai['netA'], 0)}、<b>基準 +{fmt(ai['net'], 0)}</b>、保守 {fmt(ai['netC'], 0)} {MU}。推論成本不是主要風險；決定方向的是 AI 代理單位能收多少錢、核心年費被壓多少。",
          line_chart(YT[1:], [{"name": "樂觀", "y": netS["A"], "color": C[1], "dash": True, "label_pts": [5]}, {"name": "基準", "y": netS["B"], "color": C[0], "label_pts": [0, 5]}, {"name": "保守", "y": netS["C"], "color": C[7], "dash": True, "label_pts": [5]}], MU, ref=(0, "0")),
          "AI 淨效果＝AI 代理防護增量營收 ＋ 定價侵蝕（負值）− 增量推論成本。", "Thesis 第 30、62、94 列；Recon!B21:D25。")
sec7 = sec("s7", "7　專屬模組：AI 的增量與侵蝕") + c7
rr = []
for r, nm in ((5, "FY2027 營收"), (6, "FY2027 期末 ARR"), (7, "FY2027 公司口徑營業利益"), (8, "FY2027 公司口徑每股盈餘"), (9, "FY2027 營收 vs 賣方"), (11, "FY2028 營收 vs 賣方")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); c = N("表8", f"{nm} 對照", "Recon", f"C{r}"); d = N("表8", f"{nm} 差距", "Recon", f"D{r}")
    rr.append([nm, fmt(b, 2 if b < 100 else 0), fmt(c, 2 if c < 100 else 0), spct(d, 1)])
t8 = tcard("t8", "表 8", "模型和公司指引、賣方對得上嗎？",
           "營收與 ARR 和公司指引差不到 1%；公司口徑營業利益也差不到 1%，因為 FY2027 費用率就是用前九個月實績加公司第四季指引算的，不是獨立推導。",
           table(["項目", "模型（基準）", "指引或共識", "差距"], rr), "公司指引 2026-11-23（Q3 FY2027）；賣方共識 11-02（財報前）。只作對照。", "Recon!B5:D11。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{_pxd} 收盤 {fmt(px, 2)}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"], ["賣方共識", "11-02，財報與 Zscaler 公告前"]],
                      f"本頁的上檔與評等用最新收盤；目標價是模型用同一收盤算的。", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    "<b>股票薪酬快速下降</b>（占營收明顯低於 20%），且 GAAP 營業利益轉正並持續擴大。",
    "<b>成長再加速</b>：FY2027 以後淨新增 ARR 年增持續高於模型；公司揭露 AI 代理防護的絕對 ARR 且高於樂觀情境。",
    "<b>每季可觀察</b>：淨新增 ARR、股票薪酬占營收、GAAP 營業利益、Zscaler 合併進度（股數、同業名單會變）。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>Zscaler 全股票合併</b>（2026-11-23 公告、約 439 億美元、未交割）：目標價不含，只另算合併後每股價值作對照；交割後要重建。",
    "<b>股票薪酬口徑</b>：模型把股票薪酬當成本（不加回）；加回時加權目標價也只到圖 1 的值，評等不變。股票薪酬不是唯一理由：把它全部加回，現金流相對市值仍然太小。", "<b>賣方共識</b>是財報前的舊值。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

banner = (f"<p>CrowdStrike 最新收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。看空的是價格不是生意：市值是 FY2026 自由現金流的約 {fmt(pfcf, 0)} 倍，而那些現金流幾乎等於用股票付的薪水。</p>")
obs = [f"<b>評等：{rate}。看空價格，不看空生意。</b>ARR 仍會由 {fmt(arr[0], 0)} 長到 {fmt(arr[6], 0)} {MU}（FY2032），模型和公司指引幾乎一樣。",
       f"<b>為什麼看空：現金流相對市值太小，而且大半來自用股票付薪水。</b>股票薪酬占營收 {pct(sbc_sh[3], 0)}，GAAP 營業利益連三年為負；市值卻是自由現金流的約 {fmt(pfcf, 0)} 倍。",
       f"<b>只要現金流算一半，怎麼換都到不了現價。</b>股票薪酬加回是 {fmt(tp_sbc, 0)} {UN}，同業倍數取歷史高值是 {fmt(tp_relhi, 0)}，最新收盤 {fmt(s.px2, 0)}。",
       f"<b>放空的主要風險是倍數。</b>股價營收比是同業的 {fmt(rel_now, 1)} 倍，資安又是 AI 受惠題材；停在現況，目標價是 {fmt(tp_now, 0)} {UN}（{rating(U(tp_now))}）。方向兩個方法一致，「強力」這一級靠倍數回落。",
       f"<b>最需要觀察：</b>Zscaler 全股票合併的條款與交割（合併後每股約 {fmt(pf0, 0)}–{fmt(pf1, 0)} {UN}{"，評等相同" if rating(U(pf0)) == rate == rating(U(pf1)) else f"，會由{rate}變成{rating(U(pf1))}"}）；股票薪酬占營收是否開始下降。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "股票薪酬當成本"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(relm, 2)}"), ("股票薪酬占營收", pct(sbc_sh[3], 0), "", "FY2027 基準"), ("現價要的現金流", fmt(k, 0), "倍", "相對模型基準")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance 日線（AI 軟體地圖每週換價）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
build(s, "CrowdStrike（CRWD）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.1", rec=False)
