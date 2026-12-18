"""Cloudflare（NET）個股閱讀頁 v2.0。用法：python3 cloudflare.py 輸出.html 清單.json（在 company-models 根目錄執行）。
樣板同 CrowdStrike v2.0：圖 1 回答「強力放空靠的是什麼」。本頁不改模型任何輸入。"""
import sys
from swp import *

P = "Cloudflare"
s = S(P, "software_ai/cloudflare/dist/*Cloudflare個股模型_v*.xlsx", "美元", "百萬美元", 309.43, "2026-12-11",
      "stockanalysis.com 歷史頁 NET 收盤（模型現價日；之後的收盤本頁未取得）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "模型現價（2026-12-11）", "Val", f"B{A('Val', 15, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 16, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 17, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 18, 'Comparable 目標價')}")
cons = N("估值", "賣方平均目標價（11-09）", "Val", f"B{A('Val', 19, '市場共識目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 28, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 27, '入不敷出判定')}")
up = calc("橫幅", "上檔空間（收盤）", U(tp), "加權目標價 ÷ 收盤 − 1")
rate = rating(up)
assert gate == "通過" and rate_m == rate
dist = N("橫幅", "距最近評等邊界（百分點）", "Val", f"B{A('Val', 68, '加權上檔空間距最近評等邊界')}")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 29, "情境目標價"), "BCD", SC)
dcfS = s.row("表2", "情境現金流折現", "Val", A("Val", 30, "情境 DCF 目標價"), "BCD", SC)
cmpS = s.row("表2", "情境同業比較", "Val", A("Val", 31, "情境 Comparable 目標價"), "BCD", SC)
evS = s.row("表2", "情境企業價值（原始讀數）", "Val", A("Val", 40, "企業價值 EV"), "BCD", SC)
tp_sbc = N("圖1", "現金流折現（股票薪酬加回）", "Val", f"B{A('Val', 32, 'DCF（股票薪酬加回）目標價')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 11, 'WACC')}")
ps_peer = N("圖1", "同業中位股價營收比（7 家）", "Val", f"B{A('Val', 57, '同業中位 P/S')}")
rel_ps = N("圖1", "歷史相對股價營收比（PS 讀數，歷史中位）", "RelHist", f"B{A('RelHist', 28, 'PS 讀數')}")
relm = N("圖1", "歷史相對倍數", "Val", f"B{A('Val', 58, '歷史相對倍數')}")
ps_own = N("圖1", "Cloudflare 股價營收比（12-11）", "Val", f"B{A('Val', 62, 'Cloudflare 自身 P/S')}")
rel_own = N("圖1", "Cloudflare 現行相對倍數", "Val", f"B{A('Val', 63, 'Cloudflare 自身 P/S ÷ 同業中位')}")
cmp_now = calc("圖1", "同業比較（相對倍數停在現況）", tp_cmp * rel_own / relm, "Val!B18 × Val!B63 ÷ Val!B58（同業比較與相對倍數成正比）")
tp_now = calc("圖1", "兩法各半（相對倍數停在現況）", 0.5 * tp_dcf + 0.5 * cmp_now, "0.5 × 現金流折現 ＋ 0.5 × 上一列")
m_mod = N("表4", "模型核心公司口徑營業利益率起點", "RevDCF", f"B{A('RevDCF', 13, '模型核心 Non-GAAP')}")
m_need = N("表4", "現價隱含核心公司口徑營業利益率起點", "RevDCF", f"B{A('RevDCF', 14, '現價隱含核心')}")
ev_need = N("表4", "現價隱含企業價值", "RevDCF", f"B{A('RevDCF', 7, '現價隱含企業價值')}")
evs_need = N("表4", "現價隱含 EV ÷ FY2027 營收", "RevDCF", f"B{A('RevDCF', 21, '現價隱含 EV')}")

EXV = {"g", "ronic_x", "tax_c0", "tax_T", "tax_g", "tax_floor", "tax_ng", "ps_db", "tv_mid", "psu", "opt_perf", "dil", "bb", "ysd", "best_stack",
       "scn_collapse", "ev_floor", "ext_on", "sbc_basis_old", "ext_only", "sbc_nc", "amort_run"}
sens_wide(s, extra_val=EXV)
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
tp_relhi = byr[R("rel_adj", "高")]["tp"]
tp_w30 = byr[R("w_dcf", "低")]["tp"]
tp_best = byr[R("best_stack", "高")]["tp"]
tp_gu = byr[R("gu_27", "高")]["tp"]
op_rows = [x for x in s.sens_rows if not x["val"]]
op_max = max(op_rows, key=lambda x: x["tp"])
for nm, v in (("相對倍數停在現況", tp_now), ("相對倍數取高", tp_relhi), ("現金流折現權重取低", tp_w30), ("只看同業比較", tp_cmp), ("股票薪酬加回", tp_sbc)):
    calc("圖1", f"{nm} 相對收盤", U(v), "該值 ÷ 收盤 − 1")
ways = [("現金流折現（股票薪酬當成本）", tp_dcf), ("現金流折現（股票薪酬加回）", tp_sbc), ("模型目標價（兩法各半）", tp), ("現金流折現權重取低", tp_w30),
        ("兩法各半，相對倍數取高", tp_relhi), ("只看同業比較（歷史相對倍數）", tp_cmp), ("兩法各半，相對倍數停在現況", tp_now), ("只看同業比較，相對倍數停在現況", cmp_now)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "強力放空靠的是什麼：現金流接近零，還是倍數回落？",
          f"<b>兩者都要。</b>現金流折現每股只有 {fmt(tp_dcf, 1)} {UN}（股票薪酬加回也只有 {fmt(tp_sbc, 1)}）：模型裡這門生意到 FY2032 每年的無槓桿自由現金流都是負的。"
          f"同業比較用歷史相對倍數是 {fmt(tp_cmp, 0)} {UN}，只比收盤低 {pct(-U(tp_cmp), 0)}；若倍數停在現況（同業的 {fmt(rel_own, 1)} 倍），兩法各半是 {fmt(tp_now, 0)}（{rating(U(tp_now))}）。"
          f"所以強力放空要同時相信「現金流撐不起」與「倍數會回到歷史位置」；評等離放空邊界只有 {fmt(dist, 1)} 個百分點。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=300),
          f"長條顏色＝該算法照評等規則的評等。同業比較＝同業中位股價營收比 {fmt(ps_peer, 1)} 倍（Zscaler、CrowdStrike、Palo Alto、Fortinet、Okta、Datadog、SentinelOne）× 相對倍數 × 一年後的近四季營收；同業比較與相對倍數成正比，「停在現況」兩列是本頁按比例換算。",
          "Val!B16:B18、B32、B57:B63；Sens 頁 w_dcf、rel_adj 案。")

Y = [f"FY{y}" for y in range(2024, 2033)]
COLS = "CDEFGHIJK"
rev = s.row("命題", "合併營收", "PL", A("PL", 10, "合併營收"), COLS, Y)
ngm = s.row("命題", "公司口徑營業利益率", "PL", A("PL", 57, "Non-GAAP 營業利益率"), COLS, Y)
sbcr = s.row("命題", "股票薪酬占營收", "PL", A("PL", 61, "股票薪酬（現金流量表口徑）占營收"), COLS, Y)
ebit = s.row("命題", "GAAP 營業損益", "PL", A("PL", 66, "GAAP EBIT"), COLS, Y)
cx = s.row("命題", "資本支出", "PL", A("PL", 83, "資本支出"), COLS, Y)
fcf = s.row("命題", "自由現金流（公司定義）", "PL", A("PL", 86, "自由現金流"), COLS, Y)
fcff = s.row("命題", "無槓桿自由現金流（股票薪酬當成本）", "PL", A("PL", 93, "FCFF（無槓桿自由現金流）"), "FGHIJK", Y[3:])
ainet = s.row("命題", "AI 淨效果", "PL", A("PL", 49, "AI 淨效果"), "FGHIJK", Y[3:])
gm = [calc("命題", f"GAAP 營業利益率 {y}", a / b, "PL GAAP EBIT ÷ 營收") for a, b, y in zip(ebit, rev, Y)]
cxr = [calc("命題", f"資本支出占營收 {y}", a / b, "PL 資本支出 ÷ 營收") for a, b, y in zip(cx, rev, Y)]
g = [None] + [calc("命題", f"營收年增 {y}", rev[i] / rev[i - 1] - 1, "PL 營收 ÷ 前一年 − 1") for i, y in enumerate(Y) if i > 0]
A("Hist", 52, "rev"); A("Hist", 58, "ebit"); A("Hist", 75, "ocf")
r9 = (N("證據", "前九月營收 2025", "Hist", "D52"), N("證據", "前九月營收 2026", "Hist", "E52"))
g9 = calc("證據", "前九月營收年增 2026", r9[1] / r9[0] - 1, "Hist!E52 ÷ D52 − 1")
eb9 = N("證據", "前九月 GAAP 營業損益 2026", "Hist", "E58"); ebq3 = N("證據", "Q3 2026 GAAP 營業損益", "Hist", "F58")
A("Recon", 25, "Q2 2026 營收"); A("Recon", 26, "Q3 2026 營收")
beat2 = N("證據", "Q2 2026 營收超過指引上緣", "Recon", "E25"); beat3 = N("證據", "Q3 2026 營收超過指引上緣", "Recon", "E26")
lt_m = N("對帳", "管理層長期營業利益率目標", "Recon", f"C{A('Recon', 14, 'FY2032 Non-GAAP 營業利益率')}")
A("Hist", 57, "restr"); rs9 = N("證據", "前九月重組費用 2026", "Hist", "E57")
assert "20% 人力" in str(raw("Hist", "B57"))
px_b = calc("橫幅", "降為放空的收盤", tp / 0.5, "加權目標價 ÷ (1 − 50%)")
drop_b = calc("橫幅", "降為放空所需跌幅", 1 - px_b / s.px2, "1 − 上一列 ÷ 收盤")
mcap = N("命題", "股權市值（12-11）", "Val", f"B{A('Val', 9, '股權市值')}")
T1 = [["AI 代理讓網路流量與開發者平台用量變大（模型看好生意）",
       f"營收 FY2026 {fmt(rev[2], 0)} → FY2032 {fmt(rev[8], 0)} {MU}，年增由 {pct(g[3], 0)} 降到 {pct(g[8], 0)}；FY2032 AI 淨效果 +{fmt(ainet[5], 0)} {MU}",
       f"2026 前九月營收 {spct(g9, 0)} " + TG("Verified") + f"；第二、三季營收各超過指引上緣 {pct(beat2, 1)}、{pct(beat3, 1)}",
       "站在模型這邊。<b>看空的是價格，不是生意</b>；營運面的單項換法目標價都只動幾個百分點"],
      ["股票薪酬與資本支出吃掉現金流",
       f"股票薪酬占營收 FY2027 {pct(sbcr[3], 1)} → FY2032 {pct(sbcr[8], 1)}；資本支出約占營收 {pct(cxr[3], 0)}；無槓桿自由現金流 FY2027–FY2032 每年都為負",
       f"GAAP 營業損益 2026 前九月 {fmt(eb9, 0)} {MU}（含重組 {fmt(rs9, 0)}）、第三季 {fmt(ebq3, 0)} " + TG("Verified") + f"；股票薪酬占營收 FY2024–FY2025 約 {pct(sbcr[0], 0)} " + TG("Verified"),
       f"站在模型這邊。這是現金流折現只有 {fmt(tp_dcf, 1)} {UN} 的原因"],
      ["利潤率會改善，但到不了管理層的長期目標",
       f"公司口徑營業利益率 FY2026 {pct(ngm[2], 1)} → FY2032 {pct(ngm[8], 1)}",
       f"管理層長期目標 {pct(lt_m, 0)} " + TG("Interested-party") + "；2026-05 裁員約 20%",
       f"模型比管理層保守。即使利潤率每年改善取高案，目標價也只動到 {fmt(byr[R('nm_up', '高')]['tp'], 0)} {UN}；現價要成立，利潤率起點要由 {pct(m_mod, 1)} 變成 {pct(m_need, 0)}"],
      ["市場給的倍數會回到歷史相對位置",
       f"同業中位 {fmt(ps_peer, 1)} 倍 × 歷史相對倍數 {fmt(relm, 2)}",
       f"現在股價營收比 {fmt(ps_own, 1)} 倍，是同業的 {fmt(rel_own, 2)} 倍 " + TG("Derived"),
       f"<b>這一項決定評等。</b>倍數停在現況，兩法各半是 {fmt(tp_now, 0)} {UN}（{rating(U(tp_now))}）；倍數會不會回去沒有直接證據 " + TG("Assumed")]]
t1 = tcard("t1", "表 1", "看空的理由拆成四個命題：模型怎麼設、已公布的數字站在哪一邊？",
           f"<b>看空的是價格，不是生意。</b>前兩項有已公布的數字支持；第三項模型比管理層保守；第四項（倍數回落）是強力放空成立的條件，也是最大的風險。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "營收、營業損益、股票薪酬取自公司 10-K 與 2026-11-05 的第三季財報（模型的歷史頁轉錄）；管理層目標是公司的說法。", "PL；Hist；Recon；Val；Sens。")
picks = [("現金流折現權重取低", R("w_dcf", "低")), ("相對倍數取高", R("rel_adj", "高")), ("相對倍數取低", R("rel_adj", "低")), ("同業股價營收比改用資料庫最近一季", R("ps_db", "低")),
         ("最樂觀疊加", R("best_stack", "高")), ("FY2027 受保護單位年增取高", R("gu_27", "高")), ("利潤率每年改善取高", R("nm_up", "高")), ("核心用量年增取高", R("gb_27", "高"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
assert not op_fl
tp_sbcx = N("圖1", "對照：股票薪酬加回的加權目標價", "Sens", f"G{A('Sens', 173, '股票薪酬加回')}")
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>營運面的單項換法都不改評等（仍是{rate}），而且幾乎不動目標價</b>：營運面最高的是「{short(op_max['name'], 20)}」{fmt(op_max['tp'], 1)} {UN}。原因是基準與保守情境的現金流折現企業價值是負的、以 0 計，營運假設改善一點仍是 0。"
          f"會改評等的 {len(flips)} 個都是估值面：現金流折現權重取低、同業倍數改用資料庫值降為放空，相對倍數取高變中立。"
          f"另有一個不在主表的對照：現金流折現把股票薪酬加回（不當成本），加權目標價 {fmt(tp_sbcx, 1)} {UN}，降為{rating(U(tp_sbcx))}；本模型把股票薪酬當成本。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。", "Val!B16；Sens 頁各案。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>AI 代理會讓網路流量、資安與開發者平台的用量變大，Cloudflare 是受惠者，模型的營收年增到 FY2032 仍有 {pct(g[8], 0)}。分歧在價格：市值約 {fmt(mcap / 1000, 0)} 十億美元，是近四季營收的 {fmt(ps_own, 0)} 倍；"
           f"但扣掉股票薪酬（約占營收 {pct(sbcr[3], 0)}）與網路資本支出後，模型裡這門生意到 FY2032 都還沒有正的無槓桿自由現金流。"
           f"<b>核心問題：強力放空靠的是什麼？</b>靠現金流接近零加上倍數回到歷史位置；只有一項成立是放空或中立（圖 1）。") + c0 + t1 + c1

four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11-09，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對收盤，各在哪裡？",
          f"<b>兩個方法差很多：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}高於現價。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}，股票薪酬當成本、不加回；情境企業價值為負時以 0 計（模型預設，可撤回）。兩法各 50%。", "Val!B16:B19。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}；<b>基準與保守的現金流折現企業價值是負的</b>（{fmt(evS[1], 0)}、{fmt(evS[2], 0)} {MU}），以 0 計後每股只剩淨現金。",
           table(["項目"] + SC, [["企業價值（原始讀數，百萬美元）"] + [fmt(v, 0) for v in evS], ["現金流折現（每股）"] + [fmt(v, 1) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 1) for v in cmpS],
                                 ["兩法各半"] + [fmt(v, 1) for v in tpS], ["相對收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%。", "Val!B29:D31、B40:D40。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。營運面各項影響都很小，原因見圖 1b。") + c3 + c4
t4 = tcard("t4", "表 4", "只看現金流，股價要成立，哪一項要變成多少？",
           f"<b>核心公司口徑營業利益率起點要由 {pct(m_mod, 1)} 變成 {pct(m_need, 0)}</b>，超過 100%，做不到；現價隱含的企業價值約 {fmt(ev_need / 1000, 0)} 十億美元，是 FY2027 營收的 {fmt(evs_need, 1)} 倍。",
           table(["要改的那一項", "模型", "現價成立要"], [["核心公司口徑營業利益率起點", pct(m_mod, 1), pct(m_need, 0) + "（做不到）"], ["企業價值 ÷ FY2027 營收", "負值", f"{fmt(evs_need, 1)} 倍"], ["永續期新投資報酬率", "等於折現率", "無解"]]),
           "以收盤反解；一階線性近似；其餘輸入不動。", "RevDCF!B7、B13:B21。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4
c5 = card("c5", "圖 5", "現金流：公司口徑和扣股票薪酬後差在哪裡？",
          f"<b>公司口徑自由現金流 FY2027 約 {fmt(fcf[3], 0)} {MU}，但扣掉股票薪酬後的無槓桿自由現金流是 {fmt(fcff[0], 0)}</b>；到 FY2032 仍是 {fmt(fcff[5], 0)}。",
          bar_chart(Y[3:], [{"name": "公司口徑自由現金流", "y": fcf[3:]}, {"name": "無槓桿自由現金流（股票薪酬當成本）", "y": fcff}], MU),
          "公司口徑：營業現金流 − 資本支出，股票薪酬不扣。無槓桿自由現金流：稅後營業損益（含股票薪酬費用）＋折舊攤銷 − 資本支出 ＋ 營運資金淨流入。", "PL 第 86、93 列（情境 B）。")
rows5 = [["合併營收"] + [fmt(v, 0) for v in rev[:8]], ["　營收年增"] + ["—"] + [pct(v, 0) for v in g[1:8]], ["GAAP 營業損益"] + [fmt(v, 0) for v in ebit[:8]],
         ["　GAAP 營業利益率"] + [pct(v, 1) for v in gm[:8]], ["公司口徑營業利益率"] + [pct(v, 1) for v in ngm[:8]], ["股票薪酬占營收"] + [pct(v, 1) for v in sbcr[:8]],
         ["資本支出"] + [fmt(v, 0) for v in cx[:8]], ["自由現金流（公司定義）"] + [fmt(v, 0) for v in fcf[:8]]]
t5 = tcard("t5", "表 5", "損益與現金流（FY2024–FY2025 實績，FY2026 含第四季預估，FY2027 起基準情境）",
           f"營收 FY2025 {fmt(rev[1], 0)} → FY2031 {fmt(rev[7], 0)} {MU}；GAAP 營業損益到 FY2031 仍為負。",
           table([MU] + [y + ("" if i < 2 else " 預估") for i, y in enumerate(Y[:8])], rows5), "會計年度＝曆年。", "PL!C10:J86。")
sec5 = sec("s5", "5　損益與現金流") + c5 + t5
rr = []
for r, nm in ((5, "FY2026 Q4 營收"), (6, "FY2026 Q4 公司口徑營業利益"), (7, "FY2026 全年營收"), (9, "FY2026 公司口徑每股盈餘")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); lo = N("表8", f"{nm} 指引低", "Recon", f"C{r}"); hi = N("表8", f"{nm} 指引高", "Recon", f"D{r}")
    f_ = lambda v, b=b: fmt(v, 2 if b < 100 else 0)
    rr.append([nm, f_(b), f_(lo) if lo == hi else f"{f_(lo)}～{f_(hi)}", Sx("表8", f"{nm} 判定", "Recon", f"F{r}")])
t8 = tcard("t8", "表 8", "模型和公司指引對得上嗎？",
           "營收與指引幾乎一樣；第四季公司口徑營業利益比指引低約 5%（模型用第三季的利潤率，不向指引收斂）。公司過去三次財報都上調全年指引。",
           table(["項目", "模型（基準）", "公司指引", "判定"], rr), "公司指引 2026-11-05（第三季財報）。只作對照。", "Recon!B5:F9、A18:D21。")
sec8 = sec("s8", "6　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}；與模型相同）"], ["最新一季", "已含 2026 第三季（2026-11-05 公布）"],
                                         ["評等邊界", f"離放空只差 {fmt(dist, 1)} 個百分點：股價跌約 {pct(drop_b, 0)} 就降為放空"]], "", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>股價下跌</b>：收盤低於約 {fmt(px_b, 0)} {UN}，上檔超過 −50%，評等就降為放空（目標價不變）。",
    "<b>現金流轉正比模型早</b>：GAAP 營業損益轉正、股票薪酬占營收明顯低於 15%，或資本支出占營收下降。",
    "<b>每季可觀察</b>：營收是否持續超過指引、股票薪酬占營收、資本支出（含 AI 推論 GPU）、GAAP 營業損益。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", ["<b>第四季財報與 2027 年指引</b>（預計 2027-02）。", "<b>現金流折現企業價值以 0 計</b>是模型的預設，可撤回；撤回後目標價變動很小（敏感度表）。"], cls="pend")
sec9 = sec("s9", "7　資料狀態") + t9 + inval + pend

banner = (f"<p>Cloudflare 收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}，離放空只差 {fmt(dist, 1)} 個百分點。看空的是價格不是生意：股價是營收的 {fmt(ps_own, 0)} 倍，模型裡的現金流到 FY2032 都還是負的。</p>")
obs = [f"<b>評等：{rate}，貼近放空邊界。</b>現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}；股價跌約 {pct(drop_b, 0)} 就降為放空。",
       f"<b>為什麼看空：現金流撐不起價格。</b>營收年增 {pct(g[3], 0)}，但股票薪酬約占營收 {pct(sbcr[3], 0)}、網路資本支出約 {pct(cxr[3], 0)}，扣掉後沒有正的現金流。",
       f"<b>強力放空也要倍數回落。</b>股價營收比是同業的 {fmt(rel_own, 1)} 倍，歷史中位是 {fmt(rel_ps, 2)} 倍；停在現況只是{rating(U(tp_now))}。",
       "<b>營運面假設幾乎不動目標價</b>：現金流折現已是 0，營運再好一點仍是 0。",
       "<b>最需要觀察：</b>營收能否持續超過指引、股票薪酬占營收與資本支出何時下降。"]
tiles = [("收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "股票薪酬當成本"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(relm, 2)}"), ("股價營收比", fmt(ps_own, 1), "倍", f"同業的 {fmt(rel_own, 1)} 倍"), ("離放空邊界", fmt(dist, 1), "百分點", "")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；收盤取自 stockanalysis.com。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s8", "6 對帳"), ("s9", "7 資料狀態")]
build(s, "Cloudflare（NET）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.0", rec=False, navs=navs)
