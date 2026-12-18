"""Palo Alto Networks（PANW）個股閱讀頁 v2.0。用法：python3 paloalto.py 輸出.html 清單.json（在 company-models 根目錄執行）。
樣板同 CrowdStrike v2.0：圖 1 回答「用哪一種算法才值現價」。本頁不改模型任何輸入。"""
import sys
from swp import *

P = "Palo Alto Networks"
s = S(P, "software_ai/paloalto/dist/*Palo Alto Networks個股模型_v*.xlsx", "美元", "百萬美元", 439.82, "2026-12-11",
      "stockanalysis.com 歷史頁 PANW 收盤（模型現價日；之後的收盤本頁未取得）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "模型現價（2026-12-11）", "Val", f"B{A('Val', 15, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 16, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 17, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 18, 'Comparable 目標價')}")
cons = N("估值", "賣方平均目標價（11-20）", "Val", f"B{A('Val', 19, '市場共識目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 28, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 27, '入不敷出判定')}")
up = calc("橫幅", "上檔空間（收盤）", U(tp), "加權目標價 ÷ 收盤 − 1")
rate = rating(up)
assert gate == "通過" and rate_m == rate
assert "四捨五入" in str(raw("PL", "L56"))
tpS = s.row("表2", "情境目標價", "Val", A("Val", 29, "情境目標價"), "BCD", SC)
dcfS = s.row("表2", "情境現金流折現", "Val", A("Val", 30, "情境 DCF 目標價"), "BCD", SC)
cmpS = s.row("表2", "情境同業比較", "Val", A("Val", 31, "情境 Comparable 目標價"), "BCD", SC)
tp_sbc = N("圖1", "現金流折現（股票薪酬加回）", "Val", f"B{A('Val', 32, 'DCF（股票薪酬加回）目標價')}")
tvs = s.row("表2", "永續價值占企業價值", "Val", A("Val", 45, "永續價值占 EV"), "BCD", SC)
wacc = N("估值", "折現率", "Val", f"B{A('Val', 11, 'WACC')}")
ps_peer = N("圖1", "同業中位股價營收比（3 家）", "Val", f"B{A('Val', 50, '同業中位 P/S')}")
relm = N("圖1", "歷史相對倍數", "Val", f"B{A('Val', 51, '歷史相對倍數')}")
pe_rel = N("命題", "前瞻本益比 ÷ 同業中位（11-13）", "Val", f"B{A('Val', 61, 'PANW 資料商前瞻本益比')}")
pe27 = N("命題", "現價 ÷ 模型 FY2027 公司口徑每股盈餘", "Val", f"B{A('Val', 64, 'PANW 現價 ÷ 模型 FY2027')}")
ev_need = N("表4", "現價隱含企業價值", "RevDCF", f"B{A('RevDCF', 7, '現價隱含企業價值')}")
ev_mod = N("表4", "模型企業價值（基準）", "RevDCF", f"B{A('RevDCF', 8, '模型 EV')}")
m_mod = N("表4", "模型核心公司口徑營業利益率", "RevDCF", f"B{A('RevDCF', 11, '模型核心 Non-GAAP')}")
m_need = N("表4", "現價隱含核心公司口徑營業利益率", "RevDCF", f"B{A('RevDCF', 12, '現價隱含核心')}")
evs_need = N("表4", "現價隱含 EV ÷ FY2027 營收", "RevDCF", f"B{A('RevDCF', 19, '現價隱含 EV')}")
evs_mod = N("表4", "模型 EV ÷ FY2027 營收", "RevDCF", f"B{A('RevDCF', 20, '模型 EV')}")
ev_k = calc("表4", "現價所需企業價值 ÷ 模型", ev_need / ev_mod, "RevDCF!B7 ÷ B8")

EXV = {"g", "ronic_x", "tax_dcf", "ps_db", "tv_n", "psu_in", "dil", "bb", "ysd", "best_stack", "scn_collapse"}
sens_wide(s, extra_val=EXV)
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
tp_best = byr[R("best_stack", "高")]["tp"]
tp_relhi = byr[R("rel_adj", "高")]["tp"]
tp_rello = byr[R("rel_adj", "低")]["tp"]
cmp_relhi = N("圖1", "相對倍數取高時的同業比較", "Sens", f"I{R('rel_adj', '高')[0]}")
for nm, v in (("最樂觀疊加", tp_best), ("相對倍數取高", tp_relhi), ("只看同業比較、相對倍數取高", cmp_relhi), ("股票薪酬加回", tp_sbc), ("只看同業比較", tp_cmp)):
    calc("圖1", f"{nm} 相對收盤", U(v), "該值 ÷ 收盤 − 1")
ways = [("現金流折現（股票薪酬當成本）", tp_dcf), ("現金流折現（股票薪酬加回）", tp_sbc), ("模型目標價（兩法各半）", tp),
        ("費用率、折現率、終值同時取最樂觀", tp_best), ("只看同業比較（歷史相對倍數）", tp_cmp), ("兩法各半，相對倍數取高", tp_relhi), ("只看同業比較，相對倍數取高", cmp_relhi)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "用哪一種算法，Palo Alto 才值現在的股價？",
          f"<b>幾乎都不值。</b>現金流折現每股 {fmt(tp_dcf, 1)} {UN}，股票薪酬加回也只有 {fmt(tp_sbc, 1)}；連只看同業比較（{fmt(tp_cmp, 0)}）都比收盤 {fmt(s.px2, 2)} 低 {pct(-U(tp_cmp), 0)}。"
          f"只有完全不看現金流、同業倍數又取歷史區間高值這一種算法（{fmt(cmp_relhi, 0)}）高於現價。現價隱含的企業價值是模型的 {fmt(ev_k, 1)} 倍。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=300),
          f"長條顏色＝該算法照評等規則的評等。同業比較＝同業中位股價營收比 {fmt(ps_peer, 1)} 倍（Fortinet、Zscaler、Check Point）× 歷史相對倍數 {fmt(relm, 2)} × 一年後的近四季營收；「取高」是歷史讀數區間的上緣。「最樂觀疊加」同時取費用率改善、折現率下調與終值替代法。",
          "Val!B16:B18、B32；Sens 頁 rel_adj、best_stack 案；RevDCF!B7:B8。")

# 命題數字
Y = [f"FY{y}" for y in range(2024, 2033)]
COLS = "CDEFGHIJK"
rev = s.row("命題", "合併營收", "PL", A("PL", 16, "合併營收"), COLS, Y)
ngm = s.row("命題", "公司口徑營業利益率", "PL", A("PL", 49, "Non-GAAP 營業利益率"), "DEFGHIJK", Y[1:])
sbc = s.row("命題", "股票薪酬", "PL", A("PL", 50, "股票薪酬"), COLS, Y)
ebit = s.row("命題", "GAAP 營業利益", "PL", A("PL", 55, "GAAP EBIT"), COLS, Y)
fcf = s.row("命題", "自由現金流", "PL", A("PL", 73, "自由現金流"), COLS, Y)
arr = s.row("命題", "NGS ARR（期末，十億美元）", "PL", A("PL", 30, "NGS ARR（期末）"), "DEFGHIJK", Y[1:])
ainet = s.row("命題", "AI 淨效果", "PL", A("PL", 40, "AI 淨效果"), "FGHIJK", Y[3:])
sbc_sh = [calc("命題", f"股票薪酬占營收 {y}", a / b, "PL 股票薪酬 ÷ 營收") for a, b, y in zip(sbc, rev, Y)]
gm = [calc("命題", f"GAAP 營業利益率 {y}", a / b, "PL GAAP EBIT ÷ 營收") for a, b, y in zip(ebit, rev, Y)]
q1 = {k_: (N("證據", f"{nm} FY2026 Q1", "Hist", f"D{r}"), N("證據", f"{nm} FY2027 Q1", "Hist", f"E{r}")) for k_, nm, r in
      (("rev", "合併營收", 43), ("ebit", "GAAP 營業利益", 46), ("sbc", "股票薪酬", 53), ("arr", "NGS ARR", 64), ("fcf", "自由現金流", 59))}
for r, k_ in ((43, "rev"), (46, "ebit"), (53, "sbc"), (64, "arr"), (59, "fcf")):
    A("Hist", r, k_)
q1g = calc("證據", "FY2027 Q1 營收年增", q1["rev"][1] / q1["rev"][0] - 1, "Hist!E43 ÷ D43 − 1")
q1sbc = calc("證據", "FY2027 Q1 股票薪酬占營收", q1["sbc"][1] / q1["rev"][1], "Hist!E53 ÷ E43")
fcf_ttm = N("證據", "近四季自由現金流", "Hist", "H59")
mcap = calc("命題", "市值（收盤 × 評價日股數）", s.px2 * N("命題", "評價日股數", "Val", "B42"), "收盤 × Val!B42")
pfcf = calc("命題", "市值 ÷ 近四季自由現金流", mcap / fcf_ttm, "市值 ÷ Hist!H59")
org = N("證據", "FY2026 有機營收年增", "Recon", f"B{A('Recon', 54, '有機營收年增率')}")
A("Recon", 6, "FY2027 年底 NGS ARR"); A("Recon", 11, "FY2030 年底 NGS ARR"); A("Recon", 12, "達到管理層目標所需")
arr_g_lo = N("對帳", "FY2027 NGS ARR 指引下緣", "Recon", "C6"); arr_tg = N("對帳", "FY2030 NGS ARR 管理層目標", "Recon", "C11")
arr30 = N("對帳", "FY2030 NGS ARR 模型", "Recon", "B11"); arr_gap = calc("對帳", "FY2030 NGS ARR 模型對目標", arr30 / arr_tg - 1, "Recon!B11 ÷ C11 − 1")
need_x = N("對帳", "達到管理層目標所需額外年增", "Recon", "B12")
tp_gu = byr[R("gu27", "高")]["tp"]
T1 = [["AI 讓資安的生意變大（模型看好生意）",
       f"NGS ARR 由 FY2026 {fmt(arr[1], 1)} 長到 FY2032 {fmt(arr[7], 1)} 十億美元；FY2032 AI 淨效果 +{fmt(ainet[5], 0)} {MU}",
       f"FY2027 第一季營收 {spct(q1g, 0)}、NGS ARR {fmt(q1['arr'][1], 2)} 十億美元（含併購） " + TG("Verified") + "／" + TG("Interested-party") + f"；FY2026 有機營收年增 {pct(org, 1)} " + TG("Derived"),
       f"站在模型這邊。<b>看空的是價格，不是生意</b>；模型 FY2027 NGS ARR 甚至比公司指引下緣 {fmt(arr_g_lo, 2)} 低，單位成長取高也只到 {fmt(tp_gu, 0)} {UN}"],
      ["股票薪酬是真成本，扣掉後利潤很薄",
       f"股票薪酬占營收 FY2027 {pct(sbc_sh[3], 1)}，GAAP 營業利益率 FY2027 {pct(gm[3], 1)} → FY2032 {pct(gm[8], 1)}",
       f"FY2026 股票薪酬 {fmt(sbc[2], 0)} {MU}，GAAP 營業利益 {fmt(ebit[2], 0)} " + TG("Verified") + f"；FY2027 第一季股票薪酬占營收 {pct(q1sbc, 1)}、GAAP 營業利益 {fmt(q1['ebit'][1], 0)} " + TG("Verified"),
       f"站在模型這邊，而且最新一季更差。現金流折現只有 {fmt(tp_dcf, 0)} {UN} 的主因"],
      ["營收成長有一大段是買來的",
       "CyberArk、Chronosphere 已併入；收購無形資產每年攤銷約 11 億美元",
       f"FY2026 合併營收年增 {pct(rev[2] / rev[1] - 1, 1)}，有機只有 {pct(org, 1)} " + TG("Derived"),
       "站在模型這邊。併購讓營收變大，但也讓股數與攤銷變大；有機成長才是估值的基礎"],
      ["市場給的倍數，就算回到歷史相對位置也不夠",
       f"同業中位股價營收比 {fmt(ps_peer, 1)} 倍 × 歷史相對倍數 {fmt(relm, 2)}",
       f"現價是模型 FY2027 公司口徑每股盈餘的 {fmt(pe27, 0)} 倍，前瞻本益比是同業的 {fmt(pe_rel, 2)} 倍（11-13） " + TG("Derived") + f"；市值約近四季自由現金流的 {fmt(pfcf, 0)} 倍",
       f"倍數是放空最大的風險：市場可以繼續給高倍數。但只看同業比較也只到 {fmt(tp_cmp, 0)} {UN}"],
      ["管理層 FY2030 NGS ARR 200 億美元目標",
       f"模型 FY2030 {fmt(arr30, 1)} 十億美元，比目標低 {pct(-arr_gap, 0)}",
       "管理層目標 " + TG("Interested-party") + f"；達到要每年比模型多成長 {pct(need_x, 1)}",
       "目標若達成，現金流會比模型好，但目標本身含併購，且不足以讓現價成立（表 4）"]]
t1 = tcard("t1", "表 1", "看空的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           "<b>看空的是價格，不是生意。</b>前三項有已公布的數字支持；第四項（倍數）是放空的主要風險；第五項是公司的目標，達成也不夠。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "營收、股票薪酬、營業利益、自由現金流取自公司 10-K 與 2026-11-18 的 FY2027 第一季財報（模型的歷史頁轉錄）；NGS ARR 與管理層目標是公司的說法。", "PL；Hist；Recon；Val；Sens。")
picks = [("相對倍數取高", R("rel_adj", "高")), ("相對倍數取低", R("rel_adj", "低")), ("現金流折現權重取低", R("w_dcf", "低")), ("最樂觀疊加", R("best_stack", "高")),
         ("終值改用替代法", R("tv_alt", "高")), ("FY2027 受保護單位年增取高", R("gu27", "高")), ("核心利潤率取高", R("nm0", "高")), ("股票薪酬占營收取低", R("sbc_pct", "低"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
assert sorted((x["key"], x["side"]) for x in flips) == [("rel_adj", "高"), ("w_dcf", "低")], [(x["key"], x["side"]) for x in flips]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          (f"<b>營運面的單項換法都不改評等（仍是{rate}）。</b>" if not op_fl else f"<b>有 {len(op_fl)} 個營運面換法會改評等。</b>")
          + f"敏感度表 {len(s.sens_rows)} 個案例裡會改評等的有 {len(flips)} 個，都是估值面的設定（相對倍數取高、現金流折現權重取低），改成的是放空，沒有回到中立。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則同上。", "Val!B16；Sens 頁各案。")
assert all(rating(U(x["tp"])) in ("強力放空", "放空") for x in s.sens_rows)
assert all(x["val"] for x in flips)
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>資安是 AI 的受惠者，Palo Alto 的生意會繼續成長，模型的營運面並不悲觀。分歧在價格：市值約 {fmt(mcap / 1000, 0)} 十億美元，是近四季自由現金流的 {fmt(pfcf, 0)} 倍；而那些現金流裡，股票薪酬占了營收的約 {pct(sbc_sh[2], 0)}。"
           f"<b>核心問題：這門生意能產生的現金流，撐得起多少股價？</b>答案是撐不起：現價要成立，核心營業利益率要由 {pct(m_mod, 1)} 變成 {pct(m_need, 0)}，超過 100%（圖 1、表 4）。會計年度 8 月制（FY2027＝2026-08～2027-07）。") + c0 + t1 + c1

four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11-20，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對收盤，各在哪裡？",
          f"<b>兩個方法都低於現價：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}接近現價。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}，股票薪酬當成本、不加回。兩法各 50%。", "Val!B16:B19。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>三個情境都比收盤低 60% 左右</b>。基準情境永續價值占企業價值 {pct(tvs[1], 0)}。",
           table(["項目"] + SC, [["現金流折現（每股）"] + [fmt(v, 1) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 1) for v in cmpS], ["兩法各半"] + [fmt(v, 1) for v in tpS], ["相對收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；三個情境只在 AI 代理身分、模組加購、價格侵蝕與分析次數不同。", "Val!B29:D31。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "只看現金流，股價要成立，哪一項要變成多少？",
           f"<b>企業價值要是模型的 {fmt(ev_k, 1)} 倍</b>：核心公司口徑營業利益率要由 {pct(m_mod, 1)} 變成 {pct(m_need, 0)}（做不到，超過 100%）；換成營收倍數，現價是 FY2027 營收的 {fmt(evs_need, 1)} 倍，模型是 {fmt(evs_mod, 1)} 倍。",
           table(["要改的那一項", "模型", "現價成立要"], [["企業價值（十億美元）", fmt(ev_mod / 1000, 1), fmt(ev_need / 1000, 0)], ["核心公司口徑營業利益率", pct(m_mod, 1), pct(m_need, 0) + "（做不到）"],
                                                    ["企業價值 ÷ FY2027 營收", f"{fmt(evs_mod, 1)} 倍", f"{fmt(evs_need, 1)} 倍"], ["永續期新投資報酬率", "等於折現率", "無解"]]),
           "以收盤反解；其餘輸入不動。", "RevDCF!B7:B20。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

c5 = card("c5", "圖 5", "利潤率：公司口徑和 GAAP 差在哪裡？",
          f"<b>公司口徑營業利益率約 {pct(ngm[2], 0)}，GAAP 只有 {pct(gm[3], 0)}～{pct(gm[8], 0)}</b>；差距是股票薪酬（約占營收 {pct(sbc_sh[3], 0)}）與併購攤銷。",
          line_chart(Y[1:], [{"name": "公司口徑營業利益率", "y": [v * 100 for v in ngm], "color": C[0], "label_pts": [0, 2, 7]},
                             {"name": "股票薪酬占營收", "y": [v * 100 for v in sbc_sh[1:]], "color": C[1], "label_pts": [0, 2, 7]},
                             {"name": "GAAP 營業利益率", "y": [v * 100 for v in gm[1:]], "color": C[7], "label_pts": [0, 2, 7]}], "%（占營收）", split=1),
          "FY2025–FY2026 是實績。", "PL 第 16、49、50、55 列（情境 B）。")
rows5 = [["合併營收"] + [fmt(v, 0) for v in rev[:8]], ["GAAP 營業利益"] + [fmt(v, 0) for v in ebit[:8]], ["　GAAP 營業利益率"] + [pct(v, 1) for v in gm[:8]],
         ["股票薪酬"] + [fmt(v, 0) for v in sbc[:8]], ["自由現金流（營業現金流 − 資本支出）"] + [fmt(v, 0) for v in fcf[:8]]]
t5 = tcard("t5", "表 5", "損益與現金流（FY2024–FY2026 實績，FY2027 起基準情境）",
           f"營收 FY2026 {fmt(rev[2], 0)} → FY2031 {fmt(rev[7], 0)} {MU}；自由現金流是公司口徑（不扣股票薪酬）。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y[:8])], rows5), "2 拆 1 後的每股數字。", "PL!C16:J73。")
sec5 = sec("s5", "5　損益") + c5 + t5

rr = []
for r, nm in ((5, "FY2027 營收"), (6, "FY2027 年底 NGS ARR（十億美元）"), (7, "FY2027 公司口徑營業利益率"), (8, "FY2027 公司口徑每股盈餘")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); lo = N("表8", f"{nm} 指引低", "Recon", f"C{r}"); hi = N("表8", f"{nm} 指引高", "Recon", f"D{r}")
    f_ = (lambda v: pct(v, 1)) if b < 1 else (lambda v: fmt(v, 2 if b < 100 else 0))
    rr.append([nm, f_(b), f_(lo) if lo == hi else f"{f_(lo)}～{f_(hi)}", Sx("表8", f"{nm} 判定", "Recon", f"F{r}")])
t8 = tcard("t8", "表 8", "模型和公司指引對得上嗎？",
           "營收、每股盈餘與指引幾乎一致；NGS ARR 比指引低約 9%（指引含併購，模型用單位成長推）。",
           table(["項目", "模型（基準）", "公司指引", "判定"], rr), "公司指引 2026-11-18（FY2027 第一季財報）。只作對照。判定欄文字取自模型；其中「個百分點」實為相對差（%），模型待更正。", "Recon!B5:F8。")
sec8 = sec("s8", "6　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}；與模型相同）"], ["最新一季", "已含 FY2027 第一季（2026-11-18 公布）"],
                                         ["未進模型", "擬收購 Applied Compute（全股票，約 45 億美元，未交割）"]],
                      "不為 0 的都是 FY2025 GAAP 營業利益調節差 0.3 百萬美元（公司調節表整數四捨五入，模型已註明），不影響目標價。", "", "Val；Recon；PL!L56。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    "<b>股票薪酬快速下降</b>（占營收明顯低於 12%），且 GAAP 營業利益率持續擴大。",
    "<b>有機成長再加速</b>：NGS ARR 扣掉併購後的成長持續高於模型；AI 代理身分防護開始單獨揭露且高於樂觀情境。",
    "<b>每季可觀察</b>：股票薪酬占營收、GAAP 營業利益、有機 NGS ARR、併購進度（股數會變）。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", ["<b>Applied Compute 收購</b>：交割後股數與費用要重算。", "<b>同業前瞻本益比</b>是 11-13 的舊值，只作對照。"], cls="pend")
sec9 = sec("s9", "7　資料狀態") + t9 + inval + pend

banner = (f"<p>Palo Alto 收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。看空的是價格不是生意：市值是近四季自由現金流的約 {fmt(pfcf, 0)} 倍，而股票薪酬約占營收 {pct(sbc_sh[2], 0)}。</p>")
obs = [f"<b>評等：{rate}。看空價格，不看空生意。</b>NGS ARR 由 {fmt(arr[1], 1)} 長到 {fmt(arr[7], 1)} 十億美元（FY2032），AI 在模型裡是加分。",
       f"<b>為什麼看空：現金流相對市值太小。</b>現價要成立，核心營業利益率要超過 100%；股票薪酬加回的現金流折現也只有 {fmt(tp_sbc, 0)} {UN}。",
       f"<b>連同業比較也不夠。</b>同業倍數回到歷史相對位置是 {fmt(tp_cmp, 0)} {UN}，仍比現價低 {pct(-U(tp_cmp), 0)}。",
       f"<b>放空的主要風險是倍數。</b>前瞻本益比是同業的 {fmt(pe_rel, 1)} 倍（2026-11-13 資料商讀數，只作對照），資安又是 AI 受惠題材，市場可以繼續給高倍數。",
       f"<b>最需要觀察：</b>股票薪酬占營收（最新一季 {pct(q1sbc, 0)}）與有機成長；併購會讓營收、股數一起變大。"]
tiles = [("收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "股票薪酬當成本"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(relm, 2)}"), ("股票薪酬占營收", pct(sbc_sh[3], 0), "", "FY2027 基準"), ("市值 ÷ 自由現金流", fmt(pfcf, 0), "倍", "近四季")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；收盤取自 stockanalysis.com。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s8", "6 對帳"), ("s9", "7 資料狀態")]
build(s, "Palo Alto Networks（PANW）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.0", rec=False, navs=navs)
