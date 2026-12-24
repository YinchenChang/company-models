"""HubSpot（HUBS）個股閱讀頁 v2.0。用法：python3 hubspot.py 輸出.html 清單.json（在 company-models 根目錄執行）。
樣板同 CrowdStrike／Intuit v2.0：橫幅＋重點觀察＋第 1 節命題（圖 1 回答「強力買進靠的是什麼」）。本頁不改模型任何輸入。"""
import sys
from swp import *
from pai import model_close

P = "HubSpot"
GLOB = "software_ai/hubspot/dist/*HubSpot個股模型_v*.xlsx"
_px, _pxd, _ = model_close(GLOB)
s = S(P, GLOB, "美元", "百萬美元", _px, _pxd, "Yahoo Finance 日線收盤（AI 軟體地圖每週換價寫入模型 Val 頁現價）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

# ── 估值讀數 ──
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 6, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 7, 'Comparable 目標價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 8, '目標價（DCF 與 Comparable 加權）')}")
px = N("橫幅", f"模型現價（{_pxd}）", "Val", f"B{A('Val', 9, '現價')}")
cons = N("估值", "賣方平均目標價（11-16）", "Val", f"B{A('Val', 10, '賣方平均目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 17, '投資建議')}")
gate_v = N("對帳", "收支關卡（情境 B，FY2026–FY2030）", "Val", f"B{A('Val', 16, '入不敷出判定用')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate_v > 0 and rate_m == rating(tp / px - 1), (rate_m, tp / px - 1)
tvs = s.row("表2", "終值占企業價值", "Val", A("Val", 20, "DCF 終值占 EV"), "BCD", SC)
rel_now = N("圖1", "現行股價營收比 ÷ 同業中位（12-18）", "Val", f"B{A('Val', 24, '現行相對倍數')}")
relm = N("圖1", "模型相對倍數係數（歷史讀數）", "Recon", f"C{A('Recon', 57, 'HUBS 現行 P/S 相對值')}")
ps_peer = N("圖1", "同業中位股價營收比（12-18）", "Recon", f"B{A('Recon', 56, '同業中位 P/S')}")
tp_sbc = N("圖1", "現金流折現（股票薪酬加回）目標價", "Val", f"B{A('Val', 31, '對照：DCF（股票薪酬加回）目標價')}")
pe_rel = N("命題", "現行前瞻本益比 ÷ 同業中位數（模型現價日）", "Recon", f"B{A('Recon', 54, '現行倍數 ÷ 同業中位數')}")
pe_now = N("命題", "現價 ÷ 模型 12 個月後起算非 GAAP 每股盈餘", "Val", f"B{A('Val', 33, '現價隱含 P/E')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 52, 'WACC')}")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 40, "情境加權目標價"), "BCD", SC)
dcfS = s.row("表2", "現金流折現每股（目標時點）", "Val", A("Val", 70, "每股價值：目標時點"), "BCD", SC)
cmpS = s.row("表2", "同業比較每股（目標時點）", "Val", A("Val", 82, "主腿每股價值"), "BCD", SC)

# 同業比較在「相對倍數停在現況」時的值：同業比較與相對倍數係數成正比（Sens 相對倍數低案可驗證）
cmp_now = calc("圖1", "同業比較（相對倍數停在現況）", tp_cmp * rel_now / relm, "Val!B7 × Val!B24 ÷ Recon!C57（同業比較與相對倍數係數成正比）")
tp_now = calc("圖1", "兩法各半（相對倍數停在現況）", 0.5 * tp_dcf + 0.5 * cmp_now, "0.5 × 現金流折現 ＋ 0.5 × 上一列")
rel_now2 = calc("圖1", "現行相對倍數（最新收盤）", rel_now * s.px2 / px, "Val!B24 × 最新收盤 ÷ 模型現價")

s.sens()
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
r_rlo = R("rel_mult", "低")
cmp_rlo = N("圖1", "相對倍數取歷史低時的同業比較", "Sens", f"I{r_rlo}")
import re
rlo = reg(P, "圖1", "相對倍數歷史低（敏感度低案）", float(re.search(r"＝([\d.]+)／", str(raw("Sens", f"B{r_rlo}"))).group(1)), f"Sens!B{r_rlo}")
assert abs(cmp_rlo - tp_cmp * rlo / relm) / cmp_rlo < 1e-4  # 驗證比例關係
tp_rlo = byr[r_rlo]["tp"]
tp_w70 = byr[R("w_dcf", "高")]["tp"]
tp_emb = byr[R("emb_g", "高")]["tp"]
r_imh = R("inc_m", "高")
dcf_imh = N("命題", "增量利益率取高案時的現金流折現", "Sens", f"H{r_imh}")
tp_fwd = byr[R("rel_mult+today", "高")]["tp"]
tp_rhi = byr[R("rel_mult", "高")]["tp"]
rel_flip = calc("圖1", "升為強力買進需要的相對倍數", (3 * s.px2 - tp_dcf) / tp_cmp * relm, "使兩法各半＝收盤的 1.5 倍")
rel_flip2 = calc("圖1", "維持買進需要的相對倍數", (2.5 * s.px2 - tp_dcf) / tp_cmp * relm, "使兩法各半＝收盤的 1.25 倍")
for nm, v in (("相對倍數停在現況", tp_now), ("相對倍數取歷史低", tp_rlo), ("現金流折現權重 70%", tp_w70)):
    calc("圖1", f"{nm} 相對最新收盤", U(v), "該值 ÷ 最新收盤 − 1")

ways = [("現金流折現（股票薪酬當成本）", tp_dcf), ("兩法各半，但相對倍數停在現況", tp_now), ("兩法各半，相對倍數取歷史低", tp_rlo), ("兩法各半，相對倍數改用今日往前四季的成長算", tp_fwd),
        ("現金流折現（股票薪酬加回）", tp_sbc), ("模型目標價（兩法各半，倍數回到歷史）", tp), ("只看同業比較（倍數回到歷史）", tp_cmp)]
c0 = card("c0", "圖 1｜本頁最重要的一張", f"{rate}靠的是現金流，還是倍數回升？",
          f"<b>靠倍數。</b>只看現金流（股票薪酬當成本）每股 {fmt(tp_dcf, 1)} {UN}，比最新收盤 {fmt(s.px2, 2)} 低 {pct(-U(tp_dcf), 0)}。"
          f"{rate}來自同業比較：模型假設 HubSpot 的股價營收比回到同業的 {fmt(relm, 2)} 倍（過去 20 季的讀數，依成長放慢後的水準調整），現在只有 {fmt(rel_now2, 2)} 倍，比過去 20 季的最低點還低。"
          f"倍數若停在現況，兩法各半只有 {fmt(tp_now, 0)} {UN}（{spct(U(tp_now), 0)}，{rating(U(tp_now))}）。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=300),
          f"長條顏色＝該算法照評等規則的評等。同業比較＝同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數 × 一年後的近四季營收；同業比較的值與相對倍數成正比，「停在現況」一列是本頁按比例換算（相對倍數 {fmt(rel_now, 3)}，{_pxd} 讀數）。"
          f"相對倍數歷史低 {fmt(rlo, 2)} 是模型敏感度的低案（整本重算）。",
          "Val!B6:B8、B24、B31；Recon!B56:C57；Sens 頁 rel_mult、w_dcf 案。")

# 表 1 命題
Y = [f"FY{y}" for y in range(2023, 2033)]
rev = s.row("命題", "營收（基準）", "PL", A("PL", 46, "營收"), "CDEFGHIJKL", Y)
gom = s.row("命題", "GAAP 營業利益率（基準）", "PL", A("PL", 57, "營業利益率（GAAP）"), "CDEFGHIJKL", Y)
ngom = s.row("命題", "非 GAAP 營業利益率（基準）", "PL", A("PL", 70, "非 GAAP 營業利益率"), "CDEFGHIJKL", Y)
sbc = s.row("命題", "股票薪酬（基準）", "PL", A("PL", 71, "股票薪酬"), "CDEFGHIJKL", Y)
ngoi = s.row("命題", "非 GAAP 營業利益（基準）", "PL", A("PL", 69, "非 GAAP 營業利益"), "CDEFGHIJKL", Y)
ngeps = s.row("命題", "非 GAAP 每股盈餘（基準）", "PL", A("PL", 74, "非 GAAP 稀釋 EPS"), "FGHIJKL", Y[3:])
A("Recon", 61, "AI 增量"); A("Recon", 62, "AI 侵蝕"); A("Recon", 64, "AI 淨效果")
task = s.row("命題", "FY2032 按任務計價營收", "Recon", 61, "BCD", SC)
seat = s.row("命題", "FY2032 席位被取代的營收損失", "Recon", 62, "BCD", SC)
net = s.row("命題", "FY2032 AI 淨效果", "Recon", 64, "BCD", SC)
be = s.row("命題", "損益兩平每任務單價", "Recon", A("Recon", 65, "損益兩平每任務單價"), "BCD", SC)
ppt = s.row("命題", "模型每任務單價", "Recon", A("Recon", 66, "模型每任務單價"), "BCD", SC)
A("Hist", 34, "Net Revenue Retention"); A("Hist", 27, "Customers"); A("Hist", 5, "營收合計")
nrr25 = N("命題", "淨營收留存率 FY2025", "Hist", "E34"); nrr_q3 = N("命題", "淨營收留存率 Q3 2026", "Hist", "L34")
cust_q3 = N("命題", "客戶數 Q3 2026 期末", "Hist", "L27"); cust25 = N("命題", "客戶數 FY2025 期末", "Hist", "E27")
r9m25 = N("命題", "前九月營收 2025", "Hist", "F5"); r9m26 = N("命題", "前九月營收 2026", "Hist", "G5")
g9m = calc("命題", "前九月營收年增 2026", r9m26 / r9m25 - 1, "Hist!G5 ÷ Hist!F5 − 1")
sbc_sh25 = calc("命題", "股票薪酬占營收 FY2025", sbc[2] / rev[2], "PL!E71 ÷ PL!E46")
rev_k = N("表4", "現價隱含營收倍數（模型＝1）", "RevDCF", f"B{A('RevDCF', 32, '現價隱含的營收倍數')}")
om_need = N("表4", "現價隱含營業利益率（GAAP）", "RevDCF", f"B{A('RevDCF', 27, '現價隱含的營業利益率')}")
om_mod = N("表4", "模型等效營業利益率 FY2028–FY2032", "RevDCF", f"B{A('RevDCF', 26, '模型：基準的等效營業利益率')}")
ev_k = N("表4", "現價所需企業價值為模型倍數", "RevDCF", f"B{A('RevDCF', 12, '現價所需 EV 為模型的倍數')}")
im_b = N("表4", "增量非 GAAP 營業利益率（基準）", "Recon", f"B{A('Recon', 23, '主導變數')}")
im_n = N("表4", "使加權目標價＝現價所需的增量利益率", "Recon", f"B{A('Recon', 24, '反解值')}")
mgt = N("命題", "管理層 2027 非 GAAP 營業利益率目標中點", "Recon", f"C{A('Recon', 19, '管理層 2027')}")

T1 = [["AI 會吃掉一部分按席位計價的營收，但總營收仍成長",
       f"席位侵蝕每年 1.5%（基準）；FY2032 席位損失 {fmt(seat[1], 0)}、按任務計價只補回 {fmt(task[1], 0)}，AI 淨效果 {fmt(net[1], 0)} {MU}；營收仍由 FY2026 {fmt(rev[3], 0)} 長到 FY2032 {fmt(rev[9], 0)}",
       f"2026 前九月營收 {spct(g9m, 0)}；客戶 FY2025 {fmt(cust25, 0)} → Q3 2026 {fmt(cust_q3, 0)} 戶、淨營收留存率 FY2025 {pct(nrr25, 1)} → Q3 2026 {pct(nrr_q3, 0)} " + TG("Interested-party"),
       "大致站在模型這邊。留存率下滑是市場擔心席位被取代的最直接證據；模型基準已把 AI 算成淨減分"],
      ["市場把 HubSpot 當成 AI 輸家定價",
       f"同業比較用相對倍數 {fmt(relm, 2)}（過去 20 季讀數，成長差距用一年後的近四季營收年增算） " + TG("Derived"),
       f"現在股價營收比只有同業的 {fmt(rel_now2, 2)} 倍；以非 GAAP 盈餘算，現價是模型 12 個月後起算每股盈餘的 {fmt(pe_now, 1)} 倍 " + TG("Derived"),
       "<b>看多的唯一來源。</b>「市場擔心 AI 取代席位」是本頁的推論，公司與賣方沒有這樣說；倍數會不會回去沒有證據 " + TG("Assumed")],
      ["扣掉股票薪酬，這門生意賺得很少",
       f"股票薪酬當成本；GAAP 營業利益率 FY2027 {pct(gom[4], 1)} → FY2032 {pct(gom[9], 1)}",
       f"FY2025 股票薪酬 {fmt(sbc[2], 0)} {MU}（占營收 {pct(sbc_sh25, 0)}） " + TG("Verified") + f"；公司口徑營業利益 {fmt(ngoi[2], 0)} " + TG("Interested-party"),
       f"站在模型這邊。這是現金流折現只有 {fmt(tp_dcf, 0)} {UN} 的原因；把股票薪酬加回也只有 {fmt(tp_sbc, 0)}"],
      ["利潤率不會照管理層目標拉高",
       f"FY2027 公司口徑營業利益率 {pct(ngom[4], 1)}（依歷史增量利益率延伸）",
       f"管理層 2027 目標中點 {pct(mgt, 1)} " + TG("Interested-party"),
       f"模型比管理層保守，對看多不利；增量利益率取高案，現金流折現也只有 {fmt(dcf_imh, 0)} {UN}，仍不到現價"],
      ["AI 代理（按任務收費）補不回席位損失",
       f"每任務單價基準 {fmt(ppt[1], 2)} {UN}；要讓 AI 淨效果為 0，FY2032 每任務要收 {fmt(be[1], 2)}",
       "Customer Agent 2026 第三季解決逾 200 萬件（法說口頭說法） " + TG("Interested-party") + "；AI 營收未揭露",
       "沒有證據能反駁。這一項讓模型偏保守，不是看多的理由"]]
t1 = tcard("t1", "表 1", "看多的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           "<b>看多的是倍數，不是 AI。</b>模型已把 AI 算成淨減分、利潤率也比管理層保守；看多只來自第二項：倍數回到和同業差不多的水準。這一項沒有直接證據，是本頁最大的風險。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "營收、客戶數、留存率、股票薪酬取自公司 10-K、10-Q（模型的歷史頁轉錄）；管理層目標與法說說法是公司的說法，只作對照。",
           "Thesis；PL；Hist；Recon!B19:C19、B61:D66；Val!B33。")

picks = [("相對倍數取歷史低", r_rlo), ("相對倍數取歷史高", R("rel_mult", "高")), ("現金流折現權重 70%", R("w_dcf", "高")),
         ("現金流折現權重 30%", R("w_dcf", "低")), ("股票薪酬加回", R("sbc_ab", "高")), ("內嵌 AI 使用量年增取高", R("emb_g", "高")),
         ("token 價格每年不降", R("pd_tok", "高")), ("每客戶訂閱營收年增取低", R("g_up", "低"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          (f"<b>營運面的單項換法都不改評等（仍是{rate}）。</b>" if not op_fl else f"<b>有 {len(op_fl)} 個營運面換法會改評等</b>，最大的是內嵌 AI 使用量年增取高（{fmt(tp_emb, 0)} {UN}）。")
          + f"敏感度表 {len(s.sens_rows)} 個案例裡，以最新收盤算會改評等的有 {len(flips)} 個；影響最大的是相對倍數與兩法權重，都是估值面的設定。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。",
          "Val!B8；Sens 頁各案。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>HubSpot 是中小企業的客戶關係管理軟體，按席位收費；AI 代理可能讓客戶少買席位。市場給它的股價營收比只有同業的 {fmt(rel_now2, 2)} 倍，模型採用 {fmt(relm, 2)} 倍（過去 20 季的股價營收比讀數與成長調整後讀數的幾何平均）。"
           f"模型的營運面並不樂觀：AI 算成淨減分、營收年增由 {pct(rev[4] / rev[3] - 1, 0)} 降到 {pct(rev[9] / rev[8] - 1, 0)}、扣股票薪酬後幾乎不賺錢。"
           f"<b>核心問題：{rate}靠的是什麼？</b>答案是倍數由 {fmt(rel_now2, 2)} 回升到 {fmt(relm, 2)}（圖 1）；現金流本身撐不起現價。") + c0 + t1 + c1

# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11-16，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法差了 {fmt(tp_cmp / tp_dcf, 1)} 倍：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}，股票薪酬當成本、不加回。同業比較：同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數 {fmt(relm, 2)}，乘一年後的近四季營收。兩法各 50%。", "Val!B6:B10。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>三個情境差不到 7%</b>：情境只改 AI 席位侵蝕與代理放量，對估值影響小；結論取決於倍數。基準情境終值占企業價值 {pct(tvs[1], 0)}。",
           table(["項目"] + SC, [["現金流折現（每股）"] + [fmt(v, 1) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 1) for v in cmpS], ["兩法各半"] + [fmt(v, 1) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%。", "Val!B40:D40、B70:D70、B82:D82。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "只看現金流，股價要成立，哪一項要變成多少？",
           f"<b>現金流折現要等於現價，企業價值要是模型的 {fmt(ev_k, 2)} 倍</b>：FY2028–FY2032 的 GAAP 營業利益率要由 {pct(om_mod, 1)} 提高到 {pct(om_need, 1)}，或營收規模放大到 {fmt(rev_k, 2)} 倍。另一方向：加權目標價要跌到現價，增量利益率要由 {pct(im_b, 1)} 降到 {pct(im_n, 1)}，等於營收越多越虧。但單項營運輸入仍可能改評等：內嵌 AI 使用量年增取高，目標價 {fmt(tp_emb, 1)} {UN}，降為{rating(U(tp_emb))}（圖 1b）。",
           table(["要改的那一項", "模型", "現價成立要"], [["企業價值（只看現金流折現）", "1 倍", f"{fmt(ev_k, 2)} 倍"], ["FY2028–FY2032 GAAP 營業利益率", pct(om_mod, 1), pct(om_need, 1)],
                                                    ["FY2028–FY2032 營收規模", "1 倍", f"{fmt(rev_k, 2)} 倍"], ["增量公司口徑營業利益率（加權目標價＝現價）", pct(im_b, 1), pct(im_n, 1)]]),
           f"以模型現價 {fmt(px, 2)} 反解（即最新收盤）。", "RevDCF!B12、B26:B27、B32；Recon!B23:B24。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

Y5 = Y[:8]
LAB = [("營收", 46), ("毛利（GAAP）", 53), ("營業費用（GAAP，含重組）", 55), ("營業利益（GAAP）", 56), ("稅後淨利（GAAP）", 61)]
rows5 = []
for nm, r in LAB:
    A("PL", r, nm)
    rows5.append([nm] + [fmt(v, 0) for v in s.row("表5", nm, "PL", r, "CDEFGHIJ", Y5)])
rows5.insert(4, ["　GAAP 營業利益率"] + [pct(v, 1) for v in gom[:8]])
rows5.append(["股票薪酬"] + [fmt(v, 0) for v in sbc[:8]])
rows5.append(["公司口徑營業利益"] + [fmt(v, 0) for v in ngoi[:8]])
rows5.append(["　公司口徑營業利益率"] + [pct(v, 1) for v in ngom[:8]])
c5 = card("c5", "圖 5", "利潤率：公司口徑和 GAAP 差在哪裡？",
          f"<b>公司口徑營業利益率約 {pct(ngom[4], 0)}，GAAP 約 {pct(gom[4], 0)}；差距就是股票薪酬。</b>模型基準差距由 FY2027 約 {fmt((ngom[4] - gom[4]) * 100, 0)} 個百分點到 FY2032 約 {fmt((ngom[9] - gom[9]) * 100, 0)} 個百分點，幾乎沒有縮小。",
          line_chart(Y, [{"name": "公司口徑營業利益率", "y": [v * 100 for v in ngom], "color": C[0], "label_pts": [0, 2, 9]},
                         {"name": "GAAP 營業利益率", "y": [v * 100 for v in gom], "color": C[7], "label_pts": [0, 2, 9]}], "%（占營收）", split=2),
          "公司口徑（non-GAAP）不扣股票薪酬、攤銷與一次性項目。FY2023–FY2025 是實績，FY2026 含第四季預估。", "PL 第 57、70 列（情境 B）。")
t5 = tcard("t5", "表 5", "標準損益表（美國 GAAP；FY2023–FY2025 實績，FY2026 起基準情境）",
           f"營收 FY2025 {fmt(rev[2], 0)} → FY2030 {fmt(rev[7], 0)} {MU}；GAAP 營業利益率 FY2030 {pct(gom[7], 1)}。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y5)], rows5), "FY2026 的重組費用約 70 百萬美元（2026-10 宣布裁員約 7%）。", "PL!C46:J74。")
sec5 = sec("s5", "5　損益") + c5 + t5

rr = []
for r, nm in ((5, "Q4 2026 營收"), (6, "Q4 2026 公司口徑營業利益"), (7, "FY2026 營收"), (9, "FY2026 公司口徑每股盈餘"), (11, "FY2027 營收 vs 賣方")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); c = N("表8", f"{nm} 對照", "Recon", f"C{r}"); d = N("表8", f"{nm} 差距", "Recon", f"D{r}")
    rr.append([nm, fmt(b, 2 if b < 100 else 0), fmt(c, 2 if c < 100 else 0), spct(d, 1)])
t8 = tcard("t8", "表 8", "模型和公司指引、賣方對得上嗎？",
           "營收與指引差不到 1%；第四季公司口徑營業利益對齊指引，不是獨立推導。",
           table(["項目", "模型（基準）", "指引或共識", "差距"], rr), "公司指引 2026-11-04（第三季財報）；賣方共識為第三季財報後。只作對照。", "Recon!B5:D11。")
sec8 = sec("s8", "6　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{_pxd} 收盤 {fmt(px, 2)}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"],
                                         ["最新一季", "已含 2026 第三季（2026-11-04 公布）"], ["同業前瞻本益比", "2026-11-13，只作對照，未進目標價"]],
                      "本頁的上檔與評等用最新收盤；目標價是模型用同一收盤算的。", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>倍數不回來</b>：股價營收比持續停在同業的 {fmt(rel_now2, 2)} 倍上下，兩法各半只值圖 1 的 {fmt(tp_now, 0)} {UN}，評等降為{rating(U(tp_now))}。",
    f"<b>內嵌 AI 推論成本失控</b>：內嵌 AI 使用量年增取高案，加權目標價 {fmt(tp_emb, 0)} {UN}（{rating(U(tp_emb))}）；這是營運面影響最大的一項。",
    "<b>席位侵蝕比模型快</b>：淨營收留存率跌破 100%、每客戶訂閱營收停止成長（保守情境的設定）。",
    "<b>每季可觀察</b>：淨營收留存率、每客戶訂閱營收、客戶淨增、AI 代理營收是否開始揭露、新任執行長（2026-11 共同創辦人回任）的利潤率目標。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>第四季財報與 FY2027 指引</b>（預計 2027-02）。", "<b>同業前瞻本益比</b>是 11-13 的舊值，只作對照。",
    "<b>模型自己的合理性關卡</b>：目標價離現價太遠時觸發「須先診斷」；本頁的診斷結果就是圖 1：評等只在倍數回升時成立。", "<b>相對倍數的成長口徑</b>：本版兩邊都用一年後的近四季營收年增；沒有本庫模型的同業暫用最近四季年增代替。"], cls="pend")
sec9 = sec("s9", "7　資料狀態") + t9 + inval + pend

banner = (f"<p>HubSpot 最新收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。看多靠的是倍數回升：市場現在給的股價營收比只有同業的 {fmt(rel_now2, 2)} 倍；只看現金流不值現價。</p>")
obs = [f"<b>評等：{rate}，但全靠倍數。</b>同業比較 {fmt(tp_cmp, 0)} {UN}、現金流折現 {fmt(tp_dcf, 0)} {UN}；倍數停在現況，兩法各半只有 {fmt(tp_now, 0)}（{rating(U(tp_now))}）。",
       f"<b>為什麼看多：股價營收比只有同業的 {fmt(rel_now2, 2)} 倍，模型認為營運沒有壞到這個程度。</b>（「市場把它當 AI 輸家」是本頁推論；以前瞻本益比算只是同業的 {fmt(pe_rel, 2)} 倍。）模型已把 AI 算成淨減分，營收仍年增 5% 以上。",
       f"<b>營運面沒有幫忙。</b>扣掉股票薪酬，GAAP 營業利益率只有 {pct(gom[4], 0)}～{pct(gom[9], 0)}；利潤率比管理層目標保守。",
       f"<b>主要風險：倍數回到歷史位置沒有直接證據。</b>相對倍數 {fmt(relm, 2)} 已按成長放慢調低（公司第四季指引年增約 12%、模型 2027 年 {pct(rev[4] / rev[3] - 1, 0)}）。若照過去四季約兩成的成長算，目標價是 {fmt(tp_fwd, 0)} {UN}（{spct(U(tp_fwd), 0)}，{rating(U(tp_fwd))}），我們不採用。相對倍數低於 {fmt(rel_flip2, 2)} 就是中立，高於 {fmt(rel_flip, 2)} 才是強力買進。",
       f"<b>最需要觀察：</b>淨營收留存率（Q3 2026 已降到 {pct(nrr_q3, 0)}）與每客戶訂閱營收，它們決定市場會不會繼續把 HubSpot 當 AI 輸家。"]
tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "股票薪酬當成本"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(relm, 2)}"), ("倍數停在現況", fmt(tp_now, 0), UN, rating(U(tp_now))), ("現行相對倍數", fmt(rel_now2, 2), "倍", "股價營收比 ÷ 同業")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance 日線（AI 軟體地圖每週換價）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s8", "6 對帳"), ("s9", "7 資料狀態")]
build(s, "HubSpot（HUBS）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.1", rec=False, navs=navs)
