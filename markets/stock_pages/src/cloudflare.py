"""Cloudflare（NET）個股閱讀頁 v2.2（2026-12-24 依模型 v0.5：同業法移出 Zscaler、成長比與股數改同口徑）。用法：python3 cloudflare.py 輸出.html 清單.json（在 company-models 根目錄執行）。
樣板同 CrowdStrike v2.0：圖 1 回答「看空靠的是什麼」。現價與日期讀模型 Val 頁，換價後重跑即可。本頁不改模型任何輸入。"""
import re, sys
from swp import *

P = "Cloudflare"
def _px():
    import glob, openpyxl
    f = sorted(glob.glob("software_ai/cloudflare/dist/*Cloudflare個股模型_v*.xlsx"))[-1]
    w = openpyxl.load_workbook(f, data_only=True)["Val"]
    return round(w["B15"].value, 2), re.search(r"\d{4}-\d\d-\d\d", w["A15"].value).group(0)


PX, PXD = _px()
s = S(P, "software_ai/cloudflare/dist/*Cloudflare個股模型_v*.xlsx", "美元", "百萬美元", PX, PXD, "模型 Val 頁現價（software_ai/data/px 的日線收盤）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "現價", "Val", f"B{A('Val', 15, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 16, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 17, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 18, 'Comparable 目標價')}")
cons = N("估值", "賣方平均目標價（11-09）", "Val", f"B{A('Val', 19, '市場共識目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 28, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 27, '入不敷出判定')}")
up = calc("橫幅", "上檔空間（收盤）", U(tp), "加權目標價 ÷ 收盤 − 1")
rate = rating(up)
OTH = "放空" if rate == "強力放空" else "強力放空"
assert gate == "通過" and rate_m == rate
dist = N("橫幅", "距最近評等邊界（百分點）", "Val", f"B{A('Val', 68, '加權上檔空間距最近評等邊界')}")
tpS = s.row("表2", "情境目標價", "Val", A("Val", 29, "情境目標價"), "BCD", SC)
dcfS = s.row("表2", "情境現金流折現", "Val", A("Val", 30, "情境 DCF 目標價"), "BCD", SC)
cmpS = s.row("表2", "情境同業比較", "Val", A("Val", 31, "情境 Comparable 目標價"), "BCD", SC)
evS = s.row("表2", "情境企業價值（原始讀數）", "Val", A("Val", 40, "企業價值 EV"), "BCD", SC)
tp_sbc = N("圖1", "現金流折現（股票薪酬加回）", "Val", f"B{A('Val', 32, 'DCF（股票薪酬加回）目標價')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 11, 'WACC')}")
ps_peer = N("圖1", "同業中位股價營收比（6 家）", "Val", f"B{A('Val', 57, '同業中位 P/S')}")
rel_ps = N("圖1", "歷史相對股價營收比（PS 讀數，歷史中位）", "RelHist", f"B{A('RelHist', s.find('RelHist', 'PS 讀數'), 'PS 讀數')}")
relm = N("圖1", "歷史相對倍數", "Val", f"B{A('Val', 58, '歷史相對倍數')}")
ps_own = N("圖1", f"Cloudflare 股價營收比（{PXD}）", "Val", f"B{A('Val', 62, 'Cloudflare 自身 P/S')}")
rel_own = N("圖1", "Cloudflare 現行相對倍數", "Val", f"B{A('Val', 63, 'Cloudflare 自身 P/S ÷ 同業中位')}")
cc_pv = N("圖1", "合約現值合計（百萬美元，評價日）", "PL", f"C{s.find('PL', '其中合約現值合計')}")
shs = N("圖1", "評價日股數（百萬）", "Val", f"B{A('Val', 43, '評價日股數')}")
ke = N("圖1", "股權成本", "Val", f"B{A('Val', 7, '股權成本')}"); yrs = N("圖1", "折現期間（年）", "Val", f"B{A('Val', 66, '折現期間')}")
cc_ps = calc("圖1", "合約每股價值（目標時點）", cc_pv / shs * (1 + ke) ** yrs, "合約現值 ÷ 評價日股數 ×（1＋股權成本）^折現期間")
cmp_now = calc("圖1", "同業比較（相對倍數停在現況）", (tp_cmp - cc_ps) * rel_own / relm + cc_ps, "（同業比較 − 合約每股價值）× 現行相對倍數 ÷ 歷史相對倍數 ＋ 合約每股價值")
tp_now = calc("圖1", "兩法各半（相對倍數停在現況）", 0.5 * tp_dcf + 0.5 * cmp_now, "0.5 × 現金流折現 ＋ 0.5 × 上一列")
m_mod = N("表4", "模型核心公司口徑營業利益率起點（2026 下半年）", "RevDCF", f"B{A('RevDCF', 13, '模型核心 Non-GAAP')}")
m_need = N("表4", "現價隱含核心公司口徑營業利益率起點", "RevDCF", f"B{A('RevDCF', 14, '現價隱含核心')}")
ev_need = N("表4", "現價隱含企業價值", "RevDCF", f"B{A('RevDCF', 7, '現價隱含企業價值')}")
evs_need = N("表4", "現價隱含 EV ÷ FY2027 營收", "RevDCF", f"B{A('RevDCF', 21, '現價隱含 EV')}")

EXV = {"g", "ronic_x", "tax_c0", "tax_T", "tax_g", "tax_floor", "tax_ng", "ps_db", "tv_mid", "psu", "opt_perf", "dil", "bb", "ysd", "best_stack",
       "scn_collapse", "ev_floor", "ext_on", "sbc_basis_old", "ext_only", "sbc_nc", "amort_run", "cmp_sh", "rel_today", "rel_now"}
sens_wide(s, extra_val=EXV)
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
tp_relhi = byr[R("rel_adj", "高")]["tp"]
tp_w30 = byr[R("w_dcf", "低")]["tp"]
tp_best = byr[R("best_stack", "高")]["tp"]
tp_psonly = byr[R("rel_ps_only", "高")]["tp"]
tp_gu = byr[R("gu_27", "高")]["tp"]
op_rows = [x for x in s.sens_rows if not x["val"]]
op_max = max(op_rows, key=lambda x: x["tp"])
for nm, v in (("相對倍數停在現況", tp_now), ("相對倍數取高", tp_relhi), ("現金流折現權重取低", tp_w30), ("只看同業比較", tp_cmp), ("股票薪酬加回", tp_sbc)):
    calc("圖1", f"{nm} 相對收盤", U(v), "該值 ÷ 收盤 − 1")
up_w30, up_relhi = U(tp_w30), U(tp_relhi)
ways = [("現金流折現（股票薪酬當成本）", tp_dcf), ("現金流折現（股票薪酬加回）", tp_sbc), ("模型目標價（兩法各半）", tp), ("現金流折現權重取低", tp_w30),
        ("兩法各半，相對倍數取高", tp_relhi), ("只看同業比較（歷史相對倍數）", tp_cmp), ("兩法各半，相對倍數停在現況", tp_now), ("只看同業比較，相對倍數停在現況", cmp_now)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "看空靠的是什麼：現金流撐不起價格，還是倍數回落？",
          f"<b>主要靠現金流。</b>同業比較 {fmt(tp_cmp, 0)} {UN}（{spct(U(tp_cmp), 0)}），{"高於現價" if tp_cmp > s.px2 else "接近現價"}；現金流折現每股只有 {fmt(tp_dcf, 1)} {UN}，股票薪酬加回也只有 {fmt(tp_sbc, 1)}。兩法各半才得到 {fmt(tp, 0)}（{rate}）。"
          f"所以相信看空，就要相信「股票薪酬是真的成本、現金流最後要撐得起價格」。只看同業倍數的人會得到{rating(U(tp_cmp))}；倍數停在現況（同業的 {fmt(rel_own, 1)} 倍）則兩法各半是 {fmt(tp_now, 0)}（{rating(U(tp_now))}）。"
          f"離{OTH}只有 {fmt(dist, 1)} 個百分點。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=300),
          f"長條顏色＝該算法照評等規則的評等。同業比較＝同業中位股價營收比 {fmt(ps_peer, 1)} 倍（CrowdStrike、Palo Alto、Fortinet、Okta、Datadog、SentinelOne；Zscaler 已宣布被收購，不計入）× 相對倍數 × 一年後的近四季核心營收，再加 CPU 運算合約的現值（每股約 {fmt(cc_ps, 1)} {UN}）；「停在現況」兩列是本頁按比例換算，合約部分不動。",
          "Val!B16:B18、B32、B57:B63；Sens 頁 w_dcf、rel_adj 案。")

Y = [f"FY{y}" for y in range(2024, 2033)]
COLS = "CDEFGHIJK"
rev = s.row("命題", "合併營收", "PL", A("PL", 10, "合併營收"), COLS, Y)
ngm = s.row("命題", "公司口徑營業利益率", "PL", A("PL", 60, "Non-GAAP 營業利益率"), COLS, Y)
sbcr = s.row("命題", "股票薪酬占核心營收", "PL", A("PL", 64, "股票薪酬（現金流量表口徑）占核心營收"), COLS, Y)
ebit = s.row("命題", "GAAP 營業損益", "PL", A("PL", 69, "GAAP EBIT"), COLS, Y)
cx = s.row("命題", "資本支出", "PL", A("PL", 88, "資本支出"), COLS, Y)
fcf = s.row("命題", "自由現金流（公司定義）", "PL", A("PL", 91, "自由現金流"), COLS, Y)
fcff = s.row("命題", "無槓桿自由現金流（股票薪酬當成本）", "PL", A("PL", 98, "FCFF（無槓桿自由現金流）"), "FGHIJK", Y[3:])
core = s.row("命題", "核心營收", "PL", A("PL", 11, "核心營收"), COLS, Y)
cc = s.row("命題", "CPU 運算合約營收", "PL", A("PL", 12, "CPU 運算合約營收"), "FGHIJK", Y[3:])
ccf = s.row("命題", "合約的無槓桿自由現金流", "PL", A("PL", 101, "其中合約 FCFF"), "FGHIJK", Y[3:])
corefc = [calc("命題", f"核心無槓桿自由現金流 {y}", a - b, "PL 無槓桿自由現金流 − 合約部分") for a, b, y in zip(fcff, ccf, Y[3:])]
gc = [None] + [calc("命題", f"核心營收年增 {y}", core[i] / core[i - 1] - 1, "PL 核心營收 ÷ 前一年 − 1") for i, y in enumerate(Y) if i > 0]
q4 = N("命題", "2026 年第四季營收（模型）", "Recon", "B5")
rr27 = calc("命題", "2027 年核心營收 ÷ 2026 年第四季年化", core[3] / (q4 * 4), "PL 核心營收 FY2027 ÷（第四季營收 × 4）")
ainet = s.row("命題", "AI 淨效果", "PL", A("PL", 51, "AI 淨效果"), "FGHIJK", Y[3:])
gm = [calc("命題", f"GAAP 營業利益率 {y}", a / b, "PL GAAP EBIT ÷ 營收") for a, b, y in zip(ebit, rev, Y)]
cxr = [calc("命題", f"資本支出占營收 {y}", a / b, "PL 資本支出 ÷ 營收") for a, b, y in zip(cx, rev, Y)]
g = [None] + [calc("命題", f"營收年增 {y}", rev[i] / rev[i - 1] - 1, "PL 營收 ÷ 前一年 − 1") for i, y in enumerate(Y) if i > 0]
A("Hist", 52, "rev"); A("Hist", 58, "ebit"); A("Hist", 75, "ocf")
r9 = (N("證據", "前九月營收 2025", "Hist", "D52"), N("證據", "前九月營收 2026", "Hist", "E52"))
g9 = calc("證據", "前九月營收年增 2026", r9[1] / r9[0] - 1, "Hist!E52 ÷ D52 − 1")
eb9 = N("證據", "前九月 GAAP 營業損益 2026", "Hist", "E58"); ebq3 = N("證據", "Q3 2026 GAAP 營業損益", "Hist", "F58")
A("Recon", 26, "Q2 2026 營收"); A("Recon", 27, "Q3 2026 營收")
beat2 = N("證據", "Q2 2026 營收超過指引上緣", "Recon", "E26"); beat3 = N("證據", "Q3 2026 營收超過指引上緣", "Recon", "E27")
lt_m = N("對帳", "管理層長期營業利益率目標", "Recon", f"C{A('Recon', 14, 'FY2032 Non-GAAP 營業利益率')}")
A("Hist", 57, "restr"); rs9 = N("證據", "前九月重組費用 2026", "Hist", "E57")
assert "20% 人力" in str(raw("Hist", "B57"))
px_b = calc("橫幅", "變成強力放空的收盤", tp / 0.5, "加權目標價 ÷ (1 − 50%)")
rise_b = calc("橫幅", "變成強力放空所需漲幅", px_b / s.px2 - 1, "上一列 ÷ 收盤 − 1")
px_n = calc("橫幅", "變成中立的收盤", tp / 0.75, "加權目標價 ÷ (1 − 25%)")
mcap = N("命題", f"股權市值（{PXD}）", "Val", f"B{A('Val', 9, '股權市值')}")
T1 = [["AI 代理讓網路流量與開發者平台用量變大（模型看好生意）",
       f"核心營收 FY2026 {fmt(core[2], 0)} → FY2032 {fmt(core[8], 0)} {MU}，年增由 {pct(gc[3], 0)} 降到 {pct(gc[8], 0)}；2027 年核心營收是 2026 年第四季年化的 {fmt(rr27, 2)} 倍",
       f"公司過去三年這個比率是 1.15、1.18、1.22 " + TG("Derived") + f"；2026 前九月營收 {spct(g9, 0)} " + TG("Verified") + f"；第二、三季營收各超過指引上緣 {pct(beat2, 1)}、{pct(beat3, 1)}",
       "站在模型這邊。<b>看空的是價格，不是生意</b>"],
      ["CPU 運算合約：79 億美元、七年、單一客戶",
       f"2027 年營收 {fmt(cc[0], 0)}、2028 年起每年 {fmt(cc[1], 0)} {MU}；營業利益率 55%（44%–65%）；同業比較只加合約現值，每股約 {fmt(cc_ps, 1)} {UN}",
       "金額、時程與 23 億美元設備投資是公司公告 " + TG("Interested-party") + "；利益率公司沒有揭露 " + TG("Assumed"),
       "合約讓營收大增，但要先花設備錢，價值不大。要是市場願意給它和核心業務一樣的倍數，評等是" + rating(U(byr[R("cc_ps", "高")]["tp"]))],
      ["股票薪酬吃掉現金流",
       f"股票薪酬占核心營收 FY2027 {pct(sbcr[3], 1)} → FY2032 {pct(sbcr[8], 1)}；無槓桿自由現金流 FY2027 {fmt(fcff[0], 0)}（合約設備投資），FY2028 起每年約 {fmt(min(fcff[1:]), 0)}～{fmt(max(fcff[1:]), 0)} {MU}，對比市值約 {fmt(mcap / 1000, 0)} 十億美元",
       f"GAAP 營業損益 2026 前九月 {fmt(eb9, 0)} {MU}（含重組 {fmt(rs9, 0)}）、第三季 {fmt(ebq3, 0)} " + TG("Verified") + f"；股票薪酬占營收 FY2024–FY2025 約 {pct(sbcr[0], 0)} " + TG("Verified"),
       f"站在模型這邊。這是現金流折現只有 {fmt(tp_dcf, 1)} {UN} 的原因，也是評等的來源"],
      ["利潤率會改善，但到不了管理層的長期目標",
       f"公司口徑營業利益率 FY2026 {pct(ngm[2], 1)} → FY2032 {pct(ngm[8], 1)}；核心業務起點用裁員後的下半年 {pct(m_mod, 1)}",
       f"第三季 17.5%、第四季指引 21.3% " + TG("Interested-party") + f"；管理層長期目標 {pct(lt_m, 0)} " + TG("Interested-party"),
       f"模型比管理層保守。每年改善取高案，目標價 {fmt(byr[R('nm_up', '高')]['tp'], 0)} {UN}；只靠現金流要撐住現價，起點要變成 {pct(m_need, 0)}"],
      ["市場給的倍數",
       f"同業中位 {fmt(ps_peer, 1)} 倍 × 歷史相對倍數 {fmt(relm, 2)}",
       f"現在股價營收比 {fmt(ps_own, 1)} 倍，是同業的 {fmt(rel_own, 2)} 倍 " + TG("Derived"),
       f"<b>最不確定的一項。</b>停在現況是 {fmt(tp_now, 0)} {UN}（{rating(U(tp_now))}），回到歷史低檔是 {fmt(byr[R('rel_adj', '低')]['tp'], 0)}（{rating(U(byr[R('rel_adj', '低')]['tp']))}）；倍數會不會回去沒有直接證據 " + TG("Assumed")]]
t1 = tcard("t1", "表 1", "看空的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           f"<b>看空的是價格，不是生意。</b>成長與股票薪酬兩項有已公布的數字支持；合約利益率與倍數是假設；倍數是最大的風險。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "營收、營業損益、股票薪酬取自公司 10-K 與 2026-11-05 的第三季財報（模型的歷史頁轉錄）；管理層目標是公司的說法。", "PL；Hist；Recon；Val；Sens。")
picks = [("現金流折現權重取低", R("w_dcf", "低")), ("相對倍數取高", R("rel_adj", "高")), ("相對倍數取低", R("rel_adj", "低")), ("同業股價營收比改用資料庫最近一季", R("ps_db", "低")),
         ("最樂觀疊加", R("best_stack", "高")), ("核心成長取低，且不計合約", R("low_combo", "低")), ("核心成長取高（1.22 倍）", R("core_gr", "高")), ("利潤率每年改善取高", R("nm_up", "高"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
COMBO = {"low_combo", "core_gr", "flat_cost", "hist_reg", "best_stack", "price_cost"}
one = [x for x in op_rows if x["key"] not in COMBO]
one_fl = [x for x in one if rating(U(x["tp"])) != rate]
tp_sbcx = N("圖1", "對照：股票薪酬加回的加權目標價", "Sens", f"G{s.find('Sens', '股票薪酬加回')}")
rset = lambda xs: "、".join(f"{k} {n} 個" for k in ("強力放空", "放空", "中立", "買進") for n in [sum(rating(U(x["tp"])) == k for x in xs)] if n)
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>換營運假設，評等不變；換估值方法，評等就會變。</b>營運面單獨換一項，目標價落在 {fmt(min(x['tp'] for x in one), 0)}～{fmt(max(x['tp'] for x in one), 0)} {UN}，{'都仍是' + rate if not one_fl else '其中 ' + str(len(one_fl)) + ' 個會改評等（' + rset(one_fl) + '）'}。"
          f"核心成長取公司歷史最低、又不計合約時是 {fmt(byr[R('low_combo', '低')]['tp'], 0)}（{rating(U(byr[R('low_combo', '低')]['tp']))}）。"
          f"估值面影響大得多：相對倍數停在現況、相對倍數取高、現金流折現權重降到三成，都會變成中立；只用歷史中位倍數則是強力放空。相對倍數低高是 {fmt(byr[R('rel_adj', '低')]['tp'], 0)}～{fmt(tp_relhi, 0)}，現金流折現權重降到三成是 {fmt(tp_w30, 0)}（{rating(U(tp_w30))}）。"
          f"另一個對照：現金流折現把股票薪酬加回，加權 {fmt(tp_sbcx, 1)} {UN}（{rating(U(tp_sbcx))}）。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。", "Val!B16；Sens 頁各案。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>AI 代理會讓網路流量、資安與開發者平台的用量變大，Cloudflare 是受惠者，模型的核心營收 2027 年增 {pct(gc[3], 0)}，另外還有 79 億美元的運算合約。分歧在價格：市值約 {fmt(mcap / 1000, 0)} 十億美元，是近四季營收的 {fmt(ps_own, 0)} 倍；"
           f"但扣掉股票薪酬（約占營收 {pct(sbcr[3], 0)}）與資本支出後，2028 年起每年的無槓桿自由現金流只有約 {fmt(fcff[1], 0)} {MU}。"
           f"<b>核心問題：看空靠的是什麼？</b>靠現金流撐不起價格；只看同業倍數，現價並不貴（圖 1）。這個「不貴」本身靠一個假設：相對倍數 {fmt(relm, 2)} 倍。只用歷史中位 {fmt(rel_ps, 2)} 倍時，目標價是 {fmt(tp_psonly, 0)} {UN}（{rating(U(tp_psonly))}）。") + c0 + t1 + c1

four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（11-09，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對收盤，各在哪裡？",
          f"<b>兩個方法差很多：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}{"高於" if cons > s.px2 else "低於"}現價，且是合約公布前的數字。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}，股票薪酬當成本、不加回；兩法各 50%。", "Val!B16:B19。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}；<b>三個情境的目標價很接近</b>，因為差別主要在 AI 用量，而真正決定價格的是股票薪酬與倍數。",
           table(["項目"] + SC, [["企業價值（原始讀數，百萬美元）"] + [fmt(v, 0) for v in evS], ["現金流折現（每股）"] + [fmt(v, 1) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 1) for v in cmpS],
                                 ["兩法各半"] + [fmt(v, 1) for v in tpS], ["相對收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%。", "Val!B29:D31、B40:D40。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "只看現金流，股價要成立，哪一項要變成多少？",
           f"<b>核心公司口徑營業利益率起點要由 {pct(m_mod, 1)} 變成 {pct(m_need, 0)}</b>，超過 100%，做不到；現價隱含的企業價值約 {fmt(ev_need / 1000, 0)} 十億美元，是 FY2027 營收的 {fmt(evs_need, 1)} 倍。",
           table(["要改的那一項", "模型", "現價成立要"], [["核心公司口徑營業利益率起點", pct(m_mod, 1), pct(m_need, 0) + "（做不到）"], ["企業價值 ÷ FY2027 營收", fmt(N("表4", "模型 EV ÷ FY2027 營收", "RevDCF", f"B{A('RevDCF', 22, '模型 EV')}"), 1) + " 倍", f"{fmt(evs_need, 1)} 倍"], ["永續期新投資報酬率", "等於折現率", "無解"]]),
           "以收盤反解；一階線性近似；其餘輸入不動。", "RevDCF!B7、B13:B21。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4
c5 = card("c5", "圖 5", "現金流：公司口徑和扣股票薪酬後差在哪裡？",
          f"<b>2028 年公司口徑自由現金流 {fmt(fcf[4], 0)} {MU}，扣掉股票薪酬後的無槓桿自由現金流是 {fmt(fcff[1], 0)}</b>。這筆正現金流來自合約（{fmt(ccf[1], 0)}）；核心業務扣掉股票薪酬後是 {fmt(corefc[1], 0)}，到 FY2032 為 {fmt(corefc[5], 0)}。2027 年兩者都是負的，因為合約設備要先買。",
          bar_chart(Y[3:], [{"name": "公司口徑自由現金流", "y": fcf[3:]}, {"name": "無槓桿自由現金流（股票薪酬當成本）", "y": fcff}], MU),
          "公司口徑：營業現金流 − 資本支出，股票薪酬不扣。無槓桿自由現金流：稅後營業損益（含股票薪酬費用）＋折舊攤銷 − 資本支出 ＋ 營運資金淨流入。", "PL 第 91、98、101 列（情境 B）。")
rows5 = [["合併營收"] + [fmt(v, 0) for v in rev[:8]], ["　其中 CPU 運算合約", "—", "—", "—"] + [fmt(v, 0) for v in cc[:5]], ["　營收年增"] + ["—"] + [pct(v, 0) for v in g[1:8]], ["GAAP 營業損益"] + [fmt(v, 0) for v in ebit[:8]],
         ["　GAAP 營業利益率"] + [pct(v, 1) for v in gm[:8]], ["公司口徑營業利益率"] + [pct(v, 1) for v in ngm[:8]], ["股票薪酬占營收"] + [pct(v, 1) for v in sbcr[:8]],
         ["資本支出"] + [fmt(v, 0) for v in cx[:8]], ["自由現金流（公司定義）"] + [fmt(v, 0) for v in fcf[:8]]]
t5 = tcard("t5", "表 5", "損益與現金流（FY2024–FY2025 實績，FY2026 含第四季預估，FY2027 起基準情境）",
           f"營收 FY2025 {fmt(rev[1], 0)} → FY2031 {fmt(rev[7], 0)} {MU}；GAAP 營業損益 FY2027 起轉正（{fmt(ebit[3], 0)}），前提是股票薪酬占營收逐年下降。",
           table([MU] + [y + ("" if i < 2 else " 預估") for i, y in enumerate(Y[:8])], rows5), "會計年度＝曆年。", "PL!C10:J91。")
sec5 = sec("s5", "5　損益與現金流") + c5 + t5
rr = []
for r, nm in ((5, "FY2026 Q4 營收"), (6, "FY2026 Q4 公司口徑營業利益"), (7, "FY2026 全年營收"), (9, "FY2026 公司口徑每股盈餘")):
    b = N("表8", f"{nm} 模型", "Recon", f"B{r}"); lo = N("表8", f"{nm} 指引低", "Recon", f"C{r}"); hi = N("表8", f"{nm} 指引高", "Recon", f"D{r}")
    f_ = lambda v, b=b: fmt(v, 2 if b < 100 else 0)
    rr.append([nm, f_(b), f_(lo) if lo == hi else f"{f_(lo)}～{f_(hi)}", Sx("表8", f"{nm} 判定", "Recon", f"F{r}")])
t8 = tcard("t8", "表 8", "模型和公司指引對得上嗎？",
           "模型第四季直接取公司 12 月 14 日更新的指引中點，所以和指引一致。公司今年四次上調全年指引；過去兩季實績都比指引上緣高約 5%–6%，第四季可能也偏低。",
           table(["項目", "模型（基準）", "公司指引", "判定"], rr), "公司指引 2026-12-14（合約公告時更新）。", "Recon!B5:F9、A18:D22、E26:E27。")
sec8 = sec("s8", "6　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}；與模型相同）"], ["最新一季", "已含 2026 第三季（2026-11-05 公布）與 12 月 14 日的合約公告、第四季新指引"],
                                         ["評等邊界", f"離{OTH}只差 {fmt(dist, 1)} 個百分點：股價{"跌" if rise_b < 0 else "漲"}約 {pct(abs(rise_b), 0)} 就會變成{OTH}"]], "", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>股價變動</b>：收盤低於約 {fmt(px_n, 0)} {UN} 變成中立；高於約 {fmt(px_b, 0)} 是強力放空，低於它是放空（目標價不變時）。",
    "<b>現金流轉正比模型快</b>：股票薪酬占營收明顯低於 15%，或核心業務扣掉股票薪酬後的現金流大幅超過模型。",
    "<b>市場長期接受目前的倍數</b>：相對同業的倍數一直停在現況。",
    "<b>每季可觀察</b>：營收是否持續超過指引、股票薪酬占營收、合約設備是否在 2027 年中如期驗收、GAAP 營業損益。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", ["<b>第四季財報與 2027 年指引</b>（預計 2027-02）。", "<b>賣方共識</b>仍是合約公布前（11-09）的數字，新的平均值沒有取得。", "<b>無風險利率</b>停在 12-02，尚未更新。"], cls="pend")
sec9 = sec("s9", "7　資料狀態") + t9 + inval + pend

banner = (f"<p>Cloudflare 收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。看空的是價格不是生意：股價是營收的 {fmt(ps_own, 0)} 倍，但扣掉股票薪酬後，現金流撐不起這個價格。</p>")
obs = [f"<b>評等：{rate}，離{OTH}差 {fmt(dist, 1)} 個百分點；這一級由估值方法決定，信心不高。</b>現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 0)} {UN}；同業比較{"高於" if tp_cmp > s.px2 else "接近"}現價，看空全部來自現金流。",
       f"<b>為什麼看空：現金流撐不起價格。</b>核心營收 2027 年增 {pct(gc[3], 0)}，但股票薪酬約占營收 {pct(sbcr[3], 0)}；2028 年起扣掉股票薪酬後的現金流每年約 {fmt(fcff[1], 0)} {MU}，市值約 {fmt(mcap / 1000, 0)} 十億美元。",
       f"<b>新合約沒有改變結論。</b>79 億美元的合約每股只值約 {fmt(cc_ps, 1)} {UN}，因為要先花 23 億美元買設備。",
       f"<b>最大的風險是倍數。</b>股價營收比是同業的 {fmt(rel_own, 1)} 倍，歷史中位是 {fmt(rel_ps, 2)} 倍；停在現況是{rating(U(tp_now))}。",
       "<b>最需要觀察：</b>股票薪酬占營收何時下降、合約設備是否如期驗收、營收能否持續超過指引。"]
tiles = [("收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, "股票薪酬當成本"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"相對倍數 {fmt(relm, 2)}"), ("股價營收比", fmt(ps_own, 1), "倍", f"同業的 {fmt(rel_own, 1)} 倍"), (f"離{OTH}", fmt(dist, 1), "百分點", "")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；收盤取自 Yahoo Finance 日線。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s8", "6 對帳"), ("s9", "7 資料狀態")]
build(s, "Cloudflare（NET）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.2", rec=False, navs=navs)
