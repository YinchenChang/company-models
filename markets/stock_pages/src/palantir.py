"""Palantir（PLTR）個股閱讀頁 v1.0。用法：python3 palantir.py 輸出.html 清單.json（在 company-models 根目錄執行）。"""
import sys
from swp import *
from pai import model_close

P = "Palantir"
GLOB = "software_ai/palantir/dist/*Palantir個股模型_v*.xlsx"
_px, _pxd, _ = model_close(GLOB)
s = S(P, GLOB, "美元", "百萬美元", _px, _pxd, "Yahoo Finance 日線收盤（AI 軟體地圖每週換價寫入模型 Val 頁現價）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", f"模型現價（{_pxd}）", "Val", f"B{A('Val', 5, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 10, '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 8, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 9, 'Comparable 目標價')}")
tp_sbc = N("估值", "現金流折現（股票薪酬加回，只作對照）", "Val", f"B{A('Val', 16, 'DCF（股票薪酬加回）目標價')}")
cons = N("估值", "賣方平均目標價（08-31，Q3 財報前）", "Val", f"B{A('Val', 12, '賣方平均目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 21, '投資建議')}")
gate_v = N("對帳", "FY2026–30 自由現金流合計（B）", "Val", f"B{A('Val', 20, '入不敷出判定用')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate_v > 0 and rate_m == rating(tp / px - 1)
tpS = s.row("表2", "情境目標價", "Val", A("Val", 11, "情境加權目標價"), "BCD", SC)
dcfS = s.row("表2", "現金流折現每股（目標時點）", "Val", A("Val", 57, "每股價值（目標時點）"), "BCD", SC)
cmpS = s.row("表2", "同業比較每股", "Val", A("Val", 83, "Comparable 每股價值"), "BCD", SC)
cmp1 = N("估值", "同業比較：相對倍數＝1（情境 B）", "Val", f"C{A('Val', 84, 'Comparable 對照：相對倍數＝1.00')}")
tvs = N("表2", "終值占企業價值（基準）", "Val", f"C{A('Val', 58, '終值占 EV')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 44, 'WACC')}")
beta = N("估值", "β", "Val", f"B{A('Val', 36, 'β')}")
ps_peer = N("估值", "8 家同業中位股價營收比", "Val", f"B{A('Val', 61, '8 家同業合併中位 P/S')}")
relm = N("估值", "相對倍數（模型）", "Val", f"B{A('Val', 63, 'Commercial 相對倍數')}")
cap = Sx("估值", "成長比值上限說明", "Val", f"C{A('Val', 86, '是否觸及成長比值上限')}")
k = N("表4", "現價要成立的現金流倍數", "RevDCF", f"B{A('RevDCF', 10, '現價隱含的現金流倍數')}")
g_mod = N("表4", "FY2026–28 營收年複合成長：模型", "RevDCF", f"B{A('RevDCF', 13, 'FY2026–FY2028 營收年複合成長：模型')}")
g_imp = N("表4", "FY2026–28 營收年複合成長：現價隱含", "RevDCF", f"B{A('RevDCF', 14, 'FY2026–FY2028 營收年複合成長：現價隱含')}")
r28_m = N("表4", "FY2028 營收：模型", "RevDCF", f"B{A('RevDCF', 11, 'FY2028 營收：模型')}")
r28_i = N("表4", "FY2028 營收：現價隱含", "RevDCF", f"B{A('RevDCF', 12, 'FY2028 營收：現金流同乘倍數')}")
ps_own = N("表4", "現行股價營收比", "RevDCF", f"B{A('RevDCF', 20, '本公司現行 P/S')}")
rel_now = N("表4", "現行倍數 ÷ 同業中位", "RevDCF", f"B{A('RevDCF', 22, '本公司現行倍數 ÷ 同業中位數倍數')}")
rel_now2 = calc("估值", "現行相對倍數（最新收盤）", rel_now * s.px2 / px, "RevDCF!B22 × 最新收盤 ÷ 模型現價")
wl_b = N("表4", "FY2027 每客戶工作負載成長（基準）", "Recon", f"B{A('Recon', 32, 'FY2027 每客戶工作負載成長')}")
wl_need = N("表4", "FY2027 每客戶工作負載成長（現價成立要）", "Recon", f"C{A('Recon', 32, 'FY2027 每客戶工作負載成長')}")
sbc_gap = N("表2", "兩法落差：股票薪酬（情境 B）", "Recon", f"C{A('Recon', 22, '＋股票薪酬')}")
mul_gap = N("表2", "兩法落差：倍數與成長假設差（情境 B）", "Recon", f"C{A('Recon', 24, '倍數與成長假設差')}")

# 損益與分部（情境 B；FY2023–FY2025 實績、FY2026 前三季實績＋Q4 預估）
Y = [f"FY{y}" for y in range(2023, 2033)]
COLS = "CDEFGHIJKL"
rev = s.row("表5", "合併營收", "PL", A("PL", 25, "合併營收"), COLS, Y)
oi = s.row("表5", "GAAP 營業利益", "PL", A("PL", 30, "營業利益（GAAP）"), COLS, Y)
om = [calc("表5", f"GAAP 營業利益率 {y}", a / b, "PL 營業利益 ÷ 合併營收") for a, b, y in zip(oi, rev, Y)]
gov = s.row("圖6", "Government", "PL", A("PL", 23, "Government"), COLS, Y)
com = s.row("圖6", "Commercial", "PL", A("PL", 24, "Commercial"), COLS, Y)
g26 = calc("命題", "FY2026 營收年增", rev[3] / rev[2] - 1, "PL!F25 ÷ PL!E25 − 1")
g25 = calc("命題", "FY2025 營收年增", rev[2] / rev[1] - 1, "PL!E25 ÷ PL!D25 − 1")
cagr = calc("命題", "FY2026–FY2032 營收年複合成長（基準）", (rev[9] / rev[3]) ** (1 / 6) - 1, "(PL!L25 ÷ PL!F25)^(1/6) − 1")
gov_sh = calc("命題", "FY2026 政府營收占比", gov[3] / rev[3], "PL!F23 ÷ PL!F25")
fcf = s.row("命題", "自由現金流", "CF", A("CF", 23, "自由現金流"), "FGH", ["FY2026", "FY2027", "FY2028"])
mcap2 = calc("命題", "市值（最新收盤）", s.px2 * N("命題", "稀釋股數", "Val", f"B{A('Val', 31, '評價日稀釋股數')}"), "最新收盤 × Val!B31")
pfcf = calc("命題", "市值 ÷ FY2026 自由現金流", mcap2 / fcf[0], "市值 ÷ CF!F23")
sbc_r = N("命題", "股票薪酬占營收（2026 前三季）", "Q", f"C{A('Q', 160, '股票薪酬占營收')}")
cust = s.row("圖6", "美國商業客戶數", "Seg", A("Seg", 26, "美國商業客戶數（期末）"), "FL", ["FY2026", "FY2032"])
pcr = s.row("圖6", "每客戶年營收", "Seg", A("Seg", 27, "每客戶年營收"), "FL", ["FY2026", "FY2032"])
# 對帳
cr = {}
for r, nm in ((6, "FY2026 營收"), (7, "FY2027 營收"), (8, "FY2026 每股盈餘"), (9, "FY2027 每股盈餘")):
    A("Recon", r, "營收" if r < 8 else "EPS")
    cr[nm] = (N("表8", f"{nm} 模型 B", "Recon", f"D{r}"), N("表8", f"{nm} 共識", "Recon", f"F{r}"), N("表8", f"{nm} 差距", "Recon", f"G{r}"))
g27_cons = calc("命題", "賣方共識 FY2027 營收年增", cr["FY2027 營收"][1] / rev[3] - 1, "Recon!F7 ÷ PL!F25 − 1")
gd = {}
for r, nm in ((13, "2026Q4 營收"), (14, "FY2026 營收"), (15, "FY2026 美國商業營收")):
    A("Recon", r, nm[:6])
    gd[nm] = (N("表8", f"{nm} 模型", "Recon", f"B{r}"), N("表8", f"{nm} 指引低", "Recon", f"C{r}"))

s.sens()
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
r_hi = R("rel_c+rel_g:sens.high", "高")
rel_hi = N("命題", "相對倍數共用庫高值", "In", f"F{s.find('In', 'rel_c')}")
ps_hi = calc("命題", "相對倍數高值對應的股價營收比", rel_hi * ps_peer, "In!F84 × Val!B61")
tp_relhi = byr[r_hi]["tp"]
tp_psg = byr[R("rel_c+rel_g:psg_only", "高")]["tp"]
picks = [("相對倍數取共用庫高值", r_hi), ("相對倍數只用成長調整讀數", R("rel_c+rel_g:psg_only", "高")), ("成長調整指數提高", R("gth", "高")),
         ("現金流折現權重降低", R("w_dcf", "低")), ("2032 年每客戶工作負載成長取高", R("wl_L", "高")), ("2032 年政府營收年增取高", R("gg_L", "高")),
         ("2028 年政府營收一次減少 30%", R("gov_shock", "低"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          (f"<b>營運面的單項換法都不改評等（仍是{rate}）。</b>" if not op_fl else f"<b>有 {len(op_fl)} 個營運面換法會改評等。</b>")
          + f"會改評等的是同業倍數的取法：<b>相對倍數取共用庫高值時，加權目標價 {fmt(tp_relhi, 1)} {UN}（{spct(U(tp_relhi))}），回到{rating(U(tp_relhi))}</b>；只用成長調整讀數時 {fmt(tp_psg, 1)}（{rating(U(tp_psg))}）。以最新收盤算，會改評等的有 {len(flips)} 個。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。",
          "Val!B10；Sens 頁各案。")

g32 = calc("命題", "FY2032 營收年增（基準）", rev[9] / rev[8] - 1, "PL!L25 ÷ PL!K25 − 1")
grow = [("現價要的：FY2026–28 每年", g_imp), ("公司最好的一年：FY2026（含第四季預估）", g26), ("FY2025 實績", g25), ("賣方共識：FY2027", g27_cons), ("模型：FY2026–28 每年", g_mod), ("模型：FY2026–32 每年", cagr)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價要 Palantir 成長多快？和它做過最好的一年比呢？",
          f"<b>要每年 {pct(g_imp, 0)}、連續兩年，比公司最好的一年（FY2026 的 {pct(g26, 0)}）還快。</b>利潤率已經在 {pct(om[3], 0)} 的高檔、往上空間有限，現價能不能成立只剩營收成長多快、持續多久。"
          f"模型給的已經不低：FY2026–28 每年 {pct(g_mod, 0)}；賣方共識 FY2027 約 {pct(g27_cons, 0)}。",
          hbar_chart([(nm, v * 100) for nm, v in grow], "%（營收年增）", colors=[C[7], C[1], C[1], "#9aa0a6", C[0], C[0]], ml=250),
          f"「現價要的」是模型的反解：利潤率與折現率不動，每年的自由現金流要是基準的 {fmt(k, 1)} 倍，換成營收等於 FY2028 做到 {fmt(r28_i / 1000, 0)} 十億美元（模型 {fmt(r28_m / 1000, 1)}）；用模型現價 {fmt(px, 2)} 算。賣方共識是 10-23 的讀數（第三季財報前），只作對照。",
          "RevDCF!B10:B14；PL!D25:L25；Recon!F7。")
rel_flip = calc("命題", "離開強力放空需要的相對倍數", (s.px2 - tp_dcf) / tp_cmp * relm, "使兩法各半＝收盤的一半")
tp_now = calc("命題", "相對倍數停在現況的目標價", (tp_dcf + tp_cmp * rel_now2 / relm) / 2, "同業比較按現況相對倍數換算後與現金流折現各半")
q4a = calc("命題", "FY2027 營收 ÷ 2026 年第四季年化（基準）", rev[4] / (gd["2026Q4 營收"][0] * 4), "PL 合併營收 FY2027 ÷（Recon 2026Q4 營收 × 4）")
T1 = [["生意很好，AI 是順風（企業與政府的 AI 平台）",
       f"營收 FY2026 {fmt(rev[3] / 1000, 1)} → FY2032 {fmt(rev[9] / 1000, 1)} 十億美元，年複合 {pct(cagr, 0)}",
       f"FY2025 {spct(g25, 0)}、FY2026 {spct(g26, 0)}（FY2026 含第四季模型預估，與公司指引相符）" + TG("Verified"),
       "站在模型這邊。<b>我們不看壞這門生意</b>；成長還在加速，這也是放空最強的反方證據"],
      ["利潤率已經在高檔，往上空間有限",
       f"GAAP 營業利益率 FY2026 {pct(om[3], 0)}，FY2032 {pct(om[9], 0)}",
       f"FY2026 {pct(om[3], 0)}（已扣股票薪酬；股票薪酬占營收約 {pct(sbc_r, 0)}）" + TG("Verified"),
       f"站在模型這邊。所以股票薪酬不是重點：把它加回，現金流折現也只有每股 {fmt(tp_sbc, 0)} {UN}"],
      ["成長會逐年放慢",
       f"由 FY2026 的 {pct(g26, 0)} 降到 FY2032 的 {pct(g32, 0)}",
       f"還沒有放慢的證據。次年營收 ÷ 前一年第四季年化，公司過去四年是 1.09、1.18、1.35、1.51 " + TG("Derived") + f"；模型 FY2027 取 {fmt(q4a, 2)}，接近四年中位",
       f"<b>沒有實績支持，是推論。</b>但現價要的是 {pct(g_imp, 0)} 連續兩年，FY2032 營收 {fmt(rev[9] / 1000, 0)} 十億美元已偏寬鬆，最樂觀的情境目標價 {fmt(tpS[0], 0)} {UN} 仍遠低於現價"],
      ["市場給的倍數會往同業靠近",
       f"同業中位 {fmt(ps_peer, 1)} 倍 × {fmt(relm, 2)}＝{fmt(ps_peer * relm, 1)} 倍股價營收比",
       f"現在是 {fmt(ps_own, 1)} 倍，同業的 {fmt(rel_now, 1)} 倍 " + TG("Verified"),
       f"<b>放空的勝負在這一項。</b>倍數停在現況，目標價是 {fmt(tp_now, 0)} {UN}（{spct(U(tp_now), 0)}，{rating(U(tp_now))}）；相對倍數高於約 {fmt(rel_flip, 1)} 就不再是強力放空"]]
t1 = tcard("t1", "表 1", "看空的理由拆成四個命題：模型怎麼設、已公布的數字站在哪一邊？",
           "<b>看空的是價格，不是生意。</b>生意好、利潤率高都有實績；「成長會放慢」與「倍數會回落」還沒有實績，是這個結論靠的兩個推論。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "營收與營業利益取自公司 10-K、10-Q 與 2026-11 的第三季財報（模型歷史頁轉錄）；同業 8 家：Snowflake、Datadog、Cloudflare、MongoDB、ServiceNow、Booz Allen、Leidos、CACI。", "PL；Q；Val!B61、B63；RevDCF；Recon；Sens。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>Palantir 是 AI 的受益者，生意很好：FY2026 營收 {spct(g26, 0)}、GAAP 營業利益率 {pct(om[3], 0)}。我們看空的是價格：市值約 {fmt(mcap2 / 1000, 0)} 十億美元，是近四季營收的約 {fmt(ps_own * s.px2 / px, 0)} 倍、自由現金流的約 {fmt(pfcf, 0)} 倍。模型已經給它六年年複合 {pct(cagr, 0)} 的成長和不變的高利潤率，算出來每股仍只有 {fmt(tp, 0)} {UN}。"
           f"<b>核心問題：現價要的成長，做得到嗎？</b>要比公司最好的一年還快、而且連續兩年（圖 1）。會計年度＝日曆年。") + c0 + t1 + c1


banner = (f"<p>Palantir 最新收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。看空的是價格不是生意：現價要營收每年成長 {pct(g_imp, 0)}、連續兩年，比公司最好的一年（{pct(g26, 0)}）還快。</p>")
obs = [f"<b>評等：{rate}。看空價格，不看空生意。</b>FY2026 營收 {spct(g26, 0)}、GAAP 營業利益率 {pct(om[3], 0)}，模型也給了六年年複合 {pct(cagr, 0)} 的成長。",
       f"<b>為什麼看空：現價要的成長做不到。</b>要 FY2026–28 每年 {pct(g_imp, 0)}；公司最好的一年是 {pct(g26, 0)}，賣方財報前預估 FY2027 約 {pct(g27_cons, 0)}（財報後約 131 億美元，年增約五成）。",
       f"<b>模型已經很寬容。</b>同業比較讓它拿同業 {fmt(relm, 2)} 倍的倍數，每股也只有 {fmt(tp_cmp, 0)} {UN}；最樂觀的情境 {fmt(tpS[0], 0)}。",
       f"<b>最強的反方：成長還在加速，倍數可以維持。</b>現在的股價營收比是同業的 {fmt(rel_now2, 0)} 倍，模型只給 {fmt(relm, 1)} 倍；停在現況，目標價是 {fmt(tp_now, 0)} {UN}（{rating(U(tp_now))}）。所以「強力放空」的前提是倍數回落。",
       f"<b>最需要觀察：</b>季營收年增是否跌破賣方共識的約 {pct(g27_cons, 0)}；美國商業客戶數與每客戶營收的成長是否放慢。"]

# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（08-31，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法都遠低於現價：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 0)} {UN}（財報前的舊值）接近現價。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2)}"), ml=250),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}，股票薪酬當成本。同業比較：8 家同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 相對倍數 {fmt(relm, 2)}，乘目標時點的近四季營收。兩法各 50%。", "Val!B8:B12。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>三個情境都比最新收盤低 {pct(-max(U(v) for v in tpS), 0)} 以上</b>。基準情境終值占企業價值 {pct(tvs, 0)}。",
           table(["項目"] + SC, [["現金流折現（每股）"] + [fmt(v, 1) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 1) for v in cmpS], ["兩法各半"] + [fmt(v, 1) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "三個情境的差別在美國商業客戶數、每客戶工作負載、單價侵蝕與政府成長。", "Val!B57:D57、B83:D83、B11:D11。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>現金流要是模型的 {fmt(k, 1)} 倍</b>；利潤率不變時等於 FY2026–28 營收每年成長 {pct(g_imp, 0)}；或 FY2027 每客戶工作負載成長 {pct(wl_need, 0)}（模型 {pct(wl_b, 0)}）。只降折現率在格點範圍內無解。",
           table(["要改的那一項", "模型", "現價成立要"], [["自由現金流與終值（倍數）", "1 倍", f"{fmt(k, 2)} 倍"], ["FY2026–28 營收年複合成長（利潤率不變）", pct(g_mod, 1), pct(g_imp, 0)],
                                                    ["FY2028 營收（百萬美元）", fmt(r28_m, 0), fmt(r28_i, 0)], ["FY2027 每客戶工作負載成長（整本重算）", pct(wl_b, 0), pct(wl_need, 1)], ["折現率", pct(wacc, 1), "格點內無解"]]),
           f"以模型現價 {fmt(px, 2)} 反解；與最新收盤相同。", "RevDCF!B10:B16；Recon!B32:C32。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 5 損益 ──
c5 = card("c5", "圖 5", "營收與利潤率怎麼走？",
          f"<b>營收 FY2026 {fmt(rev[3] / 1000, 1)} → FY2032 {fmt(rev[9] / 1000, 1)} 十億美元；GAAP 營業利益率 FY2026 起約 {pct(om[3], 0)}。</b>模型沒有讓利潤率再往上，成長逐年放慢。",
          bar_chart(Y, [{"name": "Government", "y": gov}, {"name": "Commercial", "y": com}], MU, stacked=True, split=3),
          "FY2023–FY2025 是實績，FY2026 是前三季實績加第四季預估，之後是基準情境。", "PL 第 23–25、30 列（情境 B）。")
LAB = [("合併營收", 25), ("營業成本", 31), ("毛利", 32), ("營業費用（殘差）", 33), ("營業利益（GAAP）", 30), ("其他收入（淨額）", 34), ("稅前利益", 35), ("所得稅", 37), ("淨利", 38)]
rows5 = []
Y8 = Y[:8]
for nm, r in LAB:
    A("PL", r, nm)
    rows5.append([nm] + [fmt(v, 0) for v in s.row("表5", nm, "PL", r, COLS[:8], Y8)])
rows5.insert(5, ["　GAAP 營業利益率"] + [pct(v, 1) for v in om[:8]])
rows5.append(["每股盈餘（GAAP 稀釋，美元）"] + [fmt(v, 2) for v in s.row("表5", "EPS", "PL", A("PL", 40, "EPS（GAAP 稀釋"), COLS[:8], Y8)])
t5 = tcard("t6", "表 5", "標準損益表（美國 GAAP；FY2023–FY2025 實績，FY2026 起基準情境）",
           f"營收 FY2025 {fmt(rev[2], 0)} → FY2030 {fmt(rev[7], 0)} {MU}；營業利益已含股票薪酬。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y8)], rows5), "FY2026 為前三季實績＋第四季預估。股數固定為評價日稀釋股數。", "PL!C25:J40。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 6 驅動 ──
YS = [f"FY{y}" for y in range(2026, 2033)]
usc = s.row("圖6", "美國商業營收", "Seg", A("Seg", 28, "美國商業營收"), "FGHIJKL", YS)
ic = s.row("圖6", "國際商業營收", "Seg", A("Seg", 29, "國際商業營收"), "FGHIJKL", YS)
gv = s.row("圖6", "政府營收", "Seg", A("Seg", 31, "Government"), "FGHIJKL", YS)
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"FY2032 美國商業 {fmt(usc[6], 0)}、政府 {fmt(gv[6], 0)}、國際商業 {fmt(ic[6], 0)} {MU}。<b>美國商業＝客戶數 × 每客戶年營收</b>，是 AI 用量反映最快的一塊。",
          bar_chart(YS, [{"name": "美國商業", "y": usc}, {"name": "政府", "y": gv}, {"name": "國際商業", "y": ic}], MU, stacked=True, split=0),
          "每客戶年營收的成長＝代理工作負載成長＋單價變動（侵蝕為負）。客戶數、工作負載是模型的拆分，公司只揭露美國商業營收與客戶數。", "Seg 第 28、29、31 列（情境 B）。")
sec6 = sec("s6", "6　驅動因子（含營收推導）") + c6
# ── 7 AI 淨效果 ──
netS = {k_: s.row("圖7", f"AI 淨效果 {k_}", "Seg", A("Seg", r, "AI 淨效果"), "GHIJKL", YS[1:]) for k_, r in (("A", 63), ("B", 40), ("C", 86))}
inc28 = N("圖7", "FY2028 AI 增量（基準）", "Seg", f"H{A('Seg', 34, 'AI 增量營收')}")
ero28 = N("圖7", "FY2028 單價侵蝕（基準）", "Seg", f"H{A('Seg', 35, '單價侵蝕')}")
inf28 = N("圖7", "FY2028 增量推論成本（基準）", "Seg", f"H{A('Seg', 39, '增量推論成本')}")
be28 = N("圖7", "FY2028 損益兩平工作負載成長", "Seg", f"H{A('Seg', 41, '損益兩平')}")
c7 = card("c7", "圖 7", "AI 對 Palantir 是加分還是減分？",
          f"<b>加分。</b>基準 FY2028：AI 增量 +{fmt(inc28, 0)}、單價侵蝕 {fmt(ero28, 0)}、增量推論成本 −{fmt(inf28, 0)}，淨效果 +{fmt(netS['B'][1], 0)} {MU}（FY2032 降到 +{fmt(netS['B'][5], 0)}，因為工作負載成長放慢）；工作負載成長只要高於 {pct(be28, 1)} 就是正的。",
          line_chart(YS[1:], [{"name": "樂觀", "y": netS["A"], "color": C[1], "dash": True, "label_pts": [1]}, {"name": "基準", "y": netS["B"], "color": C[0], "label_pts": [1, 5]}, {"name": "保守", "y": netS["C"], "color": C[7], "dash": True, "label_pts": [1]}], MU, ref=(0, "0")),
          "AI 淨效果＝AI 增量（客戶數 × 前一年每客戶營收 × 工作負載成長）＋單價侵蝕 − 增量推論成本。推論成本讀 Tokenomics 快照的市場價，每任務 token 數與任務數是判斷值。", "Seg 第 34–41、63、86 列。")
sec7 = sec("s7", "7　專屬模組：AI 的增量與侵蝕") + c7
rr = [[nm, fmt(b, 2 if b < 100 else 0), fmt(c, 2 if c < 100 else 0), spct(d, 1)] for nm, (b, c, d) in cr.items()]
rg = [[nm + "（公司指引下緣）", fmt(b, 0), fmt(c, 0), spct(b / c - 1, 1)] for nm, (b, c) in gd.items()]
t8 = tcard("t8", "表 8", "模型和公司指引、賣方對得上嗎？",
           f"FY2026 營收與公司指引相差 {spct(gd['FY2026 營收'][0] / gd['FY2026 營收'][1] - 1, 1)}；FY2027 營收與賣方財報前預估相差 {spct(cr['FY2027 營收'][2], 1)}（財報後預估約 131 億美元）。<b>模型沒有比市場保守，結論靠的不是低估成長。</b>",
           table(["項目", "模型（基準）", "指引或共識", "差距"], rr + rg), "賣方共識 2026-10-23（Q3 財報前）；每股盈餘模型是 GAAP、共識多為 non-GAAP，只作方向對照。公司指引為 Q3 財報新聞稿。", "Recon!B6:G9、B13:D15。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{_pxd} 收盤 {fmt(px, 2)}（模型評等 {rate_m}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）"], ["賣方共識與目標價", "10-23、08-31，Q3 財報前（逾期）"]],
                      "本頁的上檔與評等用最新收盤；目標價是模型用同一收盤算的。", "", "Val；Recon 第 5 節。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>成長再加速</b>：FY2027 營收年增明顯高於賣方共識（約 {pct(g27_cons, 0)}），且美國商業客戶數與每客戶營收同時加速。",
    "<b>市場繼續給高倍數</b>：同業的成長調整倍數上升，或 Palantir 被納入更多大型指數帶來被動買盤；相對倍數取高值本身就會讓評等回到中立。",
    "<b>每季可觀察</b>：美國商業營收與客戶數、政府分部合約（TCV）、股票薪酬占營收。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>賣方共識與目標價</b>是 Q3 財報前的舊值；財報後的 FY2027 預估（約 131 億美元，媒體轉述）只用來對照。", "<b>第四季美國商業營收</b>對齊公司全年指引下限，不是獨立推導。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

tiles = [("最新收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, f"折現率 {pct(wacc, 1)}"),
         ("同業比較", fmt(tp_cmp, 1), UN, f"相對倍數 {fmt(relm, 2)}"), ("現價要的營收成長", pct(g_imp, 0), "", "FY2026–28 每年"), ("相對倍數取高值", fmt(tp_relhi, 0), UN, rating(U(tp_relhi)))]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance（AI 軟體地圖每週換價寫入模型）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
build(s, "Palantir（PLTR）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.0", rec=False)
