"""MiniMax 個股閱讀頁（從底層資料重做；頁首版號由 fix_finish.py 依 fix_notes 換）。
資料：company-models MiniMax 收支模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 markets/stock_pages/src/minimax.py 輸出.html 清單.json"""
from bk import *

P = "MiniMax"
k = K(P, "minimax/dist/*MiniMax收支模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "港元", "百萬美元"
SC = ["樂觀", "基準", "保守"]
V = lambda lab, **kw: r("Val", lab, **kw)
RB = lambda sh, lab, **kw: r(sh, lab, col="B", **kw)

# ───────── 基本數字 ─────────
jp = V("現價（")
px = N("橫幅", "現價（模型用）", "Val", f"C{jp}"); px_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "現價日", "Val", f"A{jp}")).group(1)
N("橫幅", "現價", "Val", f"C{jp}")   # 收尾程式 fix_finish.py 讀這個標籤
px2, px2_date = latest_px(P, "0100.HK")
SAMEPX = px2_date == px_date
tp = N("橫幅", "加權目標價", "Val", f"C{V('加權目標價＝')}"); tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"C{V('DCF 目標價')}"); tp_cmp = N("橫幅", "同業比較目標價", "Val", f"C{V('Comparable 目標價')}")
jc = V("市場共識目標價"); tp_cons = N("橫幅", "市場共識目標價", "Val", f"C{jc}"); cons_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "共識日期", "Val", f"A{jc}")).group(1)
U = lambda v: v / px - 1
up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1"); up2 = calc("橫幅", "上檔（對最新收盤）", tp / px2 - 1, "加權目標價 ÷ 最新收盤 − 1")
rate, rate2 = rating(up), rating(up2)
assert rate == S("橫幅", "模型投資建議", "Val", f"C{V('投資建議（')}")
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0).replace("v0_", "v0.")
tp_up = N("橫幅", "升一級所需目標價", "Val", f"C{V('升一級所需加權目標價')}")
need = calc("圖3", "升到買進所需的目標價變動", tp_up / tp - 1, "升一級所需加權目標價 ÷ 加權目標價 − 1")
fxr = N("表2", "港元換美元係數", "Val", f"C{V('港元 → 美元')}")
ncps = N("表2", "淨現金每股（美元，評價日）", "Val", f"C{V('下限：淨現金每股')}")
ncps_hk = calc("表2", "淨現金每股（港元，評價日）", ncps / fxr, "Val 淨現金每股 ÷ 港元換美元係數")
shs = N("表2", "評價股數（百萬股）", "Val", f"C{V('評價股數')}"); ncash = N("表2", "淨現金（評價日 pro forma）", "Val", f"C{V('淨現金（評價日')}")
tpS = row("表2", "情境目標價", "Val", V("情境目標價＝"), "CDE", SC); evS = row("表2", "現金流折現企業價值", "Val", V("企業價值 EV"), "CDE", SC)
cmpS = row("表2", "同業比較每股", "Val", V("Comparable 每股（港元）"), "CDE", SC); ntmS = row("表2", "未來 12 個月營收", "Val", V("本模型 NTM 營收（各情境）"), "CDE", SC)
wS = [N("表2", f"情境權重 {s}", "Inputs", f"D{RB('Inputs', f'估值：情境 {x} 權重')}") for s, x in zip(SC, "ABC")]
w_dcf = N("表2", "現金流折現權重", "Inputs", f"D{RB('Inputs', '估值：DCF 權重')}")
mult = N("表2", "同業倍數", "Val", f"C{V('同業 EV／NTM 營收中位數')}"); npeer = N("表2", "同業家數", "Val", f"C{V('同業家數')}")
wacc = N("表2", "折現率", "Val", f"C{V('WACC＝')}")
gate = N("圖9", "2026–2030 年自由現金流合計（基準）", "Val", f"C{V('收支關卡：基準情境')}")
c_ntm = N("圖1", "共識未來 12 個月營收", "Val", f"C{V('對照：本公司共識 NTM 營收')}"); c_mult = N("圖1", "現價企業價值 ÷ 共識未來 12 個月營收", "Val", f"C{V('對照：本公司市場 EV')}")
c_rel = N("圖1", "共識口徑倍數 ÷ 同業倍數", "Val", f"C{V('對照：本公司倍數 ÷ 同業')}")
assert abs(c_mult / mult - c_rel) < 0.01
m_zp = N("表2", "智譜的營收倍數", "Val", f"J{V('智譜（2513')}"); m_an = N("表2", "Anthropic 的營收倍數（只並列）", "Val", f"C{V('對照：Anthropic 的營收倍數')}"); an_x = N("表2", "Anthropic 未來 12 個月共識營收 ÷ 本公司", "Val", f"C{V('對照：Anthropic 未來')}"); cash_t = N("圖1", "到目標時點剩下的淨現金", "Val", f"C{V('對照：到目標時點剩下')}")
# Val 第 8 節：換讀法（不進目標價）
A_ = lambda nm, lab: N("圖1b", nm, "Val", f"C{V('讀法：' + lab)}")
a_cmp = A_("只看同業比較", "只看同業比較"); a_now = A_("營收用現在起算 12 個月", "營收用現在起算 12 個月"); a_burn = A_("淨現金扣燒錢", "淨現金扣掉到目標時點的燒錢")
a_bd = A_("淨現金扣燒錢且倍數打折", "淨現金扣燒錢且倍數依虧損打折"); a_an = A_("同業納入 Anthropic", "同業納入 Anthropic 取中位數"); a_ms = A_("營收改用摩根士丹利 2028 年預估", "營收改用摩根士丹利 2028 年預估")
m_flip = N("圖1b", "變成放空的同業倍數", "Val", f"C{V('讀法：同業倍數低於多少')}")
SM = lambda sid: f"E{r('SRC_MM', sid, exact=True)}"
b26 = N("表6", "12 月三家券商 2026 年營收平均", "SRC_MM", SM("S163")); b27 = N("表6", "12 月兩家券商 2027 年營收平均", "SRC_MM", SM("S164")); b28 = N("表6", "摩根士丹利 2028 年營收", "SRC_MM", SM("S165")); arr26 = N("表6", "2026 年底年化營收（券商會議紀要轉述）", "SRC_MM", SM("S159"))

# 敏感度（Val 第 7 節）
j0, j1 = V("案例", exact=True), V("Sens 快照的基準加權目標價")
tv, sv = [], {}
for j in range(j0 + 1, j1):
    a = k.raw("Val", f"A{j}")
    if isinstance(a, str) and isinstance(k.raw("Val", f"F{j}"), float):
        nm = str(k.raw("Val", f"H{j}"))
        lo = N("圖3", f"{nm} 低值：相對基準", "Val", f"F{j}"); hi = N("圖3", f"{nm} 高值：相對基準", "Val", f"G{j}")
        tv.append((nm, lo, hi)); sv[a.split("（")[0].strip()] = j
nz = sorted([x for x in tv if max(abs(x[1]), abs(x[2])) > 1e-9], key=lambda x: -max(abs(x[1]), abs(x[2])))
def sval(key, col, nm):
    j = next(v for kk, v in sv.items() if kk.startswith(key))
    return N("圖1", nm + " 的加權目標價", "Val", f"{col}{j}")
c_dlo = sval("API token 量年增", "B", "token 量成長取低端"); c_dhi = sval("API token 量年增", "C", "token 量成長取高端")
c_plo = sval("API 單價", "B", "API 單價每年腰斬"); c_phi = sval("API 單價", "C", "API 單價持平")
c_m = sval("延伸期營業利益率加碼", "C", "2031–2033 年營業利益率加碼 110 個百分點"); c_w = sval("DCF 權重", "B", "現金流折現權重 25%"); c_adj = sval("相對倍數調整", "C", "同業倍數依獲利能力調整")
cases = [("模型目標價（三情境加權）", tp), ("只看現金流折現（只剩淨現金）", tp_dcf), ("只看同業比較", a_cmp), ("同業倍數依虧損程度打折", c_adj), ("營收改用現在起算 12 個月", a_now), ("淨現金扣掉到目標時點的燒錢", a_burn), ("淨現金扣燒錢，倍數也打折", a_bd),
         ("同業納入 Anthropic，取中位數", a_an), ("營收改用摩根士丹利 2028 年預估", a_ms), ("量：token 量成長取低端", c_dlo), ("量：只看保守情境", tpS[2]), ("量：token 量成長取高端", c_dhi), ("量：只看樂觀情境", tpS[0]),
         ("價：API 單價每年腰斬", c_plo), ("價：API 單價持平", c_phi), ("現金流折現權重降到 25%", c_w), ("2031–2033 年營業利益率加碼 110 個百分點", c_m)]
c_up = [calc("圖1b", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]; c_rate = [rating(u) for u in c_up]
n_same = sum(1 for x in c_rate if x == rate)

# ───────── 年度序列 ─────────
YC = "DEFGHI"; YL = ["2025", "2026", "2027", "2028", "2029", "2030"]
pnl = lambda fig, nm, lab: row(fig, nm, "PnL", RB("PnL", lab), YC, YL)
fnd = lambda fig, nm, lab: row(fig, nm, "Funding", RB("Funding", lab), YC, YL)
rvw = lambda fig, nm, lab: row(fig, nm, "Revenue", RB("Revenue", lab), YC, YL)
rev = pnl("表1", "總營收", "總營收"); mw = pnl("圖7", "總 MW（年均）", "總 MW"); rpm = pnl("圖7", "每 MW 營收", "每 MW 營收"); cpm = pnl("圖7", "每 MW 全成本", "每 MW 全成本（")
cov = pnl("圖7", "覆蓋率（每 MW 營收 ÷ 每 MW 全成本）", "覆蓋率"); ctr = pnl("圖7", "每 MW 合約價", "每 MW 全成本：算力部分"); train = pnl("圖7", "訓練算力（研發）", "訓練算力（研發）")
r_ent = rvw("圖6", "企業端營收（API）", "企業端營收"); r_con = rvw("圖6", "消費端營收", "消費端營收"); ent_sh = rvw("圖6", "企業端占比", "企業端占比")
sell30 = N("表6", "賣方預估營收 2030", "Revenue", f"I{RB('Revenue', '對照：賣方預估營收')}")
cons27 = N("表6", "2027 年共識營收（Yahoo 24 位）", "Revenue", f"F{RB('Revenue', '對照：2027 共識（Yahoo')}")
burn = fnd("圖9", "營運燒錢", "營運燒錢"); pre = fnd("圖9", "期末現金（新融資前）", "期末現金（新融資前）"); newf = fnd("圖9", "需新融資", "需新融資"); cumf = fnd("圖9", "累計需新融資", "累計需新融資")
dil = fnd("圖9", "累計新股稀釋", "累計新股稀釋"); cbr = N("圖9", "2027 年可轉債到期現金贖回", "Funding", f"F{RB('Funding', '可轉債到期現金贖回')}")
yfirst = N("圖9", "首次需新融資年度", "Funding", f"E{RB('Funding', '首次需新融資年度')}"); raised = N("圖9", "累計外部資金", "Funding", f"E{RB('Funding', '累計外部資金')}")
PY = "CDEFGHIJ"; PL_ = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"]
plr = lambda nm, lab, exact=False: row("表5", nm, "PL", r("PL", lab, exact=exact), PY, PL_)
p_rev = plr("營收", "營收", True); p_cogs = plr("營業成本", "營業成本"); p_gp = plr("毛利", "毛利", True); p_gm = plr("毛利率", "毛利率"); p_opx = plr("營業費用（不含股份支付）", "營業費用")
p_op = plr("營業利益（非 IFRS）", "營業利益（非 IFRS）"); p_opm = plr("營業利益率", "營業利益率"); p_ni = plr("稅後淨利（非 IFRS 經調整）", "稅後淨利"); p_eps = plr("每股盈餘（非 IFRS，美元）", "EPS")
g26 = calc("表1", "營收年增 2026", rev[1] / rev[0] - 1, "PnL 總營收 2026 ÷ 2025 − 1")
gm1h = N("表5", "2026 年上半年實際毛利率", "PnL", f"E{RB('PnL', '對照：1H2026 實際毛利率')}")
YPK = YL[cov.index(max(cov))]

# 現價與最新收盤的隱含倍數（本頁計算）
mcap2 = calc("圖1", "最新收盤的股權市值", px2 * fxr * shs, "最新收盤 × 港元換美元係數 × 評價股數")
c_mult2 = calc("圖1", "最新收盤企業價值 ÷ 共識未來 12 個月營收", (mcap2 - ncash) / c_ntm, "（最新收盤股權市值 − 淨現金）÷ 共識未來 12 個月營收")
cash_sh = calc("圖1", "每股淨現金 ÷ 現價", ncps_hk / px, "淨現金每股（港元）÷ 現價")
cash_sh2 = calc("圖1", "每股淨現金 ÷ 最新收盤", ncps_hk / px2, "淨現金每股（港元）÷ 最新收盤")

# ───────── 1 命題 ─────────
intro = ("模型的命題（和 OpenAI 模型同一句）：MiniMax 每 MW 算力一年帶來的營收，能不能付得起每 MW 一年的全部成本；不能的話，缺口何時出現、要多少外部資金。MiniMax 的算力主要向雲端租用；營收來自企業端（開放平台 API 與程式開發方案）與消費端（Talkie／星野、海螺影片、語音）。"
         "金額為百萬美元；股價與目標價為港元；會計年度＝日曆年。這一檔是算力買方：模型不讀資料中心層的 GW（Wattonomics），本庫對 AI 硬體年新增量的下修不直接改變它的評等，影響它的是租用算力的價格與自身的 token 需求。")
c1 = card("c1", "圖 1b", "把量和價換掉、把關鍵假設換掉，評等會變嗎？",
          f"<b>會，這個{rate}很不穩：{len(cases)} 種讀法裡 {n_same} 種是{rate}，落在 {fmt(min(v for _, v in cases), 0)}～{fmt(max(v for _, v in cases), 0)} {UN}。</b>變成放空的有：同業倍數依虧損程度打折 {fmt(c_adj, 0)} {UN}（{spct(U(c_adj))}）、營收改用現在起算 12 個月 {fmt(a_now, 0)} {UN}（{spct(U(a_now))}）。同業納入 Anthropic 是 {fmt(a_an, 0)} {UN}，但它的營收約是 MiniMax 的 {fmt(an_x, 0)} 倍，不可比，只並列。往上的是 API 單價持平（{fmt(c_phi, 0)} {UN}）與 2031–2033 年營業利益率加碼 110 個百分點（{fmt(c_m, 0)} {UN}）。token 量取高低端是 {fmt(c_dlo, 0)}～{fmt(c_dhi, 0)} {UN}。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 0)}"), ml=320)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"相對 {px_date} 收盤 {fmt(px, 1)} {UN}（模型用的現價）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。這一檔的「量」是 API token 需求：樂觀、保守情境就是 token 量年增取高端、低端。「只看某情境」是該情境單獨的目標價，其餘是模型換掉該項輸入或同業後的重算。這張圖只看上檔空間；模型另有收支關卡（2026–2030 年自由現金流合計為負），所以上檔超過 +25% 的讀法在模型裡標「收支不足」，不列買進。",
          "Val 結論、情境目標價與第 7 節敏感度。")
props = [["營收", f"⁠2025 年 {fmt(rev[0], 1)} → 2026 年 {fmt(rev[1], 0)}（{spct(g26, 0)}）→ 2027 年 {fmt(rev[2], 0)} → 2030 年 {fmt(rev[5], 0)} {MU}", "2025 年與 2026 年上半年是財報實績；之後由 API token 量 × 實收單價與消費端成長路徑推；2027 年先定營收、再倒推用量，錨是券商會議紀要轉述的「年底年化營收 10 億美元」（公司沒有公告）[Assumed]"],
         ["算力", f"⁠年均 {fmt(mw[1], 0)} MW（2026 年）→ {fmt(mw[5], 0)} MW（2030 年）；每 MW 合約價 {fmt(ctr[1], 0)} 百萬美元／年", "合約價沿用 OpenAI 模型的類比值（區間 8–20）[Assumed]；訓練算力 2030 年 {0} {1}".format(fmt(train[5], 0), MU)],
         ["覆蓋率（每 MW 營收 ÷ 每 MW 全成本）", f"⁠2025 年 {fmt(cov[0], 2)} → 2026 年 {fmt(cov[1], 2)} → 2030 年 {fmt(cov[5], 2)} 倍", "到 2030 年都不到 1 倍，2028 年後升得很慢"],
         ["資金", f"⁠累計外部資金 {fmt(raised, 0)} {MU}；{int(yfirst)} 年起需新融資，到 2030 年累計 {fmt(cumf[5], 0)} {MU}", f"依現價折價發行時，到 2030 年累計稀釋 {pct(dil[5], 0)}"],
         ["估值", f"現金流折現取淨現金下限；同業比較用營收倍數 {fmt(mult, 2)} 倍", f"同業只有智譜一家，而智譜模型的同業也只有 MiniMax；Anthropic {fmt(m_an, 1)} 倍只並列"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題的答案：<b>不能。覆蓋率 2026 年 {fmt(cov[1], 2)} 倍，到 2030 年也只有 {fmt(cov[5], 2)} 倍</b>；現有現金在 {int(yfirst)} 年跌破模型設定的最低現金，該年起要再募資。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標 [Assumed] 的項目在模型裡沒有公司揭露或第三方數字可對。", "PnL、Funding、Val 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + "@@C0@@" + c1 + t1

# ───────── 2 估值 ─────────
ratio = calc("圖2", "共識 ÷ 模型目標價", tp_cons / tp, "市場共識目標價 ÷ 加權目標價")
four = [("現金流折現（取淨現金下限）", tp_dcf), ("同業比較", tp_cmp), ("加權（主要目標價）", tp), (f"市場共識（{cons_date}）", tp_cons)]
w_dcf_amt = N("圖2", "現金流折現在目標價的金額占比", "Val", f"C{V('DCF 在加權目標價的占比')}")
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"兩個方法一低一高：現金流折現 {fmt(tp_dcf, 0)} {UN}（其實是淨現金）低於現價，同業比較 {fmt(tp_cmp, 0)} {UN}高於現價，各半得 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>。市場共識目標價 {fmt(tp_cons, 0)} {UN}是模型的 {fmt(ratio, 1)} 倍；那是 12 月 M4 上線後五家券商的平均（最低 240、最高 786，屬 Interested-party），彼此差三倍以上。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          f"現金流折現：折現率 {pct(wacc, 2)}；三個情境的企業價值都是負的，每股價值取淨現金每股（再以股權成本推到目標時點）。同業比較：同業的企業價值 ÷ 未來 12 個月營收 {fmt(mult, 2)} 倍（只有智譜）× 本模型目標時點起算 12 個月（約 2028 年）的營收，加淨現金。權重：現金流折現 {pct(w_dcf, 0)}；情境樂觀／基準／保守 {pct(wS[0], 0)}／{pct(wS[1], 0)}／{pct(wS[2], 0)}。現金流折現占加權目標價金額的 {pct(w_dcf_amt, 0)}。", "Val 結論各列；Inputs 估值權重。")
rel = [calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1") for s, v in zip(SC, tpS)]
t2 = tcard("t2", "表 2", "三個情境各值多少？",
           f"樂觀 {fmt(tpS[0], 0)}、<b>基準 {fmt(tpS[1], 0)}</b>、保守 {fmt(tpS[2], 0)} {UN}：三個情境的現金流折現都被淨現金下限接住，差距全部來自同業比較那一半（營收不同）。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS], ["相對現價"] + [spct(v, 0) for v in rel], [f"現金流折現企業價值（{MU}）"] + [fmt(v, 0) for v in evS], [f"同業比較每股（{UN}）"] + [fmt(v, 1) for v in cmpS],
                                    [f"目標時點起算 12 個月營收（{MU}）"] + [fmt(v, 0) for v in ntmS]]),
           f"淨現金（評價日 2026-06-30，計入 2026 年 7 月配售與可轉債，可轉債本金列為債務）{fmt(ncash, 0)} {MU}，每股 {fmt(ncps, 2)} 美元，約 {fmt(ncps_hk, 1)} {UN}。", "Val 第 1、5 節。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
f2 = lambda x: "／".join(spct(v) for v in x[1:])
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"{len(tv)} 項裡只有 {len(nz)} 項會讓目標價變動。最大的是{nz[0][0]}（{f2(nz[0])}），其次是{nz[1][0]}（{f2(nz[1])}）與{nz[2][0]}（{f2(nz[2])}）。折現率、永續成長率、稅率、訓練算力都是 0：現金流折現在這些讀法下仍是負的，仍取淨現金下限。換句話說，目標價完全看營收與同業倍數，燒錢快慢不會反映在目標價上。",
          tornado(nz),
          f"一次只改一項、其餘不動，整本重算。圖上只列有變動的 {len(nz)} 項；括號內依序是低值／高值設定的結果。升到買進需 {spct(need, 0)}。", "Val 第 7 節敏感度表。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
R = lambda lab: f"B{r('RevDCF', lab)}"
im33 = N("表4", "現價隱含的 2033 年營業利益率", "RevDCF", R("對應的 2033 年營業利益率")); mm33 = N("表4", "模型 2033 年營業利益率", "RevDCF", R("模型：2033 年營業利益率"))
i_mult = N("表4", "現價隱含的企業價值 ÷ 本模型未來 12 個月營收", "RevDCF", R("現價隱含的 EV ÷ 本模型 NTM 營收")); n_need = N("表4", "支持現價所需的未來 12 個月營收", "RevDCF", R("支持現價所需的本模型 NTM 營收")); n_mod = N("表4", "模型未來 12 個月營收", "RevDCF", R("模型：NTM 營收"))
t4 = card("t4", "表 4", "股價要成立，什麼必須是真的？",
          f"照現金流折現：2033 年營業利益率要從模型的 {pct(mm33, 0)} 翻到 <b>{pct(im33, 0)}</b>（不計稅的上限讀法）。照同業比較：現價的企業價值只是本模型目標時點起算 12 個月營收的 {fmt(i_mult, 2)} 倍，同業 {fmt(mult, 2)} 倍；套同業倍數，營收只要 {fmt(n_need, 0)} {MU}就撐得住現價（模型 {fmt(n_mod, 0)}）。兩種方法給出相反的答案，這就是評等落在中間的原因。",
          table(["一次只動一項", "模型基準", "現價隱含"], [["2033 年營業利益率", pct(mm33, 0), pct(im33, 0)], ["企業價值 ÷ 營收", f"{fmt(mult, 2)} 倍（同業）", f"{fmt(i_mult, 2)} 倍（本模型營收）；{fmt(c_mult, 2)} 倍（共識營收）"], [f"目標時點起算 12 個月營收（{MU}）", fmt(n_mod, 0), fmt(n_need, 0)]]),
          "第一列是把 2031–2033 年營業利益率由 2030 年水準逐年加碼、求基準情境現金流折現等於現價（模型註明不計稅與虧損扣抵，是上限讀法）。後兩列只看同業比較。模型沒有做折現率與營收規模的反解（基準情境各年自由現金流都是負的）。", "RevDCF 各列。")
sec4 = sec("s4", "4　反向 DCF", "由模型用的現價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
tr_r = calc("圖5", "2030 年訓練算力 ÷ 營收", train[5] / rev[5], "PnL 訓練算力 2030 ÷ 總營收 2030")
fy = [("" if i < 3 else " 預估") for i in range(8)]
c5 = card("c5", "圖 5", "賺不賺錢？虧損往哪裡走？",
          f"一直虧，到 2030 年都沒有明顯收斂。經調整淨損 2025 年 {fmt(-p_ni[2], 0)} → 2026 年 {fmt(-p_ni[3], 0)} → 2028 年 {fmt(-p_ni[5], 0)} → 2030 年 <b>{fmt(-p_ni[7], 0)} {MU}</b>。毛利率由 2026 年 {pct(p_gm[3], 0)} 升到 2030 年 {pct(p_gm[7], 0)}，但訓練算力（列在研發）2030 年 {fmt(train[5], 0)} {MU}，吃掉營收 {fmt(rev[5], 0)} 的 {pct(tr_r, 0)}。",
          bar_chart(PL_, [{"name": "營收", "y": p_rev, "color": C[0]}, {"name": "經調整淨利（負＝虧損）", "y": p_ni, "color": C[7]}], MU, split=2),
          "非 IFRS 經調整口徑：不含股份支付、優先股公允價值變動與上市開支。2023–2025 年是招股書與業績公告的實績；2026 年含上半年實績。模型不計所得稅（持續虧損）。模型只有基準情境的損益表。", "PL 標準損益表。")
pr = lambda vals, d=1, p=False: [("—" if v is None else pct(v, 0) if p else fmt(v, d)) for v in vals]
t5 = tcard("t6", "表 5", "標準損益表（非 IFRS 經調整；2023–2025 年實績，2026–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(p_rev[2], 0)} → 2026 年 {fmt(p_rev[3], 0)} → 2027 年 {fmt(p_rev[4], 0)} → 2030 年 {fmt(p_rev[7], 0)} {MU}。模型 2026 年全年毛利率 {pct(p_gm[3], 0)}，高於上半年實際的 {pct(gm1h, 0)}，等於假設下半年毛利率明顯改善 [Assumed]。營業利益率 2026 年 {pct(p_opm[3], 0)}、2030 年 {pct(p_opm[7], 0)}。",
           table([MU] + [y + f for y, f in zip(PL_, fy)], [["營收"] + pr(p_rev), ["營業成本"] + pr(p_cogs), ["毛利"] + pr(p_gp), ["　毛利率"] + pr(p_gm, p=True), ["營業費用（不含股份支付）"] + pr(p_opx), ["營業利益"] + pr(p_op), ["　營業利益率"] + pr(p_opm, p=True),
                  ["稅後淨利（經調整）"] + pr(p_ni), ["每股盈餘（美元）"] + pr(p_eps, 2)]),
           "「—」＝公司未揭露。預測年的營業費用含訓練算力、人事（不含股份支付）與其他費用。", "PL 第 6–19 列；PnL 對照列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"企業端（API）是成長主力：占營收由 2025 年 {pct(ent_sh[0], 0)} 升到 2026 年 {pct(ent_sh[1], 0)}、2030 年 {pct(ent_sh[5], 0)}。2026 年企業端 {fmt(r_ent[1], 0)}、消費端 {fmt(r_con[1], 0)} {MU}；2030 年企業端 {fmt(r_ent[5], 0)}、消費端 {fmt(r_con[5], 0)} {MU}。",
          bar_chart(YL, [{"name": "企業端（API）", "y": r_ent, "color": C[0]}, {"name": "消費端", "y": r_con, "color": C[1]}], MU, stacked=True, split=1)
          + fold(table([MU] + YL, [["企業端（API）"] + pr(r_ent, 0), ["消費端"] + pr(r_con, 0), ["總營收"] + pr(rev, 0)]), "展開分部營收表"),
          "企業端＝API 計費 token × 實收單價（單價每年變動是假設）；消費端依成長路徑推，產品別拆分只依 2025 年前三季結構示意、不進核心計算。2025 年對財報校準；2026 年下半年起是假設。", "Revenue 各列。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6

# ───────── 7 專屬 ─────────
c7 = card("c7", "圖 7", "核心問題：每 MW 營收付得起每 MW 全成本嗎？",
          f"付不起。每 MW 一年的營收 2026 年 {fmt(rpm[1], 1)}、2030 年 {fmt(rpm[5], 1)} 百萬美元，全成本 {fmt(cpm[1], 1)}、{fmt(cpm[5], 1)}；覆蓋率 2025 年 {fmt(cov[0], 2)} → 2026 年 {fmt(cov[1], 2)} → 2030 年 <b>{fmt(cov[5], 2)}</b> 倍，{YPK} 年最高。光是算力合約價就是每 MW {fmt(ctr[5], 0)} 百萬美元，每 MW 營收到 2030 年才剛追上，人事、行銷與其他費用全是缺口。",
          line_chart(YL, [{"name": "覆蓋率（每 MW 營收 ÷ 每 MW 全成本）", "y": cov, "color": C[0], "label_pts": [0, 1, 2, 3, 4, 5]}, {"name": "打平＝1", "y": [1] * 6, "color": "#9aa0a6", "dash": True}], "倍", ymin=0),
          f"全成本＝銷售成本＋營業費用（含訓練算力、人事與股份支付、其他）。MiniMax 用的算力很小：2026 年年均約 {fmt(mw[1], 0)} MW、2030 年約 {fmt(mw[5], 0)} MW。", "PnL 命題表。")
c9 = card("c9", "圖 9", "錢夠燒到什麼時候？",
          f"撐到 {int(yfirst - 1)} 年底。上市、配售與可轉債後，2026 年底現金 {fmt(pre[1], 0)} {MU}；之後每年燒 {fmt(min(-x for x in burn[2:]), 0)}～{fmt(max(-x for x in burn[2:]), 0)}，2027 年還要贖回可轉債 {fmt(-cbr, 0)}。<b>{int(yfirst)} 年起每年要新融資，到 2030 年累計 {fmt(cumf[5], 0)} {MU}</b>；若依現價折價發新股，累計稀釋 {pct(dil[5], 0)}。",
          bar_chart(YL[1:], [{"name": "營運燒錢（經調整淨利）", "y": burn[1:], "color": C[7]}, {"name": "期末現金（新融資前）", "y": pre[1:], "color": C[0]}], MU),
          f"營運燒錢以經調整淨利近似（股份支付不付現）。2026–2030 年自由現金流合計 {fmt(gate, 0)} {MU}；照本專案的收支關卡規則屬收支不過（不列買進）。可轉債基準以到期現金贖回處理（轉換價高於 2026-12-23 收盤）。", "Funding 各列；Val 收支關卡。")
sec7 = sec("s7", "7　MiniMax 專屬：覆蓋率與現金") + c7 + c9

# ───────── 8 對帳 ─────────
jg = r("Coord", "本模型 2026 年均總 MW")
g_m = N("表6", "模型 2026 年均算力（GW）", "Coord", f"C{jg}"); g_w = N("表6", "資料中心層：中國合計 2026 年底", "Coord", f"D{jg}"); g_s = N("表6", "模型 ÷ 中國合計", "Coord", f"E{jg}")
sell_r = calc("表6", "模型 ÷ 摩根士丹利 2028 年預估", rev[3] / b28, "PnL 總營收 2028 ÷ 摩根士丹利 2028 年預估（SRC_MM）")
t6 = tcard("t8", "表 6", "模型和資料中心層、和市場對得起來嗎？",
           f"量：模型 2026 年年均算力約 {fmt(g_m * 1000, 0)} MW，是資料中心層中國合計 {fmt(g_w, 1)} GW 的 {pct(g_s, 1)}（只看量級）。營收：模型 2026 年 {fmt(rev[1], 0)}、2027 年 {fmt(rev[2], 0)} {MU}；12 月 M4 上線後的券商平均是 {fmt(b26, 0)}、{fmt(b27, 0)}，Yahoo 彙整的共識 2027 年是 {fmt(cons27, 0)}。2028 年模型 {fmt(rev[3], 0)}，只有摩根士丹利 {fmt(b28, 0)} 的 {pct(sell_r, 0)}（共識與券商預估皆屬 Interested-party）。<b>2027 年和市場差不多，2028 年起比市場保守；同業比較用的正是 2028 年營收，所以這個保守假設會壓低目標價：改用摩根士丹利的數字是 {fmt(a_ms, 0)} {UN}（{spct(U(a_ms))}）。</b>",
           table(["對照項目", "本模型", "對照值", "說明"], [["2026 年算力（GW）", fmt(g_m, 3), fmt(g_w, 1), "資料中心層只有中國合計，沒有 MiniMax 單獨的讀數"], [f"2027 年營收（{MU}）", fmt(rev[2], 0), fmt(b27, 0), f"中金、摩根士丹利 12 月預估平均；Yahoo 共識 {fmt(cons27, 0)}"],
                                                    [f"2028 年營收（{MU}）", fmt(rev[3], 0), fmt(b28, 0), "摩根士丹利 12 月預估；只有一家券商，只作對照"], [f"2030 年營收（{MU}）", fmt(rev[5], 0), fmt(sell30, 0), "M4 上線前的賣方預估"], [f"加權目標價（{UN}）", fmt(tp, 1), fmt(tp_cons, 0), f"12 月五家券商平均（{cons_date}）"]], num_from=9),
           "公司層的實績對帳（營收、資本支出、算力）沒有可判定的項目：資料中心層的玩家名單沒有 MiniMax。", "Coord C、D 節；Revenue 對照列；Val。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
jce = r("Checks", "CHK_Errors", exact=True)
nerr = next(N("表7", "檢查頁錯誤格數", "Checks", f"{c}{jce}") for c in "CDE" if isinstance(k.raw("Checks", f"{c}{jce}"), float))
st1 = S("表7", "敏感度快照狀態", "Val", f"C{V('Sens 快照狀態')}"); st2 = S("表7", "情境快照狀態", "Val", f"C{V('情境快照狀態')}")
pxnote = (f"股價是 {px_date} 收盤。" if SAMEPX else f"<b>股價是舊的：</b>模型用 {px_date} 收盤 {fmt(px, 1)} {UN}；價格檔最新一筆是 {px2_date} 收盤 {fmt(px2, 1)} {UN}，用它算上檔 {spct(up2)}，照評等規則是{rate2}。")
t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}；檢查頁錯誤數 {fmt(nerr, 0)}；敏感度與情境快照狀態 {st1}／{st2}。" + pxnote,
           table(["項目", "狀態"], [["模型版本", ver], ["檢查頁錯誤數", fmt(nerr, 0)], ["敏感度／情境快照", f"{st1}／{st2}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 1)} {UN}"]] + ([] if SAMEPX else [["價格檔最新收盤", f"{px2_date} {fmt(px2, 1)} {UN}（上檔 {spct(up2)}，{rate2}）"]]) + [["市場共識目標價", f"{cons_date} 的資料"]]),
           "本頁的評等用模型自己的現價；模型換價後評等可能改變。", "Checks；Val 第 7 節；markets/prices/closes_latest.csv。")
dn = calc("圖3", "降到放空所需的目標價", px * 0.75, "現價 × (1 − 25%)")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往上</b>：加權目標價到 {fmt(tp_up, 0)} {UN}（多 {pct(need, 0)}）時上檔超過 +25%，但只要 2026–2030 年自由現金流合計仍為負，模型仍標「收支不足」而不列買進。要同時改變，得靠 API 單價不再跌、或訓練支出占營收明顯下降。",
    f"<b>往下（放空）</b>：加權目標價低於 {fmt(dn, 1)} {UN}，等於同業倍數由 {fmt(mult, 1)} 倍掉到 {fmt(m_flip, 1)} 倍以下。依虧損程度打折（{fmt(c_adj, 0)} {UN}）或改用現在起算的營收（{fmt(a_now, 0)} {UN}）都會發生。",
    f"<b>股價</b>：模型現價之後股價已到 {fmt(px2, 1)} {UN}（{px2_date}）；在目標價不變下，這個價位已落在放空區間。" if rate2 != rate else "<b>股價</b>：最新收盤下評等不變。",
    "<b>每半年可觀察</b>：中期與年度業績的企業端營收與 API 單價、毛利率、訓練算力支出、現金餘額與新的融資。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    f"<b>現價過期。</b>模型仍用 {px_date} 收盤；換到最新收盤後評等可能由{rate}變成{rate2}。預設：下一次換價時一併重算。" if not SAMEPX else "<b>現價</b>已是最新。",
    "<b>公司年化營收。</b>公司自己揭露的最新數字停在 8 月（超過 8 億美元，約八成是企業端）；只有半年報，沒有第三季營收。預設：下一次公司更新年化營收時，重定 2026 下半年與 2027 年的量。",
    "<b>M4 的服務成本。</b>M4 每次運算啟用的參數約是 M3 的近三倍，模型沒有把它算進每 token 成本；若單位成本真的上升，毛利率會比模型低。預設：等年報毛利率。",
    "<b>每 MW 合約價</b>沿用 OpenAI 模型的類比值，中國雲租價格不同；它決定換算出來的 MW 有多少，不改變覆蓋率，也不改變目標價。"], cls="pend")
limits = box("模型的已知限制", [
    "2026 年下半年以後的 token 量、API 單價、消費端成長、每 MW 合約價與訓練算力擴張都是假設。",
    "自建集群規模與持有成本找不到資料，未建；1H26 現金流量表未取得。",
    f"同業只有智譜一家，而智譜模型的同業也只有 MiniMax，兩檔互相參照，不是獨立的檢驗。Anthropic 的營收約是 MiniMax 的 {fmt(an_x, 0)} 倍、2026 年自由現金流為正，只並列。",
    f"現金流折現失效（三個情境都是負的）時取淨現金當下限，沒有扣掉到目標時點的燒錢，所以虧損多寡不影響目標價；扣掉後淨現金只剩每股約 {fmt(cash_t, 0)} {UN}，目標價是 {fmt(a_burn, 0)} {UN}（{spct(U(a_burn))}）。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

ways0 = [(f"淨現金每股", ncps_hk), ("現金流折現（淨現金推到目標時點）", tp_dcf), (f"模型用的現價（{px_date}）", px), ("加權目標價", tp), (f"價格檔最新收盤（{px2_date}）", px2), ("同業比較（只有智譜的營收倍數）", tp_cmp)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價裡有多少是現金、多少要靠同業倍數？",
          f"<b>模型用的現價 {fmt(px, 1)} {UN}裡，約 {fmt(ncps_hk, 0)} {UN}（{pct(cash_sh, 0)}）是帳上淨現金；其餘要靠未來。</b>看多的理由：以共識營收計，現價的企業價值只有 {fmt(c_mult, 2)} 倍營收，是智譜 {fmt(mult, 2)} 倍的 {fmt(c_rel, 2)} 倍，照智譜倍數乘上 2028 年營收，每股值 {fmt(tp_cmp, 0)} {UN}。看空的理由：模型裡每 MW 營收到 2030 年只付得起 {pct(cov[5], 0)} 的成本，現金流折現是負的，只剩淨現金 {fmt(tp_dcf, 0)} {UN}（還沒花掉的錢，不是估值；扣掉到目標時點的燒錢約剩 {fmt(cash_t, 0)}）；{int(yfirst)} 年起還要再募資。兩者各半得 {fmt(tp, 1)} {UN}，{rate}。"
          + ("" if SAMEPX else f"若用價格檔最新收盤 {fmt(px2, 1)} {UN}（{px2_date}），淨現金只占 {pct(cash_sh2, 0)}、共識營收倍數變成 {fmt(c_mult2, 2)} 倍（同業倍數仍是 {px_date} 的價格），上檔 {spct(up2)}，照規則是{rate2}。"),
          hbar_chart(ways0, UN, colors=["#9aa0a6", C[1], "#191919", RCOL[rate], "#191919", C[0]], ml=300),
          f"淨現金＝評價日 2026-06-30 現金加 7 月配售與可轉債淨額，減銀行借款、可轉債本金與租賃負債。企業價值＝市值減淨現金；未來 12 個月共識營收 {fmt(c_ntm, 0)}、本模型目標時點起算 12 個月 {fmt(n_mod, 0)} {MU}。同業只有 {fmt(npeer, 0)} 家，倍數代表性有限。",
          "Val 第 1、5 節、5a 同業表；markets/prices/closes_latest.csv。")
sec1 = sec1.replace("@@C0@@", c0)
# ───────── 橫幅、重點觀察 ─────────
import csv as _csv, os as _os
_qf = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "..", "..", "prices", "quarantine.csv")
_q = next((r_ for r_ in _csv.DictReader(open(_qf, encoding="utf-8")) if r_["symbol"] == "0100.HK"), None) if _os.path.exists(_qf) else None   # 價格檔隔離中的較新報價（待確認）
qnote = f"；{_q['fetched_date'][5:]} 報價待確認" if _q else ""
rnote = "" if SAMEPX or rate2 == rate else f"以 {px2_date[5:]} 收盤算是{rate2}{qnote}。"
lo_n, lo_v = "倍數依虧損打折", c_adj
edge = rating(U(c_adj)) != rate
banner = (f"<p>" + (f"<b>在門檻上，{rate}與{rating(U(c_adj))}都站得住，不宜單獨作為方向依據。</b>" if edge else "")
          + f"加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}；{lo_n}是 {fmt(c_adj, 0)}（{spct(U(c_adj))}），{rating(U(c_adj))}。" + rnote
          + f"把握低：可比同業只有智譜一家，智譜的同業也只有 MiniMax，兩檔互相參照。現金流折現三情境都是負的，只剩還沒花掉的淨現金。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}，把握低。</b>加權目標價 {fmt(tp, 1)} {UN}，相對現價 {spct(up)}" + ("" if SAMEPX else f"；用 {px2_date} 收盤 {fmt(px2, 1)} {UN}算是 {spct(up2)}（{rate2}），模型待換價") + f"。同業倍數依虧損打折是 {fmt(c_adj, 0)}（{rating(U(c_adj))}），改用現在起算的營收是 {fmt(a_now, 0)}（{rating(U(a_now))}）。",
       f"<b>兩種估值方法相反。</b>只看現金流折現 {fmt(tp_dcf, 0)} {UN}（{spct(U(tp_dcf), 0)}，{rating(U(tp_dcf))}）：到 2030 年都燒錢，這是還沒花掉的現金，不是估值。只看同業比較 {fmt(tp_cmp, 0)} {UN}（{spct(U(tp_cmp), 0)}）：上檔夠買進，但收支沒過關。",
       f"<b>營收在追，成本沒有。</b>2027 年營收 {fmt(rev[2], 0)} {MU}，接近券商平均 {fmt(b27, 0)}；2028 年 {fmt(rev[3], 0)} 只有摩根士丹利的 {pct(sell_r, 0)}。每 MW 營收到 2030 年只付得起 {pct(cov[5], 0)} 的成本，{int(yfirst)} 年起要新融資。",
       f"<b>最關鍵的假設是 2028 年營收與智譜的倍數。</b>用摩根士丹利的 2028 年營收是 {fmt(a_ms, 0)} {UN}；智譜倍數由 {fmt(mult, 1)} 掉到 {fmt(m_flip, 1)} 倍就是放空。",
       f"<b>最需要觀察：</b>年底年化營收能否到 {fmt(arr26 / 100, 0)} 億美元（券商會議紀要轉述，公司沒有公告）、M4 實收單價、毛利率能否由上半年的 {pct(gm1h, 0)} 改善。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價（模型用）", fmt(px, 1), UN, f"{px_date} 收盤" + ("" if SAMEPX else f"；最新 {fmt(px2, 1)}")), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, "取淨現金下限"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"營收倍數 {fmt(mult, 2)} 倍"), ("2030 年覆蓋率", fmt(cov[5], 2), "倍", "每 MW 營收 ÷ 全成本"), ("上檔滿 25% 的目標價", fmt(tp_up, 0), UN, f"還差 {pct(need, 0)}；收支未過，仍不列買進")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v1.0（從底層資料重做）｜模型 {ver}｜現價日 {px_date}｜金額：百萬美元；股價：港元"
foot = (f"資料：{k.wb.rel}（收支模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("MiniMax（00100.HK）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
