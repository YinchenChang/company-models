"""Anthropic 個股閱讀頁 v3.3（2026-12-31：模型 v0.3.3，同業法改乘 12 個月後起算一年的營收）。
資料：company-models Anthropic 收支模型活頁簿（計算程式輸出；含估值頁）。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 anthropic.py 輸出.html 清單.json"""
from bk import *

P = "Anthropic"
k = K(P, "anthropic/dist/*Anthropic收支模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "美元", "十億美元"
SC = ["樂觀", "基準", "保守"]
V = lambda lab, **kw: r("Val", lab, **kw)
RB = lambda sh, lab, **kw: r(sh, lab, col="B", **kw)
YC = "DEFGHI"; YL = ["2025", "2026", "2027", "2028", "2029", "2030"]
def ser(fig, nm, sh, lab, **kw):
    return row(fig, nm, sh, RB(sh, lab, **kw), YC, YL)
sm = lambda xs: sum(x for x in xs if x is not None)
k0 = K(P, "anthropic/model/archive/20261213_Anthropic_v0.2.6.xlsx")      # 改版前的模型，只用來並列舊營收
EFF = {x["step"]: x for x in csv.DictReader(open(REPO + "/anthropic/data/val_effects.csv", encoding="utf-8"))}
SCAN = list(csv.DictReader(open(REPO + "/anthropic/data/input_scan.csv", encoding="utf-8")))
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)

# ───────── 估值 ─────────
jp = V("現價（")
px = N("橫幅", "現價（模型用）", "Val", f"C{jp}"); px_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "現價日", "Val", f"A{jp}")).group(1)
tp = N("橫幅", "加權目標價", "Val", f"C{V('加權目標價＝')}"); tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"C{V('DCF 目標價')}")
tp_cmp = N("橫幅", "同業比較目標價（調整後，進加權）", "Val", f"C{V('Comparable 目標價：調整後')}"); tp_raw = N("橫幅", "同業比較目標價（未調整）", "Val", f"C{V('Comparable 目標價：市場主流')}")
U = lambda v: v / px - 1
up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1")
rate = rating(up)
assert rate == S("橫幅", "模型評等", "Val", f"C{V('評等', exact=True)}")
ipo_mid = N("表2", "實際發行價", "Val", f"C{V('發行價 ipo_px')}")
wacc = N("表2", "折現率", "Val", f"C{V('WACC＝')}"); mult = N("表2", "同業倍數中位數", "Val", f"C{V('同業 EV／遠期營收中位數')}"); peer_fcf = N("表2", "同業自由現金流率中位數", "Val", f"C{V('同業 TTM FCF 利益率中位數')}")
shares = N("表2", "評價股數（十億股）", "Val", f"C{V('評價股數合計')}"); netcash = N("表2", "淨現金", "Val", f"C{V('淨現金＝')}"); ncps = N("表2", "淨現金每股", "Val", f"D{V('下限：淨現金每股')}")
mcap = N("表2", "股權市值", "Val", f"C{V('股權市值 E')}")
tpS = row("表2", "情境目標價", "Val", V("情境目標價＝"), "CDE", SC); dcfS = row("表2", "現金流折現每股", "Val", V("DCF 每股價值（目標時點）"), "CDE", SC)
cmpS = row("表2", "調整後同業比較每股", "Val", V("調整後 Comparable 每股"), "CDE", SC); multS = row("表2", "採用的營收倍數", "Val", V("一致口徑的營收倍數"), "CDE", SC)
evS = row("表2", "企業價值", "Val", V("企業價值 EV"), "CDE", SC); tvS = row("表2", "終值占企業價值", "Val", V("終值占 EV（"), "CDE", SC); ntmS = row("表2", "12 個月後起算一年的營收總額", "Val", V("目標時點起算 12 個月營收總額"), "CDE", SC); ntm0 = N("圖2b", "現在起算 12 個月營收總額（基準）", "Val", f"D{V('NTM 營收總額')}")
m_cons = N("圖2b", "一致口徑的營收倍數（基準情境）", "Val", f"D{V('一致口徑的營收倍數')}"); m_evf = N("圖2b", "同業 企業價值 ÷ 自由現金流 中位數", "Val", f"C{V('同業 EV ÷ 自由現金流 中位數')}")
fcfm = N("圖2b", "本公司 2030 年自由現金流率（基準）", "Val", f"G{r('Val', '自由現金流率（Funding F09）（B）')}")
relS = [calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1") for s, v in zip(SC, tpS)]
_src = lambda nm, rid: N("圖1b", nm, "SRC_ANT", f"E{r('SRC_ANT', rid, exact=True)}")
cr_q2 = calc("圖1b", "2026 年第二季算力費用占營收", _src("第二季算力與基礎設施費用", "SRC_ANT_432") / _src("第二季營收", "SRC_ANT_420"), "招股說明書季度數")
cr_q3 = calc("圖1b", "2026 年第三季算力費用占營收", _src("第三季算力與基礎設施費用", "SRC_ANT_489") / _src("第三季營收", "SRC_ANT_488"), "招股說明書季度數")
assert round(cr_q3, 2) == 0.58
# 評等邊界依目前評等取上下相鄰的門檻（2026-12-21：每週換價後評等會變，原本寫死買進／放空）
_B = [(-0.5, "強力放空", "放空"), (-0.25, "放空", "中立"), (0.25, "中立", "買進"), (0.5, "買進", "強力買進")]
_hi = next(((b, x) for b, _, x in _B if b >= up), None); _lo = next(((b, x) for b, x, _ in reversed(_B) if b < up), None)
assert _hi and _lo, "評等在最高或最低級時，邊界文字要改寫"
up_nm, dn_nm = _hi[1], _lo[1]
up_buy = calc("圖3", f"升到{up_nm}所需的目標價", px * (1 + _hi[0]), f"現價 × {1 + _hi[0]}"); dn_short = calc("圖3", f"降到{dn_nm}的目標價", px * (1 + _lo[0]), f"現價 × {1 + _lo[0]}")
need_up = calc("圖3", f"升到{up_nm}所需變動", up_buy / tp - 1, "門檻目標價 ÷ 加權目標價 − 1"); need_dn = calc("圖3", f"降到{dn_nm}所需變動", dn_short / tp - 1, "門檻目標價 ÷ 加權目標價 − 1")

# 敏感度（Val 第 7 節）
j0, j1 = V("案例", exact=True), V("Sens 快照的基準加權目標價")
tv, sv = [], {}
def eff(st, c="target", nm="加權目標價"):
    return reg(P, "表3", f"{EFF[st]['label']}：{nm}", float(EFF[st][c]), f"anthropic/data/val_effects.csv step {st} {c}")
NMAP = (("Comparable 不調整", "同業比較不依獲利能力打折"), ("Amazon 滾存可轉換票據", "Amazon 可轉換票據不計入股數"), ("延伸期 EBIT 利益率加碼", "2031–2033 年營業利益率加碼 5／10 個百分點"), ("延伸期 2033 營收年增", "2033 年營收年增 5%／15%"),
        ("首次公益發行", "首次公益發行的股數不計"), ("捐贈配對已歸屬義務", "捐贈配對義務的股數不計"), ("WACC ±1pt", "折現率加／減 1 個百分點"), ("β 1.6／1.0", "貝他值 1.6／1.0"), ("ERP 6%／4%", "股權風險溢酬 6%／4%"),
        ("2026Q4 營收：10 月取均值", "2026 年第四季營收改用 10 月均值"), ("同業法改回評價日起算", "同業法的營收改回早一年的算法"))
def short(a):
    for x, y in NMAP:
        if a.startswith(x):
            return y
    a = a.split("（")[0].strip()
    for x, y in (("Comparable", "同業比較"), ("RONIC＝WACC＋5pt", "永續期新投資報酬高於折現率 5 個百分點"), ("WACC", "折現率"), ("EBIT 利益率", "營業利益率"), ("β", "貝他值"), ("ERP", "股權風險溢酬"), 
                 ("NOL", "虧損扣抵"), ("EBIT", "營業利益"), ("2026Q4", "2026 年第四季")):
        a = a.replace(x, y)
    return a
for j in range(j0 + 1, j1):
    a = k.raw("Val", f"A{j}")
    if isinstance(a, str) and isinstance(k.raw("Val", f"F{j}"), float):
        nm = k.raw("Val", f"H{j}") or short(a)
        lo = N("圖3", f"{nm} 低值：相對基準", "Val", f"F{j}"); hi = N("圖3", f"{nm} 高值：相對基準", "Val", f"G{j}")
        tv.append((nm, lo, hi)); sv[a] = j
nz = sorted([x for x in tv if max(abs(x[1]), abs(x[2])) > 1e-9], key=lambda x: -max(abs(x[1]), abs(x[2])))
def sval(key, col, nm):
    j = next(v for kk, v in sv.items() if kk.startswith(key))
    return N("圖1", nm + " 的加權目標價", "Val", f"{col}{j}")
c_raw = sval("Comparable 不調整", "C", "同業比較不打折"); c_wlo = sval("WACC ±1pt", "B", "折現率加 1 個百分點"); c_amz = sval("Amazon 滾存可轉換票據", "C", "Amazon 可轉換票據不計股數")
c_old = sval("同業倍數改回", "C", "同業倍數用原算法（營收倍數中位數）"); c_ntm = sval("同業法改回評價日起算", "B", "同業法的營收改回早一年的算法"); c_m1 = sval("營收估計只用方法一", "C", "營收只用每月淨增估計"); c_m3 = sval("營收估計只用方法三", "B", "營收只用歷史同類公司估計")
c_g = sval("2029、2030 年營收成長放慢", "B", "2029、2030 年營收成長放慢"); c_fl = sval("算力成本占營收下限", "B", "算力成本占營收下限 58%"); c_p25 = sval("API 牌價每年降", "C", "API 牌價每年降 25%"); c_p35 = sval("API 牌價每年降", "B", "API 牌價每年降 35%")
cases = [("模型目標價（三情境加權）", tp), ("只看樂觀情境（營收取高端）", tpS[0]), ("只看保守情境（營收取低端）", tpS[2]), ("只看現金流折現", tp_dcf), ("只看同業比較（調整後）", tp_cmp),
         ("同業倍數用原算法（營收倍數中位數）", c_old), ("同業法的營收改回早一年的算法", c_ntm), ("營收只用每月淨增估計", c_m1), ("營收只用歷史同類公司估計", c_m3), ("2029、2030 年營收成長放慢為 20%、10%", c_g), ("算力成本至少占營收 58%（第三季實際）", c_fl), ("API 牌價每年降 25%（基準降 15%）", c_p25)]
c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]; c_rate = [rating(u) for u in c_up]
cross = [x for x in tv if not (need_dn < x[1] < need_up and need_dn < x[2] < need_up)]

# ───────── 年度序列 ─────────
rev = ser("圖7", "營收淨額", "Funding", "營收淨額（截頂後"); comp = ser("圖7", "算力成本（現金）", "Funding", "算力成本（現金）"); nonc = ser("圖7", "非算力成本", "Funding", "非算力成本（不含股權報酬）")
gap = ser("圖7", "差額（營收 − 全成本）", "Funding", "差額（含股權報酬"); fcf = ser("圖9", "自由現金流", "Funding", "自由現金流＝差額")
full = ser("圖7", "全成本（含股權報酬）", "Cost", "全成本（含股權報酬；現金口徑）"); cov = ser("圖7", "覆蓋率（營收 ÷ 全成本）", "Cost", "覆蓋率＝營收淨額 ÷ 全成本")
cov_new = ser("圖7", "覆蓋率（含新協議）", "Cost", "覆蓋率（含新協議）")
gross = ser("圖6", "營收總額", "Revenue", "營收總額（報導口徑"); r_sub = ser("圖6", "訂閱營收", "Revenue", "訂閱合計"); r_api = ser("圖6", "API 營收", "Revenue", "API 營收", exact=True)
fee = ser("圖6", "雲端平台抽成", "Revenue", "雲端平台抽成", exact=True); ch = ser("圖6", "雲端通路營收", "Revenue", "雲端通路營收"); ent = ser("圖6", "企業占比", "Revenue", "企業占（個人＋企業）")
sup_gw = ser("圖8", "供給 GW 合計", "Compute", "供給 GW 合計"); rd_gw = ser("圖8", "研發 GW", "Compute", "研發 GW", exact=True); inf_gw = ser("圖8", "推論 GW（截頂後）", "Compute", "推論 GW（截頂後）", exact=True); idle_gw = ser("圖8", "閒置 GW", "Compute", "閒置 GW")
c_rd = ser("圖8", "研發算力成本", "Cost", "研發算力", exact=True); c_inf = ser("圖8", "推論算力成本", "Cost", "推論算力", exact=True)
cash = ser("圖9", "年底現金", "Funding", "年底現金", exact=True); ext = ser("圖9", "累計外部資金需求", "Funding", "累計外部資金需求（命題 2）")
raised = N("圖9", "2026 年已到位融資合計", "Funding", f"E{RB('Funding', '已到位融資合計')}"); ipo = N("圖9", "2026 年上市募資", "Funding", f"E{RB('Funding', 'IPO 募資')}"); inflow = N("圖9", "2026 年計入基準的股權流入", "Funding", f"E{RB('Funding', '計入基準的股權流入')}")
trough = N("圖9", "2026–2030 年底現金最低值", "Funding", f"D{RB('Funding', '只靠已到位融資的現金谷底')}"); remain = N("圖9", "2030 年後合約剩餘承諾", "Funding", f"D{RB('Funding', '合約剩餘承諾')}")
gate = calc("圖9", "2026–2030 年自由現金流合計（基準）", sm(fcf[1:]), "Funding 自由現金流 2026–2030 相加")
rd_sh = [calc("圖8", f"研發占供給 GW {y}", a / b, "研發 GW ÷ 供給 GW") for y, a, b in zip(YL, rd_gw, sup_gw)]
api_sh = [calc("圖6", f"API 占營收總額 {y}", a / b, "API 營收 ÷ 營收總額") for y, a, b in zip(YL, r_api, gross)]
ch_sh = calc("圖6", "雲端通路占營收總額 2026", ch[1] / gross[1], "雲端通路營收 ÷ 營收總額")
def rve(rid, nm):
    j = r("RevEst", rid, exact=True); return {y: N("圖4", f"{nm} {y}", "RevEst", f"{c}{j}") for y, c in (("2027", "F"), ("2028", "G"))}
E1, E2, E3 = rve("V13", "方法一 每月淨增"), rve("V18", "方法二 客戶拆解"), rve("V19", "方法三 歷史同類公司")
j0r = k0.r("Revenue", "營收總額（報導口徑", col="B"); OLD = {y: k0.N("圖4", f"改版前的模型 {y}", "Revenue", f"{c}{j0r}") for y, c in (("2027", "F"), ("2028", "G"), ("2030", "I"))}
q4a = N("圖4", "2026 年第四季年化營收", "RevEst", f"D{r('RevEst', 'V01', exact=True)}")
top = ser("圖7", "尚未簽約的算力補足", "RevEst", "未簽約補足算力成本")
YX = next((y for y, c in zip(YL, cov) if c >= 1), None)
PY = "CDEGHIJK"; PLY = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"]
plr = lambda nm, lab, exact=False: row("表5", nm, "PL", r("PL", lab, exact=exact), PY, PLY)
p_rev = plr("營收", "營收", True); p_cogs = plr("營業成本", "營業成本"); p_gp = plr("毛利", "毛利", True); p_gm = plr("毛利率", "毛利率"); p_opx = plr("營業費用", "營業費用"); p_op = plr("營業利益", "營業利益", True); p_opm = plr("營業利益率", "營業利益率")
p_oth = plr("其他收入（淨額）", "其他收入"); p_ni = plr("稅後淨利", "稅後淨利"); p_eps = plr("每股盈餘（完全稀釋）", "EPS")
g27 = calc("表1", "營收總額年增 2027", gross[2] / gross[1] - 1, "Revenue 營收總額 2027 ÷ 2026 − 1")

# ───────── 1 命題 ─────────
intro = ("模型的命題（和 OpenAI 模型同一句）：Anthropic 每 VR 等值 GW 的年營收能否覆蓋每 GW 年全成本；若不能，缺口要多少外部資金、由誰以什麼條件提供。"
         "模型另有估值頁（現金流折現＋同業比較）。金額為十億美元；會計年度＝日曆年；歷史數字取自公開說明書。")
flips = [(nm, v, u, rt) for (nm, v), u, rt in zip(cases[1:], c_up[1:], c_rate[1:]) if rt != rate]
gapB = calc("圖1", "現價 ÷ 基準情境目標價 − 1", px / tpS[1] - 1, "現價 ÷ 情境目標價（基準）− 1"); assert tpS[2] < tpS[1] < px < tpS[0]
_ja, _jb, _jc = (r("Val", x) for x in ("情境 A", "情境 B：基準", "情境 C"))
def rev_s(j, nm): return N("圖1", f"{nm}情境 2028 年營收總額", "Val", f"E{r('Val', '營收總額（截頂後', after=j)}")
revA28, revC28 = rev_s(_ja, "樂觀"), rev_s(_jc, "保守")
ways0 = [("樂觀情境（營收取高端）", tpS[0]), ("基準情境", tpS[1]), ("保守情境（營收取低端）", tpS[2]), ("模型目標價（三情境加權）", tp)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現在的股價，相當於模型的哪一個情境？",
          f"<b>在基準與樂觀之間，靠近基準：基準情境是 {fmt(tpS[1], 0)} {UN}，現價高出 {pct(gapB, 0)}。</b>樂觀情境 {fmt(tpS[0], 0)} {UN}，保守情境只有 {fmt(tpS[2], 0)} {UN}，加權後是 {fmt(tp, 0)} {UN}，所以是{rate}。三個情境主要差在營收：2028 年樂觀 {fmt(revA28, 0)}、基準 {fmt(gross[3], 0)}、保守 {fmt(revC28, 0)} {MU}。",
          hbar_chart(ways0, UN, colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 0)}"), ml=300),
          f"每個情境的目標價＝該情境的現金流折現與調整後同業比較各半。長條顏色＝該數字對現價的評等（相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。樂觀情境的算力成本至少占營收 45%，基準 50%，保守 60%（假設）。",
          "Val 情境目標價列、結論各列。")
assert rating(U(c_old)) == rating(U(c_m1))
c1 = card("c1", "圖 1b", "關鍵假設換掉，評等會變嗎？",
          f"<b>會，而且往下比往上容易。</b>模型目標價 {fmt(tp, 0)} {UN}（{spct(up)}，{rate}）是兩個相反答案的平均：只看現金流折現是 {fmt(tp_dcf, 0)}（{rating(U(tp_dcf))}），只看同業比較是 {fmt(tp_cmp, 0)}（{rating(U(tp_cmp))}）。同業法的營收改回早一年的算法是 {fmt(c_ntm, 0)}（{rating(U(c_ntm))}）；算力成本照第三季實際占比是 {fmt(c_fl, 0)}（{rating(U(c_fl))}）；2029、2030 年成長放慢是 {fmt(c_g, 0)}（{rating(U(c_g))}）；營收只用歷史同類公司估計是 {fmt(c_m3, 0)}（{rating(U(c_m3))}）。往上看，同業倍數用原算法 {fmt(c_old, 0)}、營收只用每月淨增估計 {fmt(c_m1, 0)}，評等都是{rating(U(c_old))}。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 0)}"), ml=320)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"長條顏色＝該讀法的評等（相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。每一條只改一件事。",
          "Val 結論、情境目標價與第 7 節敏感度。")
_st = ["0", "1", "2", "3", "4", "5", "6", "7"]; _tg = [eff(s) for s in _st]
_d = [None] + [calc("表3", f"{EFF[s]['label']}：單項影響", _tg[i] - _tg[i - 1], "本步目標價 − 前一步目標價") for i, s in enumerate(_st) if i]
eff_day, eff_px = EFF["0"]["px_date"], reg(P, "表3", "逐項影響採用的收盤價", float(EFF["0"]["px"]), "anthropic/data/val_effects.csv px")
assert EFF["6"]["rating"] != rate == EFF["7"]["rating"]
assert eff_day == px_date and abs(_tg[-1] / tp - 1) < 1e-9, "逐項影響是另一天的快照，文字要改寫"
flips = sorted([(min(float(b["target_lo"]), float(b["target_hi"])), max(float(b["target_lo"]), float(b["target_hi"])), b) for b in SCAN if {b["rating_lo"], b["rating_hi"]} - {"", rate}], key=lambda x: x[0])
nscan = calc("表3b", "逐項掃描的假設數", float(len(SCAN)), "anthropic/data/input_scan.csv 列數"); nflip = calc("表3b", "會單獨改變評等的假設數", float(len(flips)), "input_scan.csv 低端或高端評等不同的列數")
_lab = lambda b, s: "—" if float(b[s]) == float(b["value"]) else f"{float(b[s]):g}".replace("-", "−")
def _tv(b, s):
    return "—" if float(b[s]) == float(b["value"]) else fmt(reg(P, "表3b", f"{b['name']} {s}：加權目標價", float(b["target_" + s]), f"anthropic/data/input_scan.csv {b['key']} target_{s}"), 0) + "（" + rspan(b["rating_" + s] or rate) + "）"
_nd = sum(1 for f in flips if f[0] < dn_short); _nu = sum(1 for f in flips if f[1] >= up_buy)
_dir = f"{_nu} 項往上變、{_nd} 項往下變。" if _nu else f"全部是往下，沒有一項能單獨把評等拉到{up_nm}。"
n3s = sum(1 for b in SCAN if b["scenarios"].startswith("三"))
t3b = tcard("t3b", "表 3b", "模型裡每一項假設都查過嗎？哪幾項會單獨改變評等？",
            f"全部 {fmt(nscan, 0)} 項假設，逐項改成低端與高端重算；<b>有 {fmt(nflip, 0)} 項會單獨改變評等</b>，{_dir}其中 {sum(1 for f in flips if f[2]['borrowed'])} 項仍借自 OpenAI 模型。",
            table(["假設", "採用值", "低端", "低端目標價", "高端", "高端目標價"], [[esc(b["name"]) + ("（借自 OpenAI 模型）" if b["borrowed"] else ""), f"{float(b['value']):g}".replace("-", "−"), _lab(b, "lo"), _tv(b, "lo"), _lab(b, "hi"), _tv(b, "hi")] for _, _, b in flips]),
            f"一次只改一項。先重算基準情境，影響超過 1% 的 {n3s} 項再把三個情境都重算；其餘項目的樂觀與保守情境沿用原值，數字是近似。部分項目只有一端，或改了沒有影響。這份清單不含估值方法與營收做法的選擇，那些見圖 1b 與圖 3。", "anthropic/data/input_scan.csv。")
t3 = tcard("t3", "表 3", "由舊模型到現在改了哪些，每一項影響多少？",
           f"舊算法換上 {eff_day} 的股價是 {fmt(_tg[0], 1)} {UN}（{EFF['0']['rating']}）。<b>最大的三項：同業法改乘 12 個月後起算一年的營收，加 {fmt(_d[7], 1)} {UN}；改同業倍數，減 {fmt(-_d[5], 1)}；改營收，加 {fmt(_d[1], 1)}。</b>成本跟著營收放大，減 {fmt(-_d[2], 1)}；SpaceX 合約改依上市文件，減 {fmt(-_d[6], 1)}；上市資料與訂閱實績的影響都不到 1 {UN}。現在是 {fmt(tp, 1)} {UN}；評等由{EFF['6']['rating']}變成{rate}，完全來自最後一項。",
           table(["依序加入", f"單項影響（{UN}）", f"目標價（{UN}）", "評等"], [[esc(EFF[s]["label"]), "—" if d is None else ("+" if d >= 0 else "−") + fmt(abs(d), 1), fmt(v, 1), rspan(EFF[s]["rating"])] for s, d, v in zip(_st, _d, _tg)]),
           "舊模型 2027 年的營收成長，沿用 OpenAI 模型的用量成長率，沒有用 Anthropic 自己已公布的數據。這是方法上的錯誤，v0.3.0 已換掉。同業倍數的改法是 v0.3.1。SpaceX 合約是 v0.3.2：舊版每月只算 12.5 億美元，那是 SpaceX 上市文件的寫法；Anthropic 較晚的上市文件寫滿載每月約 31 億，兩邊模型現在用同一個數字。同業法的時點是 v0.3.3：目標價是 12 個月後的價格，倍數就該乘那時起算一年的營收；舊版乘的是現在起算的一年，早了約一年，其他公司的模型都不是這樣算。淨現金也同時扣掉這一年模型估的燒錢。",
           "anthropic/data/val_effects.csv（三個情境都重算）。")
props = [["營收", f"⁠2025 年 {fmt(gross[0], 1)} → 2026 年 {fmt(gross[1], 1)} → 2027 年 {fmt(gross[2], 0)}（{spct(g27, 0)}）→ 2030 年 {fmt(gross[5], 0)} {MU}（總額）", "2025 年與 2026 年前九月是實績；2027、2028 年取三種估計方法的中位數（圖 4），之後往後推（假設）"],
         ["算力成本", f"⁠2026 年 {fmt(comp[1], 0)} → 2027 年 {fmt(comp[2], 0)} → 2028 年 {fmt(comp[3], 0)} → 2030 年 {fmt(comp[5], 0)} {MU}", f"以合約實付為主，下限是營收的 50%，只在 2030 年起作用（假設；第二季實際 {pct(cr_q2, 0)}、第三季 {pct(cr_q3, 0)}）。2030 年已簽合約不夠，補 {fmt(top[5], 1)}"],
         ["覆蓋率（營收 ÷ 全成本）", f"⁠2026 年 {fmt(cov[1], 2)} → 2027 年 {fmt(cov[2], 2)} → 2029 年 {fmt(cov[4], 2)} → 2030 年 {fmt(cov[5], 2)} 倍", f"{YX} 年起超過 1 倍" if YX else "到 2030 年都不到 1 倍"],
         ["資金", f"⁠2026 年股權流入 {fmt(inflow, 0)} {MU}（含上市募資 {fmt(ipo, 0)}）；2026–2030 年不需外部資金", f"年底現金最低 {fmt(trough, 0)} {MU}"],
         ["估值", f"現金流折現 {fmt(tp_dcf, 0)}、同業比較（調整後）{fmt(tp_cmp, 0)} {UN}，各半", f"同業倍數 {fmt(m_cons, 1)} 倍營收，乘 12 個月後起算一年的營收（圖 2b）"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題的答案：<b>基準情境要到 {YX} 年才付得起</b>（覆蓋率 2027 年 {fmt(cov[2], 2)}、2029 年 {fmt(cov[4], 2)}、2030 年 {fmt(cov[5], 2)} 倍）；中間的缺口由 2026 年募到的錢支應，模型期間內不需再募。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目沒有公司揭露的對應數字。", "Funding、Cost、Revenue、Val 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + c1 + t3 + t3b + t1

# ───────── 2 估值 ─────────
four = [("現金流折現", tp_dcf), ("同業比較（調整後）", tp_cmp), ("加權（主要目標價）", tp), ("同業比較（未調整，市場常用）", tp_raw)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"現金流折現 {fmt(tp_dcf, 0)}、同業比較（調整後）{fmt(tp_cmp, 0)}，各半得 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>。不打折的同業比較是 {fmt(tp_raw, 0)} {UN}（{spct(U(tp_raw), 0)}）：市場若照軟體同業的營收倍數給價，現價{"還有空間" if tp_raw > px else "也偏高"}；照現金流算，現價太高。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          f"現金流折現：折現率 {pct(wacc, 1)}；營業利益用現金口徑（算力成本＝合約實付加補足）。同業比較：五家軟體同業的企業價值 ÷ 自由現金流中位數 {fmt(m_evf, 0)} 倍，乘上 Anthropic 2030 年自由現金流率 {pct(fcfm, 0)}，等於 {fmt(m_cons, 1)} 倍營收；再乘 12 個月後起算一年的營收 {fmt(ntmS[1], 0)} {MU}（基準）。「未調整」是直接用同業營收倍數中位數 {fmt(mult, 1)} 倍。兩個方法各 50%、同業名單與倍數算法都是判斷。模型沒有市場共識目標價可對照。上市發行價 {fmt(ipo_mid, 0)} {UN}。",
          "Val 結論、第 1a、5 節。")
_pj = [j for j in range(r("Val", "PLTR", exact=True), r("Val", "DDOG", exact=True) + 1)]
peers = [(k.raw("Val", f"B{j}"), N("圖2b", f"{k.raw('Val', f'B{j}')} 企業價值 ÷ 營收", "Val", f"C{j}"), N("圖2b", f"{k.raw('Val', f'B{j}')} 自由現金流率", "Val", f"D{j}"), N("圖2b", f"{k.raw('Val', f'B{j}')} 企業價值 ÷ 自由現金流", "Val", f"G{j}")) for j in _pj]
mid = min(peers, key=lambda x: abs(x[1] - mult)); assert abs(mid[1] - mult) < 1e-9
_cw = next(p for p in peers if p[0] == "CrowdStrike")
_midf = sorted(peers, key=lambda x: x[3])[2]
c2b = card("c2b", "圖 2b", "同業倍數 " + fmt(m_cons, 0) + " 倍營收是怎麼來的？",
           f"<b>每家同業用自己的倍數配自己的獲利率。</b>五家的企業價值 ÷ 自由現金流，中位數是 {fmt(m_evf, 0)} 倍；乘上本公司 2030 年 {pct(fcfm, 0)} 的自由現金流率，等於 {fmt(m_cons, 1)} 倍營收。原算法用 {fmt(mult, 1)} 倍，是 {mid[0]} 的倍數，它自己的自由現金流率只有 {pct(mid[2], 0)}，卻拿另一個中位數 {pct(peer_fcf, 0)} 來比獲利能力，所以沒有打折。用原算法目標價是 {fmt(c_old, 0)}，用現在的算法是 {fmt(tp, 0)} {UN}。<b>新算法也不穩：</b>五家由 {fmt(min(p[3] for p in peers), 0)} 到 {fmt(max(p[3] for p in peers), 0)} 倍，中位數就是 {_midf[0]} 一家。",
           hbar_chart([(a, b) for a, b, _, _ in peers] + [("原算法", mult), ("模型採用", m_cons)], "倍", colors=["#9aa0a6"] * len(peers) + [C[1], C[0]], ml=200)
           + fold(table(["公司", "企業價值 ÷ 營收", "自由現金流率", "企業價值 ÷ 自由現金流"], [[a, f"{fmt(b, 1)} 倍", pct(c, 0), f"{fmt(d, 0)} 倍"] for a, b, c, d in peers]), "展開五家同業的數字"),
           f"倍數的分母是同業現在起算 12 個月的營收，自由現金流率是過去 12 個月。倍數乘的是 Anthropic 12 個月後起算一年的營收（基準 {fmt(ntmS[1], 0)} {MU}；現在起算的一年是 {fmt(ntm0, 0)}），因為目標價是 12 個月後的價格；這是 2026-12-31 改成和其他模型一致的做法。用哪種算法是判斷題，2026-12-24 決定改用現在的算法，理由是同一家公司的倍數要配自己的獲利率；反面的證據是 CrowdStrike 自己就是約 {fmt(_cw[1], 0)} 倍配 {pct(_cw[2], 0)}。現在的算法用本公司 2030 年的獲利率配 2028 年前後的營收，獲利率還沒做到，偏樂觀。", "Val 第 1a、5 節。")
t2 = tcard("t2", "表 2", "三個情境各值多少？",
           f"樂觀 {fmt(tpS[0], 0)}、<b>基準 {fmt(tpS[1], 0)}</b>、保守 {fmt(tpS[2], 0)} {UN}，差到十倍以上。保守情境到 2030 年還沒有自由現金流，兩個方法都退到每股淨現金 {fmt(ncps, 1)} {UN}附近。基準情境的永續價值占企業價值 {pct(tvS[1], 0)}。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS], ["相對現價"] + [spct(v, 0) for v in relS], [f"現金流折現每股（{UN}）"] + [fmt(v, 1) for v in dcfS], [f"調整後同業比較每股（{UN}）"] + [fmt(v, 1) for v in cmpS],
                                    ["採用的營收倍數"] + [fmt(v, 1) for v in multS], [f"現金流折現企業價值（{MU}）"] + [fmt(v, 0) for v in evS], [f"12 個月後起算一年的營收總額（{MU}）"] + [fmt(v, 0) for v in ntmS]]),
           f"情境權重 25%／50%／25%（假設）。評價股數 {fmt(shares, 1)} 十億股（含選擇權、限制型股票、Amazon 可轉換票據等）；淨現金 {fmt(netcash, 0)} {MU}（含上市募資）。", "Val 第 2、5 節。")
sec2 = sec("s2", "2　估值", "四個目標價對現價。") + c2 + c2b + t2

# ───────── 3 敏感度 ─────────
f2 = lambda x: spct(x[2]) if abs(x[1]) < 1e-9 else spct(x[1]) if abs(x[2]) < 1e-9 else "／".join(spct(v) for v in x[1:])
cross_txt = (f"單項就會過線的有 {len(cross)} 項：" + "、".join(re.split("（", x[0])[0] for x in cross) + "。") if cross else "表上的單項沒有一項單獨過線。"
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"影響最大的是{nz[0][0]}（{f2(nz[0])}），其次{nz[1][0]}（{f2(nz[1])}）、{nz[2][0]}（{f2(nz[2])}）。評等邊界：往上到{up_nm}要 {fmt(up_buy, 0)} {UN}（目標價多 {pct(need_up, 1)}）；往下到{dn_nm}是 {fmt(dn_short, 0)} {UN}（少 {pct(-need_dn, 1)}）。{cross_txt}",
          tornado(nz[:10]),
          f"每一列是模型換掉該項輸入後整本重算的加權目標價相對基準的變動；共 {len(tv)} 項，圖上是有變動的前 {min(10, len(nz))} 項。括號內依序是低值／高值設定的結果，不代表目標價的低與高；只有單邊設定的項目只列一個數。營收與成本類的項目，三個情境都一起重算。「舊的營收做法」這一列保留新的上市與訂閱資料，所以和表 3 第一列（完整的舊算法）不是同一個數字。這張圖的項目和表 3b 的 {fmt(nscan, 0)} 項是兩份清單，部分重疊。",
          "Val 第 7 節敏感度表。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
R = lambda lab: f"B{r('RevDCF', lab)}"
ev_x = N("表4", "所需企業價值 ÷ 模型", "RevDCF", R("EV 需為模型的倍數")); i_w = N("表4", "現價隱含的折現率", "RevDCF", R("現價隱含的 WACC")); i_s = N("表4", "現價隱含的營收倍數", "RevDCF", R("現價隱含的營收倍數（模型＝1）"))
i_rev = N("表4", "現價隱含的 2030 營收淨額", "RevDCF", R("現價隱含的 2030 營收淨額")); m_rev = N("表4", "模型 2030 營收淨額", "RevDCF", R("模型：2030 營收淨額")); i_m = N("表4", "現價隱含的終值期營業利益率", "RevDCF", R("現價隱含的終值期營業利益率"))
m_m = N("表4", "模型 2033 年營業利益率", "RevDCF", R("模型：2033 年營業利益率")); i_mult = N("表4", "現價隱含的營收倍數（企業價值 ÷ 12 個月後起算一年的營收）", "RevDCF", R("現價隱含的 EV／未來 12 個月營收倍數")); a_mult = N("表4", "模型調整後倍數", "RevDCF", R("模型：調整後倍數"))
# 反向 DCF 是否有解（2026-12-21）：折現率停在搜尋下界、或利益率超過 100%，都不能當成「要變成多少」印出
w_ok = i_w - N("表4", "折現率搜尋下界", "RevDCF", f"B{r('RevDCF', '次', exact=True) + 1}") > 1e-6; m_ok = i_m <= 1
t_m = f"2033 年營業利益率由 {pct(m_m, 0)} 升到 {pct(i_m, 0)}" + ("" if m_ok else "（超過 100%，不可能）")
t_w = f"折現率由 {pct(wacc, 1)} 降到 {pct(i_w, 1)}" if w_ok else f"折現率降到 {pct(i_w, 1)}（接近永續成長率）仍撐不起，這一項無解"
t4 = card("t4", "表 4", "股價要成立，哪一項要變成多少？",
          f"照現金流折現，現價隱含的企業價值是基準情境的 <b>{fmt(ev_x, 1)} 倍</b>。三選一：2027–2033 年營收是模型的 {fmt(i_s, 1)} 倍（2030 年營收淨額 {fmt(i_rev, 0)} 對 {fmt(m_rev, 0)} {MU}），或{t_m}，或{t_w}。照同業比較：現價要 {fmt(i_mult, 1)} 倍營收，{"低於" if i_mult < a_mult else "略高於" if i_mult < a_mult * 1.1 else "高於"}模型採用的 {fmt(a_mult, 1)} 倍。",
          table(["一次只動一項", "模型基準", "現價隱含"], [["2027–2033 年營收規模", "1 倍", f"{fmt(i_s, 2)} 倍"], ["2033 年營業利益率", pct(m_m, 1), pct(i_m, 1) + ("" if m_ok else "（不可能）")], ["折現率", pct(wacc, 1), pct(i_w, 1) if w_ok else "無解"], ["企業價值 ÷ 12 個月後起算一年的營收", f"{fmt(a_mult, 1)} 倍（模型採用）", f"{fmt(i_mult, 1)} 倍"]]),
          "前三列只看現金流折現、只看基準情境；第四列只看同業比較。反解值不是評等門檻。", "RevDCF 各節。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
pr = lambda vals, d=1, p=False: [("—" if v is None else pct(v, 0) if p else fmt(v, d)) for v in vals]
YP = next(y for y, v in zip(PLY[4:], p_op[4:]) if v > 0); assert min(p_op[3:]) in p_op[4:6] and max(p_op[4:6]) < p_op[3]
c5 = card("c5", "圖 5", "賺不賺錢？虧損往哪裡走？",
          f"<b>營業面 2027、2028 年虧最多，{YP} 年轉正。</b>營業利益 2026 年 {fmt(p_op[3], 0)} → 2027 年 {fmt(p_op[4], 0)} → 2028 年 {fmt(p_op[5], 0)} → 2029 年 {fmt(p_op[6], 0)} → 2030 年 <b>{fmt(p_op[7], 0)} {MU}</b>。每股盈餘 2026 年 {fmt(p_eps[3], 2)}、2028 年 {fmt(p_eps[5], 2)}、2030 年 {fmt(p_eps[7], 2)} {UN}。",
          bar_chart(PLY[2:], [{"name": "營收（總額）", "y": p_rev[2:], "color": C[0]}, {"name": "營業利益", "y": p_op[2:], "color": C[7]}], MU, split=1),
          f"美國一般公認會計原則（GAAP）。2025、2026 年的稅後淨損（{fmt(p_ni[2], 0)}、{fmt(p_ni[3], 0)} {MU}）遠大於營業損失，差在業外（{fmt(p_oth[2], 0)}、{fmt(p_oth[3], 0)}；模型融資頁對 2025 年的註記：可轉換融資重估等非現金會計費用），所以圖上畫營業利益。預測年的營業利益等於命題的差額（算力成本用現金口徑：合約實付加尚未簽約的補足）。只有基準情境有完整損益表。",
          "PL 第 7–20 列。")
fy = ["", "", "", " 預估", " 預估", " 預估", " 預估", " 預估"]
t5 = tcard("t5", "表 5", "標準損益表（GAAP；2023–2025 年實績，2026–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(p_rev[2], 1)} → 2026 年 {fmt(p_rev[3], 1)} → 2028 年 {fmt(p_rev[5], 0)} {MU}；毛利率 2026 年 {pct(p_gm[3], 0)}、2028 年 {pct(p_gm[5], 0)}；營業利益率 2026 年 {pct(p_opm[3], 0)}、2027 年 {pct(p_opm[4], 0)}、2030 年 {pct(p_opm[7], 0)}。",
           table([MU] + [y + f for y, f in zip(PLY, fy)], [["營收"] + pr(p_rev), ["營業成本"] + pr(p_cogs), ["毛利"] + pr(p_gp), ["　毛利率"] + pr(p_gm, p=True), ["營業費用"] + pr(p_opx), ["營業利益"] + pr(p_op), ["　營業利益率"] + pr(p_opm, p=True),
                  ["其他收入（淨額）"] + pr(p_oth), ["稅後淨利"] + pr(p_ni), [f"每股盈餘（{UN}）"] + pr(p_eps, 2)]),
           "2026 年＝前九月實績＋第四季模型。預測年的營業成本＝推論用的算力成本；研發（訓練）用與閒置的算力列在營業費用。每股盈餘的分母前後不同：歷史年是轉換前的加權股數，預測年是上市後的評價股數，不宜直接比較。", "PL 第 4–20 列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
assert abs(E2["2028"] / gross[3] - 1) < 1e-9
assert 0.75 < api_sh[1] < 0.85
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"<b>約八成是 API。</b>2026 年營收總額 {fmt(gross[1], 1)} {MU}裡，API {fmt(r_api[1], 1)}（{pct(api_sh[1], 0)}）、訂閱 {fmt(r_sub[1], 1)}；企業客戶占 {pct(ent[1], 0)}。到 2030 年 API {fmt(r_api[5], 0)}、訂閱 {fmt(r_sub[5], 0)} {MU}。約 {pct(ch_sh, 0)} 的營收經雲端平台（AWS、Google）賣出，平台抽成 2026 年 {fmt(fee[1], 1)}、2030 年 {fmt(fee[5], 0)} {MU}。",
          bar_chart(YL, [{"name": "API", "y": r_api, "color": C[1]}, {"name": "訂閱", "y": r_sub, "color": C[0]}], MU, stacked=True, split=1)
          + fold(table([MU] + YL, [["API"] + pr(r_api), ["訂閱"] + pr(r_sub), ["營收總額"] + pr(gross), ["雲端平台抽成"] + pr(fee), ["營收淨額"] + pr(rev)]), "展開分項營收表"),
          "2025 年對認列營收校準；2026 年＝前三季實際＋第四季由 10 月底年化營收推。2027 年起先估營收總額（圖 4），API＝總額扣掉訂閱與其他；訂閱＝各方案人數 × 實收月費，2027 年起的人數成長是假設。營收淨額＝總額 − 雲端平台抽成（命題與現金流用淨額）。",
          "Revenue 第六至九節。")
_best = sorted([E1["2027"], E2["2027"], E3["2027"]])[1]; assert abs(_best / gross[2] - 1) < 1e-9
_q = calc("圖4", "2027 年營收 ÷ 2026 年第四季年化", gross[2] / q4a, "營收總額 2027 ÷ 第四季年化"); _qo = calc("圖4", "舊模型 2027 年營收 ÷ 2026 年第四季年化", OLD["2027"] / q4a, "舊模型營收總額 2027 ÷ 第四季年化")
c4 = card("c4", "圖 4", "2027、2028 年的營收怎麼估？",
          f"<b>三種方法各估一次，取中間那個（兩年、三個情境都剛好是客戶拆解）：2027 年 {fmt(gross[2], 0)}、2028 年 {fmt(gross[3], 0)} {MU}。</b>2027 年是 2026 年第四季年化營收（{fmt(q4a, 0)}）的 {fmt(_q, 2)} 倍；舊模型的 {fmt(OLD['2027'], 0)} 只有 {fmt(_qo, 2)} 倍，等於假設成長幾乎停下來。三種方法 2028 年由 {fmt(E3['2028'], 0)} 到 {fmt(E1['2028'], 0)}，差距很大，營收仍是這個模型最不確定的地方。",
          bar_chart(["2027", "2028"], [{"name": "每月淨增", "y": [E1["2027"], E1["2028"]], "color": C[0]}, {"name": "客戶拆解（採用）", "y": [E2["2027"], E2["2028"]], "color": C[1]}, {"name": "歷史同類公司", "y": [E3["2027"], E3["2028"]], "color": C[2]}, {"name": "改版前的模型", "y": [OLD["2027"], OLD["2028"]], "color": "#9aa0a6"}], MU),
          "每月淨增：依 2026 年 7–11 月年化營收每月增加的金額往後推（部分月份是媒體與第三方估計）。客戶拆解：前五大客戶、年付 10 萬美元以上客戶（家數 × 每家支出）、其餘，起點來自招股說明書，成長（每季新增客戶數、每家支出）是假設。歷史同類公司：美國上市公司中，單季成長速度相近者，次年實際成長的中位數；多數是疫後復甦、能源與併購公司，可比性弱。客戶拆解在兩年都是中位數，所以等於採用值。",
          "RevEst；Inputs（re_ 開頭）；改版前＝模型 v0.2.6。")
sec6 = sec("s6", "6　驅動因子（含分項營收推導）") + c4 + c6

# ───────── 7 專屬 ─────────
assert min(cov[1:]) == cov[2]
c7 = card("c7", "圖 7", "核心問題：營收付得起全部成本嗎？",
          f"<b>{YX} 年起才付得起；2027 年最低。</b>每 1 元全成本對應的營收：2026 年 {fmt(cov[1], 2)} → 2027 年 {fmt(cov[2], 2)} → 2028 年 {fmt(cov[3], 2)} → 2029 年 {fmt(cov[4], 2)} → 2030 年 <b>{fmt(cov[5], 2)}</b> 元。2027 年營收翻倍仍沒改善，因為合約算力大量到位：算力成本 2026 年 {fmt(comp[1], 0)} → 2027 年 {fmt(comp[2], 0)} {MU}。",
          line_chart(YL[1:], [{"name": "覆蓋率（營收 ÷ 全成本）", "y": cov[1:], "color": C[0], "label_pts": [0, 1, 2, 3, 4]}, {"name": "打平＝1", "y": [1] * 5, "color": "#9aa0a6", "dash": True}], "倍", ymin=0),
          f"全成本＝算力成本（合約實付＋尚未簽約的補足）＋非算力成本＋股權報酬；營收用淨額。把模型另列的新協議算進去，2030 年覆蓋率是 {fmt(cov_new[5], 2)} 倍（基準 {fmt(cov[5], 2)}）。這是基準情境；保守情境到 2030 年營業利益仍為負（模型估值頁）。",
          "Cost 命題表；Funding。")
assert min(rd_sh[2:5]) > 0.5 > rd_sh[1] and inf_gw[5] > rd_gw[5]
c8 = card("c8", "圖 8", "這一檔的「量」：算力用在哪裡？",
          f"<b>2027–2029 年多數拿去研發（訓練），2030 年換成服務客戶較多。</b>供給 2026 年 {fmt(sup_gw[1], 1)} → 2027 年 {fmt(sup_gw[2], 1)} → 2028 年 {fmt(sup_gw[3], 1)} GW（之後持平略降），研發占 {pct(rd_sh[1], 0)} → {pct(rd_sh[2], 0)} → {pct(rd_sh[3], 0)} → {pct(rd_sh[4], 0)} → 2030 年 {pct(rd_sh[5], 0)}。推論（服務客戶）2030 年用 {fmt(inf_gw[5], 1)} GW。",
          bar_chart(YL, [{"name": "推論（服務客戶）", "y": inf_gw, "color": C[0]}, {"name": "研發（訓練）", "y": rd_gw, "color": C[1]}, {"name": "閒置", "y": idle_gw, "color": "#c9cdd2"}], "GW", stacked=True, split=1),
          f"GW 是實體 IT 電力口徑；供給由逐筆合約推。研發 GW 在模型裡是餘額（供給扣掉閒置與推論），所以合約簽多少、研發就多少。研發算力成本 2028 年 {fmt(c_rd[3], 0)}、2030 年 {fmt(c_rd[5], 0)}；推論 2030 年 {fmt(c_inf[5], 0)} {MU}。",
          "Compute 第六、十一節；Cost 第六節。")
assert gate > 0
oa_in = calc("圖9", "超額配售淨額", inflow - raised - ipo, "計入基準的股權流入 − 已到位融資 − 上市募資")
c9 = card("c9", "圖 9", "錢夠不夠？",
          f"<b>夠。</b>2026 年股權流入 {fmt(inflow, 0)} {MU}（私募 {fmt(raised, 0)}＋上市與同步私募 {fmt(ipo, 0)}＋超額配售 {fmt(oa_in, 0)}），年底現金 {fmt(cash[1], 0)}；2027、2028 年各燒 {fmt(-fcf[2], 0)}、{fmt(-fcf[3], 0)}，現金最低到 {fmt(trough, 0)}，2029 年起回升。2026–2030 年自由現金流合計 {fmt(gate, 0)} {MU}。",
          bar_chart(YL[1:], [{"name": "自由現金流", "y": fcf[1:], "color": C[7]}, {"name": "年底現金", "y": cash[1:], "color": C[0]}], MU),
          f"自由現金流＝營收淨額 − 算力成本 − 非算力成本（股權報酬不付現）。五年合計為正，通過本專案的收支關卡。模型期間內不需外部資金；2030 年後還有合約剩餘承諾 {fmt(remain, 0)} {MU}。",
          "Funding 第一至四節。")
sec7 = sec("s7", "7　Anthropic 專屬：覆蓋率、算力與現金") + c7 + c8 + c9

# ───────── 8 對帳 ─────────
CA = lambda lab: r("Coord", lab)
ms26 = N("表6", "2026 年里程碑推估", "Revenue", f"E{RB('Revenue', '2026 里程碑推估')}"); msd = N("表6", "模型 ÷ 里程碑推估 − 1", "Revenue", f"E{RB('Revenue', '2026 模型總額 ÷ 里程碑推估')}")
jr = CA("營收（GAAP；總額"); a9 = N("表6", "公司實績：2026 年前九月營收", "Coord", f"C{jr}"); l9 = N("表6", "層級隱含：同期營收", "Coord", f"D{jr}"); d9 = N("表6", "差距", "Coord", f"E{jr}")
jg = CA("配置給 Anthropic 的 GW 合計"); w26 = N("表6", "資料中心層配置（2026 年底）", "Coord", f"D{jg}"); jrp = CA("Wattonomics 報導值"); rp26 = N("表6", "報導值（2026 年底）", "Coord", f"D{jrp}")
ye26 = N("表6", "模型 2026 年底 GW 近似（本年＋次年年均供給）÷ 2", "Compute", "E173"); wavg26 = N("表6", "資料中心層配置（2026 年平均）", "Coord", "D39")
assert abs(ye26 - (sup_gw[1] + sup_gw[2]) / 2) < 0.05, (ye26, sup_gw[:3])
wt_ver = S("表6", "Wattonomics 快照版本", "Coord", f"C{CA('Wattonomics 快照（')}")
t6 = tcard("t6", "表 6", "模型和實績、和各層對得起來嗎？",
           f"營收：模型 2026 年 {fmt(gross[1], 1)} {MU}，比用年底年化營收推的里程碑值 {fmt(ms26, 1)} 低 {pct(-msd, 0)}。層級由 GW 推出的前九月營收是 {fmt(l9, 1)}，公司實績 {fmt(a9, 1)}（差 {spct(d9, 0)}；兩邊口徑不同，模型判為時差、只當量級檢驗，不開對帳單）。量：資料中心層配置給 Anthropic 的 2026 年底算力 {fmt(w26, 1)} GW，第三方報導的目標值 {fmt(rp26, 0)} GW（不是實績）；同用年底口徑，模型 2026 年底約 {fmt(ye26, 1)} GW（本年與次年年均供給的平均），<b>比報導目標高 {pct(ye26 / rp26 - 1, 0)}</b>，模型檢查頁也列為提示；模型 2026 年平均供給 {fmt(sup_gw[1], 1)} GW，對資料中心層年平均 {fmt(wavg26, 1)} GW。",
           table(["對照項目", "本模型／公司", "對照值", "說明"], [[f"2026 年營收總額（{MU}）", fmt(gross[1], 1), fmt(ms26, 1), "對照值＝上半年實際＋下半年由年化營收里程碑推"], [f"2026 年前九月營收（{MU}）", fmt(a9, 1), fmt(l9, 1), "公司實績對層級由 GW 推出的隱含值"],
                  ["2026 年底算力（GW）", fmt(ye26, 1), f"{fmt(w26, 1)}／{fmt(rp26, 0)}", "模型年底近似對資料中心層配置（年底）／報導值（年底）"], ["2026 年平均算力（GW）", fmt(sup_gw[1], 1), fmt(wavg26, 1), "模型年均供給對資料中心層年平均"]], num_from=9),
           f"模型沒有市場共識可對（剛上市）。資料中心層快照是 {esc(wt_ver.split('｜')[0])}（較舊）；模型的供給 GW 口徑（合約推、年度）和年底配置值不同，只作量級對照。Wattonomics 現行版（v0.5.3）的 GW 這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。",
           "Revenue 對照段；Coord C、D 節；Compute。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
je = r("Checks", "CHK_Errors", exact=True); nerr = N("表7", "檢查頁錯誤數", "Checks", f"C{je}"); nwarn = N("表7", "檢查頁提示數", "Checks", f"C{r('Checks', 'CHK_Warnings', exact=True)}")
px2, px2_date = latest_px(P, "ANT")
if px2_date < px_date:       # 每週價格檔還沒更新到模型用的收盤日：改列模型採用的收盤
    px2, px2_date = px, px_date
t7 = tcard("t7", "表 7", "模型自己的檢查都通過嗎？這份資料多新？",
           f"模型版本 {ver}（2026-12-31）；檢查頁錯誤 {fmt(nerr, 0)} 項、提示 {fmt(nwarn, 0)} 項。<b>股價是 {px_date} 的 {fmt(px, 2)} {UN}</b>；2026-12-21 起接入每週換價。",
           table(["項目", "狀態"], [["模型版本", ver], ["檢查頁", f"錯誤 {fmt(nerr, 0)}／提示 {fmt(nwarn, 0)}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 2)} {UN}"], ["最新收盤", f"{px2_date} {fmt(px2, 2)} {UN}"], ["資料中心層快照", esc(wt_ver)], ["實績", "到 2026 年前九月"]]),
           "提示（WARN）不計入錯誤數。", "Checks；Val；Coord；收盤見 markets/prices/。")
assert px2 is not None, "價格檔沒有 ANT"
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>評等邊界</b>：往上到{up_nm}要 {fmt(up_buy, 0)} {UN}（目標價多 {pct(need_up, 1)}）；往下到{dn_nm}是 {fmt(dn_short, 0)} {UN}（少 {pct(-need_dn, 1)}）。單項就會過線的見圖 1b、表 3b。",
    f"<b>營收</b>：走樂觀情境是 {fmt(tpS[0], 0)} {UN}（{c_rate[1]}），走保守情境是 {fmt(tpS[2], 0)}（{c_rate[2]}）。最直接的訊號是每季營收：2027 年基準 {fmt(gross[2], 0)} {MU}。",
    f"<b>市場用哪種算法</b>：照軟體同業的營收倍數不打折是 {fmt(tp_raw, 0)} {UN}；只照現金流是 {fmt(tp_dcf, 0)}；同業倍數改回原算法，加權是 {fmt(c_old, 0)}（{rating(U(c_old))}）。",
    "<b>每季可觀察</b>：季報營收與年化營收、雲端平台抽成、算力合約的新簽與付款時程、自由現金流。"])
pend = box("等決定或等資料的地方", [
    f"<b>其他借自 OpenAI 模型的假設。</b>共 {sum(1 for b in SCAN if b['borrowed'])} 項仍在模型裡，其中會單獨改變評等的有 {sum(1 for f in flips if f[2]['borrowed'])} 項（表 3b）；之後逐項換成公司自己的數據。",
    f"<b>2026 年營收。</b>模型比里程碑推估低 {pct(-msd, 0)}；等第四季財報對準。",
    "<b>資料中心層。</b>Wattonomics 現行版（v0.5.3）的 GW 還沒讀進這個模型，協調頁仍是舊快照。"], cls="pend")
limits = box("模型的已知限制", [
    "2027 年以後的營收、成本占比與合約付款時程都是假設。招股說明書沒有長期毛利率或算力占比目標。",
    f"API 牌價每年降 15% 是假設。降價越快，同樣的營收要用越多算力；每年降 25% 時 2030 年已簽算力不夠，目標價變 {fmt(c_p25, 0)} {UN}，降 35% 時是 {fmt(c_p35, 0)}。模型的每單位算力產出只隨硬體進步，沒有計入軟體效率的進步，所以這個影響偏大。",
    "2029、2030 年沒有獨立證據，只是把 2028 年照每月淨增法的年增率往後推。",
    "研發算力是餘額：模型假設簽下的算力都會用掉。",
    "非算力營運費用占營收的比例由 2026 年第三季實際約 18% 逐年降到 2030 年約 10%，是沿用舊版的假設，偏樂觀。",
    f"估值頁的營業利益用現金口徑，不是財報的折舊口徑；永續價值占基準企業價值 {pct(tvS[1], 0)}。",
    "剛上市，沒有歷史倍數可對；同業是五家軟體公司，不是模型公司。",
    "本模型與本頁由 Claude 製作。Claude 是 Anthropic 的產品，有利害關係；模型裡的判斷請特別留意。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

# ───────── 橫幅、重點觀察 ─────────
crm = [None if i == 0 else calc("重點觀察", f"算力成本占營收 {y}", c / g, "算力成本（現金）÷ 營收總額") for i, (y, c, g) in enumerate(zip(YL, comp, gross))]
revx = calc("重點觀察", "樂觀情境 2028 年營收 ÷ 2026 年營收", revA28 / gross[1], "營收總額（樂觀）2028 ÷ 2026")
q4p = calc("重點觀察", "2026 年收支隱含的第四季年化營收", (gross[1] - a9) * 4, "（2026 年營收總額 − 前九月實績）× 4")
banner = (f"<p>Anthropic 收盤 {fmt(px, 2)} {UN}（{px_date}），加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。這是兩個相反答案的平均：現金流折現只值 {fmt(tp_dcf, 0)}，同業比較值 {fmt(tp_cmp, 0)}。"
          f"兩者差四倍，所以這個{rate}把握不高。</p>")
assert 3.5 < tp_cmp / tp_dcf < 4.5
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} {UN}，相對現價 {spct(up)}。目標價再少 {pct(-need_dn, 0)}（{fmt(dn_short, 0)} {UN}）變{dn_nm}，多 {pct(need_up, 0)}（{fmt(up_buy, 0)}）變{up_nm}。",
       f"<b>為什麼是{rate}：</b>兩個方法答案相反。照現金流折現只值 {fmt(tp_dcf, 0)} {UN}，營收要是基準情境的 {fmt(i_s, 1)} 倍，現價才成立；照軟體同業的估值，12 個月後值 {fmt(tp_cmp, 0)}。現價比基準情境高 {pct(gapB, 0)}。",
       f"<b>這次為什麼由{EFF['6']['rating']}變{rate}：</b>公司的估計沒有變。同業倍數原本乘現在起算一年的營收，改乘 12 個月後起算一年的營收（{fmt(ntm0, 0)} → {fmt(ntmS[1], 0)} {MU}），和其他公司的模型一致，加 {fmt(_d[7], 0)} {UN}。",
       f"<b>最弱的一環：同業倍數。</b>用 {fmt(m_cons, 0)} 倍營收，中位數等於 {_midf[0]} 一家，而且先給了 2030 年才做得到的獲利率。",
       f"<b>最需要觀察：</b>第四季營收（2027 年的估計以年化 {fmt(q4a, 0)} {MU}為起點；2026 年收支較保守，隱含年化 {fmt(q4p, 0)}）；算力成本占營收的比例（第三季 {pct(cr_q3, 0)}；模型 2027 年 {pct(crm[2], 0)}、2028 年 {pct(crm[3], 0)}、2029 年 {pct(crm[4], 0)}，2030 年落到下限 50%）；API 降價速度；年付 10 萬美元以上客戶每季新增家數。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價（模型用）", fmt(px, 2), UN, f"{px_date} 收盤"), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, spct(U(tp_dcf), 0)),
         ("同業比較（調整後）", fmt(tp_cmp, 0), UN, spct(U(tp_cmp), 0)), ("樂觀／保守情境", f"{fmt(tpS[0], 0)}／{fmt(tpS[2], 0)}", UN, "主要差在營收"), ("2030 年覆蓋率", fmt(cov[5], 2), "倍", "營收 ÷ 全成本")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v3.3（2026-12-31 隨模型 v0.3.3 重出；同業法改乘 12 個月後起算一年的營收）｜模型 {ver}｜現價日 {px_date}｜金額：十億美元；股價：美元"
foot = (f"資料：{k.wb.rel}（收支模型計算程式的輸出）、anthropic/data 的逐項影響與掃描結果、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，不是手寫，只有少數設定值（例如算力成本下限 45%／50%／60%、敏感度的設定）直接寫在文字裡；標「本頁計算」者為讀出後的加減乘除。Claude 是 Anthropic 的產品，有利害關係。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("Anthropic 個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
