"""Anthropic 個股閱讀頁 v1.0（從底層資料重做）。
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
ipo_mid = N("表2", "發行價（區間中點）", "Val", f"C{V('發行價 ipo_px')}")
wacc = N("表2", "折現率", "Val", f"C{V('WACC＝')}"); mult = N("表2", "同業倍數中位數", "Val", f"C{V('同業 EV／遠期營收中位數')}"); peer_fcf = N("表2", "同業自由現金流率中位數", "Val", f"C{V('同業 TTM FCF 利益率中位數')}")
shares = N("表2", "評價股數（十億股）", "Val", f"C{V('評價股數合計')}"); netcash = N("表2", "淨現金", "Val", f"C{V('淨現金＝')}"); ncps = N("表2", "淨現金每股", "Val", f"D{V('下限：淨現金每股')}")
mcap = N("表2", "股權市值", "Val", f"C{V('股權市值 E')}")
tpS = row("表2", "情境目標價", "Val", V("情境目標價＝"), "CDE", SC); dcfS = row("表2", "現金流折現每股", "Val", V("DCF 每股價值（目標時點）"), "CDE", SC)
cmpS = row("表2", "調整後同業比較每股", "Val", V("調整後 Comparable 每股"), "CDE", SC); adjS = row("表2", "調整係數", "Val", V("調整係數＝"), "CDE", SC)
evS = row("表2", "企業價值", "Val", V("企業價值 EV"), "CDE", SC); tvS = row("表2", "終值占企業價值", "Val", V("終值占 EV（"), "CDE", SC); ntmS = row("表2", "未來 12 個月營收總額", "Val", V("NTM 營收總額"), "CDE", SC)
relS = [calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1") for s, v in zip(SC, tpS)]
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
NMAP = (("Comparable 不調整", "同業比較不依獲利能力打折"), ("Amazon 滾存可轉換票據", "Amazon 可轉換票據不計入股數"), ("延伸期 EBIT 利益率加碼", "2031–2033 年營業利益率加碼 5／10 個百分點"), ("延伸期 2033 營收年增", "2033 年營收年增 5%／15%"),
        ("首次公益發行", "首次公益發行的股數不計"), ("捐贈配對已歸屬義務", "捐贈配對義務的股數不計"), ("WACC ±1pt", "折現率加／減 1 個百分點"), ("β 1.6／1.0", "貝他值 1.6／1.0"), ("ERP 6%／4%", "股權風險溢酬 6%／4%"),
        ("2026Q4 營收：10 月取均值", "2026 年第四季營收改用 10 月均值"), ("NTM 營收舊讀法", "未來 12 個月營收改舊讀法"))
def short(a):
    for x, y in NMAP:
        if a.startswith(x):
            return y
    a = a.split("（")[0].strip()
    for x, y in (("Comparable", "同業比較"), ("RONIC＝WACC＋5pt", "永續期新投資報酬高於折現率 5 個百分點"), ("WACC", "折現率"), ("EBIT 利益率", "營業利益率"), ("β", "貝他值"), ("ERP", "股權風險溢酬"), ("NTM 營收舊讀法 0.25 × FY2026 ＋ 0.75 × FY2027", "未來 12 個月營收改舊讀法"),
                 ("NOL", "虧損扣抵"), ("EBIT", "營業利益"), ("2026Q4", "2026 年第四季")):
        a = a.replace(x, y)
    return a
for j in range(j0 + 1, j1):
    a = k.raw("Val", f"A{j}")
    if isinstance(a, str) and isinstance(k.raw("Val", f"F{j}"), float):
        nm = short(a)
        lo = N("圖3", f"{nm} 低值：相對基準", "Val", f"F{j}"); hi = N("圖3", f"{nm} 高值：相對基準", "Val", f"G{j}")
        tv.append((nm, lo, hi)); sv[a] = j
nz = sorted([x for x in tv if max(abs(x[1]), abs(x[2])) > 1e-9], key=lambda x: -max(abs(x[1]), abs(x[2])))
def sval(key, col, nm):
    j = next(v for kk, v in sv.items() if kk.startswith(key))
    return N("圖1", nm + " 的加權目標價", "Val", f"{col}{j}")
c_raw = sval("Comparable 不調整", "C", "同業比較不打折"); c_wlo = sval("WACC ±1pt", "B", "折現率加 1 個百分點"); c_amz = sval("Amazon 滾存可轉換票據", "C", "Amazon 可轉換票據不計股數")
cases = [("模型目標價（三情境加權）", tp), ("量：只看樂觀情境（API 任務數成長取高端）", tpS[0]), ("量：只看保守情境（API 任務數成長取低端）", tpS[2]), ("只看現金流折現", tp_dcf), ("只看同業比較（調整後）", tp_cmp),
         ("加權目標價：同業比較不依獲利能力打折", c_raw), ("加權目標價：折現率加 1 個百分點", c_wlo)]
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
gapB = calc("圖1", "現價 ÷ 基準情境目標價 − 1", px / tpS[1] - 1, "現價 ÷ 情境目標價（基準）− 1"); gapA = calc("圖1", "1 − 現價 ÷ 樂觀情境目標價", 1 - px / tpS[0], "1 − 現價 ÷ 情境目標價（樂觀）")
assert tpS[2] < tpS[1] < px < tpS[0]
ways0 = [("樂觀情境（API 需求成長取高端）", tpS[0]), ("基準情境", tpS[1]), ("保守情境（API 需求成長取低端）", tpS[2]), ("模型目標價（三情境加權）", tp)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現在的股價，相當於模型的哪一個情境？",
          f"<b>落在基準與樂觀之間：比基準情境的 {fmt(tpS[1], 0)} {UN}高 {pct(gapB, 0)}，比樂觀情境的 {fmt(tpS[0], 0)} 低 {pct(gapA, 0)}。</b>所以是{rate}：照模型，現價對應的是比基準好、但不到樂觀的路徑。三個情境差在 API 需求成長多快，保守情境只有 {fmt(tpS[2], 0)} {UN}。要看多，得相信需求成長走高端；要看空，得相信走低端。兩端差 {fmt(calc('圖1', '樂觀 ÷ 保守情境目標價', tpS[0] / tpS[2], '情境目標價 樂觀 ÷ 保守'), 0)} 倍，這一檔的評等主要由需求假設決定。",
          hbar_chart(ways0, UN, colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 0)}"), ml=300),
          f"每個情境的目標價＝該情境的現金流折現與調整後同業比較各半。長條顏色＝該數字對現價的評等（相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。保守情境另外假設 2026 年第四季營收停在較低的讀法。",
          "Val 情境目標價列、結論各列。")
c1 = card("c1", "圖 1b", "量變了、關鍵假設換掉，評等會變嗎？",
          f"<b>會，而且兩頭都翻。</b>模型目標價 {fmt(tp, 0)} {UN}（{spct(up)}，{rate}）是三個情境的加權；量（API 任務數成長）取高端是 {fmt(tpS[0], 0)}（{c_rate[1]}），取低端是 {fmt(tpS[2], 0)}（{c_rate[2]}）。只看現金流折現 {fmt(tp_dcf, 0)}（{c_rate[3]}）。「{rate}」是很寬的兩端平均出來的。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 0)}"), ml=320)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"長條顏色＝該讀法的評等（相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。這一檔的「量」是 API 任務數（token 需求）的成長：樂觀情境取高端；保守情境取低端，並假設 2026 年第四季營收停在第三季水準。算力供給（合約）三個情境相同。",
          "Val 結論、情境目標價與第 7 節敏感度。")
props = [["營收", f"⁠2025 年 {fmt(gross[0], 1)} → 2026 年 {fmt(gross[1], 1)} → 2027 年 {fmt(gross[2], 0)}（{spct(g27, 0)}）→ 2030 年 {fmt(gross[5], 0)} {MU}（總額）", "2025 年與 2026 年前九月是實績；之後由任務數、token 量與單價推（假設）"],
         ["算力成本", f"⁠2026 年 {fmt(comp[1], 0)} → 2027 年 {fmt(comp[2], 0)} → 2028 年 {fmt(comp[3], 0)} → 2030 年 {fmt(comp[5], 0)} {MU}", "全部是合約實付（基準沒有自建）；各年攤法是假設"],
         ["覆蓋率（營收 ÷ 全成本）", f"⁠2026 年 {fmt(cov[1], 2)} → 2027 年 {fmt(cov[2], 2)} → 2029 年 {fmt(cov[4], 2)} → 2030 年 {fmt(cov[5], 2)} 倍", f"{YX} 年起超過 1 倍" if YX else "到 2030 年都不到 1 倍"],
         ["資金", f"⁠2026 年股權流入 {fmt(inflow, 0)} {MU}（含上市募資 {fmt(ipo, 0)}）；2026–2030 年不需外部資金", f"年底現金最低 {fmt(trough, 0)} {MU}"],
         ["估值", f"現金流折現 {fmt(tp_dcf, 0)}、同業比較（調整後）{fmt(tp_cmp, 0)} {UN}，各半", f"同業倍數 {fmt(mult, 1)} 倍（未來 12 個月營收），再依獲利能力打折"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題的答案：<b>基準情境要到 {YX} 年才付得起</b>（覆蓋率 2027 年 {fmt(cov[2], 2)}、2029 年 {fmt(cov[4], 2)}、2030 年 {fmt(cov[5], 2)} 倍）；中間的缺口由 2026 年募到的錢支應，模型期間內不需再募。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目沒有公司揭露的對應數字。", "Funding、Cost、Revenue、Val 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + c1 + t1

# ───────── 2 估值 ─────────
four = [("現金流折現", tp_dcf), ("同業比較（調整後）", tp_cmp), ("加權（主要目標價）", tp), ("同業比較（未調整，市場常用）", tp_raw)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"現金流折現 {fmt(tp_dcf, 0)}、同業比較（調整後）{fmt(tp_cmp, 0)}，各半得 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>。不打折的同業比較是 {fmt(tp_raw, 0)} {UN}（{spct(U(tp_raw), 0)}）：市場若照軟體同業的營收倍數給價，現價{"還有空間" if tp_raw > px else "也偏高"}；照現金流算，現價太高。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          f"現金流折現：折現率 {pct(wacc, 1)}；營業利益用現金口徑（算力成本＝合約實付）。同業比較：五家軟體同業的企業價值 ÷ 未來 12 個月營收中位數 {fmt(mult, 1)} 倍；「調整後」再乘上 Anthropic 2030 年自由現金流率 ÷ 同業中位數 {pct(peer_fcf, 0)}（上限 1；基準情境 {fmt(adjS[1], 2)}）。兩個方法各 50%、同業名單與打折方式都是判斷。模型沒有市場共識目標價可對照。上市發行價區間中點 {fmt(ipo_mid, 0)} {UN}。",
          "Val 結論、第 1a、5 節。")
t2 = tcard("t2", "表 2", "三個情境各值多少？",
           f"樂觀 {fmt(tpS[0], 0)}、<b>基準 {fmt(tpS[1], 0)}</b>、保守 {fmt(tpS[2], 0)} {UN}，差到十倍以上。保守情境現金流折現的企業價值是負的，兩個方法都退到每股淨現金 {fmt(ncps, 1)} {UN}附近。基準情境的永續價值占企業價值 {pct(tvS[1], 0)}。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS], ["相對現價"] + [spct(v, 0) for v in relS], [f"現金流折現每股（{UN}）"] + [fmt(v, 1) for v in dcfS], [f"調整後同業比較每股（{UN}）"] + [fmt(v, 1) for v in cmpS],
                                    ["獲利能力調整係數"] + [fmt(v, 2) for v in adjS], [f"現金流折現企業價值（{MU}）"] + [fmt(v, 0) for v in evS], [f"未來 12 個月營收總額（{MU}）"] + [fmt(v, 0) for v in ntmS]]),
           f"情境權重 25%／50%／25%（假設）。評價股數 {fmt(shares, 1)} 十億股（含選擇權、限制型股票、Amazon 可轉換票據等）；淨現金 {fmt(netcash, 0)} {MU}（含上市募資）。", "Val 第 2、5 節。")
sec2 = sec("s2", "2　估值", "四個目標價對現價。") + c2 + t2

# ───────── 3 敏感度 ─────────
f2 = lambda x: spct(x[2]) if abs(x[1]) < 1e-9 else spct(x[1]) if abs(x[2]) < 1e-9 else "／".join(spct(v) for v in x[1:])
cross_txt = ("單項就會過線的：" + "、".join(f"{x[0]}（{f2(x)}）" for x in cross) + "。") if cross else "表上的單項沒有一項單獨過線。"
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"影響最大的是{nz[0][0]}（{f2(nz[0])}），其次{nz[1][0]}（{f2(nz[1])}）、{nz[2][0]}（{f2(nz[2])}）。評等邊界：往上到{up_nm}要 {fmt(up_buy, 0)} {UN}（目標價多 {pct(need_up, 1)}）；往下到{dn_nm}是 {fmt(dn_short, 0)} {UN}（少 {pct(-need_dn, 1)}）。{cross_txt}比這些單項大得多的是情境本身（圖 1）。",
          tornado(nz[:10]),
          f"每一列是模型換掉該項輸入後整本重算的加權目標價相對基準的變動；共 {len(tv)} 項，圖上是有變動的前 {min(10, len(nz))} 項。括號內依序是低值／高值設定的結果，不代表目標價的低與高；只有單邊設定的項目只列一個數。這張表沒有包含「量」（API 任務數）：量的影響在三個情境裡。",
          "Val 第 7 節敏感度表。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
R = lambda lab: f"B{r('RevDCF', lab)}"
ev_x = N("表4", "所需企業價值 ÷ 模型", "RevDCF", R("EV 需為模型的倍數")); i_w = N("表4", "現價隱含的折現率", "RevDCF", R("現價隱含的 WACC")); i_s = N("表4", "現價隱含的營收倍數", "RevDCF", R("現價隱含的營收倍數（模型＝1）"))
i_rev = N("表4", "現價隱含的 2030 營收淨額", "RevDCF", R("現價隱含的 2030 營收淨額")); m_rev = N("表4", "模型 2030 營收淨額", "RevDCF", R("模型：2030 營收淨額")); i_m = N("表4", "現價隱含的終值期營業利益率", "RevDCF", R("現價隱含的終值期營業利益率"))
m_m = N("表4", "模型 2033 年營業利益率", "RevDCF", R("模型：2033 年營業利益率")); i_mult = N("表4", "現價隱含的營收倍數（企業價值 ÷ 未來 12 個月營收）", "RevDCF", R("現價隱含的 EV／未來 12 個月營收倍數")); a_mult = N("表4", "模型調整後倍數", "RevDCF", R("模型：調整後倍數"))
# 反向 DCF 是否有解（2026-12-21）：折現率停在搜尋下界、或利益率超過 100%，都不能當成「要變成多少」印出
w_ok = i_w - N("表4", "折現率搜尋下界", "RevDCF", f"B{r('RevDCF', '次', exact=True) + 1}") > 1e-6; m_ok = i_m <= 1
t_m = f"2033 年營業利益率由 {pct(m_m, 0)} 升到 {pct(i_m, 0)}" + ("" if m_ok else "（超過 100%，不可能）")
t_w = f"折現率由 {pct(wacc, 1)} 降到 {pct(i_w, 1)}" if w_ok else f"折現率降到 {pct(i_w, 1)}（接近永續成長率）仍撐不起，這一項無解"
t4 = card("t4", "表 4", "股價要成立，哪一項要變成多少？",
          f"照現金流折現，現價隱含的企業價值是基準情境的 <b>{fmt(ev_x, 1)} 倍</b>。三選一：2027–2033 年營收是模型的 {fmt(i_s, 1)} 倍（2030 年營收淨額 {fmt(i_rev, 0)} 對 {fmt(m_rev, 0)} {MU}），或{t_m}，或{t_w}。照同業比較：現價要 {fmt(i_mult, 1)} 倍營收，{"低於" if i_mult < a_mult else "略高於" if i_mult < a_mult * 1.1 else "高於"}模型打折後的 {fmt(a_mult, 1)} 倍。",
          table(["一次只動一項", "模型基準", "現價隱含"], [["2027–2033 年營收規模", "1 倍", f"{fmt(i_s, 2)} 倍"], ["2033 年營業利益率", pct(m_m, 1), pct(i_m, 1) + ("" if m_ok else "（不可能）")], ["折現率", pct(wacc, 1), pct(i_w, 1) if w_ok else "無解"], ["企業價值 ÷ 未來 12 個月營收", f"{fmt(a_mult, 1)} 倍（打折後）", f"{fmt(i_mult, 1)} 倍"]]),
          "前三列只看現金流折現、只看基準情境；第四列只看同業比較。反解值不是評等門檻。", "RevDCF 各節。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
pr = lambda vals, d=1, p=False: [("—" if v is None else pct(v, 0) if p else fmt(v, d)) for v in vals]
c5 = card("c5", "圖 5", "賺不賺錢？虧損往哪裡走？",
          f"<b>營業面 2027、2028 年虧最多，2030 年轉正。</b>營業利益 2026 年 {fmt(p_op[3], 0)} → 2027 年 {fmt(p_op[4], 0)} → 2028 年 {fmt(p_op[5], 0)} → 2029 年 {fmt(p_op[6], 0)} → 2030 年 <b>{fmt(p_op[7], 0)} {MU}</b>。每股盈餘 2026 年 {fmt(p_eps[3], 2)}、2028 年 {fmt(p_eps[5], 2)}、2030 年 {fmt(p_eps[7], 2)} {UN}。",
          bar_chart(PLY[2:], [{"name": "營收（總額）", "y": p_rev[2:], "color": C[0]}, {"name": "營業利益", "y": p_op[2:], "color": C[7]}], MU, split=1),
          f"美國一般公認會計原則（GAAP）。2025、2026 年的稅後淨損（{fmt(p_ni[2], 0)}、{fmt(p_ni[3], 0)} {MU}）遠大於營業損失，差在業外（{fmt(p_oth[2], 0)}、{fmt(p_oth[3], 0)}；模型融資頁對 2025 年的註記：可轉換融資重估等非現金會計費用），所以圖上畫營業利益。預測年的營業利益等於命題的差額（算力成本用合約實付的現金口徑）。只有基準情境有完整損益表。",
          "PL 第 7–20 列。")
fy = ["", "", "", " 預估", " 預估", " 預估", " 預估", " 預估"]
t5 = tcard("t5", "表 5", "標準損益表（GAAP；2023–2025 年實績，2026–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(p_rev[2], 1)} → 2026 年 {fmt(p_rev[3], 1)} → 2028 年 {fmt(p_rev[5], 0)} {MU}；毛利率 2026 年 {pct(p_gm[3], 0)}、2028 年 {pct(p_gm[5], 0)}；營業利益率 2026 年 {pct(p_opm[3], 0)}、2027 年 {pct(p_opm[4], 0)}、2030 年 {pct(p_opm[7], 0)}。",
           table([MU] + [y + f for y, f in zip(PLY, fy)], [["營收"] + pr(p_rev), ["營業成本"] + pr(p_cogs), ["毛利"] + pr(p_gp), ["　毛利率"] + pr(p_gm, p=True), ["營業費用"] + pr(p_opx), ["營業利益"] + pr(p_op), ["　營業利益率"] + pr(p_opm, p=True),
                  ["其他收入（淨額）"] + pr(p_oth), ["稅後淨利"] + pr(p_ni), [f"每股盈餘（{UN}）"] + pr(p_eps, 2)]),
           "2026 年＝前九月實績＋第四季模型。預測年的營業成本＝推論用的算力成本；研發（訓練）用與閒置的算力列在營業費用。每股盈餘的分母前後不同：歷史年是轉換前的加權股數，預測年是上市後的評價股數，不宜直接比較。", "PL 第 4–20 列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"<b>幾乎全是 API。</b>2026 年營收總額 {fmt(gross[1], 1)} {MU}裡，API {fmt(r_api[1], 1)}（{pct(api_sh[1], 0)}）、訂閱 {fmt(r_sub[1], 1)}；企業客戶占 {pct(ent[1], 0)}。到 2030 年 API {fmt(r_api[5], 0)}、訂閱 {fmt(r_sub[5], 0)} {MU}。約 {pct(ch_sh, 0)} 的營收經雲端平台（AWS、Google）賣出，平台抽成 2026 年 {fmt(fee[1], 1)}、2030 年 {fmt(fee[5], 0)} {MU}。",
          bar_chart(YL, [{"name": "API", "y": r_api, "color": C[1]}, {"name": "訂閱", "y": r_sub, "color": C[0]}], MU, stacked=True, split=1)
          + fold(table([MU] + YL, [["API"] + pr(r_api), ["訂閱"] + pr(r_sub), ["營收總額"] + pr(gross), ["雲端平台抽成"] + pr(fee), ["營收淨額"] + pr(rev)]), "展開分項營收表"),
          "API＝計費 token × 有效單價；訂閱＝各方案人數 × 實收月費。2025 年對認列營收校準；2026 年＝前三季實際＋第四季由 10 月底年化營收推（基準情境）；之後的任務數成長、每任務 token 與價格是假設。營收淨額＝總額 − 雲端平台抽成（命題與現金流用淨額）。",
          "Revenue 第六至九節。")
sec6 = sec("s6", "6　驅動因子（含分項營收推導）") + c6

# ───────── 7 專屬 ─────────
c7 = card("c7", "圖 7", "核心問題：營收付得起全部成本嗎？",
          f"<b>{YX} 年起才付得起；2027 年最低。</b>每 1 元全成本對應的營收：2026 年 {fmt(cov[1], 2)} → 2027 年 {fmt(cov[2], 2)} → 2028 年 {fmt(cov[3], 2)} → 2029 年 {fmt(cov[4], 2)} → 2030 年 <b>{fmt(cov[5], 2)}</b> 元。2027 年掉下去是因為合約算力大量到位：算力成本 2026 年 {fmt(comp[1], 0)} → 2027 年 {fmt(comp[2], 0)} {MU}。",
          line_chart(YL[1:], [{"name": "覆蓋率（營收 ÷ 全成本）", "y": cov[1:], "color": C[0], "label_pts": [0, 1, 2, 3, 4]}, {"name": "打平＝1", "y": [1] * 5, "color": "#9aa0a6", "dash": True}], "倍", ymin=0),
          f"全成本＝算力成本（合約實付）＋非算力成本＋股權報酬；營收用淨額。把模型另列的新協議算進去，2030 年覆蓋率是 {fmt(cov_new[5], 2)} 倍（基準 {fmt(cov[5], 2)}）。這是基準情境；保守情境到 2030 年營業利益仍為負（模型估值頁）。",
          "Cost 命題表；Funding。")
c8 = card("c8", "圖 8", "這一檔的「量」：算力用在哪裡？",
          f"<b>多數算力拿去研發（訓練）。</b>供給 2026 年 {fmt(sup_gw[1], 1)} → 2027 年 {fmt(sup_gw[2], 1)} → 2028 年 {fmt(sup_gw[3], 1)} GW（之後持平略降），研發占 {pct(rd_sh[1], 0)} → {pct(rd_sh[2], 0)} → 2030 年 {pct(rd_sh[5], 0)}。推論（服務客戶）2030 年只用 {fmt(inf_gw[5], 1)} GW。",
          bar_chart(YL, [{"name": "推論（服務客戶）", "y": inf_gw, "color": C[0]}, {"name": "研發（訓練）", "y": rd_gw, "color": C[1]}, {"name": "閒置", "y": idle_gw, "color": "#c9cdd2"}], "GW", stacked=True, split=1),
          f"GW 是實體 IT 電力口徑；供給由逐筆合約推。研發 GW 在模型裡是餘額（供給扣掉閒置與推論），所以合約簽多少、研發就多少。研發算力成本 2028 年 {fmt(c_rd[3], 0)}、2030 年 {fmt(c_rd[5], 0)}；推論 2030 年 {fmt(c_inf[5], 0)} {MU}。",
          "Compute 第六、十一節；Cost 第六節。")
c9 = card("c9", "圖 9", "錢夠不夠？",
          f"<b>夠。</b>2026 年股權流入 {fmt(inflow, 0)} {MU}（私募 {fmt(raised, 0)}＋上市 {fmt(ipo, 0)}），年底現金 {fmt(cash[1], 0)}；2027、2028 年各燒 {fmt(-fcf[2], 0)}、{fmt(-fcf[3], 0)}，現金最低到 {fmt(trough, 0)}，2029 年起回升。2026–2030 年自由現金流合計 {fmt(gate, 0)} {MU}。",
          bar_chart(YL[1:], [{"name": "自由現金流", "y": fcf[1:], "color": C[7]}, {"name": "年底現金", "y": cash[1:], "color": C[0]}], MU),
          f"自由現金流＝營收淨額 − 算力成本 − 非算力成本（股權報酬不付現）。五年合計略為負值，照本專案的收支關卡規則不列買進（目前評等不是買進，沒有影響）。模型期間內不需外部資金；2030 年後還有合約剩餘承諾 {fmt(remain, 0)} {MU}。",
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
           f"模型沒有市場共識可對（剛上市）。資料中心層快照是 {esc(wt_ver.split('｜')[0])}（較舊）；模型的供給 GW 口徑（合約推、年度）和年底配置值不同，只作量級對照。Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），但這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。",
           "Revenue 對照段；Coord C、D 節；Compute。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
je = r("Checks", "CHK_Errors", exact=True); nerr = N("表7", "檢查頁錯誤數", "Checks", f"C{je}"); nwarn = N("表7", "檢查頁提示數", "Checks", f"C{r('Checks', 'CHK_Warnings', exact=True)}")
px2, px2_date = latest_px(P, "ANT")
t7 = tcard("t7", "表 7", "模型自己的檢查都通過嗎？這份資料多新？",
           f"模型版本 {ver}（2026-12-13）；檢查頁錯誤 {fmt(nerr, 0)} 項、提示 {fmt(nwarn, 0)} 項。<b>股價是 {px_date} 的 {fmt(px, 2)} {UN}</b>；2026-12-21 起接入每週換價。",
           table(["項目", "狀態"], [["模型版本", ver], ["檢查頁", f"錯誤 {fmt(nerr, 0)}／提示 {fmt(nwarn, 0)}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 2)} {UN}"], ["最新收盤（價格檔）", f"{px2_date} {fmt(px2, 2)} {UN}"], ["資料中心層快照", esc(wt_ver)], ["實績", "到 2026 年前九月"]]),
           "提示（WARN）不計入錯誤數。", "Checks；Val；Coord；markets/prices/closes_latest.csv。")
assert px2 is not None, "價格檔沒有 ANT"
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>評等邊界</b>：往上到{up_nm}要 {fmt(up_buy, 0)} {UN}（目標價多 {pct(need_up, 1)}）；往下到{dn_nm}是 {fmt(dn_short, 0)} {UN}（少 {pct(-need_dn, 1)}）。{cross_txt}",
    f"<b>量（API 任務數成長）</b>：走樂觀情境是 {fmt(tpS[0], 0)} {UN}（{c_rate[1]}），走保守情境是 {fmt(tpS[2], 0)}（{c_rate[2]}）。最直接的訊號是每季營收：2027 年基準 {fmt(gross[2], 0)} {MU}。",
    f"<b>市場用哪種算法</b>：照軟體同業的營收倍數不打折是 {fmt(tp_raw, 0)} {UN}；只照現金流是 {fmt(tp_dcf, 0)}。",
    "<b>每季可觀察</b>：季報營收與年化營收、雲端平台抽成、算力合約的新簽與付款時程、自由現金流。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    f"<b>股價。</b>模型用 {px_date} 的 {fmt(px, 2)} {UN}；2026-12-21 起接入每週換價，現價與五家同業股價每週更新、目標價跟著重算。",
    f"<b>2026 年營收。</b>模型比里程碑推估低 {pct(-msd, 0)}；第四季實績出來後可對準。預設：等年報。",
    f"<b>同業比較怎麼打折。</b>依 2030 年自由現金流率對同業打折是判斷題，尚未決定；不打折的話加權目標價是 {fmt(c_raw, 0)} {UN}。預設：維持。",
    "<b>量的對照。</b>Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），但這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。"], cls="pend")
limits = box("模型的已知限制", [
    "2027 年以後的任務數成長、token 量、價格與合約付款時程都是假設；三個情境差在需求（與 2026 年第四季營收的讀法），算力供給相同。",
    "研發算力是餘額：模型假設簽下的算力都會用掉。",
    "估值頁的營業利益用現金口徑（合約實付），不是財報的折舊口徑；永續價值占基準企業價值九成以上。",
    "剛上市，沒有市場共識與歷史倍數可對；同業是五家軟體公司，不是模型公司。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>Anthropic 現價 {fmt(px, 2)} {UN}（{px_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。但量一換就翻：API 需求取高端 {fmt(tpS[0], 0)}（{c_rate[1]}）、取低端 {fmt(tpS[2], 0)}（{c_rate[2]}）。"
          f"基準情境營收 {YX} 年起付得起全成本，模型期間內不需再募資。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} {UN}，相對現價 {spct(up)}。往上到{up_nm}要 {fmt(up_buy, 0)}（多 {pct(need_up, 0)}），往下到{dn_nm}是 {fmt(dn_short, 0)}（少 {pct(-need_dn, 0)}）。",
       f"<b>為什麼是{rate}：現價落在基準與樂觀情境之間。</b>樂觀 {fmt(tpS[0], 0)}（{c_rate[1]}）、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}（{c_rate[2]}）；三個情境主要差在 API 需求成長，量一換評等就翻。",
       f"<b>方法也差很多。</b>現金流折現 {fmt(tp_dcf, 0)}（{c_rate[3]}）、同業比較打折後 {fmt(tp_cmp, 0)}、不打折 {fmt(tp_raw, 0)} {UN}。照現金流折現，營收要是模型的 {fmt(i_s, 1)} 倍股價才成立。",
       f"<b>收支。</b>覆蓋率 2027 年 {fmt(cov[2], 2)} → 2030 年 {fmt(cov[5], 2)} 倍；2027、2028 年共燒 {fmt(-fcf[2] - fcf[3], 0)} {MU}，手上現金夠，最低仍有 {fmt(trough, 0)}。",
       "<b>最需要觀察：</b>每季營收年增率（落在哪個情境的路徑上）；算力合約的實付金額；毛利率。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價（模型用）", fmt(px, 2), UN, f"{px_date} 收盤"), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, spct(U(tp_dcf), 0)),
         ("同業比較（調整後）", fmt(tp_cmp, 0), UN, spct(U(tp_cmp), 0)), ("樂觀／保守情境", f"{fmt(tpS[0], 0)}／{fmt(tpS[2], 0)}", UN, "主要差在 API 需求"), ("2030 年覆蓋率", fmt(cov[5], 2), "倍", "營收 ÷ 全成本")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.2（12-21 接入每週換價後以 12-18 收盤重出；從底層資料重做；這個模型還沒改讀 Wattonomics v0.4.0，頁上數字未反映下修）｜模型 {ver}｜現價日 {px_date}｜金額：十億美元；股價：美元"
foot = (f"資料：{k.wb.rel}（收支模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("Anthropic 個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
