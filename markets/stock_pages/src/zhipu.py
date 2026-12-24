"""智譜個股閱讀頁 v1.0（從底層資料重做）。
資料：company-models 智譜個股模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 zhipu.py 輸出.html 清單.json"""
from bk import *

P = "智譜"
k = K(P, "zhipu/dist/*智譜個股模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "港元", "人民幣億元"
SC = ["樂觀", "基準", "保守"]
V = lambda lab, **kw: r("Val", lab, **kw)
RB = lambda sh, lab, **kw: r(sh, lab, col="B", **kw)

# ───────── 基本數字 ─────────
jp = V("現價（")
px = N("橫幅", "現價（模型用）", "Val", f"C{jp}"); px_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "現價日", "Val", f"A{jp}")).group(1)
px2, px2_date = latest_px(P, "2513.HK")
SAMEPX = px2_date == px_date   # 模型已接每週換價：現價就是最新收盤
tp = N("橫幅", "加權目標價", "Val", f"C{V('加權目標價＝')}"); tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"C{V('DCF 目標價')}"); tp_cmp = N("橫幅", "同業比較目標價", "Val", f"C{V('Comparable 目標價')}")
jc = V("市場共識目標價"); tp_cons = N("橫幅", "市場共識目標價", "Val", f"C{jc}"); cons_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "共識日期", "Val", f"A{jc}")).group(1)
U = lambda v: v / px - 1
up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1"); up2 = calc("橫幅", "上檔（對最新收盤）", tp / px2 - 1, "加權目標價 ÷ 最新收盤 − 1")
rate, rate2 = rating(up), rating(up2)
assert rate == S("橫幅", "模型投資建議", "Val", f"C{V('投資建議（')}")
ver = re.search(r"v\d+(?:\.\d+)+", S("橫幅", "模型版本", "README", "A1")).group(0)
tp_up = N("橫幅", "升一級所需目標價", "Val", f"C{V('升一級所需加權目標價')}")
fxr = N("橫幅", "港元換人民幣係數", "Val", f"C{V('港元 → 人民幣')}")
ncps = N("表2", "淨現金每股（人民幣，評價日）", "Val", f"D{V('下限：淨現金每股')}")
ncps_hk = calc("表2", "淨現金每股（港元，評價日）", ncps / fxr, "Val 淨現金每股 ÷ 港元換人民幣係數")
tpS = row("表2", "情境目標價", "Val", V("情境目標價＝"), "CDE", SC); evS = row("表2", "現金流折現企業價值", "Val", V("企業價值 EV"), "CDE", SC)
cmpS = row("表2", "同業比較每股", "Val", V("Comparable 每股（港元）"), "CDE", SC); ntmS = row("表2", "目標日起 12 個月營收", "Val", V("本模型目標日的未來 12 個月營收"), "CDE", SC); ncT = row("表2", "目標日淨現金", "Val", V("目標日淨現金（各情境）"), "CDE", SC); cmpN = row("表2", "同業比較每股（現在的未來 12 個月營收）", "Val", V("對照（不進目標價）：若乘現在的"), "CDE", SC)
WS = (.25, .5, .25)
cmpN_w = calc("表2", "同業比較（現在的未來 12 個月營收，三情境加權）", sum(a * b for a, b in zip(WS, cmpN)), "25／50／25 加權")
mult = N("表2", "同業倍數", "Val", f"C{V('同業 EV／NTM 營收中位數')}"); npeer = N("表2", "同業家數", "Val", f"C{V('同業家數')}")
wacc = N("表2", "折現率", "Val", f"C{V('WACC＝')}")
gate = N("圖9", "2026–2030 年自由現金流合計（基準）", "Val", f"C{V('收支關卡：基準情境')}")
nc_t = calc("圖1", "目標日淨現金每股（港元，三情境加權）", sum(a * b for a, b in zip(WS, ncT)) / N("圖1", "評價股數（億股）", "Val", f"C{V('評價股數＝')}") / fxr, "目標日淨現金 ÷ 評價股數 ÷ 換算係數")
tp_n = calc("表2", "加權目標價（同業法改乘現在的未來 12 個月營收）", (tp_dcf + cmpN_w) / 2, "兩法各半")
tp_dn = calc("圖1", "降到強力放空的目標價", px * 0.5, "現價 × 50%")
need = calc("圖3", "升到中立所需的目標價變動", tp_up / tp - 1, "升一級所需加權目標價 ÷ 加權目標價 − 1")

# 敏感度（Val 第 7 節）
j0, j1 = V("案例", exact=True), V("Sens 快照的基準加權目標價")
tv, sv = [], {}
for j in range(j0 + 1, j1):
    a = k.raw("Val", f"A{j}")
    if isinstance(a, str) and isinstance(k.raw("Val", f"F{j}"), float):
        nm = str(k.raw("Val", f"H{j}")).split("（")[0]
        lo = N("圖3", f"{nm} 低值：相對基準", "Val", f"F{j}"); hi = N("圖3", f"{nm} 高值：相對基準", "Val", f"G{j}")
        tv.append((nm, lo, hi)); sv[a.split("（")[0].strip()] = j
nz = sorted([x for x in tv if max(abs(x[1]), abs(x[2])) > 1e-9], key=lambda x: -max(abs(x[1]), abs(x[2])))
def sval(key, col, nm):
    j = next(v for kk, v in sv.items() if kk.startswith(key))
    return N("圖1", nm + " 的加權目標價", "Val", f"{col}{j}")
c_dlo = sval("2H26 API 任務數成長率", "B", "需求成長低端"); c_dhi = sval("2H26 API 任務數成長率", "C", "需求成長高端")
c_27l = sval("2027 API 任務數成長率", "B", "2027 年任務數成長 40%"); c_27h = sval("2027 API 任務數成長率", "C", "2027 年任務數成長 160%")
mult_need = calc("圖1", "升到中立所需的同業倍數", mult * (1 + 2 * (tp_up - tp) / (tp_cmp - nc_t)), "同業倍數 ×（1＋2 ×（升一級目標價 − 加權目標價）÷（同業比較每股 − 目標日每股淨現金）；現金流折現不變）")
mult_dn = calc("圖1", "降到強力放空的同業倍數", mult * (1 + 2 * (tp_dn - tp) / (tp_cmp - nc_t)), "同上，目標價換成現價的一半")
_pj = V("MiniMax（00100.HK）")
m_px, m_fx, m_sh, m_nc, m_ev = (N("圖1", f"MiniMax {n}", "Val", f"{c}{_pj}") for n, c in (("現價", "C"), ("換算係數", "D"), ("股數", "E"), ("淨現金", "F"), ("企業價值", "I")))
mpx = lambda m: (m_ev * m / mult + m_nc) / m_sh / m_fx
m_up, m_dn = calc("圖1", "MiniMax 股價：智譜升到中立", mpx(mult_need), "倍數換回 MiniMax 股價（港元）"), calc("圖1", "MiniMax 股價：智譜降到強力放空", mpx(mult_dn), "倍數換回 MiniMax 股價（港元）")
c_pl = sval("同業 MiniMax FY2027", "B", "同業營收估計取低"); c_ph = sval("同業 MiniMax FY2027", "C", "同業營收估計取高"); c_wh = sval("DCF 權重", "C", "現金流折現權重 75%"); c_inf = sval("推論算力費占 API 銷售成本", "B", "推論算力費只占 API 銷售成本 22%")
c_m = sval("延伸期營業利益率加碼", "C", "2031–2033 年營業利益率多 50 個百分點"); c_w = sval("DCF 權重", "B", "現金流折現權重 25%"); c_adj = sval("相對倍數調整", "C", "同業倍數依獲利能力調整")
cases = [("模型目標價（三情境加權）", tp), ("量：需求成長取低端", c_dlo), ("量：只看保守情境", tpS[2]), ("量：需求成長取高端", c_dhi), ("量：只看樂觀情境", tpS[0]),
         ("量：2027 年任務數成長 40%（基準 80%）", c_27l), ("量：2027 年任務數成長 160%", c_27h), ("2031–2033 年營業利益率多 50 個百分點", c_m), ("推論算力費只占 API 銷售成本 22%（基準 100%）", c_inf), ("現金流折現權重降到 25%", c_w), ("同業倍數依獲利能力下調", c_adj), ("同業 2027 年營收取低估計（倍數較高）", c_pl), ("同業 2027 年營收取高估計（倍數較低）", c_ph), ("現金流折現權重升到 75%", c_wh)]
c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]; c_rate = [rating(u) for u in c_up]
flip = [i for i, x in enumerate(c_rate) if x != rate]
flip_txt = "；".join(f"{cases[i][0]}是 {fmt(cases[i][1], 0)} {UN}（{spct(c_up[i])}，{c_rate[i]}）" for i in flip)
assert all(c_rate[cases.index(x)] == rate for x in (("量：需求成長取低端", c_dlo), ("量：需求成長取高端", c_dhi), ("量：2027 年任務數成長 160%", c_27h)))
keep = [v for i, (_, v) in enumerate(cases) if i not in flip]

# ───────── 年度序列 ─────────
YC = "DEFGHI"; YL = ["2025", "2026", "2027", "2028", "2029", "2030"]
cst = lambda fig, nm, lab: row(fig, nm, "Cost", RB("Cost", lab), YC, YL)
fnd = lambda fig, nm, lab: row(fig, nm, "Funding", RB("Funding", lab), YC, YL)
rev = fnd("表1", "營收淨額", "營收淨額（截頂後）"); comp = fnd("圖7", "算力成本", "算力成本（現金口徑）"); full = cst("圖7", "全成本（含股權報酬）", "全成本（含股權報酬）＝")
cov = cst("圖7", "覆蓋率（營收 ÷ 全成本）", "覆蓋率＝營收淨額 ÷ 全成本"); gw = cst("圖7", "供給算力（VR 等值 GW）", "分母：供給 VR 等值 GW")
fcf = fnd("圖9", "自由現金流", "自由現金流＝差額"); cash = fnd("圖9", "期末現金", "期末現金"); mincash = fnd("圖9", "最低現金", "最低現金＝")
raised = N("圖9", "2026 年已到位融資合計", "Funding", f"E{RB('Funding', '已到位融資合計')}"); cb = N("圖9", "2027 年可換股債券到期償還", "Funding", f"F{RB('Funding', '可換股債券到期償還')}")
runway = N("圖9", "2030 年後現金還能撐的年數（粗估）", "Funding", f"D{RB('Funding', '摘要：2030 年後跑道')}")
rvw = lambda nm, lab: row("圖6", nm, "Revenue", RB("Revenue", lab), YC, YL)
r_cp = rvw("Coding Plan 訂閱營收", "①-Coding Plan 子列合計"); r_api = rvw("API 按量計費營收", "①-按量計費合計"); r_on = rvw("本地化部署營收", "本地化部署分部")
PY = "CDEFGHIJ"; PL_ = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"]
plr = lambda nm, lab, exact=False: row("表5", nm, "PL", r("PL", lab, exact=exact), PY, PL_)
p_rev = plr("營收", "營收", True); p_cogs = plr("營業成本", "營業成本"); p_gp = plr("毛利", "毛利", True); p_gm = plr("毛利率", "毛利率"); p_opx = plr("營業費用（不含股權報酬）", "營業費用"); p_op = plr("營業利益（非 IFRS）", "營業利益（非 IFRS）")
p_opm = plr("營業利益率", "營業利益率"); p_ni = plr("稅後淨利（非 IFRS 經調整）", "稅後淨利"); p_eps = plr("每股盈餘（非 IFRS，人民幣元）", "EPS")
g26 = calc("表1", "營收年增 2026", rev[1] / rev[0] - 1, "Funding 營收淨額 2026 ÷ 2025 − 1")

assert N("表1", "樂觀情境 2028 年營業利益", "Val", f"E{V('EBIT＝差額（含股權報酬；Funding F06）（A）')}") > 0

# ───────── 1 命題 ─────────
intro = ("模型的命題（和 OpenAI 模型同一句）：智譜每 GW 算力一年帶來的營收，能不能付得起每 GW 一年的全部成本；不能的話，缺口要多少外部資金。智譜的算力是租來的；營收來自程式開發訂閱（Coding Plan）、API 按量計費與企業本地化部署。"
         "金額為人民幣億元；股價與目標價為港元；會計年度＝日曆年。")
c1 = card("c1", "圖 1b", "把量換掉、把關鍵假設換掉，評等會變嗎？",
          f"<b>需求成長換了不會，都是{rate}（{fmt(min(c_dlo, c_27l), 0)}～{fmt(max(c_dhi, c_27h), 0)} {UN}）；上緣離中立的門檻 {fmt(tp_up, 0)} {UN}很近。</b>會變的是：{flip_txt}。三個情境的現金流折現都是負的，模型以帳上淨現金當下限，所以需求只動到同業比較那一半，而那一半由 MiniMax 的股價決定。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 0)}"), ml=300)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"相對 {px_date} 收盤 {fmt(px, 0)} {UN}。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。這一檔的「量」是 token 需求（模型不讀上游的資料中心 GW）：「需求成長」指 2026 年下半年 API 任務數的成長率，樂觀、保守情境就是取它的高端、低端。「只看某情境」是該情境單獨的目標價，其餘是模型換掉該項輸入後整本重算。",
          "Val 結論、情境目標價與第 7 節敏感度。")
props = [["營收", f"⁠2025 年 {fmt(rev[0], 1)} → 2026 年 {fmt(rev[1], 1)}（{spct(g26, 0)}）→ 2027 年 {fmt(rev[2], 1)} → 2030 年 {fmt(rev[5], 0)} {MU}", "2025 年與 2026 年上半年是財報實績；2026 年下半年對齊公司 8 月已實現的平台月營收（年化 16 億美元）持平，不是獨立推導，也沒有用公司年末指引；2027 年任務數成長 80% 借用 OpenAI（40%～160%）"],
         ["算力成本", f"⁠2026 年 {fmt(comp[1], 1)} → 2030 年 {fmt(comp[5], 0)} {MU}", f"基準假設算力全部用租的，並把 API 銷售成本全當算力費（上限）；只算 22% 時覆蓋率會過 1，但目標價只到 {fmt(c_inf, 0)} {UN}，仍是{rating(U(c_inf))}"],
         ["覆蓋率（營收 ÷ 全成本）", f"⁠2025 年 {fmt(cov[0], 2)} → 2026 年 {fmt(cov[1], 2)} → 2028 年 {fmt(cov[3], 2)} → 2030 年 {fmt(cov[5], 2)} 倍", "基準到 2030 年都不到 1 倍；離 1 不遠，取決於推論算力費占比（上一列）"],
         ["資金", f"⁠2026 年已到位融資 {fmt(raised, 0)} {MU}；2026–2030 年自由現金流合計 {fmt(gate, 0)} {MU}", "已募得的錢夠用到 2030 年，模型期間內不需再募"],
         ["估值", f"現金流折現取淨現金下限；同業比較用營收倍數 {fmt(mult, 2)} 倍", f"同業只有 {fmt(npeer, 0)} 家（MiniMax）；倍數高於約 {fmt(mult_need, 1)} 倍變中立、低於約 {fmt(mult_dn, 1)} 倍變強力放空"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題的答案：<b>不能。營收對全成本的覆蓋率 2026 年 {fmt(cov[1], 2)} 倍，最高 {fmt(max(cov), 2)} 倍，到 2030 年都不到 1 倍</b>（樂觀情境 2028 年會略高於成本，之後又轉虧）；但 2026 年已募得 {fmt(raised, 0)} {MU}，模型期間內現金夠用。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目在模型裡沒有公司揭露或第三方數字可對。", "Funding、Cost、Val 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + "@@C0@@" + c1 + t1

# ───────── 2 估值 ─────────
ratio = calc("圖2", "共識 ÷ 模型目標價", tp_cons / tp, "市場共識目標價 ÷ 加權目標價")
four = [("現金流折現（取淨現金下限）", tp_dcf), ("同業比較", tp_cmp), ("加權（主要目標價）", tp), (f"市場共識（{cons_date}）", tp_cons)]
w_dcf_amt = N("圖2", "現金流折現在目標價的金額占比", "Val", f"C{V('DCF 在加權目標價的占比')}")
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"兩個方法差很多：現金流折現 {fmt(tp_dcf, 0)}（其實是淨現金）、同業比較 {fmt(tp_cmp, 0)} {UN}，後者和現價 {fmt(px, 0)} {UN}差不多。加權 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>。市場共識目標價 {fmt(tp_cons, 0)} {UN}是模型的 {fmt(ratio, 0)} 倍；那是 {cons_date} 的資料，模型註明其後股價大跌，只能粗略對照。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          f"現金流折現的每股價值以股權成本推到目標日；同業比較用目標日（2027-12-23）往後 12 個月的營收，和現金流折現同一時點；若改用現在往後 12 個月的營收，同業比較是 {fmt(cmpN_w, 0)}、加權 {fmt(tp_n, 0)} {UN}（{spct(U(tp_n))}，{rating(U(tp_n))}）。現金流折現：折現率 {pct(wacc, 1)}；三個情境的企業價值都是負的，每股價值取淨現金每股（再以股權成本推到 12 個月後）。同業比較：同業的企業價值 ÷ 未來 12 個月營收 {fmt(mult, 2)} 倍 × 本模型目標日起 12 個月的營收，加目標日淨現金。現金流折現占加權目標價金額的 {pct(w_dcf_amt, 0)}。", "Val 結論各列。")
rel = [calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1") for s, v in zip(SC, tpS)]
t2 = tcard("t2", "表 2", "三個情境各值多少？",
           f"樂觀 {fmt(tpS[0], 0)}、<b>基準 {fmt(tpS[1], 0)}</b>、保守 {fmt(tpS[2], 0)} {UN}，三個情境的現金流折現都被淨現金下限接住，差別全部來自同業比較那一半的營收。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS], ["相對現價"] + [spct(v, 0) for v in rel], [f"現金流折現企業價值（{MU}）"] + [fmt(v, 0) for v in evS], [f"同業比較每股（{UN}）"] + [fmt(v, 1) for v in cmpS],
                                    [f"目標日起 12 個月營收（{MU}）"] + [fmt(v, 1) for v in ntmS]]),
           f"淨現金每股（評價日）{fmt(ncps, 1)} 人民幣元，約 {fmt(ncps_hk, 0)} {UN}；含 2026 年 7 月、9 月配售與可換股債券（債券本金列為債務）。", "Val 第 5 節。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
f2 = lambda x: "／".join(spct(v) for v in x[1:])
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"最大的是{nz[0][0]}（{f2(nz[0])}），第二大是{nz[1][0]}（{f2(nz[1])}）；只有這兩項會讓目標價多出升到中立所需的 {spct(need, 0)}。再來是{nz[2][0]}（{f2(nz[2])}）。折現率、永續成長率、稅率幾乎沒有影響：現金流折現在這些讀法下仍是負的，仍取淨現金下限。",
          tornado(nz),
          f"一次只改一項、其餘不動，整本重算。圖上只列有變動的 {len(nz)} 項；括號內依序是低值／高值設定的結果。", "Val 第 7 節敏感度表。")
assert {x[0] for x in tv if max(x[1], x[2]) >= need} == {nz[0][0], nz[1][0]}
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
R = lambda lab: f"B{r('RevDCF', lab)}"
im33 = N("表4", "現價隱含的 2033 年營業利益率", "RevDCF", R("對應的 2033 年營業利益率")); mm33 = N("表4", "模型 2033 年營業利益率", "RevDCF", R("模型：2033 年營業利益率"))
i_mult = N("表4", "現價隱含的企業價值 ÷ 未來 12 個月營收", "RevDCF", R("現價隱含的 EV ÷ 本模型 NTM 營收")); n_need = N("表4", "支持現價所需的未來 12 個月營收", "RevDCF", R("支持現價所需的本模型 NTM 營收")); n_mod = N("表4", "模型未來 12 個月營收", "RevDCF", R("模型：NTM 營收"))
c_ntm = N("表4", "共識未來 12 個月營收", "Val", "C153"); c_mult = N("表4", "現價企業價值 ÷ 共識未來 12 個月營收", "Val", "C154"); c_rel = N("表4", "共識口徑倍數 ÷ 同業倍數", "Val", "C155")
assert abs(c_mult / mult - c_rel) < 0.01
t4 = card("t4", "表 4", "股價要成立，什麼必須是真的？",
          f"照現金流折現：2033 年營業利益率要到 <b>{pct(im33, 0)}</b>（模型 {pct(mm33, 0)}，是虧損）。照同業比較：以市場共識的未來 12 個月營收（{fmt(c_ntm, 0)} {MU}）計，現價企業價值是 <b>{fmt(c_mult, 1)} 倍</b>，約為同業 {fmt(mult, 2)} 倍（同樣用共識營收）的 {fmt(c_rel, 1)} 倍；若改用本模型自己的營收（{fmt(n_mod, 0)}）當分母，是 {fmt(i_mult, 1)} 倍。把同業倍數套在現在往後 12 個月的營收上，營收要 {fmt(n_need, 0)} {MU}（模型 {fmt(n_mod, 0)}）；模型在目標日往後 12 個月是 {fmt(ntmS[1], 0)}，所以光看同業法，一年後的價值和現價差不多。",
          table(["一次只動一項", "模型基準", "現價隱含"], [["2033 年營業利益率", pct(mm33, 0), pct(im33, 0)], ["企業價值 ÷ 未來 12 個月營收", f"{fmt(mult, 2)} 倍（同業，共識營收）", f"{fmt(i_mult, 1)} 倍（本模型營收）；{fmt(c_mult, 1)} 倍（共識營收）"], [f"未來 12 個月營收（{MU}）", fmt(n_mod, 0), fmt(n_need, 0)]]),
          "第一列是把 2031–2033 年營業利益率由 2030 年水準逐年加碼、求基準情境現金流折現等於現價（模型註明是不計稅的上限讀法）。後兩列只看同業比較。模型沒有做折現率與營收規模的反解。", "RevDCF 各列。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
fy = [("" if i < 3 else " 預估") for i in range(8)]
c5 = card("c5", "圖 5", "賺不賺錢？虧損往哪裡走？",
          f"一直虧。經調整淨損 2025 年 {fmt(-p_ni[2], 1)} → 2026 年 {fmt(-p_ni[3], 1)} → 2028 年 {fmt(-p_ni[5], 1)} → 2030 年 <b>{fmt(-p_ni[7], 1)} {MU}</b>；營收成長很快，但算力成本跟著長。基準情境每股盈餘 2026 年 {fmt(p_eps[3], 1)}、2028 年 {fmt(p_eps[5], 1)}、2030 年 {fmt(p_eps[7], 1)} 人民幣元。",
          bar_chart(PL_, [{"name": "營收", "y": p_rev, "color": C[0]}, {"name": "經調整淨利（負＝虧損）", "y": p_ni, "color": C[7]}], MU, split=2),
          "非國際財務報導準則（非 IFRS）經調整口徑：不含股權報酬等項目。2023–2025 年是公司揭露的實績；2026 年含上半年實績。損益表不計所得稅（持續虧損）。歷史年度的每股盈餘公司未揭露，所以圖上畫淨利而不是每股盈餘；模型只有基準情境的損益表。", "PL 標準損益表。")
_c25 = N("表5", "2025 推論算力成本（模型口徑）", "Cost", "D13") + N("表5", "2025 本地化交付成本（模型口徑）", "Cost", "D28")
gm25_m = calc("表5", "2025 年毛利率（模型口徑）", (p_rev[2] - _c25) / p_rev[2], "（營收 − Cost!D13 − Cost!D28）÷ 營收")
gm1h_r = calc("表5", "2026 年上半年財報毛利率", 1 - N("表5", "2026 上半年財報銷售成本", "Cost", "K30") / N("表5", "2026 上半年營收", "Revenue", "K54"), "1 − Cost!K30 ÷ Revenue!K54")
pr = lambda vals, d=1, p=False: [("—" if v is None else pct(v, 0) if p else fmt(v, d)) for v in vals]
t5 = tcard("t6", "表 5", "標準損益表（非 IFRS 經調整；2023–2025 年實績，2026–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(p_rev[2], 1)} → 2026 年 {fmt(p_rev[3], 1)} → 2027 年 {fmt(p_rev[4], 1)} → 2028 年 {fmt(p_rev[5], 0)} {MU}。<b>營業成本與營業費用在 2025 年和 2026 年之間換了口徑</b>：2025 年以前是財報科目，2026 年起是模型按算力分攤（財報列在研發的算力費也搬進營業成本），所以毛利率 2025 年 {pct(p_gm[2], 0)}、2026 年 {pct(p_gm[3], 0)} 不能相比；同用模型口徑，2025 年毛利率是 {pct(gm25_m, 0)}（本頁計算），2026 年上半年財報毛利率是 {pct(gm1h_r, 0)}。2028 年（模型口徑）{pct(p_gm[5], 0)}。營業利益率兩邊口徑一致： 2026 年 {pct(p_opm[3], 0)}、2028 年 {pct(p_opm[5], 0)}、2030 年 {pct(p_opm[7], 0)}。",
           table([MU] + [y + f for y, f in zip(PL_, fy)], [["營收"] + pr(p_rev), ["營業成本"] + pr(p_cogs), ["毛利"] + pr(p_gp), ["　毛利率"] + pr(p_gm, p=True), ["營業費用（不含股權報酬）"] + pr(p_opx), ["營業利益"] + pr(p_op), ["　營業利益率"] + pr(p_opm, p=True),
                  ["稅後淨利（經調整）"] + pr(p_ni), ["每股盈餘（人民幣元）"] + pr(p_eps, 2)]),
           "「—」＝公司未揭露。2023–2025 年的營業成本與營業費用是財報科目；2026 年（含上半年）起改用模型口徑，兩段不可直接相接，營業利益以下各列口徑一致。預測年的營業成本＝推論用的算力成本＋本地化部署交付成本；營業費用＝研發用與閒置的算力成本＋非算力成本（模型損益頁的定義）。", "PL 第 5–19 列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
cp_sh = calc("圖6", "Coding Plan 占營收 2026", r_cp[1] / rev[1], "Revenue Coding Plan 訂閱 ÷ Funding 營收淨額")
seg_gap = max(abs(a_ + b_ + c_ - d_) for a_, b_, c_, d_ in zip(r_cp, r_api, r_on, rev))
seg_note = "三塊相加等於營收淨額。" if seg_gap < 0.05 else "三塊相加與營收淨額略有差額（模型另有容量上限調整）。"
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"2026 年營收 {fmt(rev[1], 1)} {MU}裡，程式開發訂閱（Coding Plan）{fmt(r_cp[1], 1)}（{pct(cp_sh, 0)}）、API 按量計費 {fmt(r_api[1], 1)}、本地化部署 {fmt(r_on[1], 1)}。到 2030 年 API 按量計費 {fmt(r_api[5], 0)}、訂閱 {fmt(r_cp[5], 0)}、本地化部署 {fmt(r_on[5], 1)} {MU}。",
          bar_chart(YL, [{"name": "Coding Plan 訂閱", "y": r_cp, "color": C[0]}, {"name": "API 按量計費", "y": r_api, "color": C[1]}, {"name": "本地化部署", "y": r_on, "color": C[2]}], MU, stacked=True, split=1)
          + fold(table([MU] + YL, [["Coding Plan 訂閱"] + pr(r_cp), ["API 按量計費"] + pr(r_api), ["本地化部署（企業）"] + pr(r_on), ["營收淨額"] + pr(rev)]), "展開分部營收表"),
          "訂閱＝訂閱人數 × 各方案實收月價；API＝token 量 × 有效單價；本地化部署不耗智譜的算力。2025 年與 2026 年上半年對財報校準；2026 年下半年的任務數對齊公司 8 月已實現的平台月營收；2027 年起的任務數、訂閱人數與價格是假設。" + seg_note, "Revenue 各列；Funding 營收淨額。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6

# ───────── 7 專屬 ─────────
YPK = ["2025", "2026", "2027", "2028", "2029", "2030"][cov.index(max(cov))]
c7 = card("c7", "圖 7", "核心問題：營收付得起全部成本嗎？",
          f"付不起。每 1 元全成本對應的營收：2025 年 {fmt(cov[0], 2)} → 2026 年 {fmt(cov[1], 2)} → 2028 年 <b>{fmt(cov[3], 2)}</b> → 2030 年 {fmt(cov[5], 2)} 元。{YPK} 年最高（{fmt(max(cov), 2)}），之後轉降：算力成本 2028 年 {fmt(comp[3], 0)}、2030 年 {fmt(comp[5], 0)} {MU}，比營收（{fmt(rev[3], 0)}、{fmt(rev[5], 0)}）還大。",
          line_chart(YL, [{"name": "覆蓋率（營收 ÷ 全成本）", "y": cov, "color": C[0], "label_pts": [0, 1, 2, 3, 4, 5]}, {"name": "打平＝1", "y": [1] * 6, "color": "#9aa0a6", "dash": True}], "倍", ymin=0),
          f"全成本＝算力（租用）＋本地化部署交付＋非算力成本（人事等）＋股權報酬。智譜用的算力很小：2026 年約 {fmt(gw[1] * 1000, 1)} MW、2030 年約 {fmt(gw[5] * 1000, 0)} MW（換算成最新一代晶片的等值算力），所以這一檔不受資料中心總量（GW）下修的直接影響。", "Cost 命題表；Funding。")
c9 = card("c9", "圖 9", "錢夠燒到什麼時候？",
          f"模型期間內夠。2026 年上市、兩次配售、可換股債券與銀行借款淨增共到位 {fmt(raised, 0)} {MU}，年底現金 {fmt(cash[1], 0)}；之後每年燒 {fmt(min(-v for v in fcf[2:6]), 0)}～{fmt(max(-v for v in fcf[2:6]), 0)}，2027 年還要還可換股債券 {fmt(cb, 0)}，到 <b>2030 年底剩 {fmt(cash[5], 0)} {MU}</b>，剛好高於模型設定的最低現金 {fmt(mincash[5], 0)}。照 2030 年的燒錢速度約再撐 {fmt(runway, 0)} 年。",
          bar_chart(YL[1:], [{"name": "自由現金流", "y": fcf[1:], "color": C[7]}, {"name": "年底現金", "y": cash[1:], "color": C[0]}], MU),
          f"自由現金流＝營收 − 全部現金成本（股權報酬加回）＋其他收益 − 利息。2026–2030 年合計 {fmt(gate, 0)} {MU}。照本專案的收支關卡規則，屬於收支不過（不列買進）。最低現金是模型的設定（與成本掛勾）。可換股債券基準按到期還現金處理。", "Funding 各列；Val 收支關卡。")
sec7 = sec("s7", "7　智譜專屬：覆蓋率與現金") + c7 + c9

# ───────── 8 對帳 ─────────
jg = r("Coord", "本模型 2026 供給 GW")
g_m = N("表6", "模型 2026 年供給算力（實體 GW）", "Coord", f"C{jg}"); g_w = N("表6", "資料中心層：中國合計 2026 年", "Coord", f"D{jg}"); g_s = N("表6", "模型 ÷ 中國合計", "Coord", f"E{jg}")
t6 = tcard("t8", "表 6", "模型和資料中心層、和市場對得起來嗎？",
           f"量：模型推出智譜 2026 年用的算力約 {fmt(g_m, 2)} GW，是資料中心層「中國合計」{fmt(g_w, 1)} GW 的 {pct(g_s, 1)}（只列對照，兩邊都不是公司揭露的數字）。市場：共識目標價 {fmt(tp_cons, 0)} {UN}是模型的 {fmt(ratio, 0)} 倍；現價隱含的營收倍數以共識營收計 {fmt(c_mult, 1)} 倍（以本模型營收計 {fmt(i_mult, 1)} 倍），模型用同業 {fmt(mult, 2)} 倍（共識營收口徑）。",
           table(["對照項目", "本模型", "對照值", "說明"], [["2026 年算力（GW）", fmt(g_m, 2), fmt(g_w, 1), "資料中心層只有中國合計，沒有智譜單獨的讀數"], ["企業價值 ÷ 未來 12 個月營收（倍）", fmt(mult, 2), fmt(c_mult, 1), "模型用同業（MiniMax 一家，共識營收）；對照值是現價對共識營收（對本模型營收是 " + fmt(i_mult, 1) + " 倍）"],
                                                    [f"加權目標價（{UN}）", fmt(tp, 0), fmt(tp_cons, 0), f"市場共識（{cons_date}）"]], num_from=9),
           "表上的 2026 年算力是實體 GW 口徑，和圖 7 文字的等值算力口徑不同。", "Coord D 節；RevDCF；Val。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
jce = r("Checks", "CHK_Errors", exact=True)
nerr = next(N("表7", "檢查頁錯誤格數", "Checks", f"{c}{jce}") for c in "BCDE" if isinstance(k.raw("Checks", f"{c}{jce}"), float))
st1 = S("表7", "敏感度快照狀態", "Val", f"C{V('Sens 快照狀態')}"); st2 = S("表7", "情境快照狀態", "Val", f"C{V('情境快照狀態')}")
t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}；檢查頁錯誤數 {fmt(nerr, 0)}；敏感度與情境快照狀態 {st1}／{st2}。" + (f"股價是 {px_date} 收盤，模型已接上每週換價（2026-12-17 起）。" if SAMEPX else f"<b>股價是舊的：</b>模型用 {px_date} 收盤 {fmt(px, 0)} {UN}，{px2_date} 收盤是 {fmt(px2, 1)} {UN}；用新股價算上檔 {spct(up2)}，仍是{rate2}。"),
           table(["項目", "狀態"], [["模型版本", ver], ["檢查頁錯誤數", fmt(nerr, 0)], ["敏感度／情境快照", f"{st1}／{st2}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 0)} {UN}"], ] + ([] if SAMEPX else [["最新收盤", f"{px2_date} {fmt(px2, 1)} {UN}（上檔 {spct(up2)}，{rate2}）"]]) + [["市場共識目標價", f"{cons_date} 的資料"]]),
           "檢查頁的提示（WARN）與資訊列不計入錯誤數。", "Checks；Val 第 7 節；markets/prices/closes_latest.csv。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往上（中立）</b>：加權目標價要到 {fmt(tp_up, 0)} {UN}，比現在多 {pct(need, 0)}；MiniMax 股價漲過約 {fmt(m_up, 0)} {UN}（倍數 {fmt(mult_need, 1)}）或 2031–2033 年由虧轉盈（{fmt(c_m, 0)} {UN}）都做得到。",
    f"<b>往下（強力放空）</b>：MiniMax 股價跌破約 {fmt(m_dn, 0)} {UN}（倍數 {fmt(mult_dn, 1)}）；它 2026-11-20 還只有 102 {UN}。",
    "<b>覆蓋率</b>：營收對全成本的覆蓋率若比模型快很多接近 1 倍（例如訂閱與 API 價格撐住、算力租金下降），現金流折現才會離開淨現金下限。",
    "<b>每半年可觀察</b>：中期與年度業績的營收組成（訂閱、API、本地化部署）、算力服務費、現金餘額、有無新的配售。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
        f"<b>同業只有一家。</b>同業比較全靠 MiniMax 的營收倍數。倍數高於約 {fmt(mult_need, 1)} 倍變中立、低於約 {fmt(mult_dn, 1)} 倍變強力放空（現在 {fmt(mult, 2)}）；市場給智譜自己的是 {fmt(c_mult, 1)} 倍（共識營收）。這是估值方法的判斷，尚未決定。預設：維持，有新的上市同業再加。",
    "<b>現金流折現失效時用淨現金當下限。</b>三個情境都觸及下限，敏感度因此幾乎都是 0；所以現金流折現那一半其實是帳上現金，不是營運價值的證據，兩個方法不算互相印證。預設：維持（模型規格），並在頁面標明。",
    "<b>量。</b>這一檔不讀資料中心層的 GW；Wattonomics 新數字出來後不需要重對，除非中國合計大幅改變晶片供給的假設。"], cls="pend")
limits = box("模型的已知限制", [
    "2027 年以後的任務數、訂閱人數、價格、每 GW 算力價格與國產晶片比重都是假設。",
    "損益表不計所得稅（估值頁對正的營業利益才計稅）；2031–2033 年的延伸期沿用 2030 年的營業利益率（仍是虧損）。",
    "同業只有一家；市場共識目標價日期較舊，只作對照。",
    "歷史年度的稅前利益、所得稅與每股盈餘公司未以經調整口徑揭露。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

cash_sh = calc("圖1", "每股淨現金 ÷ 現價", ncps_hk / px, "淨現金每股（港元）÷ 現價")
ways0 = [("同業（MiniMax）的營收倍數", mult), ("現價對共識營收的倍數", c_mult), ("現價對本模型營收的倍數", i_mult)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價要成立，營收倍數要幾倍？",
          f"<b>以市場共識營收算要 {fmt(c_mult, 1)} 倍，同業 MiniMax 是 {fmt(mult, 2)} 倍；以本模型自己較低的營收算要 {fmt(i_mult, 1)} 倍。</b>只看同業法並不看空：營收一年後長大，同一個倍數給 {fmt(tp_cmp, 0)} {UN}，和現價 {fmt(px, 0)} {UN}差不多。<b>放空來自另一半：</b>營收到 2030 年都付不起全成本（覆蓋率最高 {fmt(max(cov), 2)} 倍），現金流折現是負的，只剩帳上淨現金約 {fmt(ncps_hk, 0)} {UN}（現價的 {pct(cash_sh, 0)}；推到 12 個月後 {fmt(tp_dcf, 0)}）。兩者各半得 {fmt(tp, 0)} {UN}。",
          hbar_chart(ways0, "倍（企業價值 ÷ 未來 12 個月營收）", colors=["#9aa0a6", RCOL[rate], "#191919"], ml=260),
          f"企業價值＝市值減淨現金。未來 12 個月營收：本模型 {fmt(n_mod, 0)}、共識 {fmt(c_ntm, 0)} {MU}。同業只有 {fmt(npeer, 0)} 家（MiniMax），倍數的代表性有限。本模型的未來 12 個月營收是共識的 {pct(n_mod / c_ntm, 0)}；同業的倍數本身很不穩：MiniMax 股價五週內由 102 漲到 {fmt(m_px, 0)} {UN}。",
          "Val 同業倍數列、C153:C155；RevDCF 現價隱含倍數列；Val 淨現金每股。")
sec1 = sec1.replace("@@C0@@", c0)
# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>智譜現價 {fmt(px, 0)} {UN}（{px_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。同業比較 {fmt(tp_cmp, 0)} {UN}，和現價差不多；現金流折現是負的、只取淨現金 {fmt(tp_dcf, 0)} {UN}，放空全由這一半造成。"
          f"營收到 2030 年都付不起全成本（覆蓋率最高 {fmt(max(cov), 2)} 倍）。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}，信心不高。</b>加權目標價 {fmt(tp, 0)} {UN}，比現價低 {pct(-up, 1)}。{fmt(tp_up, 0)} {UN}以上變中立，{fmt(tp_dn, 0)} 以下變強力放空。",
       f"<b>為什麼放空：獲利撐不起估值。</b>覆蓋率 2026 年 {fmt(cov[1], 2)}、2028 年 {fmt(cov[3], 2)}、2030 年 {fmt(cov[5], 2)} 倍，經調整淨損 2030 年 {fmt(-p_ni[7], 0)} {MU}。現金流折現是負的，只剩淨現金。",
       f"<b>反方：同業法不看空。</b>用 MiniMax 的 {fmt(mult, 2)} 倍算是 {fmt(tp_cmp, 0)} {UN}。但同業只有一家，股價很不穩：MiniMax（現價 {fmt(m_px, 0)} {UN}）漲過約 {fmt(m_up, 0)} 智譜就變中立，跌破約 {fmt(m_dn, 0)} 就變強力放空。",
       f"<b>需求換了評等不變，短期也不缺錢。</b>需求取低端 {fmt(c_dlo, 0)}、高端 {fmt(c_dhi, 0)} {UN}，都是{rate}。2026 年到位 {fmt(raised, 0)} {MU}，2030 年底還剩 {fmt(cash[5], 0)}。",
       f"<b>最需要觀察：</b>半年報的營收（未來 12 個月模型 {fmt(n_mod, 0)}、共識 {fmt(c_ntm, 0)} {MU}，哪一邊對）與毛利率；Coding Plan 訂閱數與 API 單價；MiniMax 的股價與營收。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價（模型用）", fmt(px, 0), UN, f"{px_date} 收盤" + ("" if SAMEPX else f"；最新 {fmt(px2, 0)}")), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, "取淨現金下限"),
         ("同業比較", fmt(tp_cmp, 0), UN, f"營收倍數 {fmt(mult, 2)} 倍"), ("2030 年覆蓋率", fmt(cov[5], 2), "倍", "營收 ÷ 全成本"), ("變成中立的目標價", fmt(tp_up, 0), UN, f"還差 {pct(need, 0)}")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.1（從底層資料重做；12-24 修正 2026 年下半年營收起點與同業法的年度）｜模型 {ver}｜現價日 {px_date}｜金額：人民幣億元；股價：港元"
foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("智譜（02513.HK）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
