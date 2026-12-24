"""ABB 個股閱讀頁（從底層資料重做）。
資料：company-models ABB 個股模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
ABB 的活頁簿結構（瑞士法郎股價、美元報表、A／B／C 三情境、Sens 兩段）與硬體標準版不同，所以不用 simple.py。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 markets/stock_pages/src/abb.py 輸出.html 清單.json"""
from bk import *

P = "ABB"
k = K(P, "abb/dist/*ABB個股模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "瑞士法郎", "十億美元"
SC = ["順利（A）", "基準（B）", "不如預期（C）"]
V = lambda lab, **kw: r("Val", lab, **kw)
IN = lambda key: N("表1", f"輸入 {key}", "In", f"E{r('In', key, exact=True)}")

# ───────── 基本數字 ─────────
jp = r("In", "px_chf", exact=True)
px = N("橫幅", "現價", "In", f"E{jp}"); px_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "現價日", "In", f"B{jp}")).group(1)
px2, px2_date = latest_px(P, "ABBN.SW")
SAMEPX = px2_date == px_date and abs(px2 - px) < 0.01
fx = N("橫幅", "每美元兌瑞士法郎", "In", f"E{r('In', 'fx', exact=True)}")
pxu = N("橫幅", "現價（美元）", "Val", f"B{V('現價（美元）')}")
tp = N("橫幅", "加權目標價", "Val", f"B{V('目標價（DCF 與 Comparable 加權）')}"); tpu = N("橫幅", "加權目標價（美元）", "Val", f"B{V('加權目標價（美元）')}")
tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"B{V('DCF 目標價（情境加權）')}"); tp_cmp = N("橫幅", "同業比較目標價", "Val", f"B{V('Comparable 目標價（市場主流')}")
tp_cons = N("橫幅", "市場共識目標價", "Val", f"B{V('市場共識目標價')}")
U = lambda v: v / px - 1
up = calc("橫幅", "上檔", U(tp), "加權目標價 ÷ 現價 − 1（瑞士法郎）")
assert abs(up - (tpu / pxu - 1)) < 1e-6
rate = rating(up)
assert rate == S("橫幅", "模型投資建議", "Val", f"B{V('投資建議')}")
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)
w_dcf = IN("tp_w_dcf"); wS = [IN("tp_wA"), IN("tp_wB"), IN("tp_wC")]
dn = calc("圖1", "降到放空的目標價界線", px * 0.75, "現價 × (1 − 25%)")
gap = calc("圖1", "離放空界線", tp / dn - 1, "加權目標價 ÷ 放空界線 − 1")
tp_up = calc("圖1", "升到買進的目標價界線", px * 1.25, "現價 × (1 + 25%)")
gap2 = calc("圖1", "目標價再少多少變放空", 1 - dn / tp, "1 − 放空界線 ÷ 加權目標價")
SHORT = rate == "放空"
dps_chf = calc("命題", "12 個月內股利（瑞士法郎）", IN("dps_tgt") * fx, "In dps_tgt（美元）× 每美元兌瑞士法郎")
to_n = calc("圖1", "回到中立需要的目標價變動", dn / tp - 1, "放空界線 ÷ 加權目標價 − 1")
px_n = calc("圖1", "回到中立需要的股價變動", (tp / 0.75) / px - 1, "加權目標價 ÷ 0.75 ÷ 現價 − 1")
dcfS = row("表2", "DCF 情境價值推到 12 個月後（瑞士法郎）", "Val", V("DCF 情境價值推到 12 個月後（瑞士法郎）"), "BCD", SC)
evS = row("表2", "企業價值", "Val", V("企業價值 EV"), "BCD", SC); tvs = row("表2", "終值占企業價值", "Val", V("其中：終值現值占 EV"), "BCD", SC)
wacc = N("表2", "WACC", "Val", f"B{V('WACC')}"); g = N("表2", "永續成長率", "Val", f"B{V('永續成長率 g')}")
pe_med = N("表2", "同業前瞻本益比中位數", "Val", f"B{V('同業前瞻 P/E 中位數', exact=False)}")
eps_f = N("表2", "12 個月後的前瞻 EPS（美元，FY2028，調整後）", "Val", f"B{V('調整後前瞻 EPS')}")
rob_ps = N("表2", "每股 Robotics 價值（美元）", "Val", f"B{V('每股 Robotics')}")
fx_date = re.search(r"(\d{4}-\d\d-\d\d)", S("表7", "匯率日期", "In", f"B{r('In', 'fx', exact=True)}")).group(1)
r_dcf, r_cmp = rating(U(tp_dcf)), rating(U(tp_cmp))
peers = []
for j in range(V("同業", exact=True) + 1, V("並列（不進中位數）")):
    nm = k.raw("Val", f"A{j}")
    if isinstance(nm, str):
        peers.append((f"{nm}（{k.raw('Val', f'B{j}')}）", N("表2", f"{nm} 前瞻本益比", "Val", f"C{j}")))
pe27 = row("表3", "現價 ÷ FY2027 EPS（模型）", "Val", V("現價 ÷ FY2027 EPS（模型）"), "BCD", SC)
pe28 = row("表3", "現價 ÷ FY2028 EPS（模型）", "Val", V("現價 ÷ FY2028 EPS（模型）"), "BCD", SC)
pe27c = N("表3", "現價 ÷ FY2027 EPS（共識）", "Val", f"B{V('現價 ÷ FY2027 EPS（共識）')}")

# 反向 DCF
R = lambda lab: N("表4", lab, "RevDCF", f"B{r('RevDCF', lab)}")
ev_x = R("EV 需放大為模型的倍數"); im_opm = R("現價隱含的平均營業利益率"); m_opm = R("模型：FY2027–FY2032 平均營業利益率")
im_rev = R("現價隱含的 FY2027 營收"); m_rev27 = R("模型 FY2027 營收"); im_w = R("現價隱含的 WACC"); im_pe = R("現價隱含的前瞻 P/E")

# 敏感度（Sens：兩段，加權目標價美元）
tv = []
for j in sorted(k.idx["Sens"]):
    a = k.raw("Sens", f"A{j}")
    if isinstance(a, str) and isinstance(k.raw("Sens", f"G{j}"), float) and not a.startswith(("參數", "檢查", "快照")):
        lo = k.raw("Sens", f"D{j}"); hi = k.raw("Sens", f"F{j}")
        lo = N("圖3", f"{a} 低：相對基準", "Sens", f"D{j}") if isinstance(lo, float) else 0.0
        hi = N("圖3", f"{a} 高：相對基準", "Sens", f"F{j}") if isinstance(hi, float) else 0.0
        tv.append((a, lo, hi, j))
nz = sorted([x for x in tv if max(abs(x[1]), abs(x[2])) > 1e-9], key=lambda x: -max(abs(x[1]), abs(x[2])))
def scase(key, col, nm):
    j = next(x[3] for x in tv if x[0].startswith(key))
    return calc("圖1b", nm + "（瑞士法郎）", N("圖1b", nm + "（美元）", "Sens", f"{col}{j}") * fx, f"Sens!{col}{j} × 每美元兌瑞士法郎")
c_wlo = scase("Wattonomics 配電", "C", "Wattonomics 設施支出 ×0.8"); c_whi = scase("Wattonomics 配電", "E", "Wattonomics 設施支出 ×1.2")
c_slo = scase("ABB 占 Wattonomics", "C", "ABB 份額取低"); c_shi = scase("ABB 占 Wattonomics", "E", "ABB 份額取高")
c_elo = scase("Electrification 非資料中心", "C", "電氣化非資料中心成長取低"); c_mlo = scase("Electrification Operational", "C", "電氣化利潤率取低"); c_mhi = scase("Electrification Operational", "E", "電氣化利潤率取高")
c_wc = scase("情境權重", "C", "全給保守情境"); c_wa = scase("情境權重", "E", "全給樂觀情境")
c_wacc = scase("WACC", "C", "WACC 低 1 個百分點"); c_wacch = scase("WACC", "E", "WACC 高 1 個百分點"); c_pel = scase("同業前瞻 P/E", "C", "同業本益比中位數減 2 倍"); c_fx = scase("匯率", "C", "美元兌瑞士法郎低 5%"); c_dw = scase("DCF 權重", "E", "現金流折現權重 70%"); c_pe = scase("同業前瞻 P/E", "E", "同業本益比中位數加 2 倍")
c_rob0 = scase("Robotics 價值算零：低", "C", "Robotics 價值算零"); c_robw = scase("Robotics 價值算零，而且", "C", "Robotics 算零且設施支出照上游原路徑"); c_wp = scase("2031–2032 年設施支出", "C", "設施支出照上游原路徑")
cases = [("模型目標價（三情境加權）", tp), ("Robotics 價值算零", c_rob0), ("Robotics 算零且設施支出照上游原路徑", c_robw), ("量：2031–2032 年設施支出照上游原路徑", c_wp), ("量：Wattonomics 設施支出 ×0.8", c_wlo), ("量：Wattonomics 設施支出 ×1.2", c_whi), ("量：ABB 份額取低", c_slo), ("量：ABB 份額取高", c_shi),
         ("電氣化非資料中心成長取低", c_elo), ("電氣化利潤率取低", c_mlo), ("電氣化利潤率取高", c_mhi), ("WACC 低 1 個百分點", c_wacc), ("WACC 高 1 個百分點", c_wacch), ("同業本益比中位數加 2 倍", c_pe), ("同業本益比中位數減 2 倍", c_pel), ("美元兌瑞士法郎低 5%", c_fx), ("現金流折現權重 70%", c_dw), ("全給保守情境", c_wc), ("全給樂觀情境", c_wa)]
c_up = [calc("圖1b", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]; c_rate = [rating(u) for u in c_up]
n_same = sum(1 for x in c_rate if x == rate); n_short = sum(1 for x in c_rate if x == "放空")
c_max = max(v for _, v in cases)
cross = "、".join(nm.replace("量：", "") for (nm, v), rt in zip(cases[1:], c_rate[1:]) if rt == "放空" and "全給" not in nm)

# ───────── 損益（情境 B） ─────────
PY = "CDEFGHIJKL"; PL_ = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030", "2031", "2032"]
jb = r("PL", "情境 B（基準）")
plr = lambda nm, lab: row("表5", nm, "PL", r("PL", lab, after=jb), PY, PL_)
p_rev = plr("營收", "營收"); p_gm = plr("毛利率", "毛利率"); p_op = plr("營業利益", "營業利益（Income"); p_opm = plr("營業利益率", "營業利益率")
p_ni = plr("稅後淨利（歸屬 ABB）", "稅後淨利"); p_eps = plr("EPS（基本；美元）", "EPS"); p_ebita = plr("集團 Operational EBITA 率", "集團 Operational EBITA 率")
p_el = plr("電氣化營收", "電氣化營收"); p_mo = plr("馬達驅動營收", "馬達驅動營收"); p_au = plr("自動化營收", "自動化營收")
p_dc = plr("電氣化：資料中心營收", "電氣化：資料中心營收"); p_wat = plr("Wattonomics 配電＋UPS 設施支出", "Wattonomics 配電"); p_sh = plr("ABB 份額", "ABB 資料中心營收占"); p_dcg = plr("資料中心占集團營收", "資料中心占集團營收")
i28 = PL_.index("2028"); i32 = PL_.index("2032"); i26 = PL_.index("2026"); i27 = PL_.index("2027")
wat_pk = PL_[max(range(2, 10), key=lambda i: p_wat[i])]
wat_chg = calc("圖6", "Wattonomics 設施支出 2032 相對高峰", p_wat[i32] / max(p_wat[2:]) - 1, "PL 2032 ÷ 高峰年 − 1")
dc_chg = calc("圖6", "資料中心營收 2032 相對高峰", p_dc[i32] / max(p_dc[2:]) - 1, "PL 2032 ÷ 高峰年 − 1")
dc_pk = PL_[max(range(2, 10), key=lambda i: p_dc[i])]
eps_cagr = calc("表5", "EPS 年複合成長 2026–2032", (p_eps[i32] / p_eps[i26]) ** (1 / 6) - 1, "(EPS 2032 ÷ 2026)^(1/6) − 1")
cons_eps27 = IN("cons_eps27"); cons_rev27 = IN("cons_rev27")

wver = "Wattonomics " + re.search(r"快照 \S*?(v\d+\.\d+\.\d+)", S("圖6", "Wattonomics 快照", "Wat", "A1")).group(1)
# ───────── 1 命題 ─────────
intro = (f"模型的命題：ABB 的 AI 資料中心暴露有多大，現價是否已經把它算進去。ABB 有三個分部：電氣化（Electrification，含資料中心的配電與不斷電系統）、馬達驅動（Motion）、自動化（Automation）。"
         f"資料中心營收 ABB 不揭露，模型用 Wattonomics 的「配電＋UPS 設施支出」乘上 ABB 的份額推估 [Assumed]。財報金額為十億美元，股價與目標價為瑞士法郎（每美元 {fmt(fx, 4)} 瑞士法郎）；會計年度＝日曆年。"
         + f"<br><b>營運因果與評等：</b>資料中心營收 {dc_pk} 年見頂（占集團 {pct(max(p_dcg[2:]), 0)}），2029 年隨 Wattonomics 設施支出回落、2031 年起假設持平，其餘事業每年成長約 {pct(IN('g_mo27'), 0)}～{pct(IN('g_el27'), 0)}、集團 Operational EBITA 率維持約 {pct(p_ebita[i28], 0)}，每股盈餘 2026–2032 年複合 {pct(eps_cagr, 1)}；"
           f"這樣的成長撐不起現價，所以兩個方法都低於現價。目標價先用美元算、再乘匯率變成瑞士法郎；模型 v0.2.0 起匯率與股價用同一天、每週一起更新（舊版匯率停在 2026-11-13，單這一項就把評等推到放空）。")
c1 = card("c1", "圖 1b", "把量換掉、把關鍵假設換掉，評等會變嗎？",
          (f"<b>會，一半回到中立：{len(cases)} 種讀法裡 {n_same} 種仍是放空，{len(cases) - n_same} 種回到中立；最高的 {fmt(c_max, 1)} {UN}也低於現價。</b>模型目標價只比放空界線（{fmt(dn, 1)} {UN}）低 {pct(-gap, 1)}，"
           + "、".join(nm.replace("量：", "") for (nm, v), rt in zip(cases[1:], c_rate[1:]) if rt == "中立" and "全給" not in nm) + "，任一項就回到中立。") if SHORT else
          f"<b>會：{len(cases)} 種讀法裡 {n_short} 種變成放空，{n_same} 種仍是{rate}；最高的 {fmt(c_max, 1)} {UN}也低於現價。</b>模型目標價離放空界線（{fmt(dn, 1)} {UN}）只有 {pct(gap2, 1)}，會跨過界線的有：{cross}。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 1)}"), ml=300)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 2), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"相對 {px_date} 收盤 {fmt(px, 2)} {UN}。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。這一檔的「量」是資料中心的配電與 UPS 支出（讀 Wattonomics）。各讀法是模型一次改一項後的加權目標價（模型以美元計，本頁乘匯率換成瑞士法郎）。",
          "Sens 兩段；Val 第 0 節。")
props = [["資料中心營收", f"⁠2026 年 {fmt(p_dc[i26], 1)} → {dc_pk} 年高峰 {fmt(max(p_dc[2:]), 1)} → 2032 年 {fmt(p_dc[i32], 1)} {MU}；占集團 2026 年 {pct(p_dcg[i26], 0)}、2028 年 {pct(p_dcg[i28], 0)}、2032 年 {pct(p_dcg[i32], 0)}", "ABB 不揭露；Wattonomics 設施支出 × 份額（份額 [Assumed]）"],
         ["其他事業", f"⁠電氣化非資料中心、馬達驅動、自動化每年成長約 {pct(IN('g_mo27'), 0)}～{pct(IN('g_el27'), 0)}（2027 年）", "2027 年與 2032 年兩端設定、中間線性 [Assumed]"],
         ["利潤率", f"⁠集團 Operational EBITA 率 2026 年 {pct(p_ebita[i26], 1)}、2028 年 {pct(p_ebita[i28], 1)}、2032 年 {pct(p_ebita[i32], 1)}", "Operational EBITA 是 ABB 的調整後指標"],
         ["每股盈餘", f"⁠2026 年 {fmt(p_eps[i26], 2)} → 2028 年 {fmt(p_eps[i28], 2)} → 2032 年 {fmt(p_eps[i32], 2)} 美元（年複合 {pct(eps_cagr, 1)}）", f"共識 2027 年 {fmt(cons_eps27, 2)} 美元（Yahoo，Interested-party）"],
         ["估值", f"現金流折現（WACC {pct(wacc, 1)}）與同業前瞻本益比 {fmt(pe_med, 1)} 倍各半", f"同業 {len(peers)} 家，倍數為 Yahoo 彙整（Interested-party）"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題的答案：<b>AI 暴露有限，現價已經算進去還有餘。</b>資料中心最多只占集團營收 {pct(max(p_dcg[2:]), 0)}；現價是模型 2027 年每股盈餘的 {fmt(pe27[1], 1)} 倍（未加回收購攤銷；以共識每股盈餘算是 {fmt(pe27c, 1)} 倍），高於同業中位數 {fmt(pe_med, 1)} 倍。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標 [Assumed] 的項目在模型裡沒有公司揭露或第三方數字可對。", "PL 情境 B、In、Val。")
sec1 = sec("s1", "1　命題與核心問題", intro) + "@@C0@@" + c1 + t1

# ───────── 2 估值 ─────────
four = [("現金流折現（三情境加權）", tp_dcf), ("同業比較（前瞻本益比）", tp_cmp), ("加權（主要目標價）", tp), ("市場共識（Yahoo 賣方平均）", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"模型的兩個方法都低於現價 {fmt(px, 2)} {UN}：現金流折現 {fmt(tp_dcf, 2)}（單獨看是{r_dcf}）、同業比較 {fmt(tp_cmp, 2)}（單獨看是{r_cmp}），加權 <b>{fmt(tp, 2)} {UN}（{spct(up)}）</b>。只有市場共識目標價 {fmt(tp_cons, 2)} {UN}高於現價（賣方平均，屬 Interested-party）。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 1)}"), ml=260),
          f"現金流折現：無槓桿自由現金流、WACC {pct(wacc, 2)}、永續成長 {pct(g, 1)}，情境價值以股權成本推到 12 個月後；情境權重 A／B／C＝{pct(wS[0], 0)}／{pct(wS[1], 0)}／{pct(wS[2], 0)}。同業比較：同業前瞻本益比中位數 {fmt(pe_med, 2)} 倍 × 12 個月後的前瞻每股盈餘（2028 年，情境加權，加回收購攤銷以對齊同業口徑）{fmt(eps_f, 2)} 美元，再加每股 Robotics 價值 {fmt(rob_ps, 2)} 美元（獲利不含這塊、現金流折現有加回，所以同業法也要加）。現金流折現權重 {pct(w_dcf, 0)}。美元價值乘每美元 {fmt(fx, 4)} 瑞士法郎。", "Val 第 0、0.1、0.2 節。")
rel = [calc("表2", f"情境價值相對現價 {s}", U(v), "情境價值 ÷ 現價 − 1") for s, v in zip(SC, dcfS)]
t2 = tcard("t2", "表 2", "三個情境的現金流折現各值多少？同業倍數是多少？",
           f"順利 {fmt(dcfS[0], 1)}、<b>基準 {fmt(dcfS[1], 1)}</b>、不如預期 {fmt(dcfS[2], 1)} {UN}，三個都低於現價；終值占企業價值約 {pct(tvs[1], 0)}。",
           table(["項目"] + SC, [[f"現金流折現價值（{UN}，12 個月後）"] + [fmt(v, 2) for v in dcfS], ["相對現價"] + [spct(v, 0) for v in rel], [f"企業價值（{MU}）"] + [fmt(v, 1) for v in evS], ["終值占企業價值"] + [pct(v, 0) for v in tvs],
                                    ["現價 ÷ 2027 年每股盈餘（倍）"] + [fmt(v, 1) for v in pe27], ["現價 ÷ 2028 年每股盈餘（倍）"] + [fmt(v, 1) for v in pe28]])
           + table(["同業", "前瞻本益比（倍）"], [[esc(a), fmt(b, 2)] for a, b in peers] + [["中位數", fmt(pe_med, 2)]]),
           f"同業倍數為 Yahoo 彙整的賣方預估換算（Interested-party）。現價對共識 2027 年每股盈餘是 {fmt(pe27c, 1)} 倍（股價與每股盈餘同用美元）。", "Val 第 0.1、0.2、3 節。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
f2 = lambda x: "／".join(spct(v) for v in x[1:3])
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"{len(tv)} 項裡 {len(nz)} 項會讓目標價變動，但都不大：最大的是{nz[0][0]}（{f2(nz[0])}），其次是{nz[1][0]}（{f2(nz[1])}）與{nz[2][0]}（{f2(nz[2])}）。" + (f"要回到中立只要高 {pct(to_n, 1)}，很多項都做得到；要升到買進得多 {pct(tp_up / tp - 1, 0)}，沒有一項做得到。" if SHORT else f"要升到買進得多 {pct(tp_up / tp - 1, 0)}，沒有一項做得到；要跌到放空只差 {pct(gap2, 1)}（{cross}都會跨過）。"),
          tornado([x[:3] for x in nz[:14]]),
          "一次只改一項、其餘不動。上段（DCF 參數與權重）是閉式公式，下段（經營輸入）是整本重算的快照。圖上列變動最大的 14 項；括號內依序是低／高設定的結果，「0」代表該項只有單邊。", "Sens 兩段。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
t4 = card("t4", "表 4", "股價要成立，什麼必須是真的？",
          f"現金流折現要成立，企業價值要放大到模型的 <b>{fmt(ev_x, 2)} 倍</b>：等於 2027–2032 年平均營業利益率由 {pct(m_opm, 1)} 提高到 {pct(im_opm, 1)}，或 2027 年營收由 {fmt(m_rev27, 1)} 放大到 {fmt(im_rev, 1)} {MU}，或 WACC 由 {pct(wacc, 1)} 降到 {pct(im_w, 1)}。同業比較：現價是 12 個月後前瞻每股盈餘的 {fmt(im_pe, 1)} 倍，同業中位數 {fmt(pe_med, 1)} 倍。",
          table(["一次只動一項", "模型基準", "現價隱含"], [["2027–2032 年平均營業利益率", pct(m_opm, 1), pct(im_opm, 1)], [f"2027 年營收（{MU}）", fmt(m_rev27, 1), fmt(im_rev, 1)], ["WACC", pct(wacc, 1), pct(im_w, 1)], ["前瞻本益比（倍）", fmt(pe_med, 1) + "（同業）", fmt(im_pe, 1)]]),
          "前三列是反解「基準情境現金流折現價值＝現價」，一次只動一項；第四列只看同業比較。", "RevDCF 各節。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
fy = [("" if i < 3 else " 預估") for i in range(10)]
pr = lambda vals, d=2, p=False: [("—" if v is None else pct(v, 1) if p else fmt(v, d)) for v in vals]
t5 = tcard("t6", "表 5", "標準損益表（美國會計準則；2023–2025 年實績，2026–2032 年基準情境預估）",
           f"營收 2025 年 {fmt(p_rev[2], 1)} → 2026 年 {fmt(p_rev[i26], 1)} → 2028 年 {fmt(p_rev[i28], 1)} → 2032 年 {fmt(p_rev[i32], 1)} {MU}；營業利益率約 {pct(p_opm[i27], 0)} 上下持平。每股盈餘 2026 年 {fmt(p_eps[i26], 2)}、2028 年 {fmt(p_eps[i28], 2)}、2032 年 {fmt(p_eps[i32], 2)} 美元。",
           table([MU] + [y + f for y, f in zip(PL_, fy)], [["營收"] + pr(p_rev, 1), ["　電氣化"] + pr(p_el, 1), ["　　其中資料中心"] + pr(p_dc, 1), ["　馬達驅動"] + pr(p_mo, 1), ["　自動化"] + pr(p_au, 1), ["　毛利率"] + pr(p_gm, p=True), ["營業利益"] + pr(p_op, 1), ["　營業利益率"] + pr(p_opm, p=True),
                  ["稅後淨利（歸屬 ABB）"] + pr(p_ni, 2), ["每股盈餘（美元）"] + pr(p_eps, 2)]),
           "「—」＝未拆分或未重編。資料中心營收是模型拆分（ABB 不揭露）。2026 年起不含 Robotics（停業單位）。", "PL 情境 B。")
sec5 = sec("s5", "5　損益") + t5

# ───────── 6 驅動因子 ─────────
c6 = card("c6", "圖 6", "資料中心這塊有多大？之後往哪裡走？",
          f"跟著 Wattonomics 走到 2030 年，2031、2032 年改成持平（假設）：配電＋UPS 設施支出 {wat_pk} 年最高 {fmt(max(p_wat[2:]), 1)} {MU}，2032 年較高峰 {spct(wat_chg, 0)}；ABB 份額約 {pct(p_sh[i27], 1)}，資料中心營收 {dc_pk} 年最高 {fmt(max(p_dc[2:]), 1)}、2032 年 {spct(dc_chg, 0)}。<b>本庫對 AI 硬體年新增量偏空（Wattonomics 已下修），模型讀的正是下修後的 {wver}；對 ABB 的影響有限</b>：設施支出 ×0.8 只讓目標價變 {spct(c_wlo / tp - 1)}" + ("；反過來 ×1.2（" + spct(c_whi / tp - 1) + "）就足以回到中立。" if SHORT else ("，但已足以跨過放空界線。" if rating(U(c_wlo)) == "放空" else "，評等不變。")),
          bar_chart(PL_[2:], [{"name": "ABB 資料中心營收", "y": p_dc[2:], "color": C[0]}, {"name": "其餘營收", "y": [a - b for a, b in zip(p_rev[2:], p_dc[2:])], "color": C[2]}], MU, stacked=True, split=1)
          + fold(table([MU] + PL_[2:], [["Wattonomics 配電＋UPS 設施支出"] + pr(p_wat[2:], 1), ["ABB 份額"] + pr(p_sh[2:], p=True), ["ABB 資料中心營收"] + pr(p_dc[2:], 1), ["占集團營收"] + pr(p_dcg[2:], p=True)]), "展開資料中心推導表"),
          f"資料中心營收＝Wattonomics 配電＋UPS 設施支出（機櫃外的電力設備）× ABB 份額；2025、2026 年以資料中心占電氣化營收的比例校準 [Assumed]。Wattonomics 快照版本 {wver}。", "PL 情境 B 第 80–83 列；In C 節。")
sec6 = sec("s6", "6　驅動因子（資料中心暴露）") + c6

# ───────── 9 資料狀態 ─────────
st = S("表7", "敏感度快照狀態", "Sens", f"D{r('Sens', '模型狀態')}")
chk = N("表7", "敏感度閉式公式核對", "Sens", f"C{r('Sens', '檢查：閉式公式')}")
t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}；敏感度快照狀態 {st}；閉式公式核對差 {fmt(chk, 0)}。" + (f"股價是 {px_date} 收盤，與價格檔最新一筆相同。" if SAMEPX else f"<b>股價不同步：</b>價格檔最新 {px2_date} {fmt(px2, 2)} {UN}。"),
           table(["項目", "狀態"], [["模型版本", ver], ["敏感度快照", st], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 2)} {UN}"], ["匯率", f"每美元 {fmt(fx, 4)} 瑞士法郎（{fx_date}，與股價同一天；每週換價一起更新）"]]),
           "敏感度下段是建置時的快照，改輸入後須重跑。", "README；Sens；In A 節；markets/prices/closes_latest.csv。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    *([f"<b>往上（回到中立）</b>：加權目標價高於 {fmt(dn, 2)} {UN}即是，只差 {pct(to_n, 1)}；股價跌約 {pct(-px_n, 1)} 也會回到中立。",
       f"<b>往下（強力放空）</b>：加權目標價要低於 {fmt(px * 0.5, 2)} {UN}；全給保守情境（{fmt(c_wc, 2)}）也還不到。"] if SHORT else
      [f"<b>往下（放空）</b>：加權目標價低於 {fmt(dn, 2)} {UN}即是，只差 {pct(gap2, 1)}；股價再漲約 {pct((tp / 0.75) / px - 1, 1)} 也會變成放空。",
       f"<b>往上（買進）</b>：加權目標價要到 {fmt(tp_up, 2)} {UN}；單項敏感度都做不到。"]),
    "<b>每季可觀察</b>：電氣化在手訂單與資料中心訂單的說法、Operational EBITA 率、Wattonomics 對配電與 UPS 支出的下一版數字。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    "<b>收購攤銷</b>占營收 0.5%（0.3%–0.8%）是假設：公司把攤銷放在 Operational EBITA 與營業利益之間，沒有取得拆分數字。",
    "<b>進行中的交易</b>：Robotics 出售（公司目標 2026 年底前完成）與 Rotork 收購（2026 年 7 月宣布，預計 2027 上半年交割）的最新進度沒有查到；Rotork 未放進模型。",
    "<b>資料中心占電氣化的校準</b>是假設；ABB 若揭露資料中心營收，應直接校準。",
    f"<b>Wattonomics 快照</b>：模型讀的是 {wver}；Wattonomics 再改版時，資料中心營收與份額要一起重對。"], cls="pend")
limits = box("模型的已知限制", [
    "資料中心營收 ABB 不揭露，整塊是模型拆分。",
    "同業本益比來自單一資料商彙整的賣方預估；共識每股盈餘是 2026-11-17 的，只有股價每週更新。",
    "沒有 ABB 自己的十年前瞻倍數，所以同業比較法沒有做歷史倍數調整，與其他個股不同。",
    "Robotics（停業單位）以估計價值另計，不在損益表內。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

# ───────── 圖 1 ─────────
ways0 = [(f"現金流折現：{SC[2]}", dcfS[2]), (f"現金流折現：{SC[1]}", dcfS[1]), (f"現金流折現：{SC[0]}", dcfS[0]), ("加權目標價", tp), ("同業比較（前瞻本益比 {:.1f} 倍）".format(pe_med), tp_cmp), (f"現價（{px_date}）", px), ("市場共識目標價", tp_cons)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價相當於模型的哪一種讀法？",
          f"<b>哪一種都不是：現價 {fmt(px, 2)} {UN}高於三個情境的現金流折現（{fmt(dcfS[2], 1)}～{fmt(dcfS[0], 1)}），也高於照同業本益比算的 {fmt(tp_cmp, 1)}；只有賣方的共識目標價 {fmt(tp_cons, 1)} 在現價之上。</b>"
          f"偏貴的理由：資料中心最多只占營收 {pct(max(p_dcg[2:]), 0)}，其餘是成長個位數的電網、工業與馬達事業，現價卻是模型 2027 年每股盈餘的 {fmt(pe27[1], 1)} 倍（同業 {fmt(pe_med, 1)} 倍）。" + (f"為什麼是放空、又為什麼說它貼著邊界：扣除 12 個月內股利 {fmt(dps_chf, 2)} {UN}後，加權目標價比放空界線低 {pct(-gap, 1)}，剛好跨過 −25%，貼著邊界。" if SHORT else f"為什麼還是{rate}：加權目標價只比放空界線高 {pct(gap, 1)}，貼著邊界。"),
          hbar_chart(ways0, UN, colors=["#9aa0a6", C[0], C[1], RCOL[rate], C[2], "#191919", "#9aa0a6"], ref=(px, f"現價 {fmt(px, 1)}"), ml=300),
          f"現金流折現是以股權成本推到 12 個月後的情境價值；同業比較＝同業中位數 × 2028 年每股盈餘（情境加權、加回收購攤銷）＋每股 Robotics 價值；兩者各半得加權目標價。共識目標價為 Yahoo 彙整的 27 家賣方平均（Interested-party）。",
          "Val 第 0、0.1、0.2 節；In A 節。")
sec1 = sec1.replace("@@C0@@", c0)

# ───────── 橫幅、重點觀察 ─────────
alt_r = next((x for x in (rating(U(c_robw)), rating(U(c_pel))) if x != rate), None)
head = f"<b>在門檻上，{rate}與{alt_r}都站得住，不宜單獨作為方向依據。</b>" if alt_r else f"<b>評等是{rate}。</b>"
banner = (f"<p>{head}ABB 目標價 <b>{fmt(tp, 2)} {UN}（{spct(up)}）</b>，{rate}；現價 {fmt(px, 2)}（{px_date}），離放空界線{'只差' if abs(gap2) < 0.1 else '還差'} {pct(abs(gap2), 1)}。</p>"
          f"<p><b>這個評等靠還沒成交的 Robotics 出售撐著</b>（計入 50 億美元，假設）：算零是 {fmt(c_rob0, 1)}（{spct(U(c_rob0))}，{rating(U(c_rob0))}）；再照上游原本下降的設施支出，是 {fmt(c_robw, 1)}（{spct(U(c_robw))}，{rating(U(c_robw))}）。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}{'（剛越過放空界線）' if SHORT else '（貼近放空，把握低）'}。</b>加權目標價 {fmt(tp, 2)} {UN}，比現價低 {pct(-up, 1)}；" + (f"高於 {fmt(dn, 2)} {UN}就回到中立。" if SHORT else f"低於 {fmt(dn, 2)} {UN}（再少 {pct(1 - dn / tp, 1)}）就是放空。"),
       f"<b>{'為什麼放空' if SHORT else '為什麼中立偏空'}：成長個位數、估值卻高於同業，現價已高於模型每一種估值。</b>現價對 2027 年每股盈餘 {fmt(pe27[1], 1)} 倍（用共識算 {fmt(pe27c, 1)} 倍），同業 {fmt(pe_med, 1)} 倍。",
       f"<b>兩種估值方法不完全一致。</b>只看現金流折現 {fmt(tp_dcf, 1)} {UN}（{spct(U(tp_dcf), 0)}，{r_dcf}）；只看同業 {fmt(tp_cmp, 1)}（{spct(U(tp_cmp), 0)}，{r_cmp}）。同業法本來就沒有做歷史倍數調整。" if r_dcf != r_cmp else
       f"<b>兩種估值方法一致。</b>現金流折現與同業比較單獨看都是{r_dcf}。",
       f"<b>AI 暴露有限。</b>資料中心營收 2026 年占 {pct(p_dcg[i26], 0)}、{dc_pk} 年最高 {pct(max(p_dcg[2:]), 0)}；設施支出打八折只讓目標價變 {spct(c_wlo / tp - 1)}。2031、2032 年的設施支出改成持平（假設，和 Vertiv 同一做法）；照上游原路徑是 {fmt(c_wp, 1)}（{rating(U(c_wp))}）。",
       f"<b>最需要觀察：</b>Robotics 出售能否完成；美元兌瑞士法郎（低 5%，目標價是 {fmt(c_fx, 1)}、{rating(U(c_fx))}）、電氣化的資料中心訂單與利潤率、2027 年 1 月的公司指引。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價", fmt(px, 2), UN, f"{px_date} 收盤"), ("加權目標價", fmt(tp, 2), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 2), UN, f"WACC {pct(wacc, 1)}"),
         ("同業比較", fmt(tp_cmp, 2), UN, f"本益比 {fmt(pe_med, 1)} 倍"), ("資料中心占營收（最高）", pct(max(p_dcg[2:]), 0), "", f"{PL_[2 + p_dcg[2:].index(max(p_dcg[2:]))]} 年"), (("中立界線", fmt(dn, 2), UN, f"高 {pct(to_n, 1)} 即回中立") if SHORT else ("放空界線", fmt(dn, 2), UN, f"只差 {pct(gap2, 1)}"))]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s9", "9 資料狀態")]
PAGEV = "v1.0（從底層資料重做）"   # 版本與說明由 fix_finish.py 依 fix_notes/abb.json 換上
sub = f"個股閱讀頁 {PAGEV}｜模型 {ver}｜現價日 {px_date}｜金額：十億美元；股價：瑞士法郎"
foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec9).replace("⁠", "").replace("⁡", "")
out = page("ABB（ABBN.SW）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
