"""Nebius 個股閱讀頁 v1.0（從底層資料重做）。
資料：company-models nebius/dist 的個股模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 nebius.py 輸出.html 清單.json"""
from bk import *

P = "Nebius"
k = K(P, "nebius/dist/*Nebius個股模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "美元", "十億美元"
SC = ["樂觀", "基準", "保守"]
RCOL["收支不足"] = "#8e6bbf"

# ───────── 基本數字 ─────────
V = lambda lab, **kw: r("Val", lab, **kw)
px = N("橫幅", "現價（模型用）", "Val", "C4")
px_date = re.search(r"(\d{4}-\d\d-\d\d) 收盤", S("橫幅", "現價說明", "Val", "F4")).group(1)
px2, px2_date = latest_px(P, "NBIS")
SAMEPX = px2_date == px_date   # 模型已接每週換價：現價就是最新收盤
tp = N("橫幅", "加權目標價", "Val", f"C{V('目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"C{V('DCF 目標價（情境加權）')}")
tp_cmp = N("橫幅", "同業比較目標價", "Val", f"C{V('Comparable 目標價（情境加權）')}")
jc = V("市場共識目標價")
tp_cons = N("橫幅", "市場共識目標價", "Val", f"C{jc}"); cons_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "共識日期", "Val", f"A{jc}")).group(1)
U = lambda v: v / px - 1
up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1"); up2 = calc("橫幅", "上檔（對最新收盤）", tp / px2 - 1, "加權目標價 ÷ 最新收盤 − 1")
rate, rate2 = rating(up), rating(up2)
assert rate == S("橫幅", "模型投資建議", "Val", f"C{V('投資建議', exact=True)}")
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)
tpS = row("表2", "情境目標價", "Val", V("情境目標價（加權 DCF 與 Comparable"), "CDE", SC)
evS = row("表2", "現金流折現企業價值", "Val", V("企業價值（評價日）"), "CDE", SC)
cmpS = row("表2", "同業比較每股", "Val", V("Comparable 情境價值（折回目標價時點）"), "CDE", SC)
ebS = row("表2", "2028 年調整後 EBITDA", "Val", V("FY2028 調整後 EBITDA"), "CDE", SC)
ndS = row("表2", "2027 年底淨負債", "Val", V("淨負債（FY2027 年底"), "CDE", SC)
mult = N("表2", "同業中位數倍數", "Val", f"D{V('同業中位數（前瞻 EV/EBITDA）')}")
mult_up = N("表4", "升一級所需同業倍數", "Val", f"C{V('升一級所需同業倍數')}")
wacc = N("表2", "折現率", "Val", f"C{V('WACC（')}")
dgw = N("表2", "每多 1 GW 的現金流折現企業價值（樂觀對基準）", "Val", f"C{V('每增加 1 GW 的增量 DCF 企業價值：A 對 B')}")
gate = row("圖9", "五年自由現金流", "Fund", r("Fund", "收支關卡：FY2026–FY2030"), "CDE", SC)
extf = row("圖9", "外部融資合計", "Fund", r("Fund", "Q4 2026–FY2030 外部融資合計"), "CDE", SC)
dil = row("圖9", "累計稀釋（2030 年底）", "Fund", r("Fund", "累計稀釋（2030 年底"), "CDE", SC)

def sens(label, col, fig="圖1"):
    j = r("Sens", label)
    return N(fig, f"敏感度：{label}（{'低' if col == 'C' else '高'}）的加權目標價", "Sens", f"{col}{j}"), j

c_delay, jd = sens("融資受限：建置延後一年", "C")
c_k_hi, _ = sens("定價倍數 k 調整", "E"); c_k_lo, _ = sens("定價倍數 k 調整", "C")
c_new, jn = sens("新增 MW 每 MW 年收入改用公司宣稱 ACV", "E")
c_all, _ = sens("定價倍數改以公司說法", "E")
c_m_hi, _ = sens("Comparable 倍數 ±20%", "E")
c_ms1, jm1 = sens("第二種讀法：本公司微軟合約 174", "C"); c_ms2, _ = sens("第二種讀法：本公司微軟合約 174", "E"); c_ms3, _ = sens("第二種讀法：本公司微軟合約，容量照", "E"); c_gd, jgd = sens("第二種讀法：對齊公司 2027", "E")
gate_ms1 = N("表1b", "微軟合約（300 MW 當 IT）的五年自由現金流", "Sens", f"J{jm1}"); gate_gd = N("表1b", "對齊指引的五年自由現金流", "Sens", f"K{jgd}")
c_nd, _ = sens("同業淨負債改用共識年底預估", "E")
gate_new = N("圖1", "新增產能用公司宣稱價時的五年自由現金流（基準）", "Sens", f"K{jn}")
cases = [("模型目標價（三情境加權）", tp), ("量：只看保守情境（建得少）", tpS[2]), ("量：建置延後一年", c_delay), ("量：只看樂觀情境（建得多）", tpS[0]),
         ("價格：每 MW 年收入高 20%", c_k_hi), ("價格：新增產能用公司宣稱的新約價", c_new), ("同業倍數高 20%", c_m_hi), ("同業淨負債改用另一個口徑", c_nd)]
c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]
c_rate = [rating(u) for u in c_up]
assert c_rate[5] == "強力買進" and gate_new < 0
c_rate[5] = "收支不足"
assert all(c_rate[i] == rate for i in (1, 2, 3))

# ───────── 1 命題 ─────────
TB = r("Thesis", "情境 B（"); TA = r("Thesis", "情境 A（"); TC = r("Thesis", "情境 C（")
YT = "EFGHI"; YL = ["2026", "2027", "2028", "2029", "2030"]
mw = {s: row("圖7", f"在役 MW（{s}）", "Thesis", r("Thesis", "在役 MW（期末）", after=t), YT, YL) for s, t in zip(SC, (TA, TB, TC))}
mw_q3 = N("圖7", "2026-09-30 在役 MW（模型假設）", "Thesis", f"C{r('Thesis', '在役 MW（期末）', after=TB)}")
pmw = row("圖8", "每 MW 年收入（基準）", "Thesis", r("Thesis", "每 MW 年收入（實際採用", after=TB), YT, YL)
PB = r("PL", "情境 B（"); PA = r("PL", "情境 A（"); PC = r("PL", "情境 C（")
YP = "CDEFGH"; YPL = ["2025"] + YL
plr = lambda fig, nm, lab, t=PB, exact=False: row(fig, nm, "PL", r("PL", lab, after=t, exact=exact), YP, YPL)
rev = plr("表5", "合併營收（基準）", "合併營收", exact=True); ebitda = plr("表5", "調整後 EBITDA（基準）", "調整後 EBITDA", exact=True); da = plr("表5", "折舊攤銷（基準）", "折舊攤銷")
opi = plr("表5", "營業利益（基準）", "營業利益（GAAP）"); intr = plr("表5", "利息費用淨額（基準）", "利息費用淨額"); ni = plr("表5", "淨利（基準）", "淨利", exact=True); eps = plr("表5", "每股盈餘（基準）", "EPS（GAAP 稀釋")
epsA = plr("圖5", "每股盈餘（樂觀）", "EPS（GAAP 稀釋", PA)[1:]; epsC = plr("圖5", "每股盈餘（保守）", "EPS（GAAP 稀釋", PC)[1:]
ai = plr("圖6", "AI 雲端營收（基準）", "分部：Nebius AI cloud"); oth = plr("圖6", "其他事業營收（基準）", "分部：其他事業")
p_claim = N("圖8", "公司宣稱的新約每 MW 年收入（下限）", "Recon", f"B{r('Recon', '每 MW 年收入：公司宣稱 Q3 新約 ACV')}")
p_iren = N("圖8", "IREN–Microsoft 長約每 MW 年收入（類比）", "Recon", f"B{r('Recon', 'IREN–Microsoft 長約每 MW 年收入')}")
p_short = N("圖8", "短天期叢集每 MW 年收入（公司說法中點）", "Recon", f"B{r('Recon', '短天期叢集')}")
jr = r("RevDCF", "加權目標價＝現價"); jr2 = r("RevDCF", "加權目標價＝升一級邊界")
k_need = N("表4", "支持現價所需的價格倍數", "RevDCF", f"D{jr}"); p_need = N("表4", "支持現價所需的 2030 年每 MW 年收入", "RevDCF", f"G{jr}"); p_base30 = N("表4", "模型 2030 年每 MW 年收入", "RevDCF", f"H{jr}")
p_up = N("表4", "升一級所需的 2030 年每 MW 年收入", "RevDCF", f"G{jr2}")

intro = ("模型的命題：Nebius 是出租 AI 算力的新雲端業者，靠客戶預付與已簽的長約擴產。營收＝在役 MW × 計費比例 × 每 MW 年收入；每 MW 年收入＝Tokenomics 的持有成本 × 一個價格倍數（由 IREN 與 Microsoft 的長約類比而來）。"
         "三個問題：已簽的合約能不能變成現金；多建 1 GW 是否創造高於資金成本的價值；資金缺口要靠多少債與新股補。會計年度＝日曆年；金額為美元。")
need_x = calc("圖1", "現價成立所需 ÷ 模型 2030 年每 MW 年收入", p_need / p_base30, "RevDCF 反解值 ÷ 模型值")
ways0 = [("模型 2030 年", p_base30), ("IREN–Microsoft 長約（類比）", p_iren), ("升一級（到放空）所需 2030 年", p_up), ("現價成立所需 2030 年", p_need), ("公司宣稱的新約（下限）", p_claim)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價要成立，每 MW 一年要收多少錢？",
          f"<b>{fmt(p_need, 1)} 百萬美元，是模型 {fmt(p_base30, 1)} 的 {fmt(need_x, 1)} 倍，所以是{rate}。</b>現價要的價格落在模型與公司宣稱的新約價（超過 {fmt(p_claim, 0)}）之間；模型用的是由 IREN 與 Microsoft 長約類比來的價格（{fmt(p_iren, 1)}）。看空的理由就是這個價差：公司宣稱還沒有財報數字可以對。要推翻，得看到實際每 MW 年營收往 {fmt(p_need, 1)} 靠。",
          hbar_chart(ways0, "百萬美元／MW·年", colors=[RCOL[rate], "#9aa0a6", "#9aa0a6", "#191919", "#8e44ad"], ml=280),
          "「現價成立所需」＝其他輸入不變，只動價格倍數，整本重算，反解加權目標價等於現價時的 2030 年每 MW 年收入；因為現金流折現是 0，實際上是反解同業比較法。公司宣稱是公司自己的說法（有利害關係）、只講新約、而且是下限值；IREN 長約是另一家公司的合約，只是類比。",
          "RevDCF 反解各列（G、H 欄）；Recon 每 MW 年收入各列。")
c1 = card("c1", "圖 1b", "把量換掉、把價格換掉，評等會變嗎？",
          f"<b>量怎麼換都不變：建得少（{fmt(tpS[2], 1)} {UN}）、延後一年（{fmt(c_delay, 1)}）或建得多（{fmt(tpS[0], 1)}），都是{rate}。</b>"
          f"翻盤主要看價格：新增產能若照公司宣稱的新約價（每 MW 每年 {fmt(p_claim, 0)} 百萬美元，模型 2027 年 {fmt(pmw[1], 1)}），目標價 {fmt(c_new, 0)} {UN}，估值上是強力買進，但五年自由現金流仍是 {fmt(gate_new, 0)} {MU}，照規則收支不過不列買進。"
          + (f"另外，同業淨負債改用年底預估值，目標價 {fmt(c_nd, 1)} {UN}（{spct(c_up[7])}），剛過線變{c_rate[7]}；但那是拿現在的市值配年底的債，時點不一致，只作對照。" if c_rate[7] != rate else ""),
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 2)}"), ml=300)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"相對 {px_date} 收盤 {fmt(px, 2)} {UN}。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空；五年自由現金流合計為負的個股不列買進（紫色）。"
          "「只看某情境」是該情境單獨的目標價；其餘各列是模型換掉該項輸入後整本重算。公司宣稱的新約價是公司自己的說法（有利害關係），而且是下限值的宣稱，模型沒有採用。",
          "Val 結論各列；Sens 案例表。")
props = [["在役產能（量）", f"⁠2026 年底 {fmt(mw['基準'][0], 0)} MW → 2027 年底 {fmt(mw['基準'][1], 0)} → 2028 年底 {fmt(mw['基準'][2], 0)} → 2030 年底 {fmt(mw['基準'][4], 0)} MW", "公司沒有揭露各季在役 MW，2026 年的數字是假設；之後是情境路徑"],
         ["每 MW 年收入（價格）", f"⁠2027 年 {fmt(pmw[1], 1)} → 2030 年 {fmt(pmw[4], 1)} 百萬美元", f"持有成本 × 價格倍數；倍數由 IREN 與 Microsoft 長約類比（{fmt(p_iren, 1)}）。公司宣稱新約超過 {fmt(p_claim, 0)}"],
         ["合併營收", f"⁠2026 年 {fmt(rev[1], 1)} → 2027 年 {fmt(rev[2], 1)} → 2028 年 {fmt(rev[3], 1)} {MU}", "2026 年＝前三季實績＋第四季模型"],
         ["資金", f"⁠2026–2030 年自由現金流合計 {fmt(gate[1], 0)} {MU}；外部融資 {fmt(extf[1], 0)} {MU}", f"⁠2030 年底股數比 2026 年 9 月底多 {pct(dil[1], 0)}"],
         ["估值", f"現金流折現三個情境都是 0；目標價全部來自同業倍數 {fmt(mult, 2)} 倍", "同業只有三家"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題：每 MW 一年能收多少錢。<b>模型用 {fmt(pmw[1], 1)} 百萬美元（2027 年），公司宣稱新約超過 {fmt(p_claim, 0)}</b>；現價要成立，2030 年要 {fmt(p_need, 1)}（模型 {fmt(p_base30, 1)}）。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目在模型裡沒有公司揭露或第三方數字可對。", "Thesis、PL、Fund、Val、Recon 各列。")
two = [("第一種讀法（模型採用）：比照 CoreWeave，借 IREN–Microsoft 長約", p_iren, tp, "已決定的口徑；和 CoreWeave 可比，但不是 Nebius 自己的合約"),
       ("第二種讀法甲：自己的微軟合約，300 MW 當 IT 電力", 11.6, c_ms1, "174 億美元 ÷ 5 年 ÷ 300 MW；容量公司未證實"),
       ("第二種讀法乙：自己的微軟合約，300 MW 當設施電力", 13.92, c_ms2, "同上，換成 IT 電力約 250 MW"),
       ("第二種讀法丙：自己的微軟合約，照約 10 萬顆 GB300 換算", 16.96, c_ms3, "約 205 MW；晶片數是報導數字"),
       ("第二種讀法丁：對齊公司 2027 年營收指引中點", None, c_gd, "對齊公司指引，不是獨立推導；每 MW 年收入約為模型的 1.57 倍")]
two_up = [calc("表1b", f"{a} 上檔", U(v), "目標價 ÷ 現價 − 1") for a, _, v, _ in two]
t1b = tcard("t1b", "表 1b｜兩種讀法", "照自己的合約算，目標價會差多少？",
           f"<b>模型採用第一種讀法：{fmt(tp, 1)} {UN}（{rate}）。改用 Nebius 自己的證據，是 {fmt(c_ms1, 1)}～{fmt(c_ms3, 1)} {UN}，評等從強力放空到中立；對齊公司指引是 {fmt(c_gd, 1)}（{rating(U(c_gd))}）。</b>沒有一種到買進，而且五年自由現金流都是負的（{fmt(gate_ms1, 0)}、對齊指引 {fmt(gate_gd, 0)} {MU}）。建議改用第二種讀法當基準：第一種讀法讓 2027 年營收 {fmt(rev[2], 1)} {MU}遠低於公司指引 120～130 億美元，而且價格低於持有成本是借來的假設。是否更換由使用者決定，本頁沒有改。",
           table(["讀法", "每 MW 年收入（百萬美元）", f"目標價（{UN}）", "相對現價", "照評等規則", "依據與疑點"], [[esc(a), "—" if b is None else fmt(b, 1), fmt(v, 1), spct(u), rspan(rating(u)), esc(d)] for (a, b, v, d), u in zip(two, two_up)], num_from=9),
           "第二種讀法只換長約價格證據（丁是整條價格路徑同乘一個倍數），其餘不動、整本重算。所有讀法的現金流折現仍是 0，差別全來自同業比較。", "Sens「第二種讀法」各列；In 長約價格。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + t1b + c1 + t1

# ───────── 2 估值 ─────────
ratio = calc("圖2", "共識 ÷ 模型目標價", tp_cons / tp, "市場共識目標價 ÷ 加權目標價")
four = [("現金流折現（DCF）", tp_dcf), ("同業比較", tp_cmp), ("兩法各半（主要目標價）", tp), (f"市場共識（{cons_date}）", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"現金流折現是 <b>0</b>（三個情境的企業價值都是負的），同業比較 {fmt(tp_cmp, 1)} {UN}，各半得 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>：目標價等於同業比較打對折。市場共識目標價 {fmt(tp_cons, 0)} {UN}是 {cons_date} 的舊資料，只能粗略對照。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 2)}"), ml=260),
          f"目標價都是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}；企業價值為負時每股價值取 0（股東有限責任）。同業比較：同業未來 12 個月企業價值 ÷ EBITDA 中位數 {fmt(mult, 2)} 倍 × 2028 年調整後 EBITDA，減 2027 年底淨負債。權重各半是假設。<b>現金流折現是 0 不能當成獨立證據：</b>模型的每 MW 年收入低於持有成本，擴產越多虧越多，折現必然是負的；它和同業比較是同一個價格假設的兩個結果。", "Val 結論各列。")
rel = [calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1") for s, v in zip(SC, tpS)]
t2 = tcard("t2", "表 2", "三個情境各值多少？建得多是不是比較值錢？",
           f"情境目標價：樂觀 {fmt(tpS[0], 1)}、<b>基準 {fmt(tpS[1], 1)}</b>、保守 {fmt(tpS[2], 1)} {UN}，建得多目標價略高；但那全來自同業倍數乘上較大的 EBITDA。照現金流折現，<b>多建 1 GW 企業價值少 {fmt(-dgw, 0)} {MU}</b>：模型裡擴產賺不回資金成本。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS], ["相對現價"] + [spct(v, 0) for v in rel], [f"同業比較每股（{UN}）"] + [fmt(v, 1) for v in cmpS], [f"　2028 年調整後 EBITDA（{MU}）"] + [fmt(v, 1) for v in ebS],
                                    [f"　2027 年底淨負債（{MU}）"] + [fmt(v, 1) for v in ndS], [f"現金流折現企業價值（{MU}）"] + [fmt(v, 0) for v in evS], [f"五年自由現金流（{MU}）"] + [fmt(v, 0) for v in gate]]),
           "情境目標價＝該情境的現金流折現（都是 0）與同業比較各半。", "Val DCF、Comparable 與結論各列；Fund 收支關卡。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
tv = []
for j in sorted(k.idx["Sens"]):
    d = k.idx["Sens"][j]
    if 3 < j < r("Sens", "快照檢查") and isinstance(d.get("A"), str) and isinstance(d.get("G"), float) and not d["A"].startswith("第二種讀法"):
        a = re.sub(r"（.*", "", d["A"].strip())
        lo = N("圖3", f"{a} 低", "Sens", f"D{j}") if isinstance(d.get("D"), float) else None
        hi = N("圖3", f"{a} 高", "Sens", f"F{j}") if isinstance(d.get("F"), float) else None
        if lo is not None or hi is not None:
            tv.append(({"定價倍數 k 調整": "每 MW 年收入 −10%／+20%", "IF_HoldEcon 四世代同時": "四個晶片世代的持有成本同時取低／高", "長約價格證據": "長約價格的類比來源取低／高"}.get(a, a), lo, hi))
tv.sort(key=lambda x: -max(abs(x[1] or 0), abs(x[2] or 0)))
need = calc("圖3", "升到放空所需的目標價變動", px * 0.5 / tp - 1, "現價 × 0.5 ÷ 加權目標價 − 1")
bigs = [x for x in tv if max(abs(x[1] or 0), abs(x[2] or 0)) >= min(2, need)]
tv_show = [x for x in tv if x not in bigs][:8]
f2 = lambda x: "／".join(spct(v) for v in x[1:] if v is not None)
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"目標價要多 <b>{pct(need, 0)}</b> 才會由{rate}升到放空。圖上各項沒有一項做得到。另有 {len(bigs)} 項超出刻度、不在圖上：" + "、".join(f"{x[0]}（目標價變為基準的 {fmt(1 + x[2], 1)} 倍，{'做得到' if x[2] >= need else '仍不夠'}）" for x in bigs) + f"。圖上最大的是 {tv_show[0][0]}（{f2(tv_show[0])}）、{tv_show[1][0]}（{f2(tv_show[1])}）。",
          tornado(tv_show),
          f"一次只改一項、其餘不動，整本重算；共 {len(tv)} 項（第二種讀法另見表 1b），圖上是扣掉超出刻度的 {len(bigs)} 項後影響最大的 8 項。括號內依序是輸入取低值／取高值的結果。", "Sens 主表「低：相對基準」「高：相對基準」欄。")
assert all(max(abs(x[1] or 0), abs(x[2] or 0)) < need for x in tv_show)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
t4 = card("t4", "表 4", "股價要成立，每 MW 要收多少錢？",
          f"其他不變，每 MW 年收入要是模型的 <b>{fmt(k_need, 2)} 倍</b>，加權目標價才等於現價：2030 年 {fmt(p_need, 1)} 百萬美元（模型 {fmt(p_base30, 1)}）。這低於公司宣稱的新約價 {fmt(p_claim, 0)}，高於類比的 IREN 長約 {fmt(p_iren, 1)}。換成同業倍數：要 {fmt(mult_up, 2)} 倍（現在 {fmt(mult, 2)} 倍）才升一級到放空。",
          table(["目標", "2030 年每 MW 年收入（百萬美元）", "相對模型"], [["模型基準", fmt(p_base30, 1), "1 倍"], ["升一級（放空）", fmt(p_up, 1), f"{fmt(N('表4', '升一級所需價格倍數', 'RevDCF', f'D{jr2}'), 2)} 倍"], ["等於現價", fmt(p_need, 1), f"{fmt(k_need, 2)} 倍"], ["公司宣稱的新約價（下限）", fmt(p_claim, 0), "—"]]),
          "這個模型的反向檢驗是把每 MW 年收入整條路徑同乘一個倍數、整本重算，求加權目標價等於目標值。反解值不是評等門檻。", "RevDCF 各列；Recon 公司宣稱列；Val 升一級所需同業倍數。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
opm = [calc("表5", f"營業利益率 {y}（基準）", a / b, "PL 營業利益 ÷ 合併營收") for y, a, b in zip(YPL, opi, rev)]
assert all(v < 0 for v in epsA + epsC + eps[1:]) and epsA[4] < eps[5] < epsC[4]
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"三個情境 2026–2030 年每年都虧損，而且 2030 年建得越多的情境每股虧越多。基準情境每股盈餘 2026 年 {fmt(eps[1], 1)} → 2027 年 {fmt(eps[2], 1)} → 2028 年 <b>{fmt(eps[3], 1)} {UN}</b> → 2030 年 {fmt(eps[5], 1)}。原因是折舊與利息：2028 年調整後 EBITDA {fmt(ebitda[3], 1)}，折舊攤銷 {fmt(da[3], 1)}、利息 {fmt(intr[3], 1)} {MU}。",
          line_chart(YL, [{"name": "樂觀", "y": epsA, "color": C[1], "dash": True, "label_pts": [4]}, {"name": "基準", "y": eps[1:], "color": C[0], "label_pts": [0, 1, 2, 4]}, {"name": "保守", "y": epsC, "color": C[2], "dash": True, "label_pts": [4]}], f"{UN}／股"),
          "美國一般公認會計原則（GAAP）稀釋每股盈餘。2026 年＝前三季實績＋第四季模型；2027 年起是模型預估。AI 設備按公司的 5 年年限折舊。", "PL 三情境的 EPS 列。")
SI = r("PL", "標準損益表（GAAP；情境 B")
YS = "CDEFGHIJ"; YSL = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"]
assert [k.raw("PL", f"{c}{SI + 2}") for c in YS] == ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
sir = lambda nm, lab, exact=False: row("表5", nm, "PL", r("PL", lab, after=SI, exact=exact), YS, YSL)
s_rev = sir("營收（標準損益表）", "營收", True); s_cogs = sir("營業成本（不含折舊）", "營業成本"); s_gp = sir("毛利", "毛利", True); s_opx = sir("營業費用（含折舊攤銷）", "營業費用（")
s_opi = sir("營業利益（標準損益表）", "營業利益", True); s_int = sir("利息淨額", "利息淨額"); s_oth = sir("其他收入淨額", "其他收入"); s_ni = sir("稅後淨利", "稅後淨利"); s_eps = sir("每股盈餘（標準損益表）", "EPS（GAAP，完全稀釋")
assert all(abs(a - b) < 1e-6 for a, b in zip(s_rev[2:], rev)) and all(abs(a - b) < 1e-6 for a, b in zip(s_opi[2:], opi))
s_opm = [calc("表5", f"營業利益率 {y}（標準損益表）", a / b, "營業利益 ÷ 營收") for y, a, b in zip(YSL, s_opi, s_rev)]
t5 = tcard("t6", "表 5", "簡明損益表（GAAP；2023–2025 年實績，2026 年含前三季實績，2027–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(rev[0], 2)} → 2026 年 {fmt(rev[1], 1)} → 2027 年 {fmt(rev[2], 1)} → 2028 年 {fmt(rev[3], 1)} {MU}；營業利益率 2027 年 {pct(opm[2], 0)}、2028 年 {pct(opm[3], 0)}、2030 年 {pct(opm[5], 0)}。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(YSL)], [["營收"] + [F(v, 2) for v in s_rev], ["營業成本（不含折舊）"] + [F(v, 2) for v in s_cogs], ["毛利"] + [F(v, 2) for v in s_gp], ["營業費用（研發、管銷、折舊攤銷）"] + [F(v, 2) for v in s_opx], ["營業利益"] + [F(v, 2) for v in s_opi],
                  ["　營業利益率"] + [(pct(v, 0) if v > -2 else "—") for v in s_opm], ["利息淨額（負值＝淨費用）"] + [F(v, 2) for v in s_int], ["其他收入淨額"] + [F(v, 2) for v in s_oth], ["稅後淨利"] + [F(v, 2) for v in s_ni], [f"每股盈餘（{UN}，續營部門）"] + [F(v, 2) for v in s_eps]]),
           "取自模型的標準損益表（情境 B）。2023、2024 年營收很小，營業利益率不具參考意義，以「—」表示。2025 年稅後淨利為正，來自其他收入（含權益證券重估利益等），不是本業。營業成本不含折舊，折舊攤銷歸在營業費用。預測年這張表的每股盈餘與圖 5 基準情境是同一組數字（淨利 ÷ 稀釋股數；模型兩處列名不同）；2023–2025 年是財報續營部門的稀釋每股盈餘。", f"PL 標準損益表（第 {SI}–{SI + 18} 列）。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
ai_sh = calc("圖6", "AI 雲端占營收 2028", ai[3] / rev[3], "PL 分部 AI cloud ÷ 合併營收")
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"幾乎全是 AI 雲端（2028 年占 {pct(ai_sh, 1)}）。基準情境營收 2026 年 {fmt(rev[1], 1)} → 2028 年 {fmt(rev[3], 1)} {MU}，來自在役產能由 {fmt(mw['基準'][0], 0)} MW 增到 {fmt(mw['基準'][2], 0)} MW；每 MW 年收入只由 {fmt(pmw[0], 1)} 升到 {fmt(pmw[2], 1)} 百萬美元。",
          bar_chart(YPL, [{"name": "AI 雲端", "y": ai, "color": C[0]}, {"name": "其他事業", "y": oth, "color": C[2]}], MU, stacked=True, split=1)
          + fold(table([MU] + YPL, [["AI 雲端"] + [F(v, 2) for v in ai], ["其他事業（自駕、教育科技等）"] + [F(v, 2) for v in oth], ["合併營收"] + [F(v, 2) for v in rev]]), "展開分部營收表"),
          "AI 雲端營收＝平均在役 MW × 計費比例 × 每 MW 年收入。其他事業模型按零毛利處理。2026 年＝前三季實績＋第四季模型。", "PL 情境 B 分部列；Thesis 在役 MW 與每 MW 年收入。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6

# ───────── 7 專屬 ─────────
jw26, jw30 = r("Coord", "Wattonomics 2026 年底 Nebius 上線 MW"), r("Coord", "Wattonomics 2030 年底 Nebius 上線 MW")
w26 = N("圖7", "資料中心層讀數 2026 年底", "Coord", f"E{jw26}"); w30 = N("圖7", "資料中心層讀數 2030 年底", "Coord", f"E{jw30}")
g30 = calc("圖7", "模型基準 ÷ 資料中心層 − 1（2030）", mw["基準"][4] / w30 - 1, "Thesis 在役 MW FY2030 ÷ Coord 資料中心層讀數 − 1")
w_ver = re.search(r"v\d+\.\d+\.\d+", S("圖7", "資料中心層版本", "Coord", f"B{jw30}")).group(0)
c7 = card("c7", "圖 7", "「量」：在役產能三個情境差多少？和資料中心層對得上嗎？",
          f"2030 年底：樂觀 {fmt(mw['樂觀'][4], 0)}、<b>基準 {fmt(mw['基準'][4], 0)}</b>、保守 {fmt(mw['保守'][4], 0)} MW。資料中心層（Wattonomics {w_ver}）的讀數是 {fmt(w30, 0)} MW，模型基準高 {pct(g30, 0)}，比較接近保守情境；但這個讀數也是由舊版個股模型推得的同源數字，不是獨立對照。量換低不改變評等（圖 1b）：模型裡建得少目標價較低、資金缺口較小。",
          line_chart(YL, [{"name": "樂觀", "y": mw["樂觀"], "color": C[1], "dash": True, "label_pts": [4]}, {"name": "基準", "y": mw["基準"], "color": C[0], "label_pts": [0, 2, 4]}, {"name": "保守", "y": mw["保守"], "color": C[2], "dash": True, "label_pts": [4]},
                          {"name": "資料中心層讀數", "y": [w26, None, None, None, w30], "color": "#191919", "label_pts": [0, 4]}], "MW"),
          f"在役 MW 是 IT 口徑、年底值。2026 年 9 月底 {fmt(mw_q3, 0)} MW 與年底 {fmt(mw['基準'][0], 0)} MW 是模型假設（公司未揭露）。資料中心層只有 2026、2030 兩個年底讀數列在模型協調頁（中間年份圖上不連線）；兩個讀數（2026 年底 {fmt(w26, 0)}、2030 年底 {fmt(w30, 0)} MW）都由個股模型回寫或推得，模型協調頁標為「同源，不判定」，不是獨立證據。", "Thesis 三情境在役 MW；Coord 資料中心層讀數列。")
bars8 = [("模型 2027 年（基準）", pmw[1]), ("類比：IREN 與 Microsoft 長約", p_iren), ("升一級（放空）所需，2030 年", p_up), ("現價成立所需，2030 年", p_need), ("公司宣稱的新約價（下限）", p_claim)]
c8 = card("c8", "圖 8", "「價格」：每 MW 一年收多少錢？",
          f"2030 年模型 {fmt(p_base30, 1)}、現價成立要 {fmt(p_need, 1)}；公司宣稱新約超過 {fmt(p_claim, 0)} 百萬美元。<b>評等取決於你相信哪一個。</b>2026 年第三季用模型的在役假設回算約 {fmt(N('圖8', '第三季每 MW 年營收（實績回算）', 'Recon', 'B' + str(r('Recon', 'Q3 每 MW 年營收'))), 1)}，接近模型而不是公司宣稱值；但公司沒有揭露在役 MW，這個回算含假設。",
          hbar_chart(bars8, "百萬美元／MW·年", colors=[C[0], "#9aa0a6", C[3], C[3], C[1]], ml=260),
          f"模型的每 MW 年收入＝在役晶片世代加權的持有成本 × 價格倍數；倍數由別家公司的長約類比而來（不是 Nebius 自己的合約）。公司宣稱值是新簽合約的年化合約金額，可能含較高價的新世代晶片與服務，口徑未必與模型相同。公司另說短天期叢集約 {fmt(p_short, 0)}。", "Thesis 每 MW 年收入；Recon 第 C、D、E 節；RevDCF。")
FB = r("Fund", "情境 B：逐年來源與用途"); FC = "DEFGH"
ig = row("圖9", "新增投資級債", "Fund", r("Fund", "新增投資級債", after=FB), FC, YL); eq = row("圖9", "新股", "Fund", r("Fund", "新股", after=FB, exact=True), FC, YL); hy = row("圖9", "高息債", "Fund", r("Fund", "高息債", after=FB), FC, YL)
dilY = row("圖9", "累計稀釋", "Fund", r("Fund", "累計稀釋", after=FB, exact=True), FC, YL)
lev = N("圖9", "淨負債 ÷ EBITDA 最差年（基準）", "Fund", f"D{r('Fund', '淨負債 ÷ 調整後 EBITDA 最差年')}")
c9 = card("c9", "圖 9", "錢從哪裡來？股東被稀釋多少？",
          f"基準情境 2026–2030 年自由現金流合計 <b>{fmt(gate[1], 0)} {MU}</b>，要對外籌 {fmt(extf[1], 0)} {MU}：債與新股都要。到 2030 年底股數比 2026 年 9 月底多 <b>{pct(dil[1], 0)}</b>；淨負債最高是 EBITDA 的 {fmt(lev, 1)} 倍。",
          bar_chart(YL, [{"name": "新增投資級債", "y": ig, "color": C[0]}, {"name": "高息債", "y": hy, "color": C[1]}, {"name": "新股", "y": eq, "color": C[2]}], MU, stacked=True),
          f"2026 年只含第四季。外部融資由投資級債（有上限）、新股（每年不超過市值的兩成）與高息債組成。累計稀釋逐年：" + "、".join(f"{y} 年 {pct(v, 0)}" for y, v in zip(YL, dilY)) + "。同業比較目標價用的是 2027 年底的股數（含到那時為止的新股）。", "Fund 收支關卡與情境 B 逐年各列。")
sec7 = sec("s7", "7　Nebius 專屬：量、價格、資金") + c7 + c8 + c9

# ───────── 8 對帳 ─────────
def rc(lab):
    j = r("Recon", lab)
    return N("表6", f"{lab} 對照值", "Recon", f"B{j}"), N("表6", f"{lab} 模型基準", "Recon", f"E{j}"), N("表6", f"{lab} 差距（基準）", "Recon", f"F{j}")
g26 = rc("FY2026 合併營收 vs 指引下緣"); g27 = rc("FY2027 合併營收 vs 指引中點"); cx27 = rc("FY2027 資本支出 vs 指引中點"); ce = rc("市場共識 FY2027 EBITDA")
t6 = tcard("t8", "表 6", "模型和公司指引、和資料中心層對得起來嗎？",
           f"<b>2027 年營收，模型 {fmt(g27[1], 1)} 對公司指引中點 {fmt(g27[0], 1)} {MU}，低 {pct(-g27[2], 0)}</b>；模型說明頁記載差距主要來自每 MW 年收入（圖 8）。2026 年營收模型 {fmt(g26[1], 2)}，比指引下緣 {fmt(g26[0], 1)} 低 {pct(-g26[2], 0)}。量：2030 年底模型比資料中心層高 {pct(g30, 0)}。",
           table(["對照項目", "本模型（基準）", "對照值", "說明"], [[f"2026 年合併營收（{MU}）", fmt(g26[1], 2), fmt(g26[0], 1), "公司指引下緣（公司稱會落在下緣）"], [f"2027 年合併營收（{MU}）", fmt(g27[1], 1), fmt(g27[0], 1), "公司指引中點；模型沒有照指引校準"],
                    [f"2027 年資本支出（{MU}）", fmt(cx27[1], 1), fmt(cx27[0], 1), "公司指引中點"], [f"2027 年調整後 EBITDA（{MU}）", fmt(ce[1], 1), fmt(ce[0], 1), "市場共識（日期見模型）"],
                    ["2030 年底在役 MW", fmt(mw["基準"][4], 0), fmt(w30, 0), f"資料中心層（Wattonomics {w_ver}）"], [f"加權目標價（{UN}）", fmt(tp, 1), fmt(tp_cons, 0), f"市場共識目標價（{cons_date}）"]], num_from=9),
           "公司指引與宣稱是公司自己的說法（有利害關係）。模型選擇不照指引校準，只列對照；是否改採尚未決定（見第 9 節）。", "Recon 各節；Coord；Val。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
nchk, bad = k.checks()
state = S("表7", "模型狀態", "Sens", f"D{r('Sens', '模型狀態')}")
bad_txt = "全部為 0" if not bad else f"{len(bad)} 格不為 0：" + "；".join(f"{sh}!{c}＝{fmt(v, 2)}" for sh, c, a, v in bad[:3])
t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}，狀態 {state}；{fmt(nchk, 0)} 格核對值{bad_txt}。" + (f"股價是 {px_date} 收盤，模型已接上每週換價（2026-12-17 起）。" if SAMEPX else f"<b>股價是舊的：</b>模型用 {px_date} 收盤 {fmt(px, 2)} {UN}，{px2_date} 收盤是 {fmt(px2, 2)} {UN}；用新股價算上檔 {spct(up2)}，仍是{rate2}。"),
           table(["項目", "狀態"], [["模型版本與狀態", f"{ver}｜{state}"], ["核對格", f"{fmt(nchk, 0)} 格；{bad_txt}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 2)} {UN}"], ] + ([] if SAMEPX else [["最新收盤", f"{px2_date} {fmt(px2, 2)} {UN}（上檔 {spct(up2)}，{rate2}）"]]) + [["市場共識目標價", f"{cons_date}，財報前的舊資料"]]),
           "核對格＝模型各頁以「檢查／核對」開頭的數值列（不含標明應為 1 的）。", "各頁核對列；Sens 模型狀態；Val；markets/prices/closes_latest.csv。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往上（放空）</b>：加權目標價要到 {fmt(px * 0.5, 1)} {UN}，比現在多 {pct(need, 0)}；每 MW 年收入要到模型的 {fmt(N('表4', '升一級所需價格倍數（重列）', 'RevDCF', f'D{jr2}'), 2)} 倍，或同業倍數到 {fmt(mult_up, 2)} 倍。",
    "<b>價格</b>：公司若揭露季末在役 MW，而營收 ÷ 平均在役 MW 持續遠高於模型的每 MW 年收入，表示模型的價格倍數低估。",
    "<b>資金</b>：客戶預付若持續涵蓋大部分資本支出，或擔保融資利率明顯低於模型，融資成本與稀釋就高估了。",
    "<b>壽命</b>：晶片實際汰換若早於 5 年，折舊與汰換支出低估（往下）。",
    "<b>每季可觀察</b>：季報的 AI 雲端營收、在役與已簽約電力、資本支出、遞延收入（客戶預付）、股數。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    f"<b>每 MW 年收入要不要採用公司宣稱的新約價。</b>模型 2027 年 {fmt(pmw[1], 1)}、公司宣稱超過 {fmt(p_claim, 0)}；新增產能改用宣稱值，目標價 {fmt(c_new, 0)} {UN}。模型說明頁記載已決定比照 CoreWeave、不改基準。建議：改用自己的微軟合約（表 1b），目標價會到 {fmt(c_ms1, 0)}～{fmt(c_ms3, 0)} {UN}；由使用者決定。",
        f"<b>量的對照。</b>模型基準 2030 年底 {fmt(mw['基準'][4], 0)} MW，資料中心層 {fmt(w30, 0)} MW。Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），但這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。",
    f"<b>現金流折現是 0 時，權重各半還合不合理。</b>現在的目標價等於同業比較打對折；同業只有三家。這是估值方法的判斷，尚未決定。預設：維持。"], cls="pend")
limits = box("模型的已知限制", [
    "公司未揭露 2026 年各季在役 MW；2026 年的在役量是假設，「每 MW 年收入」的實績回算因此也含假設。",
    "價格倍數由別家公司的長約類比而來；同業比較只有三家（CoreWeave、Oracle、IREN）。",
    "模型以期初餘額計息，新增借款當年的利息少算（模型對帳頁有列金額）。",
    "客戶集中、可轉債轉股與稅務虧損扣抵沒有完整建模（模型風險登錄）。",
    "市場共識目標價是財報前的舊資料，只作對照。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>Nebius 現價 {fmt(px, 2)} {UN}（{px_date}" + ("" if SAMEPX else f"；最新 {fmt(px2, 2)}") + f"），模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。現金流折現三個情境都是 0，目標價全來自同業倍數。"
          f"五年自由現金流 {fmt(gate[1], 0)} {MU}。量換了評等不變；會翻盤的是每 MW 收多少錢。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 1)} {UN}，比現價低 {pct(-up, 1)}" + ("" if SAMEPX else f"；用最新股價 {fmt(px2, 2)} {UN}算是 {spct(up2)}，也是{rate2}") + "。現金流折現三個情境都是 0，目標價全來自同業倍數。",
       f"<b>為什麼看空：現價要的價格是模型的 {fmt(need_x, 1)} 倍。</b>每 MW 年收入：2030 年模型 {fmt(p_base30, 1)}、現價成立要 {fmt(p_need, 1)}，公司宣稱新約超過 {fmt(p_claim, 0)} 百萬美元。改用自己的微軟合約，目標價 {fmt(c_ms1, 0)}～{fmt(c_ms3, 0)} {UN}（強力放空到中立，表 1b），五年收支仍為負。",
       f"<b>量換了，評等不變。</b>建得少 {fmt(tpS[2], 1)}、延後一年 {fmt(c_delay, 1)}、建得多 {fmt(tpS[0], 1)} {UN}，都是{rate}。照現金流折現，由基準到樂觀每多建 1 GW 企業價值少 {fmt(-dgw, 0)} {MU}。",
       f"<b>越做越缺錢。</b>基準情境 2028 年每股盈餘 {fmt(eps[3], 1)} {UN}；五年要對外籌 {fmt(extf[1], 0)} {MU}，股數增加 {pct(dil[1], 0)}。",
       f"<b>最需要觀察：</b>季報的每 MW 年營收與在役 MW（公司目前不揭露在役 MW）；2027 年營收模型 {fmt(g27[1], 1)} 對指引 {fmt(g27[0], 1)} {MU}，哪一邊對；新約的客戶與年限。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價（模型用）", fmt(px, 2), UN, f"{px_date} 收盤" + ("" if SAMEPX else f"；最新 {fmt(px2, 2)}")), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, "三情境企業價值皆為負"),
         ("同業比較", fmt(tp_cmp, 1), UN, f"中位數 {fmt(mult, 2)} 倍"), ("五年自由現金流", fmt(gate[1], 0), MU, "基準情境 2026–2030 年"), ("變成放空的目標價", fmt(px * 0.5, 1), UN, f"還差 {pct(need, 0)}")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.1（從底層資料重做；12-24 並列兩種每 MW 年收入讀法）｜模型 {ver}｜現價日 {px_date}｜金額：美元"
foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("Nebius（NBIS）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
