"""WhiteFiber 個股閱讀頁 v2.0（任務 C14，2026-12-19；從底層資料重做；重點優先、明細收合）。
資料：company-models whitefiber/dist 的個股模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
版面照 nebius.py（新雲業者），內容依 WhiteFiber 模型重寫：雲端（出租 GPU 算力）＋託管（NC-1 等資料中心長約）兩個分部。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 markets/stock_pages/src/whitefiber.py 輸出.html 清單.json"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from bk import *

P = "WhiteFiber"
k = K(P, "whitefiber/dist/*WhiteFiber個股模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "美元", "百萬美元"
SC = ["樂觀", "基準", "保守"]
RCOL["收支不足"] = "#8e6bbf"

# ───────── 基本數字 ─────────
V = lambda lab, **kw: r("Val", lab, **kw)
px_m = N("橫幅", "現價（模型用）", "Val", "C4")
px_m_date = re.search(r"(\d{4}-\d\d-\d\d) 收盤", S("橫幅", "現價說明", "Val", "F4")).group(1)
px, px_date = latest_px(P, "WYFI")
SAMEPX = px_date == px_m_date
assert SAMEPX, "本頁文字假設模型與本頁用同一天收盤（觀察名單凍結價）"
tp = N("橫幅", "加權目標價", "Val", f"C{V('目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"C{V('DCF 目標價（情境加權）')}")
tp_cmp = N("橫幅", "同業比較目標價（分部加總）", "Val", f"C{V('Comparable 目標價（情境加權）')}")
jc = V("市場共識目標價")
tp_cons = N("橫幅", "市場共識目標價", "Val", f"C{jc}")
cons_txt = S("橫幅", "共識標籤", "Val", f"A{jc}")
cons_date = (re.findall(r"(\d{4}-\d\d-\d\d)", cons_txt) or ["見模型"])[0]
U = lambda v: v / px - 1   # 評等一律以最新收盤計（加權目標價 ÷ 最新收盤 − 1）
up = calc("橫幅", "上檔（對最新收盤）", U(tp), "加權目標價 ÷ markets/prices/closes_latest.csv WYFI 最新收盤 − 1")
rate = rating(up)
up_m = calc("橫幅", "上檔（對模型用現價）", tp / px_m - 1, "加權目標價 ÷ Val!C4 − 1")
assert abs(up_m - N("橫幅", "模型上檔空間", "Val", f"C{V('上檔空間：加權目標價')}")) < 1e-9
rate_val_m = S("橫幅", "模型估值評等（未套收支關卡）", "Val", f"C{V('估值評等')}")
rate_m = S("橫幅", "模型投資建議（套收支關卡）", "Val", f"C{V('投資建議', exact=True)}")
assert rate_val_m == rating(up_m)
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)
tpS = row("表2", "情境目標價", "Val", V("情境目標價（加權 DCF 與 Comparable"), "CDE", SC)
evS = row("表2", "現金流折現企業價值", "Val", V("企業價值（評價日）"), "CDE", SC)
cmpS = row("表2", "同業比較每股（分部加總）", "Val", V("Comparable 情境價值（折回目標價時點）"), "CDE", SC)
ebS = row("表2", "2028 年調整後 EBITDA", "Val", V("FY2028 調整後 EBITDA"), "CDE", SC)
cl_ps = row("圖1", "雲端分部企業價值每股", "Val", V("分部貢獻：雲端分部企業價值每股"), "CDE", SC)
co_ps = row("圖1", "託管分部企業價值每股", "Val", V("分部貢獻：託管分部企業價值每股"), "CDE", SC)
nd_ps = row("圖1", "淨負債、非上市投資與 0 下限每股", "Val", V("分部貢獻：淨負債、非上市投資與 0 下限"), "CDE", SC)
m_cl = N("表3", "新雲同業中位數倍數（雲端分部）", "Val", f"D{V('同業中位數（前瞻 EV/EBITDA；雲端分部倍數）')}")
m_co = N("表3", "託管分部倍數", "Val", f"D{V('託管分部倍數')}")
co_eb = N("表3", "2028 年託管分部 EBITDA", "Val", f"D{V('FY2028 託管分部 EBITDA')}")
cl_eb = row("表3", "2028 年雲端分部 EBITDA", "Val", V("FY2028 雲端分部 EBITDA"), "CDE", SC)
wacc = N("表2", "折現率", "Val", f"C{V('WACC（')}")
w_dcf = N("表2", "現金流折現權重", "In", f"E{r('In', 'w_dcf', exact=True)}")
wS = [N("表2", f"情境權重 {s}", "In", f"E{r('In', key, exact=True)}") for s, key in zip(SC, ("wA", "wB", "wC"))]
gate = row("圖9", "五年自由現金流", "Fund", r("Fund", "收支關卡：FY2026–FY2030"), "CDE", SC)
extf = row("圖9", "外部融資合計", "Fund", r("Fund", "Q4 2026–FY2030 外部融資合計"), "CDE", SC)
dil = row("圖9", "累計稀釋（2030 年底）", "Fund", r("Fund", "累計稀釋（2030 年底"), "CDE", SC)
lev = row("圖9", "淨負債 ÷ 調整後 EBITDA 最差年", "Fund", r("Fund", "淨負債 ÷ 調整後 EBITDA 最差年"), "CDE", SC)
icr = row("圖9", "利息保障倍數最差年", "Fund", r("Fund", "利息保障倍數最差年"), "CDE", SC)


def sens(label, col, fig="圖1"):
    j = r("Sens", label)
    return N(fig, f"敏感度：{label}（{'低' if col == 'C' else '高'}）的加權目標價", "Sens", f"{col}{j}")


c_delay = sens("融資受限：建置延後一年", "C")
c_k_hi, c_k_lo = sens("定價倍數 k 調整", "E"), sens("定價倍數 k 調整", "C")
c_new = sens("新增 MW 每 MW 年收入改用公司合約換算值", "E")
c_co_lo, c_co_hi = sens("託管與代管 EBITDA 率", "C"), sens("託管與代管 EBITDA 率", "E")
c_disc = sens("託管分部倍數折價", "E")
c_opx, c_w70 = sens("營業費用率（一般及管理，扣 SBC）", "E"), sens("DCF 權重", "E")
c_m_lo, c_m_hi = sens("Comparable 倍數 ±20%", "C"), sens("Comparable 倍數 ±20%", "E")
cases = [("模型目標價（三情境加權）", tp), ("量：只看保守情境（只計已具名合約）", tpS[2]), ("量：建置延後一年", c_delay), ("量：只看樂觀情境（建得多）", tpS[0]),
         ("價格：每 MW 年收入 −10%", c_k_lo), ("價格：每 MW 年收入 +20%", c_k_hi), ("價格：新增產能用公司合約換算值", c_new),
         ("託管：EBITDA 率低案", c_co_lo), ("託管：分部倍數打折", c_disc), ("同業倍數 −20%", c_m_lo), ("同業倍數 +20%", c_m_hi)]
c_up = [calc("圖1", f"{nm} 上檔（對最新收盤）", U(v), "目標價 ÷ 最新收盤 − 1") for nm, v in cases]
c_rate = [rating(u) for u in c_up]
# 收支關卡（先看收支、再看估值；模型原則 63）：本頁所有讀法的基準情境五年自由現金流都是負的，估值評等為買進以上者列「收支不足」
c_rate = ["收支不足" if x in ("買進", "強力買進") else x for x in c_rate]
flips = [(nm, v, u, rt) for (nm, v), u, rt in zip(cases[1:], c_up[1:], c_rate[1:]) if rt != rate]

# ───────── 1 命題 ─────────
TB = r("Thesis", "情境 B（"); TA = r("Thesis", "情境 A（"); TC = r("Thesis", "情境 C（")
YT = "EFGHI"; YL = ["2026", "2027", "2028", "2029", "2030"]
mw = {s: row("圖7", f"雲端在役 MW（{s}）", "Thesis", r("Thesis", "在役 MW（期末）", after=t), YT, YL) for s, t in zip(SC, (TA, TB, TC))}
pmw = row("圖8", "每 MW 年收入（基準）", "Thesis", r("Thesis", "每 MW 年收入（實際採用", after=TB), YT, YL)
PB = r("PL", "情境 B（"); PA = r("PL", "情境 A（"); PC = r("PL", "情境 C（")
YP = "CDEFG"; YPL = ["2025", "2026", "2027", "2028", "2029"]
plr = lambda fig, nm, lab, t=PB, exact=False, cols=YP, ys=YPL: [(N(fig, f"{nm} {y}", "PL", f"{c}{r('PL', lab, after=t, exact=exact)}") if isinstance(k.raw("PL", f"{c}{r('PL', lab, after=t, exact=exact)}"), float) else None) for c, y in zip(cols, ys)]
rev = plr("表5", "合併營收（基準）", "合併營收", exact=True); ebitda = plr("表5", "調整後 EBITDA（基準）", "調整後 EBITDA", exact=True); da = plr("表5", "折舊攤銷（基準）", "折舊攤銷")
opi = plr("表5", "營業利益（基準）", "營業利益（GAAP）"); intr = plr("表5", "利息費用淨額（基準）", "利息費用淨額"); ni = plr("表5", "淨利（基準）", "淨利", exact=True)
eps = plr("表5", "每股盈餘（基準）", "EPS（GAAP 稀釋"); epsA = plr("圖5", "每股盈餘（樂觀）", "EPS（GAAP 稀釋", PA); epsC = plr("圖5", "每股盈餘（保守）", "EPS（GAAP 稀釋", PC)
cl = plr("圖6", "雲端服務營收（基準）", "分部：雲端服務"); co = plr("圖6", "託管與其他營收（基準）", "分部：託管與其他")
rc_ = lambda lab, col="B", fig="圖8": N(fig, f"Recon {lab}（{col}）", "Recon", f"{col}{r('Recon', lab)}")
p_claim = rc_("每 MW 年收入：已簽 B300 合約換算中點"); p_iren = rc_("IREN–Microsoft 長約每 MW 年收入"); p_short = rc_("短期合約（Prime GB200 12 個月）")
p_q3 = rc_("Q3 每 MW 年營收"); p_q3m = rc_("Q3 每 MW 年營收", "E")
need_cmp = calc("表4", "支持最新收盤所需的同業比較每股價值", (px - w_dcf * tp_dcf) / (1 - w_dcf), "（最新收盤 − DCF 權重 × DCF 目標價）÷ Comparable 權重")
need_x = calc("表4", "所需同業比較 ÷ 模型同業比較 − 1", need_cmp / tp_cmp - 1, "上一列 ÷ Comparable 目標價 − 1")
co_sh = calc("圖1", "託管分部占兩分部企業價值（基準）", co_ps[1] / (co_ps[1] + cl_ps[1]), "Val 託管分部每股 ÷（雲端＋託管分部每股）")

intro = ("模型的命題（模型原文節錄）：WhiteFiber 以多年期專用運算合約、客戶預付與 NC-1 託管長約支撐擴張，問題是這些擴張能否以高於資金成本的報酬轉成營收與現金，同時不讓資金缺口失控。"
         "雲端營收＝在役 MW × 計費比例 × 每 MW 年收入（Tokenomics 的持有成本 × 由 IREN 與 Microsoft 長約類比來的價格倍數）；託管與其他（NC-1、MTL、代管服務）照合約路徑，三情境相同。"
         "會計年度＝日曆年；金額為美元，分部與現金流以百萬美元計。")
ways0 = [("託管分部企業價值（每股）", co_ps[1]), ("雲端分部企業價值（每股）", cl_ps[1]), ("扣淨負債等（每股）", nd_ps[1]), ("同業比較＝分部加總（基準）", cmpS[1]), ("現金流折現（三情境都是 0）", tp_dcf), ("加權目標價（兩法各半）", tp)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "目標價靠什麼撐？現價落在哪裡？",
          f"<b>撐住目標價的是託管，不是雲端。</b>基準情境的分部加總裡，託管分部（NC-1 等資料中心長約，以上市資料中心同業 {fmt(m_co, 1)} 倍估）每股 {fmt(co_ps[1], 1)} {UN}，占兩分部企業價值的 {pct(co_sh, 0)}；雲端分部（新雲同業 {fmt(m_cl, 2)} 倍）只有 {fmt(cl_ps[1], 1)}，扣掉淨負債後是 {fmt(cmpS[1], 1)} {UN}。"
          f"現金流折現三個情境都是 0（擴產的自由現金流長期為負），所以加權目標價 {fmt(tp, 2)} {UN}等於分部加總打對折，比最新收盤 {fmt(px, 2)} {UN}{'低' if up < 0 else '高'} {pct(abs(up), 1)}，{rate}。",
          hbar_chart(ways0, UN, colors=[C[1], C[0], "#9aa0a6", C[3], C[2], RCOL[rate]], ref=(px, f"最新收盤 {fmt(px, 2)}"), ml=280),
          f"分部貢獻是模型估值頁的拆解（折回目標價時點、未扣淨負債的兩分部企業價值每股，以及淨負債、非上市投資與 0 下限的合計）；同業倍數取 {px_m_date} 的報價。託管分部營收三情境相同（NC-1 合約、MTL 與代管服務路徑），託管 EBITDA 率是假設 [Assumed]。",
          "Val 0.2、0.2b、0.3 各列。")
c1 = card("c1", "圖 1b", "把量、價格、託管倍數換掉，評等會變嗎？",
          ("<b>量怎麼換都不變</b>：只計已具名合約 " + f"{fmt(tpS[2], 2)}、延後一年 {fmt(c_delay, 2)}、建得多 {fmt(tpS[0], 2)} {UN}，都是{rating(U(tpS[2]))}。" if all(rating(U(v)) == rate for v in (tpS[2], c_delay, tpS[0])) else "量會影響評等。")
          + "會改變評等的讀法：" + "；".join(f"{nm} {fmt(v, 2)} {UN}（{spct(u)}，{rt}）" for nm, v, u, rt in flips) + "。"
          "價格往上的讀法估值會到買進以上，但基準情境五年自由現金流仍為負，照模型規則列「收支不足」。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"最新收盤 {fmt(px, 2)}"), ml=300)
          + fold(table(["讀法", f"目標價（{UN}）", "相對最新收盤", "照評等規則"], [[esc(nm), fmt(v, 2), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
          f"相對 {px_date} 收盤 {fmt(px, 2)} {UN}（與模型用的收盤相同）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空；五年自由現金流合計為負者不列買進（紫色「收支不足」）。"
          "「只看某情境」是該情境單獨的目標價；其餘各列是模型換掉該項輸入後整本重算。公司合約換算值是公司已簽合約的總金額經功耗換算（有利害關係），模型沒有採用。",
          "Val 結論各列；Sens 主表。")
props = [["雲端在役產能（量）", f"⁠2026 年底 {fmt(mw['基準'][0], 1)} MW → 2027 年底 {fmt(mw['基準'][1], 0)} → 2028 年底 {fmt(mw['基準'][2], 0)} → 2030 年底 {fmt(mw['基準'][4], 0)} MW", "公司沒有揭露季末在役 MW，2026 年的數字是假設；之後是情境路徑 [Assumed]"],
         ["每 MW 年收入（價格）", f"⁠2027 年 {fmt(pmw[1], 2)} → 2030 年 {fmt(pmw[4], 2)} 百萬美元", f"持有成本 × 價格倍數；倍數由 IREN 與 Microsoft 長約類比（{fmt(p_iren, 1)}）。公司已簽合約換算約 {fmt(p_claim, 1)}（公司資料換算）"],
         ["託管與其他營收", f"⁠2027 年 {fmt(co[2], 1)} → 2028 年 {fmt(co[3], 1)} {MU}（三情境相同）", "NC-1 長約（單一主要承租人）、MTL 與代管服務；NC-2、NC-3 只有意向書，沒有計入"],
         ["合併營收", f"⁠2026 年 {fmt(rev[1], 1)} → 2027 年 {fmt(rev[2], 1)} → 2028 年 {fmt(rev[3], 1)} {MU}", "2026 年＝前三季實績＋第四季模型"],
         ["資金", f"⁠2026–2030 年自由現金流合計 {fmt(gate[1], 0)} {MU}；外部融資 {fmt(extf[1], 0)} {MU}", f"⁠2030 年底股數比 2026 年 9 月底多 {pct(dil[1], 0)}"],
         ["估值", f"現金流折現三個情境都是 0；目標價全部來自分部加總（雲端 {fmt(m_cl, 2)} 倍、託管 {fmt(m_co, 1)} 倍）", "新雲同業四家、資料中心同業兩家"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題：每多建 1 MW 雲端產能，是否創造高於資金成本的價值；託管長約能否撐住現金流。<b>模型的答案是雲端擴產價值為負，價值落在託管</b>；雲端每 MW 年收入模型用 {fmt(pmw[1], 2)}（2027 年），公司已簽合約換算約 {fmt(p_claim, 1)} 百萬美元。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目在模型裡沒有公司揭露或第三方數字可對。", "Thesis、PL、Fund、Val、Recon 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + c1 + t1

# ───────── 2 估值 ─────────
ratio = calc("圖2", "共識 ÷ 模型目標價", tp_cons / tp, "市場共識目標價 ÷ 加權目標價")
four = [("現金流折現（DCF）", tp_dcf), ("同業比較（分部加總）", tp_cmp), ("兩法各半（主要目標價）", tp), (f"市場共識（{cons_date}）", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"現金流折現是 <b>0</b>（三個情境的企業價值都是負的），同業比較（分部加總）{fmt(tp_cmp, 2)} {UN}，各半得 <b>{fmt(tp, 2)} {UN}（對最新收盤 {spct(up)}）</b>。市場共識目標價 {fmt(tp_cons, 1)} {UN}是模型的 {fmt(ratio, 2)} 倍，資料日期與現價日不同，只能粗略對照。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"最新收盤 {fmt(px, 2)}"), ml=260),
          f"目標價都是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}；企業價值為負時每股價值取 0（股東有限責任）。同業比較：2028 年雲端分部 EBITDA × 新雲同業中位數 {fmt(m_cl, 2)} 倍＋託管分部 EBITDA × 資料中心同業 {fmt(m_co, 1)} 倍，減 2027 年底淨負債。權重各 {pct(w_dcf, 0)} 是假設。", "Val 結論各列。")
rel = [calc("表2", f"情境目標價相對最新收盤 {s}", U(v), "情境目標價 ÷ 最新收盤 − 1") for s, v in zip(SC, tpS)]
t2 = tcard("t2", "表 2", "三個情境各值多少？建得多是不是比較值錢？",
           f"情境目標價：樂觀 {fmt(tpS[0], 2)}、<b>基準 {fmt(tpS[1], 2)}</b>、保守 {fmt(tpS[2], 2)} {UN}，建得多只略高，因為差別全在雲端分部的 EBITDA 乘上 {fmt(m_cl, 2)} 倍；託管三情境相同。照現金流折現，三情境企業價值都是負的，建得越多越負（{fmt(evS[0], 0)}／{fmt(evS[1], 0)}／{fmt(evS[2], 0)} {MU}）。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 2) for v in tpS], ["相對最新收盤"] + [spct(v, 0) for v in rel], [f"分部加總每股（{UN}）"] + [fmt(v, 2) for v in cmpS],
                                    [f"　雲端分部每股（{UN}）"] + [fmt(v, 2) for v in cl_ps], [f"　託管分部每股（{UN}）"] + [fmt(v, 2) for v in co_ps], [f"　淨負債等每股（{UN}）"] + [fmt(v, 2) for v in nd_ps],
                                    [f"2028 年調整後 EBITDA（{MU}）"] + [fmt(v, 1) for v in ebS], [f"現金流折現企業價值（{MU}）"] + [fmt(v, 0) for v in evS], [f"五年自由現金流（{MU}）"] + [fmt(v, 0) for v in gate], ["情境權重"] + [pct(v, 0) for v in wS]]),
           "情境目標價＝該情境的現金流折現（都是 0）與分部加總各半。", "Val DCF、Comparable 與結論各列；Fund 收支關卡；In 情境權重。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
tv = []
for j in sorted(k.idx["Sens"]):
    d = k.idx["Sens"][j]
    if 3 < j < r("Sens", "快照檢查") and isinstance(d.get("A"), str) and isinstance(d.get("G"), float):
        a = re.sub(r"（.*", "", d["A"].strip())
        lo = N("圖3", f"{a} 低", "Sens", f"D{j}") if isinstance(d.get("D"), float) else None
        hi = N("圖3", f"{a} 高", "Sens", f"F{j}") if isinstance(d.get("F"), float) else None
        if (lo or 0) != 0 or (hi or 0) != 0:
            tv.append(({"定價倍數 k 調整": "每 MW 年收入 −10%／+20%", "IF_HoldEcon 四世代同時": "四個晶片世代的持有成本同時取低／高", "長約價格證據": "長約價格的類比來源取低／高",
                        "新增 MW 每 MW 年收入改用公司合約換算值": "新增產能改用公司合約換算的價格"}.get(a, a), lo, hi))
tv.sort(key=lambda x: -max(abs(x[1] or 0), abs(x[2] or 0)))
bigs = [x for x in tv if max(abs(x[1] or 0), abs(x[2] or 0)) >= 1]
tv_show = [x for x in tv if x not in bigs][:8]
f2 = lambda x: "／".join(spct(v) for v in x[1:] if v is not None)
need_up = calc("圖3", "升到買進所需的目標價變動", px * 1.25 / tp - 1, "最新收盤 × 1.25 ÷ 加權目標價 − 1")
need_dn = calc("圖3", "降到放空所需的目標價變動", px * 0.75 / tp - 1, "最新收盤 × 0.75 ÷ 加權目標價 − 1")
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"影響最大的是<b>{tv_show[0][0]}</b>（{f2(tv_show[0])}），其次 {tv_show[1][0]}（{f2(tv_show[1])}）、{tv_show[2][0]}（{f2(tv_show[2])}）。以最新收盤計，目標價多 {pct(need_up, 0)} 才到買進（照規則會先碰上收支關卡），少 {pct(-need_dn, 0)} 就變放空。"
          + ("另有 " + "、".join(f"{x[0]}（{f2(x)}）" for x in bigs) + " 超出刻度、不在圖上。" if bigs else ""),
          tornado(tv_show),
          f"一次只改一項、其餘不動，整本重算；共 {len(tv)} 項有變動，圖上是影響最大的 8 項。括號內依序是輸入取低值／取高值的結果。DCF 是 0，所以只動現金流折現參數（折現率、永續成長率等）的列都沒有影響。", "Sens 主表「低：相對基準」「高：相對基準」欄。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
jr = r("RevDCF", "加權目標價＝現價")
k_need = N("表4", "模型用現價下支持現價所需的價格倍數", "RevDCF", f"D{jr}"); p_need = N("表4", "模型用現價下支持現價所需的 2030 年每 MW 年收入", "RevDCF", f"G{jr}")
t4 = card("t4", "表 4", "股價要成立，哪一項要變成多少？",
          f"現金流折現是 0，股價只能靠同業比較那一半撐：要支持最新收盤 {fmt(px, 2)} {UN}，分部加總每股要 {fmt(need_cmp, 2)} {UN}，是模型的 {spct(need_x)}；也就是說，<b>現價低於把模型的分部加總打對折</b>。"
          f"模型反向檢驗做的是 {px_m_date} 的股價 {fmt(px_m, 2)} {UN}：每 MW 年收入整條路徑只要模型的 {fmt(k_need, 2)} 倍（2030 年 {fmt(p_need, 2)} 百萬美元）就撐得住。",
          table(["要成立的條件（一次只改一項）", "模型", "支持股價所需"], [[f"分部加總每股（對最新收盤 {fmt(px, 2)}）", fmt(tp_cmp, 2), fmt(need_cmp, 2)], [f"2030 年每 MW 年收入（對 {px_m_date} 的 {fmt(px_m, 2)}）", fmt(pmw[4], 2), fmt(p_need, 2)]]),
          "第一列是本頁計算：現金流折現固定為 0，求加權目標價等於最新收盤所需的同業比較值。第二列是模型反向 DCF 頁的整本重算結果（以同一天收盤反解）。反解值不是評等門檻。", "RevDCF 各列；Val 結論各列；markets/prices/closes_latest.csv。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
opm = [(calc("表5", f"營業利益率 {y}（基準）", a / b, "PL 營業利益 ÷ 合併營收") if a is not None else None) for y, a, b in zip(YPL, opi, rev)]
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"三個情境 2026–2029 年每年都虧損，建得越多每股虧越多。基準情境每股盈餘 2026 年 {fmt(eps[1], 2)} → 2027 年 {fmt(eps[2], 2)} → 2028 年 <b>{fmt(eps[3], 2)} {UN}</b> → 2029 年 {fmt(eps[4], 2)}。原因是折舊與利息：2028 年調整後 EBITDA {fmt(ebitda[3], 1)}，折舊攤銷 {fmt(da[3], 1)}、利息 {fmt(intr[3], 1)} {MU}。",
          line_chart(YPL[1:], [{"name": "樂觀", "y": epsA[1:], "color": C[1], "dash": True, "label_pts": [3]}, {"name": "基準", "y": eps[1:], "color": C[0], "label_pts": [0, 1, 2, 3]}, {"name": "保守", "y": epsC[1:], "color": C[2], "dash": True, "label_pts": [3]}], f"{UN}／股"),
          "美國一般公認會計原則（GAAP）稀釋每股盈餘。2026 年＝前三季實績＋第四季模型（2026 年淨損含一次性項目）；2027 年起是模型預估。AI 設備按公司的 5 年年限折舊。", "PL 三情境的 EPS 列。")
t5 = tcard("t6", "表 5", "損益摘要（基準情境；2025 年實績，2026 年含前三季實績）",
           f"營收 2025 年 {fmt(rev[0], 1)} → 2026 年 {fmt(rev[1], 1)} → 2027 年 {fmt(rev[2], 1)} → 2028 年 {fmt(rev[3], 1)} {MU}；營業利益率 2027 年 {pct(opm[2], 0)}、2028 年 {pct(opm[3], 0)}。",
           table([MU] + [y + ("" if i < 1 else " 預估") for i, y in enumerate(YPL)], [["合併營收"] + [F(v, 1) for v in rev], ["　雲端服務"] + [F(v, 1) for v in cl], ["　託管與其他"] + [F(v, 1) for v in co], ["調整後 EBITDA"] + [F(v, 1) for v in ebitda],
                  ["折舊攤銷"] + [F(v, 1) for v in da], ["營業利益（GAAP）"] + [F(v, 1) for v in opi], ["　營業利益率"] + [pct(v, 0) for v in opm], ["利息費用淨額"] + [F(v, 1) for v in intr], ["淨利"] + [F(v, 1) for v in ni], [f"每股盈餘（{UN}）"] + [F(v, 2) for v in eps]]),
           "取自模型 PL 頁的情境 B 區塊。2025 年模型只列營收、營業利益與淨利的實績。", "PL 情境 B 各列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
cl_sh = calc("圖6", "雲端服務占營收 2028（基準）", cl[3] / rev[3], "PL 分部雲端服務 ÷ 合併營收")
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"基準情境營收 2026 年 {fmt(rev[1], 1)} → 2028 年 {fmt(rev[3], 1)} {MU}，雲端服務 2028 年占 {pct(cl_sh, 0)}；成長來自雲端在役產能由 {fmt(mw['基準'][0], 1)} MW 增到 {fmt(mw['基準'][2], 0)} MW。託管與其他 2027 年起約 {fmt(co[2], 0)}–{fmt(co[3], 0)} {MU}，三情境相同。",
          bar_chart(YPL, [{"name": "雲端服務", "y": cl, "color": C[0]}, {"name": "託管與其他", "y": co, "color": C[1]}], MU, stacked=True, split=1)
          + fold(table([MU] + YPL, [["雲端服務"] + [F(v, 1) for v in cl], ["託管與其他（NC-1、MTL、代管、其他）"] + [F(v, 1) for v in co], ["合併營收"] + [F(v, 1) for v in rev]]), "展開分部營收表"),
          "雲端服務營收＝平均在役 MW × 計費比例 × 每 MW 年收入。託管與其他照 NC-1 合約、MTL 與代管服務路徑。2026 年＝前三季實績＋第四季模型。", "PL 情境 B 分部列；Thesis 在役 MW 與每 MW 年收入。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6

# ───────── 7 專屬 ─────────
w30 = rc_("Wattonomics 2030 年底上線 MW", "B", "圖7")
c7 = card("c7", "圖 7", "「量」：雲端在役產能三個情境差多少？",
          f"2030 年底：樂觀 {fmt(mw['樂觀'][4], 0)}、<b>基準 {fmt(mw['基準'][4], 0)}</b>、保守 {fmt(mw['保守'][4], 0)} MW（保守只計已具名合約）。資料中心層（Wattonomics）同年的讀數是 {fmt(w30, 1)} MW，比保守情境還低，模型的量明顯高於資料中心層；但量換低不改變評等（圖 1b），因為雲端擴產在模型裡價值為負，建得少反而資金缺口較小。",
          line_chart(YL, [{"name": "樂觀", "y": mw["樂觀"], "color": C[1], "dash": True, "label_pts": [4]}, {"name": "基準", "y": mw["基準"], "color": C[0], "label_pts": [0, 2, 4]}, {"name": "保守", "y": mw["保守"], "color": C[2], "dash": True, "label_pts": [4]}], "MW"),
          "在役 MW 是 IT 口徑、年底值；2026 年的在役量是假設（公司未揭露）。資料中心層讀數取自模型對帳頁，是本專案上層模型的推估。", "Thesis 三情境在役 MW；Recon E 節。")
bars8 = [("模型 2027 年（基準）", pmw[1]), ("第三季實績回算（含在役假設）", p_q3), ("類比：IREN 與 Microsoft 長約", p_iren), ("公司短期合約（GB200 12 個月）", p_short), ("公司已簽 B300 合約換算中點", p_claim)]
c8 = card("c8", "圖 8", "「價格」：每 MW 一年收多少錢？",
          f"模型 2027 年 {fmt(pmw[1], 2)} 百萬美元，接近類比的 IREN 長約 {fmt(p_iren, 1)}；公司已簽 B300 合約換算約 {fmt(p_claim, 1)}、短期合約約 {fmt(p_short, 1)}（公司資料換算，有利害關係）。<b>價格是雲端分部價值的關鍵</b>：新增產能改用合約換算值，目標價 {fmt(c_new, 2)} {UN}。第三季用模型的在役假設回算約 {fmt(p_q3, 1)}，比模型同口徑的 {fmt(p_q3m, 1)} 高，但公司沒有揭露在役 MW，這個回算含假設。",
          hbar_chart(bars8, "百萬美元／MW·年", colors=[C[0], C[3], "#9aa0a6", C[1], C[1]], ml=280),
          "模型的每 MW 年收入＝在役晶片世代加權的持有成本 × 價格倍數；倍數由別家公司的長約類比而來（不是 WhiteFiber 自己的合約）。合約換算值＝合約總金額 ÷ 以 Tokenomics 功耗換算的 MW，口徑未必與模型相同。", "Thesis 每 MW 年收入；Recon C、D、E 節。")
FB = r("Fund", "情境 B：逐年來源與用途"); FC = "DEFGH"
ig = row("圖9", "新增投資級債", "Fund", r("Fund", "新增投資級債", after=FB), FC, YL); eq = row("圖9", "新股", "Fund", r("Fund", "新股", after=FB, exact=True), FC, YL); hy = row("圖9", "高息債", "Fund", r("Fund", "高息債", after=FB), FC, YL)
c9 = card("c9", "圖 9", "錢從哪裡來？股東被稀釋多少？",
          f"基準情境 2026–2030 年自由現金流合計 <b>{fmt(gate[1], 0)} {MU}</b>，要對外籌 {fmt(extf[1], 0)} {MU}：投資級債、高息債與新股都要。到 2030 年底股數比 2026 年 9 月底多 <b>{pct(dil[1], 0)}</b>；淨負債最高是調整後 EBITDA 的 {fmt(lev[1], 1)} 倍、利息保障倍數最低 {fmt(icr[1], 2)} 倍，兩項都超過模型的警戒線。",
          bar_chart(YL, [{"name": "新增投資級債", "y": ig, "color": C[0]}, {"name": "高息債", "y": hy, "color": C[1]}, {"name": "新股", "y": eq, "color": C[2]}], MU, stacked=True),
          "2026 年只含第四季。外部融資由投資級債（有上限）、新股（每年不超過市值的兩成）與高息債組成。控股股東另有關係人借款（模型說明頁的風險登錄）。", "Fund 收支關卡與情境 B 逐年各列。")
sec7 = sec("s7", "7　WhiteFiber 專屬：量、價格、資金") + c7 + c8 + c9

# ───────── 8 對帳 ─────────
def rcn(lab):
    j = r("Recon", lab)
    return N("表6", f"{lab} 對照值", "Recon", f"B{j}"), N("表6", f"{lab} 模型基準", "Recon", f"E{j}"), N("表6", f"{lab} 差距（基準）", "Recon", f"F{j}")
g26 = rcn("FY2026 合併營收 vs 9M 實績"); arr = rcn("2027 年底雲端年化營收"); rpo27 = rcn("FY2027：雲端 RPO 排程"); rpo29 = rcn("FY2029：雲端 RPO 排程")
t6 = tcard("t8", "表 6", "模型和公司預期、已簽合約對得起來嗎？",
           f"2026 年營收模型 {fmt(g26[1], 1)} 對 {fmt(g26[0], 1)} {MU}（前三季實績＋公司第四季預期），差 {spct(g26[2], 0)}。<b>2027 年底雲端年化營收模型 {fmt(arr[1], 1)}，低於公司 2027 年中的目標 {fmt(arr[0], 0)} {MU}</b>（公司目標，有利害關係）。已簽合約的 2027 年排程 {fmt(rpo27[0], 1)}，模型雲端營收 {fmt(rpo27[1], 1)}；到 2029 年模型 {fmt(rpo29[1], 1)} 遠高於已簽排程 {fmt(rpo29[0], 1)}，多出的部分要靠新簽約。",
           table(["對照項目", "本模型（基準）", "對照值", "說明"], [[f"2026 年合併營收（{MU}）", fmt(g26[1], 1), fmt(g26[0], 1), "前三季實績＋公司第四季雲端預期＋模型第四季託管"], [f"2027 年底雲端年化營收（{MU}）", fmt(arr[1], 1), fmt(arr[0], 0), "公司 2027 年中目標"],
                    [f"2027 年雲端營收（{MU}）", fmt(rpo27[1], 1), fmt(rpo27[0], 1), "已簽合約（RPO）排程"], [f"2029 年雲端營收（{MU}）", fmt(rpo29[1], 1), fmt(rpo29[0], 1), "已簽合約（RPO）排程"],
                    ["2030 年底雲端在役 MW", fmt(mw["基準"][4], 0), fmt(w30, 1), "資料中心層（Wattonomics）"], [f"加權目標價（{UN}）", fmt(tp, 2), fmt(tp_cons, 1), f"市場共識目標價（{cons_date}）"]], num_from=9),
           "公司預期與目標是公司自己的說法（有利害關係）。模型只對照、不校準。", "Recon A、B、E 節；Val。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
nchk, bad = k.checks()
state = S("表7", "模型狀態", "Sens", f"D{r('Sens', '模型狀態')}")
bad_txt = "全部為 0" if not bad else f"{len(bad)} 格不為 0：" + "；".join(f"{sh}!{c}" for sh, c, *_ in bad[:4])
t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}，狀態 {state}；{fmt(nchk, 0)} 格核對值{bad_txt}。" + ("" if SAMEPX else f"<b>模型的股價是舊的：</b>模型用 {px_m_date} 收盤 {fmt(px_m, 2)} {UN}（當時上檔 {spct(up_m)}，估值評等{rate_val_m}，套收支關卡後列「{rate_m}」），{px_date} 收盤是 {fmt(px, 2)} {UN}；本頁的評等以最新收盤計（{spct(up)}，{rate}），目標價與同業倍數沒有隨新股價重算。"),
           table(["項目", "狀態"], [["模型版本與狀態", f"{ver}｜{state}"], ["核對格", f"{fmt(nchk, 0)} 格；{bad_txt}"], ["模型用的現價", f"{px_m_date} 收盤 {fmt(px_m, 2)} {UN}（上檔 {spct(up_m)}，模型列「{rate_m}」）"], ["最新收盤（本頁評等用）", f"{px_date} {fmt(px, 2)} {UN}（上檔 {spct(up)}，{rate}）"], ["市場共識目標價", cons_date]]),
           "核對格＝模型各頁以「檢查／核對」開頭的數值列。", "各頁核對列；Sens 模型狀態；Val；markets/prices/closes_latest.csv。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往上</b>：加權目標價要到 {fmt(px * 1.25, 2)} {UN}（多 {pct(need_up, 0)}）才是買進，而且照規則還要五年自由現金流轉正才能列買進；敏感度表沒有一案讓基準情境五年收支轉正。",
    f"<b>往下</b>：加權目標價跌破 {fmt(px * 0.75, 2)} {UN}（少 {pct(-need_dn, 0)}）就變放空；單項裡營業費用率高案（{fmt(c_opx, 2)}）與現金流折現權重 70%（{fmt(c_w70, 2)}）{"都會跌破" if max(c_opx, c_w70) < px * 0.75 else "不一定跌破"}，託管 EBITDA 率低案（{fmt(c_co_lo, 2)}）接近但{"還沒到" if c_co_lo >= px * 0.75 else "已跌破"}。",
    "<b>價格</b>：公司若揭露季末在役 MW，而雲端營收 ÷ 平均在役 MW 持續遠高於模型的每 MW 年收入，表示價格倍數低估。",
    "<b>託管</b>：NC-1 的承租人（單一主要客戶）融資與付款、NC-2 與 NC-3 是否簽成正式租約。",
    "<b>每季可觀察</b>：季報的雲端與託管營收、已簽合約（RPO）與客戶預付、資本支出、借款與股數。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    f"<b>股價與同業倍數停在 {px_m_date} 收盤。</b>本公司在觀察名單，不接每週換價。預設：重新納入追蹤時再換價重算。",
    f"<b>每 MW 年收入要不要採用公司合約換算值。</b>模型 2027 年 {fmt(pmw[1], 2)}、合約換算約 {fmt(p_claim, 1)}；新增產能改用換算值，目標價 {fmt(c_new, 2)} {UN}。預設：維持，等公司揭露在役 MW 後檢驗。",
    "<b>量的對照。</b>模型基準的雲端在役量遠高於資料中心層讀數；Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），這個模型還沒重讀。預設：待模型更新時對準。"], cls="pend")
limits = box("模型的已知限制", [
    "公司未揭露季末雲端在役 MW；2026 年的在役量是假設，「每 MW 年收入」的實績回算因此也含假設。",
    "價格倍數由別家公司的長約類比而來；同業比較只有四家新雲與兩家資料中心營運商。",
    "客戶集中（前三季最大客戶占雲端營收一半；NC-1 單一主要承租人）、控股股東關係人借款、可轉債與零履約價買權沒有完整建模（模型風險登錄）。",
    "模型以期初餘額計息，新增借款當年的利息少算（模型對帳頁有列金額）。",
    "市場共識目標價的資料日期與現價日不同，只作對照。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>WhiteFiber 最新收盤 {fmt(px, 2)} {UN}（{px_date}），模型加權目標價 <b>{fmt(tp, 2)} {UN}（{spct(up)}）</b>，{rate}。"
          f"現金流折現三個情境都是 0，目標價全來自分部加總，其中託管長約占大半。五年自由現金流 {fmt(gate[1], 0)} {MU}。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 2)} {UN}，對最新收盤 {spct(up)}，和模型用同一天收盤。同業倍數同一天換價後，分部加總升到 {fmt(tp_cmp, 2)}；五年收支仍為負，評等若升到買進會改列「收支不足」。",
       f"<b>為什麼中立：價值在託管，不在雲端。</b>雲端擴產在模型裡賺不回資金成本，現金流折現是 0；分部加總每股 {fmt(cmpS[1], 1)} {UN}裡，託管分部 {fmt(co_ps[1], 1)}、雲端 {fmt(cl_ps[1], 1)}，再扣淨負債。股價 {fmt(px, 2)} 比分部加總打對折的 {fmt(tp, 2)} 低。",
       f"<b>本庫偏空的是 AI 硬體年新增量</b>；WhiteFiber 的量是自己的在役產能，模型基準 2030 年底 {fmt(mw['基準'][4], 0)} MW；量換低，評等也不變，建得少反而資金缺口較小。",
       f"<b>越做越缺錢。</b>基準情境 2028 年每股盈餘 {fmt(eps[3], 2)} {UN}；五年要對外籌 {fmt(extf[1], 0)} {MU}，股數增加 {pct(dil[1], 0)}，淨負債最高是 EBITDA 的 {fmt(lev[1], 1)} 倍。",
       f"<b>最需要觀察：</b>NC-1 託管承租人的付款與 NC-2、NC-3 租約；季報的雲端營收與在役 MW（公司目前不揭露）；新簽合約的每 MW 價格是否接近公司換算的 {fmt(p_claim, 1)} 百萬美元。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("最新收盤", fmt(px, 2), UN, f"{px_date}"), ("加權目標價", fmt(tp, 2), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, "三情境企業價值皆為負"),
         ("分部加總", fmt(tp_cmp, 2), UN, f"託管 {fmt(m_co, 1)} 倍、雲端 {fmt(m_cl, 2)} 倍"), ("五年自由現金流", fmt(gate[1], 0), MU, "基準情境 2026–2030 年"), ("變成放空的目標價", fmt(px * 0.75, 2), UN, f"少 {pct(-need_dn, 0)}")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.2（從底層資料重做）｜模型 {ver}｜現價日 {px_date}｜金額：美元"
foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除，標「推論」者未經模型重跑。本頁沒有改動模型的任何輸入。"
        "評等以最新收盤對模型的加權目標價計；目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("WhiteFiber（WYFI）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot).replace("｜0.000 美元", "｜0 美元").replace('class="val">0.000<', 'class="val">0<')
from simple_cfg2 import neg_txt   # 文字裡的 ASCII 負號換成「−」（核對 Q 的 S7）
out = neg_txt(out)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
