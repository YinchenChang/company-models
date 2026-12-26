"""Oracle（ORCL）個股閱讀頁 v1.0（從底層資料重做）。
資料：company-models oracle/dist 的個股模型活頁簿（計算程式輸出；工作表 README In Q Thesis Seg PL IS CF Fund RPO Sites Debt Lease Val RevDCF Sens Recon Coord）、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 oracle.py 輸出.html 清單.json"""
from bk import *

P = "Oracle"
k = K(P, "oracle/dist/*Oracle個股模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "美元", "十億美元"
SC = ["樂觀（A）", "基準（B）", "保守（C）"]


def IN(key, col="E", fig="輸入"):
    """In 頁依 A 欄鍵（完全相同）讀數值；E＝基準、D＝敏感度低、F＝敏感度高。"""
    j = r("In", key, exact=True)
    return N(fig, f"In 頁 {key}（{ {'D': '低', 'E': '基準', 'F': '高'}[col] }）", "In", f"{col}{j}")


# ───────── 基本數字 ─────────
V = lambda lab, **kw: r("Val", lab, **kw)
px = N("橫幅", "現價", "Val", f"C{V('現價', exact=True)}")
px_date = S("橫幅", "現價日", "In", f"E{r('In', 'px_date', exact=True)}")[:10]
px2, px2_date = latest_px(P, "ORCL")
SAMEPX = px2_date == px_date and abs(px2 - px) < 1e-6
tp = N("橫幅", "加權目標價", "Val", f"C{V('目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("橫幅", "現金流折現目標價（情境加權）", "Val", f"C{V('DCF 目標價（情境加權）')}")
tp_cmp = N("橫幅", "分部加總目標價（情境加權）", "Val", f"C{V('Comparable 目標價')}")
jc = V("市場共識目標價")
tp_cons = N("估值", "市場共識目標價", "Val", f"C{jc}")
cons_txt = S("估值", "市場共識目標價說明", "Val", f"F{jc}")
cons_date = re.search(r"(\d{4}-\d\d-\d\d)", cons_txt).group(1)
U = lambda v: v / px - 1
up = calc("橫幅", "上檔空間", U(tp), "加權目標價 ÷ 現價 − 1")
rate = rating(up)
rate_m = S("橫幅", "模型投資建議", "Val", f"C{V('投資建議', exact=True)}")
assert rate == rate_m == "中立", (rate, rate_m)   # 本頁文字照中立寫；評等變了要重寫
assert abs(up - N("橫幅", "模型上檔空間", "Val", f"C{V('上檔空間：加權目標價')}")) < 1e-9
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)
ds_tp = calc("橫幅", "放空門檻的目標價（現價 × 0.75）", px * 0.75, "現價 × 0.75")
ds_gap = calc("橫幅", "加權目標價高於放空門檻的金額", tp - ds_tp, "加權目標價 − 現價 × 0.75")
ds_g = calc("橫幅", "目標價少多少就變放空", ds_tp / tp - 1, "現價 × 0.75 ÷ 加權目標價 − 1")
ds_px = calc("橫幅", "現價漲到多少就變放空", tp / 0.75, "加權目標價 ÷ 0.75")
by_tp = calc("橫幅", "買進門檻的目標價（現價 × 1.25）", px * 1.25, "現價 × 1.25")
# 每 MW 年收入：公司自己的數據（In 頁 K2 節）
p_old = IN("p_old"); p_new = IN("p_new"); p_new_lo = IN("p_new", "D"); p_oai = IN("p_oai"); p_oai_hi = IN("p_oai_hi"); p_iren = IN("p_long"); p_one = IN("p_rpo"); byo = IN("byo_r"); ai_shr = IN("ai_shr")
wacc = N("估值", "WACC", "Val", f"C{V('WACC')}")
tpS = row("表2", "情境目標價", "Val", V("情境目標價（DCF"), "CDE", SC)
dcfS = row("表2", "DCF 情境價值（12 個月後）", "Val", V("DCF 情境價值推到 12 個月後"), "CDE", SC)
sotS = row("表2", "分部加總每股（折回目標價時點）", "Val", V("分部加總每股價值（折回目標價時點"), "CDE", SC)
evS = row("表2", "DCF 企業價值（評價日）", "Val", V("企業價值（評價日）"), "CDE", SC)
tvS = N("表2", "DCF 永續價值占企業價值（基準）", "Val", f"C{V('DCF 永續價值占比')}")
nd0 = N("表2", "淨借款（評價日）", "Val", f"C{V('淨借款（借款＋融資租賃')}")
aishS = row("表2", "OCI AI 占分部加總企業價值", "Val", V("OCI AI 占分部加總企業價值"), "CDE", SC)
tp_aimult = N("表2", "對照：分部加總的 OCI AI 改用同業倍數時的加權目標價", "Val", f"C{V('對照：加權目標價（分部加總的 OCI AI 改用同業倍數）')}")
w_dcf = IN("w_dcf")

# Thesis 三情境區塊
TA, TB, TC = (r("Thesis", f"情境 {x}（") for x in "ABC")
YT = "EFGHIJ"; YL = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
th = lambda nm, lab, t, fig="命題": row(fig, f"{nm}", "Thesis", r("Thesis", lab, after=t), YT, YL)
aiB = th("OCI AI 算力營收（基準）", "OCI AI 算力營收", TB, "圖6"); ociB = th("OCI 營收（基準）", "Cloud Infrastructure（OCI）營收", TB, "圖6")
naiB = th("OCI 非 AI 營收（基準）", "OCI 其他（非 AI）營收", TB, "圖6")
opxB = th("AI 營運費用（基準）", "AI 營運費用", TB, "圖7"); rentB = th("AI 機房租金（基準）", "AI 機房租金", TB, "圖7"); depB = th("AI 折舊（基準）", "AI 折舊（", TB, "圖7")
aopB = th("OCI AI 分部利潤貢獻（基準）", "OCI AI 分部利潤貢獻", TB, "圖7"); amB = th("OCI AI 營業利益率（基準）", "OCI AI 營業利益率", TB, "圖7")
roic = {s: th(f"AI 增量 ROIC（{s}）", "AI 增量 ROIC", t, "圖8") for s, t in zip(SC, (TA, TB, TC))}
mwB = th("已連網 AI MW-IT 期末（基準）", "已連網 AI MW-IT", TB, "命題")
# 設備總帳（v0.7.1）
LG = r("Thesis", "設備總帳：FY2028")
lg = lambda lab: N("表1b", f"設備總帳 {lab}（基準）", "Thesis", f"D{r('Thesis', lab, after=LG)}")
L_ = [lg(x) for x in ("FY27 下半年新增產能的設備", "FY2028 新增產能的設備", "減：客戶自備硬體", "加：FY2029 新增設備", "減：FY27Q2 末已入帳", "減：FY27 下半年 AI 資本支出", "FY2028 AI 資本支出（總帳")]
lg_old = lg("對照：v0.7.0 舊法"); lgC = N("表1b", "設備總帳 FY2028 AI 資本支出（保守）", "Thesis", f"E{r('Thesis', 'FY2028 AI 資本支出（總帳', after=LG)}"); lgC_old = N("表1b", "設備總帳 舊法（保守）", "Thesis", f"E{r('Thesis', '對照：v0.7.0 舊法', after=LG)}")
assert abs(sum(L_[:6]) - L_[6]) < 1e-9
cx28 = N("表1b", "FY2028 資本支出合計（基準）", "CF", f"E{r('CF', '資本支出合計', nth=1)}")
assert cx28 > L_[6]
cx28_old = calc("表1b", "FY2028 資本支出合計（舊法，基準）", cx28 - L_[6] + lg_old, "合計 − 總帳 ＋ 舊法")
i29 = YL.index("FY2029")
TS = r("Thesis", "命題答案摘要")
ts = lambda nm, lab: row("命題", nm, "Thesis", r("Thesis", lab, after=TS), "CDE", SC)
oci29 = ts("OCI 營收 FY2029", "OCI 營收 FY2029"); ai29 = ts("OCI AI 營收 FY2029", "其中 OCI AI 算力營收 FY2029"); am29 = ts("OCI AI 營業利益率 FY2029", "OCI AI 營業利益率 FY2029")
roic29 = ts("AI 增量 ROIC FY2029", "AI 增量 ROIC FY2029"); cx29 = ts("AI 資本支出累計 FY2027–FY2029", "AI 資本支出累計")
assert abs(roic29[1] - roic["基準（B）"][i29]) < 1e-9 and abs(am29[1] - amB[i29]) < 1e-9

# Recon 對照
def rc(lab, fig="表8"):
    j = r("Recon", lab)
    return N(fig, f"{lab}：對照值", "Recon", f"B{j}"), N(fig, f"{lab}：模型 B", "Recon", f"E{j}"), N(fig, f"{lab}：差距 B", "Recon", f"F{j}")
path29 = rc("Cloud Infrastructure（OCI）FY2029 vs 公司 OCI 營收路徑"); path30 = rc("Cloud Infrastructure（OCI）FY2030 vs 公司 OCI 營收路徑")
cr29 = rc("合併營收 FY2029 vs 共識"); ce28 = rc("GAAP EPS FY2028 vs 共識"); eb29 = rc("調整後 EBITDA FY2029 vs 共識")
t30 = rc("FY2030 合併營收 vs 公司目標"); f29 = rc("FY2029 自由現金流 vs 公司目標"); lv29 = rc("FY2029 淨借款 ÷ 調整後 EBITDA vs 公司目標")
g27 = rc("FY2027 營收 vs 公司指引下限"); h2f = rc("FY2027 下半年自由現金流 vs 公司說法")
am_claim = rc("FY2029 OCI AI 營業利益率 vs 公司說法")
eps_cons_src = S("表8", "共識 EPS 來源", "Recon", f"I{r('Recon', 'GAAP EPS FY2028 vs 共識')}")
eps_cons_date = re.search(r"(\d{4}-\d\d-\d\d)", eps_cons_src).group(1)
ratio29 = calc("命題", "模型 FY2029 OCI ÷ 公司路徑（基準）", oci29[1] / path29[0], "Thesis OCI 營收 FY2029 ÷ Recon 公司 OCI 路徑 FY2029")

# 反向 DCF（RevDCF，建置時以現價整本重算）
jr = r("RevDCF", "新增產能合約價")
pl_base = N("圖1", "新增產能合約價：模型證據值（基準）", "RevDCF", f"D{jr}"); pl_need = N("圖1", "新增產能合約價：現價隱含值", "RevDCF", f"E{jr}")
pl_lo = N("圖1", "新增產能合約價：敏感度低", "RevDCF", f"G{jr}"); pl_hi = N("圖1", "新增產能合約價：敏感度高", "RevDCF", f"H{jr}")
pl_nt = N("圖1", "新增產能合約價：中立與放空的分界（目標價＝現價 × 0.75）", "RevDCF", f"J{jr}")
pl_x = N("圖1", "新增產能合約價：現價隱含 ÷ 基準", "RevDCF", f"F{jr}")
rev_px = float(re.search(r"現價 ([\d.]+)", S("表4", "反向 DCF 快照說明", "RevDCF", "A3")).group(1))
rev_date = re.search(r"求解日 (\d{4}-\d\d-\d\d)", S("表4", "反向 DCF 快照說明", "RevDCF", "A3")).group(1)
assert abs(rev_px - px) < 0.01, (rev_px, px)
jm = r("RevDCF", "分部倍數調整係數"); jx = r("RevDCF", "每 MW IT 資本支出")

# 收支（CF、Fund、Lease）
jx27 = r("CF", "FY2027–FY2030 模型外部融資合計")
ext = row("圖9", "FY2027–FY2030 外部融資合計", "CF", jx27, "CDE", SC)
cap = N("圖9", "公司上限：FY2027–FY2030 新增融資", "CF", f"D{r('CF', '對照：公司上限')}")
over = row("圖9", "超出公司上限", "CF", r("CF", "超出公司上限"), "CDE", SC)
over_y = S("圖9", "超出上限的年份（基準）", "CF", f"D{r('CF', '超出上限的年份')}").strip()
gate = row("圖9", "收支關卡：FY2027–FY2031 自由現金流扣股利", "CF", r("CF", "收支關卡"), "CDE", SC)
trough = row("圖9", "融資前累積現金谷底", "Fund", r("Fund", "融資前累積現金谷底"), "CDE", SC)
tr_y = S("圖9", "谷底出現的期間（基準）", "Fund", f"D{r('Fund', '谷底出現的期間')}")
need_ext = row("圖9", "瀑布另需外部融资", "Fund", r("Fund", "瀑布另需外部融資"), "CDE", SC)
levpk = row("圖9", "調整後槓桿峰值", "Fund", r("Fund", "調整後槓桿峰值"), "CDE", SC)
lev_max = IN("lev_max"); min_cash = IN("min_cash")
FB = r("Fund", "情境 B（")
FY = "DEFGHI"; FYL = ["FY27 Q3–Q4", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
fcfB = row("圖9", "自由現金流（基準）", "Fund", r("Fund", "自由現金流（營運現金流 − 資本支出）", after=FB), FY, FYL)
pfcB = row("圖9", "融資前現金流（基準）", "Fund", r("Fund", "融資前現金流（營運來源 − 用途）", after=FB), FY, FYL)
cumB = row("圖9", "融資前累積現金（基準）", "Fund", r("Fund", "融資前累積現金（不做任何新融資", after=FB), FY, FYL)
lease_on = N("圖8", "在帳租賃負債（FY27Q2 末）", "Lease", f"D{r('Lease', '在帳租賃負債（現值')}")
lease_unc = N("圖8", "未起租租賃承諾（未折現，FY27Q2 末）", "Lease", f"D{r('Lease', '未起租租賃承諾')}")
lease_c2 = N("圖8", "Q2 已起租（288 → 263 淨減少）", "Lease", f"D{r('Lease', 'Q2 已起租')}")
lease_term = IN("lease_term"); lease_q = IN("lease_q")
LB = r("Lease", "情境 B：AI 機房租金")
llB = row("圖8", "租賃負債（在帳＋已起租，期末；基準）", "Lease", r("Lease", "租賃負債", after=LB), FY, FYL)
unc_ann = calc("圖8", "未起租承諾全部起租後的年租金（直線）", lease_unc / lease_term, "未起租承諾 ÷ 租約期限")
cfo_h1 = IN("cfo_h1")

# 敏感度
SE = r("Sens", "快照檢查")
sens = []
for j in sorted(k.idx["Sens"]):
    d = k.idx["Sens"][j]
    if 3 < j < SE and isinstance(d.get("A"), str) and isinstance(d.get("C"), float) and isinstance(d.get("E"), float) and isinstance(d.get("L"), str):
        sens.append((d["A"].strip(), str(d.get("B", "")), N("圖3", f"{d['A'].strip()} 低案加權目標價", "Sens", f"C{j}"), N("圖3", f"{d['A'].strip()} 高案加權目標價", "Sens", f"E{j}"), j))
ds_cases = [(a, min(lo, hi)) for a, b, lo, hi, j in sens if min(lo, hi) < ds_tp and not a.startswith("舊法") and "舊法" not in a]
by_cases = [(a, max(lo, hi)) for a, b, lo, hi, j in sens if max(lo, hi) > by_tp]
SENS_NM = {"新增產能只用 37–60 個月的 RPO 推算": "只用較晚的一段訂單換算價格", "RPO 中非 AI 合約的扣除額": "訂單中非 AI 合約的扣除額", "RPO 中非 AI 合約的扣除額加倍（兩桶都加倍）": "訂單中非 AI 合約扣除加倍", "FY27 下半年與 FY2028 新增產能的設備由客戶自備的比例": "設備由客戶自備的比例（0／41%）", "FY27Q2 末已入帳、還沒連網的 AI 設備（v0.7.1）": "已入帳、還沒連網的設備（0／488 億美元）", "新增產能的設備單價改用公司投資人日的每 GW 370 億美元": "設備單價改用公司投資人日的每 GW 370 億美元", "新增產能每 MW 年收入（公司 RPO 推得）": "新增產能合約價（11.9／16.0）", "新增產能改用媒體報導的 OpenAI 合約": "新增產能改用媒體報導的 OpenAI 合約", "新增產能每 MW 年收入（×係數）": "新增產能合約價 ×0.9／×1.2", "舊法對照：全部 MW 借 IREN–Microsoft 合約 9.70": "舊法：全部 MW 借 IREN 合約", "CPU 與 GPU 營收中 AI 的占比": "AI 占 CPU 與 GPU 營收的比例",
           "AI 設備經濟汰換壓力（低於 Tokenomics 區間；Assumed，待 Tokenomics 登錄）": "AI 設備經濟壽命 4 年",
           "IF_HoldEcon 四世代同時（每 MW 年持有成本）": "每 MW 年持有成本（只影響現貨部分）",
           "「OCI AI 以外」利潤率 m_sw": "OCI AI 以外的分部利潤率", "其餘業務（軟體等）前瞻 EV/EBITDA": "軟體同業倍數", "分部倍數（OCI 與其餘業務）": "分部倍數 ×0.8／×1.2",
           "隨需（現貨）占計費產能比例": "隨需（現貨）占計費產能", "合約容量上限（三情境）": "合約容量上限 ×0.9／×1.1"}
nm_ = lambda a: SENS_NM.get(a, re.sub(r"（[^）]*）$", "", a))
SR = r("Sens", "加權目標價相對基準（HTML")
tv = []
for j in sorted(k.idx["Sens"]):
    d = k.idx["Sens"][j]
    if j > SR + 1 and isinstance(d.get("A"), str) and isinstance(d.get("B"), float) and isinstance(d.get("C"), float):
        lo = N("圖3", f"{d['A'].strip()} 低（相對基準）", "Sens", f"B{j}"); hi = N("圖3", f"{d['A'].strip()} 高（相對基準）", "Sens", f"C{j}")
        if max(abs(lo), abs(hi)) > 0 and "舊法" not in d["A"]:   # 舊法對照不是敏感度，另列圖 1b
            tv.append((d["A"].strip(), lo, hi))
tv.sort(key=lambda x: -max(abs(x[1]), abs(x[2])))
big = [x for x in tv if max(abs(x[1]), abs(x[2])) > 0.4]
tv_show = [x for x in tv if x not in big][:10]
sget = lambda key: next(t for t in sens if t[0].startswith(key))
s_life = sget("AI 折舊年限"); s_pl = sget("新增產能每 MW 年收入（公司"); s_oai = sget("新增產能改用媒體"); s_old = sget("舊法對照"); s_ai = sget("CPU 與 GPU"); s_cap = sget("合約容量上限"); s_gna = sget("OCI 其他（非 AI）FY2027"); s_od = sget("隨需"); s_dl = sget("建設延誤"); s_q2 = sget("FY27 Q2 交付"); s_mult = sget("分部倍數"); s_econ = sget("AI 設備經濟汰換壓力"); s_w = sget("DCF 權重"); s_one = sget("新增產能只用"); s_na = next(x for x in sens if x[0] == "RPO 中非 AI 合約的扣除額"); s_na2 = sget("RPO 中非 AI 合約的扣除額加倍"); s_byo = sget("FY27 下半年與 FY2028 新增產能的設備"); s_open = sget("FY27Q2 末已入帳"); s_cx0 = sget("FY2028 資本支出改回"); s_u37 = sget("新增產能的設備單價")

# ───────── 1 命題與核心問題 ─────────
intro = ("模型的命題：Oracle 已簽約的雲端合約（剩餘履約義務 RPO " + fmt(IN("rpo", fig="命題"), 0) + " 十億美元，FY27 Q2 末，約一半來自 OpenAI／Stargate，二手報導）能不能以高於資金成本的報酬轉成營收與現金，同時不把資產負債表撐破。"
         "AI 算力營收＝已連網 MW × 計費比例 × 每 MW 年收入：既有機隊用 Oracle 自己上一季的營收換算，新增產能用公司訂單（RPO）換算；SaaS、授權、支援、硬體、服務各自依成長率推。"
         "會計年度 FY(t)＝t−1 年 6 月到 t 年 5 月；金額為美元。")
need_x = calc("圖1", "現價隱含新增產能合約價 ÷ 模型", pl_need / pl_base, "RevDCF 現價隱含值 ÷ 基準")
ways0 = [("既有機隊（自己上一季的營收換算）", p_old), ("保守讀法：新舊容量同一個價格", p_new_lo), ("只用較晚的一段訂單（第 37–60 個月）", p_one), ("中立與放空的分界線", pl_nt), ("媒體報導的 OpenAI 合約", p_oai), ("模型採用：公司兩段訂單合看", pl_base), ("現價成立所需", pl_need), ("敏感度上限", pl_hi), ("對照：IREN 的合約（舊版借用）", p_iren)]
_side = {rating(U(v)) for v in (s_oai[3], tp)}
assert _side == {"中立"} and rating(U(s_pl[2])) == rating(U(s_one[2])) == "放空" and p_new_lo < p_one < pl_nt < p_oai
c0 = card("c0", "圖 1｜本頁最重要的一張", "新增的 AI 算力，每 MW 一年要收多少錢？",
          f"<b>公司訂單換算是 {fmt(pl_base, 2)} 百萬美元，低於 {fmt(pl_nt, 2)} 就是放空，只差 {pct(1 - pl_nt / pl_base, 0)}。</b>"
          f"只用較晚的一段訂單是 {fmt(p_one, 2)}（目標價 {fmt(s_one[2], 2)} 美元），新舊容量算同一個價格是 {fmt(p_new_lo, 2)}（{fmt(s_pl[2], 2)} 美元），兩種都是放空；用媒體報導的 OpenAI 合約是 {fmt(p_oai, 2)}（{fmt(s_oai[3], 2)} 美元），仍是中立。現價要成立得收 {fmt(pl_need, 2)}。",
          hbar_chart(ways0, "百萬美元／計費 MW·年", colors=["#9aa0a6", C[2], C[1], RCOL["放空"], C[1], C[0], "#191919", C[2], "#d0d0d0"], ml=290),
          f"模型採用的算法：公司 10-Q 的訂單餘額（RPO）638 十億美元，有 39% 在第 13–36 個月、33% 在第 37–60 個月認列。兩段合計四年，扣掉非 AI 雲端合約（估 {fmt(IN('rpo_na2') + IN('rpo_na'), 1)} 十億美元，假設）與既有機隊的營收，除以同四年新增的計費 MW。訂單是公司數字，MW 是推估，非 AI 扣除額沒有揭露：扣除加倍時目標價 {fmt(s_na2[3], 2)} 美元、{rating(U(s_na2[3]))}。較早那一段的訂單偏高，也可能是上線比模型快，不一定是價格高。媒體報導：OpenAI 五年約 3,000 億美元、4.5 GW，兩家公司都沒有證實；若 4.5 GW 含冷卻等設施用電，換算是 {fmt(p_oai_hi, 0)}（敏感度上限）。既有機隊 {fmt(p_old, 2)}＝公司揭露的 CPU 與 GPU 營收 65 億美元（FY27 第一季）× AI 占比 {pct(ai_shr, 0)}（假設）÷ 計費 MW，剛好接近 IREN 的 {fmt(p_iren, 2)}，但這是 Oracle 自己的營收。「現價成立所需」與「分界線」＝其他輸入不變，只動這個價格，整本重算反解（現價 {fmt(rev_px, 2)} 美元，求解日 {rev_date}）。口徑都是 IT 電力的 MW。",
          f"In 頁 K2 節 p_old、p_rpo2、p_rpo、p_oai、p_new；RevDCF!D{jr}:J{jr}；Sens。")
cases = [("模型目標價（三情境加權）", tp), ("只看樂觀情境", tpS[0]), ("只看保守情境", tpS[2]),
         ("只用較晚的一段訂單換算價格", s_one[2]), ("改用媒體報導的 OpenAI 合約價", s_oai[3]), ("新增產能合約價取上限 16.0", s_pl[3]), ("新增產能合約價取下限 11.9", s_pl[2]), ("訂單中非 AI 合約扣除加倍", s_na2[3]), ("不計客戶自備硬體", s_byo[2]), ("FY2028 要買的設備沒有一件先入帳", s_open[2]), ("舊法：FY2028 漏記先付的設備款", s_cx0[2]), ("舊法：全部 MW 借 IREN 合約", s_old[2]), ("AI 設備折舊 7 年", s_life[3]), ("AI 設備折舊 5 年", s_life[2]),
         ("已簽容量少 10%（訂單不變）", s_cap[2]), ("已簽容量多 10%（訂單不變）", s_cap[3]), ("建設延誤各加 6 個月", s_dl[3]), ("分部倍數 ×1.2", s_mult[3]), ("分部倍數 ×0.8", s_mult[2])]
c_up = [calc("圖1b", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]
c_rate = [rating(u) for u in c_up]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>往下比往上容易。</b>放空的門檻是 {fmt(ds_tp, 2)} 美元，只比目標價低 {fmt(ds_gap, 2)}；敏感度表 {sum('舊法' not in x[0] for x in sens)} 個案例（不計兩個舊法對照）中，{len(ds_cases)} 個的不利一端會變放空，{'沒有一個' if not by_cases else f'{len(by_cases)} 個'}會升到買進（{fmt(by_tp, 2)} 以上）。會變放空的主要是合約價偏低、非 AI 合約扣得多、AI 占比高、已簽容量更多而訂單不變、設備折舊縮短。",
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 2)}"), ml=260)
          + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 2), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等")
          + fold(table(["會變放空的案例", f"不利一端的目標價（{UN}）"], [[esc(nm_(a)), fmt(v, 2)] for a, v in sorted(ds_cases, key=lambda x: x[1])]), "展開會變放空的案例"),
          f"相對 {px_date} 收盤 {fmt(px, 2)} {UN}。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。每一列是模型一次改一項輸入後整本重算的三情境加權目標價；「只看某情境」是該情境單獨的目標價。長條顏色＝該讀法的評等。",
          "Val 情境目標價、Sens 主表 C、E 欄。")
props = [["交付：已簽站點的 AI 容量能否如期上線、計費", f"基準情境 FY2029 OCI 營收 {fmt(oci29[1], 1)} 十億美元（其中 AI 算力 {fmt(ai29[1], 1)}），與公司路徑 {fmt(path29[0], 0)} 相當（{pct(ratio29, 0)}）", "公司路徑是公司說法（Interested-party）；合約排程能否交付，公開資料無法判定（第 7 章）"],
         ["報酬：扣掉營運費用、機房租金與設備折舊後，AI 投入資本的報酬能否高於資金成本", f"還差一點：基準情境 FY2029 OCI AI 營業利益率 {pct(am29[1], 1)}、AI 增量投資報酬 {pct(roic29[1], 1)}，資金成本 {pct(wacc, 1)}", f"報酬取決於新增產能合約價（由公司訂單換算）；保守情境只有 {pct(roic29[2], 1)}。公司說 AI 合約毛利率 30–40%（公司說法，口徑不同）"],
         ["資金：缺口能否在不失去投資級、不大量發新股下補上", f"槓桿守得住：FY2027–FY2030 外部融資合計 {fmt(ext[1], 1)} 十億美元，{'高於' if ext[1] > cap + 0.05 else '在'}公司說的上限 {fmt(cap, 0)}{'' if ext[1] > cap + 0.05 else ' 以內'}；租賃調整後槓桿峰值 {fmt(levpk[1], 2)} 倍（上限 {fmt(lev_max, 1)}）", f"{fmt(ext[1], 1)} 含 2026 年 11 月已完成的股債增資 20（毛額）" + (f"；超出的 {fmt(over[1], 1)} 落在 {over_y}" if over[1] > 0.05 else "") + "。前提是只建已簽站點；公司若繼續擴張，缺口會更大"]]
t1 = tcard("t1", "表 1", "模型的三個命題，現在各自的答案是什麼？",
           f"<b>基準情境交付過關；資金撐得住，但會超過公司說的融資上限；報酬沒過</b>：AI 增量投資報酬 {pct(roic29[1], 1)}，略低於資金成本 {pct(wacc, 1)}；容量若照保守情境打折，報酬只剩 {pct(roic29[2], 1)}。",
           table(["命題", "模型現在的答案（FY2029 指會計年度）", "依據與疑點"], props, num_from=9),
           "「公司路徑」「公司上限」「AI 合約毛利率」都是公司說法（有利害關係）；模型只拿來對照，不校準。", "Thesis 命題答案摘要；Recon；CF 外部融資列；Fund 槓桿峰值；Val WACC。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + c1 + t1

# ───────── 2 估值 ─────────
ratio_c = calc("圖2", "市場共識 ÷ 模型加權目標價", tp_cons / tp, "市場共識目標價 ÷ 加權目標價")
four = [("① 現金流折現（情境加權）", tp_dcf), ("② 分部加總（情境加權）", tp_cmp), ("③ 加權目標價（評等依此）", tp), (f"④ 市場共識（{cons_date}）", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"<b>兩種方法給的評等不一樣</b>：只看現金流折現是 {fmt(tp_dcf, 2)} 美元（{spct(U(tp_dcf))}，{rating(U(tp_dcf))}），只看分部加總是 {fmt(tp_cmp, 2)} 美元（{spct(U(tp_cmp))}，{rating(U(tp_cmp))}）；各半得 {fmt(tp, 2)} 美元（{spct(up)}）。市場共識 {fmt(tp_cons, 0)} 美元是模型的 {fmt(ratio_c, 1)} 倍（賣方，Interested-party）。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 2)}"), ml=260),
          f"目標價都是 12 個月後的價值。① 無槓桿自由現金流以資金成本 {pct(wacc, 1)} 折現，永續成長 3%、新投資報酬率＝資金成本。② 分部加總：OCI AI 以 AI 模組自己的現金流折現計（同業只有兩家，倍數只作對照），SaaS 與 OCI 非 AI 乘軟體同業倍數，授權、支援、硬體、服務乘成熟軟體倍數，取 FY2029 EBITDA；若 OCI AI 改用同業倍數，加權目標價 {fmt(tp_aimult, 2)} 美元（差額主要是 AI 的資本密集度）。兩種方法不獨立：分部加總裡的 OCI AI 用的也是同一組現金流折現。沒有使用歷史相對倍數，所以「不用相對倍數」的結果與目標價相同。③ 現金流折現權重 {pct(w_dcf, 0)} 是假設（30% 是 {fmt(s_w[2], 2)}、70% 是 {fmt(s_w[3], 2)} 美元）；情境權重 25%／50%／25%。",
          f"Val 結論各列（C{V('DCF 目標價（情境加權）')}:C{jc}）。")
t2 = tcard("t2", "表 2", "三個情境各值多少？",
           f"情境目標價樂觀 {fmt(tpS[0], 2)}、<b>基準 {fmt(tpS[1], 2)}</b>、保守 {fmt(tpS[2], 2)} 美元，<b>連樂觀情境也{'低於' if tpS[0] < px else '高於'}現價 {fmt(px, 2)}</b>；單獨看，樂觀與基準是{rating(U(tpS[0]))}、保守是{rating(U(tpS[2]))}。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 2) for v in tpS], ["相對現價"] + [spct(U(v)) for v in tpS], [f"　現金流折現每股（12 個月後，{UN}）"] + [fmt(v, 2) for v in dcfS],
                                   [f"　分部加總每股（目標價時點，{UN}）"] + [fmt(v, 2) for v in sotS], [f"現金流折現企業價值（評價日，{MU}）"] + [fmt(v, 1) for v in evS], ["OCI AI 占分部加總企業價值"] + [pct(v, 0) for v in aishS]]),
           f"評價日 2026-11-30（FY27 Q2 資產負債表，已含 2026 年 11 月交割的股債增資）。淨借款（含融資租賃、非控制權益，扣現金與非上市投資）{fmt(nd0, 1)} {MU}。基準情境永續價值占現金流折現企業價值 {pct(tvS, 0)}。",
           "Val 0.1 DCF、0.2 分部加總、0.3 結論各列。")
assert rating(U(tpS[0])) == rating(U(tpS[1])) and tpS[0] < px and tp_dcf < px
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
f2 = lambda x: (f"{spct(x[1])}，只測單邊" if abs(x[2]) < 1e-6 else f"{spct(x[2])}，只測單邊" if abs(x[1]) < 1e-6 else f"{spct(x[1])}／{spct(x[2])}")
c3 = card("c3", "圖 3", "哪些假設最能撼動目標價？",
          f"影響最大的是<b>決定單價的項目與設備壽命</b>：{nm_(tv_show[0][0])}（{f2(tv_show[0])}）、{nm_(tv_show[1][0])}（{f2(tv_show[1])}）、{nm_(tv_show[2][0])}（{f2(tv_show[2])}）。"
          + ("另有" + "、".join(f"{nm_(a)}（{f2((a, lo, hi))}）" for a, lo, hi in big) + " 超出刻度、不在圖上。" if big else "")
          + f"目標價少 {pct(-ds_g, 0)} 就變放空。",
          tornado([(nm_(a), lo, hi) for a, lo, hi in tv_show]),
          f"一次只改一項、其餘不動，整本重算三情境加權目標價，除以基準。共 {len(tv)} 項有變動，圖上是扣掉超出刻度的 {len(big)} 項後影響最大的 10 項。「低／高」指輸入取低值或高值，不是目標價的高低（例如延誤加長時目標價下降）。「合約容量上限 ×1.1」反而讓目標價下降，是因為訂單總額固定、容量越多，換算出的單價越低。AI 設備經濟壽命 4 年一案低於 Tokenomics 的年限區間，是模型自訂的壓力測試（Assumed）。",
          f"Sens 第 {SR + 2} 列起的「加權目標價相對基準」兩欄；主表 C、E 欄。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
rv_rows = []
for lab in ("新增產能合約價", "每 MW IT 資本支出", "分部倍數調整係数".replace("数", "數"), "CPU 與 GPU 營收中 AI 的占比", "客戶出資覆蓋比", "WACC 調整"):
    j = r("RevDCF", lab)
    d = k.idx["RevDCF"][j]
    cell = lambda c: (fmt(N("表4", f"{lab} {c} 欄", "RevDCF", f"{c}{j}"), 3 if abs(d[c]) < 1 else 2) if isinstance(d.get(c), float) else esc(str(d.get(c) or "—")))
    rv_rows.append([esc(re.sub(r"（.*", "", d["A"])), cell("D"), cell("E"), cell("J"), esc(str(d.get("I") or "—"))])
t4 = tcard("t4", "表 3", "股價要成立，哪個假設得改到多少？",
           f"只動一項時，<b>新增產能合約價要 {fmt(pl_need, 2)}（基準 {fmt(pl_base, 2)}）、或每 MW 設備成本只剩 Tokenomics 基準的 {pct(N('表4', '每 MW 資本支出倍數：現價隱含', 'RevDCF', f'E{jx}'), 0)}、或分部倍數同乘 {fmt(N('表4', '分部倍數：現價隱含', 'RevDCF', f'E{jm}'), 2)} 倍</b>；客戶出資、折現率在合理範圍內都撐不到現價。",
           table(["驅動", "基準", "現價隱含值", "中立與放空分界", "是否在敏感度區間內"], rv_rows),
           f"做法：其他輸入不變，只動一項，整本重算，反解加權目標價等於現價（或現價 × 0.75）。快照用的現價 {fmt(rev_px, 2)}、求解日 {rev_date}。反解值說明「現價隱含什麼」，不是評等門檻。",
           f"RevDCF!A5:K12。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
PS = [r("PL", "EPS（GAAP 稀釋）", nth=i) for i in range(3)]
YP = "CDEFGHI"; YPL = ["FY2026"] + YL
epsS = {s: row("圖5", f"EPS（{s}）", "PL", j, YP, YPL) for s, j in zip(SC, PS)}
eB = epsS["基準（B）"]
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"基準情境 FY2026 實績 {fmt(eB[0], 2)} 美元，FY2027 {fmt(eB[1], 2)} 大致持平、<b>FY2028 {fmt(eB[2], 2)}</b>、FY2029 {fmt(eB[3], 2)}：新合約上線後營收跟上，設備折舊與機房租金同時增加。"
          f"FY2028 市場共識 {fmt(ce28[0], 2)} 美元，模型低 {pct(-ce28[2], 0)}（共識是 {eps_cons_date} 的資料，財報前）。",
          line_chart(YPL, [{"name": "樂觀", "y": epsS["樂觀（A）"], "color": C[1], "dash": True, "label_pts": [3]}, {"name": "基準", "y": eB, "color": C[0], "label_pts": [0, 1, 2, 3, 6]},
                           {"name": "保守", "y": epsS["保守（C）"], "color": C[2], "dash": True, "label_pts": [3]}], f"{UN}／股", split=0),
          "美國一般公認會計原則（GAAP）稀釋每股盈餘。FY2026 是實績；FY2027＝上半年實績＋下半年模型；FY2028 起是模型預估。", "PL 三情境 EPS 列。")
IS0 = r("IS", "項目")
isr = lambda lab, exact=False: row("表5", f"標準損益表 {lab}", "IS", r("IS", lab, exact=exact, before=r("IS", "比率")), "CDEFGHIJK", ["FY2024", "FY2025", "FY2026"] + YL)
s_rev = isr("營收", True); s_cogs = isr("營業成本（COGS）", True); s_gp = isr("毛利", True); s_gm = isr("毛利率", True); s_opx = isr("營業費用"); s_op = isr("營業利益", True); s_om = isr("營業利益率", True)
s_oth = isr("其他收入"); s_pt = isr("稅前利益", True); s_ni = isr("稅後淨利", True); s_eps = isr("EPS（GAAP 稀釋）", True)
hdr = ["FY2024", "FY2025", "FY2026"] + [y + " 預估" for y in YL]
t5 = tcard("t6", "表 4", "簡明損益表（GAAP；FY2024–FY2026 實績，FY2027–FY2032 基準情境預估）",
           f"營收由 FY2026 的 {fmt(s_rev[2], 1)} 增到 FY2029 的 {fmt(s_rev[5], 1)} {MU}，<b>毛利率由 {pct(s_gm[2], 0)} 降到 {pct(s_gm[5], 0)}</b>：AI 折舊與機房租金進營業成本；營業利益率 FY2026 {pct(s_om[2], 0)}、FY2028 {pct(s_om[4], 0)}。",
           table([MU] + hdr, [["營收"] + [F(v, 1) for v in s_rev], ["營業成本"] + [F(v, 1) for v in s_cogs], ["毛利"] + [F(v, 1) for v in s_gp], ["　毛利率"] + [pct(v, 0) for v in s_gm],
                              ["營業費用（行銷、研發、管理、攤銷、重組）"] + [F(v, 1) for v in s_opx], ["營業利益"] + [F(v, 1) for v in s_op], ["　營業利益率"] + [pct(v, 0) for v in s_om],
                              ["其他收入（淨額，含利息費用）"] + [F(v, 1) for v in s_oth], ["稅前利益"] + [F(v, 1) for v in s_pt], ["稅後淨利"] + [F(v, 1) for v in s_ni], [f"每股盈餘（{UN}）"] + [F(v, 2) for v in s_eps]]),
           "取自模型的標準損益表（情境 B）。模型以分部利潤與未分攤費用推營業利益，預測期的營業成本與營業費用是拆分（營業費用為殘差）。FY2026 的其他收入含非營業收入 3.5 十億美元（預測期不估），所以 FY2027 淨利年增為負。", f"IS 第 {IS0}–{IS0 + 16} 列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
ai_sh = calc("圖6", "OCI AI 占 OCI 營收 FY2029（基準）", aiB[i29] / ociB[i29], "Thesis OCI AI ÷ OCI 營收")
mw29 = mwB[i29]
c6 = card("c6", "圖 6", "OCI 營收由哪兩塊組成？和公司路徑差多少？",
          f"基準情境 OCI 營收 FY2027 {fmt(ociB[0], 1)}、FY2029 {fmt(ociB[2], 1)} {MU}，AI 算力占 {pct(ai_sh, 0)}；<b>FY2029 與公司路徑 {fmt(path29[0], 0)} 相當（{pct(ratio29, 0)}）</b>，FY2030 {fmt(path30[1], 0)} 低於公司的 {fmt(path30[0], 0)}，因為模型不假設再簽新站點。已連網 AI 容量 FY2029 年底 {fmt(mw29, 0)} MW-IT（已簽站點上限）。",
          bar_chart(YL, [{"name": "OCI AI 算力", "y": aiB, "color": C[0]}, {"name": "OCI 其他（非 AI）", "y": naiB, "color": C[2]}], MU, stacked=True,
                    line={"name": "公司 OCI 路徑（FY2027–FY2030）", "y": [N("圖6", f"公司 OCI 路徑 FY{y}", "Recon", f"B{r('Recon', f'Cloud Infrastructure（OCI）FY{y} vs 公司 OCI 營收路徑')}") for y in (2027, 2028, 2029, 2030)] + [None, None]}),
          "OCI AI 算力＝計費 MW × 每 MW 年收入（延誤 3 個月、計費比例 95%；每 MW 年收入由公司營收與訂單換算）；OCI 其他（非 AI）是公開資料沒有拆分下的殘差推估，再依成長率推。公司路徑是公司在 FY26 第四季財報時給的說法（Interested-party），模型不校準；模型 FY2027–FY2029 高於那條路徑，但 FY2027 合併營收與公司這一季重申的指引（90 以上）相符。", "Thesis 情境 B；Recon B 節。")
econ = [("OCI AI 算力營收", aiB[i29]), ("− AI 營運費用（電、維護、人員）", -opxB[i29]), ("− AI 機房租金", -rentB[i29]), ("− AI 設備折舊", -depB[i29]), ("＝ OCI AI 分部利潤", aopB[i29])]
c7 = card("c7", "圖 7", "AI 算力每賺 1 元，被什麼吃掉？（FY2029，基準）",
          f"營收 {fmt(aiB[i29], 1)} {MU}，扣營運費用 {fmt(opxB[i29], 1)}、機房租金 {fmt(rentB[i29], 1)}、<b>設備折舊 {fmt(depB[i29], 1)}</b> 後，剩 {fmt(aopB[i29], 1)}（營業利益率 {pct(amB[i29], 1)}）。折舊最大：設備按 {fmt(IN('life_ai'), 0)} 年攤（Tokenomics 年限）。",
          hbar_chart(econ, MU, colors=[C[0], C[3], C[3], C[3], RCOL[rate]], ml=280),
          f"公司說 AI 合約毛利率 30–40%（公司說法，不含折舊與租金的口徑可能不同）；模型的營業利益率含折舊與租金。AI 設備折舊年限改 7 年，加權目標價 {fmt(s_life[3], 2)} 美元；改 5 年 {fmt(s_life[2], 2)}。", "Thesis 情境 B 第 G 欄（FY2029）。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7

# ───────── 7 專屬：報酬、租約、資金 ─────────
c8 = card("c8", "圖 8", "AI 增量投資的報酬，和資金成本差多少？",
          f"<b>基準情境 FY2028 是 {pct(roic["基準（B）"][1], 1)}，FY2029 最高也只有 {pct(roic29[1], 1)}，一直低於資金成本 {pct(wacc, 1)}</b>；樂觀情境 FY2029 是 {pct(roic29[0], 1)}；保守情境幾乎沒有報酬（{pct(roic29[2], 1)}），因為容量少了、租金照付。FY2027–FY2029 的 AI 資本支出合計 {fmt(cx29[1], 0)} {MU}（基準）。",
          line_chart(YL[1:], [{"name": n_, "y": [v * 100 for v in roic[s][1:]], "color": c_, "dash": s != "基準（B）", "label_pts": [1, 4]} for s, n_, c_ in zip(SC, ("樂觀", "基準", "保守"), (C[1], C[0], C[2]))], "%",
                     ref=(wacc * 100, f"資金成本 {pct(wacc, 1)}")),
          f"AI 增量投資報酬＝OCI AI 稅後營業利益 ÷ 期初 AI 累計投入資本（毛額；機房以租賃取得、不計入）。FY2028 起報酬偏高的一部分來自客戶自備硬體：模型假設 FY27 下半年與 FY2028 新增產能有 {pct(byo, 0)} 的設備由客戶出錢，投入資本因此較少。這是模型在所列價格與成本假設下的輸出，不是獨立證據。", "Thesis 三情境「AI 增量 ROIC」列；Val WACC。")
rent_y = [rentB[i] for i in range(6)]
c9 = card("c9", "圖 9", "機房租約：帳上有多少、還有多少沒起租？",
          f"FY27 Q2 末帳上租賃負債 {fmt(lease_on, 1)} {MU}，<b>另有 {fmt(lease_unc, 0)} {MU}未起租承諾</b>（FY27 Q3 到 FY2029 起租、期限 15–19 年，10-Q）；全部起租後每年租金約 {fmt(unc_ann, 1)}（本頁計算，以 {fmt(lease_term, 0)} 年直線）。"
          f"模型的 AI 機房租金 FY2029 {fmt(rentB[2], 1)}、FY2031 {fmt(rentB[4], 1)} {MU}，三情境相同：<b>容量縮了，租金照付</b>。",
          bar_chart(YL, [{"name": "AI 機房租金（三情境相同）", "y": rent_y, "color": C[3]}], MU, line={"name": "租賃負債（期末）", "y": llB}),
          f"未起租承諾是 10-Q 揭露的未折現金額（公司未揭露可否撤銷）。承諾在 Q2 的淨減少 {fmt(lease_c2, 0)} 視為 Q2 已起租（淨額推論，模型的判斷）。租賃負債＝帳上＋已起租部分的現值；營業租賃的租金已在營業成本裡，負債只用於槓桿。", "Lease 頁；Thesis AI 機房租金列；In 頁 lease_term。")
c10 = card("c10", "圖 10", "錢從哪裡來？會超過公司說的上限嗎？",
          f"基準情境 {tr_y} 最缺錢：不再融資時現金谷底 {fmt(trough[1], 1)} {MU}，{f"低於最低現金 {fmt(min_cash, 0)}，要再借 {fmt(need_ext[1], 1)}" if need_ext[1] > 0.05 else f"仍高於最低現金 {fmt(min_cash, 0)}，不需要再籌資"}。這個算法只建已簽站點，FY2029 起幾乎不再擴張。<b>FY2027–FY2030 外部融資合計 {fmt(ext[1], 1)}（含 11 月已完成的 20），{"高於" if ext[1] > cap + 0.05 else "沒有超過"}公司說的上限 {fmt(cap, 0)}</b>；FY2027–FY2031 自由現金流扣股利合計 {fmt(gate[1], 0)}，收支關卡通過；租賃調整後槓桿峰值 {fmt(levpk[1], 2)} 倍、保守情境 {fmt(levpk[2], 2)} 倍（投資級上限 {fmt(lev_max, 1)}）。",
          bar_chart(FYL, [{"name": "自由現金流（營運現金流 − 資本支出）", "y": fcfB, "color": C[0]}], MU, line={"name": "融資前累積現金（不再融資）", "y": cumB}),
          f"FY27 Q3–Q4 只計下半年（上半年營運現金流 {fmt(cfo_h1, 1)}、資本支出已是實績）。缺口依序由現金（保留最低 {fmt(min_cash, 0)}）、投資級債（槓桿上限內）、新股、高息債補；公司上限（投資人日 2026-10-28，FY2027–FY2030 新增融資不超過 20）是公司說法，不含既有債到期再融資，模型只拿來對照。",
          "Fund 情境 B；CF 外部融資與公司上限列；In 頁 min_cash、lev_max。")
t7 = tcard("t10", "表 5", "FY2028 的設備款怎麼算？（基準情境）",
           f"<b>FY2028 的 AI 資本支出是 {fmt(L_[6], 1)} {MU}，舊版只有 {fmt(lg_old, 1)}。</b>舊版假設 FY2028 設備有 35% 在 FY2027 先付清，卻沒有檢查 FY2027 的預算裝不裝得下。現在改成把該買的設備全部列出，再扣掉已經買的。",
           table(["項目", MU, "依據"], [
               ["FY27 下半年新增產能的設備", fmt(L_[0], 1), "新增 MW × Tokenomics 每 MW 設備成本"], ["＋ FY2028 新增產能的設備", fmt(L_[1], 1), "同上"],
               ["− 客戶自備硬體", fmt(-L_[2], 1), f"上兩列的 {pct(byo, 0)}（公司說共 450 億美元；落在哪一年是假設）"], ["＋ FY2029 設備先付的部分", fmt(L_[3], 1), "35%，假設"],
               ["− FY27 Q2 末已入帳、還沒連網的設備", fmt(-L_[4], 1), "財報的設備原值與在建工程，扣掉已連網機隊的成本；推估"], ["− FY27 下半年 AI 資本支出", fmt(-L_[5], 1), "公司全年指引中點扣上半年實績與非 AI"],
               ["<b>＝ FY2028 AI 資本支出</b>", f"<b>{fmt(L_[6], 1)}</b>", f"舊法 {fmt(lg_old, 1)}"]], num_from=1),
           f"最弱的一列是「已入帳、還沒連網的設備」，公司沒有揭露：完全沒有時目標價 {fmt(s_open[2], 2)} 美元，取高值 {fmt(s_open[3], 2)}，都仍是{rating(U(s_open[2]))}。保守情境 FY2028 反而由 {fmt(lgC_old, 1)} 降為 {fmt(lgC, 1)}，因為容量少、FY2027 的預算照花，先買的設備留到之後用。供應商融資沒有從資本支出扣除：設備與欠款都是真的，只是晚付；公司若不把它列入資本支出，日後報的數字會比本表低。每 MW 設備成本若改用公司投資人日的每 GW 370 億美元，目標價 {fmt(s_u37[3], 2)}。", f"Thesis!D{LG + 2}:D{LG + 9}；In 頁 K3 節。")
sec7 = sec("s7", "7　Oracle 專屬：報酬、租約、資金") + t7 + c8 + c9 + c10

# ───────── 8 對帳 ─────────
t8 = tcard("t8", "表 6", "模型和公司說法、市場共識對得起來嗎？",
           f"<b>營收與公司、共識相近；自由現金流不能直接比。</b>FY2029 合併營收 {fmt(cr29[1], 1)} 對共識 {fmt(cr29[0], 1)}（{spct(cr29[2], 0)}），OCI 是公司路徑的 {pct(ratio29, 0)}。FY2029 自由現金流 {fmt(f29[1], 1)} 是「停止擴張」之後的現金流；公司目標 {fmt(f29[0], 0)} 以上，是同時還在擴產、要把 FY2030 營收做到 {fmt(t30[0], 0)} 的數字，模型只有 {fmt(t30[1], 1)}（{spct(t30[2], 0)}）。",
           table(["對照項目", "本模型（基準）", "對照值", "差距", "對照來源"], [
               [f"FY2027 合併營收（{MU}）", fmt(g27[1], 1), fmt(g27[0], 0), spct(g27[2], 1), "公司指引下限（Q2 重申）"],
               [f"FY2029 OCI 營收（{MU}）", fmt(path29[1], 1), fmt(path29[0], 0), spct(path29[2], 0), "公司 OCI 營收路徑"],
               [f"FY2029 合併營收（{MU}）", fmt(cr29[1], 1), fmt(cr29[0], 1), spct(cr29[2], 0), "市場共識"],
               [f"FY2029 調整後 EBITDA（{MU}）", fmt(eb29[1], 1), fmt(eb29[0], 1), spct(eb29[2], 0), "市場共識"],
               [f"FY2028 每股盈餘（{UN}）", fmt(ce28[1], 2), fmt(ce28[0], 2), spct(ce28[2], 0), f"市場共識（{eps_cons_date}，財報前）"],
               [f"FY2030 合併營收（{MU}）", fmt(t30[1], 1), fmt(t30[0], 0), spct(t30[2], 0), "公司目標（投資人日）"],
               [f"FY2029 自由現金流（{MU}）", fmt(f29[1], 1), fmt(f29[0], 0), f"{'+' if f29[2] >= 0 else '−'}{fmt(abs(f29[2]), 1)}", "公司目標（投資人日；公司仍在擴產，不能直接比）"],
               [f"FY2027 下半年自由現金流（{MU}）", fmt(h2f[1], 1), fmt(h2f[0], 0), f"{'+' if h2f[2] >= 0 else '−'}{fmt(abs(h2f[2]), 1)}", "公司說法（Q2 財報；差距以金額計）"],
               ["FY2029 淨借款 ÷ 調整後 EBITDA（倍）", fmt(lv29[1], 2), fmt(lv29[0], 1), "低於目標", "公司目標（投資人日）"],
               ["FY2029 OCI AI 營業利益率", pct(am_claim[1], 1), pct(am_claim[0], 0), "口徑不同", "公司說 AI 合約毛利率 30–40% 中點"],
               [f"加權目標價（{UN}）", fmt(tp, 2), fmt(tp_cons, 0), spct(tp / tp_cons - 1, 0), f"市場共識目標價（{cons_date}）"]], num_from=1),
           "公司指引、目標與說法是公司自己的數字（有利害關係）；市場共識是賣方與資料商的數字。模型都只作對照、不校準。淨借款不含營業租賃。", "Recon A、B、B2、C 節；Val 市場共識目標價。")
sec8 = sec("s8", "8　對帳") + t8

# ───────── 9 資料狀態 ─────────
nchk, bad = k.checks()
bad_txt = "全部為 0" if not bad else f"{len(bad)} 格不為 0：" + "；".join(f"{sh}!{c}＝{fmt(v, 3)}" for sh, c, a, v in bad[:3])
sens_chk = N("表7", "Sens 快照檢查", "Sens", f"C{SE}")
rev_chk = N("表7", "RevDCF 快照檢查", "RevDCF", f"D{r('RevDCF', '快照檢查')}")
t9 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}；{fmt(nchk, 0)} 格核對值{bad_txt}；敏感度與反向 DCF 快照與現行目標價的差 {fmt(abs(sens_chk) + abs(rev_chk), 2)}。" + (f"股價是 {px_date} 收盤，與價格檔最新一筆相同。" if SAMEPX else f"<b>股價不同步：</b>價格檔最新 {px2_date} {fmt(px2, 2)} {UN}。"),
           table(["項目", "狀態"], [["模型版本", ver], ["核對格", f"{fmt(nchk, 0)} 格；{bad_txt}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 2)} {UN}"], ["評價日", "2026-11-30（FY27 Q2 資產負債表）"],
                                   ["市場共識目標價", f"{cons_date}（Q2 財報後）"], ["共識每股盈餘、營收", f"{eps_cons_date}（Q2 財報前）"]]),
           "核對格＝模型各頁以「檢查／核對」開頭的數值列（不含標明應為 1 的）。", "各頁核對列；Sens、RevDCF 快照檢查；Val；markets/prices/closes_latest.csv。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>往下（放空，近）</b>：目標價少 {fmt(ds_gap, 2)} 美元（{pct(-ds_g, 0)}），或現價漲到 {fmt(ds_px, 2)} 美元以上，就變放空。對應的新增產能合約價是 {fmt(pl_nt, 2)} 百萬美元（模型 {fmt(pl_base, 2)}）。",
    f"<b>往上（買進，遠）</b>：目標價要到 {fmt(by_tp, 2)} 美元，合約價取敏感度上限也只有 {fmt(s_pl[3], 2)}。",
    "<b>交付與計費</b>：公司每季揭露的 AI 利用率、OCI 營收連續兩季高於樂觀情境路徑，表示延誤與價格假設過於保守。",
    "<b>每季可觀察</b>：OCI 營收與 AI 利用率、新簽長約的每 MW 價格、未起租租約的起租進度、資本支出與新融資規模、RPO 的變化。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；這次沒有動）", [
    f"<b>新增產能合約價還是推估。</b>訂單金額與認列時程是公司數字，MW 不是；公司若揭露 AI 合約的價格、或每年的在役 MW，應直接改用。預設：維持 {fmt(p_new, 2)}，各種讀法並列（圖 1）。",
    f"<b>客戶自備硬體的會計處理沒有揭露。</b>公司說有 450 億美元的硬體由客戶自備；模型假設是 FY27 下半年與 FY2028 新增產能的 {pct(byo, 0)}。完全不計時目標價 {fmt(s_byo[2], 2)} 美元。硬體到期後，模型仍假設由 Oracle 出錢汰換（偏保守）。",
    f"<b>CPU 與 GPU 營收中 AI 的占比（{pct(ai_shr, 0)}）沒有揭露。</b>改 78% 時目標價 {fmt(s_ai[2], 2)} 美元（{rating(U(s_ai[2]))}），改 95% 時 {fmt(s_ai[3], 2)} 美元（{rating(U(s_ai[3]))}）。預設：維持。",
    f"<b>第二季交付 MW 沒有揭露。</b>模型比照第一季的 850 MW；改用公司說法能保證的下限 350，目標價 {fmt(s_q2[2], 2)} 美元，仍是{rating(U(s_q2[2]))}。",
    f"<b>Q2 已起租的租約。</b>模型把未起租承諾在 Q2 的淨減少 {fmt(lease_c2, 0)} {MU}視為 Q2 起租（下限）；若 Q2 另有新簽，實際起租更多、租金更高。",
], cls="pend")
limits = box("模型的已知限制", [
    "OCI 的 AI 與非 AI 拆分沒有公開資料，AI 占比是假設（圖 3 有敏感度）；季度分部利潤只有少數幾季，「OCI AI 以外」的利潤率以 FY27 Q1 校準。",
    "OCI AI 的同業只有兩家，所以分部加總裡的 OCI AI 用 AI 模組自己的現金流折現，倍數只作對照。",
    "債務逐檔明細與到期表仍是 FY27 Q1 的口徑；市場共識的每股盈餘與營收是 Q2 財報前的舊資料。",
    "模型不讀上游資料中心層的量（Oracle 是算力出租方，容量由已簽站點與交付速度決定）；它的資本支出反過來寫回資料中心層。"])
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend + limits

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p><b>在門檻上：中立和放空都站得住，不宜單獨作為方向依據。</b>目標價 <b>{fmt(tp, 2)} {UN}（{spct(up)}）</b>，對 {px_date} 收盤 {fmt(px, 2)}，依規則是{rate}；低於 {fmt(ds_tp, 2)} 就是放空。關鍵是新增 AI 算力一年收多少錢，公司沒有揭露，只能從訂單推估。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>中立，但偏空、把握低。</b>目標價 {fmt(tp, 2)} {UN}，比現價低 {pct(-up, 1)}；再少 {fmt(ds_gap, 2)} 美元就是放空。",
       f"<b>評等看一個數字：新增產能每 MW 一年收多少錢。</b>公司兩段訂單合看是 {fmt(pl_base, 2)} 百萬美元；低於 {fmt(pl_nt, 2)} 就是放空。媒體報導的 OpenAI 合約（{fmt(p_oai, 2)}）仍是中立；只看較晚一段訂單（{fmt(p_one, 2)}）、新舊容量算同一個價格（{fmt(p_new_lo, 2)}），或非 AI 合約多扣一倍，就是放空。",
       f"<b>AI 算力的報酬略低於資金成本。</b>基準 FY2029 OCI AI 營收 {fmt(ai29[1] * 10, 0)} 億美元、營業利益率 {pct(am29[1], 1)}，AI 增量投資報酬 {pct(roic29[1], 1)}，資金成本 {pct(wacc, 1)}。這次補上漏記的設備款，FY2028 資本支出由 {fmt(cx28_old * 10, 0)} 億增為 {fmt(cx28 * 10, 0)} 億美元。另有 {fmt(lease_unc * 10, 0)} 億美元未起租承諾，容量縮了租金照付：保守情境的報酬只有 {pct(roic29[2], 1)}。",
       f"<b>兩種估值方法差很多。</b>只看現金流折現 {fmt(tp_dcf, 1)} 美元是{rating(U(tp_dcf))}，只看分部加總 {fmt(tp_cmp, 1)} 美元是{rating(U(tp_cmp))}。",
       "<b>最需要觀察：</b>季報的 OCI 營收與 AI 利用率；公司是否揭露 AI 合約價格或在役 MW；未起租租約的起租進度與 FY2028 的融資規模。"]
assert ext[1] > cap and levpk[1] < lev_max   # 表 1 結論句照「超過上限、槓桿守得住」寫
assert max(roic["基準（B）"][1:]) == roic29[1] < wacc and ociB[2] > path29[0]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價", fmt(px, 2), UN, f"{px_date} 收盤"), ("加權目標價", fmt(tp, 2), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 2), UN, f"資金成本 {pct(wacc, 1)}"),
         ("分部加總", fmt(tp_cmp, 2), UN, "OCI AI 以模組現金流折現"), ("AI 增量投資報酬", pct(roic29[1], 1), "", "基準 FY2029"), ("變成放空的目標價", fmt(ds_tp, 2), UN, f"只差 {fmt(ds_gap, 2)}")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v1.0（從底層資料重做）｜模型 {ver}｜現價日 {px_date}｜金額：美元；會計年度到 5 月底（FY2027＝2026 年 6 月至 2027 年 5 月）"
foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。估值與模型數字由程式自上述資料讀出或換算（頁首「這次改了什麼」取自本次修正的紀錄）；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("Oracle（ORCL）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
from simple_cfg2 import neg_txt   # 文字裡的 ASCII 負號換成「−」
out = neg_txt(out)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
