# Coherent（COHR，NYSE）收支與估值模型 v0.3（AI 半導體 Project：網通次產業內複製——光模組，樣板 innolight/）
# 用法：python3 cohr/build_cohr.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度：FY(t)＝t−1 年 7 月～t 年 6 月（6 月底結束）。FY(t) 一半落在 CY(t−1) 下半年、一半落在 CY(t) 上半年。
#   市場模型是日曆年：FY2027 資料中心＝CY2026 下半年（FY2027 Q1 指引＋Q2 假設）＋ hw × CY2027；FY2028＝（1 − hw）× CY2027 ＋ hw × CY2028；FY2029 同理。
# 金額：十億美元（US$B）；EPS：美元；口徑：公司 non-GAAP（排除股票薪酬、併購攤銷、重組、處分損益等）；淨利＝歸屬 Coherent 淨利。
# FY2026（2026-06 結束）為完整實績，即錨點。已出售事業（航太國防 A&D、慕尼黑雷射加工工具）以 FY2026 Q4 工業營收年化排除。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
import valuation_rule as VR
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
NET_F = only("markets/network/dist/*.xlsx"); TSMC_F = only("tsmc/dist/*.xlsx"); INL_F = only("innolight/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
NETR = {}
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    lab = r[0].value
    if lab in ("  其中 CPO", "  其中可插拔", "AI IT 資本支出（加速器 × 每顆 IT capex）"):
        NETR[lab.strip()] = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert len(NETR) == 3 and all(v is not None for k in NETR for v in NETR[k][0]), NETR.keys()
# 網通 CPO 三情境（markets/network v0.2.3；Andy 2026-10-25 13:13：技術替代屬行業情境，A＝替代快、C＝慢，公司讀同字母）
NETS = {}
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    for s_ in ("A", "B", "C"):
        for k_, l_ in (("mpl", f"  其中可插拔（情境 {s_}）"), ("mcp", f"  其中 CPO（情境 {s_}）")):
            if r[0].value == l_:
                NETS[(k_, s_)] = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert len(NETS) == 6 and all(v is not None for k in NETS for v in NETS[k][0]), NETS.keys()
NETR["其中可插拔"] = NETS[("mpl", "A")]; NETR["其中 CPO"] = NETS[("mcp", "A")]   # 情境 A 列（數值＝主表「其中可插拔」「其中 CPO」）
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith("um"):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
assert all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()
INL = None
for r in openpyxl.load_workbook(INL_F, data_only=True)["Units"].iter_rows(min_row=4):
    if r[0].value == "中際旭創可插拔有效份額":
        INL = ([r[2 + j].value for j in range(4)], f"{rel(INL_F)}｜Units!C{r[0].row}:F{r[0].row}")
assert INL and all(isinstance(v, float) for v in INL[0]), INL

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億美元（US$B）；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝SEC 8-K 新聞稿與 10-K；資料中心與通訊的金額拆分公司未揭露，以法說會季增、年增率推導"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
PR = "https://www.sec.gov/Archives/edgar/data/0000820318/000119312526346860/d128030dex991.htm"
F4 = "https://futurumgroup.com/insights/coherent-q4-fy-2026-earnings-1-6t-transceivers-ramp-cpo-revenue-approaches/"
WB4 = "https://www.webull.com/news/15393555909010432"
F1 = "https://futurumgroup.com/insights/coherent-q1-fy-2026-shows-strong-datacenter-comms-momentum"
F2 = "https://futurumgroup.com/insights/coherent-q2-fy-2026-ai-datacenter-demand-lifts-revenue-and-margins"
F3 = "https://futurumgroup.com/insights/coherent-q3-fy-2026-ai-data-center-demand-accelerates-optical-growth/"
TENK = "https://www.sec.gov/Archives/edgar/data/820318/000082031826000020/iivi-20260630.htm"
AB = "https://www.autobound.ai/companies/coherent/10-k"
INV = "https://www.investing.com/news/stock-market-news/coherent-posts-a-blowout-q4-and-aggressive-guidance-yet-shares-take-a-5-haircut-4856014"
MB = "https://www.marketbeat.com/stocks/NYSE/COHR"
BZ = "https://www.benzinga.com/quote/COHR/earnings-forecasts"
TK = "https://www.tikr.com/blog/coherent-stock-fell-nearly-10-in-a-day-as-rising-yields-hit-optics-stocks-heres-where-the-stock-could-go-by-2031"
LC = "https://lightcounting.com/newsletter/en/may-2026-optical-vendor-landscape-376"
CMC = "https://companiesmarketcap.com/coherent/pe-ratio/"
MT = "https://www.macrotrends.net/stocks/charts/COHR/coherent/pe-ratio"
DG = "https://www.digrin.com/stocks/detail/COHR/price"
GF = "https://www.google.com/finance/labs/quote/COHR:NYSE"
FV = "https://finviz.com/news/402637/coherent-corp-announces-timing-of-fy2027-first-quarter-earnings-release"
PRQ1 = "https://www.sec.gov/Archives/edgar/data/0000820318/000119312526447200/d176836dex991.htm"   # v0.3：FY2027 Q1 新聞稿（8-K Ex.99.1，2026-11-04）
IRQ1 = "https://ir.coherent.com/news-releases/news-release-details/coherent-corp-reports-first-quarter-fiscal-2027-results"   # v0.3：同一新聞稿（公司 IR 頁）

sec("A. AI 光模組市場（讀 markets/network 成品；日曆年；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"mpl_{y}", f"AI 可插拔光模組市場 CY20{y}", "US$B", None, NETR["其中可插拔"][0][j], None, "Derived", NETR["其中可插拔"][1],
        "加速器顆數 × 每顆光學內容（scale-out 為主；2029 含 scale-up 光學）− CPO" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"mcp_{y}", f"AI CPO 光學市場 CY20{y}", "US$B", None, NETR["其中 CPO"][0][j], None, "Derived", NETR["其中 CPO"][1], "共同封裝光學；網通模型的 CPO 滲透路徑" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 CY20{y}", "US$B", None, NETR["AI IT 資本支出（加速器 × 每顆 IT capex）"][0][j], None, "Derived", NETR["AI IT 資本支出（加速器 × 每顆 IT capex）"][1], "Recon 用：Coherent 資料中心營收 ÷ AI IT 資本支出" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"inl_{y}", f"中際旭創可插拔有效份額 CY20{y}（份額口徑一致；加總檢查用）", "%", None, INL[0][j], None, "Derived", INL[1], "中際旭創模型為光模組份額權威；本模型 Coherent 份額與它相加不得超過 100%（Units 頁）" if y == 26 else "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))

sec("B. Coherent 份額與單價（資料中心＝光模組＋自製 EML／VCSEL／CW 雷射＋矽光元件；有效份額＝資料中心營收 ÷ 可插拔市場）")
inp("rel_27", "可插拔有效份額 CY2027 ÷ CY2026（相對值）", "x", 0.90, 1.16, 1.30, "Derived", "v0.5：使 FY2027 營收約 112 億美元，對齊公司「全年同口徑年增逾 60%」（2026-11-04 法說；基期扣除已出售事業約 70 億，由第一季同口徑年增 56% 反推）；" + F4 + "：磷化銦雷射內部產能 CY2026 底較前一年倍增、CY2027 底再倍增以上；FY2027 訂單近乎滿載、訂單延伸到 CY2028（公司，Interested-party）",
    LC + "：LightCounting 2025 光模組排名新易盛首次超過 Coherent 升到第二（Interested-party）")
inp("rel_28", "可插拔有效份額 CY2028 ÷ CY2026", "x", 0.85, 1.20, 1.55, "Assumed", "同上；1.6T 放量較三個月前預期提前（公司）", "中際旭創模型同期份額相對值 0.90（新易盛、Coherent 搶 1.6T）")
inp("rel_29", "可插拔有效份額 CY2029 ÷ CY2026", "x", 0.80, 1.20, 1.60, "Assumed", "同上", "—")
inp("cpo_27", *SIL.row9("cposh_cohr_27")[1:])
inp("cpo_28", *SIL.row9("cposh_cohr_28")[1:])
inp("cpo_29", *SIL.row9("cposh_cohr_29")[1:])
CALL1 = "https://www.fool.com/earnings/call-transcripts/2026/11/05/coherent-cohr-q1-2027-earnings-call-transcript/"   # v0.5：FY2027 Q1 法說逐字稿（2026-12-24 讀取）
inp("pxr_27", "單價係數 CY2027（相對網通模型每顆內容；基準 1）", "x", 0.90, 1.0, 1.05, "Assumed", "網通模型每顆光學內容已含世代單價；本係數只在 Sens 動（降價快於模型）", F4 + "：長約含固定價格與最低採購承諾（公司）")
inp("pxr_28", "單價係數 CY2028", "x", 0.80, 1.0, 1.05, "Assumed", "同上（與中際旭創模型相同）", "—")
inp("pxr_29", "單價係數 CY2029", "x", 0.72, 1.0, 1.05, "Assumed", "同上", "—")
inp("hw", "日曆年上半年占全年比重（資料中心；會計年度換算用）", "%", 0.42, 0.46, 0.50, "Assumed", "CY2026 推導：上半年（FY2026 Q3＋Q4）÷ 全年約 41%（高成長年下半年較重）", "CY2027 起成長放緩，比重向 50% 靠近；Sens 動 42%／50%")
inp("q2_dg", "FY2027 Q2（2026-12 季）資料中心季增（使 Q2 營收＝公司指引；通訊、工業依季增假設）", "%", "=(2.55-Q!G7-Q!G8)/Q!F6-1", "=(2.65-Q!G7-Q!G8)/Q!F6-1", "=(2.75-Q!G7-Q!G8)/Q!F6-1", "Derived", PRQ1 + "：Q2 營收指引 25.5–27.5 億美元（中點 26.5 億）；資料中心為殘差（v0.2.4 為 Assumed 12%，區間 5–20%）", "CPO 與 PhotonLink 初期營收自 12 月季開始（公司）；共識 Q2 營收 25.5 億（Interested-party，Seeking Alpha 轉述）")

sec("C. FY2026 Q3／Q4 實績與資料中心、通訊拆分（公司只揭露 Datacenter & Communications 合計）")
inp("q3_rev", "FY2026 Q3（2026-03 季）營收", "US$B", None, 1.8056, None, "Verified", PR + "：1,805.6 百萬美元", F3 + "：18.1 億美元")
inp("q4_rev", "FY2026 Q4（2026-06 季）營收", "US$B", None, 2.0455, None, "Verified", PR + "：2,045.5 百萬美元（年增 34%）", F4 + "：20.5 億美元")
inp("q3_dcc", "FY2026 Q3 資料中心與通訊（DCC）營收", "US$B", None, 1.3616, None, "Verified", PR + "：1,361.6 百萬美元", F3 + "：14 億美元（+37%）")
inp("q4_dcc", "FY2026 Q4 DCC 營收", "US$B", None, 1.615, None, "Verified", PR + "：1,615.0 百萬美元", F4 + "：16.2 億美元（+58.6%，占 79%）")
inp("q4_dcc25", "FY2025 Q4 DCC 營收（年增核對用）", "US$B", None, 1.0183, None, "Verified", PR + "：1,018.3 百萬美元", "—")
inp("q3_ind", "FY2026 Q3 工業營收", "US$B", None, 0.444, None, "Verified", PR + "：444.0 百萬美元", F3 + "：4.44 億美元")
inp("q4_ind", "FY2026 Q4 工業營收", "US$B", None, 0.4305, None, "Verified", PR + "：430.5 百萬美元（年減 15.8%；剔除出售事業約持平）", F4 + "：同值")
inp("q4_dg", "FY2026 Q4 資料中心季增", "%", None, 0.24, None, "Interested-party", F4 + "：資料中心季增 24%、年增 66%（法說會，公司）", WB4 + "：同值（逐字稿轉述）")
inp("q4_cg", "FY2026 Q4 通訊季增", "%", None, 0.11, None, "Interested-party", F4 + "：通訊（DCI、ZR／ZR+、泵浦雷射）季增 11%、年增 56%（公司）", WB4 + "：同值")
inp("q4_dy", "FY2026 Q4 資料中心年增（核對用）", "%", None, 0.66, None, "Interested-party", F4, WB4)
inp("q4_cy", "FY2026 Q4 通訊年增（核對用）", "%", None, 0.56, None, "Interested-party", F4, WB4)
inp("h1r26", "FY2026 上半年資料中心 ÷ 下半年資料中心", "x", 0.72, 0.79, 0.86, "Assumed", "Futurum FY2026 Q1（網址見 Sources）：FY2026 Q1 資料中心年增 23%；Q2 指引約季增 10%（公司）", "FY2027 Q1 資料中心年增逾 80%（公司指引）回推 Q1 約 0.67、Q2 約 0.74，對下半年 1.79 約 0.79（推導；資料中心金額公司未揭露：未找到）")

sec("D. FY2027 Q1 實績與 Q2 指引（＝CY2026 下半年；v0.3 由指引／假設改為 2026-11-04 實績與新指引）")
inp("q1_rev", "FY2027 Q1（2026-09 季）營收（實績）", "US$B", None, 2.3703, None, "Verified", PRQ1 + "：2,370.3 百萬美元（年增 49.9%、預估同口徑年增 56%；公司）", "原指引 22–24 億美元、中點 23.0（" + PR + "）")
inp("q1_gm", "FY2027 Q1 non-GAAP 毛利率（實績）", "%", None, "=961.9/2370.3", None, "Verified", PRQ1 + "：non-GAAP 毛利 961.9 百萬美元、40.6%（GAAP 39.1%）", "原指引 39.5%–41.5%；Q2 指引 40%–42%")
inp("q1_opx", "FY2027 Q1 non-GAAP 營業費用（實績；研發＋銷管）", "US$B", None, "=(226.7+184.9)/1000", None, "Verified", PRQ1 + "：non-GAAP 研發 226.7＋銷管 184.9 百萬美元（營業利益 550.3、23.2%）", "原指引 4.0–4.2 億；Q2 指引 4.3–4.5 億")
inp("q1_eps", "FY2027 Q1 non-GAAP 稀釋 EPS（實績）", "US$", None, 2.09, None, "Verified", PRQ1 + "：2.09 美元（non-GAAP 歸屬淨利 422.0 百萬；GAAP 1.90）", "原指引 1.85–2.05；共識 1.93（" + BZ + "）")
# 外部稽核優化 W2-4（2026-11-20）：Q 頁 FY2027 Q1 實績欄的利息、所得稅、歸屬淨利改填公司新聞稿實績（原為預測式 int_f/4、tx、nci/4）
inp("q1_int", "FY2027 Q1 non-GAAP 利息與其他淨支出（實績）", "US$B", None, "=(46.3-27.2+13.9)/1000", None, "Derived", PRQ1 + "：Table 2 利息費用 46.3、其他費用（收益）淨額 −27.2 百萬美元；Table 6 排除匯兌利益 13.9 百萬美元；三項相加＝33.0",
    "交叉核對：non-GAAP 營業利益 550.3 − 33.0＝稅前 517.3；× 19%＝98.3（與公司 non-GAAP 所得稅相同）。全年假設 int_f＝本列 × 4（W3，2026-11-23）")
inp("q1_tax", "FY2027 Q1 non-GAAP 所得稅（實績）", "US$B", None, 0.0983, None, "Verified", PRQ1 + "：Table 6 non-GAAP 所得稅 98.3 百萬美元（公司採常態化稅率 19%）", "—")
inp("q1_ni", "FY2027 Q1 non-GAAP 歸屬 Coherent 淨利（實績）", "US$B", None, 0.4220, None, "Verified", PRQ1 + "：Table 6 non-GAAP 歸屬 Coherent 淨利 422.0 百萬美元；÷ 稀釋股數 202.0 百萬股＝2.09", "GAAP 歸屬淨利 384.7 百萬美元；少數股權淨損 3.1 百萬美元")
inp("q_cg", "通訊季增（FY2027 Q1、Q2）", "%", 0.0, 0.05, 0.10, "Assumed", "FY2026 Q4 通訊季增 11%（公司）", "v0.3：Q1 DCC 為實績，但資料中心與通訊拆分公司未揭露、法說會數字未找到，Q1 通訊仍依本假設，資料中心＝DCC − 通訊")
inp("q_ig", "工業季增（FY2027 Q2）", "%", -0.03, 0.0, 0.03, "Assumed", F4 + "：工業剔除出售事業約持平；半導體與顯示器設備季增（公司）", "v0.3：Q1 改實績（季減 2.8%），本列只用於 Q2")

sec("E. 通訊與工業（年增；FY2028 起）——已出售事業排除")
inp("g_com_27", "通訊營收年增 FY2027", "%", 0.31, 0.364, 0.45, "Derived", "v0.5：本模型 Q 頁第一、二季通訊營收，再以同一季增 5% 延伸兩季 ÷ FY2026；前版 20% 等於下半年比上半年少 15%，與自己的 Q 頁矛盾；" + F4 + "：通訊 FY2026 Q4 年增 56%（DCI、scale-across、ZR／ZR+）", "OCS 光路交換潛在市場逾 40 億美元（約 2030，公司說法）")
inp("g_com_28", "通訊營收年增 FY2028", "%", 0.0, 0.12, 0.20, "Assumed", "同上", "—")
inp("g_com_29", "通訊營收年增 FY2029", "%", -0.05, 0.08, 0.15, "Assumed", "同上", "—")
inp("ind_run", "工業營收基期（FY2026 Q4 × 4；已排除出售事業）", "US$B", None, "=q4_ind*4", None, "Derived", F2 + "：慕尼黑工具事業 2026-01 出售（每季約 2,500 萬美元）；A&D 於 FY2026 出售（約 4 億美元，10-K）", AB + "：A&D 出售約 4 億美元（10-K 摘要）")
inp("g_ind_27", "工業營收 FY2027 ÷ 基期 − 1", "%", -0.05, 0.02, 0.08, "Assumed", "半導體設備回升；Thermadite（XPU 散熱材料）CY2027 下半年起量（公司）", "工業含雷射、工程材料與 SiC 基板（10-K）；SiC 單獨營收：未找到")
inp("g_ind_28", "工業營收年增 FY2028", "%", -0.05, 0.05, 0.10, "Assumed", "同上", "SiC 子公司 25% 由 DENSO、三菱電機持有（2023 年投資 10 億美元）")
inp("g_ind_29", "工業營收年增 FY2029", "%", -0.05, 0.05, 0.10, "Assumed", "同上", "—")

sec("F. 毛利率、費用、稅率、股數（non-GAAP）")
inp("gm_27", "non-GAAP 毛利率 FY2027", "%", 0.385, 0.410, 0.425, "Assumed", PR + "：FY2026 39.4%、Q4 40.2%；Q1 指引 39.5%–41.5%", INV + "：Barclays 指出低毛利光模組占比上升壓毛利（Interested-party）")
inp("gm_28", "non-GAAP 毛利率 FY2028", "%", 0.375, 0.425, 0.440, "Assumed", CALL1 + "：公司說 2028 年底前會有第一個毛利率高於 45% 的季度，基準不全採；" + F4 + "：長期目標 42% 以上；六吋磷化銦產出 4 倍、成本約一半（公司）", F2 + "：1.6T 毛利率高於 800G（公司）")
inp("gm_29", "non-GAAP 毛利率 FY2029", "%", 0.365, 0.440, 0.450, "Assumed", "同上", "—")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.40, "=Q!B24", 0.90, "Derived", "FY2026 non-GAAP 營業費用年增 ÷ 營收年增（Q 頁）", WB4 + "：目標營業費用率 18%；FY2026 19.0%、Q4 18.4%（公司）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.02, "Assumed", "無", "Sens 用 +2 個百分點")
# 外部稽核優化 W3（2026-11-23；Andy 已同意調整）：int_f 基準 0.08（Assumed，區間 0.04–0.12）改為 FY2027 Q1 實績 × 4（Derived）。
#   原因：Q1 實績 0.0330／季、年化 0.132，高於原區間高值 0.12；FY2026 全年實績 0.1181 也高於原基準 0.08——原基準沒有實績支持。
#   依「高不確定性預估工作原則」（docs/plan/高不確定性預估工作原則.md）：證據只到 Q1 一季，基準取 Q1 × 4；repo 內沒有還款計畫、利率變動或公司的利息指引（沒找到），
#   所以 FY2028 以後沿用同值、不自創下降路徑。低＝FY2026 全年實績（借款 32.2 億美元時的水準，等同把 Q1 新增的其他信用額度借款還掉）；
#   高＝Q1 期末借款 40.0 億 × kd（Q1 利息費用年化 ÷ 平均借款）− Q1 其他淨收益（排除匯兌）× 4（借款維持期末水準一整年）。
inp("int_f", "non-GAAP 利息與其他淨支出（FY2027 起，每年）", "US$B", "=a26_int_in", "=q1_int*4", "=4.0006*46.33*4/((3222.2+4000.6)/2)-(27.2-13.9)*4/1000", "Derived",
    PRQ1 + "：FY2027 Q1 實績 0.0330／季（利息費用 46.3、其他淨額 −27.2、排除匯兌利益 13.9 百萬美元；In 頁 q1_int）× 4＝0.132。低＝FY2026 全年實績 1.181 億美元（" + PR + "）；高＝Q1 期末借款 4,000.6 百萬 × 利息費用年化 ÷ 平均借款（約 5.1%）− 其他淨收益 13.3 百萬 × 4＝約 0.152（Coherent 10-Q，季度結束 2026-09-30；與 In 頁 kd、debt_v 同一來源）",
    "證據只有一季：FY2026 年底借款 3,222.2 百萬、Q1 海外子公司其他信用額度新增借款 773 百萬後為 4,000.6 百萬（循環額度無餘額）；還款計畫、利率走勢、公司對利息的指引：沒找到，故 FY2028 以後沿用同值並給區間（不設下降路徑）。Q2 指引中點（營收 26.5 億、毛利率 41%、費用 4.4 億、稅率 19%、EPS 2.38）反推的利息與其他約 0.05／季，不低於 Q1，但指引區間寬、鑑別力低，只作方向對照。下次重判：FY2027 Q2 財報（借款餘額與利息費用）。原基準 0.08（Assumed，0.04–0.12）")
inp("tx", "non-GAAP 稅率", "%", 0.18, 0.19, 0.20, "Interested-party", PR + "：FY2027 Q1 指引 18%–20%；FY2026 19%（公司）", PRQ1 + "：Q1 實績 19%（non-GAAP 稅 98.3 百萬）；Q2 指引 18%–20%")
inp("nci", "少數股權調整（加回；每年）", "US$B", None, "=Q!C15", None, "Derived", "FY2026 non-GAAP 歸屬淨利 − 稅後稅前利益（Q 頁）；SiC 子公司少數股權分攤虧損", "—")
inp("sh_q4", "FY2026 Q4 non-GAAP 稀釋股數", "十億股", None, 0.2022, None, "Verified", PR + "：202.2 百萬股", TENK + "：普通股 195,832,246 股（2026-08-10）")
inp("sh_g", "股數年變動", "%", 0.0, 0.01, 0.03, "Assumed", "10-K 摘要（autobound，網址見 Sources）：NVIDIA 投資 20 億美元；FY2026 發行新股 19.99 億美元（8-K）", "股票薪酬稀釋；回購：未找到")
inp("mf", "AI 市場係數（Sens 用；CY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 CY2027 可插拔光模組 +84%", "±20%")

sec("G. FY2025、FY2026 實績（non-GAAP；US$B）")
for k, lab, v25, v26, n in (
        ("rev", "營收", 5.8101, 7.1182, "5,810.1／7,118.2 百萬美元"),
        ("dcc", "資料中心與通訊（DCC）營收", 3.7552, 5.2746, "3,755.2／5,274.6（FY2026 起新分部，FY2025 重編）"),
        ("ind", "工業營收（含已出售事業）", 2.0549, 1.8436, "2,054.9／1,843.6"),
        ("gp", "non-GAAP 毛利", 2.2023, 2.8065, "2,202.3／2,806.5"),
        ("opx", "non-GAAP 營業費用（研發＋銷管）", "=0.5543+0.611", "=0.6933+0.6563", "研發 554.3＋銷管 611.0／研發 693.3＋銷管 656.3"),
        ("int", "non-GAAP 利息與其他淨支出", 0.1673, 0.1181, "167.3／118.1"),
        ("tax", "non-GAAP 所得稅", 0.184, 0.2544, "184.0／254.4"),
        ("ni", "non-GAAP 歸屬 Coherent 淨利", 0.6926, 1.0966, "692.6／1,096.6"),
        ("eps", "non-GAAP 稀釋 EPS", 3.53, 5.61, "3.53／5.61 美元"),
        ("sh", "non-GAAP 稀釋股數", 0.1592, 0.1954, "159.2／195.4 百萬股")):
    inp(f"a25_{k}_in", f"FY2025 {lab}", "US$" if k == "eps" else ("十億股" if k == "sh" else "US$B"), None, v25, None, "Verified", PR + "：" + n.split("／")[0], "FY2025 EPS 已扣優先股股利（Q 頁推導）" if k == "eps" else "—")
    inp(f"a26_{k}_in", f"FY2026 {lab}", "US$" if k == "eps" else ("十億股" if k == "sh" else "US$B"), None, v26, None, "Verified", PR + "：" + n.split("／")[-1], WB4 + "：同值（法說會轉述）" if k in ("rev", "eps", "dcc") else "—")

sec("H. 共識、市場資料（只作 Recon 對帳，不作校準）")
inp("cons_rev27", "共識 FY2027 營收", "US$B", None, 11.21, None, "Interested-party", "stockanalysis（2026-11-17 更新，22 家，第一季財報後）：112.1 億美元；前版 106.3 億（9 月底）", "06-30 時為 95.7")
inp("cons_rev28", "共識 FY2028 營收", "US$B", None, 14.76, None, "Interested-party", TK + "：147.6 億美元（2026-09-30）", "06-30 時為 129.2")
inp("cons_eps27", "共識 FY2027 EPS", "US$", None, 10.37, None, "Interested-party", "stockanalysis（2026-11-17 更新，22 家，第一季財報後）：10.37；前版 8.67（10 月，財報前）", BZ + "：四季加總 1.93＋2.16＋2.26＋2.50＝8.85")
inp("cons_eps27b", "共識 FY2027 EPS（四季加總）", "US$", None, "=1.93+2.16+2.26+2.5", None, "Interested-party", BZ + "：各季共識（2026-10-23）", "—")
inp("cons_eps28", "共識 FY2028 EPS", "US$", None, 15.78, None, "Interested-party", "stockanalysis（2026-11-17，第一季財報後，經全部個股共用同業表轉錄）：15.78；前版 13.07（10 月，財報前）", "—")
inp("cons_q1eps", "共識 FY2027 Q1 EPS", "US$", None, 1.93, None, "Interested-party", BZ, "—")
inp("lc_eo25", "新易盛 2025 光模組營收（LightCounting；Coherent 低於此值）", "US$B", None, 3.5, None, "Interested-party", "LightCounting（網址見 Sources）：新易盛 35 億美元，2025 年首次超過 Coherent", "Coherent 光模組營收金額：未找到")

sec("I. 價格與估值")
inp("px", "股價（2026-11-20 收盤）", "US$", None, 187.22, None, "Interested-party", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（COHR；`closes_20261109_20261120.csv`；本公司、同業統一同日）", "v0.4.6 為 2026-11-13 收盤 218.15；v0.4.5 為 2026-11-05 收盤 169.76；原 v0.4.3：195.09（2026-11-04 收盤）；v0.4.2：209.17（2026-10-23）")
inp("px_hi", "52 週高點", "US$", None, 440.0, None, "Interested-party", MB + "：52 週區間 123.75–440.00", GF + "：52 週高點 440.00")
for s, w in zip(SC, (0.3, 0.5, 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")

sec("K. 目標價（DCF＋Comparable）與收斂法參數（v0.2 新增；黃底，Assumed，Andy 可改）")
inp("tp_g", "收斂法情境 B 的 FY2032 營收年增（v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 收斂路徑（fade_g）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（工作單 2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "收斂法：情境 A 於 FY2032 的營收年增（＝tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法；FY2030 起由 FY2029 年增線性收斂", "FY2030 起為收斂法，非驅動因子推導")
inp("fade_gB", "收斂法：情境 B 於 FY2032 的營收年增（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "收斂法：情境 C 於 FY2032 的營收年增（＝tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "收斂法：情境 A 的中段淨利率（＝情境 A FY2029 淨利率）", "%", None, None, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "收斂法：情境 B 的中段淨利率（＝FY2029 與十年平均的中點；十年平均以 FY2029 × 0.8 代替）", "%", None, None, None, "Assumed", "十年平均淨利率（2016–2025，與本模型同口徑）：未找到，依工作單以 FY2029 × 0.8 代替；本列＝（FY2029＋FY2029 × 0.8）÷ 2", "Andy 可改")
inp("fade_mC", "收斂法：情境 C 的中段淨利率（＝十年平均；以情境 C FY2029 × 0.8 代替）", "%", None, None, None, "Assumed", "十年平均淨利率：未找到，依工作單以情境 C FY2029 淨利率 × 0.8 代替", "Andy 可改")
inp("cons_tp", "市場共識目標價（賣方平均）", 'US$', None, 371.92, None, "Interested-party", 'stockanalysis 統計頁：25 位分析師平均 394.79（2026-10-24 更新）', '多數目標價訂於 10 月股價下跌前；第二來源：未找到')
inp("cons_feps", '共識 12 個月後前瞻 EPS（≈ FY2028；FY2029 共識未找到）', 'US$', None, '=cons_eps28', None, "Derived", 'FY2028 共識 15.78（In 頁 cons_eps28）；本模型前瞻 EPS 含約一半的 FY2029，口徑略前', "共識只放 Recon 與本列，不作校準")
# v0.4：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）。評價日沿用 v0.2 的 2026 年底；股價、rf 為 2026-10-23；資產負債為 10-Q 2026-09-30
Q10 = "Coherent 10-Q（季度結束 2026-09-30；SEC XBRL companyfacts CIK0000820318，2026-11-05 讀取；網址見 Sources）"
K10 = "Coherent 10-K FY2024–FY2026（會計年度 6 月底結束；SEC XBRL companyfacts，同上）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日；FY2027 只計 2027-01～06 半年）", amt="US$B", shu="十億股",
        rf=(0.0500, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；與 NVIDIA v0.3 同一來源）",
            "FRED DGS10（同一序列，https://fred.stlouisfed.org/series/DGS10）；與 v0.4.2 股價同日（2026-10-23）", "無風險利率（美國 10 年期公債殖利率，2026-10-23）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：US 網通／光通訊 同業 7 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 ^GSPC 迴歸，Hamada 去槓桿、現金修正）；Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E）；Andy 2026-11-05 21:21）",
                    "低／高＝β_u ∓ beta_du（0.3），各自同式重新加槓桿（Analogy；工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；個股迴歸 β 未取得"),
        kd=("=46.33*4/((3222.2+4000.6)/2)", "Derived", Q10 + "：FY2027 Q1 利息費用 46.33 百萬美元 × 4 ÷ 平均借款（3,222.2 與 4,000.6 的平均），約 5.1%", "借款以定期貸款、優先票據與海外子公司其他信用額度為主（循環額度 2026-09-30 無餘額）"),
        tax_w=("=tx", "Interested-party", "＝In 頁 tx（non-GAAP 稅率，公司指引 18%–20%）", "GAAP 稅前近三年有虧損年度（FY2024 −147.6），有效稅率不具代表性；NOPAT 亦用 tx"),
        debt=("=4.0334", "Verified", Q10 + " 債務附註：本金合計 4,033.4（Term A 1,140.6＋Term B 1,080.0＋其他信用額度 802.8＋當地額度 6.7＋德國廠房貸款 13.2＋5.00% 優先票據 990.0；US$M）；帳面 4,000.6（扣發行成本與折價 32.8）", "v0.4.8 用帳面 4.0006；FY2026 年底帳面 3,222.2；Q1 海外子公司其他信用額度新增借款 773（循環額度無餘額）"),
        lease=("=0.0142", "Verified", Q10 + "：融資租賃 14.2（FY2026 年底；US$M）", "營業租賃 68.3＋278.1 不列：租金已在營業利益裡扣掉，再列負債會扣兩次（2026-12-25 更正，影響約 +0.9 美元）"),
        cash=("=1.5529+0.2", "Verified", Q10 + "：現金及約當現金 1,552.9＋短期投資 200.0（US$M）", "受限現金（流動 44.6、非流動 538.8）不計入"),
        inv=(0.0, "Verified", Q10 + "：無重大權益法或權益證券投資科目", "—"),
        mi=("=0.3317", "Verified", Q10 + "：非控制權益帳面 331.7（US$M；SiC 子公司，DENSO、三菱電機持股）", "帳面值；SiC 事業的市值口徑：未找到"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=Q10,
                  div=(0, "Verified", Q10 + "：不配發普通股股利；無已宣告買回金額", "—")),
        dps=(0, "Verified", Q10 + "：普通股股利支付 0；Series B 優先股已於 FY2026 前轉換或贖回（PL 優先股股利 FY2026 起為 0）", "—"),
        sh=("=sh_q1", "Verified", "FY2027 Q1 non-GAAP 稀釋股數 202.0 百萬股（In 頁 sh_q1；8-K）", "回購由 FCFF 支應，評價用最近一季稀釋股數"),
        fc_da=(None, "=(271.6/4707.7+250.8/5810.1+241.6/7118.2)/3", None, "Derived",
               K10 + "：折舊（不含無形資產攤銷）÷ 營收，FY2024 271.6 ÷ 4,707.7＝5.77%、FY2025 250.8 ÷ 5,810.1＝4.32%、FY2026 241.6 ÷ 7,118.2＝3.39%，平均",
               "本模型 EBIT 為 non-GAAP（已排除收購無形資產攤銷 FY2024–FY2026 288.0／303.0／280.0），故只加回折舊，避免重複"),
        fc_da_ss=(0.06, "Assumed", "v0.5：資本支出大增後折舊會跟著上升；FY2028 起由近期 4.5% 升到 6.0%", "FY2024 5.77% 為近三年最高"),
        fc_cx=("=(775.5-269)/2370.3", "=775.5*4/11200", "=775.5/2370.3", "Derived",
               Q10 + "：FY2027 Q1 購置不動產廠房設備 775.5 百萬美元（XBRL），× 4 ÷ FY2027 營收約 11,200＝27.7%；高＝第一季 32.7%；低＝第一季扣掉客戶預付款（合約負債季增 269）後 21.4%",
               "v0.4.9 以前用 FY2024–FY2026 三年平均 10.1%，只有實際的三分之一；公司說第二季資本支出還會增加，也說幾乎每份長約都有客戶預付款可支應擴產"),
        fc_cx_ss=("=(346.8/4707.7+440.8/5810.1)/2", "Assumed", "長期穩態：擴產前（FY2024–FY2025）平均 7.48%（FY2028 起線性收斂，FY2032 達到）", "≥ 折舊 ×（1＋g）（DCF 頁一致性檢查）"),
        fc_wc=(0.20, "=((848.5+1286.4+398.2-631.5-212.5-294.7-90.7-62.1-13)/4707.7+(964.1+1437.6+551.6-847-258.6-335.6-123.8-63-9)/5810.1+(1343.3+2581+900.1-1905.4-358-348-173.2-48-15)/7118.2)/3", 0.30, "Derived",
               K10 + "：營運資金＝應收＋存貨＋預付及其他流動資產 − 應付 − 應付薪酬 − 其他應計 − 應付所得稅 − 合約負債（流動＋非流動）；÷ 營收 FY2024 26.1%、FY2025 22.7%、FY2026 27.8%，平均",
               "Sens 低／高 20%／30%（Assumed）"),
        )):
    rows.append(_row)
inp("fc_sbc", "股票薪酬 ÷ 營收（non-GAAP 營業利益扣除，SBC 視為費用）", "%", None, "=(126/4707.7+160.2/5810.1+186.5/7118.2)/3", None, "Derived",
    K10 + "：股票薪酬 FY2024 126.0 ÷ 4,707.7＝2.68%、FY2025 160.2 ÷ 5,810.1＝2.76%、FY2026 186.5 ÷ 7,118.2＝2.62%，平均",
    "個股DCF標準規格第 1 節：股票薪酬不加回。本模型 PL 為 non-GAAP（排除股票薪酬），故 DCF 的 EBIT＝non-GAAP 營業利益 − fc_sbc × 營收")
inp("beta_u", "產業無槓桿 β（自算 US 網通／光通訊，Blume 調整後；採用值）", "x", None, "=0.67*beta_u_med+0.33", None, "Derived",
    "自算產業 β：US 網通／光通訊 同業 7 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 ^GSPC 迴歸，Hamada 去槓桿、現金修正）；＝0.67 × 中位數 beta_u_med ＋ 0.33", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；用現金修正值：淨現金另計，β 只對營業資產")
inp("beta_u_med", "產業無槓桿 β 中位數（自算 US 網通／光通訊，Blume 調整前；β 低／高案例用）", "x", None, 1.67, None, "Derived",
    "自算產業 β：US 網通／光通訊 同業 7 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 ^GSPC 迴歸，Hamada 去槓桿、現金修正）", "β_u＝0.67 × 本值＋0.33；β 低／高案例改用 β_u ∓ beta_du（第二輪修正起）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代原規則（Blume 前中位數 × 0.8 再 Blume／中位數未調整）")
sec("L. PhotonLink（CPO）與五年長約營收（v0.5 新增；放在最後一節，避免移動每週換價的儲存格）")
inp("ph_27", "PhotonLink（CPO）營收 CY2027（三情境各讀一欄：保守＝低、樂觀＝高）", "US$B", 0.4, 0.6, 0.8, "Derived", CALL1 + "：公司說 PhotonLink 2027 年 3 月季逾 1 億、2027 年底前單季逾 2.5 億美元；四季約 1.0＋1.5＋2.0＋2.5 億＝7 億，基準打約八五折", "CPO 營收取「市場 × 份額」與本列較大者，不重複計")
inp("ph_28", "PhotonLink（CPO）與五年長約營收 CY2028", "US$B", 1.2, 2.0, 3.0, "Assumed", "同上：新簽五年 200 億美元長約全部是 PhotonLink，2028 年初開始放量，平均每年 40 億。基準＝2027 年底水準（每季 2.5 億）10 億＋長約年平均的四分之一 10 億；低只認五分之一以下的長約，高認一半", "長約逐年金額：公司沒說")
inp("ph_29", "PhotonLink（CPO）與五年長約營收 CY2029", "US$B", 1.5, 3.0, 5.0, "Assumed", "同上：基準＝10 億＋長約年平均的一半 20 億；高＝10 億＋長約年平均全數 40 億", "—")
inp("ph_k", "PhotonLink 與長約營收的倍數（Sens 用；三情境同乘）", "x", 0.0, 1.0, 1.5, "Assumed", "0＝回到「CPO 市場 × 份額」（v0.4.9 的做法）", "—")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v)", "與 WACC 權重同一口徑")

r = 4
# CO_OVERRIDE（敏感度整本重算用，cohr/sens_cohr.py；「鍵=@lo;鍵=@hi;…」，@lo／@hi＝In 頁低／高欄；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("CO_OVERRIDE", "").split(";") if "=" in kv)
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        base = {"@lo": lo, "@hi": hi}[OVR[key]]
        assert base is not None, (key, OVR[key])
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    r += 1
INROW = {}
rr = 4
for srow in rows:
    if srow[0] != "sec": INROW[srow[0]] = rr
    rr += 1
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績、FY2026 季度拆分與 FY2027 上半年 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與季度拆分（十億美元；EPS 為美元；股數為十億股；non-GAAP）。藍字＝輸入（In 頁）；黑字＝公式。FY(t)＝t−1 年 7 月～t 年 6 月"
Q["A2"] = "資料中心與通訊的金額公司未揭露：FY2026 Q4 資料中心＝由 Q3、Q4 的 DCC 合計與兩者季增率聯立解出；Q3＝Q4 ÷（1＋季增）。v0.3（2026-11-04）：FY2027 Q1 營收、DCC、工業、毛利、營業費用、股數為實績（8-K），資料中心＝DCC 實績 − 通訊（通訊仍依季增假設，拆分未揭露）；Q2 營收＝公司指引中點 26.5 億，資料中心為殘差"
hdr(Q, 3, ["項目", "FY2025A", "FY2026A", "FY2026 Q3", "FY2026 Q4", "FY2027 Q1（實績）", "FY2027 Q2（指引）", "標記", "說明"])
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", note=""):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, note)
qrow(4, "營收", {"B": "=a25_rev_in", "C": "=a26_rev_in", "D": "=q3_rev", "E": "=q4_rev", "F": "=q1_rev", "G": "=G5+G8"}, tag="Verified／Interested-party（指引）")
qrow(5, "資料中心與通訊（DCC）", {"B": "=a25_dcc_in", "C": "=a26_dcc_in", "D": "=q3_dcc", "E": "=q4_dcc", "F": "=F6+F7", "G": "=G6+G7"}, tag="Verified")
qrow(6, "  資料中心（AI 光模組、雷射與光元件、OCS）", {"B": "=B5*C6/C5", "C": "=(D6+E6)*(1+h1r26)", "D": "=E6/(1+q4_dg)", "E": "=(D5-E5/(1+q4_cg))/(1/(1+q4_dg)-1/(1+q4_cg))", "F": "=q1_dcc-F7", "G": "=F6*(1+q2_dg)"},
     tag="Derived／Assumed", note="Q4：聯立 Q3 DCC＝Q4 資料中心 ÷（1＋24%）＋Q4 通訊 ÷（1＋11%）；FY2026 全年＝下半年 ×（1＋上半年 ÷ 下半年比）；FY2025 假設與 FY2026 相同結構")
qrow(7, "  通訊（電信、DCI、ZR、泵浦雷射）", {"B": "=B5-B6", "C": "=C5-C6", "D": "=D5-D6", "E": "=E5-E6", "F": "=E7*(1+q_cg)", "G": "=F7*(1+q_cg)"}, tag="Derived")
qrow(8, "工業（雷射、工程材料、SiC）", {"B": "=a25_ind_in", "C": "=a26_ind_in", "D": "=q3_ind", "E": "=q4_ind", "F": "=q1_ind", "G": "=F8*(1+q_ig)"}, tag="Verified／Assumed", note="FY2025、FY2026 含已出售的 A&D 與慕尼黑工具事業；Q4 起不含")
qrow(9, "non-GAAP 毛利", {"B": "=a25_gp_in", "C": "=a26_gp_in", "F": "=F4*q1_gm"}, tag="Verified")
qrow(10, "non-GAAP 毛利率", {c: f"={c}9/{c}4" for c in "BCF"}, fmt="0.0%", tag="Derived")
qrow(11, "non-GAAP 營業費用", {"B": "=a25_opx_in", "C": "=a26_opx_in", "F": "=q1_opx"}, tag="Verified")
qrow(12, "non-GAAP 營業利益", {c: f"={c}9-{c}11" for c in "BCF"}, tag="Derived", note="FY2026 公司揭露 1,456.9 百萬美元")
qrow(13, "non-GAAP 利息與其他淨支出", {"B": "=a25_int_in", "C": "=a26_int_in", "F": "=q1_int"}, tag="Verified／Derived", note="FY2027 Q1＝公司新聞稿利息費用＋其他淨額（排除匯兌利益）；見 In 頁 q1_int（W2-4：原為預測式 int_f÷4＝0.020）")
qrow(14, "non-GAAP 稅率", {"B": "=a25_tax_in/(B12-B13)", "C": "=a26_tax_in/(C12-C13)", "F": "=q1_tax/(F12-F13)"}, fmt="0.0%", tag="Derived")
qrow(15, "少數股權調整（歸屬淨利 −（營業利益 − 利息）×（1 − 稅率））", {"B": "=a25_ni_in-(B12-B13)*(1-B14)", "C": "=a26_ni_in-(C12-C13)*(1-C14)", "F": "=q1_ni-(F12-F13)*(1-F14)"}, tag="Derived")
qrow(16, "non-GAAP 歸屬 Coherent 淨利", {"B": "=a25_ni_in", "C": "=a26_ni_in", "F": "=q1_ni"}, tag="Verified")
qrow(17, "優先股股利（EPS 計算扣除）", {"B": "=a25_ni_in-a25_eps_in*a25_sh_in", "C": "=0", "F": "=0"}, tag="Derived", note="FY2025 由淨利 − EPS × 股數推得；FY2026 起優先股已轉換，無扣除")
qrow(18, "non-GAAP 稀釋股數", {"B": "=a25_sh_in", "C": "=a26_sh_in", "E": "=sh_q4", "F": "=sh_q1"}, fmt="0.0000", tag="Verified")
qrow(19, "non-GAAP 稀釋 EPS", {c: f"=({c}16-{c}17)/{c}18" for c in "BCF"}, fmt="0.00", tag="Derived", note="FY2027 Q1 實績 2.09；利息、所得稅、歸屬淨利取公司新聞稿（W2-4，2026-11-20；先前這三項用預測式，算出 2.14）")
Q.cell(21, 1, "推導量").font = BOLD
Q.cell(22, 1, "FY2026 營收年增"); Q["B22"] = "=C4/B4-1"
Q.cell(23, 1, "FY2026 營業費用年增"); Q["B23"] = "=C11/B11-1"
Q.cell(24, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；In 頁 phi 的依據）"); Q["B24"] = "=B23/B22"
Q.cell(25, 1, "CY2026 資料中心（FY2026 Q3＋Q4＋FY2027 Q1＋Q2；份額校準基礎）"); Q["B25"] = "=D6+E6+F6+G6"
Q.cell(26, 1, "CY2026 下半年資料中心（＝FY2027 上半年）"); Q["B26"] = "=F6+G6"
Q.cell(27, 1, "CY2026 上半年資料中心 ÷ 全年（hw 的依據）"); Q["B27"] = "=(D6+E6)/B25"
Q.cell(28, 1, "核對：FY2025 Q4 DCC 由年增率回推 ÷ 實績 − 1"); Q["B28"] = "=(E6/(1+q4_dy)+E7/(1+q4_cy))/q4_dcc25-1"
Q.cell(29, 1, "FY2027 Q1 EPS（實績各列相除）÷ 公司公告 EPS − 1（公告值取到分，差在捨入）"); Q["B29"] = "=F19/q1_eps-1"
Q.cell(30, 1, "FY2026 資料中心 ÷ DCC"); Q["B30"] = "=C6/C5"
for rr_, f in ((22, "0.0%"), (23, "0.0%"), (24, "0.00"), (25, "#,##0.000"), (26, "#,##0.000"), (27, "0.0%"), (28, "0.0%"), (29, "0.0%"), (30, "0.0%")): Q[f"B{rr_}"].number_format = f
for nm, rr_ in (("rev", 4), ("dc", 6), ("com", 7), ("ind", 8), ("gp", 9), ("opx", 11), ("int", 13), ("ni", 16), ("pref", 17), ("sh", 18), ("eps", 19)):
    defname(f"a25_{nm}", f"Q!$B${rr_}"); defname(f"a26_{nm}", f"Q!$C${rr_}")
defname("dc_cy26", "Q!$B$25"); defname("h1_27", "Q!$B$26")
Q.column_dimensions["A"].width = 60
for c in "BCDEFG": Q.column_dimensions[c].width = 15
Q.column_dimensions["H"].width = 26; Q.column_dimensions["I"].width = 90
Q.freeze_panes = "B4"

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G"}
BU = (2026, 2027, 2028, 2029)
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
mk = lambda b, y, s: f"{b}_{y % 100}" if s == "A" else f"{b}{s}_{y % 100}"   # 網通 CPO 三情境：情境 A 讀 A 節，B、C 讀同字母列
DEFP = dict(scn="A", rel="rel", cpo="cpo", pxr="pxr", gm="gm", mf="1", hw="hw", gc="g_com", opxa="0", wta=None)
for _k, _p in (("mf", "mf"), ("opx_adj", "opxa")):   # 主引擎的 mf、opxa 預設為常數（只在 Sens 案例動）：敏感度快照時改讀 In 頁低／高欄（正式建置不進此分支）
    if _k in OVR: DEFP[_p] = _k + OVR[_k].replace("@", "_")
WTA_ALT = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}   # v0.4.5：三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的日曆年 AI 光學市場 CY2027 起 × wta（＝另一側讀數比值；情境 A 不縮放）
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]; hw = P["hw"]
    _wx = lambda y: (f"*{P['wta'][y]}" if P["wta"] and y in P["wta"] else "")   # Wattonomics 錨定（Sens 案例；鍵＝日曆年；預設 None＝不乘）
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025A", "FY2026A（錨點）", "FY2027", "FY2028", "FY2029", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.00", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 8, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    c_ = lambda y: FC[y]
    F = BU[1:]
    sec_("A. 日曆年 AI 光學（本節 D–G 欄＝CY2026–CY2029；D 欄＝CY2026 校準年）")
    row("mpl", "AI 可插拔光模組市場 × 情境顆數係數（日曆年）", "US$B", {c_(y): f"={mk('mpl', y, s)}*{umx(y, s)}" + ("" if y == 2026 else f"*{P['mf']}") + _wx(y) for y in BU}, note="本節欄位為日曆年")
    row("mcp", "AI CPO 光學市場 × 情境顆數係數（日曆年）", "US$B", {c_(y): f"={mk('mcp', y, s)}*{umx(y, s)}" + _wx(y) for y in BU})
    row("sh0", "Coherent 可插拔有效份額（CY2026 校準）＝ CY2026 資料中心 ÷ 可插拔市場", "%", {"D": f"=dc_cy26/D{R['mpl']}"}, fmt="0.0%",
        note="Derived：CY2026 CPO 營收視為 0；含賣給其他模組廠的雷射元件，屬「有效」份額")
    row("rel", "份額相對值（÷ CY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in F}}, fmt="0.00")
    row("sh", "可插拔有效份額（日曆年）", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("pxr", "單價係數（相對網通模型）", "x", {"D": "=1", **{c_(y): f"={P['pxr']}_{y % 100}" for y in F}}, fmt="0.00")
    row("cps", "Coherent 占 CPO 光學金額", "%", {"D": "=0", **{c_(y): f"={P['cpo']}_{y % 100}" for y in F}}, fmt="0.0%")
    row("phl", "PhotonLink 與長約營收（公司說法推得）", "US$B", {"D": "=0", **{c_(y): f"=ph_{y % 100}{dict(A='_hi', B='', C='_lo')[s]}*ph_k" for y in F}}, note="v0.5：不乘顆數係數（訂單已簽）")
    row("dcy", "資料中心營收（日曆年）", "US$B", {"D": "=dc_cy26", **{c_(y): f"={c_(y)}{R['mpl']}*{c_(y)}{R['sh']}*{c_(y)}{R['pxr']}+MAX({c_(y)}{R['mcp']}*{c_(y)}{R['cps']},{c_(y)}{R['phl']})" for y in F}}, note="CPO 取「市場 × 份額」與公司說法較大者")
    sec_("B. 會計年度營收（本節起 C–G 欄＝FY2025–FY2029）")
    row("dc", "資料中心", "US$B", {"C": "=a25_dc", "D": "=a26_dc",
        "E": f"=h1_27+{hw}*E{R['dcy']}", "F": f"=(1-{hw})*E{R['dcy']}+{hw}*F{R['dcy']}", "G": f"=(1-{hw})*F{R['dcy']}+{hw}*G{R['dcy']}"},
        note="FY2027＝CY2026 下半年（Q 頁）＋ hw × CY2027；FY2028＝（1 − hw）× CY2027 ＋ hw × CY2028")
    row("com", "通訊", "US$B", {"C": "=a25_com", "D": "=a26_com", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gc']}_{y % 100})" for y in F}})
    row("ind", "工業（FY2027 起排除已出售事業）", "US$B", {"C": "=a25_ind", "D": "=a26_ind", "E": "=ind_run*(1+g_ind_27)", **{c_(y): f"={c_(y - 1)}{r}*(1+g_ind_{y % 100})" for y in (2028, 2029)}})
    row("rev", "營收", "US$B", {c_(y): f"={c_(y)}{R['dc']}+{c_(y)}{R['com']}+{c_(y)}{R['ind']}" for y in FYS})
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("dcs", "資料中心 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['dc']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    sec_("C. 損益（non-GAAP）")
    row("gm", "毛利率", "%", {"C": "=a25_gp/a25_rev", "D": "=a26_gp/a26_rev", **{c_(y): f"={P['gm']}_{y % 100}" for y in F}}, fmt="0.0%",
        note="FY2027 起為輸入路徑（六吋磷化銦降本、1.6T 上推 vs 光模組占比上升下壓）")
    row("gp", "毛利", "US$B", {c_(y): f"={c_(y)}{R['rev']}*{c_(y)}{R['gm']}" for y in FYS})
    row("opb", "營業費用（基準路徑）", "US$B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,phi*{c_(y)}{R['g']}))" for y in F}})
    row("opx", "營業費用", "US$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in F}})
    row("op", "營業利益", "US$B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS})
    row("opm", "營業利益率", "%", {c_(y): f"={c_(y)}{R['op']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("int", "利息與其他淨支出", "US$B", {"C": "=a25_int", "D": "=a26_int", **{c_(y): "=int_f" for y in F}})
    row("pre", "稅前利益", "US$B", {c_(y): f"={c_(y)}{R['op']}-{c_(y)}{R['int']}" for y in FYS})
    row("ni", "歸屬 Coherent 淨利", "US$B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"={c_(y)}{R['pre']}*(1-tx)+nci" for y in F}})
    row("nim", "淨利率", "%", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("pref", "優先股股利", "US$B", {"C": "=a25_pref", **{c_(y): "=0" for y in BU}}, fmt="#,##0.000")
    row("sh_", "稀釋股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", "E": "=sh_q4*(1+sh_g)", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in (2028, 2029)}}, fmt="0.0000")
    row("eps", "EPS", "US$", {c_(y): f"=({c_(y)}{R['ni']}-{c_(y)}{R['pref']})/{c_(y)}{R['sh_']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — Coherent 損益（US$B；non-GAAP）。FY2025A、FY2026A（錨點）為實績，FY2027 起為模型。FY(t)＝t−1 年 7 月～t 年 6 月。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2027 三情境只差在網通 CPO 情境（A 替代快、C 慢），顆數係數從 CY2028 開始"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A：原始顆數（顆數係數 1.0；v0.12 起本庫基準＝情境 B）；網通 CPO 情境 A（替代快）", "B": "情境 B：CY2028 顆數 ×0.8、CY2029 ×0.85；網通 CPO 情境 B", "C": "情境 C：CY2028–29 顆數 ×0.6；網通 CPO 情境 C（替代慢）"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **({"wta": WTA_ALT} if SIL.COORD_ALT and s != "A" else {}))
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026A（錨點）", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "US$B", "#,##0.00"), ("g", "  營收年增", "%", "0.0%"), ("dc", "  資料中心", "US$B", "#,##0.00"), ("com", "  通訊", "US$B", "#,##0.00"),
                                ("ind", "  工業", "US$B", "#,##0.00"), ("dcs", "  資料中心 ÷ 營收", "%", "0.0%"), ("gm", "毛利率", "%", "0.0%"), ("opm", "營業利益率", "%", "0.0%"),
                                ("ni", "歸屬淨利", "US$B", "#,##0.00"), ("eps", "EPS", "US$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS:
            if key in ("g", "epsg") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型與實績（校準恆等式）").font = BOLD; sr += 1
PL.cell(sr, 1, "  情境 A：營收差（US$B）"); PL[f"D{sr}"] = f"=D{PB['A']['rev']}-a26_rev_in"; PL[f"D{sr}"].number_format = "0.0000"; CHK_ROW = sr; sr += 1
PL.cell(sr, 1, "  情境 A：營業利益差（US$B；公司揭露 1.4569）"); PL[f"D{sr}"] = f"=D{PB['A']['op']}-1.4569"; PL[f"D{sr}"].number_format = "0.0000"; sr += 1
PL.cell(sr, 1, "  情境 A：EPS 差（公司揭露 5.61）"); PL[f"D{sr}"] = f"=D{PB['A']['eps']}-a26_eps_in"; PL[f"D{sr}"].number_format = "0.0000"; sr += 1
PL.cell(sr, 1, "  情境 A：CY2026 資料中心 − 可插拔市場 × 有效份額"); PL[f"D{sr}"] = f"=D{PB['A']['dcy']}-D{PB['A']['mpl']}*D{PB['A']['sh']}"; PL[f"D{sr}"].number_format = "0.0000"
assert sr < 60, sr
PL.column_dimensions["A"].width = 66; PL.column_dimensions["B"].width = 12; PL.column_dimensions["H"].width = 80
for c in "CDEFG": PL.column_dimensions[c].width = 14

# ---------------- Units：市場與份額 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — Coherent 在 AI 光模組的有效份額（日曆年）。市場取自 markets/network（加速器顆數 × 每顆光學內容；美元）；份額口徑與中際旭創模型一致（資料中心營收 ÷ 可插拔市場），兩者相加須低於 100%"
A_ = PB["A"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("mpl", "AI 可插拔光模組市場（情境 A）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mpl']}", "#,##0.0", "markets/network Mkt 頁"),
        ("mcp", "AI CPO 光學市場（情境 A）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mcp']}", "#,##0.0", "同上"),
        ("sh", "Coherent 可插拔有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "CY2026 以 FY2026 下半年實績（推導）＋FY2027 Q1 指引＋Q2 假設校準"),
        ("inl", "中際旭創可插拔有效份額（innolight/dist）", "%", lambda y: f"=inl_{y % 100}", "0.0%", "唯讀上游"),
        ("tot", "兩者合計", "%", lambda y: f"={cyc(y)}{ur - 2}+{cyc(y)}{ur - 1}", "0.0%", "須低於 100%；其餘由新易盛、Lumentum、Fabrinet 代工客戶等分配"),
        ("dcy", "Coherent 資料中心營收（情境 A；日曆年）", "US$B", lambda y: f"=PL!{FC[y]}{A_['dcy']}", "#,##0.00", ""),
        ("oth", "其他廠商＝ 可插拔＋CPO − 中際旭創 − Coherent", "US$B", lambda y: f"={cyc(y)}4+{cyc(y)}5-{cyc(y)}7*{cyc(y)}4-{cyc(y)}9", "#,##0.0", "中際旭創以可插拔份額近似（其 CPO 份額不扣）"),
        ("itr", "Coherent 資料中心營收 ÷ AI IT 資本支出", "%", lambda y: f"=PL!{FC[y]}{A_['dcy']}/itc_{y % 100}", "0.00%", "markets/network 的 AI IT 資本支出")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
assert UR["sh"] == 6 and UR["inl"] == 7 and UR["tot"] == 8 and UR["dcy"] == 9
UN.cell(ur, 1, "核對：兩者合計最大值 < 100%（1＝通過）"); UN[f"C{ur}"] = f"=IF(MAX(C{UR['tot']}:F{UR['tot']})<1,1,0)"; UR["chk"] = ur; ur += 2
UN.cell(ur, 1, "讀法：Coherent 有效份額含賣給其他模組廠的雷射與光元件（與中際旭創的採購成本部分重疊），所以是「有效」份額而非出貨份額；份額相對值與 CPO 份額是 Assumed，是最需要每季檢查的輸入。").font = BOLD
UR["note"] = ur
UN.column_dimensions["A"].width = 64; UN.column_dimensions["B"].width = 10
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 70

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（美元；non-GAAP EPS）。目標價＝DCF 與 Comparable 加權（第 0 節）；舊法規則值情境加權保留參考；另列「現價 ÷ FY2027、FY2028 EPS（模型）」、市場隱含 EPS 與十年 P/E 規則值。十年 P/E 為 GAAP 年底 P/E（II-VI 2022 年改名 Coherent，同一法人）；GAAP 虧損年度不列入"
V["A2"] = "循環位置：Coherent 不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照中際旭創、Arista）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
# 第 0 節置於第 4–12 列（在下方 VAL 決定後填入）
V.cell(15, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, 16, ["項目", "A", "B", "C", "說明"])
V.cell(17, 1, "現價（2026-11-20 收盤）"); V["B17"] = "=px"; V["B17"].number_format = "0.00"
V.cell(18, 1, "現價 ÷ FY2026 EPS（實績）"); V.cell(19, 1, "現價 ÷ FY2027 EPS（模型）"); V.cell(20, 1, "現價 ÷ FY2028 EPS（模型）"); V.cell(21, 1, "現價 ÷ FY2029 EPS（模型）")
for j, s in enumerate(SC):
    c = "BCD"[j]
    for rr_, y in ((18, 2026), (19, 2027), (20, 2028), (21, 2029)):
        V[f"{c}{rr_}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{rr_}"].number_format = "0.0"
V.cell(22, 1, "現價 ÷ 共識未來 12 月 EPS（股價日起算，按天數加權）"); V["B22"] = "=px/(cons_eps27*0.75+cons_eps28*0.25)"; V["B22"].number_format = "0.0"
V.cell(23, 1, "現價 ÷ 52 週高點 − 1"); V["B23"] = "=px/px_hi-1"; V["B23"].number_format = "0%"
V.cell(24, 1, "現價 ÷ FY2027 Q1 EPS 實績年化"); V["B24"] = "=px/(q1_eps*4)"; V["B24"].number_format = "0.0"
V["E19"] = "FY2027 三情境只差在網通 CPO 情境（顆數係數從 CY2028 開始）"; V["E24"] = '="FY2027 Q1 實績 "&TEXT(q1_eps,"0.00")&" × 4（原指引中點 1.95）"'
V.cell(26, 1, "2. 循環位置（本模型營收最高的會計年度）").font = BOLD
hdr(V, 27, ["情境", "營收最高年（FY2026–FY2029）", "FY2027 判定", "規則倍數（P/E）", "見頂年是否未知", "說明"])
for i, s in enumerate(SC, 28):
    rr_ = f"PL!D{PB[s]['rev']}:G{PB[s]['rev']}"
    V.cell(i, 1, s)
    V.cell(i, 2, f"=INDEX({{2026,2027,2028,2029}},MATCH(MAX({rr_}),{rr_},0))")
    V.cell(i, 3, '=IF(B{0}=2029,"中段",'.format(i) + CP.excel_rule("2027", f"B{i}") + ")")
    V.cell(i, 4, f'=IF(C{i}="見頂",pe_peak,IF(C{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 5, f'=IF(B{i}=2029,"是：營收到觀測期末仍在增加","否")')
    V.cell(i, 6, "tools/cycle_position.py excel_rule；營收最高年取代設備市場見頂年" if s == "A" else "同上")
V.cell(32, 1, "3. 規則值隱含股價（美元；約 FY2027 年底＝2027-06，未折現）＝ FY2027 EPS × 規則倍數").font = BOLD
hdr(V, 33, ["情境", "FY2027 EPS", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2027 EPS"])
VAL = {}
for j, s in enumerate(SC):
    i = 34 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f"=D{28 + j}").number_format = "0.0"
    V.cell(i, 4, f"=B{i}*C{i}").number_format = "#,##0"
    V.cell(i, 5, f"=D{i}/px-1").number_format = "0%"
    V.cell(i, 6, f"=px/B{i}").number_format = "0.0"
    for c in range(1, 7): V.cell(i, c).fill = KEY
    VAL[s] = i
V.cell(38, 1, "4. 核心問題：市場隱含的 FY2028 EPS（＝現價 ÷ 假設倍數）與模型的距離").font = BOLD
hdr(V, 39, ["假設倍數（÷ FY2028 EPS）", "市場隱含 FY2028 EPS", "模型 FY2028 EPS（A）", "隱含 ÷ 模型 A − 1", "模型 FY2028 EPS（C）", "隱含 ÷ 模型 C − 1"])
vr = 40; IMPL = {}
for m in (10, 15, 20, "=pe_peak"):
    V.cell(vr, 1, m).number_format = "0.0"
    if not isinstance(m, str): V.cell(vr, 1).font = BLUE
    V.cell(vr, 2, f"=px/A{vr}").number_format = "0.00"
    V.cell(vr, 3, f"=PL!F{SUMR[('A', 'eps')]}").number_format = "0.00"
    V.cell(vr, 4, f"=B{vr}/C{vr}-1").number_format = "0%"
    V.cell(vr, 5, f"=PL!F{SUMR[('C', 'eps')]}").number_format = "0.00"
    V.cell(vr, 6, f"=B{vr}/E{vr}-1").number_format = "0%"
    IMPL[m] = vr; vr += 1
V.cell(vr, 1, "讀法：第四列＝十年 P/E 25 分位（見頂倍數）。現價約等於 15 倍模型 FY2028 EPS（A）；若市場對 FY2028 給見頂倍數，隱含 FY2028 EPS 比模型 A 低四成以上——比 Sens 任何單一不利案例都低，要成立需要份額、單價、毛利率與 AI 市場同時不利。"); READ_ROW = vr
vr += 2
V.cell(vr, 1, "本版未做先驗：無 Andy 合理 P/E 對照。"); NOPRIOR_ROW = vr
assert vr < 50, vr
# 十年 GAAP 年底 P/E（2016–2025）；負值（GAAP 虧損）不列入
PE_CMC = [26.7, 34.3, 18.3, None, 42.2, 29.1, None, None, None, 158.0]
PE_MT = [26.95, 35.57, 18.98, None, 44.68, 31.2, None, None, None, None]
block_end = VR.add_rule_block(V, 50, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "companiesmarketcap（年底 P/E）", "vals": PE_CMC, "tag": "Interested-party（資料商；GAAP TTM；2019、2022–2024 為負值不列入）"},
    {"label": "macrotrends（12 月底 P/E）", "vals": PE_MT, "tag": "Interested-party（資料商；GAAP TTM；2025 年底未列，未找到）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（A）", "basis": f"=B{VAL['A']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（A）", "basis": f"=B{VAL['A']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（A）", "basis": f"=B{VAL['A']}"}]}],
    "#,##0.00", "規則（Andy 2026-10-13）：合理倍數＝年底 P/E 依循環位置取分位。兩個資料商來源（GAAP 落後 P/E）；GAAP 虧損年度（2019、2022–2024）不列入，有效 5–6 年。GAAP 倍數套在 non-GAAP EPS 上（non-GAAP EPS 高於 GAAP），且 2025 年 158x 為 GAAP 盈餘壓低所致，偏誤方向為高估；前瞻 P/E 歷史待 Bloomberg。")
rule_rows = [rw for rw in range(50, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")
RULE_INTRO = 51
# 舊法：規則值情境加權（v0.1 稱「0. 目標價與上檔空間」；v0.2 改名保留，只作參考；建置後與其他內容一起下移）
V.cell(4, 1, "舊法：規則值情境加權（參考）").font = BOLD
hdr(V, 5, ["項目", "數值", "", "", "說明"])
V.cell(6, 1, "規則值情境加權價（參考，非目標價）"); V["B6"] = f"=tp_wA*D{VAL['A']}+tp_wB*D{VAL['B']}+tp_wC*D{VAL['C']}"; V["B6"].number_format = "#,##0"
V["E6"] = "權重 × 各情境隱含價（第 3 節規則值）"
for c in "AB": V[f"{c}6"].fill = KEY
V.cell(7, 1, "規則值情境加權價 ÷ 現價 − 1（參考）"); V["B7"] = "=B6/px-1"; V["B7"].number_format = "0.0%"; V["E7"] = "現價＝In 頁 px（2026-11-20 收盤）"
for rr_, s, lab in ((8, "A", "情境 A 隱含價（樂觀）"), (9, "B", "情境 B 隱含價（基準）"), (10, "C", "情境 C 隱含價（下檔）")):
    V.cell(rr_, 1, lab); V[f"B{rr_}"] = f"=D{VAL[s]}"; V[f"B{rr_}"].number_format = "#,##0"
    V[f"E{rr_}"] = f'="FY2027 EPS "&TEXT(B{VAL[s]},"0.00")&" × "&C{28 + SC.index(s)}&" 判定倍數 "&TEXT(C{VAL[s]},"0.0")&"x"'
V.cell(11, 1, "情境權重 A／B／C"); V["B11"] = "=tp_wA"; V["C11"] = "=tp_wB"; V["D11"] = "=tp_wC"
for c in "BCD": V[f"{c}11"].number_format = "0%"
V["E11"] = '="合計 "&TEXT(B11+C11+D11,"0%")&"；In 頁 tp_wA／tp_wB／tp_wC（Assumed，Andy 可改）"'
V.cell(12, 1, "舊法說明")
V["B12"] = ("P/E：各情境 FY2027（2027-06 結束）non-GAAP EPS × 十年（2016–2025 年底）GAAP P/E 依循環位置取分位（營收最高年規則：仍成長＝中段＝中位數；見頂＝25 分位）。"
            "偏誤方向為高估：GAAP 倍數套在較高的 non-GAAP EPS 上，且 2025 年 158x 為 GAAP 盈餘壓低的離群值；隱含價約為 2027 年中的價格、未折現。FY2027 EPS 三情境只差在網通 CPO 情境（顆數係數從 CY2028 起），且三情境營收最高年都在 FY2027 之後（皆判中段），所以三個隱含價相近；情境差異見第 1、4 節的 FY2028。")
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 18

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；有效份額在每個案例內依 CY2026 重算，FY2026 恆等於實績）：對 FY2027、FY2028 的營收、資料中心營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 資料中心", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 資料中心", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("份額流失（低）", "份額相對值 CY2027 0.90、CY2028 0.85、CY2029 0.80（新易盛、中際旭創搶 1.6T）", dict(rel="RLO")),
         ("份額大增（高）", "份額相對值 1.25／1.35／1.40（磷化銦產能倍增）", dict(rel="RHI")),
         ("降價快於模型", "單價係數 CY2027 0.90、CY2028 0.80、CY2029 0.72", dict(pxr="PXLO")),
         ("毛利率 低（光模組占比上升）", "毛利率 FY2027 38.5%、FY2028 37.5%、FY2029 36.5%", dict(gm="GMLO")), ("毛利率 高（六吋磷化銦）", "毛利率 42.5%／44%／45%", dict(gm="GMHI")),
         ("CPO 份額 0", "Coherent 不參與 CPO 光學", dict(cpo="CPLO")), ("CPO 份額 高", "CY2027 25%、CY2028 30%、CY2029 35%", dict(cpo="CPHI")),
         ("AI 市場 ×0.8", "CY2027 起可插拔光模組市場 ×0.8", dict(mf="mf_lo")), ("AI 市場 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("上半年比重 42%", "日曆年上半年占 42%（FY 認列較晚）", dict(hw="hw_lo")), ("上半年比重 50%", "50%", dict(hw="hw_hi")),
         ("通訊成長 低", "通訊年增 10%／0%／−5%", dict(gc="GCLO")),
         ("營業費用率 +2pt", "營業費用額外 +2% × 營收", dict(opxa="opx_adj_hi"))]
for nm, base, suf, ys in (("RLO", "rel", "_lo", (27, 28, 29)), ("RHI", "rel", "_hi", (27, 28, 29)), ("PXLO", "pxr", "_lo", (27, 28, 29)), ("GMLO", "gm", "_lo", (27, 28, 29)), ("GMHI", "gm", "_hi", (27, 28, 29)),
                          ("CPLO", "cpo", "_lo", (27, 28, 29)), ("CPHI", "cpo", "_hi", (27, 28, 29)), ("GCLO", "g_com", "_lo", (27, 28, 29))):
    for y in ys:
        wb.defined_names[f"{nm}_{y}"] = DefinedName(f"{nm}_{y}", attr_text=wb.defined_names[f"{base}_{y}{suf}"].attr_text)
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.00"), ("D", "dc", 2027, "#,##0.00"), ("E", "gm", 2027, "0.0%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.00"), ("I", "dc", 2028, "#,##0.00"), ("J", "gm", 2028, "0.0%"), ("K", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"G{i}"] = f"=F{i}/F$4-1"; SE[f"L{i}"] = f"=K{i}/K$4-1"
    for c in "GL": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 40; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "顆數情境 B", "CY2028 ×0.8、CY2029 ×0.85；CPO 情境 B", PB["B"], "PL!")
put_case(nn + 1, "顆數情境 C", "CY2028–29 ×0.6；CPO 情境 C", PB["C"], "PL!")
assert nn + 3 < 40
SENS_N = len(cases)
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：FY2027 三情境只差在網通 CPO 情境（A 替代快、C 慢）；顆數差異從 FY2028 起（FY2028 只含半年 CY2028）。FY2027 上半年＝指引＋假設，所以份額、市場等案例對 FY2027 只影響下半年；「上半年比重」案例顯示日曆年換算會計年度的口徑影響。")
SENS_NOTE = nn + 3
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、研調與公司指引。只作事後對照，不為對上數字而調參數。共識來自彙整網站（stockanalysis、Benzinga、TIKR）"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4; RCR = {}
def rec(label, ref, getter, src, note="", fmt="#,##0.00", pt=False, gap=True, key=None):
    global rr_
    RC.cell(rr_, 1, label)
    if ref is not None: RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        if ref is not None and gap:
            L = chr(64 + cv)
            RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note)
    if key: RCR[key] = rr_
    rr_ += 1
pl = lambda key, y: (lambda s: f"=PL!{FC[y]}{PB[s][key]}")
RC.cell(rr_, 1, "A. 共識（校準未使用）").font = BOLD; rr_ += 1
rec("FY2027 營收 vs 共識", "=cons_rev27", pl("rev", 2027), "stockanalysis（2026-11-17 更新）", "", key="rev27")
rec("FY2027 EPS vs 共識", "=cons_eps27", pl("eps", 2027), "stockanalysis（2026-11-17 更新）", "", key="eps27")
rec("FY2027 EPS vs 共識（四季加總）", "=cons_eps27b", pl("eps", 2027), "Benzinga 各季共識", "", key="eps27b")
rec("FY2028 營收 vs 共識", "=cons_rev28", pl("rev", 2028), "TIKR（2026-09-30）", "")
rec("FY2028 EPS vs 共識", "=cons_eps28", pl("eps", 2028), "stockanalysis（2026-11-17 更新）", "", key="eps28")
RC.cell(rr_, 1, "B. 公司指引與校準").font = BOLD; rr_ += 1
rec("FY2027 Q1 EPS（Q 頁實績各列相除）vs 公司實績 EPS", "=q1_eps", lambda s: "=Q!F19", "公司 8-K（2026-11-04）", "Q 頁實績欄的利息、所得稅、歸屬淨利取公司新聞稿（W2-4）；實績利息與其他 0.033／季；全年假設 int_f 已改為 Q1 實績 × 4＝0.132（W3，2026-11-23；原 0.08）", key="q1")
rec("FY2027 Q1 EPS（Q 頁實績各列相除）vs 共識", "=cons_q1eps", lambda s: "=Q!F19", "Benzinga", "")
rec("FY2027 營收 vs 公司全年指引（同口徑年增逾 60%；基期約 7.0）", 11.2, pl("rev", 2027), "公司 2026-11-04 法說", "基期扣除已出售事業，由第一季同口徑年增 56% 反推（推導）")
rec("FY2027 下半年每季平均營收 vs 公司「FY2027 底前首個 30 億季度」", 3.0, lambda s: f"=(PL!E{PB[s]['rev']}-q1_rev-2.65)/2", "公司 2026-11-04 法說", "平均值應略低於 3.0")
rec("PhotonLink 與長約營收 CY2029 vs 五年 200 億美元長約平均每年 4.0", 4.0, lambda s: f"=PL!G{PB[s]['phl']}", "公司 2026-11-04 法說", "長約全部是 PhotonLink、2028 年初開始放量；逐年金額公司沒說，基準只認到年平均的一半再加原有 10 億")
rec("FY2028 平均每季營收 vs 公司「FY2028 首個 40 億季度」", 4.0, lambda s: f"=PL!F{PB[s]['rev']}/4", "公司 2026-11-04 法說", "平均值應低於 4.0；情境 B 明顯低於公司說法，因為共用的顆數下修還在")
rec("FY2025 Q4 DCC 由年增率回推 vs 實績（季增拆分的一致性）", "=q4_dcc25", lambda s: "=E6/(1+q4_dy)+E7/(1+q4_cy)".replace("E6", "Q!E6").replace("E7", "Q!E7"), "公司", "差距小＝資料中心、通訊拆分與兩組成長率一致", fmt="#,##0.000")
RC.cell(rr_, 1, "C. 份額與市場").font = BOLD; rr_ += 1
rec("CY2026 Coherent＋中際旭創可插拔有效份額", None, lambda s: f"=Units!C{UR['tot']}", "Units 頁", "須低於 100%", fmt="0.0%")
rec("CY2028 Coherent＋中際旭創可插拔有效份額", None, lambda s: f"=Units!E{UR['tot']}", "Units 頁（情境 A）", "", fmt="0.0%")
rec("FY2026 資料中心（含元件）vs 新易盛 2025 光模組營收", "=lc_eo25", pl("dc", 2026), "LightCounting", "LightCounting 只計光模組；Coherent 2025 光模組低於新易盛，資料中心含雷射元件與 OCS", fmt="#,##0.00")
rec("FY2027 資料中心 ÷ CY2027 AI IT 資本支出", None, lambda s: f"=PL!E{PB[s]['dc']}/itc_27", "markets/network", "每 1 美元 AI IT 資本支出分到的 Coherent 資料中心營收", fmt="0.00%")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以資料中心營收 ÷ 部署 GW 計算每 GW 營收"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.cell(rr_, 1, "FY2027 Q1 季報（2026-11-04 公布）：v0.3 已以實績取代 Q 頁 Q1；資料中心與通訊拆分公司未揭露，通訊仍為季增假設"); RC.cell(rr_, 10, "原估 vs 實績見本頁 F 節（最後）"); rr_ += 1
RC_LAST = rr_ - 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝SEC 8-K 新聞稿與 10-K；法說會內容經第三方轉述，待人工複核）"; SO["A1"].font = BOLD
srcs = [("公司：FY2026 第四季與全年財報新聞稿（8-K Exhibit 99.1；分部營收、non-GAAP 調節、Q1 指引、股數）", PR),
        ("公司：FY2026 10-K（分部定義：工業含 SiC；普通股股數）", TENK),
        ("二手：10-K 摘要（NVIDIA 投資 20 億美元、A&D 出售約 4 億美元、兩大客戶各逾 10%）", AB),
        ("二手：Futurum FY2026 Q4（資料中心、通訊季增與年增；磷化銦產能；CPO 時程；FY2027 展望）", F4),
        ("二手：Webull 法說會摘要（同上；營業費用率；FY2027 訂單）", WB4),
        ("二手：Futurum FY2026 Q1、Q2、Q3（資料中心年增、慕尼黑工具出售）", F1 + "；" + F2 + "；" + F3),
        ("媒體：Investing.com（Q1 指引 vs 共識；Barclays 毛利率評論）", INV),
        ("共識：MarketBeat（FY2027／FY2028 EPS、股價 10-23、52 週區間）", MB),
        ("共識：Benzinga（各季 EPS 共識、股價）", BZ),
        ("共識：TIKR（FY2027／FY2028 營收共識，2026-09-30）", TK),
        ("研調：LightCounting 2025 光模組廠商排名", LC),
        ("資料商：companiesmarketcap 年底 P/E", CMC),
        ("資料商：macrotrends 12 月底 P/E", MT),
        ("價格：digrin 月底價（10 月 209.29）、Google 財經（52 週區間）", DG + "；" + GF),
        ("公司：FY2027 Q1 財報日期（2026-11-04 盤後）", FV),
        ("公司：FY2027 Q1 新聞稿（8-K Ex.99.1，2026-11-04；營收、分部、non-GAAP 調節、Q2 指引、FY2027 預估同口徑成長逾 60%）", PRQ1 + "；" + IRQ1),
        ("市場層：markets/network、tsmc、innolight 成品（本 repo，唯讀）", ""),
        ("待補（人工）：資料中心與通訊金額拆分；光模組營收；SiC 營收與少數股權明細；共識家數與區間；前瞻 P/E 歷史（Bloomberg）；回購", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 90; SO.column_dimensions["B"].width = 140

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("Coherent（COHR，NYSE）收支與估值模型 v0.2.2（AI 半導體 Project：網通次產業內複製——光模組，樣板中際旭創）　2026-10-26", True),
 ("版本：v0.2.1（2026-10-25：補上檔空間級距、投資建議、重點觀察，數值不變）；v0.2（2026-10-25：三情境延伸到 FY2032、目標價＝DCF 與 Comparable 加權；v0.1 初版）。Coherent 的有效份額口徑與中際旭創模型一致（資料中心營收 ÷ 可插拔市場），Units 頁檢查兩者相加低於 100%。", False),
 ("模型命題：Coherent 的資料中心營收＝AI 可插拔光模組市場（本專案網通模型）× Coherent 有效份額（光模組＋自製 EML／VCSEL／CW 雷射）× 單價係數＋CPO 光學 × CPO 份額；通訊、工業另依成長率推。股價自 52 週高點 440 跌到約 209（−52%），約 21 倍共識未來 12 月 EPS：市場在問磷化銦產能倍增換來的成長能否撐到 FY2028。", False),
 ("核心問題：FY2027 訂單已近滿載，股價卻腰斬——市場隱含的 FY2028 EPS 要多低，份額（新易盛、中際旭創）、單價、AI 市場三條路徑各要不利到什麼程度？", False), ("", False),
 ("會計年度：FY(t)＝t−1 年 7 月～t 年 6 月（6 月底結束）；FY2026＝2025-07～2026-06（實績）、FY2027＝2026-07～2027-06。日曆年市場以「上半年比重 hw」換算：FY(t)＝（1 − hw）× CY(t−1)＋hw × CY(t)，FY2027 的 CY2026 下半年用 Q1 指引＋Q2 假設。口徑：non-GAAP；淨利＝歸屬 Coherent。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("資料中心：markets/network 的 AI 可插拔光模組市場 × 情境顆數係數 × Coherent 有效份額（CY2026 校準）× 份額相對值（Assumed）× 單價係數（基準 1）＋ CPO 光學市場 × CPO 份額（Assumed）。", False),
 ("通訊（電信、DCI、ZR、泵浦雷射）：FY2026 推導值 × 年增（Assumed）。工業（雷射、工程材料、SiC）：FY2026 Q4 × 4（已排除出售的 A&D 與慕尼黑工具）× 成長（Assumed）。毛利率：FY2027 起為輸入路徑。營業費用：彈性 phi（Derived）。稅率 19%（公司指引）。", False),
 ("校準：FY2026 全年實績；資料中心與通訊的金額公司未揭露，由 Q3、Q4 合計與兩者季增率聯立推導（Q 頁）。不用共識（只在 Recon 對帳）。", False),
 ("估值：目標價（Val 第 0 節）＝0.5 × DCF（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，情境權重 0.3／0.5／0.2）＋0.5 × Comparable（美股光通訊同業前瞻 P/E 中位數 × 12 個月後前瞻 EPS）。舊法規則值情境加權保留參考（不是目標價）；現價 ÷ FY2027、FY2028 EPS；市場隱含 FY2028 EPS（Val 第 4 節）；十年 GAAP P/E 規則值（兩個資料商，虧損年不列入）× FY2027 EPS。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。", False),
 ("", False),
 ("已知限制：(1) 份額相對值、CPO 份額、毛利率路徑皆為 Assumed，是 FY2028 EPS 最敏感的輸入（Sens）；(2) 資料中心金額為推導值，FY2027 Q1 季報（2026-11-04）後更新；(3) 有效份額含賣給其他模組廠的雷射元件，與中際旭創份額有部分重疊；(4) 十年 P/E 為 GAAP 倍數、有效年數少，套在 non-GAAP EPS 偏高估；(5) SiC 單獨營收未揭露，包含在工業；(6) R4 產業部署路徑未建（Recon 預留列）。", False)]
lines.append(("v0.2（2026-10-25）：Val 頁最前面新增「0. 目標價」（0.1 DCF、0.2 Comparable、0.3 結論），既有內容整體下移；原「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」保留。PL 三情境延伸到 FY2032（FY2030 起為收斂法，非驅動因子推導；灰底），說明欄移到 K 欄。In 頁新增 K 節（tp_r、tp_g、tp_roe、tp_w_dcf、收斂法參數、共識目標價）。Sens 加目標價參數列。FY2026–FY2029 既有數字不變。", False))
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170


# ================= v0.2（2026-10-25）：FY2030–FY2032 收斂法；目標價＝DCF 與 Comparable 加權 =================
# 工作單：Andy 2026-10-25 11:18／11:20（三情境延伸到 FY2032、收斂法）、11:28（目標價＝DCF＋Comparable）、11:53（tp_w_dcf 0.5；A 股與其他市場同業分開）
# 本節在其他工作表都建好之後執行：(1) PL 說明欄由 H 移到 K，H–J 放 FY2030–32 收斂年度；(2) Val 既有內容整體下移，最前面放「0. 目標價」；(3) Sens 加目標價參數列
import re as _re
from copy import copy as _copy
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
FCX = dict(FC); FCX.update({2030: "H", 2031: "I", 2032: "J"})
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
INR = {IN.cell(i, 1).value: i for i in range(4, IN.max_row + 1) if IN.cell(i, 1).value}
for _k, _i in INR.items():
    if str(_k).startswith(("tp_", "fade_")) or _k in ("cons_tp", "cons_feps"):
        for _j in range(1, 10): IN.cell(_i, _j).fill = KEY

def _move_notes(ws):
    """說明欄（第 8 欄，H）移到第 11 欄（K），讓出 H–J；表頭列補上收斂年度。"""
    for r in range(1, ws.max_row + 1):
        c = ws.cell(r, 8)
        if c.value is None: continue
        assert not (isinstance(c.value, str) and c.value.startswith("=")), (ws.title, r, c.value)
        k = ws.cell(r, 11); k.value = c.value; k.font = _copy(c.font); k.fill = _copy(c.fill)
        c.value = None; c.font = Font(); c.fill = PatternFill()
        if str(ws.cell(r, 1).value or "") in ("項目", "情境／項目"):
            for j, y in zip((8, 9, 10), FADE):
                h = ws.cell(r, j, f"FY{y}（收斂）"); h.font = BOLD; h.fill = HDR
    ws.column_dimensions["K"].width = ws.column_dimensions["H"].width or 70
    for col in "HIJ": ws.column_dimensions[col].width = 14

def _fade(ws, R, s, eps_f):
    """FY2030–32：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到）；非驅動因子推導。"""
    for y in FADE:
        c, pc, k = FCX[y], FCX[y - 1], y - 2029
        fs = {"g": f"=$G{R['g']}+(fade_g{s}-$G{R['g']})*{k}/3", "rev": f"={pc}{R['rev']}*(1+{c}{R['g']})",
              "nim": f"=$G{R['nim']}+(fade_m{s}-$G{R['nim']})*{k}/3", "ni": f"={c}{R['rev']}*{c}{R['nim']}",
              "sh_": f"={pc}{R['sh_']}*(1+sh_g)", "eps": "=" + eps_f(c, R), "epsg": f"={c}{R['eps']}/{pc}{R['eps']}-1"}
        for key, f in fs.items():
            ws[f"{c}{R[key]}"] = f; ws[f"{c}{R[key]}"].number_format = ws[f"G{R[key]}"].number_format; ws[f"{c}{R[key]}"].fill = FADEFILL

def _shift_rows(wb, sheet, start, n):
    """把 sheet 第 start 列起的內容整體下移 n 列，並同步改寫所有公式與定義名稱中指向這些列的參照（等同插入列）。"""
    ws = wb[sheet]
    cell_ = r"\$?[A-Z]{1,3}\$?\d+"
    pat = _re.compile(r"(?<![A-Za-z0-9_.!$:])((?:'[^']+'|[A-Za-z_][A-Za-z0-9_]*)!)?(" + cell_ + r")(?::(" + cell_ + r"))?(?![A-Za-z0-9_(!])")
    one = _re.compile(r"(\$?[A-Z]{1,3}\$?)(\d+)")
    def fix(f, own):
        parts = f.split('"')
        for i in range(0, len(parts), 2):
            def rep(m):
                pre = m.group(1)
                tgt = (pre is None and own) or (pre is not None and pre.strip("'!") == sheet)
                def sh(x):
                    a, rr = one.fullmatch(x).groups()
                    rr = int(rr)
                    return f"{a}{rr + n if (tgt and rr >= start) else rr}"
                return (pre or "") + sh(m.group(2)) + (":" + sh(m.group(3)) if m.group(3) else "")
            parts[i] = pat.sub(rep, parts[i])
        return '"'.join(parts)
    for w in wb.worksheets:
        for row in w.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = fix(c.value, w.title == sheet)
    for nm in list(wb.defined_names.keys()):
        d = wb.defined_names[nm]
        if sheet + "!" in d.attr_text: d.attr_text = fix(d.attr_text, False)
    cells = [(c.row, c.column) for row in ws.iter_rows(min_row=start) for c in row if c.value is not None or c.has_style]
    for r, col in sorted(cells, reverse=True):
        src = ws.cell(r, col); dst = ws.cell(r + n, col)
        dst.value = src.value; dst._style = _copy(src._style); dst.number_format = src.number_format
        src.value = None; src._style = _copy(ws.cell(1, 30)._style)

def _tp_section(V, eps_ref, fwd, fwd_note, peers, peer_note, cons_note, method, pe_rng, fmt, cons_feps_note):
    """Val 第 0 節（第 4–48 列）：0.1 DCF、0.2 Comparable、0.3 結論。列標籤依工作單逐字；B／C／D＝情境 A 順利／B 平平／C 不如預期。"""
    T = {}
    def tset(r, key, label, fs, nf, note=""):
        V.cell(r, 1, label); T[key] = r
        for c, f in zip("BCD", fs):
            if f is None: continue
            V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = nf
        if note: V[f"E{r}"] = note
    V.cell(4, 1, "0. 目標價").font = BOLD
    V.cell(5, 1, "0.1 DCF（股東權益現金流，FY2027–FY2032 明確期＋FY2032 後永續）").font = BOLD
    hdr(V, 6, ["項目", "A（順利）", "B（平平）", "C（不如預期）", "說明"])
    V.cell(7, 1, "情境 EPS（FY2027–FY2032）"); V["E7"] = "PL 頁各情境；FY2030 起為收斂法（PL 頁灰底）"
    for i, y in enumerate(YRS6):
        tset(8 + i, f"eps{y}", f"  FY{y}", [f"={eps_ref(s, y)}" for s in SC], "0.00")
    V.cell(14, 1, "股東現金流＝EPS ×（1 − tp_g ÷ tp_roe）")
    tset(15, "reinv", "  再投資率（tp_g ÷ tp_roe，上限 0.8）", ["=IF(tp_roe<=tp_g,0.8,MIN(tp_g/tp_roe,0.8))", None, None], "0.0%", "ROE＝In 頁 tp_roe；tp_roe ≤ tp_g 時取上限 0.8")
    for i, y in enumerate(YRS6):
        tset(16 + i, f"cf{y}", f"  FY{y}", [f"={c}{8 + i}*(1-$B$15)" for c in "BCD"], "0.00")
    tset(22, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=SUMPRODUCT({c}16:{c}21,1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}21*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6" for c in "BCD"], fmt,
         "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底，t＝1 對 FY2027")
    tset(23, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}22*(1+tp_r)" for c in "BCD"], fmt)
    tset(24, "dcftp", "DCF 目標價（情境加權）", ["=tp_wA*B23+tp_wB*C23+tp_wC*D23", None, None], fmt, "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁")
    V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
    hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
    assert 3 <= len(peers) <= 5, peers
    for i, (nm, tk, pe, dt, src) in enumerate(peers, 28):
        V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
        V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
    tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{27 + len(peers)})", None, None], "0.0", peer_note)
    tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）",
         ["=" + "+".join(f"tp_w{s}*(" + "+".join(f"{w}*{c}{8 + YRS6.index(y)}" for y, w in fwd) + ")" for s, c in zip(SC, "BCD")), None, None], "0.00", fwd_note)
    tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], fmt, "同業中位數 × 前瞻 EPS")
    V.cell(37, 1, "0.3 結論").font = BOLD
    hdr(V, 38, ["項目", "數值", "", "", "說明"])
    tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", ["=tp_w_dcf*B24+(1-tp_w_dcf)*B35", None, None], fmt, "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
    tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], fmt)
    tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], fmt, cons_note)
    tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px")
    tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
    tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", cons_feps_note)
    tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
    V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
    tset(46, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D23,"{fmt}")&"～"&TEXT(B23,"{fmt}")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
    tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）",
         [f"=IF(px/{c}9>MAX({pe_rng}),1,IF(px/{c}9<MIN({pe_rng}),0,PERCENTRANK({pe_rng},px/{c}9)))" for c in "BCD"], "0%",
         "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 6 節採用來源）的分位；高於十年最大值＝100%；只作檢查，不進目標價")
    V.cell(48, 1, "目標價方法"); V["B48"] = method
    for r_ in (24, 35, 39):
        V[f"B{r_}"].fill = KEY
    return T

def _fade_all(eps_f, nim10):
    """PL：三情境推導區塊與頂端摘要延伸到 FY2032；In 頁 fade_m 連到 PL 頁 FY2029 淨利率。nim10＝十年平均淨利率的名稱；None＝未找到，依工作單用 FY2029 × 0.8。"""
    _move_notes(PL)
    for s in SC:
        _fade(PL, PB[s], s, eps_f)
        for key in ("rev", "g", "nim", "ni", "eps", "epsg"):
            if (s, key) not in SUMR: continue
            for y in FADE:
                cc = PL[f"{FCX[y]}{SUMR[(s, key)]}"]; cc.value = f"={FCX[y]}{PB[s][key]}"
                cc.number_format = PL[f"G{SUMR[(s, key)]}"].number_format; cc.fill = FADEFILL
    nimr = {s: f"PL!$G${PB[s]['nim']}" for s in SC}
    IN.cell(INR["fade_mA"], 5, f"={nimr['A']}")
    IN.cell(INR["fade_mB"], 5, f"=({nimr['B']}+{nim10})/2" if nim10 else f"=({nimr['B']}+{nimr['B']}*0.8)/2")
    IN.cell(INR["fade_mC"], 5, f"={nim10}" if nim10 else f"={nimr['C']}*0.8")
    PL["A2"] = ("灰底＝FY2030–FY2032 收斂法，非驅動因子推導（上游市場層只到 2029）：營收年增由 FY2029 線性收斂到 fade_g（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt），"
                "淨利率由 FY2029 線性收斂到 fade_m（In 頁 K 節），FY2032 達到；股數依 sh_g")

def _rule_pe_range(V, ncols=1):
    """第 6 節十年倍數表（2016–2025 列）中採用來源的欄位範圍（PERCENTRANK 用；ncols＞1 時各來源合併成一個分布）。"""
    yr = [r for r in range(1, V.max_row + 1) if V.cell(r, 1).value in [str(y) for y in range(2016, 2026)]]
    yr = [r for r in yr if r > 50][:10]
    assert len(yr) == 10 and yr[-1] - yr[0] == 9, yr
    return f"$B${yr[0]}:${chr(65 + ncols)}${yr[-1]}"

_fade_all(lambda c, R: f"({c}{R['ni']}-{c}{R['pref']})/{c}{R['sh_']}", None)
_shift_rows(wb, "Val", 4, 47)
TPT = _tp_section(V, lambda s_, y: f"PL!{FCX[y]}{SUMR[(s_, 'eps')]}", [(2028, 'Val!$C$36'), (2029, 'Val!$D$36')],
    '目標時點起算的未來 12 個月：目標時點＝股價日＋12 個月（第 36 列，每週換價自動更新），FY2028（到 2028-06-30）與 FY2029 的權重按天數算',
    [('Fabrinet', 'FN', '=285.04/20.945', '2026-11-20', '前瞻 P/E＝收盤 ÷ 未來 12 個月共識 EPS 20.945（stockanalysis 統計頁 2026-12-24 的前瞻本益比 16.91 反推；第一季財報後）；全部個股共用同一張同業共識表；收盤：Yahoo Finance 日線，每週換價'), ('Applied Optoelectronics（列示，不納入中位數）', 'AAOI', '=32.93/3.4386', '2026-11-20', '前瞻 P/E＝收盤 ÷ 未來 12 個月共識 EPS 3.4386（stockanalysis 預測頁 2026-12-15；FY2026 0.7、FY2027 3.5 按月加權）。不納入中位數：營收只有本公司的零頭，獲利剛轉正、一年內每股盈餘要變五倍，倍數沒有參考性；全部個股共用同一張同業共識表；收盤：Yahoo Finance 日線，每週換價'), ('Ciena', 'CIEN', '=234.37/12.7414', '2026-11-20', '前瞻 P/E＝收盤 ÷ 未來 12 個月共識 EPS 12.7414（MarketScreener 2026-12-18 的 GAAP 共識加非 GAAP 調整差額；FY2027 11.95、FY2028 17.4 按月加權，12 月財報後，推導值）；全部個股共用同一張同業共識表；收盤：Yahoo Finance 日線，每週換價'), ('Corning', 'GLW', '=94.38/4.5244', '2026-11-20', '前瞻 P/E＝收盤 ÷ 未來 12 個月共識 EPS 4.5244（stockanalysis 預測頁 2026-11-30；FY2026 3.38、FY2027 4.55 按月加權，core 口徑）；全部個股共用同一張同業共識表；收盤：Yahoo Finance 日線，每週換價')],
    '美股光通訊同業（不放 A 股；中際旭創、新易盛另見各自模型）；AAOI 規模與獲利階段不可比，列示不納入；Lumentum 已簽換股合併，股價跟隨換股價值，剔除',
    'stockanalysis：27 位分析師平均 371.92（2026-11-17 更新）',
    'DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（EBIT＝non-GAAP 營業利益 − 股票薪酬），以 WACC 折現到 2026 年底（期中慣例；會計年度 6 月底結束，FY2027 只計 2027-01～06 半年），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 減淨負債與非控制權益 ÷ 稀釋股數，以 ke 推到 12 個月後（DCF 頁、tools/fcff_dcf.py）。Comparable：美股光通訊同業（Fabrinet、Ciena、Corning）前瞻 P/E 中位數 × 12 個月後前瞻 EPS（non-GAAP）。情境對應：顆數情境 A＝順利、B＝平平、C＝不如預期。',
    _rule_pe_range(V, 2), '#,##0.00',
    "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝In 頁 cons_feps")
# ---------------- v0.4：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = "DCF — 標準版（v0.4）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY(t)＝t−1 年 7 月～t 年 6 月，FY2027 只計 2027-01～06）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py"
DCFW["A2"] = ("EBIT＝non-GAAP 營業利益 − 股票薪酬（fc_sbc × 營收；規格：股票薪酬視為費用）。FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂法只有淨利）由淨利還原：營業利益＝（淨利 − nci）÷（1 − tx）＋ int_f（與 PL 同一稅率、利息口徑）。"
              "稅率＝non-GAAP 稅率 tx。折舊（不含收購無形資產攤銷）、資本支出、營運資金：近三年（FY2024–FY2026）占營收平均；資本支出 FY2028 起收斂到擴產前水準（In 頁 M2 節）。資產負債為 2026-09-30（10-Q），淨現金以 stub 期（第一年 FCFF × stub_frac）滾到評價日。")
FY_X = list(range(2027, 2033))
def _rev(s_, y):
    return f"PL!{FCX[y]}{PB[s_]['rev']}"
def _ebit(s_, y):
    oi = f"PL!{FCX[y]}{PB[s_]['op']}" if y <= 2029 else f"((PL!{FCX[y]}{PB[s_]['ni']}-nci)/(1-tx)+int_f)"
    return f"={oi}-fc_sbc*{_rev(s_, y)}"
DPATHS = [dict(name=s, label=f"情境 {s}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s] }）", rev={y: _rev(s, y) for y in FY_X}, rev0=_rev(s, 2026),
              ebit={y: _ebit(s, y) for y in FY_X}, tax={y: "tx" for y in FY_X}, ebit_note="non-GAAP 營業利益 − fc_sbc × 營收；FY2030 起營業利益＝（淨利 − nci）÷（1 − tx）＋ int_f") for s in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 0.5, title="三情境 FCFF 明細（US$B；FY2027＝2026-07～2027-06，評價日後只計 2027-01～06）", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="1.5529+0.2+0-4.0334-0.0142-0.3317",
                             nc_note="2026-09-30 資產負債表（US$B）：現金 1.5529＋短期投資 0.2 − 借款本金 4.0334 − 融資租賃 0.0142− 非控制權益 0.3317") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
_r1, _r2 = 5, max(TPT["dcftp"], 5 + FD.summary_rows(stub=True) - 1)   # 第二輪修正：stub 多兩列（用原空白列）
assert all(V.cell(_rr, _cc).value is None for _rr in range(TPT["dcftp"] + 1, _r2 + 1) for _cc in range(1, 8))            # 舊 0.1 節（第 5 列標題～第 24 列 DCF 目標價）整段改寫；0.2、0.3 節位置不動
assert V.cell(_r1, 1).value.startswith("0.1 DCF"), V.cell(_r1, 1).value
for _rr in range(_r1, _r2 + 1):
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert _r2 - _r1 + 1 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, _r1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", beta_note="自算 US 網通／光通訊產業 β 依 D/E 重新加槓桿")   # 第二輪修正：模組 v2 beta_note
for _k in [k for k in TPT if k.startswith(("eps", "cf")) or k in ("reinv", "dcfv")]:
    del TPT[_k]
TPT.update(dcftp=SDCF["dcf"], dcf12=SDCF["v12"])
V[f"B{TPT['dcftp']}"].fill = KEY
# Comparable 前瞻 EPS 與歷史分位檢查原本讀 0.1 節的 EPS 列（第 8–13 列，已改寫）；改為直接讀 PL 頁（同一儲存格來源，數值不變）
_epl = lambda s_, y: f"PL!{FCX[y]}{SUMR[(s_, 'eps')]}"
_fw = [(2028, 'Val!$C$36'), (2029, 'Val!$D$36')]
# 2026-12-25 第二輪：同業法時點＝股價日＋12 個月起算（自動）；AAOI 列示不納入
V["A36"] = "目標時點（股價日＋12 個月）；C＝FY2028 權重、D＝FY2029 權重"; V["B36"] = "=DATE(2026,11,20)+365"; V["B36"].number_format = "yyyy-mm-dd"
V["C36"] = "=MAX(0,MIN(1,(DATE(2028,6,30)-B36)/365))"; V["D36"] = "=1-C36"
for _c in "CD": V[f"{_c}36"].number_format = "0.0%"
V["E36"] = "目標時點到 2028-06-30 的天數 ÷ 365＝FY2028 權重，其餘為 FY2029；股價日過了 2027-06-30 之後要改接 FY2030"
for _q in range(40, V.max_row + 1):
    if str(V.cell(_q, 1).value or "").startswith("現價 ÷ 共識未來 12 月 EPS"): V.cell(_q, 2).value = "=px/(cons_eps27*C36+cons_eps28*D36)"
V.cell(TPT["pmed"], 2).value = "=MEDIAN(C28,C30:C31)"
V.cell(TPT["feps"], 2).value = "=" + "+".join(f"tp_w{s_}*(" + "+".join(f"{w}*{_epl(s_, y)}" for y, w in _fw) + ")" for s_ in SC)
_pe_rng = _rule_pe_range(V, 2)
for _c, s_ in zip("BCD", SC):
    V[f"{_c}{TPT['pr']}"] = f"=IF(px/{_epl(s_, 2028)}>MAX({_pe_rng}),1,IF(px/{_epl(s_, 2028)}<MIN({_pe_rng}),0,PERCENTRANK({_pe_rng},px/{_epl(s_, 2028)})))"
V.cell(TPT["tpw"], 2).value = f"=tp_w_dcf*B{SDCF['dcf']}+(1-tp_w_dcf)*B{TPT['comptp']}"
V.cell(TPT["band"], 2).value = f'=TEXT(D{SDCF["v12"]},"#,##0.00")&"～"&TEXT(B{SDCF["v12"]},"#,##0.00")'
_last = max(r for r in range(1, 40) if any(SE.cell(r, j).value is not None for j in range(1, 13)))
TPS0 = _last + 2
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${TPT['comptp']}", base_ref=f"Val!$B${TPT['tpw']}", beta_du="beta_du",
                     title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
assert _tvs[2] <= 40, _tvs
TPS_LAST = _tvs[1]
FD.yellow(IN, FD.JUDG + ("beta_u_med", "beta_du", "fc_sbc"))

# ---------------- v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 14:00、14:17；既有數值與儲存格位置不變） ----------------
_UPW = [r_ for r_ in range(1, 60) if V.cell(r_, 1).value == "上檔空間：加權目標價"]
assert _UPW == [42], _UPW
GR_ROW, RC_ROW = 49, 50   # 0.3 結論後的空白預留列（不移動其他列）
for _r in (GR_ROW, RC_ROW):
    assert all(V.cell(_r, _c).value is None for _c in range(1, V.max_column + 1)), _r
V.cell(GR_ROW, 1, "上檔空間級距")
V.cell(GR_ROW, 2, '=IF(B42>0.5,"大於 50%",IF(B42>0.25,"25%–50%",IF(B42>=0,"0%–25%",IF(B42>=-0.25,"0%～−25%",IF(B42>=-0.5,"−25%～−50%","小於 −50%")))))').number_format = "@"
V.cell(GR_ROW, 5, "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
V.cell(RC_ROW, 1, "投資建議")
V.cell(RC_ROW, 2, '=IF(B42>0.5,"強力買進",IF(B42>0.25,"買進",IF(B42>=-0.25,"中立",IF(B42>=-0.5,"放空","強力放空"))))').number_format = "@"
V.cell(RC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
OBS = [
       "目標價 US$373（DCF 216 與相對倍數調整後 Comparable 531 各半），比現價 209.17（2026-10-23）高 78.5%，級距 大於 50%。DCF 216 只比現價高 3.2%，上檔主要來自倍數：本模型 12 個月後前瞻 EPS 14.86 比共識前瞻 EPS 13.07 高 13.7%，美股光通訊同業前瞻 P/E 中位數 30.8 倍，而現價只隱含約 16 倍共識 FY2028 EPS；共識目標價 394.79 也比現價高 88.7%。",
       "v0.3 滾入 FY2027 Q1：營收 23.70 億美元（原指引中點 23.0 億，+3.1%）、DCC 19.52 億（年增 79%）、工業 4.19 億（季減 2.8%）、non-GAAP 毛利率 40.6%、EPS 2.09（指引 1.85–2.05）；Q2 指引營收 25.5–27.5 億、毛利率 40%–42%、EPS 2.28–2.48，公司預估 FY2027 同口徑營收年增逾 60%。CY2026 資料中心（份額校準基礎）43.5 → 46.2 億美元（+6.1%），FY2027 EPS（B）10.17 → 10.73、FY2028（B）13.46 → 14.06；加權目標價 357.8 → 373.4，上檔 +71.1% → +78.5%，強力買進不變。",
       "最敏感的仍是毛利率與份額：毛利率低案例 FY2028 EPS −17.4%、份額流失 −16.5%、AI 市場 ×0.8 −14.9%；情境 C FY2028 EPS 12.85，比情境 A 的 15.20 低 15.5%，DCF 價格帶 131～287。資料中心與通訊拆分公司仍未揭露（Q1 通訊沿用季增 5% 假設）。下一個檢驗點：FY2027 Q2 財報（約 2027-02 初）營收是否落在 25.5–27.5 億；模型 FY2027 B 隱含下半年營收 64.4 億（平均每季 32 億），比公司「FY2027 結束前首個 30 億美元季度」的說法積極。"
      ]   # 重點觀察（與 README.md 相同文字）
_n0 = RD.max_row
RD.cell(_n0 + 1, 1, "v0.2.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（Val 頁 0.3 結論加「上檔空間級距」「投資建議」兩列、README 頁加重點觀察三點；數值不變，既有儲存格位置不變）。")
RD.cell(_n0 + 2, 1, f'="投資建議："&Val!B{RC_ROW}&"（依上檔空間固定規則）"').font = BOLD
for _i, _t in enumerate(OBS, 1): RD.cell(_n0 + 2 + _i, 1, f"重點觀察 {_i}：" + _t)


# ---------------- 分部原則第 3 條（2026-10-28）：核對列與宣告（追加於工作表最後，不位移既有列，數值不變） ----------------
import os as _os2, sys as _sys2
_sys2.path.insert(0, _os2.path.join(_os2.path.dirname(_os2.path.dirname(_os2.path.abspath(__file__))), "tools", "segment_check"))
from addrow import add_check
add_check(Q, seg_rows=[5, 8], total_row=4, cols="BCDEFG", rnd=3, note="分部原則第 3 條（2026-10-28 追加）；分部宣告見 segments.json")
RD.cell(RD.max_row + 1, 1, "v0.2.3（2026-10-28）：分部原則重建（數值不變）。Q 頁最後追加核對列「檢查：分部合計 − 合併營收」；官方分部與子列宣告見 segments.json。")
if isinstance(RD.cell(1, 1).value, str): RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.2.2", "v0.2.3")

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# ---------------- v0.2.2（2026-10-26）：網通 CPO 三情境（同字母）；In 頁在現有最後一列之後新增，不移動既有列 ----------------
_ri = IN.max_row + 2
IN.cell(_ri, 1, "網通 CPO 三情境（v0.2.2；markets/network v0.2.3：A＝替代快、B＝平平、C＝慢；情境 A 為上方 A 節，B、C 為下列，各再乘同字母情境顆數係數）").font = BOLD; _ri += 1
for _kb, _lab, _kind in [('mpl', 'AI 可插拔光模組市場', 'mpl'), ('mcp', 'AI CPO 光學市場', 'mcp')]:
    for _s in ("B", "C"):
        for _j, _y in enumerate((26, 27, 28, 29)):
            _k = f"{_kb}{_s}_{_y}"
            IN.cell(_ri, 1, _k); IN.cell(_ri, 2, f"情境 {_s}：{_lab} CY20{_y}"); IN.cell(_ri, 3, "US$B")
            IN.cell(_ri, 5, NETS[(_kind, _s)][0][_j]).font = BLUE
            IN.cell(_ri, 7, "Derived"); IN.cell(_ri, 8, NETS[(_kind, _s)][1])
            IN.cell(_ri, 9, f"網通模型 CPO 情境 {_s}（技術替代屬行業情境，公司讀同字母）" if _y == 26 else "同上")
            wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_ri}"); _ri += 1
_n1 = RD.max_row
RD.cell(_n1 + 1, 1, 'v0.2.2（2026-10-26）：網通模型 v0.2.3 的 CPO 滲透改三情境（A＝替代快、B＝平平、C＝慢），本模型 A／B／C 改讀同字母的可插拔與 CPO 市場（In 頁末新增 B、C 兩組；情境 A 沿用 A 節 mpl_／mcp_，數值改為網通情境 A）；FY2027 起三情境不再相同。其他輸入不變。')
# ================= v0.3（2026-11-04）：滾入 FY2027 Q1 實績與 Q2 指引（工作單 brief_earn_20261104）；只改輸入，方法、情境結構、估值規則不變 =================
SQ1 = "公司 FY2027 Q1 新聞稿（8-K Ex.99.1，2026-11-04）"
q0 = Q.max_row + 2
Q.cell(q0, 1, "v0.3：FY2027 Q1（2026-07～09）實績明細與 Q2（2026-10～12）指引（十億美元；EPS 美元；股數十億股）").font = BOLD
hdr(Q, q0 + 1, ["項目", "Q1 實績（GAAP）", "Q1 實績（non-GAAP）", "Q2 指引低", "Q2 指引高", "原 Q1 指引中點", "v0.2.4 模型 Q1", "標記", "說明"])
QV = {}
def q3row(r, key, label, vals, fmt="#,##0.000", tag="Verified", note=""):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    Q.cell(r, 8, tag); Q.cell(r, 9, note); QV[key] = r
r = q0 + 2
q3row(r, "rev", "營收", {"B": "=q1_rev", "C": "=q1_rev", "D": 2.55, "E": 2.75, "F": 2.30, "G": 2.30}, tag="Verified／Interested-party（指引）", note=SQ1 + "；季增 15.9%、年增 49.9%（預估同口徑 56%）；接近原指引上緣 24 億"); r += 1
q3row(r, "dcc", "  資料中心與通訊（DCC）", {"B": "=q1_dcc", "C": "=q1_dcc", "G": 1.8695}, note="季增 20.8%、年增 79.1%；資料中心與通訊各自金額未揭露"); r += 1
q3row(r, "ind", "  工業", {"B": "=q1_ind", "C": "=q1_ind", "G": 0.4305}, note="季減 2.8%、年減 14.8%（去年同期含已出售事業）"); r += 1
q3row(r, "segchk", "  檢查：DCC＋工業 − 營收（應為 0）", {"B": f"=B{QV['dcc']}+B{QV['ind']}-B{QV['rev']}"}, tag="Derived"); r += 1
q3row(r, "gp", "毛利", {"B": 0.9278, "C": 0.9619, "G": 0.9315}, note="GAAP 39.1%、non-GAAP 40.6%（年增 184bp；公司稱定價優化與降本）"); r += 1
q3row(r, "gm", "毛利率", {"B": f"=B{QV['gp']}/B{QV['rev']}", "C": f"=C{QV['gp']}/C{QV['rev']}", "D": 0.40, "E": 0.42, "F": 0.405, "G": 0.405}, fmt="0.0%", tag="Derived／Interested-party（指引）", note="In 頁 gm_27 基準 41%（Assumed，未改）；公司目標 CY2028 底前單季逾 45%"); r += 1
q3row(r, "opx", "營業費用", {"B": "=0.9278-0.3779", "C": "=q1_opx", "D": 0.43, "E": 0.45, "F": 0.41, "G": 0.41}, tag="Verified／Interested-party（指引）", note="GAAP＝毛利 − 營業利益；non-GAAP 研發 226.7＋銷管 184.9 百萬"); r += 1
q3row(r, "op", "營業利益", {"B": 0.3779, "C": 0.5503, "G": 0.5215}, note="GAAP 15.9%、non-GAAP 23.2%"); r += 1
q3row(r, "int", "利息與其他淨支出", {"B": 0.0191, "C": 0.0330, "G": 0.0200}, note="利息支出 46.3 百萬；non-GAAP 0.033 億／季（年化 0.132）；模型 int_f 自 W3（2026-11-23）起＝Q1 實績 × 4（Derived；原 0.08 Assumed）"); r += 1
q3row(r, "tax", "所得稅", {"B": -0.0228, "C": 0.0983}, note="GAAP 為稅負抵減；non-GAAP 稅率 19%"); r += 1
q3row(r, "txr", "non-GAAP 稅率", {"C": f"=C{QV['tax']}/(C{QV['op']}-C{QV['int']})", "D": 0.18, "E": 0.20, "F": 0.19, "G": 0.19}, fmt="0.0%", tag="Derived／Interested-party（指引）"); r += 1
q3row(r, "ni", "歸屬 Coherent 淨利", {"B": 0.3847, "C": 0.4220, "G": 0.4093}, note="non-GAAP 含少數股權加回約 0.003 億"); r += 1
q3row(r, "sh", "稀釋股數", {"B": "=sh_q1", "C": "=sh_q1", "G": 0.2022}, fmt="0.0000"); r += 1
q3row(r, "eps", "稀釋 EPS", {"B": 1.90, "C": "=q1_eps", "D": 2.28, "E": 2.48, "F": 1.95, "G": 2.0241}, fmt="0.00", tag="Verified／Interested-party（指引）", note="原 Q1 指引 1.85–2.05；共識 1.93～1.97"); r += 1
q3row(r, "h1", "1H FY27 non-GAAP EPS（Q1 實績＋Q2 指引中點）", {"C": f"=C{QV['eps']}+(D{QV['eps']}+E{QV['eps']})/2"}, fmt="0.00", tag="Derived"); r += 1
q3row(r, "h1rev", "1H FY27 營收（Q1 實績＋Q2 指引中點）", {"C": f"=C{QV['rev']}+(D{QV['rev']}+E{QV['rev']})/2"}, tag="Derived", note="公司：FY2027 預估同口徑營收年增逾 60%；FY2027 底前首個 30 億美元季度、FY2028 首個 40 億美元季度"); r += 1
defname("h1_eps27", f"Q!$C${QV['h1']}"); defname("h1_rev27", f"Q!$C${QV['h1rev']}")
RC.cell(rr_ + 1, 1, "F. v0.3：FY2027 Q1 實績 vs 模型原估（v0.2.4）與公司指引").font = BOLD; rr_ += 2
hdr(RC, rr_, ["項目", "Q1 實績", "v0.2.4 模型 Q1（指引中點）", "差距", "v0.2.4 模型 FY2027（A／B／C）", "v0.3 模型 FY2027（A）", "v0.3（B）", "v0.3（C）", "來源", "說明"]); rr_ += 1
for lab, b, c, e, keyy, fmt, note in (
        ("營收（US$B）", "=q1_rev", 2.30, "10.92／10.95／10.96", "rev", "#,##0.000", "原指引 22–24 億；Q2 指引 25.5–27.5 億（v0.2.4 Q2 假設 24.78 億）"),
        ("non-GAAP 毛利率", "=q1_gm", 0.405, "41.0%／41.0%／41.0%", "gm", "0.0%", "原指引 39.5%–41.5%；Q2 指引 40%–42%"),
        ("non-GAAP EPS（US$）", "=q1_eps", 2.0241, "10.13／10.17／10.19", "eps", "0.00", "原指引 1.85–2.05（中點 1.95）；v0.2.4 模型 Q1 2.02；Q2 指引 2.28–2.48")):
    RC.cell(rr_, 1, lab)
    for col, v in (("B", b), ("C", c)):
        cc = RC[f"{col}{rr_}"]; cc.value = v; cc.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): cc.font = BLUE
    RC[f"D{rr_}"] = f"=B{rr_}-C{rr_}" if fmt == "0.0%" else f"=B{rr_}/C{rr_}-1"; RC[f"D{rr_}"].number_format = "0.0%"
    RC.cell(rr_, 5, e)
    for col, s_ in zip("FGH", SC):
        if keyy in PB[s_]:
            RC[f"{col}{rr_}"] = f"=PL!E{PB[s_][keyy]}"; RC[f"{col}{rr_}"].number_format = fmt
    RC.cell(rr_, 9, "公司 8-K（2026-08-12、2026-11-04）；v0.2.4 成品"); RC.cell(rr_, 10, note); rr_ += 1
RC.cell(rr_, 1, "v0.3 模型 FY2027 EPS（B）− 1H FY27（Q1 實績＋Q2 指引中點）＝隱含 2H EPS"); RC[f"B{rr_}"] = f"=PL!E{PB['B']['eps']}-h1_eps27"; RC[f"B{rr_}"].number_format = "0.00"; rr_ += 1
RC.cell(rr_, 1, "v0.3 模型 FY2027 營收（B）− 1H FY27 營收＝隱含 2H 營收（US$B；公司：Q4 前首個 30 億季度）"); RC[f"B{rr_}"] = f"=PL!E{PB['B']['rev']}-h1_rev27"; RC[f"B{rr_}"].number_format = "#,##0.000"; rr_ += 1
RC.cell(rr_, 1, "v0.3 模型 FY2027 營收年增（B；對 FY2026 公布值，含已出售事業）vs 公司 FY2027 預估同口徑年增逾 60%"); RC[f"B{rr_}"] = 0.60; RC[f"B{rr_}"].font = BLUE; RC[f"B{rr_}"].number_format = "0.0%"
RC[f"C{rr_}"] = f"=PL!E{PB['B']['rev']}/a26_rev-1"; RC[f"C{rr_}"].number_format = "0.0%"
RC.cell(rr_, 9, SQ1); RC.cell(rr_, 10, "口徑不同：公司為預估同口徑（排除已出售的 A&D、慕尼黑工具），基期較低；模型對公布值的年增偏低估"); rr_ += 1
SO.cell(SO.max_row + 1, 1, "公司：FY2027 Q1 新聞稿（公司 IR 頁；同 8-K Ex.99.1）"); SO.cell(SO.max_row, 2, IRQ1)
RD.cell(RD.max_row + 1, 1, "v0.3（2026-11-04）：滾入 FY2027 Q1 實績（營收 2,370.3 百萬美元：DCC 1,951.7、工業 418.6；non-GAAP 毛利率 40.6%、營業利益率 23.2%、EPS 2.09，GAAP 1.90）與 Q2 指引（營收 25.5–27.5 億、non-GAAP 毛利率 40%–42%、營業費用 4.3–4.5 億、稅率 18%–20%、EPS 2.28–2.48）。In 頁 q1_rev、q1_gm、q1_opx、q1_eps 改實績，新增 q1_dcc、q1_ind、sh_q1；q2_dg 改為使 Q2 營收等於指引中點的資料中心季增（Derived）。方法、情境結構與估值規則不變；股價沿用 2026-10-23 收盤。")
if isinstance(RD.cell(1, 1).value, str): RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.2.3", "v0.3").replace("2026-10-26", "2026-11-04")
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "cohr")
# 2026-12-25 第二輪：AAOI 不在同業中位數裡，歷史倍數係數也不納入（兩邊用同一份名單）；它 2019、2020 年度的倍數相同（資料停更），剔除後有效年數本來也不足
_rA = next(r for r in range(120, V.max_row + 1) if V.cell(r, 2).value == "AAOI" and V.cell(r, 3).value == "同業")
V.cell(_rA, 16).value = '=""'; V.cell(_rA, 17).value = "不納入（與同業中位數同一份名單；2019、2020 年度數值相同，資料停更）"
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.4", "2026-10-30")  # v0.2.4：In 頁版面（個股模型原則第 8 節；數值不變）

# ---------------- Wattonomics 錨定（決策 S37；Siliconomics v0.13）：In 頁最後三列（wta_27／28／29，數值取 SIL.WTA）＋Sens 頁新案例；既有儲存格不變 ----------------
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
def _wta_in(wb):
    from openpyxl.styles import Font as _F
    from openpyxl.workbook.defined_name import DefinedName as _DN
    ws = wb["In"]; r = ws.max_row + 2
    ws.cell(r, 1, "Z. Wattonomics 錨定係數（敏感度用；Siliconomics v0.13）").font = _F(bold=True); r += 1
    rows = []; SIL.wta_rows(lambda *a: rows.append(a))
    for a in rows:
        for j, v in enumerate(a, 1):
            if v is not None: ws.cell(r, j, v)
        ws.cell(r, 5).font = _F(color="0000FF")
        wb.defined_names[a[0]] = _DN(a[0], attr_text=f"In!$E${r}"); r += 1
_wta_in(wb)
def _wta_tp_t(SE, r0, ew, eb, T, fwd, fmt, dcf12="dcf12", feps="feps", tpw="tpw", yrs=range(2027, 2033), floor=False):
    """Wattonomics 錨定案例的單一路徑目標價（Sens 頁）：DCF 與 Val 第 0 節同式（股東現金流＝EPS ×（1 − MIN(tp_g ÷ tp_roe, 0.8)），
    FY2027–FY2032 明確期＋永續，×(1＋tp_r) 推到 12 個月後），Comparable＝tp_comp_adj × 本路徑前瞻 EPS ÷ 情境加權前瞻 EPS。
    ew／eb：年 → 儲存格（案例／情境 B）。回傳 {鍵: 儲存格}。"""
    from openpyxl.styles import Font as _F
    ys = list(yrs)
    # v0.4：DCF 改為標準版（FCFF＋WACC）：本路徑在 DCF 頁另寫一個明細區塊（tools/fcff_dcf.py，與三情境同式）
    _P = dict(name="W", label="Wattonomics 錨定（情境 B × wta；Sens 案例，未進基準）", rev={y: f"Sens!{FCX[y]}{SB_W['rev']}" for y in ys}, rev0=f"Sens!{FCX[2026]}{SB_W['rev']}",
              ebit={y: (f"=Sens!{FCX[y]}{SB_W['op']}" if y <= 2029 else f"=((Sens!{FCX[y]}{SB_W['ni']}-nci)/(1-tx)+int_f)") + f"-fc_sbc*Sens!{FCX[y]}{SB_W['rev']}" for y in ys},
              tax={y: "tx" for y in ys}, ebit_note="non-GAAP 營業利益 − fc_sbc × 營收；FY2030 起由淨利還原")
    RW = FD.write_detail(wb["DCF"], RD_["end"] + 1, [_P], ys, 0.5, title="Sens 案例路徑：Wattonomics 錨定（情境 B × wta）FCFF 明細", stub=True)
    for j, lab in enumerate(["目標價（單一路徑）", "Wattonomics 錨定", "情境 B", "基準（情境加權，Val 第 0 節）"]): SE.cell(r0, 1 + j, lab).font = _F(bold=True)
    R = {"dcf": r0 + 1, "fwd": r0 + 2, "comp": r0 + 3, "tp": r0 + 4, "chk": r0 + 5}
    SE.cell(R["dcf"], 1, "DCF 價值推到 12 個月後（標準版 FCFF＋WACC；×（1＋ke）^t_tgt）"); SE.cell(R["dcf"], 2, f"=DCF!$C${RW['paths']['W']['v12']}"); SE.cell(R["dcf"], 3, f"=DCF!$C${RD_['paths']['B']['v12']}"); SE.cell(R["dcf"], 4, f"=Val!B{T['dcftp']}")
    SE.cell(R["fwd"], 1, "12 個月後前瞻 EPS（權重同 Val 第 0 節）")
    SE.cell(R["fwd"], 2, "=" + "+".join(f"{w}*{ew(y)}" for y, w in fwd)); SE.cell(R["fwd"], 3, "=" + "+".join(f"{w}*{eb(y)}" for y, w in fwd)); SE.cell(R["fwd"], 4, f"=Val!B{T[feps]}")
    SE.cell(R["comp"], 1, "Comparable（相對倍數調整後；tp_comp_adj × 本路徑前瞻 EPS ÷ 情境加權前瞻 EPS）")
    for c in "BC": SE[f"{c}{R['comp']}"] = f"=tp_comp_adj*{c}{R['fwd']}/Val!B{T[feps]}"
    SE[f"D{R['comp']}"] = "=tp_comp_adj"
    SE.cell(R["tp"], 1, "目標價（tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable）")
    for c in "BC": SE[f"{c}{R['tp']}"] = f"=tp_w_dcf*{c}{R['dcf']}+(1-tp_w_dcf)*{c}{R['comp']}"
    SE[f"D{R['tp']}"] = f"=Val!B{T[tpw]}"
    for k in ("dcf", "fwd", "comp", "tp"):
        for c in "BCD": SE[f"{c}{R[k]}"].number_format = "#,##0.00" if k == "fwd" else fmt
    SE.cell(R["chk"], 1, "核對：情境 B 欄 DCF − Val 第 0.1 節情境 B 價值推到 12 個月後（應為 0）"); SE.cell(R["chk"], 3, f"=C{R['dcf']}-Val!C{T[dcf12]}").number_format = "0.000000"
    return {"tp_w": f"B{R['tp']}", "tp_b": f"C{R['tp']}", "tp_base": f"D{R['tp']}", "end": R["chk"]}
def _wta_table(SE, r0, cols, rows):
    """小表：cols＝[(欄名, fmt)]；rows＝[(名稱, [儲存格…])]，第一列＝基準、第二列＝情境 B；每個指標後接「相對基準」「相對情境 B」。"""
    from openpyxl.styles import Font as _F
    from openpyxl.utils import get_column_letter as _gl
    SE.cell(r0, 1, "案例").font = _F(bold=True)
    for j, (nm, fmt) in enumerate(cols):
        for k, t in enumerate((nm, "相對基準", "相對情境 B")): SE.cell(r0, 2 + 3 * j + k, t).font = _F(bold=True)
    for i, (nm, cells) in enumerate(rows):
        r = r0 + 1 + i; SE.cell(r, 1, nm)
        for j, (cell, (cn, fmt)) in enumerate(zip(cells, cols)):
            v, d1, d2 = (_gl(2 + 3 * j + k) for k in range(3))
            SE[f"{v}{r}"] = f"={cell}"; SE[f"{v}{r}"].number_format = fmt
            SE[f"{d1}{r}"] = f"={v}{r}/{v}${r0 + 1}-1"; SE[f"{d2}{r}"] = f"={v}{r}/{v}${r0 + 2}-1"
            SE[f"{d1}{r}"].number_format = SE[f"{d2}{r}"].number_format = "0.0%"
    return r0 + len(rows)
WTA_D = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
_w0 = SE.max_row + 3
SE.cell(_w0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
SE.cell(_w0 + 1, 1, WTA_NOTE)
SE.cell(_w0 + 2, 1, '做法：FY(t)＝t−1 年 7 月～t 年 6 月；模型以日曆年 AI 光學（第 A 節）× 上半年比重 hw 換成會計年度（既有換算）。日曆年 AI 可插拔光模組市場與 AI CPO 光學市場 CY2027 起 × wta（CY2027＝wta_27 … CY2029＝wta_29），經 hw 進 FY2027（CY2027 上半年部分）起；CY2026 校準份額不變；通訊、工業不乘。FY2030–FY2032 沿用 PL 收斂法（營收年增收斂到 fade_gB；淨利率收斂目標＝（本案例 FY2029 淨利率＋FY2029 × 0.8）÷ 2，與 In 頁 fade_mB 同規則）。')
_t0 = _w0 + 4
SB_W = engine(SE, _t0 + 6, "案例區塊：Wattonomics 錨定（情境 B × wta）", scn="B", wta=WTA_D)
for _r in range(_t0 + 6, SB_W["end"]):   # 說明欄移到 K，讓出 H–J 給收斂年度（同 PL 頁 _move_notes）
    _c = SE.cell(_r, 8)
    if _c.value is None: continue
    SE.cell(_r, 11, _c.value); _c.value = None
    if SE.cell(_r, 1).value == "項目":
        for _j, _y in zip((8, 9, 10), FADE): SE.cell(_r, _j, f"FY{_y}（收斂）").font = BOLD
_fade(SE, SB_W, "B", lambda c, R: f"({c}{R['ni']}-{c}{R['pref']})/{c}{R['sh_']}")
for _y in FADE:
    _c = SE[f"{FCX[_y]}{SB_W['nim']}"]; assert "fade_mB" in _c.value; _c.value = _c.value.replace("fade_mB", '(($G{n}+$G{n}*0.8)/2)'.format(n=SB_W['nim']))
_ew = lambda y: f"{FCX[y]}{SB_W['eps']}"; _eb = lambda y: f"PL!{FCX[y]}{SUMR[('B', 'eps')]}"
_W = _wta_tp_t(SE, SB_W["end"] + 1, _ew, _eb, TPT, [(2028, 'Val!$C$36'), (2029, 'Val!$D$36')], '#,##0.00', floor=False)
_e = lambda s_, y: f"PL!{FCX[y]}{SUMR[(s_, 'eps')]}"
_wta_table(SE, _t0, [("FY2027 EPS", '0.00'), ("FY2028 EPS", '0.00'), ("目標價", '#,##0.00')],
           [("基準（Sens 主表基準＝情境 A；目標價＝情境加權）", [_e("A", 2027), _e("A", 2028), _W["tp_base"]]),
            ("情境 B（案例底）", [_e("B", 2027), _e("B", 2028), _W["tp_b"]]),
            ("Wattonomics 錨定（情境 B × wta）", [_ew(2027), _ew(2028), _W["tp_w"]])])
# ---------------- v0.3（2026-11-04）：FY2027 Q1 新增實績輸入（In 頁最後追加，不位移既有列；Q 頁 F 欄讀取） ----------------
_ri = IN.max_row + 2
IN.cell(_ri, 1, "v0.3：FY2027 Q1 分部營收與股數實績（8-K，2026-11-04；Q 頁 F 欄）").font = BOLD; _ri += 1
for _k, _lab, _u, _v, _s1, _s2 in (
        ("q1_dcc", "FY2027 Q1 資料中心與通訊（DCC）營收（實績）", "US$B", 1.9517, "公司 FY2027 Q1 新聞稿（8-K Ex.99.1，2026-11-04；網址見 Sources）：1,951.7 百萬美元（季增 20.8%、年增 79.1%）", "資料中心與通訊各自金額：未揭露（法說會拆分：未找到）"),
        ("q1_ind", "FY2027 Q1 工業營收（實績）", "US$B", 0.4186, PRQ1 + "：418.6 百萬美元（季減 2.8%）", IRQ1 + "：同值"),
        ("sh_q1", "FY2027 Q1 non-GAAP 稀釋股數（實績）", "十億股", 0.2020, PRQ1 + "：202.0 百萬股", "Q 頁 F 欄用；PL 頁 FY2027 股數仍為 sh_q4 ×（1＋sh_g）（方法不變）")):
    IN.cell(_ri, 1, _k); IN.cell(_ri, 2, _lab); IN.cell(_ri, 3, _u)
    IN.cell(_ri, 5, _v).font = BLUE; IN.cell(_ri, 7, "Verified"); IN.cell(_ri, 8, _s1); IN.cell(_ri, 9, _s2)
    wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_ri}"); _ri += 1

# ---------------- v0.3.1（2026-11-05）：只改展示層——README 頁「展示層」與「命題回覆」兩段（個股 HTML 版面規格 v1.0；公式帶數字，原列保留） ----------------
RD["A1"] = "Coherent（COHR，NYSE）收支與估值模型 v0.4.4（AI 半導體 Project：網通次產業內複製——光模組，樣板中際旭創）　2026-11-06；v0.4.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守；v0.4.3：第三輪修正（現價與同業報價統一 2026-11-04、同業剔除 Lumentum、README 舊重點觀察刪除、情境名稱統一）；v0.4.2：換用共用模組 tools/fcff_dcf.py v2（淨現金由資產負債表日 2026-09-30 以 stub 期滾到評價日、β 敏感度 β_u ± 0.3）；v0.4.1：β 改用自算產業 β（US 網通／光通訊；Andy 2026-11-05 22:55），其他不變；v0.3.1 只改展示層（README 頁新增展示層與命題回覆兩段、HTML 改用個股 HTML 版面規格 v1.0）；v0.4 模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
def _lr(ws, prefix, col=1):
    """A 欄（或指定欄）以 prefix 開頭的第一列。"""
    return next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, col).value or "").startswith(prefix))
_ik = lambda k: next(r for r in range(1, IN.max_row + 1) if IN.cell(r, 1).value == k)
_V = {k: _lr(V, p) for k, p in (("tp", "目標價（DCF 與 Comparable 加權）"), ("dcf", "DCF 目標價（情境加權）"), ("comp", "Comparable 目標價"),
                                ("compadj", "Comparable 目標價（相對倍數調整後）"), ("up", "上檔空間：加權目標價"), ("upc", "上檔空間：Comparable"),
                                ("rec", "投資建議"), ("px", "現價（"), ("pe28", "現價 ÷ FY2028 EPS（模型）"), ("med", "同業前瞻 P/E 中位數"),
                                ("fwd", "12 個月後的前瞻 EPS（情境加權）"), ("epsgap", "與市場共識目標價的差距：EPS 因素"), ("coef", "相對倍數調整係數"),
                                ("hi", "現價 ÷ 52 週高點"), ("q4", "4. 核心問題"), ("curpe", "現價 ÷ 共識未來 12 月 EPS"), ("tvsh", "  其中：終值現值占 EV"), ("mult", "  隱含終值 EV／EBITDA"))}
_v = lambda k, c="B": f"Val!{c}{_V[k]}"
_q = lambda i, c: f"Val!{c}{_V['q4'] + 1 + i}"   # 第 4 節：i＝1 起為假設倍數各列
_S = {k: _lr(SE, p) for k, p in (("sh", "份額流失（低）"), ("shh", "份額大增（高）"), ("px", "降價快於模型"), ("gm", "毛利率 低"), ("mkt", "AI 市場 ×0.8"),
                                ("scC", "顆數情境 C"), ("wdcf", "DCF 權重 0.3／0.7"), ("swacc", "WACC ±1pt"), ("sbeta", "β 低／高"))}
_s = lambda k, c: f"Sens!{c}{_S[k]}"
_pl = lambda s, k, y: f"PL!{FC[y]}{PB[s][k]}"
_u_sh = _lr(UN, "Coherent 可插拔有效份額")
_P = lambda x: f'TEXT({x},"+0.0%;-0.0%")'
_N = lambda x, f="0.00": f'TEXT({x},"{f}")'
_in = lambda c, k, f="0.00": _N(f"In!{c}{_ik(k)}", f)
_r = RD.max_row + 2
RD.cell(_r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；A3、A4、重點觀察原列保留）").font = BOLD; _r += 1
RD.cell(_r, 1, "命題：Coherent 的資料中心營收取決於 AI 光模組市場、Coherent 的有效份額（光模組加自製雷射與元件）與單價；FY2027 訂單已近滿載而股價大跌，問題是份額、單價與毛利率能否撐到 FY2028。三個問題如下。"); _r += 1
RD.cell(_r, 1, "命題 1｜份額撐不撐得住：面對新易盛、中際旭創，Coherent 在 AI 可插拔光模組的有效份額若不升反降，FY2028 EPS 會少多少。"); _r += 1
RD.cell(_r, 1, "命題 2｜單價與毛利率：光模組降價、光模組占比上升壓低毛利率時，FY2028 EPS 會少多少。"); _r += 1
RD.cell(_r, 1, f'="命題 3｜現價隱含什麼：股價比 52 週高點低 "&{_N(f"-{_v('hi')}", "0%")}&"，市場隱含的 FY2028 EPS 要多低才說得通；每股值多少。"'); _r += 1
RD.cell(_r, 1, f'="重點 1｜合理價值"&IF({_v("up")}<0,"低於","高於")&"現價，投資建議"&{_v("rec")}&"：加權目標價每股約 "&{_N(_v("tp"))}&" 美元（DCF "&{_N(_v("dcf"))}&"、Comparable 經相對倍數調整後 "&{_N(_v("compadj"))}&"，各占一半），相對現價 "&{_N(_v("px"))}&" 為 "&{_P(_v("up"))}&"。只看同業倍數、不做相對倍數調整的 Comparable 目標價是 "&{_N(_v("comp"))}&"（"&{_P(_v("upc"))}&"），這個數不進加權目標價。"'); _r += 1
_upa = f"({_v('tp')}-px)"   # 加權上檔（美元）
_sh = lambda num: _N(f"({num})/{_upa}", "0%")   # 占加權上檔比例
_e28 = lambda c: f"PL!{FC[2028]}{SUMR[({'B': 'A', 'C': 'B', 'D': 'C'}[c], 'eps')]}"   # PL 頁 FY2028 EPS（B＝A、C＝B、D＝C 情境；v0.4 起 Val 0.1 節不再列 EPS）
_e28w = f"(tp_wA*{_e28('B')}+tp_wB*{_e28('C')}+tp_wC*{_e28('D')})"
RD.cell(_r, 1, f'="重點 2｜兩種方法"&IF(({_v('compadj')}-px)*({_v('dcf')}-px)<0,"方向相反，評等是平均的結果","方向相同")&"，Comparable 內"&IF(ABS({_v("med")}/{_v("curpe")}-1)>ABS({_v("epsgap")}),"倍數差大於盈餘差","盈餘差大於倍數差")&"：加權目標價比現價"&IF({_upa}<0,"低 ","高 ")&{_N(f"ABS({_upa})")}&" 美元，其中 Comparable 貢獻 "&{_N(f"(1-tp_w_dcf)*({_v('compadj')}-px)", "+0.0;-0.0")}&" 美元（未調整的同業倍數法 "&{_N(f"(1-tp_w_dcf)*({_v('comp')}-px)", "+0.0;-0.0")}&"、相對倍數調整 ×"&{_N(_v("coef"), "0.00")}&" "&{_N(f"(1-tp_w_dcf)*({_v('compadj')}-{_v('comp')})", "+0.0;-0.0")}&"），DCF 貢獻 "&{_N(f"tp_w_dcf*({_v('dcf')}-px)", "+0.0;-0.0")}&" 美元（標準版 DCF 每股 "&{_N(_v("dcf"))}&" 美元，相對現價 "&{_P(_v("dcf") + "/" + _v("px") + "-1")}&"；WACC "&{_N("wacc", "0.0%")}&"＝rf "&{_N("rf", "0.0%")}&" ＋ β "&{_N("beta", "0.00")}&" × ERP "&{_N("erp", "0%")}&"，β 取自算 US 網通／光通訊產業 β（同業中位數 Blume 調整後依 D/E 重新加槓桿），ERP 與 RONIC＝WACC 為假設；擴產期資本支出高，終值現值占情境 B 企業價值 "&{_N(_v("tvsh", "C"), "0%")}&"）。Comparable 內部用同一時間窗拆：倍數差——美股光通訊同業前瞻 P/E 中位數 "&{_N(_v("med"), "0.0")}&" 倍，比 Coherent 目前的前瞻 P/E "&{_N(_v("curpe"), "0.0")}&" 倍（現價 ÷ 共識未來 12 月 EPS）差 "&{_N(_v("med") + "/" + _v("curpe") + "-1", "+0.0%;-0.0%")}&"；盈餘差——本模型 12 個月後的前瞻 EPS "&{_N(_v("fwd"))}&" 比共識 "&{_N("cons_feps")}&" 高 "&{_N(_v("epsgap"), "0.0%")}&"，但共識是 FY2028、本模型的時間窗晚 4 個月，同一會計年度 FY2028 比只高 "&{_N(_e28w + "/cons_eps28-1", "0.0%")}&"（情境加權 "&{_N(_e28w)}&"；情境 A／B／C "&{_N(_e28("B"))}&"／"&{_N(_e28("C"))}&"／"&{_N(_e28("D"))}&"；低於共識的情境："&IF(AND({_e28("B")}>=cons_eps28,{_e28("C")}>=cons_eps28,{_e28("D")}>=cons_eps28),"無",IF({_e28("B")}<cons_eps28,"A ","")&IF({_e28("C")}<cons_eps28,"B ","")&IF({_e28("D")}<cons_eps28,"C",""))&"），且本模型 EPS 建立在份額上升、毛利率路徑等假設（Assumed）上。其餘是 12 個月目標價本來就含的 EPS 往後滾（共識 FY2028 EPS 比共識未來 12 月 EPS 高 "&{_N("cons_eps28/(cons_eps27*9/12+cons_eps28*3/12)-1", "0.0%")}&"）。"'); _r += 1
RD.cell(_r, 1, f'="重點 3｜EPS 最敏感的是毛利率、份額與 AI 市場：以情境 A 為基準一次改一個輸入，FY2028 EPS 在毛利率低案例變動 "&{_P(_s("gm", "L"))}&"、份額流失 "&{_P(_s("sh", "L"))}&"、AI 市場 ×0.8 "&{_P(_s("mkt", "L"))}&"、降價快於模型 "&{_P(_s("px", "L"))}&"；顆數情境 C 為 "&{_P(_s("scC", "L"))}&"。目標價參數（以情境加權目標價為基準，一次動一個）：DCF 權重 0.3／0.7 時加權目標價 "&{_N(_s("wdcf", "C"))}&"／"&{_N(_s("wdcf", "E"))}&"（"&{_P(_s("wdcf", "D"))}&"／"&{_P(_s("wdcf", "F"))}&"）；DCF 參數中 WACC ±1pt 為 "&{_P(_s("swacc", "D"))}&"／"&{_P(_s("swacc", "F"))}&"、β 低／高 "&{_P(_s("sbeta", "D"))}&"／"&{_P(_s("sbeta", "F"))}&"。"&IF(MAX({_v("tvsh")},{_v("tvsh", "C")},{_v("tvsh", "D")})>0.8,"注意：有情境終值現值占企業價值超過 80%（A／B／C "&{_N(_v("tvsh"), "0%")}&"／"&{_N(_v("tvsh", "C"), "0%")}&"／"&{_N(_v("tvsh", "D"), "0%")}&"）。","三情境終值現值占企業價值 "&{_N(_v("tvsh"), "0%")}&"／"&{_N(_v("tvsh", "C"), "0%")}&"／"&{_N(_v("tvsh", "D"), "0%")}&"，皆未超過 80%。")'); _r += 1
_r += 1
RD.cell(_r, 1, "命題回覆（HTML 用；依本模型計算回答開頭三個命題）").font = BOLD; _r += 1
RD.cell(_r, 1, f'="份額撐不撐得住？答：基準本身假設份額上升，這是假設不是結論。基準的份額相對值（相對 CY2026）為 "&{_in("E", "rel_27")}&"／"&{_in("E", "rel_28")}&"／"&{_in("E", "rel_29")}&"（CY2027／28／29，Assumed，依據是磷化銦產能擴充），情境 A 的有效份額由 CY2026 的 "&{_N(f"Units!C{_u_sh}", "0.0%")}&" 升到 CY2028 的 "&{_N(f"Units!E{_u_sh}", "0.0%")}&"。若改為 "&{_in("D", "rel_27")}&"／"&{_in("D", "rel_28")}&"／"&{_in("D", "rel_29")}&" 的份額流失測試案例，FY2027 EPS 變動 "&{_P(_s("sh", "G"))}&"、FY2028 EPS 變動 "&{_P(_s("sh", "L"))}&"；份額大增案例 FY2028 EPS 變動 "&{_P(_s("shh", "L"))}&"。"'); _r += 1
RD.cell(_r, 1, f'="單價與毛利率的影響多大？答：毛利率比單價更關鍵。基準 non-GAAP 毛利率 FY2027／28／29 為 "&{_in("E", "gm_27", "0.0%")}&"／"&{_in("E", "gm_28", "0.0%")}&"／"&{_in("E", "gm_29", "0.0%")}&"（Assumed；FY2027 第一季實績 "&{_N("q1_gm", "0.0%")}&"）；降到 "&{_in("D", "gm_27", "0.0%")}&"／"&{_in("D", "gm_28", "0.0%")}&"／"&{_in("D", "gm_29", "0.0%")}&" 的測試案例，FY2028 EPS 變動 "&{_P(_s("gm", "L"))}&"。單價係數降為 "&{_in("D", "pxr_27")}&"／"&{_in("D", "pxr_28")}&"／"&{_in("D", "pxr_29")}&" 時 FY2028 EPS 變動 "&{_P(_s("px", "L"))}&"。"'); _r += 1
RD.cell(_r, 1, f'="現價隱含什麼、每股值多少？答：現價是本模型 FY2028 EPS 的 "&{_N(_v("pe28"), "0.0")}&" 倍（情境 A）。若市場給 "&{_N(_q(2, "A"), "0")}&" 倍，隱含 FY2028 EPS "&{_N(_q(2, "B"))}&"，比模型情境 A 的 "&{_N(_q(2, "C"))}&" 低 "&{_N(f"-{_q(2, 'D')}", "0%")}&"、比情境 B 的 "&{_N(_e28("C"))}&" 低 "&{_N(f"1-{_q(2, 'B')}/{_e28('C')}", "0%")}&"、比情境 C 的 "&{_N(_q(2, "E"))}&" 高 "&{_N(_q(2, "F"), "0%")}&"；若市場用十年 P/E 25 分位（見頂倍數 "&{_N(_q(4, "A"), "0.0")}&" 倍；GAAP 落後倍數套在 non-GAAP EPS 上，偏寬鬆）評價，現價只需要 FY2028 EPS "&{_N(_q(4, "B"))}&" 就站得住，比情境 A 低 "&{_N(f"-{_q(4, 'D')}", "0%")}&"；Sens 頁以情境 A 為基準、一次改一個輸入的不利案例中，FY2028 EPS 最低也有 "&{_N(f"MIN(Sens!K{_S['sh']}:K{_S['scC']})")}&"。依本模型每股約 "&{_N(_v("tp"))}&" 美元（加權目標價；DCF "&{_N(_v("dcf"))}&"、Comparable 經相對倍數調整後 "&{_N(_v("compadj"))}&" 各半），相對現價 "&{_P(_v("up"))}&"，投資建議"&{_v("rec")}&"；只看 DCF 則相對現價 "&{_P(_v("dcf") + "/" + _v("px") + "-1")}&"。"'); _r += 1
_r += 1
RD.cell(_r, 1, "本版要點與版本沿革（HTML 附錄用）").font = BOLD; _r += 1
RD.cell(_r, 1, "v0.4.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"); _r += 1   # px1105（2026-11-06）
RD.cell(_r, 1, f'="v0.4.3（2026-11-06）：第三輪修正（合併前）。(1) 現價與 Comparable 同業報價統一為 2026-11-04 收盤（Yahoo Finance 日線收盤）：現價 209.17（10-23）→ "&TEXT(px,"0.00")&"；同業前瞻 P/E＝頁面前瞻 P/E × 11-04 收盤 ÷ 頁面價格（共識 EPS 不變）；Lumentum 已與 Marvell 簽換股合併協議（股價跟隨換股價值），自同業組（Comparable 與相對倍數調整）剔除，中位數 30.77 → "&TEXT({_v("med")},"0.00")&"、相對倍數調整係數 1.16 → "&TEXT(rm_factor,"0.00")&"。(2) README 頁舊「重點觀察」刪除（舊 DCF 價格帶、373、+78.5% 等調整前數字）。(3) 情境驅動對照收斂法列名改中性、百分比格式；情境名稱統一 A（順利）／B（平平）／C（不如預期）；Val「上檔空間級距」註明六級只供分組；HTML DCF 彙總主表直接顯示 stub 兩列，橫幅標明美元。Stub 期 FCFF 維持含 stub 期的會計年度 FY2027（2026-07～2027-06）× stub_frac。DCF 目標價 115.77 → "&TEXT(Val!B{SDCF["dcf"]},"0.00")&"、加權目標價 323.32 → "&TEXT(Val!B{TPT["tpw"]},"0.00")&"（上檔 "&TEXT({_v("up")},"+0.0%;-0.0%")&"，"&{_v("rec")}&"）。"'); _r += 1
RD.cell(_r, 1, 'v0.4.2（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正，Andy 2026-11-05 23:16 定案）。(1) Stub 期：資產負債表日 2026-09-30（10-Q）與評價日 2026-12-31 不同，淨現金滾到評價日＝資產負債表淨現金與投資 -2.940＋stub 期 FCFF（各情境 FY2027 FCFF × stub_frac 0.252 年；情境 B 0.060）− 已宣告股利／買回 0＝-2.880（US$B）。(2) β 敏感度改 β_u ± 0.3 各自重新加槓桿。(3) ke 說明格改由模組參數 beta_note 提供；In 頁 M2 標題不寫版號。DCF 目標價 115.43 → 115.77、加權目標價 323.16 → 323.32（上檔 +54.6%，強力買進）。資本支出、折舊：PL 沒有逐年資本支出排程，維持占營收比例（資本支出 FY2028 起收斂到擴產前水準）。美國公司不加「美元口徑折現」案例（＝基準）。'); _r += 1   # 上一版原文（定值）
RD.cell(_r, 1, '="v0.4.1（2026-11-05）：β 改用自算產業 β（Andy 2026-11-05 22:55）：US 網通／光通訊同業 7 家（ANET、CSCO、CIEN、COHR、LITE、FN、AAOI）無槓桿 β 中位數 "&TEXT(beta_u_med,"0.00")&"（Yahoo Finance 月報酬 2021-11～2026-10 對 S&P 500 迴歸，Hamada 去槓桿、現金修正），Blume 調整後 "&TEXT(beta_u,"0.000")&"，依市值 D/E 重新加槓桿 β＝"&TEXT(beta,"0.000")&"，WACC "&TEXT(wacc,"0.00%")&"；取代 Damodaran 美國 Electronics (General) 0.94。β 低／高案例改為中位數 × 0.8 再 Blume／中位數未調整。評價日維持 2026-12-31。其他輸入不變。"'); _r += 1
RD.cell(_r, 1, "v0.4（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md v1.0）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（EBIT＝non-GAAP 營業利益 − 股票薪酬），以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf 5.00%、β＝Damodaran 美國 Electronics (General) 現金修正無槓桿 β 0.94 依市值 D/E 重新加槓桿、ERP 5%、CRP 0；kd 約 5.1%），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 減淨負債與非控制權益 ÷ 稀釋股數，以 ke 推到 12 個月後。會計年度 6 月底結束：評價日 2026-12-31 後 FY2027 只計半年（舊法以整年計，偏高估）。新增 DCF 頁（共用模組 tools/fcff_dcf.py），Val 0.1 節改為 WACC 與 DCF 彙總，Sens 目標價參數改為十個標準案例；刪除 tp_r、tp_roe，tp_g 只留給收斂法。PL、Comparable、情境權重不變。"); _r += 1
RD.cell(_r, 1, "v0.3.1（2026-11-05）：只改展示層——README 頁新增「展示層」「命題回覆」兩段（公式帶數字），HTML 改用個股 HTML 版面規格 v1.0（tools/company_html/relayout.py）；README 以外逐格與 v0.3 相同。"); _r += 1
SO.cell(SO.max_row + 1, 1, "[Analogy] v0.4 標準版 DCF（v0.4.1 起不再使用）：Damodaran Betas by Sector（US、Global，2026 年 1 月）Electronics (General) 現金修正無槓桿 β 0.94（US）、1.57（Global）"); SO.cell(SO.max_row, 2, "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/Betas.html；https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/BetasGlobal.html")
SO.cell(SO.max_row + 1, 1, "[Verified] v0.4 標準版 DCF：10-Q 2026-09-30 資產負債與 10-K FY2024–FY2026 折舊、無形資產攤銷、資本支出、營運資金科目、股票薪酬（SEC XBRL companyfacts）；美國 10 年期公債 2026-10-23 5.00%"); SO.cell(SO.max_row, 2, "https://data.sec.gov/api/xbrl/companyfacts/CIK0000820318.json；https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610")
SO.cell(SO.max_row + 1, 1, "[Derived] 自算產業 β（Andy 2026-11-05 22:55）：US 網通／光通訊同業 7 家（ANET、CSCO、CIEN、COHR、LITE、FN、AAOI）Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，對 S&P 500 ^GSPC 迴歸；Hamada 去槓桿、現金修正，中位數 1.67；Blume 調整 0.67β＋0.33＝1.449"); SO.cell(SO.max_row, 2, "https://finance.yahoo.com（chart API 月資料；2026-11-05 讀取）")
# ---------------- 第三輪修正後處理（本資料夾 r3_post.py：只改標籤、格式與 README 舊文） ----------------
import r3_post  # noqa: E402
print(r3_post.apply(wb, stub_note='="資產負債表日 "&bs_date&"；stub FCFF＝含 stub 期的會計年度 FY2027（2026-07～2027-06）FCFF × stub_frac "&TEXT(stub_frac,"0.000")&" 年"',
                    stub_src="stub FCFF＝含 stub 期的會計年度 FY2027（2026-07～2027-06）FCFF × 本值（年度比例）",
                    readme_repl=[("（2026-10-23）", "（2026-11-20）")]))
# px1105（2026-11-06）：情境名稱改回樂觀／基準／保守、舊版沿革列固定文字（本資料夾 px1105_post.py）
import px1105_post  # noqa: E402
print(px1105_post.apply(wb))
# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 cohr/coord_alt.json）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR and not OVR:
    # v0.4.5（2026-11-14）：個股 HTML 版面規格 v1.3、三層協調（讀取層級、C0 實績）、兩讀數（cohr/v045_post.py；只新增頁與列，既有數值格不變）
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v045_post  # noqa: E402
    print(v045_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR))
    COORD.stamp(wb, "v0.4.4", "v0.4.5", "2026-11-14")
# v0.4.6（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）——README A1 版號與本版說明
_a1 = wb["README"]["A1"].value; _h, _t = _a1.split("；", 1)
import re as _re
assert _re.search(r"v0\.4\.[456]", _h)
wb["README"]["A1"] = _re.sub(r"v0\.4\.[4567]", "v0.4.9", _h, count=1) + "；v0.4.9（2026-12-05）：借款由帳面 4.0006 改本金 4.0334（Gemini G-A01 第 14 批）；v0.4.7（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120；只換價格，共識 EPS 與模型假設不變）；v0.4.8（2026-11-24）：全年利息與其他淨支出假設改為 FY2027 Q1 實績 × 4（外部稽核優化 W3；會改值，現價與同業報價不變）；" + _t
# v0.5（2026-12-25）：對齊公司第一季法說的指引與實際資本支出（見 README.md v0.5）
if _CR and not OVR:
    sys.path.insert(0, os.path.join(ROOT, "tools")); import ver_note as _vn
    print(_vn.apply(wb, prev="v0.4.9", ver="v0.5", built="2026-12-25", note="兩個方向都改：(1) 份額相對值 1.10／1.15／1.15 → 1.16／1.20／1.20，使 FY2027 營收約 112 億美元（公司：全年同口徑年增逾 60%）；(2) 通訊 FY2027 年增 20% → 36.4%；(3) CPO 改取「市場 × 份額」與公司說法（PhotonLink 與五年長約的一部分，日曆年 2027／2028／2029 為 0.6／2.0／3.0 十億美元）較大者；(4) 毛利率 FY2028／FY2029 42／42% → 42.5／44%；(5) 資本支出占營收 10.1% → 27.7%（第一季 7.76 億美元 × 4），長期折舊 4.5% → 6.0%；(6) 同業改用財報後的共用共識，AAOI 規模與獲利階段不可比、列示不納入中位數；(7) 同業法改用股價日＋12 個月起算的未來 12 個月盈餘；(8) 營業租賃不再重複扣；(9) 上游改 Siliconomics v0.25。現行目標價與評等見 Val 頁", short="對齊公司指引、長約與實際資本支出"))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "cohr")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("COHR_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK_ROW, "SENSN": SENS_N, "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE,
               "VAL": VAL, "IMPL": {str(k): v for k, v in IMPL.items()}, "READ": READ_ROW, "RCR": RCR, "RC_LAST": RC_LAST, "INROW": INROW, "RULE": rule_rows},
              open(os.environ["COHR_ROWMAP"], "w"), ensure_ascii=False, indent=1)
