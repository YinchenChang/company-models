# 光寶科（2301.TW）個股模型 v0.2（AI 半導體 Project：電源與散熱次產業；AI 伺服器電源 PSU、電源櫃、BBU）
# 用法：python3 liteon/build_liteon.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；AI 電源市場以美元計、以匯率 fx 換算；EPS：新台幣。
# 口徑：歸屬母公司淨利（IFRS）。樣板：delta/（台達電：部署 GW × 每 kW 電源內容 × 份額）。
# 每 kW 電源內容口徑與台達電一致：唯讀 delta/dist 的 In 頁 pkw（本專案 AI 電源內容權威在台達電模型）；Units、Recon 頁核對光寶＋台達電份額合計。
# 情境與行業一致（Andy 2026-10-25 13:13）：A／B／C 讀 tsmc 同字母顆數係數（＝markets/memory SCEN_UNITS）；公司特有變數（份額相對值、AI 毛利率額外改善）A 取高值、B 基準、C 低值。
# FY2030–FY2032 為收斂法（上游只到 2029）；目標價＝DCF 與 Comparable 加權（Val 第 0 節）。本版未做先驗。
import sys, os, glob
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import cycle_position as CP
import valuation_rule as VR
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
import market as MEM

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
# v0.4.8（Gemini G-A01 第 07 批 A01-liteon-04）：情境 B 顆數係數說明文字改讀 um28_B／um29_B（原寫死 ×0.8／0.85）
UMT = lambda t: '="' + t.replace('"', '""').replace("{28}", '"&TEXT(um28_B,"0.00")&"').replace("{29}", '"&TEXT(um29_B,"0.00")&"') + '"'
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
NET_F = only("markets/network/dist/*.xlsx"); TSMC_F = only("tsmc/dist/*.xlsx"); BR_F = only("markets/chip_bridge/dist/*.xlsx")
DLT_F = only("delta/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
ITC = None
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    if r[0].value == "AI IT 資本支出（加速器 × 每顆 IT capex）":
        ITC = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert ITC and all(v is not None for v in ITC[0]), ITC
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith("um"):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
assert all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()
for s_ in SC:   # 情境與行業一致：tsmc 顆數係數必須等於 markets/memory 的 SCEN_UNITS（同一字母）
    assert abs(TS[f"um28_{s_}"][0] - MEM.SCEN_UNITS[s_][0]) < 1e-9 and abs(TS[f"um29_{s_}"][0] - MEM.SCEN_UNITS[s_][1]) < 1e-9, s_
BR = {}
for r in openpyxl.load_workbook(BR_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("racks", "capit"):
        BR[k] = (r[4].value, r[7].value, f"{rel(BR_F)}｜In!E{r[0].row}（GB300）、H{r[0].row}（VR200）")
assert len(BR) == 2, BR.keys()
DWB = openpyxl.load_workbook(DLT_F, data_only=True)
DPK = {}
for r in DWB["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("fx",):
        DPK[k] = ((r[3].value, r[4].value, r[5].value), r[6].value, f"{rel(DLT_F)}｜In!D{r[0].row}:F{r[0].row}")
assert len(DPK) == 1 and all(v is not None for k in DPK for v in DPK[k][0]), DPK
DU = {}
for r in DWB["Units"].iter_rows(min_row=4):
    lab = r[0].value
    for key, want in (("sh", "台達電有效份額"), ("pmk", "AI 電源市場"), ("aip", "台達電 AI 電源營收"), ("gw", "部署 GW（情境 A）")):
        if lab == want:
            DU[key] = ([r[2 + j].value for j in range(4)], f"{rel(DLT_F)}｜Units!C{r[0].row}:F{r[0].row}")
assert len(DU) == 4 and all(v is not None for k in DU for v in DU[k][0]), DU
# Siliconomics M17 的台達電 FY2026 有效份額是台達電模型校準值的快照：兩者必須相同（台達電錨點更新時，先更新本庫）
assert abs(DU["sh"][0][0] - SIL.base("pwr_dsh_26")) < 1e-9, ("Siliconomics pwr_dsh_26 與 delta/dist 不一致", DU["sh"][0][0], SIL.base("pwr_dsh_26"))

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B），AI 電源市場與每 kW 內容為美元；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝光寶科財報與法說會（經媒體、資料商轉述）、月營收公告；公司的 AI 占比、產品時程說法為 Interested-party；券商與媒體估計皆為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
UA2Q = "https://uanalyze.com.tw/articles/3402052563"
FUG2Q = "https://blog.fugle.tw/post/earnings-call-2301-2026-07-31"
UAFY = "https://uanalyze.com.tw/articles/1580848095"
FUGFY = "https://blog.fugle.tw/post/earnings-call-2301-2026-02-25"
TN9 = "https://finance.technews.tw/2026/10/08/ltc-2301-202609-financial-report/"
NST = "https://www.nstock.tw/2301?status=2"
SA = "https://stockanalysis.com/quote/tpe/2301/"
SAQ = "https://stockanalysis.com/quote/tpe/2301/financials/?p=quarterly"
SAY = "https://stockanalysis.com/quote/tpe/2301/financials/"
SAF = "https://stockanalysis.com/quote/tpe/2301/forecast/"
MSV = "https://www.marketscreener.com/quote/stock/LITE-ON-TECHNOLOGY-CORPOR-6492334/valuation/"
WEARN = "https://stock.wearn.com/financial.asp?kind=2301"
DIGRIN = "https://www.digrin.com/stocks/detail/2301.TW/price"
HIS = "https://histock.tw/stock/2301/%E6%9C%AC%E7%9B%8A%E6%AF%94"
KGI = "https://www.kgi.com.hk/zh-hk/-/media/files/kgishk/research-reports/tw-reports/power-supply-sector_20250926e.pdf"

sec("A. AI 部署規模（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依同字母顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；本模型以此除以每 GW IT 資本支出得到部署 GW（與台達電模型相同）" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合每 GW IT 資本支出用）", "%", *SIL.vals("vr26"), "Interested-party", "TrendForce 2026 組合 Rubin 22%（經 markets/memory；與台達電模型相同）", "—")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "Units 頁每架內容換算用")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("fx", "匯率（新台幣 ÷ 美元）", "NT$/US$", *DPK["fx"][0], "Derived", DPK["fx"][2], "與台達電模型相同（唯讀）；10-23 收盤：未找到")

sec("B. AI 電源內容（口徑與台達電一致：唯讀 delta/dist In 頁）與光寶份額")
PKTAG = "Siliconomics 快照 In 頁 M17（本專案 AI 電源每 kW 內容唯一值；含機架電源櫃、PSU、BBU、HVDC 電源櫃；口徑與台達電模型相同）"
for y, lab in ((26, "2026"), (27, "2027（VR200）"), (28, "2028（800V HVDC 放量）"), (29, "2029")):
    inp(f"pkw_{y}", f"AI 電源內容 {lab}（台達電模型）", "US$/kW", *SIL.vals(f"pwr_pkw_{y}"), SIL.V[f"pwr_pkw_{y}"]["tag"], f"siliconomics｜SIF_pwr_pkw_{y}",
        PKTAG if y == 26 else "同上；低／高亦取自本庫（Sens 用）")
inp("x_np", "AI 相關營收中非電源部分（液冷 CDU、Sidecar、AI 光電等）占比", "%", 0.0, 0.10, 0.25, "Assumed",
    "公司：液冷 120kW CDU、Sidecar 2Q26 起出貨（富果 2026-07-31 法說摘要）；凱基 2025-09：光寶 2026 年液冷營收目標約 5%（Interested-party）", "只影響份額（分子）與光寶＋台達電份額合計，不影響營收（非電源部分隨 AI 電源同比例成長，Assumed）")
for y in (27, 28, 29):
    inp(f"rel_{y}", *SIL.row9(f"pwr_lrel_{y}")[1:])   # Siliconomics M17

sec("C. 營收結構錨點（公司揭露比例 × 營收）")
inp("ai_25", "2025 年 AI 相關營收 ÷ 營收", "%", 0.20, 0.21, 0.23, "Interested-party", UAFY + "：AI 相關營收超過 20%（公司，達標）", FUGFY + "：2025 年 AI 占比超過 20%；雲端與物聯網 45%、光電 17%、資訊與消費電子 38%")
inp("ai_26", "2026 年 AI 相關營收 ÷ 營收", "%", 0.30, 0.31, 0.35, "Interested-party", FUG2Q + "：AI 相關產品 2026 年超過 30%（公司）；BBU 約占雲端營收 20–25%", FUGFY + "：2026 年目標 30% 以上、長期 50% 以上")
sec("C2. 營收分部（官方三大事業群：雲端及物聯網、光電、資訊及消費性電子；v0.2 依個股模型原則重建）")
SL = "Investing.com 2026-07-31（Lite-On Q2 2026 slides 摘要）：2Q26 Cloud and AIoT 289 億（55%，季增 26%）、Opto-electronics 80 億（季增 12%）、IT and Consumer Electronics 158 億（季增 18%）"
inp("s25_cl", "2025 年雲端及物聯網 ÷ 營收", "%", None, 0.45, None, "Interested-party", FUGFY + "：2025 年雲端與物聯網 45%、光電 17%、資訊與消費電子 38%（公司法說）", "月營收新聞稿 2025-12：雲端及物聯網 46%、光電 14%、資訊及消費性電子 40%（單月，旺得富 2026-01-08）")
inp("s25_op", "2025 年光電 ÷ 營收", "%", None, 0.17, None, "Interested-party", "同上", "—")
inp("s25_ic", "2025 年資訊及消費性電子 ÷ 營收", "%", None, "=1-s25_cl-s25_op", None, "Derived", "1 − 雲端及物聯網 − 光電（公司 38%）", "公司比例為四捨五入值，合計 100%")
inp("q2_cl", "2Q26 雲端及物聯網營收", "NT$B", None, 28.9, None, "Verified", SL, "公司：2Q26 營收 527 億，雲端及物聯網占 55%（富果 2026-07-31）")
inp("q2_op", "2Q26 光電營收", "NT$B", None, 8.0, None, "Verified", SL, "—")
inp("q2_ic", "2Q26 資訊及消費性電子營收", "NT$B", None, 15.8, None, "Verified", SL, "三事業群合計 527 億＝合併營收 52.703（差 0）")
inp("g1_cl", "2Q26 雲端及物聯網季增", "%", None, 0.26, None, "Verified", SL, "1Q26＝2Q26 ÷（1＋季增）（Derived）")
inp("g1_op", "2Q26 光電季增", "%", None, 0.12, None, "Verified", SL, "同上")
inp("g1_ic", "2Q26 資訊及消費性電子季增", "%", None, 0.18, None, "Verified", SL, "同上；1Q26 三者合計 434.7 億 vs 公司 434.07 億（季增四捨五入，差額併入資訊及消費性電子）")
inp("s2h_cl", "4Q26 雲端及物聯網 ÷ 營收", "%", 0.57, "=33.753/57.403", 0.60, "Assumed", "沿用 3Q26 實績 58.8%（337.53 ÷ 574.03 億；股感 3Q26 法說整理（https://www.stockfeel.com.tw/光寶科-2301-2026q3-法說會/））；v0.5.0 前沿用 2Q26 55%", "公司：雲端運算全年年增超過 70%（富果 2026-07-31）")
inp("s2h_op", "4Q26 光電 ÷ 營收", "%", 0.135, "=8.138/57.403", 0.152, "Assumed", "沿用 3Q26 實績 14.2%（81.38 ÷ 574.03 億；同上）；v0.5.0 前沿用 2Q26 15.2%", "—")
for y, v in ((27, (0.0, 0.05, 0.10)), (28, (0.0, 0.05, 0.10)), (29, (0.0, 0.05, 0.10))):
    inp(f"g_cn{y}", f"雲端及物聯網：非 AI 部分年增 20{y}（一般伺服器與網通電源、車用、工控與 IoT）", "%", *v, "Assumed",
        "公司 2026：工控、標準電源、邊緣運算擴充；車用電源（富果 2026-02-25）" if y == 27 else "同上", "FY2026 由錨點反推（雲端及物聯網 − AI 相關）" if y == 27 else "—")
for y, v in ((27, (0.05, 0.10, 0.12)), (28, (0.0, 0.05, 0.10)), (29, (0.0, 0.05, 0.10))):
    inp(f"g_op{y}", f"光電年增 20{y}（光耦合器、感測、AI 伺服器與交換器指示燈）", "%", *v, "Interested-party" if y == 27 else "Assumed",
        "公司 3Q26 法說：2027 年光電約年增 10%（股感 3Q26 法說整理（https://www.stockfeel.com.tw/光寶科-2301-2026q3-法說會/））；v0.5.0 前假設 5%" if y == 27 else "同上",
        "Denselight（新加坡 InP，持股 21%，權益法）不併入營收" if y == 27 else "—")
for y, v in ((27, (-0.05, 0.0, 0.05)), (28, (-0.05, 0.0, 0.05)), (29, (-0.05, 0.0, 0.05))):
    inp(f"g_ic{y}", f"資訊及消費性電子年增 20{y}（PC 與遊戲機電源、低軌衛星與高階電源、影像）", "%", *v, "Assumed",
        "公司 2026 指引：資訊產品 −6～−8%、手機 −4～−5%（記憶體短缺）；下半年持平（富果 2026-07-31）" if y == 27 else "同上",
        "低軌衛星高階電源 2026 年增一倍以上（Investing.com 2026-07-31，Interested-party）" if y == 27 else "—")

sec("D. 毛利率")
inp("d_ai", "AI 相關毛利率高於其他營收的幅度", "pt", 0.08, 0.12, 0.16, "Assumed",
    UA2Q + "：2Q26 雲端與物聯網營收 288.9 億、營業利益 69 億（營益率約 24%）vs 公司 15.6%；其他部門合計約 5–6%（Derived）", "部門別毛利率未揭露：未找到；毛利率 FY2025 22.9% → 2Q26 27.2%（AI 占比上升）")
for y, v in ((27, (-0.01, 0.0, 0.01)), (28, (-0.015, 0.0, 0.015)), (29, (-0.02, 0.0, 0.02))):
    inp(f"gmu_{y}", f"AI 相關毛利率額外改善 20{y}（800V 電源櫃、組合；情境 A 取高、C 取低）", "pt", *v, "Assumed",
        "公司：2026 年毛利率目標約 25%（富果 2026-07-31）；800V HVDC 電源櫃與 110kW Power Shelf 2027 放量（Interested-party）" if y == 27 else "同上",
        "下檔：零組件漲價、新廠（高雄二期、越南、德州）爬坡" if y == 27 else "—")

sec("E. FY2026 錨點（1H26 財報＋3Q26 實績＋4Q26 假設；3Q26 財報與法說 2026-10-30 已公布）")
inp("ytd9", "2026 年 1–9 月營收（月營收累計，實績）", "NT$B", None, 153.559, None, "Verified", TN9 + "：9 月 188.48 億元、前 9 月 1,535.59 億元（年增 26.1%）", NST + "：9 月 188.48 億、前 9 月 1,535.59 億（同值）")
inp("q3_rev", "3Q26 營收（＝1–9 月累計 − 1H26）", "NT$B", None, "=ytd9-(43.407+52.703)", None, "Derived", "1H26 營收 961.1 億（優分析 2026-07-31）", "7、8 月個別營收：未找到")
inp("q4g", "4Q26 營收季增", "%", 0.04, 0.07, 0.09, "Derived", "11 月營收 220.05 億（月增約 10%，反推 10 月約 200 億），兩月約 420 億，加 12 月估 190–200 億＝約 614 億，季增 7%（經濟日報、鉅亨 2026-12 月營收）；v0.5.0 前假設 3%", "9 月月減 3.8%（technews）；資訊與消費電子下半年與上半年持平；共識 FY2026 營收 2,198 億（MarketScreener，只作 Recon）")
inp("q_gm", "3Q、4Q26 毛利率", "%", 0.25, 0.26, 0.275, "Assumed", "1Q26 21.7%、2Q26 27.2%、1H26 24.7%（stockanalysis、優分析）", "公司 2026 年毛利率目標約 25%（富果 2026-07-31，Interested-party）")
inp("q_opx", "3Q、4Q26 營業費用 ÷ 營收", "%", 0.112, 0.118, 0.125, "Assumed", "1Q26 12.2%、2Q26 11.7%（毛利 − 營業利益；Q 頁）", "FY2025 12.8%；研發約占營收 5–5.5%（富果 2026-07-31）")
inp("q_nop", "3Q、4Q26 營業外淨額（每季）", "NT$B", 0.5, 0.9, 1.2, "Assumed", "1H26 稅前 − 營業利益＝約 20.4 億（stockanalysis 稅前淨利率推算）", "FY2025 約 29.7 億（同上）")
inp("q_nir", "淨利 ÷ 稅前（1H26 實績；3Q、4Q26 沿用）", "%", 0.73, "=10.891/14.341", 0.78, "Derived", "1H26：淨利 108.91 ÷ 稅前約 143.41 億（stockanalysis 季度淨利、稅前淨利率推算）", "FY2025：151.16 ÷ 197.1＝0.767（同上）")
inp("q_sh", "股數（十億股；EPS 換算）", "十億股", None, "=10.891/4.80", None, "Derived", "1H26 淨利 108.91 億 ÷ EPS 4.80（優分析 2026-07-31）", "stockanalysis 流通股數 22.7 億股（2026-10-22）")

sec("F. 營業費用、業外、稅與股數（FY2027 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.5, 0.7, 1.0, "Assumed", "FY2026 錨點實測約 0.65（Q 頁 B26）", "FY2025：營業費用 +17% ÷ 營收 +21%（stockanalysis 推算）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.01, "Assumed", "無", "Sens 用 ±1 個百分點")
inp("nop_f", "營業外淨額（每年）", "NT$B", 2.0, 3.5, 5.0, "Assumed", "FY2025 約 29.7 億、1H26 約 20.4 億（stockanalysis 推算）", "含利息收入、投資收益；Denselight 權益法損益未另計")
inp("nir_f", "淨利 ÷ 稅前（FY2027 起）", "%", 0.73, 0.76, 0.78, "Derived", "同 q_nir（1H26 0.759；FY2025 0.767）", "—")
inp("sh_g", "股數年變動", "%", 0.0, 0.0, 0.005, "Assumed", "FY2025 推導 22.8 億股 → 1H26 22.7 億股（淨利 ÷ EPS）", "—")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("G. 共識、券商與台達電模型（只作 Recon 對帳，不作校準）")
for y, rv, ep in ((26, 219.778, 10.81), (27, 292.383, 14.99), (28, 366.110, 20.74)):
    inp(f"cons_rev{y}", f"共識 FY20{y} 營收（MarketScreener）", "NT$B", None, rv, None, "Interested-party", MSV + "（參考價 255.50，2026-10-22）", "stockanalysis FY2026 2,193 億（區間 2,101–2,297）" if y == 26 else "—")
    inp(f"cons_eps{y}", f"共識 FY20{y} EPS（MarketScreener）", "NT$", None, ep, None, "Interested-party", MSV, "stockanalysis FY2026 10.81（11 家，區間 10.06–11.79）" if y == 26 else "FY2027 以後第二來源：未找到")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"d_sh{y}", f"台達電模型：台達電 AI 電源有效份額 20{y}", "%", None, DU["sh"][0][j], None, "Derived", DU["sh"][1], "唯讀台達電成品（三情境相同：份額相對值不隨情境變動）" if y == 26 else "同上")
    inp(f"d_pmk{y}", f"台達電模型：AI 電源市場 20{y}（情境 A）", "US$B", None, DU["pmk"][0][j], None, "Derived", DU["pmk"][1], "唯讀台達電成品（Recon：與本模型情境 A 應相同）" if y == 26 else "同上")
    inp(f"d_aip{y}", f"台達電模型：台達電 AI 電源營收 20{y}（情境 A）", "US$B", None, DU["aip"][0][j], None, "Derived", DU["aip"][1], "唯讀台達電成品" if y == 26 else "同上")
inp("kgi_dsh", *SIL.row9("pwr_kgi_0926")[1:])   # Siliconomics M17（CF11 待 Andy）

sec("H. 價格與估值")
inp("px", "股價（2026-11-20 收盤）", "NT$", None, 175.5, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（markets/invest_map/data/closes_20261109_20261120.csv）", "v0.4.6 為 2026-11-13 收盤 231.5；v0.4.5 為 2026-11-05 收盤 211.5；v0.4.3 為 2026-11-04 收盤 226（Yahoo Finance 日線收盤）；v0.4.2 為 2026-10-22 收盤 255.5（stockanalysis、nstock）")
inp("pe_ttm", "近 12 月 P/E（stockanalysis，10-22）", "x", None, 30.09, None, "Interested-party", SA, "近 12 月 EPS 8.49")
inp("fpe", "前瞻 P/E（stockanalysis，10-22；第三季財報前，只留作對照）", "x", None, 19.70, None, "Interested-party", SA, "口徑：頁面未明示（約未來 12 月）")
inp("cons_feps", "共識前瞻 12 月 EPS（第三季財報後）", "NT$", None, 15.2308, None, "Interested-party", "stockanalysis（S&P Global）2026-12-23，11 位分析師，3Q26 財報後：FY2026 11.25 元、FY2027 15.32 元，依月份加權", "v0.5.0 複核前用 10-22 價格 255.5 ÷ 前瞻 P/E 19.70＝12.97（第三季財報前）")
inp("cons_tp", "市場共識目標價（賣方平均）", "NT$", None, 314.25, None, "Interested-party", SA + "：12 位分析師（S&P Global）平均 314.25（頁面時間 2026-10-22，第三季財報前；沒有取得更新值）",
    SAF + "：2026-09-23 頁面平均 302.67、中位數 292.50、區間 176–400")
inp("nim_avg", "十年平均淨利率（2016–2025）", "%", None, "=AVERAGE(0.041,0.0123,0.0385,0.0529,0.0626,0.0845,0.0818,0.0984,0.0872,0.091)", None, "Interested-party",
    WEARN + "：稅後淨利率 2016–2025：4.10%、1.23%、3.85%、5.29%、6.26%、8.45%、8.18%、9.84%、8.72%、9.10%（資料商）", "單一來源；2017 年 1.23% 含一次性損失（商譽減損）")

sec("J. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 樂觀／B 基準／C 保守）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑（fade_gA／B／C）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（情境 B FY2029 與十年平均的中點）", "%", None, 0, None, "Derived", "PL 頁情境 B FY2029、In 頁 nim_avg", "—")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝十年平均淨利率 nim_avg）", "%", None, "=nim_avg", None, "Derived", "In 頁 nim_avg（wearn 2016–2025）", "—")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]
# v0.4：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0）。評價日沿用 v0.2 DCF 基準日 2026-12-31；股價 2026-10-22；資產負債為 2026-09-30（v0.4.2 起；3Q26）
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定，取代 Damodaran 表）"
DAMO_C = "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 版（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）"
SA_BS = "stockanalysis.com 光寶科（TPE:2301）資產負債表，2026-06-30 欄（https://stockanalysis.com/quote/tpe/2301/financials/balance-sheet/；2026-11-05 讀取；資料商轉載合併報表）"
FB_BS = "富邦證券 e-Broker 光寶科資產負債表（季）2026.3Q 欄（資料商轉載合併報表；2026-11-05 讀取；網址見 Sources 頁；stockanalysis 尚未更新 3Q26）"
SA_CF = "stockanalysis.com 光寶科現金流量表（https://stockanalysis.com/quote/tpe/2301/financials/cash-flow-statement/；2026-11-05 讀取）"
UA1030 = "優分析 2026-10-30〈光寶科法說〉800V Power Rack 明年 Q1 出貨、2027 資本支出高於 197 億元（https://uanalyze.com.tw/articles/1865658045）"
inp("beta_u", "產業無槓桿 β：自算 TW 散熱／電源同業中位數，Blume 調整（0.67β＋0.33）", "x", "=beta_u-beta_du", "=0.67*1.30+0.33", "=beta_u+beta_du", "Derived",
    BETA_SRC + "：TW 散熱／電源同業 6 家（3017 3324 3653 2308 2301 6223），對台灣加權指數 ^TWII 迴歸、Hamada 去槓桿、現金修正後中位數 1.30；Blume 調整 0.67 × 1.30＋0.33＝1.201",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3）")
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", ccy="NT$", amt="NT$B", shu="十億股",
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；與 NVIDIA 模型同值。只用於 Sens「美元口徑折現」（Andy 2026-11-05 23:16：基準維持當地利率＋固定匯率）"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=FB_BS,
                  div=(0, "Verified", "光寶一年配息兩次：最近一次每股 2.5 元除息 2026-08-19、發放 2026-09-11（玩股網除權息表，2026-11-05 讀取；網址見 Sources 頁），早於資產負債表日 2026-09-30", "下一次（FY2026 下半年盈餘）約 2027-03 才宣告；2026-10-01～12-31 無已宣告股利或買回（未找到），不扣")),
        rf=(0.0198, "Trading Economics「Taiwan 10Y Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）",
            "經濟日報 2026-08-21（https://money.udn.com/money/story/5613/9704659）：Bloomberg 經濟學家預期下半年接近 2%；與台達電模型同值", "無風險利率（台灣 10 年期公債殖利率，2026-11-04）"),
        beta_fixed=("=beta_u_lo*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "=beta_u*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "=beta_u_hi*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "Derived",
                    "自算產業 β：TW 散熱／電源 同業 6 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對台灣加權指數 ^TWII 迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：β＝beta_u ×（1＋(1 − tax_w) × D ÷ E），D＝債務＋租賃、E＝現價 × 股數）",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0078, "Verified", DAMO_C + "：Taiwan（Moody's Aa3）Country Risk Premium 0.78%", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋國家風險溢酬、不設股權成本下限"),
        kd=("=rf+0.01", "Assumed", "台灣 10 年期公債＋1 個百分點（v0.4.8：光寶科 115 年第三季合併財務報告附註二十揭露 2026-09-30 短期借款利率 1.77%～4.88%、長期借款 1.70%～1.83%；本值落在區間內，維持）", "負債占資本約 6%，對 WACC 影響小"),
        tax_w=("=(3.767/18.366+3.674139/15.634635+4.601373/19.713167)/3", "Derived",
               "光寶科 114 年度合併財務報告（會計師查核）合併綜合損益表：所得稅費用 ÷ 稅前淨利 FY2024 3,674,139 ÷ 15,634,635＝23.50%、FY2025 4,601,373 ÷ 19,713,167＝23.34%；FY2023 取 Hist 頁 3.767 ÷ 18.366＝20.51%（stockanalysis）；三年平均 22.45%",
               "v0.4.9 起（Gemini G-A01R2 第 06 批 A02-liteon-01）：原式 1 − 歸母淨利 ÷ 稅前混入非控制權益損益，得 22.53%；改用財報所得稅費用；NOPAT 各年亦用本稅率"),
        debt=("=41.885+5", "Verified", FB_BS + "：短期借款 41,885＋銀行借款（非流動）5,000（NT$M）", "2026-06-30：31,376＋3,000（" + SA_BS.split("，")[0] + "）"),
        lease=("=0.487+0.835", "Verified", FB_BS + "：租賃負債流動 487＋非流動 835（NT$M）", "2026-06-30：520.49＋796.34"),
        cash=("=74.365-0.139383", "Derived", FB_BS + "：現金及約當現金 74,365（NT$M；不含透過損益按公允價值衡量之金融資產－流動 1,041）− 2645 存入保證金 139,383 千元（資產負債表；規格 3a 保證金列類債務；v0.4.9 起，Gemini G-A01R2 第 06 批 A02-liteon-01）", "2026-06-30：75,190"),
        inv=("=1.6172+0.89637+0.878795+11.185301", "Verified", "光寶科 115 年第三季合併財務報告（勤業眾信 2026-10-30 核閱）資產負債表與附註七：透過損益按公允價值衡量之金融資產－非流動 1,617,200＋透過其他綜合損益－非流動 896,370＋透過損益－流動中的非衍生金融投資 878,795（國外認股權證 831,125＋國外可轉換公司債 47,670；遠期外匯與匯率交換 162,614 不計）＋採用權益法之投資 11,185,301 千元。v0.4.8 起（Gemini G-A01 第 07 批 A01-liteon-02）：1535 按攤銷後成本衡量之金融資產 453,007 千元全額質押（附註三五：質押定存單 421,227＋質押銀行存款 31,780，標案履約與關稅擔保），不計", "2026-06-30 同口徑 1,319＋1,190＋453＋4,424＝7,386（stockanalysis「長期投資」6,585）；權益法投資 3Q 增加約 68 億元；帳面計入評價；Sens 測不計"),
        mi=(0.828, "Verified", FB_BS + "：非控制權益 828（NT$M）", "金額小、無重大上市子公司少數股權，以帳面扣除"),
        dps=("=(4.553552+6.830327)/sh_v", "Verified", "光寶科 115 年第三季合併財務報告（勤業眾信 2026-10-30 核閱）附註二三（三）盈餘分配：114 年度（FY2025）期中盈餘分配現金股利 114 年第 2 季 4,553,552＋第 4 季 6,830,327 千元（每股 2.0＋3.0 元），合計 11,383,879 千元 ÷ 評價用股數 sh_v。規格 3a（Andy 2026-12-06 16:11 核可）：最近一次已發放年度現金股利總額 ÷ 評價用股數；v0.4.8 起取代原式（FY2025 發放率 × FY2026 錨點 EPS＝8.42 元）",
             "115 年第 2 季（1H26）盈餘現金股利 5,690,269 千元（每股 2.5 元）已於 2026-09 發放；若以最近兩次發放（115 年 3 月與 9 月）合計 12,520,596 千元計，每股約 5.50 元"),
        sh=(2.277973, "Verified", "光寶科 115 年第三季合併財務報告（勤業眾信 2026-10-30 核閱）附註二七：3Q26 用以計算稀釋每股盈餘之普通股加權平均股數 2,277,973 千股（基本 2,269,104＋員工酬勞 8,869）；期末流通股數 2,276,108 − 子公司持有庫藏股 7,004＝2,269,104 千股（附註二三），與 3Q 基本加權相同。v0.4.8 起（Gemini G-A01 第 07 批 A01-liteon-03；規格 3a：差距 0.39% < 1%，期末流通加員工酬勞稀釋＝稀釋加權），原 q_sh 2.26896",
             "1–3Q26 稀釋加權 2,279,431 千股；限制員工權利新股期末餘額 0；q_sh（EPS 用股數）不變"),
        fc_da=(None, "=(4.211/148.333+3.871/137.134+3.512/166.085)/3", None, "Derived", SA_CF + "：折舊攤銷 FY2023 4,211、FY2024 3,871、FY2025 3,512（NT$M）÷ 營收 148,333／137,134／166,085，近三年平均 2.59%",
               "近 12 月（2026-06）3,889；擴產完成後折舊會上升，FY2029 起不另調（Sens 用 fc_cx_d）"),
        fc_cx=(None, "=19.7/a26_rev", None, "Interested-party", UA1030 + "：2026 年資本支出由 180 億元上修到 197 億元；2027 年「不會比今年少」，另有越南新產線逾 100 億元未含在內（2027-Q1 起支出）",
               SA_CF + "：資本支出 FY2023 3,703、FY2024 3,548、FY2025 6,854（NT$M），占營收 2.5%、2.6%、4.1%；擴產期改用公司 2026 指引 ÷ FY2026 錨點營收，FY2029 起收斂"),
        fc_cx_ss=("=fc_da_ss*(1+5*g_tv)", "Assumed", "長期穩態（FY2032）資本支出 ÷ 營收＝折舊 ÷ 營收 ×（1＋5 × g）：設備平均年限約 10 年、以 g 成長時，資本支出 ÷ 折舊約 1＋g × 年限 ÷ 2", "滿足規格「資本支出 ≥ 折舊 ×（1＋g）」；FY2029 起由近期比例線性收斂"),
        fc_wc=(0.136, 0.20, 0.23, "Derived",
               "2026-06-30 營運資金 386.83 億 ÷ 近 12 月營收約 1,850 億＝21%；3Q26 存貨 661 億、季增 110 億，存貨天數 59 → 108 天（客戶因美國資料中心缺電延後拉貨；數位時代 3Q26 法說）。取 20%，介於三年平均 13.6% 與最近值之間",
               "v0.5.0 前用 FY2023–FY2025 平均 13.6%（11.6%、15.4%、13.9%；" + SA_BS.replace("，2026-06-30 欄", "") + "）；存貨若只是暫時備貨，可回到 13.6%"),
        )):
    rows.append(_row)
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代第一輪的「中位數 × 0.8 再 Blume／中位數未調整」")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑；Sens β 案例用")

r = 4; INROW = {}
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    if key in TP_KEYS:
        for j in range(1, 10): IN.cell(r, j).fill = KEY
        IN.cell(r, 7, tag)  # 2026-12-17 Gemini A02-gce-01：tag 只用五種受控標籤（原加「（Andy 可改）」）
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    INROW[key] = r; r += 1
for col, w in zip("ABCDEFGHI", [12, 60, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
FD.yellow(IN)   # v0.4：標準版 DCF 的判斷參數黃底（Andy 可改）
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
def alias(new, base, suf, years=(27, 28, 29), sep="_"):
    for y in years:
        wb.defined_names[f"{new}_{y}"] = DefinedName(f"{new}_{y}", attr_text=wb.defined_names[f"{base}{sep}{y}{suf}"].attr_text)
for nm, base, suf in (("RLO", "rel", "_lo"), ("RHI", "rel", "_hi"), ("GULO", "gmu", "_lo"), ("GUHI", "gmu", "_hi")):
    alias(nm, base, suf)
for nm, suf in (("PKLO", "_lo"), ("PKHI", "_hi")):
    alias(nm, "pkw", suf, years=(26, 27, 28, 29))
for seg in ("cn", "op", "ic"):   # 分部成長的低／高別名（Sens 用）：g_cnLO27 等
    for nm, suf in (("LO", "_lo"), ("HI", "_hi")):
        for y in (27, 28, 29):
            wb.defined_names[f"g_{seg}{nm}{y}"] = DefinedName(f"g_{seg}{nm}{y}", attr_text=wb.defined_names[f"g_{seg}{y}{suf}"].attr_text)

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣；股數為十億股）。藍字＝輸入；黑字＝公式。實績取自光寶科財報與月營收公告（經 stockanalysis、優分析、technews 轉述）"
Q["A2"] = ("FY2026 錨點＝1H26 財報＋3Q26 月營收實績（1–9 月累計 − 1H26）＋假設（3Q、4Q 毛利率、營業費用率、營業外；4Q 營收季增）。稅前利益＝營收 × stockanalysis 稅前淨利率（Derived，非公司原文）。"
           "v0.2（2026-10-31）：3Q26 為財報實績（2026-10-30：營收 574.03、毛利 148.67、營業利益 86.55、稅前 97.98、歸屬淨利 74.29 億元，EPS 3.27；經濟日報、Newtalk、優分析）；公司：第四季營收溫和季增、毛利率持平")
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1", "來源2／說明"])
S1 = "FY2025：" + SAY + "（營收 1,660.85 億、毛利 380.39 億、營業利益 167.38 億、淨利 151.16 億）；1H26：" + SAQ + "（1Q26、2Q26）"
S2 = "FY2025：優分析 2026-02-25（營收 1,660.9 億、毛利率 22.9%、營益率 10.1%、淨利 151.2 億、EPS 6.64）；1H26：優分析 2026-07-31（營收 961.1 億、毛利率 24.7%、營業利益 123.0 億、淨利 108.9 億、EPS 4.80）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
qrow(4, "營收", {"B": 166.085, "C": "=43.407+52.703", "D": 57.403, "E": "=D4*(1+q4g)"}, tag="Verified／Assumed（4Q 季增）", s2=S2 + "；3Q26 財報 574.03 億（2026-10-30；月營收累計推得 574.49 億）")
qrow(5, "毛利", {"B": 38.039, "C": "=9.403+14.348", "D": 14.867, "E": "=E4*q_gm"}, tag="Verified／Assumed")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="FY2025 22.9%；1H26 24.7%（公司）")
qrow(7, "營業費用", {"B": "=B5-B8", "C": "=C5-C8", "D": "=D5-D8", "E": "=E4*q_opx"}, tag="Derived／Assumed", s2="毛利 − 營業利益")
qrow(8, "營業利益", {"B": 16.738, "C": "=4.099+8.203", "D": 8.655, "E": "=E5-E7"}, tag="Verified／Derived")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="FY2025 10.1%；2Q26 15.6%（公司）")
qrow(10, "營業外淨額", {"B": "=B11-B8", "C": "=C11-C8", "D": "=D11-D8", "E": "=q_nop"}, tag="Derived／Assumed", s1="稅前 − 營業利益", s2="—")
qrow(11, "稅前利益", {"B": "=166.085*0.1187", "C": "=4.970+9.371", "D": 9.798, "E": "=E8+E10"}, tag="Derived",
     s1="FY2025＝營收 × 稅前淨利率 11.87%（stockanalysis）；1H26＝1Q26 約 49.70 億＋2Q26 約 93.71 億（stockanalysis 季度稅前淨利率推算）", s2="公司揭露稅前：未找到")
qrow(12, "歸屬母公司淨利", {"B": 15.116, "C": "=3.775+7.116", "D": 7.429, "E": "=E11*q_nir"}, tag="Verified／Derived（4Q）", s2="1Q26 37.75 億、2Q26 71.16 億（stockanalysis）；1H26 108.9 億（優分析）")
qrow(13, "淨利 ÷ 稅前（含稅與非控制權益）", {c: f"={c}12/{c}11" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(14, "股數（十億股）", {"B": "=15.116/6.64", "C": "=q_sh", "D": "=q_sh", "E": "=q_sh"}, ann="=q_sh", tag="Derived", s2="淨利 ÷ EPS")
qrow(15, "EPS", {c: f"={c}12/{c}14" for c in "BCDE"}, fmt="0.00", ann="=F12/F14", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(16, "  公司揭露 EPS", {"B": 6.64, "C": 4.80, "D": 3.27}, fmt="0.00", ann="", tag="Verified", s2="FY2025 6.64（wearn 同值；stockanalysis 列 6.59，口徑未載明）；2Q26 3.14（優分析）")
qrow(17, "AI 相關營收（＝營收 × AI 相關占比）", {"B": "=B4*ai_25"}, ann="=F4*ai_26", tag="Derived／Interested-party", s1="公司 AI 相關占比（In 頁 C 節）", s2="各季 AI 營收金額未揭露：未找到")
qrow(18, "  其中 AI 電源（＝AI 相關 ×（1 − 非電源占比））", {"B": "=B17*(1-x_np)"}, ann="=F17*(1-x_np)", tag="Derived／Assumed", s1="In 頁 x_np", s2="AI 電源含 PSU、Power Shelf、BBU、HVDC 電源櫃（與台達電模型的每 kW 內容口徑相同）")
qrow(19, "非 AI 營收（＝營收 − AI 相關）", {"B": "=B4-B17"}, ann="=F4-F17", tag="Derived", s1="—", s2="一般雲端電源、光電、資訊與消費電子、車用")
Q.cell(23, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
Q.cell(24, 1, "FY2026 營收年增"); Q["B24"] = "=F4/B4-1"
Q.cell(25, 1, "FY2026 營業費用年增"); Q["B25"] = "=F7/B7-1"
Q.cell(26, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；In 頁 phi 的參考）"); Q["B26"] = "=B25/B24"
Q.cell(27, 1, "FY2026 營收 ÷ 共識（MarketScreener）− 1"); Q["B27"] = "=F4/cons_rev26-1"
Q.cell(28, 1, "FY2026 EPS ÷ 共識（MarketScreener）− 1"); Q["B28"] = "=F15/cons_eps26-1"
Q.cell(29, 1, "非 AI 營收 FY2026 年增"); Q["B29"] = "=F19/B19-1"
for rr in range(24, 30): Q[f"B{rr}"].number_format = "0.0%" if rr != 26 else "0.00"
Q.cell(31, 1, "營收分部（官方三大事業群；v0.2）").font = BOLD
qrow(32, "雲端及物聯網", {"B": "=B4*s25_cl", "C": "=q2_cl/(1+g1_cl)+q2_cl", "D": 33.753, "E": "=E4*s2h_cl"}, tag="Interested-party／Verified／Assumed",
     s1="FY2025＝營收 × 公司比例；1H26＝2Q26 實績＋2Q26 ÷（1＋季增）", s2="3Q26：公司法說 337.53 億（年增 57%）、光電 81.38 億、資訊及消費性電子 155.12 億（股感整理）；4Q26 比例 Assumed（In 頁 s2h_cl）")
qrow(33, "光電", {"B": "=B4*s25_op", "C": "=q2_op/(1+g1_op)+q2_op", "D": 8.138, "E": "=E4*s2h_op"}, tag="Interested-party／Verified／Assumed", s1="同上", s2="同上")
qrow(34, "資訊及消費性電子", {"B": "=B4*s25_ic", "C": "=C4-C32-C33", "D": "=D4-D32-D33", "E": "=E4-E32-E33"}, tag="Derived",
     s1="FY2025＝營收 × 公司比例；1H26 與 3Q、4Q＝營收 − 其餘兩事業群（1H26 公司值 158＋季增 18% 推得 291.9 億，差 0.6 億為季增四捨五入）", s2="—")
qrow(35, "檢查：分部合計 − 合併營收", {c: f"={c}32+{c}33+{c}34-{c}4" for c in "BCDE"}, tag="Derived", s1="應為 0", s2="—")
qrow(36, "雲端及物聯網：AI 相關（＝第 17 列）", {"B": "=B17"}, ann="=F17", tag="Derived", s1="AI 相關全部歸雲端及物聯網（Assumed：AI 光電金額小，未拆）", s2="—")
qrow(37, "雲端及物聯網：非 AI（＝雲端及物聯網 − AI 相關）", {"B": "=B32-B36"}, ann="=F32-F36", tag="Derived", s1="—", s2="一般伺服器與網通電源、車用、工控、IoT")
for nm, rr in (("cl", 32), ("op", 33), ("ic", 34), ("cn", 37)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$F${rr}")
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("nop", 10), ("pt", 11), ("ni", 12), ("sh", 14), ("eps", 15), ("ai", 17), ("aip", 18), ("nai", 19)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$F${rr}")
Q.column_dimensions["A"].width = 60
for c in "BCDEF": Q.column_dimensions[c].width = 15
Q.column_dimensions["G"].width = 26; Q.column_dimensions["H"].width = 90; Q.column_dimensions["I"].width = 70
Q.freeze_panes = "B4"

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029)
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
# 情境與行業一致：A＝份額相對值、AI 毛利率額外改善取高值；B＝基準；C＝取低值（每 kW 內容、非 AI 成長各情境相同）
SCN_P = {"A": dict(rel="RHI", gmu="GUHI"), "B": dict(), "C": dict(rel="RLO", gmu="GULO")}
_mfy = lambda m, y: m[y] if isinstance(m, dict) else m   # Siliconomics v0.13：mf 可為年別 dict（Sens「Wattonomics 錨定」案例）；預設字串不變
DEFP = dict(scn="B", pkw="pkw", rel="rel", mf="1", gsuf="", d="d_ai", gmu="gmu", opxa="0", phi="phi", nir="nir_f")
YH = ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的 AI IT 資本支出 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["mf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, YH); r += 1
    def row(key, label, unit, fs, fmt="#,##0.00", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 11, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    c_ = lambda y: FC[y]
    sec_("A. AI 部署與 AI 電源市場（D 欄＝FY2026 校準年；每 kW 內容取自台達電模型）")
    row("itc", "AI IT 資本支出 × 情境顆數係數", "US$B", {c_(y): f"=itc_{y % 100}*{umx(y, s)}" + ("" if y == 2026 else f"*{_mfy(P['mf'], y)}") for y in BU})
    row("itpg", "每 GW IT 資本支出", "US$B", {"D": "=itpg_gb*(1-vr26)+itpg_vr*vr26", **{c_(y): "=itpg_vr" for y in BU[1:]}})
    row("gw", "部署 GW（IT 電力）", "GW", {c_(y): f"={c_(y)}{R['itc']}/{c_(y)}{R['itpg']}" for y in BU}, fmt="0.0")
    row("pkw", "AI 電源內容（台達電模型）", "US$/kW", {c_(y): f"={P['pkw']}_{y % 100}" for y in BU}, fmt="#,##0")
    row("pmk", "AI 電源市場（美元）", "US$B", {c_(y): f"={c_(y)}{R['gw']}*{c_(y)}{R['pkw']}/1000" for y in BU})
    row("pmn", "AI 電源市場（新台幣）", "NT$B", {c_(y): f"={c_(y)}{R['pmk']}*fx" for y in BU}, fmt="#,##0.0")
    row("sh0", "光寶有效份額（FY2026 校準）＝ AI 電源營收 ÷ 市場", "%", {"D": f"=a26_aip/D{R['pmn']}"}, fmt="0.0%",
        note="Derived：分子為公司 AI 相關占比 × 營收 ×（1 − 非電源占比）；分母為與台達電模型相同的 AI 電源市場（含 ASIC 機架）")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh", "光寶有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("aip", "AI 電源營收", "NT$B", {"C": "=a25_aip", **{c_(y): f"={c_(y)}{R['pmn']}*{c_(y)}{R['sh']}" for y in BU}}, fmt="#,##0.0")
    row("ai", "AI 相關營收（＝AI 電源 ÷（1 − 非電源占比））", "NT$B", {"C": "=a25_ai", **{c_(y): f"={c_(y)}{R['aip']}/(1-x_np)" for y in BU}}, fmt="#,##0.0",
        note="非電源部分（液冷、AI 光電）隨 AI 電源同比例成長（Assumed）")
    sec_("B. 營收分部（官方三大事業群）與合計")
    gs = lambda seg, y: f"g_{seg}{P['gsuf']}{y % 100}"
    row("cn", "  雲端及物聯網：非 AI", "NT$B", {"C": "=a25_cn", "D": "=a26_cn", **{c_(y): f"={c_(y - 1)}{r}*(1+{gs('cn', y)})" for y in BU[1:]}}, fmt="#,##0.0",
        note="一般伺服器與網通電源、車用、工控、IoT；AI 相關（上列）為本分部的命題子列")
    row("cl", "雲端及物聯網", "NT$B", {c_(y): f"={c_(y)}{R['ai']}+{c_(y)}{R['cn']}" for y in FYS}, fmt="#,##0.0", note="＝AI 相關＋非 AI（子列合計＝分部）")
    row("op", "光電", "NT$B", {"C": "=a25_op", "D": "=a26_op", **{c_(y): f"={c_(y - 1)}{r}*(1+{gs('op', y)})" for y in BU[1:]}}, fmt="#,##0.0")
    row("ic", "資訊及消費性電子", "NT$B", {"C": "=a25_ic", "D": "=a26_ic", **{c_(y): f"={c_(y - 1)}{r}*(1+{gs('ic', y)})" for y in BU[1:]}}, fmt="#,##0.0")
    row("nai", "非 AI 營收（雲端非 AI＋光電＋資訊及消費性電子）", "NT$B", {c_(y): f"={c_(y)}{R['cn']}+{c_(y)}{R['op']}+{c_(y)}{R['ic']}" for y in FYS}, fmt="#,##0.0")
    row("rev", "營收", "NT$B", {c_(y): f"={c_(y)}{R['cl']}+{c_(y)}{R['op']}+{c_(y)}{R['ic']}" for y in FYS}, fmt="#,##0.0", note="＝三大事業群合計")
    row("chk", "檢查：分部合計 − 合併營收（FY2025 實績、FY2026 錨點）", "NT$B", {"C": f"=C{R['rev']}-a25_rev", "D": f"=D{R['rev']}-a26_rev"}, fmt="0.000")
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("aish", "AI 相關 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['ai']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("pgw", "每 GW 光寶 AI 相關營收", "US$M/GW", {c_(y): f"={c_(y)}{R['ai']}/fx/{c_(y)}{R['gw']}*1000" for y in BU}, fmt="#,##0")
    sec_("C. 損益")
    row("gmn", "其他營收毛利率 ＝ 錨點毛利率 − 差距 × AI 占比（FY2026 校準）", "%", {"D": f"=a26_gp/D{R['rev']}-{P['d']}*D{R['aish']}"}, fmt="0.0%",
        note="Derived：讓 FY2026 毛利率等於錨點；AI 相關毛利率＝其他＋差距")
    row("gma", "AI 相關毛利率 ＝ 校準值 ＋ 額外改善", "%", {"D": f"=D{R['gmn']}+{P['d']}", **{c_(y): f"=$D${R['gmn'] + 1}+{P['gmu']}_{y % 100}" for y in BU[1:]}}, fmt="0.0%",
        note="額外改善為 800V 電源櫃與組合（Assumed；情境 A 高、C 低）")
    row("gp", "毛利", "NT$B", {"C": "=a25_gp", "D": "=a26_gp", **{c_(y): f"={c_(y)}{R['ai']}*{c_(y)}{R['gma']}+{c_(y)}{R['nai']}*$D${R['gmn']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("gm", "毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("opb", "營業費用（基準路徑）", "NT$B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,{P['phi']}*{c_(y)}{R['g']}))" for y in BU[1:]}}, fmt="#,##0.0")
    row("opx", "營業費用", "NT$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("oi", "營業利益", "NT$B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS}, fmt="#,##0.0")
    row("oim", "營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("nop", "營業外淨額", "NT$B", {"C": "=a25_nop", "D": "=a26_nop", **{c_(y): "=nop_f" for y in BU[1:]}}, fmt="#,##0.0")
    row("nir", "歸屬母公司淨利 ÷ 稅前", "%", {"C": "=a25_ni/a25_pt", "D": "=a26_ni/a26_pt", **{c_(y): f"={P['nir']}" for y in BU[1:]}}, fmt="0.0%")
    row("ni", "歸屬母公司淨利", "NT$B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"=({c_(y)}{R['oi']}+{c_(y)}{R['nop']})*{c_(y)}{R['nir']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("sh_", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in BU[1:]}}, fmt="0.0000")
    row("eps", "EPS", "NT$", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['sh_']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("nim", "淨利率（歸屬母公司淨利 ÷ 營收）", "%", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    # FY2030–32：收斂法（上游只到 2029；非驅動因子推導）
    fg, fm = f"fade_g{s}", f"fade_m{s}"
    for y in FADE:
        c, pc, k = FC[y], FC[y - 1], y - 2029
        ws[f"{c}{R['g']}"] = f"=$G{R['g']}+({fg}-$G{R['g']})*{k}/3"
        ws[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
        ws[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({fm}-$G{R['nim']})*{k}/3"
        ws[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
        ws[f"{c}{R['sh_']}"] = f"={pc}{R['sh_']}*(1+sh_g)"
        ws[f"{c}{R['eps']}"] = f"={c}{R['ni']}/{c}{R['sh_']}"
        ws[f"{c}{R['epsg']}"] = f"={c}{R['eps']}/{pc}{R['eps']}-1"
        for key, fmt_ in (("g", "0.0%"), ("rev", "#,##0.0"), ("nim", "0.0%"), ("ni", "#,##0.0"), ("sh_", "0.0000"), ("eps", "#,##0.00"), ("epsg", "0.0%")):
            ws[f"{c}{R[key]}"].number_format = fmt_; ws[f"{c}{R[key]}"].fill = FADEFILL
    ws.cell(R["rev"], 11, "FY2030 起為收斂法：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到），非驅動因子推導")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 光寶科損益（十億新台幣；EPS 新台幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1H26 財報＋3Q26 月營收＋假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。顆數係數從 CY2028 開始；份額相對值、AI 毛利率額外改善從 FY2027 起依情境取高／基準／低值"
PL["A2"] = "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 J 節），非驅動因子推導"
PB = {}; r0 = 75
SCN_T = {"A": "情境 A（樂觀）：顆數基準（tsmc 係數 A＝1.0）；份額相對值、AI 毛利率額外改善取高值",
         "B": UMT("情境 B（基準）：tsmc 係數 B（CY2028 ×{28}、CY2029 ×{29}）；公司特有變數取基準"),
         "C": '="情境 C（保守）：tsmc 係數 C（CY2028 ×"&TEXT(um28_C,"0.00")&"、CY2029 ×"&TEXT(um29_C,"0.00")&"）；份額相對值、AI 毛利率額外改善取低值"'}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **SCN_P[s])
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目"] + YH[1:])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("ai", "  AI 相關營收（AI 電源、BBU、液冷）", "NT$B", "#,##0.0"),
        ("cl", "  雲端及物聯網", "NT$B", "#,##0.0"), ("cn", "    其中非 AI", "NT$B", "#,##0.0"), ("op", "  光電", "NT$B", "#,##0.0"), ("ic", "  資訊及消費性電子", "NT$B", "#,##0.0"),
        ("nai", "  非 AI 營收", "NT$B", "#,##0.0"), ("aish", "  AI 相關 ÷ 營收", "%", "0.0%"), ("gm", "毛利率", "%", "0.0%"), ("oim", "營業利益率", "%", "0.0%"),
        ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("nim", "  淨利率", "%", "0.0%"), ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
LONGK = ("rev", "g", "ni", "nim", "eps", "epsg")
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in SUMK:
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS + (FADE if key in LONGK else ()):
            if key in ("g", "epsg") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
            if y in FADE: PL[f"{FC[y]}{sr}"].fill = FADEFILL
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
IN.cell(INROW["fade_mA"], 5, f"=PL!G{SUMR[('A', 'nim')]}")
IN.cell(INROW["fade_mB"], 5, f"=(PL!G{SUMR[('B', 'nim')]}+nim_avg)/2")
for k in ("fade_mA", "fade_mB"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（NT$B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  情境 B：AI 相關差（NT$B）", f"D{PB['B']['ai']}-a26_ai"),
               ("  情境 B：毛利差（NT$B）", f"D{PB['B']['gma']}*D{PB['B']['ai']}+D{PB['B']['gmn']}*D{PB['B']['nai']}-a26_gp")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 75, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13

# ---------------- Units：AI 電源市場（每 kW 內容取自台達電模型）、光寶份額與台達電份額合計 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — AI 電源市場（每 kW 內容口徑與台達電模型一致，唯讀 delta/dist；本專案權威在台達電模型）、光寶有效份額與光寶＋台達電份額合計（情境 B）。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）"
B_ = PB["B"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("gw", "部署 GW（情境 B）", "GW", lambda y: f"=PL!{FC[y]}{B_['gw']}", "0.0", "AI IT 資本支出 × 顆數係數 B ÷ 每 GW IT 資本支出"),
        ("pkw", "AI 電源內容（台達電模型）", "US$/kW", lambda y: f"=PL!{FC[y]}{B_['pkw']}", "#,##0", "唯讀 delta/dist In 頁（2026–27 Derived，2028 起 Assumed）"),
        ("prk", "每架 AI 電源內容（以 VR200 每 GW 架數換算）", "US$K/架", lambda y: f"=PL!{FC[y]}{B_['pkw']}*1000000/racks_vr/1000", "#,##0", ""),
        ("pmk", "AI 電源市場", "US$B", lambda y: f"=PL!{FC[y]}{B_['pmk']}", "#,##0.0", "含 ASIC 機架（假設每 kW 內容相同）"),
        ("sh", "光寶有效份額", "%", lambda y: f"=PL!{FC[y]}{B_['sh']}", "0.0%", "FY2026 以公司 AI 相關占比 ×（1 − 非電源占比）校準"),
        ("dsh", "台達電有效份額（台達電模型）", "%", lambda y: f"=d_sh{y % 100}", "0.0%", "唯讀 delta/dist Units 頁；台達電份額相對值不隨情境變動"),
        ("tsh", "光寶＋台達電份額合計", "%", lambda y: f"=PL!{FC[y]}{B_['sh']}+d_sh{y % 100}", "0.0%", "應低於 100%；其餘為 Flex、群電、康舒、Vertiv、麥格米特等"),
        ("osh", "其他廠商份額（＝1 − 合計）", "%", lambda y: f"=1-PL!{FC[y]}{B_['sh']}-d_sh{y % 100}", "0.0%", ""),
        ("aip", "光寶 AI 電源營收", "US$B", lambda y: f"=PL!{FC[y]}{B_['aip']}/fx", "#,##0.00", ""),
        ("ai", "光寶 AI 相關營收（含液冷等非電源）", "US$B", lambda y: f"=PL!{FC[y]}{B_['ai']}/fx", "#,##0.00", ""),
        ("rat", "光寶 AI 電源營收 ÷ 台達電 AI 電源營收（份額比）", "x", lambda y: f"=PL!{FC[y]}{B_['sh']}/d_sh{y % 100}", "0.00", "同一市場，故等於份額比"),
        ("pgw", "每 GW 光寶 AI 相關營收", "US$M/GW", lambda y: f"=PL!{FC[y]}{B_['pgw']}", "#,##0", "")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：光寶與台達電讀同一個 AI 電源市場（部署 GW × 台達電模型每 kW 內容）。FY2026 光寶有效份額約一成八（AI 相關扣除一成非電源）、台達電約五成八，合計約七成六，與凱基「台達電 60–65%、光寶與 Flex 第二梯隊」相符；台達電模型的份額逐年下降（光寶、Flex、中國廠追趕），本模型光寶份額相對值在情境 A 上升、B 持平、C 下降，CY2029 合計約六成三（C）到七成二（A），其餘留給其他廠商，合計不超過 100%。").font = BOLD
UNOTE = ur
UN.column_dimensions["A"].width = 66; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考。本版未做先驗，無 Andy 合理 P/E 對照"
V["A2"] = "循環位置：光寶科不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照台達電；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-11-20 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "0.00"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（stockanalysis，10-22）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis，10-22）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 三情境差異只來自份額相對值、AI 毛利率額外改善（顆數係數從 CY2028 開始）"
CY0 = O + 12
V.cell(CY0, 1, "2. 循環位置（本模型營收最高年；FY(t)＝CY(t)）").font = BOLD
hdr(V, CY0 + 1, ["情境", "營收最高年（FY2026–FY2029）", "FY2027 判定", "規則倍數（P/E）", "見頂年是否未知", "說明"])
CYR = {}
for i, s in enumerate(SC, CY0 + 2):
    rr = f"PL!D{PB[s]['rev']}:G{PB[s]['rev']}"
    V.cell(i, 1, s); CYR[s] = i
    V.cell(i, 2, f"=INDEX({{2026,2027,2028,2029}},MATCH(MAX({rr}),{rr},0))")
    V.cell(i, 3, '=IF(B{0}=2029,"中段",'.format(i) + CP.excel_rule("2027", f"B{i}") + ")")
    V.cell(i, 4, f'=IF(C{i}="見頂",pe_peak,IF(C{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 5, f'=IF(B{i}=2029,"是：營收到觀測期末仍在增加","否")')
    V.cell(i, 6, "tools/cycle_position.py excel_rule；營收最高年取代設備市場見頂年" if s == "A" else "同上")
R30 = CY0 + 6
V.cell(R30, 1, "3. 規則值隱含股價（新台幣；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數（參考，不是目標價）").font = BOLD
hdr(V, R30 + 1, ["情境", "FY2027 EPS", "（同左）", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2027 EPS"])
VAL = {}
for j, s in enumerate(SC):
    i = R30 + 2 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f"=B{i}").number_format = "0.00"
    V.cell(i, 4, f"=D{CYR[s]}").number_format = "0.0"
    V.cell(i, 5, f"=C{i}*D{i}").number_format = "0.00"
    V.cell(i, 6, f"=E{i}/px-1").number_format = "0%"
    V.cell(i, 7, f"=px/C{i}").number_format = "0.0"
    for c in range(1, 8): V.cell(i, c).fill = KEY
    VAL[s] = i
W0 = R30 + 6
V.cell(W0, 1, "4. What must be true：FY2027 年底價 ＝ 現價 ×（1＋報酬）所需的倍數（FY2028 EPS；約 2027 年底的價格看下一年 EPS）").font = BOLD
hdr(V, W0 + 1, ["FY2027 年底價 ÷ 現價", "所需倍數（÷ FY2028 EPS，A）", "所需倍數（÷ FY2028 EPS，B）", "所需倍數（÷ FY2028 EPS，C）", "對照：十年中位數"])
vr = W0 + 2
for x in (1.0, 1.1, 1.21, 1.5, 2.0):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    for j, s in enumerate(SC):
        V.cell(vr, 2 + j, f"=px*A{vr}/PL!F{SUMR[(s, 'eps')]}").number_format = "0.0"
    V.cell(vr, 5, "=pe_mid").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝一年約 21%。所需倍數低於歷史中位數時，現價相對便宜；倍數是否合理，另看前瞻 P/E 歷史（Bloomberg）。本版未做先驗，無 Andy 合理 P/E 對照。")
WMT_NOTE = vr
RB0 = vr + 3
# 十年 P/E：自算＝digrin 12 月未調整價格 ÷ 年度 EPS（wearn）；HiStock 12 月 P/E（2021–2025）只作核對
PX_DEC = [48.60, 40.60, 40.60, 49.35, 49.80, 63.80, 63.80, 117.00, 99.50, 163.50]
EPS_Y = [4.05, 1.13, 3.42, 4.03, 4.31, 6.01, 6.19, 6.36, 5.21, 6.64]
PE_SELF = [f"={p}/{e}" for p, e in zip(PX_DEC, EPS_Y)]
PE_HIS = [None] * 5 + [10.89, 11.39, 18.03, 18.53, 25.95]
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "自算（digrin 12 月未調整價格 ÷ 年度 EPS）", "vals": PE_SELF, "tag": "Derived（EPS：wearn 2016–2025；10 年）"},
    {"label": "HiStock（12 月 P/E）", "vals": PE_HIS, "tag": "Interested-party（資料商；只有 2021–2025，只作核對，不採用）", "use": False}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。採用自算（10 年）；HiStock 只有 2021–2025，與自算同量級，只作核對；companiesmarketcap 光寶頁無法取得（網站錯誤）。2016–2022 年光寶為低成長消費電子與電源零組件公司（約 10–12x，2017 年 EPS 1.13 含一次性損失使 P/E 偏高），AI 前後倍數口徑不同，規則值可能低估 AI 期的合理倍數。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025", (V.cell(RB0 + 5, 1).value, V.cell(RB0 + 14, 1).value)
PE10 = f"$B${RB0 + 5}:$B${RB0 + 14}"
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# 0. 目標價（Andy 2026-10-25 11:28／11:53：DCF 與 Comparable 加權；列標籤依工作單逐字；B／C／D＝A 樂觀／B 基準／C 保守）
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
V.cell(4, 1, "0. 目標價").font = BOLD
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
# v0.4：0.1 節改為標準版 DCF（FCFF＋WACC）摘要（tools/fcff_dcf.py），明細在 DCF 頁；原 0.1 節占第 5–24 列，摘要 18 列（第 5–22 列），0.2 節起位置不變
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.4）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY2027 起整年）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md v1.0")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂法只有淨利）由淨利還原：EBIT＝淨利 ÷ nir_f − nop_f（nir_f＝歸屬母公司淨利 ÷ 稅前）。"
              "NOPAT＝EBIT ×（1 − tax_w）；營業外收益不進 NOPAT，現金與長期投資另在評價時加入。折舊攤銷、營運資金：近三年實績占營收比例（In 頁 fc_da、fc_wc）；"
              "資本支出：公司 2026 年指引 197 億元 ÷ FY2026 營收（fc_cx），FY2029 起線性收斂到 FY2032 穩態 fc_cx_ss。")
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{FC[y]}{PB[s_]['ni']}/nir_f-nop_f"
DPATHS = [dict(name=s_, label=SCN_T[s_], rev={y: f"PL!{FC[y]}{PB[s_]['rev']}" for y in FY_X}, rev0=f"PL!{FC[2026]}{PB[s_]['rev']}",
               ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nir_f − nop_f",
               stub_fcff=f"(PL!{FC[2026]}{PB[s_]['oi']}*(1-tax_w)+PL!{FC[2026]}{PB[s_]['rev']}*(fc_da-fc_cx-fc_cx_d)-fc_wc*(PL!{FC[2026]}{PB[s_]['rev']}-PL!{FC[2025]}{PB[s_]['rev']}))*stub_frac") for s_ in SC]
# 第三輪修正（fixes_round3 第 2、25 項）：stub 期（2026-10-01～12-31）FCFF＝含 stub 期的會計年度 FY2026（日曆年）FCFF × stub_frac，不用 FY2027 全年
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, conv_from=2029, title="三情境 FCFF 明細（NT$B；會計年度＝日曆年，FY2027 起整年）", fmt="#,##0.0", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="74.365-0.139383+(1.6172+0.89637+0.878795+11.185301)-(41.885+5)-(0.487+0.835)-0.828",
                             nc_note="2026-09-30 資產負債表（NT$B）：現金 74.365 − 存入保證金 0.139＋非營業投資（非流動透過損益 1.617＋透過其他綜合損益 0.896＋流動透過損益中的認股權證與可轉債 0.879＋權益法 11.185；質押之攤銷後成本 0.453 不計）− 借款（41.885＋5.000）− 租賃（0.487＋0.835）− 非控制權益 0.828") + 1
DCFW.column_dimensions["A"].width = 60; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="0.00",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.4；明細見 DCF 頁；B／C／D＝A 樂觀／B 基準／C 保守）", beta_note="自算產業 β 重新加槓桿")
for _k in ("pvx", "pvtv", "ev", "nc"):
    for _c in "BCD": V[f"{_c}{SDCF[_k]}"].number_format = "#,##0.0"
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], h1=SDCF["h"])
EPSR = {}
_D12, _DTP = SDCF["v12"], SDCF["dcf"]
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E；非 A 股公司，同業不放 A 股）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
PEERS = [("台達電（Delta Electronics）", "2308.TW", "=900/59.9605", "2026-11-20"), ("Vertiv", "VRT", "=166.24/9.8152", "2026-11-20"),
         ("Eaton", "ETN", "=311.33/16.44", "2026-11-20"), ("Flex", "FLEX", "=66.24/7.1394", "2026-11-20")]
PEER_SRC = {"2308.TW": "Yahoo 2026-11-17（3Q26 財報後；本年度與下年度共識依月份加權到 12-23）：未來 12 個月 EPS 59.96 元", "VRT": "Yahoo 2026-11-17（3Q26 財報後；本年度與下年度共識依月份加權到 12-23）：未來 12 個月 EPS 9.82 美元",
            "ETN": "Yahoo 2026-11-17（3Q26 財報後；本年度與下年度共識依月份加權）：未來 12 個月 EPS 16.44 美元", "FLEX": "stockanalysis 預測頁（S&P Global）2026-11-24，FY2027（2027-03 止）5.04、FY2028 7.91 依月份加權：未來 12 個月 EPS 7.14 美元"}
for i, (nm, tk, pe, dt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, f"第三輪修正；px1120：P/E＝Yahoo Finance 日線收盤 2026-11-20（v0.4.6 為 11-13 收盤；v0.4.5 為 11-05 收盤）÷ 資料商前瞻 EPS（{PEER_SRC[tk]}）"); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
V.cell(33, 1, "未列入（資料過舊）：群電 6412.TW 前瞻 P/E 13.6x（stockanalysis 快取 2026-09-04）；康舒 6282.TW 前瞻 P/E：未找到。麥格米特 002851.SZ 為 A 股，依規則不列")
tset(34, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "AI 資料中心電源與電氣同業：台達電、Vertiv、Eaton、Flex（券商常用比較組；台達電模型的同業名單也含光寶）")
tset(35, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s}*(ntm_w27*PL!{FC[2027]}{SUMR[(s, 'eps')]}+(1-ntm_w27-ntm_w29)*PL!{FC[2028]}{SUMR[(s, 'eps')]}+ntm_w29*PL!{FC[2029]}{SUMR[(s, 'eps')]})" for s in SC), None, None], "0.00",
     "目標時點＝現價日＋12 個月，起算未來 12 個月；FY2027／28／29 的比例由現價日自動算（In 頁 ntm_w27、ntm_w29；全專案統一）。前一版為 2／12 × FY2027＋10／12 × FY2028")
tset(36, "comptp", "Comparable 目標價", ["=B34*B35", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(38, 1, "0.3 結論").font = BOLD
hdr(V, 39, ["項目", "數值", "", "", "說明"])
tset(40, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{_DTP}+(1-tp_w_dcf)*B36", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
tset(41, "comp2", "Comparable 目標價（市場主流同業法）", ["=B36", None, None], "0.00")
tset(42, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "stockanalysis（S&P Global）：12 位分析師平均 314.25（頁面時間 2026-10-22，第三季財報前；當時的 EPS 共識 12.97 元，現在是 15.23 元，兩者不同一時點）")
tset(43, "upw", "上檔空間：加權目標價", ["=B40/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-11-20 收盤；Yahoo Finance 日線收盤）")
tset(44, "upc", "上檔空間：Comparable 目標價", ["=B41/px-1", None, None], "0.0%")
tset(45, "geps", "與市場共識目標價的差距：EPS 因素", ["=B35/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝In 頁 cons_feps（2026-12-23，現在起算 12 個月；本模型是一年後起算 12 個月，期間不同）")
tset(46, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B34-1", None, None], "0.0%")
V["E46"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B34,"0.0")&"x"'
tset(47, "band", "價格帶（DCF 保守～樂觀）", [f'=TEXT(D{_D12},"0.00")&"～"&TEXT(B{_D12},"0.00")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(48, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [(lambda e: f"=IF(px/{e}<MIN({PE10}),0,IF(px/{e}>MAX({PE10}),1,PERCENTRANK({PE10},px/{e})))")(f"PL!{FC[2028]}{SUMR[(s, 'eps')]}") for s in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 6 節自算）的分位；只作檢查，不進目標價")
V.cell(49, 1, "目標價方法")
# v0.4.8：長說明改文字公式（每段字串 ≤120 字；Excel 字串常數上限 255），情境 B 係數讀 um28_B／um29_B
def _FT49(t):
    out = []
    for k, part in enumerate(t.split("{28}／{29}")):
        if k:
            out.append('TEXT(um28_B,"0.00")&"／"&TEXT(um29_B,"0.00")')
        out += ['"' + part[a:a + 120].replace('"', '""') + '"' for a in range(0, len(part), 120)]
    return "=" + "&".join(out)
V["B49"] = _FT49("DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），"
            "g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；ke＝rf＋β ×（ERP 5%＋台灣國家風險溢酬），β 為自算產業 β（TW 散熱／電源同業中位數，Blume 調整）依光寶 D／E 重新加槓桿；"
            "資本支出用公司 2026 年指引（197 億元，含德州廠；越南新產線未含）占營收比例，FY2029 起收斂到穩態（DCF 頁）。"
            "Comparable：台達電、Vertiv、Eaton、Flex 前瞻 P/E 中位數（不放 A 股）；台達電與 Vertiv 的 AI 占比與市占較高、歷來倍數高於光寶，光寶十年 P/E 中位數約 12x，Comparable 可能偏高估。"
            "情境對應：A＝樂觀（顆數基準、份額與 AI 毛利率高值）、B＝基準（顆數 ×{28}／{29}、基準）、C＝保守（顆數打折更多，係數見 In 頁 um28_C、um29_C；低值）")
for r_ in (_DTP, 36, 40):
    V[f"B{r_}"].fill = KEY
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 16

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 B＝基準輸入；有效份額、其他營收毛利率在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、AI 相關營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 AI 相關", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 AI 相關", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("份額流失（低）", "份額相對值 2027 0.85、2028 0.80、2029 0.75（台達電、Flex、中國廠競爭）", dict(rel="RLO")),
         ("份額提升（高）", "份額相對值 2027 1.10、2028 1.20、2029 1.25（新 CSP 客戶、800V 電源櫃）", dict(rel="RHI")),
         ("電源內容 低", "每 kW：2026 380、2027 500、2028–29 550（台達電模型低值）", dict(pkw="PKLO")),
         ("電源內容 高", "每 kW：2026 520、2027 700、2028 800、2029 850（台達電模型高值）", dict(pkw="PKHI")),
         ("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出 ×0.8", dict(mf="mf_lo")), ("AI 部署 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("AI 毛利率差距 8pt", "AI 相關毛利率只高 8 個百分點", dict(d="d_ai_lo")), ("AI 毛利率差距 16pt", "高 16 個百分點", dict(d="d_ai_hi")),
         ("AI 毛利率額外改善 低", "2027 −1pt、2028 −1.5pt、2029 −2pt", dict(gmu="GULO")), ("AI 毛利率額外改善 高", "2027 +1pt、2028 +1.5pt、2029 +2pt", dict(gmu="GUHI")),
         ("非 AI 分部成長 低", "雲端非 AI、光電 0%；資訊及消費性電子 −5%（2027–29）", dict(gsuf="LO")), ("非 AI 分部成長 高", "雲端非 AI、光電 +10%；資訊及消費性電子 +5%", dict(gsuf="HI")),
         ("營業費用率 +1pt", "營業費用額外 +1% × 營收", dict(opxa="opx_adj_hi")),
         ("營業費用彈性 1.0", "基準 0.7", dict(phi="phi_hi")),
         ("淨利 ÷ 稅前 0.73", "基準 0.76", dict(nir="nir_f_lo")), ("淨利 ÷ 稅前 0.78", "", dict(nir="nir_f_hi"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "ai", 2027, "#,##0.0"), ("E", "gm", 2027, "0.0%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.0"), ("I", "ai", 2028, "#,##0.0"), ("J", "gm", 2028, "0.0%"), ("K", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"G{i}"] = f"=F{i}/F$4-1"; SE[f"L{i}"] = f"=K{i}/K$4-1"
    for c in "GL": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 B）", "PL 區塊 B", PB["B"], "PL!")
base_row = 50; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 B）", scn="B", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "情境 A（全部）", "顆數係數 A＋份額相對值、AI 毛利率額外改善高值", PB["A"], "PL!")
put_case(nn + 1, "情境 C（全部）", "顆數係數 C＋份額相對值、AI 毛利率額外改善低值", PB["C"], "PL!")
SENS_LAST = nn + 1; SENS_NOTE = nn + 3
SE.cell(nn + 3, 1, "讀法：基準為情境 B（顆數係數 B 從 CY2028 起）。每個案例的 FY2026 有效份額與其他營收毛利率依該案例重算，所以 FY2026 恆等於錨點；「電源內容」案例的 FY2026 份額會反向調整（內容低 → 份額高），所以只影響 FY2027 起的成長路徑。AI 相關中非電源占比（x_np）只影響份額，不影響營收與 EPS，未列入。")
TPS0 = nn + 5
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt="0.00",
                    title="目標價參數敏感度（v0.4 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=True)
TPS_LAST = _tvs[1]
USD_ROW = next(r for r in range(_tvs[0], _tvs[1] + 1) if SE.cell(r, 1).value == "美元口徑折現")   # 第二輪修正：Sens「美元口徑折現」列
assert TPS_LAST < 50, TPS_LAST
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識（MarketScreener、stockanalysis）、台達電模型的 AI 電源市場與份額、凱基份額。只作事後對照，不為對上數字而調參數。FY2027 起共識只有一個來源"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0.00", pt=False, gap=True):
    global rr_
    RC.cell(rr_, 1, label)
    if ref is not None: RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        if ref is not None and gap:
            L = chr(64 + cv)
            RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y: (lambda s: f"=PL!{FC[y]}{PB[s][key]}")
RC.cell(rr_, 1, "A. 共識（校準未使用）").font = BOLD; rr_ += 1
rec("FY2026 營收 vs 共識（MarketScreener）", "=cons_rev26", pl("rev", 2026), "MarketScreener（參考價 2026-10-22）", "stockanalysis 2,193 億", fmt="#,##0.0")
rec("FY2026 EPS vs 共識（MarketScreener）", "=cons_eps26", pl("eps", 2026), "MarketScreener", "stockanalysis 10.81（11 家）；3Q26 財報（10-30 前後）前")
rec("FY2027 營收 vs 共識（MarketScreener）", "=cons_rev27", pl("rev", 2027), "MarketScreener", "", fmt="#,##0.0")
rec("FY2027 EPS vs 共識（MarketScreener）", "=cons_eps27", pl("eps", 2027), "MarketScreener", "差距說明見 README（部署 GW 2027 年約 1.8 倍）")
rec("FY2028 營收 vs 共識（MarketScreener）", "=cons_rev28", pl("rev", 2028), "MarketScreener", "", fmt="#,##0.0")
rec("FY2028 EPS vs 共識（MarketScreener）", "=cons_eps28", pl("eps", 2028), "MarketScreener", "")
RC.cell(rr_, 1, "B. AI 電源市場與份額（與台達電模型一致性檢查）").font = BOLD; rr_ += 1
rec("CY2026 AI 電源市場（US$B）vs 台達電模型（情境 A）", "=d_pmk26", pl("pmk", 2026), "delta/dist Units 頁（唯讀）", "情境 A 應為 0%（同一部署 GW × 同一每 kW 內容）", fmt="#,##0.0")
rec("CY2027 AI 電源市場（US$B）vs 台達電模型（情境 A）", "=d_pmk27", pl("pmk", 2027), "同上", "", fmt="#,##0.0")
rec("CY2028 AI 電源市場（US$B）vs 台達電模型（情境 A）", "=d_pmk28", pl("pmk", 2028), "同上", "情境 B、C 低於台達電情境 A：顆數係數", fmt="#,##0.0")
for y in BU:
    rec(f"CY{y} 光寶＋台達電 AI 電源有效份額合計", None, (lambda yy: (lambda s: f"=PL!{FC[yy]}{PB[s]['sh']}+d_sh{yy % 100}"))(y), "本模型＋delta/dist Units 頁",
        "應低於 100%；其餘為 Flex、群電、康舒、Vertiv、麥格米特等" if y == 2026 else "—", fmt="0.0%")
rec("FY2026 台達電模型份額 vs 凱基台達電市占（中點）", "=kgi_dsh", lambda s: "=d_sh26", "凱基 2025-09（Interested-party）", "口徑不同：模型分母含 ASIC 機架、HVDC、BBU", fmt="0.0%", pt=True)
rec("CY2027 光寶 AI 電源營收 ÷ 台達電 AI 電源營收", None, lambda s: f"=PL!E{PB[s]['sh']}/d_sh27", "本模型＋delta/dist", "同一市場，等於份額比", fmt="0.00")
rec("CY2027 每 GW 光寶 AI 相關營收（US$M）", None, pl("pgw", 2027), "—", "台達電模型 CY2027 每 GW AI 營收（電源＋液冷）約 470", fmt="#,##0")
RC.cell(rr_, 1, "C. 校準").font = BOLD; rr_ += 1
rec("其他營收毛利率（Derived）", None, lambda s: f"=PL!D{PB[s]['gmn']}", "FY2026 錨點", "AI 相關毛利率＝此值＋d_ai", fmt="0.0%")
rec("FY2027 毛利率 vs FY2026（百分點）", "=a26_gp/a26_rev", pl("gm", 2027), "錨點", "AI 占比上升使毛利率上升", fmt="0.0%", pt=True)
rec("FY2027 營業利益率 vs 2Q26 實績 15.6%（百分點）", "=8.203/52.703", pl("oim", 2027), "stockanalysis 2Q26", "", fmt="0.0%", pt=True)
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E15", "—", "3Q26 財報 10-30 前後公布", fmt="0.00")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.cell(rr_, 1, "E. 目標價對帳（模型欄為情境加權值，只填 A 欄）").font = BOLD; rr_ += 1
for lab, ref, mdl, src in (("12 個月後的前瞻 EPS（情境加權）vs 共識前瞻 EPS", "=cons_feps", f"=Val!B{T['feps']}", "stockanalysis（S&P Global）2026-12-23"),
                           ("目標價（DCF 與 Comparable 加權）vs 市場共識目標價", "=cons_tp", f"=Val!B{T['tpw']}", "stockanalysis（S&P Global）12 位分析師"),
                           ("Comparable 目標價 vs 市場共識目標價", "=cons_tp", f"=Val!B{T['comptp']}", "同上")):
    RC.cell(rr_, 1, lab); RC.cell(rr_, 2, ref).number_format = "0.00"; RC.cell(rr_, 3, mdl).number_format = "0.00"
    RC.cell(rr_, 4, f"=C{rr_}/B{rr_}-1").number_format = "0.0%"; RC.cell(rr_, 9, src); RC.cell(rr_, 10, "共識只作對帳，不作校準"); rr_ += 1
RC.cell(rr_, 1, "F. 營收分部（v0.2：官方三大事業群；共識的分部預估：未找到）").font = BOLD; rr_ += 1
rec("FY2026 雲端及物聯網年增 vs 公司「雲端運算全年年增超過 70%」", 0.70, lambda s: f"=PL!D{PB[s]['cl']}/PL!C{PB[s]['cl']}-1", "富果 2026-07-31（公司法說，Interested-party）",
    "口徑不同：公司說的是雲端運算（雲端及物聯網的一部分）；FY2026 雲端及物聯網年增由錨點推得", fmt="0.0%", pt=True)
for lab, v, note in (("2Q26 雲端及物聯網營業利益率（實績）", "=6.9/28.9", "營業利益 69 億、季增 102%"), ("2Q26 光電營業利益率（實績）", "=0.729/8.0", "營業利益 7.29 億"),
                     ("2Q26 資訊及消費性電子營業利益率（實績）", "=1.4/15.8", "營業利益 14 億"),
                     ("2Q26 三事業群營業利益合計 − 合併營業利益（未分攤，NT$B）", "=6.9+0.729+1.4-8.203", "負向未分攤費用；本模型營業利益仍由合併毛利率與費用推導，分部利益只作對帳")):
    RC.cell(rr_, 1, lab); RC.cell(rr_, 2, v).number_format = "0.0%" if "率" in lab else "0.00"
    RC.cell(rr_, 9, "Investing.com 2026-07-31（Lite-On Q2 2026 slides 摘要）"); RC.cell(rr_, 10, note); rr_ += 1
RECON_LAST = rr_ - 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝光寶科財報、月營收公告與法說會，經資料商與媒體轉述；券商與媒體估計皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("二手：優分析 2026-07-31（2Q26、1H26 損益、雲端與物聯網營收與營業利益）", UA2Q),
        ("二手：富果 2026-07-31 法說摘要（AI 占比超過 30%、BBU 占雲端 20–25%、800V 時程、資本支出 180 億、產能）", FUG2Q),
        ("二手：優分析 2026-02-25（FY2025、4Q25 損益、AI 占比超過 20%）", UAFY),
        ("二手：富果 2026-02-25 法說摘要（FY2025 部門占比、2026 指引、資本支出）", FUGFY),
        ("二手：technews 2026-10-08（9 月營收 188.48 億、前 9 月 1,535.59 億）", TN9),
        ("資料商：nstock（10-22 收盤、9 月營收）", NST),
        ("資料商：stockanalysis（現價、近 12 月與前瞻 P/E、股數、共識目標價；同業前瞻 P/E）", SA),
        ("資料商：stockanalysis 季度與年度損益（營收、毛利、營業利益、淨利、稅前淨利率）", SAQ),
        ("資料商：stockanalysis forecast（2026-09-23 目標價區間、FY2026 營收與 EPS）", SAF),
        ("資料商：MarketScreener（FY2026–28 共識營收、淨利、EPS）", MSV),
        ("資料商：wearn（2012–2025 年度 EPS、淨利率、ROE）", WEARN),
        ("資料商：digrin（2014–2025 年 12 月價格，未調整）", DIGRIN),
        ("資料商：HiStock（12 月 P/E 2021–2025）", HIS),
        ("券商：凱基 Power supply sector 2025-09-26（台達電市占 60–65%、光寶第二梯隊、每架電源內容）", KGI),
        ("市場層：markets/network、markets/chip_bridge、tsmc 成品；delta 成品（AI 電源每 kW 內容、台達電份額，本專案權威）（本 repo，唯讀）", ""),
        ("無法取得：companiesmarketcap 光寶 P/E 頁（網站錯誤）；10-23 收盤；7、8 月個別營收", "未找到"),
        ("待補（人工）：3Q26 財報與法說（10-30 前後）；10 月營收（11-10 前後）；部門別毛利率；AI 電源與 BBU 的季度金額；光寶 AI 電源市占的量化來源；資本支出與折舊路徑；前瞻 P/E 十年歷史（Bloomberg）；FY2027 起共識第二來源", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("光寶科（2301.TW）個股模型 v0.2（AI 半導體 Project：電源與散熱次產業；AI 伺服器電源 PSU、電源櫃、BBU）　2026-10-28", True),
 ("版本：v0.2（2026-10-28：依個股模型原則重建營收層——營收列改為官方三大事業群〔雲端及物聯網、光電、資訊及消費性電子〕，AI 相關為雲端及物聯網的子列，分部合計＝合併營收；非 AI 單一成長率改為三條分部成長率；每 kW 內容改讀 Siliconomics）；v0.1.1（2026-10-25：補上檔空間級距、投資建議、重點觀察，數值不變）；v0.1（初版）。AI 電源每 kW 內容沿用台達電模型（delta/dist In 頁，本專案權威，口徑一致），本模型只建光寶份額；Units 與 Recon 頁核對光寶＋台達電份額合計。", False),
 ("模型命題：光寶科的 AI 營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）× AI 電源每 kW 內容（台達電模型）× 光寶份額 ÷（1 − 非電源占比）；非 AI（一般雲端電源、光電、資訊與消費電子、車用）約占七成，另設低成長。AI 相關營收 2025 年約兩成、2026 年約三成，毛利率高於其他業務，使 AI 部署成為 EPS 的主要驅動。", False),
 ("核心問題：光寶在台達電主導的 AI 電源市場（800V HVDC 電源櫃、BBU、新 CSP 客戶）能不能把有效份額由約一成八往上拉；消費電子衰退與零組件成本會吃掉多少；現價約 20 倍前瞻 P/E 隱含什麼路徑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029 由驅動因子推導，FY2030–FY2032 為收斂法。金額：十億新台幣；市場以美元計、以匯率 32.0 換算（與台達電模型相同）。口徑：歸屬母公司淨利（IFRS）。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("AI 營收：markets/network 的 AI IT 資本支出 × 同字母顆數係數（tsmc；＝markets/memory SCEN_UNITS）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 每 kW 電源內容（台達電模型 450 → 600 → 680 → 720 美元）× 匯率 × 光寶有效份額（FY2026 以公司 AI 相關占比校準）× 份額相對值（Assumed）÷（1 − 非電源占比）。", False),
 ("營收分部：雲端及物聯網＝AI 相關（命題模組）＋非 AI（FY2026 錨點 × 年增 5%，Assumed）；光電＝FY2026 錨點 × 年增 5%（Assumed）；資訊及消費性電子＝FY2026 錨點 × 年增 0%（Assumed，公司 2026 資訊產品 −6～−8%、低軌衛星電源倍增）。FY2026 各事業群＝1H26 實績（2Q26 簡報＋季增）＋3Q、4Q 依 2Q26 比例（Assumed）。毛利率：AI 相關比其他營收高 d_ai 12pt（Assumed，依 2Q26 雲端部門營益率約 24% vs 其他約 5–6%），其他毛利率為 FY2026 殘差（Derived）；另加 AI 毛利率額外改善（情境 A 高、C 低）。營業費用：彈性 phi 0.7（Assumed）。淨利 ÷ 稅前 0.76（1H26 實績）。", False),
 ("校準：FY2026 ＝ 1H26 財報＋3Q26 月營收實績（1–9 月累計 − 1H26）＋假設（3Q、4Q 毛利率 26%、營業費用率 11.8%、4Q 季增 3%）。3Q26 財報與法說預計 2026-10-30 前後，截至 2026-10-25 尚未公布。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.4 起為標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，FY2027–32 明確期＋終值，以 WACC 折現；ke＝rf＋β ×（ERP＋國家風險溢酬）、g＝MIN(3%, rf)、RONIC＝WACC，三情境權重 0.3／0.5／0.2，以 ke 推到 12 個月後並扣期間股利；明細見 DCF 頁）＋0.5 × Comparable 目標價（台達電、Vertiv、Eaton、Flex 前瞻 P/E 中位數 × 12 個月後前瞻 EPS；不放 A 股）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。十年平均淨利率 6.5%（wearn 2016–2025，單一來源）。", False),
 ("情境與行業一致：A＝樂觀（tsmc 顆數係數 A、份額相對值與 AI 毛利率額外改善取高值）；B＝基準（係數 B、取基準）；C＝保守（係數 C、取低值）；每 kW 電源內容（台達電模型）與非 AI 成長各情境相同。", False),
 ("份額合計：光寶與台達電讀同一個 AI 電源市場。FY2026 光寶有效份額約一成八、台達電模型約五成八，合計約七成六；之後台達電模型份額逐年下降（光寶、Flex 追趕），光寶情境 B 持平、A 上升、C 下降，CY2029 合計約六成三（C）到七成二（A）（Units 頁、Recon B 節）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字取自財報與月營收（經資料商與媒體轉述）；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) AI 相關營收只有公司年度占比（2025 年超過 20%、2026 年超過 30%），季度金額未揭露；(2) 份額相對值與非電源占比為 Assumed；(3) 每 kW 內容沿用台達電模型（2028 起 Assumed）；(4) 部門別毛利率未揭露，AI 毛利率差距由部門營益率推估；(5) v0.4 起 DCF 已計入資本支出（公司 2026 年指引 197 億元占營收比例，FY2029 起收斂）與折舊，但越南新產線（逾 100 億元，2027 起）未另加；(6) 十年 P/E 只有一個採用來源，2016–2022 年為 AI 前低倍數；(7) Comparable 同業（台達電、Vertiv）倍數高於光寶歷史；(8) FY2027 起共識只有 MarketScreener 一個來源；(9) 3Q26 財報後更新錨點；R4 產業部署路徑未建。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 14:00、14:17；既有數值與儲存格位置不變） ----------------
_UPW = [r_ for r_ in range(1, 60) if V.cell(r_, 1).value == "上檔空間：加權目標價"]
assert _UPW == [43], _UPW
assert V.max_row == 117, V.max_row   # 0.3 結論後只有一列空白，改放在工作表現有最後一列之後
GR_ROW, RC_ROW = 118, 119
for _r in (GR_ROW, RC_ROW):
    assert all(V.cell(_r, _c).value is None for _c in range(1, V.max_column + 1)), _r
V.cell(GR_ROW, 1, "上檔空間級距")
V.cell(GR_ROW, 2, '=IF(B43>0.5,"大於 50%",IF(B43>0.25,"25%–50%",IF(B43>=0,"0%–25%",IF(B43>=-0.25,"0%～−25%",IF(B43>=-0.5,"−25%～−50%","小於 −50%")))))').number_format = "@"
V.cell(GR_ROW, 5, "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
V.cell(RC_ROW, 1, "投資建議")
V.cell(RC_ROW, 2, '=IF(B43>0.5,"強力買進",IF(B43>0.25,"買進",IF(B43>=-0.25,"中立",IF(B43>=-0.5,"放空","強力放空"))))').number_format = "@"
V.cell(RC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
OBS = [
       "目標價 NT$322（DCF 321、Comparable 相對倍數調整後 323 各半），比現價 255.5（2026-10-22）高 26.1%，級距 25%～50%，投資建議由中立轉為買進（v0.3 滾入 3Q26；離門檻 +25% 只差 1.1 個百分點）。3Q26 營收 574.0 億、毛利率 25.9%、營益率 15.1%、EPS 3.27，營業利益與業外皆高於原假設；加權目標價 319.1 → 322.2（+1.0%）。10-30 收盤 240.5，以該價計上檔約 +34%。",
       "情境分歧大：DCF 情境價值 535／273／121；FY2028 EPS A／B／C 為 30.47／21.21／13.88。份額流失與 AI 部署係數仍是最敏感的變數（Sens 頁）。未調整的 Comparable 為 534（同業前瞻 P/E 中位數 × 前瞻 EPS），相對倍數調整後降為 323。",
       "公司：第四季營收溫和季增、毛利率持平；全年資本支出上修至 197 億元、明年再增；雲端及物聯網 3Q26 營收 338 億（年增 57%），雲端電源約占全公司 52%，AI 相關占比 2026 年超過 30%。下一個檢驗點是 10 月營收（11-10 前後）與 4Q26 財報（2027-02）。"
      ]   # 重點觀察（與 README.md 相同文字）
_n0 = RD.max_row
RD.cell(_n0 + 1, 1, "v0.1.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（Val 頁 0.3 結論加「上檔空間級距」「投資建議」兩列、README 頁加重點觀察三點；數值不變，既有儲存格位置不變）。")
RD.cell(_n0 + 2, 1, f'="投資建議："&Val!B{RC_ROW}&"（依上檔空間固定規則）"').font = BOLD
for _i, _t in enumerate(OBS, 1): RD.cell(_n0 + 2 + _i, 1, f"重點觀察 {_i}：" + _t)
# v0.4：重點觀察 2 的 DCF 情境價值改用公式（v0.4 標準版 DCF；其餘文字不變）
_o2 = OBS[1].split("DCF 情境價值 535／273／121")
assert len(_o2) == 2
RD.cell(_n0 + 4, 1, '="重點觀察 2：' + _o2[0] + 'DCF 情境價值（v0.4 標準版）"&TEXT(Val!B' + str(_D12) + ',"0")&"／"&TEXT(Val!C' + str(_D12) + ',"0")&"／"&TEXT(Val!D' + str(_D12) + ',"0")&"' + _o2[1] + '"')

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "liteon")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
RD.cell(RD.max_row + 2, 1, "v0.3（2026-10-31）：滾入 3Q26 實績（2026-10-30 財報：營收 574.03、毛利 148.67、營業利益 86.55、稅前 97.98、歸屬淨利 74.29 億元，EPS 3.27；雲端及物聯網 338 億）。FY2026 EPS 10.95 → 11.19；加權目標價 319.1 → 322.2，上檔 +24.9% → +26.1%，投資建議由中立轉為買進。")
apply_in_layout.apply(wb, "v0.2.1", "2026-10-31", split=True, split_skip=[])  # v0.2.1：In 頁版面；v0.2.2（2026-10-31）：第 3 點情境專屬列拆分（數值不變）
# ---------------- Siliconomics v0.13（2026-11-04；決策 S37）：Sens「Wattonomics 錨定」案例 ----------------
# In 頁最後追加 Z 節（wta_27／28／29，數值取 SIL.WTA）；Sens 頁既有內容最下方另起小表與案例區塊。既有儲存格不位移、數值不變。
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
def _wta_in():
    r = IN.max_row + 2
    IN.cell(r, 1, "Z. Wattonomics 錨定係數（敏感度用；Siliconomics v0.13）").font = BOLD; r += 1
    def w(k, lab, unit, lo, b, hi, tag, s1, s2):
        nonlocal r
        for j, v in enumerate((k, lab, unit, lo, b, hi, tag, s1, s2), 1):
            if v is not None: IN.cell(r, j, v)
        IN.cell(r, 5).font = BLUE; IN.cell(r, 5).number_format = "0.000"
        wb.defined_names[k] = DefinedName(k, attr_text=f"In!$E${r}"); r += 1
    SIL.wta_rows(w)
def _wta_sens(mf, setting, how):
    r0 = SE.max_row + 3
    SE.cell(r0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    SE.cell(r0 + 1, 1, WTA_NOTE)
    SE.cell(r0 + 2, 1, how)
    ncol = max(j for j in range(1, 30) if SE.cell(3, j).value is not None)
    H = [SE.cell(3, j).value for j in range(1, ncol + 1)]
    hdr(SE, r0 + 3, H)
    base_b = "情境 B" in str(SE.cell(4, 1).value)
    rb, rB = r0 + 4, r0 + 5
    rw = rB + (0 if base_b else 1)
    rd = rw + 1
    WR = engine(SE, rd + 4, "案例區塊：Wattonomics 錨定（情境 B × wta）", scn="B", mf=mf)
    SE.cell(rb, 1, "基準（主表第 4 列）"); SE.cell(rb, 2, SE.cell(4, 1).value)
    for j in range(3, ncol + 1):
        L = SE.cell(4, j).column_letter
        SE[f"{L}{rb}"] = f"={L}4"; SE[f"{L}{rb}"].number_format = SE[f"{L}4"].number_format
    if not base_b:
        put_case(rB, "情境 B（PL 區塊 B）", "Siliconomics 基準係數（未乘 wta）", PB["B"], "PL!")
    put_case(rw, "Wattonomics 錨定", setting, WR, "")
    for k, (rr, lab) in enumerate(((rb, "錨定 − 基準（主表第 4 列）"), (rB, "錨定 − 情境 B")) if not base_b else ((rb, "錨定 − 基準（主表第 4 列）＝情境 B"),)):
        ri = rd + k
        SE.cell(ri, 1, lab); SE.cell(ri, 2, "差異%（毛利率、營益率等百分比欄為百分點差）")
        for j in range(3, ncol + 1):
            if "相對基準" in str(H[j - 1]): continue
            L = SE.cell(4, j).column_letter
            pct = "%" in SE[f"{L}4"].number_format
            SE[f"{L}{ri}"] = f"={L}{rw}-{L}{rr}" if pct else f"={L}{rw}/{L}{rr}-1"
            SE[f"{L}{ri}"].number_format = "0.0%"
    return dict(r0=r0, base=rb, case=rw, diff=rd, block=WR)
_wta_in()
WTA_SENS = _wta_sens({2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}, '情境 B；AI IT 資本支出（→ 部署 GW × 電源內容） CY2027 起 × wta_27／28／29', '做法：引擎的 AI 部署係數 mf（原只乘在 AI IT 資本支出列、FY2027 起）改為年別 dict（wta_27／28／29）；FY2026 不乘。FY2030 以後無延伸表（Sens 引擎只到 FY2029）。目標價：Sens 目標價表只有 DCF 參數案例，本案例不重算目標價。')
# ---------------- v0.3.1（2026-11-05）：展示層（個股 HTML 版面規格 v1.0；docs/plan/個股HTML版面規格.md） ----------------
# 只寫 README 頁（既有列之後）；其他工作表不動。數字一律以公式取自各頁。
def _row(ws, label, start=1, exact=False):
    for r_ in range(start, ws.max_row + 1):
        v_ = ws.cell(r_, 1).value
        if isinstance(v_, str) and ((v_.strip() == label.strip()) if exact else v_.strip().startswith(label.strip())): return r_
    raise KeyError((ws.title, label))
_WV, _WI, _WP, _WU, _WS = (wb[n] for n in ("Val", "In", "PL", "Units", "Sens"))
_V = lambda lab, c="B": f"Val!{c}{_row(_WV, lab)}"
_I = lambda k: f"In!E{_row(_WI, k, exact=True)}"
_pa, _pb, _pc = (_row(_WP, f"情境 {s}", exact=True) for s in ("A", "B", "C"))
_P = lambda lab, c, st=None: f"PL!{c}{_row(_WP, lab, st or _pa, exact=True)}"
_U = lambda lab, c: f"Units!{c}{_row(_WU, lab)}"
_S = lambda lab, c: (f"Sens!A{_row(_WS, lab, 4)}", f"Sens!{c}{_row(_WS, lab, 4)}")
TP, DCF, CMP, PX, UP, REC = _V("目標價（DCF 與 Comparable 加權）"), _V("DCF 目標價（情境加權）"), _V("Comparable 目標價（相對倍數調整後）"), _V("現價（"), _V("上檔空間：加權目標價"), _V("投資建議")
CONS, EPSF, PEER = _V("市場共識目標價"), _V("與市場共識目標價的差距：EPS 因素"), _V("同業前瞻 P/E 中位數")
_dv = _row(_WV, "DCF 情境價值推到 12 個月後")
DV = lambda c: f"Val!{c}{_dv}"
T_ = lambda x, f="#,##0": f'TEXT({x},"{f}")'
B_ = lambda x: f'TEXT({x}*10,"#,##0")'   # 十億新台幣 → 億元
P_ = lambda x, f="0.0%": f'TEXT({x},"{f}")'
SG = lambda x: f'TEXT({x},"+0.0%;-0.0%")'
_dir = lambda x: f'IF({x}<0,"低 ","高 ")&TEXT(ABS({x}),"0.0%")'
def write_present(lead, props, obs, answers, notes, a1_note):
    rn = RD.max_row + 2
    RD.cell(rn, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；原 README 各列保留）").font = BOLD; rn += 1
    for t_ in [lead] + props + obs:
        RD.cell(rn, 1, t_); rn += 1
    rn += 1
    RD.cell(rn, 1, "命題回覆（HTML 用；依本模型計算回答開頭的命題）").font = BOLD; rn += 1
    for t_ in answers:
        RD.cell(rn, 1, t_); rn += 1
    rn += 1
    RD.cell(rn, 1, "本版要點（HTML 附錄用）").font = BOLD; rn += 1
    for t_ in notes:
        RD.cell(rn, 1, t_); rn += 1
    rn += 1
    RD.cell(rn, 1, "HTML 橫幅附註用：進加權的 Comparable 目標價（相對倍數調整後）相對現價的上檔空間（橫幅中間格為只看 Comparable 目標價（市場主流同業法），其上檔空間見 Val 頁）")
    RD.cell(rn, 2, f"={CMP}/{PX}-1").number_format = "0.0%"
    RD["A1"] = RD["A1"].value + a1_note
_bB = _pb
_sl = _S("份額流失（低）", "G"); _sm8 = _S("AI 部署 ×0.8", "G"); _sg8 = _S("AI 毛利率差距 8pt", "G")
write_present(
    "命題：光寶能否在台達電主導的 AI 電源市場拉高份額，抵銷資訊及消費性電子的停滯，以及現價隱含的路徑是否合理；分成三個問題。",
    ["命題 1｜AI 電源份額能否往上拉：800V 電源櫃、BBU 與新 CSP 客戶是光寶的機會，但台達電、Flex 與中國廠也在追；光寶的有效份額能否維持或提高。",
     "命題 2｜消費電子與零組件成本會吃掉多少：資訊及消費性電子停滯、零組件成本上升，AI 營收成長能否帶動整體毛利率與 EPS。",
     "命題 3｜現價合不合理：把 DCF 與同業倍數法加權後，每股價值與現價相比如何。"],
    [f'="重點 1｜加權目標價比現價"&{_dir(UP)}&"，投資建議"&{REC}&"：加權目標價約 "&{T_(TP, "0.0")}&" 元，由 DCF 約 "&{T_(DCF, "0.0")}&" 元與同業倍數法（相對倍數調整後）約 "&{T_(CMP, "0.0")}&" 元加權（DCF 權重 "&TEXT({_I("tp_w_dcf")},"0%")&"）；現價 "&{T_(PX, "0.0")}&" 元。"',
     f'="重點 2｜上檔空間 "&{SG(UP)}&IF(ABS({_I("tp_w_dcf")}*({DCF}-{PX})/({TP}-{PX})-0.5)<0.1," 由 DCF 與 Comparable 約各半貢獻",IF({_I("tp_w_dcf")}*({DCF}-{PX})/({TP}-{PX})>0.5," 主要來自 DCF"," 主要來自 Comparable"))&"：DCF 貢獻 "&TEXT({_I("tp_w_dcf")}*({DCF}/{PX}-1)*100,"+0.0;-0.0")&" 個百分點（占 "&TEXT({_I("tp_w_dcf")}*({DCF}-{PX})/({TP}-{PX}),"0%")&"），Comparable（相對倍數調整後）貢獻 "&TEXT((1-{_I("tp_w_dcf")})*({CMP}/{PX}-1)*100,"+0.0;-0.0")&" 個百分點（占 "&TEXT((1-{_I("tp_w_dcf")})*({CMP}-{PX})/({TP}-{PX}),"0%")&"）。Comparable 內盈餘差大於倍數差：本模型 12 個月後的前瞻 EPS（情境加權）約 "&{T_(_V("12 個月後的前瞻 EPS"), "0.00")}&" 元，比目前的共識前瞻 12 個月 EPS "&{T_(_I("cons_feps"), "0.00")}&" 元高 "&TEXT({EPSF},"0%")&"（含約 12 個月的時間差；同年度比較，情境 A／B／C 的 FY2027 EPS 約 "&{T_(_P("EPS", "E"), "0.00")}&"／"&{T_(_P("EPS", "E", _bB), "0.00")}&"／"&{T_(_P("EPS", "E", _pc), "0.00")}&" 元，共識 "&{T_(_I("cons_eps27"), "0.00")}&" 元）；目標倍數（同業中位數 "&TEXT({PEER},"0.0")&" 倍 × 相對倍數調整係數 "&{T_(_V("相對倍數調整係數"), "0.00")}&"）約 "&TEXT({PEER}*{_V("相對倍數調整係數")},"0.0")&" 倍，比現價對共識前瞻 EPS 的 "&TEXT({PX}/{_I("cons_feps")},"0.0")&" 倍低 "&TEXT(1-{PEER}*{_V("相對倍數調整係數")}/({PX}/{_I("cons_feps")}),"0%")&"，抵銷部分盈餘差。盈餘差主要來自 AI 相關營收：情境 B 由 FY2026 約 "&{B_(_P("  AI 相關營收（AI 電源、BBU、液冷）", "D", _bB))}&" 億元增至 FY2027 約 "&{B_(_P("  AI 相關營收（AI 電源、BBU、液冷）", "E", _bB))}&" 億元，靠的是部署量（"&{T_(_U("部署 GW", "C"), "0.0")}&" → "&{T_(_U("部署 GW", "D"), "0.0")}&" GW）與每 kW 電源內容（"&{T_(_U("AI 電源內容", "C"))}&" → "&{T_(_U("AI 電源內容", "D"))}&" 美元）。"',
     f'="重點 3｜情境分歧大，AI 部署量與份額是關鍵假設：DCF 三情境推到 12 個月後的每股價值約 "&{T_(DV("B"))}&"／"&{T_(DV("C"))}&"／"&{T_(DV("D"))}&" 元（情境 A／B／C），FY2028 EPS 約 "&{T_(_P("EPS", "F"), "0.00")}&"／"&{T_(_P("EPS", "F", _pb), "0.00")}&"／"&{T_(_P("EPS", "F", _pc), "0.00")}&" 元。一次只改一個輸入時，「"&{_sm8[0]}&"」使情境 B 的 FY2027 EPS 變動 "&{SG(_sm8[1])}&"、「"&{_sl[0]}&"」變動 "&{SG(_sl[1])}&"（AI 部署量的影響"&IF(ABS({_sm8[1]})>ABS({_sl[1]}),"大於","小於")&"份額）；這些是敏感度測試的案例，不是門檻。"',
     f'="重點 4｜v0.4 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價約 "&{T_(DCF, "0.0")}&" 元：WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為自算產業 β（TW 散熱／電源同業中位數，Blume 調整）依光寶負債比重新加槓桿，ERP 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"（不超過台灣 10 年期公債殖利率）。資本支出採公司 2026 年指引約 "&TEXT(fc_cx,"0.0%")&" 營收（折舊僅 "&TEXT(fc_da,"0.0%")&"），FY2029 起收斂。情境 B 的終值現值占企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍；DCF 參數中加權目標價對 "&IF(MAX(ABS(Sens!D{_tvs[0] + 1}),ABS(Sens!F{_tvs[0] + 1}))>MAX(ABS(Sens!D{_tvs[0] + 2}),ABS(Sens!F{_tvs[0] + 2})),"β","ERP")&" 最敏感（β 低／高（β_u ∓ 0.3）時 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"；ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"；以三情境加權目標價為基準）。"',
     f'="重點 5｜美元口徑折現（敏感度案例，非基準）：基準以台灣 10 年期公債 "&TEXT(rf,"0.00%")&" 折現並假設匯率固定；若改用美國 10 年期公債 "&TEXT(rf_us,"0.00%")&"＋ β ×（ERP＋國家風險溢酬）、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.00%")&"，股權成本 "&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，加權目標價 "&TEXT(Sens!C{USD_ROW},"0.0")&" 元（相對基準 "&TEXT(Sens!D{USD_ROW},"+0.0%;-0.0%")&"）。"',
     f'="重點 6｜終值占比："&IF(MAX(Val!B{SDCF["tvsh"]}:D{SDCF["tvsh"]})>0.8,"終值現值占企業價值超過 80% 的情境："&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"（DCF 價值主要來自終值，對 g 與 WACC 較敏感）；","三情境終值現值占企業價值皆未超過 80%；")&"情境 A／B／C 分別為 "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"／"&TEXT(Val!C{SDCF["tvsh"]},"0%")&"／"&TEXT(Val!D{SDCF["tvsh"]},"0%")&"。"'],
    [f'="AI 電源份額能否往上拉？答：本模型的基準沒有假設份額上升。情境 B 的光寶有效份額維持 FY2026 校準的 "&{P_(_U("光寶有效份額", "C"))}&"（份額相對值 "&{T_(_I("rel_29"), "0.00")}&"），情境 A 才假設 CY2029 升到 "&{T_(_I("rel_29_A"), "0.00")}&" 倍、情境 C 降到 "&{T_(_I("rel_29_C"), "0.00")}&" 倍。情境 B 下光寶與台達電份額合計由 CY2026 的 "&{P_(_U("光寶＋台達電份額合計", "C"), "0%")}&" 降到 CY2029 的 "&{P_(_U("光寶＋台達電份額合計", "F"), "0%")}&"（台達電模型份額逐年下滑），其餘由 Flex、群電等其他廠商取得。光寶 AI 電源營收由 CY2026 約 "&{T_(_U("光寶 AI 電源營收", "C"), "0.00")}&" 十億美元增至 CY2028 約 "&{T_(_U("光寶 AI 電源營收", "E"), "0.00")}&" 十億美元，靠的是部署量（"&{T_(_U("部署 GW", "C"), "0.0")}&" → "&{T_(_U("部署 GW", "E"), "0.0")}&" GW）與每 kW 電源內容（"&{T_(_U("AI 電源內容", "C"))}&" → "&{T_(_U("AI 電源內容", "E"))}&" 美元；2028 的每 kW 內容為假設，In!pkw_28），不是份額。"',
     f'="消費電子與零組件成本會吃掉多少？答：本模型假設資訊及消費性電子 FY2027 起持平（年增 "&TEXT({_I("g_ic27")},"0%")&"），非 AI 營收合計由 FY2026 約 "&{B_(_P("  非 AI 營收", "D", _bB))}&" 億元只增至 FY2028 約 "&{B_(_P("  非 AI 營收", "F", _bB))}&" 億元；成長幾乎都來自 AI。情境 B 的 AI 相關占營收由 "&{P_(_P("  AI 相關 ÷ 營收", "D", _bB), "0%")}&" 升到 FY2028 的 "&{P_(_P("  AI 相關 ÷ 營收", "F", _bB), "0%")}&"，毛利率由 "&{P_(_P("毛利率", "D", _bB))}&" 升到 "&{P_(_P("毛利率", "F", _bB))}&"、營業利益率由 "&{P_(_P("營業利益率", "D", _bB))}&" 升到 "&{P_(_P("營業利益率", "F", _bB))}&"，EPS 由 "&{T_(_P("EPS", "D", _bB), "0.00")}&" 元增至 FY2028 的 "&{T_(_P("EPS", "F", _bB), "0.00")}&" 元。前提是 AI 相關毛利率比其他營收高 "&TEXT({_I("d_ai")}*100,"0")&" 個百分點（假設）；「"&{_sg8[0]}&"」時 FY2027 EPS 變動 "&{SG(_sg8[1])}&"（敏感度案例，以情境 B 為基準）。"',
     f'="現價合不合理？答："&IF({UP}<0,"現價高於本模型的合理價值。","現價低於本模型的合理價值。")&"加權目標價約 "&{T_(TP, "0.0")}&" 元（標準版 DCF "&{T_(DCF, "0.0")}&"、同業倍數法 "&{T_(CMP, "0.0")}&"），比現價 "&{T_(PX, "0.0")}&" 元"&{_dir(UP)}&"，投資建議"&{REC}&"。但三情境差距很大：DCF 推到 12 個月後約 "&{T_(DV("B"))}&"／"&{T_(DV("C"))}&"／"&{T_(DV("D"))}&" 元，情境 C "&IF({DV("D")}<{PX},"低於","高於")&"現價。市場共識目標價約 "&{T_(CONS, "0.0")}&" 元，本模型比共識"&{_dir(f"{TP}/{CONS}-1")}&"，兩者接近但組成不同：本模型 12 個月後的前瞻 EPS 比目前的共識前瞻 EPS 高 "&TEXT({EPSF},"0%")&"（時間窗不同，含約 12 個月的成長），而共識目標價隱含約 "&TEXT({CONS}/{_I("cons_feps")},"0.0")&" 倍前瞻 EPS，同業中位數約 "&TEXT({PEER},"0.0")&" 倍，本模型的同業倍數再乘相對倍數調整係數 "&{T_(_V("相對倍數調整係數"), "0.00")}&"。"'],
    ['v0.4.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守',  # px1105（2026-11-06）
     'v0.4.3（2026-11-06）第三輪修正（合併前）：(1) 現價改 2026-11-04 收盤 226.0 元（Yahoo Finance；原 2026-10-22 收盤 255.5）；共識前瞻 EPS 固定用報價當日價格（255.5 ÷ 19.70）；Comparable 同業前瞻 P/E 改為 11-04 收盤 ÷ 資料商前瞻 EPS（中位數 23.6 倍，原 24.4 倍）；(2) stub 期 FCFF 改用含 stub 期的會計年度 FY2026 FCFF × stub_frac（情境 B 0.6；原 FY2027 FCFF × 0.252＝1.9）；(3) 重點 3 改列 AI 部署 ×0.8 與份額流失兩個案例；(4) 情境名稱統一為 A（順利）／B（平平）／C（不如預期）、級距列名、Sens g 列名、stub 口徑說明。DCF 目標價 298.7 → 298.6 元、加權目標價 311.0 → 305.7 元、上檔空間 +21.7% → +35.3%、投資建議中立 → 買進。',  # v0.x.3 凍結為當版數值（原公式會隨現價變動）
     'v0.4.2（2026-11-05）第二輪修正（換用共用模組 tools/fcff_dcf.py v2；Andy 2026-11-05 23:16 定案）：(1) 資產負債表由 2026-06-30 更新到最新已公布一季 2026-09-30（3Q26；短期借款 313.8 → 418.9 億、權益法投資 44.2 → 111.9 億），淨現金與投資 45.3 → 39.5，以 stub 期滾到評價日 2026-12-31＝＋stub 期 FCFF（各情境 FY2027 FCFF × 0.252 年；情境 B 1.9）− 已宣告股利 0.0（最近一次 2.5 元已於 9 月發放）＝41.4（十億新台幣）；(2) β 組更名「TW 散熱／電源」，β_u 1.201 不變，Sens β 低／高改 β_u ∓ 0.3 各自重新加槓桿；(3) 新增 Sens「美元口徑折現」：加權目標價 274.8 元（-11.7%）；(4) 本模型無逐年資本支出／折舊列（資本支出用公司 2026 指引占營收比例），維持。DCF 目標價 299.3 → 298.7 元、加權目標價 311.3 → 311.0 元、上檔空間 +21.9% → +21.7%、投資建議中立 → 中立。',
     "v0.4.1（2026-11-05）β 改為自算產業 β（Andy 2026-11-05 22:55）：TW 散熱／電源／探針卡同業 6 家無槓桿 β 中位數 1.30，Blume 調整後 1.201，依光寶 D／E 重新加槓桿為 1.26；WACC 8.9%、DCF 目標價約 299.3 元、加權目標價約 311.3 元、上檔空間 +21.9%、投資建議中立。評價日 2026-12-31；其他模型輸入不變。",
           "v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；新增 DCF 頁，Val 0.1 節改為折現率與 DCF 彙總，Sens 目標價參數改為 WACC、β、ERP、g、RONIC、資本支出、營運資金等案例；In 頁新增 M2 節、刪除 tp_r、tp_roe）。Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。",
     "v0.3.1（2026-11-05）只改展示層：README 新增「展示層」「命題回覆」兩段（數字以公式取自各頁），HTML 改用個股 HTML 版面規格 v1.0；README 以外逐格與 v0.3 相同。",
     "v0.3（2026-10-31）：滾入 3Q26 實績；主模型的情境 A／C 改讀 In 頁「情境專屬列」（數值不變）。"],
    "；v0.3.1（2026-11-05）只改展示層：README 新增展示層與命題回覆段、HTML 改用版面規格 v1.0，數值不變；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重與投資建議規則不變；v0.4.1（2026-11-05）β 改為自算產業 β（TW 散熱／電源同業中位數，Blume 調整；Andy 2026-11-05 22:55），其他輸入不變；v0.4.2（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2（資產負債表更新到 2026-09-30 並滾到評價日、β 敏感度 β_u ± 0.3、新增 Sens 美元口徑折現）；v0.4.3（2026-11-06）第三輪修正（合併前）：現價與同業報價統一到 2026-11-04 收盤、stub 期 FCFF 改 FY2026 錨點、展示字串統一")
_so = SO.max_row + 1   # v0.4.2 第二輪修正：資產負債表與 stub 期股利的來源網址
for _t, _u in (("[Verified] 第二輪修正：資產負債表（季）2026.3Q 欄（富邦證券 e-Broker；資料商轉載合併報表）", "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_2301.djhtm"),
               ("[Verified] 第二輪修正：除權息表（每股 2.5 元，除息 2026-08-19、發放 2026-09-11）", "https://www.wantgoo.com/stock/2301/dividend-policy/ex-dividend")):
    SO.cell(_so, 1, _t); SO.cell(_so, 2, _u); _so += 1
# ---------------- 第三輪修正（2026-11-06；合併前）：展示與說明字串（fixes_round3 第 14、16、22、23、24、30 項） ----------------
# 只改說明字串、列名與 README 舊說明；數值變動只來自各公司專屬修正（見呼叫處）。共用模組 tools/fcff_dcf.py v2 不改，說明字串在此覆寫。
def _r3_text(wb, stub_lab, px_old_dates=(), px_new_date="2026-11-04", extra=()):
    """stub_lab：stub FCFF 實際口徑（取代模組預設字樣「第一年 FCFF × stub_frac」）；px_old_dates：README／Val 公式內寫死的舊現價日期（改為 px_new_date）"""
    import re as _re
    subs = list(extra) + [
        ("情境 C（下檔）", "情境 C（保守）"),
        ("隱含價（下檔）", "隱含價（保守）"),
        ("已逐份抓取", "已逐份讀取"), ("未逐份抓取", "未逐份讀取"), ("已抓取", "已讀取"), ("抓取", "讀取"), ("無法開啟", "未取得"), ("取不到", "未取得"),
        ("原樣取自 " + "claude" + "/html-v1-" + "nvidia", "tools/fcff_dcf.py v2"),   # 舊說明字樣（字串拆開，避免本檔含該字樣）
        ("stub FCFF＝第一年 FCFF × stub_frac", "stub FCFF＝" + stub_lab), ("（第一年 FCFF × stub_frac）", "（" + stub_lab + "）"),
        ("stub FCFF＝各路徑第一年 FCFF × 本值（年度比例）", "stub FCFF＝" + stub_lab),
    ]
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str):
                    continue
                w = v
                for a, b in subs:
                    w = _re.sub(a, b, w) if a.startswith("(?") else w.replace(a, b)
                if ws.title in ("README", "Val") and w.startswith("="):
                    for d in px_old_dates:
                        w = w.replace(f"（{d}）", f"（{px_new_date}）")
                # (22) README「重點觀察 1」：刪除 2026-10-29 相對倍數調整前撰寫的舊說明（數字已過時）
                if ws.title == "README" and w.startswith('="重點觀察 1：') and '&"以下為 2026-10-29 相對倍數調整前撰寫的說明' in w:
                    w = w[:w.index('&"以下為 2026-10-29 相對倍數調整前撰寫的說明')]
                if ws.title == "README" and "重點觀察 1 的第一句已改為公式；重點觀察 2、3 與其他說明中的目標價與上檔空間數字為調整前撰寫，以 Val 頁為準。" in w:
                    w = w.replace("重點觀察 1 的第一句已改為公式；重點觀察 2、3 與其他說明中的目標價與上檔空間數字為調整前撰寫，以 Val 頁為準。",
                                  "重點觀察 1 的第一句已改為公式；第三輪修正（2026-11-06）刪除重點觀察 1 中調整前撰寫的舊說明；重點觀察 2、3 為當時撰寫的說明，目標價與上檔空間以 Val 頁為準。")
                # (15) 情境驅動對照：收斂法列名改中性（apply_in_layout 取情境 C 列名，會帶「（保守）」）
                if ws.title == "In" and c.column == 2 and ws.cell(c.row, 1).value == "scn_fade_g" and "收斂目標" in w:
                    w = "FY2032 營收年增收斂目標（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt）"
                # (24) 上檔空間級距列名
                if ws.title == "Val" and c.column == 1 and w == "上檔空間級距":
                    w = "上檔空間級距（六級，供分組）"
                    e = ws.cell(c.row, 5)
                    e.value = (str(e.value) + "；" if e.value else "") + "六級只供分組比較；投資建議依下一列的五級固定規則"
                # (16) Sens「g ±1pt」：g 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）
                if ws.title == "Sens" and c.column == 1 and w == "永續成長率 g ±1pt":
                    w = '=IF(g_tv_hi<g_tv+0.01-0.000001,"永續成長率 g −1pt／上限 rf","永續成長率 g ±1pt")'
                if w != v:
                    c.value = w; n += 1
    return n
_r3_text(wb, "含 stub 期會計年度 FY2026（日曆年）FCFF × stub_frac", px_old_dates=("2026-10-22", "2026-11-04", "2026-11-05", "2026-11-13"), px_new_date="2026-11-20")
RD["A1"] = RD["A1"].value + "；v0.4.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"   # px1105（2026-11-06）
# v0.4.5（2026-11-15）：三層協調 C4（規則 v1.4.2；tools/coord/）兩讀數目標價（Coord 頁；快照 liteon/coord_alt.json）＋個股 HTML 版面規格 v1.3＋C0（實績）（liteon/v13_post.py）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v13_post as P13
    print(P13.apply(wb, SIL, _CR))
    # v0.4.6（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）；只改版本文字
    import px1113_post as PX
    print(PX.apply(wb, P13))
    # v0.4.7（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120）；只改版本文字
    import px1120_post as PX20
    print(PX20.apply(wb, P13))
# v0.4.8（2026-12-07，Gemini G-A01 第 07 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.4.7', ver='v0.4.8', built="2026-12-07", note='依 115 年第三季合併財務報告（勤業眾信 2026-10-30 核閱）更正（Gemini G-A01 第 07 批 A01-liteon-02、03、04）——(1) 非營業投資 14.151 → 14.578：按攤銷後成本衡量之金融資產 0.453 全額質押（附註三五）不計，透過損益－流動中的非衍生金融投資 0.879（國外認股權證與可轉債，附註七）計入；(2) 評價用股數 2.2690 → 2.2780 十億股：3Q26 稀釋加權股數（附註二七，含員工酬勞 8,869 千股）；(3) 12 個月內股利改最近一次已發放年度：FY2025 現金股利 11,383,879 千元 ÷ 評價用股數＝4.997 元（原 FY2025 發放率 × FY2026 錨點 EPS＝8.42 元；規格 3a）；(4) 借款利率改寫財報揭露值、情境 B 顆數係數說明改讀 um28_B／um29_B、Coord 頁讀取層級句「四項」改「五項」。以 12 月 4 日收盤 218 計加權目標價 274.86 → 276.13，買進不變', short='質押資產不計、稀釋股數、股利改最近一次已發放年度（Gemini G-A01 第 07 批）'))
print(_vn.apply(wb, prev='v0.4.8', ver='v0.4.9', built="2026-12-17", note='依 Gemini G-A01R2 第 06 批 A02-liteon-01 更正兩項——(1) 淨現金橋扣除 2645 存入保證金 139,383 千元（規格 3a 保證金列類債務；115 年第三季核閱財報資產負債表）；(2) 有效稅率 tax_w 改用財報所得稅費用：原式 1 − 歸母淨利 ÷ 稅前 22.53% → 三年平均 22.45%（FY2024 23.50%、FY2025 23.34% 取 114 年度查核財報；FY2023 20.51% 取 Hist 頁）。加權目標價 252.41 → 252.51，買進不變', short='現金扣存入保證金、tax_w 改用財報所得稅費用'))  # v0.4.9（2026-12-17 Gemini G-A01R2 第 06 批）
# v0.5.0：README 過期句子改讀儲存格；新增「看單一情境、單一方法」一列
RD["A1"] = RD["A1"].value.replace("　2026-11-15；", "　2026-12-25；", 1)
_v5 = {"光電＝FY2026 錨點 × 年增 5%（Assumed）": "光電＝FY2026 錨點 × 年增（2027 年 10%，公司法說；之後 5%，Assumed）", "＋3Q、4Q 依 2Q26 比例（Assumed）": "＋3Q26 實績＋4Q26 依 3Q26 比例（Assumed）",
       "校準：FY2026 ＝ 1H26 財報＋3Q26 月營收實績（1–9 月累計 − 1H26）＋假設（3Q、4Q 毛利率 26%、營業費用率 11.8%、4Q 季增 3%）。3Q26 財報與法說預計 2026-10-30 前後，截至 2026-10-25 尚未公布。": "校準：FY2026 ＝ 1–3Q26 財報實績＋4Q26 假設（季增 7%，由 10、11 月營收推得；毛利率 26%、營業費用率 11.8%）。",
       "FY2028 EPS A／B／C 為 30.47／21.21／13.88。": "FY2028 EPS A／B／C 為 \"&TEXT(PL!%s,\"0.00\")&\"／\"&TEXT(PL!%s,\"0.00\")&\"／\"&TEXT(PL!%s,\"0.00\")&\"。" % tuple(f"{FC[2028]}{PB[_s]['eps']}" for _s in "ABC"),
       "未調整的 Comparable 為 534（同業前瞻 P/E 中位數 × 前瞻 EPS），相對倍數調整後降為 323。": "未調整的 Comparable 為 \"&TEXT(Val!B36,\"0\")&\"（同業前瞻 P/E 中位數 × 前瞻 EPS），相對倍數調整後降為 \"&TEXT(tp_comp_adj,\"0\")&\"。",
       "下一個檢驗點是 10 月營收（11-10 前後）與 4Q26 財報（2027-02）。": "公司目標 2027 年 AI 占比 40–50%。3Q26 存貨 661 億元、季增 110 億，存貨天數 59 → 108 天，公司說美國資料中心缺電使客戶延後拉貨。10、11 月營收約 420 億元，下一個檢驗點是 12 月營收與 4Q26 財報（2027-02）。"}
_hit = set()
for _r in range(3, 48):
    _t = RD.cell(_r, 1).value
    if isinstance(_t, str):
        for _k, _w in _v5.items():
            if _k in _t: _t = _t.replace(_k, _w); _hit.add(_k)
        RD.cell(_r, 1).value = _t
assert len(_hit) == len(_v5) or os.environ.get("COORD_RUN"), set(_v5) - _hit
_q = V.max_row + 2
V.cell(_q, 1, "0.8 目標價靠哪個情境、哪個方法（只引用上方各格，不回饋計算）").font = BOLD
for _k, (_a, _f, _n) in enumerate((
        ("只看基準情境：加權目標價（NT$）", "=tp_w_dcf*C21+(1-tp_w_dcf)*B34*rm_factor*(ntm_w27*PL!%s+(1-ntm_w27-ntm_w29)*PL!%s+ntm_w29*PL!%s)" % tuple(f"{FC[_y]}{PB['B']['eps']}" for _y in (2027, 2028, 2029)), "DCF 與同業法都只用情境 B"),
        ("只看基準情境：相對現價", f"=B{_q+1}/px-1", "三情境加權高於現價，靠的是樂觀情境"),
        ("樂觀情境占 DCF 目標價", "=tp_wA*B21/B24", "權重 × 情境 A 價值 ÷ DCF 目標價"),
        ("只看 DCF：相對現價", "=B24/px-1", ""), ("只看同業（調整後）：相對現價", "=tp_comp_adj/px-1", ""), ("同業法不做相對倍數調整：加權目標價相對現價", "=(tp_w_dcf*B24+(1-tp_w_dcf)*B36)/px-1", "")), 1):
    V.cell(_q + _k, 1, _a); V.cell(_q + _k, 2, _f).number_format = "#,##0.0" if _k == 1 else "0.0%" if _k == 3 else "+0.0%;-0.0%"; V.cell(_q + _k, 5, _n)
print(_vn.apply(wb, prev='v0.4.9', ver='v0.5.0', built="2026-12-25", note='依公司 3Q26 法說與 10、11 月營收更新輸入——(1) 4Q26 營收季增 3% → 7%；(2) 事業群比重改用 3Q26 實績（雲端及物聯網 58.8%、光電 14.2%）；(3) 光電 2027 年成長 5% → 10%（公司法說）；(4) 營運資金占營收增量 13.6% → 20%（存貨天數 59 → 108 天）；(5) 同業前瞻本益比改用 3Q26 財報後的未來 12 個月共識每股盈餘（台達電、Vertiv、Eaton、Flex）；(6) 本公司前瞻每股盈餘改取目標時點（現價日＋12 個月）起算的未來 12 個月，比例由日期自動算；(7) 市場共識每股盈餘 12.97 → 15.23 元（第三季財報後）；(8) 保守情境 2029 年顆數係數讀上游新值。情境權重、方法權重、相對倍數係數不變', short='4Q26 季增、事業群比重、光電成長、營運資金、同業 EPS 更新到 3Q26 財報後'))  # v0.5.0（2026-12-25）
# 複核後新增：同業法的期間由現價日自動算（全專案統一：目標時點＝現價日＋12 個月，起算未來 12 個月）；放在輸入頁最後，不位移既有列
from openpyxl.workbook.defined_name import DefinedName as _DN
_r = IN.max_row + 2
IN.cell(_r, 1, "ZB. 目標時點與同業法期間（由現價日自動算）").font = BOLD
for _k, _l, _u, _f, _t, _s1, _s2 in (
        ("px_date", "現價日", "日期", "=DATE(2026,11,20)", "Verified", "markets/prices/closes_latest.csv 收盤日", "每週換價時自動改成最新收盤日；目標時點＝現價日＋12 個月"),
        ("ntm_w27", "同業法：目標時點起 12 個月落在 FY2027 的比例", "%", "=MAX(0,DATE(2027,12,31)-EDATE(px_date,12))/365", "Derived", "由現價日自動算", "全專案統一：同業法的 EPS＝目標時點起算的未來 12 個月"),
        ("ntm_w29", "同業法：目標時點起 12 個月落在 FY2029 的比例", "%", "=MAX(0,EDATE(px_date,12)-DATE(2027,12,31))/365", "Derived", "由現價日自動算", "其餘比例為 FY2028")):
    _r += 1
    for _c, _v in ((1, _k), (2, _l), (3, _u), (5, _f), (7, _t), (8, _s1), (9, _s2)): IN.cell(_r, _c, _v)
    IN.cell(_r, 5).number_format = "yyyy-mm-dd" if _k == "px_date" else "0.0%"
    wb.defined_names[_k] = _DN(_k, attr_text=f"In!$E${_r}")
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "liteon")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("LITEON_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE,
               "UNOTE": UNOTE, "T": T, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0, "block_end": block_end},
              open(os.environ["LITEON_ROWMAP"], "w"), ensure_ascii=False, indent=1)
