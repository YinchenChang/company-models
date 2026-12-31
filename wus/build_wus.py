# 滬電股份（002463.SZ；WUS Printed Circuit）收支與估值模型 v0.1.0（AI供應鏈：載板與 PCB 次產業；AI 交換器與伺服器高多層 PCB）
# 用法：python3 wus/build_wus.py raw.xlsx ；再以 LibreOffice headless（或 tools/textdb/bin 替身）重算
# 架構沿用勝宏科技模型 victory_giant/ v0.4.7（同為 A 股 AI PCB、人民幣報表；2026-12-18 建置），公司數字與假設全部換成滬電。
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億人民幣（RMB B）；每 GW PCB 金額以美元輸入、以匯率 fx 換算；EPS：人民幣。
# 口徑：歸屬母公司淨利（中國企業會計準則）。每 GW PCB 金額讀 Siliconomics（行業變數單一來源）；滬電份額、產能、毛利率在本模型。
# FY2030–FY2032 為收斂法（上游只到 2029）；目標價＝DCF 與 Comparable 加權（Val 第 0 節）。
import sys, os, glob
VNOTE = ("(1) 三個情境自 2027 年起分開：樂觀的份額、價格、毛利率改善取高值，保守取低值（前版 2027、2028 年三情境相同，保守 2029 年還高於基準）；"
         "(2) 2027 年 AI 毛利率額外改善 +3 → +1.5 個百分點（全公司毛利率約 44%，在 2026 全年約 42% 與下半年約 46% 之間）；(3) 費用隨營收成長的比例 0.8 → 0.9（公司前三季實績）；"
         "(4) 四家同業與本公司的前瞻每股盈餘改用第三季財報後的共識；(5) 敏感度基準由情境 A 改為情境 B；(6) 市場目標價更新。價格指數仍借用勝宏模型，公司沒有揭露價格")
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
import cycle_position as CP
import valuation_rule as VR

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
NET_F = only("markets/network/dist/*.xlsx"); TSMC_F = only("tsmc/dist/*.xlsx"); BR_F = only("markets/chip_bridge/dist/*.xlsx")
EMC_F = only("emc/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
ITC = None
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    if r[0].value == "AI IT 資本支出（認列出貨口徑；部署 GW 用）":
        ITC = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert ITC and all(v is not None for v in ITC[0]), ITC
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith("um"):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
assert all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()
BR = {}
for r in openpyxl.load_workbook(BR_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("racks", "capit"):
        BR[k] = (r[4].value, r[7].value, f"{rel(BR_F)}｜In!E{r[0].row}（GB300）、H{r[0].row}（VR200）")
assert len(BR) == 2, BR.keys()
EMC = {}
for r in openpyxl.load_workbook(EMC_F, data_only=True)["Units"].iter_rows(min_row=4):
    lab = r[0].value
    for key, want in (("ccl", "每 GW 高速 CCL 金額（合計，不含價格指數）"), ("emcpg", "每 GW 台光電 AI 相關營收")):
        if lab == want:
            EMC[key] = ([r[2 + j].value for j in range(4)], f"{rel(EMC_F)}｜Units!C{r[0].row}:F{r[0].row}")
assert len(EMC) == 2 and all(v is not None for v in EMC["ccl"][0]), EMC

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億人民幣（RMB B），每 GW PCB 金額為百萬美元；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝滬電股份定期報告（深交所、巨潮）與投資者關係活動紀錄（經媒體轉述）；公司的訂單、產品組合與產能說法為 Interested-party；券商估計皆為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
H1R = "https://stock.10jqka.com.cn/20260825/c679273898.shtml"
Q3N = "https://m.cls.cn/detail/2516554"
SAQ = "https://stockanalysis.com/quote/she/002463/financials/income-statement/?p=quarterly"
IR11 = "https://stock.10jqka.com.cn/20261112/c681771163.shtml"
FY25 = "https://pdf.dfcfw.com/pdf/H3_AP202604241821528775_1.pdf"
FY25B = "https://pdf.dfcfw.com/pdf/H3_AP202603311820915887_1.pdf"
SINA25 = "https://finance.sina.cn/cj/2026-03-31/detail-inhswttx9191403.d.html"
CAPN = "https://news.10jqka.com.cn/20261016/c680764251.shtml"
THAI = "https://stock.10jqka.com.cn/20260706/c677987264.shtml"
HA = "https://pdf.dfcfw.com/pdf/H3_AP202611131831683087_1.pdf"
THS = "https://basic.10jqka.com.cn/002463/worth.html"
SA = "https://stockanalysis.com/quote/she/002463/"
GJ = "https://pdf.dfcfw.com/pdf/H3_AP202605241822839616_1.pdf"
FXS = "https://cj.sina.com.cn/articles/view/1663612603/6328b6bb0200248kg"

sec("A. AI 部署規模（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；本模型以此除以每 GW IT 資本支出得到部署 GW（與勝宏、台光電模型相同）" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合每 GW IT 資本支出與每 GW PCB 金額用）", "%", *SIL.vals("vr26"), "Interested-party", "TrendForce 2026 組合 Rubin 22%（經 markets/memory；與勝宏、台光電模型相同）", "VR200 自 2026 Q3 起出貨（國金證券 2026-05，Interested-party）")
inp("racks_gb", "每 GW 機架數（GB300）", "架", None, BR["racks"][0], None, "Derived", BR["racks"][2], "Recon 用：每架 PCB 金額換算")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("fx", "匯率（人民幣 ÷ 美元）", "RMB/US$", *SIL.vals("fx_rmb"), "Verified", "中國經濟網 2026-10-16：中間價 6.7220（網址見 Sources 頁）", "Siliconomics 單一來源（與勝宏模型相同）")

sec("B. 每 GW AI 高速 PCB 金額（讀 Siliconomics）與滬電份額（本模型）")
inp("cmp_26", *SIL.row9("pcb_cmp_26")[1:])
inp("sw_26", *SIL.row9("pcb_sw_26")[1:])
inp("mid_26", *SIL.row9("pcb_mid_26")[1:])
for key in ("cmpx", "swx", "midx"):
    for y in (27, 28, 29):
        inp(f"{key}_{y}", *SIL.row9(f"pcb_{key}_{y}")[1:])
for y, v in ((27, (0.85, 0.95, 1.05)), (28, (0.75, 0.90, 1.00)), (29, (0.70, 0.85, 1.00)), ):
    inp(f"rel_{y}", f"滬電份額 20{y} ÷ 2026（相對值）", "x", *v, "Assumed",
        "滬電為高速交換器與路由板最大供應商之一：1H26 交換器與路由 71.39 億元、AI 伺服器與 HPC 18.28 億元（公司半年報，經同花順）；1.6T 交換器產品批量出貨、224Gbps 小批量、3.2T 與 448Gbps 預研（公司 2026-11 調研）" if y == 27 else "同上",
        "對手擴產：勝宏、深南、生益電子、鵬鼎、景旺與臺灣、美國廠（TTM 等）同期擴產；份額相對值下滑反映新進產能分食（Assumed）" if y == 27 else "—")
for y, v in ((27, (0.95, 1.00, 1.03)), (28, (0.90, 0.97, 1.02)), (29, (0.85, 0.94, 1.00))):
    inp(f"pp_{y}", f"PCB 價格指數 20{y}（2026＝1；同規格降價或漲價，不含世代升級）", "x", *v, "Assumed",
        "同勝宏模型的價格指數假設（同規格價格隨新產能到位回落；世代升級已在每 GW 金額指數內）" if y == 27 else "同上",
        "公司：訂單需求充沛、產能維持高位（2026-11 調研，Interested-party）；原料（銅箔、玻纖布）上漲可轉嫁程度未揭露" if y == 27 else "新產能到位後價格回落（Assumed）")

sec("C. 產能（全產全銷：營收上限＝FY2026 營收 × 產值產能指數 × 價格指數）")
CAPS = "公司公告投資：昆山青淞 AI 晶片配套高端 PCB 約 43 億元（2025-06 開工、2026 下半年試產）、黃石高多層與 HDI 不超過 36 億元；2026 年 1–4 月再公告 20（光電融合板，3 億美元）＋33＋55＋68 億元＝176 億元（同花順 2026-10-16）"
CAPD = "泰國基地：2025 年營收約 2.89 億元、1Q26 約 2.95 億元，資料通訊產能利用率基本滿載、2026 年前三季轉盈（同花順 2026-07-06、2026-11 調研）；FY2025 營收 ÷ 期末固定資產＝189.45 ÷ 81.86＝2.3 倍（stockanalysis）"
for y, v in ((27, (1.30, 1.45, 1.60)), (28, (1.55, 1.80, 2.10)), (29, (1.80, 2.15, 2.50))):
    inp(f"cx_{y}", f"平均產值產能 20{y} ÷ FY2026 營收（產能指數；以 FY2026 產品價格計）", "x", *v, "Assumed",
        CAPS if y == 27 else ("同上；2029 年 × FY2026 營收約 720 億元（已公告投資約 255 億元若以每元投資年產值 1.2–1.5 元換算，約增 300–380 億元，即 1.9–2.1 倍；基準 2.15 另含既有廠去瓶頸，偏高端）" if y == 29 else "同上"),
        CAPD if y == 27 else ("新廠爬坡與良率：時程未揭露；低值反映延遲" if y == 28 else "—"))

sec("D. 營收結構錨點（公司揭露金額 × 營收）")
inp("ai_25", "2025 年 AI 相關營收（高速交換器與路由＋AI 伺服器與 HPC）÷ 營收", "%", None, "=(8.169+3.006)/18.945", None, "Verified", FY25 + "（中郵證券 2026-04-23 轉引 2025 年報：交換器與路由 81.69 億、AI 伺服器與 HPC 30.06 億、一般伺服器 25.40 億、無線及其他 9.41 億、汽車 30.45 億；營收 189.45 億）", "華金證券 2026-03-29 年報點評：交換器與路由約 81.69 億元（+109.89%）（" + FY25B + "）")
inp("g_nai26", "2026 年非 AI 營收年增（一般伺服器、汽車、無線及其他、其他業務）", "%", 0.10, 0.20, 0.30, "Derived", H1R + "：1H26 營收 136.89 億 − 交換器與路由 71.39 − AI 伺服器與 HPC 18.28＝非 AI 47.22 億；× 2 ÷ FY2025 非 AI 77.70 億 − 1＝+21.5%", "汽車 1H26 14.38 億（+1.11%）；一般伺服器 1H26 20.46 億（公司半年報）")
for y, v in ((27, (0.0, 0.08, 0.15)), (28, (0.0, 0.08, 0.15)), (29, (0.0, 0.06, 0.12))):
    inp(f"g_nai{y}", f"非 AI 營收年增 20{y}（一般伺服器、汽車、無線及其他）", "%", *v, "Assumed",
        "汽車 2025 年 +26.41%、1H26 +1.11%；一般伺服器隨 CPU 伺服器換機成長（公司半年報）" if y == 27 else "同上", "產能優先給 AI 與交換器（Assumed）" if y == 27 else "—")

sec("E. 毛利率")
inp("d_ai", "AI 相關（高速交換器、AI 伺服器）毛利率高於其他營收的幅度", "pt", 0.08, 0.12, 0.16, "Assumed", "部門別毛利率：企業通訊（資料通訊）接近 40%（市值風雲 2026-03-31，經新浪）；PCB 整體 36.91%（華金證券 2026-03-29）；汽車板毛利率未揭露：未找到", "1H26 PCB 毛利率 40.52%（+4.06pt）（公司半年報）")
for y, v in ((27, (0.0, 0.015, 0.03)), (28, (-0.01, 0.03, 0.05)), (29, (-0.02, 0.03, 0.05))):
    inp(f"gmu_{y}", f"AI 相關毛利率額外改善 20{y}（FY2026 下半年組合延續；不含價格）", "pt", *v, "Assumed",
        "毛利率：1Q26 35.6%、2Q26 38.2%、3Q26 46.4%（stockanalysis 季報：毛利 2,214／2,857／4,427 ÷ 營收 6,214／7,475／9,536 百萬元）；FY2026 平均約 42%、下半年約 45.7%；2027 年基準 +1.5 個百分點使全公司毛利率約 44%，在兩者中間（東吳證券 2026-10-27 預估 44.1%，Interested-party，只作對照）；高值 +3 點約等於下半年水準延續（v0.2，2026-12-24；原基準 +3、高 +5）" if y == 27 else "同上",
        "下行風險：新廠爬坡折舊、原料（銅箔、玻纖布）上漲；華安證券預估毛利率 2026–28 年 36.9%／37.1%／37.3%（Interested-party，只作 Recon）" if y == 27 else "—")

sec("F. FY2026 錨點（1Q–3Q26 實績＋4Q26 假設；3Q26 季報 2026-10-27 公布）")
inp("q1_rev", "1Q26 營收（實績）", "RMB B", None, 6.214, None, "Verified", SAQ + "：1Q26 6,214 百萬元", "1H26 136.89 億（公司半年報）→ 2Q26 74.75 億")
inp("q3g", "3Q26 營收季增（實績）", "%", None, "=9.536/(13.689-q1_rev)-1", None, "Verified", Q3N + "：3Q26 營收 95.36 億元（年增 90.02%）、歸母淨利 26.99 億元（年增 160.77%）；前三季營收 232.25 億、歸母 56.22 億", "stockanalysis 季報：3Q26 毛利 4,427、營業利益 3,484、稅前 3,076 百萬元")
inp("q4g", "4Q26 營收季增", "%", 0.0, 0.08, 0.15, "Assumed", "昆山青淞新產能 2026 下半年試產、泰國規模化營運；公司稱產能維持高位、訂單充沛（2026-11 調研，" + IR11 + "）", "華安證券 FY2026 營收 339.77 億（隱含 4Q26 107.5 億、季增 12.8%；Interested-party）")
inp("q_gm", "4Q26 毛利率", "%", 0.42, 0.45, 0.47, "Assumed", "3Q26 46.4%（毛利 4,427 ÷ 營收 9,536 百萬元；stockanalysis 季報）；2Q26 38.2%", "新產能試產初期折舊與良率（Assumed）")
inp("q_opx", "4Q26 營業費用（銷售、管理＋研發）÷ 營收", "%", 0.09, 0.095, 0.10, "Assumed", "3Q26：銷管 393.52＋研發 537.11＝930.63 百萬元、9.8%（stockanalysis 季報）", "前三季研發年增約八成（公司）")
inp("q_nop", "4Q26 營業外與財務淨額（稅前 − 營業利益）", "RMB B", -0.40, -0.15, 0.0, "Assumed", "1Q26 −0.086、2Q26 −0.110、3Q26 −0.408 十億元（stockanalysis 季報：稅前 − 營業利益；含利息費用 −0.066 與其他營業外 −0.365）", "借款 9/30 94.3 億元（stockanalysis 資產負債表）")
inp("q_nir", "歸屬母公司淨利 ÷ 稅前（4Q26）", "%", 0.86, "=(1.242+1.681+2.699)/(1.393+1.915+3.076)", 0.90, "Derived", "前三季：歸母 56.22 ÷ 稅前 63.84 億＝0.881（stockanalysis 季報）", "高新技術企業稅率 15%（Assumed）")
inp("sh_1h", "1H26 加權股數（十億股）", "十億股", None, "=(1.242+1.681)/(0.65+0.87)", None, "Derived", "1H26 歸母淨利 29.23 億 ÷ 基本 EPS（1Q 0.65＋2Q 0.87；stockanalysis 季報）", "公司半年報基本 EPS 1.5191 元")
inp("sh_h2", "下半年股數（2026-09-30 股本＋9-30 行權、10-08 交收；十億股）", "十億股", None, "=1.928555322+0.002020738", None, "Verified", "滬電 2026 年第三季度報告（官方 PDF，Gemini 留存） p.4–5：股本 1,928,555,322 股＋2026-09-30 自主行權 2,020,738 股（10-08 交收，未含在 9-30 股本）", "3Q26 加權股數 1,924 百萬股（stockanalysis 季報）")

sec("G. 營業費用、業外、稅與股數（FY2027 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.8, 0.9, 1.0, "Assumed", "前三季營業費用（銷管＋研發）24.09 億、年增 64%；營收 +71.9%（stockanalysis 季報）→ 彈性約 0.9", "研發年增約八成（公司）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.01, "Assumed", "無", "Sens 用 ±1 個百分點")
inp("nop_f", "營業外與財務淨額（每年）", "RMB B", -1.5, -0.8, 0.0, "Assumed", "前三季 −0.60 十億元（stockanalysis 季報）；借款 94.3 億元（9/30）且擴產持續舉債", "匯兌、公允價值變動不外推")
inp("nir_f", "歸屬母公司淨利 ÷ 稅前（FY2027 起）", "%", 0.86, 0.88, 0.90, "Derived", "同 q_nir（前三季 0.881）", "—")
inp("sh_g", "股數年變動", "%", 0.0, 0.0, 0.01, "Assumed", "公司擬回購 5–10 億元（2026-11 調研）；股權激勵：2024 年股票期權第一個行權期可行權 14.76 百萬份（行權價 19.22 元；三季報 p.4），未行權部分以庫藏股法計入評價股數 sh_v（v0.1.1）", "—")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("H. 共識、券商、研調與上游 CCL（只作 Recon 對帳，不作校準）")
for y, rv, ep in ((26, 30.877, 3.81), (27, 46.335, 6.35), (28, 64.185, 9.09)):
    inp(f"cons_rev{y}", f"共識 FY20{y} 營收（同花順平均）", "RMB B", None, rv, None, "Interested-party", THS + "（2026-12-17 擷取；18／17／17 家）", "—")
    inp(f"cons_eps{y}", f"共識 FY20{y} EPS（同花順平均）", "RMB", None, ep, None, "Interested-party", THS, {26: "區間 2.27–4.36", 27: "區間 5.48–7.45", 28: "區間 7.89–10.40"}[y])
for y, rv, ep in ((26, 33.977, 4.14), (27, 51.230, 6.15), (28, 82.005, 9.38)):
    inp(f"jpm_rev{y}", f"華安證券 FY20{y} 營收（2026-11-12）", "RMB B", None, rv, None, "Interested-party", HA, "—")
    inp(f"jpm_eps{y}", f"華安證券 FY20{y} EPS（2026-11-12）", "RMB", None, ep, None, "Interested-party", HA, "買進；未給目標價" if y == 26 else "—")
inp("gs_eps27", "東吳證券 FY2027 EPS（2026-10-27）", "RMB", None, 7.43, None, "Interested-party", THS + "（同花順研報列表：東吳證券 2026-10-27 EPS 4.21／7.43／10.40）", "—")
inp("ms_ccl_gb", "Morgan Stanley：每架 CCL 金額 GB300（台光電模型所引）", "US$K", None, 6.695, None, "Interested-party", "https://www.itiger.com/news/1142209073（Deep News 2026-09-23 轉述；與台光電模型 In 頁相同）", "VR200 18.75K；用於對照每架 PCB ÷ 每架 CCL")
inp("ms_rk_gb", "Morgan Stanley：每架 PCB 金額 GB300 NVL72", "US$K", None, 35.1, None, "Interested-party", GJ + "（國金證券轉引 Morgan Stanley 供應鏈調查）", "整櫃 BOM 3.995 百萬美元")
inp("ms_rk_vr", "Morgan Stanley：每架 PCB 金額 VR200 NVL72", "US$K", None, 116.7, None, "Interested-party", GJ, "+233%；整櫃 BOM 7.803 百萬美元")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"emc_ccl{y}", f"台光電模型：每 GW 高速 CCL 金額 20{y}（合計）", "US$M/GW", None, EMC["ccl"][0][j], None, "Derived", EMC["ccl"][1], "唯讀台光電成品（CCL 口徑；與每 GW PCB 金額分開，只在 Recon 對照）" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28)):
    inp(f"emc_pg{y}", f"台光電模型：每 GW 台光電 AI 相關營收 20{y}", "US$M/GW", None, EMC["emcpg"][0][j], None, "Derived", EMC["emcpg"][1], "唯讀台光電成品")

sec("I. 價格與估值")
inp("px", "股價（2026-10-22 收盤，深交所 A 股）", "RMB", None, 106.96, None, "Interested-party", "stockanalysis（2026-10-22 收盤 106.96；與勝宏模型同業列同日）", "之後由後處理換到 11-20 收盤錨點，再由每週換價換到最新收盤")
inp("pe_ttm", "近 12 月 P/E（stockanalysis，10-22）", "x", None, 41.12, None, "Interested-party", SA, "近 12 月 EPS 2.60")
inp("fpe", "前瞻 P/E（收盤 ÷ 共識每股盈餘，10-22）", "x", None, 20.66, None, "Interested-party", SA, "勝宏模型同業列同值（002463.SZ 20.66，2026-10-22）")
inp("cons_feps", "共識前瞻 12 月 EPS（10-22 股價 106.96 ÷ 當日前瞻 P/E）", "RMB", None, "=106.96/fpe", None, "Derived", "stockanalysis 前瞻 P/E 20.66（2026-10-22）", "共識前瞻 EPS 的直接數字：未找到")
inp("cons_tp", "市場共識目標價（賣方平均）", "RMB", None, 144.01, None, "Interested-party", "https://cj.sina.com.cn/articles/view/1850649324/6e4eaaec02002o4up：最近 90 天 13 家機構目標均價 144.01（2026-12-08）", "華泰證券 2026-11-14 目標價 121.22（原 142.56；同花順研報列表）")
REV10 = [None, 4.6267, 5.4969, 7.1285, 7.4600, 7.419, 8.336, 8.938, 13.342, 18.945]
NI10 = [None, 0.2035, 0.5704, 1.2060, 1.3428, 1.064, 1.362, 1.513, 2.587, 3.822]
inp("nim_avg", "九年平均淨利率（2017–2025，歸屬母公司淨利 ÷ 營收；2016 年缺）", "%", None,
    "=AVERAGE(" + ",".join(f"{n}/{v}" for n, v in zip(NI10, REV10) if v) + ")", None, "Derived",
    "2017–2019：公司 2019 年年報（深交所 2020-03-26）；2020：公司 2020 年年報（深交所 2021-03-25）；2021–2025：stockanalysis 年度損益表",
    "2016 年：未找到（深交所 2017 年報連結指向他公司）")

sec("J. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期收斂基準（情境 B 的 FY2032 營收年增；FY2030 起資本支出率穩態更新用；DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "與勝宏模型相同")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（情境 B FY2029 與九年平均的中點）", "%", None, 0, None, "Derived", "PL 頁情境 B FY2029、In 頁 nim_avg", "—")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝九年平均淨利率）", "%", None, "=nim_avg", None, "Derived", "In 頁 nim_avg", "—")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

# ---------------- v0.4（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0） ----------------
SA_BS = "stockanalysis 資產負債表（百萬人民幣；stockanalysis.com/quote/she/002463/financials/balance-sheet/；2026-12-18 讀取）"
SA_BQ = "stockanalysis 季度資產負債表（百萬人民幣；stockanalysis.com/quote/she/002463/financials/balance-sheet/?p=quarterly；2026-12-18 讀取；資料源為 2026-10-27 公告之 2026 年第三季度報告）"
SA_CF = "stockanalysis 現金流量表（年度，百萬人民幣；stockanalysis.com/quote/she/002463/financials/cash-flow-statement/；2026-12-18 讀取）"
SA_IS = "stockanalysis 損益表（年度，百萬人民幣；stockanalysis.com/quote/she/002463/financials/；2026-12-18 讀取）"
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定；與勝宏模型同一張表，滬電 002463 在樣本內）"
for _row in FD.in_rows(dict(
        date="2026-12-31", amt="RMB B", shu="十億股", ccy="RMB",
        rf=(0.0161, "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（https://tradingeconomics.com/china/government-bond-yield；2026-11-05 讀取）", "Investing.com 中國 10 年期國債 2026-10-23 1.615%（https://www.investing.com/rates-bonds/china-10-year-bond-yield-historical-data）", "無風險利率（中國 10 年期國債殖利率，2026-11-05）"),
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取；同 nvidia/ v0.3.2）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」rf＝美國 10 年期＋CRP、g＝MIN(3%, 5%)"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：CN PCB 同業 5 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 上證綜指 000001.SS 迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.4.1 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0091, "Interested-party", "Damodaran Country Risk Premium 表（2026 年 1 月更新）：China（Moody's A1）CRP 0.91%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋CRP，不設股權成本下限；Damodaran 2026-07 更新檔未取得，沿用 2026-01 表"),
        kd=("=rf+0.005", "Assumed", "中國 10 年期國債＋信用利差 0.5%（Assumed；銀行借款為主，利息費用未取得）", "負債占資本很小，對 WACC 影響很小"),
        tax_w=("=1-nir_f", "Derived", "＝1 − In 頁 nir_f（歸屬母公司淨利 ÷ 稅前，與 PL 推導區塊同一口徑）", "stockanalysis 季報：前三季所得稅 7.60 ÷ 稅前 63.84 億＝11.9%；高新技術企業稅率 15%。NOPAT 各年同用本值"),
        debt=("=4.178+0.52226+4.725", "Verified", SA_BQ + "：2026-09-30 短期借款 4,178＋一年內到期的長期借款 522.26＋長期借款 4,725 百萬元", "6 月底 83.2 億元；擴產資金以借款為主"),
        lease=(0.0, "Verified", SA_BQ + "：2026-09-30 租賃負債未列（2025 年底流動 7.55＋非流動 11.84 百萬元，金額很小）", "—"),
        cash=("=6.552843+1.356234", "Derived", "滬電 2026 年第三季度報告（官方 PDF，Gemini 留存） p.5 合并资产负债表 2026-09-30：货币资金 6,552.8＋一年内到期的非流动资产 1,356.2 百萬元（期初 2,835.3）；後者依 Gemini 讀 2026 半年報附註五（八）為一年內到期的定期存款本息、未受限（本線未讀到該附註，故標 Derived；v0.1.1，Gemini A02-wus-01）", "受限資金金額季報轉載未列：未找到；不扣"),
        inv=("=1.033852+0.025977+0.085015", "Verified", "滬電 2026 年第三季度報告（官方 PDF，Gemini 留存） p.5：其他权益工具投资 1,033.9＋长期股权投资 26.0＋其他非流动金融资产 85.0 百萬元（v0.1.0 的 stockanalysis「長期投資」1,060 只含前兩項；v0.1.1 補其他非流動金融資產，Gemini A02-wus-02）", "Sens：不計"),
        mi=(0.01582, "Verified", SA_BQ + "：2026-09-30 少數股東權益 15.82 百萬元", "—"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=SA_BQ,
                  div=(0, "Verified", "stockanalysis 股利頁（https://stockanalysis.com/quote/she/002463/）：FY2025 股利每股 0.50 元，除息 2026-05-08（早於資產負債表日）", "2026-10～12 無已宣告股利")),
        dps=(0.5, "Verified", "最近一次已發放的年度現金股利（規格 3a）：FY2025 每股 0.50 元（stockanalysis，除息 2026-05-08）", "FY2022–FY2025 每年 0.50 元（FY2021 0.15）"),
        sh=("=sh_h2+0.008549227*MAX(0,1-19.22/px)", "Derived", "＝sh_h2＋未行權期權（庫藏股法）：2024 年股票期權第一個行權期可行權 14,761,750 份 − 已行權 6,212,523 份＝8,549,227 份（滬電 2026 年第三季度報告（官方 PDF，Gemini 留存） p.4），行權價 19.22 元（2026 半年報 p.23–24）；未屆行權期的其餘期權數本線未讀到，未計（v0.1.1，Gemini A02-wus-03）", "滬電 2026 年第三季度報告（官方 PDF，Gemini 留存）"),
        fc_da=(0.03, "=AVERAGE(0.41683/8.938,0.48859/13.342,0.5952/18.945)", 0.06, "Derived", SA_CF + "：折舊攤銷 416.83／488.59／595.2 ÷ 營收 8,938／13,342／18,945（FY2023–25）＝4.7%／3.7%／3.1%，平均 3.8%", "本模型 PL 沒有逐年資本支出／折舊列，DCF 維持占營收比例（tools/fcff_dcf.py）"),
        fc_cx=(0.08, "=AVERAGE(0.81047/8.938,2.148/13.342,3.198/18.945)", 0.26, "Derived", SA_CF + "：資本支出 810.47／2,148／3,198 ÷ 營收（同上）＝9.1%／16.1%／16.9%，平均 14.0%", "1H26 購建長期資產付現 36.02 億元、占營收 26.3%（公司半年報，經同花順）；Sens 高 26%"),
        fc_cx_ss=("=fc_da_ss*(1+g_tv)+0.005", "Assumed", "長期穩態（FY2032）：折舊 ×（1＋g）＋0.5pt（維持性投資略多於折舊）", "FY2029 起由近期比例線性收斂"),
        fc_wc=(0.10, "=AVERAGE((2.785+1.749+0.09833-2.205-0.58723-0.02264-0.3833)/8.938,(4.614+2.436+0.22489-3.121-0.9131-0.02888-1.099)/13.342,(6.214+4.246+0.29421-5.068-1.14-0.06582-1.559)/18.945)", 0.20, "Derived", SA_BS + "：近三年（FY2023–25 年底）營運資金 ÷ 營收平均；營運資金＝應收（含其他應收）＋存貨＋其他流動資產 − 應付 − 應計費用 − 預收 − 其他流動負債＝14.3／21.1／29.2 億元 ÷ 營收＝16.0%／15.8%／15.4%", "應收 9/30 102.5 億、存貨 71.4 億（季報）；Sens 低／高 10%／20%"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β：自算 CN PCB 同業中位數，Blume 調整（0.67β＋0.33）", "x", None, 1.67, None, "Derived",
    BETA_SRC + "：CN PCB 同業 5 家（300476 002463 002916 002938 688183），對 上證綜指 000001.SS 迴歸、Hamada 去槓桿、現金修正後中位數 2.00；Blume 調整 0.67 × 2.00＋0.33＝1.670",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高＝β_u ∓ beta_du")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "—")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")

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
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億人民幣；EPS 為人民幣；股數為十億股）。藍字＝輸入；黑字＝公式。實績取自 stockanalysis 季度與年度損益表（資料源為滬電股份定期報告）與公司半年報、三季報轉載"
Q["A2"] = ("FY2026 錨點＝1Q–3Q26 實績＋4Q 假設（營收季增、毛利率、營業費用率、營業外、淨利 ÷ 稅前）。營業費用＝毛利 − 營業利益（stockanalysis 營業利益；含銷售、管理、研發與其他營業費用）；"
           "營業外與財務淨額＝稅前 − 營業利益（含利息費用、匯兌與其他營業外）。")
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1", "來源2／說明"])
S1 = "stockanalysis 年度與季度損益表（https://stockanalysis.com/quote/she/002463/financials/ ；?p=quarterly；2026-12-18 讀取；資料源為公司定期報告）"
S2 = "1H26：公司半年報（經同花順 2026-08-25：營收 136.89 億、歸母 29.23 億、基本 EPS 1.5191）；3Q26：財聯社 2026-10-27（營收 95.36 億、歸母 26.99 億）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
qrow(4, "營收", {"B": 18.945, "C": "=6.214+7.475", "D": 9.536, "E": "=D4*(1+q4g)"}, tag="Verified／Assumed（4Q 季增）", s2="1Q26 62.14、2Q26 74.75、3Q26 95.36 億元；FY2025 189.45 億元（公司年報）")
qrow(5, "毛利", {"B": 6.505, "C": "=2.214+2.857", "D": 4.427, "E": "=E4*q_gm"}, tag="Verified／Assumed", s2="毛利率 1Q26 35.6%、2Q26 38.2%、3Q26 46.4%；FY2025 34.3%（stockanalysis；券商引年報 35.5%，口徑差異為營業總收入與營業成本範圍）")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(7, "營業費用（毛利 − 營業利益）", {"B": "=B5-B8", "C": "=C5-(1.479+2.025)", "D": "=D5-3.484", "E": "=E4*q_opx"}, tag="Derived／Assumed", s2="營業利益 1Q26 1,479、2Q26 2,025、3Q26 3,484 百萬元（stockanalysis 季報）；銷管＋研發 3Q26 930.63 百萬元")
qrow(8, "營業利益（毛利 − 營業費用）", {"B": 4.289, "C": "=C5-C7", "D": "=D5-D7", "E": "=E5-E7"}, tag="Interested-party（stockanalysis）／Derived", s2="FY2025 stockanalysis 營業利益 42.89 億")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(10, "營業外與財務淨額", {"C": "=C11-C8", "D": "=D11-D8", "E": "=q_nop"}, tag="Derived／Assumed", s1="稅前 − 營業利益（stockanalysis 季報）", s2="FY2025：未列（含在淨利錨點內）")
qrow(11, "稅前利益", {"C": "=1.393+1.915", "D": 3.076, "E": "=E8+E10"}, tag="Verified", s1="stockanalysis 季報：稅前 1Q26 1,393、2Q26 1,915、3Q26 3,076 百萬元", s2="FY2025：未列")
Q["F10"] = "=SUM(C10:E10)"; Q["F11"] = "=SUM(C11:E11)"
qrow(12, "歸屬母公司淨利", {"B": 3.822, "C": "=1.242+1.681", "D": 2.699, "E": "=E11*q_nir"}, tag="Verified／Derived（4Q）", s2="FY2025 38.22 億（公司年報）；1H26 29.23 億；3Q26 26.99 億；前三季 56.22 億（年增 106.87%）")
qrow(13, "淨利 ÷ 營業利益", {c: f"={c}12/{c}8" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(14, "股數（十億股；加權）", {"B": "=3.822/1.97", "C": "=sh_1h", "D": "=sh_h2", "E": "=sh_h2"}, ann="=(sh_1h+sh_h2)/2", tag="Derived", s2="淨利 ÷ EPS；FY2026＝上半年與下半年平均")
qrow(15, "EPS", {c: f"={c}12/{c}14" for c in "BCDE"}, fmt="0.00", ann="=F12/F14", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(16, "  公司揭露 EPS", {"B": 1.97, "C": "=0.65+0.87", "D": 1.40}, fmt="0.00", ann="", tag="Verified", s2="口徑不一：FY2025 為稀釋 1.97（基本 1.99）；1H26（0.65＋0.87）與 3Q26 1.40 為季度基本 EPS（stockanalysis）")
qrow(17, "AI 相關營收（FY2025＝營收 × AI 占比；FY2026＝營收 − 非 AI）", {"B": "=B4*ai_25"}, ann="=F4-F18", tag="Verified／Derived", s1="AI 占比（In 頁 D 節：交換器與路由＋AI 伺服器與 HPC）", s2="1H26 交換器與路由 71.39＋AI 伺服器與 HPC 18.28＝89.67 億、占營收 65.5%（公司半年報）")
qrow(18, "非 AI 營收（FY2026＝FY2025 ×（1＋g_nai26））", {"B": "=B4-B17"}, ann="=B18*(1+g_nai26)", tag="Derived", s1="—", s2="一般伺服器、無線及其他、汽車、其他業務")
Q.cell(23, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
Q.cell(24, 1, "FY2026 營收年增"); Q["B24"] = "=F4/B4-1"
Q.cell(25, 1, "FY2026 AI 相關 ÷ 營收"); Q["B25"] = "=F17/F4"
Q.cell(26, 1, "FY2026 營業費用 ÷ 營收（不含財務費用）"); Q["B26"] = "=F7/F4"
Q.cell(27, 1, "FY2026 營收 ÷ 共識（同花順）− 1"); Q["B27"] = "=F4/cons_rev26-1"
Q.cell(28, 1, "FY2026 EPS ÷ 共識（同花順）− 1"); Q["B28"] = "=F15/cons_eps26-1"
Q.cell(29, 1, "下半年營收 ÷ 上半年 − 1"); Q["B29"] = "=(D4+E4)/C4-1"
for rr in range(24, 30): Q[f"B{rr}"].number_format = "0.0%"
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("ni", 12), ("sh", 14), ("eps", 15), ("ai", 17), ("nai", 18)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$F${rr}")
Q.column_dimensions["A"].width = 60
for c in "BCDEF": Q.column_dimensions[c].width = 15
Q.column_dimensions["G"].width = 26; Q.column_dimensions["H"].width = 90; Q.column_dimensions["I"].width = 70
Q.freeze_panes = "B4"

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029)
# v0.2（2026-12-24）：情境與行業一致——A＝份額、價格、AI 毛利率改善取高值；B＝基準；C＝取低值（產能、非 AI 各情境相同；作法同 gce/build_gce.py）
SCN_P = {"A": dict(rel="RHI", pp="PPHI", gmu="GUHI"), "B": dict(), "C": dict(rel="RLO", pp="PPLO", gmu="GULO")}
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
DEFP = dict(scn="B", cmpx="cmpx", swx="swx", midx="midx", rel="rel", pp="pp", cx="cx", mf="1", gn="g_nai", d="d_ai", gmu="gmu", opxa="0", phi="phi")
YH = ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # v0.4.4 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的 AI IT 資本支出 × wta（＝另一側讀數比值）；情境 A 不縮放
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
    sec_("A. AI 部署與每 GW AI 高速 PCB 金額（需求面；D 欄＝FY2026 校準年）")
    row("itc", "AI IT 資本支出 × 情境顆數係數", "US$B", {c_(y): f"=itc_{y % 100}*{umx(y, s)}" + ("" if y == 2026 else f"*{P['mf'][y] if isinstance(P['mf'], dict) else P['mf']}") for y in BU})   # v0.13：mf 可為年別 dict（Wattonomics 錨定）
    row("itpg", "每 GW IT 資本支出", "US$B", {"D": "=itpg_gb*(1-vr26)+itpg_vr*vr26", **{c_(y): "=itpg_vr" for y in BU[1:]}})
    row("gw", "部署 GW（IT 電力）", "GW", {c_(y): f"={c_(y)}{R['itc']}/{c_(y)}{R['itpg']}" for y in BU}, fmt="0.0")
    for k, lab, base, ix in (("vcmp", "每 GW PCB：加速器卡／運算板", "cmp_26", P["cmpx"]), ("vsw", "每 GW PCB：交換器板", "sw_26", P["swx"]), ("vmid", "每 GW PCB：中板／背板／其他", "mid_26", P["midx"])):
        row(k, lab, "US$M/GW", {"D": f"={base}", **{c_(y): f"={base}*{ix}_{y % 100}" for y in BU[1:]}}, fmt="#,##0")
    row("pgw", "每 GW AI 高速 PCB 金額（三項合計）", "US$M/GW", {c_(y): f"={c_(y)}{R['vcmp']}+{c_(y)}{R['vsw']}+{c_(y)}{R['vmid']}" for y in BU}, fmt="#,##0")
    row("mku", "AI 高速 PCB 市場（美元；不含價格指數）", "US$B", {c_(y): f"={c_(y)}{R['gw']}*{c_(y)}{R['pgw']}/1000" for y in BU})
    row("mkn", "AI 高速 PCB 市場（人民幣）", "RMB B", {c_(y): f"={c_(y)}{R['mku']}*fx" for y in BU}, fmt="#,##0.0")
    row("pp", "PCB 價格指數（FY2026＝1）", "x", {"D": "=1", **{c_(y): f"={P['pp']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh0", "滬電有效份額（FY2026 校準）＝ AI 相關營收 ÷ 市場", "%", {"D": f"=a26_ai/D{R['mkn']}"}, fmt="0.0%",
        note="Derived：分子為 FY2026 錨點營收 − 非 AI（公司：非 AI 持平）；分母為本模型的 AI 高速 PCB 市場（含 ASIC）")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh", "滬電有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("aid", "AI 相關營收（需求面）＝ 市場 × 份額 × 價格指數", "RMB B", {c_(y): f"={c_(y)}{R['mkn']}*{c_(y)}{R['sh']}*{c_(y)}{R['pp']}" for y in BU}, fmt="#,##0.0")
    sec_("B. 產能上限（全產全銷）與營收")
    row("cx", "平均產值產能指數（FY2026 營收＝1）", "x", {"D": "=1", **{c_(y): f"={P['cx']}_{y % 100}" for y in BU[1:]}}, fmt="0.00",
        note="FY2026 校準：公司稱在產產能滿載，FY2026 營收視為產能（Derived）")
    row("rcap", "產能上限營收 ＝ FY2026 營收 × 產能指數 × 價格指數", "RMB B", {c_(y): f"=a26_rev*{c_(y)}{R['cx']}*{c_(y)}{R['pp']}" for y in BU}, fmt="#,##0.0")
    row("nai", "非 AI 營收", "RMB B", {"C": "=a25_nai", "D": "=a26_nai", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gn']}{y % 100})" for y in BU[1:]}}, fmt="#,##0.0")
    row("ai", "AI 相關營收 ＝ MIN（需求面、產能上限 − 非 AI）", "RMB B", {"C": "=a25_ai", "D": f"=D{R['aid']}",
        **{c_(y): f"=MIN({c_(y)}{R['aid']},{c_(y)}{R['rcap']}-{c_(y)}{R['nai']})" for y in BU[1:]}}, fmt="#,##0.0", note="產能不足時，非 AI 照成長率出貨、AI 取剩餘產能（Assumed）")
    row("bind", "產能是否受限", "", {c_(y): f'=IF({c_(y)}{R["aid"]}>{c_(y)}{R["rcap"]}-{c_(y)}{R["nai"]}+0.0001,"受限","未受限")' for y in BU[1:]}, fmt="General")
    row("rev", "營收", "RMB B", {c_(y): f"={c_(y)}{R['ai']}+{c_(y)}{R['nai']}" for y in FYS}, fmt="#,##0.0")
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("aish", "AI 相關 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['ai']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("util", "需求面 ÷ 產能上限（AI 需求面＋非 AI）", "%", {c_(y): f"=({c_(y)}{R['aid']}+{c_(y)}{R['nai']})/{c_(y)}{R['rcap']}" for y in BU}, fmt="0.0%",
        note="大於 100%＝需求超過產能（營收由產能決定）")
    row("pgwe", "每 GW 滬電 AI 相關營收", "US$M/GW", {c_(y): f"={c_(y)}{R['ai']}/fx/{c_(y)}{R['gw']}*1000" for y in BU}, fmt="#,##0")
    sec_("C. 損益")
    row("gmn", "其他營收毛利率 ＝ 錨點毛利率 − 差距 × AI 占比（FY2026 校準）", "%", {"D": f"=a26_gp/D{R['rev']}-{P['d']}*D{R['aish']}"}, fmt="0.0%",
        note="Derived：讓 FY2026 毛利率等於錨點；AI 相關毛利率＝其他＋差距")
    row("gma", "AI 相關毛利率 ＝ 1 −（1 − 校準值）÷ 價格指數 ＋ 額外改善", "%", {"D": f"=D{R['gmn']}+{P['d']}", **{c_(y): f"=1-(1-$D${R['gmn'] + 1})/{c_(y)}{R['pp']}+{P['gmu']}_{y % 100}" for y in BU[1:]}}, fmt="0.0%",
        note="Derived：同規格成本不變，價格升降全部落在毛利；額外改善為新廠爬坡完成與組合（Assumed）")
    row("gp", "毛利", "RMB B", {"C": "=a25_gp", "D": "=a26_gp", **{c_(y): f"={c_(y)}{R['ai']}*{c_(y)}{R['gma']}+{c_(y)}{R['nai']}*$D${R['gmn']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("gm", "毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("opb", "營業費用（基準路徑）", "RMB B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,{P['phi']}*{c_(y)}{R['g']}))" for y in BU[1:]}}, fmt="#,##0.0",
        note="FY2025 含財務費用、FY2026 起不含（口徑見 Q 頁）")
    row("opx", "營業費用", "RMB B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("oi", "營業利益", "RMB B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS}, fmt="#,##0.0")
    row("oim", "營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("nop", "營業外與財務淨額", "RMB B", {"D": "=Q!F10", **{c_(y): "=nop_f" for y in BU[1:]}}, fmt="#,##0.0", note="FY2026＝Q 頁錨點（前三季實績＋4Q 假設；淨利錨點已含）；FY2025 含在淨利錨點內")
    row("ni", "歸屬母公司淨利", "RMB B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"=({c_(y)}{R['oi']}+{c_(y)}{R['nop']})*nir_f" for y in BU[1:]}}, fmt="#,##0.0")
    row("nioi", "淨利 ÷ 營業利益", "%", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['oi']}" for y in FYS}, fmt="0.0%")
    row("sh_", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", "E": "=sh_h2*(1+sh_g)", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in (2028, 2029)}}, fmt="0.0000",
        note="FY2027 起＝A＋H 股期末股數（FY2026 為加權）")
    row("eps", "EPS", "RMB", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['sh_']}" for y in FYS})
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
PL["A1"] = "PL — 滬電股份損益（十億人民幣；EPS 人民幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1H26 實績＋3Q、4Q 假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2026 三情境相同；顆數係數從 CY2028 開始，份額、價格、AI 毛利率改善從 FY2027 起依情境取高／基準／低值"
PL["A2"] = "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 J 節），非驅動因子推導"
PB = {}; r0 = 60
UB28 = f"CY2028 顆數 ×{TS['um28_B'][0]:.2f}、CY2029 ×{TS['um29_B'][0]:.2f}"   # v0.4.7（Gemini G-A01 第 10 批第三類）：原寫死 ×0.8／0.85
SCN_T = {"A": "情境 A（順利）：顆數基準（係數 1.0）；份額、價格、AI 毛利率改善取高值", "B": "情境 B（平平）：" + UB28 + "；公司特有變數取基準", "C": "情境 C（不如預期）：CY2028–29 顆數 ×0.6；份額、價格、AI 毛利率改善取低值"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **SCN_P[s])
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目"] + YH[1:])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "RMB B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("ai", "  AI 相關營收（AI 算力、資料中心、HPC）", "RMB B", "#,##0.0"),
        ("nai", "  非 AI 營收", "RMB B", "#,##0.0"), ("util", "  需求面 ÷ 產能上限", "%", "0.0%"), ("gm", "毛利率", "%", "0.0%"), ("oim", "營業利益率", "%", "0.0%"),
        ("ni", "歸屬母公司淨利", "RMB B", "#,##0.0"), ("nim", "  淨利率", "%", "0.0%"), ("eps", "EPS", "RMB", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
LONGK = ("rev", "g", "ni", "nim", "eps", "epsg")
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in SUMK:
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS + (FADE if key in LONGK else ()):
            if key in ("g", "epsg", "util") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
            if y in FADE: PL[f"{FC[y]}{sr}"].fill = FADEFILL
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
IN.cell(INROW["fade_mA"], 5, f"=PL!G{SUMR[('A', 'nim')]}")
IN.cell(INROW["fade_mB"], 5, f"=(PL!G{SUMR[('B', 'nim')]}+nim_avg)/2")
for k in ("fade_mA", "fade_mB"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（RMB B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  情境 B：AI 相關差（RMB B）", f"D{PB['B']['ai']}-a26_ai"),
               ("  情境 B：毛利差（RMB B）", f"D{PB['B']['gma']}*D{PB['B']['ai']}+D{PB['B']['gmn']}*D{PB['B']['nai']}-a26_gp"),
               ("  情境 B：產能上限 − 營收（RMB B；FY2026 校準恆等）", f"D{PB['B']['rcap']}-D{PB['B']['rev']}")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13

# ---------------- Units：每 GW PCB 金額與份額（權威） ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 每 GW AI 高速 PCB 金額（加速器卡／運算板、交換器板、中板／背板／其他）、滬電份額與產能（本專案權威，規則第 13 條；與台光電模型的每 GW CCL 金額口徑分開）。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）"
A_ = PB["B"]   # v0.2：Units 頁改用基準情境 B（原情境 A）
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("gw", "部署 GW（情境 B）", "GW", lambda y: f"=PL!{FC[y]}{A_['gw']}", "0.0", "AI IT 資本支出 × 顆數係數 B ÷ 每 GW IT 資本支出"),
        ("vcmp", "每 GW PCB：加速器卡／運算板", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['vcmp']}", "#,##0", "2026 Assumed、之後 × 指數（Analogy）"),
        ("vsw", "每 GW PCB：交換器板", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['vsw']}", "#,##0", "Assumed"),
        ("vmid", "每 GW PCB：中板／背板／其他", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['vmid']}", "#,##0", "Assumed；VR200 中板與 CPX、Kyber 正交背板"),
        ("pgw", "每 GW AI 高速 PCB 金額（合計，不含價格指數）", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['pgw']}", "#,##0", ""),
        ("prk", "每架等值 PCB 金額（以 VR200 每 GW 架數換算）", "US$K/架", lambda y: f"=PL!{FC[y]}{A_['pgw']}*1000/racks_vr", "#,##0.0", "對照 Morgan Stanley VR200 每架 US$116.7K（只含機架內）"),
        ("ccl", "對照：台光電模型每 GW 高速 CCL 金額（CCL 口徑）", "US$M/GW", lambda y: f"=emc_ccl{y % 100}", "#,##0", "唯讀 emc/dist；PCB ÷ CCL 見下一列"),
        ("pcr", "每 GW PCB 金額 ÷ 每 GW CCL 金額", "x", lambda y: f"=PL!{FC[y]}{A_['pgw']}/emc_ccl{y % 100}", "0.00", "PCB 售價含 CCL、銅箔以外的製程價值；兩模型範圍不同（見 Recon）"),
        ("mku", "AI 高速 PCB 市場（含價格指數）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}*PL!{FC[y]}{A_['pp']}", "#,##0.0", "含 ASIC 部署（假設每 GW 金額相同）"),
        ("sh", "滬電有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "FY2026 以錨點 AI 相關營收校準"),
        ("aid", "滬電 AI 相關營收（需求面）", "US$B", lambda y: f"=PL!{FC[y]}{A_['aid']}/fx", "#,##0.00", ""),
        ("ai", "滬電 AI 相關營收（實際＝MIN 需求面、產能）", "US$B", lambda y: f"=PL!{FC[y]}{A_['ai']}/fx", "#,##0.00", ""),
        ("pgwe", "每 GW 滬電 AI 相關營收", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['pgwe']}", "#,##0", ""),
        ("cx", "平均產值產能指數（FY2026＝1）", "x", lambda y: f"=PL!{FC[y]}{A_['cx']}", "0.00", "公司擴產計畫（Assumed）"),
        ("rcap", "產能上限營收（含價格指數）", "RMB B", lambda y: f"=PL!{FC[y]}{A_['rcap']}", "#,##0.0", "FY2026 校準"),
        ("util", "需求面 ÷ 產能上限", "%", lambda y: f"=PL!{FC[y]}{A_['util']}", "0.0%", "大於 100%＝產能受限"),
        ("oth", "其他廠商 AI 高速 PCB（勝宏、深南、生益电子、鹏鼎、臺美廠等）＝ 市場 − 滬電", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}*PL!{FC[y]}{A_['pp']}-PL!{FC[y]}{A_['ai']}/fx", "#,##0.0", "產能受限時，未滿足需求計入其他廠商")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：每 GW PCB 金額的絕對水準只影響 FY2026 校準出的份額（金額高 → 份額低），不影響營收；影響營收的是金額指數（世代升級）與份額相對值。需求面高於產能的年度，營收由產值產能指數決定；需求面低於產能的年度，份額與每 GW 金額是主要變數（各年是否受限見 PL「產能是否受限」列）。本模型以三項合計的每 GW 金額校準份額；滬電以交換器板為主，若交換器板金額成長快於合計，本模型會低估滬電成長（Assumed，未分項校準）。").font = BOLD
UNOTE = ur
UN.column_dimensions["A"].width = 66; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（人民幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考。本版未做先驗，無 Andy 合理 P/E 對照"
V["A2"] = "循環位置：滬電不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照台光電、Arista、台達電；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-10-22 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "0.00"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 A）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('A', 'eps')]}+0.8*PL!E{SUMR[('A', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 A）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（stockanalysis，10-22 收盤口徑）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis；換算到現價日）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "份額、價格、AI 毛利率改善從 FY2027 起分情境"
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
V.cell(R30, 1, "3. 規則值隱含股價（人民幣；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數（參考，不是目標價）").font = BOLD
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
# 十年 P/E：Bloomberg 前瞻 P/E（BEST_PE_RATIO，未來 12 個月，各年 11 月～次年 10 月月底中位數；tools/data/fwd_mult_hist.csv）2016–2025；自算＝stockanalysis 年度 P/E（2021–2025；tools/data/rel_mult_hist.csv）只作核對
PE_CMC = [42.395, 36.659, 18.6465, 25.6005, 24.769, 16.125, 17.2225, 21.359, 24.3755, 22.247]
PE_SELF = [None] * 5 + [29.57, 16.58, 27.91, 29.40, 36.79]
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "Bloomberg 前瞻 P/E（BEST_PE_RATIO，月底中位數）", "vals": PE_CMC, "tag": "Interested-party（資料商、分析師共識；2016–2025 共 10 年）"},
    {"label": "stockanalysis 年度 P/E（落後）", "vals": PE_SELF, "tag": "Interested-party（2021–2025；2016–2020 為付費資料：未找到；口徑為落後 P/E，只作核對，不採用）", "use": False}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年 P/E 依循環位置取分位。採用一個來源：companiesmarketcap 查無滬電頁面（未找到），改用 Bloomberg 前瞻 P/E（各年 11 月～次年 10 月月底中位數；口徑為前瞻、非年底落後，與其他模型不同）；stockanalysis 落後 P/E 只有 2021–2025，只作核對。2016–2019 年滬電以通訊與汽車板為主、獲利低（前瞻 19–42x），2021 年後 16–24x；十年分布含 A 股結構性溢價。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025", (V.cell(RB0 + 5, 1).value, V.cell(RB0 + 14, 1).value)
PE10 = f"$B${RB0 + 5}:$B${RB0 + 14}"
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# 0. 目標價（Andy 2026-10-25 11:28／11:53：DCF 與 Comparable 加權；列標籤依工作單逐字；B／C／D＝A 順利／B 平平／C 不如預期）
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
V.cell(4, 1, "0. 目標價").font = BOLD
V.cell(5, 1, "0.1 DCF（股東權益現金流，FY2027–FY2032 明確期＋FY2032 後永續）").font = BOLD
hdr(V, 6, ["項目", "A（順利）", "B（平平）", "C（不如預期）", "說明"])
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
V.cell(7, 1, "情境 EPS（FY2027–FY2032）"); V["E7"] = "PL 頁各情境；FY2030 起為收斂法"; T["eps_h"] = 7
EPSR = {}
for i, y in enumerate(YRS6):
    tset(8 + i, f"eps{y}", f"  FY{y}", [f"=PL!{FC[y]}{SUMR[(s, 'eps')]}" for s in SC], "0.00"); EPSR[y] = 8 + i
V.cell(14, 1, "股東現金流＝EPS ×（1 − tp_g ÷ tp_roe）"); T["cf_h"] = 14
tset(15, "reinv", "  再投資率（tp_g ÷ tp_roe，上限 0.8）", ["=MIN(tp_g/tp_roe,0.8)", None, None], "0.0%", "ROE 為近三年平均（In 頁 tp_roe）")
CFR = {}
for i, y in enumerate(YRS6):
    tset(16 + i, f"cf{y}", f"  FY{y}", [f"={c}{EPSR[y]}*(1-$B$15)" for c in "BCD"], "0.00"); CFR[y] = 16 + i
def dcf_formula(c, r="tp_r", g="tp_g", reinv="$B$15"):
    """c＝情境欄；r、g 可替換（Sens 用）。基準日 2026 年底，t＝1 對 FY2027。"""
    cf = lambda y: f"Val!{c}{EPSR[y]}*(1-{reinv})"
    pv = "+".join(f"{cf(y)}/(1+{r})^{t}" for t, y in enumerate(YRS6, 1))
    return f"({pv}+{cf(2032)}*(1+{g})/({r}-{g})/(1+{r})^6)"
tset(22, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=SUMPRODUCT({c}16:{c}21,1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}21*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6" for c in "BCD"], "0.00",
     "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底")
tset(23, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}22*(1+tp_r)" for c in "BCD"], "0.00")
tset(24, "dcftp", "DCF 目標價（情境加權）", ["=tp_wA*B23+tp_wB*C23+tp_wC*D23", None, None], "0.00", "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁")
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E；A 股公司只用 A 股同業）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
# v0.2（2026-12-24）：四家同業與本公司的前瞻每股盈餘改用第三季財報後的同花順一致預期；＝0.0219 × FY2026＋0.9781 × FY2027（12 月 23 日起算的未來 12 個月）
FEPS = {"300476.SZ": (7.14, 12.08, "2026-12-24；7 家，其中 3 家為 7–8 月舊報告"), "002916.SZ": (8.95, 13.65, "2026-12-23；18 家"), "688183.SS": (3.31, 5.05, "2026-12-19；8 家"), "002938.SZ": (2.13, 3.39, "2026-12-22；19 家"), "002463.SZ": (3.81, 6.35, "2026-12-17；17–18 家")}
feps_ = lambda t: 0.0219 * FEPS[t][0] + 0.9781 * FEPS[t][1]
PEERS = [("勝宏科技（Victory Giant）", "300476.SZ", 14.84, "2026-10-23"), ("深南电路（Shennan Circuits）", "002916.SZ", 40.68, "2026-09-14"),
         ("生益电子（Shengyi Electronics）", "688183.SS", 29.59, "2026-09-28"), ("鹏鼎控股（Avary）", "002938.SZ", 31.99, "2026-09-18")]
for i, (nm, tk, pe, dt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, "stockanalysis.com forward PE（分析師共識；價格日期如左）"); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
V.cell(32, 1, "並列參考（非 A 股，不進目標價）：金像電 2368.TW 前瞻 P/E 15.2x、TTM Technologies TTMI 8.0x（2026-11-05；原 2026-11-04 口徑 16.92x、9.44x × 11-05 收盤 ÷ 11-04 收盤（Yahoo Finance 日線收盤）；更早為 19.57x（10-22）、10.31x（10-23））；stockanalysis，Interested-party")
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "A 股 PCB 同業：勝宏、深南、生益电子、鹏鼎（沿用勝宏模型的比較組，其中滬電換成勝宏）；景旺电子前瞻 P/E 未找到")
EPSPL = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"   # v0.4：0.1 節改為 FCFF 摘要後，EPS 直接讀 PL 摘要
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s_}*(ntm_w27*{EPSPL(s_, 2027)}+ntm_w28*{EPSPL(s_, 2028)}+ntm_w29*{EPSPL(s_, 2029)})" for s_ in SC), None, None], "0.00",
     '="目標時點 "&TEXT(tgt_date,"yyyy-mm-dd")&"（股價日＋12 個月，自動算）起算的未來 12 個月：FY2027 "&TEXT(ntm_w27,"0.0%")&"、FY2028 "&TEXT(ntm_w28,"0.0%")&"、FY2029 "&TEXT(ntm_w29,"0.0%")')
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", ["=tp_w_dcf*B24+(1-tp_w_dcf)*B35", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "最近 90 天 13 家機構目標均價 144.01（新浪財經 2026-12-08 轉述公司調研公告；其中 10 家買進、3 家增持）")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-10-22 收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝現價 ÷ 前瞻 P/E（In 頁 cons_feps）")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 不如預期～順利）", ['=TEXT(D23,"0.00")&"～"&TEXT(B23,"0.00")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [f"=IF(px/{EPSPL(s_, 2028)}<MIN({PE10}),0,IF(px/{EPSPL(s_, 2028)}>MAX({PE10}),1,PERCENTRANK({PE10},px/{EPSPL(s_, 2028)})))" for s_ in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 6 節 companiesmarketcap）的分位；只作檢查，不進目標價")
V.cell(48, 1, "目標價方法")
V["B48"] = ("DCF（標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026 年底（期中慣例），"
            "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 中國 10 年期國債殖利率)、RONIC＝WACC；EV 加淨現金與投資 ÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md）。"
            "rf＝中國 10 年期國債、ERP 5%＋中國 CRP（Damodaran），β＝自算 CN PCB 產業無槓桿 β（Blume 調整 1.670）以市值 D/E 重新加槓桿。EBIT FY2027–29 取 PL 推導區塊營業利益，FY2030 起由淨利 ÷ nir_f − nop_f 還原；稅率＝1 − nir_f；"
            "折舊、資本支出占營收取近三年實績（FY2025 資本支出 31.98 億、1H26 購建長期資產 36.02 億），FY2029 起收斂到折舊 ×（1＋g）＋0.5pt。"
            "Comparable：勝宏、深南、生益电子、鹏鼎前瞻 P/E 中位數（只用 A 股同業；A 股倍數含結構性溢價）。"
            "情境對應：A＝順利（原始顆數；份額、價格、毛利率改善取高值）、B＝平平（" + UB28 + "；取基準）、C＝不如預期（顆數 ×0.6；取低值）")
for r_ in (24, 35, 39):
    V[f"B{r_}"].fill = KEY
# ---------------- v0.4：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.4.1）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂欄只有淨利）由淨利還原：EBIT＝淨利 ÷ nir_f − nop_f（與 PL 推導區塊「淨利＝（營業利益＋營業外與財務淨額）× nir_f」同一口徑）。"
              "稅率各年同用 1 − nir_f。業外不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出：近三年實績占營收比例，FY2029 起線性收斂到長期穩態；營運資金：近三年平均占營收 × 營收增量。")
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{FC[y]}{PB[s_]['ni']}/nir_f-nop_f"
DPATHS = [dict(name=s_, label=f"情境 {s_}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s_] }）", rev={y: f"PL!{FC[y]}{PB[s_]['rev']}" for y in FY_X}, rev0=f"PL!D{PB[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "1-nir_f" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nir_f − nop_f",
              stub_fcff=f"stub_frac*(PL!$D${PB[s_]['oi']}*nir_f+PL!$D${PB[s_]['rev']}*(fc_da-fc_cx)-fc_wc*(PL!$D${PB[s_]['rev']}-PL!$C${PB[s_]['rev']}))") for s_ in SC]   # 第二輪修正：stub 期（2026-07～12）FCFF＝FY2026 FCFF × stub_frac
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, conv_from=2029, stub=True, title="三情境 FCFF 明細（RMB B；會計年度＝日曆年，評價日 2026-12-31）")
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="(6552.843+1356.234+1033.852+25.977+85.015-(4178+522.26+4725)-15.82)/1000-0", nc_note="2026-09-30 資產負債表（百萬元 ÷ 1,000＝RMB B；資產端依官方 2026 年第三季度報告，借款與少數股權依 stockanalysis 季度資產負債表）：貨幣資金 6,552.8＋一年內到期非流動資產 1,356.2＋三項投資 1,144.8（其他權益工具 1,033.9、長期股權 26.0、其他非流動金融資產 85.0；官方 3Q 報表）−（短期借款 4,178＋一年內到期長期借款 522.26＋長期借款 4,725）− 少數股權 15.82") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
for _rr in range(5, 26):          # 舊 0.1 節（第 5–25 列）整段改寫；0.2、0.3 節位置不動
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert 26 - 5 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], beta_note="自算產業 β 重新加槓桿",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.4.1；FY2027–FY2032 明確期＋永續；明細見 DCF 頁）")
for _k in [k for k in T if k.startswith(("eps", "cf")) or k in ("reinv", "dcfv", "dcf12", "dcfref")]:
    del T[_k]
T.update(dcftp=SDCF["dcf"], dcf12=SDCF["v12"], dcfv=SDCF["dcfv"], tvsh=SDCF["tvsh"])
V[f"B{T['tpw']}"] = f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B{T['comptp']}"
V[f"B{T['band']}"] = f'=TEXT(D{T["dcf12"]},"#,##0")&"～"&TEXT(B{T["dcf12"]},"#,##0")'
V[f"B{T['dcftp']}"].fill = KEY
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 16

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（基準情境 B；有效份額、其他營收毛利率在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、AI 相關營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 AI 相關", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 AI 相關", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
def alias(new, base, suf, years=(27, 28, 29), sep="_"):
    for y in years:
        wb.defined_names[f"{new}_{y}"] = DefinedName(f"{new}_{y}", attr_text=wb.defined_names[f"{base}{sep}{y}{suf}"].attr_text)
for nm, base, suf in (("CXLO", "cmpx", "_lo"), ("CXHI", "cmpx", "_hi"), ("SXLO", "swx", "_lo"), ("SXHI", "swx", "_hi"), ("MDLO", "midx", "_lo"), ("MDHI", "midx", "_hi"),
                      ("RLO", "rel", "_lo"), ("RHI", "rel", "_hi"), ("PPLO", "pp", "_lo"), ("PPHI", "pp", "_hi"), ("CAPLO", "cx", "_lo"), ("CAPHI", "cx", "_hi"),
                      ("GULO", "gmu", "_lo"), ("GUHI", "gmu", "_hi")):
    alias(nm, base, suf)
for nm, suf in (("GNLO", "_lo"), ("GNHI", "_hi")):
    for y in (27, 28, 29):
        wb.defined_names[f"{nm}{y}"] = DefinedName(f"{nm}{y}", attr_text=wb.defined_names[f"g_nai{y}{suf}"].attr_text)
cases = [("每 GW 金額成長 低", "三項指數皆取低值（運算板 2027 1.25、交換器 1.15、中板 1.40）", dict(cmpx="CXLO", swx="SXLO", midx="MDLO")),
         ("每 GW 金額成長 高", "三項指數皆取高值（運算板 2027 1.75、交換器 1.60、中板 2.60）", dict(cmpx="CXHI", swx="SXHI", midx="MDHI")),
         ("中板／背板成長 低", "只動中板／背板／其他指數（2027 1.40、2028 1.80）", dict(midx="MDLO")),
         ("中板／背板成長 高", "只動中板／背板／其他指數（2027 2.60、2028 4.00）", dict(midx="MDHI")),
         ("份額流失（低）", "份額相對值 2027 0.85、2028 0.75、2029 0.70（勝宏、深南、臺美廠擴產分食交換器板）", dict(rel="RLO")),
         ("份額維持（高）", "份額相對值 2027 1.05、2028–29 1.00", dict(rel="RHI")),
         ("價格回落快", "價格指數 2027 0.95、2028 0.90、2029 0.85", dict(pp="PPLO")),
         ("價格延續", "價格指數 2027 1.03、2028 1.02、2029 1.00", dict(pp="PPHI")),
         ("擴產延遲", "產能指數 2027 1.30、2028 1.55、2029 1.80", dict(cx="CAPLO")),
         ("擴產提前", "產能指數 2027 1.60、2028 2.10、2029 2.50", dict(cx="CAPHI")),
         ("AI 毛利率未改善", "額外改善 2027 0、2028 −1pt、2029 −2pt（基準 +1.5、+3、+3）", dict(gmu="GULO")),
         ("AI 毛利率改善 快", "額外改善 2027 +3pt、2028–29 +5pt", dict(gmu="GUHI")),
         ("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出 ×0.8", dict(mf="mf_lo")), ("AI 部署 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("AI 毛利率差距 8pt", "AI 相關毛利率只高 8 個百分點（基準 12）", dict(d="d_ai_lo")), ("AI 毛利率差距 16pt", "高 16 個百分點", dict(d="d_ai_hi")),
         ("非 AI 成長 低", "2027–29 皆 0%（基準 8%、8%、6%）", dict(gn="GNLO")), ("非 AI 成長 高", "2027–28 +15%、2029 +12%", dict(gn="GNHI")),
         ("營業費用彈性 1.0", "基準 0.9", dict(phi="phi_hi"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "ai", 2027, "#,##0.0"), ("E", "gm", 2027, "0.0%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.0"), ("I", "ai", 2028, "#,##0.0"), ("J", "gm", 2028, "0.0%"), ("K", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"G{i}"] = f"=F{i}/F$4-1"; SE[f"L{i}"] = f"=K{i}/K$4-1"
    for c in "GL": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 B）", "PL 區塊 B", PB["B"], "PL!")
base_row = 45; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 B）", scn="B", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "情境 A（全部）", "原始顆數＋份額、價格、AI 毛利率改善高值", PB["A"], "PL!")
put_case(nn + 1, "情境 C（全部）", "CY2028–29 顆數 ×0.6＋份額、價格、AI 毛利率改善低值", PB["C"], "PL!")
SENS_LAST = nn + 1; SENS_NOTE = nn + 3
SE.cell(nn + 3, 1, "讀法：基準為情境 B（顆數係數 B 從 CY2028 起）。產能受限的年度，需求面輸入（每 GW 金額、份額、AI 部署）對營收的影響被產能上限截斷，只有產能與價格會改變營收；價格指數同時改變產能上限營收與 AI 毛利率（成本不變），所以對 EPS 的影響大於對營收。")
TPS0 = nn + 5
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", beta_du="beta_du", usd=True,
                    title="目標價參數敏感度（v0.4.1 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPS_LAST = _tvs[1]
assert _tvs[2] <= 45, _tvs
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、券商估計、研調每架 PCB 金額與台光電模型的每 GW CCL 金額。只作事後對照，不為對上數字而調參數。共識取自同花順（17–18 家，2026-12-17 擷取）；券商多為單一來源"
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
RC.cell(rr_, 1, "A. 共識與券商估計（校準未使用）").font = BOLD; rr_ += 1
rec("FY2026 營收 vs 共識（同花順）", "=cons_rev26", pl("rev", 2026), "同花順 18 家（2026-12-17）", "前三季實績 232.25 億；共識隱含 4Q26 約 76.5 億（低於 3Q 的 95.4 億），本模型 4Q 季增 8%", fmt="#,##0.0")
rec("FY2026 EPS vs 共識（同花順）", "=cons_eps26", pl("eps", 2026), "同花順 18 家", "前三季 EPS 2.92 元（實績）")
rec("FY2026 EPS vs 華安證券（11-12）", "=jpm_eps26", pl("eps", 2026), "華安證券 2026-11-12", "")
rec("FY2027 營收 vs 共識（同花順）", "=cons_rev27", pl("rev", 2027), "同花順 17 家", "", fmt="#,##0.0")
rec("FY2027 營收 vs 華安證券", "=jpm_rev27", pl("rev", 2027), "華安證券 2026-11-12", "", fmt="#,##0.0")
rec("FY2027 EPS vs 共識（同花順）", "=cons_eps27", pl("eps", 2027), "同花順 17 家", "區間 5.48–7.45")
rec("FY2027 EPS vs 華安證券", "=jpm_eps27", pl("eps", 2027), "華安證券 2026-11-12", "")
rec("FY2027 EPS vs 東吳證券（10-27）", "=gs_eps27", pl("eps", 2027), "東吳證券 2026-10-27（同花順研報列表）", "")
rec("FY2028 營收 vs 共識（同花順）", "=cons_rev28", pl("rev", 2028), "同花順 17 家", "", fmt="#,##0.0")
rec("FY2028 EPS vs 共識（同花順）", "=cons_eps28", pl("eps", 2028), "同花順 17 家", "區間 7.89–10.40")
rec("FY2028 EPS vs 華安證券", "=jpm_eps28", pl("eps", 2028), "華安證券 2026-11-12", "")
RC.cell(rr_, 1, "B. 每 GW PCB 金額 vs 台光電每 GW CCL 金額（口徑分開；機制檢查）").font = BOLD; rr_ += 1
for y in (2026, 2027, 2028):
    rec(f"CY{y} 每 GW PCB 金額（本模型）vs 每 GW CCL 金額（台光電模型）", f"=emc_ccl{y % 100}", pl("pgw", y), "emc/dist Units 頁（唯讀）",
        "差距＝PCB ÷ CCL − 1。PCB 售價含 CCL 與銅箔、鑽孔、電鍍、HDI 增層等製程；本模型範圍含光模組板與電源板，台光電範圍含非 AI 高速材料，比例只作量級檢查" if y == 2026 else "—", fmt="#,##0")
rec("CY2026 每 GW PCB ÷ 每 GW CCL（本模型 ÷ 台光電模型）vs Morgan Stanley 每架 PCB ÷ 每架 CCL（GB300）", "=ms_rk_gb/ms_ccl_gb", lambda s: f"=PL!D{PB[s]['pgw']}/emc_ccl26",
    "Morgan Stanley 每架 PCB 35.1K（國金證券轉引）÷ 每架 CCL 6.695K（Deep News 轉述）", "兩模型的比例遠低於每架口徑：台光電每 GW CCL 金額範圍較寬（含非 AI 高速材料）或本模型每 GW PCB 偏低；水準只影響校準份額，不影響營收成長", fmt="0.00")
rec("CY2027 每 GW 金額指數（÷ CY2026）：PCB（本模型）vs CCL（台光電模型）", "=emc_ccl27/emc_ccl26", lambda s: f"=PL!E{PB[s]['pgw']}/PL!D{PB[s]['pgw']}", "emc/dist", "兩者世代升級幅度的對照", fmt="0.00")
rec("CY2027 每 GW 滬電 AI 營收 vs 每 GW 台光電 AI 營收（US$M）", "=emc_pg27", pl("pgwe", 2027), "emc/dist", "下游 PCB 廠每 GW 營收 ÷ 上游 CCL 廠每 GW 營收", fmt="#,##0")
rec("CY2027 每 GW 金額指數（÷ CY2026）vs Morgan Stanley 每架 PCB 換算", "=(ms_rk_vr*racks_vr)/(ms_rk_gb*racks_gb*(1-vr26)+ms_rk_vr*racks_vr*vr26)",
    lambda s: f"=PL!E{PB[s]['pgw']}/PL!D{PB[s]['pgw']}", "Morgan Stanley 每架 GB300 35.1K、VR200 116.7K 美元（國金證券轉引）× 每 GW 架數", "對照值以 2026 年 Rubin 占比混合", fmt="0.00")
rec("CY2026 每 GW PCB 金額 vs Morgan Stanley 每架金額 × 每 GW 架數（US$M）", "=(ms_rk_gb*racks_gb*(1-vr26)+ms_rk_vr*racks_vr*vr26)/1000", pl("pgw", 2026),
    "同上", "Morgan Stanley 只含 NVL72 機架內 PCB；本模型另含 scale-out 交換器、光模組、ASIC 伺服器", fmt="#,##0")
RC.cell(rr_, 1, "C. 產能與校準").font = BOLD; rr_ += 1
rec("FY2027 需求面 ÷ 產能上限", None, pl("util", 2027), "—", "大於 100%＝產能受限", fmt="0.0%")
rec("FY2028 需求面 ÷ 產能上限", None, pl("util", 2028), "—", "", fmt="0.0%")
rec("其他營收毛利率（Derived）", None, lambda s: f"=PL!D{PB[s]['gmn']}", "FY2026 錨點", "AI 相關毛利率＝此值＋d_ai", fmt="0.0%")
rec("FY2027 毛利率 vs FY2026（百分點）", "=a26_gp/a26_rev", pl("gm", 2027), "錨點", "3Q26 單季 46.4%", fmt="0.0%", pt=True)
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E15", "—", "3Q26 季報已公布；4Q26 為假設（Q 頁）", fmt="0.00")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RECON_LAST = rr_ - 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝滬電股份定期報告與投資者關係活動紀錄，多經媒體與券商轉述；券商與研調皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("二手：同花順 2026-08-25（1H26 營收 136.89 億、歸母 29.23 億；分產品：交換器與路由 71.39 億、AI 伺服器與 HPC 18.28 億、一般伺服器 20.46 億、汽車 14.38 億；購建長期資產 36.02 億）", H1R),
        ("二手：財聯社（3Q26 營收 95.36 億、歸母 26.99 億；前三季 232.25 億、56.22 億）", Q3N),
        ("資料商：stockanalysis 季度損益表（1Q–3Q26 營收、毛利、營業利益、稅前、歸母、EPS）", SAQ),
        ("公司：2026-11 投資者調研紀錄（經同花順 2026-11-12；1.6T 交換器批量、224Gbps 小批量、產能維持高位、訂單充沛）", IR11),
        ("券商：中郵證券 2026-04-23 年報點評（FY2025 分產品營收）", FY25),
        ("券商：華金證券 2026-03-29 年報點評（FY2025 交換器與路由 81.69 億、PCB 毛利率 36.91%）", FY25B),
        ("二手：市值風雲 2026-03-31（經新浪；企業通訊毛利率接近 40%）", SINA25),
        ("二手：同花順 2026-10-16（公告投資：昆山青淞 43 億、黃石 36 億、2026 年 1–4 月 176 億）", CAPN),
        ("二手：同花順 2026-07-06（泰國基地營收、產能利用率）", THAI),
        ("券商：華安證券 2026-11-12（FY2026–28 營收與 EPS 預估）", HA),
        ("研調：國金證券 2026-05（Morgan Stanley 每架 PCB 金額 GB300 3.51 萬、VR200 11.67 萬美元）", GJ),
        ("共識：同花順 F10 盈利預測（17–18 家，2026-12-17 擷取；研報列表含東吳、華泰）", THS),
        ("資料商：stockanalysis（10-22 收盤、前瞻 P/E、共識目標價、股數；年度財報、資產負債表、現金流量表、年度 P/E 2021–2025）", SA),
        ("資料商：Bloomberg 前瞻 P/E 十年（002463 CH Equity BEST_PE_RATIO；tools/data/fwd_mult_hist.csv）", "repo:tools/data/fwd_mult_hist.csv"),
        ("匯率：人民幣中間價（Siliconomics 單一來源）", FXS),
        ("市場層：markets/network、markets/chip_bridge、tsmc 成品；emc 成品（台光電每 GW CCL，Recon 用）（本 repo，唯讀）", ""),
        ("無法取得：companiesmarketcap 滬電 P/E 頁（查無頁面）；wallstreetcn（連線失敗）；stockanalysis 2016–2020 年度資料（付費）", "未找到"),
        ("待補（人工）：分產品毛利率原文；產能（萬平方米）與產值的公司原文；各新廠量產時程；AI 交換器板與一般交換器板的拆分；2016 年營收與淨利", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("滬電股份（002463.SZ）收支與估值模型 v0.1（AI 半導體 Project：載板與 PCB 次產業；AI 交換器與伺服器高多層 PCB）　2026-12-18", True),
 ("版本：v0.1（初版）。架構沿用勝宏科技模型（victory_giant/ v0.4.7：每 GW AI 高速 PCB 金額讀 Siliconomics、份額與產值產能在本模型），公司數字與假設全部換成滬電；與台光電模型的每 GW CCL 金額口徑分開，Recon 頁對照。", False),
 ("模型命題：滬電的 AI 營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）× 每 GW AI 高速 PCB 金額 × 滬電份額 × 價格指數，但受產值產能（FY2026 營收 × 擴產指數）限制（全產全銷）。AI 相關＝交換器與路由＋AI 伺服器與 HPC（FY2025 占 59%）；非 AI（一般伺服器、汽車、無線及其他）另以成長率推估。", False),
 ("核心問題：滬電已公告約 255 億元擴產，2027–29 年產能能擴大多少；勝宏、深南、臺美廠擴產後，交換器板份額與價格守不守得住；以及硬體供應鏈放慢（延後情境）時現價隱含什麼。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029 由驅動因子推導，FY2030–FY2032 為收斂法。金額：十億人民幣；每 GW 金額以美元計、以匯率換算。口徑：歸屬母公司淨利（中國企業會計準則）。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("需求面：markets/network 的 AI IT 資本支出 × 情境顆數係數 ÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 每 GW PCB 金額（讀 Siliconomics）× 匯率 × 有效份額（FY2026 以錨點 AI 營收校準）× 份額相對值 × 價格指數（Assumed）。", False),
 ("產能面：FY2026 營收（公司稱產能維持高位）× 產值產能指數（2027 1.45、2028 1.80、2029 2.15；Assumed，依已公告投資換算）× 價格指數。AI 相關營收＝MIN（需求面、產能上限 − 非 AI）。", False),
 ("毛利率：AI 相關比其他營收高 d_ai 12pt（Assumed），其他毛利率為 FY2026 殘差（Derived）；價格指數變動全部落在 AI 毛利；另加新廠爬坡完成的額外改善（Assumed）。營業費用：彈性 phi 0.9（前三季實績換算）。淨利 ÷ 稅前 0.88（前三季實績）。", False),
 ("校準：FY2026 ＝ 前三季實績＋4Q 假設（季增 8%、毛利率 45%、營業費用率 9.5%）。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（FCFF＋WACC，三情境權重 0.3／0.5／0.2）＋0.5 × Comparable 目標價（A 股同業勝宏、深南、生益电子、鹏鼎前瞻 P/E 中位數 × 12 個月後前瞻 EPS，再經相對倍數調整）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值只作參考。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字取自定期報告與媒體、券商轉述；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) 每 GW PCB 金額讀 Siliconomics，以三項合計校準份額；滬電以交換器板為主，交換器板成長若快於合計會低估；(2) AI 相關以「交換器與路由」全額計入，其中企業與電信交換器未拆分（未找到），FY2025 AI 占比 59% 偏高；(3) 產值產能指數為 Assumed，新廠量產時程未揭露；(4) 未建逐年資本支出與折舊，DCF 用近三年占營收比例；(5) 十年 P/E 用 Bloomberg 前瞻口徑（非年底落後），只作參考。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00／14:17）----------------
# 新列一律放在 Val、README 工作表既有內容之後，不位移既有列；既有數值不變
VER_PREV, VER_NOW = 'v0.1', 'v0.1.1'
OBS = ["（由展示層重點 1 公式取代）", "（由展示層重點 2 公式取代）", "（由展示層重點 3 公式取代）"]
UPW_ROW = next(r_ for r_ in range(1, V.max_row + 1) if V.cell(r_, 1).value == "上檔空間：加權目標價")
GRADE_ROW = V.max_row + 1; REC_ROW = GRADE_ROW + 1
_u = f"B{UPW_ROW}"
V.cell(GRADE_ROW, 1, "上檔空間級距")
V[f"B{GRADE_ROW}"] = f'=IF({_u}>0.5,"大於 50%",IF({_u}>0.25,"25%–50%",IF({_u}>=0,"0%–25%",IF({_u}>=-0.25,"0%～−25%",IF({_u}>=-0.5,"−25%～−50%","小於 −50%")))))'
V[f"B{GRADE_ROW}"].number_format = "@"
V[f"E{GRADE_ROW}"] = f"以「上檔空間：加權目標價」（第 {UPW_ROW} 列）分六級（Andy 2026-10-25 14:00）"
V.cell(REC_ROW, 1, "投資建議")
V[f"B{REC_ROW}"] = f'=IF({_u}>0.5,"強力買進",IF({_u}>0.25,"買進",IF({_u}>=-0.25,"中立",IF({_u}>=-0.5,"放空","強力放空"))))'
V[f"B{REC_ROW}"].number_format = "@"
V[f"E{REC_ROW}"] = "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（剛好 +25% 為中立、+50% 為買進、−25% 為中立、−50% 為放空）"
_t = RD["A1"].value
assert VER_PREV in _t and VER_NOW not in _t, _t
RD["A1"] = _t.replace(VER_PREV, VER_NOW, 1)
for r_ in range(2, RD.max_row + 1):
    _v = RD.cell(r_, 1).value
    if isinstance(_v, str) and _v.startswith("版本："):
        RD.cell(r_, 1, "版本：" + VER_NOW + "（2026-10-25：補上檔空間級距、投資建議、重點觀察，數值不變）。前版：" + _v[3:])
        break
rn = RD.max_row + 1
RD.cell(rn, 1, VER_NOW + "：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁最後新增「上檔空間級距」「投資建議」兩列（第 " + str(GRADE_ROW) + "、" + str(REC_ROW) + " 列，依「上檔空間：加權目標價」的固定規則）；重點觀察見下方三列。")
RD.cell(rn + 1, 1, f'="投資建議："&Val!B{REC_ROW}&"（依上檔空間固定規則）"')
for k_, o_ in enumerate(OBS, 1):
    RD.cell(rn + 1 + k_, 1, f"重點觀察 {k_}：" + o_)


# ---------------- 分部原則第 3 條（2026-10-28）：核對列與宣告（追加於工作表最後，不位移既有列，數值不變） ----------------
import os as _os2, sys as _sys2
_sys2.path.insert(0, _os2.path.join(_os2.path.dirname(_os2.path.dirname(_os2.path.abspath(__file__))), "tools", "segment_check"))
from addrow import add_check
add_check(Q, seg_rows=[17, 18], total_row=4, cols="B", rnd=6, note="分部原則第 3 條（2026-10-28 追加）；分部宣告見 segments.json")
RD.cell(RD.max_row + 1, 1, "v0.1.2（2026-10-28）：分部原則重建（數值不變）。Q 頁最後追加核對列「檢查：分部合計 − 合併營收」；官方分部與子列宣告見 segments.json。")
if isinstance(RD.cell(1, 1).value, str): RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.1.1", "v0.1.2")

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "wus")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
RD.cell(RD.max_row + 2, 1, "v0.2（2026-10-31）：滾入 3Q26 實績（2026-10-29 季報：營收 68.31 億、毛利率 34.17%、歸母淨利 5.27 億、扣非 12.76 億、EPS 0.49）；3Q26 營收季增改為實績 11.8%（原假設 20%），營業外＝稅前 − 營業利益（含公允價值變動損失 6.90 億，不外推）。FY2026 EPS 6.92 → 5.60、FY2027 EPS 12.81 → 12.44；加權目標價 303.24 → 290.78，投資建議維持強力買進。")
RD.cell(RD.max_row + 1, 1, "v0.3（2026-11-02）：股價改 2026-10-30 收盤 139.04（Andy 2026-11-01：上檔空間用最新收盤）；共識前瞻 EPS 固定以 10-23 股價與當日前瞻 P/E 推得（避免隨現價變動）。其他輸入不變。")
apply_in_layout.apply(wb, "v0.3", "2026-11-02")  # v0.1.3：In 頁版面（個股模型原則第 8 節；數值不變）
# ---------------- v0.13（2026-11-04）：Sens「Wattonomics 錨定」案例（三層校準原則；決策 S37）。In 頁最後三列、Sens 頁最下方小表與案例區塊；既有格不動 ----------------
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
WTA_MF = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
def wta_in_rows():
    r = IN.max_row + 2
    IN.cell(r, 1, f"Z. Wattonomics 錨定係數（敏感度用；Siliconomics {SIL.VERSION}）").font = BOLD; r += 1
    def _inp(key, item, unit, lo, base, hi, tag, s1, s2):
        nonlocal r
        for j, v in enumerate((key, item, unit, lo, base, hi, tag, s1, s2), 1):
            if v is not None: IN.cell(r, j, v)
        IN.cell(r, 5).number_format = "0.000"
        wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
        r += 1
    SIL.wta_rows(_inp)
def wta_sens():
    t0 = SE.max_row + 3; b0 = t0 + 11
    RW = engine(SE, b0, "案例區塊：Wattonomics 錨定（情境 B；FY2027 起 mf＝wta_27／wta_28／wta_29）", scn="B", mf=WTA_MF)
    SE.cell(t0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    for c in range(1, 12 + 1): SE.cell(t0 + 1, c, SE.cell(3, c).value).font = BOLD
    put_case(t0 + 2, "基準（情境 B；同第 4 列）", "PL 區塊 B", PB["B"], "PL!")
    put_case(t0 + 3, "顆數情境 B（本案例的底）", UB28 + "（Siliconomics 基準係數）", PB["B"], "PL!")
    put_case(t0 + 4, "Wattonomics 錨定", "情境 B；FY2027 起 AI IT 資本支出 × wta_27／wta_28／wta_29（mf 年別 dict）", RW, "")
    SE.cell(t0 + 5, 1, "差異%：Wattonomics 錨定 ÷ 基準 − 1"); SE.cell(t0 + 6, 1, "差異%：Wattonomics 錨定 ÷ 情境 B − 1")
    for c in "CDEFHIJK":
        for rr, rb in ((t0 + 5, t0 + 2), (t0 + 6, t0 + 3)):
            SE[f"{c}{rr}"] = f"=IFERROR({c}{t0 + 4}/{c}{rb}-1,\"\")"; SE[f"{c}{rr}"].number_format = "0.0%"
    SE.cell(t0 + 7, 1, WTA_NOTE)
    SE.cell(t0 + 8, 1, "FY2030–FY2032 收斂欄沿用本模型延伸表收斂法（由 FY2029 收斂），不另乘係數；產能受限年度，量的下修先被產能上限吸收。")
    SE.cell(t0 + 9, 1, "目標價：Sens 頁目標價參數表只動 DCF 參數（WACC、β、ERP、g、RONIC、資本支出、營運資金、權重），不逐案例重算 DCF，本案例不列目標價。")
    return RW
wta_in_rows(); WTA_R = wta_sens()   # v0.13：放在 In 版面套用之後，確保在 In 頁最後
FD.yellow(IN)   # v0.4：DCF 判斷參數黃底
# ---------------- v0.4（2026-11-05）：DCF 改為標準版（FCFF＋WACC）＋展示層（個股 HTML 版面規格 v1.0；docs/plan/個股HTML版面規格.md）----------------
RD.cell(RD.max_row + 1, 1, "v0.4（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md v1.0）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf＝中國 10 年期國債 1.61%、β＝自算產業 β（CN PCB 同業中位數，Blume 調整）1.670 以市值 D/E 重新加槓桿、ERP 5%＋中國 CRP 0.91%），"
        "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)＝1.61%、RONIC＝WACC；新增 DCF 頁（三情境 FCFF 明細與檢查列），Val 0.1 節（第 5–25 列）改為 WACC 與 DCF 摘要，Sens 目標價參數改為標準案例；刪除 tp_r、tp_roe。"
        "舊→新（v0.3 → v0.4）：DCF 目標價 193.69 → 153.95、加權目標價 290.78 → 270.91、上檔空間 +109.1% → +94.8%，投資建議維持強力買進；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。同版另加展示層與命題回覆（HTML 新版面 v1.0）。")
RD.cell(RD.max_row + 1, 1, "v0.4.1（2026-11-05）：第二輪修正（工作單 Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2）。(1) Stub 期：資產負債表沿用 2026-06-30（3Q26 季報已公告，當時資產負債表未取得），淨現金以 stub 期（2026-07～12，FY2026 FCFF × 0.504）滾到 2026-12-31，期間無已宣告股利（FY2025 股利 1.99 元已於 04-15 發放）。(2) β 敏感度改 β_u ± 0.3 各自重新加槓桿。(3) Sens 新增美元口徑折現。本模型 PL 沒有逐年資本支出／折舊列，維持近三年占營收比例。"
        "舊→新（v0.4 → v0.4.1）：DCF 目標價 153.95 → 155.73、加權目標價 270.91 → 271.80、上檔空間 +94.8% → +95.5%，投資建議維持強力買進。")
def _row(ws, prefix, start=1, end=None):
    for r_ in range(start, (end or ws.max_row) + 1):
        if str(ws.cell(r_, 1).value or "").strip().startswith(prefix.strip()):
            return r_
    raise KeyError((ws.title, prefix))
_vt = _row(V, "目標價（DCF 與 Comparable 加權）"); _vd = _row(V, "DCF 目標價（情境加權）"); _vc = _row(V, "Comparable 目標價（相對倍數調整後）")
_vc0 = _row(V, "Comparable 目標價（市場主流同業法）"); _vup = _row(V, "上檔空間：加權目標價"); _vup0 = _row(V, "上檔空間：Comparable 目標價")
_vp = _row(V, "現價（"); _vcons = _row(V, "市場共識目標價"); _vpe27 = _row(V, "現價 ÷ FY2027 EPS"); _vpe28 = _row(V, "現價 ÷ FY2028 EPS")
_vrm = _row(V, "相對倍數調整係數"); _vmed = _row(V, "同業前瞻 P/E 中位數"); _vrec = _row(V, "投資建議"); _v12e = _row(V, "12 個月後的前瞻 EPS"); _vge = _row(V, "與市場共識目標價的差距：EPS")
_P = lambda c_, s_, k: f"PL!{c_}{SUMR[(s_, k)]}"
_se = lambda lab: _row(SE, lab, 4, 40)
_s_dly, _s_shl, _s_ppl, _s_gw, _s_c = _se("擴產延遲"), _se("份額流失"), _se("價格回落快"), _se("每 GW 金額成長 低"), _se("情境 C（全部）")
_T = lambda ref, f: f'TEXT({ref},"{f}")'
_hi = lambda ref: f'IF({ref}<0,"低 ","高 ")&TEXT(ABS({ref}),"0.0%")'
_sg = lambda ref: f'IF({ref}<0,"少 ","多 ")&TEXT(ABS({ref}),"0.0%")'
_SP = '"+0.0%;-0.0%"'
RD["A1"] = RD["A1"].value + "；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；README 新增展示層與命題回覆兩段、HTML 改用個股 HTML 版面規格 v1.0；v0.4.1（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2（淨現金以 stub 期滾到評價日；β 敏感度 β_u ± 0.3；Sens 新增美元口徑折現）"
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.4 新增，原 A3、A4 與重點觀察各列保留給下游）").font = BOLD; r += 1
for t_ in (
    "命題：滬電的 AI 營收由部署 GW、每 GW AI 高速 PCB 金額、滬電份額與價格決定，但受產值產能限制（全產全銷）；已公告擴產能讓產能擴大多少、同業擴產後交換器板份額與價格守不守得住，以及現價隱含了什麼，分成三個問題。",
    "命題 1：擴產能帶來多少成長——2027–2029 年產能擴大時，滬電的營收與 EPS 能成長多少。",
    "命題 2：份額與價格的風險——同業追趕使份額或價格回落時，FY2028 EPS 會少多少。",
    "命題 3：現價合不合理——以標準版 DCF（自由現金流折現）與 A 股同業倍數估出的每股價值，和現價相比是高還是低。",
    f'="重點 1：加權目標價"&IF(Val!B{_vup}>=0,"高於","低於")&"現價，投資建議"&Val!B{_vrec}&"。DCF 與同業倍數法各半的加權目標價約 "&{_T(f"Val!B{_vt}", "0.00")}&" 元，比現價 "&{_T(f"Val!B{_vp}", "0.00")}&" 元"&{_hi(f"Val!B{_vup}")}&"；只看市場主流同業法（A 股同業前瞻本益比中位數 × 12 個月後的前瞻 EPS）約 "&{_T(f"Val!B{_vc0}", "0.00")}&" 元（"&{_hi(f"Val!B{_vup0}")}&"），進加權的是乘上滬電長期相對同業倍數比 "&{_T(f"Val!B{_vrm}", "0.00")}&" 後的約 "&{_T(f"Val!B{_vc}", "0.00")}&" 元；標準版 DCF 約 "&{_T(f"Val!B{_vd}", "0.00")}&" 元。市場分析師平均目標價約 "&{_T(f"Val!B{_vcons}", "0.00")}&" 元。"',
    f'="重點 2：加權目標價相對現價的差距中，Comparable 那一半貢獻 "&TEXT((1-tp_w_dcf)*(Val!B{_vc}-px)/px,{_SP})&"、DCF 那一半貢獻 "&TEXT(tp_w_dcf*(Val!B{_vd}-px)/px,{_SP})&"。同為「目前前瞻 12 個月」口徑，滬電前瞻本益比約 "&{_T(f"Val!B{_row(V, '前瞻 P/E（stockanalysis')}", "0.0")}&" 倍，A 股同業中位數為 "&{_T(f"Val!B{_vmed}", "0.0")}&" 倍（A 股倍數含結構性溢價）；本模型 12 個月後前瞻 EPS（情境加權）約 "&{_T(f"Val!B{_v12e}", "0.00")}&" 元，比共識前瞻 EPS "&{_hi(f"Val!B{_vge}")}&"（時間窗不同）。"',
    f'="重點 3：產能與價格是最大變數。基準情境 B 的需求面 ÷ 產能上限 FY2027 為 "&{_T(_P("E", "B", "util"), "0%")}&IF({_P("E", "B", "util")}>1,"（產能受限）。","（產能未受限）。")&"敏感度測試（以情境 B 為基準、一次改一個輸入）中，擴產延遲（"&Sens!B{_s_dly}&"）時 FY2027 EPS "&{_sg(f"Sens!G{_s_dly}")}&"；份額流失（"&Sens!B{_s_shl}&"）時 FY2028 EPS "&{_sg(f"Sens!L{_s_shl}")}&"（基準情境的 FY2028 需求只比產能高 "&TEXT({_P("F", "B", "util")}-1,"0%")&"，份額降幅超過這個緩衝時 EPS 會下降）；價格回落快時 FY2028 EPS "&{_sg(f"Sens!L{_s_ppl}")}&"。份額、價格與產能指數皆為假設；這些是測試案例，不是門檻。"',
    f'="重點 4：DCF 為標準版（無槓桿自由現金流以 WACC 折現）；淨現金用 2026-09-30 資產負債表並以 stub 期（→ 12-31）滾到評價日（本模型沒有逐年資本支出排程，折舊、資本支出維持近三年占營收比例），DCF 目標價為 "&{_T(f"Val!B{_vd}", "0.00")}&" 元、加權目標價為 "&{_T(f"Val!B{_vt}", "0.00")}&" 元，投資建議為"&Val!B{_vrec}&"。WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝中國 10 年期國債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 中國國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為 自算 CN PCB 產業 β（Blume 調整） 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"（＝中國 10 年期國債殖利率，低於 3% 上限）。終值現值占企業價值：情境 A "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"、B "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、C "&TEXT(Val!D{SDCF["tvsh"]},"0%")&IF(MAX(Val!B{SDCF["tvsh"]}:Val!D{SDCF["tvsh"]})>0.8,"（情境 "&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"超過 80%：該情境 DCF 價值主要來自明確期以後）","（三情境皆未超過 80%）")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍（情境 B）。DCF 參數中 β 與 ERP 對加權目標價的影響最大（以情境加權目標價為基準：β_u ∓ 0.3 時 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"；ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"）。美元口徑折現（Sens 案例：rf 改用美國 10 年期 "&TEXT(rf_us,"0.00%")&"，ke＝"&TEXT(rf_us,"0.00%")&"＋β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&"＋CRP "&TEXT(crp,"0.00%")&"）＝"&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，g＝MIN(3%, "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.0%")&"，其他不變）時加權目標價 "&TEXT(Sens!C{_tvs[0] + 9},"#,##0")&" 元（相對基準 "&TEXT(Sens!D{_tvs[0] + 9},"+0.0%;-0.0%")&"）；基準維持人民幣利率＋固定匯率。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上方三個命題）").font = BOLD; r += 1
for t_ in (
    f'="擴產能帶來多少成長？答：情境 A 的營收由 FY2026 約 "&{_T(_P("D", "A", "rev") + "*10", "#,##0")}&" 億元增至 FY2028 約 "&{_T(_P("F", "A", "rev") + "*10", "#,##0")}&" 億元（情境 B 約 "&{_T(_P("F", "B", "rev") + "*10", "#,##0")}&" 億、情境 C 約 "&{_T(_P("F", "C", "rev") + "*10", "#,##0")}&" 億）；EPS 由 FY2026 的 "&{_T(_P("D", "A", "eps"), "0.00")}&" 元到 FY2027 的 "&{_T(_P("E", "A", "eps"), "0.00")}&" 元、FY2028 的 "&{_T(_P("F", "A", "eps"), "0.00")}&" 元（情境 B "&{_T(_P("F", "B", "eps"), "0.00")}&"、情境 C "&{_T(_P("F", "C", "eps"), "0.00")}&"）。三情境從 FY2027 起不同（份額、價格與毛利率改善取高、基準、低值；顆數係數從 CY2028 起），"&IF({_P("E", "B", "util")}>1,"基準情境需求面大於產能，營收由產能指數（假設）決定。","基準情境需求面小於產能，營收由需求面決定。")',
    f'="份額與價格的風險？答：份額流失（"&Sens!B{_s_shl}&"）時 FY2028 EPS 比基準情境 B "&{_sg(f"Sens!L{_s_shl}")}&"、每 GW 金額成長取低值時 "&{_sg(f"Sens!L{_s_gw}")}&"、價格回落快時 "&{_sg(f"Sens!L{_s_ppl}")}&"（價格變動全部落在毛利）；情境 C（顆數最少，份額、價格、毛利率同取低值）的 FY2028 EPS "&{_T(_P("F", "C", "eps"), "0.00")}&" 元，比基準 "&{_sg(f"Sens!L{_s_c}")}&"。基準情境的 FY2028 需求只比產能高 "&TEXT({_P("F", "B", "util")}-1,"0%")&"。份額相對值與價格指數為假設。"',
    f'="現價合不合理？答："&IF(Val!B{_vup}>0.25,"依本模型偏低估",IF(Val!B{_vup}<-0.25,"依本模型偏高估","依本模型大致合理"))&"。現價 "&{_T(f"Val!B{_vp}", "0.00")}&" 元約為情境 A FY2027 EPS 的 "&{_T(f"Val!B{_vpe27}", "0.0")}&" 倍、FY2028 EPS 的 "&{_T(f"Val!B{_vpe28}", "0.0")}&" 倍；加權目標價約 "&{_T(f"Val!B{_vt}", "0.00")}&" 元（"&TEXT(Val!B{_vup},{_SP})&"），投資建議"&Val!B{_vrec}&"。標準版 DCF 約 "&{_T(f"Val!B{_vd}", "0.00")}&" 元、同業倍數法（市場主流約 "&{_T(f"Val!B{_vc0}", "0.00")}&" 元、相對倍數調整後約 "&{_T(f"Val!B{_vc}", "0.00")}&" 元）"&IF(AND(Val!B{_vd}>px,Val!B{_vc}>px),"都高於現價",IF(AND(Val!B{_vd}<px,Val!B{_vc}<px),"都低於現價","一高一低"))&"；A 股同業倍數含結構性溢價，且本模型 FY2028 起的份額與價格（假設）若回落，兩種估值都會下修。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "HTML 輔助數字（展示層用；只引用 Val 頁）").font = BOLD; r += 1
RD.cell(r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(r, 2, f"=Val!B{_vc}/Val!B{_vp}-1").number_format = "0.0%"
# ---------------- v0.4.2（2026-11-06）：第三輪修正（合併前；r3_post.py，項目編號對照第三輪修正清單）----------------
import r3_post  # noqa: E402
R3 = dict(PX={"300476.SZ": 135.24, "002463.SZ": 85.95, "002916.SZ": 225.6, "688183.SS": 68.59, "002938.SZ": 52.5},
          OLD={("300476.SZ", "2026-10-23"): 183.48, ("002916.SZ", "2026-09-14"): 389.13, ("688183.SS", "2026-09-28"): 105.96, ("002938.SZ", "2026-09-18"): 89.88},
          px="002463.SZ", px_src="stockanalysis", fpe=("fpe", 106.96, "2026-10-22"),
          stub="含 stub 期的會計年度 FY2026 FCFF（PL FY2026 欄：EBIT × 淨利率係數＋營收 ×（折舊比例 − 資本支出比例）− 營運資金增加）× stub_frac")
r3_post.apply(wb, R3)
RD.cell(RD.max_row + 1, 1, 'v0.4.2（2026-11-06）：第三輪修正（合併前）。(1) 資產負債表改 2026-09-30（2026 年第三季度報告，2026-10-29 公告；中財網三季報資產負債表）：現金與交易性金融資產 188.1 億、借款 127.8 億、其他權益工具投資 33.4 億；stub 期改為 2026-10～12。(2) 期間股利 dps_tgt 0.39 → 1.99 元（依 2026-04 實發 FY2025 股利，第 10 項）。(3) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（現價 139.04 → 135.24；同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤；本公司前瞻 P/E 同法換算，共識前瞻 EPS 不變；並列參考的金像電、TTM 一併換算）。(4) HTML 情境驅動表依 In 頁「情境驅動對照」節標題取列並自檢；情境名稱、收斂法列名、上檔空間級距、stub 說明、g 上限列名、README 舊重點觀察改公式；工具字樣改「未取得」。')
RD["A1"] = RD["A1"].value + '；v0.4.2（2026-11-06）第三輪修正：資產負債表改 2026-09-30、期間股利校正、現價與同業報價統一為 2026-11-04 收盤、HTML 情境驅動表修正'
# ---------------- v0.4.3（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（px1105_post.py；工作單 px1105）----------------
import px1105_post  # noqa: E402
P5 = dict(ver="v0.0.3", px="002463.SZ", fpe='fpe',
          PX4={"300476.SZ": 135.24, "002463.SZ": 85.95, "002916.SZ": 225.6, "688183.SS": 68.59, "002938.SZ": 52.5},
          PX5={"300476.SZ": 135, "002463.SZ": 81, "002916.SZ": 216, "688183.SS": 67.25, "002938.SZ": 50.63})
px1105_post.apply(wb, P5)
# v0.4.4（2026-11-15）：三層協調 C4（規則 v1.4.2；tools/coord/）兩讀數目標價（Coord 頁；快照 victory_giant/coord_alt.json）＋個股 HTML 版面規格 v1.3＋C0（實績）（victory_giant/v13_post.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v13_post as P13  # noqa: E402
    print(P13.apply(wb, SIL, _CR))
# v0.4.5（2026-11-16）：現價與同業報價改 2026-11-13 收盤（px1113_post.py；工作單 px1113；只換價格，公式與架構不改）
import px1113_post  # noqa: E402
px1113_post.apply(wb, dict(ver="v0.0.5", prev="v0.0.4", px="002463.SZ", fpe="fpe", d0="2026-11-05", refs=[("2368.TW", 15.24), ("TTMI", 8.0)]))
# v0.4.6（2026-11-21）：現價與同業報價改 2026-11-20 收盤（px1120_post.py；工作單 px1120；只換價格，公式與架構不改）
import px1120_post  # noqa: E402
px1120_post.apply(wb, dict(ver="v0.0.6", prev="v0.0.5", px="002463.SZ", fpe="fpe", d0="2026-11-13", refs=[("2368.TW", 18.1), ("TTMI", 9.5)]))
# v0.4.7（2026-12-07，Gemini G-A01 第 10 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
import wus_final as _WF; print(_WF.apply(wb))
print(_vn.apply(wb, prev="v0.1.0", ver="v0.1.1", built="2026-12-20", note="依官方 2026 年第三季度報告更正（Gemini G-A01R2 第 11 批 A02-wus-01～03）：(1) 現金加一年內到期的非流動資產 1.356 十億元（定期存款本息；組成依 Gemini 讀半年報附註）；(2) 非營業投資補其他非流動金融資產 0.085 十億元；(3) 股數改官方股本＋9-30 行權未交收 2.02 百萬股，評價股數再加未行權期權（庫藏股法）", short="現金、投資、稀釋股數依三季報更正（Gemini 第 11 批）"))   # 初版：README 版本沿革改為滬電實際紀錄（沿用勝宏架構的建置中間步驟不列為版本）
for _r in range(2, wb["README"].max_row + 1):   # 版本字樣跟上目前版本（Gemini 12-19 稽核後的獨立核對指出 A2 停在 v0.1.0）
    _v = wb["README"].cell(_r, 1).value
    if isinstance(_v, str) and _v.startswith("版本：v0.1.0（初版）"):
        wb["README"].cell(_r, 1).value = _v.replace("版本：v0.1.0（初版）", "版本：v0.2（初版 v0.1.0 為 2026-12-18；本版修正見版本沿革）", 1)
for _r in range(28, 28 + len(PEERS)):   # v0.2：同業前瞻 P/E＝11 月 20 日收盤（換價錨點）÷ 財報後共識每股盈餘；最新收盤由下方掛鉤換算
    _t = V.cell(_r, 2).value
    if not os.environ.get("COORD_RUN"): assert V.cell(_r, 4).value == "2026-11-20", V.cell(_r, 4).value
    V.cell(_r, 3).value = round(px1120_post.close(_t, "2026-11-20") / feps_(_t), 4)
    V.cell(_r, 5).value = (f"收盤 ÷ 前瞻每股盈餘 {feps_(_t):.3f} 元（同花順一致預期 FY2026 {FEPS[_t][0]}、FY2027 {FEPS[_t][1]}，依天數加權；{FEPS[_t][2]}；"
                           f"https://basic.10jqka.com.cn/{_t[:6]}/worth.html）；前一版用 9–10 月的 stockanalysis 前瞻 P/E 隨股價換算")
_ri = {IN.cell(x, 1).value: x for x in range(1, IN.max_row + 1) if IN.cell(x, 1).value}
IN.cell(_ri["fpe"], 5).value = round(80.32 / feps_("002463.SZ"), 4)
IN.cell(_ri["fpe"], 8).value = f"收盤 ÷ 前瞻每股盈餘 {feps_('002463.SZ'):.3f} 元（同花順一致預期 FY2026 3.81、FY2027 6.35；2026-12-17；https://basic.10jqka.com.cn/002463/worth.html）"
IN.cell(_ri["fpe"], 9).value = "與四家同業同一來源、同一算法；前一版用 10 月 22 日 stockanalysis 前瞻 P/E 20.66 隨股價換算"
print(_vn.apply(wb, prev="v0.1.1", ver="v0.2", built="2026-12-24", note=VNOTE, short="三情境分開、毛利率與費用假設改用公司實績、同業前瞻盈餘更新到第三季財報後"))
import sys as _s, os as _o0; _s.path.insert(0, _o0.path.join(_o0.path.dirname(_o0.path.dirname(_o0.path.abspath(__file__))), "tools")); import ntm_weights as _nw; _nw.add(wb)   # 同業法年度權重隨股價日自動算（2026-12-31）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "wus")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("VG_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE,
               "UNOTE": UNOTE, "T": T, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0, "block_end": block_end},
              open(os.environ["VG_ROWMAP"], "w"), ensure_ascii=False, indent=1)
