# 勝宏科技（300476.SZ／02476.HK）收支與估值模型 v0.1.1（AI 半導體 Project：載板與 PCB 次產業；AI 加速卡與伺服器高層數 PCB、HDI）
# 用法：python3 victory_giant/build_victory_giant.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億人民幣（RMB B）；每 GW PCB 金額以美元輸入、以匯率 fx 換算；EPS：人民幣。
# 口徑：歸屬母公司淨利（中國企業會計準則）。樣板：emc/（台光電：每 GW 高速 CCL 金額 × 份額，產能上限）。
# 勝宏在 CCL 的下游（PCB）：每 GW PCB 金額在本模型 Units 頁另立（與台光電的每 GW CCL 金額口徑分開），Recon 頁兩者對照。
# FY2030–FY2032 為收斂法（上游只到 2029）；目標價＝DCF 與 Comparable 加權（Val 第 0 節）。
import sys, os, glob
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
    if r[0].value == "AI IT 資本支出（加速器 × 每顆 IT capex）":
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
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝勝宏科技定期報告（深交所、巨潮）與業績交流會（經媒體轉述）；公司的訂單、產品組合與產能說法為 Interested-party；券商估計皆為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
H1R = "https://disc.static.szse.cn/disc/disk03/finalpage/2026-08-28/296a3692-b153-48c1-9201-2bbb41886183.PDF"
WS1H = "https://wallstreetcn.com/articles/3780462"
IFH = "https://finance.ifeng.com/c/8wJ1y4oRRjn"
Q1A = "https://www.itiger.com/news/1110866401"
CALL = "https://news.10jqka.com.cn/20260828/c679385007.shtml"
FY25 = "https://stock.stockstar.com/RB2026031400003895.shtml"
WS25 = "https://wallstreetcn.com/articles/3767370"
JM = "https://m.jiemian.com/article/14114673.html"
JPM = "https://finance.sina.com.cn/stock/hkstock/marketalerts/2026-06-11/doc-iniazihq5543947.shtml"
GS = "https://news.qq.com/rain/a/20260903A09PBG00"
GJ = "https://pdf.dfcfw.com/pdf/H3_AP202605241822839616_1.pdf"
THS = "https://basic.10jqka.com.cn/300476/worth.html"
SA = "https://stockanalysis.com/quote/she/300476/"
CAP = "https://caifuhao.eastmoney.com/news/20260105193303948073610"
RUM = "https://finance.sina.com.cn/wm/2026-07-21/doc-iniiqvau9153021.shtml"
WK = "https://waikanstore.com/victory-giant-300476-company-research-2026-10/"
FXS = "https://cj.sina.com.cn/articles/view/1663612603/6328b6bb0200248kg"

sec("A. AI 部署規模（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；本模型以此除以每 GW IT 資本支出得到部署 GW（與台光電、台達電模型相同）" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合每 GW IT 資本支出與每 GW PCB 金額用）", "%", *SIL.vals("vr26"), "Interested-party", "TrendForce 2026 組合 Rubin 22%（經 markets/memory；與台光電、台達電模型相同）", "VR200 自 2026 Q3 起出貨（國金證券 2026-05，Interested-party）")
inp("racks_gb", "每 GW 機架數（GB300）", "架", None, BR["racks"][0], None, "Derived", BR["racks"][2], "Recon 用：每架 PCB 金額換算")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("fx", "匯率（人民幣 ÷ 美元）", "RMB/US$", *SIL.vals("fx_rmb"), "Verified", "中國經濟網 2026-10-16：中間價 6.7220（網址見 Sources 頁）", "10-09 中間價 6.7330（中國經濟網）；10-23 中間價：未找到")

sec("B. 每 GW AI 高速 PCB 金額與勝宏份額（本專案權威：每 GW PCB 金額、勝宏份額，規則第 13 條；與台光電的每 GW CCL 金額口徑分開）")
TOPDOWN = ("由上而下（Assumed）：三項合計 2026 年約 US$450M／GW；量級檢查：Morgan Stanley 每架 PCB GB300 US$35.1K、VR200 US$116.7K（國金證券 2026-05 轉引，Interested-party）"
           "× 每 GW 架數＝237／473 百萬美元（只含 NVL72 機架內，不含 scale-out 交換器、光模組、ASIC 伺服器）；Prismark AI／HPC PCB 2024 年 US$6B（摩根大通 2026-06-11 轉引）")
inp("cmp_26", *SIL.row9("pcb_cmp_26")[1:])
inp("sw_26", *SIL.row9("pcb_sw_26")[1:])
inp("mid_26", *SIL.row9("pcb_mid_26")[1:])
IDX = (("cmpx", "加速器卡／運算板", ((1.25, 1.50, 1.75), (1.35, 1.65, 2.00), (1.40, 1.80, 2.20)), "Analogy",
        "Morgan Stanley 每架 PCB（國金證券轉引）：VR200 ÷ GB300＝3.3 倍；× 每 GW 架數（4,052 ÷ 6,764）＝每 GW 2.0 倍；2026 年已含 22% Rubin → 2027 ÷ 2026 約 1.64 倍（含交換匣，本列取 1.50）",
        "Bernstein：AI 伺服器 PCB 含量較前一代約倍增（國金證券轉引，Interested-party）"),
       ("swx", "交換器板", ((1.15, 1.35, 1.60), (1.25, 1.50, 1.85), (1.30, 1.65, 2.10)), "Assumed",
        "交換匣 24 層 → 32 層、1.6T 2027 年放量（國金證券、公司）", "網通模型：交換器市場 ÷ AI IT 資本支出 2026–27 持平；本列的上升來自層數與材料等級"),
       ("midx", "中板／背板／其他", ((1.40, 2.00, 2.60), (1.80, 3.00, 4.00), (2.00, 3.50, 5.00)), "Assumed",
        "VR200 中板與 CPX（2026 Q3 起）、Kyber 78 層正交背板（2027 起）；國金證券：Kyber 每架 PCB「十萬美元級」以上", "台光電模型 UBB／中板指數 2027 1.80、2028 2.30、2029 2.60（CCL 口徑）"))
for key, lab, vals, tag, s1, s2 in IDX:
    for y in (27, 28, 29):
        inp(f"{key}_{y}", *SIL.row9(f"pcb_{key}_{y}")[1:])
for y, v in ((27, (0.70, 0.90, 1.00)), (28, (0.60, 0.80, 1.00)), (29, (0.55, 0.75, 0.95)), ):
    inp(f"rel_{y}", f"勝宏份額 20{y} ÷ 2026（相對值）", "x", *v, "Assumed",
        "摩根大通：勝宏 AI／HPC PCB 份額 2024 年 1.7% → 1H25 13.8%（第一）、高階 HDI 44.6%（Prismark，Interested-party）；市場傳聞 Rubin 份額 55% → 30%（2026-07，公司否認，未證實）" if y == 27 else "同上",
        "對手：沪电股份、深南电路、生益电子、鹏鼎控股、景旺电子、臺灣與美國廠（TTM 等）擴產；勝宏 1H26 營收 +28.8%，低於沪电 +61%、深南 +46%（外刊庫 2026-10）" if y == 27 else "—")
for y, v in ((27, (0.95, 1.00, 1.03)), (28, (0.90, 0.97, 1.02)), (29, (0.85, 0.94, 1.00))):
    inp(f"pp_{y}", f"PCB 價格指數 20{y}（2026＝1；同規格降價或漲價，不含世代升級）", "x", *v, "Assumed",
        "市場傳聞 NVIDIA 要求 PCB 廠統一降價 10%（2026-06，NVIDIA 否認；新浪 2026-07-21）" if y == 27 else "同上",
        "公司：新一代 PCB 單價提升數倍（世代升級，已在每 GW 金額指數內）；高多層與高階 HDI 排單到 2027（公司 2026-08-28）" if y == 27 else "新產能到位後價格回落（Assumed）")

sec("C. 產能（全產全銷：營收上限＝FY2026 營收 × 產值產能指數 × 價格指數）")
CAPS = "公司：2030 年千億（1,000 億元）產值目標；在產＋在建＋規劃產能約等於該目標（界面 2026-03）；2026 年固定資產投資不超過 180 億元（公司 2026-08-28）"
CAPD = "東方財富財富號（2026-01-05，產能整理，Interested-party）：惠州廠房 10、11 各約 100 萬㎡、產值各逾 150 億（2026 年底投產）、廠房 12 約 120 億（2027）、越南一期 30–35 億（2026 年中）、泰國 A2 36 億（2026）、泰國二期 45 萬㎡（2027）"
for y, v in ((27, (1.45, 1.70, 1.90)), (28, (1.95, 2.40, 2.80)), (29, (2.40, 3.00, 3.40))):
    inp(f"cx_{y}", f"平均產值產能 20{y} ÷ FY2026 營收（產能指數；以 FY2026 產品價格計）", "x", *v, "Assumed",
        CAPS if y == 27 else ("同上；2029 年 × FY2026 營收約 840 億，向 2030 年千億收斂" if y == 29 else "同上"),
        CAPD if y == 27 else ("新廠爬坡：4Q25、1Q26 低於預期主因新產能爬坡慢、原料上漲（財信證券，經界面 2026-03）；低值反映延遲" if y == 28 else "—"))

sec("D. 營收結構錨點（公司揭露比例 × 營收）")
inp("ai_25", "2025 年 AI 相關營收（AI 算力、資料中心、HPC）÷ 營收", "%", 0.40, 0.45, 0.50, "Interested-party", "摩根大通 2026-06-11：AI／HPC 占營收 2024 年 6.6% → 2025 年 43.2%（招股書口徑）", "公司：2025 前三季 AI 相關超過 40%、全年更高（界面 2026-03）；業績交流會：去年 AI 產品約占一半（同花順 2026-08-28）")
inp("g_nai26", "2026 年非 AI 營收年增（公司：非 AI 金額大致持平）", "%", -0.05, 0.0, 0.05, "Interested-party", CALL + "：預期非 AI 營收絕對額大致持平，成長來自 AI", "FY2026 AI 相關營收＝錨點營收 − 非 AI（Derived）")
for y, v in ((27, (-0.05, 0.0, 0.05)), (28, (-0.05, 0.0, 0.05)), (29, (-0.05, 0.0, 0.05))):
    inp(f"g_nai{y}", f"非 AI 營收年增 20{y}（汽車、手機、PC、消費、工控）", "%", *v, "Assumed",
        "公司：非 AI 金額持平（2026-08-28）" if y == 27 else "同上", "產能優先給 AI；新產能另含長沙、益陽單雙面板（界面 2026-03）" if y == 27 else "—")

sec("E. 毛利率")
inp("d_ai", "AI 相關（高多層、高階 HDI）毛利率高於其他營收的幅度", "pt", 0.10, 0.15, 0.20, "Assumed", "部門別毛利率未揭露：未找到；摩根大通：HDI 毛利率 2025 年 43.5%、多層板 24.4%（Interested-party）", "公司：HDI 毛利率 2024 年 22.5% → 2025 前三季 45%（界面 2026-03）")
for y, v in ((27, (-0.01, 0.01, 0.03)), (28, (-0.01, 0.02, 0.04)), (29, (-0.01, 0.03, 0.05))):
    inp(f"gmu_{y}", f"AI 相關毛利率額外改善 20{y}（新廠爬坡完成、新世代產品組合；不含價格）", "pt", *v, "Assumed",
        "公司：2Q26 毛利率承壓來自上半年人員增加逾 30%、新廠設備折舊（2026-08-28）；毛利率 2Q25 38.8% → 4Q25 33.5% → 2Q26 約 32.0%" if y == 27 else "同上",
        "摩根大通：毛利率 2026 38.3%、2027 41.3%、2028 42.5%（Interested-party，只作 Recon）" if y == 27 else "—")

sec("F. FY2026 錨點（1H26 與 3Q26 實績＋4Q26 假設；3Q26 季報 2026-10-29 公布）")
inp("q1_rev", "1Q26 營收（實績）", "RMB B", None, 5.519, None, "Verified", Q1A + "：55.19 億元、年增 27.99%", "1Q26 歸母淨利 12.88 億元（同）；1H26 營收 116.29 億（公司半年報）→ 2Q26 61.10 億")
inp("q3g", "3Q26 營收季增（實績）", "%", None, "=6.831/(11.629-q1_rev)-1", None, "Verified", "公司 2026 年第三季度報告（2026-10-29，深交所；界面新聞、中證網、IT之家轉載）：3Q26 營收 68.31 億元（季增 11.81%）、毛利率 34.17%、歸母淨利 5.27 億（含公允價值變動損失 6.90 億、非經常性損益 −7.49 億）、扣非 12.76 億、基本 EPS 0.49", "v0.2 前為假設 20%（區間 10–35%）")
inp("q4g", "4Q26 營收季增", "%", 0.10, 0.25, 0.40, "Assumed", "惠州廠房 10、11 2026 年底投產；越南一期、泰國 A2 爬坡（東方財富財富號 2026-01）", "摩根大通：4Q26 淨利年增 217%（Interested-party）")
inp("q_gm", "4Q26 毛利率", "%", 0.30, 0.33, 0.36, "Assumed", "1H26 33.2%（營業成本 77.66 億、營收 116.29 億；公司半年報）；1Q26 34.5%、2Q26 約 32.0%（Derived）", "新產品上量與新廠爬坡相抵（公司 2026-08-28）")
inp("q_opx", "4Q26 營業費用（銷售＋管理＋研發）÷ 營收", "%", 0.073, 0.080, 0.087, "Derived", "公司 2026 年第三季度報告（公告編號 2026-082；巨潮 1225644765，http://static.cninfo.com.cn/finalpage/2026-10-30/1225644765.PDF）p.11：前三季三費 13.52 億 ÷ 營收 184.61 億＝7.3%（低值）、第三季 5.96 億 ÷ 68.31 億＝8.7%（高值）；取兩者中點", "v0.5 前為 6.5%（上半年實績）：第四季營收假設季增 25%，費用卻會比第三季少，與公司最新一季矛盾；1H26 6.5%")
inp("q_nop", "4Q26 營業外與財務淨額（每季；財務費用、公允價值變動、稅金及附加等）", "RMB B", -0.12, -0.06, 0.06, "Assumed", "1H26 淨額 +1.86 億（稅前 − 毛利 + 營業費用；含公允價值變動 +5.95 億、財務費用 −2.97 億）", "H 股募資約 200 億港元、交易性金融資產 153 億元（鳳凰網 2026-08）；公允價值變動不外推")
inp("q_nir", "歸屬母公司淨利 ÷ 稅前（3Q26 還原稅前、4Q26 推估）", "%", 0.84, None, 0.88, "Derived", "1H26：歸母 28.57 億 ÷（歸母 28.57＋所得稅 4.37）＝0.867（公司半年報；少數股東損益未載明，視為 0）", "高新技術企業稅率 15%（Assumed）")
inp("sh_1h", "1H26 加權股數（十億股）", "十億股", None, "=2.8568/3.14", None, "Derived", "1H26 歸母淨利 28.57 億 ÷ 基本 EPS 3.14（公司半年報）", "H 股 2026-04-21 上市，1.10 億股（含超額配售）")
inp("sh_h2", "下半年股數（2026-09-30 股本；十億股）", "十億股", None, 0.982784813, None, "Verified", "勝宏科技 2026 年第三季度報告（公告編號 2026-082，2026-10-29；巨潮 1225644765） p.8「變更注冊資本」與 p.10 資產負債表：H 股上市後股份總數 982,784,813 股（2026-09 完成工商變更）", "v0.4.7 前＝A 股 2025 年度分派基數 8.7234 億＋H 股 1.10 億＝0.98234（Gemini G-A01 第 10 批 A01-victory_giant-02）；庫存股 543 萬元（股數季報未列，未扣）；前三季基本＝稀釋 EPS 3.63")

sec("G. 營業費用、業外、稅與股數（FY2027 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.40, 0.60, 1.00, "Assumed", "1H26 營業費用（不含財務費用）年增 7%（7.56 ÷ 7.02 億）、營收 +28.8%（公司半年報）", "上半年人員增加逾 30%（公司）；新廠開出期間費用可能較快")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.01, "Assumed", "無", "Sens 用 ±1 個百分點")
inp("nop_f", "營業外與財務淨額（每年）", "RMB B", -0.5, -0.2, 0.2, "Assumed", "借款：短期 32.4 億、長期 59.9 億元（1H26，鳳凰網）；交易性金融資產 153 億", "公允價值變動、匯兌不外推")
inp("nir_f", "歸屬母公司淨利 ÷ 稅前（FY2027 起）", "%", 0.84, 0.867, 0.88, "Derived", "同 q_nir（1H26 0.867）", "—")
inp("sh_g", "股數年變動", "%", 0.0, 0.0, 0.01, "Assumed", "限制性股票不超過 486.24 萬股（財聯社 2026-06）", "—")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("H. 共識、券商、研調與上游 CCL（只作 Recon 對帳，不作校準）")
for y, rv, ep in ((26, 28.614, 7.14), (27, 45.967, 12.08), (28, 67.753, 18.22)):
    inp(f"cons_rev{y}", f"共識 FY20{y} 營收（同花順 7 家平均）", "RMB B", None, rv, None, "Interested-party", THS + "（2026-12-24 頁面；其中 3 家為 7–8 月舊報告）", "—")
    inp(f"cons_eps{y}", f"共識 FY20{y} EPS（同花順 7 家平均）", "RMB", None, ep, None, "Interested-party", THS, {26: "區間 5.62–9.04", 27: "區間 8.24–16.18", 28: "區間 10.79–22.88"}[y])
for y, rv, ep in ((26, 35.5, 9.20), (27, 60.0, 17.55), (28, 84.2, 26.06)):
    inp(f"jpm_rev{y}", f"摩根大通 FY20{y} 營收（2026-06-11）", "RMB B", None, rv, None, "Interested-party", JPM, "—")
    inp(f"jpm_eps{y}", f"摩根大通 FY20{y} EPS（2026-06-11）", "RMB", None, ep, None, "Interested-party", JPM, "目標價 600 港元＝24 倍 2026–27 平均 P/E" if y == 26 else "—")
inp("gs_eps27", "高盛隱含 FY2027 EPS（目標價 550 ÷ 26.3 倍 2027 P/E）", "RMB", None, "=550/26.3", None, "Derived", GS + "（2026-09-03，Interested-party）", "—")
inp("jpm_sh", "摩根大通：勝宏 AI／HPC PCB 份額 1H25（Prismark）", "%", None, 0.138, None, "Interested-party", JPM, "2024 年 1.7%；高階 HDI 44.6%")
inp("ms_ccl_gb", "Morgan Stanley：每架 CCL 金額 GB300（台光電模型所引）", "US$K", None, 6.695, None, "Interested-party", "https://www.itiger.com/news/1142209073（Deep News 2026-09-23 轉述；與台光電模型 In 頁相同）", "VR200 18.75K；用於對照每架 PCB ÷ 每架 CCL")
inp("ms_rk_gb", "Morgan Stanley：每架 PCB 金額 GB300 NVL72", "US$K", None, 35.1, None, "Interested-party", GJ + "（國金證券轉引 Morgan Stanley 供應鏈調查）", "整櫃 BOM 3.995 百萬美元")
inp("ms_rk_vr", "Morgan Stanley：每架 PCB 金額 VR200 NVL72", "US$K", None, 116.7, None, "Interested-party", GJ, "+233%；整櫃 BOM 7.803 百萬美元")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"emc_ccl{y}", f"台光電模型：每 GW 高速 CCL 金額 20{y}（合計）", "US$M/GW", None, EMC["ccl"][0][j], None, "Derived", EMC["ccl"][1], "唯讀台光電成品（CCL 口徑；與本模型每 GW PCB 金額分開，只在 Recon 對照）" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28)):
    inp(f"emc_pg{y}", f"台光電模型：每 GW 台光電 AI 相關營收 20{y}", "US$M/GW", None, EMC["emcpg"][0][j], None, "Derived", EMC["emcpg"][1], "唯讀台光電成品")

sec("I. 價格與估值")
inp("px", "股價（2026-10-30 收盤，深交所 A 股）", "RMB", None, 139.04, None, "Interested-party", "futunn、stockanalysis（markets/invest_map/data/prices.csv）：139.04", "v0.2 為 10-23 收盤 183.48；3Q26 季報後 10-29、10-30 兩日各跌約 11%、12%")
inp("pe_ttm", "近 12 月 P/E（stockanalysis，10-23）", "x", None, 35.87, None, "Interested-party", SA, "近 12 月 EPS 5.11")
inp("fpe", "前瞻 P/E（stockanalysis，10-23）", "x", None, 14.84, None, "Interested-party", SA, "—")
inp("cons_feps", "共識前瞻 12 月 EPS（10-23 股價 183.48 ÷ 當日前瞻 P/E）", "RMB", None, "=183.48/fpe", None, "Derived", "stockanalysis 前瞻 P/E 14.84（2026-10-23）", "共識前瞻 EPS 的直接數字：未找到")
inp("cons_tp", "市場共識目標價（賣方平均）", "RMB", None, 388.30, None, "Interested-party", SA + "：8 位分析師平均 388.30（2026-10-23 擷取）", "stockanalysis 9 月 27 日：7 位平均 416.68；高盛 550（09-03）、摩根大通 600 港元（06-11）")
REV10 = [1.818, 2.442, 3.304, 3.885, None, 7.432, 7.885, 7.931, 10.731, 19.292]
NI10 = [0.232, 0.282, 0.380, 0.463, None, 0.670, 0.791, 0.671, 1.154, 4.312]
inp("nim_avg", "十年平均淨利率（2016–2025，歸屬母公司淨利 ÷ 營收；2020 年缺，9 年）", "%", None,
    "=AVERAGE(" + ",".join(f"{n}/{v}" for n, v in zip(NI10, REV10) if v) + ")", None, "Derived",
    "2016 民生證券 2017-10-27、2017 東吴證券 2018-10-28、2018 民生 2020-02-28、2019 民生 2020-08-19；2021–2025 stockanalysis 年報數字",
    "2020 年營收與淨利：未找到（付費）；單一來源")

sec("J. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期收斂基準（情境 B 的 FY2032 營收年增；FY2030 起資本支出率穩態更新用；v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（情境 B FY2029 與十年平均的中點）", "%", None, 0, None, "Derived", "PL 頁情境 B FY2029、In 頁 nim_avg", "—")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝十年平均淨利率）", "%", None, "=nim_avg", None, "Derived", "In 頁 nim_avg", "—")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

# ---------------- v0.4（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0） ----------------
SA_BS = "stockanalysis 資產負債表（百萬人民幣；https://stockanalysis.com/quote/she/300476/financials/balance-sheet/；2026-11-05 讀取）"
SA_CF = "stockanalysis 現金流量表（年度，百萬人民幣；https://stockanalysis.com/quote/she/300476/financials/cash-flow-statement/；2026-11-05 讀取）"
SA_IS = "stockanalysis 損益表（年度，百萬人民幣；https://stockanalysis.com/quote/she/300476/financials/；2026-11-05 讀取）"
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定，取代 Damodaran 表）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", amt="RMB B", shu="十億股", ccy="RMB",
        rf=(0.0161, "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（https://tradingeconomics.com/china/government-bond-yield；2026-11-05 讀取）", "Investing.com 中國 10 年期國債 2026-10-23 1.615%（https://www.investing.com/rates-bonds/china-10-year-bond-yield-historical-data）", "無風險利率（中國 10 年期國債殖利率，2026-11-05）"),
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取；同 nvidia/ v0.3.2）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」rf＝美國 10 年期＋CRP、g＝MIN(3%, 5%)"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：CN PCB 同業 5 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 上證綜指 000001.SS 迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.4.1 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0091, "Interested-party", "Damodaran Country Risk Premium 表（2026 年 1 月更新）：China（Moody's A1）CRP 0.91%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋CRP，不設股權成本下限；Damodaran 2026-07 更新檔未取得，沿用 2026-01 表"),
        kd=("=rf+0.005", "Assumed", "中國 10 年期國債＋信用利差 0.5%（Assumed；銀行借款為主，利息費用未取得）", "負債占資本很小，對 WACC 影響很小"),
        tax_w=("=1-nir_f", "Derived", "＝1 − In 頁 nir_f（歸屬母公司淨利 ÷ 稅前，與 PL 推導區塊同一口徑）", "https://stockanalysis.com/quote/she/300476/financials：FY2025 歸母淨利 4,312 ÷ 營業利益 5,148；高新技術企業稅率 15%。NOPAT 各年同用本值"),
        debt=("=(458737.6+113641.4+705283.53)/100000", "Verified", "中財網 資產負債表（2026 三季報，萬元；https://quote.cfi.cn/zcfzb_x/19548/300476.html；2026-11-06 讀取；資料源為 2026-10-29 公告之 2026 年第三季度報告）：2026-09-30 短期借款 458,737.60＋一年內到期的非流動負債 113,641.40＋長期借款 705,283.53", "2026-06-30：323,919.30＋104,751.58＋599,185.91（同表）；v0.4.1 為 6 月底 stockanalysis 口徑 10.247 十億"),
        lease=(0.0916159, "Verified", "中財網 資產負債表（2026 三季報，萬元；https://quote.cfi.cn/zcfzb_x/19548/300476.html；2026-11-06 讀取；資料源為 2026-10-29 公告之 2026 年第三季度報告）：2026-09-30 租賃負債（非流動）9,161.59；流動部分含在一年內到期的非流動負債", "2026-06-30：9,205.63"),
        cash=("=(1007416.51+853372.37)/100000", "Verified", "勝宏科技 2026 年第三季度報告（公告編號 2026-082，2026-10-29；巨潮 1225644765） p.13 現金流量表期末現金及現金等價物 10,074.17＋p.8 交易性金融資產 8,533.72（理財產品）百萬元", "規格 3a 排除受限資金：貨幣資金 10,276.48 − 現金等價物 10,074.17＝202.31 百萬元不計（v0.4.7 起）；2026-06-30：607,225.46＋1,533,929.45 萬元（中財網）"),
        inv=("=334313.97/100000", "Verified", "中財網 資產負債表（2026 三季報，萬元；https://quote.cfi.cn/zcfzb_x/19548/300476.html；2026-11-06 讀取；資料源為 2026-10-29 公告之 2026 年第三季度報告）：2026-09-30 其他權益工具投資 334,313.97", "Sens：不計"),
        mi=(0.0, "Verified", "中財網 資產負債表（2026 三季報，萬元；https://quote.cfi.cn/zcfzb_x/19548/300476.html；2026-11-06 讀取；資料源為 2026-10-29 公告之 2026 年第三季度報告）：少數股東權益無數值", "—"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src="中財網 資產負債表（2026 三季報，萬元；https://quote.cfi.cn/zcfzb_x/19548/300476.html；2026-11-06 讀取；資料源為 2026-10-29 公告之 2026 年第三季度報告）。v0.4.2 起改用 2026-09-30（v0.4.1 沿用 2026-06-30 半年報）",
                  div=(0.983, "Interested-party", "2026 年前三季度利潤分配方案（2026-11-24 公告；騰訊新聞 2026-11-29 https://news.qq.com/rain/a/20261129A07L5T00、鳳凰網 https://finance.ifeng.com/c/8yRmV4bBR0R 轉述）：每 10 股派 10 元、合計 9.83 億元", "v0.5 前為 0（標 Verified，漏列）。股權登記日與發放日未查到；若發放晚於 2026-12-31，屬評價日後 12 個月內的股利，對目標價影響相同方向。公司另有首次買回股份（2026-11 媒體標題），金額未取得，未計")),
        dps=("=1.99494*0.87233987/sh_v", "Derived", "最近一次已發放的年度現金股利（規格 3a）：FY2025 每股 1.99494 元（stockanalysis 股利頁，2026-04-15 發放）× 2025 年度分派基數 872,339,870 股（公司半年報）＝17.40 億元 ÷ 評價用股數", "≈ 每股 1.77 元；季報前三季「分配股利、利潤或償付利息」1,909.9 百萬元（含利息約 179.5）與此相符；v0.4.7 前直接用每股 1.99494（分母為分派基數，未含 H 股）"),
        sh=("=sh_h2", "Derived", "＝In 頁 sh_h2（A 股 8.7234 億＋H 股 1.10 億股）", "stockanalysis 2026-06-30 總股數 982.57M"),
        fc_da=(0.045, "=AVERAGE(0.63794/7.931,0.75453/10.731,0.92237/19.292)", 0.08, "Derived", SA_CF + "：折舊攤銷 637.94／754.53／922.37 ÷ 營收 7,931／10,731／19,292（FY2023–25）＝8.0%／7.0%／4.8%，平均 6.6%", "本模型 PL 沒有逐年資本支出／折舊列，DCF 維持占營收比例（tools/fcff_dcf.py v2 未給 da／cx）"),
        fc_cx=(0.25, "=AVERAGE(0.83382/10.731,6.617/19.292,(cx_9m+cx_q4)/a26_rev)", 0.45, "Derived", SA_CF + "：資本支出 833.82／6,617 ÷ 營收（FY2024、FY2025）＝7.8%／34.3%；FY2026＝前三季實績＋第四季推估（cx_9m＋cx_q4）÷ 錨點營收約 58%；三年平均約 33%", "v0.5 起只作對照（敏感度案例「改用三年平均占營收比例」用），不進目標價：FY2027–29 資本支出改由 PL 頁「擴產支出」段依產能路徑推得；v0.5 前取 FY2023–25 平均 16.7% 且進 DCF"),
        fc_cx_ss=("=fc_da_ss*(1+g_tv)+0.005", "Assumed", "長期穩態（FY2032）：折舊 ×（1＋g）＋0.5pt（維持性投資略多於折舊）", "FY2029 起由近期比例線性收斂"),
        fc_wc=(-0.05, "=AVERAGE((3.618+1.377+0.19764-3.605-0.26625-0.00522-0.31066)/7.931,(4.237+2.045+0.25606-4.963-0.32141-0.0038-0.20789)/10.731,(6.483+3.162+0.80424-10.526-0.36621-0.01142-0.26862)/19.292)", 0.15, "Derived", SA_BS + "：近三年（FY2023–25 年底）營運資金 ÷ 營收平均；營運資金＝應收＋存貨＋其他流動資產 − 應付 − 應計費用 − 流動合約負債 − 其他流動負債＝12.7%／9.7%／−3.7%", "Sens 低 −5%、高 15%（Assumed；FY2023 只計應收＋存貨 − 應付為 17.5%）"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β：自算 CN PCB 同業中位數，Blume 調整（0.67β＋0.33）", "x", None, 1.67, None, "Derived",
    BETA_SRC + "：CN PCB 同業 5 家（300476 002463 002916 002938 688183），對 上證綜指 000001.SS 迴歸、Hamada 去槓桿、現金修正後中位數 2.00；Blume 調整 0.67 × 2.00＋0.33＝1.670",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。v0.4.1 起 Sens 低／高＝β_u ∓ beta_du（取代中位數 × 0.8 再 Blume／Blume 前中位數）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "—")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")

sec("M3. 擴產支出與產能的對應（v0.5；資本支出由產能路徑推得，兩邊用同一份擴產計畫）")
Q3PDF = "公司 2026 年第三季度報告（公告編號 2026-082，2026-10-29；巨潮 1225644765，http://static.cninfo.com.cn/finalpage/2026-10-30/1225644765.PDF）現金流量表"
inp("cx_9m", "2026 年前三季資本支出（購建固定資產、無形資產和其他長期資產支付的現金）", "RMB B", None, 11.724, None, "Verified", Q3PDF + "：117.24 億元，占前三季營收 184.61 億的 63.5%", "鳳凰網財經 2026-11-29 轉述同值（https://finance.ifeng.com/c/8yRmV4bBR0R）；同期自由現金流約 −82 億")
inp("cx_q4", "2026 年第四季資本支出", "RMB B", 3.0, "=cx_9m/3", 6.276, "Derived", "前三季平均每季 39.1 億延續", "高值＝公司「2026 年固定資產投資不超過 180 億元」上限扣前三季；低值 30 億為假設")
inp("cx_k", "每增加 1 元年產值產能所需的擴產支出（擴產資本密集度）", "x", 0.55, "=AVERAGE((6.617-0.92237)/(a26_rev-19.292),(cx_9m+cx_q4-fc_da*a26_rev)/(a26_rev*(cx_27-1)))", 0.86, "Derived", "用公司自己的兩個年度反推：2025 年（資本支出 66.17 億 − 折舊 9.22 億）÷ 2026 年營收增量；2026 年（前三季實績＋第四季 − 維持性支出）÷ 2027 年產能增量", "2026 年那一點的分母含假設（cx_27 產能指數）。高值＝2026 年用滿 180 億上限；低值為假設（新廠單位產值較高）")
inp("cx_fix", "FY2027–29 資本支出算法：0＝由產能路徑推得（基準）；1＝近三年平均占營收比例 fc_cx", "—", 0, 0, 1, "Assumed", "只供並列比較與敏感度；基準用 0，因為支出要和同一份產能指數對得上", "—")
inp("cx_x28", "情境 B、C：2028 年擴產計畫執行比例", "x", 0.0, 1.0, 1.0, "Assumed", "基準＝照計畫蓋完（與產能指數 cx_29 同一份計畫）", "低值＝2028 年需求低於產能時停建，只做維持性支出（不影響營收：需求面仍低於產能）；公司沒有說明需求不足時會不會減少投資")
sec("M4. 目標時點（v0.5 起；由股價日自動算，不寫死月份）")
inp("px_d", "股價日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "每週換價時由 tools/weekly_px/hook.py 換成最新收盤日", "錨點日")
inp("tgt_d", "目標時點（股價日＋12 個月）", "日期", None, "=EDATE(px_d,12)", None, "Derived", "同業倍數用「現在起算未來 12 個月」的共識；本公司用「目標時點起算未來 12 個月」的每股盈餘", "前版寫死，現改由股價日自動算")
inp("ntm_a", "未來 12 個月落在 FY2027 的比例（2027-12-31 前）", "%", None, "=MAX(0,MIN(1,(DATE(2027,12,31)-tgt_d)/365))", None, "Derived", "（會計年度底 − 目標時點）÷ 365", "算「現在起算未來 12 個月」時，同一比例用在 FY2026")
inp("ntm_c", "未來 12 個月落在 FY2029 的比例", "%", None, "=MAX(0,MIN(1,(tgt_d-DATE(2027,12,31))/365))", None, "Derived", "目標時點過了會計年度底才會大於 0", "—")
inp("ntm_b", "未來 12 個月落在 FY2028 的比例", "%", None, "=1-ntm_a-ntm_c", None, "Derived", "其餘部分", "—")

r = 4; INROW = {}
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
# VG_OVERRIDE（v0.5 起；敏感度快照用，victory_giant/sens_victory_giant.py）：「鍵=值;…」，值 @lo／@hi＝In 頁低／高欄；正式建置不設
OVR = dict(x.split("=", 1) for x in os.environ.get("VG_OVERRIDE", "").split(";") if x.strip())
_KEYS = {x[0] for x in rows}; assert set(OVR) <= _KEYS, set(OVR) - _KEYS
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        base = {"@lo": lo, "@hi": hi}.get(OVR[key]) if OVR[key].startswith("@") else ("=" + OVR[key][1:] if OVR[key].startswith("~") else float(OVR[key]))
        assert base is not None, key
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
Q["A1"] = "Q — 實績與 FY2026 錨點（十億人民幣；EPS 為人民幣；股數為十億股）。藍字＝輸入；黑字＝公式。實績取自勝宏科技定期報告（深交所）與年報摘要（經轉述）"
Q["A2"] = ("FY2026 錨點＝1H26 實績＋3Q、4Q 假設（營收季增、毛利率、營業費用率、營業外、淨利 ÷ 稅前）。1H26 營業外淨額＝稅前 − 營業利益（含公允價值變動 +5.95 億，不外推）。"
           "FY2025 營業費用＝毛利 − 營業利益（stockanalysis，含財務費用；1H26 起不含財務費用，口徑不同）。v0.2（2026-10-31）：3Q26 為實績（營收 68.31 億、毛利 23.34 億＝前三季 61.97 − 上半年、歸母淨利 5.27 億）；營業費用仍以 6.5% 推估，營業外＝稅前（淨利 ÷ q_nir）− 營業利益（含公允價值變動損失 6.90 億，不外推）")
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1", "來源2／說明"])
S1 = "FY2025：證券之星 2026-03-14 年報簡析（營收 192.92 億、歸母 43.12 億、毛利率 35.22%、EPS 5.01）；stockanalysis（營業利益 51.48 億）；1H26：公司半年報（深交所 2026-08-28）"
S2 = "1H26：華爾街見聞 2026-08-27、鳳凰網（同值）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
qrow(4, "營收", {"B": 19.292, "C": 11.629, "D": 6.831, "E": "=D4*(1+q4g)"}, tag="Verified／Assumed（4Q 季增）", s2="1H26 116.29 億（年增 28.77%）；2Q26＝116.29 − 1Q26 55.19＝61.10 億")
qrow(5, "毛利", {"B": "=B4*0.3522", "C": "=11.629-7.766", "D": "=6.197-C5", "E": "=E4*q_gm"}, tag="Verified／Assumed", s2="1H26 營業成本 77.66 億（公司半年報）；FY2025 毛利率 35.22%（證券之星）")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="1H26 33.2%；1Q26 34.5%（營業成本 36.18 億）")
qrow(7, "營業費用", {"B": "=B5-B8", "C": "=0.1047+0.2917+0.3592", "D": "=(0.175146+0.507906+0.668988)-C7", "E": "=E4*q_opx"}, tag="Derived／Verified／Assumed", s2="1H26：銷售 1.047＋管理 2.917＋研發投入 3.592 億（不含財務費用）；3Q26＝'+Q3+' p.11 前三季銷售 175.15＋管理 507.91＋研發 668.99 百萬元 − 1H26（v0.4.7 起實績，原 6.5% 假設；Gemini A01-victory_giant-02）；4Q26＝營收 × q_opx；FY2025＝毛利 − 營業利益（含財務費用）")
qrow(8, "營業利益（毛利 − 營業費用）", {"B": 5.148, "C": "=C5-C7", "D": "=D5-D7", "E": "=E5-E7"}, tag="Interested-party（stockanalysis）／Derived", s2="FY2025 stockanalysis 營業利益 51.48 億")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(10, "營業外與財務淨額", {"C": "=C11-C8", "D": "=D11-D8", "E": "=q_nop"}, tag="Derived／Assumed", s1="1H26＝稅前 − 營業利益（含公允價值變動 +5.95 億、財務費用 −2.97 億）", s2="FY2025：未找到")
qrow(11, "稅前利益", {"C": "=2.8568+0.4372", "D": "=D12/q_nir", "E": "=E8+E10"}, tag="Derived", s1="1H26＝歸母淨利 28.57＋所得稅 4.37 億（少數股東損益未載明）", s2="FY2025：未找到")
Q["F10"] = "=SUM(C10:E10)"; Q["F11"] = "=SUM(C11:E11)"
qrow(12, "歸屬母公司淨利", {"B": 4.312, "C": 2.8568, "D": 0.527, "E": "=E11*q_nir"}, tag="Verified／Derived（4Q）", s2="FY2025 43.12 億（公司年報）；1H26 28.57 億（年增 33.30%；扣非 24.18 億、+12.50%）")
qrow(13, "淨利 ÷ 營業利益", {c: f"={c}12/{c}8" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(14, "股數（十億股；加權）", {"B": "=4.312/5.01", "C": "=sh_1h", "D": "=sh_h2", "E": "=sh_h2"}, ann="=(sh_1h+sh_h2)/2", tag="Derived", s2="淨利 ÷ EPS；FY2026＝上半年與下半年平均（H 股 4 月下旬上市，Assumed）")
qrow(15, "EPS", {c: f"={c}12/{c}14" for c in "BCDE"}, fmt="0.00", ann="=F12/F14", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(16, "  公司揭露 EPS", {"B": 5.01, "C": 3.14, "D": 0.49}, fmt="0.00", ann="", tag="Verified", s2="FY2025 基本 5.01；1H26 基本 3.14（公司）")
qrow(17, "AI 相關營收（FY2025＝營收 × AI 占比；FY2026＝營收 − 非 AI）", {"B": "=B4*ai_25"}, ann="=F4-F18", tag="Interested-party／Derived", s1="AI 占比（In 頁 D 節）", s2="各季 AI 營收金額未揭露：未找到")
qrow(18, "非 AI 營收（FY2026＝FY2025 ×（1＋g_nai26））", {"B": "=B4-B17"}, ann="=B18*(1+g_nai26)", tag="Derived／Interested-party", s1="—", s2="公司：非 AI 金額大致持平（2026-08-28）")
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
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
DEFP = dict(scn="A", cmpx="cmpx", swx="swx", midx="midx", rel="rel", pp="pp", cx="cx", mf="mf" if "mf" in OVR else "1", gn="g_nai", d="d_ai", gmu="gmu", opxa="opx_adj" if "opx_adj" in OVR else "0", phi="phi")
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
    row("sh0", "勝宏有效份額（FY2026 校準）＝ AI 相關營收 ÷ 市場", "%", {"D": f"=a26_ai/D{R['mkn']}"}, fmt="0.0%",
        note="Derived：分子為 FY2026 錨點營收 − 非 AI（公司：非 AI 持平）；分母為本模型的 AI 高速 PCB 市場（含 ASIC）")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh", "勝宏有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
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
    row("pgwe", "每 GW 勝宏 AI 相關營收", "US$M/GW", {c_(y): f"={c_(y)}{R['ai']}/fx/{c_(y)}{R['gw']}*1000" for y in BU}, fmt="#,##0")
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
    row("nop", "營業外與財務淨額", "RMB B", {"D": "=Q!F10", **{c_(y): "=nop_f" for y in BU[1:]}}, fmt="#,##0.0", note="FY2026＝Q 頁錨點（稅前 − 營業利益，含公允價值變動、匯兌與財務費用；v0.5 起列出）；FY2025 含在淨利錨點內")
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
PL["A1"] = "PL — 勝宏科技損益（十億人民幣；EPS 人民幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1H26 實績＋3Q、4Q 假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2026–FY2027 三情境相同（顆數係數從 CY2028 開始）"
PL["A2"] = "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 J 節），非驅動因子推導"
PB = {}; r0 = 60
UB28 = f"CY2028 顆數 ×{TS['um28_B'][0]:.2f}、CY2029 ×{TS['um29_B'][0]:.2f}"   # v0.4.7（Gemini G-A01 第 10 批第三類）：原寫死 ×0.8／0.85
UC28 = f"CY2028 顆數 ×{TS['um28_C'][0]:.2f}、CY2029 ×{TS['um29_C'][0]:.2f}"   # v0.5：原寫死 ×0.6
SCN_T = {"A": "情境 A（順利）：顆數基準（係數 1.0）", "B": "情境 B（平平）：" + UB28, "C": "情境 C（不如預期）：" + UC28}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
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
               ("  情境 A：AI 相關差（RMB B）", f"D{PB['A']['ai']}-a26_ai"),
               ("  情境 A：毛利差（RMB B）", f"D{PB['A']['gma']}*D{PB['A']['ai']}+D{PB['A']['gmn']}*D{PB['A']['nai']}-a26_gp"),
               ("  情境 A：產能上限 − 營收（RMB B；FY2026 校準恆等）", f"D{PB['A']['rcap']}-D{PB['A']['rev']}")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13

# ---------------- Units：每 GW PCB 金額與份額（權威） ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 每 GW AI 高速 PCB 金額（加速器卡／運算板、交換器板、中板／背板／其他）、勝宏份額與產能（本專案權威，規則第 13 條；與台光電模型的每 GW CCL 金額口徑分開）。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）"
A_ = PB["A"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("gw", "部署 GW（情境 A）", "GW", lambda y: f"=PL!{FC[y]}{A_['gw']}", "0.0", "AI IT 資本支出 ÷ 每 GW IT 資本支出"),
        ("vcmp", "每 GW PCB：加速器卡／運算板", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['vcmp']}", "#,##0", "2026 Assumed、之後 × 指數（Analogy）"),
        ("vsw", "每 GW PCB：交換器板", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['vsw']}", "#,##0", "Assumed"),
        ("vmid", "每 GW PCB：中板／背板／其他", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['vmid']}", "#,##0", "Assumed；VR200 中板與 CPX、Kyber 正交背板"),
        ("pgw", "每 GW AI 高速 PCB 金額（合計，不含價格指數）", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['pgw']}", "#,##0", ""),
        ("prk", "每架等值 PCB 金額（以 VR200 每 GW 架數換算）", "US$K/架", lambda y: f"=PL!{FC[y]}{A_['pgw']}*1000/racks_vr", "#,##0.0", "對照 Morgan Stanley VR200 每架 US$116.7K（只含機架內）"),
        ("ccl", "對照：台光電模型每 GW 高速 CCL 金額（CCL 口徑）", "US$M/GW", lambda y: f"=emc_ccl{y % 100}", "#,##0", "唯讀 emc/dist；PCB ÷ CCL 見下一列"),
        ("pcr", "每 GW PCB 金額 ÷ 每 GW CCL 金額", "x", lambda y: f"=PL!{FC[y]}{A_['pgw']}/emc_ccl{y % 100}", "0.00", "PCB 售價含 CCL、銅箔以外的製程價值；兩模型範圍不同（見 Recon）"),
        ("mku", "AI 高速 PCB 市場（含價格指數）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}*PL!{FC[y]}{A_['pp']}", "#,##0.0", "含 ASIC 部署（假設每 GW 金額相同）"),
        ("sh", "勝宏有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "FY2026 以錨點 AI 相關營收校準"),
        ("aid", "勝宏 AI 相關營收（需求面）", "US$B", lambda y: f"=PL!{FC[y]}{A_['aid']}/fx", "#,##0.00", ""),
        ("ai", "勝宏 AI 相關營收（實際＝MIN 需求面、產能）", "US$B", lambda y: f"=PL!{FC[y]}{A_['ai']}/fx", "#,##0.00", ""),
        ("pgwe", "每 GW 勝宏 AI 相關營收", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['pgwe']}", "#,##0", ""),
        ("cx", "平均產值產能指數（FY2026＝1）", "x", lambda y: f"=PL!{FC[y]}{A_['cx']}", "0.00", "公司擴產計畫（Assumed）"),
        ("rcap", "產能上限營收（含價格指數）", "RMB B", lambda y: f"=PL!{FC[y]}{A_['rcap']}", "#,##0.0", "FY2026 校準"),
        ("util", "需求面 ÷ 產能上限", "%", lambda y: f"=PL!{FC[y]}{A_['util']}", "0.0%", "大於 100%＝產能受限"),
        ("oth", "其他廠商 AI 高速 PCB（沪电、深南、生益电子、鹏鼎、臺美廠等）＝ 市場 − 勝宏", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}*PL!{FC[y]}{A_['pp']}-PL!{FC[y]}{A_['ai']}/fx", "#,##0.0", "產能受限時，未滿足需求計入其他廠商")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：每 GW PCB 金額的絕對水準只影響 FY2026 校準出的份額（金額高 → 份額低），不影響營收；影響營收的是金額指數（世代升級）與份額相對值。FY2027 需求面高於產能時，營收由產值產能指數決定，擴產進度比需求更關鍵；FY2029 起擴產趕上需求，份額與每 GW 金額重新成為主要變數。").font = BOLD
UNOTE = ur
UN.column_dimensions["A"].width = 66; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（人民幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考。本版未做先驗，無 Andy 合理 P/E 對照"
V["A2"] = "循環位置：勝宏不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照台光電、Arista、台達電；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-10-30 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "0.00"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 A；股價日起算，FY2026／FY2027／FY2028 權重見 In 頁「目標時點」）"); V[f"B{O + 7}"] = f"=ntm_a*PL!D{SUMR[('A', 'eps')]}+ntm_b*PL!E{SUMR[('A', 'eps')]}+ntm_c*PL!F{SUMR[('A', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 A）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（stockanalysis，10-23）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis，10-23）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 三情境相同（顆數係數從 CY2028 開始）"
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
# 十年 P/E：companiesmarketcap 年底 P/E（2016–2025）；自算＝stockanalysis 年底市值 ÷ 歸母淨利（2021–2025）
PE_CMC = [33.8, 30.9, 21.4, 25.9, 30.4, 34.2, 13.8, 23.4, 34.5, 59.2]
MC = [None] * 5 + [26.13, 11.18, 15.75, 35.93, 250.23]
NIY = [None] * 5 + [0.67042, 0.79065, 0.67135, 1.15443, 4.31199]
PE_SELF = [None if m is None else f"={m}/{n}" for m, n in zip(MC, NIY)]
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "companiesmarketcap（年底 P/E）", "vals": PE_CMC, "tag": "Interested-party（資料商；2016–2025 共 10 年）"},
    {"label": "自算（stockanalysis 年底市值 ÷ 歸母淨利）", "vals": PE_SELF, "tag": "Derived（2021–2025；2016–2020 年底市值為付費資料：未找到；只作核對，不採用）", "use": False}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。採用一個來源（companiesmarketcap，10 年）；自算只有 2021–2025，與採用值同量級（差 0–4 倍），只作核對。2016–2024 年勝宏以汽車、手機、PC 板為主（14–35x），2025 年 AI 轉型後 59x；十年分布含 A 股結構性溢價。")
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
PEERS = [("沪电股份（WUS Printed Circuit）", "002463.SZ", 20.66, "2026-10-22"), ("深南电路（Shennan Circuits）", "002916.SZ", 40.68, "2026-09-14"),
         ("生益电子（Shengyi Electronics）", "688183.SS", 29.59, "2026-09-28"), ("鹏鼎控股（Avary）", "002938.SZ", 31.99, "2026-09-18")]
for i, (nm, tk, pe, dt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, "stockanalysis.com forward PE（分析師共識；價格日期如左）"); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
V.cell(32, 1, "並列參考（非 A 股，不進目標價）：金像電 2368.TW 前瞻 P/E 15.2x、TTM Technologies TTMI 8.0x（2026-11-05；原 2026-11-04 口徑 16.92x、9.44x × 11-05 收盤 ÷ 11-04 收盤（Yahoo Finance 日線收盤）；更早為 19.57x（10-22）、10.31x（10-23））；stockanalysis，Interested-party")
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "A 股 PCB 同業：沪电、深南、生益电子、鹏鼎（券商常用比較組；摩根大通稱 A 股 PCB 同業 2027 年平均約 30x）；景旺电子前瞻 P/E 未找到")
EPSPL = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"   # v0.4：0.1 節改為 FCFF 摘要後，EPS 直接讀 PL 摘要
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s_}*(ntm_a*{EPSPL(s_, 2027)}+ntm_b*{EPSPL(s_, 2028)}+ntm_c*{EPSPL(s_, 2029)})" for s_ in SC), None, None], "0.00",
     "股價日＋12 個月起算的未來 12 個月；FY2027／FY2028／FY2029 的權重 ntm_a／ntm_b／ntm_c 由股價日自動算（In 頁「目標時點」；v0.5 起，前版寫死 2／12、10／12）")
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", ["=tp_w_dcf*B24+(1-tp_w_dcf)*B35", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "stockanalysis：8 位分析師平均 388.30（2026-10-23 擷取）；多數目標價訂於 9–10 月股價下跌前")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-10-30 收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝現價 ÷ 前瞻 P/E（In 頁 cons_feps）")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 不如預期～順利）", ['=TEXT(D23,"0.00")&"～"&TEXT(B23,"0.00")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [f"=IF(px/{EPSPL(s_, 2028)}<MIN({PE10}),0,IF(px/{EPSPL(s_, 2028)}>MAX({PE10}),1,PERCENTRANK({PE10},px/{EPSPL(s_, 2028)})))" for s_ in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 6 節 companiesmarketcap）的分位；只作檢查，不進目標價")
V.cell(48, 1, "目標價方法")
V["B48"] = ("DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026 年底（期中慣例），"
            "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 中國 10 年期國債殖利率)、RONIC＝WACC；EV 加淨現金與投資 ÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md）。"
            "rf＝中國 10 年期國債、ERP 5%＋中國 CRP（Damodaran），β＝自算 CN PCB 產業無槓桿 β（Blume 調整 1.670）以市值 D/E 重新加槓桿。EBIT FY2027–29 取 PL 推導區塊營業利益，FY2030 起由淨利 ÷ nir_f − nop_f 還原；稅率＝1 − nir_f；"
            "折舊占營收取近三年實績；資本支出 FY2027–29 由產能計畫推得（PL 頁「擴產支出」），FY2030 起收斂到折舊 ×（1＋g）＋0.5pt。"
            "Comparable：沪电、深南、生益电子、鹏鼎前瞻 P/E 中位數（只用 A 股同業；A 股倍數含結構性溢價）；倍數＝最新收盤 ÷ 第三季財報後的未來 12 個月共識。"
            "情境對應：A＝順利（原始顆數）、B＝平平（" + UB28 + "）、C＝不如預期（" + UC28 + "）")
for r_ in (24, 35, 39):
    V[f"B{r_}"].fill = KEY
# ---------------- v0.4：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.4.1）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂欄只有淨利）由淨利還原：EBIT＝淨利 ÷ nir_f − nop_f（與 PL 推導區塊「淨利＝（營業利益＋營業外與財務淨額）× nir_f」同一口徑）。"
              "稅率各年同用 1 − nir_f。業外不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出：近三年實績占營收比例，FY2029 起線性收斂到長期穩態；營運資金：近三年平均占營收 × 營收增量。")
# v0.5：擴產支出（與 PL 產能指數同一份計畫；放在 PL 三情境區塊之後，區塊列位置不動；FY2030 起由 DCF 頁收斂到長期穩態）
_r = PL.max_row + 2
PL.cell(_r, 1, "擴產支出（v0.5；DCF 用）：當年資本支出 ＝ 維持性支出（營收 × 折舊占比 fc_da）＋ 擴產資本密集度 cx_k × 下一年要增加的產能；與「平均產值產能指數」同一份計畫").font = BOLD; _r += 1
for _j, _h in enumerate(YH, 1):
    _c = PL.cell(_r, _j, _h); _c.font = BOLD
_r += 1
CXR = {}
for s_ in SC:
    P_ = PB[s_]; x28 = "" if s_ == "A" else "*cx_x28"
    PL.cell(_r, 1, f"情境 {s_}：下一年平均產能 − 當年（FY2026 價格）"); PL.cell(_r, 2, "RMB B")
    for c_x, f_ in {"D": "=a26_rev*(cx_27-1)", "E": "=a26_rev*(cx_28-cx_27)", "F": f"=a26_rev*(cx_29-cx_28){x28}", "G": f"=MAX(0,H{P_['rev']}-G{P_['rev']})/pp_29"}.items():
        PL[f"{c_x}{_r}"] = f_; PL[f"{c_x}{_r}"].number_format = "#,##0.0"
    PL.cell(_r, 11, "FY2029 起擴產計畫已完成，只隨營收成長增加產能" + ("" if s_ == "A" else "；FY2028 × 執行比例 cx_x28"))
    PL.cell(_r + 1, 1, f"情境 {s_}：資本支出（擴產＋維持）"); PL.cell(_r + 1, 2, "RMB B"); PL[f"D{_r + 1}"] = "=cx_9m+cx_q4"
    for c_x in "EFG":
        PL[f"{c_x}{_r + 1}"] = f"=IF(cx_fix=1,{c_x}{P_['rev']}*fc_cx,{c_x}{P_['rev']}*fc_da+cx_k*{c_x}{_r})"
    PL.cell(_r + 1, 11, "FY2026＝前三季實績＋第四季推估，不是模型推導")
    PL.cell(_r + 2, 1, f"情境 {s_}：資本支出 ÷ 營收"); PL.cell(_r + 2, 2, "%")
    for c_x in "DEFG":
        PL[f"{c_x}{_r + 1}"].number_format = "#,##0.0"; PL[f"{c_x}{_r + 2}"] = f"={c_x}{_r + 1}/{c_x}{P_['rev']}"; PL[f"{c_x}{_r + 2}"].number_format = "0.0%"
    CXR[s_] = _r + 1; _r += 3
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{FC[y]}{PB[s_]['ni']}/nir_f-nop_f"
DPATHS = [dict(name=s_, label=f"情境 {s_}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s_] }）", rev={y: f"PL!{FC[y]}{PB[s_]['rev']}" for y in FY_X}, rev0=f"PL!D{PB[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "1-nir_f" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nir_f − nop_f",
              cx={y: f"PL!{FC[y]}{CXR[s_]}" for y in (2027, 2028, 2029)},   # v0.5：資本支出讀 PL 擴產支出列
              stub_fcff=f"(stub_frac*(PL!$D${PB[s_]['oi']}*nir_f+PL!$D${PB[s_]['rev']}*fc_da-fc_wc*(PL!$D${PB[s_]['rev']}-PL!$C${PB[s_]['rev']}))-cx_q4)") for s_ in SC]   # 第二輪修正：stub 期（2026-07～12）FCFF＝FY2026 FCFF × stub_frac
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, conv_from=2029, stub=True, title="三情境 FCFF 明細（RMB B；會計年度＝日曆年，評價日 2026-12-31）")
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="(1007416.51+853372.37+334313.97-(458737.6+113641.4+705283.53)-9161.59)/100000-0", nc_note="2026-09-30 資產負債表（萬元 ÷ 100,000＝RMB B；中財網 2026 三季報）：現金及現金等價物（貨幣資金扣受限 2.02 億）＋交易性金融資產＋其他權益工具投資 −（短期借款＋一年內到期的非流動負債＋長期借款）− 租賃負債（非流動）− 少數股東權益 0") + 1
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
SE["A1"] = "Sens — 一次動一個輸入（情境 A；有效份額、其他營收毛利率在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、AI 相關營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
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
         ("份額流失（低）", "份額相對值 2027 0.70、2028 0.60、2029 0.55（Rubin 份額傳聞情境）", dict(rel="RLO")),
         ("份額維持（高）", "份額相對值 2027–28 1.00、2029 0.95", dict(rel="RHI")),
         ("價格回落快", "價格指數 2027 0.95、2028 0.90、2029 0.85", dict(pp="PPLO")),
         ("價格延續", "價格指數 2027 1.03、2028 1.02、2029 1.00", dict(pp="PPHI")),
         ("擴產延遲", "產能指數 2027 1.45、2028 1.95、2029 2.40", dict(cx="CAPLO")),
         ("擴產提前", "產能指數 2027 1.90、2028 2.80、2029 3.40", dict(cx="CAPHI")),
         ("AI 毛利率未改善", "額外改善 2027–29 皆 −1pt", dict(gmu="GULO")),
         ("AI 毛利率改善 快", "額外改善 2027 +3pt、2028 +4pt、2029 +5pt", dict(gmu="GUHI")),
         ("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出 ×0.8", dict(mf="mf_lo")), ("AI 部署 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("AI 毛利率差距 10pt", "AI 相關毛利率只高 10 個百分點", dict(d="d_ai_lo")), ("AI 毛利率差距 20pt", "高 20 個百分點", dict(d="d_ai_hi")),
         ("非 AI 成長 低", "2027–29 −5%", dict(gn="GNLO")), ("非 AI 成長 高", "2027–29 +5%", dict(gn="GNHI")),
         ("營業費用彈性 1.0", "基準 0.6", dict(phi="phi_hi"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "ai", 2027, "#,##0.0"), ("E", "gm", 2027, "0.0%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.0"), ("I", "ai", 2028, "#,##0.0"), ("J", "gm", 2028, "0.0%"), ("K", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"G{i}"] = f"=F{i}/F$4-1"; SE[f"L{i}"] = f"=K{i}/K$4-1"
    for c in "GL": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 45; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "顆數情境 B", UB28 + "（Siliconomics 基準係數）", PB["B"], "PL!")
put_case(nn + 1, "顆數情境 C", UC28, PB["C"], "PL!")
SENS_LAST = nn + 1; SENS_NOTE = nn + 3
SE.cell(nn + 3, 1, "讀法：FY2027 三情境相同；顆數情境 B、C 的差異從 FY2028 起。產能受限的年度，需求面輸入（每 GW 金額、份額、AI 部署）對營收的影響被產能上限截斷，只有產能與價格會改變營收；價格指數同時改變產能上限營收與 AI 毛利率（成本不變），所以對 EPS 的影響大於對營收。")
TPS0 = nn + 5
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", beta_du="beta_du", usd=True,
                    title="目標價參數敏感度（v0.4.1 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPS_LAST = _tvs[1]
assert _tvs[2] <= 45, _tvs
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、券商估計、研調每架 PCB 金額與台光電模型的每 GW CCL 金額。只作事後對照，不為對上數字而調參數。共識取自同花順（7 家，2026-12-24 頁面）；券商多為單一來源"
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
rec("FY2026 營收 vs 共識（同花順）", "=cons_rev26", pl("rev", 2026), "同花順 7 家（2026-12-24）", "7 家裡 3 家是第三季財報前的舊報告", fmt="#,##0.0")
rec("FY2026 EPS vs 共識（同花順）", "=cons_eps26", pl("eps", 2026), "同花順 7 家（2026-12-24）", "區間 5.62–9.04")
rec("FY2026 EPS vs 摩根大通（06-11）", "=jpm_eps26", pl("eps", 2026), "摩根大通 2026-06-11", "")
rec("FY2027 營收 vs 共識（同花順）", "=cons_rev27", pl("rev", 2027), "同花順 7 家（2026-12-24）", "", fmt="#,##0.0")
rec("FY2027 營收 vs 摩根大通", "=jpm_rev27", pl("rev", 2027), "摩根大通 2026-06-11", "", fmt="#,##0.0")
rec("FY2027 EPS vs 共識（同花順）", "=cons_eps27", pl("eps", 2027), "同花順 7 家（2026-12-24）", "區間 8.24–16.18")
rec("FY2027 EPS vs 摩根大通", "=jpm_eps27", pl("eps", 2027), "摩根大通 2026-06-11", "")
rec("FY2027 EPS vs 高盛隱含（目標價 550 ÷ 26.3 倍）", "=gs_eps27", pl("eps", 2027), "高盛 2026-09-03（騰訊新聞轉述）", "由目標價推算，非原文數字")
rec("FY2028 營收 vs 共識（同花順）", "=cons_rev28", pl("rev", 2028), "同花順 7 家（2026-12-24）", "", fmt="#,##0.0")
rec("FY2028 EPS vs 共識（同花順）", "=cons_eps28", pl("eps", 2028), "同花順 7 家（2026-12-24）", "區間 10.79–22.88")
rec("FY2028 EPS vs 摩根大通", "=jpm_eps28", pl("eps", 2028), "摩根大通 2026-06-11", "")
RC.cell(rr_, 1, "B. 每 GW PCB 金額 vs 台光電每 GW CCL 金額（口徑分開；機制檢查）").font = BOLD; rr_ += 1
for y in (2026, 2027, 2028):
    rec(f"CY{y} 每 GW PCB 金額（本模型）vs 每 GW CCL 金額（台光電模型）", f"=emc_ccl{y % 100}", pl("pgw", y), "emc/dist Units 頁（唯讀）",
        "差距＝PCB ÷ CCL − 1。PCB 售價含 CCL 與銅箔、鑽孔、電鍍、HDI 增層等製程；本模型範圍含光模組板與電源板，台光電範圍含非 AI 高速材料，比例只作量級檢查" if y == 2026 else "—", fmt="#,##0")
rec("CY2026 每 GW PCB ÷ 每 GW CCL（本模型 ÷ 台光電模型）vs Morgan Stanley 每架 PCB ÷ 每架 CCL（GB300）", "=ms_rk_gb/ms_ccl_gb", lambda s: f"=PL!D{PB[s]['pgw']}/emc_ccl26",
    "Morgan Stanley 每架 PCB 35.1K（國金證券轉引）÷ 每架 CCL 6.695K（Deep News 轉述）", "兩模型的比例遠低於每架口徑：台光電每 GW CCL 金額範圍較寬（含非 AI 高速材料）或本模型每 GW PCB 偏低；水準只影響校準份額，不影響營收成長", fmt="0.00")
rec("CY2027 每 GW 金額指數（÷ CY2026）：PCB（本模型）vs CCL（台光電模型）", "=emc_ccl27/emc_ccl26", lambda s: f"=PL!E{PB[s]['pgw']}/PL!D{PB[s]['pgw']}", "emc/dist", "兩者世代升級幅度的對照", fmt="0.00")
rec("CY2027 每 GW 勝宏 AI 營收 vs 每 GW 台光電 AI 營收（US$M）", "=emc_pg27", pl("pgwe", 2027), "emc/dist", "下游 PCB 廠每 GW 營收 ÷ 上游 CCL 廠每 GW 營收", fmt="#,##0")
rec("CY2027 每 GW 金額指數（÷ CY2026）vs Morgan Stanley 每架 PCB 換算", "=(ms_rk_vr*racks_vr)/(ms_rk_gb*racks_gb*(1-vr26)+ms_rk_vr*racks_vr*vr26)",
    lambda s: f"=PL!E{PB[s]['pgw']}/PL!D{PB[s]['pgw']}", "Morgan Stanley 每架 GB300 35.1K、VR200 116.7K 美元（國金證券轉引）× 每 GW 架數", "對照值以 2026 年 Rubin 占比混合", fmt="0.00")
rec("CY2026 每 GW PCB 金額 vs Morgan Stanley 每架金額 × 每 GW 架數（US$M）", "=(ms_rk_gb*racks_gb*(1-vr26)+ms_rk_vr*racks_vr*vr26)/1000", pl("pgw", 2026),
    "同上", "Morgan Stanley 只含 NVL72 機架內 PCB；本模型另含 scale-out 交換器、光模組、ASIC 伺服器", fmt="#,##0")
rec("FY2026 勝宏有效份額 vs 摩根大通 AI／HPC PCB 份額 1H25（Prismark）", "=jpm_sh", lambda s: f"=PL!D{PB[s]['sh0']}", "摩根大通 2026-06-11", "口徑不同：本模型分母只含 AI 部署（含 ASIC）", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "C. 產能與校準").font = BOLD; rr_ += 1
rec("FY2027 需求面 ÷ 產能上限", None, pl("util", 2027), "—", "大於 100%＝產能受限", fmt="0.0%")
rec("FY2028 需求面 ÷ 產能上限", None, pl("util", 2028), "—", "", fmt="0.0%")
rec("其他營收毛利率（Derived）", None, lambda s: f"=PL!D{PB[s]['gmn']}", "FY2026 錨點", "AI 相關毛利率＝此值＋d_ai", fmt="0.0%")
rec("FY2027 毛利率 vs FY2026（百分點）", "=a26_gp/a26_rev", pl("gm", 2027), "錨點", "摩根大通預估 2027 年 41.3%", fmt="0.0%", pt=True)
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E15", "—", "3Q26 季報 2026-10-29 公布", fmt="0.00")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RECON_LAST = rr_ - 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝勝宏科技定期報告與業績交流會，經媒體轉述；券商與研調皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("公司：2026 年半年度報告（深交所 2026-08-28；營收、營業成本、費用、公允價值變動、所得稅、EPS、股數）", H1R),
        ("二手：華爾街見聞 2026-08-27（1H26 營收、歸母、扣非、EPS、ROE、H 股上市）", WS1H),
        ("二手：鳳凰網（1H26 毛利率、公允價值變動、財務費用、交易性金融資產、借款）", IFH),
        ("二手：老虎 2026-04-28（1Q26 營收 55.19 億、歸母 12.88 億）", Q1A),
        ("公司：2026 半年度業績交流會（同花順 2026-08-28；固投、排單到 2027、非 AI 持平、毛利率承壓原因）", CALL),
        ("二手：證券之星 2026-03-14 FY2025 年報簡析（營收、歸母、毛利率、EPS、4Q25）", FY25),
        ("二手：華爾街見聞 FY2025 年報（加權 ROE 35.56%／13.95%、扣非）", WS25),
        ("二手：界面新聞 2026-03（4Q25 低於預期、2026 投資 200 億、2030 千億產值、季毛利率、AI 占比、產銷量）", JM),
        ("公司：2024 年度業績快報（巨潮 2025-03-10；FY2023 加權 ROE 9.35%）", "https://static.cninfo.com.cn/finalpage/2025-03-10/1222758016.PDF"),
        ("券商：摩根大通首次覆蓋（新浪 2026-06-11；2026–28 預估、份額、毛利率、A 股同業倍數）", JPM),
        ("券商：高盛（騰訊新聞 2026-09-03；目標價 550、26.3 倍 2027 P/E）", GS),
        ("研調：國金證券 2026-05（Morgan Stanley 每架 PCB 金額 GB300 3.51 萬、VR200 11.67 萬美元；層數）", GJ),
        ("共識：同花順 F10 盈利預測（7 家，2026-12-24 頁面）", THS),
        ("市場傳聞與股價：新浪 2026-07-21（Rubin 份額傳聞、降價傳聞、4Q25／1Q26 低於預期）", RUM),
        ("產能整理：東方財富財富號 2026-01-05（各廠產能與產值）", CAP),
        ("研報摘要：外刊庫 2026-10-25（同業 1H26 營收成長、每平方米營收）", WK),
        ("資料商：stockanalysis（10-23 收盤、前瞻 P/E、共識目標價、股數；同業前瞻 P/E；年底市值、年度財報）", SA),
        ("資料商：companiesmarketcap（年底 P/E 2016–2025）", "https://companiesmarketcap.com/victory-giant-technology/pe-ratio/"),
        ("券商歷史數字：民生證券 2017-10-27、2020-02-28、2020-08-19；東吴證券 2018-10-28（2016–2019 營收與淨利）", "https://pdf.dfcfw.com/pdf/H3_AP201711201052546282_1.pdf"),
        ("匯率：中國經濟網 2026-10-16（人民幣中間價 6.7220）", FXS),
        ("市場層：markets/network、markets/chip_bridge、tsmc 成品；emc 成品（台光電每 GW CCL，Recon 用）（本 repo，唯讀）", ""),
        ("無法取得：eniu.com 歷史 P/E（權限請求逾時）；pdf.dfcfw.com 2021-04 報告（權限請求逾時）", "未找到"),
        ("待補（人工）：3Q26 季報（2026-10-29）；分產品（高多層、HDI）營收與毛利率；2020 年營收與淨利；產能（萬㎡）與產值的公司原文；資本支出與折舊；前瞻 P/E 十年歷史（Bloomberg）；景旺电子前瞻 P/E", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("勝宏科技（300476.SZ／02476.HK）收支與估值模型 v0.1（AI 半導體 Project：載板與 PCB 次產業；AI 加速卡與伺服器高層數 PCB、HDI）　2026-10-25", True),
 ("版本：v0.1（初版）。每 GW AI 高速 PCB 金額（加速器卡／運算板、交換器板、中板／背板／其他）、勝宏份額與產值產能在本模型 Units 頁建立，為本專案權威資料（規則第 13 條）；與台光電模型的每 GW CCL 金額口徑分開，Recon 頁對照。", False),
 ("模型命題：勝宏的 AI 營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）× 每 GW AI 高速 PCB 金額（VR200 中板、CPX、Kyber 正交背板使每 GW 金額上升）× 勝宏份額 × 價格指數，但受產值產能（FY2026 營收 × 擴產指數）限制（全產全銷）。非 AI（汽車、手機、PC、消費）依公司說法持平。", False),
 ("核心問題：勝宏 2026 年 180 億元固定資產投資能讓產能在 2027–29 年擴大多少，擴產趕上需求後份額（沪电、深南、鹏鼎追趕；Rubin 份額傳聞）與價格守不守得住；現價約 15 倍前瞻 P/E 隱含什麼路徑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029 由驅動因子推導，FY2030–FY2032 為收斂法。金額：十億人民幣；每 GW 金額以美元計、以匯率換算。口徑：歸屬母公司淨利（中國企業會計準則）。A 股與 H 股同股。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("需求面：markets/network 的 AI IT 資本支出 × 情境顆數係數 ÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 每 GW PCB 金額（2026 年三項合計 US$450M，Assumed；之後 × 世代指數，Analogy／Assumed）× 匯率 × 有效份額（FY2026 以錨點 AI 營收校準）× 份額相對值 × 價格指數（Assumed）。", False),
 ("產能面：FY2026 營收（公司稱在產產能滿載）× 產值產能指數（2027 1.70、2028 2.40、2029 3.00；Assumed，依公司各廠計畫與 2030 年千億產值目標）× 價格指數。AI 相關營收＝MIN（需求面、產能上限 − 非 AI）。", False),
 ("毛利率：AI 相關比其他營收高 d_ai 15pt（Assumed），其他毛利率為 FY2026 殘差（Derived）；價格指數變動全部落在 AI 毛利；另加新廠爬坡完成的額外改善（Assumed）。營業費用：彈性 phi 0.6（Assumed）。淨利 ÷ 稅前 0.867（1H26 實績）。", False),
 ("校準：FY2026 ＝ 1H26 實績＋假設（3Q 季增 20%、4Q 季增 25%、毛利率 33%、營業費用率 6.5%）。3Q26 季報預計 2026-10-29 公布，截至 2026-10-25 尚未公布。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，三情境權重 0.3／0.5／0.2）＋0.5 × Comparable 目標價（A 股同業沪电、深南、生益电子、鹏鼎前瞻 P/E 中位數 × 12 個月後前瞻 EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。情境對應：A＝順利、B＝平平、C＝不如預期（原為顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字取自定期報告（深交所）與媒體轉述；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) 每 GW PCB 金額的 2026 年水準與世代指數皆為 Assumed／Analogy（Morgan Stanley 每架金額只含 NVL72 機架內）；水準只影響校準份額，指數影響成長；(2) 產值產能指數為 Assumed，公司只給 2030 年千億目標與各廠產值，爬坡速度未揭露；(3) AI 占比 FY2025 取券商轉引的招股書口徑，FY2026 由「非 AI 持平」反推；(4) 未建資本支出與折舊，毛利率的新廠爬坡效果以額外改善近似，DCF 現金流在擴產期偏高估；(5) 人民幣 2026 年升值（中間價 6.72），出口占 76.8%，匯兌與售價影響未建；(6) 十年 P/E 只有一個採用來源，且 2016–2024 年為 AI 前汽車、消費板期；(7) 3Q26 季報（10-29）後更新錨點；R4 產業部署路徑未建。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00／14:17）----------------
# 新列一律放在 Val、README 工作表既有內容之後，不位移既有列；既有數值不變
VER_PREV, VER_NOW = 'v0.1', 'v0.1.1'
OBS = ["目標價人民幣 271.80（DCF 155.73、Comparable 相對倍數調整後 387.86 各半），比現價 139.04（2026-10-30）高 95.5%，級距大於 50%，投資建議維持強力買進。Comparable 單獨為 +206.1%。", "FY2026 EPS 6.92 → 5.60（3Q26 業外損失與營收低於假設）；營收基期下移使 FY2027 EPS 12.81 → 12.44（三情境相同）。顆數情境 C 的 FY2028 EPS 10.44 比情境 A 17.02 低 38.7%；v0.4.1 標準版 DCF 情境價值 211.62／149.68／86.99。份額、每 GW 金額與擴產仍是最敏感的變數（Sens 頁）。", "上檔空間不靠比共識樂觀：本模型 FY2027 EPS 12.44 比共識 14.77 低 15.8%（共識為財報前）。公司稱 3Q26 毛利率季增 2.06 個百分點、高階產品排單延續至 2027 年；高盛稱處產品切換期。下一個檢驗點是 FY2026 年報（2027 年 3–4 月）與 4Q26 營收。"]   # 重點觀察（數字取自重算後的 Val／PL／Sens；與 README.md 相同文字）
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
RMX.apply(wb, "victory_giant")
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
    put_case(t0 + 2, "基準（情境 A；同第 4 列）", "PL 區塊 A", PB["A"], "PL!")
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
_s_dly, _s_shl, _s_ppl, _s_gw, _s_c = _se("擴產延遲"), _se("份額流失"), _se("價格回落快"), _se("每 GW 金額成長 低"), _se("顆數情境 C")
_T = lambda ref, f: f'TEXT({ref},"{f}")'
_hi = lambda ref: f'IF({ref}<0,"低 ","高 ")&TEXT(ABS({ref}),"0.0%")'
_sg = lambda ref: f'IF({ref}<0,"少 ","多 ")&TEXT(ABS({ref}),"0.0%")'
_SP = '"+0.0%;-0.0%"'
RD["A1"] = RD["A1"].value + "；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；README 新增展示層與命題回覆兩段、HTML 改用個股 HTML 版面規格 v1.0；v0.4.1（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2（淨現金以 stub 期滾到評價日；β 敏感度 β_u ± 0.3；Sens 新增美元口徑折現）"
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.4 新增，原 A3、A4 與重點觀察各列保留給下游）").font = BOLD; r += 1
for t_ in (
    "命題：勝宏的 AI 營收由部署 GW、每 GW AI 高速 PCB 金額、勝宏份額與價格決定，但受產值產能限制（全產全銷）；2026 年大額擴產能讓產能擴大多少、擴產趕上需求後份額與價格守不守得住，以及現價隱含了什麼，分成三個問題。",
    "命題 1：擴產能帶來多少成長——2027–2029 年產能擴大時，勝宏的營收與 EPS 能成長多少。",
    "命題 2：份額與價格的風險——同業追趕使份額或價格回落時，FY2028 EPS 會少多少。",
    "命題 3：現價合不合理——以標準版 DCF（自由現金流折現）與 A 股同業倍數估出的每股價值，和現價相比是高還是低。",
    f'="重點 1："&IF(Val!B{_vup}>=0.25,"目標價比現價高四分之一以上",IF(Val!B{_vup}>0,"目標價高於現價，但不到買進門檻 25%","目標價低於現價"))&"，投資建議"&Val!B{_vrec}&"。DCF 與同業倍數法各半的加權目標價約 "&{_T(f"Val!B{_vt}", "0.00")}&" 元，比現價 "&{_T(f"Val!B{_vp}", "0.00")}&" 元"&{_hi(f"Val!B{_vup}")}&"；只看市場主流同業法（A 股同業前瞻本益比中位數 × 12 個月後的前瞻 EPS）約 "&{_T(f"Val!B{_vc0}", "0.00")}&" 元（"&{_hi(f"Val!B{_vup0}")}&"），進加權的是乘上勝宏長期相對同業倍數比 "&{_T(f"Val!B{_vrm}", "0.00")}&" 後的約 "&{_T(f"Val!B{_vc}", "0.00")}&" 元；標準版 DCF 約 "&{_T(f"Val!B{_vd}", "0.00")}&" 元。市場分析師平均目標價約 "&{_T(f"Val!B{_vcons}", "0.00")}&" 元。"',
    f'="重點 2：上檔來自 Comparable，"&IF(Val!B{_vd}>px,"DCF 也高於現價","DCF 低於現價，兩種方法方向相反")&"：加權上檔中 Comparable 那一半貢獻 "&TEXT((1-tp_w_dcf)*(Val!B{_vc}-px)/px,{_SP})&"、DCF 那一半貢獻 "&TEXT(tp_w_dcf*(Val!B{_vd}-px)/px,{_SP})&"。Comparable 內主要是倍數：同為「目前前瞻 12 個月」口徑，勝宏前瞻本益比約 "&{_T(f"Val!B{_row(V, '前瞻 P/E（stockanalysis')}", "0.0")}&" 倍，A 股同業中位數為 "&{_T(f"Val!B{_vmed}", "0.0")}&" 倍（A 股倍數含結構性溢價）；本模型 12 個月後前瞻 EPS（情境加權）約 "&{_T(f"Val!B{_v12e}", "0.00")}&" 元，比共識前瞻 EPS "&{_hi(f"Val!B{_vge}")}&"（時間窗不同）。"',
    f'="重點 3：產能與份額是最大變數。情境 A 的需求面 ÷ 產能上限 FY2027 為 "&{_T(_P("E", "A", "util"), "0%")}&IF({_P("E", "A", "util")}>=1,"（產能受限）","（未滿產）")&"。敏感度測試（以情境 A 為基準、一次改一個輸入）中，擴產延遲（"&Sens!B{_s_dly}&"）時 FY2027 EPS "&{_sg(f"Sens!G{_s_dly}")}&"；份額流失（"&Sens!B{_s_shl}&"）時 FY2028 EPS "&{_sg(f"Sens!L{_s_shl}")}&"；價格回落快時 FY2028 EPS "&{_sg(f"Sens!L{_s_ppl}")}&"。份額、價格與產能指數皆為假設；這些是測試案例，不是門檻。"',
    f'="重點 4：v0.4 起 DCF 為標準版（無槓桿自由現金流以 WACC 折現；新舊數字對照見 README 版本沿革）；v0.4.2 起淨現金改用 2026-09-30 資產負債表並以 stub 期（→ 12-31）滾到評價日（本模型沒有逐年資本支出排程，折舊、資本支出維持近三年占營收比例），DCF 目標價為 "&{_T(f"Val!B{_vd}", "0.00")}&" 元、加權目標價為 "&{_T(f"Val!B{_vt}", "0.00")}&" 元，投資建議維持"&Val!B{_vrec}&"。WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝中國 10 年期國債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 中國國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為 自算 CN PCB 產業 β（Blume 調整） 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"（＝中國 10 年期國債殖利率，低於 3% 上限）。終值現值占企業價值：情境 A "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"、B "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、C "&TEXT(Val!D{SDCF["tvsh"]},"0%")&IF(MAX(Val!B{SDCF["tvsh"]}:Val!D{SDCF["tvsh"]})>0.8,"（情境 "&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"超過 80%：該情境 DCF 價值主要來自明確期以後）","（三情境皆未超過 80%）")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍（情境 B）。DCF 參數中 β 與 ERP 對加權目標價的影響最大（以情境加權目標價為基準：β_u ∓ 0.3 時 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"；ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"）。美元口徑折現（Sens 案例：rf 改用美國 10 年期 "&TEXT(rf_us,"0.00%")&"，ke＝"&TEXT(rf_us,"0.00%")&"＋β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&"＋CRP "&TEXT(crp,"0.00%")&"）＝"&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，g＝MIN(3%, "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.0%")&"，其他不變）時加權目標價 "&TEXT(Sens!C{_tvs[0] + 9},"#,##0")&" 元（相對基準 "&TEXT(Sens!D{_tvs[0] + 9},"+0.0%;-0.0%")&"）；基準維持人民幣利率＋固定匯率。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上方三個命題）").font = BOLD; r += 1
for t_ in (
    f'="擴產能帶來多少成長？答：情境 A 的營收由 FY2026 約 "&{_T(_P("D", "A", "rev") + "*10", "#,##0")}&" 億元增至 FY2028 約 "&{_T(_P("F", "A", "rev") + "*10", "#,##0")}&" 億元（情境 B 約 "&{_T(_P("F", "B", "rev") + "*10", "#,##0")}&" 億、情境 C 約 "&{_T(_P("F", "C", "rev") + "*10", "#,##0")}&" 億）；EPS 由 FY2026 的 "&{_T(_P("D", "A", "eps"), "0.00")}&" 元到 FY2027 的 "&{_T(_P("E", "A", "eps"), "0.00")}&" 元、FY2028 的 "&{_T(_P("F", "A", "eps"), "0.00")}&" 元（情境 B "&{_T(_P("F", "B", "eps"), "0.00")}&"、情境 C "&{_T(_P("F", "C", "eps"), "0.00")}&"）。FY2027 三情境相同（顆數情境係數從 CY2028 起），且需求面大於產能，營收由產能指數（假設）決定。"',
    f'="份額與價格的風險？答：份額流失（"&Sens!B{_s_shl}&"）時 FY2028 EPS 比情境 A "&{_sg(f"Sens!L{_s_shl}")}&"、每 GW 金額成長取低值時 "&{_sg(f"Sens!L{_s_gw}")}&"、價格回落快時 "&{_sg(f"Sens!L{_s_ppl}")}&"（價格變動全部落在毛利）；加速器顆數最少的情境 C，FY2028 EPS "&{_T(_P("F", "C", "eps"), "0.00")}&" 元，比情境 A "&{_sg(f"Sens!L{_s_c}")}&"。份額相對值與價格指數為假設。"',
    f'="現價合不合理？答："&IF(Val!B{_vup}>=0.25,"依本模型偏低估","依本模型落在合理範圍偏低的一側")&"。現價 "&{_T(f"Val!B{_vp}", "0.00")}&" 元約為情境 A FY2027 EPS 的 "&{_T(f"Val!B{_vpe27}", "0.0")}&" 倍、FY2028 EPS 的 "&{_T(f"Val!B{_vpe28}", "0.0")}&" 倍；加權目標價約 "&{_T(f"Val!B{_vt}", "0.00")}&" 元（"&TEXT(Val!B{_vup},{_SP})&"），投資建議"&Val!B{_vrec}&"。標準版 DCF 約 "&{_T(f"Val!B{_vd}", "0.00")}&" 元、同業倍數法（市場主流約 "&{_T(f"Val!B{_vc0}", "0.00")}&" 元、相對倍數調整後約 "&{_T(f"Val!B{_vc}", "0.00")}&" 元）都高於現價；但 A 股同業倍數含結構性溢價，且本模型 FY2028 起的份額與價格（假設）若回落，兩種估值都會下修。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "HTML 輔助數字（展示層用；只引用 Val 頁）").font = BOLD; r += 1
RD.cell(r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(r, 2, f"=Val!B{_vc}/Val!B{_vp}-1").number_format = "0.0%"
# ---------------- v0.4.2（2026-11-06）：第三輪修正（合併前；r3_post.py，項目編號對照第三輪修正清單）----------------
import r3_post  # noqa: E402
R3 = dict(PX={"300476.SZ": 135.24, "002463.SZ": 85.95, "002916.SZ": 225.6, "688183.SS": 68.59, "002938.SZ": 52.5},
          OLD={("002463.SZ", "2026-10-22"): 106.96, ("002916.SZ", "2026-09-14"): 389.13, ("688183.SS", "2026-09-28"): 105.96, ("002938.SZ", "2026-09-18"): 89.88},
          px="300476.SZ", px_src="futunn、stockanalysis", fpe=("fpe", 183.48, "2026-10-23"),
          stub="含 stub 期的會計年度 FY2026 FCFF（PL FY2026 欄：EBIT × 淨利率係數＋營收 ×（折舊比例 − 資本支出比例）− 營運資金增加）× stub_frac")
r3_post.apply(wb, R3)
RD.cell(RD.max_row + 1, 1, 'v0.4.2（2026-11-06）：第三輪修正（合併前）。(1) 資產負債表改 2026-09-30（2026 年第三季度報告，2026-10-29 公告；中財網三季報資產負債表）：現金與交易性金融資產 188.1 億、借款 127.8 億、其他權益工具投資 33.4 億；stub 期改為 2026-10～12。(2) 期間股利 dps_tgt 0.39 → 1.99 元（依 2026-04 實發 FY2025 股利，第 10 項）。(3) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（現價 139.04 → 135.24；同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤；本公司前瞻 P/E 同法換算，共識前瞻 EPS 不變；並列參考的金像電、TTM 一併換算）。(4) HTML 情境驅動表依 In 頁「情境驅動對照」節標題取列並自檢；情境名稱、收斂法列名、上檔空間級距、stub 說明、g 上限列名、README 舊重點觀察改公式；工具字樣改「未取得」。')
RD["A1"] = RD["A1"].value + '；v0.4.2（2026-11-06）第三輪修正：資產負債表改 2026-09-30、期間股利校正、現價與同業報價統一為 2026-11-04 收盤、HTML 情境驅動表修正'
# ---------------- v0.4.3（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（px1105_post.py；工作單 px1105）----------------
import px1105_post  # noqa: E402
P5 = dict(ver="v0.4.3", px="300476.SZ", fpe='fpe',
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
px1113_post.apply(wb, dict(ver="v0.4.5", prev="v0.4.4", px="300476.SZ", fpe="fpe", d0="2026-11-05", refs=[("2368.TW", 15.24), ("TTMI", 8.0)]))
# v0.4.6（2026-11-21）：現價與同業報價改 2026-11-20 收盤（px1120_post.py；工作單 px1120；只換價格，公式與架構不改）
import px1120_post  # noqa: E402
px1120_post.apply(wb, dict(ver="v0.4.6", prev="v0.4.5", px="300476.SZ", fpe="fpe", d0="2026-11-13", refs=[("2368.TW", 18.1), ("TTMI", 9.5)]))
# v0.4.7（2026-12-07，Gemini G-A01 第 10 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.4.6', ver='v0.4.7', built="2026-12-07", note='依 2026 年第三季度報告原文更正（Gemini G-A01 第 10 批 victory_giant-02）——第三季營業費用 0.444（6.5% 假設）→ 0.596（前三季三費實績 − 上半年）；評價與下半年股數 0.98234 → 0.982785（9 月 30 日股本 982,784,813 股）；現金排除受限資金 0.202；12 個月內股利改 FY2025 總額 17.40 億 ÷ 評價用股數；情境 B 係數文字改讀現行值', short='第三季報原文更正第三季營業費用、股數、受限現金與股利（Gemini G-A01 第 10 批）'))
# 2026-12-20 文字修正（Gemini A02-victory_giant-01）：3Q26 已為實績、DCF 已改標準版 FCFF＋WACC、刪除 README 末兩列重複沿革；數值不變
def _g_vg(wb):
    n = 0
    RD, Qs, PLs = wb["README"], wb["Q"], wb["PL"]
    for c in RD["A"]:
        v = c.value
        if not isinstance(v, str): continue
        if v.startswith("校準：FY2026 ＝ 1H26 實績＋假設"):
            c.value = '="校準：FY2026 ＝ 1H26 實績＋3Q26 實績（2026-10-29 第三季度報告；第三季營業費用依前三季三費實績 − 上半年，v0.4.7）＋4Q26 假設（營收季增 "&TEXT(q4g,"0%")&"、毛利率 "&TEXT(q_gm,"0%")&"、營業費用率 "&TEXT(q_opx,"0.0%")&"）。不用券商數字（只在 Recon 對帳）。"'; n += 1
        elif v.startswith("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（股東現金流"):
            old = "DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，三情境權重 0.3／0.5／0.2）"
            assert old in v, v[:80]
            c.value = v.replace(old, "DCF 目標價（標準版：無槓桿自由現金流 FCFF＋WACC，FY2027–32 明確期＋永續，明細見 DCF 頁；三情境權重 0.3／0.5／0.2）"); n += 1
    # 沿革重複列（v0.4.7 兩列、v0.4.5 兩列）：同一版號前綴只留最長的一列，其餘刪除（html.json 讀 A63，保留的 v0.4.7 列即 A63）
    import re as _re
    rows = [(r, RD.cell(r, 1).value) for r in range(1, RD.max_row + 1)]
    pref = {}
    for r, v in rows:
        m = _re.match(r"(v0\.4\.\d+（\d{4}-\d{2}-\d{2}）)", v) if isinstance(v, str) else None
        if m: pref.setdefault(m.group(1), []).append((r, v))
    drop = []
    for k, lst in pref.items():
        if len(lst) > 1:
            keep = max(lst, key=lambda t: (len(t[1]), -t[0]))[0]
            drop += [r for r, _ in lst if r != keep]
    for r in sorted(drop, reverse=True):
        RD.delete_rows(r); n += 1
    a2 = Qs["A2"].value
    old = "FY2026 錨點＝1H26 實績＋3Q、4Q 假設（營收季增、毛利率、營業費用率、營業外、淨利 ÷ 稅前）。"
    assert a2.startswith(old)
    a2 = "FY2026 錨點＝1H26 實績＋3Q26 實績＋4Q 假設（營收季增、毛利率、營業費用率、營業外、淨利 ÷ 稅前）。" + a2[len(old):]
    a2 = a2.replace("營業費用仍以 6.5% 推估", "營業費用當時仍以 6.5% 推估（v0.4.7 起改用前三季三費實績 − 上半年）")
    Qs["A2"].value = a2; n += 1
    old = "FY2026 錨點（1H26 實績＋3Q、4Q 假設）"
    assert old in PLs["A1"].value
    PLs["A1"].value = PLs["A1"].value.replace(old, "FY2026 錨點（1H26 與 3Q26 實績＋4Q 假設）"); n += 1
    return n
print("g_vg:", _g_vg(wb))
# v0.5（2026-12-25）：資本支出改由產能路徑推得、第四季費用率、期中分紅、營業外列；敏感度補營運主因（v05_post.py、sens.json）
import v05_post as _v05; print(_v05.apply(wb))
print(_vn.apply(wb, prev='v0.4.7', ver='v0.5', built="2026-12-25", note='資本支出不再用 FY2023–25 平均占營收 16.7%，改由本模型同一份產能計畫推得（維持性支出＋每增加 1 元年產能約 0.74 元；FY2026 用前三季實績 117.24 億＋第四季 39.1 億）；第四季營業費用率 6.5% → 8.0%；扣除已宣告的前三季分紅 9.83 億；損益表補 FY2026 營業外列；Sens 補營運主因；Val 0.8 節列出兩種估值方法各自的評等；4 家同業的預估獲利換成第三季財報後的共識（data/inputs/peers.csv）；目標時點由股價日自動算（In 頁「目標時點」）；保守情境 2029 年顆數係數 0.60 → 0.51（讀上游）', short='資本支出改與產能計畫一致、同業換成第三季財報後共識、第四季費用率與已宣告分紅更正'))
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "victory_giant")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("VG_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE,
               "UNOTE": UNOTE, "T": T, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0, "block_end": block_end},
              open(os.environ["VG_ROWMAP"], "w"), ensure_ascii=False, indent=1)
