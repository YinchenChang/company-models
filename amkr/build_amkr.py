# Amkor Technology（AMKR）收支與估值模型 v0.2.1（AI 半導體 Project：封測次產業）
# 用法：python3 amkr/build_amkr.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：百萬美元（US$M）；EPS：美元（稀釋）。
# 口徑：歸屬母公司淨利（GAAP）。結構比照 quanta/build_quanta.py：README、In、Q、Units、PL、Val、Recon、Sens、Sources。
# 加速器顆數、情境係數與 CoWoS 片數口徑唯讀取自 tsmc/dist；AI IT 資本支出取自 markets/network/dist；每 GW IT 資本支出取自 markets/chip_bridge/dist。
import sys, os, glob
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import valuation_rule as VR
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組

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
TSMC_F = only("tsmc/dist/*.xlsx"); NET_F = only("markets/network/dist/*.xlsx"); BR_F = only("markets/chip_bridge/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
tw = openpyxl.load_workbook(TSMC_F, data_only=True)
TS = {}
for r in tw["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith("u_") or str(k).startswith("g29_") or str(k).startswith("um") or k == "osat"):
        TS[k] = (r[4].value, r[0].row)
PLATS = ("bw", "rb", "ru", "hp", "amd", "tpu", "trn", "oth")
assert all(f"u_{p}_{y}" in TS for p in PLATS for y in (26, 27, 28)) and all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()
UNITS = {y: sum(TS[f"u_{p}_{y}"][0] for p in PLATS) for y in (26, 27, 28)}
# v0.4.7（Gemini G-A01 第 15 批 A01-amkr-02）：情境 B 顆數係數的說明文字改讀 um28_B／um29_B（tsmc 成品 In 頁＝Siliconomics SIF_UnitsCoef_Base；原寫死 ×0.8／0.85）
UMB_T = f"CY2028 顆數 ×{TS['um28_B'][0]:.3f}、CY2029 ×{TS['um29_B'][0]:.3f}"
UMC_T = f"顆數 ×{TS['um28_C'][0]:g}" if TS["um28_C"][0] == TS["um29_C"][0] else f"CY2028 顆數 ×{TS['um28_C'][0]:.3f}、CY2029 ×{TS['um29_C'][0]:.3f}"
UNITS[29] = sum(TS[f"u_{p}_28"][0] * (1 + TS[f"g29_{p}"][0]) for p in PLATS)
U_SRC = f"{rel(TSMC_F)}｜In!E{TS['u_bw_26'][1]}:E{TS['g29_oth'][1]}（八類加速器加總；2029＝2028 × (1＋各類 2029 成長)，與台積電模型 CoWoS 頁同口徑）"
CW = {}
for r in tw["CoWoS"].iter_rows(min_row=4, max_row=30):
    lab = str(r[0].value or "").strip()
    if lab in ("需求合計", "其他 CoWoS 用途", "需求 ÷ 可用產能"):
        CW[lab] = ([r[1 + j].value for j in range(4)], f"{rel(TSMC_F)}｜CoWoS!B{r[0].row}:E{r[0].row}")
assert len(CW) == 3, CW.keys()
WPU = {y: (CW["需求合計"][0][j] - CW["其他 CoWoS 用途"][0][j]) / UNITS[y] for j, y in enumerate((26, 27, 28, 29))}
AREA = {y: WPU[y] / WPU[26] for y in WPU}
ITC = None
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    if r[0].value == "AI IT 資本支出（加速器 × 每顆 IT capex）":
        ITC = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert ITC and all(v is not None for v in ITC[0]), ITC
CAPIT = None
for r in openpyxl.load_workbook(BR_F, data_only=True)["In"].iter_rows(min_row=4):
    if r[0].value == "capit":
        CAPIT = (r[4].value, r[7].value, f"{rel(BR_F)}｜In!E{r[0].row}（GB300）、H{r[0].row}（VR200）")
assert CAPIT, "capit"

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：百萬美元（US$M）；顆數：百萬顆；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間，不當點估計（放情境或 Sens）。SemiAnalysis 未使用。公司原文＝SEC 8-K 新聞稿、10-K、投資人日簡報；法說內容經 Motley Fool 逐字稿與 MarketBeat 摘要；公司指引與目標為 Interested-party；券商與資料商為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
PR2Q = "https://www.sec.gov/Archives/edgar/data/0001047127/000104712726000043/amkr6302026erex-991.htm"
PR4Q = "https://www.sec.gov/Archives/edgar/data/1047127/000104712726000007/amkr123125erex-991.htm"
K10 = "https://www.sec.gov/Archives/edgar/data/1047127/000104712726000014/amkr-20251231.htm"
IDAY = "https://www.sec.gov/Archives/edgar/data/0001047127/000104712726000036/ex-991amkorinvestorprese.htm"
FOOL4Q = "https://www.fool.com/earnings/call-transcripts/2026/02/09/amkor-amkr-q4-2025-earnings-call-transcript/"
FOOL1Q = "https://www.fool.com/earnings/call-transcripts/2026/04/27/amkor-amkr-q1-2026-earnings-call-transcript/"
MB2Q = "https://www.marketbeat.com/instant-alerts/amkor-technology-q2-earnings-call-highlights-2026-07-27/"
PR3 = "Amkor 3Q26 新聞稿（SEC 8-K Ex.99.1，2026-10-26）"
SA = "https://stockanalysis.com/stocks/amkr/"
# v0.4（2026-11-05）：標準版 DCF（FCFF＋WACC）參數（tools/fcff_dcf.in_rows）。資產負債 2026-09-30（stockanalysis 轉載公司 10-Q）
SABS = "stockanalysis.com Amkor 季度資產負債表（https://stockanalysis.com/stocks/amkr/financials/balance-sheet/?p=quarterly；2026-09-30 欄；轉載公司 10-Q；2026-11-05 讀取）"
SACF = "stockanalysis.com Amkor 年度現金流量表（https://stockanalysis.com/stocks/amkr/financials/cash-flow-statement/；2026-11-05 讀取）"
REV3 = "營收 FY2023 6,503.0、FY2024 6,317.6、FY2025 6,708.0（US$M；公司 10-K）"
DCF_P = dict(
    date="2026-12-31（同 v0.3 DCF 基準日）", ccy="US$", amt="US$M", shu="百萬股",
    rf=(0.0500, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；與 NVIDIA 模型同一來源）",
        "FRED DGS10（同一序列）；2026-10-23（v0.4.2 起股價日為 2026-11-04、v0.4.3 起為 2026-11-05，殖利率未更新）", "無風險利率（美國 10 年期公債殖利率，2026-10-23）"),
    beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：封測 同業 6 家中位數（3711 6239 8150 6257 2449 AMKR；Yahoo Finance 月報酬 2021-11～2026-10，各自對本地大盤迴歸，Hamada 去槓桿、現金修正）；Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E）；Andy 2026-11-05 21:21）",
                    "Sens 低／高（Analogy；v0.4.1 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；組別由 US 半導體改為封測（第二輪修正新增組）；個股迴歸 β 未取得"),
    stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=SABS + "；" + PR3,
              div=(0, "Verified", PR3 + "：第三季股利每股 0.08352 美元已於 2026-09-22 發放（資產負債表日前）；第四季股利截至 2026-11-05 尚未宣告（往年 11 月宣告）", "未扣買回：第三季買回約 3,200 萬美元為已執行金額，第四季無已宣告金額")),
    kd=("=rf+0.01", "Assumed", "美國 10 年期公債＋信用利差 1%（Amkor 評等 BB 級；Assumed）", "債務占資本約 20%"),
    tax_w=("=tax", "Derived", "＝In 頁 tax（FY2027 起有效稅率 20%；公司規劃）", "NOPAT 用同一稅率"),
    debt=(2495.821, "Verified", "Amkor 10-Q（2026-09-30）附註 11 Debt：債務本金合計 2,495.821（US$M；含 2031 年到期 0% 可轉債 1,150、Term A 貸款 490.625、子公司借款等；規格 3a 債務用本金）", "帳面 2,467.235＝本金 − 未攤銷折價與遞延發行成本 28.586；v0.4.6 以前用 stockanalysis Total Debt 2,712.0 − 租賃 245.04＝2,466.96（帳面口徑；Gemini G-A01 第 15 批 A01-amkr-01）。不含租賃"),
    lease=(245.04, "Verified", SABS + "：租賃負債流動 65.12＋非流動 179.92（US$M）", "—"),
    cash=(2376.18, "Verified", SABS + "：現金及約當現金 1,603＋短期投資 773.18（US$M）", "—"),
    inv=(0, "Verified", SABS + "：長期投資未列", "—"),
    mi=(36.53, "Verified", SABS + "：非控制權益 36.53（US$M）", "以帳面扣除"),
    dps=("=81.95/247.8", "Assumed", SACF + "：FY2025 發放現金股利 81.95（US$M）÷ 247.8 百萬股 ≈ 每股 0.33 美元（每季約 0.083）", "評價日到 2027-12-31 之間假設四季、金額不變（Assumed）"),
    sh=("=a26_sh", "Derived", "＝Q 頁 FY2026 稀釋股數（百萬股）", "—"),
    fc_da=(None, "=AVERAGE(631.51/6503,594.66/6317.6,642.01/6708)", None, "Derived",
           SACF + "：折舊攤銷 FY2023 631.51、FY2024 594.66、FY2025 642.01（US$M）；" + REV3 + "；比例 9.7%、9.4%、9.6%，平均 9.6%", "對照用：DCF 的 FY2027–29 折舊直接取推導區塊（本業＋亞利桑那）"),
    fc_da_ss=(0, "Derived", "＝情境 B FY2029 折舊 ÷ 營收（PL 推導區塊；建置時連結）", "FY2030 起由各情境 FY2029 線性收斂到本值，FY2032 達到"),
    fc_cx=(None, "=AVERAGE(749.47/6503,743.8/6317.6,904.61/6708)", None, "Derived",
           SACF + "：資本支出 FY2023 749.47、FY2024 743.80、FY2025 904.61（US$M）；比例 11.5%、11.8%、13.5%，平均 12.3%", "對照用：DCF 的 FY2027–29 資本支出取推導區塊（本業 capi 14% × 本業營收＋亞利桑那 FY2027）；Sens 用 fc_cx_d ±1pt"),
    fc_cx_ss=("=MAX(fc_da_ss*(1+g_tv),(capi+fc_da_ss*(1+g_tv))/2)", "Assumed", "FY2030 起由 FY2029 線性收斂，FY2032 達到：capi（本業資本支出率）與維持水準（折舊 ×（1＋g））的中點，下限為維持水準", "Andy 可改"),
    fc_wc=(0.05, "=AVERAGE((1149+393.13-754.45)/6503,(1055+310.91-712.89)/6317.6,(1355+437.8-912.77)/6708)", 0.20, "Derived",
           "近三年年底營運資金 ÷ 營收平均：營運資金＝應收帳款＋存貨 − 應付帳款（stockanalysis 年度資產負債表；FY2023 1,149＋393.13 − 754.45、FY2024 1,055＋310.91 − 712.89、FY2025 1,355＋437.80 − 912.77，US$M）；" + REV3,
           "比例 12.1%、10.3%、13.1%；Sens 低／高 5%／20%（Assumed）"))
DCF_NCBS = ("1603+773.18-2495.821-245.04-36.53", "2026-09-30 資產負債表（US$M；stockanalysis 轉載，債務改 10-Q 附註 11 本金）：現金 1,603＋短期投資 773.18 − 債務本金 2,495.821 − 租賃 245.04 − 非控制權益 36.53")

sec("A. AI 加速器顆數、封裝面積與部署規模（讀 tsmc、markets/network、markets/chip_bridge 成品；唯讀，不自行重估）")
for y in (26, 27, 28, 29):
    inp(f"units_{y}", f"AI 加速器顆數 20{y}（情境 A（原始顆數））", "百萬顆", None, round(UNITS[y], 6), None, "Derived", U_SRC if y == 26 else "同上",
        "NVIDIA、AMD、Google TPU、AWS Trainium、其他 ASIC 合計；台積電模型讀 markets/memory 的同一份顆數" if y == 26 else "同上")
for s in SC:
    for y in (28, 29):
        inp(f"um{y}_{s}", f"情境 {s}：20{y} 顆數 ÷ 基準", "x", None, TS[f"um{y}_{s}"][0], None, "Assumed", f"{rel(TSMC_F)}｜In!E{TS[f'um{y}_{s}'][1]}",
            "A＝原始顆數；B＝AI 資本支出消化；C＝明顯下修（與台積電、廣達、NVIDIA 模型相同）" if (s == "A" and y == 28) else "同上")
for y in (26, 27, 28, 29):
    inp(f"ar_{y}", f"封裝面積指數 20{y}（加速器用 CoWoS 片數 ÷ 顆數，2026＝1）", "x", None, round(AREA[y], 6), None, "Derived",
        f"{CW['需求合計'][1]} 減 {CW['其他 CoWoS 用途'][1]}，除以顆數" if y == 26 else "同上",
        "每片封裝數下降＝單顆封裝面積變大（Rubin、Rubin Ultra）；台積電模型的每片封裝數為 Derived／Assumed" if y == 26 else "同上")
inp("cow_util27", "台積電 CoWoS 需求 ÷ 可用產能 2027（Recon 用）", "%", None, CW["需求 ÷ 可用產能"][0][1], None, "Derived", CW["需求 ÷ 可用產能"][1], "台積電模型：可用產能＝台積電產能 ×（1＋委外補充）")
inp("osat_ts", "台積電模型：委外封測補充產能 ÷ 台積電（Recon 用）", "%", None, TS["osat"][0], None, "Assumed", f"{rel(TSMC_F)}｜In!E{TS['osat'][1]}", "台積電模型的全流程委外口徑；本模型的委外比例為後段（oS、測試）口徑，兩者不同")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}（Recon 用：部署 GW）", "US$B", None, ITC[0][j], None, "Derived", ITC[1] if j == 0 else "同上", "加速器顆數 × 每顆 IT capex" if j == 0 else "同上")
inp("capit_gb", "每 GW IT 資本支出（GB300；2026 用）", "US$B", None, CAPIT[0], None, "Derived", CAPIT[2], "Tokenomics v20.1 IF_CapexIT（經橋接表；唯讀）")
inp("capit_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, CAPIT[1], None, "Derived", CAPIT[2], "同上")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合每 GW IT 資本支出用）", "%", *SIL.vals("vr26"), "Interested-party", SIL.V["vr26"]["src"], "Siliconomics In 頁 M11（v0.4 起；CF22：與台達電、廣達等同一混合口徑）")
inp("tam_gw", "OSAT 先進封裝可服務市場 ÷ 每 GW 部署（Recon 用）", "US$B/GW", None, 0.5, None, "Interested-party", IDAY + "：約 US$0.5B／GW installed（公司投資人日 2026-05-21）", "第二來源：未找到")

sec("B. AI 先進封裝（2.5D、HDFO、AI 測試）：營收＝顆數 × 後段委外比例 × Amkor 份額 × 每顆封測金額（FY2026 以公司「三倍」說法校準）")
inp("tri", "FY2026 AI 先進封裝營收 ÷ FY2025（公司：約三倍）", "x", 2.5, 3.0, 3.2, "Interested-party", FOOL1Q + "：Advanced AI packaging revenue still on track to triple in 2026（1Q26 法說）", FOOL4Q + "：2.5D and HDFO … nearly triple over the course of this year（4Q25 法說）；低＝供應受限時")
inp("g_pc26", "FY2026 非 AI 運算（PC、儲存、基礎設施）年增", "%", -0.10, -0.03, 0.05, "Assumed", "公司：PC／筆電疲弱（1Q26、4Q25 法說）；運算成長由資料中心帶動", "非 AI 運算金額未揭露：未找到")
for y, v, lo, hi in ((26, 0.50, 0.40, 0.60), (27, 0.55, 0.45, 0.65), (28, 0.60, 0.45, 0.70), (29, 0.60, 0.45, 0.75)):
    inp(f"out_{y}", f"AI 加速器後段（oS、測試）委外比例 20{y}", "%", lo if lo is not None else None, v, hi, "Assumed",
        "台積電 CoWoS 2027 需求 ÷ 產能約 96%（台積電模型）；台積電與 Amkor 十年合作（2026-06-16）、NVIDIA 與 Amkor 多年合作 US$1.5B（2026-07-23）" if y == 26 else "同上",
        "FY2026 只影響拆分（每顆金額由校準吸收）；FY2027 起的相對變化才影響營收；委外比例的量化：未找到" if y == 26 else "Rubin 世代 CoWoS 緊、美國產能需求 → 委外上升（Assumed）")
for y, v, lo, hi in ((26, 0.35, 0.28, 0.40), (27, 0.35, 0.28, 0.40), (28, 0.37, 0.28, 0.45), (29, 0.38, 0.28, 0.45)):
    inp(f"sh_{y}", f"Amkor 占委外後段的份額 20{y}", "%", lo, v, hi, "Assumed",
        "Amkor 為全球第二大封測廠；競爭者日月光（含矽品）、京元電（測試）" if y == 26 else "同上",
        "份額的量化：未找到（日月光模型待 10-29 法說後建立）；FY2026 只影響拆分" if y == 26 else "NVIDIA 合作與美國產能（Assumed）")
inp("el", "每顆封測金額對封裝面積的彈性", "x", 0.3, 0.5, 1.0, "Assumed", "封裝面積大 → 基板上封裝、測試時間與良率成本上升；後段金額不與面積等比例", "第二來源：未找到")

sec("C. 其他終端市場成長（FY2027–FY2029）")
for s, a, b, lo, hi, txt in (("A", 0.03, 0.04, -0.02, 0.06, "Apple 新機與高階組合；SiP 移轉越南後回到正常季節性"),
                              ("B", 0.0, 0.03, -0.05, 0.04, "通訊逆風延續到 1H27（公司：一項逆風到 4Q 與明年上半年）"),
                              ("C", -0.06, 0.0, -0.12, 0.02, "Apple 分散封測供應或自行轉移（客戶集中風險）")):
    inp(f"g_cm27_{s}", f"通訊年增 FY2027（情境 {s}）", "%", lo, a, hi, "Assumed", txt, "Apple 占 FY2025 營收 29.8%、Qualcomm 11.1%（10-K）；投資人日通訊 2025–30 CAGR 約 4%" if s == "A" else "同上")
    inp(f"g_cmL_{s}", f"通訊年增 FY2028–29（情境 {s}）", "%", lo, b, hi, "Assumed", "同上", "同上")
inp("g_au", "車用與工業年增 FY2027–29", "%", 0.04, 0.10, 0.14, "Interested-party", IDAY + "：車用與工業 2025–30 CAGR 約 10%（公司）", "公司：ADAS 與資訊娛樂帶動先進車用強勁成長（1Q26、2Q26 法說）")
inp("g_cs", "消費年增 FY2027–29", "%", -0.03, 0.03, 0.06, "Interested-party", IDAY + "：消費 2025–30 CAGR 約 3%（公司）", "第二來源：未找到")
inp("g_pc", "非 AI 運算年增 FY2027–29", "%", -0.05, 0.03, 0.06, "Assumed", "投資人日：運算 2025–30 CAGR 約 24%（含 AI；公司）", "非 AI 運算拆分：未找到")

sec("D. 亞利桑那廠（Peoria；第一期約 US$3.5B，2027 完工、2028 投產；第二期不在本模型）")
for s, a, b in (("A", 150, 500), ("B", 100, 400), ("C", 50, 250)):
    inp(f"az_rev28_{s}", f"亞利桑那廠營收 FY2028（情境 {s}）", "US$M", None, a, None, "Assumed", IDAY + "：第一期滿載約 US$1B 營收、2029 損益兩平、2030 滿載（公司）" if s == "A" else "同上",
        FOOL1Q + "：meaningful revenue by late 2029、full impact by 2030（1Q26 法說）" if s == "A" else "同上")
    inp(f"az_rev29_{s}", f"亞利桑那廠營收 FY2029（情境 {s}）", "US$M", None, b, None, "Assumed", "同上", "同上")
inp("az_cm", "亞利桑那廠現金邊際貢獻率（營收 − 變動現金成本）", "%", 0.45, 0.55, 0.60, "Assumed", "公司：滿載毛利率 30% 以上（投資人日）；以本參數與固定成本、折舊推得滿載毛利率約 30%", "第二來源：未找到")
for y, v, lo, hi in ((27, 120, 80, 170), (28, 100, 70, 150), (29, 100, 70, 150)):
    inp(f"az_fix{y}", f"亞利桑那廠固定現金成本（啟動、人力）FY20{y}", "US$M", lo, v, hi, "Assumed",
        FOOL1Q + "：啟動成本自 2027 起稀釋營業利益率約 1–2%，2028 改善（1Q26 法說）" if y == 27 else "同上",
        "MarketBeat 2Q26 摘要：Q3 之後毛利率承受美國低稼動產能（含亞利桑那折舊）負擔" if y == 27 else "同上")
inp("az_capex1", "亞利桑那第一期投資", "US$M", 3000, 3500, 4000, "Interested-party", FOOL4Q + "：Phase One（約 US$7B 美國計畫的一半）施工中（4Q25 法說）", "第二期擴大至合計約 US$12B（公司 2026-09-08），2027 年底動工、2029 年底完工，不在本模型")
inp("az_inc", "政府補助與投資抵減 ÷ 投資（降低折舊基礎）", "%", 0.20, 0.35, 0.40, "Interested-party", FOOL1Q + "：CHIPS 補助約 US$400M＋35% 投資抵減，合計約 US$2.8B 對應 US$7B（1Q26 法說）", IDAY + "：投資抵減約 US$2B、CHIPS 約 US$400M；會計上是否抵減資產成本：未找到（Assumed）")
inp("az_life", "亞利桑那資產平均折舊年限（廠房與設備混合）", "年", 8, 12, 15, "Assumed", "10-K：測試設備年限 2024 年起由 5 年延長為 7 年（投資人日附錄）；廠房年限較長", "混合年限：未找到")
inp("az_svc28", "FY2028 折舊期間占比（2028 年初投產）", "x", 0.25, 0.5, 0.75, "Assumed", "公司：2027 完工、2028 投產（投資人日）", "—")

sec("E. 毛利率、折舊、營業費用與淨利（FY2027 起）")
inp("ft", "本業現金毛利增量 ÷ 營收增量（現金流通率）", "%", 0.40, 0.45, 0.58, "Derived", "FY2025→FY2026 實測 0.579（Q 頁）；2026 下半年年化的現金毛利已比 2026 全年高約 203 百萬美元、營收高約 358（增量比 0.57），之後的增量用原假設 0.40，兩段合併後 FY2028–29 約 0.45（v0.5 由 0.40 改）；低案＝原假設，高案＝FY2026 實測", FOOL4Q + "：公司預期 2026 年增量流通率約 30%（含折舊、扣除資產出售）")
inp("capi", "本業資本支出 ÷ 本業營收（FY2027 起，不含亞利桑那）", "%", 0.10, 0.14, 0.18, "Assumed", "FY2025 資本支出 904.6 ÷ 營收 6,708＝13.5%（公司）", "2026 年 30–35% 用於 HDFO、測試與先進封裝產能（公司）")
inp("cap_m26", "FY2026 本業資本支出（不含亞利桑那）", "US$M", 900, 1200, 1500, "Assumed", PR2Q + "：FY2026 資本支出約 US$2.5–3.0B（公司）；65–70% 為廠房（含亞利桑那、韓國松島）", "亞利桑那 2026 年支出：未找到")
inp("life", "本業資產平均折舊年限（新增資本支出）", "年", 5, 7, 9, "Interested-party", IDAY + "：測試設備年限 7 年（2024 年起）", "其他設備年限：未找到")
inp("phi", "營業費用成長對營收成長的彈性（FY2027 起）", "x", 0.3, 0.5, 1.0, "Assumed", "FY2026 實測見 Q 頁（含激勵費用上升，偏高）", "營業費用率 FY2025 7.0% → 2Q26 6.3%（扣除不動產處分利益前）")
inp("opx_gain", "2Q26 不動產處分利益（從營業費用扣除；FY2027 基期加回）", "US$M", None, 21, None, "Interested-party", MB2Q + "：營業費用 119 含 21 不動產處分利益（2Q26 法說）", FOOL1Q + "：2Q26 指引含約 20 處分利益")
for y, v in ((27, -20), (28, -40), (29, -60)):
    inp(f"nonop{y}", f"營業外淨額（其他收益 − 利息費用）FY20{y}", "US$M", v - 40, v, v + 40, "Assumed",
        "FY2025 −22.7、1H26 −0.7（公司）；2026-05 發行 US$1.15B 零息可轉債（公司）" if y == 27 else "同上",
        "亞利桑那第二期動工後現金下降、負債上升（Assumed）" if y == 27 else "同上")
inp("tax", "有效稅率（FY2027 起）", "%", 0.15, 0.20, 0.25, "Interested-party", IDAY + "：規劃稅率 20%（公司）", FOOL1Q + "：全年假設 20%；1Q26 12.8%、2Q26 14%（含一次性利益）")
inp("nci", "非控制權益（每年）", "US$M", None, 3, None, "Derived", "FY2025 2.3、1H26 1.7（公司損益表推得）", "—")
inp("sh_g", "稀釋股數年變動", "%", -0.01, 0.0, 0.01, "Assumed", "FY2025 248.5 → 2Q26 250.0 百萬股（公司）；買回授權 US$300M（投資人日）", "零息可轉債的轉換稀釋：轉換價未找到")

sec("F. FY2026 錨點（1–3Q26 實績＋4Q26 公司指引與法說）")
for k, nm, v, lo, hi, s1 in (("g3_cm", "通訊", "=Q!E5/Q!D5-1", None, None, "high-single-digit 季減"), ("g3_cp", "運算", "=Q!E6/Q!D6-1", None, None, "近 30% 季增（AI 資料中心、HDFO 資料中心 CPU）"),
                             ("g3_au", "車用與工業", "=Q!E7/Q!D7-1", None, None, "mid-single-digit 季增"), ("g3_cs", "消費", "=Q!E8/Q!D8-1", None, None, "mid-teens 季增")):
    inp(k, f"3Q26 {nm}季增（實績；終端市場占比 × 營收）", "%", lo, v, hi, "Derived", PR3 + "：終端市場占比 通訊 37%、運算 26%、車用與工業 22%、消費 15%；2Q26 法說原說法：" + s1, "Benzinga 2026-07-28 同（運算近 30%、通訊 high-single-digit 季減）" if k in ("g3_cm", "g3_cp") else "第二來源：未找到")
inp("q3_gm", "3Q26 毛利率（實績）", "%", None, "=Q!E10", None, "Derived", PR3 + "：毛利 363.5、毛利率 18.3%（指引 18.5–19.5%）", "—")
inp("q3_opx", "3Q26 營業費用（實績＝毛利 − 營業利益）", "US$M", None, "=Q!E11", None, "Derived", PR3 + "：營業利益 224.7", "指引約 140（2Q26 法說）")
for k, nm, v, lo, hi in (("q4_cm", "通訊", -0.08, -0.15, 0.0), ("q4_cp", "運算", 0.12, 0.10, 0.14), ("q4_au", "車用與工業", 0.0, -0.03, 0.05), ("q4_cs", "消費", -0.15, -0.17, -0.13)):
    inp(k, f"4Q26 {nm}季增", "%", lo, v, hi, "Interested-party", {"q4_cm": "3Q26 法說：通訊季減高個位數；四市場合計對 3Q26 新聞稿的 4Q26 營收指引 1,900–2,000（中點 1,950）", "q4_cp": "3Q26 法說：運算季增低雙位數（原為本模型假設 +5%，v0.5 改用公司說法）", "q4_au": "由總額指引反推：其餘三個市場照公司說法、合計貼近指引中點，故持平", "q4_cs": "3Q26 法說：消費季減十五％左右（原為本模型假設 −5%，v0.5 改用公司說法）"}[k] + "：https://www.zacks.com/stock/news/3015520/amkor-q3-earnings-call-highlights-ai-growth-and-capacity-expansion（3Q26 法說重點）",
        "通訊：公司稱一項逆風延續到 4Q 與明年上半年（2Q26 法說），低於 4Q 正常季節性" if k == "q4_cm" else "—")
inp("q4_gm", "4Q26 毛利率", "%", 0.175, 0.185, 0.195, "Assumed", "3Q26 指引中點 19%；公司稱 3Q 之後毛利率看稼動與組合，並承受美國產能低稼動負擔（2Q26 法說）", "—")
inp("q4_opx", "4Q26 營業費用", "US$M", 130, 140, 150, "Assumed", "同 3Q26 指引", "—")
inp("q_nonop", "3Q、4Q26 營業外淨額（每季）", "US$M", -10, 0, 10, "Assumed", "1Q26 −4.0、2Q26 +3.3（公司）", "—")
inp("q_tax", "3Q、4Q26 有效稅率", "%", 0.15, 0.20, 0.22, "Interested-party", "公司全年規劃 20%（1Q26 法說）", "3Q26 指引淨利 180–205 與營業利益推得約 20%")
inp("q_nci", "3Q、4Q26 非控制權益（每季）", "US$M", None, 1.0, None, "Derived", "1Q26 0.6、2Q26 1.1（公司損益表推得）", "—")
inp("q_sh", "3Q、4Q26 稀釋股數", "百萬股", None, 250.0, None, "Derived", "3Q26 指引淨利 180–205 ÷ EPS 0.72–0.82 ≈ 250（公司）", "2Q26 249.978（公司）")
inp("q_da3", "3Q26 折舊攤提（實績）", "US$M", None, 186.6, None, "Verified", "SEC 申報資料（10-Q，2026-09-30）：單季折舊攤提 186.6", "前版 190 為假設")
inp("q_da4", "4Q26 折舊攤提", "US$M", 185, 200, 215, "Assumed", "同上", "—")
inp("gain25", "4Q25 毛利中的資產出售利益（一次性）", "US$M", None, 30, None, "Interested-party", FOOL4Q + "：4Q25 毛利率 16.7% 含約 US$30M 資產出售（4Q25 法說）", "Futurum 2026-02 同")

sec("G. 公司指引與長期目標、共識（只作 Recon 對帳，不作校準）")
inp("g3_rev", "3Q26 營收指引（1,950–2,050 中點）", "US$M", 1950, 2000, 2050, "Interested-party", PR2Q, "MarketBeat 2Q26 摘要同")
inp("g3_ni", "3Q26 淨利指引（180–205 中點）", "US$M", 180, 192.5, 205, "Interested-party", PR2Q, "—")
inp("g3_eps", "3Q26 EPS 指引（0.72–0.82 中點）", "US$", 0.72, 0.77, 0.82, "Interested-party", PR2Q, "—")
inp("capex26", "FY2026 資本支出指引（3Q26 更新為約 2.5B）", "US$M", 2400, 2500, 2750, "Interested-party", PR3 + "：Full year 2026 capital expenditures updated to approximately $2.5 billion", PR2Q + "：原指引 2.5–3.0B（中點 2,750，v0.4.1 取值）")
inp("capex26_9m", "1–3Q26 資本支出（Payments for property, plant and equipment）", "US$M", None, 1236.806, None, "Verified", PR3 + "：現金流量表 nine months ended 2026-09-30 購置不動產、廠房及設備 1,236,806（千美元）", "stub 期 4Q26 資本支出＝capex26 − 本值（v0.4.2）")
inp("t28_rev", "公司 2028 營收目標（±US$0.5B）", "US$M", 8500, 9000, 9500, "Interested-party", IDAY + "（投資人日 2026-05-21）", "第二來源：未找到")
inp("t28_gm", "公司 2028 毛利率目標（±1 個百分點）", "%", 0.165, 0.175, 0.185, "Interested-party", IDAY, "—")
inp("t28_eps", "公司 2028 EPS 目標（±0.25）", "US$", 2.25, 2.50, 2.75, "Interested-party", IDAY, "含亞利桑那第一期；不含第二期")
inp("t30_rev", "公司 2030 營收目標（約 11B 以上）", "US$M", None, 11000, None, "Interested-party", IDAY, "—")
inp("t30_gm", "公司 2030 毛利率目標（約 22% 以上）", "%", None, 0.22, None, "Interested-party", IDAY, "—")
inp("t30_eps", "公司 2030 EPS 目標（約 5 以上）", "US$", None, 5.0, None, "Interested-party", IDAY, "—")
inp("cons_rev26", "共識營收 FY2026", "US$M", 7500, 7670, 8000, "Interested-party", "stockanalysis.com（11 位分析師；2026-10-23 擷取）", "tickflow 2026-10-24：7.47B（7 位）")
inp("cons_eps26", "共識 EPS FY2026（non-GAAP）", "US$", 2.45, 2.57, 2.73, "Interested-party", "stockanalysis.com（11 位；2026-10-23）", "MarketBeat：2.60（年度標示不明）")
inp("cons_eps27", "共識 EPS FY2027", "US$", None, 2.72, None, "Interested-party", "MarketBeat：明年 2.72（頁面未明確標示年度；單一來源）", "stockanalysis、Yahoo、Zacks 的 FY2027 數字：未找到（付費或無法開啟）")
inp("cons_q3rev", "共識 3Q26 營收", "US$M", None, 2040, None, "Interested-party", "MarketBeat（2026-10）", "Benzinga 2026-07-28：指引前共識 2.09B")
inp("apple", "Apple 占 FY2025 營收", "%", None, 0.298, None, "Verified", K10 + "：Apple 29.8%、Qualcomm 11.1%；前十大 72%（10-K）", "2Q26 前十大 66%（公司新聞稿）；第二來源：未找到")
sec("H. 價格與市場倍數")
inp("px", "股價（2026-11-05 收盤，Nasdaq）", "US$", None, 30.49, None, "Verified", "Yahoo Finance 日線收盤 2026-11-05（AMKR；第 35 點統一價格日）", "v0.4.2 為 2026-11-04 收盤 35.66；v0.4.1 為 2026-10-23 收盤 39.30（stockanalysis）")
inp("pe_ttm", "近 12 月 P/E（stockanalysis，10-23）", "x", None, 17.64, None, "Interested-party", SA, "companiesmarketcap 17.64")
inp("fpe", "前瞻 P/E（現價 ÷ 共識未來 12 個月 EPS）", "x", None, "=px/cons_feps", None, "Derived", "見下一列", "—")
inp("cons_feps", "共識前瞻 12 月 EPS（FY2026 2.50、FY2027 2.78 加權）", "US$", None, 2.7739, None, "Interested-party", "stockanalysis 預測頁（2026-10-28，9 位；3Q26 財報後）：https://stockanalysis.com/stocks/amkr/forecast/", "前版 2.803（10-23）")
inp("cons_tp", "市場共識目標價（賣方平均）", "US$", 65, 76.40, 92, "Interested-party", "stockanalysis.com：11 位分析師平均 76.40、中位數 73.50、區間 65–92（2026-10-23 擷取）", "stocksguide：13 位平均 71.40（2026-10-23）；多數目標價訂於 10 月股價下跌前")
REV10 = [3894, 4186, 4316, 4053, 5051, 6138, 7092, 6503, 6318, 6708]
NI10 = [164, 261, 127, 121, 338, 643, 766, 360, 354, 373.9]
inp("nim10", "十年平均淨利率（2016–2025，歸屬母公司淨利 ÷ 營收）", "%", None, "=AVERAGE(" + ",".join(f"{n}/{v}" for n, v in zip(NI10, REV10)) + ")", None, "Derived",
    "公司各年第四季新聞稿（SEC 8-K）：營收與淨利（2016 3,894／164 … 2025 6,708／373.9）", "stockanalysis FY2021–25 同；2017 含稅改一次性利益 42")

sec("I. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 樂觀／B 基準／C 保守）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（工作單 2026-10-25 11:53 定 DCF／Comparable 各半；v0.1 為 0.6）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（情境 B FY2029 與十年平均的中點）", "%", None, 0, None, "Derived", "PL 頁情境 B FY2029、In 頁 nim10", "—")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝十年平均淨利率）", "%", None, "=nim10", None, "Derived", "In 頁 nim10", "—")
for _row in FD.in_rows(DCF_P):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β（自算封測，Blume 調整後；採用值）", "x", None, "=0.67*beta_u_med+0.33", None, "Derived",
    "自算產業 β：封測 同業 6 家中位數（3711 6239 8150 6257 2449 AMKR；Yahoo Finance 月報酬 2021-11～2026-10，各自對本地大盤迴歸，Hamada 去槓桿、現金修正）；＝0.67 × 中位數 beta_u_med ＋ 0.33（＝1.356；第二輪修正由 US 半導體 1.884 改為封測組）", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；用現金修正值：淨現金另計，β 只對營業資產")
inp("beta_u_med", "產業無槓桿 β 中位數（自算封測，Blume 調整前）", "x", None, 1.531, None, "Derived",
    "自算產業 β：封測 同業 6 家中位數（3711 6239 8150 6257 2449 AMKR；Yahoo Finance 月報酬 2021-11～2026-10，各自對本地大盤迴歸，Hamada 去槓桿、現金修正）", "只用於計算 beta_u；v0.4.1 起 β 敏感度改 β_u ± beta_du（v0.4 為中位數 × 0.8 再 Blume／中位數未調整）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v)", "與 WACC 權重同一口徑")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代 v0.4 的低＝中位數 × 0.8 再 Blume、高＝中位數未調整")
inp("az_sp27", "亞利桑那第一期投資在 FY2027 支出的比例（標準版 DCF 資本支出用）", "x", None, 0.4, None, "Assumed", "公司：第一期 2027 完工、2028 投產（投資人日）；支出時程：未找到", "FY2026 以前已支出部分不進 DCF（評價日 2026-12-31）")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

URLNAME = {PR2Q: "公司 2Q26 新聞稿（SEC 8-K）", PR4Q: "公司 4Q25 新聞稿（SEC 8-K）", K10: "公司 FY2025 10-K", IDAY: "公司投資人日簡報（SEC 8-K）",
           FOOL4Q: "4Q25 法說逐字稿（Motley Fool）", FOOL1Q: "1Q26 法說逐字稿（Motley Fool）", MB2Q: "2Q26 法說摘要（MarketBeat）", SA: "stockanalysis.com"}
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
    for u_, nm_ in URLNAME.items():          # 網址只列在 Sources 頁；In 頁寫來源名稱
        s1 = s1.replace(u_, nm_); s2 = s2.replace(u_, nm_)
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    INROW[key] = r; r += 1
for k in TP_KEYS:
    for c in range(1, 10): IN.cell(INROW[k], c).fill = KEY
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
FD.yellow(IN, FD.JUDG + ("beta_u", "az_sp27"))
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點（US$M） ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（百萬美元；EPS 為美元、稀釋；股數為百萬股）。藍字＝輸入（SEC 8-K 新聞稿）；黑字＝公式。1Q26＝1H26 − 2Q26（Derived）"
Q["A2"] = "v0.3（2026-10-31）：FY2026 錨點＝1Q、2Q、3Q26 實績（3Q26：2026-10-26 新聞稿）＋4Q26 假設（四個終端市場季增合計約 −2.4%，對照公司 4Q26 指引營收 1,900–2,000、毛利率 18–19%、淨利 160–185、EPS 0.65–0.75）"
hdr(Q, 3, ["項目", "FY2025A", "1Q26（實績）", "2Q26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "FY2025：4Q25 新聞稿（SEC 8-K）；1H26、2Q26：2Q26 新聞稿（SEC 8-K）"
def qrow(r, label, vals, fmt="#,##0.0", tag="Verified", s1=S1, s2="—", ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"G{r}"] = ann or f"=SUM(C{r}:F{r})"; Q[f"G{r}"].number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, s1); Q.cell(r, 10, s2)
qrow(4, "營收", {"B": 6708.0, "C": "=3582.7-D4", "D": 1898.0, "E": "=SUM(E5:E8)", "F": "=SUM(F5:F8)"}, tag="Verified／Derived", s2="stockanalysis：FY2025 6,708；1H26 3,582.7、2Q26 1,898.0（公司）")
qrow(5, "  通訊（手機、平板）", {"B": "=B4*0.46", "C": "=C4*0.44", "D": "=D4*0.42", "E": "=1990.557*0.37", "F": "=E5*(1+q4_cm)"}, tag="Derived（占比 × 營收）／Interested-party", s2="占比：FY2025 46%、1Q26 44%、2Q26 42%（公司）")
qrow(6, "  運算（資料中心、基礎設施、PC、儲存）", {"B": "=B4*0.20", "C": "=C4*0.21", "D": "=D4*0.22", "E": "=1990.557*0.26", "F": "=E6*(1+q4_cp)"}, tag="Derived／Interested-party", s2="占比：20%、21%、22%（公司）")
qrow(7, "  車用、工業與其他", {"B": "=B4*0.19", "C": "=C4*0.21", "D": "=D4*0.22", "E": "=1990.557*0.22", "F": "=E7*(1+q4_au)"}, tag="Derived／Interested-party", s2="占比：19%、21%、22%（公司）")
qrow(8, "  消費", {"B": "=B4*0.15", "C": "=C4*0.14", "D": "=D4*0.14", "E": "=1990.557*0.15", "F": "=E8*(1+q4_cs)"}, tag="Derived／Interested-party", s2="占比：15%、14%、14%（公司）")
qrow(9, "毛利", {"B": 938.6, "C": "=557.6-D9", "D": 318.6, "E": 363.5, "F": "=F4*q4_gm"}, tag="Verified／Assumed（4Q）", s2="FY2025 含 4Q25 資產出售約 30（公司法說）")
qrow(10, "毛利率", {c: f"={c}9/{c}4" for c in "BCDEFG"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="公司：FY2025 14.0%、1Q26 14.2%、2Q26 16.8%")
qrow(11, "營業費用（銷管＋研發）", {"B": "=304.5+166.7", "C": "=(175.9+81.6)-D11", "D": "=78.9+39.8", "E": "=363.5-224.7", "F": "=q4_opx"}, tag="Verified／Interested-party", s2="2Q26 含不動產處分利益 21（降低費用）")
qrow(12, "營業利益", {c: f"={c}9-{c}11" for c in "BCDEF"}, tag="Derived", s2="公司：FY2025 467.4、1H26 300.1、2Q26 199.9（核對見第 31 列）")
qrow(13, "營業外淨額（其他收益 − 利息費用）", {"B": "=52.7-75.4", "C": "=(34.0-34.7)-D13", "D": "=20.3-17.0", "E": "=(190.9+39.0)-224.7", "F": "=q_nonop"}, tag="Verified／Assumed", s2="其他收益含利息收入與匯兌（公司）")
qrow(14, "稅前利益", {c: f"={c}12+{c}13" for c in "BCDEF"}, tag="Derived", s1="—")
qrow(15, "所得稅", {"B": 68.5, "C": "=40.6-D15", "D": 28.3, "E": 39.0, "F": "=F14*q_tax"}, tag="Verified／Interested-party", s2="FY2025 有效稅率 15.4%（含遞延稅資產一次性利益）")
qrow(16, "非控制權益", {"B": "=B14-B15-B17", "C": "=C14-C15-C17", "D": "=D14-D15-D17", "E": "=E14-E15-E17", "F": "=q_nci"}, tag="Derived", s1="稅後 − 歸屬母公司淨利")
qrow(17, "歸屬母公司淨利", {"B": 373.9, "C": "=257.1-D17", "D": 173.8, "E": 190.6, "F": "=F14-F15-F16"}, tag="Verified／Derived", s2="1Q26 83（公司）")
qrow(18, "稀釋股數（百萬股）", {"B": 248.5, "C": "=2*249.83-D18", "D": 249.978, "E": "=q_sh", "F": "=q_sh"}, ann="=AVERAGE(C18:F18)", tag="Verified／Derived", s2="1Q26＝2 × 1H26 加權 − 2Q26（Derived）")
qrow(19, "EPS（稀釋）", {c: f"={c}17/{c}18" for c in "BCDEF"}, fmt="0.00", ann="=G17/G18", tag="Derived", s1="淨利 ÷ 股數")
qrow(20, "  公司揭露 EPS", {"B": 1.50, "C": 0.33, "D": 0.70, "E": 0.76}, fmt="0.00", ann="", tag="Verified")
qrow(21, "折舊攤提", {"B": 642.0, "C": "=350.6-D21", "D": 180.0, "E": "=q_da3", "F": "=q_da4"}, tag="Verified／Assumed", s2="投資人日：LTM 1Q26 659")
qrow(22, "現金毛利（毛利＋折舊攤提）", {c: f"={c}9+{c}21" for c in "BCDEF"}, tag="Derived", s1="假設折舊攤提全數在銷貨成本（近似）")
Q.cell(24, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
checks = [("FY2026 營收年增", "=G4/B4-1", "0.0%"), ("FY2026 運算年增（公司 2026-02 說法：超過 20%）", "=G6/B6-1", "0.0%"),
          ("現金毛利增量 ÷ 營收增量（FY2025 扣除資產出售利益；In 頁 ft 的對照）", "=(G22-(B22-gain25))/(G4-B4)", "0.0%"),
          ("營業費用彈性（扣除 2Q26 處分利益；In 頁 phi 的對照）", "=((G11+opx_gain)/B11-1)/(G4/B4-1)", "0.00"),
          ("3Q26 營收 ÷ 指引中點 − 1", "=E4/g3_rev-1", "0.0%"), ("3Q26 EPS ÷ 指引中點 − 1", "=E19/g3_eps-1", "0.0%"),
          ("FY2025 營業利益 自算 − 公司公布 467.4（應為 0）", "=B12-467.4", "0.0"), ("1H26 營業利益 自算 − 公司公布 300.1（應為 0）", "=C12+D12-300.1", "0.0")]
for i, (lab, f, fm) in enumerate(checks, 25):
    Q.cell(i, 1, lab); Q[f"B{i}"] = f; Q[f"B{i}"].number_format = fm
for nm, rr in (("rev", 4), ("cm", 5), ("comp", 6), ("au", 7), ("cs", 8), ("gp", 9), ("opx", 11), ("oi", 12), ("nonop", 13), ("tax", 15), ("nci", 16), ("ni", 17), ("sh", 18), ("eps", 19), ("da", 21)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 62
for c in "BCDEFG": Q.column_dimensions[c].width = 14
Q.column_dimensions["H"].width = 30; Q.column_dimensions["I"].width = 60; Q.column_dimensions["J"].width = 60
Q.freeze_panes = "B4"

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029); F3 = (2027, 2028, 2029)
DEFP = dict(scn="A", out="out_{y}", sh="sh_{y}", el="el", tri="tri", gpc26="g_pc26", gpc="g_pc", gau="g_au", gcs="g_cs",
            gcm27="g_cm27_{s}", gcmL="g_cmL_{s}", mf="1", ft="ft", capi="capi", capm26="cap_m26", life="life",
            azrev="az_rev{y}_{s}", azcm="az_cm", azfix="az_fix{y}", azinc="az_inc", azlife="az_life", azsvc="az_svc28",
            phi="phi", nonop="nonop{y}", tax="tax", fg="fade_g{s}", fm="fade_m{s}")
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 顆數 × wta（＝另一側讀數比值）；情境 A＝供給側讀數不縮放
        P["mf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    p = lambda k, y=None: P[k].format(y=(y % 100 if y else ""), s=s)
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.0", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 11, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    um =lambda y: {2026: "", 2027: "", 2028: f"*um28_{s}", 2029: f"*um29_{s}"}[y]
    sec_("A. AI 加速器 → Amkor AI 先進封裝（D 欄＝FY2026 校準年）")
    row("units", "AI 加速器顆數（含情境係數）", "百萬顆", {FC[y]: f"=units_{y % 100}{um(y)}" + ("" if y == 2026 else f"*{P['mf'][y] if isinstance(P['mf'], dict) else P['mf']}") for y in BU}, "0.00")   # v0.13：mf 可為年別 dict（Wattonomics 錨定）
    row("area", "封裝面積指數（2026＝1）", "x", {FC[y]: f"=ar_{y % 100}" for y in BU}, "0.000")
    row("out", "後段委外比例", "%", {"D": "=out_26", **{FC[y]: f"={p('out', y)}" for y in F3}}, "0.0%", note="FY2026 固定基準值（Sens 只動 FY2027 起）")
    row("sh", "Amkor 份額（占委外後段）", "%", {"D": "=sh_26", **{FC[y]: f"={p('sh', y)}" for y in F3}}, "0.0%")
    rai = r
    row("ai", "AI 先進封裝營收（2.5D、HDFO、AI 測試）", "US$M",
        {"C": f"=(a26_comp-a25_comp*(1+{P['gpc26']}))/({P['tri']}-(1+{P['gpc26']}))", "D": f"=C{rai}*{P['tri']}",
         **{FC[y]: f"={FC[y]}{rai - 4}*{FC[y]}{rai - 2}*{FC[y]}{rai - 1}*{FC[y]}{rai + 1}" for y in F3}},
        note="FY2025、FY2026：由運算營收與公司「約三倍」說法反推（Derived）；FY2027 起＝顆數 × 委外 × 份額 × 每顆金額")
    row("v", "每顆封測金額（Amkor 營收 ÷ 委外 ÷ 份額）", "US$／顆", {"D": f"=D{rai}/(D{rai - 4}*D{rai - 2}*D{rai - 1})",
        **{FC[y]: f"=$D{rai + 1}*{FC[y]}{rai - 3}^{P['el']}" for y in F3}}, "#,##0",
        note="FY2026 校準（Derived）；之後 × 封裝面積指數 ^ 彈性")
    row("pu", "每顆加速器的 Amkor AI 營收", "US$／顆", {FC[y]: f"={FC[y]}{rai}/{FC[y]}{rai - 4}" for y in BU}, "#,##0.0", note="含資料中心 CPU 的 HDFO 等連帶營收（拆分未揭露）")
    sec_("B. 終端市場與合計")
    row("cpn", "運算（非 AI：PC、儲存、基礎設施）", "US$M", {"C": f"=a25_comp-C{rai}", "D": f"=a26_comp-D{rai}", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['gpc']})" for y in F3}})
    row("comp", "運算合計", "US$M", {FC[y]: f"={FC[y]}{rai}+{FC[y]}{R['cpn']}" for y in FYS})
    row("cm", "通訊（Apple 占 FY2025 營收 29.8%）", "US$M", {"C": "=a25_cm", "D": "=a26_cm", "E": f"=D{r}*(1+{p('gcm27')})", "F": f"=E{r}*(1+{p('gcmL')})", "G": f"=F{r}*(1+{p('gcmL')})"})
    row("au", "車用、工業與其他", "US$M", {"C": "=a25_au", "D": "=a26_au", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['gau']})" for y in F3}})
    row("cs", "消費", "US$M", {"C": "=a25_cs", "D": "=a26_cs", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['gcs']})" for y in F3}})
    row("az", "亞利桑那廠營收（第一期）", "US$M", {"C": "=0", "D": "=0", "E": "=0", "F": f"={p('azrev', 2028)}", "G": f"={p('azrev', 2029)}"},
        note="第一期滿載約 US$1B（公司）；與既有客戶的亞洲產能可能部分替代（限制）")
    row("rev", "營收", "US$M", {FC[y]: f"={FC[y]}{R['comp']}+{FC[y]}{R['cm']}+{FC[y]}{R['au']}+{FC[y]}{R['cs']}+{FC[y]}{R['az']}" for y in FYS})
    row("g", "營收年增", "%", {FC[y]: f"={FC[y]}{R['rev']}/{FC[y - 1]}{R['rev']}-1" for y in FYS[1:]}, "0.0%")
    row("aish", "AI 先進封裝 ÷ 營收", "%", {FC[y]: f"={FC[y]}{rai}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    row("cmsh", "通訊 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['cm']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    sec_("C. 折舊、毛利與損益")
    row("mrev", "本業營收（不含亞利桑那）", "US$M", {FC[y]: f"={FC[y]}{R['rev']}-{FC[y]}{R['az']}" for y in FYS})
    row("capm", "本業資本支出（不含亞利桑那）", "US$M", {"D": f"={P['capm26']}", **{FC[y]: f"={P['capi']}*{FC[y]}{R['mrev']}" for y in F3}},
        note="FY2026 為 Assumed（總額 2.5–3.0B 扣除亞利桑那）；之後＝本業營收 × 資本支出率")
    row("dam", "本業折舊攤提", "US$M", {"C": "=a25_da", "D": "=a26_da", **{FC[y]: f"={FC[y - 1]}{r}*(1-1/{P['life']})+{FC[y - 1]}{R['capm']}/{P['life']}" for y in F3}},
        note="前一年 ×（1 − 1／年限）＋前一年資本支出 ÷ 年限")
    row("azda", "亞利桑那折舊（第一期，扣除補助與抵減）", "US$M", {"E": "=0", "F": f"=az_capex1*(1-{P['azinc']})/{P['azlife']}*{P['azsvc']}", "G": f"=az_capex1*(1-{P['azinc']})/{P['azlife']}"})
    row("da", "折舊攤提合計", "US$M", {"C": f"=C{R['dam']}", "D": f"=D{R['dam']}", **{FC[y]: f"={FC[y]}{R['dam']}+{FC[y]}{R['azda']}" for y in F3}})
    row("gpm", "本業毛利 ＝ FY2026 ＋ 流通率 × 本業營收增量 − 本業折舊增量", "US$M",
        {"C": "=a25_gp", "D": "=a26_gp", **{FC[y]: f"=$D{r}+{P['ft']}*({FC[y]}{R['mrev']}-$D{R['mrev']})-({FC[y]}{R['dam']}-$D{R['dam']})" for y in F3}},
        note="流通率為現金毛利口徑；折舊另計")
    row("azgp", "亞利桑那毛利 ＝ 營收 × 邊際貢獻率 − 固定現金成本 − 折舊", "US$M",
        {"E": f"=E{R['az']}*{P['azcm']}-{p('azfix', 2027)}", **{FC[y]: f"={FC[y]}{R['az']}*{P['azcm']}-{p('azfix', y)}-{FC[y]}{R['azda']}" for y in (2028, 2029)}},
        note="2027 為投產前啟動成本")
    row("gp", "毛利", "US$M", {"C": "=a25_gp", "D": "=a26_gp", **{FC[y]: f"={FC[y]}{R['gpm']}+{FC[y]}{R['azgp']}" for y in F3}})
    row("gm", "毛利率", "%", {FC[y]: f"={FC[y]}{R['gp']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("azimp", "亞利桑那對毛利率的影響（亞利桑那毛利 ÷ 營收）", "pt", {FC[y]: f"={FC[y]}{R['azgp']}/{FC[y]}{R['rev']}" for y in F3}, "0.00%",
        note="公司：啟動成本使營業利益率降約 1–2%（2027 起、2028 改善）")
    row("opx", "營業費用（銷管＋研發）", "US$M", {"C": "=a25_opx", "D": "=a26_opx", "E": f"=(D{r}+opx_gain)*(1+{P['phi']}*E{R['g']})",
        **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['phi']}*{FC[y]}{R['g']})" for y in (2028, 2029)}}, note="FY2027 基期加回 2Q26 不動產處分利益")
    row("oi", "營業利益", "US$M", {FC[y]: f"={FC[y]}{R['gp']}-{FC[y]}{R['opx']}" for y in FYS})
    row("oim", "營業利益率", "%", {FC[y]: f"={FC[y]}{R['oi']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("nonop", "營業外淨額", "US$M", {"C": "=a25_nonop", "D": "=a26_nonop", **{FC[y]: f"={p('nonop', y)}" for y in F3}})
    row("pti", "稅前利益", "US$M", {FC[y]: f"={FC[y]}{R['oi']}+{FC[y]}{R['nonop']}" for y in FYS})
    row("tax", "所得稅", "US$M", {"C": "=a25_tax", "D": "=a26_tax", **{FC[y]: f"={FC[y]}{R['pti']}*{P['tax']}" for y in F3}})
    row("nci", "非控制權益", "US$M", {"C": "=a25_nci", "D": "=a26_nci", **{FC[y]: "=nci" for y in F3}})
    row("ni", "歸屬母公司淨利", "US$M", {FC[y]: f"={FC[y]}{R['pti']}-{FC[y]}{R['tax']}-{FC[y]}{R['nci']}" for y in FYS})
    row("shr", "稀釋股數", "百萬股", {"C": "=a25_sh", "D": "=a26_sh", **{FC[y]: f"={FC[y - 1]}{r}*(1+sh_g)" for y in F3}}, "0.0")
    row("eps", "EPS（稀釋）", "US$", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['shr']}" for y in FYS}, "0.00")
    row("epsg", "EPS 年增", "%", {FC[y]: f"={FC[y]}{R['eps']}/{FC[y - 1]}{R['eps']}-1" for y in FYS[1:]}, "0.0%")
    row("nim", "淨利率（歸屬母公司淨利 ÷ 營收）", "%", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    # FY2030–32：收斂法（上游只到 2029；非驅動因子推導）
    for y in FADE:
        c, pc, k = FC[y], FC[y - 1], y - 2029
        ws[f"{c}{R['g']}"] = f"=$G{R['g']}+({p('fg')}-$G{R['g']})*{k}/3"
        ws[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
        ws[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({p('fm')}-$G{R['nim']})*{k}/3"
        ws[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
        ws[f"{c}{R['shr']}"] = f"={pc}{R['shr']}*(1+sh_g)"
        ws[f"{c}{R['eps']}"] = f"={c}{R['ni']}/{c}{R['shr']}"
        ws[f"{c}{R['epsg']}"] = f"={c}{R['eps']}/{pc}{R['eps']}-1"
        for key, fm in (("g", "0.0%"), ("rev", "#,##0.0"), ("nim", "0.00%"), ("ni", "#,##0.0"), ("shr", "0.0"), ("eps", "0.00"), ("epsg", "0.0%")):
            ws[f"{c}{R[key]}"].number_format = fm; ws[f"{c}{R[key]}"].fill = FADEFILL
    ws.cell(R["rev"], 11, "FY2030 起為收斂法：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到），非驅動因子推導")
    R["end"] = r
    return R

# ---------------- PL ----------------
import json as _json
_SENS_OV = _json.loads(os.environ.get("AMKR_P", "{}")) if os.environ.get("AMKR_SENS") == "1" else {}   # sens_amkr.py 整本重算快照：三情境同時套用案例覆寫（正式建置不設）
PL = wb.create_sheet("PL")
PL["A1"] = "PL — Amkor 損益（百萬美元；EPS 美元、稀釋；歸屬母公司）。FY2025A 實績、FY2026 錨點（1–3Q26 實績＋4Q26 公司指引與法說；三情境相同），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A：顆數基準；通訊 FY2027 +3%、之後 +4%；亞利桑那 FY2028 營收 150、FY2029 500",
         "B": f"情境 B：{UMB_T}；通訊 FY2027 0%、之後 +3%；亞利桑那 100／400",
         "C": f"情境 C：{UMC_T}；通訊 FY2027 −6%、之後 0%（Apple 分散供應）；亞利桑那 50／250"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **_SENS_OV)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "US$M", "#,##0"), ("g", "  營收年增", "%", "0.0%"), ("ai", "  AI 先進封裝", "US$M", "#,##0"), ("comp", "  運算合計", "US$M", "#,##0"),
        ("cm", "  通訊", "US$M", "#,##0"), ("au", "  車用、工業與其他", "US$M", "#,##0"), ("az", "  亞利桑那廠", "US$M", "#,##0"),
        ("gm", "毛利率", "%", "0.00%"), ("oim", "營業利益率", "%", "0.00%"), ("ni", "歸屬母公司淨利", "US$M", "#,##0"), ("nim", "  淨利率", "%", "0.00%"),
        ("eps", "EPS", "US$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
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
IN.cell(INROW["fade_mB"], 5, f"=(PL!G{SUMR[('B', 'nim')]}+nim10)/2")
IN.cell(INROW["fc_da_ss"], 5, f"=PL!G{PB['B']['da']}/PL!G{PB['B']['rev']}").font = Font(color="000000")   # v0.4：折舊穩態＝情境 B FY2029
for k in ("fade_mA", "fade_mB"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（US$M）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  三情境：EPS 差（US$）", "+".join(f"ABS(D{PB[s]['eps']}-a26_eps)" for s in SC)),
               ("  情境 A：AI＋非 AI 運算 − Q 頁運算（US$M）", f"D{PB['A']['ai']}+D{PB['A']['cpn']}-a26_comp")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13
PL.cell(2, 1, "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 I 節），非驅動因子推導")

# ---------------- Units：AI 加速器 → Amkor AI 先進封裝 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — AI 加速器顆數（tsmc 成品）→ Amkor AI 先進封裝營收（情境 A）。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表），只作 Recon"
A_ = PB["A"]; cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("units", "AI 加速器顆數（情境 A）", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['units']}", "0.00", "tsmc 成品 In 頁（台積電模型與 HBM、網通同一份）"),
        ("area", "封裝面積指數（2026＝1）", "x", lambda y: f"=PL!{FC[y]}{A_['area']}", "0.000", "加速器用 CoWoS 片數 ÷ 顆數（tsmc 成品 CoWoS 頁）"),
        ("out", "後段委外比例", "%", lambda y: f"=PL!{FC[y]}{A_['out']}", "0.0%", "Assumed"),
        ("sh", "Amkor 份額（占委外後段）", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "Assumed"),
        ("v", "每顆封測金額", "US$／顆", lambda y: f"=PL!{FC[y]}{A_['v']}", "#,##0", "FY2026 校準；之後隨封裝面積"),
        ("ai", "Amkor AI 先進封裝營收", "US$M", lambda y: f"=PL!{FC[y]}{A_['ai']}", "#,##0", "顆數 × 委外 × 份額 × 每顆金額"),
        ("pu", "每顆加速器的 Amkor AI 營收", "US$／顆", lambda y: f"=PL!{FC[y]}{A_['pu']}", "#,##0.0", ""),
        ("gw", "部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）", "GW", lambda y: f"=itc_{y % 100}/" + ("(capit_gb*(1-vr26)+capit_vr*vr26)" if y == 2026 else "capit_vr"), "0.0", "2026 依 vr26 混合 GB300 與 VR200（v0.4 起，與其他模型同口徑）、2027 起用 VR200"),
        ("tam", "OSAT 先進封裝市場（GW × US$0.5B）", "US$M", lambda y: f"={cyc(y)}{{gw}}*tam_gw*1000", "#,##0", "公司投資人日口徑（Interested-party）"),
        ("tsh", "Amkor AI 營收 ÷ OSAT 先進封裝市場", "%", lambda y: f"={cyc(y)}{{ai}}/{cyc(y)}{{tam}}", "0.0%", "隱含市占（對照用）")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    UR[key] = ur
    for y in BU:
        fx = f(y).replace("{gw}", str(UR.get("gw", 0))).replace("{ai}", str(UR.get("ai", 0))).replace("{tam}", str(UR.get("tam", 0)))
        UN[f"{cyc(y)}{ur}"] = fx; UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); ur += 1
ur += 1
UN.cell(ur, 1, "讀法：AI 先進封裝 FY2026 以公司「約三倍」說法與運算營收反推，不是公司揭露數字；委外比例與份額是 Assumed，只有相對變化影響 FY2027 起的營收。每顆封測金額隨封裝面積上升（彈性 0.5），所以 Rubin 世代單顆金額高於 Blackwell。").font = BOLD
UN_NOTE = ur
UN.column_dimensions["A"].width = 52; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 13
UN.column_dimensions["G"].width = 56

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（美元）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考"
V["A2"] = "循環位置：Amkor 不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照廣達、NVIDIA、Arista；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51                     # 第 1 節起始列（第 0 節在上方）
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-11-05 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "0.00"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（stockanalysis，10-23）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（現價 ÷ 共識未來 12 個月 EPS）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 三情境只差通訊與亞利桑那啟動成本"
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
V.cell(R30, 1, "3. 規則值隱含股價（美元；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數").font = BOLD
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
# 十年 P/E：companiesmarketcap 年底 P/E；自算＝digrin 12 月未調整股價 ÷ 公司稀釋 EPS
PE_CMC = [14.4, 8.61, 11.3, 24.3, 10.1, 8.85, 7.30, 21.9, 17.6, 26.1]
PX_DEC = [10.55, 10.05, 6.56, 13.00, 15.08, 24.79, 23.98, 33.27, 25.69, 39.48]
EPS_D = [0.69, 1.09, 0.53, 0.50, 1.40, 2.62, 3.11, 1.46, 1.43, 1.50]
PE_SELF = [f"={p_}/{e_}" for p_, e_ in zip(PX_DEC, EPS_D)]
T10 = vr + 2               # 十年 P/E（兩來源平均）範圍：PERCENTRANK 用
V.cell(T10, 1, "5. 十年 P/E（2016–2025 年底；兩來源平均，分位排名用；無負值或 >200 需剔除）").font = BOLD
hdr(V, T10 + 1, ["年底", "兩來源平均 P/E", "companiesmarketcap", "自算"])
RB0 = T10 + 16
for i, y in enumerate(range(2016, 2026)):
    rr = T10 + 2 + i
    V.cell(rr, 1, str(y))
    V.cell(rr, 2, f"=AVERAGE(C{rr}:D{rr})").number_format = "0.00"
    V.cell(rr, 3, f"=B{RB0 + 5 + i}").number_format = "0.00"
    V.cell(rr, 4, f"=C{RB0 + 5 + i}").number_format = "0.00"
PE10 = f"$B${T10 + 2}:$B${T10 + 11}"
V.cell(T10 + 12, 1, "年數"); V[f"B{T10 + 12}"] = f"=COUNT({PE10})"
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "companiesmarketcap（年底 P/E）", "vals": PE_CMC, "tag": "Interested-party（資料商；2016–2025 共 10 年）"},
    {"label": "自算（digrin 12 月未調整股價 ÷ 公司稀釋 EPS）", "vals": PE_SELF, "tag": "Derived（價格為月資料的 12 月值，非逐日年底收盤；EPS 取自公司各年第四季新聞稿）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位，兩個來源分別取分位再平均。Amkor 的落後 P/E 與盈餘反向：盈餘低谷年（2019、2023–2025）P/E 22–26x，高峰年（2021–2022）7–9x；套用在成長年的 EPS 時，中位數偏向高估。2017 EPS 含美國稅改一次性利益 0.17。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025", (V.cell(RB0 + 5, 1).value, V.cell(RB0 + 14, 1).value)
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# 0. 目標價（Andy 2026-10-25 11:28 最終版：DCF 與 Comparable 加權；列標籤依工作單逐字；B／C／D＝A 樂觀／B 基準／C 保守）
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
V.cell(4, 1, "0. 目標價").font = BOLD
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
# v0.4：標準版 DCF（FCFF＋WACC；tools/fcff_dcf.py）。明細在 DCF 頁；FY2027–29 折舊與資本支出取推導區塊（本業＋亞利桑那），FY2030 起收斂
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.4.1；模組 v2）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；金額：百萬美元")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取推導區塊「營業利益」；FY2030–FY2032（收斂法只有淨利）＝（歸屬母公司淨利＋nci）÷（1 − 稅率）− FY2029 營業外淨額。稅率＝In 頁 tax。"
              "折舊 ÷ 營收：FY2027–29 取推導區塊（本業折舊＋亞利桑那折舊）；資本支出 ÷ 營收：FY2027–29＝（本業資本支出＋亞利桑那第一期在 FY2027 的支出 az_capex1 × az_sp27）÷ 營收；FY2030–32 由 FY2029 線性收斂到 fc_da_ss、fc_cx_ss（v0.4.1 起由模組 v2 的 da／cx 參數讀推導區塊列；收斂年度資本支出 ≥ 折舊 ×（1＋g））。淨現金：資產負債表日 2026-09-30，以 stub 期（FY2027 FCFF × stub_frac）滾到評價日。"
              "營運資金：FY2023–25 占營收平均。亞利桑那第二期（約 US$12B 合計）不在本模型。")
_DC = dict(zip(YRS6, "CDEFGH"))
FY_X = list(YRS6)
def _paths():
    out = []
    for s_ in SC:
        bl = PB[s_]
        ebit = {y: (f"PL!{FC[y]}{bl['oi']}" if y <= 2029 else f"=(PL!{FC[y]}{bl['ni']}+nci)/(1-tax)-nonop29") for y in FY_X}
        out.append(dict(name=s_, label=f"情境 {s_}", rev={y: f"PL!{FC[y]}{bl['rev']}" for y in FY_X}, rev0=f"PL!D{bl['rev']}", ebit=ebit, tax={y: "tax" for y in FY_X}, ebit_note="FY2030 起由淨利還原",
                        da={y: f"PL!{FC[y]}{bl['da']}" for y in (2027, 2028, 2029)},
                        cx={y: f"PL!{FC[y]}{bl['capm']}" + ("+az_capex1*az_sp27" if y == 2027 else "") for y in (2027, 2028, 2029)}, stub_fcff="stub_fcff4q"))   # v0.4.2：stub＝Q 頁 4Q26 FCFF   # v0.4.1：模組 v2 讀推導區塊折舊（本業＋亞利桑那）、資本支出列
    return out
RD_ = FD.write_detail(DCFW, 4, _paths(), FY_X, 1.0, conv_from=2029, title="三情境 FCFF 明細（百萬美元；會計年度＝日曆年；評價日 2026-12-31）", fmt="#,##0.0", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs=DCF_NCBS[0], nc_note=DCF_NCBS[1]) + 1
# v0.4.2（第三輪修正第 2 點）：stub 期（2026-09-30 → 12-31）FCFF＝Q 頁 4Q26 季度數＋FY2026 資本支出指引扣前三季實績（三情境相同；v0.4.1 誤用 FY2027）
_q0 = RD_["end"]
DCFW.cell(_q0, 1, "Stub 期 FCFF：Q 頁 4Q26（百萬美元；2026-09-30 → 12-31 恰為一季；三情境相同）").font = BOLD
for _i, (_a, _f, _n) in enumerate((("營收 4Q26", "=Q!F4", "Q 頁（公司 4Q26 指引）"), ("營業利益 4Q26", "=Q!F12", "Q 頁"),
                                    ("NOPAT＝營業利益 ×（1 − tax）", f"=C{_q0 + 2}*(1-tax)", "In 頁 tax"),
                                    ("＋折舊攤提 4Q26", "=Q!F21", "Q 頁"),
                                    ("− 資本支出（FY2026 指引約 2,500 − 前三季實績 1,236.8）", "=capex26-capex26_9m", "3Q26 新聞稿"),
                                    ("− 營運資金增加（fc_wc × 年化營收增量 4 ×（4Q26 − 3Q26））", f"=fc_wc*4*(C{_q0 + 1}-Q!E4)", "年化季營收變動"),
                                    ("4Q26 FCFF（＝stub 期 FCFF）", f"=C{_q0 + 3}+C{_q0 + 4}-C{_q0 + 5}-C{_q0 + 6}", "進淨現金滾到評價日")), 1):
    DCFW.cell(_q0 + _i, 1, _a); DCFW.cell(_q0 + _i, 2, _n); DCFW.cell(_q0 + _i, 3, _f).number_format = "#,##0.0"
wb.defined_names["stub_fcff4q"] = DefinedName("stub_fcff4q", attr_text=f"DCF!$C${_q0 + 7}")
RD_["end"] = _q0 + 9
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 12
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.00",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", beta_note="自算產業 β 重新加槓桿")
for _j, _h in enumerate(["項目", "A（樂觀）", "B（基準）", "C（保守）", "說明"], 1): V.cell(SDCF["h"], _j, _h)
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"])
V.cell(SDCF["stub"], 5, '="資產負債表日 "&bs_date&"；stub 期 FCFF＝Q 頁 4Q26（資本支出＝FY2026 指引 − 前三季實績；DCF 頁下方；三情境相同）"')
_PE = lambda c, y: f"PL!{FC[y]}{SUMR[(dict(zip('BCD', SC))[c], 'eps')]}"
EPSR = {}
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
# v0.2：非 A 股公司的同業不放 A 股（Andy 2026-10-25 11:53）——移除長電、通富，補矽格、南茂
# v0.4.3（第 35 點）：同業前瞻 P/E 換算到 2026-11-05 收盤＝原 P/E × 11-05 收盤 ÷ 原報價日收盤（共識 EPS 不變；等同 11-04 基準 × 11-05 ÷ 11-04；與日月光模型同一組換算）
PEERS = [("日月光投控（ASE Technology）", "ASX／3711.TW", 27.37, "2026-10-23", 654.0, 572.0, "（3711.TW 10-23 收盤未取得，以 10-22 收盤 654 換算）"), ("力成（Powertech）", "6239.TW", 16.7331, "2026-10-28", 308.0, 220.0, "FactSet 共識中位數（鉅亨網 2026-10-28）2026 年 12.90、2027 年 18.53，加權成未來 12 個月 18.41 元；https://news.cnyes.com/news/id/6639658"),
         ("京元電子（KYEC）", "2449.TW", 23.0806, "2026-11-13", 298.0, 228.5, "FactSet 共識中位數（鉅亨網 2026-11-13）2026 年 8.06、2027 年 13.02，加權成未來 12 個月 12.91 元；https://news.cnyes.com/news/id/6661231"), ("矽格（Sigurd）", "6257.TW", 23.30, "2026-10-02", 257.5, 173.0, ""), ("南茂（ChipMOS）", "IMOS／8150.TW", 22.08, "2026-10-08", 128.0, 76.0, "")]
for i, (nm, tk, pe, dt, po, pn, nt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, f"={pe}*{pn}/{po}"); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, "2026-11-05"); V.cell(i, 5, (f"倍數＝收盤 ÷ 未來 12 個月 EPS：{nt}（v0.5 起；公式寫成 {pe} × 現價 ÷ {po:,} 是為了接每週換價）" if nt.startswith("FactSet") else f"stockanalysis.com forward PE {pe}（{dt}，收盤 {po:,}）× 2026-11-05 收盤 {pn:,} ÷ {po:,}（Yahoo Finance 日線收盤 2026-11-05；共識 EPS 不變）{nt}")); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "台美封測同業：日月光、力成、京元電、矽格、南茂（不放 A 股：長電、通富有結構性溢價）")
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{dict(zip('BCD', SC))[c]}*(fwd_w27*{_PE(c, 2027)}+fwd_w28*{_PE(c, 2028)}+fwd_w29*{_PE(c, 2029)})" for c in "BCD"), None, None], "0.00",
     "目標時點＝現價日＋12 個月；前瞻 EPS＝目標時點起算未來 12 個月，依 FY2027／FY2028／FY2029 落在該區間的天數加權（權重見本頁第 36 列，隨現價日自動更新；會計年度＝日曆年）")
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B35", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "stockanalysis：11 位分析師平均 76.40（中位數 73.50），2026-10-23 擷取；stocksguide 13 位 71.40")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-11-05 收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝現價 ÷ 前瞻 P/E（In 頁 cons_feps）")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 保守～樂觀）", [f'=TEXT(D{T["dcf12"]},"0.00")&"～"&TEXT(B{T["dcf12"]},"0.00")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [f"=IF(px/{_PE(c, 2028)}>=MAX({PE10}),1,IF(px/{_PE(c, 2028)}<=MIN({PE10}),0,PERCENTRANK({PE10},px/{_PE(c, 2028)})))" for c in "BCD"], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 5 節兩來源平均）的分位；只作檢查，不進目標價")
V.cell(48, 1, "目標價方法")
V["B48"] = ("DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 美國 10 年期公債殖利率)、RONIC＝WACC；"
            "ke＝rf＋β × ERP 5%，β 為 自算封測產業無槓桿 β 依市值 D/E 重新加槓桿；EV 加淨現金（由 2026-09-30 以 stub 期滾到評價日）、減非控制權益 ÷ 稀釋股數，以 ke 推到 12 個月後並扣期間股利（DCF 頁、tools/fcff_dcf.py）。"
            "FY2027–29 資本支出與折舊取推導區塊（本業資本支出率 14%、亞利桑那第一期 FY2027 支出 az_sp27 為假設），FY2030 起收斂；亞利桑那第二期未建。"
            "Comparable：台美封測同業（日月光、力成、京元電、矽格、南茂）前瞻 P/E 中位數；不放 A 股（長電、通富約 35–50x，結構性溢價）。"
            f"情境對應：A＝樂觀（原始顆數）、B＝基準（{UMB_T}；Siliconomics SIF_UnitsCoef_Base，In 頁 um28_B、um29_B）、C＝保守（{UMC_T}、通訊下滑）")
for r_ in (T["dcftp"], 35, 39):
    V[f"B{r_}"].fill = KEY
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 16

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；FY2026 恆等於錨點，AI 拆分與每顆金額在每個案例內重算）：對 FY2027、FY2028 營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("AI 部署 ×0.8", "FY2027 起顆數 ×0.8", dict(mf="0.8")), ("AI 部署 ×1.2", "×1.2", dict(mf="1.2")),
         ("委外比例 低", "2027 45%、2028–29 45%", dict(out="out_{y}_lo")), ("委外比例 高", "2027 65%、2028 70%、2029 75%", dict(out="out_{y}_hi")),
         ("Amkor 份額 低", "28%（日月光、矽品搶單）", dict(sh="sh_{y}_lo")), ("Amkor 份額 高", "2027 40%、2028–29 45%", dict(sh="sh_{y}_hi")),
         ("每顆金額彈性 0.3", "封裝面積帶動較少", dict(el="el_lo")), ("每顆金額彈性 1.0", "與面積等比例", dict(el="el_hi")),
         ("AI 三倍 → 2.5 倍", "FY2026 AI 拆分較大、基期較高", dict(tri="tri_lo")),
         ("通訊 情境 C 路徑", "FY2027 −6%、之後 0%", dict(gcm27="g_cm27_C", gcmL="g_cmL_C")),
         ("車用與工業 +4%", "基準 +10%", dict(gau="g_au_lo")), ("車用與工業 +14%", "", dict(gau="g_au_hi")),
         ("現金流通率 40%", "基準 45%", dict(ft="ft_lo")), ("現金流通率 58%", "", dict(ft="ft_hi")),
         ("本業資本支出率 18%", "折舊上升較快", dict(capi="capi_hi")), ("本業折舊年限 5 年", "基準 7 年", dict(life="life_lo")),
         ("亞利桑那固定成本 高", "2027 170、2028–29 150", dict(azfix="az_fix{y}_hi")), ("亞利桑那補助 20%", "基準 35%", dict(azinc="az_inc_lo")),
         ("營業費用彈性 1.0", "基準 0.5", dict(phi="phi_hi")), ("稅率 25%", "基準 20%", dict(tax="tax_hi")),
         ("營業外 −40", "每年再 −40", dict(nonop="nonop{y}_lo"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0"), ("D", "gm", 2027, "0.00%"), ("E", "eps", 2027, "0.00"),
                           ("G", "rev", 2028, "#,##0"), ("H", "gm", 2028, "0.00%"), ("I", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"F{i}"] = f"=E{i}/E$4-1"; SE[f"J{i}"] = f"=I{i}/I$4-1"
    for c in "FJ": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 50; SB = {}   # v0.4：目標價參數表加長，推導區塊由第 40 列移到第 50 列
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "情境 B", f"{UMB_T}；通訊較弱", PB["B"], "PL!")
put_case(nn + 1, "情境 C", f"{UMC_T}；通訊 −6%", PB["C"], "PL!")
SENS_LAST = nn + 1
assert nn + 3 < 50
SE.cell(nn + 3, 1, "讀法：顆數情境 B、C 的差異從 FY2028 起；FY2027 只差通訊與亞利桑那啟動成本。委外比例、份額、彈性只影響 AI 先進封裝（FY2026 約占營收一成），所以單項影響小於流通率與通訊；毛利率對流通率最敏感。")
SENS_NOTE = nn + 3
TPS0 = nn + 5
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt="#,##0.00",
                     title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du")   # 美國公司不加美元口徑案例（＝基準）
TPS_LAST = _tvs[1]
assert _tvs[2] < 50, _tvs
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 40
for c in "CDEFGHIJ": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司指引、公司長期目標、共識與市場口徑。只作事後對照，不為對上數字而調參數。共識 FY2027 只有單一來源且年度標示不明"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0", pt=False, gap=True):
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
RC.cell(rr_, 1, "A. FY2026 錨點 vs 公司指引與共識（錨點用 3Q 指引，非獨立檢驗）").font = BOLD; rr_ += 1
rec("3Q26 營收（各終端市場季增說法加總）vs 指引中點", "=g3_rev", lambda s: "=Q!E4", "2Q26 新聞稿：1,950–2,050", "共識 3Q26 2,040（MarketBeat）")
rec("3Q26 EPS vs 指引中點", "=g3_eps", lambda s: "=Q!E19", "2Q26 新聞稿：0.72–0.82", "", fmt="0.00")
rec("FY2026 營收 vs 共識", "=cons_rev26", pl("rev", 2026), "stockanalysis（11 位）", "tickflow 7.47B（7 位）")
rec("FY2026 EPS vs 共識（non-GAAP）", "=cons_eps26", pl("eps", 2026), "stockanalysis（11 位）", "模型為 GAAP", fmt="0.00")
rec("FY2027 EPS vs 共識（MarketBeat，年度標示不明）", "=cons_eps27", pl("eps", 2027), "MarketBeat（單一來源）", "", fmt="0.00")
rec("FY2026 運算年增 vs 公司「超過 20%」（2026-02）（百分點）", 0.20, lambda s: "=Q!G6/Q!B6-1", "4Q25 法說", "3Q26 指引運算近 +30% 季增，已高於年初說法", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "B. vs 公司長期目標（投資人日 2026-05-21；2Q26 財報前訂定）").font = BOLD; rr_ += 1
rec("FY2028 營收 vs 目標 9.0B（±0.5B）", "=t28_rev", pl("rev", 2028), "投資人日", "")
rec("FY2028 毛利率 vs 目標 17.5%（±1pt）（百分點）", "=t28_gm", pl("gm", 2028), "投資人日", "", fmt="0.0%", pt=True)
rec("FY2028 EPS vs 目標 2.50（±0.25）", "=t28_eps", pl("eps", 2028), "投資人日", "FY2026 錨點已高於 2028 目標", fmt="0.00")
rec("FY2029 營收 vs 2030 目標 11B（目標年晚一年）", "=t30_rev", pl("rev", 2029), "投資人日", "")
rec("FY2029 毛利率 vs 2030 目標 22%（百分點）", "=t30_gm", pl("gm", 2029), "投資人日", "", fmt="0.0%", pt=True)
rec("FY2029 EPS vs 2030 目標 5.0", "=t30_eps", pl("eps", 2029), "投資人日", "", fmt="0.00")
rec("運算 FY2025–29 年均成長 vs 投資人日 2025–30 約 24%（百分點）", 0.24, lambda s: f"=(PL!G{PB[s]['comp']}/PL!C{PB[s]['comp']})^(1/4)-1", "投資人日", "", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "C. AI 先進封裝的市場口徑").font = BOLD; rr_ += 1
rec("FY2026 Amkor AI 營收 ÷ OSAT 先進封裝市場（GW × 0.5B）", None, lambda s: "=Units!C13", "投資人日 0.5B／GW；部署 GW 讀網通模型與橋接表", "隱含市占", fmt="0.0%")
rec("FY2027 Amkor AI 營收 ÷ OSAT 先進封裝市場", None, lambda s: "=Units!D13", "同上", "情境 A", fmt="0.0%")
rec("台積電 CoWoS 2027 需求 ÷ 可用產能（tsmc 成品）", None, lambda s: "=cow_util27", "tsmc/dist CoWoS 頁", "接近 100% → 後段委外需求上升（本模型委外比例 Assumed 上升的依據之一）", fmt="0%")
rec("FY2026 每顆加速器 Amkor AI 營收（US$）", None, pl("pu", 2026), "—", "對照：台積電模型每顆台積電內容 1.1–6.0 千美元（邏輯＋CoWoS）", fmt="#,##0.0")
RC.cell(rr_, 1, "D. 亞利桑那").font = BOLD; rr_ += 1
for y in (2027, 2028, 2029):
    rec(f"FY{y} 亞利桑那對毛利率的影響 vs 公司對營業利益率 −1～−2%（取 −1.5%）（百分點）", -0.015, pl("azimp", y), "1Q26 法說：2027 起 1–2%、2028 改善；2029 損益兩平（投資人日）", "", fmt="0.00%", pt=True)
RC.cell(rr_, 1, "E. 客戶集中").font = BOLD; rr_ += 1
rec("FY2027 通訊 ÷ 營收 vs FY2025 Apple 占營收 29.8%（百分點）", "=apple", pl("cmsh", 2027), "10-K", "通訊含 Android 與 Qualcomm；只看方向", fmt="0.0%", pt=True)
RC.column_dimensions["A"].width = 72
for c in "BCDEFGH": RC.column_dimensions[c].width = 11
RC.column_dimensions["I"].width = 40; RC.column_dimensions["J"].width = 60
RECON_LAST = rr_ - 1

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（SEC 申報為公司原文；法說內容經逐字稿與摘要；券商與資料商皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("公司：2Q26 新聞稿（SEC 8-K，2026-07-27；1H26、2Q26 損益、終端市場占比、3Q26 指引、資本支出）", PR2Q),
        ("公司：4Q25 新聞稿（SEC 8-K，2026-02-09；FY2025 損益、終端市場占比、先進／主流產品）", PR4Q),
        ("公司：FY2025 10-K（Apple 29.8%、Qualcomm 11.1%、前十大 72%、2.5D 與 HDFO 說明）", K10),
        ("公司：投資人日簡報（SEC 8-K，2026-05-21；2028、2030 目標、終端市場 CAGR、亞利桑那、0.5B／GW）", IDAY),
        ("公司：4Q25 法說逐字稿（Motley Fool；2.5D 與 HDFO 近三倍、亞利桑那第一期約一半、資產出售 30）", FOOL4Q),
        ("公司：1Q26 法說逐字稿（Motley Fool；AI 封裝三倍、亞利桑那稀釋 1–2%、CHIPS 400M＋35% 抵減）", FOOL1Q),
        ("公司（摘要）：MarketBeat 2Q26 法說重點（3Q 各終端市場、營業費用 140、NVIDIA、台積電合作）", MB2Q),
        ("公司：亞利桑那第二期、投資擴大至約 US$12B（2026-09-08）", "https://ir.amkor.com/node/24686"),
        ("公司：亞利桑那 US$7B 計畫（Business Wire 2025-10-06）", "https://www.businesswire.com/news/home/20251006108489/en"),
        ("公司：與 NVIDIA 策略合作（Business Wire 2026-07-23）；Reuters 經 The Star：US$1.5B", "https://www.thestar.com.my/tech/tech-news/2026/07/24/nvidia-amkor-strike-15-billion-chip-packaging-deal"),
        ("公司：與台積電長期合作（Business Wire 2026-06-16）", "https://www.businesswire.com/news/home/20260616574153/en/"),
        ("媒體：Manufacturing Dive（亞利桑那 2027 年中完工、2028 年初投產、CHIPS 407M）", "https://www.manufacturingdive.com/news/amkor-arizona-7-billion-semiconductor-tsmc-apple-nvidia/802297/"),
        ("媒體：Benzinga 經 Webull（2Q26 後股價 −12%、3Q 指引前共識 2.09B）", "https://www.webull.com/news/15305145166619648"),
        ("公司：歷年第四季新聞稿（EPS 2016–2022）", "https://www.sec.gov/Archives/edgar/data/1047127/000104712723000004/amkr123122erex-991.htm"),
        ("公司：4Q19、4Q20、4Q17 新聞稿（EPS 2016–2020）", "https://www.sec.gov/Archives/edgar/data/1047127/000104712720000003/amkr123119erex-991.htm"),
        ("資料商：stockanalysis（現價、近 12 月與前瞻 P/E、共識 FY2026、FY2021–25 財務）", SA),
        ("資料商：companiesmarketcap 年底 P/E", "https://companiesmarketcap.com/amkor-technology/pe-ratio/"),
        ("資料商：digrin 月股價（12 月未調整值）", "https://www.digrin.com/stocks/detail/AMKR/price"),
        ("資料商：MarketBeat 盈餘頁（共識 3Q26、FY2027）", "https://www.marketbeat.com/stocks/NASDAQ/AMKR/earnings/"),
        ("資料商：aaii（10-22 收盤 39.05、10 月 −26%、10-22 一家降評）", "https://www.aaii.com/investingideas/article/541165-why-amkor-technology-inc8217s-amkr-stock-is-down-804"),
        ("資料商：stocksguide（10-23 價格 39.30、目標價均值 71.40）", "https://stocksguide.com/en/forecast/Amkor-Technology-Inc-US0316521006"),
        ("市場層：tsmc、markets/network、markets/chip_bridge 成品（本 repo，唯讀）", f"{rel(TSMC_F)}；{rel(NET_F)}；{rel(BR_F)}"),
        ("待補（人工）：3Q26 財報（2026-10-26）；AI 先進封裝與 2.5D 營收金額；委外比例與份額的量化；亞利桑那支出時程；可轉債轉換價；共識 FY2027（付費）；前瞻 P/E 十年歷史（Bloomberg）", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("Amkor Technology（AMKR）收支與估值模型 v0.2.1（AI 半導體 Project：封測次產業）　2026-10-25", True),
 ("版本：v0.2.1（2026-10-25：補上檔空間級距、投資建議、重點觀察，數值不變）；v0.2（2026-10-25：tp_w_dcf 改 0.5；Comparable 同業移除 A 股；v0.1 初版）。Amkor 為全球第二大封測廠，承接台積電 CoWoS 後段（oS、測試）與 2.5D／HDFO 委外；亞利桑那廠為美國第一座量產先進封裝廠。日月光模型待 10-29 法說後建立，本版未讀。", False),
 ("模型命題：Amkor 的 AI 先進封裝營收＝AI 加速器顆數（tsmc 成品）× 後段委外比例 × Amkor 份額 × 每顆封測金額（隨封裝面積上升），FY2026 約占營收一成；其餘九成是通訊（Apple 占 29.8%）、車用與工業、消費與非 AI 運算。毛利率只有 14–19%，資本支出 2026 年約 US$2.5B（營收的三成以上），亞利桑那的啟動成本與折舊是 2027–29 毛利率的關鍵。", False),
 ("核心問題：AI 封裝的高成長能不能抵過通訊（Apple）停滯與亞利桑那折舊，讓 EPS 在 FY2027–28 持續成長；現價隱含什麼路徑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029（三年）。金額：百萬美元；EPS：美元（稀釋）。口徑：歸屬母公司淨利（GAAP）。3Q26 財報（2026-10-26）已納入。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("AI 先進封裝：tsmc 成品的加速器顆數 × 情境係數（2028–29）× 後段委外比例（Assumed）× Amkor 份額（Assumed）× 每顆封測金額（FY2026 校準，之後 × 封裝面積指數 ^ 0.5；面積指數＝tsmc 成品 CoWoS 片數 ÷ 顆數）。FY2026 的 AI 金額由運算營收與公司「AI 封裝約三倍」說法反推。", False),
 ("其他終端：通訊依情境（A +3%／B 0%／C −6% 於 FY2027），車用與工業 +10%、消費 +3%（公司投資人日 CAGR），非 AI 運算 +3%。亞利桑那第一期營收 FY2028–29 依情境（Assumed）。", False),
 ("毛利：本業毛利＝FY2026 錨點＋現金流通率 45%（Derived）× 營收增量 − 本業折舊增量（資本支出率 14%、年限 7 年）；亞利桑那毛利＝營收 × 55% − 固定現金成本 − 折舊（第一期 US$3.5B × (1 − 補助 35%) ÷ 12 年）。營業費用彈性 0.5；營業外、稅率 20%、股數持平。", False),
 ("校準：FY2026 ＝ 1–3Q26 實績＋4Q26 公司指引與法說（終端市場季增說法；毛利率 18.5%、營業費用 140 為假設）。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.4 起為標準版：無槓桿自由現金流 FCFF＋WACC，FY2027–32 明確期＋永續，三情境權重 0.3／0.5／0.2；明細見 DCF 頁）＋0.5 × Comparable 目標價（日月光、力成、京元電、矽格、南茂前瞻 P/E 中位數 × 12 個月後前瞻 EPS；不放 A 股）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。情境對應：A＝樂觀、B＝基準、C＝保守（原為顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字取自 SEC 8-K 與 10-K；法說內容經逐字稿與摘要；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) AI 先進封裝金額公司未揭露，FY2026 由「約三倍」說法反推，委外比例與份額是 Assumed；(2) 每顆封測金額只隨封裝面積變動，未分 2.5D、HDFO、測試；(3) 亞利桑那營收可能部分替代亞洲既有產能（Apple 晶片在美國封裝），本模型當作增量；(4) 亞利桑那支出時程、補助的會計處理未找到；(5) 本業毛利用單一現金流通率，未建稼動率；(6) 十年 P/E 與盈餘反向（低谷年高倍數），規則值偏向高估；(7) 共識 FY2027 只有單一來源且年度標示不明；(8) 亞利桑那第二期（合計約 12B）的支出與營收都未建；公司稱 2028–29 年資本支出仍在高檔，本模型那兩年約 1,250 百萬美元，可能偏低。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 14:00、14:17；既有數值與儲存格位置不變） ----------------
_UPW = [r_ for r_ in range(1, 60) if V.cell(r_, 1).value == "上檔空間：加權目標價"]
assert _UPW == [42], _UPW
GR_ROW, RC_ROW = 49, 50   # 0.3 結論後的空白預留列（不移動其他列）
for _r in (GR_ROW, RC_ROW):
    assert all(V.cell(_r, _c).value is None for _c in range(1, V.max_column + 1)), _r
V.cell(GR_ROW, 1, "上檔空間級距（六級，供分組）")
V.cell(GR_ROW, 2, '=IF(B42>0.5,"大於 50%",IF(B42>0.25,"25%–50%",IF(B42>=0,"0%–25%",IF(B42>=-0.25,"0%～−25%",IF(B42>=-0.5,"−25%～−50%","小於 −50%")))))').number_format = "@"
V.cell(GR_ROW, 5, "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
V.cell(RC_ROW, 1, "投資建議")
V.cell(RC_ROW, 2, '=IF(B42>0.5,"強力買進",IF(B42>0.25,"買進",IF(B42>=-0.25,"中立",IF(B42>=-0.5,"放空","強力放空"))))').number_format = "@"
V.cell(RC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
OBS = [
       "目標價 US$61.8（DCF 33.9、Comparable 相對倍數調整後 89.6 各半），比現價 35.66（2026-11-04）高 57.2%；Comparable 單獨為 +0%。",   # v0.4.2：第一句由 tools/relative_multiple 改為公式；刪除 v0.3 舊說明（第三輪修正第 22 點）
       "終端市場組合轉向運算與車用：3Q26 運算占 26%（年增 37%）、車用與工業 22%（年增 37%）、通訊降到 37%（年減 28%，SiP 由韓國移轉越南）。FY2026 EPS 2.58 → 2.49、FY2027 EPS A 3.10 → 2.87；情境 C 的 FY2028 EPS 2.14 比情境 A 的 3.71 低 42.3%，DCF 情境價值 45.7／31.9／21.2。",
       "4Q26 本模型營收 1,942.6、淨利 174.5，落在公司指引（營收 1,900–2,000、淨利 160–185）中段；公司稱 4Q 另有一個 HDFO CPU 與兩個 2.5D 專案量產。DCF 33.9 仍低於現價（ROE 低於折現率），上檔空間主要來自 Comparable。下一個檢驗點是 4Q26 財報（2027-02）。"
      ]   # 重點觀察（與 README.md 相同文字）
_n0 = RD.max_row
RD.cell(_n0 + 1, 1, "v0.2.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（Val 頁 0.3 結論加「上檔空間級距」「投資建議」兩列、README 頁加重點觀察三點；數值不變，既有儲存格位置不變）。")
RD.cell(_n0 + 2, 1, f'="投資建議："&Val!B{RC_ROW}&"（依上檔空間固定規則）"').font = BOLD
for _i, _t in enumerate(OBS, 1): RD.cell(_n0 + 2 + _i, 1, f"重點觀察 {_i}：" + _t)


# ---------------- 分部原則第 3 條（2026-10-28）：核對列與宣告（追加於工作表最後，不位移既有列，數值不變） ----------------
import os as _os2, sys as _sys2
_sys2.path.insert(0, _os2.path.join(_os2.path.dirname(_os2.path.dirname(_os2.path.abspath(__file__))), "tools", "segment_check"))
from addrow import add_check
add_check(Q, seg_rows=[5, 6, 7, 8], total_row=4, cols="BCDEFG", rnd=3, note="分部原則第 3 條（2026-10-28 追加）：終端市場別營收（公司揭露比重 × 營收）；分部宣告見 segments.json")
RD.cell(RD.max_row + 1, 1, "v0.2.2（2026-10-28）：分部原則重建（數值不變）。Q 頁最後追加核對列「檢查：分部合計 − 合併營收」；官方分部與子列宣告見 segments.json。")
if isinstance(RD.cell(1, 1).value, str): RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.2.1", "v0.2.2")

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "amkr")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
RD.cell(RD.max_row + 2, 1, "v0.3（2026-10-31）：滾入 3Q26 實績（2026-10-26 新聞稿：營收 1,990.6、毛利 363.5、營業利益 224.7、所得稅 39.0、淨利 190.6、EPS 0.76；終端市場 通訊 37%／運算 26%／車用與工業 22%／消費 15%；折舊攤提 187）；4Q26 四市場季增改為合計約 −2.4%（公司指引營收 1,900–2,000）。FY2026 EPS 2.58 → 2.49；加權目標價 66.4 → 61.8，投資建議維持強力買進。")
apply_in_layout.apply(wb, "v0.2.3", "2026-10-30")  # v0.2.3：In 頁版面（個股模型原則第 8 節；數值不變）
import re as _re
for _r in range(4, IN.max_row + 1):   # v0.4.2（第三輪修正第 15、23 點）：表頭統一順利／平平／不如預期；收斂法列名中性
    if str(IN.cell(_r, 1).value or "").startswith("情境驅動對照"):
        for _j, _h in zip((4, 5, 6), ("情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）")): IN.cell(_r + 1, _j).value = _h
    if str(IN.cell(_r, 1).value or "").startswith("scn_fade"): IN.cell(_r, 2).value = _re.sub(r"（[^）]*）$", "", str(IN.cell(_r, 2).value))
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
    for c in range(1, 10 + 1): SE.cell(t0 + 1, c, SE.cell(3, c).value).font = BOLD
    put_case(t0 + 2, "基準（情境 A；同第 4 列）", "PL 區塊 A", PB["A"], "PL!")
    put_case(t0 + 3, "情境 B（本案例的底）", f"{UMB_T}；通訊較弱", PB["B"], "PL!")
    put_case(t0 + 4, "Wattonomics 錨定", "情境 B；FY2027 起 AI 加速器顆數 × wta_27／wta_28／wta_29（mf 年別 dict）", RW, "")
    SE.cell(t0 + 5, 1, "差異%：Wattonomics 錨定 ÷ 基準 − 1"); SE.cell(t0 + 6, 1, "差異%：Wattonomics 錨定 ÷ 情境 B − 1")
    for c in "CDEGHI":
        for rr, rb in ((t0 + 5, t0 + 2), (t0 + 6, t0 + 3)):
            SE[f"{c}{rr}"] = f"=IFERROR({c}{t0 + 4}/{c}{rb}-1,\"\")"; SE[f"{c}{rr}"].number_format = "0.0%"
    SE.cell(t0 + 7, 1, WTA_NOTE)
    SE.cell(t0 + 8, 1, "FY2030–FY2032 收斂欄沿用本模型延伸表收斂法（由 FY2029 收斂），不另乘係數。")
    SE.cell(t0 + 9, 1, "目標價：Sens 頁目標價參數表只動 DCF 參數（WACC、β、ERP、g、RONIC、資本支出、營運資金、權益投資、終值替代法、權重），不逐案例重算 DCF，本案例不列目標價。")
    return RW
wta_in_rows(); WTA_R = wta_sens()   # v0.13：放在 In 版面套用之後，確保在 In 頁最後
# ---------------- v0.4（2026-11-05）：DCF 標準版＋README 展示層與命題回覆（個股 HTML 版面規格 v1.0） ----------------
def XF(*parts):
    out = []
    for p_ in parts:
        if isinstance(p_, tuple): out.append(p_[0]); continue
        t_ = p_.replace('"', '""')
        out += [f'"{t_[i:i + 200]}"' for i in range(0, len(t_), 200)]
    return "=" + "&".join(out)
_SP = '"+0.0%;-0.0%"'
_B = lambda k, c="B": f"Val!{c}{T[k]}"
_E = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"
_AI = lambda s_, y: f"PL!{FC[y]}{PB[s_]['aish']}"
_GM = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'gm')]}"
_AZ = lambda s_, y: f"PL!{FC[y]}{PB[s_]['azimp']}"
_T = lambda x, f="0.0": (f'TEXT({x},"{f}")',)
_3 = lambda f: [z for s_ in SC for z in (((f(s_),),) if s_ == "A" else ("／", (f(s_),)))]
_rec = f"Val!B{RC_ROW}"
_PMED10 = "Val!B" + str(next(r_ for r_ in range(1, V.max_row + 1) if str(V.cell(r_, 1).value or "").startswith("同業 10 年中位數的中位數")))
_ST = lambda k: f"Sens!{'D' if k[1] == 'lo' else 'F'}{_tvs[0] + k[0]}"   # 目標價參數表：0 WACC、1 β、2 ERP、3 g、4 RONIC、5 資本支出、6 營運資金、7 權益投資、8 終值替代法、9 DCF 權重
_CS = {nm: 5 + n for n, (nm, *_x) in enumerate(cases)}
_SE = lambda nm: f"Sens!J{_CS[nm]}"
_rmx = next(r_ for r_ in range(1, V.max_row + 1) if str(V.cell(r_, 1).value or "").startswith("Comparable 目標價（相對倍數調整後）"))
RD["A1"] = str(RD["A1"].value) + "；v0.4.3（2026-11-06）現價與同業報價改 2026-11-05 收盤、情境名稱改回樂觀／基準／保守；v0.4.2（2026-11-06）第三輪修正：stub 期改 Q 頁 4Q26、現價與同業報價統一 2026-11-04；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），README 新增展示層與命題回覆、HTML 改用新版面 v1.0；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
RD.cell(RD.max_row + 2, 1, XF("v0.4（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md）：FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現，終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）；ke＝rf＋β × ERP，rf ",
    "5.00%（美國 10 年期公債）、β 2.30（自算 US 半導體產業無槓桿 β 1.88（Blume 調整）依市值 D/E 重新加槓桿）、ERP 5%，g＝MIN(3%, rf)＝3.0%"
    "。FY2027–29 的資本支出與折舊直接取推導區塊（本業＋亞利桑那），FY2030 起收斂到穩態（資本支出 12.6%、折舊 10.9%）。新增 DCF 頁；Sens 目標價參數改為 WACC、β、ERP、g、RONIC、資本支出、營運資金、權益投資、終值替代法與 DCF 權重；刪除 tp_r、tp_roe。"
    "README 新增「展示層」「命題回覆」兩段，HTML 改用個股 HTML 版面規格 v1.0。新舊對照（v0.3 → v0.4；v0.4 當時數值，本版見下一列 v0.4.1）：DCF 目標價 33.90 → 19.33，加權目標價 61.77 → 54.49"
    "，上檔空間 +57.2% → +38.6%，投資建議 強力買進 → 買進。DCF 差異拆解（建置時以 DCF 頁明細依序替換計算，美元／股）：現金流口徑改 FCFF（仍 r 10%、g 4%）+4.9；折現率改 WACC 14.0%、g 改 3.0% −19.8；終值改價值驅動式 +0.7；扣期間股利 −0.3。FCFF 每股合計（FY2027–32 未折現）A 12.4／B 8.0／C 4.2，舊股東現金流 15.1／11.8／8.2。PL、Comparable 不變。"))
RD.cell(RD.max_row + 1, 1, "v0.4.1（2026-11-05）：第二輪修正（工作單 2026-11-05 23:20；Andy 23:16 定案）。(1) β 改用自算「封測」組（6 家中位數 1.531，Blume 調整 1.356；原 US 半導體 1.884），重新加槓桿 2.30 → 1.66；β 敏感度改 β_u ∓ 0.3。(2) 共用模組 tools/fcff_dcf.py v2：FY2027–29 折舊、資本支出讀推導區塊列；"
    "資產負債表日 2026-09-30，淨現金滾到評價日：淨現金與投資 −372＋stub 期 FCFF（當時用 FY2027 FCFF × 0.252 年；情境 B −299；v0.4.2 改 Q 頁 4Q26）＝−672（百萬美元）。新舊對照（v0.4 → v0.4.1，當時數值）：WACC 13.97% → 11.44%，DCF 目標價 19.33 → 24.70，加權目標價 54.49 → 57.17，上檔空間 +38.6% → +45.5%，投資建議 買進 → 買進。")
RD.cell(RD.max_row + 1, 1, 'v0.4.2（2026-11-06）：第三輪修正（合併前）。(1) Stub 期 FCFF 改用 Q 頁 4Q26 季度數，資本支出＝FY2026 指引約 2,500（3Q26 由 2.5–3.0B 更新）− 前三季實績 1,236.8＝1,263.2，4Q26 FCFF -864.9（百萬美元；v0.4.1 誤用 FY2027 FCFF × stub_frac，情境 B −299）。(2) 現價與同業報價統一 2026-11-04 收盤：現價 39.30 → 35.66 美元；同業 P/E 依收盤比例換算（同業 10 月以來跌 4%–34%），中位數 22.1 → 17.2。上游：tsmc v0.5.2（PR #356）成品。新舊對照（v0.4.1 → v0.4.2，當時數值）：DCF 目標價 24.70 → 22.26，加權目標價 57.17 → 44.29，上檔空間 +45.5% → +24.2%，投資建議 買進 → 中立。')
# v0.4.3（2026-11-06）：工作單 px1105（第 35 點價格、情境名稱改回）
RD.cell(RD.max_row + 1, 1, XF("v0.4.3：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守。新舊對照（v0.4.2 → v0.4.3）：現價 35.66 → ", _T("px", "0.00"), " 美元，同業前瞻 P/E 中位數 17.2 → ", (f'TEXT({_B("pmed")},"0.0")',),
    "，DCF 目標價 22.26 → ", (f'TEXT({_B("dcftp")},"0.00")',), "，加權目標價 44.29 → ", (f'TEXT({_B("tpw")},"0.00")',), "，上檔空間 +24.2% → ", (f'TEXT({_B("upw")},{_SP})',), "，投資建議 中立 → ", (_rec,), "。上游：tsmc 成品 " + os.path.basename(TSMC_F) + "。"))
RD.cell(_n0 + 4, 1, XF("重點觀察 2：終端市場組合轉向運算與車用（3Q26 運算占 26%、車用與工業 22%、通訊降到 37%）。情境 C 的 FY2028 EPS ", (f'TEXT({_E("C", 2028)},"0.00")',), " 比情境 A 的 ", (f'TEXT({_E("A", 2028)},"0.00")',),
    " 低 ", (f'TEXT(1-{_E("C", 2028)}/{_E("A", 2028)},"0.0%")',), "；標準版 DCF 情境價值（推到 12 個月後）", *_3(lambda s_: f'TEXT(Val!{dict(zip(SC, "BCD"))[s_]}{T["dcf12"]},"0.0")'), "。"))
RD.cell(_n0 + 5, 1, XF("重點觀察 3：4Q26 公司指引營收 1,900–2,000、淨利 160–185（百萬美元）；公司稱 4Q 另有一個 HDFO CPU 與兩個 2.5D 專案量產。標準版 DCF ", (f'TEXT({_B("dcftp")},"0.0")',), (f'IF({_B("dcftp")}<px," 低於"," 高於")',), "現價（WACC ", _T("wacc", "0.0%"),
    "），", (f'IF({_B("dcftp")}<px,"上檔空間全部來自 Comparable","上檔中 DCF 占 "&TEXT(tp_w_dcf*({_B("dcftp")}-px)/({_B("tpw")}-px),"0%")&"、Comparable 占 "&TEXT((1-tp_w_dcf)*(tp_comp_adj-px)/({_B("tpw")}-px),"0%"))',), "。下一個檢驗點是 4Q26 財報（2027-02）。"))
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.4 起；上方各列原文保留給下游）").font = Font(bold=True); r += 1
RD.cell(r, 1, "命題：Amkor 的 AI 先進封裝營收＝AI 加速器顆數 × 後段委外比例 × Amkor 份額 × 每顆封測金額，約占營收一成；其餘九成是通訊（Apple）、車用與工業、消費與非 AI 運算；亞利桑那廠的啟動成本與折舊壓毛利率。以下三個問題依序回答。"); r += 1
RD.cell(r, 1, "命題 1：AI 封裝能不能抵過通訊停滯。AI 先進封裝占營收由 FY2026 升到多少，EPS 在 FY2027–FY2028 能不能持續成長。"); r += 1
RD.cell(r, 1, "命題 2：亞利桑那的代價。第一期投產前後的啟動成本與折舊，對 FY2027–FY2029 毛利率的影響有多大。"); r += 1
RD.cell(r, 1, "命題 3：每股值多少。用 DCF 與同業倍數（含 Amkor 相對同業的長期倍數比）算出的目標價是高是低。"); r += 1
RD.cell(r, 1, XF("重點 1：合理價值高於現價，投資建議", (_rec,), "。加權目標價約 ", (f'TEXT({_B("tpw")},"0.00")',), " 美元，比現價 ", _T("px", "0.00"), " 美元高 ", (f'TEXT({_B("upw")},"0.0%")',),
    "。拆解這段上檔：Comparable（相對倍數調整後 ", _T("tp_comp_adj", "0.00"), "）貢獻 ", (f'TEXT((1-tp_w_dcf)*(tp_comp_adj-px)/px,{_SP})',), "、標準版 DCF（", (f'TEXT({_B("dcftp")},"0.00")',), "）貢獻 ", (f'TEXT(tp_w_dcf*({_B("dcftp")}-px)/px,{_SP})',),
    (f'IF({_B("dcftp")}<px,"，DCF 低於現價，上檔全部來自 Comparable","，主因是"&IF((1-tp_w_dcf)*(tp_comp_adj-px)>=tp_w_dcf*({_B("dcftp")}-px),"Comparable","DCF")&"（占上檔比例較大）")',), "。Comparable 內部：同業前瞻 P/E 中位數 ", (f'TEXT({_B("pmed")},"0.0")',), " 倍高於現價對同一 12 個月後前瞻 EPS（", (f'TEXT({_B("feps")},"0.00")',), "）的 ", (f'TEXT(px/{_B("feps")},"0.0")',),
    " 倍，再乘 Amkor 相對同業的長期倍數比 ", _T("rm_factor", "0.00"), "；不做這個調整，只看 Comparable（市場主流同業法）為 ", (f'TEXT({_B("comptp")},"0.00")',), "（", (f'TEXT({_B("upc")},{_SP})',), "）。"
    "注意：同業目前前瞻 P/E 中位數 ", (f'TEXT({_B("pmed")},"0.0")',), " 倍約為同業自身 10 年前瞻倍數中位數 ", (f'TEXT({_PMED10},"0.0")',), " 倍的 ", (f'TEXT({_B("pmed")}/{_PMED10},"0.0")',), " 倍（同業倍數處於歷史高檔），Comparable 會隨同業倍數回落而下降。")); r += 1
RD.cell(r, 1, XF("重點 2：AI 封裝成長快，但占營收仍低。AI 先進封裝占營收 FY2026 約 ", (f'TEXT({_AI("B", 2026)},"0.0%")',), "，FY2028 三情境 ", *_3(lambda s_: f'TEXT({_AI(s_, 2028)},"0.0%")'),
    "；FY2027 EPS ", *_3(lambda s_: f'TEXT({_E(s_, 2027)},"0.00")'), " 美元、FY2028 ", *_3(lambda s_: f'TEXT({_E(s_, 2028)},"0.00")'), " 美元。委外比例、份額與每顆金額彈性皆為假設；AI 部署 ×0.8／×1.2 使情境 A 的 FY2028 EPS ",
    (f'TEXT(Sens!J{_CS["AI 部署 ×0.8"]},{_SP})',), "／", (f'TEXT(Sens!J{_CS["AI 部署 ×1.2"]},{_SP})',), "（Sens 主表為情境 A 的 EPS 敏感度）。")); r += 1
RD.cell(r, 1, XF("重點 3：亞利桑那在 FY2027–FY2028 是成本、FY2029 才改善。亞利桑那毛利 ÷ 營收（情境 B）FY2027 ", (f'TEXT({_AZ("B", 2027)},"+0.0%;-0.0%")',), "、FY2028 ", (f'TEXT({_AZ("B", 2028)},"+0.0%;-0.0%")',), "、FY2029 ", (f'TEXT({_AZ("B", 2029)},"+0.0%;-0.0%")',),
    "；毛利率三情境 FY2028 約 ", *_3(lambda s_: f'TEXT({_GM(s_, 2028)},"0.0%")'), "。亞利桑那邊際貢獻率、固定成本、補助比例與 FY2027 支出比例皆為假設。")); r += 1
RD.cell(r, 1, XF("重點 4：標準版 DCF（無槓桿自由現金流折現）目標價 ", (f'TEXT({_B("dcftp")},"0.0")',), " 美元（舊法股東現金流 33.9 美元；v0.4 為 19.3 美元，v0.4.1 β 改封測組；見 README 頁版本說明）。"
    "折現率：WACC ", _T("wacc", "0.0%"), "（股權成本 ", _T("ke", "0.0%"), "＝rf ", _T("rf", "0.00%"), " ＋ β ", _T("beta", "0.00"), " × ERP 5%；β 為 自算封測產業 β 依市值 D/E 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），高於舊法 10%。"
    "終值現值占企業價值 A／B／C ", *_3(lambda s_: f'TEXT(Val!{dict(zip(SC, "BCD"))[s_]}{SDCF["tvsh"]},"0%")'), (f'IF(OR(Val!B{SDCF["tvsh"]}>0.8,Val!C{SDCF["tvsh"]}>0.8,Val!D{SDCF["tvsh"]}>0.8),"（有情境超過 80%：DCF 價值大部分來自終值）","（皆未超過 80%）")',), "、情境 B 隱含終值 EV／EBITDA ", (f'TEXT(Val!C{SDCF["mult"]},"0.0")',), " 倍。DCF 參數案例（以加權目標價為基準）：β 低／高 ", (f'TEXT({_ST((1, "lo"))},{_SP})',), "／", (f'TEXT({_ST((1, "hi"))},{_SP})',),
    "、WACC −1pt／＋1pt ", (f'TEXT({_ST((0, "lo"))},{_SP})',), "／", (f'TEXT({_ST((0, "hi"))},{_SP})',), "、DCF 權重 0.3／0.7 ", (f'TEXT({_ST((9, "lo"))},{_SP})',), "／", (f'TEXT({_ST((9, "hi"))},{_SP})',), "。")); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上面三個命題）").font = Font(bold=True); r += 1
RD.cell(r, 1, XF("AI 封裝能抵過通訊停滯嗎？答：情境 A、B 可以，情境 C 不行。EPS FY2027 → FY2028：", *_3(lambda s_: f'TEXT({_E(s_, 2027)},"0.00")&" → "&TEXT({_E(s_, 2028)},"0.00")'),
    " 美元（情境 A／B／C）；AI 先進封裝占營收 FY2028 ", *_3(lambda s_: f'TEXT({_AI(s_, 2028)},"0.0%")'), "。情境 C 的顆數下修與通訊下滑為假設。")); r += 1
RD.cell(r, 1, XF("亞利桑那的代價多大？答：FY2027 啟動成本使毛利率約 ", (f'TEXT({_AZ("B", 2027)},"+0.0%;-0.0%")',), "（情境 B，亞利桑那毛利 ÷ 營收），FY2028 投產後 ", (f'TEXT({_AZ("B", 2028)},"+0.0%;-0.0%")',), "、FY2029 ", (f'TEXT({_AZ("B", 2029)},"+0.0%;-0.0%")',),
    "；補助比例低（20%）時情境 A 的 FY2028 EPS ", (f'TEXT({_SE("亞利桑那補助 20%")},{_SP})',), "。")); r += 1
RD.cell(r, 1, XF("每股值多少？答：加權目標價約 ", (f'TEXT({_B("tpw")},"0.00")',), " 美元（DCF ", (f'TEXT({_B("dcftp")},"0.00")',), "、Comparable 相對倍數調整後 ", _T("tp_comp_adj", "0.00"), "，權重各半），比現價 ", _T("px", "0.00"), " 高 ", (f'TEXT({_B("upw")},"0.0%")',),
    "，投資建議", (_rec,), "；只看 Comparable（市場主流同業法）為 ", (f'TEXT({_B("comptp")},"0.00")',), "，市場共識目標價 ", _T("cons_tp", "0.00"), "。", (f'IF({_B("dcftp")}<px,"標準版 DCF 低於現價，結論依賴同業倍數。","標準版 DCF 也高於現價。")',))); r += 1
r += 1
RD.cell(r, 1, "展示層輔助：Comparable 目標價（相對倍數調整後）的上檔空間（HTML 估值表用；加權目標價使用的 Comparable 即此值）")
RD.cell(r, 2, "=tp_comp_adj/px-1").number_format = "0.0%"
# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 amkr/coord_alt.json）；v0.4.4 起版面 v1.3、C0 實績（amkr/v044_post.py）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD
if COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL):
    COORD.stamp(wb, "v0.4.3", "v0.4.4", "2026-11-14")
if os.environ.get("AMKR_SENS") != "1":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v044_post as V44
    print(V44.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL))
# v0.4.5（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（amkr/px1113_post.py；只改價格輸入與說明文字）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1113_post as P1113  # noqa: E402
_N1113 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "px1113_note.txt"), encoding="utf-8").read().strip() if os.path.exists(os.path.join(os.path.dirname(os.path.abspath(__file__)), "px1113_note.txt")) else "v0.4.5（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）。"
print(P1113.apply(wb, os.path.dirname(os.path.abspath(__file__)), dict(ver="v0.4.5", old_ver="v0.4.4", tk="AMKR", note=_N1113 + " ")))
# v0.4.6（2026-11-21）：工作單 px1120——現價與同業報價改 2026-11-20 收盤（amkr/px1120_post.py；只改價格輸入與說明文字）
import px1120_post as P1120  # noqa: E402
_P1120F = os.path.join(os.path.dirname(os.path.abspath(__file__)), "px1120_readme.txt")
_N1120 = open(_P1120F, encoding="utf-8").read().strip() if os.path.exists(_P1120F) else "v0.4.6（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120）。"
print(P1120.apply(wb, os.path.dirname(os.path.abspath(__file__)), dict(ver="v0.4.6", old_ver="v0.4.5", tk="AMKR", note=_N1120 + " ")))
# v0.4.7（2026-12-06，Gemini G-A01 第 15 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.4.6', ver='v0.4.7', built="2026-12-06", note='更正（Gemini G-A01 第 15 批 A01-amkr-01、02、03）——(1) 債務改本金 2,495.821 百萬美元（10-Q 附註 11；原帳面 2,466.96，差未攤銷折價與發行成本 28.586）；(2) 情境 B 顆數係數說明文字改讀 In 頁 um28_B、um29_B（原寫死 ×0.8／0.85）；(3) Coord 頁上游版號改讀現行台積電成品與 Wattonomics CURRENT（原寫死 v0.5.4、v0.3.2）。以 12 月 4 日收盤 33.31 計加權目標價 36.60 → 36.54，中立不變', short='債務改本金、情境係數與上游版號文字改讀現行值（Gemini G-A01 第 15 批）'))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
import ver_note as _vn; print(_vn.apply(wb, prev="v0.4.7", ver="v0.4.8", built="2026-12-21", note="Comparable 同業南茂（8150.TW）前瞻 P/E 接上每週換價（原停在 11 月 20 日收盤 61；Gemini G-A01R2 amkr-01）", short="南茂前瞻 P/E 接上每週換價"))  # v0.4.8
print(_vn.apply(wb, prev="v0.4.8", ver="v0.5", built="2026-12-25", note="假設對齊公司 3Q26 財報與法說——(1) 4Q26 運算季增 5% → 12%、消費季減 5% → 15%，改用公司法說說法，四市場合計貼近指引中點 1,950 百萬美元；(2) 每增加 1 元營收帶來的現金毛利 0.40 → 0.45，因為 2026 下半年已實現的比率高於原假設；(3) 五家同業倍數改用跨檔共用的未來 12 個月每股盈餘（矽格是中位數，用的是財報前舊值），同業法改以目標時點起算未來 12 個月；(4) 3Q26 折舊改用實績 186.6 百萬美元。舊值、單獨影響與各種讀法見資料夾 README.md 與 Sens 頁末表", short="4Q26 分市場改用公司法說、現金流通率改 0.45、同業倍數改共用表"))  # v0.5（見 README.md）
# 第二輪（2026-12-25）：同業倍數照共用表（收盤 ÷ 未來 12 個月每股盈餘，跨檔同值）；目標時點與前瞻權重由現價日自動算
def _round2(wb):
    V, I = wb["Val"], wb["In"]
    for r, f, e in ((28, '=(2*457/33.026299)/(39.91/26.99)', 'ADS 換算：3711.TW 收盤 × 2 ÷ 美元匯率 ÷ ADS 前瞻 EPS 1.479 美元（stockanalysis 2026-10-26：收盤 39.91 ÷ Forward PE 26.99）。3Q26 財報前舊值；財報後共識沒有找到。五家中最高，不決定中位數'), (29, '=181.5/(18.4066/1)', '收盤 ÷ 未來 12 個月 EPS 18.41 元（FactSet 共識中位數，鉅亨網 2026-10-28，8 位：2026 年 12.90、2027 年 18.53 加權；https://news.cnyes.com/news/id/6639658）'), (30, '=157.5/(12.9113/1)', '收盤 ÷ 未來 12 個月 EPS 12.91 元（FactSet 共識中位數，鉅亨網 2026-11-13，15 位：2026 年 8.06、2027 年 13.02 加權；https://news.cnyes.com/news/id/6661231；3Q26 財報後）'), (31, '=128/(11.0515/1)', '收盤 ÷ 前瞻 EPS 11.05 元（stockanalysis 統計頁 2026-10-02：257.5 ÷ Forward PE 23.3）。3Q26 財報前舊值，偏低的可能性大；一家本土投顧 2026-10-07 的估計換算是 14.6 元（單一來源；https://www.ftnn.com.tw/news/585445），用它的結果並列在 README 與閱讀頁'), (32, '=61/(5.7971/1)', '收盤 ÷ 前瞻 EPS 5.797 元（stockanalysis 統計頁 2026-10-08：128.0 ÷ Forward PE 22.08）。3Q26 財報前舊值；財報後共識沒有找到'),):
        assert V.cell(r, 1).value and V.cell(r, 6).value == "Interested-party", (r, V.cell(r, 1).value)
        V.cell(r, 3).value = f; V.cell(r, 4).value = "2026-11-20"; V.cell(r, 5).value = e
    assert all(V.cell(36, c).value is None for c in range(1, 7)), "Val 第 36 列不是空列"
    V["A36"] = "目標時點起算未來 12 個月：FY2027／FY2028／FY2029 的權重"
    V["F36"] = "=DATE(2026,11,20)"; V["F36"].number_format = "yyyy-mm-dd"
    V["B36"] = "=MAX(0,DATE(2027,12,31)-F36-365)/365"; V["D36"] = "=MAX(0,F36+365-DATE(2027,12,31))/365"; V["C36"] = "=1-B36-D36"
    V["E36"] = "F 欄＝現價日（每週換價時自動更新）；目標時點＝現價日＋365 天"
    for c in "BCD": V[c + "36"].number_format = "0.0%"
    for n, c in (("px_date", "F"), ("fwd_w27", "B"), ("fwd_w28", "C"), ("fwd_w29", "D")):
        wb.defined_names[n] = DefinedName(n, attr_text=f"Val!${c}$36")
    import json as _js; _S, _r = wb["Sens"], wb["Sens"].max_row + 3   # 合理讀法並列（kyec/readings.py 的整本重算快照）
    _p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "readings.json")
    if os.path.exists(_p):
        _J = _js.load(open(_p, encoding="utf-8")); _S.cell(_r, 1, "合理讀法並列（第二輪；換掉該項輸入後整本重算的快照，kyec/readings.py；不回饋計算）").font = Font(bold=True)
        for _j, _h in enumerate(("讀法", "加權目標價", "相對現價", "快照狀態"), 1): _S.cell(_r + 1, _j, _h).font = Font(bold=True)
        for _i, _d in enumerate(_J, _r + 2):
            _S.cell(_i, 1, _d["label"]); _S.cell(_i, 2, _d["tp"]).number_format = "#,##0.00"; _S.cell(_i, 3, f"=B{_i}/px-1").number_format = "+0.0%;-0.0%"
        _S.cell(_r + 2, 4, f'=IF(ABS(B{_r + 2}/Val!B39-1)<0.0005,"CURRENT","STALE")')
_round2(wb)
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "amkr")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("AMKR_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE, "UN_NOTE": UN_NOTE, "T": T, "T10": T10, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0},
              open(os.environ["AMKR_ROWMAP"], "w"), ensure_ascii=False, indent=1)
