# 創意電子（3443.TW）收支與估值模型 v0.1.1（AI 半導體 Project：運算層，ASIC 設計服務＋量產；台積電體系；樣板 mediatek/、結構參考世芯 alchip 分支、mrvl/）
# 用法：python3 guc/build_guc.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；每顆價格：千美元（US$K）；EPS：新台幣（基本）。
# 營收＝NRE（委託設計）＋量產（turnkey：晶圓、封裝、測試轉售，毛利率低）。本模型拆成四塊：
#   (1) Google 自研 Arm CPU（Axion）量產＝Google TPU 顆數（tsmc 成品）× CPU 對 TPU 配比 × 創意份額 × 每顆營收 × k_c × 匯率
#   (2) AI ASIC 量產（其他 ASIC：Maia 等）＝其他 ASIC 顆數（tsmc 成品）× 創意份額 × 每顆核心售價（avgo 成品 core_oth）× k_o × 匯率
#   (3) 車用（含北美車用客戶 AI 晶片）：FY2026 錨點 × 情境倍數
#   (4) 其他（NRE＋BMC、SSD 控制器、加密貨幣等量產）：簡化成長率
import sys, os, glob, re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True      # 不在上游資料夾寫入 __pycache__（上游唯讀）
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import cycle_position as CP
import fcff_dcf as FD   # v0.3：標準版 DCF（無槓桿自由現金流＋WACC）共用模組（tools/fcff_dcf.py，原樣取自 NVIDIA v0.3）
import valuation_rule as VR
import market as MEM

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
XP = ("tpu", "oth")
PNAME = {"tpu": "Google TPU", "oth": "其他 ASIC（MTIA、Maia、Ascend 等）"}

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
TSMC_F = only("tsmc/dist/*.xlsx"); AVGO_F = only("avgo/dist/*.xlsx"); MRVL_F = only("mrvl/dist/*.xlsx"); MTK_F = only("mediatek/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith(("u_tpu", "u_oth", "g29_tpu", "g29_oth", "um"))):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
for k in XP:
    assert all(f"u_{k}_{y}" in TS for y in (26, 27, 28)) and f"g29_{k}" in TS, k
for s in SC:      # 情境與行業一致：tsmc 顆數係數＝markets/memory SCEN_UNITS（同一字母）
    assert abs(TS[f"um28_{s}"][0] - MEM.SCEN_UNITS[s][0]) < 1e-12 and abs(TS[f"um29_{s}"][0] - MEM.SCEN_UNITS[s][1]) < 1e-12, s
for k in XP:
    UT = [u_ for kk, nm, u_, g, t, sr in MEM.UNITS if kk == k][0]
    for i, y in enumerate((26, 27, 28)):
        assert abs(TS[f"u_{k}_{y}"][0] - UT[i]) < 1e-12, (k, y)      # tsmc 與 markets/memory 同一份顆數
AV = {}
for r in openpyxl.load_workbook(AVGO_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith(("core_", "sh_", "u_"))):
        AV[k] = ((r[3].value, r[4].value, r[5].value), f"{rel(AVGO_F)}｜In!E{r[0].row}")
for k in XP:
    for y in (26, 27, 28):
        assert abs(AV[f"u_{k}_{y}"][0][1] - TS[f"u_{k}_{y}"][0]) < 1e-9, (k, y)   # avgo 與 tsmc 同一份顆數
AVU = {}      # avgo Units 頁：Broadcom 顆數（對照）
for r in openpyxl.load_workbook(AVGO_F, data_only=True)["Units"].iter_rows(min_row=4, max_row=20):
    if r[0].value: AVU[str(r[0].value)] = r[0].row
MV = {}
for r in openpyxl.load_workbook(MRVL_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith(("msh_tpu", "msh_oth")):
        MV[k] = ((r[3].value, r[4].value, r[5].value), f"{rel(MRVL_F)}｜In!E{r[0].row}")
assert len(MV) == 6, MV.keys()
MK = {}
for r in openpyxl.load_workbook(MTK_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith(("mtk_tpu", "mtk_oth")):
        MK[k] = ((r[3].value, r[4].value, r[5].value), f"{rel(MTK_F)}｜In!E{r[0].row}")
assert len(MK) == 6, MK.keys()

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B）；每顆價格：千美元（US$K）；顆數：百萬顆；匯率：新台幣／美元。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間，不當點估計（放情境或 Sens）。SemiAnalysis 未使用。公司財報與法說內容多取自媒體轉述（公司自 2026 年起不再給季度區間指引）；公司說法為 Interested-party；券商、資料商、媒體為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
UDN2 = "https://udn.com/news/story/7252/9661575"
CT2 = "https://www.ctee.com.tw/news/20260731701051-430201"
UAG = "https://uanalyze.com.tw/articles/3528855768"
UA1 = "https://uanalyze.com.tw/articles/5074646989"
SEP26 = "https://finance.technews.tw/2026/10/05/guc-3443-202609-financial-report/"
UDN10 = "https://money.udn.com/money/amp/story/5607/9800312"
UDN9 = "https://money.udn.com/money/amp/story/5607/9741296"
UDN4 = "https://money.udn.com/money/amp/story/5607/9468975"
UDN1 = "https://money.udn.com/money/story/5607/9296878"
MS5 = "https://technews.tw/2026/05/05/ms-see-guc-2026-q1/"
BOFA5 = "https://technews.tw/2026/05/08/bofa-see-guc-2026/"
SA = "https://stockanalysis.com/quote/tpe/3443/"
SAF = "https://stockanalysis.com/quote/tpe/3443/forecast/"
SAI = "https://stockanalysis.com/quote/tpe/3443/financials/"
SAR = "https://stockanalysis.com/quote/tpe/3443/financials/ratios/"
SAH = "https://stockanalysis.com/quote/tpe/3443/history/"
SDOG = "https://statementdog.com/analysis/3443/eps"
HIS = "https://histock.tw/stock/3443/%E6%AF%8F%E8%82%A1%E7%9B%88%E9%A4%98"
URLNAME = {UDN2: "經濟日報 2026-07-30（2Q26 財報）", CT2: "工商時報 2026-07-31（2Q26 EPS、外資估計）", UAG: "優分析 2026-09-22（法說指引轉述）", UA1: "優分析 2026-01-30（4Q25 法說轉述）",
           SEP26: "科技新報（9 月營收，2026-10-05）", UDN10: "經濟日報 2026-10-07（3Q26 營收、CPU 出貨估計）", UDN9: "經濟日報 2026-09-08（CPU 出貨估計）",
           UDN4: "經濟日報 2026-04-28（本國投顧：2027 營收結構）", UDN1: "經濟日報 2026-01-31（FY2025 營收結構）", MS5: "科技新報 2026-05-05（摩根士丹利）", BOFA5: "科技新報 2026-05-08（美銀）",
           SA: "stockanalysis.com", SAF: "stockanalysis.com 共識頁", SAI: "stockanalysis.com 財報頁", SAR: "stockanalysis.com 比率頁", SAH: "stockanalysis.com 股價歷史", SDOG: "財報狗", HIS: "HiStock"}

sec("A. AI 加速器顆數（tsmc 成品；與 HBM、台積電、Broadcom、Marvell、聯發科模型同一份；情境係數讀台積電模型＝markets/memory SCEN_UNITS，不另訂）")
for k in XP:
    for i, y in enumerate((26, 27, 28)):
        inp(f"u_{k}_{y}", f"{PNAME[k]} 顆數 CY20{y}", "百萬顆", None, TS[f"u_{k}_{y}"][0], None, "Interested-party" if k == "tpu" else "Derived／Assumed",
            TS[f"u_{k}_{y}"][1], "avgo 成品同值、markets/memory UNITS 同值（建置時檢查）" if i == 0 else "同上")
    inp(f"g29_{k}", f"{PNAME[k]} CY2029 顆數成長", "%", None, TS[f"g29_{k}"][0], None, "Assumed", TS[f"g29_{k}"][1], "markets/memory 無 2029；沿用台積電模型")
for s in SC:
    for y in (28, 29):
        inp(f"um{y}_{s}", f"情境 {s}：CY20{y} 顆數 ÷ 基準", "x", None, TS[f"um{y}_{s}"][0], None, "Assumed", TS[f"um{y}_{s}"][1],
            "A＝原始顆數；B＝AI 資本支出消化；C＝明顯下修（與台積電、Broadcom、Marvell、聯發科模型相同；markets/memory SCEN_UNITS，建置時檢查）" if (s == "A" and y == 28) else "同上")

sec("B. Google 自研 Arm CPU（Axion）量產：CPU 顆數＝TPU 顆數 × CPU 對 TPU 配比 × 創意份額（CPU 不占 TPU 加速器份額）")
inp("att26", "CY2026 CPU 對 TPU 配比（CPU 顆數 ÷ TPU 顆數；校準年）", "x", 0.25, 0.325, 0.40, "Interested-party",
    UDN10 + "：2026 年 CPU 出貨約 125 萬顆（法人估計）÷ 市場層 TPU 3.85 百萬顆", "CY2026 只用於校準（k_c 吸收）；公司未揭露客戶與顆數")
ATT = {"A": 0.80, "B": 0.65, "C": 0.50}   # v0.4（2026-12-24）；前版 0.6／0.5／0.4
for s in SC:
    inp(f"att_{s}", f"CY2027 起 CPU 對 TPU 配比（情境 {s}）", "x", 0.40 if s == "A" else None, ATT[s], 0.90 if s == "A" else None, "Assumed",
        "2027 年 Google CPU 出貨：瑞銀 400 萬顆（FTNN，https://www.ftnn.com.tw/news/589248）、美系外資約 450 萬顆（時報資訊 2026-11-03 轉述美系外資（https://www.chinatimes.com/realtimenews/20261103001558-260410））、本國投顧估需求較 2026 年增兩倍以上（經濟日報 2026-11-12 轉述本國投顧（https://money.udn.com/money/story/5607/9873766））" if s == "A" else "同上",
        UDN4 + "：第八代 AI ASIC 伺服器由每顆 x86 CPU 配 4 或 8 顆 ASIC 改為每顆 Arm CPU 配 2 顆（本國投顧）；A 對應約 440 萬顆、B 約 360 萬顆（低於券商的 400 萬顆以上，因為公司未證實）、C 約 275 萬顆（前版基準）" if s == "A" else "A 最有利、C 最不利")
inp("gsh26", "創意占 Google 自研 CPU 顆數 CY2026–27", "%", 0.8, 1.0, 1.0, "Assumed", "公司：最大 CPU 客戶產能已確保（2026-01-30 法說，工商時報轉述）", "二手：Google Arm CPU 專案為創意（經濟日報 2026-01-31）；客戶名稱公司未揭露")
GSH = {"A": 1.0, "B": 0.9, "C": 0.7}
for s in SC:
    inp(f"gsh28_{s}", f"創意占 Google 自研 CPU 顆數 CY2028 起（情境 {s}；下一代 CPU）", "%", 0.5 if s == "A" else None, GSH[s], 1.0 if s == "A" else None, "Assumed",
        "下一代 CPU 的設計夥伴：未找到" if s == "A" else "同上", "C＝下一代 CPU 部分轉給其他夥伴或客戶自行設計（COT）" if s == "A" else "A 最有利、C 最不利")
inp("pc_cpu", "每顆 CPU 營收（turnkey：晶圓＋封裝測試轉售；未校準）", "US$K", 0.7, 1.0, 1.5, "Assumed", "公司未揭露；3 奈米大型 Arm CPU 晶圓與封裝成本（Assumed）", "校準係數 k_c 以 FY2026 CPU 營收吸收單價誤差")
PFC = {"A": 1.5, "B": 1.35, "C": 1.1}   # v0.4；前版 1.2／1.1／1.0
for s in SC:
    inp(f"pfc_{s}", f"CY2028 起每顆 CPU 營收係數（下一代 CPU；情境 {s}）", "x", 1.0 if s == "A" else None, PFC[s], 1.75 if s == "A" else None, "Assumed",
        "下一代 CPU 單價約為現有的兩倍、2027 年底至 2028 年初量產（經濟日報 2026-11-12 轉述本國投顧（https://money.udn.com/money/story/5607/9873766））；美系外資：Axion2 約 700 美元、Axion3 約 1,400 美元（時報資訊 2026-11-03 轉述美系外資（https://www.chinatimes.com/realtimenews/20261103001558-260410））" if s == "A" else "同上", "單價兩倍 × 2028 年新一代占出貨的比重（A 50%、B 35%、C 10%，假設）" if s == "A" else "A 最有利、C 最不利")
inp("uf", "創意 CPU 與 AI ASIC 顆數係數（Sens 用；CY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "無", "±20%")

sec("C. AI ASIC 量產（其他 ASIC：Maia 等）：每顆規格讀 Broadcom 模型（唯讀）；份額與 Broadcom、Marvell、聯發科合計 ≤ 100%")
lo, b_, hi = AV["core_oth"][0]
inp("core_oth", "其他 ASIC 每顆核心售價（不含 HBM）", "US$K", lo, b_, hi, "Assumed", AV["core_oth"][1], "Broadcom 模型的 ASIC 每顆規格（本專案權威）；創意 turnkey 只含晶圓與封裝轉售，以 k_o 校準")
for y in (26, 27, 28):
    inp(f"av_oth_{y}", f"Broadcom 占其他 ASIC 顆數 CY20{y}（份額加總檢查用）", "%", None, AV[f"sh_oth_{y}"][0][1], None, "Assumed", AV[f"sh_oth_{y}"][1], "Broadcom 模型")
    inp(f"mv_oth_{y}", f"Marvell 占其他 ASIC 顆數 CY20{y}（份額加總檢查用）", "%", None, MV[f"msh_oth_{y}"][0][1], None, "Assumed", MV[f"msh_oth_{y}"][1], "Marvell 模型")
    inp(f"mk_oth_{y}", f"聯發科占其他 ASIC 顆數 CY20{y}（高值；份額加總檢查用）", "%", None, MK[f"mtk_oth_{y}"][0][2], None, "Assumed", MK[f"mtk_oth_{y}"][1].replace("In!E", "In!F"), "聯發科模型高值（基準 0）；世芯模型只有 Trainium 份額，其他 ASIC 為 0")
for y in (26, 27, 28):
    inp(f"av_tpu_{y}", f"Broadcom＋Marvell＋聯發科占 Google TPU 顆數 CY20{y}（基準；對照）", "%", None, AV[f"sh_tpu_{y}"][0][1] + MV[f"msh_tpu_{y}"][0][1] + MK[f"mtk_tpu_{y}"][0][1], None, "Derived",
        "avgo、mrvl、mediatek 成品 In 頁", "創意不占 TPU 加速器份額（CPU 另計）")
GO = {26: {"B": (0.01, 0.03, 0.06)}, 27: {"A": (0.0, 0.10, 0.14), "B": (0.0, 0.08, 0.12), "C": (0.0, 0.05, 0.10)},
      28: {"A": (0.0, 0.12, 0.16), "B": (0.0, 0.09, 0.14), "C": (0.0, 0.05, 0.12)}}
for y, d in GO.items():
    for s, (lo, b_, hi) in d.items():
        key = "guc_oth_26" if y == 26 else f"go{y}_{s}"
        lab = f"創意占其他 ASIC 顆數 CY20{y}" + ("（三情境相同，校準年）" if y == 26 else f"（情境 {s}" + ("；CY2029 沿用）" if y == 28 else "）"))
        inp(key, lab, "%", lo, b_, hi, "Assumed",
            "美銀：Microsoft Maia 200 開始貢獻營收（科技新報 2026-05-08，Interested-party）" if y == 26 else "含 Microsoft Cobalt 200 CPU：2027 年出貨逾 100 萬顆 × 約 700 美元，約 7–9 億美元（時報資訊 2026-11-03 轉述美系外資（https://www.chinatimes.com/realtimenews/20261103001558-260410））；以本列份額換算營收",
            "CY2026 份額只用於校準（k_o 吸收）；公司未揭露客戶" if y == 26 else ("A 最有利、C 最不利；高值受 1 − Broadcom − Marvell − 聯發科高值限制" if s == "A" else "—"))
        cap = 1.0 - AV[f"sh_oth_{y}"][0][1] - MV[f"msh_oth_{y}"][0][1] - MK[f"mtk_oth_{y}"][0][2]
        assert hi <= cap + 1e-9, (y, s, hi, cap)     # Broadcom＋Marvell（基準）＋聯發科（高）＋創意（高）≤ 100%
inp("m_tk", "AI 量產（CPU、AI ASIC turnkey）毛利率", "x", 0.10, 0.15, 0.19, "Assumed",
    "公司季度揭露的聯立解：3Q25 量產占約 67%、毛利率 24.2%；3Q26 占 89%、20.6% → 量產 18.8%、其他 35.2%，代回 2Q26（占 83%）為 21.6%，與實績相同（口袋學堂，https://www.pocket.tw/school/articles/article-mx2os7c4/）", "基準 15% 是判斷值，不是量測：低於季度反推的 18.8%，因為 (1) 10 月自結 EPS 3.73 元，倒推當月全公司毛利率只約 12–13%（同口徑量產約 10%；去年 10 月也偏低，可能是季節性）；(2) 券商估 2027 年全公司毛利率 17.8%，對應量產約 13%。低＝10 月水準、高＝季度反推。前版 13%。評等對本值最敏感：約 16.2% 以上轉中立")
GTA = {"A": 0.01, "B": 0.0, "C": -0.02}
for s in SC:
    inp(f"gta_{s}", f"AI 量產毛利率調整（FY2027 起；情境 {s}）", "pt", None, GTA[s], None, "Assumed", "公司：毛利率受 turnkey 比重壓抑、營業利益率維持穩定（優分析 2026-09-22）" if s == "A" else "同上", "A 最有利、C 最不利")

sec("D. 車用（含北美車用客戶 AI 晶片，2H27 起量產）與其他營收（NRE＋BMC、SSD 控制器、加密貨幣等量產）：簡化成長（FY2027 起；情境別）")
AM = {"A": (4.0, 2.0, 0.20), "B": (3.0, 1.6, 0.10), "C": (2.0, 1.2, 0.0)}
for s in SC:
    inp(f"am27_{s}", f"車用營收 FY2027 ÷ FY2026（情境 {s}）", "x", 1.5 if s == "A" else None, AM[s][0], 5.0 if s == "A" else None, "Assumed",
        "公司：車用 2026 年占營收個位數、2027 年雙位數；北美專案金額大，主要在 2H27 後貢獻（優分析 2026-09-22）。反證：報導指該專案最快 2028 年才大規模量產、N3 產能配額有限（abmedia.io，2026）；三情境改 ×2.0／×1.2，加權目標價約低 5%（上檔約 −32%）" if s == "A" else "同上",
        MS5 + "：北美車用 AI 晶片 2H26 認證、明年中量產（Interested-party）" if s == "A" else "—")
    inp(f"am28_{s}", f"車用營收 FY2028 ÷ FY2027（情境 {s}）", "x", None, AM[s][1], None, "Assumed", "2H27 量產的全年效果" if s == "A" else "同上", "—")
    inp(f"ag29_{s}", f"車用營收年增 FY2029（情境 {s}）", "%", None, AM[s][2], None, "Assumed", "同上", "—")
inp("m_auto", "車用量產毛利率", "x", 0.13, 0.16, 0.20, "Assumed", MS5 + "：北美車用 AI 晶片毛利率高於 15%（Interested-party）", "經濟日報 2026-10-07：北美車用專案 2H27 明顯改善獲利結構（法人）")
GOR = {"A": (0.15, 0.10), "B": (0.08, 0.05), "C": (-0.05, 0.0)}
for s in SC:
    inp(f"g_o27_{s}", f"其他營收年增 FY2027（情境 {s}）", "%", -0.15, GOR[s][0], 0.25, "Assumed",
        "公司：FY2026 NRE 年增 15–19%（優分析 2026-09-22）；BMC 占營收高個位數；加密貨幣降為個位數" if s == "A" else "同上",
        "公司：2 奈米 HBM4 PHY、共同封裝光學（COUPE）認證（經濟日報 2026-09-08）" if s == "A" else "—")
    inp(f"g_oL_{s}", f"其他營收年增 FY2028–29（情境 {s}）", "%", -0.15, GOR[s][1], 0.25, "Assumed", "同上", "—")
inp("gmadj", "其他營收毛利率調整（Sens 用；基準 0）", "pt", -0.03, 0.0, 0.03, "Assumed", "無", "其他營收毛利率為 FY2026 殘差（Derived），之後沿用")

MOPS_IS = "公開資訊觀測站 t164sb04 綜合損益表（115 年第 3 季合併；https://mops.twse.com.tw/mops/#/web/t164sb04 ；2026-11-15 讀取）"
MOPS_BS = "公開資訊觀測站 t164sb03 資產負債表（115 年第 3 季合併，2026-09-30 欄；https://mops.twse.com.tw/mops/#/web/t164sb03 ；2026-11-15 讀取）"
sec("E. FY2026 錨點（1–3Q26 財報實績＋4Q26 假設）與營收拆分")
inp("cpu_sh26", "FY2026 Google CPU 量產 ÷ 營收", "%", 0.35, 0.48, 0.55, "Assumed", "公司：CPU 為最大應用、turnkey 主要成長動能（優分析 2026-09-22）",
    MS5 + "：Google CPU 占 1Q26 營收接近 50%、全年超過 50%（Interested-party）；經濟日報 2026-01-31：法人估 30% 以上")
inp("asic_sh26", "FY2026 AI ASIC 量產（其他 ASIC）÷ 營收", "%", 0.01, 0.03, 0.06, "Assumed", BOFA5 + "：Maia 200 開始貢獻（Interested-party）", "公司未揭露；金額：未找到")
inp("auto_sh26", "FY2026 車用 ÷ 營收", "%", 0.03, 0.05, 0.08, "Interested-party", UAG + "：車用 2026 年占營收個位數（公司）", "取中間值（Assumed）")
inp("cpu_sh25", "FY2025 Google CPU 量產 ÷ 營收（對照用）", "%", 0.10, 0.18, 0.25, "Assumed", UDN1 + "：2025 年 AI 相關營收約 25%", "公司：CSP 占 2025 全年營收 25%（優分析 2025-10-07）；CPU 量產自 2H25")
inp("asic_sh25", "FY2025 AI ASIC 量產 ÷ 營收（對照用）", "%", None, 0.05, None, "Assumed", "AI 相關 25% 扣 CPU", "—")
inp("auto_sh25", "FY2025 車用 ÷ 營收（對照用）", "%", None, 0.03, None, "Assumed", "公司：中國、歐洲 ADAS 已量產（2026-01-30 法說）", "—")
inp("fx26", "FY2026 匯率（CPU、AI ASIC 美元營收換算）", "NT$/US$", 30.5, 31.6, 33.0, "Assumed", "與世芯模型 FY2026 假設相同", "實際 FY2026 平均匯率：未找到")
inp("q3_rev", "3Q26 營收（前 9 月累計 − 1H26）", "NT$B", None, "=44.099-11.448-13.897", None, "Verified", MOPS_IS + "：前 9 月營業收入 44,098,869 千元、3Q26 單季 18,754,500 千元（本式 18.754，差 0.0005）", SEP26 + "：前 9 月 440.99 億（月營收公告）")
inp("q3_gm", "3Q26 毛利率（實績；前三季 − 上半年）", "%", None, "=Q!E10", None, "Derived", MOPS_IS + "：前 9 月營收 44,098,869、毛利 9,967,659、營業利益 6,051,687、稅前 6,306,235、歸屬母公司淨利 5,473,445 千元，EPS 40.84；3Q26 單季毛利 3,860,335、營業利益 2,551,163、EPS 16.95（3Q 毛利、營業費用以累計 − 1H 推得，與財報單季差：毛利 −0.0008、營業費用 −0.0037 十億元）", "中央社 2026-10-29：第三季毛利率 20.58%、EPS 16.95")
inp("q3_opx", "3Q26 營業費用（實績；毛利 − 營業利益）", "NT$B", None, "=Q!E11", None, "Derived", MOPS_IS + "：前 9 月營收 44,098,869、毛利 9,967,659、營業利益 6,051,687、稅前 6,306,235、歸屬母公司淨利 5,473,445 千元，EPS 40.84；3Q26 單季毛利 3,860,335、營業利益 2,551,163、EPS 16.95（3Q 毛利、營業費用以累計 − 1H 推得，與財報單季差：毛利 −0.0008、營業費用 −0.0037 十億元）", "公司 9 月法說：與 2Q26 約持平（2Q26 1.326）")
inp("q4_g", "4Q26 營收季增", "%", 0.33, 0.367, 0.40, "Derived", "公司月營收：11 月 86.01 億、月增 1.9%（經濟日報，https://money.udn.com/money/story/5710/9927115），10 月 84.33 億；12 月假設與 11 月相同，全季 256.35 億 ÷ 187.54 億 − 1", UDN10 + "：法人估季增 35–40%；下一代 CPU 第四季開始出貨")
inp("q4_gm", "4Q26 毛利率", "%", 0.15, 0.185, 0.205, "Assumed", "公司：全年毛利率 20% 以上（優分析 2026-09-22）", "turnkey 比重續升")
inp("q4_opx", "4Q26 營業費用", "NT$B", 1.35, 1.45, 1.60, "Assumed", "2Q26 研發費用 10.5 億、年增 25%（經濟日報 2026-07-30）", "—")
inp("t_h1", "1H26 有效稅率（推估稅前利益用）", "%", None, "=1-5.228/6.049", None, "Derived", SAI + "：近 12 月（至 2026-06）淨利 52.28 億 ÷ 稅前約 60.49 億", "1Q、2Q26 稅前利益與所得稅：未找到")
inp("q_nonop", "4Q26 營業外淨額（3Q26 起為實績）", "NT$B", 0.05, 0.13, 0.20, "Assumed", "1H26 約 0.27（Derived）", "FY2025 約 0.09（stockanalysis 推得）")
inp("q_tax", "4Q26 有效稅率（3Q26 起為實績）", "%", 0.12, 0.15, 0.18, "Assumed", "FY2025 約 15.1%（stockanalysis 推得）", "—")
inp("q_sh", "加權股數（v0.3.5 起＝2026-09-30 實際股數）", "十億股", None, "=1.340119/10", None, "Verified", MOPS_BS + "：普通股股本 1,340,119 千元 ÷ 面額 10 元＝134.0119M 股；無庫藏股、無預收股本", SA + "：流通股數 134.01M（2026-10-08 擷取）")

sec("F. FY2027 起：營業費用、營業外、稅、股數、匯率")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.2, 0.3, 0.6, "Assumed", "公司：營業利益率維持穩定、全年雙位數（優分析 2026-09-22）", "FY2026 營業費用約 +32%、營收約 +100%（Q 頁）")
inp("g_opx_min", "營業費用年增下限", "%", 0.05, 0.08, 0.12, "Assumed", "研發年增 25%（2Q26）；先進封裝 IP、自建運算中心（2026-01-30 法說）", "—")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.02, 0.0, 0.02, "Assumed", "無", "Sens 用 +2 個百分點")
inp("nonop_f", "營業外淨額（每年）", "NT$B", 0.2, 0.5, 0.8, "Assumed", "FY2025 約 0.09、1H26 約 0.27（Derived）", "現金增加帶動利息收入：金額未找到")
inp("tax", "有效稅率（FY2027 起）", "%", 0.12, 0.15, 0.20, "Assumed", "FY2025 約 15.1%（Derived）", "—")
inp("sh_g", "加權股數年變動", "%", -0.005, 0.0, 0.005, "Assumed", "FY2021–25 約 134–135M（stockanalysis 推得）", "—")
inp("fx", "匯率（FY2027 起；美元營收換算）", "NT$/US$", 30.0, SIL.base("fx_twd"), 34.0, "Assumed", "與聯發科、世芯、台積電模型相同假設", "車用與其他營收以新台幣成長率推，未另換算")

sec("G. 公司說法、共識與券商（只作 Recon 對帳，不作校準）")
inp("co_gm26", "公司：FY2026 毛利率 20% 以上", "%", None, 0.20, None, "Interested-party", UAG, "下限值")
inp("co_opm26", "公司：FY2026 營業利益率雙位數", "%", None, 0.10, None, "Interested-party", UAG, "下限值")
inp("co_auto27", "公司：FY2027 車用占營收雙位數", "%", None, 0.10, None, "Interested-party", UAG, "下限值")
inp("cons_rev26", "共識營收 FY2026", "NT$B", 51.4, 59.5, 65.0, "Interested-party", SAF + "（17 位分析師；2026-09-04 擷取，早於 3Q26 營收公布）", "FY2027 起共識為付費資料：未找到")
inp("cons_eps26", "共識 EPS FY2026", "NT$", 45.73, 51.74, 60.51, "Interested-party", SAF + "（17 位；2026-09-04 擷取）", "優分析資料庫 58.23（2026-09-22）")
inp("va_eps27", "市場共識 FY2027 EPS（Visible Alpha，工商時報轉述）", "NT$", None, 94.24, None, "Interested-party", CT2, "資料日 2026-07-31")
inp("fb_eps26", "外資 FY2026 EPS（工商時報 2026-07-31）", "NT$", None, 52.96, None, "Interested-party", CT2, "目標價 6,500")
inp("fb_eps27", "外資 FY2027 EPS", "NT$", None, 104.14, None, "Interested-party", CT2, "—")
inp("fb_eps28", "外資 FY2028 EPS", "NT$", None, 155.25, None, "Interested-party", CT2, "—")
inp("ua_eps27", "優分析資料庫 FY2027 EPS", "NT$", None, 139.12, None, "Interested-party", UAG, "—")
inp("cpu_u27", "法人：CY2027 CPU 出貨", "百萬顆", 3.5, 4.0, 4.0, "Interested-party", UDN10 + "：約 400 萬顆", UDN9 + "：由 250 萬顆上修至 350 萬顆")
inp("dom_cpu27", "本國投顧：FY2027 CSP CPU 專案 ÷ 營收", "%", None, 0.503, None, "Interested-party", UDN4, "—")
inp("dom_ts27", "本國投顧：FY2027 北美車用 turnkey ÷ 營收", "%", None, 0.349, None, "Interested-party", UDN4, "本模型車用含中國、歐洲 ADAS")

sec("H. 價格與市場倍數")
inp("px", "股價（2026-11-20 收盤）", "NT$", None, 5400, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（3443.TW；markets/invest_map/data/closes_20261109_20261120.csv）", "v0.3.6 為 2026-11-13 收盤 8610；v0.3.5 為 2026-11-05 收盤 6405；v0.3.2 為 2026-11-04 收盤 7115；v0.3.1 為 2026-10-22 收盤 7,585（舊來源：" + "；".join([SAH + "：10-22 收盤 7,585", SDOG + "：10/22 7,585（−5.19%）；10-23 收盤：未找到"]) + "）")
inp("pe_ttm", "近 12 月 P/E（現價 ÷ 近 12 月 EPS 38.90）", "x", None, "=px/38.90", None, "Derived", SA + "：近 12 月 EPS 38.90", "財報狗近四季 EPS 39.01")
inp("fpe", "前瞻 P/E（2026-11-20 收盤 ÷ 資料商前瞻 EPS）", "x", None, 66.44, None, "Interested-party", SA + "：stockanalysis.com 統計頁 Forward PE 102.85（2026-10-08 頁面，價格 8360）→ 前瞻 EPS 81.28；P/E＝2026-11-05 值 78.8（＝2026-11-04 基準 87.53 × 6405 ÷ 7115）× 工作單 px1113 2026-11-13 收盤 8610 ÷ 2026-11-05 收盤 6405＝105.93（v0.3.6）；工作單 px1120：倍數＝前版（2026-11-13）值 105.93 × 2026-11-20 收盤 5400 ÷ 2026-11-13 收盤 8610＝66.44（共識 EPS 不變）", "v0.3.6 為 105.93（2026-11-13）；v0.3.5 為 78.8（2026-11-05）；v0.3.2 為 87.53（2026-11-04）；v0.3.1 為 stockanalysis 頁面值（價格日 2026-10-22）")
inp("cons_feps", "共識前瞻 12 月 EPS（現價 ÷ 前瞻 P/E）", "NT$", None, "=px/fpe", None, "Derived", "stockanalysis 前瞻 P/E 102.85（2026-10-08，股價 8,360）→ 81.28；fpe 改為 11-05 口徑後以 px ÷ fpe 還原同一 EPS（第三輪修正起）", "共識前瞻 EPS 的直接數字：未找到")
inp("cons_tp", "市場共識目標價（賣方平均）", "NT$", 2500, 6722.37, 8000, "Interested-party", SA + "：19 位分析師平均 6,722（2026-10-08 擷取）", "共識頁（2026-09-04）：18 位平均 5,729、中位數 5,800、區間 2,500–8,000")
inp("nim5", "近五年平均淨利率（FY2021–25；對照用）", "%", None, "=AVERAGE(1460/15108,3710/24040,3508/26241,3451/25044,3770/34141)", None, "Derived",
    "stockanalysis 財報頁：FY2021–25 營收與淨利", "十年平均（2016–2025）：未找到（2016–2020 未取得）；收斂法依工作單改用最後一年 × 0.8")

sec("I. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.3 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.3 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（FY2029 與「FY2029 × 0.8」的中點）", "%", None, 0, None, "Assumed", "十年平均未找到，依工作單以最後一年 × 0.8 代替", "—")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（FY2029 × 0.8）", "%", None, 0, None, "Assumed", "同上", "—")
# v0.2（2026-11-05）：標準版 DCF（FCFF＋WACC）參數（tools/fcff_dcf.in_rows；docs/plan/個股DCF標準規格.md）。資產負債 2026-06-30（stockanalysis 轉載公司季報）
SABS = "stockanalysis.com 創意季度資產負債表（https://stockanalysis.com/quote/tpe/3443/financials/balance-sheet/?p=quarterly；2026-06-30 欄；轉載公司季報；2026-11-05 讀取）"
SAY = "stockanalysis.com 創意年度資產負債表（https://stockanalysis.com/quote/tpe/3443/financials/balance-sheet/；2026-11-05 讀取）"
SACF = "stockanalysis.com 創意年度現金流量表（https://stockanalysis.com/quote/tpe/3443/financials/cash-flow-statement/；2026-11-05 讀取）"
SADV = "stockanalysis.com 創意股利頁（https://stockanalysis.com/quote/tpe/3443/dividend/；2026-11-05 讀取）"
REV3 = "營收 FY2023 26.241、FY2024 25.044、FY2025 34.141（NT$B；stockanalysis 財報頁）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", ccy="NT$", amt="NT$B", shu="十億股",
        rf=(0.0198, "Trading Economics「Taiwan 10Y Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）",
            "同頁：2026-09-24 1.96%；與台積電、聯電、世界先進、世芯、聯發科 DCF 同一值", "無風險利率（新台幣 10 年期公債殖利率，2026-11-04）"),
        rf_us=(0.0500, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取；同 NVIDIA v0.3）",
               "工作單第二輪修正（Andy 2026-11-05 23:16）：基準維持當地利率＋固定匯率；本列只用於 Sens「美元口徑折現」（rf＝美國 10 年期＋CRP、g＝MIN(3%, 5%)）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：TW 半導體 同業 13 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 ^TWII（加權指數） 迴歸，Hamada 去槓桿、現金修正），以本公司市值 D/E 與稅率重新加槓桿（Hamada）", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.3.1 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0078, "Interested-party", "Damodaran Country Default Spreads and Risk Premiums（2026-01-05 更新）：Taiwan Moody's Aa3、國家風險溢酬 0.78%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）",
             "非美國市場：ERP＝5%＋CRP（Andy 2026-11-05 20:45）；不設股權成本下限"),
        kd=("=rf+0.01", "Assumed", "新台幣 10 年期公債＋信用利差 1%（Assumed；2026-09-30 只有短期借款 0.150）", "負債為短期借款 0.150、租賃 0.261（十億新台幣），占資本不到 0.1%，對 WACC 影響可忽略"),
        tax_w=("=tax", "Derived", "＝In 頁 tax（FY2027 起有效稅率 15%）", "NOPAT 用同一稅率"),
        debt=(0.150, "Verified", MOPS_BS + "：短期借款 150,000 千元；無長期借款、應付公司債、應付短期票券（一年內到期長期負債：無長期借款可到期，不另補）", "v0.3.4 以前 0（2026-06-30 stockanalysis：無金融借款）"),
        lease=("=0.081368+0.179923", "Verified", MOPS_BS + "：租賃負債流動 81,368＋非流動 179,923 千元", "2026-06-30：0.272（stockanalysis）"),
        cash=("=8.946683+0.501309+0.037984", "Verified", MOPS_BS + "：現金及約當現金 8,946,683＋短期投資（FVTPL 流動 501,309＋攤銷後成本流動 37,984）千元", "口徑同前（現金＋短期投資）；2026-06-30 為 10.034＋0.338＝10.372（stockanalysis）；2026 年股利已於 2026-06-30 發放，9 月底現金不再扣除"),
        inv=(0.032456, "Verified", MOPS_BS + "：按攤銷後成本衡量之金融資產－非流動 32,456 千元（9-30 首次單列）", "v0.3.4 以前資料商未單列、不計"),
        mi=(0.0, "Verified", MOPS_BS + "：權益總額＝歸屬母公司業主權益 15,730,625 千元，無非控制權益", "—"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPS_BS + "（v0.3.5 起；v0.3.4 以前為 2026-06-30 stockanalysis）",
                  div=(0.0, "Derived", "2026-09-30～2026-12-31 無股利發放：2026 年股利每股 20.0 元已於 2026-06-30 發放（除息 2026-06-08；" + SADV + "）", "下一次股利慣例於次年 6 月發放，由 dps_tgt 扣；買回無已宣告金額，不扣")),
        dps=(20.0, "Assumed", "2026 年發放每股 20.0 元（除息 2026-06-08、發放 2026-06-30；" + SADV + "）",
             "評價日到 2027-12-31 之間假設 2027 年 6 月發放一次、金額與 2026 年相同（Assumed）"),
        sh=("=q_sh", "Verified", "＝In 頁 q_sh（2026-09-30 股本 1,340,119 千元 ÷ 面額 10 元＝134.0119M；公開資訊觀測站 t164sb03）", "評價、EPS、Comparable 同一股數"),
        fc_da=(None, "=AVERAGE(0.26699/26.241,0.24715/25.044,0.27289/34.141)", None, "Derived",
               SACF + "：折舊攤銷 FY2023 266.99、FY2024 247.15、FY2025 272.89（NT$M）；" + REV3 + "；比例 1.0%、1.0%、0.8%，平均 0.9%", "—"),
        fc_cx=(None, "=AVERAGE(0.10157/26.241,0.47062/25.044,0.83871/34.141)", None, "Derived",
               SACF + "：資本支出 FY2023 101.57、FY2024 470.62、FY2025 838.71（NT$M）；比例 0.4%、1.9%、2.5%，平均 1.6%", "Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=MAX(fc_da_ss*(1+g_tv),fc_cx)", "Assumed", "FY2029 起線性收斂，FY2032 達到：不低於維持水準（折舊 ×（1＋g））", "近三年資本支出平均高於折舊，穩態沿用近期比例；Andy 可改"),
        fc_wc=(-0.10, "=AVERAGE((2.19+4.851+0.3963+2.282-1.688-1.994-6.25-0.68162)/26.241,(2.166+2.794+0.52699+5.586-1.691-2.085-9.349-1.23)/25.044,(3.95+10.148+0.52482+2.383-4.126-2.178-7.339-1.071)/34.141)", 0.10, "Derived",
               "近三年年底營運資金 ÷ 營收平均：應收＋存貨＋預付＋其他流動資產 − 應付 − 應計費用 − 合約負債（客戶預收）− 其他流動負債（" + SAY + "）；比例 −3.4%、−13.1%、+6.7%，平均 −3.3%（客戶預收大於應收與存貨）",
               "2026-06-30：4,345＋14,540＋188＋4,429 − 6,591 − 2,275 − 13,215 − 730＝691（NT$M）；2026-09-30（公開資訊觀測站，摘要表未列預付與其他流動項目）：應收 7,731＋存貨 20,542 − 應付 2,718 − 應付關係人 8,061 − 其他應付 1,923 − 合約負債 15,485＝87（NT$M）；Sens 低／高 −10%／+10%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β：自算 TW 半導體（同業 13 家中位數，現金修正、Blume 調整）", "x", None, 1.429, None, "Analogy",
    "自算產業 β：TW 半導體 同業 13 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 ^TWII（加權指數） 迴歸，Hamada 去槓桿、現金修正）：中位數 1.64；Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）：0.67 × 1.64 ＋ 0.33＝1.429（同業表與方法：docs/plan/自算產業β_20261105.md）",
    "Sens 低／高改為 β_u ∓ beta_du（v0.3.1）；取代 Damodaran 表（Andy 2026-11-05 22:55）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代上一版 beta_u 低／高欄（中位數 × 0.8 再 Blume 1.209／中位數未調整 1.64）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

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
    for u_, nm_ in sorted(URLNAME.items(), key=lambda kv: -len(kv[0])):   # 網址只列在 Sources 頁；In 頁寫來源名稱（第三輪清單 18：只換完整網址，長者先換，避免截斷成「stockanalysis.comfinancials/」）
        s1 = re.sub(re.escape(u_) + r"(?![\w/%?=&.~-])", nm_, s1); s2 = re.sub(re.escape(u_) + r"(?![\w/%?=&.~-])", nm_, s2)
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    INROW[key] = r; r += 1
for k in TP_KEYS:
    for c in range(1, 10): IN.cell(INROW[k], c).fill = KEY
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
FD.yellow(IN, FD.JUDG + ("beta_u",))
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點（NT$B） ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣、基本；股數為十億股）。藍字＝輸入（媒體轉述公司財報、stockanalysis）；黑字＝公式。CPU、AI ASIC、車用、其他的拆分為 Assumed（公司未揭露金額）"
Q["A2"] = "v0.2（2026-10-31）：FY2026 錨點＝1Q、2Q、3Q26 實績（3Q26＝前三季財報 − 上半年；2026-10-29 公布）＋4Q26 假設；公司自 2026 年起不給季度區間指引"
hdr(Q, 3, ["項目", "FY2025A", "1Q26（實績）", "2Q26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1", "來源2／說明"])
S1 = "FY2025：stockanalysis 財報頁、經濟日報 2026-01-31；1Q26：科技新報 2026-05-05／05-08；2Q26：經濟日報 2026-07-30"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2="—", ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"G{r}"] = ann or f"=SUM(C{r}:F{r})"; Q[f"G{r}"].number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, s1); Q.cell(r, 10, s2)
qrow(4, "營收", {"B": 34.141, "C": 11.448, "D": 13.897, "E": "=q3_rev", "F": "=E4*(1+q4_g)"}, tag="Verified／Assumed（4Q）", s2="3Q26：財報前 9 月 440.99 億 − 1H26（公開資訊觀測站 t164sb04；單季 187.545 億）；1H26 253.4 億（經濟日報）")
qrow(5, "  Google CPU 量產（年度拆分）", {"B": "=B4*cpu_sh25"}, ann="=G4*cpu_sh26", tag="Assumed", s1="In 頁 E 節", s2="季度拆分未揭露；只在年度欄拆分")
qrow(6, "  AI ASIC 量產（其他 ASIC）", {"B": "=B4*asic_sh25"}, ann="=G4*asic_sh26", tag="Assumed", s1="In 頁 E 節")
qrow(7, "  車用", {"B": "=B4*auto_sh25"}, ann="=G4*auto_sh26", tag="Interested-party／Assumed", s1="In 頁 E 節", s2="公司：2026 年車用占營收個位數")
qrow(8, "  其他（NRE＋BMC、SSD 控制器、加密貨幣等量產）", {"B": "=B4-B5-B6-B7"}, ann="=G4-G5-G6-G7", tag="Derived", s1="—", s2="FY2025 NRE 約占 34%（經濟日報 2026-01-31）；公司：FY2026 NRE 年增 15–19%")
qrow(9, "毛利", {"B": 8.454, "C": "=25.345*0.241-D9", "D": "=13.897*0.216", "E": "=9.967659-C9-D9", "F": "=F4*q4_gm"}, tag="Verified（毛利率 × 營收）／Interested-party（3Q）／Assumed（4Q）",
     s2="2Q26 毛利率 21.6%、1H26 24.1%（經濟日報；工商時報 2Q26 為 21.5%）；1Q26＝1H26 − 2Q26")
qrow(10, "毛利率", {c: f"={c}9/{c}4" for c in "BCDEFG"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="公司：1Q26 約 27.2%、2Q26 21.6%")
qrow(11, "營業費用", {c: f"={c}9-{c}12" for c in "BCDE"} | {"F": "=q4_opx"}, tag="Derived／Interested-party／Assumed", s2="毛利 − 營業利益")
qrow(12, "營業利益", {"B": 4.350, "C": "=25.345*0.138-D12", "D": 1.676, "E": "=6.051687-C12-D12", "F": "=F9-F11"}, tag="Verified／Derived", s2="2Q26 16.76 億；1H26 營業利益率 13.8%（經濟日報）")
qrow(13, "營業外淨額", {c: f"={c}14-{c}12" for c in "BC"} | {"D": "=(0.254548-0.074379)-C13", "E": 0.074379, "F": "=q_nonop"}, tag="Verified（3Q）／Derived／Assumed", s2="稅前 − 營業利益；v0.3.5 起 3Q26＝公開資訊觀測站單季 74,379 千元，2Q26＝前 9 月 254,548 − 3Q − 1Q（前 9 月合計不變）")
qrow(14, "稅前利益", {"B": 4.442, "C": "=C17/(1-t_h1)", "D": "=D12+D13", "E": "=E12+E13", "F": "=F12+F13"}, tag="Derived",
     s2="FY2025：stockanalysis 稅前淨利率推得約 44.42 億；1Q26＝淨利 ÷（1 − 近 12 月稅率）；2Q、3Q26＝營業利益＋營業外（v0.3.5 起）")
qrow(15, "所得稅", {c: f"={c}14-{c}17" for c in "BC"} | {"D": "=(0.83279-0.353594)-C15", "E": 0.353594, "F": "=F14*q_tax"}, tag="Verified（3Q）／Derived／Assumed", s2="稅前 − 淨利；v0.3.5 起 3Q26＝公開資訊觀測站單季 353,594 千元，2Q26＝前 9 月 832,790 − 3Q − 1Q（前 9 月合計不變；2Q、3Q 稅前 − 所得稅 − 淨利 各差約 ∓0.002，來自 1H 營業利益推估）")
qrow(16, "  有效稅率", {c: f"={c}15/{c}14" for c in "BCDEFG"}, fmt="0.0%", ann="", tag="Derived", s1="—")
qrow(17, "歸屬母公司淨利", {"B": 3.770, "C": 1.646, "D": 1.555, "E": "=5.473445-C17-D17", "F": "=F14-F15"}, tag="Verified／Derived", s2="無重大非控制權益（假設）")
qrow(18, "加權股數（十億股）", {"B": "=3.770/28.13", "C": "=1.646/12.28", "D": "=1.555/11.61", "E": "=q_sh", "F": "=q_sh"}, fmt="0.00000", ann="=AVERAGE(C18:F18)", tag="Derived", s1="淨利 ÷ EPS（公司）")
qrow(19, "EPS（基本）", {c: f"={c}17/{c}18" for c in "BCDEF"}, fmt="#,##0.00", ann="=G17/G18", tag="Derived", s1="淨利 ÷ 股數")
qrow(20, "  公司揭露 EPS", {"B": 28.13, "C": 12.28, "D": 11.61, "E": "=40.84-C20-D20"}, fmt="#,##0.00", ann="", tag="Verified", s2="HiStock：FY2025 28.13（stockanalysis 28.01）、1Q26 12.28、2Q26 11.61；3Q26＝前三季 40.84 − 上半年（公開資訊觀測站 t164sb04：前 9 月 40.84、3Q26 單季 16.95）")
Q.cell(22, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
checks = [("FY2026 營收年增", "=G4/B4-1", "0.0%"), ("3Q26 營收季增", "=E4/D4-1", "0.0%"), ("FY2026 毛利率（公司：20% 以上）", "=G10", "0.0%"),
          ("FY2026 營業利益率（公司：雙位數）", "=G12/G4", "0.0%"), ("FY2026 其他營收年增", "=G8/B8-1", "0.0%"),
          ("核對：FY2026 其他營收毛利率（以 m_tk、m_auto 推得）", "=(G9-m_tk*(G5+G6)-m_auto*G7)/G8", "0.0%"),
          ("檢查：1H26 營收 自算 − 公司 25.34（應約為 0）", "=C4+D4-25.34", "0.000"), ("檢查：1H26 歸屬淨利 自算 − 公司 3.2（應約為 0）", "=C17+D17-3.2", "0.000"),
          ("檢查：FY2025 營業費用 ÷ 營收", "=B11/B4", "0.0%")]
for i, (lab, f, fm) in enumerate(checks, 23):
    Q.cell(i, 1, lab); Q[f"B{i}"] = f; Q[f"B{i}"].number_format = fm
for nm, rr in (("rev", 4), ("cpu", 5), ("asic", 6), ("auto", 7), ("oth", 8), ("gp", 9), ("opx", 11), ("oi", 12), ("nonop", 13), ("tax", 15), ("ni", 17), ("sh", 18), ("eps", 19)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 56
for c in "BCDEFG": Q.column_dimensions[c].width = 14
Q.column_dimensions["H"].width = 30; Q.column_dimensions["I"].width = 50; Q.column_dimensions["J"].width = 70
Q.freeze_panes = "B4"

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029); F3 = (2027, 2028, 2029)
DEFP = dict(scn="A", uf="1", att="att_{s}", atp="0", gsh="gsh28_{s}", pfc="pfc_{s}", pc="pc_cpu", gos="", gop="0", co="core_oth", mt="m_tk", gta="gta_{s}",
            ma="m_auto", am27="am27_{s}", am28="am28_{s}", ag29="ag29_{s}", fx="fx", go27="g_o27_{s}", goL="g_oL_{s}", gma="0", phi="phi", opxa="0",
            nonop="nonop_f", tax="tax", fg="fade_g{s}", fm="fade_m{s}", wta=None)
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["wta"] is None and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起產業量（顆數）× wta（＝另一側讀數比值）；情境 A＝供給側讀數不縮放
        P["wta"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    _wx = lambda y: (f"*{P['wta'][y]}" if P["wta"] and y in P["wta"] else "")   # Wattonomics 錨定（Sens 案例；預設 None＝不乘）
    p = lambda k: P[k].format(s=s)
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.00", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 11, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    def uexp(k, y):
        if y <= 2027: return f"u_{k}_{y % 100}"
        if y == 2028: return f"u_{k}_28*um28_{s}"
        return f"u_{k}_28*(1+g29_{k})*um29_{s}"
    sec_("A. Google 自研 Arm CPU 量產（由下而上；D 欄＝FY2026 校準年；FY(t)＝CY(t)）")
    row("u_tpu", "Google TPU 市場顆數（含情境係數）", "百萬顆", {FC[y]: "=" + uexp("tpu", y) for y in BU}, "0.000")
    row("att", "CPU 對 TPU 配比", "x", {FC[y]: ("=att26" if y == 2026 else f"=MAX(0,{p('att')}+{P['atp']})") for y in BU}, "0.000")
    row("gsh", "創意占 Google 自研 CPU", "%", {FC[y]: ("=gsh26" if y <= 2027 else f"=MIN(1,{p('gsh')})") for y in BU}, "0.0%")
    row("cu", "創意 CPU 顆數", "百萬顆", {FC[y]: f"={FC[y]}{R['u_tpu']}*{FC[y]}{R['att']}*{FC[y]}{R['gsh']}" + ("" if y == 2026 else f"*{P['uf']}") + _wx(y) for y in BU}, "0.000")
    row("cpx", "每顆 CPU 營收（未校準；CY2028 起 × 下一代係數）", "US$K", {FC[y]: f"={P['pc']}" + (f"*{p('pfc')}" if y >= 2028 else "") for y in BU})
    row("craw", "CPU 營收（未校準）", "US$B", {FC[y]: f"={FC[y]}{R['cu']}*{FC[y]}{R['cpx']}" for y in BU})
    row("kc", "CPU 校準係數 k_c ＝ FY2026 CPU 營收（錨點）÷ 未校準", "x", {"D": f"=a26_cpu/fx26/D{R['craw']}"}, "0.000",
        note="Derived：以 FY2026 錨點的 CPU 拆分校準；FY2027 起沿用。顆數、配比、單價的合併係數")
    row("cusd", "CPU 營收（美元）", "US$B", {FC[y]: f"={FC[y]}{R['craw']}*$D${R['kc']}" for y in BU})
    row("fxr", "匯率", "NT$/US$", {"D": "=fx26", **{FC[y]: f"={P['fx']}" for y in F3}})
    row("cpu", "Google CPU 量產營收", "NT$B", {"C": "=a25_cpu", **{FC[y]: f"={FC[y]}{R['cusd']}*{FC[y]}{R['fxr']}" for y in BU}})
    row("cppu", "每顆創意 CPU 營收（校準後）", "US$K", {FC[y]: f"=IF({FC[y]}{R['cu']}>0,{FC[y]}{R['cusd']}/{FC[y]}{R['cu']},0)" for y in BU})
    sec_("B. AI ASIC 量產（其他 ASIC：Maia 等；由下而上）")
    row("u_oth", "其他 ASIC 市場顆數（含情境係數）", "百萬顆", {FC[y]: "=" + uexp("oth", y) for y in BU}, "0.000")
    row("osh", "創意份額：其他 ASIC", "%", {FC[y]: ("=guc_oth_26" if y == 2026 else f"=MIN(1,MAX(0,go{min(y, 2028) % 100}_{s}{P['gos']}+{P['gop']}))") for y in BU}, "0.0%")
    row("ou", "創意 AI ASIC 顆數", "百萬顆", {FC[y]: f"={FC[y]}{R['u_oth']}*{FC[y]}{R['osh']}" + ("" if y == 2026 else f"*{P['uf']}") + _wx(y) for y in BU}, "0.000")
    row("oraw", "AI ASIC 營收（未校準）＝ 顆數 × 每顆核心售價（Broadcom 模型）", "US$B", {FC[y]: f"={FC[y]}{R['ou']}*{P['co']}" for y in BU})
    row("ko", "AI ASIC 校準係數 k_o ＝ FY2026 AI ASIC（錨點）÷ 未校準", "x", {"D": f"=a26_asic/fx26/D{R['oraw']}"}, "0.000",
        note="Derived：k_o < 1＝創意 turnkey 只含晶圓與封裝轉售，低於 Broadcom 的核心售價")
    row("ousd", "AI ASIC 營收（美元）", "US$B", {FC[y]: f"={FC[y]}{R['oraw']}*$D${R['ko']}" for y in BU})
    row("asic", "AI ASIC 量產營收", "NT$B", {"C": "=a25_asic", **{FC[y]: f"={FC[y]}{R['ousd']}*{FC[y]}{R['fxr']}" for y in BU}})
    sec_("C. 車用與其他營收（FY2027 起簡化成長）")
    row("auto", "車用（含北美車用客戶 AI 晶片）", "NT$B", {"C": "=a25_auto", "D": "=a26_auto", "E": f"=D{r}*{p('am27')}", "F": f"=E{r}*{p('am28')}", "G": f"=F{r}*(1+{p('ag29')})"})
    row("oth", "其他（NRE＋BMC、SSD 控制器、加密貨幣等量產）", "NT$B", {"C": "=a25_oth", "D": "=a26_oth", "E": f"=D{r}*(1+{p('go27')})", "F": f"=E{r}*(1+{p('goL')})", "G": f"=F{r}*(1+{p('goL')})"})
    row("rev", "營收", "NT$B", {FC[y]: f"={FC[y]}{R['cpu']}+{FC[y]}{R['asic']}+{FC[y]}{R['auto']}+{FC[y]}{R['oth']}" for y in FYS})
    row("g", "營收年增", "%", {FC[y]: f"={FC[y]}{R['rev']}/{FC[y - 1]}{R['rev']}-1" for y in FYS[1:]}, "0.0%")
    row("csh", "Google CPU ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['cpu']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    row("ash", "車用 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['auto']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    sec_("D. 毛利與損益")
    row("gpa", "AI 量產毛利 ＝（m_tk＋情境調整）×（CPU＋AI ASIC）", "NT$B",
        {"D": f"={P['mt']}*(D{R['cpu']}+D{R['asic']})", **{FC[y]: f"=({P['mt']}+{p('gta')})*({FC[y]}{R['cpu']}+{FC[y]}{R['asic']})" for y in F3}})
    row("gpv", "車用毛利 ＝ m_auto × 車用", "NT$B", {FC[y]: f"={P['ma']}*{FC[y]}{R['auto']}" for y in BU})
    row("gmx", "其他營收毛利率（FY2026 殘差，之後沿用＋調整）", "%", {"C": f"=(a25_gp-m_tk*(C{R['cpu']}+C{R['asic']})-m_auto*C{R['auto']})/C{R['oth']}",
        "D": f"=(a26_gp-D{R['gpa']}-D{R['gpv']})/D{R['oth']}", **{FC[y]: f"=$D{r}+{P['gma']}" for y in F3}}, "0.00%", note="Derived：讓 FY2026 毛利等於錨點（含 NRE，毛利率高）")
    row("gp", "毛利", "NT$B", {"C": "=a25_gp", "D": "=a26_gp", **{FC[y]: f"={FC[y]}{R['gmx']}*{FC[y]}{R['oth']}+{FC[y]}{R['gpa']}+{FC[y]}{R['gpv']}" for y in F3}})
    row("gm", "毛利率", "%", {FC[y]: f"={FC[y]}{R['gp']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("opx", "營業費用", "NT$B", {"C": "=a25_opx", "D": "=a26_opx", **{FC[y]: f"={FC[y - 1]}{r}*(1+MAX(g_opx_min,{P['phi']}*{FC[y]}{R['g']}))+{P['opxa']}*{FC[y]}{R['rev']}" for y in F3}})
    row("oi", "營業利益", "NT$B", {FC[y]: f"={FC[y]}{R['gp']}-{FC[y]}{R['opx']}" for y in FYS})
    row("oim", "營業利益率", "%", {FC[y]: f"={FC[y]}{R['oi']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("nonop", "營業外淨額", "NT$B", {"C": "=a25_nonop", "D": "=a26_nonop", **{FC[y]: f"={P['nonop']}" for y in F3}})
    row("pti", "稅前利益", "NT$B", {FC[y]: f"={FC[y]}{R['oi']}+{FC[y]}{R['nonop']}" for y in FYS})
    row("tax", "所得稅", "NT$B", {"C": "=a25_tax", "D": "=a26_tax", **{FC[y]: f"={FC[y]}{R['pti']}*{P['tax']}" for y in F3}})
    row("ni", "歸屬母公司淨利", "NT$B", {FC[y]: f"={FC[y]}{R['pti']}-{FC[y]}{R['tax']}" for y in FYS})
    row("shr", "加權股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", **{FC[y]: (f"=q_sh*(1+sh_g)" if y == 2027 else f"={FC[y - 1]}{r}*(1+sh_g)") for y in F3}}, "0.00000")
    row("eps", "EPS（基本）", "NT$", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['shr']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {FC[y]: f"={FC[y]}{R['eps']}/{FC[y - 1]}{R['eps']}-1" for y in FYS[1:]}, "0.0%")
    row("nim", "淨利率（歸屬母公司淨利 ÷ 營收）", "%", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    for y in FADE:      # FY2030–32：收斂法（上游只到 2029；非驅動因子推導）
        c, pc, k = FC[y], FC[y - 1], y - 2029
        ws[f"{c}{R['g']}"] = f"=$G{R['g']}+({p('fg')}-$G{R['g']})*{k}/3"
        ws[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
        ws[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({p('fm')}-$G{R['nim']})*{k}/3"
        ws[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
        ws[f"{c}{R['shr']}"] = f"={pc}{R['shr']}*(1+sh_g)"
        ws[f"{c}{R['eps']}"] = f"={c}{R['ni']}/{c}{R['shr']}"
        ws[f"{c}{R['epsg']}"] = f"={c}{R['eps']}/{pc}{R['eps']}-1"
        for key, fm in (("g", "0.0%"), ("rev", "#,##0.00"), ("nim", "0.00%"), ("ni", "#,##0.00"), ("shr", "0.00000"), ("eps", "#,##0.00"), ("epsg", "0.0%")):
            ws[f"{c}{R[key]}"].number_format = fm; ws[f"{c}{R[key]}"].fill = FADEFILL
    ws.cell(R["rev"], 11, "FY2030 起為收斂法：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到），非驅動因子推導")
    R["end"] = r
    return R

# ---------------- PL ----------------
import json as _json
_SENS_OV = _json.loads(os.environ.get("GUC_P", "{}")) if os.environ.get("GUC_SENS") == "1" else {}   # sens_guc.py 整本重算快照：三情境同時套用案例覆寫（正式建置不設）
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 創意損益（十億新台幣；EPS 新台幣、基本；歸屬母公司）。FY2025A 實績、FY2026 錨點（三情境相同），FY2027–FY2029 由驅動因子推導，FY2030–FY2032 為收斂法。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A（順利）：顆數基準（tsmc 情境 A）；CPU 對 TPU 配比 0.6；下一代 CPU 份額 100%、單價 ×1.2；其他 ASIC 份額 6%／8%；車用 ×4.0／×2.0；其他營收 +15%／+10%；量產毛利率 +1pt",
         "B": "情境 B（平平）：CY2028 顆數 ×0.8、CY2029 ×0.85（tsmc 情境 B）；配比 0.5；下一代 CPU 份額 90%、單價 ×1.1；其他 ASIC 4%／5%；車用 ×3.0／×1.6；其他營收 +8%／+5%",
         "C": "情境 C（不如預期）：CY2028–29 顆數 ×0.6（tsmc 情境 C）；配比 0.4；下一代 CPU 份額 70%、單價 ×1.0；其他 ASIC 2%；車用 ×2.0／×1.2；其他營收 −5%／0%；量產毛利率 −2pt"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **_SENS_OV)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("cpu", "  Google CPU 量產", "NT$B", "#,##0.0"), ("asic", "  AI ASIC 量產（其他 ASIC）", "NT$B", "#,##0.0"),
        ("auto", "  車用", "NT$B", "#,##0.0"), ("oth", "  其他（NRE＋其他量產）", "NT$B", "#,##0.0"),
        ("gm", "毛利率", "%", "0.00%"), ("oim", "營業利益率", "%", "0.00%"), ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("nim", "  淨利率", "%", "0.00%"),
        ("eps", "EPS", "NT$", "#,##0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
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
IN.cell(INROW["fade_mB"], 5, f"=PL!G{SUMR[('B', 'nim')]}*0.9")
IN.cell(INROW["fade_mC"], 5, f"=PL!G{SUMR[('C', 'nim')]}*0.8")
for k in ("fade_mA", "fade_mB", "fade_mC"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（NT$B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  三情境：EPS 差（NT$）", "+".join(f"ABS(D{PB[s]['eps']}-a26_eps)" for s in SC)),
               ("  情境 A：CPU 由下而上 − Q 頁 CPU（NT$B）", f"D{PB['A']['cpu']}-a26_cpu")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13
PL.cell(2, 1, "灰底＝FY2030–FY2032 收斂法（上游顆數只到 CY2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 I 節），非驅動因子推導")

# ---------------- Units ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 創意 CPU 與 AI ASIC 量產（情境 A）。顆數：百萬顆（日曆年；TPU、其他 ASIC 顆數與 HBM、台積電、Broadcom、Marvell、聯發科模型同一份）；其他 ASIC 每顆核心售價取自 Broadcom 模型（本專案權威，唯讀）；每顆價：US$K"
A_ = PB["A"]; cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
UN.cell(ur, 1, "1. Google 自研 Arm CPU 與其他 ASIC（情境 A；創意營收口徑＝晶圓與封裝轉售，乘校準係數）").font = BOLD; ur += 1
for key, lab, unit, f, fmt, note in (
        ("u", "Google TPU 市場顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['u_tpu']}", "0.00", "tsmc 成品 In 頁"),
        ("att", "CPU 對 TPU 配比", "x", lambda y: f"=PL!{FC[y]}{A_['att']}", "0.00", "In 頁 B 節（CY2026 法人估計；CY2027 起 Assumed）"),
        ("cu", "創意 CPU 顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['cu']}", "0.000", "TPU 顆數 × 配比 × 創意份額"),
        ("cp", "每顆創意 CPU 營收（校準後）", "US$K", lambda y: f"=PL!{FC[y]}{A_['cppu']}", "0.00", "每顆營收 × k_c"),
        ("cusd", "創意 CPU 營收（美元）", "US$B", lambda y: f"=PL!{FC[y]}{A_['cusd']}", "0.00", "—"),
        ("uo", "其他 ASIC 市場顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['u_oth']}", "0.00", "tsmc 成品 In 頁（含 Ascend 等非台積電產品，份額分母偏大）"),
        ("os", "創意份額：其他 ASIC", "%", lambda y: f"=PL!{FC[y]}{A_['osh']}", "0.0%", "In 頁 C 節（Assumed）"),
        ("ou", "創意 AI ASIC 顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['ou']}", "0.000", "市場層顆數 × 份額"),
        ("ousd", "創意 AI ASIC 營收（美元）", "US$B", lambda y: f"=PL!{FC[y]}{A_['ousd']}", "0.00", "顆數 × 每顆核心售價 × k_o")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit); UR[key] = ur
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); ur += 1
ur += 1
UN.cell(ur, 1, "2. 份額加總檢查（Broadcom＋Marvell＋聯發科＋創意 ≤ 100%；各公司份額讀各自成品 In 頁；世芯只有 Trainium 份額）").font = BOLD; ur += 1
for s in SC:
    UN.cell(ur, 1, f"Broadcom＋Marvell＋聯發科（高）＋創意：其他 ASIC（情境 {s}）"); UN.cell(ur, 2, "%")
    for y in BU:
        yy = min(y, 2028) % 100
        UN[f"{cyc(y)}{ur}"] = f"=av_oth_{yy}+mv_oth_{yy}+mk_oth_{yy}+PL!{FC[y]}{PB[s]['osh']}"; UN[f"{cyc(y)}{ur}"].number_format = "0.0%"
    UN.cell(ur, 7, "其餘為客戶自行設計（COT）或其他夥伴" if s == "A" else "同上"); UR["sum_" + s] = ur; ur += 1
UN.cell(ur, 1, "創意其他 ASIC 份額上限（1 − Broadcom − Marvell − 聯發科高值）"); UN.cell(ur, 2, "%")
for y in BU:
    yy = min(y, 2028) % 100
    UN[f"{cyc(y)}{ur}"] = f"=1-av_oth_{yy}-mv_oth_{yy}-mk_oth_{yy}"; UN[f"{cyc(y)}{ur}"].number_format = "0.0%"
UN.cell(ur, 7, "In 頁份額高值受此上限限制（建置時檢查）"); UR["cap"] = ur; ur += 1
UN.cell(ur, 1, "Broadcom＋Marvell＋聯發科：Google TPU（基準；創意不占）"); UN.cell(ur, 2, "%")
for y in BU:
    UN[f"{cyc(y)}{ur}"] = f"=av_tpu_{min(y, 2028) % 100}"; UN[f"{cyc(y)}{ur}"].number_format = "0.0%"
UN.cell(ur, 7, "創意的 Google 營收為 CPU，不占 TPU 加速器份額"); UR["tpu"] = ur; ur += 2
UN.cell(ur, 1, "3. 校準值（只用 FY2026 已發生的實績與錨點拆分；不用共識、不用 FY2027 起的目標）").font = BOLD; ur += 1
for key, lab, f, fmt, note in (("kc", "CPU 校準係數 k_c", f"=PL!D{A_['kc']}", "0.000", "FY2026 CPU 營收 ÷ 未校準由下而上"),
                               ("ko", "AI ASIC 校準係數 k_o", f"=PL!D{A_['ko']}", "0.000", "FY2026 AI ASIC ÷（顆數 × Broadcom 核心售價）"),
                               ("gmx", "其他營收毛利率（FY2026 殘差）", f"=PL!D{A_['gmx']}", "0.00%", "讓 FY2026 毛利等於錨點")):
    UN.cell(ur, 1, lab); UN[f"C{ur}"] = f; UN[f"C{ur}"].number_format = fmt; UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：創意的 AI 營收以 Google 自研 CPU 為主，顆數隨 TPU 顆數與 CPU 對 TPU 配比變動，不占 TPU 加速器份額；其他 ASIC 份額受 Broadcom、Marvell、聯發科份額共同限制。").font = BOLD
UN_NOTE = ur
UN.column_dimensions["A"].width = 56; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 13
UN.column_dimensions["G"].width = 56

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考"
V["A2"] = "循環位置：創意不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照聯發科、世芯；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-11-20 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "#,##0"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（現價 ÷ 近 12 月 EPS）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis，2026-10-08）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 三情境差在 CPU 配比、其他 ASIC 份額、車用與其他營收（顆數情境係數從 CY2028 開始）"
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
V.cell(R30, 1, "3. 規則值隱含股價（新台幣；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數").font = BOLD
hdr(V, R30 + 1, ["情境", "FY2027 EPS", "（同左）", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2027 EPS"])
VAL = {}
for j, s in enumerate(SC):
    i = R30 + 2 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f"=B{i}").number_format = "0.00"
    V.cell(i, 4, f"=D{CYR[s]}").number_format = "0.0"
    V.cell(i, 5, f"=C{i}*D{i}").number_format = "#,##0"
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
# 十年 P/E：companiesmarketcap 年底 P/E；自算＝digrin 12 月未調整股價 ÷ HiStock EPS（2016–2017 EPS 未找到）
PE_CMC = [16.9, 35.3, 24.9, 46.9, 49.9, 51.3, 22.4, 64.9, 50.7, 72.9]
PX_DEC = [78.5, 255.0, 206.0, 241.0, 339.0, 586.0, 641.0, 1740.0, 1360.0, 2125.0]
EPS_H = [None, None, 7.37, 4.73, 6.34, 10.9, 27.69, 26.18, 25.75, 28.13]
PE_SELF = [f"={p_}/{e_}" if e_ else None for p_, e_ in zip(PX_DEC, EPS_H)]
T10 = vr + 2
V.cell(T10, 1, "5. 十年 P/E（2016–2025 年底；兩來源平均，分位排名用；無負值或 >200 需剔除）").font = BOLD
hdr(V, T10 + 1, ["年底", "兩來源平均 P/E", "companiesmarketcap", "自算"])
RB0 = T10 + 16
for i, y in enumerate(range(2016, 2026)):
    rr = T10 + 2 + i
    V.cell(rr, 1, str(y))
    V.cell(rr, 2, f'=IF(COUNT(C{rr}:D{rr})=0,"",AVERAGE(C{rr}:D{rr}))').number_format = "0.00"
    V.cell(rr, 3, f'=IF(B{RB0 + 5 + i}="","",B{RB0 + 5 + i})').number_format = "0.00"
    V.cell(rr, 4, f'=IF(C{RB0 + 5 + i}="","",C{RB0 + 5 + i})').number_format = "0.00"
PE10 = f"$B${T10 + 2}:$B${T10 + 11}"
V.cell(T10 + 12, 1, "年數"); V[f"B{T10 + 12}"] = f"=COUNT({PE10})"
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "companiesmarketcap（年底 P/E）", "vals": PE_CMC, "tag": "Interested-party（資料商；2016–2025 共 10 年）"},
    {"label": "自算（digrin 12 月未調整股價 ÷ HiStock EPS）", "vals": PE_SELF, "tag": "Derived（價格為月資料的 12 月值；EPS：HiStock 2018–2025；2016–2017 EPS 未找到）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位，兩個來源分別取分位再平均。stockanalysis 2021–2025 年底 P/E（53.78、23.15、66.47、52.82、75.55）與自算相近，只作核對。十年 P/E 多為 NRE 比重高、營收規模小的時期（中位數約 50 倍），創意轉為 turnkey 量產為主後，倍數未必適用。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025", (V.cell(RB0 + 5, 1).value, V.cell(RB0 + 14, 1).value)
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# 0. 目標價（Andy 2026-10-25 11:28／11:53／12:22：DCF 與 Comparable 各半；DCF 負值取 0；列標籤依工作單逐字；B／C／D＝A 順利／B 平平／C 不如預期）
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
V.cell(4, 1, "0. 目標價").font = BOLD
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
# v0.3：標準版 DCF（FCFF＋WACC；tools/fcff_dcf.py）。DCF 明細在 DCF 頁；EBIT：FY2027–29＝推導區塊營業利益；FY2030–32（收斂法只有淨利）由淨利還原
SCN_NAME = {"A": "順利", "B": "平平", "C": "不如預期"}
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.3）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；金額：十億新台幣")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取各推導區塊「營業利益」（TIFRS；員工酬勞與股票薪酬已在營業費用內，不另扣）；FY2030–FY2032（收斂法只有淨利）＝歸屬母公司淨利 ÷（1 − 稅率）− 營業外淨額 nonop_f。"
              "稅率＝In 頁 tax。營業外收支（利息收入為主）不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出、營運資金：近三年（FY2023–FY2025）占營收平均，資本支出 FY2029 起線性收斂到 fc_cx_ss。")
DCF_NEXT = [4]
def dpaths(blocks, pre, tax="tax", nonop="nonop_f", lab=None, names=SC):
    out = []
    for s_ in names:
        bl = blocks[s_]
        ebit = {y: (f"{pre}{FC[y]}{bl['oi']}" if y <= 2029 else f"={pre}{FC[y]}{bl['ni']}/(1-{tax})-{nonop}") for y in YRS6}
        _r26, _r25 = f"{pre}D{bl['rev']}", f"{pre}C{bl['rev']}"   # 第三輪修正：stub 期用含 stub 期會計年度 FY2026（錨點）FCFF × stub_frac，不用 FY2027 全年
        out.append(dict(name=s_, label=(lab or "情境") + f" {s_}（{SCN_NAME[s_]}）", rev={y: f"{pre}{FC[y]}{bl['rev']}" for y in YRS6}, rev0=f"{pre}D{bl['rev']}",
                        ebit=ebit, tax={y: tax for y in YRS6}, ebit_note="FY2030 起由淨利還原",
                        stub_fcff=f"Q!$F$12*(1-{tax})+Q!$F$4*(fc_da-fc_cx-fc_cx_d)"))   # v0.3.5：資產負債表日 9-30，stub 期只剩 4Q26 → stub FCFF＝4Q26 單季 FCFF（4Q 營業利益稅後＋4Q 營收 ×（折舊率 − 資本支出率）＋4Q 營運資金變動 0；同世芯 v0.2.5、Cerebras v0.1.3）
    return out
def ddetail(paths, title):
    R_ = FD.write_detail(DCFW, DCF_NEXT[0], paths, list(YRS6), 1.0, conv_from=2029, title=title, fmt="#,##0.00", stub=True)
    DCF_NEXT[0] = R_["end"] + 1
    return R_
RD_ = ddetail(dpaths(PB, "PL!"), "三情境 FCFF 明細（十億新台幣；會計年度＝日曆年；評價日 2026-12-31）")
DCF_NEXT[0] = FD.write_checks(DCFW, DCF_NEXT[0], nc_bs="8.946683+0.501309+0.037984+0.032456-0.15-0.081368-0.179923",
                              nc_note="2026-09-30 資產負債表（NT$B；公開資訊觀測站 t164sb03）：現金 8.947＋短期投資 0.539＋非流動攤銷後成本 0.032 − 短期借款 0.150 − 租賃 0.261") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 34
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 12
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.00",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", beta_note="自算產業 β，Blume 調整，重新加槓桿")
for _j, _h in enumerate(["項目", "A（順利）", "B（平平）", "C（不如預期）", "說明"], 1): V.cell(SDCF["h"], _j, _h)
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"])
assert SDCF["dcf"] <= 24
_PE = lambda c, y: f"PL!{FC[y]}{SUMR[(dict(zip('BCD', SC))[c], 'eps')]}"
EPSR = {}   # v0.3：舊 0.1 節 EPS 列已移除（ROWMAP 相容）
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
PEERS = [("世芯-KY（Alchip）", "3661.TW", 15.89, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 17.15（2026-10-22 頁面，價格 3495）→ 前瞻 EPS 203.8；P/E＝2026-11-04 基準 15.6 × Yahoo Finance 日線收盤 2026-11-05 2960 ÷ 2026-11-04 收盤 3180（共識 EPS 不變）；工作單 px1113：倍數＝前版（2026-11-05）值 14.52 × Yahoo Finance 日線收盤 2026-11-13 4020.0 ÷ 2026-11-05 收盤 2960.0（共識 EPS 不變）；工作單 px1120：倍數＝前版（2026-11-13）值 19.72 × Yahoo Finance 日線收盤 2026-11-20 3240.0 ÷ 2026-11-13 收盤 4020.0（共識 EPS 不變）"),
         ("聯發科（MediaTek）", "2454.TW", 32.38, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 38.75（2026-10-22 頁面，價格 4010）→ 前瞻 EPS 103.5；P/E＝2026-11-04 基準 35.9 × Yahoo Finance 日線收盤 2026-11-05 3460 ÷ 2026-11-04 收盤 3715（共識 EPS 不變）；工作單 px1113：倍數＝前版（2026-11-05）值 33.44 × Yahoo Finance 日線收盤 2026-11-13 4120.0 ÷ 2026-11-05 收盤 3460.0（共識 EPS 不變）；工作單 px1120：倍數＝前版（2026-11-13）值 39.82 × Yahoo Finance 日線收盤 2026-11-20 3350.0 ÷ 2026-11-13 收盤 4120.0（共識 EPS 不變）"),
         ("博通（Broadcom）", "AVGO", 17.5, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 18.74（2026-10-30 頁面，價格 326.08）→ 前瞻 EPS 17.4；P/E＝2026-11-04 基準 18.71 × Yahoo Finance 日線收盤 2026-11-05 291.53 ÷ 2026-11-04 收盤 325.48（共識 EPS 不變）；工作單 px1113：倍數＝前版（2026-11-05）值 16.76 × Yahoo Finance 日線收盤 2026-11-13 347.01 ÷ 2026-11-05 收盤 291.53（共識 EPS 不變）；工作單 px1120：倍數＝前版（2026-11-13）值 19.95 × Yahoo Finance 日線收盤 2026-11-20 304.41 ÷ 2026-11-13 收盤 347.01（共識 EPS 不變）"),
         ("邁威爾（Marvell）", "MRVL", 21.66, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 42.09（2026-10-27 頁面，價格 237.6）→ 前瞻 EPS 5.645；P/E＝2026-11-04 基準 28.31 × Yahoo Finance 日線收盤 2026-11-05 133.55 ÷ 2026-11-04 收盤 159.8（共識 EPS 不變）；工作單 px1113：倍數＝前版（2026-11-05）值 23.66 × Yahoo Finance 日線收盤 2026-11-13 156.76 ÷ 2026-11-05 收盤 133.55（共識 EPS 不變）；工作單 px1120：倍數＝前版（2026-11-13）值 27.77 × Yahoo Finance 日線收盤 2026-11-20 122.28 ÷ 2026-11-13 收盤 156.76（共識 EPS 不變）")]
for i, (nm, tk, pe, dt, src) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "ASIC 設計服務與 ASIC 對手（世芯、聯發科、博通、邁威爾）；不含 A 股（非 A 股公司，Andy 2026-10-25 11:53）；智原資料日 2026-09-04 過舊，未列")
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{dict(zip('BCD', SC))[c]}*(ntm_w27*{_PE(c, 2027)}+ntm_w28*{_PE(c, 2028)}+ntm_w29*{_PE(c, 2029)})" for c in "BCD"), None, None], "#,##0.00",
     '="目標時點 "&TEXT(tgt_date,"yyyy-mm-dd")&"（股價日＋12 個月，自動算）起算的未來 12 個月：FY2027 "&TEXT(ntm_w27,"0.0%")&"、FY2028 "&TEXT(ntm_w28,"0.0%")&"、FY2029 "&TEXT(ntm_w29,"0.0%")')
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "#,##0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B35", None, None], "#,##0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "#,##0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "#,##0.00", "stockanalysis：19 位分析師平均 6,722，2026-10-08 擷取")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-11-20 收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝2026-10-08 股價 ÷ 前瞻 P/E（In 頁 cons_feps）")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{T["dcf12"]},"#,##0")&"～"&TEXT(B{T["dcf12"]},"#,##0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [f"=IF(px/{_PE(c, 2028)}>=MAX({PE10}),1,IF(px/{_PE(c, 2028)}<=MIN({PE10}),0,PERCENTRANK({PE10},px/{_PE(c, 2028)})))" for c in "BCD"], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 5 節兩來源平均）的分位；高於十年最大值記為 100%、低於最小值記為 0%；只作檢查，不進目標價")
V.cell(48, 1, "目標價方法")
V["B48"] = ("DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 新台幣 10 年期公債殖利率)、RONIC＝WACC；"
            "ke＝rf＋β ×（ERP 5%＋台灣國家風險溢酬），β 為自算台灣半導體產業無槓桿 β（同業 13 家中位數、Blume 調整）依市值 D/E 重新加槓桿；EV 加淨現金 ÷ 股數，以 ke 推到 12 個月後並扣期間股利（DCF 頁、tools/fcff_dcf.py）。"
            "折舊、資本支出、營運資金（含客戶預收）取 FY2023–25 占營收平均（資本支出 FY2029 起收斂到維持水準）。情境價值負值取 0。"
            "Comparable：世芯、聯發科、博通、邁威爾前瞻 P/E 中位數；創意本身前瞻 P/E 約 90–100 倍，遠高於同業，同業法偏向低估市場對創意的定價。"
            "主要偏誤：CPU 顆數綁 TPU 顆數與配比，未含一般運算 Axion 的獨立成長；車用、其他營收為簡化成長率；FY2030 起只用收斂法，DCF 偏低估；單一客戶集中（Google CPU 約一半營收）的下行只反映在情境 C。"
            "情境對應：A＝順利（tsmc 顆數 A、配比 0.80）、B＝平平（顆數 B、配比 0.65）、C＝不如預期（顆數 C、配比 0.50、下一代 CPU 份額 70%）")
for r_ in (T["dcftp"], 35, 39):
    V[f"B{r_}"].fill = KEY
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 16

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；FY2026 恆等於錨點，k_c、k_o 與其他營收毛利率在每個案例內重算）：對 FY2027、FY2028 營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("CPU 對 TPU 配比 −0.2", "CY2027 起配比 0.80 → 0.60", dict(atp="(-0.2)")), ("CPU 對 TPU 配比 +0.15", "CY2027 起 0.95", dict(atp="0.15")),
         ("下一代 CPU 份額 50%", "CY2028 起（基準 100%）", dict(gsh="gsh28_A_lo")),
         ("CPU 與 ASIC 顆數 ×0.8", "CY2027 起", dict(uf="uf_lo")), ("CPU 與 ASIC 顆數 ×1.2", "CY2027 起", dict(uf="uf_hi")),
         ("下一代 CPU 單價係數 1.75", "CY2028 起（基準 1.5）", dict(pfc="pfc_A_hi")), ("下一代 CPU 單價係數 1.0", "CY2028 起", dict(pfc="pfc_A_lo")),
         ("其他 ASIC 份額 +4pt", "CY2027 起（Maia 等放量）", dict(gop="0.04")), ("其他 ASIC 份額 0", "CY2027 起", dict(gop="(-1)")),
         ("量產毛利率 10%", "基準 15%（＋情境 A 調整 1pt）", dict(mt="m_tk_lo")), ("量產毛利率 19%", "", dict(mt="m_tk_hi")),
         ("車用 情境 C 路徑", "FY2027 ×2.0、FY2028 ×1.2", dict(am27="am27_C", am28="am28_C", ag29="ag29_C")),
         ("其他營收 情境 C 路徑", "FY2027 −5%、之後 0%", dict(go27="g_o27_C", goL="g_oL_C")),
         ("其他營收毛利率 −3pt", "FY2027 起", dict(gma="gmadj_lo")), ("營業費用彈性 0.6", "基準 0.3", dict(phi="phi_hi")),
         ("營業費用率 +2pt", "營業費用額外 +2% × 營收", dict(opxa="opx_adj_hi")), ("匯率 30", "基準 32（CPU、ASIC 美元營收換算）", dict(fx="fx_lo")),
         ("稅率 20%", "基準 15%", dict(tax="tax_hi"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0"), ("D", "gm", 2027, "0.00%"), ("E", "eps", 2027, "#,##0.00"),
                           ("G", "rev", 2028, "#,##0"), ("H", "gm", 2028, "0.00%"), ("I", "eps", 2028, "#,##0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"F{i}"] = f"=E{i}/E$4-1"; SE[f"J{i}"] = f"=I{i}/I$4-1"
    for c in "FJ": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 5 + len(cases) + 2 + 5 + 13 + 1; SB = {}   # v0.3：案例區塊起點移到目標價參數敏感度表（tools/fcff_dcf.write_sens，13 列）之後（原為第 40 列）
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "情境 B", "顆數 B；配比 0.5；下一代 CPU 份額 90%；其他營收 +8%", PB["B"], "PL!")
put_case(nn + 1, "情境 C", "顆數 C；配比 0.4；下一代 CPU 份額 70%；量產毛利率 −2pt", PB["C"], "PL!")
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：FY2027 最大的單一變數是 CPU 對 TPU 配比（CPU 顆數）與量產毛利率；FY2028 再加上 TPU 顆數情境與下一代 CPU 份額。車用與其他營收的情境差異較小。")
SENS_NOTE = nn + 3
TPS0 = nn + 5
# v0.3：舊 tp_r／tp_g／tp_w_dcf 七案改為標準版 DCF 參數案例（tools/fcff_dcf.write_sens：閉式公式與 DCF 頁明細同式；加權目標價）
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", beta_du="beta_du", usd=True,
                     title="目標價參數敏感度（v0.3 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPS_LAST = _tvs[1]
assert _tvs[2] <= base_row - 1, (_tvs, base_row)
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 44
for c in "CDEFGHIJ": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司說法、共識、券商。只作事後對照，不為對上數字而調參數。券商 FY2027–28 估計與法人 CPU 出貨估計為 Interested-party，不用於校準"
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
RC.cell(rr_, 1, "A. FY2026 錨點 vs 公司說法與共識").font = BOLD; rr_ += 1
rec("FY2026 營收 vs 共識", "=cons_rev26", pl("rev", 2026), "stockanalysis（17 位；2026-09-04）", "共識資料日在 3Q26 營收公布前；3Q26 營收季增 34.9%，遠高於公司說的高個位數至低雙位數", fmt="#,##0.0")
rec("FY2026 EPS vs 共識", "=cons_eps26", pl("eps", 2026), "stockanalysis（2026-09-04）", "共識區間 45.73–60.51；外資 52.96；優分析 58.23")
rec("FY2026 毛利率 vs 公司 20% 以上（百分點）", "=co_gm26", pl("gm", 2026), "優分析 2026-09-22（法說）", "", fmt="0.0%", pt=True)
rec("FY2026 營業利益率 vs 公司雙位數下限（百分點）", "=co_opm26", pl("oim", 2026), "優分析 2026-09-22（法說）", "", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "B. CPU 與車用 vs 法人（市場層 TPU 顆數 × 配比口徑）").font = BOLD; rr_ += 1
rec("CY2027 創意 CPU 顆數 vs 法人約 400 萬顆", "=cpu_u27", pl("cu", 2027), "經濟日報 2026-10-07", "法人另一說 350 萬顆（2026-09-08）；達到 400 萬顆需配比約 0.73（含一般運算 Axion）", fmt="0.00")
rec("CY2027 達到法人 CPU 顆數所需配比（＝400 萬 ÷ TPU 顆數）", None, lambda s: f"=cpu_u27/PL!E{PB[s]['u_tpu']}", "推導", "市場層 CY2027 TPU 5.5 百萬顆", fmt="0.00")
rec("FY2027 CPU ÷ 營收 vs 本國投顧 50.3%（百分點）", "=dom_cpu27", pl("csh", 2027), "經濟日報 2026-04-28", "", fmt="0.0%", pt=True)
rec("FY2027 車用 ÷ 營收 vs 公司雙位數下限（百分點）", "=co_auto27", pl("ash", 2027), "優分析 2026-09-22（法說）", "", fmt="0.0%", pt=True)
rec("FY2027 車用 ÷ 營收 vs 本國投顧北美車用 34.9%（百分點）", "=dom_ts27", pl("ash", 2027), "經濟日報 2026-04-28", "本國投顧比重遠高於公司說法；北美專案主要在 2H27 後貢獻", fmt="0.0%", pt=True)
rec("FY2027 每顆創意 CPU 營收（校準後）", None, pl("cppu", 2027), "推導", "US$K；k_c × 每顆營收", fmt="0.00")
RC.cell(rr_, 1, "C. EPS vs 券商與共識（校準未使用）").font = BOLD; rr_ += 1
rec("FY2027 EPS vs 市場共識（Visible Alpha）", "=va_eps27", pl("eps", 2027), "工商時報 2026-07-31", "資料日在 3Q26 營收公布前")
rec("FY2027 EPS vs 外資", "=fb_eps27", pl("eps", 2027), "工商時報 2026-07-31", "")
rec("FY2027 EPS vs 優分析資料庫", "=ua_eps27", pl("eps", 2027), "優分析 2026-09-22", "")
rec("FY2028 EPS vs 外資", "=fb_eps28", pl("eps", 2028), "工商時報 2026-07-31", "")
rec("共識前瞻 12 月 EPS vs 模型（情境加權；年度權重依目標時點）", "=cons_feps", lambda s: f"=Val!B{T['feps']}", "stockanalysis 前瞻 P/E 推得", "三欄同值（情境加權）")
RC.cell(rr_, 1, "D. 校準與份額").font = BOLD; rr_ += 1
rec("k_c（CPU 校準係數）", None, lambda s: f"=PL!D{PB[s]['kc']}", "FY2026 CPU 營收 ÷ 未校準", "接近 1＝法人 CPU 顆數 × 每顆 1,000 美元與 FY2026 CPU 拆分一致", fmt="0.000")
rec("k_o（AI ASIC 校準係數）", None, lambda s: f"=PL!D{PB[s]['ko']}", "FY2026 AI ASIC ÷ 未校準", "< 1：創意 turnkey 只含晶圓與封裝轉售", fmt="0.000")
rec("其他營收毛利率（FY2026 殘差）", None, lambda s: f"=PL!D{PB[s]['gmx']}", "FY2026 毛利殘差", "含 NRE（毛利率高）；FY2025 NRE 約占營收 34%", fmt="0.00%")
rec("CY2028 Broadcom＋Marvell＋聯發科（高）＋創意 其他 ASIC 份額", 1.0, lambda s: f"=Units!E{UR['sum_' + s]}", "avgo、mrvl、mediatek 成品", "應 ≤ 100%", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "E. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以創意 AI 量產營收 ÷ 部署 GW 對照 Tokenomics 非 NVIDIA 加速器比例"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.column_dimensions["A"].width = 80
for c in "BCDEFGH": RC.column_dimensions[c].width = 11
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60
RECON_LAST = rr_ - 1

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司財報與法說內容多為媒體轉述；券商、資料商、媒體皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("媒體：經濟日報 2026-07-30（2Q26 營收、營業利益、淨利、EPS、毛利率、turnkey 占 83%；1H26）", UDN2),
        ("媒體：工商時報 2026-07-31（2Q26 EPS；外資 FY2026–28 EPS、目標價 6,500；Visible Alpha 共識）", CT2),
        ("媒體：優分析 2026-09-22（法說轉述：3Q26 營收、毛利率、費用方向；全年毛利率 20% 以上；NRE、turnkey 成長；車用占比）", UAG),
        ("媒體：優分析 2026-01-30（4Q25 法說：不再給季度區間指引；北美 68%；加密貨幣降為個位數）", UA1),
        ("媒體：科技新報（2026 年 9 月營收、前 9 月累計）", SEP26),
        ("媒體：經濟日報 2026-10-07（3Q26 營收 187.5 億；CPU 出貨 2026 約 125 萬、2027 約 400 萬顆；CPU 對 TPU 1:2）", UDN10),
        ("媒體：經濟日報 2026-09-08（CPU 2027 出貨由 250 萬上修至 350 萬顆；HBM4 PHY、COUPE）", UDN9),
        ("媒體：經濟日報 2026-04-28（本國投顧：2027 CSP CPU 50.3%、北美車用 34.9%；每顆 Arm CPU 配 2 顆 ASIC）", UDN4),
        ("媒體：經濟日報 2026-01-31（FY2025 營收 341.4 億；turnkey 約 64%、NRE 約 34%；AI 約 25%）", UDN1),
        ("券商轉述：科技新報 2026-05-05（摩根士丹利：Google CPU 占營收約一半、北美車用 AI 晶片毛利率高於 15%）", MS5),
        ("券商轉述：科技新報 2026-05-08（美銀：1Q26 營收與淨利、Maia 200、Axion 3 奈米）", BOFA5),
        ("資料商：stockanalysis（股數、近 12 月 EPS、前瞻 P/E、共識目標價）", SA), ("資料商：stockanalysis 共識頁（FY2026 共識，2026-09-04）", SAF),
        ("資料商：stockanalysis 財報與比率頁（FY2021–25 損益、ROE、年底 P/E）", SAI + "；" + SAR),
        ("資料商：stockanalysis 股價歷史（10-22 收盤 7,585）", SAH), ("資料商：財報狗（10-22 收盤核對、近四季 EPS）", SDOG),
        ("資料商：stockanalysis 同業前瞻 P/E（3661、2454、AVGO、MRVL）", "https://stockanalysis.com/quote/tpe/3661/；https://stockanalysis.com/quote/tpe/2454/；https://stockanalysis.com/stocks/avgo/；https://stockanalysis.com/stocks/mrvl/"),
        ("資料商：companiesmarketcap 年底 P/E", "https://companiesmarketcap.com/global-unichip-corp/pe-ratio/"),
        ("資料商：digrin 月股價（12 月未調整值）", "https://www.digrin.com/stocks/detail/3443.TW/price"),
        ("資料商：HiStock 歷年 EPS（2018–2025）與季 EPS", HIS),
        ("市場層：tsmc、avgo、mrvl、mediatek 成品與 markets/memory UNITS、SCEN_UNITS（本 repo，唯讀）", f"{rel(TSMC_F)}；{rel(AVGO_F)}；{rel(MRVL_F)}；{rel(MTK_F)}；markets/memory/market.py"),
        ("3Q26 財報已取得（公開資訊觀測站 t164sb03／t164sb04）；法說待補。待補（人工）：客戶名稱與 CPU、ASIC、車用營收金額；每顆 CPU 營收；HBM 採購方式；下一代 CPU 設計夥伴；1Q、2Q26 稅前利益；2016–2017 EPS 與 2016–2020 淨利率（十年平均）；前瞻 P/E 十年歷史（Bloomberg）", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("創意電子（3443.TW）收支與估值模型 v0.1.1（AI 半導體 Project：運算層，ASIC 設計服務＋量產；台積電體系）　2026-10-25", True),
 ("版本：v0.1（初版）。CPU 顆數＝台積電模型的 Google TPU 顆數 × CPU 對 TPU 配比；其他 ASIC 顆數讀台積電模型、每顆核心售價讀 Broadcom 模型，份額與 Broadcom、Marvell、聯發科合計不超過 100%；車用與其他營收用簡化成長。本版未做先驗。", False),
 ("模型命題：創意的營收由 NRE 轉為 Google 自研 Arm CPU（Axion）的 turnkey 量產（晶圓與封裝轉售、毛利率低）。FY2026 營收約翻倍、3Q26 單季 187.5 億元；以 TPU 顆數 × CPU 配比推 CPU 顆數，再加其他 ASIC、車用與 NRE，FY2027–28 的營收與 EPS 有多少？現價約 90 倍前瞻 P/E 需要哪一條路徑？", False),
 ("核心問題：在市場層 TPU 顆數（CY2027 5.5 百萬顆）與 CPU 對 TPU 配比口徑下，創意 FY2027–28 的 CPU 顆數與 EPS 離法人估計（CPU 400 萬顆、FY2027 EPS 94–139 元）多遠；差距靠配比、份額還是車用；現價隱含的倍數與同業差多少。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。FY2025A 實績、FY2026 錨點、FY2027–FY2029 驅動因子推導、FY2030–FY2032 收斂法。金額：十億新台幣；EPS：新台幣（基本）。口徑：歸屬母公司淨利（TIFRS）。FY2026 錨點＝1–3Q26 財報實績（3Q26＝前 9 月 − 1H26；公開資訊觀測站）＋4Q26 假設；資產負債表日 2026-09-30（v0.3.5 起）。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("Google CPU 量產：tsmc 成品的 Google TPU 顆數 × 情境係數（CY2028–29；tsmc／markets/memory 同字母）× CPU 對 TPU 配比（CY2026 0.325 校準；CY2027 起 A／B／C 0.6／0.5／0.4）× 創意份額（CY2028 起 100%／90%／70%）× 每顆營收 1.0K（CY2028 起 ×1.2／1.1／1.0）× k_c（FY2026 以錨點 CPU 拆分 48% 校準）× 匯率 32。", False),
 ("AI ASIC 量產：tsmc 成品的其他 ASIC 顆數 × 創意份額（CY2026 3%；CY2027 6%／4%／2%；CY2028 起 8%／5%／2%）× Broadcom 模型核心售價 6K × k_o。車用：FY2026 錨點（營收 5%）× FY2027 ×4.0／3.0／2.0、FY2028 ×2.0／1.6／1.2。其他（NRE＋其他量產）：FY2027 +15%／+8%／−5%、之後 +10%／+5%／0%。", False),
 ("毛利：AI 量產（CPU、AI ASIC）毛利率 15%（Assumed；情境 A +1pt、C −2pt）、車用 16%；其他營收毛利率為 FY2026 殘差（Derived，含 NRE）後沿用。營業費用彈性 0.3、年增下限 8%；營業外 0.5、稅率 15%、股數 134.01M。", False),
 ("校準：FY2026 ＝ 1–3Q26 財報實績（3Q26＝公開資訊觀測站前 9 月 − 1H26）＋4Q26 假設（營收季增 36.7%＝10、11 月月營收實績、毛利率 18.5%）。營收拆分（CPU 48%、AI ASIC 3%、車用 5%）為 Assumed。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.3 起為標準版：無槓桿自由現金流 FCFF＋WACC，FY2027–32 明確期＋永續，三情境權重 0.3／0.5／0.2，情境價值負值取 0；明細見 DCF 頁）＋0.5 × Comparable 目標價（世芯、聯發科、博通、邁威爾前瞻 P/E 中位數 × 12 個月後前瞻 EPS；不含 A 股）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。十年平均淨利率未找到，B、C 依工作單以 FY2029 × 0.8 代替。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字多取自媒體轉述財報與法說；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) 公司未揭露客戶名稱與 CPU、AI ASIC、車用營收金額，FY2026 拆分與毛利率為 Assumed；(2) CPU 顆數綁 TPU 顆數 × 配比，法人 CY2027 約 400 萬顆需配比約 0.73，超出本模型 A 情境 0.6，修訂市場層 TPU 顆數應由市場層提出，不在本模型自改；(3) 其他 ASIC 份額受 Broadcom、Marvell、聯發科份額限制（CY2028 上限 25%），分母含 Ascend 等非台積電產品；(4) 單一客戶集中（Google CPU 約一半營收），情境 C 只反映配比、份額下修，未含失去客戶；(5) 1Q、2Q26 稅前利益為推估（1–3Q 合計＝財報前 9 月）；(6) 十年 P/E 多為 NRE 主導期；2016–2017 自算 EPS 未找到；(7) R4 產業部署路徑未建（Recon 預留列）；(8) v0.3 標準版 DCF 的折舊、資本支出、營運資金以 FY2023–25 占營收平均推估；營運資金平均為負（客戶預收大於應收與存貨），營收成長時帶來現金流入，量產比重提高後可能轉正（Sens 測 −10%／+10%）。", False), ("", False),
 ("情境對照表（A／B／C 讀同字母的行業情境；公司特有變數 A 最有利、C 最不利）", True),
 ("行業：TPU、其他 ASIC 顆數係數＝tsmc In 頁 um28／um29（＝markets/memory SCEN_UNITS：A 1.0／1.0、B 0.8／0.85、C 0.6／0.6）。不讀 markets/equipment、markets/network（創意無設備、網通營收）。", False),
 ("公司特有：CPU 對 TPU 配比 0.6／0.5／0.4；下一代 CPU 份額 100%／90%／70%、單價係數 1.2／1.1／1.0；其他 ASIC 份額 CY2027 6%／4%／2%、CY2028 起 8%／5%／2%；車用倍數 FY2027 4.0／3.0／2.0、FY2028 2.0／1.6／1.2；其他營收 FY2027 +15%／+8%／−5%、之後 +10%／+5%／0%；量產毛利率調整 +1／0／−2pt。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170


# ---------------- v0.1.1：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00、14:17）；各頁只在現有最後一列之後追加，不位移既有列 ----------------
_up = next(r for r in range(1, V.max_row + 1) if V.cell(r, 1).value == "上檔空間：加權目標價")
GRADE_ROW = V.max_row + 2; REC_ROW = GRADE_ROW + 1
V.cell(GRADE_ROW, 1, "上檔空間級距")
V.cell(GRADE_ROW, 2, f'=IF(B{_up}>0.5,"大於 50%",IF(B{_up}>0.25,"25%–50%",IF(B{_up}>=0,"0%–25%",IF(B{_up}>=-0.25,"0%～−25%",IF(B{_up}>=-0.5,"−25%～−50%","小於 −50%")))))')
V.cell(GRADE_ROW, 5, f"以「上檔空間：加權目標價」（B{_up}）分六級（Andy 2026-10-25 14:00）")
V.cell(REC_ROW, 1, "投資建議")
V.cell(REC_ROW, 2, f'=IF(B{_up}>0.5,"強力買進",IF(B{_up}>0.25,"買進",IF(B{_up}>=-0.25,"中立",IF(B{_up}>=-0.5,"放空","強力放空"))))')
V.cell(REC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
OBS = ['目標價 NT$3,968（DCF 2,268、Comparable 相對倍數調整後 5,668 各半），比現價 7,585（2026-10-22）低 47.7%，級距 −25%～−50%，投資建議維持放空。v0.2 滾入 3Q26 實績（營收 187.5 億、毛利率 20.58%、EPS 16.95；前三季 EPS 40.84）：毛利率與營業外收入高於原假設，FY2026 EPS 60.7 → 62.2，加權目標價 3,911 → 3,968（+1.5%）。', '情境分歧最大：FY2028 EPS A／B／C 為 199.7／115.2／52.0，DCF 情境價值 3,785／1,992／682；即使 A 情境 DCF 也只有現價的 50%。12 個月後前瞻 EPS 124.8，同業前瞻 P/E 中位數下的 Comparable 為 3,573（未調整），市場給創意的 Google CPU 成長溢價本模型只以相對倍數調整部分反映。', '4Q26 仍為假設（營收季增 35%、毛利率 18.5%；公司未給季度區間指引）；CPU 對 TPU 配比是 FY2027 EPS 最敏感的變數（Sens 頁）。下一個檢驗點是 10–12 月月營收與 4Q26 財報（2027-02）。']   # 重點觀察（與 README.md 相同文字；數字取自重算後的 Val／PL／Sens 頁）
_rr = RD.max_row + 1
RD.cell(_rr, 1, 'v0.1.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁末新增「上檔空間級距」「投資建議」兩列（Andy 2026-10-25 14:00、14:17 固定規則），README 頁末新增投資建議與重點觀察三點；既有儲存格位置與數值不變。')
RD.cell(_rr + 1, 1, f'="投資建議："&Val!B{REC_ROW}&"（依上檔空間固定規則）"').font = Font(bold=True)
for _j, _t in enumerate(OBS, 1): RD.cell(_rr + 1 + _j, 1, f"重點觀察 {_j}：" + _t)
if os.environ.get("RATING_ROWMAP"):   # 除錯用：輸出新增列號（供撰寫 html.json）；CI 不設此變數
    print("ROWMAP", GRADE_ROW, REC_ROW, _rr, _rr + 1, _rr + 2)


# ---------------- v0.1.2（2026-10-28）：分部原則重建（Q 頁第 33 列起追加；不位移既有列，數值不變） ----------------
Q.cell(33, 1, "官方報告分部與營收類別（FY2025；分部原則第 3 條）").font = BOLD
for _r, _lab, _v, _tag, _s1, _s2 in (
        (34, "單一營運部門（ASIC 設計服務）營收", 34.141, "Verified", "公司 FY2025 財報：單一應報導部門", "與第 4 列 FY2025 營收同一數字（公司揭露）"),
        (35, "  委託設計（NRE）", "=B34*0.34", "Interested-party", "經濟日報 2026-01-31（萬寶週刊）：NRE 約占 34%", "比重為媒體轉述公司數字；金額為推得"),
        (36, "  量產（Turnkey）", "=B34*0.64", "Interested-party", "同上：Turnkey 約占 64%", "本模型的 Google CPU、AI ASIC、車用量產皆屬 Turnkey；推估年不拆 NRE／Turnkey"),
        (37, "  其他（差額）", "=B34-B35-B36", "Derived", "—", "原文未說明其餘約 2%"),
        (38, "檢查：分部合計 − 合併營收", "=B34-B4", "Derived", "—", "應為 0")):
    Q.cell(_r, 1, _lab); Q[f"B{_r}"] = _v; Q[f"B{_r}"].number_format = "#,##0.000"
    if not (isinstance(_v, str) and _v.startswith("=")): Q[f"B{_r}"].font = BLUE
    Q.cell(_r, 8, _tag); Q.cell(_r, 9, _s1); Q.cell(_r, 10, _s2)
_rr = RD.max_row + 1
RD.cell(_rr, 1, "v0.1.2（2026-10-28）：分部原則重建（數值不變）。創意為單一應報導部門；Q 頁第 33 列起追加 FY2025 部門營收、營收類別（NRE 約 34%、Turnkey 約 64%，經濟日報轉述）與核對列「分部合計 − 合併營收」。推估年仍以 Google CPU／AI ASIC／車用／其他拆分，不拆 NRE／Turnkey。")
RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.1.1", "v0.1.2")

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "guc")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
RD.cell(RD.max_row + 2, 1, "v0.2（2026-10-31）：滾入 3Q26 實績（2026-10-29 財報：前三季營收 440.99 億、毛利 99.68 億、營業利益 60.52 億、淨利 54.73 億、EPS 40.84；3Q26＝前三季 − 上半年：營收 187.5 億、毛利率 20.58%、營業利益 25.54 億、EPS 16.95）；FY2026 EPS 60.7 → 62.2，加權目標價 3,911 → 3,968，投資建議維持放空。")
apply_in_layout.apply(wb, "v0.1.3", "2026-10-30")  # v0.1.3：In 頁版面（個股模型原則第 8 節；數值不變）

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
    """Wattonomics 錨定案例的單一路徑目標價（Sens 頁）：DCF 列先寫 v0.2 股東現金流式，v0.3 起由呼叫端覆寫為標準版 FCFF 明細（DCF 頁）的推到 12 個月後價值；
    Comparable＝tp_comp_adj × 本路徑前瞻 EPS ÷ 情境加權前瞻 EPS。
    ew／eb：年 → 儲存格（案例／情境 B）。回傳 {鍵: 儲存格}。"""
    from openpyxl.styles import Font as _F
    ys = list(yrs)
    def dcf(e):
        cf = lambda y: f"{e(y)}*(1-MIN(tp_g/tp_roe,0.8))"
        pv = "+".join(f"{cf(y)}/(1+tp_r)^{t}" for t, y in enumerate(ys, 1))
        v = f"{pv}+{cf(ys[-1])}*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^{len(ys)}"
        return (f"MAX(0,{v})" if floor else f"({v})") + "*(1+tp_r)"
    for j, lab in enumerate(["目標價（單一路徑）", "Wattonomics 錨定", "情境 B", "基準（情境加權，Val 第 0 節）"]): SE.cell(r0, 1 + j, lab).font = _F(bold=True)
    R = {"dcf": r0 + 1, "fwd": r0 + 2, "comp": r0 + 3, "tp": r0 + 4, "chk": r0 + 5}
    SE.cell(R["dcf"], 1, "DCF 價值推到 12 個月後（×(1＋tp_r)）"); SE.cell(R["dcf"], 2, "=" + dcf(ew)); SE.cell(R["dcf"], 3, "=" + dcf(eb)); SE.cell(R["dcf"], 4, f"=Val!B{T['dcftp']}")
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
    SE.cell(R["chk"], 1, "核對：情境 B 欄 DCF − Val 第 0 節情境 B（應為 0）"); SE.cell(R["chk"], 3, f"=C{R['dcf']}-Val!C{T[dcf12]}").number_format = "0.000000"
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
SE.cell(_w0 + 2, 1, '做法：FY(t)＝CY(t)。FY2027 起創意 Google CPU 顆數（TPU 顆數 × 配比 × 份額）與 AI ASIC 顆數（其他 ASIC 顆數 × 份額）再乘 wta（FY2027＝wta_27 … FY2029＝wta_29）；k_c、k_o 由 FY2026 校準不受影響；車用、其他營收不乘。FY2030–FY2032 沿用 PL 收斂法（營收年增收斂到 fade_gB；淨利率收斂目標＝本案例 FY2029 淨利率 × 0.9，與 PL 情境 B 的 fade_mB 同規則）。')
_t0 = _w0 + 4
SB_W = engine(SE, _t0 + 6, "案例區塊：Wattonomics 錨定（情境 B × wta）", scn="B", wta=WTA_D)
for _y in FADE:   # 淨利率收斂目標：情境 B 規則（FY2029 淨利率 × 0.9）套用在本案例自己的 FY2029
    _c = SE[f"{FC[_y]}{SB_W['nim']}"]; assert "fade_mB" in _c.value; _c.value = _c.value.replace("fade_mB", f"($G{SB_W['nim']}*0.9)")
_ew = lambda y: f"{FC[y]}{SB_W['eps']}"; _eb = lambda y: f"PL!{FC[y]}{SUMR[('B', 'eps')]}"
_W = _wta_tp_t(SE, SB_W["end"] + 1, _ew, _eb, T, [(2027, "ntm_w27"), (2028, "ntm_w28"), (2029, "ntm_w29")], '#,##0.00')
# v0.3：DCF 改為標準版（FCFF＋WACC）：本路徑在 DCF 頁另寫一個明細區塊（與三情境同式），覆寫 _wta_tp_t 的舊股東現金流 DCF 列
_RW = ddetail(dpaths({"B": SB_W}, "Sens!", lab="Wattonomics 錨定 × 情境", names=("B",)), "Sens 案例路徑：Wattonomics 錨定（情境 B × wta）FCFF 明細（未進基準）")
_wr = int(_W["tp_w"][1:]) - 3
SE.cell(_wr, 1, "DCF 價值推到 12 個月後（標準版 FCFF＋WACC；×（1＋ke）^t_tgt − 期間股利）")
SE.cell(_wr, 2, f"=DCF!$C${_RW['paths']['B']['v12']}"); SE.cell(_wr, 3, f"=DCF!$C${RD_['paths']['B']['v12']}")
SE.cell(_wr + 4, 1, "核對：情境 B 欄 DCF − Val 第 0.1 節情境 B 價值推到 12 個月後（應為 0）")
_e = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"
_wta_table(SE, _t0, [("FY2027 EPS", "#,##0.00"), ("FY2028 EPS", "#,##0.00"), ("目標價", '#,##0.00')],
           [("基準（Sens 主表基準＝情境 A；目標價＝情境加權）", [_e("A", 2027), _e("A", 2028), _W["tp_base"]]),
            ("情境 B（案例底）", [_e("B", 2027), _e("B", 2028), _W["tp_b"]]),
            ("Wattonomics 錨定（情境 B × wta）", [_ew(2027), _ew(2028), _W["tp_w"]])])
# ---------------- v0.3（2026-11-05）：README 重點觀察 1、2 改公式、「展示層」「命題回覆」兩段（個股 HTML 版面規格 v1.0；數字皆為公式）、版本說明 ----------------
_tvsh = SDCF["tvsh"]
_TVF = f'IF(MAX(Val!B{_tvsh}:D{_tvsh})>0.8,"終值現值占 EV 超過 80% 的情境："&IF(Val!B{_tvsh}>0.8,"A ","")&IF(Val!C{_tvsh}>0.8,"B ","")&IF(Val!D{_tvsh}>0.8,"C ","")&"（DCF 價值高度依賴終值假設，需留意）。","")'   # 第二輪修正：終值占 EV > 80% 的情境標示（公式判斷）
_USD = next(r for r in range(1, SE.max_row + 1) if SE.cell(r, 1).value == "美元口徑折現")
_DWK = next(r for r in range(_tvs[0], SE.max_row + 1) if str(SE.cell(r, 1).value).startswith("DCF 權重")) - _tvs[0]   # DCF 權重案例（模組 v2 加美元口徑列後下移一列；依標籤定位）   # Sens「美元口徑折現」列（C＝加權目標價、D＝相對基準）
def XF(*parts):
    out = []
    for p_ in parts:
        if isinstance(p_, tuple): out.append(p_[0]); continue
        t_ = p_.replace('"', '""')
        out += [f'"{t_[i:i + 200]}"' for i in range(0, len(t_), 200)]
    return "=" + "&".join(out)
_vr = lambda p_: next(r for r in range(1, V.max_row + 1) if str(V.cell(r, 1).value or "").strip().startswith(p_))
_B = lambda k, c="B": f"Val!{c}{T[k]}"
_E = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"
_P = lambda k, s_, y: f"PL!{FC[y]}{PB[s_][k]}"
_CN = [c[0] for c in cases]
_SF = lambda nm, col="F": f"Sens!{col}{5 + _CN.index(nm)}"
_TS = lambda k, col="D": f"Sens!{col}{_tvs[0] + k}"
_own, _pmed10 = (f"Val!B{_vr(p_)}" for p_ in ("本公司 10 年中位數", "同業 10 年中位數的中位數"))
_rec, _grd = f"Val!B{REC_ROW}", f"Val!B{GRADE_ROW}"
_EN = f"Val!B{O + 7}"
_M = f"({_B('pmed')}*rm_factor)"
_T = lambda x, f="#,##0": (f'TEXT({x},"{f}")',)
_SP = '"+0.0%;-0.0%"'
_S = lambda x: (f"TEXT({x},{_SP})",)
_HL = lambda x: (f'IF({x}>=0,"高 ","低 ")&TEXT(ABS({x}),"0.0%")',)
_dP = f"tp_w_dcf*({_B('dcftp')}-px)"; _cP = f"(1-tp_w_dcf)*(tp_comp_adj-px)"
_RRD = {}
for _r in range(1, RD.max_row + 1):
    _v = str(RD.cell(_r, 1).value or "")
    for _k in ("1", "2", "3"):
        if _v.startswith((f"重點觀察 {_k}：", f'="重點觀察 {_k}：')): _RRD.setdefault(_k, _r)
assert len(_RRD) == 3, _RRD
_CMP = ("拆到估值來源：加權目標價相對現價的差距（", (f'TEXT({_B("tpw")}-px,"+#,##0;-#,##0")',), " 元）中，DCF 部分 ", (f'TEXT({_dP},"+#,##0;-#,##0")',), "（約 ", (f'TEXT({_dP}/({_B("tpw")}-px),"0%")',),
        "）、Comparable 部分 ", (f'TEXT({_cP},"+#,##0;-#,##0")',), "（約 ", (f'TEXT({_cP}/({_B("tpw")}-px),"0%")',), "），", (f'IF(ABS({_dP})>=ABS({_cP}),"主因是 DCF","主因是 Comparable")',),
        "：標準版 DCF ", _T(_B("dcftp")), " 元只有現價的 ", (f'TEXT({_B("dcftp")}/px,"0%")',), "（WACC ", _T("wacc", "0.0%"), "）。Comparable 以同一時間窗（現在的未來 12 個月）比較：本模型 EPS（情境 B）約 ", _T(_EN, "0.00"),
        " 元、比共識前瞻 EPS ", _T("cons_feps", "0.00"), " 元", _HL(_EN + "/cons_feps-1"), "，現價相當於 ", _T("px/" + _EN, "0.0"), " 倍（以共識 EPS 計 ", _T("px/cons_feps", "0.0"),
        " 倍）；Comparable 用的倍數是同業前瞻 P/E 中位數 ", _T(_B("pmed"), "0.0"), " 倍 × 相對倍數調整係數 ", _T("rm_factor", "0.00"), "＝", _T(_M, "0.0"), " 倍（創意十年前瞻本益比中位數 ", _T(_own, "0.0"),
        " 倍高於同業的 ", _T(_pmed10, "0.0"), " 倍），再乘一年後的前瞻 EPS（情境加權 ", _T(_B("feps"), "0.00"), " 元，比現在", _HL(_B("feps") + "/" + _EN + "-1"), "）。")
RD.cell(_RRD["1"], 1, XF("重點觀察 1：目標價 NT$", _T(_B("tpw")), "（DCF ", _T(_B("dcftp")), "、Comparable（相對倍數調整後）", _T("tp_comp_adj"), "；DCF 權重 ", _T("tp_w_dcf", "0%"),
    "），比現價 ", _T("px"), "（2026-10-22）", _HL(_B("upw")), "，級距 ", (_grd,), "、投資建議 ", (_rec,), "（v0.2 為放空；v0.3 DCF 改為標準版後 DCF 目標價由 2,268 降為 ", _T(_B("dcftp")), "）。", *_CMP))
RD.cell(_RRD["2"], 1, XF("重點觀察 2：情境分歧最大：FY2028 EPS A／B／C 為 ", _T(_E("A", 2028), "0.0"), "／", _T(_E("B", 2028), "0.0"), "／", _T(_E("C", 2028), "0.0"), "，DCF 情境價值（v0.3 標準版，推到 12 個月後）",
    _T(_B("dcf12", "B")), "／", _T(_B("dcf12", "C")), "／", _T(_B("dcf12", "D")), "；即使 A 情境 DCF 也只有現價的 ", (f'TEXT({_B("dcf12", "B")}/px,"0%")',), "。12 個月後前瞻 EPS ", _T(_B("feps"), "0.0"),
    "，同業前瞻 P/E 中位數下的 Comparable 為 ", _T(_B("comptp")), "（未調整），市場給創意的 Google CPU 成長溢價本模型只以相對倍數調整部分反映。"))
_r = RD.max_row + 2
RD.cell(_r, 1, XF("v0.3.2（2026-11-06）：第三輪修正。(1) Stub 期 FCFF 改用含 stub 期會計年度 FY2026（錨點）FCFF × stub_frac（原誤用 FY2027 全年）：情境 B ", (f'TEXT(Val!C{SDCF["stub"]},"0.00")',),
    "，淨現金滾到評價日 ", (f'TEXT(Val!C{SDCF["ncr"]},"0.00")',), "（NT$B）。(2) 現價改 2026-11-04 收盤 ", _T("px"), "（Yahoo Finance；原 2026-10-22）；Comparable 同業前瞻 P/E 與本公司前瞻 P/E 改為 11-04 收盤 ÷ 資料商前瞻 EPS，同業中位數 ", _T(_B("pmed"), "0.00"),
    "。加權目標價 ", _T(_B("tpw"), "#,##0.00"), "（上檔 ", _S(_B("upw")), "，", (_rec,), "）。(3) 展示文字：β 來源改引用 docs/plan/自算產業β_20261105.md（刪本機路徑）；重點觀察 1 刪除調整前舊說明；級距列名「六級，供分組」；情境驅動收斂法列名中性；Sens「g ±1pt」改「g −1pt／上限 rf」。",
    "(4) HTML：DCF 彙總主表顯示「＋Stub 期 FCFF」「淨現金滾到評價日」；情境驅動表百分比格式化；橫幅標明新台幣。")); _r += 1
RD.cell(_r, 1, XF("v0.3.1（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正；Andy 2026-11-05 23:16 定案）。(1) 資產負債表：沿用 2026-06-30（3Q26 財報 2026-10-29 已通過，但明細在建置環境取不到，待補），淨現金 ",
    (f'TEXT(dcf_nc,"0.00")',), "。(2) Stub 期：評價日 2026-12-31，淨現金滾到評價日＝上述＋stub 期 FCFF（各情境 FY2027 FCFF × stub_frac ", (f'TEXT(stub_frac,"0.000")',), " 年；情境 B ",
    (f'TEXT(Val!C{SDCF["stub"]},"0.00")',), "）− 已宣告股利 ", (f'TEXT(stub_div,"0.00")',), "（2026 年股利已於 6 月 30 日發放）＝", (f'TEXT(Val!C{SDCF["ncr"]},"0.00")',), "（十億新台幣）。",
    "DCF 目標價 1,805.92 → ", _T(_B("dcftp"), "#,##0.00"), "、加權目標價 3,737.11 → ", _T(_B("tpw"), "#,##0.00"), "（上檔 ", _S(_B("upw")), "，", (_rec,), "）。(3) β 敏感度：低／高改為 β_u ∓ 0.3 各自重新加槓桿（In 頁 beta_du）。",
    "(4) 新增 Sens「美元口徑折現」：rf＝美國 10 年期 ", _T("rf_us", "0.00%"), "＋CRP、g＝MIN(3%, ", _T("rf_us", "0.00%"), ")，其他不變；加權目標價 ", _T(f"Sens!C{_USD}", "#,##0"), " 元（", _S(f"Sens!D{_USD}"), "）。",
    "(5) ke 說明格改由模組參數 beta_note 提供；In 頁 M2 標題不寫版號。資本支出、折舊：本模型沒有逐年資本支出／折舊列，維持占營收比例。PL、Comparable、情境權重不變。")); _r += 1
RD.cell(_r, 1, "v0.3（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md）：FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（含客戶預收），以 WACC 折現，終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）；"
    "ke＝rf＋β ×（ERP＋CRP），rf 1.98%（新台幣 10 年期公債）、β＝自算台灣半導體產業無槓桿 β 1.429（同業 13 家中位數 1.64，Blume 調整；Andy 2026-11-05 22:55）依市值 D/E 重新加槓桿、ERP 5%、台灣 CRP 0.78%，g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金 ÷ 股數，以 ke 推到 12 個月後並扣期間股利（每股 20 元，Assumed）。"
    "新增 DCF 頁（tools/fcff_dcf.py），Val 0.1 節改為 WACC 與 DCF 彙總，Sens 目標價參數改為 WACC、β、ERP、g、RONIC、資本支出、營運資金、權益投資、終值替代法與 DCF 權重（Sens 案例區塊起點由第 40 列移到第 44 列）；Wattonomics 錨定案例改用同一 FCFF 式；刪除 tp_r、tp_roe，tp_g 只留給 PL 延伸期收斂。"
    "同時改用個股 HTML 版面規格 v1.0（README 新增展示層、命題回覆；重點觀察 1、2 改為公式）。PL、Q、Units、Comparable、情境權重不變；上游改讀聯發科 v0.3、Broadcom v0.5、邁威爾 v0.3 成品（讀取的 In 值不變）。"
    "新舊對照（v0.2 → v0.3）：DCF 目標價 2,267.79 → 1,805.92，加權目標價 3,968.04 → 3,737.11，上檔空間 −47.7% → −50.7%，投資建議 放空 → 強力放空。"
    "DCF 差異拆解（建置時以 DCF 頁明細依序替換計算，元／股）：現金流口徑改 FCFF（仍 r 10%、g 4%、終值 FCFF ×（1＋g））+267.2；折現率改 WACC 10.2%（並以 ke 推到 12 個月後）−88.2；g 改 1.98% −432.2；終值改價值驅動式（RONIC＝WACC）−188.7；扣期間股利 −20.0。"
    "FCFF 每股合計（FY2027–32 未折現）A 1,372.3／B 766.8／C 288.4，舊股東現金流 1,239.5／708.4／289.4。"); _r += 2
RD.cell(_r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.3 起；上方各列原文保留給下游）").font = BOLD; _r += 1
RD.cell(_r, 1, "命題：創意的營收由 NRE 轉為 Google 自研 Arm CPU（Axion）的 turnkey 量產（晶圓與封裝轉售、毛利率低）。以 TPU 顆數 × CPU 對 TPU 配比推 CPU 顆數，再加其他 AI ASIC、車用與 NRE，依序回答以下三個問題。"); _r += 1
RD.cell(_r, 1, "命題 1：FY2027–28 能賺多少。在市場層 TPU 顆數與 CPU 對 TPU 配比口徑下，創意 FY2027–28 的 CPU 顆數、營收與 EPS 離法人估計多遠。"); _r += 1
RD.cell(_r, 1, "命題 2：差距靠什麼補。和法人路徑的差距要靠 CPU 配比、下一代 CPU 份額與單價，還是其他 ASIC 與車用補上，各有多大影響。"); _r += 1
RD.cell(_r, 1, "命題 3：每股值多少。用標準版 DCF 與同業倍數算出的目標價，和現價相比是高是低、差在哪裡。"); _r += 1
RD.cell(_r, 1, XF("重點 1：加權目標價", (f'IF({_B("upw")}>=0,"高於","低於")',), "現價，投資建議", (_rec,), "。加權目標價約 ", _T(_B("tpw")), " 元，比現價 ", _T("px"), " 元", _HL(_B("upw")), "。", *_CMP,
    "只看 Comparable（市場主流同業法、未調整）目標價 ", _T(_B("comptp")), " 元，比現價", _HL(_B("upc")), "；進加權的相對倍數調整後 ", _T("tp_comp_adj"), " 元也", (f'IF(tp_comp_adj<px,"低於","高於")',), "現價。"))
_r += 1
RD.cell(_r, 1, XF("重點 2：三情境差很大，差在 CPU 對 TPU 配比、下一代 CPU 份額與顆數情境係數（配比與份額都是假設）。FY2028 EPS 情境 A／B／C 約 ", _T(_E("A", 2028), "0.0"), "／", _T(_E("B", 2028), "0.0"), "／", _T(_E("C", 2028), "0.0"),
    " 元；CY2027 起配比 ", _T("att_A", "0.00"), "／", _T("att_B", "0.00"), "／", _T("att_C", "0.00"), "、CY2028 起下一代 CPU 份額 ", _T("gsh28_A", "0%"), "／", _T("gsh28_B", "0%"), "／", _T("gsh28_C", "0%"),
    "。DCF 價值（推到 12 個月後）", _T(_B("dcf12", "D")), "～", _T(_B("dcf12", "B")), " 元，三情境都", (f'IF({_B("dcf12", "B")}<px,"低於","不全低於")',), "現價。目標價對 DCF 權重敏感：權重 0.3 時加權目標價 ", _S(_TS(_DWK)), "、0.7 時 ", _S(_TS(_DWK, "F")), "。"))
_r += 1
RD.cell(_r, 1, XF("重點 3：以情境 A 為基準（Sens 頁），FY2027 EPS 最敏感的是 CPU 對 TPU 配比：配比 −0.2 時 ", _S(_SF("CPU 對 TPU 配比 −0.2")), "、+0.15 時 ", _S(_SF("CPU 對 TPU 配比 +0.15")),
    "；FY2028 EPS 最敏感的是下一代 CPU 份額（50% 時 ", _S(_SF("下一代 CPU 份額 50%", "J")), "）與營業費用率（+2pt 時 ", _S(_SF("營業費用率 +2pt", "J")), "），下一代 CPU 單價係數 1.75 時 ", _S(_SF("下一代 CPU 單價係數 1.75", "J")),
    "。下一個檢驗點是 10–12 月月營收與 4Q26 財報（2027-02）。"))   # 第三輪修正：分年度寫最敏感變數（原文把 FY2027 配比與 FY2028 份額並列為同一句）
_r += 1
RD.cell(_r, 1, XF("重點 4：v0.3 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價 ", _T(_B("dcftp")), " 元（舊法股東現金流、折現率 10%、成長率 4% 為 2,268 元；差異拆解見上方 v0.3 版本說明），投資建議因此由放空轉為「", (_rec,), "」。WACC ",
    _T("wacc", "0.0%"), "（股權成本 ", _T("ke", "0.0%"), "＝rf ", _T("rf", "0.00%"), " ＋ β ", _T("beta", "0.00"), " ×（ERP ", _T("erp", "0%"), " ＋ 台灣國家風險溢酬 ", _T("crp", "0.00%"),
    "）；β 是自算台灣半導體產業無槓桿 β（Blume 調整）依市值 D/E 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），永續成長率 ", _T("g_tv", "0.00%"), "（＝新台幣 10 年期公債殖利率）。營運資金比例近三年平均 ", _T("fc_wc", "0.0%"),
    "（客戶預收大於應收與存貨），營收成長時帶來現金流入。終值現值占情境 B 企業價值 ", (f'TEXT(Val!C{SDCF["tvsh"]},"0%")',), "，隱含終值 EV／EBITDA 約 ", (f'TEXT(Val!C{SDCF["mult"]},"0.0")',),
    " 倍，遠低於現價隱含倍數（WACC 高、永續成長率低、RONIC＝WACC）。以情境加權目標價為基準：WACC −1pt／＋1pt 時 ", _S(_TS(0)), "／", _S(_TS(0, "F")), "，β 低／高 ", _S(_TS(1)), "／", _S(_TS(1, "F")),
    "，營運資金 ", _T("fc_wc_lo", "0%"), "／", _T("fc_wc_hi", "0%"), " 時 ", _S(_TS(6)), "／", _S(_TS(6, "F")), "，終值改用 FCFF ×（1＋g） ", _S(_TS(8, "F")), "。",
    "美元口徑折現（敏感度案例，未進基準；rf 改美國 10 年期 ", _T("rf_us", "0.00%"), " 並保留台灣 CRP ", _T("crp", "0.00%"), "、g＝MIN(", _T("g_cap", "0%"), ", ", _T("rf_us", "0.00%"), ")，現金流與匯率不變）時加權目標價 ",
    _T(f"Sens!C{_USD}"), " 元（相對基準 ", _S(f"Sens!D{_USD}"), "）；基準採當地利率＋固定匯率（Andy 2026-11-05 23:16）。", (_TVF,)))
_r += 2
RD.cell(_r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上面三個命題）").font = BOLD; _r += 1
RD.cell(_r, 1, XF("FY2027–28 能賺多少？答：CY2027 創意 CPU 顆數三情境約 ", _T(_P("cu", "A", 2027), "0.00"), "／", _T(_P("cu", "B", 2027), "0.00"), "／", _T(_P("cu", "C", 2027), "0.00"), " 百萬顆，法人約 ", _T("cpu_u27", "0.0"),
    " 百萬顆（達到法人顆數需配比約 ", (f'TEXT(cpu_u27/{_P("u_tpu", "A", 2027)},"0.00")',), "）。FY2027 營收約 ", _T(_P("rev", "A", 2027), "0"), "／", _T(_P("rev", "B", 2027), "0"), "／", _T(_P("rev", "C", 2027), "0"),
    " 十億新台幣，EPS 約 ", _T(_E("A", 2027), "0"), "／", _T(_E("B", 2027), "0"), "／", _T(_E("C", 2027), "0"), " 元，法人區間 ", _T("va_eps27", "0"), "（Visible Alpha 共識）～", _T("ua_eps27", "0"), "（優分析）、外資 ", _T("fb_eps27", "0"),
    "；FY2028 EPS 約 ", _T(_E("A", 2028), "0"), "／", _T(_E("B", 2028), "0"), "／", _T(_E("C", 2028), "0"), " 元，外資 ", _T("fb_eps28", "0"), " 元，",
    (f'IF(MAX({_E("A", 2028)},{_E("B", 2028)},{_E("C", 2028)})<fb_eps28,"三情境都低於外資",IF(MIN({_E("A", 2028)},{_E("B", 2028)},{_E("C", 2028)})>fb_eps28,"三情境都高於外資","情境 A 高於外資、其餘低於外資"))',), "。"))
_r += 1
RD.cell(_r, 1, XF("差距靠什麼補？答：主要靠 CPU 配比與下一代 CPU 的份額、單價（皆為假設）。以情境 A 為基準（Sens 頁），配比 +0.15 時 FY2028 EPS ", _S(_SF("CPU 對 TPU 配比 +0.15", "J")), "、−0.2 時 ", _S(_SF("CPU 對 TPU 配比 −0.2", "J")),
    "；下一代 CPU 份額 50% ", _S(_SF("下一代 CPU 份額 50%", "J")), "、單價係數 1.75 ", _S(_SF("下一代 CPU 單價係數 1.75", "J")), "；其他 ASIC 份額 +4pt 只有 ", _S(_SF("其他 ASIC 份額 +4pt", "J")),
    "，車用走情境 C 路徑 ", _S(_SF("車用 情境 C 路徑", "J")), "。FY2027 CPU 占營收三情境約 ", (f'TEXT({_P("csh", "A", 2027)},"0%")',), "／", (f'TEXT({_P("csh", "B", 2027)},"0%")',), "／", (f'TEXT({_P("csh", "C", 2027)},"0%")',), "（本國投顧 ", _T("dom_cpu27", "0%"), "）。"))
_r += 1
RD.cell(_r, 1, XF("每股值多少？答：加權目標價約 ", _T(_B("tpw")), " 元（DCF ", _T(_B("dcftp")), "、Comparable 相對倍數調整後 ", _T("tp_comp_adj"), "，權重各半），比現價 ", _T("px"), " 元", _HL(_B("upw")),
    "，投資建議", (_rec,), "。只看 Comparable（市場主流同業法，不做相對倍數調整）的目標價 ", _T(_B("comptp")), " 元、上檔 ", _S(_B("upc")), "，市場共識目標價 ", _T(_B("cons")), " 元；進加權的是調整後的 ", _T("tp_comp_adj"),
    " 元（相對倍數調整係數 ", _T("rm_factor", "0.00"), "）。標準版 DCF 三情境價值（推到 12 個月後）順利、平平、不如預期約 ", _T(_B("dcf12", "B")), "、", _T(_B("dcf12", "C")), "、", _T(_B("dcf12", "D")),
    " 元，", (f'IF({_B("dcf12", "B")}<px,"三情境都低於現價","部分情境高於現價")',), "。以現在的未來 12 個月 EPS 計，現價約為本模型（情境 B）的 ", _T("px/" + _EN, "0.0"), " 倍、共識的 ", _T("px/cons_feps", "0.0"),
    " 倍，同業前瞻 P/E 中位數 ", _T(_B("pmed"), "0.0"), " 倍；現價隱含的成長路徑遠高於本模型。"))
_r += 2
RD.cell(_r, 1, "展示層輔助：Comparable 目標價（相對倍數調整後）的上檔空間（HTML 估值表用；加權目標價使用的 Comparable 即此值；投資建議橫幅中間格放只看 Comparable〔市場主流同業法〕，見 Val 頁）")
RD.cell(_r, 2, "=tp_comp_adj/px-1").number_format = "0.0%"
RD["A1"] = (str(RD["A1"].value).replace("v0.1.2", "v0.3.2", 1).replace("v0.2（", "v0.3.1（", 1) + "；v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），"
            "Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；README 新增展示層與命題回覆（HTML 新版面 v1.0）"
            "；v0.3.1（2026-11-05）換用共用模組 tools/fcff_dcf.py v2：淨現金由資產負債表日 2026-06-30 滾到評價日 2026-12-31（stub 期）、β 敏感度改 β_u ± 0.3、新增 Sens「美元口徑折現」"
            "；v0.3.2（2026-11-06）第三輪修正：stub 期改 FY2026 錨點 FCFF、現價與同業報價統一 2026-11-04、展示文字與 HTML")
# ---------------- 第三輪修正（2026-11-06）：展示文字統一（情境名稱、來源字樣、舊重點觀察、級距列名、stub 口徑說明）；只改文字，不改數值 ----------------
import re as _re3
def _r3_fix(wb, ver, stub_fy, extra=()):
    """ver：本版版號；stub_fy：stub FCFF 所用會計年度的說明；extra：公司自訂 (regex, 取代) 清單（先套用）"""
    subs = list(extra) + [
        (r"(情境 ?A[^（）\n\"]{0,8})（樂觀）", r"\1（順利）"), (r"(情境 ?B[^（）\n\"]{0,8})（基準）", r"\1（平平）"),
        (r"(情境 ?C[^（）\n\"]{0,8})（(?:保守|下檔|悲觀)）", r"\1（不如預期）"),
        (r"／B（基準）", "／B（平平）"), (r"／C（(?:保守|下檔|悲觀)）", "／C（不如預期）"),
        (r"在?(?:本|建置)環境(?:中)?(?:無法開啟|找不到|取不到)(?:（未找到）)?", "未取得"),
        (r"無法開啟：未找到", "未取得"), (r"px（2026-10-23 收盤）", "px（2026-11-05 收盤）"), (r"無法開啟", "未取得"), (r"取不到", "未取得"), (r"，已抓取", ""), (r"已逐頁抓取", "已逐頁讀取"), (r"已抓取", "已讀取"), (r"抓取", "取得"),
        (r"第一年 FCFF × stub_frac", f"含 stub 期會計年度（{stub_fy}）FCFF × stub_frac"),
        (r"重點觀察 1 的第一句已改為公式；重點觀察 2、3 與其他說明中的目標價與上檔空間數字為調整前撰寫，以 Val 頁為準。",
         f"重點觀察 1 的目標價等數字為公式；調整前撰寫的舊說明已於 {ver} 刪除（第三輪修正）。"),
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
                    w = _re3.sub(a, b, w)
                if w.startswith(("重點觀察 1：", '="重點觀察 1：')) and '&"以下為 2026-10-29 相對倍數調整前撰寫的說明' in w:
                    w = w[:w.index('&"以下為 2026-10-29 相對倍數調整前撰寫的說明')]
                if ws.title == "In" and not w.startswith("=") and "自算產業 β：" in w and "docs/plan/自算產業β_20261105.md" not in w:
                    w = w + "（同業表與方法：docs/plan/自算產業β_20261105.md）"
                if w.startswith("上檔空間級距") and ws.title == "Val" and c.column == 1 and "供分組" not in w:
                    w = "上檔空間級距（六級，供分組）"
                    e = ws.cell(c.row, 5)
                    if isinstance(e.value, str) and "投資建議" not in e.value:
                        e.value = e.value + "；投資建議另依五級固定規則（下一列「投資建議」）"
                if w != v:
                    c.value = w; n += 1
    return n
def _r3_static(wb, prefix, text):
    """README「本版要點」前一版列：公式改為靜態文字（避免顯示本版數字）"""
    ws = wb["README"]
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.startswith('="' + prefix):
            ws.cell(r, 1).value = text; return 1
    raise KeyError(prefix)
def _r3_gcap(wb):
    """第三輪清單 16：g 受 rf 上限（g＝rf）時，Sens「g ±1pt」列名改「g −1pt／上限 rf」（高案例被上限夾住＝基準）"""
    ws = wb["Sens"]; n = 0
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.startswith("永續成長率 g ±1pt"):
            ws.cell(r, 1).value = v.replace("永續成長率 g ±1pt", "永續成長率 g −1pt／上限 rf（g 已等於 rf，＋1pt 被上限夾住）"); n += 1
    return n
# 第三輪清單 15：情境驅動對照的收斂法列名改中性
_wsI = wb["In"]; _s0 = next(r for r in range(1, _wsI.max_row + 1) if str(_wsI.cell(r, 1).value or "").startswith("情境驅動對照"))
for _rr in range(_s0 + 2, _wsI.max_row + 1):
    if not _wsI.cell(_rr, 1).value: break
    _lb = str(_wsI.cell(_rr, 2).value or "")
    if _lb.startswith("FY2032 ") and _lb.endswith("）"): _wsI.cell(_rr, 2).value = _lb[:_lb.rindex("（")]
_r3_static(wb, "v0.3.1（2026-11-05）", "v0.3.1（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正；Andy 2026-11-05 23:16 定案）。(1) 資產負債表：沿用 2026-06-30（3Q26 財報 2026-10-29 已通過，但明細在建置環境取不到，待補），淨現金 10.10。(2) Stub 期：評價日 2026-12-31，淨現金滾到評價日＝上述＋stub 期 FCFF（各情境 FY2027 FCFF × stub_frac 0.504 年；情境 B 7.62）− 已宣告股利 0.00（2026 年股利已於 6 月 30 日發放）＝17.72（十億新台幣）。DCF 目標價 1,805.92 → 1,869.89、加權目標價 3,737.11 → 3,769.09（上檔 -50.3%，強力放空）。(3) β 敏感度：低／高改為 β_u ∓ 0.3 各自重新加槓桿（In 頁 beta_du）。(4) 新增 Sens「美元口徑折現」：rf＝美國 10 年期 5.00%＋CRP、g＝MIN(3%, 5.00%)，其他不變；加權目標價 3,587 元（-4.8%）。(5) ke 說明格改由模組參數 beta_note 提供；In 頁 M2 標題不寫版號。資本支出、折舊：本模型沒有逐年資本支出／折舊列，維持占營收比例。PL、Comparable、情境權重不變。")
_r3_gcap(wb)   # rf 1.98% < g 上限 3%：g＝rf
_r3_fix(wb, "v0.3.2", "FY2026＝日曆年 2026，錨點", extra=[('"（2026-10-22）"', '"（2026-11-20）"'), ('與股價同日（2026-10-23）', 'rf 沿用 2026-10-23')])
# ---------------- v0.3.3（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（本資料夾 px1105_post.py；只改文字） ----------------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1105_post  # noqa: E402
print(px1105_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), "v0.3.3", "v0.3.2", "v0.3.2（2026-11-06）"))
# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 guc/coord_alt.json）；新版本起版面 v1.3、C0 實績（guc/v034_post.py）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
if COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL):
    COORD.stamp(wb, "v0.3.3", "v0.3.4", "2026-11-15")
if os.environ.get("GUC_SENS") != "1":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v034_post as VPOST  # noqa: E402
    print(VPOST.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL))
    import v035_post as VPOST5  # noqa: E402  v0.3.5：資產負債表日 9-30、3Q26 出處改公開資訊觀測站（版號與本版要點）
    print(VPOST5.apply(wb))
    import v036_post as VPOST6  # noqa: E402  v0.3.6：現價與同業報價改 2026-11-13 收盤（版號與本版要點）
    print(VPOST6.apply(wb))
    import v037_post as VPOST7  # noqa: E402  v0.3.7：現價與同業報價改 2026-11-20 收盤（版號與本版要點）
    print(VPOST7.apply(wb))
# v0.4（2026-12-24）：CPU 顆數、量產毛利率、下一代單價與 4Q26 改用公司揭露與多家估計（見 README.md v0.4）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev="v0.3.7", ver="v0.4", built="2026-12-24", note="(1) CY2027 起 CPU 對 TPU 配比 A／B／C 0.6／0.5／0.4 → 0.80／0.65／0.50（券商估 400 萬顆以上，B 取約 360 萬顆）；(2) 量產毛利率 13% → 15%（判斷值；季度揭露反推 18.8%，10 月自結倒推約 10%）；(3) 下一代 CPU 單價係數 1.2／1.1／1.0 → 1.5／1.35／1.1；(4) 其他 ASIC 份額 2027 年 6%／4%／2% → 10%／8%／5%（納入 Microsoft Cobalt）；(5) 4Q26 營收季增 35% → 36.7%（10、11 月月營收）", short="CPU 顆數、量產毛利率與下一代單價改用公司揭露反推與多家估計"))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 改值後同步說明文字
import sys as _s, os as _o0; _s.path.insert(0, _o0.path.join(_o0.path.dirname(_o0.path.dirname(_o0.path.abspath(__file__))), "tools")); import ntm_weights as _nw; _nw.add(wb)   # 同業法年度權重隨股價日自動算（2026-12-31）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "guc")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("GUC_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE, "UN_NOTE": UN_NOTE, "T": T, "T10": T10,
               "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0},
              open(os.environ["GUC_ROWMAP"], "w"), ensure_ascii=False, indent=1)
