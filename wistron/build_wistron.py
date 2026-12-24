# 緯創資通（3231）收支與估值模型 v0.1.1（AI 半導體 Project：伺服器組裝次產業，樣板＝quanta/）
# 用法：python3 wistron/build_wistron.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；整櫃價格與市場以美元輸入、以匯率 fx 換算；EPS：新台幣。
# 口徑：營收、毛利、營業利益為合併報表（含子公司緯穎 6669）；EPS 用歸屬母公司淨利＝緯創本體淨利＋持股比例 × 緯穎淨利。
# 拆成兩塊：緯穎（合併子公司，持股約 37.68%）與緯創本體（合併 − 緯穎）。本體再分 AI 系統（L10／L11）、GPU 基板與運算板、一般伺服器與交換器、非伺服器。
import sys, os, glob, re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
import cycle_position as CP
import valuation_rule as VR
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組（tools/fcff_dcf.py）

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
QU_F = only("quanta/dist/*.xlsx"); FX_F = only("foxconn/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
ITC = None
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    if r[0].value == "AI IT 資本支出（加速器 × 每顆 IT capex）":
        ITC = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert ITC and all(v is not None for v in ITC[0]), ITC
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith("u_") or str(k).startswith("g29_") or str(k).startswith("um")):
        TS[k] = (r[4].value, r[0].row)
GPLAT = ("bw", "rb", "ru", "hp", "amd")      # GPU 基板適用：NVIDIA 各世代＋AMD Instinct（ASIC 不計）
assert all(f"u_{p}_{y}" in TS for p in GPLAT for y in (26, 27, 28)) and all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()
GU = {y: sum(TS[f"u_{p}_{y}"][0] for p in GPLAT) for y in (26, 27, 28)}
GU[29] = sum(TS[f"u_{p}_28"][0] * (1 + TS[f"g29_{p}"][0]) for p in GPLAT)
GU_SRC = f"{rel(TSMC_F)}｜In!E{TS['u_bw_26'][1]}:E{TS['g29_amd'][1]}（NVIDIA Blackwell、Rubin、Rubin Ultra、Hopper 與 AMD Instinct 加總；2029＝2028 ×（1＋各類 2029 成長））"
BR = {}
for r in openpyxl.load_workbook(BR_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("racks", "capit", "rack"):
        BR[k] = (r[4].value, r[7].value, f"{rel(BR_F)}｜In!E{r[0].row}（GB300）、H{r[0].row}（VR200）")
assert len(BR) == 3, BR.keys()
# 廣達模型（組裝線權威，規則第 13 條）：ODM 每櫃價格、Rubin 占比、匯率、每 GW 價值變動、客供比例；份額只作合計檢查
QWB = openpyxl.load_workbook(QU_F, data_only=True)
QU = {}
for r in QWB["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("odm_gb", "odm_vr", "vr26", "fx", "vpg_28", "vpg_29", "cs_27", "cs_28", "cs_29", "keep"):
        QU[k] = (r[3].value, r[4].value, r[5].value, f"{rel(QU_F)}｜In!D{r[0].row}:F{r[0].row}")
assert len(QU) == 10, QU.keys()
# CF23 乙（Andy 2026-11-05 15:24）：緯穎部分改以緯穎模型為單一來源——份額路徑讀 Siliconomics（相對值 × ASIC 傾斜，與緯穎模型同讀），
# 客供比例與保留毛利讀緯穎模型成品（唯讀；CI 建置順序 wiwynn 在 wistron 之前）
WY_F = only("wiwynn/dist/*.xlsx")
WY = {}
for r in openpyxl.load_workbook(WY_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("cs_27", "cs_28", "cs_29", "keep", "px", "q_sh"):   # v0.4：另讀 px、q_sh（非控制權益市值用）
        WY[k] = (r[3].value, r[4].value, r[5].value, f"{rel(WY_F)}｜In!D{r[0].row}:F{r[0].row}")
assert len(WY) == 6, WY.keys()
# v0.5（2026-12-24）：緯穎少數股權按緯穎模型自己的現金流價值扣（與合併企業價值含 100% 緯穎同一口徑）；讀緯穎模型 Val 頁「DCF 情境每股價值（評價日）」A／B／C
_wv = openpyxl.load_workbook(WY_F, data_only=True)["Val"]
_wr = next(r_ for r_ in range(1, 60) if str(_wv.cell(r_, 1).value or "").startswith("DCF 情境每股價值（評價日）"))
WYD = {s_: (float(_wv.cell(_wr, c_).value), f"{rel(WY_F)}｜Val!{'ABCD'[c_ - 1]}{_wr}") for s_, c_ in zip("ABC", (2, 3, 4))}
WTILT = dict(zip((2026, 2027, 2028, 2029), SIL.NAMES["SIF_AsmWyTilt"]))
def units_row(wbk, label, f):
    for r in wbk["Units"].iter_rows(min_row=4):
        if r[0].value == label:
            return ([r[2 + j].value for j in range(4)], f"{rel(f)}｜Units!C{r[0].row}:F{r[0].row}")
    raise KeyError(label)
QSH = units_row(QWB, "廣達有效份額", QU_F)
FSH = units_row(openpyxl.load_workbook(FX_F, data_only=True), "鴻海有效份額（金額口徑）", FX_F)

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B），整櫃價格與市場為美元；顆數：百萬顆；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間，不當點估計（放情境或 Sens）。SemiAnalysis 未使用。公司原文＝緯創、緯穎法說（經鉅亨、優分析、富果摘要）與月營收公告；公司展望為 Interested-party；券商與資料商為 Interested-party。組裝市場與 ODM 每櫃價格讀廣達模型（唯讀），口徑一致"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
CNY2Q = "https://news.cnyes.com/news/id/6559382"
UAN2Q = "https://uanalyze.com.tw/articles/5392152784"
UAN25 = "https://uanalyze.com.tw/articles/6054848921"
SA_FIN = "https://stockanalysis.com/quote/tpe/3231/financials/"
KGI05 = "https://www.kgi.com.hk/zh-cn/-/media/files/kgishk/research-reports/tw-reports/wistron_3231-tt_08052026e.pdf"
KGIW = "https://www.kgi.com.hk/zh-hk/-/media/files/kgishk/research-reports/tw-reports/wiwynn-6669-tt20260728en.pdf"
FUGW = "https://blog.fugle.tw/post/earnings-call-6669-2026-02-26-2"
UANW2Q = "https://uanalyze.com.tw/articles/3734153022"
TN07 = "https://finance.technews.tw/2026/08/07/wistron-3231-202607-financial-report/"
TN08 = "https://finance.technews.tw/2026/09/09/wistron-3231-202608-financial-report/"
TN09 = "https://finance.technews.tw/2026/10/08/wistron-3231-202609-financial-report/"
UAN09 = "https://uanalyze.com.tw/articles/5406456758"
TNW09 = "https://finance.technews.tw/2026/10/08/wiwynn-6669-202609-financial-report/"
SD_GDR = "https://statementdog.com/news/17618"
UDN0910 = "https://money.udn.com/money/amp/story/5607/9745501"
SA_Q = "https://stockanalysis.com/quote/tpe/3231/"
SA_F = "https://stockanalysis.com/quote/tpe/3231/forecast/"
SA_R = "https://stockanalysis.com/quote/tpe/3231/financials/ratios/"
MOPS_IS = "公開資訊觀測站 t164sb04 合併綜合損益表 115Q3（2026-11-15 讀取）"
MOPS_BS = "公開資訊觀測站 t164sb03 合併資產負債表 115/09/30（2026-11-15 讀取）"
MOPS_URL = "https://mops.twse.com.tw/mops/#/web/t164sb03"
SD = "https://statementdog.com/analysis/3231"
GI = "https://goodinfo.tw/tw/StockBzPerformance.asp?STOCK_ID=3231&RPT_CAT=M_YEAR"
WR0810 = "https://wantrich.chinatimes.com/news/20260810900002-420101"
CTEE0805 = "https://www.ctee.com.tw/news/20260805700302-430203"
CM2024 = "https://www.cmoney.tw/notes/note-detail.aspx?nid=851483"

sec("A. AI 部署規模與加速器顆數（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；除以每 GW IT 資本支出得到部署 GW（與廣達、鴻海模型同口徑）" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics v20.1 IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合用；廣達模型）", "%", QU["vr26"][0], QU["vr26"][1], QU["vr26"][2], "Derived", QU["vr26"][3], "廣達模型輸入（TrendForce 2026 組合 Rubin 22%）；緯創：Vera Rubin 已開始出貨（2026-09，優分析）")
inp("racks_gb", "每 GW 機架數（GB300）", "架", None, BR["racks"][0], None, "Derived", BR["racks"][2], "Tokenomics IF_RacksPerGW（經橋接表）")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", f"{rel(TSMC_F)}｜In!E{TS[f'um28_{s}'][1]}", SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", f"{rel(TSMC_F)}｜In!E{TS[f'um29_{s}'][1]}", SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
for y in (26, 27, 28, 29):
    inp(f"gu_{y}", f"GPU 顆數 20{y}（NVIDIA＋AMD，情境 A（原始顆數））", "百萬顆", None, round(GU[y], 6), None, "Derived", GU_SRC if y == 26 else "同上",
        "GPU 基板（HGX）與運算板（Bianca／Strata）只對應 GPU；Google TPU、Trainium 等 ASIC 不計" if y == 26 else "同上")
inp("fx", "匯率（新台幣 ÷ 美元；廣達模型）", "NT$/US$", QU["fx"][0], QU["fx"][1], QU["fx"][2], "Derived", QU["fx"][3], "與廣達、鴻海、台達電模型相同")

sec("B. 組裝價格與客供（讀廣達模型，唯讀）、緯創本體與緯穎的份額")
inp("odm_gb", "ODM 每櫃價格 GB300（廣達模型）", "US$M/架", QU["odm_gb"][0], QU["odm_gb"][1], QU["odm_gb"][2], "Derived", QU["odm_gb"][3], "廣達模型標記 Interested-party（工商時報、FTNN 引述法人）；本模型不另訂")
inp("odm_vr", "ODM 每櫃價格 VR200（廣達模型）", "US$M/架", QU["odm_vr"][0], QU["odm_vr"][1], QU["odm_vr"][2], "Derived", QU["odm_vr"][3], "同上")
inp("vpg_28", "每 GW ODM 整櫃價值 2028 ÷ 2027（Rubin Ultra；廣達模型）", "x", QU["vpg_28"][0], QU["vpg_28"][1], QU["vpg_28"][2], "Assumed", QU["vpg_28"][3], "廣達模型的 Assumed：Rubin Ultra 每櫃價格與每 GW 架數未找到")
inp("vpg_29", "每 GW ODM 整櫃價值 2029 ÷ 2027（廣達模型）", "x", QU["vpg_29"][0], QU["vpg_29"][1], QU["vpg_29"][2], "Assumed", QU["vpg_29"][3], "同上")
for y in (27, 28, 29):
    k = f"cs_{y}"
    inp(k, f"客供比例 20{y}（緯創本體 AI 系統；廣達模型）", "%", QU[k][0], QU[k][1], QU[k][2], "Assumed", QU[k][3],
        "緯創：與新客戶議定較好的價格條件，GB／Blackwell 新計價下營益率維持合理（2Q26 法說，鉅亨）；客供比例的量化：未找到" if y == 27 else "同上")
inp("keep", "客供部分保留的毛利比例（相對買賣模式；廣達模型）", "x", QU["keep"][0], QU["keep"][1], QU["keep"][2], "Assumed", QU["keep"][3], "同廣達模型")
inp("rel_27", "緯創本體 AI 系統有效份額 2027 ÷ 2026（相對值）", "x", *SIL.vals("asm_wirel_27"), "Assumed", CNY2Q + "：2H26 起新企業與 CSP 客戶，含 L10 與 L11 整櫃（公司）", UDN0910 + "：美系券商 8 月調查 鴻海約 2,600 櫃、廣達 2,500–2,550、緯創 2,300–2,400（Interested-party，單一來源）")
inp("rel_28", "緯創本體份額 2028 ÷ 2026", "x", *SIL.vals("asm_wirel_28"), "Assumed", "同上；鴻海、廣達同時擴產（廣達模型 0.95、鴻海模型 1.0）", "—")
inp("rel_29", "緯創本體份額 2029 ÷ 2026", "x", *SIL.vals("asm_wirel_29"), "Assumed", "同上", "—")
_v = SIL.vals("asm_wyrel_27"); _t = WTILT[2027]
inp("wrel_27", "緯穎 AI 有效份額 2027 ÷ 2026（＝份額相對值 × ASIC 傾斜係數；與緯穎模型同口徑）", "x", round(_v[0] * _t, 6), round(_v[1] * _t, 6), round(_v[2] * _t, 6), "Derived",
    f"Siliconomics {SIL.VERSION} asm_wyrel_27 {_v[1]}（低 {_v[0]}／高 {_v[2]}）× SIF_AsmWyTilt {_t:.4f}（CF23 乙，Andy 2026-11-05）", "原為本模型自訂 1.0／1.0／0.95（Assumed，未含 ASIC 傾斜）；緯穎 AI 約九成為 ASIC 專案，份額隨客戶 ASIC 顆數上升")
_v = SIL.vals("asm_wyrel_28"); _t = WTILT[2028]
inp("wrel_28", "緯穎 AI 有效份額 2028 ÷ 2026（＝份額相對值 × ASIC 傾斜係數；與緯穎模型同口徑）", "x", round(_v[0] * _t, 6), round(_v[1] * _t, 6), round(_v[2] * _t, 6), "Derived",
    f"Siliconomics {SIL.VERSION} asm_wyrel_28 {_v[1]}（低 {_v[0]}／高 {_v[2]}）× SIF_AsmWyTilt {_t:.4f}（CF23 乙，Andy 2026-11-05）", "同上")
_v = SIL.vals("asm_wyrel_29"); _t = WTILT[2029]
inp("wrel_29", "緯穎 AI 有效份額 2029 ÷ 2026（＝份額相對值 × ASIC 傾斜係數；與緯穎模型同口徑）", "x", round(_v[0] * _t, 6), round(_v[1] * _t, 6), round(_v[2] * _t, 6), "Derived",
    f"Siliconomics {SIL.VERSION} asm_wyrel_29 {_v[1]}（低 {_v[0]}／高 {_v[2]}）× SIF_AsmWyTilt {_t:.4f}（CF23 乙，Andy 2026-11-05）", "同上")
inp("wcs_27", "緯穎客供比例 2027（AI 毛額價值中改為客戶供料、不計營收；緯穎模型）", "%", WY["cs_27"][0], WY["cs_27"][1], WY["cs_27"][2], "Assumed", WY["cs_27"][3], "CF23 乙：與緯穎模型同值（Assumed）")
inp("wcs_28", "緯穎客供比例 2028（AI 毛額價值中改為客戶供料、不計營收；緯穎模型）", "%", WY["cs_28"][0], WY["cs_28"][1], WY["cs_28"][2], "Assumed", WY["cs_28"][3], "同上")
inp("wcs_29", "緯穎客供比例 2029（AI 毛額價值中改為客戶供料、不計營收；緯穎模型）", "%", WY["cs_29"][0], WY["cs_29"][1], WY["cs_29"][2], "Assumed", WY["cs_29"][3], "同上")
inp("wkeep", "緯穎客供部分保留的毛利比例（緯穎模型）", "x", WY["keep"][0], WY["keep"][1], WY["keep"][2], "Assumed", WY["keep"][3], "CF23 乙：客供不計營收，但大部分毛利保留；緯穎營業利益以保留後的毛額價值計")

sec("C. GPU 基板與運算板（緯創本體：GPU 顆數 × 每顆基板金額 × 份額；FY2026 以券商「AI 伺服器零組件超過千億」校準）")
inp("brd_26", "FY2026 GPU 基板與運算板營收（AI 伺服器零組件）", "NT$B", 100, 110, 140, "Interested-party", KGI05 + "：2026 AI 伺服器零組件營收超過 NT$1,000 億，由運算板（Bianca／Strata）帶動（凱基 2026-05-08）", "公司：零組件（L10）出貨量逐季增加（2Q26 法說，鉅亨）；金額公司未揭露：未找到")
inp("bsh_26", "緯創占 NVIDIA＋AMD GPU 基板的份額 2026（只用於換算每顆金額）", "%", 0.35, 0.50, 0.70, "Assumed", "緯創為 NVIDIA HGX 基板與運算板主要供應商（多家媒體）；份額量化：未找到", "FY2026 營收由 brd_26 固定，份額只影響每顆金額的顯示")
for y, v, lo, hi in ((27, 1.15, 1.0, 1.4), (28, 1.2, 1.0, 1.5), (29, 1.2, 1.0, 1.5)):
    inp(f"bv_{y}", f"每顆 GPU 基板金額 20{y} ÷ 2026（Rubin 世代）", "x", lo, v, hi, "Assumed", "Rubin 每顆功耗、HBM 與 I/O 增加，基板層數與面積上升（Assumed）" if y == 27 else "同上",
        "每顆基板金額：未找到" if y == 27 else "—")
for y, v, lo, hi in ((27, 1.0, 0.8, 1.1), (28, 0.95, 0.7, 1.1), (29, 0.9, 0.65, 1.1)):
    inp(f"brel_{y}", f"GPU 基板份額 20{y} ÷ 2026", "x", lo, v, hi, "Assumed", KGI05 + "：AMD 需求帶動零組件營收；NVIDIA LPU 基板專案（凱基）" if y == 27 else "同上",
        "第二供應商（鴻海、廣達）分食：未找到量化" if y == 27 else "—")

sec("D. 營收結構錨點與非 AI 成長")
inp("nsv_26", "2026 年非伺服器（筆電、桌機、顯示器等）÷ 合併營收", "%", 0.13, 0.15, 0.18, "Interested-party", KGI05 + "：2026F 伺服器占營收 85%（凱基）", CNY2Q + "：2H26 PC 出貨約減 15%（1H 提前拉貨），營收降幅較小（公司）")
inp("gen_26", "FY2026 緯創本體一般伺服器與交換器營收", "NT$B", 80, 150, 250, "Assumed", KGI05 + "：交換器 2026 營收成長十倍以上至 NT$160–180 億；一般伺服器需求優於預期（凱基）", "本體一般伺服器金額：未找到；本體 AI 系統＝本體營收 − 基板 − 一般伺服器 − 非伺服器（殘差）")
inp("wai_26", "2026 年緯穎 AI 伺服器 ÷ 緯穎營收", "%", *SIL.vals("asm_wyai_26"), "Interested-party", "siliconomics｜SIF_asm_wyai_26（CF09：與緯穎模型同一值，以緯穎模型的公司說明與凱基 46% 為準）", FUGW + "：2025 AI 約 50%、2026 略高於 50%（緯穎 4Q25 法說；v0.6 前本模型取 55%）")
inp("g_gen27", "本體一般伺服器與交換器年增 2027", "%", 0.0, 0.20, 0.40, "Assumed", CNY2Q + "：交換器 2027 年新客戶、持續成長（公司）", "—")
inp("g_gen28", "本體一般伺服器與交換器年增 2028", "%", -0.05, 0.10, 0.25, "Assumed", "同上", "—")
inp("g_gen29", "本體一般伺服器與交換器年增 2029", "%", -0.05, 0.08, 0.20, "Assumed", "同上", "—")
inp("g_pc27", "非伺服器（筆電等）年增 2027", "%", -0.15, -0.03, 0.05, "Assumed", CNY2Q + "：記憶體漲價主要影響 PC 與手機（公司）", "—")
inp("g_pc28", "非伺服器年增 2028", "%", -0.10, 0.0, 0.05, "Assumed", "同上", "—")
inp("g_pc29", "非伺服器年增 2029", "%", -0.10, 0.0, 0.05, "Assumed", "同上", "—")
inp("g_wn27", "緯穎非 AI（一般伺服器）年增 2027", "%", 0.0, 0.10, 0.25, "Assumed", FUGW + "：2026 一般伺服器出貨 +20–30%（緯穎）", "—")
inp("g_wn28", "緯穎非 AI 年增 2028", "%", -0.05, 0.06, 0.20, "Assumed", "同上", "—")
inp("g_wn29", "緯穎非 AI 年增 2029", "%", -0.05, 0.05, 0.15, "Assumed", "同上", "—")

sec("E. 毛利率與緯穎利潤率")
inp("d_ai", "本體 AI 系統毛利率（毛額基礎）減非伺服器毛利率", "pt", -0.02, -0.01, 0.0, "Assumed", "本體毛利率 2Q26 約 3.9%（合併 − 緯穎推得）；整櫃含轉手 GPU，毛利率低", "部門別毛利率未揭露：未找到")
inp("d_brd", "GPU 基板毛利率減非伺服器毛利率", "pt", 0.01, 0.03, 0.05, "Assumed", "基板多為客供 GPU（不含 GPU 金額），加工價值占比較高（Assumed）", "未找到")
inp("d_gen", "一般伺服器與交換器毛利率減非伺服器毛利率", "pt", 0.0, 0.015, 0.03, "Assumed", "交換器與一般伺服器不含轉手 GPU（Assumed）", "未找到")
inp("vrd", "VR 世代起本體 AI 系統毛利率變動（FY2027 起）", "pt", -0.005, -0.002, 0.0, "Assumed", "與鴻海模型同值；廣達模型 −0.3 個百分點", "公司：營益率可望逐季、逐年改善（2Q26 法說）——為 Interested-party，本版不採上修")
inp("wgm", "緯穎毛利率（FY2027 起）", "%", 0.075, 0.085, 0.095, "Interested-party", FUGW + "：FY2025 8.3%；" + UANW2Q + "：1H26 8.41%、2Q26 9.26%（緯穎）", "只影響合併毛利率顯示；EPS 用營益率 wopm")
inp("wopm", "緯穎營業利益率（FY2027 起）", "%", 0.06, 0.07, 0.075, "Derived", "FY2025 6.7%、1H26 6.79%、2Q26 7.27%（緯穎）", KGIW + "：凱基隱含 2027F 淨利率 4.4%（＝營益率約 5.7%）")
inp("wnio", "緯穎淨利 ÷ 營業利益", "%", 0.74, 0.78, 0.82, "Derived", "FY2025 51.118 ÷ 63.918＝0.80；1H26 29.084 ÷ 37.66＝0.77（緯穎）", "—")

sec("F. FY2026 錨點（1–3Q26 財報實績〔公開資訊觀測站〕＋4Q26 假設）")
inp("q3_rev", "3Q26 合併營收（財報單季）", "NT$B", None, 1149.090429, None, "Verified", MOPS_IS + "：營業收入合計 1,149,090,429 千元（1–9 月 2,890,836,071 千元）", TN07 + "、" + TN08 + "、" + TN09 + "：7–9 月月營收 3,082.19＋4,600.65＋3,808.06 億＝1,149.09（同值）")
inp("q4g", "4Q26 合併營收季增", "%", 0.19, 0.258, 0.33, "Derived", SA_F + "：共識 FY2026 營收 4.1 兆（4.0–4.2 兆，7 家）隱含 4Q 約 +5%", UAN09 + "：AI 伺服器逐季成長、4Q 為今年高峰；筆電季減（公司）")
inp("q3_wrev", "3Q26 緯穎營收（緯穎財報單季）", "NT$B", None, 434.61769, None, "Verified", MOPS_IS + "（6669 緯穎）：營業收入 434,617,690 千元（1–9 月 989,278,016 千元）", TNW09 + "：前 9 月 9,892.78 億（緯穎月營收，同值）")
inp("q4gw", "4Q26 緯穎營收季增", "%", 0.08, 0.162, 0.22, "Derived", "9 月 1,726 億高於 3Q 月均約 1,449 億（緯穎月營收）", "—")
inp("q_wgm", "4Q26 緯穎毛利率", "%", 0.080, 0.088, 0.095, "Interested-party", "1H26 8.41%、2Q26 9.26%、3Q26 實績 8.87%（緯穎，MOPS）", "—")
inp("q_wopm", "4Q26 緯穎營業利益率", "%", 0.060, 0.068, 0.075, "Interested-party", "1H26 6.79%、2Q26 7.27%、3Q26 實績 7.47%（緯穎，MOPS）", "新平台放量初期利潤率較低（Assumed）；v0.4.7 未改")
inp("q_wnio", "4Q26 緯穎淨利 ÷ 營業利益", "%", 0.74, 0.77, 0.80, "Derived", "1H26 0.77、3Q26 實績 0.72（緯穎，MOPS）", "—")
inp("q_sgm", "4Q26 緯創本體毛利率", "%", 0.036, 0.039, 0.042, "Derived", "2Q26 約 3.89%、1H26 約 3.91%、3Q26 實績 4.09%（合併 − 緯穎，MOPS 推得）", "公司：營益率可望逐季改善（2Q26 法說）")
inp("q_sopx", "4Q26 緯創本體營業費用 ÷ 本體營收", "%", 0.016, 0.0175, 0.019, "Derived", "2Q26 約 1.74%、3Q26 實績 1.82%（本體毛利 − 本體營業利益，MOPS 推得）", "凱基：1Q26 本體營益率約 2%")
inp("q_snio", "4Q26 緯創本體淨利 ÷ 本體營業利益（含業外、稅、其他少數股權）", "%", 0.45, 0.56, 0.65, "Derived", "1H26 約 0.54（1Q26 匯損 13 億，凱基）、FY2025 約 0.56、3Q26 實績約 0.59（Q 頁推得）", "業外與稅前利益：未找到（公開摘要未列）")
inp("stake", "緯創持有緯穎比例（2026 起）", "%", 0.35, 0.3768, 0.43, "Interested-party", KGIW + "：緯創持有緯穎 37.68%（凱基 2026-07-28）", CM2024 + "：2024 年為 42.66%（CMoney）；2026 年緯穎現金增資最多 1,800 萬股（富果）")
inp("stake25", "緯創持有緯穎比例（FY2025 拆分用）", "%", 0.3768, 0.40, 0.4266, "Assumed", "介於 2024 年 42.66% 與 2026 年 37.68% 之間", "只影響 FY2025 本體淨利的拆分")
inp("q_sh3", "3Q26 加權股數（GDR 9-10 發行 2.5 億股）", "十億股", None, "=3.18+0.25*21/92", None, "Derived", SD_GDR + "：GDR 2.5 億股、每股約 NT$186.24、募資約 NT$460 億、稀釋 7.29%、9 月 10 日發行", SA_Q + "：發行前流通股數 3.18B（stockanalysis）")
inp("q_sh4", "4Q26 起股數（9-30 股本 ÷ 面額 10 元）", "十億股", None, "=34.298423/10", None, "Verified", MOPS_BS + "：普通股股本 34,298,423 千元 ÷ 面額 10 元（庫藏股、預收股本摘要未列，視為 0）", "v0.4.6 為 3.18＋GDR 0.25＝3.43；股本較 114 年底 31,804,123 千元增 2.494 十億元＝GDR")

sec("G. 營業費用、淨利係數、股數（FY2027 起）")
inp("phi", "緯創本體營業費用成長對本體營收成長的彈性", "x", 0.15, 0.3, 0.6, "Derived", "FY2026 錨點實測（Q 頁）", "本體營業費用率 FY2025 約 3.3% → 2Q26 約 1.74%")
inp("opx_adj", "本體營業費用額外占本體營收比（Sens 用；基準 0）", "pt", -0.002, 0.0, 0.002, "Assumed", "無", "本體營益率約 2%，±0.2 個百分點約 ±10% 本體營業利益")
inp("snio", "緯創本體淨利 ÷ 本體營業利益（FY2027 起）", "%", 0.45, 0.56, 0.65, "Derived", "同 q_snio", "—")
inp("sh_g", "股數年變動（FY2027 起）", "%", 0.0, 0.0, 0.01, "Assumed", "GDR 後 3.43B（Q 頁）", "—")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("H. 共識、市場資料（只作 Recon 對帳，不作校準）")
inp("cons_rev26", "共識 FY2026 營收", "NT$B", 4000, 4100, 4200, "Interested-party", SA_F + "：7 家平均 4.1 兆（區間 4.0–4.2 兆；2026-09-16 擷取）", "—")
inp("cons_eps26", "共識 FY2026 EPS", "NT$", 16.14, 17.09, 18.14, "Interested-party", SA_F + "：7 家平均 17.09（2026-09-16 擷取）", WR0810 + "：美系外資與本土投顧 16.67–17.65（2026-08-10）")
inp("b_eps27", "法人 FY2027 EPS（下限說法）", "NT$", None, 20.0, None, "Interested-party", WR0810 + "：法人報告估 2027 EPS 可望超過 20 元（未具名）", "較樂觀說法 23.3–26.4（同文，未具名）")
inp("b_eps27h", "法人 FY2027 EPS（樂觀說法中點）", "NT$", 23.3, 24.85, 26.4, "Interested-party", WR0810 + "（未具名）", "共識 FY2027（付費）：未找到")
inp("k_eps26", "凱基 FY2026 EPS（2026-05-08，2Q 前）", "NT$", None, 13.96, None, "Interested-party", KGI05, "目標價 225＝15x 2026–27 平均 EPS")
inp("k_eps27", "凱基 FY2027 EPS（2026-05-08）", "NT$", None, 18.29, None, "Interested-party", KGI05, "—")
inp("k_racks", "凱基：2026 年 GB 與 VR 出貨櫃數", "千櫃", None, 15, None, "Interested-party", KGI05 + "：AI 伺服器系統（L10）營收倍增以上，GB 與 VR 約 1.5 萬櫃", "1Q26 約 3.9–4.0 千櫃、2Q26F 4.0–4.2 千櫃（凱基）")
inp("rk_sh", "三家 ODM 中緯創的 NVL72 櫃數份額（8 月調查）", "%", None, "=2350/(2600+2525+2350)", None, "Interested-party", "經濟日報 2026-09-10 引述美系券商（網址見 Sources）", "櫃數口徑；單月、三家合計（不含 Dell、Supermicro 等）")
inp("kw_rev26", "凱基緯穎 FY2026 營收（07-28）", "NT$B", None, 1361.998, None, "Interested-party", KGIW, "—")
inp("kw_rev27", "凱基緯穎 FY2027 營收（07-28）", "NT$B", None, 2368.079, None, "Interested-party", KGIW, "—")
inp("kw_ni27", "凱基緯穎 FY2027 淨利（07-28）", "NT$B", None, 105.263, None, "Interested-party", KGIW, "—")

sec("I. 價格與市場倍數")
inp("px", "股價（2026-11-20 收盤）", "NT$", None, 147, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（`closes_20261109_20261120.csv`）（3231.TW；markets/invest_map/data/closes_20261109_20261120.csv）", "v0.4.8 為 2026-11-13 收盤 171；v0.4.7 為 2026-11-05 收盤 168.5；v0.4.4 為 2026-11-04 收盤 176（Yahoo Finance）")
inp("pe_ttm", "近 12 月 P/E（財報狗，10-22）", "x", None, 15.09, None, "Interested-party", SD + "：近四季 EPS 12.59", "Goodinfo 目前 P/E 14.93")
inp("fpe", "前瞻 P/E（stockanalysis，09-29）", "x", None, 9.93, None, "Interested-party", SA_Q + "：價格 185.5（2026-09-29 擷取）", "—")
inp("cons_feps", "共識前瞻 12 月 EPS（09-29 價格 ÷ 前瞻 P/E）", "NT$", None, "=185.5/fpe", None, "Derived", "stockanalysis 前瞻 P/E 9.93、價格 185.5（2026-09-29）", "共識前瞻 EPS 的直接數字：未找到")
inp("cons_tp", "市場共識目標價（賣方平均）", "NT$", 165, 268.71, 400, "Interested-party", SA_F + "：17 位分析師平均 268.71、中位數 275、區間 165–400（2026-09-16 擷取）", CTEE0805 + "：本國投顧目標價 300；" + WR0810 + "：240–243")
inp("nim_5y", "近五年平均淨利率（FY2021–25，歸屬母公司淨利 ÷ 合併營收；只作參考）", "%", None, "=AVERAGE(10.468/862.083,11.162/984.619,11.472/867.057,17.446/1049.256,27.408/2186.523)", None, "Derived",
    SA_FIN + "：FY2021–25 營收與淨利（stockanalysis）", "十年平均（2016–2025）：未找到；收斂法改用最後一年 × 0.8（工作單規則）")

sec("J. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.4 起不再用於 DCF，DCF 永續成長率見 J2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（Andy 2026-10-25 11:53 定 50／50）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（FY2029 與「十年平均替代值」的中點＝FY2029 × 0.9）", "%", None, 0, None, "Assumed", "十年平均未找到，以 FY2029 × 0.8 代替（工作單規則）；PL 頁情境 B FY2029", "近五年平均 nim_5y 只作參考")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（十年平均未找到：FY2029 × 0.8）", "%", None, 0, None, "Assumed", "工作單規則：找不到十年平均用最後一年 × 0.8", "PL 頁情境 C FY2029")
# v0.4：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0）。評價日沿用 v0.2 DCF 基準日 2026-12-31；v0.4.7 起資產負債為 3Q26（2026-09-30，合併含緯穎；公開資訊觀測站）
SA_BS = "stockanalysis（S&P Global）緯創季資產負債表 2Q26（2026-06-30，合併，TWD 百萬）https://stockanalysis.com/quote/tpe/3231/financials/balance-sheet/?p=quarterly（2026-11-05 讀取）"
SA_CF = "stockanalysis（S&P Global）緯創年度現金流量表 FY2023–FY2025（合併，TWD 百萬）https://stockanalysis.com/quote/tpe/3231/financials/cash-flow-statement/（2026-11-05 讀取）"
SA_IS = "stockanalysis（S&P Global）緯創年度損益表 FY2023–FY2025（合併，TWD 百萬）https://stockanalysis.com/quote/tpe/3231/financials/income-statement/（2026-11-05 讀取）"
SA_BY = "stockanalysis（S&P Global）緯創年度資產負債表 FY2023–FY2025 https://stockanalysis.com/quote/tpe/3231/financials/balance-sheet/（2026-11-05 讀取）"
NO2 = "一年內到期長期負債 MOPS 摘要未單列、資料商季表尚停在 2Q26：9-30 實際值未取得；2Q26 63.066（stockanalysis）中緯穎可轉債流動部分 59.650（緯穎 2026Q2 財報）改用緯穎模型 9-30 推估 45.804，其餘沿用"
_FD = FD.in_rows(dict(
    date="2026-12-31（同 v0.2 DCF 基準日）", ccy="NT$", amt="NT$B", shu="十億股",
    rf=(0.0198, "TradingEconomics「Taiwan 10Y Government Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）",
        "經濟日報 2026-08-21 引述彭博：下半年 10 年期公債殖利率上看近 2%（https://money.udn.com/money/story/5613/9704659）；TradingEconomics 2026-07-23 1.82%（三年新高）", "無風險利率（台灣 10 年期公債殖利率，2026-11-04；新台幣計價）"),
    rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
           "工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」rf＝美國 10 年期 5.00%＋CRP、g＝MIN(3%, 5%)；基準維持當地利率＋固定匯率"),
    beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                "自算產業 β：TW 伺服器／ODM 同業 6 家中位數（2382 2317 6669 3231 2356 4938；Yahoo Finance 月報酬 2021-11～2026-10，對台灣加權指數（^TWII）迴歸，Hamada 去槓桿、現金修正）無槓桿 β 0.69，Blume 調整後 βU 0.792（In 頁 beta_u）；依緯創 D/E（市值；In 頁 beta_de）與 tax_w 以 Hamada 重新加槓桿：βL＝βU ×（1＋(1−t) × D/E）",
                "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.4.2 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
    erp=(0.04, 0.05, 0.06, "工作單 2026-11-05 預設 5%（同 SpaceX、Alphabet）；非美國市場另加國家風險溢酬（Andy 2026-11-05 20:45）"),
    crp=(0.0078, "Verified", "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 更新：Taiwan（Moody's Aa3）國家風險溢酬 0.78%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）",
         "同表：成熟市場 ERP 4.23%、台灣總 ERP 5.01%；本模型 ERP 用工作單 5%，再加 CRP 0.78%（不設股權成本下限）"),
    kd=("=15.82/((137.93+346.921)/2)", "Derived", SA_IS + "：FY2025 利息費用 15,820 ÷ 平均總債務（FY2024 137,930、FY2025 346,921；" + SA_BY + "）", "含租賃與緯穎借款"),
    tax_w=("=(0.249+0.2336+0.2424)/3", "Derived", SA_IS + "：有效稅率 FY2023 24.90%、FY2024 23.36%、FY2025 24.24%（所得稅 6,055／9,339／18,485 ÷ 稅前 24,321／39,975／76,257）",
           "NOPAT 亦用本稅率（合併口徑）"),
    debt=("=395.395904+33.029921+31.875683+(63.066-13.845972)", "Derived", MOPS_BS + "：短期借款 395,395,904＋應付公司債 33,029,921＋長期借款 31,875,683 千元（含緯穎短借 124.26、長借 7.17；緯穎應付公司債非流動 9-30 為 0）＋一年內到期長期負債 49.220＝2Q26 值 63.066（" + SA_BS + "）− 緯穎第二次可轉債 3Q 已轉換帳面 13.846（Derived；與緯穎模型 v0.2.7 同一推估：緯穎公司債流動部分 59.650 → 45.804）；緯創自身部分（約 3.4）未取得 9-30 值，沿用 2Q26", NO2),
    lease=("=2.169549+9.395974", "Verified", MOPS_BS + "：租賃負債 流動 2,169,549＋非流動 9,395,974 千元", "v0.4.6 為 2Q26 10.676（stockanalysis）"),
    cash=("=150.661376+6.356657", "Verified", MOPS_BS + "：現金及約當現金 150,661,376＋透過損益按公允價值衡量之金融資產－流動 6,356,657 千元（含緯穎約 1,026 億；2026-09-10 GDR 募資已在 9-30 現金內，不再另加）", "v0.4.6 為 2Q26 現金及短期投資 129.221＋GDR 46.56"),
    inv=("=3.840666+14.453829+0.01+13.147314", "Verified", MOPS_BS + "：FVTPL 非流動 3,840,666＋FVOCI 非流動 14,453,829＋攤銷後成本非流動 10,000＋採用權益法之投資 13,147,314 千元（帳面計入）", "Sens 測不計；v0.4.6 為 2Q26 長期投資 31.576（stockanalysis）"),
    mi=("=(1-stake)*wy_px*wy_sh+(1-ws_hold)*ws_sh*ws_px+MAX(0,116.665051-(1-stake)*wy_eq-(1-ws_hold)*ws_eq)", "Derived",
        "非控制權益：上市子公司用市值、其餘用帳面（第三輪修正）：緯穎少數股權市值（1 − stake）× 緯穎股價 × 緯穎股數（讀緯穎模型 In 頁 px、q_sh）＋ 緯軟（4953）少數股權市值（1 − ws_hold）× 緯軟股數 × 股價 ＋ 其他子公司少數股權帳面（＝帳面非控制權益 116,665,051 千元〔MOPS 9-30〕 − 緯穎、緯軟少數股權帳面，下限 0；In 頁 K2 節）",
        MOPS_BS + "：帳面非控制權益 116,665,051 千元（v0.4.6 為 2Q26 83.267）；以 stake 37.68% 推算的緯穎少數股權帳面（1 − stake）× 緯穎 9-30 權益已高於帳面合計，故其他子公司帳面差額取下限 0"),
    stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPS_BS + "（v0.4.7 起；v0.4.6 為 2026-06-30 stockanalysis 季表）",
              div=("=0", "Derived",
                   "2026-09-30 → 12-31 無已宣告未發放的現金股利：緯創 FY2025 盈餘股利每股 5.50 元已於 2026-08-06 發放、緯穎 FY2025 現金股利已於 2026-07-17 發放，皆在 9-30 前，已反映於 9-30 現金（v0.4.6 自 2Q26 淨現金扣 34.3 十億元，本版不再扣）",
                   "stockanalysis 股利頁 https://stockanalysis.com/quote/tpe/3231/dividend/ （除息 2026-07-08）；年配，下一次為 2027 年")),
    dps=("=5.50062/Q!B25*Q!F24", "Assumed", "評價日 2026-12-31 到目標時點 2027-12-31 之間配發一次年度現金股利（FY2026 盈餘；2026 年除息日 07-08）；金額＝FY2025 配發率（5.50 ÷ EPS 9.04）× FY2026 EPS 錨點（Q!F24）。v0.4.2 更正：FY2025 盈餘股利為 5.50 元（2026-07-08 除息），v0.4.1 誤用前一年度的 3.80 元",
         "stockanalysis 股利頁：2026-07-08 除息 5.50062 元、2025-06-03 除息 3.79927 元（https://stockanalysis.com/quote/tpe/3231/dividend/）；統計頁每股股利 3.80 為舊值"),
    sh=("=q_sh4", "Verified", "＝In 頁 q_sh4（9-30 普通股股本 34,298,423 千元 ÷ 面額 10 元＝3.4298 十億股；公開資訊觀測站）", "v0.4.6 為 3.18＋GDR 0.25＝3.43（stockanalysis＋財報狗）"),
    fc_da=("=12.373/2186.523", "=(11.9/867.057+10.793/1049.256+12.373/2186.523)/3", "=11.9/867.057", "Derived",
           SA_CF + "：折舊攤銷 11,900／10,793／12,373 ÷ 合併營收 867,057／1,049,256／2,186,523（" + SA_IS + "）近三年平均", "低＝FY2025、高＝FY2023"),
    fc_cx=("=12.961/867.057", "=(12.961/867.057+16.593/1049.256+39.615/2186.523)/3", "=39.615/2186.523", "Derived",
           SA_CF + "：資本支出 12,961／16,593／39,615 ÷ 同年營收，近三年平均", "美國、墨西哥新廠（含緯穎）；Sens 用 fc_cx_d ±1pt"),
    fc_cx_ss=("=MAX(fc_cx,fc_da_ss*(1+g_tv))", "Derived", "長期穩態：資本支出 ≥ 折舊 ×（1＋g）（規格一致性檢查）", "近三年資本支出高於折舊（擴產期）；穩態未下修，DCF 偏保守"),
    fc_wc=(0.10, "=((129.476+119.72-119.358-9.597)/867.057+(197.027+190.697-177.016-11.783)/1049.256+(433.67+355.474-356.019-13.593)/2186.523)/3", 0.22, "Derived",
           SA_BY + "：營運資金＝應收＋存貨 − 應付 − 合約負債（預收）；FY2023 129,476＋119,720 − 119,358 − 9,597、FY2024 197,027＋190,697 − 177,016 − 11,783、FY2025 433,670＋355,474 − 356,019 − 13,593，各 ÷ 同年營收後平均（13.9%、19.0%、19.2%）",
           "2Q26 應收 716,679＋存貨 532,898 − 應付 434,695 − 預收 13,000（季資產負債表）；Sens 低／高 10%／22%（Assumed）"),
))
_FD[0] = ("sec", "J2. 折現率與無槓桿自由現金流（標準版 DCF；tools/fcff_dcf.py；評價日 2026-12-31；黃底＝Andy 可改）")
inp("wy_px", "緯穎股價（2026-11-20 收盤；非控制權益市值用）", "NT$", None, 1325, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（`closes_20261109_20261120.csv`）（6669.TW；與 px 同日）", "與 px 同日；v0.4.8 為 2026-11-13 收盤 1,635；v0.4.7 為 2026-11-05 收盤 1,650；v0.4.4 為 2026-11-04 收盤 1,785（Yahoo Finance）")
inp("wy_sh", "緯穎股數（讀緯穎模型 In 頁 q_sh）", "十億股", None, WY["q_sh"][1], None, "Interested-party", WY["q_sh"][3], "唯讀")
inp("wy_eq", "緯穎股東權益（3Q26；少數股權帳面推算用）", "NT$B", None, 188.025502, None, "Verified", MOPS_BS + "（6669 緯穎）：歸屬於母公司業主之權益合計 188,025,502 千元", "v0.4.6 為 2Q26 137.263（stockanalysis）；緯穎無非控制權益")
inp("ws_hold", "緯創持有緯軟（4953）比例", "%", 0.236, 0.236, 0.40, "Interested-party", "Simply Wall St 4953 股東表：Wistron Corporation 16,756,254 股（23.6%）（2026-11-06 讀取；網址見 Sources 頁）", "間接持股：未找到（高值 40% 為 Assumed）；緯軟為緯創子公司（公司簡介）")
inp("ws_sh", "緯軟流通股數", "十億股", None, 0.07115, None, "Verified", "stockanalysis 4953 季資產負債表 2Q26：流通股數 71.15 百萬股 https://stockanalysis.com/quote/tpex/4953/financials/balance-sheet/?p=quarterly（2026-11-06 讀取）", "—")
inp("ws_px", "緯軟股價（2026-11-20 收盤）", "NT$", None, 96.5, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（`closes_20261109_20261120.csv`）（4953.TWO）", "v0.4.8 為 2026-11-13 收盤 119；v0.4.7 為 2026-11-05 收盤 111.5；v0.4.4 為 2026-11-04 收盤 119（Yahoo Finance）")
inp("ws_eq", "緯軟股東權益（2Q26；9-30 未取得）", "NT$B", None, 4.095, None, "Verified", "stockanalysis 4953 季資產負債表 2Q26：Shareholders' Equity 4,095（TWD 百萬）（同上網址）", "少數股權帳面 ≈ 本值 ×（1 − ws_hold）；3Q26 值未取得，維持（只進下限 0 的差額項，不影響結果）")
rows += _FD
inp("beta_u", "產業無槓桿 β（採用）：自算 TW 伺服器／ODM 同業中位數 Blume 調整（0.67 × 中位數＋0.33）", "x", None, 0.792, None, "Analogy",
    "自算產業 β：TW 伺服器／ODM 同業 6 家（2382 2317 6669 3231 2356 4938）中位數（Yahoo Finance 含股利調整月收盤價 2021-11～2026-10 共 60 個月，對台灣加權指數迴歸，Hamada 去槓桿、現金修正）0.69 → Blume 調整 0.792",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；本組維持 0.792（工作單第二輪修正：只改 Sens 規則）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v+mi_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v ＋ 非控制權益市值 mi_v)", "與 WACC 權重同一口徑；第三輪修正：合併 EV 含緯穎 100%，E＝母公司市值＋非控制權益市值（主控決定）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代上一版的低＝中位數 × 0.8 再 Blume、高＝未調整中位數")
for _s, _n in zip("ABC", ("樂觀", "基準", "保守")):   # v0.5：放在輸入清單最後，不位移每週換價的固定儲存格
    inp(f"wy_d{_s}", f"緯穎每股價值（評價日；緯穎模型現金流折現，情境 {_s}（{_n}））", "NT$", None, WYD[_s][0], None, "Derived", WYD[_s][1], "扣少數股權用：（1 − 持股）× 緯穎股數 × 本值；前版用緯穎市價，會把緯穎的模型價值與市價之差全部算給緯創股東")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

URLNAME = {CNY2Q: "緯創 2Q26 法說（鉅亨）", UAN2Q: "緯創 2Q26 法說（優分析）", UAN25: "緯創 2025 財報（優分析）", KGI05: "凱基緯創報告 2026-05-08",
           KGIW: "凱基緯穎報告 2026-07-28", FUGW: "緯穎 4Q25 法說（富果）", UANW2Q: "緯穎 2Q26 財報（優分析）", TN07: "TechNews 緯創 7 月營收",
           TN08: "TechNews 緯創 8 月營收", TN09: "TechNews 緯創 9 月營收", UAN09: "優分析 2026-10-08", TNW09: "TechNews 緯穎 9 月營收",
           SD_GDR: "財報狗 GDR 新聞", UDN0910: "經濟日報 2026-09-10", SA_Q: "stockanalysis 報價頁", SA_F: "stockanalysis 預估頁",
           SA_R: "stockanalysis 比率頁", SA_FIN: "stockanalysis 財報頁", SD: "財報狗個股頁", GI: "Goodinfo 經營績效", WR0810: "旺得富 2026-08-10",
           CTEE0805: "工商時報 2026-08-05", CM2024: "CMoney 2024-08-01"}
_OVR = dict(kv.split("=") for kv in os.environ.get("WISTRON_OVR", "").split(";") if kv)
r = 4; INROW = {}
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in _OVR:   # v0.4.6：敏感度快照（wistron/sens_wistron.py）以環境變數 WISTRON_OVR 把輸入改為敏感度低／高值；正式建置不設
        base = {"lo": lo, "hi": hi}.get(_OVR[key]) if _OVR[key] in ("lo", "hi") else base * float(_OVR[key].lstrip("x"))   # lo／hi＝敏感度低／高欄；x0.8＝基準 × 0.8
        assert base is not None, (key, _OVR[key])
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    # 網址只列在 Sources 頁；In 頁寫來源名稱。v0.4.3：改為整段網址比對（原逐字串取代時，SA_Q 是較長網址的前綴，造成「報價頁financials/…」殘缺）；
    # 不在 URLNAME 的完整網址保留原樣
    s1 = re.sub(r"https?://[^\s（）；，、：]+", lambda m_: URLNAME.get(m_.group(0), m_.group(0)), s1)
    s2 = re.sub(r"https?://[^\s（）；，、：]+", lambda m_: URLNAME.get(m_.group(0), m_.group(0)), s2)
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    INROW[key] = r; r += 1
for k in TP_KEYS:
    for c in range(1, 10): IN.cell(INROW[k], c).fill = KEY
FD.yellow(IN)
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣；股數為十億股）。藍字＝輸入；黑字＝公式。合併＝緯創本體＋緯穎；本體＝合併 − 緯穎（含其他子公司，集團內交易未扣除）"
Q["A2"] = "FY2026 錨點＝1–3Q26 財報實績（公開資訊觀測站 t164sb04；緯創合併與緯穎）＋4Q 假設（緯穎毛利率與營益率、本體毛利率與費用率、淨利係數；4Q 營收＝3Q ×（1＋季增））。1H26 欄＝1–9 月累計 − 3Q26 單季（v0.4.7 起；原為 2Q26 與季增推得）。歸屬母公司淨利＝本體淨利＋持股 × 緯穎淨利；非控制權益＝（1 − 持股）× 緯穎淨利（其他子公司的少數股權併入本體係數）"
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績；1–9 月累計 − 3Q）", "3Q26（財報實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "FY2025：stockanalysis 財報頁、優分析 2026-03-12；1H26：鉅亨、優分析 2026-08-04（2Q26 法說）"
S2 = "1H26、3Q26：公開資訊觀測站 t164sb04（115Q3 單季與 1–9 月累計；2026-11-15 讀取）"
SW = "緯穎：富果 FY2025 法說、優分析 2Q26 財報、TechNews 9 月營收"
Q1R = "895.443/(1+0.0581)"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
qrow(4, "合併營收", {"B": 2186.523, "C": "=2890.836071-q3_rev", "D": "=q3_rev", "E": "=D4*(1+q4g)"}, tag="Verified／Interested-party（4Q 季增）", s2="FY2025 2,186.523（stockanalysis；公司 2.19 兆）；2Q26 8,954.43 億、季增 5.81%（公司）")
qrow(5, "合併毛利", {"B": 133.983, "C": "=162.557954-D5", "D": 67.800378, "E": "=E10*q_wgm+E13*q_sgm"}, tag="Verified／Derived（毛利率 × 營收）",
     s2="FY2025 毛利率 6.13%；2Q26 5.56%、季增 0.45 個百分點（公司）")
qrow(6, "合併毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="—")
qrow(7, "合併營業利益", {"B": 78.553, "C": "=111.25648-D7", "D": 48.671931, "E": "=E12+E15"}, tag="Verified／Derived",
     s2="FY2025 營益率 3.59%；2Q26 3.74%、季增 0.29 個百分點（公司）")
qrow(8, "合併營業利益率", {c: f"={c}7/{c}4" for c in "BCDEF"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="—")
qrow(9, "合併營業費用", {c: f"={c}5-{c}7" for c in "BCDE"}, tag="Derived", s1="毛利 − 營業利益", s2="—")
qrow(10, "緯穎營收", {"B": 950.663, "C": "=989.278016-D10", "D": "=q3_wrev", "E": "=D10*(1+q4gw)"}, tag="Verified／Assumed（4Q）", s1=SW, s2="FY2025 9,506.63 億；1H26 5,546.6 億（緯穎）")
qrow(11, "緯穎毛利", {"B": 78.454, "C": "=85.197319-D11", "D": 38.553202, "E": "=E10*q_wgm"}, tag="Verified／Derived", s1=SW, s2="FY2025 784.54 億；1H26 毛利率 8.41%")
qrow(12, "緯穎營業利益", {"B": 63.918, "C": "=70.12666-D12", "D": 32.450484, "E": "=E10*q_wopm"}, tag="Verified／Derived", s1=SW, s2="FY2025 639.18 億；1H26 營益率 6.79%")
qrow(13, "緯創本體營收（合併 − 緯穎）", {c: f"={c}4-{c}10" for c in "BCDE"}, tag="Derived", s1="—", s2="集團內交易：未找到（假設為 0）")
qrow(14, "緯創本體毛利", {c: f"={c}5-{c}11" for c in "BCDE"}, tag="Derived", s1="—", s2="—")
qrow(15, "緯創本體營業利益", {"B": "=B7-B12", "C": "=C7-C12", "D": "=D7-D12", "E": "=E14-E13*q_sopx"}, tag="Derived", s1="—", s2="凱基：1Q26 本體營益率約 2%、緯穎 6.3%")
qrow(16, "緯創本體營業費用", {c: f"={c}14-{c}15" for c in "BCDE"}, tag="Derived", s1="—", s2="—")
qrow(17, "緯穎淨利", {"B": 51.118, "C": "=52.447797-D17", "D": 23.36429, "E": "=E12*q_wnio"}, tag="Verified／Derived", s1=SW, s2="FY2025 511.18 億；1H26 290.84 億（緯穎）")
qrow(18, "緯創持有緯穎比例", {"B": "=stake25", "C": "=stake", "D": "=stake", "E": "=stake"}, fmt="0.00%", ann="=stake", tag="Interested-party／Assumed（FY2025）", s1="凱基 2026-07-28：37.68%", s2="2024 年 42.66%（CMoney）")
qrow(19, "非控制權益（≈（1 − 持股）× 緯穎淨利）", {c: f"=(1-{c}18)*{c}17" for c in "BCDE"}, tag="Derived", s1="其他子公司的少數股權併入本體係數", s2="公司揭露非控制權益淨利（MOPS）：3Q26 14.085、1–9 月 31.391（本列為模型近似，只列參考）")
qrow(20, "歸屬母公司淨利", {"B": 27.408, "C": "=42.859883-D20", "D": 18.401661, "E": "=E21+E18*E17"}, tag="Verified／Derived（3Q、4Q）", s2="FY2025 274.08 億；1Q26 96.31 億、2Q26 148.27 億（公司稅後純益）")
qrow(21, "緯創本體淨利（歸屬母公司淨利 − 持股 × 緯穎淨利）", {"B": "=B20-B18*B17", "C": "=C20-C18*C17", "D": "=D20-D18*D17", "E": "=E15*q_snio"}, tag="Derived", s1="—", s2="—")
qrow(22, "合併淨利（含非控制權益）", {c: f"={c}20+{c}19" for c in "BCDE"}, tag="Derived", s1="—", s2="—")
qrow(23, "股數（十億股；加權）", {"B": "=27.408/9.04", "C": "=24.458/7.78", "D": "=D20/D25", "E": "=q_sh4"}, ann="=(2*C23+D23+E23)/4", tag="Derived", s2="淨利 ÷ EPS；3Q 起含 GDR 2.5 億股")
qrow(24, "EPS", {c: f"={c}20/{c}23" for c in "BCDE"}, fmt="0.00", ann="=F20/F23", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(25, "  公司揭露 EPS", {"B": 9.04, "C": 7.78, "D": 5.74}, fmt="0.00", ann="", tag="Verified", s2="1Q26 3.06、2Q26 4.72；3Q26 5.74（MOPS；1–9 月 13.54）")
Q.cell(26, 1, "FY2026 營收拆分（緯創本體與緯穎；FY2025 拆分未找到）").font = BOLD
qrow(27, "緯創本體：GPU 基板與運算板", {}, ann="=brd_26", tag="Interested-party", s1="凱基：AI 伺服器零組件超過千億", s2="—")
qrow(28, "緯創本體：一般伺服器與交換器", {}, ann="=gen_26", tag="Assumed", s1="—", s2="—")
qrow(29, "緯創本體：非伺服器（筆電、桌機、顯示器等）", {}, ann="=F4*nsv_26", tag="Interested-party", s1="凱基：伺服器 85%", s2="—")
qrow(30, "緯創本體：AI 系統（L10／L11；殘差）", {}, ann="=F13-F27-F28-F29", tag="Derived", s1="本體營收 − 基板 − 一般伺服器 − 非伺服器", s2="公司未揭露：未找到")
qrow(31, "緯穎：AI 伺服器", {}, ann="=F10*wai_26", tag="Interested-party", s1="緯穎：略高於 50%", s2="—")
qrow(32, "緯穎：非 AI（一般伺服器）", {}, ann="=F10-F31", tag="Derived", s1="—", s2="—")
Q.cell(34, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
checks = [("FY2026 合併營收年增", "=F4/B4-1", "0.0%"), ("FY2026 緯穎營收年增", "=F10/B10-1", "0.0%"), ("FY2026 本體營收年增", "=F13/B13-1", "0.0%"),
          ("FY2026 本體營業費用年增", "=F16/B16-1", "0.0%"), ("本體營業費用彈性（費用年增 ÷ 營收年增；In 頁 phi 的依據）", "=B38/B37", "0.00"),
          ("FY2026 營收 ÷ 共識 − 1", "=F4/cons_rev26-1", "0.0%"), ("FY2026 EPS ÷ 共識 − 1", "=F24/cons_eps26-1", "0.0%"),
          ("1H26 EPS 自算 − 公司 7.78（應約為 0）", "=C24-C25", "0.00"), ("FY2026 合併營業利益 ÷ 緯穎營業利益（緯穎占比的倒數）", "=F7/F12", "0.00"),
          ("隱含本體 AI 系統出貨櫃數（千櫃；FY2026 ODM 混合價格）", "=F30/fx/(odm_gb*(1-vr26)+odm_vr*vr26)", "#,##0.0")]
for i, (lab, f, fm) in enumerate(checks, 35):
    Q.cell(i, 1, lab); Q[f"B{i}"] = f; Q[f"B{i}"].number_format = fm
assert Q.cell(37, 1).value.startswith("FY2026 本體營收") and Q.cell(38, 1).value.startswith("FY2026 本體營業費用")
QCHK_LAST = 34 + len(checks)
for nm, rr in (("rev", 4), ("gp", 5), ("oi", 7), ("wrev", 10), ("wgp", 11), ("woi", 12), ("srev", 13), ("sgp", 14), ("soi", 15), ("sopx", 16),
               ("wni", 17), ("nci", 19), ("ni", 20), ("sni", 21), ("cni", 22), ("sh", 23), ("eps", 24)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$F${rr}")
for nm, rr in (("brd", 27), ("gen", 28), ("pc", 29), ("ais", 30), ("wai", 31), ("wna", 32)):
    defname(f"a26_{nm}", f"Q!$F${rr}")
Q.column_dimensions["A"].width = 60
for c in "BCDEF": Q.column_dimensions[c].width = 15
Q.column_dimensions["G"].width = 28; Q.column_dimensions["H"].width = 60; Q.column_dimensions["I"].width = 70
Q.freeze_panes = "B4"

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029); F3 = (2027, 2028, 2029)
_mfy = lambda m, y: m[y] if isinstance(m, dict) else m   # Siliconomics v0.13：mf 可為年別 dict（Sens「Wattonomics 錨定」案例）；預設字串不變
DEFP = dict(scn="A", rel="rel_{y}", wrel="wrel_{y}", wcs="wcs_{y}", wkeep="wkeep", cs="cs_{y}", keep="keep", vpg="vpg_{y}", mf="1", bv="bv_{y}", brel="brel_{y}",
            ggen="g_gen{y}", gpc="g_pc{y}", gwn="g_wn{y}", d="d_ai", dbrd="d_brd", dgen="d_gen", vrd="vrd", opxa="0",
            wgm="wgm", wopm="wopm", wnio="wnio", snio="snio", stake="stake", fg="fade_g{s}", fm="fade_m{s}")
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的 AI IT 資本支出與 GPU 顆數 × wta（＝另一側讀數比值）；情境 A 不縮放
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
    c_ = lambda y: FC[y]
    umx = lambda y: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
    sec_("A. AI 部署與整櫃組裝市場（D 欄＝FY2026 校準年；E–G＝FY2027–FY2029；與廣達模型同口徑）")
    row("itc", "AI IT 資本支出 × 情境顆數係數", "US$B", {c_(y): f"=itc_{y % 100}*{umx(y)}" + ("" if y == 2026 else f"*{_mfy(P['mf'], y)}") for y in BU})
    row("itpg", "每 GW IT 資本支出", "US$B", {"D": "=itpg_gb*(1-vr26)+itpg_vr*vr26", **{c_(y): "=itpg_vr" for y in F3}})
    row("gw", "部署 GW（IT 電力）", "GW", {c_(y): f"={c_(y)}{R['itc']}/{c_(y)}{R['itpg']}" for y in BU}, fmt="0.0")
    row("vpg", "每 GW ODM 整櫃價值", "US$B/GW", {"D": "=(racks_gb*odm_gb*(1-vr26)+racks_vr*odm_vr*vr26)/1000", "E": "=racks_vr*odm_vr/1000",
                                                  **{c_(y): f"=$E{r}*{p('vpg', y)}" for y in (2028, 2029)}}, fmt="0.00", note="架數 × ODM 每櫃價格（讀廣達模型）")
    row("mku", "AI 伺服器組裝市場（ODM 價，美元）", "US$B", {c_(y): f"={c_(y)}{R['gw']}*{c_(y)}{R['vpg']}" for y in BU})
    row("mkn", "AI 伺服器組裝市場（新台幣）", "NT$B", {c_(y): f"={c_(y)}{R['mku']}*fx" for y in BU})
    sec_("B. 緯創本體 AI 系統（L10／L11）")
    row("sh0", "本體 AI 系統有效份額（FY2026 校準）＝ AI 系統營收 ÷ 市場", "%", {"D": f"=a26_ais/D{R['mkn']}"}, fmt="0.0%",
        note="Derived：分子為本體營收殘差；分母含 ASIC、HGX 機架與其他組裝廠，所以低於櫃數份額")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={p('rel', y)}" for y in F3}}, fmt="0.00")
    row("sh", "本體 AI 系統有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("aiv", "本體 AI 系統毛額價值（買賣模式下的營收）", "NT$B", {c_(y): f"={c_(y)}{R['mkn']}*{c_(y)}{R['sh']}" for y in BU})
    row("cs", "客供比例（FY2027 起新增部分）", "%", {"D": "=0", **{c_(y): f"={p('cs', y)}" for y in F3}}, fmt="0.0%", note="FY2026 的客供已含在錨點與校準份額內，記為 0")
    row("ais", "本體 AI 系統營收", "NT$B", {c_(y): f"={c_(y)}{R['aiv']}*(1-{c_(y)}{R['cs']})" for y in BU})
    sec_("C. 緯創本體 GPU 基板與運算板（GPU 顆數 × 每顆基板金額 × 份額）")
    row("gu", "GPU 顆數（NVIDIA＋AMD，含情境係數）", "百萬顆", {c_(y): f"=gu_{y % 100}*{umx(y)}" + ("" if y == 2026 else f"*{_mfy(P['mf'], y)}") for y in BU}, fmt="0.00")
    row("bsh", "緯創基板份額", "%", {"D": "=bsh_26", **{c_(y): f"=bsh_26*{p('brel', y)}" for y in F3}}, fmt="0.0%")
    row("bvu", "每顆 GPU 基板金額（緯創營收 ÷ 顆數 ÷ 份額）", "US$／顆", {"D": f"=a26_brd/fx/D{R['gu']}/D{R['bsh']}*1000", **{c_(y): f"=$D{r}*{p('bv', y)}" for y in F3}}, fmt="#,##0",
        note="FY2026 校準（Derived）；之後 × 每顆金額指數 bv（Assumed）")
    row("brd", "GPU 基板與運算板營收", "NT$B", {c_(y): f"={c_(y)}{R['gu']}*{c_(y)}{R['bsh']}*{c_(y)}{R['bvu']}*fx/1000" for y in BU})
    sec_("D. 其他事業與合計")
    row("gen", "本體一般伺服器與交換器", "NT$B", {"D": "=a26_gen", **{c_(y): f"={c_(y - 1)}{r}*(1+{p('ggen', y)})" for y in F3}})
    row("pc", "本體非伺服器（筆電、桌機、顯示器等）", "NT$B", {"D": "=a26_pc", **{c_(y): f"={c_(y - 1)}{r}*(1+{p('gpc', y)})" for y in F3}})
    row("srev", "緯創本體營收", "NT$B", {"C": "=a25_srev", **{c_(y): f"={c_(y)}{R['ais']}+{c_(y)}{R['brd']}+{c_(y)}{R['gen']}+{c_(y)}{R['pc']}" for y in BU}})
    row("wsh0", "緯穎 AI 有效份額（FY2026 校準）", "%", {"D": f"=a26_wai/D{R['mkn']}"}, fmt="0.0%", note="Derived：緯穎營收 × AI 占比 ÷ 市場（緯穎 AI 約九成為 ASIC）")
    row("wsh", "緯穎 AI 有效份額", "%", {"D": f"=D{R['wsh0']}", **{c_(y): f"=$D${R['wsh0']}*{p('wrel', y)}" for y in F3}}, fmt="0.0%")
    row("waig", "緯穎 AI 伺服器毛額價值（市場 × 有效份額）", "NT$B", {c_(y): f"={c_(y)}{R['mkn']}*{c_(y)}{R['wsh']}" for y in BU})
    row("wcs", "緯穎客供比例（FY2027 起；緯穎模型）", "%", {"D": "=0", **{c_(y): f"={p('wcs', y)}" for y in F3}}, fmt="0.0%", note="FY2026 的客供已含在錨點與校準份額內，記為 0（CF23 乙）")
    row("wai", "緯穎 AI 伺服器營收 ＝ 毛額價值 ×（1 − 客供）", "NT$B", {c_(y): f"={c_(y)}{R['waig']}*(1-{c_(y)}{R['wcs']})" for y in BU})
    row("wna", "緯穎非 AI（一般伺服器）", "NT$B", {"D": "=a26_wna", **{c_(y): f"={c_(y - 1)}{r}*(1+{p('gwn', y)})" for y in F3}})
    row("wrev", "緯穎營收", "NT$B", {"C": "=a25_wrev", **{c_(y): f"={c_(y)}{R['wai']}+{c_(y)}{R['wna']}" for y in BU}})
    row("rev", "合併營收", "NT$B", {c_(y): f"={c_(y)}{R['srev']}+{c_(y)}{R['wrev']}" for y in FYS})
    row("srv", "伺服器營收（本體 AI 系統＋GPU 基板＋本體一般伺服器與交換器＋緯穎）", "NT$B", {c_(y): f"={c_(y)}{R['ais']}+{c_(y)}{R['brd']}+{c_(y)}{R['gen']}+{c_(y)}{R['wrev']}" for y in BU}, note="公司產品別揭露：伺服器（凱基：2026F 伺服器約占 85%）")
    row("npc", "非伺服器營收（筆電、桌機、顯示器等）", "NT$B", {c_(y): f"={c_(y)}{R['pc']}" for y in BU}, note="公司產品別揭露：非伺服器")
    row("segchk", "檢查：分部合計 − 合併營收（FY2026 錨點起）", "NT$B", {c_(y): f"={c_(y)}{R['srv']}+{c_(y)}{R['npc']}-{c_(y)}{R['rev']}" for y in BU}, fmt="0.000")
    row("srvsh", "伺服器 ÷ 合併營收", "%", {c_(y): f"={c_(y)}{R['srv']}/{c_(y)}{R['rev']}" for y in BU}, fmt="0.0%")
    row("g", "合併營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("aish", "AI（本體 AI 系統＋基板＋緯穎 AI）÷ 合併營收", "%", {c_(y): f"=({c_(y)}{R['ais']}+{c_(y)}{R['brd']}+{c_(y)}{R['wai']})/{c_(y)}{R['rev']}" for y in BU}, fmt="0.0%")
    row("wshr", "緯穎 ÷ 合併營收", "%", {c_(y): f"={c_(y)}{R['wrev']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("rk", "隱含本體出貨櫃數（毛額價值 ÷ ODM 每櫃價格；NVL72 等值）", "千櫃",
        {"D": f"=D{R['aiv']}/fx/(odm_gb*(1-vr26)+odm_vr*vr26)", **{c_(y): f"={c_(y)}{R['aiv']}/fx/odm_vr" for y in F3}}, note="十億美元 ÷ 百萬美元 ＝ 千櫃")
    sec_("E. 緯創本體損益")
    row("g0", "非伺服器毛利率（FY2026 校準，其他部門＝此值＋差距）", "%",
        {"D": f"=(a26_sgp-{P['d']}*D{R['ais']}-{P['dbrd']}*D{R['brd']}-{P['dgen']}*D{R['gen']})/D{R['srev']}"}, fmt="0.00%", note="Derived：讓 FY2026 本體毛利等於錨點")
    row("gai", "本體 AI 系統毛利 ＝ 毛利率 × 毛額價值 ×（1 − 客供 ×（1 − 保留比例））", "NT$B",
        {c_(y): f"=($D${R['g0']}+{P['d']}" + ("" if y == 2026 else f"+{P['vrd']}") + f")*{c_(y)}{R['aiv']}*(1-{c_(y)}{R['cs']}*(1-{P['keep']}))" for y in BU}, fmt="#,##0.00")
    row("sgp", "本體毛利", "NT$B", {"C": "=a25_sgp", "D": "=a26_sgp", **{c_(y): f"=$D${R['g0']}*{c_(y)}{R['pc']}+($D${R['g0']}+{P['dbrd']})*{c_(y)}{R['brd']}+($D${R['g0']}+{P['dgen']})*{c_(y)}{R['gen']}+{c_(y)}{R['gai']}" for y in F3}})
    row("sgm", "本體毛利率", "%", {c_(y): f"={c_(y)}{R['sgp']}/{c_(y)}{R['srev']}" for y in FYS}, fmt="0.00%")
    row("sgs", "本體營業費用成長（基準路徑）", "%", {c_(y): f"=MAX(0,phi*({c_(y)}{R['srev']}/{c_(y - 1)}{R['srev']}-1))" for y in F3}, fmt="0.0%")
    row("sopx", "本體營業費用", "NT$B", {"C": "=a25_sopx", "D": "=a26_sopx", **{c_(y): f"={c_(y - 1)}{r}*(1+{c_(y)}{R['sgs']})+{P['opxa']}*{c_(y)}{R['srev']}" for y in F3}})
    row("soi", "本體營業利益", "NT$B", {c_(y): f"={c_(y)}{R['sgp']}-{c_(y)}{R['sopx']}" for y in FYS})
    row("soim", "本體營業利益率", "%", {c_(y): f"={c_(y)}{R['soi']}/{c_(y)}{R['srev']}" for y in FYS}, fmt="0.00%")
    row("sni", "本體淨利（歸屬緯創，不含緯穎持股收益）", "NT$B", {"C": "=a25_sni", "D": "=a26_sni", **{c_(y): f"={c_(y)}{R['soi']}*{P['snio']}" for y in F3}})
    sec_("F. 緯穎（合併子公司）")
    row("wgp", "緯穎毛利", "NT$B", {"C": "=a25_wgp", "D": "=a26_wgp", **{c_(y): f"={c_(y)}{R['wrev']}*{P['wgm']}" for y in F3}})
    row("woi", "緯穎營業利益 ＝ 營益率 ×（營收 ＋ 客供部分 × 保留比例）", "NT$B", {"C": "=a25_woi", "D": "=a26_woi", **{c_(y): f"=({c_(y)}{R['wrev']}+{c_(y)}{R['waig']}*{c_(y)}{R['wcs']}*{P['wkeep']})*{P['wopm']}" for y in F3}})
    row("wni", "緯穎淨利", "NT$B", {"C": "=a25_wni", "D": "=a26_wni", **{c_(y): f"={c_(y)}{R['woi']}*{P['wnio']}" for y in F3}})
    row("stk", "緯創持有緯穎比例", "%", {"C": "=stake25", **{c_(y): f"={P['stake']}" for y in BU}}, fmt="0.00%")
    sec_("G. 合併與歸屬母公司")
    row("gp", "合併毛利", "NT$B", {c_(y): f"={c_(y)}{R['sgp']}+{c_(y)}{R['wgp']}" for y in FYS})
    row("gm", "合併毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.00%")
    row("oi", "合併營業利益", "NT$B", {c_(y): f"={c_(y)}{R['soi']}+{c_(y)}{R['woi']}" for y in FYS})
    row("oim", "合併營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.00%")
    row("cni", "合併淨利（含非控制權益）", "NT$B", {c_(y): f"={c_(y)}{R['sni']}+{c_(y)}{R['wni']}" for y in FYS})
    row("nci", "非控制權益（（1 − 持股）× 緯穎淨利）", "NT$B", {c_(y): f"=(1-{c_(y)}{R['stk']})*{c_(y)}{R['wni']}" for y in FYS})
    row("ni", "歸屬母公司淨利", "NT$B", {c_(y): f"={c_(y)}{R['cni']}-{c_(y)}{R['nci']}" for y in FYS})
    row("wcon", "緯穎對歸屬母公司淨利的貢獻 ÷ 歸屬母公司淨利", "%", {c_(y): f"={c_(y)}{R['stk']}*{c_(y)}{R['wni']}/{c_(y)}{R['ni']}" for y in FYS}, fmt="0.0%")
    row("shr", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", "E": "=q_sh4*(1+sh_g)", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in (2028, 2029)}}, fmt="0.000",
        note="FY2027 起以 GDR 後股數 3.43B 為基礎")
    row("eps", "EPS", "NT$", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['shr']}" for y in FYS}, fmt="0.00")
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("nim", "淨利率（歸屬母公司淨利 ÷ 合併營收）", "%", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.00%")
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
        for key, fm in (("g", "0.0%"), ("rev", "#,##0.0"), ("nim", "0.00%"), ("ni", "#,##0.0"), ("shr", "0.000"), ("eps", "0.00"), ("epsg", "0.0%")):
            ws[f"{c}{R[key]}"].number_format = fm; ws[f"{c}{R[key]}"].fill = FADEFILL
    ws.cell(R["rev"], 11, "FY2030 起為收斂法：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到），非驅動因子推導")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 緯創損益（十億新台幣；EPS 新台幣）。營收、毛利、營業利益為合併（含緯穎）；EPS 用歸屬母公司淨利。FY2025A 實績、FY2026 錨點（三情境相同），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A（順利）：顆數基準（係數 1.0）", "B": "情境 B（平平）：CY2028 顆數 ×0.8、CY2029 ×0.85", "C": "情境 C（不如預期）：CY2028–29 顆數 ×0.6"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
sr = 4; SUMR = {}
SUMK = (("rev", "合併營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("ais", "  本體 AI 系統", "NT$B", "#,##0.0"), ("brd", "  GPU 基板與運算板", "NT$B", "#,##0.0"),
        ("wrev", "  緯穎", "NT$B", "#,##0.0"), ("gm", "合併毛利率", "%", "0.00%"), ("oim", "合併營業利益率", "%", "0.00%"),
        ("cni", "合併淨利（含非控制權益）", "NT$B", "#,##0.0"), ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("nim", "  淨利率", "%", "0.00%"),
        ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
LONGK = ("rev", "g", "ni", "nim", "eps", "epsg")
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in SUMK:
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS + (FADE if key in LONGK else ()):
            if key in ("g", "epsg") and y == 2025: continue
            if key in ("ais", "brd") and y == 2025: continue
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
for lab, f in (("  三情境：合併營收差（NT$B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  三情境：EPS 差（NT$）", "+".join(f"ABS(D{PB[s]['eps']}-a26_eps)" for s in SC)),
               ("  情境 A：本體毛利差（NT$B；以 FY2027 公式套用 FY2026）", f"D{PB['A']['g0']}*D{PB['A']['pc']}+(D{PB['A']['g0']}+d_brd)*D{PB['A']['brd']}+(D{PB['A']['g0']}+d_gen)*D{PB['A']['gen']}+D{PB['A']['gai']}-a26_sgp")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13
PL.cell(2, 1, "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率（歸屬母公司淨利 ÷ 合併營收）線性收斂到 fade_m（In 頁 J 節），非驅動因子推導")

# ---------------- Units ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — AI 伺服器組裝市場（與廣達模型同口徑）、緯創本體與緯穎份額、GPU 基板（情境 A）。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）；ODM 每櫃價格讀廣達模型"
A_ = PB["A"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
QSH_V = dict(zip(BU, QSH[0])); FSH_V = dict(zip(BU, FSH[0]))
UNITS_ROWS = (
    ("gw", "部署 GW（情境 A）", "GW", lambda y: f"=PL!{FC[y]}{A_['gw']}", "0.0", "AI IT 資本支出 ÷ 每 GW IT 資本支出"),
    ("mku", "AI 伺服器組裝市場（ODM 價）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}", "#,##0.0", "含 ASIC 機架（假設每 GW 價值相同；廣達模型口徑）"),
    ("sh", "緯創本體 AI 系統有效份額（金額口徑）", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "FY2026 以本體營收殘差校準"),
    ("wsh", "緯穎 AI 有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['wsh']}", "0.0%", "緯穎 AI 約九成為 ASIC（AWS Trainium 等）"),
    ("csh", "緯創合併 AI 系統份額（本體＋緯穎）", "%", lambda y: f"={cyc(y)}6+{cyc(y)}7", "0.0%", ""),
    ("qsh", "廣達有效份額（廣達模型 Units，唯讀）", "%", lambda y: QSH_V[y], "0.0%", "來源：" + QSH[1]),
    ("fsh", "鴻海有效份額（鴻海模型 Units，唯讀）", "%", lambda y: FSH_V[y], "0.0%", "來源：" + FSH[1]),
    ("tsh", "鴻海＋廣達＋緯創（含緯穎）合計有效份額", "%", lambda y: f"={cyc(y)}8+{cyc(y)}9+{cyc(y)}10", "0.0%", "其餘為英業達、Dell、Supermicro、ASIC 自有組裝等"),
    ("ais", "緯創本體 AI 系統營收", "US$B", lambda y: f"=PL!{FC[y]}{A_['ais']}/fx", "#,##0.0", "扣除客供"),
    ("rk", "隱含本體出貨櫃數（NVL72 等值）", "千櫃", lambda y: f"=PL!{FC[y]}{A_['rk']}", "#,##0.0", "毛額價值 ÷ ODM 每櫃價格"),
    ("gu", "GPU 顆數（NVIDIA＋AMD）", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['gu']}", "0.00", "tsmc 成品 In 頁"),
    ("bvu", "每顆 GPU 基板金額", "US$／顆", lambda y: f"=PL!{FC[y]}{A_['bvu']}", "#,##0", "FY2026 校準；份額 50% 為 Assumed"),
    ("brd", "GPU 基板與運算板營收", "US$B", lambda y: f"=PL!{FC[y]}{A_['brd']}/fx", "#,##0.00", "顆數 × 份額 × 每顆金額"),
    ("wai", "緯穎 AI 伺服器營收", "US$B", lambda y: f"=PL!{FC[y]}{A_['wai']}/fx", "#,##0.0", ""))
for key, lab, unit, f, fmt, note in UNITS_ROWS:
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
        if key in ("qsh", "fsh"): UN[f"{cyc(y)}{ur}"].font = BLUE
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
assert (UR["sh"], UR["wsh"], UR["csh"], UR["qsh"], UR["fsh"]) == (6, 7, 8, 9, 10), UR
ur += 1
UN.cell(ur, 1, "讀法：有效份額為金額口徑（分母為全部 AI IT 資本支出換算的組裝市場，含 ASIC、HGX 與其他組裝廠），低於櫃數份額。GPU 基板只對應 NVIDIA 與 AMD 的 GPU 顆數；基板份額與每顆金額是 Assumed，FY2026 金額取券商說法。緯穎以 ASIC 機架為主，所以份額跟著 ASIC 部署走。").font = BOLD
UN_NOTE = ur
UN.column_dimensions["A"].width = 52; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 13
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣；EPS 為歸屬母公司）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考"
V["A2"] = "循環位置：緯創不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照廣達、鴻海、NVIDIA；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-11-20 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "#,##0.0"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（財報狗，10-22）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis，09-29）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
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
# 十年 P/E：Goodinfo 年底收盤 ÷ EPS（2017–2025；2016 EPS 未找到）；stockanalysis 年度 P/E（FY2021–25）
PE_GI = [None, "=23.95/1.48", "=19.1/1.76", "=28.35/2.40", "=31.0/3.10", "=29.15/3.76", "=29.4/4.01", "=98.6/4.08", "=104/6.11", "=150.5/9.04"]
PE_SA = [None, None, None, None, None, 7.92, 7.50, 24.42, 17.22, 17.46]
T10 = vr + 2
V.cell(T10, 1, "5. 十年 P/E（2016–2025 年底；兩來源平均，分位排名用；無負值或 >200 需剔除；2016 兩來源皆未找到）").font = BOLD
hdr(V, T10 + 1, ["年底", "兩來源平均 P/E", "Goodinfo（年底收盤 ÷ EPS）", "stockanalysis（年度 P/E）"])
RB0 = T10 + 16
for i, y in enumerate(range(2016, 2026)):
    rr = T10 + 2 + i
    V.cell(rr, 1, str(y))
    has = []
    if PE_GI[i] is not None: V.cell(rr, 3, f"=B{RB0 + 5 + i}").number_format = "0.00"; has.append("C")
    if PE_SA[i] is not None: V.cell(rr, 4, f"=C{RB0 + 5 + i}").number_format = "0.00"; has.append("D")
    if has: V.cell(rr, 2, f"=AVERAGE(C{rr}:D{rr})").number_format = "0.00"
PE10 = f"$B${T10 + 2}:$B${T10 + 11}"
V.cell(T10 + 12, 1, "年數"); V[f"B{T10 + 12}"] = f"=COUNT({PE10})"
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "Goodinfo（年底收盤 ÷ EPS）", "vals": PE_GI, "tag": "Derived（資料商年底收盤與公司 EPS；未還原除息；2016 EPS 未找到）"},
    {"label": "stockanalysis（年度 P/E）", "vals": PE_SA, "tag": "Interested-party（資料商；只有 FY2021–25）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "#,##0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位，兩個來源分別取分位再平均。Goodinfo 有 2017–2025 共 9 年、stockanalysis 只有 FY2021–25；2017–2022 年緯創以筆電代工為主（約 7–16x），2023 年起 AI 伺服器重新定價（17–24x），規則值可能低估 AI 期的合理倍數。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025"
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# 0. 目標價（Andy 2026-10-25 11:28 規格、11:53 修訂：DCF 與 Comparable 各半；列標籤依工作單逐字；B／C／D＝A 順利／B 平平／C 不如預期）
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
V.cell(4, 1, "0. 目標價").font = BOLD
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
# v0.4：0.1 節改為標準版 DCF（FCFF＋WACC）。原 0.1 節占第 5–24 列，新摘要 18 列寫在第 5–22 列，0.2、0.3 節列號不變
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = "DCF — 標準版（v0.4）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py"
DCFW["A2"] = ("口徑：合併（含 100% 緯穎）。EBIT：FY2027–FY2029 取 PL 推導區塊「合併營業利益」；FY2030–FY2032（收斂期只有歸屬母公司淨利）以 FY2029 合併營業利益 × 該年淨利 ÷ FY2029 淨利 推估（營業利益與淨利同比例）。"
              "NOPAT＝EBIT ×（1 − tax_w）。股權價值＝EV＋淨現金與投資 − 非控制權益（緯穎少數股東持股的市值，In 頁 mi_v）。折舊、資本支出、營運資金：近三年合併實績占營收比例（In 頁 J2 節）。")
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!$G{PB[s_]['oi']}*PL!{FC[y]}{PB[s_]['ni']}/PL!$G{PB[s_]['ni']}"
DPATHS = [dict(name=s, label=f"情境 {s}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s] }）", rev={y: f"PL!{FC[y]}{PB[s]['rev']}" for y in FY_X}, rev0=f"PL!{FC[2026]}{PB[s]['rev']}",
              ebit={y: _ebit(s, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="FY2030 起＝FY2029 營業利益 × 淨利 ÷ FY2029 淨利",
              # v0.4.2：stub 期（v0.4.7 起 2026-09-30 → 12-31）落在 FY2026，stub FCFF＝FY2026（PL 錨點欄）FCFF × stub_frac，同 FCFF 定義與近期比例
              stub_fcff=f"(PL!${FC[2026]}${PB[s]['oi']}*(1-tax_w)+PL!${FC[2026]}${PB[s]['rev']}*(fc_da-fc_cx)-fc_wc*(PL!${FC[2026]}${PB[s]['rev']}-PL!${FC[2025]}${PB[s]['rev']}))*stub_frac-(1-stake)*wy_sh*(wy_d{s}-wy_px)") for s in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, title="三情境 FCFF 明細（NT$B；合併；FY2027＝評價日後第一個完整年度）", stub=True,
                      note="淨現金滾到評價日（v0.4.2；v0.4.7 起資產負債表日 2026-09-30）：資產負債表日 2026-09-30 → 評價日 2026-12-31；stub FCFF＝FY2026 錨點欄（PL D 欄）FCFF × stub_frac（NOPAT＋營收 ×（fc_da − fc_cx）− fc_wc × 營收增量），再扣已宣告股利 stub_div")
RD_["end"] = FD.write_checks(DCFW, RD_["end"], px="(px+mi_v/sh_v)", nc_bs="150.661376+6.356657+31.451809-(395.395904+33.029921+31.875683+63.066-13.845972)-(2.169549+9.395974)-mi_v",
                             nc_note="2026-09-30 資產負債表（NT$B；公開資訊觀測站）：現金 150.661＋流動金融資產 6.357＋長期投資 31.452 − 借款（短期 395.396＋應付公司債 33.030＋長期 31.876＋一年內到期 49.220〔2Q26 63.066 − 緯穎可轉債 3Q 轉換帳面 13.846，Derived〕）− 租賃（2.170＋9.396）− 非控制權益（市值，mi_v）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
assert FD.summary_rows(stub=True) <= 20   # 原 0.1 節占 20 列；0.2 節起列號不變
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.00", px="(px+mi_v/sh_v)",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.4；合併口徑，扣緯穎少數股權市值；明細見 DCF 頁；B／C／D＝情境 A／B／C）", beta_note="自算產業 β 重新加槓桿")
V.cell(SDCF["stub"], 1).value = "＋Stub 期 FCFF −（緯穎少數股權的模型價值 − 市值）"
V[f"E{SDCF['stub']}"] = '="資產負債表日 "&bs_date&"；stub_frac "&TEXT(stub_frac,"0.000")&" 年。上一列扣的是緯穎少數股權市值；本列再扣模型價值與市值的差（情境 A／B／C 約 "&TEXT((1-stake)*wy_sh*(wy_dA-wy_px),"#,##0")&"／"&TEXT((1-stake)*wy_sh*(wy_dB-wy_px),"#,##0")&"／"&TEXT((1-stake)*wy_sh*(wy_dC-wy_px),"#,##0")&"），讓少數股權與企業價值裡的 100% 緯穎同一口徑（v0.5）"'
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], tvsh=SDCF["tvsh"], mult=SDCF["mult"], wacc=SDCF["wacc"])
V[f"E{SDCF['dcf']}"] = "Σ 權重 × 情境價值（已推到 12 個月後）；權重見 In 頁"
EPSR, CFR = {}, {}
_E = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
# v0.4.4（第三輪修正）：同業前瞻 P/E 換算到 2026-11-04 收盤（共識 EPS 不變；台股同業＝stockanalysis 統計頁同頁價格 ÷ Forward PE 得前瞻 EPS）
PEERS = [('廣達（Quanta）', '2382.TW', '=252.0/31.865', '2026-11-20', '收盤價 ÷ 2026-12-23 起未來 12 個月每股盈餘 31.865；共識 FY2026 26.73、FY2027 31.98 元（stockanalysis 預估頁，2026-10-12；早於三季財報）；FY 按剩餘天數加權。前版沿用 10 月頁面的前瞻盈餘'),
         ('鴻海（Hon Hai）', '2317.TW', '=210.0/23.031', '2026-11-20', '收盤價 ÷ 2026-12-23 起未來 12 個月每股盈餘 23.031；共識 FY2026 18.61、FY2027 23.13 元（stockanalysis 預估頁，2026-10-12；早於三季財報）；FY 按剩餘天數加權。前版沿用 10 月頁面的前瞻盈餘'),
         ('英業達（Inventec）', '2356.TW', '=39.25/4.3438', '2026-11-20', '收盤價 ÷ 2026-12-23 起未來 12 個月每股盈餘 4.3438；共識 FY2026 3.62、FY2027 4.36 元（stockanalysis 預估頁，2026-10-02；早於三季財報）；FY 按剩餘天數加權。前版沿用 10 月頁面的前瞻盈餘'),
         ('緯穎（Wiwynn；緯創子公司）', '6669.TW', '=1325.0/194.318', '2026-11-20', '收盤價 ÷ 2026-12-23 起未來 12 個月每股盈餘 194.318；共識 FY2026 134.37、FY2027 195.66 元（stockanalysis 預估頁，2026-12-09）；FY 按剩餘天數加權。前版沿用 10 月頁面的前瞻盈餘'),
         ('美超微（Supermicro）', 'SMCI', '=21.65/6.7274', '2026-11-20', '收盤價 ÷ 2026-12-23 起未來 12 個月每股盈餘 6.7274；共識 FY2027（2027 年 6 月止）6.52、FY2028 6.95 美元（stockanalysis 預估頁，2026-12-18；non-GAAP）；FY 按剩餘天數加權。前版沿用 10 月頁面的前瞻盈餘')]
for i, (nm, tk, pe, dt, src) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
assert PEER_LAST == 32
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "伺服器 ODM 同業：廣達、鴻海、英業達、緯穎、美超微（券商常用比較組；不含 A 股）")
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s_}*{_E(s_, 2028)}" for s_ in SC), None, None], "0.00",
     "目標時點 2027-12-31（與 DCF 同一時點）起的未來 12 個月＝FY2028（會計年度＝日曆年）")
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B35", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁（0.5）")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "stockanalysis：17 位分析師平均 268.71（中位數 275、區間 165–400），2026-09-16 擷取")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-11-20 收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝09-29 價格 ÷ 前瞻 P/E（In 頁 cons_feps）")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{T["dcf12"]},"0.0")&"～"&TEXT(B{T["dcf12"]},"0.0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [(lambda e: f"=IF(px/{e}<MIN({PE10}),0,IF(px/{e}>MAX({PE10}),1,PERCENTRANK({PE10},px/{e})))")(_E(s_, 2028)) for s_ in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 5 節兩來源平均；2016 缺）的分位（低於十年最小值記 0%、高於最大值記 100%）；只作檢查，不進目標價")
V.cell(48, 1, "目標價方法")
V["B48"] = ("DCF（v0.4 標準版）：合併無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；"
            "EV 加淨現金與投資、減緯穎少數股權市值 ÷ 股數，以股權成本推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）。β 為自算產業 β（台灣伺服器／ODM 同業 6 家無槓桿 β 中位數，Blume 調整）依緯創 D/E 重新加槓桿，股權成本含台灣國家風險溢酬。FY2027–28 的 EPS 高於法人說法，DCF 偏高估。"
            "Comparable：廣達、鴻海、英業達、緯穎、美超微前瞻 P/E 中位數（不含 A 股）；英業達價格日期為 8 月、緯穎為子公司，同業倍數低（伺服器組裝的低利潤率）。"
            "情境對應：A＝順利（原始顆數）、B＝平平（顆數 ×0.8／0.85）、C＝不如預期（顆數 ×0.6）")
for r_ in (T["dcftp"], 35, 39):
    V[f"B{r_}"].fill = KEY
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 16

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；FY2026 恆等於錨點，份額與本體毛利率在每個案例內依錨點重算）：對 FY2027、FY2028 合併營收、合併毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出與 GPU 顆數 ×0.8", dict(mf="0.8")), ("AI 部署 ×1.2", "×1.2", dict(mf="1.2")),
         ("本體份額流失", "相對值 2027 0.85、2028 0.75、2029 0.70", dict(rel="rel_{y}_lo")), ("本體份額上升", "相對值 1.15", dict(rel="rel_{y}_hi")),
         ("緯穎份額流失", "相對值低值 × ASIC 傾斜（Siliconomics）", dict(wrel="wrel_{y}_lo")), ("緯穎份額上升", "相對值高值 × ASIC 傾斜", dict(wrel="wrel_{y}_hi")),
         ("客供 高", "客供比例 25%／40%／50%", dict(cs="cs_{y}_hi")), ("客供保留毛利 0.7", "客供部分只保留 70% 毛利", dict(keep="keep_lo")),
         ("每 GW 價值 低", "2028–29 每 GW ODM 價值 ×0.85", dict(vpg="vpg_{y}_lo")), ("每 GW 價值 高", "×1.2", dict(vpg="vpg_{y}_hi")),
         ("基板份額 低", "2027 0.8、2028 0.7、2029 0.65", dict(brel="brel_{y}_lo")), ("基板每顆金額 高", "2027 1.4、2028–29 1.5", dict(bv="bv_{y}_hi")),
         ("本體 AI 毛利率差距 −2pt", "基準 −1pt", dict(d="d_ai_lo")), ("緯穎營益率 6.0%", "基準 7.0%", dict(wopm="wopm_lo")), ("緯穎營益率 7.5%", "", dict(wopm="wopm_hi")),
         ("本體淨利係數 0.45", "基準 0.56", dict(snio="snio_lo")), ("本體淨利係數 0.65", "", dict(snio="snio_hi")),
         ("緯穎持股 35%", "基準 37.68%", dict(stake="stake_lo")), ("本體營業費用率 +0.2pt", "營業費用額外 +0.2% × 本體營收", dict(opxa="opx_adj_hi"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0"), ("D", "gm", 2027, "0.00%"), ("E", "eps", 2027, "0.00"),
                           ("G", "rev", 2028, "#,##0"), ("H", "gm", 2028, "0.00%"), ("I", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"F{i}"] = f"=E{i}/E$4-1"; SE[f"J{i}"] = f"=I{i}/I$4-1"
    for c in "FJ": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 40; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "情境 B", "CY2028 顆數 ×0.8、CY2029 ×0.85", PB["B"], "PL!")
put_case(nn + 1, "情境 C", "CY2028–29 顆數 ×0.6", PB["C"], "PL!")
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：FY2027 三情境相同；顆數情境 B、C 的差異從 FY2028 起。緯穎持股比例只影響歸屬母公司淨利（合併營收與毛利率不變）；客供案例同時改變營收與毛利率，EPS 只受保留毛利比例影響。")
SENS_NOTE = nn + 3
# v0.4：目標價參數敏感度改為標準版 DCF 案例（tools/fcff_dcf.py write_sens；舊 tp_r／tp_roe 案例刪除），表格放在案例區塊之後（原位置只有 13 列空間不足）
TPS0 = SE.max_row + 3
SE.cell(nn + 4, 1, f"v0.4：目標價參數表（標準版 DCF）移到本頁第 {TPS0} 列")
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt="#,##0.00", beta_du="beta_du", usd=True,
                     title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPCASES = FD.SENS_CASES
TPS_LAST = _tvs[1]
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 40
for c in "CDEFGHIJ": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、券商估計與櫃數調查。只作事後對照，不為對上數字而調參數。券商多未具名或單一來源；共識 FY2027（付費）未找到"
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
rec("FY2026 營收 vs 共識", "=cons_rev26", pl("rev", 2026), "stockanalysis（7 家，09-16）", "", fmt="#,##0.0")
rec("FY2026 EPS vs 共識", "=cons_eps26", pl("eps", 2026), "stockanalysis（7 家，09-16）", "3Q 營收創高後，共識可能上修")
rec("FY2026 EPS vs 凱基（05-08，2Q 前）", "=k_eps26", pl("eps", 2026), "凱基 2026-05-08", "")
rec("FY2027 EPS vs 法人下限說法（20 元以上）", "=b_eps27", pl("eps", 2027), "旺得富 2026-08-10（未具名）", "")
rec("FY2027 EPS vs 法人樂觀說法中點（23.3–26.4）", "=b_eps27h", pl("eps", 2027), "旺得富 2026-08-10（未具名）", "")
rec("FY2027 EPS vs 凱基（05-08）", "=k_eps27", pl("eps", 2027), "凱基 2026-05-08", "2Q 財報前，偏舊")
rec("FY2027 營收年增（模型）", None, pl("g", 2027), "—", "", fmt="0.0%")
RC.cell(rr_, 1, "B. 緯穎（子公司）vs 凱基緯穎報告").font = BOLD; rr_ += 1
rec("FY2026 緯穎營收 vs 凱基（07-28）", "=kw_rev26", pl("wrev", 2026), "凱基 2026-07-28", "3Q26 緯穎月營收大增，高於凱基", fmt="#,##0.0")
rec("FY2027 緯穎營收 vs 凱基", "=kw_rev27", pl("wrev", 2027), "凱基 2026-07-28", "", fmt="#,##0.0")
rec("FY2027 緯穎淨利 vs 凱基", "=kw_ni27", pl("wni", 2027), "凱基 2026-07-28", "", fmt="#,##0.0")
rec("FY2027 緯穎對歸屬母公司淨利的貢獻比重（模型）", None, pl("wcon", 2027), "—", "持股 37.68% × 緯穎淨利 ÷ 歸屬母公司淨利", fmt="0.0%")
RC.cell(rr_, 1, "C. 櫃數與份額（機制檢查）").font = BOLD; rr_ += 1
rec("FY2026 隱含本體出貨櫃數 vs 凱基 GB＋VR 約 1.5 萬櫃（千櫃）", "=k_racks", pl("rk", 2026), "凱基 2026-05-08", "本體 AI 系統營收為殘差；凱基口徑（L10 是否含 GPU）不明", fmt="#,##0.0")
rec("FY2026 本體有效份額 vs 三家 ODM 中緯創的 NVL72 櫃數份額（百分點）", "=rk_sh", lambda s: f"=PL!D{PB[s]['sh0']}", "經濟日報 2026-09-10（美系券商）", "口徑不同：本模型分母為全部 AI 組裝市場", fmt="0.0%", pt=True)
rec("8 月調查年化櫃數（2,300–2,400 × 12；千櫃）vs 隱含本體櫃數", "=2.35*12", pl("rk", 2026), "經濟日報 2026-09-10", "調查可能含緯穎或運算托盤口徑", fmt="#,##0.0")
rec("FY2026 GPU 基板營收 vs 凱基「超過千億」（NT$B）", 100, pl("brd", 2026), "凱基 2026-05-08", "校準值（brd_26 取 110）", fmt="#,##0.0")
rec("FY2026 本體一般伺服器與交換器 vs 凱基交換器 160–180 億（NT$B）", 17, pl("gen", 2026), "凱基 2026-05-08", "本模型含一般伺服器（Assumed）", fmt="#,##0.0")
RC.cell(rr_, 1, "D. 合併與歸母").font = BOLD; rr_ += 1
rec("FY2026 非控制權益 ÷ 合併淨利", None, lambda s: f"=PL!D{PB[s]['nci']}/PL!D{PB[s]['cni']}", "—", "合併淨利約四成歸緯穎的少數股東", fmt="0.0%")
rec("FY2027 緯穎 ÷ 合併營收", None, pl("wshr", 2027), "—", "", fmt="0.0%")
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E24", "—", "", fmt="0.00")
RC.cell(rr_, 1, "E. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60
RECON_LAST = rr_ - 1

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文只經法說摘要與新聞轉述，原始簡報待人工複核；券商與資料商皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("公司（摘要）：鉅亨 2Q26 法說（2Q26 營收、毛利率、營益率、淨利、EPS；AI 伺服器展望、L10／L11、交換器、GDR）", CNY2Q),
        ("公司（摘要）：優分析 2Q26 法說（1H26 營收、毛利率、營益率、淨利 244.58 億、EPS 7.78；資本支出）", UAN2Q),
        ("公司（摘要）：優分析 2025 財報（FY2025 營收 2.19 兆、毛利率 6.13%、營益率 3.59%、淨利 274.08 億、EPS 9.04）", UAN25),
        ("公司：月營收公告（TechNews 7 月）", TN07), ("公司：月營收公告（TechNews 8 月）", TN08), ("公司：月營收公告（TechNews 9 月）", TN09),
        ("公司（摘要）：優分析 2026-10-08（3Q26 約 1.15 兆、4Q 展望）", UAN09),
        ("緯穎（摘要）：富果 4Q25 法說（FY2025 營收、毛利、營業利益、淨利、AI 占比、2026 展望）", FUGW),
        ("緯穎（摘要）：優分析 2Q26 財報（1H26、2Q26 營收、毛利率、營益率、淨利）", UANW2Q),
        ("緯穎：月營收公告（TechNews 9 月；前 9 月 9,892.78 億）", TNW09),
        ("券商：凱基緯創報告 2026-05-08（2026–27 EPS、伺服器占比、零組件、櫃數、交換器）", KGI05),
        ("券商：凱基緯穎報告 2026-07-28（緯穎 2025A–2027F、緯創持股 37.68%）", KGIW),
        ("資料商：CMoney 2024-08-01（緯創持有緯穎 42.66%）", CM2024),
        ("媒體：財報狗 GDR 新聞（2.5 億股、NT$186.24、稀釋 7.29%）", SD_GDR),
        ("券商：經濟日報 2026-09-10（美系券商 NVL72 櫃數調查）", UDN0910),
        ("券商：旺得富 2026-08-10（法人 2026–27 EPS、目標價）", WR0810), ("券商：工商時報 2026-08-05（本國投顧目標價 300）", CTEE0805),
        ("價格：Yahoo Finance 日線收盤 2026-11-20（現價、同業報價、緯穎股價、緯軟股價；工作單 px1120；v0.4.8 為 2026-11-13 收盤）", "https://finance.yahoo.com/quote/3231.TW/history/"), ("資料商：財報狗（10-22 收盤 190〔v0.4.3 現價〕、近 12 月 P/E）", SD), ("資料商：stockanalysis 報價頁（前瞻 P/E、股數）", SA_Q),
        ("資料商：stockanalysis 預估頁（共識營收、EPS、目標價）", SA_F), ("資料商：stockanalysis 財報與比率頁（FY2021–25 損益、ROE、P/E）", SA_FIN),
        ("資料商：stockanalysis 比率頁", SA_R), ("資料商：Goodinfo 歷年經營績效（年底收盤、EPS、ROE）", GI),
        ("同業前瞻 P/E：stockanalysis（廣達、鴻海、英業達、緯穎、美超微各報價頁）", "https://stockanalysis.com/quote/tpe/2382/；https://stockanalysis.com/quote/tpe/2317/；https://stockanalysis.com/quote/tpe/2356/；https://stockanalysis.com/quote/tpe/6669/；https://stockanalysis.com/stocks/smci/"),
        ("市場層：markets/network、markets/chip_bridge、tsmc、quanta、foxconn 成品（本 repo，唯讀）", f"{rel(NET_F)}；{rel(BR_F)}；{rel(TSMC_F)}；{rel(QU_F)}；{rel(FX_F)}"),
        ("待補（人工）：3Q26 法說簡報原文；9-30 一年內到期長期負債（MOPS 摘要未單列）；緯創本體 AI 系統、GPU 基板、一般伺服器的金額（公司未揭露）；非控制權益金額；業外與稅前利益；客供比例的量化；2016 EPS；共識 FY2027（付費）；前瞻 P/E 十年歷史（Bloomberg）", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("緯創資通（3231）收支與估值模型 v0.1.1（AI 半導體 Project：伺服器組裝次產業，樣板＝quanta/）　2026-10-25", True),
 ("版本：v0.3（2026-11-05：CF23 乙〔Andy 2026-11-05 15:24〕——緯穎 AI 有效份額相對值改讀 Siliconomics〔asm_wyrel × SIF_AsmWyTilt，與緯穎模型同口徑〕，緯穎客供比例與保留毛利讀緯穎模型；原為本模型自訂 1.0／1.0／0.95 且未扣客供）。v0.1.1（2026-10-25：補上檔空間級距、投資建議、重點觀察（數值不變））。v0.1（初版）。伺服器組裝次產業第三家（廣達、鴻海之後）；AI 伺服器組裝市場、ODM 每櫃價格、客供比例讀廣達模型（規則第 13 條）。另加 GPU 基板驅動（讀 tsmc 成品顆數），並把子公司緯穎拆開以區分合併與歸母口徑。", False),
 ("模型命題：緯創的合併營收＝本體 AI 系統（部署 GW × 每 GW 架數 × 每櫃價格 × 份額 ×（1 − 客供））＋GPU 基板與運算板（GPU 顆數 × 每顆基板金額 × 份額）＋一般伺服器與非伺服器＋子公司緯穎（ASIC 機架為主）。緯穎占合併營收約三分之一、營益率約為本體的三倍，但緯創只持有 37.68%，合併淨利約四成歸少數股東；EPS 看歸屬母公司淨利＝本體淨利＋37.68% × 緯穎淨利。", False),
 ("核心問題：本體約 2% 的營益率能不能隨 AI 系統與基板放量撐住，以及緯穎的成長有多少真正流到緯創股東；約 9–10 倍前瞻 P/E 隱含什麼路徑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣；整櫃價格與市場以美元計、以匯率換算。口徑：營收、毛利、營業利益為合併（含緯穎）；淨利與 EPS 為歸屬母公司。v0.4.7 起 FY2026 錨點滾入 1–3Q26 財報（公開資訊觀測站），資產負債表日 2026-09-30。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("本體 AI 系統：markets/network 的 AI IT 資本支出 × 情境顆數係數 ÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 每 GW 架數 × ODM 每櫃價格（廣達模型）＝組裝市場；× 本體有效份額（FY2026 以本體營收殘差校準）× 份額相對值（Assumed）×（1 − 客供比例，廣達模型）。", False),
 ("GPU 基板與運算板：tsmc 成品的 NVIDIA＋AMD GPU 顆數 × 緯創基板份額（Assumed）× 每顆基板金額（FY2026 以券商「AI 伺服器零組件超過千億」校準，之後 × 金額指數，Assumed）。緯穎：AI＝組裝市場 × 緯穎 AI 份額（FY2026 以緯穎 AI 占比略高於五成校準）；非 AI 以成長率推。", False),
 ("損益：本體毛利＝各部門營收 × 毛利率（非伺服器毛利率 FY2026 校準，AI 系統、基板、一般伺服器加減差距，Assumed），營業費用彈性 phi，本體淨利＝本體營業利益 × 淨利係數；緯穎營業利益＝營收 × 營益率、淨利＝營業利益 × 係數。合併淨利＝本體＋緯穎；非控制權益＝（1 − 持股）× 緯穎淨利；歸屬母公司淨利＝合併淨利 − 非控制權益。", False),
 ("校準：FY2026 ＝ 1–3Q26 財報實績（公司與緯穎，公開資訊觀測站）＋4Q26 假設（季增、利潤率）。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，三情境權重 0.3／0.5／0.2）＋0.5 × Comparable 目標價（廣達、鴻海、英業達、緯穎、美超微前瞻 P/E 中位數 × 12 個月後前瞻 EPS；不含 A 股）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。情境對應：A＝順利、B＝平平、C＝不如預期（即顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。十年平均淨利率未找到，C 用 FY2029 × 0.8、B 用 FY2029 × 0.9（Assumed）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司原文只經法說摘要與新聞；券商多未具名或單一來源。", False),
 ("", False),
 ("已知限制：(1) 本體 AI 系統、GPU 基板、一般伺服器的金額公司都沒有揭露，AI 系統是殘差，基板取單一券商說法；(2) 緯穎持股只有單一近期來源（凱基 37.68%），FY2025 用 40%（Assumed）拆分，非控制權益金額未找到；(3) 集團內交易（緯創與緯穎互供）假設為 0；(4) 客供比例、份額相對值、基板份額與每顆金額是 Assumed；(5) 業外與稅前利益未找到，以淨利 ÷ 營業利益係數涵蓋；(6) 十年 P/E 只有 2017–2025（Goodinfo）與 2021–25（stockanalysis），2016 缺；(7) 3Q26 財報已滾入（v0.4.7）；9-30 一年內到期長期負債為推估（2Q26 值扣緯穎可轉債 3Q 轉換帳面）；R4 產業部署路徑未建。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ================= v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（工作單；Andy 2026-10-25 14:00、14:17） =================
# 全部放在 Val、README 現有最後一列之後，不位移既有儲存格
OBS = [
       "目標價 NT$355.1（DCF 397.0、Comparable 313.3 各半），比現價 190（2026-10-22）高 86.9%，級距大於 50%；Comparable 單獨為 64.9%。主因是 EPS 不是倍數：本模型 12 個月後前瞻 EPS 27.56 比共識前瞻 EPS 18.68 高 47.5%（兩者期間差約一年；FY2027 EPS 27.58 也比法人樂觀說法中點 24.85 高 11.0%），同業（廣達、鴻海、英業達、緯穎、美超微）前瞻 P/E 中位數 11.4 倍與現價隱含 10.2 倍相近；DCF（ROE 20.2%）比 Comparable 高 26.7%，再把目標價往上拉。",
       "獲利的兩個槓桿是本體淨利係數與緯穎（持股 37.68%）：本體淨利係數 0.45（基準 0.56）時 FY2027 EPS −11.1%，緯穎營益率 6.0%（基準 6.5%）時 −6.7%，僅次於 AI 部署 ±17.2%。3Q26 財報（v0.4.7 已滾入）本體營益率 2.27%、本體淨利係數約 0.59。",
       "情境分歧從 FY2028 起：FY2028 EPS A／B／C＝33.13／26.96／20.64（B、C 比 A 低 18.6%、37.7%）；現價只有 FY2027 EPS 的 6.9 倍，情境 C 的 FY2028 也只有 9.2 倍，低於十年 P/E 中位數 14.5 倍。"
      ]   # 重點觀察（與 README.md 相同文字；數字取自重算後的 xlsx）
_U = f"B{T['upw']}"
GR = V.max_row + 3
V.cell(GR - 1, 1, "0.4 上檔空間級距與投資建議（v0.1.1 新增；放在本頁最後以免位移既有儲存格；依「上檔空間：加權目標價」第 " + str(T["upw"]) + " 列）").font = BOLD
tset(GR, "grade", "上檔空間級距", [f'=IF({_U}>0.5,"大於 50%",IF({_U}>0.25,"25%–50%",IF({_U}>=0,"0%–25%",IF({_U}>=-0.25,"0%～−25%",IF({_U}>=-0.5,"−25%～−50%","小於 −50%")))))', None, None], "General",
     "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）；負值區間同樣重要")
tset(GR + 1, "rec", "投資建議", [f'=IF({_U}>0.5,"強力買進",IF({_U}>0.25,"買進",IF({_U}>=-0.25,"中立",IF({_U}>=-0.5,"放空","強力放空"))))', None, None], "General",
     "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（剛好 +25% 為中立、+50% 為買進、−25% 為中立、−50% 為放空）")
rn = RD.max_row + 1
RD.cell(rn, 1, f'="投資建議："&Val!B{GR + 1}&"（依上檔空間固定規則）"').font = BOLD
OBS_ROW = rn + 1
for i_, t_ in enumerate(OBS, 1):
    RD.cell(rn + i_, 1, f"重點觀察 {i_}：" + t_)

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "wistron")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.3", "2026-11-05")  # v0.3：CF23 乙（緯穎份額與客供改以緯穎模型為單一來源）；v0.2.1：In 頁版面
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
WTA_SENS = _wta_sens({2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}, '情境 B；AI IT 資本支出（→ 整櫃組裝市場）與 GPU 顆數（→ 基板）CY2027 起 × wta_27／28／29', '做法：引擎 AI 部署係數 mf（乘在 AI IT 資本支出與 GPU 顆數兩列）改為年別 dict（wta_27／28／29）；FY2026 不乘；緯穎子公司段沿用引擎既有讀法。FY2030–32 沿用引擎延伸表的收斂法。目標價：Sens 目標價表只有 DCF 參數案例，本案例不重算目標價。')
# ================= v0.4（2026-11-05）：展示層改為個股 HTML 版面規格 v1.0（與標準版 DCF 同一版；docs/plan/個股HTML版面規格.md） =================
# README 頁最後新增「展示層」「命題回覆」「HTML 輔助列」「本版要點」四段（數字全由公式帶出）；原 README 各列保留（下游可能讀）。
def _lab(ws, prefix, start=1):
    for r_ in range(start, ws.max_row + 1):
        v_ = ws.cell(r_, 1).value
        if isinstance(v_, str) and v_.strip().startswith(prefix.strip()): return r_
    raise KeyError((ws.title, prefix))
def _in(k, c="D"):
    for r_ in range(4, IN.max_row + 1):
        if IN.cell(r_, 1).value == k: return f"In!{c}{r_}"
    raise KeyError(k)
_v = lambda p, c="B": f"Val!{c}{_lab(V, p)}"
_s = lambda p, c: f"Sens!{c}{_lab(SE, p)}"
_r = lambda p, c: f"Recon!{c}{_lab(RC, p)}"
_pa, _pb, _pc = PB["A"], PB["B"], PB["C"]
TPW, DCF, CMP, PX, UP, REC = _v("目標價（DCF 與 Comparable 加權）"), _v("DCF 目標價（情境加權）"), _v("Comparable 目標價（相對倍數調整後）"), _v("現價（"), _v("上檔空間：加權目標價"), _v("投資建議")
FEPS, MED, CONS = _v("12 個月後的前瞻 EPS"), _v("同業前瞻 P/E 中位數"), _v("市場共識目標價")
NTM, COEF, CMP0, UPC0 = _v("未來 12 月 EPS（模型 B）"), _v("相對倍數調整係數"), _v("Comparable 目標價（市場主流同業法）"), _v("上檔空間：Comparable 目標價")
PE12 = _v("  現價 ÷ 未來 12 月 EPS")
D12 = lambda c: _v("DCF 情境價值推到 12 個月後", c)
_SG = '"+0.0%;-0.0%"'
_e1, _e2, _m = f"({NTM}/cons_feps)", f"({FEPS}/{NTM})", f"({MED}*{COEF}/({PX}/cons_feps))"
_wd, _wc = f"tp_w_dcf*({DCF}-{PX})/({TPW}-{PX})", f"(1-tp_w_dcf)*({CMP}-{PX})/({TPW}-{PX})"
_le = f"(LN({_e1})+LN({_e2}))/LN({CMP}/{PX})"
_main = f'IF(ABS({_wd}-{_wc})<0.1,"由 DCF 與 Comparable 各貢獻約一半",IF({_wd}>{_wc},"主要來自 DCF","主要來自 Comparable"))'
RD["A1"] = RD["A1"].value + "；v0.4（2026-11-05）：README 新增展示層、命題回覆與本版要點各段，HTML 改用個股版面規格 v1.0；模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、In 頁 J2 節、Sens 目標價參數；非控制權益以緯穎少數股權市值扣除），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；v0.4.1（2026-11-05）β 改為自算產業 β（TW 伺服器／ODM 同業中位數，Blume 調整；Andy 2026-11-05 22:55），評價日 2026-12-31 不變，其他模型參數不變；v0.4.2（2026-11-05）第二輪修正：換用共用模組 tools/fcff_dcf.py v2（淨現金由資產負債表日 2026-06-30 滾到評價日、β 敏感度改 β_u ± 0.3、新增 Sens「美元口徑折現」、非控制權益維持市值（緯穎少數股權，v0.4 起）。期間股利更正）；v0.4.3（2026-11-06）第三輪修正：緯軟少數股權市值與其他子公司帳面、資本結構 E 含非控制權益市值、來源網址修復、README 舊文、stub 與 Sens 列名、情境驅動對照"
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.4 新增，原 A3、A4、重點觀察各列保留）").font = BOLD; r += 1
RD.cell(r, 1, "命題：緯創的合併營收＝本體 AI 系統（整櫃組裝）＋GPU 基板與運算板＋一般伺服器與非伺服器＋子公司緯穎（ASIC 機架為主）。要回答的是本體約 2% 的營益率能不能隨 AI 放量撐住、緯穎的成長有多少真正流到緯創股東，以及現價是否低估這條路徑。"); r += 1
RD.cell(r, 1, "命題 1｜本體 AI 系統與 GPU 基板跟著部署量成長：本體 AI 系統營收＝部署 GW（上游網通模型的 AI IT 資本支出 ÷ 每 GW IT 資本支出）× 每 GW 整櫃價值（讀廣達模型）× 本體有效份額 ×（1 − 客供比例）；GPU 基板＝GPU 顆數（讀台積電模型）× 基板份額 × 每顆基板金額。"); r += 1
RD.cell(r, 1, f'="命題 2｜緯穎的成長只有部分流到緯創股東：緯穎併入合併營收與營業利益，但歸屬母公司淨利只計持股 "&TEXT(stake,"0.00%")&"（假設沿用凱基 2026-07 揭露值）；本體淨利 ÷ 本體營業利益約 "&TEXT(snio,"0.00")&"。"'); r += 1
RD.cell(r, 1, f'="命題 3｜現價隱含的路徑偏保守：現價只有本模型目前未來 12 個月 EPS 的 "&TEXT({PE12},"0.0")&" 倍；若模型的盈餘路徑成立，每股價值應高於現價。"'); r += 1
RD.cell(r, 1, f'="重點 1｜目標價比現價高 "&TEXT({UP},"0%")&"，上檔"&{_main}&"：加權目標價每股約 "&TEXT({TPW},"0.0")&" 元（DCF "&TEXT({DCF},"0.0")&"、相對倍數調整後的 Comparable "&TEXT({CMP},"0.0")&"，權重 "&TEXT(tp_w_dcf,"0%")&"／"&TEXT(1-tp_w_dcf,"0%")&"），比現價 "&TEXT({PX},"0")&" 元高 "&TEXT({UP},"0.0%")&"，投資建議"&{REC}&"。加權上檔約 "&TEXT({TPW}-{PX},"0.0")&" 元中，DCF 貢獻 "&TEXT({_wd},"0%")&"、Comparable 貢獻 "&TEXT({_wc},"0%")&"。Comparable 比現價高 "&TEXT({CMP}/{PX}-1,"0%")&"，可拆成三個因素：同一期間（目前的未來 12 個月）本模型 EPS "&TEXT({NTM},"0.00")&" 元比共識前瞻 EPS "&TEXT(cons_feps,"0.00")&" 元高 "&TEXT({_e1}-1,"0%")&"；到約一年後的未來 12 個月再成長 "&TEXT({_e2}-1,"0%")&"（"&TEXT({FEPS},"0.00")&" 元）；目標倍數 "&TEXT({MED}*{COEF},"0.0")&" 倍（同業前瞻本益比中位數 "&TEXT({MED},"0.0")&" 倍 × 相對倍數調整 "&TEXT({COEF},"0.00")&"）比現價對共識前瞻 EPS 的 "&TEXT({PX}/cons_feps,"0.0")&" 倍"&IF(ABS({_m}-1)<0.005,"相近",IF({_m}>=1,"高 ","低 ")&TEXT(ABS({_m}-1),"0%"))&"。盈餘因素（前兩項）約占 Comparable 上檔的 "&TEXT({_le},"0%")&"、倍數因素約占 "&TEXT(1-{_le},"0%")&"（對數拆解）。只看市場主流同業法（不做相對倍數調整）的 Comparable 為 "&TEXT({CMP0},"0.0")&" 元、上檔 "&TEXT({UPC0},"0%")&"。"'); r += 1
RD.cell(r, 1, f'="重點 2｜獲利的槓桿是本體淨利係數與緯穎：FY2027 EPS "&TEXT(PL!E{_pa["eps"]},"0.00")&" 元（三情境相同），其中緯穎貢獻歸屬母公司淨利的 "&TEXT(PL!E{_pa["wcon"]},"0%")&"。敏感度測試（以情境 A 為基準）：本體淨利係數改為 "&TEXT({_in("snio")},"0.00")&" 時 FY2027 EPS 變動 "&TEXT({_s("本體淨利係數 0.45", "F")},{_SG})&"；緯穎營益率降到 "&TEXT({_in("wopm")},"0.0%")&" 時 "&TEXT({_s("緯穎營益率 6.0%", "F")},{_SG})&"；緯穎持股降到 "&TEXT({_in("stake")},"0%")&" 時 "&TEXT({_s("緯穎持股 35%", "F")},{_SG})&"；AI 部署量 ×0.8 時 "&TEXT({_s("AI 部署 ×0.8", "F")},{_SG})&"。第三季財報已滾入（v0.4.7）：3Q26 本體營益率 2.27%、本體淨利係數約 0.59，皆略高於 4Q26 假設。"'); r += 1
RD.cell(r, 1, f'="重點 3｜三情境從 FY2028 才分開：FY2028 EPS 樂觀、基準、保守約 "&TEXT(PL!F{_pa["eps"]},"0.00")&"、"&TEXT(PL!F{_pb["eps"]},"0.00")&"、"&TEXT(PL!F{_pc["eps"]},"0.00")&" 元；FY2027 EPS 比法人下限說法高 "&TEXT({_r("FY2027 EPS vs 法人下限說法", "D")},"0%")&"、比樂觀說法中點高 "&TEXT({_r("FY2027 EPS vs 法人樂觀說法中點", "D")},"0%")&"。要追蹤的是本體份額：敏感度測試（以情境 A 為基準）中本體份額相對值 2028 年降到 "&TEXT({_in("rel_28")},"0.00")&" 時 FY2028 EPS 變動 "&TEXT({_s("本體份額流失", "J")},{_SG})&"、緯穎份額流失時 "&TEXT({_s("緯穎份額流失", "J")},{_SG})&"。"'); r += 1
_sv = lambda p, c: f"Sens!{c}{_lab(SE, p, TPS0)}"
RD.cell(r, 1, f'="重點 4｜v0.4 起 DCF 改為標準版（合併無槓桿自由現金流折現），DCF 目標價為 "&TEXT({DCF},"0.0")&" 元（舊法為股東現金流、折現率 10%；新舊對照見本版要點）。合併企業價值含 100% 緯穎，所以扣除非控制權益 "&TEXT(mi_v*10,"#,##0")&" 億元（緯穎少數股東持股市值 "&TEXT((1-stake)*wy_px*wy_sh*10,"#,##0")&" 億元＋緯軟少數股權市值 "&TEXT((1-ws_hold)*ws_sh*ws_px*10,"#,##0")&" 億元＋其他子公司帳面差額；帳面非控制權益 "&TEXT(116.665051*10,"#,##0")&" 億元〔9-30〕遠低於此）。WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&"＋國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為自算產業 β（台灣伺服器／ODM 同業 6 家無槓桿 β 中位數，Blume 調整）依緯創合併債務 ÷（緯創市值＋非控制權益市值）重新加槓桿，負債比高使 β 偏高；ERP 5% 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"。營運資金約占營收增量 "&TEXT(fc_wc,"0%")&"：FY2027 營運資金增加 "&TEXT(DCF!C{RD_["paths"]["B"]["dwc"]}*10,"#,##0")&" 億元，無槓桿自由現金流 "&TEXT(DCF!C{RD_["paths"]["B"]["fcff"]}*10,"#,##0")&" 億元。DCF 三情境（推到 12 個月後）"&TEXT({D12("B")},"0.0")&"／"&TEXT({D12("C")},"0.0")&"／"&TEXT({D12("D")},"0.0")&" 元，"&IF({DCF}<{PX},"情境加權低於現價","情境加權高於現價")&"；終值現值占情境 B 企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、情境 A "&TEXT(Val!B{SDCF["tvsh"]},"0%")&IF(Val!B{SDCF["tvsh"]}>0.8,"（超過 80%）","")&"。敏感度（以情境加權目標價為基準）：WACC −1pt／＋1pt 時 "&TEXT({_sv("WACC ±1pt", "D")},{_SG})&"／"&TEXT({_sv("WACC ±1pt", "F")},{_SG})&"；β 改用敏感度低值 "&TEXT(beta_lo,"0.00")&"／高值 "&TEXT(beta_hi,"0.00")&"（產業無槓桿 β "&TEXT(beta_u,"0.000")&" ∓ "&TEXT(beta_du,"0.0")&" 各自重新加槓桿）時 "&TEXT({_sv("β 低／高", "D")},{_SG})&"／"&TEXT({_sv("β 低／高", "F")},{_SG})&"。"'); r += 1
_tvs3 = [f"Val!{c}{SDCF['tvsh']}" for c in "BCD"]
_tvflag = "&".join(f'IF({t}>0.8,"情境 {n}（{l}）"&TEXT({t},"0%")&"；","")' for t, n, l in zip(_tvs3, "ABC", ("順利", "平平", "不如預期")))
_usd = _sv("美元口徑折現", "C"); _usdp = _sv("美元口徑折現", "D")
RD.cell(r, 1, f'="重點 5｜淨現金滾到評價日、美元口徑與終值占比：資產負債表為 "&bs_date&"（第三季財報，公開資訊觀測站），淨現金與投資 "&TEXT(dcf_nc*10,"#,##0")&" 億元，加上 2026 第四季的無槓桿自由現金流（FY2026 錨點全年值 × "&TEXT(stub_frac,"0.000")&" 年）"&TEXT(Val!C{SDCF["stub"]}*10,"#,##0")&" 億元、扣除已宣告股利 "&TEXT(stub_div*10,"#,##0")&" 億元（緯創 2026-08-06、緯穎 2026-07-17 發放的現金股利已在 9-30 前付出，不再扣），滾到評價日為 "&TEXT(Val!C{SDCF["ncr"]}*10,"#,##0")&" 億元。基準折現用新台幣利率＋固定匯率；敏感度案例「美元口徑折現」（rf 改美國 10 年期 "&TEXT(rf_us,"0.00%")&"＋國家風險溢酬 "&TEXT(crp,"0.00%")&"、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")，現金流與匯率不變）時加權目標價為 "&TEXT({_usd},"0")&" 元（相對基準 "&TEXT({_usdp},{_SG})&"）。"&IF(MAX({",".join(_tvs3)})>0.8,"終值占比標示（終值現值占企業價值）："&{_tvflag}&"超過 80%，這些情境的價值主要取決於永續期假設（g、RONIC＝WACC）。","三情境終值現值占企業價值都未超過 80%。")'); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答展示層的三個命題）").font = BOLD; r += 1
RD.cell(r, 1, f'="本體 AI 系統與 GPU 基板能跟著部署量成長嗎？答：能，但 FY2028 起放慢。部署 GW 由 2026 年約 "&TEXT(Units!C{UR["gw"]},"0.0")&" GW 增到 2027 年約 "&TEXT(Units!D{UR["gw"]},"0.0")&" GW，本體 AI 系統營收由 "&TEXT(PL!D{_pa["ais"]}*10,"#,##0")&" 億元增到 "&TEXT(PL!E{_pa["ais"]}*10,"#,##0")&" 億元、GPU 基板由 "&TEXT(PL!D{_pa["brd"]}*10,"#,##0")&" 億元增到 "&TEXT(PL!E{_pa["brd"]}*10,"#,##0")&" 億元，帶動 FY2027 合併營收年增 "&TEXT(PL!E{_pa["g"]},"0%")&"。2028 年起本體份額相對值假設降到 "&TEXT(rel_28,"0.00")&"、客供比例升到 "&TEXT(cs_28,"0%")&"（皆為假設），FY2028 合併營收年增樂觀、基準、保守為 "&TEXT(PL!F{_pa["g"]},"0.0%")&"、"&TEXT(PL!F{_pb["g"]},"0.0%")&"、"&TEXT(PL!F{_pc["g"]},"0.0%")&"。"'); r += 1
RD.cell(r, 1, f'="緯穎的成長有多少流到緯創股東？答：只有持股比例那一部分。緯穎占 FY2027 合併營收 "&TEXT(PL!E{_pa["wshr"]},"0%")&"，但歸屬母公司淨利只計持股 "&TEXT(stake,"0.00%")&"（假設），緯穎貢獻占 FY2027 歸屬母公司淨利 "&TEXT(PL!E{_pa["wcon"]},"0%")&"；非控制權益約占合併淨利的 "&TEXT(PL!E{_pa["nci"]}/PL!E{_pa["cni"]},"0%")&"。本體營益率 FY2027 "&TEXT(PL!E{_pa["soim"]},"0.0%")&"、淨利係數 "&TEXT(snio,"0.00")&"（假設沿用 FY2025–1H26 實績）。DCF 也照這個口徑：合併企業價值扣除緯穎少數股權市值。"'); r += 1
RD.cell(r, 1, f'="現價隱含的路徑是否偏保守、每股值多少？答："&IF({DCF}<{PX},"看估值方法：Comparable 認為現價偏低，標準版 DCF 認為現價偏高。","偏保守。")&"現價 "&TEXT({PX},"0")&" 元只有本模型目前未來 12 個月 EPS 的 "&TEXT({PE12},"0.0")&" 倍、共識前瞻 EPS 的 "&TEXT({PX}/cons_feps,"0.0")&" 倍。每股約 "&TEXT({TPW},"0.0")&" 元（DCF "&TEXT({DCF},"0.0")&"、相對倍數調整後的 Comparable "&TEXT({CMP},"0.0")&"；只看市場主流同業法為 "&TEXT({CMP0},"0.0")&"），比現價高 "&TEXT({UP},"0.0%")&"，投資建議"&{REC}&"；DCF 三情境價值（推到 12 個月後）樂觀、基準、保守約 "&TEXT({D12("B")},"0.0")&"、"&TEXT({D12("C")},"0.0")&"、"&TEXT({D12("D")},"0.0")&" 元，"&IF(MIN({D12("B")},{D12("C")},{D12("D")})>{PX},"都高於現價",IF(MAX({D12("B")},{D12("C")},{D12("D")})<{PX},"都低於現價","並非都高於現價"))&"。"&IF({DCF}<{CMP},"DCF 低主要因為扣除緯穎少數股權市值與 β 偏高（皆見重點 4）。","DCF 已扣除緯穎少數股權市值（見重點 4）。")&"市場共識目標價 "&TEXT({CONS},"0.0")&" 元，本模型加權目標價與它相差 "&TEXT({TPW}/{CONS}-1,{_SG})&"。前提：本模型 EPS 高於共識（同一期間的未來 12 個月 EPS 比共識前瞻 EPS 高 "&TEXT({_e1}-1,"0%")&"），上檔主要來自盈餘路徑而非倍數；若 EPS 回到共識水準，目標價會明顯下修。"'); r += 1
r += 1
RD.cell(r, 1, "HTML 輔助列（只供 HTML 抽數，不是模型輸出；B 欄為公式）").font = BOLD; r += 1
RD.cell(r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(r, 2, f"={CMP}/{PX}-1").number_format = "0.0%"; r += 1
RD.cell(r, 1, f'="估值說明：加權目標價＝DCF 目標價 × "&TEXT(tp_w_dcf,"0%")&"＋Comparable 目標價（相對倍數調整後）× "&TEXT(1-tp_w_dcf,"0%")&"，投資建議依它的上檔空間判定。DCF 為標準版：合併無槓桿自由現金流（稅後營業利益＋折舊 − 資本支出 − 營運資金增加）以 WACC "&TEXT(wacc,"0.0%")&" 折現，終值用永續成長率 "&TEXT(g_tv,"0.00%")&"、新投資報酬率＝WACC，企業價值加淨現金與投資、減緯穎少數股權市值（資產負債表日的淨現金加 stub 期無槓桿自由現金流、扣已宣告股利，滾到評價日）後除以股數，三情境價值以股權成本推到 12 個月後並扣除期間股利，再依情境權重加權；Comparable＝同業前瞻本益比中位數 × 本公司長期相對同業的倍數比 × 約一年後的未來 12 個月 EPS（情境加權）。十年本益比規則值是舊法，只作參考，不進目標價。"'); r += 1
r += 1
RD.cell(r, 1, "本版要點（版本沿革；HTML 附錄用）").font = BOLD; r += 1
RD.cell(r, 1, 'v0.4.5：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守'); r += 1   # 版本沿革固定文字（工作單 px1105）
RD.cell(r, 1, 'v0.4.4（2026-11-06）：第三輪修正（現價統一 2026-11-04）。現價 190（2026-10-22） → 176.0（Yahoo Finance 日線收盤 2026-11-04）；Comparable 同業前瞻 P/E 換算到 11-04 收盤（共識 EPS 不變），同業中位數 11.37 → 11.14；上市子公司緯穎（6669）1,840 → 1,785、緯軟（4953）125.5 → 119（11-04 收盤），非控制權益（市值口徑）645.94 → 626.48 NT$B。DCF 目標價 452.1 → 455.5、Comparable 目標價（相對倍數調整後）308.8 → 302.5、加權目標價 380.5 → 379.0、上檔空間 +100.3% → +115.3%、投資建議 強力買進 → 強力買進。'); r += 1   # 舊版沿革固定文字（第三輪修正第 37 點）：v0.4.4 成品的計算結果
RD.cell(r, 1, 'v0.4.3（2026-11-06）：第三輪修正。(1) 非控制權益：緯穎少數股權市值之外，另加緯軟（4953）少數股權市值（2026-10-22 收盤，同 px）與其他子公司帳面差額（下限 0）；資本結構 E＝母公司市值＋非控制權益市值（WACC 權重與 β 重新加槓桿）。(2) In 頁來源網址殘缺修復（網址整段比對）。(3) README 舊 DCF 說明與舊重點觀察 1 更新；重點 1 倍數比較改寫相近；命題回覆補本模型 EPS 高於共識的前提。(4) stub 列名改含 stub 期會計年度（FY2026）FCFF × stub_frac；Sens 永續成長率列名改 g −1pt／上限 rf；情境驅動對照收斂法列名中性化與百分比格式。加權目標價 363.48 → 380.49、上檔空間 +91.3% → +100.3%、投資建議 強力買進 → 強力買進。'); r += 1   # 舊版沿革固定文字（第三輪修正第 37 點）
RD.cell(r, 1, "v0.4.2（2026-11-05）：第二輪修正（Andy 2026-11-05 23:16 定案），換用共用模組 tools/fcff_dcf.py v2。(1) 淨現金滾到評價日：資產負債表日 2026-06-30（3Q26 財報尚未公布，維持 2Q26）→ 評價日 2026-12-31，淨現金與投資 -1037.7＋stub 期 FCFF（FY2026 錨點 × stub_frac 0.504；-121.1）− 已宣告股利 34.3＝-1193.1（NT$B）。(2) β 敏感度改 β_u ± 0.3 各自重新加槓桿（β 0.84／1.86）；基準 β_u 0.792 不變（β 1.35）。(3) 新增 Sens「美元口徑折現」：加權目標價 282.64（-22.2%）。(4) 非控制權益維持市值（緯穎少數股權，v0.4 起）。期間股利更正：FY2025 盈餘股利為每股 5.50 元（v0.4.1 誤用前一年度 3.80 元），評價日到目標時點的期間股利 7.74 → 11.21 元。RONIC＝WACC 不變；資本支出、折舊：本模型沒有擴產排程列，維持近三年占營收比例。β 1.35 → 1.35、WACC 7.5% → 7.5%、DCF 目標價 471.32 → 418.12、加權目標價 390.08 → 363.48、上檔空間 +105.3% → +91.3%、投資建議 強力買進 → 強力買進。"); r += 1   # 舊版沿革：固定為該版成品的計算結果
RD.cell(r, 1, "v0.4.1（2026-11-05）：β 改為自算產業 β（TW 伺服器／ODM 同業 6 家無槓桿 β 中位數 0.69，Blume 調整後 0.792，依緯創負債比重新加槓桿；Andy 2026-11-05 22:55，取代 Damodaran 產業 β）。β 2.51 → 1.35、WACC 10.9% → 7.5%、DCF 目標價 165.67 → 471.32、加權目標價 237.26 → 390.08、上檔空間 +24.9% → +105.3%、投資建議 中立 → 強力買進。評價日 2026-12-31、目標時點 12 個月後與其他模型參數不變。"); r += 1
RD.cell(r, 1, "v0.4（2026-11-05）：模型改版，DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC，docs/plan/個股DCF標準規格.md）。DCF 目標價 434.89 → 165.67、加權目標價 371.86 → 237.26、上檔空間 +95.7% → +24.9%、投資建議 強力買進 → 中立。DCF 差異拆解（情境加權，依序替換）見 PR 內文；主因是合併口徑扣除緯穎少數股權市值（約 6,391 億元）與 β 重新加槓桿。Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。"); r += 1   # 舊版沿革：固定為該版成品的計算結果
RD.cell(r, 1, "v0.4（2026-11-05）展示層：README 新增展示層、命題回覆、HTML 輔助列與本版要點；HTML 改用個股 HTML 版面規格 v1.0（投資建議橫幅、命題分點與命題回覆、驅動因子依業務分塊、估值與對帳只列主要項目）。"); r += 1
for a_ in ("A2",):
    RD.cell(r, 1, f"={a_}"); r += 1

# ================= v0.4.3（2026-11-06）：第三輪修正（存檔前；只改標籤、格式與本節列出的項目） =================
def _r3_common(stub_fy, tw, scn_labels):
    # (1) stub 列名依實際口徑：含 stub 期的會計年度 FCFF × stub_frac（模組 tools/fcff_dcf.py v2 的說明字串在此覆寫）
    for ws_ in (IN, V, wb["DCF"]):
        for row_ in ws_.iter_rows():
            for c_ in row_:
                if isinstance(c_.value, str) and "第一年 FCFF" in c_.value:
                    c_.value = c_.value.replace("各路徑第一年 FCFF", "第一年 FCFF").replace("第一年 FCFF", f"含 stub 期會計年度（FY{stub_fy}）FCFF")
    # (2) Sens：g 的高值受上限 rf 限制時列名改「g −1pt／上限 rf」
    if tw:
        n_ = 0
        for r_ in range(1, SE.max_row + 1):
            if SE.cell(r_, 1).value == "永續成長率 g ±1pt":
                SE.cell(r_, 1).value = "永續成長率 g −1pt／上限 rf"
                SE.cell(r_, 2).value = '="g "&TEXT(g_tv_lo,"0.00%")&"／"&TEXT(g_tv_hi,"0.00%")&"（＋1pt 受上限 rf 限制）"'
                n_ += 1
        assert n_ >= 1
    # (3) In「情境驅動對照」：收斂法列名改中性（三情境並排），百分比／pt 給格式
    r0_ = next(r_ for r_ in range(1, IN.max_row + 1) if str(IN.cell(r_, 1).value or "").startswith("情境驅動對照"))
    r_ = r0_ + 2; seen_ = set()
    while IN.cell(r_, 1).value:
        k_ = IN.cell(r_, 1).value; u_ = IN.cell(r_, 3).value
        if k_ in scn_labels: IN.cell(r_, 2).value = scn_labels[k_]; seen_.add(k_)
        fm_ = "0%" if k_ == "scn_w" else {"%": "0.00%" if "fade_m" in k_ else "0.0%", "pt": "+0.0%;-0.0%;0.0%"}.get(u_)
        if fm_:
            for cc_ in (4, 5, 6): IN.cell(r_, cc_).number_format = fm_
        r_ += 1
    assert seen_ == set(scn_labels), (seen_, scn_labels)
_r3_common(2026, True, {'scn_fade_g': 'FY2032 營收年增收斂目標（A＝tp_g＋2pt；B＝tp_g；C＝tp_g−2pt）', 'scn_fade_m': 'FY2032 淨利率收斂目標（A＝本情境 FY2029；B＝FY2029 × 0.9〔與十年平均替代值的中點〕；C＝十年平均替代值 FY2029 × 0.8）'})
# (5) README 舊文更新（第三輪修正）：A 欄「估值：…股東現金流…」改為標準版 DCF 說明；「重點觀察 1」舊段落改為引用展示層重點 1（避免舊 DCF 數字與說明殘留）
_k13 = next(r_ for r_ in range(1, RD.max_row + 1) if str(RD.cell(r_, 1).value or "").startswith("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（股東現金流"))
RD.cell(_k13, 1).value = ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.4 起為標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現，FY2027–FY2032 明確期＋終值〔g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC〕，"
                          "EV 加淨現金與投資、減非控制權益〔緯穎、緯軟少數股權市值＋其餘帳面〕÷ 股數，三情境權重 0.3／0.5／0.2，以股權成本推到 12 個月後並扣期間股利；明細見 DCF 頁）＋0.5 × Comparable 目標價（廣達、鴻海、英業達、緯穎、美超微前瞻 P/E 中位數 × 相對倍數調整 × 12 個月後前瞻 EPS；不含 A 股）；"
                          "另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。情境對應：A＝順利、B＝平平、C＝不如預期（即顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。")
_k1 = next(r_ for r_ in range(1, RD.max_row + 1) if str(RD.cell(r_, 1).value or "").startswith(("重點觀察 1：", "=\"重點觀察 1：")))
_kp = next(r_ for r_ in range(1, RD.max_row + 1) if str(RD.cell(r_, 1).value or "").startswith('="重點 1｜'))
RD.cell(_k1, 1).value = f'="重點觀察 1（v0.4.3 起與展示層重點 1 相同；舊版以股東現金流 DCF 撰寫的段落已移除）："&MID(A{_kp},FIND("｜",A{_kp})+1,4000)'
# (6) Sources：緯軟持股來源
_so = SO.max_row + 2
SO.cell(_so, 1, "[Interested-party] Simply Wall St 4953 股東表：Wistron Corporation 16,756,254 股（23.6%）（In 頁 ws_hold）"); SO.cell(_so, 2, "https://simplywall.st/stocks/tw/software/tpex-4953/wits-shares/ownership")

# (4) 資本結構口徑（主控決定）：合併 EV 含子公司 100%，WACC 權重與 β 重新加槓桿的 E＝母公司市值＋非控制權益市值（write_summary／write_checks 傳 px＝px＋mi_v ÷ sh_v）
for _r in range(1, V.max_row + 1):
    if V.cell(_r, 1).value == "權益占資本 E ÷（E＋D）（市值；D＝債務＋租賃）":
        V.cell(_r, 1).value = "權益占資本 E ÷（E＋D）（市值；E＝母公司市值＋非控制權益市值 mi_v，D＝債務＋租賃）"; break
else:
    raise KeyError("w_e 列")

# v0.4.4（2026-11-06）：第三輪修正（現價統一 2026-11-04）
for _ws in wb:   # 公式中的現價日期標籤同步（含 tools/relative_multiple 產生的重點觀察 1）
    for _row in _ws.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and _c.value.startswith("="):
                for _o in ['"（2026-10-22）"']:
                    if _o in _c.value: _c.value = _c.value.replace(_o, '"（2026-11-20 收盤）"')
RD["A1"] = RD["A1"].value + "；v0.4.4（2026-11-06）第三輪修正：現價與同業報價統一 2026-11-04 收盤（Yahoo Finance）"
RD["A1"] = RD["A1"].value + "；v0.4.5（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"   # 工作單 px1105
# v0.4.4（2026-11-06）第三輪修正（續）：情境名稱統一（Andy 2026-11-06 改定：樂觀／基準／保守）、重點觀察 1 刪除 2026-10-29 調整前舊文（第 22 點）
import re as _re5
_SCN5 = {"順利": "樂觀", "平平": "基準", "不如預期": "保守", "下檔": "保守"}   # Andy 2026-11-06 改定：情境 A（樂觀）／B（基準）／C（保守）（取代第 23 點的順利／平平／不如預期）
_PAT5 = _re5.compile(r"(情境 ?[ABC][^（）\"]{0,12})（(順利|平平|不如預期|下檔)）")
for _ws in wb:
    for _row in _ws.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str):
                _v = _PAT5.sub(lambda m: m.group(1) + "（" + _SCN5[m.group(2)] + "）", _c.value).replace("順利、平平、不如預期", "樂觀、基準、保守").replace("A＝順利、B＝平平、C＝不如預期", "A＝樂觀、B＝基準、C＝保守").replace("A 順利／B 平平／C 不如預期", "A 樂觀／B 基準／C 保守").replace("A 順利、B 平平、C 不如預期", "A 樂觀、B 基準、C 保守")
                _v = _re5.sub(r"([ABC])＝(順利|平平|不如預期)", lambda m: m.group(1) + "＝" + _SCN5[m.group(2)], _v).replace("不如預期～順利", "保守～樂觀")
                if _v != _c.value: _c.value = _v
for _c in RD["A"]:
    if isinstance(_c.value, str) and _c.value.startswith('="重點觀察 1') and '&"以下為 2026-10-29' in _c.value:
        _c.value = _c.value[:_c.value.index('&"以下為 2026-10-29')]

_old5 = [_c for _c in RD["A"] if isinstance(_c.value, str) and not _c.value.startswith("=") and _c.value.startswith(("重點觀察 2：", "重點觀察 3："))]
for _k, _c in enumerate(_old5):   # 第 22 點：舊版撰寫、帶舊版數字的重點觀察 2、3（固定文字）刪除；現況見展示層重點 1–5
    _c.value = ("重點觀察 " + "、".join(x.value[5] for x in _old5) + "：舊版撰寫的文字（數字為舊版）已刪除；現況見展示層重點 1–5。") if _k == 0 else None

# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 wistron/coord_alt.json）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD
_HERE = os.path.dirname(os.path.abspath(__file__))
_CR = COORD.add_sheet(wb, _HERE, SIL)
if _CR:
    COORD.stamp(wb, "v0.4.5", "v0.4.6", "2026-11-15")
# v0.4.6（2026-11-15）：版面規格 v1.3（標準損益表、反向 DCF、四個目標價、敏感度主圖）＋三層協調 C0（Coord 頁讀取層級與公司實績對照）（wistron/v046_post.py；只新增，既有數值不變）
sys.path.insert(0, _HERE)
import v046_post as V46
V46.apply(wb, SIL, _HERE, _CR)
# v0.5（2026-12-24）：少數股權口徑、4Q26 月營收、緯穎營業利益率（README.md v0.5）
for _ws in (RD, V, DCFW, IN):   # 現行說明改寫；歷史版本列（v0.x 開頭）與 A1 沿革不動
    for _row in _ws.iter_rows():
        for _c in _row:
            _t = _c.value
            if not isinstance(_t, str) or _c.coordinate == "A1" or _t.lstrip('="').startswith("v0."): continue
            for _a, _b in (("減緯穎少數股權市值", "減緯穎少數股權價值（按緯穎模型）"), ("扣除緯穎少數股權市值", "扣除緯穎少數股權價值（按緯穎模型）"), ("扣緯穎少數股權市值", "扣緯穎少數股權價值（按緯穎模型）"),
                           ("緯穎、緯軟少數股權市值＋其餘帳面", "緯穎少數股權按緯穎模型、緯軟按市值＋其餘帳面"), ("合併企業價值含 100% 緯穎，所以扣除非控制權益 ", "合併企業價值含 100% 緯穎；緯穎少數股權改按緯穎模型價值扣（比市值多扣的差額見 Val 頁 Stub 列），先按市值扣除非控制權益 ")):
                _t = _t.replace(_a, _b)
            if _t != _c.value: _c.value = _t
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev="v0.4.9", ver="v0.5", built="2026-12-24", note="(1) 緯穎少數股權改按緯穎模型的現金流價值扣（前版按市價扣，等於把緯穎模型價值高過市價的部分全部算給緯創股東）；(2) 4Q26 合併營收季增 5% → 25.8%、緯穎 5% → 16.2%：改用公司 10、11 月月營收，12 月假設等於前兩月平均；(3) 緯穎 2027 年起營業利益率 6.5% → 7.0%：1–3Q26 實績 7.09%，並與緯穎模型一致；(4) 標準損益表 FY2030、FY2031 股數取錯欄已修（只影響顯示）；(5) 同業前瞻每股盈餘改用最新共識（中位數 10.15 → 9.09 倍）；同業法的本公司每股盈餘改取目標時點起 12 個月（FY2028），與 DCF 同一時點", short="緯穎少數股權按模型價值扣；4Q26 營收改用 10、11 月月營收；緯穎營業利益率 7.0%；同業盈餘與年度口徑更新"))
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "wistron")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("R4_NOOP"): pass
if os.environ.get("WISTRON_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE, "UN_NOTE": UN_NOTE,
               "T": T, "T10": T10, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0, "QCHK_LAST": QCHK_LAST},
              open(os.environ["WISTRON_ROWMAP"], "w"), ensure_ascii=False, indent=1)
