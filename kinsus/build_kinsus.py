# 景碩（3189.TW）收支與估值模型 v0.1（AI 半導體 Project：載板與 PCB 次產業；ABF／BT 載板第二梯隊；樣板 nanya_pcb/、unimicron/）
# 用法：python3 kinsus/build_kinsus.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；EPS：新台幣（基本，歸屬母公司）。
# 景碩合併晶碩（Pegavision，6491，隱形眼鏡），晶碩淨利約 69% 屬非控制權益；歸屬母公司淨利＝合併淨利 − 非控制權益。
# AI 加速器載板的份額口徑與 Ibiden、欣興、南電一致：每顆 NVIDIA 載板金額、Ibiden 份額與非 NVIDIA 權重唯讀取自 ibiden/dist；欣興份額唯讀取自 unimicron/dist；南電份額唯讀取自 nanya_pcb/dist。
# 加速器顆數、AI IT 資本支出、交換晶片與交換器市場唯讀取自 markets/network/dist；情境顆數係數取自 tsmc/dist（與 markets/memory SCEN_UNITS 核對）；不修改上游。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
import cycle_position as CP
import valuation_rule as VR
import market as MEM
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
NET_F = only("markets/network/dist/*.xlsx"); TSMC_F = only("tsmc/dist/*.xlsx"); IB_F = only("ibiden/dist/*.xlsx")
UN_F = only("unimicron/dist/*.xlsx"); NP_F = only("nanya_pcb/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
UNITS = {}
for r in openpyxl.load_workbook(NET_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith("u_") or str(k).startswith("g29_")):
        UNITS[k] = (r[4].value, r[1].value, f"{rel(NET_F)}｜In!E{r[0].row}")
ITC = None; SWM = None
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    if r[0].value == "AI IT 資本支出（加速器 × 每顆 IT capex）":
        ITC = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
    if r[0].value == "交換晶片與交換器（scale-up＋scale-out）":
        SWM = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert ITC and all(v for v in ITC[0]), ITC
assert SWM and all(v for v in SWM[0]), SWM
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith("um"):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
assert all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()
for s_ in SC:   # 情境與行業一致：tsmc 顆數係數必須等於 markets/memory 的 SCEN_UNITS（同字母）
    assert abs(TS[f"um28_{s_}"][0] - MEM.SCEN_UNITS[s_][0]) < 1e-9 and abs(TS[f"um29_{s_}"][0] - MEM.SCEN_UNITS[s_][1]) < 1e-9, s_
NV = ("bw", "rb", "ru", "hp"); OT = ("amd", "tpu", "trn", "oth")
assert all(f"u_{g}_{y}" in UNITS for g in NV + OT for y in (26, 27, 28)), sorted(UNITS)
ibw = openpyxl.load_workbook(IB_F, data_only=True)
IB = {}
for r in ibw["In"].iter_rows(min_row=4):
    k = r[0].value
    if k in ("w_ot", "g_asp", "rel_27", "rel_28", "rel_29", "pp_27", "pp_28", "pp_29"):
        IB[k] = (r[3].value, r[4].value, r[5].value, f"{rel(IB_F)}｜In!E{r[0].row}", r[1].value)
assert len(IB) == 8, IB.keys()
IB_V26 = None
for r in ibw["Units"].iter_rows(min_row=4, max_row=20):
    if str(r[0].value or "").startswith("每顆 NVIDIA 載板金額"):
        IB_V26 = (r[2].value, f"{rel(IB_F)}｜Units!C{r[0].row}", r[0].value)
assert IB_V26 and "70%" in IB_V26[2], IB_V26
UNS = {}
for r in openpyxl.load_workbook(UN_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith("sh_nv_") or str(k).startswith("sh_ot_")):
        UNS[k] = (r[4].value, f"{rel(UN_F)}｜In!E{r[0].row}")
assert all(f"sh_{t}_{y}" in UNS for t in ("nv", "ot") for y in (26, 27, 28, 29)), UNS.keys()
NPS = {}
for r in openpyxl.load_workbook(NP_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and (str(k).startswith("sh_nv_") or str(k).startswith("sh_ot_")):
        NPS[k] = (r[4].value, f"{rel(NP_F)}｜In!E{r[0].row}")
assert all(f"sh_{t}_{y}" in NPS for t in ("nv", "ot") for y in (26, 27, 28, 29)), NPS.keys()

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B）；顆數：百萬顆；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間，不當點估計（放情境或 Sens）。SemiAnalysis 未使用。公司數字經資料商（stockanalysis）與媒體轉載；公司說法為 Interested-party；券商、媒體、資料商為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
SA = "stockanalysis.com（3189）"
SAQ = "stockanalysis 季損益表（公司財報轉載）"
SA6491 = "stockanalysis 晶碩（6491）季損益表"
TN9 = "TechNews 2026-10-06（9 月營收、前 9 月累計）"
FS3 = "公司 2026-10-30 重大訊息「董事會通過 115 年第 3 季合併財務報告」（Yahoo 股市轉載；前三季累計）與 3Q26 綜合損益表（單季營收、成本、毛利、費用；同頁轉載）"
PG3 = "晶碩（6491）2026-10-30 重大訊息（Yahoo 股市轉載）：前三季營收 62.47 億、本期淨利 15.72 億"
CTEE8 = "工商時報 2026-08-06（7 月營收、資本支出 196 億）"
GS8 = "TechNews 2026-08-04（高盛；2Q26 法說重點）"
UDN8 = "經濟日報 2026-08-07（2Q26 獲利、產能規劃）"
UDN9 = "經濟日報 2026-09-16（投顧法人：Vera CPU、Rubin 份額、產能）"
UDN10 = "經濟日報 2026-10-12（美系券商 EPS、3Q／4Q26 毛利率）"
WR10 = "旺得富 2026-10-14（永豐、玉山投顧；8 月自結、4Q26 預估）"
UDN4 = "經濟日報 2026-04-23（投顧法人：CPU 份額、稼動率）"
MDJ1 = "MoneyDJ 2026-01-19（產品組合、2026 年資本支出）"
FG25 = "富果 2Q25 法說摘要（2025-08-19，AI 摘要）"
BRO = "brodoginvestment 景碩分析 2026-04-07（引述券商；Interested-party）"
CNYES_FS = "鉅亨 2026-06-20（FactSet 13 位分析師）"

sec("A. AI 加速器顆數、AI IT 資本支出與交換器市場（讀 markets/network、tsmc 成品；唯讀，不自行重估）")
for g in NV + OT:
    for y in (26, 27, 28):
        v, lab, src = UNITS[f"u_{g}_{y}"]
        inp(f"u_{g}_{y}", lab, "百萬顆", None, v, None, "Derived", src, "唯讀上游；與 Ibiden、欣興、南電、台積電模型同一份顆數")
    v, lab, src = UNITS[f"g29_{g}"]
    inp(f"g29_{g}", lab, "%", None, v, None, "Derived", src, "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1], "Units 頁每 GW 換算" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"swm_{y}", f"交換晶片與交換器市場 20{y}（scale-up＋scale-out）", "US$B", None, SWM[0][j], None, "Derived", SWM[1], "其他 AI 載板（網通 ASIC、交換器、FPGA）的成長依據" if y == 26 else "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))

sec("B. 每顆加速器載板金額與份額（口徑與 Ibiden、欣興、南電一致；三者數字唯讀取自各自 dist）")
inp("v26", "FY2026 每顆 NVIDIA 加速器載板金額（全市場；Ibiden 模型校準）", "US$", None, round(IB_V26[0], 6), None, "Derived", IB_V26[1], "Ibiden 模型：Ibiden 每顆營收 ÷ 份額 70%（BofA，Interested-party）")
inp("g_asp", "每顆載板金額年增（面積、層數；Ibiden 模型）", "%", IB["g_asp"][0], IB["g_asp"][1], IB["g_asp"][2], "Analogy", IB["g_asp"][3], "Ibiden 路線圖 2026 年 90×90 mm → 2028 年 110×110 mm（經 Ibiden 模型）")
for y in (27, 28, 29):
    k = f"pp_{y}"
    _lo, _b, _hi = {27: (0.95, 1.00, 1.10), 28: (0.85, 0.95, 1.05), 29: (0.75, 0.90, 1.00)}[y]   # 第二輪（2026-12-25）：自存，不跟 Ibiden 新值（本模型另有漲價年度化 15%，兩者相乘會把同一段漲價算兩次）
    inp(f"ibpp_{y}", f"ABF 價格溢價指數 20{y}（FY2026＝1；本模型自存）", "x", _lo, _b, _hi, "Assumed",
        "與漲價年度化 15% 一起看：2027 年合計漲 15%、2028 年 +9%、2029 年 +4%（欣興模型 2027 年為 1.10 × 1.05＝+15.5%）",
        "不跟 Ibiden 的 1.10／1.05／1.00，否則 2027 年合計漲 26.5%；高案＝照用 Ibiden 路徑，低案＝新產能到位後快速回落（README 三種讀法並列）")
    k = f"rel_{y}"
    inp(f"ibrel_{y}", f"Ibiden NVIDIA 份額 20{y} ÷ 2026（Ibiden 模型）", "x", None, IB[k][1], None, "Assumed", IB[k][3], "Units 頁份額合計檢查用")
inp("ib_sh26", "Ibiden 占 NVIDIA 加速器載板 FY2026（Ibiden 模型假設）", "%", *SIL.vals("abf_ibsh26"), "Interested-party", IB_V26[1] + "（列標籤：假設 FY2026 份額 70%）", "BofA：Ibiden 70–80%")
inp("ib_w_ot", "Ibiden 非 NVIDIA 權重（份額 × 每顆金額，相對 NVIDIA；Ibiden 模型）", "x", IB["w_ot"][0], IB["w_ot"][1], IB["w_ot"][2], "Assumed", IB["w_ot"][3], "Units 頁：÷ v_ot 即 Ibiden 非 NVIDIA 份額")
inp("v_ot", "非 NVIDIA 加速器每顆載板金額 ÷ NVIDIA（欣興、南電模型同值）", "x", *SIL.vals("abf_vot"), "Assumed", "TPU、Trainium、MI 系列封裝面積接近 GPU；量化：未找到", "與欣興、南電模型 v_ot 相同")
for y in (26, 27, 28, 29):
    inp(f"un_nv_{y}", f"欣興占 NVIDIA 加速器載板 20{y}（欣興模型）", "%", None, UNS[f"sh_nv_{y}"][0], None, "Assumed", UNS[f"sh_nv_{y}"][1], "Units 頁份額合計檢查用")
    inp(f"un_ot_{y}", f"欣興占非 NVIDIA 加速器載板（金額）20{y}（欣興模型）", "%", None, UNS[f"sh_ot_{y}"][0], None, "Assumed", UNS[f"sh_ot_{y}"][1], "同上")
    inp(f"np_nv_{y}", f"南電占 NVIDIA 加速器載板 20{y}（南電模型）", "%", None, NPS[f"sh_nv_{y}"][0], None, "Assumed", NPS[f"sh_nv_{y}"][1], "同上")
    inp(f"np_ot_{y}", f"南電占非 NVIDIA 加速器載板（金額）20{y}（南電模型）", "%", None, NPS[f"sh_ot_{y}"][0], None, "Assumed", NPS[f"sh_ot_{y}"][1], "同上")
NVF = "景碩 2026-11-18：輝達現金出資逾 10 億美元，購置設備擴充桃園幼獅廠，2027 年下半年後供應載板（公司說法；https://www.cna.com.tw/news/afe/202611180031.aspx）；券商估 Rubin GPU 份額 15–20%（經濟日報 2026-09-16）"
KS_NVN = "上限＝100% − Ibiden − 欣興 − 南電（各自模型，Units 頁）。南電模型 v0.4 起維持 2%，讓出的 2 個百分點歸有輝達出資的景碩；四家合計約 99.5%，與前版相同。高值取券商說法，會超過 100%，須由 Ibiden 或欣興讓出，只供敏感度。前版 5%／6%"
KS_NV = {28: (0.02, 0.15), 29: (0.02, 0.15)}   # 低、高；基準讀 Siliconomics（v0.25 起與本模型同步 7%／8%）
for y in (26, 27, 28, 29):
    if y in KS_NV:   # v0.5（2026-12-25）：景碩自有證據（輝達出資擴產），受四家合計 ≤ 100% 限制
        inp(f"sh_nv_{y}", f"景碩占 NVIDIA 加速器（GPU）載板 20{y}", "%", KS_NV[y][0], SIL.base(f"abf_ks_nv_{y}"), KS_NV[y][1], "Assumed", NVF, KS_NVN)
        continue
    inp(f"sh_nv_{y}", *SIL.row9(f"abf_ks_nv_{y}")[1:])
for y in (26, 27, 28, 29):
    inp(f"sh_ot_{y}", *SIL.row9(f"abf_ks_ot_{y}")[1:])
inp("cpu_r", "NVIDIA 自家 CPU（Grace／Vera）顆數 ÷ NVIDIA 加速器顆數", "x", 0.3, 0.4, 0.5, "Analogy",
    "GB200／VR200 NVL72 機櫃：每 2 顆 GPU 封裝配 1 顆 CPU（0.5）；HGX 系統用 x86 CPU（0）", "NVIDIA 機櫃與 HGX 出貨比例：未找到")
inp("v_cpu", "每顆 NVIDIA CPU 載板金額 ÷ 每顆 NVIDIA 加速器載板金額", "x", 0.20, 0.30, 0.45, "Assumed", "Vera CPU 為單晶片（88 核），封裝面積小於 GPU；量化：未找到", "—")
for y, v, lo, hi in ((26, 0.35, 0.25, 0.50), (27, 0.70, 0.50, 0.90), (28, 0.75, 0.50, 1.00), (29, 0.70, 0.45, 1.00)):
    inp(f"sh_cpu_{y}", f"景碩占 NVIDIA CPU（Grace／Vera）載板 20{y}", "%", lo, v, hi, "Interested-party" if y == 26 else "Assumed",
        UDN4 + "：美系 AI 客戶 CPU 供應份額由 10% 升到 50%" if y == 26 else (GS8 + "：公司法說表達目標拿下 Vera CPU 載板 100% 份額；" + UDN9 + "：2027 年 80–100%" if y == 27 else "同上；2028 年後第二供應商（Ibiden）可能回補，基準略降"),
        "年平均（上半年 10% 起跳）" if y == 26 else ("公司與券商說法 80–100%（Interested-party），基準 70% 為打折後的模型取值（2026-10-28 來源複核：改標 Assumed）" if y == 27 else "—"))

sec("C. FY2026 產品組合與 AI 占比（公司未按季揭露；券商與法說摘要推全年）")
inp("mx_abf", "FY2026 ABF 載板 ÷ 營收", "%", 0.36, 0.42, 0.46, "Interested-party", MDJ1 + "：ABF 約 30–40%、BT 約 35–40%、隱形眼鏡 15–20%", FG25 + "：2Q25 ABF 約 40%；2026 年 ABF 漲幅大於 BT（" + GS8 + "）")
inp("ai_abf", "FY2026 AI（加速器、NVIDIA CPU、網通 ASIC）÷ ABF 營收", "%", 0.18, 0.25, 0.32, "Interested-party", GS8 + "：2026 年 AI 相關約占總營收 10%、2027 年 15–20%", "10% ÷ ABF 42%≈24%（Derived）")

sec("D. 需求與產能（FY2027 起）")
inp("el_o", "其他 AI 載板（網通 ASIC、交換器、FPGA）對交換晶片與交換器市場的彈性", "x", 0.3, 0.5, 0.8, "Assumed", "其他 AI 載板＝FY2026 AI 載板 − 加速器與 NVIDIA CPU 載板（校準殘差）；隨交換器市場成長但低於等比例（單價另由溢價計）", "與南電模型同值")
inp("g_nai", "非 AI ABF（伺服器與 PC CPU、基地台 FPGA）年增（量）", "%", 0.02, 0.06, 0.10, "Assumed", BRO + "：景碩 CPU 覆晶載板市占長期約 50%（Intel、AMD）", UDN4 + "：AI 代理帶動一般伺服器 CPU 需求延伸到 2028 年")
KS_CAP = {28: (1.30, 1.64), 29: (1.55, 2.17)}   # 低、高；基準讀 Siliconomics（v0.25 起與本模型同步 1.55／1.98）
KS_CAPN = {28: ("原規劃（月產能 4,000 萬顆 → 2027 年 5,000 萬、2028 年 6,500 萬、2029 年 8,000 萬，經濟日報 2026-08-07，公司規劃）年平均 1.50，依資本支出同比例放大：1＋0.50 ×（11＋20）÷（11＋17）＝1.55",
                "產能落後資本支出一年；假設每元資本支出帶來的產能與原規劃相同（未經公司證實）。高＝744.5 億在三年內全數投入（每年 248 億元）；低＝擴產延後（前版低值）"),
           29: ("同一算法：1＋0.85 ×（11＋20＋20）÷（11＋17＋16）＝1.98（前版 1.85）", "同上；低＝擴產延後（前版低值）")}
for y in (27, 28, 29):
    if y in KS_CAP:   # v0.5：產能跟著資本支出一起改（同一筆錢、同一個產能）
        inp(f"cap_{y}", f"ABF 產能指數 20{y}（FY2026 平均＝1）", "x", KS_CAP[y][0], SIL.base(f"abfcap_ks_{y}"), KS_CAP[y][1], "Derived", *KS_CAPN[y])
        continue
    inp(f"cap_{y}", *SIL.row9(f"abfcap_ks_{y}")[1:])
inp("g_mix", "每單位產能營收年增（層數、尺寸組合）", "%", 0.0, 0.05, 0.08, "Assumed", "AI 與伺服器 CPU 載板面積大、層數高；組合往 AI 移動", "與欣興、南電模型同值")
inp("carry", "ABF 漲價年度化（CY2026 基期含上半年低價；FY2027 起 ×(1＋此值)）", "%", 0.08, 0.15, 0.22, "Assumed",
    WR10 + "：4Q26 ABF 漲幅由 5–10% 上修到 15–20%、BT 每季 5–10%", GS8 + "：3Q、4Q26 ABF 與 BT 平均每季漲約 8%；4Q26 年化 ÷ FY2026 營收約 1.20（Q 頁，Derived；含量增）")
for s, vs in (("A", (0.28, 0.10, 0.05)), ("B", (0.20, 0.05, 0.03)), ("C", (0.12, 0.0, -0.03))):
    for y, v in zip((27, 28, 29), vs):
        inp(f"g_bt{y}_{s}", f"BT 與其他載板年增 FY20{y}（情境 {s}；公司特有，A 最有利）", "%", None, v, None, "Assumed",
            WR10 + "：BT 每季漲 5–10%；" + UDN9 + "：記憶體占 BT 需求逾五成、光模組為成長動能" if (s == "A" and y == 27) else "同上",
            CTEE8 + "：BT 漲價幅度大於 ABF，帶動組合改善" if (s == "A" and y == 27) else "—")
inp("g_lens", "晶碩（隱形眼鏡）營收年增", "%", 0.03, 0.10, 0.15, "Derived", SA6491 + "：1H26 40.0 億，年增 24%；FY2025 70.4 億，年增 3%", "三情境相同（與 AI 無關）")

sec("E. 毛利、折舊、費用與淨利（FY2027 起）")
inp("ft_abf", "ABF 營收增量的現金毛利率（扣除漲價溢價後）", "%", 0.40, 0.50, 0.60, "Assumed", "與欣興、南電模型同值", GS8 + "：2027–28 年毛利率每年約 +5pt（組合與稼動率）")
inp("ft_bt", "BT 與其他載板營收增量的現金毛利率", "%", 0.30, 0.45, 0.60, "Assumed", "BT 成長以漲價為主（漲價幾乎全數落在毛利）；量增部分毛利率較低", CTEE8)
inp("ft_lens", "晶碩營收增量的現金毛利率", "%", 0.35, 0.45, 0.55, "Assumed", "晶碩毛利率：未找到（本串未取得）", "—")
CX1221 = "景碩 2026-12-21 董事會：再核准 146.5 億元，連同 10 月 30 日的 598 億元共 744.5 億元，用於購置廠房與擴充 ABF 產能；公司稱支應未來三年每年至少 200 億元（Yahoo 股市 2026-12-21，已讀內文）"
for y, v, lo, hi in ((27, 20.0, 17.0, 24.8), (28, 20.0, 16.0, 24.8), (29, 20.0, 12.0, 24.8)):
    inp(f"cx{y}", f"資本支出 FY20{y}（三情境相同；公司特有，含晶碩）", "NT$B", lo, v, hi, "Interested-party",
        CX1221 if y == 27 else "同上",
        "基準＝公司說的下限 200 億；高＝744.5 億 ÷ 3；低＝前版 170／160／120 億。輝達出資是否已含在 744.5 億內、由誰認列設備，公告未說明，不入基準（README 列入股與預付設備款兩種結果）" if y == 27 else "—")
inp("capex26", "FY2026 資本支出", "NT$B", 8.0, 11.0, 13.0, "Assumed", "1H26 實際 35.2 億（stockanalysis 現金流量表：1Q 13.6、2Q 21.6）", MDJ1 + "：2026 年約 80 億；8 月新增 196 億專案（三年）")
inp("da26", "FY2026 折舊攤提（1H26 實績＋下半年每季 21.5 億）", "NT$B", None, "=1.974+2.046+2*2.15", None, "Derived", "stockanalysis 現金流量表：1Q26 19.74、2Q26 20.46 億", "下半年每季 21.5 億（Assumed，延續季增）")
inp("life", "新增資產平均折舊年限", "年", 6, 8, 10, "Assumed", "載板設備與廠房混合；與欣興、南電模型同值", "會計年限：未找到")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.3, 0.6, 1.0, "Assumed", "1Q26 營業費用 14.59 億、2Q26 15.82 億（營收季增 13%）", "—")
for y in (27, 28, 29):
    inp(f"nonop{y}", f"營業外淨額 FY20{y}", "NT$B", 0.0, 0.4, 0.8, "Assumed",
        "1Q26 0.74 億、2Q26 1.05 億（stockanalysis 推得；現增後利息支出下降）" if y == 27 else "同上", "利息收入、匯兌（Assumed）" if y == 27 else "—")
inp("tax", "所得稅 ÷ 稅前利益（FY2027 起）", "%", 0.08, 0.12, 0.20, "Assumed", "FY2025 12.0%（stockanalysis：所得稅 3.70 ÷ 稅前 30.87 億）", "1H26 6.9%；營所稅 20%，獲利升高後投資抵減占比下降")
inp("sh_g", "股數年變動", "%", 0.0, 0.0, 0.01, "Assumed", "流通股數 5.2691 億股（stockanalysis；2026 年初現增 7,000 萬股，每股 145 元）", "股本 52.69 億（nstock）")
inp("nm_lens", "晶碩淨利率（非控制權益推算用）", "%", 0.21, 0.25, 0.27, "Derived", SA6491 + "：1H26 淨利 10.17 億 ÷ 營收 40.01 億＝25.4%", "FY2025 16.28 ÷ 70.39＝23.1%")
inp("nci_sh", "非控制權益 ÷ 晶碩淨利（景碩對晶碩的有效持股約 31%）", "%", None, "=(0.32657+0.37289)/(0.47228+0.54425)", None, "Derived",
    SAQ + "：1Q26、2Q26 非控制權益 3.27、3.73 億", SA6491 + "：1Q26、2Q26 晶碩淨利 4.72、5.44 億；持股比例原文：未找到")

sec("F. FY2026 錨點（1–3Q26 財報實績＋4Q26 假設；v0.3 起 3Q26 為實績）")
inp("q3_rev", "3Q26 營收（財報實績）", "NT$B", None, 14.539741, None, "Verified", FS3 + "：3Q26 營收 145.40 億、前三季 381.41 億", TN9 + "：月營收前 9 月 381.41 億（一致）")
inp("q3_gm", "3Q26 毛利率（財報實績；v0.2.1 假設 31%）", "%", None, "=4.935236/14.539741", None, "Verified", FS3 + "：3Q26 毛利 49.35 億（33.94%）", "旺得富 2026-11-02、今周刊 2026-11-03（凱基）：33.9%")
inp("q3_opx", "3Q26 營業費用（財報；毛利 − 營業利益，v0.2.1 假設 1.70）", "NT$B", None, "=4.935236-(5.785216-0.89064-1.679)", None, "Derived", FS3 + "：前三季營業利益 57.85 億 − 1H26；推銷 3.85、管理 5.83、研發 7.50 億", "1Q26 1.459、2Q26 1.582（stockanalysis）")
inp("q4_g", "4Q26 營收季增", "%", 0.10, 0.122, 0.14, "Derived", "公司月營收：10 月 53.68 億、11 月 54.72 億；12 月假設與 11 月相同 → 163.12 億 ÷ 145.40 億 − 1（鉅亨 2026-12 月營收速報 https://news.cnyes.com/news/id/6680740）", "低＝12 月 51.5 億、高＝12 月 57.4 億；前版假設 12%；旺得富 2026-10-14（永豐）估 173.14 億")
inp("q4_gm", "4Q26 毛利率", "%", 0.32, 0.339, 0.36, "Assumed", "沿用公司 3Q26 實績 33.9%；4Q26 漲價比照 3Q（凱基，今周刊 2026-11-03，券商說法）", "前版 32% 取自 3Q26 財報公布前的券商估計（永豐 33%、美系 29.3%），當時對 3Q26 的估計（27.8%–31%）也低於實績")
inp("q4_opx", "4Q26 營業費用", "NT$B", 1.70, 1.80, 1.95, "Assumed", "同上", "—")
inp("q_nonop", "4Q26 營業外淨額（v0.3 起只用於 4Q；3Q26 為實績）", "NT$B", 0.0, 0.10, 0.20, "Assumed", "1Q26 0.074、2Q26 0.105（stockanalysis 推得）；3Q26 0.036（財報推得）", "—")
inp("q_tax", "4Q26 所得稅 ÷ 稅前利益（v0.3 起只用於 4Q；3Q26 為實績 15.1%）", "%", 0.06, 0.09, 0.12, "Derived", "1H26：所得稅 1.90 ÷ 稅前 27.49 億＝6.9%（stockanalysis）；3Q26 實績：稅前 32.52 − 本期淨利 27.62＝4.90 億（15.1%）", "FY2025 12.0%；基準 9% 沿用 v0.2.1")
inp("q3_lens", "3Q26 晶碩營收（實績：前三季 − 1H26）", "NT$B", None, "=6.247121-1.886-2.115", None, "Verified", PG3, SA6491 + "：2Q26 2.115、1Q26 1.886；v0.2.1 假設 2.20")
inp("q4_lens", "4Q26 晶碩營收", "NT$B", 2.00, 2.10, 2.25, "Assumed", SA6491 + "：4Q25 1.930", "—")
inp("q_sh", "4Q26 加權股數（＝2026-09-30 流通在外股數）", "十億股", None, "=0.5269002-0.0000102", None, "Verified", "景碩 115 年第三季合併財務報告（安永 2026-10-30 核閱；公開資訊觀測站）附註六.20：已發行 526,900 千股 − 收回尚未註銷之限制員工權利新股 10.2 千股（無庫藏股）；3Q26 基本加權 519,532 千股、EPS 4.60", SA + "：流通股數 526.91M（v0.2.1 取此值；含庫藏股差異）")

sec("G. 共識與券商（只作 Recon 與 Val 對照，不作校準）")
inp("cons_eps26", "共識 EPS FY2026（stockanalysis，2026-12-10）", "NT$", None, 14.26, None, "Interested-party", "stockanalysis 預測頁（分析師平均；https://stockanalysis.com/quote/tpe/3189/forecast/；頁面 2026-12-10）", CNYES_FS + "：平均 9.73（2026-06）")
inp("cons_eps27", "共識 EPS FY2027（stockanalysis，2026-12-10）", "NT$", None, 33.66, None, "Interested-party", "stockanalysis 預測頁（分析師平均；https://stockanalysis.com/quote/tpe/3189/forecast/；頁面 2026-12-10）", CNYES_FS + "：平均 19.93（2026-06）")
inp("fs_eps26", "FactSet 共識 EPS FY2026（平均，2026-06）", "NT$", 7.75, 9.73, 13.6, "Interested-party", CNYES_FS, "中位數 9.33")
inp("fs_eps27", "FactSet 共識 EPS FY2027（平均，2026-06）", "NT$", 13.39, 19.93, 33.58, "Interested-party", CNYES_FS, "中位數 18.45")
inp("fs_eps28", "FactSet 共識 EPS FY2028（平均，2026-06）", "NT$", 18.87, 34.39, 49.15, "Interested-party", CNYES_FS, "中位數 36.45")
inp("fs_rev27", "FactSet 共識營收 FY2027（平均，2026-06）", "NT$B", 61.862, 70.348, 87.849, "Interested-party", CNYES_FS, "—")
inp("fs_rev28", "FactSet 共識營收 FY2028（平均，2026-06）", "NT$B", 79.292, 93.549, 114.962, "Interested-party", CNYES_FS, "—")
inp("bk_eps27", "券商 EPS FY2027（永豐 36.03、玉山 42.41、美系 27.3 平均）", "NT$", 27.3, "=AVERAGE(36.03,42.41,27.3)", 42.41, "Interested-party", WR10, UDN10)
inp("bk_eps28", "券商 EPS FY2028（永豐 62.22、玉山 89.75、美系 51.5 平均）", "NT$", 51.5, "=AVERAGE(62.22,89.75,51.5)", 89.75, "Interested-party", WR10, UDN10)

sec("H. 價格與市場資料")
inp("px", "股價（2026-10-22 收盤）", "NT$", None, 986, None, "Interested-party", SA + "：986（2026-10-22 14:39）", "nstock：986")
inp("fpe", "前瞻 P/E（stockanalysis，價格日期 2026-10-22）", "x", None, 44.70, None, "Interested-party", SA, "口徑：頁面未明示（約未來 12 月）")
inp("pe_ttm", "近 12 月 P/E（stockanalysis，10-22）", "x", None, 166.14, None, "Interested-party", SA, "近 12 月 EPS 5.93")
inp("cons_feps", "共識前瞻 12 月 EPS（stockanalysis 頁面價格 986 ÷ 前瞻 P/E）", "NT$", None, "=986/fpe", None, "Derived", SA, "直接數字：未找到")
inp("cons_tp", "市場共識目標價（賣方平均）", "NT$", None, 1092.15, None, "Interested-party", SA + "：13 位分析師平均 1,092.15（頁面價格日期 2026-10-22）", "10 月：永豐 1,280、玉山 1,270（" + WR10 + "）；高盛 1,125（2026-08-04）")
inp("fx", "匯率", "NT$／US$", None, SIL.base("fx_twd"), None, "Assumed", "Siliconomics SIF_fx_twd（全庫共用；v0.8.2 前本模型取 32.5）", "—")
REV5 = [33.336, 42.441, 26.832, 30.535, 39.351]
NI5 = [3.859, 6.977, 0.04752, 0.04889, 1.596]
inp("nim5", "近五年平均淨利率（FY2021–25；十年平均的參考）", "%", None, "=AVERAGE(" + ",".join(f"{n}/{v}" for n, v in zip(NI5, REV5)) + ")", None, "Derived",
    SA + "：營收與歸屬母公司淨利 FY2021–25", "十年（2016–2025）營收：未找到（FY2016–20 營收未取得），收斂法依工作單改用 FY2029 × 0.8")

sec("I. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期收斂基準（情境 B 的 FY2032 營收年增；FY2030 起資本支出率穩態更新用；v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（工作單 2026-10-25 11:53 定 0.5，DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（FY2029 與十年平均的中點）", "%", None, 0, None, "Assumed", "十年平均淨利率：未找到，以情境 B FY2029 × 0.8 代替（工作單規則）；本列＝（FY2029＋FY2029 × 0.8）÷ 2", "近五年平均見 nim5（只作參考）")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝十年平均）", "%", None, 0, None, "Assumed", "十年平均淨利率：未找到，以情境 C FY2029 淨利率 × 0.8 代替（工作單規則）", "—")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

# ---------------- v0.4（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0） ----------------
SA_BS = "stockanalysis 資產負債表（百萬新台幣；https://stockanalysis.com/quote/tpe/3189/financials/balance-sheet/；2026-11-05 讀取）"
SA_CF = "stockanalysis 現金流量表（年度，百萬新台幣；https://stockanalysis.com/quote/tpe/3189/financials/cash-flow-statement/；2026-11-05 讀取）"
SA_IS = "stockanalysis 損益表（年度，百萬新台幣；https://stockanalysis.com/quote/tpe/3189/financials/；2026-11-05 讀取）"
FB3Q = "富邦證券 e 點通 景碩資產負債表季表（2026.3Q；https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_3189.djhtm；百萬新台幣；2026-11-05 讀取；資料源為公開資訊觀測站 115 年第三季合併財報）"
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定，取代 Damodaran 表）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", amt="NT$B", shu="十億股", ccy="NT$",
        rf=(0.0198, "Trading Economics 台灣 10 年期公債殖利率 2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）", "Investing.com 台灣 10 年期公債 2026-10-21 2.034%（https://www.investing.com/rates-bonds/taiwan-10-year-bond-yield-historical-data）", "無風險利率（台灣 10 年期公債殖利率，2026-11-04）"),
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取；同 nvidia/ v0.3.2）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」rf＝美國 10 年期＋CRP、g＝MIN(3%, 5%)"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：TW PCB／載板／CCL 同業 10 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 台灣加權指數 ^TWII 迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.4.1 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0078, "Interested-party", "Damodaran Country Risk Premium 表（2026 年 1 月更新）：Taiwan（Moody's Aa3）CRP 0.78%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋CRP，不設股權成本下限；Damodaran 2026-07 更新檔未取得，沿用 2026-01 表"),
        kd=("=rf+0.005", "Assumed", "台灣 10 年期公債＋信用利差 0.5%（Assumed；銀行借款為主，利息費用未取得）", "負債占資本很小，對 WACC 影響很小"),
        tax_w=("=tax", "Derived", "＝In 頁 tax（與 PL 推導區塊同一稅率）", "https://stockanalysis.com/quote/tpe/3189/financials：FY2025 稅前利益率 7.85%；營所稅 20%。NOPAT 各年同用 tax"),
        debt=("=1.864482+3.624794+10.053939", "Verified", "景碩 115 年第三季合併財務報告（安永 2026-10-30 核閱；公開資訊觀測站）附註六.12、六.14、六.16：2026-09-30 短期借款 1,864,482＋一年內到期之長期借款 3,624,794（帳列其他流動負債）＋長期借款 10,053,939 千元", "v0.4.6 以前漏一年內到期之長期借款 3.625（富邦季表列 0）"),
        lease=("=0.038+0.068", "Verified", FB3Q + "：2026-09-30 租賃負債（流動 38＋非流動 68）", "2026-06-30：115"),
        cash=("=17.73+2.238+1.359-1.472-4.428798", "Derived", FB3Q + "：2026-09-30 現金及約當現金 17,730＋透過損益按公允價值衡量之金融資產（流動）2,238＋按攤銷後成本衡量之金融資產（流動）1,359 − 合約負債（非流動）1,472（客戶預付款，類債務扣除）− 存入保證金 4,428.798（景碩 115 年第三季合併財務報告（安永 2026-10-30 核閱；公開資訊觀測站）附註六.17；附註十二.6 列為來自籌資活動之負債，現金流量表列籌資活動，類債務扣除）",
              "與欣興同一處理（客戶預付款與保證金不分流動非流動皆列類債務）；流動合約負債 1,244 已在營運資金比例內。v0.4.6 以前未扣存入保證金（當時性質未查明）"),
        inv=("=0.031+0.053+0.001+0.136", "Verified", FB3Q + "：2026-09-30 非流動金融資產（FVTPL 31＋FVOCI 53＋攤銷後成本 1）＋權益法投資 136", "Sens：不計"),
        mi=("=343.5*(0.02305377/0.2955)*(1-0.2955)", "Derived", "晶碩（6491）上市子公司一律市值（第三輪修正第 1／13 項）：收盤價（6491.TW，Yahoo Finance 日線；錨點 11 月 20 日 343.5，之後隨每週換價更新）× 股數 78.02 百萬股（＝集團持有 23,053,770 股 ÷ 持股 29.55%）× 外部持股 70.45%（景碩 115 年第三季合併財務報告（安永 2026-10-30 核閱；公開資訊觀測站）附註六.30、六.31 與附表）",
           "帳面非控制權益 2026-09-30 9,274（富邦 e 點通 115 年第三季財報；主要為晶碩，其餘子公司很小、併入晶碩市值處理）；盈餘推得的有效持股約 31%（In 頁 nci_sh）與 29.55% 相近；v0.4.6 以前用 11 月 5 日收盤 399.5 × 76.80 百萬股 × 69.67%（晶碩 3Q26 已把庫藏股 1,200 千股轉讓員工）。WACC 權重與 β 重新加槓桿的 E＝景碩市值＋晶碩非控制權益市值（第 12 項）"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=FB3Q,
                  div=(0, "Verified", "wantgoo 除權息表（https://www.wantgoo.com/stock/3189/dividend-policy/ex-dividend；2026-11-05 讀取）：2026 年現金股利 1.518 元，除息 2026-07-02、發放 2026-07-24（早於資產負債表日）", "2026-09-30～12-31 無已宣告股利或買回")),
        dps=("=0.79962/sh_v", "Derived", "景碩 115 年第三季合併財務報告（安永 2026-10-30 核閱；公開資訊觀測站）附註六.20：2026 年發放 FY2025 現金股利 799,620 千元（每股 1.75 元，以當時股數計）÷ 評價用股數 ≈ 每股 1.52 元", "評價日 2026-12-31 到目標時點 2027-12-31 之間假設配發一次、金額與上次相同（Assumed）"),
        sh=("=q_sh", "Verified", "＝In 頁 q_sh（2026-09-30 流通在外股數 526.890 百萬股）", "3Q26 稀釋加權 520,314 千股（期中現增，低於期末）"),
        fc_da=(0.16, "=AVERAGE(5.282/26.832,6.065/30.535,7.159/39.351)", 0.22, "Derived", SA_CF + "：折舊攤銷 5,282／6,065／7,159 ÷ 營收 26,832／30,535／39,351（FY2023–25，含晶碩）＝19.7%／19.9%／18.2%，平均 19.2%", "v0.4.1 起 DCF 的 FY2027–FY2029 折舊改讀 PL 推導區塊自己的折舊排程（tools/fcff_dcf.py v2 da），本值只作長期穩態（fc_da_ss 預設＝本值）"),
        fc_cx=(0.15, "=AVERAGE(10.136/26.832,10.408/30.535,6.117/39.351)", 0.38, "Derived", SA_CF + "：資本支出 10,136／10,408／6,117 ÷ 營收（同上）＝37.8%／34.1%／15.5%，平均 29.1%", "v0.4.1 起 DCF 的 FY2027–FY2029 資本支出改讀 PL 資本支出排程（cx27／cx28／cx29，K6 新廠；tools/fcff_dcf.py v2 cx），之後由 FY2029 比例線性收斂到 fc_cx_ss；本值不進基準；客戶贊助設備若屬實，資本支出偏高估"),
        fc_cx_ss=("=fc_da_ss*(1+g_tv)+0.005", "Assumed", "長期穩態（FY2032）：折舊 ×（1＋g）＋0.5pt（維持性投資略多於折舊）", "FY2029 起由近期比例線性收斂"),
        fc_wc=(-0.05, "=AVERAGE((4.44+2.612+1.445-2.101-4.015-1.091-2.742)/26.832,(5.326+2.981+4.735-2.5-3.551-1.119-3.408)/30.535,(6.901+4.828+0.97-3.9-4.524-1.111-2.142)/39.351)", 0.20, "Derived", SA_BS + "：近三年（FY2023–25 年底）營運資金 ÷ 營收平均；營運資金＝應收＋存貨＋其他應收、預付與其他流動資產 − 應付 − 應計費用 − 流動合約負債 − 其他流動負債＝−5.4%／8.1%／2.6%", "Sens 高 20%＝只計應收＋存貨 − 應付（FY2025 19.9%）；低 −5%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β：自算 TW PCB／載板／CCL 同業中位數，Blume 調整（0.67β＋0.33）", "x", None, 1.683, None, "Derived",
    BETA_SRC + "：TW PCB／載板／CCL 同業 10 家（3037 8046 3189 2383 6274 2368 2313 3044 4958 6213），對 台灣加權指數 ^TWII 迴歸、Hamada 去槓桿、現金修正後中位數 2.02；Blume 調整 0.67 × 2.02＋0.33＝1.683",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。v0.4.1 起 Sens 低／高＝β_u ∓ beta_du（取代中位數 × 0.8 再 Blume＝1.413／Blume 前中位數 2.02）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "—")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v+mi_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v ＋ 非控制權益市值 mi_v)；E 含晶碩非控制權益市值（第三輪修正第 12 項）", "與 WACC 權重同一口徑")

r = 4; INROW = {}
# KS_OVERRIDE（v0.4.4 起；敏感度快照用，kinsus/sens_kinsus.py；「鍵=值;…」，值 @lo／@hi＝In 頁低／高欄；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("KS_OVERRIDE", "").split(";") if "=" in kv)
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:   # v0.4.4：敏感度快照用覆寫（kinsus/sens_kinsus.py；正式建置不設 KS_OVERRIDE）
        ov = OVR[key]
        base = {"@lo": lo, "@hi": hi}[ov] if ov.startswith("@") else float(ov)
        assert base is not None, (key, ov)
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    INROW[key] = r; r += 1
for k in TP_KEYS:
    for c in range(1, 10): IN.cell(INROW[k], c).fill = KEY
for col, w in zip("ABCDEFGHI", [12, 60, 10, 9, 11, 9, 18, 80, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — FY2025 實績、1Q26／2Q26／3Q26 實績與 FY2026 錨點（十億新台幣；EPS 新台幣、基本；股數十億股）。藍字＝輸入；黑字＝公式"
Q["A2"] = "FY2026 錨點＝1Q、2Q、3Q26 財報實績＋4Q26 假設。3Q26 財報 2026-10-30 公布（v0.3 滾入）：E 欄營收、毛利為單季實績；營業利益、稅前、本期淨利、歸屬母公司淨利＝前三季累計 − 1H26；EPS 4.60 為公司公告數，股數由此推得"
hdr(Q, 3, ["項目", "FY2025A", "1Q26（實績）", "2Q26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "stockanalysis 年度與季損益表（公司財報轉載）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2="—", ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"G{r}"] = ann or f"=SUM(C{r}:F{r})"; Q[f"G{r}"].number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, s1); Q.cell(r, 10, s2)
qrow(4, "營收", {"B": 39.351, "C": 11.105, "D": 12.496, "E": "=q3_rev", "F": "=E4*(1+q4_g)"}, tag="Verified／Assumed（4Q）", s2="FY2025 393.51 億（nstock 同）；1Q26 111.05 億（brodog 同）；1H26＝前 9 月 381.41 − 3Q（TechNews）")
qrow(5, "毛利", {"B": 8.314, "C": 2.349, "D": 3.261, "E": "=E4*q3_gm", "F": "=F4*q4_gm"}, tag="Verified／Assumed", s2="2Q26 毛利率 26.09%（nstock 同；經濟日報 26.1%）")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEFG"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="FY2025 21.1%（brodog 同）")
qrow(7, "營業費用", {c: f"={c}5-{c}8" for c in "BCD"} | {"E": "=q3_opx", "F": "=q4_opx"}, tag="Derived／Assumed", s1="毛利 − 營業利益")
qrow(8, "營業利益", {"B": 2.670, "C": 0.89064, "D": 1.679, "E": "=E5-E7", "F": "=F5-F7"}, tag="Verified／Derived", s2="2Q26 營業利益率 13.43%（nstock 同）")
qrow(9, "營業外淨額", {c: f"={c}10-{c}8" for c in "BCDE"} | {"F": "=q_nonop"}, tag="Derived／Assumed", s1="稅前利益 − 營業利益")
qrow(10, "稅前利益", {"B": 3.087, "C": 0.96446, "D": 1.784, "E": "=6.000459-C10-D10", "F": "=F8+F9"}, tag="Verified／Derived", s2="3Q26＝前三季稅前 60.00 億 − 1H26（公司 2026-10-30）")
qrow(11, "所得稅", {"B": 0.36988, "C": 0.08866, "D": 0.10087, "E": "=E10-(5.320689-C12-D12)", "F": "=F10*q_tax"}, tag="Verified／Derived／Assumed", s2="3Q26＝稅前 − （前三季本期淨利 53.21 億 − 1H26）")
qrow(12, "合併淨利（含非控制權益）", {c: f"={c}10-{c}11" for c in "BCDEF"}, tag="Derived", s1="稅前 − 所得稅", s2="stockanalysis：FY2025 27.17、1Q26 8.76、2Q26 16.83 億")
qrow(13, "非控制權益（主要為晶碩）", {c: f"={c}12-{c}14" for c in "BCDE"} | {"F": "=F19*nm_lens*nci_sh"}, tag="Derived", s1="合併淨利 − 歸屬母公司淨利；3Q、4Q26＝晶碩營收 × 晶碩淨利率 × 非控制比例",
     s2="stockanalysis：FY2025 11.21、1Q26 3.27、2Q26 3.73 億")
qrow(14, "歸屬母公司淨利", {"B": 1.596, "C": 0.54923, "D": 1.311, "E": "=4.247778-C14-D14", "F": "=F12-F13"}, tag="Verified／Derived", s2="WR10：8 月自結 EPS 1.55".replace("WR10", WR10))
qrow(15, "加權股數（十億股）", {"B": "=B14/B16", "C": "=C14/C16", "D": "=D14/D16", "E": "=E14/E16", "F": "=q_sh"}, ann="=AVERAGE(C15:F15)", tag="Derived", s1="淨利 ÷ EPS", s2="2026 年初現增 7,000 萬股（每股 145 元）")
qrow(16, "EPS（基本）", {"B": 3.51, "C": 1.17, "D": 2.57, "E": 4.60, "F": "=F14/F15"}, fmt="0.00", ann="=G14/G15", tag="Verified／Derived", s2="FY2025 3.51（wantgoo 同）；1H26 3.74（nstock、經濟日報同）；3Q26 4.60（公司 3Q26 綜合損益表；前三季 8.38）")
qrow(17, "折舊攤提（年度）", {"B": "=1.709+1.772+1.787+1.890", "G": "=da26"}, ann="", tag="Verified／Derived", s1="stockanalysis 季現金流量表（四季加總）", s2="EBITDA 口徑 71.08 億")
qrow(18, "資本支出（年度）", {"B": "=2.368+1.277+1.080+1.391", "G": "=capex26"}, ann="", tag="Verified／Assumed", s1="FY2025：stockanalysis 季現金流量表（四季加總）；FY2026：In 頁 capex26", s2="—")
qrow(19, "晶碩營收（合併於景碩）", {"B": 7.039, "C": 1.886, "D": 2.115, "E": "=q3_lens", "F": "=q4_lens"}, tag="Verified／Assumed", s1=SA6491, s2="FY2025 70.39 億（優分析同）")
Q.cell(21, 1, "FY2026 產品別（錨點營收 × In 頁 C 節占比；晶碩取實績＋假設）").font = BOLD
for i, (lab, f) in enumerate((("ABF 載板", "=G4*mx_abf"), ("BT 與其他載板（含類載板）", "=G4-G22-G24"), ("晶碩（隱形眼鏡）", "=G19")), 22):
    Q.cell(i, 1, lab); Q[f"G{i}"] = f; Q[f"G{i}"].number_format = "#,##0.000"; Q.cell(i, 8, "Derived")
Q.cell(26, 1, "檢查（參考；校準未使用券商數字）").font = BOLD
checks = [("1H26 營收 自算 − （前 9 月累計 38.141 − 3Q26）（應為 0）", "=C4+D4-(38.141-q3_rev)", "0.000"),
          ("FY2026 營收年增", "=G4/B4-1", "0.0%"),
          ("FY2026 歸屬母公司淨利 ÷ 合併淨利", "=G14/G12", "0.0%"),
          ("FY2026 EPS ÷ 永豐 13.21 − 1", "=G16/13.21-1", "0.0%"),
          ("3Q26 EPS（實績）÷ 永豐估 4.29 − 1", "=E16/4.29-1", "0.0%"),
          ("4Q26 EPS ÷ 永豐估 5.39 − 1", "=F16/5.39-1", "0.0%"),
          ("4Q26 營收年化 ÷ FY2026 營收（漲價年度化 carry 的對照）", "=F4*4/G4", "0.00")]
for i, (lab, f, fm) in enumerate(checks, 27):
    Q.cell(i, 1, lab); Q[f"B{i}"] = f; Q[f"B{i}"].number_format = fm
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("nonop", 9), ("nic", 12), ("nci", 13), ("ni", 14), ("sh", 15), ("eps", 16), ("da", 17), ("cx", 18), ("lens", 19)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$G${rr}")
for nm, rr in (("abf", 22), ("bt", 23)):
    defname(f"a26_{nm}", f"Q!$G${rr}")
defname("a26_shend", "Q!$F$15")
Q.column_dimensions["A"].width = 64
for c in "BCDEFG": Q.column_dimensions[c].width = 14
Q.column_dimensions["H"].width = 26; Q.column_dimensions["I"].width = 60; Q.column_dimensions["J"].width = 64
Q.freeze_panes = "B4"

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029); F3 = (2027, 2028, 2029)
def units_f(g, y):
    return f"u_{g}_{y % 100}" if y <= 2028 else f"u_{g}_28*(1+g29_{g})"
DEFP = dict(scn="A", ga="g_asp", pp="ibpp_{y}", vot="v_ot", shnv="sh_nv_{y}", shot="sh_ot_{y}", shcpu="sh_cpu_{y}", cpur="cpu_r", vcpu="v_cpu",
            aiabf="ai_abf", elo="el_o", gnai="g_nai", cap="cap_{y}", gmix="g_mix", carry="carry", gbt="g_bt{y}_{s}", glens="g_lens",
            ftabf="ft_abf", ftbt="ft_bt", ftlens="ft_lens", cx="cx{y}", life="life", phi="phi", nonop="nonop{y}", tax="tax", nml="nm_lens",
            mf="1", fg="fade_g{s}", fm="fade_m{s}")
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # v0.4.4 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 產業量 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["mf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    p = lambda k, y=None: P[k].format(y=(y % 100 if y else ""), s=s)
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
    um = lambda y: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
    mf = lambda y: "" if y == 2026 else f"*{P['mf'][y] if isinstance(P['mf'], dict) else P['mf']}"   # v0.13：mf 可為年別 dict（Wattonomics 錨定）
    sec_("A. AI 加速器與 NVIDIA CPU 載板（口徑與 Ibiden、欣興、南電一致；D 欄＝FY2026 校準年）")
    row("unv", "NVIDIA 加速器顆數 × 情境係數", "百萬顆", {FC[y]: "=(" + "+".join(units_f(g, y) for g in NV) + f")*{um(y)}{mf(y)}" for y in BU}, note="markets/network In：Blackwell、Rubin、Rubin Ultra、Hopper")
    row("uot", "非 NVIDIA 加速器顆數 × 情境係數", "百萬顆", {FC[y]: "=(" + "+".join(units_f(g, y) for g in OT) + f")*{um(y)}{mf(y)}" for y in BU}, note="AMD、TPU、Trainium、其他 ASIC")
    row("ucpu", "NVIDIA CPU（Grace／Vera）顆數 ＝ NVIDIA 加速器 × CPU 比例", "百萬顆", {FC[y]: f"={FC[y]}{R['unv']}*{P['cpur']}" for y in BU}, note="In 頁 cpu_r（Analogy：NVL72 每 2 顆 GPU 配 1 顆 CPU）")
    row("idx", "每顆載板面積與層數指數（FY2026＝1）", "x", {"D": "=1", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['ga']})" for y in F3}}, "0.000", note="Ibiden 模型 g_asp（Analogy）")
    row("pp", "ABF 價格溢價指數（全市場；FY2026＝1）", "x", {"D": "=1", **{FC[y]: f"={p('pp', y)}" for y in F3}}, "0.00", note="In 頁 ibpp（本模型自存；Assumed）")
    row("cy", "景碩漲價年度化（CY2026 基期；FY2026＝1）", "x", {"D": "=1", **{FC[y]: f"=1+{P['carry']}" for y in F3}}, "0.00", note="In 頁 carry（Assumed）")
    row("v", "每顆 NVIDIA 加速器載板金額（全市場）＝ FY2026 金額 × 面積層數 × 溢價", "US$／顆", {FC[y]: f"=v26*{FC[y]}{R['idx']}*{FC[y]}{R['pp']}" for y in BU}, "#,##0.0", note="FY2026 金額取自 Ibiden 模型 Units 頁（權威）")
    row("shnv", "景碩份額：NVIDIA 加速器（GPU）載板", "%", {FC[y]: f"={p('shnv', y)}" for y in BU}, "0.0%")
    row("shot", "景碩份額：非 NVIDIA 加速器載板（金額）", "%", {FC[y]: f"={p('shot', y)}" for y in BU}, "0.0%")
    row("shcpu", "景碩份額：NVIDIA CPU 載板", "%", {FC[y]: f"={p('shcpu', y)}" for y in BU}, "0.0%")
    row("accu", "景碩加速器與 CPU 載板營收 ＝（NVIDIA × 金額 × 份額 ＋ 非 NVIDIA × 金額 × v_ot × 份額 ＋ CPU × 金額 × v_cpu × 份額）× 漲價年度化", "US$M",
        {FC[y]: f"=({FC[y]}{R['unv']}*{FC[y]}{R['v']}*{FC[y]}{R['shnv']}+{FC[y]}{R['uot']}*{FC[y]}{R['v']}*{P['vot']}*{FC[y]}{R['shot']}+{FC[y]}{R['ucpu']}*{FC[y]}{R['v']}*{P['vcpu']}*{FC[y]}{R['shcpu']})*{FC[y]}{R['cy']}" for y in BU}, "#,##0")
    row("acc", "景碩加速器與 CPU 載板營收（新台幣）", "NT$B", {FC[y]: f"={FC[y]}{R['accu']}*fx/1000" for y in BU}, "#,##0.00")
    sec_("B. ABF 需求與產能（營收＝MIN（需求, 產能））")
    row("ai0", "AI 載板需求（FY2026＝ABF × AI 占比）", "NT$B", {"D": f"=a26_abf*{P['aiabf']}"}, "#,##0.00", note="高盛：2026 年 AI 約占總營收 10%")
    row("oai", "其他 AI 載板需求（網通 ASIC、交換器、FPGA）", "NT$B", {"D": f"=D{R['ai0']}-D{R['acc']}",
        **{FC[y]: f"=$D{r}*(swm_{y % 100}/swm_26)^{P['elo']}*{um(y)}{mf(y)}*{FC[y]}{R['pp']}*{FC[y]}{R['cy']}" for y in F3}}, "#,##0.00",
        note="FY2026＝校準殘差（Derived）；之後 × 交換晶片與交換器市場成長 ^ 彈性 × 情境係數 × 溢價")
    row("nai", "非 AI ABF 需求（伺服器與 PC CPU、基地台 FPGA；含漲價年度化）", "NT$B", {"D": f"=a26_abf-D{R['ai0']}", **{FC[y]: f"=$D{r}*(1+{P['gnai']})^{y - 2026}*{FC[y]}{R['cy']}" for y in F3}}, "#,##0.00",
        note="景碩 4Q26 ABF 漲價為全面性（非只 AI），故非 AI 也乘漲價年度化；不乘全市場溢價")
    row("dem", "ABF 需求合計", "NT$B", {FC[y]: f"={FC[y]}{R['acc']}+{FC[y]}{R['oai']}+{FC[y]}{R['nai']}" for y in BU}, "#,##0.00")
    row("cap", "ABF 產能上限（FY2026 營收 × 產能指數 × 組合 × 溢價 × 漲價年度化）", "NT$B", {"D": "=a26_abf", **{FC[y]: f"=$D{R['dem']}*{p('cap', y)}*(1+{P['gmix']})^{y - 2026}*{FC[y]}{R['pp']}*{FC[y]}{R['cy']}" for y in F3}}, "#,##0.00",
        note="2026 年 ABF 稼動率約 85–95%，以 FY2026 營收為產能基準")
    row("abf", "ABF 載板營收 ＝ MIN（需求, 產能）", "NT$B", {"D": "=a26_abf", **{FC[y]: f"=MIN({FC[y]}{R['dem']},{FC[y]}{R['cap']})" for y in F3}}, "#,##0.00")
    row("fill", "需求滿足率（營收 ÷ 需求；< 100% 表示產能受限）", "%", {FC[y]: f"={FC[y]}{R['abf']}/{FC[y]}{R['dem']}" for y in BU}, "0.0%")
    row("aisub", "AI 載板營收（加速器、CPU＋其他 AI，乘滿足率）", "NT$B", {FC[y]: f"=({FC[y]}{R['acc']}+{FC[y]}{R['oai']})*{FC[y]}{R['fill']}" for y in BU}, "#,##0.00")
    row("accsh", "加速器與 CPU 載板 ÷ AI 載板", "%", {FC[y]: f"={FC[y]}{R['acc']}/({FC[y]}{R['acc']}+{FC[y]}{R['oai']})" for y in BU}, "0.0%")
    sec_("C. 其他產品與合計")
    row("bt", "BT 與其他載板（情境別年增；公司特有）", "NT$B", {"D": "=a26_bt", **{FC[y]: f"={FC[y - 1]}{r}*(1+{p('gbt', y)})" for y in F3}}, "#,##0.00", note="BT 成長以漲價為主；記憶體占 BT 需求逾五成")
    row("lens", "晶碩（隱形眼鏡）", "NT$B", {"C": "=a25_lens", "D": "=a26_lens", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['glens']})" for y in F3}}, "#,##0.00", note="與 AI 無關；三情境相同")
    row("rev", "營收", "NT$B", {"C": "=a25_rev", **{FC[y]: f"={FC[y]}{R['abf']}+{FC[y]}{R['bt']}+{FC[y]}{R['lens']}" for y in BU}}, "#,##0.0")
    row("segchk", "檢查：分部合計（ABF＋BT 與其他＋晶碩）− 合併營收（FY2026 錨點起）", "NT$B", {FC[y]: f"={FC[y]}{R['abf']}+{FC[y]}{R['bt']}+{FC[y]}{R['lens']}-{FC[y]}{R['rev']}" for y in BU}, "0.000")
    row("g", "營收年增", "%", {FC[y]: f"={FC[y]}{R['rev']}/{FC[y - 1]}{R['rev']}-1" for y in FYS[1:]}, "0.0%")
    row("abfsh", "ABF ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['abf']}/{FC[y]}{R['rev']}" for y in BU}, "0.0%")
    row("aish", "AI 載板 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['aisub']}/{FC[y]}{R['rev']}" for y in BU}, "0.0%", note="高盛：2026 年約 10%、2027 年 15–20%（公司口徑）")
    sec_("D. 折舊、毛利與損益")
    row("cx", "資本支出", "NT$B", {"C": "=a25_cx", "D": "=capex26", **{FC[y]: f"={p('cx', y)}" for y in F3}}, "#,##0.0")
    row("da", "折舊攤提 ＝ 前一年 ×（1 − 1／年限）＋ 前一年資本支出 ÷ 年限", "NT$B", {"C": "=a25_da", "D": "=da26",
        **{FC[y]: f"={FC[y - 1]}{r}*(1-1/{P['life']})+{FC[y - 1]}{R['cx']}/{P['life']}" for y in F3}}, "#,##0.0", note="新產能前一年投入、當年開始折舊（近似）")
    row("dar", "折舊 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['da']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    row("prem", "ABF 漲價溢價營收（相對 FY2026 價格；全數落在毛利）", "NT$B", {FC[y]: f"={FC[y]}{R['fill']}*(({FC[y]}{R['acc']}+{FC[y]}{R['oai']})*(1-1/({FC[y]}{R['pp']}*{FC[y]}{R['cy']}))+{FC[y]}{R['nai']}*(1-1/{FC[y]}{R['cy']}))" for y in F3}, "#,##0.00",
        note="AI 載板 ×（1 − 1／（溢價 × 漲價年度化））＋ 非 AI ABF ×（1 − 1／漲價年度化），乘滿足率")
    row("gp", "毛利 ＝ FY2026 ＋ ABF 現金毛利增量 ＋ BT 現金毛利增量 ＋ 晶碩現金毛利增量 ＋ 溢價 − 折舊增量", "NT$B", {"C": "=a25_gp", "D": "=a26_gp",
        **{FC[y]: (f"=$D{r}+{P['ftabf']}*({FC[y]}{R['abf']}-{FC[y]}{R['prem']}-$D{R['abf']})+{P['ftbt']}*({FC[y]}{R['bt']}-$D{R['bt']})+{P['ftlens']}*({FC[y]}{R['lens']}-$D{R['lens']})"
                   f"+{FC[y]}{R['prem']}-({FC[y]}{R['da']}-$D{R['da']})") for y in F3}}, "#,##0.00", note="流通率為現金毛利口徑；折舊另計")
    row("gm", "毛利率", "%", {FC[y]: f"={FC[y]}{R['gp']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("opx", "營業費用", "NT$B", {"C": "=a25_opx", "D": "=a26_opx", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['phi']}*{FC[y]}{R['g']})" for y in F3}}, "#,##0.00")
    row("oi", "營業利益", "NT$B", {FC[y]: f"={FC[y]}{R['gp']}-{FC[y]}{R['opx']}" for y in FYS}, "#,##0.00")
    row("oim", "營業利益率", "%", {FC[y]: f"={FC[y]}{R['oi']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("nonop", "營業外淨額", "NT$B", {"C": "=a25_nonop", "D": "=a26_nonop", **{FC[y]: f"={p('nonop', y)}" for y in F3}}, "#,##0.00")
    row("pti", "稅前利益", "NT$B", {FC[y]: f"={FC[y]}{R['oi']}+{FC[y]}{R['nonop']}" for y in FYS}, "#,##0.00")
    row("tax", "所得稅", "NT$B", {FC[y]: f"={FC[y]}{R['pti']}*{P['tax']}" for y in F3}, "#,##0.00")
    row("nic", "合併淨利（含非控制權益）", "NT$B", {"C": "=a25_nic", "D": "=a26_nic", **{FC[y]: f"={FC[y]}{R['pti']}-{FC[y]}{R['tax']}" for y in F3}}, "#,##0.00")
    row("nci", "非控制權益 ＝ 晶碩營收 × 晶碩淨利率 × 非控制比例", "NT$B", {"C": "=a25_nci", "D": "=a26_nci", **{FC[y]: f"={FC[y]}{R['lens']}*{P['nml']}*nci_sh" for y in F3}}, "#,##0.00",
        note="景碩對晶碩的有效持股約 31%（In 頁 nci_sh，Derived）")
    row("ni", "歸屬母公司淨利", "NT$B", {"C": "=a25_ni", "D": "=a26_ni", **{FC[y]: f"={FC[y]}{R['nic']}-{FC[y]}{R['nci']}" for y in F3}}, "#,##0.00")
    row("shr", "加權股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", "E": "=a26_shend*(1+sh_g)", **{FC[y]: f"={FC[y - 1]}{r}*(1+sh_g)" for y in (2028, 2029)}}, "0.0000")
    row("eps", "EPS（基本）", "NT$", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['shr']}" for y in FYS}, "0.00")
    row("epsg", "EPS 年增", "%", {FC[y]: f"={FC[y]}{R['eps']}/{FC[y - 1]}{R['eps']}-1" for y in FYS[1:]}, "0.0%")
    row("nim", "淨利率（歸屬母公司淨利 ÷ 營收）", "%", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    row("cxr", "資本支出 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['cx']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    row("fcf", "股東現金流 ＝ 淨利 ＋ 折舊 − 資本支出", "NT$B", {FC[y]: f"={FC[y]}{R['ni']}+{FC[y]}{R['da']}-{FC[y]}{R['cx']}" for y in BU}, "#,##0.00",
        note="不含營運資金變動；折舊與資本支出為合併數（含晶碩），淨利為歸屬母公司")
    row("fps", "每股股東現金流", "NT$", {FC[y]: f"={FC[y]}{R['fcf']}/{FC[y]}{R['shr']}" for y in BU}, "0.00")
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
        ws[f"{c}{R['dar']}"] = f"=$G{R['dar']}"
        ws[f"{c}{R['da']}"] = f"={c}{R['rev']}*{c}{R['dar']}"
        ws[f"{c}{R['cxr']}"] = f"=$G{R['cxr']}+($G{R['dar']}*(1+tp_g)^({P['life']}/2)-$G{R['cxr']})*{k}/3"
        ws[f"{c}{R['cx']}"] = f"={c}{R['rev']}*{c}{R['cxr']}"
        ws[f"{c}{R['fcf']}"] = f"={c}{R['ni']}+{c}{R['da']}-{c}{R['cx']}"
        ws[f"{c}{R['fps']}"] = f"={c}{R['fcf']}/{c}{R['shr']}"
        for key, fm in (("g", "0.0%"), ("rev", "#,##0.0"), ("nim", "0.00%"), ("ni", "#,##0.00"), ("shr", "0.0000"), ("eps", "0.00"), ("epsg", "0.0%"),
                        ("dar", "0.0%"), ("da", "#,##0.0"), ("cxr", "0.0%"), ("cx", "#,##0.0"), ("fcf", "#,##0.00"), ("fps", "0.00")):
            ws[f"{c}{R[key]}"].number_format = fm; ws[f"{c}{R[key]}"].fill = FADEFILL
    ws.cell(R["rev"], 11, "FY2030 起為收斂法：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到），非驅動因子推導")
    ws.cell(R["cxr"], 11, "FY2030 起：資本支出率由 FY2029 線性收斂到 折舊率 ×（1＋tp_g）^（年限／2）（穩態更新）；折舊率維持 FY2029")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 景碩損益（十億新台幣；EPS 新台幣、基本；歸屬母公司）。FY2025A 實績、FY2026 錨點（1–3Q26 財報實績＋4Q26 假設；三情境相同；v0.3），FY2027–FY2029 由驅動因子推導，FY2030 起為收斂法。三情境各一個完整推導區塊（本頁下方），頂端為摘要"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A（順利）：tsmc 顆數係數 A（基準）；BT 與其他載板年增 28%／10%／5%",
         "B": "情境 B（平平）：tsmc 顆數係數 B（CY2028 ×0.8、CY2029 ×0.85）；BT 與其他載板年增 20%／5%／3%",
         "C": "情境 C（不如預期）：tsmc 顆數係數 C（CY2028 ×"+f"{TS['um28_C'][0]:.2f}、CY2029 ×{TS['um29_C'][0]:.2f}"+"）；BT 與其他載板年增 12%／0%／−3%"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("abf", "  ABF 載板", "NT$B", "#,##0.0"), ("aisub", "  AI 載板", "NT$B", "#,##0.0"),
        ("fill", "  ABF 需求滿足率", "%", "0.0%"), ("gm", "毛利率", "%", "0.00%"), ("da", "  折舊攤提", "NT$B", "#,##0.0"), ("oim", "營業利益率", "%", "0.00%"),
        ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("nim", "  淨利率", "%", "0.00%"), ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
LONGK = ("rev", "g", "ni", "nim", "eps", "epsg", "da")
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in SUMK:
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS + (FADE if key in LONGK else ()):
            if key in ("g", "epsg") and y == 2025: continue
            if key in ("abf", "aisub", "fill") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
            if y in FADE: PL[f"{FC[y]}{sr}"].fill = FADEFILL
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
IN.cell(INROW["fade_mA"], 5, f"=PL!G{SUMR[('A', 'nim')]}")
IN.cell(INROW["fade_mB"], 5, f"=(PL!G{SUMR[('B', 'nim')]}+PL!G{SUMR[('B', 'nim')]}*0.8)/2")
IN.cell(INROW["fade_mC"], 5, f"=PL!G{SUMR[('C', 'nim')]}*0.8")
for k in ("fade_mA", "fade_mB", "fade_mC"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（NT$B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  三情境：EPS 差（NT$）", "+".join(f"ABS(D{PB[s]['eps']}-a26_eps)" for s in SC)),
               ("  情境 A：其他 AI 載板 FY2026 應 > 0（1＝是）", f"IF(D{PB['A']['oai']}>0,0,1)")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 66; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13
PL.cell(2, 1, "灰底＝FY2030–FY2032 收斂法（上游顆數只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 I 節），非驅動因子推導")
# 自由現金流（算力收支 2026-10-25 請求；地圖依列標籤讀取）：表頭列＋一列（三情境 × FY2026–FY2032）
FCF_YRS = (2026, 2027, 2028, 2029, 2030, 2031, 2032)
fh = max(PB[s]["end"] for s in SC) + 2; FCF_ROW = fh + 1
PL.cell(fh, 1, "項目（自由現金流；欄＝年度 × 情境，FY2026 為錨點年、FY2030 起為收斂法）").font = BOLD
PL.cell(fh, 2, "單位").font = BOLD
_col = 3
for s_ in SC:
    for y_ in FCF_YRS:
        PL.cell(fh, _col, f"FY{y_} {s_}").font = BOLD
        c_ = PL.cell(FCF_ROW, _col, f"={FC[y_]}{PB[s_]['fcf']}"); c_.number_format = "#,##0.0"
        if y_ >= 2030: c_.fill = FADEFILL
        _col += 1
PL.cell(fh, _col, "說明").font = BOLD
PL.cell(FCF_ROW, 1, "自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）"); PL.cell(FCF_ROW, 2, "NT$B")
PL.cell(FCF_ROW, _col, "取自本頁各情境推導區塊的「股東現金流」列（歸屬母公司淨利＋合併折舊 − 合併資本支出；FY2030 起資本支出率收斂到穩態更新）；不進 EPS")

# ---------------- Units：份額合計檢查（與 Ibiden、欣興、南電同口徑） ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 景碩在 AI 加速器與 NVIDIA CPU 載板的份額與每顆金額（口徑與 Ibiden、欣興、南電模型一致；情境 A）。份額合計＝Ibiden（ibiden/dist）＋欣興（unimicron/dist）＋南電（nanya_pcb/dist）＋景碩，其餘為三星電機、AT&S 等"
A_ = PB["A"]; cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ibrel = lambda y: "1" if y == 2026 else f"ibrel_{y % 100}"
UKEYS = ["unv", "uot", "ucpu", "v", "shnv", "ibnv", "unnv", "npnv", "sumnv", "shot", "ibot", "unot", "npot", "sumot", "shcpu", "pu", "accu", "aisub", "itr", "pgw"]
UR = {k: 4 + i for i, k in enumerate(UKEYS)}
UDEF = {
    "unv": ("NVIDIA 加速器顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['unv']}", "#,##0.00", "markets/network"),
    "uot": ("非 NVIDIA 加速器顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['uot']}", "#,##0.00", ""),
    "ucpu": ("NVIDIA CPU（Grace／Vera）顆數", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['ucpu']}", "#,##0.00", "NVIDIA 加速器 × cpu_r（Analogy）"),
    "v": ("每顆 NVIDIA 加速器載板金額（全市場）", "US$", lambda y: f"=PL!{FC[y]}{A_['v']}", "#,##0", "Ibiden 模型 Units 頁同值（FY2026 校準 × 面積層數 × 溢價）"),
    "shnv": ("景碩份額：NVIDIA（GPU）", "%", lambda y: f"=PL!{FC[y]}{A_['shnv']}", "0.0%", "Assumed（輝達出資擴產；受四家合計 ≤ 100% 限制）"),
    "ibnv": ("Ibiden 份額：NVIDIA（70% × Ibiden 份額相對值）", "%", lambda y: f"=ib_sh26*{ibrel(y)}", "0.0%", "Ibiden 模型"),
    "unnv": ("欣興份額：NVIDIA", "%", lambda y: f"=un_nv_{y % 100}", "0.0%", "欣興模型"),
    "npnv": ("南電份額：NVIDIA", "%", lambda y: f"=np_nv_{y % 100}", "0.0%", "南電模型"),
    "sumnv": ("合計：Ibiden＋欣興＋南電＋景碩（NVIDIA）", "%", lambda y: "=" + "+".join(f"{cyc(y)}{UR[k]}" for k in ("shnv", "ibnv", "unnv", "npnv")), "0.0%", "應 ≤ 100%；其餘為三星電機等"),
    "shot": ("景碩份額：非 NVIDIA（金額）", "%", lambda y: f"=PL!{FC[y]}{A_['shot']}", "0.0%", "Assumed"),
    "ibot": ("Ibiden 份額：非 NVIDIA（Ibiden 權重 × 份額相對值 ÷ v_ot）", "%", lambda y: f"=ib_w_ot*{ibrel(y)}/v_ot", "0.0%", "與欣興、南電模型同算法"),
    "unot": ("欣興份額：非 NVIDIA（金額）", "%", lambda y: f"=un_ot_{y % 100}", "0.0%", "欣興模型"),
    "npot": ("南電份額：非 NVIDIA（金額）", "%", lambda y: f"=np_ot_{y % 100}", "0.0%", "南電模型"),
    "sumot": ("合計：Ibiden＋欣興＋南電＋景碩（非 NVIDIA）", "%", lambda y: "=" + "+".join(f"{cyc(y)}{UR[k]}" for k in ("shot", "ibot", "unot", "npot")), "0.0%", "應 ≤ 100%；其餘為三星電機、AT&S"),
    "shcpu": ("景碩份額：NVIDIA CPU（Grace／Vera）", "%", lambda y: f"=PL!{FC[y]}{A_['shcpu']}", "0.0%", "公司與券商說法（Interested-party）；其餘主要為 Ibiden"),
    "pu": ("每顆 NVIDIA 加速器的景碩營收（GPU＋CPU 載板）", "US$", lambda y: f"=PL!{FC[y]}{A_['v']}*(PL!{FC[y]}{A_['shnv']}+cpu_r*v_cpu*PL!{FC[y]}{A_['shcpu']})*PL!{FC[y]}{A_['cy']}", "#,##0.0", "Ibiden、欣興、南電對照值見各自 dist Units 頁"),
    "accu": ("景碩加速器與 CPU 載板營收", "US$M", lambda y: f"=PL!{FC[y]}{A_['accu']}", "#,##0", ""),
    "aisub": ("景碩 AI 載板營收（含網通 ASIC 等其他 AI）", "NT$B", lambda y: f"=PL!{FC[y]}{A_['aisub']}", "#,##0.0", ""),
    "itr": ("景碩 AI 載板營收 ÷ AI IT 資本支出", "%", lambda y: f"=PL!{FC[y]}{A_['aisub']}/fx/itc_{y % 100}", "0.000%", "× 每 GW IT capex 即每 GW 營收"),
    "pgw": ("每 GW 景碩 AI 載板營收（VR200 每 GW IT capex 37.59B）", "US$M", lambda y: f"=PL!{FC[y]}{A_['aisub']}/fx/itc_{y % 100}*37.59*1000", "#,##0", "Tokenomics IF_CapexIT（VR200 基準，經橋接表；與 Ibiden、欣興、南電模型相同係數）")}
for key in UKEYS:
    lab, unit, f, fmt, note = UDEF[key]; ur = UR[key]
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note)
UN_NOTE = 4 + len(UKEYS) + 1
UN.cell(UN_NOTE, 1, "讀法：景碩的 AI 曝險以 NVIDIA CPU（Grace→Vera）載板為主，GPU 與 ASIC 加速器載板份額小；輝達 2026-11-18 出資逾 10 億美元擴充幼獅廠後，GPU 份額 2028–29 年上調到 7%／8%（假設），上限是四家合計不超過 100%。券商說的 15–20% 要由 Ibiden 或欣興讓出份額才成立，只列敏感度。").font = BOLD
UN.column_dimensions["A"].width = 60; UN.column_dimensions["B"].width = 10
for c in "CDEF": UN.column_dimensions[c].width = 13
UN.column_dimensions["G"].width = 66

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考"
V["A2"] = "循環位置：景碩不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照 Ibiden、欣興、南電；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 53
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-10-22 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "#,##0"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（stockanalysis，10-22）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis，價格日期 10-22）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 情境差只來自 BT 與其他載板年增（顆數係數從 CY2028 開始）"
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
for x in (0.75, 1.0, 1.1, 1.21, 1.5):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    for j, s in enumerate(SC):
        V.cell(vr, 2 + j, f"=px*A{vr}/PL!F{SUMR[(s, 'eps')]}").number_format = "0.0"
    V.cell(vr, 5, "=pe_mid").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝一年約 21%。所需倍數愈高，現價愈依賴「Vera CPU 載板份額、ABF 漲價延續、K6 新產能如期開出」。本版未做先驗，無 Andy 合理 P/E 對照。")
WMT_NOTE = vr
# 十年 P/E：stockanalysis 年度 P/E（FY2021–25）；自算＝digrin 12 月未調整股價 ÷ 年度 EPS（wantgoo）；2019 EPS 為負，不計
PE_SA = [None, None, None, None, None, 27.22, 6.78, 953.58, 943.41, 45.51]
PX_DEC = [71.20, 54.20, 43.60, 51.80, 80.90, 233.0, 104.50, 99.70, 101.0, 159.0]
EPS_H = [5.01, 1.10, 0.78, -4.52, 1.21, 8.56, 15.47, 0.11, 0.11, 3.51]
PE_SELF = [None if e_ <= 0 else f"={p_}/{e_}" for p_, e_ in zip(PX_DEC, EPS_H)]
T10 = vr + 2
V.cell(T10, 1, "5. 十年 P/E（2016–2025 年底；兩來源平均，分位排名用；2019 年 EPS 為負，P/E 無意義，不計）").font = BOLD
hdr(V, T10 + 1, ["年底", "兩來源平均 P/E", "stockanalysis", "自算"])
RB0 = T10 + 16
for i, y in enumerate(range(2016, 2026)):
    rr = T10 + 2 + i
    V.cell(rr, 1, str(y))
    if PE_SELF[i] is not None:
        V.cell(rr, 2, f"=AVERAGE(C{rr}:D{rr})").number_format = "0.00"
        V.cell(rr, 3, f'=IF(ISNUMBER(B{RB0 + 5 + i}),B{RB0 + 5 + i},"")').number_format = "0.00"
        V.cell(rr, 4, f'=IF(ISNUMBER(C{RB0 + 5 + i}),C{RB0 + 5 + i},"")').number_format = "0.00"
    else:
        V.cell(rr, 5, "不計（EPS 為負，P/E 無意義）")
PE10 = f"$B${T10 + 2}:$B${T10 + 11}"
V.cell(T10 + 12, 1, "年數"); V[f"B{T10 + 12}"] = f"=COUNT({PE10})"
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "stockanalysis（年度 P/E）", "vals": PE_SA, "tag": "Interested-party（資料商；只有 2021–2025 共 5 年）"},
    {"label": "自算（digrin 12 月未調整股價 ÷ 年度 EPS）", "vals": PE_SELF, "tag": "Derived（價格為月資料的 12 月值；EPS 取自 wantgoo 歷年股利表；2019 EPS 為負不計，共 9 年）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位，兩個來源分別取分位再平均。景碩的落後 P/E 與盈餘反向：盈餘低谷年（2023、2024 年 EPS 0.11）P/E 約 900 倍，高峰年（2022）約 7 倍；2019 年虧損不計，十年多為 AI 載板需求前的循環，套用在 FY2027 EPS 時偏誤方向不明確。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025", (V.cell(RB0 + 5, 1).value, V.cell(RB0 + 14, 1).value)
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# 0. 目標價（Andy 2026-10-25 11:28／11:53／12:22：DCF 與 Comparable 加權；DCF 負值取 0；列標籤依工作單逐字；B／C／D＝A 順利／B 平平／C 不如預期）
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
V["E14"] = "方法：景碩資本密集且模型有資本支出與折舊，改用每股（淨利＋折舊－資本支出）（PL 頁「每股股東現金流」；FY2030 起資本支出率收斂到穩態更新）"
tset(15, "reinv", "  參考：再投資率（tp_g ÷ tp_roe，上限 0.8）", ["=MIN(tp_g/tp_roe,0.8)", None, None], "0.0%", "ROE 為近三年平均（In 頁 tp_roe）；本模型不採用，只作對照（第 25 列）")
CFR = {}
for i, y in enumerate(YRS6):
    tset(16 + i, f"cf{y}", f"  FY{y}", [f"=PL!{FC[y]}{PB[s]['fps']}" for s in SC], "0.00"); CFR[y] = 16 + i
tset(22, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=MAX(0,SUMPRODUCT({c}16:{c}21,1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}21*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6)" for c in "BCD"], "0.00",
     "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底；< 0 時取 0（股東有限責任）")
tset(23, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}22*(1+tp_r)" for c in "BCD"], "0.00")
tset(24, "dcftp", "DCF 目標價（情境加權）", ["=tp_wA*B23+tp_wB*C23+tp_wC*D23", None, None], "0.00", "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁")
tset(25, "dcfref", "  參考：EPS ×（1 − g／ROE）法的 DCF 目標價（情境加權）",
     ["=(tp_wA*MAX(0,SUMPRODUCT(B8:B13,1/(1+tp_r)^{1;2;3;4;5;6})+B13*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6)+tp_wB*MAX(0,SUMPRODUCT(C8:C13,1/(1+tp_r)^{1;2;3;4;5;6})+C13*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6)"
      "+tp_wC*MAX(0,SUMPRODUCT(D8:D13,1/(1+tp_r)^{1;2;3;4;5;6})+D13*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6))*(1-B15)*(1+tp_r)", None, None], "0.00",
     "近三年 ROE 約 4%（遠低於 g 的 4% 所需）→ 再投資率上限 80%；不進目標價")
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
PEERS = [("欣興（Unimicron）", "3037.TW", 42.28, "2026-10-22"), ("南電（Nan Ya PCB）", "8046.TW", 33.73, "2026-09-07"), ("Ibiden（揖斐電）", "4062.T", 53.97, "2026-10-16"),
         ("三星電機（Samsung Electro-Mechanics）", "009150.KS", 43.40, "2026-08-28"), ("AT&S", "ATS.VI", 14.91, "2026-10-23")]
for i, (nm, tk, pe, dt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, "stockanalysis.com forward PE（分析師共識；價格日期如左；與欣興、南電、Ibiden 模型同一組數字）"); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "ABF 載板同業：欣興、南電、Ibiden、三星電機、AT&S（無中國 A 股）；報價統一為 2026-11-04 收盤（第三輪修正）")
EPSPL = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"   # v0.4：0.1 節改為 FCFF 摘要後，EPS 直接讀 PL 摘要
EPSRNG = lambda s_: f"PL!$E${SUMR[(s_, 'eps')]}:$J${SUMR[(s_, 'eps')]}"   # FY2027–FY2032
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s_}*(w_fe*INDEX({EPSRNG(s_)},y_fe)+(1-w_fe)*INDEX({EPSRNG(s_)},y_fe+1))" for s_ in SC), None, None], "0.00",
     "目標時點（股價日＋12 個月）起算的未來 12 個月 EPS，依日數由股價日自動分配到兩個會計年度（In 頁 w_fe、y_fe；會計年度＝日曆年）")
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", ["=tp_w_dcf*B24+(1-tp_w_dcf)*B35", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁（0.5）")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "stockanalysis：13 位分析師平均 1,092.15（頁面價格日期 2026-10-22）；10 月永豐 1,280、玉山 1,270")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-10-22 收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝頁面價格 ÷ 前瞻 P/E（In 頁 cons_feps）；兩者期間差約一年")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 不如預期～順利）", ['=TEXT(D23,"#,##0")&"～"&TEXT(B23,"#,##0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [f"=IF(px/{EPSPL(s_, 2028)}>=MAX({PE10}),1,IF(px/{EPSPL(s_, 2028)}<=MIN({PE10}),0,PERCENTRANK({PE10},px/{EPSPL(s_, 2028)})))" for s_ in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 5 節兩來源平均，2019 虧損不計）的分位（超出區間時記 0% 或 100%）；只作檢查，不進目標價")
tset(48, "grade", "上檔空間級距", ['=IF(B42>0.5,"大於 50%",IF(B42>0.25,"25%–50%",IF(B42>=0,"0%–25%",IF(B42>=-0.25,"0%～−25%",IF(B42>=-0.5,"−25%～−50%","小於 −50%")))))', None, None], "@",
     "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
tset(49, "rec", "投資建議", ['=IF(B42>0.5,"強力買進",IF(B42>0.25,"買進",IF(B42>=-0.25,"中立",IF(B42>=-0.5,"放空","強力放空"))))', None, None], "@",
     "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（剛好 +25% 為中立、+50% 為買進、−25% 為中立、−50% 為放空）")
V.cell(50, 1, "目標價方法")
V["B50"] = ("DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026 年底（期中慣例），"
            "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；EV 加淨現金與投資、減非控制權益（晶碩，上市子公司用市值） ÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md）。"
            "β＝自算 TW PCB／載板／CCL 產業無槓桿 β（Blume 調整 1.683）以市值 D/E 重新加槓桿，ERP 5%＋台灣 CRP。EBIT FY2027–29 取 PL 推導區塊營業利益（含晶碩），FY2030 起由淨利 × FY2029 合併淨利 ÷ 歸屬淨利 ÷（1 − tax）− FY2029 業外還原；"
            "折舊、資本支出 FY2027–FY2029 讀本模型自己的資本支出排程與折舊（PL 推導區塊，含晶碩），FY2030 起收斂到折舊 ×（1＋g）＋0.5pt；淨現金用 2026-09-30 資產負債表（非流動合約負債類債務扣除），stub 期滾到 2026-12-31。ABF 溢價為本模型自存值。"
            "Comparable：欣興、南電、Ibiden、三星電機、AT&S 前瞻 P/E 中位數（無 A 股）；同業倍數＝股價 ÷ 股價日起算未來 12 個月的共識 EPS；景碩含晶碩（隱形眼鏡）未另計。"
            "情境對應：A＝順利（原始顆數）、B＝平平、C＝不如預期，顆數係數皆讀 tsmc 同字母係數（In 頁 um28、um29）；BT 與其他載板年增 A 最高、C 最低")
for r_ in (24, 35, 39):
    V[f"B{r_}"].fill = KEY
# ---------------- v0.4：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.4.1）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂欄只有淨利）由淨利還原：EBIT＝淨利 ×（FY2029 合併淨利 ÷ 歸屬母公司淨利）÷（1 − tax）− FY2029 營業外淨額（與 PL 推導區塊「合併淨利＝（營業利益＋業外）×（1 − tax）、歸屬淨利＝合併淨利 − 非控制權益」同一口徑）。"
              "稅率各年同用 tax。業外不進 NOPAT，現金與投資另在評價時加入（2026-09-30 資產負債表；非流動合約負債視為類債務扣除；stub 期 2026-Q4 FCFF＝FY2026 FCFF × stub_frac）。折舊、資本支出：FY2027–FY2029 讀 PL 推導區塊的資本支出排程與折舊（v0.4.1），FY2030 起由 FY2029 比例線性收斂到長期穩態（資本支出 ≥ 折舊 ×（1＋g））；營運資金：近三年平均占營收 × 營收增量。")
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{FC[y]}{PB[s_]['ni']}*PL!$G${PB[s_]['nic']}/PL!$G${PB[s_]['ni']}/(1-tax)-PL!$G${PB[s_]['nonop']}"
DPATHS = [dict(name=s_, label=f"情境 {s_}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s_] }）", rev={y: f"PL!{FC[y]}{PB[s_]['rev']}" for y in FY_X}, rev0=f"PL!D{PB[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "tax" for y in FY_X}, ebit_note="FY2030 起＝淨利 × FY2029 合併淨利 ÷ 歸屬淨利 ÷（1 − tax）− FY2029 業外",
              cx={y: f"PL!{FC[y]}{PB[s_]['cx']}" for y in (2027, 2028, 2029)}, da={y: f"PL!{FC[y]}{PB[s_]['da']}" for y in (2027, 2028, 2029)},   # v0.4.1：本模型自己的資本支出／折舊排程（PL 推導區塊）
              stub_fcff=f"stub_frac*(PL!$D${PB[s_]['oi']}*(1-tax)+PL!$D${PB[s_]['da']}-PL!$D${PB[s_]['cx']}-fc_wc*(PL!$D${PB[s_]['rev']}-PL!$C${PB[s_]['rev']}))") for s_ in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, conv_from=2029, stub=True, title="三情境 FCFF 明細（NT$B；會計年度＝日曆年，評價日 2026-12-31）")
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="17.73+2.238+1.359-1.472-4.428798+(0.031+0.053+0.001+0.136)-(1.864482+3.624794+10.053939)-(0.038+0.068)-mi_v", px="(px+mi_v/sh_v)", nc_note="2026-09-30 資產負債表（NT$B；115 年第三季財報）：現金 17.730＋FVTPL 流動 2.238＋攤銷後成本流動 1.359 − 非流動合約負債 1.472 − 存入保證金 4.429（類債務）＋非流動金融資產與權益法投資 0.221 − 債務 15.543 − 租賃 0.106 − 晶碩非控制權益市值（In 頁 mi_v；帳面 9.274）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
for _rr in range(5, 26):          # 舊 0.1 節（第 5–25 列）整段改寫；0.2、0.3 節位置不動
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert 26 - 5 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], beta_note="自算產業 β 重新加槓桿", px="(px+mi_v/sh_v)",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.4.1；FY2027–FY2032 明確期＋永續；明細見 DCF 頁）")
for _k in [k for k in T if k.startswith(("eps", "cf")) or k in ("reinv", "dcfv", "dcf12", "dcfref")]:
    del T[_k]
T.update(dcftp=SDCF["dcf"], dcf12=SDCF["v12"], dcfv=SDCF["dcfv"], tvsh=SDCF["tvsh"])
V[f"B{T['tpw']}"] = f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B{T['comptp']}"
V[f"B{T['band']}"] = f'=TEXT(D{T["dcf12"]},"#,##0")&"～"&TEXT(B{T["dcf12"]},"#,##0")'
V[f"B{T['dcftp']}"].fill = KEY
V.column_dimensions["A"].width = 60
for c in "BCDEFGH": V.column_dimensions[c].width = 16

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；FY2026 恆等於錨點，其他 AI 載板在每個案例內重新校準）：對 FY2027、FY2028 營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("AI 部署 ×0.8", "FY2027 起顆數與其他 AI ×0.8", dict(mf="0.8")), ("AI 部署 ×1.2", "×1.2", dict(mf="1.2")),
         ("ABF 產能 低", "產能指數 1.10／1.30／1.55", dict(cap="cap_{y}_lo")), ("ABF 產能 高", "1.25／1.64／2.17", dict(cap="cap_{y}_hi")),
         ("ABF 溢價 低（快速回落）", "0.95／0.85／0.75", dict(pp="ibpp_{y}_lo")), ("ABF 溢價 高（照用 Ibiden 路徑）", "1.10／1.05／1.00", dict(pp="ibpp_{y}_hi")),
         ("漲價年度化 8%", "基準 15%", dict(carry="carry_lo")), ("漲價年度化 22%", "", dict(carry="carry_hi")),
         ("ABF 現金毛利率 40%", "基準 50%", dict(ftabf="ft_abf_lo")), ("ABF 現金毛利率 60%", "", dict(ftabf="ft_abf_hi")),
         ("BT 現金毛利率 30%", "基準 45%", dict(ftbt="ft_bt_lo")), ("BT 現金毛利率 60%", "", dict(ftbt="ft_bt_hi")),
         ("BT 年增 走 C 路徑", "12%／0%／−3%", dict(gbt="g_bt{y}_C")),
         ("非 AI ABF 年增 2%", "基準 6%", dict(gnai="g_nai_lo")), ("非 AI ABF 年增 10%", "", dict(gnai="g_nai_hi")),
         ("折舊年限 6 年", "基準 8 年", dict(life="life_lo")), ("折舊年限 10 年", "", dict(life="life_hi")),
         ("資本支出 低", "170／160／120 億", dict(cx="cx{y}_lo")), ("資本支出 高", "每年 248 億", dict(cx="cx{y}_hi")),
         ("景碩 NVIDIA GPU 份額 低", "1%→2%", dict(shnv="sh_nv_{y}_lo")), ("景碩 NVIDIA GPU 份額 高（券商說法）", "10%→15%", dict(shnv="sh_nv_{y}_hi")),
         ("景碩 Vera CPU 份額 低", "50%→45%", dict(shcpu="sh_cpu_{y}_lo")), ("景碩 Vera CPU 份額 高", "90%→100%", dict(shcpu="sh_cpu_{y}_hi")),
         ("景碩 ASIC 份額 低", "2%→3%", dict(shot="sh_ot_{y}_lo")), ("景碩 ASIC 份額 高", "8%→10%", dict(shot="sh_ot_{y}_hi")),
         ("CPU 載板金額比 0.20", "基準 0.30", dict(vcpu="v_cpu_lo")), ("CPU 載板金額比 0.45", "", dict(vcpu="v_cpu_hi")),
         ("營業費用彈性 1.0", "基準 0.6", dict(phi="phi_hi")), ("稅率 20%", "基準 12%", dict(tax="tax_hi")), ("業外 0", "每年 0（基準 4 億）", dict(nonop="nonop{y}_lo")),
         ("晶碩年增 3%", "基準 10%", dict(glens="g_lens_lo"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "gm", 2027, "0.00%"), ("E", "eps", 2027, "0.00"),
                           ("G", "rev", 2028, "#,##0.0"), ("H", "gm", 2028, "0.00%"), ("I", "eps", 2028, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"F{i}"] = f"=ROUND(E{i}/E$4-1,8)"; SE[f"J{i}"] = f"=ROUND(I{i}/I$4-1,8)"   # 取到 1e-8，避免產能受限時的浮點殘差（約 1e-16）
    for c in "FJ": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 60; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "情境 B", "tsmc 顆數係數 B；BT 年增較低", PB["B"], "PL!")
put_case(nn + 1, "情境 C", "tsmc 顆數係數 C；BT 年增最低", PB["C"], "PL!")
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：漲價年度化與 ABF 溢價直接決定毛利（溢價全數落在毛利）；ABF 產能受限時，份額與部署的上修只部分轉成營收；FY2027 情境差只來自 BT 年增。")
SENS_NOTE = nn + 3
TPS0 = nn + 5
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", beta_du="beta_du", usd=True,
                    title="目標價參數敏感度（v0.4.1 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPS_LAST = _tvs[1]
assert _tvs[2] <= 60, _tvs
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 40
for c in "CDEFGHIJ": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 券商、共識與市場口徑。只作事後對照，不為對上數字而調參數。FactSet 共識為 2026-06（2Q26 財報前）；10 月券商數字取自媒體轉載（永豐、玉山、美系）"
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
RC.cell(rr_, 1, "A. EPS 與營收 vs 共識、券商").font = BOLD; rr_ += 1
rec("FY2026 EPS vs 共識 14.26（stockanalysis 12-10）", "=cons_eps26", pl("eps", 2026), "stockanalysis", "永豐 13.21、玉山 12.93、美系 10.6；FactSet 2026-06 平均 9.73")
rec("FY2026 EPS vs 永豐 13.21（2026-10-14）", 13.21, pl("eps", 2026), "旺得富（永豐）", "")
rec("FY2027 EPS vs 共識 33.66（stockanalysis 12-10）", "=cons_eps27", pl("eps", 2027), "stockanalysis", "")
rec("FY2027 EPS vs 券商平均（永豐 36.03、玉山 42.41、美系 27.3）", "=bk_eps27", pl("eps", 2027), "旺得富、經濟日報", "差距超過 30% 的原因見 README")
rec("FY2027 EPS vs FactSet 平均 19.93（2026-06）", "=fs_eps27", pl("eps", 2027), "鉅亨（FactSet 13 位）", "")
rec("FY2028 EPS vs FactSet 平均 34.39（2026-06）", "=fs_eps28", pl("eps", 2028), "鉅亨（FactSet）", "")
rec("FY2028 EPS vs 券商平均（永豐 62.22、玉山 89.75、美系 51.5）", "=bk_eps28", pl("eps", 2028), "旺得富、經濟日報", "")
rec("FY2027 營收 vs FactSet 平均（2026-06）", "=fs_rev27", pl("rev", 2027), "鉅亨（FactSet）", "", fmt="#,##0.0")
rec("FY2028 營收 vs FactSet 平均（2026-06）", "=fs_rev28", pl("rev", 2028), "鉅亨（FactSet）", "", fmt="#,##0.0")
rec("模型前瞻 12 月 EPS（0.2 × FY2026＋0.8 × FY2027）vs 頁面價格 ÷ 前瞻 P/E", "=cons_feps", lambda s: f"=0.2*PL!D{PB[s]['eps']}+0.8*PL!E{PB[s]['eps']}", "stockanalysis（推導）", "口徑不同，只作量級比較")
RC.cell(rr_, 1, "B. 錨點與毛利率").font = BOLD; rr_ += 1
rec("3Q26 毛利率（實績）vs 美系券商 27.8%（百分點）", 0.278, lambda s: "=Q!E6", "經濟日報 2026-10-12", "3Q26 財報 2026-10-30：33.94%（v0.2.1 模型假設 31%）", fmt="0.0%", pt=True)
rec("3Q26 EPS（實績）vs 永豐估 4.29", 4.29, lambda s: "=Q!E16", "旺得富（永豐）", "實績 4.60；v0.2.1 模型原估 4.30", fmt="0.00")
rec("4Q26 營收（模型）vs 永豐估 173.14 億", 17.314, lambda s: "=Q!F4", "旺得富（永豐）", "", fmt="#,##0.00")
rec("4Q26 毛利率（假設）vs 永豐估 33%（百分點）", 0.33, lambda s: "=Q!F6", "旺得富（永豐）", "美系 29.3%", fmt="0.0%", pt=True)
rec("FY2027 毛利率 vs 高盛「每年約 +5pt」推算（FY2026 錨點＋5pt）", "=Q!G6+0.05", pl("gm", 2027), "TechNews（高盛）", "", fmt="0.0%", pt=True)
rec("FY2028 毛利率 vs 同上（FY2026 錨點＋10pt）", "=Q!G6+0.10", pl("gm", 2028), "TechNews（高盛）", "", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "C. 產能、份額與 AI 口徑").font = BOLD; rr_ += 1
rec("FY2027 ABF 需求滿足率（< 100%＝產能受限）", None, pl("fill", 2027), "PL 頁", "高盛：2027–28 年 ABF 可能短缺", fmt="0.0%")
rec("FY2028 ABF 需求滿足率", None, pl("fill", 2028), "PL 頁", "", fmt="0.0%")
rec("FY2026 AI 載板占營收 vs 高盛 10%（百分點）", 0.10, pl("aish", 2026), "TechNews（高盛）", "", fmt="0.0%", pt=True)
rec("FY2027 AI 載板占營收 vs 高盛 15–20% 中點（百分點）", 0.175, pl("aish", 2027), "TechNews（高盛）", "", fmt="0.0%", pt=True)
rec("FY2027 份額合計：Ibiden＋欣興＋南電＋景碩（NVIDIA）", None, lambda s: f"=Units!D{UR['sumnv']}", "Units 頁", "應 ≤ 100%", fmt="0.0%")
rec("FY2027 份額合計：Ibiden＋欣興＋南電＋景碩（非 NVIDIA）", None, lambda s: f"=Units!D{UR['sumot']}", "Units 頁", "應 ≤ 100%", fmt="0.0%")
rec("FY2027 每顆 NVIDIA 加速器的景碩營收（US$；GPU＋CPU 載板）", None, lambda s: f"=Units!D{UR['pu']}", "Units 頁", "Ibiden 同期約 169（ibiden/dist Units 頁）", fmt="#,##0.0")
rec("FY2027 每 GW 景碩 AI 載板營收（US$M）", None, lambda s: f"=Units!D{UR['pgw']}", "Units 頁", "", fmt="#,##0")
RC.cell(rr_, 1, "D. 資本支出").font = BOLD; rr_ += 1
rec("FY2027–FY2029 資本支出合計 vs 董事會核准 744.5 億（598＋146.5）", 74.45, lambda s: f"=PL!E{PB[s]['cx']}+PL!F{PB[s]['cx']}+PL!G{PB[s]['cx']}", "公司 2026-12-21", "基準取公司說的每年至少 200 億；模型含晶碩", fmt="#,##0.0")
RC.column_dimensions["A"].width = 72
for c in "BCDEFGH": RC.column_dimensions[c].width = 11
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60
RECON_LAST = rr_ - 1

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司財報經資料商與媒體轉載；法說內容經媒體摘要；券商與資料商皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("資料商：stockanalysis（現價 986（2026-10-22）、股數、前瞻與近 12 月 P/E、目標價 1,092.15（13 位）、下次財報日估 2026-11-06）", "https://stockanalysis.com/quote/tpe/3189/"),
        ("資料商：stockanalysis 年度與季損益表（營收、毛利、營業利益、稅前、所得稅、非控制權益、EPS、股數）", "https://stockanalysis.com/quote/tpe/3189/financials/income-statement/?p=quarterly"),
        ("資料商：stockanalysis 季現金流量表（折舊攤提、資本支出、現金增資 101.59 億）", "https://stockanalysis.com/quote/tpe/3189/financials/cash-flow-statement/?p=quarterly"),
        ("資料商：stockanalysis 比率頁（年度 P/E、ROE FY2021–25）", "https://stockanalysis.com/quote/tpe/3189/financials/ratios/"),
        ("資料商：stockanalysis 晶碩（6491）季損益表（營收、淨利）", "https://stockanalysis.com/quote/tpe/6491/financials/?p=quarterly"),
        ("資料商：nstock（股本 52.69 億、2Q26 毛利率、9 月營收、現價核對）", "https://www.nstock.tw/%E6%99%AF%E7%A2%A9%E5%81%9A%E4%BB%80%E9%BA%BC.html"),
        ("媒體：TechNews 2026-10-06（9 月營收 51.81 億、前 9 月 381.41 億）", "https://finance.technews.tw/2026/10/06/kinsus-3189-202609-financial-report/"),
        ("媒體：工商時報 2026-08-06（7 月營收、資本支出 196 億＋235 億）", "https://www.ctee.com.tw/news/20260806701841-430503"),
        ("券商（媒體）：TechNews 2026-08-04 高盛（目標價 1,125；Vera CPU 100% 目標、AI 占營收、毛利率、客戶贊助設備、產能倍增）", "https://finance.technews.tw/2026/08/04/vera-cpu/"),
        ("券商（媒體）：經濟日報 2026-08-07（2Q26 EPS、毛利率、ABF 產能 4,000→8,000 萬顆）", "https://money.udn.com/money/story/5607/9676971"),
        ("券商（媒體）：經濟日報 2026-09-16（Vera CPU 80–100%、Rubin 15–20%、BT 記憶體逾五成）", "https://money.udn.com/money/amp/story/5607/9757810"),
        ("券商（媒體）：經濟日報 2026-10-12（美系券商 EPS 2026–28、3Q／4Q26 毛利率）", "https://money.udn.com/money/story/5607/9808557"),
        ("券商（媒體）：旺得富 2026-10-14（永豐 1,280、玉山 1,270；EPS 2026–28；8 月自結；4Q26 預估）", "https://wantrich.chinatimes.com/news/20261014900438-420101"),
        ("券商（媒體）：經濟日報 2026-04-23（CPU 份額 10%→50%、稼動率）", "https://money.udn.com/money/amp/story/5607/9459664"),
        ("媒體：MoneyDJ 2026-01-19（產品組合 ABF 30–40%、BT 35–40%、隱形眼鏡 15–20%；2026 年資本支出約 80 億）", "https://tw.stock.yahoo.com/news/ai-%E8%A8%98%E6%86%B6%E9%AB%94%E9%9C%80%E6%B1%82%E6%8E%A8%E5%8B%95-%E6%99%AF%E7%A2%A9q1%E6%B7%A1%E5%AD%A3%E6%9C%89%E6%92%90-042600728.html"),
        ("公司（摘要）：富果 2Q25 法說摘要（應用別、ABF 約 40%、晶碩 18%）", "https://blog.fugle.tw/post/earnings-call-3189-2025-08-19"),
        ("研究文章：brodoginvestment 景碩分析 2026-04-07（引述券商；現增、份額、資本支出）", "https://brodoginvestment.substack.com/p/3db"),
        ("共識：鉅亨 2026-06-20 FactSet（13 位分析師 EPS、營收）", "https://news.cnyes.com/news/id/6505998"),
        ("媒體：優分析（晶碩 2025 年營收 70.39 億）", "https://uanalyze.com.tw/articles/8838744153"),
        ("資料商：digrin 月股價（12 月未調整值）", "https://www.digrin.com/stocks/detail/3189.TW/price"),
        ("資料商：wantgoo 歷年股利表（EPS 2014–2025）", "https://www.wantgoo.com/stock/3189/profitability/dividend-payout-ratio"),
        ("資料商：stockanalysis 同業前瞻 P/E（欣興、南電、Ibiden、三星電機、AT&S；與欣興、南電、Ibiden 模型同一組）", "https://stockanalysis.com/quote/tpe/3037/"),
        ("共識 EPS FY2026 14.26、FY2027 33.66：stockanalysis 景碩預估頁（2026-12-10 讀取）", "—"),
        ("本 repo 上游成品（唯讀）：ibiden、unimicron、nanya_pcb、markets/network、tsmc；情境係數與 markets/memory/market.py SCEN_UNITS 核對", f"{rel(IB_F)}；{rel(UN_F)}；{rel(NP_F)}；{rel(NET_F)}；{rel(TSMC_F)}"),
        ("待補（人工）：3Q26 法說簡報與 4Q26 展望；公司原文（公開資訊觀測站財報、法說簡報）；FY2016–20 營收（十年平均淨利率）；ABF／BT 季度拆分；加速器、CPU 與其他 AI 載板拆分；份額量化；晶碩持股比例原文與毛利率；折舊會計年限；客戶贊助設備的金額與會計處理；10 月後 FactSet 共識", "未找到"),
        ("公司重大訊息：景碩 115 年第 3 季合併財務報告（2026-10-30；Yahoo 股市轉載）", "https://tw.stock.yahoo.com/news/%E6%99%AF%E7%A2%A9-%E5%85%AC%E5%91%8A%E6%9C%AC%E5%85%AC%E5%8F%B8%E8%91%A3%E4%BA%8B%E6%9C%83%E9%80%9A%E9%81%8E115%E5%B9%B4%E7%AC%AC3%E5%AD%A3%E5%90%88%E4%BD%B5%E8%B2%A1%E5%8B%99%E5%A0%B1%E5%91%8A-111400981.html"),
        ("公司重大訊息：晶碩前三季合併獲利（2026-10-30；Yahoo 股市轉載）", "https://tw.stock.yahoo.com/news/%E6%99%B6%E7%A2%A9%E5%89%8D%E4%B8%89%E5%AD%A3%E5%90%88%E4%BD%B5%E7%8D%B2%E5%88%A915-56%E5%84%84%E5%85%83-%E6%AF%8F%E8%82%A1%E7%A8%85%E5%BE%8C20-09%E5%85%83-064900588.html"),
        ("媒體：旺得富 2026-11-02（景碩 Q3 營運衝新高）；今周刊 2026-11-03（凱基：4Q 漲價比照 3Q、營收季增逾 10%）", "https://wantrich.chinatimes.com/news/20261102900124-420101"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 110; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
OBS = ["目標價 NT$943（DCF 382、Comparable 相對倍數調整後 1,503 各半），比現價 986（2026-10-22）低 4.4%，級距 0%～−25%（中立）；Comparable 單獨為 +35.3%。",
       "本模型 12 個月後前瞻 EPS 30.44 比共識前瞻 EPS 22.06 高 38%（期間差約一年），共識目標價隱含 49.5 倍、比同業中位數 42.3 倍高 17%。",
       "FY2027–28 ABF 需求滿足率約 86%／88%（產能受限），EPS 由價格與產能決定、而非 AI 份額：漲價年度化 8%／22%（基準 15%）使 FY2027 EPS −11.1%／+11.1%，ABF 溢價取低／高值使 FY2028 EPS −14.9%／+15.4%，ABF 產能低值 −13.0%；"
       "AI 部署 ×0.8、Vera CPU 或 GPU 份額高低對 FY2027–28 EPS 的影響都在 0.3% 以內。",
       "份額說法與上游衝突：券商稱景碩 Rubin GPU 份額 15–20%、Vera CPU 80–100%，但 Ibiden、欣興、南電模型的 NVIDIA 份額已合計約 94–97%，本模型 GPU 取 2%→6%。3Q26 財報（2026-10-30）毛利率 33.9%、EPS 4.60，高於 v0.2.1 模型原估（31%、4.30）與永豐 4.29；FY2026 EPS 14.04 比主串共識 10.42 高 35%。"
       "下一個檢驗點：10–11 月營收與 4Q26 漲價幅度（凱基：4Q 漲價比照 3Q、營收季增逾 10%），以及 2027 年 Vera CPU 載板份額。"]   # 重點觀察（數字取自重算後的 Val／PL／Sens；與 README.md 相同文字）
lines = [("景碩（Kinsus，3189.TW）收支與估值模型 v0.3（AI 半導體 Project：載板與 PCB 次產業——ABF／BT 載板第二梯隊；樣板＝nanya_pcb/、unimicron/）　2026-11-04", True),
 ("v0.3（2026-11-04）：滾入 2026-10-30 公布的 3Q26 財報（營收 145.40 億、毛利率 33.94%、營業利益 32.16 億、歸屬母公司淨利 23.88 億、EPS 4.60；Q 頁 E 欄）；晶碩 3Q26 營收改實績 22.46 億；4Q26 加權股數改由公司公告 EPS 推得。4Q26 假設（季增 12%、毛利率 32%、業外 1 億、稅率 9%）不變（公司未給數字展望）。方法、情境、估值規則不變。", False),
 ("版本：v0.1（初版）。AI 加速器載板的每顆金額、Ibiden 份額與非 NVIDIA 權重讀 ibiden/dist，欣興份額讀 unimicron/dist，南電份額讀 nanya_pcb/dist（本專案權威）；四家份額合計在 Units 頁檢查。", False),
 ("模型命題：景碩的 ABF 載板營收＝MIN（需求, 產能）；需求＝NVIDIA CPU（Grace→Vera）載板（加速器顆數 × CPU 比例 × 每顆金額 × 景碩份額，公司目標 2027 年 80–100%）＋GPU 與 ASIC 加速器載板（與 Ibiden、欣興、南電同口徑，份額個位數）＋其他 AI＋非 AI ABF（伺服器與 PC CPU）；產能依公司規劃 4,000→8,000 萬顆／月（2029 年）。BT 與其他載板（約四成營收）以漲價為主；晶碩（隱形眼鏡）約 15% 營收、約 69% 淨利屬非控制權益。", False),
 ("核心問題：Vera CPU 載板份額、ABF 與 BT 漲價與 K6 新產能，能不能讓 EPS 從 FY2025 的 3.51 元升到 FY2027 二十多元；目前股價隱含什麼路徑。", False),
 ("INVEST", False),
 ("重點觀察 1：" + OBS[0], False), ("重點觀察 2：" + OBS[1], False), ("重點觀察 3：" + OBS[2], False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（延伸到 FY2032；PL 頁灰底）。金額：十億新台幣；EPS：新台幣（基本、歸屬母公司）。3Q26 財報已於 2026-10-30 公布並納入（v0.3）。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("加速器與 CPU 載板：markets/network 的 NVIDIA 與非 NVIDIA 顆數 × tsmc 同字母情境係數 × 每顆 NVIDIA 載板金額（Ibiden 模型 US$215 × 面積層數 +18%／年 × 本模型 ABF 溢價指數）× 景碩份額（GPU 2%→8%、非 NVIDIA 金額 3%→6%、NVIDIA CPU 35%→70–75%；CPU 顆數＝NVIDIA × 0.4、CPU 載板金額＝GPU × 0.3）× 漲價年度化 1.15。", False),
 ("其他 AI 載板＝FY2026 AI 載板（ABF × 25%）− 加速器與 CPU 載板（校準殘差），之後 × 交換晶片與交換器市場成長 ^ 0.5 × 情境係數 × 溢價 × 漲價年度化；非 AI ABF 量 +6%／年 × 漲價年度化。ABF 產能指數 1.20／1.55／1.98（公司規劃，再依資本支出同比例放大，Derived）× 組合 +5%／年。BT 與其他載板年增依情境（A 28%／10%／5%、B 20%／5%／3%、C 12%／0%／−3%）；晶碩 +10%／年。", False),
 ("毛利＝FY2026 錨點＋ABF 現金毛利增量（50%）＋BT 增量（45%）＋晶碩增量（45%）＋漲價溢價營收 − 折舊增量；折舊＝前一年 ×（1 − 1／8 年）＋前一年資本支出 ÷ 8 年；資本支出每年 200 億（公司說的下限；三情境相同）。營業費用彈性 0.6；業外每年 4 億；稅率 12%；非控制權益＝晶碩營收 × 25% × 68.8%；股數持平 5.27 億股。", False),
 ("校準：FY2026 ＝ 1Q26、2Q26、3Q26 財報實績（EPS 1.17、2.57、4.60）＋4Q26 營收季增 12.2%（10、11 月月營收，12 月假設持平）、毛利率 33.9%（沿用 3Q26 實績，Assumed）。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（標準版無槓桿自由現金流折現，折現率與永續成長率見 DCF 頁；三情境權重 0.3／0.5／0.2）＋0.5 × Comparable 目標價（欣興、南電、Ibiden、三星電機、AT&S 前瞻 P/E 中位數 × 12 個月後前瞻 EPS；無 A 股）；另列 Comparable 單獨目標價、市場共識目標價、差距拆解與上檔空間級距。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("情境與行業一致：A／B／C 讀 tsmc 同字母顆數係數（＝markets/memory SCEN_UNITS，建置時核對）；交換器市場讀 markets/network（單一路徑 × 同字母係數）；公司特有變數只有 BT 與其他載板年增隨情境，A 最有利、C 最不利。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字經資料商與媒體轉載（公司原文待人工複核）；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) 公司不揭露 ABF／BT 與 AI 拆分，產品組合取媒體與法說摘要、AI 占比取高盛轉述；(2) GPU 份額受四家合計 ≤ 100% 限制，券商說的 15–20% 只列敏感度；(3) Vera CPU 份額與 CPU 載板金額比為公司說法與 Assumed；(4) 毛利用現金流通率近似，未建分廠稼動率；(5) 輝達逾 10 億美元出資的會計性質（入股或預付設備款）未公告，未入基準；(6) 晶碩持股比例由非控制權益推得（約 31%），未取得原文；(7) 十年 P/E 2023–24 年約 900 倍、2019 年虧損不計；(8) FactSet 共識為 2026-06，共識 EPS 取 stockanalysis 2026-12-10 頁面；(9) 3Q26 為媒體轉載的公司重大訊息與損益表，原文（公開資訊觀測站）待人工複核。", False)]
for i, (t, b) in enumerate(lines, 1):
    if t == "INVEST":
        RD.cell(i, 1, f'="投資建議："&Val!B{T["rec"]}&"（依上檔空間固定規則；加權目標價上檔空間 "&TEXT(Val!B{T["upw"]},"0.0%")&"，級距 "&Val!B{T["grade"]}&"）"')
    else:
        RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "kinsus")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
RD.cell(RD.max_row + 1, 1, "v0.4（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md v1.0）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf＝台灣 10 年期公債 1.98%、β＝自算產業 β（TW PCB／載板／CCL 同業中位數，Blume 調整）1.683 以市值 D/E 重新加槓桿、ERP 5%＋台灣 CRP 0.78%），"
        "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 減晶碩非控制權益帳面；新增 DCF 頁（三情境 FCFF 明細與檢查列），Val 0.1 節（第 5–25 列）改為 WACC 與 DCF 摘要，Sens 目標價參數改為標準案例；刪除 tp_r、tp_roe。"
        "舊→新（v0.3.1 → v0.4）：DCF 目標價 545 → 360、加權目標價 1,024 → 931、上檔空間 +3.9% → −5.5%，投資建議維持中立；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。")
RD.cell(RD.max_row + 1, 1, "v0.4.1（2026-11-05）：第二輪修正（工作單 Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2）。(1) DCF 的資本支出、折舊 FY2027–FY2029 改讀 PL 推導區塊的資本支出排程（cx27／cx28／cx29＝170／160／120 億，K6 新廠）與折舊（原用近三年平均 29.1%／19.2% 占營收），FY2030 起由 FY2029 比例線性收斂到長期穩態。(2) 資產負債表改 2026-09-30（115 年第三季財報）：現金與流動金融資產 213.3 億、債務 119.2 億、非控制權益 92.7 億（晶碩）；非流動合約負債 14.7 億（客戶預付款）比照欣興視為類債務扣除；淨現金以 stub 期（2026-Q4，FY2026 FCFF × 0.252）滾到 2026-12-31，期間無已宣告股利。(3) β 敏感度改 β_u ± 0.3 各自重新加槓桿。(4) Sens 新增美元口徑折現。"
        "舊→新（v0.4 → v0.4.1）：DCF 目標價 360 → 382、加權目標價 931 → 943、上檔空間 −5.5% → −4.4%，投資建議維持中立。")
apply_in_layout.apply(wb, "v0.2.1", "2026-10-30")  # v0.2.1：In 頁版面（個股模型原則第 8 節；數值不變）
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
    # 第二輪（2026-12-25）：同業法時點由股價日自動算；放在 In 頁最後，既有列號不動
    _inp("px_date", "股價日", "日期", None, "=DATE(2026,11,20)", None, "Derived", "同 In 頁 px 的收盤日（每週換價自動更新）", "—")
    IN.cell(r - 1, 5).number_format = "yyyy-mm-dd"
    _inp("w_fe", "目標時點起算 12 個月中，落在目標時點當年的比例", "x", None, "=(DATE(YEAR(EDATE(px_date,12)),12,31)-EDATE(px_date,12))/365", None, "Derived", "目標時點＝股價日＋12 個月", "會計年度＝日曆年")
    _inp("y_fe", "目標時點所在年度的欄序（FY2027＝1）", "序", None, "=YEAR(EDATE(px_date,12))-2026", None, "Derived", "同上", "—")
def wta_sens():
    t0 = SE.max_row + 3; b0 = t0 + 11
    RW = engine(SE, b0, "案例區塊：Wattonomics 錨定（情境 B；FY2027 起 mf＝wta_27／wta_28／wta_29）", scn="B", mf=WTA_MF)
    SE.cell(t0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    for c in range(1, 10 + 1): SE.cell(t0 + 1, c, SE.cell(3, c).value).font = BOLD
    put_case(t0 + 2, "基準（情境 A；同第 4 列）", "PL 區塊 A", PB["A"], "PL!")
    put_case(t0 + 3, "情境 B（本案例的底）", "tsmc 顆數係數 B；BT 年增較低", PB["B"], "PL!")
    put_case(t0 + 4, "Wattonomics 錨定", "情境 B；FY2027 起 NVIDIA、非 NVIDIA 顆數與其他 AI × wta_27／wta_28／wta_29（mf 年別 dict）", RW, "")
    SE.cell(t0 + 5, 1, "差異%：Wattonomics 錨定 ÷ 基準 − 1"); SE.cell(t0 + 6, 1, "差異%：Wattonomics 錨定 ÷ 情境 B − 1")
    for c in "CDEGHI":
        for rr, rb in ((t0 + 5, t0 + 2), (t0 + 6, t0 + 3)):
            SE[f"{c}{rr}"] = f"=IFERROR({c}{t0 + 4}/{c}{rb}-1,\"\")"; SE[f"{c}{rr}"].number_format = "0.0%"
    SE.cell(t0 + 7, 1, WTA_NOTE)
    SE.cell(t0 + 8, 1, "FY2030–FY2032 收斂欄沿用本模型延伸表收斂法（由 FY2029 線性收斂），不另乘係數。")
    SE.cell(t0 + 9, 1, "目標價：Sens 頁目標價參數表只動 DCF 參數（WACC、β、ERP、g、RONIC、資本支出、營運資金、權重），不逐案例重算 DCF，本案例不列目標價。")
    return RW
wta_in_rows(); WTA_R = wta_sens()   # v0.13：放在 In 版面套用之後，確保在 In 頁最後
FD.yellow(IN)   # v0.4：DCF 判斷參數黃底
# ---------------- v0.3.1（2026-11-05）：只改展示層（個股 HTML 版面規格 v1.0；docs/plan/個股HTML版面規格.md）----------------
# README 頁最後新增「展示層」「命題回覆」兩段（HTML 讀；數字一律由公式帶出）；原 README 各列保留不動
def _row(ws, prefix, start=1, end=None):
    for r_ in range(start, (end or ws.max_row) + 1):
        if str(ws.cell(r_, 1).value or "").strip().startswith(prefix.strip()):
            return r_
    raise KeyError((ws.title, prefix))
_vt = _row(V, "目標價（DCF 與 Comparable 加權）"); _vd = _row(V, "DCF 目標價（情境加權）"); _vc = _row(V, "Comparable 目標價（相對倍數調整後）")
_vc0 = _row(V, "Comparable 目標價（市場主流同業法）"); _vup = _row(V, "上檔空間：加權目標價"); _vup0 = _row(V, "上檔空間：Comparable 目標價")
_vp = _row(V, "現價（"); _vcons = _row(V, "市場共識目標價"); _vpe27 = _row(V, "現價 ÷ FY2027 EPS"); _vpe28 = _row(V, "現價 ÷ FY2028 EPS"); _vfpe = _row(V, "前瞻 P/E")
_vrm = _row(V, "相對倍數調整係數"); _vmed = _row(V, "同業前瞻 P/E 中位數"); _vrec = _row(V, "投資建議")
_S = {s_: _row(PL, f"情境 {s_}", 4, 45) for s_ in "ABC"}
_P = lambda s_, lab: _row(PL, lab, _S[s_] + 1, _S[s_] + 13)
_inr = {str(IN.cell(r_, 1).value): r_ for r_ in range(4, IN.max_row + 1) if IN.cell(r_, 1).value}
_I = lambda k: f"In!E{_inr[k]}"
_T = lambda ref, f: f'TEXT({ref},"{f}")'
_hi = lambda ref: f'IF({ref}<0,"低 ","高 ")&TEXT(ABS({ref}),"0.0%")'
_sn = lambda ref: f'IF({ref}<0,"−","+")&TEXT(ABS({ref}),"0.0%")'
_sg = lambda ref: f'IF({ref}<0,"少 ","多 ")&TEXT(ABS({ref}),"0.0%")'
_se = lambda lab: _row(SE, lab, 4, 40)
_s_pl, _s_ph = _se("ABF 溢價 低"), _se("ABF 溢價 高"); _s_cl, _s_ch = _se("漲價年度化 8%"), _se("漲價年度化 22%")
_s_cap = _se("ABF 產能 低"); _s_ai = _se("AI 部署 ×0.8"); _s_gpu = _se("景碩 NVIDIA GPU 份額 高"); _s_cpu = _se("景碩 Vera CPU 份額 低"); _s_c = _se("情境 C")
_rc = lambda lab: _row(RC, lab, 4)
_rk27c, _rk27b, _rk28f, _rk28b, _rkf = _rc("FY2027 EPS vs 共識"), _rc("FY2027 EPS vs 券商平均"), _rc("FY2028 EPS vs FactSet"), _rc("FY2028 EPS vs 券商平均"), _rc("模型前瞻 12 月 EPS")
_rai26, _rai27 = _rc("FY2026 AI 載板占營收"), _rc("FY2027 AI 載板占營收")
_u = lambda lab: _row(UN, lab, 4, 30)
_ucpu, _uacc = _u("景碩份額：NVIDIA CPU"), _u("景碩加速器與 CPU 載板營收")
_cons27, _fs28 = _I("cons_eps27"), _I("fs_eps28")
_cmpB = lambda c_, s_, ref: f'IF(PL!{c_}{_P(s_, "EPS")}<{ref},"低於","高於")'
RD["A1"] = RD["A1"].value + "；v0.3.1（2026-11-05）只改展示層（README 新增展示層與命題回覆兩段、HTML 改用個股 HTML 版面規格 v1.0；數值格不變）"
RD["A1"] = RD["A1"].value.replace("v0.3.1（2026-11-05）只改展示層", "v0.4.1（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2（資本支出、折舊讀本模型排程；淨現金改 2026-09-30 資產負債表、stub 期滾到評價日；β 敏感度 β_u ± 0.3；Sens 新增美元口徑折現）；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；v0.3.1（2026-11-05）只改展示層")
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.3.1 新增，原 A4、A5、A6–A9 保留給下游）").font = BOLD; r += 1
for t_ in (
    "命題：景碩的 ABF 載板營收＝需求與產能取小；需求以 NVIDIA 自家 CPU（Grace→Vera）載板為主，加上份額不大的 GPU／ASIC 加速器載板、其他 AI 與非 AI 載板；BT 載板與合併的晶碩（隱形眼鏡）另依成長率推。漲價、K6 新產能與擴產支出能不能撐起目前的股價，分成三個問題。",
    "命題 1：AI 載板能長多大——NVIDIA CPU 載板份額與加速器顆數，能讓 AI 載板營收與占比成長多少。",
    "命題 2：產能與漲價才是關鍵——ABF 產能不足時，EPS 是由 AI 份額決定，還是由產能與漲價決定；EPS 能否從 FY2025 的個位數升到 FY2027 二十多元。",
    "命題 3：現價隱含什麼——以標準版 DCF（自由現金流折現）與同業倍數估出的每股價值，和現價相比是高還是低；兩種算法為何差很多。",
    f'="重點 1：投資建議"&Val!B{_vrec}&"。DCF 與同業倍數法各半的加權目標價約 "&{_T(f"Val!B{_vt}", "#,##0")}&" 元，比現價 "&{_T(f"Val!B{_vp}", "#,##0")}&" 元"&{_hi(f"Val!B{_vup}")}&"；只看市場主流同業法（同業前瞻本益比中位數 × 12 個月後的前瞻 EPS）約 "&{_T(f"Val!B{_vc0}", "#,##0")}&" 元（"&{_hi(f"Val!B{_vup0}")}&"），進加權的是乘上景碩長期相對同業倍數比 "&{_T(f"Val!B{_vrm}", "0.00")}&" 後的約 "&{_T(f"Val!B{_vc}", "#,##0")}&" 元；DCF 只有約 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元。市場分析師平均目標價約 "&{_T(f"Val!B{_vcons}", "#,##0")}&" 元。"',
    f'="重點 2：樂觀情境看產能與漲價，基準情境還要看 AI 份額（情境 B 的 FY2028 需求滿足率約 "&{_T(f"PL!F{_P('B', '  ABF 需求滿足率')}", "0%")}&"，接近 100% 時產能有餘，份額與顆數直接影響營收）。情境 A 的 ABF 需求滿足率 FY2027 約 "&{_T(f"PL!E{_P('A', '  ABF 需求滿足率')}", "0%")}&"、FY2028 約 "&{_T(f"PL!F{_P('A', '  ABF 需求滿足率')}", "0%")}&"（產能不足），所以敏感度測試（以情境 A 為基準、一次改一個輸入）中 AI 部署 ×0.8 的 FY2028 EPS 幾乎不變（"&{_sn(f"Sens!J{_s_ai}")}&"），景碩 GPU 份額改用券商說法（"&Sens!B{_s_gpu}&"）也幾乎不變（"&{_sn(f"Sens!J{_s_gpu}")}&"）；反之 ABF 溢價用低值或高值（假設）時 FY2028 EPS "&{_sg(f"Sens!J{_s_pl}")}&"／"&{_sg(f"Sens!J{_s_ph}")}&"，漲價年度化 "&{_T(f"In!D{_inr['carry']}", "0%")}&" 或 "&{_T(f"In!F{_inr['carry']}", "0%")}&"（基準 "&{_T(_I("carry"), "0%")}&"，假設）時 FY2027 EPS "&{_sg(f"Sens!F{_s_cl}")}&"／"&{_sg(f"Sens!F{_s_ch}")}&"，ABF 產能低值時 FY2028 EPS "&{_sg(f"Sens!J{_s_cap}")}&"。這些是測試案例，不是門檻。"',
    f'="重點 3：DCF 低，是因為擴產期自由現金流少、折現率高。標準版 DCF（無槓桿自由現金流折現）的資本支出讀本模型排程（情境 A：FY2027–FY2029 占營收 "&TEXT(DCF!C17,"0%")&"／"&TEXT(DCF!D17,"0%")&"／"&TEXT(DCF!E17,"0%")&"，之後線性收斂到 FY2032 長期穩態 "&TEXT(DCF!H17,"0%")&"；DCF 頁第 17 列；排程金額為假設），以 WACC "&TEXT(wacc,"0.0%")&" 折現（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 台灣國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為 自算 TW PCB／載板／CCL 產業 β 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），再扣晶碩非控制權益市值 "&TEXT(mi_v*10,"#,##0")&" 億元（上市子公司一律市值；帳面 93 億元），DCF 目標價約 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元；同業倍數法則直接反映市場目前給載板股的倍數（中位數 "&{_T(f"Val!B{_vmed}", "0.0")}&" 倍）。"',
    f'="重點 4：v0.4.1 起 DCF 的資本支出、折舊 FY2027–FY2029 改讀本模型自己的排程（PL 資本支出 "&TEXT(cx27*10,"#,##0")&"／"&TEXT(cx28*10,"#,##0")&"／"&TEXT(cx29*10,"#,##0")&" 億元，公司說的每年至少 200 億），淨現金改用 2026-09-30 資產負債表（非流動合約負債 "&TEXT(1.472*10,"#,##0.0")&" 億元視為類債務扣除）並滾到評價日；DCF 目標價為 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元、加權目標價為 "&{_T(f"Val!B{_vt}", "#,##0")}&" 元，投資建議"&Val!B{_vrec}&"。終值現值占企業價值：情境 A "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"、B "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、C "&TEXT(Val!D{SDCF["tvsh"]},"0%")&IF(MAX(Val!B{SDCF["tvsh"]}:Val!D{SDCF["tvsh"]})>0.8,"（情境 "&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"超過 80%）","（三情境皆未超過 80%）")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍（情境 B）。DCF 參數中 β 與 ERP 對加權目標價的影響最大（以情境加權目標價為基準：β_u ∓ 0.3 時 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"；ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"）。美元口徑折現（Sens 案例：rf 改用美國 10 年期 "&TEXT(rf_us,"0.00%")&"，ke＝"&TEXT(rf_us,"0.00%")&"＋β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&"＋CRP "&TEXT(crp,"0.00%")&"）＝"&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，g＝MIN(3%, "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.0%")&"，其他不變）時加權目標價 "&TEXT(Sens!C{_tvs[0] + 9},"#,##0")&" 元（相對基準 "&TEXT(Sens!D{_tvs[0] + 9},"+0.0%;-0.0%")&"）；基準維持新台幣利率＋固定匯率。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上方三個命題）").font = BOLD; r += 1
for t_ in (
    f'="AI 載板能長多大？答：情境 A 的 AI 載板營收由 FY2026 約 "&{_T(f"PL!D{_P('A', '  AI 載板')}*10", "#,##0")}&" 億元增至 FY2028 約 "&{_T(f"PL!F{_P('A', '  AI 載板')}*10", "#,##0")}&" 億元（情境 B 約 "&{_T(f"PL!F{_P('B', '  AI 載板')}*10", "#,##0")}&" 億、情境 C 約 "&{_T(f"PL!F{_P('C', '  AI 載板')}*10", "#,##0")}&" 億）；AI 載板占營收由 FY2026 約 "&{_T(f"Recon!C{_rai26}", "0.0%")}&" 升到 FY2027 約 "&{_T(f"Recon!C{_rai27}", "0.0%")}&"。主力是 NVIDIA CPU 載板：景碩份額 CY2026 約 "&{_T(f"Units!C{_ucpu}", "0%")}&"（公司與券商說法）、CY2027 起 "&{_T(f"Units!D{_ucpu}", "0%")}&"–"&{_T(f"Units!E{_ucpu}", "0%")}&"（假設），加速器與 CPU 載板營收由 CY2026 約 "&{_T(f"Units!C{_uacc}", "#,##0")}&" 百萬美元增至 CY2028 約 "&{_T(f"Units!E{_uacc}", "#,##0")}&" 百萬美元。"',
    f'="產能與漲價才是關鍵？答：樂觀情境是，基準情境還要看份額。ABF 營收受產能限制（情境 A 需求滿足率 FY2027 "&{_T(f"PL!E{_P('A', '  ABF 需求滿足率')}", "0.0%")}&"、FY2028 "&{_T(f"PL!F{_P('A', '  ABF 需求滿足率')}", "0.0%")}&"；產能指數 FY2027 "&{_T(_I("cap_27"), "0.00")}&"、FY2028 "&{_T(_I("cap_28"), "0.00")}&"，FY2028 起由公司規劃依核准的資本支出放大，換算值），情境 A 的份額或顆數變動多半被產能吃掉；情境 B 的 FY2028 需求滿足率約 "&{_T(f"PL!F{_P('B', '  ABF 需求滿足率')}", "0%")}&"，產能有餘時份額與顆數才直接影響營收（見重點 2）。EPS 由 FY2025 的 "&{_T(f"PL!C{_P('A', 'EPS')}", "0.00")}&" 元、FY2026 的 "&{_T(f"PL!D{_P('A', 'EPS')}", "0.00")}&" 元，到 FY2027 三情境 "&{_T(f"PL!E{_P('A', 'EPS')}", "0.00")}&"／"&{_T(f"PL!E{_P('B', 'EPS')}", "0.00")}&"／"&{_T(f"PL!E{_P('C', 'EPS')}", "0.00")}&" 元（A／B／C）"&IF(AND(MIN(PL!E{_P('A', 'EPS')},PL!E{_P('B', 'EPS')},PL!E{_P('C', 'EPS')})>=20,MAX(PL!E{_P('A', 'EPS')},PL!E{_P('B', 'EPS')},PL!E{_P('C', 'EPS')})<30),"，都在二十多元","")&"；FY2028 為 "&{_T(f"PL!F{_P('A', 'EPS')}", "0.00")}&"／"&{_T(f"PL!F{_P('B', 'EPS')}", "0.00")}&"／"&{_T(f"PL!F{_P('C', 'EPS')}", "0.00")}&" 元。對照共識：FY2027 共識 "&{_T(_cons27, "0.00")}&" 元，情境 A "&{_cmpB("E", "A", _cons27)}&"、B "&{_cmpB("E", "B", _cons27)}&"、C "&{_cmpB("E", "C", _cons27)}&"；FY2028 FactSet 共識 "&{_T(_fs28, "0.00")}&" 元，情境 A "&{_cmpB("F", "A", _fs28)}&"、B "&{_cmpB("F", "B", _fs28)}&"、C "&{_cmpB("F", "C", _fs28)}&"；券商平均 FY2027 "&{_T(f"Recon!B{_rk27b}", "0.00")}&"、FY2028 "&{_T(f"Recon!B{_rk28b}", "0.00")}&" 元"&IF(AND(PL!E{_P("A", "EPS")}<Recon!B{_rk27b},PL!F{_P("A", "EPS")}<Recon!B{_rk28b}),"，三情境都低於","")&"。"',
    f'="現價隱含什麼？答：現價約為情境 A FY2027 EPS 的 "&{_T(f"Val!B{_vpe27}", "0.0")}&" 倍、FY2028 EPS 的 "&{_T(f"Val!B{_vpe28}", "0.0")}&" 倍。同一時間窗（未來 12 個月）比較，本模型情境 A 的未來 12 個月 EPS 比共識前瞻 12 個月 EPS "&{_hi(f"Recon!D{_rkf}")}&"。加權目標價約 "&{_T(f"Val!B{_vt}", "#,##0")}&" 元，比現價"&{_hi(f"Val!B{_vup}")}&"，投資建議"&Val!B{_vrec}&"。兩種算法差很多：同業倍數法（市場主流約 "&{_T(f"Val!B{_vc0}", "#,##0")}&" 元、相對倍數調整後約 "&{_T(f"Val!B{_vc}", "#,##0")}&" 元）高於現價，DCF 約 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元遠低於現價；"&IF(ABS(Val!B{_vup})<0.1,"現價大致落在兩者各半的位置","現價與兩者各半的加權值有明顯差距")&"，要再往上，需要擴產後的現金流比本模型高（資本支出提早下降，或漲價比假設好）。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "HTML 輔助數字（展示層用；只引用 Val 頁）").font = BOLD; r += 1
RD.cell(r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(r, 2, f"=Val!B{_vc}/Val!B{_vp}-1").number_format = "0.0%"
# ---------------- v0.4.2（2026-11-06）：第三輪修正（合併前；r3_post.py，項目編號對照第三輪修正清單）----------------
import r3_post  # noqa: E402
R3 = dict(PX={"3189.TW": 822, "3037.TW": 888, "8046.TW": 1080, "4062.T": 8037, "009150.KS": 1115000, "ATS.VI": 130.6},
          OLD={("3037.TW", "2026-10-22"): 1085, ("8046.TW", "2026-09-07"): 1050, ("4062.T", "2026-10-16"): 9764,
               ("009150.KS", "2026-08-28"): 1421000, ("ATS.VI", "2026-10-23"): 139.00},
          px="3189.TW", px_src="stockanalysis", fpe=("fpe", 986, "2026-10-22"),
          stub="含 stub 期的會計年度 FY2026 FCFF（PL 推導區塊 FY2026 欄：EBIT ×（1 − 稅率）＋折舊 − 資本支出 − 營運資金增加）× stub_frac")
r3_post.apply(wb, R3)
RD.cell(RD.max_row + 1, 1, 'v0.4.2（2026-11-06）：第三輪修正（合併前）。(1) 非控制權益改市值（上市子公司一律市值）：晶碩（6491）2026-11-04 收盤 398.5 × 76.80 百萬股 × 外部持股 69.67%（景碩合計持股 30.33%）＝213 億元（帳面 93 億）；WACC 權重與 β 重新加槓桿的 E 改為景碩市值＋晶碩非控制權益市值。(2) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（現價 986 → 822；同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤；本公司前瞻 P/E 同法換算，共識前瞻 EPS 不變）。(3) README 重點 3 改引用 DCF 頁資本支出排程（FY2027–29 占營收、收斂到 FY2032 穩態），刪除過時的近三年平均說法。(4) HTML 情境驅動表依 In 頁「情境驅動對照」節標題取列並自檢；情境定義 kv 三格對正（原錯一列）；情境名稱、收斂法列名、上檔空間級距、stub 說明、g 上限列名、README 舊重點觀察改公式；工具字樣改「未取得」。')
RD["A1"] = RD["A1"].value + '；v0.4.2（2026-11-06）第三輪修正：晶碩非控制權益改市值、現價與同業報價統一為 2026-11-04 收盤、HTML 情境驅動表與情境定義修正'
# ---------------- v0.4.3（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（px1105_post.py；工作單 px1105）----------------
import px1105_post  # noqa: E402
P5 = dict(ver="v0.4.3", px="3189.TW", fpe='fpe',
          PX4={"3189.TW": 822, "3037.TW": 888, "8046.TW": 1080, "4062.T": 8037, "009150.KS": 1115000, "ATS.VI": 130.6},
          PX5={"3189.TW": 740, "3037.TW": 800, "8046.TW": 972, "4062.T": 6726, "009150.KS": 944000, "ATS.VI": 110.2})
px1105_post.apply(wb, P5)
# ---------------- v0.4.4（2026-11-15）：三層協調 C4 兩讀數（tools/coord/；快照 kinsus/coord_alt.json）＋個股 HTML 版面規格 v1.3＋C0（實績）（v044_post.py；只新增頁與列，既有數值格不變）----------------
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.4.3", "v0.4.4", "2026-11-15")
    if not os.environ.get("KS_OVERRIDE") and not os.environ.get("KS_SNAP"):
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import v044_post  # noqa: E402

        def _drv(P_, pb_):
            g_ = lambda p_: f"PL!F{v044_post.lab(P_, p_, pb_)}"
            T_, TX_ = v044_post.T, v044_post.TX
            return (T_("分部營收推導（情境 B）：ABF 載板＝MIN（需求，產能）；需求＝加速器與 NVIDIA CPU 載板（顆數 × 每顆金額 × 份額 × 溢價 × 漲價年度化）＋其他 AI 載板（隨交換晶片與交換器市場成長）＋非 AI；"
                       "BT 與其他載板依情境別年增、晶碩（隱形眼鏡）依成長率推算；三項相加為合併營收。FY2028 ABF 載板 "), TX_(g_("ABF 載板營收 ＝"), "0.0"), T_("、BT 與其他載板 "), TX_(g_("BT 與其他載板"), "0.0"),
                    T_("、晶碩 "), TX_(g_("晶碩（隱形眼鏡）"), "0.0"), T_("，合計 "), TX_(f"PL!F{v044_post.lab(P_, '營收', pb_, exact=True)}", "0.0"), T_(" 十億元。"))
        _H = "公司 IFRS 合併綜合損益表（含晶碩；經 stockanalysis.com 年度損益表轉載，網址見 Sources 頁；百萬元換算十億元；FY2025 與 Q 頁既有值相符；MOPS 原文待人工複核）"
        CO44 = dict(
            ver="0.4.4", name="景碩", cur="元", folder="kinsus", sens_py="sens_kinsus.py",
            pl_a="情境 A（樂觀）：", pl_b="情境 B（基準）：", pl_ni="歸屬母公司淨利", pl_cni="合併淨利（含非控制權益）",
            pl_gaap_extra="景碩合併晶碩（隱形眼鏡），晶碩淨利約七成屬非控制權益，故歸屬母公司淨利明顯低於合併淨利；本表另列非控制權益。",
            pl_tax_label="所得稅", pl_tax_note="實績＝所得稅費用；預測期＝稅前利益 − 合併淨利（PL 情境 B）；FY2030E 合併淨利＝歸屬淨利 × FY2029 合併 ÷ 歸屬（同 DCF 頁）",
            hist_src=_H,
            hist=[("rev", "營收（含晶碩）", [42.441, 26.832, 30.535, "=a25_rev"]), ("cogs", "營業成本", [26.729, 20.075, 21.867, 31.037]),
                  ("gp", "毛利", [15.712, 6.758, 8.668, "=a25_gp"]), ("opx", "營業費用（推銷、管理、研發）", [6.135, 5.715, 7.572, "=a25_opx"]),
                  ("oi", "營業利益", [9.576, 1.042, 1.095, "=a25_oi"]), ("pti", "稅前利益", [10.092, 1.426, 1.603, 3.087]),
                  ("tax", "所得稅費用", [2.158, 0.256, 0.272, 0.370]), ("nci", "非控制權益損益（主要為晶碩）", [0.957, 1.123, 1.282, "=a25_nci"]),
                  ("ni", "稅後淨利（歸屬母公司）", [6.977, 0.048, 0.049, "=a25_ni"]), ("eps", "EPS 基本（元）", [15.47, 0.11, 0.11, "=a25_eps"]),
                  ("epsd", "EPS 稀釋（元）", [15.07, 0.10, 0.11, 3.49])],
            hist_sh=[0.451, 0.452, 0.454, None],
            sil_reads=[*[(f"sh_nv_{y}", f"景碩占 NVIDIA 加速器（GPU）載板 20{y}", f"abf_ks_nv_{y}") for y in (26, 27, 28, 29)],
                       *[(f"sh_ot_{y}", f"景碩占非 NVIDIA 加速器載板（金額）20{y}", f"abf_ks_ot_{y}") for y in (26, 27, 28, 29)],
                       *[(f"cap_{y}", f"景碩 ABF 產能指數 20{y}", f"abfcap_ks_{y}") for y in (27, 28, 29)],
                       ("v_ot", "非 NVIDIA 加速器每顆載板金額 ÷ NVIDIA", "abf_vot"), ("ib_sh26", "Ibiden 占 NVIDIA 加速器載板 2026", "abf_ibsh26"), ("fx", "匯率（新台幣 ÷ 美元）", "fx_twd")],
            sil_use="PL 引擎 A、B 節（份額、產能、每顆金額、匯率）",
            peer_reads=[("v26", "FY2026 每顆 NVIDIA 加速器載板金額（US$）", "ibiden/dist Units 頁（Ibiden 模型權威）"), ("g_asp", "每顆載板金額年增", "ibiden/dist In 頁 g_asp"),
                        *[(f"un_nv_{y}", f"欣興占 NVIDIA 加速器載板 20{y}（份額合計檢查用）", "unimicron/dist In 頁") for y in (26, 27, 28, 29)],
                        *[(f"np_nv_{y}", f"南電占 NVIDIA 加速器載板 20{y}（份額合計檢查用）", "nanya_pcb/dist In 頁") for y in (26, 27, 28, 29)],
                        *[(f"swm_{y}", f"交換晶片與交換器市場 20{y}（US$B）", "markets/network/dist Mkt 頁") for y in (26, 27, 28, 29)]],
            c0_nocomp_note="無可比層級量的項目：景碩 ABF、AI 載板營收（層級 abfrev_ks26 由本模型推得，見本頁 4. C0（實績））；NVIDIA CPU（Grace／Vera）載板份額與每顆金額（Siliconomics 無對應值）；交換器市場 swm_*（唯讀 markets/network）。",
            act=dict(cum=43.509, q3="=q3_rev", sil_key="abfrev_ks26", sil_fx=32.5,
                     sil_note="景碩模型 Q!G22：FY2026 ABF 營收 NT$22.9B ÷ 32.5（2026-10-27 dist）",
                     cum_src="TechNews 財報助手 2026-11-06：10 月合併營收 53.68 億元（月增 3.6%、年增 49.0%）、前 10 月累計 435.09 億元（年增 35.4%；網址見 Sources 頁）；"
                             "驗算：前 9 月 381.41 億（TechNews 2026-10-06）＋ 10 月 53.68 億 ＝ 435.09 億；合併營收含晶碩",
                     q3_src="In 頁 q3_rev（連格）：145.40 億元，公司 2026-10-30 重大訊息「董事會通過 115 年第 3 季合併財務報告」與 3Q26 綜合損益表（Yahoo 股市轉載）；前三季 381.41 億與月營收一致",
                     sh_src="MoneyDJ 2026-01-19：ABF 約 30–40%；富果 2Q25 法說摘要：2Q25 ABF 約 40%（In 頁 mx_abf 來源，Interested-party）；也是 Siliconomics abfrev_ks26 推導用的占比（同源）",
                     scope_note="同口徑對象是合併營收（ABF、BT 與其他載板、晶碩隱形眼鏡）；ABF 或加速器載板單獨營收：無可比實績（公司未揭露產品別金額，占比為法說口述或法人估計；占比 × 營收屬 Assumed）。",
                     concl="層級值 abfrev_ks26 由本模型 FY2026 ABF 營收（FY2026 營收錨點 × ABF 占比 42%）÷ 32.5 推得，換算回合併營收時 ABF 占比與匯率往返消去，本表等於「實績 vs 本模型 FY2026 營收錨點」，"
                           "不檢驗 Siliconomics 的獨立估計；缺 ABF／加速器與 CPU 載板單獨營收揭露。對帳中 0，不開對帳單",
                     read="讀法：公司實績是月營收與季報原文、本身獨立；層級值 abfrev_ks26 由本模型 FY2026 ABF 營收推得（景碩份額 abf_ks_* 也來自本模型），本表換算回合併營收時 ABF 占比與匯率消去，只剩「實績 vs 本模型錨點」（層級值四捨五入到 0.70 US$B，與錨點差約 0.5%）；"
                          "錨點本身含 1–3Q26 實績，所以主讀數差距主要反映 4Q26 假設與線性時差，不是層級檢驗。判定標參考（同源校準），C0（實績）結論為無可比實績（層級值同源）。"),
            sens_o3=("ABF 價格溢價路徑", "ABF 漲價年度化"), sens_o3_txt=("ABF 價格溢價快速回落／延續 ", "漲價年度化 8%／22% "),
            drv_parts=_drv,
            ver_line="v0.4.4（2026-11-15）：個股 HTML 版面規格 v1.3（樣板 NVIDIA、Ibiden、欣興、南電）、三層協調兩讀數（tools/coord）與 C0（實績）。新增 Hist 頁（損益表歷史 FY2022–FY2025）、RevDCF 頁（反向 DCF）、PL 頁末標準損益表（FY2023A–FY2025A 實績＋FY2026E–FY2030E 情境 B，GAAP，另列晶碩非控制權益）、"
                     "Val 頁末 0.7 四個目標價、Sens 頁末加權目標價相對基準（業務主因整本重算快照）、Coord 頁（兩讀數、讀取層級、C0（實績）：2026 年 1–10 月營收與 3Q26 營收 vs Siliconomics 景碩 ABF 營收換算值；層級值同源，無可比實績）、README 頁末 v1.3 白話列。"
                     "既有數值格不變，加權目標價與評等不變",
            a1_old="收支與估值模型 v0.3（AI 半導體 Project", a1_oldver="v0.3",
            pl_b_title='="情境 B（基準）：tsmc 顆數係數 B（CY2028 ×"&TEXT(um28_B,"0.00")&"、CY2029 ×"&TEXT(um29_B,"0.00")&"；讀 Siliconomics 基準係數）；BT 與其他載板年增 20%／5%／3%"',
            sources=[("公司（C0 實績）：TechNews 財報助手 2026-11-06（10 月營收 53.68 億、前 10 月累計 435.09 億）", "https://finance.technews.tw/2026/11/06/kinsus-3189-202610-financial-report/"),
                     ("Hist 頁：stockanalysis.com 年度損益表（FY2022–FY2025，公司財報轉載）", "https://stockanalysis.com/quote/tpe/3189/financials/income-statement/")])
        print(v044_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR, CO44))
# v0.4.5（2026-11-16）：現價與同業報價改 2026-11-13 收盤（px1113_post.py；工作單 px1113；只換價格，公式與架構不改）
import px1113_post  # noqa: E402
import px1120_post  # noqa: E402
px1113_post.apply(wb, dict(ver="v0.4.5", prev="v0.4.4", px="3189.TW", fpe="fpe", d0="2026-11-05"))
# v0.4.6（2026-11-21）：現價與同業報價改 2026-11-20 收盤（px1120_post.py；工作單 px1120）
px1120_post.apply(wb, dict(ver="v0.4.6", prev="v0.4.5", px="3189.TW", fpe="fpe", d0="2026-11-13"))
# v0.4.7（2026-12-06，Gemini G-A01 第 05 批）：淨現金橋、評價用股數與晶碩市值改 3Q26 財報
_RD7 = wb["README"]
_RD7["A1"] = _RD7["A1"].value.replace("收支與估值模型 v0.4.6", "收支與估值模型 v0.4.7") + "；v0.4.7（2026-12-06）淨現金橋、評價用股數與晶碩市值改 3Q26 財報"
_vr7 = [r for r in range(1, _RD7.max_row + 1) if str(_RD7.cell(r, 1).value or "").startswith("v0.4.6（2026-11-21）")]
for _r7, _new7 in zip(_vr7, ['v0.4.7（2026-12-06）：依 115 年第三季合併財務報告（安永 2026-10-30 核閱）更正淨現金橋與股數——(1) 債務 11.918 → 15.543（補一年內到期之長期借款 3.625，帳列其他流動負債）；(2) 現金再扣客戶存入保證金 4.429（財報列為來自籌資活動之負債）；(3) 4Q26 與評價用股數 0.5190 → 0.5269 十億股（期末流通；原由 EPS 反推的 3Q 加權股數，未含期中現增的全部股數）；(4) 晶碩非控制權益市值改用現行股數 78.02 百萬股、外部持股 70.45%，股價納入每週換價（原停在 11-05 收盤 399.5）；(5) 12 個月內股利 0.880 → 1.518 元（FY2025 現金股利 7.996 億 ÷ 評價用股數）。現行數字見 Val 頁。上一版：', 'v0.4.7（2026-12-06）：淨現金橋、評價用股數、晶碩市值與股利改財報實績（Gemini G-A01 第 05 批）；上一版：']):
    _RD7.cell(_r7, 1).value = _new7 + _RD7.cell(_r7, 1).value
# v0.4.8（2026-12-07，Gemini G-A01 ibiden-01 連動）：上游 Ibiden v0.5.9 FY2026 營收預測 550 → 565 十億日圓（每顆 NVIDIA 加速器載板金額讀 Ibiden Units 頁），本模型公式不改；版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev="v0.4.7", ver="v0.4.8", built="2026-12-07", note="上游 Ibiden v0.5.9 改值連動（Gemini G-A01 ibiden-01 連動）：Ibiden FY2026 營收預測 550 → 565 十億日圓（公司中間期決算短信上修，預設全數歸電子事業），本模型讀 Ibiden Units 頁的 FY2026 每顆 NVIDIA 加速器載板金額 v26 215.31 → 223.92 美元，加權目標價 562.88 → 566.59 元、評等中立不變；欣興 v0.4.8、南電 v0.3.9 成品同批改版（份額讀數不變）；本模型公式與自身假設不變。現行數字見 Val 頁", short="上游 Ibiden v0.5.9 改值連動（Gemini G-A01 ibiden-01 連動）"))
# v0.5（2026-12-25）：用公司自己的月營收、董事會資本支出與輝達出資消息；資本支出、產能、份額一起改（見 README.md v0.5）
print(_vn.apply(wb, prev="v0.4.8", ver="v0.5", built="2026-12-25", note="(1) 4Q26 營收季增 12% → 12.2%（10、11 月月營收）、毛利率 32% → 33.9%（沿用 3Q26 實績）；(2) 資本支出 170／160／120 → 每年 200 億（公司 2026-12-21：每年至少 200 億），ABF 產能指數 1.50／1.85 → 1.55／1.98 同比例放大；(3) NVIDIA GPU 載板份額 5%／6% → 7%／8%（輝達出資擴產；四家合計 ≤ 100%）；輝達出資的會計性質未公告，只列敏感度；(4) 同業與本公司共識換第三季財報後的未來 12 個月每股盈餘、同業法時點由股價日自動算、ABF 溢價改自存、保守情境顆數係數隨上游。各項影響見 kinsus/README.md；現行目標價與評等見 Val 頁", short="月營收、資本支出與產能、輝達出資擴產入模"))
import r2_post; r2_post.apply(wb, "kinsus", "3189.TW", UN_F, rel(UN_F))   # 第二輪：同業倍數改讀 data/inputs/peers_ntm.csv、Val 0.8 其他讀法
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "kinsus")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("KINSUS_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE, "UN_NOTE": UN_NOTE, "T": T, "T10": T10,
               "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0, "FCF_ROW": FCF_ROW, "NCASES": len(cases)},
              open(os.environ["KINSUS_ROWMAP"], "w"), ensure_ascii=False, indent=1)
