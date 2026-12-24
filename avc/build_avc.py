# 奇鋐（3017）收支與估值模型（v0.3.5 起加版面 v1.3 與三層協調，見 v13_post.py；初版 v0.2（AI 半導體 Project：電源與散熱次產業，樣板＝delta/）
# 用法：python3 avc/build_avc.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；市場與每架內容以美元輸入、以匯率 fx 換算；EPS：新台幣。
# 口徑：歸屬母公司淨利（合併淨利 − 非控制權益；富世達為子公司）。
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
import fcff_dcf as FD   # v0.3：標準版 DCF（無槓桿自由現金流＋WACC）共用模組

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
DEL_F = only("delta/dist/*.xlsx")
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
    if k in ("racks", "capit", "cool"):
        BR[k] = (r[4].value, r[7].value, f"{rel(BR_F)}｜In!E{r[0].row}（GB300）、H{r[0].row}（VR200）")
assert len(BR) == 3, BR.keys()
DLC = None
for r in openpyxl.load_workbook(DEL_F, data_only=True)["Units"].iter_rows(min_row=4):
    if r[0].value == "台達電液冷營收":
        DLC = ([r[2 + j].value for j in range(4)], f"{rel(DEL_F)}｜Units!C{r[0].row}:F{r[0].row}")
assert DLC and all(v is not None for v in DLC[0]), DLC

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B），市場與每架內容為美元；比例：%。每個輸入盡量附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝奇鋐法說（經鉅亨、優分析、時報轉述）與月營收公告；公司的產品比重說法為 Interested-party；券商估計皆為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
UA4Q = "https://uanalyze.com.tw/articles/1131748834"
UA2Q = "https://uanalyze.com.tw/articles/5815653290"
WR1Q = "https://wantrich.chinatimes.com/news/20260514900569-420101"
WR2Q = "https://wantrich.chinatimes.com/news/20260813900226-420101"
KGI08 = "https://www.kgi.com.hk/zh-cn/-/media/files/kgishk/research-reports/tw-reports/asia-vital-components-3017-tt20260812en.pdf"
KGI05 = "https://www.kgi.com.hk/zh-cn/-/media/files/kgishk/research-reports/tw-reports/asia-vital-components_20260805_en.pdf"
TN09 = "https://finance.technews.tw/2026/10/07/avc-3017-202609-financial-report/"
TN1019 = "https://finance.technews.tw/2026/10/19/avc-target-price/"
TN0429 = "https://finance.technews.tw/2026/04/29/avc-ai-server/"
ETTF = "https://finance.ettoday.net/news/3220835"
HIS = "https://histock.tw/stock/3017/%E5%88%A9%E6%BD%A4%E6%AF%94%E7%8E%87"
# v0.3.6（2026-11-15）：3Q26 財報滾入（事實總帳 avc/data/avc_facts_20261115.json）
FR3 = "奇鋐 115 年第三季合併財務報告（安永 2026-11-10 核閱；公開資訊觀測站）"
MOPS_BS = "公開資訊觀測站 t164sb03 合併資產負債表 115/09/30（千元；https://mops.twse.com.tw/mops/#/web/t164sb03 ，companyId 3017、115 年第 3 季；2026-11-15 讀取）"
MOPS_IS = "公開資訊觀測站 t164sb04 合併綜合損益表 115 年第 3 季（單季與 1–9 月累計，千元；https://mops.twse.com.tw/mops/#/web/t164sb04 ，2026-11-15 讀取）"
FB_BS = "富邦 e-Broker 資產負債表季表（合併，百萬元；2026.3Q 欄；2026-11-15 讀取）https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_3017.djhtm"
TN10 = "https://finance.technews.tw/2026/11/08/avc-3017-202610-financial-report/"
UA3Q = "https://uanalyze.com.tw/articles/9857458877"

sec("A. AI 部署規模（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；本模型以此除以每 GW IT 資本支出得到部署 GW" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics v20.1 IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合每 GW 數值用）", "%", *SIL.vals("vr26"), "Interested-party", "TrendForce 2026 組合 Rubin 22%（經 markets/memory；與 delta 模型相同）", "公司 2Q26 法說：GPU 量在 3Q 末放大，Vera Rubin 下半年推出（時報 2026-06-02 股東會）")
inp("racks_gb", "每 GW 機架數（GB300）", "架", None, BR["racks"][0], None, "Derived", BR["racks"][2], "Tokenomics（經橋接表）")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "同上")
inp("cool_gb", "GB300 每架機架內液冷（運算匣＋交換匣，橋接表）", "US$K", None, BR["cool"][0], None, "Interested-party", BR["cool"][2], "Morgan Stanley（經 Tom's Hardware 2025-11-05）：GB300 NVL72 冷卻 BOM US$49.9K；不含 CDU、分歧管")
inp("cool_vr", "VR200 每架機架內液冷（橋接表）", "US$K", None, BR["cool"][1], None, "Interested-party", BR["cool"][2], "同上：VR NVL144 US$55.7K（運算匣每匣 2,660、交換匣每匣 870）")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("fx", "匯率（新台幣 ÷ 美元）", "NT$/US$", *SIL.vals("fx_twd"), "Derived", "與 delta 模型相同（公司 2Q26 法說換算隱含約 32.7）", "凱基 2026-08-12：市值 NT$1,148bn ≈ US$33.6bn（隱含約 34.2，口徑待查）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"dlc_{y}", f"台達電液冷營收 20{y}（台達電模型，情境 A；Recon 用）", "US$B", None, DLC[0][j], None, "Derived", DLC[1],
        "只作對帳（台達電液冷多在機架外：CDU、Liquid-to-Air），不進本模型計算" if y == 26 else "同上")

sec("B. 液冷內容、滲透率與奇鋐份額（每架液冷內容取自橋接表；分歧管、內容調整、滲透率、份額為本模型 Assumed）")
inp("mani", *SIL.row9("lc_mani")[1:])   # Siliconomics M19
for y in (27, 28, 29):
    inp(f"lcadj_{y}", *SIL.row9(f"lc_adj_{y}")[1:])   # Siliconomics M19
for y in (26, 27, 28, 29):
    inp(f"lpen_{y}", *SIL.row9(f"lc_pen_{y}")[1:])   # Siliconomics M19（行業情境：FY2027 起 A 高、B 基準、C 低）
for y in (27, 28, 29):
    inp(f"rel_{y}", *SIL.row9(f"lc_avrel_{y}")[1:])   # Siliconomics M19
for y, lo, b, hi in ((27, 0.60, 0.75, 0.90), (28, 0.45, 0.65, 0.85), (29, 0.40, 0.60, 0.80)):
    inp(f"acr_{y}", f"AI 氣冷每 GW 營收 20{y} ÷ 2026（相對值）", "x", lo, b, hi, "Assumed",
        "氣冷轉液冷：液冷滲透率上升，每 GW 氣冷金額下降（本模型推論）" if y == 27 else "同上",
        "Trainium 3、T3 機櫃 2H26 以氣冷為主，T3 液冷 2027 起（凱基 2026-08-05）" if y == 27 else "—")

sec("C. 營收結構錨點（公司揭露比例 × 營收）")
inp("srv_25", "2025 年伺服器與網通 ÷ 營收", "%", None, 0.52, None, "Interested-party", "凱基 2026-08-12（網址見 Sources）：伺服器與網通 2025 年 52%、1H25 48%", "第二來源：未找到（凱基 2026-08-05 另列伺服器 52%＋網通 7%，口徑不一）")
inp("srv_26", "2026 年伺服器與網通 ÷ 營收", "%", 0.66, 0.67, 0.69, "Interested-party", UA2Q + "：1H26 伺服器應用 649.19 億元、占 66.1%（公司）", WR1Q + "：1Q26 伺服器與網通約 66.4%；凱基估 2026 年 69%")
inp("lc_25", "2025 年液冷 ÷ 營收", "%", 0.10, 0.15, 0.20, "Assumed", "未找到（公司稱 2025 年為液冷元年，未揭露比重）", "只影響 FY2025 拆分的顯示，不影響預測")
inp("lc_26", "2026 年液冷 ÷ 營收", "%", 0.28, 0.32, 0.35, "Interested-party", TN0429 + "：澳系券商估今年液冷占營收 30–35%", "凱基：2027 年液冷超過營收 50%（2026 年未給）；公司：液冷占比持續提升（未給數字）")
inp("aiair", "伺服器與網通中非液冷部分屬 AI 的比例（其餘為一般伺服器、網通）", "%", 0.40, 0.60, 0.80, "Assumed", "未找到（公司未拆 AI 與一般伺服器）", "含 AI 伺服器氣冷模組、3D VC、AI 機殼與機櫃、交換器散熱")
for y, lo, b, hi in ((27, 0.0, 0.08, 0.15), (28, 0.0, 0.06, 0.12), (29, 0.0, 0.05, 0.10)):
    inp(f"g_gen_{y}", f"一般伺服器與網通營收年增 20{y}", "%", lo, b, hi, "Assumed", "一般伺服器換機（Intel、AMD 新平台）與交換器" if y == 27 else "同上", "—")
for y, lo, b, hi in ((27, 0.0, 0.06, 0.12), (28, 0.0, 0.05, 0.10), (29, 0.0, 0.04, 0.08)):
    inp(f"g_nai_{y}", f"非伺服器營收年增 20{y}（3C、系統、富世達軸承與鉸鏈）", "%", lo, b, hi, "Assumed",
        "2026 錨點非伺服器約 +11%（Q 頁）；手機與平板 VC 目標營收 5–10%（公司 4Q25 法說，優分析）" if y == 27 else "同上",
        "1H26 機殼 +134%、散熱 +96%（凱基轉述公司）" if y == 27 else "—")

sec("D. 毛利率")
inp("d_lc", "液冷毛利率高於其他營收的幅度", "pt", 0.02, 0.06, 0.10, "Assumed", "公司：氣冷轉液冷顯著提升產品 ASP 與獲利（1Q26 法說，時報 2026-05-14）", "產品別毛利率：未找到；毛利率 FY2025 25.8% → 2Q26 32.6%，同期伺服器比重 52% → 66%")

sec("E. FY2026 錨點（1–3Q26 財報實績＋4Q26 假設；3Q26 財報 2026-11-10 公告）")
inp("q3_rev", "3Q26 營收（財報單季）", "NT$B", None, 59.089348, None, "Verified", MOPS_IS + "：營業收入 59,089,348 千元", TN09 + "：7–9 月月營收合計 590.89 億元（同值）")
inp("q3_gp", "3Q26 營業毛利（財報單季）", "NT$B", None, 20.010136, None, "Verified", MOPS_IS + "：營業毛利 20,010,136 千元（33.86%）", UA3Q + "：毛利率 33.86%")
inp("q3_oi", "3Q26 營業利益（財報單季）", "NT$B", None, 16.855545, None, "Verified", MOPS_IS + "：營業費用 3,154,591；營業利益 16,855,545 千元（28.53%）", UA3Q + "：營業利益 168.56 億元")
inp("q3_pbt", "3Q26 稅前淨利（財報單季）", "NT$B", None, 16.75208, None, "Verified", MOPS_IS + "：營業外 −103,465；稅前淨利 16,752,080 千元", "所得稅 4,165,969、本期淨利 12,586,111、非控制權益淨利 1,022,351 千元")
inp("q3_ni", "3Q26 歸屬母公司淨利（財報單季）", "NT$B", None, 11.56376, None, "Verified", MOPS_IS + "：母公司業主淨利 11,563,760 千元；基本 EPS 29.32、稀釋 29.09", UA3Q + "：歸屬母公司淨利 115.64 億元、EPS 29.32")
inp("ytd_rev", "1–3Q26 營收（財報累計）", "NT$B", None, 157.248258, None, "Verified", MOPS_IS + "：1–9 月營業收入 157,248,258 千元", TN09 + "：前 9 月月營收 1,572.48 億元（同值）")
inp("ytd_gp", "1–3Q26 營業毛利（財報累計）", "NT$B", None, 50.606235, None, "Verified", MOPS_IS + "：1–9 月營業毛利 50,606,235 千元（32.18%）", "Q 頁 1H26＝累計 − 3Q26 單季")
inp("ytd_oi", "1–3Q26 營業利益（財報累計）", "NT$B", None, 42.352194, None, "Verified", MOPS_IS + "：1–9 月營業利益 42,352,194 千元", "Q 頁 1H26＝累計 − 3Q26 單季")
inp("ytd_pbt", "1–3Q26 稅前淨利（財報累計）", "NT$B", None, 42.66617, None, "Verified", MOPS_IS + "：1–9 月稅前淨利 42,666,170 千元", "v0.3.5 的 1H26 稅前為 HiStock 稅前淨利率推導（25.92），財報相減 25.91")
inp("ytd_ni", "1–3Q26 歸屬母公司淨利（財報累計）", "NT$B", None, 29.046726, None, "Verified", MOPS_IS + "：1–9 月母公司業主淨利 29,046,726 千元", "1H26＝累計 − 3Q26＝174.83 億（同 1H26 財報）")
inp("ytd_eps", "1–3Q26 基本 EPS（財報累計）", "NT$", None, 73.86, None, "Verified", MOPS_IS + "：1–9 月基本每股盈餘 73.86 元（稀釋 72.82）", "3Q26 基本 EPS 29.32")
inp("q4g", "4Q26 營收季增（對 3Q26 財報營收）", "%", 0.15, 0.19, 0.21, "Derived", '10 月營收 221.03 億、11 月 241.31 億（公司月營收公告），12 月以同 11 月計：合計 703.65 億 ÷ 3Q26 590.89 億 − 1＝+19.1%，取 19%。低＝15%（v0.3.11 原值，高盛 2026-10-19 估 680.57 億；等於 12 月掉回 218 億）；高＝21%（12 月再月增約 5%）', '11 月營收：https://www.aiposthub.com/avc-3017-nov-2026-revenue-241b-liquid-cooling-20261208/；10 月營收：https://finance.technews.tw/2026/11/08/avc-3017-202610-financial-report/')
inp("q_gm", "4Q26 毛利率", "%", 0.33, 0.3386, 0.345, "Derived", '3Q26 單季實績 33.86%（公開資訊觀測站；毛利 200.10 億 ÷ 營收 590.89 億），4Q 沿用。低＝33.0%（v0.3.11 原值）、高＝34.5%', '1Q–3Q 逐季上升；凱基 2026-08-12 估 4Q26 33.5%；高盛 2026 全年 31.7%')
inp("q_opx", "4Q26 營業費用 ÷ 營收", "%", 0.048, 0.052, 0.056, "Derived", "1Q26 5.26%、2Q26 5.13%（公司）；3Q26 5.34%（財報：營業費用 3,154,591 ÷ 營收 59,089,348 千元）", "FY2025 6.1%")
inp("q_nop", "4Q26 業外收益", "NT$B", -0.3, 0.2, 0.6, "Derived", "1Q26 −0.04、2Q26 +0.46（推導）；3Q26 −0.10（財報）；1–3Q26 累計 +0.31（財報）", HIS)
inp("q_nir", "4Q26 歸屬母公司淨利 ÷ 稅前", "%", 0.66, 0.675, 0.69, "Derived", "1H26 174.83 ÷ 稅前 259.14＝0.675；3Q26 115.64 ÷ 167.52＝0.690（財報）；1–3Q26 0.681；v0.3.6 不改", "含稅率約 25%（3Q26 所得稅 ÷ 稅前＝24.9%）與非控制權益（富世達等）")
inp("sh_9m", "1–3Q26 加權股數（十億股）", "十億股", None, "=ytd_ni/ytd_eps", None, "Derived", "1–3Q26 淨利 290.47 億 ÷ 基本 EPS 73.86（公開資訊觀測站）", "1H26＝174.83 ÷ 44.54；3Q26＝115.64 ÷ 29.32（Q 頁）")
inp("q_sh", "4Q26 與評價用股數（十億股；2026-09-30 流通股數）", "十億股", None, "=(392.6701+1.8085-0)/1000", None, "Derived", MOPS_BS + "：普通股股本 3,926,701 千元 ÷ 面額 10＝392.67 百萬股＋預收股本約當 1.8085 百萬股（員工認股等）− 庫藏股 0＝394.48 百萬股", "v0.3.5 為 1H26 淨利 ÷ EPS＝392.52 百萬股；核對：3Q26 加權股數＝115.64 億 ÷ 29.32＝394.4 百萬股")

sec("F. 營業費用、業外、稅與非控制權益、股數（FY2027 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.5, 0.7, 0.9, "Derived", "FY2026 錨點實測（Q 頁 B26）", "FY2024 營業費用：未找到（FY2025 彈性無法計算）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.02, 0.0, 0.02, "Assumed", "無", "Sens 用 ±2 個百分點")
inp("nop_f", "業外收益（每年）", "NT$B", -1.0, 1.0, 3.0, "Assumed", "FY2025 約 1.2、1H26 約 0.4（推導）", "匯兌損益波動大")
inp("nir_f", "歸屬母公司淨利 ÷ 稅前", "%", 0.66, 0.675, 0.69, "Derived", "同 q_nir", "富世達持股比例變動會影響非控制權益：未建模")
inp("sh_g", "股數年變動", "%", 0.0, 0.0, 0.01, "Assumed", "FY2025 推導 0.390 → 1H26 0.393 十億股（公司 EPS 與淨利）", "可轉債：無（應付公司債 0，FR3 資產負債表）；員工認股權 5,406 千股已計入評價用股數 sh_v（庫藏股法），不在本列")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("G. 共識、市場資料（只作 Recon 對帳，不作校準）")
inp("b_rev26", "凱基 FY2026 營收（2026-08-12，3Q 前）", "NT$B", None, 213.809, None, "Interested-party", KGI08, "—")
inp("b_q4", "高盛 4Q26 營收（2026-10-19）", "NT$B", None, 68.057, None, "Interested-party", TN1019, "—")
inp("b_eps26gs", "高盛 FY2026 EPS（2026-10-19）", "NT$", None, 101.06, None, "Interested-party", TN1019 + "：2027 154.78、2028 195.18；目標價 4,736（30.6x 2027）", "—")
inp("b_eps26kgi", "凱基 FY2026 EPS（2026-08-12）", "NT$", None, 103.17, None, "Interested-party", KGI08, "美銀 104.95、大和 102.99、花旗 102.7（時報 2026-08-13）")
inp("b_rev27", "凱基 FY2027 營收（2026-08-12）", "NT$B", None, 311.893, None, "Interested-party", KGI08, "花旗：2027 營收年增 50%（經濟日報 2026-09-19）")
inp("b_eps27gs", "高盛 FY2027 EPS（2026-10-19）", "NT$", None, 154.78, None, "Interested-party", TN1019, "—")
inp("b_eps27kgi", "凱基 FY2027 EPS（2026-08-12）", "NT$", None, 160.03, None, "Interested-party", KGI08, "—")
inp("b_eps27bofa", "美銀 FY2027 EPS（2026-08-13 前後）", "NT$", None, 143.99, None, "Interested-party", WR2Q + "：美銀 2026 104.95、2027 143.99、2028 178.74", "—")
inp("b_eps27dw", "大和 FY2027 EPS（2026-08-13 前後）", "NT$", None, 139.53, None, "Interested-party", WR2Q + "：大和 2026 102.99、2027 139.53、2028 183.06", "—")
inp("b_eps27citi", "花旗 FY2027 EPS（2026-08-13 前後）", "NT$", None, 153.21, None, "Interested-party", "時報 2026-08-13（網址見 Sources）：花旗 2027 153.21、2028 185.53", "花旗 2026-09-19 再上修 2027 獲利 13%（經濟日報；絕對值未找到）")
inp("b_eps28gs", "高盛 FY2028 EPS（2026-10-19）", "NT$", None, 195.18, None, "Interested-party", TN1019, "—")
inp("b_gm27", "花旗 FY2027 毛利率（2026-09-19）", "%", None, 0.349, None, "Interested-party", "經濟日報 2026-09-19（花旗）", "高盛 33.4%、凱基 33.8%")
inp("b_lc27", "凱基：2027 年液冷 ÷ 營收（超過）", "%", None, 0.50, None, "Interested-party", KGI08, "大和：2027 液冷滲透率超過 50%")
inp("tf_pen26", *SIL.row9("lc_tf_26")[1:])   # Siliconomics M19
inp("tf_pen27", *SIL.row9("lc_tf_27")[1:])   # Siliconomics M19

sec("H. 價格與估值")
inp("px", "股價（2026-11-20 收盤）", "NT$", None, 2205, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（markets/invest_map/data/closes_20261109_20261120.csv）", "v0.3.7 為 2026-11-13 收盤 3,040；v0.3.6 為 2026-11-05 收盤 2,565；v0.3.3 為 2026-11-04 收盤 2,820（Yahoo Finance 日線收盤）；v0.3.2 為 2026-10-22 收盤 3,145（HiStock、鉅亨）")
inp("pe_ttm", "近 12 月 P/E（10-22）", "x", None, 41.92, None, "Interested-party", "HiStock（10-22）", "財報狗 41.98")

sec("I. 目標價情境權重（Val 第 0 節用；Andy 可改）")
for s_, w_, nm_ in (("A", 0.3, "樂觀"), ("B", 0.5, "基準"), ("C", 0.2, "保守")):
    inp(f"tp_w{s_}", f"目標價情境權重：情境 {s_}（{nm_}）", "權重", None, w_, None, "Assumed",
        "Andy 可改（2026-10-25 目標價規格預設 A／B／C＝0.3／0.5／0.2）", "三個權重合計應為 1；v0.2 起用於 DCF 與 Comparable 的情境加權（Val 第 0 節）")

# ---------------- v0.2 設定與新增輸入（附加在 In 既有輸入之後，不位移既有列） ----------------
V2 = {'name': '奇鋐',
 'unit': 'NT$B',
 'shunit': '十億股',
 'cur': 'NT$',
 'shg': 'sh_g',
 'epsfmt': '0.00',
 'pxfmt': '#,##0',
 'keys': {'rev': 'rev', 'ni': 'ni', 'sh': 'sh_', 'eps': 'eps'},
 'roe': ('=AVERAGE(0.2688,0.3099,0.4986)', 'stockanalysis 比率頁（Return on Equity）：FY2023 26.88%、FY2024 30.99%、FY2025 49.86%', '單一來源；近 12 月 66.78%（同站，2026-10-12）'),
 'cons_tp': (4130, 'stockanalysis forecast 頁（S&P Global）17 位分析師平均 4,130（中位數 4,250），頁面時間 2026-10-01', '個股頁（2026-10-05）4,200.35；第二來源：未找到'),
 'cons_feps': (160.4688, 'stockanalysis 預測頁 2026-10-01（第三季財報前）：FY2026 103.52 × 2.2%＋FY2027 161.73 × 97.8%；第一輪用 3,585 ÷ 27.04＝132.58（2026-10-05 倒推，期間不明）'),
 'peers': [('雙鴻（Auras）', '3324.TWO', '=794/77.4979', '2026-11-20'), ('健策（Jentech）', '3653.TW', '=3705/154.1945', '2026-11-20'), ('Vertiv', 'VRT', '=166.24/9.8152', '2026-11-20'), ('台達電（Delta）', '2308.TW', '=900/59.9605', '2026-11-20')],
 'peer_src': {'3324.TWO': '未來 12 個月 EPS 77.50 元＝FY2026 56.18 × 2.2%＋FY2027 77.97 × 97.8%，stockanalysis 2026-10-19（第三季財報前，財報後數字查不到）；v0.3.11 為 68.5（9 月頁面）', '3653.TW': '未來 12 個月 EPS 154.19 元＝FY2026 69.96 × 2.2%＋FY2027 156.06 × 97.8%，stockanalysis 2026-10-22（第三季財報前，財報後數字查不到）；v0.3.11 為 99.0（9 月頁面）',
              'VRT': '未來 12 個月 EPS 9.815 美元＝FY2026 7.191 × 0.26／12＋FY2027 9.874 × 11.74／12，Yahoo Finance 分析師預估 2026-11-17；v0.3.11 為 7.933（10-27 頁面）', '2308.TW': '未來 12 個月 EPS 59.96 元＝FY2026 37.67 × 2.2%＋FY2027 60.46 × 97.8%，Yahoo Finance 2026-11-17；v0.3.11 為 51.13（10-22 頁面）'},
 'peer_note': '散熱與液冷同業：雙鴻、健策、Vertiv、台達電（券商常用比較組）。英維克（002837.SZ）為 A 股，依規則不列。非 A 股公司的同業名單不放中國 A 股（A 股有結構性溢價；Andy 2026-10-25 11:53）',
 'fwd_note': '目標時點（股價日＋12 個月）起算未來 12 個月的 EPS；會計年度＝日曆年，依天數在 FY2027 與 FY2028 間加權（FY2028 占比＝In 頁 ntm_x 的小數部分）',
 'pe10': None,
 'px_note': '現價＝In 頁 px（Yahoo Finance 日線收盤；每週更新，日期見本頁第 6 列）',
 'method': 'DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），'
           'g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；ke＝rf＋β ×（ERP 5%＋台灣國家風險溢酬），β 為自算產業 β（TW 散熱／電源同業中位數，Blume 調整）依公司 D／E 重新加槓桿；'
           'EV 加淨現金與長期投資、扣非控制權益（富世達市值 × 83.13%）÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁；tools/fcff_dcf.py）。FY2027–29 驅動因子、FY2030–32 收斂法。Comparable：雙鴻、健策、Vertiv、台達電前瞻 P/E 中位數；同業倍數分散（約 10–29x）；各同業 P/E＝2026-11-20 收盤 ÷ 未來 12 個月共識 EPS（雙鴻、健策取自 '
           '2026-10 頁面，早於第三季財報），偏誤方向不明確。情境對應：A＝樂觀（顆數基準＋液冷滲透率高值）、B＝基準（顆數 B＋基準）、C＝保守（顆數 C＋滲透率低值）。',
 'readme_val': '估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.3 起為標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，FY2027–FY2032 明確期＋終值，以 WACC 折現；ke＝rf＋β ×（ERP＋國家風險溢酬）、g＝MIN(3%, rf)、RONIC＝WACC，三情境權重 0.3／0.5／0.2，以 ke 推到 12 個月後並扣期間股利；明細見 DCF 頁）＋0.5 × Comparable 目標價（雙鴻、健策、Vertiv、台達電 前瞻 P/E 中位數 × 12 個月後前瞻 '
               'EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解（EPS 因素、倍數因素）、DCF 價格帶、十年 P/E 分位檢查（只作檢查）。',
 'readme_add': ['v0.2（2026-10-25）：(1) PL 頁最下方新增延伸表，三情境延伸到 FY2032；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt；淨利率由 FY2029 收斂到 A＝FY2029、B＝FY2029 '
                '與十年平均的中點、C＝十年平均；十年平均淨利率未找到，依工作單以 FY2029 × 0.8 替代，Assumed；PL 延伸表灰底）。(2) Val 第 0 節目標價＝DCF 與 Comparable 加權（tp_w_dcf＝0.5）；v0.1.1 的「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」保留，不再是目標價。(3) Sens '
                '新增目標價參數（tp_r ±1pt、tp_g ±1pt、tp_w_dcf 0.4／0.8）。(4) Recon 新增目標價對帳。(5) 現價：10-23 收盤未找到（Yahoo 股市、HiStock、鉅亨於 2026-10-25 仍為 10-22 或更早），依工作單沿用 2026-10-22 收盤 3,145。上游台達電模型改為 v0.2，本模型讀取的 '
                'Units 液冷線數值不變。 新增內容一律放在各頁既有內容之後，FY2025–FY2029 既有數值不變。',
                '情境對應：A＝樂觀（顆數基準、FY2027 起液冷滲透率高值）、B＝基準（CY2028 顆數 ×0.65、CY2029 ×0.56，滲透率基準）、C＝保守（CY2028 ×' + f"{TS['um28_C'][0]:.2f}" + '、CY2029 ×' + f"{TS['um29_C'][0]:.2f}" + '、滲透率低值）。v0.2.1 起液冷滲透率依情境字母（Andy 2026-10-25 13:13，與雙鴻模型同值），FY2027 三情境只差滲透率，顆數差異從 CY2028 起。',
                '先驗：本版未做先驗，無 Andy 合理 P/E 對照。']}
sec("J. 目標價（DCF 與 Comparable 加權）與收斂法參數（v0.2 新增；黃底＝Assumed，Andy 可改）")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.3 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.3 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑（fade_gA／B／C）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 改為 0.5：DCF／Comparable 各半）", "Sens 頁 0.4／0.8")
inp("fade_gA", "情境 A（樂觀）：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂，FY2032 達到")
inp("fade_gB", "情境 B（基準）：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C（保守）：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("nim10_f", "十年平均淨利率的替代：最後一年（FY2029）淨利率 ×（本值）", "x", None, 0.8, None, "Assumed", "十年（2016–2025）平均淨利率：未找到（免費資料商只到近五年）；依工作單以最後一年 × 0.8 替代", "淨利率收斂目標：A＝FY2029、B＝FY2029 與替代值的中點、C＝替代值（PL 延伸表）")
inp("cons_tp", "市場共識目標價（賣方平均）", V2["cur"], None, V2["cons_tp"][0], None, "Interested-party", V2["cons_tp"][1], V2["cons_tp"][2])
inp("cons_feps", "共識前瞻 12 月 EPS（2026-10-01 共識，依天數加權）", V2["cur"], None, V2["cons_feps"][0], None, "Interested-party", V2["cons_feps"][1], "賣方共識，只作對帳與差距拆解，不作校準")
# v0.3：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0）。評價日沿用 v0.2 DCF 基準日 2026-12-31；股價 2026-10-22；資產負債為 2026-06-30
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定，取代 Damodaran 表）"
DAMO_C = "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 版（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）"
SA_BS = "stockanalysis.com 奇鋐（TPE:3017）資產負債表，2026-06-30 欄（https://stockanalysis.com/quote/tpe/3017/financials/balance-sheet/；2026-11-05 讀取；資料商轉載合併報表）"
SA_CF = "stockanalysis.com 奇鋐現金流量表（https://stockanalysis.com/quote/tpe/3017/financials/cash-flow-statement/；2026-11-05 讀取）"
SA_IS = "stockanalysis.com 奇鋐財務摘要（https://stockanalysis.com/quote/tpe/3017/financials/；2026-11-05 讀取）"
NC_BS = "80.030761-0.030206+0.713494-(25.8885+1.535+8.439991)-(0.66715+2.912017)-(1-0.1687)*0.068553896*1430"
NC_NOTE = "2026-09-30 資產負債表（NT$B；公開資訊觀測站，一年內到期長期負債取富邦季表）：現金 80.031 − 存入保證金 0.030（攤銷後成本金融資產流動 3.681 全額質押，不計）＋長期投資 0.713 − 借款（短期 25.889＋一年內到期 1.535＋長期 8.440）− 租賃（0.667＋2.912）− 非控制權益（市值：富世達 83.13% × 68.553896 百萬股 × 1,430 元（2026-11-20 收盤）；帳面 8.019）"
inp("beta_u", "產業無槓桿 β：自算 TW 散熱／電源同業中位數，Blume 調整（0.67β＋0.33）", "x", "=beta_u-beta_du", "=0.67*1.30+0.33", "=beta_u+beta_du", "Derived",
    BETA_SRC + "：TW 散熱／電源同業 6 家（3017 3324 3653 2308 2301 6223），對台灣加權指數 ^TWII 迴歸、Hamada 去槓桿、現金修正後中位數 1.30；Blume 調整 0.67 × 1.30＋0.33＝1.201",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3）")
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", ccy="NT$", amt="NT$B", shu="十億股",
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；與 NVIDIA 模型同值。只用於 Sens「美元口徑折現」（Andy 2026-11-05 23:16：基準維持當地利率＋固定匯率）"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPS_BS + "（資產總額 232,498,518、負債總額 157,210,527、母公司權益 67,268,504 千元）；一年內到期長期負債取 " + FB_BS,
                  div=(0, "Verified", "FY2025 現金股利每股 20.882 元已於 2026-09-23 發放（除息 2026-08-19；玩股網除權息表，2026-11-05 讀取；網址見 Sources 頁），早於資產負債表日 2026-09-30，已反映在 9-30 現金；stub 期無待發放股利", "2026-09-30～12-31 無其他已宣告股利或買回（v0.3.5 資產負債表日 06-30 時扣 82.0 億）")),
        rf=(0.0198, "Trading Economics「Taiwan 10Y Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）",
            "經濟日報 2026-08-21（https://money.udn.com/money/story/5613/9704659）：Bloomberg 經濟學家預期下半年接近 2%；與台達電模型同值", "無風險利率（台灣 10 年期公債殖利率，2026-11-04）"),
        beta_fixed=("=beta_u_lo*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=beta_u_hi*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：TW 散熱／電源 同業 6 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對台灣加權指數 ^TWII 迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：β＝beta_u ×（1＋(1 − tax_w) × D ÷ E），D＝債務＋租賃、E＝現價 × 股數＋非控制權益（富世達市值；第三輪修正 fixes_round3 第 12 項））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0078, "Verified", DAMO_C + "：Taiwan（Moody's Aa3）Country Risk Premium 0.78%", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋國家風險溢酬、不設股權成本下限"),
        kd=("=rf+0.01", "Assumed", "台灣 10 年期公債＋1 個百分點（公司借款利率未揭露：未找到）", "負債占資本約 2%，對 WACC 影響可忽略"),
        tax_w=("=(2.211/8.025+3.158934/12.351611+7.835687/28.786207)/3", "Derived",
               "奇鋐 114 年度合併財務報告（會計師查核）合併綜合損益表：所得稅費用 ÷ 稅前淨利 FY2024 3,158,934 ÷ 12,351,611＝25.58%、FY2025 7,835,687 ÷ 28,786,207＝27.22%；FY2023 取 Hist 頁 2.211 ÷ 8.025＝27.55%（stockanalysis）；三年平均 26.78%",
               "v0.3.11 起（Gemini G-A01R2 第 06 批 A02-avc-01）：原用法定稅率 20%（Assumed）且說明誤寫「所得稅費用未找到」；改用財報有效稅率，與雙鴻、光寶、健策同一處理；NOPAT 各年亦用本稅率"),
        debt=("=25.8885+1.535+8.439991+0+0", "Verified", MOPS_BS + "：短期借款 25,888,500＋長期借款 8,439,991＋應付公司債 0＋應付短期票券 0（千元）；一年內到期長期負債 1,535 百萬元（MOPS 摘要表未單列、含在其他流動負債；取 " + FB_BS + "，與原口徑一致）", "前期 2026-06-30：17,628＋1,380＋7,735（NT$M；stockanalysis）"),
        lease=("=0.66715+2.912017", "Verified", MOPS_BS + "：租賃負債 流動 667,150＋非流動 2,912,017（千元）", "前期 2026-06-30：429.16＋1,945（NT$M）"),
        cash=("=80.030761-0.030206", "Derived", MOPS_BS + "：現金及約當現金 80,030,761 千元 − 存入保證金 30,206 千元（" + FR3 + "資產負債表；規格 3a 保證金列類債務）。按攤銷後成本衡量之金融資產－流動 3,680,755 千元不計：" + FR3 + "附註八「質押之資產」列該科目全額質押（規格 3a：質押定存排除）", "v0.3.6～v0.3.8 計入該 3,680,755（Gemini G-A01 第 06 批 A01-avc-02）；前期 v0.3.5（2026-06-30）只計現金 77,715"),
        inv=("=0.046+0.40696+0.031788+0.228746", "Verified", MOPS_BS + "：FVTPL 非流動 46,000＋FVOCI 非流動 406,960＋攤銷後成本非流動 31,788＋採用權益法之投資 228,746（千元）", "前期 2026-06-30：741.98（NT$M）；帳面計入評價；Sens 測不計"),
        mi=("=(1-0.1687)*0.068553896*1430", "Derived", "第二輪修正（Andy 2026-11-05 23:16：上市子公司非控制權益一律用市值扣除）：富世達（6805）少數股東持股 83.13%（奇鋐持股 16.87%，富世達 2026-06-30 財報附註；nstock 富世達公司簡介 2026-11-05 讀取）× 已發行 68,553,896 股（Yahoo 股市基本資料，2026-08-20）× 股價 1,430 元（Yahoo Finance 日線收盤 2026-11-20，closes_20261109_20261120.csv；工作單 px1120；v0.3.7 為 11-13 收盤 1,975；v0.3.7 初版為 11-05 收盤 1,875，v0.3.3 為 11-04 收盤 2,080）",
           "帳面非控制權益 2026-09-30 8,019,487 千元（公開資訊觀測站 t164sb03；前期 2026-06-30 6,929 百萬元）。前期 2026-06-30：帳面 6,929（NT$M；" + SA_BS.split("（")[0] + "）≈ 83.13% × 富世達權益 8,354（富邦 e-Broker 2026.2Q）＝6,945，即非控制權益幾乎全為富世達；非上市部分（帳面約 0）不另列。px1120：富世達股價 1,430 與奇鋐現價同為 2026-11-20 收盤（Yahoo Finance 日線收盤；px1113 為 1,975、px1105 為 1,875）"),
        dps=("=8.235755/sh_v", "Derived", "最近一次已發放的年度現金股利總額 ÷ 評價用股數（規格 3a）：" + FR3 + "附註六.20：2026-06-02 股東會決議發放 FY2025 盈餘 7,059,219＋資本公積 1,176,536＝8,235,755 千元（每股 17.90＋2.98＝20.88 元）。v0.3.9 以前為 FY2025 發放率 43.3% × FY2026 錨點 EPS（Andy 2026-12-06 16:11 核可規格寫法後改）",
             SA_IS + "：每股股利 FY2023 6.96、FY2024 9.93、FY2025 21.0 元；EPS 13.71／20.62／48.24 元"),
        sh=("=q_sh+0.002058*MAX(0,1-143.2/px)+0.003348*MAX(0,1-48.4/px)", "Derived", "＝In 頁 q_sh（2026-09-30 流通股數 394.48 百萬股）＋員工認股權庫藏股法淨股數：" + FR3 + "附註六.21：期末流通在外且全數可執行 5,406 千股，履約價 111 年給與 48.40 元、112 年給與 143.20 元（兩批各自餘額未揭露；112 年批只給與 2,058 單位，故按 2,058 千股 143.20 元、其餘 3,348 千股 48.40 元計，為兩批組合中稀釋最少者，與實際差至多約 0.07 百萬股）；價格用現價 px", "3Q26 稀釋加權 397,533 千股（奇鋐 115 年第三季合併財務報告附註六.28；認股權稀釋 3,054 千股為期間均價口徑）。v0.3.8 以前寫「員工認股：未找到」、未計（Gemini G-A01 第 06 批 A01-avc-03）"),
        fc_da=(None, "=(1.891/59.194+2.387/71.761+3.189/139.639)/3", None, "Derived", SA_CF + "：折舊攤銷 FY2023 1,891、FY2024 2,387、FY2025 3,189（NT$M）÷ 營收 59,194／71,761／139,639，近三年平均 2.94%",
               "近 12 月（2026-06）3,830"),
        fc_cx=(None, "=(3.657/59.194+4.54/71.761+7.267/139.639)/3", None, "Derived", SA_CF + "：資本支出 FY2023 3,657、FY2024 4,540、FY2025 7,267（NT$M）÷ 營收，近三年平均 5.90%",
               "近 12 月（2026-06）11,171；Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=fc_da_ss*(1+5*g_tv)", "Assumed", "長期穩態（FY2032）資本支出 ÷ 營收＝折舊 ÷ 營收 ×（1＋5 × g）：設備平均年限約 10 年、以 g 成長時，資本支出 ÷ 折舊約 1＋g × 年限 ÷ 2", "滿足規格「資本支出 ≥ 折舊 ×（1＋g）」；FY2029 起由近期比例線性收斂"),
        fc_wc=(0.08, "=((6.533+17.719-18.773)/59.194+(7.767+34.068-28.884)/71.761+(12.133+50.124-48.109)/139.639)/3", 0.18, "Derived",
               SA_BS.replace("，2026-06-30 欄", "") + "：營運資金＝應收帳款＋存貨 − 應付帳款；FY2023 5,479、FY2024 12,951、FY2025 14,148（NT$M）÷ 營收＝9.3%、18.0%、10.1%，平均 12.5%",
               "2026-06-30 15,386；Sens 低／高 8%／18%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代第一輪的「中位數 × 0.8 再 Blume／中位數未調整」")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v+mi_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v ＋ 非控制權益 mi_v)", "第三輪修正（fixes_round3 第 12 項）：合併 EV 含子公司 100%，E＝母公司市值＋非控制權益（富世達市值）；與 WACC 權重同一口徑；Sens β 案例用")

r = 4
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
rows += [("px_date", "股價日（同業比較法的時點由本列推算；每週換價自動更新）", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同 px", "目標時點＝股價日＋12 個月"),
         ("ntm_x", "目標時點距 FY2026 年底（2026-12-31）的年數", "年", None, "=(px_date+365-DATE(2026,12,31))/365", None, "Derived", "＝(股價日＋365 − 2026-12-31) ÷ 365", "目標時點起算未來 12 個月的 EPS＝（1 − 小數部分）× 該年度＋小數部分 × 下一年度（整數部分＝往後推幾個年度）")]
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
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    r += 1
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣；股數為十億股）。藍字＝輸入；黑字＝公式。實績取自奇鋐法說（經媒體轉述）、凱基報告與月營收"
Q["A2"] = "FY2026 錨點＝1–3Q26 財報實績（公開資訊觀測站 2026-11-10 公告）＋4Q26 假設（營收季增、毛利率、營業費用率、業外、淨利 ÷ 稅前；4Q 營收＝3Q × (1＋季增)）。3Q26 欄＝公開資訊觀測站單季損益（t164sb04）；1H26 毛利、營業利益、稅前、淨利＝1–9 月累計 − 3Q26（營收、淨利與 1H26 財報一致）。FY2025 稅前以 HiStock 各季稅前淨利率 × 營收推導；FY2025 各季營收以年增率回推"
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（財報）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "FY2025：" + UA4Q + "；1H26：" + UA2Q
S2 = "凱基 2026-08-12（" + KGI08 + "）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
# FY2025 各季營收：4Q25 477.75（公司）；3Q25＝477.75 ÷ 1.227（季增 22.7%）；1H25＝1H26 981.59 ÷ 1.8546；1Q25＝1Q26 490.38 ÷ 2.1017
PT25 = "=(49.038/2.1017)*0.198+(98.159/1.8546-49.038/2.1017)*0.1992+(47.775/1.227)*0.211+47.775*0.2104"
qrow(4, "營收", {"B": 139.639, "C": "=ytd_rev-D4", "D": "=q3_rev", "E": "=D4*(1+q4g)"}, tag="Verified／Interested-party（4Q 季增）", s2="3Q26 單季 590.89 億（MOPS t164sb04）；1H26＝1–9 月累計 1,572.48 − 3Q26＝981.59 億（同 1H26 財報）")
qrow(5, "毛利", {"B": 36.034, "C": "=ytd_gp-D5", "D": "=q3_gp", "E": "=E4*q_gm"}, tag="Verified／Assumed（4Q）", s2="3Q26 單季 200.10 億（33.86%，MOPS）；1H26＝1–9 月累計 506.06 − 3Q26＝305.96 億（v0.3.5 推算 1Q26 145.97＋2Q26 × 32.57%＝305.96）")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="FY2025 25.8%；1H26 31.17%（公司）")
qrow(7, "營業費用", {"B": "=B5-B8", "C": "=C5-C8", "D": "=D5-D8", "E": "=E4*q_opx"}, tag="Derived（毛利 − 營業利益）／Assumed（4Q）")
qrow(8, "營業利益", {"B": "=139.639*0.1973", "C": "=ytd_oi-D8", "D": "=q3_oi", "E": "=E5-E7"}, tag="Derived（FY2025 營益率 19.73%）／Verified／Derived（4Q）", s2="3Q26 單季 168.56 億（MOPS）；1H26＝1–9 月累計 423.52 − 3Q26＝254.97 億（1Q26 120.19 億、2Q26 134.78 億）")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="FY2025 19.7%；1H26 25.97%（公司）")
qrow(10, "業外收益", {"B": "=B11-B8", "C": "=C11-C8", "D": "=D11-D8", "E": "=q_nop"}, tag="Derived／Assumed（4Q）", s2="3Q26 −1.03 億（MOPS）；1–3Q26 累計 +3.14 億")
qrow(11, "稅前利益", {"B": PT25, "C": "=ytd_pbt-D11", "D": "=q3_pbt", "E": "=E8+E10"}, tag="Derived（FY2025 稅前淨利率 × 營收）／Verified", s1=HIS + "（FY2025）；1H26、3Q26：" + MOPS_IS, s2="FY2025 各季稅前淨利率 19.80%、19.92%、21.10%、21.04%（HiStock）；1H26＝1–9 月累計 426.66 − 3Q26 167.52＝259.14 億（v0.3.5 以稅前淨利率推導 259.2）")
qrow(12, "歸屬母公司淨利", {"B": 19.186, "C": "=ytd_ni-D12", "D": "=q3_ni", "E": "=E11*q_nir"}, tag="Verified／Derived（4Q）", s2="3Q26 單季 115.64 億（MOPS）；1H26＝1–9 月累計 290.47 − 3Q26＝174.83 億（同 1H26 財報）")
qrow(13, "淨利 ÷ 稅前（含稅與非控制權益）", {c: f"={c}12/{c}11" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(14, "股數（十億股）", {"B": "=19.186/49.17", "C": "=C12/44.54", "D": "=D12/29.32", "E": "=q_sh"}, ann="=(3*sh_9m+q_sh)/4", tag="Derived", s2="淨利 ÷ EPS（1H26 44.54、3Q26 29.32）；4Q26＝2026-09-30 流通股數；FY2026＝（3 × 1–3Q 加權＋4Q）÷ 4")
qrow(15, "EPS", {c: f"={c}12/{c}14" for c in "BCDE"}, fmt="0.00", ann="=F12/F14", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(16, "  公司揭露 EPS", {"B": 49.17, "C": 44.54, "D": 29.32}, fmt="0.00", ann="", tag="Verified", s2="1Q26 20.17、2Q26 24.37；4Q25 16.92；3Q26 29.32、1–3Q26 73.86（MOPS t164sb04）")
SPL = [  # (列, 標籤, FY2025 公式, FY2026 公式)
    (17, "液冷營收（＝營收 × 液冷占比）", "=B4*lc_25", "=F4*lc_26"),
    (18, "AI 氣冷與機構（＝營收 ×（伺服器與網通 − 液冷）× AI 比例）", "=B4*(srv_25-lc_25)*aiair", "=F4*(srv_26-lc_26)*aiair"),
    (19, "一般伺服器與網通（＝營收 ×（伺服器與網通 − 液冷）×（1 − AI 比例））", "=B4*(srv_25-lc_25)*(1-aiair)", "=F4*(srv_26-lc_26)*(1-aiair)"),
    (20, "非伺服器（＝營收 ×（1 − 伺服器與網通）；3C、系統、富世達）", "=B4*(1-srv_25)", "=F4*(1-srv_26)"),
    (21, "AI 氣冷（Sens：AI 比例 低）", None, "=F4*(srv_26-lc_26)*aiair_lo"),
    (22, "一般伺服器（Sens：AI 比例 低）", None, "=F4*(srv_26-lc_26)*(1-aiair_lo)"),
    (23, "AI 氣冷（Sens：AI 比例 高）", None, "=F4*(srv_26-lc_26)*aiair_hi"),
    (24, "一般伺服器（Sens：AI 比例 高）", None, "=F4*(srv_26-lc_26)*(1-aiair_hi)"),
    (25, "液冷（Sens：2026 液冷占比 低）", None, "=F4*lc_26_lo"),
    (26, "AI 氣冷（Sens：液冷占比 低）", None, "=F4*(srv_26-lc_26_lo)*aiair"),
    (27, "一般伺服器（Sens：液冷占比 低）", None, "=F4*(srv_26-lc_26_lo)*(1-aiair)"),
    (28, "液冷（Sens：2026 液冷占比 高）", None, "=F4*lc_26_hi"),
    (29, "AI 氣冷（Sens：液冷占比 高）", None, "=F4*(srv_26-lc_26_hi)*aiair"),
    (30, "一般伺服器（Sens：液冷占比 高）", None, "=F4*(srv_26-lc_26_hi)*(1-aiair)")]
for rr, lab, fb, ff in SPL:
    qrow(rr, lab, {"B": fb} if fb else {}, ann=ff, tag="Derived／Interested-party" if rr < 21 else "Derived", s1="公司產品比重（In 頁 C 節）" if rr < 21 else "Sens 用", s2="液冷、AI 與一般伺服器的季度金額未揭露：未找到" if rr == 17 else "—")
Q.cell(32, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
Q.cell(33, 1, "FY2026 營收年增"); Q["B33"] = "=F4/B4-1"
Q.cell(34, 1, "FY2026 營業費用年增"); Q["B34"] = "=F7/B7-1"
Q.cell(35, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；In 頁 phi 的依據）"); Q["B35"] = "=B34/B33"
Q.cell(36, 1, "FY2026 營收 ÷ 凱基（08-12，3Q 前）− 1"); Q["B36"] = "=F4/b_rev26-1"
Q.cell(37, 1, "FY2026 EPS ÷ 高盛（10-19）− 1"); Q["B37"] = "=F15/b_eps26gs-1"
Q.cell(38, 1, "非伺服器營收 FY2026 年增"); Q["B38"] = "=F20/B20-1"
Q.cell(39, 1, "核對（應為 0）：1H26＋3Q26 淨利 − 1–3Q26 財報累計"); Q["B39"] = "=C12+D12-ytd_ni"; Q["B39"].number_format = "0.000"
Q.cell(40, 1, "1–3Q26 EPS（模型股數）− 公司揭露 73.86"); Q["B40"] = "=(C12+D12)/sh_9m-ytd_eps"; Q["B40"].number_format = "0.00"
Q.cell(41, 1, "10 月營收 221.03 億 × 3 ÷ 4Q26 模型營收 − 1（參考；TechNews 2026-11-08）"); Q["B41"] = "=22.103*3/E4-1"; Q["B41"].number_format = "0.0%"
for rr in range(33, 39): Q[f"B{rr}"].number_format = "0.0%" if rr != 35 else "0.00"
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("nop", 10), ("pt", 11), ("ni", 12), ("sh", 14), ("eps", 15),
               ("lc", 17), ("air", 18), ("gen", 19), ("nai", 20), ("airL", 21), ("genL", 22), ("airH", 23), ("genH", 24),
               ("lcLL", 25), ("airLL", 26), ("genLL", 27), ("lcLH", 28), ("airLH", 29), ("genLH", 30)):
    if rr <= 20: defname(f"a25_{nm}", f"Q!$B${rr}")
    defname(f"a26_{nm}", f"Q!$F${rr}")
Q.column_dimensions["A"].width = 64
for c in "BCDEF": Q.column_dimensions[c].width = 15
Q.column_dimensions["G"].width = 26; Q.column_dimensions["H"].width = 90; Q.column_dimensions["I"].width = 70
Q.freeze_panes = "B4"

# 液冷滲透率屬行業情境（技術替代），依情境字母（Andy 2026-10-25 13:13；v0.2.1）：FY2027 起 A＝高值、B＝基準、C＝低值，FY2026 三情境皆基準。
# 與雙鴻模型（auras/）同一做法；數值單一來源＝本頁 In 的 lpen_26～lpen_29（低／基準／高），雙鴻讀此三欄。
for y in (26, 27, 28, 29):
    for s_, suf in (("A", "_hi"), ("B", ""), ("C", "_lo")):
        wb.defined_names[f"lpen{s_}_{y}"] = DefinedName(f"lpen{s_}_{y}", attr_text=wb.defined_names[f"lpen_{y}" + ("" if y == 26 else suf)].attr_text)

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G"}
BU = (2026, 2027, 2028, 2029)
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
_mfy = lambda m, y: m[y] if isinstance(m, dict) else m   # Siliconomics v0.13：mf 可為年別 dict（Sens「Wattonomics 錨定」案例）；預設字串不變
DEFP = dict(scn="A", rel="rel", lcadj="lcadj", lpen=None, acr="acr", mf="1", gg="g_gen", gn="g_nai", d="d_lc", opxa="0", mani="mani",
            lc="lc", air="air", gen="gen")
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    P["lpen"] = P["lpen"] or f"lpen{s}"   # 液冷滲透率依情境字母（v0.2.1）
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的 AI IT 資本支出 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["mf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "說明"]); r += 1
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
    m = P["mani"]
    sec_("A. AI 部署與液冷市場（D 欄＝FY2026 校準年；E–G＝FY2027–FY2029）")
    row("itc", "AI IT 資本支出 × 情境顆數係數", "US$B", {c_(y): f"=itc_{y % 100}*{umx(y, s)}" + ("" if y == 2026 else f"*{_mfy(P['mf'], y)}") for y in BU})
    row("itpg", "每 GW IT 資本支出", "US$B", {"D": "=itpg_gb*(1-vr26)+itpg_vr*vr26", **{c_(y): "=itpg_vr" for y in BU[1:]}})
    row("gw", "部署 GW（IT 電力）", "GW", {c_(y): f"={c_(y)}{R['itc']}/{c_(y)}{R['itpg']}" for y in BU}, fmt="0.0")
    row("lpen", "液冷滲透率（部署 GW 中液冷占比）", "%", {c_(y): f"={P['lpen']}_{y % 100}" for y in BU}, fmt="0.0%")
    row("cpg", "每 GW 液冷內容（機架內液冷＋分歧管）", "US$M/GW",
        {"D": f"=((1-vr26)*racks_gb*(cool_gb+{m})+vr26*racks_vr*(cool_vr+{m}))/1000",
         **{c_(y): f"=racks_vr*(cool_vr+{m})*{P['lcadj']}_{y % 100}/1000" for y in BU[1:]}}, fmt="#,##0",
        note="橋接表每架機架內液冷 × 每 GW 機架數；FY2027 起 × 內容調整（Rubin 全液冷、ASIC 液冷）")
    row("lmk", "AI 液冷市場（奇鋐可做部分；美元）", "US$B", {c_(y): f"={c_(y)}{R['gw']}*{c_(y)}{R['lpen']}*{c_(y)}{R['cpg']}/1000" for y in BU})
    row("lmn", "AI 液冷市場（新台幣）", "NT$B", {c_(y): f"={c_(y)}{R['lmk']}*fx" for y in BU}, fmt="#,##0.0")
    row("sh0", "奇鋐有效份額（FY2026 校準）＝ 液冷營收 ÷ 市場", "%", {"D": f"=a26_{P['lc']}/D{R['lmn']}"}, fmt="0.0%",
        note="Derived：分子為公司液冷占比（券商說法）× 營收；分母為本模型的液冷市場（不含 CDU、機架外冷卻）")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh", "奇鋐有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("lc", "液冷營收", "NT$B", {"C": "=a25_lc", **{c_(y): f"={c_(y)}{R['lmn']}*{c_(y)}{R['sh']}" for y in BU}}, fmt="#,##0.0")
    sec_("B. AI 氣冷、一般伺服器、非伺服器與合計")
    row("apg0", "AI 氣冷與機構每 GW 營收（FY2026 校準）", "NT$B/GW", {"D": f"=a26_{P['air']}/D{R['gw']}"}, fmt="0.000")
    row("arel", "AI 氣冷每 GW 相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['acr']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("air", "AI 氣冷與機構營收", "NT$B", {"C": "=a25_air", **{c_(y): f"={c_(y)}{R['gw']}*$D${R['apg0']}*{c_(y)}{R['arel']}" for y in BU}}, fmt="#,##0.0")
    row("gen", "一般伺服器與網通營收", "NT$B", {"C": "=a25_gen", "D": f"=a26_{P['gen']}", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gg']}_{y % 100})" for y in BU[1:]}}, fmt="#,##0.0")
    row("nai", "非伺服器營收（3C、系統、富世達）", "NT$B", {"C": "=a25_nai", "D": "=a26_nai", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gn']}_{y % 100})" for y in BU[1:]}}, fmt="#,##0.0")
    row("srvt", "伺服器與網通營收（液冷＋AI 氣冷與機構＋一般伺服器與網通）", "NT$B", {c_(y): f"={c_(y)}{R['lc']}+{c_(y)}{R['air']}+{c_(y)}{R['gen']}" for y in FYS}, fmt="#,##0.0")
    row("rev", "營收", "NT$B", {c_(y): f"={c_(y)}{R['lc']}+{c_(y)}{R['air']}+{c_(y)}{R['gen']}+{c_(y)}{R['nai']}" for y in FYS}, fmt="#,##0.0")
    row("segchk", "檢查：分部合計 − 合併營收", "NT$B", {c_(y): f"=ROUND({c_(y)}{R['srvt']}+{c_(y)}{R['nai']}-{c_(y)}{R['rev']},6)" for y in FYS}, fmt="0.000")
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("lcsh", "液冷 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['lc']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("aish", "AI（液冷＋氣冷與機構）÷ 營收", "%", {c_(y): f"=({c_(y)}{R['lc']}+{c_(y)}{R['air']})/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("pgw", "每 GW 奇鋐 AI 營收（液冷＋氣冷與機構）", "US$M/GW", {c_(y): f"=({c_(y)}{R['lc']}+{c_(y)}{R['air']})/fx/{c_(y)}{R['gw']}*1000" for y in BU}, fmt="#,##0")
    sec_("C. 損益")
    row("gmn", "其他營收毛利率 ＝ 錨點毛利率 − 差距 × 液冷占比（FY2026 校準）", "%", {"D": f"=a26_gp/D{R['rev']}-{P['d']}*D{R['lcsh']}"}, fmt="0.0%",
        note="Derived：讓 FY2026 毛利率等於錨點；液冷毛利率＝其他 + 差距。FY2027 起毛利率隨液冷占比變動")
    row("gp", "毛利", "NT$B", {"C": "=a25_gp", "D": "=a26_gp", **{c_(y): f"=$D${R['gmn']}*{c_(y)}{R['rev']}+{P['d']}*{c_(y)}{R['lc']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("gm", "毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("opb", "營業費用（基準路徑）", "NT$B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,phi*{c_(y)}{R['g']}))" for y in BU[1:]}}, fmt="#,##0.0")
    row("opx", "營業費用", "NT$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("oi", "營業利益", "NT$B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS}, fmt="#,##0.0")
    row("oim", "營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("nop", "業外收益", "NT$B", {"C": "=a25_nop", "D": "=a26_nop", **{c_(y): "=nop_f" for y in BU[1:]}}, fmt="#,##0.0")
    row("nir", "歸屬母公司淨利 ÷ 稅前", "%", {"C": "=a25_ni/(a25_oi+a25_nop)", "D": "=a26_ni/(a26_oi+a26_nop)", **{c_(y): "=nir_f" for y in BU[1:]}}, fmt="0.0%")
    row("ni", "歸屬母公司淨利", "NT$B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"=({c_(y)}{R['oi']}+{c_(y)}{R['nop']})*{c_(y)}{R['nir']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("sh_", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in BU[1:]}}, fmt="0.000")
    row("eps", "EPS", "NT$", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['sh_']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 奇鋐損益（十億新台幣；EPS 新台幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1–3Q26 財報實績＋4Q26 假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2026 三情境相同；FY2027 起液冷滲透率依情境字母（A 高、B 基準、C 低；v0.2.1），顆數係數從 CY2028 開始"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A：基準顆數（係數 1.0）＋液冷滲透率高值（FY2027 起）", "B": "情境 B：CY2028 顆數 ×0.65、CY2029 ×0.56＋液冷滲透率基準", "C": f"情境 C：CY2028 顆數 ×{TS['um28_C'][0]:.2f}、CY2029 ×{TS['um29_C'][0]:.2f}＋液冷滲透率低值（FY2027 起）"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("lc", "  液冷營收", "NT$B", "#,##0.0"), ("air", "  AI 氣冷與機構營收", "NT$B", "#,##0.0"),
                                ("gen", "  一般伺服器與網通營收", "NT$B", "#,##0.0"), ("nai", "  非伺服器營收", "NT$B", "#,##0.0"), ("lcsh", "  液冷 ÷ 營收", "%", "0.0%"),
                                ("gm", "毛利率", "%", "0.0%"), ("oim", "營業利益率", "%", "0.0%"),
                                ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS:
            if key in ("g", "epsg") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型營收 − 錨點；FY2026 模型液冷 − 錨點；FY2026 毛利 − 錨點").font = BOLD; sr += 1
PL.cell(sr, 1, "  情境 A：營收差（NT$B）"); PL[f"D{sr}"] = f"=D{PB['A']['rev']}-a26_rev"; PL[f"D{sr}"].number_format = "0.0000"; CHK_ROW = sr; sr += 1
PL.cell(sr, 1, "  情境 A：液冷差（NT$B）"); PL[f"D{sr}"] = f"=D{PB['A']['lc']}-a26_lc"; PL[f"D{sr}"].number_format = "0.0000"; sr += 1
PL.cell(sr, 1, "  情境 A：毛利差（NT$B）"); PL[f"D{sr}"] = f"=D{PB['A']['gmn']}*D{PB['A']['rev']}+d_lc*D{PB['A']['lc']}-a26_gp"; PL[f"D{sr}"].number_format = "0.0000"
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 12; PL.column_dimensions["H"].width = 70
for c in "CDEFG": PL.column_dimensions[c].width = 14

# ---------------- Units：液冷內容、滲透率、份額 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — AI 液冷市場（奇鋐可做部分：冷板、分歧管、快接頭）、奇鋐份額與每 GW 營收。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）；每架液冷取自橋接表"
A_ = PB["A"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("gw", "部署 GW（情境 A）", "GW", lambda y: f"=PL!{FC[y]}{A_['gw']}", "0.0", "AI IT 資本支出 ÷ 每 GW IT 資本支出"),
        ("lpen", "液冷滲透率（部署 GW）", "%", lambda y: f"=PL!{FC[y]}{A_['lpen']}", "0.0%", "In 頁 B 節（Assumed）；情境 A 取高值（FY2027 起）"),
        ("cpg", "每 GW 液冷內容", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['cpg']}", "#,##0", "橋接表機架內液冷＋分歧管 × 每 GW 機架數 × 內容調整"),
        ("crk", "每架液冷內容（以 VR200 每 GW 架數換算）", "US$K/架", lambda y: f"=PL!{FC[y]}{A_['cpg']}*1000/racks_vr", "#,##0", "對照：橋接表 VR200 機架內液冷 US$56K＋分歧管"),
        ("lmk", "AI 液冷市場（奇鋐可做部分）", "US$B", lambda y: f"=PL!{FC[y]}{A_['lmk']}", "#,##0.0", "不含 CDU、機架外冷卻與液對氣"),
        ("sh", "奇鋐有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "FY2026 以券商液冷占比校準"),
        ("lc", "奇鋐液冷營收", "US$B", lambda y: f"=PL!{FC[y]}{A_['lc']}/fx", "#,##0.00", ""),
        ("air", "奇鋐 AI 氣冷與機構營收", "US$B", lambda y: f"=PL!{FC[y]}{A_['air']}/fx", "#,##0.00", "FY2026 以伺服器比重與 AI 比例校準"),
        ("pgw", "每 GW 奇鋐 AI 營收（液冷＋氣冷與機構）", "US$M/GW", lambda y: f"=PL!{FC[y]}{A_['pgw']}", "#,##0", ""),
        ("oth", "其他廠商液冷（雙鴻、酷碼、台達電、Boyd、CoolIT 等）＝ 市場 − 奇鋐", "US$B", lambda y: f"=PL!{FC[y]}{A_['lmk']}-PL!{FC[y]}{A_['lc']}/fx", "#,##0.0", "")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：VR200 每 GW 機架數較少（6,764 → 4,052 架），橋接表的每 GW 液冷內容下降；FY2027 起的成長來自液冷滲透率與每架內容調整（Rubin 全液冷、ASIC 液冷），兩者與份額相對值都是 Assumed，是最需要每季檢查的輸入。").font = BOLD
UN.column_dimensions["A"].width = 64; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」與十年 P/E 規則值（年底落後 P/E，基準為 FY2027 EPS）"
V["A2"] = "循環位置：奇鋐不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照台達電、NVIDIA、Arista；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
V.cell(4, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, 5, ["項目", "A", "B", "C", "說明"])
V.cell(6, 1, "現價（2026-11-20 收盤）"); V["B6"] = "=px"; V["B6"].number_format = "#,##0"
V.cell(7, 1, "現價 ÷ FY2026 EPS（錨點）"); V.cell(8, 1, "現價 ÷ FY2027 EPS（模型）"); V.cell(9, 1, "現價 ÷ FY2028 EPS（模型）"); V.cell(10, 1, "現價 ÷ FY2029 EPS（模型）")
for j, s in enumerate(SC):
    c = "BCD"[j]
    for rr, y in ((7, 2026), (8, 2027), (9, 2028), (10, 2029)):
        V[f"{c}{rr}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{rr}"].number_format = "0.0"
V.cell(11, 1, "未來 12 月 EPS（模型 A）：股價日起算，依天數在兩個會計年度間加權"); V["B11"] = f"=(1-ntm_x+INT(ntm_x))*INDEX(PL!D{SUMR[('A', 'eps')]}:J{SUMR[('A', 'eps')]},INT(ntm_x)+1)+(ntm_x-INT(ntm_x))*INDEX(PL!D{SUMR[('A', 'eps')]}:J{SUMR[('A', 'eps')]},INT(ntm_x)+2)"; V["B11"].number_format = "0.00"
V.cell(12, 1, "  現價 ÷ 未來 12 月 EPS（模型 A）"); V["B12"] = "=px/B11"; V["B12"].number_format = "0.0"
V.cell(13, 1, "近 12 月 P/E（HiStock，10-22）"); V["B13"] = "=pe_ttm"; V["B13"].number_format = "0.0"
V["E8"] = "FY2027 三情境只差液冷滲透率（A 高、B 基準、C 低；v0.2.1）；顆數係數從 CY2028 開始"
V.cell(15, 1, "2. 循環位置（本模型營收最高年；FY(t)＝CY(t)）").font = BOLD
hdr(V, 16, ["情境", "營收最高年（FY2026–FY2029）", "FY2027 判定", "規則倍數（P/E）", "見頂年是否未知", "說明"])
for i, s in enumerate(SC, 17):
    rr = f"PL!D{PB[s]['rev']}:G{PB[s]['rev']}"
    V.cell(i, 1, s)
    V.cell(i, 2, f"=INDEX({{2026,2027,2028,2029}},MATCH(MAX({rr}),{rr},0))")
    V.cell(i, 3, '=IF(B{0}=2029,"中段",'.format(i) + CP.excel_rule("2027", f"B{i}") + ")")
    V.cell(i, 4, f'=IF(C{i}="見頂",pe_peak,IF(C{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 5, f'=IF(B{i}=2029,"是：營收到觀測期末仍在增加","否")')
    V.cell(i, 6, "tools/cycle_position.py excel_rule；營收最高年取代設備市場見頂年" if s == "A" else "同上")
V.cell(21, 1, "3. 規則值隱含股價（新台幣；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數").font = BOLD
hdr(V, 22, ["情境", "FY2027 EPS", "（同左）", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2027 EPS"])
VAL = {}
for j, s in enumerate(SC):
    i = 23 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f"=B{i}").number_format = "0.00"
    V.cell(i, 4, f"=D{17 + j}").number_format = "0.0"
    V.cell(i, 5, f"=C{i}*D{i}").number_format = "#,##0"
    V.cell(i, 6, f"=E{i}/px-1").number_format = "0%"
    V.cell(i, 7, f"=px/C{i}").number_format = "0.0"
    for c in range(1, 8): V.cell(i, c).fill = KEY
    VAL[s] = i
V.cell(26, 1, "4. What must be true：FY2027 年底價 ＝ 現價 ×（1＋報酬）所需的倍數（FY2028 EPS；約 2027 年底的價格看下一年 EPS）").font = BOLD
hdr(V, 27, ["FY2027 年底價 ÷ 現價", "所需倍數（÷ FY2028 EPS，A）", "所需倍數（÷ FY2028 EPS，C）", "對照：十年中位數", "對照：十年 75 分位"])
vr = 28
for x in (1.0, 1.1, 1.21, 1.5, 2.0):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    V.cell(vr, 2, f"=px*A{vr}/PL!F{SUMR[('A', 'eps')]}").number_format = "0.0"
    V.cell(vr, 3, f"=px*A{vr}/PL!F{SUMR[('C', 'eps')]}").number_format = "0.0"
    V.cell(vr, 4, "=pe_mid").number_format = "0.0"; V.cell(vr, 5, "=pe_trough").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝一年約 21%。所需倍數低於歷史中位數時，現價相對便宜；倍數是否合理，另看前瞻 P/E 歷史（Bloomberg）。本版未做先驗，無 Andy 合理 P/E 對照。")
vr += 1
assert vr < 40, vr
# 十年年底 P/E：Goodinfo 年底收盤 ÷ 當年 EPS（2016–2025）；stockanalysis 年底 P/E（2021–2025，只作核對）
GI_PX = [25.1, 32.4, 25.25, 41.65, 66.1, 88.2, 112, 336.5, 623, 1510]
GI_EPS = [2.43, 2.51, 2.01, 2.71, 5.42, 8.21, 11.78, 14.11, 21.21, 49.17]
PE_GI = [f"={p}/{e}" for p, e in zip(GI_PX, GI_EPS)]
PE_SA = [None, None, None, None, None, 10.74, 9.51, 24.32, 29.54, 30.55]
block_end = VR.add_rule_block(V, 40, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "Goodinfo（年底收盤 ÷ 當年 EPS）", "vals": PE_GI, "tag": "Derived（資料商年底收盤與 EPS；2016–2025 共 10 年）"},
    {"label": "stockanalysis（年底 P/E）", "vals": PE_SA, "tag": "Interested-party（資料商；只有 2021–2025，只作核對、不採用）", "use": False,
     "note": "stockanalysis 2021–2025 與 Goodinfo 推導差距在 0.5x 內；2016–2020 年：未找到第二來源"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"}]}],
    "#,##0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。採用 Goodinfo 年底收盤 ÷ 當年 EPS（10 年）；stockanalysis 只有 2021–2025 且全為 AI 前後高倍數期，只作核對。2016–2022 年奇鋐為筆電、伺服器氣冷散熱廠（約 10–15x），AI 前後的倍數口徑不同，規則值可能低估 AI 期的合理倍數。")
rule_rows = [rw for rw in range(40, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# ---------------- Val 第 0 節：目標價與上檔空間（v0.1.1 新增；放在既有空白列，不位移既有列） ----------------
TP0 = V.max_row + 2; TPR = {}
assert all(V.cell(rw, c).value is None for rw in range(TP0 - 1, TP0 + 9) for c in range(1, 9)), TP0
assert V["A3"].value is None
V["A3"] = f"目標價與上檔空間：見第 0 節（本頁第 {TP0} 列；v0.1.1 新增，為了不位移既有列而放在空白列）"
V.cell(TP0, 1, "舊法：規則值情境加權（參考；v0.1.1 的「0. 目標價與上檔空間」改名，不再是目標價；權重為 In 頁 tp_wA／tp_wB／tp_wC）").font = BOLD
for k_, (key_, lab_) in enumerate((("tp", "舊法隱含價（情境加權，參考）"), ("up", "舊法隱含價相對現價（÷ 現價 − 1）"),
        ("A", "情境 A 隱含價（樂觀）"), ("B", "情境 B 隱含價（基準）"), ("C", "情境 C 隱含價（下檔）"),
        ("w", "情境權重 A／B／C"), ("m", "舊法說明")), TP0 + 1):
    V.cell(k_, 1, lab_); TPR[key_] = k_
V.cell(TPR["tp"], 2, f"=tp_wA*B{TPR['A']}+tp_wB*B{TPR['B']}+tp_wC*B{TPR['C']}").number_format = "#,##0"
V.cell(TPR["tp"], 5, "＝權重 A × 情境 A 隱含價＋權重 B × 情境 B 隱含價＋權重 C × 情境 C 隱含價（NT$）")
V.cell(TPR["up"], 2, f"=B{TPR['tp']}/px-1").number_format = "0.0%"
V.cell(TPR["up"], 5, "相對「" + V["A6"].value + "」")
for s_ in SC:
    V.cell(TPR[s_], 2, f"=E{VAL[s_]}").number_format = "#,##0"
    V.cell(TPR[s_], 5, f"＝規則值隱含股價 E{VAL[s_]}（{SCN_T[s_]}）")
for j_, s_ in enumerate(SC):
    V.cell(TPR["w"], 2 + j_, f"=tp_w{s_}").number_format = "0%"
V.cell(TPR["w"], 5, "In 頁輸入（Assumed，Andy 可改）：B 欄＝情境 A、C 欄＝情境 B、D 欄＝情境 C")
V.cell(TPR["m"], 2, "P/E 規則值：各情境 FY2027 EPS × 2016–2025 年底 P/E 依循環位置取分位（見頂＝25 分位、中段＝中位數、谷底＝75 分位；Goodinfo 年底收盤 ÷ 當年 EPS，stockanalysis 核對）。隱含價約為 FY2027 年底價、未折現，作 12 個月目標價的近似；情境 A／B／C 即本模型三個顆數情境（A 最高、C 最低）。偏誤：十年倍數含 2016–2022 年氣冷散熱期低倍數（約 10–15x），目標價可能偏低。")
for c_ in range(1, 6):
    V.cell(TPR["tp"], c_).fill = KEY; V.cell(TPR["up"], c_).fill = KEY
V.cell(TPR["tp"], 1).font = BOLD
defname("old_rule_px", f"Val!$B${TPR['tp']}"); defname("old_rule_up", f"Val!$B${TPR['up']}")
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 18

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A，含 FY2027 起液冷滲透率高值；有效份額、AI 氣冷每 GW、其他營收毛利率在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、液冷營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 液冷營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 液冷營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("份額流失（低）", "份額相對值 2027 0.85、2028 0.75、2029 0.70（雙鴻、酷碼、台達電追趕）", dict(rel="RLO")),
         ("份額上升（高）", "份額相對值 1.05", dict(rel="RHI")),
         ("每架液冷內容 低", "內容調整 1.0（只有橋接表的機架內液冷）", dict(lcadj="CALO")), ("每架液冷內容 高", "內容調整 2027 1.6、2028–29 1.8", dict(lcadj="CAHI")),
         ("液冷滲透率 低", "2026 45%、2027 60%、2028 70%、2029 75%（相對情境 A 的高值）", dict(lpen="LPLO")), ("液冷滲透率 高", "2026 65%、2027 85%、2028–29 95%（FY2027 起與情境 A 相同，只差 FY2026 份額校準）", dict(lpen="LPHI")),
         ("AI 氣冷每 GW 低", "相對值 0.60／0.45／0.40", dict(acr="ACLO")), ("AI 氣冷每 GW 高", "相對值 0.90／0.85／0.80", dict(acr="ACHI")),
         ("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出 ×0.8", dict(mf="mf_lo")), ("AI 部署 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("非 AI 成長 低", "一般伺服器與非伺服器 2027–29 0%", dict(gg="GGLO", gn="GNLO")), ("非 AI 成長 高", "一般伺服器 +15／12／10%、非伺服器 +12／10／8%", dict(gg="GGHI", gn="GNHI")),
         ("液冷毛利率差距 2pt", "液冷毛利率只高 2 個百分點", dict(d="d_lc_lo")), ("液冷毛利率差距 10pt", "高 10 個百分點", dict(d="d_lc_hi")),
         ("營業費用率 +2pt", "營業費用額外 +2% × 營收", dict(opxa="opx_adj_hi")),
         ("2026 液冷占比 28%（讀法）", "FY2026 液冷＝營收 × 28%；份額分子變小、氣冷變大", dict(lc="lcLL", air="airLL", gen="genLL")),
         ("2026 液冷占比 35%（讀法）", "FY2026 液冷＝營收 × 35%", dict(lc="lcLH", air="airLH", gen="genLH")),
         ("AI 比例 40%（讀法）", "伺服器非液冷中屬 AI 的比例 40%", dict(air="airL", gen="genL")),
         ("AI 比例 80%（讀法）", "80%", dict(air="airH", gen="genH"))]
for nm, base, suf, yrs in (("RLO", "rel", "_lo", (27, 28, 29)), ("RHI", "rel", "_hi", (27, 28, 29)), ("CALO", "lcadj", "_lo", (27, 28, 29)), ("CAHI", "lcadj", "_hi", (27, 28, 29)),
                           ("LPLO", "lpen", "_lo", (26, 27, 28, 29)), ("LPHI", "lpen", "_hi", (26, 27, 28, 29)), ("ACLO", "acr", "_lo", (27, 28, 29)), ("ACHI", "acr", "_hi", (27, 28, 29)),
                           ("GGLO", "g_gen", "_lo", (27, 28, 29)), ("GGHI", "g_gen", "_hi", (27, 28, 29)), ("GNLO", "g_nai", "_lo", (27, 28, 29)), ("GNHI", "g_nai", "_hi", (27, 28, 29))):
    for y in yrs:
        target = f"{nm}_{y}"
        wb.defined_names[target] = DefinedName(target, attr_text=wb.defined_names[f"{base}_{y}{suf}"].attr_text)
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "lc", 2027, "#,##0.0"), ("E", "gm", 2027, "0.0%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.0"), ("I", "lc", 2028, "#,##0.0"), ("J", "gm", 2028, "0.0%"), ("K", "eps", 2028, "0.00")):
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
put_case(nn, "情境 B（全部）", "CY2028 ×0.65、CY2029 ×0.56＋液冷滲透率基準", PB["B"], "PL!")
put_case(nn + 1, "情境 C（全部）", f"CY2028 ×{TS['um28_C'][0]:.2f}、CY2029 ×{TS['um29_C'][0]:.2f}＋液冷滲透率低值", PB["C"], "PL!")
assert nn + 3 < 40
SENS_N = len(cases); SENS_NOTE = nn + 3
SE.cell(nn + 3, 1, "讀法：FY2027 三情境只差液冷滲透率（A 高、B 基準、C 低）；顆數情境 B、C 的差異從 FY2028 起。每個案例的 FY2026 有效份額與 AI 氣冷每 GW 依該案例重算，所以 FY2026 恆等於錨點。「液冷滲透率」案例的 FY2026 份額會反向調整（滲透率低 → 份額高），所以只影響 FY2027 起的成長路徑。")
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 券商估計、研調滲透率與台達電液冷。只作事後對照，不為對上數字而調參數。券商數字多經媒體轉述；付費共識未找到"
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
RC.cell(rr_, 1, "A. 券商估計（校準未使用）").font = BOLD; rr_ += 1
RECON_A = rr_
rec("FY2026 營收 vs 凱基（08-12，3Q 前）", "=b_rev26", pl("rev", 2026), "凱基 2026-08-12", "凱基 3Q 估 530.5 億，實際 590.9 億", fmt="#,##0.0")
rec("4Q26 營收 vs 高盛（10-19）", "=b_q4", lambda s: "=Q!E4", "高盛（TechNews 2026-10-19）", "", fmt="#,##0.0")
rec("FY2026 EPS vs 高盛（10-19）", "=b_eps26gs", pl("eps", 2026), "高盛（TechNews 2026-10-19）", "")
rec("FY2026 EPS vs 凱基（08-12）", "=b_eps26kgi", pl("eps", 2026), "凱基 2026-08-12", "美銀、大和、花旗 102.7–105.0")
rec("FY2027 營收 vs 凱基（08-12）", "=b_rev27", pl("rev", 2027), "凱基 2026-08-12", "", fmt="#,##0.0")
rec("FY2027 EPS vs 高盛（10-19）", "=b_eps27gs", pl("eps", 2027), "高盛（TechNews 2026-10-19）", "")
rec("FY2027 EPS vs 凱基（08-12）", "=b_eps27kgi", pl("eps", 2027), "凱基 2026-08-12", "")
rec("FY2027 EPS vs 美銀", "=b_eps27bofa", pl("eps", 2027), "時報 2026-08-13", "")
rec("FY2027 EPS vs 大和", "=b_eps27dw", pl("eps", 2027), "時報 2026-08-13", "")
rec("FY2027 EPS vs 花旗（08 月）", "=b_eps27citi", pl("eps", 2027), "時報 2026-08-13", "花旗 09-19 再上修 13%（絕對值未找到）")
rec("FY2028 EPS vs 高盛（10-19）", "=b_eps28gs", pl("eps", 2028), "高盛（TechNews 2026-10-19）", "美銀 178.74、大和 183.06、花旗 185.53（08 月）")
rec("FY2027 毛利率 vs 花旗（百分點）", "=b_gm27", pl("gm", 2027), "經濟日報 2026-09-19", "高盛 33.4%、凱基 33.8%", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "B. 液冷結構（機制檢查）").font = BOLD; rr_ += 1
rec("FY2027 液冷 ÷ 營收 vs 凱基（超過 50%）", "=b_lc27", pl("lcsh", 2027), "凱基 2026-08-12", "", fmt="0.0%", pt=True)
rec("CY2026 液冷滲透率（GW）vs TrendForce（顆數）", "=tf_pen26", lambda s: f"=PL!D{PB[s]['lpen']}", "TrendForce（ETtoday 2026-08-17）", "口徑不同：GW 計高於顆數計", fmt="0.0%", pt=True)
rec("CY2027 液冷滲透率（GW）vs TrendForce（顆數）", "=tf_pen27", lambda s: f"=PL!E{PB[s]['lpen']}", "同上", "", fmt="0.0%", pt=True)
rec("FY2026 奇鋐有效份額（本模型市場口徑）", None, lambda s: f"=PL!D{PB[s]['sh0']}", "—", "份額第二來源：未找到", fmt="0.0%")
rec("CY2027（台達電液冷＋奇鋐液冷）÷ 本模型液冷市場", None, lambda s: f"=(dlc_27+PL!E{PB[s]['lc']}/fx)/PL!E{PB[s]['lmk']}", "台達電模型 Units（唯讀）", "超過 100%：台達電液冷多在機架外（CDU、液對氣），不在本市場口徑內；但也提示本模型的液冷市場口徑可能偏窄、奇鋐份額可能偏高", fmt="0.0%")
rec("CY2026（台達電液冷＋奇鋐液冷）÷ 本模型液冷市場", None, lambda s: f"=(dlc_26+PL!D{PB[s]['lc']}/fx)/PL!D{PB[s]['lmk']}", "同上", "", fmt="0.0%")
rec("FY2027 每 GW 奇鋐 AI 營收（US$M）", None, pl("pgw", 2027), "—", "", fmt="#,##0")
rec("FY2027 AI ÷ 營收", None, pl("aish", 2027), "—", "", fmt="0.0%")
RC.cell(rr_, 1, "C. 校準").font = BOLD; rr_ += 1
rec("其他營收毛利率（Derived）", None, lambda s: f"=PL!D{PB[s]['gmn']}", "FY2026 錨點", "液冷毛利率＝此值＋d_lc", fmt="0.0%")
rec("FY2027 毛利率 vs FY2026（百分點）", "=a26_gp/a26_rev", pl("gm", 2027), "錨點", "液冷占比上升使毛利率上升", fmt="0.0%", pt=True)
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E15", "—", "凱基 08-05 估 32.82（以 4Q 營收 626 億為基礎）", fmt="0.00")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); RECON_END = rr_; rr_ += 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文經媒體轉述：法說簡報原檔未逐份抓取；券商與研調皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("公司（經優分析）：4Q25 法說 2026-03-11（FY2025 損益、資本支出、產能、GPU／ASIC 組合）", UA4Q),
        ("公司（經時報）：1Q26 法說 2026-05-14（1Q26 損益、產品與應用比重）", WR1Q),
        ("公司（經優分析）：2Q26 法說 2026-08-12（1H26 損益、伺服器應用比重、3Q／4Q 展望、液冷產能）", UA2Q),
        ("公司（經時報）：2Q26 法說與外資 EPS 2026-08-13（7 月營收、美銀、大和、花旗、中信、群益）", WR2Q),
        ("公司（經 TechNews）：9 月營收 2026-10-07", TN09),
        ("[Verified] v0.3.6 主要出處：公開資訊觀測站 t164sb04 合併綜合損益表 115 年第 3 季（3Q26 單季與 1–9 月累計；2026-11-15 讀取）", "https://mops.twse.com.tw/mops/#/web/t164sb04"),
        ("[Verified] v0.3.6 主要出處：公開資訊觀測站 t164sb03 合併資產負債表 115/09/30（DCF 資產負債表日；2026-11-15 讀取）", "https://mops.twse.com.tw/mops/#/web/t164sb03"),
        ("[Verified] v0.3.6：富邦 e-Broker 資產負債表季表 2026.3Q（只取一年內到期長期負債 1,535 百萬元；MOPS 摘要表未單列）", "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_3017.djhtm"),
        ("公司（經 TechNews）：10 月營收 2026-11-08（4Q26 參考列）", TN10),
        ("資料商：HiStock 各季利潤比率（稅前淨利率）、股價、股數", HIS),
        ("券商：凱基 2026-08-12（2Q26 實績、估計、產品比重）", KGI08),
        ("券商：凱基 2026-08-05（2025 產品比重、伺服器比重展望）", KGI05),
        ("券商：高盛（經 TechNews 2026-10-19；EPS 2026–28、4Q26 月營收）", TN1019),
        ("券商：澳系（經 TechNews 2026-04-29；液冷占 2026 營收 30–35%）", TN0429),
        ("券商：花旗（經濟日報 2026-09-19；2027 毛利率 34.9%）", "https://money.udn.com/money/amp/story/5607/9764013"),
        ("研調：TrendForce AI 晶片液冷滲透率（經 ETtoday 2026-08-17）", ETTF),
        ("研調：Morgan Stanley NVL72／NVL144 冷卻 BOM（經 Tom's Hardware 2025-11-05；橋接表引用）", "https://finance.yahoo.com/news/cooling-system-single-nvidia-blackwell-154500100.html"),
        ("資料商：Goodinfo 歷年年底收盤與 EPS", "https://goodinfo.tw/tw/StockBzPerformance.asp?STOCK_ID=3017"),
        ("資料商：stockanalysis 年底 P/E（2021–2025）", "https://stockanalysis.com/quote/tpe/3017/financials/ratios/"),
        ("資料商：鉅亨（10-22 收盤）、財報狗（近 12 月 P/E）", "https://www.cnyes.com/twstock/3017"),
        ("市場層：markets/network、markets/chip_bridge、tsmc 成品；台達電模型 Units（Recon 用）（本 repo，唯讀）", ""),
        ("待補（人工）：3Q26 法說簡報原檔（財報已滾入 v0.3.6）；法說簡報原檔；液冷與 AI 的季度金額；奇鋐液冷份額；分歧管單價；2016–2020 年 P/E 第二來源；前瞻 P/E 十年歷史（Bloomberg）；券商共識（付費）", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 90; SO.column_dimensions["B"].width = 140

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("奇鋐（3017）收支與估值模型 v0.1.1（AI 半導體 Project：電源與散熱次產業；樣板＝台達電）　2026-10-25", True),
 ("版本：v0.1.1（2026-10-25：Val 新增第 0 節「目標價與上檔空間」、In 新增情境權重 tp_wA／tp_wB／tp_wC；其餘數值與 v0.1 相同）。v0.1（初版）：每架液冷內容取自橋接表（Morgan Stanley BOM）；液冷滲透率、每架內容調整、奇鋐份額為本模型 Assumed，在 Units 頁建立。台達電液冷線只在 Recon 對帳。", False),
 ("模型命題：奇鋐的 AI 營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）×（液冷滲透率 × 每 GW 液冷內容 × 奇鋐份額＋每 GW AI 氣冷與機構）。VR200 每 GW 機架數較少，橋接表的每 GW 液冷內容下降；成長要靠液冷滲透率、Rubin 全液冷與 ASIC 液冷提高每架內容，同時守住冷板份額。", False),
 ("核心問題：液冷滲透率與每架液冷內容的上升，能不能抵銷 VR200 每 GW 機架數下降與份額流失，讓 FY2027–28 EPS 維持券商預期的高成長；現價隱含的路徑合不合理。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029（三年）。金額：十億新台幣；市場以美元計、以匯率換算。口徑：歸屬母公司淨利。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("液冷營收：markets/network 的 AI IT 資本支出 × 情境顆數係數 ÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 液冷滲透率（Assumed）× 每 GW 液冷內容（橋接表每架機架內液冷＋分歧管 × 每 GW 機架數 × 內容調整）× 匯率 × 奇鋐有效份額（FY2026 以券商液冷占比校準）× 份額相對值（Assumed）。", False),
 ("AI 氣冷與機構：FY2026 以伺服器與網通比重（公司）× AI 比例（Assumed）校準每 GW 營收 × 相對值（氣冷轉液冷，Assumed）。一般伺服器與網通、非伺服器（3C、系統、富世達）：FY2026 拆分 × 成長率（Assumed）。毛利率：液冷比其他營收高 d_lc（Assumed），其他毛利率為 FY2026 殘差（Derived）。營業費用：彈性 phi（Derived）。", False),
 ("校準：FY2026 ＝ 1–3Q26 財報實績（v0.3.6 起；公開資訊觀測站）＋4Q26 假設（季增、毛利率、營業費用率）。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：現價 ÷ FY2027、FY2028 EPS；十年 P/E 規則值（Goodinfo 年底收盤 ÷ EPS；stockanalysis 核對）× FY2027 EPS；循環位置以本模型營收最高年判定（奇鋐不套設備股見頂年）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司原文經媒體轉述；券商多經媒體轉述。", False),
 ("", False),
 ("已知限制：(1) 2026 液冷占比只有券商說法（30–35%），公司未揭露；(2) 液冷滲透率、每架內容調整、份額相對值為 Assumed，是 FY2028 EPS 最敏感的輸入；(3) 部署 GW 以 VR200 每 GW IT 資本支出換算，ASIC 機架的每 GW 資本支出較低，GW 可能低估；(4) 十年 P/E 的 2016–2022 年為 AI 前的低倍數（約 10–15x），規則值可能低估 AI 期的合理倍數；(5) 稅前利益與 FY2025 各季營收為推導；(6) 3Q26 財報（預計 11 月中）後更新錨點；R4 產業部署路徑未建。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

V2["pe10"] = (list(zip(range(2016, 2026), PE_GI)), "Goodinfo 年底收盤 ÷ 當年 EPS；同規則值")
V2["old_row"] = TP0
# ================= v0.2（2026-10-25）：PL 延伸到 FY2032、Val 第 0 節目標價（DCF 與 Comparable 加權）、Sens 目標價參數 =================
# 全部放在各頁既有內容之後，不位移既有儲存格（FY2025–FY2029 數值與 v0.1.1 相同）
FADEFILL = PatternFill("solid", fgColor="E7E6E6")
XY = (2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032); XC = {y: "CDEFGHIJ"[i] for i, y in enumerate(XY)}; FADE = (2030, 2031, 2032)
K2 = V2["keys"]
for rw in range(4, IN.max_row + 1):
    if IN.cell(rw, 1).value in ("tp_wA", "tp_wB", "tp_wC", "tp_r", "tp_g", "tp_roe", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "nim10_f"):
        IN.cell(rw, 5).fill = KEY
FD.yellow(IN)   # v0.3：標準版 DCF 的判斷參數黃底（Andy 可改）
# --- PL 延伸表（三情境到 FY2032） ---
xr = PL.max_row + 3; XT = xr
PL.cell(xr, 1, "延伸：三情境到 FY2032（v0.2 新增）。FY2025–FY2029 引用上方推導區塊；FY2030 起為收斂法（灰底），非驅動因子推導：營收年增由 FY2029 線性收斂到 fade_g、淨利率由 FY2029 線性收斂到收斂目標，FY2032 達到").font = BOLD
xr += 1; XR = {}; XH = None
for s in SC:
    E = PB[s]; R = {}
    PL.cell(xr, 1, f"延伸｜{SCN_T[s]}").font = BOLD; xr += 1
    hdr(PL, xr, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
    XH = XH or xr; xr += 1
    for key, lab, unit in (("rev", "營收（延伸）", V2["unit"]), ("g", "  營收年增", "%"), ("ni", "淨利（延伸）", V2["unit"]), ("nim", "  淨利率", "%"),
                           ("sh", "股數（延伸）", V2["shunit"]), ("eps", "EPS（延伸）", V2["cur"]), ("epsg", "  EPS 年增", "%"),
                           ("tg", "收斂目標：FY2032 營收年增", "%"), ("tm", "收斂目標：FY2032 淨利率", "%")):
        PL.cell(xr, 1, lab); PL.cell(xr, 2, unit); R[key] = xr; xr += 1
    G = lambda k: f"$G${R[k]}"
    for y in XY:
        c = XC[y]; pc = XC.get(y - 1)
        if y <= 2029:
            PL[f"{c}{R['rev']}"] = f"={c}{E[K2['rev']]}"
            if y > 2025: PL[f"{c}{R['g']}"] = f"={c}{R['rev']}/{pc}{R['rev']}-1"
            PL[f"{c}{R['ni']}"] = f"={c}{E[K2['ni']]}"
            if y > 2025 or K2.get("sh25", True): PL[f"{c}{R['sh']}"] = f"={c}{E[K2['sh']]}"
            PL[f"{c}{R['eps']}"] = f"={c}{E[K2['eps']]}"
        else:
            k = y - 2029
            PL[f"{c}{R['g']}"] = f"={G('g')}+($C${R['tg']}-{G('g')})*{k}/3"
            PL[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
            PL[f"{c}{R['nim']}"] = f"={G('nim')}+($C${R['tm']}-{G('nim')})*{k}/3"
            PL[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
            PL[f"{c}{R['sh']}"] = f"={pc}{R['sh']}*(1+{V2['shg']})"
            PL[f"{c}{R['eps']}"] = f"={c}{R['ni']}/{c}{R['sh']}"
        if y <= 2029: PL[f"{c}{R['nim']}"] = f"={c}{R['ni']}/{c}{R['rev']}"
        if y > 2025: PL[f"{c}{R['epsg']}"] = f"={c}{R['eps']}/{pc}{R['eps']}-1"
        for key, fm in (("rev", "#,##0.0"), ("g", "0.0%"), ("ni", "#,##0.0"), ("nim", "0.0%"), ("sh", "0.0000"), ("eps", V2["epsfmt"]), ("epsg", "0.0%")):
            PL[f"{c}{R[key]}"].number_format = fm
            if y in FADE: PL[f"{c}{R[key]}"].fill = FADEFILL
    PL[f"C{R['tg']}"] = f"=fade_g{s}"; PL[f"C{R['tg']}"].number_format = "0.0%"
    PL[f"C{R['tm']}"] = {"A": f"=G{R['nim']}", "B": f"=G{R['nim']}*(1+nim10_f)/2", "C": f"=G{R['nim']}*nim10_f"}[s]; PL[f"C{R['tm']}"].number_format = "0.0%"
    PL.cell(R["rev"], 11, "FY2030 起為收斂法，非驅動因子推導（上游市場層只到 2029）")
    PL.cell(R["tg"], 11, {"A": "In 頁 fade_gA＝tp_g＋2pt", "B": "In 頁 fade_gB＝tp_g", "C": "In 頁 fade_gC＝tp_g−2pt"}[s])
    PL.cell(R["tm"], 11, {"A": "＝本情境 FY2029 淨利率", "B": "＝FY2029 淨利率與十年平均替代值（FY2029 × nim10_f）的中點", "C": "＝十年平均替代值（FY2029 × nim10_f；十年平均未找到）"}[s])
    PL.cell(R["sh"], 11, f"FY2030 起股數年變動＝{V2['shg']}")
    XR[s] = R; xr += 1
PL.column_dimensions["I"].width = 14; PL.column_dimensions["J"].width = 14; PL.column_dimensions["K"].width = 60
# --- Val 第 0 節：目標價 ---
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
t0 = V.max_row + 3; T0 = t0
V.cell(t0, 1, "0. 目標價（DCF 與 Comparable 加權；v0.2 新增，放在本頁既有內容之後以免位移既有儲存格；三情境欄 B／C／D＝A 樂觀／B 基準／C 保守）").font = BOLD
# v0.3：0.1 節改為標準版 DCF（FCFF＋WACC）摘要（tools/fcff_dcf.py），明細在 DCF 頁；0.1 節原占 20 列，摘要 18 列，0.2 節起位置不變
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.3）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY2027 起整年）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md v1.0")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（PL 延伸表只有淨利）由淨利還原：EBIT＝淨利 ÷ nir_f − nop_f（nir_f＝歸屬母公司淨利 ÷ 稅前，與延伸表同口徑）。"
              "NOPAT＝EBIT ×（1 − tax_w），為合併口徑（含非控制權益），評價時扣非控制權益（v0.3.2 起用富世達市值 × 少數股東持股 83.13%；上市子公司一律用市值）；業外收益不進 NOPAT，現金與長期投資另在評價時加入。"
              "折舊攤銷、資本支出、營運資金：近三年實績占營收比例（In 頁 fc_da、fc_cx、fc_wc），FY2029 起資本支出比例線性收斂到 FY2032 穩態 fc_cx_ss。v0.3.3：淨現金由資產負債表日滾到評價日（v0.3.3–v0.3.5：2026-06-30＋3Q26＋4Q26 季度 FCFF − 已宣告股利；v0.3.6 起 2026-09-30＋4Q26 季度 FCFF（Q 頁 E 欄），股利已於 9-23 發放不再扣；Val 0.1 節）。")
FY_X = list(range(2027, 2033))
# 第三輪修正（fixes_round3 第 2、25 項）：stub 期（2026-07-01～12-31）FCFF 改用模型季度數 3Q26＋4Q26（Q 頁 D、E 欄），不用 FY2027 全年：
# v0.3.6 起 4Q 營業利益 ×（1 − tax_w）＋4Q 營收 ×（fc_da − fc_cx − fc_cx_d）− fc_wc × FY2026 營收增量 × stub_frac（三情境相同；Sens 視為常數）
STUB_Q = "(Q!$E$8*(1-tax_w)+Q!$E$4*(fc_da-fc_cx-fc_cx_d)-fc_wc*(Q!$F$4-Q!$B$4)*stub_frac)"   # v0.3.6：資產負債表日 9-30，stub 只剩 4Q26
_ebit = lambda s_, y: f"PL!{XC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{XC[y]}{XR[s_]['ni']}/nir_f-nop_f"
DPATHS = [dict(name=s_, label=SCN_T[s_], rev={y: f"PL!{XC[y]}{XR[s_]['rev']}" for y in FY_X}, rev0=f"PL!{XC[2026]}{XR[s_]['rev']}",
               ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nir_f − nop_f", stub_fcff=STUB_Q) for s_ in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, conv_from=2029, title="三情境 FCFF 明細（NT$B；會計年度＝日曆年，FY2027 起整年）", fmt="#,##0.0", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs=NC_BS, nc_note=NC_NOTE) + 1
DCFW.column_dimensions["A"].width = 60; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
SDCF = FD.write_summary(wb, V, t0 + 1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt=V2["pxfmt"],
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.3；明細見 DCF 頁；B／C／D＝A 樂觀／B 基準／C 保守）", beta_note="自算產業 β 重新加槓桿", px="(px+mi_v/sh_v)")
V.cell(SDCF["w_e"], 1, "權益占資本 E ÷（E＋D）（市值；E＝母公司市值＋非控制權益（富世達市值）；D＝債務＋租賃）")   # 第三輪修正（fixes_round3 第 12 項）
for _k in ("pvx", "pvtv", "ev", "nc"):
    for _c in "BCD": V[f"{_c}{SDCF[_k]}"].number_format = "#,##0.0"
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], h1=SDCF["h"])
r_ = t0 + 22
V.cell(r_, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD; r_ += 1
hdr(V, r_, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"]); T["ph"] = r_; r_ += 1
P1 = r_
for nm, tk, pe, dt in V2["peers"]:
    V.cell(r_, 1, nm); V.cell(r_, 2, tk); cc = V.cell(r_, 3, pe); cc.font = BLUE; cc.number_format = "0.0"
    V.cell(r_, 4, dt); V.cell(r_, 5, f"第三輪修正；px1120：P/E＝Yahoo Finance 日線收盤 2026-11-20（v0.3.7 為 11-13 收盤，v0.3.6 為 11-05 收盤）÷ 資料商前瞻 EPS（{V2['peer_src'][tk]}）"); V.cell(r_, 6, "Interested-party（賣方共識）"); r_ += 1
P2 = r_ - 1; T["p1"], T["p2"] = P1, P2
tset(r_, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{P1}:C{P2})", None, None], "0.0", V2["peer_note"]); r_ += 1
tset(r_, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=(" + "+".join(f"tp_w{s}*((1-ntm_x+INT(ntm_x))*INDEX(PL!{XC[2027]}{XR[s]['ni']}:{XC[2032]}{XR[s]['ni']},INT(ntm_x)+1)+(ntm_x-INT(ntm_x))*INDEX(PL!{XC[2027]}{XR[s]['ni']}:{XC[2032]}{XR[s]['ni']},INT(ntm_x)+2))" for s in SC) + ")/sh_v", None, None], V2["epsfmt"], V2["fwd_note"] + "。v0.4 起分母用評價股數 sh_v（含員工認股權稀釋，與 DCF 同一股數；v0.3.11 用基本加權股數，EPS 高估約 1.6%）"); r_ += 1
tset(r_, "comptp", "Comparable 目標價", [f"=B{T['pmed']}*B{T['feps']}", None, None], V2["pxfmt"], "同業中位數 × 上列 EPS"); r_ += 2
V.cell(r_, 1, "0.3 結論").font = BOLD; r_ += 1
hdr(V, r_, ["項目", "數值", "", "", "說明"]); T["h3"] = r_; r_ += 1
tset(r_, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B{T['comptp']}", None, None], V2["pxfmt"], "tp_w_dcf × DCF 目標價＋（1 − tp_w_dcf）× Comparable 目標價；tp_w_dcf 見 In 頁"); r_ += 1
tset(r_, "comp2", "Comparable 目標價（市場主流同業法）", [f"=B{T['comptp']}", None, None], V2["pxfmt"], "引用 0.2"); r_ += 1
tset(r_, "cons", "市場共識目標價", ["=cons_tp", None, None], V2["pxfmt"], V2["cons_tp"][1]); r_ += 1
tset(r_, "upw", "上檔空間：加權目標價", [f"=B{T['tpw']}/px-1", None, None], "0.0%", V2["px_note"]); r_ += 1
tset(r_, "upc", "上檔空間：Comparable 目標價", [f"=B{T['comp2']}/px-1", None, None], "0.0%"); r_ += 1
tset(r_, "geps", "與市場共識目標價的差距：EPS 因素", [f"=B{T['feps']}/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS 見 In 頁 cons_feps 與 Recon"); r_ += 1
tset(r_, "gmul", "與市場共識目標價的差距：倍數因素", [f"=(cons_tp/cons_feps)/B{T['pmed']}-1", None, None], "0.0%"); r_ += 1
V[f"E{T['gmul']}"] = f'="共識目標價 ÷ 共識前瞻 EPS 隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B{T["pmed"]},"0.0")&"x"'
tset(r_, "band", "價格帶（DCF 保守～樂觀）", [f'=TEXT(D{T["dcf12"]},"#,##0")&"～"&TEXT(B{T["dcf12"]},"#,##0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）"); r_ += 1
PEROW = r_ + 3
PE10 = f"$B${PEROW + 1}:$K${PEROW + 1}"
tset(r_, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）",
     [(lambda e: f"=IF(px/{e}<=MIN({PE10}),0,IF(px/{e}>=MAX({PE10}),1,PERCENTRANK({PE10},px/{e})))")(f"PL!{XC[2028]}{XR[s]['eps']}") for s in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E 分布（下方列）的分位；低於最小值記 0%、高於最大值記 100%；只作檢查，不進目標價"); r_ += 1
V.cell(r_, 1, "目標價方法"); V[f"B{r_}"] = V2["method"]; T["m"] = r_; r_ += 1
V.cell(PEROW, 1, "十年年底 P/E（歷史分位檢查用；" + V2["pe10"][1] + "）").font = BOLD
for j, (yy, vv) in enumerate(V2["pe10"][0]):
    V.cell(PEROW, 2 + j, str(yy))
    cc = V.cell(PEROW + 1, 2 + j, vv); cc.font = BLUE; cc.number_format = "0.0"
V.cell(PEROW + 1, 1, "年底 P/E"); T["pe10h"] = PEROW; T["pe10"] = PEROW + 1
for k_ in ("dcftp", "comptp", "tpw"):
    V[f"B{T[k_]}"].fill = KEY
V.cell(T["tpw"], 1).font = BOLD
defname("tp_final", f"Val!$B${T['tpw']}"); defname("tp_dcf", f"Val!$B${T['dcftp']}"); defname("tp_comp", f"Val!$B${T['comptp']}")
V["A3"] = f"目標價：見第 0 節（本頁第 {T0} 列；v0.2 新增，DCF 與 Comparable 加權）。第 {V2['old_row']} 列「舊法：規則值情境加權（參考）」不再是目標價，只作參考"
for c in "IJK": V.column_dimensions[c].width = 10
# --- Sens：目標價參數 ---
TPS0 = SE.max_row + 3
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt=V2["pxfmt"],
                    title="目標價參數敏感度（v0.3 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=True)
TPS_LAST = _tvs[1]
USD_ROW = next(r for r in range(_tvs[0], _tvs[1] + 1) if SE.cell(r, 1).value == "美元口徑折現")   # 第二輪修正：Sens「美元口徑折現」列
# --- Recon：目標價對帳 ---
rq = RC.max_row + 2
RC.cell(rq, 1, "E. 目標價對帳（v0.2；模型欄為情境加權值，非情境 A）").font = BOLD; rq += 1
RECV2 = rq
for lab, ref, mdl, src in (("12 個月後的前瞻 EPS（情境加權）vs 共識前瞻 EPS", "=cons_feps", f"=Val!B{T['feps']}", V2["cons_feps"][1]),
                           ("目標價（DCF 與 Comparable 加權）vs 市場共識目標價", "=cons_tp", f"=Val!B{T['tpw']}", V2["cons_tp"][1]),
                           ("Comparable 目標價 vs 市場共識目標價", "=cons_tp", f"=Val!B{T['comptp']}", "同上")):
    RC.cell(rq, 1, lab); RC.cell(rq, 2, ref).number_format = V2["epsfmt"]; RC.cell(rq, 3, mdl).number_format = V2["epsfmt"]
    RC.cell(rq, 4, f"=C{rq}/B{rq}-1").number_format = "0.0%"; RC.cell(rq, 9, src); RC.cell(rq, 10, "共識只作對帳，不作校準"); rq += 1
# --- README ---
for rw in range(1, RD.max_row + 1):
    v_ = RD.cell(rw, 1).value
    if isinstance(v_, str) and rw == 1: RD.cell(rw, 1, v_.replace("v0.1.1", "v0.2.1"))
    elif isinstance(v_, str) and v_.startswith("估值："): RD.cell(rw, 1, V2["readme_val"] + "（v0.1.1 原估值說明，保留作參考：" + v_[3:] + "）")
    elif isinstance(v_, str) and v_.startswith("版本："): RD.cell(rw, 1, "版本：v0.2.1（2026-10-25：液冷滲透率改依情境字母（奇鋐），數值變動：FY2027 起 A＝高值、B＝基準、C＝低值（與雙鴻模型同值，Andy 2026-10-25 13:13）；補上檔空間級距、投資建議、重點觀察）。v0.2（2026-10-25：目標價改為 DCF 與 Comparable 加權、三情境延伸到 FY2032；FY2025–FY2029 數值不變）。前版：" + v_[3:])
rn = RD.max_row + 1
for t_ in V2["readme_add"]:
    RD.cell(rn, 1, t_); rn += 1
if os.environ.get("V2_ROWMAP"):
    import json as _json
    _json.dump({"XT": XT, "XH": XH, "XR": XR, "T": T, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "RECV2": RECV2},
               open(os.environ["V2_ROWMAP"], "w"), ensure_ascii=False, indent=1)

# ================= v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（工作單；Andy 2026-10-25 14:00、14:17） =================
# 全部放在 Val、README 現有最後一列之後，不位移既有儲存格
OBS = [
       "目標價 NT$3,966（DCF 3,002、Comparable 4,929 各半），比現價 3,145（2026-10-22）高 26.1%，級距 25%–50%；Comparable 單獨為 56.7%。主因是 EPS：本模型 12 個月後前瞻 EPS 179.1 比共識前瞻 EPS 132.6 高 35.1%（兩者期間差約一年；FY2027 B 163.2 比高盛 154.8 高 5.4%），同業（雙鴻、健策、Vertiv、台達電）前瞻 P/E 中位數 27.5 倍略高於現價隱含 23.7 倍；DCF 只有前瞻 EPS 的 16.8 倍、比現價低 4.5%，上檔空間全由 Comparable 拉動。",
       "v0.2.1 起液冷滲透率依情境字母（A 高、B 基準、C 低）：FY2027 EPS A／B／C＝174.7／163.2／145.8（原三情境同為 163.2），FY2028＝224.8／177.5／130.4（原 209.7／177.5／143.4）；加權目標價由 3,956 升到 3,966，上檔空間由 25.8% 升到 26.1%，離買進與中立的界線 +25% 很近。",
       "每架液冷內容調整是最敏感的變數：調整 1.0（只有橋接表的機架內液冷）時 FY2028 EPS −18.2%，2027 1.6、2028 1.8 時 +18.3%。10 月營收（約 11-10）與 3Q26 財報與法說（預計 11 月中）可檢驗 2026 年液冷占比（本模型 32%，券商 30–35%）。"
      ]   # 重點觀察（與 README.md 相同文字；數字取自重算後的 xlsx）
_U = f"B{T['upw']}"
GR = V.max_row + 3
V.cell(GR - 1, 1, "0.4 上檔空間級距與投資建議（v0.2.1 新增；放在本頁最後以免位移既有儲存格；依「上檔空間：加權目標價」第 " + str(T["upw"]) + " 列）").font = BOLD
tset(GR, "grade", "上檔空間級距", [f'=IF({_U}>0.5,"大於 50%",IF({_U}>0.25,"25%–50%",IF({_U}>=0,"0%–25%",IF({_U}>=-0.25,"0%～−25%",IF({_U}>=-0.5,"−25%～−50%","小於 −50%")))))', None, None], "General",
     "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）；負值區間同樣重要")
tset(GR + 1, "rec", "投資建議", [f'=IF({_U}>0.5,"強力買進",IF({_U}>0.25,"買進",IF({_U}>=-0.25,"中立",IF({_U}>=-0.5,"放空","強力放空"))))', None, None], "General",
     "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（剛好 +25% 為中立、+50% 為買進、−25% 為中立、−50% 為放空）")
rn = RD.max_row + 1
RD.cell(rn, 1, f'="投資建議："&Val!B{GR + 1}&"（依上檔空間固定規則）"').font = BOLD
OBS_ROW = rn + 1
for i_, t_ in enumerate(OBS, 1):
    RD.cell(rn + i_, 1, f"重點觀察 {i_}：" + t_)

RD.cell(RD.max_row + 1, 1, "v0.2.2（2026-10-28）：分部原則重建（數值不變）。PL 推導區塊新增「伺服器與網通營收」母列（液冷、AI 氣冷與機構、一般伺服器與網通為子列；公司揭露 2025 年伺服器與網通約 52%，凱基轉述）與核對列「分部合計 − 合併營收」；非伺服器（3C、系統、富世達）為另一母列。EPS、目標價不變。")

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "avc")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.3", "2026-10-30", split=True, split_skip=['Q'])  # v0.2.3：In 頁版面；v0.2.4（2026-10-31）：第 3 點情境專屬列拆分（數值不變）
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
WTA_SENS = _wta_sens({2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}, '情境 B；AI IT 資本支出（→ 液冷市場） CY2027 起 × wta_27／28／29', '做法：引擎的 AI 部署係數 mf（原只乘在 AI IT 資本支出列、FY2027 起）改為年別 dict（wta_27／28／29）；FY2026 不乘。FY2030 以後無延伸表（Sens 引擎只到 FY2029）。目標價：Sens 目標價表只有 DCF 參數案例，本案例不重算目標價。')
# ---------------- v0.2.5（2026-11-05）：展示層（個股 HTML 版面規格 v1.0；docs/plan/個股HTML版面規格.md） ----------------
# 只寫 README 頁（既有列之後）；其他工作表不動。數字一律以公式取自各頁。
def _row(ws, label, start=1, exact=False):
    for r_ in range(start, ws.max_row + 1):
        v_ = ws.cell(r_, 1).value
        if isinstance(v_, str) and ((v_.strip() == label.strip()) if exact else v_.strip().startswith(label.strip())): return r_
    raise KeyError((ws.title, label))
_V = lambda lab, c="B": f"Val!{c}{_row(V, lab)}"
_I = lambda k: f"In!E{_row(IN, k, exact=True)}"
_pa, _pb, _pc = (_row(PL, f"情境 {s}", exact=True) for s in ("A", "B", "C"))
_PS = {"A": _pa, "B": _pb, "C": _pc}
_P = lambda lab, c, s="A": f"PL!{c}{_row(PL, lab, _PS[s], exact=True)}"
_BLK = {s: _row(PL, f"情境 {s}：") for s in ("A", "B", "C")}   # 各情境推導區塊
_PD = lambda lab, c, s, ex=False: f"PL!{c}{_row(PL, lab, _BLK[s], exact=ex)}"
_U = lambda lab, c: f"Units!{c}{_row(UN, lab)}"
_S = lambda lab, c: (f"Sens!A{_row(SE, lab, 4)}", f"Sens!{c}{_row(SE, lab, 4)}")
_RC = lambda lab, c="B": f"Recon!{c}{_row(RC, lab)}"
TP, DCF, CMP, CMK, PX, UP, UPC, REC = (_V(x) for x in ("目標價（DCF 與 Comparable 加權）", "DCF 目標價（情境加權）", "Comparable 目標價（相對倍數調整後）",
                                               "Comparable 目標價（市場主流同業法）", "現價（", "上檔空間：加權目標價", "上檔空間：Comparable 目標價", "投資建議"))
CONS, EPSF, PEER, FEPS, RMK = _V("市場共識目標價"), _V("與市場共識目標價的差距：EPS 因素"), _V("同業前瞻 P/E 中位數"), _V("12 個月後的前瞻 EPS"), _V("相對倍數調整係數")
_dv = _row(V, "DCF 情境價值推到 12 個月後")
DV = lambda c: f"Val!{c}{_dv}"
T_ = lambda x, f="#,##0": f'TEXT({x},"{f}")'
P_ = lambda x, f="0.0%": f'TEXT({x},"{f}")'
SG = lambda x: f'TEXT({x},"+0.0%;-0.0%")'
_dir = lambda x: f'IF({x}<0,"低 ","高 ")&TEXT(ABS({x}),"0.0%")'
_hl = lambda a, b: f'IF({a}>{b},"高於","低於")'
_gs27, _gs28 = _I("b_eps27gs"), _I("b_eps28gs")
_s_ct, _s_mf, _s_sh = _S("每架液冷內容 低", "L"), _S("AI 部署 ×0.8", "L"), _S("份額流失（低）", "L")
rn = RD.max_row + 2
RD.cell(rn, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；原 README 各列保留）").font = BOLD; rn += 1
for t_ in [
    "命題：奇鋐能否靠液冷滲透率與每架液冷內容上升，抵銷 VR200 每 GW 機架數下降與份額流失，讓 FY2027–28 EPS 維持高成長，以及現價是否已反映這條路徑；分成三個問題。",
    "命題 1｜液冷營收能否抵銷機架數下降與份額流失：VR200 每 GW 機架數比 GB300 少，雙鴻、酷碼、台達電也在搶冷板份額；液冷滲透率與每架內容上升能否讓液冷營收持續成長。",
    "命題 2｜EPS 能否達到券商預期：券商預期 FY2027–28 EPS 高成長；本模型三情境的 EPS 與券商相比如何。",
    "命題 3｜現價合不合理：把 DCF 與同業倍數法加權後，每股價值與現價相比如何。",
    f'="重點 1｜加權目標價比現價"&{_dir(UP)}&"，投資建議"&{REC}&"：加權目標價約 "&{T_(TP)}&" 元，由 DCF 約 "&{T_(DCF)}&" 元與同業倍數法（相對倍數調整後）約 "&{T_(CMP)}&" 元加權（DCF 權重 "&TEXT({_I("tp_w_dcf")},"0%")&"）；現價 "&{T_(PX)}&" 元。只看 Comparable（市場主流同業法、未調整）約 "&{T_(CMK)}&" 元、上檔 "&{SG(UPC)}&"；奇鋐 10 年前瞻倍數長期低於同業，相對倍數調整係數 "&{T_(RMK, "0.00")}&" 把進加權的 Comparable 壓到約 "&{T_(CMP)}&" 元。"',
    f'="重點 2｜液冷是成長主力，成長來自部署量與滲透率，份額已假設逐年下滑：情境 B（基準）的液冷營收由 FY2026 約 "&{T_(_P("  液冷營收", "D", "B") + "*10")}&" 億元增至 FY2028 約 "&{T_(_P("  液冷營收", "F", "B") + "*10")}&" 億元，液冷占營收由 "&{P_(_P("  液冷 ÷ 營收", "D", "B"), "0%")}&" 升到 "&{P_(_P("  液冷 ÷ 營收", "F", "B"), "0%")}&"；同期部署 GW 由 "&{T_(_PD("部署 GW", "D", "B"), "0.0")}&" 增至 "&{T_(_PD("部署 GW", "F", "B"), "0.0")}&"、液冷滲透率由 "&{P_(_PD("液冷滲透率", "D", "B"), "0%")}&" 升到 "&{P_(_PD("液冷滲透率", "F", "B"), "0%")}&"（假設），奇鋐有效份額由 "&{P_(_PD("奇鋐有效份額", "D", "B", True))}&" 降到 "&{P_(_PD("奇鋐有效份額", "F", "B", True))}&"（份額相對值為假設）。"',
    f'="重點 3｜最大的變數是每架液冷內容與 AI 部署量：以情境 A 為基準一次只改一個輸入時，「"&{_s_ct[0]}&"」使 FY2028 EPS 變動 "&{SG(_s_ct[1])}&"，「"&{_s_mf[0]}&"」變動 "&{SG(_s_mf[1])}&"，「"&{_s_sh[0]}&"」變動 "&{SG(_s_sh[1])}&"。這些是敏感度測試的案例，不是門檻。"',
    f'="重點 4｜v0.3 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價約 "&{T_(DCF)}&" 元：WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為自算產業 β（TW 散熱／電源同業中位數，Blume 調整）依奇鋐負債比重新加槓桿，ERP 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"（不超過台灣 10 年期公債殖利率）。情境 B 的終值現值占企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍；DCF 參數中加權目標價對 "&IF(MAX(ABS(Sens!D{_tvs[0] + 1}),ABS(Sens!F{_tvs[0] + 1}))>MAX(ABS(Sens!D{_tvs[0] + 2}),ABS(Sens!F{_tvs[0] + 2})),"β","ERP")&" 最敏感（β 低／高（β_u ∓ 0.3）時 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"；ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"；以三情境加權目標價為基準）。"',
    f'="重點 5｜美元口徑折現（敏感度案例，非基準）：基準以台灣 10 年期公債 "&TEXT(rf,"0.00%")&" 折現並假設匯率固定；若改用美國 10 年期公債 "&TEXT(rf_us,"0.00%")&"＋ β ×（ERP＋國家風險溢酬）、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.00%")&"，股權成本 "&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，加權目標價 "&TEXT(Sens!C{USD_ROW},"#,##0")&" 元（相對基準 "&TEXT(Sens!D{USD_ROW},"+0.0%;-0.0%")&"）。"',
    f'="重點 6｜終值占比："&IF(MAX(Val!B{SDCF["tvsh"]}:D{SDCF["tvsh"]})>0.8,"終值現值占企業價值超過 80% 的情境："&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"（DCF 價值主要來自終值，對 g 與 WACC 較敏感）；","三情境終值現值占企業價值皆未超過 80%；")&"情境 A／B／C 分別為 "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"／"&TEXT(Val!C{SDCF["tvsh"]},"0%")&"／"&TEXT(Val!D{SDCF["tvsh"]},"0%")&"。"']:
    RD.cell(rn, 1, t_); rn += 1
rn += 1
RD.cell(rn, 1, "命題回覆（HTML 用；依本模型計算回答開頭三個命題）").font = BOLD; rn += 1
for t_ in [
    f'="液冷營收能否抵銷機架數下降與份額流失？答："&IF(AND({_P("  液冷營收", "F", "A")}>{_P("  液冷營收", "D", "A")},{_P("  液冷營收", "F", "B")}>{_P("  液冷營收", "D", "B")},{_P("  液冷營收", "F", "C")}>{_P("  液冷營收", "D", "C")}),"三情境下都可以","不是每個情境都可以")&"，但靠的是假設。FY2028 液冷營收情境 A／B／C 約 "&{T_(_P("  液冷營收", "F", "A") + "*10")}&"／"&{T_(_P("  液冷營收", "F", "B") + "*10")}&"／"&{T_(_P("  液冷營收", "F", "C") + "*10")}&" 億元，FY2026 約 "&{T_(_P("  液冷營收", "D", "A") + "*10")}&" 億元。每 GW 液冷內容由 CY2026 的 "&{T_(_U("每 GW 液冷內容", "C"), "0")}&" 降到 CY2027 的 "&{T_(_U("每 GW 液冷內容", "D"), "0")}&"、CY2028 回到 "&{T_(_U("每 GW 液冷內容", "E"), "0")}&" 百萬美元：VR200 每 GW 機架數較少，靠每架內容調整 "&{T_(_I("lcadj_27"), "0.0")}&"／"&{T_(_I("lcadj_28"), "0.0")}&" 倍（2027／2028，假設）補回。奇鋐有效份額由 "&{P_(_U("奇鋐有效份額", "C"))}&" 降到 CY2028 的 "&{P_(_U("奇鋐有效份額", "E"))}&"（情境 A；份額相對值 "&{T_(_I("rel_28"), "0.00")}&"，假設）。成長主要來自部署 GW（情境 B 由 "&{T_(_PD("部署 GW", "D", "B"), "0.0")}&" 增至 CY2028 的 "&{T_(_PD("部署 GW", "F", "B"), "0.0")}&"）與液冷滲透率（情境 A／B／C 的 CY2028 為 "&{P_(_PD("液冷滲透率", "F", "A"), "0%")}&"／"&{P_(_PD("液冷滲透率", "F", "B"), "0%")}&"／"&{P_(_PD("液冷滲透率", "F", "C"), "0%")}&"，假設）。"',
    f'="EPS 能否達到券商預期？答：要看情境。FY2027 EPS 情境 A／B／C 約 "&{T_(_P("EPS", "E", "A"), "0.0")}&"／"&{T_(_P("EPS", "E", "B"), "0.0")}&"／"&{T_(_P("EPS", "E", "C"), "0.0")}&" 元，對高盛 "&{T_(_gs27, "0.0")}&" 元分別"&{_hl(_P("EPS", "E", "A"), _gs27)}&"、"&{_hl(_P("EPS", "E", "B"), _gs27)}&"、"&{_hl(_P("EPS", "E", "C"), _gs27)}&"；FY2028 EPS 約 "&{T_(_P("EPS", "F", "A"), "0.0")}&"／"&{T_(_P("EPS", "F", "B"), "0.0")}&"／"&{T_(_P("EPS", "F", "C"), "0.0")}&" 元，對高盛 "&{T_(_gs28, "0.0")}&" 元分別"&{_hl(_P("EPS", "F", "A"), _gs28)}&"、"&{_hl(_P("EPS", "F", "B"), _gs28)}&"、"&{_hl(_P("EPS", "F", "C"), _gs28)}&"。情境 B 毛利率由 FY2026 的 "&{P_(_P("毛利率", "D", "B"))}&" 升到 FY2028 的 "&{P_(_P("毛利率", "F", "B"))}&"，前提是液冷毛利率比其他營收高 "&TEXT({_I("d_lc")}*100,"0")&" 個百分點（假設）。"',
    f'="現價合不合理？答："&IF({UP}<0,"現價高於本模型的合理價值。","現價低於本模型的合理價值。")&"加權目標價約 "&{T_(TP)}&" 元（標準版 DCF "&{T_(DCF)}&"、同業倍數法相對倍數調整後 "&{T_(CMP)}&"），比現價 "&{T_(PX)}&" 元"&{_dir(UP)}&"，投資建議"&{REC}&"。DCF 三情境推到 12 個月後的每股價值約 "&{T_(DV("B"))}&"／"&{T_(DV("C"))}&"／"&{T_(DV("D"))}&" 元（情境 A／B／C）。只看 Comparable（市場主流同業法）約 "&{T_(CMK)}&" 元，"&{_hl(CMK, CONS)}&"市場共識目標價約 "&{T_(CONS)}&" 元；進加權時乘相對倍數調整係數 "&{T_(RMK, "0.00")}&"（奇鋐 10 年前瞻倍數中位數 ÷ 同業的中位數）。本模型 12 個月後的前瞻 EPS 約 "&{T_(FEPS, "0.0")}&" 元，比目前的共識前瞻 EPS "&{T_(_I("cons_feps"), "0.0")}&" 元高 "&TEXT({EPSF},"0%")&"（時間窗不同，含約 12 個月的成長）；共識目標價隱含約 "&TEXT({CONS}/{_I("cons_feps")},"0.0")&" 倍目前前瞻 EPS，同業中位數約 "&TEXT({PEER},"0.0")&" 倍。"']:
    RD.cell(rn, 1, t_); rn += 1
rn += 1
RD.cell(rn, 1, "本版要點（HTML 附錄用）").font = BOLD; rn += 1
for t_ in ['v0.3.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守',  # px1105（2026-11-06）
           'v0.3.3（2026-11-06）第三輪修正（合併前）：(1) 現價改 2026-11-04 收盤 2,820 元（Yahoo Finance；原 2026-10-22 收盤 3,145），富世達股價與現價同日（11-04 收盤 2,080）；Comparable 同業前瞻 P/E 改為 11-04 收盤 ÷ 資料商前瞻 EPS（雙鴻、健策原為 8 月底報價；中位數 24.9 倍，原 27.5 倍）；(2) WACC 與 β 重新加槓桿的 E＝母公司市值＋非控制權益（富世達市值）；(3) stub 期 FCFF 改用 3Q26＋4Q26 季度數（Q 頁 D、E 欄）19.1（原 FY2027 FCFF × 0.504＝26.3）；(4) 情境名稱統一為 A（順利）／B（平平）／C（不如預期）、級距列名、Sens g 列名、stub 口徑說明。DCF 目標價 2,821 → 2,801 元、加權目標價 2,871 → 2,721 元、上檔空間 −8.7% → -3.5%、投資建議中立 → 中立。',  # v0.x.3 凍結為當版數值（原公式會隨現價變動）
           'v0.3.2（2026-11-05）第二輪修正（換用共用模組 tools/fcff_dcf.py v2；Andy 2026-11-05 23:16 定案）：(1) 非控制權益改用市值扣除（上市子公司一律用市值）：富世達少數股東持股 83.13% × 市值，約 118.5（十億新台幣；帳面 6.9）；(2) 資產負債表維持最新已公布一季 2026-06-30（3Q26 季報尚未公布），淨現金以 stub 期滾到評價日 2026-12-31＝淨現金與投資 -69.2＋stub 期 FCFF（各情境 FY2027 FCFF × 0.504 年；情境 B 26.3）− 已宣告股利 8.2（FY2025 股利每股 20.882 元，2026-09-23 發放）＝-51.1；(3) β 組更名「TW 散熱／電源」，β_u 1.201 不變，Sens β 低／高改 β_u ∓ 0.3 各自重新加槓桿；(4) 新增 Sens「美元口徑折現」：加權目標價 2,507 元（-12.7%）；(5) 本模型無逐年資本支出／折舊列，維持占營收比例。DCF 目標價 3,081 → 2,821 元、加權目標價 3,001 → 2,871 元、上檔空間 −4.6% → -8.7%、投資建議中立 → 中立。',
           "v0.3.1（2026-11-05）β 改為自算產業 β（Andy 2026-11-05 22:55）：TW 散熱／電源／探針卡同業 6 家無槓桿 β 中位數 1.30，Blume 調整後 1.201，依奇鋐 D／E 重新加槓桿為 1.22；WACC 8.9%、DCF 目標價約 3,081 元、加權目標價約 3,001 元、上檔空間 -4.6%、投資建議中立。評價日 2026-12-31；其他模型輸入不變。",
           "v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；新增 DCF 頁，Val 0.1 節改為折現率與 DCF 彙總，Sens 目標價參數改為 WACC、β、ERP、g、RONIC、資本支出、營運資金等案例；In 頁新增 M2 節、刪除 tp_r、tp_roe）。Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。",
           "v0.2.5（2026-11-05）只改展示層：README 新增「展示層」「命題回覆」兩段（數字以公式取自各頁），HTML 改用個股 HTML 版面規格 v1.0；README 以外逐格與 v0.2.4 相同。",
           "v0.2.4（2026-10-31）：情境專屬列由敏感度欄拆出（數值不變）。"]:
    RD.cell(rn, 1, t_); rn += 1
rn += 1
RD.cell(rn, 1, "HTML 橫幅附註用：進加權的 Comparable 目標價（相對倍數調整後）相對現價的上檔空間（橫幅中間格為只看 Comparable 目標價（市場主流同業法），其上檔空間見 Val 頁）")
RD.cell(rn, 2, f"={CMP}/{PX}-1").number_format = "0.0%"
RD["A1"] = RD["A1"].value + "；v0.2.5（2026-11-05）只改展示層：README 新增展示層與命題回覆段、HTML 改用版面規格 v1.0，數值不變；v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重與投資建議規則不變；v0.3.1（2026-11-05）β 改為自算產業 β（TW 散熱／電源同業中位數，Blume 調整；Andy 2026-11-05 22:55），其他輸入不變；v0.3.2（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2（非控制權益改富世達市值、淨現金由 2026-06-30 滾到評價日並扣已宣告股利、β 敏感度 β_u ± 0.3、新增 Sens 美元口徑折現）"
_so = SO.max_row + 1   # 第二輪修正：資產負債表日與 stub 期股利等來源網址
for _t, _u in (("[Verified] 第二輪修正：資產負債表（季）2026.2Q 欄（富邦證券 e-Broker；資料商轉載合併報表；與 stockanalysis 2026-06-30 欄同值）", "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_3017.djhtm"),
               ("[Verified] 第二輪修正：除權息表（FY2025 現金股利 20.882 元，除息 2026-08-19、發放 2026-09-23）", "https://www.wantgoo.com/stock/3017/dividend-policy/ex-dividend"),
               ("[Verified] 第二輪修正：奇鋐持有富世達普通股 16.87%（富世達 2026-06-30 財報附註，經 nstock 轉述）", "https://www.nstock.tw/%E5%AF%8C%E4%B8%96%E9%81%94%E5%81%9A%E4%BB%80%E9%BA%BC.html"),
               ("[Verified] 第二輪修正：富世達已發行 68,553,896 股（Yahoo 股市基本資料，2026-08-20）", "https://tw.stock.yahoo.com/quote/6805/profile"),
               ("[Verified] px1120：富世達股價 1,430 元（Yahoo Finance 日線收盤 2026-11-20；px1113 為 1,975、px1105 為 1,875）", "https://finance.yahoo.com/quote/6805.TW/history/"),
               ("[Verified] 第二輪修正：富世達權益 8,354（NT$M；富邦證券 e-Broker 2026.2Q）", "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_6805.djhtm"),):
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
RD["A1"] = RD["A1"].value + "；v0.3.3（2026-11-06）第三輪修正（合併前）：現價、同業報價與富世達股價統一到 2026-11-04 收盤、WACC 的 E 含非控制權益、stub 期 FCFF 改 3Q26＋4Q26 季度數、展示字串統一"
for _row_ in DCFW.iter_rows():   # 第三輪修正（第 12 項）：WACC 重算檢查列的 E 同步含非控制權益（模組 write_checks 固定寫 px*sh_v）
    for _c_ in _row_:
        if isinstance(_c_.value, str) and _c_.value.startswith("=(px*sh_v*(rf+beta*(erp+crp))"):
            _c_.value = _c_.value.replace("px*sh_v", "(px*sh_v+mi_v)")
            DCFW.cell(_c_.row, 1).value = "檢查：WACC 由 In 頁輸入重算（E＝母公司市值＋非控制權益）− Val 的 WACC（應為 0）"
_r3_text(wb, "4Q26 季度 FCFF（v0.3.6 起資產負債表日 2026-09-30）：Q 頁 E 欄營業利益 ×（1 − tax_w）＋營收 ×（fc_da − fc_cx）− fc_wc × FY2026 營收增量 × stub_frac", px_old_dates=("2026-10-22", "2026-11-04", "2026-11-05", "2026-11-13"), px_new_date="2026-11-20")
RD["A1"] = RD["A1"].value + "；v0.3.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"   # px1105（2026-11-06）
# v0.3.5（2026-11-15）：三層協調 C4（規則 v1.4.2；tools/coord/）兩讀數目標價（Coord 頁；快照 avc/coord_alt.json）＋個股 HTML 版面規格 v1.3＋C0（實績）（avc/v13_post.py）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v13_post as P13
    print(P13.apply(wb, SIL, _CR))
    # v0.3.8（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120）；只改版本文字
    import px1113_post as PX0
    import px1120_post as PX
    print(PX0.apply(wb, P13))
    print(PX.apply(wb, P13))
# v0.3.9（2026-12-06，Gemini G-A01 第 06 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.3.8', ver='v0.3.9', built="2026-12-06", note='依 115 年第三季合併財務報告（安永 2026-11-10 核閱）更正（Gemini G-A01 第 06 批）——(1) 現金 83.712 → 80.001：按攤銷後成本衡量之金融資產－流動 3.681 全額質押（附註八），不計；另扣存入保證金 0.030；(2) 評價用股數 0.3945 → 0.3997 十億股：員工認股權 5,406 千股全數可執行，以庫藏股法計入（原寫「未找到」）；(3) FY2025 每股股利 21.0 → 20.88 元（盈餘 17.90＋資本公積 2.98）。以 12 月 4 日收盤 2,855 計加權目標價 2,377.61 → 2,356.58，中立不變', short='質押定存不計現金、員工認股權計入股數（Gemini G-A01 第 06 批）'))
print(_vn.apply(wb, prev='v0.3.9', ver='v0.3.10', built="2026-12-06", note='12 個月內股利改用最近一次已發放的年度現金股利（規格 3a；Andy 2026-12-06 16:11 核可）：FY2025 盈餘＋資本公積配發 8,235,755 千元 ÷ 評價用股數，每股 46.12 → 20.60 元（原為 FY2025 發放率 × FY2026 錨點 EPS）。以 12 月 4 日收盤 2,855 計加權目標價 2,356.58 → 2,369.33，中立不變', short='股利改最近一次已發放年度現金股利（規格 3a）'))  # v0.3.10（2026-12-06 16:11 核可規格 3a）
print(_vn.apply(wb, prev='v0.3.10', ver='v0.3.11', built="2026-12-17", note='有效稅率 tax_w 由法定稅率 20%（Assumed）改用財報所得稅費用 ÷ 稅前三年平均 26.78%（FY2024 25.58%、FY2025 27.22% 取 114 年度查核財報；FY2023 27.55% 取 Hist 頁；Gemini G-A01R2 第 06 批 A02-avc-01，與雙鴻、光寶、健策同一處理）。以 12 月 11 日收盤 2,285 計加權目標價 2,182.15 → 2,072.59（DCF 2,388.00 → 2,168.88），中立不變', short='tax_w 改用財報有效稅率（26.78%）'))  # v0.3.11（2026-12-17 Gemini G-A01R2 第 06 批）
print(_vn.apply(wb, prev='v0.3.11', ver='v0.4', built="2026-12-25", note='改用最新實績與財報後共識（2026-12-25）——(1) 4Q26 營收季增 15% → 19%（10、11 月月營收 221.03、241.31 億）；(2) 4Q26 毛利率 33.0% → 33.86%（3Q26 實績）；(3) 同業法 EPS 的分母改用評價股數（含稀釋，與 DCF 相同）；(4) 四家同業與奇鋐自己的前瞻 EPS 改用未來 12 個月共識（Vertiv 9.82 美元、台達電 60.0 元為財報後；雙鴻 77.5、健策 154.2、奇鋐 160.5 元為 10 月、財報前），同業中位數 21.5 → 17.8 倍；(5) 同業法 EPS 改為目標時點（股價日＋12 個月）起算未來 12 個月，由股價日自動推算；(6) 歷史倍數係數剔除資料停更年，0.59 → 0.63（共用規則）；(7) 保守情境 2029 年顆數係數 0.60 → 0.512（上游）；(8) 更正情境 B、C 顆數係數的舊字樣。液冷滲透率未改', short='4Q26 改用月營收實績、同業前瞻 EPS 與時點更新'))
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "avc")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("AVC_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    IN_ROWS = {}
    rr = 4
    for srow in rows:
        if srow[0] != "sec": IN_ROWS[srow[0]] = rr
        rr += 1
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK_ROW, "SENSN": SENS_N, "SENSNOTE": SENS_NOTE, "VAL": VAL, "SB": SB,
               "IN": IN_ROWS, "VR_NOTE": vr - 1, "BLOCK_END": block_end, "RECON_END": RECON_END, "UN_NOTE": ur},
              open(os.environ["AVC_ROWMAP"], "w"), ensure_ascii=False, indent=1)
