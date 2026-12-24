# 金像電（2368.TW）收支與估值模型 v0.1.1（AI 半導體 Project：載板與 PCB 次產業；伺服器與交換器 PCB、高層數板）
# 用法：python3 gce/build_gce.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；每 GW PCB 金額以美元計（取自勝宏模型成品）、以匯率 fx 換算；EPS：新台幣。
# 口徑：歸屬母公司淨利（IFRS）。樣板：victory_giant/（勝宏：每 GW PCB 金額 × 份額 × 價格，產能上限）。
# 每 GW PCB 金額口徑與勝宏一致：唯讀 victory_giant/dist 的 Units 頁（本專案權威），本模型只加金像電的參與係數；Recon 頁對照台光電每 GW CCL 金額。
# 情境與行業一致（Andy 2026-10-25 13:13）：A／B／C 讀 tsmc 同字母顆數係數（＝markets/memory SCEN_UNITS）；公司特有變數（份額、價格、AI 毛利率改善）A 取高值、B 基準、C 低值。
# FY2030–FY2032 為收斂法（上游只到 2029）；目標價＝DCF 與 Comparable 加權（Val 第 0 節）。
import sys, os, glob
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import fcff_dcf as FD   # v0.3：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
import cycle_position as CP
import valuation_rule as VR
import market as MEM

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
EMC_F = only("emc/dist/*.xlsx"); VG_F = only("victory_giant/dist/*.xlsx")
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
EMC = {}
for r in openpyxl.load_workbook(EMC_F, data_only=True)["Units"].iter_rows(min_row=4):
    lab = r[0].value
    for key, want in (("ccl", "每 GW 高速 CCL 金額（合計，不含價格指數）"), ("emcpg", "每 GW 台光電 AI 相關營收")):
        if lab == want:
            EMC[key] = ([r[2 + j].value for j in range(4)], f"{rel(EMC_F)}｜Units!C{r[0].row}:F{r[0].row}")
assert len(EMC) == 2 and all(v is not None for v in EMC["ccl"][0]), EMC
VG = {}
for r in openpyxl.load_workbook(VG_F, data_only=True)["Units"].iter_rows(min_row=4):
    lab = r[0].value
    for key, want in (("cmp", "每 GW PCB：加速器卡／運算板"), ("sw", "每 GW PCB：交換器板"), ("mid", "每 GW PCB：中板／背板／其他"),
                      ("pgw", "每 GW AI 高速 PCB 金額（合計，不含價格指數）"), ("pge", "每 GW 勝宏 AI 相關營收"), ("sh", "勝宏有效份額")):
        if lab == want:
            VG[key] = ([r[2 + j].value for j in range(4)], f"{rel(VG_F)}｜Units!C{r[0].row}:F{r[0].row}")
assert len(VG) == 6 and all(v is not None for k in VG for v in VG[k][0]), VG

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B），每 GW PCB 金額為百萬美元；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝金像電財報（公開資訊觀測站）、月營收公告與法說會（經媒體轉述）；公司的訂單、產品組合與產能說法為 Interested-party；券商與媒體估計皆為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
UA2Q = "https://uanalyze.com.tw/articles/7465753217"
UAAMZ = "https://uanalyze.com.tw/articles/9313556134"
UA8M = "https://uanalyze.com.tw/articles/6187254928"
UAFY = "https://uanalyze.com.tw/articles/8548248766"
UDNFY = "https://money.udn.com/money/amp/story/5607/9371693"
TN9 = "https://finance.technews.tw/2026/10/08/gce-2368-202609-financial-report/"
MW10 = "https://www.moneyweekly.com.tw/_Article?AID=255441"
MW9 = "https://www.moneyweekly.com.tw/_Article?AID=250910"
FUG = "https://blog.fugle.tw/post/earnings-call-2368-2025-11-28"
CNY = "https://m.cnyes.com/news/id/6169890"
TNFB = "https://finance.technews.tw/2026/05/13/three-pillars/"
SA = "https://stockanalysis.com/quote/tpe/2368/"
SAQ = "https://stockanalysis.com/quote/tpe/2368/financials/?p=quarterly"
# v0.3.5（2026-11-15）：3Q26 財報滾入（事實總帳 gce/data/gce_facts_20261115.json）
MOPS3Q = "公開資訊觀測站 t164sb04 合併綜合損益表 115 年第 3 季 1–9 月累計（千元；https://mops.twse.com.tw/mops/#/web/t164sb04 ；2026-11-15 讀取；交叉：2026-11-10 重大訊息經 Yahoo 股市轉載 https://tw.stock.yahoo.com/news/%E5%85%AC%E5%91%8A-%E9%87%91%E5%83%8F%E9%9B%BB%E8%91%A3%E4%BA%8B%E6%9C%83%E9%80%9A%E9%81%8E115%E5%B9%B4%E5%BA%A6%E7%AC%AC%E4%B8%89%E5%AD%A3%E5%90%88%E4%BD%B5%E8%B2%A1%E5%8B%99%E5%A0%B1%E5%91%8A-083946475.html）"
CNY3Q = "鉅亨網 2026-11-11（3Q26 營收約 295.67 億、毛利率 38.7%、稅後純益 63.86 億、EPS 12.24；前三季 731.59 億、36.33%、146.53 億、28.41）https://news.cnyes.com/news/id/6658248"
MOPS_BS = "公開資訊觀測站 t164sb03 合併資產負債表 115/09/30（千元；https://mops.twse.com.tw/mops/#/web/t164sb03 ，companyId 2368、115 年第 3 季；2026-11-15 讀取）"
MOPS_IS = "公開資訊觀測站 t164sb04 合併綜合損益表 115 年第 3 季（千元；https://mops.twse.com.tw/mops/#/web/t164sb04 ，2026-11-15 讀取）"
FB_BS = "富邦 e 點通 資產負債表季表（合併，百萬元；2026.3Q 欄；2026-11-15 讀取）https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_2368.djhtm"
UA3Q = "https://uanalyze.com.tw/articles/3656959361"
ST3Q = "https://www.storm.mg/article/11181230"
SAF = "https://stockanalysis.com/quote/tpe/2368/forecast/"
MSV = "https://www.marketscreener.com/quote/stock/GOLD-CIRCUIT-ELECTRONICS--6496480/valuation/"
WEARN = "https://stock.wearn.com/financial.asp?kind=2368"
DIGRIN = "https://www.digrin.com/stocks/detail/2368.TW/price"

sec("A. AI 部署規模（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依同字母顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；本模型以此除以每 GW IT 資本支出得到部署 GW（與勝宏、台光電模型相同）" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合每 GW IT 資本支出用）", "%", *SIL.vals("vr26"), "Interested-party", "TrendForce 2026 組合 Rubin 22%（經 markets/memory；與勝宏、台光電模型相同）", "—")
inp("racks_gb", "每 GW 機架數（GB300）", "架", None, BR["racks"][0], None, "Derived", BR["racks"][2], "Recon 用")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "Units 頁每架等值金額用")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("fx", "匯率（新台幣 ÷ 美元）", "NT$/US$", *SIL.vals("fx_twd"), "Derived", "與台光電、台達電、廣達模型相同（emc/dist In 頁 fx＝32.0）", "10-23 收盤：未找到")

sec("B. 每 GW AI 高速 PCB 金額（口徑與勝宏一致：唯讀 victory_giant/dist Units 頁）與金像電份額")
VGTAG = "唯讀勝宏模型成品（本專案每 GW PCB 金額權威；2026 Assumed、之後 × 世代指數 Analogy／Assumed）"
for nm, lab in (("cmp", "加速器卡／運算板（GPU／ASIC 模組、運算匣主板）"), ("sw", "交換器板（NVLink 交換匣＋scale-out 800G／1.6T 交換器）"), ("mid", "中板／正交背板／CPX 與其他")):
    for j, y in enumerate((26, 27, 28, 29)):
        inp(f"vg_{nm}{y}", f"每 GW PCB：{lab} 20{y}（勝宏模型）", "US$M/GW", None, VG[nm][0][j], None, "Derived", VG[nm][1], VGTAG if y == 26 else "同上")
inp("w_mid", "金像電對中板／背板／其他的參與係數（1＝與加速器卡、交換器板相同）", "x", 0.0, 0.5, 1.0, "Assumed",
    "金像電以 ASIC 伺服器主板（Trainium、TPU）與 800G 交換器板為主（優分析 2026-09-09；Interested-party）；NVIDIA VR200 中板、Kyber 正交背板的參與度：未找到", "低＝不參與、高＝與其他兩項相同")
inp("pgwf", "每 GW 金額成長倍率（套在勝宏模型 2027–29 每 GW 金額相對 2026 的增量上；Sens 用）", "x", 0.7, 1.0, 1.3, "Assumed",
    "勝宏模型的世代升級主要來自 NVIDIA VR200 中板與 CPX、Kyber 背板；ASIC 主板改 HDI＋HLC 混壓也提高每 GW 金額（優分析 2026-09-09）", "基準＝與勝宏模型相同")
for y, v in ((27, (0.85, 1.00, 1.08)), (28, (0.75, 0.95, 1.08)), (29, (0.70, 0.90, 1.05))):
    inp(f"rel_{y}", f"金像電份額 20{y} ÷ 2026（相對值；情境 A 取高、B 基準、C 取低）", "x", *v, "Assumed",
        "風險：ASIC 主板設計由高層數（HLC）轉 HDI＋HLC 混壓（Trainium4、TPU 新世代），2026-06 股價修正逾五成；公司以 3–4 階 HDI 混壓因應（優分析 2026-09-09，Interested-party）" if y == 27 else "同上",
        "利多：另一家美國雲端業者 ASIC 主板訂單、Amazon 私募入股（2026-09-29）；對手健鼎、TTM、勝宏、沪电擴產" if y == 27 else "—")
for y, v in ((27, (0.97, 1.02, 1.06)), (28, (0.92, 0.97, 1.02)), (29, (0.88, 0.94, 1.00))):
    inp(f"pp_{y}", f"PCB 價格指數 20{y}（2026＝1；同規格降價或漲價，不含世代升級；情境 A 取高、C 取低）", "x", *v, "Assumed",
        "公司法說（2026-11-12）：原物料漲價，客戶同意調漲價格，幅度未揭露（筆記 https://vocus.cc/article/6af6f1e1fd89780001a69597 ，Interested-party）；2026 年下半年漲價在 2027 年全年反映，基準取 +2%（v0.3.8 以前 0%）" if y == 27 else "同上",
        "新產能（中壢、蘇州二廠、泰國二廠）2027 年下半年起開出後價格回落（Assumed）" if y == 27 else "—")

sec("C. 產能（全產全銷：營收上限＝FY2026 營收 × 產值產能指數 × 價格指數；各情境相同）")
CAPS = "公司：2026 年資本支出約 190 億元（2025 年約 50–60 億）；台灣、蘇州、常熟、泰國同步擴產；台灣 2026 下半年產能較去年增約五成、泰國產能年增 5–6 倍（理財周刊 2026-09-23，Interested-party）"
CAPD = "蘇州二廠、泰國二廠 2027 年下半年量產；中壢新廠投資 138 億元（2026-09-04 董事會）；2027–29 每年一座新廠（優分析 2026-09-09）；2026-09-29 再通過 79 億元土地與資本支出"
for y, v in ((27, (1.30, 1.45, 1.60)), (28, (1.60, 1.90, 2.15)), (29, (1.90, 2.30, 2.60))):
    inp(f"cx_{y}", f"平均產值產能 20{y} ÷ FY2026 營收（產能指數；以 FY2026 產品價格計）", "x", *v, "Assumed",
        CAPS if y == 27 else ("同上；每年一座新廠" if y == 29 else "同上"),
        CAPD if y == 27 else ("4Q26 年化營收約為 FY2026 的 1.2 倍（Q 頁），FY2027 指數下限據此" if y == 28 else "—"))

sec("D. 營收結構錨點（公司與媒體揭露比例 × 營收）")
inp("ai_25", "2025 年 AI 相關營收（AI 伺服器 GPU／ASIC 主板、800G 交換器）÷ 營收", "%", 0.20, 0.30, 0.40, "Interested-party",
    UA8M + "：AI 占比由約兩成升至約五成（2026-09-09）", "公司法說 2025-11：3Q25 伺服器（一般＋AI）占 80%、網通 10%、筆電 7%、其他 3%，AI 未單獨揭露（富果整理）")
inp("g_nai26", "2026 年非 AI 營收年增（一般伺服器、網通、筆電、其他）", "%", 0.10, 0.20, 0.30, "Assumed",
    "一般伺服器平台換代與價格改善（Assumed）；FY2026 AI 相關營收＝錨點營收 − 非 AI（Derived）", "理財周刊 2026-10-14：分析師稱 2Q26 AI 相關約占 40–50%、伺服器約 78%")
for y, v in ((27, (-0.05, 0.05, 0.10)), (28, (-0.05, 0.03, 0.08)), (29, (-0.05, 0.03, 0.08))):
    inp(f"g_nai{y}", f"非 AI 營收年增 20{y}", "%", *v, "Assumed",
        "產能優先給 AI 與高階板（Assumed）" if y == 27 else "同上", "—")

inp("srv25", "2025 年伺服器營收 ÷ 營收（3Q25 代理）", "%", 0.75, 0.80, 0.82, "Interested-party", "富果 3Q25 法說摘要（2025-11-28）：伺服器（一般型與 AI）80%、網通 10%、筆電 7%、其他 3%（公司簡報）", "全年比例未揭露，以 3Q25 代理（2024 同期伺服器 68%）")
inp("net25", "2025 年網通營收 ÷ 營收（3Q25 代理）", "%", 0.08, 0.10, 0.12, "Interested-party", "同上", "—")
inp("srv26", "2026 年伺服器營收 ÷ 營收", "%", 0.75, 0.78, 0.82, "Interested-party", "理財周刊 2026-08-28：現階段伺服器 78%、網通約 15%，合計逾 90%", "分部原則 v0.2：營收列改為伺服器／網通／筆電與其他（公司應用別）")
inp("net26", "2026 年網通營收 ÷ 營收", "%", 0.12, 0.15, 0.18, "Interested-party", "同上", "AI 網通＝AI 相關 × 交換器板 ÷ 三項合計（每 GW 金額）")
sec("E. 毛利率")
inp("d_ai", "AI 相關（高層數 AI 伺服器板、800G 交換器板）毛利率高於其他營收的幅度", "pt", 0.06, 0.10, 0.14, "Assumed",
    "部門別毛利率未揭露：未找到；毛利率 FY2024 29.3% → FY2025 32.8% → 1H26 34.7%，同期 AI 占比由約兩成升至約五成", "泰國廠由一般伺服器板轉 AI 高單價板（優分析 2026-09-09）")
for y, v in ((27, (-0.01, 0.01, 0.02)), (28, (-0.01, 0.015, 0.03)), (29, (-0.01, 0.02, 0.035))):
    inp(f"gmu_{y}", f"AI 相關毛利率額外改善 20{y}（新廠爬坡完成、組合；不含價格；情境 A 取高、C 取低）", "pt", *v, "Assumed",
        "分析師：3Q26 起毛利率逐季上升（優分析 2026-09-09，Interested-party）；新廠（楊梅租賃廠 3Q26、中壢、泰國二廠）爬坡期折舊與良率壓力" if y == 27 else "同上", "—")

sec("F. FY2026 錨點（1–3Q26 財報實績＋4Q26 假設；3Q26 財報 2026-11-10 公告）")
inp("q1_rev", "1Q26 營收（實績）", "NT$B", None, 19.313, None, "Verified", SAQ + "：1Q26 營收 19,313、毛利 6,722、營業利益 5,185、淨利 3,484 百萬元、稅前淨利率 26.34%", "優分析 2026-08-11：1H26 營收 435.92 億、2Q26 242.79 億（相減得 1Q26 193.13 億）")
inp("q3_rev", "3Q26 營收（財報單季）", "NT$B", None, 29.567267, None, "Verified", MOPS_IS + "：營業收入 29,567,267 千元", CNY3Q + "；7–9 月月營收合計 297.19 億（月營收自結數，與財報差 1.52 億）")
inp("q3_gp", "3Q26 營業毛利（財報單季）", "NT$B", None, 11.442704, None, "Verified", MOPS_IS + "：營業毛利 11,442,704 千元（38.70%）", CNY3Q)
inp("q3_oi", "3Q26 營業利益（財報單季）", "NT$B", None, 8.753050, None, "Verified", MOPS_IS + "：營業費用 2,762,863、其他收益及費損淨額 73,209；營業利益 8,753,050 千元（29.60%）", "—")
inp("q3_pbt", "3Q26 稅前淨利（財報單季）", "NT$B", None, 8.515120, None, "Verified", MOPS_IS + "：營業外 −237,930（利息收入 140,672、其他收入 18,737、其他利益及損失 −340,122、財務成本 57,217）；稅前 8,515,120 千元", "所得稅 2,129,381 千元")
inp("q3_ni", "3Q26 歸屬母公司淨利（財報單季）", "NT$B", None, 6.385739, None, "Verified", MOPS_IS + "：淨利 6,385,739 千元（全歸母）；基本 EPS 12.18", CNY3Q + "（EPS 12.24 為媒體數，以 MOPS 12.18 為準）")
inp("ytd_rev", "1–3Q26 營收（財報累計）", "NT$B", None, 73.159351, None, "Verified", MOPS3Q + "：營業收入 73,159,351 仟元", CNY3Q)
inp("ytd_gp", "1–3Q26 營業毛利（財報累計）", "NT$B", None, 26.578313, None, "Verified", MOPS3Q + "：營業毛利 26,578,313 仟元（毛利率 36.33%）", CNY3Q + "：3Q26 毛利率 38.7%、前三季 36.33%")
inp("ytd_oi", "1–3Q26 營業利益（財報累計）", "NT$B", None, 20.355271, None, "Verified", MOPS3Q + "：營業利益 20,355,271 仟元", "Q 頁 1H26＝累計 − 3Q26 單季")
inp("ytd_pbt", "1–3Q26 稅前淨利（財報累計）", "NT$B", None, 19.902223, None, "Verified", MOPS3Q + "：稅前淨利 19,902,223 仟元", "Q 頁 1H26＝累計 − 3Q26 單季")
inp("ytd_ni", "1–3Q26 歸屬母公司淨利（財報累計）", "NT$B", None, 14.652778, None, "Verified", MOPS3Q + "：歸屬母公司業主淨利 14,652,778 仟元", CNY3Q + "：前三季稅後純益 146.53 億、3Q26 63.86 億")
inp("ytd_eps", "1–3Q26 基本 EPS（財報累計）", "NT$", None, 28.41, None, "Verified", MOPS3Q + "：基本每股盈餘 28.41 元", "3Q26 基本 EPS 12.18（" + MOPS_IS + "）")
inp("q4g", "4Q26 營收季增（對 3Q26 財報營收）", "%", 0.00, 0.08, 0.15, "Assumed", "新 AI ASIC 產品線 4Q 開始出貨、楊梅租賃廠 3Q26 開出（優分析 2026-09-09、2026-03-10）；v0.3.5 不改", "10 月營收 99.13 億（月增 6.4%；TechNews 2026-11-06），× 3＝297.4 億，約為 3Q26 財報營收 +0.6%（Q 頁檢查列）；共識 FY2026 營收 1,063 億（stockanalysis 8 家）只作 Recon")
inp("q_gm", "4Q26 毛利率", "%", 0.34, 0.35, 0.365, "Assumed", "1Q26 34.81%、2Q26 34.65%、3Q26 38.7%（實績，鉅亨 2026-11-11）；v0.3.5 不改 4Q 假設（只滾實績）", "高盛估 4Q26 39.2%（風傳媒 2026-11-13，Interested-party：券商）")
inp("q_opx", "4Q26 營業費用 ÷ 營收", "%", 0.075, 0.080, 0.085, "Assumed", "1H26：毛利 151.35 − 營業利益 116.02 億＝35.33 億、8.1%（Q 頁）；3Q26 實績見 Q 頁", "2Q26 營業利益率 26.43%（理財周刊 2026-10-14）")
inp("q_nop", "4Q26 營業外淨額", "NT$B", -0.2, 0.0, 0.3, "Assumed", "1Q26 稅前 − 營業利益＝−0.10 億（stockanalysis 稅前淨利率推算）；2Q26 由淨利 ÷ q_nir 推算約 +0.57 億（Derived）；v0.3.5 起 1H26 營業外＝−2.15 億（1–9 月累計 − 3Q26，MOPS）、3Q26 −2.38 億", "可轉債利息、匯兌損益不外推")
inp("q_nir", "淨利 ÷ 稅前（1Q26 實績；4Q26 沿用）", "%", 0.65, None, 0.75, "Derived", "1Q26：淨利 34.84 ÷（營收 193.13 × 稅前淨利率 26.34%）＝0.685（stockanalysis）；1–3Q26 財報 146.53 ÷ 199.02＝0.736、3Q26 63.86 ÷ 85.15＝0.750（v0.3.5 不改 4Q 假設，見 README）", "FY2025：96.07 ÷ 141.73＝0.678（stockanalysis）；含中國子公司盈餘匯回與未分配盈餘稅（Assumed）")
inp("sh_1h", "1H26 加權股數（十億股）", "十億股", None, "=8.267/16.14", None, "Derived", "1H26 淨利 82.67 億 ÷ EPS 16.14（優分析 2026-08-11）", "理財周刊引 1H26 EPS 16.17（差異未說明）")
inp("sh_9m", "1–3Q26 加權股數（十億股）", "十億股", None, "=ytd_ni/ytd_eps", None, "Derived", "1–3Q26 淨利 146.53 億 ÷ 基本 EPS 28.41（公開資訊觀測站 2026-11-10）", "3Q26 加權股數＝3 × 本值 − 2 × sh_1h（Q 頁）")
inp("sh_h2", "4Q26 與評價用股數（十億股；2026-09-30 流通股數）", "十億股", None, "=(524.7893+7.661999-5.151375)/1000", None, "Derived", MOPS_BS + "：普通股股本 5,247,893 千元 ÷ 面額 10＝524.79 百萬股＋預收股本 76,620 千元約當 7.66 百萬股（可轉債轉換）− 庫藏股 5.15 百萬股＝527.30 百萬股（含 Amazon 私募 185.6 萬股）", "核對：3Q26 加權股數＝淨利 6,385,739 ÷ EPS 12.18＝524.3 百萬股；v0.3.4 為 stockanalysis 流通股數 511.90＋Amazon 1.856＝513.76 百萬股（未含 3Q26 可轉債轉換）")

sec("G. 營業費用、業外、稅與股數（FY2027 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.40, 0.60, 1.00, "Assumed", "營業費用率 FY2025 9.4% → 1H26 8.1%（營收 +68%）（stockanalysis、Q 頁）", "外資：成長三支柱含嚴格費用控制（technews 2026-05-13，Interested-party）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.01, "Assumed", "無", "Sens 用 ±1 個百分點")
inp("nop_f", "營業外淨額（每年）", "NT$B", -1.0, 0.0, 1.0, "Assumed", "FY2025 +1.30 億（stockanalysis 推算）", "2025 年發行逾 90 億元無擔保可轉債（鉅亨 2025-09-26）")
inp("nir_f", "淨利 ÷ 稅前（FY2027 起）", "%", 0.65, 0.685, 0.75, "Derived", "同 q_nir（1Q26 0.685；FY2025 0.678）", "—")
inp("sh_g", "股數年變動（可轉債轉換、員工酬勞）", "%", 0.0, 0.01, 0.03, "Assumed", "國內第 3 次可轉債（90 億，轉換價 446.7 元）已於 2026-08-20 前全數轉換或贖回並計入 2026-09-30 股數；董事會 2026-08-27 決議發行第 4 次可轉債 60 億（發行時程未定；金像電 115 年第三季合併財務報告（勤業眾信 2026-11-10 核閱；公開資訊觀測站）附註十八）、股東會授權私募上限 4,000 千股已用 1,856 千股", "1% 是對第 4 次可轉債與私募餘額的稀釋假設（Assumed；60 億 ÷ 現價約 7 百萬股＝1.3%）")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("H. 共識、券商與上游（只作 Recon 對帳，不作校準）")
for y, rv, ep in ((26, 106.371, 41.22), (27, 159.967, 62.80), (28, 214.339, 95.35)):
    inp(f"cons_rev{y}", f"共識 FY20{y} 營收（MarketScreener）", "NT$B", None, rv, None, "Interested-party", MSV + "（2026-10-25 擷取，參考價 1,115）", "stockanalysis FY2026 1,063 億（8 家）" if y == 26 else "—")
    inp(f"cons_eps{y}", f"共識 FY20{y} EPS（MarketScreener）", "NT$", None, ep, None, "Interested-party", MSV, "stockanalysis FY2026 41.45（8 家，區間 37.24–46.54）" if y == 26 else "—")
for y, ep in ((26, 41.57), (27, 69.10), (28, 95.07)):
    inp(f"fs_eps{y}", f"FactSet 中位數 FY20{y} EPS（2026-09）", "NT$", None, ep, None, "Interested-party", MW10 + "（理財周刊轉引）", "理財周刊 2026-09-23：2027 年 67.32" if y == 27 else "—")
inp("fb_eps27", "外資 FY2027 EPS（2026-05-13，目標價 1,310）", "NT$", None, 65.39, None, "Interested-party", TNFB, "券商名未載明")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"emc_ccl{y}", f"台光電模型：每 GW 高速 CCL 金額 20{y}（合計）", "US$M/GW", None, EMC["ccl"][0][j], None, "Derived", EMC["ccl"][1], "唯讀台光電成品（CCL 口徑；只在 Recon 對照）" if y == 26 else "同上")
    inp(f"vg_pgw{y}", f"勝宏模型：每 GW AI 高速 PCB 金額 20{y}（合計）", "US$M/GW", None, VG["pgw"][0][j], None, "Derived", VG["pgw"][1], "唯讀勝宏成品（Recon 用）" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28)):
    inp(f"emc_pg{y}", f"台光電模型：每 GW 台光電 AI 相關營收 20{y}", "US$M/GW", None, EMC["emcpg"][0][j], None, "Derived", EMC["emcpg"][1], "唯讀台光電成品")
    inp(f"vg_pge{y}", f"勝宏模型：每 GW 勝宏 AI 相關營收 20{y}", "US$M/GW", None, VG["pge"][0][j], None, "Derived", VG["pge"][1], "唯讀勝宏成品")
inp("vg_sh26", "勝宏模型：勝宏有效份額 2026", "%", None, VG["sh"][0][0], None, "Derived", VG["sh"][1], "唯讀勝宏成品")

sec("I. 價格與估值")
inp("px", "股價（2026-10-22 收盤，臺灣證交所）", "NT$", None, 1115, None, "Interested-party", "stockanalysis（網址見 Sources 頁）：10-22 收盤 1,115（−6.69%）、前收 1,195", "nstock、聚財網 10-22：1,115；10-23 收盤：未找到")
inp("pe_ttm", "近 12 月 P/E（stockanalysis，10-22）", "x", None, 39.79, None, "Interested-party", SA, "近 12 月 EPS 28.02")
inp("fpe", "前瞻 P/E（stockanalysis，10-22）", "x", None, 19.57, None, "Interested-party", SA, "口徑：頁面未明示（約未來 12 月）")
inp("cons_feps", "共識前瞻 12 月 EPS（現價 ÷ 前瞻 P/E）", "NT$", None, "=px/fpe", None, "Derived", "stockanalysis 前瞻 P/E 19.57（2026-10-22）", "共識前瞻 EPS 的直接數字：未找到")
inp("cons_tp", "市場共識目標價（賣方平均）", "NT$", None, 1554, None, "Interested-party", SAF + "：9 位分析師（S&P Global）平均 1,554、中位數 1,610、區間 850–1,955（頁面時間 2026-09-04）", "外資 1,310（technews 2026-05-13）")
inp("nim_avg", "十年平均淨利率替代值（2016–2020 營收與淨利未找到；依工作單以情境最後一年 × 0.8）", "%", None, 0, None, "Assumed",
    "工作單 2026-10-25：找不到十年平均時用最後一年 × 0.8；本值＝情境 C FY2029 淨利率 × 0.8（公式於建置時連結）", "參考：FY2021–25 五年平均 13.4%（stockanalysis：11.0%、13.9%、11.7%、14.4%、16.0%）")

sec("J. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期收斂基準（情境 B 的 FY2032 營收年增；FY2030 起資本支出率穩態更新用；v0.3 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.3 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（情境 B FY2029 與十年平均替代值的中點）", "%", None, 0, None, "Assumed", "PL 頁情境 B FY2029、In 頁 nim_avg（十年平均未找到）", "—")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝十年平均替代值 nim_avg）", "%", None, "=nim_avg", None, "Assumed", "In 頁 nim_avg（十年平均未找到，用情境 C FY2029 × 0.8）", "—")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

# ---------------- v0.3（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0） ----------------
SA_BS = "stockanalysis 資產負債表（百萬新台幣；https://stockanalysis.com/quote/tpe/2368/financials/balance-sheet/；2026-11-05 讀取）"
SA_CF = "stockanalysis 現金流量表（年度，百萬新台幣；https://stockanalysis.com/quote/tpe/2368/financials/cash-flow-statement/；2026-11-05 讀取）"
SA_IS = "stockanalysis 損益表（年度，百萬新台幣；https://stockanalysis.com/quote/tpe/2368/financials/；2026-11-05 讀取）"
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定，取代 Damodaran 表）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", amt="NT$B", shu="十億股", ccy="NT$",
        rf=(0.0198, "Trading Economics 台灣 10 年期公債殖利率 2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）", "Investing.com 台灣 10 年期公債 2026-10-21 2.034%（https://www.investing.com/rates-bonds/taiwan-10-year-bond-yield-historical-data）", "無風險利率（台灣 10 年期公債殖利率，2026-11-04）"),
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取；同 nvidia/ v0.3.2）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」rf＝美國 10 年期＋CRP、g＝MIN(3%, 5%)"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：TW PCB／載板／CCL 同業 10 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 台灣加權指數 ^TWII 迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.3.1 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0078, "Interested-party", "Damodaran Country Risk Premium 表（2026 年 1 月更新）：Taiwan（Moody's Aa3）CRP 0.78%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋CRP，不設股權成本下限；Damodaran 2026-07 更新檔未取得，沿用 2026-01 表"),
        kd=("=rf+0.005", "Assumed", "台灣 10 年期公債＋信用利差 0.5%（Assumed；銀行借款與無擔保可轉債為主，利息費用未取得）", "負債占資本很小，對 WACC 影響很小"),
        tax_w=("=1-nir_f", "Derived", "＝1 − In 頁 nir_f（淨利 ÷ 稅前，與 PL 推導區塊同一口徑）", "https://stockanalysis.com/quote/tpe/2368/financials：FY2025 淨利 9,607 ÷ 營業利益 14,043；營所稅 20%。NOPAT 各年同用本值"),
        debt=("=5.743993+0+7.203198+0+0.229556", "Verified", MOPS_BS + "：短期借款 5,743,993＋應付短期票券 0＋長期借款 7,203,198＋應付公司債 0（114 年底 8,126,234 已於 2026 年轉換）＋一年內到期長期借款 229,556 千元（金像電 115 年第三季合併財務報告（勤業眾信 2026-11-10 核閱；公開資訊觀測站）資產負債表 2322）", "債務就是債務：一年內到期長期負債計入借款（主 session 2026-11-15 工程口徑）；2026-06-30：6,575＋229.15＋6,681"),
        lease=("=0.054894+0.482247", "Verified", MOPS_BS + "：租賃負債 流動 54,894＋非流動 482,247", FB_BS + "：55＋482"),
        cash=("=22.998984+0.001634+0.044876", "Verified", MOPS_BS + "：現金及約當現金 22,998,984＋FVTPL 流動 1,634＋攤銷後成本流動 44,876", FB_BS + "：22,999＋2＋45"),
        inv=("=0.26004+0.0533", "Verified", MOPS_BS + "：FVTPL 非流動 260,040＋攤銷後成本非流動 53,300", "2026-06-30：281.18；Sens：不計"),
        mi=(0.0, "Verified", MOPS_BS + "：無非控制權益", "—"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPS_BS + "（總資產 111,105,361、總負債 57,694,798、母公司權益 53,410,563 千元）",
                  div=(0, "Verified", "wantgoo 除權息表（https://www.wantgoo.com/stock/2368/dividend-policy/ex-dividend；2026-11-05 讀取）：2026 年現金股利 9.803 元已於 2026-07-22 發放，早於資產負債表日 2026-09-30（已反映在 9-30 現金），stub 期無待發放股利",
                       "2026-09-30～12-31 無其他已宣告股利或買回（v0.3.4 資產負債表日 06-30 時扣 50.18 億）")),
        dps=("=5.11311/sh_v", "Derived", "金像電 115 年第三季合併財務報告（勤業眾信 2026-11-10 核閱；公開資訊觀測站）附註二三(三)：2026 年發放 FY2025 現金股利 5,113,110 千元（每股 9.803 元，以除息時股數計）÷ 評價用股數 ≈ 每股 9.70 元；v0.3.7 以前取前一年度的 2,920 百萬元", "評價日 2026-12-31 到目標時點 2027-12-31 之間假設配發一年、金額與上次相同（Assumed）"),
        sh=("=sh_h2", "Derived", "＝In 頁 sh_h2（2026-09-30 流通股數：股本＋預收股本 − 庫藏股）", "MOPS 115/09/30"),
        fc_da=(0.02, "=AVERAGE(0.94098/30.044,1.051/38.952,1.284/60.004)", 0.032, "Derived", SA_CF + "：折舊攤銷 940.98／1,051／1,284 ÷ 營收 30,044／38,952／60,004（FY2023–25）＝3.1%／2.7%／2.1%，平均 2.7%", "本模型 PL 沒有逐年資本支出／折舊列（「平均產值產能指數」不是資本支出），DCF 維持占營收比例（tools/fcff_dcf.py v2 未給 da／cx）"),
        fc_cx=(0.05, "=AVERAGE(1.623/30.044,5.131/38.952,6.733/60.004)", 0.14, "Derived", SA_CF + "：資本支出 1,623／5,131／6,733 ÷ 營收（同上）＝5.4%／13.2%／11.2%，平均 9.9%", "泰國、平鎮擴產；Sens 高 14%"),
        fc_cx_ss=("=fc_da_ss*(1+g_tv)+0.005", "Assumed", "長期穩態（FY2032）：折舊 ×（1＋g）＋0.5pt（維持性投資略多於折舊）", "FY2029 起由近期比例線性收斂"),
        fc_wc=(0.20, "=AVERAGE((10.844+5.97+0.46567-6.021-2.12-1.404)/30.044,(13.912+7.9+0.98575-8.268-3.131-1.998)/38.952,(27.412+9.747+1.14091-11.029-5.128-3.372)/60.004)", 0.44, "Derived", SA_BS + "：近三年（FY2023–25 年底）營運資金 ÷ 營收平均；營運資金＝應收＋存貨＋其他應收與其他流動資產 − 應付 − 應計費用 − 其他流動負債＝25.7%／24.1%／31.3%", "Sens 高 44%＝只計應收＋存貨 − 應付（FY2025 43.5%）；低 20%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β：自算 TW PCB／載板／CCL 同業中位數，Blume 調整（0.67β＋0.33）", "x", None, 1.683, None, "Derived",
    BETA_SRC + "：TW PCB／載板／CCL 同業 10 家（3037 8046 3189 2383 6274 2368 2313 3044 4958 6213），對 台灣加權指數 ^TWII 迴歸、Hamada 去槓桿、現金修正後中位數 2.02；Blume 調整 0.67 × 2.02＋0.33＝1.683",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。v0.3.1 起 Sens 低／高＝β_u ∓ beta_du（取代中位數 × 0.8 再 Blume／Blume 前中位數）")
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
def alias(new, base, suf, years=(27, 28, 29), sep="_"):
    for y in years:
        wb.defined_names[f"{new}_{y}"] = DefinedName(f"{new}_{y}", attr_text=wb.defined_names[f"{base}{sep}{y}{suf}"].attr_text)
for nm, base, suf in (("RLO", "rel", "_lo"), ("RHI", "rel", "_hi"), ("PPLO", "pp", "_lo"), ("PPHI", "pp", "_hi"), ("CAPLO", "cx", "_lo"), ("CAPHI", "cx", "_hi"),
                      ("GULO", "gmu", "_lo"), ("GUHI", "gmu", "_hi")):
    alias(nm, base, suf)
for nm, suf in (("GNLO", "_lo"), ("GNHI", "_hi")):
    for y in (27, 28, 29):
        wb.defined_names[f"{nm}{y}"] = DefinedName(f"{nm}{y}", attr_text=wb.defined_names[f"g_nai{y}{suf}"].attr_text)

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣；股數為十億股）。藍字＝輸入；黑字＝公式。實績取自金像電財報與月營收公告（經 stockanalysis、優分析、technews 轉述）"
Q["A2"] = ("FY2026 錨點＝1–3Q26 財報實績（公開資訊觀測站 2026-11-10 公告的 1–9 月累計）＋4Q26 假設（營收季增、毛利率、營業費用率、營業外）。3Q26 欄＝公開資訊觀測站單季損益（t164sb04），1H26 毛利、營業利益、稅前＝1–9 月累計 − 3Q26（營收、淨利、EPS 為 1H26 財報原值）；"
           "1H26＋3Q26＝財報累計。3Q26 法說：未取得")
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（財報）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1", "來源2／說明"])
S1 = "FY2025：stockanalysis 年度損益（營收 600.04 億、毛利 196.83 億、營業利益 140.43 億、淨利 96.07 億）；1H26：優分析 2026-08-11（營收 435.92 億、毛利率 34.72%、淨利 82.67 億、EPS 16.14）"
S2 = "FY2025：優分析 2026-03-10（營收 600.04 億、毛利率 32.8%、淨利 96.07 億、EPS 19.47）；經濟日報 2026-03-11（淨利 96.06 億）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
qrow(4, "營收", {"B": 60.004, "C": "=ytd_rev-D4", "D": "=q3_rev", "E": "=D4*(1+q4g)"}, tag="Verified／Assumed（4Q 季增）", s2="3Q26 單季 295.67 億（MOPS t164sb04）；1H26＝1–9 月累計 731.59 億 − 3Q26＝435.92 億（同優分析）；7–9 月月營收合計 297.19 億")
qrow(5, "毛利", {"B": 19.683, "C": "=ytd_gp-D5", "D": "=q3_gp", "E": "=E4*q_gm"}, tag="Verified／Assumed（4Q）", s2="3Q26 單季 114.43 億（38.70%，MOPS t164sb04）；1H26＝1–9 月累計 265.78 億 − 3Q26（舊推算 1Q26 67.22＋2Q26 × 34.65%＝151.35 億）")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="1H26 34.72%（優分析）；FY2025 32.8%")
qrow(7, "營業費用", {"B": "=B5-B8", "C": "=C5-C8", "D": "=D5-D8", "E": "=E4*q_opx"}, tag="Derived／Assumed（4Q）", s2="毛利 − 營業利益")
qrow(8, "營業利益（毛利 − 營業費用）", {"B": 14.043, "C": "=ytd_oi-D8", "D": "=q3_oi", "E": "=E5-E7"}, tag="Verified／Derived（4Q）",
     s2="3Q26 單季 87.53 億（MOPS）；1H26＝1–9 月累計 203.55 億 − 3Q26（1Q26 51.85 億，stockanalysis）")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(10, "營業外淨額", {"B": "=B11-B8", "C": "=C11-C8", "D": "=D11-D8", "E": "=q_nop"}, tag="Derived／Assumed（4Q）", s1="稅前 − 營業利益", s2="1–3Q26 累計：稅前 199.02 − 營業利益 203.55＝−4.53 億")
qrow(11, "稅前利益", {"B": "=60.004*0.2362", "C": "=ytd_pbt-D11", "D": "=q3_pbt", "E": "=E8+E10"}, tag="Verified／Derived（4Q）",
     s1="FY2025＝營收 × 稅前淨利率 23.62%（stockanalysis）；3Q26 單季 85.15 億（MOPS）；1H26＝1–9 月累計 199.02 億 − 3Q26", s2="v0.3.4 的 1H26 稅前為推算（1Q26 營收 × 26.34%＋2Q26 淨利 ÷ q_nir＝120.71 億），v0.3.5 改由財報相減")
Q["F10"] = "=SUM(C10:E10)"; Q["F11"] = "=SUM(C11:E11)"
qrow(12, "歸屬母公司淨利", {"B": 9.607, "C": "=ytd_ni-D12", "D": "=q3_ni", "E": "=E11*q_nir"}, tag="Verified／Derived（4Q）", s2="FY2025 96.07 億（年增 71%）；1H26 82.67 億（2Q26 47.83 億）；3Q26 單季 63.86 億（MOPS）")
qrow(13, "淨利 ÷ 營業利益", {c: f"={c}12/{c}8" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(14, "股數（十億股；加權）", {"B": "=9.607/19.47", "C": "=sh_1h", "D": "=q3_ni/12.18", "E": "=sh_h2"}, ann="=(3*sh_9m+sh_h2)/4", tag="Derived", s2="淨利 ÷ EPS；3Q26＝淨利 ÷ MOPS 基本 EPS 12.18；4Q26＝2026-09-30 流通股數；FY2026＝（3 × 1–3Q＋4Q）÷ 4")
qrow(15, "EPS", {c: f"={c}12/{c}14" for c in "BCDE"}, fmt="0.00", ann="=F12/F14", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(16, "  公司揭露 EPS", {"B": 19.47, "C": 16.14, "D": 12.18}, fmt="0.00", ann="", tag="Verified", s2="FY2025 19.47（stockanalysis 列 19.00，口徑未載明）；1H26 16.14；3Q26 12.18（MOPS t164sb04；鉅亨報 12.24）；1–3Q26 28.41（公開資訊觀測站）")
qrow(17, "AI 相關營收（FY2025＝營收 × AI 占比；FY2026＝營收 − 非 AI）", {"B": "=B4*ai_25"}, ann="=F4-F18", tag="Interested-party／Derived", s1="AI 占比（In 頁 D 節）", s2="各季 AI 營收金額未揭露：未找到")
qrow(18, "非 AI 營收（FY2026＝FY2025 ×（1＋g_nai26））", {"B": "=B4-B17"}, ann="=B18*(1+g_nai26)", tag="Derived／Assumed", s1="—", s2="一般伺服器、網通、筆電、其他")
Q.cell(23, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
Q.cell(24, 1, "FY2026 營收年增"); Q["B24"] = "=F4/B4-1"
Q.cell(25, 1, "FY2026 AI 相關 ÷ 營收"); Q["B25"] = "=F17/F4"
Q.cell(26, 1, "FY2026 營業費用 ÷ 營收"); Q["B26"] = "=F7/F4"
Q.cell(27, 1, "FY2026 營收 ÷ 共識（MarketScreener）− 1"); Q["B27"] = "=F4/cons_rev26-1"
Q.cell(28, 1, "FY2026 EPS ÷ 共識（MarketScreener）− 1"); Q["B28"] = "=F15/cons_eps26-1"
Q.cell(29, 1, "4Q26 年化營收 ÷ FY2026 營收"); Q["B29"] = "=E4*4/F4"
Q.cell(30, 1, "核對（應為 0）：1H26＋3Q26 淨利 − 1–3Q26 財報累計"); Q["B30"] = "=C12+D12-ytd_ni"; Q["B30"].number_format = "0.000"
Q.cell(31, 1, "1–3Q26 EPS（模型股數）− 公司揭露 28.41"); Q["B31"] = "=(C12+D12)/sh_9m-ytd_eps"; Q["B31"].number_format = "0.00"
Q.cell(32, 1, "10 月營收 99.13 億 × 3 ÷ 4Q26 模型營收 − 1（參考；TechNews 2026-11-06）"); Q["B32"] = "=9.913*3/E4-1"; Q["B32"].number_format = "0.0%"
for rr in range(24, 29): Q[f"B{rr}"].number_format = "0.0%"
Q["B29"].number_format = "0.00"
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
# 情境與行業一致：A＝份額、價格、AI 毛利率改善取高值；B＝基準；C＝取低值（產能、非 AI 各情境相同）
SCN_P = {"A": dict(rel="RHI", pp="PPHI", gmu="GUHI"), "B": dict(), "C": dict(rel="RLO", pp="PPLO", gmu="GULO")}
DEFP = dict(scn="B", pgwf="pgwf", wmid="w_mid", rel="rel", pp="pp", cx="cx", mf="1", gn="g_nai", d="d_ai", gmu="gmu", opxa="0", phi="phi", nir="nir_f")
YH = ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # v0.3.4 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的 AI IT 資本支出 × wta（＝另一側讀數比值）；情境 A 不縮放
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
    sec_("A. AI 部署與每 GW AI 高速 PCB 金額（需求面；D 欄＝FY2026 校準年；每 GW 金額取自勝宏模型）")
    row("itc", "AI IT 資本支出 × 情境顆數係數", "US$B", {c_(y): f"=itc_{y % 100}*{umx(y, s)}" + ("" if y == 2026 else f"*{P['mf'][y] if isinstance(P['mf'], dict) else P['mf']}") for y in BU})   # v0.13：mf 可為年別 dict（Wattonomics 錨定）
    row("itpg", "每 GW IT 資本支出", "US$B", {"D": "=itpg_gb*(1-vr26)+itpg_vr*vr26", **{c_(y): "=itpg_vr" for y in BU[1:]}})
    row("gw", "部署 GW（IT 電力）", "GW", {c_(y): f"={c_(y)}{R['itc']}/{c_(y)}{R['itpg']}" for y in BU}, fmt="0.0")
    for k, lab, nm, w in (("vcmp", "每 GW PCB：加速器卡／運算板", "cmp", ""), ("vsw", "每 GW PCB：交換器板", "sw", ""),
                          ("vmid", "每 GW PCB：中板／背板／其他 × 金像電參與係數", "mid", f"*{P['wmid']}")):
        row(k, lab, "US$M/GW", {"D": f"=vg_{nm}26{w}", **{c_(y): f"=(vg_{nm}26+(vg_{nm}{y % 100}-vg_{nm}26)*{P['pgwf']}){w}" for y in BU[1:]}}, fmt="#,##0")
    row("pgw", "每 GW 金像電可參與 AI 高速 PCB 金額（三項合計）", "US$M/GW", {c_(y): f"={c_(y)}{R['vcmp']}+{c_(y)}{R['vsw']}+{c_(y)}{R['vmid']}" for y in BU}, fmt="#,##0")
    row("mku", "可參與 AI 高速 PCB 市場（美元；不含價格指數）", "US$B", {c_(y): f"={c_(y)}{R['gw']}*{c_(y)}{R['pgw']}/1000" for y in BU})
    row("mkn", "可參與 AI 高速 PCB 市場（新台幣）", "NT$B", {c_(y): f"={c_(y)}{R['mku']}*fx" for y in BU}, fmt="#,##0.0")
    row("pp", "PCB 價格指數（FY2026＝1）", "x", {"D": "=1", **{c_(y): f"={P['pp']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh0", "金像電有效份額（FY2026 校準）＝ AI 相關營收 ÷ 可參與市場", "%", {"D": f"=a26_ai/D{R['mkn']}"}, fmt="0.0%",
        note="Derived：分子為 FY2026 錨點營收 − 非 AI；分母為本模型的可參與市場（含 ASIC）")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh", "金像電有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("aid", "AI 相關營收（需求面）＝ 市場 × 份額 × 價格指數", "NT$B", {c_(y): f"={c_(y)}{R['mkn']}*{c_(y)}{R['sh']}*{c_(y)}{R['pp']}" for y in BU}, fmt="#,##0.0")
    sec_("B. 產能上限（全產全銷）與營收")
    row("cx", "平均產值產能指數（FY2026 營收＝1）", "x", {"D": "=1", **{c_(y): f"={P['cx']}_{y % 100}" for y in BU[1:]}}, fmt="0.00",
        note="FY2026 校準：公司稱產能吃緊、產線滿載，FY2026 營收視為產能（Derived）")
    row("rcap", "產能上限營收 ＝ FY2026 營收 × 產能指數 × 價格指數", "NT$B", {c_(y): f"=a26_rev*{c_(y)}{R['cx']}*{c_(y)}{R['pp']}" for y in BU}, fmt="#,##0.0")
    row("nai", "非 AI 營收", "NT$B", {"C": "=a25_nai", "D": "=a26_nai", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gn']}{y % 100})" for y in BU[1:]}}, fmt="#,##0.0")
    row("ai", "AI 相關營收 ＝ MIN（需求面、產能上限 − 非 AI）", "NT$B", {"C": "=a25_ai", "D": f"=D{R['aid']}",
        **{c_(y): f"=MIN({c_(y)}{R['aid']},{c_(y)}{R['rcap']}-{c_(y)}{R['nai']})" for y in BU[1:]}}, fmt="#,##0.0", note="產能不足時，非 AI 照成長率出貨、AI 取剩餘產能（Assumed）")
    row("bind", "產能是否受限", "", {c_(y): f'=IF({c_(y)}{R["aid"]}>{c_(y)}{R["rcap"]}-{c_(y)}{R["nai"]}+0.0001,"受限","未受限")' for y in BU[1:]}, fmt="General")
    row("rev", "營收", "NT$B", {c_(y): f"={c_(y)}{R['ai']}+{c_(y)}{R['nai']}" for y in FYS}, fmt="#,##0.0")
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("aisrv", "  伺服器：AI（加速器卡、運算板、中板背板）", "NT$B", {c_(y): f"={c_(y)}{R['ai']}*({c_(y)}{R['vcmp']}+{c_(y)}{R['vmid']})/{c_(y)}{R['pgw']}" for y in BU}, fmt="#,##0.0", note="AI 相關依每 GW 金額組成拆分")
    row("ainet", "  網通：AI（交換器板）", "NT$B", {c_(y): f"={c_(y)}{R['ai']}*{c_(y)}{R['vsw']}/{c_(y)}{R['pgw']}" for y in BU}, fmt="#,##0.0")
    row("nsrv", "  伺服器：一般型", "NT$B", {"D": f"=srv26*D{R['rev']}-D{R['aisrv']}", **{c_(y): f"={c_(y)}{R['nai']}*$D{r}/$D{R['nai']}" for y in BU[1:]}}, fmt="#,##0.0", note="FY2026＝伺服器占比 × 營收 − AI；之後占非 AI 比例固定")
    row("nnet", "  網通：非 AI", "NT$B", {"D": f"=net26*D{R['rev']}-D{R['ainet']}", **{c_(y): f"={c_(y)}{R['nai']}*$D{r}/$D{R['nai']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("srvs", "伺服器營收（一般型＋AI）", "NT$B", {"C": f"=srv25*C{R['rev']}", **{c_(y): f"={c_(y)}{R['aisrv']}+{c_(y)}{R['nsrv']}" for y in BU}}, fmt="#,##0.0", note="公司應用別：伺服器")
    row("nets", "網通營收", "NT$B", {"C": f"=net25*C{R['rev']}", **{c_(y): f"={c_(y)}{R['ainet']}+{c_(y)}{R['nnet']}" for y in BU}}, fmt="#,##0.0", note="公司應用別：網通")
    row("nbo", "筆電與其他營收（＝營收 − 伺服器 − 網通）", "NT$B", {c_(y): f"={c_(y)}{R['rev']}-{c_(y)}{R['srvs']}-{c_(y)}{R['nets']}" for y in FYS}, fmt="#,##0.0", note="公司應用別：筆電、其他")
    row("segchk", "檢查：分部合計 − 合併營收；非 AI 拆分 − 非 AI", "NT$B", {"C": f"=C{R['srvs']}+C{R['nets']}+C{R['nbo']}-C{R['rev']}", **{c_(y): f"=ROUND({c_(y)}{R['nsrv']}+{c_(y)}{R['nnet']}+{c_(y)}{R['nbo']}-{c_(y)}{R['nai']},9)" for y in BU}}, fmt="0.000")
    row("aish", "AI 相關 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['ai']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("util", "需求面 ÷ 產能上限（AI 需求面＋非 AI）", "%", {c_(y): f"=({c_(y)}{R['aid']}+{c_(y)}{R['nai']})/{c_(y)}{R['rcap']}" for y in BU}, fmt="0.0%",
        note="大於 100%＝需求超過產能（營收由產能決定）")
    row("pgwe", "每 GW 金像電 AI 相關營收", "US$M/GW", {c_(y): f"={c_(y)}{R['ai']}/fx/{c_(y)}{R['gw']}*1000" for y in BU}, fmt="#,##0")
    sec_("C. 損益")
    row("gmn", "其他營收毛利率 ＝ 錨點毛利率 − 差距 × AI 占比（FY2026 校準）", "%", {"D": f"=a26_gp/D{R['rev']}-{P['d']}*D{R['aish']}"}, fmt="0.0%",
        note="Derived：讓 FY2026 毛利率等於錨點；AI 相關毛利率＝其他＋差距")
    row("gma", "AI 相關毛利率 ＝ 1 −（1 − 校準值）÷ 價格指數 ＋ 額外改善", "%", {"D": f"=D{R['gmn']}+{P['d']}", **{c_(y): f"=1-(1-$D${R['gmn'] + 1})/{c_(y)}{R['pp']}+{P['gmu']}_{y % 100}" for y in BU[1:]}}, fmt="0.0%",
        note="Derived：同規格成本不變，價格升降全部落在毛利；額外改善為新廠爬坡完成與組合（Assumed）")
    row("gp", "毛利", "NT$B", {"C": "=a25_gp", "D": "=a26_gp", **{c_(y): f"={c_(y)}{R['ai']}*{c_(y)}{R['gma']}+{c_(y)}{R['nai']}*$D${R['gmn']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("gm", "毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("opb", "營業費用（基準路徑）", "NT$B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,{P['phi']}*{c_(y)}{R['g']}))" for y in BU[1:]}}, fmt="#,##0.0")
    row("opx", "營業費用", "NT$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("oi", "營業利益", "NT$B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS}, fmt="#,##0.0")
    row("oim", "營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("nop", "營業外淨額", "NT$B", {c_(y): "=nop_f" for y in BU[1:]}, fmt="#,##0.0", note="FY2025、FY2026 含在淨利錨點內")
    row("ni", "歸屬母公司淨利", "NT$B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"=({c_(y)}{R['oi']}+{c_(y)}{R['nop']})*{P['nir']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("nioi", "淨利 ÷ 營業利益", "%", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['oi']}" for y in FYS}, fmt="0.0%")
    row("sh_", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", "E": "=sh_h2*(1+sh_g)", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in (2028, 2029)}}, fmt="0.0000",
        note="FY2027 起＝期末股數 ×（1＋sh_g）（FY2026 為加權）")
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
PL["A1"] = "PL — 金像電損益（十億新台幣；EPS 新台幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1–3Q26 財報＋4Q26 假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。顆數係數從 CY2028 開始；份額、價格、AI 毛利率改善從 FY2027 起依情境取高／基準／低值"
PL["A2"] = "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 J 節），非驅動因子推導"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A（順利）：顆數基準（tsmc 係數 A＝1.0）；份額、價格、AI 毛利率改善取高值",
         "B": f"情境 B（平平）：tsmc 係數 B（CY2028 ×{SIL.base('um28_B'):.2f}、CY2029 ×{SIL.base('um29_B'):.2f}）；公司特有變數取基準",
         "C": "情境 C（不如預期）：tsmc 係數 C（CY2028–29 ×0.6）；份額、價格、AI 毛利率改善取低值"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **SCN_P[s])
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目"] + YH[1:])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("ai", "  AI 相關營收（AI 伺服器主板、800G 交換器）", "NT$B", "#,##0.0"),
        ("nai", "  非 AI 營收", "NT$B", "#,##0.0"), ("util", "  需求面 ÷ 產能上限", "%", "0.0%"), ("gm", "毛利率", "%", "0.0%"), ("oim", "營業利益率", "%", "0.0%"),
        ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("nim", "  淨利率", "%", "0.0%"), ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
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
IN.cell(INROW["nim_avg"], 5, f"=PL!G{SUMR[('C', 'nim')]}*0.8")
for k in ("fade_mA", "fade_mB", "nim_avg"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（NT$B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  情境 B：AI 相關差（NT$B）", f"D{PB['B']['ai']}-a26_ai"),
               ("  情境 B：毛利差（NT$B）", f"D{PB['B']['gma']}*D{PB['B']['ai']}+D{PB['B']['gmn']}*D{PB['B']['nai']}-a26_gp"),
               ("  情境 B：產能上限 − 營收（NT$B；FY2026 校準恆等）", f"D{PB['B']['rcap']}-D{PB['B']['rev']}")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13

# ---------------- Units：每 GW PCB 金額（取自勝宏模型）與金像電份額 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 每 GW AI 高速 PCB 金額（口徑與勝宏模型一致，唯讀 victory_giant/dist；本專案權威在勝宏模型）、金像電參與係數、份額與產能。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）"
B_ = PB["B"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("gw", "部署 GW（情境 B）", "GW", lambda y: f"=PL!{FC[y]}{B_['gw']}", "0.0", "AI IT 資本支出 × 顆數係數 B ÷ 每 GW IT 資本支出"),
        ("vgp", "勝宏模型：每 GW AI 高速 PCB 金額（合計）", "US$M/GW", lambda y: f"=vg_pgw{y % 100}", "#,##0", "唯讀 victory_giant/dist（口徑來源）"),
        ("vcmp", "每 GW PCB：加速器卡／運算板", "US$M/GW", lambda y: f"=PL!{FC[y]}{B_['vcmp']}", "#,##0", "勝宏模型值；成長倍率 pgwf＝1 時相同"),
        ("vsw", "每 GW PCB：交換器板", "US$M/GW", lambda y: f"=PL!{FC[y]}{B_['vsw']}", "#,##0", "同上"),
        ("vmid", "每 GW PCB：中板／背板／其他 × 參與係數", "US$M/GW", lambda y: f"=PL!{FC[y]}{B_['vmid']}", "#,##0", "參與係數 w_mid（Assumed）"),
        ("pgw", "每 GW 金像電可參與 AI 高速 PCB 金額（不含價格指數）", "US$M/GW", lambda y: f"=PL!{FC[y]}{B_['pgw']}", "#,##0", ""),
        ("prk", "每架等值可參與金額（以 VR200 每 GW 架數換算）", "US$K/架", lambda y: f"=PL!{FC[y]}{B_['pgw']}*1000/racks_vr", "#,##0.0", ""),
        ("pcr", "每 GW 可參與 PCB 金額 ÷ 台光電模型每 GW CCL 金額", "x", lambda y: f"=PL!{FC[y]}{B_['pgw']}/emc_ccl{y % 100}", "0.00", "見 Recon B 節"),
        ("mku", "可參與 AI 高速 PCB 市場（含價格指數）", "US$B", lambda y: f"=PL!{FC[y]}{B_['mku']}*PL!{FC[y]}{B_['pp']}", "#,##0.0", "含 ASIC 部署（假設每 GW 金額相同）"),
        ("sh", "金像電有效份額", "%", lambda y: f"=PL!{FC[y]}{B_['sh']}", "0.0%", "FY2026 以錨點 AI 相關營收校準"),
        ("aid", "金像電 AI 相關營收（需求面）", "US$B", lambda y: f"=PL!{FC[y]}{B_['aid']}/fx", "#,##0.00", ""),
        ("ai", "金像電 AI 相關營收（實際＝MIN 需求面、產能）", "US$B", lambda y: f"=PL!{FC[y]}{B_['ai']}/fx", "#,##0.00", ""),
        ("pgwe", "每 GW 金像電 AI 相關營收", "US$M/GW", lambda y: f"=PL!{FC[y]}{B_['pgwe']}", "#,##0", "對照勝宏、台光電（Recon）"),
        ("cx", "平均產值產能指數（FY2026＝1）", "x", lambda y: f"=PL!{FC[y]}{B_['cx']}", "0.00", "公司擴產計畫（Assumed）"),
        ("rcap", "產能上限營收（含價格指數）", "NT$B", lambda y: f"=PL!{FC[y]}{B_['rcap']}", "#,##0.0", "FY2026 校準"),
        ("util", "需求面 ÷ 產能上限", "%", lambda y: f"=PL!{FC[y]}{B_['util']}", "0.0%", "大於 100%＝產能受限"),
        ("oth", "其他廠商（健鼎、TTM、勝宏、沪电、華通等）＝ 可參與市場 − 金像電", "US$B", lambda y: f"=PL!{FC[y]}{B_['mku']}*PL!{FC[y]}{B_['pp']}-PL!{FC[y]}{B_['ai']}/fx", "#,##0.0", "產能受限時，未滿足需求計入其他廠商")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：每 GW 金額的絕對水準只影響 FY2026 校準出的份額（金額高 → 份額低），不影響營收；影響營收的是金額成長（勝宏模型世代指數 × pgwf）、參與係數與份額相對值。產能受限的年度，營收由產值產能指數決定；擴產趕上需求後，份額與每 GW 金額重新成為主要變數。").font = BOLD
UNOTE = ur
UN.column_dimensions["A"].width = 66; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考。本版未做先驗，無 Andy 合理 P/E 對照"
V["A2"] = "循環位置：金像電不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照勝宏、台光電；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-10-22 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "0.00"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（stockanalysis，10-22）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（stockanalysis，10-22）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 三情境差異只來自份額、價格、AI 毛利率改善（顆數係數從 CY2028 開始）"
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
# 十年 P/E：自算＝digrin 12 月未調整收盤 ÷ 年度 EPS（2016–2020 聚財網；2021–2025 stockanalysis／公司）；MarketScreener 年度 P/E（2021–2025）只作核對
PX_DEC = [10.40, 10.60, 13.10, 16.65, 50.50, 76.0, 86.80, 218.0, 241.50, 687.0]
EPS_Y = [0.26, -0.50, 0.42, 0.24, 3.82, 5.98, 8.78, 7.25, 11.54, 19.47]
PE_SELF = [None if e <= 0 else f"={p}/{e}" for p, e in zip(PX_DEC, EPS_Y)]
PE_MS = [None] * 5 + [14.1, 9.89, 30.1, 20.9, 35.3]
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "自算（digrin 12 月未調整收盤 ÷ 年度 EPS）", "vals": PE_SELF, "tag": "Derived（EPS：2016–2020 聚財網、2021–2025 stockanalysis／公司；2017 年 EPS −0.50 為虧損，P/E 無意義，留空；9 年）"},
    {"label": "MarketScreener（年度 P/E）", "vals": PE_MS, "tag": "Interested-party（資料商；只有 2021–2025，只作核對，不採用）", "use": False}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。採用自算（9 年；2017 年虧損留空）；MarketScreener 只有 2021–2025，與自算同量級，只作核對；HiStock 12 月 P/E 2021–2025：16.7、9.5、31.6、21.6、43.2。2016–2019 年 EPS 低於 0.5 元，P/E 被低獲利放大（2019 年 69x），十年分布偏高。")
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
    """c＝情境欄；r、g 可替換（Sens 用）。基準日 2026 年底，t＝1 對 FY2027。負值取 0（股東有限責任）。"""
    cf = lambda y: f"Val!{c}{EPSR[y]}*(1-{reinv})"
    pv = "+".join(f"{cf(y)}/(1+{r})^{t}" for t, y in enumerate(YRS6, 1))
    return f"MAX(0,{pv}+{cf(2032)}*(1+{g})/({r}-{g})/(1+{r})^6)"
tset(22, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=MAX(0,SUMPRODUCT({c}16:{c}21,1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}21*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6)" for c in "BCD"], "0.00",
     "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底；負值取 0（Andy 12:22）")
tset(23, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}22*(1+tp_r)" for c in "BCD"], "0.00")
tset(24, "dcftp", "DCF 目標價（情境加權）", ["=tp_wA*B23+tp_wB*C23+tp_wC*D23", None, None], "0.00", "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁")
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E；非 A 股公司，同業不放 A 股）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
PEERS = [("健鼎（Tripod Technology）", "3044.TW", 13.96, "2026-09-10"), ("華通（Compeq）", "2313.TW", 20.76, "2026-08-20"),
         ("臻鼎-KY（Zhen Ding）", "4958.TW", 25.13, "2026-08-31"), ("博智（Allied Circuit）", "8155.TWO", 18.49, "2026-08-14"),
         ("TTM Technologies", "TTMI", 10.31, "2026-10-23")]
for i, (nm, tk, pe, dt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, "stockanalysis.com forward PE（分析師共識；價格日期如左，臺股頁面為快取日期）"); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
V.cell(33, 1, "並列參考（A 股，不進目標價）：勝宏科技 300476.SZ 前瞻 P/E 10.9x、沪电股份 002463.SZ 15.6x（2026-11-05；原 2026-11-04 口徑 10.94x、16.60x × 11-05 收盤 ÷ 11-04 收盤（Yahoo Finance 日線收盤）；更早為 14.84x（10-23）、20.66x（10-22））；stockanalysis，Interested-party")
tset(34, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "臺美伺服器、網通 PCB 同業：健鼎、華通、臻鼎-KY、博智、TTM（臺股媒體與券商常用比較組）；定穎投控、瀚宇博前瞻 P/E 未找到")
EPSPL = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"   # v0.3：0.1 節改為 FCFF 摘要後，EPS 直接讀 PL 摘要
tset(35, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s_}*{EPSPL(s_, 2028)}" for s_ in SC), None, None], "0.00",
     "目標日 2027 年底起的未來 12 月 EPS ＝ FY2028（會計年度＝日曆年；與 DCF 推到同一時點）")
tset(36, "comptp", "Comparable 目標價", ["=B34*B35", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(38, 1, "0.3 結論").font = BOLD
hdr(V, 39, ["項目", "數值", "", "", "說明"])
tset(40, "tpw", "目標價（DCF 與 Comparable 加權）", ["=tp_w_dcf*B24+(1-tp_w_dcf)*B36", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
tset(41, "comp2", "Comparable 目標價（市場主流同業法）", ["=B36", None, None], "0.00")
tset(42, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "stockanalysis（S&P Global）：9 位分析師平均 1,554、中位數 1,610（頁面時間 2026-09-04）")
tset(43, "upw", "上檔空間：加權目標價", ["=B40/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-10-22 收盤）")
tset(44, "upc", "上檔空間：Comparable 目標價", ["=B41/px-1", None, None], "0.0%")
tset(45, "geps", "與市場共識目標價的差距：EPS 因素", ["=B35/cons_feps-1", None, None], "0.0%", "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝現價 ÷ 前瞻 P/E（In 頁 cons_feps；期間為現在起算 12 個月，與本模型不同）")
tset(46, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B34-1", None, None], "0.0%")
V["E46"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B34,"0.0")&"x"'
tset(47, "band", "價格帶（DCF 不如預期～順利）", ['=TEXT(D23,"0.00")&"～"&TEXT(B23,"0.00")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(48, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [f"=IF(px/{EPSPL(s_, 2028)}<MIN({PE10}),0,IF(px/{EPSPL(s_, 2028)}>MAX({PE10}),1,PERCENTRANK({PE10},px/{EPSPL(s_, 2028)})))" for s_ in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 6 節自算）的分位；只作檢查，不進目標價")
V.cell(49, 1, "目標價方法")
V["B49"] = ("DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026 年底（期中慣例），"
            "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；EV 加淨現金與投資 ÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md）。"
            "β＝自算 TW PCB／載板／CCL 產業無槓桿 β（Blume 調整 1.683）以市值 D/E 重新加槓桿，ERP 5%＋台灣 CRP。EBIT FY2027–29 取 PL 推導區塊營業利益，FY2030 起由淨利 ÷ nir_f − nop_f 還原；稅率＝1 − nir_f；"
            "折舊、資本支出占營收取近三年實績，FY2029 起收斂到折舊 ×（1＋g）＋0.5pt；營運資金占營收約 27%。"
            "Comparable：臺美伺服器、網通 PCB 同業前瞻 P/E 中位數（非 A 股公司，同業不放 A 股）。"
            "情境對應：A＝順利（原始顆數）、B＝平平（顆數乘 Siliconomics 基準係數）、C＝不如預期（顆數 ×0.6）")
for r_ in (24, 36, 40):
    V[f"B{r_}"].fill = KEY
# ---------------- v0.3：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.3.1）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂欄只有淨利）由淨利還原：EBIT＝淨利 ÷ nir_f − nop_f（與 PL 推導區塊「淨利＝（營業利益＋營業外淨額）× nir_f」同一口徑）。"
              "稅率各年同用 1 − nir_f。業外不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出：近三年實績占營收比例，FY2029 起線性收斂到長期穩態；營運資金：近三年平均占營收 × 營收增量。")
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{FC[y]}{PB[s_]['ni']}/nir_f-nop_f"
DPATHS = [dict(name=s_, label=f"情境 {s_}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s_] }）", rev={y: f"PL!{FC[y]}{PB[s_]['rev']}" for y in FY_X}, rev0=f"PL!D{PB[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "1-nir_f" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nir_f − nop_f",
              stub_fcff=f"stub_frac*(PL!$D${PB[s_]['oi']}*nir_f+PL!$D${PB[s_]['rev']}*(fc_da-fc_cx)-fc_wc*(PL!$D${PB[s_]['rev']}-PL!$C${PB[s_]['rev']}))") for s_ in SC]   # 第二輪修正：stub 期（2026-07～12）FCFF＝FY2026 FCFF × stub_frac
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, conv_from=2029, stub=True, title="三情境 FCFF 明細（NT$B；會計年度＝日曆年，評價日 2026-12-31）")
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="22.998984+0.001634+0.044876+0.26004+0.0533-(5.743993+7.203198+0.229556)-(0.054894+0.482247)-0", nc_note="2026-09-30 資產負債表（NT$B；公開資訊觀測站 115 年第三季合併財務報告）：現金 22.999＋流動金融資產 0.047＋非流動金融資產 0.313 −（短期借款 5.744＋長期借款 7.203＋一年內到期 0.230；公司債 0）− 租賃（0.055＋0.482）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
for _rr in range(5, 26):          # 舊 0.1 節（第 5–25 列）整段改寫；0.2、0.3 節位置不動
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert 26 - 5 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, 5, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], beta_note="自算產業 β 重新加槓桿",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.3.1；FY2027–FY2032 明確期＋永續；明細見 DCF 頁）")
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
SE["A1"] = "Sens — 一次動一個輸入（情境 B＝基準輸入；有效份額、其他營收毛利率在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、AI 相關營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 AI 相關", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 AI 相關", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("每 GW 金額成長 低", "勝宏模型每 GW 金額增量 ×0.7", dict(pgwf="pgwf_lo")),
         ("每 GW 金額成長 高", "增量 ×1.3", dict(pgwf="pgwf_hi")),
         ("中板／背板不參與", "參與係數 0", dict(wmid="w_mid_lo")),
         ("中板／背板全參與", "參與係數 1", dict(wmid="w_mid_hi")),
         ("份額流失（低）", "份額相對值 2027 0.85、2028 0.75、2029 0.70（ASIC 改 HDI 混壓情境）", dict(rel="RLO")),
         ("份額提升（高）", "份額相對值 2027–28 1.08、2029 1.05", dict(rel="RHI")),
         ("價格回落快", "價格指數 2027 0.97、2028 0.92、2029 0.88", dict(pp="PPLO")),
         ("價格延續", "價格指數 2027 1.06、2028 1.02、2029 1.00", dict(pp="PPHI")),
         ("擴產延遲", "產能指數 2027 1.30、2028 1.60、2029 1.90", dict(cx="CAPLO")),
         ("擴產提前", "產能指數 2027 1.60、2028 2.15、2029 2.60", dict(cx="CAPHI")),
         ("AI 毛利率未改善", "額外改善 2027–29 皆 −1pt", dict(gmu="GULO")),
         ("AI 毛利率改善 快", "額外改善 2027 +2pt、2028 +3pt、2029 +3.5pt", dict(gmu="GUHI")),
         ("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出 ×0.8", dict(mf="mf_lo")), ("AI 部署 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("AI 毛利率差距 6pt", "AI 相關毛利率只高 6 個百分點", dict(d="d_ai_lo")), ("AI 毛利率差距 14pt", "高 14 個百分點", dict(d="d_ai_hi")),
         ("非 AI 成長 低", "2027–29 −5%", dict(gn="GNLO")), ("非 AI 成長 高", "2027 +10%、2028–29 +8%", dict(gn="GNHI")),
         ("營業費用彈性 1.0", "基準 0.6", dict(phi="phi_hi")),
         ("淨利 ÷ 稅前 0.68", "基準 0.71", dict(nir="nir_f_lo")), ("淨利 ÷ 稅前 0.75", "", dict(nir="nir_f_hi"))]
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
put_case(nn, "情境 A（全部）", "顆數係數 A＋份額、價格、AI 毛利率改善高值", PB["A"], "PL!")
put_case(nn + 1, "情境 C（全部）", "顆數係數 C＋份額、價格、AI 毛利率改善低值", PB["C"], "PL!")
SENS_LAST = nn + 1; SENS_NOTE = nn + 3
SE.cell(nn + 3, 1, "讀法：基準為情境 B（顆數係數 B 從 CY2028 起）。產能受限的年度，需求面輸入（每 GW 金額、份額、AI 部署）對營收的影響被產能上限截斷，只有產能與價格會改變營收；價格指數同時改變產能上限營收與 AI 毛利率（成本不變），所以對 EPS 的影響大於對營收。")
TPS0 = nn + 5
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", beta_du="beta_du", usd=True,
                    title="目標價參數敏感度（v0.3.1 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPS_LAST = _tvs[1]
assert _tvs[2] <= 50, _tvs
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、券商估計與勝宏模型的每 GW PCB 金額、台光電模型的每 GW CCL 金額。只作事後對照，不為對上數字而調參數。共識取自 MarketScreener 與 FactSet（理財周刊轉引）；券商多為單一來源"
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
rec("FY2026 營收 vs 共識（MarketScreener）", "=cons_rev26", pl("rev", 2026), "MarketScreener（2026-10-25 擷取）", "stockanalysis 8 家 1,063 億；共識隱含 4Q26 約 327 億", fmt="#,##0.0")
rec("FY2026 EPS vs 共識（MarketScreener）", "=cons_eps26", pl("eps", 2026), "MarketScreener", "共識擷取於 3Q26 財報（2026-11-10）前；錨點已含 1–3Q26 財報")
rec("FY2026 EPS vs FactSet 中位數（2026-09）", "=fs_eps26", pl("eps", 2026), "FactSet（理財周刊 2026-10-14 轉引）", "")
rec("FY2027 營收 vs 共識（MarketScreener）", "=cons_rev27", pl("rev", 2027), "MarketScreener", "", fmt="#,##0.0")
rec("FY2027 EPS vs 共識（MarketScreener）", "=cons_eps27", pl("eps", 2027), "MarketScreener", "")
rec("FY2027 EPS vs FactSet 中位數", "=fs_eps27", pl("eps", 2027), "FactSet（理財周刊轉引）", "")
rec("FY2027 EPS vs 外資（2026-05-13）", "=fb_eps27", pl("eps", 2027), "technews 2026-05-13（外資，名稱未載明）", "目標價 1,310")
rec("FY2028 營收 vs 共識（MarketScreener）", "=cons_rev28", pl("rev", 2028), "MarketScreener", "", fmt="#,##0.0")
rec("FY2028 EPS vs 共識（MarketScreener）", "=cons_eps28", pl("eps", 2028), "MarketScreener", "")
rec("FY2028 EPS vs FactSet 中位數", "=fs_eps28", pl("eps", 2028), "FactSet（理財周刊轉引）", "")
RC.cell(rr_, 1, "B. 每 GW PCB 金額 vs 勝宏模型、台光電每 GW CCL 金額（機制檢查）").font = BOLD; rr_ += 1
for y in (2026, 2027, 2028):
    rec(f"CY{y} 每 GW 可參與 PCB 金額（本模型）vs 勝宏模型每 GW PCB 金額", f"=vg_pgw{y % 100}", pl("pgw", y), "victory_giant/dist Units 頁（唯讀）",
        "差距只來自中板／背板參與係數 w_mid（與成長倍率 pgwf）" if y == 2026 else "—", fmt="#,##0")
for y in (2026, 2027):
    rec(f"CY{y} 每 GW 可參與 PCB 金額（本模型）vs 台光電模型每 GW CCL 金額", f"=emc_ccl{y % 100}", pl("pgw", y), "emc/dist Units 頁（唯讀）",
        "差距＝PCB ÷ CCL − 1；勝宏模型已註明 PCB ÷ CCL 只有約 1.3 倍，低於 Morgan Stanley 每架口徑 5.2 倍（範圍不同）" if y == 2026 else "—", fmt="#,##0")
rec("CY2027 每 GW 金額指數（÷ CY2026）：本模型 vs 台光電 CCL", "=emc_ccl27/emc_ccl26", lambda s: f"=PL!E{PB[s]['pgw']}/PL!D{PB[s]['pgw']}", "emc/dist", "世代升級幅度的對照", fmt="0.00")
for y in (2026, 2027):
    rec(f"CY{y} 每 GW 金像電 AI 營收 vs 每 GW 勝宏 AI 營收（US$M）", f"=vg_pge{y % 100}", pl("pgwe", y), "victory_giant/dist", "同為 AI 高速 PCB 廠；勝宏較偏 NVIDIA GPU 加速卡與 HDI" if y == 2026 else "—", fmt="#,##0")
    rec(f"CY{y} 每 GW 金像電 AI 營收 vs 每 GW 台光電 AI 營收（US$M）", f"=emc_pg{y % 100}", pl("pgwe", y), "emc/dist", "下游 PCB 廠 ÷ 上游 CCL 廠", fmt="#,##0")
rec("FY2026 金像電有效份額 vs 勝宏有效份額（勝宏模型）", "=vg_sh26", lambda s: f"=PL!D{PB[s]['sh0']}", "victory_giant/dist", "分母不同：本模型為可參與市場（中板 × w_mid）", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "C. 產能與校準").font = BOLD; rr_ += 1
rec("FY2027 需求面 ÷ 產能上限", None, pl("util", 2027), "—", "大於 100%＝產能受限", fmt="0.0%")
rec("FY2028 需求面 ÷ 產能上限", None, pl("util", 2028), "—", "", fmt="0.0%")
rec("其他營收毛利率（Derived）", None, lambda s: f"=PL!D{PB[s]['gmn']}", "FY2026 錨點", "AI 相關毛利率＝此值＋d_ai", fmt="0.0%")
rec("FY2027 毛利率 vs FY2026（百分點）", "=a26_gp/a26_rev", pl("gm", 2027), "錨點", "", fmt="0.0%", pt=True)
rec("FY2027 營業利益率 vs 2Q26 實績 26.43%（百分點）", "=0.2643", pl("oim", 2027), "理財周刊 2026-10-14", "", fmt="0.0%", pt=True)
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E15", "—", "3Q26 EPS 12.18（MOPS 財報）", fmt="0.00")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RECON_LAST = rr_ - 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝金像電財報、月營收公告與法說會，經資料商與媒體轉述；券商與媒體估計皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("二手：優分析 2026-08-11（1H26、2Q26 營收、毛利率、淨利、EPS；7 月營收）", UA2Q),
        ("資料商：stockanalysis 季度損益（1Q25–1Q26 營收、毛利、營業利益、稅前淨利率、淨利）", SAQ),
        ("二手：technews 2026-10-08（9 月營收 93.20 億、前 9 月 733.79 億）", TN9),
        ("交叉核對：公開資訊觀測站 2026-11-10 重大訊息「董事會通過 115 年第三季合併財報」（1–9 月累計；經 Yahoo 股市轉載）", "https://tw.stock.yahoo.com/news/%E5%85%AC%E5%91%8A-%E9%87%91%E5%83%8F%E9%9B%BB%E8%91%A3%E4%BA%8B%E6%9C%83%E9%80%9A%E9%81%8E115%E5%B9%B4%E5%BA%A6%E7%AC%AC%E4%B8%89%E5%AD%A3%E5%90%88%E4%BD%B5%E8%B2%A1%E5%8B%99%E5%A0%B1%E5%91%8A-083946475.html"),
        ("二手：鉅亨 2026-11-11（3Q26 營收、毛利率、淨利、EPS）", "https://news.cnyes.com/news/id/6658248"),
        ("公司財報（主要出處）：公開資訊觀測站 t164sb03 合併資產負債表 115/09/30（現金、金融資產、借款、公司債、租賃、股本、預收股本、庫藏股）", "https://mops.twse.com.tw/mops/#/web/t164sb03"),
        ("公司財報（主要出處）：公開資訊觀測站 t164sb04 合併綜合損益表 115 年第 3 季（3Q26 單季與 1–9 月累計營收、毛利、營業利益、稅前、淨利、EPS）", "https://mops.twse.com.tw/mops/#/web/t164sb04"),
        ("資料商：富邦 e 點通 資產負債表季表（只提供 2026-09-30 一年內到期長期負債 2.30 億；MOPS 摘要未單列）", "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_2368.djhtm"),
        ("二手：優分析 2026-11-12（3Q26 毛利率 38.7%、產品組合、AI 伺服器占比過半；只列參考）", UA3Q),
        ("二手：風傳媒 2026-11-13（高盛 4Q26 毛利率估 39.2%；Interested-party，只列參考）", ST3Q),
        ("二手：優分析 2026-09-09（8 月營收、AI 占比約五成、泰國廠產值、2026 資本支出、中壢新廠、ASIC 設計風險）", UA8M),
        ("二手：優分析 2026-10-05（Amazon 私募、79 億元資本支出）", UAAMZ),
        ("二手：理財周刊 2026-10-14（3Q26 營收、2Q26 營業利益率與淨利率、FactSet EPS 中位數、Amazon 私募股數）", MW10),
        ("二手：理財周刊 2026-09-23（2026 資本支出 190 億、各廠擴產時程、產能年增）", MW9),
        ("二手：優分析 2026-03-10（FY2025 營收、毛利率、淨利、EPS 19.47、股利、擴產）", UAFY),
        ("二手：經濟日報 2026-03-11（FY2025 淨利、4Q25）", UDNFY),
        ("公司法說（富果整理 2025-11-28；3Q25 產品組合、資本支出、生產基地）", FUG),
        ("二手：鉅亨 2025-09-26（可轉債逾 90 億元、泰國一二期）", CNY),
        ("券商：外資（technews 2026-05-13；FY2027 EPS 65.39、目標價 1,310）", TNFB),
        ("資料商：stockanalysis（現價、前瞻與近 12 月 P/E、股數、共識目標價、FY2021–25 損益、ROE；同業前瞻 P/E）", SA),
        ("資料商：stockanalysis forecast（共識目標價 9 位、FY2026 營收與 EPS 8 家）", SAF),
        ("資料商：MarketScreener（FY2026–28 共識營收、EPS；FY2021–25 P/E）", MSV),
        ("資料商：聚財網（2014–2020 年度 EPS）", WEARN),
        ("資料商：digrin（2015–2025 年 12 月收盤）", DIGRIN),
        ("資料商：HiStock（12 月 P/E 2021–2025；年度 EPS 2018–2025）", "https://histock.tw/stock/2368/%E6%9C%AC%E7%9B%8A%E6%AF%94"),
        ("市場層：markets/network、markets/chip_bridge、tsmc 成品；victory_giant 成品（每 GW PCB 金額）、emc 成品（台光電每 GW CCL，Recon 用）（本 repo，唯讀）", ""),
        ("無法取得：companiesmarketcap 金像電 P/E 頁（網站錯誤）；10-23 收盤", "未找到"),
        ("待補（人工）：3Q26 法說（截至 2026-11-15 未見報導）；4Q26 財報；分產品（AI 伺服器、交換器）營收與毛利率；2016–2020 營收與淨利；產能（萬㎡）與產值的公司原文；可轉債轉換價；資本支出與折舊路徑；前瞻 P/E 十年歷史（Bloomberg）", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("金像電（2368.TW）收支與估值模型 v0.1（AI 半導體 Project：載板與 PCB 次產業；伺服器與交換器 PCB、高層數板）　2026-10-25", True),
 ("版本：v0.1（初版）。每 GW AI 高速 PCB 金額沿用勝宏模型（victory_giant/dist Units 頁，本專案權威，口徑一致），本模型只加金像電對中板／背板的參與係數；金像電份額與產值產能在本模型 Units 頁建立；Recon 頁對照勝宏模型與台光電每 GW CCL 金額。", False),
 ("模型命題：金像電的 AI 營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）× 每 GW 可參與 AI 高速 PCB 金額（勝宏模型三項，中板／背板 × 參與係數）× 金像電份額 × 價格指數，但受產值產能（FY2026 營收 × 擴產指數）限制（全產全銷）。非 AI（一般伺服器、網通、筆電）另設成長率。", False),
 ("核心問題：2026 年約 190 億元資本支出（台灣、蘇州、泰國二廠 2027 下半年開出）能讓產能在 2027–29 年擴大多少；ASIC 主板改 HDI＋HLC 混壓後份額守不守得住；現價約 20 倍前瞻 P/E 隱含什麼路徑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029 由驅動因子推導，FY2030–FY2032 為收斂法。金額：十億新台幣；每 GW 金額以美元計、以匯率 32.0 換算。口徑：歸屬母公司淨利（IFRS）。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("需求面：markets/network 的 AI IT 資本支出 × 同字母顆數係數（tsmc；＝markets/memory SCEN_UNITS）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 每 GW PCB 金額（勝宏模型，US$450M → 682M）× 匯率 × 有效份額（FY2026 以錨點 AI 營收校準）× 份額相對值 × 價格指數（Assumed）。", False),
 ("產能面：FY2026 營收（產能吃緊、滿載）× 產值產能指數（2027 1.45、2028 1.90、2029 2.30；Assumed，依 2026 年約 190 億元資本支出與各廠時程）× 價格指數。AI 相關營收＝MIN（需求面、產能上限 − 非 AI）。", False),
 ("毛利率：AI 相關比其他營收高 d_ai 10pt（Assumed），其他毛利率為 FY2026 殘差（Derived）；價格指數變動全部落在 AI 毛利；另加新廠爬坡完成的額外改善（Assumed）。營業費用：彈性 phi 0.6（Assumed）。淨利 ÷ 稅前 0.71（FY2025 與 1–3Q26 的中間）。", False),
 ("校準：FY2026 ＝ 1–3Q26 財報實績（營收 731.59 億、淨利 146.53 億、EPS 28.41；公開資訊觀測站 2026-11-10）＋4Q26 假設（季增 −2.2%，由 10、11 月營收推算；毛利率 38.5%、營業費用率 9%）。3Q26 法說：依筆記轉述。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，三情境權重 0.3／0.5／0.2，負值取 0）＋0.5 × Comparable 目標價（臺美同業健鼎、華通、臻鼎-KY、博智、TTM 前瞻 P/E 中位數 × 12 個月後前瞻 EPS；不放 A 股）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解。十年 P/E 規則值 × FY2027 EPS 保留為參考（不是目標價）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。十年平均淨利率未找到（2016–2020 營收與淨利缺），依工作單以情境 C FY2029 淨利率 × 0.8 替代（Assumed）。", False),
 ("情境與行業一致：A＝順利（tsmc 顆數係數 A、份額相對值／價格指數／AI 毛利率改善取高值）；B＝平平（係數 B、取基準）；C＝不如預期（係數 C、取低值）；產能、非 AI 成長、每 GW 金額各情境相同。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字取自財報與月營收（經資料商與媒體轉述）；券商與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) 每 GW PCB 金額沿用勝宏模型（2026 水準 Assumed、世代指數 Analogy／Assumed），其升級主要來自 NVIDIA VR200 中板與 Kyber 背板；金像電以 ASIC 與交換器為主，參與係數 w_mid 為 Assumed；(2) 產值產能指數為 Assumed，公司未揭露產能（萬㎡）；(3) AI 占比 FY2025 取媒體轉述（約兩成到三成），FY2026 由非 AI 成長假設反推；(4) 未建資本支出與折舊（2026 年資本支出約 190 億、折舊約 14 億），DCF 現金流在擴產期偏高估；(5) 淨利 ÷ 稅前取 0.71（FY2025 0.68、1–3Q26 0.74），未拆分；(6) 十年 P/E 只有一個採用來源，2016–2019 年低獲利使 P/E 偏高；(7) 臺股同業前瞻 P/E 為 8–9 月快取值；(8) 3Q26 財報後更新錨點；R4 產業部署路徑未建。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00／14:17）----------------
# 新列一律放在 Val、README 工作表既有內容之後，不位移既有列；既有數值不變
VER_PREV, VER_NOW = 'v0.1', 'v0.1.1'
OBS = [
 "目標價 NT$1,497（DCF 749、Comparable 相對倍數調整後 2,245 各半），比現價 1,115（2026-10-22）高 34.2%，級距 25%–50%，投資建議買進（v0.3 DCF 改為標準版前為強力買進）。Comparable 單獨為 +19.4%。",
 "擴產進度最敏感：擴產延遲（2028 年產能指數 1.60）使 FY2028 EPS −18.3%、價格回落快 −13.5%、份額流失 −10.7%；情境 C 的 FY2028 EPS 45.31 比情境 B 76.56 低 40.8%；v0.3.1 標準版 DCF 價格帶 348～1,085。",
 "本模型情境 B 的 FY2027 EPS 60.15 比共識 62.80 低 4.2%、FY2028 EPS 76.56 比共識 95.35 低 19.7%。下一個檢驗點是 11、12 月營收與 4Q26 財報（3Q26 財報已於 2026-11-10 公告並滾入錨點）。"
]   # 重點觀察（數字取自重算後的 Val／PL／Sens；與 README.md 相同文字）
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

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "gce")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.1", "2026-10-30", split=True, split_skip=[])  # v0.2.1：In 頁版面；v0.2.2（2026-10-31）：第 3 點情境專屬列拆分（數值不變）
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
    put_case(t0 + 3, "情境 B（本案例的底；＝基準）", "PL 區塊 B", PB["B"], "PL!")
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
FD.yellow(IN)   # v0.3：DCF 判斷參數黃底
# ---------------- v0.3（2026-11-05）：DCF 改為標準版（FCFF＋WACC）＋展示層（個股 HTML 版面規格 v1.0；docs/plan/個股HTML版面規格.md）----------------
RD.cell(RD.max_row + 1, 1, "v0.3（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md v1.0）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf＝台灣 10 年期公債 1.98%、β＝自算產業 β（TW PCB／載板／CCL 同業中位數，Blume 調整）1.683 以市值 D/E 重新加槓桿、ERP 5%＋台灣 CRP 0.78%），"
        "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；新增 DCF 頁（三情境 FCFF 明細與檢查列），Val 0.1 節（第 5–24 列）改為 WACC 與 DCF 摘要，Sens 目標價參數改為標準案例；刪除 tp_r、tp_roe。"
        "舊→新（v0.2.3 → v0.3）：DCF 目標價 1,203 → 760、加權目標價 1,724 → 1,503、上檔空間 +54.6% → +34.8%，投資建議由強力買進改為買進；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。同版另加展示層與命題回覆（HTML 新版面 v1.0）。")
RD.cell(RD.max_row + 1, 1, "v0.3.1（2026-11-05）：第二輪修正（工作單 Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2）。(1) Stub 期：最新已公布一季仍為 2026-06-30（115 年第三季財報尚未公告），淨現金以 stub 期（2026-07～12，FY2026 FCFF × 0.504）滾到 2026-12-31，扣除已宣告現金股利 9.803 元 × 0.517 十億股＝50.7 億（2026-07-22 發放）。(2) β 敏感度改 β_u ± 0.3 各自重新加槓桿。(3) Sens 新增美元口徑折現。(4) 讀台光電 v0.5.1（#391）、勝宏 v0.4.1（#407）成品。本模型 PL 沒有逐年資本支出／折舊列，維持近三年占營收比例。"
        "舊→新（v0.3 → v0.3.1）：DCF 目標價 760 → 749、加權目標價 1,503 → 1,497、上檔空間 +34.8% → +34.2%，投資建議維持買進。")
def _row(ws, prefix, start=1, end=None):
    for r_ in range(start, (end or ws.max_row) + 1):
        if str(ws.cell(r_, 1).value or "").strip().startswith(prefix.strip()):
            return r_
    raise KeyError((ws.title, prefix))
_vt = _row(V, "目標價（DCF 與 Comparable 加權）"); _vd = _row(V, "DCF 目標價（情境加權）"); _vc = _row(V, "Comparable 目標價（相對倍數調整後）")
_vc0 = _row(V, "Comparable 目標價（市場主流同業法）"); _vup = _row(V, "上檔空間：加權目標價"); _vup0 = _row(V, "上檔空間：Comparable 目標價")
_vp = _row(V, "現價（"); _vcons = _row(V, "市場共識目標價"); _vpe27 = _row(V, "現價 ÷ FY2027 EPS"); _vpe28 = _row(V, "現價 ÷ FY2028 EPS")
_vrm = _row(V, "相對倍數調整係數"); _vmed = _row(V, "同業前瞻 P/E 中位數"); _vrec = _row(V, "投資建議"); _v12e = _row(V, "12 個月後的前瞻 EPS"); _vge = _row(V, "與市場共識目標價的差距：EPS"); _vfpe = _row(V, "前瞻 P/E（stockanalysis")
_P = lambda c_, s_, k: f"PL!{c_}{SUMR[(s_, k)]}"
_se = lambda lab: _row(SE, lab, 4, 40)
_s_dly, _s_shl, _s_ppl, _s_c = _se("擴產延遲"), _se("份額流失"), _se("價格回落快"), _se("情境 C（全部）")
_T = lambda ref, f: f'TEXT({ref},"{f}")'
_hi = lambda ref: f'IF({ref}<0,"低 ","高 ")&TEXT(ABS({ref}),"0.0%")'
_sg = lambda ref: f'IF({ref}<0,"少 ","多 ")&TEXT(ABS({ref}),"0.0%")'
_SP = '"+0.0%;-0.0%"'
RD["A1"] = RD["A1"].value + "；v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；README 新增展示層與命題回覆兩段、HTML 改用個股 HTML 版面規格 v1.0；v0.3.1（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2（淨現金以 stub 期滾到評價日、扣已宣告股利；β 敏感度 β_u ± 0.3；Sens 新增美元口徑折現）"
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.3 新增，原 A3、A4 與重點觀察各列保留給下游）").font = BOLD; r += 1
for t_ in (
    "命題：金像電的 AI 營收由部署 GW、每 GW 可參與的 AI 高速 PCB 金額、金像電份額與價格決定，但受產值產能限制（全產全銷）；2026 年大額資本支出能讓產能擴大多少、ASIC 主板改 HDI 混壓後份額守不守得住，以及現價隱含了什麼，分成三個問題。",
    "命題 1：擴產能帶來多少成長——台灣、蘇州、泰國二廠開出後，FY2027–FY2028 的營收與 EPS 能成長多少。",
    "命題 2：份額與價格的風險——份額流失或價格回落時，FY2028 EPS 會少多少。",
    "命題 3：現價合不合理——以標準版 DCF（自由現金流折現）與同業倍數估出的每股價值，和現價相比是高還是低。",
    f'="重點 1：目標價高於現價，投資建議"&Val!B{_vrec}&"。DCF 與同業倍數法各半的加權目標價約 "&{_T(f"Val!B{_vt}", "#,##0")}&" 元，比現價 "&{_T(f"Val!B{_vp}", "#,##0")}&" 元"&{_hi(f"Val!B{_vup}")}&"；只看市場主流同業法約 "&{_T(f"Val!B{_vc0}", "#,##0")}&" 元（"&{_hi(f"Val!B{_vup0}")}&"），進加權的是乘上金像電長期相對同業倍數比 "&{_T(f"Val!B{_vrm}", "0.00")}&" 後的約 "&{_T(f"Val!B{_vc}", "#,##0")}&" 元；標準版 DCF 約 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元。市場分析師平均目標價約 "&{_T(f"Val!B{_vcons}", "#,##0")}&" 元。"',
    f'="重點 2：大上檔的主因是 Comparable 的相對倍數調整，不是 DCF：加權上檔中 Comparable 那一半貢獻 "&TEXT((1-tp_w_dcf)*(Val!B{_vc}-px)/px,{_SP})&"、DCF 那一半貢獻 "&TEXT(tp_w_dcf*(Val!B{_vd}-px)/px,{_SP})&"。不做相對倍數調整時 Comparable 只比現價"&{_hi(f"Val!B{_vup0}")}&"，調整係數 "&{_T(f"Val!B{_vrm}", "0.00")}&"（金像電過去十年前瞻倍數相對同業）把它推高；Comparable 內盈餘差較小：本模型 12 個月後前瞻 EPS（情境加權）約 "&{_T(f"Val!B{_v12e}", "0.0")}&" 元，比共識前瞻 EPS "&{_hi(f"Val!B{_vge}")}&"（時間窗約晚一年）。"',
    f'="重點 3：擴產進度最敏感。情境 B 的需求面 ÷ 產能上限 FY2027 為 "&{_T(_P("E", "B", "util"), "0%")}&"、FY2028 為 "&{_T(_P("F", "B", "util"), "0%")}&"（產能受限）。敏感度測試（以情境 B 為基準、一次改一個輸入）中，擴產延遲（"&Sens!B{_s_dly}&"）時 FY2028 EPS "&{_sg(f"Sens!L{_s_dly}")}&"、價格回落快時 "&{_sg(f"Sens!L{_s_ppl}")}&"、份額流失（"&Sens!B{_s_shl}&"）時 "&{_sg(f"Sens!L{_s_shl}")}&"。產能指數、價格與份額皆為假設；這些是測試案例，不是門檻。"',
    f'="重點 4：v0.3 起 DCF 為標準版（無槓桿自由現金流以 WACC 折現；新舊數字對照見 README 版本沿革）；v0.3.1 起淨現金以 stub 期（資產負債表日 "&bs_date&" → 評價日 2026-12-31；已宣告未發放股利 "&TEXT(stub_div*10,"#,##0")&" 億元）滾到評價日（v0.3.5 起資產負債表日為 3Q26 財報的 2026-09-30；本模型沒有逐年資本支出排程，折舊、資本支出維持近三年占營收比例），DCF 目標價為 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元、加權目標價為 "&{_T(f"Val!B{_vt}", "#,##0")}&" 元，投資建議為"&Val!B{_vrec}&"（v0.3 由強力買進改為買進）。WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 台灣國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為 自算 TW PCB／載板／CCL 產業 β 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.0%")&"；營收成長要投入營運資金（近三年平均占營收 "&TEXT(fc_wc,"0%")&"）。終值現值占企業價值：情境 A "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"、B "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、C "&TEXT(Val!D{SDCF["tvsh"]},"0%")&IF(MAX(Val!B{SDCF["tvsh"]}:Val!D{SDCF["tvsh"]})>0.8,"（情境 "&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"超過 80%：該情境 DCF 價值主要來自明確期以後）","（三情境皆未超過 80%）")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍（情境 B）。DCF 參數中 β 與 ERP 對加權目標價的影響最大（以情境加權目標價為基準：β_u ∓ 0.3 時 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"；ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"）。美元口徑折現（Sens 案例：rf 改用美國 10 年期 "&TEXT(rf_us,"0.00%")&"，ke＝"&TEXT(rf_us,"0.00%")&"＋β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&"＋CRP "&TEXT(crp,"0.00%")&"）＝"&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，g＝MIN(3%, "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.0%")&"，其他不變）時加權目標價 "&TEXT(Sens!C{_tvs[0] + 9},"#,##0")&" 元（相對基準 "&TEXT(Sens!D{_tvs[0] + 9},"+0.0%;-0.0%")&"）；基準維持新台幣利率＋固定匯率。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上方三個命題）").font = BOLD; r += 1
for t_ in (
    f'="擴產能帶來多少成長？答：情境 B 的營收由 FY2026 約 "&{_T(_P("D", "B", "rev") + "*10", "#,##0")}&" 億元增至 FY2028 約 "&{_T(_P("F", "B", "rev") + "*10", "#,##0")}&" 億元（情境 A 約 "&{_T(_P("F", "A", "rev") + "*10", "#,##0")}&" 億、情境 C 約 "&{_T(_P("F", "C", "rev") + "*10", "#,##0")}&" 億）；EPS 由 FY2026 的 "&{_T(_P("D", "B", "eps"), "0.00")}&" 元到 FY2027 的 "&{_T(_P("E", "B", "eps"), "0.00")}&" 元、FY2028 的 "&{_T(_P("F", "B", "eps"), "0.00")}&" 元（情境 A "&{_T(_P("F", "A", "eps"), "0.00")}&"、情境 C "&{_T(_P("F", "C", "eps"), "0.00")}&"）。需求面大於產能的年度，營收由產能指數（假設）與價格指數決定。"',
    f'="份額與價格的風險？答：以情境 B 為基準，份額流失（"&Sens!B{_s_shl}&"）時 FY2028 EPS "&{_sg(f"Sens!L{_s_shl}")}&"、價格回落快（"&Sens!B{_s_ppl}&"）時 "&{_sg(f"Sens!L{_s_ppl}")}&"（價格變動全部落在毛利）；顆數、份額、價格與毛利率都取低值的情境 C，FY2028 EPS "&{_T(_P("F", "C", "eps"), "0.00")}&" 元，比情境 B "&{_sg(f"Sens!L{_s_c}")}&"。份額相對值與價格指數為假設。"',
    f'="現價合不合理？答：依本模型偏低估，但結論主要來自相對倍數調整。現價 "&{_T(f"Val!B{_vp}", "#,##0")}&" 元約為情境 B FY2027 EPS 的 "&{_T(f"Val!C{_vpe27}", "0.0")}&" 倍、FY2028 EPS 的 "&{_T(f"Val!C{_vpe28}", "0.0")}&" 倍；加權目標價約 "&{_T(f"Val!B{_vt}", "#,##0")}&" 元（"&TEXT(Val!B{_vup},{_SP})&"），投資建議"&Val!B{_vrec}&"。標準版 DCF 約 "&{_T(f"Val!B{_vd}", "#,##0")}&" 元低於現價；市場主流同業法約 "&{_T(f"Val!B{_vc0}", "#,##0")}&" 元"&IF(Val!B{_vc0}/Val!B{_vp}-1<0.1,"略",IF(Val!B{_vc0}>=Val!B{_vp},"",""))&IF(Val!B{_vc0}>=Val!B{_vp},"高於","低於")&"現價，乘上相對倍數調整係數後約 "&{_T(f"Val!B{_vc}", "#,##0")}&" 元。"'):
    RD.cell(r, 1, t_); r += 1
r += 1
RD.cell(r, 1, "HTML 輔助數字（展示層用；只引用 Val 頁）").font = BOLD; r += 1
RD.cell(r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(r, 2, f"=Val!B{_vc}/Val!B{_vp}-1").number_format = "0.0%"
# ---------------- v0.3.2（2026-11-06）：第三輪修正（合併前；r3_post.py，項目編號對照第三輪修正清單）----------------
import r3_post  # noqa: E402
R3 = dict(PX={"2368.TW": 964, "3044.TW": 484, "2313.TW": 182.5, "4958.TW": 433, "8155.TWO": 267.5, "TTMI": 73.38},
          OLD={("3044.TW", "2026-09-10"): 503, ("2313.TW", "2026-08-20"): 217.5, ("4958.TW", "2026-08-31"): 500,
               ("8155.TWO", "2026-08-14"): 320.5, ("TTMI", "2026-10-23"): 80.11},
          px="2368.TW", px_src="stockanalysis", fpe=("fpe", 1115, "2026-10-22"),
          stub="含 stub 期的會計年度 FY2026 FCFF（PL FY2026 欄：EBIT × 淨利率係數＋營收 ×（折舊比例 − 資本支出比例）− 營運資金增加）× stub_frac")
r3_post.apply(wb, R3)
RD.cell(RD.max_row + 1, 1, 'v0.3.2（2026-11-06）：第三輪修正（合併前）。(1) Stub 期已宣告股利的股數與評價用股數統一：9.803 元 × 除息時流通股數 0.5119 十億股（＝sh_h2 − Amazon 私募 185.6 萬股；私募 2026-09-29 發行、晚於除息日），原用股本 ÷ 面額 0.517 十億股。(2) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（現價 1,115 → 964；同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤；本公司前瞻 P/E 同法換算，共識前瞻 EPS 不變；並列參考的勝宏、沪电一併換算）。(3) HTML 情境驅動表依 In 頁「情境驅動對照」節標題取列並自檢；情境名稱、收斂法列名、上檔空間級距、stub 說明、g 上限列名、README 舊重點觀察改公式；工具字樣改「未取得」。')
RD["A1"] = RD["A1"].value + '；v0.3.2（2026-11-06）第三輪修正：stub 期股利股數統一、現價與同業報價統一為 2026-11-04 收盤、HTML 情境驅動表修正'
# ---------------- v0.3.3（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（px1105_post.py；工作單 px1105）----------------
import px1105_post  # noqa: E402
P5 = dict(ver="v0.3.3", px="2368.TW", fpe='fpe',
          PX4={"2368.TW": 964, "3044.TW": 484, "2313.TW": 182.5, "4958.TW": 433, "8155.TWO": 267.5, "TTMI": 73.38},
          PX5={"2368.TW": 868, "3044.TW": 438.5, "2313.TW": 165.5, "4958.TW": 394, "8155.TWO": 241, "TTMI": 62.22})
px1105_post.apply(wb, P5)
# v0.3.4（2026-11-15）：三層協調 C4（規則 v1.4.2；tools/coord/）兩讀數目標價（Coord 頁；快照 gce/coord_alt.json）＋個股 HTML 版面規格 v1.3＋C0（實績）（gce/v13_post.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v13_post as P13  # noqa: E402
    print(P13.apply(wb, SIL, _CR))
# v0.3.6（2026-11-16）：現價與同業報價改 2026-11-13 收盤（px1113_post.py；工作單 px1113；只換價格，公式與架構不改）
import px1113_post  # noqa: E402
px1113_post.apply(wb, dict(ver="v0.3.6", prev="v0.3.5", px="2368.TW", fpe="fpe", d0="2026-11-05", refs=[("300476.SZ", 10.92), ("002463.SZ", 15.64)]))
# v0.3.7（2026-11-21）：現價與同業報價改 2026-11-20 收盤（px1120_post.py；工作單 px1120；只換價格，公式與架構不改）
import px1120_post  # noqa: E402
_r = lambda t, v: round(v * px1120_post.close(t, "2026-11-13") / px1120_post.close(t, "2026-11-05"), 2)   # 並列參考倍數：v0.3.5 值經 11-13 換算（取兩位小數）
px1120_post.apply(wb, dict(ver="v0.3.7", prev="v0.3.6", px="2368.TW", fpe="fpe", d0="2026-11-13", refs=[("300476.SZ", _r("300476.SZ", 10.92)), ("002463.SZ", _r("002463.SZ", 15.64))]))
# v0.3.8（2026-12-06，Gemini G-A01 第 05 批）：股利改 FY2025 實績、可轉債說明更新
_RD7 = wb["README"]
_RD7["A1"] = _RD7["A1"].value.replace("收支與估值模型 v0.3.7", "收支與估值模型 v0.3.8") + "；v0.3.8（2026-12-06）股利改 FY2025 實績、可轉債說明更新"
_vr7 = [r for r in range(1, _RD7.max_row + 1) if str(_RD7.cell(r, 1).value or "").startswith("v0.3.7（2026-11-21）")]
for _r7, _new7 in zip(_vr7, ['v0.3.8（2026-12-06）：依 115 年第三季合併財務報告（勤業眾信 2026-11-10 核閱）更正——(1) 12 個月內股利 5.54 → 9.70 元（FY2025 現金股利 51.13 億 ÷ 評價用股數；原取前一年度金額）；(2) 一年內到期長期借款 0.230 → 0.229556（改財報原值）；(3) 股數年變動 1% 的依據改寫：第 3 次可轉債已全數轉換或贖回並計入現行股數，1% 改為對擬發行第 4 次可轉債 60 億與私募餘額的稀釋假設（數值不變）。現行數字見 Val 頁。上一版：', 'v0.3.8（2026-12-06）：股利改 FY2025 實績、股數年變動依據更新（Gemini G-A01 第 05 批）；上一版：']):
    _RD7.cell(_r7, 1).value = _new7 + _RD7.cell(_r7, 1).value
# v0.4（2026-12-24）：4Q26 錨點改用月營收與 3Q26 實績；相對倍數剔除停更年度（見 README.md v0.4）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn  # noqa: E402
print(_vn.apply(wb, prev='v0.3.8', ver='v0.4', built="2026-12-24", note="(1) 相對倍數係數 1.69 → 1.50：Bloomberg 前瞻本益比 2018–2020 三個年度都停在 19.303 倍、沒有更新，改為剔除（tools/relative_multiple.py 共用規則）；(2) 4Q26 營收季增 +8% → −2.2%（10、11 月實際營收推算）；(3) 4Q26 毛利率 35% → 38.5%（3Q26 實績 38.7%）、營業費用率 8% → 9%（3Q26 實績 9.1%）；(4) 淨利 ÷ 稅前：4Q26 0.685 → 0.736、2027 年起 0.71（假設）；(5) 2027 年價格指數基準 1.00 → 1.02（公司稱客戶同意漲價，幅度為假設）；(6) 同業前瞻本益比改用最新共識每股盈餘計算（前版倍數分母是 9–10 月的舊共識）、同業比較法的本公司每股盈餘改取 FY2028，與 DCF 同一時點", short="相對倍數剔除停更資料、4Q26 改用月營收與第三季實績"))
import peer_eps as _pe  # noqa: E402
_pe.apply(wb)   # 同業前瞻 P/E 改用未來 12 個月共識每股盈餘（data/peer_eps.csv）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "gce")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("GCE_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW,
               "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE, "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE,
               "UNOTE": UNOTE, "T": T, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "PEER_LAST": PEER_LAST, "EPSR": EPSR, "O": O, "CY0": CY0, "R30": R30, "W0": W0, "block_end": block_end},
              open(os.environ["GCE_ROWMAP"], "w"), ensure_ascii=False, indent=1)
