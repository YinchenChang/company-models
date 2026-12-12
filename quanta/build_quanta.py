# 廣達電腦（2382）收支與估值模型 v0.2（AI 半導體 Project：伺服器組裝次產業樣板）
# 用法：python3 quanta/build_quanta.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不平移。金額：十億新台幣（NT$B）；整櫃價格與市場以美元輸入、以匯率 fx 換算；EPS：新台幣。
# 口徑：歸屬母公司淨利。業外收益與稅前利益：公開摘要未找到，以「淨利 ÷ 營業利益」一個係數涵蓋業外、稅與非控制權益。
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
    if k in ("racks", "capit", "rack"):
        BR[k] = (r[4].value, r[7].value, f"{rel(BR_F)}｜In!E{r[0].row}（GB300）、H{r[0].row}（VR200）")
assert len(BR) == 3, BR.keys()

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B），整櫃價格與市場為美元；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝廣達法說（經富果、優分析、Taipei Times 摘要）、月營收公告；公司的 AI 占比與展望為 Interested-party；券商估計皆為 Interested-party"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
FUGLE = "https://blog.fugle.tw/post/earnings-call-2382-2026-08-13"
UAN = "https://uanalyze.com.tw/articles/5252953366"
KGI = "https://www.kgi.com.hk/zh-cn/-/media/files/kgishk/research-reports/tw-reports/quanta-computer-2382-tt-20260813en.pdf"
SD1008 = "https://statementdog.com/news/17848"
CTEE = "https://www.ctee.com.tw/news/20261008700747-430201"
UDN0910 = "https://money.udn.com/money/amp/story/5607/9745501"
UAN25 = "https://uanalyze.com.tw/articles/3341848159"

sec("A. AI 部署規模（讀 markets/network、markets/chip_bridge、tsmc 成品；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, ITC[0][j], None, "Derived", ITC[1],
        "加速器顆數 × 每顆 IT capex（含 ASIC）；本模型以此除以每 GW IT 資本支出得到部署 GW（與台達電模型同口徑）" if y == 26 else "同上")
inp("itpg_gb", "每 GW IT 資本支出（GB300）", "US$B", None, BR["capit"][0], None, "Derived", BR["capit"][2], "Tokenomics v20.1 IF_CapexIT（經橋接表；唯讀）")
inp("itpg_vr", "每 GW IT 資本支出（VR200；2027 起）", "US$B", None, BR["capit"][1], None, "Derived", BR["capit"][2], "同上；Rubin Ultra 與 ASIC 機架未另訂（Assumed：同 VR200）")
inp("vr26", "2026 年部署中 Rubin 世代占比（混合用）", "%", *SIL.vals("vr26"), "Interested-party", "TrendForce 2026 組合 Rubin 22%（經 markets/memory）", "廣達：Vera Rubin 4Q26 小量、1Q27 放量（財報狗 2026-10-08）")
inp("racks_gb", "每 GW 機架數（GB300）", "架", None, BR["racks"][0], None, "Derived", BR["racks"][2], "Tokenomics IF_RacksPerGW（經橋接表）")
inp("racks_vr", "每 GW 機架數（VR200）", "架", None, BR["racks"][1], None, "Derived", BR["racks"][2], "同上")
inp("rack_gb", "整櫃買方價格（GB300，Tokenomics）", "US$M/架", None, BR["rack"][0], None, "Derived", BR["rack"][2], "Recon 用：ODM 價 ÷ 買方價")
inp("rack_vr", "整櫃買方價格（VR200，Tokenomics）", "US$M/架", None, BR["rack"][1], None, "Derived", BR["rack"][2], "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("fx", "匯率（新台幣 ÷ 美元）", "NT$/US$", *SIL.vals("fx_twd"), "Derived", "與台達電模型相同（公司換算隱含約 32.7）", "先驗比對用 32.7（只影響美元換算的市場與每 GW）")

sec("B. 組裝價格、廣達份額與客供（本專案為權威：NVIDIA 整櫃組裝份額、每櫃 ODM 價格、客供比例，規則第 13 條）")
inp("odm_gb", *SIL.row9("asm_odm_gb")[1:])   # Siliconomics M18
inp("odm_vr", *SIL.row9("asm_odm_vr")[1:])   # Siliconomics M18
inp("vpg_28", "每 GW ODM 整櫃價值 2028 ÷ 2027（Rubin Ultra）", "x", 0.85, 1.0, 1.2, "Assumed", "Rubin Ultra（Kyber）每櫃價格與每 GW 架數：未找到", "每 GW 價值 GB300 約 27.1B → VR200 約 27.4B（4.0 × 6,764 vs 6.75 × 4,052）：換世代時每 GW 大致持平")
inp("vpg_29", "每 GW ODM 整櫃價值 2029 ÷ 2027", "x", 0.85, 1.0, 1.2, "Assumed", "同上", "—")
inp("rel_27", "廣達 AI 伺服器有效份額 2027 ÷ 2026（相對值）", "x", *SIL.vals("asm_qurel_27"), "Assumed", UDN0910 + "：美系券商 8 月調查 鴻海約 2,600 櫃、廣達 2,500–2,550、緯創 2,300–2,400（Interested-party，單一來源）", "公司：前五大 CSP 為主，Neocloud GPU 與 CSP ASIC 專案小量出貨（2Q26 法說）；Neocloud 繞過 OEM 找 ODM（FTNN 2026-10-09）")
inp("rel_28", "廣達份額 2028 ÷ 2026", "x", *SIL.vals("asm_qurel_28"), "Assumed", "同上；台灣組裝產能 2028 再翻倍（公司）", "—")
inp("rel_29", "廣達份額 2029 ÷ 2026", "x", *SIL.vals("asm_qurel_29"), "Assumed", "同上", "—")
inp("cs_27", "客供比例 2027（AI 毛額價值中改為客戶供料、不計營收的比例）", "%", 0.0, 0.10, 0.25, "Assumed", FUGLE + "：3Q26 起部分高價關鍵料件改客供，GPU 與 ASIC 客戶都有；比重仍低（公司）", KGI + "：2H26 客供比重小，營益率持平 1H26")
inp("cs_28", "客供比例 2028", "%", 0.0, 0.20, 0.40, "Assumed", "同上；公司與客戶協商轉換以提高利潤率（Taipei Times 2026-05-15）", "—")
inp("cs_29", "客供比例 2029", "%", 0.0, 0.25, 0.50, "Assumed", "同上", "—")
inp("keep", "客供部分保留的毛利比例（相對買賣模式）", "x", 0.70, 0.90, 1.0, "Assumed", "公司：客供可減輕毛利率稀釋與營運資金壓力（2Q26 法說）", "買賣模式下轉手 GPU 的加價很薄；客供後少掉這部分加價：未找到量化")

sec("C. 營收結構錨點（公司揭露比例 × 營收）")
inp("srv_26", "2026 年伺服器營收 ÷ 營收", "%", 0.82, 0.85, 0.88, "Interested-party", FUGLE + "：伺服器自 1Q26 起超過 80%（公司）", KGI + "：雲端伺服器 2026F 85%、2027F 88%")
inp("ais_26", "2026 年 AI 伺服器 ÷ 伺服器營收", "%", 0.75, 0.80, 0.82, "Interested-party", UAN + "：1H26 75–80%，全年約 80%（公司）", KGI + "：同")
inp("g_nai26", "2026 年非 AI 營收年增（反推 FY2025 AI 營收）", "%", -0.05, 0.05, 0.15, "Assumed", "公司：筆電雙位數衰退、一般伺服器雙位數成長（2Q26 法說、財報狗 10-08）", SD1008 + "：公司維持 AI 伺服器「三位數年增」；若只倍增，非 AI 須 +67%，與筆電衰退不符，所以倍增讀為下限")
inp("g_nai27", "非 AI 營收年增 2027", "%", -0.05, 0.03, 0.08, "Assumed", "筆電 2026 年雙位數衰退、低於 20%（公司，財報狗 10-08）；一般伺服器雙位數成長（公司）", "筆電約占 2026 營收 11–13%")
inp("srv_25", "2025 年雲端伺服器營收 ÷ 營收", "%", 0.68, 0.71, 0.73, "Interested-party", "凱基 2026-08-13 廣達報告：2025 雲端伺服器 71%、筆電 22%、EV 3%、穿戴物聯網等 3%（公司簡介：伺服器約 70%、筆電 20–25%）", "分部原則 v0.3：營收列改為雲端伺服器（AI＋一般）／筆電／其他")
inp("nbsh_25", "2025 年筆電營收 ÷ 營收", "%", 0.20, 0.22, 0.25, "Interested-party", "同上：筆電 22%", "公司簡介：20–25%")
inp("nbsh_26", "2026 年筆電營收 ÷ 營收", "%", 0.10, 0.11, 0.13, "Interested-party", "凱基：2026F 11%、1H26 13%；公司：筆電約占 2026 營收 11–13%（財報狗 2026-10-08）", "—")
for y_, (lo_, b_, hi_) in ((27, (-0.20, -0.10, 0.0)), (28, (-0.15, -0.05, 0.05)), (29, (-0.10, -0.03, 0.05))):
    inp(f"g_nb{y_}", f"筆電營收年增 20{y_}", "%", lo_, b_, hi_, "Assumed", "凱基：筆電 2027F 占 8%（2026F 11%）→ 約 −10%；公司：2026 筆電雙位數衰退", "產能移轉到伺服器")
for y_, (lo_, b_, hi_) in ((27, (0.0, 0.10, 0.20)), (28, (-0.05, 0.05, 0.12)), (29, (-0.05, 0.05, 0.12))):
    inp(f"g_gs{y_}", f"一般伺服器營收年增 20{y_}", "%", lo_, b_, hi_, "Assumed", "公司：一般伺服器 2026 雙位數成長（2Q26 法說）", "其他＝非 AI − 筆電 − 一般伺服器（差額）")
inp("g_nai28", "非 AI 營收年增 2028", "%", -0.05, 0.02, 0.06, "Assumed", "同上", "—")
inp("g_nai29", "非 AI 營收年增 2029", "%", -0.05, 0.02, 0.06, "Assumed", "同上", "—")

sec("D. 毛利率")
inp("d_ai", "AI 伺服器毛利率（毛額基礎）減其他營收毛利率", "pt", -0.035, -0.02, -0.005, "Assumed", "公司：高價 AI 機櫃稀釋毛利率；FY2025 6.98% → 1H26 4.92%（AI 占比上升）", "部門別毛利率未揭露：未找到")
inp("vrd", "VR 世代起 AI 毛利率（毛額基礎）變動（FY2027 起）", "pt", -0.006, -0.003, 0.0, "Assumed", "凱基 2026-08-13（網址見 Sources）：VR 每櫃價格較高，毛利金額增加、毛利率可能被稀釋；凱基毛利率 2026F 4.9% → 2027F 4.7%", "每櫃加工費與每櫃價格不同比例上升：未找到量化")

MOPS3Q = "公開資訊觀測站 t164sb04 合併綜合損益表 115 年第 3 季（單季與 1–9 月累計）https://mops.twse.com.tw/mops/#/web/t164sb04 （2026-11-15 讀取；[Verified]）"
MOPSBS = "公開資訊觀測站 t164sb03 合併資產負債表 115/09/30（千元）https://mops.twse.com.tw/mops/#/web/t164sb03 （2026-11-15 讀取；[Verified]）"
sec("E. FY2026 錨點（1–3Q26 財報實績＋4Q26 假設；v0.4.9 起）")
inp("q3_rev", "3Q26 營收（財報單季）", "NT$B", None, 1115.544521, None, "Verified", MOPS3Q + "：115Q3 營業收入合計 1,115,544,521 千元", "v0.4.8 為月營收合計 1,115.5（" + SD1008 + "）")
inp("q3_gp", "3Q26 毛利（財報單季）", "NT$B", None, 53.02438, None, "Verified", MOPS3Q + "：營業毛利淨額 53,024,380 千元（毛利率 4.75%）", "—")
inp("q3_oi", "3Q26 營業利益（財報單季）", "NT$B", None, 32.203723, None, "Verified", MOPS3Q + "：營業利益 32,203,723 千元（營業費用 20,820,657）", "—")
inp("q3_ni", "3Q26 歸屬母公司淨利（財報單季）", "NT$B", None, 28.421926, None, "Verified", MOPS3Q + "：母公司業主淨利 28,421,926 千元（本期淨利 28,634,236）；基本 EPS 7.08", "淨利 ÷ 營業利益 0.883")
inp("ytd_rev", "1–3Q26 累計營收（財報）", "NT$B", None, 2961.358288, None, "Verified", MOPS3Q + "：1–9 月營業收入合計 2,961,358,288 千元", "1H26＝累計 − 3Q26（v0.4.8 為公司公布 1.8458 兆）")
inp("ytd_gp", "1–3Q26 累計毛利（財報）", "NT$B", None, 143.800264, None, "Verified", MOPS3Q + "：1–9 月營業毛利淨額 143,800,264 千元", "v0.4.8 1H26 毛利以毛利率 4.92% × 營收推得 90.81")
inp("ytd_oi", "1–3Q26 累計營業利益（財報）", "NT$B", None, 89.471802, None, "Verified", MOPS3Q + "：1–9 月營業利益 89,471,802 千元", "v0.4.8 1H26 營業利益 57.3（公司 573 億）")
inp("ytd_ni", "1–3Q26 累計歸屬母公司淨利（財報）", "NT$B", None, 78.265833, None, "Verified", MOPS3Q + "：1–9 月母公司業主淨利 78,265,833 千元", "v0.4.8 1H26 49.84")
inp("ytd_eps", "1–3Q26 累計基本 EPS（財報）", "NT$", None, 20.03, None, "Verified", MOPS3Q + "：1–9 月基本每股盈餘 20.03 元（3Q26 單季 7.08；稀釋 19.12）", "1–3Q 加權股數＝ytd_ni ÷ ytd_eps（Q 頁 1H26、3Q26 EPS 換算用）")
inp("q4g", "4Q26 營收季增（對 3Q26 財報營收）", "%", -0.15, -0.07, 0.05, "Interested-party", SD1008 + "：法人估全年接近 4 兆（4Q 約 1.04 兆，季減約 7%）", "公司：GB300 為 4Q 主要動能、VR 4Q 小量；9 月月減 23%（出貨時點）")
inp("q_gm", "4Q26 毛利率", "%", 0.047, 0.050, 0.053, "Interested-party", FUGLE + "：全年利潤率維持 1H26 水準；2Q26 5.02%（公司）；3Q26 4.75%（MOPS）", KGI + "：2026F 4.9%")
inp("q_opx", "4Q26 營業費用 ÷ 營收", "%", 0.0165, 0.0175, 0.019, "Assumed", "2Q26 1.72%（新低）、1H26 1.81%（公司）；3Q26 1.87%（MOPS）", "—")
inp("q_nio", "4Q26 淨利 ÷ 營業利益", "%", 0.84, 0.87, 0.89, "Derived", "1H26 49.84 ÷ 57.3＝0.870；3Q26 28.42 ÷ 32.20＝0.883（MOPS）；FY2025 74.98 ÷ 87.5＝0.857（公司）", "業外收益與稅前利益：未找到（公開摘要未列）")
inp("q_sh", "股數（十億股；4Q26 EPS 換算、FY2027 起基數）", "十億股", None, "=sh_v", None, "Derived", "＝評價用股數 sh_v（2026-09-30 流通股數 4.0995，含 2026-08 GDR 現金增資 245 百萬股；MOPS）", "v0.4.8 為 1H26 淨利 49.84 ÷ EPS 12.93＝3.855（GDR 前）；1–3Q 加權 78.266 ÷ 20.03＝3.907；FY2025 3.855")
inp("q_shw", "1–3Q26 累計加權股數（參考；Q 頁各期改用淨利 ÷ 揭露 EPS）", "十億股", None, "=ytd_ni/ytd_eps", None, "Derived", "1–3Q26 淨利 ÷ 基本 EPS 20.03（MOPS）", "3Q26 單季 28.422 ÷ 7.08＝4.014")

sec("F. 營業費用、淨利係數、股數（FY2027 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.2, 0.4, 0.7, "Derived", "FY2026 錨點實測（Q 頁 B26）", "營業費用率 FY2025 2.9% → 2Q26 1.72%")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.002, 0.0, 0.002, "Assumed", "無", "營益率約 3%，±0.2 個百分點已是約 ±7% 的營業利益")
inp("nio_f", "淨利 ÷ 營業利益", "%", 0.75, 0.865, 0.89, "Derived", "同 q_nio（1H26 0.870、FY2025 0.857）", "低值＝券商隱含：凱基 FY2026 EPS 27.06 × 3.855 ÷（3.2% × 4,219）≈ 0.77、FY2027 ≈ 0.73（原因未找到）")
inp("sh_g", "股數年變動", "%", 0.0, 0.0, 0.005, "Assumed", "FY2025 3.855 → 1H26 3.855 → 2026-09-30 4.0995（2026-08 GDR 增資 245 百萬股；MOPS 股本）", "—")
inp("mf", "AI 部署係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年 AI IT 資本支出約 2 倍", "±20%")

sec("G. 共識、市場資料（只作 Recon 對帳，不作校準）")
inp("b_rev26", "券商 FY2026 營收（凱基 08-13，3Q 前）", "NT$B", None, 4219.196, None, "Interested-party", KGI, "3Q 只達法人預期 92%（工商時報 10-08）")
inp("b_eps26", "券商 FY2026 EPS（凱基 08-13）", "NT$", None, 27.06, None, "Interested-party", KGI, "—")
inp("b_rev27a", "券商 FY2027 營收（凱基 08-13）", "NT$B", None, 5220.407, None, "Interested-party", KGI, "—")
inp("b_rev27b", "券商 FY2027 營收（法人，10-08）", "NT$B", None, 5300.0, None, "Interested-party", CTEE + "（未具名）", "—")
inp("b_eps27a", "券商 FY2027 EPS（凱基 08-13）", "NT$", None, 31.75, None, "Interested-party", KGI, "—")
inp("b_eps27b", "券商 FY2027 EPS（法人，10-08）", "NT$", None, 32.09, None, "Interested-party", CTEE + "（未具名；目標價 400＝12.5x）", "FTNN 2026-10-09 同值")
inp("b_gm27", "券商 FY2027 毛利率（凱基）", "%", None, 0.047, None, "Interested-party", KGI, "營益率 3.2%")
inp("rk_sh", "三家 ODM 中廣達的 NVL72 櫃數份額（8 月調查）", "%", None, "=2525/(2600+2525+2350)", None, "Interested-party", "經濟日報 2026-09-10 引述美系券商（網址見 Sources）", "單月、三家合計（不含 Dell、Supermicro 等）；第二個量化來源：未找到")
inp("pe_fair_andy", "Andy 先驗：合理 P/E", "x", None, 15, None, "Assumed", "先驗_Andy_廣達_20261024 Q9b（Drive；不在本 repo）", "只作對照")

sec("H. 價格與估值")
inp("px", "股價（2026-11-20 收盤）", "NT$", None, 252.0, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（2382.TW；markets/invest_map/data/closes_20261109_20261120.csv）", "v0.4.10 為 2026-11-13 收盤 276.5；v0.4.9 為 2026-11-05 收盤 300；v0.4.4 為 2026-11-04 收盤 302.5（Yahoo Finance）")
inp("pe_ttm", "近 12 月 P/E（10-22）", "x", None, 14.31, None, "Interested-party", "Yahoo 股市 2382", "—")

sec("I. 目標價情境權重（Val 第 0 節用；Andy 可改）")
for s_, w_, nm_ in (("A", 0.3, "順利"), ("B", 0.5, "平平"), ("C", 0.2, "不如預期")):
    inp(f"tp_w{s_}", f"目標價情境權重：情境 {s_}（{nm_}）", "權重", None, w_, None, "Assumed",
        "Andy 可改（2026-10-25 目標價規格預設 A／B／C＝0.3／0.5／0.2）", "三個權重合計應為 1；v0.2 起用於 DCF 與 Comparable 的情境加權（Val 第 0 節）")

# ---------------- v0.2 設定與新增輸入（附加在 In 既有輸入之後，不位移既有列） ----------------
V2 = {'name': '廣達',
 'unit': 'NT$B',
 'shunit': '十億股',
 'cur': 'NT$',
 'shg': 'sh_g',
 'epsfmt': '0.00',
 'pxfmt': '#,##0',
 'keys': {'rev': 'rev', 'ni': 'ni', 'sh': 'sh_', 'eps': 'eps'},
 'roe': ('=AVERAGE(0.2186,0.2842,0.3119)', 'stockanalysis 比率頁（Return on Equity）：FY2023 21.86%、FY2024 28.42%、FY2025 31.19%', '單一來源；近 12 月 39.48%（同站）'),
 'cons_tp': (427.84, 'stockanalysis 個股頁（S&P Global）19 位分析師平均 427.84，頁面時間 2026-10-14', '第二來源：未找到'),
 'cons_feps': ('=323/11.31', 'stockanalysis 個股頁 2026-10-14：價格 323 ÷ Forward PE 11.31'),
 'peers': [('緯創（Wistron）', '3231.TW', '=9.21*176/178*168.5/176*171.0/168.5*147.0/171.0', '2026-11-20', 'stockanalysis.com 統計頁 Forward PE 9.21（2026-10-19 頁面，價格 178；共識前瞻 EPS＝178 ÷ 9.21）× 2026-11-04 收盤 176 ÷ 178 × 2026-11-05 收盤 168.5 ÷ 2026-11-04 收盤 176（Yahoo Finance 日線收盤 2026-11-05）；上一版 9.93（2026-09-29）；工作單 px1113：× 2026-11-13 收盤 171.0 ÷ 2026-11-05 收盤 168.5（Yahoo Finance 日線；共識 EPS 不變）；工作單 px1120：× 2026-11-20 收盤 147.0 ÷ 2026-11-13 收盤 171.0（Yahoo Finance 日線；共識 EPS 不變）'),
           ('緯穎（Wiwynn）', '6669.TW', '=11.73*1785/1880*1650/1785*1635.0/1650.0*1325.0/1635.0', '2026-11-20', 'stockanalysis.com 統計頁 Forward PE 11.73（2026-10-21 頁面，價格 1,880；共識前瞻 EPS＝1,880 ÷ 11.73）× 2026-11-04 收盤 1,785 ÷ 1,880 × 2026-11-05 收盤 1,650 ÷ 2026-11-04 收盤 1,785（Yahoo Finance 日線收盤 2026-11-05）；上一版 13.87（2026-10-02）；工作單 px1113：× 2026-11-13 收盤 1635.0 ÷ 2026-11-05 收盤 1650.0（Yahoo Finance 日線；共識 EPS 不變）；工作單 px1120：× 2026-11-20 收盤 1325.0 ÷ 2026-11-13 收盤 1635.0（Yahoo Finance 日線；共識 EPS 不變）'),
           ('鴻海（Hon Hai）', '2317.TW', '=11.94*240/250*235/240*241.0/235.0*210.0/241.0', '2026-11-20', 'stockanalysis.com 統計頁 Forward PE 11.94（2026-10-21 頁面，價格 250；共識前瞻 EPS＝250 ÷ 11.94）× 2026-11-04 收盤 240 ÷ 250 × 2026-11-05 收盤 235 ÷ 2026-11-04 收盤 240（Yahoo Finance 日線收盤 2026-11-05）；上一版 11.37（2026-10-19）；工作單 px1113：× 2026-11-13 收盤 241.0 ÷ 2026-11-05 收盤 235.0（Yahoo Finance 日線；共識 EPS 不變）；工作單 px1120：× 2026-11-20 收盤 210.0 ÷ 2026-11-13 收盤 241.0（Yahoo Finance 日線；共識 EPS 不變）'),
           ('英業達（Inventec）', '2356.TW', '=18.0*56.4/69.9*55/56.4*46.05/55.0*39.25/46.05', '2026-11-20', 'stockanalysis.com forward PE 18.0（2026-08-14，收盤 69.9）× 2026-11-04 收盤 56.4 ÷ 69.9 × 2026-11-05 收盤 55 ÷ 2026-11-04 收盤 56.4（Yahoo Finance 日線收盤 2026-11-05；共識 EPS 不變）；工作單 px1113：× 2026-11-13 收盤 46.05 ÷ 2026-11-05 收盤 55.0（Yahoo Finance 日線；共識 EPS 不變）；工作單 px1120：× 2026-11-20 收盤 39.25 ÷ 2026-11-13 收盤 46.05（Yahoo Finance 日線；共識 EPS 不變）'),
           ('Super Micro', 'SMCI', '=7.06*29.6/32.94*27.08/29.6*26.87/27.08*21.65/26.87', '2026-11-20', 'stockanalysis.com forward PE 7.06（2026-10-23，收盤 32.94）× 2026-11-04 收盤 29.6 ÷ 32.94 × 2026-11-05 收盤 27.08 ÷ 2026-11-04 收盤 29.6（Yahoo Finance 日線收盤 2026-11-05；共識 EPS 不變）；工作單 px1113：× 2026-11-13 收盤 26.87 ÷ 2026-11-05 收盤 27.08（Yahoo Finance 日線；共識 EPS 不變）；工作單 px1120：× 2026-11-20 收盤 21.65 ÷ 2026-11-13 收盤 26.87（Yahoo Finance 日線；共識 EPS 不變）')],
 'peer_note': 'AI 伺服器 ODM 同業：緯創、緯穎、鴻海、英業達、Super Micro（券商常用比較組）。工業富聯（601138.SS）為 A 股，依規則不列。非 A 股公司的同業名單不放中國 A 股（A 股有結構性溢價；Andy 2026-10-25 11:53）',
 'fwd_w': (0.16666666666666666, 0.8333333333333334),
 'fwd_note': '約 2027-10 時的未來 12 月 EPS ≈ 2／12 × FY2027＋10／12 × FY2028（會計年度＝日曆年）',
 'pe10': None,
 'px_note': '現價＝In 頁 px（2026-11-20 收盤；Yahoo Finance）',
 'method': 'DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；'
           'EV 加淨現金與投資、減非控制權益 ÷ 股數，以股權成本推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）。β 為自算產業 β（台灣伺服器／ODM 同業 6 家無槓桿 β 中位數，Blume 調整）依廣達 D/E 重新加槓桿，股權成本含台灣國家風險溢酬。'
           'ODM 營運資金占營收增量約 16%，營收高成長年度 FCFF 偏低。Comparable：緯創、緯穎、鴻海、英業達、Super Micro 前瞻 P/E 中位數；部分價格為 8–10 月初，Super Micro 低倍數（約 '
           '7x）反映會計與治理折價，偏誤方向不明確。情境對應：A＝順利、B＝平平、C＝不如預期（原顆數情境）。',
 'readme_val': '估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.4 標準版：無槓桿自由現金流 FCFF 以 WACC 折現，FY2027–FY2032 明確期＋終值，三情境權重 0.3／0.5／0.2，推到 12 個月後；明細見 DCF 頁）＋0.5 × Comparable 目標價（緯創、緯穎、鴻海、英業達、Super Micro 前瞻 P/E 中位數 × '
               '12 個月後前瞻 EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解（EPS 因素、倍數因素）、DCF 價格帶、十年 P/E 分位檢查（只作檢查）。',
 'readme_add': ['v0.2（2026-10-25）：(1) PL 頁最下方新增延伸表，三情境延伸到 FY2032；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt；淨利率由 FY2029 收斂到 A＝FY2029、B＝FY2029 '
                '與十年平均的中點、C＝十年平均；十年平均淨利率未找到，依工作單以 FY2029 × 0.8 替代，Assumed；PL 延伸表灰底）。(2) Val 第 0 節目標價＝DCF 與 Comparable 加權（tp_w_dcf＝0.5）；v0.1.1 的「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」保留，不再是目標價。(3) Sens '
                '新增目標價參數（tp_r ±1pt、tp_g ±1pt、tp_w_dcf 0.4／0.8）。(4) Recon 新增目標價對帳。(5) 現價：10-23 收盤未找到（Yahoo 股市、財報狗於 2026-10-25 仍為 10-22 或更早；markets/invest_map/data/prices.csv 亦為 10-22），依工作單沿用 '
                '2026-10-22 收盤 322。 新增內容一律放在各頁既有內容之後，FY2025–FY2029 既有數值不變。',
                '情境對應：A＝順利（原始顆數）、B＝平平（CY2028 顆數 ×0.8、CY2029 ×0.85）、C＝不如預期（CY2028–29 ×0.6），即原本的三個顆數情境。三情境在 FY2028 前完全相同（只差顆數係數，從 CY2028 起），DCF 三情境仍照算，差異來自 FY2028 之後（含 FY2030 起的收斂法）。',
                '先驗：v0.1 的 Andy 合理 P/E 對照保留不動，不進目標價；本版未新增先驗。']}
sec("J. 目標價（DCF 與 Comparable 加權）與收斂法參數（v0.2 新增；黃底＝Assumed，Andy 可改）")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.4 起不再用於 DCF，DCF 永續成長率見 J2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（2026-10-25 11:53 改為 0.5：DCF／Comparable 各半）", "Sens 頁 0.4／0.8")
inp("fade_gA", "情境 A（順利）：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂，FY2032 達到")
inp("fade_gB", "情境 B（平平）：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C（不如預期）：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("nim10_f", "十年平均淨利率的替代：最後一年（FY2029）淨利率 ×（本值）", "x", None, 0.8, None, "Assumed", "十年（2016–2025）平均淨利率：未找到（免費資料商只到近五年）；依工作單以最後一年 × 0.8 替代", "淨利率收斂目標：A＝FY2029、B＝FY2029 與替代值的中點、C＝替代值（PL 延伸表）")
for s_, d_ in (("A", "＝本情境 FY2029 淨利率"), ("B", "＝FY2029 淨利率與十年平均替代值（FY2029 × nim10_f）的中點"), ("C", "＝十年平均替代值（FY2029 × nim10_f）")):   # v0.4.3：情境驅動對照補列（第三輪修正）
    inp(f"fade_m{s_}", f"情境 {s_}（{dict(A='順利', B='平平', C='不如預期')[s_]}）：FY2032 淨利率收斂目標（{d_}）", "%", None, "=0", None, "Derived", "PL 延伸表本情境「收斂目標：FY2032 淨利率」列（公式於建置時連結；由 nim10_f 推導）", "只引用、不另設假設")
inp("cons_tp", "市場共識目標價（賣方平均）", V2["cur"], None, V2["cons_tp"][0], None, "Interested-party", V2["cons_tp"][1], V2["cons_tp"][2])
inp("cons_feps", "共識前瞻 12 月 EPS（＝價格 ÷ 前瞻 P/E）", V2["cur"], None, V2["cons_feps"][0], None, "Interested-party", V2["cons_feps"][1], "賣方共識，只作對帳與差距拆解，不作校準")
# v0.4：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0）。評價日沿用 v0.2 DCF 基準日 2026-12-31；資產負債為 2Q26（2026-06-30）
SA_BS = "stockanalysis（S&P Global）廣達季資產負債表 2Q26（2026-06-30，TWD 百萬）https://stockanalysis.com/quote/tpe/2382/financials/balance-sheet/?p=quarterly（2026-11-05 讀取）"
SA_CF = "stockanalysis（S&P Global）廣達年度現金流量表 FY2023–FY2025（TWD 百萬）https://stockanalysis.com/quote/tpe/2382/financials/cash-flow-statement/（2026-11-05 讀取）"
SA_IS = "stockanalysis（S&P Global）廣達年度損益表 FY2023–FY2025（TWD 百萬）https://stockanalysis.com/quote/tpe/2382/financials/income-statement/（2026-11-05 讀取）"
SA_BY = "stockanalysis（S&P Global）廣達年度資產負債表 FY2023–FY2025 https://stockanalysis.com/quote/tpe/2382/financials/balance-sheet/（2026-11-05 讀取）"
NO2 = "v0.4.8（2026-06-30，stockanalysis）："
_FD = FD.in_rows(dict(
    date="2026-12-31（同 v0.2 DCF 基準日）", ccy="NT$", amt="NT$B", shu="十億股",
    rf=(0.0198, "TradingEconomics「Taiwan 10Y Government Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）",
        "經濟日報 2026-08-21 引述彭博：下半年 10 年期公債殖利率上看近 2%（https://money.udn.com/money/story/5613/9704659）；TradingEconomics 2026-07-23 1.82%（三年新高）", "無風險利率（台灣 10 年期公債殖利率，2026-11-04；新台幣計價）"),
    rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
           "工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」rf＝美國 10 年期 5.00%＋CRP、g＝MIN(3%, 5%)；基準維持當地利率＋固定匯率"),
    beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                "自算產業 β：TW 伺服器／ODM 同業 6 家中位數（2382 2317 6669 3231 2356 4938；Yahoo Finance 月報酬 2021-11～2026-10，對台灣加權指數（^TWII）迴歸，Hamada 去槓桿、現金修正）無槓桿 β 0.69，Blume 調整後 βU 0.792（In 頁 beta_u）；依廣達 D/E（市值；In 頁 beta_de）與 tax_w 以 Hamada 重新加槓桿：βL＝βU ×（1＋(1−t) × D/E）",
                "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.4.2 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
    erp=(0.04, 0.05, 0.06, "工作單 2026-11-05 預設 5%（同 SpaceX、Alphabet）；非美國市場另加國家風險溢酬（Andy 2026-11-05 20:45）"),
    crp=(0.0078, "Verified", "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 更新：Taiwan（Moody's Aa3）國家風險溢酬 0.78%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）",
         "同表：成熟市場 ERP 4.23%、台灣總 ERP 5.01%；本模型 ERP 用工作單 5%，再加 CRP 0.78%（不設股權成本下限）"),
    kd=("=8.827/((235.287+322.496)/2)", "Derived", SA_IS + "：FY2025 利息費用 8,827 ÷ 平均總債務（FY2024 235,287、FY2025 322,496；" + SA_BY + "）", "含租賃負債；債務多為短期營運資金借款，與現金部位相當"),
    tax_w=("=(0.2173+0.1761+0.2045)/3", "Derived", SA_IS + "：有效稅率 FY2023 21.73%、FY2024 17.61%、FY2025 20.45%（所得稅 11,243／12,884／19,487 ÷ 稅前 51,731／73,167／95,273）",
           "NOPAT 亦用本稅率（PL 只有「淨利 ÷ 營業利益」一個係數，未拆業外與稅；台灣營所稅法定 20%）"),
    debt=("=303.85949+27.594389+20.11+(56.578932-27.594389)+0.021", "Verified", MOPSBS + "：短期借款 303,859,490＋應付公司債（非流動；第五次海外可轉債）27,594,389＋長期借款 20,110,000 千元；另加一年內到期部分（MOPS 摘要未單列、含在其他流動負債；9-30 資料商季表未取得〔stockanalysis 最新 2026-06-30〕）：(a) 第四次海外可轉債（US$10 億，2024-09-16 發行，持有人賣回日 2027-09-16，於 9-30 轉列流動；鉅亨 https://news.cnyes.com/news/id/5712723）以 114/12/31 應付公司債 56,578,932 − 115/09/30 非流動 27,594,389＝28.985 估計（Derived；未計攤銷與匯率，誤差約 ±1–2 十億元）；(b) 其他一年內到期 0.021 沿用 6-30 stockanalysis",
          NO2 + "總債務 430,483 − 租賃（短期借款 339,939、一年內到期 21、長期借款 76,332）＝416.292；口徑核對：FY2025 stockanalysis 短期債務 241,724＝MOPS 短借、長期債務 56,579＝MOPS 應付公司債"),
    lease=("=2.456405+12.643987", "Verified", MOPSBS + "：租賃負債 流動 2,456,405＋非流動 12,643,987", NO2 + "2,346＋11,845＝14.191"),
    cash=("=280.84833+16.069416+15.053384", "Verified", MOPSBS + "：現金及約當現金 280,848,330＋FVTPL－流動 16,069,416＋FVOCI－流動 15,053,384（對應 stockanalysis「現金及短期投資」；FY2025 此口徑 202.6 vs stockanalysis 204.3）；含 2026-08 GDR 增資所得", NO2 + "現金及短期投資 328,301"),
    inv=("=3.776406+12.08662+6.72513+0.201415", "Verified", MOPSBS + "：FVTPL－非流動 3,776,406＋FVOCI－非流動 12,086,620＋攤銷後成本－非流動 6,725,130＋權益法投資 201,415（對應 stockanalysis「長期投資」；FY2025 此口徑 15.1 vs 16.8）", NO2 + "長期投資 22,151；Sens 測不計"),
    mi=("=12.407136-((1-qs_hold)*qs_eq+qs_mi)+(1-qs_hold)*qs_sh*qs_px+(tm_sh-tm_hold)*tm_px", "Derived",
        "上市子公司少數股權用市值、其餘用帳面（第三輪修正，Andy 2026-11-05 23:16 定案）：" + MOPSBS + "：非控制權益帳面 12,407,136 千元（v0.4.8 為 6-30 12,192 百萬元） − 廣明（6188）集團少數股權帳面（廣明歸屬母公司權益 × (1 − 廣達持股)＋廣明本身的非控制權益〔主要為達明少數股東〕）＋ 廣明少數股權市值 ＋ 達明（4585）少數股權市值；In 頁 K2 節 qs_*／tm_*",
        "其餘子公司少數股權（差額約 1.0）維持帳面；股價與廣達 px 同日（2026-11-20 收盤；v0.4.10 為 11-13、v0.4.9 為 11-05）"),
    stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPSBS + "（v0.4.9 起；v0.4.8 為 2026-06-30 stockanalysis）",
              div=("=0", "Derived", "FY2025 盈餘現金股利每股 15.6 元已於 2026-08-28 發放（除息日 07-16，stockanalysis https://stockanalysis.com/quote/tpe/2382/dividend/），在資產負債表日 2026-09-30 之前，已反映在 9-30 現金；stub 期（09-30～12-31）不再扣",
                   "廣達一年配息一次，評價日前無其他已宣告股利；買回無（v0.4.8 以 6-30 為資產負債表日時扣 15.6 × 股數）")),
    dps=("=15.6/Q!B14*Q!F13", "Assumed", "評價日 2026-12-31 到目標時點 2027-12-31 之間配發一次年度股利（FY2026 盈餘；2026 年除息日 07-16，stockanalysis）；金額＝FY2025 配發率（現金股利 15.6 ÷ EPS 19.45）× FY2026 EPS 錨點（Q!F13）",
         "stockanalysis 股利：FY2023 9.0、FY2024 13.0、FY2025 15.6 元（https://stockanalysis.com/quote/tpe/2382/statistics/）"),
    sh=("=41.076274/10-0.008108885", "Verified", MOPSBS + "：普通股股本 41,076,274 千元 ÷ 面額 10 元＝4.1076 十億股，減庫藏股 8,108,885 股＝4.0995 十億股（預收股本：摘要未列）。股本較 114 年底 38,626,274 千元增加 2,450,000 千元＝245 百萬股，為 2026-08 GDR（全球存託憑證）現金增資 49 百萬單位 × 每單位 5 股（工商時報 https://www.ctee.com.tw/news/20260730701021-430201），不是可轉債轉換", "v0.4.8 為 q_sh＝3.855（GDR 前）；可轉債（第四、五次）未轉換部分仍在債務，潛在稀釋未計入"),
    fc_da=("=12.081/2123.689", "=(11.048/1085.611+11.294/1410.756+12.081/2123.689)/3", "=11.048/1085.611", "Derived",
           SA_CF + "：折舊攤銷 11,048／11,294／12,081 ÷ 營收 1,085,611／1,410,756／2,123,689（" + SA_IS + "）近三年平均", "低＝FY2025、高＝FY2023（營收擴張使比例下降）"),
    fc_cx=("=14.757/2123.689", "=(8.832/1085.611+13.132/1410.756+14.757/2123.689)/3", "=13.132/1410.756", "Derived",
           SA_CF + "：資本支出 8,832／13,132／14,757 ÷ 同年營收，近三年平均", "近 12 月（至 2Q26）資本支出 28,910，美國、墨西哥、台灣伺服器產能擴充（stockanalysis）；Sens 用 fc_cx_d ±1pt"),
    fc_cx_ss=("=MAX(fc_cx,fc_da_ss*(1+g_tv))", "Derived", "長期穩態：資本支出 ≥ 折舊 ×（1＋g）（規格一致性檢查）", "近三年資本支出與折舊大致相當"),
    fc_wc=(0.10, "=((262.076+123.764-168.322-80.743)/1085.611+(372.909+261.886-282.782-89.568)/1410.756+(496.655+512.946-535.232-107.125)/2123.689)/3", 0.20, "Derived",
           SA_BY + "：營運資金＝應收＋存貨 − 應付 − 合約負債（預收）；FY2023 262,076＋123,764 − 168,322 − 80,743、FY2024 372,909＋261,886 − 282,782 − 89,568、FY2025 496,655＋512,946 − 535,232 − 107,125，各 ÷ 同年營收後平均（12.6%、18.6%、17.3%）",
           "2Q26 應收 768,793＋存貨 790,184 − 應付 1,030,901（季資產負債表）；Sens 低／高 10%／20%（Assumed）"),
))
_FD[0] = ("sec", "J2. 折現率與無槓桿自由現金流（標準版 DCF；tools/fcff_dcf.py；評價日 2026-12-31；黃底＝Andy 可改）")
rows += _FD
inp("beta_u", "產業無槓桿 β（採用）：自算 TW 伺服器／ODM 同業中位數 Blume 調整（0.67 × 中位數＋0.33）", "x", None, 0.792, None, "Analogy",
    "自算產業 β：TW 伺服器／ODM 同業 6 家（2382 2317 6669 3231 2356 4938）中位數（Yahoo Finance 含股利調整月收盤價 2021-11～2026-10 共 60 個月，對台灣加權指數迴歸，Hamada 去槓桿、現金修正）0.69 → Blume 調整 0.792",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；本組維持 0.792（工作單第二輪修正：只改 Sens 規則）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v+mi_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v ＋ 非控制權益市值 mi_v)", "與 WACC 權重同一口徑；第三輪修正：合併 EV 含子公司 100%，E＝母公司市值＋非控制權益市值（主控決定）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代 v0.4.1 的低＝中位數 × 0.8 再 Blume、高＝未調整中位數")
sec("K2. 上市子公司少數股權市值（非控制權益 mi_v 用；v0.4.3 第三輪修正新增：上市子公司用市值、非上市用帳面；股價與 px 同日 2026-11-20）")
inp("qs_hold", "廣達持有廣明（6188）比例（直接＋達啟投資）", "%", None, 0.3022, None, "Interested-party", "CMoney 廣明分析：廣達直接持有 29.78%、經達啟投資 0.44%，合計 30.22%，與廣明編製合併報表（網址見 Sources 頁）", "Simply Wall St 6188 股東表：Quanta Computer 82,881,664 股（29.8%）（網址見 Sources 頁；2026-11-06 讀取）；廣達 2Q26 合併財報子公司附註本次未直接讀取")
inp("qs_sh", "廣明流通股數", "十億股", None, 0.27836, None, "Verified", "stockanalysis 6188 季資產負債表 2Q26：流通股數 278.36 百萬股（https://stockanalysis.com/quote/tpex/6188/financials/balance-sheet/?p=quarterly；2026-11-06 讀取）", "Simply Wall St 股東表合計約 278.4 百萬股")
inp("qs_px", "廣明股價（2026-11-20 收盤）", "NT$", None, 39.45, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（6188.TWO；與 px 同日；`closes_20261109_20261120.csv`）", "與 px 同日；v0.4.10 為 2026-11-13 收盤 50.1；v0.4.9 為 2026-11-05 收盤 51.5；v0.4.4 為 2026-11-04 收盤 54.6（Yahoo Finance）")
inp("qs_eq", "廣明歸屬母公司權益（2Q26）", "NT$B", None, 12.747, None, "Verified", "stockanalysis 6188 季資產負債表 2Q26：Total Common Equity 12,747（TWD 百萬）（同上網址）", "廣達合併報表中廣明少數股權帳面 ≈ 本值 × (1 − qs_hold)（近似）")
inp("qs_mi", "廣明本身的非控制權益（2Q26；主要為達明少數股東）", "NT$B", None, 2.345, None, "Verified", "stockanalysis 6188 季資產負債表 2Q26：Minority Interest 2,345（TWD 百萬）（同上網址）", "—")
inp("tm_sh", "達明（4585）流通股數", "十億股", None, 0.10461, None, "Verified", "stockanalysis 4585 統計頁：流通股數 104.61 百萬股（https://stockanalysis.com/quote/tpe/4585/statistics/；2026-11-06 讀取）", "Simply Wall St 股東表合計約 104.6 百萬股")
inp("tm_hold", "廣達集團持有達明股數（經廣明）", "十億股", None, 0.069757, None, "Interested-party", "Simply Wall St 4585 股東表：Quanta Storage 69,757,000 股（66.7%）、OMRON 9.46%（網址見 Sources 頁；2026-11-06 讀取）", "廣達直接持股：未找到（股東表未列）；若有直接持股，非控制權益市值會略低")
inp("tm_px", "達明股價（2026-11-20 收盤）", "NT$", None, 171.0, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（4585.TW；與 px 同日；`closes_20261109_20261120.csv`）", "與 px 同日；v0.4.10 為 2026-11-13 收盤 213.5；v0.4.9 為 2026-11-05 收盤 220；v0.4.4 為 2026-11-04 收盤 231（Yahoo Finance）")

_OVR = dict(kv.split("=") for kv in os.environ.get("QUANTA_OVR", "").split(";") if kv)
r = 4
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in _OVR:   # v0.4.7：敏感度快照（quanta/sens_quanta.py）以環境變數 QUANTA_OVR 把輸入改為敏感度低／高值；正式建置不設
        base = {"lo": lo, "hi": hi}.get(_OVR[key]) if _OVR[key] in ("lo", "hi") else base * float(_OVR[key].lstrip("x"))   # lo／hi＝敏感度低／高欄；x0.8＝基準 × 0.8
        assert base is not None, (key, _OVR[key])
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
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣；股數為十億股）。藍字＝輸入；黑字＝公式。實績取自廣達法說摘要、財報新聞與月營收"
Q["A2"] = "FY2026 錨點（v0.4.9 起）＝1–3Q26 財報實績（MOPS t164sb04）＋4Q26 假設（毛利率、營業費用率、淨利 ÷ 營業利益；4Q 營收＝3Q26 財報營收 × (1＋季增)）。1H26＝1–9 月累計 − 3Q26。FY2025 毛利與營業利益由公司揭露的比率 × 營收推得。股數：1H26、3Q26 用各期加權（淨利 ÷ 揭露 EPS），4Q26 用 9-30 流通股數（含 GDR），FY2026 用各季加權、FY2027 起以 9-30 期末股數為基數"
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（財報實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "FY2025：" + UAN25 + "；1H26：" + FUGLE
S2 = "1H26＝1–9 月累計 − 3Q26；3Q26：" + MOPS3Q
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(C{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    Q.cell(r, 7, tag); Q.cell(r, 8, s1); Q.cell(r, 9, s2)
qrow(4, "營收", {"B": 2123.689, "C": "=ytd_rev-q3_rev", "D": "=q3_rev", "E": "=D4*(1+q4g)"}, tag="Verified／Interested-party（4Q 季增）", s2="FY2025 2,123.689（凱基）；1H26＝1–9 月 2,961.358 − 3Q26 1,115.545（MOPS）")
qrow(5, "毛利", {"B": "=B4*0.0698", "C": "=ytd_gp-q3_gp", "D": "=q3_gp", "E": "=E4*q_gm"}, tag="Derived／Verified／Assumed（4Q）", s2="FY2025 毛利率 6.98%（公司）；1H26＝1–9 月 143.800 − 3Q26 53.024（MOPS）")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEF"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="—")
qrow(7, "營業費用", {"B": "=B5-B8", "C": "=C5-C8", "D": "=D5-D8", "E": "=E4*q_opx"}, tag="Derived（毛利 − 營業利益）／Assumed（4Q）")
qrow(8, "營業利益", {"B": "=B4*0.0412", "C": "=ytd_oi-q3_oi", "D": "=q3_oi", "E": "=E5-E7"}, tag="Derived／Verified", s2="FY2025 營益率 4.12%；1H26＝1–9 月 89.472 − 3Q26 32.204（MOPS）")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEF"}, fmt="0.00%", ann="", tag="Derived", s1="—", s2="—")
qrow(10, "歸屬母公司淨利", {"B": 74.98, "C": "=ytd_ni-q3_ni", "D": "=q3_ni", "E": "=E8*q_nio"}, tag="Verified／Derived（4Q）", s2="1H26＝1–9 月 78.266 − 3Q26 28.422（MOPS）；2Q26 28.65、2Q26 EPS 7.43")
qrow(11, "淨利 ÷ 營業利益（含業外、稅、非控制權益）", {c: f"={c}10/{c}8" for c in "BCDEF"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="—")
qrow(12, "股數（十億股）", {"B": "=74.98/19.45", "C": "=C10/C14", "D": "=D10/D14", "E": "=q_sh"}, ann="=(2*C12+D12+E12)/4", tag="Derived", s2="1H26＝淨利 ÷ 揭露 EPS 12.93（3.855）；3Q26＝28.422 ÷ 7.08（4.014）；4Q26＝9-30 流通股數 4.0995（含 GDR）；FY2026＝各季加權（1H26 兩季 × 3.855＋3Q26 4.014＋4Q26 4.0995）÷ 4（Derived，約 3.956）；FY2027 起基數＝9-30 期末股數 q_sh")
qrow(13, "EPS", {c: f"={c}10/{c}12" for c in "BCDE"}, fmt="0.00", ann="=F10/F12", tag="Derived", s1="淨利 ÷ 股數", s2="—")
qrow(14, "  公司揭露 EPS", {"B": 19.45, "C": 12.93, "D": 7.08}, fmt="0.00", ann="", tag="Verified", s2="2Q26 7.43；3Q26 7.08、1–9 月 20.03（MOPS）；1H26 12.93（公司公布；1–9 月 − 3Q 得 12.95，各期加權股數不同故不相減）")
qrow(15, "AI 伺服器營收（＝營收 × 伺服器占比 × AI 占伺服器）", {"B": "=B4-F16/(1+g_nai26)"}, ann="=F4*srv_26*ais_26", tag="Derived／Interested-party", s1="公司比例（In 頁 C 節）；FY2025＝營收 − FY2026 非 AI ÷（1＋非 AI 年增）", s2="各季與年度 AI 營收金額未揭露：未找到")
qrow(16, "非 AI 營收（一般伺服器、筆電、其他）", {"B": "=F16/(1+g_nai26)"}, ann="=F4-F15", tag="Derived／Assumed（FY2025）", s1="—", s2="—")
Q.cell(18, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
Q.cell(19, 1, "FY2026 營收年增"); Q["B19"] = "=F4/B4-1"
Q.cell(20, 1, "FY2026 營業費用年增"); Q["B20"] = "=F7/B7-1"
Q.cell(21, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；In 頁 phi 的依據）"); Q["B21"] = "=B20/B19"
Q.cell(22, 1, "FY2026 營收 ÷ 凱基（08-13，3Q 前）− 1"); Q["B22"] = "=F4/b_rev26-1"
Q.cell(23, 1, "FY2026 EPS ÷ 凱基 − 1"); Q["B23"] = "=F13/b_eps26-1"
Q.cell(24, 1, "AI 伺服器營收 FY2026 年增（隱含；公司說三位數）"); Q["B24"] = "=F15/B15-1"
for rr in range(19, 25): Q[f"B{rr}"].number_format = "0.0%" if rr != 21 else "0.00"
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("ni", 10), ("sh", 12), ("eps", 13), ("ai", 15), ("nai", 16)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$F${rr}")
Q.column_dimensions["A"].width = 60
for c in "BCDEF": Q.column_dimensions[c].width = 15
Q.column_dimensions["G"].width = 26; Q.column_dimensions["H"].width = 90; Q.column_dimensions["I"].width = 70
Q.freeze_panes = "B4"

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G"}
BU = (2026, 2027, 2028, 2029)
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
_mfy = lambda m, y: m[y] if isinstance(m, dict) else m   # Siliconomics v0.13：mf 可為年別 dict（Sens「Wattonomics 錨定」案例）；預設字串不變
DEFP = dict(scn="A", rel="rel", cs="cs", keep="keep", vpg="vpg", mf="1", gn="g_nai", d="d_ai", vrd="vrd", opxa="0", nio="nio_f")
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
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
    sec_("A. AI 部署與整櫃組裝市場（D 欄＝FY2026 校準年；E–G＝FY2027–FY2029）")
    row("itc", "AI IT 資本支出 × 情境顆數係數", "US$B", {c_(y): f"=itc_{y % 100}*{umx(y, s)}" + ("" if y == 2026 else f"*{_mfy(P['mf'], y)}") for y in BU})
    row("itpg", "每 GW IT 資本支出", "US$B", {"D": "=itpg_gb*(1-vr26)+itpg_vr*vr26", **{c_(y): "=itpg_vr" for y in BU[1:]}})
    row("gw", "部署 GW（IT 電力）", "GW", {c_(y): f"={c_(y)}{R['itc']}/{c_(y)}{R['itpg']}" for y in BU}, fmt="0.0")
    row("vpg", "每 GW ODM 整櫃價值", "US$B/GW", {"D": "=(racks_gb*odm_gb*(1-vr26)+racks_vr*odm_vr*vr26)/1000", "E": "=racks_vr*odm_vr/1000",
                                                  **{c_(y): f"=$E{r}*{P['vpg']}_{y % 100}" for y in BU[2:]}}, fmt="0.00",
        note="架數 × ODM 每櫃價格；含 ASIC 機架（Assumed：每 GW 價值相同）")
    row("mku", "AI 伺服器組裝市場（ODM 價，美元）", "US$B", {c_(y): f"={c_(y)}{R['gw']}*{c_(y)}{R['vpg']}" for y in BU}, fmt="#,##0.0")
    row("mkn", "AI 伺服器組裝市場（新台幣）", "NT$B", {c_(y): f"={c_(y)}{R['mku']}*fx" for y in BU}, fmt="#,##0.0")
    row("sh0", "廣達有效份額（FY2026 校準）＝ AI 伺服器營收 ÷ 市場", "%", {"D": f"=a26_ai/D{R['mkn']}"}, fmt="0.0%",
        note="Derived：分子為公司伺服器占比 × AI 占比 × 營收；分母含 ASIC、HGX 機架，所以低於整櫃櫃數份額")
    row("rel", "份額相對值（÷ FY2026）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}" for y in BU[1:]}}, fmt="0.00")
    row("sh", "廣達有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("aiv", "AI 伺服器毛額價值（買賣模式下的營收）", "NT$B", {c_(y): f"={c_(y)}{R['mkn']}*{c_(y)}{R['sh']}" for y in BU}, fmt="#,##0.0")
    row("cs", "客供比例", "%", {"D": "=0", **{c_(y): f"={P['cs']}_{y % 100}" for y in BU[1:]}}, fmt="0.0%",
        note="FY2026 的少量客供已含在錨點與校準份額內，記為 0")
    row("ai", "AI 伺服器營收", "NT$B", {"C": "=a25_ai", **{c_(y): f"={c_(y)}{R['aiv']}*(1-{c_(y)}{R['cs']})" for y in BU}}, fmt="#,##0.0")
    sec_("B. 非 AI 與合計")
    row("nai", "非 AI 營收（一般伺服器、筆電、其他）", "NT$B", {"C": "=a25_nai", "D": "=a26_nai", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gn']}{y % 100})" for y in BU[1:]}}, fmt="#,##0.0")
    row("rev", "營收", "NT$B", {c_(y): f"={c_(y)}{R['ai']}+{c_(y)}{R['nai']}" for y in FYS}, fmt="#,##0.0")
    row("gsv", "  雲端伺服器：一般伺服器", "NT$B", {"C": f"=srv_25*C{R['rev']}-C{R['ai']}", "D": f"=srv_26*D{R['rev']}-D{R['ai']}", **{c_(y): f"={c_(y - 1)}{r}*(1+g_gs{y % 100})" for y in BU[1:]}}, fmt="#,##0.0", note="2025、2026＝伺服器占比 × 營收 − AI 伺服器")
    row("srv", "雲端伺服器營收（AI＋一般伺服器）", "NT$B", {c_(y): f"={c_(y)}{R['ai']}+{c_(y)}{R['gsv']}" for y in FYS}, fmt="#,##0.0", note="公司產品別：雲端伺服器")
    row("nb", "筆電營收", "NT$B", {"C": f"=nbsh_25*C{R['rev']}", "D": f"=nbsh_26*D{R['rev']}", **{c_(y): f"={c_(y - 1)}{r}*(1+g_nb{y % 100})" for y in BU[1:]}}, fmt="#,##0.0", note="公司產品別：筆電")
    row("oth", "其他營收（EV、穿戴、物聯網等；＝非 AI − 筆電 − 一般伺服器）", "NT$B", {c_(y): f"={c_(y)}{R['nai']}-{c_(y)}{R['nb']}-{c_(y)}{R['gsv']}" for y in FYS}, fmt="#,##0.0")
    row("segchk", "檢查：分部合計 − 合併營收", "NT$B", {c_(y): f"={c_(y)}{R['srv']}+{c_(y)}{R['nb']}+{c_(y)}{R['oth']}-{c_(y)}{R['rev']}" for y in FYS}, fmt="0.000")
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("aish", "AI 伺服器 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['ai']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("pgw", "每 GW 廣達 AI 伺服器營收", "US$B/GW", {c_(y): f"={c_(y)}{R['ai']}/fx/{c_(y)}{R['gw']}" for y in BU}, fmt="0.00")
    row("rk", "隱含廣達出貨櫃數（毛額價值 ÷ ODM 每櫃價格；NVL72 等值）", "千櫃",
        {"D": f"=D{R['aiv']}/fx/(odm_gb*(1-vr26)+odm_vr*vr26)", **{c_(y): f"={c_(y)}{R['aiv']}/fx/odm_vr" for y in BU[1:]}}, fmt="#,##0.0",
        note="十億美元 ÷ 百萬美元 ＝ 千櫃；FY2028 起若每 GW 價值改變，每櫃價格仍以 VR200 換算（參考）")
    sec_("C. 損益")
    row("gmn", "其他營收毛利率 ＝ 錨點毛利率 − 差距 × AI 占比（FY2026 校準）", "%", {"D": f"=a26_gp/D{R['rev']}-{P['d']}*D{R['aish']}"}, fmt="0.00%",
        note="Derived：讓 FY2026 毛利率等於錨點；AI 毛利率（毛額基礎）＝其他 + 差距（差距為負）")
    row("gai", "AI 伺服器毛利 ＝ AI 毛利率 × 毛額價值 ×（1 − 客供 ×（1 − 保留比例））", "NT$B",
        {c_(y): f"=($D${R['gmn']}+{P['d']}" + ("" if y == 2026 else f"+{P['vrd']}") + f")*{c_(y)}{R['aiv']}*(1-{c_(y)}{R['cs']}*(1-{P['keep']}))" for y in BU}, fmt="#,##0.00",
        note="客供部分不計營收，但大部分毛利金額保留（keep）；FY2027 起加 VR 稀釋 vrd")
    row("gp", "毛利", "NT$B", {"C": "=a25_gp", "D": "=a26_gp", **{c_(y): f"=$D${R['gmn']}*{c_(y)}{R['nai']}+{c_(y)}{R['gai']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("gm", "毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.00%")
    row("gma", "AI 伺服器毛利率（營收基礎）", "%", {c_(y): f"={c_(y)}{R['gai']}/{c_(y)}{R['ai']}" for y in BU}, fmt="0.00%",
        note="客供比例上升 → 營收基礎毛利率上升")
    row("opb", "營業費用（基準路徑）", "NT$B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,phi*{c_(y)}{R['g']}))" for y in BU[1:]}}, fmt="#,##0.0")
    row("opx", "營業費用", "NT$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("oi", "營業利益", "NT$B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS}, fmt="#,##0.0")
    row("oim", "營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.00%")
    row("nio", "淨利 ÷ 營業利益", "%", {"C": "=a25_ni/a25_oi", "D": "=a26_ni/a26_oi", **{c_(y): f"={P['nio']}" for y in BU[1:]}}, fmt="0.0%")
    row("ni", "歸屬母公司淨利", "NT$B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"={c_(y)}{R['oi']}*{c_(y)}{R['nio']}" for y in BU[1:]}}, fmt="#,##0.0")
    row("sh_", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", **{c_(y): (f"=q_sh*(1+sh_g)" if y == 2027 else f"={c_(y - 1)}{r}*(1+sh_g)") for y in BU[1:]}}, fmt="0.000")   # v0.4.9：FY2026 為全年加權股數（Q!F12），FY2027 起以 9-30 期末股數 q_sh 為基數（工程決定 2026-11-15）
    row("eps", "EPS", "NT$", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['sh_']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 廣達損益（十億新台幣；EPS 新台幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1–3Q26 財報實績＋4Q26 假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2026–FY2027 三情境相同（顆數係數從 CY2028 開始）"
PB = {}; r0 = 72
SCN_T = {"A": "情境 A：原始顆數（顆數係數 1.0；v0.12 起本庫基準＝情境 B）", "B": "情境 B：CY2028 顆數 ×0.8、CY2029 ×0.85", "C": "情境 C：CY2028–29 顆數 ×0.6"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("srv", "  雲端伺服器", "NT$B", "#,##0.0"), ("ai", "    AI 伺服器營收", "NT$B", "#,##0.0"),
                                ("nb", "  筆電", "NT$B", "#,##0.0"), ("oth", "  其他", "NT$B", "#,##0.0"), ("nai", "  非 AI 營收（一般伺服器＋筆電＋其他）", "NT$B", "#,##0.0"), ("aish", "  AI 伺服器 ÷ 營收", "%", "0.0%"), ("gp", "毛利", "NT$B", "#,##0.0"),
                                ("gm", "毛利率", "%", "0.00%"), ("oim", "營業利益率", "%", "0.00%"),
                                ("ni", "歸屬母公司淨利", "NT$B", "#,##0.0"), ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS:
            if key in ("g", "epsg") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型營收 − 錨點；FY2026 模型 AI 伺服器 − 錨點；FY2026 毛利 − 錨點").font = BOLD; sr += 1
PL.cell(sr, 1, "  情境 A：營收差（NT$B）"); PL[f"D{sr}"] = f"=D{PB['A']['rev']}-a26_rev"; PL[f"D{sr}"].number_format = "0.0000"; CHK_ROW = sr; sr += 1
PL.cell(sr, 1, "  情境 A：AI 伺服器差（NT$B）"); PL[f"D{sr}"] = f"=D{PB['A']['ai']}-a26_ai"; PL[f"D{sr}"].number_format = "0.0000"; sr += 1
PL.cell(sr, 1, "  情境 A：毛利差（NT$B；以 FY2027 公式套用 FY2026）"); PL[f"D{sr}"] = f"=D{PB['A']['gmn']}*D{PB['A']['nai']}+D{PB['A']['gai']}-a26_gp"; PL[f"D{sr}"].number_format = "0.0000"
assert sr < 72, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 12; PL.column_dimensions["H"].width = 70
for c in "CDEFG": PL.column_dimensions[c].width = 14

# ---------------- Units：組裝市場、份額、客供（權威） ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — AI 伺服器組裝市場、廣達份額、客供比例（本專案權威，規則第 13 條）。部署 GW＝AI IT 資本支出（markets/network）÷ 每 GW IT 資本支出（Tokenomics，經橋接表）"
A_ = PB["A"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("gw", "部署 GW（情境 A）", "GW", lambda y: f"=PL!{FC[y]}{A_['gw']}", "0.0", "AI IT 資本支出 ÷ 每 GW IT 資本支出"),
        ("vpg", "每 GW ODM 整櫃價值", "US$B/GW", lambda y: f"=PL!{FC[y]}{A_['vpg']}", "0.00", "架數 × ODM 每櫃價格（GB300 4.0、VR200 6.75 百萬美元）"),
        ("mku", "AI 伺服器組裝市場（ODM 價）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}", "#,##0.0", "含 ASIC 機架（假設每 GW 價值相同）"),
        ("sh", "廣達有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "FY2026 以公司伺服器與 AI 占比校準"),
        ("aiv", "廣達 AI 伺服器毛額價值", "US$B", lambda y: f"=PL!{FC[y]}{A_['aiv']}/fx", "#,##0.0", "買賣模式下的營收"),
        ("cs", "客供比例", "%", lambda y: f"=PL!{FC[y]}{A_['cs']}", "0.0%", "Assumed（FY2027 起）"),
        ("ai", "廣達 AI 伺服器營收", "US$B", lambda y: f"=PL!{FC[y]}{A_['ai']}/fx", "#,##0.0", ""),
        ("rk", "隱含廣達出貨櫃數（NVL72 等值）", "千櫃", lambda y: f"=PL!{FC[y]}{A_['rk']}", "#,##0.0", "毛額價值 ÷ ODM 每櫃價格"),
        ("pgw", "每 GW 廣達 AI 伺服器營收", "US$B/GW", lambda y: f"=PL!{FC[y]}{A_['pgw']}", "0.00", "先驗比對推導 2026 約 3.4–4.2"),
        ("gma", "廣達 AI 伺服器毛利率（營收基礎）", "%", lambda y: f"=PL!{FC[y]}{A_['gma']}", "0.00%", "客供上升 → 毛利率上升、毛利金額大致不變"),
        ("oth", "其他廠商（鴻海、緯創、英業達、Dell、Supermicro 等）＝ 市場 − 廣達毛額", "US$B", lambda y: f"=PL!{FC[y]}{A_['mku']}-PL!{FC[y]}{A_['aiv']}/fx", "#,##0.0", "")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：FY2026 有效份額遠低於整櫃櫃數份額（三家中約三分之一），因為本模型分母是全部 AI IT 資本支出換算的組裝市場（含 ASIC、HGX 與其他組裝廠），且公司部分出貨為運算托盤而非整櫃。客供比例與份額相對值是 Assumed，是最需要每季檢查的輸入。").font = BOLD
UN.column_dimensions["A"].width = 64; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」與十年 P/E 規則值（年底落後 P/E，基準為 FY2027 EPS）"
V["A2"] = "循環位置：廣達不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照 NVIDIA、Arista、台達電；FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
V.cell(4, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, 5, ["項目", "A", "B", "C", "說明"])
V.cell(6, 1, "現價（2026-11-20 收盤）"); V["B6"] = "=px"; V["B6"].number_format = "#,##0"
V.cell(7, 1, "現價 ÷ FY2026 EPS（錨點）"); V.cell(8, 1, "現價 ÷ FY2027 EPS（模型）"); V.cell(9, 1, "現價 ÷ FY2028 EPS（模型）"); V.cell(10, 1, "現價 ÷ FY2029 EPS（模型）")
for j, s in enumerate(SC):
    c = "BCD"[j]
    for rr, y in ((7, 2026), (8, 2027), (9, 2028), (10, 2029)):
        V[f"{c}{rr}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{rr}"].number_format = "0.0"
V.cell(11, 1, "未來 12 月 EPS（模型 A）≈ 0.2 × FY2026＋0.8 × FY2027"); V["B11"] = f"=0.2*PL!D{SUMR[('A', 'eps')]}+0.8*PL!E{SUMR[('A', 'eps')]}"; V["B11"].number_format = "0.00"
V.cell(12, 1, "  現價 ÷ 未來 12 月 EPS（模型 A）"); V["B12"] = "=px/B11"; V["B12"].number_format = "0.0"
V.cell(13, 1, "近 12 月 P/E（Yahoo，10-22）"); V["B13"] = "=pe_ttm"; V["B13"].number_format = "0.0"
V["E8"] = "FY2027 三情境相同（顆數係數從 CY2028 開始）"; V["E12"] = "Andy 先驗 Q9a 答 20x（未來 12 月）"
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
hdr(V, 27, ["FY2027 年底價 ÷ 現價", "所需倍數（÷ FY2028 EPS，A）", "所需倍數（÷ FY2028 EPS，C）", "對照：Andy 合理 P/E", "對照：十年中位數"])
vr = 28
for x in (1.0, 1.1, 1.21, 1.5, 2.0):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    V.cell(vr, 2, f"=px*A{vr}/PL!F{SUMR[('A', 'eps')]}").number_format = "0.0"
    V.cell(vr, 3, f"=px*A{vr}/PL!F{SUMR[('C', 'eps')]}").number_format = "0.0"
    V.cell(vr, 4, "=pe_fair_andy").number_format = "0.0"; V.cell(vr, 5, "=pe_mid").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝一年約 21%。所需倍數低於歷史中位數時，現價相對便宜；倍數是否合理，另看前瞻 P/E 歷史（Bloomberg）。")
vr += 2
V.cell(vr, 1, "5. 對照：以 Andy 合理 P/E 15x 計算的隱含價（只作對照，非規則值）").font = BOLD; vr += 1
hdr(V, vr, ["情境", "FY2027 EPS", "× 15x", "相對現價", "FY2028 EPS", "× 15x", "相對現價"]); vr += 1
IMP = {}
for s in SC:
    V.cell(vr, 1, s)
    V.cell(vr, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"; V.cell(vr, 3, f"=B{vr}*pe_fair_andy").number_format = "#,##0"; V.cell(vr, 4, f"=C{vr}/px-1").number_format = "0%"
    V.cell(vr, 5, f"=PL!F{SUMR[(s, 'eps')]}").number_format = "0.00"; V.cell(vr, 6, f"=E{vr}*pe_fair_andy").number_format = "#,##0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
    IMP[s] = vr; vr += 1
assert vr < 50, vr
PE_CMC = [9.26, 10.5, 8.95, 11.1, 9.23, 8.62, 8.30, 20.2, 17.7, 13.5]       # companiesmarketcap 年底 P/E 2016–2025
PE_GI = ["=60.3/3.93", "=61.9/3.73", "=52.7/3.92", "=64.3/4.14", "=80.9/6.57", "=94.7/8.73", "=72.3/7.51", "=224.5/10.29", "=287/15.49", "=272/19.45"]  # Goodinfo 年底收盤 ÷ EPS
block_end = VR.add_rule_block(V, 50, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "companiesmarketcap（年底 P/E）", "vals": PE_CMC, "tag": "Interested-party（資料商；2016–2025 共 10 年；價格可能為還原股價）"},
    {"label": "Goodinfo（年底收盤 ÷ EPS）", "vals": PE_GI, "tag": "Derived（資料商收盤價與 EPS；未還原除息）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（A）", "basis": f"=C{VAL['A']}"}]}],
    "#,##0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位，兩個來源分別取分位再平均。兩來源 2016–2021 年相差約 3–6 個倍數點（companiesmarketcap 疑用還原股價，數字較低）；Goodinfo 多年加權平均 P/E 區間 12.02–20.7 只作量級核對。2016–2022 年廣達為筆電代工為主的低成長公司（約 8–17x），2023 年起 AI 伺服器重新定價，規則值可能低估 AI 期的合理倍數。")
rule_rows = [rw for rw in range(50, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

# ---------------- Val 第 0 節：目標價與上檔空間（v0.1.1 新增；放在既有空白列，不位移既有列） ----------------
TP0 = 41; TPR = {}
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
V.cell(TPR["m"], 2, "P/E 規則值：各情境 FY2027 EPS × 2016–2025 年底 P/E 依循環位置取分位（見頂＝25 分位、中段＝中位數、谷底＝75 分位；companiesmarketcap 與 Goodinfo 兩來源分別取分位再平均）。隱含價約為 FY2027 年底價、未折現，作 12 個月目標價的近似；情境 A／B／C 即本模型三個顆數情境（A 最高、C 最低）。偏誤：十年倍數含 2016–2022 年筆電代工期低倍數（約 8–17x），目標價可能偏低。")
for c_ in range(1, 6):
    V.cell(TPR["tp"], c_).fill = KEY; V.cell(TPR["up"], c_).fill = KEY
V.cell(TPR["tp"], 1).font = BOLD
defname("old_rule_px", f"Val!$B${TPR['tp']}"); defname("old_rule_up", f"Val!$B${TPR['up']}")
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 18

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；有效份額、其他營收毛利率在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、AI 伺服器營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 AI 伺服器營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 AI 伺服器營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("份額流失（低）", "份額相對值 2027 0.85、2028 0.75、2029 0.70（鴻海、緯創搶單）", dict(rel="RLO")),
         ("份額上升（高）", "份額相對值 1.1（Neocloud、ASIC 專案）", dict(rel="RHI")),
         ("客供 0（維持買賣）", "客供比例 2027–29 皆 0", dict(cs="CSLO")), ("客供 高", "客供比例 25%／40%／50%", dict(cs="CSHI")),
         ("客供保留毛利 0.7", "客供部分只保留 70% 毛利", dict(keep="keep_lo")), ("客供保留毛利 1.0", "毛利金額完全保留", dict(keep="keep_hi")),
         ("每 GW 價值 低", "2028–29 每 GW ODM 價值 ×0.85（Rubin Ultra 降價或客供更深）", dict(vpg="VPLO")), ("每 GW 價值 高", "×1.2", dict(vpg="VPHI")),
         ("AI 部署 ×0.8", "FY2027 起 AI IT 資本支出 ×0.8", dict(mf="mf_lo")), ("AI 部署 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("非 AI 成長 低", "2027–29 −5%", dict(gn="GNLO")), ("非 AI 成長 高", "2027 +8%、2028–29 +6%", dict(gn="GNHI")),
         ("AI 毛利率差距 −3.5pt", "AI 毛利率（毛額基礎）比其他低 3.5 個百分點", dict(d="d_ai_lo")), ("AI 毛利率差距 −0.5pt", "只低 0.5 個百分點", dict(d="d_ai_hi")),
         ("VR 稀釋 −0.6pt", "FY2027 起 AI 毛利率（毛額基礎）−0.6 個百分點", dict(vrd="vrd_lo")), ("VR 不稀釋", "FY2027 起不變", dict(vrd="vrd_hi")),
         ("營業費用率 +0.2pt", "營業費用額外 +0.2% × 營收", dict(opxa="opx_adj_hi")),
         ("淨利 ÷ 營業利益 0.75", "FY2027 起 0.75（券商隱含約 0.73–0.77）", dict(nio="nio_f_lo"))]
for nm, base, suf in (("RLO", "rel", "_lo"), ("RHI", "rel", "_hi"), ("CSLO", "cs", "_lo"), ("CSHI", "cs", "_hi"), ("VPLO", "vpg", "_lo"), ("VPHI", "vpg", "_hi"), ("GNLO", "g_nai", "_lo"), ("GNHI", "g_nai", "_hi")):
    for y in (27, 28, 29):
        if base == "vpg" and y == 27: continue
        src = f"{base}{y}{suf}" if base == "g_nai" else f"{base}_{y}{suf}"
        target = f"{nm}{y}" if base == "g_nai" else f"{nm}_{y}"
        wb.defined_names[target] = DefinedName(target, attr_text=wb.defined_names[src].attr_text)
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "ai", 2027, "#,##0.0"), ("E", "gm", 2027, "0.00%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.0"), ("I", "ai", 2028, "#,##0.0"), ("J", "gm", 2028, "0.00%"), ("K", "eps", 2028, "0.00")):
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
put_case(nn, "顆數情境 B", "CY2028 ×0.8、CY2029 ×0.85", PB["B"], "PL!")
put_case(nn + 1, "顆數情境 C", "CY2028–29 ×0.6", PB["C"], "PL!")
assert nn + 3 < 40
SENS_N = len(cases)
SE.cell(nn + 3, 1, "讀法：FY2027 三情境相同；顆數情境 B、C 的差異從 FY2028 起。每個案例的 FY2026 有效份額與其他營收毛利率依該案例重算，所以 FY2026 恆等於錨點。「客供」案例同時改變營收與毛利率，EPS 只受保留毛利比例影響：客供比例高、保留比例低時 EPS 才明顯下降。")
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 券商估計與櫃數份額。只作事後對照，不為對上數字而調參數。券商多未具名或單一來源；2027 共識（付費）未找到"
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
rec("FY2026 營收 vs 凱基（08-13，3Q 前）", "=b_rev26", pl("rev", 2026), "凱基 2026-08-13", "3Q 只達法人預期 92%", fmt="#,##0.0")
rec("FY2026 EPS vs 凱基", "=b_eps26", pl("eps", 2026), "凱基 2026-08-13", "")
rec("FY2027 營收 vs 凱基", "=b_rev27a", pl("rev", 2027), "凱基 2026-08-13", "", fmt="#,##0.0")
rec("FY2027 營收 vs 法人（10-08）", "=b_rev27b", pl("rev", 2027), "工商時報 2026-10-08", "", fmt="#,##0.0")
rec("FY2027 EPS vs 凱基", "=b_eps27a", pl("eps", 2027), "凱基 2026-08-13", "")
rec("FY2027 EPS vs 法人（10-08）", "=b_eps27b", pl("eps", 2027), "工商時報 2026-10-08", "兩家區間 31.75–32.09")
rec("FY2027 毛利率 vs 凱基（百分點）", "=b_gm27", pl("gm", 2027), "凱基 2026-08-13", "模型含客供 10%，毛利率較高", fmt="0.00%", pt=True)
rec("FY2027 營收年增（模型）", None, pl("g", 2027), "—", "", fmt="0.0%")
RC.cell(rr_, 1, "B. 份額與每 GW（先驗比對的機制檢查）").font = BOLD; rr_ += 1
rec("FY2026 有效份額 vs 三家 ODM 中的 NVL72 櫃數份額", "=rk_sh", lambda s: f"=PL!D{PB[s]['sh0']}", "經濟日報 2026-09-10（美系券商）", "口徑不同：本模型分母為全部 AI 組裝市場（含 ASIC、HGX、其他廠）", fmt="0.0%", pt=True)
rec("FY2026 每 GW 廣達 AI 伺服器營收（US$B）", None, pl("pgw", 2026), "—", "先驗比對推導約 3.4–4.2", fmt="0.00")
rec("FY2026 隱含廣達出貨櫃數（千櫃，NVL72 等值）", None, pl("rk", 2026), "—", "三家調查單月約 2.5 千櫃 × 12 ≈ 30 千櫃（Interested-party；含運算托盤口徑不明）", fmt="#,##0.0")
rec("FY2027 AI 伺服器 ÷ 營收", None, pl("aish", 2027), "—", "", fmt="0.0%")
RC.cell(rr_, 1, "C. 校準").font = BOLD; rr_ += 1
rec("其他營收毛利率（Derived）", None, lambda s: f"=PL!D{PB[s]['gmn']}", "FY2026 錨點", "AI 毛利率（毛額基礎）＝此值＋d_ai", fmt="0.00%")
rec("FY2027 毛利率 vs FY2026（百分點）", "=a26_gp/a26_rev", pl("gm", 2027), "錨點", "客供使毛利率上升", fmt="0.00%", pt=True)
rec("4Q26 EPS（模型）", None, lambda s: "=Q!E13", "—", "", fmt="0.00")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以部署路徑取代「AI IT 資本支出 ÷ 每 GW IT 資本支出」"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文只經法說摘要與新聞轉述，原始簡報待人工複核；券商與資料商皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("公司（摘要）：富果 2Q26 法說摘要 2026-08-13（1H26 損益、伺服器與 AI 占比、客供、產能、資本支出）", FUGLE),
        ("公司（摘要）：優分析 2Q26 法說（AI 占伺服器 75–80%、全年約 80%、毛利率、能見度至 2028）", UAN),
        ("公司（摘要）：Taipei Times 2026-05-15（1Q26 毛利率 4.78%、客供轉換協商）", "https://www.taipeitimes.com/News/biz/archives/2026/05/15/2003857345"),
        ("二手：優分析 2025 年財報（毛利率 6.98%、營益率 4.12%、淨利 749.8 億、EPS 19.45）", UAN25),
        ("二手：財報狗 2026-10-08（3Q26 營收 1.1155 兆、前三季 2.9614 兆、VR 時程、筆電占比）", SD1008),
        ("券商：凱基 2026-08-13（2025A–2027F 營收、EPS、毛利率、營益率）", KGI),
        ("券商：工商時報 2026-10-08（法人 2027 營收 5.3 兆、EPS 32.09、GB300 與 VR 每櫃價格）", CTEE),
        ("券商：FTNN 2026-10-09（同上；Neocloud 繞過 OEM）", "https://www.ftnn.com.tw/news/585951"),
        ("券商：經濟日報 2026-09-10（美系券商 NVL72 櫃數調查）", UDN0910),
        ("價格：Yahoo Finance 日線收盤 2026-11-20（現價、同業報價、廣明與達明股價；工作單 px1120）", "https://finance.yahoo.com/quote/2382.TW/history/"),
        ("資料商：Yahoo 股市（10-22 收盤〔v0.4.3 現價〕、近 12 月 P/E）", "https://tw.stock.yahoo.com/quote/2382.TW"),
        ("資料商：companiesmarketcap 年底 P/E", "https://companiesmarketcap.com/quanta-computer/pe-ratio/"),
        ("資料商：Goodinfo 歷年經營績效（年底收盤、EPS）", "https://goodinfo.tw/tw/StockBzPerformance.asp?STOCK_ID=2382&RPT_CAT=M_YEAR"),
        ("市場層：markets/network、markets/chip_bridge、tsmc 成品（本 repo，唯讀）", ""),
        ("待補（人工）：3Q26 法說（11 月中）；客戶占比（年報 10% 以上客戶，MOPS）；業外與稅前利益；客供比例的量化；前瞻 P/E 十年歷史（Bloomberg）；券商共識（付費）", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 90; SO.column_dimensions["B"].width = 140

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("廣達電腦（2382）收支與估值模型 v0.1.1（AI 半導體 Project：伺服器組裝次產業樣板）　2026-10-25", True),
 ("版本：v0.1.1（2026-10-25：Val 新增第 0 節「目標價與上檔空間」、In 新增情境權重 tp_wA／tp_wB／tp_wC；其餘數值與 v0.1 相同）。v0.1（初版）：AI 伺服器組裝市場、廣達有效份額、ODM 每櫃價格與客供比例在本模型 Units 頁建立，為本專案權威資料（規則第 13 條）；鴻海、緯創之後讀這條組裝線。", False),
 ("模型命題：廣達的 AI 伺服器營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）× 每 GW ODM 整櫃價值 × 廣達有效份額 ×（1 − 客供比例）。組裝營收含轉手的 GPU，營收大、毛利率約 5%；客供比例上升時營收成長放慢、毛利率回升，毛利金額大致不變。市場約 10 倍未來 12 月 EPS。", False),
 ("核心問題：客供比例上升與 VR 每櫃價格上升之下，每櫃毛利金額能不能撐住 EPS 成長；約 10 倍未來 12 月 P/E 隱含什麼路徑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029（三年）。金額：十億新台幣；整櫃價格與市場以美元計、以匯率換算。口徑：歸屬母公司淨利。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("AI 伺服器營收：markets/network 的 AI IT 資本支出 × 情境顆數係數 ÷ 每 GW IT 資本支出（Tokenomics，經橋接表）＝部署 GW；× 每 GW 架數（Tokenomics）× ODM 每櫃價格（法人）＝組裝市場；× 廣達有效份額（FY2026 以公司伺服器與 AI 占比校準）× 份額相對值（Assumed）×（1 − 客供比例，Assumed）。", False),
 ("非 AI：FY2026 殘差 × 成長率（Assumed）。毛利率：AI 伺服器（毛額基礎）比其他營收低 d_ai（Assumed），FY2027 起再加 VR 稀釋 vrd（Assumed），其他毛利率為 FY2026 殘差（Derived）；客供部分不計營收、保留 keep 比例的毛利。營業費用：彈性 phi（Derived）。淨利：營業利益 × 淨利係數（業外與稅前未找到）。", False),
 ("校準：FY2026 ＝ 1–3Q26 財報實績（MOPS）＋4Q26 假設（4Q 季增、毛利率、營業費用率、淨利 ÷ 營業利益）。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：現價 ÷ FY2027、FY2028 EPS；十年 P/E 規則值（兩個資料商來源）× FY2027 EPS；循環位置以本模型營收最高年判定（不套設備股見頂年）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司原文只經法說摘要與新聞；券商多未具名或單一來源。", False),
 ("", False),
 ("已知限制：(1) 客供比例與保留毛利比例是 Assumed，公司只說「比重仍低」；(2) 份額只有一個量化來源（單月櫃數調查），且有效份額的分母含 ASIC、HGX 與其他廠，與櫃數份額不同口徑；(3) 2028 年起每 GW ODM 價值（Rubin Ultra）是 Assumed；(4) 部署 GW 以 VR200 每 GW IT 資本支出換算，ASIC 機架每 GW 資本支出較低，GW 可能低估；(5) 業外與稅前利益未找到，以淨利 ÷ 營業利益涵蓋；(6) 十年 P/E 兩來源在 2016–2021 年差距大，且 AI 前為低倍數；(7) v0.4.9 已滾入 3Q26 財報（MOPS），4Q26 仍為假設；R4 產業部署路徑未建。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

V2["pe10"] = (list(zip(range(2016, 2026), [f"=({a}+{str(b).lstrip('=')})/2" for a, b in zip(PE_CMC, PE_GI)])), "companiesmarketcap 與 Goodinfo 兩來源平均；同規則值")
V2["old_row"] = TP0
# ================= v0.2（2026-10-25）：PL 延伸到 FY2032、Val 第 0 節目標價（DCF 與 Comparable 加權）、Sens 目標價參數 =================
# 全部放在各頁既有內容之後，不位移既有儲存格（FY2025–FY2029 數值與 v0.1.1 相同）
FADEFILL = PatternFill("solid", fgColor="E7E6E6")
XY = (2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032); XC = {y: "CDEFGHIJ"[i] for i, y in enumerate(XY)}; FADE = (2030, 2031, 2032)
K2 = V2["keys"]
for rw in range(4, IN.max_row + 1):
    if IN.cell(rw, 1).value in ("tp_wA", "tp_wB", "tp_wC", "tp_r", "tp_g", "tp_roe", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "nim10_f"):
        IN.cell(rw, 5).fill = KEY
FD.yellow(IN)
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
for s_ in SC:   # v0.4.3：In 頁 fade_mA／B／C 連結 PL 延伸表的收斂目標列
    _rk = next(r_ for r_ in range(4, IN.max_row + 1) if IN.cell(r_, 1).value == f"fade_m{s_}")
    IN.cell(_rk, 5, f"=PL!$C${XR[s_]['tm']}"); IN.cell(_rk, 5).number_format = "0.00%"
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
V.cell(t0, 1, "0. 目標價（DCF 與 Comparable 加權；v0.2 新增，放在本頁既有內容之後以免位移既有儲存格；三情境欄 B／C／D＝A 順利／B 平平／C 不如預期）").font = BOLD
# v0.4：0.1 節改為標準版 DCF（FCFF＋WACC）。原 0.1 節占 20 列（t0＋1～t0＋20），新摘要 18 列寫在同一位置，0.2、0.3 節列號不變
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = "DCF — 標準版（v0.4）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py"
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（PL 延伸表只有淨利）由淨利還原：EBIT＝淨利 ÷ nio_f（與 FY2027 起淨利＝營業利益 × nio_f 同一係數）。"
              "NOPAT＝EBIT ×（1 − tax_w，近三年有效稅率）；業外收益不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出、營運資金：近三年（FY2023–FY2025）實績占營收比例（In 頁 J2 節）。")
FY_X = list(range(2027, 2033))
_ebit = lambda s_, y: f"PL!{XC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{XC[y]}{XR[s_]['ni']}/nio_f"
DPATHS = [dict(name=s, label=f"情境 {s}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s] }）", rev={y: f"PL!{XC[y]}{XR[s]['rev']}" for y in FY_X}, rev0=f"PL!{XC[2026]}{XR[s]['rev']}",
              ebit={y: _ebit(s, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nio_f",
              # v0.4.2：stub 期（2026-06-30 → 12-31）落在 FY2026，stub FCFF＝FY2026（PL 錨點欄）FCFF × stub_frac，同 FCFF 定義與近期比例
              stub_fcff=f"(PL!$D${PB[s]['oi']}*(1-tax_w)+PL!$D${XR[s]['rev']}*(fc_da-fc_cx)-fc_wc*(PL!$D${XR[s]['rev']}-PL!$C${XR[s]['rev']}))*stub_frac") for s in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, title="三情境 FCFF 明細（NT$B；FY2027＝評價日後第一個完整年度）", stub=True,
                      note="淨現金滾到評價日（v0.4.2；v0.4.9 起資產負債表日 2026-09-30）：資產負債表日 2026-09-30 → 評價日 2026-12-31；stub FCFF＝FY2026 錨點欄（PL D 欄）FCFF × stub_frac（NOPAT＋營收 ×（fc_da − fc_cx）− fc_wc × 營收增量），再扣已宣告股利 stub_div")
RD_["end"] = FD.write_checks(DCFW, RD_["end"], px="(px+mi_v/sh_v)", nc_bs="311.97113+22.789571-380.569422-15.100392-mi_v",
                             nc_note="2026-09-30 資產負債表（MOPS；NT$B）：現金及流動金融資產 311.971＋非流動金融資產與權益法投資 22.790 − 借款 380.569（短借 303.859＋公司債 27.594＋長借 20.110＋一年內到期 28.985〔第四次可轉債估計，誤差約 ±1–2〕＋0.021）− 租賃 15.100 − 非控制權益 mi_v（廣明、達明少數股權市值＋其餘帳面；In 頁 K2 節）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
assert FD.summary_rows(stub=True) <= 20   # 原 0.1 節占 20 列（t0＋1～t0＋20）；0.2 節起列號不變
SDCF = FD.write_summary(wb, V, t0 + 1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.0", px="(px+mi_v/sh_v)",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁；B／C／D＝情境 A／B／C）", beta_note="自算產業 β 重新加槓桿")
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], tvsh=SDCF["tvsh"], mult=SDCF["mult"], wacc=SDCF["wacc"])
V[f"E{SDCF['dcf']}"] = "Σ tp_wA／wB／wC × 情境價值（已推到 12 個月後）；權重見 In 頁"
EPSR, CFR = {}, {}
r_ = t0 + 22
V.cell(r_, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD; r_ += 1
hdr(V, r_, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"]); T["ph"] = r_; r_ += 1
P1 = r_
for nm, tk, pe, dt, src in V2["peers"]:
    V.cell(r_, 1, nm); V.cell(r_, 2, tk); cc = V.cell(r_, 3, pe); cc.font = BLUE; cc.number_format = "0.0"
    V.cell(r_, 4, dt); V.cell(r_, 5, src); V.cell(r_, 6, "Interested-party（賣方共識）"); r_ += 1
P2 = r_ - 1; T["p1"], T["p2"] = P1, P2
tset(r_, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{P1}:C{P2})", None, None], "0.0", V2["peer_note"]); r_ += 1
w1, w2 = V2["fwd_w"]
tset(r_, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s}*({w1}*PL!{XC[2027]}{XR[s]['eps']}+{w2}*PL!{XC[2028]}{XR[s]['eps']})" for s in SC), None, None], V2["epsfmt"], V2["fwd_note"]); r_ += 1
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
tset(r_, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{T["dcf12"]},"#,##0")&"～"&TEXT(B{T["dcf12"]},"#,##0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）"); r_ += 1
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
# v0.4：目標價參數敏感度改為標準版 DCF 案例（tools/fcff_dcf.py write_sens；舊 tp_r／tp_roe 案例刪除）。Comparable 以 Val 0.2 引用寫入，RMX.apply 會改讀 tp_comp_adj
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt=V2["pxfmt"], beta_du="beta_du", usd=True,
                     title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
TPCASES = FD.SENS_CASES
TPS_LAST = _tvs[1]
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
    elif isinstance(v_, str) and v_.startswith("版本："): RD.cell(rw, 1, "版本：v0.2.1（2026-10-25：補上檔空間級距、投資建議、重點觀察；PL 頁最後新增三情境自由現金流列（淨利＋折舊 − 資本支出，不含營運資金變動）、In 頁最後新增折舊 ÷ 營收、資本支出 ÷ 營收（數值不變））。v0.2（2026-10-25：目標價改為 DCF 與 Comparable 加權、三情境延伸到 FY2032；FY2025–FY2029 數值不變）。前版：" + v_[3:])
rn = RD.max_row + 1
for t_ in V2["readme_add"]:
    RD.cell(rn, 1, t_); rn += 1
if os.environ.get("V2_ROWMAP"):
    import json as _json
    _json.dump({"XT": XT, "XH": XH, "XR": XR, "T": T, "EPSR": EPSR, "CFR": CFR, "TPS0": TPS0, "TPS_LAST": TPS_LAST, "RECV2": RECV2},
               open(os.environ["V2_ROWMAP"], "w"), ensure_ascii=False, indent=1)

# ================= v0.2.1（2026-10-25）：自由現金流（算力收支 2026-10-25 請求；投資地圖依列標籤「自由現金流」讀取） =================
# In 頁最後新增折舊 ÷ 營收、資本支出 ÷ 營收（FY2025 實績為錨，各年沿用）；PL 頁最後新增三情境自由現金流列。不位移既有儲存格。
ir = IN.max_row + 2
IN.cell(ir, 1, "K. 自由現金流參數（v0.2.1 新增；以 FY2025 年報實績為錨，FY2026 起各年沿用；只供 PL 頁自由現金流列，不進 EPS 與目標價）").font = BOLD; ir += 1
for key_, item_, val_, s1_ in (("da_r", "折舊與攤銷 ÷ 營收", "=12.081/a25_rev", "FY2025 折舊與攤銷 120.81 億元 ÷ FY2025 營收（Q 頁 B4）；stockanalysis（S&P Global）現金流量表，2026-10-25 擷取"),
                               ("cx_r", "資本支出 ÷ 營收", "=14.757/a25_rev", "FY2025 資本支出（購置不動產、廠房及設備）147.57 億元 ÷ FY2025 營收（Q 頁 B4）；stockanalysis（S&P Global）現金流量表，2026-10-25 擷取")):
    IN.cell(ir, 1, key_); IN.cell(ir, 2, item_); IN.cell(ir, 3, "%")
    IN.cell(ir, 5, val_).number_format = "0.00%"
    IN.cell(ir, 7, "Verified（FY2025 實績）／Assumed（各年沿用）"); IN.cell(ir, 8, s1_); IN.cell(ir, 9, "FY2026 起各年＝營收 × 本比率（Assumed：資本密集度不變）")
    wb.defined_names[key_] = DefinedName(key_, attr_text=f"In!$E${ir}"); ir += 1
fr = PL.max_row + 3
PL.cell(fr, 1, "自由現金流（v0.2.1 新增；算力收支 2026-10-25 請求）：淨利（歸屬母公司，延伸表）＋折舊與攤銷（營收 × In 頁 da_r）− 資本支出（營收 × In 頁 cx_r）；不含營運資金變動。FY2030 起營收、淨利為收斂法").font = BOLD; fr += 1
hdr(PL, fr, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]); FCF_H = fr; fr += 1
FCFR = {}
for s in SC:
    PL.cell(fr, 1, f"自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）｜{SCN_T[s]}"); PL.cell(fr, 2, V2["unit"])
    for y in XY[1:]:
        c = XC[y]
        PL[f"{c}{fr}"] = f"={c}{XR[s]['ni']}+{c}{XR[s]['rev']}*da_r-{c}{XR[s]['rev']}*cx_r"; PL[f"{c}{fr}"].number_format = "#,##0.0"
        if y in FADE: PL[f"{c}{fr}"].fill = FADEFILL
    PL.cell(fr, 11, "淨利、營收引用本頁延伸表同情境列；折舊、資本支出以 FY2025 實績比率 × 營收")
    FCFR[s] = fr; fr += 1
so = SO.max_row + 1
SO.cell(so, 1, "[Verified] 廣達 FY2025 年報：折舊與攤銷 120.81 億元、資本支出 147.57 億元、營業現金流 −103.65 億元（資料商轉載合併現金流量表）"); SO.cell(so, 2, "https://stockanalysis.com/quote/tpe/2382/financials/cash-flow-statement/")
SO.cell(so + 1, 1, "[Assumed] FY2026 起折舊 ÷ 營收、資本支出 ÷ 營收沿用 FY2025 實績比率（In 頁 da_r、cx_r）；自由現金流不含營運資金變動"); SO.cell(so + 1, 2, "本模型假設")

# ================= v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（工作單；Andy 2026-10-25 14:00、14:17） =================
# 全部放在 Val、README 現有最後一列之後，不位移既有儲存格
OBS = [
       "目標價 NT$566.6（DCF 644.3、Comparable 488.9 各半），比現價 322（2026-10-22）高 76.0%，級距大於 50%；Comparable 單獨為 51.8%。主因是 EPS 不是倍數：本模型 12 個月後前瞻 EPS 43.00 比共識前瞻 EPS 28.56 高 50.6%（兩者期間差約一年；FY2027 EPS 43.61 也比法人 10-08 的 32.09 高 35.9%），同業（緯創、緯穎、鴻海、英業達、Super Micro）前瞻 P/E 中位數 11.4 倍與現價隱含 11.3 倍幾乎相同。（v0.4 起 DCF 改為標準版 FCFF＋WACC，原「DCF 比 Comparable 高」的舊法說明刪除；DCF 見 Val 0.1 節與 DCF 頁）",
       "EPS 高於法人來自營收與淨利係數：FY2027 營收 5.71 兆元比法人 5.30 兆元高 7.7%，淨利 ÷ 營業利益約 0.87；改用券商隱含的 0.75 時 FY2027 EPS 降 13.3% 到 37.81，是 FY2027 最敏感的變數。3Q26 法說（11 月中）的業外與稅率是第一個檢驗點。",
       "情境分歧從 FY2028 起：FY2028 EPS A／B／C＝51.92／41.96／31.56（B、C 比 A 低 19.2%、39.2%）；份額相對值 0.75（鴻海、緯創搶單）時 FY2028 EPS −18.2%。追蹤三家 ODM 的 Vera Rubin 櫃數份額（本模型 FY2026 有效份額 13.4%）與 2027 年客供比例。"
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

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "quanta")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.3.1", "2026-10-30")  # v0.3.1：In 頁版面（個股模型原則第 8 節；數值不變）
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
WTA_SENS = _wta_sens({2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}, '情境 B；AI IT 資本支出（→ 整櫃組裝市場） CY2027 起 × wta_27／28／29', '做法：引擎的 AI 部署係數 mf（原只乘在 AI IT 資本支出列、FY2027 起）改為年別 dict（wta_27／28／29）；FY2026 不乘。FY2030 以後無延伸表（Sens 引擎只到 FY2029）。目標價：Sens 目標價表只有 DCF 參數案例，本案例不重算目標價。')
# ================= v0.3.2（2026-11-05）：只改展示層（個股 HTML 版面規格 v1.0，docs/plan/個股HTML版面規格.md） =================
# README 頁最後新增「展示層」「命題回覆」「HTML 輔助列」「本版要點」四段（數字全由公式帶出）；其他工作表不動。原 README 各列保留（下游可能讀）。
def _lab(ws, prefix):
    for r_ in range(1, ws.max_row + 1):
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
D12 = lambda c: _v("DCF 情境價值推到 12 個月後", c)
RD["A1"] = RD["A1"].value + "；v0.3.2（2026-11-05）只改展示層：README 新增展示層、命題回覆與本版要點各段，HTML 改用個股版面規格 v1.0，其他工作表逐格不變；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、In 頁 J2 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；v0.4.1（2026-11-05）β 改為自算產業 β（TW 伺服器／ODM 同業中位數，Blume 調整；Andy 2026-11-05 22:55），評價日 2026-12-31 不變，其他模型參數不變；v0.4.2（2026-11-05）第二輪修正：換用共用模組 tools/fcff_dcf.py v2（淨現金由資產負債表日 2026-06-30 滾到評價日、β 敏感度改 β_u ± 0.3、新增 Sens「美元口徑折現」）；v0.4.3（2026-11-06）第三輪修正：廣明、達明少數股權改市值、資本結構 E 含非控制權益市值、stub 與 Sens 列名、情境驅動對照補列與格式"
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.3.2 新增，原 A3、A4、重點觀察各列保留）").font = BOLD; r += 1
RD.cell(r, 1, "命題：廣達的 AI 伺服器營收跟著雲端 AI 部署量走；客戶自行供料（客供）的比例上升會壓低營收成長、但毛利金額大致保留。要回答的是每股盈餘能否持續成長，以及現價是否低估這條路徑。"); r += 1
RD.cell(r, 1, "命題 1｜AI 伺服器營收跟著部署量成長：營收＝部署 GW（上游網通模型的 AI IT 資本支出 ÷ 每 GW IT 資本支出）× 每 GW 整櫃組裝價值 × 廣達有效份額 ×（1 − 客供比例）。"); r += 1
RD.cell(r, 1, "命題 2｜客供比例上升，毛利金額撐得住：客供部分不計營收，營收成長放慢、毛利率回升；每櫃毛利金額能否大致不變、撐住每股盈餘成長。"); r += 1
RD.cell(r, 1, f'="命題 3｜現價隱含的路徑偏保守：現價只有本模型未來 12 個月 EPS 的 "&TEXT(Val!B{_lab(V, "  現價 ÷ 未來 12 月 EPS")},"0.0")&" 倍；若模型的盈餘路徑成立，每股價值應明顯高於現價。"'); r += 1
NTM, COEF, CMP0, UPC0 = _v("未來 12 月 EPS（模型 A）"), _v("相對倍數調整係數"), _v("Comparable 目標價（市場主流同業法）"), _v("上檔空間：Comparable 目標價")
_e1, _e2, _m = f"({NTM}/cons_feps)", f"({FEPS}/{NTM})", f"({MED}*{COEF}/({PX}/cons_feps))"
_wd, _wc = f"tp_w_dcf*({DCF}-{PX})/({TPW}-{PX})", f"(1-tp_w_dcf)*({CMP}-{PX})/({TPW}-{PX})"
_main = f'IF(ABS({_wd}-{_wc})<0.1,"由 DCF 與 Comparable 各貢獻約一半",IF({_wd}>{_wc},"主要來自 DCF","主要來自 Comparable"))'
RD.cell(r, 1, f'="重點 1｜目標價比現價高"&IF({UP}>0.25,"很多","")&"，上檔"&{_main}&"，而 DCF 與 Comparable 都建立在本模型盈餘高於市場共識：加權目標價每股約 "&TEXT({TPW},"0")&" 元（DCF "&TEXT({DCF},"0")&"、相對倍數調整後的 Comparable "&TEXT({CMP},"0")&"，權重 "&TEXT(tp_w_dcf,"0%")&"／"&TEXT(1-tp_w_dcf,"0%")&"），比現價 "&TEXT({PX},"0")&" 元高 "&TEXT({UP},"0%")&"，投資建議"&{REC}&"。加權上檔約 "&TEXT({TPW}-{PX},"0")&" 元中，DCF 貢獻 "&TEXT(tp_w_dcf*({DCF}-{PX})/({TPW}-{PX}),"0%")&"、Comparable 貢獻 "&TEXT((1-tp_w_dcf)*({CMP}-{PX})/({TPW}-{PX}),"0%")&"。Comparable 比現價高 "&TEXT({CMP}/{PX}-1,"0%")&"，可拆成三個因素：同一期間（目前的未來 12 個月）本模型 EPS "&TEXT({NTM},"0.00")&" 元比共識前瞻 EPS "&TEXT(cons_feps,"0.00")&" 元高 "&TEXT({_e1}-1,"0%")&"；到約一年後的未來 12 個月再成長 "&TEXT({_e2}-1,"0%")&"（"&TEXT({FEPS},"0.00")&" 元）；目標倍數 "&TEXT({MED}*{COEF},"0.0")&" 倍（同業前瞻本益比中位數 "&TEXT({MED},"0.0")&" 倍 × 相對倍數調整 "&TEXT({COEF},"0.00")&"）比現價對共識前瞻 EPS 的 "&TEXT({PX}/cons_feps,"0.0")&" 倍高 "&TEXT({_m}-1,"0%")&"。盈餘因素（前兩項）約占 Comparable 上檔的 "&TEXT((LN({_e1})+LN({_e2}))/LN({CMP}/{PX}),"0%")&"（對數拆解）。只看市場主流同業法（不做相對倍數調整）的 Comparable 為 "&TEXT({CMP0},"0")&" 元、上檔 "&TEXT({UPC0},"0%")&"。"'); r += 1
RD.cell(r, 1, f'="重點 2｜盈餘比法人高，來自營收與淨利係數：FY2027 營收 "&TEXT(PL!E{_pa["rev"]}/1000,"0.00")&" 兆元，比法人（10-08）高 "&TEXT({_r("FY2027 營收 vs 法人", "D")},"0.0%")&"；FY2027 EPS "&TEXT(PL!E{_pa["eps"]},"0.00")&" 元，比法人高 "&TEXT({_r("FY2027 EPS vs 法人", "D")},"0.0%")&"。本模型淨利 ÷ 營業利益用 "&TEXT(nio_f,"0.000")&"（FY2026 錨點約 "&TEXT(PL!D{_pa["nio"]},"0.00")&"）；敏感度測試（以情境 A 為基準；FY2027 三情境相同）改用券商隱含的 "&TEXT({_in("nio_f")},"0.00")&" 時，FY2027 EPS 變動 "&TEXT({_s("淨利 ÷ 營業利益 0.75", "G")},"+0.0%;-0.0%")&"。第三季法說的業外與稅率是第一個檢驗點。"'); r += 1
RD.cell(r, 1, f'="重點 3｜三情境從 FY2028 才分開：FY2027 三情境相同（顆數係數從 2028 年起才不同），FY2028 EPS 樂觀、基準、保守約 "&TEXT(PL!F{_pa["eps"]},"0.00")&"、"&TEXT(PL!F{_pb["eps"]},"0.00")&"、"&TEXT(PL!F{_pc["eps"]},"0.00")&" 元。要追蹤的是份額：敏感度測試（以情境 A 為基準）中份額相對值降到 "&TEXT({_in("rel_28")},"0.00")&"（鴻海、緯創搶單）時 FY2028 EPS 變動 "&TEXT({_s("份額流失（低）", "L")},"+0.0%;-0.0%")&"，AI 部署量 ×"&TEXT({_in("mf")},"0.0")&" 時變動 "&TEXT({_s("AI 部署 ×0.8", "L")},"+0.0%;-0.0%")&"。"'); r += 1
_SG = '"+0.0%;-0.0%"'
_sv = lambda p, c: f"Sens!{c}{_lab(SE, p)}"
RD.cell(r, 1, f'="重點 4｜v0.4 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價為 "&TEXT({DCF},"0")&" 元（舊法為股東現金流、折現率 10%；新舊對照見本版要點）。WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&"＋國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為自算產業 β（台灣伺服器／ODM 同業 6 家無槓桿 β 中位數，Blume 調整）依廣達負債比重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"（不超過台灣 10 年期公債殖利率）。ODM 的營運資金約占營收增量 "&TEXT(fc_wc,"0%")&"，營收大增的 FY2027 無槓桿自由現金流為 "&TEXT(DCF!C{RD_["paths"]["A"]["fcff"]}*10,"#,##0")&" 億元（三情境相同），"&IF({DCF}<{CMP},"DCF 因此低於 Comparable。","")&"終值現值占情境 B 企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍。敏感度（以情境加權目標價為基準）：WACC −1pt／＋1pt 時 "&TEXT({_sv("WACC ±1pt", "D")},{_SG})&"／"&TEXT({_sv("WACC ±1pt", "F")},{_SG})&"；β 改用敏感度低值 "&TEXT(beta_lo,"0.00")&"／高值 "&TEXT(beta_hi,"0.00")&"（產業無槓桿 β "&TEXT(beta_u,"0.000")&" ∓ "&TEXT(beta_du,"0.0")&" 各自重新加槓桿）時 "&TEXT({_sv("β 低／高", "D")},{_SG})&"／"&TEXT({_sv("β 低／高", "F")},{_SG})&"。"'); r += 1
_tvs3 = [f"Val!{c}{SDCF['tvsh']}" for c in "BCD"]
_tvflag = "&".join(f'IF({t}>0.8,"情境 {n}（{l}）"&TEXT({t},"0%")&"；","")' for t, n, l in zip(_tvs3, "ABC", ("順利", "平平", "不如預期")))
_usd = _sv("美元口徑折現", "C"); _usdp = _sv("美元口徑折現", "D")
RD.cell(r, 1, f'="重點 5｜淨現金滾到評價日、美元口徑與終值占比：資產負債表為 "&bs_date&"（第三季財報，MOPS），淨現金與投資 "&TEXT(dcf_nc*10,"#,##0")&" 億元，加上 2026 年第四季的無槓桿自由現金流（FY2026 錨點全年值 × "&TEXT(stub_frac,"0.000")&" 年）"&TEXT(Val!C{SDCF["stub"]}*10,"#,##0")&" 億元（FY2025 盈餘股利每股 15.6 元已於 2026-08-28 發放、反映在 9-30 現金，不再扣），滾到評價日為 "&TEXT(Val!C{SDCF["ncr"]}*10,"#,##0")&" 億元。基準折現用新台幣利率＋固定匯率；敏感度案例「美元口徑折現」（rf 改美國 10 年期 "&TEXT(rf_us,"0.00%")&"＋國家風險溢酬 "&TEXT(crp,"0.00%")&"、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")，現金流與匯率不變）時加權目標價為 "&TEXT({_usd},"0")&" 元（相對基準 "&TEXT({_usdp},{_SG})&"）。"&IF(MAX({",".join(_tvs3)})>0.8,"終值占比標示（終值現值占企業價值）："&{_tvflag}&"超過 80%，這些情境的價值主要取決於永續期假設（g、RONIC＝WACC）。","三情境終值現值占企業價值都未超過 80%。")'); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答展示層的三個命題）").font = BOLD; r += 1
RD.cell(r, 1, f'="AI 伺服器營收能跟著部署量成長嗎？答：能，而且是營收成長的主力（部署量讀上游網通模型，不在本模型另訂）。部署 GW 由 2026 年約 "&TEXT(Units!C{UR["gw"]},"0.0")&" GW 增到 2027 年約 "&TEXT(Units!D{UR["gw"]},"0.0")&" GW，AI 伺服器營收由 "&TEXT(PL!D{_pa["ai"]}/1000,"0.00")&" 兆元增到 "&TEXT(PL!E{_pa["ai"]}/1000,"0.00")&" 兆元，帶動 FY2027 營收年增 "&TEXT(PL!E{_pa["g"]},"0%")&"。2028 年起成長放慢：假設份額相對值降到 "&TEXT(rel_28,"0.00")&"、客供比例升到 "&TEXT(cs_28,"0%")&"，樂觀情境 FY2028 營收年增只有 "&TEXT(PL!F{_pa["g"]},"0.0%")&"，基準與保守情境（顆數係數下修）則轉為 "&TEXT(PL!F{_pb["g"]},"0.0%")&"、"&TEXT(PL!F{_pc["g"]},"0.0%")&"。"'); r += 1
RD.cell(r, 1, f'="客供比例上升時，毛利金額撐得住每股盈餘成長嗎？答：在客供部分保留 "&TEXT(keep,"0%")&" 毛利的假設下撐得住，客供比例本身對 EPS 影響小。客供比例假設由 2027 年 "&TEXT(cs_27,"0%")&" 升到 2029 年 "&TEXT(cs_29,"0%")&"，AI 伺服器毛利率（營收基礎）由 FY2027 "&TEXT(PL!E{_pa["gma"]},"0.0%")&" 升到 FY2029 "&TEXT(PL!G{_pa["gma"]},"0.0%")&"，全公司毛利金額由 "&TEXT(PL!E{_pa["gp"]}*10,"#,##0")&" 億元增到 "&TEXT(PL!G{_pa["gp"]}*10,"#,##0")&" 億元（樂觀情境）。敏感度測試（以情境 A 為基準）：客供比例全為零時 FY2028 EPS 變動 "&TEXT({_s("客供 0（維持買賣）", "L")},"+0.0%;-0.0%")&"、客供比例調高到 2028 年 "&TEXT({_in("cs_28", "F")},"0%")&" 時 "&TEXT({_s("客供 高", "L")},"+0.0%;-0.0%")&"；影響較大的是客供部分保留多少毛利（只保留 "&TEXT({_in("keep")},"0%")&" 時 "&TEXT({_s("客供保留毛利 0.7", "L")},"+0.0%;-0.0%")&"）。真正左右 EPS 的是部署量、份額與淨利係數。"'); r += 1
RD.cell(r, 1, f'="現價隱含的路徑是否偏保守、每股值多少？答：偏保守。現價 "&TEXT({PX},"0")&" 元只有本模型未來 12 個月 EPS 的 "&TEXT(Val!B{_lab(V, "  現價 ÷ 未來 12 月 EPS")},"0.0")&" 倍、共識前瞻 EPS 的 "&TEXT({PX}/cons_feps,"0.0")&" 倍。每股約 "&TEXT({TPW},"0")&" 元（DCF "&TEXT({DCF},"0")&"、相對倍數調整後的 Comparable "&TEXT({CMP},"0")&"；只看市場主流同業法為 "&TEXT({CMP0},"0")&"），比現價高 "&TEXT({UP},"0.0%")&"，投資建議"&{REC}&"；DCF 三情境價值（推到 12 個月後）樂觀、基準、保守約 "&TEXT({D12("B")},"0")&"、"&TEXT({D12("C")},"0")&"、"&TEXT({D12("D")},"0")&" 元，"&IF(MIN({D12("B")},{D12("C")},{D12("D")})>{PX},"都高於現價","並非都高於現價")&"。這個結論建立在本模型的盈餘路徑上；若盈餘只到共識水準，上檔空間會大幅縮小。"'); r += 1
r += 1
RD.cell(r, 1, "HTML 輔助列（只供 HTML 抽數，不是模型輸出；B 欄為公式）").font = BOLD; r += 1
RD.cell(r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(r, 2, f"={CMP}/{PX}-1").number_format = "0.0%"; r += 1
RD.cell(r, 1, f'="估值說明：加權目標價＝DCF 目標價 × "&TEXT(tp_w_dcf,"0%")&"＋Comparable 目標價（相對倍數調整後）× "&TEXT(1-tp_w_dcf,"0%")&"，投資建議依它的上檔空間判定。DCF 為標準版：無槓桿自由現金流（稅後營業利益＋折舊 − 資本支出 − 營運資金增加）以 WACC "&TEXT(wacc,"0.0%")&" 折現，終值用永續成長率 "&TEXT(g_tv,"0.00%")&"、新投資報酬率＝WACC，企業價值加淨現金與投資、減非控制權益（資產負債表日的淨現金加 stub 期無槓桿自由現金流、扣已宣告股利，滾到評價日）後除以股數，三情境價值以股權成本推到 12 個月後並扣除期間股利，再依情境權重加權；Comparable＝同業前瞻本益比中位數 × 本公司長期相對同業的倍數比 × 約一年後的未來 12 個月 EPS（情境加權）。十年本益比規則值是舊法，只作參考，不進目標價。"'); r += 1
r += 1
RD.cell(r, 1, "本版要點（版本沿革；HTML 附錄用）").font = BOLD; r += 1
RD.cell(r, 1, 'v0.4.5：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守'); r += 1   # 版本沿革固定文字（工作單 px1105）
RD.cell(r, 1, 'v0.4.4（2026-11-06）：第三輪修正（現價統一 2026-11-04）。現價 322（2026-10-22） → 302.5（Yahoo Finance 日線收盤 2026-11-04）；Comparable 同業前瞻 P/E 換算到 11-04 收盤（共識 EPS 不變），同業中位數 11.37 → 11.14；上市子公司廣明（6188）61.00 → 54.60、達明（4585）270 → 231（11-04 收盤），非控制權益（市值口徑）22.21 → 19.61 NT$B。DCF 目標價 584 → 586、Comparable 目標價（相對倍數調整後）548 → 537、加權目標價 566 → 561、上檔空間 +75.8% → +85.5%、投資建議 強力買進 → 強力買進。'); r += 1   # 舊版沿革固定文字（第三輪修正第 37 點）：v0.4.4 成品的計算結果
RD.cell(r, 1, 'v0.4.3（2026-11-06）：第三輪修正。(1) 非控制權益：上市子公司廣明（6188，廣達持股 30.22%、合併）與達明（4585，廣明持股 66.7%）少數股權改用市值（2026-10-22 收盤，同 px），其餘子公司維持帳面（In 頁 K2 節）；資本結構 E＝母公司市值＋非控制權益市值（WACC 權重與 β 重新加槓桿）。(2) stub 列名改為含 stub 期會計年度（FY2026）FCFF × stub_frac。(3) Sens 永續成長率列名改 g −1pt／上限 rf（g 已等於 rf 上限）。(4) 情境驅動對照：收斂法列名改中性、補 FY2032 淨利率收斂目標列、百分比格式。加權目標價 567.52 → 565.98、上檔空間 +76.2% → +75.8%、投資建議 強力買進 → 強力買進。'); r += 1   # 舊版沿革固定文字（第三輪修正第 37 點）
RD.cell(r, 1, "v0.4.2（2026-11-05）：第二輪修正（Andy 2026-11-05 23:16 定案），換用共用模組 tools/fcff_dcf.py v2。(1) 淨現金滾到評價日：資產負債表日 2026-06-30（3Q26 財報尚未公布，維持 2Q26）→ 評價日 2026-12-31，淨現金與投資 -92.2＋stub 期 FCFF（FY2026 錨點 × stub_frac 0.504；-101.8）− 已宣告股利 60.1（每股 15.6 元）＝-254.1（NT$B）。(2) β 敏感度改 β_u ± 0.3 各自重新加槓桿（β 0.63／1.40）；基準 β_u 0.792 不變（β 1.01）。(3) 新增 Sens「美元口徑折現」：加權目標價 477.37（-15.9%）。(4) RONIC＝WACC 不變；非控制權益維持帳面 12.2（占市值 1.0%）；資本支出、折舊：本模型沒有擴產排程列，維持近三年占營收比例。β 1.01 → 1.01、WACC 6.5% → 6.5%、DCF 目標價 632.40 → 587.11、加權目標價 590.17 → 567.52、上檔空間 +83.3% → +76.2%、投資建議 強力買進 → 強力買進。"); r += 1   # 舊版沿革：固定為該版成品的計算結果
RD.cell(r, 1, "v0.4.1（2026-11-05）：β 改為自算產業 β（TW 伺服器／ODM 同業 6 家無槓桿 β 中位數 0.69，Blume 調整後 0.792，依廣達負債比重新加槓桿；Andy 2026-11-05 22:55，取代 Damodaran 產業 β）。β 1.88 → 1.01、WACC 10.2% → 6.5%、DCF 目標價 373.79 → 632.40、加權目標價 460.86 → 590.17、上檔空間 +43.1% → +83.3%、投資建議 買進 → 強力買進。評價日 2026-12-31、目標時點 12 個月後與其他模型參數不變。"); r += 1
RD.cell(r, 1, "v0.4（2026-11-05）：模型改版，DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC，docs/plan/個股DCF標準規格.md）。DCF 目標價 644.26 → 373.79 元、加權目標價 596.09 → 460.86 元、上檔空間 +85.1% → +43.1%、投資建議 強力買進 → 買進。DCF 差異拆解（情境加權）：現金流改 FCFF 與淨現金 −163.55（營運資金增加吸走營收高成長年度的現金）、折現率改 WACC 與永續成長率改 MIN(3%, rf) −100.11、終值改價值驅動式 +16.22、扣期間股利 −23.04。Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。"); r += 1   # 舊版沿革：固定為該版成品的計算結果
RD.cell(r, 1, "v0.3.2（2026-11-05）：只改展示層。README 新增展示層、命題回覆、HTML 輔助列與本版要點；HTML 改用個股 HTML 版面規格 v1.0（投資建議橫幅、命題分點與命題回覆、驅動因子依業務分塊、估值與對帳只列主要項目）。README 以外逐格不變。"); r += 1
for a_ in ("A26", "A24", "A16", "A2"):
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
_r3_common(2026, True, {'scn_fade_g': 'FY2032 營收年增收斂目標（A＝tp_g＋2pt；B＝tp_g；C＝tp_g−2pt）', 'scn_fade_m': 'FY2032 淨利率收斂目標（A＝本情境 FY2029；B＝FY2029 與十年平均替代值的中點；C＝十年平均替代值 FY2029 × nim10_f）'})
# (4) 資本結構口徑（主控決定）：合併 EV 含子公司 100%，WACC 權重與 β 重新加槓桿的 E＝母公司市值＋非控制權益市值（write_summary／write_checks 傳 px＝px＋mi_v ÷ sh_v）
for _r in range(1, V.max_row + 1):
    if V.cell(_r, 1).value == "權益占資本 E ÷（E＋D）（市值；D＝債務＋租賃）":
        V.cell(_r, 1).value = "權益占資本 E ÷（E＋D）（市值；E＝母公司市值＋非控制權益市值 mi_v，D＝債務＋租賃）"; break
else:
    raise KeyError("w_e 列")

# (5) Sources：廣明、達明持股來源（第三輪修正；In 頁 K2 節）
_so = SO.max_row + 2
for _a, _b in (("[Interested-party] CMoney 廣明分析：廣達直接持有廣明 29.78%、經達啟投資 0.44%，與廣明編製合併報表（In 頁 qs_hold）", "https://www.cmoney.tw/notes/note-detail.aspx?nid=207876"),
               ("[Interested-party] Simply Wall St 6188 股東表：Quanta Computer 82,881,664 股（29.8%）（In 頁 qs_hold）", "https://simplywall.st/stocks/tw/tech/tpex-6188/quanta-storage-shares/ownership"),
               ("[Interested-party] Simply Wall St 4585 股東表：Quanta Storage 69,757,000 股（66.7%）（In 頁 tm_hold）", "https://simplywall.st/stocks/tw/capital-goods/twse-4585/techman-robot-shares/ownership")):
    SO.cell(_so, 1, _a); SO.cell(_so, 2, _b); _so += 1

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

# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 quanta/coord_alt.json）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD
_HERE = os.path.dirname(os.path.abspath(__file__))
_CR = COORD.add_sheet(wb, _HERE, SIL)
if _CR:
    COORD.stamp(wb, "v0.4.5", "v0.4.6", "2026-11-14")
# v0.4.7（2026-11-14）：版面規格 v1.3（標準損益表、反向 DCF、四個目標價、敏感度主圖）＋三層協調 C0 由下往上對帳（quanta/v047_post.py；只新增，既有數值不變）
import v047_post as V47
V47.apply(wb, SIL, _HERE, _CR)
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "quanta")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("R4_NOOP"): pass
if os.environ.get("QUANTA_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK_ROW, "SENSN": SENS_N, "IMP": IMP, "VAL": VAL, "SB": SB},
              open(os.environ["QUANTA_ROWMAP"], "w"), ensure_ascii=False, indent=1)
