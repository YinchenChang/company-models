# Applied Materials（AMAT）收支與估值模型 v0.4.1（AI 半導體 Project 步驟 5：設備與材料——第三家公司）
# 用法：python3 amat/build_amat.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度約 11 月到隔年 10 月底（52／53 週，結束於 10 月最後一個星期日）：FY2026＝2025-10-27～2026-10-25。
# 金額：百萬美元（US$M）；EPS 為美元，採公司 non-GAAP 稀釋 EPS（指引與共識同口徑），GAAP 另列。
# 結構比照 advantest/build_advantest.py：README、In、Q、Units、PL、Val、Recon、Sens、Sources。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
sys.path.insert(0, os.path.join(ROOT, "siliconomics")); import reader as SIL   # v0.4.5：三層協調 C4 另一側讀數建置（SIL.COORD_ALT）在主引擎使用，故提前讀入

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- 讀入設備市場模型成品（唯讀；不修改） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
EQ_F = only("markets/equipment/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
ws_ = openpyxl.load_workbook(EQ_F, data_only=True)["Mkt"]
SEG_LAB = {"la": "先進邏輯（台積電設備＋其他代工中屬先進者）〔AI〕", "lo": "其他代工與邏輯", "of": "其他前段",
           "dr": "DRAM（含 HBM）〔AI〕", "nd": "NAND"}
SEG = {}; _cnt = {k: 0 for k in SEG_LAB}
SEMI = {}; AIINC = None
for r in ws_.iter_rows():
    lab = r[0].value
    for k, l in SEG_LAB.items():
        if lab == l:
            s = SC[_cnt[k]]; _cnt[k] += 1
            SEG[(k, s)] = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
    for k, l in (("wfe", "SEMI 晶圓前段設備（WFE）"), ("fl", "SEMI 代工與邏輯設備"), ("dr", "SEMI DRAM 設備"), ("nd", "SEMI NAND 設備")):
        if lab == l:
            SEMI[k] = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
    if AIINC is None and isinstance(lab, str) and lab.strip() == "AI 增量占總增量（相對 2025 累計）":
        AIINC = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}（情境 A）")
assert all(v == 3 for v in _cnt.values()) and len(SEMI) == 4 and AIINC, (_cnt, SEMI)
for k in SEG_LAB:   # 2025–2026 三情境相同（設備市場 v0.2 起 2027 年三情境不同）
    for j in range(2):
        assert abs(SEG[(k, "A")][0][j] - SEG[(k, "C")][0][j]) < 1e-9, k
PEAK, PEAK_SRC = CP.peak_years(ROOT)   # 設備股共用循環位置規則：各情境見頂年度（markets/equipment）

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：百萬美元（US$M），市場為十億美元（US$B）。每個輸入附兩個來源（來源2 找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司新聞稿與 SEC 8-K 附件以網頁擷取工具讀取（同一份文件的兩個轉載不算兩個獨立來源）"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)

sec("A. 晶圓廠設備市場（日曆年，US$B；讀 markets/equipment 成品，三情境；唯讀，不自行重估）")
NM = {"la": "先進邏輯設備", "lo": "其他代工與邏輯設備", "of": "其他前段設備（類比、功率、光罩、廠務等）", "dr": "DRAM（含 HBM）設備", "nd": "NAND 設備"}
for s in SC:
    for k in SEG_LAB:
        for j, y in enumerate(range(2025, 2030)):
            inp(f"{k}{s}_{y % 100}", f"{NM[k]} CY{y}（{s}）", "US$B", None, SEG[(k, s)][0][j], None, "Derived", SEG[(k, s)][1] if j == 0 else "同上",
                "markets/equipment Mkt 第 5 節（公司資本支出 × 設備占比，2025 以 SEMI 實績校準）；2028–29 隨情境係數" if (j == 0 and k == "la" and s == "A") else "")
inp("fyw", "會計年度落在前一個日曆年的比例（FY(t)＝fyw×CY(t−1)＋(1−fyw)×CY(t)）", "%", 1 / 12, 2 / 12, 3 / 12, "Derived",
    "公司會計年度結束於 10 月最後一個星期日（FY2026：2025-10-27～2026-10-25），約 11–12 月兩個月落在前一年 → 2/12", "低 1/12、高 3/12（Assumed）：設備出貨與客戶資本支出約差一季，高值等於把市場往前移一季")
for k, l in (("wfe", "SEMI 晶圓前段設備（WFE）"), ("fl", "SEMI 代工與邏輯設備"), ("dr", "SEMI DRAM 設備"), ("nd", "SEMI NAND 設備")):
    inp(f"semi_{k}26", f"{l} CY2026（對帳用）", "US$B", None, SEMI[k][0][1], None, "Interested-party", SEMI[k][1], "SEMI 2026 年 12 月年終預測（設備商協會，傾向樂觀）；只用於 Recon")
inp("ai_inc27", "設備市場模型：AI 相關設備占 2025→2027 增量（情境 A）", "%", None, AIINC[0][2], None, "Derived", AIINC[1], "先進邏輯＋DRAM／HBM＋先進封裝；只用於 Recon")
inp("co_ai27", "公司說法：先進代工邏輯、DRAM、先進封裝占 CY2026–27 晶圓廠設備成長約 80%", "%", None, 0.80, None, "Interested-party", "AMAT Q3 FY26 法說（2026-08-13；MarketBeat 法說重點）", "Nasdaq 法說重點（可能同一來源轉載）；只用於 Recon")

sec("B. 半導體系統（Semiconductor Systems）：FY2026 錨點 × 各終端市場設備指數 × 份額係數")
inp("q4_dr", "FY2026 第四季半導體系統中 DRAM 占比（實績）", "%", 0.29, 0.33, 0.37, "Verified", "AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）分部表：Q4 DRAM 33%（FY2026 全年 30%）；v0.4.8 以前為假設 30%（26%～34%）", "低／高（±4 個百分點）只供敏感度（Assumed）：FY2026 終端權重的不確定性")
inp("q4_nd", "FY2026 第四季半導體系統中 NAND（Flash）占比（實績）", "%", 0.07, 0.09, 0.11, "Verified", "AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）分部表：Q4 Flash memory 9%（FY2026 全年 7%）；v0.4.8 以前為假設 6%", "低／高只作區間（Assumed）")
inp("m_dr", "FY2026 半導體系統 DRAM 權重（四季實績，金額加權）", "%", "=(SUMPRODUCT(Q!G19:I19,Q!G4:I4)+q4_dr_lo*Q!J4)/an_ss", "=(SUMPRODUCT(Q!G19:I19,Q!G4:I4)+q4_dr*Q!J4)/an_ss", "=(SUMPRODUCT(Q!G19:I19,Q!G4:I4)+q4_dr_hi*Q!J4)/an_ss", "Derived", "Q 頁：各季營收 × 終端市場占比（FY2026 全年公司公布 30%）", "低／高對應 q4_dr 低／高（敏感度）")
inp("m_nd", "FY2026 半導體系統 NAND 權重", "%", None, "=(SUMPRODUCT(Q!G20:I20,Q!G4:I4)+q4_nd*Q!J4)/an_ss", None, "Derived", "同上", "—")
inp("m_fl", "FY2026 半導體系統 晶圓代工、邏輯與其他 權重（＝1 − DRAM − NAND）", "%", "=1-m_dr_lo-m_nd", "=1-m_dr-m_nd", "=1-m_dr_hi-m_nd", "Derived", "同上；公司「Foundry, logic and other」含 ICAPS（成熟製程、功率、類比等），故對應設備市場的先進邏輯＋其他代工邏輯＋其他前段", "低／高與 m_dr 對沖")
inp("sf", "份額係數（FY2027 起 AMAT 半導體系統營收 ÷ 依市場指數推得的營收）", "x", 0.95, 1.00, 1.05, "Assumed", "無：基準假設 AMAT 在三個終端市場的份額維持 FY2026 水準", "上方＝環繞式閘極、背面供電、先進封裝的份額提升；下方＝中國國產替代、競爭（Lam、TEL、KLA）")

sec("C. 出口管制與中國")
inp("aff_hit", "BIS「關係企業規則」恢復時的年營收影響", "US$M", 300, 600, 900, "Interested-party", "AMAT 8-K（2025-09-29）：該規則將使 FY2026 營收減少約 US$600M（Q4 FY25 約 US$110M）", "Reuters（Yahoo Finance 2025-11-14）：規則暫停後約 US$600M 營收可恢復；Skadden：暫停至 2026-11-09，除非 BIS 延長。低／高 Assumed（±50%）")
for s, v in (("A", 0), ("B", 0), ("C", 1)):
    inp(f"aff_{s}", f"情境 {s}：關係企業規則於 FY2027 起恢復（1＝是）", "0/1", None, v, None, "Assumed", "暫停期原至 2026-11-09；BIS 2026-11 再延長至 2027-01-10（Skadden 2026-11「BIS Extends Suspension of Affiliates Rule Through January 10, 2027」；Thompson Hine 同）；之後是否再延長未知" if s == "A" else "同上", "A、B 假設延長；C 假設恢復（與設備市場下修同向的保守組合）")
inp("cn_sh", "中國占營收（FY2026 四季，Derived）", "%", None, "=SUM(Q!G21:J21)/SUM(Q!G7:J7)", None, "Derived", "Q 頁：FY2026 中國營收 9,330 ÷ 營收 34,446（AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）；Q4 為 25%）。公司 Q4 法說：2027 年中國出貨占比可能低於 25%", "公司：Q3 中國占半導體系統＋AGS 的 26%；預期 CY2026 中國營收增加（28nm 代工邏輯帶動）")
inp("cn_cut", "中國營收下修比例（樂觀、基準情境；CY2027 起）", "%", 0.0, 0.20, 0.40, "Assumed", "美國 S.6088 法案：國會 2026 年 12 月 21 日通過，總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律。條文第 3 條：90 天內列出清單，150 天內（最多再延 90 天）管制上路並要求盟國跟進。關鍵設備（浸潤式 DUV、3B001／3B002 項目、先進矽穿孔沉積與蝕刻、先進混合與熱壓鍵合）對全中國都要許可並推定駁回，只有既有外資廠除外；先進製程與已受限的中國廠，連其他受管制設備也禁止、維修要許可", "只對半導體系統＋AGS；折損兩成是假設（範圍 0～40%）：2022 年管制類比約三到四成，這次 3B001 類先進設備多半早已受限，既有外資廠除外，成熟製程廠仍可買未列名機台，所以取一半。2027 年整年適用略偏保守，因為實際上路約在 5 月底到 8 月底")
inp("cn_cut_C", "中國營收下修比例（保守情境；CY2027 起）", "%", 0.20, 0.40, 0.60, "Assumed", "美國 S.6088 法案：國會 2026 年 12 月 21 日通過，總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律。條文第 3 條：90 天內列出清單，150 天內（最多再延 90 天）管制上路並要求盟國跟進。關鍵設備（浸潤式 DUV、3B001／3B002 項目、先進矽穿孔沉積與蝕刻、先進混合與熱壓鍵合）對全中國都要許可並推定駁回，只有既有外資廠除外；先進製程與已受限的中國廠，連其他受管制設備也禁止、維修要許可。保守情境減幅是假設（−20%～−60%）", "只對半導體系統＋AGS；和關係企業規則取較大者，不重複扣")

sec("D. AGS 服務與其他（含顯示器）：前一年 × 成長率")
for s, g in (("A", 0.15), ("B", 0.11), ("C", 0.07)):
    inp(f"g_ags_{s}", f"AGS FY2027–29 年成長（{s}）", "%", g - 0.04, g, g + 0.04, "Interested-party" if s == "A" else "Assumed",
        "AMAT Q4 FY26 法說（2026-11-12，stockanalysis 逐字稿）：AGS 2027 年成長約 15%；Q3 FY26 法說：長期 mid-teens（MarketBeat）" if s == "A" else "無：裝機量與稼動隨設備市場放緩（B／C 為 Assumed）", "區間 ±4 個百分點（Assumed）")
for s, g in (("A", 0.0), ("B", -0.05), ("C", -0.10)):
    inp(f"g_oth_{s}", f"其他（主要為顯示器）FY2027–29 年成長（{s}）", "%", g - 0.10, g, g + 0.10, "Assumed", "無：顯示器設備隨面板廠投資起伏；Q4 FY26 實績 517（前三季 280–312）；公司 Q4 法說：顯示器每季約 400（FY2027 Q1 指引其他約 400）", "FY2026 為 1.4% 營收以下的小項；區間 ±10 個百分點")

sec("E. 毛利、營業費用、淨利、股數（兩點推導：FY2025 實績與 FY2026 錨點；non-GAAP；不寫死利益率）")
inp("cogs25", "營業成本 FY2025（營收 − non-GAAP 毛利）", "US$M", None, "=a25_rev-a25_gp", None, "Derived", "Q 頁", "—")
inp("cogs26", "營業成本 FY2026 錨點", "US$M", None, "=an_rev-an_gp", None, "Derived", "Q 頁（四季實績；FY2026 non-GAAP 毛利率 50.1%）", "—")
inp("cv", "營業成本變動部分占營收（兩點斜率）", "%", None, "=(cogs26-cogs25)/(an_rev-a25_rev)", None, "Derived", "（FY2026 − FY2025 營業成本）÷ 營收差", "隱含毛利率隨營收上升而遞增、但趨緩")
inp("cF", "營業成本固定部分", "US$M", None, "=cogs25-cv*a25_rev", None, "Derived", "FY2025 營業成本 − 變動部分", "—")
inp("phic", "營業成本中變動部分占比（FY2025；Sens 用）", "%", 0.75, "=cv*a25_rev/cogs25", 0.95, "Derived", "基準＝兩點推導值；低／高 Assumed", "低＝固定成本較多（營收增加時毛利率升得更快）")
inp("opex25", "營業費用 FY2025（non-GAAP 毛利 − non-GAAP 營業利益）", "US$M", None, "=a25_gp-a25_oi", None, "Derived", "Q 頁", "—")
inp("opex26", "營業費用 FY2026 錨點（四季實績；Q4 1,587）", "US$M", None, "=an_opx", None, "Derived", "Q 頁", "公司：FY2027 Q1 為 14 週，營業費用指引約 1,700（Q4 FY26 法說）")
inp("ov", "營業費用變動部分占營收（兩點斜率）", "%", None, "=(opex26-opex25)/(an_rev-a25_rev)", None, "Derived", "（FY2026 − FY2025 營業費用）÷ 營收差", "—")
inp("oF", "營業費用固定部分", "US$M", None, "=opex25-ov*a25_rev", None, "Derived", "FY2025 營業費用 − 變動部分", "—")
inp("phi", "營業費用中變動部分占比（FY2025；Sens 用）", "%", 0.35, "=ov*a25_rev/opex25", 0.75, "Derived", "基準＝兩點推導值；低／高 Assumed", "公司：產能 2028 年前倍增、Q3 增聘逾 1,500 人（費用前置的風險）")
inp("nioi", "non-GAAP 淨利 ÷ non-GAAP 營業利益", "x", 0.85, "=a25_ni/a25_oi", "=an_ni/an_oi", "Derived", "基準＝FY2025 實績 0.888；高＝FY2026 錨點隱含（含公司內部無形資產移轉的稅務利益，Q1／Q2 指引各 US$0.04／股）", "低 0.85（Assumed：全球最低稅負等稅率上升）")
inp("sh_q4", "FY2026 第四季稀釋加權股數（實績）", "百萬股", None, 798, None, "Verified", "AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）：Q4 稀釋加權 798（FY2026 全年 799）；v0.4.8 以前為假設 796", "Q4 回購 US$2.0B（八年多來單季最大）")
inp("bb", "FY2027 起稀釋股數年減幅（淨回購）", "%", 0.0, 0.01, 0.025, "Assumed", "FY2025 稀釋股數 808M → FY2026 前三季 799M（約 −1.1%）；回購授權餘額 US$12.8B（Q3 FY26 法說）", "—")

sec("F. 公司指引、共識、股價、循環位置")
inp("g_rev_q4", "指引營收 FY2026 第四季（中點，±US$500M）", "US$M", 9750, 10250, 10750, "Interested-party", "AMAT Q3 FY26 新聞稿（2026-08-13）", "MarketBeat 法說重點；低／高＝公司指引區間（未進 Sens：錨點只影響 FY2026 水準）")
inp("g_eps_q4", "指引 non-GAAP 稀釋 EPS FY2026 第四季（中點，±US$0.20）", "US$", 3.82, 4.02, 4.22, "Interested-party", "同上", "同上（低／高＝指引區間，未進 Sens）")
inp("g_ss_q4", "指引 半導體系統 FY2026 第四季（約，年增 62%）", "US$M", None, 7900, None, "Interested-party", "AMAT Q3 FY26 法說（MarketBeat）", "Nasdaq 法說重點（可能同源）")
inp("g_ags_q4", "指引 AGS FY2026 第四季（約，年增 22%）", "US$M", None, 1840, None, "Interested-party", "同上", "同上")
inp("g_oth_q4", "指引 其他（主要為顯示器）FY2026 第四季（約）", "US$M", None, 510, None, "Interested-party", "同上", "同上")
inp("g_gm_q4", "指引 non-GAAP 毛利率 FY2026 第四季", "%", None, 0.504, None, "Interested-party", "同上", "同上")
inp("g_opx_q4", "指引 non-GAAP 營業費用 FY2026 第四季", "US$M", None, 1580, None, "Interested-party", "同上", "同上")
inp("q4g_ss", "第四季半導體系統指引年增（用於反推 FY2025 Q4 重編後數字）", "%", None, 0.62, None, "Interested-party", "同上（約 62%）", "四捨五入到整數百分比：反推值誤差約 ±0.3%")
inp("q4g_ags", "第四季 AGS 指引年增", "%", None, 0.22, None, "Interested-party", "同上（約 22%）", "同上")
inp("cons_rev26", "共識營收 FY2026", "US$M", None, 34260, None, "Interested-party", "stockanalysis.com（資料更新 2026-10-16；34 位分析師）", "第二來源：tickflow 31,430（明顯過時，低於前三季實績＋指引，未採）")
inp("cons_eps26", "共識 non-GAAP EPS FY2026", "US$", None, 12.79, None, "Interested-party", "同上", "同上：tickflow 11.05（過時，未採）")
inp("cons_rev27", "共識營收 FY2027", "US$M", None, 48200, None, "Interested-party", "stockanalysis.com 預測頁（資料更新 2026-12-11；35 位分析師；Q4 FY2026 財報後）：FY2027 營收平均 48.20B（低 45.8B、高 55.7B）", "v0.4.8 以前 46,370（2026-10-16，財報前）；第二來源：未找到")
inp("cons_eps27", "共識 non-GAAP EPS FY2027", "US$", None, 19.40, None, "Interested-party", "stockanalysis.com 預測頁（資料更新 2026-12-11；35 位分析師；Q4 FY2026 財報後）：FY2027 EPS 平均 19.40（低 18.30、高 23.93）", "v0.4.8 以前 18.49（財報前）；第二來源：未找到。FY2028 共識 24.71（Yahoo 2026-11-17）")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s], "設備股共用規則（tools/cycle_position.py）：FY(t) 早於見頂年＝中段、等於＝見頂、晚於＝谷底；AMAT 的 FY(t) 有 10/12 落在日曆年 t，直接對照 t（不平移）" if s == "A" else "同上")
inp("px", "股價（stockanalysis 2026-10-23 收盤）", "US$", None, 377.24, None, "Interested-party", "stockanalysis.com：2026-10-23 收盤 377.24、市值 299.38B、流通股 793.60M", "statmuse 最新價 377.24（未標日期）")
inp("sa_fpe", "遠期 P/E（stockanalysis）", "x", None, 21.39, None, "Interested-party", "stockanalysis.com（2026-10-23）", "自算：現價 ÷ 共識 FY2027 EPS，見 Val")

sec("G. 目標價情境權重（Val 第 0 節用；Andy 可改）")
for s_, w_, nm_ in (("A", 0.3, "樂觀"), ("B", 0.5, "基準"), ("C", 0.2, "下檔")):
    inp(f"tp_w{s_}", f"目標價情境權重：情境 {s_}（{nm_}）", "權重", None, w_, None, "Assumed",
        "Andy 可改（2026-10-25 目標價規格預設 A／B／C＝0.3／0.5／0.2）", "三個權重合計應為 1；目標價＝Σ 權重 × 情境隱含價（Val 第 0 節）")

# v0.4：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）的 In 參數。評價日 v0.4.1 起改為 2026-12-31（原 FY2026 年底 2026-10-25）；股價 2026-10-23；資產負債為 Q3 FY2026（2026-07-26）
# v0.5：目標時點與未來 12 個月的會計年度權重由股價日自動算（股價日由 tools/weekly_px 換成最新收盤日；目標時點取股價日 ＋12 個月的月底）
inp("px_d", "股價日", "日期", None, "=DATE(2026,11,20)", None, "Derived", "markets/prices/closes_latest.csv 的收盤日（建置時換上）", "目標時點、折現年數與每股盈餘權重都由這一格推出")
inp("px_m", "股價日的月份", "月", None, '=VALUE(TEXT(px_d,"yyyymm"))-YEAR(px_d)*100', None, "Derived", "由 px_d 算", "—")
inp("tgt_d", "目標時點（股價日加 12 個月的月底）", "日期", None, "=DATE(YEAR(px_d)+1,px_m+1,1)-1", None, "Derived", "由 px_d 算", "—")
inp("tgt_m", "目標時點的月份", "月", None, '=VALUE(TEXT(tgt_d,"yyyymm"))-YEAR(tgt_d)*100', None, "Derived", "由 tgt_d 算", "—")
inp("fw_28", "目標時點後 12 個月中落在 FY2028 的比例", "%", None, "=MAX(0,MIN(24346,YEAR(tgt_d)*12+tgt_m+12)-MAX(24346-12,YEAR(tgt_d)*12+tgt_m))/12", None, "Derived", "月份重疊數 ÷ 12；24346＝FY2028 截止月（年×12＋月）", "—")
inp("fw_29", "目標時點後 12 個月中落在 FY2029 的比例", "%", None, "=1-fw_28", None, "Derived", "其餘月份", "超過 FY2029（股價日晚於 2027 年 10 月）要滾入 FY2030")
UST10 = ("美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
         "FRED DGS10（同一序列，https://fred.stlouisfed.org/series/DGS10）：10-28～10-30 5.05%／4.98%／4.94% 與財政部表一致；與股價同日（2026-10-23）；同 NVIDIA v0.3", "無風險利率（美國 10 年期公債殖利率，2026-10-23）")
DAM_US = ("自算產業 β：US 半導體設備 同業 7 家中位數（AMAT、LRCX、KLAC、TER、FORM、COHU、KLIC；Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 ^GSPC 迴歸，Hamada 去槓桿、現金修正）無槓桿 β 1.75；以公司 D/E（市值）與稅率依 Hamada 重新加槓桿：β＝βU ×（1＋(1−t) × D/E）",
          "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）：採用無槓桿 β 1.503。低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自依公司 D/E 與稅率重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；取代 Damodaran 美國產業表")
CRP_US = (0.0, "Assumed", "美國等成熟市場：0（同 NVIDIA v0.3；Damodaran 2026-01-05 表美國 Aa1、CRP 0.23%，本模型不加）", "非美國市場：Damodaran 最新 Country Risk Premium 表（Andy 2026-11-05 20:45）")
SA = "stockanalysis.com AMAT 財報（US$M，2026-11-05 讀取）"
SAQ = "stockanalysis.com AMAT 季度資產負債表（Q3 FY2026，2026-07-26；US$M；2026-11-05 讀取）https://stockanalysis.com/stocks/amat/financials/balance-sheet/?p=quarterly"
RELEV = "*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))"
for _row in FD.in_rows(dict(
        t_tgt=("=(tgt_d-DATE(2026,12,31))/365", "目標時點 tgt_d − 評價日 2026-12-31；股價日往後移時自動變"),
        date="2026-12-31（v0.4.1 起；FY2027 只計 2027-01～10 共 10 個月；淨現金為 FY2026 年底資產負債表 2026-10-25，v0.4.9 起）", amt="US$M", shu="百萬股", ccy="US$",
        rf=(0.0500,) + UST10,
        stub=dict(bs_date="2026-10-25", val_date="2026-12-31", bs_src="AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 合併資產負債表；Q4 FY2026 新聞稿（2026-11-12）資產負債表同值。v0.4.8 以前為 Q3 FY2026（2026-07-26）",
                  div=("=0.53*sh_v", "Verified", "公司新聞稿：2026-09-10 宣告每股 0.53 美元、2026-12-10 發放，落在 2026-10-25～2026-12-31（AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm）：應付股利 419）；× 評價用股數 sh_v（https://ir.appliedmaterials.com/news-releases/news-release-details/applied-materials-announces-cash-dividend-69）。v0.4.8 以前 stub 期自 2026-07-26 起，含兩次（2×0.53）",
                       "買回無已宣告的 stub 期金額，不扣（股數沿用評價用稀釋股數，與 FCFF 一致）")),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived") + DAM_US,
        crp=CRP_US,
        kd=("=rf+0.007", "Assumed", "rf ＋ 0.7 個百分點信用利差（應用材料長期債評等 A 級）", "負債占資本約 2%，對 WACC 影響可忽略"),
        tax_w=("=(976/8153+2273/9271+1449/11537)/3", "Derived", SA + "：近三年 GAAP 有效稅率 FY2024 12.0%、FY2025 24.5%、FY2026 12.6%（FY2026＝AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）所得稅 1,449 ÷ 稅前淨利 11,537；v0.4.9 起窗口由 FY2023–25 移到 FY2024–26）",
               "NOPAT 各年也用本稅率；FY2025 含一次性稅負，偏保守（non-GAAP 淨利 ÷ 營業利益 nioi 隱含稅率較低）"),
        debt=("=100+1200+5300", "Verified", "AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 附註 8 Borrowing Facilities and Debt（2026-10-25）：商業本票 100（MD&A：At October 25, 2026, $100 million of commercial paper）＋3.300% 2027 年到期票據本金 1,200（一年內到期）＋長期票據本金 5,300（US$M；規格 3a 債務用本金）；與 Q3 10-Q 相同", "資產負債表帳面：短期債務 1,299（含商業本票 100）＋長期債務 5,233（扣未攤銷折價 10、發行成本 28、利率交換公允價值 29）；v0.4.7 以前用帳面 1,199＋5,245＝6,444、漏計商業本票（Gemini G-A01 第 15 批 A01-amat-01）"),
        lease=("=126+649", "Verified", "AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 附註（資產負債表補充資訊）：營業租賃負債 流動 126＋非流動 649", "v0.4.8 以前為 Q3 FY2026 120＋682（stockanalysis 季度表）；10-K MD&A 營業租賃未折現義務 888"),
        cash=("=7239+2100", "Verified", "AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 合併資產負債表：現金及約當現金 7,239＋短期投資 2,100", "AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）資產負債表同值；v0.4.8 以前為 Q3 7,037＋2,196"),
        inv=(4756, "Verified", "AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 合併資產負債表：長期投資 4,756（長期債務證券與權益投資，含 Besi 持股）", "帳面價值計入；Sens 測不計。v0.4.8 以前為 Q3 5,268；Q4 認列策略投資未實現損失 653"),
        mi=(0, "Verified", SAQ + "：無少數股權", "—"),
        dps=("=1571/sh_v", "Derived", "最近一次已發放的年度現金股利總額 ÷ 評價用股數（規格 3a）：FY2026（2026-10-25 止）已付股利 1,571（US$M；AMAT Q4 FY2026 新聞稿 8-K Ex.99.1，2026-11-12，合併現金流量表 Payments of dividends to stockholders 十二個月）÷ sh_v。v0.4.7 以前用 FY2025 已付 1,384 ÷ FY2025 稀釋股數 808（Gemini G-A01 第 15 批 A01-amat-02）", "評價日 2026-12-31 到目標時點 2027-12-31 之間假設同此水準（Assumed；公司近年每年調升股利，偏低）；AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 現金流量表已付股利 1,571，核對相同"),
        sh=("=787.127571+7", "Verified", "規格 3 評價日股數（11-09 規則）：AMAT 10-K FY2026（2026-10-25 止；2026-12-11 申報，https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm） 封面流通股 787,127,571（2026-12-04）＋未既得 RSU、限制股、績效股 7 百萬股（10-K 股權報酬附註，2026-10-25，預期既得 7）；績效條件另可多得 0.6 百萬股，不計", "Q4 稀釋加權 798（sh_q4）與本值差 0.5%（<1%），依規格 3a 用 11-09 規則組成；v0.4.8 以前＝sh_q4 假設 796"),
        fc_da=(None, "=(392/27176+435/28368+571/34446)/3", None, "Derived", SA + "：近三年折舊攤銷 ÷ 營收：FY2024 392／27,176、FY2025 435／28,368、FY2026 571／34,446（AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）現金流量表；平均 1.5%；v0.4.9 起窗口移到 FY2024–26）", "公司 10-K 現金流量表（第二來源：FY2026 已核對）"),
        fc_cx=(None, "=(1190/27176+2260/28368+2672/34446)/3", None, "Derived", SA + "：近三年資本支出 ÷ 營收：FY2024 4.4%、FY2025 8.0%、FY2026 7.8%（2,672／34,446，AMAT Q4 FY2026 新聞稿（8-K Ex.99.1，2026-11-12）；EPIC 研發中心興建與產能擴充；v0.4.9 起窗口移到 FY2024–26）", "Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=(1106/26517+1190/27176)/2", "Assumed", "長期穩態＝FY2023–FY2024 平均 4.3%（EPIC 中心完工後回到擴廠前水準）", "一致性檢查：FY2032 資本支出 ≥ 折舊 ×（1＋g）（DCF 頁）"),
        fc_wc=(0.10, "=((5165+5725+412-1478-1024-2975)/26517+(5234+5421+120-1570-1188-2849)/27176+(5185+5915+148-1978-1221-2566)/28368)/3", 0.30, "Derived",
               "近三年營運資金 ÷ 營收平均：營運資金＝應收＋存貨＋其他流動資產 − 應付 − 應計費用 − 預收款；FY2023 22.0%、FY2024 19.0%、FY2025 19.3%（" + SA + "資產負債表）", "Sens 低／高 10%／30%（Assumed）"),
        )):
    rows.append(_row)
# 第二輪修正（2026-11-05）：β 以 β_u 重新加槓桿寫成公式；β 敏感度＝β_u ± 0.3（tools/fcff_dcf.py v2 write_sens 讀 beta_u、beta_de、beta_du）
inp("beta_u", "產業無槓桿 β（採用）：自算 US 半導體設備 同業中位數 Blume 調整", "x", None, 1.503, None, "Derived", "自算產業 β：US 半導體設備 同業中位數（Yahoo Finance 月報酬 2021-11～2026-10，對本地大盤迴歸，Hamada 去槓桿、現金修正）；見 In 頁 beta 列來源", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v)", "與 WACC 權重同一口徑")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代上一版的「中位數 × 0.8 再 Blume／中位數未調整」")

# AMAT_OVERRIDE（v0.4.5 起，敏感度快照用，amat/sens_amat.py；「鍵=@lo／@hi／*倍數／數值／=公式；…」＝該鍵的基準欄改取 In 頁低／高欄、乘倍數、改數值或改公式；低／高欄是參照本鍵的公式者以基準式代入；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("AMAT_OVERRIDE", "").split(";") if "=" in kv)
r = 4
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        ov = OVR[key]
        if ov.startswith("*"):
            assert isinstance(base, (int, float)), (key, base); _new = base * float(ov[1:])
        elif ov.startswith("="):
            _new = ov
        else:
            _new = {"@lo": lo, "@hi": hi}[ov] if ov.startswith("@") else float(ov)
        assert _new is not None, (key, ov)
        if isinstance(_new, str) and _new.startswith("=") and not ov.startswith("=") and key in _new:   # 例："=gm_b*0.5"：把本鍵換成基準式
            _new = "=" + _new[1:].replace(key, "(" + base[1:] + ")")
        base = _new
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
for col, w in zip("ABCDEFGHI", [12, 64, 10, 10, 11, 10, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"

# ---------------- Q：實績（FY2025 四季重編、FY2026 前三季）與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（百萬美元；EPS 為美元）。會計年度約 11 月～隔年 10 月：FY2026＝2025-10-27～2026-10-25。藍字＝輸入；黑字＝公式。損益為 non-GAAP（公司揭露），GAAP EPS 另列。分部自 FY2026 起重編（200mm 設備移入半導體系統、公司費用全數分攤），FY2025 Q1–Q3 用 FY2026 新聞稿的重編比較數"
Q["A2"] = "FY2026 第四季（2026-07-27～2026-10-25）實績已於 2026-11-12 公布（8-K Ex.99.1）：v0.4.9 起 J 欄由公司指引改為實績，FY2026（K 欄）＝四季實績；第四季指引保留在 In 頁 g_*_q4 列作對照。FY2027 第一季指引見本頁下方"
hdr(Q, 3, ["項目", "FY25 Q1（11–1月）", "FY25 Q2（2–4月）", "FY25 Q3（5–7月）", "FY25 Q4（8–10月）", "FY2025 全年", "FY26 Q1", "FY26 Q2", "FY26 Q3", "FY26 Q4（實績）", "FY2026 實績", "標記", "來源1（公司）", "來源2／說明"])
QR = {}
def qrow(r, key, label, vals, tag, s1, s2, fmt="#,##0"):
    QR[key] = r
    Q.cell(r, 1, label)
    for j, v in zip("BCDEFGHIJK", vals):
        if v is None: continue
        c = Q[f"{j}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    Q.cell(r, 12, tag); Q.cell(r, 13, s1); Q.cell(r, 14, s2)
R1 = "AMAT 各季新聞稿（ir.appliedmaterials.com；SEC 8-K 附件 99.1）"
qrow(4, "ss", "半導體系統（重編後）", [5597, 5401, 5564, 4879, "=SUM(B4:E4)", 5141, 5965, 7040, 7996, "=SUM(G4:J4)"], "Verified",
     R1 + "：FY25 各季為 FY26 各季新聞稿的重編比較數（FY25 Q4 4,879、FY26 Q4 7,996、FY2026 26,142、FY2025 21,441：Q4 FY2026 新聞稿；v0.4.8 以前 FY25 Q4 由指引年增率反推 4,876.5）", "FY2025 舊口徑 20,798（FY25 Q4 新聞稿）；重編差額主要為 200mm 設備由 AGS 移入")
qrow(5, "ags", "AGS 服務（重編後）", [1353, 1420, 1463, 1506, "=SUM(B5:E5)", 1559, 1665, 1781, 1896, "=SUM(G5:J5)"], "Verified",
     R1 + "：同上（FY25 Q4 1,506、FY26 Q4 1,896、FY2026 6,901、FY2025 5,742：Q4 FY2026 新聞稿）", "FY2025 舊口徑 6,385")
qrow(6, "oth", "其他（含顯示器）", [216, 279, 275, "=E7-E4-E5", "=SUM(B6:E6)", 312, 280, 294, 517, "=SUM(G6:J6)"], "Verified／Derived",
     R1 + "；FY25 Q4＝營收 − 半導體系統 − AGS（Derived；＝新聞稿 415）；FY26 Q4 517（FY2026 1,403）", "FY2025 舊口徑顯示器 1,060（另含於公司與其他）")
qrow(7, "rev", "營收", [7166, 7100, 7302, 6800, 28368, 7012, 7910, 9115, 10409, "=SUM(G7:J7)"], "Verified",
     R1 + "：FY2025 28,368；FY2026 34,446（Q4 10,409）", "stockanalysis 季報表（逐季相同）")
qrow(8, "chk1", "檢查：分部合計 − 營收（應為 0）", [f"={c}4+{c}5+{c}6-{c}7" for c in "BCDEFGHIJK"], "—", "—", "FY25 Q1–Q3 與 FY26 各季：公司分部表加總＝營收", "0")
qrow(9, "gmr", "non-GAAP 毛利率", [0.489, 0.492, 0.489, 0.481, "=F10/F7", 0.491, 0.500, 0.504, "=5263/J7", "=K10/K7"], "Verified",
     R1 + "：FY2025 全年 48.8%（四季加權 48.8%，見 F 欄）；FY26 Q4＝non-GAAP 毛利 5,263 ÷ 營收（50.6%；FY2026 全年 50.1%）", "GAAP 毛利率：stockanalysis 季報表毛利 ÷ 營收（差 0.1 個百分點內）", "0.0%")
qrow(10, "gp", "non-GAAP 毛利", [f"={c}7*{c}9" for c in "BCDE"] + ["=SUM(B10:E10)"] + [f"={c}7*{c}9" for c in "GHIJ"] + ["=SUM(G10:J10)"], "Derived", "營收 × 毛利率（毛利率為公司公布的一位小數）", "—")
qrow(11, "oi", "non-GAAP 營業利益", [2190, 2180, 2245, 1947, "=SUM(B11:E11)", 2107, 2536, 3096, 3676, "=SUM(G11:J11)"], "Verified",
     R1 + "：FY2025 8,562；FY2026 11,415（Q4 3,676）", "GAAP 營業利益（stockanalysis）：FY26 Q1 2,096 不含 BIS 和解金 253")
qrow(12, "opx", "non-GAAP 營業費用（毛利 − 營業利益）", [f"={c}10-{c}11" for c in "BCDEFGHIJ"] + ["=SUM(G12:J12)"], "Derived", "—", "FY26 Q4 實績 1,587（指引約 1,580）")
qrow(13, "ni", "non-GAAP 淨利", [1946, 1940, 1989, 1732, "=SUM(B13:E13)", 1899, 2286, 2795, 3321, "=SUM(G13:J13)"], "Verified",
     R1 + "：FY2025 7,607；FY2026 10,301（Q4 3,321）", "—")
qrow(14, "sh", "稀釋加權股數（百萬股）", [819, 812, 802, 798, 808, 799, 799, 800, "=sh_q4", "=K13/K15"], "Verified／Derived", R1, "FY2026＝淨利 ÷ 公布 EPS（Derived；公司公布全年稀釋 799）")
qrow(15, "eps", "non-GAAP 稀釋 EPS（美元）", [2.38, 2.39, 2.48, 2.17, 9.42, 2.38, 2.86, 3.50, 4.16, 12.89], "Verified",
     R1 + "：FY2025 9.42（四季合計 9.42）；FY2026 公布 12.89（四季合計 12.90，差為四捨五入；K 欄用公布值）", "財報前共識 FY2026 12.79（stockanalysis）", "0.00")
qrow(16, "geps", "GAAP 稀釋 EPS（美元；參考）", [1.45, 2.63, 2.22, 2.38, 8.66, 2.54, 3.51, 3.17, 3.40, 12.62], "Verified",
     R1 + "：FY2025 8.66（FY2024 8.61）", "stockanalysis 季報表（逐季相同）；FY26 Q1 含 BIS 和解金 253（每股 0.32）、Q2 含投資評價益", "0.00")
qrow(17, "gni", "GAAP 淨利（參考）", [1185, 2137, 1779, 1897, 6998, 2026, 2806, 2538, 2718, 10088], "Verified", R1, "stockanalysis 季報表")
qrow(18, "mfl", "半導體系統：晶圓代工、邏輯與其他 占比", [0.69, 0.66, 0.69, 0.65, None, 0.62, 0.67, 0.67, "=1-J19-J20", "=SUMPRODUCT(G18:J18,G4:J4)/K4"], "Verified",
     R1 + "（FY25 Q4 為舊口徑：FY25 Q4 新聞稿；FY2025 全年 67%）", "FY26 Q4＝1 − DRAM − Flash＝58%（Q4 FY2026 新聞稿 Foundry and logic 58%；FY2026 全年 63%）", "0%")
qrow(19, "mdr", "半導體系統：DRAM 占比", [0.27, 0.27, 0.22, 0.29, None, 0.34, 0.29, 0.26, "=q4_dr", "=SUMPRODUCT(G19:J19,G4:J4)/K4"], "Verified", R1 + "（FY2025 全年 26%；FY26 Q4 33%＝In 頁 q4_dr，Q4 FY2026 新聞稿；FY2026 全年 30%）", "Q3 FY26 DRAM（含 HBM 封裝）年增 52%（法說）", "0%")
qrow(20, "mnd", "半導體系統：Flash（NAND）占比", [0.04, 0.07, 0.09, 0.06, None, 0.04, 0.04, 0.07, "=q4_nd", "=SUMPRODUCT(G20:J20,G4:J4)/K4"], "Verified", R1 + "（FY2025 全年 7%；FY26 Q4 9%＝In 頁 q4_nd；FY2026 全年 7%）", "—", "0%")
qrow(21, "cn", "中國營收", [2243, 1774, 2548, 1964, "=SUM(B21:E21)", 2095, 2087, 2506, 2642, "=SUM(G21:J21)"], "Verified", R1 + "：FY2025 8,529（30%；FY2024 10,117、37%）", "Reuters：中國占比降至約 25%（Yahoo Finance 2025-11-14）")
qrow(22, "cnp", "中國占營收", [f"={c}21/{c}7" for c in "BCDEFGHIJK"], "Derived", "公司：Q1 30%、Q2 27%、Q3 28%、Q4 25%；FY2026 27%", "公司 Q4 法說：2027 年中國出貨占比可能低於 25%", "0.0%")
qrow(23, "ck2", "檢查：四季合計 − 全年公布值（營收、毛利率、營業利益、淨利、EPS、中國 依序在 B–G 欄）", ["=SUM(B7:E7)-F7", "=F9-0.488", "=F11-8562", "=F13-7607", "=SUM(B15:E15)-F15", "=F21-8529"], "—", "—", "毛利率差為四捨五入（公司公布 48.8%）", "0.000")
for nm, rr in (("ss", 4), ("ags", 5), ("oth", 6), ("rev", 7), ("gp", 10), ("oi", 11), ("ni", 13), ("sh", 14), ("eps", 15)):
    defname(f"a25_{nm}", f"Q!$F${rr}")
for nm, rr in (("ss", 4), ("ags", 5), ("oth", 6), ("rev", 7), ("gp", 10), ("oi", 11), ("opx", 12), ("ni", 13), ("sh", 14), ("eps", 15)):
    defname(f"an_{nm}", f"Q!$K${rr}")
Q.cell(26, 1, "FY2026 的組成（前三季＋第四季，皆實績；v0.4.8 以前第四季為指引）").font = BOLD
hdr(Q, 27, ["項目", "前三季實績", "第四季實績", "FY2026 實績", "FY2025", "年增", "第四季 × 4（年化）"])
for i, (lab, rr, fmt) in enumerate((("營收", 7, "#,##0"), ("半導體系統", 4, "#,##0"), ("AGS", 5, "#,##0"), ("其他", 6, "#,##0"), ("non-GAAP 營業利益", 11, "#,##0"), ("non-GAAP EPS", 15, "0.00")), 28):
    Q.cell(i, 1, lab)
    Q.cell(i, 2, f"=SUM(G{rr}:I{rr})").number_format = fmt; Q.cell(i, 3, f"=J{rr}").number_format = fmt; Q.cell(i, 4, f"=K{rr}").number_format = fmt
    Q.cell(i, 5, f"=F{rr}").number_format = fmt; Q.cell(i, 6, f"=D{i}/E{i}-1").number_format = "0.0%"; Q.cell(i, 7, f"=C{i}*4").number_format = fmt
Q.cell(35, 1, "non-GAAP 營業利益率：FY2025"); Q.cell(35, 2, "=a25_oi/a25_rev").number_format = "0.0%"
Q.cell(36, 1, "non-GAAP 營業利益率：FY2026 實績"); Q.cell(36, 2, "=an_oi/an_rev").number_format = "0.0%"
Q.cell(37, 1, "財報前共識 FY2026 營收、EPS（stockanalysis 2026-10-16；只作歷史對照）"); Q.cell(37, 2, "=cons_rev26").number_format = "#,##0"; Q.cell(37, 3, "=cons_eps26").number_format = "0.00"
Q.cell(39, 1, "FY2027 第一季公司指引（Q4 FY2026 新聞稿與法說，2026-11-12；14 週季，比一般季多一週；只作 Recon 對照，不進模型推導）").font = BOLD
hdr(Q, 40, ["項目", "指引（中點）", "低", "高", "單位", "標記", "來源"])
_G1 = "AMAT Q4 FY2026 新聞稿 Business Outlook（8-K Ex.99.1，2026-11-12）"
_G2 = "AMAT Q4 FY2026 法說（2026-11-12；stockanalysis 逐字稿 673413-q4-2026）"
for i_, (k_, lab_, v_, lo_, hi_, u_, src_, fm_) in enumerate((
        ("g27q1_rev", "營收", 11100, 10600, 11600, "US$M", _G1 + "：11,100 ± 500（年增 58%）", "#,##0"),
        ("g27q1_eps", "non-GAAP 稀釋 EPS", 4.35, 4.15, 4.55, "US$", _G1 + "：4.35 ± 0.20（含公司內部無形資產移轉稅務利益每股 0.04）", "0.00"),
        ("g27q1_ss", "半導體系統", 8700, None, None, "US$M", _G2 + "：約 8.7B（年增 69%）", "#,##0"),
        ("g27q1_ags", "AGS 服務", 2000, None, None, "US$M", _G2 + "：約 2.0B（年增 28%；14 週有利服務營收）", "#,##0"),
        ("g27q1_oth", "其他（含顯示器）", 400, None, None, "US$M", _G2 + "：約 400（顯示器每季約 400）", "#,##0"),
        ("g27q1_gm", "non-GAAP 毛利率", 0.508, None, None, "%", _G2 + "：約 50.8%", "0.0%"),
        ("g27q1_opx", "non-GAAP 營業費用", 1700, None, None, "US$M", _G2 + "：約 1.7B", "#,##0"),
        ("g27q1_tax", "non-GAAP 稅率", 0.13, None, None, "%", _G2 + "：約 13%", "0.0%")), 41):
    Q.cell(i_, 1, lab_)
    for j_, v2_ in ((2, v_), (3, lo_), (4, hi_)):
        if v2_ is not None:
            Q.cell(i_, j_, v2_).font = BLUE; Q.cell(i_, j_).number_format = fm_
    Q.cell(i_, 5, u_); Q.cell(i_, 6, "Interested-party"); Q.cell(i_, 7, src_)
    defname(k_, f"Q!$B${i_}")
Q.cell(49, 1, "公司 Q4 法說其他說法（Interested-party，只作敘述）：2027 年晶圓廠設備需求年增 30% 以上；CY2026 半導體系統成長逾 40%、先進封裝約 +90%；2027 年先進 DRAM 與先進封裝成長最強、先進代工邏輯強（組合與 2026 相近）、NAND 不遠、ICAPS 恢復成長；HBM 2027 仍很強；AGS 2027 約 +15%；中國出貨 2027 年可能低於 25%；無塵室空間是產業可裝機量的限制")
Q.column_dimensions["A"].width = 56
for c in "BCDEFGHIJK": Q.column_dimensions[c].width = 13
Q.column_dimensions["L"].width = 18; Q.column_dimensions["M"].width = 90; Q.column_dimensions["N"].width = 70
Q.freeze_panes = "B4"

# ---------------- Units：晶圓廠設備市場（日曆年 → 會計年度）與 AMAT 隱含份額 ----------------
YRS = range(2025, 2030)
col = {y: chr(ord("C") + y - 2025) for y in YRS}   # C＝2025 … G＝2029
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 晶圓廠設備市場（US$B；markets/equipment 成品，三情境）：日曆年 → AMAT 會計年度（FY(t)＝fyw×CY(t−1)＋(1−fyw)×CY(t)），以及 AMAT 半導體系統占市場的隱含份額（只作檢驗，不校準）"
hdr(UN, 3, ["項目", "單位"] + [str(y) for y in YRS] + ["說明"])
UR = {}; ur = 4
for s in SC:
    UN.cell(ur, 1, f"情境 {s}：日曆年（CY）").font = BOLD; ur += 1
    for key, lab, f in (("fl", "晶圓代工、邏輯與其他（先進邏輯＋其他代工邏輯＋其他前段）", lambda y: f"=la{s}_{y%100}+lo{s}_{y%100}+of{s}_{y%100}"),
                        ("dr", "DRAM（含 HBM）", lambda y: f"=dr{s}_{y%100}"), ("nd", "NAND", lambda y: f"=nd{s}_{y%100}")):
        UN.cell(ur, 1, "  " + lab); UN.cell(ur, 2, "US$B")
        for y in YRS: UN[f"{col[y]}{ur}"] = f(y); UN[f"{col[y]}{ur}"].number_format = "0.0"
        UR[(s, key, "cy")] = ur; ur += 1
    UN.cell(ur, 1, "  合計（晶圓前段）"); UN.cell(ur, 2, "US$B")
    for y in YRS: UN[f"{col[y]}{ur}"] = f"=SUM({col[y]}{ur-3}:{col[y]}{ur-1})"; UN[f"{col[y]}{ur}"].number_format = "0.0"
    UR[(s, "tot", "cy")] = ur; ur += 1
    UN.cell(ur, 1, f"情境 {s}：會計年度（FY；FY2025 需 CY2024，市場層沒有，留空）").font = BOLD; ur += 1
    for key, lab in (("fl", "晶圓代工、邏輯與其他"), ("dr", "DRAM（含 HBM）"), ("nd", "NAND"), ("tot", "合計（晶圓前段）")):
        UN.cell(ur, 1, "  " + lab); UN.cell(ur, 2, "US$B")
        for y in range(2026, 2030):
            UN[f"{col[y]}{ur}"] = f"=fyw*{col[y-1]}{UR[(s, key, 'cy')]}+(1-fyw)*{col[y]}{UR[(s, key, 'cy')]}"; UN[f"{col[y]}{ur}"].number_format = "0.0"
        UR[(s, key, "fy")] = ur; ur += 1
    ur += 1
UN.cell(ur, 1, "AMAT 半導體系統 ÷ 會計年度晶圓前段市場（隱含份額；情境 A；FY2027 起份額係數 sf 決定變化）").font = BOLD; ur += 1
UN_SHARE_ROW = ur   # 由 PL 填（PL 列號在後面才知道）
ur += 2
UN.cell(ur, 1, "說明：AMAT「Foundry, logic and other」含 ICAPS（成熟製程、功率、類比、物聯網等），故以設備市場的先進邏輯＋其他代工邏輯＋其他前段為對應；設備市場 v0.2 的 2026、2027 年與 SEMI 12 月預測接近（markets/equipment Recon），本模型只用各終端市場的成長指數，水準由 AMAT FY2026 錨點決定。")
UN.column_dimensions["A"].width = 64; UN.column_dimensions["B"].width = 10; UN.column_dimensions["H"].width = 60
for c in "CDEFG": UN.column_dimensions[c].width = 11

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
FYC = col   # FY 欄位同 C＝FY2025 … G＝FY2029
DEFP = dict(sf="sf", fyw="fyw", mdr="m_dr", mfl="m_fl", mnd="m_nd", cF="cF", cv="cv", oF="oF", ov="ov", nioi="nioi", bb="bb",
            aff=None, affv="aff_hit", cn="cn_cut", gags=None, goth=None, scn="A", wf=None)   # v0.13：Wattonomics 錨定案例用；預設不變（wf＝年→AI 分項係數儲存格）
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if s == "C" and "cn" not in over: P["cn"] = "cn_cut_C"   # 出口管制法案：保守情境折損較重（樂觀、基準用 cn_cut）
    if SIL.COORD_ALT and P["wf"] is None and s != "A":   # v0.4.5 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起設備市場 AI 分項（先進邏輯、DRAM 含 HBM）× wta（＝另一側讀數比值）；情境 A 不縮放
        P["wf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    aff = P["aff"] or f"aff_{s}"; gags = P["gags"] or f"g_ags_{s}"; gags27 = P["gags"] or ("g_ags_A" if s == "B" else gags); goth = P["goth"] or f"g_oth_{s}"
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "2025", "2026", "2027", "2028", "2029", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for c_, f in fs.items():
            ws[f"{c_}{r}"] = f; ws[f"{c_}{r}"].number_format = fmt
        ws.cell(r, 8, note); R[key] = r; r += 1
    ws.cell(r, 1, "A. 市場（日曆年 CY，US$B；讀 In 頁的設備市場成品）").font = BOLD; r += 1
    row("fl_c", "晶圓代工、邏輯與其他 CY", "US$B", {col[y]: f"=la{s}_{y%100}" + (f"*{P['wf'][y]}" if P['wf'] and y in P['wf'] else "") + f"+lo{s}_{y%100}+of{s}_{y%100}" for y in YRS}, "0.0")
    row("dr_c", "DRAM（含 HBM）CY", "US$B", {col[y]: f"=dr{s}_{y%100}" + (f"*{P['wf'][y]}" if P['wf'] and y in P['wf'] else "") for y in YRS}, "0.0")
    row("nd_c", "NAND CY", "US$B", {col[y]: f"=nd{s}_{y%100}" for y in YRS}, "0.0")
    ws.cell(r, 1, "B. 會計年度（FY；FY(t)＝fyw×CY(t−1)＋(1−fyw)×CY(t)）").font = BOLD; r += 1
    for k in ("fl", "dr", "nd"):
        row(f"{k}_f", {"fl": "晶圓代工、邏輯與其他 FY", "dr": "DRAM（含 HBM）FY", "nd": "NAND FY"}[k], "US$B",
            {col[y]: f"={P['fyw']}*{col[y-1]}{R[k+'_c']}+(1-{P['fyw']})*{col[y]}{R[k+'_c']}" for y in range(2026, 2030)}, "0.0")
    row("idx", "半導體系統需求指數（FY2026＝1；以 FY2026 終端市場權重加權）", "x",
        {col[y]: f"={P['mfl']}*{col[y]}{R['fl_f']}/$D{R['fl_f']}+{P['mdr']}*{col[y]}{R['dr_f']}/$D{R['dr_f']}+{P['mnd']}*{col[y]}{R['nd_f']}/$D{R['nd_f']}" for y in range(2026, 2030)},
        "0.000", "Σ 權重 × FY 市場 ÷ FY2026 市場")
    ws.cell(r, 1, "C. 損益（US$M；FY2025 實績、FY2026 實績（v0.4.9 起四季實績；作為推導錨點）、FY2027 起模型）").font = BOLD; r += 1
    row("ss0", "半導體系統：需求推導（調整前）", "US$M", {"C": "=a25_ss", "D": "=an_ss", **{col[y]: f"=$D{r}*{col[y]}{R['idx']}*{P['sf']}" for y in range(2027, 2030)}}, note="FY2027 起＝FY2026 錨點 × 需求指數 × 份額係數")
    row("ags0", "AGS：成長路徑（調整前）", "US$M", {"C": "=a25_ags", "D": "=an_ags", **{col[y]: f"={col[y-1]}{r}*(1+{gags27 if y == 2027 else gags})" for y in range(2027, 2030)}}, note="FY2027：情境 A、B 都用公司 2027 年說法（g_ags_A）；情境 C 與 FY2028 起用各情境成長率")
    row("adj", "出口管制與中國調整（依半導體系統、AGS 營收比例分攤到兩分部）", "US$M", {"C": 0, "D": 0, **{col[y]: f"=-MAX({P['affv']}*{aff},{P['cn']}*cn_sh*({col[y]}{R['ss0']}+{col[y]}{R['ags0']})" + (f"*(1-{P['fyw']})" if y == 2027 else "") + ")" for y in range(2027, 2030)}},
        note="關係企業規則恢復與中國營收下修取較大者（兩者都是中國客戶，不重複扣）；下修讀 In 頁 cn_cut（A、B，−20%）與 cn_cut_C（C，−40%），CY2027 起，FY2027 只算落在 CY2027 的月份")
    row("ss", "半導體系統營收", "US$M", {col[y]: f"={col[y]}{R['ss0']}+{col[y]}{R['adj']}*{col[y]}{R['ss0']}/({col[y]}{R['ss0']}+{col[y]}{R['ags0']})" for y in YRS}, note="官方分部 Semiconductor Systems")
    row("ags", "AGS 服務營收", "US$M", {col[y]: f"={col[y]}{R['ags0']}+{col[y]}{R['adj']}*{col[y]}{R['ags0']}/({col[y]}{R['ss0']}+{col[y]}{R['ags0']})" for y in YRS}, note="官方分部 Applied Global Services")
    row("oth", "其他（含顯示器）營收", "US$M", {"C": "=a25_oth", "D": "=an_oth", **{col[y]: f"={col[y-1]}{r}*(1+{goth})" for y in range(2027, 2030)}}, note="官方：Corporate and Other（含顯示器）")
    row("rev", "營收", "US$M", {col[y]: f"={col[y]}{R['ss']}+{col[y]}{R['ags']}+{col[y]}{R['oth']}" for y in YRS})
    row("chk", "檢查：分部合計 − 合併營收（FY2025 實績、FY2026 錨點）", "US$M", {"C": f"=C{R['ss']}+C{R['ags']}+C{R['oth']}-a25_rev", "D": f"=D{R['ss']}+D{R['ags']}+D{R['oth']}-an_rev"}, "#,##0.0")
    row("gm", "non-GAAP 毛利率", "%", {"C": "=a25_gp/a25_rev", "D": "=an_gp/an_rev", **{col[y]: f"=1-({P['cF']}+{P['cv']}*{col[y]}{R['rev']})/{col[y]}{R['rev']}" for y in range(2027, 2030)}}, "0.0%", "營業成本＝固定＋變動×營收（兩點推導）")
    row("gp", "non-GAAP 毛利", "US$M", {col[y]: f"={col[y]}{R['rev']}*{col[y]}{R['gm']}" for y in YRS})
    row("opx", "non-GAAP 營業費用", "US$M", {"C": "=opex25", "D": "=opex26", **{col[y]: f"={P['oF']}+{P['ov']}*{col[y]}{R['rev']}" for y in range(2027, 2030)}}, note="固定＋變動×營收（兩點推導）")
    row("oi", "non-GAAP 營業利益", "US$M", {col[y]: f"={col[y]}{R['gp']}-{col[y]}{R['opx']}" for y in YRS})
    row("oim", "non-GAAP 營業利益率", "%", {col[y]: f"={col[y]}{R['oi']}/{col[y]}{R['rev']}" for y in YRS}, "0.0%")
    row("ni", "non-GAAP 淨利", "US$M", {"C": "=a25_ni", "D": "=an_ni", **{col[y]: f"={col[y]}{R['oi']}*{P['nioi']}" for y in range(2027, 2030)}})
    row("sh", "稀釋股數", "百萬股", {"C": "=a25_sh", "D": "=an_sh", **{col[y]: f"=$D{r}*(1-{P['bb']})^{y-2026}" for y in range(2027, 2030)}}, "#,##0.0")
    row("eps", "non-GAAP 稀釋 EPS", "US$", {"C": "=a25_eps", "D": "=an_eps", **{col[y]: f"={col[y]}{R['ni']}/{col[y]}{R['sh']}" for y in range(2027, 2030)}}, "0.00",
        "FY2026＝公司公布全年 non-GAAP 稀釋 EPS 12.89（v0.4.9 起；四季實績）")
    row("shr", "半導體系統 ÷ FY 晶圓前段市場（隱含份額）", "%", {col[y]: f"={col[y]}{R['ss0']}/1000/({col[y]}{R['fl_f']}+{col[y]}{R['dr_f']}+{col[y]}{R['nd_f']})" for y in range(2026, 2030)}, "0.0%",
        "檢驗用；FY2027 起等於 FY2026 份額 × 份額係數 × 組合效果")
    R["end"] = r
    return R

# ---------------- PL：三情境 ----------------
def _pg(x):   # 年增率文字（讀上游值，不寫死）
    return f"{'＋' if x >= 0 else '−'}{abs(x) * 100:.0f}%"
def _mg(s, ys=(2027, 2028, 2029)):   # 情境 s 晶圓前段五分項合計的年增（markets/equipment 現行成品）
    t = [sum(SEG[(k, s)][0][j] for k in SEG_LAB) for j in range(5)]
    return "、".join(f"{y} {_pg(t[y - 2025] / t[y - 2026] - 1)}" for y in ys)
PL = wb.create_sheet("PL")
PL["A1"] = "PL — Applied Materials 損益（US$M；non-GAAP；FY2025、FY2026 為實績（FY2026 為推導錨點；v0.4.9 起四季實績），FY2027–FY2029 為模型）。三情境各一個完整推導區塊（見下方），本頁頂端為摘要"
PB = {}; r0 = 40
TITLES = {"A": f"情境 A：設備市場續增（{_mg('A')}；markets/equipment）",
          "B": f"情境 B：設備市場 {_mg('B')}；AGS FY2027 同公司說法、之後放緩",
          "C": f"情境 C：設備市場 {_mg('C')}；關係企業規則恢復；AGS、顯示器放緩"}
for s in SC:
    PB[s] = engine(PL, r0, TITLES[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026A", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "US$M", "#,##0"), ("ss", "  半導體系統", "US$M", "#,##0"), ("ags", "  AGS 服務", "US$M", "#,##0"),
                                ("gm", "non-GAAP 毛利率", "%", "0.0%"), ("oi", "non-GAAP 營業利益", "US$M", "#,##0"), ("oim", "non-GAAP 營業利益率", "%", "0.0%"),
                                ("ni", "non-GAAP 淨利", "US$M", "#,##0"), ("eps", "non-GAAP EPS", "US$", "0.00")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in YRS:
            PL[f"{FYC[y]}{sr}"] = f"={FYC[y]}{PB[s][key]}"; PL[f"{FYC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "讀法：FY2026 三情境相同（錨點）；FY2027 的 1/6 落在 CY2026、5/6 在 CY2027，設備市場三情境從 CY2027 起不同（設備市場 v0.2），FY2027 的情境差異來自設備市場與情境 C 的出口管制調整；FY2028 起差異擴大。").font = BOLD
PL_NOTE_ROW = sr
PL.column_dimensions["A"].width = 58; PL.column_dimensions["B"].width = 10; PL.column_dimensions["H"].width = 60
for c in "CDEFG": PL.column_dimensions[c].width = 14
# Units 頁的隱含份額列（引用 PL 情境 A 區塊）
UN.cell(UN_SHARE_ROW, 1, "  情境 A"); UN.cell(UN_SHARE_ROW, 2, "%")
for y in range(2026, 2030):
    UN[f"{col[y]}{UN_SHARE_ROW}"] = f"=PL!{col[y]}{PB['A']['shr']}"; UN[f"{col[y]}{UN_SHARE_ROW}"].number_format = "0.0%"
UN.cell(UN_SHARE_ROW, 8, "AMAT 半導體系統也含先進封裝等後段設備，故份額略高於純前段口徑")

# ---------------- Val：P/E 估值 ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（美元；non-GAAP EPS）。跨公司規則：合理倍數＝10 年（2016–2025 年底）P/E 的分位，依循環位置：見頂年 25 分位、中段中位數、谷底 75 分位。循環位置依設備股共用規則（見第 4 節）。本版未做先驗，無 Andy 合理 P/E 對照"
V["A2"] = "P/E 定義（自算）：日曆年底收盤價（未調整股利）÷ 當年 10 月結束的會計年度 FY(t) 的 non-GAAP 稀釋 EPS（FY(t) 有 10/12 落在日曆年 t，與模型對 FY2027 EPS 套用倍數的口徑一致）；GAAP 口徑另列對照"
V.cell(4, 1, "1. 公司公布 EPS（會計年度，美元）— 兩個口徑、兩個來源").font = BOLD
hdr(V, 5, ["會計年度（10 月底結束）", "non-GAAP 稀釋 EPS（公司新聞稿）", "GAAP 稀釋 EPS（公司新聞稿）", "GAAP EPS（macrotrends）", "GAAP 兩來源差距", "標記", "說明"])
EPSD = [(2016, 1.75, 1.54, 1.54, "公司 FY2016 Q4 新聞稿（SEC 8-K 2016-11）"), (2017, 3.25, 3.17, 3.25, "公司 FY2018 Q4 新聞稿（FY2017 比較數）；macrotrends 為 ASC 606 追溯重編後"),
        (2018, 4.45, 3.23, 2.96, "公司 FY2018 Q4 新聞稿；macrotrends 為 ASC 606 追溯重編後（FY2019 採用）"), (2019, 3.04, 2.86, 2.86, "公司 FY2020 Q4 新聞稿（FY2019 比較數）"),
        (2020, 4.17, 3.92, 3.92, "公司 FY2020 Q4 新聞稿"), (2021, 6.84, 6.40, 6.40, "公司 FY2021 Q4 新聞稿"),
        (2022, 7.70, 7.44, 7.44, "公司 FY2023 Q4 新聞稿（FY2022 比較數）"), (2023, 8.05, 8.11, 8.11, "公司 FY2023 Q4 新聞稿"),
        (2024, 8.65, 8.61, 8.61, "公司 FY2025 Q4 新聞稿（FY2024 比較數）"), (2025, 9.42, 8.66, 8.66, "公司 FY2025 Q4 新聞稿；stockanalysis 8.66")]
EP = {}
for i, (fy_, ng, ga, mt, note) in enumerate(EPSD, 6):
    V.cell(i, 1, f"FY{fy_}")
    for j, v in ((2, ng), (3, ga), (4, mt)): V.cell(i, j, v).font = BLUE; V.cell(i, j).number_format = "0.00"
    V.cell(i, 5, f"=D{i}/C{i}-1").number_format = "0.0%"
    V.cell(i, 6, "Verified"); V.cell(i, 7, note); EP[fy_] = i
V.cell(16, 1, "規則用 non-GAAP（模型 EPS、公司指引、共識同口徑）。non-GAAP 的第二來源：未找到（各資料商多列 GAAP）；GAAP 兩來源除 FY2017、FY2018（ASC 606 重編）外相同")
V.cell(18, 1, "2. 10 年 P/E（年底）").font = BOLD
hdr(V, 19, ["年底", "收盤價（未調整）", "non-GAAP EPS FY(t)", "GAAP EPS FY(t)", "P/E non-GAAP（自算）", "P/E GAAP（自算）", "companiesmarketcap P/E", "自算 GAAP − cmc", "股利調整後收盤（statmuse）", "標記", "來源／說明"])
PX = {2016: 32.27, 2017: 51.12, 2018: 32.74, 2019: 61.04, 2020: 86.30, 2021: 157.36, 2022: 97.38, 2023: 162.07, 2024: 162.63, 2025: 256.99}
ADJ = {2016: 29.10, 2017: 46.52, 2018: 30.27, 2019: 57.47, 2020: 82.31, 2021: None, 2022: None, 2023: None, 2024: None, 2025: 256.08}
CMC = {2016: 18.6, 2017: 14.7, 2018: 9.20, 2019: 20.0, 2020: 21.0, 2021: 23.5, 2022: 12.7, 2023: 19.6, 2024: 18.6, 2025: 29.5}
for i, y in enumerate(range(2016, 2026), 20):
    V.cell(i, 1, f"{y}-12")
    V.cell(i, 2, PX[y]).font = BLUE
    V.cell(i, 3, f"=B{EP[y]}"); V.cell(i, 4, f"=C{EP[y]}")
    V.cell(i, 5, f"=B{i}/C{i}"); V.cell(i, 6, f"=B{i}/D{i}")
    V.cell(i, 7, CMC[y]).font = BLUE; V.cell(i, 8, f"=F{i}-G{i}")
    if ADJ[y] is not None: V.cell(i, 9, ADJ[y]).font = BLUE
    for c in "BCDI": V[f"{c}{i}"].number_format = "0.00"
    for c in "EFGH": V[f"{c}{i}"].number_format = "0.0"
    V.cell(i, 10, "Verified／Derived")
    V.cell(i, 11, {2018: "FY2018 non-GAAP EPS 4.45 為當年高峰（稅改後）→ P/E 7.4 為極端低值", 2025: "statmuse 2025-12-31 收盤 256.08（股利調整後）；digrin 未調整 256.99"}.get(y, "收盤價：digrin（Real price，未調整）"))
V.cell(31, 1, "收盤價來源1：digrin（AMAT Price History 的 Real price，未調整股利）；來源2：statmuse 年底收盤（股利調整後，2016–2020、2025）——兩者比值 0.90–1.00 隨年份遞增，符合股利調整，故未調整價可信；2021–2024 第二來源：未找到。companiesmarketcap 的年底 P/E 為 GAAP TTM 口徑，與自算 GAAP 差距見 H 欄（−1.0 至 +2.0）。")
V.cell(33, 1, "3. 分位（10 年）").font = BOLD
hdr(V, 34, ["統計", "P/E non-GAAP（自算；規則用）", "P/E GAAP（自算；參考）", "cmc P/E（參考）", "用途"])
for i, (nm, p, use) in enumerate((("25 分位", 0.25, "見頂年"), ("中位數", 0.5, "中段"), ("75 分位", 0.75, "谷底")), 35):
    V.cell(i, 1, nm); V.cell(i, 5, use)
    V.cell(i, 2, f"=PERCENTILE(E20:E29,{p})"); V.cell(i, 3, f"=PERCENTILE(F20:F29,{p})"); V.cell(i, 4, f"=PERCENTILE(G20:G29,{p})")
    for c in "BCD": V[f"{c}{i}"].number_format = "0.0"
V.cell(38, 1, "年數"); V["B38"] = "=COUNT(E20:E29)"; V["C38"] = "=COUNT(F20:F29)"; V["D38"] = "=COUNT(G20:G29)"
defname("pe_peak", "Val!$B$35"); defname("pe_mid", "Val!$B$36"); defname("pe_trough", "Val!$B$37")
V.cell(40, 1, "敏感度：去掉 2018 年（non-GAAP 極端低值 7.4）後的分位（9 年）").font = BOLD
hdr(V, 41, ["統計", "P/E non-GAAP（不含 2018）"])
for i, (nm, p) in enumerate((("25 分位", 0.25), ("中位數", 0.5), ("75 分位", 0.75)), 42):
    V.cell(i, 1, nm); V.cell(i, 2, f"=PERCENTILE(L20:L29,{p})").number_format = "0.0"
for i in range(20, 30):
    V.cell(i, 12, f'=IF(A{i}="2018-12","",E{i})').number_format = "0.0"
V.cell(19, 12, "輔助：不含 2018")

V.cell(59, 1, "4. 循環位置（設備股共用規則；見頂年度讀設備市場模型，不在本模型另訂）").font = BOLD
V.cell(60, 1, CP.rule_text(PEAK) + "。AMAT 的 FY(t)（約 t−1 年 11 月～t 年 10 月）有 10/12 落在日曆年 t，直接對照 t，不平移")
hdr(V, 61, ["情境", "設備市場見頂年度", "FY2027 對照日曆年", "判定", "倍數", "規則"])
for i, s in enumerate(SC, 62):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}"); V.cell(i, 3, 2027).font = BLUE
    V.cell(i, 4, "=" + CP.excel_rule(f"C{i}", f"pk_{s}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 6, "tools/cycle_position.py")
V.cell(66, 1, "5. 隱含股價（美元；約 FY2027 年底，未折現）：規則值＝FY2027 EPS × 依循環位置的倍數；其餘倍數僅供參考").font = BOLD
hdr(V, 67, ["情境", "EPS 年度", "EPS", "倍數類型", "倍數", "隱含股價", "相對現價", "備註"])
vr = 68; VAL = {}
for s in SC:
    for y, typ, nm in ((2027, f"E{62 + SC.index(s)}", "rule"), (2027, "pe_peak", "參考：25 分位"), (2027, "pe_mid", "參考：中位數"), (2027, "pe_trough", "參考：75 分位"),
                       (2028, "pe_peak", "參考：25 分位"), (2028, "pe_mid", "參考：中位數"), (2028, "pe_trough", "參考：75 分位")):
        V.cell(vr, 1, s); V.cell(vr, 2, f"FY{y}"); V.cell(vr, 3, f"=PL!{FYC[y]}{SUMR[(s,'eps')]}").number_format = "0.00"
        V.cell(vr, 4, nm if nm != "rule" else f'="規則值："&D{62 + SC.index(s)}'); V.cell(vr, 5, f"={typ}").number_format = "0.0"
        V.cell(vr, 6, f"=C{vr}*E{vr}").number_format = "#,##0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
        if nm == "rule":
            for c in range(1, 9): V.cell(vr, c).fill = KEY
            VAL[s] = vr
        vr += 1
V.cell(vr + 1, 1, "6. 目前倍數").font = BOLD
hdr(V, vr + 2, ["項目", "A", "B", "C", "備註"])
fr = vr + 3; FR = {}
for key, nm, f, fm, note in (("px", "現價（stockanalysis 2026-10-23 收盤）", "=px", "0.00", ""),
                             ("sa", "遠期 P/E：stockanalysis", "=sa_fpe", "0.0", "stockanalysis 顯示 21.39x"),
                             ("cons", "現價 ÷ 共識 FY2027 EPS（19.40，2026-12-11）", "=px/cons_eps27", "0.0", "與 stockanalysis 遠期 P/E 接近（其遠期 EPS 為未來 12 月或 FY2027 共識）"),
                             ("ttm", "現價 ÷ 近 12 月 non-GAAP EPS（FY26 Q1–Q4，v0.4.9 起）", "=px/SUM(Q!G15:J15)", "0.0", "GAAP 口徑另見 Hist 頁（FY2026 GAAP EPS 12.62）"),
                             ("e26", "現價 ÷ FY2026 EPS（實績）", None, "0.0", "三情境相同"),
                             ("e27", "現價 ÷ FY2027 EPS（模型）", None, "0.0", ""),
                             ("e28", "現價 ÷ FY2028 EPS（模型）", None, "0.0", ""),
                             ("rat", "現價 ÷ FY2027 EPS（A）÷ 規則倍數（A）", None, "0.00", ">1＝現價高於規則給的倍數")):
    V.cell(fr, 1, nm); V.cell(fr, 5, note); FR[key] = fr
    if f: V.cell(fr, 2, f).number_format = fm
    elif key in ("e26", "e27", "e28"):
        y = {"e26": 2026, "e27": 2027, "e28": 2028}[key]
        for j, s in enumerate(SC): V.cell(fr, 2 + j, f"=px/PL!{FYC[y]}{SUMR[(s,'eps')]}").number_format = fm
    else:
        V.cell(fr, 2, f"=B{FR['e27']}/E62").number_format = fm
    fr += 1
V_END = fr

# ---------------- Val 第 0 節：目標價與上檔空間（v0.1.1 新增；放在既有空白列，不位移既有列） ----------------
TP0 = 46; TPR = {}
assert all(V.cell(rw, c).value is None for rw in range(TP0 - 1, TP0 + 9) for c in range(1, 12)), TP0
assert V["A3"].value is None
V["A3"] = f"目標價與上檔空間：見第 0 節（本頁第 {TP0} 列；v0.1.1 新增，為了不位移既有列而放在空白列）"
V.cell(TP0, 1, "0. 目標價與上檔空間（12 個月，情境加權；權重為 In 頁 tp_wA／tp_wB／tp_wC，Andy 可改）").font = BOLD
for k_, (key_, lab_) in enumerate((("tp", "目標價（12 個月，情境加權）"), ("up", "上檔空間（目標價 ÷ 現價 − 1）"),
        ("A", "情境 A 隱含價（樂觀）"), ("B", "情境 B 隱含價（基準）"), ("C", "情境 C 隱含價（下檔）"),
        ("w", "情境權重 A／B／C"), ("m", "目標價方法")), TP0 + 1):
    V.cell(k_, 1, lab_); TPR[key_] = k_
V.cell(TPR["tp"], 2, f"=tp_wA*B{TPR['A']}+tp_wB*B{TPR['B']}+tp_wC*B{TPR['C']}").number_format = "#,##0"
V.cell(TPR["tp"], 5, "＝權重 A × 情境 A 隱含價＋權重 B × 情境 B 隱含價＋權重 C × 情境 C 隱含價（US$）")
V.cell(TPR["up"], 2, f"=B{TPR['tp']}/px-1").number_format = "0.0%"
V.cell(TPR["up"], 5, "相對「" + V.cell(FR["px"], 1).value + "」")
for s_ in SC:
    V.cell(TPR[s_], 2, f"=F{VAL[s_]}").number_format = "#,##0"
    V.cell(TPR[s_], 5, f"＝規則值隱含股價 F{VAL[s_]}（{TITLES[s_]}）")
for j_, s_ in enumerate(SC):
    V.cell(TPR["w"], 2 + j_, f"=tp_w{s_}").number_format = "0%"
V.cell(TPR["w"], 5, "In 頁輸入（Assumed，Andy 可改）：B 欄＝情境 A、C 欄＝情境 B、D 欄＝情境 C")
V.cell(TPR["m"], 2, "P/E 規則值：各情境 FY2027 non-GAAP EPS × 2016–2025 年底 non-GAAP P/E（自算）依設備股共用循環規則取分位（見頂＝25 分位、中段＝中位數、谷底＝75 分位；見頂年讀 markets/equipment）。隱含價約為 FY2027 年底價、未折現，作 12 個月目標價的近似；情境 A／B／C 即本模型三個設備市場情境（A 最高、C 最低）。偏誤：十年倍數含 2018 年極端低值（7.4x），去掉後分位略高（第 3 節敏感度），目標價可能略偏低。")
for c_ in range(1, 6):
    V.cell(TPR["tp"], c_).fill = KEY; V.cell(TPR["up"], c_).fill = KEY
V.cell(TPR["tp"], 1).font = BOLD
defname("tp_price", f"Val!$B${TPR['tp']}"); defname("tp_upside", f"Val!$B${TPR['up']}")
V.column_dimensions["A"].width = 50
for c in "BCDEFGHIJ": V.column_dimensions[c].width = 16
V.column_dimensions["K"].width = 80

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A）：對 FY2027、FY2028 營收與 EPS 的影響。每個案例是一個完整的推導區塊（本頁下方，與 PL 同一引擎）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收 US$M", "FY2027 EPS US$", "相對基準", "FY2028 營收 US$M", "FY2028 EPS US$", "相對基準"])
cases = [("份額係數 0.95", "AMAT 份額 −5%（中國國產替代、競爭）", dict(sf="sf_lo")), ("份額係數 1.05", "份額 +5%（環繞式閘極、背面供電、先進封裝）", dict(sf="sf_hi")),
         ("第四季 DRAM 占比 29%", "FY2026 終端權重偏向代工邏輯（實績 33% −4 個百分點）", dict(mdr="m_dr_lo", mfl="m_fl_lo")), ("第四季 DRAM 占比 37%", "權重偏向 DRAM（+4 個百分點）", dict(mdr="m_dr_hi", mfl="m_fl_hi")),
         ("會計年度權重 1/12", "FY 幾乎等於日曆年", dict(fyw="fyw_lo")), ("會計年度權重 3/12", "設備出貨領先一季", dict(fyw="fyw_hi")),
         ("營業成本變動比例 75%", "固定成本較多 → 毛利率對營收更敏感", dict(cF="(1-phic_lo)*cogs25", cv="phic_lo*cogs25/a25_rev")),
         ("營業成本變動比例 95%", "幾乎全變動 → 毛利率接近持平", dict(cF="(1-phic_hi)*cogs25", cv="phic_hi*cogs25/a25_rev")),
         ("營業費用變動比例 35%", "FY2025 營業費用中變動部分 35%", dict(oF="(1-phi_lo)*opex25", ov="phi_lo*opex25/a25_rev")),
         ("營業費用變動比例 75%", "變動 75%（費用隨營收擴張）", dict(oF="(1-phi_hi)*opex25", ov="phi_hi*opex25/a25_rev")),
         ("AGS 成長 11%", "情境 A −4 個百分點", dict(gags="g_ags_A_lo")), ("AGS 成長 19%", "情境 A +4 個百分點", dict(gags="g_ags_A_hi")),
         ("其他 −10%／年", "顯示器下滑", dict(goth="g_oth_A_lo")), ("其他 +10%／年", "", dict(goth="g_oth_A_hi")),
         ("淨利÷營業利益 0.85", "稅率上升", dict(nioi="nioi_lo")), ("淨利÷營業利益 FY2026 錨點值", "含稅務利益", dict(nioi="nioi_hi")),
         ("淨回購 0%／年", "", dict(bb="bb_lo")), ("淨回購 2.5%／年", "", dict(bb="bb_hi")),
         ("關係企業規則恢復（US$600M／年）", "情境 A 加上 C 的出口管制假設", dict(aff="1")),
         ("關係企業規則恢復（US$900M／年）", "影響 +50%", dict(aff="1", affv="aff_hit_hi")),
         ("中國營收不折損（沒有法案影響）", "半導體系統＋AGS 中的中國部分；基準情境 A 已折損 20%", dict(cn="0")), ("中國營收 −40%", "", dict(cn="cn_cut_hi"))]
def put_case(i, name, setting, R, pre=""):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    SE[f"C{i}"] = f"={pre}{FYC[2027]}{R['rev']}"; SE[f"D{i}"] = f"={pre}{FYC[2027]}{R['eps']}"; SE[f"F{i}"] = f"={pre}{FYC[2028]}{R['rev']}"; SE[f"G{i}"] = f"={pre}{FYC[2028]}{R['eps']}"
    SE[f"E{i}"] = f"=D{i}/D$4-1"; SE[f"H{i}"] = f"=G{i}/G$4-1"
    for c in "CF": SE[f"{c}{i}"].number_format = "#,##0"
    for c in "DG": SE[f"{c}{i}"].number_format = "0.00"
    for c in "EH": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
SB = {}
base_row = 60
for n, (nm, setting, ov) in enumerate(cases):
    SB[nm] = engine(SE, base_row + n * 32, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm])
nn = 5 + len(cases)
put_case(nn, "設備市場情境 B", f"{_mg('B')}；AGS FY2027 15%、之後 11%；其他 −5%", PB["B"], "PL!")
put_case(nn + 1, "設備市場情境 C", f"{_mg('C')}；關係企業規則恢復；AGS 7%、其他 −10%", PB["C"], "PL!")
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：FY2027 有 5/6 落在 CY2027，設備市場三情境從 CY2027 起不同（設備市場 v0.2），所以市場情境對 FY2027 已有影響、對 FY2028 更大；對 FY2027 最敏感的是份額、營業成本與營業費用的固定／變動拆分、出口管制。")
SENS_NOTE = nn + 3
SE.column_dimensions["A"].width = 40; SE.column_dimensions["B"].width = 46
for c in "CDEFGH": SE.column_dimensions[c].width = 15

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、公司說法、SEMI、FY2027 第一季指引年化。只作事後對照，不為對上數字而調整參數。差距 > 10% 的原因見 README"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0", pt=False):
    global rr_
    RC.cell(rr_, 1, label); RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv_, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv_, getter(s)).number_format = fmt
        L = chr(64 + cv_)
        RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y: (lambda s: f"=PL!{FYC[y]}{SUMR[(s, key)]}")
RC.cell(rr_, 1, "A. 共識（stockanalysis；FY2026 為財報前 2026-10-16、FY2027 為 2026-12-11；只作對照）").font = BOLD; rr_ += 1
rec("FY2026 營收（實績）vs 財報前共識", "=cons_rev26", pl("rev", 2026), "stockanalysis（2026-10-16，財報前）", "v0.4.9 起 FY2026＝四季實績（2026-11-12 公布），非模型預測；共識為財報前，只作歷史對照")
rec("FY2026 non-GAAP EPS（實績）vs 財報前共識", "=cons_eps26", pl("eps", 2026), "stockanalysis（2026-10-16，財報前）", "公司公布 12.89", "0.00")
rec("FY2027 營收", "=cons_rev27", pl("rev", 2027), "stockanalysis（2026-12-11，財報後）", "")
rec("FY2027 non-GAAP EPS", "=cons_eps27", pl("eps", 2027), "stockanalysis（2026-12-11，財報後）", "", "0.00")
RC.cell(rr_, 1, "B. FY2027 第一季指引年化（× 4 × 13/14：Q1 為 14 週）vs FY2027 模型（v0.4.8 以前為 FY2026 Q4 指引 × 4）").font = BOLD; rr_ += 1
rec("半導體系統", "=g27q1_ss*4*13/14", pl("ss", 2027), "公司 FY2027 Q1 指引（Q 頁）", "模型 FY2027 若高於第一季年化，代表模型假設 FY2027 後續各季比第一季（13 週換算）再成長")
rec("營收", "=g27q1_rev*4*13/14", pl("rev", 2027), "公司 FY2027 Q1 指引（Q 頁）", "")
RC.cell(rr_, 1, "C. 市場與公司說法").font = BOLD; rr_ += 1
rec("AGS FY2026 年增（重編口徑）vs 公司 CY2026「>20%」", 0.20, lambda s: f"=PL!D{PB[s]['ags']}/PL!C{PB[s]['ags']}-1", "公司 Q3 FY26 法說", "FY 與 CY 口徑差一季", fmt="0.0%", pt=True)
rec("AI 相關占 2025→2027 設備增量：設備市場模型 vs 公司「約 80%」", "=co_ai27", lambda s: "=ai_inc27", "公司 Q3 FY26 法說；markets/equipment",
    "公司口徑含先進封裝與先進代工邏輯、DRAM；模型較低，代表公司看的成長更集中在 AI 相關（只作對照，不改上游）", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "D. 其他資訊（非對帳）").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "AMAT 半導體系統 FY2026 ÷ SEMI 晶圓前段 CY2026（隱含份額）"); RC.cell(rr_, 2, "=semi_wfe26").number_format = "0.0"; RC.cell(rr_, 3, f"=PL!D{PB['A']['ss']}/1000/semi_wfe26").number_format = "0.0%"; RC.cell(rr_, 9, "SEMI 2026 年 12 月（equipment 成品）"); RC.cell(rr_, 10, "對設備市場模型的 FY 口徑見 Units 頁；AMAT 半導體系統另含先進封裝等"); rr_ += 1
RC.cell(rr_, 1, "FY2026 前三季營收 ÷ FY2026 實績"); RC.cell(rr_, 3, "=SUM(Q!G7:I7)/an_rev").number_format = "0.0%"; RC.cell(rr_, 10, "第四季實績占全年 30%：AI 需求逐季上升"); rr_ += 1
RC.cell(rr_, 1, "FY2027 營收年增（情境 A）"); RC.cell(rr_, 3, f"=PL!E{SUMR[('A','rev')]}/PL!D{SUMR[('A','rev')]}-1").number_format = "0.0%"; RC.cell(rr_, 10, "共識隱含 FY2027 年增見下一列"); rr_ += 1
RC.cell(rr_, 1, "共識隱含 FY2027 營收年增（對 FY2026 實績）"); RC.cell(rr_, 3, "=cons_rev27/an_rev-1").number_format = "0.0%"; rr_ += 1
RECON_LAST = rr_ - 1
RC.column_dimensions["A"].width = 64
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 34; RC.column_dimensions["J"].width = 80

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司新聞稿與 SEC 文件以網頁擷取工具讀取；10-Q 全文擷取在附註 5 前截斷，地區別與分部重編說明未能讀到）"; SO["A1"].font = BOLD
srcs = [("公司：Q3 FY2026 新聞稿（2026-08-13）", "https://ir.appliedmaterials.com/news-releases/news-release-details/applied-materials-announces-third-quarter-2026-results"),
 ("公司：Q2 FY2026 新聞稿（2026-05-14）", "https://ir.appliedmaterials.com/news-releases/news-release-details/applied-materials-announces-second-quarter-2026-results"),
 ("公司：Q1 FY2026 新聞稿（2026-02-12；BIS 和解金 US$253M、分部重編）", "https://ir.appliedmaterials.com/news-releases/news-release-details/applied-materials-announces-first-quarter-2026-results/"),
 ("公司：Q4 FY2025 新聞稿（SEC 8-K 附件，2025-11-13）", "https://www.sec.gov/Archives/edgar/data/6951/000162828025051998/exhibit991q42025earningsre.htm"),
 ("公司：8-K（2025-09-29；BIS 關係企業規則影響 FY2026 約 US$600M）", "https://www.sec.gov/Archives/edgar/data/6951/000162828025043753/amat-20250929.htm"),
 ("公司：10-Q Q3 FY2026（封面流通股 793,597,443）", "https://www.sec.gov/Archives/edgar/data/0000006951/000162828026058235/amat-20260726.htm"),
 ("公司：Q1 FY2026 10-Q 分部附註（XBRL R21）", "https://www.sec.gov/Archives/edgar/data/6951/000162828026009694/R21.htm"),
 ("公司：FY2023 Q4 新聞稿（FY2023、FY2022 EPS）", "https://www.sec.gov/Archives/edgar/data/6951/000000695123000035/exhibit991q42023earningsre.htm"),
 ("公司：FY2021 Q4 新聞稿（FY2021、FY2020 EPS）", "https://investor.appliedmaterials.com/news-releases/news-release-details/applied-materials-announces-fourth-quarter-and-fiscal-year-2021"),
 ("公司：FY2020 Q4 新聞稿（FY2020、FY2019 EPS）", "https://www.sec.gov/Archives/edgar/data/6951/000000695120000041/exhibit991q42020earnin.htm"),
 ("公司：FY2018 Q4 新聞稿（FY2018、FY2017 EPS）", "https://www.sec.gov/Archives/edgar/data/0000006951/000000695118000032/exhibit991q42018earningsre.htm"),
 ("公司：FY2016 Q4 新聞稿（FY2016 EPS）", "https://www.sec.gov/Archives/edgar/data/6951/000000695116000063/exhibit991earningsreleaseq.htm"),
 ("MarketBeat：Q3 FY26 法說重點（第四季分部指引、AGS、80% 說法）", "https://www.marketbeat.com/instant-alerts/applied-materials-q3-earnings-call-highlights-2026-08-13/"),
 ("Nasdaq：Q3 FY26 法說重點（可能與 MarketBeat 同源）", "https://www.nasdaq.com/articles/applied-materials-q3-earnings-call-highlights"),
 ("Skadden：BIS 暫停關係企業規則一年（2025-11-10～2026-11-09）", "https://www.skadden.com/insights/publications/2025/11/bis-suspends-affiliates-rule-for-one-year-as-part-of-the-us-china-trade-deal"),
 ("Reuters（Yahoo Finance 2025-11-14）：中國占比降至約 25%、暫停後約 US$600M 可恢復", "https://finance.yahoo.com/news/applied-materials-shares-drop-stringent-111350305.html"),
 ("stockanalysis：股價、市值、遠期 P/E（2026-10-23）", "https://stockanalysis.com/stocks/amat/"),
 ("stockanalysis：共識（2026-10-16；v0.4.9 起 FY2027 共識與共識目標價改用 2026-12-11 更新值）", "https://stockanalysis.com/stocks/amat/forecast/"),
 ("公司：Q4 FY2026 新聞稿（SEC 8-K 附件 99.1，2026-11-12；第四季實績、FY2027 Q1 指引）", "https://www.sec.gov/Archives/edgar/data/6951/000162828026073360/exhibit991q42026earningsre.htm"),
 ("公司：10-K FY2026（2026-12-11 申報；資產負債、債務本金、租賃、股數封面 787,127,571、RSU）", "https://www.sec.gov/Archives/edgar/data/6951/000162828026078645/amat-20261025.htm"),
 ("Q4 FY2026 法說逐字稿（stockanalysis；2027 WFE、Q1 分部指引、中國、AGS）", "https://stockanalysis.com/stocks/amat/transcripts/673413-q4-2026/"),
 ("Futurum：Q4 FY2026 摘要（第二來源：2027 WFE +30% 以上、Q1 分部指引）", "https://futurumgroup.com/insights/applied-materials-q4-fy-2026-ai-chip-demand-lifts-equipment-sales/"),
 ("Skadden：BIS 延長關係企業規則暫停至 2027-01-10（2026-11）", "https://www.skadden.com/insights/publications/2026/11/bis-extends-suspension-of-affiliates-rule"),
 ("stockanalysis：年度與季度財報（GAAP 對照）", "https://stockanalysis.com/stocks/amat/financials/?p=quarterly"),
 ("tickflow：共識（過時，未採）", "https://www.tickflow.io/stock/AMAT/forecast"),
 ("macrotrends：GAAP EPS 歷史（第二來源）", "https://www.macrotrends.net/stocks/charts/AMAT/applied-materials/eps-earnings-per-share-diluted"),
 ("digrin：年底收盤價（未調整與調整後）", "https://www.digrin.com/stocks/detail/AMAT/price"),
 ("statmuse：年底收盤價（股利調整後）", "https://www.statmuse.com/money/ask/applied-materials-closing-price-december-31-2019"),
 ("companiesmarketcap：年底 P/E（GAAP TTM）", "https://companiesmarketcap.com/applied-materials/pe-ratio/"),
 ("市場層：markets/equipment 成品（本 repo）；tools/cycle_position.py", ""),
 ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 70; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("Applied Materials（AMAT）收支與估值模型 v0.2（AI 半導體 Project 步驟 5：設備與材料）　2026-10-25", True),
 ("模型命題：AMAT 的營收約四分之三來自半導體系統，跟著晶圓廠設備支出走；成長集中在先進代工邏輯、DRAM／HBM 與先進封裝，中國約占三成。股價取決於 2028 年設備支出會不會見頂，以及出口管制會不會再收緊。", False), ("", False),
 ("會計年度：約 11 月到隔年 10 月底（52／53 週；FY2026＝2025-10-27～2026-10-25）。FY(t) 有 10/12 落在日曆年 t：日曆年轉會計年度用 FY(t)＝2/12×CY(t−1)＋10/12×CY(t)；循環位置把 FY(t) 直接對照日曆年 t。FY2026 已於 2026-11-12 公布，v0.4.9 起 FY2026＝四季實績（推導錨點）；FY2027 第一季指引見 Q 頁。金額為百萬美元；EPS 為 non-GAAP 稀釋（與指引、共識同口徑）。", False), ("", False),
 ("驅動因子 → 推導量", True),
 ("半導體系統＝FY2026 錨點 × Σ（FY2026 終端市場權重 × 各終端市場設備支出的會計年度指數）× 份額係數。設備支出讀 markets/equipment 的三情境（晶圓代工邏輯＝先進邏輯＋其他代工邏輯＋其他前段；DRAM 含 HBM；NAND）。", False),
 ("AGS 服務、其他（含顯示器）：前一年 × 成長率（A 取公司長期 mid-teens）。出口管制：情境 C 假設 BIS 關係企業規則在暫停期（至 2026-11-09）後恢復（現延到 2027-01-10），每年少 US$600M（公司 2025-09 估計）。", False),
 ("毛利率：營業成本＝固定＋變動 × 營收；營業費用＝固定＋變動 × 營收（兩者都用 FY2025 實績與 FY2026 錨點兩點推導）；淨利＝營業利益 × FY2025 的 non-GAAP 淨利 ÷ 營業利益。不寫死利益率。", False),
 ("Val：P/E 規則——10 年（2016–2025 年底）non-GAAP P/E 分位，見頂年 25 分位、中段中位數、谷底 75 分位；循環位置依設備股共用規則（各情境見頂年度讀設備市場模型：" + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + " → FY2027：" + CP.fy2027_text(PEAK) + "）。本版未做先驗，無 Andy 合理 P/E 對照。Recon：共識、第四季年化、SEMI、公司說法。Sens：份額、終端權重、會計年度權重、成本與費用的固定／變動拆分、AGS、出口管制、中國", False), ("", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。", False),
 ("已知限制：(1) 半導體系統只用終端市場設備指數 × 份額係數，份額變化（環繞式閘極、背面供電、先進封裝、中國國產替代）只在 Sens；(2) FY2025 Q4 重編分部 v0.4.9 起改用 Q4 FY2026 新聞稿比較數；(3) 毛利率與營業費用只有兩點；(4) FY2026 只有一年實績錨點，FY2027 第一季指引只作對帳；(5) 中國約三成營收，出口管制以單一金額（公司 2025-09 估計，情境 C）與中國下修比例（敏感度）建模；(6) 設備市場只用成長指數；(7) FY2027 有 53 週，模型未處理。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

CFG_V2 = dict(cols=FYC, scn={"A": "順利", "B": "平平", "C": "不如預期"}, peers=[('科林研發（Lam Research）', 'LRCX', 22.39, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('科磊（KLA）', 'KLAC', 26.65, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('ASML（美國 ADR）', 'ASML', 24.74, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('東京威力科創（Tokyo Electron）', '8035.T', 27.09, '2026-10-21', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）')], fwd={2028: "fw_28", 2029: "fw_29"}, fwd_note='="目標時點 "&YEAR(tgt_d)&" 年 "&tgt_m&" 月底之後 12 個月＝"&TEXT(fw_28*12,"0")&"／12 × FY2028（2027-11～2028-10）＋"&TEXT(fw_29*12,"0")&"／12 × FY2029；權重由股價日自動算（In 頁 fw_28、fw_29）"', a3='目標價（DCF 與 Comparable 加權）：見本頁第 {row} 列起「0. 目標價」（估值 v2 新增，放在既有內容之後以免位移既有列）；原「0. 目標價與上檔空間」改名為「舊法：規則值情境加權（參考）」',
    cur='US$',
    unit_rev='US$M',
    unit_ni='US$M',
    fmt='0.00',
    fmt_rev='#,##0',
    band_fmt='0.00',
    roe=('FY2023–FY2025', [0.4804, 0.4061, 0.3551], 'stockanalysis 比率頁（2026-10-25 讀取）：FY2023 48.04%、FY2024 40.61%、FY2025 35.51%', '單一來源；近 12 月 41.07%（同站）'),
    nim=('FY2016–FY2025，換成 non-GAAP', [(10.82, 1.72), (14.7, 3.52), (16.7, 3.04), (14.61, 2.71), (17.2, 3.62), (23.06, 5.89), (25.79, 6.53), (26.52, 6.86), (27.18, 7.18), (28.37, 7.0)], 'vcpscanner.com 年度損益（US$B）', '第二來源：stockanalysis 財報頁 FY2021–25 營收與淨利相同；v0.5 起各年 GAAP 淨利率 × non-GAAP EPS ÷ GAAP EPS（Val 頁第 1 節），與模型淨利同為 non-GAAP；以前直接用 GAAP，偏低'),
    cons_tp=(555.57, 'stockanalysis：40 位分析師平均 US$555.57（中位數 560；區間 370–900），資料更新 2026-12-11（Q4 FY2026 財報後；v0.4.8 以前 627.83，2026-10-16）', '第二來源：未找到'),
    cons_feps=(24.71, '共識 FY2028 non-GAAP EPS 24.71（Yahoo 2026-11-17；docs/workorders/20261117_新增五家_Yahoo基本面快照.md）；本模型前瞻 EPS 為 2028 日曆年，晚兩個月。v0.4.9 以前用 FY2027 共識 19.40，差一年', '第二來源：未找到'),
    peer_note='前段設備同業：科林研發、科磊、ASML、東京威力科創',
    dcf_note='；會計年度 11–10 月，FY2027 大致對齊 t＝1',
    pe10='E20:E29',
    pe10_note='現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（non-GAAP 自算）的分位；只作檢查，不進目標價',
    px_note='現價＝In 頁 px（2026-10-23 收盤）',
    method='DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（non-GAAP 營業利益，股權報酬視為費用），以 WACC 折現到 2026-12-31（期中慣例；FY2027 只計評價日後 10 個月），FY2027–32 明確期（FY2030 起收斂法），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金與投資 ÷ 稀釋股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）；β 為自算產業 β（美國半導體設備同業中位數，Blume 調整）重新加槓桿（股權成本與 WACC 見 0.1 節）。Comparable：科林研發、科磊、ASML、東京威力科創前瞻 P/E 中位數 × 目標時點未來 12 個月 EPS。偏誤：non-GAAP EPS 略高於 GAAP，偏高估。',
    readme=['v0.2（2026-10-25）估值 v2：Val 頁新增「0. 目標價」（放在既有內容之後，不位移既有列）＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，情境權重 A 0.3／B 0.5／C 0.2）＋0.5 × Comparable 目標價（同業前瞻 P/E 中位數 × 12 個月後前瞻 EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解、歷史分位檢查。原「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」，不再叫目標價。', '預估期間延伸到 FY2032：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（PL 頁底部延伸區塊，灰底）。情境對應：A＝順利、B＝平平、C＝不如預期（原為顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。'])

# ---------------- 估值 v2（2026-10-25，Andy 11:18／11:20／11:28／11:53）：PL 延伸到 FY2032（收斂法）＋ Val「0. 目標價」（DCF 與 Comparable 加權） ----------------
# 為不位移既有儲存格（FY2026–FY2029 既有 EPS 逐格不變），新內容放在各頁既有內容之後；HTML 估值章第一個區塊讀「0.3 結論」
def valuation_v2(CFG):
    cols = CFG["cols"]; MF = CFG["fmt"]; YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
    FADEFILL = PatternFill("solid", fgColor="E7E6E6")
    # --- In：目標價與收斂法參數（黃底；Assumed，Andy 可改） ---
    r = IN.max_row + 2
    IN.cell(r, 1, "J. 目標價（DCF 與 Comparable 加權）與 FY2030–32 收斂法參數（v2 新增；黃底＝Assumed，Andy 可改）").font = BOLD; r += 1
    def inrow(key, item, unit, base, tag, s1, s2, fmt=None, yellow=False):
        nonlocal r
        IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
        c = IN.cell(r, 5, base)
        if not (isinstance(base, str) and base.startswith("=")): c.font = BLUE
        if fmt: c.number_format = fmt
        if yellow: c.fill = KEY
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
        wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
        r += 1
    # v0.4：刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；DCF 折現率見 In 頁 M2 節（tools/fcff_dcf.py）
    inrow("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", 0.04, "Assumed", "Andy 可改（工作單預設 4%）", "情境 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt（PL 頁延伸區塊）", "0.0%", True)
    inrow("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", 0.5, "Assumed", "Andy 可改（2026-10-25 11:53：DCF／Comparable 各半）", "—", "0%", True)
    if CFG["nim"]:
        inrow("nim10", f"十年平均淨利率（{CFG['nim'][0]}，各年淨利 ÷ 營收的平均）", "%", "=AVERAGE(" + ",".join(f"{n}/{d}*Val!B{EP[y]}/Val!C{EP[y]}" for y, (d, n) in enumerate(CFG["nim"][1], 2016)) + ")", "Derived", CFG["nim"][2], CFG["nim"][3], "0.0%")
    else:
        IN.cell(r, 1, "nim10"); IN.cell(r, 2, "十年平均淨利率"); IN.cell(r, 3, "%"); IN.cell(r, 5, "未找到"); IN.cell(r, 7, "Assumed")
        IN.cell(r, 8, CFG["nim_missing"]); IN.cell(r, 9, "依工作單：找不到十年平均時用最後一年（FY2029）淨利率 × 0.8；PL 延伸區塊逐情境計算"); r += 1
    inrow("cons_tp", "市場共識目標價（賣方平均）", CFG["cur"], CFG["cons_tp"][0], "Interested-party", CFG["cons_tp"][1], CFG["cons_tp"][2], MF)
    inrow("cons_feps", "共識前瞻 EPS（差距拆解用）", CFG["cur"], CFG["cons_feps"][0], "Interested-party", CFG["cons_feps"][1], CFG["cons_feps"][2], MF)

    # --- PL：延伸到 FY2032（收斂法） ---
    p0 = PL.max_row + 3
    PL.cell(p0, 1, "延伸到 FY2032（v2 新增）：FY2025–FY2029 引用本頁頂端摘要；灰底 FY2030–FY2032 為收斂法，非驅動因子推導").font = BOLD
    PL.cell(p0 + 1, 1, "收斂法：營收年增由 FY2029 年增線性收斂到 FY2032 的長期成長（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt）；淨利率由 FY2029 線性收斂（A＝FY2029、B＝FY2029 與十年平均的中點、C＝十年平均" + ("" if CFG["nim"] else "；十年平均未找到，以 FY2029 × 0.8 代替（Assumed）") + "）；股數維持 FY2029（EPS 與淨利同比例）")
    ext_cols = {y: chr(ord("C") + y - 2025) for y in range(2025, 2033)}
    hdr(PL, p0 + 2, ["情境（延伸）", "單位"] + [str(PL[f"{cols[y]}3"].value) for y in range(2025, 2030)] + ["FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
    EXT = {}; pr = p0 + 3
    gadd = {"A": "+0.02", "B": "", "C": "-0.02"}
    for s in SC:
        PL.cell(pr, 1, f"情境 {s}（{CFG['scn'][s]}）").font = BOLD; pr += 1
        R = {k: pr + i for i, k in enumerate(("rev", "g", "nim", "ni", "eps"))}
        for k, lab in (("rev", "營收"), ("g", "  營收年增"), ("nim", "  淨利率（淨利 ÷ 營收）"), ("ni", "淨利（收斂法延伸）"), ("eps", "EPS（延伸）")):
            PL.cell(R[k], 1, lab); PL.cell(R[k], 2, {"rev": CFG["unit_rev"], "ni": CFG["unit_ni"], "eps": CFG["cur"]}.get(k, "%"))
        for y in range(2025, 2033):
            c = ext_cols[y]; pc = ext_cols.get(y - 1)
            if y <= 2029:
                PL[f"{c}{R['rev']}"] = f"={cols[y]}{SUMR[(s, 'rev')]}"
                PL[f"{c}{R['ni']}"] = f"={cols[y]}{SUMR[(s, 'ni')]}"
                PL[f"{c}{R['eps']}"] = f"={cols[y]}{SUMR[(s, 'eps')]}"
                PL[f"{c}{R['nim']}"] = f"={c}{R['ni']}/{c}{R['rev']}"
                if y > 2025: PL[f"{c}{R['g']}"] = f"={c}{R['rev']}/{pc}{R['rev']}-1"
            else:
                k = y - 2029
                mT = {"A": f"$G{R['nim']}", "B": f"($G{R['nim']}+{'nim10' if CFG['nim'] else '0.8*$G' + str(R['nim'])})/2", "C": "nim10" if CFG["nim"] else f"0.8*$G{R['nim']}"}[s]
                PL[f"{c}{R['g']}"] = f"=$G{R['g']}+((tp_g{gadd[s]})-$G{R['g']})*{k}/3"
                PL[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
                PL[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({mT}-$G{R['nim']})*{k}/3"
                PL[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
                PL[f"{c}{R['eps']}"] = f"=$G{R['eps']}*{c}{R['ni']}/$G{R['ni']}"
                for kk in R: PL[f"{c}{R[kk]}"].fill = FADEFILL
            for kk, fm in (("rev", CFG["fmt_rev"]), ("g", "0.0%"), ("nim", "0.0%"), ("ni", CFG["fmt_rev"]), ("eps", MF)):
                if PL[f"{c}{R[kk]}"].value is not None: PL[f"{c}{R[kk]}"].number_format = fm
        PL.cell(R["rev"], 11, "FY2030 起為收斂法，非驅動因子推導")
        EXT[s] = R; pr += 6
    for c in "IJ": PL.column_dimensions[c].width = 14
    PL.column_dimensions["K"].width = 40

    # --- Val：舊法改名（不再叫目標價） ---
    REN = (("0. 目標價與上檔空間", "舊法：規則值情境加權（參考）"), ("目標價（12 個月，情境加權）", "規則值情境加權價（12 個月；參考）"),
           ("上檔空間（目標價 ÷ 現價 − 1）", "相對現價（規則值情境加權價 ÷ 現價 − 1）"), ("目標價方法", "規則值方法"))
    for row in V.iter_rows(min_col=1, max_col=1):
        v = row[0].value
        if isinstance(v, str):
            for a, b in REN:
                if v.startswith(a): row[0].value = b + v[len(a):]; break
    # --- Val：0. 目標價（列標籤依工作單逐字；B／C／D＝A 順利／B 平平／C 不如預期） ---
    t0 = V.max_row + 3
    T = {}
    def tset(rr, key, label, fs, fmt, note=""):
        V.cell(rr, 1, label); T[key] = rr
        for c, f in zip("BCD", fs):
            if f is None: continue
            V[f"{c}{rr}"] = f; V[f"{c}{rr}"].number_format = fmt
        if note: V[f"E{rr}"] = note
    V.cell(t0, 1, "0. 目標價").font = BOLD; T["top"] = t0
    V.cell(t0 + 1, 1, "0.1 DCF（股東權益現金流，FY2027–FY2032 明確期＋FY2032 後永續）").font = BOLD; T["h01"] = t0 + 1
    hdr(V, t0 + 2, ["項目", f"A（{CFG['scn']['A']}）", f"B（{CFG['scn']['B']}）", f"C（{CFG['scn']['C']}）", "說明"]); T["hd1"] = t0 + 2
    V.cell(t0 + 3, 1, "情境 EPS（FY2027–FY2032）"); V[f"E{t0 + 3}"] = "PL 頁延伸區塊；FY2030 起為收斂法"; T["eps_h"] = t0 + 3
    EPSR = {}
    for i, y in enumerate(YRS6):
        tset(t0 + 4 + i, f"eps{y}", f"  FY{y}", [f"=PL!{ext_cols[y]}{EXT[s]['eps']}" for s in SC], MF); EPSR[y] = t0 + 4 + i
    rr = t0 + 10
    V.cell(rr, 1, "股東現金流＝EPS ×（1 − tp_g ÷ tp_roe）"); V[f"E{rr}"] = "模型無折舊與資本支出項目，故不用（淨利＋折舊－資本支出）；設備股資本支出低（輕資產），此式偏誤小"; T["cf_h"] = rr
    tset(rr + 1, "reinv", "  再投資率（tp_g ÷ tp_roe，上限 0.8）", ["=MIN(tp_g/tp_roe,0.8)", None, None], "0.0%", "ROE 為近三年平均（In 頁 tp_roe）")
    RV = rr + 1; CFR = {}
    for i, y in enumerate(YRS6):
        tset(rr + 2 + i, f"cf{y}", f"  FY{y}", [f"={c}{EPSR[y]}*(1-$B${RV})" for c in "BCD"], MF); CFR[y] = rr + 2 + i
    c1, c6 = CFR[2027], CFR[2032]
    tset(rr + 8, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=SUMPRODUCT({c}{c1}:{c}{c6},1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}{c6}*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6" for c in "BCD"], MF,
         "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底，t＝1 對 FY2027" + CFG["dcf_note"])
    tset(rr + 9, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}{rr + 8}*(1+tp_r)" for c in "BCD"], MF)
    tset(rr + 10, "dcftp", "DCF 目標價（情境加權）", [f"=tp_wA*B{rr + 9}+tp_wB*C{rr + 9}+tp_wC*D{rr + 9}", None, None], MF, "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁 tp_wA／tp_wB／tp_wC")
    q = rr + 12
    V.cell(q, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD; T["h02"] = q
    hdr(V, q + 1, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"]); T["phd"] = q + 1
    for i, (nm, tk, pe, dt, src) in enumerate(CFG["peers"], q + 2):
        V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
        V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
    pl_ = q + 1 + len(CFG["peers"]); T["p1"] = q + 2; T["pl"] = pl_
    q = pl_ + 1
    tset(q, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{T['p1']}:C{pl_})", None, None], "0.0", CFG["peer_note"])
    fw = CFG["fwd"]
    def feps(c): return "(" + "+".join(f"{w}*{c}{EPSR[y]}" for y, w in fw.items()) + ")"
    tset(q + 1, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=tp_wA*" + feps("B") + "+tp_wB*" + feps("C") + "+tp_wC*" + feps("D"), None, None], MF, CFG["fwd_note"])
    tset(q + 2, "comptp", "Comparable 目標價", [f"=B{q}*B{q + 1}", None, None], MF, "同業中位數 × 上列 EPS")
    q += 4
    V.cell(q, 1, "0.3 結論").font = BOLD; T["h03"] = q
    hdr(V, q + 1, ["項目", "數值", "", "", "說明"]); T["hd3"] = q + 1
    q += 2
    tset(q, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B{T['comptp']}", None, None], MF, "tp_w_dcf × DCF 目標價＋（1 − tp_w_dcf）× Comparable 目標價；tp_w_dcf 見 In 頁")
    tset(q + 1, "comp2", "Comparable 目標價（市場主流同業法）", [f"=B{T['comptp']}", None, None], MF, "引用 0.2")
    tset(q + 2, "cons", "市場共識目標價", ["=cons_tp", None, None], MF, CFG["cons_tp"][1])
    tset(q + 3, "upw", "上檔空間：加權目標價", [f"=B{q}/px-1", None, None], "0.0%", CFG["px_note"])
    tset(q + 4, "upc", "上檔空間：Comparable 目標價", [f"=B{q + 1}/px-1", None, None], "0.0%")
    tset(q + 5, "geps", "與市場共識目標價的差距：EPS 因素", [f"=B{T['feps']}/cons_feps-1", None, None], "0.0%", "本模型 12 個月後前瞻 EPS ÷ 共識前瞻 EPS − 1；" + CFG["cons_feps"][1])
    tset(q + 6, "gmul", "與市場共識目標價的差距：倍數因素", [f"=(cons_tp/cons_feps)/B{T['pmed']}-1", None, None], "0.0%")
    V[f"E{q + 6}"] = f'="共識目標價 ÷ 共識前瞻 EPS 隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B{T["pmed"]},"0.0")&"x"'
    tset(q + 7, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{T["dcf12"]},"{CFG["band_fmt"]}")&"～"&TEXT(B{T["dcf12"]},"{CFG["band_fmt"]}")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
    PE = CFG["pe10"]
    tset(q + 8, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）",
         [f"=IF(px/{c}{EPSR[2028]}<MIN({PE}),0,IF(px/{c}{EPSR[2028]}>MAX({PE}),1,PERCENTRANK({PE},px/{c}{EPSR[2028]})))" for c in "BCD"], "0%", CFG["pe10_note"])
    V.cell(q + 9, 1, "目標價方法"); V[f"B{q + 9}"] = CFG["method"]; T["meth"] = q + 9
    for k in ("dcftp", "comptp", "tpw"): V[f"B{T[k]}"].fill = KEY
    if CFG.get("a3"): V["A3"] = CFG["a3"].format(row=t0)

    # --- Sens：目標價參數 ---
    s0 = SE.max_row + 3
    SE.cell(s0, 1, "目標價參數（v2 新增；只改 DCF 參數與權重，PL 收斂法的長期成長不隨 tp_g 變動）").font = BOLD
    hdr(SE, s0 + 1, ["案例", "設定", "DCF 目標價", "Comparable 目標價", "加權目標價", "相對基準"])
    def dcf_formula(c, r_="tp_r", g="tp_g"):
        cf = lambda y: f"Val!{c}{EPSR[y]}*(1-MIN({g}/tp_roe,0.8))"
        pv = "+".join(f"{cf(y)}/(1+{r_})^{t}" for t, y in enumerate(YRS6, 1))
        return f"({pv}+{cf(2032)}*(1+{g})/({r_}-{g})/(1+{r_})^6)"
    cases = [("基準", "r 10%、g 4%、DCF 權重 0.5", {}), ("折現率 +1pt", "r 11%", dict(r_="(tp_r+0.01)")), ("折現率 −1pt", "r 9%", dict(r_="(tp_r-0.01)")),
             ("長期成長 +1pt", "g 5%（永續與再投資率）", dict(g="(tp_g+0.01)")), ("長期成長 −1pt", "g 3%", dict(g="(tp_g-0.01)")),
             ("DCF 權重 0.4", "Comparable 0.6", dict(w="0.4")), ("DCF 權重 0.8", "Comparable 0.2", dict(w="0.8"))]
    for k, (nm, st, kw) in enumerate(cases):
        i = s0 + 2 + k; w = kw.pop("w", "tp_w_dcf")
        SE.cell(i, 1, nm); SE.cell(i, 2, st)
        rr_ = kw.get("r_", "tp_r")
        SE[f"C{i}"] = "=(" + "+".join(f"tp_w{s}*{dcf_formula(c, **kw)}" for s, c in zip(SC, "BCD")) + f")*(1+{rr_})"
        SE[f"D{i}"] = f"=Val!B{T['comptp']}"
        SE[f"E{i}"] = f"={w}*C{i}+(1-{w})*D{i}"
        SE[f"F{i}"] = f"=E{i}/E${s0 + 2}-1"
        for c in "CDE": SE[f"{c}{i}"].number_format = MF
        SE[f"F{i}"].number_format = "0.0%"
    T["sens0"] = s0; T["sens_last"] = s0 + 1 + len(cases)

    # --- README 頁 ---
    rr = RD.max_row + 1
    for t in CFG["readme"]:
        RD.cell(rr, 1, t); rr += 1
    return T, EXT

V2T, V2EXT = valuation_v2(CFG_V2)

# ---------------- v0.4（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py）取代股東現金流法 ----------------
# 依據：docs/plan/個股DCF標準規格.md v1.0、工作單「AI半導體 個股 DCF 改為標準版」（Andy 2026-11-05 20:42、20:45、21:21）。
# 做法：Val 0.1 節（原股東現金流）整段改寫為 FD 摘要（列數不變，0.2、0.3 節位置不動）；原 0.1 節的情境 EPS 表移到新 DCF 頁，
#   Comparable 的 12 個月後前瞻 EPS 與歷史倍數檢查改讀 DCF 頁（數值不變）；Sens 頁目標價參數段改為 FD 標準案例。
import re as _re3
def dcf_v03(T, paths, years, frac0, ver, a1, a2, MF, band_fmt, conv_from=None, nc_bs=None, nc_note="", detail_title=None, usd=False):
    DW = wb.create_sheet("DCF")
    DW["A1"] = a1; DW["A2"] = a2
    DW.cell(4, 1, "情境 EPS（FY2027–FY2032；v0.2 起在 Val 0.1 節，" + ver + " 移到本頁；Val 的 12 個月後前瞻 EPS 與歷史倍數檢查讀本表，數值不變）").font = BOLD
    hdr(DW, 5, ["項目", "A", "B", "C", "說明"])
    emap = {}
    for i, y in enumerate((2027, 2028, 2029, 2030, 2031, 2032)):
        rv = T[f"eps{y}"]; r = 6 + i; emap[rv] = r
        DW.cell(r, 1, f"  FY{y}")
        for c in "BCD":
            DW[f"{c}{r}"] = V[f"{c}{rv}"].value; DW[f"{c}{r}"].number_format = MF
    DW.cell(6, 5, "PL 頁延伸區塊；FY2030 起為收斂法")
    rx = _re3.compile(r"(?<![A-Za-z_!$\d])\$?([BCD])\$?(\d+)(?![\d(])")
    for k in ("feps", "pr"):
        for c in "BCD":
            v = V[f"{c}{T[k]}"].value
            if isinstance(v, str):
                V[f"{c}{T[k]}"].value = rx.sub(lambda m: f"DCF!${m.group(1)}${emap[int(m.group(2))]}" if int(m.group(2)) in emap else m.group(0), v)
    R = FD.write_detail(DW, 14, paths, years, frac0, conv_from=conv_from, fmt=MF, stub=True,
                        title=detail_title or "三情境 FCFF 明細（金額單位同 PL 頁；年度一欄；期中慣例）")
    R["end"] = FD.write_checks(DW, R["end"], nc_bs=nc_bs, nc_note=nc_note) + 1
    DW.column_dimensions["A"].width = 60; DW.column_dimensions["B"].width = 40
    for c in "CDEFGH": DW.column_dimensions[c].width = 13
    r1, r2 = T["h01"], T["dcftp"]
    assert str(V.cell(r1, 1).value).startswith("0.1 DCF"), V.cell(r1, 1).value
    _ns = FD.summary_rows(stub=True)   # 第二輪修正：模組 v2 stub 期在「＋淨現金與投資」後多兩列，用原 0.1 節之後的空白列
    for rr in range(r2 + 1, r1 + _ns):
        assert all(V.cell(rr, cc).value is None for cc in range(1, 8)), (rr, V.cell(rr, 1).value)
    assert V.cell(r1 + _ns, 1).value is None, V.cell(r1 + _ns, 1).value
    r2 = max(r2, r1 + _ns - 1)
    for rr in range(r1, r2 + 1):
        for cc in range(1, 8):
            V.cell(rr, cc).value = None; V.cell(rr, cc).fill = PatternFill(); V.cell(rr, cc).font = Font()
    S = FD.write_summary(wb, V, r1, R, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt=MF,
                         title=f"0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；{ver}；明細見 DCF 頁）", beta_note="自算產業 β 重新加槓桿")
    V[f"B{T['tpw']}"] = f"=tp_w_dcf*B{S['dcf']}+(1-tp_w_dcf)*B{T['comptp']}"
    V[f"B{T['band']}"] = f'=TEXT(D{S["v12"]},"{band_fmt}")&"～"&TEXT(B{S["v12"]},"{band_fmt}")'
    s0, s1 = T["sens0"], T["sens_last"]
    for rr in range(s0, s0 + 16):
        for cc in range(1, 10):
            if rr > s1: assert SE.cell(rr, cc).value is None, (rr, cc, SE.cell(rr, cc).value)
            SE.cell(rr, cc).value = None; SE.cell(rr, cc).fill = PatternFill(); SE.cell(rr, cc).font = Font()
    ts = FD.write_sens(SE, s0, R, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt=MF,
                       title=f"目標價參數敏感度（{ver} 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=usd)
    SE.column_dimensions["G"].width = 14
    T.update(dcf=S["dcf"], v12=S["v12"], S=S, R=R, ts=ts)
    for k in ("eps_h", "cf_h", "reinv", "dcfv", "dcf12", "dcftp") + tuple(f"eps{y}" for y in range(2027, 2033)) + tuple(f"cf{y}" for y in range(2027, 2033)):
        T.pop(k, None)
    T["dcftp"] = S["dcf"]; T["sens_last"] = ts[1]
    # 第二輪修正：模組 v2 的 In 頁 M2 標題不寫版號（原本此處改寫版號的段落刪除）
    return T
_EXTC = {y: chr(ord("C") + y - 2025) for y in range(2025, 2033)}   # PL 延伸區塊欄（valuation_v2 同式）
FY_X = list(range(2027, 2033))
def _ebit(s_, y):
    return f"PL!{FYC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{_EXTC[y]}{V2EXT[s_]['ni']}/nioi"
# 第三輪修正（2026-11-06）：stub 期 2026-07-26 → 12-31 跨兩個會計年度——FY2026 第四季（3 個月，公司指引：營收 10,250、non-GAAP 毛利率 50.4%、營業費用 1,580）
#   ＋ FY2027 前 2 個月（2026-10-26～12-31；與 DCF 第一年只計 10/12 互補）。原本用 FY2027 全年 FCFF × stub_frac（0.433 年）。
#   第四季 FCFF＝營業利益 ×（1 − tax_w）＋營收 ×（fc_da − fc_cx）− fc_wc ×（FY2026 錨點營收 − FY2025 營收）÷ 4；FY2027 兩個月＝各情境 FY2027 FCFF × 2/12
# v0.4.9（2026-12-19）：資產負債表日改為 FY2026 年底 2026-10-25，stub 期只剩 FY2027 前 2 個月（2026-10-26～12-31）；FY2026 第四季已在資產負債表內，不再另加
R3_FCFF0 = 31   # DCF 頁第一條路徑的 FCFF 列（write_detail r0＝14；每路徑 28 列；建好後 assert）
DPATHS = [dict(name=s_, label=f"情境 {s_}（{CFG_V2['scn'][s_]}）", rev={y: f"PL!{_EXTC[y]}{V2EXT[s_]['rev']}" for y in FY_X}, rev0=f"PL!{_EXTC[2026]}{V2EXT[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="non-GAAP 營業利益；FY2030 起＝淨利 ÷ nioi（PL 延伸區塊只有淨利）",
              stub_fcff=f"DCF!$C${R3_FCFF0 + 28 * _k}*2/12") for _k, s_ in enumerate(SC)]
V2T = dcf_v03(V2T, DPATHS, FY_X, 10 / 12, "v0.4",
              "DCF — 標準版（v0.4）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（v0.4.1 起；原 FY2026 年底 2026-10-25；期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py",
              "EBIT：FY2027–FY2029 取 PL 推導區塊「non-GAAP 營業利益」（公司 non-GAAP 不排除股票薪酬）；FY2030–FY2032（PL 延伸區塊只有淨利）由淨利還原：EBIT＝淨利 ÷ nioi（與 FY2027–29 同一比例）。稅率：近三年 GAAP 有效稅率平均 tax_w。"
              "利息收益不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出：近三年占營收比例（In 頁 fc_da、fc_cx），FY2028 起資本支出線性收斂到長期穩態 fc_cx_ss；營運資金：近三年平均占營收 × 營收增量。",
              CFG_V2["fmt"], CFG_V2["band_fmt"], nc_bs="7239+2100+4756-(100+1200+5300)-(126+649)",
              nc_note="FY2026 年底資產負債表（2026-10-25，10-K；US$M）：現金 7,239＋短期投資 2,100＋長期投資 4,756 − 債務本金（商業本票 100＋票據 1,200＋5,300；10-K 附註 8）− 租賃（126＋649）",
              detail_title="三情境 FCFF 明細（US$M；FY2027＝2026-10～2027-10，評價日 2026-12-31 後只計 10 個月）")
for _k, s_ in enumerate(SC):   # 第三輪修正：stub_fcff 引用的 FCFF 列號核對
    assert V2T["R"]["paths"][s_]["fcff"] == R3_FCFF0 + 28 * _k, (s_, V2T["R"]["paths"][s_])
if os.environ.get("V2_ROWS"):
    print("V2", V2T, V2EXT)

# ---------------- v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00／14:17）----------------
# 新列一律放在 Val、README 工作表既有內容之後，不位移既有列；既有數值不變
VER_PREV, VER_NOW = 'v0.2', 'v0.2.1'
OBS = [
 "目標價 US$352（DCF 253、Comparable 451 各半），比現價 377.24（2026-10-23）低 6.7%，級距 0%～−25%；Comparable 單獨為 +19.6%。兩法差距大：DCF 比現價低 33.0%，因情境 B、C 的 EPS 在 FY2028 後依收斂法持平或下滑（B 的 FY2032 EPS 16.01 低於 FY2027 的 16.48），不是 ROE（近三年 41.4%）；本模型前瞻 EPS 17.55 比共識 FY2027 EPS 18.49 低 5.1%（期間晚一年）。",
 "中國是最敏感的單一輸入：中國營收 −20% 使 FY2028 EPS −6.9%、−40% 使 −13.7%；設備市場情境 C（2028 年 −20%）使 FY2028 EPS 由 19.85 降到 13.95（−29.7%），DCF 價格帶 US$161～355。",
 "下一個檢驗點是 FY2026 第四季財報（預定 2026-11-12）的 FY2027 第一季指引與中國占比；與共識目標價 627.83 的差距主要是倍數：共識隱含 34.0 倍，比同業前瞻 P/E 中位數 25.7 倍高 32.1%。"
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

# ---------------- Wattonomics 錨定（三層校準原則；Siliconomics v0.13，決策 S37）----------------
# In：三列 wta_27／28／29 接在模型輸入最後（apply_in_layout 的「情境驅動對照」展示節接在其後）；Sens：案例區塊放在既有內容最下方，摘要列接在案例清單之後
sys.path.insert(0, os.path.join(ROOT, "siliconomics")); import reader as SIL  # noqa: E402
from openpyxl.workbook.defined_name import DefinedName as _DN  # noqa: E402
from openpyxl.styles import Font as _F  # noqa: E402
def _wta_in(wb):
    ws = wb["In"]; r = ws.max_row + 1
    ws.cell(r, 1, f"Z. Wattonomics 錨定係數（敏感度用；Siliconomics {SIL.VERSION}）").font = _F(bold=True); r += 1
    rows_ = []; SIL.wta_rows(lambda *a: rows_.append(a))
    for a in rows_:
        for j, v in enumerate(a, 1):
            if v is not None: ws.cell(r, j, v)
        ws.cell(r, 5).font = _F(color="0000FF")
        wb.defined_names[a[0]] = _DN(a[0], attr_text=f"In!$E${r}")
        r += 1
_wta_in(wb)
WTA_READ = "讀法：Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"

def _wta_f(SE, w0, CM, desc):
    SE.cell(w0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    SE.cell(w0 + 1, 1, WTA_READ)
    SE.cell(w0 + 2, 1, desc)
    hdr(SE, w0 + 3, ["日曆年", "單位"] + [f"CY{y}" for y in range(2025, 2030)] + ["", "來源"])
    fr = w0 + 4
    SE.cell(fr, 1, "Wattonomics 錨定係數（In 頁 wta_27／28／29）"); SE.cell(fr, 2, "x")
    for y, f in zip(range(2025, 2030), (1, 1, "=wta_27", "=wta_28", "=wta_29")): SE[f"{CM[y]}{fr}"] = f; SE[f"{CM[y]}{fr}"].number_format = "0.000"
    return fr
WTA_AIWFE = "產業量＝設備市場模型（markets/equipment，情境 B）中標〔AI〕的分項：先進邏輯〔AI〕、DRAM（含 HBM）〔AI〕、先進封裝〔AI〕；CY2027 起 × wta，其他分項不變。注意：設備市場由公司資本支出推得，與部署 GW 只是間接連動（資本支出領先產能），此處依工作單以同年係數近似。"

fr = _wta_f(SE, SE.max_row + 3, col, WTA_AIWFE + " 本模型：先進邏輯〔AI〕與 DRAM（含 HBM）〔AI〕× wta；其他代工與邏輯、其他前段、NAND 不變（AMAT 未直接讀先進封裝分項）。AGS、其他、份額照情境 B。")
RW = engine(SE, fr + 3, "案例區塊：Wattonomics 錨定（情境 B 為底；設備市場 AI 分項 CY2027 起 × wta）", scn="B", wf={y: f"${col[y]}${fr}" for y in (2027, 2028, 2029)})
put_case(nn + 2, "Wattonomics 錨定（情境 B 為底）", "設備市場 AI 分項 CY2027 起 × wta；相對欄對情境 B 列", RW)
for a_, b_ in (("E", "D"), ("H", "G")): SE[f"{a_}{nn + 2}"] = f"={b_}{nn + 2}/{b_}{nn}-1"
RMX.apply(wb, "amat")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.3.1", "2026-10-31")  # v0.3.1：In 頁版面（個股模型原則第 8 節；數值不變）
# ---------------- v0.3.2（2026-11-05）：只改展示層——README 新增「展示層」「命題回覆」兩段（個股 HTML 版面規格 v1.0；公式帶數字）----------------
# 新列放在 README 既有內容之後，不位移既有列；README 以外的工作表不動
def _rw(ws, text, exact=False, col=1, start=1):
    for r_ in range(start, ws.max_row + 1):
        v_ = ws.cell(r_, col).value
        if isinstance(v_, str) and ((v_.strip() == text) if exact else v_.strip().startswith(text)):
            return r_
    raise KeyError((ws.title, text))
def _F(*parts):   # 文字公式：字串常數每段 ≤ 120 字（Excel 公式內字串常數上限 255 字元）；("=", 運算式) 為公式片段
    out = []
    for p_ in parts:
        if isinstance(p_, tuple):
            out.append(p_[1])
        else:
            s_ = str(p_)
            out += ['"' + s_[i_:i_ + 120].replace('"', '""') + '"' for i_ in range(0, len(s_), 120)]
    return "=" + "&".join(out)
_E = lambda e: ("=", e)
_TX = lambda c, f: _E(f'TEXT({c},"{f}")')
_SG = lambda c: _TX(c, "+0.0%;-0.0%")
_PC = lambda c: _TX(c, "0.0%")
_UP = lambda c: _E(f'IF({c}>=0,"高 ","低 ")&TEXT(ABS({c}),"0.0%")')
_ws_in = wb["In"]
_IN = {_ws_in.cell(r_, 1).value: r_ for r_ in range(4, _ws_in.max_row + 1) if _ws_in.cell(r_, 1).value}
I_ = lambda k: f"In!E{_IN[k]}"
I_lo = lambda k: f"In!D{_IN[k]}"
I_hi = lambda k: f"In!F{_IN[k]}"
_V, _RC, _SE, _RD = wb["Val"], wb["Recon"], wb["Sens"], wb["README"]
vw, vd, vc = _rw(_V, "目標價（DCF 與 Comparable 加權）", exact=True), _rw(_V, "DCF 目標價（情境加權）"), _rw(_V, "Comparable 目標價", exact=True)
vca, vk, vm = _rw(_V, "Comparable 目標價（相對倍數調整後）"), _rw(_V, "相對倍數調整係數"), _rw(_V, "同業前瞻 P/E 中位數")
vup, vuc, vcons, vrec = _rw(_V, "上檔空間：加權目標價"), _rw(_V, "上檔空間：Comparable"), _rw(_V, "市場共識目標價"), _rw(_V, "投資建議", exact=True)
vpx = _rw(_V, "現價（")
vfe = _rw(_V, "12 個月後的前瞻 EPS")
vd12 = _rw(_V, "DCF 情境價值推到 12 個月後")
e0 = _rw(wb["DCF"], "情境 EPS（FY2027") + 1   # v0.4：情境 EPS 表移到 DCF 頁
E27, E28, E29, E32 = e0 + 1, e0 + 2, e0 + 3, e0 + 6
W_ = I_("tp_w_dcf")
# 加權目標價相對現價的差距拆解（補充規則 B）：DCF 貢獻＝w ×（DCF − 現價），Comparable 貢獻＝(1 − w) ×（調整後 Comparable − 現價）
SH_DCF = f"{W_}*(Val!B{vd}-Val!B{vpx})/(Val!B{vw}-Val!B{vpx})"
def _block(lead, props, obs, answers):
    rr = _RD.max_row + 2
    _RD.cell(rr, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；" + VER_HTML + " 新增，上方各列保留）").font = Font(bold=True); rr += 1
    for t_ in [lead] + props + obs:
        _RD.cell(rr, 1, t_); rr += 1
    rr += 1
    _RD.cell(rr, 1, "命題回覆（HTML 用；依本模型計算回答開頭的命題）").font = Font(bold=True); rr += 1
    for t_ in answers:
        _RD.cell(rr, 1, t_); rr += 1
    rr += 1
    _RD.cell(rr, 1, "HTML 橫幅附註用：Comparable 目標價（相對倍數調整後）的上檔空間（＝Val 相對倍數調整後 Comparable 目標價 ÷ 現價 − 1；進加權目標價的是該值，橫幅中間格則放未調整的只看 Comparable 目標價）")
    _RD.cell(rr, 2, f"=Val!B{vca}/Val!B{vpx}-1").number_format = "0.0%"
    _RD["A1"] = str(_RD["A1"].value).replace("v0.2.1", "v0.4", 1) + "；" + VER_HTML + "（2026-11-05）只改展示層（README 展示層與命題回覆、HTML 新版面 v1.0），數值不變；v0.4（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
    return rr
README_HELPER_ROW = lambda: _rw(_RD, "HTML 橫幅附註用")
VER_HTML = "v0.3.2"
r_e27 = _rw(_RC, "FY2027 non-GAAP EPS"); r_cn = None
s_cn20, s_cn40, s_c, s_aff, s_b = _rw(_SE, "中國營收不折損"), _rw(_SE, "中國營收 −40%"), _rw(_SE, "設備市場情境 C"), _rw(_SE, "關係企業規則恢復（US$600M／年）"), _rw(_SE, "設備市場情境 B")
s_w8 = _rw(_SE, "DCF 權重 0.3／0.7")
T2 = lambda c: _TX(c, "0.00")
T0 = lambda c: _TX(c, "#,##0")
# v0.4：舊版（v0.3.2，股東現金流法 DCF）目標價對照列——常數取自 v0.3.2 重算後 xlsx（amat/dist/_待刪除/）Val 頁，只作對照、不進任何計算
_ro = _RD.max_row + 2
_RD.cell(_ro, 1, "v0.3.2 → v0.4 對照：舊法（股東現金流 DCF，折現率 10%）的目標價（常數，取自 v0.3.2 重算後 xlsx 的 Val 頁；只作對照）").font = Font(bold=True)
OLD = {}
for k_, (key_, lab_, v_, f_) in enumerate((("dcf", "v0.3.2 DCF 目標價（舊法：股東現金流）", 247.848391154966, "#,##0.00"),
                                          ("tp", "v0.3.2 目標價（DCF 與 Comparable 加權）", 307.901982299436, "#,##0.00"),
                                          ("up", "v0.3.2 上檔空間：加權目標價", -0.18380346119331, "0.0%"),
                                          ("rec", "v0.3.2 投資建議", "中立", "@")), 1):
    _RD.cell(_ro + k_, 1, lab_); _c = _RD.cell(_ro + k_, 2, v_); _c.font = BLUE; _c.number_format = f_; OLD[key_] = _ro + k_
lead = "命題：應用材料約四分之三營收來自半導體系統、跟著晶圓廠設備支出走，中國約占三成；問題是設備支出在 2028 年見頂、出口管制再收緊時，盈餘能否撐住現價。三個問題如下。"
props = [
    "命題 1：設備支出見頂時盈餘還會成長嗎——2028 年晶圓廠設備支出持平或下滑時，FY2028 每股盈餘是否仍高於 FY2027。",
    "命題 2：中國與出口管制會讓盈餘少多少——關係企業規則恢復或中國營收下修時，每股盈餘的影響有多大。",
    "命題 3：每股值多少——以 DCF 與同業倍數加權的目標價，相對現價的上檔空間是多少。",
]
obs = [
    _F("重點 1：加權目標價低於現價，投資建議", _E(f"Val!B{vrec}"), "：加權目標價約 ", T2(f"Val!B{vw}"), " 美元，比現價 ", T2(f"Val!B{vpx}"), " ", _UP(f"Val!B{vup}"),
       _E(f'IF(ABS(Val!B{vup})<=0.25,"（在正負 25% 之間為中立）",IF(Val!B{vup}<0,"（−25%～−50% 為放空）","（+25%～+50% 為買進）"))'), "。拆解：DCF（", T2(f"Val!B{vd}"), "，權重 ", _TX(W_, "0%"), "）", _E(f'IF(Val!B{vd}<Val!B{vpx},"拉低 ","拉高 ")&TEXT(ABS({W_}*(Val!B{vd}/Val!B{vpx}-1)),"0.0%")'), "，相對倍數調整後的 Comparable（", T2(f"Val!B{vca}"), "）", _E(f'IF(Val!B{vca}<Val!B{vpx},"拉低 ","拉高 ")&TEXT(ABS((1-{W_})*(Val!B{vca}/Val!B{vpx}-1)),"0.0%")'), "。"),
    _F("重點 2：模型盈餘三個情境都低於共識：FY2027 每股盈餘順利／平平／不如預期 ", T2(f"Recon!C{r_e27}"), "／", T2(f"Recon!E{r_e27}"), "／", T2(f"Recon!G{r_e27}"),
       " 美元，比共識 ", T2(f"Recon!B{r_e27}"), " 低 ", _PC(f"-Recon!D{r_e27}"), "／", _PC(f"-Recon!F{r_e27}"), "／", _PC(f"-Recon!H{r_e27}"),
       "（同一年度比較）。市場共識目標價 ", T2(f"Val!B{vcons}"), " 除以共識 FY2028 每股盈餘約 ", _TX(f"{I_('cons_tp')}/{I_('cons_feps')}", "0.0"),
       " 倍（Val 頁差距拆解的口徑；共識目標價是 12 個月後的價格，此倍數只作粗略對照），高於同業目前的前瞻本益比中位數 ", _TX(f"Val!B{vm}", "0.0"), " 倍。共識目標價較高，倍數與盈餘兩者都高於本模型。"),
    _F("重點 3：設備市場情境決定 FY2028：三情境 FY2028 每股盈餘 ", T2(f"DCF!B{E28}"), "／", T2(f"DCF!C{E28}"), "／", T2(f"DCF!D{E28}"),
       " 美元；不如預期情境（先進邏輯設備 2028 年 ", _SG(f"{I_('laC_28')}/{I_('laC_27')}-1"), "，並假設關係企業規則恢復）比順利情境低 ", _PC(f"-Sens!H{s_c}"),
       "。FY2027 三情境為 ", T2(f"DCF!B{E27}"), "～", T2(f"DCF!D{E27}"), "（設備市場三情境從 2027 年起不同）。"),
    _F("重點 4：DCF 改為標準版（無槓桿自由現金流折現），三個情境都低於現價：推到 12 個月後的 DCF 情境價值順利／平平／不如預期為 ", T2(f"Val!B{vd12}"), "／", T2(f"Val!C{vd12}"), "／", T2(f"Val!D{vd12}"),
       "，DCF 目標價 ", T2(f"Val!B{vd}"), "（舊法股東現金流 ", T2(f"README!B{OLD['dcf']}"), "）。WACC ", _TX("wacc", "0.0%"), "（股權成本 ", _TX("ke", "0.0%"), "＝rf ", _TX("rf", "0.00%"),
       " ＋ β ", _TX("beta", "0.00"), " × ERP ", _TX("erp", "0%"), "；β 為自算產業 β（美國半導體設備同業中位數，Blume 調整）重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），高於舊法的 10%；",
       "平平與不如預期情境的盈餘在 FY2029 後下滑（FY2032 每股盈餘 ", T2(f"DCF!C{E32}"), "、", T2(f"DCF!D{E32}"), "；FY2030 起為收斂法、非驅動因子推導，是假設）。終值現值占平平情境企業價值 ",
       _TX(f"Val!C{_rw(_V, '其中：終值現值占 EV')}", "0%"), "、隱含終值 EV／EBITDA ", _TX(f"Val!C{_rw(_V, '隱含終值 EV／EBITDA')}", "0.0"), " 倍。以情境加權目標價為基準，WACC −1pt／＋1pt 時加權目標價 ",
       _SG(f"Sens!D{_rw(_SE, 'WACC ±1pt')}"), "／", _SG(f"Sens!F{_rw(_SE, 'WACC ±1pt')}"), "；「", _E(f"Sens!A{s_w8}"), "」時 ", _SG(f"Sens!D{s_w8}"), "／", _SG(f"Sens!F{s_w8}"), "。"),
]
answers = [
    _F("設備支出見頂時盈餘還會成長嗎？答：要看見頂後支出掉多少。FY2027 三情境每股盈餘 ", T2(f"DCF!B{E27}"), "／", T2(f"DCF!C{E27}"), "／", T2(f"DCF!D{E27}"),
       " 美元（順利／平平／不如預期），都高於 FY2026 錨點 ", T2(f"Recon!C{_rw(_RC, 'FY2026 non-GAAP EPS')}"), "。設備支出 2028 年大致持平的平平情境，FY2028 為 ", T2(f"DCF!C{E28}"),
       "，仍比 FY2027 高 ", _PC(f"DCF!C{E28}/DCF!C{E27}-1"), "；先進邏輯設備 2028 年 ", _SG(f"{I_('laC_28')}/{I_('laC_27')}-1"), " 的不如預期情境降到 ", T2(f"DCF!D{E28}"), "，比 FY2027 低 ", _PC(f"1-DCF!D{E28}/DCF!D{E27}"),
       "；順利情境為 ", T2(f"DCF!B{E28}"), "。平平情境 FY2029 為 ", T2(f"DCF!C{E29}"), "，大致持平。"),
    _F("中國與出口管制會讓盈餘少多少？答：中國營收下修的影響大於關係企業規則。以順利情境為基準（Sens 頁），中國營收已因出口管制法案折損兩成；若完全不折損，FY2028 每股盈餘 ", _SG(f"Sens!H{s_cn20}"),
       "、折損四成則 ", _SG(f"Sens!H{s_cn40}"), "；關係企業規則恢復（每年少 ", T0(I_("aff_hit")), " 百萬美元，公司 2025-09 的估計）使 FY2027 每股盈餘 ", _SG(f"Sens!E{s_aff}"),
       "。出口管制法案三個情境都算入：樂觀與基準 −20%、保守 −40%（CY2027 起，都是假設），關係企業規則恢復的影響較小、包含在內。"),
    _F("每股值多少？答：加權目標價約 ", T2(f"Val!B{vw}"), " 美元，比現價 ", T2(f"Val!B{vpx}"), " ", _UP(f"Val!B{vup}"), "，投資建議", _E(f"Val!B{vrec}"),
       "。加權目標價＝DCF ", T2(f"Val!B{vd}"), " 與 Comparable 各占 ", _TX(W_, "0%"), "／", _TX(f"1-{W_}", "0%"), "；進加權的 Comparable 是相對倍數調整後的 ", T2(f"Val!B{vca}"),
       "（同業前瞻本益比中位數 ", _TX(f"Val!B{vm}", "0.0"), " 倍 × 相對倍數調整係數 ", T2(f"Val!B{vk}"), " × 12 個月後前瞻每股盈餘 ", T2(f"Val!B{vfe}"), "，上檔空間 ", _SG(f"Val!B{vca}/Val!B{vpx}-1"),
       "）。只看 Comparable 目標價（市場主流同業法，不做相對倍數調整）為 ", T2(f"Val!B{vc}"), "（上檔空間 ", _SG(f"Val!B{vuc}"), "），頁首橫幅中間格放這個值，用來對照市場主流的目標價。"),
]
# 第二輪修正（2026-11-05）：展示層重點——淨現金滾到評價日（stub）、美元口徑折現（非美國公司）、終值占比 > 80% 標示（公式判斷；Sens 以加權目標價為基準）
def _r2pt(n, usd, ccy_fmt="#,##0.00", amt_fmt="#,##0.0", unit=""):
    _Vw, _Sw = wb["Val"], wb["Sens"]
    def _f(ws, lab, start=1):
        return next(r for r in range(start, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip().startswith(lab))
    h = _f(_Vw, "0.1 DCF"); nc, st, ncr, tv = (_f(_Vw, l, h) for l in ("＋淨現金與投資", "＋Stub 期 FCFF", "淨現金滾到評價日", "其中：終值現值占 EV"))
    t = lambda c, f: f'TEXT({c},"{f}")'
    s = (f'="重點 {n}：淨現金由資產負債表日 "&bs_date&" 滾到評價日 2026-12-31：資產負債表淨現金與投資 "&{t(f"Val!C{nc}", amt_fmt)}&" ＋ stub 期 FCFF（情境 B 第一年 FCFF × "&TEXT(stub_frac,"0.000")&" 年）"&{t(f"Val!C{st}", amt_fmt)}'
         f'&" − 已宣告股利 "&{t("stub_div", amt_fmt)}&" ＝ "&{t(f"Val!C{ncr}", amt_fmt)}&"{unit}。"')
    if usd:
        u = _f(_Sw, "美元口徑折現")
        s += (f'&"美元口徑折現（Sens 案例：rf 改用美國 10 年期 "&TEXT(rf_us,"0.00%")&"、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.0%")&"，CRP、匯率與現金流不變）時，加權目標價 "'
              f'&{t(f"Sens!C{u}", ccy_fmt)}&"，相對基準加權目標價 "&TEXT(Sens!D{u},"+0.0%;-0.0%")&"；基準採當地 10 年期利率 "&TEXT(rf,"0.00%")&"＋固定匯率。"')
    s += (f'&IF(MAX(Val!B{tv}:D{tv})>0.8,"終值現值占 EV 超過 80% 的情境："&IF(Val!B{tv}>0.8,"A "&TEXT(Val!B{tv},"0%")&" ","")&IF(Val!C{tv}>0.8,"B "&TEXT(Val!C{tv},"0%")&" ","")&IF(Val!D{tv}>0.8,"C "&TEXT(Val!D{tv},"0%"),"")&"（DCF 價值大多來自終值，對 WACC 與 g 較敏感）。",'
          f'"三情境終值現值占 EV "&TEXT(Val!B{tv},"0%")&"／"&TEXT(Val!C{tv},"0%")&"／"&TEXT(Val!D{tv},"0%")&"（A／B／C），皆未超過 80%。")')
    return s
obs.append(_r2pt(len(obs) + 1, False, amt_fmt="#,##0", unit="（US$M）"))
_block(lead, props, obs, answers)
_RD.cell(_RD.max_row + 2, 1, "v0.4（2026-11-05）：DCF 改為標準版（docs/plan/個股DCF標準規格.md v1.0；tools/fcff_dcf.py）。(1) Val 0.1 節改為 FCFF＋WACC 摘要（折現率、明確期現值、終值現值、EV、淨現金、每股價值、終值占比、隱含終值倍數），列數不變；(2) 新增 DCF 頁：三情境 FCFF 明細與檢查列；原 Val 0.1 節的情境 EPS 表移到 DCF 頁（Comparable 讀此表，數值不變）；"
                "(3) In 頁新增 M2 節（rf 美國 10 年期公債、Damodaran 美國半導體設備產業 β 重新加槓桿（v0.4.1 起改自算產業 β）、ERP 5%、g＝MIN(3%, rf)、RONIC＝WACC、資本結構、折舊／資本支出／營運資金比例）；刪除 tp_r、tp_roe；(4) Sens 頁目標價參數段改為標準案例。新舊目標價對照見本頁「v0.3.2 → v0.4 對照」列。")
# v0.4.1（2026-11-05）：β 改自算產業 β（Andy 2026-11-05 22:55）、評價日統一為 2026-12-31；其他模型不變
_RD["A1"] = str(_RD["A1"].value) + "；v0.4.1（2026-11-05）β 改自算產業 β（US 半導體設備同業中位數、Blume 調整；Andy 2026-11-05 22:55）、評價日改為 2026-12-31，其他模型不變"
_RD.cell(_RD.max_row + 2, 1, "v0.4.1（2026-11-05）：(1) β 由 Damodaran 美國產業表改為自算產業 β——US 半導體設備同業 7 家（AMAT、LRCX、KLAC、TER、FORM、COHU、KLIC）Yahoo Finance 月報酬 2021-11～2026-10 對 ^GSPC 迴歸、Hamada 去槓桿、現金修正後的中位數，Blume 調整 0.67β＋0.33，再依本公司 D/E 與稅率重新加槓桿（In 頁 beta）；Sens β 低／高改為中位數 × 0.8 再 Blume／中位數未調整。(2) 評價日由 FY2026 年底（2026-10-25）改為 2026-12-31（全模型統一），FY2027 只計評價日後 10 個月，目標時點 2027-12-31；淨現金沿用 Q3 FY2026 資產負債表（2026-07-26）。其他模型不變")
# 第二輪修正（2026-11-05；工作單 2026-11-05 23:20，Andy 23:16 定案）：共用模組 tools/fcff_dcf.py v2
_RD["A1"] = str(_RD["A1"].value) + "；v0.4.2（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2——淨現金由 Q3 FY2026 資產負債表日 2026-07-26 滾到評價日 2026-12-31（stub 期 FCFF − 已宣告股利）、β 敏感度改 β_u ± 0.3 重新加槓桿"
_RD.cell(_RD.max_row + 2, 1, "v0.4.2（2026-11-05）：第二輪修正（工作單 2026-11-05 23:20；Andy 2026-11-05 23:16 定案），換用共用模組 tools/fcff_dcf.py v2。(1) Stub 期：資產負債表日 2026-07-26（Q3 FY2026 10-Q；Q4 FY2026 財報建置日尚未公布）≠ 評價日 2026-12-31，淨現金滾到評價日＝資產負債表淨現金與投資＋各情境 FY2027 FCFF × stub_frac − 已宣告股利（每股 0.53 美元兩次，2026-09-10、2026-12-10 發放；買回無已宣告金額，不扣）；In 頁新增 bs_date、stub_frac、stub_div，Val 0.1 節多「＋Stub 期 FCFF」「淨現金滾到評價日」兩列（0.2 節以後位置不動）。(2) β：In 頁新增 beta_u（1.503）、beta_de、beta_du（0.3），beta＝beta_u 重新加槓桿；Sens β 低／高改為 β_u ∓ 0.3 各自重新加槓桿。(3) ke 說明格由模組參數提供；In 頁 M2 標題不寫版號。美國公司不加「美元口徑折現」案例（＝基準）。資本支出、折舊：PL 沒有逐年列，維持占營收比例。展示層新增重點 5（stub 淨現金、終值占比是否超過 80%，公式帶數字）。PL、Comparable、情境權重不變。")

# ---------------- 第三輪修正（2026-11-06；合併前）：展示與說明字串（fixes_round3 第 14、16、22、23、24 項）＋各公司專屬修正 ----------------
# 只改說明字串、列名與 README 舊列；數值變動只來自各公司專屬修正（見呼叫處註解）。共用模組 tools/fcff_dcf.py v2 不改，說明字串在此覆寫。
def _r3_fix(wb, ver_new, a1_note, rd_note, stub_note=None, stub_frac_note=None, stub_pt=None, rd_clear=(), rd_set=None):
    RDw, INw, Vw, SEw = wb["README"], wb["In"], wb["Val"], wb["Sens"]
    # (22) README 舊「重點觀察」列（v0.3 前的過時數字）：清空內容（不刪列，其他公式引用 README 列號），首列留一句說明
    cl = [r for r in range(1, RDw.max_row + 1) if isinstance(RDw.cell(r, 1).value, str) and RDw.cell(r, 1).value.startswith(("重點觀察 ", '="重點觀察 '))]
    cl += [r for r in rd_clear if r not in cl]
    for r in sorted(cl):
        RDw.cell(r, 1).value = None
        for c in range(2, 6):
            RDw.cell(r, c).value = None
    if cl:
        RDw.cell(min(cl), 1, f"（{ver_new} 第三輪修正：本處原為 v0.2.1 起的「重點觀察」與相關舊說明，數字為 v0.3 標準版 DCF 之前的舊法、已過時，刪除；現行重點見本頁「展示層」重點各列，數字皆為公式）")
    for r, t in (rd_set or {}).items():
        RDw.cell(r, 1).value = t
    # (23) 情境名稱統一：情境 A（順利）／B（平平）／C（不如預期）（Andy 10-25 命名）；只改文字格，不改公式格
    MAP = (("情境 A（樂觀）", "情境 A（順利）"), ("情境 B（基準）", "情境 B（平平）"), ("情境 C（保守）", "情境 C（不如預期）"), ("情境 C（下檔）", "情境 C（不如預期）"),
           ("情境 A 隱含價（樂觀）", "情境 A 隱含價（順利）"), ("情境 B 隱含價（基準）", "情境 B 隱含價（平平）"), ("情境 C 隱含價（下檔）", "情境 C 隱含價（不如預期）"))
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and not v.startswith("="):
                    w = v
                    for a, b in MAP:
                        w = w.replace(a, b)
                    if w != v:
                        c.value = w
    # (24) 上檔空間級距列名：六級僅供分組，投資建議另依五級規則
    for r in range(1, Vw.max_row + 1):
        if Vw.cell(r, 1).value == "上檔空間級距":
            Vw.cell(r, 1).value = "上檔空間級距（六級，供分組）"
            e = str(Vw.cell(r, 5).value or "")
            Vw.cell(r, 5).value = (e + "；" if e else "") + "六級只供分組比較；投資建議依下一列的五級固定規則"
    # (16) Sens「g ±1pt」：g 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）
    for r in range(1, SEw.max_row + 1):
        if SEw.cell(r, 1).value == "永續成長率 g ±1pt":
            SEw.cell(r, 1).value = '=IF(g_tv_hi<g_tv+0.01-0.000001,"永續成長率 g −1pt／上限 rf","永續成長率 g ±1pt")'
    # (14) stub 說明字串依實際口徑（模組預設字樣為「第一年 FCFF × stub_frac」）
    if stub_note:
        h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.1 DCF"))
        r = next(r for r in range(h, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("＋Stub 期 FCFF"))
        Vw.cell(r, 5).value = '="資產負債表日 "&bs_date&"；stub_frac "&TEXT(stub_frac,"0.000")&" 年（' + stub_note + '）"'
    if stub_frac_note:
        r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "stub_frac")
        INw.cell(r, 9).value = stub_frac_note
    if stub_pt:
        old = '（情境 B 第一年 FCFF × "&TEXT(stub_frac,"0.000")&" 年）'
        hit = 0
        for r in range(1, RDw.max_row + 1):
            v = RDw.cell(r, 1).value
            if isinstance(v, str) and old in v:
                RDw.cell(r, 1).value = v.replace(old, stub_pt); hit += 1
        assert hit == 1, hit
    # 版本
    RDw["A1"] = RDw["A1"].value + "；" + a1_note
    RDw.cell(RDw.max_row + 2, 1, rd_note)# 第三輪修正（2026-11-06）：現價統一更新（fixes_round3 第 35 項；主控決定）——本公司現價與 Comparable 同業前瞻 P/E 一律用 2026-11-04 收盤（Yahoo Finance 日線收盤 2026-11-04）。
#   同業前瞻 P/E 換算到 2026-11-04：原 P/E × 11-04 收盤 ÷ 原報價日收盤（前瞻 EPS 共識視為不變；原報價日收盤取自 stockanalysis 歷史股價／statistics 頁）。
R3_PX_NEW = {"ASML.AS": 1337.6, "ASML": 1496.3, "AMAT": 369.4, "LRCX": 221.43, "KLAC": 149.79, "8035.T": 9663, "ASM.AS": 683.6, "6857.T": 34570, "TER": 250.99,
             "6146.T": 47370, "7729.T": 14920, "6920.T": 39130, "6525.T": 6400, "COHU": 43.98, "FORM": 85.24}
R3_PX_OLD = {   # 原報價日 → 收盤（同業 P/E 的價格日期）
    ("AMAT", "2026-10-23"): 377.24, ("LRCX", "2026-10-23"): 230.1, ("KLAC", "2026-10-23"): 145.61, ("ASML", "2026-10-23"): 1571.80,
    ("8035.T", "2026-10-21"): 10160, ("ASM.AS", "2026-10-23"): 699.80, ("6920.T", "2026-10-23"): 38040, ("TER", "2026-10-23"): 308.85,
    ("6857.T", "2026-10-21"): 34440, ("6146.T", "2026-10-23"): 49290, ("6525.T", "2026-10-02"): 10050, ("7729.T", "2026-09-29"): 18405,
    ("COHU", "2026-10-23"): 47.96, ("FORM", "2026-10-23"): 98.51}
def _r3_px(wb, tk, px_label, px_src):
    INw, Vw = wb["In"], wb["Val"]
    r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "px")
    old_px = INw.cell(r, 5).value
    INw.cell(r, 2).value = re.sub(r"\d{4}-\d{2}-\d{2} 收盤", "2026-11-04 收盤", str(INw.cell(r, 2).value)).replace("stockanalysis ", "")
    INw.cell(r, 5).value = R3_PX_NEW[tk]
    INw.cell(r, 8).value = f"Yahoo Finance 日線收盤 2026-11-04：{R3_PX_NEW[tk]:,}（{tk}）"
    INw.cell(r, 9).value = f"第三輪修正（2026-11-06）：現價統一為 2026-11-04 收盤（原 {old_px:,}，{px_src}）"
    for rr in range(1, Vw.max_row + 1):
        a = Vw.cell(rr, 1).value
        if isinstance(a, str) and a.startswith("現價（") and not str(Vw.cell(rr, 2).value or "").startswith("現價"):
            _old_lab = a
            Vw.cell(rr, 1).value = px_label
    for rr in range(1, Vw.max_row + 1):   # 其他說明格引用的現價列名
        for cc in range(2, 8):
            e = Vw.cell(rr, cc).value
            if isinstance(e, str) and not e.startswith("=") and _old_lab in e:
                Vw.cell(rr, cc).value = e.replace(_old_lab, px_label)
    for rr in range(1, Vw.max_row + 1):   # 說明欄的現價日期
        e = Vw.cell(rr, 5).value
        if isinstance(e, str) and not e.startswith("=") and "px" in e:
            Vw.cell(rr, 5).value = re.sub(r"\d{4}-\d{2}-\d{2} 收盤", "2026-11-04 收盤", e)
    h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.2 Comparable"))
    out = []
    for rr in range(h + 1, h + 15):
        t, pe, d = Vw.cell(rr, 2).value, Vw.cell(rr, 3).value, Vw.cell(rr, 4).value
        if isinstance(t, str) and isinstance(pe, (int, float)) and isinstance(d, str) and re.match(r"\d{4}-\d{2}-\d{2}$", d):
            p0 = R3_PX_OLD[(t, d)]; p1 = R3_PX_NEW[t]
            Vw.cell(rr, 3).value = round(pe * p1 / p0, 2)
            Vw.cell(rr, 4).value = "2026-11-04"
            Vw.cell(rr, 5).value = (str(Vw.cell(rr, 5).value or "") + f"；第三輪修正：換算到 2026-11-04＝原 {pe}（{d}）× 11-04 收盤 {p1:,} ÷ {d} 收盤 {p0:,}"
                                    f"（前瞻 EPS 視為不變；Yahoo Finance 日線收盤 2026-11-04；原日期收盤 stockanalysis）")
            out.append((t, pe, Vw.cell(rr, 3).value))
    assert out
    return out
import re
R3_PE = _r3_px(wb, "AMAT", "現價（2026-11-04 收盤）", "2026-10-23 收盤，stockanalysis")

_r3_fix(wb, "v0.4.3",
        "v0.4.3（2026-11-06）第三輪修正：stub 期 FCFF 改為 FY2026 第四季指引＋FY2027 前 2 個月（不再用 FY2027 全年 × stub_frac）、README 舊重點觀察列刪除、情境名稱統一、列名與 HTML 展示調整、現價統一為 2026-11-04 收盤",
        "v0.4.3（2026-11-06）：第三輪修正（合併前）。(1) Stub 期 FCFF：資產負債表日 2026-07-26 → 評價日 2026-12-31 跨兩個會計年度，原本用 FY2027 全年 FCFF × stub_frac（0.433 年），"
        "改為 FY2026 第四季（3 個月，公司指引：營收 10,250、non-GAAP 毛利率 50.4%、營業費用 1,580；FCFF＝營業利益 ×（1 − tax_w）＋營收 ×（fc_da − fc_cx）− fc_wc ×（FY2026 錨點營收 − FY2025 營收）÷ 4）"
        "＋ FY2027 前 2 個月（2026-10-26～12-31＝各情境 FY2027 FCFF × 2/12，與 DCF 第一年只計 10/12 互補）。DCF 頁路徑 stub_fcff；Sens 中視為常數。"
        "(2) README 舊「重點觀察」三列（v0.3 前舊法數字）刪除。(3) 情境名稱統一為 情境 A（順利）／B（平平）／C（不如預期）（In 情境權重與情境驅動對照表頭、Val 舊法隱含價列）。"
        "(4) Val「上檔空間級距」列名改「上檔空間級距（六級，供分組）」，註明投資建議依五級規則。(5) Sens「永續成長率 g ±1pt」在 g＋1pt 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）。"
        "(6) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤）。(7) HTML：DCF 彙總主表直接顯示「＋Stub 期 FCFF」「淨現金滾到評價日」；折現率主表直接顯示股權成本、稅後債務成本、WACC、永續成長率、RONIC，rf／β／ERP／CRP 與權益占資本摺疊；橫幅標示幣別（美元）。模組 tools/fcff_dcf.py v2 不變。",
        stub_note="各情境 FY2027 FCFF × 2/12（2026-10-26～12-31；v0.4.9 起資產負債表日 2026-10-25，FY2026 第四季已在資產負債表內）",
        stub_frac_note="v0.4.9 起：stub FCFF＝各情境 FY2027 FCFF × 2/12（2026-10-26～12-31，與 DCF 第一年只計 10/12 互補）；本值只作期間長度說明（v0.4.3～v0.4.8 另含 FY2026 第四季指引 FCFF）",
        stub_pt='（FY2027 前 2 個月；資產負債表日 2026-10-25）')
FD.yellow(IN)   # v0.4：M2 節判斷參數黃底
# ---------------- vv0.4.4（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守 ----------------
# 工作單 px1105（Andy 2026-11-06 07:28 價格、03:14 情境名稱）：只改報價與說明文字；rf、共識 EPS、預測用匯率、模型假設不改。
# 同業前瞻 P/E＝現行倍數 × 11-05 收盤 ÷ 現行報價日收盤（共識 EPS 不變）；來源 Yahoo Finance 日線收盤 2026-11-05（/home/claude/px/prices_20261105.json）。
def _px1105(wb, ver, tk, px5, px4, peer5, peer_old):
    import re as _re
    INw, Vw, RDw = wb["In"], wb["Val"], wb["README"]
    _hist = lambda v: isinstance(v, str) and (v.startswith("v0.") or v.startswith('="v0.'))
    # (1) 現價 px（bb_px 若有，公式連動 px）
    r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "px")
    old = INw.cell(r, 5).value
    assert abs(old - px4) < 1e-9, (old, px4)
    INw.cell(r, 5).value = px5
    INw.cell(r, 2).value = str(INw.cell(r, 2).value).replace("2026-11-04 收盤", "2026-11-05 收盤")
    INw.cell(r, 8).value = f"Yahoo Finance 日線收盤 2026-11-05：{px5:,}（{tk}）"
    INw.cell(r, 9).value = f"{ver}（2026-11-06）：現價改 2026-11-05 收盤（原 2026-11-04 收盤 {px4:,}）"
    skip = {(INw.title, r, 8), (INw.title, r, 9)}
    # (2) Comparable 同業前瞻 P/E
    h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.2 Comparable"))
    out = []
    for rr in range(h + 1, h + 16):
        t, pe, d = Vw.cell(rr, 2).value, Vw.cell(rr, 3).value, Vw.cell(rr, 4).value
        if not (isinstance(t, str) and isinstance(d, str) and _re.match(r"\d{4}-\d{2}-\d{2}$", d)):
            continue
        p5 = peer5[t]; e = str(Vw.cell(rr, 5).value or "")
        if isinstance(pe, (int, float)) and d == "2026-11-04":
            p0 = peer_old[(t, d)]
            Vw.cell(rr, 3).value = round(pe * p5 / p0, 2)
            Vw.cell(rr, 5).value = e + f"；{ver}：換算到 2026-11-05＝{pe}（2026-11-04）× 11-05 收盤 {p5:,} ÷ 11-04 收盤 {p0:,}（Yahoo Finance 日線收盤 2026-11-05；共識 EPS 不變）"
        elif isinstance(pe, (int, float)):   # 報價日早於 11-04：現行倍數 × 11-05 收盤 ÷ 原報價日收盤
            p0, p0src = peer_old[(t, d)]
            Vw.cell(rr, 3).value = f"={pe}*{p5}/{p0}"
            Vw.cell(rr, 5).value = (_re.sub(r"；\d{4}-\d{2}-\d{2} 收盤未取得.*$", "", e) + f"；{ver}：換算到 2026-11-05＝{pe}（{d}）× Yahoo Finance 日線收盤 2026-11-05 {p5:,} ÷ {d} 收盤 {p0:,}（{p0src}；共識 EPS 不變）")
        elif isinstance(pe, str) and _re.match(r"^=[\d.]+\*[\d.]+/[\d.]+$", pe) and d == "2026-11-04":   # =原倍數*11-04 收盤/原報價日收盤
            a, b, c = _re.match(r"^=([\d.]+)\*([\d.]+)/([\d.]+)$", pe).groups()
            assert abs(float(b) - peer_old[(t, d)]) < 1e-9, (t, b)
            Vw.cell(rr, 3).value = f"={a}*{p5}/{c}"
            Vw.cell(rr, 5).value = _re.sub(r"日線收盤 2026-11-04 [\d,.]+ ÷", f"日線收盤 2026-11-05 {p5:,} ÷", e)
            assert Vw.cell(rr, 5).value != e, e
        elif isinstance(pe, str) and _re.match(r"^=[\d.]+/\([\d.]+/[\d.]+\)$", pe) and d == "2026-11-04":   # =11-04 收盤/(取得日價格/Forward PE)
            b, c = _re.match(r"^=([\d.]+)/(\([\d.]+/[\d.]+\))$", pe).groups()
            assert abs(float(b) - peer_old[(t, d)]) < 1e-9, (t, b)
            Vw.cell(rr, 3).value = f"={p5}/{c}"
            Vw.cell(rr, 5).value = e.replace("2026-11-04 收盤（Yahoo Finance 日線收盤）", "2026-11-05 收盤（Yahoo Finance 日線收盤）", 1) + f"；{ver}：分子改 2026-11-05 收盤 {p5:,}"
        else:
            raise ValueError((t, pe, d))
        Vw.cell(rr, 4).value = "2026-11-05"
        for cc in (3, 4, 5): skip.add((Vw.title, rr, cc))
        out.append(t)
    assert out
    # (3) 其他說明文字的現價日期（版本沿革列與 README A1 不改）
    PX_RE = [("2026-11-04 收盤", "2026-11-05 收盤"), ("日線收盤 2026-11-04", "日線收盤 2026-11-05"), ("股價日 2026-11-04", "股價日 2026-11-05")]
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or (ws.title, c.row, c.column) in skip or _hist(v) or (ws.title == "README" and c.coordinate == "A1"):
                    continue
                w = v
                for a, b in PX_RE: w = w.replace(a, b)
                if "現價" in w and "px" in w: w = w.replace("（2026-11-04）", "（2026-11-05）")
                # (4) 情境名稱改回 情境 A（樂觀）／B（基準）／C（保守）（Andy 2026-11-06 03:14，取代第 23 點）；本模型「順利／平平／不如預期」皆為情境名稱
                w = w.replace("隱含價（下檔）", "隱含價（保守）").replace("順利", "樂觀").replace("平平", "基準").replace("不如預期", "保守")
                if w != v: c.value = w
    # (5) 版本
    RDw["A1"] = RDw["A1"].value + f"；{ver}（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"
    RDw.cell(RDw.max_row + 2, 1, f"{ver}：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守")
    return out

_PX1105 = _px1105(wb, 'v0.4.4', 'AMAT', 319.25, 369.4,
    {'LRCX': 185.2, 'KLAC': 129.8, 'ASML': 1356.65, '8035.T': 8753},
    {('LRCX', '2026-11-04'): 221.43, ('KLAC', '2026-11-04'): 149.79, ('ASML', '2026-11-04'): 1496.3, ('8035.T', '2026-11-04'): 9663})
# ---------------- v0.4.5（2026-11-15）：三層協調 C4 兩讀數（Coord 頁；快照 amat/coord_alt.json）、個股 HTML 版面 v1.3、C0（公司實績） ----------------
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.4.4", "v0.4.5", "2026-11-15")
    if not os.environ.get("AMAT_OVERRIDE") and not os.environ.get("AMAT_SNAP"):
        # v0.4.5：個股 HTML 版面規格 v1.3、三層協調 C0（含公司實績）與兩讀數（amat/v045_post.py；只新增頁與列，既有數值格不變）
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import v045_post  # noqa: E402
        print(v045_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR, PB, EQ_F))
# ---------------- v0.4.6（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（amat/px1113_post.py；公式與模型假設不變）----------------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1113_post  # noqa: E402
print(px1113_post.apply(wb))
# ---------------- v0.4.7（2026-11-21）：工作單 px1120——現價與同業報價改 2026-11-20 收盤（amat/px1120_post.py；公式與模型假設不變）----------------
import px1120_post  # noqa: E402
print(px1120_post.apply(wb))
# v0.4.8（2026-12-06，Gemini G-A01 第 15 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.4.7', ver='v0.4.8', built="2026-12-06", note='更正（Gemini G-A01 第 15 批 A01-amat-01、02）——(1) 債務改本金 6,600 百萬美元（商業本票 100＋票據 1,200＋5,300；10-Q 附註 9），原帳面 1,199＋5,245＝6,444 且漏計商業本票；(2) 12 個月內股利改 FY2026 已付 1,571 百萬美元 ÷ 評價用股數 796 百萬股（每股 1.97；Q4 FY2026 新聞稿現金流量表），原 FY2025 已付 1,384 ÷ 808。以 12 月 4 日收盤 321.60 計加權目標價 233.21 → 232.97，放空不變', short='債務改本金、股利改 FY2026 已付（Gemini G-A01 第 15 批）'))
# v0.4.9（2026-12-19）：滾入 FY2026 第四季實績、FY2026 10-K 資產負債表與股數、FY2027 第一季指引、財報後共識（tools/ver_note.py）
print(_vn.apply(wb, prev='v0.4.8', ver='v0.4.9', built="2026-12-19", note='滾入 FY2026 第四季實績（2026 年 11 月 12 日公布；營收 10,409、non-GAAP EPS 4.16）與 FY2026 10-K——FY2026 錨點改為四季實績（營收 34,446、EPS 12.89）；資產負債表日改 10 月 25 日（現金與投資 14,095、債務本金 6,600、租賃 775），stub 期只剩 FY2027 前 2 個月；評價用股數改 10-K 封面 787.13＋RSU 7＝794.13 百萬股；FY2027 第一季指引（營收 11,100、半導體系統 8,700）進 Q 頁與 Recon；財報後共識 FY2027 EPS 19.40、共識目標價 555.57；稅率、折舊、資本支出近三年窗口移到 FY2024–FY2026', short='滾入 FY2026 第四季實績與 10-K、FY2027 第一季指引'))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
# v0.5（2026-12-25）：算力線個股檢查——設備市場 v0.2、AGS 2027 年用公司說法、前瞻 EPS 期間、同業倍數共用表、十年淨利率口徑、中國下修接到目標價
print(_vn.apply(wb, prev='v0.4.9', ver='v0.5', built="2026-12-25", note='算力線個股檢查——(1) 設備市場改讀 v0.2（SEMI 12 月與公司說法，2027 年三情境不同）、Siliconomics v0.25；(2) AGS 服務 FY2027 情境 B 11% → 15%（公司說法）；(3) 收斂期十年平均淨利率由 GAAP 換成 non-GAAP 22.5% → 24.2%；(4) 前瞻 EPS 改為目標時點後 12 個月，目標時點與月份權重由股價日自動算（目前 10／12 × FY2028＋2／12 × FY2029，原全用 FY2028）；(5) 同業倍數統一為收盤 ÷ 共識未來 12 個月 EPS；(6) 出口管制法案只放保守情境（中國營收 CY2027 起 −40%，假設；和關係企業規則取較大者）。份額係數維持 1.00，不和設備市場上調重複加', short='設備市場 v0.2、AGS 2027 年、同業倍數共用表、前瞻 EPS 期間（算力線個股檢查）'))
# v0.5.1（2026-12-30）：出口管制法案改放進三個情境
print(_vn.apply(wb, prev='v0.5', ver='v0.5.1', built="2026-12-30", note='出口管制法案改放進三個情境——美國 S.6088 法案（國會 2026 年 12 月 21 日通過，總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律）讀到條文後，中國營收折損 樂觀與基準 0 → 20%、保守維持 40%（都是假設）。前版只放保守情境。其他輸入與方法不變', short='出口管制法案改放進三個情境'))
# ---------------- v0.5（2026-12-25）：同業倍數改共用表——同業 2026-11-20 收盤 ÷ 共識未來 12 個月 EPS（hook 再換到最新收盤；各模型同一家同業倍數相同） ----------------
PEER_NTM = {"LRCX": (183.270004, 10.9202, "美元", "FY2027（2027 年 6 月底止）9.65 與 FY2028 12.24（Yahoo 2026-11-17，財報後）依月份加權"),
            "KLAC": (126.870003, 6.4013, "美元", "FY2027（2027 年 6 月底止）5.76 與 FY2028 7.09（stockanalysis 2026-11-09，23 位分析師，財報後）依月份加權"),
            "ASML": (1266.219971, 60.0446, "美元", "2027 年 €56.43（Yahoo 2026-11-17）換美元，1 ADR＝1 股"),
            "8035.T": (8309.0, 479.474, "日圓", "2027 年 3 月期 375.6 與 2028 年 3 月期 517.6（Yahoo 2026-11-17，財報後）依月份加權")}
_h = next(r for r in range(1, wb["Val"].max_row + 1) if str(wb["Val"].cell(r, 1).value or "").startswith("0.2 Comparable"))
for _r in range(_h + 2, _h + 2 + len(PEER_NTM)):
    _t = wb["Val"].cell(_r, 2).value; _cl, _ne, _cur, _s = PEER_NTM[_t]
    wb["Val"].cell(_r, 3).value = _cl / _ne
    wb["Val"].cell(_r, 5).value = f"11 月 20 日收盤 {_cl:,.2f} ÷ 共識未來 12 個月 EPS {_ne:,.4g} {_cur}：{_s}"
sys.path.insert(0, os.path.join(ROOT, "klac")); import peer_alt  # noqa: E402
print(peer_alt.add(wb, "20.171", "共識未來 12 個月 20.17 美元（同業共用表的 AMAT）"))
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "amat")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
print("PB", {s: (PB[s]["ss"], PB[s]["rev"], PB[s]["eps"], PB[s]["idx"]) for s in SC}, "SUMR", SUMR[("A", "rev")], SUMR[("C", "eps")], "VAL", VAL, "FR", FR, "SENS_LAST", SENS_LAST, "RECON_LAST", RECON_LAST)
