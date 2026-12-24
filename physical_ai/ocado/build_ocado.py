# Ocado Group（OCDO.L，倫敦）個股模型 v0.2 — AI實體應用 Project（線 3 倉儲物流自動化）
# 用法：python3 physical_ai/ocado/build_ocado.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：11 月底前後的 52／53 週，IFRS；FY2025＝截至 2025-11-30；FY2026＝截至 2026-11 底（公司稱 FY26）。
# 金額：百萬英鎊（£m）；股數：百萬股；股價、EPS、目標價：便士（GBp，1 英鎊＝100 便士）。
# 結構：README、In、Hist、PL（三情境：命題模組（技術解決方案＝平均在線模組數 × 每模組營收）→ 官方分部 → 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 多角化與合資：實體 AI 分部（技術解決方案）占 FY2025 營收約四成，照建整家模型；Ocado Retail（與 M&S 各持 50%）自 2025-04-07 起為關聯企業（權益法），
#   不併入營收，只以「關聯企業損益」進業外，估值以持股價值另加（見 Val、對帳頁）。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md（評價日 2025-11-30＝最近一份完整年報資產負債表日）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics, re, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261224"
NAME = f"{DATE}_Ocado個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
FY25 = "公司 Full Year Results 2025（2026-02-26）https://www.ocadogroup.com/investors/results-and-presentations/ocado-group-full-year-results-2025"
AR25 = "公司 Annual Report and Accounts 2025（ESEF，2026-03-05）https://reports.ticker.app/213800LO8F61YB8MBC74/2026-03-05/213800LO8F61YB8MBC74-2025-11-30-T01.xhtml"
H126 = "公司 Half Year Results 2026（2026-07-16；26 週至 2026-05-31）https://www.ocadogroup.com/investors/results-and-presentations/half-year-results-2026"
QH1 = "Quartr H1 2026 法說摘要（二手；AI 摘要，未逐字對照逐字稿）https://quartr.com/events/ocado-group-plc-ocdo-h1-2026_3P0OtsD0"
SAI = "stockanalysis.com Ocado income statement（資料商；頁面讀取 2026-11-30）https://stockanalysis.com/quote/lon/OCDO/financials/income-statement/"
SAS = "stockanalysis.com Ocado statistics（資料商；頁面資料日 2026-10-23）https://stockanalysis.com/quote/lon/OCDO/statistics"
MSC = "MarketScreener Ocado consensus（12 位分析師；頁面顯示 2026-11-20 收盤）https://uk.marketscreener.com/quote/stock/OCADO-GROUP-PLC-6413974/consensus/"
HLC = "HL／路透轉載 Financial Review 報導（2026-10-07）https://www.hl.co.uk/shares/stock-market-news/company--news/ocado-said-to-be-in-early-talks-with-coles-over-robots-in-stores,-shares-jump"
GILT = "Trading Economics 新聞（2026-11-16）：英國 10 年期公債殖利率「升破 5.35%」https://tradingeconomics.com/united-kingdom/government-bond-yield/news/601531"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv；OCDO.L 報價單位為便士）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
LW = "physical_ai/lines/warehouse/dist/20261116_倉儲物流單位經濟_v0.1.xlsx"
GKP = sorted(glob.glob(os.path.join(ROOT, "physical_ai/geekplus/dist/*.xlsx")))[-1]
GKR = os.path.relpath(GKP, ROOT)

# ---------------- 線 3 下游取數（以代號取數）與同業 EV ÷ 營收（極智嘉模型 In 頁） ----------------
def line_vals():
    ws = openpyxl.load_workbook(os.path.join(ROOT, LW), data_only=True)["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and k.startswith("WH_"):
            out[k] = dict(lo=ws.cell(r, 3).value, base=ws.cell(r, 4).value, hi=ws.cell(r, 5).value, row=r, src=ws.cell(r, 8).value, unit=ws.cell(r, 6).value)
    return out
LV = line_vals()
LSC = {"A": ("hi", "E", "高／樂觀"), "B": ("base", "D", "基準"), "C": ("lo", "C", "低／悲觀")}

def peer_vals():
    ws = openpyxl.load_workbook(GKP, data_only=True)["In"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if k in ("ev_sym", "ev_kgx", "ev_dfk", "ev_auto", "ev_self"):
            out[k] = (ws.cell(r, 5).value, r)
    return out
PV = peer_vals()

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 上半年實績（26 週至 2026-05-31）與 FY2026 公司指引")
inp("hy_rev", "H1 FY26 合併營收（含 Kroger、Sobeys 關閉補償）", "£m", None, 1037.0, None, "Verified", H126 + "：Group revenue 1,037.0（H1 FY25 674.0，+53.9%）", "")
inp("hy_rev_ex", "H1 FY26 合併營收（不含關閉補償）", "£m", None, 684.0, None, "Interested-party", H126 + "：excluding closure impacts 684（+1%）；公司自訂口徑", "", CO)
inp("hy_ts", "H1 FY26 技術解決方案營收（含關閉補償）", "£m", None, 609.2, None, "Verified", H126 + "：Technology Solutions 609.2（H1 FY25 277.3）", "")
inp("hy_log", "H1 FY26 物流營收", "£m", None, 427.8, None, "Verified", H126 + "：Logistics 427.8（H1 FY25 396.7，+7.8%）", "")
inp("hy_ebitda", "H1 FY26 調整後 EBITDA（含關閉補償）", "£m", None, 432.0, None, "Verified", H126 + "：Group adjusted EBITDA 432.0（技術 410.2、物流 21.8）", "")
inp("hy_ebitda_ex", "H1 FY26 調整後 EBITDA（不含關閉補償）", "£m", None, 81.0, None, "Interested-party", H126 + "：excluding closure impacts 81（H1 FY25 92）；技術解決方案 60", "", CO)
inp("hy_da", "H1 FY26 折舊、攤銷與減損（不含調整項目）", "£m", None, 308.7, None, "Verified", H126 + "：(308.7)（H1 FY25 (174.2)）", "含已關閉 CFC 的加速折舊或減損（拆分未取得）")
inp("hy_adj", "H1 FY26 調整項目（重組等）", "£m", None, -52.9, None, "Verified", H126 + "：adjusting items (52.9)", "")
inp("hy_ebt", "H1 FY26 調整後稅前利益", "£m", None, 70.0, None, "Verified", H126 + "：adjusted EBT 70.0（H1 FY25 (137.1)）", "")
inp("hy_asc", "H1 FY26 關聯企業損益（Ocado Retail）", "£m", None, 5.9, None, "Verified", H126 + "：share of JV/associate 5.9（H1 FY25 (8.4)）", "")
inp("hy_ncf", "H1 FY26 淨現金流入", "£m", None, 25.0, None, "Verified", H126 + "：total net cash inflow 25（含關閉補償）", "")
inp("nd_hy", "2026-05-31 淨負債（含租賃；只作對照，不進模型）", "£m", None, 970.0, None, "Interested-party", QH1 + "：net debt £(970)m、借款 £1.438bn", "二手 AI 摘要，未對照原文", DV)
inp("hy_tax", "H1 FY26 所得稅費用", "£m", None, 49.8, None, "Verified", H126 + "：tax (49.8)", "推測與北美關閉補償有關（未查核）")
inp("cls_rev", "FY2026 關閉補償營收（一次性；H1 認列）", "£m", None, "=hy_ts-(hy_rev_ex-hy_log)", None, "Derived", "＝技術解決方案 609.2 −（不含補償合併營收 684 − 物流 427.8）＝353.0", "公司未單獨揭露金額；含遞延收入一次轉列（非現金）")
inp("cls_ebitda", "FY2026 關閉補償對 EBITDA 的貢獻", "£m", None, "=hy_ebitda-hy_ebitda_ex", None, "Derived", "＝432.0 − 81 ＝ 351", "")
inp("cls_cash", "關閉補償現金（Kroger 261、Sobeys 18）", "£m", None, 279.0, None, "Verified", FY25 + "：Kroger £261m（2026-01 收到）、Sobeys £18m（2026-02 收到）", "Quartr 摘要另稱 H1 淨收 260–263（" + QH1 + "）")
inp("gd_ts", "公司指引：FY2026 技術解決方案營收（不含關閉補償）", "£m", None, 500.0, None, "Interested-party", QH1 + "：FY26 約 £500m（不含關閉補償），EBITDA 率約 30%", "H1 不含補償約 256.2（Derived：684 − 427.8）", CO)
inp("gd_tsm", "公司指引：FY2026 技術解決方案 EBITDA 率（不含關閉補償）", "%", None, 0.30, None, "Interested-party", QH1 + "：約 30%", "H1 60 ÷ 256.2 ＝ 23.4%（Derived）；£150m 成本節省自 H2 起反映", CO)
inp("gd_logg", "公司指引：FY2026 物流營收年增", "%", None, 0.06, None, "Interested-party", QH1 + "：high mid-single-digit；本模型取 6%", "H1 +7.8%（" + H126 + "）", CO)
inp("gd_cx", "公司指引：FY2026 資本支出", "£m", None, 250.0, None, "Interested-party", QH1 + "：約 £250m", "H1 實績未取得", CO)
inp("g_anc", "FY2026 實績相對指引（技術經常性營收、物流營收同比例）", "%", -0.03, 0.0, 0.03, "Assumed", "基準＝公司指引；年度約 2026-11 底結束，實績約 2027-02 公布", "低／高 ±3%")

sec("B. 命題模組（實體 AI 分部）：技術解決方案經常性營收＝平均在線模組數 × 每模組營收；模組數成長 FY2028 起讀線 3 AS/RS 市場年增")
inp("mod_fy26", "FY2026 平均在線模組數", "個", 112, 115, 118, "Interested-party", H126 + "：H1 FY26 average live modules 115（H1 FY25 122）；FY2025 平均 121、年底 122（" + FY25 + "）", "Kroger 3 座、Sobeys 1 座 CFC 於 2026-01～02 關閉；全年平均以 H1 值代（低／高 ±3，Assumed）", CO)
for s, v, lo, hi, note in (("A", 0.08, None, None, "樂觀：Asda（2026-05 簽約）FY2027 上線、Coles 店內小型系統試點轉正式、Hatfield 閒置 14 模組回填"),
                           ("B", 0.04, 0.0, 0.08, "基準：Asda 上線、nemlig（丹麥）2028 年才轉入訂單；FY2024→FY2025 平均模組 +4%（116→121），FY2026 回落到 115"),
                           ("C", -0.03, None, None, "保守：北美夥伴續關站（Kroger 已關 3 座）、新夥伴延後")):
    inp(f"mg_fy27_{s}", f"情境 {s}：FY2027 平均在線模組數年增", "%", lo, v, hi, "Assumed", note, "公司稱現金足以支應每年 10% 模組成長（" + QH1 + "；能力，不是指引）")
for y in (2028, 2030, 2032):
    for s in SC:
        code, colL, nm = LSC[s]
        d = LV[f"WH_ASRS_MKT_{y}"]
        inp(f"mkt_y{y}_{s}", f"情境 {s}：線 3 AS/RS 市場 {y}（{nm}）", "十億美元", None, d[code], None, "Derived",
            f"{LW} 下游取數!{colL}{d['row']}（代號 WH_ASRS_MKT_{y}；線模型來源格 {d['src']}）", "MarketsandMarkets 口徑（含製造、汽車）；本模型只取年增率")
for s, v, lo, hi, note in (("A", 0.0, None, None, "樂觀：Ocado 模組數與 AS/RS 市場同速（份額持平）"),
                           ("B", -0.02, -0.05, 0.01, "基準：落後市場 2 個百分點；雜貨電商大型 CFC 的經濟性受挑戰（Kroger 關站），零售商改用門市揀貨與小型站"),
                           ("C", -0.04, None, None, "保守：落後市場 4 個百分點")):
    inp(f"rel_{s}", f"情境 {s}：FY2028 起模組數年增相對 AS/RS 市場年增的差（份額變化）", "pt/年", lo, v, hi, "Assumed", note,
        "自設值（線模型不給個別廠商份額）；AutoStore 占 AS/RS 市場約 7%（線 3 WH_AUTOSTORE_SHARE），Ocado 份額未取得")
for s, v, lo, hi, note in (("A", 0.03, None, None, "樂觀：合約費率隨通膨調整＋新收費項目（Swift Router、OIA 等）"),
                           ("B", 0.02, 0.0, 0.03, "基準：約當英國通膨"),
                           ("C", 0.0, None, None, "保守：續約讓價抵銷通膨")):
    inp(f"feeg_{s}", f"情境 {s}：每模組技術營收年增（FY2027 起）", "%/年", lo, v, hi, "Assumed", note,
        "FY2025 每模組 561.2 ÷ 121 ＝ 4.64；FY2026 指引 500 ÷ 115 ＝ 4.35（Derived；含 Ocado Retail 費用、獨家費等）")
for s, v, lo, hi, note in (("A", 0.50, None, None, "樂觀：£150m 年化成本節省全數落在技術解決方案"),
                           ("B", 0.45, 0.38, 0.52, "基準：FY2026 指引 30% ＋ 成本節省約三分之二（約 £100m ÷ 營收約 £520m ≈ +19pt），再扣部分回投"),
                           ("C", 0.38, None, None, "保守：節省被技術與支援費用回升抵銷一半")):
    inp(f"tsm_fy27_{s}", f"情境 {s}：FY2027 技術解決方案 EBITDA 率（不含關閉補償）", "%", lo, v, hi, "Assumed", note,
        "FY2025 25.0%（140.3 ÷ 561.2）、H1 FY26 23.4%（Derived）；AutoStore 型授權商 EBITDA 率約五成（類比，未查核）")
for s, v, lo, hi in (("A", 0.015, None, None), ("B", 0.01, 0.0, 0.02), ("C", 0.0, None, None)):
    inp(f"tsst_{s}", f"情境 {s}：技術解決方案 EBITDA 率每年增加（FY2028–FY2032）", "pt/年", lo, v, hi, "Assumed",
        "營運槓桿：技術與支援費用約固定（公司稱 FY26 起持續下降，" + FY25 + "）", "無公司中期利益率目標（未取得）")
inp("nc_ts", "技術解決方案營收中的非現金淨額（遞延收入轉列 − 新收預付費；占經常性營收）", "%", -0.05, 0.0, 0.10, "Assumed", "未取得：遞延收入轉列與新收預付費金額（年報附註未取得）", "基準 0：模組成長期新收預付約抵銷轉列；高案 10%＝只有轉列、沒有新預付；低案 −5%＝新預付大於轉列。FCFF 扣除，不影響損益")

sec("C. 物流（Ocado Logistics；主要為 Ocado Retail 提供配送與 CFC 營運，成本加成）")
for s, v, lo, hi in (("A", 0.07, None, None), ("B", 0.05, 0.03, 0.07), ("C", 0.03, None, None)):
    inp(f"logg_{s}", f"情境 {s}：物流營收年增（FY2027 起）", "%/年", lo, v, hi, "Assumed",
        "FY2025 +11.5%（718.0 → 800.3）、H1 FY26 +7.8%；Ocado Retail 訂單 H1 +13%（" + H126 + "）", "長期隨英國線上雜貨成長收斂")
inp("logm", "物流 EBITDA 率（全期持平）", "%", 0.04, 0.05, 0.06, "Derived", "FY2025 37.7 ÷ 800.3 ＝ 4.7%；H1 FY26 21.8 ÷ 427.8 ＝ 5.1%（" + FY25 + "；" + H126 + "）", "低／高 Assumed")

sec("D. 損益結構（調整後口徑：EBITDA → 折舊攤銷 → EBIT；調整項目另列）")
inp("da_fy26", "FY2026 折舊、攤銷與減損（不含調整項目）", "£m", 450.0, 500.0, 550.0, "Assumed", "H1 308.7（含關站加速折舊）＋ H2 約 190", "FY2025 411.4、FY2024 413.9（" + FY25 + "）")
inp("da_k", "折舊攤銷向資本支出收斂的速度（每年縮小差距的比例）", "x", 0.15, 0.25, 0.35, "Assumed", "折舊＝前一年 ＋（當年資本支出 − 前一年折舊）× 本係數", "對應約 4 年的平均剩餘耐用年限（未取得公司耐用年限分布）")
inp("cx_maint", "FY2027 起基本資本支出（技術開發資本化、維護、既有站汰換）", "£m", 130.0, 170.0, 210.0, "Assumed", "FY2026 指引 250（模組不增）；FY2024–25 實績未取得", "")
inp("cx_mod", "每增加 1 個平均在線模組的資本支出（Ocado 自付部分）", "£m／模組", 5.0, 8.0, 12.0, "Assumed", "未取得：公司未揭露每模組資本支出與夥伴預付費抵減", "")
inp("adj_fy26", "FY2026 調整項目（全年）", "£m", -90.0, "=hy_adj", None, "Derived", "基準＝H1 實績（H2 假設為 0）", "低案 −90：H2 再有重組與減損")
inp("rest_cash", "FY2026 重組現金支出（裁員 1,000 人等；FCFF 扣除）", "£m", -50.0, -30.0, -15.0, "Assumed", "公司 2026-02 宣布裁員約 1,000 人、£150m 成本節省（" + FY25 + "）", "現金金額未取得")
inp("fin_fy26", "FY2026 淨財務費用（含租賃利息、其他財務損益）", "£m", -130.0, "=2*(hy_ebt-(hy_ebitda-hy_da+hy_asc))", -105.0, "Derived", "H1 調整後稅前 70.0 −（EBITDA 432.0 − 折舊 308.7 ＋ 關聯企業 5.9）＝ −59.2；全年 × 2", "FY2025 −106.2（財務收入 45.7 − 財務費用 146.7 − 其他 5.2）")
inp("fin_lt", "FY2027 起淨財務費用（每年）", "£m", -110.0, -85.0, -60.0, "Assumed", "公司目標 12–18 個月內把總借款降到 £700–800m（" + QH1 + "）；2030 年到期 11% 票據 £400m", "借款 2026-05-31 £1,438m、現金 £765m（" + QH1 + "）")
inp("asc_fy26", "FY2026 關聯企業損益（Ocado Retail 50%）", "£m", 0.0, 12.0, 20.0, "Assumed", "H1 +5.9（H1 FY25 −8.4；" + H126 + "）", "")
inp("asc_lt", "FY2027 起關聯企業損益（每年）", "£m", 0.0, 20.0, 40.0, "Assumed", "Ocado Retail H1 調整後稅前 £12m、EBITDA £73m（" + H126 + "）", "非現金（假設不配息）；只影響 EPS")
inp("tax_fy26", "FY2026 所得稅費用", "£m", None, "=hy_tax", 70.0, "Derived", "基準＝H1 實績 49.8（H2 假設 0）", "高案 70")
inp("tax_eff", "FY2027 起有效稅率（對正的稅前利益與正的 EBIT）", "%", 0.0, 0.05, 0.25, "Assumed", "英國累積稅損大（金額未取得）；英國法定 25%", "高案 25%＝不計稅損")
inp("lease_pay", "租賃本金支付（每年；只進參考列「扣利息與租賃本金後」與 Comparable 年底淨負債）", "£m", 30.0, 40.0, 60.0, "Assumed", "租賃負債 2025-11-30 £302.2m（" + AR25 + "）；支付金額未取得", "IFRS 16 下 EBITDA 不含租賃費用；DCF 以租賃負債扣在權益橋")
inp("fc_wc", "營運資金增加 ÷ 營收增量（不含關閉補償）", "%", -0.10, 0.0, 0.10, "Assumed", "未取得：營運資金明細（年報附註未取得）", "物流成本加成、技術費月結；基準 0")
inp("pay_r", "配息率", "%", None, 0.0, None, "Verified", AR25 + "：FY25 未宣告股利（FY24 亦無）", "公司未上市以來未配息")

sec("E. 估值輸入（評價日 2025-11-30＝FY2025 年報資產負債表日；目標時點 2027-11-20；股價與每股值單位為便士）")
inp("px", "股價（2026-11-20 收盤；便士）", "便士", None, 310.2, None, "Verified", YCL + "：OCDO.L 2026-11-20 收盤 310.200012", MSC + "：同日收盤 3.102 英鎊（＝310.2 便士）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日股數（流通股）", "百萬股", None, 832.86, None, "Interested-party", SAS + "：shares outstanding 832.86（2026-10-23）",
    "FY2025 加權平均約 821（＝淨利 388.4 ÷ EPS 47.3 便士，Derived）；可轉債轉換價未取得，以債務本金計入（不轉股）；股份獎酬稀釋未取得", DV)
inp("cash_v", "現金及約當現金（2025-11-30）", "£m", None, 740.0, None, "Verified", AR25 + "：740.0（FY24 732.5）", "2026-05-31 £765m（" + H126 + "）")
inp("debt_v", "借款（不含租賃；2025-11-30）", "£m", None, 1486.2, None, "Verified", AR25 + "：Borrowings excluding leases 1,486.2", "含可轉債與優先票據（各檔金額未逐項取得）")
inp("lease_v", "租賃負債（2025-11-30）", "£m", None, 302.2, None, "Verified", AR25 + "：302.2", "淨負債 1,048.4（＝1,486.2 ＋ 302.2 − 740.0）")
inp("ocr_v", "Ocado Retail 50% 持股價值（2025-04-07 轉為關聯企業時的公允價值）", "£m", None, 750.0, None, "Verified", AR25 + "：50% stake recognised at fair value £750.0m（利益 £782.6m）", "2019 年 M&S 以 £750m 買入 50%；年底帳面值未取得")
inp("inv_k", "Ocado Retail 持股價值計入比例", "x", 0.6, 1.0, 1.4, "Assumed", "基準＝公允價值；Ocado Retail H1 FY26 EBITDA £73m、轉為獲利", "低 0.6：流動性折價與 M&S 爭議；高 1.4：獲利改善重估")
inp("rf", "無風險利率（英國 10 年期公債）", "%", None, 0.0535, None, "Verified", GILT, "與股價基準日相差 4 個交易日（逾期）")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "國家風險溢酬（英國）", "%", None, 0.0, None, "Assumed", "已開發市場，未加（Damodaran 英國值未查核）", "")
inp("beta", "β（兩個來源 Blume 調整後取中位數：本公司 β、同業 β 中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*2.34+0.33,MEDIAN(0.67*1.98+0.33,0.67*2.05+0.33))", "=E{r}+0.3", "Derived",
    SAS + "：來源 1 本公司 Ocado 5 年 β 2.34（Blume 後 1.898）；來源 2 同業 AutoStore 1.98、KION 2.05 的 Blume 後中位數 1.680（physical_ai/autostore、kion 模型 In!beta 說明）", "依 docs/plan/個股DCF標準規格.md：兩個來源 Blume 調整（0.67β＋0.33）後取中位數；敏感度 ±0.3（Assumed）")
inp("kd_sp", "稅前負債成本相對無風險利率的利差", "pt", 0.02, 0.04, 0.06, "Assumed", "2025 年新發 £400m 優先票據票息 11%（2030 年到期；" + AR25 + "）；可轉債票息低", "kd＝rf ＋ 利差")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "", "")
inp("dps_tgt", "評價日到目標時點之每股股利", "便士", None, 0.0, None, "Verified", "未配息", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2025,11,30))/365", None, "Derived", "2025-11-30 → 2027-11-20", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：分部 EV 加總）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 Ocado 對同業的歷史 EV ÷ 營收比值）", "第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("F. Comparable：技術解決方案 × 同業 EV ÷ 營收、物流 × EV ÷ EBITDA、加 Ocado Retail 持股（Ocado FY2027 仍虧損，P/E 不適用；取用年度 FY2027）")
PEERS = [("evs_sym", "ev_sym", "Symbotic SYM（倉儲系統）", "高"), ("evs_auto", "ev_auto", "AutoStore AUTO（立方格 AS/RS，授權式）", "高"),
         ("evs_kgx", "ev_kgx", "KION KGX（Dematic 倉儲系統、堆高機）", "低"), ("evs_dfk", "ev_dfk", "大福 6383（物流自動化系統）", "低"),
         ("evs_geek", "ev_self", "極智嘉 2590（AMR 貨到人）", "低")]
for k, gk, lab, grp in PEERS:
    v, r = PV[gk]
    inp(k, f"EV ÷ 近四季營收：{lab}", "x", None, round(v, 6), None, "Derived",
        f"{GKR} In!E{r}（鍵 {gk}；2026-11-20 收盤重算市值，淨負債與近四季營收取資料商頁面）", f"子群：{'高倍數（授權或高成長）' if grp == '高' else '系統整合與硬體'}；會計口徑 IFRS（AutoStore、KION、極智嘉）、US GAAP（Symbotic）、日本基準（大福）；EV 含租賃與否依資料商口徑，未逐家核對", OWN)
EVV = [PV[gk][0] for _k, gk, _l, _g in PEERS]
EV_MED = statistics.median(EVV)
EV_LO = statistics.median([PV[gk][0] for _k, gk, _l, g in PEERS if g == "低"]); EV_HI = statistics.median([PV[gk][0] for _k, gk, _l, g in PEERS if g == "高"])
inp("ev_med", "同業 EV ÷ 營收中位數（5 家；進 Comparable，乘技術解決方案 FY2027 經常性營收）", "x", "=MEDIAN(evs_kgx,evs_dfk,evs_geek)", "=MEDIAN(evs_sym,evs_auto,evs_kgx,evs_dfk,evs_geek)", "=MEDIAN(evs_sym,evs_auto)", "Derived",
    "少於 8 家，不做迴歸（第 10 節第 7 條）；Ocado 自身（極智嘉模型 ev_ocdo）不納入", "敏感度低＝系統整合與硬體子群 3 家中位數；高＝高倍數子群 2 家中位數（第 18 條：依商業模式並列子群）")
inp("evm_log", "物流 EV ÷ EBITDA", "x", 4.0, 6.0, 8.0, "Assumed", "未取得同口徑同業（英國合約物流）；成本加成、單一客戶（Ocado Retail）", "")
inp("cons_tp", "賣方平均目標價（12 位；便士）", "便士", None, 268.3, None, "Interested-party", MSC + "：平均 268.3、最高 460、最低 100；共識 Hold", "只作對照，不進模型；" + SAS + " 另列 263.08（12 位，2026-10-23）", SELL)


def nu(t):
    """含「未取得」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未取得" in t else t


FAM = ([("mg_fy27", "FY2027 平均在線模組數年增")] + [(f"mkt_y{y}", f"線 3 AS/RS 市場 {y}（A＝高、B＝基準、C＝低）") for y in (2028, 2030, 2032)] +
       [("rel", "FY2028 起模組數年增相對市場的差"), ("feeg", "每模組技術營收年增"), ("tsm_fy27", "FY2027 技術解決方案 EBITDA 率"),
        ("tsst", "技術解決方案 EBITDA 率每年增加"), ("logg", "物流營收年增")])


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額 £m（百萬英鎊）、股數百萬股；股價、每股價值、EPS 一律為便士（GBp），全本一致"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；£m；IFRS；FY2023＝截至 2023-12-03、FY2024＝截至 2024-12-01、FY2025＝截至 2025-11-30）。FY2024–25 為公司口徑（FY2025 欄為公司備考口徑，pro forma；法定口徑見本頁下方參考列）；FY2023 只取得資料商口徑營收與 EBITDA。公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    NA = "未取得"
    HR = [("h_rev", "合併營收（FY2025 備考口徑）", 1122.0, 1214.5, 1361.5, "Verified", FY25 + "（FY2024、FY2025；FY2025 為備考口徑（pro forma），法定口徑見下方參考列）；FY2023 " + SAI),
          ("h_ts", "技術解決方案 營收", NA, 496.5, 561.2, "Verified", FY25),
          ("h_log", "物流 營收", NA, 718.0, 800.3, "Verified", FY25),
          ("h_ebitda", "調整後 EBITDA", 62.1, 111.7, 178.0, "Verified", FY25 + "；FY2023 為資料商 EBITDA（" + SAI + "）"),
          ("h_tse", "技術解決方案 調整後 EBITDA", NA, 80.6, 140.3, "Verified", FY25),
          ("h_loge", "物流 調整後 EBITDA", NA, 31.1, 37.7, "Verified", FY25),
          ("h_da", "折舊、攤銷與減損（不含調整項目）", 290.7, 413.9, 411.4, "Verified", AR25 + "；FY2023 " + SAI),
          ("h_fin", "淨財務費用（財務收入 − 財務費用 ＋ 其他財務損益）", NA, "=49.6-98.6+10.0", "=45.7-146.7-5.2", "Derived", AR25 + "（各項 Verified，相加 Derived）"),
          ("h_asc", "合資與關聯企業損益（Ocado Retail）", NA, -24.0, -13.5, "Verified", AR25),
          ("h_adj", "調整項目（FY2025 含 Ocado Retail 公允價值利益 782.6）", NA, 12.4, 756.0, "Verified", AR25),
          ("h_pbt", "稅前利益（FY2025 備考口徑）", NA, -352.8, 402.9, "Verified", AR25 + "；FY2023 資料商值與公司口徑不一致，未取得"),
          ("h_tax", "所得稅費用（正＝費用）", NA, -0.2, 14.5, "Verified", AR25 + "（FY2024 為稅收入 0.2）"),
          ("h_ni", "稅後淨利", NA, -352.6, 388.4, "Verified", AR25),
          ("h_eps", "基本 EPS（便士）", NA, -42.3, 47.3, "Verified", AR25),
          ("h_mod", "平均在線模組數（個）", NA, 116, 121, "Interested-party", FY25 + "（公司 KPI）")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("=")): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "核對：FY2025 調整後稅前（EBITDA − 折舊 ＋ 合資 ＋ 淨財務）− 公司揭露 −353.1（應為 0）"); H.cell(hx, 4, "=ROUND(h_ebitda_25-h_da_25+h_asc_25+h_fin_25-(-353.1),3)"); hx += 1
    H.cell(hx, 1, "核對：FY2024 調整後稅前 − 公司揭露 −365.2（應為 0）"); H.cell(hx, 3, "=ROUND(h_ebitda_24-h_da_24+h_asc_24+h_fin_24-(-365.2),3)"); hx += 1
    H.cell(hx, 1, "核對：FY2025 分部 EBITDA 合計 − 合併（應為 0）"); H.cell(hx, 4, "=ROUND(h_tse_25+h_loge_25-h_ebitda_25,3)"); hx += 1
    H.cell(hx, 1, "參考：FY2025 法定口徑營收（£m）"); H.cell(hx, 4, 1382.0).font = BLUE; H.cell(hx, 5, "Verified"); H.cell(hx, 6, nu("法定損益表（" + AR25 + "）；資料商同值 1,382；獨立核對者 2026-11-30 確認")); dn("h_rev_stat_25", f"Hist!$D${hx}"); hx += 1
    H.cell(hx, 1, "參考：FY2025 法定口徑稅前虧損（£m；負＝虧損）"); H.cell(hx, 4, -377.6).font = BLUE; H.cell(hx, 5, "Verified"); H.cell(hx, 6, nu("法定損益表（" + AR25 + "）；獨立核對者 2026-11-30 確認；上方各列 FY2025 為備考口徑，不進模型推估")); dn("h_pbt_stat_25", f"Hist!$D${hx}"); hx += 1
    H.cell(hx, 1, "FY2025 underlying cash flow（公司口徑）−213.1；含 Kroger 信用狀提領 113.4 後 −99.7（" + FY25 + "）"); hx += 1
    H.cell(hx, 1, "FY2023 細項（分部、稅前以下）未取得；FY2023 營收、EBITDA、折舊為資料商口徑，與公司調整後口徑可能不同（Interested-party）"); hx += 1
    H.column_dimensions["A"].width = 52

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（技術解決方案＝平均在線模組數 × 每模組營收；FY2028 起模組數讀線 3 AS/RS 市場年增）→ 官方分部（技術解決方案、物流）→ 標準損益表（IFRS；預測期為調整後口徑，FY2026 調整項目另列）→ 現金流（£m；EPS 便士；FY2023–FY2025 實績、FY2026 指引 ×(1＋實績偏離)＋H1 實績、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["mod", "modg", "mktg", "fee", "ts_rec", "ts_cls", "seg_ts", "seg_log", "rev", "chk1", "chk2", "gr",
            "cogs", "gp", "gm", "opex", "op", "opm", "eb_ts", "eb_log", "tsm", "fin", "asc", "adj", "oth", "pbt", "tax", "ni", "nim",
            "sh", "eps", "nig", "da", "cx", "ncrev", "dwc", "rest", "nopat", "fcff", "gate", "gate2", "tsshr", "tsebshr"]
    LAB = ["平均在線模組數（個）", "模組數年增", "參考：線 3 AS/RS 市場年增（本情境）", "每模組技術營收（£m／模組）",
           "技術解決方案：經常性營收（命題模組）", "技術解決方案：關閉補償營收（一次性）", "營收：技術解決方案（報告分部）", "營收：物流（報告分部）",
           "營收（合併）", "檢查：分部合計 − 合併營收（應為 0）", "檢查：技術解決方案子列合計 − 分部（應為 0）", "營收年增率",
           "營業成本（營運成本，不含折舊攤銷；公司 Group operating costs）", "毛利（＝調整後 EBITDA；公司不揭露毛利口徑）", "毛利率（＝調整後 EBITDA 率）",
           "營業費用（＝折舊、攤銷與減損）", "營業利益（調整後 EBIT，不含調整項目）", "營業利益率",
           "分部調整後 EBITDA：技術解決方案", "分部調整後 EBITDA：物流", "技術解決方案 EBITDA 率（不含關閉補償）",
           "業外：淨財務費用", "業外：關聯企業損益（Ocado Retail 50%）", "業外：調整項目（重組、減損、公允價值）", "其他收入淨額（業外合計）",
           "稅前利益", "所得稅", "稅後淨利", "淨利率", "平均股數（百萬股）", "EPS（基本，便士）", "淨利年增率",
           "折舊攤銷", "資本支出", "非現金營收（遞延收入轉列、補償營收中非現金部分）", "營運資金增加（含非現金營收）", "重組現金支出", "NOPAT",
           "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加 ＋ 重組現金）", "自由現金流扣股利（收支關卡用；Ocado 不配息）", "參考：自由現金流扣淨財務費用、租賃本金與股利（不進判定）",
           "參考：技術解決方案占合併營收", "參考：技術解決方案占分部 EBITDA"]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            yy = str(y)[2:]
            if y <= 2025:
                for k, hk in (("rev", "rev"), ("seg_ts", "ts"), ("seg_log", "log"), ("ts_rec", "ts"), ("gp", "ebitda"), ("opex", "da"), ("eb_ts", "tse"), ("eb_log", "loge"),
                              ("fin", "fin"), ("asc", "asc"), ("adj", "adj"), ("pbt", "pbt"), ("tax", "tax"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("mod", "mod")):
                    w(k, f"=h_{hk}_{yy}")
                w("ts_cls", f'=IF(ISNUMBER({cell("seg_ts")}),0,"未取得")')
                w("fee", f'=IF(ISNUMBER({cell("mod")}),{cell("ts_rec")}/{cell("mod")},"未取得")')
                w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
                w("op", f"={cell('gp')}-{cell('opex')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("tsm", f'=IF(ISNUMBER({cell("eb_ts")}),{cell("eb_ts")}/{cell("ts_rec")},"未取得")')
                w("oth", f'=IF(ISNUMBER({cell("fin")}),{cell("fin")}+{cell("asc")}+{cell("adj")},"未取得")')
                w("nim", f'=IF(ISNUMBER({cell("ni")}),{cell("ni")}/{cell("rev")},"未取得")')
                w("sh", f'=IF(ISNUMBER({cell("ni")}),{cell("ni")}/{cell("eps")}*100,"未取得")')
                w("chk1", f'=IF(ISNUMBER({cell("seg_ts")}),ROUND({cell("seg_ts")}+{cell("seg_log")}-{cell("rev")},3),"未取得")')
                w("chk2", f'=IF(ISNUMBER({cell("seg_ts")}),ROUND({cell("ts_rec")}+{cell("ts_cls")}-{cell("seg_ts")},3),"未取得")')
                w("tsshr", f'=IF(ISNUMBER({cell("seg_ts")}),{cell("seg_ts")}/{cell("rev")},"未取得")')
                w("tsebshr", f'=IF(ISNUMBER({cell("eb_ts")}),{cell("eb_ts")}/({cell("eb_ts")}+{cell("eb_log")}),"未取得")')
                if y == 2023:
                    w("gr", "未取得"); w("nig", "未取得"); w("modg", "未取得")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1")
                    w("nig", f'=IF(AND(ISNUMBER({prev("ni")}),ISNUMBER({cell("ni")})),IF({prev("ni")}>0,{cell("ni")}/{prev("ni")}-1,"N/M（前一年為虧損）"),"未取得")')
                    w("modg", f'=IF(ISNUMBER({prev("mod")}),{cell("mod")}/{prev("mod")}-1,"未取得")')
                continue
            if y == 2026:
                w("mod", "=mod_fy26"); w("modg", f"={cell('mod')}/{prev('mod')}-1")
                w("ts_rec", "=gd_ts*(1+g_anc)"); w("fee", f"={cell('ts_rec')}/{cell('mod')}")
                w("ts_cls", "=cls_rev")
                w("seg_log", f"={prev('seg_log')}*(1+gd_logg)*(1+g_anc)")
                w("tsm", "=gd_tsm")
                w("eb_ts", f"={cell('tsm')}*{cell('ts_rec')}+cls_ebitda")
                w("da", "=da_fy26"); w("cx", "=gd_cx")
                w("fin", "=fin_fy26"); w("asc", "=asc_fy26"); w("adj", "=adj_fy26"); w("tax", "=tax_fy26")
                w("ncrev", f"=(cls_rev-cls_cash)+nc_ts*{cell('ts_rec')}"); w("rest", "=rest_cash")
                w("nopat", f"={cell('op')}-{cell('tax')}")
            else:
                if y == 2027:
                    w("modg", f"=mg_fy27_{s}"); w("tsm", f"=tsm_fy27_{s}")
                else:
                    a_, b_ = (2028, 2030) if y <= 2030 else (2030, 2032)
                    w("mktg", f"=(mkt_y{b_}_{s}/mkt_y{a_}_{s})^(1/2)-1")
                    w("modg", f"={cell('mktg')}+rel_{s}"); w("tsm", f"={prev('tsm')}+tsst_{s}")
                w("mod", f"={prev('mod')}*(1+{cell('modg')})")
                w("fee", f"={prev('fee')}*(1+feeg_{s})"); w("ts_rec", f"={cell('mod')}*{cell('fee')}"); w("ts_cls", 0)
                w("seg_log", f"={prev('seg_log')}*(1+logg_{s})")
                w("eb_ts", f"={cell('tsm')}*{cell('ts_rec')}")
                w("cx", f"=cx_maint+cx_mod*MAX(0,{cell('mod')}-{prev('mod')})")
                w("da", f"={prev('da')}+({cell('cx')}-{prev('da')})*da_k")
                w("fin", "=fin_lt"); w("asc", "=asc_lt"); w("adj", 0)
                w("tax", f"=MAX(0,{cell('pbt')})*tax_eff")
                w("ncrev", f"=nc_ts*{cell('ts_rec')}"); w("rest", 0)
                w("nopat", f"={cell('op')}-MAX(0,{cell('op')})*tax_eff")
            w("eb_log", f"=logm*{cell('seg_log')}")
            w("seg_ts", f"={cell('ts_rec')}+{cell('ts_cls')}")
            w("rev", f"={cell('seg_ts')}+{cell('seg_log')}")
            w("chk1", f"=ROUND({cell('seg_ts')}+{cell('seg_log')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('ts_rec')}+{cell('ts_cls')}-{cell('seg_ts')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("gp", f"={cell('eb_ts')}+{cell('eb_log')}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opex", f"={cell('da')}"); w("op", f"={cell('gp')}-{cell('opex')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("oth", f"={cell('fin')}+{cell('asc')}+{cell('adj')}")
            w("pbt", f"={cell('op')}+{cell('oth')}"); w("ni", f"={cell('pbt')}-{cell('tax')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*100")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("dwc", f"=fc_wc*(({cell('rev')}-{cell('ts_cls')})-({prev('rev')}-{prev('ts_cls')}))+{cell('ncrev')}")
            w("fcff", f"={cell('nopat')}+{cell('da')}-{cell('cx')}-{cell('dwc')}+{cell('rest')}")
            w("gate", f"={cell('fcff')}-pay_r*MAX(0,{cell('ni')})")
            w("gate2", f"={cell('fcff')}+{cell('fin')}-lease_pay-pay_r*MAX(0,{cell('ni')})")
            w("tsshr", f"={cell('seg_ts')}/{cell('rev')}")
            w("tsebshr", f"={cell('eb_ts')}/({cell('eb_ts')}+{cell('eb_log')})")
        P.cell(R["mod"], 2, "FY2026＝H1 平均；FY2027 情境年增；FY2028 起＝線 3 AS/RS 市場年增＋份額差")
        P.cell(R["ts_rec"], 2, "命題模組：平均在線模組數 × 每模組營收（FY2026＝公司指引 £500m）")
        P.cell(R["ts_cls"], 2, "FY2026＝Kroger、Sobeys 關站補償（H1 認列，一次性）")
        P.cell(R["gp"], 2, "Ocado 管理口徑不列毛利；本表以調整後 EBITDA 置於毛利列，營業費用＝折舊攤銷（拆分口徑見 README）")
        P.cell(R["eb_ts"], 2, "EBITDA 率 × 經常性營收；FY2026 另加關閉補償 EBITDA 351")
        P.cell(R["da"], 2, "FY2027 起＝前一年 ＋（資本支出 − 前一年）× 收斂速度")
        P.cell(R["cx"], 2, "FY2026＝公司指引；FY2027 起＝基本 ＋ 每增加模組 × 增加數")
        P.cell(R["tax"], 2, "FY2026＝H1 實績；FY2027 起＝MAX(0, 稅前) × 有效稅率（稅損抵減）")
        P.cell(R["nopat"], 2, "FY2026＝EBIT − 實際稅；其後＝EBIT − MAX(0,EBIT) × 有效稅率；股份獎酬不加回")
        P.cell(R["gate"], 2, "＝FCFF − 股利（同專案統一口徑）；不含借款增減")
        P.cell(R["gate2"], 2, "＝FCFF ＋ 淨財務費用（負）− 租賃本金 − 股利；較嚴口徑，只作參考，不進判定")
        for k in ("modg", "mktg", "gr", "gm", "opm", "tsm", "nim", "nig", "tsshr", "tsebshr"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "gate", "gate2", "ts_rec"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2025-11-30，明確期 FY2026–FY2032（期中慣例：FY2026 折現 0.5 年）；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；每股價值以便士計"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（£m）"; D["B4"] = "=px/100*sh_v"
    D["A5"] = "負債 D（借款＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=(rf+kd_sp)*(1-tax_eff)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2025-11-30）＝現金 − 借款 − 租賃 ＋ Ocado Retail 持股 × 計入比例"; D["B10"] = "=cash_v-debt_v-lease_v+inv_k*ocr_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px/100*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_v)*(rf+kd_sp)*(1-tax_eff))/((px/100*sh_v)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 13
    DY = list(range(2026, 2033))
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in DY]); b = rr + 2
        rows = ["EBIT（調整後營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加（含非現金營收）", "＋重組現金", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(DY):
            c = "BCDEFGH"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"=PL!{pc}{R['nopat']}"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"; D[f"{c}{b+5}"] = f"=PL!{pc}{R['rest']}"
            D[f"{c}{b+6}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+7}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+5})-{c}{b+6},9)"
            D[f"{c}{b+8}"] = j + 0.5; D[f"{c}{b+9}"] = f"=1/(1+wacc)^{c}{b+8}"; D[f"{c}{b+10}"] = f"={c}{b+6}*{c}{b+9}"
        t = b + 12
        items = [("明確期現值合計", f"=SUM(B{b+10}:H{b+10})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=H{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^7"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2025-11-30；含 Ocado Retail 持股）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（評價日即年度起點，無 stub）", 0),
                 ("− 尚待買回金額（無）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日，便士）", f"=MAX(0,B{t+8})/sh_v*100"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利，便士）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(H{b+1}>0,B{t+2}/H{b+1},\"N/M\")"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點，便士）", f"=MAX(0,(B{t}+H{b+6}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^7)+B{t+5}+B{t+6}+B{t+7})/sh_v*100*(1+ke)^t_tgt-dps_tgt"),
                 ("對照：DCF 情境價值不夾值（股權價值為負時照計；推到目標時點，便士）", f"=B{t+8}/sh_v*100*(1+ke)^t_tgt-dps_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 7, ncl=t + 15)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 64

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價（便士）：DCF（預設權重一半）＋ Comparable（分部 EV 加總：技術解決方案 FY2027 經常性營收 × 同業 EV ÷ 營收中位數 ＋ 物流 FY2027 EBITDA × EV ÷ EBITDA ＋ Ocado Retail 持股 − FY2027 年底淨負債）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    G = lambda s, k: f"PL!G{PR[s][k]}"; F_ = lambda s, k: f"PL!F{PR[s][k]}"
    r_dcf = vrow("DCF 情境價值推到目標時點（便士）", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_evts = vrow("Comparable 組成：技術解決方案 EV（FY2027 經常性營收 × 同業 EV ÷ 營收中位數，£m）", [f"={G(s,'ts_rec')}*ev_med" for s in SC], "同業倍數為近四季營收口徑，以 FY2027 代目標時點的近四季")
    r_evlg = vrow("Comparable 組成：物流 EV（FY2027 EBITDA × EV ÷ EBITDA，£m）", [f"={G(s,'eb_log')}*evm_log" for s in SC])
    r_ocr = vrow("Comparable 組成：Ocado Retail 持股（£m）", ["=inv_k*ocr_v"] * 3)
    r_nd = vrow("Comparable 組成：FY2027 年底淨負債（2025-11-30 淨負債 ＋ FY2026、FY2027 扣利息與租賃本金後現金流，£m；負＝負債）", [f"=cash_v-debt_v-lease_v+{F_(s,'gate2')}+{G(s,'gate2')}" for s in SC], "目標時點在 2027 年 12 月、營收用 FY2027，淨負債也取 FY2027 年底（前版停在 FY2026 年底，少扣 FY2027 一年的現金流出）")
    r_cu = vrow("Comparable（未調整）：分部 EV 加總 ÷ 股數（便士）", [f"=MAX(0,{L}{r_evts}+{L}{r_evlg}+{L}{r_ocr}+{L}{r_nd})/sh_v*100" for L in "BCD"], "取用年度 FY2027（約 2026-12～2027-11，年底與目標時點幾乎重合）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable，便士）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（便士）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（分部 EV 加總，情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 12 位平均；MarketScreener 2026-11-20）", "=cons_tp", "只作對照（Interested-party）")
    r_px = one("現價（In 頁 px，便士）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（£m；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})")
    V.cell(vr, 6, "同專案統一口徑：FCFF 扣股利（Ocado 不配息，等於 FCFF 合計）")
    vr += 1
    r_gate2 = vr; V.cell(vr, 1, "參考：扣利息與租賃本金後（FY2026–FY2030 FCFF ＋ 淨財務費用 − 租賃本金 − 股利合計，£m；情境 A／B／C；不進判定）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['gate2']}:J{PR[s]['gate2']})")
    V.cell(vr, 6, "較嚴口徑，只作參考：Ocado 淨負債大、利息與租賃支出重，此列為負表示 FCFF 不足以支付利息與租賃本金，須靠再融資")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級（便士）", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2025-11-30 → 目標時點 2027-11-20，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_mcap = one("市值（現價 × 股數，£m）", "=px/100*sh_v")
    r_evnow = one("現行 EV（市值 ＋ 2026-05-31 淨負債 970，£m）", f"=B{r_mcap}+nd_hy", "淨負債取自 In 頁 nd_hy（Quartr H1 2026 摘要，含租賃；Interested-party 二手）")
    r_impl = one("現價隱含技術解決方案 EV ÷ FY2026 指引營收（扣物流 EV 與 Ocado Retail 持股）", f"=(B{r_evnow}-{G('B','eb_log')}*evm_log-inv_k*ocr_v)/gd_ts", "只作對照；分母＝公司 FY2026 指引 £500m")
    r_evm = one("同業 EV ÷ 營收中位數（5 家，進 Comparable）", "=ev_med")
    r_rel = one("現價隱含倍數 ÷ 同業中位數", f"=B{r_impl}/B{r_evm}", "相對倍數；本模型未以此調整（rel_k＝1）")
    r_g1 = one("同業子群中位數（純展示）：高倍數（Symbotic、AutoStore）", "=MEDIAN(evs_sym,evs_auto)", "不進目標價")
    r_g2 = one("同業子群中位數（純展示）：系統整合與硬體（KION、大福、極智嘉）", "=MEDIAN(evs_kgx,evs_dfk,evs_geek)", "不進目標價")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_ts1 = one("實體 AI 分部（技術解決方案）占 FY2025 合併營收", "=h_ts_25/h_rev_25", "實績")
    r_ts2 = one("實體 AI 分部（技術解決方案）占 FY2027 合併營收（情境 B）", f"={G('B','tsshr')}")
    r_ts3 = one("實體 AI 分部（技術解決方案）占估值比重（Comparable 情境 B：技術 EV ÷（技術 EV ＋ 物流 EV ＋ Ocado Retail））", f"=C{r_evts}/(C{r_evts}+C{r_evlg}+C{r_ocr})",
                "DCF 腿：技術解決方案占情境 B FY2027 分部 EBITDA 見下一列")
    r_ts4 = one("技術解決方案占情境 B FY2027 分部 EBITDA", f"={G('B','tsebshr')}")
    r_ocrs = one("Ocado Retail 持股占加權目標價（每股，便士）", f"=inv_k*ocr_v/sh_v*100", "DCF 與 Comparable 兩法都加同一持股價值（第 10 節第 25 條：同一底層價值出現在兩法時揭露）")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_tvb, r_ts1, r_ts2, r_ts3, r_ts4): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps, r_evts, r_evlg, r_ocr, r_nd):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_mcap, r_evnow, r_ocrs): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 72; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, gate2=r_gate2, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, gj=r_gj, cons=r_cons, wk=r_wk, evts=r_evts, evlg=r_evlg, ocr=r_ocr, nd=r_nd,
              mcap=r_mcap, evnow=r_evnow, impl=r_impl, evm=r_evm, rel=r_rel, g1=r_g1, g2=r_g2, tvb=r_tvb, ts1=r_ts1, ts2=r_ts2, ts3=r_ts3, ts4=r_ts4, ocrs=r_ocrs)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司指引、市場共識、H1 實績對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 技術解決方案經常性營收", f"=PL!F{B_['ts_rec']}", "=gd_ts", "公司指引約 £500m（Interested-party；Quartr 摘要）"),
          ("FY2026 技術解決方案 EBITDA 率", f"=PL!F{B_['tsm']}", "=gd_tsm", "公司指引約 30%"),
          ("FY2026 物流營收", f"=PL!F{B_['seg_log']}", "=h_log_25*(1+gd_logg)", "公司指引 high mid-single-digit（取 6%）"),
          ("FY2026 資本支出", f"=PL!F{B_['cx']}", "=gd_cx", "公司指引約 £250m"),
          ("FY2026 合併營收（含補償）vs H1 實績 × 2 的粗估", f"=PL!F{B_['rev']}", "=hy_rev+hy_rev_ex", "粗估＝H1 含補償 ＋ H2 約等於 H1 不含補償（只看量級）"),
          ("FY2027 扣利息與租賃本金後現金流（情境 B）vs 公司「FY27 全年現金流轉正」", f"=PL!G{B_['gate2']}", 0, "公司說法為方向（≥0），不是金額；公司口徑含利息，故與參考列（扣利息與租賃本金）比；模型為負時表示基準假設比公司說法保守"),
          ("FY2027 EPS（模型 B，便士）vs 賣方共識", f"=PL!G{B_['eps']}", "未找到", "賣方逐年共識 EPS 未找到"),
          ("加權目標價 vs 賣方平均目標價（便士）", "=tp", "=cons_tp", "賣方 12 位平均（MarketScreener 2026-11-20；Interested-party）"),
          ("2026-05-31 淨負債：FY2025 淨負債 − H1 淨現金流入 vs 公司揭露", "=-(cash_v-debt_v-lease_v)-hy_ncf", "=nd_hy", "H1 淨負債 970 取自 Quartr 摘要（二手）；差額＝租賃與非現金變動（未查核）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置程式以 LibreOffice 批次重算每一案例）；結果為常數快照；目標價單位便士"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，便士）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，便士）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, (cs["dcf"] / sens["base"]["dcf"] - 1) if sens["base"]["dcf"] else 0); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整）。線 3 AS/RS 市場的情境 B 列不另設區間（線模型低／高已作情境 C／A）。租賃本金只進參考列（扣利息與租賃本金後，不進收支判定）與 Comparable 的 FY2026 年底淨負債。DCF 每股價值以零為下限；建置時三情境股權價值皆為正，夾值未觸及，故不另列不夾值案例（DCF 頁有對照列）。")
    SE.cell(sr + 2, 1, "adj_fy26、fin_lt、asc_fy26、asc_lt 不列：這四個鍵只進損益表的業外與每股盈餘（fin_lt 另進「扣利息與租賃本金後」參考列，不進收支判定），不進 FCFF 與 Comparable，對加權目標價結構上恆為 0（建置時整本重算變動為 0）。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 3 成品「下游取數」頁；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為多角化與合資說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = []
    for y in (2028, 2030, 2032):
        d = LV[f"WH_ASRS_MKT_{y}"]
        rec.append((f"AS/RS 市場 {y}（低／基準／高）", "3", f"{d['lo']:,.2f}／{d['base']:,.2f}／{d['hi']:,.2f}", "十億美元", "MarketsandMarkets 口徑",
                    f"{LW} 下游取數!C{d['row']}、D{d['row']}、E{d['row']}（代號 WH_ASRS_MKT_{y}）", "Derived", f"In mkt_y{y}_C／_B／_A → PL 模組數年增（FY2028 起）", "一致（照取，只用年增率；A＝高、C＝低）"))
    ap = LV["WH_ASRS_PAYBACK"]; ca = LV["WH_COST_ASRS"]; cm = LV["WH_COST_MANUAL"]; ash = LV["WH_AUTOSTORE_SHARE"]
    rec += [("AS/RS（立方格）回本期", "3", f"{ap['lo']:.1f}／{ap['base']:.2f}／{ap['hi']:.2f}", "年", "每埠＝每座倉；美國 2026", f"{LW} 下游取數!C{ap['row']}:E{ap['row']}（WH_ASRS_PAYBACK）", "Derived", "未進公式（rel_* 的依據：悲觀情境回本 20 年，對應零售商關站）", "一致（只作依據）"),
            ("每訂單行成本：AS/RS vs 人工", "3", f"{ca['base']:.3f} vs {cm['base']:.3f}", "美元／訂單行", "含資本回收與維運", f"{LW} 下游取數!D{ca['row']}、D{cm['row']}（WH_COST_ASRS、WH_COST_MANUAL）", "Derived", "未進公式（feeg_* 的依據：夥伴省下的人工成本是收費上限）", "一致（只作依據）"),
            ("AutoStore 占 AS/RS 市場 2026", "3", f"{ash['base']:.1%}", "比例", "出廠價口徑", f"{LW} 下游取數!D{ash['row']}（WH_AUTOSTORE_SHARE）", "Derived", "rel_* 說明（Ocado 份額未取得）", "一致"),
            ("Ocado 模組數相對 AS/RS 市場年增的差（rel_A／B／C）", "3", "0／−2／−4", "pt/年", "自設", "線 3 無個別廠商份額變數", "Assumed", "PL 模組數 FY2028 起", "自設（線模型無對應）：Ocado 是雜貨電商大型 CFC 的利基，Kroger 關站顯示大型倉經濟性受挑戰"),
            ("FY2027 模組數年增（mg_fy27_A／B／C）", "3", "+8%／+4%／−3%", "%", "自設", "線 3 2026→2028 市場年增約 8%", "Assumed", "PL 模組數 FY2027", "不一致（自設）：FY2027 由已知夥伴上線時點決定（Asda FY27、nemlig 2028），不跟市場"),
            ("AS/RS 市場口徑 vs Ocado 營收口徑", "3", "市場為系統銷售額；Ocado 為技術服務費（按模組收費）", "—", "—", "—", "—", "只取年增率", "口徑不同：不以份額 × 市場推營收")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化與合資說明（補充工作單第 5 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 分部（技術解決方案）占 FY2025 合併營收"); RE.cell(m, 3, f"=Val!B{r_ts1}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Hist 頁"); RE.cell(m, 9, "561.2 ÷ 1,361.5；其餘為物流（主要服務 Ocado Retail）"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部（技術解決方案）占 FY2027 合併營收（情境 B）"); RE.cell(m, 3, f"=Val!B{r_ts2}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "PL 頁"); RE.cell(m, 9, "FY2026 含一次性關閉補償，不用作比重"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部（技術解決方案）占估值比重（Comparable 情境 B 的資產價值）"); RE.cell(m, 3, f"=Val!B{r_ts3}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "技術 EV ÷（技術 EV ＋ 物流 EV ＋ Ocado Retail 持股）；淨負債不分攤"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "技術解決方案占情境 B FY2027 分部 EBITDA（DCF 腿的比重代理）"); RE.cell(m, 3, f"=Val!B{r_ts4}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "物流 EBITDA 率約 5%，價值主要在技術解決方案"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定"); RE.cell(m, 3, '="技術解決方案（實體 AI）：占情境 B FY2027 分部 EBITDA "&TEXT(Val!B' + str(r_ts4) + ',"0%")&"；Ocado Retail 持股約每股 "&TEXT(Val!B' + str(r_ocrs) + ',"0")&" 便士"')
    RE.cell(m, 9, "評等由技術解決方案的模組數成長、EBITDA 率與同業 EV ÷ 營收倍數決定；Ocado Retail（合資，權益法）以持股價值加入，不併入營收"); m += 1
    RE.cell(m, 1, "合資會計：Ocado Retail 自 2025-04-07 起為關聯企業（權益法，持股 50%），不併入營收；損益只以「關聯企業損益」進業外；物流營收主要來自對 Ocado Retail 的服務（關係人交易）")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("北美夥伴（Kroger、Sobeys）再關站或終止合約", "部分（mg_fy27_C、rel_C）", "Kroger 已關 3 座、Sobeys 1 座；補償款屬一次性", "夥伴公告、公司平均在線模組數"),
             ("新夥伴（Asda、nemlig、Coles 店內系統）上線延後", "是（mg_fy27、rel）", "情境 C：FY2027 模組數 −3%", "公司 CFC 上線公告、法說"),
             ("成本節省（£150m）未達成", "是（tsm_fy27、tsst）", "情境 C：FY2027 EBITDA 率 38%", "技術解決方案半年 EBITDA 率"),
             ("再融資與利率：2030 年 11% 票據、可轉債到期", "部分（fin_lt、kd_sp）", "總借款 £1.44bn（2026-05-31）；公司目標降到 £700–800m", "債券殖利率、RCF 槓桿條款（RCF 至 2027-08）"),
             ("Ocado Retail 價值與 M&S 關係（含或有對價爭議）", "部分（inv_k 0.6–1.4）", "或有對價金額與爭議結果未取得", "Ocado Retail 季報、M&S 公告"),
             ("單一大客戶：物流營收幾乎全部來自 Ocado Retail（關係人）", "否", "物流 EBITDA 率約 5%，對估值影響小", "Ocado Retail 訂單量"),
             ("可轉債轉股稀釋", "否", "轉換價未取得；以債務本金計", "可轉債條款、股價"),
             ("創辦人執行長交棒（2028 財年起）", "否", "不可量化", "董事會公告"),
             ("技術授權模式被 AutoStore、AMR 方案替代", "部分（rel）", "份額差 −2 至 −4pt", "新簽夥伴數、競爭對手得標")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([FY25, AR25, H126, QH1, SAI, SAS, MSC, HLC, GILT, YCL, LW + "（下游取數）", GKR + "（In 頁同業 EV ÷ 營收）",
                            "physical_ai/autostore、physical_ai/kion 模型 In 頁 beta 說明（同業 β）", "physical_ai/map/profiles/OCDO.md（公司檔案；背景，數字未作依據）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"Ocado Group（OCDO.L）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-11-30（最新財報 H1 FY26，2026-07-16；年報 FY2025，2026-03-05）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0.0")&" 便士）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")&"；價格單位：便士（GBp）"'
    RD["A3"] = "命題：Ocado 的股價由技術解決方案（把機器人倉庫 CFC 與電商軟體授權給各國雜貨零售商、按在線模組收費）能否在北美夥伴關站後重新成長、並在 £150m 成本節省後把 EBITDA 率拉高到足以支付資本支出與利息決定；物流（服務 Ocado Retail）利潤薄，Ocado Retail 50% 持股以價值另加"
    RD["A4"] = (f'="在 FY2027 模組數情境 B 年增 "&TEXT(mg_fy27_B,"0%")&"、其後落後線 3 AS/RS 市場 "&TEXT(-rel_B*100,"0")&" 個百分點、FY2027 技術解決方案 EBITDA 率 "&TEXT(tsm_fy27_B,"0%")&"、同業 EV ÷ 營收中位數 "&TEXT(ev_med,"0.00")&" 倍、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 便士（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬英鎊；參考：再扣利息與租賃本金後 "&TEXT(Val!C{r_gate2},"#,##0")&"，不進判定）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 便士。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"；現價隱含技術解決方案 EV ÷ 營收 "&TEXT(Val!B{r_impl},"0.0")&" 倍、同業中位數 "&TEXT(Val!B{r_evm},"0.0")&" 倍（相對 "&TEXT(Val!B{r_rel},"0.0")&"）"'
    RD["A6"] = "失效條件（可觀察）：FY2027 平均在線模組數年增超過 10%（新夥伴上線快於基準）；技術解決方案半年 EBITDA 率超過 50%；新簽北美或亞洲大型夥伴；同業（AutoStore、Symbotic）EV ÷ 營收維持 7 倍以上且市場以同一倍數評價 Ocado"
    RD["A7"] = (f'="多角化與合資：實體 AI 分部（技術解決方案）占 FY2025 合併營收 "&TEXT(Val!B{r_ts1},"0.0%")&"、占情境 B FY2027 營收 "&TEXT(Val!B{r_ts2},"0.0%")&"、占估值約 "&TEXT(Val!B{r_ts3},"0%")&"（Comparable 資產價值口徑）、占 FY2027 分部 EBITDA "&TEXT(Val!B{r_ts4},"0%")&"；物流（服務 Ocado Retail）利潤率約 5%；Ocado Retail 50% 持股為關聯企業（權益法），不併入營收，估值以持股價值每股約 "&TEXT(Val!B{r_ocrs},"0")&" 便士另加。評等主要由技術解決方案決定。範圍：全公司兩個報告分部；Comparable 用分部 EV 加總（FY2027 仍虧損，P/E 不適用）；不讀算力線模型。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：技術解決方案能否在關站後恢復成長並支撐現價？答：情境 B 平均在線模組數由 FY2026 "&TEXT(PL!F{B_["mod"]},"0")&" 個到 FY2032 "&TEXT(PL!L{B_["mod"]},"0")&" 個，技術解決方案經常性營收 FY2032 "&TEXT(PL!L{B_["ts_rec"]},"#,##0")&" 百萬英鎊；現價隱含技術解決方案 EV ÷ 營收 "&TEXT(Val!B{r_impl},"0.0")&" 倍，高於同業中位數 "&TEXT(ev_med,"0.0")&" 倍（模型輸出，非獨立證據）。問：現金流何時轉正？答：情境 B 扣利息與租賃本金後現金流 FY2027 "&TEXT(PL!G{B_["gate2"]},"#,##0")&"、FY2028 "&TEXT(PL!H{B_["gate2"]},"#,##0")&" 百萬英鎊（公司稱 FY2027 全年轉正）；收支關卡口徑（FCFF 扣股利）FY2027 "&TEXT(PL!G{B_["gate"]},"#,##0")&"、FY2028 "&TEXT(PL!H{B_["gate"]},"#,##0")&" 百萬英鎊。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_ocado")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 20):
        chunk = srcs[i:i + 20]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_ocado"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
        ncl = sum(w[s] * wb["DCF"][f"B{DR[s]['ncl']}"].value for s in SC)
        d["ncl_dcf"] = ncl; d["ncl_tp"] = wd * ncl + (1 - wd) * d["cmp"]
        d["ncl_c"] = wb["DCF"][f"B{DR['C']['ncl']}"].value
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="ocado_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

CASES = [  # (鍵, 驅動白話)
    ("g_anc", "FY2026 實績相對指引"), ("mod_fy26", "FY2026 平均在線模組數"), ("mg_fy27_B", "FY2027 模組數年增（情境 B）"), ("rel_B", "模組數年增相對市場的差（情境 B）"),
    ("feeg_B", "每模組營收年增（情境 B）"), ("tsm_fy27_B", "FY2027 技術解決方案 EBITDA 率（情境 B）"), ("tsst_B", "技術 EBITDA 率每年增加（情境 B）"), ("nc_ts", "技術營收非現金比例"),
    ("logg_B", "物流營收年增（情境 B）"), ("logm", "物流 EBITDA 率"), ("da_fy26", "FY2026 折舊攤銷"), ("da_k", "折舊收斂速度"), ("cx_maint", "基本資本支出"), ("cx_mod", "每增加模組資本支出"),
    ("rest_cash", "FY2026 重組現金"), ("fin_fy26", "FY2026 淨財務費用"), ("tax_fy26", "FY2026 所得稅"), ("tax_eff", "有效稅率"), ("lease_pay", "租賃本金支付"), ("fc_wc", "營運資金 ÷ 營收增量"),
    ("inv_k", "Ocado Retail 持股計入比例"), ("beta", "β"), ("erp", "股權風險溢酬"), ("kd_sp", "負債成本利差"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"),
    ("wacc_adj", "WACC 調整"), ("w_dcf", "DCF 權重"), ("ev_med", "同業 EV ÷ 營收中位數（子群）"), ("evm_log", "物流 EV ÷ EBITDA")]
BETA_B = statistics.median([0.67 * 2.34 + 0.33, statistics.median([0.67 * 1.98 + 0.33, 0.67 * 2.05 + 0.33])])
FXD = {"ev_med": (EV_LO, EV_MED, EV_HI), "beta": (BETA_B - 0.3, BETA_B, BETA_B + 0.3), "adj_fy26": (-90.0, -52.9, None), "tax_fy26": (None, 49.8, 70.0),
       "fin_fy26": (-130.0, 2 * (70 - (432.0 - 308.7 + 5.9)), -105.0)}


def solve_batch(key, lo, hi, targets):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 7 點細格點精修一次。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 11))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 5)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(5)]
        j = next(i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def scan_formulas(path):
    """補充 7：跨頁範圍不得寫成「工作表!X1:工作表X2」；掃描存檔後的公式。"""
    wb = openpyxl.load_workbook(path)
    pat = re.compile(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\b")
    return [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=") and pat.search(c.value)]


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        lo_b_hi = FXD.get(k)
        for side in ("lo", "hi"):
            v = (lo_b_hi[0] if side == "lo" else lo_b_hi[2]) if lo_b_hi else in_val(k, side)
            if v is None or isinstance(v, str): continue
            b_ = lo_b_hi[1] if lo_b_hi else in_val(k, "base")
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    upn = base["ncl_tp"] / (base["tp"] / (1 + base["up"])) - 1
    if abs(base["ncl_tp"] - base["tp"]) > 1e-6: cases.append(dict(drv="DCF 不夾值（股權價值為負的情境照計負值）", set="DCF 頁不夾值列", key="dcf_noclamp", tp=base["ncl_tp"], dcf=base["ncl_dcf"], cmp=base["cmp"], up=upn, rt=rating(upn)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 1), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("rel_B", -0.02, -0.06, 0.30, "情境 B 的 FY2028 起模組數年增相對 AS/RS 市場的差（每年；其他不變，整本重算；情境 A／C 不動）"),
                                    ("tsm_fy27_B", 0.45, 0.20, 1.20, "情境 B 的 FY2027 技術解決方案 EBITDA 率（其後每年 +1pt；情境 A／C 不動；超過 100% 為數學解，不是可行值）"),
                                    ("ev_med", EV_MED, 0.0, 20.0, "同業 EV ÷ 營收中位數（Comparable；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="ocadof_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    badf = scan_formulas(OUT)
    print(f"跨頁範圍公式掃描：不合規 {len(badf)} 個", badf[:5]); assert not badf, badf
    # 收支關卡＝PL 頁情境 FY2026–FY2030 五格相加
    V = wbv["Val"]; P = wbv["PL"]
    for j, s in enumerate(SC):
        g = V.cell(VR["gate"], 2 + j).value; ssum = sum(P[f"{c}{PR[s]['gate']}"].value for c in "FGHIJ")
        print(f"收支關卡 {s}：{g:.6f} vs PL 五格 {ssum:.6f}"); assert abs(g - ssum) < 1e-6
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names))
    json.dump(dict(company="ocado", ticker="OCDO.L", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025（截至 2025-11-30）", value=v, unit="£m", source=FY25)
                                      for n, l, v in (("Technology Solutions", "營收：技術解決方案（報告分部）", 561.2), ("Ocado Logistics", "營收：物流（報告分部）", 800.3))],
                   sublines=[dict(parent="Technology Solutions", labels=["技術解決方案：經常性營收（命題模組）", "技術解決方案：關閉補償營收（一次性）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：技術解決方案子列合計 − 分部（應為 0）"],
                   note="官方報告分部兩個（Technology Solutions、Ocado Logistics）；Ocado Retail 自 2025-04-07 起為關聯企業（權益法），不是營收分部。FY2025 分部值為公司 pro forma 列示，合計 1,361.5＝公司口徑合併營收（資料商法定口徑 1,382，差額未查核）。FY2023 分部未取得。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    HS_ = wb["Hist"]; hv = lambda lab: HS_['D' + str([r for r in range(1, HS_.max_row + 1) if HS_['A' + str(r)].value == lab][0])].value
    rev_st, pbt_st = hv("參考：FY2025 法定口徑營收（£m）"), hv("參考：FY2025 法定口徑稅前虧損（£m；負＝虧損）")
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['cu'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.1f} | {g(chr(66+i)+str(VR['gate2'])):,.1f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f0(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    YS = range(2023, 2033)
    _i, _h, _l = g(f"B{VR['impl']}"), g(f"B{VR['g1']}"), g(f"B{VR['g2']}")
    pos, pos2 = ("介於", "之間") if _l < _i < _h else (("高於", "") if _i >= _h else ("低於", ""))
    peers = "、".join(f"{lab.split('（')[0]} {PV[gk][0]:.2f}" for _k, gk, lab, _g in PEERS)
    txt = f"""# physical_ai/ocado — Ocado Group（OCDO.L）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

倫敦證券交易所上市；IFRS；會計年度約在 11 月底結束（FY2025＝截至 2025-11-30）。**價格單位：收盤檔 OCDO.L 報價為便士（GBp），本模型的股價、每股價值、目標價、EPS 全部以便士表示；金額以百萬英鎊（£m）表示。** 所屬線：線 3 倉儲物流自動化（`physical_ai/lines/warehouse/`）。本 README 的數字由 `build_ocado.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 多角化與合資（先讀）
{RD['A7'].value}

- 技術解決方案占營收：FY2025 實績 {g(f"B{VR['ts1']}")*100:.1f}%（561.2 ÷ 1,361.5 百萬英鎊）；FY2026 含一次性關閉補償 353，不用作比重。
- 技術解決方案占估值：Comparable 情境 B 資產價值口徑約 {g(f"B{VR['ts3']}")*100:.0f}%（技術 EV ÷（技術 EV＋物流 EV＋Ocado Retail 持股））；占情境 B FY2027 分部 EBITDA {g(f"B{VR['ts4']}")*100:.0f}%。
- Ocado Retail：自 2025-04-07 起為關聯企業（權益法，50%），以轉換日公允價值 750 百萬英鎊 × 計入比例 {inv('inv_k'):.1f} 加在 DCF 與 Comparable 的權益橋（每股約 {g(f"B{VR['ocrs']}"):.0f} 便士，兩法同一底層價值）；物流營收主要來自對 Ocado Retail 的服務。

## 本版沒有做的部分與未取得資料（先讀）
- **未取得**：H1 FY26 完整資產負債表與現金流量表（只取得現金 765、借款 1,438、淨負債 970，後兩者為二手摘要）、FY2024–25 資本支出實績、可轉債與各檔票據的金額與轉換價、遞延收入轉列金額、Ocado Retail 年底帳面值與 M&S 或有對價爭議結果、每模組資本支出、FY2023 公司口徑細項、賣方逐年共識 EPS（未找到）。
- Hist 頁 FY2025 欄為公司備考口徑（pro forma；列名已標明）；法定口徑營收 {rev_st/100:.1f} 億英鎊、稅前虧損 {-pbt_st/100:.3f} 億英鎊（Hist 頁參考列，不進模型推估）。
- 評價日用 2025-11-30（最近一份完整年報），FY2026 全年（含 2026-01～02 收到的關閉補償 279 百萬英鎊現金）放在明確期第一年。
- 損益表口徑：Ocado 管理口徑不列毛利；標準損益表的「毛利」列放調整後 EBITDA、「營業費用」列放折舊攤銷減損，「營業成本」＝營收 − 調整後 EBITDA（公司 Group operating costs，FY2025 1,183.5 相符）。
- 股數 832.86 百萬股取自資料商（2026-10-23）；股份獎酬稀釋與可轉債轉股未計。
- Comparable：Ocado FY2027 仍虧損，P/E 不適用，改用分部 EV 加總；同業 EV ÷ 近四季營收取自本專案極智嘉模型 In 頁（同一收盤日、同一資料商口徑；{peers}），**取用年度 FY2027**；少於 8 家不做迴歸。物流 EV ÷ EBITDA 6 倍為 Assumed（未取得同業）。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。跨頁範圍公式掃描（`:(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\\$?\\d+\\b`）：0 個。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價 {inv('px'):.1f} 便士、市值約 {g(f"B{VR['mcap']}"):,.0f} 百萬英鎊；扣掉物流與 Ocado Retail 持股後，現價隱含技術解決方案 EV 約為 FY2026 指引營收的 {g(f"B{VR['impl']}"):.1f} 倍，{pos}高倍數同業（Symbotic、AutoStore 中位數 {g(f"B{VR['g1']}"):.1f} 倍）與系統整合與硬體同業（{g(f"B{VR['g2']}"):.1f} 倍）{pos2}。**結論主要建立在 Assumed 與 Derived 輸入上**：模組數成長（FY2027 與相對市場的差）、FY2027 技術解決方案 EBITDA 率、資本支出結構與同業倍數；公司指引（Interested-party）只錨定 FY2026。

## 估值（評價日 2025-11-30；目標時點 2027-11-20；便士）
| 情境 | DCF（推到目標時點） | Comparable（分部 EV 加總） | 情境目標價 | 收支關卡（FY2026–30 FCFF 扣股利，£m） | 參考：再扣利息與租賃本金後（£m，不進判定） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{tp:,.0f} 便士**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {inv('px'):,.1f} 便士（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{rt0}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B FCFF 扣股利 {g(f"C{VR['gate']}"):,.1f} 百萬英鎊）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 收支關卡口徑：與同專案其他模型相同，用 FY2026–30 FCFF 扣股利（Ocado 不配息，等於 FCFF 合計）；情境 A／B／C {g(f"B{VR['gate']}"):,.1f}／{g(f"C{VR['gate']}"):,.1f}／{g(f"D{VR['gate']}"):,.1f} 百萬英鎊，判定 {g(f"B{VR['gj']}")}。較嚴口徑「再扣淨財務費用與租賃本金」保留在 Val 頁參考列（情境 A／B／C {g(f"B{VR['gate2']}"):,.1f}／{g(f"C{VR['gate2']}"):,.1f}／{g(f"D{VR['gate2']}"):,.1f}），不進判定；兩者差額（情境 B {g(f"C{VR['gate']}")-g(f"C{VR['gate2']}"):,.1f}）是五年淨利息與租賃本金，參考列為負表示營運現金流足以支付資本支出，但支付利息與租賃本金仍須靠既有現金或再融資。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（技術解決方案 FY2027 經常性營收 × 同業 EV ÷ 營收中位數 {inv('ev_med'):.2f} 倍 ＋ 物流 FY2027 EBITDA × {inv('evm_log'):.0f} 倍 ＋ Ocado Retail 持股 − FY2027 年底淨負債）。同業倍數是近四季口徑，目標時點的近四季約等於 FY2027，所以乘 FY2027 不必改；淨負債由前版的 FY2026 年底改到 FY2027 年底。相對倍數係數 1.00（未調整）。
- 賣方平均目標價 {inv('cons_tp'):.1f} 便士（12 位，MarketScreener 2026-11-20；只作對照）。DCF 終值占企業價值（情境 B）{g(f"B{VR['tvb']}")*100:.0f}%。

## 營收與標準損益（情境 B，£m；EPS 便士；FY2023–25 實績、FY2026 指引＋H1 實績、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 平均在線模組數 | {yr('B','mod','{:,.0f}')} |
| 技術解決方案經常性營收（命題模組） | {yr('B','ts_rec')} |
| 關閉補償營收（一次性） | {yr('B','ts_cls')} |
| 技術解決方案（分部） | {yr('B','seg_ts')} |
| 物流（分部） | {yr('B','seg_log')} |
| 營收（合併） | {yr('B','rev')} |
| 調整後 EBITDA | {yr('B','gp')} |
| 營業利益（調整後 EBIT） | {yr('B','op')} |
| 稅後淨利 | {yr('B','ni')} |
| EPS（便士） | {yr('B','eps','{:,.1f}')} |
| 收支關卡現金流（FCFF 扣股利） | {yr('B','gate')} |
| 參考：扣利息與租賃本金後 | {yr('B','gate2')} |

- FY2023 只取得資料商口徑營收、EBITDA 與折舊（列為「—」者未取得）；FY2025 淨利含 Ocado Retail 公允價值利益 782.6。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 技術解決方案（命題模組）＝平均在線模組數 × 每模組營收。FY2026：模組 115（H1 平均）、營收 £500m（公司指引）、EBITDA 率 30%（指引）＋關閉補償 353（EBITDA 351、現金 279）。
- 模組數年增（A／B／C）：FY2027 +8%／+4%／−3%；FY2028 起＝線 3 AS/RS 市場年增（高／基準／低）＋份額差 0／−2／−4 個百分點。每模組營收年增 3%／2%／0%。
- 技術解決方案 EBITDA 率：FY2027 50%／45%／38%，其後每年 +1.5／+1／0 個百分點。物流營收年增 7%／5%／3%、EBITDA 率 5%。
- 資本支出 FY2026 250（指引），其後＝基本 170 ＋ 每增加模組 8；折舊每年向資本支出收斂 25%。淨財務費用 FY2027 起 −85；有效稅率 5%（稅損）。
- 折現：rf {inv('rf')*100:.2f}%（英國 10 年期，逾期）、β {inv('beta'):.3f}、ERP 5%、kd＝rf＋4pt、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):.2f} 百萬股。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 模組數成長（mg_fy27、rel） | 公司半年報平均在線模組數、新 CFC 上線公告（Asda、nemlig、Coles） |
| 技術解決方案 EBITDA 率（tsm_fy27、tsst） | 半年報技術解決方案 EBITDA 率；£150m 成本節省進度 |
| 同業倍數（ev_med） | AutoStore、Symbotic 等 EV ÷ 營收；Ocado 新簽夥伴是否被市場以授權商倍數評價 |
| 資本支出（cx_maint、cx_mod） | 年報資本支出、每座 CFC 投資與夥伴預付費 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 3：AS/RS 市場 2028、2030、2032 低／基準／高（下游取數代號 `WH_ASRS_MKT_<年>`）→ In `mkt_y<年>_C／_B／_A`，照取，只用年增率推 FY2028 起的模組數成長。
- 與線模型不一致的自設值：(1) `rel`（份額差 0／−2／−4 個百分點）——線模型無個別廠商份額；(2) `mg_fy27`（FY2027 +8%／+4%／−3%）——FY2027 由已知夥伴上線時點決定，不跟市場年增。
- 只作依據、未進公式：AS/RS 回本期（`WH_ASRS_PAYBACK`）、每訂單行成本（`WH_COST_ASRS`、`WH_COST_MANUAL`）、AutoStore 份額（`WH_AUTOSTORE_SHARE`）。AS/RS 市場是系統銷售額口徑，Ocado 營收是按模組收的技術服務費，口徑不同，不以份額 × 市場推營收。

## 檔案
- `build_ocado.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/ocado`、`python3 tools/company_html/check_company_html.py physical_ai/ocado`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 版本紀錄
- v0.2（2026-12-24）：Comparable 的淨負債由 FY2026 年底改為 FY2027 年底，與營收、目標時點同一年度；加權目標價 {tp:,.1f} 便士、上檔 {pc(up)}、估值評等 {rt0}、投資建議 {g(f"B{VR['rec']}")}。離「放空」界線 {abs(up+0.5)*100:.1f} 個百分點，級數不穩、方向（遠低於現價）穩。
- v0.1（2026-11-29）：初版；同一收盤價（2026-12-23，298.4 便士）下加權目標價 139 便士、上檔 -53.4%、強力放空。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if "--quick" in sys.argv:
        r = run_cases([("base", {})]); print(r); sys.exit(0)
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
