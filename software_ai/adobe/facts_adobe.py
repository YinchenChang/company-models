# Adobe（ADBE）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔是 data/facts_adobe.csv、data/research_adobe.md 與 xlsx Sources 頁的單一來源（改數字只改這裡；Hist 頁數字在 ad_inputs.py，本檔由它展開）。
# 金額單位：百萬美元（US$M）。會計年度：11 月最後一個週五（FY2026＝2025-11-29 至 2026-11-27）。擷取日 2026-11-29。
# 用法：python3 software_ai/adobe/facts_adobe.py   → 寫 data/facts_adobe.csv
import csv
import os

import ad_inputs as AI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-11-29"   # 研究包資料的擷取日（G14 的市場輸入列另標 2026-12-03）
V, I, A, AS, D = "Verified", "Interested-party", "Analogy", "Assumed", "Derived"
INC_CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
INC_SELL = "賣方預估與目標價；賣方有評等與投行業務關係"
INC_MKT = "資料商頁面，單一來源或未標示日期／口徑"
S = "https://www.sec.gov/Archives/edgar/data/0000796343/"
# 鍵：(網址, 文件說明, 標記, 用途)
SRC = {
    "K25": ("https://www.sec.gov/Archives/edgar/data/796343/000079634326000003/adbe-20251128.htm", "Adobe 10-K FY2025（會計年度結束 2025-11-28）", V, "FY2023–FY2025 財報、客群、分部、員工"),
    "Q3Q": ("https://www.adobe.com/cc-shared/assets/investor-relations/pdfs/adbe-10q-q326-final.pdf", "Adobe 10-Q Q3 FY2026（季末 2026-08-28）", V, "9M26、Q3、資產負債表、債務、股數、RSU、減損、成本科目"),
    "PR_Q3": (S + "000079634326000147/adbeex991q326.htm", "8-K 附件 99.1：Q3 FY2026 新聞稿（2026-09-10）", V, "Q3 與指引、非 GAAP 調節、AI-first ARR（公司說法）"),
    "PR_Q4": ("https://www.sec.gov/Archives/edgar/data/796343/000079634326000177/adbeex991q426.htm", "8-K 附件 99.1：Q4 FY2026 新聞稿與 FY2027 目標（2026-12-09）", V, "Q4 與 FY2026 實績、新三分類（Creativity／Productivity／CXO）、FY2027 目標、非 GAAP 調節"),
    "CALL4": ("https://ppc.land/adobes-recurring-revenue-growth-to-slow-to-3-as-ai-reroutes-its-buyers/", "PPC Land：Adobe Q4 FY2026 法說摘要（第二來源，轉述法說；2026-12-16 讀取）", I, "AI-first 營收 FY2027 目標、ARR 未達原因、調價"),
    "EDG4": ("https://data.sec.gov/submissions/CIK0000796343.json", "SEC EDGAR 申報清單（Adobe；2026-12-17 讀取）", V, "季度實績查核：2026-12-09 8-K（Item 2.02，Q4 FY2026）；10-K 尚未申報"),
    "PR_Q2": (S + "000079634326000109/adbeex991q226.htm", "8-K 附件 99.1：Q2 FY2026 新聞稿（2026-06-11）", V, "Q2 與 Total ARR 含 Semrush"),
    "FFX": ("https://www.adobe.com/products/firefly/plans.html", "Adobe Firefly 方案頁", V, "Firefly 點數與價格"),
    "NASD": ("https://www.nasdaq.com/articles/adobe-q3-earnings-call-highlights", "Nasdaq：Adobe Q3 FY2026 法說摘要（第二來源，轉述法說）", I, "AI-first ARR、免費增值、調價遞延"),
    "SECAPI": ("https://sec-api.io/insights/adobe-adbe-q3-fy2026-earnings-analysis-arr-buybacks-ceo-transition-valuation-against-peers-and-scenarios-to-fy2029", "sec-api.io：Adobe Q3 FY2026 分析（2026-10-10；第二來源）", I, "多空論點、領導層異動"),
    "TE": ("https://tradingeconomics.com/adbe:us", "Trading Economics ADBE 頁（WebFetch，2026-11-29 讀取）", A, "現價敘述句、同業價格"),
    "FOX": ("https://www.foxbusiness.com/quote?stockTicker=ADBE", "Fox Business ADBE 報價頁（頁面標示 Nov 27, 2026, 1:00 PM EDT，Closed Market）", A, "收盤價、β"),
    "SAQ": ("https://stockanalysis.com/stocks/adbe/", "StockAnalysis ADBE 報價頁（At close: Nov 27, 2026；2026-11-30 讀取）", A, "收盤價第二來源（同值 234.79；前一收盤 232.83；β 1.38）"),
    "YF": ("https://finance.yahoo.com/quote/ADBE/key-statistics/", "Yahoo Finance ADBE 統計頁（無日期）", A, "β（5 年月報酬）"),
    "SAF": ("https://stockanalysis.com/stocks/adbe/forecast/", "StockAnalysis ADBE forecast（S&P Global；頁面 2026-10-13）", I, "賣方共識與目標價"),
    "FRED": ("https://fred.stlouisfed.org/series/DGS10", "FRED DGS10（美國 10 年期公債；批次統一值 software_ai/data/batch2_market_params.json，2026-11-25）", V, "rf"),
    "RM": ("software_ai/data/relmult_hist/out/adobe.json", "相對倍數歷史工具輸出（relmult_hist.py；窗口 2021-12-31 至 2026-09-30）", D, "rel_mult 與兩讀數"),
    "PSD": ("software_ai/data/relmult_hist/peer_ps.d/20261127/adobe.csv", "同業現價 P/S 檔（v0.1 用；價格日 2026-11-27；Trading Economics 價格、資料庫與 StockAnalysis TTM）", D, "v0.1 ps_peer"),
    "PX14": (f"software_ai/data/px/closes_{AI.PXD}.csv", "全批統一收盤價檔（Yahoo Finance 日線，未還原股利；經 software_ai/data/tools/px.py 讀取；工作單 G14）", V, "px"),
    "RF14": (f"software_ai/data/market_params_{AI.PXD}.json", "全批統一無風險利率檔（rf.US；工作單 G14）", V, "rf"),
    "PS14": (f"software_ai/data/relmult_hist/out/{AI.PPF}", "同業現價 P/S 檔（價格日 2026-12-02；股數與 TTM 營收見 data/px/peer_fundamentals_20261202.csv；工作單 G14）", D, "ps_peer"),
    "EDG": ("https://data.sec.gov/submissions/CIK0000796343.json", "SEC EDGAR 申報清單（Adobe；2026-12-03 讀取）", V, "季度實績查核（G14）：最近 10-Q 為 2026-09-22 申報（期末 2026-08-28），之後無新季報／財報 8-K"),
    "SA_ADSK": ("https://stockanalysis.com/stocks/adsk/financials/ratios/?p=quarterly", "StockAnalysis ADSK ratios（季；寫入 raw/ADSK.txt）", A, "ADSK P/S 歷史"),
}
F = []   # 事實列


def f(metric, val, unit, period, basis, key, loc, tag, inc="", asof=ASOF):
    url, doc = SRC[key][0], SRC[key][1]
    if tag == I and not inc:
        inc = INC_CO
    F.append([metric, val, unit, period, basis, f"{url}｜{doc}｜{loc}", asof, tag, inc if tag == I else ""])


# ---------------- Hist 頁數字展開（來源依欄）----------------
COLSRC = {"C": ("K25", "合併損益表／現金流量表（FY2023 為 10-K FY2025 比較欄）"), "D": ("K25", "同上（FY2024 比較欄）"), "E": ("K25", "同上（FY2025）"),
          "F": ("Q3Q", "合併損益表（9M25 比較欄）"), "G": ("Q3Q", "合併損益表（9M26）"), "H": ("K25", "FY2025 減 9M25（Q4 FY2025 推算；Q4 新聞稿未保存網址）"),
          "I": ("PR_Q4", "FY2026＝9M26＋Q4 FY2026（Derived；與新聞稿全年欄核對）"), "J": ("PR_Q2", "Q1 FY2026：新聞稿未保存網址；與 10-Q 9M26 減 Q2 減 Q3 一致（Derived 核對）"),
          "K": ("PR_Q2", "Q2 FY2026 新聞稿"), "L": ("PR_Q3", "Q3 FY2026 新聞稿／10-Q"), "M": ("PR_Q4", "Q4 FY2026 新聞稿（兩客群訂閱營收為新聞稿 4.70B／1.95B，四捨五入到 1,000 萬美元；其他訂閱＝訂閱合計 − 兩客群）")}
PER = dict(zip(AI.HCOLS, AI.HLAB))
for key, lab, vals, tag in AI.HIST:
    unit = "US$" if key in ("eps", "ngeps") else ("百萬股" if key == "dsh" else "人" if key == "emp" else "US$M")
    for c, v in zip(AI.HCOLS, vals):
        if v is None or isinstance(v, str):
            continue
        sk, loc = COLSRC[c]
        t = tag
        if key in ("ngcogs", "ngopx", "amcogs", "oneoff", "amort"):
            t = D
        if c in ("H", "J") and t == V:
            t = D if c == "H" else V
        basis = "GAAP" if t in (V, D) and key not in ("ngoi", "ngeps") else "公司非 GAAP 口徑" if key in ("ngoi", "ngeps") else "公司自訂指標"
        if key in ("cashinv", "rpo", "emp", "seg_dm", "seg_dx", "seg_pa", "cmp", "bpc", "osub", "sub", "prod", "svc", "rev"):
            basis = "GAAP" if key in ("rev", "sub", "prod", "svc") else "公司揭露口徑"
        if key == "arr":
            basis = "公司自訂指標（Total Adobe ARR）"
        per = PER[c] if c not in ("C", "D", "E") else {"C": "FY2023", "D": "FY2024", "E": "FY2025"}[c]
        f(lab, v, unit, per, basis, sk, loc, t)

# ---------------- 其他事實 ----------------
f("單一應報導分部（FY2026 起）", "Adobe 自 2026 年第一季起只有一個應報導分部；FY2025 10-K 仍列 Digital Media／Digital Experience／Publishing and Advertising 三分部", "文字", "FY2026", "10-K FY2025 Item 1；10-Q Note 15", "Q3Q", "Note 15", V)
f("ARR：Total Adobe ARR（Q3 FY2026）", 27500, "US$M", "2026-08-28", "公司自訂指標；年增 11.2%（含 Semrush）", "PR_Q3", "Key metrics", I)
f("ARR：Total Adobe ARR 含 Semrush", "約 480 百萬美元 Semrush ARR 含於 27.10B", "文字", "2026-05-29", "公司說法", "PR_Q2", "Key metrics", I)
f("ARR：FY2026 Total Adobe ARR 年增目標", 0.102, "比率", "FY2026", "公司指引", "PR_Q3", "Q4／FY2026 targets", I)
f("AI-first ARR（Q2 FY2026）", "超過 500 百萬美元", "文字", "2026-05-29", "公司說法（法說）", "NASD", "Q3 call highlights", I)
f("AI-first ARR（Q3 FY2026）", "超過 650 百萬美元；年增超過 150%", "文字", "2026-08-28", "公司說法（法說）；定義：AI-first 產品（Firefly 應用、點數包、Acrobat AI Assistant、GenStudio 等）", "NASD", "Q3 call highlights", I)
f("AI-first ARR：FY2025 年底目標", "超過 250 百萬美元（Q3 FY2025 即達成）", "文字", "FY2025", "公司說法", "NASD", "Q3 call highlights", I)
f("Firefly 應用 ARR", "Q1 超過 250；Q2 約 300；Q3 季增約 40%", "US$M", "FY2026", "公司說法（法說）", "NASD", "Q3 call highlights", I)
f("AI-influenced ARR", "超過 50 億美元（Q3 FY2025 起）", "文字", "FY2025", "公司說法；定義寬鬆（含影響而非 AI-first）", "NASD", "Q3 call highlights", I)
f("免費增值使用者與月活", "免費增值使用者超過 1 億；月活超過 10 億", "文字", "2026", "公司說法", "NASD", "Q3 call highlights", I)
f("Creative Cloud 調價遞延", "公司將價格調整延後以促進採用（Q2、Q3 法說）", "文字", "FY2026", "公司說法", "NASD", "Q3 call highlights", I)
f("Firefly 個人方案 Standard", "9.99 美元／月，2,000 點；約 400 張圖像或 20 支 5 秒影片", "文字", "2026-11", "公司官網定價", "FFX", "Plans", V)
f("遞延營收（2026-08-28）", 7200, "US$M", "2026-08-28", "約 7.20B", "Q3Q", "資產負債表", V)
f("RPO（2026-08-28）", 22160, "US$M", "2026-08-28", "其中 67% 於 12 個月內", "Q3Q", "RPO 附註", V)
f("現金與短期投資", 5639, "US$M", "2026-08-28", "現金約當 4,359＋短期投資 1,280", "PR_Q3", "資產負債表", V)
f("債務：優先債券面額", 6150, "US$M", "2026-08-28", "票面 2.15%／4.85%／4.75%／4.80%／4.95%／2.30%／4.95%／5.30%；另有商業本票 250", "Q3Q", "Note 14", V)
f("流通股數（10-Q 封面）", 389.2, "百萬股", "2026-09-18", "封面", "Q3Q", "封面", V)
f("RSU 與 PSU（流通在外）", "RSU 12.8＋PSU 0.6；預期歸屬 11.7＋0.5", "百萬股", "2026-08-28", "股票薪酬附註；未認列薪酬 4.03B", "Q3Q", "Note 9", V)
f("股票回購（9M26）", 6820, "US$M", "9M26", "授權剩餘 24.55B", "Q3Q", "Note 11", V)
f("併購：Semrush", 1874, "US$M", "2026-04-28", "交割日 2026-04-28；約 480 ARR（公司說法）", "Q3Q", "Note 3", V)
f("併購：Topaz Labs", "約 340 百萬美元；待交割", "文字", "2026-Q4", "公司說法", "PR_Q3", "附註", I)
f("商譽減損", 70, "US$M", "Q2 FY2026", "Publishing and Advertising 報導單位", "Q3Q", "商譽附註", V)
f("或有損失", 92, "US$M", "Q1–Q2 FY2026", "Q1 62＋Q2 30；FTC／DOJ ROSCA 案 2026-03 和解，金額未揭露", "Q3Q", "或有事項附註", V)
f("訂閱營業成本年增（Q3）", "+24%（託管與資料中心貢獻 22 個百分點，含 AI inferencing）", "文字", "Q3 FY2026", "10-Q MD&A", "Q3Q", "MD&A", V)
f("GAAP 毛利率（Q3）", "88.7%（去年同期 89.3%）", "文字", "Q3 FY2026", "計算", "Q3Q", "MD&A", D)
f("非 GAAP 營業利益率（Q3）", "44.0%（去年同期 46.3%）", "文字", "Q3 FY2026", "公司口徑", "PR_Q3", "調節表", I)
f("有效稅率（9M26）", 0.23, "比率", "9M26", "稅 1,589 ÷ 稅前 7,017≈22.6%", "Q3Q", "所得稅附註", D)
f("指引：Q4 FY2026 營收", "6,800–6,850", "US$M", "Q4 FY2026", "公司指引（2026-09-10）", "PR_Q3", "Targets", I)
f("指引：Q4 FY2026 非 GAAP EPS", "6.30–6.35", "US$", "Q4 FY2026", "公司指引", "PR_Q3", "Targets", I)
f("指引：Q4 FY2026 非 GAAP 營業利益率", 0.44, "比率", "Q4 FY2026", "公司指引（約）", "PR_Q3", "Targets", I)
f("指引：FY2026 營收", "26,576–26,626", "US$M", "FY2026", "公司指引", "PR_Q3", "Targets", I)
f("指引：FY2026 非 GAAP EPS", "24.45–24.50", "US$", "FY2026", "公司指引", "PR_Q3", "Targets", I)
f("指引：FY2026 非 GAAP 營業利益率", 0.45, "比率", "FY2026", "公司指引（約）", "PR_Q3", "Targets", I)
f("領導層異動：執行長", "Shantanu Narayen 卸任執行長、轉任董事會執行主席（Executive Chair）；Anil Chakravarthy 2026-12-01 接任", "文字", "2026-12-01", "公司公告", "SECAPI", "CEO transition", I)
f("領導層異動：財務長", "Dan Durn 2026-06-15 離職；Steve Day 代理財務長", "文字", "2026-06-15", "公司公告", "SECAPI", "CFO", I)
f("賣方平均目標價", 272.31, "US$", "2026-10-13", "39 位；低 195、高 373；中位 260.50；評等 Hold", "SAF", "Price targets", I, INC_SELL)
f("賣方共識 FY2026 營收", 26610, "US$M", "FY2026", "Q3 後", "SAF", "Forecast", I, INC_SELL)
f("賣方共識 FY2027 營收", 29040, "US$M", "FY2027", "摘要框；明細表鎖住", "SAF", "Forecast", I, INC_SELL)
f("賣方共識 FY2027 非 GAAP EPS", 27.51, "US$", "FY2027", "摘要框", "SAF", "Forecast", I, INC_SELL)
f("ADBE 收盤價（v0.1）", 234.79, "US$", "2026-11-27", "Fox Business（Nov 27, 2026, 1:00 PM EDT，Closed Market）與 StockAnalysis（At close: Nov 27, 2026）兩處同值；前一收盤 232.83；對照 Trading Economics 敘述句 234.14（差 0.28%）", "FOX", "Quote", D, INC_MKT)
f("ADBE 收盤價（第二來源；v0.1）", 234.79, "US$", "2026-11-27", "StockAnalysis（At close: Nov 27, 2026）；前一收盤 232.83", "SAQ", "Quote", D, INC_MKT)
f("ADBE β（5 年月報酬）", 1.41, "x", "無日期", "Yahoo Finance", "YF", "Key statistics", A, INC_MKT)
f("ADBE β", 1.37, "x", "2026-11-27", "Fox Business（Schwab 同日 1.38，可能同源）", "FOX", "Quote", A, INC_MKT)
f("美國 10 年期公債殖利率（v0.1）", 0.0485, "比率", "2026-11-25", "前一版批次統一值（FRED DGS10 與財政部兩來源一致）；v0.2 改讀 market_params_20261202.json", "FRED", "DGS10", V)
f("相對倍數 geo_base", AI.RMJ["geo_base"], "x", "窗口 2021-12-31 至 2026-09-30", f"方法 v2：P/S 讀數 {AI.RMJ['ps_reading']:.4f} 與 PSG 讀數 {AI.RMJ['psg_reading']:.4f} 幾何平均（舊 v1 基準 0.8575）", "RM", "geo_base", D)
f("同業中位 P/S（v0.1，2026-11-27）", 4.46, "x", "2026-11-27", "7 家（ADSK、INTU、CRM、NOW、WDAY、TEAM、DOCU）；4 家資料日早於 11-27", "PSD", "peer_median_ps", D)
f("ADBE 現行 P/S（v0.1）", 3.51, "x", "2026-11-27", "市值 91,127（以 234.14 計）÷TTM 營收 25,970；以 234.79 計為 3.52（模型 rel_ps_now 以現價重算）", "PSD", "own_ps", D)

# ---------------- Q4 FY2026 財報（2026-12-09）：v0.3 滾入 ----------------
A4 = "2026-12-17"
f("Total Adobe ARR（FY2026 年底）", 28100, "US$M", "2026-11-27", "公司自訂指標；年增 9.5%（目標 10.2%，未達）", "PR_Q4", "Financial highlights", I, asof=A4)
f("新三分類訂閱營收 FY2026：Creativity／Productivity／CXO", "11,890（+9%）／7,490（+15%）／6,390（+18%）", "US$M", "FY2026", "公司揭露；Productivity＝原 BP&C；Creativity＋CXO＝原 CMP 18,280", "PR_Q4", "Additional FY2026 highlights", I, asof=A4)
f("新三分類訂閱營收 Q4 FY2026：Creativity／Productivity／CXO", "3,010（+6%）／1,950（+14%）／1,690（+20%）", "US$M", "Q4 FY2026", "公司揭露", "PR_Q4", "Additional Q4 highlights", I, asof=A4)
f("AI-first 營收 FY2026", "超過 450 百萬美元；年增逾三倍", "文字", "FY2026", "公司自訂指標：AI 原生產品的訂閱、點數方案與企業授權營收", "PR_Q4", "Highlights", I, asof=A4)
f("RPO（FY2026 年底）", 23360, "US$M", "2026-11-27", "其中 66% 為 12 個月內（cRPO）", "PR_Q4", "Q4 highlights", V, asof=A4)
f("現金與短期投資（FY2026 年底）", 5947, "US$M", "2026-11-27", "現金約當 4,726＋短期投資 1,221", "PR_Q4", "資產負債表", V, asof=A4)
f("債務帳面（FY2026 年底）", 6092, "US$M", "2026-11-27", "流動 1,349＋非流動 4,743；Q4 償還 250（商業本票）", "PR_Q4", "資產負債表／現金流量表", V, asof=A4)
f("Q4 回購", 2024, "US$M", "Q4 FY2026", "約 8.2 百萬股；FY2026 合計約 34.2 百萬股", "PR_Q4", "現金流量表", V, asof=A4)
f("Q4 併購現金支出", 296, "US$M", "Q4 FY2026", "新聞稿未寫標的（推測為 Topaz Labs，未核）", "PR_Q4", "現金流量表", V, asof=A4)
f("指引：FY2027 營收", "27,900–28,100（含第 53 週約 520）", "US$M", "FY2027", "公司指引（2026-12-09）", "PR_Q4", "Financial targets", I, asof=A4)
f("指引：FY2027 非 GAAP EPS", "28.00–28.20（稀釋股數約 365；非 GAAP 營業利益率約 45%）", "US$", "FY2027", "公司指引", "PR_Q4", "Financial targets", I, asof=A4)
f("指引：FY2027 年底 ARR 年增", 0.03, "比率", "FY2027", "公司指引（約）", "PR_Q4", "Financial targets", I, asof=A4)
f("指引：FY2027 三分類訂閱營收", "Creativity 約持平；Productivity 高單位數成長；CXO 低雙位數成長", "文字", "FY2027", "公司指引", "PR_Q4", "Financial targets", I, asof=A4)
f("指引：Q1 FY2027 營收", "7,300–7,350", "US$M", "Q1 FY2027", "公司指引（含第 53 週）", "PR_Q4", "Financial targets", I, asof=A4)
f("指引：FY2027 AI-first 營收", "超過 850 百萬美元", "文字", "FY2027", "法說（第二來源轉述）", "CALL4", "Q4 call", I, asof=A4)
f("ARR 未達原因（法說）", "個人用戶獲取不如目標（流量轉向社群、行動與 AI 管道，轉換較慢）；企業擴約金額較小、合約期間較短；FY2025–FY2026 有全面調價，FY2027 不假設全面調價", "文字", "Q4 FY2026", "管理層說法（第二來源轉述）", "CALL4", "Q4 call", I, asof=A4)
f("季度實績查核（v0.3）", "2026-12-09 8-K（Item 2.02、9.01）為 Q4 FY2026 財報；10-K 尚未申報（公司稱預計 2027-01）", "文字", "Q4 FY2026", "EDGAR 申報清單", "EDG4", "filings.recent", V, asof=A4)

# ---------------- 市場輸入更新（工作單 G14，2026-12-03）：讀 software_ai/data 的共用資料檔 ----------------
f("ADBE 收盤價（G14 現價）", AI.PXC["close"], "US$", AI.PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", "PX14", "代號 ADBE", V, asof="2026-12-03")
f("美國 10 年期公債殖利率（G14）", AI.PXR["value"], "比率", AI.PXR["date"], "CBOE ^TNX 收盤 5.076（現價日同日）；FRED 至 2026-11-30 為 4.93（12-01、12-02 擷取時尚未公布），公布後應複核", "RF14", "rf.US", V, asof="2026-12-03")
f("同業中位 P/S（G14；7 家）", AI.PP["peer_median_ps"], "x", AI.PPD, f"7 家（ADSK、INTU、CRM、NOW、WDAY、TEAM、DOCU）皆為 12-02 價格日，逾期 {AI.PP['n_stale']} 家；中位為 {AI.PP_MED_NAME}；部分同業 TTM 營收落後一季（資料商快照早於最近財報），P/S 略偏高", "PS14", "adobe.groups.all.peer_median_ps", D, asof="2026-12-03")
f("ADBE 現行 P/S（G14）", AI.PP_OWN, "x", AI.PPD, f"市值 {AI.PXC['close'] * 389.2:,.1f}（{AI.PXC['close']:.2f}×389.2）÷TTM 營收 25,970（Q3 FY2026）", "PS14", "adobe.own_ps", D, asof="2026-12-03")
f("相對倍數 geo_base（G14）", AI.RMJ["geo_base"], "x", "窗口 2021-12-31 至 2026-09-30", "方法 v2（2026-11-30）；歷史序列本版未加新季，數值與 v0.1 相同；低／高 0.7010／1.8123", "RM", "geo_base", D, asof="2026-12-03")
f("季度實績查核（G14）", "截至 2026-12-02 無新季度實績", "文字", "Q3 FY2026（期末 2026-08-28）為最近實績季", "EDGAR 申報清單：最近 10-Q 2026-09-22；之後只有 Form 4 與 8-K/A（2026-12-01，Item 5.02 領導層）；Q4 FY2026 於 2026-11-27 結束，預計約 2026-12-09 公布", "EDG", "submissions", V, asof="2026-12-03")

NOT_FOUND = [
    "席位數與每席位年費（Adobe 不揭露；以席位指數×單價指數拆分，無法由公開資料單獨驗證；待 unit_economics 擴充）",
    "AI-first ARR 精確值與 FY2026 年底值（公司只說 Q2「超過 500」、Q3「超過 650」；Q4 只揭露 FY2026 AI-first 營收「超過 450」）",
    "圖像與影片生成的 token 量與推論成本（Adobe 未揭露；Tokenomics 無生成式媒體登錄，待 AI供應鏈 登錄）",
    "AI 推論成本占營收比（10-Q 只載訂閱成本科目含 AI inferencing 與年增拆分，未單獨揭露金額）",
    "選擇權餘額與履約價（10-Q 摘錄未見選擇權表；基準以 0 計）",
    "完整營運資金變動分項（取得的現金流量表摘錄只含遞延營收變動；其他營運資產負債變動 9M26 約 −345 未入模型）",
    "融資租賃負債（未找到；視為 0）",
    "ADBE 的交易所官方收盤價（v0.1 取兩個資料商同值 234.79；v0.2 取 Yahoo Finance 日線 222.81，皆非交易所官方值）",
    "非 GAAP 稅率（Q4 新聞稿列示 18.0%；模型以 Q4 非 GAAP EPS 反推，與之相符）",
    "Q4 FY2025 與 Q1 FY2026 新聞稿的網址（數字已以 10-K 與 10-Q 相減核對一致，但來源網址未保存）",
    "MNDY（monday.com）2026-11-27 前後的價格（只有 10-26／10-27 的舊值，因此排除於同業之外）",
    "Semrush 歸屬客群（假設全屬 CMP；公司未明說）",
    "FTC／DOJ ROSCA 和解金額（公司未揭露）",
    "同業 ADSK、CRM、DOCU 的最新季 TTM 營收（資料商頁面快照早於其最近財報；P/S 偏高估，不影響方向判讀）",
    "Topaz Labs 併購完成後的營收貢獻（Q4 有併購現金支出 296，標的未寫；不入模型）",
    "FY2026 年底流通股數（10-K 預計 2027-01 申報；故評價日仍為 Q3 資產負債表日）",
    "Q4 FY2026 兩客群訂閱營收的百萬美元精確值（新聞稿四捨五入到 1,000 萬美元；投資人資料表在 Adobe 官網，未讀）",
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_adobe.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_adobe.csv：{len(F)} 列")
