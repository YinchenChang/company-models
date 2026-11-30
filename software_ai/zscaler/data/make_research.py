#!/usr/bin/env python3
"""產生 facts_zscaler.csv（逐列紀錄；欄位：指標,數值,單位,期間,口徑,出處,擷取日,標記,來源誘因）。
用法：python3 software_ai/zscaler/data/make_research.py   （輸出同資料夾 facts_zscaler.csv）
建置腳本 build_zscaler.py 的歷史值（Hist 頁）與本檔同源；本檔數字皆取自法定申報／新聞稿原文表格，千美元換算為百萬美元。"""
import csv, os
D = os.path.dirname(os.path.abspath(__file__))
TODAY = "2026-11-29"
U = {
 "K26": "ZS 10-K FY2026（accession 0001713683-26-000157）https://www.sec.gov/Archives/edgar/data/0001713683/000171368326000157/zs-20260731.htm",
 "R26Q4": "ZS 8-K 附件 99.1 FY2026 Q4 財報新聞稿（accession 0001713683-26-000156；約 2026-09-03）https://www.sec.gov/Archives/edgar/data/0001713683/000171368326000156/zs-07312026_991.htm",
 "R26Q3": "ZS 8-K 附件 99.1 FY2026 Q3 財報新聞稿（accession 0001713683-26-000095）https://www.sec.gov/Archives/edgar/data/0001713683/000171368326000095/zs-04302026_991.htm",
 "R26Q2": "ZS 8-K 附件 99.1 FY2026 Q2 財報新聞稿（accession 0001713683-26-000047）https://www.sec.gov/Archives/edgar/data/1713683/000171368326000047/zs-01312026_991.htm",
 "R26Q1": "ZS 8-K 附件 99.1 FY2026 Q1 財報新聞稿（2025-11-25；accession 0001713683-25-000203）https://www.sec.gov/Archives/edgar/data/1713683/000171368325000203/zs-10312025_991.htm",
 "R25Q4": "ZS 8-K 附件 99.1 FY2025 Q4 財報新聞稿（accession 0001713683-25-000138）https://www.sec.gov/Archives/edgar/data/1713683/000171368325000138/zs-07312025_991.htm",
 "R24Q4": "ZS 8-K 附件 99.1 FY2024 Q4 財報新聞稿（accession 0001713683-24-000097）https://www.sec.gov/Archives/edgar/data/1713683/000171368324000097/zs-07312024_991.htm",
 "R23Q4": "ZS 8-K 附件 99.1 FY2023 Q4 財報新聞稿（accession 0001713683-23-000099）https://www.sec.gov/Archives/edgar/data/1713683/000171368323000099/zs-07312023_991.htm",
 "CALL4": "Nasdaq.com「Zscaler Q4 Earnings Call Highlights」（FY2026 Q4 法說會摘要，媒體轉述）https://www.nasdaq.com/articles/zscaler-q4-earnings-call-highlights",
 "DEAL1": "ZS 8-K 附件 99.1 CrowdStrike 併購聯合新聞稿（2026-11-23；accession 0001193125-26-471211）https://www.sec.gov/Archives/edgar/data/0001713683/000119312526471211/d115803dex991.htm",
 "DEAL2": "ZS 8-K 合併協議摘要（協議日 2026-11-22；accession 0001193125-26-471211）https://www.sec.gov/Archives/edgar/data/0001713683/000119312526471211/d115803d8k.htm",
 "SW": "SecurityWeek 2026-11-23 https://www.securityweek.com/crowdstrike-to-acquire-zscaler-in-43-9-billion-deal/",
 "SAZ": "StockAnalysis.com ZS 報價頁 https://stockanalysis.com/stocks/zs/（At close: Nov 27, 2026, 1:00 PM EST）",
 "FOX": "Fox Business ZS 報價頁 https://www.foxbusiness.com/quote?stockTicker=ZS（Last Updated Nov 27, 2026 1:00 PM EDT）",
 "SAF": "StockAnalysis.com ZS 預測頁（S&P Global；頁面標 2026-11-26）https://stockanalysis.com/stocks/zs/forecast/",
 "SAS": "StockAnalysis.com ZS 統計頁（2026-11-13 收盤；頁面 2026-11-14 更新）https://stockanalysis.com/stocks/zs/statistics/",
 "YF": "Yahoo Finance ZS 統計頁（頁面未標日期）https://finance.yahoo.com/quote/ZS/key-statistics/",
 "FV": "Finviz 新聞「Zscaler shares fall as FY2027 growth guidance draws attention」https://finviz.com/news/388998/zscaler-shares-fall-as-fy2027-growth-guidance-draws-attention",
 "TD": "Yahoo Finance 轉述 TD Cowen（TheFly）2026-11-23 https://finance.yahoo.com/markets/stocks/articles/crowdstrike-acquire-zscaler-43-9b-114133750.html",
 "TRE": "Trefis 2026-11-19 https://www.trefis.com/stock/zs/articles/626917/what-triggered-the-move-in-zscaler-stock/2026-11-19",
 "UE": "software_ai/unit_economics（P 原型輸入，Assumed 區間）",
}
ROWS = []
def add(metric, val, unit, period, basis, src, tag="Verified", inc="", where=""):
    s = U.get(src, src) + (f"；{where}" if where else "")
    ROWS.append([metric, val, unit, period, basis, s, TODAY, tag, inc])
INC_CO = "公司自訂指標或指引，有對資本市場溝通的動機"
INC_SELL = "賣方預估或目標價，與公司有承銷、研究業務往來"
INC_DATA = "資料商共識取自賣方預估"
SRC_FY = {"FY2022": "R23Q4", "FY2023": "R24Q4", "FY2024": "R25Q4", "FY2025": "R26Q4", "FY2026": "R26Q4"}
def fy(metric, vals, unit, basis, where, tag="Verified", inc="", src=None):
    for p, v in vals.items():
        if v is not None: add(metric, v, unit, p, basis, (src or SRC_FY)[p] if isinstance(src or SRC_FY, dict) else src, tag, inc, where)

# ---- 損益（GAAP，百萬美元）
fy("營收", {"FY2022": 1090.946, "FY2023": 1616.952, "FY2024": 2167.771, "FY2025": 2673.115, "FY2026": 3352.523}, "US$M", "GAAP", "損益表（單一營收線）")
fy("營業成本", {"FY2022": 242.282, "FY2023": 362.832, "FY2024": 477.129, "FY2025": 618.178, "FY2026": 777.629}, "US$M", "GAAP", "損益表")
fy("營業費用合計", {"FY2022": 1176.093, "FY2023": 1488.743, "FY2024": 1812.119, "FY2025": 2183.397, "FY2026": 2708.161}, "US$M", "GAAP", "損益表（FY2023 含 restructuring 7.6）")
fy("銷售與行銷費用", {"FY2024": 1100.239, "FY2025": 1259.158, "FY2026": 1495.812}, "US$M", "GAAP", "損益表")
fy("研發費用", {"FY2024": 499.828, "FY2025": 672.485, "FY2026": 903.399}, "US$M", "GAAP", "損益表")
fy("一般與行政費用", {"FY2024": 212.052, "FY2025": 251.754, "FY2026": 308.950}, "US$M", "GAAP", "損益表")
fy("GAAP 營業利益（損失）", {"FY2022": -327.429, "FY2023": -234.623, "FY2024": -121.477, "FY2025": -128.460, "FY2026": -133.267}, "US$M", "GAAP", "損益表")
fy("利息收入", {"FY2023": 60.462, "FY2024": 109.130, "FY2025": 125.364, "FY2026": 136.132}, "US$M", "GAAP", "損益表")
fy("利息費用", {"FY2023": -6.541, "FY2024": -13.132, "FY2025": -9.522, "FY2026": -11.794}, "US$M", "GAAP", "損益表；含債務發行成本攤銷 FY2024 3.914、FY2025 4.293、FY2026 8.166")
fy("其他費用淨額", {"FY2023": -1.862, "FY2024": -3.750, "FY2025": -5.673, "FY2026": -8.210}, "US$M", "GAAP", "損益表")
fy("稅前損失", {"FY2024": -29.229, "FY2025": -18.291, "FY2026": -17.139}, "US$M", "GAAP", "損益表")
fy("所得稅費用", {"FY2023": 19.771, "FY2024": 28.477, "FY2025": 23.187, "FY2026": 46.040}, "US$M", "GAAP", "損益表")
fy("GAAP 淨損", {"FY2022": -390.278, "FY2023": -202.335, "FY2024": -57.706, "FY2025": -41.478, "FY2026": -63.179}, "US$M", "GAAP", "損益表")
fy("GAAP 每股淨損", {"FY2023": -1.40, "FY2024": -0.39, "FY2025": -0.27, "FY2026": -0.39}, "US$", "GAAP；基本與稀釋相同", "損益表")
fy("加權平均股數（基本＝稀釋）", {"FY2023": 144.942, "FY2024": 149.586, "FY2025": 154.404, "FY2026": 160.219}, "百萬股", "GAAP", "損益表")
# ---- non-GAAP（公司自訂）
fy("Non-GAAP 營業利益", {"FY2022": 111.601, "FY2023": 240.816, "FY2024": 442.247, "FY2025": 580.131, "FY2026": 767.109}, "US$M", "non-GAAP（公司調節表）", "Non-GAAP 調節表", "Interested-party", INC_CO)
fy("Non-GAAP 淨利", {"FY2024": 414.575, "FY2025": 534.836, "FY2026": 704.210}, "US$M", "non-GAAP", "調節表；FY2026 起長期 non-GAAP 稅率由 23% 改 21%（自 FY2026 起適用，不追溯）", "Interested-party", INC_CO)
fy("Non-GAAP 稀釋 EPS", {"FY2024": 2.60, "FY2025": 3.28, "FY2026": 4.21}, "US$", "non-GAAP", "調節表", "Interested-party", INC_CO)
fy("Non-GAAP 稀釋加權股數", {"FY2024": 159.817, "FY2025": 163.412, "FY2026": 167.103}, "百萬股", "non-GAAP（含可轉債 if-converted 股數）", "調節表", "Interested-party", INC_CO)
fy("SBC 及相關雇主薪資稅（調節項）", {"FY2022": 430.020, "FY2023": 457.815, "FY2024": 549.100, "FY2025": 685.534, "FY2026": 841.648}, "US$M", "non-GAAP 調節項", "調節表", "Interested-party", INC_CO)
fy("現金流量表股票薪酬費用", {"FY2025": 661.350, "FY2026": 821.923}, "US$M", "GAAP（非現金）", "現金流量表")
fy("收購無形資產攤銷", {"FY2023": 11.060, "FY2024": 14.624, "FY2025": 16.820, "FY2026": 43.468}, "US$M", "non-GAAP 調節項", "調節表", "Interested-party", INC_CO)
fy("Restructuring and other charges（調節項）", {"FY2023": 7.600, "FY2025": 4.921, "FY2026": 10.260}, "US$M", "non-GAAP 調節項", "調節表／損益表", "Interested-party", INC_CO)
fy("Acquisition-related expenses（調節項）", {"FY2025": 1.316, "FY2026": 5.000}, "US$M", "non-GAAP 調節項", "調節表", "Interested-party", INC_CO)
for p, v in {"FY2024": 52.766, "FY2025": 70.998, "FY2026": 87.469}.items(): add("SBC 及薪資稅：營業成本", v, "US$M", p, "non-GAAP 調節項", "K26", "Interested-party", INC_CO, "MD&A")
for p, v in {"FY2024": 230.597, "FY2025": 259.562, "FY2026": 294.537}.items(): add("SBC 及薪資稅：銷售與行銷", v, "US$M", p, "non-GAAP 調節項", "K26", "Interested-party", INC_CO, "MD&A")
for p, v in {"FY2024": 186.107, "FY2025": 257.663, "FY2026": 341.880}.items(): add("SBC 及薪資稅：研發", v, "US$M", p, "non-GAAP 調節項", "K26", "Interested-party", INC_CO, "MD&A")
for p, v in {"FY2024": 79.630, "FY2025": 97.311, "FY2026": 117.762}.items(): add("SBC 及薪資稅：一般與行政", v, "US$M", p, "non-GAAP 調節項", "K26", "Interested-party", INC_CO, "MD&A")
# ---- 現金流與資產負債
fy("營業活動現金流", {"FY2022": 321.912, "FY2023": 462.343, "FY2024": 779.846, "FY2025": 972.453, "FY2026": 1129.654}, "US$M", "GAAP", "現金流量表")
fy("購置不動產設備及其他資產（資本支出）", {"FY2022": 69.296, "FY2023": 97.197, "FY2024": 144.588, "FY2025": 164.252, "FY2026": 277.304}, "US$M", "GAAP", "現金流量表")
fy("資本化內部使用軟體", {"FY2022": 21.284, "FY2023": 31.527, "FY2024": 50.308, "FY2025": 81.508, "FY2026": 73.207}, "US$M", "GAAP", "現金流量表")
fy("自由現金流（OCF − 資本支出 − 資本化軟體；公司定義）", {"FY2022": 231.332, "FY2023": 333.619, "FY2024": 584.950, "FY2025": 726.693, "FY2026": 779.143}, "US$M", "non-GAAP（公司定義）", "FCF 調節表", "Interested-party", INC_CO)
fy("折舊與攤銷（不含收購無形資產）", {"FY2023": 55.756, "FY2024": 66.308, "FY2025": 104.361, "FY2026": 148.544}, "US$M", "GAAP", "現金流量表")
fy("企業併購現金支出（扣除取得現金）", {"FY2024": 374.702, "FY2025": 0.834, "FY2026": 918.074}, "US$M", "GAAP", "現金流量表", src="K26")
fy("遞延收入變動（現金流量表）", {"FY2025": 573.052, "FY2026": 379.873}, "US$M", "GAAP", "現金流量表")
fy("應收帳款變動（現金流量表）", {"FY2025": -256.010, "FY2026": -139.989}, "US$M", "GAAP", "現金流量表")
fy("已付所得稅（扣退稅）", {"FY2024": 23.123, "FY2025": 23.335, "FY2026": 54.095}, "US$M", "GAAP", "現金流量表補充揭露", src="K26")
fy("現金及約當現金（年底）", {"FY2022": 1013.210, "FY2023": 1262.206, "FY2024": 1423.080, "FY2025": 2389.023, "FY2026": 928.354}, "US$M", "GAAP", "資產負債表")
fy("短期投資（年底）", {"FY2022": 718.129, "FY2023": 838.026, "FY2024": 986.574, "FY2025": 1183.386, "FY2026": 2545.797}, "US$M", "GAAP", "資產負債表；無長期投資科目")
fy("可轉換票據帳面（年底）", {"FY2023": 1134.159, "FY2024": 1142.275, "FY2025": 1700.727, "FY2026": 1696.355}, "US$M", "GAAP（攤銷後成本）", "資產負債表；FY2023–FY2024 為 2025 Notes，FY2025 起為 2028 Notes")
fy("總遞延收入（年底）", {"FY2023": 1439.676, "FY2024": 1894.974, "FY2025": 2468.026, "FY2026": 2925.773}, "US$M", "GAAP", "資產負債表（流動＋非流動；FY2026 2,480.501＋445.272）")
fy("收購無形資產淨額（年底）", {"FY2025": 47.323, "FY2026": 214.355}, "US$M", "GAAP", "資產負債表")
fy("商譽（年底）", {"FY2025": 417.730, "FY2026": 1218.098}, "US$M", "GAAP", "資產負債表")
add("2028 可轉換票據本金", 1725.0, "US$M", "2026-07-31", "票面 0.0%，2028-07-15 到期", "K26", where="MD&A／Note 10")
add("2028 可轉換票據初始轉換價", 439.52, "US$/股", "2026-07-31", "約 3.925 百萬股；capped call 上限價 784.85", "K26", where="Note 10")
add("2028 可轉換票據公允價值（Level II）", 1601.8, "US$M", "2026-07-31", "", "K26", where="Note 10")
add("流通普通股數", 163.054698, "百萬股", "2026-08-27", "10-K 封面", "K26", where="封面")
add("未歸屬 RSU", 8.879, "百萬股", "2026-07-31", "", "K26", where="Note（股權獎酬）")
add("未歸屬 PSA 與承諾 PSA（目標）", 1.321, "百萬股", "2026-07-31", "997 千＋324 千", "K26", where="Note（股權獎酬）")
add("選擇權流通數與加權履約價", 0.150, "百萬股", "2026-07-31", "履約價 232.89 美元", "K26", where="Note（股權獎酬）")
add("美國聯邦 NOL／州 NOL／國外 NOL", "1062.9／600.4／71.0", "US$M", "2026-07-31", "遞延稅資產備抵評價 1,086.8", "K26", where="Note（所得稅）")
add("員工數", 8700, "人", "2026-07-31", "「over 8,700」", "K26", where="Item 1")
add("重組計畫（2026-09-01 承諾）：縮編約 3%，費用 30.0–33.0", "30.0–33.0", "US$M", "FY2027（多數在上半年）", "期後事項", "K26", where="期後事項附註")
# ---- 地理
for p, v in {"FY2026": 1791.807, "FY2025": 1359.325, "FY2024": 1092.304}.items(): add("美國營收", v, "US$M", p, "GAAP", "K26", where="營收地理附註")
for p, v in {"FY2026": 923.395, "FY2025": 792.823, "FY2024": 672.421}.items(): add("EMEA 營收", v, "US$M", p, "GAAP", "K26", where="營收地理附註")
for p, v in {"FY2026": 519.189, "FY2025": 423.811, "FY2024": 327.816}.items(): add("亞太營收", v, "US$M", p, "GAAP", "K26", where="營收地理附註")
for p, v in {"FY2026": 118.132, "FY2025": 97.156, "FY2024": 75.230}.items(): add("其他地區營收", v, "US$M", p, "GAAP", "K26", where="營收地理附註")
# ---- 季（FY2026）
Q = {"Q1": ("R26Q1", 788.112, 603.359, -36.362, 171.856, 193.761, 448.280, 3204, "2025-10-31"), "Q2": ("R26Q2", 815.751, 624.491, -51.773, 180.966, 220.413, 204.073, 3359, "2026-01-31"),
     "Q3": ("R26Q3", 850.475, 657.823, -29.640, 195.849, 212.266, 198.016, 3525, "2026-04-30"), "Q4": ("R26Q4", 898.185, 689.221, -15.492, 218.438, 215.208, 279.285, 3771, "2026-07-31")}
for q, (src, rev, gp, op, ng, sbc, ocf, arr, qe) in Q.items():
    p = f"FY2026 {q}（至 {qe}）"
    add("營收", rev, "US$M", p, "GAAP", src, where="損益表"); add("毛利", gp, "US$M", p, "GAAP", src, where="損益表")
    add("GAAP 營業損失", op, "US$M", p, "GAAP", src, where="損益表")
    add("Non-GAAP 營業利益", ng, "US$M", p, "non-GAAP", src, "Interested-party", INC_CO, "調節表")
    add("SBC 及相關雇主薪資稅", sbc, "US$M", p, "non-GAAP 調節項", src, "Interested-party", INC_CO, "調節表")
    add("營業活動現金流", ocf, "US$M", p, "GAAP", src, where="現金流量表")
    add("ARR（期末）", arr, "US$M", p, "公司自訂 KPI（年化經常性營收）", src, "Interested-party", "公司自訂 KPI，無第三方查核；Q1 起含 Red Canary（2025-08-01 併入）", "新聞稿")
add("ARR（期末）", 3015, "US$M", "FY2025 Q4（至 2025-07-31）", "公司自訂 KPI；年增 22%", "R25Q4", "Interested-party", "公司自訂 KPI", "Key Metrics")
add("ARR（期末；Derived：3,015 ÷ 1.22）", 2471, "US$M", "FY2024 Q4（至 2024-07-31）", "Derived；年增 22% 為四捨五入值，誤差約 ±12", "R25Q4", "Derived", "", "由 FY2025 ARR 與年增率反推；FY2024 新聞稿本身未揭露 ARR")
add("淨新增 ARR", 155.5, "US$M", "FY2026 Q2", "公司揭露", "R26Q2", "Interested-party", INC_CO, "新聞稿")
add("淨新增 ARR", 166, "US$M", "FY2026 Q3", "公司揭露", "R26Q3", "Interested-party", INC_CO, "新聞稿")
add("淨新增 ARR", 246, "US$M", "FY2026 Q4", "公司揭露（年增 24%）", "R26Q4", "Interested-party", INC_CO, "新聞稿")
add("淨新增 ARR（Derived：3,204 − 3,015）", 189, "US$M", "FY2026 Q1", "Derived；含 Red Canary 併入", "R26Q1", "Derived", "", "相鄰兩季 ARR 相減")
add("ARR（不含 Red Canary）", 3630, "US$M", "FY2026 Q4", "公司揭露；年增 20%", "R26Q4", "Interested-party", INC_CO, "新聞稿")
add("Red Canary ARR 貢獻", 141, "US$M", "FY2026 Q4", "公司揭露", "R26Q4", "Interested-party", INC_CO, "新聞稿")
add("淨新增 ARR（不含 Red Canary）", 232, "US$M", "FY2026 Q4", "年增 17%；FY2025 年增 7%、FY2026 上半年 10%（法說會）", "CALL4", "Interested-party", INC_CO, "媒體轉述法說會")
add("RPO", 7365.4, "US$M", "2026-07-31", "45% 於 12 個月內、90% 於三年內認列", "K26", where="Note（營收）")
add("客戶數 > 100 萬美元 ARR", 785, "家", "FY2026 Q4", "年增 18%", "CALL4", "Interested-party", INC_CO, "媒體轉述法說會")
add("客戶數 > 10 萬美元 ARR", 4182, "家", "FY2026 Q4", "年增 20%", "CALL4", "Interested-party", INC_CO, "媒體轉述法說會")
add("客戶數（約）", 11000, "家", "2026-07-31", "FY2025 9,400；FY2024 8,650；年增 16%", "K26", where="MD&A")
add("前五大通路夥伴及其關係企業占營收", 0.31, "比例", "FY2026", "FY2025 28%、FY2024 25%；無單一終端客戶占 10% 以上", "K26", where="Item 1A")
add("海外客戶營收占比", 0.47, "比例", "FY2026", "FY2025 49%、FY2024 50%", "K26", where="Item 1A")
add("Z-Flex 總合約價值（TCV）", 770, "US$M", "FY2026 Q4", "較上季成長逾 60%；FY2026 全年逾 1,700；用戶 ARR 平均增加近 30%", "CALL4", "Interested-party", INC_CO, "媒體轉述法說會")
add("非席位（計量）產品占新增與加購 ACV", 0.30, "比例", "FY2026 Q4 與全年", "此類產品 ARR 年增逾 100%", "CALL4", "Interested-party", INC_CO, "媒體轉述法說會")
add("Security for AI 預訂（bookings）季增", 0.50, "比例", "FY2026 Q4", "逾 50%；管道（pipeline）季增 75%；70% 的 Security for AI 交易含資料安全", "CALL4", "Interested-party", INC_CO, "媒體轉述法說會；未揭露 AI 營收或 ARR 金額")
for src, nm, c, v in [("K26", "Red Canary 併購對價（現金）", "2025-08-01", 651.4), ("K26", "SPLXAI 併購現金對價", "2025-10-31", 40.6), ("K26", "SquareX 併購現金對價", "2026-02-05", 112.8), ("K26", "Symmetry 併購現金對價", "2026-05-27", 152.9)]:
    add(nm, v, "US$M", c, "現金；SPLXAI、SquareX、Symmetry 另有限制型股票 16.6、37.4、16.9", src, where="Note（企業合併）")
# ---- 指引、共識
G = [("FY2027 ARR 指引（低）", 4396, "US$M"), ("FY2027 ARR 指引（高）", 4426, "US$M"), ("FY2027 營收指引（低）", 3908, "US$M"), ("FY2027 營收指引（高）", 3938, "US$M"),
     ("FY2027 Non-GAAP 營業利益指引（低）", 924, "US$M"), ("FY2027 Non-GAAP 營業利益指引（高）", 932, "US$M"), ("FY2027 Non-GAAP 稀釋 EPS 指引（低）", 4.86, "US$"), ("FY2027 Non-GAAP 稀釋 EPS 指引（高）", 4.90, "US$"),
     ("FY2027 稀釋股數指引", 173, "百萬股"), ("FY2027 自由現金流率指引（低）", 0.230, "比例"), ("FY2027 自由現金流率指引（高）", 0.235, "比例"),
     ("FY2027 Q1 營收指引（低）", 935, "US$M"), ("FY2027 Q1 營收指引（高）", 939, "US$M"), ("FY2027 Q1 Non-GAAP 營業利益指引（低）", 215, "US$M"), ("FY2027 Q1 Non-GAAP 營業利益指引（高）", 217, "US$M"),
     ("FY2027 Q1 Non-GAAP 稀釋 EPS 指引（低）", 1.15, "US$"), ("FY2027 Q1 Non-GAAP 稀釋 EPS 指引（高）", 1.16, "US$")]
for m, v, u in G: add(m, v, u, "FY2027（2026-09 發布）", "公司指引（Interested-party，只作對照，不進模型）", "R26Q4", "Interested-party", INC_CO + "；只作對照，不進模型", "Financial Outlook")
add("FY2027 營收共識（平均）", 3940, "US$M", "FY2027", "S&P Global 經 StockAnalysis；44 家；範圍 3.9–4.0 十億（頁面四捨五入）；年增 17.63%", "SAF", "Interested-party", INC_SELL + "；" + INC_DATA)
add("FY2027 Non-GAAP EPS 共識（平均）", 4.96, "US$", "FY2027", "44 家；高 5.41、低 4.57", "SAF", "Interested-party", INC_SELL + "；" + INC_DATA)
add("FY2028 營收共識（摘要卡）", 4600, "US$M", "FY2028", "摘要卡值；明細表需付費；家數未顯示", "SAF", "Interested-party", INC_SELL + "；" + INC_DATA)
add("FY2028 Non-GAAP EPS 共識（摘要卡）", 5.68, "US$", "FY2028", "摘要卡值；家數未顯示", "SAF", "Interested-party", INC_SELL + "；" + INC_DATA)
add("賣方平均目標價", 256.83, "US$", "2026-11-26", "43 位分析師；中位 260、低 170、高 340；評等 17 強力買進、5 買進、21 持有（2026-11 頁面）", "SAF", "Interested-party", INC_SELL + "；多數目標價在 2026-11-23 併購宣布後調整")
# ---- 市場
add("收盤價（現價）", 239.49, "US$", "2026-11-27", "13:00 EST 提前收盤（感恩節次日）；前收 230.86（2026-11-25）", "SAZ", "Verified", "", "兩個報價頁（StockAnalysis、Fox Business）互相一致；非交易所原始資料")
add("收盤價（第二來源）", 239.49, "US$", "2026-11-27", "同上", "FOX", "Verified")
add("收盤價（併購宣布前最後一個交易日；Derived）", 194.34, "US$", "2026-11-20", "由併購隱含價 260.41 ÷ 1.34（溢價約 34%）反推；溢價為四捨五入，誤差約 ±0.5", "DEAL1", "Derived", "", "未取得 11-20 原始收盤價")
add("CrowdStrike 收盤價（Derived，併購隱含價基準）", 229.43, "US$", "2026-11-20", "260.41 ÷ 1.135", "DEAL1", "Derived")
add("併購：交換比例", 1.135, "CRWD 股／ZS 股", "2026-11-22 協議；2026-11-23 公告", "全股票；CRWD 股東持股約 84.1%、ZS 約 15.9%", "DEAL2", "Verified")
add("併購：隱含每股價值（2026-11-20 CRWD 收盤）", 260.41, "US$", "2026-11-23 公告", "約 34% 溢價；企業價值約 43.9 十億美元（公告用語）", "DEAL1", "Verified")
add("併購：ZS 付 CRWD 終止費", 1400, "US$M", "合併協議", "特定情形（改變建議、接受更優提案等）；未載 CRWD 付 ZS 之費用", "DEAL2", "Verified")
add("併購：預期交割", "CRWD 會計年度 2028 下半年", "—", "公告", "外部期限 2027-11-23（反壟斷條件未滿足時自動延至 2028-02-23）；條件含 ZS 股東同意、HSR 與其他反壟斷與外資審查、S-4 生效", "DEAL2", "Verified")
add("併購：投票支持協議持股比例", 0.34, "比例", "公告", "Jay Chaudhry 與關係人", "DEAL1", "Verified")
add("併購：協同效益目標", "營收約 10 億（30 個月）；成本 5 億（18–24 個月）", "US$", "公告", "公司自訂，未計入本模型", "DEAL1", "Interested-party", "併購雙方對資本市場與主管機關溝通的動機")
add("β 原始（5 年）", 0.84, "x", "2026-11-13", "StockAnalysis 統計頁", "SAS", "Interested-party", INC_DATA)
add("β 原始（5 年月資料）", 0.94, "x", "未標日", "Yahoo Finance", "YF", "Interested-party", INC_DATA)

with open(os.path.join(D, "facts_zscaler.csv"), "w", encoding="utf-8-sig", newline="") as f:
    w = csv.writer(f); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(ROWS)
print("facts_zscaler.csv", len(ROWS), "列")
