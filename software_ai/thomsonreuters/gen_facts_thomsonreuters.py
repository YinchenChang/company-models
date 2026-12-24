#!/usr/bin/env python3
"""由 build_thomsonreuters.py 的歷史常數與研究包事實產生 data/facts_thomsonreuters.csv（逐列：指標,數值,單位,期間,口徑,出處,擷取日,標記,來源誘因）。用法：python3 gen_facts_thomsonreuters.py"""
import csv, os, re
HERE = os.path.dirname(os.path.abspath(__file__))
src = open(os.path.join(HERE, "build_thomsonreuters.py"), encoding="utf-8").read()
ns = {}
exec(src[src.index("YR = ["):src.index("INP = []")], {"__builtins__": __builtins__}, ns)
D = "2026-11-29"
Q3PR = "Q3 2026 新聞稿（6-K 附件 99.1，2026-11-03；SEC 0001193125-26-444408）"; Q3MD = "Q3 2026 MD&A（6-K 附件 99.1；SEC 0001193125-26-447349）"
Q1PR = "Q1 2026 新聞稿（6-K，2026-05-05）附錄 A"; Q4PR = "Q4／FY2025 新聞稿（SEC 0001193125-26-038480）"
rows = []
def f(m, v, u, p, k, s, t="Verified", inc=""): rows.append([m, v, u, p, k, s, D, t, inc])
names = {"legal": "Legal Professionals 營收", "corp": "Corporates 營收", "tax": "Tax, Audit & Accounting Professionals 營收", "reu": "Reuters 營收", "print": "Global Print 營收", "elim": "分部間沖銷", "rev_rep": "合併營收（含 Global Print，當年揭露）"}
for k, vals in ns["SEGY"].items():
    for y, v in zip(ns["YR"], vals):
        kind = "重編後（2026-01-01 客戶重新歸屬）" if y in ("FY2024", "FY2025") and k in ("legal", "corp", "tax") else "當年揭露"
        f(names[k], v, "US$M", y, "IFRS；" + kind, "FY2021–FY2023：各年 Q4 新聞稿；FY2024–FY2025：" + Q1PR)
for k, vals in ns["SEG_OLD"].items():
    for y, v in zip(("FY2024", "FY2025"), vals): f(names[k] + "（重編前）", v, "US$M", y, "IFRS；2026-01-01 重編前口徑", Q4PR)
f("合併營收（持續經營，扣 Global Print）", 6739, "US$M", "FY2024", "IFRS", Q3MD); f("合併營收（持續經營，扣 Global Print）", 6986, "US$M", "FY2025", "IFRS", Q3MD)
for k, (a, b) in ns["S9"].items():
    f("9M 營收：" + k, a, "US$M", "2026 前三季", "持續經營", Q3MD); f("9M 營收：" + k, b, "US$M", "2025 前三季", "持續經營（重編）", Q3MD)
for k, vals in ns["QS"].items():
    for q, v in zip(("Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"), vals):
        t = "Derived" if q in ("Q4 2025", "Q2 2026") and k != "rev" else "Verified"
        f("單季營收：" + k, v, "US$M", q, "持續經營", "Q4 2025＝FY2025 重編−9M2025；Q2 2026＝9M2026−Q1−Q3（Derived）；其餘" + Q3MD, t)
for per, d in (("FY2025（重編）", ns["E_FY25"]), ("2025 前三季（重編）", ns["E_9M25"]), ("2026 前三季", ns["E_9M26"])):
    for k, v in d.items(): f("調整後 EBITDA：" + k, v, "US$M", per, "非 IFRS（公司定義）", Q3MD + "；" + Q1PR)
f("TTM 營收（Q4 2025 至 Q3 2026）", 7524, "US$M", "TTM 至 2026-09-30", "持續經營", "四季相加（Derived）", "Derived")
f("TTM 調整後 EBITDA", 2827, "US$M", "TTM 至 2026-09-30", "非 IFRS", "FY2025 重編−9M2025＋9M2026（Derived；與公司 LTM 一致）", "Derived")
f("有機營收成長（合併）", 0.10, "比例", "Q3 2026", "公司定義", Q3PR); f("經常性營收有機成長", 0.08, "比例", "Q3 2026", "公司定義", Q3PR); f("交易型營收有機成長", 0.23, "比例", "Q3 2026", "公司定義", Q3PR)
f("經常性營收占 9M2026 營收", 0.85, "比例", "2026 前三季", "公司揭露 4,814÷5,651", Q3MD)
f("GenAI 產品占 ACV 比例", 0.34, "比例", "Q3 2026 期末", "公司 CFO 口述；定義與涵蓋範圍未揭露", "Q3 2026 法說逐字稿（webull 轉錄；單一來源）", "Interested-party", "公司自揭 KPI")
f("GenAI 產品占 ACV 比例", 0.24, "比例", "Q3 2025 期末", "同上", "Q3 2026 法說逐字稿（年增比較）", "Interested-party", "公司自揭 KPI")
f("GenAI 產品占 ACV 比例", "30% 或 32%", "比例", "Q2 2026 期末", "兩處逐字稿不一致，未裁定", "Q2 2026 法說逐字稿與第三方頁面", "Interested-party", "公司自揭 KPI")
f("CoCounsel Legal 活躍用戶月增", ">60%", "比例", "2026-09 對 2026-08", "公司口述", "Q3 2026 法說逐字稿", "Interested-party", "公司自揭 KPI")
f("營業利益（持續經營）", 1823, "US$M", "FY2025（重編）", "IFRS；四季 488＋365＋517＋453", Q3MD + " 附錄 C", "Derived")
f("營業利益（持續經營）", 1471, "US$M", "2026 前三季", "IFRS", Q3MD)
for lab, v, p in (("軟體攤銷", 596, "2026 前三季"), ("其他無形資產攤銷", 72, "2026 前三季"), ("折舊", 75, "2026 前三季"), ("軟體攤銷", 720, "FY2025（重編）"), ("其他無形資產攤銷", 98, "FY2025（重編）"), ("折舊", 103, "FY2025（重編）")):
    f(lab, v, "US$M", p, "IFRS", Q3MD)
f("其他營業利得", 72, "US$M", "2026 前三季", "IFRS", Q3MD); f("資本支出（現金）", 632, "US$M", "FY2025（重編）", "現金流量表", Q3MD); f("資本支出（現金）", 508, "US$M", "2026 前三季", "現金流量表", Q3MD)
f("自由現金流（公司定義）", 1950, "US$M", "FY2025", "非 IFRS", Q4PR); f("自由現金流（公司定義）", 1467, "US$M", "2026 前三季", "非 IFRS", Q3PR)
f("併購支出", 843, "US$M", "FY2025", "現金", "2025 年報現金流量表"); f("併購支出", 261, "US$M", "2026 前三季", "現金", Q3MD)
f("股票薪酬", 111, "US$M", "FY2025", "IFRS", "2025 年報 Note 26"); f("股票薪酬", 106, "US$M", "2026 前三季", "IFRS", Q3MD)
f("現金及約當現金", 1394, "US$M", "2026-09-30", "IFRS", Q3MD); f("債務總額", 3812, "US$M", "2026-09-30", "含 2026-09 新發 20 億", Q3MD); f("租賃負債（IFRS 16）", 228, "US$M", "2026-09-30", "流動 63＋非流動 165", Q3MD)
f("淨債務（公司定義）", 2747, "US$M", "2026-09-30", "約 1.0 倍 EBITDA", Q3PR); f("遞延營收", 1191, "US$M", "2026-09-30", "IFRS", Q3MD)
f("普通股流通股數", 433.5, "M股", "2026-10-30", "股份合併後", Q3PR); f("RSU／PSU", 1.448, "M股", "2025-12-31", "TRSU 916 千＋PRSU 532 千", "2025 年報 Note 26"); f("選擇權", "1.196M 股；加權履約價 115.75", "M股／US$", "2025-12-31", "", "2025 年報 Note 26")
f("季股利（年化 2.62）", 0.655, "US$/股", "2026 Q4 宣告", "2026-12-10 付息；除息日 2026-11-18", Q3PR)
f("Global Print 51% 出售", 500, "US$M", "2026-10-01 交割", "總收入約；稅與成本未揭露；保留 49%；權利金 Professional 營收 20%", Q3PR + "；Q3 2026 MD&A")
f("買回（2026-07 完成）", "600M；6.2M 股；均價 97.48", "US$M", "2026 Q3", "", Q3PR)
f("2026 全年指引：總營收成長", "約 9.5%（有機 8.5–9.0%）", "比例", "FY2026", "公司指引（2026-11-03）；只作參照，不作基準", Q3PR, "Interested-party", "公司對自身指引")
f("2026 全年指引：調整後 EBITDA 利益率", "約 39%", "比例", "FY2026", "同上", Q3PR, "Interested-party", "公司對自身指引")
f("2026 全年指引：Corporate Center 成本", "190–195", "US$M", "FY2026", "同上", Q3PR, "Interested-party", "公司對自身指引")
f("2026 全年指引：自由現金流", "約 2,100", "US$M", "FY2026", "同上", Q3PR, "Interested-party", "公司對自身指引")
f("Harvey ARR", ">400", "US$M", "2026-09", "競品；估值 156 億美元；客戶 3,000+", "The Next Web 2026-09-09", "Interested-party", "新創公司自揭／媒體轉述")
f("Anthropic 法律外掛發布日 TRI 股價跌幅", ">17%", "比例", "2026-02-03", "多倫多交易所日內", "Morningstar／Dow Jones", "Verified")
f("TRI 收盤價", 111.72, "US$", "2026-11-27", "Nasdaq 掛牌；單一來源", "Quiver Quantitative 歷史價頁", "Verified")
f("TRI 5 年 Beta", 0.20, "—", "2026-10-26", "單一來源；Yahoo 無值", "StockAnalysis statistics", "Verified")
f("賣方目標價平均", 121.79, "US$", "2026-10-22", "18 位分析師；低 100／高 146；財報前", "StockAnalysis（S&P Global 資料）", "Interested-party", "賣方研究")
f("2026 EPS 共識（調整後）", 4.43, "US$", "2026-10-20", "財報前、重編前口徑", "StockAnalysis", "Interested-party", "賣方研究")
f("相對倍數（僅 PS 讀數）", 0.9246, "倍", "2026-12-24", "PSG 剔除出售事業的季後有效點不足 12，不進基準", "software_ai/data/relmult_hist/out/thomsonreuters.json", "Derived")
f("同業中位 P/S", 6.845, "倍", "2026-11-27（RELX、WKL 為 2026-10-23；FDS 為 2026-11-20）", "6 家", "software_ai/data/relmult_hist/out/peer_ps_20261127_thomsonreuters.json", "Derived")
with open(os.path.join(HERE, "data", "facts_thomsonreuters.csv"), "w", encoding="utf-8-sig", newline="") as fh:
    w = csv.writer(fh); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(rows)
print(len(rows), "列")
