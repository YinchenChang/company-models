#!/usr/bin/env python3
"""由 build_mongodb.py 的 Q 頁歷史資料（qdata）與本檔的補充事實，產生 data/facts_mongodb.csv。
用法：python3 software_ai/mongodb/facts_mongodb.py   （產出後以 --check <xlsx> 與 Q 頁逐格核對）"""
import csv, os, re, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
src = open(os.path.join(HERE, "build_mongodb.py"), encoding="utf-8").read()
ns = {}
sys.argv = ["x", "/tmp/_facts_unused.xlsx"]
# 取常數（URL 與標記）：build_mongodb.py 前段到 INP = [] 為止的常數區 + Q 頁 qdata
head = src[src.index('U = "https://www.sec.gov'):src.index("# ---- 市場與資本結構")]
exec("import datetime\nD0='Verified'; IP='Interested-party'; AN='Analogy'; AS='Assumed'; DE='Derived'\n" + head, ns)
qs = src.index("SBCSRC = "); qe = src.index("\n]\n", qs) + 3
exec(src[qs:qe], ns)
qdata = ns["qdata"]
DATE = "2026-11-29"
rows = []
for key, lab, a, b, c, unit, srcs, tag, inc in qdata:
    for per, v in (("FY2024（2023-02-01～2024-01-31）", a), ("FY2025（2024-02-01～2025-01-31）", b), ("FY2026（2025-02-01～2026-01-31）", c)):
        if v is None: continue
        rows.append([lab, v, unit, per, "非 GAAP（公司定義）" if tag in ("Interested-party",) else "GAAP／現金流量表", srcs, DATE, tag, inc])
IP, D0, DE = "Interested-party", "Verified", "Derived"
Q2PR, Q1PR, Q2Q, K26, PR4, PR24, PR23, IDAY = (ns[k] for k in ("Q2PR", "Q1PR", "Q2Q", "K26", "PR4", "PR24", "PR23", "IDAY"))
def add(lab, v, unit, per, basis, s, tag, inc=""): rows.append([lab, v, unit, per, basis, s, DATE, tag, inc])
Q2 = "FY2027 Q2（2026-05-01～2026-07-31）"; Q1 = "FY2027 Q1（2026-02-01～2026-04-30）"
for lab, v in (("合併營收", 771.773), ("Subscription revenue", 747.147), ("Services revenue", 24.626), ("Atlas-related revenue", 565.916), ("EA and other（Other subscription）", 181.231), ("非 GAAP 營業利益", 185.878), ("公司口徑自由現金流", 137.6), ("剩餘履約義務 RPO", 1519.2), ("目前 RPO（cRPO）", 797.3)):
    add(lab, v, "US$M", Q2, "非 GAAP（公司定義）" if "非 GAAP" in lab or "自由現金流" in lab else "GAAP", Q2PR + "；" + Q2Q, IP if ("非 GAAP" in lab or "自由" in lab) else D0, "公司定義之非 GAAP 數字" if ("非 GAAP" in lab or "自由" in lab) else "")
add("GAAP 營業利益", 28.4, "US$M", Q2, "GAAP", Q2PR, D0)
add("Atlas 占營收比例", 0.73, "比例", Q2, "公司揭露（約）", Q2PR, D0)
add("RPO 年增", 0.91, "比例", Q2, "公司揭露", Q2PR, IP, "公司自揭")
add("客戶總數", 70600, "家（以上）", Q2, "公司揭露", Q2PR, D0)
add("Atlas 客戶數", 69300, "家（以上）", Q2, "公司揭露", Q2PR, D0)
add("年化營收超過 10 萬美元之客戶", 2999, "家", Q2, "公司揭露", Q2PR, D0)
for lab, v in (("合併營收", 687.616), ("Atlas-related revenue", 512.466), ("EA and other", 153.672), ("Services revenue", 21.478), ("非 GAAP 營業利益", 123.171)):
    add(lab, v, "US$M", Q1, "GAAP" if "非" not in lab else "非 GAAP（公司定義）", Q1PR, D0 if "非" not in lab else IP)
Q3 = "FY2026 Q3（2025-08-01～2025-10-31）"; Q4 = "FY2026 Q4（2025-11-01～2026-01-31）"
add("合併營收（Derived：FY2026 全年−Q1、Q2、Q4 或 6M 欄推得）", 628.309, "US$M", Q3, "GAAP", "Derived：" + K26 + " 與季度新聞稿", DE)
add("Atlas-related revenue（Derived）", 470.399, "US$M", Q3, "GAAP", "Derived（同上）", DE)
add("EA and other（Derived）", 138.668, "US$M", Q3, "GAAP", "Derived（同上）", DE)
add("EA and other（Q4 FY26；Derived）", 170.496, "US$M", Q4, "GAAP", "Derived（同上）", DE)
add("員工數（期末）", 5636, "人", "FY2026 期末", "公司揭露", K26 + " Item 1", D0)
for per, v in (("FY2026", 0.73), ("FY2025", 0.70), ("FY2024", 0.66)): add("Atlas 占營收比例", v, "比例", per, "公司揭露（約）", K26, D0)
G = "FY2027（2026-02-01～2027-01-31）指引"
for lab, v, u in (("FY2027 營收指引低", 2990, "US$M"), ("FY2027 營收指引高", 3030, "US$M"), ("FY2027 非 GAAP 營業利益指引低", 616.3, "US$M"), ("FY2027 非 GAAP 營業利益指引高", 636.3, "US$M"), ("FY2027 非 GAAP EPS 指引低", 6.39, "US$"), ("FY2027 非 GAAP EPS 指引高", 6.58, "US$"), ("Q3 FY27 營收指引低", 756, "US$M"), ("Q3 FY27 營收指引高", 761, "US$M"), ("Q3 FY27 非 GAAP 營業利益指引低", 152, "US$M"), ("Q3 FY27 非 GAAP 營業利益指引高", 156, "US$M")):
    add(lab, v, u, G, "公司指引（2026-09-01 發布，2026-09-28 重申）", Q2PR, IP, "公司指引")
I2 = "Investor Day 2026-09-29"
for lab, v, u in (("Atlas ARR", 2281, "US$M"), ("Enterprise Advanced ARR", 605, "US$M"), ("AI 原生客戶數", 2200, "家（以上）")):
    add(lab, v, u, I2, "公司揭露", IDAY, IP, "公司自揭，定義未公開")
add("AI 原生客戶占 Atlas 營收比例", "低個位數百分比", "文字", I2, "公司揭露（無數值）", IDAY, IP, "公司自揭；同期 AI 原生 Atlas 營收年增 165%")
add("有 AI 用例客戶占 Atlas ARR 比例", 0.40, "比例（約）", I2, "公司揭露", IDAY, IP, "公司自揭")
add("中期目標：營收年增", "20% 以上（約 3 年）", "文字", I2, "公司目標（先前：高十位數）", IDAY, IP, "公司目標")
add("中期目標：Atlas 年增", "20% 以上（先前：中二十位數）", "文字", I2, "公司目標", IDAY, IP, "公司目標")
add("中期目標：非 GAAP 營業利益率", "每年 +100–200 bps", "文字", I2, "公司目標", IDAY, IP, "公司目標")
add("中期目標：FCF 轉換率", "80–100%（占非 GAAP 營業利益）", "文字", I2, "公司目標", IDAY, IP, "公司目標")
add("中期目標：EA ARR 年增", "10% 以上", "文字", I2, "公司目標", IDAY, IP, "公司目標")
B = "2026-07-31"
for lab, v, u, s in (("現金及約當現金", 1002.401, "US$M", Q2Q), ("短期投資", 1408.853, "US$M", Q2Q), ("融資租賃負債", 26.418, "US$M", Q2Q), ("營業租賃負債", 28.595, "US$M", Q2Q), ("流通股數（2026-08-28）", 80.556341, "M股", Q2Q + " 封面"), ("未歸屬 RSU", 4.632876, "M股", Q2Q), ("在外選擇權（履約價 10.22 美元）", 0.081134, "M股", Q2Q), ("未歸屬高階主管 PSU", 0.206905, "M股", Q2Q)):
    add(lab, v, u, B, "GAAP", s, D0)
add("借款或可轉債", 0, "US$M", B, "GAAP", Q2Q + "（資產負債表無此列）", D0)
add("庫藏股買回：上半年 FY27", 200, "US$M", "FY2027 上半年", "GAAP", Q2Q + "；平均價 300.10 美元；授權 10 億美元，剩餘 399.7M", D0)
add("Voyage AI 併購（2025-02-17 交割）公允價值", 160.9, "US$M", "FY2026", "GAAP", K26, D0)
add("賣方平均目標價（41 家）", 453.65, "US$", "2026-11-08 頁面更新", "共識", "https://stockanalysis.com/stocks/mdb/forecast/", IP, "賣方利益")
add("賣方平均目標價（40 家；S&P 經 StockAnalysis）", 449.74, "US$", "2026-10-13", "共識（中位 462.50；區間 272.64–565.00）", "https://stockanalysis.com/stocks/mdb/forecast/", IP, "賣方利益")
add("FY2027 共識營收", 3030, "US$M", "FY2027", "共識", "https://stockanalysis.com/stocks/mdb/forecast/", IP, "賣方利益")
add("FY2027 共識非 GAAP EPS", 6.54, "US$", "FY2027", "共識", "https://stockanalysis.com/stocks/mdb/forecast/", IP, "賣方利益")
add("FY2028 共識營收（由年增率反推，約）", 3600, "US$M", "FY2028", "共識（推算）", "https://stockanalysis.com/stocks/mdb/forecast/", IP, "賣方利益；推算值")
add("FY2028 共識非 GAAP EPS（由年增率反推，約）", 7.85, "US$", "FY2028", "共識（推算）", "https://stockanalysis.com/stocks/mdb/forecast/", IP, "賣方利益；推算值")
add("Beta（5 年，月；StockAnalysis）", 1.74, "倍", "2026-11", "市場資料", "https://stockanalysis.com/stocks/mdb/statistics/", D0)
add("Beta（5Y Monthly；Yahoo Finance）", 1.75, "倍", "約 2026-10-29（頁面日）", "市場資料（第二來源；與 StockAnalysis 是否同源未驗證）", "https://finance.yahoo.com/quote/MDB/key-statistics/", D0)
add("收盤價（2026-11-27）", 320.12, "US$", "2026-11-27", "市場資料（單一來源）", ns["SA"] if "SA" in ns else "Quiver Quant", D0)
ITEM502 = "8-K Item 5.02，accession 0001628280-26-063657（報告日 2026-09-24）"
add("執行長異動：Chirantan Desai 辭任", "2026-09-28 生效；非因與公司在營運、政策或實務上的任何分歧", "日期與事實", "2026-09-28", "事件（法定申報）", ITEM502, D0)
add("執行長異動：董事會任命 Dev Ittycheria 為臨時總裁兼執行長", "董事會 2026-09-26 任命，2026-09-28 生效；薪酬沿用 2025-10-29 Advisory Agreement", "日期與事實", "2026-09-26／2026-09-28", "事件（法定申報）", ITEM502, D0)
add("執行長異動時公司重申指引", "同時重申 Q3 與全年指引", "事實", "2026-09-24 申報", "事件（法定申報；指引為公司定義）", ITEM502, IP, "公司自揭")
add("MongoDB 9.0 與 Atlas Infinite 發布", "2026-09-29", "日期", "2026-09-29", "事件", IDAY, IP, "公司發布")
add("Firebolt 收購公告", "2026-11-17", "日期", "2026-11-17", "事件（未交割；價格未揭露）", "8-K 2026-11-17 部落格附件", D0)
add("證券集體訴訟 Baxter v. MongoDB", "2026-05-01 駁回動議部分獲准", "日期", "2026-05-01", "事件（重審動議待決）", K26 + " 與 10-Q 法律程序", D0)
with open(os.path.join(HERE, "data/facts_mongodb.csv"), "w", encoding="utf-8-sig", newline="") as f:
    w = csv.writer(f); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(rows)
print("facts", len(rows))
