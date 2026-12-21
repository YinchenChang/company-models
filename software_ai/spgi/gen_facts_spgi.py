#!/usr/bin/env python3
"""由 build_spgi.py 的歷史常數、Q 頁與 In 頁輸入產生 data/facts_spgi.csv（逐列：指標,數值,單位,期間,口徑,出處,擷取日,標記,來源誘因）。
做法：在暫存位置執行一次 build_spgi.py（不寫入 dist），讀其命名空間的 Q 頁與 INP／SC，確保研究包與模型輸入一致。
用法：python3 gen_facts_spgi.py"""
import csv, datetime, os, runpy, sys, tempfile
HERE = os.path.dirname(os.path.abspath(__file__))
tmp = os.path.join(tempfile.mkdtemp(), "raw.xlsx")
sys.argv = [os.path.join(HERE, "build_spgi.py"), tmp]
ns = runpy.run_path(os.path.join(HERE, "build_spgi.py"))
D_DEF = "2026-12-21"
rows = []
def f(m, v, u, p, k, s, t, inc=""):
    rows.append([m, v, u, p, k, s, D_DEF, t, inc])
Q, YR = ns["Q"], ns["YR"]
# Q 頁年度列（B..D＝FY2023..FY2025；E 單位、F 來源、G 標記；公式列與核對列略過）
r = 4
while r <= Q.max_row:
    lab = Q.cell(r, 1).value
    if lab and str(lab).startswith("單季"): break
    if lab and Q.cell(r, 5).value and not str(lab).startswith(("核對", "對照：Engineering")):
        for j, y in enumerate(YR):
            v = Q.cell(r, 2 + j).value
            if isinstance(v, (int, float)):
                f(str(lab), v, Q.cell(r, 5).value, y, "US GAAP；持續經營" if "持續經營" in str(lab) or "重編" in str(lab) else "US GAAP；當年申報", Q.cell(r, 6).value, Q.cell(r, 7).value or "")
    r += 1
# 單季表（常數）
RC6, ER3 = ns["RC6"], ns["ER3"]
for nm, dd, src, t in (("Q4 2025", ns["Q4_25"], RC6, "Verified"), ("Q1 2026", ns["Q1_26"], RC6, "Verified"), ("Q2 2026", ns["Q2_26"], "9M 2026 − Q1 − Q3（Derived）", "Derived"), ("Q3 2026", ns["Q3_26"], ER3, "Verified"), ("9M 2026", ns["M9_26"], ER3, "Verified"), ("9M 2025", ns["M9_25"], ER3, "Verified")):
    for k, v in dd.items():
        f("單季營收：" + ns["LAB"].get(k, "分部間沖銷"), v, "US$M", nm, "US GAAP；持續經營、重編後", src, t)
for nm, dd, src, t in (("Q4 2025", ns["AQ4_25"], RC6, "Verified"), ("Q1 2026", ns["AQ1_26"], RC6, "Verified"), ("Q2 2026", ns["AQ2_26"], "9M 2026 − Q1 − Q3（Derived）", "Derived"), ("Q3 2026", ns["AQ3_26"], ER3, "Verified"), ("9M 2026", ns["AM9_26"], ER3, "Verified"), ("9M 2025", ns["AM9_25"], ER3, "Verified")):
    for k, v in dd.items():
        f("調整後營業利益：" + ns["LAB"].get(k, {"cc": "公司未分配費用", "eq": "OSTTRA 權益法收益"}.get(k, k)), v, "US$M", nm, "非 GAAP（公司定義）；持續經營、重編後", src, t)
f("TTM 營收（Q4 2025＋9M 2026）", ns["TTM_TOT"], "US$M", "TTM 至 2026-09-30", "US GAAP；持續經營", "FY2025 13,589 − 9M 2025 10,117 ＋ 9M 2026 11,074（Derived）", "Derived")
# 輸入頁（In）：基準值，區間寫在口徑欄
for key, label, unit, lo, base, hi, tag, src, inc in ns["INP"]:
    if isinstance(base, (datetime.date, datetime.datetime)): base = base.isoformat()[:10]
    rng = ""
    if isinstance(lo, (int, float)) and isinstance(hi, (int, float)): rng = "區間 %g–%g" % (lo, hi)
    elif isinstance(hi, (int, float)): rng = "高端 %g" % hi
    f("輸入 %s：%s" % (key, label), base, unit, "基準", rng, src, tag, inc)
for key, (label, unit, a, b, c, tag, src, inc) in ns["SC"].items():
    f("情境輸入 %s：%s" % (key, label), "A %g／B %g／C %g" % (a, b, c), unit, "情境", "A／B／C", src, tag, inc)
# 補：本研究其他逐字事實（不在模型輸入內）
TK = "Q3 2026 法說會逐字稿（2026-10-27；TradingKey 轉載）"
f("AI 產品對 MI 成長的貢獻", "約 0.5 個百分點", "比例", "2026", "管理層口述", TK, "Interested-party", "公司自揭陳述")
f("AI 客戶 ACV 成長相對非 AI 客戶", "約 1.8 倍（Energy 約 3 倍）", "倍", "2026", "管理層口述；定義未揭露", TK, "Interested-party", "公司自揭陳述")
f("API 呼叫量年增", ">4,000%", "比例", "2026 Q3", "管理層口述；基期未揭露", TK, "Interested-party", "公司自揭陳述")
f("MCP 伺服器上線範圍", "Ratings、Energy、Visible Alpha 資料", "—", "2026", "管理層口述", TK, "Interested-party", "公司自揭陳述")
f("MI ACV 成長", "約 6.5%", "比例", "2026 Q3", "管理層口述", TK, "Interested-party", "公司自揭陳述")
f("Capital IQ 與相關資料（Kensho Data & Platforms 主要部分）策略檢討", "2026-10-27 宣布", "—", "2026-10-27", "未定時間表與結果", ER3, "Verified")
f("連結 S&P DJI 指數的 ETF 資產規模", "約 6.5 兆美元", "US$", "2026-09-30", "公司揭露", ER3, "Interested-party", "公司自揭陳述")
f("Mobility 分拆", "2026-07-01 完成（Mobility Global，NYSE：MBGL）", "—", "2026-07-01", "自 Q3 2026 列終止營業", ns["Q3K"], "Verified")
f("賣方平均目標價", 533.14, "US$/股", "2026-12-11", "24 位分析師；共識評等 Strong Buy", "StockAnalysis 預測頁 2026-12-11", "Interested-party", "賣方預估")
f("Beta（5 年）", 1.02, "—", "2026-12-11", "StockAnalysis", "StockAnalysis 統計頁", "Verified")
f("美國 10 年期公債殖利率", 0.0498, "比例", "2026-12-18", "官方", "美國財政部 Daily Treasury Par Yield Curve Rates", "Verified")
out = os.path.join(HERE, "data", "facts_spgi.csv")
with open(out, "w", encoding="utf-8-sig", newline="") as fh:
    w = csv.writer(fh); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(rows)
print("facts_spgi.csv", len(rows), "列")
