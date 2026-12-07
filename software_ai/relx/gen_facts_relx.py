#!/usr/bin/env python3
"""由 build_relx.py 的歷史常數、Q 頁與 In 頁輸入產生 data/facts_relx.csv（逐列：指標,數值,單位,期間,口徑,出處,擷取日,標記,來源誘因）。
做法：在暫存位置執行一次 build_relx.py（不寫入 dist），讀其命名空間的 Q 頁與 INP／SC，確保研究包與模型輸入一致。
用法：python3 gen_facts_relx.py"""
import csv, datetime, os, runpy, sys, tempfile
HERE = os.path.dirname(os.path.abspath(__file__))
tmp = os.path.join(tempfile.mkdtemp(), "raw.xlsx")
sys.argv = [os.path.join(HERE, "build_relx.py"), tmp]
ns = runpy.run_path(os.path.join(HERE, "build_relx.py"))
D_DEF = "2026-12-07"
def dday(src): return "2026-12-06" if "2026-12-06" in src else D_DEF
rows = []
def f(m, v, u, p, k, s, t, inc=""):
    rows.append([m, v, u, p, k, s, dday(s), t, inc])
Q, YR = ns["Q"], ns["YR"]
# Q 頁年度列（B..F＝FY2021..FY2025，皆為常數；公式列與核對列略過）
r = 4
while r <= Q.max_row:
    lab = Q.cell(r, 1).value
    if lab == "半年（£M）": break
    if lab and Q.cell(r, 7).value and not str(lab).startswith("核對"):
        for j, y in enumerate(YR):
            v = Q.cell(r, 2 + j).value
            if isinstance(v, (int, float)):
                f(str(lab), v, Q.cell(r, 7).value, y, "IFRS；2023、2024 為 2025 年報重編後" if y in ("FY2023", "FY2024") else "IFRS", Q.cell(r, 8).value, Q.cell(r, 9).value, Q.cell(r, 10).value or "")
    r += 1
# 半年表
H126 = ns["H126"]
for k in ns["SEGK"]:
    for per, v, t in (("H1 2025", ns["H1_25"][k], "Verified"), ("H1 2026", ns["H1_26"][k], "Verified"), ("H2 2025", ns["H2_25"][k], "Derived")):
        f("半年營收：" + ns["LAB"][k], v, "£M", per, "IFRS", H126 + ("；H2 2025＝FY2025 − H1 2025" if t == "Derived" else ""), t)
    for per, v, t in (("H1 2025", ns["A1_25"][k], "Verified"), ("H1 2026", ns["A1_26"][k], "Verified"), ("H2 2025", ns["A2_25"][k], "Derived")):
        f("半年調整後營業利益：" + ns["LAB"][k], v, "£M", per, "非 IFRS（公司定義）", H126 + ("；H2 2025＝FY2025 − H1 2025" if t == "Derived" else ""), t)
f("半年營收：合併", ns["REV_H1_25"], "£M", "H1 2025", "IFRS", H126, "Verified"); f("半年營收：合併", ns["REV_H1_26"], "£M", "H1 2026", "IFRS", H126, "Verified")
f("半年調整後營業利益：合計", ns["AOP_H1_25"], "£M", "H1 2025", "非 IFRS", H126, "Verified"); f("半年調整後營業利益：合計", ns["AOP_H1_26"], "£M", "H1 2026", "非 IFRS", H126, "Verified")
f("TTM 營收（H2 2025＋H1 2026）", sum(ns["TTM_REV"].values()), "£M", "TTM 至 2026-06-30", "IFRS", "H2 2025 加 H1 2026（Derived）", "Derived")
for lab, d in (("2026 前九個月基礎營收成長", ns["UG9M"]), ("2026 上半年基礎營收成長", ns["UGH1"])):
    for k, v in d.items():
        f(lab + "：" + (ns["LAB"].get(k, "合併")), v, "比例", "2026 前九個月" if "九" in lab else "2026 上半年", "公司定義（固定匯率、排除併購與處分）", ns["TU10"] if "九" in lab else H126, "Verified")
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
TU = ns["TU10"]
f("Token 成本占整體成本基礎比例", "<1%", "比例", "2026-07-23", "CFO 口述", H126 + "（CFO 法說陳述，逐字稿）", "Interested-party", "公司自揭陳述")
f("美國市場 Lexis+ AI 採用（營收加權）", ">50%", "比例", "2026-10-22", "CFO 口述；定義與涵蓋範圍未揭露", TU, "Interested-party", "公司自揭陳述")
f("ADS 比例", "1 ADS＝1 普通股", "—", "—", "NYSE：RELX", "2025 年度 Form 20-F 封面；2025 年報 Shareholder Information", "Verified")
f("賣方共識 2026 EPS（調整後）", 1.42, "英鎊", "2026", "16 位分析師；高 1.51、低 1.39", "StockAnalysis（S&P Global 資料）2026-11-25", "Interested-party", "賣方預估")
f("賣方共識 2026 營收", 10100, "£M", "2026", "共識口徑未驗", "StockAnalysis 2026-11-25", "Interested-party", "賣方預估")
f("賣方平均目標價", 45.9, "US$/ADR", "2026-11-25", "4 家；低 31、高 57、中位 49.7", "StockAnalysis 2026-11-25", "Interested-party", "賣方預估")
f("Beta（5 年）", 0.28, "—", "2026-10-26", "StockAnalysis", "StockAnalysis 統計頁", "Verified")
f("Beta（5 年月）", 0.26, "—", "2026-09-16", "Yahoo Finance", "Yahoo Finance 頁面快取", "Verified")
f("英國 10 年期公債殖利率", 0.0518, "比例", "2026-12-04", "單一非官方來源", "Trading Economics 英國 10 年期公債頁（2026-12-07 擷取）", "Interested-party", "單一非官方來源，未與官方數據交叉核對")
out = os.path.join(HERE, "data", "facts_relx.csv")
with open(out, "w", encoding="utf-8-sig", newline="") as fh:
    w = csv.writer(fh); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(rows)
print("facts_relx.csv", len(rows), "列")
