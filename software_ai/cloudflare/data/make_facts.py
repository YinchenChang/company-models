#!/usr/bin/env python3
"""由 build_cloudflare.py 的歷史資料表與下列補充事實，產生 facts_cloudflare.csv（一個數字一列）。
用法：python3 software_ai/cloudflare/data/make_facts.py"""
import csv, importlib.util, os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("bc", os.path.join(os.path.dirname(HERE), "build_cloudflare.py"))
bc = importlib.util.module_from_spec(spec); spec.loader.exec_module(bc)
D0 = "2026-11-29"
rows = []
def add(name, val, unit, period, basis, src, tag, inc=""):
    rows.append([name, val, unit, period, basis, src, D0, tag, inc])
def ev(v):
    return eval(v[1:]) if isinstance(v, str) and v.startswith("=") and not v.startswith("=h_") else v
GAAP = {"ngebit", "sbc", "amort", "ngni", "ngeps", "ngsh", "gp_ng", "lc"}
for k, item, unit, vals, tag, src, inc in bc.HIST:
    for y, v in vals.items():
        add(item, ev(v), unit, f"FY{y}", "non-GAAP／公司自訂" if k in GAAP else "GAAP／現金流量表", bc.ASRC if src == bc.ASRC else bc._s(src), tag, inc)
for k, item, unit, a, b, q, flow, tag, inc in bc.Q9:
    for per, v in (("2025 前九個月", a), ("2026 前九個月", b), ("Q3 2026", q)):
        if v is not None: add(item, v, unit, per, "non-GAAP／公司自訂" if k in GAAP else "GAAP／現金流量表", bc.SRC["R26Q3"] + "；" + bc.SRC["Q26Q3"], tag, inc)
for k, item, v in bc.Q9_BAL:
    add(item, v, "US$M", "2026-09-30" if k != "cashq2" else "2026-06-30", "資產負債表", bc.SRC["Q26Q3"] if k != "cashq2" else bc.SRC["R26Q2"], "Verified")
CO = bc.INC_CO
extra = [
 ("Q2 2026 營收", 696.061, "US$M", "Q2 2026", "GAAP", bc.SRC["R26Q2"], "Verified", ""),
 ("Q2 2025 營收", 512.316, "US$M", "Q2 2025", "GAAP", bc.SRC["R26Q2"], "Verified", ""),
 ("上半年 2026 營收", 1335.816, "US$M", "2026 上半年", "GAAP", bc.SRC["R26Q2"], "Verified", ""),
 ("Q4 2025 營收", 614.507, "US$M", "Q4 2025", "GAAP", bc.SRC["R25Q4"], "Verified", ""),
 ("Q4 2024 營收", 459.946, "US$M", "Q4 2024", "GAAP", bc.SRC["R25Q4"], "Verified", ""),
 ("Q4 2025 non-GAAP 營業利益", 89.597, "US$M", "Q4 2025", "non-GAAP／公司自訂", bc.SRC["R25Q4"], "Interested-party", CO),
 ("Q4 2024 non-GAAP 營業利益", 67.247, "US$M", "Q4 2024", "non-GAAP／公司自訂", bc.SRC["R25Q4"], "Interested-party", CO),
 ("Q2 2026 non-GAAP 營業利益", 96.111, "US$M", "Q2 2026", "non-GAAP／公司自訂", bc.SRC["R26Q2"], "Interested-party", CO),
 ("Q3 2026 營收年增", 0.39, "比例", "Q3 2026", "GAAP", bc.SRC["R26Q3"], "Verified", ""),
 ("Q3 2026 GAAP 營業毛利率", 0.712, "比例", "Q3 2026", "GAAP", bc.SRC["R26Q3"], "Verified", ""),
 ("大客戶數（年化營收 100 千美元以上）", 5006, "個", "2026-09-30", "公司自訂", bc.SRC["Q26Q3"], "Interested-party", "公司自訂指標，口徑為年化營收"),
 ("大客戶數（上年同期）", 4009, "個", "2025-09-30", "公司自訂", bc.SRC["Q26Q3"], "Interested-party", "公司自訂指標"),
 ("淨留存率（dollar-based net retention）", 1.22, "比例", "Q3 2026", "公司自訂", bc.SRC["Q26Q3"], "Interested-party", "公司自訂指標；上年同期 119%"),
 ("剩餘履約義務 RPO", 2876.8, "US$M", "2026-09-30", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", "約 65% 於 12 個月內認列"),
 ("剩餘履約義務 RPO", 2495.8, "US$M", "2025-12-31", "GAAP 附註", bc.SRC["K25"], "Verified", "約 63% 於 12 個月內認列"),
 ("付費客戶數（公司 2026 年起停止揭露）", 332466, "個", "2025-12-31", "公司自訂", bc.SRC["K25"], "Interested-party", "公司自訂指標"),
 ("重組計畫預估總費用上限", 165, "US$M", "2026-05-07 公告", "公司公告", bc.SRC["Q26Q3"], "Interested-party", CO),
 ("重組影響人力比例", 0.20, "比例", "2026-05-07 公告", "公司公告（>1,100 人）", bc.SRC["Q26Q3"], "Interested-party", CO),
 ("2030 年可轉債本金（零息）", 2000, "US$M", "2026-09-30", "GAAP 附註；換股價約 247.67（轉換率 4.0376／千美元）", bc.SRC["Q26Q3"], "Verified", ""),
 ("2031 年可轉債本金（零息）", 2500, "US$M", "2026-09-30", "GAAP 附註；換股價約 496.94（轉換率 2.0123／千美元）", bc.SRC["Q26Q3"], "Verified", ""),
 ("Capped call 上限價：2030 年票", 469.73, "US$", "2026-09-30", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("Capped call 上限價：2031 年票", 854.12, "US$", "2026-09-30", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("可轉債公允價值：2030 年票", 3153.1, "US$M", "2026-09-30", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("可轉債公允價值：2031 年票", 2555.7, "US$M", "2026-09-30", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("循環信用額度（未動用）", 400, "US$M", "2026-09-30", "GAAP 附註；利差 1.75%–2.50%", bc.SRC["Q26Q3"], "Verified", ""),
 ("流通股：Class A", 325.094, "百萬股", "2026-10-22", "10-Q 封面", bc.SRC["Q26Q3"], "Verified", ""),
 ("流通股：Class B", 33.298, "百萬股", "2026-10-22", "10-Q 封面", bc.SRC["Q26Q3"], "Verified", ""),
 ("未歸屬 RSU／PSU", 10.330, "百萬股", "2025-12-31", "10-K 附註（期末數，10-Q 未揭露）", bc.SRC["K25"], "Verified", ""),
 ("選擇權在外股數", 5.661, "百萬股", "2025-12-31", "10-K 附註；加權平均行使價 31.56", bc.SRC["K25"], "Verified", ""),
 ("未認列股票薪酬：RSU／PSU", 1122.3, "US$M", "2026-09-30", "10-Q 附註（2.9 年）", bc.SRC["Q26Q3"], "Verified", ""),
 ("美國聯邦淨營業虧損", 1859.1, "US$M", "2025-12-31", "10-K 所得稅附註", bc.SRC["K25"], "Verified", ""),
 ("2026-10 新簽運算與機房承諾（未折現；3–10 年）", 461.1, "US$M", "2026-10", "10-Q 期後事項", bc.SRC["Q26Q3"], "Verified", ""),
 ("地區別營收：美國（2026 前九個月）", 1078.189, "US$M", "2026 前九個月", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("地區別營收：EMEA（2026 前九個月）", 564.952, "US$M", "2026 前九個月", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("地區別營收：APAC（2026 前九個月）", 309.747, "US$M", "2026 前九個月", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("地區別營收：其他（2026 前九個月）", 165.441, "US$M", "2026 前九個月", "GAAP 附註", bc.SRC["Q26Q3"], "Verified", ""),
 ("FY2026 Q4 營收指引", "845–846", "US$M", "Q4 2026", "公司指引", bc.SRC["R26Q3"], "Interested-party", CO),
 ("FY2026 Q4 non-GAAP 營業利益指引", "156–157", "US$M", "Q4 2026", "公司指引", bc.SRC["R26Q3"], "Interested-party", CO),
 ("FY2026 全年營收指引", "2963–2964", "US$M", "FY2026", "公司指引（2026-11-05）", bc.SRC["R26Q3"], "Interested-party", CO),
 ("FY2026 全年 non-GAAP 營業利益指引", "462–463", "US$M", "FY2026", "公司指引", bc.SRC["R26Q3"], "Interested-party", CO),
 ("FY2026 全年 non-GAAP EPS 指引", 1.35, "US$", "FY2026", "公司指引（約 376 百萬股）", bc.SRC["R26Q3"], "Interested-party", CO),
 ("FY2026 全年營收指引（舊）", "2785–2795", "US$M", "FY2026", "公司指引（2026-02-10）", bc.SRC["R25Q4"], "Interested-party", CO),
 ("FY2026 全年營收指引（舊）", "2805–2813", "US$M", "FY2026", "公司指引（2026-05-07）", bc.SRC["TR1Q"], "Interested-party", CO),
 ("FY2026 全年營收指引（舊）", "2864–2870", "US$M", "FY2026", "公司指引（2026-08-06）", bc.SRC["R26Q2"], "Interested-party", CO),
 ("Q3 2026 營收指引（Q2 財報時）", "736–737", "US$M", "Q3 2026", "公司指引", bc.SRC["R26Q2"], "Interested-party", CO),
 ("Q2 2026 營收指引（Q1 財報時）", "664–665", "US$M", "Q2 2026", "公司指引", bc.SRC["TR1Q"], "Interested-party", CO),
 ("FY2026 網路資本支出指引占營收", "14%–15%", "比例", "FY2026", "公司指引", bc.SRC["TR1Q"], "Interested-party", CO),
 ("管理層目標：2028 年底前年化營收", 5000, "US$M", "2028", "公司目標（簡報版面混亂，配對為推定）", bc.SRC["ID26"], "Interested-party", CO),
 ("管理層長期模型：營業利益率", 0.30, "比例", "長期", "公司目標（口徑未標）", bc.SRC["ID26"], "Interested-party", CO),
 ("管理層長期模型：自由現金流率", "30%–35%", "比例", "長期", "公司目標", bc.SRC["ID26"], "Interested-party", CO),
 ("Developer ARR 年增", 1.37, "比例", "2025", "公司自訂（投影片 167）", bc.SRC["ID26"], "Interested-party", CO),
 ("開發者人數", 5.5, "百萬", "2026-03", "公司自揭（Q1 逐字稿）", bc.SRC["TR1Q"], "Interested-party", CO),
 ("開發者人數", 7.4, "百萬", "2026-06", "公司自揭（二手摘要）", bc.SRC["SAAS"], "Interested-party", bc.INC_2ND),
 ("共識 FY2027 營收（30 家）", 3890, "US$M", "2026-11-09", "賣方共識", bc.SRC["SWS"], "Interested-party", bc.INC_SELL),
 ("共識 FY2027 EPS（口徑未標）", 0.014, "US$", "2026-11-09", "賣方共識", bc.SRC["SWS"], "Interested-party", bc.INC_SELL),
 ("賣方目標價平均（30 家）", 341, "US$", "2026-11-09", "賣方共識；高 430、低 165", bc.SRC["SWS"], "Interested-party", bc.INC_SELL),
 ("賣方目標價平均（34 家）", 343.42, "US$", "2026-10-22", "資料商共識；中位 370", bc.SRC["FC"], "Interested-party", bc.INC_DATA),
 ("現價（收盤）", 296.79, "US$", "2026-11-27", "收盤價；單一來源", bc.SRC["PX"], "Verified", ""),
 ("52 週高點", 359.49, "US$", "2026-10-05", "資料商", bc.SRC["STAT"], "Verified", ""),
 ("β（原始）：StockAnalysis", 1.37, "x", "2026-11-13", "5 年月報酬", bc.SRC["STAT"], "Verified", ""),
 ("β（原始）：Yahoo Finance", 1.64, "x", "2026-10（頁面未標年份）", "5 年月報酬", bc.SRC["YF"], "Verified", ""),
 ("10 年美債殖利率", bc.RF["value"], "比例", "2026-11-25", "FRED DGS10", bc.RF["source"], "Verified", ""),
]
for e in extra: add(*e)
for k, tk, nm in bc.PEERS:
    add(f"同業 P/S：{nm}（{tk}）", bc.PSG["peers"][tk], "x", bc.PEER_DATE.get(tk, "") if hasattr(bc, "PEER_DATE") else "", "市值÷TTM 營收", "共用庫 peer_ps_20261127_cloudflare.json", "Verified", "")
add("Cloudflare 自身 P/S", bc.PSJ["companies"]["cloudflare"]["own_ps"], "x", "2026-11-27", "市值÷TTM 營收", "共用庫 peer_ps_20261127_cloudflare.json", "Verified", "")
out = os.path.join(HERE, "facts_cloudflare.csv")
with open(out, "w", encoding="utf-8-sig", newline="") as f:
    w = csv.writer(f); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(rows)
print("寫出", out, len(rows), "列")
