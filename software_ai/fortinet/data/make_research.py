#!/usr/bin/env python3
"""產生 facts_fortinet.csv（逐列紀錄）。研究包第 4 條格式（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
資料值與建置腳本共用同一份（build_fortinet.py 的 HIST、QDATA、Q26、QROWS、Q3ROWS、IN），避免兩處抄寫不一致。
用法：python3 software_ai/fortinet/data/make_research.py   （輸出同資料夾 facts_fortinet.csv）"""
import csv, datetime, os, sys
D = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(D))
import build_fortinet as B
TODAY = "2026-11-29"      # 研究包原擷取日（v0.1）；v0.2 的市場輸入列（現價、rf、同業 P/S）改標 NEWDAY
NEWDAY = "2026-12-03"
MKT = {"px", "px_date", "rf", "rf_date", "data_date", "ps_date", "psd_pa", "psd_c", "psd_z", "psd_cr", "ps_pa", "ps_c", "ps_z", "ps_cr", "tv_end"}
ROWS = []
def add(metric, val, unit, period, basis, src, tag="Verified", inc="", day=None):
    if isinstance(val, (datetime.date, datetime.datetime)): val = val.strftime("%Y-%m-%d")
    ROWS.append([metric, val, unit, period, basis, B.SRC.get(src, src), day or TODAY, tag, inc])
FYBASIS = "GAAP"
for k, item, unit, vals, tag, src, inc in B.HIST + B.EXTRA_HIST:
    for y, v in vals.items():
        if isinstance(v, str): continue
        add(item, v, unit, f"FY{y}（曆年）", FYBASIS if tag == "Verified" else "公司定義／調節", src, tag, inc)
for i, q in enumerate(("Q1", "Q2", "Q3", "Q4")):
    for k, lab in (("prod", "Product 營收"), ("svc", "Service 營收"), ("rev", "合併營收"), ("ebit", "GAAP 營業利益"), ("ngebit", "Non-GAAP 營業利益"), ("bill", "Billings")):
        tag = "Interested-party" if k in ("ngebit", "bill") else "Verified"
        add(lab, B.QDATA[k][i], "US$M", f"2025 {q}", "季度", B.QSRC, tag, B.INC_CO if tag != "Verified" else "")
for i, q in enumerate(("Q1", "Q2", "Q3")):
    for k, lab in (("prod", "Product 營收"), ("svc", "Service 營收"), ("rev", "合併營收"), ("ebit", "GAAP 營業利益"), ("ngebit", "Non-GAAP 營業利益"), ("bill", "Billings")):
        tag = "Interested-party" if k in ("ngebit", "bill") else "Verified"
        add(lab, B.Q26[k][i], "US$M", f"2026 {q}", "季度", B.QSRC, tag, B.INC_CO if tag != "Verified" else "")
for k, item, unit, qp, qc, flow, tag, inc in B.QROWS:
    if qp is not None: add(item, qp, unit, "2025 前九個月（至 2025-09-30）" if flow else "2025-09-30", "10-Q", "Q26Q3", tag, inc)
    add(item, qc, unit, "2026 前九個月（至 2026-09-30）" if flow else "2026-09-30", "10-Q", "Q26Q3", tag, inc)
for k, item, unit, qp, qc, tag, inc in B.Q3ROWS:
    add(item, qp, unit, "2025 Q3", "單季", "Q26Q3", tag, inc); add(item, qc, unit, "2026 Q3", "單季", "Q26Q3", tag, inc)
# 派生：TTM（至 2026-09-30）＝FY2025 − 9M 2025 ＋ 9M 2026
H = {h[0]: h[3] for h in B.HIST}
for k, item, unit, qp, qc, flow, tag, inc in B.QROWS:
    if flow and qp is not None and k in H and 2025 in H[k]:
        add(item + "（TTM）", round(H[k][2025] - qp + qc, 1), unit, "最近四季（至 2026-09-30）", "Derived：FY2025 − 9M 2025 ＋ 9M 2026", "Q26Q3", "Derived", "")
# 輸入表（In 頁）：價格、股數、折現率、同業、指引、共識
for it in B.IN:
    if it[0] == "sec": continue
    k, item, unit, lo, base, hi, tag, src, note, inc, fmt = it
    if isinstance(base, str) and base.startswith("="):
        add(item, "公式 " + base, unit, "—", "In 頁基準欄", src, "Derived" if tag in ("Derived", "Verified") else tag, inc, NEWDAY if k in MKT else None)
    elif base is not None:
        rng = f"；敏感度區間 {lo}／{hi}" if lo is not None and hi is not None else ""
        add(item + f"（鍵 {k}）", base, unit, "—", "In 頁基準欄" + rng, src, tag, inc, NEWDAY if k in MKT else None)
# 同業 P/S 與歷史相對倍數（共用庫）
for tk, v in B.PSG["peers"].items():
    add(f"同業 P/S {tk}", v, "x", "價格日見 In 頁", "市值÷TTM 營收（股權口徑）", "PS", "Derived", "", NEWDAY)
add("同業中位 P/S", B.PSG["peer_median_ps"], "x", B.PXD + " 基準日（四家同日）", "中位數（4 家）", "PS", "Derived", "", NEWDAY)
add("共用庫 PS 讀數", B.RELG["ps_reading"], "x", "歷史", "RelHist", "software_ai/data/relmult_hist/out/fortinet.json", "Derived")
add("共用庫 PSG 讀數", B.RELG["psg_reading"], "x", "歷史", "RelHist", "software_ai/data/relmult_hist/out/fortinet.json", "Derived")
add("共用庫 geo_base", B.RELG["geo_base"], "x", "歷史", "兩讀數幾何平均", "software_ai/data/relmult_hist/out/fortinet.json", "Derived")
with open(os.path.join(D, "facts_fortinet.csv"), "w", encoding="utf-8-sig", newline="") as f:
    w = csv.writer(f); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(ROWS)
print(len(ROWS), "列 → facts_fortinet.csv")
