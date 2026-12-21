#!/usr/bin/env python3
"""Celestica 個股模型 v0.1 核對：(1) 成品值＝程式值（LibreOffice 重算後每個程式寫出的格，相對誤差 ≤ 1e-9）；(2) 無錯誤值；
(3) 「核對：…應為 0」各列為 0；(4) 評等與規則一致；(5) 無個人情境字樣（xlsx、HTML、README、in.csv、閱讀頁）。
用法：python3 celestica/check_celestica.py <成品 xlsx> [<expected.json> [其他要掃字樣的檔案 ...]]（只給 xlsx 時用 data/expected_v01.json 與預設檔案清單）"""
import json, sys, re, os
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_celestica import rating

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
X = sys.argv[1]
EXP = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "data", "expected_v01.json")   # CI 只給成品 xlsx：用已提交的程式值
extra = sys.argv[3:] if len(sys.argv) > 3 else [os.path.join(HERE, p) for p in ("README.md", "data/inputs/in.csv", "data/facts_celestica.csv")] + \
    [X[:-5] + ".html", os.path.join(ROOT, "markets/stock_pages/site/celestica.html"), os.path.join(ROOT, "markets/stock_pages/ledger/celestica.json")]
wb = openpyxl.load_workbook(X, data_only=True)
exp = json.load(open(EXP, encoding="utf-8"))
fail = []
n = 0
for k, v in exp.items():
    sh, ce = k.split("!")
    got = wb[sh][ce].value
    n += 1
    if isinstance(v, str):
        if got != v: fail.append(f"{k} 程式 {v} 成品 {got}")
    elif not isinstance(got, (int, float)) or abs(got - v) > 1e-9 * max(1.0, abs(v)):
        fail.append(f"{k} 程式 {v} 成品 {got}")
print(f"[1] 成品值＝程式值：比對 {n} 格，不符 {len(fail)}")
bad = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")): bad.append(f"{ws.title}!{c.coordinate} {c.value}")
print(f"[2] 錯誤值：{len(bad)}"); fail += bad
nz = 0; nchk = 0
for ws in wb:
    for row in ws.iter_rows():
        a = row[0].value
        if isinstance(a, str) and a.startswith("核對") and "應為 0" in a:
            for c in row[1:]:
                if isinstance(c.value, (int, float)):
                    nchk += 1
                    if abs(c.value) > 1e-6: nz += 1; fail.append(f"{ws.title}!{c.coordinate} 核對不為 0：{c.value}")
print(f"[3] 核對列：{nchk} 格，不為 0 {nz}")
V = wb["Val"]
def vb(lab):
    for r in range(1, V.max_row + 1):
        if V.cell(r, 1).value == lab: return V.cell(r, 2).value
up, rate, gate = vb("上檔空間：加權目標價"), vb("投資建議"), vb("收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B；十億美元）")
want = "收支不足" if (gate < 0 and rating(up) in ("買進", "強力買進")) else rating(up)
print(f"[4] 評等：{rate}（規則 {want}）"); fail += [] if rate == want else [f"評等 {rate} ≠ 規則 {want}"]
# 三層協調 C4：Coord 兩讀數表存在、快照狀態 CURRENT、兩欄評等＝規則、現行欄＝Val 加權目標價
CW = wb["Coord"] if "Coord" in wb.sheetnames else None
cr = {str(CW.cell(r, 1).value or ""): r for r in range(1, CW.max_row + 1)} if CW else {}
r_st = next((r for k, r in cr.items() if k.startswith("另一側讀數快照狀態")), None)
r_up = next((r for k, r in cr.items() if k.startswith("上檔空間（加權目標價")), None)
r_rc = next((r for k, r in cr.items() if k.startswith("投資建議")), None)
r_tp = next((r for k, r in cr.items() if k.startswith("加權目標價（DCF")), None)
c_ok = bool(CW and r_st and r_up and r_rc and r_tp) and CW.cell(r_st, 2).value == "CURRENT" and all(CW.cell(r_rc, c).value == rating(CW.cell(r_up, c).value) for c in (2, 3)) \
    and abs(CW.cell(r_tp, 2).value - vb("目標價（DCF 與 Comparable 加權）")) < 1e-6
print(f"[6] Coord 兩讀數：{'通過' if c_ok else '失敗'}" + (f"（現行 {CW.cell(r_tp, 2).value:.2f} {CW.cell(r_rc, 2).value}；另一側 {CW.cell(r_tp, 3).value:.2f} {CW.cell(r_rc, 3).value}；{CW.cell(r_st, 2).value}）" if c_ok else ""))
fail += [] if c_ok else ["Coord 兩讀數表缺漏、快照 STALE 或評等不符規則"]
WORDS = ["玉山", "基金", "部位", "持倉", "持股", "Andy", "投資處", "同事", "個人"]
hits = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                for wd in WORDS:
                    if wd in c.value: hits.append(f"{ws.title}!{c.coordinate}：{wd}")
for f in extra:
    if os.path.exists(f):
        t = open(f, encoding="utf-8", errors="ignore").read()
        for wd in WORDS:
            if wd in t: hits.append(f"{f}：{wd}")
print(f"[5] 個人情境字樣：{len(hits)}", hits[:10]); fail += hits
print("Celestica 核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
