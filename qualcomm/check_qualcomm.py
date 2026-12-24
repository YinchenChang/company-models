#!/usr/bin/env python3
"""Qualcomm 個股模型 v0.2 核對：(1) 成品值＝程式值（LibreOffice 重算後每個程式寫出的格，相對誤差 ≤ 1e-9）；(2) 無錯誤值；
(3) 「核對：…應為 0」各列為 0；(4) 評等與規則一致；(5) 無個人情境字樣（xlsx、HTML、README、in.csv、閱讀頁）。
用法：python3 qualcomm/check_qualcomm.py <成品 xlsx> <expected.json> [其他要掃字樣的檔案 ...]"""
import datetime, json, sys, re, os
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_qualcomm import rating

X, EXP = sys.argv[1], sys.argv[2]
extra = sys.argv[3:]
wb = openpyxl.load_workbook(X, data_only=True)
exp = json.load(open(EXP, encoding="utf-8"))
fail = []
n = 0
for k, v in exp.items():
    sh, ce = k.split("!")
    got = wb[sh][ce].value
    if isinstance(got, datetime.datetime): got = float((got - datetime.datetime(1899, 12, 30)).days)   # 日期格式的格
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
print("Qualcomm 核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
