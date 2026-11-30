#!/usr/bin/env python3
"""Excel 相容掃描（第二批工作單 G11 第 8 條）：定義名稱不得像儲存格位址（1–3 個字母接數字）、
不得以 R 或 C 加數字開頭；公式內字串常值不得超過 255 字元。用法：python3 scan_excel_compat.py <xlsx>"""
import re, sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1])
bad = []
for nm in wb.defined_names:
    if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", nm) or re.match(r"^[RrCc][0-9]", nm) or re.fullmatch(r"[RrCc]", nm):
        bad.append(("定義名稱", nm))
n_f = 0; mx = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                n_f += 1
                for lit in re.findall(r'"((?:[^"]|"")*)"', v):
                    mx = max(mx, len(lit))
                    if len(lit) > 255: bad.append(("字串常值>255", f"{ws.title}!{c.coordinate} ({len(lit)})"))
print(f"定義名稱 {len(wb.defined_names)} 個；公式 {n_f} 格；最長字串常值 {mx} 字元；不合規 {len(bad)} 項")
for b in bad: print(" ", b)
sys.exit(1 if bad else 0)
