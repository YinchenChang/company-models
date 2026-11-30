#!/usr/bin/env python3
"""G11 第 8 條掃描：具名範圍不得像儲存格位址（英文字母 1–3 個接數字）、不得以 R／C 接數字開頭；公式內字串常值 ≤ 255 字元。
用法：python3 scan_excel_compat.py <成品 xlsx>；有違反時結束碼 1。"""
import re, sys, openpyxl
x = sys.argv[1]; wb = openpyxl.load_workbook(x); bad = []
for n in wb.defined_names:
    if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n): bad.append(("name", n))
mx = 0; nf = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                nf += 1
                for m in re.finditer(r'"((?:[^"]|"")*)"', c.value):
                    mx = max(mx, len(m.group(1)))
                    if len(m.group(1)) > 255: bad.append(("literal", ws.title, c.coordinate, len(m.group(1))))
print(f"G11-8 掃描：具名範圍 {len(wb.defined_names)} 個、公式 {nf} 格、最長字串常值 {mx} 字元；違規 {len(bad)} 項")
for b in bad[:20]: print("  -", b)
sys.exit(1 if bad else 0)
