#!/usr/bin/env python3
"""Excel 相容掃描（工作單第二批 G11 第 8 條）：(a) 具名範圍不得像儲存格位址（英文字母 1–3 個接數字）或以 R／C 接數字開頭；(b) 公式內字串常值不得超過 255 字元。
用法：python3 software_ai/kakao/scan_excel_compat.py <xlsx>"""
import re, sys
import openpyxl
x = sys.argv[1]
wb = openpyxl.load_workbook(x)
bad = []
names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
for ws in wb:
    for n in getattr(ws, "defined_names", {}) or {}:
        names.append(f"{ws.title}!{n}")
for n in names:
    b = n.split("!")[-1]
    if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", b) or re.match(r"[RrCc][0-9]", b):
        bad.append(f"具名範圍 {n}")
nform = nlit = longest = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                nform += 1
                for lit in re.findall(r'"((?:[^"]|"")*)"', v):
                    nlit += 1
                    longest = max(longest, len(lit))
                    if len(lit) > 255:
                        bad.append(f"{ws.title}!{c.coordinate} 公式字串常值 {len(lit)} 字元")
                if len(v) > 8192:
                    bad.append(f"{ws.title}!{c.coordinate} 公式長度 {len(v)} 超過 8192")
print(f"Excel 相容掃描：具名範圍 {len(names)} 個；公式 {nform} 條、字串常值 {nlit} 個、最長 {longest} 字元；" + ("全部通過" if not bad else f"失敗 {len(bad)} 項"))
for b in bad[:20]: print("  -", b)
sys.exit(1 if bad else 0)
