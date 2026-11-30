#!/usr/bin/env python3
"""G11 第 8 條（Excel 相容）掃描：(a) 定義名稱不得像儲存格位址（依條文字面：英文字母 1–3 個接數字，列號 0 與超出範圍者也算）、不得以 R 或 C 加數字開頭、不得為單獨 R／C；(b) 公式內字串常值 ≤ 255 字元；(c) 公式總長 ≤ 8192。
用法：python3 check_clause8.py <xlsx>；有違規時非零結束。"""
import re, sys
import openpyxl

def col_num(s):
    n = 0
    for ch in s.upper(): n = n * 26 + ord(ch) - 64
    return n

def main(x):
    wb = openpyxl.load_workbook(x)
    bad = []
    names = list(wb.defined_names.keys())
    for n in names:
        # 條文字面：英文字母 1–3 個接數字即違規（列號 0、前導 0、超出 XFD／1048576 者也算，不另設上限）
        m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", n)
        if m: bad.append(f"名稱像儲存格位址（英文字母 1–3 個接數字，依條文字面）：{n}")
        if re.match(r"^[RrCc]\d", n) or n.upper() in ("R", "C") or re.fullmatch(r"[Rr]\d*[Cc]\d*", n): bad.append(f"名稱以 R／C 加數字開頭或像 R1C1 位址：{n}")
        if len(n) > 255 or not re.fullmatch(r"[A-Za-z_\\][A-Za-z0-9_.]*", n): bad.append(f"名稱格式不合：{n}")
    nlit = nform = 0; mx = 0
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    nform += 1
                    if len(v) > 8192: bad.append(f"{ws.title}!{c.coordinate} 公式長度 {len(v)} > 8192")
                    for m in re.finditer(r'"((?:[^"]|"")*)"', v):
                        nlit += 1; L = len(m.group(1).replace('""', '"')); mx = max(mx, L)
                        if L > 255: bad.append(f"{ws.title}!{c.coordinate} 字串常值長度 {L} > 255")
    print(f"定義名稱 {len(names)} 個、公式 {nform} 條、字串常值 {nlit} 個（最長 {mx} 字元）；違規 {len(bad)}")
    for b in bad[:40]: print("  -", b)
    return 1 if bad else 0

if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
