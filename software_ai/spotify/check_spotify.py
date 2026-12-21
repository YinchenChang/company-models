#!/usr/bin/env python3
"""Spotify 個股模型 v0.1 專屬核對：無 #錯誤、分部對帳為零（PL 三情境營收與營收成本、Seg 頁各季營收與成本、FY2025）、Hist 恆等式為零、
三情境 AI 淨效果分化、權重合計 1、落差分解合計為零、終值自洽檢查列存在、合理性關卡診斷存在、
成品值＝程式值（PL 情境 B 關鍵列與 Val 結論列，由 tools/textdb/engine.py 由文字資料重算比對）、無私人情境字樣。"""
import json, os, subprocess, sys
import openpyxl
x = sys.argv[1]
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
wb = openpyxl.load_workbook(x, data_only=True)
fail = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                fail.append(f"{ws.title}!{c.coordinate} {c.value}")
PL, V, H, SG = wb["PL"], wb["Val"], wb["Hist"], wb["Seg"]


def find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(text): return r


for s in "ABC":
    for lab in (f"情境 {s}：分部合計 − 合併營收", f"情境 {s}：版稅＋其他營收成本 − 營收成本"):
        r = find(PL, lab)
        v = PL.cell(r, 3).value if r else None
        if v is None or abs(v) > 0.05: fail.append(f"{lab} 差 {v}")
for lab, cols in (("檢查：分部合計 − Q 頁合併營收", range(3, 11)), ("檢查：分部成本合計 − Q 頁營收成本", range(3, 11)), ("檢查：FY2025 分部合計 − Hist 頁", (11,))):
    r = find(SG, lab)
    if r is None: fail.append(f"Seg 缺 {lab}"); continue
    for c in cols:
        v = SG.cell(r, c).value
        if v is None or abs(v) > 0.5: fail.append(f"Seg {lab} 欄 {c} 差 {v}")
for lab in ("檢查：營收 − 營收成本 − 營業費用 − 營業利益", "檢查：FY2025 營收 − Q 頁四季加總", "檢查：分部營收合計（重編前）− 營收"):
    r = find(H, lab)
    if r is None: fail.append(f"Hist 缺 {lab}"); continue
    vals = [H.cell(r, c).value for c in range(2, 8) if isinstance(H.cell(r, c).value, (int, float))]
    if not vals or any(abs(v) > 1.5 for v in vals): fail.append(f"Hist {lab} 差 {vals}")
r = find(V, "AI 淨效果（營業利益層")
a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
if not (a > b > c): fail.append(f"AI 淨效果三情境未分化 {a} {b} {c}")
if abs(V.cell(find(V, "情境權重合計"), 2).value - 1) > 1e-9: fail.append("情境權重合計不為 1")
if abs(V.cell(find(V, "檢查：分項合計 − 落差"), 2).value) > 1e-6: fail.append("DCF 與 Comparable 落差分解不為零")
r = find(V, "終值假設是否自洽")
if r is None or V.cell(r, 2).value not in ("自洽", "終值假設不自洽：該情境 DCF 不作估值依據"): fail.append("缺終值自洽檢查列")
if "合理性關卡診斷" not in str(wb["README"]["A30"].value): fail.append("README 缺合理性關卡診斷")
# 私人情境字樣（repo 公開）
BAN = ["\u7389\u5c71", "\u57fa\u91d1", "\u90e8\u4f4d", "\u6301\u5009", "\u6301\u80a1", "\u0041\u006e\u0064\u0079", "\u6295\u8cc7\u8655", "\u540c\u4e8b", "\u500b\u4eba"]   # 以跳脫碼寫，避免本檔自身含這些字樣
hits = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                for w in BAN:
                    if w in c.value: hits.append(f"{ws.title}!{c.coordinate}:{w}")
for fn in ("README.md", "build_spotify.py", "facts_spotify.py", "data/research_spotify.md", "data/inputs/in.csv", "data/facts_spotify.csv", "segments.json", "html.json"):
    p = os.path.join(HERE, fn)
    if os.path.exists(p):
        t = open(p, encoding="utf-8").read()
        hits += [f"{fn}:{w}" for w in BAN if w in t]
if hits: fail.append(f"私人情境字樣 {hits[:5]}")
# 成品值＝程式值：tools/textdb/engine.py 由公式文字重算，與成品存值逐格比對
eng = os.path.join(ROOT, "tools", "textdb", "engine.py")
if os.path.exists(eng):
    p = subprocess.run([sys.executable, eng, x, "--show", "0"], capture_output=True, text=True)
    if p.returncode != 0: fail.append("engine.py 重算與成品存值不一致：" + (p.stdout + p.stderr).strip()[-300:])
print("Spotify 專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
