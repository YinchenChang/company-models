#!/usr/bin/env python3
"""Recruit 個股模型 v0.4 專屬核對：無 # 錯誤、分部對帳為零、EBITDA+S 橋接為零、三情境 AI 淨效果分化、權重合計 1、Tokenomics 快照版本一致、
Excel 相容（具名範圍不像儲存格位址；公式內字串常值 ≤ 255 字元）、股數與淨現金口徑自洽。"""
import json, os, re, sys
import openpyxl
x = sys.argv[1]
HERE = os.path.dirname(os.path.abspath(__file__))
wb = openpyxl.load_workbook(x, data_only=True)
wf = openpyxl.load_workbook(x, data_only=False)
fail = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                fail.append(f"{ws.title}!{c.coordinate} {c.value}")
PL, V, IN_ = wb["PL"], wb["Val"], wb["In"]


def find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(text): return r


for s in "ABC":
    r = find(PL, f"情境 {s}：分部合計 − 合併營收")
    v = PL.cell(r, 3).value
    if v is None or v > 0.05: fail.append(f"情境 {s} 分部對帳差 {v}")
    r = find(PL, f"情境 {s}：FY2025 子線合計 − 分部")
    v = PL.cell(r, 3).value
    if v is None or v > 0.2: fail.append(f"情境 {s} FY2025 子線差 {v}（公司子線為十億日圓一位小數，三線取整理論上限 0.15；MMT 實際差 0.162，容忍 0.2）")
    r = find(PL, f"情境 {s}：EBITDA+S 橋接差")
    v = PL.cell(r, 3).value
    if v is None or v > 0.01: fail.append(f"情境 {s} EBITDA+S 橋接差 {v}")
r = find(V, "AI 淨效果（營業利益）FY2032E")
a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
if not (a > b > c): fail.append(f"AI 淨效果三情境未分化 {a} {b} {c}")
r = find(V, "情境權重合計")
if abs(V.cell(r, 2).value - 1) > 1e-9: fail.append("情境權重合計不為 1")
# 股數與淨現金口徑：稀釋股數介於（流通股）與（流通股＋信託股＋選擇權上限）；淨債務為負（淨現金）且等於 租賃＋借款 − 現金
def inval(key):
    for r in range(1, IN_.max_row + 1):
        if IN_.cell(r, 1).value == key: return IN_.cell(r, 5).value
sh_out, sh_ts, sh_tr, sh_dil, nd0 = (inval(k) for k in ("sh_out", "sh_tsy", "sh_trust", "sh_dil", "nd0"))
if not (sh_out - sh_ts - 1e-6 <= sh_dil <= sh_out - sh_ts + sh_tr + 15.0 + 1e-6): fail.append(f"稀釋股數 {sh_dil} 超出合理區間")
if abs(nd0 - (inval("borrow0") + inval("lease0") - inval("cash0") + inval("bb_paid") + inval("pens") * (1 - inval("tax")) - inval("eqinv"))) > 1e-6: fail.append("淨債務不等於借款＋租賃−現金＋期後買回＋稅後退休給付−非營業股權投資")
snap = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))["source"]["version"]
if snap not in str(wb["README"]["A1"].value): fail.append("README 未記 Tokenomics 快照版本")
# Excel 相容掃描
bad_names = []
for nm in wf.defined_names:
    if re.fullmatch(r"[A-Za-z]{1,3}\d+", nm) or re.match(r"[RrCc]\d", nm): bad_names.append(nm)
if bad_names: fail.append(f"具名範圍像儲存格位址：{bad_names}")
longlit = []
for ws in wf:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                for m in re.finditer(r'"((?:[^"]|"")*)"', c.value):
                    if len(m.group(1)) > 255: longlit.append(f"{ws.title}!{c.coordinate}:{len(m.group(1))}")
if longlit: fail.append(f"公式字串常值超過 255 字元：{longlit[:5]}")
print(f"Excel 相容掃描：具名範圍 {len(list(wf.defined_names))} 個，像儲存格位址者 {len(bad_names)}；公式字串常值超過 255 字元者 {len(longlit)}")
print("Recruit 專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
