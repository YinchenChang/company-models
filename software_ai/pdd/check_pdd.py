#!/usr/bin/env python3
"""拼多多個股模型 v0.1 專屬核對：無 #錯誤、分部對帳為零、AI 恆等式為零、分部經營利潤＋未分配＝經營利潤、三情境 AI 淨效果分化、權重合計 1、落差分解合計為零、Tokenomics 快照版本一致、合理性關卡診斷存在。"""
import json, sys, os
import openpyxl
x = sys.argv[1]
HERE = os.path.dirname(os.path.abspath(__file__))
wb = openpyxl.load_workbook(x, data_only=True)
fail = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                fail.append(f"{ws.title}!{c.coordinate} {c.value}")
PL, V = wb["PL"], wb["Val"]
def find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(text): return r
    fail.append(f"找不到列：{ws.title} {text}")
    return None
for s in "ABC":
    for lab, tol in ((f"情境 {s}：分部合計 − 合併營收", 0.05), (f"情境 {s}：AI 恆等式", 1e-6), (f"情境 {s}：分部經營利潤＋未分配＋其他利得 − 經營利潤", 0.05)):
        r = find(PL, lab)
        v = PL.cell(r, 3).value if r else None
        if v is None or abs(v) > tol: fail.append(f"{lab} 差 {v}")
r = find(V, "AI 淨效果（營收與成本層")
a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
if not (a > b > c): fail.append(f"AI 淨效果三情境未分化 {a} {b} {c}")
r = find(V, "國內主站經營利潤率 FY2028E")
a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
if not (a > b > c): fail.append(f"國內主站利潤率三情境未分化 {a} {b} {c}")
if abs(V.cell(find(V, "情境權重合計"), 2).value - 1) > 1e-9: fail.append("情境權重合計不為 1")
if abs(V.cell(find(V, "檢查：分項合計 − 落差"), 2).value) > 1e-6: fail.append("DCF 與 Comparable 落差分解不為零")
snap = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json"), encoding="utf-8"))["source"]["version"]
if snap not in str(wb["README"]["A1"].value): fail.append("README 未記 Tokenomics 快照版本")
if "合理性關卡診斷" not in str(wb["README"]["A30"].value): fail.append("README 缺合理性關卡診斷")
if "終值自洽" not in str(wb["README"]["A30"].value): fail.append("README 診斷缺終值自洽")
# 公開 repo：成品不得含非公開情境字樣。字樣清單不放進 repo：由環境變數 BANNED_WORDS_FILE 指定的檔案讀（一行一詞）；未設時略過並提示
_bf = os.environ.get("BANNED_WORDS_FILE")
BANNED = [w.strip() for w in open(_bf, encoding="utf-8") if w.strip()] if _bf and os.path.exists(_bf) else []
if not BANNED: print("提示：未設 BANNED_WORDS_FILE，略過非公開情境字樣掃描")
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                for w in BANNED:
                    if w in c.value: fail.append(f"{ws.title}!{c.coordinate} 含禁用字樣「{w}」")
print("拼多多專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
