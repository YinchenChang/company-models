#!/usr/bin/env python3
"""騰訊個股模型 v0.1 專屬核對：無 #錯誤、分部對帳為零、AI 恆等式為零、子線對帳為零、三情境 AI 淨效果分化、權重合計 1、落差分解合計為零、
終值自洽檢查列存在、Tokenomics 快照版本一致、合理性關卡診斷存在、Hist 頁分部與營業利益恆等式為零。"""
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
PL, V, H = wb["PL"], wb["Val"], wb["Hist"]
def find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(text): return r
for s in "ABC":
    for lab, tol in ((f"情境 {s}：分部合計 − 合併營收", 0.05), (f"情境 {s}：AI 恆等式", 1e-6), (f"情境 {s}：子線合計 − 分部", 0.15)):
        v = PL.cell(find(PL, lab), 3).value
        if v is None or v > tol: fail.append(f"{lab} 差 {v}")
for lab in ("檢查：分部營收合計 − 合併營收", "檢查：毛利 − 銷售 − 一般及行政"):
    r = find(H, lab)
    for c in (3, 4, 5):
        v = H.cell(r, c).value
        if v is None or abs(v) > 1.5: fail.append(f"Hist {lab} 差 {v}")
r = find(V, "AI 淨效果（營收層")
a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
if not (a > b > c): fail.append(f"AI 淨效果三情境未分化 {a} {b} {c}")
if abs(V.cell(find(V, "情境權重合計"), 2).value - 1) > 1e-9: fail.append("情境權重合計不為 1")
if abs(V.cell(find(V, "檢查：分項合計 − 落差"), 2).value) > 1e-6: fail.append("DCF 與 Comparable 落差分解不為零")
r = find(V, "終值假設是否自洽")
if r is None or V.cell(r, 2).value not in ("自洽", "終值假設不自洽：該情境 DCF 不作估值依據"): fail.append("缺終值自洽檢查列")
snap = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.5.json"), encoding="utf-8"))["source"]["version"]
if snap not in str(wb["README"]["A1"].value): fail.append("README 未記 Tokenomics 快照版本")
if "合理性關卡診斷" not in str(wb["README"]["A30"].value): fail.append("README 缺合理性關卡診斷")
# 同業成長取自本庫模型者：那些模型改版後這裡的副本會過期，只提醒、不擋建置
import glob
ROOT = os.path.dirname(os.path.dirname(HERE)); In = {str(r[0].value): r[4].value for r in wb["In"].iter_rows(min_row=4, max_col=5)}
for k, d, a_, b_ in (("gn_goog", "alphabet", "H83", "G83"), ("gn_meta", "meta", "H63", "G63"), ("gn_naver", "software_ai/naver", "G85", "F85"), ("gn_kakao", "software_ai/kakao", "G77", "F77"),
                     ("gn_nexon", "software_ai/nexon", "G96", "F96"), ("gn_ks", "software_ai/kuaishou", "G73", "F73")):
    fs = sorted(glob.glob(os.path.join(ROOT, d, "dist", "*個股模型_v*.xlsx")))
    if not fs: continue
    p_ = openpyxl.load_workbook(fs[-1], data_only=True)["PL"]
    if not str(p_["A" + a_[1:]].value).startswith("合併營收"): print(f"提醒：{d} PL 第 {a_[1:]} 列已不是合併營收，{k} 要重新對列"); continue
    g_ = p_[a_].value / p_[b_].value - 1
    if abs(g_ - In[k]) > 0.0005: print(f"提醒：{k} 用 {In[k]:.2%}，{os.path.basename(fs[-1])} 現為 {g_:.2%}，下次改版更新")
print("騰訊專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
