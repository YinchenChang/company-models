#!/usr/bin/env python3
"""美圖公司個股模型 v0.1 專屬核對：無 #錯誤、分部對帳為零、訂閱恆等式為零、經營利潤恆等式為零、
三情境 AI 淨效果與付費用戶分化、權重合計 1、落差分解合計為零、合理性關卡診斷存在、
成品數值＝程式數值（成品 In 頁 ＝ data/inputs/in.csv；加權目標價 ＝ 敏感度基準）、成品與文字檔無禁用字樣（公開 repo）。"""
import csv, glob, json, os, sys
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
    for lab, tol in ((f"情境 {s}：分部合計 − 合併營收", 0.05), (f"情境 {s}：訂閱恆等式", 1e-6), (f"情境 {s}：毛利 − 營業費用", 0.05)):
        r = find(PL, lab)
        v = PL.cell(r, 3).value if r else None
        if v is None or abs(v) > tol: fail.append(f"{lab} 差 {v}")
for lab in ("AI 淨效果（毛利層", "付費訂閱用戶合計 FY2032E", "影像與設計產品收入 FY2032E"):
    r = find(V, lab)
    if r:
        a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
        if not (a > b > c): fail.append(f"{lab} 三情境未分化 {a} {b} {c}")
if abs(V.cell(find(V, "情境權重合計"), 2).value - 1) > 1e-9: fail.append("情境權重合計不為 1")
if abs(V.cell(find(V, "檢查：分項合計 − 落差"), 2).value) > 1e-6: fail.append("DCF 與 Comparable 落差分解不為零")
if "合理性關卡診斷" not in str(wb["README"]["A30"].value): fail.append("README 缺合理性關卡診斷")
if "終值自洽" not in str(wb["README"]["A30"].value): fail.append("README 診斷缺終值自洽")
# 成品數值＝程式數值：In 頁每個 CSV 擁有的輸入，成品值與 in.csv 相同
In = wb["In"]
inv = {}
for r in range(1, In.max_row + 1):
    k = In.cell(r, 1).value
    if isinstance(k, str): inv[k] = In.cell(r, 5).value
ncmp = 0
with open(os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8") as f:
    for row in csv.DictReader(f):
        k = row.get("key") or row.get("name") or row.get("名稱")
        v = row.get("value") or row.get("值")
        if not k or k not in inv or v in (None, ""): continue
        try: fv = float(v)
        except ValueError: continue
        ev = inv[k]
        if isinstance(ev, (int, float)):
            ncmp += 1
            if abs(ev - fv) > 1e-9 * max(1, abs(fv)): fail.append(f"In!{k} 成品 {ev} ≠ in.csv {fv}")
if ncmp < 30: fail.append(f"In 頁與 in.csv 只比到 {ncmp} 個數值（預期 ≥ 30）")
# 成品數值＝程式數值：Val 頁加權目標價與敏感度 JSON 基準一致（有 JSON 時）
sj = sorted(glob.glob(os.path.join(HERE, "data", "sens_v01_*.json")))
if sj:
    bt = json.load(open(sj[-1], encoding="utf-8"))["base_tp"]
    tp = V.cell(find(V, "目標價（DCF 與 Comparable 加權）"), 2).value
    if abs(bt - tp) > 1e-6 * abs(tp): fail.append(f"加權目標價 {tp} ≠ 敏感度基準 {bt}（敏感度需重跑）")
# 無禁用字樣（公開 repo）；清單以 Unicode 跳脫寫，本檔自身不含這些字
BAN = [x.encode("ascii").decode("unicode_escape") for x in (r"\u7389\u5c71", r"\u57fa\u91d1", r"\u90e8\u4f4d", r"\u6301\u5009", r"\u6301\u80a1", r"\u0041ndy", r"\u6295\u8cc7\u8655", r"\u540c\u4e8b", r"\u500b\u4eba")]
texts = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str): texts.append((f"{ws.title}!{c.coordinate}", c.value))
for fn in glob.glob(os.path.join(HERE, "*.py")) + glob.glob(os.path.join(HERE, "*.md")) + glob.glob(os.path.join(HERE, "*.json")) + glob.glob(os.path.join(HERE, "data", "*.csv")) + glob.glob(os.path.join(HERE, "data", "*.md")) + glob.glob(os.path.join(HERE, "data", "inputs", "*.csv")) + glob.glob(os.path.join(HERE, "dist", "*.html")) + [os.path.join(HERE, "..", "..", "markets", "stock_pages", p_) for p_ in ("site/meitu.html", "ledger/meitu.json", "src/pai_cfg/meitu.py")]:
    if fn.endswith("check_meitu.py") or not os.path.exists(fn): continue
    texts.append((os.path.relpath(fn, HERE), open(fn, encoding="utf-8").read()))
for where, t in texts:
    for w in BAN:
        if w in t: fail.append(f"禁用字樣「{w}」出現在 {where}")
print(f"美圖公司專屬核對（In 頁比對 {ncmp} 個數值）：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
