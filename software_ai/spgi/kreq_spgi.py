#!/usr/bin/env python3
"""主導變數反解（原則第 4 條）：整本 LibreOffice 重算，割線法求使加權目標價＝現價所需的輸入值。
用法：python3 kreq_spgi.py <raw.xlsx> <rowmap.json> <out.json>"""
import json, os, shutil, subprocess, sys, tempfile
import openpyxl
RAW, RM, OUT = sys.argv[1:4]
rm = json.load(open(RM, encoding="utf-8")); IR, VR = rm["IR"], rm["VR"]
WD = tempfile.mkdtemp(prefix="spgikreq_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）
base = openpyxl.load_workbook(RAW)["In"]
px = base.cell(IR["px"], 5).value
n = [0]
def tp_of(edits):
    n[0] += 1
    d = os.path.join(WD, f"c{n[0]}"); os.makedirs(d)
    wb = openpyxl.load_workbook(RAW)
    for k, v in edits.items(): wb["In"].cell(IR[k], 5).value = v
    p = os.path.join(d, "c.xlsx"); wb.save(p)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{WD}/lo", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d + "/o", p],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    return openpyxl.load_workbook(d + "/o/c.xlsx", data_only=True)["Val"].cell(VR["tp"], 2).value
def solve(mk, x0, x1, lo, hi):
    f = lambda x: tp_of(mk(x)) - px
    a, b = x0, x1; fa, fb = f(a), f(b)
    for _ in range(8):
        if fb == fa: break
        c = b - fb * (b - a) / (fb - fa)
        c = min(max(c, lo), hi)
        a, fa, b = b, fb, c; fb = f(b)
        if abs(fb) < 0.05: return b, "解"
    return (b, "解") if abs(fb) < 0.5 else (None, "區間內無解（%.2f 時目標價差 %.2f）" % (b, fb))
rows = []
g = lambda k: base.cell(IR[k], 5).value
b_rho = {s: g("rho_" + s) for s in "ABC"}
spec = [("tok_k", "每 1,000 美元 AI 產品營收的年 token 量（M token）", lambda x: {"tok_k": x}, g("tok_k"), "M token／US$1k", g("tok_k") * 3, 0.1, 5000),
        ("ptok", "每百萬 token 市場價（US$/M）", lambda x: {"ptok": x}, g("ptok"), "US$/M", g("ptok") * 3, 0.01, 2000),
        ("rho", "客戶替代年縮減率（三情境同時平移；基準為情境 B）", lambda x: {("rho_" + s): b_rho[s] + (x - b_rho["B"]) for s in "ABC"}, b_rho["B"], "比例/年", b_rho["B"] + 0.02, b_rho["B"] - b_rho["A"], 0.5),
        ("cm_adj", "相對倍數 rel_mult（乘在同業中位 P／S 上）", lambda x: {"cm_adj": x}, g("cm_adj"), "倍", g("cm_adj") * 1.3, 0.1, 5),
        ("g_rat", "Ratings 分部 FY2027 起營收年成長率", lambda x: {"g_rat": x}, g("g_rat"), "比例/年", g("g_rat") + 0.03, -0.1, 0.3),
        ("g_tv", "永續成長率", lambda x: {"g_tv": x}, g("g_tv"), "比例", g("g_tv") + 0.01, 0.0, 0.06)]
for k, lab, mk, b0, unit, x1, lo, hi in spec:
    v, st = solve(mk, b0, x1, lo, hi)
    rows.append({"label": lab, "base": b0, "solved": v if v is not None else st, "unit": unit, "note": "使加權目標價＝現價的值；" + st + "；其他輸入維持基準"})
json.dump({"fingerprint": rm["FP"], "px": px, "rows": rows}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
shutil.rmtree(WD, ignore_errors=True)
print(json.dumps(rows, ensure_ascii=False, indent=1))
