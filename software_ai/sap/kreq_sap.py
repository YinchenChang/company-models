#!/usr/bin/env python3
"""主導變數反解（原則第 4 條）：整本 LibreOffice 重算，割線法求使加權目標價＝現價所需的輸入值。
用法：python3 kreq_sap.py <raw.xlsx> <rowmap.json> <out.json>"""
import json, os, shutil, subprocess, sys, tempfile
import openpyxl
RAW, RM, OUT = sys.argv[1:4]
rm = json.load(open(RM, encoding="utf-8")); IR, VR = rm["IR"], rm["VR"]
WD = tempfile.mkdtemp(prefix="sapkreq_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）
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
tp_of({})      # 先整本重算一次，取公式列（例：cm_adj）的基準值
_calc = openpyxl.load_workbook(os.path.join(WD, "c1", "o", "c.xlsx"), data_only=True)["In"]
g = lambda k: _calc.cell(IR[k], 5).value
spec = [("cm_adj", "相對倍數 rel_mult（Comparable 腿）", lambda x: {"cm_adj": x}, g("cm_adj"), "倍", g("cm_adj") * 1.5, 0.05, 5),
        ("g_cf27", "FY2027 Cloud ERP Suite 對照路徑年增", lambda x: {"g_cf27": x}, g("g_cf27"), "比例", g("g_cf27") - 0.03, 0.0, 0.6),
        ("opx_eta", "營業費用對營收成長的彈性 η", lambda x: {"opx_eta": x}, g("opx_eta"), "比例", g("opx_eta") + 0.1, -0.5, 3.0),
        ("ag27", "FY2027 代理取用費增量營收（EUR M）", lambda x: {"ag27": x}, g("ag27"), "EUR M", g("ag27") * 2, 1, 5e5)]
for k, lab, mk, b0, unit, x1, lo, hi in spec:
    v, st = solve(mk, b0, x1, lo, hi)
    rows.append({"label": lab, "base": b0, "solved": v if v is not None else st, "unit": unit, "note": "使加權目標價＝現價的值；" + st + "；其他輸入維持基準"})
json.dump({"fingerprint": rm["FP"], "px": px, "rows": rows}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
shutil.rmtree(WD, ignore_errors=True)
print(json.dumps(rows, ensure_ascii=False, indent=1))
