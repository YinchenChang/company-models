#!/usr/bin/env python3
"""敏感度：In 頁有區間（D 或 F 與 E 不同）的鍵，一次動一個、整本 LibreOffice 重算。
用法：python3 sens_sap.py <raw.xlsx（base；未含敏感度）> <rowmap.json> <out.json> [JOBS]"""
import json, os, shutil, subprocess, sys, tempfile
from concurrent.futures import ThreadPoolExecutor
import openpyxl
RAW, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
JOBS = int(sys.argv[4]) if len(sys.argv) > 4 else 4
rm = json.load(open(RM, encoding="utf-8"))
IR, VR = rm["IR"], rm["VR"]
wbf = openpyxl.load_workbook(RAW)
ws = wbf["In"]
cases = []
for k, r in IR.items():
    if k in ("px_date",): continue
    e, d, f = ws.cell(r, 5).value, ws.cell(r, 4).value, ws.cell(r, 6).value
    for side, v in (("低", d), ("高", f)):
        fe = isinstance(e, str) and e.startswith("=")      # 基準由公式算出的列（例：cm_adj）也要有低／高案例
        if isinstance(v, (int, float)) and (fe or (isinstance(e, (int, float)) and v != e)):
            lab = ws.cell(r, 2).value
            if k == "tk_pscale" and side == "高": lab += "（上界：只動成本一邊，售價不同步）"
            if k == "route": lab += "（模型組合路由到便宜模型：全部走 Luna）"
            if k == "cm_adj": lab += "（自身近 20 季相對 P／S 最%s）" % ("低" if side == "低" else "高")
            cases.append((k, side, v, e, lab))
COMBO = [("tk_pscale,link_pass", "高", {"tk_pscale": "F", "link_pass": "F"}, "價格與成本聯動：token 價格 2 倍並同步傳導到每動作售價"),
         ("tk_pscale,link_pass", "低", {"tk_pscale": "D", "link_pass": "F"}, "價格與成本聯動：token 價格 0.5 倍並同步傳導到每動作售價"),
         ("ps_peer", "資料庫", {"ps_peer": ("in", "ps_peer_db")}, "同業 P／S＝資料庫最近一季中位（對照；2026-09-30，僅 2 家）"),
         ("cm_adj", "PS", {"cm_adj": ("in", "rel_ps")}, "相對倍數僅 PS 讀數（ps_only，不看成長）"),
         ("cm_adj", "共識成長", {"cm_adj": ("fml", "=MAX($E${rel_min},MIN($E${rel_max},SQRT($E${rel_ps}*$E${rel_psgh}*0.118/$E${pg_med})))")}, "成長比的 SAP 一邊改用 2027 年賣方共識 11.8%（SAP 官網彙整，2026-11-10；DCF 不變）"),
         ("cm_adj", "過去四季", {"cm_adj": ("in", "rel_ttm")}, "相對倍數改用過去四季成長比（v0.2 的做法）"),
         ("cm_adj", "方法v1", {"cm_adj": ("in", "rel_v1")}, "相對倍數：方法 v1 對照（舊值 0.410；成長比取 2 家同業、美元年增）"),
         ("cm_adj", "係數1", {"cm_adj": ("val", 1.0)}, "相對倍數＝1（與同業中位同倍數；診斷案）"),
         ("cm_adj", "現行", {"cm_adj": ("fml", "=$E${px}*$E${sh_out}/39387/$E${ps_peer}")}, "相對倍數＝現行相對值（股價對同業的倍數維持現狀；診斷案）"),
         ("exp_ratio27,opx_eta", "指引延續", {"opx_eta": ("val", 0.72)}, "2028 年起成本費用增速也維持營收增速的約 85%（營業費用彈性 0.72）"),
         ("opx_eta", "持平費用率", {"opx_eta": ("val", 1.0)}, "營業費用與營收同比例成長（費用率持平；η＝1.0）")]
WD = tempfile.mkdtemp(prefix="sapsens_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）


def recalc(path, prof):
    out = os.path.join(os.path.dirname(path), "out")
    os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", out, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    wb = openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)
    V = wb["Val"]
    return V.cell(VR["tp"], 2).value, V.cell(VR["dcf_tp"], 2).value, V.cell(VR["rec"], 2).value


def run(i):
    if i >= len(cases):
        k, side, cmap, lab = COMBO[i - len(cases)]
        d = os.path.join(WD, f"c{i}"); os.makedirs(d)
        wb = openpyxl.load_workbook(RAW)
        for kk, col in cmap.items():
            wb["In"].cell(IR[kk], 5).value = (col[1] if col[0] == "val" else __import__("re").sub(r"\{(\w+)\}", lambda m: str(IR[m.group(1)]), col[1]) if col[0] == "fml" else wb["In"].cell(IR[col[1]], 5).value) if isinstance(col, tuple) else wb["In"].cell(IR[kk], 4 if col == "D" else 6).value
        p = os.path.join(d, "case.xlsx"); wb.save(p)
        tp, dcf, rec = recalc(p, os.path.join(WD, f"lo{i % JOBS}"))
        return {"key": k, "side": side, "label": lab, "setting": lab, "tp": tp, "dcf": dcf, "rec": rec}
    k, side, v, e, lab = cases[i]
    d = os.path.join(WD, f"c{i}"); os.makedirs(d)
    wb = openpyxl.load_workbook(RAW)
    wb["In"].cell(IR[k], 5).value = v
    p = os.path.join(d, "case.xlsx"); wb.save(p)
    tp, dcf, rec = recalc(p, os.path.join(WD, f"lo{i % JOBS}"))
    return {"key": k, "side": side, "label": lab, "setting": f"{k}＝{v:g}（基準 {e if isinstance(e, str) else format(e, 'g')}）", "tp": tp, "dcf": dcf, "rec": rec}


b = os.path.join(WD, "base"); os.makedirs(b)
shutil.copy(RAW, os.path.join(b, "case.xlsx"))
base_tp, base_dcf, base_rec = recalc(os.path.join(b, "case.xlsx"), os.path.join(WD, "lo0"))
# 以 JOBS 個 profile 平行（同一 profile 不可同時跑）
from collections import defaultdict
groups = defaultdict(list)
for i in range(len(cases) + len(COMBO)): groups[i % JOBS].append(i)
res = {}
def worker(g):
    for i in groups[g]: res[i] = run(i)
with ThreadPoolExecutor(JOBS) as ex: list(ex.map(worker, range(JOBS)))
out = {"fingerprint": rm["FP"], "build_id": rm["BUILD_ID"], "base_tp": base_tp, "base_dcf": base_dcf, "base_rec": base_rec, "cases": [res[i] for i in range(len(cases) + len(COMBO))]}
json.dump(out, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
shutil.rmtree(WD, ignore_errors=True)
print("cases", len(cases), "base", base_tp)
