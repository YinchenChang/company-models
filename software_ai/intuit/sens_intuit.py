#!/usr/bin/env python3
"""敏感度：In 頁有區間（D 或 F 與 E 不同）的鍵，一次動一個、整本 LibreOffice 重算。
用法：python3 sens_intuit.py <raw.xlsx（base；未含敏感度）> <rowmap.json> <out.json> [JOBS]"""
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


def _rm():
    """相對倍數的對照讀數，由共用工具重算，不寫死：前一版口徑（成長比兩邊都用過去四季）與未限制在近 20 季範圍的幾何平均。"""
    import importlib.util as u
    d = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "tools")
    m = []
    for n in ("px", "rel_target"):
        sp = u.spec_from_file_location(n, os.path.join(d, n + ".py")); x = u.module_from_spec(sp); sp.loader.exec_module(x); m.append(x)
    G = m[1].get("intuit", m[0].DATE)
    return G["today"]["base"], (G["ps_reading"] * G["psg_reading"]) ** 0.5


for k, r in IR.items():
    if k in ("px_date",): continue
    e, d, f = ws.cell(r, 5).value, ws.cell(r, 4).value, ws.cell(r, 6).value
    for side, v in (("低", d), ("高", f)):
        if isinstance(v, (int, float)) and isinstance(e, (int, float)) and v != e:
            lab = ws.cell(r, 2).value
            if k == "tk_pscale" and side == "高": lab += "（上界：只動成本一邊，售價不同步）"
            if k == "route": lab += "（模型組合路由到便宜模型：全部走 Luna）"
            if k == "cm_adj": lab += "（sens.%s）" % ("low" if side == "低" else "high")
            if k == "tv_alt": lab += "（終值改用 FCFF×(1＋g)；DCF 規格第 4 節）"
            if k == "sec_in": lab += "（擔保循環信貸計入債務）"
            if k == "lease_in": lab += "（營業租賃負債不計入債務）"
            if k == "dps_sw": lab += "（股利改用現行年化 5.52）"
            if k == "rsu_vest": lab += "（假設約 1.1M 屬市場條件 RSU 而不計；公司未分列，Assumed）"
            if k == "gap_sw": lab += "（Q2–Q4 現金流全計：補入 11-01 至評價日約 34 天；該段不折現）"
            if k == "mc_sale": lab += "（Mailchimp 出售按簽約條件：DCF 扣交割日起的稅後分部貢獻、Comparable 扣其營收×套用倍數，兩邊加對價 36.8 億；對價稅負方向未查清（Mailchimp 稅基未查；若購入成本高於對價則為資本損失，不計稅偏保守））"
            cases.append((k, side, v, e, lab))
COMBO = [("tk_pscale,link_pass", "高", {"tk_pscale": "F", "link_pass": "F"}, "價格與成本聯動：token 價格 2 倍並同步傳導到每任務售價"),
         ("tk_pscale,link_pass", "低", {"tk_pscale": "D", "link_pass": "F"}, "價格與成本聯動：token 價格 0.5 倍並同步傳導到每任務售價"),
         ("ps_peer", "資料庫", {"ps_peer": ("in", "ps_peer_db")}, "同業 P／S＝資料庫最近一季中位（對照；2026-06-30，6 家；ps_peer_db）"),
         ("cm_adj", "PS", {"cm_adj": ("in", "rel_ps")}, "相對倍數僅 PS 讀數（ps_only）"),
         ("cm_adj", "PSG", {"cm_adj": ("in", "rel_psg")}, "相對倍數僅 PSG 讀數（psg_only）"),
         ("cm_adj", "過去四季", {"cm_adj": ("val", _rm()[0])}, "相對倍數的成長比兩邊都用過去四季（前一版口徑）"),
         ("cm_adj", "不設限", {"cm_adj": ("val", _rm()[1])}, "相對倍數不限制在近 20 季範圍（PS 與 PSG 直接取幾何平均）"),
         ("cm_adj", "現行", {"cm_adj": ("fml", "=Val!B%d" % VR["pp_ratio"])}, "相對倍數＝現行相對值（Val 頁 Intuit 現行 P／S ÷ 同業中位；Comparable 不假設相對位置回到歷史；現行值比 20 季歷史最低還低，可能是結構改變）"),
         ("cm_adj", "1.00", {"cm_adj": ("val", 1.0)}, "相對倍數＝1.00（Comparable 不加歷史溢價；Intuit 現行相對值約 0.75，歷史相對值約 1.14）"),
         ("opx_eta", "持平費用率", {"opx_eta": ("val", 1.0)}, "營業費用與營收同比例成長（FY2028 起費用率持平；η＝1.0，G3 第 1 條下緣）"),
         ("sec_in,lease_in", "債務口徑", {"sec_in": "F", "lease_in": "D"}, "債務口徑：擔保循環信貸 970 計入、營業租賃 789 不計"),
         ("ag27,ex_tt", "命題兩端", {"ag27": "D", "ex_tt": "F"}, "命題兩端偏空：代理取用費增量取低（40）且 TurboTax 風險基數取高（0.60）")]
WD = tempfile.mkdtemp(prefix="intuitsens_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）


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
            wb["In"].cell(IR[kk], 5).value = (col[1] if col[0] in ("val", "fml") else wb["In"].cell(IR[col[1]], 5).value) if isinstance(col, tuple) else wb["In"].cell(IR[kk], 4 if col == "D" else 6).value
        p = os.path.join(d, "case.xlsx"); wb.save(p)
        tp, dcf, rec = recalc(p, os.path.join(WD, f"lo{i % JOBS}"))
        return {"key": k, "side": side, "label": lab, "setting": lab, "tp": tp, "dcf": dcf, "rec": rec}
    k, side, v, e, lab = cases[i]
    d = os.path.join(WD, f"c{i}"); os.makedirs(d)
    wb = openpyxl.load_workbook(RAW)
    wb["In"].cell(IR[k], 5).value = v
    p = os.path.join(d, "case.xlsx"); wb.save(p)
    tp, dcf, rec = recalc(p, os.path.join(WD, f"lo{i % JOBS}"))
    return {"key": k, "side": side, "label": lab, "setting": f"{k}＝{v:g}（基準 {e:g}）", "tp": tp, "dcf": dcf, "rec": rec}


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
