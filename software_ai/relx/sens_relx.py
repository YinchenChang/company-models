#!/usr/bin/env python3
"""敏感度：In 頁有區間（D 或 F 與 E 不同）的鍵，一次動一個、整本 LibreOffice 重算。
用法：python3 sens_relx.py <raw.xlsx（base；未含敏感度）> <rowmap.json> <out.json> [JOBS]"""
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
    if k in ("px_date","rf_date","data_date","build_date","ps_peer_date","fx_date") or k.startswith("scn_"): continue
    e, d, f = ws.cell(r, 5).value, ws.cell(r, 4).value, ws.cell(r, 6).value
    for side, v in (("低", d), ("高", f)):
        if isinstance(v, (int, float)) and isinstance(e, (int, float)) and v != e:
            lab = ws.cell(r, 2).value
            if k == "ptok" and side == "高": lab += "（上界：只動成本一邊，售價不同步）"
            if k == "ptok" and side == "低": lab += "（模型組合路由到便宜模型）"
            if k == "cm_adj": lab += "（sens.%s）" % ("low" if side == "低" else "high")
            cases.append((k, side, v, e, lab))
COMBO = [("ptok,pu", "高", {"ptok": "F", "pu_risk": "F", "pu_stm": "F", "pu_legal": "F"}, "價格與成本聯動：token 單價取高端、同時每客戶年費的價格提升取高端（成本漲價可轉嫁）"),
         ("ptok,pu", "低", {"ptok": "D", "pu_risk": "D", "pu_stm": "D", "pu_legal": "D"}, "價格與成本聯動：token 單價取低端、同時每客戶年費的價格提升取低端（降價同步讓利）"),
         ("ptok,tok_k", "高", {"ptok": "F", "tok_k": "F"}, "成本雙高：token 單價與每 1,000 美元營收的 token 量同取高端（只動成本一邊）"),
         ("ps_peer", "資料庫", {"ps_peer": ("in", "ps_peer_db")}, "同業 P／S＝資料庫最近一季中位（對照）"),
         ("ps_peer", "只用 TRI、WKL、FDS", {"ps_peer": ("in", "ps_peer_sub")}, "同業 P／S＝只用 TRI、WKL、FDS 三家中位（換組後 rel_mult 未重算，只作方向）"),
         ("cm_adj", "1.00", {"cm_adj": ("in", "rel_one")}, "相對倍數＝1.00（對照；舊版預設值，非量測值）"),
         ("rf", "US", {"rf": ("in", "rf_us")}, "rf＝美國 10 年期（現金流為英鎊而折現率取美元利率：幣別錯配案）"),
         ("sh_out", "稀釋", {"sh_out": ("in", "sh_dil")}, "評價股數改用 H1 2026 加權稀釋股數 1,794.1M（DCF 規格 3a 並列；差距來自買回）"),
         ("beta_raw", "LSE", {"beta_raw": ("in", "beta_lse")}, "β 改用倫敦普通股 5 年 β 0.28（基準未載明；ADR 與倫敦 β 同量級，不能代表幣別錯配的影響）"),
         ("sh_out,bb_h2", "舊口徑", {"sh_out": ("in", "sh_0630"), "bb_h2": ("val", 0.0)}, "股數與買回同取 2026-06-30 口徑：1,749.8M 且不扣下半年買回（v0.1 的股數）"),
         ("usd_rev,usd_debt", "舊口徑", {"usd_rev": ("val", 0.0), "usd_debt": ("val", 0.0), "eur_debt": ("val", 0.0)}, "營收與淨債務同時不做匯率換算（v0.1 的口徑：營收用約 1.345、目標價用現匯）"),
         ("ronic_sp", "ROIC", {"ronic_sp": ("in", "ronic_alt")}, "RONIC 改用公司揭露的投入資本報酬率 15.4%（對照；基準為 RONIC＝WACC）")]
WD = tempfile.mkdtemp(prefix="relxsens_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）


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
            wb["In"].cell(IR[kk], 5).value = (col[1] if col[0] == "val" else wb["In"].cell(IR[col[1]], 5).value) if isinstance(col, tuple) else wb["In"].cell(IR[kk], 4 if col == "D" else 6).value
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
