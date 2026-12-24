#!/usr/bin/env python3
"""敏感度：In 頁有區間（D 或 F 與 E 不同）的鍵，一次動一個、整本 LibreOffice 重算。
用法：python3 sens_spgi.py <raw.xlsx（base；未含敏感度）> <rowmap.json> <out.json> [JOBS]"""
import json, os, shutil, subprocess, sys, tempfile
from concurrent.futures import ThreadPoolExecutor
import openpyxl
RAW, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
JOBS = int(sys.argv[4]) if len(sys.argv) > 4 else 4
rm = json.load(open(RM, encoding="utf-8"))
IR, VR = rm["IR"], rm["VR"]
wbf = openpyxl.load_workbook(RAW)
ws = wbf["In"]
# Q4 2026 單季假設（四分部 Q4 成長率與利潤率、公司費用、其他調整）只影響 FY2026 一年：合成兩案（全部取低端／全部取高端），不逐鍵列
Q4KEYS = ("gq4_rat", "gq4_idx", "gq4_en", "gq4_mi", "mq4_rat", "mq4_idx", "mq4_en", "mq4_mi", "cc_q4", "adj_q4")
cases = []
for k, r in IR.items():
    if k in ("px_date","rf_date","data_date","build_date","ps_peer_date","fx_date") or k.startswith("scn_") or k in Q4KEYS: continue
    e, d, f = ws.cell(r, 5).value, ws.cell(r, 4).value, ws.cell(r, 6).value
    for side, v in (("低", d), ("高", f)):
        if isinstance(v, (int, float)) and isinstance(e, (int, float)) and v != e:
            lab = ws.cell(r, 2).value
            if k == "ptok" and side == "高": lab += "（上界：只動成本一邊，售價不同步）"
            if k == "ptok" and side == "低": lab += "（模型組合路由到便宜模型）"
            if k == "cm_adj": lab += "（sens.%s）" % ("low" if side == "低" else "high")
            cases.append((k, side, v, e, lab))
Q4LO = {k: ("D" if k not in ("cc_q4", "adj_q4") else "F") for k in Q4KEYS}
Q4HI = {k: ("F" if k not in ("cc_q4", "adj_q4") else "D") for k in Q4KEYS}
COMBO = [(",".join(Q4KEYS), "全低", Q4LO, "Q4 2026 單季：四分部成長率與利潤率取低端、公司費用與其他調整取高端（對 FY2026 最不利）"),
         (",".join(Q4KEYS), "全高", Q4HI, "Q4 2026 單季：四分部成長率與利潤率取高端、公司費用與其他調整取低端（對 FY2026 最有利）"),
         ("ptok,pu_mi,pu_en", "高", {"ptok": "F", "pu_mi": "F", "pu_en": "F"}, "價格與成本聯動：token 單價取高端、同時 MI 與 Energy 的 AI 價格提升取高端（成本漲價可轉嫁）"),
         ("ptok,pu_mi,pu_en", "低", {"ptok": "D", "pu_mi": "D", "pu_en": "D"}, "價格與成本聯動：token 單價取低端、同時 MI 與 Energy 的 AI 價格提升取低端（降價同步讓利）"),
         ("ptok,tok_k", "高", {"ptok": "F", "tok_k": "F"}, "成本雙高：token 單價與每 1,000 美元營收的 token 量同取高端（只動成本一邊）"),
         ("ps_peer", "資料庫", {"ps_peer": ("in", "ps_peer_db")}, "同業 P／S＝資料庫最近一季中位（對照）"),
         ("ps_peer", "只用 MCO、MSCI、ICE", {"ps_peer": ("in", "ps_peer_sub")}, "同業 P／S＝只用 MCO、MSCI、ICE 三家中位（評等與指數、交易所資料；換組後 rel_mult 未重算，只作方向）"),
         ("ps_peer", "只用 FDS、LSEG", {"ps_peer": ("in", "ps_peer_sub2")}, "同業 P／S＝只用 FDS、LSEG 兩家中位（終端與資料平台；換組後 rel_mult 未重算，只作方向）"),
         ("cm_adj", "1.00", {"cm_adj": ("in", "rel_one")}, "相對倍數＝1.00（對照；非量測值）"),
         ("cm_adj", "含PSG", {"cm_adj": ("in", "rel_geo")}, "相對倍數＝PS 與 PSG 兩讀數平均，不剔除併購季"),
         ("cm_adj", "含PSG剔併購", {"cm_adj": ("in", "rel_geox")}, "相對倍數＝PS 與 PSG 兩讀數平均，剔除併購季"),
         ("cm_adj", "半年點", {"cm_adj": ("in", "rel_half")}, "相對倍數只取 6 月底與 12 月底的季點（同業家數一致）"),
         ("sh_out,cash", "買回", {"sh_out": ("in", "sh_pb"), "cash": ("in", "cash_pb")}, "2026-10-01 至評價日的買回（Q4 約 29 億美元）：評價股數與現金同步調整（Assumed）")]
WD = tempfile.mkdtemp(prefix="spgisens_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）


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
            wb["In"].cell(IR[kk], 5).value = wb["In"].cell(IR[col[1]], 5).value if isinstance(col, tuple) else wb["In"].cell(IR[kk], 4 if col == "D" else 6).value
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
