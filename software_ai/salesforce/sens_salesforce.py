#!/usr/bin/env python3
"""敏感度：In 頁有區間（D 或 F 與 E 不同）的鍵，一次動一個、整本 LibreOffice 重算。
用法：python3 sens_salesforce.py <raw.xlsx（base；未含敏感度）> <rowmap.json> <out.json> [JOBS]"""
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
WD = tempfile.mkdtemp(prefix="sfsens_")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）


def recalc_file(path, prof):
    out = os.path.join(os.path.dirname(path), "out")
    os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", out, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    return openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)


# 基準先重算一次：有些輸入（相對倍數、同業成長中位）是公式，基準值要讀算好的值（v0.6）
os.makedirs(os.path.join(WD, "base")); shutil.copy(RAW, os.path.join(WD, "base", "case.xlsx"))
BASE = recalc_file(os.path.join(WD, "base", "case.xlsx"), os.environ.get("LO_PROFILE") or os.path.join(WD, "lo0"))
for k, r in IR.items():
    if k in ("px_date",): continue
    e, d, f = BASE["In"].cell(r, 5).value, ws.cell(r, 4).value, ws.cell(r, 6).value
    for side, v in (("低", d), ("高", f)):
        if isinstance(v, (int, float)) and isinstance(e, (int, float)) and v != e:
            lab = ws.cell(r, 2).value
            if k == "ptok" and side == "高": lab += "（上界：只動成本一邊，售價不同步）"
            if k == "ptok" and side == "低": lab += "（模型組合路由到便宜模型）"
            if k == "cm_adj": lab += "（近 20 季相對 P/S %s）" % ("最低" if side == "低" else "最高")
            if k == "asr_sh": lab += "（ASR 最終交割列入敏感度）"
            cases.append((k, side, v, e, lab))
EV = lambda k: BASE["In"].cell(IR[k], 5).value
# 公司 Q4 指引中值隱含的 Q4 訂閱與支援季增（對照案；不進基準）：(指引中值－模型專業服務 Q4)÷(Apps＋Data 的 Q3)－1；Hedging Q4 假設 0
G_IMPL = None
if all(k in IR for k in ("guid_q4_lo", "guid_q4_hi", "q4g_ps", "ps_q3", "apps_q3", "data_q3")):
    G_IMPL = ((EV("guid_q4_lo") + EV("guid_q4_hi")) / 2 - EV("ps_q3") * (1 + EV("q4g_ps"))) / (EV("apps_q3") + EV("data_q3")) - 1
COMBO = [("ptok,p0", "高", {"ptok": "F", "p0": "F"}, "價格與成本聯動：token 價格與每任務單價同取高端（同步變動）"),
         ("ptok,p0", "低", {"ptok": "D", "p0": "D"}, "價格與成本聯動：token 價格與每任務單價同取低端（同步變動）"),
         ("ps_peer", "資料庫", {"ps_peer": ("in", "ps_peer_db")}, "同業 P／S＝資料庫最近一季中位（對照；v0.2.1 的值）"),
         ("cm_adj", "PS", {"cm_adj": ("in", "rel_ps")}, "相對倍數僅 PS 讀數（ps_only）"),
         ("cm_adj", "PSG", {"cm_adj": ("in", "rel_psg")}, "相對倍數僅 PSG 讀數（psg_only）"),
         ("om27,am28–am32", "v0.5", {"om27": "F", **{"am%d" % y: ("in", "am27") for y in range(28, 33)}}, "利益率照 v0.5 的做法：前三季 21.5% 當全年、收購攤銷不遞減")]
if G_IMPL is not None:
    COMBO.append(("q4g_apps,q4g_data", "對照", {"q4g_apps": ("val", G_IMPL), "q4g_data": ("val", G_IMPL)}, "Q4 季增改取公司 Q4 指引中值隱含的讀數 %+.2f%%（對照；不進基準；專業服務同基準）" % (G_IMPL * 100)))
if "px" in IR:
    COMBO.append(("px", "對照", {"px": ("mul", 0.90)}, "現價 × 0.90（示意：第三方報導盤後約 −10%，非正式收盤；Assumed；只作對照，不進基準）"))


def recalc(path, prof):
    return read(recalc_file(path, prof))


def read(wb):
    V = wb["Val"]
    return V.cell(VR["tp"], 2).value, V.cell(VR["dcf_tp"], 2).value, V.cell(VR["rec"], 2).value, V.cell(VR["up"], 2).value, V.cell(VR["px"], 2).value


def run(i):
    if i >= len(cases):
        k, side, cmap, lab = COMBO[i - len(cases)]
        d = os.path.join(WD, f"c{i}"); os.makedirs(d)
        wb = openpyxl.load_workbook(RAW)
        for kk, col in cmap.items():
            if isinstance(col, tuple) and col[0] == "val": wb["In"].cell(IR[kk], 5).value = col[1]
            elif isinstance(col, tuple) and col[0] == "mul": wb["In"].cell(IR[kk], 5).value = wb["In"].cell(IR[kk], 5).value * col[1]
            else: wb["In"].cell(IR[kk], 5).value = wb["In"].cell(IR[col[1]], 5).value if isinstance(col, tuple) else wb["In"].cell(IR[kk], 4 if col == "D" else 6).value
        p = os.path.join(d, "case.xlsx"); wb.save(p)
        tp, dcf, rec, LAST_UP, LAST_PX = recalc(p, os.environ.get("LO_PROFILE") or os.path.join(WD, f"lo{i % JOBS}"))
        setting = lab
        if k == "px": setting = "現價 %.2f（基準 %.2f × 0.90）；該價格下上檔空間 %+.1f%%（評等欄為該價格下的評等）；Assumed，只作對照" % (LAST_PX, wb["In"].cell(IR["px"], 5).value / 0.90, LAST_UP * 100)
        return {"key": k, "side": side, "label": lab, "setting": setting, "tp": tp, "dcf": dcf, "rec": rec, "up": LAST_UP}
    k, side, v, e, lab = cases[i]
    d = os.path.join(WD, f"c{i}"); os.makedirs(d)
    wb = openpyxl.load_workbook(RAW)
    wb["In"].cell(IR[k], 5).value = v
    p = os.path.join(d, "case.xlsx"); wb.save(p)
    tp, dcf, rec, LAST_UP, LAST_PX = recalc(p, os.environ.get("LO_PROFILE") or os.path.join(WD, f"lo{i % JOBS}"))
    return {"key": k, "side": side, "label": lab, "setting": f"{k}＝{v:g}（基準 {e:g}）", "tp": tp, "dcf": dcf, "rec": rec, "up": LAST_UP}


base_tp, base_dcf, base_rec, base_up, _bpx = read(BASE)
# 以 JOBS 個 profile 平行（同一 profile 不可同時跑）
from collections import defaultdict
groups = defaultdict(list)
for i in range(len(cases) + len(COMBO)): groups[i % JOBS].append(i)
res = {}
def worker(g):
    for i in groups[g]: res[i] = run(i)
with ThreadPoolExecutor(JOBS) as ex: list(ex.map(worker, range(JOBS)))
out = {"fingerprint": rm["FP"], "build_id": rm["BUILD_ID"], "base_tp": base_tp, "base_dcf": base_dcf, "base_rec": base_rec, "base_up": base_up, "cases": [res[i] for i in range(len(cases) + len(COMBO))]}
json.dump(out, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
shutil.rmtree(WD, ignore_errors=True)
print("cases", len(cases), "base", base_tp)
