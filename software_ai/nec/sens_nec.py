#!/usr/bin/env python3
"""敏感度：In 頁有區間（D 或 F 與基準 E 不同）的鍵，一次動一個、整本 LibreOffice 重算；另有聯動案例。
用法：python3 sens_nec.py <raw.xlsx（未含敏感度）> <rowmap.json> <out.json> [JOBS]"""
import json, os, shutil, subprocess, sys, tempfile
from concurrent.futures import ThreadPoolExecutor
import openpyxl
RAW, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
JOBS = int(sys.argv[4]) if len(sys.argv) > 4 else 4
rm = json.load(open(RM, encoding="utf-8")); IR, VR = rm["IR"], rm["VR"]
os.makedirs(os.path.join(tempfile.gettempdir(), "scratch", "nec"), exist_ok=True)
WD = tempfile.mkdtemp(prefix="sens_", dir=os.path.join(tempfile.gettempdir(), "scratch", "nec"))
def recalc(path, prof):
    prof = os.environ.get("LO_PROFILE") or prof   # G14：多代理同時建置時指定專屬設定檔（JOBS=1 時單一設定檔）
    out = os.path.join(os.path.dirname(path), "out"); os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", out, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    return openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)
def tp_of(wbv): V = wbv["Val"]; return V.cell(VR["tp"], 2).value, V.cell(VR["tpdcf"], 2).value, V.cell(VR["rec"], 2).value
b = os.path.join(WD, "base"); os.makedirs(b); shutil.copy(RAW, os.path.join(b, "case.xlsx"))
wbase = recalc(os.path.join(b, "case.xlsx"), os.path.join(WD, "lo0"))
base_tp, base_dcf, base_rec = tp_of(wbase)
Ib = wbase["In"]
cases = []
for k, r in IR.items():
    if k in ("px_date", "tp_date", "work_date", "rf_date", "data_date", "val_date"): continue
    e, d, f = (Ib.cell(r, c).value for c in (5, 4, 6))
    for side, v in (("低", d), ("高", f)):
        if isinstance(v, (int, float)) and not isinstance(v, bool) and isinstance(e, (int, float)) and abs(v - e) > 1e-12:
            lab = Ib.cell(r, 2).value
            if k == "rm_adj": lab = "相對倍數 sens." + ("low" if side == "低" else "high") + "（relmult_hist）"
            if k == "dom_2h_dn": lab = "Domestic 2H27 基期下移（下移延續到其後各年）：" + ("2H27 扣 100 十億日圓（地方政府標準化需求退潮；Q&A 摘要，Interested-party）" if side == "低" else "2H27 取公司指引隱含值（FY2027 指引 2,175.0 − 1H27 實績 1,020.7；Interested-party）")
            if k == "beta": lab = "β " + ("＝基準 −0.3（Analogy）" if side == "低" else "取富士通原始 0.74 經 Blume 調整（0.826；同業參照；原始 β 區間 0.32–0.74 的上端）")
            if k == "dil_sh": lab = "PSU 全額計入稀釋股數（PSU 2.214215＋RSU 0.413129；G12-1；基準只計 RSU）"
            if k == "oth_2h": lab = "2H27 其他一次性調節項" + ("＝−4.6（1H27 實績 −2.3 的 2 倍利益）" if side == "低" else "＝+4.6（對稱費用）")
            if k in ("tk_tier", "inf_mult") and side == "高": lab += "（上界：只動成本一邊，價格保留率不同步）"
            if k == "tk_tier" and side == "低": lab += "（模型組合路由到便宜模型：只動成本一邊）"
            cases.append(([(k, v)], side, k, lab, f"{k}＝{v:g}（基準 {e:g}）"))
rets = {x: Ib.cell(IR["ret_" + x], 5).value for x in "ABC"}
cases.append(([("tk_tier", 3), ("inf_mult", 50)] + [("ret_" + x, min(1.0, rets[x] + 0.05)) for x in "ABC"], "高", "tk_tier,inf_mult,ret_A,ret_B,ret_C", "價格與成本聯動：推論成本取高端（最高層級、額外倍數 50）且成本轉嫁客戶（價格保留率各情境 +5 個百分點；同步變動）", "聯動高"))
cases.append(([("tk_tier", 1), ("inf_mult", 1)] + [("ret_" + x, rets[x] - 0.05) for x in "ABC"], "低", "tk_tier,inf_mult,ret_A,ret_B,ret_C", "模型組合路由到便宜模型：推論成本取低端（最低層級、額外倍數 1），客戶同步要求分享（價格保留率各情境 −5 個百分點）", "聯動低"))
_HD = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "relmult_hist", "out")
_g = json.load(open(os.path.join(_HD, "nec.json"), encoding="utf-8"))["sens"]
import importlib.util
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_HD, "..", "..", "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
_pj = json.load(open(os.path.join(_HD, "peer_ps_%s_nec.json" % PX.DATE), encoding="utf-8"))["companies"]["nec"]
_pdb = _pj["groups"]["all"]["db_last_quarter"]["median"]
_cur = _pj["own_ps"] / _pj["groups"]["all"]["peer_median_ps"]
cases.append(([("ps_med", _pdb)], "基準", "ps_med", "同業 P/S＝資料庫最近一季中位（對照）", f"ps_med＝{_pdb:.4g}（資料庫 2026-06-30）"))
cases.append(([("rm_adj", _g["ps_only"])], "基準", "rm_adj", "相對倍數 ps_only（只用 PS 讀數；relmult_hist）", f"rm_adj＝{_g['ps_only']:.4g}（ps_only）"))
if _g.get("psg_only") is not None:
    cases.append(([("rm_adj", _g["psg_only"])], "基準", "rm_adj", "相對倍數 psg_only（只用 PSG 讀數；relmult_hist）", f"rm_adj＝{_g['psg_only']:.4g}（psg_only）"))
_rr = [x["rel"] for x in json.load(open(os.path.join(_HD, "nec.json"), encoding="utf-8"))["ps_series"]]
_r8 = sorted(_rr[-8:]); _m8 = (_r8[3] + _r8[4]) / 2
cases.append(([("rm_adj", _m8)], "基準", "rm_adj", "相對倍數＝最近 8 季中位（對照，不進基準）", f"rm_adj＝{_m8:.4g}（最近 8 季中位）"))
cases.append(([("rm_adj", _cur)], "基準", "rm_adj", "相對倍數＝本公司現行相對值（現行 P/S ÷ 同業中位 P/S；對照，不進基準）", f"rm_adj＝{_cur:.4g}（現行相對值）"))
cases.append(([("lease_x", 0)], "低", "lease_x", "租賃負債全數計入債務（不扣租賃；對照租賃口徑）", "lease_x＝0"))
def run(i):
    edits, side, key, lab, setting = cases[i]
    d = os.path.join(WD, f"c{i}"); os.makedirs(d)
    wb = openpyxl.load_workbook(RAW)
    for k, v in edits: wb["In"].cell(IR[k], 5).value = v
    p = os.path.join(d, "case.xlsx"); wb.save(p)
    tp, dcf, rec = tp_of(recalc(p, os.path.join(WD, f"lo{i % JOBS}")))
    return {"key": key, "side": side, "label": lab, "setting": setting, "tp": tp, "dcf": dcf, "rec": rec}
from collections import defaultdict
groups = defaultdict(list); res = {}
for i in range(len(cases)): groups[i % JOBS].append(i)
def worker(g):
    for i in groups[g]: res[i] = run(i)
with ThreadPoolExecutor(JOBS) as ex: list(ex.map(worker, range(JOBS)))
json.dump({"fingerprint": rm["FP"], "build_id": rm["BUILD_ID"], "base_tp": base_tp, "base_dcf": base_dcf, "base_rec": base_rec, "cases": [res[i] for i in range(len(cases))]}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
shutil.rmtree(WD, ignore_errors=True)
print("cases", len(cases), "base", base_tp)
