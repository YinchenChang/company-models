#!/usr/bin/env python3
"""Recruit 個股模型 v0.3 敏感度：In 頁每個有低／高區間的鍵一次改一個，整本以 LibreOffice 重算，記錄加權目標價。
用法：python3 software_ai/recruit/sens_recruit.py <工作目錄> <輸出 sens.json> [JOBS]
LibreOffice 設定檔根目錄讀 LO_PROFILE（預設 <工作目錄>/lo；各案例在其後加 _<tag><次數>，不與其他代理共用）。
"""
import json, os, subprocess, sys, tempfile, concurrent.futures as cf
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
WD, OUT = sys.argv[1], sys.argv[2]
JOBS = int(sys.argv[3]) if len(sys.argv) > 3 else 1
os.makedirs(WD, exist_ok=True)
LOP = os.environ.get("LO_PROFILE") or os.path.join(WD, "lo")
rm_path = os.path.join(WD, "rowmap_base.json")
base_raw = os.path.join(WD, "base_raw.xlsx")
env = dict(os.environ, ROWMAP=rm_path)
subprocess.run([sys.executable, os.path.join(HERE, "build_recruit.py"), base_raw], check=True, env=env, stdout=subprocess.DEVNULL)
rm = json.load(open(rm_path, encoding="utf-8"))
VR = rm["VR"]


def recalc(raw, tag):
    od = os.path.join(WD, "o_" + tag)
    os.makedirs(od, exist_ok=True)
    for _try in range(3):
        rc = subprocess.run(["soffice", f"-env:UserInstallation=file://{LOP}_{tag}{_try}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", od, raw],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8")).returncode
        if rc == 0 and os.path.exists(os.path.join(od, os.path.basename(raw))): break
    else:
        raise RuntimeError("soffice 重算失敗：" + raw)
    return os.path.join(od, os.path.basename(raw))


def read(x):
    wb = openpyxl.load_workbook(x, data_only=True)
    V = wb["Val"]
    return {"tp": V.cell(VR["tp"], 2).value, "dcf": V.cell(VR["tpdcf"], 2).value, "gate": V.cell(VR["fcf_gate"], 2).value, "rec": V.cell(VR["rec"], 2).value}


def run(case):
    k, side, v = case
    tag = f"{k}_{side}".replace("|", "_").replace("@", "c_")
    raw = os.path.join(WD, f"c_{tag}.xlsx")
    sets = []
    for kv in (v.split(";") if k.startswith("@") else [f"{k}={v}"]):
        sets += ["--set", kv]
    subprocess.run([sys.executable, os.path.join(HERE, "build_recruit.py"), raw] + sets, check=True, stdout=subprocess.DEVNULL)
    return f"{k}|{side}", read(recalc(raw, tag))


def build_base(tag):
    """基準活頁簿：建置並重算；回傳（路徑、活頁簿、CO_W 用到的三個分部營收）。"""
    subprocess.run([sys.executable, os.path.join(HERE, "build_recruit.py"), base_raw], check=True, env=env, stdout=subprocess.DEVNULL)
    x = recalc(base_raw, tag)
    wb = openpyxl.load_workbook(x, data_only=True)
    return x, wb, {k: wb["Val"].cell(VR[lab], 3).value for k, lab in (("hrt", "pm_hrt"), ("stf", "pm_stf"), ("mmt", "pm_mmt"))}


# 守門：CO_W（全公司歷史中位的權重，data/co_w.json）須與基準活頁簿 Val 頁情境 B 目標時點分部營收一致（誤差 1%）。
# 換價會改匯率、分部營收跟著變；超過 1% 時更新 co_w.json 並重建基準一次，仍不一致才失敗（2026-12-25 以模擬股價預演抓到）
COW_F = os.path.join(HERE, "data", "co_w.json")
bx, wbk, _act = build_base("base")
_cow = json.load(open(COW_F, encoding="utf-8"))
_off = lambda: [k for k, v in _act.items() if abs(v / _cow["CO_W"][k] - 1) > 0.01]
if _off():
    _cow["CO_W"] = {k: round(v, 1) for k, v in _act.items()}
    json.dump(_cow, open(COW_F, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("CO_W 已更新：", _cow["CO_W"], flush=True)
    bx, wbk, _act = build_base("base2")
    if _off():
        raise SystemExit(f"CO_W 更新後仍與基準 Val 頁相差 > 1%：{_off()}")
base = read(bx)
fp = wbk["Sens"].cell(rm["SE_FP"], 4).value
cases = [(k, s, v) for k, s, v in rm["SENS_DEF"]]
res = {}
with cf.ThreadPoolExecutor(JOBS) as ex:
    for key, r in ex.map(run, cases):
        res[key] = r
        print(key, round(r["tp"], 2), flush=True)
# 反解：主導變數＝美國 ARPJ 年增整體平移（arpj_shift，FY2027–FY2032 每年加上），割線法求加權目標價＝現價
wbi = wbk["In"]
px = wbi.cell(rm["IN"]["px"], 5).value
x0 = wbi.cell(rm["IN"]["arpj_shift"], 5).value


def tp_at(x, tag):
    raw = os.path.join(WD, f"rv_{tag}.xlsx")
    subprocess.run([sys.executable, os.path.join(HERE, "build_recruit.py"), raw, "--set", f"arpj_shift={x}"], check=True, stdout=subprocess.DEVNULL)
    return read(recalc(raw, "rv" + tag))["tp"]


xa, fa = x0, base["tp"] - px
xb = x0 + 0.02
fb = tp_at(xb, "b") - px
xs, tps = xb, fb + px
for i in range(5):
    xn = xb - fb * (xb - xa) / (fb - fa)
    tn = tp_at(xn, f"n{i}")
    xa, fa, xb, fb = xb, fb, xn, tn - px
    xs, tps = xn, tn
    print("reverse", i, round(xn, 6), round(tn, 4), flush=True)
    if abs(tn - px) < 0.01:
        break
json.dump({"base_tp": base["tp"], "fp": fp, "cases": res, "reverse": {"x": xs, "tp": tps, "px": px, "var": "arpj_shift"}}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("base", base["tp"], "fp", fp)
