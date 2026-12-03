#!/usr/bin/env python3
"""CyberAgent v0.2 影響拆解（G14 第 3 節）：以現行建置程式＋舊輸入逐步換到新輸入，整本以 LibreOffice 重算，記錄 DCF／Comparable／加權目標價、上檔空間與評等。
用法：python3 software_ai/cyberagent/decomp_cyberagent.py <工作目錄> [輸出 json]
舊輸入（皆為既有資料檔或 v0.1 成品的值）：現價 1,350、rf 2.704%、匯率 155（v0.1 的 Assumed 值）、現價日 2026-11-27／rf 日 2026-11-26、
同業現價 relmult_hist/out/peer_ps_20261127_cyberagent.json（只有 all 組，視為 Media 組；Game 組取新檔，但單一 P/S 讀數下不使用）。
『單一 P/S』＝v0.1 讀數：Game 組改用 Media 組的同業中位 P/S 與 rel_mult（In 頁 psm_game、rel_game 等於 psm_media、rel_media）。
LibreOffice 設定檔讀 LO_PROFILE（預設 <工作目錄>/lo）。
"""
import json, os, subprocess, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "..", "data", "relmult_hist", "out")
WD = sys.argv[1]
OUT = sys.argv[2] if len(sys.argv) > 2 else None
os.makedirs(WD, exist_ok=True)
LO = os.environ.get("LO_PROFILE") or os.path.join(WD, "lo")
old = json.load(open(os.path.join(DATA, "peer_ps_20261127_cyberagent.json"), encoding="utf-8"))
new = json.load(open(os.path.join(DATA, "peer_ps_20261202_cyberagent.json"), encoding="utf-8"))
mix = json.loads(json.dumps(old))
g = mix["companies"]["cyberagent"]["groups"]
g["Media"] = g["all"]
g["Game"] = new["companies"]["cyberagent"]["groups"]["Game"]
mix_path = os.path.join(WD, "peer_ps_mix_old.json")
json.dump(mix, open(mix_path, "w", encoding="utf-8"), ensure_ascii=False)
med_old = g["Media"]["peer_median_ps"]
rel_all = json.load(open(os.path.join(DATA, "cyberagent.json"), encoding="utf-8"))["groups"]["all"]["geo_base"]
med_new = new["companies"]["cyberagent"]["groups"]["Media"]["peer_median_ps"]
OLD_MKT = ["--set", "px=1350", "--set", "px_date=2026-11-27", "--set", "rf_date=2026-11-26"]
OLD_RF = ["--set", "rf=0.02704"]
OLD_FX = ["--set", "fx=155"]
SINGLE = lambda med: ["--set", f"psm_media={med}", "--set", f"psm_game={med}", "--set", f"rel_media={rel_all}", "--set", f"rel_game={rel_all}"]
STEPS = [
    ("0 前一版（v0.1：現價 1,350、rf 2.704%、同業 P/S 11-27、單一 P/S）", OLD_MKT + OLD_RF + OLD_FX + SINGLE(med_old), mix_path),
    ("1 ＋換現價與匯率到 2026-12-02（現價 1,332.5、USDJPY 160.71；評價日與目標時點一併移到 12-02）", OLD_RF + SINGLE(med_old) + ["--set", "rf_date=2026-11-26"], mix_path),
    ("2 ＋rf 換到 2026-12-01 值（2.724%）", SINGLE(med_old), mix_path),
    ("3 ＋同業現價 P/S 換到 2026-12-02（Media 組中位 %.4f，v0.1 為 %.4f；仍單一 P/S）" % (med_new, med_old), SINGLE(med_new), None),
    ("4 ＋Comparable 改分部 P/S 加總（＝v0.2 新版）", [], None),
]


def recalc(raw, tag):
    od = os.path.join(WD, "o_" + tag); os.makedirs(od, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{LO}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", od, raw],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    return os.path.join(od, os.path.basename(raw))


res = []
for i, (lab, sets, peerfile) in enumerate(STEPS):
    raw = os.path.join(WD, f"d{i}.xlsx")
    env = dict(os.environ, ROWMAP=os.path.join(WD, "rm.json"))
    if peerfile:
        env["CA_PEER_PS_FILE"] = peerfile
    args = []
    for kv in sets:
        args.append(kv)
    subprocess.run([sys.executable, os.path.join(HERE, "build_cyberagent.py"), raw] + args, check=True, env=env, stdout=subprocess.DEVNULL)
    VR = json.load(open(os.path.join(WD, "rm.json"), encoding="utf-8"))["VR"]
    V = openpyxl.load_workbook(recalc(raw, f"d{i}"), data_only=True)["Val"]
    r = {k: V.cell(VR[k], 2).value for k in ("tpdcf", "tpcomp", "tp", "px", "up", "rec")}
    r["label"] = lab
    res.append(r)
    print(f"{lab}\n   DCF {r['tpdcf']:.2f}  Comparable {r['tpcomp']:.2f}  加權 {r['tp']:.2f}  現價 {r['px']}  上檔 {r['up']*100:+.2f}%  {r['rec']}", flush=True)
if OUT:
    json.dump(res, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
