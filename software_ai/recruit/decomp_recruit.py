#!/usr/bin/env python3
"""Recruit v0.2 影響拆解（G14 第 3 節）：以現行建置程式＋舊輸入逐步換到新輸入，整本以 LibreOffice 重算，記錄 DCF／Comparable／加權目標價、上檔空間與評等。
用法：python3 software_ai/recruit/decomp_recruit.py <工作目錄> [輸出 json]
舊輸入（v0.1 成品的值）：現價 16,700（2026-11-27 收盤；評價日與目標時點跟著現價日）、rf 2.704%（2026-11-26）、
同業現價 relmult_hist/out/peer_ps_20261127_recruit.json（三組價格日多數逾期）。匯率 fx 為 H1 FY2026 期間平均（定義不動），不在拆解內。
終值折現慣例：量測與日曆年底相同（差只因兩個閏日），未修改；故『方法變更』列與前一版相同（Val 頁 0.1a）。
相對倍數：三分部 rel_mult 為 Assumed 1.00，且 recruit.json 讀數只入 Sens 對照，故『相對倍數 v2』列不適用（Recruit 不在數值有變的 4 家內）。
財報實績：截至 2026-12-02 無新季度實績，故最後一列＝『市場輸入全換』。LibreOffice 設定檔讀 LO_PROFILE（預設 <工作目錄>/lo）。
"""
import json, os, subprocess, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
WD = sys.argv[1]
OUT = sys.argv[2] if len(sys.argv) > 2 else None
os.makedirs(WD, exist_ok=True)
LO = os.environ.get("LO_PROFILE") or os.path.join(WD, "lo")
OLD_PS = "peer_ps_20261127_recruit.json"
OLD_PX = ["--set", "px=16700", "--set", "px_date=2026-11-27"]
OLD_RF = ["--set", "rf=0.02704", "--set", "rf_date=2026-11-26"]
STEPS = [
    ("0 前一版（v0.1：現價 16,700（11-27）、rf 2.704%、同業 P/S 11-27）", OLD_PX + OLD_RF, OLD_PS),
    ("1 ＋方法變更：終值折現慣例（量測相同，未修改）", OLD_PX + OLD_RF, OLD_PS),
    ("2 ＋相對倍數 v2（不適用：rel_mult 為 Assumed 1.00）", OLD_PX + OLD_RF, OLD_PS),
    ("3a ＋現價與現價日換到 2026-12-02（17,860；評價日與目標時點一併移到 12-02）", OLD_RF, OLD_PS),
    ("3b ＋rf 換到 2026-12-01 值（2.724%）", [], OLD_PS),
    ("3c ＋同業現價 P/S 換到 2026-12-02", [], None),
    ("4 ＋財報實績滾入（無新季度實績，同 3c）＝v0.2 新版", [], None),
]


def recalc(raw, tag):
    od = os.path.join(WD, "o_" + tag); os.makedirs(od, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{LO}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", od, raw],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    return os.path.join(od, os.path.basename(raw))


res = []
cache = {}
for i, (lab, sets, peerfile) in enumerate(STEPS):
    key = (tuple(sets), peerfile)
    if key not in cache:
        raw = os.path.join(WD, f"d{i}.xlsx")
        env = dict(os.environ, ROWMAP=os.path.join(WD, "rm.json"))
        if peerfile:
            env["RC_PEER_PS_FILE"] = peerfile
        subprocess.run([sys.executable, os.path.join(HERE, "build_recruit.py"), raw] + sets, check=True, env=env, stdout=subprocess.DEVNULL)
        VR = json.load(open(os.path.join(WD, "rm.json"), encoding="utf-8"))["VR"]
        V = openpyxl.load_workbook(recalc(raw, f"d{i}"), data_only=True)["Val"]
        cache[key] = {k: V.cell(VR[k], 2).value for k in ("tpdcf", "tpcomp", "tp", "px", "up", "rec")}
    r = dict(cache[key]); r["label"] = lab
    res.append(r)
    print(f"{lab}\n   DCF {r['tpdcf']:.2f}  Comparable {r['tpcomp']:.2f}  加權 {r['tp']:.2f}  現價 {r['px']}  上檔 {r['up']*100:+.2f}%  {r['rec']}", flush=True)
if OUT:
    json.dump(res, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
