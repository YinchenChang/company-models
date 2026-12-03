#!/usr/bin/env python3
"""工作單 G15 第 4 節：影響拆解（整本 LibreOffice 重算，不用估的）。
逐步開啟 build_salesforce.py 的 G15_STEPS 分組（rev→cost→bs→sh→acq→oth），每步建置、重算、讀 Val 頁；
步驟 0（G15_STEPS 為空）＝以 v0.3 的輸入與營收公式重建，用來確認 v0.4 程式能回復 v0.3 數字。
用法：python3 impact_v04.py <工作目錄> <輸出 json> [v0.3 成品 xlsx（核對回復用）]
環境變數 LO_PROFILE 指定 LibreOffice 設定檔路徑。"""
import json, os, subprocess, sys
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
WD, OUT = sys.argv[1], sys.argv[2]
V03 = sys.argv[3] if len(sys.argv) > 3 else None
PROF = os.environ.get("LO_PROFILE") or os.path.join(WD, "lo")
STEPS = [("v03", "v0.3（Q2 FY27 實績；以 v0.3 輸入與營收公式由 v0.4 程式重建）", ""),
         ("rev", "＋營收：前三季實績與 Q4 季節性假設", "rev"),
         ("cost", "＋費用率改以前三季實績為基準", "rev,cost"),
         ("bs", "＋資產負債表（現金、有價證券、策略投資、債務）", "rev,cost,bs"),
         ("sh", "＋股數（ASR 結算）", "rev,cost,bs,sh"),
         ("acq", "＋併購假設（acq27 全年 200M → Q4 併購增量 0）", "rev,cost,bs,sh,acq"),
         ("oth", "＋其他（股利、股票薪酬占比、業外淨額、EPS 股數、cRPO 等）＝v0.4", "rev,cost,bs,sh,acq,oth")]


def run(tag, steps):
    d = os.path.join(WD, "impact_" + tag); os.makedirs(d, exist_ok=True)
    env = dict(os.environ, G15_STEPS=steps, LC_ALL="C.UTF-8")
    raw, rm = os.path.join(d, "raw.xlsx"), os.path.join(d, "rowmap.json")
    subprocess.run([sys.executable, os.path.join(HERE, "build_salesforce.py"), raw, "--rowmap", rm], check=True, env=env, stdout=subprocess.DEVNULL)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{PROF}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", os.path.join(d, "out"), raw],
                   check=True, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    rmj = json.load(open(rm, encoding="utf-8")); VR, STR = rmj["VR"], rmj["STR"]
    wb = openpyxl.load_workbook(os.path.join(d, "out", "raw.xlsx"), data_only=True)
    V, P = wb["Val"], wb["PL"]
    g = lambda k, c=2: V.cell(VR[k], c).value
    return {"tag": tag, "steps": steps, "dcf": g("dcf_tp"), "comp": g("comp_tp"), "tp": g("tp"), "up": g("up"), "rec": g("rec"), "val_rec": g("val_rec"),
            "px": g("px"), "sh": g("sh"), "netcash": g("netcash"), "wacc": g("wacc"), "gate_b": g("gate_b"),
            "rev27": P.cell(STR["營收"], 6).value, "om27": P.cell(STR["營業利益率"], 6).value, "rev28": P.cell(STR["營收"], 7).value}


rows = []
for tag, lab, st in STEPS:
    r = run(tag, st); r["label"] = lab; rows.append(r)
    print(tag, "dcf %.4f comp %.4f tp %.4f up %.4f %s" % (r["dcf"], r["comp"], r["tp"], r["up"], r["rec"]), flush=True)
res = {"rows": rows}
if V03:
    wb = openpyxl.load_workbook(V03, data_only=True); V = wb["Val"]
    vals = {}
    for row in V.iter_rows(min_col=1, max_col=2):
        a, b = row[0].value, row[1].value
        if isinstance(a, str) and isinstance(b, (int, float)):
            if a.startswith("DCF 目標價（情境加權"): vals["dcf"] = b
            elif a.startswith("Comparable 目標價（P／S 主腿；情境加權"): vals["comp"] = b
            elif a.startswith("加權目標價（DCF 與 Comparable"): vals["tp"] = b
            elif a.startswith("上檔空間（相對現價）"): vals["up"] = b
    res["v03_file"] = vals
    res["v03_reproduced"] = all(abs(vals[k] - rows[0][k]) < 1e-6 for k in ("dcf", "comp", "tp", "up"))
    print("v0.3 file", vals, "reproduced", res["v03_reproduced"])
json.dump(res, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
