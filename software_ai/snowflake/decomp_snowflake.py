#!/usr/bin/env python3
"""G14 影響拆解（第 3 節）：各步驟整本重算（LibreOffice）後讀 Val 頁，寫 data/decomp_v03_20261203.json。
步驟由 build_snowflake.py 的環境變數 SNOW_STEP 決定（old＝重現 v0.2.4；m＝＋方法變更；x＋市場輸入；xq＋Q3 實績營收與 LTM；xr＋毛利率校準；new＝＋資產負債表）。
用法：python3 decomp_snowflake.py <工作資料夾> <LibreOffice 設定檔資料夾>   （JOBS 固定 1）"""
import json, os, subprocess, sys, shutil
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
WD, LO = sys.argv[1], sys.argv[2]
OLD = os.path.join(HERE, "dist", "_待刪除", "20261202_Snowflake個股模型_v0.2.4.xlsx")


def recalc(src, outdir):
    os.makedirs(outdir, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{LO}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir, src],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), check=True)
    return os.path.join(outdir, os.path.basename(src))


def read(path, rm):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; VR = rm["VR"]
    g = lambda k, c=2: V.cell(VR[k], c).value
    return {"dcf_tp": g("dcf_tp"), "comp_tp": g("comp_tp"), "tp": g("tp"), "up": g("up"), "rec": g("rec"), "px": g("px"), "ev": [g("ev", c) for c in (3, 4, 5)],
            "sh": g("sh"), "netcash": g("netcash"), "wacc": g("wacc"), "peer_ps": wb["In"].cell(rm["IR"]["peer_ps"], 5).value,
            "pgm27": wb["Seg"].cell(rm["SR"]["B"]["pgm"], 6).value, "om27": wb["PL"].cell(rm["STR"]["營業利益率"], 6).value}


res = {}
wbo = openpyxl.load_workbook(OLD, data_only=True); Vo = wbo["Val"]
lab = {Vo.cell(r, 1).value: r for r in range(1, 60) if Vo.cell(r, 1).value}
rowv = lambda t, c=2: next(Vo.cell(r, c).value for k, r in lab.items() if k.startswith(t))
res["old_file"] = {"dcf_tp": rowv("DCF 目標價（情境加權"), "comp_tp": rowv("Comparable 目標價（情境加權"), "tp": rowv("加權目標價（DCF"), "up": rowv("上檔空間"), "rec": rowv("估值評等"), "px": rowv("現價"),
                   "ev": [rowv("企業價值 EV", c) for c in (3, 4, 5)]}
for st in ("old", "m", "x", "xq", "xr", "new"):
    d = os.path.join(WD, "step_" + st); os.makedirs(d, exist_ok=True)
    env = dict(os.environ, SNOW_STEP=st)
    subprocess.run([sys.executable, os.path.join(HERE, "build_snowflake.py"), os.path.join(d, "raw.xlsx"), "--rowmap", os.path.join(d, "rowmap.json")], env=env, check=True, stdout=subprocess.DEVNULL)
    rm = json.load(open(os.path.join(d, "rowmap.json"), encoding="utf-8"))
    res[st] = read(recalc(os.path.join(d, "raw.xlsx"), os.path.join(d, "out")), rm)
    if st == "m":   # 評等跨級歸因：前一版輸入＋只換同業中位 P/S（新值＝new 步驟的 peer_ps 欄在市場步驟之後才有，故先讀 x 的值）
        pass
# 歸因：m 步驟只把同業中位 P/S 換成 x 步驟的值
d = os.path.join(WD, "step_m"); rm = json.load(open(os.path.join(d, "rowmap.json"), encoding="utf-8"))
wb = openpyxl.load_workbook(os.path.join(d, "raw.xlsx")); wb["In"].cell(rm["IR"]["peer_ps"], 5).value = res["x"]["peer_ps"]
os.makedirs(os.path.join(WD, "attr"), exist_ok=True); wb.save(os.path.join(WD, "attr", "m_peer.xlsx"))
res["m_peer_only"] = read(recalc(os.path.join(WD, "attr", "m_peer.xlsx"), os.path.join(WD, "attr", "out")), rm)
# 歸因：xq 步驟（Q3 實績營收錨點＋LTM 迴歸）中，把 LTM 列（迴歸輸入）換回前一版的 LTM，只留營收錨點
d = os.path.join(WD, "step_xq"); rm = json.load(open(os.path.join(d, "rowmap.json"), encoding="utf-8"))
wb = openpyxl.load_workbook(os.path.join(d, "raw.xlsx")); Qs = wb["Q"]
for c_, v_ in zip((2, 3, 4, 6), (5434.653, 3917.406, 673.241, 1641.922)): Qs.cell(rm["QLTM"], c_).value = v_
wb.save(os.path.join(WD, "attr", "xq_anchor_only.xlsx"))
res["xq_anchor_only"] = read(recalc(os.path.join(WD, "attr", "xq_anchor_only.xlsx"), os.path.join(WD, "attr", "out")), rm)
json.dump(res, open(os.path.join(HERE, "data", "decomp_v03_20261203.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(json.dumps({k: (round(v["dcf_tp"], 3), round(v["comp_tp"], 3), round(v["tp"], 3), round(v["up"], 4), v["rec"]) for k, v in res.items()}, ensure_ascii=False, indent=1))
