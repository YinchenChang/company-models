# 大聯大延後情境近似（模型不讀上游產業量）：AI 曝險 ai_pct（In 頁 Assumed 20%，區間 10–30%）× 2027 年 AI 產業量 −24.861%
# ＝ FY2027 總營收 −ai_pct×0.24861，兩產品線同比例；延後＝FY2028 補回原水準；持續偏低＝不補回（水準永久偏低，偏保守）。
import os, sys, subprocess, glob, json, openpyxl
ROOT="/home/user/company-models"; sys.path.insert(0, ROOT+"/tools/coord"); import coord as CO
T="/tmp/scen/wpgw"; S=0.24861
def ov(a, catch):
    c=a*S; d={"g_mem_27":0.7*(1-c)-1,"g_nm_27":1.05*(1-c)-1}
    if catch: d.update(g_mem_28=0.85/(1-c)-1, g_nm_28=1.06/(1-c)-1)
    return ";".join(f"{k}={v!r}" for k,v in d.items())
J={"base":"", "delay_20":ov(0.2,True), "persist_20":ov(0.2,False), "delay_30":ov(0.3,True), "persist_30":ov(0.3,False)}
env0={k:v for k,v in os.environ.items() if k not in("WPG_OVERRIDE",)}
for n,o in J.items():
    subprocess.run(["python3","wpg/build_wpg.py",f"{T}/raw/{n}.xlsx"],check=True,cwd=ROOT,env={**env0,"WPG_OVERRIDE":o},stdout=subprocess.DEVNULL)
subprocess.run(["soffice","--headless","--calc","--convert-to","xlsx:Calc MS Excel 2007 XML","--outdir",f"{T}/rc"]+sorted(glob.glob(f"{T}/raw/*.xlsx")),check=True,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
out={}
for n,o in J.items():
    wb=openpyxl.load_workbook(f"{T}/rc/{n}.xlsx",data_only=True); V=CO.val_rows(wb["Val"])
    r={k:wb["Val"].cell(V[k],2).value for k in CO.KEYS}; r["rec"]=CO.rec(r["up"]); r["override"]=o; out[n]=r
    print(n, f"{r['tp']:.2f} {r['up']:+.1%} {r['rec']}")
json.dump(out,open("/tmp/scen/wpg_proxy.json","w"),ensure_ascii=False,indent=1)
