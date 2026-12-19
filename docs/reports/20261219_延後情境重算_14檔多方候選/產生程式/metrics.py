# 14 檔延後情境結果表：讀 scen_run.py 輸出 JSON（delay/、persist/）與情境建置重算後的 PL 頁（情境 B 區塊），寫 delay14.csv。
# 欄位：AI 營收占比（FY2027，現行情境 B）、持續偏低下 FY2027／FY2028 EPS 變動、三組上檔與評等、三者最低。
import json, os, csv, openpyxl
D = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
W = "/tmp/work_scen"          # scen_run.py 的暫存資料夾（p_<資料夾>/rc/base.xlsx、scen.xlsx）
ORDER = ["強力放空", "放空", "中立", "買進", "強力買進"]
AI_ROW = {"innolight": "AI 營收", "eoptolink": "AI 營收", "kioxia": "SSD 與儲存：AI 相關", "foxconn": "AI 伺服器營收", "quanta": "AI 伺服器營收",
          "wistron": "本體 AI 系統", "nanya_pcb": "AI 載板", "auras": "液冷營收", "wiwynn": "AI 伺服器營收", "gce": "AI 相關營收（AI 伺服器主板、800G 交換",
          "victory_giant": "AI 相關營收（AI 算力、資料中心、HPC）", "kinsus": "AI 載板", "smci": "AI GPU 平台營收"}
REV = {"wistron": "合併營收"}
def plB(path):
    ws = openpyxl.load_workbook(path, data_only=True)["PL"]; hdr = None; rows = {}; inB = False
    for r in ws.iter_rows(values_only=True):
        a = str(r[0] or "").strip()
        if hdr is None and sum(1 for x in r if isinstance(x, str) and x.startswith("FY20")) >= 3: hdr = r
        if a.startswith("情境 B"): inB = True; continue
        if inB and a.startswith("情境 C"): break
        if inB and a and a not in rows: rows[a] = r
    ix = {}
    for i, x in enumerate(hdr):
        for y in ("FY2027", "FY2028"):
            if isinstance(x, str) and x.startswith(y) and y not in ix: ix[y] = i
    return {k: (v[ix["FY2027"]], v[ix["FY2028"]]) for k, v in rows.items()}
out = []
for f in sorted(os.listdir(f"{D}/delay")):
    k = f[:-5]; d = json.load(open(f"{D}/delay/{f}")); p = json.load(open(f"{D}/persist/{f}"))
    b = d["base"]; recs = [b["rec"], d["scen"]["rec"], p["scen"]["rec"]]
    row = dict(folder=k, base_up=b["up"], base_rec=b["rec"], delay_up=d["scen"]["up"], delay_rec=d["scen"]["rec"],
               persist_up=p["scen"]["up"], persist_rec=p["scen"]["rec"], low=min(recs, key=ORDER.index),
               tp_base=b["tp"], tp_persist=p["scen"]["tp"], tp_chg=p["scen"]["tp"] / b["tp"] - 1, method=d.get("method", "scen_run.py"))
    if k in AI_ROW:
        B0, S0 = plB(f"{W}/p_{k}/rc/base.xlsx"), plB(f"{W}/p_{k}/rc/scen.xlsx")
        rv = REV.get(k, "營收")
        ak = next(x for x in B0 if x.startswith(AI_ROW[k]))
        row.update(ai_share27=B0[ak][0] / B0[rv][0], eps27_chg=S0["EPS"][0] / B0["EPS"][0] - 1, eps28_chg=S0["EPS"][1] / B0["EPS"][1] - 1)
    else:
        row.update(ai_share27=0.20, eps27_chg=None, eps28_chg=None)
    out.append(row)
with open(f"{D}/delay14.csv", "w", encoding="utf-8-sig", newline="") as fh:
    w = csv.DictWriter(fh, fieldnames=list(out[0].keys())); w.writeheader(); w.writerows(out)
for r in out: print(r["folder"], f'AI {r["ai_share27"]:.0%}', r["eps28_chg"] and f'EPS28 {r["eps28_chg"]:+.1%}', f'TP {r["tp_chg"]:+.1%}', r["base_rec"], r["delay_rec"], r["persist_rec"], r["low"])
