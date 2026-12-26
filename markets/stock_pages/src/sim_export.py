"""batch_reissue.py --sim 專用：先用真的 tools/textdb/export_cells.py 匯出活頁簿，再把目標價改成指定值（只改暫存的 cells.csv，不碰活頁簿）。
改法：Val、Coord 頁的目標價、每股情境價值乘上同一個倍數（市場共識不動），上檔空間與評等照規則重算。其他頁（Sens 絕對值等）不動，所以只適合試流程，不是模型結果。"""
import csv, json, os, re, runpy, sys

SIM, real = json.loads(os.environ["STOCK_SIM"]), os.environ["STOCK_SIM_REAL"]
folder = next((f for f in SIM if f"/{f}/dist/" in sys.argv[1]), None)
sys.argv[0] = real; sys.path.insert(0, os.path.dirname(real))
try:
    runpy.run_path(real, run_name="__main__")
except SystemExit as e:
    if e.code:
        raise
if folder:
    p = os.path.join(sys.argv[sys.argv.index("--out") + 1], "cells.csv"); R = list(csv.DictReader(open(p, encoding="utf-8")))
    C = {(r["sheet"], r["cell"]): r for r in R}
    rating = lambda u: "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"
    lab = lambda r: C.get((r["sheet"], "A" + re.sub(r"\D", "", r["cell"])), {}).get("value", "").strip()
    fl = lambda s: float(s) if re.fullmatch(r"-?[\d.]+(e-?\d+)?", s or "") else None
    base = next(fl(r["value"]) for r in R if r["sheet"] == "Val" and r["cell"][0] == "B" and re.match(r"目標價（DCF 與 Comparable 加權", lab(r)) and fl(r["value"]) is not None)
    k = SIM[folder] / base; up = {}
    for r in R:
        a, c, v = lab(r), re.sub(r"\d", "", r["cell"]), fl(r["value"])
        if r["sheet"] not in ("Val", "Coord") or c not in "BCDEFGH" or v is None or "市場共識" in a or "占比" in a:
            continue
        if a.startswith("上檔空間") or (r["sheet"] == "Val" and c == "C" and re.match(r"[①②③]", a)):
            r["value"] = repr((1 + v) * k - 1)
            up.setdefault((r["sheet"], c), []).append((int(re.sub(r"\D", "", r["cell"])), float(r["value"]), a))
        elif re.search(r"目標價|情境價值|情境每股價值", a) and not (r["sheet"] == "Coord" and c == "D" and abs(v) < 1):
            r["value"] = repr(v * k)
    for r in R:
        if r["sheet"] in ("Val", "Coord") and lab(r).startswith("投資建議") and r["value"] in ("強力買進", "買進", "中立", "放空", "強力放空"):
            c, i = re.sub(r"\d", "", r["cell"]), int(re.sub(r"\D", "", r["cell"]))
            q = [x for x in up.get((r["sheet"], c), []) if x[0] < i and re.match(r"上檔空間(：加權目標價|（加權目標價|$)", x[2])]
            r["value"] = rating(q[-1][1])
    with open(p, "w", encoding="utf-8", newline="") as fo:
        w = csv.DictWriter(fo, fieldnames=R[0].keys()); w.writeheader(); w.writerows(R)
