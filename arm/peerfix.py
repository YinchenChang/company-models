# 同業前瞻本益比改用最新共識（在每週換價之後執行）：前瞻 P/E＝hook 換價後的收盤 ÷ data/inputs/peers.csv 的未來 12 個月每股盈餘
import csv, os, sys


def apply(wb, folder):
    root = os.path.dirname(folder)
    sys.path.insert(0, os.path.join(root, "tools", "weekly_px"))
    import hook
    P = {r["symbol"]: r for r in csv.DictReader(open(os.path.join(folder, "data", "inputs", "peers.csv"), encoding="utf-8"))}
    ws, done = wb["Val"], []
    for r in range(1, ws.max_row + 1):
        s = ws.cell(r, 2).value
        if s in P and not str(ws.cell(r, 3).value or "").startswith("本公司") and ws.cell(r, 6).value and "party" in str(ws.cell(r, 6).value) and s not in done:
            p = P[s]
            px = float(hook.latest(s)[0])
            ws.cell(r, 3).value = f"={px:.10g}/{float(p['ntm_eps']):.10g}"
            ws.cell(r, 5).value = f"收盤 {px:,.10g} ÷ 未來 12 個月每股盈餘 {float(p['ntm_eps']):,.10g}（{p['asof']}）：{p['basis']}。來源：{p['source']}"
            done.append(s)
    assert set(done) == set(P), (done, list(P))
    return "peerfix：" + "、".join(done)


def anchor(wb, folder):
    """換價前先把同業倍數設成「錨點收盤 ÷ 最新共識 EPS」，讓 hook 與 verify.py 用同一個錨點（px_inputs.json）。"""
    import json
    P = {r["symbol"]: float(r["ntm_eps"]) for r in csv.DictReader(open(os.path.join(folder, "data", "inputs", "peers.csv"), encoding="utf-8"))}
    for it in json.load(open(os.path.join(folder, "px_inputs.json"), encoding="utf-8"))["items"]:
        if it["kind"] == "scale" and it.get("symbol") in P and it["sheet"] == "Val":
            wb["Val"][it["cell"]].value = float(it["anchor_close"]) / P[it["symbol"]]
