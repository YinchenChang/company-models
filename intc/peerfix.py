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
