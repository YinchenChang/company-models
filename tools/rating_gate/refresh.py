"""更新對照收盤與分割紀錄（在 GitHub Actions 執行；雲端工作環境連不到 Yahoo）。
重抓近 45 天，成功抓到的代號覆蓋 data/closes_ref.csv 的同一代號；抓不到的保留舊值。新的分割加進 data/splits.csv。
用法：python3 tools/rating_gate/refresh.py [資料夾 …]（不給＝全部）
"""
import csv, datetime as dt, os, subprocess, sys

import facts as X
import px_audit as A


def main():
    S, C = A.symbols(), A.closes()
    keys = sys.argv[1:]
    syms = sorted({s for u in X.universe() if not keys or u[1] in keys or X.PREFIX[u[0]] + u[1] in keys
                   for s in [S(dict(map=u[0], folder=u[1], key=X.PREFIX[u[0]] + u[1], tk=u[3], ccy=u[5][0] if u[5] else None))] if s})
    end, tmp = dt.date.today(), "/tmp/closes_ref.csv"
    subprocess.run([sys.executable, os.path.join(X.ROOT, "tools/px_closes/fetch_closes.py"), str(end - dt.timedelta(days=45)), str(end), tmp, "--only", *syms], check=True, cwd=X.ROOT)
    new = {}
    for r in X.rd(tmp):
        new.setdefault(r["symbol"], {})[r["date"]] = r["close"]
    C.update(new)
    with open(os.path.join(A.D, "closes_ref.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n"); w.writerow(["symbol", "date", "close"])
        w.writerows([s, d, C[s][d]] for s in sorted(C) for d in sorted(C[s]))
    p = os.path.join(A.D, "splits.csv")
    old = {(r["symbol"], r["date"]) for r in X.rd(p)}
    with open(p, "a", encoding="utf-8") as fh:
        for ln in open(tmp + ".splits.txt", encoding="utf-8"):
            if ln.strip() and tuple(ln.split(",")[:2]) not in old:
                fh.write(f"{ln.strip()},Yahoo Finance 日線（{end} 抓）\n")
    print("更新", len(new), "檔；沒抓到", sorted(set(syms) - set(new)))


if __name__ == "__main__":
    main()
