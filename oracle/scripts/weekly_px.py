#!/usr/bin/env python3
"""Oracle 每週換價（2026-12-25 接入 tools/weekly_px；由 tools/weekly_px/run_buyers.sh 呼叫，也可單獨執行）。

只換價格：ORCL 現價（data/inputs/in.csv 的 px、px_date）與七家同業的收盤（px_peers.py 重算同業倍數，寫入 data/peers_sw_latest.json），
都取 markets/prices/closes_latest.csv；其餘輸入不動。現價與同業的收盤日不同就停下。
建置時會再檢查同業檔日期等於現價日，不同就停。之後重跑隨現價變動的整本重算快照（敏感度、反向 DCF 兩份、資金缺口壓力表），再建置、核對、出 HTML（make_v05.sh）。
用法（repo 根目錄）：python3 oracle/scripts/weekly_px.py [--jobs 4]
"""
import csv
import datetime
import os
import subprocess
import sys
from pathlib import Path

O = Path(__file__).resolve().parent.parent
IN = O / "data/inputs/in.csv"


def main():
    jobs = sys.argv[sys.argv.index("--jobs") + 1] if "--jobs" in sys.argv else os.environ.get("JOBS", "4")
    latest = {r["symbol"]: r for r in csv.DictReader(open(O.parent / "markets/prices/closes_latest.csv", encoding="utf-8"))}
    px, day = float(latest["ORCL"]["close"]), latest["ORCL"]["date"]
    if day != latest["MSFT"]["date"]:
        sys.exit(f"ORCL 收盤日 {day} 與同業 {latest['MSFT']['date']} 不同：有代號被隔離或缺值，先查明")
    subprocess.run([sys.executable, str(O / "px_peers.py")], check=True)
    with open(IN, encoding="utf-8", newline="") as fh:
        text = fh.read()
    rows = list(csv.reader(text.splitlines(keepends=True)))
    col = {k: i for i, k in enumerate(rows[0])}
    d = datetime.date.fromisoformat(day)
    new = {
        "px": {"value": repr(px), "note_zh": f"現價（{day} 收盤）",
               "source": f"每週換價：{day} 收盤——markets/prices/closes_latest.csv（Yahoo Finance 日線）；v0.7.0 為 2026-12-23 收盤 117.82；v0.6.1、v0.6.2 為 2026-12-18 收盤 120.46"},
        "px_date": {"value": f"=DATE({d.year},{d.month},{d.day})", "source": f"同 px（{day} 收盤；每週換價）"},
    }
    for r in rows[1:]:
        for k, v in new.get(r[col["name"]], {}).items():
            r[col[k]] = v
    with open(IN, "w", encoding="utf-8", newline="") as fh:
        csv.writer(fh, lineterminator="\r\n" if "\r\n" in text else "\n").writerows(rows)
    subprocess.run([sys.executable, str(O / "scripts" / "reverse_v047.py")], check=True)
    for s in ("sens_v04.py", "reverse_v05.py", "stress_v05.py"):
        subprocess.run([sys.executable, str(O / "scripts" / s), "--jobs", jobs], check=True)
    env = {k: v for k, v in os.environ.items() if k not in ("SENS", "REV", "STRESS")}
    subprocess.run(["bash", str(O / "make_v05.sh")], check=True, env=env)
    print("oracle weekly_px OK", day)


if __name__ == "__main__":
    main()
