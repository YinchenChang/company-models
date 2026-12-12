#!/usr/bin/env python3
"""對 repo 內全部現行模型跑 engine.py（不經 LibreOffice 重算，逐格對照活頁簿存下的值）。
用法：python3 tools/textdb/engine_all.py [--jobs 2] [--summary <csv>]
結束碼：0＝全部模型全部公式一致；1＝有不一致或不支援的寫法。
"""
import argparse
import csv
import os
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))


def one(p):
    r = subprocess.run([sys.executable, os.path.join(HERE, "engine.py"), p, "--show", "5"], cwd=ROOT, capture_output=True, text=True)
    out = r.stdout.strip().splitlines()
    m = re.search(r"公式 (\d+)；一致 (\d+)；不一致 (\d+)", out[0]) if out else None
    if not m:
        return p, 0, 0, -1, (r.stderr.strip() or "沒有輸出")[-300:]
    return p, int(m.group(1)), int(m.group(2)), int(m.group(3)), "\n".join(out[1:])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--jobs", type=int, default=2)
    ap.add_argument("--summary")
    a = ap.parse_args()
    models = [m for m in subprocess.run([sys.executable, os.path.join(HERE, "current_models.py")], capture_output=True, text=True,
                                        check=True).stdout.split("\n") if m]
    with ThreadPoolExecutor(a.jobs) as ex:
        res = list(ex.map(one, models))
    if a.summary:
        with open(a.summary, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh, lineterminator="\n")
            w.writerow(("model", "formulas", "same", "different", "detail"))
            w.writerows(res)
    bad = [r for r in res if r[3] != 0]
    print(f"現行模型 {len(res)} 個；全部一致 {len(res) - len(bad)} 個；公式 {sum(r[1] for r in res)}；一致 {sum(r[2] for r in res)}；"
          f"不一致 {sum(max(r[3], 0) for r in res)}；無法計算的模型 {sum(1 for r in res if r[3] < 0)}")
    for r in bad[:30]:
        print("—", r[0], f"不一致 {r[3]}")
        print(r[4][:600])
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
