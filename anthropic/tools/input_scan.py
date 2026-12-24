#!/usr/bin/env python3
"""逐項掃描全部假設（v0.3.0）：Inputs 每一列標 Assumed／Analogy／Derived 的數值，單獨改成低端與高端後重算，看加權目標價與評等。
第一輪只重算基準情境（情境 A、C 用快照）；目標價變動超過 1% 者，第二輪三個情境都重算。估值頁自己的開關與倍數在 tools/val_sens.py。
輸出 data/input_scan.csv（當日快照，每週換價不重跑）。用法：python3 tools/input_scan.py model/<檔>.xlsx"""
from __future__ import annotations

import csv
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(REPO / "tools"), str(REPO.parent / "tools" / "textdb")]
import rows_csv  # noqa: E402
from val_recalc import full_target, read_names, run_many  # noqa: E402
from val_snapshots import SCN  # noqa: E402

NAMES = ["VAL_TP_W", "VAL_Up_W", "VAL_Rating", "CHK_Errors"]
NEW = {s: SCN[s]["ov"] for s in "AC"}


def borrowed(r):
    return r["tag"] == "Analogy" and "OpenAI" in f"{r['basis']}{r['note']}{r['range_why']}"


def reader(p):
    return read_names(p, NAMES)[0]


def _run(a):
    model, key, side = a
    return key, side, full_target(Path(model), {key: side}, NEW, NAMES, f"s_{key}_{side}")


def main():
    model = Path(sys.argv[1]).resolve()
    rows = [r for r in rows_csv.load(REPO / "data" / "inputs" / "inp.csv") if r["tag"] in ("Assumed", "Analogy", "Derived") and isinstance(r["value"], (int, float))]
    jobs = {"base": {}, **{f"{r['key']}|{s}": {r["key"]: s} for r in rows for s in ("lo", "hi") if r[s] != r["value"]}}
    first = run_many(model, jobs, reader, workers=4)
    base = first.pop("base")["VAL_TP_W"]
    big = [k.split("|") for k, v in first.items() if abs(v["VAL_TP_W"] / base - 1) > 0.01]
    with ProcessPoolExecutor(4) as ex:
        full = {f"{k}|{s}": v for k, s, v in ex.map(_run, [(str(model), k, s) for k, s in big])}
    out = REPO / "data" / "input_scan.csv"
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow("key name tag value lo hi target_lo rating_lo target_hi rating_hi scenarios borrowed basis".split())
        for r in rows:
            got = {s: full.get(f"{r['key']}|{s}") or first.get(f"{r['key']}|{s}") or {"VAL_TP_W": base, "VAL_Rating": ""} for s in ("lo", "hi")}
            w.writerow([r["key"], r["name"], r["tag"], r["value"], r["lo"], r["hi"], got["lo"]["VAL_TP_W"], got["lo"]["VAL_Rating"], got["hi"]["VAL_TP_W"], got["hi"]["VAL_Rating"],
                        "三情境" if [r["key"], "lo"] in big or [r["key"], "hi"] in big else "基準", "OpenAI" if borrowed(r) else "", r["basis"]])
    print(f"{len(rows)} 列、{len(jobs)} 次；第二輪 {len(big)}；基準 {base:.2f}")
    for k, v in sorted(full.items(), key=lambda x: x[1]["VAL_TP_W"]):
        print(k, round(v["VAL_TP_W"], 2), v["VAL_Rating"])


if __name__ == "__main__":
    main()
