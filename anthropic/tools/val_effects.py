#!/usr/bin/env python3
"""v0.3.0 逐項影響：由舊算法（v0.2.6 口徑、同一天股價）開始，一次加入一項改動，三個情境都重算後取加權目標價。
第 5 項是 v0.3.1 的同業倍數一致算法，第 6 項是 v0.3.2 的 SpaceX 合約，第 7 項是 v0.3.3 的同業法時點。全部假設逐項改成低、高端的檢查在 tools/input_scan.py。
輸出 data/val_effects.csv（group, step, label, target, dcf, comp, upside, rating, px, px_date）；是當日快照，每週換價不重跑。
用法：python3 tools/val_effects.py model/<檔>.xlsx"""
from __future__ import annotations

import csv
import re
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import openpyxl

REPO = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(REPO / "tools")]
from val_recalc import full_target  # noqa: E402
from val_sens import OLD_SCN  # noqa: E402
from val_snapshots import SCN  # noqa: E402

NAMES = ["VAL_TP_W", "VAL_TP_DCF", "VAL_TP_CompAdj", "VAL_Up_W", "VAL_Rating", "VAL_Px"]
NEW = {s: SCN[s]["ov"] for s in "AC"}
FWD = {"val_ntm_fwd_switch": 0}
SPX = {"s1f_spacex_fee_switch": 0, **FWD}
OLDM = {"val_comp_method": 0, **SPX}
IPO = {"ipo_final_switch": 0, "ipo_px": 74, "p_overallot_switch": 0}
SUB = {"g_cons_2026": 3, "g_seats_2026": 3}
STEPS = [("改動", "0", "舊算法（v0.2.6），股價與同業倍數更新到同一天", {"rev_est_switch": 0, "cost_scale_switch": 0, **IPO, **SUB, **OLDM}, OLD_SCN),
         ("改動", "1", "營收改以公司自己的數據為起點（三種方法取中位數）", {"cost_scale_switch": 0, **IPO, **SUB, **OLDM}, NEW),
         ("改動", "2", "成本跟著營收放大", {**IPO, **SUB, **OLDM}, NEW),
         ("改動", "3", "上市改用最終招股說明書（83 美元、超額配售全額行使）", {**SUB, **OLDM}, NEW),
         ("改動", "4", "2026 年訂閱改用前九月實績", OLDM, NEW),
         ("改動", "5", "同業倍數與獲利率改取自同一家公司（v0.3.1）", SPX, NEW),
         ("改動", "6", "SpaceX 合約改依上市文件，每月 31 億美元（v0.3.2）", FWD, NEW),
         ("改動", "7", "同業法改乘 12 個月後起算一年的營收（v0.3.3）", {}, NEW)]


def _run(a):
    model, tag, ov, scn = a
    return tag, full_target(Path(model), ov, scn, NAMES, tag)


def main():
    model = Path(sys.argv[1]).resolve()
    ws = openpyxl.load_workbook(model, read_only=True, data_only=True)["Val"]
    day = next(m.group(1) for (v,) in ws.iter_rows(min_col=1, max_col=1, values_only=True) if (m := re.match(r"現價（(\d{4}-\d\d-\d\d) 收盤）", str(v or ""))))
    jobs = [(str(model), f"eff{s}", ov, scn) for _g, s, _l, ov, scn in STEPS]
    with ProcessPoolExecutor(4) as ex:
        res = dict(ex.map(_run, jobs))
    with open(REPO / "data" / "val_effects.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow("group step label target dcf comp upside rating px px_date".split())
        for g, s, lab, _o, _c in STEPS:
            v = res[f"eff{s}"]
            w.writerow([g, s, lab, v["VAL_TP_W"], v["VAL_TP_DCF"], v["VAL_TP_CompAdj"], v["VAL_Up_W"], v["VAL_Rating"], v["VAL_Px"], day])
            print(s, lab, round(v["VAL_TP_W"], 2), v["VAL_Rating"])


if __name__ == "__main__":
    main()
