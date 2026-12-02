#!/usr/bin/env python3
"""線 6 核對：錯誤值、內部檢核，以及「讀線」是否讀對——由來源線成品獨立重算，不經本活頁簿的公式。

用法：python3 check_components.py [xlsx]（預設 dist/ 下最新檔；須先以 build_components.py --recalc 產生含快取值的成品）
"""
import glob
import os
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
LINES = os.path.dirname(HERE)
YEARS = list(range(2026, 2033))
SC = ["低", "基準", "高"]
TOL = 1e-6


def last(d):
    return sorted(glob.glob(os.path.join(LINES, d, "dist", "*.xlsx")))[-1]


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else last("components")
    wb = load_workbook(src, data_only=True)
    wf = load_workbook(src)
    bad = []
    errs = [f"{ws.title}!{c.coordinate}" for ws in wb for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith(("#", "Err:"))]
    if errs:
        bad.append(f"錯誤值 {len(errs)}：{errs[:5]}")
    nform = sum(1 for ws in wf for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
    empty = sum(1 for ws in wf for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("=") and wb[ws.title][c.coordinate].value is None)
    if nform < 1000 or empty:
        bad.append(f"防空轉：公式 {nform} 個，未重算 {empty} 個")
    if abs(wb["說明"]["C2"].value or 0) > TOL:
        bad.append(f"內部檢核 說明!C2 ≠ 0：{wb['說明']['C2'].value}")

    # 本檔情境頁 B 表（需求量，萬）與計算頁出貨量
    units = {}
    blk = None
    for r in wb["情境"].iter_rows(values_only=True):
        if isinstance(r[0], str) and r[0].startswith(("A.", "B.", "C.")):
            blk = r[0][0]
        if blk == "B" and r[2] in SC and isinstance(r[3], (int, float)):
            units[(r[0], SC.index(r[2]))] = dict(zip(YEARS, r[3:10]))
    vol = {}
    s_ = None
    for r in wb["計算"].iter_rows(values_only=True):
        if isinstance(r[0], str) and r[0].startswith("3."):
            s_ = int(r[0][2]) - 1
            hdr = None
        elif s_ is not None and r[0] == "年":
            hdr = list(r)
        elif s_ is not None and r[0] in YEARS and hdr:
            vol[(s_, r[0])] = dict(zip(hdr[2:], r[2:]))
        elif isinstance(r[0], str) and r[0].startswith("4."):
            s_ = None

    # 輸入頁 H 表（讀入值）與計算頁的「美國以外」路徑
    hx = {}
    for r in wb["輸入"].iter_rows(values_only=True):
        if r[0] == "RT_US" and r[2] in SC:
            hx[("RT_US", SC.index(r[2]))] = dict(zip(YEARS, r[3:10]))
    rtx = [dict(zip(YEARS, r[2:9])) for r in wb["計算"].iter_rows(values_only=True) if r[0] == "RTX"]
    if len(rtx) != 3:
        bad.append("計算頁找不到三個情境的 RTX 列")

    # 來源線
    d2b = {r[0]: (r[2], r[3], r[4]) for r in load_workbook(last("humanoid"), data_only=True)["下游取數"].iter_rows(values_only=True)
           if isinstance(r[0], str) and isinstance(r[3], (int, float))}
    d2a = {r[0]: r[4] for r in load_workbook(last("industrial_robot"), data_only=True)["下游取數"].iter_rows(values_only=True)
           if isinstance(r[0], str) and r[0].startswith("IR.")}
    w1 = load_workbook(last("robotaxi"), data_only=True)["情境"]
    h1 = list(next(w1.iter_rows(min_row=1, max_row=1, values_only=True)))
    rt = [r for r in w1.iter_rows(values_only=True) if r[0] == "年新增車輛需求（擴車＋汰換）"]
    sfx = ("lo", "base", "hi")
    n = 0

    def cmp(label, got, exp):
        nonlocal n
        n += 1
        if not isinstance(got, (int, float)) or abs(got - exp) > TOL * max(1, abs(exp)):
            bad.append(f"讀線不符 {label}：本檔 {got}，來源重算 {exp}")

    for s in range(3):
        for y in YEARS:
            v = vol[(s, y)]
            cmp(f"人形出貨 {SC[s]} {y}", v["人形機器人"], d2b[f"SHIP_{y}"][s] / 1e4)
            cmp(f"絲杠需求 {SC[s]} {y}", units[("PRS", s)][y], d2b[f"SCREW_UNITS_{y}"][s] / 1e4)
            cmp(f"諧波需求 {SC[s]} {y}", units[("HR", s)][y],
                (d2b[f"HARM_UNITS_{y}"][s] + d2a[f"IR.red.hd.units.{y}.{sfx[s]}"]) / 1e4)
            cmp(f"RV 需求 {SC[s]} {y}", units[("RV", s)][y], d2a[f"IR.red.rv.units.{y}.{sfx[s]}"] / 1e4)
            cmp(f"非協作裝機 {SC[s]} {y}", v["工業機器人（傳統）"], d2a[f"IR.inst.trad.{y}.{sfx[s]}"] / 1e4)
            cmp(f"協作裝機 {SC[s]} {y}", v["協作機器人"], d2a[f"IR.inst.cobot.{y}.{sfx[s]}"] / 1e4)
            if y >= 2027:  # Robotaxi：H 表美國值＝線 1a；全球＝美國＋美國以外
                us = rt[s][h1.index(y)] / 1e4
                cmp(f"Robotaxi 美國 {SC[s]} {y}", hx.get(("RT_US", s), {}).get(y), us)
                cmp(f"Robotaxi 全球＝美國＋美國以外 {SC[s]} {y}", v["Robotaxi 新增車輛"], us + rtx[s][y])

    print(f"檔案：{src}")
    print(f"公式數：{nform}；錯誤值：{len(errs)}；讀線比對 {n} 項；不符 {len(bad)} 項")
    for b in bad:
        print("  錯誤：", b)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
