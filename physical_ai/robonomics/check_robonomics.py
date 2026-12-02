#!/usr/bin/env python3
"""Robonomics 核對：錯誤值、防空轉、由來源模型獨立重算關鍵輸出、展示頁與活頁簿同名、公開檔字樣。

用法：python3 physical_ai/robonomics/check_robonomics.py [xlsx]（預設 dist/ 下現行版）
Checks 頁的 FAIL 是量測結果（兩個模型不能同時成立），不讓本程式失敗；本程式只在活頁簿本身有錯時回傳非 0。
"""
import glob
import os
import re
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PA = os.path.dirname(HERE)
ERRS = ("#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")
BANNED = ("Andy",)  # 公開檔不寫人名；決策者寫「專案負責人」


def last(d):
    return sorted(glob.glob(os.path.join(PA, d, "dist", "*.xlsx")))[-1]


def name(wb, n):
    sh, ref = wb.defined_names[n].attr_text.split("!")
    return wb[sh.strip("'")][ref.replace("$", "")].value


def main():
    xs = sorted(glob.glob(os.path.join(HERE, "dist", "*_Robonomics_*.xlsx")))
    src = sys.argv[1] if len(sys.argv) > 1 else xs[-1]
    wb = load_workbook(src, data_only=True)
    wf = load_workbook(src)
    bad = []
    errs = [f"{ws.title}!{c.coordinate}" for ws in wb for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith(ERRS)]
    if errs:
        bad.append(f"錯誤值 {len(errs)}：{errs[:5]}")
    nform = sum(1 for ws in wf for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
    empty = [f"{ws.title}!{c.coordinate}" for ws in wf for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("=") and wb[ws.title][c.coordinate].value is None]
    if nform < 100 or empty:
        bad.append(f"防空轉：公式 {nform} 個，未重算 {len(empty)} 個 {empty[:5]}")

    # 由來源模型獨立重算四個關鍵輸出（不經本活頁簿的公式）
    dl = {r[0]: r[2] for r in load_workbook(last("lines/humanoid"), data_only=True)["下游取數"].iter_rows(values_only=True)
          if isinstance(r[0], str) and isinstance(r[2], (int, float))}
    d = {r[0]: r[3] for r in load_workbook(last("lines/humanoid"), data_only=True)["下游取數"].iter_rows(values_only=True)
         if isinstance(r[0], str) and isinstance(r[3], (int, float))}
    tes = [r for r in load_workbook(last("tesla"), data_only=True)["Optimus"].iter_rows(values_only=True)]
    hdr = [str(h)[:6] for h in next(r for r in tes if r[0] == "項目")]
    tb = [r for r in tes if r[0] == "對外交付量"][1]  # 情境 B
    t30, t32 = float(tb[hdr.index("FY2030")]), float(tb[hdr.index("FY2032")])
    tc = [r for r in tes if r[0] == "對外交付量"][2]  # 情境 C（對線「低」）
    exp = {"RB_B_Tesla_2030": t30 / d["SHIP_2030"],
           "RB_B_ScrewRatio_2030": t30 * d["Q_PRS_SCN"] / d["SCREW_UNITS_2030"],
           "RB_B_ScrewRatio_2032": t32 * d["Q_PRS_SCN"] / d["SCREW_UNITS_2032"],
           "RB_C_ScrewRatio_2030": float(tc[hdr.index("FY2030")]) * dl["Q_PRS_SCN"] / dl["SCREW_UNITS_2030"],
           "RB_B_HarmRatio_2032": t32 * d["Q_ROTARY"] / d["HARM_UNITS_2032"]}
    l6 = load_workbook(last("lines/components"), data_only=True)["情境"]
    l2a = {r[0]: r[4] for r in load_workbook(last("lines/industrial_robot"), data_only=True)["下游取數"].iter_rows(values_only=True) if isinstance(r[0], str)}
    exp["RB_B_HarmHumShare_2030"] = d["HARM_UNITS_2030"] / (d["HARM_UNITS_2030"] + l2a["IR.red.hd.units.2030.base"])
    prs = [r for r in l6.iter_rows(values_only=True) if r[0] == "PRS" and r[2] == "基準"][1]  # 第二個＝需求量（萬根）
    exp["RB_B_L6vsL2b_2030"] = prs[7] * 1e4 / d["SCREW_UNITS_2030"]
    for k, v in exp.items():
        got = name(wb, k)
        if not isinstance(got, (int, float)) or abs(got - v) > 1e-9 * max(1, abs(v)):
            bad.append(f"獨立重算不符 {k}：活頁簿 {got}，重算 {v}")

    # 展示頁
    hs = glob.glob(os.path.join(HERE, "dist", "*_Robonomics_*.html"))
    if len(xs) != 1 or len(hs) != 1 or os.path.splitext(os.path.basename(xs[0]))[0] != os.path.splitext(os.path.basename(hs[0]))[0]:
        bad.append("dist/ 應剛好一個 xlsx 與一個同名 html（先跑 build_html.py）")

    # 公開檔字樣
    texts = [(os.path.basename(p), open(p, encoding="utf-8").read()) for p in glob.glob(os.path.join(HERE, "*.py")) + glob.glob(os.path.join(HERE, "*.md")) + hs
             if os.path.basename(p) != "check_robonomics.py"]
    cells = " ".join(str(c.value) for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str))
    for w in BANNED:
        hit = [n for n, t in texts if w in t] + (["xlsx"] if w in cells else [])
        if hit:
            bad.append(f"公開檔出現「{w}」：{hit}")

    k = wb["Checks"]
    res = [(k.cell(r, 2).value, k.cell(r, 3).value) for r in range(1, k.max_row + 1) if k.cell(r, 3).value in ("OK", "FAIL")]
    print(f"檔案：{src}")
    print(f"公式數：{nform}；錯誤值：{len(errs)}；恆等式：{sum(1 for _, v in res if v == 'OK')} OK／{sum(1 for _, v in res if v == 'FAIL')} FAIL（FAIL 為量測結果）")
    for lab, v in res:
        print(f"  {v}  {lab}")
    for b in bad:
        print("  錯誤：", b)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
