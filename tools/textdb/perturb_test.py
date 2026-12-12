#!/usr/bin/env python3
"""擾動測試：證明 engine.py 不是「只在現行數值下剛好相同」。

做法：把活頁簿裡每個非整數的數值輸入乘上一個隨機倍數（預設 0.9–1.1，亂數種子固定），
交給 LibreOffice 重算存檔，再用 engine.py 重算同一本，逐格比對。兩個計算器在另一組輸入下也要逐格相同。
需要 LibreOffice（soffice）；只在本機或手動觸發時跑，不是日常建置的一環。

用法：python3 tools/textdb/perturb_test.py <輸出資料夾> <檔1.xlsx> [檔2.xlsx …] [--seed 1] [--lo 0.9 --hi 1.1]
結束碼：0＝全部一致；1＝有不一致。
"""
import argparse
import os
import random
import subprocess
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))


def perturb(src, dst, rnd, lo, hi):
    wb = openpyxl.load_workbook(src)
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if c.data_type == "n" and isinstance(v, float) and v != int(v):
                    c.value = v * rnd.uniform(lo, hi)
                    n += 1
    wb.save(dst)
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("out")
    ap.add_argument("files", nargs="+")
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--lo", type=float, default=0.9)
    ap.add_argument("--hi", type=float, default=1.1)
    a = ap.parse_args()
    os.makedirs(os.path.join(a.out, "raw"), exist_ok=True)
    os.makedirs(os.path.join(a.out, "lo"), exist_ok=True)
    bad = 0
    for i, f in enumerate(a.files):
        name = f"m{i:03d}.xlsx"
        raw = os.path.join(a.out, "raw", name)
        n = perturb(f, raw, random.Random(a.seed + i), a.lo, a.hi)
        subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir",
                        os.path.join(a.out, "lo"), raw], capture_output=True, timeout=900)
        r = subprocess.run([sys.executable, os.path.join(HERE, "engine.py"), os.path.join(a.out, "lo", name), "--show", "3"],
                           capture_output=True, text=True)
        line = (r.stdout.strip().splitlines() or [r.stderr.strip()[-200:]])
        print(f"{f}｜擾動 {n} 個輸入｜" + line[0].split(": ", 1)[-1], flush=True)
        for x in line[1:]:
            print("   ", x[:300])
        bad += r.returncode != 0
    print(f"擾動測試：{len(a.files)} 個模型；不一致的模型 {bad} 個")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
