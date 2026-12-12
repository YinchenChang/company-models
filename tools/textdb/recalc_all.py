#!/usr/bin/env python3
"""recalc.py 的全量驗收：每個現行模型
  1) 用 openpyxl 讀入再存出（公式格的值被清掉，等同建置程式剛寫出的檔）；
  2) 用 recalc.py 由程式重算並寫回；
  3) 用 tools/xlsx_diff.py 與 repo 內的現行成品逐格比對（值；容差 1e-9），並確認公式文字逐格相同。
用法：python3 tools/textdb/recalc_all.py <暫存資料夾> [--jobs 2]
結束碼：0＝全部差異 0；1＝有差異。
"""
import argparse
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))


def formulas(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f":
                    out[(ws.title, c.coordinate)] = c.value if isinstance(c.value, str) else getattr(c.value, "text", str(c.value))
    return out


def one(args):
    i, p, tmp = args
    raw, out = os.path.join(tmp, f"raw{i:03d}.xlsx"), os.path.join(tmp, f"out{i:03d}.xlsx")
    src = os.path.join(ROOT, p)
    openpyxl.load_workbook(src).save(raw)
    r = subprocess.run([sys.executable, os.path.join(HERE, "recalc.py"), raw, out], capture_output=True, text=True)
    if r.returncode != 0:
        return p, False, "recalc 失敗：" + (r.stderr.strip() or r.stdout.strip())[-300:]
    d = subprocess.run([sys.executable, os.path.join(ROOT, "tools", "xlsx_diff.py"), out, src], capture_output=True, text=True)
    same_f = formulas(out) == formulas(src)
    os.remove(raw); os.remove(out)
    ok = d.returncode == 0 and same_f
    return p, ok, "" if ok else (d.stdout.strip()[-400:] + ("" if same_f else "；公式文字不同"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("tmp")
    ap.add_argument("--jobs", type=int, default=2)
    a = ap.parse_args()
    os.makedirs(a.tmp, exist_ok=True)
    models = [m for m in subprocess.run([sys.executable, os.path.join(HERE, "current_models.py")], capture_output=True, text=True,
                                        check=True).stdout.split("\n") if m]
    with ThreadPoolExecutor(a.jobs) as ex:
        res = list(ex.map(one, [(i, m, a.tmp) for i, m in enumerate(models)]))
    bad = [r for r in res if not r[1]]
    print(f"現行模型 {len(res)} 個；由程式重算寫回後與現行成品逐格相同 {len(res) - len(bad)} 個；有差異 {len(bad)} 個")
    for r in bad[:20]:
        print("—", r[0]); print("  ", r[2])
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
