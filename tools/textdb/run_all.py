#!/usr/bin/env python3
"""對 repo 內全部現行模型 Excel 匯出文字版並逐格核對。
用法：python3 tools/textdb/run_all.py <輸出資料夾> [--jobs 2]
輸出資料夾下每個模型一個子資料夾（路徑的 / 換成 __），內含 cells.csv、names.csv、sheets.csv；另寫 summary.csv。
結束碼：0＝全部匯出並核對通過；1＝有模型失敗。
"""
import argparse
import csv
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))


def one(args):
    p, out = args
    d = os.path.join(out, p.replace('/', '__'))
    tool = os.path.join(HERE, 'export_cells.py')
    r1 = subprocess.run([sys.executable, tool, p, '--out', d], cwd=ROOT, capture_output=True, text=True)
    r2 = subprocess.run([sys.executable, tool, p, '--check', d], cwd=ROOT, capture_output=True, text=True) if r1.returncode == 0 else r1
    ok = r1.returncode == 0 and r2.returncode == 0
    n = nf = 0
    if r1.returncode == 0:
        for row in csv.DictReader(open(os.path.join(d, 'sheets.csv'), encoding='utf-8')):
            n += int(row['cells']); nf += int(row['formulas'])
    return p, ok, n, nf, (r1.stderr + r2.stdout + r2.stderr).strip()[-300:] if not ok else ''


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('out')
    ap.add_argument('--jobs', type=int, default=2)
    a = ap.parse_args()
    models = subprocess.run([sys.executable, os.path.join(HERE, 'current_models.py')], capture_output=True, text=True, check=True).stdout.split('\n')
    models = [m for m in models if m]
    os.makedirs(a.out, exist_ok=True)
    with ThreadPoolExecutor(a.jobs) as ex:
        res = list(ex.map(one, [(m, a.out) for m in models]))
    with open(os.path.join(a.out, 'summary.csv'), 'w', newline='', encoding='utf-8') as fh:
        w = csv.writer(fh, lineterminator='\n')
        w.writerow(('model', 'ok', 'cells', 'formulas', 'message'))
        w.writerows(res)
    bad = [r for r in res if not r[1]]
    print(f'現行模型 {len(res)} 個；通過 {len(res) - len(bad)}；失敗 {len(bad)}；儲存格 {sum(r[2] for r in res)}；公式 {sum(r[3] for r in res)}')
    for r in bad[:20]:
        print('失敗：', r[0], r[4])
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
