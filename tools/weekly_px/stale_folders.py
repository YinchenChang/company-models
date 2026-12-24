"""列出成品有「STALE」（快照過期）的模型資料夾，一行一個；run.sh 在 cascade 第 1 輪後用它決定哪些快照要補跑。
只看有換價清單（px_inputs.json）的一層資料夾；已被隔離的（build/weekly_skip/*.csv）不列。用法：python3 tools/weekly_px/stale_folders.py"""
import csv, glob, os

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
skip = {r[0] for p in glob.glob(os.path.join(ROOT, "build", "weekly_skip", "*.csv")) for r in csv.reader(open(p, encoding="utf-8")) if r}
for m in sorted(glob.glob(os.path.join(ROOT, "*", "px_inputs.json"))):
    f = os.path.basename(os.path.dirname(m))
    if f in skip:
        continue
    for x in glob.glob(os.path.join(ROOT, f, "dist", "*.xlsx")):
        wb = openpyxl.load_workbook(x, data_only=True, read_only=True)
        if any(isinstance(v, str) and v.strip() == "STALE" for ws in wb for row in ws.iter_rows(values_only=True) for v in row):
            print(f)
            break
