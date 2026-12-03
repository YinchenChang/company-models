"""每週換價：地圖資料活頁簿升版後，dist/ 只留現行版（docs/plan/dist_現行版規則.md；舊版在 git 歷史）。

用法：python3 tools/weekly_px/prune_map_dist.py   （在 build_xlsx.py、build_html.py 之後執行）
build_xlsx.py 升版時會先讀回上一版的黃底輸入，所以必須等新檔產生後才刪舊檔。
只刪 markets/invest_map/dist/ 頂層的 *_AI算力地圖_資料_*.xlsx 與 *_AI投資地圖_資料_*.xlsx 中非最新的檔；
最新一份的判定與 build_xlsx.py／build_html.py 相同（先日期、再版號）。
"""
import glob
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
D = os.path.join(ROOT, "markets", "invest_map", "dist")
GLOBS = ("*_AI算力地圖_資料_*.xlsx", "*_AI投資地圖_資料_*.xlsx")


def key(path):
    b = os.path.basename(path)
    m = re.match(r"(\d{8})_.*_v([\d.]+)\.xlsx$", b)
    return (m.group(1), tuple(int(x) for x in m.group(2).split("."))) if m else (b, ())


def main():
    books = sorted({f for g in GLOBS for f in glob.glob(os.path.join(D, g))}, key=key)
    if not books:
        print("找不到地圖資料活頁簿"); sys.exit(1)
    for f in books[:-1]:
        os.remove(f)
        print("移除舊版：", os.path.basename(f))
    print("現行版：", os.path.basename(books[-1]))


if __name__ == "__main__":
    main()
