"""個股閱讀頁登錄：三張地圖（AI 算力、實體 AI、軟體 AI）共用。

manifest.csv 一列一頁（folder＝公司模型資料夾名）。網站上的位置是 gh-pages 的 stocks/<folder>.html，
由 publish_stock_pages.sh 發布；地圖的「個股模型」分頁有閱讀頁者改嵌閱讀頁，沒有的維持原模型 HTML。"""
import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))


def reading_pages():
    out = {}
    with open(os.path.join(HERE, "manifest.csv"), encoding="utf-8") as f:
        for r in csv.DictReader(f):
            p = os.path.join(HERE, "site", r["folder"] + ".html")
            if not os.path.exists(p):
                raise SystemExit(f"manifest.csv 列了 {r['folder']}，但 site/{r['folder']}.html 不存在")
            out[r["folder"]] = {"name": r["name"], "ver": r["version"],
                                "date": f"{r['date'][:4]}-{r['date'][4:6]}-{r['date'][6:]}",
                                "model_ver": r["model_version"], "px_date": r["price_date"],
                                "page": f"stocks/{r['folder']}.html"}
    return out
