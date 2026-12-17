"""個股閱讀頁與三張地圖的接線核對（2026-12-17）。

1. manifest.csv、site/*.html、ledger/*.json 一對一。
2. 三張地圖的 dist/data.json：資料夾在 manifest 裡的個股都已接上閱讀頁（read），且閱讀頁檔存在；manifest 每一頁至少被一張地圖接上。
3. Nomics 風格覆寫段：AI 算力地圖與 AI 軟體地圖的 template.html 逐字相同；實體 AI 地圖的 index.html 含同一段（去註解後）。
用法：python3 markets/stock_pages/check.py"""
import csv, json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
err = []
rows = list(csv.DictReader(open(os.path.join(HERE, "manifest.csv"), encoding="utf-8")))
mf = {r["folder"] for r in rows}
site = {f[:-5] for f in os.listdir(os.path.join(HERE, "site")) if f.endswith(".html")}
led = {f[:-5] for f in os.listdir(os.path.join(HERE, "ledger")) if f.endswith(".json")}
if len(mf) != len(rows):
    err.append("manifest.csv 有重複的資料夾")
for nm, s in (("site", site), ("ledger", led)):
    if s != mf:
        err.append(f"{nm}/ 與 manifest 不一致：多 {sorted(s - mf)}、少 {sorted(mf - s)}")
for r in rows:
    t = open(os.path.join(HERE, "site", r["folder"] + ".html"), encoding="utf-8").read()
    if f"個股閱讀頁 {r['version']}" not in t:
        err.append(f"{r['folder']}：頁首版本不是 manifest 的 {r['version']}")

linked = set()
def maps():
    d = json.load(open(os.path.join(ROOT, "markets/invest_map/dist/data.json"), encoding="utf-8"))
    yield "AI 算力地圖", [(m["folder"], m.get("read")) for m in d["models"].values()]
    d = json.load(open(os.path.join(ROOT, "physical_ai/map/dist/data.json"), encoding="utf-8"))
    yield "實體 AI 地圖", [(m["folder"], m.get("read")) for m in d["models"].values()]
    d = json.load(open(os.path.join(ROOT, "software_ai/map/dist/data.json"), encoding="utf-8"))
    yield "AI 軟體地圖", [(m["folder"], m.get("read")) for m in d["models"].values()]
for name, ms in maps():
    for folder, rd in ms:
        if folder in mf and not rd:
            err.append(f"{name}：{folder} 有閱讀頁但沒接上（請重跑該地圖的 build_html.py）")
        if rd:
            linked.add(folder)
            if rd["page"] != f"stocks/{folder}.html" or folder not in site:
                err.append(f"{name}：{folder} 接到不存在的閱讀頁 {rd['page']}")
notes = []
d = json.load(open(os.path.join(ROOT, "markets/invest_map/dist/data.json"), encoding="utf-8"))
RM = {r["folder"]: r for r in rows}
for m in d["models"].values():
    r = RM.get(m["folder"])
    if r and r["model_version"] and r["model_version"] != m["ver"]:
        notes.append(f"{r['name']}：閱讀頁讀模型 {r['model_version']}，地圖已讀 {m['ver']}（分頁會註明；宜重出閱讀頁）")
if mf - linked:
    err.append(f"這些閱讀頁沒有任何地圖接上：{sorted(mf - linked)}")

def skin(t):
    a = t.index("/* ===== Nomics 閱讀頁風格（"); b = t.index("/* ===== Nomics 閱讀頁風格 結束 ===== */")
    return t[a:b]
c = open(os.path.join(ROOT, "markets/invest_map/template.html"), encoding="utf-8").read()
s = open(os.path.join(ROOT, "software_ai/map/template.html"), encoding="utf-8").read()
if skin(c) != skin(s):
    err.append("Nomics 風格覆寫段：AI 算力地圖與 AI 軟體地圖的 template.html 不一致")
p = open(os.path.join(ROOT, "physical_ai/map/dist/index.html"), encoding="utf-8").read()
if re.sub(r"/\*.*?\*/", "", skin(c), flags=re.S) not in p:
    err.append("實體 AI 地圖 index.html 沒有最新的 Nomics 風格覆寫段（請重跑 physical_ai/map/build_html.py）")

if err:
    print("核對未通過：", *err, sep="\n  ")
    sys.exit(1)
for x in notes:
    print("提醒：", x)
print(f"核對通過：閱讀頁 {len(rows)} 頁，三張地圖共接上 {len(linked)} 頁；風格覆寫段三張一致")
