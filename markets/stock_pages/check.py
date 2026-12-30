"""個股閱讀頁與三張地圖的接線核對（2026-12-17）。

1. manifest.csv、site/*.html、ledger/*.json 一對一。
2. 三張地圖的 dist/data.json：資料夾在 manifest 裡的個股都已接上閱讀頁（read），且閱讀頁檔存在；manifest 每一頁至少被一張地圖接上。
3. Nomics 風格覆寫段：AI 算力地圖與 AI 軟體地圖的 template.html 逐字相同；實體 AI 地圖的 index.html 含同一段（去註解後）。
4. 每頁內文的評等、目標價、模型版本和地圖現值一致（body_facts.py，2026-12-26）。加 --body（發布內文前必跑，publish_stock_pages.sh 已接）
   不一致即失敗；不加時只提醒，因為每週自動換價只換價格框，擋下會讓所有頁面都停在舊價（框內另有「內文評等已過時」的提示）。
用法：python3 markets/stock_pages/check.py [--body]"""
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
# 台股頁對外不公開目標價（實體 AI 地圖）：改版方塊也不能寫出以元計的目標價（2026-12-30）
for f in sorted(site):
    x = open(os.path.join(HERE, "site", f + ".html"), encoding="utf-8").read()
    if "台股不公開目標價" in x and re.search(r"目標價由 [\d,.]+ 改為|同一收盤價下目標價 [\d,.]+", x):
        err.append(f"{f}：台股頁的改版說明寫出目標價（batch_reissue.hide_tp 沒有套用）")
notes = []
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

sys.path.insert(0, HERE)
from body_facts import mismatches
from refresh_px import box, box_tw
# 換價框兩種樣式都實際產生一次：平常內文與地圖一致時不會走到「評等過時」的提示，程式錯了也不會被發現
assert "收支不足" in box(("USD", 10, "2026-01-02", 12, "2026-01-01", "v0", True), "2026-01-01", "買進")
assert "中立" in box_tw("買進", "中立")
for f, nm, _, _, why in mismatches():
    (err if "--body" in sys.argv else notes).append(f"{nm}（{f}）內文過時：{why}；請重出內文")

if err:
    print("核對未通過：", *err, sep="\n  ")
    sys.exit(1)
for x in notes:
    print("提醒：", x)
print(f"核對通過：閱讀頁 {len(rows)} 頁，三張地圖共接上 {len(linked)} 頁；風格覆寫段三張一致")
