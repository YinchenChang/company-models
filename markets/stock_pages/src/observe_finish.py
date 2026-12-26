"""觀察名單的閱讀頁重出後收尾（2026-12-26）：沿用原頁的「觀察名單」說明框，加上這次重出的原因，並放進 site/、ledger/、manifest.csv。

讀 src/rerate_notes/<日期>.json 的 observe.<資料夾>：{ver, note, sub:[[舊字, 新字], …]}（note 接在說明框最後；sub 更新框內舊字，找不到就停）。
框內的「模型 vX」自動換成本次讀的模型版本；頁首版本列註明列入觀察名單的日期。
用法（在 repo 根目錄）：python3 markets/stock_pages/src/observe_finish.py <日期> <資料夾> <頁面.html> <登錄清單.json>；之後跑 refresh_px.py。"""
import csv, html as H, json, os, re, shutil, sys

HERE = os.path.dirname(os.path.abspath(__file__)); SP = os.path.dirname(HERE)
day, key, page, led = sys.argv[1:5]
N = json.load(open(os.path.join(HERE, "rerate_notes", day + ".json"), encoding="utf-8")); d = N["observe"][key]
t = open(page, encoding="utf-8").read(); site = os.path.join(SP, "site", key + ".html"); old = open(site, encoding="utf-8").read()
mver, pxd = re.search(r"｜模型 (v[\d.]+)｜(?:現價日|最新收盤) (\d{4}-\d\d-\d\d)", t).groups()
box = re.search(r'<div class="obsnote".*?</div>', old, re.S)[0]
since = re.search(r"觀察名單（(\d{4}-\d\d-\d\d) 起）", box)[1]
box, n = re.subn(r"、模型 v[\d.]+，", f"、模型 {mver}，", box); assert n == 1
for a, b in d.get("sub", []):
    assert a in box or b in box, a
    box = box if b in box else box.replace(a, b)
box = re.sub(r"<br><b>這次重出（.*?(?=</div>)", "", box, flags=re.S)
box = box.replace("</div>", f"<br><b>這次重出（{N['date'][:4]}-{N['date'][4:6]}-{N['date'][6:]}）</b>：{H.escape(d['note'])}</div>")
assert t.count("</header>") == 1
t = t.replace("</header>", "</header>" + box, 1)
t, n = re.subn(r"個股閱讀頁 v[12]\.\d（從底層資料重做）", f"個股閱讀頁 {d['ver']}（從底層資料重做；{since} 列入觀察名單）", t); assert n == 1
t = re.sub(r"(資料：)[\w/]*/dist/", r"\1", t)   # 頁尾只留檔名
open(site, "w", encoding="utf-8").write(t); shutil.copy(led, os.path.join(SP, "ledger", key + ".json"))
mp = os.path.join(SP, "manifest.csv"); raw = open(mp, "rb").read(); R = list(csv.reader(open(mp, encoding="utf-8", newline=""))); h = R[0]
r = next(r for r in R[1:] if r[0] == key)
for k, v in (("version", d["ver"]), ("date", N["date"]), ("model_version", mver), ("price_date", pxd), ("source_file", f"{N['date']}_{r[1]}_個股閱讀頁_{d['ver']}.html")):
    r[h.index(k)] = v
csv.writer(open(mp, "w", encoding="utf-8", newline=""), lineterminator="\r\n" if b"\r\n" in raw else "\n").writerows(R)
print(key, d["ver"], mver, pxd)
