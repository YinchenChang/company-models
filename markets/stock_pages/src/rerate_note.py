"""每週換價後評等改變的個股：重出內文時，在頁首加「評等為什麼變了」方塊（2026-12-26）。

讀 src/rerate_notes/<日期>.json：{date, note, pages: {資料夾: {px0, d0, tp0, r0, ver, why, weak}}}（前次頁面的現價、日期、目標價、評等；why 是原因、weak 是現在最脆弱的地方）。
現在的現價、目標價、評等讀登錄清單與頁首，不手寫；「只有股價變」＝前次目標價 ÷ 現在股價 − 1。
原頁的「這次改了什麼」（src/fix_notes）收進可展開的舊紀錄，註明是以當時收盤算的。
用法（在 repo 根目錄）：python3 markets/stock_pages/src/rerate_note.py <日期> <資料夾> <頁面.html> <登錄清單.json>；之後跑 refresh_px.py。"""
import csv, html as H, json, os, re, shutil, sys

HERE = os.path.dirname(os.path.abspath(__file__)); SP = os.path.dirname(HERE)
day, key, page, led = sys.argv[1:5]
N = json.load(open(os.path.join(HERE, "rerate_notes", day + ".json"), encoding="utf-8")); d = N["pages"][key]
L = json.load(open(led, encoding="utf-8"))
val = lambda *labs: next(r["value"] for lab in labs for r in L if r["fig"] == "橫幅" and r["label"].startswith(lab))
px, tp = val("最新收盤", "現價"), val("加權目標價")
t = open(page, encoding="utf-8").read(); site = os.path.join(SP, "site", key + ".html"); old = open(site, encoding="utf-8").read()
mver, pxd = re.search(r"｜模型 (v[\d.]+)｜(?:現價日|最新收盤) (\d{4}-\d\d-\d\d)", t).groups()
r1 = re.search(r"<b>評等：([^。<]+)。</b>", t)[1]
rating = lambda u: "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"
f = lambda v: f"{v:,.0f}" if abs(v) >= 1000 else f"{v:,.1f}" if abs(v) >= 100 else f"{v + 1e-9:,.2f}"   # 加 1e-9：6.005 印成 6.01，和前次頁面一致
p = lambda u: f"{u:+.1%}".replace("-", "−")
u0, um, u1 = d["tp0"] / d["px0"] - 1, d["tp0"] / px - 1, tp / px - 1
assert rating(u0) == d["r0"] and rating(u1) == r1, (key, u0, u1, r1)
edge = min((abs(u1 - b) for b in (0.5, 0.25, -0.25, -0.5)))
rows = [[f"前次內文（{d['d0']}）", f(d["px0"]), f(d["tp0"]), p(u0), d["r0"]], ["只有股價變", f(px), f(d["tp0"]), p(um), rating(um)], [f"現在（{pxd}）", f(px), f(tp), p(u1), r1]]
trs = "".join("<tr>" + "".join(f'<td class="{"n" if 0 < i < 4 else ""}">{H.escape(c)}</td>' for i, c in enumerate(r)) + "</tr>" for r in rows)
head = "評等為什麼變了" if d["r0"] != r1 else "評等這週來回跳動"
box = (f'<!--RERATE--><div class="lead"><h3>{head}</h3><p>{H.escape(d["why"])}現在離最近的評等界線 {edge * 100:.1f} 個百分點。</p>'
       '<div class="tw"><table><thead><tr><th></th><th class="n">現價</th><th class="n">目標價</th><th class="n">上檔</th><th>評等</th></tr></thead><tbody>' + trs + "</tbody></table></div>"
       f'<p><b>最脆弱的地方：</b>{H.escape(d["weak"])}</p></div><!--/RERATE-->\n')
m = re.search(r"<!--FIXNOTE-->(.*?)<!--/FIXNOTE-->", old, re.S)
if m and "<details" not in m[1]:
    box += f'<!--FIXNOTE--><details class="more"><summary>前一次修正假設的紀錄（數字都以 {d["d0"]} 收盤計，評等是當時的）</summary>{m[1]}</details><!--/FIXNOTE-->\n'
elif m:
    box += m[0] + "\n"
assert t.count("<nav>") == 1
t = t.replace("<nav>", box + "<nav>")
t, n = re.subn(r"個股閱讀頁 v[12]\.\d（(?:從底層資料重做|實體 AI)[^）]*）", f"個股閱讀頁 {d['ver']}（{N['note']}）", t); assert n >= 1
open(site, "w", encoding="utf-8").write(t); shutil.copy(led, os.path.join(SP, "ledger", key + ".json"))
mp = os.path.join(SP, "manifest.csv"); raw = open(mp, "rb").read(); R = list(csv.reader(open(mp, encoding="utf-8", newline=""))); h = R[0]
r = next(r for r in R[1:] if r[0] == key)
for k, v in (("version", d["ver"]), ("date", N["date"]), ("model_version", mver), ("price_date", pxd), ("source_file", f"{N['date']}_{r[1]}_個股閱讀頁_{d['ver']}.html")):
    r[h.index(k)] = v
csv.writer(open(mp, "w", encoding="utf-8", newline=""), lineterminator="\r\n" if b"\r\n" in raw else "\n").writerows(R)
print(key, d["ver"], p(u0), p(um), p(u1), d["r0"], "→", r1)
