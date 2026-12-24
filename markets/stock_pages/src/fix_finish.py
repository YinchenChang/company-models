"""修正版閱讀頁收尾（2026-12-24）：在頁首重點觀察之後插入「這次改了什麼」前後對照表，並放進 site/、ledger/、manifest.csv。

前後對照的內容讀 src/fix_notes/<資料夾>.json（鍵：ver 頁面版本、note 版本說明、prev 前版目標價與評等、rows 每項假設、weak 最脆弱的假設、check 挑戰結果）；
rows 每列：[假設, 前版, 本版（低–高）, 依據強度, 只改這一項的上檔]。現版的目標價、上檔、評等讀登錄清單，不手寫。
用法（在 repo 根目錄）：python3 markets/stock_pages/src/fix_finish.py <資料夾> <頁面.html> <登錄清單.json>"""
import csv, html as H, json, os, re, shutil, sys

HERE = os.path.dirname(os.path.abspath(__file__)); SP = os.path.dirname(HERE)


def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


key, page, led = sys.argv[1:4]
d = json.load(open(os.path.join(HERE, "fix_notes", key + ".json"), encoding="utf-8"))
L = json.load(open(led, encoding="utf-8"))
val = lambda lab: next(r["value"] for r in L if r["fig"] == "橫幅" and r["label"] == lab)
# 現價標籤各頁不同（「現價」「現價（模型用）」「最新收盤（日期）」）；清單沒有現價的頁用第 4 個參數帶入
px = (float(sys.argv[4]) if len(sys.argv) > 4 else
      next(r["value"] for lab in ("現價", "現價（模型用）", "最新收盤") for r in L
           if r["fig"] == "橫幅" and (r["label"] == lab or lab == "最新收盤" and r["label"].startswith(lab)) and isinstance(r["value"], (int, float))))
tp = val("加權目標價")
t = open(page, encoding="utf-8").read()
mver = re.search(r"｜模型 (v[\d.]+)｜(?:現價日|最新收盤) (\d{4}-\d\d-\d\d)", t)
f = lambda v: f"{v:,.0f}" if abs(v) >= 1000 else f"{v:,.2f}".rstrip("0").rstrip(".") if abs(v) >= 100 else f"{v:,.2f}"
p = lambda u: f"{u:+.1%}".replace("-", "−")
e = H.escape
b0 = d["prev"]; u0, u1 = b0["tp"] / px - 1, tp / px - 1
r0, r1 = b0.get("rating") or rating(u0), d.get("rating") or rating(u1)   # 註記檔可指定「收支不足」等不由上檔空間決定的評等
rt = f"評等維持<b>{r1}</b>" if r0 == r1 else f"評等由{r0}改為<b>{r1}</b>"
trs = "".join("<tr>" + "".join(f'<td class="{"n" if i == 4 else ""}">{e(c)}</td>' for i, c in enumerate(r)) + "</tr>" for r in d["rows"])
box = (f'<!--FIXNOTE--><div class="lead"><h3>這次改了什麼</h3><p>目標價由 {f(b0["tp"])} 改為 <b>{f(tp)}</b>，上檔空間由 {p(u0)} 改為 <b>{p(u1)}</b>，{rt}（同以 {mver[2]} 收盤 {f(px)} 計；模型 {b0["ver"]} → {mver[1]}）。{e(d["why"])}</p>'
       '<div class="tw"><table><thead><tr><th>假設</th><th>修正前</th><th>修正後（低–高）</th><th>依據強度</th><th class="n">只改這一項的上檔</th></tr></thead><tbody>' + trs + "</tbody></table></div>"
       f'<p><b>最脆弱的假設：</b>{e(d["weak"])}</p><p><b>獨立挑戰：</b>{e(d["check"])}</p></div><!--/FIXNOTE-->\n')
assert t.count("<nav>") == 1
t = t.replace("<nav>", box + "<nav>")
t, n = re.subn(r"個股閱讀頁 v[12]\.\d（從底層資料重做[^）]*）", f"個股閱讀頁 {d['ver']}（{d['note']}）", t)
assert n >= 1
open(os.path.join(SP, "site", key + ".html"), "w", encoding="utf-8").write(t)
shutil.copy(led, os.path.join(SP, "ledger", key + ".json"))
m = os.path.join(SP, "manifest.csv")
raw = open(m, "rb").read()
rows = list(csv.reader(open(m, encoding="utf-8", newline=""))); h = rows[0]
for r in rows[1:]:
    if r[0] == key:
        for k, v in (("version", d["ver"]), ("date", d["date"]), ("model_version", mver[1])):
            r[h.index(k)] = v
        for i, k in enumerate(h):
            if re.fullmatch(r"\d{4}-\d\d-\d\d", r[i]): r[i] = mver[2]
            if r[i].endswith(".html"): r[i] = f"{d['date']}_{r[1]}_個股閱讀頁_{d['ver']}.html"
        break
else:
    raise SystemExit(f"manifest 沒有 {key}")
csv.writer(open(m, "w", encoding="utf-8", newline=""), lineterminator="\r\n" if b"\r\n" in raw else "\n").writerows(rows)
print(key, d["ver"], f(tp), p(u1), r1)
