#!/usr/bin/env python3
"""Robonomics 展示頁：只讀 dist/ 內已重算的 xlsx 快取值，產生單檔 HTML（不做任何計算）。

用法（repo 根目錄）：python3 physical_ai/robonomics/build_html.py
產出：dist/<同名>.html；發布時複製為站上 physical_ai/robonomics/index.html。
"""
import datetime
import html
import re
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
# 頁面開頭的「五張圖＋五張表」（規格：docs/plan/nomics趨勢圖規格.md v2.0）：只取自 trend/CURRENT 指向的趨勢活頁簿，本頁不做任何計算。
# 先跑共用檢查，有 ERROR 即停。趨勢活頁簿由 trend/build_trend.py 產生與逐點對回。
sys.path.insert(0, str(HERE.parents[1] / "tools" / "trend_charts"))
from check_trend import check as _check_trend  # noqa: E402
from trend_svg import load_trend, render_band  # noqa: E402

trend_path = HERE / "trend" / (HERE / "trend" / "CURRENT").read_text(encoding="utf-8").split()[0]
_chk = _check_trend(str(trend_path), datetime.date.today())
if _chk["errors"]:
    raise SystemExit("趨勢活頁簿檢查未通過：" + "；".join(_chk["errors"][:5]))
BAND = render_band(load_trend(str(trend_path)), stale_note=_chk["stale"], dark_auto=True, bg="var(--bg)")
xlsx = sorted((HERE / "dist").glob("*_Robonomics_*.xlsx"))[-1]
wb = load_workbook(xlsx, data_only=True)
wf = load_workbook(xlsx)  # 讀字色（藍字＝輸入）
e = html.escape
VER = re.search(r"_(v[\d.]+)\.xlsx$", xlsx.name).group(1)
DATE = xlsx.name[:8]
try:
    SHA = subprocess.run(["git", "-C", str(HERE), "rev-parse", "--short", "HEAD"], capture_output=True, text=True).stdout.strip()
except Exception:
    SHA = ""


def name(n):
    sh, ref = wb.defined_names[n].attr_text.split("!")
    return wb[sh.strip("'")][ref.replace("$", "")].value


def fmt(c):
    v, f = c.value, c.number_format or "General"
    if v is None:
        return ""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return str(v)
    m = re.search(r"0(?:\.(0+))?", f)
    dec = len(m.group(1)) if m and m.group(1) else 0
    if "%" in f:
        return f"{v * 100:,.{dec}f}%"
    if f == "General":
        return f"{v:,.4g}" if abs(v) < 1000 and v != int(v) else f"{v:,.0f}"
    return f"{v:,.{dec}f}"


GOOD = {"OK", "未超過", "一致"}
BAD = {"FAIL", "超過", "不一致"}
WARN = {"未校準", "待決", "待確認", "未取得"}


def cell_html(sn, c):
    t = fmt(c)
    if t in GOOD:
        return f'<span class="st ok">{e(t)}</span>'
    if t in BAD:
        return f'<span class="st bad">{e(t)}</span>'
    if t in WARN or t.startswith("已決定，未執行"):
        return f'<span class="st warn">{e(t)}</span>'
    if t.startswith("已決定"):
        return f'<span class="st ok">{e(t)}</span>'
    m = re.match(r"^\[(Verified|Interested-party|Derived|Analogy|Assumed)\](.*)$", t)
    if m:
        k = {"Verified": "v", "Interested-party": "i", "Derived": "d", "Analogy": "a", "Assumed": "a"}[m.group(1)]
        return f'<span class="tag {k}">{e(m.group(1))}</span>{e(m.group(2))}'
    fc = wf[sn][c.coordinate].font.color
    if isinstance(c.value, (int, float)) and fc is not None and fc.rgb == "FF0000FF":
        return f'<span class="in">{e(t)}</span>'
    return e(t)


layout = [r for r in wb["_layout"].iter_rows(min_row=2, values_only=True)]
order = []
for sh, *_ in layout:
    if sh not in order:
        order.append(sh)


def sheet_html(sn):
    ws = wb[sn]
    out = []
    for sh, kind, r1, r2, nc, text in layout:
        if sh != sn or kind == "title":
            continue
        if kind == "note":
            out.append(f'<p class="note">{e(text)}</p>')
        elif kind == "h":
            out.append(f"<h3>{e(text)}</h3>")
        elif kind == "table":
            rows = []
            for r in range(r1, r2 + 1):
                cells = [ws.cell(r, c) for c in range(1, nc + 1)]
                if r == r1:
                    rows.append("<tr>" + "".join(f"<th>{e(fmt(c))}</th>" for c in cells) + "</tr>")
                else:
                    tds = []
                    for c in cells:
                        num = isinstance(c.value, (int, float)) and not isinstance(c.value, bool)
                        tds.append(f'<td class="{"n" if num else "t"}">{cell_html(sn, c)}</td>')
                    bold = wf[sn].cell(r, 1).font.b
                    rows.append(f'<tr{" class=sum" if bold else ""}>' + "".join(tds) + "</tr>")
            out.append('<div class="tw"><table>' + "".join(rows) + "</table></div>")
    return "\n".join(out)


def title_of(sn):
    return next(t for sh, kind, *_, t in layout if sh == sn and kind == "title")


def pct(v, d=1):
    return f"{v * 100:.{d}f}%"


fails = int(name("RB_FailCount"))
nchk = int(name("RB_CheckCount"))
cards = [
    ("恆等式檢查", f"{nchk - fails}／{nchk} 通過", f"{fails} 項不能同時成立，見「恆等式檢查」", "bad" if fails else "ok"),
    ("人形：五家整機廠占全球出貨（基準，2030）", pct(name("RB_B_Sum5_2030")), f"其中 Tesla 一家 {pct(name('RB_B_Tesla_2030'))}；未超過全球", "ok"),
    ("人形：Tesla 絲杠用量 ÷ 線需求（基準）", f"{name('RB_B_ScrewRatio_2030'):.2f}／{name('RB_B_ScrewRatio_2032'):.2f} 倍", "2030／2032 年；採用比例改為隨整機廠組成變動後不再超過。占比初值取自 Tesla 路徑，屬必然成立，不是獨立驗證", "ok"),
    ("人形：Tesla 諧波用量 ÷ 線需求（基準，2032）", f"{name('RB_B_HarmRatio_2032'):.2f} 倍", "超過 1，兩個模型不能同時成立" if name("RB_B_HarmRatio_2032") > 1 else "諧波比照絲杠處理後不再超過；同樣屬必然成立。假設龍頭 16 個旋轉關節全用諧波", "bad" if name("RB_B_HarmRatio_2032") > 1 else "ok"),
    ("基準規格", "未校準", f"同一零組件的單價出處相差：絲杠 {name('RB_ScrewPriceSpread'):.0f} 倍、諧波 {name('RB_HarmPriceSpread'):.1f} 倍；支數與顆數尚未換成基準規格當量", "warn"),
    ("諧波：人形占「工業＋人形」需求（基準，2030）", pct(name("RB_B_HarmHumShare_2030"), 0), "線 6 已改讀線 2a 與線 2b；顆數未校準，工業用與人形用規格不同", "warn"),
    ("Robotaxi：美國兩家營運商份額合計（基準，2030）", pct(name("RB_RT_Sum_2030"), 0), "未超過 100%；中國與海外沒有市場層，未量測", "ok"),
]
card_html = "".join(f'<div class="card {k}"><div class="ct">{e(t)}</div><div class="cv">{e(v)}</div><div class="cs">{e(sub)}</div></div>' for t, v, sub, k in cards)
nav = "".join(f'<a href="#s{i}">{e(sn)}</a>' for i, sn in enumerate(order))
secs = "".join(f'<section id="s{i}"><h2>{e(title_of(sn))}</h2>{sheet_html(sn)}</section>' for i, sn in enumerate(order))

CSS = """
:root{--bg:#fff;--fg:#1f2328;--mut:#59636e;--line:#d1d9e0;--head:#f0f3f6;--ok:#1a7f37;--bad:#cf222e;--warn:#9a6700;--in:#0b5fff}
@media(prefers-color-scheme:dark){:root{--bg:#0d1117;--fg:#e6edf3;--mut:#9198a1;--line:#30363d;--head:#161b22;--ok:#3fb950;--bad:#f85149;--warn:#d29922;--in:#79b8ff}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.6 -apple-system,"Segoe UI","Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif}
header,main{max-width:1180px;margin:0 auto;padding:16px 20px}h1{font-size:24px;margin:8px 0 4px}h2{font-size:19px;margin:36px 0 8px;padding-top:12px;border-top:1px solid var(--line)}h3{font-size:15px;margin:20px 0 6px}
.meta{color:var(--mut);font-size:13px}.note{color:var(--fg);margin:6px 0;max-width:980px}
nav{display:flex;flex-wrap:wrap;gap:6px;margin:12px 0}nav a{font-size:13px;padding:3px 9px;border:1px solid var(--line);border-radius:14px;color:var(--fg);text-decoration:none}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:10px;margin:14px 0}.card{border:1px solid var(--line);border-left:4px solid var(--mut);border-radius:6px;padding:10px 12px}
.card.ok{border-left-color:var(--ok)}.card.bad{border-left-color:var(--bad)}.card.warn{border-left-color:var(--warn)}.ct{font-size:12.5px;color:var(--mut)}.cv{font-size:22px;font-weight:600;margin:2px 0}.cs{font-size:12.5px;color:var(--mut)}
.tw{overflow-x:auto;margin:6px 0 14px}table{border-collapse:collapse;font-size:13px;min-width:60%}th,td{border:1px solid var(--line);padding:4px 8px;vertical-align:top}
th{background:var(--head);text-align:left;white-space:nowrap}td.n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}td.t{max-width:420px;min-width:64px}tr.sum td{font-weight:600}
.in{color:var(--in)}.st{font-weight:600}.st.ok{color:var(--ok)}.st.bad{color:var(--bad)}.st.warn{color:var(--warn)}
.tag{font-size:11.5px;border:1px solid var(--line);border-radius:3px;padding:0 4px;margin-right:4px;color:var(--mut)}
footer{max-width:1180px;margin:30px auto;padding:0 20px 40px;color:var(--mut);font-size:12.5px}
/* v2.0 五張表：本頁的全域 table、th、td 規則（四邊框線、表頭底色、不換行、最小寬度）是給內頁數字表用的，表卡改回共用樣式 */
#trend-band .tb-t{min-width:0;font-size:13.5px}
#trend-band .tb-t th,#trend-band .tb-t td{border:0;border-bottom:1px solid var(--line);padding:6px 8px}
#trend-band .tb-t th{background:none;border-bottom-width:2px;white-space:normal;min-width:4.5em}
#trend-band .tb-t td:first-child,#trend-band .tb-t th:first-child{min-width:11em;position:sticky;left:0;z-index:1;background:var(--bg)}
#trend-band .tb-t tr.tb-hl td:first-child{background:linear-gradient(rgba(47,111,222,.07),rgba(47,111,222,.07)),var(--bg)}
#trend-band .tb-t td.n,#trend-band .tb-t th.n{text-align:right;white-space:nowrap}
#trend-band .tb-h h2{border-top:0;padding-top:0}
/* 文字與數字混排的欄（表2 的兩家業者欄、表5 的最新實績欄）：共用程式會把數字格靠右、文字格靠左，同欄對不齊；本頁改為一律靠左 */
#tb-表2 .tb-t td.n,#tb-表2 .tb-t th.n,#tb-表5 .tb-t td:nth-child(2){text-align:left}
"""
page = f"""<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Robonomics｜實體 AI 三層對帳 {VER}</title><style>{CSS}</style></head><body>
<header><h1>Robonomics｜實體 AI 三層對帳</h1>
<div class="meta">{VER}｜{DATE[:4]}-{DATE[4:6]}-{DATE[6:]}｜建置時的 commit {e(SHA)}（本頁所在 commit 的前一個）｜本頁只呈現 <a href="{e(xlsx.name)}">{e(xlsx.name)}</a> 重算後的值，不做任何計算。<span class="in">藍字</span>＝從模型讀出的原值，其餘為公式。開頭的趨勢圖取自 <a href="{e(trend_path.name)}">{e(trend_path.name)}</a>。</div>
{BAND}
<div class="cards">{card_html}</div><nav>{nav}</nav></header>
<main>{secs}</main>
<footer>所有比值都是由假設推得的 [Derived] 值；「未超過」只表示假設之間不矛盾，不表示假設正確。支數與顆數未換成基準規格當量。</footer>
</body></html>"""
out = xlsx.with_suffix(".html")
for old in (HERE / "dist").glob("*_Robonomics_*.html"):
    if old != out:
        old.unlink()
out.write_text(page, encoding="utf-8")
print(out)
