#!/usr/bin/env python3
"""Adoptonomics 展示頁：只讀 dist/ 內已重算的 xlsx 快取值，產生單檔 HTML（不做任何計算）。

用法（repo 根目錄）：python3 software_ai/adoptonomics/build_html.py
產出：dist/<同名>.html；發布時複製為站上 software_ai/adoptonomics/index.html。
"""
import html, re, subprocess, sys
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
xlsx = sorted((HERE / "dist").glob("*.xlsx"))[-1]
wb = load_workbook(xlsx, data_only=True)
e = html.escape
VER = re.search(r"_(v[\d.]+)\.xlsx$", xlsx.name).group(1)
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
    m = re.search(r"0(?:\.([0#]+))?", f)
    frac = m.group(1) if m and m.group(1) else ""
    dec, opt = len(frac), frac.count("#")      # 0＝固定小數位；#＝可省略的小數位
    if f == "0":
        return f"{v:.0f}"                       # 年份等整數欄不加千分位
    if "%" in f:
        return f"{v * 100:,.{dec}f}%"
    if 'x"' in f:
        return f"{v:,.{dec}f}x"
    if f == "General":
        return f"{v:,.4g}" if abs(v) < 1000 and v != int(v) else f"{v:,.0f}"
    s = f"{v:,.{dec}f}"
    if opt and "." in s:
        keep = dec - opt
        whole, fr = s.split(".")
        fr = fr.rstrip("0")
        fr = fr + "0" * max(0, keep - len(fr))
        s = whole + ("." + fr if fr else "")
    if f.startswith("+") and v > 0:
        s = "+" + s
    return s


TAGS = {"Verified": "v", "Interested-party": "i", "Derived": "d", "Analogy": "a", "Assumed": "a"}


def cell_html(c, header):
    t = fmt(c)
    if header in ("標記",) and t:
        k = next((cls for key, cls in TAGS.items() if t.startswith(key)), "d")
        return f'<span class="tag {k}">{e(t)}</span>'
    if header == "網址" and t.startswith("http"):
        host = re.sub(r"^https?://(www\.)?", "", t).split("/")[0]
        return f'<a href="{e(t)}" rel="noopener">{e(host)}</a>'
    if header in ("方向",) and t in ("升", "降", "平"):
        return f'<span class="dir {dict(升="up", 降="dn", 平="fl")[t]}">{t}</span>'
    if header == "結果":
        return f'<span class="dir {"up" if t == "OK" else "dn"}">{e(t)}</span>'
    return e(t)


layout = [r for r in wb["_layout"].iter_rows(min_row=2, values_only=True)]


def sheet_html(sn, skip_title=True, only=None):
    ws = wb[sn]
    out = []
    for sh, kind, r1, r2, nc, title in layout:
        if sh != sn:
            continue
        if kind == "title":
            continue
        if kind == "note":
            if only is None and title != subtitle(sn):
                out.append(f'<p class="note">{e(title)}</p>')
            continue
        if only is not None and not any(title.startswith(o) for o in only):
            continue
        hdr = [ws.cell(r1, j).value or "" for j in range(1, nc + 1)]
        keep = [j for j in range(nc) if hdr[j] != "" or any(ws.cell(r, j + 1).value is not None for r in range(r1 + 1, r2 + 1))]
        num = [all(isinstance(ws.cell(r, j + 1).value, (int, float)) or ws.cell(r, j + 1).value is None for r in range(r1 + 1, r2 + 1))
               and any(ws.cell(r, j + 1).value is not None for r in range(r1 + 1, r2 + 1)) for j in range(nc)]
        rows = []
        for r in range(r1 + 1, r2 + 1):
            key = ws.cell(r, 1).fill.fgColor.rgb in ("00FFF2CC", "FFFFF2CC")
            tds = "".join(f'<td class="{"n" if num[j] else "s" if len(str(ws.cell(r, j + 1).value or "")) <= 6 else ""}">{cell_html(ws.cell(r, j + 1), hdr[j])}</td>' for j in keep)
            rows.append(f'<tr class="{"key" if key else ""}">{tds}</tr>')
        ths = "".join(f'<th class="{"n" if num[j] else ""}">{e(str(hdr[j]))}</th>' for j in keep)
        out.append(f'<section class="blk"><h3>{e(title)}</h3><div class="tw"><table><thead><tr>{ths}</tr></thead><tbody>{"".join(rows)}</tbody></table></div></section>')
    return "\n".join(out)


def subtitle(sn):
    for sh, kind, r1, r2, nc, title in layout:
        if sh == sn and kind == "note":
            return title
    return ""


# ---------- 時間序列小圖（SVG；只畫 TS 頁的值）
def series(iid):
    ws = wb["TS"]
    return [(r[2], r[3]) for r in ws.iter_rows(values_only=True) if r[0] == iid and isinstance(r[3], (int, float))]


def chart(title, specs, unit="%", w=520, h=230):
    """specs：[(標籤, 序列 ID, 顏色類別)]；x 軸用各序列期間的聯集（依出現順序）。"""
    data = [(lab, series(iid), cls) for lab, iid, cls in specs]
    xs = []
    for _, sr, _ in data:
        for p, _ in sr:
            if p not in xs:
                xs.append(p)
    xs.sort()
    ymax = max(v for _, sr, _ in data for _, v in sr) * 1.15
    L, R, T, B = 44, 14, 14, 34
    X = lambda i: L + (w - L - R) * (i / max(1, len(xs) - 1))
    Y = lambda v: T + (h - T - B) * (1 - v / ymax)
    g = []
    for k in range(5):
        yv = ymax * k / 4
        g.append(f'<line class="grid" x1="{L}" x2="{w - R}" y1="{Y(yv):.1f}" y2="{Y(yv):.1f}"/><text class="ax" x="{L - 6}" y="{Y(yv) + 4:.1f}" text-anchor="end">{yv:.0f}</text>')
    step = max(1, len(xs) // 6)
    for i, p in enumerate(xs):
        if (i % step == 0 and i < len(xs) - 1 - step // 2) or i == len(xs) - 1:
            g.append(f'<text class="ax" x="{X(i):.1f}" y="{h - 12}" text-anchor="{"end" if i == len(xs) - 1 else "middle"}">{e(str(p))}</text>')
    leg = []
    for lab, sr, cls in data:
        pts = [(X(xs.index(p)), Y(v), v, p) for p, v in sr]
        g.append(f'<polyline class="ln {cls}" points="{" ".join(f"{x:.1f},{y:.1f}" for x, y, _, _ in pts)}"/>')
        for x, y, v, p in pts:
            g.append(f'<circle class="pt {cls}" cx="{x:.1f}" cy="{y:.1f}" r="3"><title>{e(lab)}｜{e(str(p))}：{v:g}{unit}</title></circle>')
        x, y, v, _ = pts[-1]
        dy = 16 if cls == "c3" else -8
        g.append(f'<text class="lab {cls}" x="{min(x, w - R - 2):.1f}" y="{y + dy:.1f}" text-anchor="end">{v:g}</text>')
        leg.append(f'<span class="lg {cls}">{e(lab)}</span>')
    return (f'<figure class="ch"><figcaption>{e(title)}（{unit}）</figcaption><svg viewBox="0 0 {w} {h}" role="img" aria-label="{e(title)}">{"".join(g)}</svg>'
            f'<div class="legend">{"".join(leg)}</div></figure>')


def pct(v, d=0):
    return f"{v * 100:.{d}f}%"


import csv as _csv
_SR = list(_csv.DictReader(open(HERE / "data" / "subst_risk.csv", encoding="utf-8")))
cards = [
    ("用量成長 ÷ 工時滲透成長", f"{name('OUT_GapTokVsHours'):.1f}x", f"一年內公開 token 量為 {name('OUT_TokGrowth'):.1f} 倍（未校準），人的 AI 輔助工時占比沒有上升。全球 token 對美國工時，範圍不同；兩者的關係分不出來。"),
    ("企業端金額與席位的錯配比（最低）", f"{name('OUT_EntMoneyMin'):.2f}", f"企業端金額格 {name('OUT_EntMoneyN'):.0f} 個指標（企業 AI 支出、Copilot 席位、三家軟體公司 AI ARR）全部大於 1，全部來自利害方、多為下限值；未分端的 token 為 {name('OUT_TokMism'):.2f}。企業端家數與工時最高 {name('OUT_EntNonMax'):.2f}、消費端人數最高 {name('OUT_ConNonMax'):.2f}、消費端金額與付費訂閱最高 {name('OUT_ConMoneyMax'):.2f}。"),
    ("被模型直接替代的暴露（30 家）", f"高 {name('OUT_RiskHigh'):.0f}／中 {name('OUT_RiskMid'):.0f}／低 {name('OUT_RiskLow'):.0f}", "三個是非題：主要產品或交付被模型繞過＋按人頭計價－掌握記錄或流程（規則經專案負責人確認）。高：" + "、".join(d["公司"] for d in _SR if d["等級"] == "高") + f"。{sum('［邊界］' in d['備註'] for d in _SR)} 家至少一項依據屬邊界判斷，翻轉條件逐家見 Axis 頁附一。這是替代暴露，不是 AI 淨效果。"),
    ("軟體公司 AI 營收占比（中位數）", f"{name('OUT_BasketShareMed'):.1f}%", f"{name('OUT_BasketN'):.0f} 家軟體與 IT 服務公司各取最新一次揭露（不含雲端大廠）；各家口徑不同，只看量級。季頻籃子最近一季（{name('OUT_BasketLastQ')}）錯配比中位數 {name('OUT_BasketLastQMism'):.2f}，但只有 {name('OUT_BasketLastQN'):.0f} 個序列；重判條件第 7 項：{name('OUT_BasketCond7')}。"),
    ("打平實現率（全部企業 AI 支出口徑）", pct(name("OUT_BreakevenS2")), f"節省的工時至少要有這個比例真正轉成產出或成本下降，回報才蓋得過直接支出；間接投入倍數超過 {name('OUT_BreakevenK'):.1f} 倍時，實現率 100% 也打不平。"),
    ("電腦與數學職業對全體（節省工時，2026Q3）", f"{name('OUT_CMvsAllQ3'):.2f}x", f"前一季為 {name('OUT_CMvsAllQ2'):.2f} 倍；同季管理職業為 {name('OUT_MGvsAllQ3'):.2f} 倍。職業別單季波動大，自陳的節省工時並不只集中在可驗證領域。"),
    ("層級未校準時 token 可差", f"{name('OUT_TierSpread'):.1f}x", f"同一筆 token 量，依付費或免費層級組合換成 Sol 當量相差這麼多；token 換等效工時的讀數由 {pct(name('OUT_TokMin'), 1)} 到 {pct(name('OUT_TokMax'), 1)}。"),
]
cards_html = "".join(f'<div class="card"><div class="k">{e(k)}</div><div class="v">{e(v)}</div><p>{e(t)}</p></div>' for k, v, t in cards)

overview = f"""
<div class="cards">{cards_html}</div>
{sheet_html("Ladder", only=["現況判讀"])}
<div class="charts">
{chart("AI 輔助工時占比：全體 對 電腦與數學職業", [("全體就業者", "E3_RPS_HRS", "c1"), ("電腦與數學職業", "E3_RPS_HRS_CM", "c2")])}
{chart("AI 節省工時占比：全體 對 職業群", [("全體就業者", "R1_RPS_TS", "c1"), ("電腦與數學職業", "R1_RPS_TS_CM", "c2"), ("管理職業", "R1_RPS_TS_MG", "c3")])}
</div>
{sheet_html("Ladder", only=["兩端"])}
"""

PAGES = [
    ("overview", "總覽", "兩端 × 四層的現況，以及閉環與速度檢驗的幾個讀數。", overview),
    ("closure", "閉環檢驗", subtitle("Closure"), sheet_html("Closure")),
    ("velocity", "速度", subtitle("Velocity"), sheet_html("Velocity")),
    ("basket", "AI 營收籃子", subtitle("Basket"), sheet_html("Basket")),
    ("subst", "替代面", subtitle("Subst"), sheet_html("Subst")),
    ("tokcal", "Token 校準", subtitle("TokCal"), sheet_html("TokCal")),
    ("defs", "定義", subtitle("Defs"), sheet_html("Defs")),
    ("in", "指標", subtitle("In"), sheet_html("In")),
    ("bridge", "對帳橋", subtitle("Bridge"), sheet_html("Bridge")),
    ("axis", "分類軸", subtitle("Axis"), sheet_html("Axis")),
    ("ts", "時間序列", subtitle("TS"), sheet_html("TS")),
    ("gaps", "缺口與重判", "", sheet_html("Gaps")),
    ("method", "方法與決策", "", sheet_html("README") + sheet_html("Decisions") + sheet_html("Checks")),
]
nav = "".join(f'<button role="tab" data-p="{k}" aria-selected="{"true" if i == 0 else "false"}">{e(t)}</button>' for i, (k, t, _, _) in enumerate(PAGES))
body = "".join(f'<main id="p-{k}" class="page" {"" if i == 0 else "hidden"}><h2>{e(t)}</h2>{f"<p class=sub>{e(s)}</p>" if s else ""}{b}</main>' for i, (k, t, s, b) in enumerate(PAGES))

CSS = """
:root{--bg:#f6f4ef;--card:#fff;--ink:#1c2430;--mut:#5c6675;--line:#dcd8cf;--acc:#0b5d5a;--acc2:#b4521a;--acc3:#6a4c93;--key:#fff6dd}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.6 "Noto Sans TC","PingFang TC","Microsoft JhengHei",Arial,sans-serif}
header{background:#12303a;color:#fff;padding:28px 0 22px}.in{max-width:1240px;margin:0 auto;padding:0 20px}
.eyebrow{font-size:12px;letter-spacing:.12em;opacity:.75}h1{margin:.15em 0 .2em;font-size:34px;letter-spacing:.01em}h1 small{font-size:17px;font-weight:400;opacity:.85;margin-left:.6em}
header p{margin:.2em 0;max-width:70ch;opacity:.9}dl.meta{display:flex;gap:28px;margin:14px 0 0;flex-wrap:wrap}dl.meta dt{font-size:11px;opacity:.7}dl.meta dd{margin:0;font-variant-numeric:tabular-nums}
body>nav{position:sticky;top:0;background:var(--bg);border-bottom:1px solid var(--line);z-index:5}body>nav .in{display:flex;gap:4px;overflow-x:auto;padding-top:8px}
body>nav button{border:0;background:none;padding:9px 13px;font:inherit;color:var(--mut);cursor:pointer;border-bottom:3px solid transparent;white-space:nowrap}
body>nav button[aria-selected=true]{color:var(--ink);border-color:var(--acc);font-weight:600}body>nav button:focus-visible{outline:2px solid var(--acc);outline-offset:-2px}
.page{max-width:1240px;margin:0 auto;padding:22px 20px 60px}h2{font-size:22px;margin:.2em 0 .1em}.sub{color:var(--mut);margin:.2em 0 1.2em;max-width:90ch}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:14px;margin:8px 0 22px}
.card{background:var(--card);border:1px solid var(--line);border-top:4px solid var(--acc);padding:14px 16px;border-radius:4px}.card .k{font-size:13px;color:var(--mut)}
.card .v{font-size:30px;font-weight:700;font-variant-numeric:tabular-nums;line-height:1.2;margin:.1em 0}.card p{margin:0;font-size:13px;color:var(--mut)}
.blk{margin:0 0 26px}h3{font-size:16px;margin:0 0 8px;padding-left:10px;border-left:4px solid var(--acc)}h4{margin:0 0 4px;font-size:15px}
.two{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:16px}.two>div{background:var(--card);border:1px solid var(--line);padding:14px 16px;border-radius:4px}.two p{margin:0}
.tw{overflow-x:auto;background:var(--card);border:1px solid var(--line);border-radius:4px}table{border-collapse:collapse;width:100%;font-size:13.5px}
th,td{padding:7px 10px;text-align:left;vertical-align:top;border-bottom:1px solid var(--line)}th{background:#ece8df;font-weight:600;position:sticky;top:0;white-space:nowrap}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}tr.key td{background:var(--key);font-weight:600}tbody tr:last-child td{border-bottom:0}
td{max-width:44ch}td:last-child{min-width:24ch}.note{color:var(--mut);font-size:13.5px;margin:-14px 0 22px;max-width:100ch}
.tag{display:inline-block;padding:1px 7px;border-radius:10px;font-size:12px;white-space:nowrap;border:1px solid}.tag.v{color:#0b5d5a;border-color:#0b5d5a;background:#e3f1ef}
.tag.i{color:#8a3d0f;border-color:#c98a5e;background:#fbeee3}.tag.d{color:#3c4a5c;border-color:#9aa5b4;background:#eef1f5}.tag.a{color:#7a1f2b;border-color:#c98890;background:#fbe9eb}
.dir{font-weight:700}.dir.up{color:#0b5d5a}.dir.dn{color:#a3301f}.dir.fl{color:var(--mut)}a{color:var(--acc)}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(360px,1fr));gap:16px;margin:0 0 26px}.ch{margin:0;background:var(--card);border:1px solid var(--line);border-radius:4px;padding:12px 14px}
figcaption{font-weight:600;font-size:14px;margin-bottom:4px}svg{width:100%;height:auto}.grid{stroke:var(--line)}.ax{font-size:10.5px;fill:var(--mut)}
.ln{fill:none;stroke-width:2.2}.c1{stroke:var(--acc);fill:var(--acc)}.c2{stroke:var(--acc2);fill:var(--acc2)}.c3{stroke:var(--acc3);fill:var(--acc3)}.ln.c2{stroke-dasharray:6 3}.ln.c3{stroke-dasharray:2 3}
.ln.c1,.ln.c2,.ln.c3{fill:none}td.s{white-space:nowrap}.lab{font-size:11px;font-weight:700;stroke:none}.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12.5px;margin-top:4px}.lg::before{content:"";display:inline-block;width:18px;height:3px;margin-right:6px;vertical-align:middle;background:currentColor}
.lg.c1{color:var(--acc)}.lg.c2{color:var(--acc2)}.lg.c3{color:var(--acc3)}.lg{stroke:none}
footer{border-top:1px solid var(--line);color:var(--mut);font-size:12.5px}footer .in{padding:16px 20px 40px}
/* v2.0 五張表：本頁全域 th、td 規則（表頭底色、黏頂、不換行、td 最大寬 44ch、最後一欄最小寬、最後一列無底線）是給內頁表用的；表卡改回共用樣式，窄螢幕由 .tb-tw 橫向捲動、第一欄固定 */
#trend-band .tb-t th{background:var(--card);position:static;white-space:normal;min-width:4.5em}
#trend-band .tb-t td{max-width:none;min-width:6.5em}#trend-band .tb-t td:last-child{min-width:10em}
#trend-band .tb-t tbody tr:last-child td{border-bottom:1px solid var(--tb-line)}
#trend-band .tb-t td:first-child,#trend-band .tb-t th:first-child{min-width:9em;position:sticky;left:0;z-index:1;background:var(--card)}
#trend-band .tb-t tr.tb-hl td:first-child{background:linear-gradient(rgba(47,111,222,.07),rgba(47,111,222,.07)),var(--card)}
#trend-band .tb-t td.n,#trend-band .tb-t th.n{white-space:nowrap}
@media(max-width:640px){h1{font-size:26px}.card .v{font-size:28px}}
"""
JS = """
const tabs=[...document.querySelectorAll('body>nav button')];
function show(k){tabs.forEach(b=>b.setAttribute('aria-selected',b.dataset.p===k));document.querySelectorAll('.page').forEach(p=>p.hidden=p.id!=='p-'+k);history.replaceState(null,'','#'+k);window.scrollTo(0,0)}
tabs.forEach(b=>b.addEventListener('click',()=>show(b.dataset.p)));
const h=location.hash.slice(1);if(tabs.some(b=>b.dataset.p===h))show(h);
"""


# ---------- 網頁開頭區塊（規格：docs/plan/nomics趨勢圖規格.md v2.0：導讀、目錄、五張圖、五張表；共用程式 tools/trend_charts/）
# 預設讀 trend/CURRENT 指向的趨勢活頁簿；檔不存在、有檢查 ERROR、或它記錄的基準活頁簿不是本次建頁的 xlsx 時不插入（stderr 提示）。
# 參數 --no-trend：不插入。本程式不做任何計算，圖上每一點與文字都取自趨勢活頁簿。
def trend_band():
    if "--no-trend" in sys.argv[1:]:
        return ""
    cur = HERE / "trend" / "CURRENT"
    if not cur.exists():
        return ""
    path = HERE / "trend" / cur.read_text(encoding="utf-8").split()[0]
    sys.path.insert(0, str(HERE.parent.parent / "tools" / "trend_charts"))
    try:
        import datetime
        from check_trend import check
        from trend_svg import load_trend, render_band
    except ImportError as ex:
        print(f"趨勢帶未插入：讀不到 tools/trend_charts（{ex}）", file=sys.stderr)
        return ""
    if not path.exists():
        print(f"趨勢帶未插入：找不到 {path.name}", file=sys.stderr)
        return ""
    r = check(str(path), datetime.date.today())
    if r["errors"]:
        print(f"趨勢帶未插入：{path.name} 有 {len(r['errors'])} 個檢查 ERROR（先跑 tools/trend_charts/check_trend.py）", file=sys.stderr)
        return ""
    t = load_trend(str(path))
    if str(t["meta"].get("基準活頁簿") or "") != xlsx.name:
        print(f"趨勢帶未插入：趨勢活頁簿對應 {t['meta'].get('基準活頁簿')}，本次建頁的是 {xlsx.name}（基準升版後須重產趨勢活頁簿）", file=sys.stderr)
        return ""
    band = render_band(t, heading="最重要與最需追蹤的趨勢", stale_note=r["stale"], dark_auto=False, bg="var(--card)")
    # 圖卡、表卡標題連到內頁分頁（#basket 等）：改用本頁的 show()；目錄（nav.tb-toc）的錨點照常捲動。頁面的 nav 樣式只套用在 body 直屬的分頁列
    js = ("<script>document.querySelectorAll('#trend-band .tb-card h3 a[href^=\"#\"]').forEach(a=>a.addEventListener('click',ev=>{"
          "const k=a.getAttribute('href').slice(1);if(typeof show!=='function')return;ev.preventDefault();show(k);"
          "document.querySelector('body>nav').scrollIntoView()}))</script>")
    return f'<div class="in" style="padding-top:18px;padding-bottom:6px">{band}</div>', js


_tb = trend_band()
BAND, BAND_JS = _tb if _tb else ("", "")

page = f"""<!DOCTYPE html>
<html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Adoptonomics｜AI 滲透與閉環帳</title><style>{CSS}</style></head><body>
<header><div class="in"><div class="eyebrow">AI 軟體應用｜需求層模型｜唯讀靜態版</div>
<h1>Adoptonomics<small>AI 滲透與閉環帳</small></h1>
<p>AI 用了多少、用得多深、花了多少錢、拿回多少回報。本頁只呈現 Excel 重算後存下的值，不做任何計算、不可調整。<a href="../" style="color:inherit;text-decoration:underline">回 AI 軟體地圖</a></p>
<dl class="meta"><div><dt>版本</dt><dd>{e(VER)}</dd></div><div><dt>Excel</dt><dd>{e(xlsx.name)}</dd></div><div><dt>commit</dt><dd>{e(SHA)}</dd></div><div><dt>核對</dt><dd>{name("CHK_Total")} 項，未通過 {name("CHK_NG")}</dd></div></dl>
</div></header>
{BAND}<nav><div class="in" role="tablist">{nav}</div></nav>
{body}
<footer><div class="in">研究整理，非投資建議。數字全部取自 {e(xlsx.name)}（LibreOffice 重算後存下的值）。來源有利害關係的數字只作對照或上限；標 Assumed 的輸入沒有實證依據，只作敏感度。改值一律改輸入檔、重建 Excel 並升版。</div></footer>
<script>{JS}</script>{BAND_JS}</body></html>"""
out = xlsx.with_suffix(".html")
for old in out.parent.glob("*.html"):
    old.unlink()
out.write_text(page, encoding="utf-8")
print("已產生：", out.name, f"{len(page) / 1024:.0f} KB")
