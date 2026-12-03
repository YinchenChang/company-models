"""nomics 網頁開頭趨勢圖：讀趨勢活頁簿 → 產生自含的 HTML 片段（inline SVG）。

規格：docs/plan/nomics趨勢圖規格.md。本程式不做任何計算（含比值、成長率）：
圖上每一點、每張圖卡的讀數文字都取自趨勢活頁簿（Trend、Trend_Charts 兩張表）。
無第三方相依（只用 openpyxl 讀檔）；Tokenomics repo 的 site/trend_svg.py 是本檔副本（CI 比對雜湊）。

用法：
    from trend_svg import load_trend, render_band
    html = render_band(load_trend("xxx_Trend.xlsx"))
"""
from __future__ import annotations

import html as _html
import math

CHART_COLS = ["圖號", "標題", "原理類別", "屬性", "圖型", "單位", "讀數", "讀數說明", "資料至", "圖說", "內頁錨點"]
POINT_COLS = ["圖號", "序列", "期間", "x", "值", "單位", "性質", "標記", "來源", "備註"]
KINDS = ["實績", "自揭", "基準", "區間低", "區間高", "參照"]
TAGS = ["Verified", "Interested-party", "Analogy", "Assumed", "Derived"]
TYPES = ["line", "line-log", "bar", "stack"]
PALETTE = ["#2f6fde", "#e0792b", "#2a9d6f", "#b5479b", "#8a6d1f", "#3aa6b9", "#c0433f", "#6b6fd6", "#7a8b2e", "#8c8c8c"]


def _e(x) -> str:
    return _html.escape("" if x is None else str(x), quote=True)


def _rows(ws, cols):
    """讀一張表：第一個含全部欄名的列為表頭，其後到空白列為止。"""
    hdr, idx, out = None, {}, []
    for row in ws.iter_rows(values_only=True):
        cells = ["" if c is None else c for c in row]
        if hdr is None:
            names = [str(c).strip() for c in cells]
            if all(c in names for c in cols):
                hdr = names
                idx = {c: names.index(c) for c in cols}
            continue
        if all(str(c).strip() == "" for c in cells):
            continue
        out.append({c: (row[idx[c]] if idx[c] < len(row) else None) for c in cols})
    if hdr is None:
        raise ValueError(f"{ws.title}：找不到表頭 {cols}")
    return out


def load_trend(path: str) -> dict:
    """回傳 {'meta': {...}, 'charts': [{...chart 欄位..., 'points': [...]}]}（依 Trend_Charts 列順序）。"""
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    charts = _rows(wb["Trend_Charts"], CHART_COLS)
    points = _rows(wb["Trend"], POINT_COLS)
    for c in charts:
        c["points"] = [p for p in points if p["圖號"] == c["圖號"]]
    meta = {}
    if "README" in wb.sheetnames:
        for row in wb["README"].iter_rows(min_row=1, max_row=30, max_col=2, values_only=True):
            if row[0] and len(row) > 1 and row[1] is not None:
                meta[str(row[0]).strip()] = row[1]
    return {"meta": meta, "charts": charts, "file": path.replace("\\", "/").split("/")[-1]}


# ── 數字與座標 ─────────────────────────────────────────────

def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) and not (isinstance(v, float) and math.isnan(v)) else None


def fmt(v) -> str:
    """顯示用：依量級取有效位數（只影響顯示，不改值）。"""
    v = _num(v)
    if v is None:
        return ""
    a = abs(v)
    if a == 0:
        return "0"
    if a >= 1000:
        return f"{v:,.0f}"
    if a >= 100:
        return f"{v:.0f}"
    if a >= 10:
        return f"{v:.1f}"
    if a >= 1:
        return f"{v:.2f}"
    return f"{v:.3g}"


def _ticks(lo, hi, n=4):
    if hi <= lo:
        hi = lo + 1
    raw = (hi - lo) / n
    mag = 10 ** math.floor(math.log10(raw))
    step = min((s for s in (1, 2, 2.5, 5, 10) if s * mag >= raw), default=10) * mag
    t0 = math.floor(lo / step) * step
    ts, t = [], t0
    while t <= hi + step * 1e-9:
        ts.append(round(t, 10))
        t += step
    if ts[-1] < hi - step * 1e-9:
        ts.append(round(ts[-1] + step, 10))
    return ts


def _log_ticks(lo, hi):
    a, b = math.floor(math.log10(lo)), math.ceil(math.log10(hi))
    ts = [10.0 ** k for k in range(a, b + 1)]
    return ts if len(ts) >= 2 else [10.0 ** a, 10.0 ** (a + 1)]


W, H, ML, MR, MT, MB = 360, 210, 44, 16, 10, 26


def _chart_svg(c: dict) -> tuple[str, str]:
    """回傳 (svg, legend_html)。"""
    pts = [p for p in c["points"] if _num(p["值"]) is not None and _num(p["x"]) is not None]
    typ = str(c.get("圖型") or "line").strip()
    if not pts:
        return "<p class='tb-empty'>（趨勢表沒有可畫的點）</p>", ""
    series = []
    for p in pts:
        if p["序列"] not in series:
            series.append(p["序列"])
    color = {s: PALETTE[i % len(PALETTE)] for i, s in enumerate(series)}
    for s in series:  # 只有參照點的序列：圖例與線同為灰色
        if all(p["性質"] == "參照" for p in pts if p["序列"] == s):
            color[s] = "#8c8c8c"
    xs = sorted({p["x"] for p in pts})
    xlab = {}
    for p in pts:
        xlab.setdefault(p["x"], str(p["期間"]))
    is_bar = typ in ("bar", "stack")
    logy = typ == "line-log"
    # y 範圍
    if typ == "stack":
        tot_pos, tot_neg = {}, {}
        for p in pts:
            if p["性質"] in ("區間低", "區間高", "參照"):
                continue
            d = tot_pos if p["值"] >= 0 else tot_neg
            d[p["x"]] = d.get(p["x"], 0) + p["值"]
        vals = list(tot_pos.values()) + list(tot_neg.values()) + [p["值"] for p in pts if p["性質"] == "參照"] + [0]
    else:
        vals = [p["值"] for p in pts]
        if is_bar:
            vals.append(0)
    lo, hi = min(vals), max(vals)
    if logy:
        vals = [v for v in vals if v > 0]
        lo, hi = min(vals), max(vals)
        ticks = _log_ticks(lo, hi)
        lo, hi = ticks[0], ticks[-1]
        fy = lambda v: MT + (H - MT - MB) * (1 - (math.log10(max(v, lo)) - math.log10(lo)) / (math.log10(hi) - math.log10(lo)))
    else:
        if not is_bar and lo > 0 and lo / hi > 0.6:
            pass  # 高位窄幅序列：不強制從 0 起
        elif lo > 0:
            lo = 0
        ticks = _ticks(lo, hi)
        lo, hi = ticks[0], ticks[-1]
        fy = lambda v: MT + (H - MT - MB) * (1 - (v - lo) / (hi - lo))
    pw = W - ML - MR
    if is_bar:
        slot = pw / len(xs)
        fx = lambda x: ML + slot * (xs.index(x) + 0.5)
    else:
        x0, x1 = xs[0], xs[-1]
        span = (x1 - x0) or 1
        fx = lambda x: ML + 8 + (pw - 16) * (x - x0) / span
    g = []
    for t in ticks:
        y = fy(t)
        g.append(f"<line class='tb-grid' x1='{ML}' x2='{W - MR}' y1='{y:.1f}' y2='{y:.1f}'/>"
                 f"<text class='tb-ax' x='{ML - 5}' y='{y + 3.5:.1f}' text-anchor='end'>{fmt(t)}</text>")
    if lo < 0 < hi and not logy:
        g.append(f"<line class='tb-zero' x1='{ML}' x2='{W - MR}' y1='{fy(0):.1f}' y2='{fy(0):.1f}'/>")
    every = max(1, math.ceil(len(xs) / 7))
    last_i = len(xs) - 1
    for i, x in enumerate(xs):
        # 每 every 個標一次；最後一個期間只在離前一個標籤夠遠時才補標，避免疊字
        if i % every == 0 or (i == last_i and every > 1 and last_i % every >= every * 0.75):
            g.append(f"<text class='tb-ax' x='{fx(x):.1f}' y='{H - 8}' text-anchor='middle'>{_e(xlab[x])}</text>")
    # 實績與預估的分界
    act = [p["x"] for p in pts if p["性質"] in ("實績", "自揭")]
    base = [p["x"] for p in pts if p["性質"] == "基準"]
    if act and base and max(act) < max(base):
        last = max(act)
        nxt = min((x for x in xs if x > last), default=None)
        if nxt is not None:
            bx = (fx(last) + fx(nxt)) / 2
            g.append(f"<line class='tb-split' x1='{bx:.1f}' x2='{bx:.1f}' y1='{MT}' y2='{H - MB}'/>"
                     f"<text class='tb-splitlab' x='{bx + 3:.1f}' y='{MT + 9}'>基準 →</text>")

    def tip(p):
        extra = f"｜{p['備註']}" if p.get("備註") else ""
        return (f"<title>{_e(p['序列'])}｜{_e(p['期間'])}：{fmt(p['值'])} {_e(p['單位'] or '')}\n"
                f"{_e(p['性質'])}｜{_e(p['標記'])}｜{_e(p['來源'])}{_e(extra)}</title>")

    if is_bar:
        bars = [s for s in series if any(p["序列"] == s and p["性質"] in ("實績", "自揭", "基準") for p in pts)]
        bw = slot * 0.72 / (1 if typ == "stack" else max(1, len(bars)))
        accp, accn = {}, {}
        for si, s in enumerate(bars):
            for p in pts:
                if p["序列"] != s or p["性質"] not in ("實績", "自揭", "基準"):
                    continue
                v = p["值"]
                if typ == "stack":
                    acc = accp if v >= 0 else accn
                    b0 = acc.get(p["x"], 0)
                    acc[p["x"]] = b0 + v
                    y0, y1 = fy(b0), fy(b0 + v)
                    x_ = fx(p["x"]) - bw / 2
                else:
                    y0, y1 = fy(0), fy(v)
                    x_ = fx(p["x"]) - bw * len(bars) / 2 + bw * si
                cls = "tb-bar tb-fc" if p["性質"] == "基準" else "tb-bar"
                g.append(f"<rect class='{cls}' x='{x_:.1f}' y='{min(y0, y1):.1f}' width='{bw:.1f}' height='{max(abs(y1 - y0), 0.6):.1f}' "
                         f"fill='{color[s]}' stroke='{color[s]}'>{tip(p)}</rect>")
    for s in series:
        sp = sorted((p for p in pts if p["序列"] == s), key=lambda p: p["x"])
        col = color[s]
        lo_ = [p for p in sp if p["性質"] == "區間低"]
        hi_ = [p for p in sp if p["性質"] == "區間高"]
        if lo_ and hi_ and not is_bar:
            poly = [(fx(p["x"]), fy(p["值"])) for p in hi_] + [(fx(p["x"]), fy(p["值"])) for p in reversed(lo_)]
            if len(hi_) == 1:
                x_ = fx(hi_[0]["x"])
                g.append(f"<line x1='{x_:.1f}' x2='{x_:.1f}' y1='{fy(hi_[0]['值']):.1f}' y2='{fy(lo_[0]['值']):.1f}' stroke='{col}' stroke-width='5' opacity='.25'/>")
            else:
                g.append(f"<polygon points='{' '.join(f'{x:.1f},{y:.1f}' for x, y in poly)}' fill='{col}' opacity='.16'/>")
        elif (lo_ or hi_) and is_bar:
            for a in lo_:
                b = next((h for h in hi_ if h["x"] == a["x"]), None)
                if b:
                    x_ = fx(a["x"])
                    g.append(f"<line class='tb-err' x1='{x_:.1f}' x2='{x_:.1f}' y1='{fy(a['值']):.1f}' y2='{fy(b['值']):.1f}'/>")
        ref = [p for p in sp if p["性質"] == "參照"]
        if ref:
            if len(ref) > 1:
                g.append(f"<polyline class='tb-ref' points='{' '.join(f'{fx(p['x']):.1f},{fy(p['值']):.1f}' for p in ref)}'/>")
            for p in ref:
                g.append(f"<circle class='tb-refdot' cx='{fx(p['x']):.1f}' cy='{fy(p['值']):.1f}' r='2.2'>{tip(p)}</circle>")
        if is_bar:
            continue
        a_ = [p for p in sp if p["性質"] in ("實績", "自揭")]
        b_ = [p for p in sp if p["性質"] == "基準"]
        if len(a_) > 1:
            g.append(f"<polyline class='tb-act' stroke='{col}' points='{' '.join(f'{fx(p['x']):.1f},{fy(p['值']):.1f}' for p in a_)}'/>")
        if b_:
            lead = [a_[-1]] if a_ and a_[-1]["x"] < b_[0]["x"] else []
            seq = lead + [p for p in b_ if not a_ or p["x"] > a_[-1]["x"] or not lead]
            if len(seq) > 1:
                g.append(f"<polyline class='tb-base' stroke='{col}' points='{' '.join(f'{fx(p['x']):.1f},{fy(p['值']):.1f}' for p in seq)}'/>")
        for p in a_:
            fill = col if p["性質"] == "實績" else "var(--tb-bg)"
            g.append(f"<circle cx='{fx(p['x']):.1f}' cy='{fy(p['值']):.1f}' r='3' fill='{fill}' stroke='{col}' stroke-width='1.6'>{tip(p)}</circle>")
        for p in b_:
            g.append(f"<circle cx='{fx(p['x']):.1f}' cy='{fy(p['值']):.1f}' r='2' fill='{col}' opacity='.75'>{tip(p)}</circle>")
    svg = (f"<svg viewBox='0 0 {W} {H}' role='img' aria-label='{_e(c['標題'])}'>{''.join(g)}</svg>")
    leg = "".join(f"<span><i style='background:{color[s]}'></i>{_e(s)}</span>" for s in series)
    return svg, leg


KIND_LEGEND = ("<span class='tb-k'><svg width='26' height='8'><line x1='0' x2='26' y1='4' y2='4' class='tb-kact'/><circle cx='13' cy='4' r='3' class='tb-kdot'/></svg>實績</span>"
               "<span class='tb-k'><svg width='14' height='8'><circle cx='7' cy='4' r='3' class='tb-khol'/></svg>公司自揭</span>"
               "<span class='tb-k'><svg width='26' height='8'><line x1='0' x2='26' y1='4' y2='4' class='tb-kbase'/></svg>本庫基準</span>"
               "<span class='tb-k'><svg width='18' height='8'><rect width='18' height='8' class='tb-kband'/></svg>輸入區間</span>"
               "<span class='tb-k'><svg width='26' height='8'><line x1='0' x2='26' y1='4' y2='4' class='tb-kref'/></svg>第三方參照</span>")

CSS = """
.tb{--tb-bg:#fff;--tb-line:rgba(128,128,128,.28);--tb-mut:rgba(110,112,120,1);margin:14px auto 18px;max-width:1400px;padding:0 16px;font:13px/1.45 -apple-system,"Segoe UI","Noto Sans TC","Microsoft JhengHei",sans-serif;color:inherit}
@media (prefers-color-scheme:dark){.tb.tb-auto{--tb-bg:#1d1f23;--tb-mut:rgba(160,162,170,1)}}
.tb-h{display:flex;flex-wrap:wrap;align-items:baseline;gap:6px 14px;margin:0 0 8px}
.tb-h h2{font-size:16px;margin:0}.tb-h p{margin:0;color:var(--tb-mut);font-size:12px}
.tb-grid-w{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:10px}
.tb-card{border:1px solid var(--tb-line);border-radius:10px;background:var(--tb-bg);padding:10px 10px 8px;min-width:0;display:flex;flex-direction:column}
.tb-card h3{font-size:13.5px;margin:0 0 2px;line-height:1.35}
.tb-card h3 a{color:inherit;text-decoration:none}.tb-card h3 a:hover{text-decoration:underline}
.tb-badge{display:inline-block;font-size:10.5px;border:1px solid var(--tb-line);border-radius:999px;padding:0 6px;margin-right:4px;color:var(--tb-mut);font-weight:400;vertical-align:1px}
.tb-read{font-size:17px;font-weight:650;margin:2px 0 0;font-variant-numeric:tabular-nums}
.tb-read small{font-size:11.5px;font-weight:400;color:var(--tb-mut);margin-left:6px}
.tb-card svg{display:block;width:100%;height:auto;margin:4px 0 2px}
.tb-grid{stroke:var(--tb-line);stroke-width:1}.tb-zero{stroke:currentColor;stroke-width:1;opacity:.55}
.tb-ax{font-size:9.5px;fill:var(--tb-mut)}
.tb-act{fill:none;stroke-width:2.2;stroke-linejoin:round}.tb-base{fill:none;stroke-width:1.8;stroke-dasharray:5 4}
.tb-ref{fill:none;stroke:#8c8c8c;stroke-width:1.2}.tb-refdot{fill:#8c8c8c}
.tb-bar{stroke-width:0}.tb-bar.tb-fc{fill-opacity:.42;stroke-width:1;stroke-dasharray:3 2}
.tb-err{stroke:currentColor;stroke-width:1.4;opacity:.7}
.tb-split{stroke:currentColor;stroke-width:1;stroke-dasharray:2 3;opacity:.5}.tb-splitlab{font-size:9px;fill:var(--tb-mut)}
.tb-leg{display:flex;flex-wrap:wrap;gap:2px 10px;font-size:11px;color:var(--tb-mut)}
.tb-leg i{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:3px;vertical-align:-1px}
.tb-cap{font-size:11.5px;color:var(--tb-mut);margin:5px 0 0}
.tb-foot{font-size:11px;color:var(--tb-mut);margin:auto 0 0;padding-top:5px;border-top:1px dashed var(--tb-line);display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap}
.tb-stale{color:#b3261e;font-weight:600}
.tb-keys{display:flex;flex-wrap:wrap;gap:4px 14px;font-size:11.5px;color:var(--tb-mut);margin-top:8px}
.tb-k svg{display:inline-block;width:auto;margin:0 4px 0 0;vertical-align:0}
.tb-kact{stroke:currentColor;stroke-width:2.2}.tb-kdot{fill:currentColor}.tb-khol{fill:none;stroke:currentColor;stroke-width:1.6}
.tb-kbase{stroke:currentColor;stroke-width:1.8;stroke-dasharray:5 4}.tb-kband{fill:currentColor;opacity:.2}.tb-kref{stroke:#8c8c8c;stroke-width:1.2}
.tb-empty{color:var(--tb-mut)}
"""


def render_band(trend: dict, heading: str = "最重要與最需追蹤的趨勢", stale_note: dict | None = None, dark_auto: bool = True,
                bg: str | None = None) -> str:
    """產生整條趨勢帶（<style> + <section>）。stale_note：{圖號: 文字}，由 check_trend 的結果傳入，本函式不判斷日期。"""
    cards = []
    for c in trend["charts"]:
        svg, leg = _chart_svg(c)
        tags = []
        for p in c["points"]:
            if p.get("標記") and p["標記"] not in tags:
                tags.append(p["標記"])
        title = _e(c["標題"])
        if c.get("內頁錨點"):
            title = f"<a href='{_e(c['內頁錨點'])}'>{title}</a>"
        stale = f"<span class='tb-stale'>{_e(stale_note[c['圖號']])}</span>" if stale_note and c["圖號"] in stale_note else ""
        cards.append(
            f"<article class='tb-card' id='tb-{_e(c['圖號'])}'>"
            f"<h3><span class='tb-badge'>{_e(c['圖號'])}</span><span class='tb-badge'>{_e(c['屬性'])}</span><br>{title}</h3>"
            f"<p class='tb-read'>{_e(c['讀數'])}<small>{_e(c['讀數說明'])}</small></p>"
            f"{svg}<div class='tb-leg'>{leg}</div>"
            f"<p class='tb-cap'>{_e(c['圖說'])}</p>"
            f"<p class='tb-foot'><span>單位：{_e(c['單位'])}｜標記：{_e('、'.join(tags))}</span><span>資料至 {_e(c['資料至'])} {stale}</span></p>"
            f"</article>")
    style = CSS if bg is None else CSS.replace("--tb-bg:#fff", f"--tb-bg:{bg}", 1)
    return (f"<style>{style}</style><section class='tb{' tb-auto' if dark_auto else ''}' id='trend-band'>"
            f"<div class='tb-h'><h2>{_e(heading)}</h2>"
            f"<p>每一點都取自趨勢活頁簿 {_e(trend.get('file', ''))}（Trend 表逐列有來源）；滑鼠停在點上可看數值、標記與出處。</p></div>"
            f"<div class='tb-grid-w'>{''.join(cards)}</div><div class='tb-keys'>{KIND_LEGEND}</div></section>")
