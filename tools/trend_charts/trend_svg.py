"""nomics 網頁開頭趨勢圖：讀趨勢活頁簿 → 產生自含的 HTML 片段（inline SVG）。

規格：docs/plan/nomics趨勢圖規格.md（v2.0：五張圖＋五張表）。本程式不做任何計算（含比值、成長率）：
圖上每一點、每張圖卡的讀數文字、每張表的每一格都取自趨勢活頁簿（Trend、Trend_Charts；v2.0 另有 Trend_Tables、Trend_TableRows）。
無第三方相依（只用 openpyxl 讀檔）；Tokenomics repo 的 site/trend_svg.py 是本檔副本（CI 比對雜湊）。

用法：
    from trend_svg import load_trend, render_band
    html = render_band(load_trend("xxx_Trend.xlsx"))
"""
from __future__ import annotations

import html as _html
import math

CHART_COLS = ["圖號", "標題", "原理類別", "屬性", "圖型", "單位", "右軸單位", "讀數", "讀數說明", "摘要", "資料至", "圖說", "內頁錨點"]
CHART_OPT = ["右軸單位", "摘要"]  # v1.0 的趨勢活頁簿沒有這兩欄，讀檔時補空白
POINT_COLS = ["圖號", "序列", "期間", "x", "值", "單位", "性質", "標記", "軸", "畫法", "標籤", "來源", "備註"]
POINT_OPT = ["軸", "畫法", "標籤"]
DRAWS = ["", "線", "柱", "堆疊柱"]
KINDS = ["實績", "自揭", "基準", "區間低", "區間高", "參照"]
TAGS = ["Verified", "Interested-party", "Analogy", "Assumed", "Derived"]
TYPES = ["line", "line-log", "bar", "stack"]
# v2.0（2026-12-15）：五張表。Trend_Tables＝每張表一列；Trend_TableRows＝表上每一列（欄1–欄8；數字格存數字，顯示時只做格式化）
TABLE_COLS = ["表號", "標題", "原理類別", "屬性", "摘要", "欄名", "資料至", "圖說", "內頁錨點"]
TABLE_OPT = ["原理類別", "內頁錨點"]
NCELL = 8
TROW_COLS = ["表號", "列序"] + [f"欄{i}" for i in range(1, NCELL + 1)] + ["強調", "標記", "來源", "備註"]
TROW_OPT = ["強調", "備註"]
COL_SEP = "｜"
PALETTE = ["#2f6fde", "#e0792b", "#2a9d6f", "#b5479b", "#8a6d1f", "#3aa6b9", "#c0433f", "#6b6fd6", "#7a8b2e", "#8c8c8c"]


def _e(x) -> str:
    return _html.escape("" if x is None else str(x), quote=True)


def _rows(ws, cols, opt=()):
    """讀一張表：第一個含全部必要欄名的列為表頭；opt 內的欄可缺（補 None）。"""
    hdr, idx, out = None, {}, []
    for row in ws.iter_rows(values_only=True):
        cells = ["" if c is None else c for c in row]
        if hdr is None:
            names = [str(c).strip() for c in cells]
            if all(c in names for c in cols if c not in opt):
                hdr = names
                idx = {c: (names.index(c) if c in names else 10 ** 6) for c in cols}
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
    charts = _rows(wb["Trend_Charts"], CHART_COLS, CHART_OPT)
    points = _rows(wb["Trend"], POINT_COLS, POINT_OPT)
    for c in charts:
        c["points"] = [p for p in points if p["圖號"] == c["圖號"]]
    tables = []
    if "Trend_Tables" in wb.sheetnames:
        tables = _rows(wb["Trend_Tables"], TABLE_COLS, TABLE_OPT)
        trows = _rows(wb["Trend_TableRows"], TROW_COLS, TROW_OPT) if "Trend_TableRows" in wb.sheetnames else []
        for t in tables:
            t["cols"] = [x.strip() for x in str(t.get("欄名") or "").split(COL_SEP)]
            t["rows"] = sorted((r for r in trows if r["表號"] == t["表號"]), key=lambda r: (r["列序"] if _num(r["列序"]) is not None else 0))
    meta = {}
    if "README" in wb.sheetnames:
        for row in wb["README"].iter_rows(min_row=1, max_row=30, max_col=2, values_only=True):
            if row[0] and len(row) > 1 and row[1] is not None:
                meta[str(row[0]).strip()] = row[1]
    return {"meta": meta, "charts": charts, "tables": tables, "file": path.replace("\\", "/").split("/")[-1]}


# ── 數字與座標 ─────────────────────────────────────────────

def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) and not (isinstance(v, float) and math.isnan(v)) else None


def fmt(v) -> str:
    """顯示用：千以上取整數加千分位，其餘取四位有效數字並去掉尾端的 0（只影響顯示，不改值）。"""
    v = _num(v)
    if v is None:
        return ""
    if v == 0:
        return "0"
    if abs(v) >= 1000:
        return f"{v:,.0f}"
    return f"{float(f'{v:.4g}'):g}"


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



def _axis(vals, zero, logy):
    """回傳 (ticks, lo, hi)。zero：是否強制含 0（有柱時）。"""
    lo, hi = min(vals), max(vals)
    if logy:
        pos = [v for v in vals if v > 0]
        ticks = _log_ticks(min(pos), max(pos))
        return ticks, ticks[0], ticks[-1]
    if zero or lo < 0 or not (lo > 0 and hi > 0 and lo / hi > 0.6):
        lo = min(lo, 0)
        hi = max(hi, 0)
    ticks = _ticks(lo, hi, 5)
    return ticks, ticks[0], ticks[-1]


def _chart_svg(c: dict, W: int = 1000, H: int = 330, fs: float = 12.0) -> tuple[str, str]:
    """回傳 (svg, legend_html)。座標軸：左軸為預設；Trend 表「軸」欄為「右」的序列用右軸。
    畫法：Trend 表「畫法」欄（線／柱／堆疊柱）優先，否則依圖型（bar→柱、stack→堆疊柱、其餘→線）。
    「標籤」欄為「是」的點在圖上直接標數字。"""
    pts = [p for p in c["points"] if _num(p["值"]) is not None and _num(p["x"]) is not None]
    typ = str(c.get("圖型") or "line").strip()
    if not pts:
        return "<p class='tb-empty'>（趨勢表沒有可畫的點）</p>", ""
    logy = typ == "line-log"
    default_draw = {"bar": "柱", "stack": "堆疊柱"}.get(typ, "線")
    series = []
    for p in pts:
        if p["序列"] not in series:
            series.append(p["序列"])
    color = {s: PALETTE[i % len(PALETTE)] for i, s in enumerate(series)}
    draw, side = {}, {}
    allref = [s for s in series if all(p["性質"] == "參照" for p in pts if p["序列"] == s)]
    ref_main = len(allref) >= 2  # 兩條以上參照序列：各自上色、線加粗，否則分不出來；只有一條時維持灰色細線
    for s in series:
        sp = [p for p in pts if p["序列"] == s]
        if s in allref and not ref_main:
            color[s] = "#8c8c8c"
        d = next((str(p.get("畫法") or "").strip() for p in sp if str(p.get("畫法") or "").strip()), "") or default_draw
        if all(p["性質"] == "參照" for p in sp) and not any(str(p.get("畫法") or "").strip() for p in sp):
            d = "線"
        draw[s] = d
        side[s] = "R" if any(str(p.get("軸") or "").strip() == "右" for p in sp) else "L"
    has_r = any(v == "R" for v in side.values())
    ML, MR, MT, MB = (58, 58 if has_r else 18, 22, 34) if W >= 700 else (40, 40 if has_r else 12, 20, 30)
    xs = sorted({p["x"] for p in pts})
    xlab = {}
    for p in pts:
        xlab.setdefault(p["x"], str(p["期間"]))
    gap = min((b - a for a, b in zip(xs, xs[1:])), default=1) or 1
    any_bar = any(d in ("柱", "堆疊柱") for d in draw.values())
    x0, x1 = xs[0] - (gap * 0.6 if any_bar else 0), xs[-1] + (gap * 0.6 if any_bar else 0)
    span = (x1 - x0) or 1
    pw = W - ML - MR
    inset = 0 if any_bar else 10
    fx = lambda x: ML + inset + (pw - 2 * inset) * (x - x0) / span
    # 各軸的值域（堆疊柱以累計值）
    scale = {}
    for sd in ("L", "R"):
        ss = [s for s in series if side[s] == sd]
        if not ss:
            continue
        vals, pos, neg = [], {}, {}
        for p in pts:
            if p["序列"] not in ss:
                continue
            if draw[p["序列"]] == "堆疊柱" and p["性質"] in ("實績", "自揭", "基準"):
                d = pos if p["值"] >= 0 else neg
                d[p["x"]] = d.get(p["x"], 0) + p["值"]
            else:
                vals.append(p["值"])
        vals += list(pos.values()) + list(neg.values())
        zero = any(draw[s] in ("柱", "堆疊柱") for s in ss)
        ticks, lo, hi = _axis(vals, zero, logy)
        if logy:
            f = (lambda lo, hi: lambda v: MT + (H - MT - MB) * (1 - (math.log10(max(v, lo)) - math.log10(lo)) / (math.log10(hi) - math.log10(lo))))(lo, hi)
        else:
            f = (lambda lo, hi: lambda v: MT + (H - MT - MB) * (1 - (v - lo) / (hi - lo)))(lo, hi)
        scale[sd] = (ticks, lo, hi, f)
    g = []
    main = "L" if "L" in scale else "R"
    for sd, (ticks, lo, hi, f) in scale.items():
        for t in ticks:
            y = f(t)
            if sd == main:
                g.append(f"<line class='tb-grid' x1='{ML}' x2='{W - MR}' y1='{y:.1f}' y2='{y:.1f}'/>")
            if sd == "L":
                g.append(f"<text class='tb-ax' x='{ML - 6}' y='{y + fs * 0.35:.1f}' text-anchor='end'>{fmt(t)}</text>")
            else:
                g.append(f"<text class='tb-ax' x='{W - MR + 6}' y='{y + fs * 0.35:.1f}' text-anchor='start'>{fmt(t)}</text>")
        if lo < 0 < hi and not logy and sd == main:
            g.append(f"<line class='tb-zero' x1='{ML}' x2='{W - MR}' y1='{f(0):.1f}' y2='{f(0):.1f}'/>")
    if "L" in scale:
        g.append(f"<text class='tb-axu' x='2' y='{MT - 9}' text-anchor='start'>{_e(c.get('單位') or '')}</text>")
    if "R" in scale:
        g.append(f"<text class='tb-axu' x='{W - 2}' y='{MT - 9}' text-anchor='end'>{_e(c.get('右軸單位') or '')}</text>")
    maxlab = max(2, int(pw / (fs * 5.2)))
    every = max(1, math.ceil(len(xs) / maxlab))
    last_i = len(xs) - 1
    for i, x in enumerate(xs):
        if i % every == 0 or (i == last_i and every > 1 and last_i % every >= every * 0.75):
            g.append(f"<text class='tb-ax' x='{fx(x):.1f}' y='{H - MB + fs + 5:.1f}' text-anchor='middle'>{_e(xlab[x])}</text>")
    act = [p["x"] for p in pts if p["性質"] in ("實績", "自揭")]
    base = [p["x"] for p in pts if p["性質"] == "基準"]
    if act and base and max(act) < max(base):
        last = max(act)
        nxt = min((x for x in xs if x > last), default=None)
        if nxt is not None:
            bx = (fx(last) + fx(nxt)) / 2
            g.append(f"<line class='tb-split' x1='{bx:.1f}' x2='{bx:.1f}' y1='{MT}' y2='{H - MB}'/>"
                     f"<text class='tb-splitlab' x='{bx + 4:.1f}' y='{MT + fs}'>基準 →</text>")

    def tip(p):
        extra = f"\n{p['備註']}" if p.get("備註") else ""
        return (f"<title>{_e(p['序列'])}｜{_e(p['期間'])}：{fmt(p['值'])} {_e(p['單位'] or '')}\n"
                f"{_e(p['性質'])}｜{_e(p['標記'])}｜{_e(p['來源'])}{_e(extra)}</title>")

    def lab(p, x, y, anchor="middle"):
        if str(p.get("標籤") or "").strip() == "是":
            return f"<text class='tb-val' x='{x:.1f}' y='{y:.1f}' text-anchor='{anchor}'>{fmt(p['值'])}</text>"
        return ""

    slotw = (pw - 2 * inset) * gap / span
    _totals = []  # 堆疊柱頂端的合計（兩段以上且有標籤時才標；值＝各段相加，僅供顯示）
    for sd in ("L", "R"):
        if sd not in scale:
            continue
        fy = scale[sd][3]
        grouped = [s for s in series if side[s] == sd and draw[s] == "柱"]
        stacked = [s for s in series if side[s] == sd and draw[s] == "堆疊柱"]
        ngrp = len(grouped) + (1 if stacked else 0)
        bw = slotw * 0.74 / max(1, ngrp)
        accp, accn, top = {}, {}, {}
        nseg = {}
        for p in pts:
            if p["序列"] in stacked and p["性質"] in ("實績", "自揭", "基準"):
                nseg[p["x"]] = nseg.get(p["x"], 0) + 1
        for s in stacked + grouped:
            gi = 0 if s in stacked else grouped.index(s) + (1 if stacked else 0)
            for p in pts:
                if p["序列"] != s or p["性質"] not in ("實績", "自揭", "基準"):
                    continue
                v = p["值"]
                x_ = fx(p["x"]) - bw * ngrp / 2 + bw * gi
                if s in stacked:
                    acc = accp if v >= 0 else accn
                    b0 = acc.get(p["x"], 0)
                    acc[p["x"]] = b0 + v
                    y0, y1 = fy(b0), fy(b0 + v)
                else:
                    y0, y1 = fy(0), fy(v)
                cls = "tb-bar tb-fc" if p["性質"] == "基準" else "tb-bar"
                hgt = max(abs(y1 - y0), 0.6)
                g.append(f"<rect class='{cls}' x='{x_ + 0.5:.1f}' y='{min(y0, y1):.1f}' width='{max(bw - 1, 1):.1f}' height='{hgt:.1f}' "
                         f"fill='{color[s]}' stroke='{color[s]}'>{tip(p)}</rect>")
                if s in stacked:
                    if str(p.get("標籤") or "").strip() == "是" and v >= 0:
                        top[p["x"]] = (x_ + bw / 2, accp.get(p["x"], 0))
                    if hgt >= fs + 3:
                        g.append(lab(p, x_ + bw / 2, (y0 + y1) / 2 + fs * 0.35).replace("tb-val", "tb-val tb-in"))
                else:
                    g.append(lab(p, x_ + bw / 2, (min(y0, y1) - 4) if v >= 0 else (max(y0, y1) + fs + 1)))
        for x_k, (cx_, _) in top.items():
            if nseg.get(x_k, 0) >= 2:
                _totals.append((cx_, accp[x_k], fy))
    for (tx, tot, f_) in _totals:
        g.append(f"<text class='tb-val tb-tot' x='{tx:.1f}' y='{f_(tot) - 5:.1f}' text-anchor='middle'>{fmt(tot)}</text>")
    for s in series:
        fy = scale[side[s]][3]
        sp = sorted((p for p in pts if p["序列"] == s), key=lambda p: p["x"])
        col = color[s]
        is_bar = draw[s] in ("柱", "堆疊柱")
        lo_ = [p for p in sp if p["性質"] == "區間低"]
        hi_ = [p for p in sp if p["性質"] == "區間高"]
        if lo_ and hi_ and not is_bar and len(hi_) > 1:
            poly = [(fx(p["x"]), fy(p["值"])) for p in hi_] + [(fx(p["x"]), fy(p["值"])) for p in reversed(lo_)]
            g.append(f"<polygon points='{' '.join(f'{x:.1f},{y:.1f}' for x, y in poly)}' fill='{col}' opacity='.16'/>")
        elif lo_ and hi_:
            for a in lo_:
                b = next((h for h in hi_ if h["x"] == a["x"]), None)
                if b:
                    x_ = fx(a["x"])
                    g.append(f"<line class='tb-err' x1='{x_:.1f}' x2='{x_:.1f}' y1='{fy(a['值']):.1f}' y2='{fy(b['值']):.1f}' stroke='{col}'/>")
        ref = [p for p in sp if p["性質"] == "參照"]
        if ref and not is_bar:
            if len(ref) > 1:
                g.append(f"<polyline class='tb-ref{' tb-refm' if ref_main else ''}' stroke='{col}' points='{' '.join(f'{fx(p['x']):.1f},{fy(p['值']):.1f}' for p in ref)}'/>")
            for p in ref:
                g.append(f"<circle cx='{fx(p['x']):.1f}' cy='{fy(p['值']):.1f}' r='2.6' fill='{col}'/>"
                         f"<circle class='tb-hit' cx='{fx(p['x']):.1f}' cy='{fy(p['值']):.1f}' r='9'>{tip(p)}</circle>"
                         + lab(p, fx(p["x"]), fy(p["值"]) - 8))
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
        dense = len(a_) + len(b_) > 30
        for p in a_ + b_:
            cx, cy = fx(p["x"]), fy(p["值"])
            if p["性質"] == "基準":
                g.append(f"<circle cx='{cx:.1f}' cy='{cy:.1f}' r='{1.6 if dense else 2.6}' fill='{col}' opacity='.8'/>")
            else:
                fill = col if p["性質"] == "實績" else "var(--tb-bg)"
                g.append(f"<circle cx='{cx:.1f}' cy='{cy:.1f}' r='{2 if dense else 3.6}' fill='{fill}' stroke='{col}' stroke-width='1.8'/>")
            g.append(f"<circle class='tb-hit' cx='{cx:.1f}' cy='{cy:.1f}' r='{5 if dense else 9}'>{tip(p)}</circle>" + lab(p, cx, cy - 9))
    svg = (f"<svg viewBox='0 0 {W} {H}' role='img' aria-label='{_e(c['標題'])}' style='font-size:{fs}px'>{''.join(g)}</svg>")
    def key(s):
        k = "tb-lk-bar" if draw[s] in ("柱", "堆疊柱") else "tb-lk-line"
        r = "（右軸）" if has_r and side[s] == "R" else ("（左軸）" if has_r else "")
        return f"<span><i class='{k}' style='background:{color[s]}'></i>{_e(s)}{r}</span>"
    return svg, "".join(key(s) for s in series)


KIND_LEGEND = ("<span class='tb-k'><svg width='26' height='8'><line x1='0' x2='26' y1='4' y2='4' class='tb-kact'/><circle cx='13' cy='4' r='3' class='tb-kdot'/></svg>實績</span>"
               "<span class='tb-k'><svg width='14' height='8'><circle cx='7' cy='4' r='3' class='tb-khol'/></svg>公司自揭或含未核實來源</span>"
               "<span class='tb-k'><svg width='26' height='8'><line x1='0' x2='26' y1='4' y2='4' class='tb-kbase'/></svg>本庫基準（柱為淡色虛框）</span>"
               "<span class='tb-k'><svg width='18' height='8'><rect width='18' height='8' class='tb-kband'/></svg>輸入區間</span>"
               "<span class='tb-k'><svg width='26' height='8'><line x1='0' x2='26' y1='4' y2='4' class='tb-kref'/></svg>第三方參照</span>")

CSS = """
.tb{--tb-bg:#fff;--tb-line:rgba(128,128,128,.28);--tb-mut:rgba(100,102,110,1);margin:14px auto 22px;max-width:1400px;padding:0 16px;font:14px/1.55 -apple-system,"Segoe UI","Noto Sans TC","Microsoft JhengHei",sans-serif;color:inherit}
@media (prefers-color-scheme:dark){.tb.tb-auto{--tb-bg:#1d1f23;--tb-mut:rgba(165,167,175,1)}}
.tb-h{display:flex;flex-wrap:wrap;align-items:baseline;gap:6px 14px;margin:0 0 10px}
.tb-h h2{font-size:18px;margin:0}.tb-h p{margin:0;color:var(--tb-mut);font-size:12.5px}
.tb-grid-w{display:flex;flex-direction:column;gap:14px}
.tb-card{border:1px solid var(--tb-line);border-radius:12px;background:var(--tb-bg);padding:14px 16px 10px;min-width:0}
.tb-top{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:baseline;gap:4px 18px}
.tb-card h3{font-size:17px;margin:0;line-height:1.4;font-weight:650}
.tb-card h3 a{color:inherit;text-decoration:none}.tb-card h3 a:hover{text-decoration:underline}
.tb-badge{display:inline-block;font-size:11.5px;border:1px solid var(--tb-line);border-radius:999px;padding:0 7px;margin-right:6px;color:var(--tb-mut);font-weight:400;vertical-align:2px}
.tb-read{font-size:20px;font-weight:700;margin:0;font-variant-numeric:tabular-nums;white-space:nowrap}
.tb-read small{font-size:12.5px;font-weight:400;color:var(--tb-mut);margin-left:8px;white-space:normal}
.tb-sum{margin:6px 0 2px;font-size:14px;display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:3;overflow:hidden}
.tb-card svg{display:block;width:100%;height:auto;margin:6px 0 2px;overflow:visible}
.tb-narrow{display:none}
@media (max-width:720px){.tb-wide{display:none}.tb-narrow{display:block}.tb-read{white-space:normal}.tb-sum{display:block;-webkit-line-clamp:unset;overflow:visible;font-size:13.5px}}
.tb-grid{stroke:var(--tb-line);stroke-width:1}.tb-zero{stroke:currentColor;stroke-width:1;opacity:.55}
.tb-ax{font-size:1em;fill:var(--tb-mut)}.tb-axu{font-size:.92em;fill:var(--tb-mut)}
.tb-val{font-size:1em;fill:currentColor;font-weight:600;font-variant-numeric:tabular-nums;paint-order:stroke;stroke:var(--tb-bg);stroke-width:3px}
.tb-val.tb-in{font-weight:500;stroke-width:2.5px}.tb-val.tb-tot{font-weight:700}
.tb-act{fill:none;stroke-width:2.6;stroke-linejoin:round}.tb-base{fill:none;stroke-width:2.2;stroke-dasharray:6 5}
.tb-ref{fill:none;stroke-width:1.4}.tb-ref.tb-refm{stroke-width:2.4}
.tb-hit{fill:transparent;stroke:none;pointer-events:all}
.tb-bar{stroke-width:0}.tb-bar.tb-fc{fill-opacity:.42;stroke-width:1;stroke-dasharray:3 2}
.tb-err{stroke-width:5;opacity:.3}
.tb-split{stroke:currentColor;stroke-width:1;stroke-dasharray:2 3;opacity:.5}.tb-splitlab{font-size:.9em;fill:var(--tb-mut)}
.tb-leg{display:flex;flex-wrap:wrap;gap:2px 16px;font-size:13px;color:var(--tb-mut)}
.tb-leg i{display:inline-block;margin-right:5px}
.tb-lk-bar{width:11px;height:11px;border-radius:2px;vertical-align:-1px}.tb-lk-line{width:18px;height:3px;border-radius:2px;vertical-align:4px}
.tb-more{margin:8px 0 0;font-size:13px}
.tb-more summary{cursor:pointer;color:var(--tb-mut)}
.tb-more p{margin:6px 0 2px;color:inherit}
.tb-foot{font-size:12px;color:var(--tb-mut);margin:8px 0 0;padding-top:6px;border-top:1px dashed var(--tb-line);display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap}
.tb-stale{color:#b3261e;font-weight:600}
.tb-keys{display:flex;flex-wrap:wrap;gap:4px 16px;font-size:12.5px;color:var(--tb-mut);margin-top:10px}
.tb-k svg{display:inline-block;width:auto;margin:0 5px 0 0;vertical-align:0}
.tb-kact{stroke:currentColor;stroke-width:2.2}.tb-kdot{fill:currentColor}.tb-khol{fill:none;stroke:currentColor;stroke-width:1.6}
.tb-kbase{stroke:currentColor;stroke-width:1.8;stroke-dasharray:5 4}.tb-kband{fill:currentColor;opacity:.2}.tb-kref{stroke:#8c8c8c;stroke-width:1.2}
.tb-empty{color:var(--tb-mut)}
.tb-intro{border-left:4px solid #2f6fde;padding:8px 12px;margin:0 0 12px;background:rgba(47,111,222,.06);border-radius:0 8px 8px 0;font-size:14.5px}
.tb-intro b{font-weight:650}
.tb-toc{display:flex;flex-wrap:wrap;gap:6px 8px;margin:0 0 14px;font-size:13px}
.tb-toc a{border:1px solid var(--tb-line);border-radius:999px;padding:2px 10px;text-decoration:none;color:inherit;background:var(--tb-bg)}
.tb-toc a:hover{border-color:#2f6fde}
.tb-sec{font-size:16px;margin:18px 0 8px;font-weight:650}
.tb-tw{overflow-x:auto;margin:8px 0 2px}
.tb-t{border-collapse:collapse;width:100%;font-size:13.5px;font-variant-numeric:tabular-nums}
.tb-t th{text-align:left;text-transform:none;letter-spacing:0;font-family:inherit;white-space:normal;font-weight:600;border-bottom:2px solid var(--tb-line);padding:6px 8px;vertical-align:bottom;color:var(--tb-mut);font-size:12.5px}
.tb-t td{text-align:left;white-space:normal;font-family:inherit;border-bottom:1px solid var(--tb-line);padding:6px 8px;vertical-align:top}
.tb-t td.n,.tb-t th.n{text-align:right;white-space:nowrap}
.tb-t tr.tb-hl td{font-weight:650;background:rgba(47,111,222,.07)}
.tb-t tr[title]{cursor:help}
.tb-src{margin:6px 0 2px;padding-left:18px;font-size:12.5px;color:var(--tb-mut)}
.tb-src li{margin:2px 0}
"""


def _cell(v):
    """表格一格：數字只做顯示格式化（fmt），其餘照原文。回傳 (html, 是否數字)。"""
    if _num(v) is not None:
        return _e(fmt(v)), True
    return _e("" if v is None else v), False


def _table_card(t: dict, stale_note: dict | None) -> str:
    cols = t["cols"]
    n = len(cols)
    body, srcs = [], []
    numcol = [all(_num(r.get(f"欄{i + 1}")) is not None or str(r.get(f"欄{i + 1}") or "").strip() in ("", "—", "－")
                  for r in t["rows"]) and any(_num(r.get(f"欄{i + 1}")) is not None for r in t["rows"]) for i in range(n)]
    for r in t["rows"]:
        tds = []
        for i in range(n):
            h, isn = _cell(r.get(f"欄{i + 1}"))
            tds.append(f"<td class='n'>{h}</td>" if numcol[i] else f"<td>{h}</td>")  # 整欄都是數字才靠右，混排欄一律靠左
        tip = f"{r.get('標記') or ''}｜{r.get('來源') or ''}" + (f"\n{r['備註']}" if r.get("備註") else "")
        hl = " class='tb-hl'" if str(r.get("強調") or "").strip() == "是" else ""
        body.append(f"<tr{hl} title='{_e(tip)}'>{''.join(tds)}</tr>")
        s_ = f"{r.get('欄1') or ''}：{r.get('來源') or ''}（{r.get('標記') or ''}）" + (f"。{r['備註']}" if r.get("備註") else "")
        srcs.append(f"<li>{_e(s_)}</li>")
    head = "".join(f"<th class='n'>{_e(c)}</th>" if numcol[i] else f"<th>{_e(c)}</th>" for i, c in enumerate(cols))
    tags = []
    for r in t["rows"]:
        if r.get("標記"):
            for x in str(r["標記"]).split("、"):
                if x and x not in tags:
                    tags.append(x)
    title = _e(t["標題"])
    if t.get("內頁錨點"):
        title = f"<a href='{_e(t['內頁錨點'])}'>{title}</a>"
    stale = f"<span class='tb-stale'>{_e(stale_note[t['表號']])}</span>" if stale_note and t["表號"] in stale_note else ""
    return (f"<article class='tb-card' id='tb-{_e(t['表號'])}'>"
            f"<div class='tb-top'><h3><span class='tb-badge'>{_e(t['表號'])}</span><span class='tb-badge'>{_e(t['屬性'])}</span>{title}</h3></div>"
            f"<p class='tb-sum'>{_e(t.get('摘要') or '')}</p>"
            f"<div class='tb-tw'><table class='tb-t'><thead><tr>{head}</tr></thead><tbody>{''.join(body)}</tbody></table></div>"
            f"<details class='tb-more'><summary>詳細說明、來源與限制</summary><p>{_e(t['圖說'])}</p><ul class='tb-src'>{''.join(srcs)}</ul></details>"
            f"<p class='tb-foot'><span>標記：{_e('、'.join(tags))}｜滑鼠停在列上可看來源</span><span>資料至 {_e(t['資料至'])} {stale}</span></p>"
            f"</article>")


def render_band(trend: dict, heading: str = "最重要與最需追蹤的趨勢", stale_note: dict | None = None, dark_auto: bool = True,
                bg: str | None = None) -> str:
    """產生整條趨勢帶（<style> + <section>）。stale_note：{圖號: 文字}，由 check_trend 的結果傳入，本函式不判斷日期。"""
    cards = []
    for c in trend["charts"]:
        svg, leg = _chart_svg(c, 1000, 330, 12.0)
        svg_n, _ = _chart_svg(c, 480, 300, 11.0)
        tags = []
        for p in c["points"]:
            if p.get("標記") and p["標記"] not in tags:
                tags.append(p["標記"])
        title = _e(c["標題"])
        if c.get("內頁錨點"):
            title = f"<a href='{_e(c['內頁錨點'])}'>{title}</a>"
        stale = f"<span class='tb-stale'>{_e(stale_note[c['圖號']])}</span>" if stale_note and c["圖號"] in stale_note else ""
        units = _e(c["單位"]) + (f"｜右軸：{_e(c['右軸單位'])}" if c.get("右軸單位") else "")
        cards.append(
            f"<article class='tb-card' id='tb-{_e(c['圖號'])}'>"
            f"<div class='tb-top'><h3><span class='tb-badge'>{_e(c['圖號'])}</span><span class='tb-badge'>{_e(c['屬性'])}</span>{title}</h3>"
            f"<p class='tb-read'>{_e(c['讀數'])}<small>{_e(c['讀數說明'])}</small></p></div>"
            f"<p class='tb-sum'>{_e(c.get('摘要') or '')}</p>"
            f"<div class='tb-wide'>{svg}</div><div class='tb-narrow'>{svg_n}</div><div class='tb-leg'>{leg}</div>"
            f"<details class='tb-more'><summary>詳細說明與限制</summary><p>{_e(c['圖說'])}</p></details>"
            f"<p class='tb-foot'><span>左軸單位：{units}｜標記：{_e('、'.join(tags))}</span><span>資料至 {_e(c['資料至'])} {stale}</span></p>"
            f"</article>")
    style = CSS if bg is None else CSS.replace("--tb-bg:#fff", f"--tb-bg:{bg}", 1)
    tables = trend.get("tables") or []
    cls = f"tb{' tb-auto' if dark_auto else ''}"
    if not tables:  # v1.1 的趨勢帶（只有圖）
        return (f"<style>{style}</style><section class='{cls}' id='trend-band'>"
                f"<div class='tb-h'><h2>{_e(heading)}</h2>"
                f"<p>每一點都取自趨勢活頁簿 {_e(trend.get('file', ''))}（Trend 表逐列有來源）；滑鼠停在點或柱上可看數值、標記與出處。</p></div>"
                f"<div class='tb-grid-w'>{''.join(cards)}</div><div class='tb-keys'>{KIND_LEGEND}</div></section>")
    # v2.0：五張圖＋五張表；開頭導讀（README「導讀」列，最多三行）與目錄
    if heading == "最重要與最需追蹤的趨勢":
        heading = "五張圖、五張表：最需要理解與追蹤的事"
    intro = str(trend.get("meta", {}).get("導讀") or "").strip()
    intro_html = f"<p class='tb-intro'><b>先講結論：</b>{_e(intro)}</p>" if intro else ""
    toc = "".join(f"<a href='#tb-{_e(c['圖號'])}'>{_e(c['圖號'])} {_e(c['標題'])}</a>" for c in trend["charts"])
    toc += "".join(f"<a href='#tb-{_e(t['表號'])}'>{_e(t['表號'])} {_e(t['標題'])}</a>" for t in tables)
    tcards = "".join(_table_card(t, stale_note) for t in tables)
    return (f"<style>{style}</style><section class='{cls}' id='trend-band'>"
            f"<div class='tb-h'><h2>{_e(heading)}</h2>"
            f"<p>圖上每一點、表上每一格都取自 {_e(trend.get('file', ''))}（逐列有來源）；滑鼠停在點、柱或表列上可看標記與出處。完整模型在本段之後。</p></div>"
            f"{intro_html}<div class='tb-toc' role='navigation'>{toc}</div>"
            f"<h3 class='tb-sec'>五張圖</h3><div class='tb-grid-w'>{''.join(cards)}</div><div class='tb-keys'>{KIND_LEGEND}</div>"
            f"<h3 class='tb-sec'>五張表</h3><div class='tb-grid-w'>{tcards}</div>"
            f"<p class='tb-foot'><span>— 以下為完整模型頁 —</span></p></section>")
