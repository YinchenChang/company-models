"""個股閱讀頁共用元件：讀個股模型（計算程式輸出的活頁簿，經 tools/textdb/export_cells.py 轉成文字）、龍捲風圖、頁面骨架。
只用標準函式庫與 lib.py（Nomics 閱讀頁 v3 的共用元件）。頁上每個數字都經 reg() 登錄來源格。"""
import csv, json, os, re, subprocess, sys, glob, statistics, tempfile
import lib
from lib import reg, esc, fmt, pct, C, tag, table, card, line_chart, bar_chart, hbar_chart

REPO = os.environ.get("REPO", os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))))


class WB:
    def __init__(self, page, relglob):
        self.page = page
        paths = sorted(glob.glob(os.path.join(REPO, relglob)))
        assert len(paths) == 1, paths
        self.path = paths[0]
        self.rel = os.path.relpath(self.path, REPO)
        out = tempfile.mkdtemp(prefix="wb_" + page + "_")   # 每次執行用自己的暫存資料夾，並行時不互相覆蓋
        os.makedirs(out, exist_ok=True)
        subprocess.run([sys.executable, os.path.join(REPO, "tools/textdb/export_cells.py"), self.path, "--out", out], check=True, capture_output=True)
        self.cells = {}
        for r in csv.DictReader(open(out + "/cells.csv")):
            v = r["value"]
            try:
                v = float(v)
            except ValueError:
                pass
            self.cells[(r["sheet"], r["cell"])] = v
        self.overlay()

    def overlay(self):
        """敏感度快照過期的檔（sens_overlay.json）：Sens 頁換成重跑後的值；只換仍是舊值的格，目標價已變就要求重跑。"""
        p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sens_overlay.json")
        o = json.load(open(p, encoding="utf-8")).get(self.rel.split(os.sep)[0]) if os.path.exists(p) else None
        if not o:
            return
        same = lambda a, b: a == b or (isinstance(a, float) and isinstance(b, (int, float)) and abs(a - b) <= 1e-9 * max(1, abs(b)))
        old = [c for c, (a, b) in o["cells"].items() if same(self.cells.get(("Sens", c)), a) and not same(self.cells.get(("Sens", c)), b)]
        if not old:   # 模型已用新快照重建
            return
        judge(same(self.cells[tuple(o["target_cell"].split("!"))], o["target"]), "敏感度快照過期：sens_overlay.json 是另一個目標價時跑的，要重跑")
        for c in old:
            v = o["cells"][c][1]; self.cells[("Sens", c)] = float(v) if isinstance(v, (int, float)) else v

    def raw(self, sheet, cell):
        return self.cells.get((sheet, cell))

    def n(self, fig, label, sheet, cell):
        v = self.cells[(sheet, cell)]
        assert isinstance(v, float), (sheet, cell, v)
        return reg(self.page, fig, label, v, f"{sheet}!{cell}")

    def s(self, fig, label, sheet, cell):
        v = self.cells[(sheet, cell)]
        return reg(self.page, fig, label, str(v), f"{sheet}!{cell}")

    def row(self, fig, label, sheet, row, cols, names=None):
        return [self.n(fig, f"{label} {names[i] if names else c}", sheet, f"{c}{row}") for i, c in enumerate(cols)]


def rating(up):
    """評等邊界（規則）：>+50% 強力買進、>+25% 買進、≥−25% 中立、≥−50% 放空、其餘強力放空。"""
    return "強力買進" if up > 0.5 else "買進" if up > 0.25 else "中立" if up >= -0.25 else "放空" if up >= -0.5 else "強力放空"


RCOL = {"強力買進": "#008a17", "買進": "#00b894", "中立": "#9aa0a6", "放空": "#f47230", "強力放空": "#ec4647"}


def judge(cond, msg):
    """手寫句子的前提。成立就照寫；不成立時預設直接停（不能印出和數字相反的話），
    STOCK_LENIENT=1（batch_reissue.py 出草稿時）改為記一行「需改寫」，該頁在改好之前不能 --apply。"""
    if cond:
        return
    if os.environ.get("STOCK_LENIENT") != "1":
        raise AssertionError(msg)
    print("需改寫：" + str(msg).replace("\n", " "), file=sys.stderr)


def len_check(banner, obs):
    """頁首與重點觀察的篇幅：200／750 字是寫作目標，超過只提醒（換價或換模型時數字多一兩位就會超過）；240／850 字才停。"""
    a, b = textlen(banner), sum(textlen(x) for x in obs)
    assert len(obs) <= 5 and a <= 240 and b <= 850, (len(obs), a, b)
    if a > 200 or b > 750:
        print(f"篇幅提醒：頁首 {a} 字、重點觀察 {b} 字", file=sys.stderr)


def spct(v, d=1):
    """帶正負號的百分比。"""
    s = pct(abs(v), d)
    return ("+" if v > 0 else "−" if v < 0 else "") + s


def tornado(items, unit="%", lo_name="低案", hi_name="高案"):
    """龍捲風圖。items: [(名稱, 低案相對基準 或 None, 高案相對基準 或 None)]（小數）。"""
    W, MT = lib.W, lib.MT
    n = len(items)
    rowh = 30
    h = MT + n * rowh + 50
    ml = 300
    import re as _re
    vals = [x * 100 for _, a, b in items for x in (a, b) if x is not None] + [0]
    lo, hi = min(vals), max(vals)
    ticks = lib.nice_ticks(lo, hi, 6)
    x0, x1 = ticks[0], ticks[-1]
    xmap = lambda v: ml + 150 + (W - ml - 300) * (v - x0) / (x1 - x0)
    o = [f'<svg viewBox="0 0 {W} {h}" role="img">']
    for t in ticks:
        o.append(f'<line x1="{xmap(t):.1f}" x2="{xmap(t):.1f}" y1="{MT}" y2="{MT + n * rowh}" class="grid{" zero" if t == 0 else ""}"/>')
        o.append(f'<text x="{xmap(t):.1f}" y="{MT + n * rowh + 16}" class="tick" text-anchor="middle">{t:+,.10g}</text>')
    o.append(f'<text x="{W - 60}" y="{MT + n * rowh + 38}" class="unit" text-anchor="end">單位：加權目標價相對基準的變動（{esc(unit)}）</text>')
    o.append(f'<rect x="{ml}" y="{MT - 22}" width="10" height="10" rx="2" fill="{C[0]}"/><text x="{ml + 15}" y="{MT - 13}" class="lab">{esc(lo_name)}</text>')
    o.append(f'<rect x="{ml + 80}" y="{MT - 22}" width="10" height="10" rx="2" fill="{C[1]}"/><text x="{ml + 95}" y="{MT - 13}" class="lab">{esc(hi_name)}</text>')
    for i, (nm, a, b) in enumerate(items):
        y = MT + i * rowh + 5
        short = _re.sub(r"（[^）]*）", "", nm) if len(nm) > 24 else nm
        for k, v2 in (("ERP", "股權風險溢酬"), ("RONIC＝WACC", "新投資報酬率＝折現率"), ("WACC", "折現率"), ("永續成長率 g", "永續成長率"), ("FCFF ×（1＋g）", "最後一年自由現金流 ×（1＋成長率）"), ("GPU 模組售價：", "模組售價：")):
            short = short.replace(k, v2)
        o.append(f'<text x="{ml - 8}" y="{y + 14}" class="lab" text-anchor="end" data-tip="{esc(nm)}">{esc(short)}</text>')
        both = [(v, col, lab) for v, col, lab in ((a, C[0], lo_name), (b, C[1], hi_name)) if v is not None]
        both.sort(key=lambda t: -abs(t[0]))          # 先畫長的，短的疊在上面
        for v, col, lab in both:
            xa, xb = sorted((xmap(0), xmap(v * 100)))
            o.append(f'<rect x="{xa:.1f}" y="{y}" width="{max(xb - xa, 1):.1f}" height="{rowh - 10}" rx="2" fill="{col}" data-tip="{esc(f"{nm}｜{lab}｜{spct(v)}")}"/>')
        same = len(both) == 2 and both[0][0] * both[1][0] > 0
        if same:                                      # 兩案同方向：合併成一個標籤，寫在長條外側
            v = both[0][0]
            txt = f"{lo_name} {spct(a)}／{hi_name} {spct(b)}"
            if v >= 0:
                o.append(f'<text x="{xmap(v * 100) + 5:.1f}" y="{y + 14}" class="val">{txt}</text>')
            else:
                o.append(f'<text x="{xmap(v * 100) - 5:.1f}" y="{y + 14}" class="val" text-anchor="end">{txt}</text>')
        else:
            for v, col, lab in both:
                if v >= 0:
                    o.append(f'<text x="{xmap(v * 100) + 5:.1f}" y="{y + 14}" class="val">{spct(v)}</text>')
                else:
                    o.append(f'<text x="{xmap(v * 100) - 5:.1f}" y="{y + 14}" class="val" text-anchor="end">{spct(v)}</text>')
    o.append("</svg>")
    return "\n".join(o)


CSS2 = """
.banner{background:#fff;border:1px solid var(--line);border-left:6px solid VARCOL;border-radius:10px;padding:14px 18px;margin:12px 0}
.banner .rt{display:inline-block;color:#fff;background:VARCOL;border-radius:6px;padding:2px 12px;font-weight:650;font-size:18px;margin-right:8px}
.banner p{margin:8px 0 0;font-size:16.5px}
h2.sec{font-size:23px;margin:34px 0 4px;padding-top:10px;border-top:2px solid var(--accent);color:var(--accent)}
p.secn{margin:0 0 6px;color:var(--ink2);font-size:14.5px}
.card h2{font-size:19px}
.box{background:#fff;border:1px solid var(--line);border-radius:12px;padding:12px 18px;margin:12px 0}
.box h3{margin:0 0 6px;font-size:17px}.box ul,.box ol{margin:0;padding-left:22px}.box li{margin:5px 0}
.pend{border-left:5px solid #f2a600}
details.fd{border-top:none;margin-top:4px;padding-top:0}details.fd>summary{color:var(--accent);font-size:14.5px}
"""


def fold(html_s, label="展開明細表"):
    """明細預設收合（Andy 2026-12-16：先抓重點，完整數據想看再點開）。"""
    return f'<details class="fd"><summary>{esc(label)}</summary>{html_s}</details>'


OPEN_TABLES = {"t1", "t6"}          # 命題表、標準損益表維持展開


def tcard(cid, kind, title, takeaway, body, how, src):
    """表卡：重點句照常顯示，表格預設收合（OPEN_TABLES 除外）。"""
    return card(cid, kind, title, takeaway, body if cid in OPEN_TABLES else fold(body), how, src)


def box(title, items, cls="", ordered=False):
    t = "ol" if ordered else "ul"
    return f'<div class="box {cls}"><h3>{esc(title)}</h3><{t}>' + "".join(f"<li>{x}</li>" for x in items) + f"</{t}></div>"


def sec(sid, title, note=""):
    return f'<h2 class="sec" id="{sid}">{esc(title)}</h2>' + (f'<p class="secn">{note}</p>' if note else "")


_MK = {"nand": "NAND 市場模型", "memory": "記憶體市場模型", "equipment": "設備市場模型", "network": "網通市場模型"}
PLAIN = [   # 出頁時統一換成白話；活頁簿原文與各產生程式都不必改
    (r"(\S{0,4}讀數|敏感度與情境|敏感度|情境)快照狀態 ?(<b>)?CURRENT(?:／CURRENT)?(</b>)?(?:（＝與現行輸入一致）)?", r"\1試算\2和現行模型一致\3"),
    (r"另一側讀數快照狀態 ?(<b>)?不適用(</b>)?", r"\1沒有另一側讀數\2"),
    (r"狀態 (<b>)?CURRENT(</b>)?", r"試算\1和現行模型一致\2"),
    (r"CURRENT／CURRENT", "都和現行模型一致"),
    (r"(?<![A-Za-z_])CURRENT(?![A-Za-z_])", "和現行模型一致"),
    (r"預設：一併交方法與規格線檢查。", ""),
    (r"兩種(?:估值)?方法一致([：。])", r"單看任一種估值方法，評等都一樣\1"),
    (r"閉式公式|閉式換算", "公式計算"),
    (r"markets/prices/closes_latest\.csv", "每週收盤價檔"),
    (r"(?:siliconomics/data/)?baseline_status\.json", "上游現行基準檔"),
    (r"markets/(nand|memory|equipment|network) ?(?![\w/])", lambda m: _MK[m[1]] + (" " if m[0].endswith(" ") else "")),
    (r"資料：(?:[\w.-]+/)+(?=[^/<>（]+\.xlsx)", "資料："),   # 檔名含空格者
    (r"取 in\.csv ", "取輸入表的"),
    (r"對照：FY2027 起每顆＝市場層 pa_amd(?:（k_rec 只解釋 2026 售價）)?", "對照：2027 會計年度起每顆售價直接用市場模型的 AMD 每顆價格"),
    (r"(?<![\w:/.%=\"'-])(?:[\w.-]+/)+([\w.-]+\.(?:xlsx|json|csv|md))", r"\1"),   # 檔案路徑只留檔名（網址不動）
]


def plain(t):
    for a, b in PLAIN:
        t = re.sub(a, b, t)
    return t


def page(title, sub, rate, banner, tiles, obs, navs, body, foot):
    col = RCOL[rate]
    tl = "".join(f'<div class="tile"><div class="k">{esc(k)}</div><div class="v">{v} <span class="u">{esc(u)}</span></div><div class="n">{esc(n)}</div></div>' for k, v, u, n in tiles)
    nv = "".join(f'<a href="#{cid}">{esc(t)}</a>' for cid, t in navs)
    ob = "".join(f"<li>{x}</li>" for x in obs)
    return plain(f'''<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)}</title><style>{lib.CSS}{CSS2.replace("VARCOL", col)}</style></head><body><div class="wrap">
<header><h1>{esc(title)}</h1><p class="sub">{sub}</p></header>
<div class="banner"><span class="rt">{esc(rate)}</span>{banner}</div>
<div class="tiles">{tl}</div>
<div class="lead"><h3>重點觀察</h3><ol>{ob}</ol></div>
<nav>{nv}</nav>
{body}
<footer>{foot}</footer></div><div id="tip"></div><script>{lib.JS}</script></body></html>''')


def textlen(html_s):
    import re
    return len(re.sub(r"<[^>]+>", "", html_s))
