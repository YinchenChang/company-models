"""每 GW 產出帳（v0.4）：讀 anthropic/textdb 的輸入、算式、結果，產生給人讀的 HTML。

用法：
    TOKENOMICS_DIR=<Tokenomics clone> python3 tools/textdb_ledger_html.py [--out docs/reports/20261212_每GW產出帳_v0.4.html]

本程式只呈現：數值一律取自結果表 data/results/ledger.csv；「敏感度」一節由 Tokenomics 計算器
（calc.Model.compute(overrides)）以輸入表的 low／high 值重算，計算器不可用時略過該節。
程式內不寫任何價格、規格、效率或比例參數。
「改前、改後」一節的改前值取自 textdb/archive/v0.3/（v0.3 的結果表與引擎輸入表原樣存檔），
帶 data-oname／data-okey／data-ov，測試據此核對改前值等於存檔。

章節順序與表頭是兩家（Anthropic、OpenAI）共用的樣板：
0 結論先講 → 1 六格總表 → 2–7 六格 → 8 對照與診斷（a 缺口拆解、b 每 GW、c 公司揭露的 token、d 必須成立什麼）
→ 9 與現行個股模型逐列對照 → 10 敏感度 → 11 缺資料。
總表等處的數字帶 data-name／data-key／data-v，測試據此核對 HTML 數字等於結果表。
"""
import argparse
import csv
import html
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.path.join(HERE, "..", "textdb"))
DATA = os.path.join(ROOT, "data")
DEFAULT_OUT = os.path.normpath(os.path.join(HERE, "..", "docs", "reports", "20261212_每GW產出帳_v0.4.html"))
INPUT_FILES = ["ledger.csv", "ledger_fleet.csv", "tokenomics_engine.csv"]
FIXED = {"name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh", "source2", "label_zh", "tag_note"}
Y = "y2026"
CASES = ("low", "base", "high")


def read(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


DIMS = read(os.path.join(DATA, "dims.csv"))
LABEL = {(r["dim"], r["key"]): r["label_zh"] for r in DIMS}
KEYS = {}
for r in sorted(DIMS, key=lambda r: float(r["order"])):
    KEYS.setdefault(r["dim"], []).append(r["key"])
DIM_ORDER = []
for r in DIMS:
    if r["dim"] not in DIM_ORDER:
        DIM_ORDER.append(r["dim"])

INP = {}
for fn in INPUT_FILES:
    for r in read(os.path.join(DATA, "inputs", fn)):
        r["_dims"] = {c: r[c] for c in r if c not in FIXED and (r[c] or "").strip()}
        INP.setdefault(r["name"], []).append(r)
FORM = {r["name"]: r for r in read(os.path.join(DATA, "formulas", "ledger.csv"))}
RES = {}
for r in read(os.path.join(DATA, "results", "ledger.csv")):
    key = frozenset((c, r[c]) for c in r if c not in ("name", "value", "unit") and r[c])
    RES.setdefault(r["name"], {})[key] = (r["value"], r["unit"])


ARCH = os.path.join(ROOT, "archive", "v0.3")
OLD = {}
for r in read(os.path.join(ARCH, "results_ledger.csv")):
    key = frozenset((c, r[c]) for c in r if c not in ("name", "value", "unit") and r[c])
    OLD.setdefault(r["name"], {})[key] = r["value"]
OLD_ENG = {}
for r in read(os.path.join(ARCH, "inputs_tokenomics_engine.csv")):
    OLD_ENG[(r["chip"], r["level"], r["ecase"])] = r["value"]


def res(name, **kw):
    v, _ = RES[name][frozenset(kw.items())]
    try:
        return float(v)
    except ValueError:
        return v


def inp(name, **kw):
    for r in INP[name]:
        if r["_dims"] == kw:
            return r
    raise KeyError((name, kw))


def fv(name, **kw):
    return float(inp(name, **kw)["value"])


def e(x):
    return html.escape(str(x))


def fnum(v, nd=3):
    if isinstance(v, str):
        return v
    if abs(v) >= 1000:
        return f"{v:,.0f}"
    return f"{v:,.{nd}f}"


def tok_t(m_tok):
    return m_tok if isinstance(m_tok, str) else f"{m_tok / 1e6:,.0f} 兆 token"


def usd_b(m):
    t = f"{abs(m) / 1000:,.1f} 十億美元"
    return ("−" + t) if m < 0 else t


def times(v):
    return f"{v:.2f} 倍"


def cell(name, fmt, **kw):
    """一個帶核對屬性的數字。"""
    v, _ = RES[name][frozenset(kw.items())]
    key = ";".join(f"{d}={kw[d]}" for d in DIM_ORDER if d in kw)
    try:
        shown = fmt(float(v))
    except ValueError:
        shown = v
    return f'<span data-name="{e(name)}" data-key="{e(key)}" data-v="{e(v)}">{e(shown)}</span>'


def ocell(name, fmt, **kw):
    """改前（v0.3 存檔）的一個數字。"""
    v = OLD[name][frozenset(kw.items())]
    key = ";".join(f"{d}={kw[d]}" for d in DIM_ORDER if d in kw)
    try:
        shown = fmt(float(v))
    except ValueError:
        shown = v
    return f'<span data-oname="{e(name)}" data-okey="{e(key)}" data-ov="{e(v)}">{e(shown)}</span>'


def ochg(name, **kw):
    """改後相對改前的變動百分比（兩者都取結果表與存檔）。"""
    a = float(OLD[name][frozenset(kw.items())])
    b = res(name, **kw)
    return "不變" if a == b else f"{(b / a - 1) * 100:+.1f}%"


def eng_cell(chip, level, ecase, old=False):
    """引擎輸入（每 GW 一年，萬兆 token）；old＝True 取 v0.3 存檔。"""
    if old:
        v = OLD_ENG[(chip, level, ecase)]
        attr = f'data-oeng="{e(chip)};{e(level)};{e(ecase)}" data-ov="{e(v)}"'
    else:
        v = inp("tok_gw_year", chip=chip, level=level, ecase=ecase)["value"]
        attr = f'data-eng="{e(chip)};{e(level)};{e(ecase)}" data-v="{e(v)}"'
    return f"<span {attr}>{float(v) / 1e10:.2f}</span>"


def has_ec(name):
    return "ecase" in FORM[name]["dims"]


def ctr(name, fmt):
    kw = dict(year=Y, case="base")
    if has_ec(name):
        kw["ecase"] = "base"
    return cell(name, fmt, **kw)


def rng(name, fmt, which):
    """which＝comb（兩者同向）／fleet（機隊情境，引擎中心）／engine（引擎情境，機隊基準）"""
    ec = has_ec(name)
    if which == "engine" and not ec:
        return "—"
    out = []
    for side in ("low", "high"):
        kw = dict(year=Y)
        if which == "comb":
            kw["case"] = side
            if ec:
                kw["ecase"] = side
        elif which == "fleet":
            kw["case"] = side
            if ec:
                kw["ecase"] = "base"
        else:
            kw["case"] = "base"
            kw["ecase"] = side
        out.append(cell(name, fmt, **kw))
    return "–".join(out)


def three(name, fmt):
    return f"<b>{ctr(name, fmt)}</b>（{rng(name, fmt, 'comb')}）"


def refs(expr):
    return [n for n in set(re.findall(r"\b[a-z][a-z0-9_]*\b", expr)) if n in INP or n in FORM]


def formula_box(name):
    f = FORM[name]
    ins = []
    for n in sorted(refs(f["expr"])):
        if n in INP:
            tags = sorted({r["tag"] for r in INP[n]})
            ins.append(f"<code>{e(n)}</code>（{e('、'.join(tags))}）")
        else:
            ins.append(f"<code>{e(n)}</code>（算式）")
    return (f'<div class="f"><b>{e(name)}</b>＝<code>{e(f["expr"])}</code><br>'
            f'<span class="n">{e(f["note_zh"])}</span>'
            + (f'<br>用到：{"；".join(ins)}' if ins else "") + "</div>")


def input_row(r):
    rg = f"{r['low']}–{r['high']}" if (r["low"] or r["high"]) else "—"
    dims = "、".join(LABEL.get((d, k), k) for d, k in r["_dims"].items())
    return (f"<tr><td><code>{e(r['name'])}</code></td><td>{e(dims)}</td><td class='r'>{e(r['value'])}</td>"
            f"<td>{e(r['unit'])}</td><td><span class='tag'>{e(r['tag'])}</span></td><td>{e(rg)}</td>"
            f"<td class='s'>{e(r['source'])}<br><span class='n'>{e(r['note_zh'])}</span></td></tr>")


TH = "<tr><th>名稱</th><th>格</th><th>值</th><th>單位</th><th>性質</th><th>區間</th><th>來源與說明</th></tr>"


# ------------------------------------------------------------------ 敏感度（計算器）
def sensitivity():
    tk = os.environ.get("TOKENOMICS_DIR")
    if tk and tk not in sys.path:
        sys.path.insert(0, tk)
    try:
        from calc.model import load
    except ImportError:
        return None
    m = load("ledger", ROOT)
    order = m.dim_order()
    rk = tuple({"year": Y, "case": "base", "ecase": "base"}[d] for d in order if d in ("year", "case", "ecase"))

    def run(ov):
        return m.compute(ov)["revenue_list_basis"][rk]

    base = run({})
    rows = []

    def scalar(name, label):
        r = INP[name][0]
        for side in ("low", "high"):
            rows.append((label, f"{side}＝{r[side]}", run({name: {(): float(r[side])}})))

    scalar("h_peak_reserve", "尖峰預留餘裕 h_peak_reserve")
    scalar("a_load_ratio", "時間平均負載比 a_load_ratio")
    scalar("cache_hit", "快取命中率 cache_hit（只改單價；引擎每 GW 產出沒有隨命中率重算）")
    scalar("internal_share", "內部使用占比 internal_share")
    scalar("idle_share", "閒置與預留占比 idle_share")
    for side in ("low", "high"):
        v = float(inp("amzn_trn3_share", ecase="base")[side])
        rows.append(("Amazon 擴大協議的 Trainium3 占比 amzn_trn3_share", f"{side}＝{v:g}", run({"amzn_trn3_share": {("base",): v}})))
    for lv, label in (("L1", "偏高階：一級取 high，其餘均分"), ("L4", "偏低階：四級取 high，其餘均分")):
        hi = float(inp("level_mix", level=lv)["high"])
        rest = (1 - hi) / (len(KEYS["level"]) - 1)
        rows.append(("等級組合 level_mix", label, run({"level_mix": {(k,): (hi if k == lv else rest) for k in KEYS["level"]}})))
    return base, rows


# ------------------------------------------------------------------ 頁面
def top2():
    gs = [g for g in KEYS["cmpgrp"] if g != "total"]
    gs.sort(key=lambda g: -abs(res("cmp_diff_gw", cmpgrp=g, year=Y, case="base")))
    return "與".join(f"{LABEL[('cmpgrp', g)]}（{fnum(res('cmp_diff_gw', cmpgrp=g, year=Y, case='base'))} GW）" for g in gs[:2])


def build(out):
    S = []
    a = S.append
    B = dict(year=Y, case="base", ecase="base")
    a("<h1>Anthropic 每 GW 產出帳 v0.4（2026 年）</h1>")
    a("<p class='n'>由下而上：每種晶片有多少 GW → 用途分配 → 理想產出 → 理論產出 → 實際產出 → 乘牌價得供給面營收。"
      "資料：<code>anthropic/textdb/</code>。v0.4：引擎產出更新到 Tokenomics master d959427（Trainium3 與 Trainium2「借 GB300」的借用效率改按 8 位元等價基準），其他輸入不變；另補三處文字說明。引擎產出取 Tokenomics 校準台後的結果（含 low／high），"
      "所以每一格都有兩種區間——<b>機隊情境</b>（站點 GW 的低、中、高）與<b>引擎產出情境</b>（每 GW 產出的低、中心、高）；"
      "「合併」＝兩者同向的端點（低×低、高×高）。這些區間是把列出的輸入同向推到端點，不是機率區間。</p>")

    # 0 結論
    a("<h2>0　結論先講</h2><ol>")
    a("<li><b>本版只因 Tokenomics 改值而變。</b>Tokenomics 把 Trainium3、以及 Trainium2 兩個借用值中「借 GB300」那一個的借用效率，"
      "改按 8 位元等價基準（乘 1.370；Tokenomics 工作單 <code>docs/workorders/20261212_改值_非NVIDIA借用效率8位元基準.md</code>，已決定採用）。"
      "NVIDIA 四顆與 TPU v7 不變；本帳的機隊、用途占比、牌價、h、a 也都沒改。"
      f"結果：牌價口徑供給面營收由 {ocell('revenue_list_basis', usd_b, **B)} 升到 <b>{ctr('revenue_list_basis', usd_b)}</b>"
      f"（{ochg('revenue_list_basis', **B)}），申報 ÷ 供給面由 {ocell('ratio_reported_to_list', times, **B)} 降到 <b>{ctr('ratio_reported_to_list', times)}</b>；"
      "方向是缺口變小。合併端點（機隊低×引擎低、機隊高×引擎高）不變：引擎低情境下本帳用到的 Trainium 都是 Trainium2 低端（沒變），"
      "引擎高情境下都是 Trainium3 與 Trainium2 的高端（沒變）。改前改後全表見 0a。</li>")
    a(f"<li><b>2026 年平均機隊（IT）{ctr('gw_total', fnum)} GW</b>（{rng('gw_total', fnum, 'fleet')}），只含有實體依據的站點；"
      f"現行個股模型 {fnum(res('cmp_model_gw', cmpgrp='total'))} GW，差最多的是{top2()}。</li>")
    a(f"<li>Trainium2、TPU v7、Trainium3 都接上引擎，<b>{fnum(res('gw_modeled_share', year=Y, case='base') * 100, 0)}% 的 GW 算得出產出</b>；"
      "只剩 Trainium2 的一級（Fable 5.2）達不到首 token 時間，記為缺。</li>")
    a(f"<li>付費服務一年實際產出 {three('actual_tok_paid_total', tok_t)}；牌價口徑供給面營收 <b>{three('revenue_list_basis', usd_b)}</b>。</li>")
    a(f"<li>乘 9/12 對照招股書前九個月營收 {usd_b(fv('revenue_9m'))}：申報是供給面的 {three('ratio_reported_to_list', times)}。"
      "中心值下，<b>沒有任何一個輸入單獨推到它的區間端點能讓供給面等於申報營收</b>（見 8(d)）；"
      "要合併端點（機隊高×引擎高）才追得上。用全年平均 GW 乘 9/12 會高估前九個月供給面（機隊年內成長），所以實際缺口比這裡更大。"
      f"另一個可能是付費服務的 <b>GW 占比</b>遠高於費用占比 {res('paid_bound'):.3f}（須約 {res('need_paid_share', **B):.2f}）："
      "0.256 是費用占比，若付費服務用的是每 GW 費用較低的容量，GW 占比就會高於它；目前沒有證據支持或排除。</li>")
    a("<li>區間最寬的是引擎產出（H100、TPU v7 的每 GW 產出 low–high 相差數倍），其次是機隊 GW；"
      "缺口不能用單一假設解釋，可能是多項同時偏保守，也可能有沒登錄的容量（見 8(a)）。</li>"
      "<li>牌價是 2026-12 現行官方定價；一級 Fable 5.2（2026-11-09 發布）與二級 Opus 5.5（2026-09-22 發布）在前九個月大部分時間尚未上市，"
      "前九個月實際賣出的是前代模型、用當時的牌價。這項近似的方向未查證（見第 7 節）。</li></ol>")
    # 0a 改前改後
    a("<h3>0a　改前（v0.3）→ 改後（v0.4）</h3>"
      "<p class='n'>2026 年；GW 為 IT 口徑；金額為全年、牌價口徑（另註者除外）。括號內是合併端點（機隊低×引擎低到機隊高×引擎高）。"
      "改前值取自 <code>anthropic/textdb/archive/v0.3/</code> 的原樣存檔。</p>"
      "<table><tr><th>項目</th><th>兩邊基準</th><th>v0.3</th><th>v0.4</th><th>變動</th></tr>")
    ub0 = lambda v: f"{v / 1000:,.1f} 十億美元"
    f2 = lambda v: f"{v:.2f}"
    f3 = lambda v: f"{v:.3f}"
    L, H = dict(year=Y, case="low", ecase="low"), dict(year=Y, case="high", ecase="high")
    FL, FH = dict(year=Y, case="low", ecase="base"), dict(year=Y, case="high", ecase="base")
    EL, EH = dict(year=Y, case="base", ecase="low"), dict(year=Y, case="base", ecase="high")
    def orow(label, basis, name, fmt, kw, rngs=()):
        o = ocell(name, fmt, **kw)
        n = cell(name, fmt, **kw)
        if rngs:
            o += "（" + "–".join(ocell(name, fmt, **k) for k in rngs) + "）"
            n += "（" + "–".join(cell(name, fmt, **k) for k in rngs) + "）"
        a(f"<tr><td>{label}</td><td class='s'>{basis}</td><td class='r'>{o}</td><td class='r'><b>{n}</b></td><td class='r'>{ochg(name, **kw)}</td></tr>")
    G = dict(year=Y, case="base")
    pb = f"{res('paid_bound'):.3f}"
    ar0, hr0 = INP["a_load_ratio"][0], INP["h_peak_reserve"][0]
    gwh = fnum(res("gw_total", year=Y, case="high"))
    full_need = usd_b(fv("revenue_9m") * 12 / fv("period_months"))
    orow("機隊 GW（IT）", "2026 年平均", "gw_total", fnum, G, (dict(year=Y, case="low"), dict(year=Y, case="high")))
    orow("供給面營收（中心；合併端點）", "全年；付費服務 GW × 實際產出 × 牌價", "revenue_list_basis", usd_b, B, (L, H))
    orow("供給面營收（機隊情境，引擎中心）", "同上", "revenue_list_basis", usd_b, FL, ())
    orow("　〃", "機隊高", "revenue_list_basis", usd_b, FH, ())
    orow("供給面營收（引擎情境，機隊基準）", "引擎低", "revenue_list_basis", usd_b, EL, ())
    orow("　〃", "引擎高", "revenue_list_basis", usd_b, EH, ())
    orow("付費服務實際 token／年", "全年", "actual_tok_paid_total", tok_t, B, (L, H))
    orow("申報 ÷ 供給面（倍）", "分子＝招股書前九個月實績營收（Verified）；分母＝全年供給面 × 9/12", "ratio_reported_to_list", f2, B, (L, H))
    orow("前九個月缺口", "前九個月申報 − 全年供給面 × 9/12；負值＝供給面高於申報", "gap_9m", usd_b, B, (L, H))
    orow("須成立：付費服務占比", f"其他輸入維持中心值；費用占比上限 {pb}，GW 占比沒有上限", "need_paid_share", f3, B)
    orow("須成立：引擎每 GW 產出倍數", "相對引擎中心值", "need_mult", f2, B)
    orow("引擎高端能到的倍數", "引擎高情境 ÷ 引擎中心（機隊基準）", "engine_high_mult", f2, B)
    orow("須成立：負載比 a", f"範圍 {ar0['low']}–{ar0['high']}", "need_a", f3, B)
    orow("須成立：尖峰預留 h", f"範圍 {hr0['low']}–{hr0['high']}；負值＝不可能", "need_h", f3, B)
    orow("須成立：機隊 GW", f"全部晶片同比例；機隊高 {gwh}", "need_gw_total", fnum, B)
    orow("全部付費 token 都是二級時的營收", f"全年；須前九個月 ≥ 申報 {usd_b(fv('revenue_9m'))}（即全年 ≥ {full_need}）", "rev_best_level", usd_b, B)
    orow("不服務一級的付費 GW", "Trainium2 GW ＋ Amazon 擴大 ×（1 − Trainium3 占比），× 付費占比；括號＝機隊基準下引擎低（未分部分全算 Trainium2）–引擎高（全算 Trainium3），不是合併端點", "gw_l1_missing", fnum, B, (EL, EH))
    orow("每 GW 一年：申報營收", "前九個月 ÷（全機隊全年平均 GW × 9/12）", "revenue_per_gw_year", ub0, G)
    orow("每 GW 一年：算力與基礎設施費用", "同上", "compute_exp_per_gw_year", ub0, G)
    orow("每 GW 一年：供給面營收", "全年 ÷ 有產出模型的 GW（＝全機隊）", "list_rev_per_gw_year", ub0, B, (L, H))
    orow("每付費服務 GW 一年：供給面營收", f"全年 ÷（有產出模型的 GW × 付費占比 {pb}）", "paid_rev_per_paid_gw_list", ub0, B, (L, H))
    orow("付費 token 平均單價（美元／百萬 token）", "供給面營收 ÷ 付費實際 token", "avg_price_paid", f2, B)
    a("</table>")
    a("<p class='n'>引擎輸入（每 GW（IT）一年、100% 利用率，萬兆 token＝10 的 16 次方 token）：</p>"
      "<table><tr><th>晶片</th><th>等級</th><th>v0.3 中心（low–high）</th><th>v0.4 中心（low–high）</th></tr>")
    for c in ("Trn3", "Trn2"):
        for lv in KEYS["level"]:
            if fv("tok_ok", chip=c, level=lv) > 0:
                o = f"{eng_cell(c, lv, 'base', True)}（{eng_cell(c, lv, 'low', True)}–{eng_cell(c, lv, 'high', True)}）"
                n = f"<b>{eng_cell(c, lv, 'base')}</b>（{eng_cell(c, lv, 'low')}–{eng_cell(c, lv, 'high')}）"
            else:
                o = f"達不到首 token 時間（只有 high 情境上緣 {eng_cell(c, lv, 'high', True)}）"
                n = f"達不到首 token 時間（只有 high 情境上緣 {eng_cell(c, lv, 'high')}）"
            a(f"<tr><td>{e(LABEL[('chip', c)])}</td><td>{e(LABEL[('level', lv)])}</td><td class='r'>{o}</td><td class='r'>{n}</td></tr>")
    rmw = fnum(fv("site_it_mw", site="rainier", year=Y, case="base") / 1000)
    a(f"</table><p class='n'>本帳只有兩處用到 Trainium：Rainier（Trainium2，{rmw} GW）與 Amazon 擴大協議（Trainium2／3 未分，中心情境一半算 Trainium3）。"
      "Trainium2 的一級三個情境都記缺（不變），所以它的 high 上緣變動不影響本帳。</p>")
    a("<h3>與另一家（OpenAI 每 GW 產出帳）並列時要注意</h3>"
      f"<p>本帳的「申報 ÷ 供給面 {res('ratio_reported_to_list', **B):.2f} 倍」與 OpenAI 那份的倍數<b>不宜直接並列比大小</b>，原因四點：</p><ol>"
      "<li><b>近似方向相反</b>：本帳是前九個月實績 對 全年平均機隊 × 9/12，機隊年內成長，這樣會高估供給面、缺口偏小；"
      "OpenAI 那份的主表是 9 月底與 11 月底的時點年化值 對 全年平均機隊，會低估該時點的供給面、缺口偏大（OpenAI v0.3 另列同時點對照）。</li>"
      "<li><b>申報數字的性質不同</b>：本帳是招股書（Verified）；OpenAI 是媒體轉述（Interested-party，兩種說法彼此衝突）。</li>"
      "<li><b>付費占比的性質不同</b>：本帳把招股書費用占比的上限 0.256 直接當作付費服務的 GW 占比（Derived；費用占比不等於 GW 占比，GW 占比沒有上限）；OpenAI 是假設的中心值（Assumed）。</li>"
      "<li><b>引擎低端的含義不同</b>：本帳的 TPU v7、Trainium 有實際的低端；OpenAI 的引擎低端只動 H100（GB200、GB300 的 low 等於中心）。</li></ol>"
      "<p class='n'>同名不同口徑的名稱：<code>revenue_per_gw_year</code>、<code>compute_exp_per_gw_year</code>、<code>need_mult</code>、"
      "<code>ratio_reported_to_list</code>、<code>use_share[serve_paid]</code>、<code>list_rev_per_gw_year</code>"
      "（分母是有產出模型的 GW：本帳占全機隊 100%，OpenAI 占 84%），各家口徑寫在算式表與名稱清單的說明欄。"
      "<b>OpenAI 帳不受本次改值影響</b>：它的 36 列引擎值全部是 NVIDIA（H100、GB200、GB300），沒有用到 Trainium、TPU 或其他非 NVIDIA 的值，"
      "在 Tokenomics d959427 逐格相同。</p>")

    # 1 總表
    a("<h2>1　六格總表（2026 年）</h2><table><tr><th>格</th><th>項目</th><th>中心值</th><th>合併 low–high</th>"
      "<th>機隊情境 low–high（引擎中心）</th><th>引擎情境 low–high（機隊基準）</th></tr>")
    rows = [("1 晶片與 GW", "機隊合計 GW", "gw_total", fnum),
            ("2 用途分配", "付費服務 GW", None, None),
            ("3 理想產出", "付費服務理想 token／年", "ideal_tok_paid_total", tok_t),
            ("4 理論產出", "付費服務理論 token／年", "theory_tok_paid_total", tok_t),
            ("5 實際產出", "付費服務實際 token／年", "actual_tok_paid_total", tok_t),
            ("6 營收", "牌價口徑供給面營收／年", "revenue_list_basis", usd_b),
            ("診斷", "申報 ÷ 供給面（前九個月）", "ratio_reported_to_list", times)]
    for g, lab, n, fmt in rows:
        if n is None:
            c = lambda cs: cell("gw_use_total", fnum, year=Y, case=cs, use="serve_paid")
            a(f"<tr><td>{g}</td><td>{lab}</td><td class='r'><b>{c('base')}</b></td><td class='r'>{c('low')}–{c('high')}</td>"
              f"<td class='r'>{c('low')}–{c('high')}</td><td class='r'>—</td></tr>")
            continue
        a(f"<tr><td>{g}</td><td>{lab}</td><td class='r'><b>{ctr(n, fmt)}</b></td><td class='r'>{rng(n, fmt, 'comb')}</td>"
          f"<td class='r'>{rng(n, fmt, 'fleet')}</td><td class='r'>{rng(n, fmt, 'engine')}</td></tr>")
    a("</table><p class='n'>low–high 的來源：機隊情境＝P0-D（本研究對 Anthropic 機隊由下而上盤點的證據筆記，<code>anthropic/docs/evidence/20261212_第0階段_P0-D/README.md</code>）表二各站點 2026 平均區間的低、中、高；"
      "引擎情境＝Tokenomics perf_cases（NVIDIA）與 perf_nonnv_cases（TPU v7、Trainium2／3）的 low 情境下緣、high 情境上緣，"
      "Amazon 擴大協議在引擎低全算 Trainium2、引擎高全算 Trainium3。用途占比、h、a、牌價等不隨情境變，影響見第 10 節。</p>")

    # 2 第 1 格
    a("<h2>2　第 1 格　晶片與 GW</h2><table><tr><th>晶片</th><th>低</th><th>基準</th><th>高</th><th>產出模型</th></tr>")
    for c in KEYS["chip"]:
        has = fv("has_output_model", chip=c) > 0
        a(f"<tr><td>{e(LABEL[('chip', c)])}</td>" + "".join(
            f"<td class='r'>{cell('gw', fnum, year=Y, case=cs, chip=c)}</td>" for cs in CASES)
          + f"<td>{('有' + ('（一級缺：TTFT 不可達）' if c == 'Trn2' else '')) if has else '<b>缺產出模型</b>'}</td></tr>")
    a("<tr><td><b>合計</b></td>" + "".join(f"<td class='r'><b>{cell('gw_total', fnum, year=Y, case=cs)}</b></td>" for cs in CASES) + "<td></td></tr></table>")
    a(formula_box("fleet_it_mw") + formula_box("gw"))
    a("<h3>逐站點（IT MW，2026 年平均）</h3><table><tr><th>站點</th><th>晶片</th><th>低</th><th>基準</th><th>高</th><th>性質</th><th>來源與說明</th></tr>")
    for s in KEYS["site"]:
        rb = inp("site_it_mw", site=s, year=Y, case="base")
        chip = [c for c in KEYS["chip"] if fv("site_chip", site=s, chip=c) == 1][0]
        vals = "".join(f"<td class='r'>{e(inp('site_it_mw', site=s, year=Y, case=cs)['value'])}</td>" for cs in CASES)
        chip_txt = e(chip) + ("（＝Trainium2／3 未分）" if chip == "Trn23" else "")
        a(f"<tr><td>{e(LABEL[('site', s)])}</td><td>{chip_txt}</td>{vals}<td><span class='tag'>{e(rb['tag'])}</span></td>"
          f"<td class='s'>{e(rb['source'])}<br><span class='n'>{e(rb['note_zh'])}</span></td></tr>")
    a("</table><h3>已簽約、2026 年尚無實體（不進產出帳）</h3><table>" + TH)
    for r in INP["contracted_no_physical_gw"]:
        a(input_row(r))
    a("</table><p class='n'>揭露的上限或規劃值，上線年份各不相同，不加總。</p>")

    # 3 第 2 格
    a("<h2>3　第 2 格　用途分配</h2><table><tr><th>用途</th><th>占比</th><th>GW（基準）</th><th>性質</th></tr>")
    kind = {"serve_paid": "Derived（費用占比上限）", "serve_free": "Derived（費用占比上限）",
            "internal": "Assumed", "idle": "Assumed", "research": "餘數（1 − 其餘四項）"}
    for u in KEYS["use"]:
        a(f"<tr><td>{e(LABEL[('use', u)])}</td><td class='r'>{cell('use_share', lambda v: f'{v:.3f}', year=Y, use=u)}</td>"
          f"<td class='r'>{cell('gw_use_total', fnum, year=Y, case='base', use=u)}</td><td>{e(kind[u])}</td></tr>")
    a(f"<tr><td><b>合計</b></td><td class='r'><b>{res('use_share_sum', year=Y):.3f}</b></td><td></td>"
      f"<td>檢查：{'通過' if res('check_use_sum', year=Y) == 1 else '不通過'}</td></tr></table>")
    a("<p>付費與免費兩項是招股書前九個月的<b>費用占比</b>，不等於 GW 占比；免費一項假設通路費全歸功能別銷售行銷（原文未明說）。"
      "研究與內部使用同屬研發，拆不開；招股書只說內部用量按牌價計自 2026 年 4 月起每月超過人事費，沒有占比，所以內部使用另列 Assumed 區間，研究當餘數。"
      "招股書另說公司把算力當單一、可互換的池子動態調度（定性，沒有比例）。</p>")
    a(formula_box("paid_bound") + formula_box("free_bound") + formula_box("use_share"))

    # 4 第 3 格
    a("<h2>4　第 3 格　理想產出（服務 GW、100% 利用率）</h2>")
    a("<table><tr><th>晶片</th><th>等級</th><th>引擎低</th><th>引擎中心</th><th>引擎高</th><th>性質</th></tr>")
    for c in ("H100", "TPUv7", "Trn2", "Trn3"):
        for lv in KEYS["level"]:
            ok = fv("tok_ok", chip=c, level=lv) > 0
            vals = "".join(f"<td class='r'>{tok_t(fv('tok_gw_year', chip=c, level=lv, ecase=ec)) if ok else '缺（TTFT 不可達）'}</td>" for ec in CASES)
            a(f"<tr><td>{e(c)}</td><td>{e(LABEL[('level', lv)])}</td>{vals}<td>{e(inp('tok_gw_year', chip=c, level=lv, ecase='base')['tag'])}</td></tr>")
    a("</table><p class='n'>每 GW（IT）一年的總 token（輸入＋輸出），100% 利用率、參考任務。H100 取 Tokenomics perf（中心）與 perf_cases（low／high）；"
      "TPU v7、Trainium2、Trainium3 取 perf_nonnv 與 perf_nonnv_cases：<b>中心值只是讓下游能算的中心值，呈現以區間為主</b>。"
      "Trainium3 的中心值在 Tokenomics 022f992 改用甲法（借 GB300 校準）；d959427 起 Trainium3 與 Trainium2「借 GB300」一值的借用效率改按 8 位元等價基準（乘 1.370），""Trainium3 中心與 low 上升、high 不變，Trainium2 中心上升、low／high 不變（改前改後見 0a）。"
      "Trainium2 的一級在引擎中心與 low 情境為「達不到首 token 時間（TTFT 不可達）」，三個情境都記缺；"
      "Trainium2 的 GW 只服務二級到四級（等級占比在可達等級間重新歸一），所以它的每 GW token 看起來比會服務一級的晶片高——一級部分沒有轉給其他晶片。</p>")
    a("<table><tr><th>晶片</th><th>按組合每 GW 一年：引擎低</th><th>中心</th><th>高</th></tr>")
    for c in KEYS["chip"]:
        a(f"<tr><td>{e(LABEL[('chip', c)])}</td>" + "".join(f"<td class='r'>{cell('mix_tok_gw_year', tok_t, chip=c, ecase=ec)}</td>" for ec in CASES) + "</tr>")
    a("</table>")
    a(f"<p>付費服務理想產出 {three('ideal_tok_paid_total', tok_t)}；含免費 {three('ideal_tok_serve_total', tok_t)}。</p>")
    a(formula_box("lvl_share") + formula_box("tok_gw_lvl_chip") + formula_box("tok_gw_lvl") + formula_box("ideal_tok_paid"))
    a("<table>" + TH + "".join(input_row(r) for r in INP["level_mix"]) + "".join(input_row(r) for r in INP["amzn_trn3_share"]) + "</table>")

    # 5、6 第 4、5 格
    a("<h2>5　第 4 格　理論產出</h2>")
    a(f"<p>付費服務理論產出 {three('theory_tok_paid_total', tok_t)}。</p>" + formula_box("theory_tok_paid"))
    a("<p class='n'>下表來源中的 P0-H＝本研究對「模型商用離峰產能跑不趕時間工作」的證據筆記（Tokenomics <code>docs/evidence/20261212_第0階段_P0-H/README.md</code>）。</p>")
    a("<table>" + TH + input_row(INP["h_peak_reserve"][0]) + "</table>")
    a("<h2>6　第 5 格　實際產出</h2>")
    a(f"<p>付費服務實際產出 {three('actual_tok_paid_total', tok_t)}；含免費 {three('actual_tok_serve_total', tok_t)}。</p>" + formula_box("actual_tok_paid"))
    a("<table>" + TH + input_row(INP["a_load_ratio"][0]) + "</table>")

    # 7 第 6 格
    a("<h2>7　第 6 格　營收（牌價口徑）</h2><table><tr><th>等級</th><th>輸入價</th><th>快取價</th><th>輸出價</th>"
      "<th>新鮮輸入占比</th><th>快取輸入占比</th><th>輸出占比</th><th>牌價口徑單價</th></tr>")
    p3 = lambda v: f"{v:.3f}"
    for lv in KEYS["level"]:
        a(f"<tr><td>{e(LABEL[('level', lv)])}</td>" + "".join(f"<td class='r'>{e(inp(n, level=lv)['value'])}</td>" for n in ("price_in", "price_cache_read", "price_out"))
          + "".join(f"<td class='r'>{cell(n, p3, level=lv)}</td>" for n in ("tok_share_fresh", "tok_share_cached", "tok_share_out"))
          + f"<td class='r'><b>{cell('price_blend', p3, level=lv)}</b></td></tr>")
    a(f"</table><p class='n'>美元／百萬 token。牌價為 Anthropic 官方定價（Verified，Tokenomics model_cards）；三種 token 占比取 Tokenomics 參考任務，快取命中率 {inp('cache_hit')['value']}（Assumed）。</p>"
      "<p><b>期間近似</b>：牌價取 2026-12 現行官方定價；一級 Fable 5.2（2026-11-09 發布）與二級 Opus 5.5（2026-09-22 發布）在前九個月大部分時間尚未上市，"
      "前九個月實際賣出的是前代模型、用當時的牌價。用現行牌價與模型組合對照 1–9 月的營收，期間不一致。這項近似的方向未查證（沒有前代牌價資料），本帳不猜。</p>")
    a(f"<p><b>供給面營收（全年，牌價口徑）{three('revenue_list_basis', usd_b)}</b>；付費 token 平均單價 {ctr('avg_price_paid', lambda v: f'{v:.2f} 美元／百萬 token')}。</p>")
    a(formula_box("price_blend") + formula_box("revenue_list_basis"))

    # 8 對照與診斷
    a("<h2>8　對照與診斷（輸出，不回頭當輸入）</h2>")
    a("<h3>(a) 供給面 對 申報營收，缺口拆解</h3><ul>")
    a(f"<li>前九個月供給面 {three('revenue_list_basis_9m', usd_b)}；招股書前九個月營收 {usd_b(fv('revenue_9m'))}"
      f"（用量計價 {usd_b(fv('usage_rev_9m'))}、訂閱 {usd_b(fv('subscription_rev_9m'))}）；缺口 {three('gap_9m', usd_b)}（負值＝供給面高於申報）。</li>")
    a(f"<li>可數的部分一：沒有產出模型的 GW 占機隊 {ctr('gw_modeled_share', lambda v: f'{(1 - v) * 100:.0f}%')}"
      f"（2026 年有 GW 的晶片都有模型）；另付費服務 GW 中 {ctr('gw_l1_missing', fnum)} GW（未分的 Amazon 擴大協議全算 Trainium2 時 {cell('gw_l1_missing', fnum, year=Y, case='base', ecase='low')}、全算 Trainium3 時 {cell('gw_l1_missing', fnum, year=Y, case='base', ecase='high')}）"
      "落在 Trainium2，不服務一級（中心情境下未分的部分一半算 Trainium3，Trainium3 會服務一級）。</li>")
    a("<li>可數的部分二：沒登錄的容量（不估）——舊雲（2025 年前 TPU、NVIDIA）；SpaceX 在 Colossus 1 以外的容量（月費由 12.5 億升到 31 億美元）；"
      "Akamai、CoreWeave、Fluidstack 自有站；Google／Broadcom 次世代 TPU 在 2026 年已上線的部分；「S-1 承諾未歸屬餘額」。</li>")
    a("<li>近似方向：全年平均 GW × 9/12 高估前九個月供給面，實際缺口更大。另外牌價用 2026-12 現行價、模型組合用現行四級，"
      "但前九個月賣的多是前代模型（第 7 節）；這項近似的方向未查證。</li></ul>")
    a(formula_box("revenue_list_basis_9m") + formula_box("ratio_reported_to_list"))
    a("<h3>(b) 每 GW 營收與每 GW 算力費用</h3><ul>")
    ub = lambda v: f"{v / 1000:,.1f} 十億美元"
    a(f"<li>申報營收每 GW 一年：<b>{ctr('revenue_per_gw_year', ub)}</b>（{rng('revenue_per_gw_year', ub, 'fleet')}）；分母＝全機隊 {ctr('gw_total', fnum)} GW。</li>")
    a(f"<li>申報算力與基礎設施費用每 GW 一年：<b>{ctr('compute_exp_per_gw_year', ub)}</b>（{rng('compute_exp_per_gw_year', ub, 'fleet')}）；分母＝全機隊。</li>")
    a(f"<li>供給面牌價口徑營收每 GW 一年：{three('list_rev_per_gw_year', ub)}，分母＝有產出模型的 GW（本帳等於全機隊，占 {ctr('gw_modeled_share', lambda v: f'{v * 100:.0f}%')}）；"
      f"只算付費服務 GW（分母＝有產出模型的 GW × 付費占比 {res('use_share', year=Y, use='serve_paid'):.3f}）：{three('paid_rev_per_paid_gw_list', ub)}。</li>")
    a("<li>前兩項用前九個月金額 ÷（全年平均 GW × 9/12），同一近似使每 GW 值偏低。</li></ul>")
    a("<h3>(c) 公司自己揭露的 token 量</h3><p>沒有：最終招股書（424B4）全文沒有任何 token 數量（「tokens」9 處都是定義與收入認列說明），所以本帳付費實際 token "
      f"{three('actual_tok_paid_total', tok_t)} 沒有可對照的公司數字。</p>")
    a("<h3>(d) 要讓供給面等於申報營收，必須成立什麼（一次只改一項，其他維持中心值）</h3>")
    a("<table><tr><th>輸入</th><th>現值</th><th>須為</th><th>該輸入的範圍</th><th>落在範圍內？</th></tr>")
    p3 = lambda v: f"{v:.3f}"
    yn = lambda n: "是" if res(n, **B) == 1 else "<b>否</b>"
    a(f"<tr><td>付費服務占比</td><td class='r'>{res('use_share', year=Y, use='serve_paid'):.3f}</td><td class='r'>{cell('need_paid_share', p3, **B)}</td>"
      f"<td>費用占比上限 {res('paid_bound'):.3f}；GW 占比沒有揭露、沒有上限</td>"
      f"<td>費用口徑下{'是' if res('need_paid_share_ok', **B) == 1 else '<b>否</b>'}；GW 口徑未知</td></tr>")
    ar = INP["a_load_ratio"][0]
    need_a = res("need_a", **B)
    a(f"<tr><td>時間平均負載比 a</td><td class='r'>{ar['value']}</td><td class='r'>{cell('need_a', p3, **B)}</td><td>{ar['low']}–{ar['high']}</td>"
      f"<td>{'是' if float(ar['low']) <= need_a <= float(ar['high']) else '<b>否</b>'}</td></tr>")
    hr = INP["h_peak_reserve"][0]
    need_h = res("need_h", **B)
    a(f"<tr><td>尖峰預留 h</td><td class='r'>{hr['value']}</td><td class='r'>{cell('need_h', p3, **B)}</td><td>{hr['low']}–{hr['high']}</td>"
      f"<td>{'是' if float(hr['low']) <= need_h <= float(hr['high']) else '<b>否</b>（負值＝不可能）'}</td></tr>")
    a(f"<tr><td>機隊 GW（全部晶片同比例）</td><td class='r'>{ctr('gw_total', fnum)}</td><td class='r'>{cell('need_gw_total', fnum, **B)}</td>"
      f"<td>≤ {fnum(res('gw_total', year=Y, case='high'))}（機隊高情境）</td><td>{yn('need_gw_ok')}</td></tr>")
    a(f"<tr><td>引擎每 GW 產出</td><td class='r'>中心</td><td class='r'>× {cell('need_mult', lambda v: f'{v:.2f}', **B)}</td>"
      f"<td>≤ × {cell('engine_high_mult', lambda v: f'{v:.2f}', **B)}（引擎高情境）</td><td>{yn('need_engine_ok')}</td></tr>")
    a(f"<tr><td>等級組合</td><td class='r'>四等分</td><td class='r'>前九個月 ≥ {usd_b(fv('revenue_9m'))}</td>"
      f"<td>全部付費 token 都是每 GW 營收最高的等級（二級 Opus 5.5）時，全年 {cell('rev_best_level', usd_b, **B)}</td><td>{yn('need_mix_ok')}</td></tr>")
    a("</table><p class='n'>「等級組合」一列的上限超出 level_mix 的 high（0.60），只是邊界檢查。"
      "付費占比一列：0.256 是費用占比，費用占比的上限不約束 GW 占比（例如付費服務多在每 GW 費用較低的 Trainium2、訓練多在 TPU 時，"
      f"付費 GW 占比可以高於 0.256）。若付費服務的 GW 占比高於費用占比，需要的值是 {res('need_paid_share', **B):.3f}，目前沒有證據支持或排除。"
      "其餘五項在中心值下都不足以單獨補上缺口。</p>")
    a(formula_box("need_mult") + formula_box("need_paid_share") + formula_box("rev_best_level"))

    # 9 對照
    a("<h2>9　與現行個股模型（v0.2.5）逐列對照（GW，2026 年平均；只列出，不改現行模型）</h2>"
      "<table><tr><th>列</th><th>現行模型</th><th>本帳 低</th><th>本帳 基準</th><th>本帳 高</th><th>差（基準）</th></tr>")
    for g in KEYS["cmpgrp"]:
        a(f"<tr><td>{e(LABEL[('cmpgrp', g)])}</td><td class='r'>{cell('cmp_model_gw', fnum, cmpgrp=g)}</td>" + "".join(
            f"<td class='r'>{cell('cmp_ledger_gw', fnum, year=Y, case=cs, cmpgrp=g)}</td>" for cs in CASES)
          + f"<td class='r'>{cell('cmp_diff_gw', fnum, year=Y, case='base', cmpgrp=g)}</td></tr>")
    a("</table><p class='n'>現行模型的 SpaceX、Google、Amazon 擴大、S-1 未歸屬餘額等列是以付款金額除以每 GW 合約價得到的；本帳只用站點 MW 或顆數 × 每顆功耗。</p>")

    # 10 敏感度
    sens = sensitivity()
    a("<h2>10　敏感度（機隊基準、引擎中心；一次只改一項，取該輸入的 low／high）</h2>")
    if sens is None:
        a("<p>計算器不可用，本節略過。</p>")
    else:
        base, srows = sens
        a(f"<p>基準：供給面營收 {usd_b(base)}。</p><table><tr><th>輸入</th><th>改成</th><th>供給面營收</th><th>對基準</th></tr>")
        for label, side, rev in srows:
            a(f"<tr><td>{e(label)}</td><td>{e(side)}</td><td class='r'>{usd_b(rev)}</td><td class='r'>{(rev / base - 1) * 100:+.0f}%</td></tr>")
        a("</table><p class='n'>由 Tokenomics 計算器以替換輸入的方式重算（不寫檔）。內部使用與閒置只改研究餘數，不影響營收。</p>")

    # 11 缺資料
    a("<h2>11　缺資料（不估，留空）</h2><ul>"
      "<li>Trainium2 的一級（Fable 5.2）：引擎中心與 low 情境為「TTFT 不可達」，三個情境都記缺。</li>"
      "<li>舊雲（2025 年以前的 TPU 與 NVIDIA）：顆數與 MW 都未揭露。</li>"
      "<li>SpaceX 在 Colossus 1 以外的容量：MW 未揭露。</li>"
      "<li>Akamai、CoreWeave、Fluidstack 自有站點：顆數與 MW 都未揭露（Akamai 只有合約金額）。</li>"
      "<li>「S-1 承諾未歸屬餘額」：只有承諾金額，沒有實體資訊；依規則不以金額換成 GW。</li>"
      "<li>Google／Broadcom 次世代 TPU：招股書說租賃「一部分 2026 年已上線」，上線 MW 未揭露，記 0。</li>"
      "<li>Colossus 1 裡 3 萬顆 B200 沒有拆出，整列算成 Hopper（偏低估產出）。</li>"
      "<li>公司自己的 token 量：招股書沒有。</li>"
      "<li>單值區間（Analogy／Assumed 但 low＝high，區間待補）：Rainier、Colossus 1 的站點 MW（Analogy），參考任務的輸入與輸出長度（Assumed，四級各兩格）。</li></ul>")

    css = ("body{font-family:system-ui,'Noto Sans TC',sans-serif;max-width:1150px;margin:24px auto;padding:0 16px;color:#222;background:#fff}"
           "h1{color:#0f766e}h2{color:#0f766e;border-bottom:2px solid #99f6e4;padding-bottom:4px;margin-top:32px}"
           "table{border-collapse:collapse;margin:8px 0;font-size:13px;width:100%}td,th{border:1px solid #ddd;padding:4px 6px;vertical-align:top}"
           "th{background:#f0fdfa}.r{text-align:right;white-space:nowrap}.s{font-size:12px}.n{color:#666;font-size:12px}"
           ".tag{background:#ccfbf1;border-radius:3px;padding:0 4px;font-size:12px;white-space:nowrap}"
           ".f{background:#f8fafc;border-left:3px solid #14b8a6;padding:6px 10px;margin:6px 0;font-size:12.5px}code{font-size:12px}")
    doc = ("<!DOCTYPE html><html lang='zh-Hant'><head><meta charset='utf-8'><title>Anthropic 每 GW 產出帳 v0.4</title>"
           f"<style>{css}</style></head><body>{''.join(S)}</body></html>\n")
    with open(out, "w", encoding="utf-8") as f:
        f.write(doc)
    return sens


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=DEFAULT_OUT)
    s = build(ap.parse_args().out)
    print("已寫入（敏感度：", "有" if s else "略過", "）")
    if s:
        print("base", s[0])
        for row in s[1]:
            print(row)
