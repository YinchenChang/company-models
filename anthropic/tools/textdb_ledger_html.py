"""每 GW 產出帳 v0.1：讀 anthropic/textdb 的輸入、算式、結果，產生給人讀的 HTML。

用法：
    TOKENOMICS_DIR=<Tokenomics clone> python3 tools/textdb_ledger_html.py [--out docs/reports/20261212_每GW產出帳_v0.1.html]

本程式只呈現：數值一律取自結果表 data/results/ledger.csv；「敏感度」一節由 Tokenomics 計算器
（calc.Model.compute(overrides)）以輸入表的 low／high 值重算，計算器不可用時略過該節。
程式內不寫任何價格、規格、效率或比例參數。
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
DEFAULT_OUT = os.path.normpath(os.path.join(HERE, "..", "docs", "reports", "20261212_每GW產出帳_v0.1.html"))
INPUT_FILES = ["ledger.csv", "ledger_fleet.csv", "_bridge_tokenomics.csv"]
FIXED = {"name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh", "source2", "label_zh", "tag_note"}
Y = "y2026"


def read(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


DIMS = read(os.path.join(DATA, "dims.csv"))
LABEL = {(r["dim"], r["key"]): r["label_zh"] for r in DIMS}
DNOTE = {(r["dim"], r["key"]): r["note_zh"] for r in DIMS}
KEYS = {}
for r in sorted(DIMS, key=lambda r: float(r["order"])):
    KEYS.setdefault(r["dim"], []).append(r["key"])

INP = {}   # name -> list of rows
for fn in INPUT_FILES:
    for r in read(os.path.join(DATA, "inputs", fn)):
        r["_file"] = fn
        r["_dims"] = {c: r[c] for c in r if c not in FIXED and not c.startswith("_") and (r[c] or "").strip()}
        INP.setdefault(r["name"], []).append(r)
FORM = {r["name"]: r for r in read(os.path.join(DATA, "formulas", "ledger.csv"))}
RES = {}
for r in read(os.path.join(DATA, "results", "ledger.csv")):
    key = frozenset((c, r[c]) for c in r if c not in ("name", "value", "unit") and r[c])
    RES.setdefault(r["name"], {})[key] = (r["value"], r["unit"])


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


def e(x):
    return html.escape(str(x))


def fnum(v, nd=3):
    if isinstance(v, str):
        return v
    if abs(v) >= 1000:
        return f"{v:,.0f}"
    return f"{v:,.{nd}f}"


def tok_t(m_tok):
    """M tok → 兆 token（1 兆 token ＝ 10^6 M tok）"""
    return f"{m_tok / 1e6:,.0f} 兆 token"


def usd_b(m):
    return f"{m / 1000:,.1f} 十億美元"


def refs(expr):
    names = set(re.findall(r"\b[a-z][a-z0-9_]*\b", expr))
    return [n for n in names if n in INP or n in FORM]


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


def input_row(r, extra_cols=()):
    rng = f"{r['low']}–{r['high']}" if (r["low"] or r["high"]) else "—"
    dims = "、".join(f"{LABEL.get((d, k), k)}" for d, k in r["_dims"].items() if d not in extra_cols)
    return (f"<tr><td><code>{e(r['name'])}</code></td><td>{e(dims)}</td><td class='r'>{e(r['value'])}</td>"
            f"<td>{e(r['unit'])}</td><td><span class='tag'>{e(r['tag'])}</span></td><td>{e(rng)}</td>"
            f"<td class='s'>{e(r['source'])}<br><span class='n'>{e(r['note_zh'])}</span></td></tr>")


TH = "<tr><th>名稱</th><th>格</th><th>值</th><th>單位</th><th>性質</th><th>區間</th><th>來源與說明</th></tr>"


def three(name, fmt, **kw):
    lo, ba, hi = (res(name, year=Y, case=c, **kw) for c in ("low", "base", "high"))
    return f"<b>{fmt(ba)}</b>（低 {fmt(lo)}，高 {fmt(hi)}）"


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

    def run(ov):
        vals = m.compute(ov)
        rev = vals["revenue_list_basis"][(Y, "base")]
        rr = vals["use_share"][(Y, "research")]
        return rev, rr

    base_rev, base_rr = run({})
    rows = []

    def scalar(name, label):
        r = INP[name][0]
        for side in ("low", "high"):
            rows.append((label, f"{side}＝{r[side]}", *run({name: {(): float(r[side])}})))

    scalar("h_peak_reserve", "尖峰預留餘裕 h")
    scalar("a_load_ratio", "時間平均負載對尖峰比 a")
    scalar("cache_hit", "快取命中率")
    scalar("internal_share", "內部使用占比")
    scalar("idle_share", "閒置與預留占比")
    for side in ("low", "high"):
        ov = {"tok_gw_year": {}}
        for r in INP["tok_gw_year"]:
            if r["_dims"]["chip"] == "TPUv7":
                ov["tok_gw_year"][tuple(r["_dims"][d] for d in order if d in r["_dims"])] = float(r[side])
        rows.append(("TPU v7 每 GW 產出（四等級一起）", side, *run(ov)))
    for lv, label in (("L1", "偏高階：L1 取 high，其餘均分"), ("L4", "偏低階：L4 取 high，其餘均分")):
        hi = float(inp("level_mix", level=lv)["high"])
        rest = (1 - hi) / (len(KEYS["level"]) - 1)
        ov = {"level_mix": {(k,): (hi if k == lv else rest) for k in KEYS["level"]}}
        rows.append(("等級 token 組合", label, *run(ov)))
    return base_rev, base_rr, rows


# ------------------------------------------------------------------ 頁面
def top2():
    gs = [g for g in KEYS["cmpgrp"] if g != "total"]
    gs.sort(key=lambda g: -abs(res("cmp_diff_gw", cmpgrp=g, year=Y, case="base")))
    return "與".join(f"{LABEL[('cmpgrp', g)]}（{fnum(res('cmp_diff_gw', cmpgrp=g, year=Y, case='base'))} GW）" for g in gs[:2])


def build(out):
    S = []
    a = S.append
    gt = lambda c: res("gw_total", year=Y, case=c)
    a("<h1>Anthropic 每 GW 產出帳 v0.1（2026 年）</h1>")
    a("<p class='n'>由下而上：每種晶片有多少 GW → 用途分配 → 理想產出 → 理論產出 → 實際產出 → 乘牌價得供給面營收。"
      "資料：<code>anthropic/textdb/</code>（輸入表、機隊表、Tokenomics 引擎橋接、算式表、結果表）。"
      "三種情境（低、基準、高）只改機隊 GW；其他假設的影響見「敏感度」。</p>")

    # 結論
    a("<h2>結論先講</h2><ol>")
    a(f"<li><b>2026 年平均機隊（IT）{fnum(gt('base'))} GW</b>（低 {fnum(gt('low'))}，高 {fnum(gt('high'))}），"
      f"只含有實體依據的站點；現行個股模型是 {fnum(res('cmp_model_gw', cmpgrp='total'))} GW，"
      f"差 {fnum(res('cmp_diff_gw', cmpgrp='total', year=Y, case='base'))} GW，差最多的是{top2()}（見對照表）。</li>")
    a(f"<li><b>只有 {fnum(res('gw_modeled_share', year=Y, case='base') * 100, 0)}% 的 GW 算得出產出</b>"
      f"（Hopper 與 TPU v7）。最大的站點 Rainier（Trainium2，{fnum(res('gw', chip='Trn2', year=Y, case='base'))} GW）"
      f"和 Amazon 擴大協議（未分晶片，{fnum(res('gw', chip='Other', year=Y, case='base'))} GW）缺產出模型，產出與營收留空。</li>")
    a(f"<li>有產出模型的部分，付費服務一年實際產出 {three('actual_tok_paid_total', tok_t)}，"
      f"牌價口徑營收 {three('revenue_list_basis', usd_b)}。</li>")
    a(f"<li>乘 9/12 與招股書前九個月營收 {usd_b(float(inp('revenue_9m')['value']))} 對照，"
      f"申報營收是牌價口徑供給面的 {three('ratio_reported_to_list', lambda v: f'{v:.2f} 倍')}。"
      "這個倍數大於 1 的主因是供給面只算了不到一半的 GW，不能據此判斷實收高於或低於牌價；"
      "而且用全年平均 GW 乘 9/12 會<b>高估</b>前九個月的供給面（機隊年內成長）。</li>")
    a(f"<li>承重最大的三項：缺產出模型的晶片（Trainium2 與未分晶片，占基準機隊 {fnum((1 - res('gw_modeled_share', year=Y, case='base')) * 100, 0)}% 的 GW）、等級 token 組合（無證據，四等分）、時間平均負載比 a。</li>")
    a("</ol>")

    # 第 1 格
    a("<h2>第 1 格　晶片與 GW</h2>")
    a("<table><tr><th>晶片</th><th>低</th><th>基準</th><th>高</th><th>產出模型</th></tr>")
    for c in KEYS["chip"]:
        has = float(inp("has_output_model", chip=c)["value"]) > 0
        a(f"<tr><td>{e(LABEL[('chip', c)])}</td>" + "".join(
            f"<td class='r'>{fnum(res('gw', chip=c, year=Y, case=cs))}</td>" for cs in ("low", "base", "high"))
          + f"<td>{'有' if has else '<b>缺產出模型</b>'}</td></tr>")
    a("<tr><td><b>合計</b></td>" + "".join(f"<td class='r'><b>{fnum(gt(cs))}</b></td>" for cs in ("low", "base", "high")) + "<td></td></tr></table>")
    a(formula_box("fleet_it_mw") + formula_box("gw") + formula_box("gw_total"))
    a("<h3>逐站點（IT MW，2026 年平均）</h3><table><tr><th>站點</th><th>晶片</th><th>低</th><th>基準</th><th>高</th><th>性質</th><th>來源與說明</th></tr>")
    for s in KEYS["site"]:
        rb = inp("site_it_mw", site=s, year=Y, case="base")
        chip = [c for c in KEYS["chip"] if float(inp("site_chip", site=s, chip=c)["value"]) == 1][0]
        vals = "".join(f"<td class='r'>{e(inp('site_it_mw', site=s, year=Y, case=cs)['value'])}</td>" for cs in ("low", "base", "high"))
        a(f"<tr><td>{e(LABEL[('site', s)])}</td><td>{e(chip)}</td>{vals}<td><span class='tag'>{e(rb['tag'])}</span></td>"
          f"<td class='s'>{e(rb['source'])}<br><span class='n'>{e(rb['note_zh'])}</span></td></tr>")
    a("</table>")
    a("<h3>已簽約、2026 年尚無實體（不進產出帳）</h3><table>" + TH)
    for r in INP["contracted_no_physical_gw"]:
        a(input_row(r))
    a("</table><p class='n'>這些是揭露的上限或規劃值，上線年份各不相同，所以不加總。</p>")
    a("<h3>缺資料（不估，留空）</h3><ul>"
      "<li>舊雲（2025 年以前的 TPU 與 NVIDIA）：顆數與 MW 都未揭露。</li>"
      "<li>SpaceX 在 Colossus 1 以外的容量：月費由 12.5 億升到 31 億美元，代表還有容量，但 MW 未揭露。</li>"
      "<li>Akamai、CoreWeave、Fluidstack 自有站點：顆數與 MW 都未揭露（Akamai 只有約 18 億美元、七年的合約金額）。</li>"
      "<li>「S-1 承諾未歸屬餘額」：只有承諾金額（總額 900.9 億美元中未對應到站點的部分），沒有任何實體資訊；依規則不以金額換成 GW。</li>"
      "<li>Google／Broadcom 次世代 TPU：招股書說租賃「一部分 2026 年已上線」，上線 MW 未揭露，本帳記 0。</li>"
      "<li>Colossus 1 裡 3 萬顆 B200 沒有拆出，整列算成 Hopper（偏低估產出）。</li>"
      "<li>Trainium2、未分晶片（Amazon 擴大協議）：沒有四個等級的每 GW 產出，產出與營收留空。</li></ul>")

    # 第 2 格
    a("<h2>第 2 格　用途分配</h2><table><tr><th>用途</th><th>占比</th><th>GW（基準）</th><th>性質</th></tr>")
    kind = {"serve_paid": "Derived（費用占比上限）", "serve_free": "Derived（費用占比上限）",
            "internal": "Assumed", "idle": "Assumed", "research": "餘數（1 − 其餘四項）"}
    for u in KEYS["use"]:
        a(f"<tr><td>{e(LABEL[('use', u)])}</td><td class='r'>{res('use_share', use=u, year=Y):.3f}</td>"
          f"<td class='r'>{fnum(res('gw_use_total', use=u, year=Y, case='base'))}</td><td>{e(kind[u])}</td></tr>")
    a(f"<tr><td><b>合計</b></td><td class='r'><b>{res('use_share_sum', year=Y):.3f}</b></td><td></td>"
      f"<td>檢查：{'通過' if res('check_use_sum', year=Y) == 1 else '不通過'}</td></tr></table>")
    a("<p>付費與免費兩項是招股書前九個月的<b>費用占比</b>，不等於 GW 占比；免費一項假設通路費全歸功能別銷售行銷（原文未明說）。"
      "研究（訓練與實驗）與內部使用在招股書裡同屬研發，拆不開；招股書只說內部用量按牌價計自 2026 年 4 月起每月超過人事費，沒有占比，"
      "所以內部使用另列一個 Assumed 區間，研究當餘數。招股書另說公司把算力當單一、可互換的池子動態調度（定性，沒有比例）。</p>")
    for n in ("paid_bound", "free_bound", "use_share"):
        a(formula_box(n))

    # 第 3 格
    a("<h2>第 3 格　理想產出（服務 GW、100% 利用率）</h2>")
    a("<table><tr><th>晶片</th>" + "".join(f"<th>{e(LABEL[('level', l)])}</th>" for l in KEYS["level"]) + "<th>按組合</th><th>性質</th></tr>")
    for c in KEYS["chip"]:
        cells = []
        for l in KEYS["level"]:
            r = inp("tok_gw_year", chip=c, level=l)
            cells.append(f"<td class='r'>{tok_t(float(r['value'])) if float(inp('has_output_model', chip=c)['value']) > 0 else '缺'}</td>")
        mix = res("mix_tok_gw_year", chip=c)
        a(f"<tr><td>{e(c)}</td>{''.join(cells)}<td class='r'>{tok_t(mix) if not isinstance(mix, str) else '<b>缺產出模型</b>'}</td>"
          f"<td>{e(inp('tok_gw_year', chip=c, level='L1')['tag'])}</td></tr>")
    a("</table><p class='n'>每 GW（IT）一年的總 token（輸入＋輸出）。Hopper 取自 Tokenomics 引擎（v22.6 Perf 第 98 列）；"
      "TPU v7、Trainium3 是 Tokenomics 查證報告 P0-B、P0-C 的由下而上試算，效率係數借用 NVIDIA 校準值，待校準。"
      "Trainium3 在 2026 年機隊沒有單列，只備用。</p>")
    a(f"<p>服務用理想產出 {three('ideal_tok_serve_total', tok_t)}；其中付費 {three('ideal_tok_paid_total', tok_t)}。</p>")
    a(formula_box("mix_tok_gw_year") + formula_box("ideal_tok_paid"))
    a("<table>" + TH + "".join(input_row(r) for r in INP["level_mix"]) + "</table>")

    # 第 4、5 格
    a("<h2>第 4 格　理論產出</h2>")
    a(f"<p>付費服務理論產出 {three('theory_tok_paid_total', tok_t)}。</p>" + formula_box("theory_tok_paid"))
    a("<table>" + TH + input_row(INP["h_peak_reserve"][0]) + "</table>")
    a("<h2>第 5 格　實際產出</h2>")
    a(f"<p>付費服務實際產出 {three('actual_tok_paid_total', tok_t)}；含免費的服務實際產出 {three('actual_tok_serve_total', tok_t)}。</p>"
      + formula_box("actual_tok_paid"))
    a("<table>" + TH + input_row(INP["a_load_ratio"][0]) + "</table>")

    # 第 6 格
    a("<h2>第 6 格　營收（牌價口徑）</h2><table><tr><th>等級</th><th>輸入價</th><th>快取價</th><th>輸出價</th><th>輸入占比</th><th>牌價口徑單價</th></tr>")
    for l in KEYS["level"]:
        a(f"<tr><td>{e(LABEL[('level', l)])}</td>" + "".join(
            f"<td class='r'>{e(inp(n, level=l)['value'])}</td>" for n in ("price_in", "price_cache_read", "price_out"))
          + f"<td class='r'>{res('tok_in_share', level=l):.3f}</td><td class='r'><b>{res('price_blend', level=l):.3f}</b></td></tr>")
    a("</table><p class='n'>美元／百萬 token。牌價是 Anthropic 官方定價（Verified，取自 Tokenomics model_cards）；"
      f"三種 token 的占比取 Tokenomics 參考任務（輸入、輸出長度與快取命中率 {inp('cache_hit')['value']}），標 Assumed。</p>")
    a(f"<p><b>供給面營收（全年，牌價口徑）{three('revenue_list_basis', usd_b)}</b>；付費 token 平均單價 "
      f"{res('avg_price_paid', year=Y, case='base'):.2f} 美元／百萬 token。</p>")
    a(formula_box("price_blend") + formula_box("revenue_chip_level") + formula_box("revenue_list_basis"))

    # 對照
    a("<h2>對照與診斷（輸出，不回頭當輸入）</h2><ul>")
    a(f"<li>前九個月牌價口徑供給面 {three('revenue_list_basis_9m', usd_b)}；招股書前九個月營收 {usd_b(float(inp('revenue_9m')['value']))}"
      f"（用量計價 {usd_b(float(inp('usage_rev_9m')['value']))}、訂閱 {usd_b(float(inp('subscription_rev_9m')['value']))}）。</li>")
    a(f"<li>申報營收 ÷ 牌價口徑供給面：{three('ratio_reported_to_list', lambda v: f'{v:.2f} 倍')}。"
      "<b>近似說明</b>：產出帳是全年平均 GW，招股書是前九個月；v0.1 把年產出乘 9/12 對照。機隊在年內成長，"
      "前九個月平均 GW 低於全年平均，所以這樣對照會<b>高估</b>供給面、低估這個倍數。另外供給面只含有產出模型的晶片。</li>")
    a(f"<li>每 GW 年營收：{three('revenue_per_gw_year', lambda v: f'{v / 1000:,.1f} 十億美元')}；"
      f"每 GW 年算力與基礎設施費用：{three('compute_exp_per_gw_year', lambda v: f'{v / 1000:,.1f} 十億美元')}"
      "（前九個月金額 ÷（全年平均 GW × 9/12）；同一近似使每 GW 值偏低）。</li>")
    a(f"<li>有產出模型的付費服務 GW，每 GW 一年牌價口徑營收：{three('paid_rev_per_paid_gw_list', lambda v: f'{v / 1000:,.1f} 十億美元')}。</li></ul>")
    for n in ("revenue_list_basis_9m", "ratio_reported_to_list", "revenue_per_gw_year"):
        a(formula_box(n))
    a("<h3>與現行個股模型（v0.2.5）逐列對照（GW，2026 年平均；只列出，不改現行模型）</h3>"
      "<table><tr><th>列</th><th>現行模型</th><th>本帳 低</th><th>本帳 基準</th><th>本帳 高</th><th>差（基準）</th></tr>")
    for g in KEYS["cmpgrp"]:
        a(f"<tr><td>{e(LABEL[('cmpgrp', g)])}</td><td class='r'>{fnum(res('cmp_model_gw', cmpgrp=g))}</td>" + "".join(
            f"<td class='r'>{fnum(res('cmp_ledger_gw', cmpgrp=g, year=Y, case=cs))}</td>" for cs in ("low", "base", "high"))
          + f"<td class='r'>{fnum(res('cmp_diff_gw', cmpgrp=g, year=Y, case='base'))}</td></tr>")
    a("</table><p class='n'>現行模型的 SpaceX、Google、Amazon 擴大、S-1 未歸屬餘額等列是以付款金額除以每 GW 合約價得到的；"
      "本帳只用站點 MW 或顆數 × 每顆功耗。舊雲、Akamai 本帳缺資料記 0；S-1 未歸屬餘額不進帳。</p>")

    # 敏感度
    sens = sensitivity()
    a("<h2>敏感度（基準機隊；一次只改一項，取該輸入的 low／high）</h2>")
    if sens is None:
        a("<p>計算器不可用，本節略過。</p>")
    else:
        base_rev, base_rr, rows = sens
        a(f"<p>基準：供給面營收 {usd_b(base_rev)}，研究占比 {base_rr:.3f}。</p>"
          "<table><tr><th>輸入</th><th>改成</th><th>供給面營收</th><th>對基準</th><th>研究占比</th></tr>")
        for label, side, rev, rr in rows:
            a(f"<tr><td>{e(label)}</td><td>{e(side)}</td><td class='r'>{usd_b(rev)}</td>"
              f"<td class='r'>{(rev / base_rev - 1) * 100:+.0f}%</td><td class='r'>{rr:.3f}</td></tr>")
        a("</table><p class='n'>由 Tokenomics 計算器以替換輸入的方式重算（不寫檔）。內部使用與閒置占比只改變研究餘數，不影響營收。</p>")

    css = ("body{font-family:system-ui,'Noto Sans TC',sans-serif;max-width:1100px;margin:24px auto;padding:0 16px;color:#222;background:#fff}"
           "h1{color:#0f766e}h2{color:#0f766e;border-bottom:2px solid #99f6e4;padding-bottom:4px;margin-top:32px}"
           "table{border-collapse:collapse;margin:8px 0;font-size:13px;width:100%}td,th{border:1px solid #ddd;padding:4px 6px;vertical-align:top}"
           "th{background:#f0fdfa}.r{text-align:right;white-space:nowrap}.s{font-size:12px}.n{color:#666;font-size:12px}"
           ".tag{background:#ccfbf1;border-radius:3px;padding:0 4px;font-size:12px;white-space:nowrap}"
           ".f{background:#f8fafc;border-left:3px solid #14b8a6;padding:6px 10px;margin:6px 0;font-size:12.5px}code{font-size:12px}")
    doc = ("<!DOCTYPE html><html lang='zh-Hant'><head><meta charset='utf-8'><title>Anthropic 每 GW 產出帳 v0.1</title>"
           f"<style>{css}</style></head><body>{''.join(S)}</body></html>\n")
    with open(out, "w", encoding="utf-8") as f:
        f.write(doc)
    return sens


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=DEFAULT_OUT)
    a = ap.parse_args()
    s = build(a.out)
    print("已寫入", a.out, "（敏感度：", "有" if s else "略過", "）")
    if s:
        for row in s[2]:
            print(row)
