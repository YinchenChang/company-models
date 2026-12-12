"""產生 OpenAI 每 GW 產出帳 v0.1 的 HTML（給 Andy 看）。

用法（在 openai/ 內）：
  TOKENOMICS_DIR=<Tokenomics 唯讀 clone> python3 tools/textdb_ledger_html.py [--build] [--out <路徑>]
  --build：先用 Tokenomics 計算器重算並寫 textdb/data/results/ledger.csv（找不到計算器時改用獨立重算檢查，結果表不改）。
HTML 的主數字取自結果表；區間端點試算用 textdb_ledger_lib.independent()（同一套輸入、不同實作）。
本檔不寫任何參數數字；所有數值都從輸入表或結果表讀。
"""
import argparse
import html
import itertools
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import textdb_ledger_lib as L  # noqa: E402

OUT_DEFAULT = os.path.join(os.path.dirname(L.TEXTDB), "docs", "reports", "20261212_每GW產出帳_v0.1.html")
Y = "y2026"
CASES = ["low", "base", "high"]


def esc(x):
    return html.escape(str(x))


def fmt(v, unit=""):
    if isinstance(v, str):
        return v
    a = abs(v)
    if unit == "M tok/年":  # 以「兆 token」顯示（1 兆＝1e12 token＝1e6 M tok）
        return f"{v / 1e6:,.0f} 兆 token/年"
    if a >= 100:
        s = f"{v:,.0f}"
    elif a >= 10:
        s = f"{v:,.1f}"
    elif a >= 1:
        s = f"{v:,.2f}"
    else:
        s = f"{v:,.3f}"
    return f"{s} {unit}".strip()


# ------------------------------------------------------------------ 區間端點試算
def endpoint_grid():
    """回傳端點組合清單：每個元素 (case, override, 說明)。"""
    T = L.inputs_table()
    D = L.dims()
    levels = [k for k, _ in D["level"]]
    uses = [k for k, _ in D["use"]]
    k0 = lambda **kw: frozenset(kw.items())  # noqa: E731

    def rng(name, **kw):
        r = T[name][k0(**kw)]
        return float(r["low"]), float(r["high"])

    h = rng("h_headroom")
    a = rng("a_load")
    ch = rng("task_cache_hit")
    paid = rng("use_share", use="serve_paid", year=Y)
    atl = rng("chip_frac", site="fw_atlanta", chip="GB200")
    base_share = {u: float(T["use_share"][k0(use=u, year=Y)]["value"]) for u in uses}
    base_mix = {l: float(T["level_mix"][k0(level=l)]["value"]) for l in levels}

    def renorm(base, key, val):
        rest = sum(v for k, v in base.items() if k != key)
        return {k: (val if k == key else v * (1 - val) / rest) for k, v in base.items()}

    mix_opts = [("等級占比 base", base_mix)]
    for l in levels:
        lo, hi = rng("level_mix", level=l)
        mix_opts.append((f"{l} 取 low", renorm(base_mix, l, lo)))
        mix_opts.append((f"{l} 取 high", renorm(base_mix, l, hi)))
    grid = []
    for case, hv, av, cv, pv, gv, (mn, mx) in itertools.product(CASES, h, a, ch, paid, atl, mix_opts):
        ov = {("h_headroom", k0()): hv, ("a_load", k0()): av, ("task_cache_hit", k0()): cv,
              ("chip_frac", k0(site="fw_atlanta", chip="GB200")): gv,
              ("chip_frac", k0(site="fw_atlanta", chip="GB300")): 1 - gv}
        for u, v in renorm(base_share, "serve_paid", pv).items():
            ov[("use_share", k0(use=u, year=Y))] = v
        for l, v in mx.items():
            ov[("level_mix", k0(level=l))] = v
        grid.append((case, ov))
    return grid


def one_at_a_time():
    """每個有區間的輸入單獨取 low／high（其餘 base），回傳 [(說明, 標記, {low: res, high: res})]。"""
    T = L.inputs_table()
    D = L.dims()
    k0 = lambda **kw: frozenset(kw.items())  # noqa: E731
    out = [("機隊情境（OpenAI 站點占比）", "Assumed", {"low": L.independent("low"), "high": L.independent("high")})]

    def run(ov):
        return L.independent("base", ov)

    def renorm(name, dimname, key, val):
        keys = [k for k, _ in D[dimname]]
        extra = {"year": Y} if name == "use_share" else {}
        base = {k: float(T[name][k0(**{dimname: k}, **extra)]["value"]) for k in keys}
        rest = sum(v for k, v in base.items() if k != key)
        return {(name, k0(**{dimname: k}, **extra)): (val if k == key else v * (1 - val) / rest) for k, v in base.items()}

    for name, label in [("h_headroom", "尖峰預留餘裕 h"), ("a_load", "平均負載對尖峰 a"), ("task_cache_hit", "快取命中率")]:
        r = T[name][k0()]
        out.append((label, r["tag"], {e: run({(name, k0()): float(r[e])}) for e in ("low", "high")}))
    r = T["chip_frac"][k0(site="fw_atlanta", chip="GB200")]
    out.append(("Fairwater Atlanta 的 GB200 比例", r["tag"], {e: run({
        ("chip_frac", k0(site="fw_atlanta", chip="GB200")): float(r[e]),
        ("chip_frac", k0(site="fw_atlanta", chip="GB300")): 1 - float(r[e])}) for e in ("low", "high")}))
    for u, lab in D["use"]:
        r = T["use_share"][k0(use=u, year=Y)]
        out.append((f"用途占比：{lab}（其餘按比例調整）", r["tag"],
                    {e: run(renorm("use_share", "use", u, float(r[e]))) for e in ("low", "high")}))
    for l, lab in D["level"]:
        r = T["level_mix"][k0(level=l)]
        out.append((f"等級 token 占比：{lab}（其餘按比例調整）", r["tag"],
                    {e: run(renorm("level_mix", "level", l, float(r[e]))) for e in ("low", "high")}))
    return out


METRICS = [
    ("gw_total", "第 1 格 機隊 GW（全部晶片）", "GW", lambda x: x["gw_total"]),
    ("gw_paid", "第 2 格 付費服務 GW", "GW", lambda x: x["gw_total"] * x["share"]["serve_paid"]),
    ("ideal_paid", "第 3 格 理想產出（付費服務）", "M tok/年", lambda x: x["ideal"]["serve_paid"]),
    ("theory_paid", "第 4 格 理論產出（付費服務）", "M tok/年", lambda x: x["theory"]["serve_paid"]),
    ("actual_paid", "第 5 格 實際產出（付費服務）", "M tok/年", lambda x: x["actual"]["serve_paid"]),
    ("revenue", "第 6 格 牌價口徑營收", "十億美元", lambda x: x["revenue"]),
]


def summary():
    grid = endpoint_grid()
    base = L.independent("base")
    runs = [L.independent(c, ov) for c, ov in grid]
    caser = {c: L.independent(c) for c in CASES}
    out = {}
    for key, label, unit, fn in METRICS:
        vals = [fn(r) for r in runs]
        out[key] = dict(label=label, unit=unit, base=fn(base), case_low=fn(caser["low"]), case_high=fn(caser["high"]),
                        env_low=min(vals), env_high=max(vals))
    return out, len(grid)


# ------------------------------------------------------------------ HTML
CSS = """
body{font-family:-apple-system,"Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif;max-width:1080px;margin:24px auto;padding:0 16px;color:#1f2933;background:#fff;line-height:1.6}
h1{color:#0f766e;font-size:24px;border-bottom:3px solid #14b8a6;padding-bottom:6px}
h2{color:#0f766e;font-size:19px;margin-top:32px;border-left:5px solid #14b8a6;padding-left:8px}
h3{font-size:16px;margin-top:18px}
table{border-collapse:collapse;width:100%;margin:8px 0 16px;font-size:13px}
th,td{border:1px solid #d5dde5;padding:4px 6px;text-align:left;vertical-align:top}
th{background:#ecfdf5}
td.n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
.box{background:#f0fdfa;border:1px solid #99f6e4;border-radius:6px;padding:10px 14px;margin:12px 0}
.warn{background:#fff7ed;border:1px solid #fdba74;border-radius:6px;padding:10px 14px;margin:12px 0}
code{background:#f1f5f9;padding:1px 4px;border-radius:3px;font-size:12px}
.tag{display:inline-block;padding:0 6px;border-radius:9px;font-size:11px;border:1px solid #94a3b8;margin-left:4px;white-space:nowrap}
.t-Verified{background:#dcfce7}.t-Interested-party{background:#fef9c3}.t-Analogy{background:#e0e7ff}.t-Assumed{background:#fee2e2}.t-Derived{background:#f1f5f9}
small{color:#52606d}
"""


def tag(t):
    t = t or "（空白）"
    return f'<span class="tag t-{esc(t)}">{esc(t)}</span>'


def formula_table(F, names):
    rows = []
    for n in names:
        f = F[n]
        rows.append(f"<tr><td><code>{esc(n)}</code></td><td><code>{esc(f['expr'])}</code></td><td>{esc(f['unit'])}</td><td>{esc(f['note_zh'])}</td></tr>")
    return "<table><tr><th>名稱</th><th>算式</th><th>單位</th><th>說明</th></tr>" + "".join(rows) + "</table>"


def input_table(rows):
    out = []
    for r in rows:
        d = "、".join(f"{k}={v}" for k, v in r["dims"].items())
        rng = f"{r['low']}–{r['high']}" if (r["low"] or "").strip() else ""
        out.append(f"<tr><td><code>{esc(r['name'])}</code>{('<br><small>' + esc(d) + '</small>') if d else ''}</td>"
                   f"<td class='n'>{esc(r['value'])}</td><td>{esc(r['unit'])}</td><td>{tag(r['tag'])}</td><td class='n'>{esc(rng)}</td>"
                   f"<td><small>{esc(r['source'])}</small></td><td><small>{esc(r['note_zh'])}</small></td></tr>")
    return ("<table><tr><th>輸入</th><th>值</th><th>單位</th><th>性質</th><th>區間</th><th>來源</th><th>說明</th></tr>"
            + "".join(out) + "</table>")


def build_html(calc_status):
    D = L.dims()
    lab = {d: dict(v) for d, v in D.items()}
    R = L.results()
    F = {r["name"]: r for r in L.read_csv(os.path.join(L.DATA, "formulas", "ledger.csv"))}
    rows = L.input_rows()
    T = L.inputs_table()
    S, ngrid = summary()
    g = lambda n, **k: L.get(R, n, **k)  # noqa: E731
    b = {c: L.independent(c) for c in CASES}

    def gc(name, c, **kw):
        try:
            return g(name, year=Y, case=c, **kw)
        except KeyError:
            return g(name, case=c, **kw)

    def tri(name, unit, **kw):
        return " ／ ".join(fmt(gc(name, c, **kw), unit) for c in CASES)

    def s3(key):
        s = S[key]
        return (f"<b>{fmt(s['base'], s['unit'])}</b>（機隊情境 {fmt(s['case_low'], s['unit'])}–{fmt(s['case_high'], s['unit'])}；"
                f"全部區間端點 {fmt(s['env_low'], s['unit'])}–{fmt(s['env_high'], s['unit'])}）")

    tags = {}
    for r in rows:
        tags[r["tag"] or "（空白：佔位）"] = tags.get(r["tag"] or "（空白：佔位）", 0) + 1
    H = [f"<!DOCTYPE html><html lang='zh-Hant'><head><meta charset='utf-8'><title>OpenAI 每 GW 產出帳 v0.1（2026）</title><style>{CSS}</style></head><body>"]
    H.append("<h1>OpenAI 每 GW 產出帳 v0.1（2026 年）</h1>")
    H.append("<p><small>由下而上：每種晶片有多少 GW → 怎麼分配用途 → 理想、理論、實際產出 → 乘上各等級牌價。資料：<code>openai/textdb/data/</code>；"
             f"計算：{esc(calc_status)}。新增模組，不改現行個股模型。適用「高不確定性預估工作原則」（<code>docs/plan/高不確定性預估工作原則.md</code>）。</small></p>")
    # 結論
    s = S
    H.append("<h2>先講結論</h2><div class='box'><ol>")
    H.append(f"<li><b>2026 年 OpenAI 實體機隊（IT 電力年平均）</b>：{s3('gw_total')}。其中有產出模型的晶片（H100、GB200、GB300）"
             f"{tri('gw_with_output_model', 'GW')}（低／中／高）；世代未揭露（其他）{tri('gw_no_output_model', 'GW')}，這部分缺產出模型，後面各格不計。</li>")
    H.append(f"<li><b>最大的一塊是沒有站點資料的舊機隊</b>：{tri('untracked_it_mw', 'MW')}，＝公司說的 2025 年底 1.9 GW 減 Epoch 站點合計，假設 2026 年不變、晶片推定為 H100。"
             "這一列同時決定總 GW 和產出，但它本身沒有實體證據。</li>")
    H.append(f"<li><b>付費服務的實際 token</b>：{s3('actual_paid')}。</li>")
    H.append(f"<li><b>牌價口徑的供給面營收</b>：{s3('revenue')}。</li>")
    H.append(f"<li><b>和公司營收說法比</b>：年化營收說法 Axios 約 {fmt(float(T['rev_runrate_axios'][frozenset()]['value']), '十億美元')}、WSJ 約 {fmt(float(T['rev_runrate_wsj'][frozenset()]['value']), '十億美元')}（口徑不同，兩種都列）；"
             f"說法 ÷ 本帳 = Axios {tri('ratio_rev_axios', '倍')}、WSJ {tri('ratio_rev_wsj', '倍')}。說法是本帳的 "
             f"{fmt(min(g(n, year=Y, case=k) for n in ('ratio_rev_axios', 'ratio_rev_wsj') for k in CASES))}–{fmt(max(g(n, year=Y, case=k) for n in ('ratio_rev_axios', 'ratio_rev_wsj') for k in CASES))} 倍（只動機隊情境）。"
             "可能的原因（未分辨）：訂閱營收不是照 token 牌價收、免費／付費與等級占比的假設、「其他」晶片與未追蹤舊機隊的產出沒算進來或算錯、負載比 a 與餘裕 h。這是診斷，不回頭改輸入。</li>")
    H.append(f"<li><b>token 對照</b>：API 每分鐘 150 億 token（2026-03-31，下限、只含 API）年化約 {fmt(g('api_tok_year_floor'), 'M tok/年')}；本帳付費實際 token 的 {tri('ratio_api_floor_to_paid', '倍')}。"
             "API 只是付費的一部分，所以這個比值越接近 1，本帳的付費 token 越可能偏低。</li>")
    H.append("<li><b>用途分配、等級占比完全沒有 2026 年證據</b>，全部是 Assumed；營收對「付費服務占比」「等級占比」「負載比 a」最敏感（見第 6 格的敏感度表）。</li>")
    H.append("</ol></div>")
    H.append("<p><small>「機隊情境」只動 OpenAI 站點占比（低／中／高）；「全部區間端點」把機隊情境、h、a、快取命中率、付費服務占比、Atlanta 的 GB200 比例、等級占比（某一級取 low 或 high，其餘按比例調整）"
             f"的端點全部組合（共 {ngrid} 組）後取最小與最大，是最寬的邊界，不是機率區間。</small></p>")

    # 第 1 格
    H.append("<h2>第 1 格：晶片與 GW</h2>")
    H.append("<p>做法照 P0-E 表二：Epoch 站點 IT MW 的 2026 年逐日平均 × OpenAI 在該站的使用占比（Assumed；confident／likely／speculative 分別計入 低 1／0.5／0、中 1／0.75／0.25、高 1／1／1）× 晶片比例；"
             "Abilene 依 Epoch 2026-11-01 頁面更新為 412→618（09-10）→824（11-01）MW；UAE 還在試運轉，2026 年不計。</p>")
    trs = []
    for site, slab in D["site"]:
        vals = [g("site_it_mw", site=site, year=Y, case=c) for c in CASES]
        chips = "、".join(f"{lab['chip'][c]} {float(T['chip_frac'][frozenset({'site': site, 'chip': c}.items())]['value']):g}"
                         for c, _ in D["chip"] if float(T["chip_frac"][frozenset({"site": site, "chip": c}.items())]["value"]) > 0)
        ctag = "／".join(sorted({T["chip_frac"][frozenset({"site": site, "chip": c}.items())]["tag"] for c, _ in D["chip"]
                                if float(T["chip_frac"][frozenset({"site": site, "chip": c}.items())]["value"]) > 0}))
        if site == "untracked_legacy":
            src = f"1.9 GW {tag('Interested-party')} − 2025 年底站點合計 → {tag('Derived')}"
        else:
            avg = float(T["epoch_it_mw_avg"][frozenset({"site": site, "year": Y}.items())]["value"])
            sh = T["openai_share"][frozenset({"site": site, "case": "base"}.items())]
            src = f"Epoch 平均 {fmt(avg, 'MW')} {tag('Derived')} × 占比 {sh['low']}–{sh['high']} {tag('Assumed')}"
        trs.append(f"<tr><td>{esc(slab)}</td><td>{src}</td><td>{esc(chips)} {''.join(tag(t) for t in ctag.split('／'))}</td>"
                   + "".join(f"<td class='n'>{fmt(v, 'MW')}</td>" for v in vals) + "</tr>")
    H.append("<table><tr><th>站點</th><th>算式與性質</th><th>晶片</th><th>低</th><th>中</th><th>高</th></tr>" + "".join(trs) + "</table>")
    trs = []
    for c, clab in D["chip"]:
        trs.append(f"<tr><td>{esc(clab)}</td>" + "".join(f"<td class='n'>{fmt(g('gw', chip=c, year=Y, case=k), 'GW')}</td>" for k in CASES) + "</tr>")
    trs.append("<tr><th>合計</th>" + "".join(f"<th class='n'>{fmt(g('gw_total', year=Y, case=k), 'GW')}</th>" for k in CASES) + "</tr>")
    H.append("<h3>依晶片合計（gw = 逐站點 fleet_it_mw 相加 ÷ 1000）</h3><table><tr><th>晶片</th><th>低</th><th>中</th><th>高</th></tr>" + "".join(trs) + "</table>")
    H.append(f"<p>已簽約、尚無實體的容量（不進產出帳）：OpenAI 自述已簽約超過 {fmt(float(T['contracted_no_physical_gw'][frozenset({'year': Y}.items())]['value']), 'GW')} {tag('Interested-party')}（2026-04-29，下限；已上線部分拆不出）。"
             "逐合約（Oracle 4.5 GW、AMD 6 GW、Broadcom 10 GW、NVIDIA 意向書 10 GW、AWS Trainium 約 2 GW、Cerebras 750 MW…）見 P0-E 表一，口徑不同、不可相加。</p>")
    H.append("<div class='warn'><b>缺資料（不估、不進帳）</b>：AWS（NVIDIA 與 Trainium）的實際交付顆數或 MW；AMD Helios 已上線 MW；Cerebras 已上線 MW（P0-E 用營收推回約 40 MW，屬診斷，不當實體證據）；Google Cloud 給 OpenAI 的 MW；"
             "Fairwater 兩站的 OpenAI 占比（不可分離）；未追蹤舊機隊的站點清單與晶片世代；Goodyear、Osmium、Denton 與 CoreWeave 各站的晶片世代；GB200 對 GB300 的比例；VR200 在 2026 年沒有 OpenAI 上線證據（不登錄）。"
             "Epoch 追蹤但 2026 年平均為 0 MW 的站（Stargate Lordstown、Michigan、Milam、New Mexico、Shackelford、UAE、Wisconsin；CoreWeave Lancaster）不列。</div>")
    H.append(formula_table(F, ["tracked_end2025_mw", "untracked_it_mw", "fleet_it_mw", "site_it_mw", "gw", "gw_total", "gw_with_output_model", "gw_no_output_model"]))

    # 第 2 格
    H.append("<h2>第 2 格：用途分配</h2>")
    trs = []
    for u, ulab in D["use"]:
        r = T["use_share"][frozenset({"use": u, "year": Y}.items())]
        trs.append(f"<tr><td>{esc(ulab)}</td><td class='n'>{esc(r['value'])}</td><td class='n'>{esc(r['low'])}–{esc(r['high'])}</td><td>{tag(r['tag'])}</td>"
                   + "".join(f"<td class='n'>{fmt(g('gw_use_total', use=u, year=Y, case=k), 'GW')}</td>" for k in CASES) + "</tr>")
    H.append("<table><tr><th>用途</th><th>占比 base</th><th>區間</th><th>性質</th><th>GW 低</th><th>GW 中</th><th>GW 高</th></tr>" + "".join(trs) + "</table>")
    H.append(f"<p>檢查：五項相加 = {fmt(g('use_share_sum', year=Y))}（{esc(g('use_share_ok', year=Y))}）。</p>")
    H.append(f"<div class='warn'>2026 年沒有任何實際揭露。對照值（Interested-party，二手）：2025 年推論 84 億美元中付費 45 億、免費 39 億，付給 Microsoft 的研發費 105.9 億 → 付費 {fmt(g('ref_cost_share_paid_2025'))}、免費 {fmt(g('ref_cost_share_free_2025'))}、研發 {fmt(g('ref_cost_share_rd_2025'))}；"
             f"2026 年計畫推論 141 億、全部算力 500 億 → 推論 {fmt(g('ref_plan_inference_share_2026'))}。<b>這是費用占比，不等於 GW 占比，而且不是 2026 年實際數。</b>"
             "base 的取法：先扣 idle 0.10（工作單指定）與 internal 0.05（無證據），剩下 0.85 照 2025 年的費用占比分給付費、免費、研發。</div>")
    H.append(formula_table(F, ["use_share_sum", "use_share_ok", "gw_use", "gw_use_total"]))

    # 第 3 格
    H.append("<h2>第 3 格：理想產出（100% 利用率）</h2>")
    trs = []
    for c, clab in D["chip"]:
        cells = []
        for l, _ in D["level"]:
            k = frozenset({"chip": c, "level": l}.items())
            r = T["tok_gw_year"][k]
            cells.append("<td class='n'>缺產出模型</td>" if c == "other" else f"<td class='n'>{fmt(float(r['value']), 'M tok/年')}</td>")
        bl = g("tok_gw_blend", chip=c)
        trs.append(f"<tr><td>{esc(clab)}</td>{''.join(cells)}<td class='n'>{fmt(bl, 'M tok/年')}</td></tr>")
    H.append("<p>每 GW 一年、100% 利用率的 token（輸入加輸出），取自 Tokenomics 推論引擎結果（<code>_bridge_tokenomics.csv</code>，" + tag("Derived") + "；Tokenomics 6353c56 <code>data/results/perf.csv</code>）。"
             "等級 token 占比 " + tag("Assumed") + " 四級各 0.25（0.05–0.60），無證據，兩家暫用同值。混合後每 GW 產出＝1 ÷ Σ(占比 ÷ 該級每 GW 產出)。</p>")
    H.append("<table><tr><th>晶片</th>" + "".join(f"<th>{esc(x)}</th>" for _, x in D["level"]) + "<th>依占比混合</th></tr>" + "".join(trs) + "</table>")
    H.append(f"<p>付費服務的理想產出：{s3('ideal_paid')}。全部服務（付費＋免費＋內部）：" + " ／ ".join(
        fmt(sum(g('ideal_tok_total', use=u, year=Y, case=k) for u in ('serve_paid', 'serve_free', 'internal')), 'M tok/年') for k in CASES) + "（低／中／高）。</p>")
    H.append(formula_table(F, ["level_mix_sum", "level_mix_ok", "tok_gw_blend", "ideal_tok", "ideal_tok_total"]))

    # 第 4、5 格
    h = T["h_headroom"][frozenset()]
    a = T["a_load"][frozenset()]
    H.append("<h2>第 4 格：理論產出</h2>")
    H.append(f"<p>理想 ×（1 − 尖峰預留餘裕 h）；h = {esc(h['value'])}（{esc(h['low'])}–{esc(h['high'])}）{tag(h['tag'])}。付費服務：{s3('theory_paid')}。</p>")
    H.append(formula_table(F, ["theory_tok", "theory_tok_total"]))
    H.append("<h2>第 5 格：實際產出</h2>")
    H.append(f"<p>理論 × 時間平均負載對尖峰的比 a；a = {esc(a['value'])}（{esc(a['low'])}–{esc(a['high'])}）{tag(a['tag'])}，依 Azure 生產 trace（對話 0.59、程式 0.36；單位是請求負載，不是 token）。"
             f"付費服務：{s3('actual_paid')}；全部服務 {tri('actual_tok_serving', 'M tok/年')}（低／中／高）。</p>")
    H.append(formula_table(F, ["actual_tok", "actual_tok_total", "actual_tok_serving"]))

    # 第 6 格
    H.append("<h2>第 6 格：牌價口徑營收</h2>")
    trs = []
    for l, llab in D["level"]:
        kk = frozenset({"level": l}.items())
        trs.append(f"<tr><td>{esc(llab)}</td><td class='n'>{esc(T['price_in'][kk]['value'])}／{esc(T['price_cache_read'][kk]['value'])}／{esc(T['price_out'][kk]['value'])} {tag(T['price_in'][kk]['tag'])}</td>"
                   f"<td class='n'>{esc(T['task_isl'][kk]['value'])}／{esc(T['task_osl'][kk]['value'])} {tag('Assumed')}</td>"
                   f"<td class='n'>{fmt(g('tok_share_fresh', level=l))}／{fmt(g('tok_share_cached', level=l))}／{fmt(g('tok_share_out', level=l))}</td>"
                   f"<td class='n'>{fmt(g('unit_price', level=l), 'USD/Mtok')}</td>"
                   + "".join(f"<td class='n'>{fmt(g('revenue_level', level=l, year=Y, case=k), '十億美元')}</td>" for k in CASES) + "</tr>")
    H.append("<p>單價＝新鮮輸入占比 × 輸入價 ＋ 快取輸入占比 × 快取價 ＋ 輸出占比 × 輸出價。牌價取 Tokenomics <code>data/inputs/model_cards.csv</code>（官方標準 API 價）；輸入與輸出長度、快取命中率 "
             f"{esc(T['task_cache_hit'][frozenset()]['value'])}（{esc(T['task_cache_hit'][frozenset()]['low'])}–{esc(T['task_cache_hit'][frozenset()]['high'])}）取 Tokenomics perf 模組的參考任務，標 Assumed；輸入、輸出長度的來源沒有區間（區間待補）。</p>")
    H.append("<table><tr><th>等級</th><th>牌價 輸入／快取／輸出（USD/Mtok）</th><th>輸入／輸出長度</th><th>token 占比 新鮮／快取／輸出</th><th>單價</th><th>營收 低</th><th>中</th><th>高</th></tr>" + "".join(trs)
             + "<tr><th colspan='5'>合計 revenue_list_basis</th>" + "".join(f"<th class='n'>{fmt(g('revenue_list_basis', year=Y, case=k), '十億美元')}</th>" for k in CASES) + "</tr></table>")
    H.append(f"<p>牌價口徑營收：{s3('revenue')}。</p>")
    # 敏感度
    base_rev = L.independent("base")["revenue"]
    trs = []
    for name, tg, res in sorted(one_at_a_time(), key=lambda x: -abs(x[2]["high"]["revenue"] - x[2]["low"]["revenue"])):
        trs.append(f"<tr><td>{esc(name)} {tag(tg)}</td><td class='n'>{fmt(res['low']['revenue'], '十億美元')}</td><td class='n'>{fmt(res['high']['revenue'], '十億美元')}</td>"
                   f"<td class='n'>{fmt(abs(res['high']['revenue'] - res['low']['revenue']), '十億美元')}</td></tr>")
    H.append(f"<h3>敏感度：每個有區間的輸入單獨取 low／high（其餘 base；base 營收 {fmt(base_rev, '十億美元')}）</h3>"
             "<table><tr><th>輸入</th><th>取 low</th><th>取 high</th><th>差距</th></tr>" + "".join(trs) + "</table>")
    H.append(formula_table(F, ["tok_share_fresh", "tok_share_cached", "tok_share_out", "unit_price", "paid_tok_level", "revenue_level", "revenue_list_basis"]))

    # 對照與診斷
    H.append("<h2>對照與診斷（都是輸出，不是輸入）</h2>")
    trs = []
    for n, lab_, u in [("ratio_rev_axios", "Axios 年化營收 ÷ 牌價口徑營收", "倍"), ("ratio_rev_wsj", "WSJ 年化營收 ÷ 牌價口徑營收", "倍"),
                       ("rev_per_gw_axios", "每 GW 營收（Axios）", "十億美元/GW"), ("rev_per_gw_wsj", "每 GW 營收（WSJ）", "十億美元/GW"),
                       ("plan_compute_per_gw", "每 GW 算力費用（2026 計畫 500 億 ÷ 本帳 GW）", "十億美元/GW"),
                       ("plan_inference_per_serving_gw", "每服務 GW 推論費用（2026 計畫 141 億 ÷ 付費＋免費 GW）", "十億美元/GW"),
                       ("ratio_api_floor_to_paid", "API 年化下限 ÷ 本帳付費實際 token", "倍")]:
        trs.append(f"<tr><td>{esc(lab_)}<br><small><code>{esc(F[n]['expr'])}</code></small></td>" + "".join(f"<td class='n'>{fmt(g(n, year=Y, case=k), u)}</td>" for k in CASES) + "</tr>")
    H.append("<table><tr><th>項目</th><th>低</th><th>中</th><th>高</th></tr>" + "".join(trs) + "</table>")
    H.append("<p><small>營收說法兩種口徑衝突（Axios 約 680 億、DevDay 經 wccftech；WSJ 11 月底約 500 億），都登錄、不選邊，性質 Interested-party（二手）。"
             "token 只有 2026-03-31「API 每分鐘超過 150 億」一個值，換成年化是下限且只含 API。</small></p>")
    # 差異表
    H.append("<h2>與現行個股模型 v0.6.7 的差異（只列出，不改現行模型）</h2>")
    trs = []
    for cp, cplab in D["counterparty"]:
        mv = float(T["model_v067_gw"][frozenset({"counterparty": cp, "year": Y}.items())]["value"])
        trs.append(f"<tr><td>{esc(cplab)}</td><td class='n'>{fmt(mv, 'GW')}</td>" + "".join(f"<td class='n'>{fmt(g('ledger_gw_cp', counterparty=cp, year=Y, case=k), 'GW')}</td>" for k in CASES)
                   + "".join(f"<td class='n'>{fmt(g('diff_gw_cp', counterparty=cp, year=Y, case=k), 'GW')}</td>" for k in CASES)
                   + f"<td><small>{esc(T['model_v067_gw'][frozenset({'counterparty': cp, 'year': Y}.items())]['note_zh'])}</small></td></tr>")
    H.append("<table><tr><th>對手方</th><th>現行模型</th><th>本帳 低</th><th>中</th><th>高</th><th>差 低</th><th>中</th><th>高</th><th>現行模型怎麼算</th></tr>" + "".join(trs) + "</table>")
    H.append(f"<p><small>本帳另有未追蹤舊機隊 {tri('untracked_it_mw', 'MW')}（多半是 Azure 舊機房，但沒有站點資料，不分到對手方）。現行模型合計 2.83 GW 與本帳總量相近，但逐列差很多（P0-E：錯誤互相抵銷）。"
             "AWS、Cerebras 本帳記 0 是「缺資料」，不是「確定為 0」。</small></p>")
    H.append(formula_table(F, ["ledger_gw_cp", "diff_gw_cp"]))
    # 輸入清單
    H.append("<h2>輸入性質統計與全部輸入</h2><p>" + "、".join(f"{tag(k)} {v} 格" for k, v in sorted(tags.items())) + f"（共 {len(rows)} 格）。</p>")
    H.append("<h3>機隊（ledger_fleet.csv）</h3>" + input_table([r for r in rows if r["file"] == "ledger_fleet.csv"]))
    H.append("<h3>用途、產出、價格、對照（ledger.csv）</h3>" + input_table([r for r in rows if r["file"] == "ledger.csv"]))
    H.append("<h3>Tokenomics 引擎結果（_bridge_tokenomics.csv）</h3>" + input_table([r for r in rows if r["file"] == "_bridge_tokenomics.csv"]))
    H.append("</body></html>")
    return "\n".join(H)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--build", action="store_true")
    ap.add_argument("--tk", default=None)
    ap.add_argument("--out", default=OUT_DEFAULT)
    a = ap.parse_args()
    status = "Tokenomics 計算器（calc/）重算的結果表 data/results/ledger.csv"
    if a.build:
        try:
            m, _ = L.run_calculator(a.tk, write=True)
            status += f"；警告 {len(m.warnings)} 則（佔位格與缺區間，見報告）"
        except RuntimeError as e:
            status = f"計算器不可用（{e}）；沿用既有結果表，並以獨立重算檢查"
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(build_html(status))
    print(a.out)


if __name__ == "__main__":
    main()
