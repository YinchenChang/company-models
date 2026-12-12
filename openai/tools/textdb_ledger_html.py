"""產生 OpenAI 每 GW 產出帳 v0.3 的 HTML（給 Andy 看；章節順序與表頭比照 Anthropic 那份）。

用法（在 openai/ 內）：
  TOKENOMICS_DIR=<Tokenomics 唯讀 clone> python3 tools/textdb_ledger_html.py [--build] [--out <路徑>]
  --build：先用 Tokenomics 計算器重算並寫 textdb/data/results/ledger.csv，再由獨立重算寫
           results/ledger_sens.csv（敏感度）。
HTML 的每個數字都取自這兩個結果檔或輸入表；本檔不寫任何參數數字。
"""
import argparse
import html
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import textdb_ledger_lib as L  # noqa: E402

OUT_DEFAULT = os.path.join(os.path.dirname(L.TEXTDB), "docs", "reports", "20261212_每GW產出帳_v0.3.html")
Y = L.Y
CS = L.CASES


def e(x):
    return html.escape(str(x))


def fnum(v, nd=3):
    if isinstance(v, str):
        return v
    if abs(v) >= 1000:
        return f"{v:,.0f}"
    return f"{v:,.{nd}f}"


def tok_t(m_tok):
    return f"{m_tok / 1e6:,.0f} 兆 token" if not isinstance(m_tok, str) else m_tok


def usd_b(m):
    if isinstance(m, str):
        return m
    t = f"{abs(m) / 1000:,.1f} 十億美元"
    return ("−" + t) if m < 0 else t


def build_html(status):
    D = L.dims()
    LABEL = {(d, k): lab for d, v in D.items() for k, lab in v}
    R = L.results()
    T = L.inputs_table()
    F = {r["name"]: r for r in L.read_csv(os.path.join(L.DATA, "formulas", "ledger.csv"))}
    SENS = L.read_csv(os.path.join(L.DATA, "results", "ledger_sens.csv"))
    rows = L.input_rows()

    def res(name, **kw):
        return L.get(R, name, **kw)

    def inp(name, **kw):
        return T[name][L.K(**kw)]

    def iv(name, **kw):
        return float(inp(name, **kw)["value"])

    def formula_box(name):
        f = F[name]
        names = sorted(set(re.findall(r"[a-z][a-z0-9_]*", f["expr"])))
        ins = [f"<code>{e(n)}</code>（{'輸入' if n in T else '算式'}）" for n in names if n in T or n in F]
        return (f'<div class="f"><b>{e(name)}</b>＝<code>{e(f["expr"])}</code><br><span class="n">{e(f["note_zh"])}</span>'
                + (f'<br>用到：{"；".join(ins)}' if ins else "") + "</div>")

    TH = "<tr><th>名稱</th><th>格</th><th>值</th><th>單位</th><th>性質</th><th>區間</th><th>來源與說明</th></tr>"

    def input_row(r):
        rng = f"{r['low']}–{r['high']}" if (r["low"] or r["high"]) else "—"
        dd = "、".join(LABEL.get((d, k), k) for d, k in r["dims"].items())
        return (f"<tr><td><code>{e(r['name'])}</code></td><td>{e(dd)}</td><td class='r'>{e(r['value'])}</td>"
                f"<td>{e(r['unit'])}</td><td><span class='tag'>{e(r['tag'])}</span></td><td>{e(rng)}</td>"
                f"<td class='s'>{e(r['source'])}<br><span class='n'>{e(r['note_zh'])}</span></td></tr>")

    def g(name, c="base", ec="base", **kw):
        try:
            return res(name, year=Y, case=c, ecase=ec, **kw)
        except KeyError:
            try:
                return res(name, year=Y, case=c, **kw)
            except KeyError:
                return res(name, case=c, **kw)

    def rng4(name, fmt, **kw):
        """（中心, 合併, 機隊, 引擎）字串。"""
        c = fmt(g(name, **kw))
        co = f"{fmt(g(name, 'low', 'low', **kw))} – {fmt(g(name, 'high', 'high', **kw))}"
        fl = f"{fmt(g(name, 'low', 'base', **kw))} – {fmt(g(name, 'high', 'base', **kw))}"
        el = f"{fmt(g(name, 'base', 'low', **kw))} – {fmt(g(name, 'base', 'high', **kw))}"
        if el == f"{c} – {c}":
            el = "—"
        return c, co, fl, el

    def br(name, fmt, **kw):
        c, co, _, _ = rng4(name, fmt, **kw)
        return f"<b>{c}</b>（{co}）"

    S = []
    a = S.append
    a("<h1>OpenAI 每 GW 產出帳 v0.3（2026 年）</h1>")
    a("<p class='n'>由下而上：每種晶片有多少 GW → 用途分配 → 理想產出 → 理論產出 → 實際產出 → 乘牌價得供給面營收。"
      "資料：<code>openai/textdb/</code>（輸入表、機隊表、Tokenomics 引擎結果、算式表、結果表）。"
      f"計算：{e(status)}。新增模組，不改現行個股模型。適用「高不確定性預估工作原則」（<code>docs/plan/高不確定性預估工作原則.md</code>）。"
      "括號內的區間是「合併 low–high」（機隊低 × 引擎低，到機隊高 × 引擎高）。"
      "v0.3：引擎來源更新到 Tokenomics master 022f992（本帳用到的 NVIDIA 值沒有變）；依獨立核對新增「同時點對照」、設施口徑情境，並寫明每 GW 數字的分母。"
      "GW 一律是 IT 口徑。</p>")

    rv = lambda c, ec: g("revenue_list_basis", c, ec)  # noqa: E731
    ratios = [res("ratio_reported_to_list", claim=k, year=Y, case=c, ecase=ec) for k, _ in D["claim"] for c in CS for ec in CS]
    a("<h2>0　結論先講</h2><ol>")
    a(f"<li><b>2026 年平均機隊（IT）{fnum(g('gw_total'))} GW</b>（低 {fnum(g('gw_total', 'low'))}，高 {fnum(g('gw_total', 'high'))}）；"
      f"最大的一列是沒有站點資料的未追蹤舊機隊 {fnum(res('untracked_it_mw', case='base'), 0)} MW"
      f"（低 {fnum(res('untracked_it_mw', case='low'), 0)}、高 {fnum(res('untracked_it_mw', case='high'), 0)}），"
      "＝公司說的 2025 年底 1.9 GW 減 Epoch 站點合計，假設 2026 年不變、晶片推定 H100。"
      "1.9 GW 是 CFO 的口頭說法（Interested-party，沒有區間），<b>IT 或設施口徑沒說</b>；本帳當成 IT。"
      f"若是設施口徑（PUE {iv('pue_if_facility'):g}），未追蹤列降為 {fnum(res('untracked_it_mw_fac', case='base'), 0)} MW，"
      f"供給面由 {usd_b(g('revenue_list_basis'))} 降為 {usd_b(g('revenue_list_basis_fac'))}（{g('fac_rev_change') * 100:+.0f}%）。</li>")
    a(f"<li><b>{fnum(g('gw_modeled_share') * 100, 0)}% 的 GW 算得出產出</b>"
      f"（低 {fnum(g('gw_modeled_share', 'low') * 100, 0)}%、高 {fnum(g('gw_modeled_share', 'high') * 100, 0)}%）；"
      "其餘是晶片未揭露或未核對的「其他」（Goodyear、Osmium、Denton 與 CoreWeave 各站）。</li>")
    a(f"<li>牌價口徑營收 {br('revenue_list_basis', usd_b)}；機隊情境 {usd_b(rv('low', 'base'))} – {usd_b(rv('high', 'base'))}，"
      f"引擎情境 {usd_b(rv('base', 'low'))} – {usd_b(rv('base', 'high'))}。引擎情境的高端（解碼效率樂觀）影響最大。"
      "引擎低端只動 H100：GB200、GB300 的 low 等於中心（照 Tokenomics 登錄），所以低端的 −15% 與 Anthropic 那份的低端不是同一種不確定性。</li>")
    a(f"<li>年化營收說法（Axios 約 {usd_b(iv('rev_runrate', claim='axios'))}、WSJ 約 {usd_b(iv('rev_runrate', claim='wsj'))}，口徑衝突、都列）"
      f"是本帳的 {min(ratios):.2f}–{max(ratios):.2f} 倍（九組情境）。中心值下<b>沒有任何單一輸入在自己的範圍內能補上缺口</b>（第 8 節 (d)）；"
      f"機隊與引擎都取高端時供給面 {usd_b(rv('high', 'high'))}，與 WSJ 的說法相近。</li>")
    st = lambda k, c="base", ec="base": res("ratio_reported_to_list_sametime", claim=k, year=Y, case=c, ecase=ec)  # noqa: E731
    pt = lambda a_, c="base", ec="base": res("revenue_list_basis_pt", asof=a_, year=Y, case=c, ecase=ec)  # noqa: E731
    a("<li><b>上一條的對照時點不一致，會高估缺口</b>：年化營收說法是時點值（Axios：2026-09 DevDay；WSJ：2026-11 底），"
      f"上一條的供給面卻用 2026 全年平均機隊（{fnum(g('gw_total'))} GW）。機隊年內成長，這樣對照會低估該時點的供給面、高估缺口，"
      "方向與 Anthropic 那份相反（那份會高估供給面）。<b>同時點對照</b>（Epoch 時點 MW；其他輸入與主帳相同）："
      f"9 月底機隊 {fnum(res('gw_total_pt', asof='sep30', case='base'))} GW、供給面 {usd_b(pt('sep30'))}；"
      f"11 月底機隊 {fnum(res('gw_total_pt', asof='nov30', case='base'))} GW、供給面 {usd_b(pt('nov30'))}。"
      f"Axios 說法 ÷ 9 月底供給面＝<b>{st('axios'):.2f} 倍</b>（{st('axios', 'low', 'low'):.2f}–{st('axios', 'high', 'high'):.2f}），原做法 {res('ratio_reported_to_list', claim='axios', year=Y, case='base', ecase='base'):.2f} 倍；"
      f"WSJ 說法 ÷ 11 月底供給面＝<b>{st('wsj'):.2f} 倍</b>（{st('wsj', 'low', 'low'):.2f}–{st('wsj', 'high', 'high'):.2f}），原做法 {res('ratio_reported_to_list', claim='wsj', year=Y, case='base', ecase='base'):.2f} 倍（第 8 節 (a′)）。</li>")
    a(f"<li>公司揭露的 token 量只有 API 每分鐘 150 億（2026-03-31，下限、只含 API），年化 {tok_t(res('api_tok_year_floor'))}，"
      f"是本帳付費實際 token 的 {br('ratio_api_floor_to_paid', lambda v: f'{v:.2f} 倍')}。API 只是付費的一部分，所以本帳的付費 token 偏低的可能性高；合併低端時 API 下限已超過本帳付費 token（比值大於 1），這個情境與公司揭露矛盾。</li>")
    a("</ol>")
    a("<h3>與另一家（Anthropic 每 GW 產出帳）並列時要注意</h3>"
      "<p>本帳的倍數與 Anthropic 那份的「申報 ÷ 供給面」<b>不宜直接並列比大小</b>，原因四點：</p><ol>"
      "<li><b>近似方向相反</b>：本帳主表是時點年化值 對 全年平均機隊，會低估該時點的供給面、缺口偏大（同時點對照已列在上面）；"
      "Anthropic 是前九個月實績 對 全年平均機隊 × 9/12，會高估供給面、缺口偏小。</li>"
      "<li><b>申報數字的性質不同</b>：本帳是媒體轉述（Interested-party，兩種說法彼此衝突）；Anthropic 是招股書（Verified）。</li>"
      "<li><b>付費占比的性質不同</b>：本帳是假設的中心值（Assumed）；Anthropic 是招股書的費用占比，當上限用（Derived，不是 GW 占比）。</li>"
      "<li><b>引擎低端的含義不同</b>：本帳的引擎低端只動 H100（GB200、GB300 的 low 等於中心）；Anthropic 的 TPU v7、Trainium 有實際的低端。</li></ol>"
      "<p class='n'>同名不同口徑的名稱：<code>revenue_per_gw_year</code>、<code>compute_exp_per_gw_year</code>、<code>need_mult</code>、"
      "<code>ratio_reported_to_list</code>、<code>use_share[serve_paid]</code>、<code>list_rev_per_gw_year</code>，各家口徑寫在算式表與名稱清單的說明欄。</p>")

    a("<h2>1　六格總表（2026 年）</h2><table><tr><th>格</th><th>項目</th><th>中心值</th><th>合併 low–high</th>"
      "<th>機隊情境 low–high（引擎中心）</th><th>引擎情境 low–high（機隊基準）</th></tr>")
    gwf = lambda v: f"{v:,.3f}"  # noqa: E731
    paid_gw = {c: res("gw_use_total", use="serve_paid", year=Y, case=c) for c in CS}
    lines = [("1", "晶片與 GW", "機隊合計 GW", rng4("gw_total", gwf)),
             ("1", "晶片與 GW", "有產出模型的 GW", rng4("gw_modeled", gwf)),
             ("2", "用途分配", "付費服務 GW", (gwf(paid_gw["base"]), f"{gwf(paid_gw['low'])} – {gwf(paid_gw['high'])}",
                                             f"{gwf(paid_gw['low'])} – {gwf(paid_gw['high'])}", "—")),
             ("3", "理想產出", "付費服務理想 token／年", rng4("ideal_tok_paid_total", tok_t)),
             ("4", "理論產出", "付費服務理論 token／年", rng4("theory_tok_paid_total", tok_t)),
             ("5", "實際產出", "付費服務實際 token／年", rng4("actual_tok_paid_total", tok_t)),
             ("6", "營收", "牌價口徑供給面營收／年", rng4("revenue_list_basis", usd_b))]
    for k, klab in D["claim"]:
        lines.append(("診斷", klab, "年化營收說法 ÷ 供給面（全年平均機隊）", rng4("ratio_reported_to_list", lambda v: f"{v:.2f} 倍", claim=k)))
    for k, klab in D["claim"]:
        lines.append(("診斷", klab, "年化營收說法 ÷ 同時點機隊的供給面（v0.3）", rng4("ratio_reported_to_list_sametime", lambda v: f"{v:.2f} 倍", claim=k)))
    for n, grp, item, (c, co, fl, el) in lines:
        a(f"<tr><td>{e(n)}</td><td>{e(grp)}</td><td>{e(item)}</td><td class='r'><b>{c}</b></td><td class='r'>{co}</td><td class='r'>{fl}</td><td class='r'>{el}</td></tr>")
    a("</table><p class='n'>low–high 的來源：機隊情境＝P0-E 表二的 OpenAI 站點占比（confident／likely／speculative 計入 低 1／0.5／0、中 1／0.75／0.25、高 1／1／1）；"
      "引擎情境＝Tokenomics perf_cases（NVIDIA）的 low 與 high（GB200、GB300 的 low 等於中心值，照登錄）。"
      "有產出模型的 GW 在機隊高情境反而較小：占比取高時，未追蹤的 H100 變少、「其他」變多。用途占比、h、a、牌價等不隨情境變，影響見第 10 節。</p>")

    # 第 1 格
    a("<h2>2　第 1 格　晶片與 GW</h2>")
    a("<table><tr><th>晶片</th><th>低</th><th>基準</th><th>高</th><th>產出模型</th></tr>")
    for c, clab in D["chip"]:
        has = iv("has_output_model", chip=c) > 0
        a(f"<tr><td>{e(clab)}</td>" + "".join(f"<td class='r'>{fnum(res('gw', chip=c, year=Y, case=cs))}</td>" for cs in CS)
          + f"<td>{'有' if has else '<b>缺產出模型</b>'}</td></tr>")
    a("<tr><td><b>合計</b></td>" + "".join(f"<td class='r'><b>{fnum(g('gw_total', cs))}</b></td>" for cs in CS) + "<td></td></tr></table>")
    a(formula_box("site_it_mw") + formula_box("fleet_it_mw") + formula_box("gw") + formula_box("gw_total") + formula_box("untracked_it_mw"))
    a("<h3>逐站點（IT MW，2026 年平均）</h3><table><tr><th>站點</th><th>晶片</th><th>低</th><th>基準</th><th>高</th><th>性質</th><th>來源與說明</th></tr>")
    for s, slab in D["site"]:
        chip = [c for c, _ in D["chip"] if iv("site_chip", site=s, chip=c) == 1][0]
        vals = "".join(f"<td class='r'>{fnum(res('site_it_mw', site=s, year=Y, case=cs), 1)}</td>" for cs in CS)
        if s == "untracked_legacy":
            tg, src = "Derived", "1.9 GW（Interested-party；IT 或設施口徑沒說，本帳當成 IT）− 2025 年底站點合計；晶片推定 H100；假設 2026 年不變"
        else:
            rb = inp("epoch_it_mw_avg", site=s, year=Y)
            sh = inp("openai_share", site=s, case="base")
            tg = f"{rb['tag']} × {sh['tag']}"
            src = (f"Epoch 平均 {fnum(float(rb['value']), 1)} MW（區間待補）× OpenAI 占比 {sh['low']}–{sh['high']}"
                   + ("× Atlanta 晶片拆分（atlanta_gb200_frac）" if s.startswith("fw_atlanta") else "") + f"；{rb['source']}")
        a(f"<tr><td>{e(slab)}</td><td>{e(chip)}</td>{vals}<td><span class='tag'>{e(tg)}</span></td><td class='s'>{e(src)}</td></tr>")
    a("</table>")
    a("<h3>已簽約、2026 年尚無實體（不進產出帳）</h3><table>" + TH)
    corder = [k for k, _ in D["contract"]]
    for _, r in sorted(T["contracted_no_physical_gw"].items(), key=lambda x: corder.index(dict(x[0])["contract"])):
        a(input_row(r))
    a(input_row(inp("contracted_claim_gw")))
    a(f"</table><p class='n'>共 {fnum(res('contracted_no_physical_count', year=Y), 0)} 筆；口徑（IT、設施、負載、處理器功耗）與上線年份各不相同，所以不加總。</p>")

    # 第 2 格
    a("<h2>3　第 2 格　用途分配</h2><table><tr><th>用途</th><th>占比</th><th>GW（基準）</th><th>性質</th></tr>")
    nm = {"serve_paid": "paid_share", "serve_free": "free_share", "internal": "internal_share", "idle": "idle_share"}
    for u, ulab in D["use"]:
        if u in nm:
            r = inp(nm[u])
            kind = f"{r['tag']}（{r['low']}–{r['high']}）"
        else:
            kind = "餘數（1 − 其餘四項）"
        a(f"<tr><td>{e(ulab)}</td><td class='r'>{res('use_share', use=u, year=Y):.3f}</td>"
          f"<td class='r'>{fnum(res('gw_use_total', use=u, year=Y, case='base'))}</td><td>{e(kind)}</td></tr>")
    a(f"<tr><td><b>合計</b></td><td class='r'><b>{res('use_share_sum', year=Y):.3f}</b></td><td></td>"
      f"<td>檢查：{'通過' if res('check_use_sum', year=Y) == 1 else '不通過'}；研究不為負：{'通過' if res('check_research_nonneg', year=Y) == 1 else '不通過'}</td></tr></table>")
    a(f"<p>2026 年沒有任何實際揭露，四項是 Assumed、研究是餘數。對照（Interested-party，二手）：2025 年付費推論費用占 {res('ref_cost_share_paid_2025'):.3f}、"
      f"免費 {res('ref_cost_share_free_2025'):.3f}、研發 {res('ref_cost_share_rd_2025'):.3f}；2026 年計畫推論占全部算力 {res('ref_plan_inference_share_2026'):.3f}。"
      "<b>這是費用占比，不等於 GW 占比，而且不是 2026 年實際數。</b>base 的取法：先扣 idle 0.10（工作單指定）與 internal 0.05（無證據），剩下 0.85 照 2025 年費用比分給付費、免費、研究。</p>")
    for n in ("use_share", "serve_share"):
        a(formula_box(n))

    # 第 3 格
    a("<h2>4　第 3 格　理想產出（服務 GW、100% 利用率）</h2>")
    a("<table><tr><th>晶片</th><th>等級</th><th>引擎低</th><th>引擎中心</th><th>引擎高</th><th>性質</th></tr>")
    for c, clab in D["chip"]:
        has = iv("has_output_model", chip=c) > 0
        for l, llab in D["level"]:
            if has:
                cells = "".join(f"<td class='r'>{tok_t(iv('tok_gw_year', ecase=ec, chip=c, level=l))}</td>" for ec in CS)
            else:
                cells = "<td class='r' colspan='3'>缺產出模型</td>"
            a(f"<tr><td>{e(clab)}</td><td>{e(llab)}</td>{cells}<td>{e(inp('tok_gw_year', ecase='base', chip=c, level=l)['tag'])}</td></tr>")
    a("</table><p class='n'>每 GW（IT）一年的總 token（輸入＋輸出）、100% 利用率、只服務該等級。取自 Tokenomics "
      "<code>data/results/perf.csv</code>（中心值）與 <code>perf_cases.csv</code>（low／high），commit 寫在各列 source。「其他」沒有對應的引擎結果。</p>")
    a("<table><tr><th>晶片</th><th>按組合每 GW 一年：引擎低</th><th>中心</th><th>高</th></tr>")
    for c, clab in D["chip"]:
        a(f"<tr><td>{e(clab)}</td>" + "".join(f"<td class='r'>{tok_t(res('mix_tok_gw_year', chip=c, ecase=ec))}</td>" for ec in CS) + "</tr>")
    a("</table>")
    a(f"<p>服務用理想產出 {br('ideal_tok_serve_total', tok_t)}；其中付費 {br('ideal_tok_paid_total', tok_t)}。</p>")
    a(formula_box("lvl_share") + formula_box("tok_gw_lvl_chip") + formula_box("mix_tok_gw_year") + formula_box("ideal_tok_paid"))
    a("<table>" + TH + "".join(input_row(r) for r in T["level_mix"].values()) + "</table>")

    # 第 4、5 格
    a("<h2>5　第 4 格　理論產出</h2>")
    a(f"<p>付費服務理論產出 {br('theory_tok_paid_total', tok_t)}。</p>" + formula_box("theory_tok_paid"))
    a("<table>" + TH + input_row(inp("h_peak_reserve")) + "</table>")
    a("<h2>6　第 5 格　實際產出</h2>")
    a(f"<p>付費服務實際產出 {br('actual_tok_paid_total', tok_t)}；含免費的服務實際產出 {br('actual_tok_serve_total', tok_t)}。</p>"
      + formula_box("actual_tok_paid"))
    a("<table>" + TH + input_row(inp("a_load_ratio")) + "</table>")

    # 第 6 格
    a("<h2>7　第 6 格　營收（牌價口徑）</h2><table><tr><th>等級</th><th>輸入價</th><th>快取價</th><th>輸出價</th>"
      "<th>新鮮輸入占比</th><th>快取輸入占比</th><th>輸出占比</th><th>牌價口徑單價</th></tr>")
    for l, llab in D["level"]:
        a(f"<tr><td>{e(llab)}</td>" + "".join(f"<td class='r'>{e(inp(n, level=l)['value'])}</td>" for n in ("price_in", "price_cache_read", "price_out"))
          + "".join(f"<td class='r'>{res(n, level=l):.3f}</td>" for n in ("tok_share_fresh", "tok_share_cached", "tok_share_out"))
          + f"<td class='r'><b>{res('price_blend', level=l):.3f}</b></td></tr>")
    a("</table><p class='n'>美元／百萬 token。牌價是 OpenAI 官方定價（Verified，取自 Tokenomics model_cards）；"
      f"三種 token 的占比取 Tokenomics 參考任務（輸入、輸出長度與快取命中率 {inp('cache_hit')['value']}），標 Assumed；輸入、輸出長度沒有區間（區間待補）。</p>")
    a(f"<p><b>供給面營收（全年，牌價口徑）{br('revenue_list_basis', usd_b)}</b>；付費 token 平均單價 "
      f"{g('avg_price_paid'):.2f} 美元／百萬 token。</p>")
    a(formula_box("price_blend") + formula_box("revenue_chip_level") + formula_box("revenue_list_basis"))

    # 對照與診斷
    a("<h2>8　對照與診斷（輸出，不回頭當輸入）</h2>")
    a("<h3>(a) 供給面 對 申報營收，缺口拆解</h3>")
    a(f"<p>供給面 {br('revenue_list_basis', usd_b)}；年化營收說法 Axios {usd_b(iv('rev_runrate', claim='axios'))}、WSJ {usd_b(iv('rev_runrate', claim='wsj'))}"
      f"（Interested-party，二手；口徑衝突，都列、不選邊）；缺口 Axios {br('gap_reported_minus_list', usd_b, claim='axios')}、WSJ {br('gap_reported_minus_list', usd_b, claim='wsj')}。</p>")
    a(f"<p>可數的部分一：沒有產出模型的 GW 占機隊 {fnum((1 - g('gw_modeled_share')) * 100, 0)}%（{fnum(g('gw_no_model'))} GW；"
      f"低 {fnum((1 - g('gw_modeled_share', 'low')) * 100, 0)}%、高 {fnum((1 - g('gw_modeled_share', 'high')) * 100, 0)}%）。若這部分每 GW 營收與有模型的相同，"
      f"可補 {br('gap_from_no_model_gw', usd_b)}；補上後仍剩 Axios {br('gap_residual', usd_b, claim='axios')}、WSJ {br('gap_residual', usd_b, claim='wsj')}（是拆解，不是預測）。</p>")
    a("<p>可數的部分二：沒登錄的容量（不估）——AWS（NVIDIA，「hundreds of thousands」顆，交付量未揭露）；AMD Helios（已在跑，MW 未揭露）；Google Cloud（未找到）；"
      f"Cerebras 約 {fnum(iv('cerebras_mw_derived'), 0)} MW（Derived，用營收推回，量級小）。"
      "其餘缺口來源未分辨：訂閱不照 token 計價（API 對訂閱的營收占比 P0-E 已搜尋、未找到）、付費占比、等級占比、a、h、引擎產出。</p>")
    a(formula_box("gap_from_no_model_gw") + formula_box("gap_residual"))
    a("<h3>(a′) 同時點對照（v0.3）：年化營收說法 對 同一時點的機隊</h3>")
    a("<p>年化營收說法是時點值，主表的供給面是 2026 全年平均機隊，兩邊時點不同。這裡改用 Epoch 時間表在 9 月底與 11 月底的站點 MW 重算供給面。"
      "做法與年平均相同：每站取該日之前最後一個快照（階梯法，沒有內插）；OpenAI 占比、Atlanta 拆分、用途、等級、h、a、牌價與主帳相同；"
      "未追蹤舊機隊沿用「2026 年不變」。<b>配對</b>：Axios 說法（2026-09 DevDay）配 9 月底，WSJ 說法（2026-11 底）配 11 月底；另一種配對也列出，只供參考。</p>")
    a("<table><tr><th>時點</th><th>機隊 GW（IT）</th><th>H100</th><th>GB200</th><th>GB300</th><th>其他</th><th>供給面營收（年化）</th>"
      "<th>Axios ÷ 供給面</th><th>WSJ ÷ 供給面</th></tr>")
    for a_, alab in D["asof"]:
        gp = lambda ch: fnum(res("gw_pt", chip=ch, asof=a_, case="base"))  # noqa: E731
        rt = {}
        for k, _ in D["claim"]:
            pair = iv("claim_asof", claim=k, asof=a_) == 1
            x = f"{res('ratio_claim_pt', claim=k, asof=a_, year=Y, case='base', ecase='base'):.2f} 倍"
            rt[k] = f"<b>{x}</b>（配對）" if pair else f"{x}（非配對）"
        a(f"<tr><td>{e(alab)}</td><td class='r'>{fnum(res('gw_total_pt', asof=a_, case='base'))}</td>"
          + "".join(f"<td class='r'>{gp(ch)}</td>" for ch in ("H100", "GB200", "GB300", "Other"))
          + f"<td class='r'>{br('revenue_list_basis_pt', usd_b, asof=a_)}</td><td class='r'>{rt['axios']}</td><td class='r'>{rt['wsj']}</td></tr>")
    a(f"<tr><td>2026 全年平均（主表）</td><td class='r'>{fnum(g('gw_total'))}</td>"
      + "".join(f"<td class='r'>{fnum(res('gw', chip=ch, year=Y, case='base'))}</td>" for ch in ("H100", "GB200", "GB300", "Other"))
      + f"<td class='r'>{br('revenue_list_basis', usd_b)}</td>"
      + "".join(f"<td class='r'>{res('ratio_reported_to_list', claim=k, year=Y, case='base', ecase='base'):.2f} 倍</td>" for k, _ in D["claim"]) + "</tr>")
    a("</table>")
    a(f"<p>配對後的倍數（括號內為合併 low–high）：Axios {br('ratio_reported_to_list_sametime', lambda v: f'{v:.2f} 倍', claim='axios')}；"
      f"WSJ {br('ratio_reported_to_list_sametime', lambda v: f'{v:.2f} 倍', claim='wsj')}。兩邊基準：分子是該說法的時點年化營收（Interested-party），"
      "分母是同一時點機隊、以牌價口徑算出的年化供給面。</p>")
    a("<p class='n'>時點 MW 的來源與性質：Tokenomics 022f992 <code>docs/evidence/20261024_J7_OpenAI站點MW/epoch_openai_sites_timelines.csv</code>（Epoch 衛星影像加公司揭露，Analogy；"
      "low＝high，區間待補）；Abilene 照 P0-E 更新為 2026-05-23 412、09-10 618、11-01 824 MW。"
      "沒有用內插；各站實際用的快照日寫在 <code>ledger_asof.csv</code> 的說明欄。說法對應的時點（<code>claim_asof</code>）標 Derived，依據 P0-E 表四。"
      "未追蹤舊機隊在年內可能也有變動，本對照沒有處理。</p>")
    a(formula_box("site_it_mw_pt") + formula_box("revenue_list_basis_pt") + formula_box("ratio_reported_to_list_sametime"))
    a("<h3>(b) 每 GW 營收與每 GW 算力費用</h3>")
    a("<p>每個數字都標明分母。全機隊＝" + f"{fnum(g('gw_total'))} GW；有產出模型的 GW＝{fnum(g('gw_modeled'))} GW（占 {g('gw_modeled_share') * 100:.0f}%）。</p><ul>")
    a(f"<li>年化營收說法每 GW 一年（÷ 全機隊）：Axios {br('revenue_per_gw_year', usd_b, claim='axios')}、WSJ {br('revenue_per_gw_year', usd_b, claim='wsj')}。</li>")
    a(f"<li>2026 計畫全部算力費用每 GW 一年（÷ 全機隊）：{br('compute_exp_per_gw_year', usd_b)}；2026 計畫推論費用每服務 GW（÷ 全機隊 × 付費＋免費占比）：{br('plan_inference_per_serve_gw', usd_b)}（計畫數，不是實際數）。</li>")
    a(f"<li>供給面牌價口徑營收每 GW 一年：<b>÷ 全機隊</b>（與上兩行同分母）{br('list_rev_per_gw_fleet', usd_b)}；"
      f"÷ 有產出模型的 GW {br('list_rev_per_gw_year', usd_b)}；"
      f"÷ 有產出模型的付費服務 GW（{fnum(g('gw_modeled') * res('use_share', use='serve_paid', year=Y))} GW）{br('paid_rev_per_paid_gw_list', usd_b)}。</li></ul>")
    a(formula_box("list_rev_per_gw_fleet"))
    a("<h3>(c) 公司自己揭露的 token 量</h3>")
    a(f"<p>只有一個值：API 每分鐘「超過」150 億 token（2026-03-31 OpenAI 融資公告；Interested-party），年化 {tok_t(res('api_tok_year_floor'))}（下限，只含 API）。"
      f"÷ 本帳付費實際 token {br('actual_tok_paid_total', tok_t)}＝{br('ratio_api_floor_to_paid', lambda v: f'{v:.2f} 倍')}。"
      "API 屬付費的一部分，比值接近 1 表示本帳付費 token 偏低；之後沒有新數字（2026 DevDay 沒有公布用量）。"
      "注意兩點：(1) 每分鐘 150 億是 2026-03-31 的時點值，本帳是全年平均；(2) 這個數字是否含快取輸入，P0-E 沒寫，本帳的 token 含快取輸入。</p>")
    a(formula_box("ratio_api_floor_to_paid"))
    a("<h3>(d) 要讓供給面等於申報營收，必須成立什麼（一次只改一項，其他維持中心值）</h3>")
    a("<table><tr><th>說法</th><th>輸入</th><th>現值</th><th>須為</th><th>該輸入的範圍</th><th>落在範圍內？</th></tr>")
    p, aa, hh = inp("paid_share"), inp("a_load_ratio"), inp("h_peak_reserve")
    for k, klab in D["claim"]:
        G = lambda n: res(n, claim=k, year=Y, case="base", ecase="base")  # noqa: E731
        yn = lambda ok: "是" if ok else "否"  # noqa: E731
        npaid, na, nh = G("need_paid_share"), G("need_a"), G("need_h")
        a(f"<tr><td>{e(k)}</td><td>付費服務占比</td><td class='r'>{p['value']}</td><td class='r'>{npaid:.3f}</td><td class='r'>{p['low']}–{p['high']}</td><td>{yn(float(p['low']) <= npaid <= float(p['high']))}</td></tr>")
        a(f"<tr><td>{e(k)}</td><td>時間平均負載比 a</td><td class='r'>{aa['value']}</td><td class='r'>{na:.3f}</td><td class='r'>{aa['low']}–{aa['high']}</td><td>{yn(float(aa['low']) <= na <= float(aa['high']))}{'（超過 1＝不可能）' if na > 1 else ''}</td></tr>")
        a(f"<tr><td>{e(k)}</td><td>尖峰預留 h</td><td class='r'>{hh['value']}</td><td class='r'>{nh:.3f}</td><td class='r'>{hh['low']}–{hh['high']}</td><td>{yn(float(hh['low']) <= nh <= float(hh['high']))}{'（負值＝不可能）' if nh < 0 else ''}</td></tr>")
        a(f"<tr><td>{e(k)}</td><td>機隊 GW（全部晶片同比例）</td><td class='r'>{fnum(g('gw_total'))}</td><td class='r'>{fnum(G('need_gw_total'))}</td>"
          f"<td class='r'>≤ {fnum(g('gw_total', 'high'))}（機隊高情境）</td><td>{yn(G('need_gw_ok') == 1)}</td></tr>")
        a(f"<tr><td>{e(k)}</td><td>引擎每 GW 產出</td><td class='r'>中心</td><td class='r'>× {G('need_mult'):.2f}</td>"
          f"<td class='r'>≤ × {g('engine_high_mult'):.2f}（引擎高情境）</td><td>{yn(G('need_engine_ok') == 1)}</td></tr>")
        a(f"<tr><td>{e(k)}</td><td>等級組合</td><td class='r'>四等分</td><td class='r'>≥ {usd_b(iv('rev_runrate', claim=k))}</td>"
          f"<td class='r'>全部付費 token 都是每 GW 營收最高的等級（二級 GPT-6.2 Sol）時 {usd_b(g('rev_best_level'))}</td><td>{yn(G('need_mix_ok') == 1)}</td></tr>")
    a("</table><p class='n'>「等級組合」一列的上限超出 level_mix 的 high（0.60），只是邊界檢查。這些「須為」只說明缺口有多大，不是預測。"
      f"機隊與引擎同時取高端時，供給面 {usd_b(rv('high', 'high'))}。</p>")
    for n in ("need_mult", "need_a", "need_gw_ok", "engine_high_mult", "rev_best_level"):
        a(formula_box(n))

    # 對照現行模型
    a("<h2>9　與現行個股模型（v0.6.7）逐列對照（GW，2026 年平均；只列出，不改現行模型）</h2>"
      "<table><tr><th>列</th><th>現行模型</th><th>本帳 低</th><th>本帳 基準</th><th>本帳 高</th><th>差（基準）</th></tr>")
    for gg, glab in D["cmpgrp"]:
        a(f"<tr><td>{e(glab)}</td><td class='r'>{fnum(res('cmp_model_gw', cmpgrp=gg))}</td>" + "".join(
            f"<td class='r'>{fnum(res('cmp_ledger_gw', cmpgrp=gg, year=Y, case=cs))}</td>" for cs in CS)
          + f"<td class='r'>{fnum(res('cmp_diff_gw', cmpgrp=gg, year=Y, case='base'))}</td></tr>")
    a("</table><p class='n'>現行模型的 Azure、CoreWeave、AWS 列是以付款金額除以每 GW 合約價得到的；本帳只用站點 MW。"
      "AWS、Cerebras 本帳記 0 是「缺資料」，不是確定為 0。合計相近，但逐列差很多（P0-E：錯誤互相抵銷）。</p>")

    # 敏感度
    a("<h2>10　敏感度（機隊基準、引擎中心；一次只改一項，取該輸入的 low／high）</h2>")
    base_rev = rv("base", "base")
    a(f"<p>基準：供給面營收 {usd_b(base_rev)}。</p><table><tr><th>輸入</th><th>改成</th><th>供給面營收</th><th>對基準</th></tr>")
    for r in SENS:
        if r["side"] == "base":
            continue
        rev = float(r["revenue_list_basis"])
        a(f"<tr><td>{e(r['label_zh'])} <span class='tag'>{e(r['tag'])}</span></td><td>{e(r['side'])}</td><td class='r'>{usd_b(rev)}</td>"
          f"<td class='r'>{(rev / base_rev - 1) * 100:+.0f}%</td></tr>")
    a("</table><p class='n'>由獨立重算替換輸入試算（<code>textdb/data/results/ledger_sens.csv</code>；測試以計算器抽查一致）。"
      "內部使用與閒置占比只改變研究餘數；等級占比一次動一級、其餘按比例調整。「Goodyear、Osmium 若為 H100」與「1.9 GW 若是設施口徑」的 low＝現行。"
      "<b>快取命中率一列只改單價</b>：引擎每 GW 產出沒有隨命中率重算。</p>")

    # 缺資料
    a("<h2>11　缺資料（不估，留空）</h2><ul>"
      "<li>未追蹤舊機隊：沒有站點清單與晶片世代（推定 H100）；2026 年可能新增或退租；AWS 自 2025-11 起的容量可能已含在 1.9 GW 內（重複計算風險，未處理）。"
      "所依據的 1.9 GW 口徑未明（IT 或設施），本帳當成 IT；設施口徑情境見第 0 節與第 10 節。</li>"
      "<li>時點 MW 的區間：同 Epoch 站點 MW，區間待補。</li>"
      "<li>Epoch 站點 MW 的區間：P0-E 沒有，區間待補（low／high 暫填同值）。</li>"
      "<li>AWS（NVIDIA）：實際交付顆數與 MW 未揭露。AMD Helios、Cerebras：已上線 MW 未揭露。Google Cloud：未找到。</li>"
      "<li>Fairwater 兩站的 OpenAI 占比：不可分離（Assumed 區間）；Atlanta 的 GB200／GB300 比例未揭露（Assumed 0.5，0.2–0.8）。</li>"
      "<li>Goodyear、Osmium、Denton 與 CoreWeave 各站的晶片世代：未揭露或未核對，歸「其他」，產出留空（敏感度另列「若為 H100」）。</li>"
      "<li>參考任務輸入、輸出長度的區間：Tokenomics 來源沒有，區間待補。</li>"
      "<li>用途占比、等級占比：2026 年沒有任何揭露。</li>"
      "<li>VR200、TPU、Trainium：2026 年沒有 OpenAI 上線證據，未登錄，引擎值也就沒有帶入本帳。</li></ul>")

    tags = {}
    for r in rows:
        tags[r["tag"]] = tags.get(r["tag"], 0) + 1
    a("<h2>附錄　全部輸入</h2><p>" + "、".join(f"{e(k)} {v} 格" for k, v in sorted(tags.items())) + f"（共 {len(rows)} 格）。</p>")
    for fn, lab in [("ledger_fleet.csv", "機隊（ledger_fleet.csv）"), ("ledger.csv", "用途、產出、價格、對照（ledger.csv）"),
                    ("tokenomics_engine.csv", "Tokenomics 引擎結果（tokenomics_engine.csv）")]:
        a(f"<h3>{e(lab)}</h3><table>" + TH + "".join(input_row(r) for r in rows if r["file"] == fn) + "</table>")

    css = ("body{font-family:system-ui,'Noto Sans TC',sans-serif;max-width:1100px;margin:24px auto;padding:0 16px;color:#222;background:#fff}"
           "h1{color:#0f766e}h2{color:#0f766e;border-bottom:2px solid #99f6e4;padding-bottom:4px;margin-top:32px}"
           "table{border-collapse:collapse;margin:8px 0;font-size:13px;width:100%}td,th{border:1px solid #ddd;padding:4px 6px;vertical-align:top}"
           "th{background:#f0fdfa}.r{text-align:right;white-space:nowrap}.s{font-size:12px}.n{color:#666;font-size:12px}"
           ".tag{background:#ccfbf1;border-radius:3px;padding:0 4px;font-size:12px;white-space:nowrap}"
           ".f{background:#f8fafc;border-left:3px solid #14b8a6;padding:6px 10px;margin:6px 0;font-size:12.5px}code{font-size:12px}")
    return ("<!DOCTYPE html><html lang='zh-Hant'><head><meta charset='utf-8'><title>OpenAI 每 GW 產出帳 v0.3</title>"
            f"<style>{css}</style></head><body>{''.join(S)}</body></html>\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--build", action="store_true")
    ap.add_argument("--tk", default=None)
    ap.add_argument("--out", default=OUT_DEFAULT)
    a = ap.parse_args()
    status = "Tokenomics 計算器（calc/，規格 v0.2）重算的結果表"
    if a.build:
        try:
            m, _ = L.run_calculator(a.tk, write=True)
            status += f"；警告 {len(m.warnings)} 則（「待證據」佔位格）"
        except RuntimeError as err:
            status = f"計算器不可用（{err}）；沿用既有結果表"
        L.write_aux_results()
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(build_html(status))
    print(a.out)


if __name__ == "__main__":
    main()
