"""軟體 AI 與實體 AI（非算力層）個股閱讀頁共用元件（2026-12-17 起；Intuit、CrowdStrike、Palantir、CyberAgent、Novanta）。
資料只來自 company-models 各公司 dist/ 的個股模型活頁簿（計算程式輸出）與最新收盤檔。不讀任何舊 HTML、html.json、版面程式。
做法同其他個股閱讀頁：每個數字經 reg() 登錄來源格；結論在前、明細收合。和算力層個股不同的地方：
- 這些公司的「量」不是資料中心 GW，命題是 AI 對公司營運的增量與侵蝕，所以圖 1 改成「把關鍵假設換掉，評等會變嗎」；
- 命題段用「市場怎麼定價 vs 模型認為的營運現實」寫營運面的因果，沒有實證的假設標 [Assumed]；
- 現價用最新收盤（模型現價日之後），目標價仍是模型的計算結果，上檔與評等用最新收盤重算。"""
import re, sys, csv
import lib
from lib import reg, esc, fmt, pct, C, tag, table, card, line_chart, bar_chart, hbar_chart
from stocklib import WB, rating, RCOL, spct, tornado, fold, tcard, box, sec, page, textlen

rspan = lambda r: f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'
TG = lambda t: tag(t)

# 估值面（折現率、倍數、權重、資本結構、股數、稅、會計開關）的敏感度鍵；其餘算營運面。
VAL = {"erp", "kd_sp", "kd", "g_tv", "ronic_sp", "w_dcf", "wacc_adj", "tv_alt", "ev_floor", "sbc_ab", "ps_med", "rel_mult", "cm_adj", "rf",
       "beta", "beta_raw", "rm_ps", "rm_psg", "peer_exzs", "pe_med", "int_y", "sh_g", "ps_peer", "gth", "gcap", "w_A", "w_B", "w_C", "tax",
       "tax_L", "tax_w", "tax_adj", "yld", "dps_sw", "rsu_vest", "inv_lt_hc", "sec_in", "lease_in", "gap_sw", "nci_mult", "nci_sh", "ivs_pct",
       "opt_n", "fx", "cb_conv", "dps_g", "sbc_pct_only", "bb", "sh27", "sh_26", "sh_v", "rel_media", "rel_game", "psm_media", "psm_game",
       "beta_y", "beta_fx", "link_pass", "dep_sh", "fin_26", "nonop", "mc_sale", "ev_hc", "ev_delta"}


def is_val(key):
    parts = re.split(r"[,、+:]", str(key))
    return any(p in VAL or p.startswith(("rel_", "pm_all", "psm_")) for p in parts)


class S:
    def __init__(self, P, relglob, un, mu, px2, px2_date, px2_src):
        self.P = P
        self.wb = WB(P, relglob)
        self.ver = re.search(r"_(v[\d.]+)\.xlsx", self.wb.rel).group(1)
        self.un, self.mu = un, mu
        self.idx = {}
        for (sh, cell), v in self.wb.cells.items():
            mm = re.match(r"([A-Z]+)(\d+)$", cell)
            self.idx.setdefault(sh, {}).setdefault(int(mm.group(2)), {})[mm.group(1)] = v
        self.px2 = reg(P, "橫幅", f"最新收盤（{px2_date}）", px2, px2_src)
        self.px2_date = px2_date

    raw = lambda self, sh, c: self.wb.raw(sh, c)

    def N(self, fig, label, sh, cell):
        return self.wb.n(fig, label, sh, cell)

    def Sx(self, fig, label, sh, cell):
        return self.wb.s(fig, label, sh, cell)

    def A(self, sh, r, prefix, col="A"):
        a = str(self.raw(sh, f"{col}{r}")).strip()
        assert a.startswith(prefix), (sh, r, a[:40], prefix)
        return r

    def find(self, sh, prefix, nth=0, after=0, col="A"):
        hits = [i for i in sorted(self.idx[sh]) if i > after and isinstance(self.idx[sh][i].get(col), str) and self.idx[sh][i][col].strip().startswith(prefix)]
        assert len(hits) > nth, (sh, prefix, hits)
        return hits[nth]

    def row(self, fig, label, sh, r, cols, names):
        return [self.N(fig, f"{label} {nm}", sh, f"{c}{r}") for c, nm in zip(cols, names)]

    def calc(self, fig, label, v, how):
        return reg(self.P, fig, label, v, "本頁計算：" + how)

    # ── 敏感度表 ──
    def sens(self):
        cells = {c: v for (sh, c), v in self.wb.cells.items() if sh == "Sens"}
        hdr = next(i for i in range(1, 40) if cells.get(f"A{i}") == "驅動")
        cols = {cells.get(f"{c}{hdr}"): c for c in "ABCDEFGHIJKL" if f"{c}{hdr}" in cells}
        kc = cols["鍵"]
        # 有「輸入值」欄的版面（如 Ouster）：目標價、相對基準往右移一欄，依表頭找欄；其餘照舊用 D、E 欄。
        tc, rc = (cols["加權目標價"], cols["相對基準"]) if "輸入值" in cols else ("D", "E")
        rows = []
        for i in range(hdr + 1, 400):
            a, d, e = cells.get(f"A{i}"), cells.get(f"{tc}{i}"), cells.get(f"{rc}{i}")
            if not isinstance(a, str) or not isinstance(d, float) or not isinstance(e, float):
                continue
            key = cells.get(f"{kc}{i}")
            if key is None or str(key) == "一致":
                continue
            side = cells.get(f"C{i}") if cols.get("方向") == "C" else None
            m = re.search(r"[：（](低|高)）?$", a.strip())
            if side not in ("低", "高"):
                side = m.group(1) if m else "組合"
            nm = re.sub(r"[：（](低|高)）?$", "", a.strip()) if m else a.strip()
            nm = re.sub(r"（sens\.(low|high)）$", "", nm).strip()
            tp = self.N("圖1", f"敏感度：{a[:50]}", "Sens", f"{tc}{i}")
            rel = self.N("圖3", f"敏感度相對基準：{a[:50]}", "Sens", f"{rc}{i}")
            rows.append(dict(r=i, key=str(key), side=side, label=a.strip(), name=nm, tp=tp, rel=rel, val=is_val(key)))
        self.sens_rows = rows
        pairs = {}
        for x in rows:
            if x["side"] == "組合":
                continue
            p = pairs.setdefault(x["key"], {"name": x["name"], "lo": None, "hi": None, "val": x["val"]})
            if p[{"低": "lo", "高": "hi"}[x["side"]]] is None:
                p[{"低": "lo", "高": "hi"}[x["side"]]] = x["rel"]
        self.pairs = sorted(pairs.items(), key=lambda t: -max(abs(t[1]["lo"] or 0), abs(t[1]["hi"] or 0)))
        return rows


def short(nm, n=24):
    s = re.sub(r"（[^）]*）", "", nm).strip()
    for k, v in (("ERP", "股權風險溢酬"), ("WACC", "折現率"), ("RONIC", "新投資報酬率"), ("rel_mult", "相對倍数"), ("DCF", "現金流折現"), ("Comparable", "同業比較"), ("P/S", "股價營收比"), ("P／S", "股價營收比")):
        s = s.replace(k, v)
    s = s.replace("相對倍数", "相對倍數")
    return s[:n] + ("…" if len(s) > n else "")


def fig1(s, tp, base_rate, picks, extra_note=""):
    """圖 1：把關鍵假設換掉，評等會變嗎（評等用最新收盤）。picks: [(顯示名, Sens 列號)]，另自動補上會改評等的單項。"""
    U = lambda v: v / s.px2 - 1
    byrow = {x["r"]: x for x in s.sens_rows}
    cases = [("模型目標價（基準）", tp)] + [(nm, byrow[r]["tp"]) for nm, r in picks]
    used = {r for _, r in picks}
    flips_all = [x for x in s.sens_rows if rating(U(x["tp"])) != base_rate]
    for x in sorted(flips_all, key=lambda x: -abs(x["rel"])):
        if x["r"] not in used and len(cases) < 13:
            sd = {"低": "（輸入調低）", "高": "（輸入調高）"}.get(x["side"], "（組合案）")
            cases.append((short(x["name"], 26) + sd, x["tp"]))
            used.add(x["r"])
    rates = [rating(U(v)) for _, v in cases]
    n_fl = len(flips_all)
    up_fl = sum(1 for x in flips_all if x["tp"] > tp)
    rows1 = [[nm, fmt(v, 1 if v < 1000 else 0), spct(U(v)), rspan(rt)] for (nm, v), rt in zip(cases, rates)]
    chart = hbar_chart(cases, s.un, colors=[RCOL[x] for x in rates], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2 if s.px2 < 1000 else 0)}"), ml=330)
    return cases, rates, flips_all, up_fl, chart + fold(table(["換法", f"目標價（{s.un}）", "相對最新收盤", "照評等規則"], rows1), "展開各換法的目標價與評等")


def tornado_cards(s, n=8):
    allp = [(short(v["name"]), v["lo"], v["hi"]) for k, v in s.pairs]
    opp = [(short(v["name"]), v["lo"], v["hi"]) for k, v in s.pairs if not v["val"]]
    vp = [(k, v) for k, v in s.pairs if v["val"]]
    op = [(k, v) for k, v in s.pairs if not v["val"]]
    sp = lambda v: "—" if v is None else spct(v)
    top3 = s.pairs[:3]
    t3 = "、".join(f"{short(v['name'])}（{sp(v['lo'])}／{sp(v['hi'])}）" for k, v in top3)
    nval3 = sum(1 for k, v in top3 if v["val"])
    c3 = card("c3", "圖 3", "哪幾項最能推動目標價？（全部輸入）",
              f"<b>影響最大的三項：{t3}</b>；其中 {nval3} 項是估值面的設定（折現率、倍數、權重等），{3 - nval3} 項是營運面。",
              tornado(allp[:n]),
              f"一次只改一項輸入、整本重算的加權目標價相對基準的變動；共 {len(s.pairs)} 項，圖上是影響最大的 {min(n, len(allp))} 項。「低案／高案」指輸入值的低與高，不代表目標價的低與高。只有一個方向的項目只畫一條。組合案與診斷案不在圖內（見圖 1）。",
              "Sens 頁 D、E 欄。")
    o3 = "、".join(f"{short(v['name'])}（{sp(v['lo'])}／{sp(v['hi'])}）" for k, v in op[:3])
    c4 = card("c4", "圖 4", "只看營運面的輸入，哪幾項最要緊？",
              f"<b>營運面最大的三項：{o3}</b>。",
              tornado(opp[:n]),
              "從圖 3 的表裡去掉估值面的設定（折現率各項、永續成長、同業倍數與相對倍數、兩法權重、稅率、股數與資本結構開關、一次性事件）之後的排序。", "Sens 頁 D、E 欄。")
    return c3, c4, op, vp


def checks_card(s, cid, kind, extra_rows, take_extra, how_extra, src_extra):
    n, bad = 0, []
    for sh in sorted(s.idx):
        for j, d in sorted(s.idx[sh].items()):
            a = d.get("A")
            if isinstance(a, str) and a.strip().startswith(("檢查", "核對")) and "應為 1" not in a and "反解值代入" not in a:
                for c, v in sorted(d.items()):
                    if c != "A" and isinstance(v, float):
                        n += 1
                        if (v <= 0) if ("應大於 0" in a or "應 > 0" in a) else (abs(v) > 0.01):
                            bad.append((sh, f"{c}{j}", a.strip(), v))
    n = s.calc(kind, "核對格數", float(n), "各頁以「檢查／核對」開頭的列，數值格計數")
    bt = "全部為 0" if not bad else f"{len(bad)} 格不為 0：" + "；".join(f"{sh}!{c}＝{fmt(v, 2)}" for sh, c, a, v in bad[:8]) + ("等" if len(bad) > 8 else "")
    rows = [["模型版本", s.ver], ["核對格", f"{fmt(n, 0)} 格；{bt}"]] + extra_rows
    return tcard(cid, kind, "模型自己的核對列都通過嗎？這份資料多新？", f"模型版本 {s.ver}；{fmt(n, 0)} 格核對值{bt}。" + take_extra,
                 table(["項目", "狀態"], rows), "核對格＝模型各頁以「檢查／核對」開頭的數值列（不含標明應為 1 的）。" + how_extra, "各頁核對列；" + src_extra), bad


def rec_box(rate, theme, market, model, gap, evid, updown, assumed, why, gate=None, verdict=None):
    """推薦論述（2026-12-17 要求的順序）：先講結論（模型評等＋論點證據關卡）→ ①對上投資主軸 ②市場怎麼定價 vs 模型認為的營運現實＋最主要的證據 ③最後才是上下檔，承重假設標 [Assumed]；另答「為什麼選它不選同類」。
    gate：[(測試, 過/不過, 理由)] 三項；verdict：研究結論一句（推薦／不推薦、列觀察與再加入的條件）。"""
    li = lambda xs: "".join(f"<li>{x}</li>" for x in xs)
    g = ""
    if gate:
        rows = "".join(f'<tr><td>{t_}</td><td class="{"ok" if r_ == "過" else "ng"}">{r_}</td><td>{w_}</td></tr>' for t_, r_, w_ in gate)
        g = (f'<p class="vd">{verdict}</p><table class="gt"><tr><th>論點證據關卡</th><th>結果</th><th>理由</th></tr>{rows}</table>')
    return (f'<div class="box th" id="rec"><h3>推薦論述：模型評等「{esc(rate)}」，研究結論看下方關卡</h3>{g}'
            f'<p class="thk">① 對上我們的投資主軸</p><ul>{li(theme)}</ul>'
            f'<p class="thk">② 市場怎麼定價（現價隱含的營運狀況）</p><ul>{li(market)}</ul>'
            f'<p class="thk">② 模型認為的營運現實</p><ul>{li(model)}</ul>'
            f'<p class="thk">② 差在哪裡：造成上下檔空間的營運因果</p><ul>{li(gap)}</ul>'
            f'<p class="thk">② 最主要的證據（可驗證）</p><ul>{li(evid)}</ul>'
            f'<p class="thk">③ 上下檔空間，與它靠哪些沒有實證的假設</p><ul>{li(updown + assumed)}</ul>'
            f'<p class="thk">為什麼選它、不選同類的其他檔</p><ul>{li(why)}</ul>'
            + fold("<ul>" + li(GLOSS) + "</ul>", "術語與證據標籤說明") + '</div>')


GLOSS = ["<b>證據標籤</b>：Verified＝已公布、可查證（財報、公司文件）；Interested-party＝有立場的一方說的（公司指引、賣方、資料商）；Derived＝由其他數字換算；Analogy＝拿可比公司類推；Assumed＝沒有直接證據的假設。",
         "<b>加權目標價</b>：現金流折現與同業比較兩種方法依權重平均，再把三個情境（樂觀、基準、保守）以 25%／50%／25% 平均，是 12 個月後的價值。",
         "<b>現金流折現</b>：把模型預估的未來自由現金流（扣掉股票薪酬等成本）用折現率換算成今天的價值。<b>同業比較</b>：同業的股價營收比或本益比中位數 × 本公司的營收或盈餘。",
         "<b>相對倍數</b>：本公司倍數 ÷ 同業中位倍數，取公司過去 20 季的歷史讀數（股價營收比讀數與成長調整讀數 PSG 的幾何平均）；「共用庫高值／低值」是這個歷史讀數區間的兩端。",
         "<b>反向 DCF</b>：把現價當答案，倒推模型某一項輸入要變成多少，股價才合理。<b>整本重算</b>：改一項輸入後，整本模型（含估值）重新計算。",
         "<b>FCFF</b>：無槓桿自由現金流＝稅後營業利益＋折舊攤銷 − 資本支出 − 營運資金增加。<b>RONIC</b>：永續期新投資的報酬率；設成等於折現率，代表成長不再創造額外價值。",
         "<b>論點證據關卡</b>：見推薦論述框頂端的三項測試；①過＝漲跌確實由我們研究的 AI 主軸決定，②過＝已公布的數字站在模型這邊，③過＝最撐結論的假設取不利端，評等仍不回到中立。三項都過才推薦。",
         "<b>折現率（WACC）</b>：股權成本與債務成本的加權；股權成本＝無風險利率 ＋ β × 股權風險溢酬。<b>β</b>：股價相對大盤的波動倍數。<b>終值</b>：明確預測期之後的價值，占企業價值的比例越高，結論越依賴遠期假設。",
         "<b>Tokenomics、Adoptonomics</b>：本庫的產業模型（推論 token 價格與用量、AI 對各類軟體的取代與受益）。<b>12-15 方向重評、12-16 策略總結</b>：本庫對 AI 供應鏈與軟體方向的兩份研究總結，本頁引用其結論。",
         "<b>收支關卡</b>：未來約五年自由現金流（各模型口徑略有不同：扣利息或股利、取基準或三情境最小值）合計要為正，否則買進以上的評等改為「收支不足」。<b>量換低</b>：算力層個股把資料中心年新增量換成下修後的讀數；本頁的公司不讀算力層，沒有這個讀法。"]


GATE_NOTE = "論點證據關卡（2026-12-17 起每檔都要過）：① 這檔的漲跌是由我們研究的 AI 主軸造成的；② 市場定價和已公布、可驗證的營運數字有錯位，且至少一項已公布的數字站在模型這邊；③ 最撐結論的 Assumed／Analogy／Derived 輸入取它自己區間的不利端，評等仍不回到中立。三項都過才推薦。"


CSS3 = ".th .vd{font-weight:700;font-size:16px;margin:4px 0 8px}.th .gt{border-collapse:collapse;width:100%;font-size:14px;margin-bottom:6px}.th .gt th{white-space:nowrap}.th .gt td,.th .gt th{border-top:1px solid #e3e6ea;padding:5px 8px;text-align:left;vertical-align:top}.th .gt td.ok{color:#1a7f37;font-weight:700;white-space:nowrap}.th .gt td.ng{color:#c62828;font-weight:700;white-space:nowrap}.th{border-left:6px solid var(--accent)}.th .thk{margin:10px 0 2px;font-weight:650;color:var(--accent);font-size:15px}.th ul{margin:0}"


def build(s, title, rate, banner, tiles, obs, body, foot, out_html, out_json, ver="v1.0", rec=True, navs=None):
    assert textlen(banner) <= 200, textlen(banner)
    assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
    navs_all = [("rec", "推薦論述"), ("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
    navs_all = navs_all if rec else navs_all[1:]
    navs = navs_all if navs is None else navs
    sub = f"個股閱讀頁 {ver}（從底層資料重做）｜模型 {s.ver}｜最新收盤 {s.px2_date}｜價格單位：{s.un}"
    html_s = page(title, sub, rate, banner, tiles, obs, navs, body, foot).replace("</style>", CSS3 + "</style>", 1)
    open(out_html, "w").write(html_s)
    lib.write_ledger(out_json)
    print("ok", out_html, len(html_s), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "obs", sum(textlen(x) for x in obs))


def sens_wide(s, hdr_first="案例", lo_col="D", hi_col="E", key_col="C", extra_val=(), base_col="D"):
    """寬表格式的敏感度頁（一列一個輸入，低案、高案目標價分兩欄；Palo Alto、Cloudflare 等）→ 與 S.sens() 相同的 sens_rows／pairs。
    相對基準＝案例目標價 ÷ 基準加權目標價 − 1（本頁計算）。"""
    cells = {c: v for (sh, c), v in s.wb.cells.items() if sh == "Sens"}
    hdr = next(i for i in range(1, 60) if cells.get(f"A{i}") == hdr_first)
    base = None
    for i in range(1, hdr):
        if str(cells.get(f"A{i}", "")).startswith("基準加權目標價（敏感度重算時記錄）"):
            base = s.N("圖1", "敏感度基準加權目標價", "Sens", f"{base_col}{i}")
    assert base is not None
    rows = []
    for i in range(hdr + 1, hdr + 200):
        a, key = cells.get(f"A{i}"), cells.get(f"{key_col}{i}")
        if not isinstance(a, str) or key is None:
            if isinstance(a, str) and "相對基準" in a:
                break
            continue
        for side, col in (("低", lo_col), ("高", hi_col)):
            v = cells.get(f"{col}{i}")
            if not isinstance(v, float):
                continue
            tp = s.N("圖1", f"敏感度：{a[:40]}（{side}案）", "Sens", f"{col}{i}")
            rel = s.calc("圖3", f"敏感度相對基準：{a[:40]}（{side}案）", tp / base - 1, f"Sens!{col}{i} ÷ 基準 − 1")
            rows.append(dict(r=(i, side), key=str(key), side=side, label=f"{a.strip()}（{side}案）", name=a.strip(), tp=tp, rel=rel, val=is_val(key) or str(key) in extra_val))
    s.sens_rows = rows
    pairs = {}
    for x in rows:
        p = pairs.setdefault(x["key"], {"name": x["name"], "lo": None, "hi": None, "val": x["val"]})
        p[{"低": "lo", "高": "hi"}[x["side"]]] = x["rel"]
    s.pairs = sorted(pairs.items(), key=lambda t: -max(abs(t[1]["lo"] or 0), abs(t[1]["hi"] or 0)))
    return rows
