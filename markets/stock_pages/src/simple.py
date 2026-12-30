"""個股閱讀頁通用程式 v1.0（硬體個股；只用 PL 上方三情境摘要的列；從底層資料重做；重點優先、明細收合）。
資料：company-models <公司>/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 simple.py <代號> 輸出.html 清單.json"""
import statistics, sys, re
from hwfam import *

# ───────── 重點觀察「為什麼…」的共用片段（2026-12-19：會隨股價變的數字一律由模型算出代入）─────────
import os, json
SCEN_DIRS = os.environ.get("SCEN_DIR", "docs/reports/20261226_延後情境重算_電力基準更新:docs/reports/20261219_延後情境重算_1218收盤:docs/reports/20261218_延後情境重算").split(":")   # 延後情境／持續偏低的重算結果（tools/coord/scen_run.py 輸出）


def _rel(m, v, lab):
    """v 相對現價的變動（登錄為本頁計算）。"""
    return m.calc("重點觀察", lab, v / m.px - 1, f"{lab.split('相對')[0]} ÷ {m.px_cell} − 1")


def hl(x, d=0):
    return ("高 " if x >= 0 else "低 ") + pct(abs(x), d)


def gap(m, side):
    """到上一級（up）或下一級（dn）評等邊界，加權目標價要變動的比例。"""
    b = m.up_b if side == "up" else m.dn_b
    if not b:
        return None
    x = b[1] / m.tp - 1 if side == "up" else 1 - b[1] / m.tp
    return b[0], m.calc("重點觀察", f"到{b[0]}邊界的目標價變動", x, f"{b[0]}邊界目標價 ÷ {m.tp_cell} − 1")


def near_txt(m, lim=0.05):
    """離最近的評等邊界不到 lim 時，回傳「評等貼近某邊界」一句；否則空字串。"""
    c = [g + (d,) for g, d in ((gap(m, "up"), "多"), (gap(m, "dn"), "少")) if g]
    if not c:
        return ""
    nm, x, d = min(c, key=lambda t: t[1])
    return f"評等貼近{nm}邊界（目標價再{d} {pct(x, 1)} 就變{nm}）。" if x < lim else ""


def flips_to(m, to, n=3):
    """圖 1b 列出的讀法裡，會讓評等變成 to 的項目名稱（最多 n 項）。"""
    nm = [re.sub(r"^(營運單項|估值設定)：", "", a) for a, v, r in m.flips if r == to]
    return "、".join(nm[:n])


def scen_txt(m, key):
    """延後情境與持續偏低的上檔與評等；結果檔不存在時回傳空字串。"""
    out = []
    for s_, nm in (("delay", "延後情境"), ("persist", "持續偏低")):
        p_ = next((q for q in (os.path.join(d0, s_, f"{key}.json") for d0 in SCEN_DIRS) if os.path.exists(q)), "")
        if not os.path.exists(p_):
            return ""
        d_ = json.load(open(p_, encoding="utf-8"))
        b_, c_ = d_["base"]["tp"], d_["scen"]["tp"]
        ex = abs(b_ / m.tp - 1) < 1e-6
        judge(abs(b_ / m.tp - 1) < 0.15, f"{nm}：重算當時的基準目標價 {b_:.1f} 和現在 {m.tp:.1f} 差超過 15%，要重跑 tools/coord/scen_run.py（或設 SCEN_DIR）再引用")
        u = m.calc("重點觀察", f"{nm}上檔", (c_ if ex else c_ / b_ * m.tp) / m.px - 1,
                   f"{nm}重算的加權目標價" + ("" if ex else "（按情境相對重算當時基準的變動率換到現行目標價）") + f" ÷ {m.px_cell} − 1")
        out.append((nm, u, rating(u), ex))
    m.foot_extra = ("重點觀察「為什麼…」裡的延後情境與持續偏低，是用同一個建檔程式把產業量縮放後整本重算的加權目標價（延後情境＝只把 2027 年產業量乘 0.75；持續偏低＝2027–2029 年都乘 0.75；兩者都只縮放基準與保守情境，樂觀不變）"
                    + ("，重算用的其他輸入與本頁相同。" if all(o[3] for o in out) else "；重算時的基準與本頁不同，本頁按情境相對當時基準的變動率換算，屬近似。"))
    if out[0][2] == out[1][2] == m.rate:
        return f"延後情境上檔 {spct(out[0][1])}、持續偏低 {spct(out[1][1])}，都仍是{m.rate}（情境定義見頁尾）"
    return "；".join(f"{nm}上檔 {spct(u)}，{'仍是' if r == m.rate else '變成'}{r}" for nm, u, r, _ in out) + "（情境定義見頁尾）"


def yi(m, label, i, scale=10):
    """PL 摘要基準情境第 i 欄（i＝年 − 起始年），十億換億。"""
    try:
        v = m.summ("重點觀察", "B", label)
    except KeyError:   # 2025 年沒有這一列的分部值（y0＝2026）
        v = [None] + m.summ("重點觀察", "B", label, "DEFG")
    return v[i] * scale


W = {}   # 「為什麼…」的程式化寫法：key → 函式(m)


def _w(key):
    def deco(f):
        W[key] = f
        return f
    return deco


def _two(m):
    """兩種估值方法一不一致（日股兩檔共用）。"""
    d, c, r = m.U(m.tp_dcf), m.U(m.tp_cadj), m.U(m.tp_craw)
    raw = m.calc("重點觀察", "不做相對倍數調整的加權目標價", (m.tp_dcf + m.tp_craw) / 2, "（現金流折現＋未調整同業比較）÷ 2"); ur = m.calc("重點觀察", "不做相對倍數調整的加權上檔", raw / m.px - 1, f"加權目標價 ÷ {m.px_cell} − 1")
    return (f"<b>兩種估值方法{'一致' if rating(d) == rating(c) else '不一致'}：</b>只看現金流折現是{rating(d)}（{spct(d, 0)}），只看同業是{rating(c)}（{spct(c, 0)}）；"
            f"同業不做相對倍數調整是{rating(r)}（{spct(r, 0)}），各半加權 {fmt(raw, 0)}（{spct(ur, 0)}），{rating(ur)}。")


def _need(m, to):
    """要變成中立，同業倍數要多少倍（其他不變）。"""
    return m.calc("重點觀察", "變成中立要的同業本益比中位數", m.pe_peer * (2 * to - m.tp_dcf) / m.tp_cadj, "中位數 ×（2 × 中立界線目標價 − 現金流折現）÷ 同業比較目標價")


JP_LAW = "美國限制對中國出售晶圓設備的法案已過國會，總統說不簽但讓它生效，預計 ⁠2027 年 1 月 1 日成為法律，約 5 月底到 8 月底上路。條文沒有點名這家公司的主力機台，但賣給中國先進製程廠與已受限工廠仍可能被禁，要看清單。"


def _cn_law(m):
    """出口管制法案：只折損保守情境；三情境都折損、完全不計的目標價並列（讀 Sens 快照）。"""
    j = m.r("Sens", "中國出口管制"); s = m.N("重點觀察", "中國占營收比重", "In", f"E{m.r('In', 'cn_sh', exact=True)}"); c = m.N("重點觀察", "保守情境中國營收折損", "In", f"E{m.r('In', 'cn_cutC', exact=True)}")
    a = m.N("重點觀察", "中國折損三情境都執行的加權目標價", "Sens", f"E{j}"); b = m.N("重點觀察", "完全不計中國折損的加權目標價", "Sens", f"F{j}")
    ua, ub = (m.calc("重點觀察", f"{n}的上檔", v / m.px - 1, "加權目標價 ÷ 現價 − 1") for n, v in (("中國折損三情境都執行", a), ("完全不計中國折損", b)))
    return (f"<b>出口管制：</b>{JP_LAW}中國占營收 {pct(s, 0)}；只在保守情境假設少 {pct(c, 0)}。三個情境都少是 {fmt(a, 0)}（{spct(ua, 0)}），完全不計是 {fmt(b, 0)}（{spct(ub, 0)}），{'都是' + rating(ua) if rating(ua) == rating(ub) else rating(ua) + '與' + rating(ub)}。<br>")


def _two_s(m):
    """兩種估值方法各自的評等（一句）。"""
    d, c = m.U(m.tp_dcf), m.U(m.tp_cadj)
    return f"<b>兩種方法{'一致' if rating(d) == rating(c) else '不一致'}：</b>只看現金流折現是{rating(d)}（{spct(d, 0)}），只看同業是{rating(c)}（{spct(c, 0)}）。"


@_w("advantest")
def _(m):
    """v0.8（2026-12-25）起：放空貼近中立界線，兩個評等並列；數字讀活頁簿。"""
    e = m.summ("重點觀察", "B", "EPS"); S = m.summ("重點觀察", "B", "SoC 測試機")
    j = m.r("Sens", "FY2027～FY2029 SoC 營收整段"); hi = m.N("重點觀察", "FY2027～FY2029 SoC 營收整段 +25% 的加權目標價", "Sens", f"F{j}")
    j2 = m.r("Sens", "FY2027 SoC 營收"); lo = m.N("重點觀察", "FY2027 SoC 營收只守住公司下半年速度的加權目標價", "Sens", f"E{j2}"); ul = m.calc("重點觀察", "FY2027 SoC 營收只守住公司下半年速度的上檔", lo / m.px - 1, "加權目標價 ÷ 現價 − 1")
    to = m.calc("重點觀察", "中立界線目標價", 0.75 * m.px, f"{m.px_cell} × 0.75"); up = m.calc("重點觀察", "到中立界線要多少", to / m.tp - 1, f"中立界線 ÷ {m.tp_cell} − 1")
    soc = m.calc("重點觀察", "變成中立要的 SoC 營收上修", (to - m.tp) / (hi - m.tp) * 0.25, "（中立界線 − 目標價）÷（+25% 案例目標價 − 目標價）× 25%")
    G = lambda key: m.N("重點觀察", key, "In", f"E{m.r('In', key, exact=True)}")
    k = G("cons_e27"); tc = m.calc("重點觀察", "FY2027、FY2028 每股盈餘都用市場共識的加權目標價", (m.tp_dcf + m.tp_cadj * k / m.eps_ntm) / 2, "（現金流折現＋同業比較 × 共識 ÷ 模型每股盈餘）÷ 2"); uc = m.calc("重點觀察", "FY2027、FY2028 每股盈餘都用市場共識的上檔", tc / m.px - 1, "加權目標價 ÷ 現價 − 1")
    h2 = m.calc("重點觀察", "FY2026 下半年 SoC 指引年化", (G("g_soc") - m.N("重點觀察", "SoC 營收 FY2026 第一季", "Q", "G4") - m.N("重點觀察", "SoC 營收 FY2026 第二季", "Q", "H4")) * 2, "（全年指引 − 第一季 − 第二季）× 2")
    hh = m.calc("重點觀察", "基準 FY2027 SoC 營收比公司下半年速度高多少", S[2] / h2 - 1, "基準 FY2027 SoC 營收 ÷ 下半年指引年化 − 1")
    near = f"在門檻上，中立與放空都站得住，不宜單獨作為方向依據。</b>目標價再高 {pct(up, 1)} 就變中立。" if 0 < up < 0.05 else f"評等是{m.rate}，離中立界線 {pct(up, 1)}。</b>"
    return (near + f"<br><b>偏放空：</b>基準 FY2027 SoC 測試機營收已比公司下半年速度高 {pct(hh, 0)}；只守住公司速度，目標價是 {fmt(lo, 0)}（{spct(ul, 0)}，{rating(ul)}）。<br>"
            f"<b>偏中立：</b>公司今年已兩次上修財測。每股盈餘改用市場共識 {fmt(k, 0)} 日圓（模型 {fmt(m.eps_ntm, 0)}）是 {fmt(tc, 0)}（{spct(uc, 0)}，{rating(uc)}）；SoC 營收整段高 {pct(soc, 1)}，或同業中位數由 {fmt(m.pe_peer, 1)} 升到 {fmt(_need(m, to), 1)} 倍，也變中立。<br>"
            + _cn_law(m) + _two_s(m) + "<b>")


@_w("amat")
def _(m):
    """v0.5（設備市場 v0.2、AGS 用公司說法、同業倍數共用表）起：中立是兩種估值方法一低一高的平均；原因寫兩法各自看到什麼、離放空多近、哪些條件會翻。"""
    import simple_cfg2 as C2
    e = m.summ("重點觀察", "B", "non-GAAP EPS"); rv = m.summ("重點觀察", "B", "營收"); i = 2027 - m.sy0
    j = m.r("Recon", "FY2027 non-GAAP EPS", exact=True)
    ce = m.N("重點觀察", "共識 FY2027 每股盈餘", "Recon", f"B{j}"); dce = m.N("重點觀察", "模型 FY2027 每股盈餘（基準）相對共識", "Recon", f"F{j}")
    g27 = m.calc("重點觀察", "FY2027 營收年增（基準）", rv[i] / rv[i - 1] - 1, "PL 摘要 營收 FY2027 ÷ FY2026 − 1")
    e28c = m.N("重點觀察", "共識 FY2028 每股盈餘", "In", f"E{m.r('In', 'cons_feps', exact=True)}")
    d28 = m.calc("重點觀察", "FY2028 每股盈餘低於共識", 1 - e[i + 1] / e28c, "1 − 基準 EPS ÷ 共識")
    q = [m.r("PL", "A. 市場", after=m.r("PL", "情境 B：設備市場")) + j for j in (1, 2, 3)]; wf = lambda c: sum(m.wb.raw("PL", f"{c}{j}") for j in q)
    judge(all("CY" in str(m.wb.raw("PL", f"A{j}")) for j in q), "應用材料設備市場三列的位置變了")
    mk = m.calc("重點觀察", "設備市場 2028 年增（基準）", wf("F") / wf("E") - 1, "PL 基準情境 A. 市場三列合計 CY2028 ÷ CY2027 − 1")
    sf = m.calc("重點觀察", "份額多 5% 的目標價", m.tp * (1 + next(h for n, l, h in m.tv if "份額係數" in n)), f"{m.tp_cell} ×（1＋Sens 該列）")
    return (f"獲利會成長，但兩種估值方法答案相反，平均起來是中立。現金流折現只有 {fmt(m.tp_dcf, 0)} 美元：基準情境的設備支出在\u20602027 年大增之後，2028、2029 年幾乎不再成長，每股盈餘停在 {fmt(e[i + 1], 1)}～{fmt(e[i + 2], 1)} 美元。"
            f"同業比較是 {fmt(m.tp_cadj, 0)} 美元，已照十年平均打 {fmt(m.rm, 2)} 折。"
            f"FY2027 營收年增 {spct(g27, 0)}，每股盈餘比共識 {fmt(ce, 2)} 美元低 {pct(-dce, 0)}；FY2028 低 {pct(d28, 0)}，主因是模型的設備市場 \u20602028 年只成長約 {pct(mk, 0)}。</b>{C2._two(m)}"
            f"<b>往上的條件比較弱：</b>公司說會「再次跑贏市場」，沒有放進基準；份額多 5% 是 {fmt(sf, 0)} 美元（{spct(m.U(sf))}），還是中立。<b></b>")


def _amd_edge(m):
    """毛利率取公司參考點或 HBM 推得值，評等是否不同；離放空界線是否在 5% 內。回傳那句提醒（不在門檻上就是空字串）。"""
    k = m.r("Sens", "2027 年起毛利率"); a, b = (rating(m.U(m.N("重點觀察", n, "Sens", f"{c}{k}"))) for n, c in (("毛利率照 HBM 漲價推得值的加權目標價", "C"), ("毛利率照公司參考點的加權目標價", "E")))
    near = abs(m.tp / (0.75 * m.px) - 1) < 0.05
    return "" if a == b and not near else f"在門檻上，{a}與{b}都站得住，不宜單獨作為方向依據。" if a != b else f"在門檻上，離放空界線不到 5%，不宜單獨作為方向依據。"


def _amd_rl(m):
    o = m.std_banner
    def banner(*a, **k):
        t = _amd_edge(m)
        return o(*a, **k).replace("<p>", f"<p><b>{t}</b>" if t else "<p>", 1)
    m.std_banner = banner
    return ()


@_w("amd")
def _(m):
    """v0.5：評等的理由改成毛利率與 2028 年後的成長；毛利率 55% 的結果讀 Sens 業務主因表（整本重算）。"""
    N, r = m.N, m.r
    rv = m.summ("重點觀察", "B", "營收"); i = 2027 - m.sy0
    g27 = m.calc("重點觀察", "2027 年營收年增（基準）", rv[i] / rv[i - 1] - 1, "PL 摘要 營收 2027 ÷ 2026 − 1")
    g28 = m.calc("重點觀察", "2028 年營收年增（基準）", rv[i + 1] / rv[i] - 1, "PL 摘要 營收 2028 ÷ 2027 − 1")
    j = r("Recon", "FY2027 毛利率 vs 公司參考點"); gm, gm0 = N("重點觀察", "模型 2027 年毛利率（基準）", "Recon", f"E{j}"), N("重點觀察", "公司毛利率參考點（2026 年第四季指引）", "Recon", f"B{j}")
    k = r("Sens", "2027 年起毛利率"); tlo, thi = N("重點觀察", "毛利率照 HBM 漲價推得值的加權目標價", "Sens", f"C{k}"), N("重點觀察", "毛利率照公司參考點的加權目標價", "Sens", f"E{k}")
    now = N("重點觀察", "相對倍數係數改現在 1.5 倍的加權目標價", "Sens", f"C{r('Sens', '相對倍數係數改 1.50')}"); wf = N("重點觀察", "認股權證全數計入的加權目標價", "Sens", f"C{r('Sens', '客戶認股權證 0.32')}")
    gm0m = N("重點觀察", "HBM 漲價推得的 2027 年毛利率（基準）", "PL", f"E{r('PL', '由下而上毛利率', nth=1)}")
    edge = m.calc("重點觀察", "放空界線目標價", 0.75 * m.px, f"{m.px_cell} × 0.75"); gap = m.calc("重點觀察", "目標價離放空界線", m.tp / edge - 1, f"{m.tp_cell} ÷ 放空界線 − 1")
    R = lambda v: rating(m.U(v))
    head = (_amd_edge(m) or f"評等是{m.rate}。") + "</b>"
    return (f"{head}目標價 {fmt(m.tp, 0)} 美元，{'只比' if abs(gap) < 0.05 else '比'}放空界線 {fmt(edge, 0)} 美元{hl(gap, 1)}。差別在 2027 年毛利率：公司只說第四季的 {pct(gm0, 0)} 是好的參考，照它算是 {fmt(thi, 0)} 美元（{R(thi)}）；"
            f"照 HBM 漲價推得的 {pct(gm0m, 0)} 算是 {fmt(tlo, 0)} 美元（{R(tlo)}）。基準取中間 {pct(gm, 0)}，是假設。"
            f"公司說 2027 年營收年增逾八成，模型已照下緣採用（{spct(g27, 0)}）；2028 年只再增 {pct(g28, 0)}。"
            f"<b>反方向也不穩：</b>同業溢價用現在的 1.5 倍、不用十年上限 2 倍，是 {fmt(now, 0)} 美元（{R(now)}）。客戶認股權證全數計入是 {fmt(wf, 0)} 美元（{R(wf)}）。"
            f"<b>兩種方法不一致：</b>只看現金流折現是{R(m.tp_dcf)}，只看同業比較是{R(m.tp_cadj)}。<b>")


@_w("auras")
def _(m):
    import rerun, stocklib
    _noA = m.calc("重點觀察", "不給樂觀情境權重的加權目標價", rerun.load("auras", m.tp, stocklib.judge)["noA"]["tp"], "整本重算：樂觀 0，基準與保守照原比例")
    kg = m.calc("重點觀察", "液冷營收 2028 ÷ 2026 − 1（基準）", yi(m, "液冷營收", 3) / yi(m, "液冷營收", 1) - 1, "PL 摘要 液冷營收 FY2028 ÷ FY2026 − 1")
    B = m.dcfS[1]
    return (f"液冷營收兩年 {spct(kg, 0)}；現價比基準情境的現金流價值{hl(m.calc('重點觀察', '現價相對基準情境現金流價值', m.px / B - 1, '現價 ÷ 基準情境現金流價值 − 1'))}，"
            f"上檔要靠樂觀情境與同業本益比；如果完全不給樂觀情境權重，目標價是 {fmt(_noA, 0)} 元（{spct(m.U(_noA))}，{rating(m.U(_noA))}，另行試算）。每架機櫃的液冷內容借自產業層估計，是最弱的假設。")


@_w("avgo")
def _(m):
    """v0.7 起：主因改為折現率與歷史折價倍數，不再寫成「2028 年營收大減」；數字一律讀模型。"""
    ai = m.summ("重點觀察", "B", "AI 半導體"); gm = m.summ("重點觀察", "B", "毛利率"); i = 2026 - m.sy0
    k = m.N("重點觀察", "自研晶片 2028 年顆數 ÷ 原始規劃（基準）", "In", f"E{m.r('In', 'uma28_B', exact=True)}")
    g = m.calc("重點觀察", "FY2028 AI 半導體營收年增（基準）", ai[i + 2] / ai[i + 1] - 1, "PL 摘要 AI 半導體 FY2028 ÷ FY2027 − 1")
    n = m.calc("重點觀察", "不打歷史折價時的上檔", (m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.tp_craw) / m.px - 1, f"（{m.wdcf_cell} × {m.dcf_cell} ＋ 其餘 × 未調整同業目標價）÷ {m.px_cell} − 1")
    return ("主軸：看空的理由是價格，不是營收會掉。"
            f"模型的 AI 半導體營收 FY2026 {fmt(ai[i] * 10, 0)} 億 → FY2027 {fmt(ai[i + 1] * 10, 0)} 億 → FY2028 {fmt(ai[i + 2] * 10, 0)} 億美元（{spct(g, 0)}）；"
            f"公司說法是 Q1 FY2027 260 億、FY2027 約 1,250 億；先前說 FY2028 約 2,300 億，第四季法說沒有重申。2028 年自研晶片顆數取原始規劃的 {pct(k, 0)}（假設：電力占比不變）。"
            f"目標價低於現價有兩個主因：一是現金流折現率 {pct(m.wacc, 1)}（跟著半導體股的高波動），二是同業本益比再乘 {fmt(m.rm, 2)}，"
            f"即過去十年的折價，大多來自 AI 占比還低的年份；拿掉折價，上檔是 {spct(n, 1)}（{rating(n)}）。"
            f"模型 FY2027 毛利率 {pct(gm[i + 1], 1)}，低於公司 Q1 指引約 71%：假設代購記憶體漲價在後面幾季才完全反映。")


@_w("crdo")
def _(m):
    e = m.summ("重點觀察", "B", "EPS"); i = 2026 - m.sy0
    g27 = m.calc("重點觀察", "FY2027 每股盈餘年增（基準）", e[i + 1] / e[i] - 1, "PL 摘要 EPS FY2027 ÷ FY2026 − 1")
    g28 = m.calc("重點觀察", "FY2028 每股盈餘年增（基準）", e[i + 2] / e[i + 1] - 1, "PL 摘要 EPS FY2028 ÷ FY2027 − 1")
    M = lambda n, c: m.N("重點觀察", n, "Method", c); R = lambda n, c: m.S("重點觀察", n, "Method", c)
    r29 = M("FY2029 營收年增（基準）", "C23"); buy = M("買進需要的同業倍數", "B18"); med = M("同業本益比中位數", "C25"); cl = m.N("重點觀察", "保守情境最大客戶流失比例", "In", f"E{m.r('In', 'closs_C', exact=True)}")
    cu, cuu, cur = M("自研晶片讀法的目標價", "B12"), M("自研晶片讀法對現價", "C12"), R("自研晶片讀法的評等", "D12")
    av, avu, avr = M("剔除 Broadcom 的目標價", "B11"), M("剔除 Broadcom 對現價", "C11"), R("剔除 Broadcom 的評等", "D11")
    dr, cr = R("只看現金流折現的評等", "D5"), R("只看同業比較的評等", "D6")
    j = m.r("Recon", "FY2028 EPS vs 共識"); de = m.N("重點觀察", "模型 FY2028 每股盈餘（基準）相對共識", "Recon", f"F{j}")
    alts = [x for x in (cur, avr) if x != m.rate]
    gate = f"在門檻上，{m.rate}與{alts[0]}都站得住，不宜單獨作為方向依據。" if alts else f"評等{m.rate}，換兩種讀法都不變。"
    m.gate = gate if alts else ""
    out = (f"{gate}</b>把營收中賣給自研晶片平台的部分改用較高的顆數係數，目標價是 {fmt(cu, 0)} 美元（{spct(cuu, 0)}，{cur}）；同業剔除規模差太多的 Broadcom 是 {fmt(av, 0)} 美元（{spct(avu, 0)}，{avr}）。"
           f"<br><b>兩種方法答案相反：</b>只看現金流折現是{dr}（{fmt(m.tp_dcf, 0)} 美元），只看同業比較是{cr}（{fmt(m.tp_cadj, 0)} 美元）。同業本益比中位數 {fmt(med, 1)} 倍，到 {fmt(buy, 1)} 倍就是買進。"
           f"<br><b>基本面：</b>現在成長很快，2Q27 營收年增 101.5%，基準每股盈餘 FY2027 {spct(g27, 0)}；但 FY2028 只剩 {spct(g28, 0)}，FY2029 營收 {spct(r29, 1)}。模型 FY2028 每股盈餘比共識{'低' if de < 0 else '高'} {pct(abs(de), 0)}，共識若對，評等會更高。"
           f"<br><b>風險：</b>最大客戶占 2Q27 營收 51%，保守情境已假設它從 FY2028 起少買 {pct(cl, 0)}。<b>")
    return out


def method_card(m, rows, note):
    """「兩種估值方法一不一致」表卡：數字讀個股模型的 Method 頁（讀法、目標價、對現價、評等）。"""
    N, S = (lambda n, c: m.N("表2b", n, "Method", c)), (lambda n, c: m.S("表2b", n, "Method", c))
    trs = [[nm, fmt(N(nm, f"B{r}"), m.pd), spct(N(nm + "對現價", f"C{r}"), 1), S(nm + "的評等", f"D{r}")] for r, nm in rows]
    lead = "不一致：" + "；".join(f"{x[0]}是<b>{x[3]}</b>（{x[1]}，{x[2]}）" for x in trs[1:4]) + "。" + note
    return card("t2b", "表 2b", "兩種估值方法一不一致？", lead, table(["讀法", f"目標價（{m.unit}）", "相對現價", "照評等規則"], trs), "第一列是模型採用的值；其餘是換一種讀法的結果，權重與其他假設不變。", "Method 頁。")


_T2 = "現金流折現：三個情境各值多少？"
PEER_OLD = "（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）"


def _insert_t2b(m, rows, note):
    """在表 2 之前插入表 2b；回傳 build() 用的替換函式。"""
    return ("@before:t2", method_card(m, rows, note))


def _repl_crdo(m):
    N = lambda n, c: m.N("表2b", n, "Method", c)
    buy, med = N("買進需要的同業倍數", "B18"), N("同業本益比中位數", "C25")
    return [_insert_t2b(m, [(4, "兩法各半（模型採用）"), (5, "只看現金流折現"), (6, "只看同業比較"), (7, "不做相對倍數調整"), (8, "營收不再成長的情境用較低本益比"), (9, "同上，較低本益比取低值"), (10, "同上，較低本益比取高值"),
                            (11, "同業剔除 Broadcom"), (12, "自研晶片用較高的顆數係數"), (13, "同上，但總量不變（輝達部分下修）")],
                        f"評等取決於同業本益比：中位數現在 {fmt(med, 1)} 倍，到 {fmt(buy, 1)} 倍就變買進。現金流折現低，是因為模型認為 FY2029 起營收不再成長；同業的倍數則是市場替還在成長的公司付的價格，所以兩個答案差很多。"
                        "自研晶片讀法把最大客戶以外的 49% 營收都當成賣給自研晶片平台，這個比重偏高，所以只並列、不進基準。"),
            (PEER_OLD, "（倍數＝收盤 ÷ 未來 12 個月每股盈餘，四家都是財報後的值；MACOM 由資料商的前瞻本益比反推）"),
            ("（用較早的前瞻每股盈餘按股價變動換算）", "（每股盈餘：四家都是財報後的值，MACOM 為反推）"),
            ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "；MACOM 財報後的共識原值要補。"),
            ("CY2028–29 顆數乘 In 頁 um28_C／um29_C；網通 CPO 情境 C（替代慢）；最大客戶流失部分採購（In 頁 closs_C）", "CY2028–29 顆數打折更多；網通 CPO 情境 C（替代慢）；最大客戶從 FY2028 起少買一半"),
            ("CY2028–29 顆數乘 In 頁 um28_B／um29_B", "CY2028–29 顆數打折")]


@_w("dell")
def _(m):
    """v0.3.0（3Q FY27 滾入）起：數字一律讀模型；公司說法標明。"""
    i = 2027 - m.sy0
    ai = m.summ("重點觀察", "B", "AI 伺服器營收"); aim = m.summ("重點觀察", "B", "AI 伺服器營業利益率"); e = m.summ("重點觀察", "B", "EPS")
    k28 = m.N("重點觀察", "情境 B CY2028 顆數 ÷ 原始顆數", "In", f"E{m.r('In', 'um28_B', exact=True)}")
    g_ai = m.N("重點觀察", "FY2027 AI 伺服器營收指引（公司）", "In", f"E{m.r('In', 'g_ai', exact=True)}")
    r28 = m.r('In', 'rel_28', exact=True)
    bk = float(re.search(r"AI 在手訂單 ([\d,]+) 億美元", m.S("重點觀察", "季末 AI 在手訂單（公司說法）", "In", f"H{r28}")).group(1).replace(",", "")) / 10
    isg = re.search(r"3Q FY27 ISG 營益率 ([\d.]+%)", m.S("重點觀察", "第三季 ISG 營益率（公司）", "In", f"H{m.r('In', 'isg_q4m', exact=True)}")).group(1)
    rel = m.N("重點觀察", "Dell 份額相對值 FY2028 ÷ FY2027", "In", f"E{r28}")
    ce = m.N("重點觀察", "共識 FY2028 每股盈餘", "In", f"E{m.r('In', 'c_eps28', exact=True)}")
    d28 = m.calc("重點觀察", "模型 FY2028 每股盈餘 ÷ 共識 − 1", e[i + 1] / ce - 1, "PL 摘要 EPS FY2028 ÷ In 頁 c_eps28 − 1")
    nx = m.calc("重點觀察", "不做歷史倍數打折的加權目標價相對現價", m.norm / m.px - 1, "（現金流折現＋未調整同業比較）÷ 2 ÷ 現價 − 1")
    return (f"主因是同業倍數：同業本益比中位數只有 {fmt(m.pe_peer, 1)} 倍，再照十年歷史乘 {fmt(m.rm, 2)}，同業比較只值 {fmt(m.tp_cadj, 0)} 美元；不乘這個折扣，加權上檔是 {spct(nx)}。"
            f"\u20602028 年 AI 部署放慢（基準顆數約為原始規劃的 {pct(k28, 0)}）是次要原因，影響的是 FY2029 以後。"
            f"第三季財報帶來的好消息已進模型：ISG 營益率 {isg}、全年 AI 伺服器指引上修到 {fmt(g_ai * 10, 0)} 億、在手訂單 {fmt(bk * 10, 0)} 億美元（公司說法），"
            f"模型 AI 伺服器營收 FY2028 {fmt(ai[i + 1] * 10, 0)} 億、FY2029 {fmt(ai[i + 2] * 10, 0)} 億美元，FY2028 份額假設與 FY2027 相同（相對值 {fmt(rel, 2)} [Assumed]）。"
            f"模型 FY2028 每股盈餘比共識{'低' if d28 < 0 else '高'} {pct(abs(d28), 0)}。" + near_txt(m))


@_w("dell_watch")
def _(m):
    """Dell「最需要觀察」：在手訂單能否轉成 FY2028 出貨（本頁計算）。"""
    g_ai = m.N("重點觀察", "FY2027 AI 伺服器營收指引（公司）", "In", f"E{m.r('In', 'g_ai', exact=True)}")
    q_ai = m.N("重點觀察", "9M FY27 AI 伺服器營收（實績）", "Q", f"C{m.r('Q', 'AI 伺服器（AI-Optimized')}")
    bk = float(re.search(r"AI 在手訂單 ([\d,]+) 億美元", m.S("重點觀察", "季末 AI 在手訂單（公司說法）", "In", f"H{m.r('In', 'rel_28', exact=True)}")).group(1).replace(",", "")) / 10
    bl = m.calc("重點觀察", "在手訂單扣第四季出貨後（十億美元）", bk - (g_ai - q_ai), "季末 AI 在手訂單（In 頁 rel_28 來源欄，公司說法）−（FY2027 AI 指引 − 9M 實績）")
    ai = m.summ("重點觀察", "B", "AI 伺服器營收")[2028 - m.sy0]
    return (f"在手訂單扣掉第四季出貨後約 {fmt(bl * 10, 0)} 億美元，{'多於' if bl > ai else '少於'}模型 FY2028 AI 伺服器營收（本頁計算），能否如期出貨；"
            "ISG 營業利益率能否守住第三季的水準；傳統伺服器在記憶體漲價高峰後的回落。")


@_w("disco")
def _(m):
    """v0.4（2026-12-25）起：放空的理由是折現率與同業倍數；會翻的條件寫在頁首。"""
    to = m.calc("重點觀察", "中立界線目標價", 0.75 * m.px, f"{m.px_cell} × 0.75"); up = m.calc("重點觀察", "到中立界線要多少", to / m.tp - 1, f"中立界線 ÷ {m.tp_cell} − 1")
    k = m.N("重點觀察", "市場共識 FY2027 每股盈餘", "In", f"E{m.r('In', 'cons_e27', exact=True)}")
    tc = m.calc("重點觀察", "改用市場共識每股盈餘的加權目標價", (m.tp_dcf + m.tp_cadj * k / m.eps_ntm) / 2, "（現金流折現＋同業比較 × 共識 ÷ 模型每股盈餘）÷ 2"); uc = m.calc("重點觀察", "改用市場共識每股盈餘的上檔", tc / m.px - 1, "加權目標價 ÷ 現價 − 1")
    g = m.calc("重點觀察", "改用市場共識後離中立界線多少", to / tc - 1, "中立界線 ÷ 該目標價 − 1")
    pe = {t: m.N("重點觀察", f"{t}前瞻本益比", "Val", f"C{m.r('Val', t)}") for t in ("東京威力科創", "Advantest")}
    mid = m.calc("重點觀察", "只用兩家財報後共識的同業倍數", sum(pe.values()) / 2, "（東京威力科創＋Advantest）÷ 2"); tm = m.calc("重點觀察", "只用兩家財報後共識的加權目標價", (m.tp_dcf + m.tp_cadj * mid / m.pe_peer) / 2, "（現金流折現＋同業比較 × 該倍數 ÷ 中位數）÷ 2"); um = m.calc("重點觀察", "只用兩家財報後共識的上檔", tm / m.px - 1, "加權目標價 ÷ 現價 − 1")
    return (f"模型是放空；但若相信市場共識的獲利，結論會很接近中立。</b>同業比較改用共識 FY2027 每股盈餘 {fmt(k, 0)} 日圓（模型 {fmt(m.eps_ntm, 0)}），目標價是 {fmt(tc, 0)}（{spct(uc, 0)}），離中立只差 {pct(g, 1)}。<br>"
            f"<b>看空的理由：</b>折現率 {pct(m.wacc, 1)} 和同業倍數，不是 HBM 暫歇。<br>"
            f"<b>翻成中立的條件：</b>目標價再高 {pct(up, 0)}，或同業中位數由 {fmt(m.pe_peer, 1)} 升到 {fmt(_need(m, to), 1)} 倍。中位數由 Kokusai 的舊共識決定；只用兩家有新共識的同業（{fmt(mid, 1)} 倍）是 {fmt(tm, 0)}（{spct(um, 0)}，{rating(um)}）。<br>"
            + _cn_law(m) + _two_s(m) + "<b>")


@_w("gce")
def _(m):
    d = _rel(m, m.tp_dcf, "現金流折現相對現價")
    sh = m.calc("重點觀察", "AI 相關占營收 2028（基準）", yi(m, "AI 相關營收", 3, 1) / yi(m, "營收", 3, 1), "PL 摘要 AI 相關營收 ÷ 營收 FY2028")
    one = m.calc("重點觀察", "倍數溢價不加時的上檔", (0.5 * m.tp_dcf + 0.5 * m.tp_cadj / m.rm) / m.px - 1, "（DCF × 50%＋同業比較 ÷ 相對倍數係數 × 50%）÷ 現價 − 1")
    h = m.r("Val", "公司", after=m.r("Val", "0.5 相對倍數調整"), exact=True); num = lambda v: isinstance(v, (int, float))
    yr = [[m.raw("Val", f"{c}{h + j}") for j in range(1, 7)] for c in "DEFGHIJKLM"]
    k = m.calc("重點觀察", "只比兩邊都有資料的年份：倍數溢價", statistics.median([v[0] / statistics.median([x for x in v[1:] if num(x)]) for v in yr if num(v[0])]), "Val 0.5 節：各年度本公司 ÷ 同業中位數，再取中位數（剔除停更年度）")
    two = m.calc("重點觀察", "溢價只取同年份時的上檔", (0.5 * m.tp_dcf + 0.5 * m.tp_cadj / m.rm * k) / m.px - 1, "（DCF × 50%＋同業比較 ÷ 相對倍數係數 × 同年份溢價 × 50%）÷ 現價 − 1")
    judge(rating(one) == rating(two) == "中立" and m.rate == "買進", "金像電「拿掉溢價或只取同年份都是中立」已不成立")
    g = gap(m, "dn")
    return (f"<b>這個評等靠「過去十年比同業貴 {fmt(m.rm, 2)} 倍」這個溢價撐住：不加溢價，上檔只剩 {spct(one, 0)}（{rating(one)}）。</b>"
            f"而且金像電 2018–2020 年的倍數資料停更、已剔除，同業那三年仍算在內；逐年比、只取兩邊都有資料的年份，溢價只有約 {fmt(k, 2)} 倍，上檔 {spct(two, 0)}（{rating(two)}）。"
            + (f"評等離{g[0]}界線只差目標價 {pct(g[1], 1)}，不宜單獨當成方向依據。" if g and g[1] < 0.05 else "")
            + f"AI 相關營收快速成長、2028 年占比 {pct(sh, 0)}，現價對模型獲利的本益比偏低；上檔大半來自同業比較，"
            + (f"現金流折現只略{'高' if d >= 0 else '低'}於現價（{spct(d, 0)}）。" if abs(d) < 0.1 else f"現金流折現比現價{hl(d)}。"))


@_w("innolight")
def _(m):
    from simple_cfg2 import _optwhy
    return _optwhy(m, "人民幣元")


def _inno_hook(m):
    from simple_cfg2 import _opthook
    return _opthook("innolight", un="人民幣元")(m)


def _inno_watch(m):
    from simple_cfg2 import _opt09, _B
    o = _opt09(m); e = _B(m, "EPS"); r = m.r("Recon", "FY2027 EPS vs 共識")
    c = m.N("重點觀察", "2027 年共識每股盈餘", "In", f"E{m.r('In', 'cons_eps27', exact=True)}")
    g = m.calc("重點觀察", "2027 年每股盈餘相對共識", e[2] / c - 1, "基準每股盈餘 ÷ 共識 − 1")
    judge((m.pe_peer >= o["pmin"]) == (m.rate == "買進"), f"最需要觀察的「同業中位數…倍，評等就到…」：買進線 {o['pmin']:.1f} 倍、現在 {m.pe_peer:.1f} 倍，和評等{m.rate}對不起來")
    return (f"2027 年訂單能不能兌現。公司說主要客戶訂單已基本覆蓋 2027 年（公司說法），模型 2027 年每股盈餘比共識低 {pct(-g, 0)}；若兌現，現金流價值會上調。"
            + (f"同業中位數低於 {fmt(o['pmin'], 1)} 倍（現在 {fmt(m.pe_peer, 1)} 倍），評等就到中立。" if m.rate == "買進" else f"同業中位數高於 {fmt(o['pmin'], 1)} 倍（現在 {fmt(m.pe_peer, 1)} 倍），評等才到買進。"))


@_w("kioxia")
def _(m):
    import nandnote as NN
    r, e = m.summ("重點觀察", "B", "營收"), m.summ("重點觀察", "B", "EPS")
    A, B, C = (m.N("重點觀察", f"情境 {s} 現金流價值", "Val", f"{c}{m.dcfS_row}") for s, c in zip("ABC", "BCD"))
    tpC = NN.snap_C(m)
    jx, jm, jp = m.r("Sens", "匯率 145／170"), m.r("Sens", "匯率 157（"), m.r("Sens", "NAND 價格")
    X = [(f"匯率 {a} 日圓{b}", m.N("表2b", f"匯率 {a} 的加權目標價", "Sens", f"{c_}{j_}")) for a, b, c_, j_ in (("157", "（公司第三季指引的假設）", "E", jm), ("161.6", "（12 月 23 日市價）", "F", jm), ("170", "", "F", jx))]
    X.append(("NAND 價格再低兩成", m.N("表2b", "NAND 價格 ×0.8 的加權目標價", "Sens", f"E{jp}")))
    fx = m.N("重點觀察", "匯率（基準）", "In", f"E{m.r('In', 'fx', exact=True)}")
    m.t2b, L = NN.lines(m, tpC, "匯率與價格各列是模型整本重算。", X, "")
    gap = m.calc("重點觀察", "離強力買進線還差", 1.5 * m.px / m.tp - 1, f"1.5 × {m.px_cell} ÷ 加權目標價 − 1")
    if abs(gap) < 0.05:
        m.gate = (f"在門檻上（離強力買進只差 {pct(gap, 1)}" if gap > 0 else f"在門檻上（目標價再低 {pct(-gap, 1)} 就降為買進") + "），買進與強力買進都站得住；看多的方向可以依據。"
    a_, b_ = (X[1][1], 161.6) if gap > 0 else (X[0][1], 157.0)   # 匯率翻轉點：用同方向最近的整本重算值線性內插
    fxe = m.calc("重點觀察", "評等翻轉的匯率（內插）", fx + (1.5 * m.px - m.tp) * (b_ - fx) / (a_ - m.tp), "基準與最近一個匯率試算之間線性內插到 1.5 × 現價")
    c = L["價格落在保守情境（三情境權重全給保守）"]
    b = m.calc("重點觀察", "現價對基準情境現金流價值", m.px / B - 1, f"{m.px_cell} ÷ Val 基準 − 1")
    dr = m.calc("重點觀察", "基準營收 FY2028 ÷ FY2027 − 1", r[3] / r[2] - 1, "PL 摘要 營收"); de = m.calc("重點觀察", "基準每股盈餘 FY2028 ÷ FY2027 − 1", e[3] / e[2] - 1, "PL 摘要 EPS")
    pe = m.calc("重點觀察", "現價 ÷ FY2027 每股盈餘", m.px / e[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
    return (f"獲利會大跌，但股價跌得更多。模型已假設 FY2028 營收 {spct(dr, 0)}、每股盈餘 {spct(de, 0)}，基準情境的現金流價值 {fmt(B, 0)} 日圓仍高於現價。</b>"
            f"<br><b>市場怎麼定價：</b>現價只有 FY2027 每股盈餘的 {fmt(pe, 1)} 倍，比基準情境低 {pct(-b, 0)}，往保守情境（{fmt(C, 0)} 日圓）靠；市場在定價 NAND 大跌（推論）。"
            f"<br><b>我們差在哪裡：</b>同意價格 \u20602027 年起轉跌，但不把保守情境當成最可能的結果；這是判斷，沒有實證。"
            f"<br><b>匯率：</b>用 {fmt(fx, 0)} 日圓，介於上半年實際平均（160、161）與 12 月 23 日市價 161.6 之間；公司第三季指引用 157，是保守假設。" + (f"約 {fmt(fxe, 1)} 以上就變強力買進。" if gap > 0 else f"約 {fmt(fxe, 1)} 以下就降為買進。") +
            f""
            f"<br><b>風險：</b>{NN.SHORT}{fmt(c[0], 0)} 日圓（{spct(c[1], 0)}），{c[2]}。<b>")


def _gce_head(m):
    """頁首第一句：買進靠歷史溢價撐著、離中立很近。"""
    g = gap(m, "dn"); raw = m.calc("橫幅", "同業比較不加歷史溢價的目標價", 0.5 * m.tp_dcf + 0.5 * m.tp_craw, "DCF × 50%＋未調整同業目標價 × 50%")
    if m.rate != "買進" or not g or g[1] >= 0.05 or rating(m.U(raw)) != "中立":
        return ""
    return f"<b>在門檻上，買進與中立都站得住，不宜單獨作為方向依據。</b>目標價再低 {pct(g[1], 1)} 就變中立；同業比較若不加「過去十年比同業貴 {fmt(m.rm, 2)} 倍」的溢價，目標價是 {fmt(raw, 0)} 元（{spct(m.U(raw))}，中立）。"


def _mrvl_head(m):
    g = gap(m, "dn")
    return f"<b>在門檻上，放空與{g[0]}都站得住；方向比級別可靠。</b>目標價再低 {pct(g[1], 1)} 就變{g[0]}，往上到中立要再高 {pct(gap(m, 'up')[1], 0)}。" if g and g[1] < 0.05 else ""


@_w("mrvl")
def _(m):
    """v0.5 起：數字一律讀模型；公司說法標明。"""
    dc = m.summ("重點觀察", "B", "資料中心"); gm = m.summ("重點觀察", "B", "毛利率"); rv = m.summ("重點觀察", "B", "營收"); i = 2028 - m.sy0
    g = m.calc("重點觀察", "FY2028 資料中心營收年增（基準）", dc[i] / dc[i - 1] - 1, "PL 摘要 資料中心 FY2028 ÷ FY2027 − 1")
    n = m.calc("重點觀察", "不打歷史折價時的上檔", (m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.tp_craw) / m.px - 1, f"（{m.wdcf_cell} × {m.dcf_cell} ＋ 其餘 × 未調整同業目標價）÷ {m.px_cell} − 1")
    return (f"主軸：成長是真的，但現價要求公司的 FY2028 展望全部兌現後還要繼續成長。模型 FY2028 資料中心營收 {fmt(dc[i] * 10, 0)} 億美元（{spct(g, 0)}），"
            f"總營收 {fmt(rv[i] * 10, 0)} 億；公司說法是資料中心約倍增、總營收逾 220 億。差在光互連：模型假設資料中心季增由過去四季平均約 20% 減半到約 10%，公司說會再倍增。"
            f"毛利率模型 {pct(gm[i], 1)}，公司說 59–60%。"
            f"目標價低於現價的主因是現金流折現率 {pct(m.wacc, 1)}，以及同業本益比再乘 {fmt(m.rm, 2)}（過去十年相對同業的折價）；拿掉折價，上檔是 {spct(n, 1)}（{rating(n)}）。"
            "同業中位數現在就是 Broadcom 一家的倍數，兩檔會一起動。Lumentum 併購未完成，未納入模型。")


def _umc_repl(m):
    """聯電（2026-12-25）：同業倍數已改未來 12 個月盈餘、補財報後外部預估、兩種估值方法一不一致。"""
    U = lambda v: v / m.px - 1
    avg = m.calc("一致性", "不做歷史倍數調整的加權目標價", m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.tp_craw, f"{m.wdcf_cell} × {m.dcf_cell} ＋（1 − 權重）× {m.craw_cell}")
    rows = [("模型：兩法各半", m.tp), ("只看現金流折現", m.tp_dcf), ("只看同業比較（加歷史倍數調整）", m.tp_cadj), ("不做歷史倍數調整，兩法各半", avg)]
    # 售價試算（2026-12-25 以整本活頁簿重算；基準列讀模型）
    near = " <b>評等卡在門檻上：</b>" + "；".join(f"2027 年售價年增 {a} 是 {fmt(v, 1)} 元（{rating(U(v))}）" for a, v in (("5%", 60.3), ("6%", 61.3), ("7%", 62.2), ("9%（採用）", m.tp), ("10%（公司說法）", 65.0))) + "。也就是 2027 年售價要漲到約 7%，中立才成立（售價各列為另行試算）。"
    judge(abs(m.tp / 64.07 - 1) < 0.005, f"聯電售價與匯率試算是目標價 64.07 元時整本重算的，現在是 {m.tp:.2f}，要重跑")
    rt = lambda v: rating(U(v))
    t = tcard("t0b", "表 1a", "兩種估值方法一不一致？",
              f"<b>{'一致' if rt(m.tp_dcf) == rt(m.tp_cadj) else '不一致'}。</b>只看現金流折現是{rt(m.tp_dcf)}（{spct(U(m.tp_dcf))}），只看同業比較是{rt(m.tp_cadj)}（{spct(U(m.tp_cadj))}）；同業法若不打對折，加權是 {fmt(avg, 0)} 元（{spct(U(avg))}），{rt(avg)}。也就是評等偏低的來源是那個對折，不是獲利預估。" + near,
              table(["做法", "目標價（元）", "相對現價", "照評等規則"], [[nm, fmt(v, 0), spct(U(v)), rt(v)] for nm, v in rows]),
              f"方法權重（各半）與歷史倍數係數的下限 0.50 是全庫共同的規則。打對折後的目標本益比約 {fmt(m.pe_peer * m.rm, 1)} 倍，略低於聯電自己十年裡最低的年度中位數 7.9 倍；改用 7.9 倍約 {_umc79(m)}。", "Val 目標價彙總各列、相對倍數調整係數；In 權重。")
    R = lambda c: m.wb.raw("Recon", c)
    ext = [["2027 年每股盈餘（基準）對 Yahoo 共識（11-17，財報後）", f"{fmt(R('B18'), 1)} 元", f"{fmt(R('C18'), 1)} 元", f"模型{'高' if R('D18') > 0 else '低'} {pct(abs(R('D18')), 0)}"],
           ["2027 年每股盈餘（基準）對 高盛（12-14，媒體轉述）", f"{fmt(R('B19'), 1)} 元", f"{fmt(R('C19'), 1)} 元", f"模型{'高' if R('D19') > 0 else '低'} {pct(abs(R('D19')), 0)}；高盛目標價 {fmt(R('C20'), 0)} 元、中立"],
           ["2027 年每股盈餘（基準）對 2026 年扣除一次性業外", f"{fmt(R('B21'), 1)} 元", f"{fmt(R('C21'), 1)} 元", f"本業成長 {pct(R('D21'), 0)}"]]
    tr = "".join("<tr>" + "".join(f"<td>{x}</td>" for x in r) + "</tr>" for r in ext)
    import re as _re
    wv = str(m.wb.raw("Coord", "B30")).strip(); sv = _re.search(r"Siliconomics (v[\d.]+)", " ".join(str(m.wb.raw("Coord", f"A{k}") or "") for k in range(3, 16))).group(1)
    J = "\u2060"
    return [('<section class="card" id="c1">', t + '<section class="card" id="c1">'),
            ("<tr><td class=\"\">加權目標價 對 市場共識目標價</td>", tr + "<tr><td class=\"\">加權目標價 對 市場共識目標價</td>"),
            (f"Wattonomics v0.4.0 的新 GW 已出來，Siliconomics v0.23 已跟著下修 {J}2028 年與 {J}2029 年的基準（2026-12-16），本頁讀的是重建後的模型；兩層之間仍有差距，所以另一側讀數照舊並列。", f"兩層之間仍有差距（本頁讀 Siliconomics {sv}、Wattonomics {wv}），所以另一側讀數照舊並列。"),
            ("倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變", "股價 ÷ 未來 12 個月共識每股盈餘；盈餘是第三季財報後的共識，世界先進 12 月 24 日讀取、其餘 11 月 17 日"),
            ("（用較早的前瞻每股盈餘按股價變動換算）", "（股價日；盈餘為第三季財報後的共識，換成未來 12 個月）"),
            ("共識目標價與外部預估不是現價日的資料；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", f"市場共識目標價 {fmt(m.tp_cons, 0)} 元是 10 月 8 日的，早於財報與股價回落；較新的是高盛 12 月 14 日的 {fmt(R('C20'), 0)} 元（中立，媒體轉述）。預設：下次全面更新時重抓共識。"),
            ("的資料，當時股價與現在不同，只能粗略對照。", f"的資料，早於財報與股價回落，只能粗略對照；較新的高盛（12 月 14 日，媒體轉述）是 {fmt(R('C20'), 0)} 元、中立。"),
            ("（一個對照來源）", f"（10 月 17 日的單一來源，早於財報）；和財報後的預估比，比 Yahoo 共識高 {pct(R('D18'), 0)}、比高盛低 {pct(-R('D19'), 0)}")]


@_w("umc")
def _(m):
    e = m.summ("重點觀察", "B", "EPS"); A, B = m.dcfS[0], m.dcfS[1]
    sh = m.calc("重點觀察", "AI 相關占營收 2028（基準）", yi(m, "AI 相關營收", 3, 1) / yi(m, "營收", 3, 1), "PL 摘要 AI 相關營收 ÷ 營收 FY2028")
    where = (f"現價 {fmt(m.px, 0)} 元介於基準 {fmt(B, 0)} 元與樂觀 {fmt(A, 0)} 元之間、較靠近{'基準' if m.px - B < A - m.px else '樂觀'}，要支撐現價需部分相信漲價（推論）" if B <= m.px <= A
             else f"現價 {fmt(m.px, 0)} 元{m.pos()[0]}")
    g = gap(m, "dn")
    return (f"主因是同業比較法被歷史倍數打了對折。</b>聯電過去十年的本益比只有同業的 0.47 倍，模型取 {fmt(m.rm, 2)} 倍，同業法由 {fmt(m.tp_craw, 0)} 元變成 {fmt(m.tp_cadj, 0)} 元；現金流折現 {fmt(m.tp_dcf, 0)} 元則和現價差不多。"
            f"本業是成長的：2026 年每股盈餘 {fmt(e[1], 1)} 元含大筆一次性業外收益，扣掉約 5.4 元，2027 年模型 {fmt(e[2], 1)} 元。"
            f"公司說 2027 年售價約漲一成，模型基準用 +9%（扣掉已另外列出的 AI 相關與產品組合約 1 個百分點），2028 年起持平；稼動率 2027 年 90%、2028 年 87%。"
            f"AI 相關（模型只計矽中介層、矽光子等新業務）到 2028 年約占營收 {pct(sh, 0)}；公司自己說的「2029 年超過四分之一」定義較寬，兩者不能直接比。"
            + (f"評等離{g[0]}邊界只差目標價約 {pct(g[1], 1)}：2027 年售價若只漲 6% 上下，或新台幣升到 31.6 元，就變{g[0]}，所以不宜單獨當成方向依據。" if g and g[1] < 0.08 else "") + "<b>")


@_w("unimicron")
def _(m):
    sh = [yi(m, "AI 載板", i, 1) / yi(m, "營收", i, 1) for i in (1, 2, 3, 4)]
    lo, hi = m.calc("重點觀察", "AI 載板占營收 2026–2029 最低（基準）", min(sh), "PL 摘要 AI 載板 ÷ 營收"), m.calc("重點觀察", "AI 載板占營收 2026–2029 最高（基準）", max(sh), "PL 摘要 AI 載板 ÷ 營收")
    e = m.summ("重點觀察", "B", "EPS"); pe = m.calc("重點觀察", "現價 ÷ 2027 年每股盈餘（基準）", m.px / e[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
    sc = scen_txt(m, "unimicron"); g = gap(m, "up"); up_names = flips_to(m, g[0], 2) if g else ""
    return ("我們對 AI 硬體「年新增量」偏空，欣興是最直接受影響的個股之一（推論）：" f"AI 載板占營收 {pct(lo, 0)}–{pct(hi, 0)}，需求的大宗跟加速器顆數走。"
            f"模型基準 2028 年起顆數打折，AI 載板營收由 2027 年 {fmt(yi(m, 'AI 載板', 2), 0)} 億降到 2028 年 {fmt(yi(m, 'AI 載板', 3), 0)} 億，擴產的折舊卻照樣增加，每股盈餘 2027 年 {fmt(e[2], 1)} → 2028 年 {fmt(e[3], 1)} 元。"
            f"現價 {fmt(m.px, 0)} 元是 2027 年每股盈餘的 {fmt(pe, 1)} 倍，{m.pos()[0]}，等於市場在定價 ABF 缺貨漲價延續（推論）。"
            + (sc + "；" if sc else "") + (f"往上到{g[0]}邊界要目標價再多 {pct(g[1], 1)}" + (f"；換成{up_names}任一項，評等就變{g[0]}" if up_names else "") + "。" if g else ""))


@_w("ter")
def _(m):
    e = m.summ("重點觀察", "B", "EPS"); i = 2026 - m.sy0
    pe_n = m.calc("重點觀察", "現價 ÷ 12 個月後前瞻每股盈餘", m.px / m.eps_ntm, f"{m.px_cell} ÷ 12 個月後前瞻每股盈餘")
    pe27 = m.calc("重點觀察", "現價 ÷ 2027 年每股盈餘（基準）", m.px / e[i + 1], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
    A = m.dcfS[0]; sc = scen_txt(m, "ter"); g = gap(m, "dn"); dn_names = flips_to(m, g[0], 3) if g else ""
    return ("測試機是 AI 硬體裡量下修後仍有空間的一環（推論）：Advantest 稱每顆晶片的測試時間隨複雜度上升（未給倍數，Advantest 模型用假設係數處理），SoC 與記憶體測試機市場（讀 Advantest 模型）2027 年仍成長，"
            f"基準每股盈餘 2026 年 {fmt(e[i], 2)} → 2027 年 {fmt(e[i + 1], 2)} 美元。"
            f"上檔全靠同業比較：現價是 12 個月後每股盈餘的約 {fmt(pe_n, 0)} 倍（2027 年每股盈餘的 {fmt(pe27, 1)} 倍），{'低於' if pe_n < m.pe_peer else '高於'}同業前瞻本益比中位數 {fmt(m.pe_peer, 0)} 倍"
            + ("，泰瑞達十年倍數又高於同業" if m.tp_cadj > m.tp_craw else "") + "；現金流折現連樂觀情境都" + (f"低於現價（{spct(_rel(m, A, '樂觀情境現金流價值相對現價'), 0)}）" if A < m.px else "高於現價") + "，所以這是「倍數便宜」而不是「現金流便宜」（推論）。"
            + f"基準每股盈餘 2027 到 2029 年兩年合計只成長 {pct(m.calc('重點觀察', '每股盈餘 2029 ÷ 2027 − 1（基準）', e[i + 3] / e[i + 1] - 1, 'PL 摘要 EPS'), 0)}（{fmt(e[i + 1], 1)} → {fmt(e[i + 3], 1)} 美元），同業法卻用成長期的倍數，兩個方法才會一高一低。"
            + (f"評等離{g[0]}還差目標價 {pct(g[1], 1)}：" if g else "") + (sc + "；" if sc else "") + (f"換成{dn_names}任一項，也會變{g[0]}。" if dn_names else ""))


@_w("wus")
def _(m):
    u = m.summ("重點觀察", "B", "需求面 ÷ 產能上限", "DEFG")
    judge(u[1] >= 1 and u[2] >= 1 and u[3] < 1, f"「2027、2028 年需求比產能高、2029 年低於產能」：現在是 {u[1]:.2f}、{u[2]:.2f}、{u[3]:.2f} 倍，這段要改寫")
    judge(m.rate == "買進" and rating(m.U(m.tp_dcf)) == "中立", "滬電「評等靠同業比較」只適用買進、現金流折現單獨是中立")
    e = m.summ("重點觀察", "B", "EPS", "DEFG"); at = lambda t: next(r_ for r_ in range(1, 60) if str(m.wb.raw("Sens", f"A{r_}") or "").strip() == t)
    cl = next(c for c in "GHIJKLMNO" if str(m.wb.raw("Sens", f"{c}{at('案例')}") or "").strip() == "FY2028 EPS 相對基準")
    late, price = (m.N("重點觀察", f"{t}：2028 年每股盈餘相對基準", "Sens", f"{cl}{at(t)}") for t in ("擴產延遲", "價格回落快"))
    i_ = m.r("In", "fpe", exact=True); fpe = m.N("重點觀察", "前瞻本益比（共識口徑，換算到現價日）", "In", f"E{i_}")
    j_ = m.r("Val", "勝宏"); vg = m.N("重點觀察", "勝宏前瞻本益比", "Val", f"C{j_}")
    sc = scen_txt(m, "wus"); d = _rel(m, m.tp_dcf, "現金流折現相對現價"); g = gap(m, "dn")
    keep = sc and "延後情境上檔" in sc and sc.split("持續偏低")[0].count("仍是")
    return ("主軸：上檔來自本益比低，不是來自長期成長。"
            f"基準情境的全部需求（AI 與非 AI 合計），2027、2028 年還比產能高 {pct(u[1] - 1, 0)}、{pct(u[2] - 1, 0)}，2029 年反過來比產能低 {pct(1 - u[3], 0)}（模型推論；每 GW 金額與產能指數都是假設）。"
            f"所以每股盈餘 2027 年 {fmt(e[1], 1)}、2028 年 {fmt(e[2], 1)}、2029 年 {fmt(e[3], 1)} 元，2028 年就到頂。"
            + (sc + ("；延後情境評等不變，主要因為同業比較用 12 個月後的每股盈餘、大半落在沒被縮放的 2028 年。" if keep else "。") if sc else "")
            + "證據：第三季營收年增 90%、毛利率 46.4%（2025 年 34.3%），公司稱產能滿、訂單充沛（公司說法）。"
            f"市場面：同為共識前瞻口徑，滬電 {fmt(fpe, 1)} 倍、同業中位數 {fmt(m.pe_peer, 1)} 倍、勝宏 {fmt(vg, 1)} 倍；市場可能擔心擴產後的價格（推論）。"
            f"風險：上檔主要來自同業比較，只看現金流折現約 {fmt(m.tp_dcf, 0)} 元（{spct(d, 0)}，{rating(d)}）；相對基準情境，擴產延遲使 2028 年每股盈餘少 {pct(-late, 0)}、價格回落快少 {pct(-price, 0)}；價格指數借用勝宏模型，滬電沒有揭露自己的價格。"
            + (f"評等離{g[0]}界線只差目標價約 {pct(g[1], 1)}，讀成買進與強力買進之間較合適。" if g and g[1] < 0.05 else ""))


def _kaori_why(m):
    e = m.summ("重點觀察", "B", "EPS", "DEFG"); g = gap(m, "up")
    judge(e[2] / e[0] > 1.85 and m.px > m.dcfS[0], "高力「每股盈餘兩年近倍增」「比樂觀情境的現金流價值還貴」不成立了")
    need = ""
    for a, v, r_ in m.flips:   # 試算幅度夠大就會過線的那一項：按比例算出剛好過線要多少
        k = re.search(r"高 ?(\d+)%$", a)
        if g and r_ == g[0] and k and v > m.tp:
            x = m.calc("重點觀察", f"剛好回到{g[0]}需要的幅度（{a}）", int(k[1]) / 100 * (m.up_b[1] - m.tp) / (v - m.tp), f"{k[1]}% ×（{g[0]}界線 − 目標價）÷（該案例目標價 − 目標價），線性估算")
            need = f"，{a.split('：')[-1][:k.start() - len(a)]}只要高約 {pct(x, 0)} 就變回{g[0]}（線性估算；圖 1b 試的是高 {k[1]}%）"
            break
    return ("液冷與燃料電池零件的成長已在模型內，每股盈餘兩年近倍增，但現價對 2027 年獲利的本益比仍高，比樂觀情境的現金流價值還貴。"
            + (f"每股盈餘 2028 年 {fmt(e[2], 1)} 元之後，2029 年降到 {fmt(e[3], 1)} 元。" if e[3] < e[2] else "")
            + (f"看空的方向比級別可靠：離{g[0]}線只差目標價 {pct(g[1], 1)}" + need + f"；只看現金流折現是 {fmt(m.tp_dcf, 0)} 元（{rating(m.U(m.tp_dcf))}），只看同業比較是 {fmt(m.tp_cadj, 0)} 元（{rating(m.U(m.tp_cadj))}）。" if g and g[1] < 0.05 else ""))


def _cap_years(m):
    """基準情境 2027–2029 年的營收由產能還是需求決定（需求 ÷ 產能上限大於 100% ＝產能決定）。"""
    u = m.summ("限制", "B", "需求面 ÷ 產能上限", "".join(chr(ord("C") + y - m.sy0) for y in (2027, 2028, 2029)))
    cap, dem = ([str(y) for y, v in zip((2027, 2028, 2029), u) if (v > 1) == k] for k in (True, False))
    t = [f"{'、'.join(cap)} 年由產能決定"] if cap else []
    if dem:
        t.append(f"{dem[0]} 年起由需求決定" if int(dem[0]) == 2030 - len(dem) else f"{'、'.join(dem)} 年由需求決定")
    return f"模型的基準情境裡，營收 {'，'.join(t)}。"


def _wus_edge(m):
    """頁首第一句：評等靠哪一個方法（板價反向數字由 rerun.py 整本重算）。"""
    import rerun
    lo = m.calc("頁首", "板價每年比假設多跌一成的加權目標價", rerun.load("wus", m.tp, judge)["pp_cum"]["tp"], "整本重算：價格指數 2027–2029 年 × 0.9／0.81／0.729")
    neu, d = m.px * 1.25, m.px * 1.5 / m.tp - 1
    judge(m.rate == "買進" and rating(m.U(m.tp_dcf)) == "中立", "滬電頁首「買進靠同業比較撐著」只適用買進、現金流折現單獨是中立")
    return (f"<b>{m.rate}，但靠同業比較撐著。</b>只看現金流折現是 {fmt(m.tp_dcf, 0)} 元（{rating(m.U(m.tp_dcf))}）。離強力買進還差 {pct(d, 1)}，往下少 {pct(1 - neu / m.tp, 1)} 就變中立；電路板價格若每年比假設多跌一成，目標價是 {fmt(lo, 0)} 元（{rating(m.U(lo))}，另行試算）。")


def _adv_edge(m):
    """頁首第一句：貼著放空與中立的界線（離界線的距離與翻轉條件在同段「評等邊界」與重點觀察）。"""
    return "<b>在門檻上，放空與中立都站得住，不宜單獨作為方向依據。</b>" if abs(m.px * 0.75 / m.tp - 1) < 0.05 else ""


def _vcase(m, lab, nm):
    """vrt：Sens 組合案例的加權目標價、上檔、評等（整本重算）。"""
    j = m.r("Sens", lab); v = m.N("重點觀察", nm, "Sens", f"C{j}")
    return v, m.calc("重點觀察", nm + "：上檔", v / m.px - 1, f"Sens!C{j} ÷ {m.px_cell} − 1"), rating(m.U(v))


def _vrt_hook(m):
    """頁首第一段：照跨檔裁定 16 寫明換一種合理讀法評等會不會變。"""
    fin = m.finish
    def finish(title, sub, banner, tiles, obs, body, argv):
        co, u10 = _vcase(m, "長期路徑改採公司 2030 年目標", "採公司 2030 年目標的加權目標價"), _vcase(m, "設施市場 2028–2032 年全部高 10%", "設施市場高 10% 的加權目標價")
        alt = [x[2] for x in (co, u10) if x[2] != m.rate]
        head = f"<b>在門檻上，{m.rate}與{alt[0]}都站得住，不宜單獨作為方向依據。</b>" if alt else f"<b>評等是{m.rate}。</b>"
        b = (f"<p>{head}Vertiv 目標價 <b>{fmt(m.tp, 0)} 美元（{spct(m.up)}）</b>，{m.rate}；現價 {fmt(m.px, 0)}（{m.px_date}）。採公司 2030 年目標是 {fmt(co[0], 0)} 美元（{co[2]}），設施市場高一成是 {fmt(u10[0], 0)}（{u10[2]}）。"
             f"現金流折現 {fmt(m.tp_dcf, 0)}、同業比較 {fmt(m.tp_cadj, 0)}。</p>")
        return fin(title, sub, b, tiles, obs, body, argv)
    m.finish = finish
    return ()


@_w("vrt")
def _(m):
    """v0.2.0（2026-12-25）起：放空由現金流折現撐住；長期路徑三種並列，數字讀 Sens 組合案例與 Units。"""
    v, u, ra = _vcase(m, "長期路徑改採公司 2030 年目標", "採公司 2030 年目標的加權目標價")
    wv, wu, wr = _vcase(m, "2031–2032 年設施市場照 Wattonomics 原路徑", "照上游原路徑的加權目標價")
    rv = m.summ("重點觀察", "B", "營收"); raw = m.calc("重點觀察", "不做歷史倍數調整的加權目標價", (m.tp_dcf + m.tp_craw) / 2, "（現金流折現＋未調整同業比較）÷ 2")
    r30 = m.N("重點觀察", "2030 年營收（基準）", "PL", f"H{m.r('PL', '營收', exact=True, nth=1)}")
    j = m.r("Units", "可及市場年增", exact=True); g31, g32 = (m.N("重點觀察", f"上游原路徑設施市場年增 {y}", "Units", f"{c}{j}") for y, c in ((2031, "I"), (2032, "J")))
    flat = m.N("重點觀察", "2031–2032 年走法開關（1＝持平）", "In", f"E{m.r('In', 'mk_lt', exact=True)}")
    judge(flat == 1, "「2031–2032 年改成持平」：模型的走法開關已不是持平")
    rd, rc = rating(m.U(m.tp_dcf)), rating(m.U(m.tp_cadj))
    return (f"現價要靠更高的長期營收撐著。基準營收 2028 年 {fmt(rv[3] * 10, 0)} 億美元、2030 年 {fmt(r30 * 10, 0)} 億；公司的目標是 2030 年約 260 億，這是最大的分歧。</b>"
            f"<br><b>終值建在哪一年（假設）：</b>上游資料中心層的設施市場 2031 年 {spct(g31)}、2032 年 {spct(g32)}，但上游註明 2032 年偏低是假設造成、不是證據，所以這裡改成持平。三種走法："
            f"照上游 {fmt(wv, 0)} 美元（{spct(wu)}，{wr}）；持平 {fmt(m.tp, 0)}（{spct(m.up)}，{m.rate}，採用）；照公司 2030 年目標 {fmt(v, 0)}（{spct(u)}，{ra}）。"
            f"<br><b>兩種估值方法{'一致' if rd == rc else '不一致'}：</b>只看現金流折現 {fmt(m.tp_dcf, 0)} 美元是{rd}；只看同業 {fmt(m.tp_cadj, 0)} 美元是{rc}；"
            f"同業比較不做歷史倍數調整時，加權 {fmt(raw, 0)} 美元，{rating(m.U(raw))}。<b>")


# seg＝圖 6 的分部（顯示名, 摘要列標籤）；charts＝專屬模組的三情境圖（圖號, 問句, 摘要列標籤, 單位, 倍率, 小數位, 說明）
def _rd(m, v):
    """一個讀法的目標價寫成「目標價、上檔、評等」。"""
    return f"{fmt(v, m.pd)} {m.unit}（{spct(m.U(v))}，{'仍是' if rating(m.U(v)) == m.rate else ''}{rating(m.U(v))}）"


def _vis_case(m, lab):
    return m.N("限制", f"{lab} 加權目標價", "Sens", f"I{m.r('Sens', lab, exact=True)}")


def _vis_life(m):
    return (f"VSMC 的折舊年限公司沒有揭露，模型用 {fmt(m.N('限制', '設備折舊年限', 'In', 'E62'), 0)} 年（合理範圍 5–10 年）；"
            f"5 年是 {_rd(m, _vis_case(m, '設備年限 5 年'))}、10 年是 {_rd(m, _vis_case(m, '設備年限 10 年'))}。")


def _vis_pre(m):
    return f"客戶預付款 489 億元依個股規格視為類債務、從現金扣除；不扣除時是 {_rd(m, _vis_case(m, '客戶預付款 489 億元不扣除'))}。"


def _vis_e27(m):
    """同業比較法改用 2027 年每股盈餘（情境加權）時的加權目標價。"""
    e = sum(w * max(0, m.summ("限制", s, "EPS")[2]) for w, s in zip(m.wS, "ABC"))
    v = m.calc("限制", "加權目標價（同業比較改用 2027 年每股盈餘）", m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.pe_peer * m.rm * e, "Val 權重 × 兩法（同業中位數 × 係數 × FY2027 情境加權 EPS）")
    return f"話是 {_rd(m, v)}。"


def _umc_fx(m):
    """匯率換讀：用 Sens 匯率低／高兩點線性估算。"""
    a, b = (m.r("Sens", f"匯率：{k}") for k in ("低", "高"))
    lo, base, hi = (m.N("限制", f"匯率（{k}）", "In", f"{c}5") for k, c in (("低", "D"), ("基準", "E"), ("高", "F")))
    vl, vh = (m.N("限制", f"匯率 {k} 加權目標價", "Sens", f"I{r}") for k, r in (("低", a), ("高", b)))
    spot = 33.1
    v = m.calc("限制", "即期匯率下的目標價（線性估算）", m.tp + (vh - m.tp) * (spot - base) / (hi - base), "Sens 匯率高案線性推")
    t = f"模型 2027 年起用 1 美元兌 {fmt(base, 0)} 元（Siliconomics 的共用預測匯率），12 月 23 日即期約 {spot} 元；改用即期，目標價約 {_rd(m, v)}"
    if m.dn_b and vl < m.dn_b[1]:
        x = m.calc("限制", "目標價跌到下一級評等的匯率（線性估算）", base - (base - lo) * (m.tp - m.dn_b[1]) / (m.tp - vl), "Sens 匯率低案線性推")
        t += f"；反過來，新台幣升到約 {fmt(x, 1)} 元就變{m.dn_b[0]}"
    return t + "。"


def _umc79(m):
    v = m.calc("表1a", "加權目標價（目標本益比 7.9 倍）", m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * 7.9 * m.eps_ntm, "Val 權重 × 兩法（同業法改用 7.9 倍）")
    return f"{fmt(v, 0)} 元，{'仍是' if rating(m.U(v)) == m.rate else '變成'}{rating(m.U(v))}"


CFG = {
    "gce": dict(banner_head=lambda m: _gce_head(m), name="金像電", why=W["gce"], title="金像電子", code="2368", glob="gce/dist/*金像電個股模型_v*.xlsx", cur="新台幣",
                intro="金像電的 AI 營收＝資料中心部署量 × 每 GW 可參與的 AI 高速電路板金額 × 金像電份額 × 價格指數，但受產能限制（全產全銷）；非 AI（一般伺服器、網通、筆電）另設成長率。",
                seg=[("AI 相關", "AI 相關營收"), ("非 AI", "非 AI 營收")], key=("AI 相關營收", "AI 相關"),
                charts=[("AI 相關營收：三個情境差多少？", "AI 相關營收", None, 1, 0, "AI 相關營收＝部署量 × 每 GW 可參與的電路板金額 × 份額 × 價格指數，並受產能上限限制（見下一張圖）。份額與價格指數是假設。"),
                        ("需求有沒有超過產能？（需求面 ÷ 產能上限）", "需求面 ÷ 產能上限", "%", 100, 0, "大於 100% 表示需求面算出的營收超過產能上限，營收以產能為準；小於 100% 表示產能有餘。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率是模型各產品毛利率的加權（假設）。")],
                inval="AI 伺服器主板的份額與單價、擴產進度與稼動率。", limits=["公司沒有揭露 AI 相關營收的金額；拆分與份額含模型假設。", "產能上限由公司擴產計畫推得，時程是假設。"]),
    "wus": dict(name="滬電", why=W["wus"], relabel=__import__("simple_cfg2")._edge_first("wus", _wus_edge), title="滬士電子", code="002463", glob="wus/dist/*滬電股份個股模型_v*.xlsx", cur="人民幣", gaap="中國企業會計準則", basis="中國企業會計準則（CAS）合併財報，歸屬母公司。",
                intro="滬電的 AI 營收＝資料中心部署量 × 每 GW 可參與的 AI 高速電路板金額 × 滬電份額 × 價格指數，但受產能限制（全產全銷）；AI 相關＝交換器與路由＋AI 伺服器與 HPC，非 AI（一般伺服器、汽車、無線及其他）另設成長率。",
                seg=[("AI 相關", "AI 相關營收"), ("非 AI", "非 AI 營收")], key=("AI 相關營收", "AI 相關"), y0=2026,
                charts=[("AI 相關營收：三個情境差多少？", "AI 相關營收", None, 1, 0, "AI 相關營收＝部署量 × 每 GW 可參與的電路板金額 × 份額 × 價格指數，並受產能上限限制（見下一張圖）。份額與價格指數是假設。"),
                        ("需求有沒有超過產能？（需求面 ÷ 產能上限）", "需求面 ÷ 產能上限", "%", 100, 0, "大於 100% 表示需求面算出的營收超過產能上限，營收以產能為準；小於 100% 表示產能有餘。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率是模型各產品毛利率的加權（假設）。")],
                watch="季報營收與毛利率、昆山青淞與黃石新廠的量產時程、1.6T 交換器板的出貨與價格、勝宏與臺美廠的擴產。",
                inval="新廠擴產進度、交換器與 AI 伺服器板的價格、同業擴產後的份額。", limits=["公司只揭露半年度的分產品營收；「交換器與路由」含企業與電信交換器，AI 占比偏高估。", lambda m: "產能上限由已公告投資推得，量產時程是假設；" + _cap_years(m), "價格指數沿用勝宏模型的假設；滬電沒有揭露價格，調研只說產能高位、訂單充足。", "每 GW 電路板金額以三項合計校準份額；滬電以交換器板為主，交換器板成長若較快會低估。"]),
    "auras": dict(name="雙鴻", why=W["auras"], title="雙鴻科技", code="3324", glob="auras/dist/*雙鴻個股模型_v*.xlsx", cur="新台幣",
                  intro="雙鴻的液冷營收＝資料中心部署量 × 液冷滲透率 × 每 GW 液冷內容 × 雙鴻有效份額；伺服器氣冷、筆電與桌機、電競顯卡與其他另以成長率推估。",
                  seg=[("液冷", "液冷營收"), ("伺服器氣冷", "伺服器氣冷營收"), ("筆電與桌機", "筆電與桌機營收"), ("電競、顯卡與其他", "電競、顯卡與其他營收")], key=("液冷營收", "液冷"),
                  charts=[("液冷營收：三個情境差多少？", "液冷營收", None, 1, 1, "液冷營收＝部署量 × 液冷滲透率 × 每 GW 液冷內容 × 雙鴻有效份額（滲透率、內容與份額含假設）。"),
                          ("液冷占營收多少？", "液冷 ÷ 營收", "%", 100, 0, "液冷營收 ÷ 總營收。比重越高，獲利越取決於液冷的量與價。"),
                          ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率是模型各產品毛利率的加權（假設）。")],
                  inval="液冷在主要客戶機櫃的份額、單價與毛利率；液冷滲透率。", limits=["公司沒有完整揭露液冷營收的金額與客戶別；拆分與份額含模型假設。", "液冷單價與毛利率是假設。"]),
    "smci": dict(name="Supermicro", why="現價對模型獲利的本益比極低，連保守情境的現金流價值都不到。市場的折價看起來是公司治理、出口管制案件與毛利率疑慮（推論）；模型沒有為治理打折。2027 年營收與毛利率都對齊公司指引，不是獨立推導。", title="Supermicro", code="SMCI", glob="smci/dist/*美超微個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fy="會計年度到 6 月底（FY2027＝2026 年 7 月至 2027 年 6 月）；下文的年份都是會計年度",
                 intro="Supermicro 的 AI 營收＝商用 GPU 顆數 × 每顆系統價值 × Supermicro 有效份額（FY2027 以公司指引校準，FY2028 起依情境變動）；非 AI 營收以成長率推。",
                 seg=[("AI GPU 平台", "AI GPU 平台營收"), ("非 AI（企業、儲存、邊緣等）", "非 AI（")], key=("AI GPU 平台營收", "AI GPU 平台"),
                 charts=[("AI GPU 平台營收：三個情境差多少？", "AI GPU 平台營收", None, 1, 1, "＝商用 GPU 系統市場（GPU 顆數 × 每顆系統價值）× Supermicro 有效份額。份額在 FY2027 以公司營收指引校準，之後是假設。"),
                         ("AI GPU 平台占營收多少？", "AI GPU 平台 ÷ 營收", "%", 100, 0, "AI GPU 平台營收 ÷ 總營收。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "AI 平台毛利率以最近實績校準後的路徑是假設。")],
                 inval="商用 GPU 系統的份額、毛利率、營運資金與融資需求。", limits=["有效份額以公司營收指引校準，指引是利害關係方的數字。", "每顆 GPU 的系統價值讀自上游；AI 毛利率路徑是假設。", "同業倍數與市場共識多為非 GAAP 口徑，模型是 GAAP（含特別股股利）；兩者相比時要留意。", "模型說明頁另列治理面風險（內控、出口管制案件）與客戶、供應商集中，未量化進情境。"]),
    "dell": dict(banner_head=lambda m: "<b>在門檻上，中立與放空都站得住，不宜單獨作為方向依據。</b>" if any(x and abs(1 - x[1] / m.tp) < 0.05 for x in (m.up_b, m.dn_b)) else "", name="Dell", why=W["dell"], watch_top=W["dell_watch"], title="Dell Technologies", code="DELL", glob="dell/dist/*戴爾個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除攤銷、股權報酬等，與模型損益頁一致）。",
                 fy="會計年度到 1 月底或 2 月初（FY2027＝約 ⁠2026 年 2 月至 ⁠2027 年 1 月，模型把 FY(t) 對照日曆年 t−1）；下文的年份都是會計年度",
                 intro="Dell 的 AI 伺服器營收＝商用 GPU 系統市場（GPU 顆數 × 每顆系統價值）× Dell 有效份額（FY2027 以公司指引校準，之後依情境變動）；傳統伺服器、儲存、PC 以成長率推，不隨 AI 情境。",
                 seg=[("AI 伺服器", "AI 伺服器營收"), ("傳統伺服器與網通", "傳統伺服器與網通"), ("儲存", "儲存"), ("PC（CSG）", "CSG（PC）"), ("其他業務", "", "rest")], key=("AI 伺服器營收", "AI 伺服器"), seg_pre="FY2026 的分部是公司揭露的實績（ISG 的 AI 伺服器、傳統伺服器與網通、儲存，以及 CSG；其他業務是營收減 ISG 與 CSG 的差額）；", key_basis="FY2027 是公司第三季財報時上修的指引 780 億美元（原 740 億；利害關係方的數字）；FY2028 起的份額相對值是假設", gm_lab="營業利益率", summ_ng=True,
                 charts=[("AI 伺服器營收：三個情境差多少？", "AI 伺服器營收", None, 1, 1, "＝商用 GPU 系統市場 × Dell 有效份額。份額在 FY2027 以公司營收指引校準，之後是假設。"),
                         ("AI 伺服器營業利益率往哪裡走？", "AI 伺服器營業利益率", "%", 100, 1, lambda m: "公司不揭露 AI 伺服器營業利益率；FY2027 是模型由 ISG 營業利益（前三季實績＋第四季假設）減非 AI 部分（營益率假設 " + pct(m.N("圖9", "非 AI ISG 營業利益率（拆分用）", "In", "E39"), 0) + "）推得的殘差，FY2028 起三個情境都先降 " + fmt(-m.N("圖9", "AI 伺服器營業利益率變動 FY2028 起（基準設定）", "In", "E41") * 100, 1) + " 個百分點，FY2029 起基準再降 " + fmt(-m.N("圖9", "情境 B 額外變動", "In", "E43") * 100, 1) + "、保守再降 " + fmt(-m.N("圖9", "情境 C 額外變動", "In", "E44") * 100, 1) + " 個百分點（假設）。"),
                         ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "分部營業利益 ÷ 營收。AI 伺服器的營業利益率低於非 AI 部分，所以整體利益率同時受 AI 占比與 AI 營業利益率假設影響（見圖 9）。")],
                 watch="季報的 AI 伺服器訂單與在手訂單能否轉成 FY2028 出貨（模型假設 FY2028 份額與 FY2027 相同）、ISG 營業利益率能否守住第三季的水準、傳統伺服器在記憶體漲價高峰後的回落幅度、PC 需求。",
                 inval="Dell 在商用 GPU 系統的份額、AI 伺服器營業利益率、PC 與傳統伺服器需求。", limits=["有效份額以公司營收指引校準，指引是利害關係方的數字。", "每顆 GPU 的系統價值讀自上游；AI 伺服器營業利益率路徑是假設。", "傳統伺服器、儲存、PC 以成長率推，不隨 AI 情境變動。",
                         "融資子公司的債務沒有單獨揭露全額：公司財報標明的部分是 96.4 億美元；模型改用融資應收款 209.4 億 × 7/8（公司以往揭露的約 7:1 負債權益比；這次沒有讀到原文，屬推算）＝183 億，從有息負債扣除。只扣財報標明的部分，目標價會再低約 7 美元（12 月 25 日試算）。",
                         "FY2029 份額相對值由 1.00 降到 0.85 是假設（在手訂單只看得到 FY2028），沒有公司數字可對。",
                         lambda m: "FY2027 的第四季是假設（以第三季為基期）：ISG 營益率 " + pct(m.N("限制", "4Q FY27 ISG 營業利益率（假設）", "In", f"E{m.r('In', 'isg_q4m', exact=True)}"), 1) + "、儲存為第三季的 " + fmt(m.N("限制", "4Q FY27 儲存營收 ÷ 3Q（假設）", "In", f"E{m.r('In', 'st_q4', exact=True)}"), 2) + " 倍；第四季營益率的設定會帶到 FY2027 校準的 AI 伺服器營業利益率。"]),
    "avgo": dict(name="Broadcom", why=W["avgo"], title="Broadcom", code="AVGO", glob="avgo/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除股票薪酬等項目，明細見模型損益頁的註記）。", seg_pre="分部金額取自模型摘要列；實績年度的拆分哪些是公司揭露、哪些是推估，以模型各列的標記為準；", watch="季報與法說的 AI 半導體營收指引與毛利率（代購 HBM 的占比）、主要 XPU 客戶的部署與融資進度；FY2028 AI 營收展望公司這次沒有重申。",
                 fy="會計年度到 10 月底或 11 月初（模型把 FY 直接對照同一個日曆年）",
                 intro="Broadcom 的 AI 營收＝各 XPU 平台的顆數 × Broadcom 份額 × 每顆售價（核心＋代購 HBM），再加 AI 網通；基礎架構軟體與非 AI 半導體另推。顆數讀自上游晶片層。",
                 seg=[("XPU（客製加速器）", "XPU"), ("AI 網通", "AI 網通"), ("基礎架構軟體", "基礎架構軟體"), ("非 AI 半導體", "", "rest")], y0=2026, key=("AI 半導體", "AI 半導體"),
                 charts=[("AI 半導體營收：三個情境差多少？", "AI 半導體", None, 1, 0, lambda m: "AI 半導體＝XPU＋AI 網通。XPU＝各平台顆數 × Broadcom 份額 × 每顆售價；份額與售價含假設。模型的顆數情境係數從日曆年 2028 開始作用（基準與保守打折），基準情境代購 HBM 的營收 2027 年 " + fmt(m.N("圖8", "基準情境代購 HBM 營收 FY2027", "PL", "E148"), 1) + "、2028 年 " + fmt(m.N("圖8", "基準情境代購 HBM 營收 FY2028", "PL", "F148"), 1) + " 十億美元。基準用自研晶片自己的係數（低於 1），保守用全產業較低的係數，所以保守情境 2028 年會低於 2027 年。"),
                         ("XPU 營收：三個情境差多少？", "XPU", None, 1, 0, "XPU 是客製加速器（含代購 HBM）的營收，是三個情境差距的主要來源。", "DEFG"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "代購 HBM 是轉手性質、毛利率低；它占營收的比重越高，整體毛利率越低（模型的設定）。樂觀情境顆數多、代購 HBM 多，所以毛利率反而較低。")],
                 inval="XPU 主要客戶（含靠融資部署的客戶）的實際拉貨、Broadcom 在各平台的份額與每顆售價。", limits=["每個 XPU 平台的份額、核心售價與 HBM 代購金額是模型的假設（公司不逐平台揭露）。", "本頁損益是非 GAAP 口徑；同業倍數各家口徑不一（模型註記）；現金流折現的營業利益另扣股票薪酬。"]),
    "mrvl": dict(banner_head=_mrvl_head, name="Marvell", why=W["mrvl"], title="Marvell", code="MRVL", glob="mrvl/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除股票薪酬等項目，明細見模型損益頁的註記）。", seg_pre="分部金額取自模型摘要列；實績年度的拆分哪些是公司揭露、哪些是推估，以模型各列的標記為準；", watch="季報的資料中心營收與毛利率、光互連（scale-out）是否如公司所說再倍增、Lumentum 併購進度。",
                 fy="會計年度到 1 月底（FY2028＝2027年2月至2028年1月，大致對應日曆年 2027）",
                 intro="Marvell 的資料中心營收＝客製 XPU（上游 ASIC 顆數 × Marvell 份額 × 每顆售價）＋光互連（AI 光模組數 × 每模組晶片組金額 × 份額）＋交換器與其他；通訊與其他另以成長率推。",
                 seg=[("客製（XPU 與附掛）", "客製（XPU"), ("光互連", "光互連"), ("資料中心其他", "", "rest2"), ("通訊與其他", "通訊與其他")], key=("資料中心", "資料中心"), kids=["客製（XPU", "光互連"],
                 charts=[("資料中心營收：三個情境差多少？", "資料中心", None, 1, 1, "資料中心＝客製＋光互連＋交換器與其他。"),
                         ("客製晶片營收：三個情境差多少？", "客製（XPU", None, 1, 1, "客製＝上游 ASIC 顆數 × Marvell 份額 × 每顆售價；份額是假設。"),
                         ("光互連營收：三個情境差多少？", "光互連", None, 1, 1, "光互連＝AI 光模組數 × 每模組晶片組金額 × Marvell 份額；三個情境另差在共同封裝光學（CPO）替代的快慢。")],
                 inval="客製晶片在主要雲端客戶的份額與量產時程、光晶片組的單價與份額。", limits=["客製晶片的每顆規格讀自 Broadcom 模型，Marvell 份額與光晶片組金額是假設。", "本頁損益是非 GAAP 口徑；同業倍數各家口徑不一（模型註記）；現金流折現的營業利益另扣股票薪酬。"]),
    "arm": dict(name="Arm", why="資料中心權利金與自研晶片的成長已在模型內，但現價對模型獲利的本益比仍非常高；就算公司 2031 年的目標全部達成，用同業倍數折回來也低於現價。", title="Arm Holdings", code="ARM", relabel=lambda m: (lambda q2, q1, sb: [
        ("Qualcomm 停付權利金的年數", f"Qualcomm 停付權利金 {q2:g} 年", f"Qualcomm 停付權利金 {q1:g} 年", f"Qualcomm 停付權利金 {q2:g} 年／{q1:g} 年"),
        ("SoftBank 授權協議到期不續約", f"SoftBank 授權不續約（FY2029 起每年少 {sb:g} 十億美元）", "SoftBank 授權續約（同基準）", f"SoftBank 授權不續約、每年少 {sb:g} 十億美元／續約")])(
        m.N("圖1", "Qualcomm 停付年數（輸入頁第一個設定）", "In", "D35"), m.N("圖1", "Qualcomm 停付年數（輸入頁第二個設定）", "In", "F35"), m.N("圖1", "SoftBank 不續約每年減少的授權收入", "In", "D38")), glob="arm/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除股票薪酬等項目，明細見模型損益頁的註記）。", seg_pre="FY2025、FY2026 的權利金與授權及其他是實績；其下的細項（資料中心權利金、自研晶片）含模型假設；", watch="季報的權利金與授權營收、資料中心權利金的成長、自研晶片的出貨。",
                fy="會計年度到 3 月底（FY2027＝2026年4月至2027年3月）",
                intro="Arm 的權利金＝各市場晶片出貨 × 每顆權利金率（手機、資料中心、車用、物聯網與其他）；授權及其他＝授權（含 SoftBank 協議）＋自研的 Arm AGI CPU 晶片。資料中心裡 NVIDIA 平台的 CPU 顆數讀自上游晶片層，雲端自研 CPU 的成長率是假設，只有約 16% 隨 AI 加速器顆數折減。",
                seg=[("權利金", "權利金"), ("授權及其他", "授權及其他")], key=("權利金", "權利金"),
                charts=[("資料中心權利金：三個情境差多少？", "其中資料中心", None, 1, 2, "資料中心權利金＝資料中心 CPU 顆數 × 每顆權利金率。NVIDIA 平台的顆數讀自上游，雲端自研 CPU 的成長與費率是假設；FY2025、FY2026 的金額是用權利金乘上管理層口述的比重估的，公司沒有揭露金額。"),
                        ("自研晶片（AGI CPU）營收：三個情境差多少？", "其中 AGI CPU 晶片", None, 1, 1, "2027–2028 年的樂觀情境對齊公司「合計最多 20 億美元」的說法；2029 年是模型依公司原計畫的比例推估。公司說首代毛利率 30–40%。"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "自研晶片的毛利率比權利金與授權低，比重上升會拉低整體毛利率（假設）。")],
                inval="資料中心權利金的成長、自研晶片的營收與毛利率、Qualcomm 訴訟與 SoftBank 授權協議的結果。", limits=["公司目標 2031 年營收約 250 億美元、每股盈餘超過 9 美元；模型只拿來對照，沒有放進目標價（對照表在模型的核對頁）。", "公司只揭露部分市場的權利金比重，其餘拆分是假設。", "非 GAAP 每股盈餘不含股票薪酬（金額不小，見模型說明頁）；現金流折現的營業利益有扣股票薪酬，所以兩種方法的差距特別大。", lambda m: (lambda lo, hi: f"雲端業者自研 CPU 顆數每年增加四成，是由「產業顆數年增逾三成（Intel 說法）× Arm 占比上升」推得，只涵蓋到 2027 年，之後沿用沒有產業依據；取 25% 是 {spct(m.U(lo), 0)}、取 60% 是 {spct(m.U(hi), 0)}，" + ("評等不變。" if rating(m.U(lo)) == rating(m.U(hi)) == m.rate else f"評等是{rating(m.U(lo))}與{rating(m.U(hi))}。"))(*(m.N("第 9 節", f"雲端自研 CPU 年增取{x}案的目標價", "Sens", f"D{m.r('Sens', '雲端自研 Arm CPU 顆數年增（Graviton、Axion、Cobalt 等）：' + x)}") for x in ("低", "高"))), "本公司歷史倍數的有效年數不足，同業比較法沒有做歷史倍數調整。"]),
    "crdo": dict(name="Credo", repl=_repl_crdo, why=W["crdo"], title="Credo Technology", code="CRDO", scen_note="三個情境的毛利率相同；差別在顆數係數、光學產品所讀的可插拔光模組市場（共同封裝光學替代的快慢）、模型最後幾年的收斂參數，以及保守情境另外假設最大客戶（2Q27 占營收 51%）從 FY2028 起少買一半（假設，範圍 25%–100%）。份額整體被搶、三情境全部流失最大客戶的測試在圖 3、圖 4。", key_basis="推導見上方的模型命題；份額含假設（保守情境較低）", glob="crdo/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除股票薪酬等項目，明細見模型損益頁的註記）。", seg_pre="模型沒有列 FY2025 的分部拆分，圖從 FY2026 開始；公司沒有揭露產品線營收，FY2026 的光學與其他是假設值、主動式銅纜是總營收減這兩項的殘差；", key_note="公司沒有揭露產品線，FY2026 的拆分是模型假設。", vol_src="市場的量讀自上游網通模型，顆數情境係數讀自 Siliconomics。", watch="季報的營收與指引、最大客戶的占比（2Q27 約一半）、下半年光學占比上升對毛利率的壓力、1.6T 主動式銅纜在 FY2028 的放量。",
                 fy="會計年度到 4 月底或 5 月初（FY2027＝2026年5月至2027年5月初）",
                 intro="Credo 的主動式銅纜（AEC）營收＝AI 銅纜市場 × Credo 有效份額；光學（光 DSP、矽光等）＝可插拔光模組市場 × 光學份額；其他晶片與矽智財另以成長率推。市場的量讀自上游的網通模型。",
                 seg=[("主動式銅纜（AEC）", "AEC 營收"), ("光學", "光學營收"), ("其他晶片與矽智財", "其他 IC 與 IP")], y0=2026, key=("AEC 營收", "主動式銅纜"),
                 charts=[("主動式銅纜營收：三個情境差多少？", "AEC 營收", None, 1, 2, "＝AI 銅纜市場 × Credo 有效份額（滲透率 × Credo 占比）。份額是假設。", "DEFG"),
                         ("光學營收：三個情境差多少？", "光學營收", None, 1, 2, "＝可插拔光模組市場 × Credo 光學份額（假設）。", "DEFG"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設（競爭加劇時下降）。")],
                 inval="主動式銅纜的份額與單價、最大客戶的拉貨、銅纜被光學取代的速度。", limits=["產品線營收未揭露，主動式銅纜是殘差；份額、毛利率路徑與 FY2028 起的稅率是假設。", "客戶集中：最大客戶占 2Q27 營收 51%（公司 10-Q）。保守情境的流失比例是假設，沒有證據顯示它正在流失。", "同業本益比由 Marvell 與 MACOM 決定。MACOM 的未來 12 個月每股盈餘 9.80 美元是由資料商財報後的前瞻本益比反推，沒有找到共識原值。", "自研晶片占 Credo 營收的比重公司沒有揭露，並列讀法用的 49% 是假設（範圍 22%–60%）。", "美國對中國的晶片出口管制法案預計 ⁢2027 年 1 月 1 日成為法律，模型沒有納入，也沒有查公司的中國營收占比。", "本公司歷史倍數的有效年數不足，同業比較法沒有做歷史倍數調整。"]),
    "hanmi": dict(name="韓美半導體", repl=lambda m: [*R2_REPL, ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）"), ("保守＝2028–29 顆數 ×0.6；", "保守＝2028 顆數 ×0.60、2029 ×0.51；")], why="模型認為 HBM 鍵合機需求 2027 年見頂、2028 年大幅回落，現價卻用高本益比在定價 2027 年的高峰獲利。", title="韓美半導體（Hanmi Semiconductor）", code="042700 KS", glob="hanmi/dist/*.xlsx", cur="韓元", unit="韓元", munit="億韓元", gaap="K-IFRS", seg_pre="2025 年的營收合計是實績，兩塊的拆分含模型假設；", watch="季報的鍵合機出貨與訂單、SK 海力士與美光的 HBM 擴產計畫、混合鍵合的導入時程。",
                  intro="韓美的盈餘由 HBM 用的熱壓（TC）鍵合機需求決定：需求＝記憶體廠下一年的鍵合產能增量（HBM 位元 ÷ 晶粒容量 × 層數）＋汰換，再乘韓美的份額；其他業務另以成長率推。",
                  seg=[("HBM TC 鍵合機", "HBM TC 鍵合機"), ("其他業務", "其他業務")], key=("HBM TC 鍵合機", "HBM TC 鍵合機"),
                  charts=[("HBM TC 鍵合機營收：三個情境差多少？", "HBM TC 鍵合機", None, 1, 0, lambda m: (lambda N: "新機需求＝下一年鍵合產能的增量＋汰換，再乘韓美份額。推論：HBM 位元成長放慢時，產能「增量」掉得比位元本身快，所以三個情境 2028 年都急降。基準情境 2028→2029 年的 HBM 位元由 " + fmt(N("基準 HBM 位元 2028（EB）", "In", "E13"), 2) + " 增到 " + fmt(N("基準 HBM 位元 2029（EB）", "In", "E14"), 2) + " EB，但晶粒容量提高、混合鍵合占比由 " + pct(N("基準混合鍵合占比 2028", "PL", "F81"), 0) + " 升到 " + pct(N("基準混合鍵合占比 2029", "PL", "G81"), 0) + "，TC 鍵合產能需求反而由 " + fmt(N("基準 TC 鍵合產能需求 2028", "PL", "F82"), 0) + " 降到 " + fmt(N("基準 TC 鍵合產能需求 2029", "PL", "G82"), 0) + " 百萬顆當量，沒有增量，2028 年的新機需求只剩汰換；保守情境位元 " + fmt(N("保守 HBM 位元 2028（EB）", "In", "E18"), 2) + " → " + fmt(N("保守 HBM 位元 2029（EB）", "In", "E19"), 2) + " EB、混合鍵合占比 " + pct(N("保守混合鍵合占比 2028", "PL", "F114"), 0) + " → " + pct(N("保守混合鍵合占比 2029", "PL", "G114"), 0) + "，TC 鍵合產能需求 " + fmt(N("保守 TC 鍵合產能需求 2028", "PL", "F115"), 0) + " → " + fmt(N("保守 TC 鍵合產能需求 2029", "PL", "G115"), 0) + " 百萬顆當量，幾乎沒有增量，新機需求也只剩汰換；再加上假設韓美份額較低（" + pct(N("保守韓美份額 2028", "PL", "F120"), 0) + "，基準 " + pct(N("基準韓美份額 2028", "PL", "F87"), 0) + "），2028 年的鍵合機營收低於基準。")(lambda l, s, c: m.N("圖8", l, s, c))),
                          ("營業利益：三個情境差多少？", "營業利益", None, 1, 0, "營業利益＝營收 × 毛利率 − 營業費用。"),
                          ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "毛利率路徑是模型假設。")],
                  inval="HBM 位元成長與記憶體廠鍵合產能擴充、韓美在 SK 海力士的份額、混合鍵合取代 TC 鍵合的速度。", limits=["設備需求按「產能增量」推，對 HBM 位元成長率很敏感；晶粒容量、層數與混合鍵合占比是假設。", "最強的反證：同業 ASMPT 估全市場一年的 HBM 鍵合機採購有 16 億美元，模型 2028 年基準只有約 2 億。若 2028、2029 年都用 16 億美元，韓美拿三分之一是 −67%、拿一半是 −56%，仍是強力放空；要拿到公司自稱的 71%，才變成 −43%（放空）。", "同業比較法用的是 2028 年每股盈餘，那是鍵合機循環的低點；改用 2027 年高峰的每股盈餘，上檔是 −78%，評等不變。", "2026 年是前三季實績（第三季為初步數字）加第四季假設。"], vol_src="HBM 出貨位元讀自記憶體市場層，晶粒容量、層數與混合鍵合讀自 Siliconomics。"),
    "mpi": dict(name="旺矽", why=lambda m: (lambda e: f"探針卡的成長已在模型內，但基準情境的每股盈餘過了 2027 年就不再成長：2027 年 {fmt(e[2], 1)} → 2028 年 {fmt(e[3], 1)} → 2029 年 {fmt(e[4], 1)} 元；現價卻是 2027 年獲利的 {fmt(m.calc('重點觀察', '現價 ÷ 2027 年每股盈餘（基準）', m.px / e[2], f'{m.px_cell} ÷ PL 摘要 EPS FY2027'), 1)} 倍。" + (judge(max(e[3], e[4]) < e[2] * 1.01, f"旺矽「每股盈餘過了 2027 年就不再成長」已不成立：{e}") or ""))(m.summ("重點觀察", "B", "EPS")), title="旺矽科技", code="6223", glob="mpi/dist/*.xlsx", cur="新台幣", seg_pre="2025 年的營收合計是實績，分部與 AI 占比含模型假設；", watch="月營收、季報的探針卡與設備比重、MEMS 探針卡的擴產進度。",
                intro="旺矽的 AI 探針卡營收＝晶圓測試量（上游加速器顆數 × 每顆測試時間係數）× 每顆探針卡內容 × 旺矽份額與價格相對值；其他探針卡跟非 AI 晶片成長；設備分部跟半導體測試設備路徑，另加共同封裝光學（CPO）測試設備。",
                seg=[("AI／HPC 探針卡", "AI／HPC 探針卡"), ("其他探針卡", "", "rest2"), ("設備", "設備"), ("其他", "", "rest")], key=("AI／HPC 探針卡", "AI／HPC 探針卡"), kids=["AI／HPC 探針卡"],
                charts=[("AI／HPC 探針卡營收：三個情境差多少？", "AI／HPC 探針卡", None, 1, 1, "＝晶圓測試量 × 每顆探針卡內容 × 旺矽份額與價格相對值。份額與每顆內容是假設。"),
                        ("CPO 測試設備營收：三個情境差多少？", "CPO 測試設備", None, 1, 1, "依上游同一情境的 CPO 滲透率推。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設。")],
                inval="AI 探針卡的份額與單價（Technoprobe、FormFactor 擴產後）、MEMS 探針卡產能、CPO 測試設備的出貨。", limits=["AI／HPC 探針卡的占比、每顆內容與份額含模型假設。", "本公司歷史倍數的有效年數不足，同業比較法沒有做歷史倍數調整。"]),
    "umc": dict(name="聯電", why=W["umc"], title="聯華電子", code="2303", glob="umc/dist/*.xlsx", cur="新台幣", seg_pre="模型沒有列 2025 年的分部拆分，圖從 2026 年開始；分部含模型假設；", watch="月營收、季報的稼動率與平均售價、中國成熟製程的報價、Intel 12 奈米合作的量產時程。",
                intro="聯電的成熟製程晶圓營收＝產能 × 稼動率 × 平均售價 × 匯率；AI 相關（先進封裝矽中介層、矽光子）以美元營收推，2028 年起乘上游顆數情境係數；Intel 12 奈米合作營收另列。毛利＝營收 − 折舊 − 每片現金成本 × 出貨 ＋ 新業務邊際貢獻。",
                seg=[("成熟製程晶圓", "成熟製程晶圓營收（不含 AI 相關、Intel 12 奈米）"), ("AI 相關", "AI 相關營收"), ("Intel 12 奈米", "Intel 12 奈米營收")], key=("AI 相關營收", "AI 相關"), y0=2026,
                charts=[("稼動率：三個情境差多少？", "稼動率", "%", 100, 0, "稼動率路徑是情境設定（假設）；成熟製程的獲利對稼動率最敏感。", "DEFG"),
                        ("平均售價（美元／片）：三個情境差多少？", "平均售價（美元）", "美元／片", 1, 0, "售價路徑是情境設定（假設）；保守情境反映中國成熟製程擴產的價格壓力。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "由稼動率、售價與折舊推得；含假設。")],
                inval="成熟製程的稼動率與售價（中國擴產的價格競爭）、AI 相關業務的放量、Intel 12 奈米合作的量產與分潤。", limits=["AI 相關與 Intel 12 奈米的營收路徑是模型假設，公司沒有揭露金額。", "2026 年每股盈餘含第二季大筆一次性業外收益（投資與股利），扣除後約 5.4 元；和 2027 年比要用扣除後的數字，本業是成長的。",
                        _umc_fx, "「2027 年售價約漲一成」取自第三方整理的法說內容，英文原文沒有讀到；扣掉的 1 個百分點是我們的裁量。", "同業歷史倍數只有台積電與中芯兩家有十年資料，對折的係數是全庫共用的下限，沒有為這一檔調整。"],
                banner=lambda m: f"<p><b>在門檻上：中立和放空都站得住，不宜單獨作為方向依據。</b>加權目標價 {fmt(m.tp, 1)} 元，比 {m.px_date} 收盤 {fmt(m.px, 1)} 元低 {pct(-m.up, 1)}；離放空門檻 {fmt(m.dn_b[1], 1)} 元只差 {pct(1 - m.dn_b[1] / m.tp, 1)}。中立要成立，公司說的 2027 年漲價約一成至少得兌現六成。現金流折現 {fmt(m.tp_dcf, 0)} 元、同業比較 {fmt(m.tp_cadj, 0)} 元，各占一半。</p>",
                repl=lambda m: _umc_repl(m)),
    "unimicron": dict(name="欣興", why=W["unimicron"], title="欣興電子", code="3037", glob="unimicron/dist/*.xlsx", cur="新台幣", seg_pre="模型沒有列 2025 年的分部拆分，圖從 2026 年開始；分部含模型假設；", watch="月營收、季報的 ABF 載板稼動率與漲價、NVIDIA 新平台的載板份額、資本支出計畫。",
                intro="欣興的 ABF 載板營收＝MIN（需求, 產能）；需求的大宗是 AI 加速器載板（NVIDIA 與非 NVIDIA 加速器顆數 × 每顆載板金額 × 欣興份額）與其他 AI 載板（交換器、伺服器 CPU、網通 ASIC），顆數讀上游並乘情境係數；BT 載板、HDI／PCB、軟板另以成長率推。擴產的折舊依資本支出推。",
                seg=[("ABF 載板", "ABF 載板"), ("其他（BT、HDI／PCB、軟板）", "", "rest")], key=("AI 載板", "AI 載板"), y0=2026,
                charts=[("AI 載板營收：三個情境差多少？", "AI 載板", None, 1, 1, "＝（加速器載板＋其他 AI 載板）× 需求滿足率。顆數讀上游、乘情境係數；每顆金額與份額是假設。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "擴產的折舊跟資本支出走；需求下修時折舊照樣增加，毛利率下滑（模型推導）。"),
                        ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "由毛利率與營業費用推得；含假設。")],
                inval="AI 加速器顆數（特別是 2028 年後）、欣興在 NVIDIA 載板的份額、ABF 漲價能否延續、擴產進度。", limits=["每顆載板金額、份額、其他 AI 載板的成長是模型假設。", "2026 年的營業外收益很大，2026 年每股盈餘偏高。"]),
    "ter": dict(name="Teradyne", repl=lambda m: [*R2_REPL, ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）"), ("保守＝2028–29 顆數 ×0.6；", "保守＝2028 顆數 ×0.60、2029 ×0.47；")], why=W["ter"], title="Teradyne（泰瑞達）", code="TER", glob="ter/dist/*.xlsx", cur="美元", unit="美元", munit="百萬美元", gaap="GAAP", basis="美國一般公認會計原則（GAAP）稀釋每股盈餘。FY2026＝上半年實績＋下半年指引。", seg_pre="2025 年的分部營收是實績；", gm_lab="毛利率（參考）", watch="季報的 SoC 與記憶體測試機訂單、指引，Advantest 的季報與份額變化。",
                intro="泰瑞達的 SoC 測試機營收＝SoC 測試機市場 × 泰瑞達市占；記憶體測試機同式。兩個市場（三情境）讀自 Advantest 模型，該模型的量讀上游加速器顆數；機器人事業不隨 AI 情境。每股盈餘由各事業的稅前利益推得，毛利率只作參考。",
                seg=[("SoC 測試機", "SoC 測試機"), ("記憶體測試機", "記憶體測試機"), ("機器人", "機器人（不隨 AI 情境）"), ("其他（IST、Product Test）", "", "rest")], key=("SoC 測試機", "SoC 測試機"),
                charts=[("SoC 測試機營收：三個情境差多少？", "SoC 測試機", None, 1, 0, "＝SoC 測試機市場（讀 Advantest 模型）× 泰瑞達市占（三情境都用 2026 年下半年水準 23.4%，假設維持）。三情境的差別來自市場大小；保守情境另扣價格壓力。"),
                        ("記憶體測試機營收：三個情境差多少？", "記憶體測試機", None, 1, 0, "＝記憶體測試機市場 × 泰瑞達市占（43.8%，同樣用 2026 年下半年水準，假設維持；全年平均是 37.0%）。"),
                        ("毛利率（參考）往哪裡走？", "毛利率（參考）", "%", 100, 1, "毛利率只作參考，不進每股盈餘；每股盈餘由各事業稅前利益推得。")],
                inval="AI 加速器的測試需求（顆數與每顆測試時間）、泰瑞達對 Advantest 的份額、記憶體測試機的份額。", limits=["市場的量讀自 Advantest 模型，泰瑞達的市占是假設（A、B 情境維持）。", "兩種測試機的市占都是用 2026 年下半年的公司營收除以全年市場的一半推得；市場若集中在下半年，市占會更低（SoC 約 21%）。",lambda m: (lambda e: f"基準每股盈餘 2027 到 2029 年兩年合計只變動 {spct(m.calc('第 9 節', '每股盈餘 2029 ÷ 2027 − 1（基準）', e[4] / e[2] - 1, 'PL 摘要 EPS'), 0)}，同業法卻用約 {fmt(m.calc('第 9 節', '同業法的目標倍數', m.pe_peer * m.rm, '同業中位數 × 相對倍數係數'), 0)} 倍本益比（同業 {fmt(m.pe_peer, 1)} 倍 × 泰瑞達過去十年比同業貴的 {fmt(m.rm, 2)} 倍）；上檔全部來自倍數，不是來自現金流。")(m.summ("第 9 節", "B", "EPS"))]),
    "kioxia": dict(name="Kioxia", why=W["kioxia"], repl=lambda m: [("@before:t2", m.t2b), ("倍數＝股價 ÷ 下一個會計年度末的共識每股淨值（個別來源見模型）。", "倍數＝股價 ÷ 約 2027 年底的共識每股淨值（個別來源見模型）。"), ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）")], title="Kioxia（鎧俠）", code="285A JP", glob="kioxia/dist/*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", ed=0, fyfmt=True, gaap="IFRS", basis="國際財務報導準則（IFRS）合併財報。每股數字是 2026 年 10 月一股分三股之後的口徑。", seg_pre="FY2025 的分部營收是實績；其中「AI 相關」是模型的拆分；", seg_assumed="營收的增減來自記憶體市場層的 NAND 營收（量與價）乘上 Kioxia 的份額與匯率。", watch="每季初的 NAND 合約價、日圓匯率、企業級 SSD 的出貨與同業（SanDisk 等）財報。",
                   fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                   core="照記憶體市場層的量與價往前推", key_basis="AI 相關是模型在 SSD 與儲存裡的拆分（假設）", intro="Kioxia 是 NAND 快閃記憶體廠；盈餘由 NAND 合約價的循環、AI 推論帶動的企業級 SSD 位元與日圓匯率決定（營收以美元計、成本以日圓計）。量與價讀自記憶體市場層。",
                   seg=[("SSD 與儲存", "SSD 與儲存"), ("智慧裝置", "智慧裝置"), ("其他", "其他")], key=("SSD 與儲存：AI 相關", "AI 相關 SSD"),
                   charts=[("營收：三個情境差多少？", "營收", None, 1, 0, "三個情境從 FY2027 起分歧；各情境用不同的價格路徑、顆數係數與份額（模型設定）。"),
                           ("營業利益率往哪裡走？", "營業利益率", "%", 100, 0, "推論：價格下跌時以日圓計的成本不會同步下降，所以利益率跟著合約價大幅波動。"),
                           ("AI 相關 SSD 營收：三個情境差多少？", "SSD 與儲存：AI 相關", None, 1, 0, "AI 相關是模型在 SSD 與儲存裡的拆分（假設），公司沒有這樣揭露。")],
                   inval="NAND 合約價的走勢與持續時間、日圓匯率、企業級 SSD 的位元成長。", limits=["NAND 合約價從 \u20602027 年起轉跌，之後跌多深、跌多久是假設，是全頁最大的不確定來源。", "同業比較法用股價淨值比；每股淨值的成長來自模型自己的獲利預估。"], vol_src="NAND 的量與價讀自記憶體市場層；另一側讀數只縮放 AI 企業級 SSD 的位元需求，價格路徑、供給與份額不動。", recon_src="NAND 的量與價讀自記憶體市場層，其中的產業部署量來自 Siliconomics；"),
    "intc": dict(name="Intel", why="伺服器 CPU 缺貨帶動資料中心事業大幅成長（模型已上修），但多賺的錢被晶圓代工虧損、大舉上調的資本支出與個人電腦下滑抵掉大半；兩個方法算出的價值仍遠低於現價。", title="Intel", code="INTC", glob="intc/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", gaap="GAAP", basis="美國一般公認會計原則（GAAP），歸屬 Intel。", seg_pre="2025 年的各事業營收是實績；", watch="季報的資料中心營收與供給是否解除短缺、晶圓代工（Intel Foundry）虧損、外部代工客戶與資本支出指引。",
                 intro="Intel 的獲利由兩個變數決定：晶圓代工（Intel Foundry）的虧損收斂速度與資本支出強度；產品事業（個人電腦 CCPG、資料中心與 AI 的 DCAI）是現金來源。DCAI 的成長主要來自伺服器 CPU 缺貨與漲價；只有約 16% 的營收（AI 伺服器裡的主機 CPU）跟著上游 AI 加速器的顆數走，其餘不隨顆數折減。", cal_note="會計年度近似日曆年；", core="照模型的假設往前推（資料中心成長、晶圓代工虧損收斂、資本支出）", key_basis="DCAI＝AI 伺服器主機 CPU（年增率 × 上游顆數係數，約占 16%）＋其他伺服器 CPU；年增率是假設", up_note="上游的量只影響 DCAI 裡的 AI 伺服器主機 CPU（約 16%），其餘是公司層級的假設；上游兩層的量還在對帳。", recon_src="上游的量（Siliconomics）只影響 DCAI 裡的 AI 伺服器主機 CPU；",
                 seg=[("個人電腦（CCPG）", "CCPG 營收"), ("資料中心與 AI（DCAI）", "DCAI 營收"), ("其他（All Other）", "All Other 營收"), ("外部代工", "外部代工營收")], key=("DCAI 營收", "資料中心與 AI（DCAI）"),
                 charts=[("外部代工營收：三個情境差多少？", "外部代工營收", None, 1, 1, "外部客戶（先進製程與先進封裝）帶來的代工營收；三個情境的路徑是假設。"),
                         ("晶圓代工的營業利益率：虧損收斂多快？", "Foundry 營業利益率", "%", 100, 0, "Intel Foundry（含對內）的營業利益率；收斂速度是假設，是模型命題的核心。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利在模型裡是倒推的（營業利益＋營業費用），不是獨立的假設。")],
                 inval="伺服器 CPU 缺貨與漲價能持續多久、晶圓代工虧損的收斂、外部代工客戶的訂單、資本支出占營收的比重、少數股權與股數的增加。", limits=["資料中心 2027 年約三成五的年增，其中約 22 個百分點是「第四季指引的水準維持一整年」就會有的，其餘約 13 個百分點是假設（公司說伺服器 CPU 顆數 2027 年再增逾三成、供不應求）；就算只維持第四季水準，上檔是 −72%，評等不變。2028 年起的減速是假設。", "晶圓代工虧損收斂與外部代工營收的路徑是假設。", "2026 年有大額業外損失，每股盈餘為負；2027 年起轉正是模型推估。", "少數股權損益逐年上升、股數因外部入股增加，都會稀釋歸屬股東的每股盈餘。"]),
    "vis": dict(name="世界先進", why="8 吋本業的稼動率與漲價都好，2027 年基準每股盈餘仍小幅增加；問題在新加坡 12 吋廠：建廠支出還沒付完，折舊從 2027 年起逐年加重，把 2028、2029 年的每股盈餘壓到比 2026 年低，客戶也已預付 489 億元、之後出貨不再收現。現價比樂觀情境的現金流價值還高。", title="世界先進", code="5347", pd=1, rev_scope="既有 8 吋業務（不含 VSMC）的", rev_scope_note="<b>口徑：</b>模型的反向 DCF 只動既有 8 吋業務，VSMC（新加坡 12 吋廠）的價值固定在基準，折現率反解時也不重估 VSMC；所以這裡的利益率與營收倍數是 8 吋業務的，和表 5 的合併營業利益率不同口徑。", glob="vis/dist/*.xlsx", cur="新台幣", seg_pre="模型沒有列 2025 年的分部拆分，圖從 2026 年開始；", y0=2026, watch="月營收、季報的稼動率與平均售價、新加坡 12 吋廠的量產進度。",
                why_noalt="模型不讀上游的產業量（營收由產能、稼動率與售價推），量的換讀不適用", core="照產能、稼動率與售價往前推", key_basis="產能 × 稼動率 × 售價 × 匯率；稼動率與售價是情境設定", no_upstream=True, up_note="",
                intro="世界先進的營收＝8 吋晶圓（產能 × 稼動率 × 美元售價 × 匯率）＋新加坡 12 吋廠 VSMC（2027 年第一季量產；產能 × 稼動率 × 售價）。獲利由 8 吋的稼動率與價格循環決定，VSMC 量產初期折舊重。",
                seg=[("8 吋晶圓", "8 吋晶圓營收"), ("VSMC（12 吋）", "VSMC 營收（12 吋）")], key=("8 吋晶圓營收", "8 吋晶圓"),
                charts=[("8 吋稼動率：三個情境差多少？", "稼動率", "%", 100, 0, "稼動率是情境的設定（假設）；2026 年含已公布各季與第四季指引。", "DEFG"),
                        ("VSMC 12 吋廠營收：三個情境差多少？", "VSMC 營收（12 吋）", None, 1, 1, "VSMC＝產能 × 稼動率 × 售價，2027 年第一季量產；稼動率與毛利率是情境設定。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "VSMC 未扣折舊的毛利率不低，但量產初期折舊超過毛利，會拉低合併毛利率（情境設定）。")],
                inval="8 吋稼動率與售價、VSMC 的量產進度與初期毛利率、中國成熟製程擴產的價格壓力。", limits=[_vis_life, "公司說 VSMC 原本的損益兩平門檻是每月 3 萬片、中介層可再降低；模型的基準情境要到滿載附近才損平，比公司說法保守。若公司說法完全成立，先前重算的上檔約 −29%，離中立最近，但還沒到。", _vis_pre, "同業比較法用本益比，不會反映 VSMC 還沒付完的建廠支出與客戶預付款，所以比現金流折現高很多；兩者的差距是這檔最大的不確定來源。", "稼動率、售價與 VSMC 毛利率都是情境設定的假設。", "VSMC 持股 60%，其損益的 40% 歸非控制權益。", "本公司歷史倍數沒有做調整（同業比較法係數 1；模型沒有取得本公司的歷史倍數資料）。", lambda m: "同業比較法用 2028 年每股盈餘（目標日之後的 12 個月），那是新加坡廠折舊壓低獲利的年份；改用 2027 年的" + _vis_e27(m), "模型說明頁記載：現金流折現的企業價值與明確期只含既有的 8 吋業務，VSMC 另外計價。", "2025 年每股盈餘在模型裡有兩個口徑：三情境摘要用 4.22 元，標準損益表用 4.30 元；圖 5 的年增率用前者。"]),
    "kaori": dict(name="高力", why=_kaori_why, title="高力熱處理", code="8996", glob="kaori/dist/*.xlsx", cur="新台幣", v01=True, lead7=lambda m: "三個情境差在 2028、2029 年對上游市場乘的倍數（個股自訂的假設）：冷卻市場 樂觀 " + fmt(m.N("圖8", "情境 A 2028 冷卻市場倍數", "In", "E20"), 2) + "／" + fmt(m.N("圖8", "情境 A 2029 冷卻市場倍數", "In", "E21"), 2) + "、保守 " + fmt(m.N("圖8", "情境 C 2028 冷卻市場倍數", "In", "E24"), 2) + "／" + fmt(m.N("圖8", "情境 C 2029 冷卻市場倍數", "In", "E25"), 2) + "；自建發電市場 樂觀 " + fmt(m.N("圖8", "情境 A 2028 自建發電倍數", "In", "E26"), 2) + "／" + fmt(m.N("圖8", "情境 A 2029 自建發電倍數", "In", "E27"), 2) + "、保守 " + fmt(m.N("圖8", "情境 C 2028 自建發電倍數", "In", "E30"), 2) + "／" + fmt(m.N("圖8", "情境 C 2029 自建發電倍數", "In", "E31"), 2) + "；基準＝上游原值。各情境另有自己的毛利率設定。", vol_keys=("設施冷卻市場", "自建發電市場"), vol_row="⁠2028–2029 年的冷卻市場與自建發電市場，基準用上游原值", noadj_why="沒有歷史前瞻倍數資料", seg_pre="液冷與燃料電池的拆分公司沒有揭露，各年都是模型假設（2026 年液冷占兩者合計 52%）；", watch="月營收、Bloom Energy 的出貨與訂單、橋科與新液冷廠的投產進度、毛利率。",
                why_noalt="模型基準讀的就是資料中心層（Wattonomics 的機房冷卻支出與自建發電設備支出），基準沒有另一側讀數可換（敏感度表另有把機櫃內占比改讀晶片層的案例）；量的測試改看模型對上游市場的倍數敏感度", upstream="Wattonomics（資料中心層；版本見模型協調頁）", core="照資料中心層的冷卻與自建發電支出往前推", key_basis="資料中心層的機櫃外冷卻支出 × 高力份額；份額與液冷、燃料電池的拆分都是假設", no_upstream=True, up_note="上游資料中心層 2030 年起新增容量下降，模型 2030 年起不讀市場、改用收斂法（年增率線性收斂到 3%）。",
                intro="高力的熱能產品營收＝上游市場 × 高力份額：液冷讀資料中心層（Wattonomics）的機櫃外冷卻支出，燃料電池熱組件（供應 Bloom Energy 的熱核心模組）讀自建發電設備支出；板式熱交換器是本業。2026 年營收預估年增 115%（含第四季估計），高於上游市場，所以模型推導的份額上升（份額還取決於液冷與燃料電池的拆分假設）；之後的份額是假設。",
                seg=[("液冷", "液冷營收"), ("燃料電池熱組件", "燃料電池營收"), ("板式熱交換器（含加熱器與其他）", "板式熱交換器（含加熱器與其他）")], key=("液冷營收", "液冷"),
                charts=[("液冷營收：三個情境差多少？", "液冷營收", None, 1, 1, "液冷營收＝資料中心層機櫃外冷卻支出 × 高力份額。三情境 2027 年相同，2028 年起對市場乘上各自的倍數（個股自訂的假設）。液冷與燃料電池的拆分不是公司揭露。", "CDEFG"),
                        ("燃料電池熱組件營收：三個情境差多少？", "燃料電池營收", None, 1, 1, "燃料電池營收＝資料中心層自建發電設備支出 × 高力份額；客戶集中在 Bloom Energy。拆分不是公司揭露。", "CDEFG"),
                        ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "毛利率與費用率的路徑是情境設定（假設）。")],
                inval="Bloom Energy 的出貨與高力的供應比重、液冷新平台客戶與新廠投產、毛利率能否守住 28% 上下、擴產期的資本支出。", limits=["公司只揭露「板式熱交換器」與「熱能產品」兩組比重；液冷與燃料電池的金額是模型假設。", lambda m: f"模型現行版本是 {m.ver}；公司簡報與年報原文未全文取得，法說內容取自媒體與摘要（模型說明頁記載）。", "本公司歷史倍數沒有做調整（同業比較法係數 1；沒有本公司的歷史前瞻倍數資料）。", lambda m: "2026 年＝前三季實績＋第四季估計：營收季增 " + pct(m.N("限制", "第四季營收季增", "In", f"E{m.r('In', 'q4g', exact=True)}"), 1) + "（10、11 月是公司公告的月營收，12 月假設和 11 月相同）。", "可轉換公司債 40 億元按價外、列為債務處理；轉換價是假設。", "稅後淨利以合併數近似歸屬母公司（非控制權益不到 1%）。"]),
    "wpg": dict(name="大聯大", why="模型讓記憶體營收與每股盈餘回落，營業利益率也回到公司過去五年的平均；現價對回落後獲利的本益比仍只有個位數。但同業比較和現價相當、看不出便宜，上檔幾乎全靠現金流折現；股價漲到現在的位置，剩下的上檔不夠列為買進。", title="大聯大", code="3702", glob="wpg/dist/*.xlsx", cur="新台幣", v01="WPG", pd=1, noadj_why="沒有歷史前瞻倍數資料", seg_pre="記憶體與非記憶體的拆分由公司口頭揭露的比重校準（2025 年約 25%、2026 年第二、三季 54%、58%），不是財報分部數字；", watch="月營收、記憶體合約價、應收帳款與短期借款、季報的營業利益率。",
                why_noalt="模型不讀上游的產業量（通路商的營收是零組件轉手量，沒有對應的上游市場值），量的換讀不適用", core="記憶體缺貨推高的營收與獲利回到常態後", key_basis="記憶體產品線 2027 年 −30%、2028 年 −15% 是模型假設；拆分由公司口頭揭露的比重校準", no_upstream=True, up_note="",
                intro="大聯大是亞洲最大的電子零組件通路商，毛利率約 4%。2026 年記憶體缺貨把營收與每股盈餘推到高點，同時應收帳款與短期借款跟著放大。模型假設 2027 年起記憶體正常化、營業利益率回到長期 1.8%（公司 2021–2025 年單季平均）。AI 伺服器拉貨對通路商是轉手量，增加的是營收與營運資金，不是單位利潤。",
                seg=[("記憶體", "記憶體產品線營收"), ("非記憶體", "非記憶體產品線營收")], key=("記憶體產品線營收", "記憶體"),
                charts=[("記憶體產品線營收：三個情境差多少？", "記憶體產品線營收", None, 1, 0, "記憶體產品線各年的年增率是情境設定（假設）；三情境 2025、2026 年相同。", "CDEFG"),
                        ("營業利益率往哪裡走？", "營業利益率", "%", 100, 2, "營業利益率的路徑是情境設定（假設）。"),
                        ("淨營運資金：三個情境各多少？", "淨營運資金", None, 1, 0, "淨營運資金＝營收 × 營運資金比例（模型取 0.19，示意）。營收下滑的年度營運資金減少、放出現金；這是現金流折現偏高的來源之一。", "CDEFG")],
                inval="記憶體價格與缺貨何時反轉、營業利益率能否守在 1.8% 以上、價格反轉時的庫存跌價與客戶信用、借款利率。", limits=[lambda m: "折現率約 " + pct(m.N("限制", "WACC", "Val", "B35"), 1) + "：按市值算負債約占資本三分之二，是循環高點；改用一般時期的負債比重，折現率幾乎不變，因為負債減少時股東要求的報酬也跟著降。", "同業比較和現價相當，上檔主要來自現金流折現；兩法權重改成 30% 或 70%，評等都還是中立。", "本公司歷史倍數沒有做調整（係數 1）。", "2026 年＝前三季實績＋第四季公司財測中點。", "2025 年每股盈餘用四季加總 5.40 元；另一個資料來源是 5.77 元（模型對帳頁記載）。", "特別股已於 2024 年底全數收回，模型不再扣除。"]),
    "anet": dict(foot_note="重點觀察與頁首中的公司 2027 年目標、共識每股盈餘與歷史溢價倍數（2.58、1.64 倍）取自公司法說、資料商與模型說明，非本頁讀出", name="Arista", why=lambda m: __import__("simple_cfg2")._anet(m), title="Arista Networks", code="ANET", glob="arista/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除項目依公司定義）。", seg_pre="2025 年的營收合計是實績，AI 與非 AI 的拆分含模型假設；", watch="2027 年各季營收有沒有跟上公司目標（營收約 185 億、AI 約 70 億美元）、公司何時給 2028 年指引、主要雲端客戶的資本支出指引、NVIDIA 乙太網路交換器與白牌的出貨。",
                 intro="Arista 的 AI 營收＝AI 後端交換器市場（讀上游網通模型）× 乙太網路占比 × Arista 份額；2028 年起再加機櫃內（scale-up）交換器：公司說 2028 年開始量產，份額一成是假設。非 AI（雲端前端、企業、園區）另依成長率推。2027 年的份額由公司的 AI 目標倒算，等於假設份額上升；2028 年起假設逐年流失。問題是就算 2027 年達標，2028 年以後的獲利撐不撐得住現價的倍數。",
                 seg=[("AI", "AI 營收"), ("非 AI", "非 AI 營收")], key=("AI 營收", "AI "), key_basis="AI 交換器市場 × 乙太網路占比 × Arista 份額；2027 年份額由公司 AI 目標倒算，占比與 2028 年起的份額是假設",
                 charts=[("AI 營收：三個情境差多少？", "AI 營收", None, 1, 1, "＝AI 後端交換器市場 × 乙太網路占比 × Arista 份額。2027 年照公司目標約 70 億美元，之後的份額與占比是假設；2028 年起含機櫃內（scale-up）交換器，假設拿非 NVIDIA 市場的一成。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設（AI 產品毛利率低於非 AI）。"),
                         ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "由毛利率與營業費用推得；營業費用按模型的費用彈性隨營收變動。")],
                 scen_note="到 \u20602029 年為止三個情境只差在上游顆數係數；之後到模型最後一年的延伸期，各情境另有自己的營收成長收斂目標與淨利率收斂設定（保守情境的淨利率較低），這會影響現金流折現，表 2 的保守低於基準主要來自這裡。", inval="公司 2027 年目標達不達得到、2028 年 AI 建置有沒有放慢、Arista 在 AI 後端乙太網路的份額（NVIDIA 乙太網路產品、白牌）、非 AI 營收成長、毛利率。", limits=["2027 年營收與 AI 營收直接採公司目標（有立場的說法），公司提醒能見度約兩季、2027 年下半年較不確定。", "AI 營收的定義與拆分含模型假設，公司只給目標或大致說法。", "2028 年起公司沒有給數字，份額與非 AI 成長都是假設。", "機櫃內（scale-up）交換器的份額一成（低 0%、高 20%）是假設；公司只說 2028 年量產、2027 年沒有重大營收。", "Ciena 的未來 12 個月每股盈餘 12.74 美元是由一般會計口徑的共識推算的；高低各一成，評等不變。", "表 6 的 Erste 2027 年每股盈餘 4.8 美元早於公司給 2027 年目標，只留作紀錄；共識 6.04 美元是 11 月 22 日的。", "Arista 的折現率約 12%、智邦約 7.5%，差別來自 β 與資本結構，兩檔的現金流折現不能直接互比。"], repl=[*__import__("simple_cfg2").PEER_NEW, ("5 家同業前瞻本益比中位數", "4 家同業（Credo 只列示、不計入）前瞻本益比中位數")]),
    "amd": dict(name="AMD", why=W["amd"], relabel=_amd_rl, repl=[("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）")], title="AMD", code="AMD", glob="amd/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除項目依公司定義）。", seg_pre="2025 年各事業營收是實績，資料中心內 GPU 與非 GPU 的拆分含模型假設；", watch="2027 年第一、二季的毛利率（靠近 55% 還是 49%）、資料中心營收，與 HBM 漲價有多少能轉嫁給客戶。",
                intro="公司說 2027 年總營收年增逾八成、資料中心占八成以上，模型的基準情境採用這個說法的下緣。現在的股價還要求兩件事：毛利率不要因 HBM 漲價掉太多，2028 年之後也要繼續高成長。第一件公司的說法偏樂觀、我們的成本推算偏保守，模型取中間；第二件還沒有證據。",
                seg=[("資料中心 GPU", "資料中心 GPU"), ("資料中心非 GPU", "資料中心非 GPU"), ("個人電腦與遊戲", "Client＋Gaming"), ("嵌入式", "Embedded")], key=("資料中心 GPU", "資料中心 GPU "), core="先照公司說法做到 2027 年營收，再看毛利率與 2028 年後的量",
                recon_rows=[("FY2027 總營收年增 vs 公司", "2027 年總營收年增（基準）對 公司說法下限（逾八成）", 0, "", True), ("FY2027 資料中心占營收", "2027 年資料中心占營收（基準）對 公司說法下限（逾八成）", 0, "", True),
                            ("FY2027 毛利率 vs 公司參考點", "2027 年毛利率（基準）對 公司參考點（2026 年第四季指引）", 1, "", True), ("FY2027 營收 vs 共識（Yahoo", "2027 年營收（基準）對 共識（Yahoo Finance 平均）", 1, "十億美元")],
                key_basis="加速器市場金額 × AMD 金額份額 × 售價係數；2027 年的售價係數由公司營收說法推得，不是查到的售價",
                charts=[("資料中心 GPU 營收：三個情境差多少？", "資料中心 GPU", None, 1, 1, "＝加速器市場金額 × AMD 金額份額 × 售價係數。2028 年下降，是因為模型共用的產業假設讓 AI 晶片總量在 2028 年消化；AMD 的多年大單是上限，不是確定訂單。"),
                        ("資料中心非 GPU（主要是伺服器 CPU）營收：三個情境差多少？", "資料中心非 GPU", None, 1, 1, "2027 年樂觀與基準採公司「伺服器營收翻倍」的說法，保守情境只增四成；2028 年起是假設。"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "2027 年是折中的假設。HBM 單價加倍、AMD 吸收一半，會讓毛利率掉到約 49%；公司沒有給 2027 年數字，只說 2026 年第四季（約 55%）是好的參考點。模型取兩者中間，之後各年用同一做法。")],
                inval="毛利率落在 49% 還是 55%、大單的上線時程與金額、AMD 在加速器的金額份額、伺服器 CPU 成長、認股權證稀釋。", scen_note="樂觀、保守另自 FY2027 起乘 AMD 自己的顆數係數，伺服器 CPU 的成長路徑也不同。", limits=["資料中心內 GPU 與非 GPU 的拆分（含 2025、2026 年）不是公司揭露的口徑，是模型假設。", "2027 年的營收、伺服器成長與營業費用採公司自己的說法，是有立場的來源，不是獨立驗證。", "2027 年毛利率 52% 是假設：公司參考點 55% 與 HBM 漲價推得的 49% 取中間。用哪一端，評等就不同。", "顆數係數用全體 AI 晶片的路徑（2028、2029 年約為原始規劃的 0.69、0.54 倍）。另一個讀法讓非 NVIDIA 平台少減一些（0.95、0.80 倍），理由是雲端業者自研晶片的占比維持；AMD 賣的不是自研晶片，所以不採，只把結果列在敏感度。", "2028、2029 年伺服器 CPU 成長 25%、15% 是假設，沒有來源；公司說這個市場未來三四年年增約五成。", "沒有放進目標價：美國 12 月的晶片出口管制法案，針對的是製造設備，對 AMD 營收沒有直接影響。"]),
    "asml": dict(name="ASML", banner=lambda m: __import__("simple_cfg2")._head_asml(m), why=lambda m: __import__("simple_cfg2")._asml(m), repl=lambda m: __import__("simple_cfg2")._repl_asml(m), title="ASML", code="ASML", glob="asml/dist/*.xlsx", cur="歐元", unit="歐元", munit="十億歐元", gaap="美國 GAAP", basis="公司財報口徑（美國一般公認會計原則）。", seg_pre="2025 年的系統與服務營收是實績；", watch="2027 年 1 月公布的全年指引與毛利率（公司已不公布季度訂單，改看指引、產能說法與系統出貨）、裝機基礎管理營收能否維持 2026 年下半年的水準、出口管制法案的設備清單（約 2027 年 4 月初）與荷蘭是否跟進、中國營收占比、主要晶圓廠（台積電、三星、SK 海力士、美光）的資本支出。",
                 intro="ASML 是極紫外光（EUV）微影設備的唯一供應者，營收由晶圓廠的微影設備支出與裝機基礎服務決定。系統營收＝需求與產能上限取小；需求跟晶圓前段設備市場與微影強度。基準情境的出貨由需求決定，2027 年用到產能上限的九成多；樂觀情境才碰到上限。所以問題不是產能，而是設備支出 2027 年後放緩時需求夠不夠，以及市場還願意給多少本益比溢價。",
                 core="照晶圓前段設備市場與微影強度往前推", key_basis="系統營收＝需求與產能上限取小；微影強度與價格是假設，產能增幅參考公司說法",
                 seg=[("系統", "系統營收"), ("裝機基礎管理（服務）", "裝機基礎管理（IBM）")], key=("系統營收", "系統"),
                 charts=[("系統營收：三個情境差多少？", "系統營收", None, 1, 1, "＝需求（晶圓前段設備市場 × 微影強度與價格）與產能上限取小。"),
                         ("中國占系統營收往哪裡走？", "中國占系統營收", "%", 100, 0, "2026 年模型假設中國占系統營收約兩成（公司說的是占總營收約兩成，模型套用到系統營收）。2027 年起因出口管制法案，樂觀與基準少四成、保守少六成（假設），之後持平；占比下降主要來自這個折損。", "DEFG"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設。")],
                 inval="晶圓前段設備支出的走向、EUV 與高數值孔徑機台的出貨與價格、中國營收占比、出口管制。", limits=["微影強度與中國營收路徑是假設；產能增幅參考公司說法。", "設備市場的 2027 年已經上調，模型沒有再提高微影占設備支出的比重（基準約 23%～25%，和 2025、2026 年的 24% 相近），以免重複計算。", "裝機基礎管理 2027 年的成長由 2026 年第三、四季推得；公司說升級銷售能否延續是最大變數，沒有給數字。", "公司說 2028 年漲價會全部反映，幅度沒有揭露；模型以每年 3% 的微影強度與價格概括（低 0%、高 6%）。"], vol_src="模型的量是晶圓前段設備市場（讀設備市場模型），其中 AI 相關的部分跟產業部署量走。", recon_src="模型讀設備市場模型，其中 AI 相關的設備跟產業部署量走；產業部署量讀自 Siliconomics，"),
    "advantest": dict(name="Advantest", relabel=__import__("simple_cfg2")._edge_first("advantest", _adv_edge), why=W["advantest"], title="Advantest（愛德萬測試）", code="6857 JP", glob="advantest/dist/*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", ed=0, fyfmt=True, gaap="IFRS", basis="國際財務報導準則（IFRS）合併財報。", seg_pre="FY2025 的分部營收是實績；", watch="1 月下旬第三季法說給的明年測試機市場規模、SoC 測試機營收能否守住下半年的速度、泰瑞達的財報、加速器的出貨量。",
                      fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                      intro="Advantest 的盈餘由 AI 加速器的 SoC 測試需求決定：SoC 測試機營收＝SoC 測試機市場（讀上游）× Advantest 市占；記憶體測試機跟 HBM 出貨位元與 DRAM 設備支出。問題是加速器顆數的成長在 FY2027 之後放緩時，測試機的投資會不會跟著回落。",
                      seg=[("SoC 測試機", "SoC 測試機"), ("記憶體測試機", "記憶體測試機"), ("其他", "", "rest")], key=("SoC 測試機", "SoC 測試機"), key_basis="SoC 測試機市場 × Advantest 市占；市占是由公司實績與指引推得後的假設",
                      charts=[("SoC 測試機營收：三個情境差多少？", "SoC 測試機", None, 1, 0, "＝SoC 測試機市場 × Advantest 市占。市占三個情境相同，差別只在市場規模。"),
                              ("記憶體測試機營收：三個情境差多少？", "記憶體測試機", None, 1, 0, "跟記憶體（HBM、DRAM）的測試需求。"),
                              ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "由毛利率與費用推得；路徑含假設。")],
                      inval="加速器顆數與每顆測試時間、Advantest 在 SoC 測試機的市占（對泰瑞達）、HBM 測試需求、日圓匯率。", limits=["SoC 測試機市占與每顆測試時間的路徑是假設。", "FY2027 最後一季（隔年 1 至 3 月）的測試機採購，三個情境都用樂觀情境的隔年市場，因為這批機台在前一年就決定；情境差從 FY2028 起。", "公司說 SoC 測試機年產能已超過 5,000 台、1 萬台的目標提前；產能不等於訂單，沒有直接換成營收。", "同業中 Lasertec 的每股盈餘是 10 月財報前的舊共識，它是最高值，不影響中位數。", "泰瑞達與本公司的 SoC 測試機市占合計，三個情境都約 98%，與泰瑞達模型對齊。", "美國出口管制法案只放進保守情境（中國營收少四成，假設）；條文沒有點名測試機，等清單公布再確認。沒有放進目標價：公司上限 2,800 億日圓的股票買回（約 1.5% 股數，現金同時流出，影響接近零）。"]),
    "disco": dict(name="Disco", why=W["disco"], title="Disco（迪思科）", code="6146 JP", glob="disco/dist/*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", ed=0, fyfmt=True, gaap="日本會計準則", basis="公司財報口徑（合併）。", seg_pre="FY2025 的營收合計是實績，裝置依用途的拆分含模型假設；", watch="1 月上旬的出貨額速報、累計出貨與合約負債何時轉成營收、HBM 與先進封裝的擴產、非 AI 後段（功率、車用等）的景氣。",
                  fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                  intro="Disco 做研削與切割設備和消耗品，營收由需要研削與切割的晶圓次數驅動；模型的拆分裡 FY2025 的 AI 相關裝置約占營收兩成。問題是 HBM 堆疊與先進封裝帶來的增量，能否抵過非 AI 後段的循環，撐住現價的本益比。",
                  seg=[("HBM 裝置", "HBM 裝置"), ("先進封裝裝置", "先進封裝裝置"), ("非 AI 裝置", "非 AI 裝置"), ("消耗品", "消耗品"), ("其他", "その他")], key=("HBM 裝置", "HBM 裝置"), key_basis="由 HBM 位元的增量與汰換推新機需求 × 市占；拆分與市占含假設",
                  charts=[("HBM 裝置營收：三個情境差多少？", "HBM 裝置", None, 1, 0, "跟 HBM 的堆疊層數與產能擴充；拆分含模型假設。"),
                          ("先進封裝裝置營收：三個情境差多少？", "先進封裝裝置", None, 1, 0, "跟先進封裝產能；拆分含模型假設。"),
                          ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "路徑是模型推估（含假設）。")],
                  inval="HBM 堆疊層數與擴產、先進封裝產能、非 AI 後段的景氣、Disco 的市占與日圓匯率。", limits=["裝置營收依用途（HBM、先進封裝、非 AI）的拆分公司沒有這樣揭露，含模型假設。", "公司只給到 12 月的累計預測，沒有全年指引；第四季營收用過去三年最低的季增 21.7% 推估（10%～29%）。", "FY2027 起的毛利率與銷管費，以 FY2026 的實績與指引校正過去 11 年的關係；這樣假設毛利率不會自動跳到歷史新高。", "同業中 Kokusai、Lasertec、東京精密的每股盈餘是財報前的舊共識，沒查到更新值。", "美國出口管制法案只放進保守情境（中國營收少四成，假設）；條文沒有點名研削與切割機，等清單公布再確認。", "AI 設備 FY2028 有兩種推法（產能增量、設備市場），差很多，沒有公司數字可以判斷，所以各取一半（假設）。"]),
    "innolight": dict(name="中際旭創", why=W["innolight"], title="中際旭創", code="300308 CH", glob="innolight/dist/*.xlsx", cur="人民幣", unit="人民幣元", munit="人民幣十億元", gaap="中國會計準則", basis="中國會計準則，淨利為歸屬母公司淨利；每股盈餘以 H 股發行後股數計。", seg_pre="2025 年的營收合計是實績，AI 與其他的拆分含模型假設；", watch="季報的毛利率與海外營收、主要雲端客戶的光模組採購、美國對中國光模組的限制、共同封裝光學（CPO）的導入進度。",
                      intro="中際旭創的 AI 營收＝AI 可插拔光模組市場（讀上游網通模型）× 中際旭創份額 × 單價係數，加上共同封裝光學（CPO）的光學部分 × 中際旭創 CPO 份額；其他營收（國內、電信）另依成長率推。市場定價像是 2027 年就是獲利高點（推論），模型的基準情境也在 2027 年見頂；所以爭點不是量夠不夠，而是本益比會不會回升。",
                      seg=[("AI", "AI 營收"), ("其他", "其他營收")], key=("AI 營收", "AI "), key_basis="AI 光模組市場 × 份額 × 單價係數；份額與單價是假設；2025、2026 年的 AI 占比來自「其他營收占 8%」的假設", gm25="2025 年（光模組業務口徑，模型代用；合併口徑見表 5）", gm_basis="2025 年是光模組業務的毛利率（模型代用；全公司口徑見表 5）；之後是模型推估（含假設）", gm_tail=" 2025 年是光模組業務口徑的代用值，與表 5 的合併口徑不同。",
                      charts=[("AI 營收：三個情境差多少？", "AI 營收", None, 1, 1, "＝AI 可插拔光模組市場 × 份額 × 單價係數＋CPO 光學 × CPO 份額。三個情境讀不同的 CPO 替代速度，保守情境另扣美國限制。"),
                              ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設。"),
                              ("淨利率往哪裡走？", "淨利率", "%", 100, 1, "由毛利率與費用推得；含假設。")],
                      inval="美國對中國光模組的限制、中際旭創的份額與降價速度、CPO 取代可插拔光模組的速度、毛利率。", limits=["AI 與其他營收的拆分含模型假設。", "美國限制的範圍、生效日與泰國產能是否豁免都未定；保守情境的份額折扣沒有實證，三個情境都套用時的結果見圖 1b。", "2027 年以後的獲利仍以 2026 年的費用水準往前推，其中含 2026 年的匯兌與公允價值損失；剔除後每股盈餘會略高。"], watch_top=_inno_watch, foot_note="重點觀察與橫幅中的公司說法與政策事件取自媒體報導，不是模型輸出",
                      relabel=_inno_hook, repl=__import__("simple_cfg2").OPT_REPL),
    "amat": dict(scen_note="三個情境都計入出口管制法案（\u20602027 年起，中國營收樂觀與基準少 20%、保守少 40%，假設）。", te_skip=("設備市場情境", "Wattonomics 錨定"), name="應用材料", why=W["amat"], title="Applied Materials（應用材料）", code="AMAT", glob="amat/dist/*.xlsx", cur="美元", unit="美元", munit="百萬美元", fyfmt=True, gaap="FY2023–FY2025 GAAP、FY2026 起非 GAAP", basis="FY2023–FY2025 是 GAAP，FY2026（四季實績）與預測年是公司的非 GAAP 口徑；兩者不能直接相比，跨口徑會讓利益率看起來升得較多。圖 5 的 FY2023、FY2024 是 GAAP，FY2025 起是非 GAAP。", seg_pre="FY2025 的分部營收用 FY2026 新聞稿的重編比較數（FY2026 起的分部口徑）；", watch="季報的下一季營收指引（公司只給單季指引）、中國營收占比與出口管制、主要晶圓廠的資本支出。",
                 fy="會計年度到 10 月底（FY2026＝2025年11月至2026年10月）",
                 intro="應用材料的營收約四分之三來自半導體系統，跟著晶圓廠設備支出走；成長集中在先進代工邏輯、DRAM 與 HBM、先進封裝，中國占上一年度營收 27%。問題是設備支出會不會見頂，以及出口管制會不會再收緊。",
                 relabel=lambda m: __import__("simple_cfg2")._evhook("amat")(m), repl=lambda m: __import__("simple_cfg2")._eq_repl("amat", m), core="照晶圓廠設備市場往前推", key_basis="半導體系統＝晶圓廠設備市場 × 份額；份額係數是假設",
                 seg=[("半導體系統", "半導體系統"), ("AGS 服務", "AGS 服務"), ("其他", "", "rest")], key=("半導體系統", "半導體系統"),
                 charts=[("半導體系統營收：三個情境差多少？", "半導體系統", None, 1, 0, "＝晶圓廠設備市場 × 應用材料份額。"),
                         ("AGS 服務營收：三個情境差多少？", "AGS 服務", None, 1, 0, "跟裝機基礎成長；FY2027 基準 15% 是公司 11 月法說的說法（利害關係方），區間 11%–19%。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型推估（含假設）。")],
                 inval="晶圓廠設備支出何時見頂、中國營收與出口管制、應用材料的份額。", limits=["份額係數與營業成本的變動比例是假設。", "FY2026 是四季實績。FY2027 不直接採第一季指引，而是由設備市場成長推得：第一季指引照 13 週年化約 412 億美元，模型全年約 416 億美元，等於假設後三季只比第一季高約 1%（已扣中國折損）；共識是 482 億美元。", "FY2027 有 53 週，模型沒有另外加這一週。", lambda m: (lambda q: f"同業中位數 {fmt(m.pe_peer, 1)} 倍是東京威力科創（{fmt(q[0], 1)} 倍）與科磊（{fmt(q[1], 1)} 倍）的平均，兩邊差距大；若中位數降到約 {fmt(m.pe_peer * (1.5 * m.px - m.tp_dcf) / m.tp_cadj, 1)} 倍以下，評等就變放空。")([m.wb.raw("Val", f"C{m.r('Val', k)}") for k in ("東京威力科創（", "科磊（")]), "公司說 \u20602027 年會再次跑贏市場（利害關係方說法），沒有放進基準：設備市場已上調三成，再加份額會重複計算。份額係數每年多升的情形見敏感度。"], vol_src="模型的量是晶圓廠設備市場（讀設備市場模型），其中只有 AI 相關的晶圓前段設備跟產業部署量走。", recon_src="模型讀設備市場模型，其中只有 AI 相關的設備跟產業部署量走；產業部署量讀自 Siliconomics，"),
    "vrt": dict(name="Vertiv", why=W["vrt"], relabel=_vrt_hook, title="Vertiv", code="VRT", glob="vrt/dist/*.xlsx", cur="美元", unit="美元", munit="十億美元", v01=True, vol_keys=("設施市場 2028–2032 倍數",), basis="美國一般公認會計原則（GAAP）合併財報。2026 年＝前三季實績＋第四季假設。", seg_pre="2025 年的營收合計是實績，資料中心設施產品的占比是模型假設（依公司的產品營收占比推估）；", watch="有機訂單成長與客戶預付款（公司 2026 年起不再揭露季度在手訂單）、2027 年初的公司指引、主要雲端客戶的資本支出。", repl=[("2030 年是收斂法延伸，不是由量推導。", "2030 年的設施市場讀上游資料中心層；利益率是收斂法延伸。"), ("設施市場 2028–2032低", "設施市場 2028–2032 年低"), ("設施市場 2028–2032高", "設施市場 2028–2032 年高"), ("Vertiv十年來的倍數", "Vertiv 歷史（模型註明只有 7 個有效年）的倍數"), ("同業比較法按十年歷史倍數乘上", "同業比較法按歷史倍數（本公司 7 個有效年）乘上")],
                lead7=lambda m: "模型的三個情境設定（模型原文）：" + "｜".join(m.S("圖8", f"情境 {x} 設定", "PL", f"A{m.r('PL', f'情境 {x}：')}").split("：", 1)[1] for x in "ABC") + "。",
                why_noalt="模型基準讀的就是資料中心層（Wattonomics 的機房設施支出：配電、不斷電系統、冷卻），基準沒有另一側讀數可換；量的測試改看模型對設施市場的倍數敏感度", upstream="Wattonomics（資料中心層；版本見模型協調頁）", core="照資料中心層的機房設施支出往前推", key_basis="資料中心層的機房設施可及市場 × Vertiv 份額；份額由公司營收反推校準，之後的相對值是假設", no_upstream=True, up_note="2030 年的設施市場直接讀上游資料中心層；2031、2032 年改成持平（假設），沒有照上游原來的下降路徑。終值建立在 2032 年，所以這個假設直接影響現金流折現。",
                intro="Vertiv 做機房電力（不斷電系統、配電）、熱管理（含液冷）與服務。資料中心設施產品營收＝資料中心層（Wattonomics）的機房設施可及市場 × Vertiv 份額；2026 年的份額由公司營收反推，之後的相對值是假設，在手訂單與客戶預付款只作文字佐證、沒有公式讀它；其餘營收（服務、備品、非資料中心）另依成長率推。",
                seg=[("資料中心設施產品", "資料中心設施產品營收"), ("其餘（服務、備品、非資料中心）", "其餘營收")], key=("資料中心設施產品營收", "資料中心設施產品"),
                charts=[("資料中心設施產品營收：三個情境差多少？", "資料中心設施產品營收", None, 1, 1, "＝資料中心層機房設施可及市場 × Vertiv 份額。三個情境對 2028 年起的市場乘上各自的倍數（個股自訂的假設）。資料中心設施產品的占比不是公司揭露的口徑。", "CDEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是情境設定（假設）。"),
                        ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "由毛利率與營業費用推得；含假設。")],
                inval="資料中心機房設施支出的走向、Vertiv 的份額（訂單與客戶預付款）、毛利率。", limits=["資料中心設施產品占營收的比重是模型假設，公司沒有這樣揭露。", "對帳表的共識每股盈餘是調整後口徑、模型是 GAAP，所以「模型比共識低」的幅度偏大；同業比較法已先加回收購攤銷，與同業同口徑。", "公司說法（投資人大會，利害關係方）：2030 年營收約 260 億美元、調整後營業利益率約 27% 以上；2025 年底在手訂單 150 億美元；客戶預付款九個月由 18 億升到 41 億美元。這些都沒有進基準。"]),
}
# 2026-12-19 起新增的個股設定放在 simple_cfg2.py（與既有設定分檔，方便並行編修）
try:
    from simple_cfg2 import CFG2, R2_REPL
    CFG.update(CFG2)
    for _k in ("vis", "gce"):
        CFG[_k]["repl"] = [*CFG[_k].get("repl", ()), *R2_REPL]
except ImportError:
    pass


def _codes(m, tx, s):
    """情境設定原文裡的輸入代號換成輸入頁的現值；其他只有模型端看得懂的註記改白話。"""
    v = lambda k: m.N("圖8", f"情境 {s} 設定 {k}", "In", f"E{m.r('In', k, exact=True)}")
    tx = re.sub(r"係數，?見(?:輸入表| ?In 頁)(?: ?um28_[ABC]、um29_[ABC])?(?=）)", lambda _: f"係數：CY2028 ×{fmt(v('um28_' + s), 2)}、CY2029 ×{fmt(v('um29_' + s), 2)}", tx)
    tx = re.sub(r"每位元成本年降 cd_[ABC]", lambda _: f"每位元成本每年降 {pct(v('cd_' + s), 0)}", tx)
    return tx.replace("；目標價權重視為樂觀", "，也就是不打折")


def build(key, argv):
    c = CFG[key]
    name = c["name"]
    m = (getattr(__import__("v01"), c["v01"] if isinstance(c.get("v01"), str) else "M2") if c.get("v01") else M)(name, c["glob"], unit=c.get("unit", "元"), munit=c.get("munit", "十億元"))
    m.fyfmt = c.get("fyfmt", False)
    m.te_skip = c.get("te_skip", ())   # 圖 4 要排除的整組情境列（列名含其中任一字串）
    if c.get("foot_note"):
        m.foot_note = c["foot_note"]
    m.relabel = c["relabel"](m) if c.get("relabel") else ()
    if c.get("rev_scope"):
        m.rev_scope, m.rev_scope_note = c["rev_scope"], c.get("rev_scope_note", "")
    if m.fyfmt:
        m.ed = 2
    if "why_noalt" in c:
        m.why_noalt = c["why_noalt"]
    if "ed" in c:
        m.ed = c["ed"]
    ed = 2 if m.unit == "美元" else m.ed
    y0 = c.get("y0", 2025); kc = "CDEFG"[y0 - 2025:]; o = 2026 - y0
    a2 = "2025、2026 年是實績" if m.na == 2 else "2025 年是實績"
    m.vol_keys = c.get("vol_keys", ())
    if "pd" in c:
        m.pd = c["pd"]
    m.summ_ng = c.get("summ_ng", False)
    if c.get("noadj_why"):
        m.noadj_why = c["noadj_why"]; m.noadj_why2 = "模型" + c["noadj_why"].replace("沒有", "沒有本公司的")
    N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
    un, px, tp, mu = m.unit, m.px, m.tp, m.munit
    yr = "會計年度 " if c.get("fy") else ""
    klab, knm = c["key"]
    kB = [None] * (1 - o) + m.summ("表1", "B", klab, kc); revB = m.summ("表1", "B", "營收"); epsB_ = m.summ("表1", "B", "EPS"); gmB = m.summ("表1", "B", c.get("gm_lab", "毛利率")); gmn = c.get("gm_lab", "毛利率")
    ksh = [(None if kB[i] is None else calc("表1", f"{knm} ÷ 營收 FY{m.sy0 + i}（基準）", kB[i] / revB[i], "PL 摘要 該列 ÷ 營收")) for i in range(5)]
    kg = calc("表1", f"{knm}營收 2028 ÷ 2026 − 1（基準）", kB[3] / kB[1] - 1, "PL 摘要 FY2028 ÷ FY2026 − 1")
    pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / epsB_[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
    e_g = calc("表1", "基準每股盈餘 2028 ÷ 2026 − 1", epsB_[3] / epsB_[1] - 1, "PL 摘要 EPS FY2028 ÷ FY2026 − 1")
    props = [[f"{knm}營收", f"2026 年 {fmt(kB[1], 1)} → 2027 年 {fmt(kB[2], 1)} → 2028 年 {fmt(kB[3], 1)} {mu}（兩年 {spct(kg, 0)}）", c.get("key_basis", "推導見上方的模型命題；份額與單位金額含假設")],
             [f"{knm}占營收", f"2026 年 {pct(ksh[1], 0)} → 2027 年 {pct(ksh[2], 0)} → 2028 年 {pct(ksh[3], 0)}", "由上一項與總營收算出"],
             [gmn, f"2025 年 {pct(gmB[0], 1)} → 2026 年 {pct(gmB[1], 1)} → 2027 年 {pct(gmB[2], 1)} → 2028 年 {pct(gmB[3], 1)}", (c["gm_basis"] if c.get("gm_basis") else "FY2025、FY2026 是實績；之後的路徑是假設" if c.get("fy") and not m.fyfmt else a2 + "；之後是模型推估（含假設）")],
             (["上游市場的量", c["vol_row"], "模型自訂的測試幅度；結果見圖 1"] if c.get("vol_row") else ["量", m.why_noalt, "—"] if m.noalt else ["資料中心部署量（量）", f"資料中心層換算值是模型基準的 {fmt(m.alt_ratio, 2)} 倍（⁠2028 年）", "模型基準讀晶片層；換成較低讀數的結果見圖 1"]),
             ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍", ("同業比較法沒有做歷史倍數調整（表 3）" if m.noadj else f"同業比較法按十年歷史倍數乘上 {fmt(m.rm, 2)}（表 3）")]]
    sec1 = m.sec1(f"模型的命題：{c['intro']}" + (c["fy"] + "；" if c.get("fy") else c.get("cal_note", "會計年度＝日曆年；")) + f"金額為{c['cur']}。", props,
                  f"核心問題：{c.get('core', '照市場層的量往前推')}，{name}能賺多少、現價反映了多少。<b>基準情境每股盈餘 2026 年 {fmt(epsB_[1], ed)} → 2028 年 {fmt(epsB_[3], ed)} {un}{"（" + spct(e_g, 0) + "）" if epsB_[1] > 0 else "（由虧損轉為獲利）"}</b>；現價是 2027 年的 {fmt(pe27, 1)} 倍。")
    sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev(); sec5 = m.sec_pl(m.eps_take(), gaap=c.get("gaap", "GAAP" if un == "美元" else "IFRS"), basis=(c["basis"] + m.est_note() if c.get("basis") else None))
    SEGc = c["seg"]
    if any(len(t) == 3 and t[2] == "rest2" for t in SEGc):   # 兩層結構：父項 − 已列子項
        par = {"mrvl": "資料中心", "mpi": "探針卡"}[key]
        pv = m.summ("圖6", "B", par, kc)
        SEGc2 = []
        for t in SEGc:
            if len(t) == 3 and t[2] == "rest2":
                kids = [m.summ("圖6", "B", x[1], kc) for x in SEGc if len(x) == 2 and x[1] in c["kids"]]
                SEGc2.append((t[0], [calc("圖6", f"{t[0]} FY{m.sy0 + (y0 - 2025) + i}（基準）", pv[i] - sum(k[i] for k in kids), f"PL 摘要「{par}」− 已列子項") for i in range(len(kc))], "vals"))
            else:
                SEGc2.append(t)
        SEGc = SEGc2
    if c.get("seg_assumed"):
        m.seg_assumed = c["seg_assumed"]
    c6 = m.seg(SEGc, y0=y0, pre=c.get("seg_pre"))
    c7 = card("c7", "圖 7", "「量」：換成資料中心層較低的讀數，目標價差多少？", (m.vol_sentence(tp_q=True) if "tp_q" in m.vol_sentence.__code__.co_varnames else m.vol_sentence()),
              hbar_chart([("模型基準（讀晶片層的量）", tp), ("改用資料中心層讀數", m.tp_alt)], un, colors=[RCOL[m.rate], RCOL[m.rate_alt]], ref=(px, f"現價 {fmt(px, m.pd)}"), ml=260),
              c.get("vol_src", "模型的量（資料中心部署量或加速器顆數）讀自上游 Siliconomics。") + f"另一側讀數＝⁠2027–2029 年把產業量換成資料中心層換算值（⁠2028 年為基準的 {fmt(m.alt_ratio, 2)} 倍），只下修基準與保守情境，樂觀情境不變，整本重算。", "Coord 兩讀數的加權目標價。")
    sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + ("" if m.noalt else c7)
    cards = ""
    for i, ch in enumerate(c["charts"]):
        q, lab, u, sc, d, how = ch[:6]
        cols = ch[6] if len(ch) > 6 else "CDEFG"
        how = how(m) if callable(how) else how
        tail = (c.get("gm_tail", " " + a2 + "。") if lab in ("毛利率", "營業利益率", "營業利益") else "" if "seg_pre" in c else " 2025、2026 年的產品別拆分不是公司揭露，含券商說法或模型假設。" if cols[0] == "C" else "")
        cards += m.scen3(f"c{8 + i}", f"圖 {8 + i}", q, lab, u or mu, src="summ", cols=cols, scale=sc, d=d, how=how + tail)
    lead7 = ""
    if "seg_pre" in c:
        defs = []
        for sc_, nm_ in zip("ABC", ("樂觀", "基準", "保守")):
            j_ = next((j for j in sorted(m.idx["PL"]) if re.match(rf"情境 {sc_}(（[^）]*）)?：", str(m.idx["PL"][j].get("A", "")))), None)
            if j_ is None:
                continue
            raw_ = S("圖8", f"情境 {sc_} 設定", "PL", f"A{j_}")
            tx = re.sub(r"[；（]?v0\.\d+ 起本庫基準＝情境 B）?", "）" if "（顆數係數" in raw_ else "", raw_.split("：", 1)[1])
            if sc_ == "A" and tx.startswith("基準（") and tx.endswith("）"):
                tx = tx[3:-1]
            tx = re.sub(r"CY2028–29(（[^）]*）)?( ?顆數)? ×0\.6(?=[；）])", r"CY2028、CY2029\1\2 ×0.60、×0.47", tx)   # 模型說明文字還是舊寫法；保守係數 2029 年實際是 0.472
            defs.append(f"{nm_}＝{_codes(m, tx, sc_)}")
        lead7 = "" if len(defs) < 3 else ("三個情境的量：樂觀用上游原始顆數；基準與保守從日曆年 2028 起對顆數打折（係數的現值見模型輸入頁）。" + c.get("scen_note", "各情境另有自己的份額、價格等設定，見模型說明頁。") if any("×0.8" in x for x in defs)
                 else "模型的三個情境設定（模型原文；CY＝日曆年）：" + "｜".join(defs) + "。")
    if c.get("lead7"):
        lead7 = c["lead7"](m)
    sec7 = sec("s7", f"7　{name} 專屬", lead7) + cards
    sec8 = m.sec_recon(extra_rows=[m.recon_row("表6", *x) for x in c.get("recon_rows", ())])   # recon_rows：Recon 頁額外對照列（標籤前綴、頁面名稱、小數位、單位、是否百分點）
    inval = m.std_inval() + [f"<b>營運面</b>：{c['inval']}", "<b>每季可觀察</b>：" + c.get("watch", "月營收或季報、法說的產品比重與毛利率、主要雲端客戶的資本支出指引。")]
    limits = c["limits"] + [c.get("up_note", "量讀自上游；上游兩層（晶片層、資料中心層）的量還在對帳。")]
    limits = [y for y in (x(m) if callable(x) else x for x in limits) if y]   # 個股設定可放函式（由模型讀數產生文字）
    sec9 = m.sec_data(inval, m.std_pend(), limits, upstream=c.get("upstream") or ("不適用（模型不讀上游的量）" if c.get("no_upstream") else "Siliconomics"))
    banner = m.std_banner(name, f"基準每股盈餘 2026 年 {fmt(epsB_[1], ed)} → 2028 年 {fmt(epsB_[3], ed)} {un}。")
    obs = m.std_obs([
        f"<b>{knm}的比重。</b>{knm}占營收 2026 年 {pct(ksh[1], 0)} → 2028 年 {pct(ksh[3], 0)}；{knm}營收兩年 {spct(kg, 0)}。" + c.get("key_note", ""),
        f"<b>每股盈餘。</b>基準情境 2026 年 {fmt(epsB_[1], ed)} → 2027 年 {fmt(epsB_[2], ed)} → 2028 年 {fmt(epsB_[3], ed)} {un}；現價是 2027 年的 {fmt(pe27, 1)} 倍。",
        f"<b>{gmn}。</b>{c.get('gm25', '2025 年實績')} {pct(gmB[0], 1)} → 基準情境 2027 年 {pct(gmB[2], 1)} → 2028 年 {pct(gmB[3], 1)}。"])
    if c.get("why"):
        sec1, banner, obs = m.core(sec1, banner, obs, c["why"](m) if callable(c["why"]) else c["why"], (c["watch_top"](m) if callable(c.get("watch_top")) else c.get("watch_top")) or c.get("watch", "季報或月營收、法說的產品比重與毛利率、主要雲端客戶的資本支出指引。"), c.get("scen", ""))
        if getattr(m, "gate", ""):   # 在評等門檻上的個股：頁首第一段就寫兩個評等都站得住
            assert banner.count(f"{m.rate}。") == 1, banner
            banner = banner.replace(f"{m.rate}。", f"{m.rate}。<b>{m.gate}</b>")
    if c.get("banner"): banner = c["banner"](m)   # 個股自訂頁首第一段（例：離評等門檻很近時先講）
    if c.get("banner_head"):   # 個股設定：頁首第一句（例：在門檻上，兩個評等都站得住）
        banner = banner.replace("<p>", "<p>" + c["banner_head"](m), 1)
    body = sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9
    if c.get("fy") and not m.fyfmt:   # 會計年度不是日曆年、且 FY2026 已是實績的公司
        for x, y in (("台灣採用的國際財務報導準則（IFRS）合併財報，歸屬母公司。2026 年含已公布各季實績與第四季估計。", "美國一般公認會計原則（GAAP）。FY2025、FY2026 是實績，FY2027 起是模型預估。"),
                     ("2026 年含已公布各季與第四季估計，2027 年起是基準情境預估。", "FY2026 的營收合計是實績（AI 與非 AI 的拆分含假設），FY2027 起是基準情境預估。"),
                     ("倍（⁠2028 年）", "倍（日曆年 2028 年）"), ("月營收或季報", "季報"), 
                     ("2023–2025 年實績，2026–2030 年基準情境預估", "FY2023–FY2026 實績，FY2027–FY2030 基準情境預估"), ("FY2026 預估", "FY2026")):
            body = body.replace(x, y)
    rp = c.get("repl", ())
    for x, y in rp(m) if callable(rp) else rp:   # 可放函式（由模型讀數產生文字）
        if x.startswith("@before:"):   # 在指定卡片之前插入整張卡
            k = f'id="{x[8:]}"'; i = body.rindex("<", 0, body.index(k)); body = body[:i] + y + body[i:]; continue
        assert x in body, x
        body = body.replace(x, y)
    if c.get("no_upstream"):
        body = body.replace("模型把 ⁠2027 年以後標為「對帳中」（上游兩層的量還沒對齊）。", "")
    if c.get("recon_src"):
        assert "量讀自 Siliconomics；" in body
        body = body.replace("量讀自 Siliconomics；", c["recon_src"])
    m.finish(f"{c['title']}（{c['code']}）個股閱讀頁", f"金額：{c['cur']}" + ("；" + c["fy"].split("；")[0].replace("\u2062", "") if c.get("fy") else ""), banner, m.std_tiles(), obs, body, argv[1:])


if __name__ == "__main__":
    build(sys.argv[1], sys.argv)
