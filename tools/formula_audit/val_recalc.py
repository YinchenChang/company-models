"""估值寫在 Val（或 CF、PL）頁的模型：每檔列出口徑，由輸入與營業利益列另算折現率、FCFF、終值、企業價值與 DCF 目標價。

程式不讀模型的公式，也不執行它；只讀輸入值（In 頁具名儲存格）與損益／現金流列的數值，算式由這裡自己寫。
口徑（哪些項目加減、評價日到第一期末多久、除以哪個股數）寫在 SPEC，一檔一筆。列名或欄位改動使程式讀不到時算「不符」，不會靜默略過。
"""
import datetime
import re

from openpyxl.utils import column_index_from_string as colno

num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
day = lambda x: x.date() if isinstance(x, datetime.datetime) else x if isinstance(x, datetime.date) else datetime.date(1899, 12, 30) + datetime.timedelta(days=int(x))


class M:
    """一本活頁簿的取值小工具。"""
    def __init__(s, d, n): s.d = d; s.n = n; s.out = []; s.ns = {k: v[2] for k, v in n.items() if num(v[2])}
    def e(s, x):
        """以具名輸入算一個式子（口徑表裡寫的，不是模型的公式）。"""
        return x if num(x) else eval(x, {"__builtins__": {}, "max": max, "min": min}, s.ns)
    def yrs(s, a, b="val_date", basis=365):
        g = lambda k: day(s.n[k][2]) if isinstance(k, str) else datetime.date(*k)
        return (g(a) - g(b)).days / basis
    def row(s, sh, rx, k=0, cols=None, head=None):
        """第 k 個列名符合 rx 且有數字的列；cols 例 'G:L' 或 'N,G:L'；head 給區塊標題時，從那一列往下找第一個。"""
        J = []; lo = 0
        if head: lo = next((i for i, r in enumerate(s.d[sh]) if isinstance(r[0], str) and re.search(head, r[0])), None); k = 0
        if lo is None: raise LookupError(f"{sh} 找不到區塊「{head}」")
        for p in (cols or "B:Z").split(","):
            a, _, b = p.partition(":"); J += list(range(colno(a) - 1, colno(b or a)))
        for r in s.d[sh][lo:]:
            if isinstance(r[0], str) and re.search(rx, r[0].strip()) and any(num(r[j]) for j in J if j < len(r)):
                if k == 0:
                    q = [r[j] if j < len(r) and num(r[j]) else None for j in J]
                    return [x or 0 for x in q] if cols else [x for x in q if x is not None]
                k -= 1
        raise LookupError(f"{sh} 找不到「{rx}」")
    def ck(s, name, mine, mod, tol=1e-6):
        if not num(mod) or abs(mine - mod) > max(1e-6, tol * abs(mod)): s.out.append((name, mine, mod, None))


def capm(m, E, D, kd, ke="rf+beta*erp"):
    a, b = m.e(E), m.e(D); m.ke = m.e(ke); return (a * m.ke + b * m.e(kd)) / (a + b) + m.ns.get("wacc_adj", 0)


nopat = lambda e, t: e - max(0, e) * t   # 虧損年不認列稅負抵減
addup = lambda *p: [sum(k * r[i] for k, r in p) for i in range(len(p[0][1]))]


def value(m, s, flows, years, T, last, w, g, ro, bridge, shares, unit=1, push=0, less=0, floor=False, extra=0, tail=0, lastf=None, cap=False):
    """FCFF 逐期折現＋終值 → 每股（目標時點）。last：終年 NOPAT；tail：終值另扣的永續現金支出（次年值）。"""
    pv = sum(f / (1 + w) ** t for f, t in zip(flows, years)); last = max(0, last) if cap else last
    tv = (lastf * (1 + g) / (w - g)) if m.ns.get("tv_alt") == 1 and lastf is not None else (last * (1 + g) * (1 - g / ro) - tail) / (w - g)
    ev = pv + tv / (1 + w) ** T + extra
    eq = (max(0, ev) if floor else ev) + bridge
    return dict(pv=pv, tv=tv, ev=ev, eq=eq, ps=eq * unit / shares * (1 + m.ke) ** push - less)


# ---------- 1 軟體股：CF 頁，情境 A、B、C 由上而下 ----------
def soft(m, end, bridge, n=6, cols="F:L", less=0, E="px*sh_val", kd="kd_pre*(1-tax)", sh="sh_val", v="C", first=None, ext=False, tp=r"^每股價值（目標時點"):
    w = capm(m, E, "debt_0", kd); ro = w + m.e("ronic_sp"); g = m.e("g_tv"); m.ck("WACC", w, m.ns["wacc"]); m.ck("RONIC", ro, m.ns["ronic"])
    if sh == "sh_val": m.ck("評價股數", m.e("sh_wd") if m.ns.get("sh_alt") == 1 else m.e("sh_basic+opt_dil") + (m.e("rsu_dil") + m.ns.get("prsu", 0)) * m.e("1-forfeit"), m.ns["sh_val"])
    t0 = m.yrs(end)
    for k, s in enumerate("ABC"):
        R = lambda rx: m.row("CF", rx, k, cols)
        eb = R("^營業利益（GAAP"); no = [nopat(x, m.e("tax")) for x in eb]
        f = addup((1, no), (1, R("^＋折舊")), (-1, R("^− 資本支出")), (1, R("^＋營運資金")), (m.e("sbc_ab") and 1, R("^＋股票薪酬加回")))
        N = len(f)
        if ext and not m.e("ext_on"): f, no = f[:6], no[:6]; N = 6
        full = f[-1]
        if first: f[0] -= m.e(first)
        q = value(m, s, f, [t0 / 2] + [t0 + i + .5 for i in range(N - 1)], t0 + N - 1, no[-1], w, g, ro, m.e(bridge), m.e(sh), push=m.yrs("tp_date"), less=m.e(less), lastf=full)
        m.ck(s + " 終值", q["tv"], m.row("CF", "^終值$|^終值（", k, v)[0]); m.ck(s + " 企業價值", q["ev"], m.row("CF", "^企業價值 EV", k, v)[0]); m.ck(s + " 每股", q["ps"], m.row("CF", tp, k, v)[0])
        m.tp[s] = m.row("CF", r"^加權用每股價值（目標時點", k, v)[0] if any(isinstance(r[0], str) and r[0].startswith("加權用每股價值（目標時點") for r in m.d["CF"]) else q["ps"]
        if m.ns.get("ev_floor") == 1: m.ck(s + " 加權用每股", max(0, (max(0, q["ev"]) + m.e(bridge)) / m.e(sh)) * (1 + m.ke) ** m.yrs("tp_date") - m.e(less), m.tp[s])


# ---------- 2 日本遊戲與趨勢科技：PL 列營業利益，Val 頁 B、C、D 欄 ----------
def japan(m, end, half, bridge, shares, cols, wc=None, less=None, half_wc=None, prior=None, da="dan_r-capex_r", prorate=False, floor=True, tp="^DCF 目標價（推到", clip=True):
    w = m.e("rf+beta*erp"); m.ke = w; w += m.e("wacc_adj"); g = m.e("g_tv"); t0 = m.yrs(end); f1 = chr(ord(cols[0]) - 1)
    m.ck("WACC", w, m.row("Val", "^WACC")[0])
    for k, s in enumerate("ABC"):
        full = f"{f1}:{cols[-1]}"; R = lambda rx, c=full: m.row("PL", rx, k, c)
        rv = R("^合併營收"); sbc = m.e("sbc_r"); no = [nopat(o - sbc * r, m.e("te")) for o, r in zip(R("^營業利益($|（)"), rv)]
        inc = R(wc) if wc else [m.e("nwc_k") * (a - b) for a, b in zip(rv, [R("^合併營收", chr(ord(f1) - 1))[0]] + rv)]
        if m.key == "capcom": inc = addup((1, inc), (1, R("^仕掛品增加")))
        f = [a + m.e(da) * r - i for a, r, i in zip(no, rv, inc)]
        if prorate: f[0] *= t0
        else:
            hr, ho = R(half + "營收", f1)[0], R(half + "營業利益", f1)[0]
            hw = R(half_wc, f1)[0] if half_wc and m.key == "nintendo" else m.e("nwc_k") * (hr - m.e(prior)) + (R(half_wc, f1)[0] if half_wc else 0)
            f[0] = nopat(ho - sbc * hr, m.e("te")) + m.e(da) * hr - hw
        last = sum(no[1:]) / len(no[1:]) if m.ns.get("tv_cyc") == 1 else no[-1]
        dps = m.e(less) if less else R("^每股股利", f1)[0] - m.e("div_int") + R("^每股股利", cols[0])[0] / 2
        q = value(m, s, f, [t0 / 2] + [t0 + i + .5 for i in range(len(f) - 1)], t0 + len(f) - 1, last, w, g, w, m.e(bridge), m.e(shares), 1000, m.yrs("tp_date"), dps, floor, lastf=f[-1], cap=not floor)
        m.ck(s + " 終值", q["tv"], m.row("Val", "^終值 ?.{0,8}FY2033", 0, "BCD"[k])[0]); m.ck(s + " 企業價值", q["ev"], m.row("Val", "^企業價值 EV", 0, "BCD"[k])[0])
        m.tp[s] = max(0, q["ps"]) if clip else q["ps"]; m.ck(s + " 每股", m.tp[s], m.row("Val", tp, 0, "BCD"[k])[0])


# ---------- 3 資安股：PL_A、PL、PL_C 三頁，彙總在 C 欄 ----------
def security(m, E, D, kd, bridge, shares, flows, years, T, fl=False):
    w = capm(m, E, D, kd); g = m.e("g"); r = w + m.e("ronic_x"); m.ck("WACC", w, m.ns["wacc"])
    for s, sh in zip("ABC", ("PL_A", "PL", "PL_C")):
        m.sh = sh; f, last, lf, x = flows(m, w)
        q = value(m, s, f, years(m, len(f)), T(m, len(f)), last, w, g, r, m.e(bridge), m.e(shares), push=m.yrs("tp_date"), floor=fl and m.ns.get("ev_floor") == 1, extra=x, lastf=lf)
        m.ck(s + " 企業價值", q["ev"], m.row(sh, "^企業價值 EV", 0, "C")[0]); m.tp[s] = max(0, q["ps"]); m.ck(s + " 每股", m.tp[s], m.row(sh, "^DCF 目標價", 0, "C")[0])


def fl_basic(first=None, sub=None, stub=None):
    def f(m, w):
        R = lambda rx, c="F:K": m.row(m.sh, rx, 0, c); t = m.e("tax_dcf"); eb = R("^GAAP EBIT")
        x = addup((1, [nopat(a, t) for a in eb]), (1, R("^折舊與攤銷")), (-1, R("^資本支出")), (1, R("^營運資金淨流入")))
        if sub: x[0] -= m.row(m.sh, sub, 0, "F")[0]
        lf = x[-1]
        if stub: x = [R(stub, "E")[0]] + x
        return x, nopat(R("^終端年 EBIT", "C")[0], t), lf, 0
    return f


def fl_ext(m, w, tax=None):
    """Zscaler：FY2033–FY2037 延伸期在同一頁 L:P 欄。"""
    on = m.e("ext_on"); c = "F:P" if on else "F:K"; R = lambda rx, c=c: m.row(m.sh, rx, 0, c); t = m.e("tax_dcf"); eb = R("^GAAP EBIT")
    x = addup((1, [nopat(a, t) for a in eb]), (1, R("^折舊與攤銷")), (-1, R("^資本支出（")), (1, R("^營運資金淨流入")))
    return x, nopat(eb[-1] if on else R("^終端年 EBIT", "C")[0], t), x[-1], 0


def fl_net(m, w):
    """Cloudflare：FY2027 起＋延伸期另一區塊；現金稅率逐年；合約在 FY2033 後另計。"""
    sh = m.sh; R = lambda rx, k=0, c="M,F:K": m.row(sh, rx, k, c); tx = R("^DCF 現金稅率")
    x = addup((1, [nopat(a, b) for a, b in zip(R("^GAAP EBIT"), tx)]), (1, R("^折舊與攤銷")), (-1, R("^資本支出（購置")), (1, R("^營運資金淨流入")))
    last = nopat(R("^終端年 EBIT", 0, "C")[0], tx[-1]); lf = x[-1] - R("^其中合約 FCFF", 0, "K")[0]
    if m.e("ext_on"):
        eb = m.row(sh, "^EBIT（GAAP 口徑", 0, "C:G"); te = m.row(sh, "^現金稅率（沿用", 0, "C:G")
        y = addup((1, [nopat(a, b) for a, b in zip(eb, te)]), (1, m.row(sh, "^折舊（占", 0, "C:G")), (-1, m.row(sh, "^資本支出（占", 0, "C:G")), (1, m.row(sh, "^營運資金淨流入（比率", 0, "C:G")))
        x += y; last = nopat(eb[-1], te[-1]); lf = y[-1]
    return x, last, lf, m.row(sh, "^合約 FY2033", 0, "C")[0]


# ---------- 4 NEC、NRI、Samsung SDS：Val 頁一情境一區塊 ----------
def asia_it(m, E, D, bridge, shares, cols, end, less, lease=False, minus=()):
    w = capm(m, E, D, "kd*(1-tax)"); g = min(m.e("g_tv"), m.e("rf")); r = w + m.e("ronic_sp"); t0 = m.yrs(end); m.ck("WACC", w, m.row("Val", "^WACC")[0])
    for k, s in enumerate("ABC"):
        R = lambda rx, c=cols: m.row("Val", rx, k, c); no = [nopat(x, m.e("tax")) for x in R("^營業利益")]
        li = R("^−租賃利息") if lease else [0] * len(no)
        f = addup((1, no), (1, R("^＋折舊")), (-1, R("^−資本支出")), (-1, R("^−營運資金")), (-1, li), *[(-1, R(x)) for x in minus])
        b = m.e(bridge); n = len(f) - 1
        q = value(m, s, f, [t0 / 2] + [t0 + i + .5 for i in range(n)], t0 + n, no[-1], w, g, r, b, 1, tail=li[-1] * (1 + g))
        n_sh = m.e(shares); eq = q["eq"]
        if m.key == "samsungsds":
            on = m.e("conv_on") == 2 or (m.e("conv_on") == 1 and eq * 1000 / m.e("sh_out+cb_sh") > m.e("cb_px")); n_sh += on * m.e("cb_sh"); eq -= 0 if on else m.e("cb_face")
        dps = less(m, k) if callable(less) else m.e(less)
        m.tp[s] = max(0, eq * 1000 / n_sh * (1 + m.ke) ** m.yrs("tp_date") - dps)
        m.ck(s + " 企業價值", q["ev"], m.row("Val", "^企業價值 EV", k, "B")[0]); m.ck(s + " 每股", m.tp[s], m.row("Val", "^DCF 情境 .*每股價值推到", k, "B")[0])


# ---------- 5 新雲與 Oracle：Thesis／PL 列營業利益，Val 頁 C、D、E 欄 ----------
def cloud(m, E, D, net, shares, tax, eb, da, cx, src, cols, ccols, years, T, last, nol=0, less="0", alt=None, h1=None):
    w = capm(m, E, D, f"kd*(1-{tax})"); g = m.ns.get("tp_g"); g = m.row("In", "^tp_g$", 0, "E")[0] if g is None else g; r = w + m.e("ronic_adj"); t = m.e(tax); m.ck("WACC", w, m.ns["wacc"])
    for k, s in enumerate("ABC"):
        R = lambda sh, rx, c: m.row(sh, rx, k, c)
        ebit = R(src, eb, cols)
        x = [ebit, R(src, da, cols), R(*cx, cols if cx[0] == src else ccols), R("CF", "^客戶預付流入", ccols), R("CF", "^預付認列", ccols), R("CF", "^營運資金增加", ccols)]
        if h1: h1(m, x)
        f = addup((1, [nopat(z, t) for z in x[0]]), (1, x[1]), (-1, x[2]), (1, x[3]), (-1, x[4]), (-1, x[5]))
        bs = last(m, R)
        q = value(m, s, f, years, T, nopat(bs, t), w, g, r, 0, 1)
        ev = max(q["ev"], alt(m, k)) if alt and m.e("ret_opt") == 1 else q["ev"]
        p = max(0, (ev - m.e(net) + (m.e(nol) * t / (1 + w) ** 3 if nol else 0) + m.ns.get("hold", 0)) / m.e(shares))
        m.tp[s] = max(0, p * (1 + m.ke) ** m.yrs("tp_date", basis=365.25) - m.e(less) * m.yrs("tp_date", basis=365.25))
        c = "CDE"[k]; m.ck(s + " 終值", q["tv"], m.row("Val", "^永續價值（", 0, c)[0]); m.ck(s + " 企業價值", ev, m.row("Val", "^企業價值（評價日）", 0, c)[0]); m.ck(s + " 每股", m.tp[s], m.row("Val", "^DCF 情境價值推到", 0, c)[0])


# ---------- 6 模型商：Val 頁一情境一區塊，自身虧損可抵以後年度 ----------
def lab_co(m, i):
    V = lambda rx, k=0: m.row("Val", rx, k, "C")[0]; g = V("^永續成長率 g"); ke = V("^無風險利率") + V("^採用 β|^β（") * V("^股權風險溢酬"); m.ke = ke
    E, D = V("^現價（美元|^現價（人民幣|^現價＝") * V("^評價股數"), V("^負債 D"); w = (E * ke + D * V("^稅後債務成本")) / (E + D) + i["adj"](m); m.ck("WACC", w, V("^WACC"))
    t = i["tax"](m); wc = i["wc"](m); half = V("^評價日至 2026"); r = V("^RONIC"); nx = i.get("nol_inf", 0)
    m.ck("RONIC", w + i["rsp"](m), r)
    for k, s in enumerate("ABC"):
        R = lambda rx, c="C:J": m.row("Val", rx, k, c); rv, eb = R("^營收(淨額)?$"), R("^EBIT（(現金口徑；|含股權報酬費用)"); gr = R("^營收(淨額)?年增率", "D:J"); mg = R("^EBIT 利益率")
        for j in (5, 6, 7): m.ck(f"{s} 延伸期營收", rv[j - 1] * (1 + gr[j - 1]), rv[j]); m.ck(f"{s} 延伸期 EBIT", rv[j] * mg[j], eb[j]); m.ck(f"{s} 延伸期年增率", gr[3] + (i["g_end"](m) - gr[3]) * (j - 4) / 3, gr[j - 1])
        nol = 0; no = []
        for x in eb:
            tx = t * max(0, x - nol); no.append(x - tx); nol += max(0, -x) - min(nol, max(0, x))
        f = addup((1, no), (-1, R("^− .*資本支出")), (-1, R("^− 營運資金增加")), *([(-1, R("^− 已承諾併購"))] if i.get("ma") else []))
        ys = [half / 2] + [half + j + .5 for j in range(6)]
        pv = sum(a / (1 + w) ** y for a, y in zip(f[:7], ys)); tv = nopat(eb[7], t) * (1 - g / r) / (w - g); ev = pv + tv / (1 + w) ** (half + 6)
        net = V("^淨現金"); sh = V("^評價股數"); p = max(net / sh, (ev + net) / sh); m.tp[s] = p * (1 + ke) ** i["t"](m)
        c = "CDE"[k]; m.ck(s + " 終值", tv, m.row("Val", "^終值（2032", 0, c)[0]); m.ck(s + " 企業價值", ev, m.row("Val", "^企業價值 EV", 0, c)[0]); m.tp[s] *= i.get("fx", lambda m: 1)(m); m.ck(s + " 每股", m.tp[s], m.row("Val", "^DCF 每股價值（目標時點(）|；港元)", 0, c)[0])


# ---------- 7 Alphabet、Meta、SpaceX：Val 頁一情境一區塊（自用 AI 兩種讀法） ----------
def mega(m, D, kdt, bridge, shares, cols="F,H:M", tv_tax=None, last=None, parts=(), shadow="^自用 AI 影子效益", lessps="0", net=None):
    w = capm(m, "px_val*sh_out", D, f"kd*(1-{kdt})"); g = m.e("g_tv"); r = w + m.e("ronic_sp"); m.ck("WACC", w, m.ns["wacc"]); m.ck("RONIC", r, m.ns["ronic"]); rd = m.e("internal_ai_reading")
    ys = [.125] + [.75 + i for i in range(6)]; tt = m.e(tv_tax or "tax"); t = m.e("tax")
    for k, s in enumerate("ABC"):
        m.k = k; R = lambda rx, c=cols: m.row("Val", rx, k, c); eb = R("^營業利益（財報口徑"); sb = [m.e("sbc_add") * x for x in m.row("PL", "^股權報酬|^股票薪酬|^股份報酬", k, cols)] if m.e("sbc_add") else [0] * len(eb)
        f = addup((1, [nopat(a + b, t) for a, b in zip(eb, sb)]), *[(z, R(rx)) for z, rx in parts]); shd = R(shadow)
        nl = nopat(eb[-1] + sb[-1], tt) if last is None else last(m, R, eb[-1] + sb[-1], t); sl = shd[-1] / (1 - t) * (1 - tt)
        q = value(m, s, f, ys, 6.25, nl, w, g, r, 0, 1); u = value(m, s, shd, ys, 6.25, sl, w, g, r, 0, 1)
        ev = q["ev"] + (u["ev"] if rd == 2 else 0); c = "BCD"[k]; m.ck(s + " 終值", q["tv"], m.row("Val", "^終值（FY2032", 0, c)[0]); m.ck(s + " 企業價值", ev, m.row("Val", "^企業價值 EV（主值", 0, c)[0])
        m.tp[s] = max(0, (ev + bridge(m)) / shares(m, k) * (1 + m.ke) ** m.e("t_tgt") - m.e(lessps)); m.ck(s + " 每股", m.tp[s], m.row("Val", "^DCF 情境價值推到", 0, c)[0])


# ---------- 8 單獨口徑：Microsoft、Amazon、AppLovin、上銀 ----------
def microsoft(m):
    w = capm(m, "px*sh_val", "debt_val+fl_val", "kd*(1-tax_w)"); g = m.e("g_tv"); t = m.e("tax_f"); off = m.e("v_off"); m.ck("WACC", w, m.ns["wacc"]); C = "F:K"
    for k, s in enumerate("ABC"):
        H = f"^(Val｜)?情境 {s}（.*(評價|DCF)"
        P = lambda rx: m.row("PL", rx, k, C); F = lambda rx: m.row("CF", rx, k, C)
        eb = P("^合併營業利益（財報"); sh = P("^自用 AI 影子效益"); q1 = m.d["Q"]; cut = m.row("Val", "^減：評價日前", 0, "F", H)[0]
        # 首年：營業現金流口徑含第一季實績，扣掉實績後只剩第二至第四季；業外收支是融資與投資損益，不進無槓桿現金流
        cfo, oie = F("^營業現金流$"), P("^業外收支"); oi1 = next(r[8] for r in q1 if isinstance(r[0], str) and r[0].startswith("業外收支"))
        f = addup((1, cfo), (-1, F("^股票薪酬")), (-1, F("^資本支出合計")), (1 - t, sh)); f[0] -= sh[0] * (1 - t) * off + cut
        f = [a - (o - (oi1 if i == 0 else 0)) * (1 - t) for i, (a, o) in enumerate(zip(f, oie))]
        ys = [(1 - off) / 2] + [i + .5 - off for i in range(1, 6)]
        q = value(m, s, f, ys, 6 - off, nopat(eb[-1] + sh[-1], t), w, g, w + m.e("ronic_prem"), m.e("cash_val-rst_sti-debt_val-fl_val+oai_v+inv_oth"), m.e("shd_val"), push=m.e("t_roll"), less=m.row("Val", "^評價日到目標價時點已付的每股股利", 0, "C", H)[0])
        m.tp[s] = q["ps"]; m.ck(s + " 終值", q["tv"], m.row("Val", "^永續價值（FY2032", 0, "C", H)[0]); m.ck(s + " 企業價值", q["ev"], m.row("Val", "^DCF 企業價值", 0, "C", H)[0]); m.ck(s + " 每股", q["ps"], m.row("Val", "^DCF 每股價值推到", 0, "C", H)[0])


def amazon(m):
    w = capm(m, "px_val*sh_out", "debt_q3+fin_debt", "kd*(1-tax)"); g = m.e("tg"); t = m.e("tax"); m.ck("WACC", w, m.ns["wacc"]); m.ck("RONIC", w, m.ns["ronic"]); C = "H:M"
    for k, s in enumerate("ABC"):
        H = f"^(Val｜)?情境 {s}（.*(評價|DCF)"
        F = lambda rx: m.row("CF", rx, k, C); V = lambda rx: m.row("Val", rx, 0, C, H); no = [nopat(x, t) for x in m.row("PL", "^營業利益（評價口徑", k, C)]
        f = addup((1, no), (1, m.row("PL", "^分部折舊攤銷合計", k, C)), (-1, V("^− 資本支出")), (-1, V("^− 新增融資租賃資產")), (1, V("^＋其他營運項目")))
        q = value(m, s, f, [i + .5 for i in range(6)], 6, no[-1], w, g, w, m.e("ant_v+oai_val*oai_sh*(1-liq_disc)+inv_oth") - m.row("Val", "^− 淨負債", 0, "C", H)[0], m.e("sh_out+sh_awd"), push=m.e("tp_yf"), less=m.e("dps*tp_yf"))
        m.tp[s] = q["ps"]; m.ck(s + " 終值", q["tv"], m.row("Val", "^永續價值（2032", 0, "C", H)[0]); m.ck(s + " 企業價值", q["ev"], m.row("Val", "^企業價值（EV", 0, "C", H)[0]); m.ck(s + " 每股", q["ps"], m.row("Val", "^DCF 情境價值推到", 0, "C", H)[0])


def applovin(m):
    sh = m.e("sh_out+rsu_unv*dil_inc+opt_n*max(0,1-opt_k/px)"); m.ns["_sh"] = sh; w = capm(m, "px*_sh", "debt_0+fin_lease", "kd*(1-tax)"); g = m.e("g_tv"); t = m.e("tax"); m.ck("WACC", w, m.ns["wacc"]); t0 = .25
    for s, k in (("B", 0), ("A", 1), ("C", 2)):
        R = lambda rx, j=k: m.row("CF", rx, j, "N,G:L"); no = [nopat(x, t) for x in R("^營業利益（EBIT")]
        f = addup((1, no), (1, R("^＋折舊攤銷與註銷", 2 * k + 1)), (m.e("sbc_add") * (1 - t), R("^＋股票薪酬", 2 * k)), (-1, R("^−資本支出", 2 * k + 1)), (-1, R("^−營運資金增加", 2 * k + 1)))
        q = value(m, s, f, [t0 / 2] + [t0 + i + .5 for i in range(6)], t0 + 6, no[-1], w, g, w + m.e("ronic_sp"), m.e("cash_0-debt_0-fin_lease-legal_oth+eq_inv+ma_adj"), sh, push=m.yrs("tp_date"), lastf=f[-1])
        c = "BCD"["ABC".index(s)]; m.tp[s] = q["ps"]; m.ck(s + " 終值", q["tv"], m.row("Val", "^永續價值（FY2032 年底）", 0, c)[0]); m.ck(s + " 企業價值", q["ev"], m.row("Val", "^企業價值 EV$", 0, c)[0]); m.ck(s + " 每股", q["ps"], m.row("Val", "^DCF 每股價值（推到", 0, c)[0])


def hiwin(m):
    w = capm(m, "px*sh_v", "debt_v+lease_v", "kd*(1-tax_w)", "rf+beta*(erp+crp)"); g = min(m.e("g_cap"), m.e("rf")); m.ck("WACC", w, m.ns["wacc"]); t = m.e("tax_r")
    for s, k in (("B", 0), ("A", 1), ("C", 2)):
        R = lambda rx: m.row("PL", rx, k, "E:J"); no = [nopat(x, t) for x in R("^營業利益（分部")]
        f = addup((1, no), (1, R("^折舊攤銷")), (-1, R("^資本支出")), (-1, R("^營運資金增加")))
        c = "CDE"["ABC".index(s)]; stub = m.row("Val", "^＋Stub", 0, c)[0]
        q = value(m, s, f, [i + .5 for i in range(6)], 6, no[-1], w, g, w + m.e("ronic_sp"), m.e("cash_v-debt_v-lease_v+inv_v*inv_k-mi_v") + stub, m.e("sh_v"), push=m.e("t_tgt"), less=m.e("dps_tgt"))
        m.tp[s] = max(0, q["ps"]); m.ck(s + " 終值", q["tv"], m.row("Val", "^終值（FY2032", 0, c)[0]); m.ck(s + " 企業價值", q["ev"], m.row("Val", "^企業價值 EV$", 0, c)[0]); m.ck(s + " 每股", m.tp[s], m.row("Val", "^DCF 情境價值推到", 0, c)[0])


# ---------- 口徑表 ----------
FY = lambda y, a=12, b=31: (y, a, b)
JP = dict(cols="H:L", half="^FY2027 下半期")
NEO = dict(D="debt_q3+finl_q3", tax="tax_lt", src="Thesis", eb="^營業利益（GAAP", da="^折舊攤銷", cx=("Thesis", "^資本支出合計"), cols="D,F:K", ccols="D:J", years=[.125] + [i + .75 for i in range(6)], T=6.25, nol="nol0")
steady = lambda cloud_only, k=1000: lambda m, R: R("Thesis", "^調整後 EBITDA（", "K")[0] - R("Thesis", "^股票薪酬", "K")[0] - R("Thesis", "^在役 MW（期末", "K")[0] * m.e("cx_vr200/life_ai+own_share*fac_cx/fac_life") / k - (R("Thesis", "^託管資本支出", "K")[0] if cloud_only else 0)


def orcl_h1(m, x):
    q = lambda rx: sum(next(r[j] for r in m.d["Q"] if isinstance(r[0], str) and re.search(rx, r[0])) for j in (7, 8))
    x[0][0] -= q("^營業利益"); x[1][0] -= q("^折舊"); x[2][0] -= m.e("capex_h1")


def orcl_last(m, R): return R("PL", "^營業利益（GAAP", "I")[0] + R("Thesis", "^AI 折舊（進", "J")[0] - R("Thesis", "^已連網 AI MW-IT", "J")[0] * m.e("cx_vr200/life_ai") / 1000


INP = lambda *k: lambda m: m.ns[k[0]]
IN = lambda r: lambda m: m.d["Inputs"][r - 1][3]
fx = lambda m: 1 / m.row("Val", "^港元 → ", 0, "C")[0]   # 模型列是「每 1 港元換多少報告幣別」
SPEC = {
    "adobe": (soft, dict(end="fy_end", bridge="cash_0-debt_0")),
    "adp": (soft, dict(end=FY(2027, 6, 30), bridge="cash_0-acq_cash+strat_inv-debt_0", less="div_int")),
    "atlassian": (soft, dict(end=FY(2027, 6, 30), bridge="cash_0+strat_inv-debt_0-lease_op", cols="F:P", ext=True, first="h_cfo_q127-h_ppe_q127-(1-sbc_ab)*h_sbc_q127-(h_iinc_q127-h_iexp_q127)*(1-tax)")),
    "autodesk": (soft, dict(end=FY(2027, 1), bridge="cash_0-acq_cash+strat_inv-debt_0")),
    "crowdstrike": (soft, dict(end=FY(2027, 1), bridge="cash_0+inv_st-debt_0-ev_delta", cols="F:P", E="px*sh_dil", kd="kd*(1-tax)", sh="sh_dil", v="E", first="ytd_fcf_co-(1-sbc_ab)*ytd_sbc")),
    "hubspot": (soft, dict(end=FY(2026), bridge="cash_0+inv_st-debt_0", kd="0")),
    "servicenow": (soft, dict(end=FY(2026), bridge="cash_0+strat_inv-debt_0")),
    "veeva": (soft, dict(end=FY(2027, 1), bridge="cash_0-acq_cash+strat_inv-debt_0")),
    "workday": (soft, dict(end=FY(2027, 1), bridge="cash_0-acq_cash+strat_inv-debt_0")),
    "nexon": (japan, dict(end=FY(2026), half="^FY2026 Q4 ", cols="G:L", bridge="cash_0+inv_v-fin_lease-debt_0-mi_0-div_pay", shares="sh_dil", prior="q4p_rev/1000", less="dps_tgt")),
    "bandainamco": (japan, dict(end=FY(2027, 3), bridge="cash_0+sec_0-fin_lease-debt_0-mi_0-div_pay", shares="sh_now", prior="h_rev26-h1_rev_py", **JP)),
    "capcom": (japan, dict(end=FY(2027, 3), bridge="cash_0+sec_0-fin_lease-debt_0-mi_0-div_pay", shares="sh_now", prior="h_rev26-h1_rev_py", half_wc="^FY2027 下半期仕掛品增加", **JP)),
    "nintendo": (japan, dict(end=FY(2027, 3), bridge="cash_0+sec_0+inv_v-fin_lease-debt_0-mi_0-div_pay", shares="sh_now", wc="^營運資金增加", half_wc="^FY2027 下半期營運資金增加", **JP)),
    "trendmicro": (japan, dict(end=FY(2026), half="", cols="G:L", bridge="cash_0+inv_v-fin_lease-pens-nci", shares="sh_now", less="dps_tgt", da="dan-cx_r", prorate=True, floor=False, clip=False)),
    "cloudflare": (security, dict(E="px*(sh_out+rsu)", D="debt_p", kd="(rf+kd_sp)*(1-tax_T)", bridge="cash_0-debt_p", shares="sh_out+rsu+psu+(opt_n+opt_perf)*max(0,1-opt_k/px)", flows=fl_net, years=lambda m, n: [.125] + [i + .75 for i in range(n - 1)], T=lambda m, n: n - 1 + .25, fl=True)),
    "fortinet": (security, dict(E="px*(sh_out+rsu)", D="debt", kd="kd*(1-tax)", bridge="cash_0-debt", shares="sh_out+rsu+opt_n*max(0,1-opt_k/px)+psu*psu_in", flows=fl_basic(stub="^FCFF（無槓桿"), years=lambda m, n: [m.yrs(FY(2026)) / 2] + [m.yrs(FY(2026)) + i + .5 for i in range(n - 1)], T=lambda m, n: m.yrs(FY(2032)))),
    "paloalto": (security, dict(E="px*(sh_out+rsu)", D="conv", kd="kd*(1-tax)", bridge="cash_0-conv-earnout-litacc+capcall", shares="sh_out+rsu+psu*psu_in", flows=fl_basic(sub="^評價日前已實現 FCFF"), years=lambda m, n: [m.yrs(FY(2027, 7)) / 2] + [m.yrs(FY(2027, 7)) + i + .5 for i in range(n - 1)], T=lambda m, n: m.yrs(FY(2027, 7)) + n - 1)),
    "zscaler": (security, dict(E="px*(sh_out+rsu)", D="conv", kd="kd*(1-tax)", bridge="cash_0-conv", shares="sh_out+rsu+psu*psu_in+opt*max(0,1-opt_k/px)", flows=fl_ext, years=lambda m, n: [i + .5 for i in range(n)], T=lambda m, n: n, fl=True)),
    "nec": (asia_it, dict(E="px*sh_out/1000", D="debt_0-lease_x", bridge="cash_0+eq_inv-(debt_0-lease_x)-div_acc-mi_0", shares="sh_out+dil_sh", cols="G,I:M", end=FY(2027, 3), less=lambda m, k: m.e("dps_27g-dps_int") + m.row("PL", "每股股利（配息率", 1, "I")[0] / 2, lease=True)),
    "nri": (asia_it, dict(E="px*sh_out/1000", D="debt_0+lease_v", bridge="cash_0+ofanc_k*nonop_inv+ofa_k*_ofa-debt_0-lease_v-mi_0", shares="sh_out", cols="G,I:M", end=FY(2027, 3), less="dps_tgt")),
    "samsungsds": (asia_it, dict(E="px*(sh_out+cv_mkt*cb_sh)/1000", D="(0 if cv_mkt==1 else cb_face)+lease_v", bridge="cash_0+sti_k*sti_0+lti_k*lti_0+prop_inv-pledge-lease_v-mi_0", shares="sh_out", cols="G,I:N", end=FY(2026), less=lambda m, k: m.row("PL", "^每股股利|^每股現金股利", 0, "H")[0], lease=True, minus=("^−評價日前已實現",))),
    "coreweave": (cloud, dict(net="debt_q3+finl_q3-cash_pf-inv_q3", shares="sh_pf+rsu_net", E="px*(sh_pf+rsu_net)", last=steady(False), alt=lambda m, k: m.row("Runoff", "^企業價值：停止汰換", k, "C")[0], **NEO)),
    "nebius": (cloud, dict(net="debt_q3+finl_q3+dlike_q3-cash_q3", shares="sh_out+rsu_net", E="px*(sh_out+rsu_net)", last=steady(False), **NEO)),
    "whitefiber": (cloud, dict(net="debt_q3+finl_q3-cash_q3", shares="sh_out+rsu_net", E="px*(sh_out+rsu_net)", last=steady(True, 1), **NEO)),
    "oracle": (cloud, dict(E="px*(sh_out+ex_pf*ex_sh)", D="debt_q2+ex_pf*ex_nt_par+finlease_q1", net="debt_q2+finlease_q1+nci_q1-cash_q2-inv_nm+ex_pf*(ex_nt_par-ex_eq_net-ex_nt_net)", shares="sh_out+ex_pf*ex_sh+opt_dil+mcps_sh", tax="etr", src="PL", eb="^營業利益（GAAP", da="^折舊與攤銷", cx=("CF", "^資本支出合計"), cols="D:I", ccols="D:I", years=[.25, 1, 2, 3, 4, 5], T=5.5, last=orcl_last, less="dps_q*4", h1=orcl_h1)),
    "anthropic": (lab_co, dict(i=dict(tax=INP("INP_245"), adj=INP("INP_254"), wc=INP("INP_248"), rsp=INP("INP_253"), g_end=INP("INP_249"), t=INP("INP_263")))),
    "minimax": (lab_co, dict(i=dict(tax=IN(43), adj=IN(44), wc=IN(52), rsp=IN(46), g_end=IN(49), t=IN(48), ma=1, fx=fx))),
    "zhipu": (lab_co, dict(i=dict(tax=INP("INP_146"), adj=INP("INP_147"), wc=INP("INP_155"), rsp=INP("INP_149"), g_end=INP("INP_152"), t=INP("INP_151"), ma=1, fx=fx))),
    "alphabet": (mega, dict(D="debt_0+fin_lease", kdt="tax_w", parts=((1, "^＋折舊"), (-1, "^− 資本支出"), (1, "^＋營運資金"), (-1, "^− Other Bets 自由現金流")), lessps="dps_tgt", shares=lambda m, k: m.row("PL", "^期末稀釋股數", k, "E")[0] + m.e("conv_sh"),
        last=lambda m, R, e, t: nopat(e, t) - m.row("PL", "^Other Bets 營業利益", m.k, "M")[0] * (1 - t),
        bridge=lambda m: m.e("cash_0-debt_0-fin_lease+(ant_sh*ant_px+spacex*spx_px/spx_px0)*(1-hold_hc)-ant_pp+oth_eq+eqm_oth-fines+ob_val") - prefs(m))),
    "meta": (mega, dict(D="debt_0+fin_lease", kdt="tax", parts=((1, "^＋折舊"), (-1, "^− 資本支出"), (1, "^＋營運資金"), (1, "^＋協議付款")), lessps="dps_tgt", shares=lambda m, k: (m.e("sh_out+dil_base") if m.e("dil_inc") == 1 else m.row("PL", "^稀釋", k, "E")[0]) + m.e("fwd_sh*fwd_on+conv_sh"),
        last=lambda m, R, e, t: nopat(e, t) - R("^終值調整")[-1] * (1 - t),
        bridge=lambda m: m.e("cash_0+esc_in-debt_0-fin_lease+inv_nm+mcps-max(0,legal_oth-ag_acc_x)-contg") + m.e("fwd_cash*fwd_on") / (1 + m.ke) ** .75 - m.e("ag_rest") * sum((1 + m.ns["wacc"]) ** -(i + .75) for i in range(6, 10)) - prefs(m))),
    "spacex": (mega, dict(D="debt_0+fin_lease", kdt="tax_w", tv_tax="tax_tv", parts=((1, "^＋折舊"), (-1, "^− 投資"), (1, "^＋營運資金")), shares=lambda m, k: m.e("sh_out") + (m.e("dil_perf+dil_opt+dil_rsu+dil_echo") if m.e("dil_x") else m.e("dil_inc*dil_base")), bridge=lambda m: m.e("cash_0-debt_0-fin_lease+btc+inv_nop-legal"))),
    "microsoft": (microsoft, {}), "amazon": (amazon, {}), "applovin": (applovin, {}), "hiwin": (hiwin, {}),
}


def prefs(m): return m.e("pref_2H") / (1 + m.ke) ** .125 + sum(m.e(f"pref_{y}") / (1 + m.ke) ** (y - 27 + .75) for y in (27, 28, 29))


def run(key, d, n):
    """回傳（不符清單, DCF 目標價〔三情境加權〕）；不在口徑表的模型回傳 None。"""
    if key not in SPEC: return None
    m = M(d, n); m.key = key; m.tp = {}; f, kw = SPEC[key]
    if key == "nri": m.ns["_ofa"] = d["Hist"][61][8]
    try: f(m, **kw)
    except Exception as e: m.out.append(("另算失敗，列名、欄位或口徑可能改過", type(e).__name__ + "：" + str(e)[:80], None, None))
    W = next(([n[a + s][2] for s in "ABC"] for a in ("tp_w", "w_", "w") if all(a + s in n and num(n[a + s][2]) for s in "ABC")), None)
    if W is None and "Inputs" in d:   # 模型商：權重在 Inputs 頁，靠列名找
        q = [next((x for r in d["Inputs"] for l in [" ".join(str(y) for y in r[:4])] if re.search(f"情境 ?{s} ?權重|情境權重 ?{s}", l) for x in r if num(x)), None) for s in "ABC"]
        W = q if None not in q else None
    if W is None or len(m.tp) < 3: m.out.append(("讀不到情境權重或三情境價值", None, None, None)); return m.out, None
    return m.out, sum(a * m.tp[s] for a, s in zip(W, "ABC"))
