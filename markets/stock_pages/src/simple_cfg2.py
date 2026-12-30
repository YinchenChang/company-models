"""2026-12-19 起新增的個股設定（simple.py 會 CFG.update(CFG2)）。
why 裡會隨股價或模型改版而變的數字不寫死：用 _T(代號, 函式) 包起來，到 simple.py 產生重點觀察時才由模型讀出（m.N／m.summ 會登錄來源格）。
relabel=_hook(代號) 只用來在 simple.py 建好讀取器時把它記下來（回傳空的改名表，不改任何標籤）。"""
from stocklib import fmt, pct, spct, rating, reg, WB, judge
import re
import v01
from hwfam import M, tcard, table, card, sec

_M = {}


def _hook(k):
    def f(m):
        _M[k] = m
        return ()
    return f


_NEG = re.compile(r"(?<![\w.\-−/])-(?=\d)")


def neg_txt(h):
    """HTML 文字節點裡的 ASCII 負號換成「−」（核對 Q 的 S7）：不動標籤與屬性、style、script；日期（2026-12-18）、代號（NC-1）前面是字元，不換。"""
    parts = re.split(r"(<style.*?</style>|<script.*?</script>|<[^>]+>)", h, flags=re.S)
    return "".join(x if x.startswith("<") else _NEG.sub("−", x) for x in parts)


def _negfix(k):
    """同 _hook，另把 simple.py 交給 m.finish 的橫幅、方塊、重點觀察與內文的負號換成「−」（simple.py 的 fmt 用 ASCII「-」）。"""
    def f(m):
        _M[k] = m
        fin = m.finish
        def finish(title, sub, banner, tiles, obs, body, argv):
            fx = lambda v: neg_txt(v) if isinstance(v, str) else v
            return fin(title, sub, fx(banner), [tuple(fx(x) for x in t) for t in tiles], [fx(x) for x in obs], fx(body), argv)
        m.finish = finish
        return ()
    return f


class _T:
    """延後產生的文字：simple.py 用 f-string 代入時才呼叫 fn(m)。"""
    def __init__(self, k, fn):
        self.k, self.fn = k, fn

    def __format__(self, spec):
        return self.fn(_M[self.k])

    __str__ = lambda self: self.__format__("")


def _B(m, lab, sc="B", cols="CDEFG"):
    """PL 上方摘要列（FY2025..FY2029 → 索引 0..4；cols 從 D 起時前面補 None）。"""
    return [None] * (ord(cols[0]) - ord("C")) + m.summ("重點觀察", sc, lab, cols)


def _case(m, key):
    """圖 1b 讀法裡名稱含 key 的一項：（目標價, 上檔, 評等）。"""
    for nm, v in m.cases:
        if key in nm:
            u = m.U(v)
            return v, u, rating(u)
    raise KeyError(key)


def _cs(m, key, un="元"):
    v, u, r = _case(m, key)
    return f"{fmt(v, m.pd)} {un}（{spct(u)}，{r}）"


_WK = ("情境權重", "DCF 在加權", "現金流折現權重", "DCF 權重")


def _top(m, un="元"):
    """圖 1b 讀法裡目標價最高的一項（不含模型目標價本身）：「名稱 目標價（上檔，評等）」；
    圖 3 的單項敏感度（含權重類）若有更高的一項，接著寫出（目標價＝加權目標價 ×（1＋變動），登錄為本頁計算）。"""
    nm, v = max(m.cases[1:], key=lambda t: t[1])
    u = m.U(v)
    t = f"圖 1b 讀法裡最有利的是{nm.replace('營運單項：', '')}，也只有 {fmt(v, m.pd)} {un}（{spct(u)}，{rating(u)}）"
    c3 = [(n, k, x) for n, lo, hi in getattr(m, "tv", []) for k, x in ((1, lo), (2, hi)) if x is not None and not n.startswith("量：")]
    if c3:
        n, k, x = max(c3, key=lambda q: q[2])
        v3 = m.calc("重點觀察", f"圖 3 最有利一項（{n} {'低案' if k == 1 else '高案'}）的目標價", m.tp * (1 + x), f"{m.tp_cell} ×（1＋Sens 該列{'低案' if k == 1 else '高案'}）")
        if v3 > v:
            u3 = m.U(v3); r3 = rating(u3)
            t += (f"；圖 3 {'權重類' if n.startswith(_WK) else '單項'}「{n}」{'低案' if k == 1 else '高案'}較高，{fmt(v3, m.pd)} {un}（{spct(u3)}，"
                  + (f"仍是{r3}）" if r3 == m.rate else f"會變成{r3}）"))
    return t


def _ntm(m, fy):
    """模型 FY 每股盈餘與同業共識未來 12 個月的期間差（文字；fy＝FY2027 的實際月份範圍，日曆年）。"""
    return f"（同業是共識未來 12 個月，FY2027 是 {fy}）"


def _pe(m, i=2, lab="EPS"):
    """現價 ÷ 基準情境某年每股盈餘（本頁計算）。"""
    e = _B(m, lab)[i]
    return m.calc("重點觀察", f"現價 ÷ 基準情境 FY{m.sy0 + i} 每股盈餘", m.px / e, f"{m.px_cell} ÷ PL 摘要 EPS")


def _in(m, key, col="E"):
    """In 頁鍵值（A 欄＝鍵）。"""
    return m.N("重點觀察", f"輸入 {key}", "In", f"{col}{m.r('In', key, exact=True)}")


class LiteM(M):
    """Lumentum：PL 上方摘要的 AI 拆分從 FY2027 才有值；元件、系統營收（FY2025 起有值）在各情境推導區塊，改由推導區塊讀。"""
    BLK = ("元件營收（Components）", "系統營收（Systems）")

    def summ(self, fig, scen, label, cols="CDEFG"):
        if label in self.BLK:
            return self.blk(fig, scen, label, cols)
        return super().summ(fig, scen, label, cols)


v01.LiteM = LiteM   # simple.py 以 v01="LiteM" 取用（getattr(v01, 名稱)）


def _other_px(m, key, glob_, fig="重點觀察"):
    """讀另一本模型的現價（In 頁 px 列 E 欄），登錄來源為該檔與儲存格。"""
    w = WB(m.P + "_" + key, glob_)
    m.foot_src = tuple(getattr(m, "foot_src", ())) + (w.rel,)
    row = next(int(re.match(r"A(\d+)$", c).group(1)) for (sh, c), v in w.cells.items() if sh == "In" and v == "px" and re.match(r"A\d+$", c))
    return reg(m.P, fig, f"{key} 現價", w.cells[("In", f"E{row}")], f"{w.rel} In!E{row}")


_G = ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設。")


def _hookr(k, reps):
    """同 _hook，另在輸出前把通用版面寫死、但這一檔答得出原因的句子換成具體說法（reps：[(原句, 新句)]；原句沒出現就不換）。"""
    def f(m):
        _M[k] = m
        fin = m.finish
        def finish(title, sub, banner, tiles, obs, body, argv):
            for a, b in reps:
                body = body.replace(a, b)
            return fin(title, sub, banner, tiles, obs, body, argv)
        m.finish = finish
        return ()
    return f


def _two(m, un="元"):
    """兩種估值方法一不一致：只看現金流折現、只看同業比較、加權但不做歷史倍數調整，各是什麼評等。"""
    raw = m.calc("重點觀察", "加權目標價（同業比較不做歷史倍數調整）", (m.tp_dcf + m.tp_craw) / 2, "（DCF 目標價＋未調整的 Comparable 目標價）÷ 2")
    ud, uc, ur = m.U(m.tp_dcf), m.U(m.tp_cadj), m.U(raw)
    same = rating(ud) == rating(uc)
    return (f"<b>兩種估值方法{'一致' if same else '不一致'}：</b>只看現金流折現是 {fmt(m.tp_dcf, m.pd)} {un}（{spct(ud)}，{rating(ud)}），只看同業比較是 {fmt(m.tp_cadj, m.pd)} {un}（{spct(uc)}，{rating(uc)}）；"
            f"各半加權但不做歷史倍數調整是 {fmt(raw, m.pd)} {un}（{spct(ur)}，{rating(ur)}）。")


def _tvc(m, key, side, un="元"):
    """圖 3 單項敏感度（整本重算）某一項的目標價、上檔與評等。"""
    n, lo, hi = next(t for t in m.tv if key in t[0])
    x = lo if side == "lo" else hi
    v = m.calc("重點觀察", f"{n}（{'低案' if side == 'lo' else '高案'}）的目標價", m.tp * (1 + x), f"{m.tp_cell} ×（1＋Sens 該列）")
    return f"{fmt(v, m.pd)} {un}（{spct(m.U(v))}，{rating(m.U(v))}）"


def _pk_two(m, un="元"):
    """世芯、京元電、Amkor 用：兩種估值方法一不一致（只看現金流折現、只看同業比較、不做歷史倍數調整）。"""
    raw = m.calc("重點觀察", "加權目標價（同業比較不做歷史倍數調整）", m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.tp_craw, "Val 權重 × 兩法（同業用未調整值）")
    f = lambda v: f"{fmt(v, m.pd)} {un}（{spct(m.U(v))}，{rating(m.U(v))}）"
    same = rating(m.U(m.tp_dcf)) == rating(m.U(m.tp_cadj))
    return f"<b>兩種估值方法{'一致' if same else '不一致'}：</b>只看現金流折現是 {f(m.tp_dcf)}，只看同業比較是 {f(m.tp_cadj)}；各半加權但不做歷史倍數調整是 {f(raw)}。"


def _pk_rd(m):
    """Sens 頁末「合理讀法並列」表（kyec/readings.py 的整本重算快照）：[(讀法, 目標價)]；第一列是模型採用值，必須和現行目標價相同。"""
    if not hasattr(m, "_pkrd"):
        r = m.r("Sens", "合理讀法並列") + 2; o = []
        while m.raw("Sens", f"A{r}"):
            o.append((m.raw("Sens", f"A{r}"), m.N("表2b", f"讀法 {len(o)} 的目標價", "Sens", f"B{r}"))); r += 1
        judge(abs(o[0][1] / m.tp - 1) < 5e-4, f"表 2b 合理讀法快照過期，重跑 kyec/readings.py：第一列 {o[0][1]:.2f}、現行目標價 {m.tp:.2f}")
        m._pkrd = o
    return m._pkrd


def _pk_r(m, key, un="元"):
    v = next(t for n, t in _pk_rd(m) if key in n)
    return f"{fmt(v, m.pd)} {un}（{spct(m.U(v))}，{rating(m.U(v))}）"


def _pk_card(m, lead, ren=()):
    _nm = lambda n: next((b for a, b in ren if a in n), n)
    trs = [[_nm(n), fmt(v, m.pd), spct(m.U(v)), rating(m.U(v))] for n, v in _pk_rd(m)]
    cnt = {}
    for t in trs[1:]: cnt[t[3]] = cnt.get(t[3], 0) + 1
    return ("@before:t2", card("t2b", "表 2b", "換一種合理的讀法，評等會變嗎？", f"{len(trs) - 1} 種讀法" + (f"都是<b>{trs[1][3]}</b>" if len(cnt) == 1 else "裡，" + "、".join(f"{v} 種是<b>{k}</b>" for k, v in cnt.items())) + "。" + lead,
                               table(["讀法", f"目標價（{m.unit}）", "相對現價", "照評等規則"], trs), "第一列是模型採用的設定；其餘每列只換掉寫明的那一項，整本重算。", "Sens 頁末「合理讀法並列」表。"))


def _pk_hook(k, pre, reps=()):
    """頁首先放一段話（pre 可用 m 的數字），並把通用版面寫死的句子換成這一檔的說法。"""
    def f(m):
        _M[k] = m
        fin = m.finish
        def finish(title, sub, banner, tiles, obs, body, argv):
            for a, b in reps: body = body.replace(a, b)
            for bad in ("Siliconomics v0.2", "沒有跟著下修", "較早的前瞻", "還沒跟著調整"): assert bad not in body, (k, bad)
            banner = re.sub(r"現價(?:落在|比|高於|低於)[^。]*。|基準每股盈餘[^。]*。", "", banner)   # 頁首只留結論；這兩句在重點觀察
            return fin(title, sub, f"<p>{pre(m)}</p>" + banner, tiles, obs, body, argv)
        m.finish = finish
        return ()
    return f


def _pk_repl(m, src):
    """三檔共用：同業倍數口徑、上游現況、對照資料日期。src＝哪幾家是財報前舊值。"""
    J = "\u2060"
    return [("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", f"（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；{src}）"), ("（用較早的前瞻每股盈餘按股價變動換算）", f"（{src}）"),
            ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", f"；同業倍數裡，{src}。預設：財報後的共識出來就更新。"),
            (f"Wattonomics v0.4.0 的新 GW 已出來，Siliconomics v0.23 已跟著下修 {J}2028 年與 {J}2029 年的基準（2026-12-16），本頁讀的是重建後的模型；兩層之間仍有差距", "兩層之間仍有差距")]


def _alchip(m):
    t = _B(m, "Trainium 量產"); e = _B(m, "EPS"); n = _B(m, "美系新客戶", cols="DEFG"); r = _B(m, "營收")
    g = m.calc("重點觀察", "2027 年營收年增（基準）", r[2] / r[1] - 1, "PL 摘要 營收 FY2027 ÷ FY2026 − 1")
    return (f"2027 年大幅成長已反映在現價，2028 年獲利會回落。</b>2027 年營收 {spct(g, 0)}（公司說「三位數成長」）：Trainium 量產 {fmt(t[1], 0)} → {fmt(t[2], 0)} 十億元，加上美系新客戶 {fmt(n[2], 0)} 十億元。"
            f"2028 年 Trainium 顆數與份額下修（假設），每股盈餘 {fmt(e[2], 0)} → {fmt(e[3], 0)} 元。" + _pk_two(m)
            + f"<b>另一種顆數讀法：</b>世芯只做客戶自研晶片，基準卻用含輝達的全體係數（2028 年 {fmt(_in(m, 'um28_B'), 2)}）；改用非輝達係數（0.95）是 {_pk_r(m, '非輝達平台的係數')}。"
            f"<b>新客戶：</b>不採 {_tvc(m, '美系新客戶', 'lo')}，全額採 {_tvc(m, '美系新客戶', 'hi')}。<b>")


def _opt09(m):
    """中際旭創、新易盛共用：讀 Val 0.9 節（只看 DCF、只看同業、近兩年係數…）與目前本益比，組成「兩種估值方法一不一致」的句子。"""
    g = lambda lab, col, nm: m.N("重點觀察", nm, "Val", f"{col}{m.r('Val', lab)}")
    s = lambda lab, nm: m.S("重點觀察", nm, "Val", f"D{m.r('Val', lab)}")
    R, D, C, X, T2, A5, HC = "現行規則：", "只看現金流折現", "只看同業比較（相對", "各半，但不做", "各半，係數改用近兩年", "各半，同業五家都納入", "各半，同業加回劍橋"
    o = dict(tm=g(R, "F", "目標本益比"), k=g(R, "E", "十年相對係數"), cur=g("現價 ÷ 共識未來 12 月 EPS", "B", "現價本益比（共識獲利）"), dn=g("買進線：", "F", "買進線的目標本益比"),
             rd=s(D, "只看現金流的評等"), rc=s(C, "只看同業的評等"), rx=s(X, "不做相對倍數調整的評等"), tx=g(X, "B", "不做相對倍數調整的目標價"), r2=s(T2, "近兩年係數的評等"), t2=g(T2, "B", "近兩年係數的目標價"), k2=g(T2, "E", "近兩年相對係數"),
             t5=g(A5, "B", "同業五家都納入的目標價"), r5=s(A5, "同業五家都納入的評等"), tc=g(HC, "B", "同業加回劍橋的目標價"), rcg=s(HC, "同業加回劍橋的評等"))
    e = _B(m, "EPS")
    o["own"] = m.calc("重點觀察", "現價本益比（本模型未來 12 個月獲利）", m.px / ((8 * e[1] + 357 * e[2]) / 365), "現價 ÷（8/365 × 2026 年＋357/365 × 2027 年基準每股盈餘）")
    o["pmin"] = m.calc("重點觀察", "買進線的同業中位數", o["dn"] / o["k"], "買進線的目標本益比 ÷ 十年相對係數")
    o["co"] = _opt_co(m)
    return o


def _opt_co(m):
    """份額不再讓出且第四季取高案（Sens 整本重算快照）的目標價、上檔、評等。"""
    n, lo, hi = next(t for t in m.tv if t[0].startswith(("份額不再讓出", "公司說法讀法")))
    v = m.calc("重點觀察", "份額不再讓出且第四季取高案的目標價", m.tp * (1 + hi), f"{m.tp_cell} ×（1＋Sens 該列）")
    return v, m.U(v), rating(m.U(v))


def _optwhy(m, un):
    o = _opt09(m)
    d = m.calc("重點觀察", "現金流折現相對現價", m.tp_dcf / m.px - 1, "現金流折現目標價 ÷ 現價 − 1")
    e = _B(m, "EPS"); judge(e[3] < e[2], f"「基準情境的獲利在 2027 年見頂」：2027 年 {e[2]:.2f}、2028 年 {e[3]:.2f}")
    dt = f"現金流折現是 {fmt(m.tp_dcf, 0)} {un}，比現價{'高' if d >= 0 else '低'} {pct(abs(d), 0)}；基準情境的獲利在 2027 年見頂。"
    pe = f"目標價假設本益比由 {fmt(o['own'], 1)} 倍（本模型獲利；用共識獲利是 {fmt(o['cur'], 1)} 倍）回到 {fmt(o['tm'], 1)} 倍（同業中位數 × 十年係數，假設）；"
    head = ("上檔來自本益比回升的假設，不是光模組的量。</b>" + dt + pe + f"低於 {fmt(o['dn'], 1)} 倍就是中立。" if m.rate == "買進" else
            "獲利見頂，本益比回升也只夠補到中立。</b>" + dt + pe + f"要到 {fmt(o['dn'], 1)} 倍才是買進。" + ("最近三季的營收看不出它在搶份額，所以份額和中際旭創設成一樣。" if m.P != "中際旭創" else ""))
    v, u, r = o["co"]
    return (head + f"<br><b>兩種估值方法不一致：</b>只看現金流是{o['rd']}，只看同業是{o['rc']}；各半但不做歷史倍數調整是 {fmt(o['tx'], 0)} {un}、{o['rx']}；係數改用近兩年平均是 {fmt(o['t2'], 0)} {un}、{o['r2']}。"
            f"<br><b>同業怎麼選也會動：</b>華工、劍橋的光通訊占比不到一半，不納入；五家都納入是 {fmt(o['t5'], 0)} {un}、{o['r5']}，只加回劍橋是 {fmt(o['tc'], 0)} {un}、{o['rcg']}。<b></b>")


def _optgate(m, un):
    """頁首第一句：在門檻上（跨檔裁定 16）。"""
    o = _opt09(m); v, u, r = o["co"]
    if m.rate == "買進":
        return (f"<b>在門檻上，「買進」和「中立」都站得住，不宜單獨作為方向依據。</b>模型給買進；但只看現金流折現、量換成較低讀數（見圖 1b）、或相對係數改用近兩年平均（{fmt(o['t2'], 0)} {un}），都是中立。")
    hq = next(t for t in m.tv if t[0].startswith("4Q26 營收季增"))[2]
    w = m.calc("重點觀察", "第四季補回第三季缺口的目標價", m.tp * (1 + hq), f"{m.tp_cell} ×（1＋Sens 該列高案）")
    need = m.calc("重點觀察", "到買進線的目標價變動", 1.25 * m.px / m.tp - 1, f"1.25 × {m.px_cell} ÷ {m.tp_cell} − 1")
    if need > 0.05 and r == "買進":   # 中際旭創 2026-12-26：離買進線不近，只有一種讀法到得了
        return (f"<b>中立，離買進還差 {pct(need, 1)}。</b>要假設份額不再讓出、而且第四季營收再季增 {pct(_in(m, 'q_g', 'F'), 0)}（和第三季一樣快），目標價才到 {fmt(v, 0)} {un}（{spct(u)}，買進）；"
                f"份額照樣讓出、只有第四季這麼快，是 {fmt(w, 0)} {un}（{spct(m.U(w))}，{rating(m.U(w))}）。兩種估值方法答案不同：只看現金流折現是 {fmt(m.tp_dcf, 0)}（{o['rd']}），只看同業比較是 {fmt(m.tp_cadj, 0)}（{o['rc']}）。")
    if rating(m.U(w)) == r == m.rate:   # 較樂觀的讀法也沒有換評等：不能說在門檻上
        hi, lo = m.px * 1.25, m.px * 0.75; dc = rating(m.U(m.tp_dcf))
        return (f"<b>{m.rate}，連較樂觀的讀法也到不了買進。</b>第三季少掉的營收若在第四季補回（季增 51%），目標價是 {fmt(w, 0)} {un}（{spct(m.U(w))}）；份額也不再讓出則是 {fmt(v, 0)} {un}（{spct(u)}）；買進要 {fmt(hi, 0)} {un}。"
                + (f"弱點在另一邊：只看現金流折現是 {fmt(m.tp_dcf, 0)} {un}，單獨看就是{dc}（放空線 {fmt(lo, 0)} {un}）。" if dc in ("放空", "強力放空") else ""))
    return (f"<b>在門檻上，「中立」和「買進」都站得住，不宜單獨作為方向依據。</b>模型給中立；第三季少掉的營收若在第四季補回（季增 51%），目標價是 {fmt(w, 0)} {un}（{spct(m.U(w))}，{rating(m.U(w))}），份額也不再讓出則是 {fmt(v, 0)} {un}（{r}）。")


OPT_REPL = (
    ("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；共識頁面是 12 月 15 日到 24 日，多數已含第三季財報）"),
    ("同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "同業倍數已改用最新收盤與未來 12 個月共識每股盈餘。預設：下次全面更新時重抓共識目標價。"),
    ("（用較早的前瞻每股盈餘按股價變動換算）", "（共識每股盈餘頁面：12 月 15 日到 24 日）"),
    ("5 家同業前瞻", "3 家同業前瞻"), ("（十年比值只用有足夠年數的 3 家同業）", ""),
    ("華工科技</td>", "華工科技（對照，不納入中位數）</td>"), ("劍橋科技</td>", "劍橋科技（對照，不納入中位數）</td>"),
    ("所以目標倍數打折。", "所以目標倍數打折。天孚和光迅的倍數幾乎一樣，較低的那一家就是中位數；第三家是業務最接近的競爭對手，倍數只有約 6 倍。所以天孚或光迅任一家變便宜，中位數就跟著往下；要兩家都變貴，中位數才會往上。"),
)
OPT_EVT = ("<b>政策事件（都未定案）：</b>美國限制中國新型號光模組的方案仍在推進，模型只放進保守情境（假設）；三個情境都套用的結果見圖 1b。"
           "美國出口管制法案預計 ⁠2027 年 1 月 1 日成為法律；條文管的是 AI 晶片與晶片設備，沒有提到光模組，模型不計入。")


def _opthook(k, extra="", un="元"):
    """同 _hook，另在頁首橫幅之前加一塊「在門檻上」與政策事件（做法同智邦）。"""
    def f(m):
        _M[k] = m
        fin = m.finish
        def finish(title, sub, banner, tiles, obs, body, argv):
            g_ = _optgate(m, un)
            gate = f'<div class="lead"><h3>先看這件事{"：在門檻上" if "在門檻上" in g_ else ""}</h3><p>{m.yfix(g_)}</p><p>{extra}{OPT_EVT}</p></div>'   # 數字先登錄，產頁後才插到頁首
            fin(title, sub, banner, tiles, obs, body, argv)
            t = open(argv[1], encoding="utf-8").read(); assert t.count('<div class="banner">') == 1
            open(argv[1], "w", encoding="utf-8").write(t.replace('<div class="banner">', gate + '\n<div class="banner">'))
        m.finish = finish
        return ()
    return f


def _eoptolink(m):
    return _optwhy(m, "元")


def _eopt_watch(m):
    a = _B(m, "營收"); q4 = m.N("重點觀察", "2026 年第四季營收（假設）", "Q", "E4")
    return (f"第四季營收與存貨。第三季營收季減 13%、單季營業現金流 −1.52 億元、存貨 174 億元。公司說 9 月底的發貨受泰國洪災影響、10 月已確認收入，但沒有給金額。"
            f"模型假設第四季 {fmt(q4 * 10, 0)} 億元：明顯高於它，目標價上修；低於它且存貨再增，份額再下修。"
            f"模型 2027 年營收 {fmt(a[2] * 10, 0)} 億元，低於股權激勵隱含的 880–930 億元。")


def _rd(m, lab):
    """Sens 頁「讀法與事件試算」的一列（整本重算的快照）：（目標價, 上檔, 評等）。"""
    r = m.r("Sens", lab, after=m.r("Sens", "讀法與事件試算"))
    v = m.N("頁首", f"{lab}：目標價", "Sens", f"C{r}"); u = m.U(v)
    return v, u, rating(u)


def _rdt(m, rows, un):
    """頁首的試算表：[(頁面名稱, Sens 列標籤)]。"""
    o = []
    for nm, lab in rows:
        v, u, r = _rd(m, lab)
        o.append([nm, fmt(v, m.pd), spct(u), r])
    return table(["試算", f"目標價（{un}）", "相對現價", "照評等規則"], o)


def _lead(m, build, cond=""):
    """產頁後在投資建議橫幅之前插入頁首區塊（build(m) 先執行，讀的格才會進登錄清單）。"""
    fin = m.finish

    def finish(title, sub, banner, tiles, obs, body, argv):
        lead = build(m)
        if cond:   # 橫幅的評等後面接前提
            k = f"，{m.rate}。"; assert k in banner; banner = banner.replace(k, f"，{m.rate}，{cond}。", 1)
        fin(title, sub, banner, tiles, obs, body, argv)
        t = open(argv[1], encoding="utf-8").read(); assert t.count('<div class="banner">') == 1
        open(argv[1], "w", encoding="utf-8").write(t.replace('<div class="banner">', lead + '\n<div class="banner">'))
    m.finish = finish


def _edge(m, others):
    """門檻文字：其他合理讀法的評等若和現行不同，寫兩個評等都站得住。"""
    o = [r for r in dict.fromkeys(others) if r != m.rate]
    return f"<b>在門檻上，{m.rate}與{o[0]}都站得住，不宜單獨作為方向依據。</b>" if o else f"<b>{m.rate}；下面幾種讀法的評等都一樣。</b>"


PEER_NEW = (("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；共識的日期見模型的同業表）"),
            ("同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "同業倍數已改用最新收盤與未來 12 個月共識每股盈餘。預設：下次全面更新時重抓共識目標價。"),
            ("（用較早的前瞻每股盈餘按股價變動換算）", "（收盤 ÷ 未來 12 個月共識每股盈餘）"))
ACCTON_CUT = (("斷料一季，之後完全恢復", "斷料一季，之後完全恢復"), ("斷料兩季，之後完全恢復", "斷料兩季，之後完全恢復"),
              ("斷料一季，客戶轉走一成份額不再回來", "斷料一季，之後永久少一成份額"), ("斷料一季，客戶轉走兩成份額不再回來", "斷料一季，之後永久少兩成份額"),
              ("斷料兩季，客戶轉走兩成份額不再回來", "斷料兩季，之後永久少兩成份額"), ("份額長期大減（交換器與 Trainium 都走低案）", "份額長期走低案"))


def _accton_lead(m):
    judge(m.rate == "中立", f"頁首「離買進還差…」「斷料各案都到不了放空」只適用中立，現在是{m.rate}")
    su, one, ten = _rd(m, "非 NVIDIA scale-up 市場改和"), _rd(m, "斷料一季，之後完全恢復"), _rd(m, "斷料一季，之後永久少一成份額")
    buy, sel = m.px * 1.25, m.px * 0.75
    cut = m.calc("頁首", "斷料一季後，永久少掉多少份額目標價就跌回現價", 0.1 * (one[0] - m.px) / (one[0] - ten[0]), "Sens 試算兩列線性內插：0.1 ×（斷料一季 − 現價）÷（斷料一季 − 斷料一季且少一成）")
    low, hi = _rd(m, "份額長期走低案"), _rd(m, "Trainium 與非 NVIDIA")
    full = _rd(m, "三個情境 2028 年起都不打折")
    judge(m.rate == su[2] == ten[2] == rating(m.up_alt) and full[2] != m.rate, f"智邦頁首「幾種讀法評等都一樣，只有 2028 年起不放慢例外」：{su[2]}、{ten[2]}、{rating(m.up_alt)}、{full[2]}")
    judge(0 < cut < 0.3 and low[0] >= sel and hi[0] < buy, f"智邦頁首：份額門檻 {cut:.1%}、份額長期走低案 {low[0]:.0f}（放空線 {sel:.0f}）、上檔最高讀法 {hi[0]:.0f}（買進線 {buy:.0f}），句子要改寫")
    return ('<div class="lead"><h3>先看結論</h3><p>' + f"<b>{m.rate}；下面的讀法只有一種會改變評等：假設 2028 年起 AI 建置完全不放慢。</b>" +
            f"目標價 {fmt(m.tp, m.pd)} 元（{spct(m.up)}），要到 {fmt(buy, 0)} 元才是買進，還差 {pct(buy / m.tp - 1, 1)}。三個情境 2028 年起都不打折，是 {fmt(full[0], m.pd)} 元（{spct(full[1])}，{full[2]}）；只有 Trainium 與非 NVIDIA 交換器少打一點折，是 {fmt(hi[0], m.pd)} 元（{spct(hi[1])}），還到不了買進；把非 NVIDIA 的機櫃內（scale-up）交換器市場改成和一般交換器同步成長，則是 {fmt(su[0], m.pd)} 元（{spct(su[1])}）。</p>"
            "<p><b>這個目標價有前提：晶片供應不中斷，客戶不轉單。</b>出口管制名單的別名更正之前，目標價沒有扣掉斷料。</p></div>\n"
            '<div class="lead"><h3>出口管制名單：如果晶片斷供，值多少</h3>' + _rdt(m, ACCTON_CUT, "元") +
            f"<p><b>只是晚一兩季出貨，傷害小；傷害來自客戶轉單。</b>斷料一季後，份額永久少掉約 {pct(cut, 0)}，目標價就跌回現價；份額長期走低時是 {fmt(low[0], 0)} 元，離放空線 {fmt(sel, 0)} 元只差 {pct(1 - sel / low[0], 1)}。這件事的機率沒有依據，所以不放進目標價。算法：AI 交換器與 Trainium 加速卡的營收一起少，斷料那段的營業費用照付；不含罰款、存貨損失。同業比較看的是一年後起算的獲利（幾乎都是 2028 年），所以只斷 2027 年的兩列偏樂觀；市場當下願意給的本益比也可能下降，這裡沒有算。</p>"
            "<p><b>事件：</b>2026-12-18 美國商務部工業安全局把華運國際物流列入實體清單，名單的別名欄列到「Accton Technology Corporation」，也就是智邦的英文公司名（聯邦公報原文）。名單當天生效：受美國出口管制規則管轄的品項要出貨給名單上的實體，都要先取得許可，而且原則上不准。股價 12-22、12-23 連兩天跌停。</p>"
            "<p><b>公司說法：</b>智邦不是列管實體，和華運沒有股權或控制關係；往來只有倉庫租賃與報關運輸，已暫停。12-24 公告已向美國商務部遞交書面申請，要求把智邦的名稱從別名欄移除，對方已確認收件、審查中，沒有說何時有結果。供應商有沒有停止出貨，查不到公開資料。</p></div>")


def _accton(m):
    _lead(m, _accton_lead, "但以晶片供應不中斷、客戶不轉單為前提")
    a = _B(m, "AI 交換器營收"); e = _B(m, "EPS")
    raw = m.calc("重點觀察", "不做歷史倍數調整的加權目標價", m.tp_dcf * m.w_dcf + m.tp_craw * (1 - m.w_dcf), f"{m.dcf_cell} × {m.wdcf_cell} ＋ {m.craw_cell} ×（1 − {m.wdcf_cell}）")
    return (f"10、11 月營收合計 913 億元，高於前版假設。AI 交換器營收 2026 年 {fmt(a[1], 0)} → 2027 年 {fmt(a[2], 0)} 十億元；2028 年假設 AI 建置放慢，每股盈餘 {fmt(e[2], 0)} → {fmt(e[3], 0)} 元。"
            f"目標價靠兩件事撐著：樂觀情境（2028 年不放慢），以及智邦長期高於同業的本益比（{fmt(m.rm, 2)} 倍）。不乘這個倍數，目標價是 {fmt(raw, 0)} 元（{spct(m.U(raw))}，{rating(m.U(raw))}）。")


def _anet_lead(m):
    f = lambda k: m.calc("頁首", f"歷史溢價用 {k} 倍時的目標價", m.tp_dcf * m.w_dcf + m.tp_craw * k * (1 - m.w_dcf), f"{m.dcf_cell} × {m.wdcf_cell} ＋ {m.craw_cell} × {k} ×（1 − {m.wdcf_cell}）")
    w3 = m.calc("頁首", "現金流折現權重 30% 時的目標價", m.tp_dcf * .3 + m.tp_cadj * .7, f"{m.dcf_cell} × 0.3 ＋ 同業比較（調整後）× 0.7")
    a, b, raw = f(2.58), f(1.64), f(1.0)
    x = lambda v: [fmt(v, 0), spct(m.U(v)), rating(m.U(v))]
    s = lambda lab: (lambda q: [fmt(q[0], 0), spct(q[1]), q[2]])(_rd(m, lab))
    return ('<div class="lead"><h3>先看結論</h3><p>' + _edge(m, [rating(m.U(a)), rating(m.U(w3))]) +
            f"目標價 {fmt(m.tp, 0)} 美元（{spct(m.up)}）。它是兩個差很遠的答案平均出來的：只看現金流折現是 {fmt(m.tp_dcf, 0)} 美元（{rating(m.U(m.tp_dcf))}），只看同業比較是 {fmt(m.tp_cadj, 0)} 美元（{rating(m.U(m.tp_cadj))}）。所以評等主要取決於怎麼平均，其次才是 Arista 的營運。</p>"
            + table(["換一種讀法", "目標價（美元）", "相對現價", "照評等規則"], [
                ["歷史溢價用中位數 2.58 倍（模型上限是 2 倍）"] + x(a), ["現金流折現的權重由 50% 降到 30%"] + x(w3), ["歷史溢價用最近一年的 1.64 倍"] + x(b), ["不乘歷史溢價"] + x(raw),
                ["2027 年沒有達到公司目標"] + s("2027 年沒有達標"), ["三個情境 2028 年起都不打折"] + s("三個情境 2028 年起都不打折"),
                ["機櫃內（scale-up）交換器完全沒有營收"] + s("不計 scale-up 營收"), ["機櫃內（scale-up）交換器拿到兩成份額"] + s("scale-up 份額兩成")]) +
            f"<p><b>怎麼讀：</b>看空的方向穩定：表上沒有一種讀法到中立（要 {fmt(m.px * .75, 0)} 美元）。會翻到強力放空的是「2027 年沒達標」和「不乘歷史溢價」；{'換估值權重或溢價，最高也還是放空' if all(rating(m.U(v)) == '放空' for v in (a, w3)) else '換估值權重或溢價，會變中立'}。</p></div>")


def _anet(m):
    _lead(m, _anet_lead)
    e = _B(m, "EPS"); r = _B(m, "營收")
    return (f"公司 2026 年 11 月法說給了 2027 年目標：營收成長 38–40%（約 185 億美元），其中 AI 約 70 億美元，是 2026 年目標的兩倍（公司說法）。模型照這個目標放，2027 年每股盈餘 {fmt(e[2], 2)} 美元，和共識 6.04 相近。就算全部達標，現價仍是它的 {fmt(_pe(m), 0)} 倍。"
            f"模型假設 2028 年起 AI 硬體的新增量放慢，營收年增由 2027 年的 {pct(r[2] / r[1] - 1, 0)} 降到 2028 年的 {pct(r[3] / r[2] - 1, 0)}，獲利接不住這個倍數。")


def _r08(m, key):
    """載板兩檔 Val「0.8 其他合理讀法」的一列：（目標價文字, 評等, 目標價, 同業倍數, 係數）。"""
    r = m.r("Val", key)
    v, u = m.N("重點觀察", key, "Val", f"B{r}"), m.N("重點觀察", key + "：相對現價", "Val", f"C{r}")
    return (f"{fmt(v, 0)} 元（{spct(u)}，{rating(u)}）", rating(u), v,
            m.N("重點觀察", key + "：同業倍數", "Val", f"E{r}"), m.N("重點觀察", key + "：係數", "Val", f"F{r}"))


_UM, _MD, _NO = "讀法：欣興改用本庫自己的 2027 年每股盈餘", "讀法：歷史係數用逐年比值中位數", "讀法：不做歷史倍數調整"


def _two_sub(m):
    """兩種估值方法一不一致：只看 DCF、只看同業（不調整）、不做歷史倍數調整、係數改逐年中位數；後兩項讀 Val 0.8 節。"""
    f = lambda v: f"{fmt(v, 0)} 元（{spct(m.U(v))}，{rating(m.U(v))}）"
    md, no = _r08(m, _MD), _r08(m, _NO)
    same = rating(m.U(m.tp_dcf)) == rating(m.U(m.tp_craw)) == rating(m.U(m.tp_cadj))
    return (f"兩種估值方法{'都是' + rating(m.U(m.tp_dcf)) + '，一低一高' if same else '不一致'}：只看現金流折現是 {f(m.tp_dcf)}；只看同業是 {f(m.tp_craw)}，乘上歷史倍數係數 {fmt(m.rm, 2)} 後是 {f(m.tp_cadj)}。"
            f"加權時不乘係數是 {no[0]}，係數改用逐年中位數 {fmt(md[4], 2)} 是 {md[0]}。")


def _tv1(m, key, side):
    n, lo, hi = next(t for t in m.tv if key in t[0])
    return m.calc("表2b", f"{n}（{'低案' if side == 'lo' else '高案'}）的目標價", m.tp * (1 + (lo if side == "lo" else hi)), f"{m.tp_cell} ×（1＋Sens 該列）")


def _sub_card(m, nv=False):
    """表 2b：載板兩檔的其他合理讀法（各改一項，其餘不變）。"""
    rows = [("本頁基準", "—", m.tp)]
    rows += [("同業倍數：欣興改用我們自己的獲利估計", f"同業 {fmt(_r08(m, _UM)[3], 1)} 倍（基準 {fmt(m.pe_peer, 1)} 倍）", _r08(m, _UM)[2]),
             ("同業倍數：拿掉三星電機", f"同業 {fmt(_r08(m, '讀法：同業不含三星電機')[3], 1)} 倍", _r08(m, "讀法：同業不含三星電機")[2]),
             ("歷史倍數係數：改用逐年比值的中位數", f"{fmt(_r08(m, _MD)[4], 2)}（基準 {fmt(m.rm, 2)}）", _r08(m, _MD)[2]),
             ("歷史倍數係數：不調整", "1", _r08(m, _NO)[2]),
             ("ABF 價格：照 Ibiden 模型，漲價年度化維持 15%", "2027 年再漲 10%", _tv1(m, "ABF 價格溢價路徑", "hi")),
             ("ABF 價格：照 Ibiden 模型，漲價年度化降到 5%", "欣興模型的做法", _tv1(m, "照 Ibiden 新路徑", "hi"))]
    if nv:
        rows += [("輝達出資 320 億元是入股，錢全部買設備", "股數增加約 17%，現金不增加", _tv1(m, "輝達出資", "lo")),
                 ("輝達出資 320 億元是入股，錢留在帳上", "股數增加約 17%，現金增加", _tv1(m, "輝達出資", "hi")),
                 ("輝達出資是預付設備款", "現金與負債同時增加，互相抵銷", m.tp)]
    diff = [n for n, _, v in rows[1:] if rating(m.U(v)) != m.rate]
    lead = f"{len(rows) - 1} 種讀法裡，{'只有' if len(diff) == 1 else ''}「{'」「'.join(diff)}」會讓評等離開{m.rate}。" if diff else f"{len(rows) - 1} 種讀法都是{m.rate}。"
    return ("@before:t2", card("t2b", "表 2b", "換一種合理的假設，評等會變嗎？", lead,
            table(["讀法", "改了什麼", f"目標價（{m.unit}）", "相對現價", "照評等規則"], [[f"<b>{n}</b>", w, fmt(v, 0), spct(m.U(v)), rating(m.U(v))] for n, w, v in rows]),
            "每一列只改一項，其餘不變；都沒有放進目標價。" + ("320 億元是用公布的「超過 10 億美元」換算；入股價格假設等於 2026 年 12 月 23 日收盤價。" if nv else ""),
            "Val 第 0.8 節；Sens「加權目標價相對基準」表。"))


def _edge_first(k, txt):
    """把「在門檻上」那句放到頁首第一段最前面（txt＝函式(m)）。"""
    def f(m):
        _M[k] = m
        fin = m.finish
        def finish(title, sub, banner, tiles, obs, body, argv):
            assert banner.startswith("<p>")
            return fin(title, sub, "<p>" + txt(m) + banner[3:], tiles, obs, body, argv)
        m.finish = finish
        return ()
    return f


def _cons27(m):
    j = m.r("Recon", "FY2027 EPS vs 共識"); c, b = m.N("重點觀察", "共識 2027 EPS", "Recon", f"B{j}"), m.N("重點觀察", "模型 2027 EPS（基準）", "Recon", f"E{j}")
    d = m.calc("重點觀察", "模型 2027 EPS 相對共識", b / c - 1, f"Recon!E{j} ÷ B{j} − 1")
    return f"<b>和市場的差別：</b>2027 年每股盈餘市場估 {fmt(c, 1)} 元，本頁 {fmt(b, 1)} 元，{'低' if d < 0 else '高'} {pct(abs(d), 0)}。"


def _sub_repl(m):
    """載板兩檔：上游現況句、表 2b 指引。"""
    J = "\u2060"; um = _r08(m, _UM); up = um[1] == "買進"
    return [(f"Wattonomics v0.4.0 的新 GW 已出來，Siliconomics v0.23 已跟著下修 {J}2028 年與 {J}2029 年的基準（2026-12-16），本頁讀的是重建後的模型；兩層之間仍有差距，所以另一側讀數照舊並列。", "兩層之間仍有差距，所以另一側讀數照舊並列。")] + (
        [("圖 1 列出的讀法都到不了。", f"圖 1 列出的讀法都到不了；表 2b 裡，欣興改用我們自己的獲利估計會到（{fmt(um[2], 0)} 元）。"),
         ("圖上列出的其他讀法都不改變評等（", "圖上列出的其他讀法都不改變評等；會改變評等的讀法在表 2b（")] if up else [])


def _edge_txt(m, other):
    """換一種合理讀法就換評等時，頁首先說「在門檻上」；兩者相同就不說。"""
    return "" if other == m.rate else f"<b>在門檻上，{m.rate}與{other}都站得住，不宜單獨作為方向依據。</b>"


def _kinsus_edge(m):
    o = _r08(m, _UM); g = 1.25 * m.px / m.tp - 1
    if o[1] == m.rate or m.rate != "中立" or g < 0.05:
        return _edge_txt(m, o[1])
    return f"<b>中立，但取決於同業倍數怎麼取。</b>模型用市場共識算出的 {fmt(m.pe_peer, 1)} 倍；決定這個倍數的欣興，獲利若改用我們自己的估計，倍數變 {fmt(o[3], 1)} 倍，目標價是 {o[0]}。"


def _nanya_edge(m):
    o = _r08(m, _NO)
    if o[1] == m.rate or m.rate != "中立" or 1 - 0.75 * m.px / m.tp < 0.05:
        return _edge_txt(m, o[1])
    return f"<b>中立，但靠歷史倍數係數這一個假設撐著。</b>不給南電比同業高的倍數，目標價是 {o[0]}。"


def _kinsus(m):
    d = _B(m, "ABF 需求滿足率", cols="DEFG")
    um = _r08(m, _UM)
    nv = "都是" + m.rate if all(rating(m.U(m.tp * (1 + x))) == m.rate for t in m.tv if "輝達出資" in t[0] for x in t[1:3]) else "評等不同"
    full = "2028 年產能已有餘，短期換不到等量營收" if d[3] >= 0.999 else f"2028 年仍缺產能（需求滿足率 {pct(d[3], 0)}）"
    return (f"獲利在成長，但股價已經反映：現價是 2027 年每股盈餘的 {fmt(_pe(m), 1)} 倍，同業中位數 {fmt(m.pe_peer, 1)} 倍，不算便宜。</b>"
            f"<b>{'什麼情況會是買進' if um[1] == '買進' else '什麼情況會更高'}：</b>同業倍數由欣興決定。欣興的獲利改用我們的估計是 {fmt(um[3], 1)} 倍，景碩是 {um[0]}。"
            f"<b>擴產：</b>{full}。{_cons27(m)}輝達出資性質未公布，入股或預付設備款{nv}（表 2b）。"
            f"{_two_sub(m)}<b>")


def _edge_hook(k, f):
    """同 _hook，另把頁首第一段換成 f(m) 的文字（跨檔裁定 16：評等在門檻上時要先講）。"""
    def h(m):
        _M[k] = m; fin = m.finish
        m.finish = lambda title, sub, banner, tiles, obs, body, argv: fin(title, sub, f(m), tiles, obs, body, argv)
        return ()
    return h


def _liteon_top(m):
    nm, line = m.up_b if m.up >= 0 else m.dn_b
    gap = m.calc("重點觀察", f"離{nm}界線", line / m.tp - 1, f"{nm}界線目標價 ÷ {m.tp_cell} − 1")
    w = m.calc("重點觀察", "折現率低一個百分點的目標價", m.N("重點觀察", "WACC 低案的加權目標價", "Sens", f"C{m.r('Sens', 'WACC ±1pt')}"), "Sens WACC −1pt 案例的加權目標價")
    head = f"<b>在門檻上，{m.rate}與{nm}都站得住，不宜單獨作為方向依據。</b>" if abs(gap) < 0.05 else f"<b>評等是{m.rate}。</b>"
    return (f"<p>{head}光寶目標價 <b>{fmt(m.tp, 0)} 元（{spct(m.up)}）</b>，{m.rate}；現價 {fmt(m.px, 0)}（{m.px_date}）。離{nm}界線 {fmt(line, 0)} 元{'只差' if abs(gap) < 0.05 else '還差'} {pct(abs(gap), 1)}：{'折現率低一個百分點就是' if rating(m.U(w)) != m.rate else '折現率低一個百分點也只到'} {fmt(w, 0)} 元（{rating(m.U(w))}）。"
            f"現金流折現 {fmt(m.tp_dcf, 0)}、同業比較 {fmt(m.tp_cadj, 0)}。</p>")


def _liteon(m):
    """v0.5.0（2026-12-25）：買進轉中立；同業倍數換成財報後的未來 12 個月。"""
    a = _B(m, "AI 相關營收"); r = _B(m, "營收"); _t = m.r("PL", "情境 B（基準）：")
    gw, kw = (m.row("重點觀察", f"{n}（情境 B）", "PL", m.r("PL", n, after=_t), "DEFG", ["FY2026", "FY2027", "FY2028", "FY2029"]) for n in ("部署 GW（IT 電力）", "AI 電源內容（台達電模型）"))
    judge(kw[2] / kw[1] > gw[2] / gw[1], "光寶「2028 年成長主要來自每 kW 內容」不成立了")
    V = lambda lab: m.N("重點觀察", lab, "Val", f"B{m.r('Val', lab)}")
    b_tp, b_up = V("只看基準情境：加權目標價"), V("只看基準情境：相對現價"); sh = V("樂觀情境占 DCF 目標價")
    rd, rc = rating(m.U(m.tp_dcf)), rating(m.U(m.tp_cadj)); raw = m.calc("重點觀察", "不做歷史倍數調整的加權目標價", (m.tp_dcf + m.tp_craw) / 2, "（現金流折現＋未調整同業比較）÷ 2")
    return (f"AI 電源的成長是真的，但剩下的上檔靠樂觀情境。AI 相關營收基準情境 2026 年 {fmt(a[1] * 10, 0)} → 2028 年 {fmt(a[3] * 10, 0)} 億元（占營收 {pct(a[1] / r[1], 0)} → {pct(a[3] / r[3], 0)}），2028 年的成長主要來自每 kW 內容升級（800V，假設，{spct(kw[2] / kw[1] - 1, 0)}），部署量只{'增' if gw[2] >= gw[1] else '減'} {pct(abs(gw[2] / gw[1] - 1), 0)}；"
            f"2027 年占比落在公司說的 40–50%。只看基準情境，目標價是 {fmt(b_tp, 0)} 元（{spct(b_up)}，{rating(b_up)}）；樂觀情境占現金流折現目標價的 {pct(sh, 0)}。</b><br><b>不利證據：</b>第三季存貨 661 億元、一季增加 110 億，存貨天數 59 → 108 天，公司說美國資料中心缺電使客戶延後拉貨。"
            f"<br><b>兩種估值方法{'一致' if rd == rc else '不一致'}：</b>只看現金流折現 {fmt(m.tp_dcf, 0)} 元是{rd}；只看同業 {fmt(m.tp_cadj, 0)} 元是{rc}；同業比較不做歷史倍數調整時，加權 {fmt(raw, 0)} 元是{rating(m.U(raw))}。<b>")


def _two(m):
    """兩種估值方法一不一致：只看現金流折現、只看同業（有調整、不調整）各是什麼評等。"""
    f = lambda v: f"{rating(m.U(v))}（{spct(m.U(v))}）"
    mix = m.calc("重點觀察", "同業不做相對倍數調整時的加權目標價", m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.tp_craw, "Val 權重 × 兩法")
    return (f"兩種估值方法{'一致' if rating(m.U(m.tp_dcf)) == rating(m.U(m.tp_cadj)) else '不一致'}：只看現金流折現是{f(m.tp_dcf)}，只看同業比較是{f(m.tp_cadj)}；"
            f"同業不做歷史倍數調整、兩法各半則是{f(mix)}。")


def _victory_giant(m):
    a = _B(m, "AI 相關營收"); e = _B(m, "EPS"); d = _B(m, "需求面 ÷ 產能上限", cols="DEFG")
    c = [m.N("重點觀察", f"資本支出（基準情境）{y} 年", "PL", f"{k}{m.r('PL', '情境 B：資本支出（擴產＋維持）')}") for k, y in zip("DEF", (2026, 2027, 2028))]
    ce = m.N("重點觀察", "共識 2027 年每股盈餘", "In", f"E{m.r('In', 'cons_eps27', exact=True)}")
    return (f"現價只有 2027 年每股盈餘的 {fmt(_pe(m), 1)} 倍，所以同業比較給 {fmt(m.tp_cadj, 0)} 元；但擴產很花錢，資本支出 2026–2028 年 {fmt(c[0], 0)}、{fmt(c[1], 0)}、{fmt(c[2], 0)} 十億元，現金流折現只有 {fmt(m.tp_dcf, 0)} 元，低於現價。"
            f"{_two(m)}各半加權後離買進還差 {pct(m.up_b[1] / m.tp - 1, 0)}。換資本支出算法或停建都還是中立；每 GW 金額取高值是 {_tvc(m, '每 GW 電路板金額成長', 'hi')}，取低值是 {_tvc(m, '每 GW 電路板金額成長', 'lo')}；份額也差不多。"
            f"基準情境 AI 高速電路板營收 2027 年 {fmt(a[2], 1)} → 2028 年 {fmt(a[3], 1)} 十億元，每股盈餘 {fmt(e[2], 1)} → {fmt(e[3], 1)} 元（2027 年市場共識 {fmt(ce, 1)} 元）；模型的需求只用掉 2027 年新產能的 {pct(d[2], 0)}、2028 年的 {pct(d[3], 0)}。"
            f"公司說 2027 年大客戶需求已略超過「目前」產能，和模型不衝突：模型比的是擴產後的產能。")


def _alab(m):
    r = _B(m, "營收"); e = _B(m, "EPS（non-GAAP）")
    hx = m.N("重點觀察", "Scorpio X 份額三情境都走高路徑的加權目標價", "Sens", f"E{m.r('Sens', 'Scorpio X 有效份額（FY2027 起相對值）')}"); hu = m.U(hx)
    near = f"評等是{m.rate}，但離{m.dn_b[0]}只差目標價 {pct(1 - m.dn_b[1] / m.tp, 1)}，方向偏空比級別可靠。" if m.dn_b and 1 - m.dn_b[1] / m.tp < 0.05 else ""
    return (near + f"現價要求 2027 年後仍高成長：基準營收 2026 年 {fmt(r[1], 2)} → 2027 年 {fmt(r[2], 2)} → 2028 年 {fmt(r[3], 2)} 十億美元。Scorpio X 跟著非 NVIDIA 平台續增（2028 年顆數係數 {fmt(_in(m, 'uma28_B'), 2)}），"
            f"PCIe 與訊號調節則受產業顆數（係數 {fmt(_in(m, 'um28_B'), 2)}）與份額下滑拖累（假設，為 2026 年的 {fmt(_in(m, 'rel_p_28'), 2)} 倍），每股盈餘 {fmt(e[2], 2)} → {fmt(e[3], 2)} 美元{'，接近持平' if abs(e[3] / e[2] - 1) < 0.03 else '，' + ('增加' if e[3] > e[2] else '減少') + ' ' + pct(abs(e[3] / e[2] - 1), 0)}。現價是 2027 年每股盈餘的 {fmt(_pe(m, lab='EPS（non-GAAP）'), 1)} 倍，"
            f"市場照公司「Scorpio 交換晶片成為最大產品線」的成長定價（推論；2026 年第三季營收年增 154%）。即使三情境都用 Scorpio X 高路徑，也只有 {fmt(hx, 0)} 美元（{spct(hu)}，{rating(hu)}）；單一終端客戶占營收逾七成。")


def _alab_rev(m):
    """反向 DCF 的搜尋邊界列（A 欄寫法與 lite、ibiden 不同，表 7 的核對格數沒有算進去）：照實寫出。"""
    j = m.r("RevDCF", "核對：隱含 WACC 下的每股價值")
    v = m.N("表7", "反向 DCF 搜尋邊界列（隱含折現率下的每股價值 − 支持現價所需值）", "RevDCF", f"B{j}")
    return (f"反向 DCF 用倒推的折現率算回去，每股價值和現價需要的差 {"−" if v < 0 else ""}{fmt(abs(v), 1)} 美元：折現率壓到搜尋下界仍不足以支持現價（見表 4），是搜尋邊界，不是計算錯誤；"
            "這一列的寫法與一般核對列不同，沒有算進表 7 的核對格數。") if abs(v) > 0.01 else ""


def _gfs(m):
    s = _B(m, "矽光子營收", cols="DEFG"); r = _B(m, "營收"); e = _B(m, "EPS"); u = _B(m, "稼動率", cols="DEFG")
    return (f"格芯是成熟與特殊製程代工，模型裡 AI 只透過矽光子進來（占營收 2026 年 {pct(s[1] / r[1], 0)} → 2028 年 {pct(s[3] / r[3], 0)}），量的下修影響小；獲利看稼動率與售價：基準稼動率 2027 年 {pct(u[2], 0)}、售價年增是假設（公司說 2027 年混合售價與組合約 +10%），"
            f"每股盈餘 2026 年 {fmt(e[1], 2)}（含美國政府股份發行的非現金費用）→ 2027 年 {fmt(e[2], 2)} → 2028 年 {fmt(e[3], 2)} 美元，現價是 2027 年的 {fmt(_pe(m), 1)} 倍。"
            f"兩個方法分歧：同業比較用非 GAAP 同業倍數套 IFRS 每股盈餘（IFRS 每股盈餘低於非 GAAP，結果偏保守），現金流折現因 2027 年淨資本支出約 40 億美元（公司指引）而偏低。評等貼著放空邊界：量換低是 {_cs(m, '資料中心層讀數', '美元')}。")


def _ibiden(m):
    a = _B(m, "AI 伺服器載板", cols="DEFG"); e = _B(m, "EPS"); o = _B(m, "電子事業營益率")
    return (f"Ibiden 的 AI 伺服器載板（NVIDIA 加速器為主）直接跟顆數走：基準情境 2027 年 {fmt(a[2], 1)} → 2028 年 {fmt(a[3], 1)} 十億日圓（份額逐年下降；載板價格 2027 年漲一成、之後回落，皆為假設），"
            f"電子事業營益率 FY2027 {pct(o[2], 1)} → FY2029 {pct(o[4], 1)}，每股盈餘 {fmt(e[2], 1)} → {fmt(e[3], 1)} 日圓。現價是 FY2027 每股盈餘的 {fmt(_pe(m), 1)} 倍，同業前瞻本益比中位數 {fmt(m.pe_peer, 1)} 倍{_ntm(m, '\u20622027 年 4 月至 \u20622028 年 3 月')}，"
            f"市場在定價大野擴產能延續份額與溢價（推論）。同業倍數已含市場對 2027 年共識的折扣，偏保守。{_top(m, '日圓')}。")


def _jentech(m):
    a = _B(m, "AI 加速器均熱片營收"); e = _B(m, "EPS")
    return (f"健策的成長已在模型內：AI 加速器均熱片與可拆式上蓋跟著 NVIDIA 平台走，基準情境 2026 年 {fmt(a[1], 1)} → 2028 年 {fmt(a[3], 1)} 十億元，2028 年顆數打折後仍靠 Rubin 每顆上蓋單價（2027 年 {fmt(_in(m, 'asp_vr_27'), 0)} 美元，假設）撐住，"
            f"每股盈餘 {fmt(e[1], 1)} → {fmt(e[3], 1)} 元，2026 年 11 月營收年增 104%（公司月營收公告，非模型輸出）。問題在價格：現價是 2027 年每股盈餘的 {fmt(_pe(m), 1)} 倍，同業前瞻本益比中位數 {fmt(m.pe_peer, 1)} 倍，"
            f"最強反證是 10 月共識 2027 年每股盈餘 156 元；"
            f"即使按健策十年倍數加成（{fmt(m.rm, 2)} 倍），同業比較 {fmt(m.tp_cadj, 0)} 元仍低於現價；市場在定價 2028 年後的成長（推論）。{_top(m)}。")


# 前段設備三檔（KLA、應用材料、東京威力科創）共用的頁首事件：法案文字同一段；三情境都算入，全部四成與完全不計的結果並列
_EQ_EVT = ("<b>出口管制：</b>美國限制對中國出售晶圓設備的法案已過國會，總統說不簽但讓它生效，預計 ⁠2027 年 1 月 1 日成為法律，約 5 月底到 8 月底上路。列名的關鍵設備對全中國都要許可，只有既有外資廠除外；關鍵設備的維修也要許可；先進製程與已受限的中國廠，連其他設備也受限。條文五年後到期，模型假設一直有效，略偏保守。模型三個情境都算入：樂觀與基準少兩成、保守少四成。")


def _eq_law(m, un):
    return (f"減幅是假設（⁠2022 年管制約三到四成，這次取一半）。若三個情境都減四成，目標價是 {_tvc(m, '三情境都折損', 'lo', un)}；若完全沒有影響，是 {_tvc(m, '三情境都折損', 'hi', un)}。")


_EQ_X = {
    "klac": lambda m: ("中國占 KLA 上一年度營收 30%（公司年報）。" + _eq_law(m, "美元") + "這裡只扣新機台，沒有扣服務。"
                       "股價、每股盈餘、股利與共識都是 ⁠2026 年 6 月一股分十股之後的口徑。"),
    "amat": lambda m: ("中國占應用材料上一年度營收 27%（公司年報）。" + _eq_law(m, "美元")
                       + "另一條「關係企業規則」暫停到 ⁠2027 年 1 月 10 日，保守情境假設它恢復；兩者打到同一批中國客戶，只扣較大的一個。"),
    "tel": lambda m: ("東京威力科創是日本公司；法案要求日本跟進，不跟進美國就直接管。基準情境原本就假設中國需求少 5%，所以合計少 25%。中國占它上半年營收約 34%（公司說法）。"
                      + _eq_law(m, "日圓")
                      + "股價、每股盈餘與共識都是 ⁠2026 年 10 月一股分五股之後的口徑。"),
}


def _pa(m, lab, fig="重點觀察"):
    """Val 0.8「同業名單與歷史係數並列」某一列的加權目標價（同業中位數與十年係數一起重算）。"""
    if not hasattr(m, "_pa_"): m._pa_ = {}
    if lab not in m._pa_: m._pa_[lab] = m.N(fig, f"{lab}的加權目標價", "Val", f"E{m.r('Val', lab)}")
    return m._pa_[lab]


def _same2(m, *v):
    """幾個讀法的評等：都和現在一樣寫「仍是…」，否則列出會出現哪些評等。"""
    rs = list(dict.fromkeys(rating(m.U(x)) for x in v))
    return f"仍是{m.rate}" if rs == [m.rate] else "評等是" + "或".join(rs)


def _pat(m, lab, un="美元"):
    v = _pa(m, lab)
    return f"{fmt(v, m.pd)} {un}（{spct(m.U(v))}，{rating(m.U(v))}）"


def _pa_range(m, un):
    """拿掉任一家同業後的目標價範圍。"""
    r = m.r("Val", "0.8 同業名單與歷史係數並列"); v = []
    for i in range(r + 2, r + 12):
        t = str(m.raw("Val", f"A{i}") or "")
        if t.startswith("拿掉"): v.append(_pa(m, t))
    a, b = min(v), max(v)
    return f"{fmt(a, m.pd)}～{fmt(b, m.pd)} {un}（{spct(m.U(a))}～{spct(m.U(b))}）", {rating(m.U(x)) for x in v}


def _amat_gate(m):
    """應用材料頁首第一段：在門檻上，中立與放空都站得住；列放空也站得住的條件。"""
    X = lambda v: f"{fmt(v, m.pd)}（{spct(m.U(v))}）"
    t = lambda k, sd: m.calc("重點觀察", f"{k}的目標價", m.tp * (1 + next((lo if sd == "lo" else hi) for n, lo, hi in m.tv if k in n)), f"{m.tp_cell} ×（1＋Sens 該列）")
    if m.rate != "中立":   # 已經不在中立：用共用的頁首
        return type(m).std_banner(m, "應用材料")
    a, b, c, d = t("三情境都折損", "lo"), t("晶圓廠設備市場", "lo"), _pa(m, "拿掉科磊"), _pa(m, "拿掉ASML")
    dn = m.dn_b[1]
    wf = m.calc("重點觀察", "設備市場少多少就變放空", 0.15 * (m.tp - dn) / (m.tp - b), "15% ×（目標價 − 放空界線）÷（目標價 − 少 15% 時的目標價）；直線內插")
    peer = [(n, v) for n, v in (("科磊", c), ("ASML", d)) if v < dn]   # 只列現在真的會變放空的條件
    hit = ([f"出口管制法案讓三個情境都少四成，{X(a)}"] if a < dn else []) + ([f"設備市場少 {pct(wf, 0)} 以上"] if b < dn else []) + ([f"改用資料中心層讀數，{X(m.tp_alt)}"] if m.tp_alt < dn else []) \
        + ([f"同業拿掉{'或 '.join(n for n, _ in peer)}，{'、'.join(fmt(v, m.pd) for _, v in peer)}"] if peer else [])
    if not hit or m.tp / dn > 1.10:   # 離放空界線超過一成：不再寫成在門檻上
        return type(m).std_banner(m, "應用材料")
    return (f"<p><b>在門檻上，中立與放空都站得住，不宜單獨作為方向依據。</b>現價 {fmt(m.px, m.pd)} 美元（{m.px_date}），目標價 <b>{fmt(m.tp, m.pd)}（{spct(m.up)}）</b>，規則上是中立；低於 {fmt(dn, m.pd)} 就是放空。</p>"
            f"<p><b>{'任一項成立，' if len(hit) > 1 else '這一項成立，'}放空就站得住：</b>" + "；".join(("①②③④"[i] if len(hit) > 1 else "") + x for i, x in enumerate(hit)) + "。</p>")


def _evhook(k):
    """同 _hook，另加出口管制事件與股票分割口徑（數字讀模型的敏感度表）；應用材料在門檻上，橫幅先講。"""
    def f(m):
        _M[k] = m
        if k == "amat": m.std_banner = lambda *a, **kw: _amat_gate(m)
        fin = m.finish
        def finish(title, sub, banner, tiles, obs, body, argv):
            box = f'<div class="lead"><h3>先看這件事：出口管制與股數口徑</h3><p>{_EQ_EVT}</p><p>{_EQ_X[k](m)}</p></div>'
            if k == "amat":
                box = box.replace("出口管制與股數口徑", "出口管制")
            r = fin(title, sub, banner, tiles, obs, body, argv)
            h = open(argv[1], encoding="utf-8").read()
            assert h.count('<div class="banner">') == 1
            at = '<div class="tiles">' if k == "amat" else '<div class="banner">'     # 應用材料在門檻上：橫幅先講，事件放在橫幅後面
            assert h.count(at) == 1
            open(argv[1], "w", encoding="utf-8").write(h.replace(at, box + '\n' + at))
            return r
        m.finish = finish
        return ()
    return f


def _eq_repl(k, m):
    """設備三檔共用：同業倍數的算法與日期、上游版本的現況說明。"""
    J = "\u2060"
    r = [("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘，全庫同一張表；共識取自各家最近一次財報後，Lasertec 是財報前的舊值，但它是最高的一家，不影響中位數）"),
         ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "。預設：下次全面更新時重抓。"),
         ("（用較早的前瞻每股盈餘按股價變動換算）", "（收盤 ÷ 未來 12 個月共識每股盈餘）"),
         (f"Wattonomics v0.4.0 的新 GW 已出來，Siliconomics v0.23 已跟著下修 {J}2028 年與 {J}2029 年的基準（2026-12-16），本頁讀的是重建後的模型；兩層之間仍有差距，所以另一側讀數照舊並列。",
          f"兩層之間仍有差距，所以另一側讀數照舊並列。另外，設備市場模型已改用 SEMI 12 月的數字（{J}2026 年 1,567 億美元），Siliconomics v0.26 的設備欄位還是 7 月版（1,439 億美元），要等上游更新；本頁的設備市場只讀設備市場模型。")]
    if k == "tel":
        r += [("7 家同業前瞻本益比", "6 家同業前瞻本益比"), ("（十年比值只用有足夠年數的 6 家同業）", ""), ("並列參考", "東京威力科創自己（對照，不進中位數）")]
    return r


def _klac(m):
    e = _B(m, "EPS（GAAP 稀釋）"); c7 = _in(m, "cons_eps27")
    r = m.r("Val", "歷史係數改用現在的水準"); k = m.N("重點觀察", "KLA 本益比 ÷ 同業中位數（現在）", "Val", f"C{r}")
    own = m.calc("重點觀察", "KLA 自己的未來 12 個月本益比（共識）", k * m.pe_peer, "Val 0.8 節的倍數比 × 同業中位數")
    v = _pa(m, "歷史係數改用現在的水準"); up = m.calc("重點觀察", "中立界線目標價", 0.75 * m.px, f"{m.px_cell} × 0.75"); R, s_ = _pa_range(m, "美元")
    judge(s_ == {"放空"} and rating(m.U(v)) == "放空" and v / up > 0.90, f"「其他讀法都是放空」「離中立的界線不到一成」：同業名單讀法 {sorted(s_)}；係數維持現在水準 {v:.1f}（{rating(m.U(v))}）、中立界線 {up:.1f}")
    return (f"看空的理由是價格，不是營運變差。FY2027 每股盈餘 {fmt(e[2], 2)} 美元，已和共識 {fmt(c7, 2)} 差不多。但 KLA 的未來 12 個月本益比是 {fmt(own, 1)} 倍，同業中位數只有 {fmt(m.pe_peer, 1)} 倍；"
            f"過去十年 KLA 平均是同業的 {fmt(m.rm, 2)} 倍，現在是 {fmt(k, 2)} 倍。</b>{_two(m)}"
            f"<b>最重要的判斷是這個溢價會不會留下來：</b>模型假設回到十年平均；若一直維持現在的 {fmt(k, 2)} 倍，目標價是 {fmt(v, 1)} 美元（{spct(m.U(v))}），仍是放空，離中立的界線（{fmt(up, 1)} 美元）差 {pct(1 - v / up, 0)}。"
            f"其他讀法都是放空：設備市場多 15% 是 {_tvc(m, '前段設備市場', 'hi', '美元')}；同業拿掉任何一家（十年係數一起重算）是 {R}。<b></b>")


def _kyec_rev(m):
    """京元電：2027 年營收（億元）和目標價的關係，由表 2b 兩列（非 AI 成長 37.5%、60%）線性換算。"""
    r = _B(m, "營收"); na = _B(m, "非 AI 營收"); g0 = na[2] / na[1] - 1
    v = {g: next(t for n, t in _pk_rd(m) if f"非 AI 成長 {k}" in n) for g, k in ((.375, "37.5%"), (.6, "60%"))}
    rev = lambda g: (r[2] + (g - g0) * na[1]) * 10
    sl = (v[.6] - v[.375]) / (rev(.6) - rev(.375)); nt = "表 2b 兩列（非 AI 成長 37.5%、60%）線性換算"
    need = m.calc("重點觀察", "2027 年營收要到多少億元才是中立", rev(.375) + (m.px * .75 - v[.375]) / sl, nt)
    at = lambda nm, x: m.calc("重點觀察", f"2027 年營收 {x} 億元（{nm}）時的目標價", v[.375] + (x - rev(.375)) * sl, nt)
    q = lambda t: f"約 {fmt(t, 0)} 元（{spct(m.U(t))}，{rating(m.U(t))}）"
    judge(rating(m.U(at("高盛節奏", 616))) == "放空" and rating(m.U(at("大摩", 683))) == "中立", "京元電「照高盛是放空、照大摩是中立」不成立了")
    return rev, need, q(at("高盛節奏", 616)), q(at("大摩", 683))


def _kyec_ren(m):
    rev = _kyec_rev(m)[0]; f = lambda g: fmt(m.calc("表2b", f"非 AI 成長 {g:.1%} 時的 2027 年營收（億元）", rev(g), "PL 摘要營收＋非 AI 營收差額"), 0)
    return (("非 AI 成長 20%", f"2027 年非 AI 成長 20%（營收約 {f(.2)} 億）"), ("非 AI 成長 37.5%", f"2027 年非 AI 成長 37.5%（營收約 {f(.375)} 億；照高盛的節奏約 616 億）"), ("非 AI 成長 60%", f"2027 年非 AI 成長 60%（營收約 {f(.6)} 億；大摩估 683 億）"))


def _kyec_pre(m):
    judge(m.rate == "放空", f"京元電頁首「照模型是放空」只適用放空，現在是{m.rate}")
    return (f"<b>{m.rate}，但評等靠 2027 年營收這一個假設。</b>模型用 {fmt(m.calc('頁首', '2027 年營收（億元）', _B(m, '營收')[2] * 10, '十億元 × 10'), 0)} 億元；要到約 {fmt(_kyec_rev(m)[1], 0)} 億元才會變中立。只把 2027 年資本支出改用 341 億元，是 {_pk_r(m, '用 341 億')}。")


def _kyec(m):
    a = _B(m, "AI 加速器測試營收"); e = _B(m, "EPS"); c = _B(m, "資本支出"); r = _B(m, "營收")
    g = m.calc("重點觀察", "2027 年營收年增（基準）", r[2] / r[1] - 1, "PL 摘要 營收 FY2027 ÷ FY2026 − 1")
    x = 1.0
    while sum(x ** k for k in (1, 2, 3, 4)) / 4 * 536 < r[2] * 10: x += 1e-4
    qg = m.calc("重點觀察", "2027 年營收相當於每季成長", x - 1, "以 536 億元年化為起點，解 536 ×（x＋x²＋x³＋x⁴）÷ 4 ＝ 2027 年營收")
    s = lambda t, c: m.N("重點觀察", f"Sens {t} {c}", "Sens", f"{c}{next(k for k in range(1, 40) if str(m.wb.raw('Sens', f'A{k}') or '').strip().startswith(t))}")
    per = m.calc("重點觀察", "2027 年每多 10 億元營收的每股盈餘", (s("非 AI 成長 高", "F") - s("基準", "F")) / (s("非 AI 成長 高", "C") - s("基準", "C")), "Sens 非 AI 成長高案與基準：每股盈餘差 ÷ 營收差")
    _, need, gs, ms = _kyec_rev(m)
    c3 = _in(m, "c_eps27"); y = lambda n, v: fmt(m.calc("重點觀察", f"{n}（億元）", v * 10, "十億元 × 10"), 0)
    return (f"把握低，評等取決於 2027 年營收。</b>本頁用 {y('2027 年營收', r[2])} 億元（{spct(g, 0)}）：以 11 月營收 × 12（536 億元）為起點；公司說 2027 年需求大致確立、沒給數字；模型的營收相當於之後每季成長約 {pct(qg, 0)}（假設）。"
            f"擴產的 {y('2027 年資本支出', c[2])} 億元預算也全額算進去。"
            f"2028 年 AI 測試營收轉為減少（{fmt(a[2], 1)} → {fmt(a[3], 1)} 十億元），折舊卻留下來；每股盈餘 2026–2028 年是 {fmt(e[1], 1)}、{fmt(e[2], 1)}、{fmt(e[3], 1)} 元。" + _pk_two(m)
            + f"<b>和市場的差別：</b>共識 2027 年每股盈餘 {fmt(c3, 1)} 元，主要差在營收（每多 10 億元營收約多 {fmt(per, 2)} 元）。照高盛的節奏（約 616 億元）{gs}；照大摩的營收（683 億元）{ms}；分界在約 {fmt(need, 0)} 億元。"
            f"<b>沒有放進模型的：</b>客戶預付款、美國廠營收（偏多）；毛利率的短期壓力（偏空）。<b>")


LAW_N = "美國限制對中國出售晶圓設備的法案已過國會，總統說不簽但讓它生效，預計 ⁠2027 年 1 月 1 日成為法律，約 5 月底到 8 月底上路。"
JP_LAW = LAW_N + "條文沒有點名這家公司的主力機台，但賣給中國先進製程廠與已受限工廠仍可能被禁，要看清單。"


def _towa(m):
    e = _B(m, "EPS"); r = _B(m, "營收")
    k = lambda n, v: fmt(m.calc("重點觀察", f"{n}（億日圓）", v * 10, "十億日圓 × 10"), 0)
    lo = _tvc(m, "FY2027 的營收水準", "lo", "日圓"); fl = _tvc(m, "都用最近 12 個月接單", "hi", "日圓"); hb = _tvc(m, "只保留一半", "lo", "日圓")
    ca = _tvc(m, "中國出口管制", "lo", "日圓"); up = m.calc("重點觀察", "到中立界線要多少", 0.75 * m.px / m.tp - 1, f"{m.px_cell} × 0.75 ÷ {m.tp_cell} − 1")
    al, an = (m.calc("重點觀察", f"AI 封膠 FY{y}（產能推導，十億日圓）", m.N("重點觀察", f"AI 封膠占營收（基準）FY{y}", "PL", f"{c}{m.r('PL', 'AI 封膠占營收', nth=1)}") * v, "AI 封膠占營收 × 營收") for y, c, v in ((2026, "D", r[1]), (2027, "E", r[2])))
    return ((f"在門檻上，放空與中立都站得住，不宜單獨作為方向依據。</b>目標價再高 {pct(up, 1)} 就變中立。" if up < 0.05 or "放空" not in fl else f"目標價要再高 {pct(up, 1)} 才是中立。</b>") + f"FY2027 營收若都做到近 12 個月接單的 893 億，是 {fl}。<br>"
            f"<b>訂單已反映：</b>FY2027 營收已用公司說的 {k('FY2027 營收', r[2])} 億日圓。<br>"
            f"<b>FY2028 是假設，而且取高端：</b>能否守住 FY2027 水準無法判定，基準全守住。只守住一半是 {hb}，都沒守住是 {lo}。<br>"
            f"<b>矛盾：</b>用產能推，AI 封膠營收由 {k('AI 封膠 FY2026（產能推導）', al)} 億降到 {k('AI 封膠 FY2027（產能推導）', an)} 億；公司卻說會增加。<br>"
            f"<b>出口管制：</b>{JP_LAW}中國占營收 {pct(_in(m, 'cn_sh'), 0)}；只在保守情境假設少 {pct(_in(m, 'cn_cutC'), 0)}。三個情境都少是 {ca}。<br>"
            f"只看現金流折現是{rating(m.U(m.tp_dcf))}（{spct(m.U(m.tp_dcf), 0)}），只看同業是{rating(m.U(m.tp_cadj))}（{spct(m.U(m.tp_cadj), 0)}）。<b></b>")


def _twoway(m, un="美元"):
    """兩種估值方法各自的評等（讀模型，登錄為本頁計算）。"""
    U = m.U
    cr = m.calc("重點觀察", "加權目標價（同業比較不調整）", 0.5 * m.tp_dcf + 0.5 * m.tp_craw, "0.5 × 現金流折現 ＋ 0.5 × 同業比較（未調整）")
    a, b, c = rating(U(m.tp_dcf)), rating(U(m.tp_cadj)), rating(U(cr))
    return (f"兩種估值方法{'一致' if a == b else '不一致'}：只看現金流折現 {fmt(m.tp_dcf, 0)}（{spct(U(m.tp_dcf), 0)}，{a}）；只看同業比較 {fmt(m.tp_cadj, 0)}（{spct(U(m.tp_cadj), 0)}，{b}）；"
            f"同業不做歷史倍數調整時加權 {fmt(cr, 0)}（{spct(U(cr), 0)}，{c}）")


def _lite_deal(m):
    if not hasattr(m, "_deal"):
        mv = _other_px(m, "Marvell", "mrvl/dist/*邁威爾個股模型_v*.xlsx")
        m._deal = m.calc("重點觀察", "合併條件換算的每股價值（4.5 股 Marvell）", 4.5 * mv, "4.5 × Marvell 現價")
    return m._deal


def _lite_gap(m):
    """市場路徑以外的營收：採用比例降到多少會變放空（在「歸零」與基準之間直線內插）。回傳（臨界比例, 市場路徑 FY2028 營收, 公司預測, 基準營收）。"""
    if not hasattr(m, "_gap"):
        r = _B(m, "營收"); co = m.N("重點觀察", "公司自己的預測：FY2028 營收", "Recon", f"B{m.r('Recon', 'FY2028 營收 vs 公司自己的預測')}")
        v0 = _case(m, "歸零")[0]; dn = m.calc("重點觀察", "放空界線目標價", 0.75 * m.px, f"{m.px_cell} × 0.75")
        k = m.calc("重點觀察", "變成放空的採用比例", 0.4 * (dn - v0) / (m.tp - v0), "40% ×（放空界線 − 歸零時目標價）÷（目標價 − 歸零時目標價）")
        mk = m.calc("重點觀察", "上游市場路徑給的 FY2028 營收（約）", (r[3] - 0.4 * co) / 0.6, "（基準營收 − 40% × 公司預測）÷ 60%")
        m._gap = (k, mk, co, r[3])
    return m._gap


def _lite(m):
    d = _lite_deal(m); k, mk, co, r = _lite_gap(m)
    mt = m.N("重點觀察", "4.5 股 Marvell，用本庫 Marvell 目標價換算", "Val", f"B{m.r('Val', '換股比例 × MRVL 模型加權目標價')}")
    return (f"主要支撐是換股價值。4.5 股 Marvell 現在值 {fmt(d, 0)} 美元，比現價高 {pct(d / m.px - 1, 0)}；價差反映還沒過監管、還要等（推論）。</b>"
            f"它會跟著 Marvell 漲跌：用本庫的 Marvell 目標價換算只有 {fmt(mt, 0)}（{spct(mt / m.px - 1, 0)}）。<br>"
            f"<b>獨立估值把握低。</b>FY2028 營收，上游市場路徑只給約 {fmt(mk, 1)} 十億美元，公司自己的預測是 {fmt(co, 0)}；兩者的差距只採四成（假設），得 {fmt(r, 1)}，約為公司預測的 {pct(m.calc('重點觀察', '基準 FY2028 營收 ÷ 公司預測', r / co, 'PL 摘要 營收 ÷ Recon 公司預測'), 0)}。"
            f"差距的採用比例由四成降到約 {pct(k, 0)} 以下，評等就變放空。{_twoway(m)}。<b></b>")


def _lite_hook(m):
    """頁首第一句寫已簽併購與換股價值（取代通用橫幅），接著寫獨立估值在門檻上。"""
    _hook("lite")(m)
    def banner(name, key=""):
        d = _lite_deal(m); k = _lite_gap(m)[0]; g = _case(m, "毛利率走低案")
        return (f"<p><b>已簽併購，股價主要看換股價值：</b>每股換 4.5 股 Marvell，現在值 <b>{fmt(d, 0)} 美元</b>，比現價 {fmt(m.px, 0)}（{m.px_date}）高 {pct(d / m.px - 1, 0)}，也屬{rating(m.U(d))}。</p>"
                f"<p><b>獨立估值在門檻上，中立、放空都站得住，不宜單獨作為方向依據：</b>目標價 <b>{fmt(m.tp, 0)} 美元（{spct(m.up)}）</b>，{m.rate}；"
                f"公司預測與市場路徑的差距，採用比例由四成降到約 {pct(k, 0)} 以下，或毛利率走低（{fmt(g[0], 0)} 美元），就變{g[2]}。</p>")
    m.std_banner = banner
    return [("市場路徑以外的 CPO", "市場路徑以外的營收歸零", "市場路徑以外的營收 ×1.5", "市場路徑以外的營收 ×0／×1.5"),
            ("non-GAAP 毛利率 FY2027", "毛利率走低案", "毛利率走高案", "毛利率 低／高")]


def _aaoi_in(m, rows):
    """把列示的 AAOI 放回同業中位數時的加權目標價（其他不變）。"""
    import statistics
    v = [m.N("第 9 節", f"{str(m.wb.raw('Val', f'A{i}')).split('（')[0]} 前瞻本益比", "Val", f"C{i}") for i in rows]
    md = m.calc("第 9 節", "同業中位數（含 AAOI）", statistics.median(v), "Val 同業表五格或四格的中位數")
    x = m.calc("第 9 節", "同業中位數含 AAOI 的加權目標價", 0.5 * m.tp_dcf + 0.5 * m.tp_cadj * md / m.pe_peer, "0.5 × 現金流折現 ＋ 0.5 × 同業比較 × 新中位數 ÷ 現行中位數")
    return f"AAOI 只列示、不計入同業中位數：它的營收規模小得多，獲利剛轉正，倍數沒有參考性。放回去中位數是 {fmt(md, 1)} 倍，目標價 {fmt(x, 0)} 美元（{spct(m.U(x))}，{rating(m.U(x))}）。"


def _laser_repl(m, when, peers):
    """COHR、LITE 共用：同業倍數的算法與日期、已過時的待辦事項。"""
    p = m.std_pend()
    return [("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", f"（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；共識是 {when}的資料，都在最近一季財報之後）"),
            ("（用較早的前瞻每股盈餘按股價變動換算）", f"（收盤；共識每股盈餘是 {when}的資料）"),
            (f"{peers} 家同業前瞻本益比中位數", f"{peers - 1} 家同業（AAOI 只列示、不計入）前瞻本益比中位數"),
            (p[0], p[0][:p[0].index("Wattonomics v0.4.0")] + "兩層上游的量還沒對齊，所以兩個讀數並列。"),
            (p[1], f"<b>同業比較法的期間。</b>目標時點是股價日加 12 個月，用那之後 12 個月的每股盈餘（{fmt(m.eps_ntm, 1)} 美元），乘上同業現在的倍數；等於假設同業倍數一年後不變。全庫個股同一口徑。"),
            (p[2], f"<b>共識的日期。</b>市場共識目標價是 {m.cons_date} 的，不是現價日的資料；只作對照，不進目標價。")]


def _lite_repl(m):
    return _laser_repl(m, "11 月中到 12 月下旬", 5) + [("比公司揭露 8.67低 0%", "與公司揭露相同"), ("模型低 0%", "相同")]


def _cohr_repl(m):
    return _laser_repl(m, "11 月底到 12 月下旬", 4) + [("共識（四季加總）", "另一來源的四季加總（第一季財報前的舊資料）"), ("（負＝模型較低）", "（負＝模型較低；較高的那個是財報前的舊資料）")]


def _cohr_hook(m):
    _hook("cohr")(m)
    def banner(name, key=""):
        g = _case(m, "毛利率走低案")
        return (f"<p>Coherent 現價 {fmt(m.px, 0)} 美元（{m.px_date}），加權目標價 <b>{fmt(m.tp, 0)} 美元（{spct(m.up)}）</b>，{m.rate}。"
                f"<b>兩種估值方法方向相反，中立是平均出來的，把握低：</b>現金流折現 {fmt(m.tp_dcf, 0)}（{rating(m.U(m.tp_dcf))}），同業比較 {fmt(m.tp_cadj, 0)}（{rating(m.U(m.tp_cadj))}）。</p>"
                f"<p>毛利率走低案是 {fmt(g[0], 0)} 美元，會變{g[2]}。美國對中國的晶片出口管制法案預計 ⁢2027 年 1 月 1 日成為法律，公司曝險未揭露，影響沒有入模。</p>")
    m.std_banner = banner
    return [("non-GAAP 毛利率 FY2027", "毛利率走低案", "毛利率走高案", "毛利率 低／高"),
            ("Coherent 可插拔有效份額", "光模組份額走低案", "光模組份額走高案", "光模組份額 低／高")]


def _lite_watch(m):
    return ("⁢2027 年 2 月 9 日 Lumentum 股東會；美國聯邦貿易委員會 12 月 21 日發出的第二次資料要求何時結案；每季營收能否照模型續增（市場路徑以外的營收是假設）；毛利率能否守住五成以上。")


class SndkM(M):
    """SanDisk：PL 摘要的毛利率、營業利益 FY2025 沒有值（2025-02 分拆上市，模型沒有 FY2025 毛利），缺值回傳 None（頁上顯示「—」）。"""
    OPT = ("毛利率", "營業利益率")

    def summ(self, fig, scen, label, cols="CDEFG"):
        if label in self.OPT and cols[0] == "C":
            return [None] + super().summ(fig, scen, label, "DEFG")
        return super().summ(fig, scen, label, cols)


v01.SndkM = SndkM


class CbrsM(M):
    """Cerebras：PL 摘要的列名不同（核心營收合計、EPS（同 EBIT 口徑）、核心毛利率），改名讀取。"""
    summ_span = 33   # 情境區塊頂列下一列就是「項目」表頭，區塊較長
    MAP = {"營收": "核心營收合計", "EPS": "EPS（同 EBIT 口徑）", "毛利率": "核心毛利率"}

    VMAP = {"同業前瞻 P/B 中位數": "同業前瞻 P/S 中位數", "12 個月後的前瞻每股淨值": "12 個月後的前瞻營收（情境加權）", "同業與前瞻 P/B": "同業與前瞻 P/S"}

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        # 同業比較用股價營收比（P/S）× 12 個月後前瞻營收 ÷ 稀釋股數；上市未滿一年，沒有十年倍數，不做歷史倍數調整
        rv = self.eps_ntm
        sh = self.N("估值", "評價用稀釋股數（十億股）", "Val", f"B{self.r('Val', '評價用稀釋股數', after=self.r('Val', '同業前瞻 P/S 中位數'))}")
        self.rev_ntm = rv
        self.eps_ntm = self.calc("估值", "12 個月後前瞻每股營收（情境加權）", rv / sh, "Val 12 個月後的前瞻營收（情境加權）÷ 評價用稀釋股數")
        self.pb, self.mult, self.per, self.PX = False, "股價營收比", "每股營收", "P/S"
        self.noadj = True

    def r(self, sheet, label, *a, **k):
        if sheet == "Val":
            label = self.VMAP.get(label, label)
        # Coord 的兩讀數模型註明「不適用」（不讀 Siliconomics 產業量，兩欄相同）：當作沒有另一側讀數
        assert not (sheet == "Coord" and label.startswith("加權目標價")), (sheet, label, "兩讀數不適用")
        return super().r(sheet, label, *a, **k)

    def val_t3(self):
        """表 3：同業股價營收比（沒有十年倍數，不做歷史倍數調整）。"""
        N, S, r = self.N, self.S, self.r
        p0, p1 = r("Val", "同業與前瞻 P/S"), r("Val", "同業前瞻 P/S 中位數")
        peers = [(re.sub(r"（.*", "", S("表3", f"同業 {j}", "Val", f"A{j}")), N("表3", f"同業前瞻股價營收比 {j}", "Val", f"C{j}")) for j in range(p0 + 1, p1) if isinstance(self.raw("Val", f"C{j}"), float)]
        self.peer_date = S("表3", "同業資料日", "Val", f"D{p0 + 1}")
        prow = [[nm, fmt(v, 1)] for nm, v in peers] + [["中位數", fmt(self.pe_peer, 1)]]
        return tcard("t3", "表 3", "同業比較：同業現在幾倍？",
                     f"{len(peers)} 家 AI 運算晶片同業的前瞻股價營收比中位數 <b>{fmt(self.pe_peer, 1)} 倍</b>，乘上 Cerebras 12 個月後（日曆年 2028 年）的前瞻營收（情境加權 {fmt(self.rev_ntm, 2)} {self.munit}）、除以稀釋股數，得 <b>{fmt(self.tp_cadj, self.pd)} {self.unit}</b>；{self.P}上市未滿一年，沒有十年倍數，模型<b>不做歷史倍數調整</b>。",
                     table(["公司", "前瞻股價營收比（倍）"], prow), f"同業資料日 {self.peer_date}（倍數取自資料商彙整的賣方營收預估，屬利害關係方的數字）。同業比較用的營收是 12 個月後起算的一年，同業倍數是現在起算的一年，兩者差一年；同業都是已大量獲利的公司，Cerebras 2026 年仍虧損。", "Val 同業表（0.2 節）。")

    def sec_rev(self):
        """反向 DCF：基準情境的模型企業價值為負，「企業價值要放大幾倍」不適用；改列營業利益率、營收倍數與折現率三項，另列同業比較所需倍數。"""
        N, r = self.N, self.r
        iw = N("表4", "現價隱含的折現率（搜尋下限）", "RevDCF", f"B{r('RevDCF', '現價隱含的 WACC')}")
        im = N("表4", "現價隱含的營業利益率", "RevDCF", f"B{r('RevDCF', '現價隱含的 EBIT 率')}"); mm = N("表4", "模型的等效營業利益率", "RevDCF", f"B{r('RevDCF', '模型：基準的等效 EBIT 率')}")
        ir = N("表4", "現價隱含的營收倍數", "RevDCF", f"B{r('RevDCF', '現價隱含的營收倍數')}")
        r28 = N("表4", "現價隱含的 2028 年營收", "RevDCF", f"B{r('RevDCF', '現價隱含的 FY2028 營收')}"); m28 = N("表4", "模型 2028 年營收（基準）", "RevDCF", f"B{r('RevDCF', '模型：FY2028 營收（情境 B')}")
        ev = N("表4", "模型企業價值（基準）", "RevDCF", f"B{r('RevDCF', '模型企業價值 EV')}"); evn = N("表4", "支持現價所需的企業價值", "RevDCF", f"B{r('RevDCF', '支持現價所需的企業價值')}")
        ps = N("表4", "只看同業比較：支持現價所需的股價營收比", "RevDCF", f"B{r('RevDCF', '只看 Comparable：支持現價所需的前瞻 P/S')}")
        self.iw, self.ir, self.im, self.mm, self.iev, self.rev_bound, self.rev_span = iw, ir, im, mm, None, True, "2028–2032"
        rv = [["折現率", pct(self.wacc, 1), f"壓到搜尋下界 {pct(iw, 1)} 仍不夠"], ["2028–2032 年等效營業利益率（按現值貢獻加權）", pct(mm, 1), pct(im, 1)], ["2028–2032 年營收", "1 倍", f"{fmt(ir, 2)} 倍"],
              ["只看同業比較：所需的股價營收比", f"{fmt(self.pe_peer, 1)} 倍", f"{fmt(ps, 1)} 倍"]]
        t4 = card("t4", "表 4", "股價要成立，哪一項要變成多少？",
                  f"基準情境的現金流折現企業價值是 {fmt(ev, 2)} {self.munit}（擴建期的自由現金流為負，近乎抵掉終值），現價要的是 {fmt(evn, 1)} {self.munit}，所以「企業價值要放大幾倍」不適用。"
                  f"以基準情境倒推：<b>折現率即使由 {pct(self.wacc, 1)} 壓到搜尋下界 {pct(iw, 1)} 也不夠</b>；只剩兩條路：等效營業利益率由 {pct(mm, 1)} 升到 {pct(im, 1)}，或 2028–2032 年每年營收是模型的 <b>{fmt(ir, 1)} 倍</b>（2028 年營收 {fmt(r28, 0)} 對模型 {fmt(m28, 1)} {self.munit}）。"
                  f"同業比較那一半反而不難：只看同業比較，支持現價只要 {fmt(ps, 1)} 倍股價營收比，低於同業中位數 {fmt(self.pe_peer, 1)} 倍。",
                  table(["要改的那一項", "模型", "現價隱含"], rv),
                  "每次只改一項，求基準情境的現金流折現每股價值等於現價（折回評價日）；營業利益率與營收只調整 2028–2032 年，2027 年不動。營業利益口徑是模型反向 DCF 頁的「營業利益 EBIT（扣股票薪酬）」。", "RevDCF 各反解列；Val 折現率。")
        return sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

    def eps_take(self):
        """圖 5 重點句：模型沒有 FY2025 每股盈餘（只列可得的實績項目），從 2026 年起寫。"""
        A, B, Cc = self.eps3()
        self.eA, self.eB, self.eC = A, B, Cc
        gs = lambda k: f"（{spct(self.calc('圖5', f'基準每股盈餘 {2025 + k + 1} 年增', B[k + 1] / B[k] - 1, f'PL 摘要 EPS FY{2025 + k + 1} ÷ FY{2025 + k} − 1'), 0)}）" if B[k] > 0 and B[k + 1] > 0 else "（前一年或當年為虧損，不列年增）"
        return (f"基準情境：2026 年 {fmt(B[1], self.ed)} → 2027 年 {fmt(B[2], self.ed)}{gs(1)}→ 2028 年 <b>{fmt(B[3], self.ed)} {self.unit}</b>{gs(2)}→ 2029 年 {fmt(B[4], self.ed)}{gs(3)}（模型沒有 2025 年的每股盈餘）。"
                f"2028 年樂觀 {fmt(A[3], self.ed)}、保守 {fmt(Cc[3], self.ed)} {self.unit}。")

    def N(self, fig, label, sheet, cell):
        if str(self.raw(sheet, cell)).startswith("不適用"):   # 模型標「不適用」的格（例如企業價值為負時的終值占比）：頁上顯示「—」
            return None
        return super().N(fig, label, sheet, cell)

    def summ(self, fig, scen, label, cols="CDEFG"):
        lab = self.MAP.get(label, label)
        if cols[0] == "C":   # FY2025 實績只列可得項目：缺值回傳 None（頁上顯示「—」）
            try:
                return super().summ(fig, scen, lab, cols)
            except KeyError:
                return [None] + super().summ(fig, scen, lab, cols[1:])
        return super().summ(fig, scen, lab, cols)


v01.CbrsM = CbrsM



# ───── 任務 C14（2026-12-19）：重點觀察「為什麼看多／看空」的文字（數字一律由模型讀出） ─────
def _dn(m):
    return f"往下到{m.dn_b[0]}只要目標價少 {pct(1 - m.dn_b[1] / m.tp, 1)}"


def _cbrs(m):
    mw = _B(m, "平均計費 MW", cols="DEFG"); rv = _B(m, "營收"); gm = _B(m, "毛利率"); om = _B(m, "營業利益率")
    A_, B_, C_ = m.dcfS
    V = lambda lb, name: m.N("重點觀察", name, "Val", f"B{m.r('Val', lb)}")
    T = lambda lb, name: m.S("重點觀察", name, "Val", f"B{m.r('Val', lb)}")
    k, tg, ug = V("毛利率差距打折係數", "毛利率差距打折係數"), V("同業倍數依毛利率差距打折：加權目標價", "毛利率差距打折時的加權目標價"), V("同業倍數依毛利率差距打折：上檔空間", "毛利率差距打折時的上檔")
    rg = T("同業倍數依毛利率差距打折：評等", "毛利率差距打折時的評等"); pg = V("晶片同業 2027 年毛利率中位數", "同業毛利率")
    rd, rc = T("只看現金流折現：評等", "只看現金流折現的評等"), T("只看同業比較：評等", "只看同業比較的評等")
    ud, uc = V("只看現金流折現：上檔空間", "只看現金流折現的上檔"), V("只看同業比較：上檔空間", "只看同業比較的上檔")
    g = m.calc("重點觀察", "到放空與中立分界的目標價變動", 0.75 * m.px / m.tp - 1, f"0.75 × {m.px_cell} ÷ {m.tp_cell} − 1")
    nb = f"評等貼近分界：目標價再{'高' if g > 0 else '低'} {pct(abs(g), 1)} 就變成{'中立' if g > 0 else '放空'}。" if abs(g) < 0.05 else ""
    ep, da = _B(m, "EPS"), m.summ("重點觀察", "B", "折舊攤銷合計", "DEFG")
    q = m.calc("重點觀察", "同業比較目標價 ÷ 基準 2028 年每股盈餘", m.tp_cadj / ep[3], "同業比較目標價 ÷ PL 情境 B FY2028 EPS")
    a1, a1u = V("認股權證讀法甲：本公司與同業都不計尚未歸屬的客戶認股權證：加權目標價", "認股權證兩邊都不計的目標價"), V("認股權證讀法甲：本公司與同業都不計尚未歸屬的客戶認股權證：上檔空間", "認股權證兩邊都不計的上檔")
    return ((f"股價不便宜，中立或放空取決於雲端營收該不該用晶片公司的倍數。" if rg != m.rate else "股價不便宜，雲端營收若不能用晶片公司的倍數，上檔還會更差。") + f"</b>不打折是 {fmt(m.tp, 0)} 美元（{spct(m.U(m.tp))}，{m.rate}）；依毛利率差距打折（本公司 {pct(gm[3], 0)}、同業約 {pct(pg, 0)}，乘 {fmt(k, 2)}）是 {fmt(tg, 0)} 美元（{spct(ug)}，{rg}）。"
            f"<br><b>成長已經算進去：</b>基準情境 2028 年營收 {fmt(rv[3], 1)} 十億美元（平均計費 {fmt(mw[3], 0)} MW，對齊季報揭露的合約認列時程）。現金流折現只值 {fmt(m.tp_dcf, 0)} 美元，連樂觀情境 {fmt(A_, 0)} 也低於現價。"
            f"<br><b>2028 年獲利不是常態：</b>每股盈餘 2028 年 {fmt(ep[3], 2)} → 2029 年 {fmt(ep[4], 2)} 美元。折舊滿一年，由 {fmt(da[2], 1)} 升到 {fmt(da[3], 1)} 十億美元，毛利率由 {pct(gm[3], 0)} 回到 {pct(gm[4], 0)}。"
            f"<br><b>兩種估值方法不一致：</b>只看現金流折現是{rd}（{spct(ud)}），只看同業比較是{rc}（{spct(uc)}）；後者等於 2028 年每股盈餘的 {fmt(q, 0)} 倍。"
            f"<br><b>客戶認股權證：</b>本公司與 AMD 同一規則計入；兩邊都不計是 {fmt(a1, 0)} 美元，{rating(a1u)}。<b>")


def _cbrs_fix(m):
    """Cerebras：橫幅與方塊並列「同業倍數依毛利率差距打折」的結果；基準 2027 年每股盈餘為負時不寫本益比；同業比較那一半的難易補上前提。"""
    _negfix("cbrs")(m)
    fin = m.finish
    def finish(title, sub, banner, tiles, obs, body, argv):
        V = lambda lb, nm: m.N("橫幅", nm, "Val", f"B{m.r('Val', lb)}")
        tg, ug = V("同業倍數依毛利率差距打折：加權目標價", "毛利率差距打折時的加權目標價"), V("同業倍數依毛利率差距打折：上檔空間", "毛利率差距打折時的上檔")
        rg = m.S("橫幅", "毛利率差距打折時的評等", "Val", f"B{m.r('Val', '同業倍數依毛利率差距打折：評等')}")
        near = abs(0.75 * m.px / m.tp - 1) < 0.05
        edge = f"<b>在門檻上，{m.rate}與{rg}都站得住，不宜單獨作為方向依據。</b>" if rg != m.rate else "<b>在門檻上，不宜單獨作為方向依據。</b>" if near else ""
        banner = f"<p>{edge}目標價 <b>{fmt(m.tp, 0)} 美元（{spct(m.U(m.tp))}）</b>，{m.rate}；同業倍數依毛利率差距打折是 {fmt(tg, 0)} 美元（{spct(ug)}），{rg}。只看現金流折現 {fmt(m.tp_dcf, 0)}、只看同業比較 {fmt(m.tp_cadj, 0)}，兩種方法差很遠。最沒有把握的是每 MW 資本支出（公司沒有揭露）與 2028 年上線的 MW。</p>"
        tiles = [tuple(t) for t in tiles] + [("同業倍數打折時", fmt(tg, 0), "美元", f"{spct(ug)}，{rg}")]
        nn = lambda t: re.sub(r"現價是(基準情境)? ?2027 年(每股盈餘)?的 [−-][\d,.]+ 倍", r"\1 2027 年仍小幅虧損，本益比不適用", t) if isinstance(t, str) else t
        body = nn(body).replace("同業比較那一半反而不難：", "同業比較那一半看似不難，前提是毛利率較低的雲端營收也配得上晶片公司的倍數：").replace("（用較早的前瞻每股營收按股價變動換算）", "（營收共識取自各同業最近一次財報後）").replace("同業倍數是用較早的前瞻每股營收按股價變動換算", "同業營收共識為 12 月上中旬資料，每週只換股價")
        return fin(title, sub, banner, tiles, [nn(o) for o in obs], body, argv)
    m.finish = finish
    return ()


def _nanya(m):
    um, no = _r08(m, _UM), _r08(m, _NO)
    return (f"獲利 2027 年見頂，現價又比同業貴：現價是 2027 年每股盈餘的 {fmt(_pe(m), 1)} 倍，同業中位數 {fmt(m.pe_peer, 1)} 倍。</b>"
            f"<b>這個評等靠歷史倍數係數 {fmt(m.rm, 2)} 撐著：</b>它假設市場會像過去十年那樣，給南電比同業高的倍數；拿掉就是 {no[0]}。"
            f"<b>什麼情況會更高：</b>同業倍數由欣興決定。欣興改用我們自己的獲利估計是 {fmt(um[3], 1)} 倍，南電是 {um[0]}{"，離買進只差一點" if 0.2 < m.U(um[2]) <= 0.25 else ""}。{_cons27(m)}"
            f"{_two_sub(m)}<b>")


def _delta(m):
    """v0.6.0（2026-12-25）：少數股權改為同一口徑；兩種一致算法並列讀 Val 0.6 節。"""
    a = _B(m, "AI 電源營收"); e = _B(m, "EPS")
    q = m.r("Val", "0.6 少數股權")
    alt = m.N("重點觀察", "少數股權兩邊都用市價的加權目標價", "Val", f"B{q + 7}"); au = m.calc("重點觀察", "少數股權兩邊都用市價的上檔", alt / m.px - 1, f"Val!B{q + 7} ÷ {m.px_cell} − 1")
    rd, rc = rating(m.U(m.tp_dcf)), rating(m.U(m.tp_cadj)); raw = m.calc("重點觀察", "不做歷史倍數調整的加權目標價", (m.tp_dcf + m.tp_craw) / 2, "（現金流折現＋未調整同業比較）÷ 2")
    return (f"獲利還在成長，但股價已經反映。AI 電源營收基準情境 2026 年 {fmt(a[1] * 10, 0)} → 2028 年 {fmt(a[3] * 10, 0)} 億元，每股盈餘 2027 年 {fmt(e[2], 1)} → 2028 年 {fmt(e[3], 1)} → 2029 年 {fmt(e[4], 1)} 元，2029 年不再成長；現價是 2027 年每股盈餘的 {fmt(_pe(m), 1)} 倍，同業中位數 {fmt(m.pe_peer, 1)} 倍。</b>"
            f"<br><b>兩種估值方法{'一致' if rd == rc else '不一致'}：</b>只看現金流折現 {fmt(m.tp_dcf, 0)} 元是{rd}（{spct(m.U(m.tp_dcf))}）；只看同業 {fmt(m.tp_cadj, 0)} 元是{rc}；同業比較不做歷史倍數調整時，加權 {fmt(raw, 0)} 元是{rating(m.U(raw))}。"
            f"<br><b>台達泰國怎麼算：</b>少數股東的部分與自己持有的六成用同一把尺（都用現金流折現）；兩邊都改用市價，目標價是 {fmt(alt, 0)} 元（{spct(au)}，{rating(au)}）。<b>")


def _sndk(m):
    import nandnote as NN
    e = _B(m, "EPS"); r = _B(m, "營收"); n = _B(m, "淨利")
    A, B, C = (m.N("重點觀察", f"情境 {s} 現金流價值", "Val", f"{c}{m.dcfS_row}") for s, c in zip("ABC", "BCD"))
    tpC = NN.snap_C(m); j = m.r("Sens", "已簽保底長約")
    off, full = m.N("重點觀察", "完全不計長約的目標價", "Sens", f"E{j}"), m.N("重點觀察", "長約全額履約的目標價", "Sens", f"F{j}")
    lt = m.calc("重點觀察", "長約對目標價的貢獻", m.tp / off - 1, "加權目標價 ÷ 不計長約 − 1")
    rpo = m.N("重點觀察", "已簽最低合約營收", "In", f"E{m.r('In', 'lta_rpo', exact=True)}")
    dn = m.calc("重點觀察", "基準淨利 FY2028 ÷ FY2027 − 1", n[3] / n[2] - 1, "PL 摘要 淨利")
    dr = m.calc("重點觀察", "基準營收 FY2029 ÷ FY2027 − 1", r[4] / r[2] - 1, "PL 摘要 營收")
    card_, L = NN.lines(m, tpC, "長約三列是模型整本重算；「底價不隨成本下降」是假設，底價條款沒有讀到原文。", [("已簽保底長約完全不計", off), ("已簽保底長約全額履約", full), ("長約底價固定在簽約時、不隨成本下降", m.N("重點觀察", "底價不隨成本下降的目標價", "Sens", f"F{m.r('Sens', '長約底價固定')}"))],
                        "長約不是評等的關鍵。")
    m.t2b = card_
    c = L["價格落在保守情境（三情境權重全給保守）"]
    return (f"獲利高峰就在眼前，股價也已反映。基準情境營收 FY2027 {fmt(r[2], 1)} → FY2029 {fmt(r[4], 1)} 十億美元（{spct(dr, 0)}），淨利 FY2028 起減少（{spct(dn, 0)}）。</b>"
            f"<br><b>市場怎麼定價：</b>現價只有 FY2027 每股盈餘的 {fmt(_pe(m), 1)} 倍，落在保守與基準情境之間（{fmt(C, 0)}～{fmt(B, 0)} 美元），已預期 NAND 價格回落（推論）。"
            f"<br><b>我們差在哪裡：</b>差不多，所以{m.rate}。有底價的長約 {fmt(rpo, 1)} 十億美元已入模，只在市場價低於底價時補差額，目標價只多 {pct(lt, 1)}。"
            f"<br><b>風險：</b>{NN.SHORT}{fmt(c[0], 0)} 美元（{spct(c[1], 0)}），{c[2]}。<b>")


def _cohr(m):
    r = _B(m, "營收"); g = _B(m, "毛利率"); w7 = m.calc("重點觀察", "加權目標價（現金流折現權重 70%）", 0.7 * m.tp_dcf + 0.3 * m.tp_cadj, "0.7 × 現金流折現 ＋ 0.3 × 同業比較")
    P = lambda y: m.N("重點觀察", f"PhotonLink 與長約營收 日曆年 20{y}（基準）", "In", f"E{m.r('In', f'ph_{y}', exact=True)}")
    return (f"成長是真的，但擴產也很花錢，兩邊大致抵掉。</b>基準營收 FY2027 {fmt(r[2], 1)}（照公司全年指引）→ FY2028 {fmt(r[3], 1)} 十億美元，毛利率升到 {pct(g[3], 1)}；資本支出也照第一季實際水準上調。<br>"
            f"<b>五年 200 億美元長約只放進一部分：</b>PhotonLink 與長約合計 \u20602028 年 {fmt(P(28), 1)}、\u20602029 年 {fmt(P(29), 1)} 十億美元，低於長約平均每年 4.0；公司沒有給逐年金額。<br>"
            f"{_twoway(m)}。現金流折現權重提高到七成是 {fmt(w7, 0)}（{spct(m.U(w7), 1)}，{rating(m.U(w7))}）。<b></b>")


def _fabrinet(m):
    d = _B(m, "資料中心"); x1 = _B(m, "DCI"); x2 = _B(m, "HPC"); e = _B(m, "EPS")
    dh = m.calc("重點觀察", "DCI＋HPC FY2028（基準）", x1[3] + x2[3], "PL 摘要 DCI＋HPC")
    M = lambda n, c: m.N("重點觀察", n, "Method", c); R = lambda n, c: m.S("重點觀察", n, "Method", c)
    now, sh = M("現在的實際溢價", "B19"), M("變成放空的係數", "B22"); n1, u1, r1 = M("用現在溢價的目標價", "B9"), M("用現在溢價對現價", "C9"), R("用現在溢價的評等", "D9")
    n0, nu, r0 = M("不加歷史溢價的目標價", "B8"), M("不加歷史溢價對現價", "C8"), R("不加歷史溢價的評等", "D8"); c0 = M("只看同業比較對現價", "C6"); d0 = M("只看現金流折現對現價", "C5")
    p2 = m.N("重點觀察", "Pillar Two 補充稅率", "In", f"E{m.r('In', 'p2', exact=True)}")
    alts = [x for x in (r1, r0) if x != m.rate]
    gate = f"在門檻上，{m.rate}與{alts[0]}都站得住，不宜單獨作為方向依據。" if alts else f"評等{m.rate}，換溢價算法也不變。"
    m.gate = gate if alts else ""
    return (f"{gate}</b>差別只在 Fabrinet 的本益比能比代工同業高多少：照十年平均是 {fmt(m.rm, 2)} 倍（模型採用），是{m.rate}；市場現在只給 {fmt(now, 2)} 倍，目標價 {fmt(n1, 0)} 美元（{spct(u1, 0)}），是{r1}；完全不給是 {fmt(n0, 0)} 美元（{spct(nu, 0)}），是{r0}。分界在 {fmt(sh, 2)} 倍。"
            f"<br><b>成長是真的，但現價已經付過了：</b>基準情境資料中心營收 FY2027 {fmt(d[2], 2)} → FY2028 {fmt(d[3], 2)} 十億美元（其中 DCI 與 HPC {fmt(dh, 2)}），"
            f"每股盈餘 {fmt(e[2], 2)} → {fmt(e[3], 2)} 美元，FY2029 {'不再成長' if e[4] < e[3] else '仍成長'}（{fmt(e[4], 2)}）；現價是 FY2027 每股盈餘的 {fmt(_pe(m), 1)} 倍，代工同業中位數只有 {fmt(m.pe_peer, 1)} 倍。"
            f"<br><b>兩種方法不一致：</b>只看現金流折現是{R('只看現金流折現的評等', 'D5')}（{spct(d0, 0)}），只看同業比較（加歷史溢價）是{R('只看同業比較的評等', 'D6')}（{spct(c0, 0)}）。"
            f"兩種方法都已扣 Pillar Two 全球最低稅的補充稅（稅前的 {pct(p2, 1)}，公司公布的非 GAAP 每股盈餘不含）。<b>")


def _repl_fabrinet(m):
    import __main__ as S_
    N = lambda n, c: m.N("表2b", n, "Method", c)
    b, s = N("係數高於這個值是買進", "B21"), N("係數低於這個值是放空", "B22")
    return [S_._insert_t2b(m, [(4, "兩法各半（模型採用）"), (5, "只看現金流折現"), (6, "只看同業比較（加歷史溢價）"), (7, "只看同業比較（不加溢價）"), (8, "不加歷史溢價，兩法各半"), (9, "溢價用市場現在給的倍數"), (10, "溢價用最近三個年度的平均"), (11, "同業比較不扣 Pillar Two（前版口徑）"), (12, "資本支出一直維持近期比例"), (13, "HPC 用自研晶片的顆數係數")],
                              f"評等取決於 Fabrinet 能比代工同業享有多高的本益比：高於 {fmt(b, 2)} 倍是買進、低於 {fmt(s, 2)} 倍是放空。現金流折現低，是因為 FY2028 之後營收與每股盈餘不再成長。"),
            (S_.PEER_OLD, "（倍數＝收盤 ÷ 未來 12 個月每股盈餘，四家都是財報後的值；Jabil 由公司 2026-12-16 上修後的展望與換算的 FY2028 共識推得）"),
            ("（用較早的前瞻每股盈餘按股價變動換算）", "（每股盈餘：四家都是財報後的值，Jabil 為推導）"),
            ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "；預設：下次全面更新時重抓共識目標價。"),
            ("CY2028–29 顆數乘 In 頁 um28_B／um29_B", "CY2028–29 顆數打折"), ("CY2028–29 顆數乘 In 頁 um28_C／um29_C", "CY2028–29 顆數打折更多"),
            ("每一條的名稱寫「前者／後者」兩個設定，", "「計入 Pillar Two 補充稅」是把公司公布口徑的每股盈餘改成扣稅後；目標價的兩種方法都已經扣了這筆稅，不會再往下。每一條的名稱寫「前者／後者」兩個設定，")]


def _amkr(m):
    a = _B(m, "AI 先進封裝"); e = _B(m, "EPS"); g = _B(m, "毛利率")
    own = m.N("重點觀察", "Amkor 現價 ÷ 共識未來 12 個月每股盈餘", "Val", f"B{m.r('Val', '前瞻 P/E（現價 ÷ 共識未來 12 個月 EPS）')}")
    judge(own < m.pe_peer < own * m.rm * 1.5, f"「現在 Amkor 比同業還低」：{own:.1f}、{m.pe_peer:.1f} 倍")
    return (f"獲利成長不夠快。</b>亞利桑那啟動成本把 2027 年毛利率壓到 {pct(g[2], 1)}；AI 先進封裝 2026 年 {fmt(a[1], 0)} → 2028 年 {fmt(a[3], 0)} 百萬美元，通訊（Apple 為主）停滯。"
            + _pk_two(m, "美元") + f"同業比較加了歷史溢價（過去十年是同業的 {fmt(m.rm, 2)} 倍），但現在 Amkor 只有 {fmt(own, 1)} 倍，比同業的 {fmt(m.pe_peer, 1)} 倍還低。"
            f"<b>最敏感的假設：</b>新增營收轉成現金毛利的比率（基準 45%）：40% 是 {_pk_r(m, '現金毛利率 40%', '美元')}，2026 年實測的 58% 是 {_pk_r(m, '現金毛利率 58%', '美元')}。"
            f"<b>同業裡的弱點：</b>決定中位數的矽格是財報前舊值（{fmt(m.pe_peer, 1)} 倍）；改用投顧估計（8.9 倍）是 {_pk_r(m, '矽格', '美元')}。<b>")


def _pcb_repl(a, b, c):
    """勝宏、味之素（2026-12-25 第二輪）：同業倍數已換成財報後共識；目標時點由股價日自動算，口徑疑點已由主線裁定。"""
    return [("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", a), ("（用較早的前瞻每股盈餘按股價變動換算）", b),
            ("共識目標價與外部預估不是現價日的資料；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", c),
            ("預設：一併交方法與規格線檢查。", "這是全庫統一的做法：目標價看 12 個月後，所以用那時起算的一年；起算日由股價日自動算。")]


def _ajinomoto(m):
    f_ = _B(m, "ファンクショナルマテリアルズ"); r_ = _B(m, "營收"); s_ = _B(m, "FM 事業利益 ÷ 事業利益"); a = _B(m, "其中 AI 用", cols="DEFG"); e = _B(m, "EPS")
    fs = m.calc("重點觀察", "FM 營收 ÷ 營收 FY2027（基準）", f_[2] / r_[2], "PL 摘要 FM ÷ 營收")
    q, cp = (m.blk("重點觀察", "B", lab) for lab in ("ABF 需求量指數（以", "可出貨量上限"))
    d = [None, None] + [m.calc("重點觀察", f"ABF 需求量 ÷ 可出貨量上限 {y}（基準）", q[k] / cp[k], "PL 情境 B 需求量指數 ÷ 上限") for k, y in ((1, "FY2027"), (2, "FY2028"))]
    fo = m.N("重點觀察", "加權目標價（同業只用食品 6 家）", "Val", f"B{m.r('Val', '加權目標價（同業只用食品 6 家）')}")
    lo, hi = (m.N("重點觀察", f"加權目標價：{t}", "Val", f"B{m.r('Val', '加權目標價：' + t)}") for t in ("中位數往下移一家", "中位數往上移一家"))
    m.fo = fo
    return (f"<b>在門檻上，中立與放空都站得住，不宜單獨作為方向依據。</b>AI 曝險只在 ABF 增層膜：機能材料事業（FM）FY2027 占營收 {pct(fs, 0)}、占事業利益 {pct(s_[2], 0)}。基準情境 AI 用 ABF FY2027 {fmt(a[2], 1)} → FY2028 {fmt(a[3], 1)} 十億日圓；{'沒有成長' if a[3] <= a[2] * 1.02 else '成長不快'}不是因為產能不夠（需求只到出貨上限的 {pct(d[3], 0)}），是顆數只剩原始規劃的 {pct(_in(m, 'um28_B'), 0)}、價格再打 95 折。"
            f"現價是 FY2027 每股盈餘的 {fmt(_pe(m), 1)} 倍，同業中位數 {fmt(m.pe_peer, 1)} 倍。{_two(m)}"
            f"離放空只差 {pct(1 - m.dn_b[1] / m.tp, 1)}。同業用食品 6 家＋電子材料 5 家是中立；兩邊都只用食品 6 家是 {fmt(fo, 0)} 日圓（{spct(m.U(fo))}，{rating(m.U(fo))}）。"
            f"決定中位數的東京應化用財報前舊值；換成上下相鄰的一家，目標價是 {fmt(lo, 0)}～{fmt(hi, 0)} 日圓，{_same2(m, lo, hi)}。")


def _ajinomoto_hook(m):
    """同業名單 11 家分在 Val 兩處（食品 6 家在上方同業表、電子材料 5 家在第 7 節）：表 3 補上後 5 家並改家數。"""
    _M["ajinomoto"] = m
    fin = m.finish

    def finish(title, sub, banner, tiles, obs, body, argv):
        j0 = m.r("Val", "電子材料同業與前瞻 P/E") + 1
        trs = [(re.sub(r"（.*", "", m.S("表3", f"同業 {j}", "Val", f"A{j}")), m.N("表3", f"同業前瞻本益比 {j}", "Val", f"C{j}")) for j in range(j0, j0 + 5)]
        k = re.search(r"<tr>(?:(?!</tr>).)*中位數(?:(?!</tr>).)*</tr>", body[body.index("同業現在幾倍"):], re.S)
        row = k.group(0)
        new = "".join(re.sub(r"(<td[^>]*>)[\d.]+(</td>)", lambda q: q[1] + fmt(v, 1) + q[2], row.replace("中位數", nm)) for nm, v in trs)
        assert body.count(row) == 1 and body.count("6 家同業前瞻本益比中位數") == 1, (row, body.count(row))
        body = body.replace(row, new + row).replace("6 家同業前瞻本益比中位數", "11 家同業（食品 6 家、電子材料 5 家）前瞻本益比中位數").replace("（十年比值只用有足夠年數的 11 家同業）", "（十年比值用同一份 11 家名單）")
        assert banner.count("味之素現價") == 1, banner
        banner = banner.replace("味之素現價", f"在門檻上，中立與放空都站得住，不宜單獨作為方向依據：離放空只差 {pct(1 - m.dn_b[1] / m.tp, 1)}，同業只用食品公司就是 {fmt(m.fo, 0)} 日圓、{rating(m.U(m.fo))}。味之素現價")
        return fin(title, sub, banner, tiles, obs, body, argv)
    m.finish = finish
    return ()


def _v08(m, k, c):
    """Val 頁 0.8 節（ASML、Lam）：第 k 列的 c 欄（B 係數、C 目標價、D 相對現價、E 評等）。"""
    r = m.r("Val", "0.8 相對倍數係數") + 2 + k
    return (m.S if c == "E" else m.N)("表2b", m.raw("Val", f"A{r}") + {"B": " 係數", "C": " 目標價", "D": " 相對現價", "E": " 評等"}[c], "Val", f"{c}{r}")


def _v08t(m, k, un):
    return f"{fmt(_v08(m, k, 'C'), 0)} {un}（{spct(_v08(m, k, 'D'))}，{_v08(m, k, 'E')}）"


def _v08_card(m, note, extra="", how=""):
    nm = ["兩法各半，係數用十年中位數（模型採用）", "兩法各半，係數用近三年平均", "兩法各半，係數用最近一年", "兩法各半，係數用現在的倍數", "兩法各半，不做歷史倍數調整", "只看現金流折現", "只看同業比較（乘十年係數）", "只看同業比較（不乘係數）"]
    b = [None if i == 5 else _v08(m, i, "B") for i in range(8)]
    trs = [[n, "—" if b[i] is None else fmt(b[i], 2), fmt(_v08(m, i, "C"), 0), spct(_v08(m, i, "D")), _v08(m, i, "E")] for i, n in enumerate(nm)]
    lead = f"不一致：只看現金流折現是<b>{trs[5][4]}</b>（{trs[5][3]}），只看同業比較乘係數是<b>{trs[6][4]}</b>（{trs[6][3]}）、不乘係數是<b>{trs[7][4]}</b>（{trs[7][3]}）。{note}"
    return ("@before:t2", card("t2b", "表 2b", "兩種估值方法一不一致？歷史倍數怎麼取？", lead, table(["讀法", "係數", f"目標價（{m.unit}）", "相對現價", "照評等規則"], trs) + extra,
                               "係數＝本公司前瞻本益比 ÷ 同業中位數。第一列是模型採用的值；其餘只換係數或只看一種方法，每股盈餘、同業中位數與現金流折現不變。" + how, "Val 頁 0.8 節、0.5 節。"))


_NTM2 = (("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘）"),
         ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "；同業倍數已改用最新收盤與未來 12 個月共識每股盈餘。預設：下次全面更新時重抓共識目標價。"),
         ("本頁讀的是重建後的模型；", "本頁讀的是用 Siliconomics v0.26 與設備市場 v0.2 重建後的模型；"))


_LAW = "美國限制對中國出售晶圓設備的法案已過國會，總統說不簽但讓它生效，預計 ⁠2027 年 1 月 1 日成為法律，約 5 月底到 8 月底上路。"


def _v09(m, lb, c="D"):
    """Val 頁 0.9 節（同業取捨）：標籤 lb 那一列的 c 欄（B 中位數、C 係數、D 目標價、E 相對現價、F 評等）。"""
    r = m.r("Val", lb, after=m.r("Val", "0.9 同業取捨"))
    return (m.S if c == "F" else m.N)("表2c", lb + {"B": " 同業中位數", "C": " 係數", "D": " 目標價", "E": " 相對現價", "F": " 評等"}[c], "Val", f"{c}{r}")


def _v09t(m, lb, un):
    return f"{fmt(_v09(m, lb), 0)} {un}（{spct(_v09(m, lb, 'E'))}，{_v09(m, lb, 'F')}）"


def _v09_card(m, lbs, note):
    trs = [["現在的名單（模型採用）" if lb == "基準名單" else lb.replace("拿掉", "拿掉 " if lb[2].isascii() else "拿掉").replace("加入", "加入 "), fmt(_v09(m, lb, "B"), 1), fmt(_v09(m, lb, "C"), 2), fmt(_v09(m, lb), 0), spct(_v09(m, lb, "E")), _v09(m, lb, "F")] for lb in lbs]
    return ("@before:t2", card("t2c", "表 2c", "同業名單換一家，評等會變嗎？", note, table(["名單", "同業中位數（倍）", "係數", f"目標價（{m.unit}）", "相對現價", "照評等規則"], trs),
                               "每一列只換名單，同業中位數和歷史係數一起重算；每股盈餘與現金流折現不變。ASM International 與 Lasertec 查不到最近一次財報後的共識，用的是 10 月 23 日的舊值。", "Val 頁 0.9 節。"))


def _head_asml(m):
    return (f"<p><b>{m.rate}，但在門檻上，放空也站得住，不宜單獨作為方向依據。</b>目標價 {fmt(m.tp, 0)} 歐元（{spct(m.up)}）。"
            f"關鍵是歷史溢價 {fmt(_v08(m, 0, 'B'), 2)} 倍：改用最近一年的 {fmt(_v08(m, 2, 'B'), 2)} 倍是 {_v08t(m, 2, '歐元')}。</p>"
            f"<p>美國設備管制法案預計 \u20602027 年 1 月 1 日成為法律，點名浸潤式機台；模型假設中國機台營收樂觀與基準少四成、保守少六成。全都少六成是 {_tvc(m, '三情境都折損', 'lo', '歐元')}，完全不計是 {_tvc(m, '三情境都折損', 'hi', '歐元')}。</p>")


def _cmin(m):
    d, c = m.raw("Val", f"C{m.r('Val', '0.8 相對倍數係數') + 7}"), m.raw("Val", f"C{m.r('Val', '0.8 相對倍數係數') + 9}")
    return m.calc("重點觀察", "變成放空的溢價係數", (2 * 0.75 * m.px - d) / c, "（2 × 現價 × 0.75 − 現金流折現）÷ 同業比較未調整值；兩法各半")


def _head_lrcx(m):
    return (f"<p><b>{m.rate}，但在門檻上，放空也站得住，不宜單獨作為方向依據。</b>目標價 {fmt(m.tp, 0)} 美元（{spct(m.up)}），再少 {pct(1 - m.dn_b[1] / m.tp, 1)} 就是放空。"
            f"同業拿掉科磊是 {_v09t(m, '拿掉科磊', '美元')}。</p>"
            f"<p>{_LAW}模型假設中國系統營收樂觀與基準少兩成、保守少四成（假設）。三個情境都少四成是 {_tvc(m, '三情境都折損', 'lo', '美元')}，完全不計是 {_tvc(m, '三情境都折損', 'hi', '美元')}。</p>")


def _repl_asml(m):
    h = m.r("Val", "0.5 相對倍數調整"); o = next(r for r in range(h, h + 12) if m.raw("Val", f"C{r}") == "本公司")
    ps = [r for r in range(o + 1, o + 12) if m.raw("Val", f"C{r}") == "同業"]
    med = lambda v: sorted(v)[len(v) // 2] if len(v) % 2 else sum(sorted(v)[len(v) // 2 - 1:len(v) // 2 + 1]) / 2
    yr = [m.calc("表2b", f"ASML ÷ 同業中位數 {2017 + i} 年度", m.raw("Val", f"{c}{o}") / med([m.raw("Val", f"{c}{r}") for r in ps]), f"Val!{c}{o} ÷ 同業 {c} 欄中位數") for i, c in enumerate("DEFGHIJKLM")]
    ex = "<p>歷年的比值（年度＝前一年 11 月到當年 10 月）：</p>" + table([str(2017 + i) for i in range(10)], [[fmt(v, 2) for v in yr]], num_from=0)
    return [_v08_card(m, f"模型給 ASML 的歷史溢價是 {fmt(_v08(m, 0, 'B'), 2)} 倍；實際溢價從 2021 年的 {fmt(yr[4], 2)} 縮小到 2026 年度的 {fmt(yr[9], 2)}，照現在股價是 {fmt(_v08(m, 3, 'B'), 2)}。溢價改用最近一年或拿掉，評等會變成放空。", ex),
            _v09_card(m, ["基準名單", "拿掉應用材料", "拿掉科林研發", "拿掉科磊", "拿掉東京威力科創", "拿掉ASM International", "加入Lasertec"], "不會，換任何一家都是中立。會改變評等的是歷史溢價，不是名單。"),
            *_NTM2, ("（用較早的前瞻每股盈餘按股價變動換算）", "（共識每股盈餘多為第三季財報後；ASM International 查不到，用 10 月 23 日的值，不影響中位數）")]


def _asml(m):
    e = _B(m, "EPS")
    return (f"兩種方法答案相反，中立是平均出來的，不代表估值有共識：只看現金流折現是{_v08(m, 5, 'E')}，只看同業比較（乘歷史溢價 {fmt(m.rm, 2)} 倍）是{_v08(m, 6, 'E')}。"
            f"上檔全靠這個溢價，而它正在縮小：用現在的倍數（{fmt(_v08(m, 3, 'B'), 2)}）是 {_v08t(m, 3, '歐元')}，完全不給是 {_v08t(m, 4, '歐元')}；低於約 {fmt(_cmin(m), 2)} 倍就變成放空。"
            f"營運面，基準情境的設備支出 2028 年持平，每股盈餘 2027 年 {fmt(e[2], 1)} → 2028 年 {fmt(e[3], 1)} 歐元。出口管制法案若讓三個情境的中國機台營收都少六成，是 {_tvc(m, '三情境都折損', 'lo', '歐元')}。")


def _repl_lrcx(m):
    return [_v08_card(m, f"十年係數 {fmt(_v08(m, 0, 'B'), 2)} 和近年差不多，所以係數不是評等的關鍵；關鍵是現金流折現偏低。係數用現在的倍數（{fmt(_v08(m, 3, 'B'), 2)}）時離放空只差一點。"),
            _v09_card(m, ["基準名單", "拿掉應用材料", "拿掉科磊", "拿掉ASML", "拿掉東京威力科創", "加入ASM International", "加入Lasertec"], "會。拿掉倍數最高的兩家（科磊、ASML）之一就變成放空；拿掉較低的兩家之一，或加入 ASM International、Lasertec，仍是中立。只有四家同業，中位數不穩。"),
            *_NTM2, ("（用較早的前瞻每股盈餘按股價變動換算）", "（共識每股盈餘皆為最近一次財報後的值）")]


def _lrcx(m):
    s = _B(m, "系統營收"); e = _B(m, "EPS（稀釋）")
    return (f"Lam 的量是晶圓前段設備支出（記憶體約占系統營收一半、中國約三分之一），不是加速器顆數：基準情境設備支出 ⁠2027 年大增、⁠2028 年持平，系統營收 FY2027 {fmt(s[2], 1)} → FY2028 {fmt(s[3], 1)} 十億美元，"
            f"每股盈餘 FY2027 {fmt(e[2], 2)} → FY2028 {fmt(e[3], 2)} → FY2029 {fmt(e[4], 2)} 美元，FY2028 起成長放慢。現價是 FY2027 每股盈餘的 {fmt(_pe(m, lab='EPS（稀釋）'), 1)} 倍，同業中位數 {fmt(m.pe_peer, 1)} 倍。"
            f"評等離放空不遠，{_dn(m)}。出口管制法案若讓三個情境都少四成，是 {_tvc(m, '三情境都折損', 'lo', '美元')}；量換成資料中心層讀數是 {_cs(m, '資料中心層', '美元')}。")


def _besi(m):
    h = _B(m, "混合鍵合"); e = _B(m, "EPS")
    w3 = m.calc("重點觀察", "DCF 權重 30% 的加權目標價", 0.3 * m.tp_dcf + 0.7 * m.tp_cadj, "0.3 × 現金流折現＋0.7 × 同業比較")
    o, q = (m.N("重點觀察", f"2026 年第三季{n}", "Q", f"{c}{m.r('Q', l)}") for n, l, c in (("訂單", "訂單", "J"), ("營收", "營收", "J")))
    return (f"觀察名單、不宜引用評等。</b>股價與同業倍數停在 2026-12-17（{fmt(m.px, m.pd)} 歐元），沒有更新。只看現金流折現是{rating(m.U(m.tp_dcf))}（{spct(m.U(m.tp_dcf), 0)}），只看同業是{rating(m.U(m.tp_cadj))}（{spct(m.U(m.tp_cadj), 0)}）；中立只是平均。現金流折現的權重由五成改三成，就是 {fmt(w3, m.pd)} 歐元（{spct(m.U(w3))}，{rating(m.U(w3))}）。<br>"
            f"<b>升為正式評等前要先解決的矛盾：</b>基準情境混合鍵合營收 2026 年 {fmt(h[1], 0)} → 2027 年 {fmt(h[2], 0)} 百萬歐元，是減少；但公司第三季訂單 {fmt(o, 1)} 百萬歐元，高於當季營收 {fmt(q, 1)}。<br>"
            f"<b>出口管制：</b>{LAW_N}條文點名先進混合鍵合與熱壓鍵合設備，正是 BESI 的核心產品；公司沒有揭露受影響金額，沒有放進模型。<b></b>")


def _accretech(m):
    p = _B(m, "探針台"); e = _B(m, "EPS")
    # 營運面的單項（FY2026 實績、超額成長、中國、計測、營益率、淨利比）裡目標價最低的一項；圖 1b 只列影響大的一側，所以改讀圖 3 的敏感度
    op = [(n, x) for n, lo, hi in m.tv for x in (lo, hi) if x is not None and re.match(r"FY2026 實績|SPE 相對|中國|計測|探針台|加工裝置|淨利 ÷|情境 C 的 SPE|CY2030", n)]
    n_, x_ = min(op, key=lambda q: q[1]); v_ = m.calc("重點觀察", f"營運單項最低案（{n_}）的目標價", m.tp * (1 + x_), f"{m.tp_cell} ×（1＋Sens 該列）"); r_ = rating(m.U(v_))
    ops = f"營運單項裡最不利的是 FY2026 實績比公司指引低 3%，{fmt(v_, m.pd)} 日圓（{spct(m.U(v_))}，{'仍是' if r_ == m.rate else '變成'}{r_}）"
    judge(n_.startswith("FY2026 實績"), f"「營運單項裡最不利的是 FY2026 實績比公司指引低 3%」：現在最不利的是「{n_}」")
    return (f"獲利還在高檔，但兩種估值方法都低於現價，差距還在中立範圍內。</b>約八成營收是半導體設備（探針台為主），量跟設備市場循環走：基準情境探針台營收 FY2026 {fmt(p[1], 1)} → FY2027 {fmt(p[2], 1)} → FY2028 {fmt(p[3], 1)} 十億日圓，"
            f"每股盈餘 FY2027 {fmt(e[2], 0)} → FY2028 {fmt(e[3], 0)} 日圓。現價是 FY2027 每股盈餘的 {fmt(_pe(m), 1)} 倍，低於同業中位數 {fmt(m.pe_peer, 1)} 倍{_ntm(m, '\u20622027 年 4 月至 \u20622028 年 3 月')}，但公司十年倍數只有同業的 {fmt(m.rm, 2)} 倍，模型因此打折；"
            f"市場在定價 AI 測試與先進封裝讓倍數重估（推論）。往下到{m.dn_b[0]}，目標價還要少 {pct(1 - m.dn_b[1] / m.tp, 1)}；{ops}。<b></b>")


def _tel(m):
    e = _B(m, "EPS"); ce = _in(m, "cons_eps27"); R, s_ = _pa_range(m, "日圓"); us = _pat(m, "只用四家美歐同業", "日圓")
    lo = m.calc("重點觀察", "設備市場少 15% 的目標價", m.tp * (1 + next(l for n, l, h in m.tv if "晶圓廠設備市場" in n)), f"{m.tp_cell} ×（1＋Sens 該列）")
    x = m.calc("重點觀察", "設備市場少多少就變放空", 0.15 * (m.tp - m.dn_b[1]) / (m.tp - lo), "15% ×（目標價 − 放空界線）÷（目標價 − 少 15% 時的目標價）；直線內插")
    judge(m.rate == "中立" and s_ == {"中立", "放空"}, f"「平均起來是中立」「同業名單會改變評等」：評等 {m.rate}，同業名單讀法 {sorted(s_)}")
    return (f"獲利會成長，但兩種估值方法答案相反，平均起來是中立。基準情境讀新的設備市場（\u20602027 年 +30%，之後兩年大致持平），"
            f"FY2027 每股盈餘 {fmt(e[2], 0)} 日圓，比共識 {fmt(ce, 0)} 低 {pct(m.calc('重點觀察', 'FY2027 每股盈餘低於共識', 1 - e[2] / ce, '1 − 基準 EPS ÷ 共識'), 0)}。"
            f"現金流折現只有 {fmt(m.tp_dcf, 0)} 日圓，因為 FY2028 起成長放慢；同業比較是 {fmt(m.tp_cadj, 0)} 日圓，已照十年平均打 {fmt(m.rm, 2)} 折。</b>{_two(m)}"
            f"<b>同業名單會改變評等：</b>拿掉任何一家（十年係數一起重算）是 {R}，拿掉應用材料、科林研發或科磊之一就是放空；只用四家美歐同業是 {us}。"
            f"<b>哪些條件會翻：</b>設備市場比模型少約 {pct(x, 0)} 才會變放空；少 15% 是 {_tvc(m, '晶圓廠設備市場', 'lo', '日圓')}，部署量改用資料中心層讀數是 {_cs(m, '資料中心層', '日圓')}。<b></b>")


# 2026-12-24 第二輪：這幾檔的同業倍數分母已換成重抓的共識，改掉「用較早的每股盈餘換算」的共用文字
R2_REPL = [("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝收盤價 ÷ 重抓的共識未來 12 個月每股盈餘，各家共識日期見模型同業表）"),
           ("（用較早的前瞻每股盈餘按股價變動換算）", "（收盤價 ÷ 重抓的共識每股盈餘；共識日期各家不同）"),
           ("同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "同業的共識每股盈餘已在 12 月 24 日重抓，但各家日期不一，部分還是第三季財報前的。預設：下次全面更新時再抓。")]

CFG2 = {
    "alchip": dict(name="世芯", why=_T("alchip", _alchip), relabel=_pk_hook("alchip", lambda m: f"<b>中立是兩個相反答案的平均：</b>只看現金流折現是{rating(m.U(m.tp_dcf))}，只看同業比較是{rating(m.U(m.tp_cadj))}，不宜單獨作為方向依據。", [("原因在各情境的推導路徑，本頁沒有拆解（見模型的情境推導區塊）", "原因是量產轉售占比越高、整體毛利率越低，樂觀情境的量產最多，毛利率反而最低")]), foot_note="重點觀察與「這次改了什麼」中的公司說法、券商顆數與砍單傳聞取自法說摘要與媒體報導，不是模型輸出", repl=lambda m: [_pk_card(m, "同業倍數、顆數係數、新客戶與營運資金怎麼設，都沒有讓評等離開中立；會翻評等的是 Trainium 份額、2 奈米每顆營收與營業費用率（圖 3）。"), *_pk_repl(m, "聯發科、創意、博通、邁威爾是最近一次財報後的共識，智原是財報前舊值")], title="世芯-KY", code="3661", glob="alchip/dist/*世芯-KY個股模型_v*.xlsx", cur="新台幣",
                   intro="世芯替雲端大廠設計並量產客製 AI 晶片；Trainium 量產營收＝AWS Trainium 顆數（讀上游晶片層，乘情境顆數係數）× 世芯份額 × 每顆世芯營收（每顆核心金額以公司 2026 年 3 奈米營收「超過 15 億美元」校準，2028 年起乘 2 奈米每顆營收係數）；第二個美系大客戶 2027 年起量產，金額取公司說的滿一年約 10 億美元，2027 年只算約三季（7 億美元，假設）；其他營收（委託設計費 NRE 與其他量產）另設成長率。",
                   seg=[("Trainium 量產", "Trainium 量產"), ("美系新客戶量產", "美系新客戶"), ("其他（NRE＋非 Trainium 量產）", "其他（NRE")], key=("Trainium 量產", "Trainium 量產"), y0=2026,
                   key_basis="AWS Trainium 顆數 × 世芯份額 × 每顆營收；份額、2 奈米係數與拆分是假設（公司不揭露客戶與量產金額）",
                   seg_pre="公司不揭露委託設計與量產的金額，分部拆分是模型假設；",
                   charts=[("Trainium 量產營收：三個情境差多少？", "Trainium 量產", None, 1, 1, "＝AWS Trainium 顆數 × 顆數係數 × 世芯份額 × 每顆營收。三情境的份額（2028 年起樂觀 55%、基準 45%、保守 35%）與 2 奈米每顆營收係數（1.5／1.2／1.0）都是假設。", "DEFG"),
                           ("美系新客戶量產營收：三個情境差多少？", "美系新客戶", None, 1, 1, "公司說滿一年約 10 億美元、2027 年約第二季起量產。基準只算三季（7 億美元）；樂觀第一年就給 10 億，之後高於公司說法；保守約三分之一（假設）。2028 年起＝2027 年金額 × 三季換算全年 × 情境顆數係數（假設；公司沒有給 2028 年的金額）。", "DEFG"),
                           ("其他營收（NRE＋非 Trainium 量產）：三個情境差多少？", "其他（NRE", None, 1, 1, "其他營收的年增率是情境設定（假設）；公司稱車用 ADAS 與 Arm CPU 量產、2 奈米委託設計增加（公司說法）。", "DEFG"),
                           ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "量產轉售的毛利率低（模型假設 Trainium 量產 13%），量產占比越高整體毛利率越低；其他營收毛利率是 2026 年的殘差。")],
                   watch="月營收與 Trainium 3 出貨、2 奈米 Trainium 4 的分工（世芯做量產或客戶自行投片）與份額、季報毛利率。",
                   inval="AWS Trainium 的出貨與世芯份額、2 奈米世代每顆營收與分工模式、量產毛利率、新雲端客戶專案。",
                   limits=["公司不揭露客戶名稱、委託設計與量產營收；Trainium 份額、拆分、毛利率與 2 奈米係數都是假設。", "單一客戶集中度高（分析師估六到七成以上，公司未證實）；保守情境只下修份額與顆數，沒有包含失去客戶的情形。", "Trainium 顆數讀上游（2026 年世芯約 60 萬顆、2027 年約 125 萬顆），是一家券商估計（約 33 萬、67 萬顆）的近兩倍；兩邊都是一年約成長一倍，絕對顆數的差距由每顆營收的校準吸收，不影響營收。", "營運資金用營收的 4.5%，2026 年 9 月底實績約 21%；改用實績的結果見表 2b。"]),
    "eoptolink": dict(name="新易盛", why=_T("eoptolink", _eoptolink), relabel=_opthook("eoptolink", "股價是 10 轉 4 後口徑。"), title="新易盛", code="300502", glob="eoptolink/dist/*新易盛個股模型_v*.xlsx", cur="人民幣", gaap="中國企業會計準則", basis="中國企業會計準則（CAS）合併財報，歸屬母公司。",
                      intro="新易盛的 AI 營收＝AI 可插拔光模組市場（讀上游網通模型，乘情境顆數係數）× 新易盛有效份額（2026 年校準）× 份額相對值，加上共同封裝光學（CPO）市場 × 份額；其他營收占約 5%、另設成長率。毛利率路徑是假設。市場定價像是 2027 年就是獲利高點（推論），模型的基準情境也在 2027 年見頂；所以爭點有兩個：份額守不守得住，本益比會不會回升。",
                      seg=[("AI 光模組", "AI 營收"), ("其他", "其他營收")], key=("AI 營收", "AI 光模組"),
                      key_basis="光模組市場 × 新易盛份額；份額與相對值是假設（800G／1.6T 份額沒有第一手來源）",
                      seg_pre="2025、2026 年的 AI 占比是模型假設（公司只揭露光互聯產品與境外營收占比）；",
                      charts=[("AI 光模組營收：三個情境差多少？", "AI 營收", None, 1, 1, "＝AI 可插拔光模組市場 × 新易盛份額＋CPO 市場 × 份額。三情境讀上游同字母的顆數與 CPO 替代速度；份額相對值是假設，保守情境另扣美國限制。", "DEFG"),
                              ("淨利率往哪裡走？", "淨利率", "%", 100, 1, "由毛利率路徑（假設 47%、46%、45%）與營業費用彈性推得。"),
                              ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑是模型假設；1.6T 放量與降價的影響沒有分開建。")],
                      watch="季報營收、存貨與毛利率、1.6T 出貨、美國光模組進口規則。", watch_top=_eopt_watch, foot_note="重點觀察中的第三季營收季減、單季營業現金流、存貨與股權激勵目標取自公司公告（經財經媒體轉載），政策事件取自媒體報導，都不是模型輸出",
                      repl=OPT_REPL + (("2025 年是實績；之後是模型推估", "2025 年是光互聯產品的實績（占營收 99.7%），不是全公司數；之後是模型推估"), ("影響沒有分開建。 2025 年是實績。", "影響沒有分開建。2025 年是光互聯產品的實績（占營收 99.7%）。")),
                      inval="新易盛在主要客戶 1.6T 光模組的份額、單價與毛利率、美國進口規則、CPO 替代速度。",
                      limits=["份額相對值、CPO 份額、毛利率路徑與稅率是假設；客戶名稱與集中度沒有第一手來源。", "美國限制的範圍、生效日與泰國產能是否豁免都未定；保守情境的份額折扣沒有實證，三個情境都套用時的結果見圖 1b。", "2027 年以後的獲利仍以 2026 年的費用水準往前推，其中含 2026 年的匯兌損失；剔除後每股盈餘會略高。", "上游可插拔光模組市場讀自網通模型，2028 年起乘顆數係數。"]),
    "accton": dict(foot_note="重點觀察中的 2026 年 10、11 月營收取自公司月營收公告；出口管制事件取自聯邦公報與公司重大訊息的媒體報導，非模型輸出", name="智邦", why=_T("accton", _accton), relabel=_hook("accton"), repl=PEER_NEW, title="智邦科技", code="2345", glob="accton/dist/*智邦個股模型_v*.xlsx", cur="新台幣",
                   intro="智邦的 AI 交換器營收＝AI 乙太網路交換器市場（scale-out 交換器市場 × 乙太網路占比＋非 NVIDIA scale-up 交換匣，讀上游網通模型、乘情境顆數係數）× 白牌占比 × 智邦白牌份額；網路應用產品＝Trainium 顆數 × 每顆智邦營收（主要是加速卡）；非 AI 另設成長率。",
                   seg=[("AI 交換器", "AI 交換器營收"), ("網路應用產品", "網路應用產品營收"), ("非 AI", "非 AI 營收")], key=("AI 交換器營收", "AI 交換器"),
                   key_basis="交換器市場 × 白牌占比 × 智邦份額；2026 年的產品拆分、白牌占比與份額相對值是假設",
                   seg_pre="2025 年的交換器與網路應用產品比重取自公司揭露，2026 年起的拆分與 AI 比例是模型假設；",
                   charts=[("AI 交換器營收：三個情境差多少？", "AI 交換器營收", None, 1, 1, "＝AI 乙太網路交換器市場 × 白牌占比 × 智邦份額。白牌占比與份額相對值（1.00／0.95／0.92）是假設。"),
                           ("網路應用產品營收：三個情境差多少？", "網路應用產品營收", None, 1, 1, "＝Trainium 顆數 × 每顆智邦營收 × 相對值（假設）；Trainium 顆數讀上游網通模型，也是假設值。"),
                           ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "網路應用產品毛利率比交換器低 6 個百分點（假設）；2026 年 9 月起部分零組件改由客戶供料，會壓低營收、墊高毛利率，模型只反映在 2026 年第四季毛利率。")],
                   watch="出口管制名單的別名是否更正、供應商有沒有停止出貨、月營收、第四季毛利率能不能由第三季的 17.6% 回到接近 20%、1.6T 交換器與 Trainium 4 的份額、雲端業者資本支出。",
                   inval="出口管制名單沒有更正而供應商停止出貨、AI 乙太網路交換器市場的成長、智邦在白牌交換器的份額（每個速率世代重新競標）、Trainium 加速卡的份額。",
                   limits=["2026 年的產品別拆分與交換器的 AI 比例是假設，公司沒有揭露。", "白牌占比、份額相對值、Trainium 相對值都是假設；上游網通模型的 Trainium 顆數也是假設。", "出口管制斷料沒有計入目標價；試算見頁首。", "2027 年非 NVIDIA 機櫃內（scale-up）交換器市場由 30 億跳到 113 億美元，是上游網通模型的數字：其他自研晶片顆數由 100 萬增到 450 萬（含華為昇騰，未必由台灣廠供應），以及 AMD 改賣整櫃、每顆內容比照 NVIDIA 放大。這兩項都是假設或類比，改成和一般交換器同步成長，目標價見頁首。", "共識每股盈餘與共識目標價是 10 月 14 日的，早於名單事件。", lambda m: "Trainium 與非 NVIDIA 交換器用全體 AI 晶片的打折係數；若改用上游給非 NVIDIA 平台的較高係數，目標價是 {} 元（{}，{}）。".format(*(lambda q: (fmt(q[0], 0), spct(q[1]), q[2]))(_rd(m, "Trainium 與非 NVIDIA scale-up"))), "2026 年 9 月起部分零組件改由客戶供料，模型 2027 年起沒有拆，營收可能偏高。"]),
    "kinsus": dict(name="景碩", core="AI 載板放量與漲價能不能抵過擴產帶來的折舊，讓每股盈餘在 2027 年跳升後守住", repl=lambda m: [("tsmc 顆數係數", "台積電顆數係數"), ("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘，全庫同一張表；欣興、南電是第三季財報後的共識，Ibiden、三星電機、AT&S 是財報前的舊值，但決定中位數的是欣興）"), ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "。預設：下次全面更新時重抓。"), ("（用較早的前瞻每股盈餘按股價變動換算）", "（收盤 ÷ 未來 12 個月共識每股盈餘）"), _sub_card(m, True)] + _sub_repl(m), why=_T("kinsus", _kinsus), relabel=_edge_first("kinsus", _kinsus_edge), title="景碩科技", code="3189", glob="kinsus/dist/*景碩個股模型_v*.xlsx", cur="新台幣",
                   intro="景碩的 ABF 載板營收＝MIN（需求, 產能）；AI 載板＝加速器顆數（讀上游、乘情境係數）× 每顆載板金額 × 景碩份額（NVIDIA GPU 與 CPU、非 NVIDIA 加速器、其他 AI 載板），非 AI ABF 按量與漲價推；BT 載板與子公司晶碩另設成長率。毛利＝前一年毛利＋各產品增量 × 現金流通率＋漲價溢價 − 折舊增量。",
                   seg=[("ABF 載板", "ABF 載板"), ("其他（BT、晶碩等）", "", "rest")], key=("AI 載板", "AI 載板"), y0=2026,
                   key_basis="加速器顆數 × 每顆載板金額 × 景碩份額；輝達份額 2027 年 3%、2028 年 7%、2029 年 8%（假設；四家合計不超過 100%）",
                   seg_pre="公司不揭露 ABF、BT 與 AI 的拆分，圖從 2026 年開始，拆分含模型假設；",
                   charts=[("AI 載板營收：三個情境差多少？", "AI 載板", None, 1, 1, "＝加速器顆數 × 每顆載板金額 × 景碩份額。顆數讀上游並乘情境係數；份額與每顆金額是假設。", "DEFG"),
                           ("ABF 需求滿足率：產能夠不夠？", "ABF 需求滿足率", "%", 100, 0, "ABF 營收＝MIN（需求, 產能）；小於 100% 表示需求超過產能；樂觀情境顆數較多，所以比較缺產能。產能指數以公司規劃為底，再依核准的資本支出同比例放大（換算）。", "DEFG"),
                           ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "漲價溢價全數落在毛利，擴產折舊照資本支出增加（模型推導；漲價幅度是假設）。")],
                   watch="月營收、季報毛利率、ABF 與 BT 漲價是否延續、NVIDIA 新平台的載板份額、2027–2029 年擴產的到位時間、輝達出資是入股還是預付設備款。",
                   inval="ABF 與 BT 載板的漲價延續、景碩在 NVIDIA 與 ASIC 載板的份額、產能爬坡與良率、同業倍數（由欣興的市場共識獲利決定）。",
                   limits=["公司不揭露 ABF、BT 與 AI 的拆分；AI 占比取券商轉述，加速器、CPU 與網通載板的拆分是校準殘差。", "券商稱景碩 Rubin GPU 份額 15%–20%；本模型只給 7%–8%，因為 Ibiden、欣興、南電與景碩合計不能超過 100%（目前 2028 年已接近滿額）。", "毛利以現金流通率近似，沒有建分廠稼動率與良率。", "輝達以現金投資超過 10 億美元，用來買新增設備（媒體報導公司說法）；是入股還是預付設備款還沒公布，所以只列敏感度、不進目標價。", "ABF 價格與漲價年度化是假設，沒有景碩自己的報價可對。一般 ABF 載板也算漲價 15%，而且之後沒有跟著 AI 載板一起退價，這點偏樂觀。", "沒有計入美國出口管制法案：公司沒有揭露中國營收，載板也不是法案的直接對象。"]),
    "liteon": dict(repl=[("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）")], foot_note="重點觀察中的存貨、存貨天數與 2027 年 AI 占比目標取自公司第三季法說（媒體整理），非模型輸出", name="光寶", why=_T("liteon", _liteon), relabel=_edge_hook("liteon", _liteon_top), title="光寶科技", code="2301", glob="liteon/dist/*光寶個股模型_v*.xlsx", cur="新台幣",
                   intro="光寶的 AI 相關營收（AI 電源、備援電池 BBU、液冷）＝資料中心部署量（AI 資本支出 ÷ 每 GW 資本支出，乘情境顆數係數）× 每 kW AI 電源內容（讀台達電模型）× 光寶有效份額（2026 年以公司「AI 相關占比超過 30%」校準）；非 AI（光電、資訊及消費性電子等）另設成長率。",
                   seg=[("雲端及物聯網", "雲端及物聯網"), ("光電", "光電"), ("資訊及消費性電子", "資訊及消費性電子")], key=("AI 相關營收", "AI 相關"),
                   key_basis="部署 GW × 每 kW 電源內容 × 光寶份額；份額相對值、非電源占比是假設，2028 年起的每 kW 內容是假設",
                   seg_pre="分部營收的 2025 年是實績；AI 相關只有公司年度占比（2025 年超過 20%、2026 年超過 30%），金額是模型推估；",
                   charts=[("AI 相關營收：三個情境差多少？", "AI 相關營收", None, 1, 1, "＝部署 GW × 每 kW AI 電源內容 × 光寶份額 ÷（1 − 非電源占比）。樂觀情境份額相對值上升、保守下降（假設）。"),
                           ("AI 相關占營收多少？", "AI 相關 ÷ 營收", "%", 100, 0, "AI 相關營收 ÷ 總營收；AI 毛利率比其他事業高 12 個百分點（假設），比重越高毛利率越高。"),
                           ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "AI 比重上升推高毛利率；部門別毛利率未揭露，差距由部門營業利益率推估（假設）。")],
                   watch="月營收、800V 高壓直流電源櫃的放量（公司稱 2027 年第一季）、新雲端客戶與新平台的電源供應商名單、毛利率。",
                   inval="光寶在 AI 電源的份額（與台達電、其他廠的競爭）、每 kW 電源內容、800V 架構的導入時程。",
                   limits=["AI 相關營收只有公司年度占比，季度金額未揭露；份額相對值與非電源占比是假設。", "同業 Flex 已宣布分拆雲端與電力基礎設施部門，分拆後要重看是否可比。", "市場共識目標價是 2026-10-22 的（第三季財報前），沒有取得更新值；共識每股盈餘是 12 月 23 日頁面的未來 12 個月值。", "每 kW 內容沿用台達電模型，2028 年起是假設；ASIC 機架每 GW 資本支出較低，部署 GW 可能低估。"]),
    "victory_giant": dict(name="勝宏", why=_T("victory_giant", _victory_giant), relabel=_hook("victory_giant"), repl=lambda m: _pcb_repl("（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；共識頁面是 12 月 17 日到 23 日，都晚於第三季財報）", "（共識每股盈餘頁面：12 月 17 日到 23 日）", "市場共識目標價是 10 月 23 日的資料，早於第三季財報；同業倍數與共識獲利已換成 12 月的共識。預設：下次全面更新時重抓共識目標價。"), title="勝宏科技", code="300476", glob="victory_giant/dist/*勝宏科技個股模型_v*.xlsx", cur="人民幣", gaap="中國企業會計準則", basis="中國企業會計準則（CAS）合併財報，歸屬母公司。",
                          intro="勝宏的 AI 營收＝資料中心部署量（乘情境顆數係數）× 每 GW AI 高速電路板金額（運算板、交換器板、中板與背板）× 勝宏份額 × 價格指數，但受產值產能限制（取需求與產能上限的較小者）；非 AI 營收持平。",
                          seg=[("AI 相關", "AI 相關營收"), ("非 AI", "非 AI 營收")], key=("AI 相關營收", "AI 相關"),
                          key_basis="部署 GW × 每 GW 電路板金額 × 份額 × 價格指數，並受產能上限限制；每 GW 金額、份額與產能指數是假設",
                          seg_pre="2025 年的 AI 占比取券商轉述的招股書口徑，2026 年由「非 AI 持平」反推；",
                          charts=[("AI 相關營收：三個情境差多少？", "AI 相關營收", None, 1, 1, "＝部署 GW × 每 GW 電路板金額 × 份額 × 價格指數，再與產能上限取小（見下一張圖）。份額、價格指數與每 GW 金額是假設。"),
                                  ("需求有沒有超過產能？（需求面 ÷ 產能上限）", "需求面 ÷ 產能上限", "%", 100, 0, "小於 100% 表示產能有餘、營收由需求決定；等於 100% 表示營收受產能限制。產值產能指數是假設（公司只給 2030 年千億產值目標）；公司說 2027 年需求略超過「目前」產能，這裡的分母是擴產後的產能。", "DEFG"),
                                  ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "AI 毛利率比非 AI 高 15 個百分點，另加新廠爬坡改善（假設）；沒有另外扣新廠折舊，可能偏高。")],
                          watch="季報營收與扣除非經常性損益後的淨利、NVIDIA 新平台的電路板供應商名單、惠州新廠投產、雲端業者資本支出。",
                          inval="勝宏在 NVIDIA 平台的份額與價格、每 GW 電路板金額、新廠爬坡速度。",
                          limits=["每 GW 電路板金額是最弱的一環：2026 年 450 百萬美元裡有 161 沒有來源，其餘來自一家券商的二手轉述；2028、2029 年的成長指數沒有外部來源；指數由 NVIDIA 機櫃推得，卻套用到全部部署量（模型裡 2027 年約七成顆數不是 NVIDIA）。滬電與金像電的模型也借用這組數字，所以三檔會一起錯。", "產能指數是假設，公司沒有揭露爬坡速度。資本支出已依同一份產能計畫推得，但沒有逐年折舊表：若新廠折舊多吃掉營收 3 個百分點，目標價約少一成（見圖 3）。", "同業與勝宏的預估獲利是同花順 12 月 17 日到 24 日的共識，都晚於第三季財報，但平均值裡仍含幾份 7、8 月的舊報告。市場共識目標價 388 元是 10 月 23 日的資料，早於財報，已過期。", "前三季分紅 9.83 億元已扣除，但發放日未查到。媒體標題稱公司擬首次買回 1.5–3 億元股份，公告原文未取得、金額小，沒有計入。", "第三季歸母淨利含公允價值變動損失，扣除非經常性損益後的淨利高於報表數（公司財報）；模型不外推。"]),
    "alab": dict(foot_note="重點觀察中的 2026 年第三季營收年增取自公司財報，非模型輸出", name="Astera Labs", why=_T("alab", _alab), relabel=_hook("alab"), title="Astera Labs", code="ALAB", glob="alab/dist/*Astera Labs個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除股票薪酬等項目，明細見模型損益頁的註記）。",
                 intro="Astera Labs 的 Scorpio X（scale-up 交換晶片）營收＝非 NVIDIA scale-up 交換晶片市場（讀上游網通模型、乘非 NVIDIA 平台的顆數係數）× 有效份額；PCIe 與訊號調節（Aries 重定時器、Scorpio P、Taurus 銅纜模組、Leo CXL）＝加速器顆數 × 每顆內容 × 份額相對值。兩條業務的份額相對值都是假設。",
                 seg=[("Scorpio X（scale-up 交換晶片）", "Scorpio X 營收"), ("PCIe 與訊號調節", "PCIe 與訊號調節營收")], key=("Scorpio X 營收", "Scorpio X "),
                 key_basis="非 NVIDIA scale-up 交換晶片市場 × 份額；2026 年的 Scorpio X 營收（公司不揭露）與份額相對值是假設",
                 seg_pre="公司不揭露產品線營收；2026 年的 Scorpio X 是假設值，PCIe 與訊號調節是總營收減 Scorpio X 的殘差；",
                 charts=[("Scorpio X 營收：三個情境差多少？", "Scorpio X 營收", None, 1, 2, "＝非 NVIDIA scale-up 交換晶片市場 × Astera Labs 有效份額。市場讀上游網通模型；基準情境假設非 NVIDIA 平台占產業部署電力維持 2027 年比重；份額相對值是假設。", "DEFG"),
                         ("PCIe 與訊號調節營收：三個情境差多少？", "PCIe 與訊號調節營收", None, 1, 2, "＝加速器顆數 × 每顆內容 × 份額相對值；相對值基準情境逐年下降（競爭與平台整合，假設）。", "DEFG"),
                         ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "營業費用彈性高，營收下滑時利益率跟著下降（模型推導；毛利率路徑由 73% 降到 69%–70% 是假設）。")],
                 watch="季報營收與指引、Scorpio X 新客戶何時量產（公司說 2027 年下半年起較明顯）、最大客戶的占比、NVLink Fusion 對非 NVIDIA scale-up 市場的影響。",
                 inval="Scorpio X 在非 NVIDIA scale-up 交換晶片的份額、PCIe 重定時器與銅纜模組的份額與內容、最大客戶的拉貨。",
                 limits=["產品線營收未揭露；Scorpio X 2026 年起點由公司說的「年底年化超過 10 億美元」推估，起點與兩條業務的份額相對值、毛利率路徑都是假設。", _alab_rev, "客戶集中：單一終端客戶占營收逾七成、前三大約 86%（公司年報，未具名）；客戶流失只在敏感度。", "上游網通模型沒有 PCIe 重定時器的獨立列，以加速器顆數 × 每顆內容代替。", "本公司歷史倍數的有效年數不足，同業比較法沒有做歷史倍數調整。"]),
    "gfs": dict(name="格芯", why=_T("gfs", _gfs), relabel=_hook("gfs"), title="GlobalFoundries（格芯）", code="GFS", glob="gfs/dist/*格芯個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", gaap="IFRS", basis="國際財務報導準則（IFRS）合併財報，歸屬母公司；2026 年＝前三季實績＋第四季公司指引。",
                intro="格芯的製造服務營收＝產能 × 稼動率 × 美元平均售價；矽光子營收以公司說法為起點（2026 年約 5 億美元），2028 年起乘上游顆數情境係數；技術服務（處理器 IP 與設計服務）為情境別金額。2027 年起完全稀釋股數依公司指引約 6.0 億股。",
                seg=[("製造服務晶圓", "製造服務晶圓營收"), ("矽光子", "矽光子營收"), ("技術服務", "技術服務營收")], key=("矽光子營收", "矽光子"), y0=2026,
                key_basis="公司說法為起點（利害關係方的數字）；2027 年起的年增率是假設，2028 年起乘顆數係數",
                seg_pre="模型從 2026 年起拆分部（2026 年是三塊的估計拆分）；",
                charts=[("稼動率：三個情境差多少？", "稼動率", "%", 100, 0, "公司只說「高 80%」，稼動率路徑是情境設定（假設）。", "DEFG"),
                        ("平均售價（美元／片）：三個情境差多少？", "平均售價（美元）", "美元／片", 1, 0, "售價年增率是情境設定（假設）；保守情境反映中國成熟製程擴產的價格壓力。", "DEFG"),
                        ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "由稼動率、售價與折舊推得；含假設。")],
                watch="季報的稼動率與售價、2027 年淨資本支出（公司稱約 40 億美元）、矽光子是否到 2027 年底年化 10 億美元、美國政府持股的稀釋。",
                inval="成熟製程的稼動率與售價、資本支出強度、矽光子放量、股數稀釋。",
                limits=["稼動率、售價與矽光子年增率都是情境設定的假設。", "同業比較法用非 GAAP 同業倍數套 IFRS 每股盈餘；IFRS 每股盈餘低於非 GAAP，結果偏保守；現金流折現的終值占企業價值八成以上。", "本公司歷史倍數的有效年數不足，同業比較法沒有做歷史倍數調整。"]),
    "ibiden": dict(repl=R2_REPL, name="Ibiden", why=_T("ibiden", _ibiden), relabel=_hook("ibiden"), gm_lab="營業利益率", title="Ibiden（揖斐電）", code="4062 JP", glob="ibiden/dist/*Ibiden個股模型_v*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", fyfmt=True, ed=1, gaap="日本會計準則", basis="日本會計準則合併財報，歸屬母公司；每股數字是 \u20622026 年 10 月一股分二股之後的口徑。",
                   fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                   intro="Ibiden 的 AI 伺服器載板營收＝有效加速器顆數（NVIDIA＋0.4 × 非 NVIDIA，讀上游、乘情境顆數係數）× 每顆載板金額（每年 +18%，類比路線圖）× 份額相對值 × 短缺溢價指數；FY2026 以公司上修後的全年預測為錨點。陶瓷與其他事業沿用公司預測的營益率。",
                   seg=[("電子事業", "電子事業"), ("陶瓷與其他", "", "rest")], key=("AI 伺服器載板", "AI 伺服器載板"), y0=2026,
                   key_basis="FY2026 的 AI 伺服器載板＝電子事業 × 65%（假設，公司未揭露），之後按顆數、每顆金額、份額與溢價推",
                   seg_pre="模型從 FY2026 起拆分；電子事業的 FY2026 是公司預測加上全公司上修的推估；",
                   charts=[("AI 伺服器載板營收：三個情境差多少？", "AI 伺服器載板", None, 1, 1, "＝有效顆數 × 每顆載板金額 × 份額相對值 × 短缺溢價。份額相對值（0.95／0.88／0.85）與價格指數（1.10／1.05／1.00）是假設；價格依據是券商估\u20602027 年 ABF 漲 25% 以上，本模型只取約四成。", "DEFG"),
                           ("電子事業營益率往哪裡走？", "電子事業營益率", "%", 100, 1, "短缺溢價回落時，成本不變、營益率下降（模型設定）；這是 FY2028 起營益率下滑的主因。"),
                           ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "由電子事業與其他事業加總；非 AI 部分營益率 15%（假設）。")],
                   watch="每季決算與全年預測的修正（部門別）、NVIDIA 新平台的載板供應商名單、大野擴產進度、味之素 ABF 膜漲價對成本的影響。",
                   inval="Ibiden 在 NVIDIA 加速器載板的份額、短缺溢價能延續多久、擴產與競爭者產能開出。",
                   limits=["AI 伺服器載板占電子事業 65%、份額相對值與短缺溢價指數都是假設；公司未揭露部門別修正值。", lambda m: f"現金流折現扣掉三年約 {fmt(round(sum(m.wb.raw('DCF', c + str(m.r('DCF', '資本支出 ÷ 營收'))) * v for c, v in zip('CDE', _B(m, '營收')[1:4])) * 10, -2), 0)} 億日圓的擴產支出，但基準情境 2028 年後的顆數與份額都打折，擴產沒有換到對應的營收，所以現金流折現遠低於同業比較；同業比較用的是載板同業現在的倍數，再乘 Ibiden 的歷史溢價。"]),
    "jentech": dict(repl=R2_REPL, foot_note="重點觀察中的 2026 年 11 月營收年增取自公司月營收公告，非模型輸出", name="健策", why=_T("jentech", _jentech), relabel=_hook("jentech"), title="健策精密", code="3653", glob="jentech/dist/*健策個股模型_v*.xlsx", cur="新台幣",
                    intro="健策的 AI 加速器均熱片營收＝各平台加速器顆數（讀上游、乘情境顆數係數）× 每顆均熱片或上蓋金額（Rubin 2027 年起改用可拆式上蓋）× 健策份額（2026 年以 AI 占比 40% 校準，假設）；液冷冷板元件＝液冷市場（讀奇鋐模型）× 份額；其他散熱與導線架另設成長率。",
                    seg=[("AI 加速器均熱片", "AI 加速器均熱片營收"), ("液冷冷板元件", "液冷冷板元件營收"), ("其他散熱", "其他散熱營收"), ("導線架與其他", "導線架與其他營收")], key=("AI 加速器均熱片營收", "AI 加速器均熱片"),
                    key_basis="顆數 × 每顆金額 × 份額；每顆金額只有一個媒體來源（利害關係方），2027 年起的上蓋單價與份額是假設",
                    charts=[("AI 加速器均熱片營收：三個情境差多少？", "AI 加速器均熱片營收", None, 1, 1, "＝各平台顆數 × 每顆金額 × 健策份額。可拆式上蓋的單價是全頁最敏感的公司變數（假設）。"),
                            ("液冷冷板元件營收：三個情境差多少？", "液冷冷板元件營收", None, 1, 1, "新產品，份額是假設（客戶認證多為傳言）；2026 年的液冷含在其他散熱。", "DEFG"),
                            ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "AI 均熱片毛利率比其他產品高 12 個百分點（假設），AI 比重上升推高毛利率。")],
                    watch="月營收、季報毛利率、可拆式上蓋的量產與單價、Rubin 與 Rubin Ultra 的出貨。",
                    inval="可拆式上蓋的單價與份額、NVIDIA 加速器顆數、液冷新產品能否轉為營收。",
                    limits=["AI 加速器均熱片占營收比（2026 年 40%）與份額未揭露，是假設。", "每顆金額只有一個媒體來源；可拆式上蓋 2027–2029 年單價是假設。", "資本支出與折舊用近三年占營收的比例推估，沒有放進新廠的逐年排程。", lambda m: (lambda e: f"兩個方法差很多：同業比較用約 {fmt(m.calc('第 9 節', '同業法的目標倍數', m.pe_peer * m.rm, '同業中位數 × 相對倍數係數'), 0)} 倍（同業中位數乘健策十年倍數），只有 2028 年之後仍高成長才撐得住；基準情境 2029 年每股盈餘是 {fmt(e[4], 1)} 元，比 2028 年的 {fmt(e[3], 1)} 元{'沒有成長' if e[4] <= e[3] else '高 ' + pct(e[4] / e[3] - 1, 0)}。兩者各半，本頁沒有解決這個分歧。")(_B(m, "EPS")), "可拆式上蓋的規格在 2026 年 4 到 6 月間三度反覆（媒體報導），量產時間與單價都還沒由公司確認。", "員工認股費用 2026 年第四季與 2027、2028 年的金額是估計，公司沒有給逐年攤提表。"]),
    "klac": dict(name="KLA", scen_note="三個情境都計入出口管制法案（\u20602027 年起，中國新機台營收樂觀與基準少 20%、保守少 40%，假設）。", why=_T("klac", _klac), relabel=_evhook("klac"), repl=lambda m: _eq_repl("klac", m), recon_src="模型讀設備市場模型，其中只有 AI 相關的設備跟產業部署量走；產業部署量讀自 Siliconomics，", title="KLA（科磊）", code="KLAC", glob="klac/dist/*科磊個股模型_v*.xlsx", cur="美元", unit="美元", munit="百萬美元", fyfmt=True, gaap="GAAP", basis="美國一般公認會計原則（GAAP）稀釋每股盈餘；已依 \u20622026 年 6 月的一股分十股調整。",
                 fy="會計年度到 6 月底（FY2027＝\u20622026 年 7 月至 \u20622027 年 6 月）",
                 intro="KLA 的系統營收（日曆年）＝製程控制強度（每年 +2.95%，取自公司 \u20622030 年模型）× 加權前段晶圓設備支出（代工邏輯＋記憶體，讀設備市場模型的同字母情境）＋先進封裝製程控制；服務與 SPTS＋PCB 以成長率推，再換成會計年度。毛利以增量毛利率推。",
                 seg=[("製程控制系統", "半導體製程控制系統"), ("服務", "服務"), ("SPTS＋PCB", "SPTS＋PCB")], key=("半導體製程控制系統", "製程控制系統"),
                 key_basis="製程控制強度 × 前段設備支出；強度上升率來自公司說法（利害關係方），只有一個校準點",
                 seg_pre="FY2025、FY2026 的分部營收是實績；系統＝產品減兩事業，略為低估；",
                 vol_src="模型的量是晶圓前段設備支出（讀設備市場模型），其中 AI 相關的部分跟產業部署量走。",
                 charts=[("製程控制系統營收：三個情境差多少？", "半導體製程控制系統", None, 1, 0, lambda m: "＝製程控制強度 × 加權前段設備支出＋先進封裝。三情境直接用設備市場模型的情境，前段設備支出的年增率（日曆年 \u20622027、\u20622028、\u20622029 依序）：" + "；".join(f"{nm} " + "、".join(spct(m.calc("圖8", f"前段設備支出 20{y} 年增（{nm}）", _in(m, f"wfe_{s}_{y}") / _in(m, f"wfe_{s}_{y - 1}") - 1, "In 頁前段 WFE 小計逐年相除"), 0) for y in (27, 28, 29)) for s, nm in (("B", "基準"), ("A", "樂觀"), ("C", "保守"))) + "。"),
                         ("服務營收：三個情境差多少？", "服務", None, 1, 0, "服務年增率：樂觀 15%、基準 14%（公司長期目標 13%–15%、\u20602027 年不低於上緣），保守 10%（假設）。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利＝FY2026 毛利＋增量毛利率 ×（營收 − FY2026 營收）；增量毛利率由兩年實績推得。")],
                 watch="季報營收與指引、各晶圓廠 \u20622027 年資本支出、中國出口管制、先進封裝製程控制的營收。",
                 inval="KLA 相對同業的本益比溢價是否維持（一直維持現在的水準，會貼在放空與中立的界線）、晶圓前段設備支出的走向、製程控制強度能否持續上升、中國營收占比與出口管制。",
                 limits=["製程控制強度只有一個校準點；上升率來自公司的 \u20622030 年模型（利害關係方）。", "出口管制法案三個情境都算入（少兩成到四成，假設），只扣新機台，沒有扣服務。", "服務、兩事業與營業費用的成長率是假設。", lambda m: (lambda r: f"同業中位數 {fmt(m.pe_peer, 1)} 倍等於東京威力科創一家的倍數；拿掉它，中位數是 {fmt(m.N('第 9 節', '拿掉東京威力科創：同業中位數', 'Val', f'B{r}'), 1)} 倍，十年係數一起重算後目標價 {fmt(m.N('第 9 節', '拿掉東京威力科創：目標價', 'Val', f'E{r}'), 0)} 美元，{'仍是' if rating(m.U(m.raw('Val', f'E{r}'))) == m.rate else '變成'}{rating(m.U(m.raw('Val', f'E{r}')))}。")(m.r("Val", "拿掉東京威力科創")), "公司說 \u20602027 年會跑贏市場（利害關係方說法），模型沒有另外調高製程控制強度：設備市場已上調，兩邊都加會重複計算。"]),
    "kyec": dict(foot_note="重點觀察中的公司說法、券商估計與 11 月營收取自公司公告與媒體報導，不是本頁程式讀出", name="京元電", why=_T("kyec", _kyec), relabel=_pk_hook("kyec", _kyec_pre, [("（原因在情境設定，見模型說明頁）", "（樂觀情境營收較高，折舊被攤薄）")]), repl=lambda m: [_pk_card(m, f"決定評等的是 2027 年營收：約 {fmt(_kyec_rev(m)[1], 0)} 億元以上才是中立，只有大摩那個量級到得了。", _kyec_ren(m)), *_pk_repl(m, "力成、Amkor 是第三季財報前後的共識，日月光、矽格、南茂是財報前舊值")], title="京元電子", code="2449", glob="kyec/dist/*京元電個股模型_v*.xlsx", cur="新台幣",
                 intro="京元電的 AI 加速器測試營收＝各平台加速器顆數（讀上游、乘情境顆數係數）× 每顆測試時間係數（含預燒，類比 Advantest 模型）× 京元電曝險 × 每顆等值營收（2026 年以券商估的 AI 占比 35% 校準）× 份額與單價相對值；非 AI 另設成長率。資本支出與營收增量連動，折舊照資本支出推。",
                 seg=[("AI 加速器測試", "AI 加速器測試營收"), ("非 AI", "非 AI 營收")], key=("AI 加速器測試營收", "AI 加速器測試"),
                 key_basis="顆數 × 每顆測試時間 × 曝險 × 每顆營收；AI 占比取券商說法（利害關係方），份額與單價相對值是假設",
                 charts=[("AI 加速器測試營收：三個情境差多少？", "AI 加速器測試營收", None, 1, 1, "＝顆數 × 測試時間係數 × 曝險 × 每顆營收 × 份額與單價相對值（假設）。"),
                         ("折舊攤提占營收多少？", "折舊攤提 ÷ 營收", "%", 100, 1, "折舊＝前一年 × 95%＋資本支出攤提（假設）；營收成長放慢時折舊比重上升，壓縮毛利率。", "CDEFG"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "現金營業成本＝固定成本＋變動成本 × 測試量（由季資料估計）；再扣折舊。")],
                 watch="月營收、季報毛利率與折舊、Rubin 測試放量、日月光與 Amkor 的測試擴產。",
                 inval="加速器顆數、京元電在 NVIDIA 測試的份額與單價、擴產後的稼動率與折舊。",
                 limits=["AI 占比取券商說法，份額與單價相對值、非 AI 成長是假設；非 AI 2027 年成長 35% 不是查到的數字：它原本是讓總營收等於「每季成長 5%」（約 605 億元）的餘項，AI 測試營收這次下修後沒有跟著調高，所以總營收比 605 億元低一些。", "2027 年營收增量高於京元電自有資本支出依過去比例能支撐的量，差額靠客戶自行寄售設備（公司要求；高盛估約七成測試機台為寄售）。", "公司不直接揭露折舊金額，由 EBITDA 減營業利益推得。"]),
    "towa": dict(name="TOWA", why=_T("towa", _towa), relabel=_hook("towa"), gm_lab="營業利益率", title="TOWA", code="6315 JP", glob="towa/dist/*TOWA個股模型_v*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", fyfmt=True, ed=1, gaap="日本會計準則", basis="日本會計準則合併財報；FY2026 錨定公司全年指引，FY2027 用公司對次年營收的說法。",
                 fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                 intro="TOWA 的 AI 封膠營收＝HBM 封膠新機（HBM 出貨位元 ÷ 晶粒容量 × 層數得出堆疊數，新機＝下一年堆疊增量＋汰換）＋2.5D 封膠新機（台積電 CoWoS 片數增量），以 FY2025 的 AI 錨點校準；非 AI 封膠跟組裝與封裝設備市場走。這條推導讓 FY2027 營收低於 FY2026，和公司訂單矛盾，所以 FY2027 改用公司說法與在手訂單，多出來的部分列為「訂單補足」（公司沒有揭露產品別，不拆 AI），FY2028 以後保留。營業利益＝FY2026 錨點＋增量營益率 × 營收變動。",
                 seg=[("半導體製造裝置", "半導體製造裝置事業"), ("新事業（TSS 等）", "新事業"), ("醫療器材", "醫療器材"), ("雷射", "雷射")], key=("AI 封膠（HBM", "AI 封膠（產能推導）"),
                 key_basis="下一年產能增量＋汰換；FY2025 的 AI 錨點與 HBM 比重是假設",
                 seg_pre="FY2025 的事業別營收是實績，AI 封膠的拆分是模型假設；半導體製造裝置在 FY2027 以後含訂單補足；",
                 vol_src="HBM 出貨位元讀自記憶體模型，CoWoS 片數讀自台積電模型（乘情境顆數係數）。",
                 charts=[("只用產能增量推，AI 封膠營收是多少？", "AI 封膠（HBM", None, 1, 1, "新機需求＝下一年產能的增量＋汰換。增量掉得比出貨本身快，所以 FY2027 急降。這和公司說法相反：公司說 HBM 設備一年的量會是原先估計的 1.5 到 2 倍；兩者的差額放在下一張圖的「訂單補足」。"),
                         ("公司訂單比產能推導多出多少營收？", "訂單補足", None, 1, 1, "＝FY2027 營收（樂觀：最近 12 個月接單；基準：公司說法；保守：在手訂單乘過去最低轉換率）減去產能推導；FY2028 起樂觀與基準全部保留、保守保留一半（假設）。基準的補足比樂觀大：樂觀的產能推導已經高很多，要補的少。", "EFG"),
                         ("AI 封膠占營收多少？", "AI 封膠占營收", "%", 100, 0, "AI 封膠 ÷ 總營收。高利潤的壓縮成形還不是營收主體。"),
                         ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "營業利益＝FY2026 錨點＋增量營益率（由十年實績迴歸，R² 0.83）× 營收變動，再加情境調整。")],
                 watch="單季接單是否低於 110 億日圓、在手訂單是否低於 400 億、全年指引、HBM 與 CoWoS 擴產。",
                 inval="次年營收與訂單的落差、HBM 與 CoWoS 擴產速度、營益率。",
                 limits=["AI 錨點、HBM 比重與汰換比例是假設；設備需求按產能增量推，對成長率很敏感。", "產能增量推導和公司訂單對不上，差額直接列為「訂單補足」，沒有拆出是哪種設備；FY2028 以後保留多少是假設。", "次年營收的說法取自法說會逐字稿（第三方整理）；東京精密的每股盈餘是財報前的共識。", "面板級封裝（公司稱 FY2026 下半開始）沒有建模。"]),
    "lite": dict(name="Lumentum", why=_T("lite", _lite), relabel=_lite_hook, repl=_lite_repl, foot_note="合併的時程、破局費、公司預測與股東會日期取自公司公告與媒體報導", watch_top=_lite_watch, core="市場路徑以外的營收能有多少、毛利率能不能守住（獨立估值；股價主要看併購）", v01="LiteM", title="Lumentum", code="LITE", glob="lite/dist/*Lumentum個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP", basis="公司公布的非 GAAP 口徑（排除股票薪酬等項目，明細見模型損益頁的註記）。",
                 fy="會計年度到 6 月底前後（FY2027＝\u20622026 年 7 月至 \u20622027 年 6 月）",
                 intro="Lumentum 的營收先按日曆年推：雷射晶片＝AI 可插拔光模組市場（讀上游網通模型、乘情境顆數係數）÷ 模組單價 × 每模組雷射數 × 雷射單價 × Lumentum 有效份額；光模組、光路交換器（OCS，按 Google TPU 顆數）與共同封裝光學另列；另加一條上游市場沒有涵蓋的營收（CPO／NPO／scale-up 與長約），金額＝公司自己的預測與市場路徑差距的四成 [Assumed]；再換成會計年度，分成元件與系統兩塊（公司揭露的口徑）。",
                 seg=[("元件（雷射晶片等）", "元件營收（Components）", "blk"), ("系統（光模組、OCS 等）", "系統營收（Systems）", "blk")], key=("元件營收（Components）", "元件"),
                 key_basis="公司揭露元件與系統兩塊；元件裡的雷射份額由殘差推得，份額相對值、雷射單價與每模組雷射數是假設",
                 seg_pre="FY2025、FY2026 的元件與系統營收是實績；AI 相關的產品拆分不是公司揭露；",
                 charts=[("元件營收：三個情境差多少？", "元件營收（Components）", None, 1, 2, "＝雷射晶片＋電信與 DCI＋共同封裝光學＋市場路徑以外的營收＋工業與 3D 感測的一半（日曆年換成會計年度）。公司沒有揭露長約金額；市場路徑以外的營收、雷射份額相對值與單價都是假設。"),
                         ("系統營收：三個情境差多少？", "系統營收（Systems）", None, 1, 2, "＝光模組＋光路交換器（OCS）＋工業與 3D 感測的一半；OCS 跟 Google TPU 顆數走（假設）。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率路徑 54.5%、53.5%、51.5%（FY2027–FY2029）是假設：起點接最近一季實績與第二季指引，之後隨雷射供給缺口收斂、價格回落而下降。")],
                 watch="與 Marvell 的合併進度（股東會 \u20622027 年 2 月 9 日、反托拉斯審查）、季報營收與指引、雷射單價與每模組雷射數（矽光替代 EML）、OCS 與共同封裝光學訂單。",
                 inval="雷射晶片的份額與單價、AI 光模組市場、合併案的完成與條件。",
                 limits=["產品拆分、雷射單價、每模組雷射數與份額相對值是假設；雷射份額由殘差推得。", "模型是獨立經營的估值，換股價值只作對照、不進目標價；因監管沒過而破局時 Marvell 付 32 億美元（約每股 35 美元），也沒有入模。", "市場路徑以外的營收：公司為併購所做的內部預測是 FY2027 營收 75 億、FY2028 營收 140 億美元（媒體整理申報文件，原文表格沒有讀到）；基準只採它與市場路徑差距的四成。四成沒有直接證據，是取公司說法與市場路徑之間。", lambda m: _aaoi_in(m, range(28, 33)), "上游網通模型\u20602028 年的模組數比券商出貨預測低。"]),

    # ───── 任務 C14（2026-12-19）：AI 算力地圖新增閱讀頁 ─────
    "cbrs": dict(name="Cerebras", v01="CbrsM", noadj_why="上市未滿一年，沒有十年倍數", why=_T("cbrs", _cbrs), relabel=_cbrs_fix, title="Cerebras Systems", code="CBRS", glob="cbrs/dist/*Cerebras個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", gaap="非 GAAP",
                 basis="公司核心（非 GAAP）口徑；每股盈餘與營業利益扣經常性股票薪酬，不扣客戶認股權證攤銷與上市一次性費用。",
                 core="2028 年營收已照合約認列時程算，剩下的是雲端營收值不值得用晶片公司的營收倍數",
                 intro="Cerebras 的營收＝推論雲端（平均計費 MW × 每 MW 年營收）＋系統銷售。每 MW 年營收由 OpenAI 750 MW 合約的金額與年限推得（有利害關係），平均計費 MW 是三個情境的假設，基準情境 2028 年由季報的合約認列時程反推；擴建資本支出＝新增計費 MW × 每 MW 資本支出。估值用現金流折現與同業股價營收比（AI 運算晶片同業）各半。",
                 seg=[("推論雲端", "雲端核心營收"), ("系統銷售（硬體）", "硬體核心營收")], key=("雲端核心營收", "雲端"), y0=2026,
                 seg_pre="雲端營收＝平均計費 MW × 每 MW 年營收；硬體＝2026 年錨點 × 情境年增；",
                 key_basis="平均計費 MW × 每 MW 年營收；兩者都含假設，單價由合約推得（有利害關係）",
                 charts=[("平均計費 MW：三個情境差多少？", "平均計費 MW", "MW", 1, 0, "基準的 2028 年由季報反推：未認列合約 261 億美元，約 33% 在 2028 年 9 月底前認列，並假設賣硬體的合約也含在裡面（季報沒有拆）；樂觀＝基準再加 9 月底後新簽約的 90 MW，保守＝上線延後、不擴大 [Assumed]。", "DEFG"),
                         ("每 MW 年營收：三個情境差多少？", "每 MW 年營收", "百萬美元／MW", 1, 2, "由 OpenAI 合約金額 ÷ MW ÷ 年限推得（承諾容量與年限是季報原文，金額只有二手摘要，有利害關係）；合約價本身固定，每年下降反映新客戶與續約單價較低 [Assumed]。", "DEFG")],
                 watch="OpenAI 以外的新客戶與計費 MW 上線時程、每季核心營收與毛利率、擴建資本支出與現金餘額、上市解禁的賣壓。",
                 inval="晶片同業的股價營收比、2028 年平均計費 MW（上線時程）、雲端毛利率能否到公司說的五成以上、每 MW 資本支出（模型用 9 百萬美元，Tokenomics 隱含值較高）。",
                 limits=["OpenAI 合約單價與 MW 口徑未公開，由公司資料推得（有利害關係）。", lambda m: f"每 MW 資本支出 9 百萬美元沒有公司揭露；三個情境都改用 Tokenomics 隱含的 22.6 時，現金流折現歸零，目標價約 82 美元（{spct(m.U(82), 0)}，另行試算）。", "股票薪酬占營收假設由 2027 年 22% 線性降到 2032 年 6%，金額會先升後降，路徑不自然；只把基準情境的終點改成 8%，目標價約少 0.7%（12 月 24 日收盤重算）。", "2026 年錨點含第四季指引（尚未實現）；共識 2027–2028 年預估未取得。", "微軟（11 月簽約）與 NVIDIA 的合約金額、MW 都沒有揭露，公司沒有為此另發重大訊息；季報的未認列合約不含 9 月底後簽的約，模型沒有另外加入。", "上市未滿一年，β 用產業值，沒有本公司的十年倍數。"],
                 no_upstream=True, up_note="",
                 repl=[("同業比較法的每股盈餘期間。", "同業比較法的每股營收期間。"), ("一年每股盈餘（", "一年每股營收（"),
                       ("同業比較是同業倍數（含歷史相對倍數調整）乘上本公司的前瞻獲利或淨值", "同業比較是同業股價營收比（上市未滿一年，不做歷史倍數調整）乘上本公司的前瞻每股營收")]),
    "nanya_pcb": dict(name="南電", core="ABF 漲價與交換器載板需求能不能讓 2027 年獲利跳升，之後又能留住多少", why=_T("nanya_pcb", _nanya), relabel=_edge_first("nanya_pcb", _nanya_edge), title="南亞電路板", code="8046", glob="nanya_pcb/dist/*南電個股模型_v*.xlsx", cur="新台幣",
                      intro="南電的 ABF 載板營收＝需求與產能取小；需求以網通交換器載板為主（隨網通模型的交換晶片與交換器市場），加上 AI 加速器顆數 × 每顆載板金額 × 南電份額（2%）與非 AI ABF；產能照公司說法每年增加約 5%–10%，靠去瓶頸與昆山廠爬坡。BT 載板（約三成營收）以漲價為主。",
                      seg=[("ABF 載板", "ABF 載板"), ("其他（BT 載板、電路板）", "", "rest")], key=("AI 載板", "AI 載板"), y0=2026,
                      seg_pre="ABF 與其他的拆分含模型推估；", repl=lambda m: [("tsmc 顆數係數", "台積電顆數係數"), ("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘，全庫同一張表；欣興、景碩是第三季財報後的共識，Ibiden、三星電機、AT&S 是財報前的舊值，但決定中位數的是欣興）"), ("；同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", "。預設：下次全面更新時重抓。"), ("（用較早的前瞻每股盈餘按股價變動換算）", "（收盤 ÷ 未來 12 個月共識每股盈餘）"), _sub_card(m, False)] + _sub_repl(m),
                      key_basis="交換器載板（隨網通模型）＋AI 加速器顆數 × 每顆載板金額 × 南電份額；拆分公司未揭露，份額是假設",
                      charts=[("AI 載板營收：三個情境差多少？", "AI 載板", None, 1, 1, "AI 載板＝交換器載板＋AI 加速器載板（顆數 × 每顆載板金額 × 南電份額）＋其他 AI 載板（校準殘差）；基準與保守情境 2028 年起對上游顆數打折。", "DEFG"),
                              ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利以現金流通率近似：ABF 與 BT 漲價年度化推高 2027 年毛利率，之後漲價退潮、折舊增加（假設）。")],
                      watch="ABF 與 BT 載板報價、交換器載板拉貨、AMD 伺服器 CPU 載板認證進度、月營收與季毛利率。",
                      inval="ABF 漲價能否延續到 2027 年之後、交換器載板需求、南電在 AI 加速器載板的份額、南電是否仍該有比同業高的本益比、同業倍數（由欣興的市場共識獲利決定）。",
                      limits=["加速器、交換器與 CPU 載板的拆分公司未揭露，其他 AI 載板是校準殘差。", "份額與漲價年度化是假設；產能照公司說的年增幅度換算。份額與 Ibiden、欣興、景碩合計不超過 100%。", "毛利用現金流通率近似，沒有建分廠稼動率；AMD 伺服器 CPU 認證沒有建入。", "新廠資本支出未定，現金流折現的現金流可能偏高。", "一般 ABF 載板也算漲價 15%，沒有南電自己的報價可對；而且之後沒有跟著 AI 載板一起退價，這點偏樂觀。", "沒有計入美國出口管制法案：公司沒有揭露中國營收，載板也不是法案的直接對象。"]),
    "delta": dict(repl=[("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）")], name="台達電", core="800V 讓每 kW 電源內容上升，能不能抵銷份額流失，讓 AI 營收在 2027–2028 年維持高成長", why=_T("delta", _delta), relabel=_hook("delta"), title="台達電子", code="2308", glob="delta/dist/*台達電個股模型_v*.xlsx", cur="新台幣",
                  intro="台達電的 AI 營收＝部署 GW（AI IT 資本支出 ÷ 每 GW IT 資本支出）×（AI 電源每 kW 內容 × 台達電份額＋液冷每 GW 營收）；非 AI 的電源、基礎設施、自動化、交通以成長率推。800V 高壓直流把交流轉直流移到機架外，每 GW 可做的金額變大，同時同業追趕份額。",
                  seg=[("電源及零組件", "電源及零組件"), ("基礎設施", "基礎設施"), ("自動化", "自動化"), ("交通", "交通")], key=("AI 電源營收", "AI 電源"),
                  seg_pre="2025 年分部營收是公司揭露；",
                  key_basis="部署 GW × 每 kW 電源內容 × 台達電份額；2028 年起每 kW 內容與份額相對值是假設",
                  charts=[("AI 電源營收：三個情境差多少？", "AI 電源營收", None, 1, 1, "＝部署 GW × 每 kW 電源內容 × 台達電份額；2028 年起每 kW 內容（800V）與份額相對值是假設 [Assumed]，基準與保守情境照上游顆數打折。"),
                          ("液冷營收：三個情境差多少？", "液冷營收", None, 1, 1, "＝部署 GW × 液冷每 GW 營收；公司說液冷約占 2026 年營收 13%。"),
                          ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率依產品組合推：AI 電源毛利率較高，存貨跌價與零組件成本是壓低因素 [Assumed]。")],
                  watch="800V 高壓直流電源的出貨時點與每 kW 內容、主要雲端客戶的機架電源份額、液冷營收、月營收與毛利率。",
                  inval="800V 高壓直流的每 kW 內容、AI 電源份額（同業追趕）、液冷營收、零組件成本。",
                  limits=["公司說的「AI 相關約一半」是整個資料中心業務（AI 電源約 25%、液冷約 13%，其餘是不斷電與電力設備），與模型的 AI 電源、液冷占比口徑相符。", "基礎設施裡非 AI 部分的成長，三個情境用同一組數字，沒有跟著部署量分開。", "市場共識目標價是 2026-10-22 的（第三季財報前），不宜拿來和本頁目標價對照。", "2028 年起每 kW 內容（800V）與份額相對值是假設，是 2028 年每股盈餘最敏感的輸入。", "部署 GW 以 VR200 的每 GW IT 資本支出換算；ASIC 機架每 GW 資本支出較低，GW 可能低估。", "十年本益比只有一個來源，且 2016–2019 年是 AI 之前的低倍數。"]),
    "sndk": dict(name="SanDisk", v01="SndkM", core="NAND 的高價能維持多久", why=_T("sndk", _sndk), relabel=_hook("sndk"), title="SanDisk", code="SNDK", glob="sndk/dist/*SanDisk個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="GAAP",
                 basis="美國一般公認會計原則（GAAP）稀釋每股盈餘；2025 年 2 月分拆上市，FY2025 沒有完整的毛利與營業利益。",
                 repl=lambda m: [("@before:t2", _M["sndk"].t2b), ("倍數＝股價 ÷ 下一個會計年度末的共識每股淨值（個別來源見模型）。", "倍數＝股價 ÷ 約 2027 年底的共識每股淨值（Kioxia 會計年度到 3 月，由前後兩個年底內插；個別來源見模型）。"), ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）")],
                 fy="會計年度到 6 月底（FY2027＝\u20622026 年 7 月至 \u20622027 年 6 月）",
                 intro="SanDisk 是純 NAND 公司：營收＝位元出貨（隨產業位元需求與份額）× NAND 合約價，AI 推論帶動的企業級 SSD 列在資料中心；產能與 Kioxia 合資。三個情境的差別主要在 NAND 價格路徑（\u20602027 年起分開，FY2028 差距才拉大）。估值用現金流折現與同業股價淨值比各半。",
                 seg=[("資料中心", "資料中心"), ("邊緣", "邊緣"), ("消費", "消費")], key=("資料中心：AI", "AI 相關資料中心"), y0=2026,
                 seg_pre="分部是公司揭露的資料中心、邊緣、消費三塊；",
                 key_basis="AI 企業級 SSD 位元 × 價格；位元需求讀上游，價格路徑是假設",
                 charts=[("資料中心營收：三個情境差多少？", "資料中心", None, 1, 1, "資料中心＝企業級 SSD 位元 × 價格；AI 相關位元讀上游推論需求，三情境的價格路徑不同 [Assumed]。", "DEFG"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率＝1 −（每位元成本 ÷ 每位元價格）；價格路徑是假設，成本依製程轉換逐年下降。", "DEFG")],
                 watch="NAND 合約價（每季）、企業級 SSD 出貨、Kioxia 合資的產能與資本支出、季報毛利率。",
                 inval="NAND 合約價能維持多久、AI 企業級 SSD 的位元需求、產業擴產。",
                 limits=["NAND 價格路徑是假設，是每股盈餘最敏感的輸入。", "FY2025 只有部分實績（分拆上市前的期間）。", "同業比較用股價淨值比，沒有本公司的十年倍數。"]),
    "cohr": dict(name="Coherent", core="五年長約能不能如期放量、毛利率能不能升上去，足以付得起擴產", why=_T("cohr", _cohr), relabel=_cohr_hook, repl=_cohr_repl, foot_note="長約金額、公司目標與出口管制法案取自公司法說與媒體報導", title="Coherent", code="COHR", glob="cohr/dist/*Coherent個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP",
                 basis="公司公布的非 GAAP 口徑（排除股票薪酬、併購攤銷等項目，明細見模型損益頁的註記）。",
                 fy="會計年度到 6 月底（FY2027＝\u20622026 年 7 月至 \u20622027 年 6 月）",
                 intro="Coherent 的資料中心營收＝AI 可插拔光模組市場（網通模型）× Coherent 有效份額（光模組加自製雷射與元件）× 單價係數＋共同封裝光學（公司的 PhotonLink 產品線；五年 200 億美元長約只認一部分）；通訊、工業另依成長率推。",
                 seg=[("資料中心", "資料中心"), ("通訊", "通訊"), ("工業", "工業")], key=("資料中心", "資料中心"),
                 seg_pre="FY2025 的分部營收是實績；",
                 key_basis="AI 光模組市場 × 有效份額 × 單價係數＋PhotonLink 與長約；份額相對值與長約放量速度是假設",
                 charts=[("資料中心營收：三個情境差多少？", "資料中心", None, 1, 1, "＝AI 可插拔光模組市場 × 有效份額 × 單價係數＋PhotonLink 與五年長約；市場讀網通模型的同字母情境，份額相對值與長約逐年金額是假設 [Assumed]。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "非 GAAP 毛利率路徑是假設：FY2028 42.5%、FY2029 44%；公司說 \u20602028 年底前會有單季超過 45%，只採一部分 [Assumed]。")],
                 watch="PhotonLink 能否如公司所說在 \u20622027 年底前單季超過 2.5 億美元、長約 \u20622028 年初能否放量；季報資料中心營收、資本支出與客戶預付款、1.6T 光模組份額（對新易盛、中際旭創）、毛利率。",
                 inval="可插拔光模組份額、單價與毛利率、AI 光模組市場。",
                 limits=["份額相對值、長約逐年金額、毛利率路徑都是假設；公司只說長約五年 200 億美元，沒有給逐年金額；基準 \u20602028 年只認年平均的四分之一、\u20602029 年認一半。", "美國對中國的晶片出口管制法案與 11 月核准的 20 億美元買回沒有入模。", lambda m: _aaoi_in(m, range(28, 32)), "資料中心金額是推導值；有效份額含賣給其他模組廠的雷射元件，與同業份額有部分重疊。", "十年本益比是 GAAP 倍數、有效年數少，套在非 GAAP 每股盈餘上偏高估。"]),
    "fabrinet": dict(name="Fabrinet", repl=_repl_fabrinet, core="DCI 與 HPC 接上成長後，市場還願意給 Fabrinet 比代工同業高多少的本益比", why=_T("fabrinet", _fabrinet), relabel=_hook("fabrinet"), title="Fabrinet", code="FN", glob="fabrinet/dist/*Fabrinet個股模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="非 GAAP",
                     basis="公司公布的非 GAAP 口徑（排除股票薪酬與全球最低稅補充稅等，明細見模型損益頁的註記）。",
                     fy="會計年度到 6 月底（FY2027＝\u20622026 年 7 月至 \u20622027 年 6 月）",
                     intro="Fabrinet 的資料中心營收＝AI 可插拔光模組市場（網通模型）× Fabrinet 光模組有效份額（客戶代工）× 單價係數＋CPO 光學 × CPO 份額＋DCI＋HPC；通訊基礎設施、車用工業另依成長率推。",
                     seg=[("資料中心", "資料中心"), ("通訊基礎設施", "通訊基礎設施"), ("車用、工業與其他", "車用、工業與其他")], key=("資料中心", "資料中心"),
                     seg_pre="FY2025 的分部營收是實績；",
                     key_basis="AI 光模組市場 × 代工有效份額 × 單價＋DCI＋HPC；份額相對值是假設",
                     charts=[("資料中心營收：三個情境差多少？", "資料中心", None, 1, 2, "＝光模組（市場 × 代工份額 × 單價係數）＋DCI＋HPC；光模組份額相對值與單價係數是假設 [Assumed]。"),
                             ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "代工營收含料件轉嫁，毛利率低且平穩；路徑是假設。")],
                     watch="季報資料中心營收（光模組、DCI、HPC 拆分）、主要客戶的光模組代工份額、新廠爬坡與毛利率。",
                     inval="市場給 Fabrinet 的本益比溢價（歷史 1.65 倍、現在約 1.35 倍）、主要客戶的光模組代工份額、DCI 與 HPC 成長、毛利率。",
                     limits=["光模組份額相對值、CPO 份額、毛利率路徑都是假設。", "光模組、DCI、HPC 的金額取自法說轉述與推導。", "代工營收含料件轉嫁，有效份額與模組廠出貨份額口徑不同。", "市場共識目標價 549 美元是 2026-12-12 的媒體彙整，只看到標題，沒有家數與區間。對帳表的年度每股盈餘共識是財報前的值，只供對照。", "Jabil 的 FY2028 每股盈餘是由 GAAP 共識換算的，不是公司口徑的共識原值；它和 Flex 決定同業中位數。", "資本支出占營收由 FY2026 的 5.4% 起逐年降到 3.5%；最近一季是 10.8%（含約 0.77 億美元買園區）。一直維持 5.4% 的結果見表 2b，評等不變。", "美國對中國的晶片出口管制法案預計 ⁢2027 年 1 月 1 日成為法律，模型沒有納入，也沒有查公司受影響的金額。"]),
    "amkr": dict(name="Amkor", core="AI 封裝的成長能不能抵過通訊停滯與亞利桑那廠的折舊", why=_T("amkr", _amkr), relabel=_pk_hook("amkr", lambda m: f"<b>中立是兩個相反答案的平均：</b>只看現金流折現是{rating(m.U(m.tp_dcf))}，只看同業比較是{rating(m.U(m.tp_cadj))}，不宜單獨作為方向依據。新增營收的現金毛利率若維持 2026 年的 58%，會是買進。美國晶片出口管制法案預計 ⁢2027 年 1 月 1 日成為法律，影響沒有放進模型。"), foot_note="重點觀察與頁首中的公司目標、券商估計與法案內容取自公司公告與媒體報導，不是模型輸出", repl=lambda m: [_pk_card(m, "往上翻成買進要靠更高的現金毛利率；非輝達平台的係數只適用一部分客戶，所以只當上緣。"), *_pk_repl(m, "力成、京元電是第三季財報前後的共識，日月光、矽格、南茂是財報前舊值，其中矽格決定中位數")], title="Amkor Technology（艾克爾）", code="AMKR", glob="amkr/dist/*艾克爾個股模型_v*.xlsx", cur="美元", unit="美元", munit="百萬美元", gaap="GAAP",
                 basis="美國一般公認會計原則（GAAP）稀釋每股盈餘，歸屬母公司。",
                 intro="Amkor 的 AI 先進封裝營收＝AI 加速器顆數 × 後段委外比例 × Amkor 份額 × 每顆封測金額（隨封裝面積上升）；其餘是通訊（主要客戶 Apple）、車用與工業、消費與非 AI 運算，依成長率推。亞利桑那廠的啟動成本與折舊壓低毛利率。",
                 seg=[("運算（含 AI 先進封裝）", "運算合計"), ("通訊", "通訊"), ("車用、工業與其他", "車用、工業與其他"), ("其他", "", "rest")], key=("AI 先進封裝", "AI 先進封裝"),
                 seg_pre="2025 年分部營收是實績；",
                 key_basis="加速器顆數 × 委外比例 × 份額 × 每顆封測金額；金額公司未揭露，委外比例與份額是假設",
                 charts=[("AI 先進封裝營收：三個情境差多少？", "AI 先進封裝", None, 1, 0, "＝AI 加速器顆數 × 後段委外比例 × Amkor 份額 × 每顆封測金額；2026 年由公司「約三倍」的說法反推，委外比例與份額是假設 [Assumed]。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "本業毛利依現金流通率推，再扣亞利桑那廠的啟動成本與折舊 [Assumed]。")],
                 watch="美國晶片出口管制法案的施行細節（中國客戶營收）、季報運算營收與 AI 先進封裝說法、主要手機客戶的拉貨、亞利桑那廠時程與補助、資本支出。",
                 inval="AI 先進封裝份額與委外比例、通訊營收、亞利桑那廠的成本。",
                 limits=["AI 先進封裝金額公司未揭露，委外比例與份額是假設。", "每顆封測金額只隨封裝面積變動，沒有分 2.5D、扇出與測試。", "亞利桑那營收可能部分替代亞洲既有產能，模型當作增量。", "亞利桑那第二期（合計約 120 億美元）的支出與營收都沒有放進模型；公司說 2028–2029 年資本支出仍在高檔，模型那兩年只有約 12 至 13 億美元，這是不利方向。", "公司說 2027 年運算業務可望維持甚至加速（法說整理的 AI 譯文，原文在付費牆後），模型 2027 年運算成長較慢；份額都多一成的結果見表 2b。", lambda m: f"2028 年每股盈餘 {fmt(m.B('EPS')[3] if hasattr(m, 'B') else _B(m, 'EPS')[3], 2)} 美元，高於公司 2026 年 5 月的目標 2.50（±0.25）；毛利率和目標 17.5% 相近，差別主要是 2026 年營收基期變高。"]),
    "ajinomoto": dict(name="味之素", core="AI 載板需求能讓 ABF 成長多少、對集團每股盈餘貢獻多少", why=_T("ajinomoto", _ajinomoto), relabel=_ajinomoto_hook, gm_lab="事業利益率", title="味之素（Ajinomoto）", code="2802 JP", glob="ajinomoto/dist/*味之素個股模型_v*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", fyfmt=True, ed=1, gaap="IFRS",
                      basis="國際財務報導準則（IFRS）合併財報，歸屬母公司；事業利益是公司自訂的利益指標。FY2026 錨定公司 2026 年 11 月修正的全年預測。",
                      fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                      intro="味之素的機能材料事業（FM，主要是 ABF 增層膜）營收＝FY2026 錨點 ×〔AI 用：AI 加速器有效顆數 × 每顆載板面積層數 × 份額；非 AI：成長率〕× 需求滿足率（可出貨量上限）× ABF 價格指數；其他事業（調味料、冷凍食品、生技醫藥）以成長率與利益率推，不隨 AI 情境。",
                      seg=[("機能材料（FM，含 ABF）", "ファンクショナルマテリアルズ"), ("其他事業（食品、生技醫藥）", "", "rest")], key=("其中 AI 用", "ABF（AI 用）"), y0=2026,
                      seg_pre="公司不單獨揭露 ABF；FM 用子部門揭露值，AI 用占比是假設；", repl=lambda m: _pcb_repl("（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；龜甲萬、明治、Kewpie、McCormick、Nestlé 是財報後的共識，其餘 6 家是 8–10 月的舊值）", "（預估獲利：5 家為 11–12 月、財報後；6 家為 8–10 月舊值）", "市場共識目標價是 11 月 25 日更新的；11 家同業裡 6 家的預估獲利是財報前舊值。預設：下次全面更新時重抓。") + [("tsmc 成品", "台積電成品")],
                      key_basis="AI 加速器顆數 × 每顆載板面積層數 × 份額 × 價格指數，受可出貨量上限限制；AI 占比、價格與上限是假設",
                      charts=[("AI 用 ABF 營收：三個情境差多少？", "其中 AI 用", None, 1, 1, "＝AI 加速器有效顆數 × 每顆載板面積層數 × 份額 × 價格指數，再與可出貨量上限取小；三個情境都沒有碰到上限（上限是假設）。", "DEFG"),
                              ("FM 事業利益占集團多少？", "FM 事業利益 ÷ 事業利益", "%", 100, 0, "FM 事業利益率隨價格與單位成本變動；其他事業的利益率是假設。")],
                      watch="FM 事業的季營收與事業利益、ABF 價格與產能擴充、AI 加速器載板需求、食品本業的成長。",
                      inval="ABF 價格能不能守住、AI 占比、同業名單的選法。",
                      limits=["公司不單獨揭露 ABF 與 AI 占比；AI 用占 FM 的比例是假設。", "ABF 價格指數是假設，營運面對目標價影響最大；公司宣布漲約三成是媒體報導，實際漲了多少沒有揭露。可出貨量上限也是假設，但基準情境沒有碰到。", "每顆載板面積與層數年增 18% 借自 Ibiden 模型；AI 占電子材料四成的來源是要求公司改革的股東，有利害關係。", "11 家同業裡有 6 家（日清食品、Resonac、東京應化、日東紡、信越化學、Ibiden）的預估獲利是 今年 8–10 月、財報前的舊值，財報後的共識沒有取得。這 6 家同時少 10% 或多 10%，評等都還是中立。", "同業與歷史倍數用哪一份名單會改變評等：只用食品 6 家是放空。", "FY2026 錨點用公司修正預測；上半年 FM 已達全年預測的五成以上，隱含下半年放緩。"],
                      ),
    "lrcx": dict(name="Lam Research", banner=lambda m: _head_lrcx(m), core="設備支出放緩或出口管制加嚴時，FY2027 以後的盈餘撐不撐得住", why=_T("lrcx", _lrcx), relabel=_hook("lrcx"), title="Lam Research（科林研發）", code="LRCX", glob="lrcx/dist/*科林研發模型_v*.xlsx", cur="美元", unit="美元", munit="十億美元", fyfmt=True, gaap="GAAP",
                 basis="美國一般公認會計原則（GAAP）稀釋每股盈餘。",
                 fy="會計年度到 6 月底（FY2027＝\u20622026 年 7 月至 \u20622027 年 6 月）",
                 intro="Lam 的系統營收＝份額係數 × 晶圓前段設備支出的記憶體與代工邏輯分項（讀設備市場模型的同字母情境），客戶支援（CSBG）依成長率推；三個情境都計入出口管制法案（中國系統營收自 \u20602027 年起，樂觀與基準少 20%、保守少 40%）。",
                 repl=_repl_lrcx, vol_src="模型的量是晶圓前段設備市場（讀設備市場模型），其中 AI 相關的部分跟產業部署量走。", recon_src="模型讀設備市場模型，其中 AI 相關的設備跟產業部署量走；產業部署量讀自 Siliconomics，",
                 seg=[("系統", "系統營收"), ("客戶支援（CSBG）", "CSBG")], key=("系統營收", "系統"),
                 seg_pre="FY2025 的分部營收是實績；",
                 key_basis="份額係數 × 前段設備支出（記憶體與代工邏輯）；份額只用 \u20602026 年校準一點",
                 charts=[("系統營收：三個情境差多少？", "系統營收", None, 1, 1, "三情境直接用設備市場模型：樂觀 \u20602029 年見頂、基準 \u20602028 年持平、保守 \u20602028 年下滑一成多，三個情境都已扣中國出口管制 [Assumed]。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率依營收規模與產品組合推，路徑是假設。")],
                 watch="季報營收與指引、記憶體廠與晶圓代工的 \u20602027 年資本支出、出口管制法案的設備清單與施行細則、中國營收占比與出口管制。",
                 inval="晶圓前段設備支出的走向、中國營收與出口管制、份額能否持續優於設備市場。",
                 limits=["份額係數只用 \u20602026 年校準一點，之後份額不變；公司稱連續三年優於設備市場，若延續則模型偏低。設備市場的 \u20602027 年已經上調，所以沒有再加份額上升，以免重複計算。", "客戶別占比用設備與升級營收口徑套用到系統營收。", "中國以總營收占比代用，出口管制折損是假設；客戶支援（CSBG）沒有扣，若法案也限制維修，影響會更大。"]),
    "besi": dict(name="BESI", core="2027 年 CoWoS 增速放緩後，邏輯導入與 HBM 混合鍵合能否接棒", why=_T("besi", _besi), relabel=_hook("besi"), title="BE Semiconductor Industries（BESI）", code="BESI NA", glob="besi/dist/*BESI模型_v*.xlsx", cur="歐元", unit="歐元", munit="百萬歐元", gaap="IFRS",
                 basis="國際財務報導準則（IFRS）合併財報。",
                 intro="BESI 的混合鍵合營收：邏輯（SoIC 類）＝AI 先進封裝晶圓 × 混合鍵合導入比例，HBM＝HBM 晶粒 × 混合鍵合占比 ÷ 機台產能，兩者換成新機需求；傳統貼合機等主流業務隨設備市場循環。",
                 seg=[("混合鍵合", "混合鍵合"), ("主流業務", "主流業務")], key=("混合鍵合", "混合鍵合"),
                 seg_pre="混合鍵合與主流業務的拆分公司未揭露，2026 年混合鍵合占比 25% 是假設；",
                 key_basis="邏輯先進封裝晶圓 × 導入比例＋HBM 晶粒 × 混合鍵合占比；拆分、單價與產出都未揭露",
                 charts=[("混合鍵合營收：三個情境差多少？", "混合鍵合", None, 1, 0, "＝邏輯（先進封裝晶圓 × 導入比例）＋HBM（晶粒 × 混合鍵合占比 ÷ 機台產能）換成新機需求；導入比例與 HBM 混合鍵合占比是假設 [Assumed]。"),
                         ("毛利率往哪裡走？", "毛利率", "%", 100, 1, "毛利率依產品組合推（混合鍵合較高）；保守情境另扣毛利率 [Assumed]。")],
                 watch="公司 16 週策略檢討的結論（預計 2027 年 1 月初）、混合鍵合訂單與出貨、HBM4E／HBM5 是否改用混合鍵合。",
                 inval="邏輯導入比例、HBM 改用混合鍵合的時點、主流業務的設備循環。",
                 limits=["混合鍵合營收、HBM／邏輯拆分、機台單價與產出都未揭露。", "邏輯導入比例沒有資料，只有斜率有作用。", "以台積電先進封裝需求代表 AI 邏輯先進封裝規模（類比）。"]),
    "accretech": dict(name="東京精密", repl=(("有 1 格未通過（PL!D38）", "有 1 格差 0.01 日圓（FY2026 每股盈餘對公司指引，股數四捨五入造成，不影響估值）"),
                      ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）")), core="AI 測試與先進封裝的增量能否撐過設備循環", why=_T("accretech", _accretech), relabel=_hook("accretech"), gm_lab="營業利益率", title="東京精密（Accretech）", code="7729 JP", glob="accretech/dist/*東京精密個股模型_v*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", fyfmt=True, ed=0, gaap="日本會計準則",
                      basis="日本會計準則合併財報，歸屬母公司；FY2026 錨定公司全年指引。",
                      fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                      intro="東京精密約八成營收是半導體設備（探針台約七成、切割／研削／CMP 約三成），其餘是計測機器。設備營收＝FY2026 錨點（公司指引）× 設備市場指數（讀設備市場模型的同字母情境）× 超額成長因子 × 中國因子；計測機器依成長率推。",
                      seg=[("探針台", "探針台"), ("加工裝置", "加工裝置"), ("計測機器", "計測機器")], key=("探針台", "探針台"),
                      seg_pre="探針台與加工裝置的比例取自公司的定性說法；",
                      key_basis="設備市場指數 × 超額成長 × 中國因子；拆分比例取自公司定性說法，超額成長是假設",
                      charts=[("探針台營收：三個情境差多少？", "探針台", None, 1, 1, "＝FY2026 錨點 × 設備市場指數 × 超額成長 × 中國因子；三情境讀設備市場模型，超額成長與中國變化是假設 [Assumed]。"),
                              ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "營業利益＝FY2026 錨點＋邊際利益率 × 營收變化 [Assumed]。")],
                      watch="季報受注與指引、HPC 與 HBM 探針台需求、中國營收、日圓匯率。",
                      inval="設備市場循環、AI 測試的超額成長、中國營收、倍數是否重估。",
                      limits=["探針台、切割、研削、CMP 的個別金額與市占沒有一手資料。", "中國營收占比以第一季受注代替；超額成長與中國變化是假設。", "折舊與資本支出只以占營收的比例估計，沒有逐項推導新廠；也沒有建匯率。"]),
    "tel": dict(name="TEL", core="前段設備循環能撐多久", why=_T("tel", _tel), relabel=_evhook("tel"), repl=lambda m: _eq_repl("tel", m), vol_src="模型的量是晶圓廠設備市場（讀設備市場模型），其中 AI 相關的部分跟產業部署量走。", recon_src="模型讀設備市場模型，其中只有 AI 相關的設備跟產業部署量走；產業部署量讀自 Siliconomics，", gm_lab="營業利益率", title="東京威力科創（Tokyo Electron）", code="8035 JP", glob="tel/dist/*東京威力科創個股模型_v*.xlsx", cur="日圓", unit="日圓", munit="十億日圓", fyfmt=True, ed=0, gaap="日本會計準則",
                basis="日本會計準則合併財報，歸屬母公司；FY2026 錨定公司全年指引，每股數字是一股分五股之後的口徑。",
                fy="會計年度是 4 月到隔年 3 月（FY2026＝2026年4月至2027年3月）",
                intro="東京威力科創的新設備營收＝FY2026 錨點（公司指引）× 終端設備市場指數（先進邏輯、其他邏輯、DRAM、NAND，讀設備市場模型的同字母情境）× 超額成長因子 × 中國因子；售後服務（Field Solutions）與其他依成長率推。",
                seg=[("新設備：DRAM", "新設備：DRAM"), ("新設備：NAND", "新設備：NAND"), ("新設備：非記憶體", "新設備：非記憶體"), ("售後服務與其他", "Field Solutions")], key=("新設備：DRAM", "DRAM 新設備"),
                seg_pre="FY2025 的分部營收是實績；",
                key_basis="DRAM 設備市場指數 × 超額成長 × 中國因子；超額成長與中國變化是假設",
                charts=[("DRAM 新設備：三個情境差多少？", "新設備：DRAM", None, 1, 0, "＝FY2026 錨點 × DRAM 設備市場指數 × 超額成長 × 中國因子；三情境讀設備市場模型 [Assumed]。"),
                        ("營業利益率往哪裡走？", "營業利益率", "%", 100, 1, "營業利益＝FY2026 錨點＋邊際營業利益率 × 營收變化；保守情境另扣 [Assumed]。")],
                watch="季報新設備營收（DRAM、NAND、邏輯拆分）與指引、記憶體廠資本支出、中國營收與出口管制。",
                inval="前段設備循環、DRAM（含 HBM）投資、中國營收、超額成長能否延續。",
                limits=["新設備的超額成長與中國變化是假設；設備市場已上調三成，超額成長沒有再加。", lambda m: f"只用應用材料、科林研發、科磊、ASML 四家同業時，十年係數一起重算後目標價是 {_pat(m, '只用四家美歐同業', '日圓')}。", lambda m: (judge(abs(m.tp / 6617.4 - 1) < 0.005, f"東京威力科創情境權重改 30／50／20 的試算（6,837 日圓）是目標價 6,617 時算的，現在是 {m.tp:.0f}，要重跑"), "情境權重 25／50／25，應用材料、KLA 用 30／50／20；改成一致目標價約 6,837 日圓（−15%），評等不變。")[1], "設備市場分項讀設備市場模型，會計年度換算用季加權近似。"]),
}
