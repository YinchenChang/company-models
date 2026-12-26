# bandainamco 閱讀頁設定。文字中的模型數字由程式讀 software_ai/bandainamco/dist 成品的儲存格並登錄來源格；公司公告與新聞數字標明出處。

def _find(K, sh, lab, after=0):
    s = K.s
    if sh == "In":
        return next(i for i in sorted(s.idx["In"]) if s.idx["In"][i].get("A") == lab)
    return s.find(sh, lab, 0, after)


def _v(K, sh, lab, col="B", after=0):
    """讀一格並登錄來源（In 頁以鍵名找列，其餘以標籤開頭找列）。"""
    r = _find(K, sh, lab, after)
    return K.s.N("命題與重點觀察", f"{lab}（{sh}!{col}{r}）", sh, f"{col}{r}")


def _n(v, d=1):
    return f"{v:,.{d}f}".replace("-", "−")


def _p(v, d=1):
    return _n(v * 100, d) + "%"


def _pl(K, lab, col, d=1, pct=False):
    """情境 B 區塊的一格。"""
    v = _v(K, "PL", lab, col, after=K.s.find("PL", "情境 B"))
    return _p(v, d) if pct else _n(v, d)


def _tr(K, v):
    """目標價與依最新收盤判定的評等。"""
    return f"{K.F(v)} 日圓（{K.rating(K.U(v))}）"


def _alt(K, lab):
    return _tr(K, _v(K, "Val", lab))


def _sens(K, key, side):
    x = next(x for x in K.s.sens_rows if x["key"] == key and x["side"] == side)
    return _tr(K, x["tp"])


def _need(K, up):
    """上檔剛好等於 up 時，相對倍數要是多少（同業比較與相對倍數成正比）。"""
    w = _v(K, "In", "w_dcf", "E")
    d, c = _v(K, "Val", "DCF 目標價（情境加權）"), _v(K, "Val", "Comparable 目標價（情境加權）")
    return _v(K, "In", "cm_adj", "E") * (K.px2 * (1 + up) - w * d) / ((1 - w) * c)


def _ai(K):
    r = K.s.find("Recon", "FY2030E AI 淨效果（")
    return "／".join(_n(K.s.N("命題與重點觀察", f"FY2030E AI 淨效果 {c}", "Recon", f"{c}{r}")) for c in "BCD")


def _pl_eps(K):
    return _v(K, "PL", "EPS（日圓", "H", after=K.s.find("PL", "情境 B"))


def _thesis(K):
    return ("萬代南夢宮的利益主要來自 Toys and Hobby：把鋼彈等角色做成模型、卡牌與玩具，角色越熱門、成交量越大，固定的開模與授權成本攤得越薄。"
            f"所以評價要看這個分部的熱度能不能延續。模型採用公司上修後的 FY2027 指引，分部營收 {_pl(K, 'Toys and Hobby', 'G', 0)} 十億日圓、利益率 {_p(_v(K, 'In', 'gd_p_t', 'E') / _v(K, 'In', 'gd_s_t', 'E'))}；"
            f"之後每年只成長 {_p(_v(K, 'In', 'g_t', 'E'), 0)}，利益率不再上升。上半期利益率更高，但含美國關稅退還，去年下半期起基期也變高，所以我們不外推。"
            f"AI 只直接作用在占營收約三成的 Digital 分部，影響小：FY2030E AI 淨效果在樂觀／基準／保守情境為 {_ai(K)} 十億日圓。"
            f"現價隱含 FY2028–FY2032 營業利益率 {_p(_v(K, 'RevDCF', '現價隱含 FY2028–FY2032 統一營業利益率'))}，模型是 {_p(_v(K, 'RevDCF', '模型情境 B FY2028–FY2032'))}，"
            "代表市場認為這一輪熱度會留下更高的利益率（推論），我們還沒看到證據。"
            f"倍數也不同：市場現在給的 P/S 是同業中位的 {_n(_v(K, 'Val', '現行倍數 ÷ 同業'), 2)} 倍，模型用 {_n(_v(K, 'In', 'cm_adj', 'E'), 2)} 倍，也就是它自己近 20 季的最低；股價營收比讀數較高，但它的成長比同業慢，除以成長率的讀數把平均拉到最低值以下。"
            f"現金流折現得 {K.V['dcf']} 日圓、同業比較得 {K.V['cmp']} 日圓，加權目標價 {K.V['tp']} 日圓，上檔 {K.V['up']}。現價約為模型 FY2028 每股盈餘的 {K.px2 / _pl_eps(K):.1f} 倍，目標價隱含 {K.tp / _pl_eps(K):.1f} 倍。")


def _short(K):
    return K.U(K.tp) < -0.25


def _rate(K):
    fl, px = _n(_need(K, -0.25), 3), K.F(K.tp / 0.75)
    edge = f"相對倍數高於 {fl}，或收盤回到 {px} 日圓以下，就回到中立" if _short(K) else f"相對倍數低於 {fl}，或收盤高於 {px} 日圓，就變放空"
    return (f"最弱的輸入是相對倍數 {_n(_v(K, 'In', 'cm_adj', 'E'), 3)}，由歷史股價與營收推算，不是公司數據。兩種讀數平均後低於公司自己 20 季的最低，所以取最低值；{edge}。"
            f"只用股價營收比讀數是 {_alt(K, '並列：相對倍數只用 PS 讀數')}，現行倍數是 {_alt(K, '並列：相對倍數用本公司現行值')}，不設歷史下限是 {_alt(K, '並列：相對倍數不夾住')}。"
            f"第二弱的是借用同業的 Beta {_n(_v(K, 'In', 'beta', 'E'), 2)}，改用公司自己的讀數為 {_sens(K, 'beta', '低')}。")


def _lede(K):
    r = K.rating(K.U(K.tp))
    alt = [_v(K, "Val", "並列：相對倍數只用 PS 讀數"), _v(K, "Val", "並列：相對倍數不夾住")]
    nm, ps = next(((n, v) for n, v in zip(("只用股價營收比讀數", "不設歷史下限"), alt) if K.rating(K.U(v)) != r), ("只用股價營收比讀數", alt[0]))   # 對照取評等不同的那個讀法
    return (f"公司熱度正高，但模型不外推到之後幾年。這個{r}靠的是相對倍數的取法：取 20 季最低是 {K.V['tp']} 日圓、{r}；{nm}是 {K.F(ps)} 日圓、{K.rating(K.U(ps))}。"
            f"收盤只要{'回到' if _short(K) else '高於'} {K.F(K.tp / 0.75)} 日圓{'以下就回到中立' if _short(K) else '就變放空'}，所以還不能當成確定的判斷。")


def _watch(K):
    base = "FY2027 第 3 季決算（約 2027-02）。Toys and Hobby 下半期年增高於指引隱含的約 20%，且利益率高於 20%，表示我們太保守，評等應往上調；"
    return base + ("該分部轉為衰退或指引下修，則支持放空。" if _short(K) else "該分部轉為衰退或指引下修，評等會降為放空。")


def _why(K):
    return (f"FY2027E 營收 {_pl(K, '合併營收', 'G', 0)}、營業利益 {_pl(K, '營業利益（分部利益加總', 'G')} 十億日圓，與公司指引 1,480.0／226.0 相近；"
            f"之後營收每年只成長約 2%，FY2030E 利益率 {_pl(K, '營業利益率', 'J', 1, True)}。現價已反映今年的好成績。")


def _risk(K):
    return ("上檔是公司指引一向保守，FY2026 年初指引比實績營業利益低 23%。"
            f"但相對倍數要到 {_n(_need(K, 0.25), 2)} 才會升為買進，高於現行的 {_n(_v(K, 'Val', '現行倍數 ÷ 同業'), 2)}。"
            "下檔是鋼彈上半期營收 122.3 十億日圓，低於去年同期 127.2，且上半期利益含一次性關稅退還。")


C = dict(
    dir="software_ai",
    name='萬代南夢宮',
    title='萬代南夢宮 Bandai Namco',
    code='7832',
    tk='7832',
    un='日圓',
    mu="十億日圓",
    gaap="日本會計準則",
    fy="會計年度到 3 月底（FY2027＝2026 年 4 月至 2027 年 3 月）。",
    lede=_lede,
    thesis=_thesis,
    core="Toys and Hobby 的角色熱度，在高基期之後還能不能成長？市場給的相對倍數會留在現在的水準，還是回到歷史低檔？",
    rate_note=_rate,
    why=_why,
    evid="FY2027 第 2 季決算（2026-11-10，公司公告）：上半期營收年增 13%、營業利益年增 27%，Toys and Hobby 年增約 30%、Digital 年減 6.1%；全年營業利益指引由 185.0 上修到 226.0 十億日圓（Interested-party）。",
    risk=_risk,
    watch=_watch,
    pend=["開發人員數、開發成本、AI 成本未揭露；Digital 開發成本占營收 35% 與 AI 節省為 Assumed。",
          "成長率兩邊都用最近四季，因為同業沒有同期間的未來一年營收；若改用本公司下一年度的預估成長（低於 2%），規則就只採股價營收比讀數，結果即上面並列的那一組。",
          "家庭用遊戲量價拆分 FY2022–FY2025 分不出來。",
          lambda K: f"WACC {_p(_v(K, 'Val', 'WACC（'))} 建立在借用的同業 Beta 上；公司自己的 Beta 兩個來源都低到不合理，只列在敏感度。",
          "2026-11 宣布關閉遊戲工作室 Reflector，報導的特別損失約 3.5 十億日圓（Gematsu，2026-11），沒有找到是否已含在指引內；取得 POPS 42.1% 股權的金額也沒有找到。兩者未計入模型。"],
)
