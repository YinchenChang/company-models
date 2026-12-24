# capcom 閱讀頁設定。文字中的模型數字由程式讀 software_ai/capcom/dist 成品的儲存格並登錄來源格；公司公告與新聞數字標明出處。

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


def _kq(K, lab, col):
    r = [i for i in sorted(K.s.idx["Sens"]) if K.s.idx["Sens"][i].get("A") == lab][-1]
    return K.s.N("命題與重點觀察", f"{lab}（Sens!{col}{r}）", "Sens", f"{col}{r}")


def _thesis(K):
    return ("卡普空賺的是舊作目錄的錢：遊戲做完後以數位方式賣很多年，舊作每多賣一本幾乎沒有額外成本，所以利益率高。能不能繼續成長，要看舊作本數增加得夠不夠快，以及單價守不守得住。"
            f"上半期利益大增，一部分是柏青嫂機台集中出貨，不會每季重複。模型 FY2027E 營業利益率 {_pl(K, '營業利益率', 'G', 1, True)}，之後舊作年增由 {_p(_v(K, 'In', 'gc_28', 'E'), 0)} 逐年放慢，單價持平，開發人力與每人成本照樣增加，"
            f"FY2030E 利益率降到 {_pl(K, '營業利益率', 'J', 1, True)}。"
            f"現價隱含 FY2028–FY2032 利益率 {_p(_v(K, 'RevDCF', '現價隱含 FY2028–FY2032 統一營業利益率'))}，模型是 {_p(_v(K, 'RevDCF', '模型情境 B FY2028–FY2032'))}，公司 FY2027 指引是 39.5%。"
            "市場等於認為舊作可以長期漲價或加速放量（推論），我們沒有看到支持的數據。"
            f"AI 只用在開發工具，公司表示不把生成式 AI 素材放進遊戲，效率幅度也還在量化；FY2030E AI 淨效果在樂觀／基準／保守情境為 {_ai(K)} 十億日圓，不是評等的理由。"
            f"現金流折現得 {K.V['dcf']} 日圓、同業比較得 {K.V['cmp']} 日圓，加權目標價 {K.V['tp']} 日圓，上檔 {K.V['up']}。")


def _rate(K):
    return (f"最弱的一項是相對倍數 {_n(_v(K, 'In', 'cm_adj', 'E'), 2)}，取自公司 20 季歷史的最低，不是公司數據；低於 {_n(_need(K, -0.25), 2)}，或收盤高於 {K.F(K.tp / 0.75)} 日圓，評等就變放空。"
            f"倍數做法會改變評等：只用 P/S 讀數 {_alt(K, '並列：相對倍數只用 PS 讀數')}、現行倍數 {_alt(K, '並列：相對倍數用本公司現行值')}、不設歷史下限 {_alt(K, '並列：相對倍數不夾住')}。"
            f"兩法都低於現價，但單獨看，現金流折現是{K.rating(K.U(_v(K, 'Val', 'DCF 目標價（情境加權）')))}、同業比較是{K.rating(K.U(_v(K, 'Val', 'Comparable 目標價（情境加權）')))}。")


def _why(K):
    return (f"FY2027E 營業利益 {_pl(K, '營業利益', 'G')} 十億日圓已高於公司指引，"
            f"FY2030E 增到 {_pl(K, '營業利益', 'J')}，靠的是舊作本數，數位單價 {_pl(K, '數位單價', 'J', 0)} 日圓幾乎持平。現價要求的利益率卻比公司指引還高。")


def _risk(K):
    return (f"上檔：FY2028 舊作本數年增達 {_p(_kq(K, '舊作目錄銷售本數年增（FY2028）', 'D'), 0)} 才會升為買進（基準 {_p(_v(K, 'In', 'gc_28', 'E'), 0)}）。"
            f"下檔近得多：該年增降到 {_p(_kq(K, '舊作目錄銷售本數年增（FY2028）', 'E'))}、單價每年變動 {_p(_kq(K, 'IP 定價權：單價年變動（FY2028 起）', 'E'))}，或日圓升到 {_n(_kq(K, '日圓兌美元', 'E'), 0)} 兌 1 美元，任一項就變放空。")


C = dict(
    dir="software_ai",
    name='卡普空',
    title='卡普空 Capcom',
    code='9697',
    tk='9697',
    un='日圓',
    mu='十億日圓',
    gaap="日本會計準則",
    fy="會計年度到 3 月底（FY2027＝2026 年 4 月至 2027 年 3 月）。",
    lede=lambda K: f"成長靠舊作目錄累積，現價要求的利益率高於模型與公司指引。收盤高於 {K.F(K.tp / 0.75)} 日圓評等就變放空，換一種倍數做法結論也不同，還不能當成確定的判斷。",
    thesis=_thesis,
    core="舊作目錄的本數與單價，在基數變大後能不能繼續成長到足以支撐現價要求的利益率？",
    rate_note=_rate,
    why=_why,
    evid="FY2027 上半期決算（2026-11，公司公告經轉載互核）：營收 120.9、營業利益 60.8 十億日圓，年增 49%、55%，含柏青嫂機台集中出貨 16.5 十億日圓。公司稱已在開發中部分運用生成式 AI，效率幅度尚在量化（Interested-party）。",
    risk=_risk,
    watch="FY2027 第 3 季決算（約 2027-02）。舊作本數年增維持 20% 以上且數位單價上升，表示我們太保守；下半期舊作本數明顯少於上半期或單價下跌，評等會降為放空。",
    pend=["AI 開發成本節省、單價侵蝕與注意力分流為 Assumed，公司尚未量化。",
          "同業盈餘型倍數、EPS 共識、股票薪酬未取得。",
          lambda K: f"相對倍數的 P/S 讀數 {_n(_v(K, 'In', 'rm_ps', 'E'), 2)} 與 PSG 讀數 {_n(_v(K, 'In', 'rm_psg', 'E'), 2)} 相差很大，兩者平均低於公司 20 季最低，模型因此取最低值。"],
)
