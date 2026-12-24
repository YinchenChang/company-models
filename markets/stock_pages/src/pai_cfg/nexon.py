# nexon 閱讀頁設定。文字中的模型數字由程式讀 software_ai/nexon/dist 成品的儲存格並登錄來源格；公司公告與新聞數字標明出處。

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



def _thesis(K):
    return ("Nexon 靠長期營運的線上遊戲賺錢：玩家基礎累積多年，活動與改版帶動付費，營收會隨單一遊戲的熱度大幅起伏，人事與研發成本卻是逐年往上。"
            "今年的成長集中在 MapleStory 系列，第 3 季年增 72%，地下城與勇士同期減 33%。"
            f"模型採用公司第 4 季各地區指引的中點，FY2026E 營收 {_pl(K, '合併營收', 'F')}、營業利益 {_pl(K, '營業利益', 'F')} 十億日圓；"
            f"之後韓國成長放慢，北美及歐洲因 ARC Raiders 熱度過去而下滑，營收由 FY2027E 的 {_pl(K, '合併營收', 'G')} 增到 FY2030E 的 {_pl(K, '合併營收', 'J')}，"
            f"每人成本每年增 {_p(_v(K, 'In', 'w', 'E'), 0)}，營業利益率由 FY2026E 的 {_pl(K, '營業利益率', 'F', 1, True)} 降到 FY2030E 的 {_pl(K, '營業利益率', 'J', 1, True)}。"
            f"現價隱含 FY2027–FY2032 利益率 {_p(_v(K, 'RevDCF', '現價隱含 FY2027–FY2032 統一營業利益率'))}，高於模型的 {_p(_v(K, 'RevDCF', '模型情境 B'))}，但市場給的 P/S 又只有同業中位的 {_n(_v(K, 'Val', '現行倍數 ÷ 同業'), 2)} 倍，"
            "表示市場相信利益率，卻對成長能否延續打折（推論）。"
            f"AI 省下的人力大致被付費與注意力流失抵銷，FY2030E AI 淨效果在樂觀／基準／保守情境為 {_ai(K)} 十億日圓。"
            f"現金流折現得 {K.V['dcf']} 日圓、同業比較得 {K.V['cmp']} 日圓，加權目標價 {K.V['tp']} 日圓，上檔 {K.V['up']}。")


def _rate(K):
    return (f"最弱的一項是相對倍數 {_n(_v(K, 'In', 'cm_adj', 'E'), 2)}，取自歷史，不是公司現況，現行值只有 {_n(_v(K, 'Val', '現行倍數 ÷ 同業'), 2)}；低於 {_n(_need(K, -0.25), 2)} 變放空，高於 {_n(_need(K, 0.25), 2)} 變買進。"
            f"兩法方向相反，現金流折現 {K.V['up_dcf']}、同業比較 {K.V['up_cmp']}，評等是兩者平均的結果。"
            f"換做法的結果：現行倍數 {_alt(K, '並列：相對倍數用本公司現行值')}、只用 P/S 讀數 {_alt(K, '並列：相對倍數只用 PS 讀數')}、"
            f"本益比法（近五年年末中位 25.5 倍）{_tr(K, 25.5 * _v(K, 'PL', 'EPS（日圓）', 'G', after=K.s.find('PL', '情境 B')))}。")


def _why(K):
    return (f"營業利益由 FY2026E 的 {_pl(K, '營業利益', 'F')} 到 FY2030E 的 {_pl(K, '營業利益', 'J')} 十億日圓，大致持平："
            f"同期營收增加，但人事與研發成本由 {_pl(K, '人事＋研發成本（員工數', 'F')} 增到 {_pl(K, '人事＋研發成本（員工數', 'J')}。股價與這個獲利水準相稱。")


C = dict(
    dir="software_ai",
    name='Nexon',
    title='Nexon',
    code='3659',
    tk='3659',
    un='日圓',
    mu="十億日圓",
    gaap="IFRS",
    lede=lambda K: f"MapleStory 帶動今年成長，但其他主要遊戲衰退、每人成本上升，模型認為利益大致持平。現金流折現{K.V['up_dcf']}、同業比較{K.V['up_cmp']}，方向相反；沿用現行倍數，目標價 {_alt(K, '並列：相對倍數用本公司現行值')}。",
    thesis=_thesis,
    core="長期營運遊戲的付費，能不能在今年的高基期上繼續成長，並且快過人力成本的上升？",
    rate_note=_rate,
    why=_why,
    evid="2026 年第 3 季決算（2026-11-10，公司公告）：營收年增 16.6%，MapleStory 系列年增 72%、地下城與勇士年減 33%，三大遊戲合計年增 24%。第 4 季指引營收 107.7–118.9、營業利益 4.0–11.7 十億日圓（Interested-party），模型採中點。",
    risk="上檔：MapleStory 的成長延續到 2027 年，或 ARC Raiders 回落得比假設慢。下檔：三大遊戲占營收約七成，集中度高；中國營收年減；約 97% 營收是外幣，日圓升值直接減少利益。",
    watch="2026 全年決算（約 2027-02）。第 4 季 MapleStory 年增達公司預期的約 70%，且 2027 年指引的利益率高於今年，表示我們太保守；韓國營收轉為衰退，或每人成本增幅超過 3%，表示我們太樂觀。",
    pend=["AI 成本、開發人員數、單一遊戲的絕對營收未揭露；AI 節省、付費侵蝕與注意力分流為 Assumed。",
          "同業的盈餘型倍數未取得；2027 年公司指引尚未公布。",
          "無風險利率日期是 2026-12-01；共識目標價是第 3 季決算前的讀數。"],
)
