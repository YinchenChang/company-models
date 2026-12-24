# nintendo 閱讀頁設定。文字中的模型數字由程式讀 software_ai/nintendo/dist 成品的儲存格並登錄來源格；公司公告與新聞數字標明出處。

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
    return ("任天堂的利益跟著主機世代走：先賣主機累積使用者，再靠每台主機每年買的軟體賺錢。Switch 2 第一年賣出 "
            f"{_pl(K, 'Switch 2 硬體 sell-in', 'F', 2)} 百萬台，是這個世代目前最高的一年；模型讓 FY2028、FY2029 維持在 {_pl(K, 'Switch 2 硬體 sell-in', 'H')} 百萬台左右，之後每年減 {_p(_v(K, 'In', 's2_dec', 'E'), 0)}，"
            f"每台年購買本數每年降 {_p(_v(K, 'In', 'att_dec', 'E'), 0)}，因為後期買主機的人玩得比較少。軟體總本數因此由 FY2026A 的 {_pl(K, '軟體本數合計', 'F')} 降到 FY2030E 的 {_pl(K, '軟體本數合計', 'J')} 百萬本，"
            f"營業利益率由 FY2027E 的 {_pl(K, '營業利益率', 'G', 1, True)} 降到 FY2030E 的 {_pl(K, '營業利益率', 'J', 1, True)}。"
            f"現價隱含 FY2028–FY2032 利益率 {_p(_v(K, 'RevDCF', '現價隱含 FY2028–FY2032 統一營業利益率'))}，模型是 {_p(_v(K, 'RevDCF', '模型情境 B FY2028–FY2032'))}，市場把 Switch 2 當成更長、更賺錢的平台（推論）。"
            "我們對世代末期比較保守，但長期價值改用五年平均利益計算，不讓最差的一年決定永續價值；The Pokémon Company 等關聯公司也改用它們的獲利估值，不再用帳面金額。"
            f"AI 是次要變數，FY2030E AI 淨效果在樂觀／基準／保守情境為 {_ai(K)} 十億日圓。"
            f"現金流折現得 {K.V['dcf']} 日圓、同業比較得 {K.V['cmp']} 日圓，加權目標價 {K.V['tp']} 日圓，上檔 {K.V['up']}。")


def _rate(K):
    return (f"兩法方向相反：現金流折現 {K.V['up_dcf']}，單獨看是{K.rating(K.U(_v(K, 'Val', 'DCF 目標價（情境加權）')))}；同業比較 {K.V['up_cmp']}，單獨看是{K.rating(K.U(_v(K, 'Val', 'Comparable 目標價（情境加權）')))}。評等只靠同業比較撐住。"
            f"其中最弱的是相對倍數 {_n(_v(K, 'In', 'cm_adj', 'E'), 2)}，取 20 季中位數，不是公司現況；低於 {_n(_need(K, -0.25), 3)} 就變放空，而現行值是 {_n(_v(K, 'Val', '現行倍數 ÷ 同業'), 3)}。"
            f"沿用現行值，目標價 {_alt(K, '並列：相對倍數用本公司現行值')}，收盤高於 {K.F(_v(K, 'Val', '並列：相對倍數用本公司現行值') / 0.75)} 日圓就是放空。"
            f"終值若只看世代最後一年，目標價 {_sens(K, 'tv_cyc', '低')}。")


def _why(K):
    return (f"FY2027E 營業利益 {_pl(K, '營業利益', 'G')} 十億日圓，含關稅退款約 47.8 的一次性收入；台數持平兩年後下降，FY2030E 營業利益降到 {_pl(K, '營業利益', 'J')}。帳上現金與投資多，但撐不起現價。")


def _risk(K):
    f = lambda t: _tr(K, next(x for x in K.s.sens_rows if t in x["label"])["tp"])
    return (f"上檔：Switch 2 若到第三、四年才到銷售高峰，模型就太低，世代循環偏強時目標價 {f('世代循環偏強')}。下檔：漲價壓低日本需求、記憶體成本上升，循環偏弱時 {f('世代循環偏弱')}。")


C = dict(
    dir="software_ai",
    name='任天堂',
    title='任天堂 Nintendo',
    code='7974',
    tk='7974',
    un='日圓',
    mu="十億日圓",
    gaap="日本會計準則",
    fy="會計年度到 3 月底（FY2027＝2026 年 4 月至 2027 年 3 月）。",
    lede=lambda K: f"Switch 2 首年銷量已是高點。現金流折現{K.V['up_dcf']}、同業比較{K.V['up_cmp']}，評等只靠同業比較撐住；沿用現行倍數就貼在放空邊界上，還不能當成確定的判斷。",
    thesis=_thesis,
    core="Switch 2 的世代循環能撐多久？台數過了高點後，每台主機買的軟體與每本營收能不能守住利益？",
    rate_note=_rate,
    why=_why,
    evid="FY2027 上半期決算（2026-11，公司公告）：Switch 2 sell-in 6.49 百萬台、年減 37%，公司維持全年 16.50 百萬台計畫（Interested-party）。年末訊號不一致：日本 12-07 至 12-13 單週銷量年減 57%（Twisted Voxel，2026-12-20）；美國 11 月硬體金額約增 82%（games.gg，只看到摘要）。",
    risk=_risk,
    watch="FY2027 第 3 季決算（約 2027-02）。Switch 2 下半期 sell-in 高於計畫隱含的約 10.01 百萬台，表示我們太保守；全年台數計畫下修，或公司相對同業的倍數繼續下降，評等會變放空。",
    scen_note="三情境差在 AI 開發成本節省、每本營收侵蝕與注意力分流；世代循環假設三情境相同，AI 對目標價影響小。",
    pend=[lambda K: f"關聯公司改用 {_n(_v(K, 'In', 'eq_mult', 'E'), 0)} 倍本益比估值，倍數是假設；取 10 倍時加權目標價 {_sens(K, 'eq_mult', '低')}，取 25 倍時 {_sens(K, 'eq_mult', '高')}。",
          "各機型硬體營收與單價、第一方與第三方軟體營收、AI 營收與成本、股票薪酬未找到。",
          "長期價值改用五年平均利益後，FY2032 之後的營運資金過渡約 83 十億日圓（每股約 29 日圓）沒有另外扣除。",
          "Beta 只有單一來源；無風險利率日期是 2026-12-01；PSG 有效點不足，相對倍數只用 P/S 讀數。"],
)
