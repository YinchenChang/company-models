# 瑞可利閱讀頁 v2.2 設定：文字裡的模型數字由程式從成品活頁簿讀出並登錄來源格；公司公告數字標明出處。
def _r(K, sh, prefix, nth=0):
    """列號：In 頁用鍵名，其餘頁用 A 欄開頭文字"""
    return K.s.find(sh, prefix, nth)


def _n(K, fig, sh, prefix, col, label, nth=0):
    """讀成品儲存格並登錄來源格（ledger）"""
    return K.s.N(fig, label, sh, f"{col}{_r(K, sh, prefix, nth)}")


def _p(v, d=0, sign=False):
    t = f"{v * 100:.{d}f}%"
    return (t.replace("-", "−") if v < 0 else ("+" + t if sign else t))


def _st(K, fig, key, side, label):
    """Sens 一列的加權目標價（key＝鍵欄、side＝方向欄）"""
    s = K.s
    same = lambda v: str(v) == side or (isinstance(v, (int, float)) and side.replace(".", "").isdigit() and abs(v - float(side)) < 1e-9)
    r = next(i for i in sorted(s.idx["Sens"]) if s.idx["Sens"][i].get("F") == key and same(s.idx["Sens"][i].get("C")))
    return s.N(fig, label, "Sens", f"D{r}")


def _tr(K, tp):
    """目標價（對最新收盤的上檔空間、評等）"""
    return f"{K.F(tp)} {K.V['un']}（{_p(K.U(tp), 0, True)}，{K.rating(K.U(tp))}）"


def _ai0(K, fig):
    r = next(x["r"] for x in K.s.sens_rows if x["label"].startswith("AI 影響全部歸零"))
    return K.s.N(fig, "AI 影響全部歸零的加權目標價（Sens）", "Sens", f"D{r}")


def _pe(K, fig):
    """目標價與評等分界（上檔 −25%）各相當於 FY2027 每股盈餘的幾倍"""
    e = _n(K, fig, "PL", "EPS（完全稀釋；歸屬", "G", "FY2027 每股盈餘（情境 B）")
    return K.tp / e, K.px2 * 0.75 / e, K.px2 * 0.5 / e


def _pe_txt(K, fig):
    t, n, s = _pe(K, fig)
    u = K.U(K.tp)
    return (f"目標價只相當於 FY2027 每股盈餘的 {t:.1f} 倍，最新收盤是 {K.V['pe27']} 倍；" +
            (f"市場若願意給 {n:.1f} 倍以上，評等就是中立。" if u < -0.25 else f"要低於 {n:.1f} 倍才是放空。"))


def _thesis(K):
    T = "命題"
    ai = _n(K, T, "Val", "AI 淨效果（營業利益）FY2032E", "C", "情境 B FY2032E AI 淨效果（營業利益）")
    a27 = _n(K, T, "In", "arpj27", "E", "美國 ARPJ 年增 FY2027")
    ps = _n(K, T, "Val", "本公司現行 P/S（", "B", "本公司現行 P/S")
    pp = _n(K, T, "Val", "同業原始中位 P/S 依分部", "B", "同業加權中位 P/S")
    mi = _n(K, T, "RevDCF", "現價隱含 FY2028–FY2032 營業利益率", "B", "現價隱含 FY2028–FY2032 營業利益率")
    ph = _n(K, T, "In", "psm_hrt", "E", "HR Technology 同業中位 P/S")
    return (f"瑞可利的利潤主要來自 Indeed。美國徵才職缺其實在減少，營收靠每個職缺收更多錢撐起來：公司口徑的每職缺營收（ARPJ）FY2025 年增 17%，FY2026 預期 33%。"
            f"模型假設 FY2027 的年增大幅降到 {_p(a27)}，這是沒有公司數字支持的假設；依據是公司指引的下半年美國營收只比上半年多約 1%，年底水位只比全年平均高一點，明年要再成長就得重新加速。<br>"
            f"現價相當於 FY2027 每股盈餘的 {K.V['pe27']} 倍，P/S {ps:.2f} 倍，是同業加權中位 {pp:.2f} 倍的兩倍多，等於假設高成長會延續好幾年。我們認為單價成長會慢下來，營收仍逐年增加，但撐不起這個價格。"
            f"AI 是次要因素：企業少招人、代理繞過付費職缺在情境 B 讓 FY2032 營業利益少 {abs(ai):,.0f} 十億日圓，就算把 AI 影響全部拿掉，目標價也只到 {_tr(K, _ai0(K, T))}。<br>"
            + "目標價 {tp} 日圓、上檔 {up}，評等{rate}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法同向。".format(**K.V)
            + f"同業比較這一邊偏低，因為 HR Technology 只用 {ph:.2f} 倍營收，而同業的利益率遠低於瑞可利，所以不宜單獨引用；拿掉它只看現金流折現，仍是{K.rating(K.U(_n(K, T, 'Val', 'DCF 目標價（情境加權）', 'B', 'DCF 目標價')))}。")


def _band(K, fig):
    """FY2027 每職缺營收年增要到多少，上檔空間才會跨過 −25% 與 −50%：由 Sens 高低案的斜率外推（本頁計算）"""
    s = K.s; j = s.find("In", "arpj27")
    b, lo, hi = (s.N(fig, f"ARPJ FY2027 年增（{n}）", "In", f"{c}{j}") for n, c in (("基準", "E"), ("低", "D"), ("高", "F")))
    tl = _st(K, fig, "arpj27", "低", "ARPJ FY2027 年增取低的加權目標價（Sens）"); th = _st(K, fig, "arpj27", "高", "ARPJ FY2027 年增取高的加權目標價（Sens）")
    return hi + (K.px2 * 0.75 - th) / ((th - K.tp) / (hi - b)), lo + (K.px2 * 0.5 - tl) / ((K.tp - tl) / (b - lo))


def _watch(K):
    up, dn = _band(K, "觀察")
    return (f"FY2026 第 3 季決算（約 2027-02）與 FY2027 各分部展望。展望若隱含美國每職缺營收年增 {_p(up)} 以上，看空的理由就不成立，應轉為中立；若低於約 {_p(dn)}，評等往強力放空修。另看美國職缺年增是否轉正。")


def _alt(K, fig):
    cp = _n(K, fig, "Val", "Comparable 目標價（P/S 主腿，情境加權）", "B", "Comparable 目標價"); dc = _n(K, fig, "Val", "DCF 目標價（情境加權）", "B", "DCF 目標價")
    rt = _n(K, fig, "Val", "本公司現行 P/S ÷ 同業原始", "B", "本公司現行 P/S ÷ 同業加權中位")
    return rt, 0.5 * dc + 0.5 * cp * rt


def _rate_note(K):
    f = "投資建議"
    a27 = _n(K, f, "In", "arpj27", "E", "美國 ARPJ 年增 FY2027")
    hi = _st(K, f, "arpj27", "高", "ARPJ FY2027 年增取高（20%）的加權目標價（Sens）")
    up, dn = _band(K, f)
    rt, tp2 = _alt(K, f)
    return (_pe_txt(K, f) + f"最弱的一環是 FY2027 美國每職缺營收年增 {_p(a27)}，屬假設；取高到 20% 仍為 {_tr(K, hi)}，約 {_p(up)} 以上才轉中立，約 {_p(dn)} 以下轉強力放空。"
            f"另一個是相對倍數取 1.00（假設），改用現行的 {rt:.2f} 則為 {_tr(K, tp2)}。" + "兩法同向：{up_dcf}、{up_cmp}。".format(**K.V))


def _why(K):
    f = "理由"
    r26 = _n(K, f, "Recon", "合併營收", "C", "FY2026E 營收"); dg = _n(K, f, "Recon", "合併營收", "E", "FY2026E 營收對公司指引")
    y27 = _n(K, f, "PL", "營收年增率", "G", "FY2027E 營收年增率（情境 B）")
    return (f"量縮價漲的成長正在到頂。FY2026E 營收 {r26:,.0f} 十億日圓，與公司指引相差 {_p(dg, 1, True)}；FY2027E 年增降到 {_p(y27, 1)}，"
            "因為每職缺單價的漲幅收斂。營收與利益率仍上升，看空的理由是現價已付出高成長的價格。")


def _risk(K):
    f = "風險"
    ph = _st(K, f, "psm_hrt", "高", "HR Technology 同業 P/S 取高的加權目標價（Sens）")
    cg = _st(K, f, "cg27", "低", "HR Technology 成本年增取低的加權目標價（Sens）")
    return (f"看空最怕單價繼續高成長：公司今年兩度上修指引。HR Technology 同業 P/S 取高案時為 {_tr(K, ph)}；成本年增取低時為 {_tr(K, cg)}。"
            "庫藏股計畫上限 3,500 億日圓，延至 2027-03-31，會支撐股價。")


C = dict(
    dir="software_ai",
    name='瑞可利',
    title='瑞可利 Recruit Holdings',
    code='6098',
    tk='6098',
    un='日圓',
    mu='十億日圓',
    gaap="IFRS",
    fy="會計年度到 3 月底（FY2026＝2026 年 4 月至 2027 年 3 月）。",
    lede=lambda K: "Indeed 的營收靠每職缺單價上漲撐住，美國職缺仍在減少。模型假設單價漲幅明年大幅收斂（沒有公司數字支持），而現價已付出高成長的價格；AI 侵蝕只是次要因素。",
    thesis=_thesis,
    core="美國每職缺營收在連兩年大漲之後，FY2027 還能不能維持兩成以上的成長？",
    rate_note=_rate_note,
    why=_why,
    evid="FY2026 第 2 季決算（2026-11-11，公司公告）：上半年營收 2,140.0 十億日圓，全年指引營收 4,230.0、營業利益 945.0 十億日圓不變（Interested-party）；HR Technology 上半年利益率 47.5%。下半年美國營收指引 35 億美元，只比上半年多約 1%。",
    risk=_risk,
    watch=_watch,
    scen_note="人力替代率 A／B／C＝4%／10%／22%，AI 配對 ARPJ 增量 15%／7%／0%。",
    pend=["2026-11-18 公司宣布把學習事業「スタディサプリ」賣給私募基金，2027-04-01 交割；金額未公布（媒體報導約 600 億日圓），該事業營收與損益未揭露，沒有入模型。",
          "MMT 分部的公司指引（+7.1%）是 2026-08-07 所給，上半年只達 +3.6%，模型沒有採用，只放在敏感度高案，評等不變。",
          "現金採公司定義的 Gross cash 9,882 億日圓，其中約 1,150 億日圓短期金融資產的組成未揭露。",
          "美國職缺與 ARPJ 只有年增、沒有絕對水準；AI 營收與 token 量未揭露。β 為資料商單一來源；FY2027 共識未取得；賣方平均目標價為 2026-10-23，逾期。",
          "匯率：FY2026 用公司揭露的上半年平均，FY2027 起用 2026-12-23 收盤匯率，假設之後不變；高低案見敏感度。",
          "三分部相對倍數取 1.00 為 Assumed：資料庫讀數是全公司對單一分部同業，不能直接套用。"],
)
