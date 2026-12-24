# S&P Global（SPGI）閱讀頁 v2.1 設定。命題、為什麼、風險三段寫成函式 f(K)：文字裡的模型數字一律以 K.s.N 從成品活頁簿讀出並登錄來源格（ledger/spgi.json）。
def _n(K, fig, sh, prefix, col, label, nth=0):
    s = K.s
    return s.N(fig, label, sh, f"{col}{s.find(sh, prefix, nth)}")


def _p(v, d=0, sign=False):
    t = f"{v * 100:.{d}f}%"
    return t.replace("-", "−") if v < 0 else ("+" + t if sign else t)


def _tr(K, tp):
    """目標價（對最新收盤的上檔空間、評等）"""
    return f"{K.F(tp)} {K.V['un']}（{_p(K.U(tp), 0, True)}，{K.rating(K.U(tp))}）"


def _flip(K, fig, bound, cm, w=0.5):
    """相對倍數單獨變動時，評等跨過界線（bound＝上檔空間）的值：同業法對相對倍數是線性，本頁計算"""
    cp = _n(K, fig, "Val", "Comparable 目標價", "B", "Comparable 目標價")
    return cm + (K.px2 * (1 + bound) - K.tp) / (w * cp / cm)


def _thesis(K):
    sh_ri = _n(K, "命題", "Q", "Ratings＋Indices 占分部調整後營業利益（TTM）", "B", "Ratings＋Indices 占分部調整後營業利益（TTM）")
    sh_mi = _n(K, "命題", "Q", "Market Intelligence 占分部調整後營業利益（TTM）", "B", "Market Intelligence 占分部調整後營業利益（TTM）")
    eA = _n(K, "命題", "Val", "Market Intelligence＋Energy FY2032E 替代侵蝕", "C", "MI＋Energy FY2032E 替代侵蝕占合併營收（情境 A）")
    eC = _n(K, "命題", "Val", "Market Intelligence＋Energy FY2032E 替代侵蝕", "E", "MI＋Energy FY2032E 替代侵蝕占合併營收（情境 C）")
    ps = _n(K, "命題", "Val", "本公司現行 P／S ÷ 同業中位數", "B", "本公司現行 P／S ÷ 同業中位數")
    rm = K.s.N("命題", "相對倍數 rel_mult（歷史 PS 讀數）", "In", f"E{K.s.find('In', 'cm_adj')}")
    mi = K.s.N("命題", "現價隱含的 FY2032 營業利益率（RevDCF）", "RevDCF", f"B{K.s.find('RevDCF', '現價隱含的 FY2032 營業利益率')}")
    m32 = K.s.N("命題", "情境 B FY2032 營業利益率（RevDCF）", "RevDCF", f"B{K.s.find('RevDCF', '情境 B FY2032 營業利益率')}")
    alt = _sens_tp(K, "tv_alt", "高", "終值替代法的加權目標價（Sens）")
    V = K.V
    return (f"S&P Global 位在垂直軟體與專業資訊次產業，本庫判斷 AI 方向為「分歧」：評等、指數與商品價格這些專有資料，是可以授權給模型商的護城河，還是會被通用代理繞過；最受威脅的是 Market Intelligence（Capital IQ 終端與研究工具）。"
            f"近四季 Ratings＋Indices 占分部調整後營業利益 {_p(sh_ri)}、MI 占 {_p(sh_mi)}（公司揭露數字相加）。模型把 Ratings、Indices 視為不受通用代理替代 [Assumed]；在情境 A 到 C 的替代率下，FY2032 MI＋Energy 的替代侵蝕占合併營收 {_p(eA, 1)}–{_p(eC, 1)}。"
            f"所以評等不是由 AI 決定，而是由估值方法決定。現價 P/S 為同業中位的 {ps:.2f} 倍，{'略高於' if ps > rm else '略低於'}歷史相對值 {rm:.2f}，等於市場沒有給 MI 的替代風險折價。同業比較用歷史相對值乘上未來一年的營收，結果是現價的 {V['up_cmp']}。"
            f"現金流折現為 {V['up_dcf']}：終值採新投資報酬率等於資金成本，等於假設 FY2032 之後的成長不再創造價值，對資產輕、報酬率高的公司明顯偏低，單獨看沒有參考價值；"
            f"終值改用最後預測年度現金流延續時，加權目標價為 {_tr(K, alt)}。"
            f"兩法各半，目標價 {V['tp']} 美元、上檔 {V['up']}，評等{V['rate']}。"
            f"反向 DCF 的「現價隱含 FY2032 營業利益率 {_p(mi, 1)}」（情境 B 為 {_p(m32, 1)}）實際上不可能達到，只說明這個終值口徑與現價的距離。")


def _why(K):
    s = K.s
    r = s.find("PL", "營收")
    cp = _n(K, "理由", "Val", "Comparable 目標價", "B", "Comparable 目標價"); dc = _n(K, "理由", "Val", "DCF 目標價", "B", "DCF 目標價")
    rev = s.N("理由", "FY2026E 營收（情境 B）", "PL", f"E{r}")
    g = s.N("理由", "FY2026E 營收年增率（情境 B）", "PL", f"E{s.find('PL', '營收年增率')}")
    g27 = s.N("理由", "FY2027E 營收年增率（情境 B）", "PL", f"F{s.find('PL', '營收年增率')}")
    sh32 = _n(K, "理由", "Val", "Ratings＋Indices 占分部調整後營業利益：FY2032E", "D", "Ratings＋Indices 占分部調整後營業利益 FY2032E（情境 B）")
    return (f"情境 B FY2026E 營收 {rev:,.0f} 百萬美元（年增 {_p(g, 1)}，公司指引 7.4%–8.4%），FY2027E 年增 {_p(g27, 1)}；Ratings＋Indices 的利潤占比到 FY2032E 約 {_p(sh32)}。"
            "AI 侵蝕小。"
            f"單看同業比較是{K.rating(K.U(cp))}，單看現金流折現是{K.rating(K.U(dc))}。")


def _sens_tp(K, key, side, label):
    s = K.s
    r = next(i for i in sorted(s.idx["Sens"]) if s.idx["Sens"][i].get("F") == key and s.idx["Sens"][i].get("C") == side)
    return s.N("待判斷", label, "Sens", f"D{r}")


def _pend_tv(K):
    s = K.s
    am = s.N("待判斷", "終值 NOPAT 加回稅後收購攤銷時的加權目標價", "Val", f"B{s.find('Val', '對照：加回收購攤銷時的加權目標價')}")
    ron = _sens_tp(K, "ronic_sp", "高", "RONIC＝WACC＋2 點的加權目標價（Sens）")
    alt = _sens_tp(K, "tv_alt", "高", "終值替代法的加權目標價（Sens）")
    acq = s.N("待判斷", "FY2032E 收購相關無形資產攤銷（情境 B）", "PL", f"K{s.find('PL', '情境 B｜收購相關無形資產攤銷')}")
    rs = "、".join(sorted({K.rating(K.U(x)) for x in (am, ron, alt)}))
    return (f"終值口徑兩點依規格不改，列出對照：(1) 終值 NOPAT 扣除收購攤銷（FY2032E 約 {acq:,.0f} 百萬美元，非現金）；改為加回稅後收購攤銷時，加權目標價 {K.F(am)}（基準 {K.F(K.tp)}）。"
            f"(2) 終值 RONIC＝WACC；RONIC＝WACC＋2 點時 {K.F(ron)}；終值改用替代法（最後預測年度 FCFF×(1+g)）時 {K.F(alt)}。以最新收盤計，這幾案的評等為{rs}，只作對照。")


def _pend_rm(K):
    rm = K.s.N("待判斷", "相對倍數 rel_mult（歷史 PS 讀數）", "In", f"E{K.s.find('In', 'cm_adj')}")
    hf = K.s.N("待判斷", "相對倍數只取半年點的中位", "In", f"E{K.s.find('In', 'rel_half')}")
    hi = K.s.N("待判斷", "相對倍數敏感度高端（歷史 PS 序列最大值）", "In", f"F{K.s.find('In', 'cm_adj')}")
    return (f"相對倍數讀數 {rm:.3f} 只用 PS；PSG 剔除併購季後有效點不足 12。S&P Global 與同業 Verisk 有多季歷史營收被資料商少算一季，2026-12-24 已依 SEC 申報更正，更正前讀數是 1.09。剩下的失真點：2022-03（{hi:.3f}，即敏感度高端）受 IHS Markit 併購完成時點影響偏高；"
            f"另外 LSEG 只有半年資料，3 月與 9 月底的同業家數不一致；規格沒有訂處理方式，只取半年點的中位 {hf:.2f} 放在敏感度對照，未採用。")


def _rate_note(K):
    cm = _n(K, "投資建議", "In", "cm_adj", "E", "相對倍數 rel_mult")
    cp = _n(K, "投資建議", "Val", "Comparable 目標價", "B", "Comparable 目標價")
    dc = _n(K, "投資建議", "Val", "DCF 目標價", "B", "DCF 目標價")
    w = (cp - K.px2 * 0.75) / (cp - dc)
    return (f"撐住中立的是相對倍數 {cm:.2f}（由歷史股價算出，不是公司數字）與兩法各半的權重（規格設定）：以最新收盤計，相對倍數低於約 {_flip(K, '投資建議', -0.25, cm):.2f}，"
            f"或現金流折現的權重高於約 {w * 100:.0f}%，就轉為放空。" + f"相對倍數若也算進成長率，目標價是 {_tr(K, _sens_tp(K, 'cm_adj', '含PSG', '相對倍數含 PSG、不剔除併購季的加權目標價（Sens）'))}；剔除 IHS Markit 併購造成的成長後是 {_tr(K, _sens_tp(K, 'cm_adj', '含PSG剔併購', '相對倍數含 PSG、剔除併購季的加權目標價（Sens）'))}，但資料點不足，所以模型不用。"
            + "現金流折現 {up_dcf}、同業比較 {up_cmp}，方向相反。{nsens} 項敏感度有 {nfl} 項改變評等。".format(**K.V))


def _lede2(K):
    v = _sens_tp(K, "cm_adj", "含PSG", "相對倍數含 PSG、不剔除併購季的加權目標價（Sens）")
    r = K.rating(K.U(v))
    return f"相對倍數換一種算法，也把含併購的成長率算進來，評等就會是{r}（{K.F(v)} 美元）。" if r != K.V["rate"] else ""


C = dict(
    dir="software_ai",
    name='S&P Global',
    title='S&P Global 標普全球',
    code='SPGI',
    tk='SPGI',
    un='美元',
    mu="百萬美元",
    gaap="US GAAP（持續經營口徑；Mobility 已於 2026-07-01 分拆）",
    lede=lambda K: "評等與指數兩個寡占業務占六成以上利潤，AI 對 Market Intelligence 的侵蝕在模型裡只動幾個百分點；兩法落差來自估值口徑，平均後評等為{rate}，把握低。".format(**K.V) + _lede2(K),
    thesis=_thesis,
    core="兩個寡占業務（Ratings、Indices）的利潤占比，對上 MI 被通用代理侵蝕多少？",
    rate_note=_rate_note,
    why=_why,
    evid="Q3 2026 財報（2026-10-27，公司公告）：營收 3,678 百萬美元、年增 7%；前九個月有機成長 Ratings 10%、Indices 18%、Energy 5%、MI 7%。同日宣布 Capital IQ 策略檢討。管理層稱 AI 產品對 MI 成長貢獻約 0.5 個百分點、API 呼叫量年增逾 4,000%（Interested-party）。",
    risk="風險在兩側。向下：同業倍數若向 FactSet、LSEG 這類終端公司靠攏，評等就轉放空。向上：終值改用最後預測年度現金流延續，現金流折現大幅上修（見圖 1b）。",
    watch="Q4 2026 財報與 2027 年指引（約 2027-02）：MI 有機成長是否連兩季低於 5%、Capital IQ 策略檢討的結果、Ratings 發行量。任一轉弱，現在的相對估值難以維持，評等往下修。",
    pend=["公司未揭露 AI 產品營收、占 ACV 比例、token 量與推論成本；客戶指數、年費溢價、暴露係數與 token 量為本模型自建（Assumed）。",
          _pend_tv,
          _pend_rm,
          "股數與淨債務取 2026-09-30，之後的自由現金流按模型分攤滾入；Q4 的買回與 11 月新發票據未計入基準。2026-12-08 投資人會議的內容（Ratings 全年發行量可能落在指引下緣、Cboe 新合約對 Indices 的貢獻）取自第三方摘要，沒有逐字稿。"],
)
