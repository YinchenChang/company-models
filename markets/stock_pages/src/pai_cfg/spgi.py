# S&P Global（SPGI）閱讀頁 v2.0 設定。命題、為什麼、風險三段寫成函式 f(K)：文字裡的模型數字一律以 K.s.N 從成品活頁簿讀出並登錄來源格（ledger/spgi.json）。
def _n(K, fig, sh, prefix, col, label, nth=0):
    s = K.s
    return s.N(fig, label, sh, f"{col}{s.find(sh, prefix, nth)}")


def _p(v, d=0):
    return f"{v * 100:.{d}f}%"


def _thesis(K):
    sh_ri = _n(K, "命題", "Q", "Ratings＋Indices 占分部調整後營業利益（TTM）", "B", "Ratings＋Indices 占分部調整後營業利益（TTM）")
    sh_mi = _n(K, "命題", "Q", "Market Intelligence 占分部調整後營業利益（TTM）", "B", "Market Intelligence 占分部調整後營業利益（TTM）")
    eA = _n(K, "命題", "Val", "Market Intelligence＋Energy FY2032E 替代侵蝕", "C", "MI＋Energy FY2032E 替代侵蝕占合併營收（情境 A）")
    eC = _n(K, "命題", "Val", "Market Intelligence＋Energy FY2032E 替代侵蝕", "E", "MI＋Energy FY2032E 替代侵蝕占合併營收（情境 C）")
    ps = _n(K, "命題", "Val", "本公司現行 P／S ÷ 同業中位數", "B", "本公司現行 P／S ÷ 同業中位數")
    rm = K.s.N("命題", "相對倍數 rel_mult（歷史 PS 讀數）", "In", f"E{K.s.find('In', 'cm_adj')}")
    mi = K.s.N("命題", "現價隱含的 FY2032 營業利益率（RevDCF）", "RevDCF", f"B{K.s.find('RevDCF', '現價隱含的 FY2032 營業利益率')}")
    m32 = K.s.N("命題", "情境 B FY2032 營業利益率（RevDCF）", "RevDCF", f"B{K.s.find('RevDCF', '情境 B FY2032 營業利益率')}")
    V = K.V
    return (f"S&P Global 位在垂直軟體與專業資訊次產業，本庫判斷 AI 方向為「分歧」：評等、指數與商品價格這些專有資料，是可以授權給模型商的護城河，還是會被通用代理繞過；最受威脅的是 Market Intelligence（Capital IQ 終端與研究工具）。"
            f"近四季 Ratings＋Indices 占分部調整後營業利益 {_p(sh_ri)}、MI 占 {_p(sh_mi)}（公司揭露數字相加）。模型把 Ratings、Indices 視為不受通用代理替代 [Assumed]；在情境 A 到 C 的替代率下，FY2032 MI＋Energy 的替代侵蝕占合併營收 {_p(eA, 1)}–{_p(eC, 1)}。"
            f"市場仍按資料與基準業務的倍數定價（推論）：現價 P/S 為同業中位的 {ps:.2f} 倍，接近歷史相對值 {rm:.2f}。現金流折現 {V['up_dcf']}（終值採 RONIC＝WACC，對資產輕的公司偏保守）、同業比較 {V['up_cmp']}。上檔 {V['up']} 承重在兩法權重、相對倍數與終值口徑，不在 AI 命題。"
            f"反向 DCF 的「現價隱含 FY2032 營業利益率 {_p(mi, 1)}」是讓現價成立所需的讀數，實際上不可能達到（情境 B 為 {_p(m32, 1)}），只說明現價與現金流折現的距離。")


def _why(K):
    s = K.s
    r = s.find("PL", "營收")
    rev = s.N("理由", "FY2026E 營收（情境 B）", "PL", f"E{r}")
    g = s.N("理由", "FY2026E 營收年增率（情境 B）", "PL", f"E{s.find('PL', '營收年增率')}")
    g27 = s.N("理由", "FY2027E 營收年增率（情境 B）", "PL", f"F{s.find('PL', '營收年增率')}")
    sh32 = _n(K, "理由", "Val", "Ratings＋Indices 占分部調整後營業利益：FY2032E", "D", "Ratings＋Indices 占分部調整後營業利益 FY2032E（情境 B）")
    return (f"情境 B FY2026E 營收 {rev:,.0f} 百萬美元（年增 {_p(g, 1)}，公司指引 7.4%–8.4%），FY2027E 年增 {_p(g27, 1)}；Ratings＋Indices 的利潤占比到 FY2032E 約 {_p(sh32)}。"
            "營運穩、侵蝕小；基準 DCF 的終值口徑使現金流折現遠低於現價，同業比較只略高於現價。")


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
    return (f"終值口徑兩點待裁示：(1) 終值 NOPAT 扣除收購攤銷（FY2032E 約 {acq:,.0f} 百萬美元，非現金）；改為加回稅後收購攤銷時，加權目標價 {K.F(am)}（基準 {K.F(K.tp)}）。"
            f"(2) 終值 RONIC＝WACC；RONIC＝WACC＋2 點時 {K.F(ron)}；終值改用替代法（最後預測年度 FCFF×(1+g)）時 {K.F(alt)}。以最新收盤計，這幾案的評等為{rs}，只作對照。")


def _pend_rm(K):
    rm = K.s.N("待判斷", "相對倍數 rel_mult（歷史 PS 讀數）", "In", f"E{K.s.find('In', 'cm_adj')}")
    hi = K.s.N("待判斷", "相對倍數敏感度高端（歷史 PS 序列最大值）", "In", f"F{K.s.find('In', 'cm_adj')}")
    return (f"相對倍數讀數 {rm:.3f} 只有 PS（PSG 有效點不足）待裁示。歷史序列有兩個失真點：2022-03（{hi:.3f}，即敏感度高端）受 IHS Markit 併購完成時點影響偏高；"
            "2026-09 的近四季營收仍含已分拆的 Mobility，偏低。")


C = dict(
    dir="software_ai",
    name='S&P Global',
    title='S&P Global 標普全球',
    code='SPGI',
    tk='SPGI',
    un='美元',
    mu="百萬美元",
    gaap="US GAAP（持續經營口徑；Mobility 已於 2026-07-01 分拆）",
    px_src="Yahoo Finance 日線收盤（software_ai/data/px/closes_20261218.csv，已寫入模型 In 頁現價；本檔尚未接上每週換價）",
    px_foot="software_ai/data/px/closes_20261218.csv，已寫入模型；本檔尚未接上每週換價",
    lede="評等與指數兩個寡占業務占六成以上利潤，AI 對 Market Intelligence 的侵蝕在模型裡只動幾個百分點；兩法落差來自估值口徑，合為中立。",
    thesis=_thesis,
    core="兩個寡占業務（Ratings、Indices）的利潤占比，對上 MI 被通用代理侵蝕多少？",
    rate_note="上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法方向相反；樂觀 {upA}、保守 {upC}，三情境都是中立。{nsens} 項敏感度中有 {nfl} 項改變評等，{fl_sum}。",
    why=_why,
    evid="Q3 2026 財報（2026-10-27，公司公告）：營收 3,678 百萬美元、年增 7%；前九個月有機成長 Ratings 10%、Indices 18%、Energy 5%、MI 7%。同日宣布 Capital IQ 策略檢討。管理層稱 AI 產品對 MI 成長貢獻約 0.5 個百分點、API 呼叫量年增逾 4,000%（Interested-party）。",
    risk="風險在兩側。向下：同業倍數若向 FactSet、LSEG 這類終端公司靠攏（只用這兩家時轉為放空），或 DCF 權重加大，評等就轉放空。向上：終值改用替代法（最後預測年度 FCFF×(1+g)），現金流折現大幅上修（見圖 1b）。",
    watch="Q4 2026 財報與 2027 年指引（約 2027-02）：MI 有機成長是否連兩季低於 5%、MI ACV 成長（目前約 6.5%）、Capital IQ 策略檢討的結果與價格、Ratings 發行量循環，以及每週換價後同業中位 P/S 的變化。",
    pend=["公司未揭露 AI 產品營收、占 ACV 比例、token 量與推論成本；客戶指數、年費溢價、暴露係數與 token 量為本模型自建（Assumed）。",
          _pend_tv,
          _pend_rm,
          "股數與淨債務取 2026-09-30；Q4 的買回與 11 月新發票據未計入基準。"],
)
