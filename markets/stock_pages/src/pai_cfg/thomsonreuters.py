# Thomson Reuters 閱讀頁 v2.1 設定：文字裡的模型數字由程式從成品活頁簿讀出並登錄來源格；公司公告數字標明出處。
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


def _flip(K, fig, bound, cm, w=0.5):
    """相對倍數單獨變動時，評等跨過界線（bound＝上檔空間）的值：同業法對相對倍數是線性，本頁計算"""
    cp = _n(K, fig, "Val", "Comparable 目標價", "B", "Comparable 目標價")
    return cm + (K.px2 * (1 + bound) - K.tp) / (w * cp / cm)


def _thesis(K):
    T = "命題"
    inc = _n(K, T, "Seg", "AI 淨效果之二", "K", "情境 B FY2032 GenAI 加價營收增量", 1) / 1000
    ero = _n(K, T, "Seg", "AI 淨效果之一", "K", "情境 B FY2032 替代侵蝕", 1) / 1000
    inf = _n(K, T, "Seg", "AI 淨效果之三", "K", "情境 B FY2032 推論成本", 1) / 1000
    cm = _n(K, T, "In", "cm_adj", "E", "相對倍數 rel_mult")
    now = _n(K, T, "Val", "本公司現行 P／S ÷ 同業中位數", "B", "本公司現行 P／S ÷ 同業中位數")
    ps = _n(K, T, "In", "ps_peer", "E", "同業中位 P／S")
    mi = _n(K, T, "RevDCF", "現價隱含的 FY2032 營業利益率", "B", "現價隱含 FY2032 營業利益率")
    m32 = _n(K, T, "RevDCF", "情境 B FY2032 營業利益率", "B", "情境 B FY2032 營業利益率")
    ron = _st(K, T, "ronic_sp", "高", "RONIC＝WACC＋2 點的加權目標價（Sens）")
    return (f"Thomson Reuters 靠專有的法律、稅務內容收訂閱費，三大專業部門有機成長接近一成。AI 對它的方向是分歧的：CoCounsel 等 GenAI 產品可以加價，通用模型也可能用低價重做檢索與起草。模型裡兩邊剛好相抵，"
            f"情境 B 到 FY2032 加價多收 {inc:.2f} 十億美元、替代少收 {ero:.2f} 十億美元、推論成本 {inf:.2f} 十億美元，所以 AI 不是決定評等的因素。<br>"
            "評等來自兩個方向相反的估值方法。同業比較 {cmp} 美元（{up_cmp}），".format(**K.V)
            + f"來自同業中位 P/S {ps:.2f} 倍乘上歷史相對倍數 {cm:.2f}；它現在的相對倍數是 {now:.2f}，模型等於假設估值回升到歷史中位。"
            + "現金流折現 {dcf} 美元（{up_dcf}），".format(**K.V)
            + f"偏低的原因是終值假設新投資報酬率等於資金成本，且利潤率不外推改善；只看這個方法，現價需要 FY2032 營業利益率 {_p(mi, 1)}，情境 B 是 {_p(m32, 1)}。新投資報酬率高 2 點時，加權目標價為 {_tr(K, ron)}。<br>"
            + "兩法各半，目標價 {tp} 美元、上檔 {up}，評等{rate}。中立是兩個方法互相抵銷的結果，不代表兩個方法都認為現價合理。".format(**K.V))


def _rate_note(K):
    f = "投資建議"
    cm = _n(K, f, "In", "cm_adj", "E", "相對倍數 rel_mult")
    lo = _st(K, f, "cm_adj", "低", "相對倍數取歷史最低的加權目標價（Sens）")
    geo = _st(K, f, "cm_adj", "含PSG", "相對倍數含 PSG、不剔除出售事業的季的加權目標價（Sens）")
    cp = _n(K, f, "Val", "Comparable 目標價", "B", "Comparable 目標價"); dc = _n(K, f, "Val", "DCF 目標價", "B", "DCF 目標價")
    return (f"影響最大的是相對倍數 {cm:.2f}（由歷史股價算出，不是公司數字）：以最新收盤計，高於約 {_flip(K, f, 0.25, cm):.2f} 才升為買進，取歷史最低值為 {_tr(K, lo)}。"
            f"相對倍數若把成長率讀數也算進來，目標價是 {_tr(K, geo)}。模型沒有採用，因為帳面成長被出售事業壓低（2025 年帳面 3%、有機 7%），剔除後資料點不足。"
            f"兩法方向相反，單看同業比較是{K.rating(K.U(cp))}，單看現金流折現是{K.rating(K.U(dc))}。" + "{nsens} 項敏感度有 {nfl} 項改變評等。".format(**K.V))


def _why(K):
    f = "理由"
    r26 = _n(K, f, "PL", "營收", "E", "FY2026E 營收（情境 B）"); r27 = _n(K, f, "PL", "營收", "F", "FY2027E 營收（情境 B）")
    e26 = _n(K, f, "Recon", "調整後 EBITDA 利益率", "B", "FY2026E 調整後 EBITDA 利益率（情境 B）")
    return (f"情境 B 營收 FY2026E {r26:,.0f}、FY2027E {r27:,.0f} 百萬美元，成長穩定。調整後 EBITDA 利益率 FY2026E 為 {_p(e26, 1)}，低於公司指引約 39%，"
            "因為第四季沿用去年同期實績。FY2027 起若整體拉到 39%，目標價約再高 1 美元。")


def _risk(K):
    f = "風險"
    nar = _st(K, f, "ps_peer", "只用 RELX、WKL、FDS", "同業只用 RELX、WKL、FDS 的加權目標價（Sens）")
    bt = _st(K, f, "beta_raw", "高", "β 取 0.9 的加權目標價（Sens）")
    hf = _st(K, f, "cm_adj", "半年點", "相對倍數只取半年點的加權目標價（Sens）")
    return (f"往下：同業只留性質較近的 RELX、WKL、FactSet 時為 {_tr(K, nar)}；β 由偏低的 0.195 改為 0.9 時為 {_tr(K, bt)}。"
            f"往上：相對倍數只取半年點時為 {_tr(K, hf)}。")


def _lede2(K):
    v = _st(K, "摘要", "cm_adj", "含PSG", "相對倍數含 PSG、不剔除出售事業的季的加權目標價（Sens）")
    r = K.rating(K.U(v))
    return f"把握低：相對倍數換一種算法，也把帳面成長率算進來，評等會是{r}（{K.F(v)} 美元）。" if r != K.V["rate"] else ""


C = dict(
    dir="software_ai",
    name='Thomson Reuters',
    title='Thomson Reuters 湯森路透',
    code='TRI',
    tk='TRI',
    un='美元',
    mu="百萬美元",
    gaap="IFRS（持續經營口徑）",
    lede=lambda K: "三大專業部門有機成長接近一成，GenAI 加價與通用模型替代在模型裡相抵。評等{rate}是兩個方法互相抵銷的結果：現金流折現{up_dcf}、同業比較{up_cmp}。".format(**K.V) + _lede2(K),
    thesis=_thesis,
    core="通用模型與 AI 法律新創能否用低價重做檢索與起草，抵銷 CoCounsel 等 GenAI 產品的加價？",
    rate_note=_rate_note,
    why=_why,
    evid="Q3 2026 財報（2026-11-03，公司公告）：營收 1,833 百萬美元、有機成長 10%；2026 指引總營收成長約 9.5%、調整後 EBITDA 利益率約 39%（Interested-party）。2026-11-11 宣布上限 5 億美元的買回。",
    risk=_risk,
    watch="Q4 2026 財報與 2027 年指引（約 2027-02）：Big 3 有機成長連兩季低於 8%，或 GenAI 占合約價值的比例停止上升，評等往下修；2027 年利益率指引明顯高於 39% 且成長守住，評等往上修。",
    pend=["公司未揭露客戶或席位數、token 量與推論成本；客戶指數、年費溢價、GenAI 占年度合約價值的比例與每千美元 token 量為本模型自建（Assumed）。",
          "淨債務已含避險後債務差額、特別股與退休金淨缺口，並加回約 4.3 億美元的非營業投資；其中權益法投資 1.6 億美元含虧損中的合資公司，公司另有 3.85 億美元連帶保證沒有列入。",
          "Qive 收購（預計 2027 年第一季完成）價格與營收未揭露，沒有入模型；5 億美元買回未計入股數；Global Print 剩餘 49% 股權以交易價打折計入淨現金，權利金與後續併購不入預測。",
          "RELX、WKL 只有半年資料，3 月與 9 月底的同業中位只剩四家且偏高，相對倍數的歷史讀數因此偏低；規格沒有訂處理方式，只取半年點的算法放在敏感度對照，未採用。",
          "相對倍數只用市銷率讀數。同業 S&P Global、Verisk 有多季歷史營收被資料商少算一季、TRI 缺四季，2026-12-24 已依 SEC 申報更正，更正前讀數是 0.96。"],
)
