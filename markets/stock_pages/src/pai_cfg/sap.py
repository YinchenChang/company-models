# SAP 閱讀頁設定。文字中的模型數字一律讀 software_ai/sap/dist 成品的儲存格並登錄來源格；公司公告數字標明出處與標記。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False, k=1.0):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}") * k
    t = f"{v * 100:.{d}f}%" if pct else f"{v:,.{d}f}"
    return t.replace("-", "−")


def _c(K, text, side=None):
    """Sens 一案：標籤含 text（必要時限定方向）→「目標價、評等」由最新收盤算。"""
    x = next(x for x in K.s.sens_rows if text in x["label"] and (side is None or x["side"] == side))
    return K.F(x["tp"]), K.rating(K.U(x["tp"]))


def _need(K, up, key):
    """上檔剛好等於 up 時，相對倍數係數要是多少（同業比較與係數成正比）。"""
    get = lambda sh, p, col: K.s.N("命題", p + "（門檻反算）", sh, f"{col}{K.s.find(sh, p) if sh != 'In' else next(i for i in sorted(K.s.idx['In']) if K.s.idx['In'][i].get('A') == p)}")
    dcf, cmp_, k = get("Val", "DCF 目標價", "B"), get("Val", CMP, "B"), get("In", key, "E")
    return f"{k * (2 * K.px2 * (1 + up) - dcf) / cmp_:.2f}"


CMP = "Comparable 目標價"


def _ai(K):
    v = K.s.N("命題", "AI 淨效果 FY2032 情境 B", "Seg", f"L{K.s.find('Seg', 'AI 淨效果（', 1)}")
    r = K.s.N("命題", "營收 FY2032 情境 B", "PL", f"L{K.s.find('PL', '情境 B｜營收')}")
    return f"{v / 1000:.1f}".replace("-", "−"), f"{abs(v) / r * 100:.1f}%"


def _thesis(K):
    ai, sh = _ai(K)
    return (f"SAP 正把既有 ERP 客戶搬到雲端，Cloud ERP Suite 年增近三成，帶動營收年增由 FY2026 的 {_m(K, 'PL', '營收年增率', 'F', d=1, pct=True)} 升到 FY2027 的 {_m(K, 'PL', '營收年增率', 'G', d=1, pct=True)}；"
            f"公司說 2027 年成長加速，成本費用增速只有營收增速的八到九成，所以 IFRS 營業利益率由 FY2026 的 {_m(K, 'PL', '營業利益率', 'F', d=1, pct=True)} 升到 FY2032 的 {_m(K, 'PL', '營業利益率', 'L', d=1, pct=True)}。"
            f"市場大致已經算進這條路：現價隱含 FY2032 營業利益率 {_m(K, 'RevDCF', '現價隱含的 FY2032 營業利益率', 'B', d=1, pct=True)}，P/S 是同業中位的 {_m(K, 'Val', 'SAP 現行 P／S ÷ 同業中位數', 'B', d=2)} 倍，高於近五年最高的 {_m(K, 'In', 'rel_max', 'E', d=2)} 倍。"
            "我們同意營運會改善，但不認為倍數還能再擴張。"
            f"代理侵蝕按使用者計價的 ERP 是假設，影響小：情境 B 的 FY2032 AI 淨效果 {ai} 十億歐元，約為當年營收的 {sh}。"
            "現金流折現得 {dcf} 歐元、同業比較得 {cmp} 歐元，加權目標價 {tp} 歐元，上檔 {up}。").format(**K.V)


def _rate(K):
    ttm, one, ps = _c(K, "改用過去四季成長比"), _c(K, "相對倍數 rel_mult", "低"), _c(K, "相對倍數僅 PS 讀數")
    con = _c(K, "成長比的 SAP 一邊改用 2027 年賣方共識")
    a, b = (K.rating(K.U(K.s.N("命題", x, "Val", f"B{K.s.find('Val', x)}"))) for x in ("DCF 目標價", CMP))
    return (("兩法評等不同" if a != b else "兩法評等相同") + "：只看現金流折現 {up_dcf}、是" + a + "，只看同業比較 {up_cmp}、是" + b + "，{rate}是平均的結果。"
            f"最弱的輸入是同業倍數係數 {_m(K, 'In', 'cm_adj', 'E', d=2)}，不是公司數據：看歷史倍數是 {_m(K, 'In', 'rel_ps', 'E', d=2)}，看未來成長是 {_m(K, 'In', 'rel_psgn', 'E', d=2)}，因為 SAP 的成長剛超越同業。"
            f"只用歷史倍數，目標價 {ps[0]}、{ps[1]}，離放空只差 {abs(K.U(K.s.N('重點觀察', '只用歷史倍數的目標價（Sens）', 'Sens', 'D' + str(next(x['r'] for x in K.s.sens_rows if '相對倍數僅 PS 讀數' in x['label'])))) + 0.25) * 100:.1f} 個百分點；成長改用賣方共識，{con[0]}、{con[1]}。"
            f"係數低於 {_need(K, -0.25, 'cm_adj')} 就變放空；改用過去四季成長，{ttm[0]}、{ttm[1]}；係數取歷史最低，{one[0]}、{one[1]}。"
            "").format(**K.V)


def _why(K):
    return (f"FY2027 營收 {_m(K, 'PL', '情境 B｜營收', 'G')} 百萬歐元、營業利益率 {_m(K, 'PL', '營業利益率', 'G', d=1, pct=True)}，依公司 2027 年費用指引推算（Interested-party）。"
            f"現行 P/S {_m(K, 'Val', 'SAP 自身 P／S', 'B', d=2)} 倍，同業中位 {_m(K, 'In', 'ps_peer', 'E', d=2)} 倍。"
            "三情境只在現金流折現有差別。")


C = dict(
    dir="software_ai",
    name='SAP',
    title='SAP',
    code='SAP',
    tk='SAP',
    un='歐元',
    mu="百萬歐元",
    gaap="IFRS（公司另列 non-IFRS 口徑）",
    lede="雲端轉換帶動成長與利益率，但現價的同業倍數已高於自身歷史；現金流折現與同業比較方向相反，合為中立。",
    thesis=_thesis,
    core="雲端轉換帶來的成長與利益率，現價還剩多少沒有反映？",
    rate_note=_rate,
    why=_why,
    evid="Q3 2026 財報（2026-10-21，公司公告）：營收 10,270 百萬歐元、IFRS 營業利益 2,930 百萬歐元，Cloud ERP Suite 年增 29%，current cloud backlog 固定匯率年增 26%；全年 Cloud 指引 25.8–26.2 十億歐元、傾向上緣；2027 年營收成長加速、費用增速為營收增速的 80–90%（Interested-party）。",
    risk="往下，同業倍數再跌會拉向放空；代理若繞過記錄系統，侵蝕會更大。往上，成長超過指引時，倍數可能守在高位。",
    watch="FY2026 Q4 財報與 2027 年指引（約 2027-01 下旬）。轉弱：current cloud backlog 年增跌破 20%、Cloud ERP Suite 單季年增低於 20%，或 2027 年費用增速達營收增速九成以上。轉強：2027 年營收成長指引高於模型、費用增速落在八成。",
    scen_note="三情境自 FY2028 起分化，差在使用者計價比例 × 替代率，以及代理加深或繞過記錄系統的額外增減。",
    recon_take=lambda K: f"FY2027 營收模型 {_m(K, 'PL', '情境 B｜營收', 'G', fig='對帳')} 百萬歐元，SAP 官網彙整的賣方共識是 45,226（2026-11-10，20 位分析師中位，Interested-party），兩者接近。共識的 FY2027 營業利益 13,694 是 non-IFRS，模型是扣掉股票薪酬等項目後的 IFRS，口徑不同。FY2026E Cloud 營收 25,870 百萬歐元落在公司指引 25,800–26,200 內；營業利益為 IFRS，與公司 non-IFRS 指引口徑不同，不判定。",
    pend=["Pigment 收購 2026-12-22 宣布獨家協商、金額未揭露、預計 2027 上半年完成，模型沒有納入。",
          "公司未揭露 AI 營收、AI Units 歐元單價與代理動作量；代理取用費與 ERP 侵蝕是本模型的拆分（Assumed），動作單價以 Salesforce 每動作價格為上緣類比。",
          "無風險利率日期 2026-12-02 逾期；同業未來 12 個月年增取自賣方共識，各家更新日在 2026-11 到 12 月之間。",
          "股票薪酬加回的 DCF 只作對照，不進加權目標價。"],
)
