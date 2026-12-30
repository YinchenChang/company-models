# Workday 閱讀頁設定。文字中的模型數字一律讀 software_ai/workday/dist 成品的儲存格並登錄來源格；公司公告數字標明出處與標記。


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
B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i) for i in range(3)]
    return ("Workday 是大型企業的人資與財務記錄系統，換掉很難，留存率約 97%，但營收成長逐年放慢："
            f"情境 B 營收年增由 FY2027 的 {_m(K, 'PL', '營收年增率', 'F', B, d=1, pct=True)} 降到 FY2033 的 {_m(K, 'PL', '營收年增率', 'L', B, d=1, pct=True)}，"
            f"非 GAAP 營業利益率由 {_m(K, 'PL', '非 GAAP 營業利益率', 'F', B, d=1, pct=True)} 升到 {_m(K, 'PL', '非 GAAP 營業利益率', 'L', B, d=1, pct=True)}。"
            f"股東拿到的比非 GAAP 數字少：股票薪酬占近四季營收 16.3%，把它當成費用，現金流折現每股少 {_m(K, 'Val', '落差分解 1：股票薪酬', 'B')} 美元。"
            f"現價的 P/S 是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=2)} 倍，高於近五年最高的 {_m(K, 'In', 'rm_max', 'E', d=2)} 倍；推論市場看的是非 GAAP 利益率與自由現金流，我們把股票薪酬當成成本，所以估得比現價低。"
            f"AI 是次要因素：客戶員工數減少是假設，公司沒有揭露，FY2033 AI 淨效果在樂觀／基準／保守情境為 {net[0]}／{net[1]}／{net[2]} 百萬美元，對照基準情境當年營收 {_m(K, 'Thesis', '營收合計', 'L', B)} 百萬美元。"
            "現金流折現得 {dcf} 美元、同業比較得 {cmp} 美元，加權目標價 {tp} 美元，上檔 {up}。").format(**K.V)


def _rate(K):
    t, tsm = _c(K, "稅率：高"), _c(K, "改用庫藏股法", "高")
    ps, hi, lo = _c(K, "取 P/S 單讀數"), _c(K, "拿掉一家倍數高於中位的"), _c(K, "拿掉一家倍數低於中位的")
    u = K.U(K.tp)
    near = "評等貼近放空門檻（上檔 −25%），不能當成確定的結論。" if abs(u + 0.25) < 0.05 else f"把握不高。"
    return (near +
            f"最弱的輸入是同業倍數係數 {_m(K, 'In', 'rel_mult', 'E', d=2)}，借用過去的折價，不是公司數據；{_need(K, -0.25, 'rel_mult')} 是兩評等的分界，現價日實際是 {_m(K, 'Val', '現行相對倍數', 'B', d=2)}。"
            f"只用 P/S 折價、不看成長差，目標價 {ps[0]}、{ps[1]}。同業中位就是 Intuit 一家的倍數：拿掉一家較貴的是 {hi[0]}、{hi[1]}，較便宜的是 {lo[0]}、{lo[1]}。"
            f"稅率由 21% 改 25%，目標價 {t[0]}、{t[1]}；股票獎酬改庫藏股法，{tsm[0]}、{tsm[1]}。"
            "現金流折現 {up_dcf}、同業比較 {up_cmp}。").format(**K.V)


def _why(K):
    z, e, p = _c(K, "AI 全部拿掉"), _c(K, "內嵌 AI 使用量年增：高"), _c(K, "token 價格年變動：高")
    r = K.s.N("命題", "DCF（股票薪酬加回）目標價", "Val", f"B{K.s.find('Val', '對照：DCF（股票薪酬加回）目標價（')}")
    return (f"成長放慢與股票薪酬壓低目標價，利益率上升撐住下檔。股票薪酬若連終值一起加回，現金流折現會是 {K.F(r)} 美元。"
            f"AI 對需求的影響小：侵蝕與按任務營收全部拿掉，目標價 {z[0]}、{z[1]}。推論成本失控則不同：內嵌 AI 用量每年加倍是 {e[0]}、{e[1]}，token 價格不降是 {p[0]}、{p[1]}。")


def _risk(K):
    lo = _c(K, "相對倍數係數", "低")
    return (f"往下，係數回到歷史最低時目標價 {lo[0]} 美元、{lo[1]}。"
            "往上，裁員節省若持續、股票薪酬占比續降，利益率會高於模型。")


C = dict(
    dir="software_ai",
    name='Workday',
    title='Workday',
    code='WDAY',
    tk='WDAY',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（另列 Non-GAAP）",
    fy="會計年度到 1 月底（FY2027＝2026 年 2 月至 2027 年 1 月）。",
    lede=lambda K: "客戶黏著度高、利益率續升，但成長逐年放慢，股票薪酬又分走一部分股東報酬；估值" + ("低於現價" if K.tp < K.px2 else "高於現價") + ("，評等貼近放空門檻。" if abs(K.U(K.tp) + 0.25) < 0.05 else "。"),
    thesis=_thesis,
    core="營收成長放慢之後，利益率上升與股票薪酬下降能不能補上，支撐現價？",
    rate_note=_rate,
    why=_why,
    evid="Q3 FY2027 財報（2026-11-24，公司公告）：營收 2,705 百萬美元；12 個月訂閱 backlog 年增 12.3%（上一季 14.2%、年初 15.8%），AI 新增 ACV 近 150 百萬美元；Q4 指引訂閱年增約 10%（Interested-party）。",
    risk=_risk,
    watch="Q4 FY2027 財報與 FY2028 指引（約 2027-02 下旬）。會變放空：12 個月訂閱 backlog 年增降到個位數、留存率明顯低於 97%，或非 GAAP 營業利益率停止上升。會轉強：backlog 年增回升、FY2028 訂閱營收指引年增 11% 以上。",
    pend=["客戶員工數減少的侵蝕沒有直接揭露，只有留存率與 backlog 年增兩項間接證據。",
          "ConductorOne（約 8.5 億美元，2026-11 交割）在基準中視為價值中性；若只扣現金、不計價值，目標價約少 1.8 美元，評等就會變成放空。",
          "無風險利率與賣方共識的資料日較舊（2026-12-02、2026-11-29），下次重建要更新。",
          "token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
