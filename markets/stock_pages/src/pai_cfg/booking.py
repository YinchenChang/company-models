from stocklib import spct, pct


_MEMO = {}


def _x(K):
    """命題與觀察要用的模型讀數（全部由活頁簿讀出或換算，不手寫）。同一頁只讀一次。"""
    if id(K.s) not in _MEMO:
        _MEMO[id(K.s)] = _x0(K)
    return _MEMO[id(K.s)]


def _x0(K):
    s = K.s
    N = lambda lab_, sh, cell: s.N("命題", lab_, sh, cell)
    calc = s.calc
    q = lambda key: next(i for i in sorted(s.idx["Q"]) if str(s.idx["Q"][i].get("A", "")).strip() == key)   # 鍵欄完全相符（gb 與 gbm、gba 同字首）
    v = lambda prefix: s.find("Val", prefix)
    rn3, rn3p = N("間夜數 Q3'26（百萬）", "Q", f"K{q('rn')}"), N("間夜數 Q3'25（百萬）", "Q", f"G{q('rn')}")
    mk3, gb3 = N("行銷費用 Q3'26", "Q", f"K{q('mkt')}"), N("總預訂額 Q3'26", "Q", f"K{q('gb')}")
    mk3p, gb3p = N("行銷費用 Q3'25", "Q", f"G{q('mkt')}"), N("總預訂額 Q3'25", "Q", f"G{q('gb')}")
    rev3, rev3p = N("營收 Q3'26（含 FTC 減項）", "Q", f"K{q('rev')}"), N("營收 Q3'25", "Q", f"G{q('rev')}")
    ftc = N("FTC 案營收減項 Q3'26", "Q", f"K{q('rftc')}")
    fcf = N("自由現金流近四季", "Q", f"N{q('fcf')}")
    r_ai = v("AI 淨效果（營業利益層")
    aiA, aiB, aiC = (N(f"AI 淨效果（營業利益層）FY2032E 情境 {sc}", "Val", f"{cc}{r_ai}") for sc, cc in (("A", "B"), ("B", "C"), ("C", "D")))
    r_kl = v("AI 代理總預訂額上流失的抽成營收")
    klC = N("AI 代理總預訂額上流失的抽成營收 FY2032E 情境 C", "Val", f"D{r_kl}")
    r_ref = v("總預訂額與抽成：FY2032E")
    tk32 = N("整體抽成率 FY2032E（情境 B）", "Val", f"D{r_ref}")
    agB = N("情境 B：AI 代理占總預訂額 FY2032", "In", f"E{s.find('In', 'agp_B')}")
    agC = N("情境 C：AI 代理占總預訂額 FY2032", "In", f"E{s.find('In', 'agp_C')}")
    imp = N("現價隱含 FY2028–FY2032 EBIT 利益率", "RevDCF", f"B{s.find('RevDCF', '現價隱含 FY2028–FY2032 EBIT 利益率')}")
    mm = N("模型情境 B FY2028–FY2032 平均 EBIT 利益率", "RevDCF", f"B{s.find('RevDCF', '模型情境 B FY2028–FY2032 平均 EBIT 利益率')}")
    own = N("本公司現行 P/S ÷ 同業中位", "Val", f"B{v('本公司現行倍數 ÷ 同業中位數')}")
    rel = N("歷史相對倍數（採用值）", "Val", f"B{v('相對倍數（歷史 PS 讀數與 PSG 讀數')}")
    cons = N("市場共識目標價（StockAnalysis，Interested-party）", "Val", f"B{v('市場共識目標價')}")
    pe = N("現價 ÷ 情境 B FY2027E EPS", "Val", f"B{v('本公司現行本益比')}")
    dcf = N("現金流折現目標價（情境加權）", "Val", f"B{v('DCF 目標價（情境加權')}")
    cmp_ = N("同業比較目標價（情境加權）", "Val", f"B{v('Comparable 目標價（P/S')}")
    lo, hi = N("相對倍數近 20 季最低", "In", f"E{s.find('In', 'rm_pslo')}"), N("相對倍數近 20 季最高", "In", f"E{s.find('In', 'rm_pshi')}")
    og, pg = N("本公司 FY2027E 營收年增（剔除 FTC 減項）", "In", f"E{s.find('In', 'g_own27')}"), N("同業中位 FY2027E 營收年增", "In", f"E{s.find('In', 'rm_pgf')}")
    pmed = N("同業中位 P/S", "Val", f"B{v('同業中位 P/S（')}")
    rbuy = calc("命題", "升為買進所需的相對倍數", rel * (2 * 1.25 * s.px2 - dcf) / cmp_, "（2 x 1.25 x 最新收盤 − 現金流折現）÷ 同業比較 x 相對倍數")
    rsell = calc("命題", "降為放空所需的相對倍數", rel * (2 * 0.75 * s.px2 - dcf) / cmp_, "（2 x 0.75 x 最新收盤 − 現金流折現）÷ 同業比較 x 相對倍數")
    case = lambda key: next(r for r in s.sens_rows if r["key"] == key)
    ttm, weak, worst = case("rel_adj,ttm"), next(r for r in s.sens_rows if r["key"] == "g_rn27,g_ad27" and r["side"] == "低" or r["key"] == "g_rn27,g_ad27" and r["rel"] < 0), case("ag_worst")
    U = lambda tp: spct(tp / s.px2 - 1, 0)
    from swp import rating
    inside = "單靠倍數翻不了評等" if rbuy > hi and rsell < lo else "倍數在這個範圍內就能翻動評等"
    return dict(K.V,
                rny=spct(calc("命題", "間夜數 Q3'26 年增", rn3 / rn3p - 1, "Q 頁 Q3'26 ÷ Q3'25 − 1"), 1),
                mk3=pct(calc("命題", "行銷費用占總預訂額 Q3'26", mk3 / gb3, "Q 頁行銷費用 ÷ 總預訂額"), 2),
                mk3p=pct(calc("命題", "行銷費用占總預訂額 Q3'25", mk3p / gb3p, "Q 頁行銷費用 ÷ 總預訂額"), 2),
                revy=spct(calc("命題", "營收 Q3'26 年增（剔除 FTC 減項）", (rev3 - ftc) / rev3p - 1, "Q 頁（Q3'26 營收 − FTC 減項）÷ Q3'25 − 1"), 0),
                ftc=f"{-ftc:,.0f}", fcf=f"{fcf:,.0f}",
                aiA=f"{aiA:+,.0f}".replace("-", "−"), aiBn=f"{-aiB:,.0f}", aiB=f"{aiB:+,.0f}".replace("-", "−"), aiC=f"{aiC:+,.0f}".replace("-", "−"), klC=f"{klC:,.0f}", tk32=pct(tk32, 1), agB=pct(agB, 0), agC=pct(agC, 0),
                imp=pct(imp, 1), mm=pct(mm, 1), own=f"{own:.2f}", rel=f"{rel:.2f}", cons=K.F(cons), pe=f"{pe:.1f}",
                lo=f"{lo:.2f}", hi=f"{hi:.2f}", og=pct(og, 1), pg=pct(pg, 1), pmed=f"{pmed:.2f}", rbuy=f"{rbuy:.2f}", rsell=f"{rsell:.2f}", inside=inside,
                ttp=K.F(ttm["tp"]), trt=rating(ttm["tp"] / s.px2 - 1), tup=U(ttm["tp"]), wtp=K.F(weak["tp"]), wup=U(weak["tp"]), wrt=rating(weak["tp"] / s.px2 - 1),
                xtp=K.F(worst["tp"]), xup=U(worst["tp"]), xrt=rating(worst["tp"] / s.px2 - 1))


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Booking',
    title='Booking Holdings',
    code='BKNG',
    tk='BKNG',
    un='美元',
    mu="百萬美元",
    gaap="US GAAP（美元；股數與每股數字為 2026-04-02 一拆二十五後）",
    fy="會計年度＝曆年（FY2026＝2026 年 1 月至 12 月；FY2026E＝前三季實績＋第四季預測）。",
    lede=_f("評等{rate}：加權目標價 {tp} 美元（{up}）；現金流折現 {dcf}（{up_dcf}）、同業比較 {cmp}（{up_cmp}）。"
            "基準情境已讓 AI 代理吃掉一部分抽成，現價隱含的利益率與它相近，兩個算法也都落在現價附近。"),
    thesis=_f("Booking 靠訂房抽成賺錢，總預訂額等於間夜數乘上每間夜總預訂額，營收再等於總預訂額乘上抽成率。"
              "2026 年第三季間夜年增 {rny}，剔除 FTC 案一次性減項後營收年增 {revy}（10-Q）。"
              "AI 代理會從兩個方向改變這條式子。ChatGPT、Gemini 與 Google AI Mode 可以替使用者比價訂房，繞過 Booking 最大的獲客入口，也可能把一部分抽成拿走。"
              "但代理完成訂房仍需要庫存、價格、評論與支付，Booking.com 與 Priceline 在 Google AI Mode 裡仍是交易方；公司稱 AI 轉介的間夜目前遠低於 Booking.com 的百分之一（公司法說，有立場的一方）。"
              "基準情境假設 FY2032 有 {agB} 的總預訂額來自 AI 代理，整體抽成率降到 {tk32}，營業利益因此淨減 {aiBn} 百萬美元；這三個代理量都是假設。"
              "現價隱含 FY2028–FY2032 營業利益率 {imp}，模型基準情境是 {mm}，所以市場定價的侵蝕程度與我們接近，營運面沒有明顯的錯價。"
              "估值面，Booking 現行股價營收比是同業中位的 {own} 倍，我們用 {rel} 倍：它是歷史中位再按 FY2027E 成長調整的結果，本公司 {og}（剔除 FTC 減項）低於同業中位 {pg}。"
              "兩法平均得到目標價 {tp} 美元，相對最新收盤 {up}，評等{rate}。賣方共識目標價 {cons} 美元較高，但沒有揭露 AI 假設。"),
    core="間夜成長與抽成率能否維持（AI 代理帶來新增需求、讓 Booking 成為代理的後端，還是繞過搜尋入口並壓低抽成），以及直接流量占比能否守住？",
    rate_note=_f("評等最弱的支撐是同業倍數：三家同業的中位股價營收比 {pmed} 倍，其實就是 Trip.com 一家的倍數；再乘上借用歷史推得的相對倍數 {rel} 倍。"
                 "到 {rbuy} 倍以上才升為買進，到 {rsell} 倍以下才降為放空；近 20 季範圍 {lo}–{hi} 倍，{inside}。"
                 "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}；樂觀 {upA}、基準 {upB}、保守 {upC}。"
                 "{nsens} 項敏感度中評等改變 {nfl} 項。"),
    why=_f("現價大致反映基準情境的營運路徑。FY2032E AI 代理對營業利益的淨效果，樂觀、基準、保守分別是 {aiA}、{aiB}、{aiC} 百萬美元。"
           "相對倍數若改用近四季成長、不剔除 FTC 一次性減項，目標價是 {ttp} 美元（{tup}，{trt}）。"),
    evid=_f("2026 年第三季行銷費用占總預訂額 {mk3}（上年 {mk3p}），10-Q 寫明 SEO 流量下降；直接通路約五成五、與上年相近（公司說法）；近四季自由現金流 {fcf} 百萬美元。"
            "公司指引第四季間夜年增 1%–3%。"),
    risk=_f("往下看，需求轉弱比 AI 更快反映在目標價：FY2027 間夜只增 2% 且每間夜總預訂額持平時，目標價 {wtp} 美元（{wup}，{wrt}）。"
            "AI 代理占到四成總預訂額、沒有新增需求又流失六成抽成時，目標價 {xtp} 美元（{xup}，{xrt}）。"),
    watch="2027-02 第四季財報。第一季間夜指引回到 5% 以上，代表我們太保守；第四季間夜年增低於 1%、行銷費用占總預訂額續升，代表侵蝕比基準快。另看公司是否揭露 AI 轉介占比與通路費條件。",
    scen_note="三情境只在 AI 代理的三個量分化：FY2032 AI 代理占總預訂額（10%／15%／25%，由 FY2026E 0.5% 線性）、其中屬新增需求的比例（30%／15%／5%）、代理總預訂額上的抽成流失比例（10%／25%／45%）。間夜、每間夜總預訂額、商家占比、抽成率與費用率三情境相同。",
    recon_take="模型（基準情境）與公司第四季指引、資料商共識、賣方目標價的對照；公司與賣方是有立場的一方，只作對照。第四季三列用三個獨立的調整係數對齊指引中點（間夜、總預訂額、營收）；FY2026E 營收含 FTC 一次性減項，共識未註明是否含。EPS 口徑不同：模型為 GAAP、不預測買回，共識為非 GAAP。",
    seg_skip_empty=True,
    seg_note="營收為公司揭露的三類：商家營收（Booking.com 代收款、Agoda、Priceline 的商家模式訂房與支付相關收入）、代理營收（代理模式訂房佣金）、廣告及其他營收（KAYAK 廣告、OpenTable、Booking.com 廣告等）；Booking 只有一個報告部門。",
    pend=["AI 代理成交的間夜與總預訂額占比、Google 與 OpenAI 向 OTA 收取的通路費率未揭露：模型的三個代理量都是 [Assumed]。",
          "公司不揭露平均房價金額：以每間夜總預訂額（含機票、租車）代替；直接通路比例只有「五成五左右」的說法。",
          "同業只有 Expedia、Airbnb、Trip.com 三家（MakeMyTrip、TripAdvisor、trivago、Despegar 不在收盤檔），同業中位 P/S 實際由 Trip.com 一家決定。補同業留給後續版本，需先把收盤價進收盤檔。",
          "待判斷：法律應計負債（FTC 1,000、西班牙罰款 469 百萬美元）本版全額扣入股權橋；商家模式的旅客預付款帶來的營運資金流入本版不計；現金裡有 6,450 百萬美元是代收的旅客訂房款，本版沒有扣除，扣除時目標價低約 3%，評等不變。"],
)
