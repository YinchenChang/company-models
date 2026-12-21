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
    rel = N("歷史相對倍數（geo_base）", "Val", f"B{v('相對倍數（歷史 PS 讀數與 PSG 讀數')}")
    cons = N("市場共識目標價（StockAnalysis，Interested-party）", "Val", f"B{v('市場共識目標價')}")
    pe = N("現價 ÷ 情境 B FY2027E EPS", "Val", f"B{v('本公司現行本益比')}")
    sol = N("反解：加權目標價等於現價所需的 FY2032 行銷費用占總預訂額", "Recon", f"C{s.find('Recon', '反解值')}")
    sol0 = N("FY2032 行銷費用占總預訂額（基準）", "Recon", f"D{s.find('Recon', '反解值')}")
    return dict(K.V,
                rny=spct(calc("命題", "間夜數 Q3'26 年增", rn3 / rn3p - 1, "Q 頁 Q3'26 ÷ Q3'25 − 1"), 1),
                mk3=pct(calc("命題", "行銷費用占總預訂額 Q3'26", mk3 / gb3, "Q 頁行銷費用 ÷ 總預訂額"), 2),
                mk3p=pct(calc("命題", "行銷費用占總預訂額 Q3'25", mk3p / gb3p, "Q 頁行銷費用 ÷ 總預訂額"), 2),
                revy=spct(calc("命題", "營收 Q3'26 年增（剔除 FTC 減項）", (rev3 - ftc) / rev3p - 1, "Q 頁（Q3'26 營收 − FTC 減項）÷ Q3'25 − 1"), 0),
                ftc=f"{-ftc:,.0f}", fcf=f"{fcf:,.0f}",
                aiA=f"{aiA:+,.0f}", aiBn=f"{-aiB:,.0f}", aiB=f"{aiB:+,.0f}", aiC=f"{aiC:+,.0f}", klC=f"{klC:,.0f}", tk32=pct(tk32, 1), agB=pct(agB, 0), agC=pct(agC, 0),
                imp=pct(imp, 1), mm=pct(mm, 1), own=f"{own:.2f}", rel=f"{rel:.2f}", cons=K.F(cons), pe=f"{pe:.1f}",
                sol=pct(sol, 2), sol0=pct(sol0, 1))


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
    px_src="Yahoo Finance 日線收盤（markets/invest_map/data/closes_extra_20261221_b2.csv；本檔尚未接上 AI 軟體地圖每週換價）",
    lede=_f("評等{rate}：加權目標價 {tp} 美元（{up}）；現金流折現 {dcf}（{up_dcf}）、同業比較 {cmp}（{up_cmp}）。"
            "基準情境已讓 AI 代理吃掉一部分抽成，現價隱含的利益率與它相近。"),
    thesis=_f("Booking 對上投資主軸：軟體地圖「電商、旅遊與本地服務平台」次產業，AI 方向「分歧」，是「被 AI 代理侵蝕」的代表命題。"
              "侵蝕的一面：ChatGPT、Gemini、Google AI Mode 這類代理可以直接替使用者比價訂房，繞過 Booking 最大的獲客入口（付費搜尋與 SEO），並把比價權與通路費拿走；Google AI Mode 2026 年 8 月起在美國提供對話內訂房，夥伴同時有 Booking.com、Priceline 與 Marriott、Hilton 等直訂連鎖（媒體報導）。"
              "後端的一面：代理要完成訂房仍需要庫存、價格、評論、會員與支付，Booking.com、Priceline 在 Google AI Mode 裡仍是交易方，公司也與 OpenAI 做付費轉介；公司稱 AI 轉介的間夜遠低於 Booking.com 的百分之一（有立場的一方）。"
              "可驗證的現況：行銷費用占總預訂額 2026 年第三季 {mk3}（上年 {mk3p}），10-Q 寫明 SEO 下降、聯盟行銷成長較快；直接通路約五成五、與上年相近（公司說法）。"
              "營運因果：總預訂額＝間夜數 x 每間夜總預訂額；商家與代理營收＝各自總預訂額 x 抽成率；AI 代理以「占總預訂額比例、其中新增需求比例、抽成流失比例」三個量作用在上面，三個量都是 [Assumed]。"
              "市場怎麼定價：現價隱含 FY2028–FY2032 營業利益率 {imp}，與模型基準情境的 {mm} 相近；基準情境假設 FY2032 AI 代理占總預訂額 {agB}、整體抽成率降到 {tk32}，營業利益因此淨減 {aiBn} 百萬美元。"
              "換言之現價大致在定價一段溫和的侵蝕；賣方共識目標價 {cons} 美元（有立場的一方）的 AI 假設未揭露。模型與市場的差距主要在倍數：現行 P/S 為同業中位的 {own} 倍，歷史相對倍數 {rel} 倍。"),
    core="間夜成長與抽成率能否維持（AI 代理帶來新增需求、讓 Booking 成為代理的後端，還是繞過搜尋入口並壓低抽成），以及直接流量占比能否守住？",
    rate_note=lambda K: ("上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}；樂觀 {upA}、基準 {upB}、保守 {upC}。"
                         "{nsens} 項敏感度中估值評等級距改變 {nfl} 項：{fl_sum}。").format(**K.V),
    why=_f("營運撐得住現價，但沒有足夠空間。三情境差別全在 AI 代理：FY2032E 營業利益淨效果 {aiA}／{aiB}／{aiC} 百萬美元。"
           "最承重的營運輸入是行銷費用占總預訂額：FY2032 由 {sol0} 降到 {sol}，目標價才等於現價。"),
    evid=_f("2026 年第三季：間夜年增 {rny}，營收剔除 FTC 一次性減項後年增 {revy}；行銷費用占總預訂額 {mk3}（上年 {mk3p}），10-Q 寫明 SEO 下降；近四季自由現金流 {fcf} 百萬美元。"),
    risk=_f("空方要成立，需要 AI 代理與抽成同時惡化；就算極端不利組合加抽成率下滑，目標價仍在中立區間。改變評等的是估值面的相對倍數。"),
    watch="2027-02 第四季財報的間夜年增與 2027 年第一季指引；行銷費用占總預訂額與直接通路比例；公司是否揭露 AI 代理轉介占比或 Google、OpenAI 的通路費條件。",
    scen_note="三情境只在 AI 代理的三個量分化：FY2032 AI 代理占總預訂額（10%／15%／25%，由 FY2026E 0.5% 線性）、其中屬新增需求的比例（30%／15%／5%）、代理總預訂額上的抽成流失比例（10%／25%／45%）。間夜、每間夜總預訂額、商家占比、抽成率與費用率三情境相同。",
    recon_take="模型（基準情境）與公司第四季指引、資料商共識、賣方目標價的對照；公司與賣方是有立場的一方，只作對照。第四季三列用三個獨立的調整係數對齊指引中點（間夜、總預訂額、營收）；FY2026E 營收含 FTC 一次性減項，共識未註明是否含。EPS 口徑不同：模型為 GAAP、不預測買回，共識為非 GAAP。",
    seg_skip_empty=True,
    seg_note="營收為公司揭露的三類：商家營收（Booking.com 代收款、Agoda、Priceline 的商家模式訂房與支付相關收入）、代理營收（代理模式訂房佣金）、廣告及其他營收（KAYAK 廣告、OpenTable、Booking.com 廣告等）；Booking 只有一個報告部門。",
    pend=["AI 代理成交的間夜與總預訂額占比、Google 與 OpenAI 向 OTA 收取的通路費率未揭露：模型的三個代理量都是 [Assumed]。",
          "公司不揭露平均房價金額：以每間夜總預訂額（含機票、租車）代替；直接通路比例只有「五成五左右」的說法。",
          "同業只有 Expedia、Airbnb、Trip.com 三家（MakeMyTrip、TripAdvisor、trivago、Despegar 不在收盤檔），同業中位 P/S 實際由 Trip.com 一家決定；相對倍數取資料庫低值 0.437 時目標價轉為放空，結論高度依賴這 3 家同業。補同業留給後續版本，需先把收盤價進收盤檔。",
          "待判斷：法律應計負債（FTC 1,000、西班牙罰款 469 百萬美元）本版全額扣入股權橋；商家模式的旅客預付款帶來的營運資金流入本版不計。"],
)
