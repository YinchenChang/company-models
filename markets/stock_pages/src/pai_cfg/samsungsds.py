from stocklib import spct, pct


_MEMO = {}


def _x(K):
    """命題與觀察要用的模型讀數（v0.3；全部由活頁簿讀出或換算，不手寫）。同一頁只讀一次。"""
    if id(K.s) not in _MEMO:
        _MEMO[id(K.s)] = _x0(K)
    return _MEMO[id(K.s)]


def _x0(K):
    s = K.s
    N = lambda lab_, sh, cell: s.N("命題", lab_, sh, cell)
    h = lambda prefix: s.find("Hist", prefix)
    r_si, r_cl, r_lg, r_rev, r_lgop = h("其中 SI＋ITO"), h("其中 Cloud"), h("Logistics（物流）"), h("營收"), h("營業利益：Logistics")
    si3, si3p = N("SI＋ITO 營收 3Q26", "Hist", f"N{r_si}"), N("SI＋ITO 營收 3Q25（Derived）", "Hist", f"J{r_si}")
    cl3, cl3p = N("Cloud 營收 3Q26", "Hist", f"N{r_cl}"), N("Cloud 營收 3Q25（Derived）", "Hist", f"J{r_cl}")
    lg3, rev3 = N("Logistics 營收 3Q26", "Hist", f"N{r_lg}"), N("合併營收 3Q26", "Hist", f"N{r_rev}")
    lgop3 = N("Logistics 營業利益 3Q26（媒體轉述公司資料）", "Hist", f"N{r_lgop}")
    aff = N("關係人營收占合併營收 FY2025（媒體轉引 DART）", "Hist", f"I{h('關係人營收占合併營收（FY2025）')}")
    r_imp, r_mm = s.find("RevDCF", "現價隱含 FY2032E 營業利益率"), s.find("RevDCF", "模型 FY2032E 營業利益率")
    imp, mm = N("現價隱含 FY2032E 營業利益率", "RevDCF", f"B{r_imp}"), N("模型 FY2032E 營業利益率（情境 B）", "RevDCF", f"B{r_mm}")
    nc = N("淨現金與非營業項目（模型現價日）", "RevDCF", f"B{s.find('RevDCF', '淨現金與非營業項目')}")
    mcap = N("股權市值（模型現價）", "Val", f"B{s.find('Val', '股權市值')}")
    inr = lambda key: s.find("In", key)
    ret = N("情境 B 價格保留率", "In", f"E{inr('ret_B')}")
    rm = N("相對倍數調整係數 rm_adj", "In", f"E{inr('rm_adj')}")
    dca = N("情境 A AI 資料中心容量路徑實現率", "In", f"E{inr('dcreal_A')}")
    dcb = N("情境 B AI 資料中心容量路徑實現率", "In", f"E{inr('dcreal_B')}")
    be = N("情境 B 損益兩平所需價格保留率 FY2032E", "Thesis", f"N{s.find('Thesis', '損益兩平所需價格保留率', nth=1)}")
    dc_keys = ("rev_mw", "mg_dc", "cx_mw", "own_sh")
    dcmax = max(abs(x["rel"]) for x in s.sens_rows if x["key"] in dc_keys)
    hi = next(x for x in s.sens_rows if x["key"] == "rm_adj" and x["side"] == "高")["tp"]
    calc = s.calc
    return dict(K.V,
                si3=f"{si3:,.1f}", siy=spct(calc("命題", "SI＋ITO 3Q26 年增", si3 / si3p - 1, "Hist 3Q26 ÷ 3Q25 − 1"), 1),
                cy=spct(calc("命題", "Cloud 3Q26 年增", cl3 / cl3p - 1, "Hist 3Q26 ÷ 3Q25 − 1"), 0),
                cs=pct(calc("命題", "Cloud 占 3Q26 合併營收", cl3 / rev3, "Hist Cloud ÷ 合併營收"), 0),
                ls=pct(calc("命題", "Logistics 占 3Q26 合併營收", lg3 / rev3, "Hist Logistics ÷ 合併營收"), 0),
                lm=pct(calc("命題", "Logistics 3Q26 營業利益率", lgop3 / lg3, "Hist 營業利益 ÷ 營收"), 1),
                aff=pct(aff, 1), imp=pct(imp, 1), mm=pct(mm, 1), ret=pct(ret, 0), be=pct(be, 0), rm=f"{rm:.2f}",
                nc=pct(calc("命題", "淨現金占股權市值（模型現價）", nc / mcap, "RevDCF 淨現金 ÷ Val 股權市值"), 0),
                dca=pct(dca, 0), dcb=pct(dcb, 0), dcmax=pct(dcmax, 1),
                hi=K.F(hi), hi_up=spct(K.U(hi), 1), hi_r=K.rating(K.U(hi)))


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='三星 SDS',
    title='三星 SDS Samsung SDS',
    code='018260',
    tk='018260',
    un='韓元',
    mu='十億韓元',
    gaap="K-IFRS",
    lede="按人力計價的 SI 與 ITO 在萎縮，客戶八成是三星集團，AI 生產力會被客戶以壓價要回；雲端成長快但只占營收約兩成，物流是低毛利轉手。現價在為 AI 資料中心擴產定價（推論），模型認為擴產對價值近乎中性。",
    thesis=_f("三星 SDS 對上主軸的位置是按人力計價的 IT 服務（原型 L）。本庫對 AI 硬體年新增量偏空，但這檔看空不靠硬體量，靠的是 AI 對人力計價的侵蝕，所以在偏空主軸下照樣成立。"
              "營運現實：3Q26 SI＋ITO 營收 {si3} 十億韓元，年增 {siy}（公司簡報稱 SI 單項年減約 16%，模型只有兩者合計）；FY2025 關係人營收占 {aff}（媒體轉引 DART），客戶集中在集團內，AI 帶來的生產力會被客戶以壓價要回，模型情境 B 價格保留率 {ret} [Assumed]，損益兩平需 {be}。"
              "雲端 3Q26 年增 {cy}，但只占營收 {cs}；物流占 {ls}、營業利益率 {lm}，是低毛利的轉手營收。"
              "市場怎麼定價（推論）：現價隱含 FY2032 營業利益率 {imp}（模型情境 B {mm}），最新收盤約為模型 FY2027 每股盈餘的 {pe27} 倍，等於在為 AI 資料中心與 GPUaaS 擴產定價。"
              "但容量目標是公司說法（Interested-party），基準情境下擴產的資本支出與利潤率相抵 [Assumed]，四項資料中心參數各自對加權目標價的影響不超過 {dcmax}。"
              "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}（股權口徑，不計約占市值 {nc} 的淨現金）；承重的是價格保留率與相對倍數 {rm}（Derived，只有 PS 一條讀數）。"),
    core="AI 資料中心擴產能否抵銷 SI 與 ITO 人力計價營收被 AI 生產力分享侵蝕的部分，而且賺到高於資本成本的報酬？",
    rate_note=_f("上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}；樂觀 {upA}（{rateA}）、保守 {upC}（{rateC}）。樂觀情境已假設 AI 資料中心容量 {dca} 照公司路徑實現（基準 {dcb}），評等仍是{rateA}。{nsens} 項敏感度中 {nfl} 項改變評等，{fl_sum}。"),
    why="成長與利潤率都低：模型 FY2027 營收 15,034.9、營業利益 999.9 十億韓元（公司口頭目標 1 兆韓元以上，Interested-party），FY2025 營業利益率 6.9%；按人力計價的 SI＋ITO 9M26 年減 3.3%。",
    evid="3Q26 業績（2026-10-29，公司 IR 簡報）：營收 3,772.5、營業利益 241.0 十億韓元；IT Services 1,681.0（其中 Cloud 796.1）、Logistics 2,091.5。模型已滾入 3Q26，資產負債表到 2026-09-30。公司目標 AI 資料中心 2029 年約 230 MW（公司說法）。",
    risk=_f("看空最怕 AI 資料中心的每 MW 營收與利潤率明顯高於模型，擴產不再是價值中性；估值面最大的是相對倍數，取區間高端時加權目標價 {hi} 韓元（{hi_up}，{hi_r}）。可轉債轉換價 180,000 韓元，依每股價值檢定決定是否計入轉換股。"),
    watch="4Q26 財報（約 2027-01）：IT Services 分部營業利益率是否跌破 10.2%、SI＋ITO 營收年增是否低於 −6%（模型失效條件）；Cloud 年增、AI 資料中心投產進度與每 MW 收費；三星電子的發包量與定價。",
    pend=["3Q26 由公司 IR 簡報與資料商季表互證滾入，DART 原文未逐格核對；9 月底現金＋短期金融商品比 6 月底少約 356 十億韓元，歸屬母公司權益的減少與淨利約差 420 十億韓元，組成待 DART 附註（模型照實使用 9-30 餘額）。",
          _f("模型 Val 頁的落差說明仍寫「淨現金約占市值一半」，以模型現價計約為 {nc}，模型文字待更新。"),
          "SI 單項 3Q26 年減約 16% 是公司簡報說法，模型只拆到 SI＋ITO 合計；長期金融商品組成、員工數與利用率、股票薪酬未取得。",
          "每任務 token 與價格層級為 Analogy、額外倍數為 Assumed，待 AI供應鏈 登錄。",
          "同業前瞻本益比與第二來源 β 未取得；PSG 有效點不足，相對倍數只用 PS 讀數。"],
)
