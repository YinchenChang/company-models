import csv, glob, os, datetime
from stocklib import spct, pct


def _latest(slug):
    """軟體線最新一份收盤檔（software_ai/data/px/closes_<日期>.csv，每週換價產生；模型讀同一份）。"""
    p = sorted(glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "..", "software_ai", "data", "px", "closes_2*.csv")))[-1]
    r = next(x for x in csv.DictReader(open(p, encoding="utf-8-sig")) if x["代號"] == slug.upper())
    return float(r["收盤價"]), r["價格日"]




_MEMO = {}


def _x(K):
    """文字裡的模型讀數全部從成品活頁簿讀出並登錄來源格；評等由目標價與收盤計算，不手寫。"""
    if id(K.s) in _MEMO:
        return _MEMO[id(K.s)]
    s, calc = K.s, K.s.calc
    N = lambda lab, sh, cell: s.N("命題", lab, sh, cell)
    v = lambda prefix: s.find("Val", prefix)
    i = lambda key: next(r for r in sorted(s.idx["In"]) if str(s.idx["In"][r].get("A", "")).strip() == key)
    I = lambda key, lab: N(lab, "In", f"E{i(key)}")
    dcf, cmp_ = N("現金流折現目標價", "Val", f"B{v('DCF 目標價（情境加權')}"), N("同業比較目標價", "Val", f"B{v('Comparable 目標價（P/S')}")
    atp = N("仍扣少數股權的加權目標價", "Val", f"B{v('並列對照：扣非控制權益的兩法平均')}")
    r_ai = v("AI 淨效果（營收層")
    aiA, aiB, aiC = (N(f"AI 淨效果 FY2032E 情境 {sc}", "Val", f"{c}{r_ai}") for sc, c in zip("ABC", "BCD"))
    imp = N("現價隱含 FY2028–FY2032 營業利益率", "RevDCF", f"B{s.find('RevDCF', '現價隱含 FY2028–FY2032 營業利益率')}")
    mm = N("模型 FY2028–FY2032 平均營業利益率", "RevDCF", f"B{s.find('RevDCF', '模型情境 B FY2028–FY2032 平均營業利益率')}")
    m, rel = I("m_oi", "營業利益率"), I("rel_adj", "相對倍數")
    eqm, nci = I("eqm_val", "持股價值"), I("nci_mv", "少數股權（市值口徑）")
    net, npc = N("淨現金與持股扣少數股權與租賃負債後", "Val", f"B{v('並列對照：淨現金與持股扣掉')}"), N("上列占市值", "Val", f"B{v('並列對照：上列淨額占市值')}")
    lpx2, d2 = _latest("kakao")
    case = lambda key: next(r for r in s.sens_rows if r["key"] == key)
    hi = next(r for r in s.sens_rows if r["key"] == "rel_adj" and r["side"] == "高")
    tpg, mob, both, worst, gd = case("tpg_claim"), case("mob_cut"), case("mob_cut,tpg_claim"), case("nci_mv,cash_hc,m_oi"), case("m_oi,guide")
    rbuy = calc("命題", "升為買進所需的相對倍數", rel * (2 * 1.25 * lpx2 - dcf) / cmp_, "（2 × 1.25 × 最新收盤 − 現金流折現）÷ 同業比較 × 相對倍數")
    rlo, rhi = N("相對倍數低案", "In", f"D{i('rel_adj')}"), N("相對倍數高案", "In", f"F{i('rel_adj')}")
    U = lambda t: spct(t / lpx2 - 1, 0); R = lambda t: K.rating(t / lpx2 - 1)
    sg = lambda x: f"{x:+,.0f}".replace("-", "−")
    d = dict(K.V, d2=d2, px2=K.F(lpx2), up2=U(K.tp), rate2=R(K.tp), atp=K.F(atp), aup=spct(atp / K.px2 - 1, 0), art=K.rating(atp / K.px2 - 1), aup2=U(atp), art2=R(atp),
             imp=pct(imp, 1), mm=pct(mm, 1), m=pct(m, 1), rel=f"{rel:.2f}", eqm=f"{eqm:,.0f}", nci=f"{nci:,.0f}", net=f"{net:,.0f}", npc=pct(npc, 0), aiA=sg(aiA), aiB=sg(aiB), aiC=sg(aiC),
             rbuy=f"{rbuy:.2f}", rlo=f"{rlo:.2f}", rhi=f"{rhi:.2f}", tpg=K.F(tpg["tp"]), tpgu=U(tpg["tp"]), mob=K.F(mob["tp"]), both=K.F(both["tp"]), bothu=U(both["tp"]), botht=R(both["tp"]),
             wtp=K.F(worst["tp"]), wup=U(worst["tp"]), wrt=R(worst["tp"]), gtp=K.F(gd["tp"]), gup=U(gd["tp"]), grt=R(gd["tp"]))
    _MEMO[id(K.s)] = d
    return d


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Kakao',
    title='Kakao',
    code='035720',
    tk='035720',
    un='韓元',
    mu="十億韓元",
    gaap="K-IFRS",
    lede=_f("評等{rate}，目標價 {tp} 韓元（{up}）。決定目標價的是現金、上市子公司持股與同業倍數，AI 的影響很小。同業比較若再扣一次少數股權，目標價是 {atp} 韓元（{aup}），評等{art}。"),
    thesis=_f("Kakao 的收入分成兩塊：KakaoTalk 的廣告與商務，以及音樂、漫畫小說與影視內容。聊天室加入 AI 對話後，使用者多一個看廣告的地方，但每次回答都要付推論成本，版面也會被擠壓。"
              "模型估計到 FY2032E，AI 對營收的淨效果在樂觀、基準、保守情境分別是 {aiA}、{aiB}、{aiC} 十億韓元，三個都是負值，但相對全年營收很小，不足以改變評等。"
              "目標價主要由資產決定。持有的 Kakao Bank 股份按市價、其他關聯企業按帳面，合計 {eqm} 十億韓元；帳上現金很多，但三分之一是客戶信託與受限資金，屬於 Kakao Pay、SM 等子公司少數股東的部分也要扣掉。"
              "淨現金與持股扣除少數股權和租賃負債後是 {net} 十億韓元，約占市值 {npc}。"
              "市場現價等於假設 FY2028–FY2032 營業利益率 {imp}，模型是 {mm}，差距不大。我們比市場略為樂觀，因為把近四季 {m} 的利益率延續下去，公司 FY2026 指引只有 10%。"
              "現金流折現得到 {dcf} 韓元，同業比較得到 {cmp} 韓元，平均後目標價 {tp} 韓元，上檔不到買進門檻，評等{rate}。"),
    core="持股與現金扣掉少數股東的份額後，還值多少；本業利益率能不能維持在近四季的水準？",
    rate_note=_f("評等最弱的支撐是相對倍數 {rel} 倍，它由歷史股價營收比推得。以 {d2} 收盤計算，要到 {rbuy} 倍以上才升為買進，近 20 季範圍是 {rlo} 到 {rhi} 倍。"
                 "少數股權 {nci} 十億韓元中，子公司市值只有單一來源。現金流折現 {up_dcf}、同業比較 {up_cmp}；{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_f("這次依季報告書扣除客戶信託與受限資金、拿掉已出售的 Dunamu 持股；同時補計短期金融商品、其他關聯企業與有市場報價的持股，兩邊大致相抵。利益率若只有公司指引的 10%，目標價是 {gtp} 韓元（{gup}，{grt}）。"),
    evid="3Q26 財報（2026-11-05，公司公告）：AI 內部分部營業損失 64 十億韓元，上年同期 46；現金與存放款 8,187 十億韓元，其中 2,739 是客戶信託與受限資金。公司尚未揭露 AI 廣告營收。",
    risk=_f("私募基金 TPG 向國際商會求償 1.5 兆韓元以上，公司全盤否認。Kakao Mobility 預計轉為關聯企業，合併營收會少約 9%，尚待外部查核。"
            "求償全額敗訴且 Mobility 出表時，目標價是 {both} 韓元（{bothu}，{botht}）。現金打七折、少數股權取高值且利益率降到 10% 時，是 {wtp} 韓元（{wup}，{wrt}）。"),
    watch=_f("2027-02-12 股東會表決分割，分割日 2027-03-01，兩家公司 2027-03-23 重新上市，比例 61.13 比 38.87。本頁目標價是分割前每股、兩家合計，不能對照分割後單一公司的股價。"
             "第四季財報的利益率高於 13% 代表我們太保守，低於 10% 代表太樂觀。"),
    scen_note="三情境在 FY2032 AI 回答占開啟次數比例（6%／3%／3%）、每次開啟營收相對值（1.5／1.04／0.7）、流向外部 AI 的比例（0%／1%／4%）與商務年增加減（+2／0／−3 個百分點）分化。",
    pend=["子公司市值為單一來源；Kakao Entertainment 沒有市價，未計入少數股權。",
          "子公司現金有多少能上繳母公司沒有揭露，基準不折減。",
          "損益表的稅後淨利含少數股東的份額，母公司淨利的拆分沒有取得，每股盈餘因此偏高，不用於估值。",
          "廣告曝光與點擊、AI 互動數與 token 量沒有找到；AI 廣告點擊率借用 Naver 的公司說法。",
          "Mobility 出表後持股的公允價值、TPG 求償的會計處理與分割後兩家公司各自的估值都沒有計入基準。"],
)
