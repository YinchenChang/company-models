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
    m = I("m_np", "Naver Platform 營業利益率"); rel = I("rel_adj", "相對倍數")
    ah, lpx, fx = I("ah_sh", "Naver 換算持有的 LY 股數"), I("ly_px", "LY 股價"), I("krwjpy", "日圓兌韓元")
    eqm, fv = I("eqm_bv", "權益法投資價值"), I("fvoci_v", "公允價值權益工具")
    ly = calc("命題", "LY 持股市值（十億韓元）", ah * lpx * fx / 1000, "In 頁股數 × LY 股價 × 日圓兌韓元 ÷ 1000")
    mk = N("股權市值", "Val", f"B{v('股權市值')}")
    lo = next(r for r in s.sens_rows if r["key"] == "m_np" and r["side"] == "低")
    mlo = N("Naver Platform 營業利益率（低案）", "In", f"D{i('m_np')}")
    lpx2, d2 = _latest("naver")
    mbe = calc("命題", "評等由買進轉中立的 Platform 利益率", m - (K.tp - 1.25 * lpx2) * (m - mlo) / (K.tp - lo["tp"]), "以敏感度低案線性內插到最新收盤的 1.25 倍")
    hc = next(r for r in s.sens_rows if r["key"] == "ly_disc" and r["side"] == "高")
    hv = N("LY 持股折價（高案）", "In", f"F{i('ly_disc')}")
    hbe = calc("命題", "評等由買進轉中立的 LY 持股折價", hv * (K.tp - 1.25 * lpx2) / (K.tp - hc["tp"]), "以敏感度高案線性內插")
    U = lambda t: spct(t / lpx2 - 1, 1)
    R = lambda t: K.rating(t / lpx2 - 1)
    row = lambda key, side="低": next(r for r in s.sens_rows if r["key"] == key and r["side"] == side)
    af, afl, afh = I("af_m28", "AI Factory 營業利益率"), row("af_m28"), row("af_m28", "高")
    aflo, afhi = N("AI Factory 營業利益率（低案）", "In", f"D{i('af_m28')}"), N("AI Factory 營業利益率（高案）", "In", f"F{i('af_m28')}")
    side_ = afl if K.tp > 1.25 * lpx2 else afh
    afbe = calc("命題", "買進與中立分界的 AI Factory 利益率", af - (K.tp - 1.25 * lpx2) * (af - (aflo if side_ is afl else afhi)) / (K.tp - side_["tp"]), "以敏感度低案或高案線性內插到最新收盤的 1.25 倍")
    af0, cb, pso, psg = row("af_mw27,af_mw28"), row("m_np,ly_disc"), row("rel_adj,ps_only", "高"), row("rel_adj,psg_only", "低")
    gap = calc("命題", "加權目標價離買進門檻", K.tp / (1.25 * lpx2) - 1, "加權目標價 ÷（最新收盤 × 1.25）− 1")
    case = lambda x: f"{K.F(x['tp'])} 韓元（{U(x['tp'])}，{R(x['tp'])}）"
    guar = calc("命題", "使用費保證上限占市值", 18740 / mk, "18.74 兆韓元（公告金額，媒體轉引）÷ 股權市值")
    buy = R(K.tp) == "買進"
    ng = (lambda x: f"低於約 {x} 就變中立") if buy else (lambda x: f"要高於約 {x} 才是買進")
    d = dict(K.V, d2=d2, px2=K.F(lpx2), up2=U(K.tp), rate2=K.rating(K.tp / lpx2 - 1), atp=K.F(atp), aup=spct(atp / K.px2 - 1, 1), art=K.rating(atp / K.px2 - 1), aup2=U(atp), art2=K.rating(atp / lpx2 - 1),
             bpx=K.F(calc("命題", "評等為買進的最高股價", K.tp / 1.25, "加權目標價 ÷ 1.25")), abpx=K.F(calc("命題", "仍扣少數股權時評等為買進的最高股價", atp / 1.25, "對照目標價 ÷ 1.25")),
             imp=pct(imp, 1), mm=pct(mm, 1), m=pct(m, 0), mbe=pct(mbe, 1), hbe=pct(hbe, 0), af=pct(af, 0), afhi=pct(afhi, 0), afT=ng(pct(afbe, 1)), mT=ng(pct(mbe, 1)), hT=(f"打折超過約 {pct(hbe, 0)} 就變中立" if buy and hbe > 0 else "不論打不打折都不到買進"), afd="，拿掉這一塊評等就會改變" if R(af0["tp"]) != R(K.tp) else "", af0=case(af0), cbT=(f"小幅同時變差也會翻：平台 24% 加上 LY 打九折，是 {case(cb)}。" if buy else ""), pso=case(pso), psg=case(psg), gapT=(f"只比買進門檻高 {pct(gap, 1)}" if 0 <= gap < 0.05 else f"比買進門檻高 {pct(gap, 1)}" if gap >= 0 else f"比買進門檻低 {pct(-gap, 1)}"), afH=case(afh), guar=pct(guar, 0), rel=f"{rel:.2f}", ah=f"{ah:,.1f}", ly=f"{ly:,.0f}", inv=f"{eqm + fv:,.0f}", ish=pct(calc("命題", "股權投資占市值", (eqm + fv) / mk, "（權益法投資＋公允價值權益工具）÷ 股權市值"), 0),
             aiA=f"{aiA:+,.0f}".replace("-", "−"), aiB=f"{aiB:+,.0f}".replace("-", "−"), aiC=f"{aiC:+,.0f}".replace("-", "−"))
    d["diff"] = "評等隨扣法改變" if d["art2"] != d["rate2"] else "兩種扣法的評等相同"
    _MEMO[id(K.s)] = d
    return d


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Naver',
    title='Naver',
    code='035420',
    tk='035420',
    un='韓元',
    mu="十億韓元",
    gaap="K-IFRS",
    lede=_f("評等落在分界上：目標價{gapT}。把還沒上線的 AI Factory 整塊拿掉，是 {af0}；同業倍數只看成長調整後的讀數，是 {psg}。"),
    thesis=_f("Naver 的營運獲利主要來自搜尋與電商廣告，另外持有大量股權，其中最大的一筆是 LINE 雅虎的母公司 A Holdings。"
              "AI 簡報讓廣告更容易被點擊，會推高每次查詢的收入；同時回答生成與 GPU 折舊讓成本先上升，財務長 2026-11-12 說短期不容易回到 30%，會努力把平台事業利益率維持在 25% 的水準。"
              "模型把這個努力目標當成基準， Naver Platform 營業利益率定在 {m}。AI 對營收的淨效果到 FY2032E 在樂觀、基準、保守情境分別是 {aiA}、{aiB}、{aiC} 十億韓元，基準值很小，不是評等的原因；保守情境的損失較大，會把目標價拉低到 {tpC} 韓元。"
              "新的算力出租事業 AI Factory 預計 2027 年上線，模型假設它 2028 年起的利益率是 {af}{afd}。"
              "評等來自資產與本業的合計：權益法投資與其他股權投資合計 {inv} 十億韓元，約占市值 {ish}。"
              "扣掉這些資產後，市場現價等於假設 FY2028–FY2032 營業利益率只有 {imp}，模型是 {mm}。"
              "我們與市場的差別在於 LY 持股按市價全額計入，並認為平台利益率守得住 {m}。市場可能對控股持股打折，也可能預期利益率續降，這是我們的推論。"
              "現金流折現得到 {dcf} 韓元，同業比較得到 {cmp} 韓元，平均後目標價 {tp} 韓元，評等{rate}。"),
    core='平台事業的營業利益率能不能守住 25%，AI Factory 能不能賺錢，以及市場會不會承認 LY 持股的市價？',
    rate_note=_f("評等最弱的支撐是同業相對倍數 {rel}，只看歷史股價營收比是 {pso}，只看成長調整後的見頁首。其次是 AI Factory 的利益率 {af}，它是假設，沒有實績，{afT}；整塊不計是 {af0}，達到公司目標約 {afhi} 是 {afH}。"
                 "平台利益率 {m} 是財務長的努力目標，最近一季 24.0%，{mT}；LY 持股{hT}。{cbT}"
                 "現金流折現 {up_dcf}、同業比較 {up_cmp}。"),
    why=_f("Naver 換算持有 LY {ah} 百萬股，約 31.2%，市價 {ly} 十億韓元。扣掉持股後，現價只反映 {imp} 的長期營業利益率，低於模型的 {mm}。"),
    evid='3Q26 財報（2026-11-12，公司公告）：營收年增 10.7%，營業利益 451.3 十億韓元，低於市場共識；廣告營收年增由第一季的 9.3% 降到 5.5%。',
    risk=_f("Naver 替子公司租用 AI Factory 設備的使用費作保，上限約 18.74 兆韓元，等於市值的 {guar}，到 2034 年底（媒體引述 2026-10-27 公告）。出資的 Asset Co 預期併入報表，它的負債、資本支出與少數股權都沒有入模型。LY 持股折價也可能長期存在。"),
    watch=_f("2027 年 2 月前後的第四季財報：平台利益率能否守住 24% 以上、廣告能否止跌；AI Factory 2027 上半年上線後的客戶合約與利益率。平台利益率回到 27% 以上代表我們太保守。"),
    scen_note="三情境只在 FY2032 AI 回答占查詢比例（60%／50%／50%）、每查詢營收相對值（1.15／1.04／0.85）與流向外部 AI 的查詢比例（0%／3%／8%）不同，利益率與持股價值三情境相同。",
    pend=["使用費保證 18.74 兆韓元有三家媒體同報（sateconomy、MTN、Bizwatch），但都轉引同一份公告，公告原文沒有取得。Dunamu 換股案股東會預定 2027-02-26，結果會影響金融事業的價值。",
          "搜尋查詢量、AI 簡報 token 量、自建模型的推論成本與公司年度指引都沒有找到，AI 相關輸入是假設。",
          "LY 以外的權益法投資、公允價值權益工具與租賃負債取 2026-09-30 帳面值；約 2.2 兆韓元的其他公允價值資產與約 0.85 兆韓元的退休給付負債都沒有計入；A Holdings 本身的負債與出售稅負未查到。",
          "Wallapop 併購後的營收貢獻沒有取得金額；敏感度列了剔除上限估計的對照。",
          "AI Factory 的兩個方向都沒有計入：Hana 證券估新雲業務 2028 年營業利益約 1.07 兆韓元，遠高於模型；反方向是客戶不足時仍要付使用費。公司說的 20% 沒有講明是哪一種利益率。",
          "稅率採 FY2025 有效稅率，2026 年韓國新稅制的影響沒有計入，方向是目標價略降。"],
)
