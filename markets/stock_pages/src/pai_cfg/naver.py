import csv, os, datetime
from stocklib import spct, pct


def _latest(slug):
    """每日收盤檔 px_daily.csv 的最新收盤（自動更新；與頁首「最新價格」框同一來源）。"""
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "px_daily.csv")
    r = next(x for x in csv.DictReader(open(p, encoding="utf-8")) if x["folder"] == slug)
    return float(r["close"]), r["date"]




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
    d = dict(K.V, d2=d2, px2=K.F(lpx2), up2=U(K.tp), rate2=K.rating(K.tp / lpx2 - 1), atp=K.F(atp), aup=spct(atp / K.px2 - 1, 1), art=K.rating(atp / K.px2 - 1), aup2=U(atp), art2=K.rating(atp / lpx2 - 1),
             bpx=K.F(calc("命題", "評等為買進的最高股價", K.tp / 1.25, "加權目標價 ÷ 1.25")), abpx=K.F(calc("命題", "仍扣少數股權時評等為買進的最高股價", atp / 1.25, "對照目標價 ÷ 1.25")),
             imp=pct(imp, 1), mm=pct(mm, 1), m=pct(m, 0), mbe=pct(mbe, 1), hbe=pct(hbe, 0), rel=f"{rel:.2f}", ah=f"{ah:,.1f}", ly=f"{ly:,.0f}", inv=f"{eqm + fv:,.0f}", ish=pct(calc("命題", "股權投資占市值", (eqm + fv) / mk, "（權益法投資＋公允價值權益工具）÷ 股權市值"), 0),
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
    lede=_f("評等{rate}，但餘裕很薄：目標價 {tp} 韓元（{up}）。同業比較若再扣一次少數股權，目標價是 {atp} 韓元。"
            "以 {d2} 收盤 {px2} 韓元計算，前者 {up2}、{rate2}，後者 {aup2}、{art2}，{diff}。"),
    thesis=_f("Naver 的營運獲利主要來自搜尋與電商廣告，另外持有大量股權，其中最大的一筆是 LINE 雅虎的母公司 A Holdings。"
              "AI 簡報讓廣告更容易被點擊，會推高每次查詢的收入；同時回答生成與 GPU 折舊讓成本先上升，財務長 2026-11-12 因此表示平台事業利益率未來大致維持在 25%、短期不容易回到 30%。"
              "模型依此把 Naver Platform 營業利益率定在 {m}。AI 對營收的淨效果到 FY2032E 在樂觀、基準、保守情境分別是 {aiA}、{aiB}、{aiC} 十億韓元，基準值很小，不是評等的原因；保守情境的損失較大，會把目標價拉低到 {tpC} 韓元。"
              "評等來自資產與本業的合計：權益法投資與其他股權投資合計 {inv} 十億韓元，約占市值 {ish}。"
              "扣掉這些資產後，市場現價等於假設 FY2028–FY2032 營業利益率只有 {imp}，模型是 {mm}。"
              "我們與市場的差別在於 LY 持股按市價全額計入，並認為平台利益率守得住 {m}。市場可能對控股持股打折，也可能預期利益率續降，這是我們的推論。"
              "現金流折現得到 {dcf} 韓元，同業比較得到 {cmp} 韓元，平均後目標價 {tp} 韓元，評等{rate}。"),
    core='平台事業的營業利益率能不能守住 25%，以及市場會不會承認 LY 持股的市價？',
    rate_note=_f("評等最弱的支撐是平台利益率 {m}：它是財務長的說法，最近一季實績是 24.0%。以 {d2} 收盤計算，利益率低於 {mbe}、或 LY 持股打折超過 {hbe}，評等就變中立。"
                 "同業比較不扣少數股權時，股價 {bpx} 韓元以下是買進；仍扣時是 {abpx} 韓元以下。"
                 "現金流折現 {up_dcf}、同業比較 {up_cmp}，方向相反，因為同業倍數沒有反映 Naver 另外持有的 LY 股份。{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_f("Naver 換算持有 LY {ah} 百萬股，約 31.2%，市價合計 {ly} 十億韓元。前一版用較高的帳面值，平台利益率也用近四季的 28.6%；兩項下修後，目標價降低。"),
    evid='3Q26 財報（2026-11-12，公司公告）：營收年增 10.7%，營業利益 451.3 十億韓元，低於市場共識；廣告營收年增由第一季的 9.3% 降到 5.5%。LY 持股數取自 LY 2026-05-31 的母公司資料。',
    risk=_f("平台利益率可能因 AI 折舊與內容成本繼續下降。持股折價可能長期存在，出售稅負也沒有計入。相對倍數 {rel} 倍由歷史推得，取低時評等會下降。Wallapop 併購墊高近期成長，金額未揭露。"),
    watch=_f("2027 年 2 月前後的第四季財報：平台利益率若連續兩季低於 {mbe}，買進的依據就不存在；回到 27% 以上代表我們太保守。另看廣告營收能否止跌，以及 Dunamu 換股案股東會（預定 2027-02-26）。"),
    scen_note="三情境只在 FY2032 AI 回答占查詢比例（60%／50%／50%）、每查詢營收相對值（1.15／1.04／0.85）與流向外部 AI 的查詢比例（0%／3%／8%）不同，利益率與持股價值三情境相同。",
    pend=["搜尋查詢量、AI 簡報 token 量、自建模型的推論成本與公司年度指引都沒有找到，AI 相關輸入是假設。",
          "LY 以外的權益法投資、公允價值權益工具與租賃負債仍是 2025 年底帳面值；A Holdings 本身的負債與出售稅負未查到。",
          "Wallapop 併購後的營收貢獻沒有取得金額；敏感度列了剔除上限估計的對照。",
          "稅率採 FY2025 有效稅率，2026 年韓國新稅制的影響沒有計入，方向是目標價略降。"],
)
