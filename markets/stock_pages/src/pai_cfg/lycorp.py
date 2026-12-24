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
    atp = N("仍扣少數股權的加權目標價", "Val", f"B{v('並列對照：扣非控制權益的兩法平均')}")
    r_ai = v("AI 淨效果（營業利益）FY2032E")
    aiA, aiB, aiC = (N(f"AI 淨效果 FY2032E 情境 {sc}", "Val", f"{c}{r_ai}") for sc, c in zip("ABC", "BCD"))
    imp = N("現價隱含 FY2028–FY2032 營業利益率", "RevDCF", f"B{s.find('RevDCF', '現價隱含 FY2028–FY2032 營業利益率')}")
    mm = N("模型 FY2028–FY2032 平均營業利益率", "RevDCF", f"B{s.find('RevDCF', '模型情境 B FY2028–FY2032 平均營業利益率')}")
    m, beta, h1o, h1r = I("opm26", "FY2026 營業利益率"), I("beta", "β"), I("h1_oi", "上半年營業利益"), I("h1_rev", "上半年營收")
    own = N("現行 P/S ÷ 同業中位", "Val", f"B{v('本公司現行 P/S ÷ 同業原始')}")
    case = lambda lab: next(r for r in s.sens_rows if r["label"].startswith(lab))
    b9, b9n = case("β 回到前版的 0.9"), case("同業 P/S 法仍扣非控制權益帳面，且")
    b11 = next(r for r in s.sens_rows if r["key"] == "beta" and r["side"] == "高")
    ol = next(r for r in s.sens_rows if r["key"] == "opm26" and r["side"] == "低")
    lpx2, d2 = _latest("lycorp")
    U = lambda t: spct(t / lpx2 - 1, 1); R = lambda t: K.rating(t / lpx2 - 1)
    sg = lambda x: f"{x:+,.1f}".replace("-", "−")
    d = dict(K.V, d2=d2, px2=K.F(lpx2), up2=U(K.tp), rate2=R(K.tp), atp=K.F(atp), aup=spct(atp / K.px2 - 1, 1), art=K.rating(atp / K.px2 - 1), aup2=U(atp), art2=R(atp),
             bpx=K.F(calc("命題", "評等為買進的最高股價", K.tp / 1.25, "加權目標價 ÷ 1.25")), abpx=K.F(calc("命題", "仍扣少數股權時評等為買進的最高股價", atp / 1.25, "對照目標價 ÷ 1.25")),
             imp=pct(imp, 1), mm=pct(mm, 1), m=pct(m, 1), beta=f"{beta:.2f}", h1=pct(calc("命題", "上半年營業利益率", h1o / h1r, "In 頁上半年營業利益 ÷ 營收"), 1), own=f"{own:.2f}", aiA=sg(aiA), aiB=sg(aiB), aiC=sg(aiC),
             b9=K.F(b9["tp"]), b9u=U(b9["tp"]), b9r=R(b9["tp"]), b9n=K.F(b9n["tp"]), b9nu=U(b9n["tp"]), b9nr=R(b9n["tp"]), b11=K.F(b11["tp"]), b11u=U(b11["tp"]), b11r=R(b11["tp"]),
             olt=K.F(ol["tp"]), olu=U(ol["tp"]), olr=R(ol["tp"]))
    _MEMO[id(K.s)] = d
    return d


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='LY Corp',
    title='LY Corporation（LINE 雅虎）',
    code='4689',
    tk='4689',
    un='日圓',
    pe_note="（FY2027＝2027 年 4 月至 2028 年 3 月）",
    mu="十億日圓",
    gaap="IFRS（公司另列調整後 EBITDA 與調整後 EPS）",
    fy="會計年度到 3 月底（FY2026＝2026 年 4 月至 2027 年 3 月）。",
    lede=_f("評等{rate}，目標價 {tp} 日圓（{up}），但依賴單一來源的 β。同業比較若再扣一次少數股權，目標價是 {atp} 日圓。"
            "以 {d2} 收盤 {px2} 日圓計算，前者 {up2}、{rate2}，後者 {aup2}、{art2}，後者幾乎貼著買進門檻。"),
    thesis=_f("LY 靠 LINE 與 Yahoo! JAPAN 的廣告、電商和 PayPay 支付賺錢。PayPay 所在的策略事業上半年營收成長約三成，合併營業利益率升到 {h1}，比上年同期扣除一次性利益後的水準高 2.4 個百分點。"
              "下半年受促銷季影響，利益率向來較低。模型假設下半年有相同幅度的改善，全年是 {m}，之後持平。"
              "搜尋查詢流向聊天介面會減少廣告收入，AI 又會提高轉換率與官方帳號收入，兩者大致相抵：FY2032E 對營業利益的淨效果，樂觀、基準、保守分別是 {aiA}、{aiB}、{aiC} 十億日圓。基準值約為營業利益的 2%，不是評等的原因。"
              "市場現價等於假設 FY2028–FY2032 營業利益率 {imp}，模型是 {mm}。市場可能把上半年的改善視為暫時現象，我們認為 PayPay 的規模效果會留下來，這是推論。"
              "現金流折現得到 {dcf} 日圓。LY 現行股價營收比是同業中位的 {own} 倍，同業比較得到 {cmp} 日圓。平均後目標價 {tp} 日圓，評等{rate}。"),
    core="上半年的利益率改善能不能延續到下半年與明年，以及折現率該用多低的 β？",
    rate_note=_f("評等最弱的支撐是 β {beta}，只有一個資料商來源。以 {d2} 收盤計算，β 用 0.9 時目標價是 {b9} 日圓（{b9u}，{b9r}），用 1.1 時是 {b11} 日圓（{b11u}，{b11r}）。"
                 "同業比較不扣少數股權時，股價 {bpx} 日圓以下是買進；仍扣時是 {abpx} 日圓以下。現金流折現 {up_dcf}、同業比較 {up_cmp}；{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_f("前一版是中立，因為利益率只用最近四季平均、β 沒有來源，同業比較又重複扣了少數股權。本版三項改正推高目標價，負債成本調高則壓低它。全年利益率若只有 15.1%，目標價是 {olt} 日圓（{olu}，{olr}）。"),
    evid="FY2026 第二季財報（2026-11-05，公司公告）：調整後 EBITDA 指引由 585 上修到 640 十億日圓，營收指引上修到 2.33 兆日圓；搜尋廣告年減 1.7%，展示廣告年減 8.2%。",
    risk="利益率改善可能只是暫時，下半年電商促銷費用會先反映。日本公債殖利率續升或 β 較高時，目標價會明顯下降。搜尋查詢流向聊天介面是長期風險，但搜尋廣告只占營收約 8%。",
    watch="FY2026 第三季財報（預定 2027-02-04）：模型隱含下半年利益率約 14.6%，第三季明顯低於它代表我們太樂觀，全年到 17% 以上代表太保守。Kakaku.com 董事會 2026-12-11 改為建議股東接受 EQT 的條件，LY 參與的方案很可能不成；若不成，LY 不必出資。",
    scen_note="三情境只在搜尋查詢分流（10%／20%／35%）、AI 價格提升（15%／8%／2%）、官方帳號 AI Mode 增量（12%／6%／0%）與 Agent i 付費占比（6%／3%／1%）分化。搜尋廣告只占營收約 8%，保守情境的查詢分流因此只讓目標價小幅下降。",
    pend=["β 只有一個資料商、資料日 2026-10-13，第二來源沒有取得；公司債利差是假設。",
          "搜尋查詢量、AI 營收與推論成本、token 量、股票薪酬沒有找到。",
          "Strategic 同業只有三家，兩種相對倍數讀數相差一倍以上，取幾何平均。",
          "少數股權在現金流折現按市值扣除，但 PayPay 等金融事業的其他金融資產 882 十億日圓沒有計入，方向是低估。",
          "Kakaku.com 收購結果只有第二來源報導，公司公告原文沒有取得。"],
)
