from stocklib import spct, pct

_MEMO = {}


def _x(K):
    """命題與觀察要用的模型讀數：全部由活頁簿讀出或換算，不手寫。同一頁只讀一次。"""
    if id(K.s) not in _MEMO:
        _MEMO[id(K.s)] = dict(K.V, **_read(K))
    return _MEMO[id(K.s)]


def _f(t):
    return lambda K: t.format(**_x(K))


def _tools(K):
    s = K.s
    cell = lambda name, sh, prefix, col="B", nth=0: s.N("命題", name, sh, f"{col}{s.find(sh, prefix, nth=nth)}")
    inp = lambda name, key, col="E": s.N("命題", name, "In", f"{col}{next(i for i in sorted(s.idx['In']) if s.idx['In'][i].get('A') == key)}")
    say = lambda v: f"{K.F(v)}（{spct(K.U(v), 0)}，{K.rating(K.U(v))}）"
    return s, cell, inp, say


def _alt(K, cell, items):
    """Val 頁「評等對照」各列：目標價讀模型，上檔與評等以本頁最新收盤計算。"""
    return {k: cell(f"評等對照：{p}", "Val", p) for k, p in items}


def _flip(K, cell, dcf, one):
    """評等分界的相對倍數：加權目標價＝各半；相對倍數＝1 的加權目標價 × 2 − 現金流折現＝未調整的同業比較。"""
    comp1 = 2 * one - dcf
    c = K.s.calc
    return (c("命題", "相對倍數低於此值評等為放空", (1.5 * K.px2 - dcf) / comp1, "（最新收盤 × 0.75 × 2 − 現金流折現）÷ 未調整的同業比較"),
            c("命題", "相對倍數高於此值評等為買進", (2.5 * K.px2 - dcf) / comp1, "（最新收盤 × 1.25 × 2 − 現金流折現）÷ 未調整的同業比較"))


def _two(K, dcf, cmp_):
    a, b = K.U(dcf), K.U(cmp_)
    ra, rb = K.rating(a), K.rating(b)
    if a * b < 0:
        return "兩個方法指向相反方向，加權後大致抵銷" + (f"，單獨看都是{ra}" if ra == rb else f"：只看現金流折現是{ra}，只看同業比較是{rb}")
    return "兩個方法同方向，單獨看都是" + ra if ra == rb else f"兩個方法同方向，但只看現金流折現是{ra}、只看同業比較是{rb}"


def _read(K):
    s, cell, inp, say = _tools(K)
    a = _alt(K, cell, (("lo", "加權，相對倍數＝近 20 季最低"), ("one", "加權，相對倍數＝1"), ("now", "加權，相對倍數＝本公司現行"), ("hi", "加權，相對倍數＝近 20 季最高"), ("dcf", "只看 DCF"), ("cmp", "只看同業比較")))
    f_lo, f_hi = _flip(K, cell, a["dcf"], a["one"])
    th = lambda nm, p: s.N("命題", nm, "Thesis", f"M{s.find('Thesis', p, nth=1)}")
    t = lambda v: f"{v:,.1f}"
    bs = [x for x in s.sens_rows if x["key"] in ("beta", "beta_raw") and not x["kind"]]
    bhi = max(bs, key=lambda x: -x["tp"])
    return dict(pe=f"{cell('同業前瞻本益比中位數', 'Val', '同業 P/E 中位數', 'C'):.1f}", pe1=say(cell('前瞻本益比對照（相對倍數 1）', 'Val', '對照列（不進加權）：前瞻 P/E Comparable，rel_mult＝1.00')), pe2=say(cell('前瞻本益比對照（現行相對值）', 'Val', '對照列（不進加權）：前瞻 P/E Comparable，rel_mult＝本公司')),
                net=t(th("情境 B FY2032 AI 淨效果（營收）", "AI 淨效果（營收口徑）")), new=t(th("情境 B FY2032 AI 新專案", "AI 新專案營收")), ero=t(th("情境 B FY2032 價格侵蝕", "價格侵蝕")),
                newp=t(K.s.calc('命題', '情境 B FY2032 AI 新專案變成的利益', th('情境 B FY2032 AI 營業利益效果', 'AI 營業利益效果') + th('情境 B FY2032 價格侵蝕', '價格侵蝕') - th('情境 B FY2032 省下人力成本', '省下人力成本') + th('情境 B FY2032 推論成本', '推論成本（取代工時'), '營業利益效果＋價格侵蝕−省下人力＋推論成本')), inf=t(th('情境 B FY2032 推論成本', '推論成本（取代工時')),
                sav=t(th("情境 B FY2032 省下人力成本", "省下人力成本")), op=t(th("情境 B FY2032 AI 營業利益效果", "AI 營業利益效果")), be=pct(th("情境 B 損益兩平價格保留率", "損益兩平所需價格保留率"), 0),
                ret=pct(inp("情境 B 價格保留率", "ret_B"), 0), ke=pct(cell("股權成本", "Val", "股權成本"), 1), beta=f"{inp('β（調整後）', 'beta'):.2f}",
                bhi=say(bhi["tp"]),
                imp=pct(cell("現價隱含 FY2032E 營業利益率", "RevDCF", "現價隱含 FY2032E 營業利益率"), 1), mm=pct(cell("模型 FY2032E 營業利益率", "RevDCF", "模型 FY2032E 營業利益率"), 1),
                m27=pct(s.N("命題", "FY2027E 營業利益率（情境 B）", "PL", f"H{s.find('PL', '營業利益率')}"), 1),
                rm=f"{inp('相對倍數基準', 'rm_adj'):.2f}", rml=f"{inp('相對倍數近 20 季最低', 'rm_adj', 'D'):.2f}",
                tlo=say(a["lo"]), tnow=say(a["now"]), tdcf=say(a["dcf"]), tcmp=say(a["cmp"]), flo=f"{f_lo:.2f}", two=_two(K, a["dcf"], a["cmp"]),
                nsh=f"{inp('2026-11-20 買回股數', 'nov_sh'):.2f}", nyen=f"{inp('2026-11-20 買回金額', 'nov_yen') * 10:,.0f}")


C = dict(
    dir="software_ai",
    name='野村總研',
    title='野村總合研究所 NRI',
    code='4307',
    tk='4307',
    un='日圓',
    mu="十億日圓",
    gaap="IFRS",
    fy="會計年度到 3 月底（FY2027＝2026 年 4 月至 2027 年 3 月）。",
    lede=_f("模型假設省下工時的價值有 {ret} 留在公司，所以 AI 壓低營收，對獲利卻是加分；留不到 {be} 就變成扣分。現價要求的利潤率比模型更高。現金流折現 {up_dcf}、同業比較 {up_cmp}。"),
    thesis=_f("野村總研替日本金融業開發並長期維運系統，按投入人力收費。AI 讓工時減少後，客戶會要求分享好處；模型基準情境到 FY2032，價格侵蝕減少營收 {ero} 十億日圓，AI 新專案只補回 {new} 十億日圓，營收淨效果是 {net} 十億日圓。"
              "新專案也要成本，只有 {newp} 十億日圓變成利益；公司另外省下 {sav} 十億日圓人力成本，付出 {inf} 十億日圓推論成本。四項相加（−{ero}＋{newp}＋{sav}−{inf}），AI 對營業利益的淨效果是 {op} 十億日圓，營業利益率由 FY2027 的 {m27} 升到 FY2032 的 {mm}。這個結果取決於省下工時的價值有 {ret} 留在公司（假設），損益兩平是 {be}。"
              "現價要用現金流解釋，FY2032 營業利益率必須到 {imp}。我們不否認獲利會成長，差別在於成長幅度：模型不假設客戶會讓野村總研留下更多好處。同業比較已給它同業中位 {rm} 倍的股價對營收倍數，反映它較高的利潤率，結果仍低於現價。"
              "兩法各半，加權目標價 {tp} 日圓，相對最新收盤 {up}，評等{rate}。"),
    core="客戶要求分享 AI 省下的工時後，野村總研能不能把營業利益率推到現價所需的水準？",
    rate_note=_f("支撐評等最弱的輸入是 β {beta}，只有單一資料商，沒有第二來源，使股權成本只有 {ke}；β 取敏感度高值時目標價 {bhi}。其次是相對倍數 {rm}，取自野村總研近 20 季中位；低於 {flo} 就變成放空，歷史最低 {rml} 的目標價是 {tlo}。{two}：現金流折現 {tdcf}，同業比較 {tcmp}。"),
    why="模型 FY2027 營收 873.7、營業利益 179.2 十億日圓，貼近公司上修後的指引 870 與 180。之後營收每年約增 4% 到 5%，利潤率持續上升；獲利改善已經算進去，仍不足以支持現價。",
    evid="上半年決算（2026-10-29，公司公告）：營收 429,906 百萬日圓，營業利益 88,272 百萬日圓；金融 IT 營收年增 8.8%，營業利益年增 17.7%。公司上修全年指引，稱 AI 提升生產力有貢獻，但沒有量化。",
    risk=_f("往上是公司留住更多 AI 省下的好處，或 AI 顧問與產品放量，利潤率就高於模型。往下是 β 或倍數不如假設，以及客戶集中在日本金融業；保守情境目標價 {tpC} 日圓（{upC}）。"),
    watch="往上推翻：第三季決算（預期 2027 年 1 月下旬）金融 IT 營業利益率高於上半年，且全年指引再度上修。往下推翻：金融 IT 營業利益率跌破 15.3%，或訂單餘額低於 2026 年 9 月的 341.1 十億日圓。",
    pend=[_f("模型已計入 2026-11-20 買回的 {nsh} 百萬股、約 {nyen} 億日圓；其中 3.12 百萬股已在 11 月 30 日註銷。"),
          "β 只有單一資料商，日期為 2026-11-09；改用三家日本 IT 服務公司的平均值，現金流折現會較低，屬方法選擇，尚未採用。",
          "未揭露 token 量、代理任務量、勞務費拆分與利用率；每任務 token 取類比，價格保留率是本研究的假設。",
          "分部營業利益新口徑的 FY2026 重編值與財報後共識未找到；FY2026 含澳洲減損，利益率不能直接比較。",
          _f("用盈餘看比頁首更保守，只作對照、不進目標價：同業前瞻本益比中位 {pe} 倍乘上模型每股盈餘是 {pe1}，改用野村總研現行的相對本益比是 {pe2}。同業 8 家報價都已逾期。"),
          "無風險利率日期為 2026-12-01。"],
)
