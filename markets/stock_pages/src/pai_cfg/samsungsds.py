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
    N = lambda lab_, sh, c: s.N("命題", lab_, sh, c)
    h = lambda prefix: s.find("Hist", prefix)
    calc = s.calc
    r_si, r_cl, r_lg, r_rev = h("其中 SI＋ITO"), h("其中 Cloud"), h("Logistics（物流）"), h("營收")
    si3, si3p = N("SI＋ITO 營收 3Q26", "Hist", f"N{r_si}"), N("SI＋ITO 營收 3Q25（Derived）", "Hist", f"J{r_si}")
    cl3, cl3p = N("Cloud 營收 3Q26", "Hist", f"N{r_cl}"), N("Cloud 營收 3Q25（Derived）", "Hist", f"J{r_cl}")
    rev3 = N("合併營收 3Q26", "Hist", f"N{r_rev}")
    aff = N("關係人營收占合併營收 FY2025（媒體轉引 DART）", "Hist", f"I{h('關係人營收占合併營收（FY2025）')}")
    a = _alt(K, cell, (("one", "加權，相對倍數＝1"), ("now", "加權，相對倍數＝本公司現行"), ("last", "加權，相對倍數＝最近一季"), ("dcf", "只看 DCF"), ("cmp", "只看同業比較")))
    f_lo, f_hi = _flip(K, cell, a["dcf"], a["one"])
    cmp1 = calc("命題", "同業中位倍數不打折的同業比較目標價", 2 * a["one"] - a["dcf"], "Val「相對倍數＝1」加權目標價 × 2 − 現金流折現")
    th = lambda nm, p: N(nm, "Thesis", f"N{s.find('Thesis', p, nth=1)}")
    t = lambda v: f"{v:,.1f}"
    r_oi = s.find("PL", "合併營業利益")
    nc = cell("淨現金與非營業項目", "RevDCF", "淨現金與非營業項目")
    mcap = cell("股權市值（模型現價）", "Val", "股權市值")
    oi27 = N("FY2027E 營業利益（情境 B）", "PL", f"I{r_oi}")
    mc2 = calc("命題", "股權市值（最新收盤，含可轉債轉換股）", mcap * K.px2 / cell("模型現價", "Val", "現價"), "Val 股權市值 × 最新收盤 ÷ 模型現價")
    ev = calc("命題", "扣淨現金後的企業價值 ÷ FY2027E 營業利益", (mc2 - nc) / oi27, "（股權市值 − 淨現金）÷ FY2027E 營業利益")
    e1, e2 = (calc("命題", f"營業利益 {m} 倍加淨現金，相對最新收盤", (m * oi27 + nc) / mc2 - 1, f"（{m} × FY2027E 營業利益 ＋ 淨現金）÷ 股權市值 − 1") for m in (12, 15))
    evr = K.rating(e1) if K.rating(e1) == K.rating(e2) else f"{K.rating(e1)}到{K.rating(e2)}"
    hi = next(x for x in s.sens_rows if x["key"] == "rm_adj" and x["side"] == "高")["tp"]
    li = [x for x in s.sens_rows if x["key"] == "lease_ir"]
    return dict(ev=f"{ev:.0f}", e1=spct(e1, 0), e2=spct(e2, 0), evr=evr, si3=t(si3), siy=spct(calc("命題", "SI＋ITO 3Q26 年增", si3 / si3p - 1, "Hist 3Q26 ÷ 3Q25 − 1"), 1),
                cy=spct(calc("命題", "Cloud 3Q26 年增", cl3 / cl3p - 1, "Hist 3Q26 ÷ 3Q25 − 1"), 0),
                cs=pct(calc("命題", "Cloud 占 3Q26 合併營收", cl3 / rev3, "Hist Cloud ÷ 合併營收"), 0), aff=pct(aff, 1),
                ero=t(th("情境 B FY2032 價格侵蝕", "價格侵蝕")), new=t(th("情境 B FY2032 AI 新專案", "AI 新專案營收")), sav=t(th("情境 B FY2032 省下人力成本", "省下人力成本")),
                op=t(th("情境 B FY2032 AI 營業利益效果", "AI 營業利益效果")), ret=pct(inp("情境 B 價格保留率", "ret_B"), 0), be=pct(th("情境 B 損益兩平價格保留率", "損益兩平所需價格保留率"), 0),
                oi26=t(N("FY2026E 營業利益（情境 B）", "PL", f"H{r_oi}")), oi32=t(N("FY2032E 營業利益（情境 B）", "PL", f"N{r_oi}")),
                imp=pct(cell("現價隱含 FY2032E 營業利益率", "RevDCF", "現價隱含 FY2032E 營業利益率"), 1), mm=pct(cell("模型 FY2032E 營業利益率（情境 B）", "RevDCF", "模型 FY2032E 營業利益率"), 1),
                rm=f"{inp('相對倍數基準', 'rm_adj'):.3f}", rmh=f"{inp('相對倍數歷史最高', 'rm_adj', 'F'):.2f}",
                rmn=f"{N('現行相對值', 'Val', 'E' + str(s.find('Val', '加權，相對倍數＝本公司現行'))):.2f}",
                tone=say(a["one"]), tnow=say(a["now"]), tdcf=say(a["dcf"]), tcmp=say(a["cmp"]), cmp1=say(cmp1), flo=f"{f_lo:.2f}", tlast=say(a["last"]), two=_two(K, a["dcf"], a["cmp"]), hi=say(hi),
                gc=pct(inp("雲端 FY2027 基線年增", "gc_27"), 1), lir=pct(inp("租賃利息率", "lease_ir"), 1),
                nc=pct(calc("命題", "淨現金占股權市值（模型現價）", nc / mcap, "RevDCF 淨現金 ÷ Val 股權市值"), 0))


C = dict(
    dir="software_ai",
    name='三星 SDS',
    title='三星 SDS Samsung SDS',
    code='018260',
    tk='018260',
    un='韓元',
    mu='十億韓元',
    gaap="K-IFRS",
    lede=_f("獲利在模型裡是成長的，AI 對系統整合與維運的營業利益也是正貢獻。{rate}的理由是股價倍數遠高於公司自己過去五年的水準：現金流折現 {up_dcf}、同業比較 {up_cmp}。"),
    thesis=_f("三星 SDS 替三星集團做系統整合、維運、雲端與物流，FY2025 有 {aff} 營收來自關係人（媒體轉引申報資料）。系統整合與維運營收在縮小，2026 年第三季 {si3} 十億韓元，年增率 {siy}；雲端成長快，年增 {cy}，但只占營收 {cs}。"
              "AI 會讓客戶要求降價，模型到 FY2032 因此少收 {ero} 十億韓元，但同時省下 {sav} 十億韓元人力成本，再加上新專案，AI 對系統整合與維運營業利益的淨效果是增加 {op} 十億韓元。合併營業利益由 FY2026 的 {oi26} 升到 FY2032 的 {oi32} 十億韓元。"
              "所以看法不是獲利會變差，而是價格已經走得更遠：現價要求 FY2032 營業利益率達到 {imp}，模型是 {mm}。股價對營收倍數現在是同業中位的 {rmn} 倍，近五年中位只有 {rm} 倍；市場在為資料中心擴產與安全題材定價（推論），模型假設倍數會回到自己的歷史水準。"
              "如果完全不打折、直接用同業中位倍數，同業比較會是 {cmp1}；模型沒有採用，因為公司過去五年從未得到與同業相同的倍數，物流又是低毛利的轉手營收。2026 年 6 月底單季的相對值則會得到 {tlast}。兩法各半，加權目標價 {tp} 韓元，相對最新收盤 {up}，評等{rate}。"),
    core="AI 資料中心與安全業務能否把營業利益率推到現價所需的水準，使較高的倍數站得住？",
    rate_note=_f("支撐評等最弱的輸入是同業比較的相對倍數 {rm}，取自三星 SDS 近 20 季的歷史中位，由公開數字推算，不是公司說法。高於 {flo} 就變成中立；歷史最高 {rmh} 的目標價是 {hi}，維持現在的相對值是 {tnow}。{two}：現金流折現 {tdcf}，同業比較 {tcmp}。改看營業利益，扣掉淨現金後企業價值是 FY2027 的 {ev} 倍；給 12 到 15 倍（本研究自取的區間）是 {e1} 到 {e2}，屬{evr}。放空靠的是營收倍數回到歷史水準。"),
    why=_f("模型的獲利是成長的，FY2027 營業利益約 1 兆韓元，與公司口頭目標相近。雲端 FY2027 年增已調高到 {gc}，與 2026 前三季實績一致；但雲端占比還小，仍不足以支持現價。"),
    evid="第三季業績（2026-10-29，公司簡報）：營收 3,772.5、營業利益 241.0 十億韓元，其中雲端營收 796.1。2026-10-30 公司表示正就 200 MW 以上的 AI 資料中心優先協商，尚未簽約（公司說法）。",
    risk=_f("最大的風險是題材推升倍數：12 月股價連漲 12 個交易日，媒體歸因於安全與後量子密碼需求；若變成訂單，倍數可能長期高於歷史。其次是資料中心簽約且獲利高於模型。淨現金約占市值 {nc}，也會限制跌幅。"),
    watch="推翻放空的是數字變好：第四季財報（約 2027 年 1 月）IT Services 營業利益率高於 10.2%、系統整合與維運營收恢復成長、雲端年增高於 18%，或 AI 資料中心簽約並揭露高於模型的每 MW 收費。",
    pend=[_f("模型自由現金流已扣租賃利息，利率 {lir} 由公司 2026 年第三季檢閱報告書的前三季租賃利息與平均租賃負債推算；年報公布後要更新。"),
          "第三季由公司簡報與資料商季表互相印證後滾入，並以 2026-11-17 檢閱報告書核對主要餘額；9 月底現金與短期金融商品比 6 月底少約 356 十億韓元，原因待申報附註確認。",
          "長期金融商品約 453 十億韓元全是股權投資與關聯企業（含 Dunamu、Anthropic 持股），本版起依帳面全額加回，每股約加 3,100 韓元目標價；上市持股市價變動未反映。",
          "系統整合單項第三季年減約 16% 是公司簡報說法，模型只拆到系統整合與維運合計；員工數與利用率未取得。",
          "每任務 token 與價格層級取類比，價格保留率與資料中心利潤率是本研究的假設。",
          "同業前瞻本益比與第二來源的 β 未取得；相對倍數只有股價營收比一種讀數。"],
)
