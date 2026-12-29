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
    a = _alt(K, cell, (("e8", "加權，相對倍數＝最近 8 季"), ("ps", "加權，相對倍數只用 PS 讀數"), ("now", "加權，相對倍數＝本公司現行"), ("one", "加權，相對倍數＝1"), ("dcf", "只看 DCF"), ("cmp", "只看同業比較")))
    f_lo, f_hi = _flip(K, cell, a["dcf"], a["one"])
    th = lambda nm, p: s.N("命題", nm, "Thesis", f"M{s.find('Thesis', p, nth=1)}")
    t = lambda v: f"{v:,.1f}".replace("-", "−")
    pr = s.calc("命題", "中立與放空分界的股價", K.tp / 0.75, "模型加權目標價 ÷ 0.75")
    short = K.U(K.tp) < -0.25
    edge = f"股價回到 {K.F(pr)} 日圓以下，評等才會回到中立" if short else f"股價高於 {K.F(pr)} 日圓時，評等就會降為放空"
    flip = f"相對倍數高於 {f_lo:.2f} 就回到中立" if short else f"相對倍數低於 {f_lo:.2f} 就變成放空"
    eps = cell("情境 B FY2028E 每股盈餘", "PL", "EPS（日圓；分割後）", "I")
    return dict(net=t(th("情境 B FY2032 AI 淨效果（營收）", "AI 淨效果（營收口徑）")), new=t(th("情境 B FY2032 AI 新專案", "AI 新專案營收")), ero=t(th("情境 B FY2032 價格侵蝕", "價格侵蝕")),
                sav=t(th("情境 B FY2032 省下人力成本", "省下人力成本")), op=t(th("情境 B FY2032 AI 營業利益效果", "AI 營業利益效果")), be=pct(th("情境 B 損益兩平價格保留率", "損益兩平所需價格保留率"), 0),
                ret=pct(inp("情境 B 價格保留率", "ret_B"), 0),
                imp=pct(cell("現價隱含 FY2032E 營業利益率", "RevDCF", "現價隱含 FY2032E 營業利益率"), 1), mm=pct(cell("模型 FY2032E 營業利益率", "RevDCF", "模型 FY2032E 營業利益率"), 1),
                rm=f"{inp('相對倍數基準', 'rm_adj'):.2f}", rm8=f"{inp('相對倍數最近 8 季中位', 'rm_8q'):.2f}",
                rmn=f"{s.N('命題', '現行相對值', 'Val', 'E' + str(s.find('Val', '加權，相對倍數＝本公司現行'))):.2f}",
                t8=say(a["e8"]), tnow=say(a["now"]), tdcf=say(a["dcf"]), tcmp=say(a["cmp"]), edge=edge, flip=flip, tps=say(a["ps"]), pe=f"{K.px2 / eps:.1f}", two=_two(K, a["dcf"], a["cmp"]),
                tob=f"{inp('公開收購買回股數', 'tob_sh'):.1f}", toby=f"{s.calc('命題', '買回金額', inp('公開收購買回股數', 'tob_sh') * inp('公開收購單價', 'tob_yen') / 100, '股數 × 單價'):,.0f}",
                tv=pct(cell("情境 B 終值占企業價值", "Val", "終值占 EV", nth=1), 0) if any(str(v.get("A", "")).startswith("終值占 EV") for v in s.idx["Val"].values()) else "約八成")


C = dict(
    dir="software_ai",
    name='NEC',
    title='NEC',
    code='6701',
    tk='6701',
    un='日圓',
    mu="十億日圓",
    gaap="IFRS（公司分部利益為 non-GAAP 營業利益）",
    fy="會計年度到 3 月底（FY2027＝2026 年 4 月至 2027 年 3 月）。",
    lede=_f("現金流折現 {up_dcf}，同業比較 {up_cmp}；偏低的評價主要來自同業比較假設 NEC 會回到過去五年的相對倍數。{edge}。"),
    thesis=_f("NEC 的主要獲利來自日本國內的 IT 服務，按投入人力收費。AI 省下工時後，客戶會要求降價；模型基準情境假設省下工時的價值有 {ret} 留在 NEC，低於損益兩平所需的 {be}（假設，不是公司揭露）。"
              "到 FY2032，AI 新專案帶來 {new} 十億日圓營收，價格侵蝕使營收減少 {ero} 十億日圓；即使省下 {sav} 十億日圓人力成本，AI 對營業利益的淨效果仍是 {op} 十億日圓。防衛與海纜成長補回這個缺口，所以營業利益率大致持平，FY2032 是 {mm}。"
              "現價用現金流解釋時需要的營業利益率是 {imp}，與模型接近，表示獲利面的看法和市場差不多。真正的差異在倍數：NEC 現在的股價對營收倍數是同業中位的 {rmn} 倍，過去五年的歷史值只有 {rm} 倍；模型用歷史值，市場則認為利潤率改善後應維持現在的水準（推論）。"
              "兩法各半，加權目標價 {tp} 日圓，相對最新收盤 {up}，評等{rate}。"),
    core="NEC 相對同業的倍數已由約 0.4 倍升到約 1 倍，這是利潤率改善換來的永久提升，還是會回到過去？",
    rate_note=_f("最弱的輸入是同業比較的相對倍數 {rm}，由公開股價與營收推算，不是公司說法。它是兩個近 20 季中位數的平均：股價營收比讀數，以及再除以成長率的讀數；後者這次才剛湊滿 12 個有效點，跳動很大。只用股價營收比讀數，目標價 {tps}。{flip}。這五年利潤率大幅改善，中位數可能過時：用最近 8 季 {rm8} 是 {t8}，維持現在的相對值是 {tnow}。{two}。"),
    why="模型 FY2027 營收 3,939 十億日圓、non-GAAP 營業利益 501.8 十億日圓，比公司指引高 5.3% 與 9.1%。獲利估得比公司高，目標價仍低於現價，原因是倍數，不是獲利。",
    evid="上半年決算（2026-10-28，公司公告）：營業利益高於公司計畫，第二季國內 IT 訂單實質年增 4%。全年指引含約 1,000 億日圓營收的風險準備，媒體轉述是為了零件短缺與景氣，不是需求已經下滑。",
    risk=_f("往上是市場維持現在的倍數；12 月上漲伴隨量子安全加密題材的報導，若轉成訂單，倍數更難回落。往下是折現率：β 約 0.55、折現率約 5%，終值占企業價值約八成，β 稍高，目標價就明顯下降。現價約為模型 FY2028 每股盈餘的 {pe} 倍。"),
    watch="往上推翻：第三季決算（約 2027 年 1 月下旬）Domestic non-GAAP 營業利益率高於上半年的 12.1%，且公司上修全年指引。往下推翻：該利益率跌破 10.1%，或 FY2028 指引沒有往 15% 的中期目標前進。",
    pend=[_f("模型已計入 2026-12-15 公告的公開收購：買回 {tob} 百萬股、約 {toby} 億日圓，股數與現金同時調整；2027-01-07 起交割，公告沒有提到註銷。"),
          "本版補上公司持有的權益投資約 198 十億日圓，並扣掉已除權未付的中間股利 27 十億日圓；其中約 107 十億日圓是未上市股票，以公司帳面公允價值計。",
          "公司下半年的風險準備若真的用到，FY2027 營收與獲利會低於模型；這個情況只放在敏感度，沒有放進基準。",
          "租賃負債沒有列入債務，所以自由現金流扣掉租賃利息。",
          "未揭露 token 量、代理任務量與利用率；每任務 token 取類比，價格保留率是本研究的假設。",
          "FY2024 新口徑分部與財報後共識未找到。"],
)
