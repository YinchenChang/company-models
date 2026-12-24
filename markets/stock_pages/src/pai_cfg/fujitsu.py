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
    a = _alt(K, cell, (("lo", "加權，相對倍數＝歷史最低"), ("one", "加權，相對倍數＝1"), ("now", "加權，相對倍數＝本公司現行"), ("hi", "加權，相對倍數＝歷史最高"), ("dcf", "只看 DCF"), ("cmp", "只看同業比較")))
    f_lo, f_hi = _flip(K, cell, a["dcf"], a["one"])
    g = lambda nm, p: s.N("命題", nm, "Seg", f"K{s.find('Seg', p, nth=1)}")
    fy26 = lambda nm, p: s.N("命題", nm, "PL", f"E{s.find('PL', p)}")
    t = lambda v: f"{v / 1000:,.0f}".replace("-", "−")
    eps = cell("情境 B FY2027E 每股盈餘", "PL", "情境 B｜EPS", "F")
    return dict(net=t(g("情境 B FY2032 Service AI 淨效果", "AI 淨效果（增量")), new=t(g("情境 B FY2032 AI 新專案", "AI 淨效果之二")), ero=t(g("情境 B FY2032 定價侵蝕", "AI 淨效果之一")),
                imp=pct(cell("現價隱含 FY2032 營業利益率", "RevDCF", "現價隱含的 FY2032 營業利益率"), 1), mm=pct(cell("情境 B FY2032E 營業利益率", "RevDCF", "情境 B FY2032E 營業利益率"), 1),
                rm=f"{inp('相對倍數基準', 'cm_adj'):.2f}", rml=f"{inp('相對倍數歷史最低', 'cm_adj', 'D'):.2f}", rmh=f"{inp('相對倍數歷史最高', 'cm_adj', 'F'):.2f}",
                tlo=say(a["lo"]), thi=say(a["hi"]), tnow=say(a["now"]), tdcf=say(a["dcf"]), tcmp=say(a["cmp"]), flo=f"{f_lo:.2f}", fhi=f"{f_hi:.2f}",
                pe=f"{K.px2 / eps:.1f}", pet=f"{K.tp / eps:.1f}", peb=f"{0.75 * K.px2 / eps:.1f}", two=_two(K, a["dcf"], a["cmp"]), bb=f"{inp('10 至 11 月買回股數', 'bb_sh'):.1f}", bl=f"{inp('β 原始值', 'beta_raw'):.2f}", lp=pct(inp("租賃負債償還占營收", "lease_pct"), 1))


C = dict(
    dir="software_ai",
    name='富士通',
    title='富士通 Fujitsu',
    code='6702',
    tk='6702',
    un='日圓',
    pe_note="（FY2027＝2027 年 4 月至 2028 年 3 月）",
    mu="百萬日圓",
    gaap="IFRS（公司另列調整後營業利益）",
    fy="會計年度到 3 月底（FY2026＝2026 年 4 月至 2027 年 3 月）。",
    lede=_f("模型假設 AI 帶來的新專案大致補回被壓低的服務單價，獲利只能緩步增加。{two}：現金流折現 {up_dcf}、同業比較 {up_cmp}。"),
    thesis=_f("富士通最大的事業 Service Solutions 靠人力提供系統整合與維運服務。AI 讓同樣的工作用更少工時完成，客戶會要求分享省下的錢，單價因此受壓；富士通要靠 Uvance 等新專案補回來。"
              "模型基準情境到 FY2032，新專案增加 {new} 十億日圓，定價侵蝕使營收減少 {ero} 十億日圓，扣掉很小的推論成本後，AI 淨效果是 {net} 十億日圓，大致打平。因此獲利成長主要來自本業營收緩增，營業利益率到 FY2032 是 {mm}。"
              "現價若只用現金流解釋，需要 FY2032 營業利益率達到 {imp}；市場可能相信價值導向定價會把利潤率推高（推論），模型沒有採用這個假設，因為公司尚未用連續幾季的服務毛利率證明。"
              "同業比較則得到較高的價值，因為富士通過去五年的股價對營收倍數與同業中位大致相同（{rm} 倍）。兩個方法各占一半，加權目標價 {tp} 日圓，相對最新收盤 {up}，評等{rate}。"),
    core="價值導向定價能否讓 Service 毛利率持續上升，而不只是用新專案補回 AI 壓低的單價？",
    rate_note=_f("支撐評等最弱的輸入是同業比較的相對倍數 {rm}，取自富士通近 20 季股價對營收倍數相對四家同業的中位數，由公開數字推算，不是公司說法。取歷史最低 {rml}，目標價 {tlo}；取歷史最高 {rmh}，目標價 {thi}；低於 {flo} 才變成放空，高於 {fhi} 才變成買進。{two}：現金流折現 {tdcf}，同業比較 {tcmp}。"),
    why="模型 FY2026 營收 3,521,533 百萬日圓，年增 0.5%；調整後營業利益 384 十億日圓，低於公司指引的 425，因為模型沒有採用指引隱含的下半年回升。之後營收每年約增 2.6%。",
    evid="上半年決算（2026-10-29，公司公告）：Service 營收年增 5.9%，但第二季調整後營業利益 59.0 十億日圓，年減 31.6%，Service 毛利率年減約 2 個百分點。營收成長，利潤率還沒跟上。",
    risk=_f("往上是下半年 Service 毛利率回到公司的 43% 目標，模型就低估獲利。往下是價值導向定價推進慢、日本以外的 Service 繼續萎縮，結果接近保守情境的 {tpC} 日圓。用本益比對照：現價約為模型 FY2027 每股盈餘的 {pe} 倍，目標價隱含 {pet} 倍；市場若只給 {peb} 倍以下，才相當於放空。"),
    watch="往上推翻：全年決算（2027 年 4 月）Service 毛利率回到 43% 以上，且調整後營業利益達到 425 十億日圓。往下推翻：Service 毛利率繼續年減，或價值導向定價占比沒有從 FY2025 的 20% 往 FY2030 的 60% 前進。",
    pend=[_f("模型自由現金流每年扣營收 {lp} 的租賃負債償還，取自 FY2025 與 FY2024 現金流量表；之後年度的實際金額要逐年更新。"),
          _f("模型已計入 2026 年 10 月到 11 月淨買回的 {bb} 百萬股，股數與現金同時調整；其中 10 月的金額以計畫平均價推算。12 月以後的買回尚未計入。"),
          _f("β 用富士通自己的單一來源原始值 {bl}；若與 NEC、野村總研共用平均值，現金流折現會較高，讀數見敏感度。"),
          "公司不揭露分部員工、利用率、計費工時與時薪；時薪由 Service 營收反推，自動化比例、價格保留率與新專案占比是本研究的假設。",
          "股票報酬費用金額公司未單列，加回後的現金流折現讀數無法計算；無風險利率日期為 2026-12-01。"],
)
