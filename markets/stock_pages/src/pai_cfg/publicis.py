# 數字一律由模型儲存格與敏感度列讀出，不手寫；公司公告數字在文字中標來源。
def _row(K, sh, pre, nth=0):
    return [j for j in sorted(K.s.idx[sh]) if str(K.s.idx[sh][j].get("A") or "").startswith(pre)][nth]


def _v(K, sh, pre, col, nth=0):   # 某頁列名開頭為 pre 的第 nth 列（Seg 頁依序為情境 A、B、C）某欄的值
    return float(K.s.raw(sh, f"{col}{_row(K, sh, pre, nth)}"))


def _in(K, key):   # In 頁：D 低、E 基準、F 高
    d = K.s.idx["In"][_row(K, "In", key)]
    return [float(d[c]) if isinstance(d.get(c), (int, float)) else None for c in "DEF"]


def _sc(K, key, side=None):   # Sens 一列
    return next(x for x in K.s.sens_rows if x["key"] == key and (side is None or x["side"] == side))


def _sg(u, n=0):
    return ("+" if u >= 0 else "−") + f"{abs(u) * 100:.{n}f}%"


def _bn(v, n=1):
    return ("−" if v < 0 else "") + f"{abs(v) / 1000:.{n}f}"


def _pc(v, n=1):
    return f"{v * 100:.{n}f}%"


def _case(K, key, side=None):   # 「加權目標價 X（上檔 Y，評等）」
    t = _sc(K, key, side)["tp"]
    return f"{K.F(t)} {K.V['un']}（{_sg(K.U(t))}，{K.rating(K.U(t))}）"


def _cm_at(K, u):   # 加權上檔等於 u 時的相對倍數；同業比較對相對倍數為線性，用低案與基準兩點推
    lo, b, _ = _in(K, "cm_adj")
    return b + ((1 + u) * K.px2 - K.tp) / ((_sc(K, "cm_adj", "低")["tp"] - K.tp) / (lo - b))


def _m_of(K, key):   # 某個相對倍數案例用的倍數（由該案目標價倒推，線性）
    lo, b, _ = _in(K, "cm_adj")
    return b + (_sc(K, key)["tp"] - K.tp) / ((_sc(K, "cm_adj", "低")["tp"] - K.tp) / (lo - b))


def _comp_up(K, m):   # 相對倍數為 m 時，只看同業比較的上檔
    lo, b, _ = _in(K, "cm_adj")
    k = 2 * (_sc(K, "cm_adj", "低")["tp"] - K.tp) / (lo - b)   # 權重 50%
    return K.U(k * m)


def _x(K):
    lo, b, hi = _in(K, "cm_adj")
    s = lambda p, n=1: _v(K, "Seg", p, "K", n)
    net = lambda n: _v(K, "Seg", "AI 淨效果（新服務", "K", n)
    nrm = lambda c: _v(K, "PL", "營業利潤率（分母為 net revenue", c)
    cmg = _v(K, "PL", "營收：Connected Media", "K") / _v(K, "PL", "營收：Connected Media", "F")
    hum = (_v(K, "PL", "營收：Intelligent Creativity", "K") + _v(K, "PL", "營收：Technology", "K")) / (_v(K, "PL", "營收：Intelligent Creativity", "F") + _v(K, "PL", "營收：Technology", "F"))
    ownm = _v(K, "Val", "現行 P/S ÷ 同業", "B")
    return dict(K.V, cmg=_pc(cmg ** .2 - 1), humg=_pc(hum ** .2 - 1), be=f"{_cm_at(K, .25):.2f}", cm=f"{b:.2f}", cml=f"{lo:.2f}", cmh=f"{hi:.2f}", ownm=f"{ownm:.2f}", own_cmp=_sg(_comp_up(K, ownm)),
                mimp=_pc(_v(K, "RevDCF", "現價隱含的 FY2032 營業利益率", "B")), m32=_pc(_v(K, "RevDCF", "情境 B FY2032E 營業利益率", "B")), wacc=_pc(_v(K, "Val", "WACC", "B")), psm=f"{_v(K, 'Val', '同業中位數 P/S', 'B'):.2f}",
                net=_bn(net(1), 2), netA="+" + _bn(net(0), 2), netC=_bn(net(2), 2), nr26=_pc(nrm("E")), nr32=_pc(nrm("K")), evx=f"{_v(K, 'Val', 'Publicis 現行 EV ÷', 'B'):.1f}",
                pre=_case(K, "cm_adj:pre_med"), one=_case(K, "cm_adj", "低"), hi_c=_case(K, "cm_adj", "高"), ro=_case(K, "ronic_sp", "低"), be_b=_case(K, "beta_raw", "高"), gc=_case(K, "g_cm", "低"), cs0=_case(K, "cs", "低"), cs1=_case(K, "cs", "高"))


def _t(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Publicis',
    title='Publicis 陽獅集團',
    code='PUB',
    tk='PUB',
    un='歐元',
    mu="百萬歐元",
    gaap="IFRS",
    fy="會計年度＝日曆年；公司半年報（6 月、12 月）加季營收公告。FY2026 為上半年實際＋下半年估計；LiveRamp 於 2026 年第四季併入（約 2 個月）。",
    lede=_t("AI 壓低創意與技術服務的人力收費，媒體與資料業務的成長把它補回來。現金流折現 {up_dcf}、同業比較 {up_cmp}，合為{rate}；股價對同業的溢價要到 {be} 倍以上才升為買進，高於自己歷史最高的 {cmh} 倍。"),
    thesis=_t("Publicis 有兩種收費方式。創意（Intelligent Creativity）與技術服務（Technology，即 Sapient）按人力工時收費，AI 減少工時後客戶會要求降價或自己做，模型讓這兩塊 FY2027 到 FY2032 每年只成長約 {humg}。媒體與資料（Connected Media，含 Epsilon 的第一方資料，2026 年第四季再加上 LiveRamp）按媒體量與資料平台收費，AI 對它是工具，每年成長約 {cmg}，是集團成長的主要來源。整體 AI 淨效果在情境 B 的 FY2032 為 {net} 十億歐元（樂觀 {netA}、保守 {netC}），金額不大；淨營收口徑營業利益率由 {nr26} 只到 {nr32}，因為模型假設省下的人力大部分讓給客戶 [Assumed]。"
              "市場的看法（推論）：EV/EBITA 約 {evx} 倍，現價隱含 FY2032 營收口徑營業利益率 {mimp}，低於模型的 {m32}，等於預期 AI 會讓利益率下滑。這個隱含值取決於 {wacc} 的折現率，而 β 只有單一來源，所以差距沒有表面上那麼確定。我們認為利益率大致守得住，現金流折現因此 {up_dcf}。同業比較方向相反：市場現在給它同業中位數 {ownm} 倍的 P/S，已高於自己歷史中位的 {cm} 倍，回到歷史中位就是 {up_cmp}。兩法加權目標價 {tp} 歐元，上檔 {up}，{rate}。"),
    core="AI 壓縮製作與媒體採買的人力工時之後，Epsilon 資料與媒體業務能否讓有機淨營收成長持續領先同業，並讓利益率上升而不是下降？",
    rate_note=_t("最弱的輸入是股價對同業的溢價，模型用自家 10 個半年點的中位 {cm} 倍（Derived）；這串歷史在 2023-12 由 1.01～1.27 倍跳到 1.95～2.61 倍，中位剛好落在斷點上。只取前段時目標價 {pre}，要到 {be} 倍才升為買進。現金流折現（{up_dcf}）看利益率守得住，同業比較（{up_cmp}）看溢價回落，方向相反。{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_t("FY2032E 營收口徑營業利益率 {m32}，高於現價隱含的 {mimp}；淨營收口徑 {nr26} 到 {nr32}，沒有假設 AI 帶來利益率擴張。股價對同業的溢價已高於歷史中位，抵銷了現金流折現的上檔。"),
    evid="2026 Q3 營收公告（公司公告）：Q3 淨營收有機成長 5.0%，Connected Media 占約 62%。公司稱已拿下的新客戶可支撐 2027 年約 2 個百分點的有機成長（2026-10-13，Interested-party）。",
    risk=_t("Connected Media 成長放慢時目標價 {gc}，自動化省下的成本只留三成時 {cs0}；單一輸入都翻不動評等，保守情境上檔 {upC}。β 只有單一來源，取高值時 {be_b}。"),
    watch="太樂觀的證據：季有機成長低於 WPP、Omnicom、Dentsu，或 2027 年利益率指引低於 2026 年。太保守的證據：Technology（Sapient）轉為成長，且指引利益率明顯高於 18%。下一次：2026 年全年財報（2027-02）。",
    scen_note=_t("三情境差在 AI 自動化工時比例、價格保留率、新服務、客戶自製流失與各業務成長；FY2032 AI 淨效果 A／B／C 為 {netA}／{net}／{netC} 十億歐元。"),
    pend=["公司不揭露各業務線的金額與利益率、Epsilon 與 Sapient 單獨數字、AI 營收；業務組成只用 Q3 占比分攤（Derived），AI 省工比例、留存比例、新服務與自製流失皆為 Assumed。",
          "β 只有單一來源（0.64）；無 IFRS 每股盈餘共識。本公司 P/S 的股數用 2025-12-31 數。",
          "LiveRamp 收購價分攤與交割日匯率未公布，企業價值以 1.15 換算（Assumed）；或有對價（earn-out）與少數股權買斷承諾已含在公司毛債務 3,326 內（上半年簡報列 550），不另扣；7 月發放的 FY2025 股利 936 已自 6-30 淨現金扣除，權益法投資 45 加入估值橋，其他非流動金融資產 304 多與營運相連、不計入（若計入每股約 +1.2 歐元）。",
          "模型 FY2026 營運資金前自由現金流 1,896 百萬歐元，低於公司指引約 2,200；差在股份基礎給付等非現金加回與稅款時點（上半年付現稅 266、帳面 281），模型偏保守。",
          "匯率未入模型，屬保守：歐元兌美元 2026-12-18 為 1.073，低於公司指引基準 1.161，代表美元走強；美國約占淨營收 59%，對以歐元報告的淨營收是順風，粗估約 +4～5%。"],
    seg_skip_empty=True,
    seg_note="公司只揭露淨營收合計與三大業務占比（Q3 2026 約 62／25／13），不揭露各業務金額；圖中 Connected Media、Intelligent Creativity、Technology 的金額是模型依占比分攤（Derived），FY2024–FY2025 只有合計，不畫。",
)
