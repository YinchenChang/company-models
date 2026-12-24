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
    usd = lambda c: _v(K, "Seg", "美元營收", c, 1) - (0 if c < "F" else _v(K, "Seg", "MHP 併購營收", c, 1))
    ownm = _m_of(K, "cm_adj:own_rel")   # 模型現價日的溢價
    return dict(K.V, net=_bn(s("AI 淨效果（"), 2), new=_bn(s("AI 淨效果之二"), 2), ero=_bn(s("AI 淨效果之一"), 2), inf=_bn(s("AI 淨效果之三"), 2),
                netA=_bn(s("AI 淨效果（", 0), 2), netC=_bn(s("AI 淨效果（", 2), 2), infp=_pc(s("AI 淨效果之三") / s("美元營收"), 2),
                hc0=f"{s('AI 前有效人力'):.0f}", hc1=f"{s('AI 後所需交付人力'):.0f}", cagr=_pc((usd("K") / usd("F")) ** .2 - 1), rev27=f"{_v(K, 'PL', '營收', 'F'):,.0f}", g27=_pc(_v(K, "PL", "營收年增率", "F")), gu27=_sg(usd("F") / usd("E") - 1, 1),
                om27=_pc(_v(K, "PL", "營業利益率", "F")), om32=_pc(_v(K, "PL", "營業利益率", "K")), mimp=_pc(_v(K, "RevDCF", "現價隱含的 FY2032 營業利益率", "B")), wacc=_pc(_v(K, "Val", "WACC", "B")),
                cm=f"{b:.2f}", cml=f"{lo:.2f}", cmh=f"{hi:.2f}", ownm=f"{ownm:.2f}", own=_case(K, "cm_adj:own_rel"), own_cmp=_sg(_comp_up(K, ownm)), m8=_case(K, "cm_adj:med8q"), m8cs=_case(K, "combo:med8q+cs_lo"), geo=_case(K, "cm_adj:geo"), psg=_case(K, "cm_adj:psg_only"),
                be_dn=f"{_cm_at(K, -.25):.2f}", be_up=f"{_cm_at(K, .25):.2f}", cs_lo=_case(K, "cs", "低"), hg_lo=_case(K, "hg", "低"), mhp=f"{_in(K, 'mhp_rev')[1]:,.0f}", mhpm=_pc(_in(K, "mhp_m")[1]), mhpc=_case(K, "mhp_comp", "高"))


def _t(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='TCS',
    title='TCS 塔塔顧問服務',
    code='TCS',
    tk='TCS',
    un='盧比',
    mu="千萬盧比（crore）",
    gaap="印度會計準則 Ind AS",
    fy="會計年度到 3 月底（FY2027＝2026 年 4 月至 2027 年 3 月）。",
    lede=_t("模型假設 AI 新專案補不回定價侵蝕，不計併購的美元營收幾乎不成長。現金流折現 {up_dcf}、同業比較 {up_cmp}，合為{rate}，離放空的分界不遠；同業比較靠的是 TCS 對同業的溢價，溢價一旦收斂，評等就會往下。"),
    thesis=_t("TCS 按投入的人力收費，交付人力多數在印度離岸中心。AI 讓每個專案需要的工時變少，客戶會要求降價；年化 AI 營收已有 31 億美元（公司公告），但其中包含既有工作的轉型。模型情境 B 到 FY2032，新專案增加 {new} 十億美元、定價侵蝕減少 {ero} 十億美元，淨效果 {net} 十億美元；所需交付人力由沒有 AI 時的約 {hc0} 千人降到約 {hc1} 千人。不計併購的美元營收 FY2027 到 FY2032 每年只成長約 {cagr}，盧比營收的成長多半來自盧比貶值與收購德國 MHP。"
              "市場給它的 P/S 是同業中位數的 {ownm} 倍（推論：投資人仍為高利益率與高股利付溢價）。我們與市場的差別在折現率與成長：以盧比 {wacc} 折現、美元成長近乎零，現金流折現 {up_dcf}；要讓它等於現價，FY2032 營業利益率得到 {mimp}，這是把所有差距都放進利益率的算術結果，不代表市場真的這樣預期。同業比較用 TCS 近五年溢價的中位 {cm} 倍，得出 {up_cmp}；溢價停在模型現價日的水準時為 {own_cmp}，加權目標價 {own}。兩法加權目標價 {tp} 盧比，上檔 {up}，{rate}。"),
    core="AI 讓每個專案需要的人力變少後，年化 AI 營收與資料中心等新業務能否補回按人力計價的營收？",
    rate_note=_t("最弱的輸入是 TCS 對同業的溢價，模型用自家五年中位 {cm} 倍（Derived）；低於約 {be_dn} 倍就降為放空，五年最低是 {cml} 倍。改用近 8 季中位為 {m8}；若 AI 省下的人力成本又只有三成留在公司（模型假設六成），則為 {m8cs}。所以{rate}風險偏下。現金流折現 {up_dcf}、同業比較 {up_cmp}。{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_t("情境 B FY2027E 營收 {rev27} 千萬盧比、年增 {g27}（美元 {gu27}），營業利益率 {om27}（上半年實績 24.0%）。FY2028 起計入 MHP 年營收 {mhp} 百萬美元（媒體引述），利益率以買價反推為 {mhpm} [Assumed]，合併利益率降到約 {om32}。"),
    evid="第二季財報（2026-10-08，公司公告）：美元營收年增 2.4%（固定匯率 2.8%），年化 AI 營收 31 億美元（含既有工作轉型）；員工 598,056 人，比 3 月底回升 2.3%，FY2026 全年減少 3.9%。需求沒有立即崩落，與模型慢慢侵蝕的假設相符。",
    risk=_t("侵蝕快於模型：保守情境 FY2032 AI 淨效果 {netC} 十億美元，上檔 {upC}；人力每年減 1% 時 {hg_lo}。收購 MHP 到 2026-12-24 查無交割公告。盧比若轉強，盧比營收成長會低於模型。"),
    watch="太樂觀的證據：固定匯率營收年增跌破 0、營業利益率跌破 23%，或季度新簽合約跌破 80 億美元（第二季 96 億）。太保守的證據：固定匯率營收連續兩季年增超過 5% 而員工數沒有同步增加。下一次：第三季財報（2027-01）。",
    scen_note=_t("三情境差在自動化比例、價格保留率與新專案占比；FY2032 AI 淨效果 A／B／C 為 {netA}／{net}／{netC} 十億美元。"),
    pend=["收購 MHP 是與 Porsche 五年 14 億美元合作的一部分，公告預期三到四個月內交割（Entrepreneur India、The Next Web）。這筆合作有多少是新增營收未揭露，沒有計入模型；平均每年約 2.8 億美元，不到營收 1%。",
          "公司不揭露利用率、計費工時、時薪與價量拆分；時薪由美元營收與員工數反推（Derived），自動化比例、價格保留率、新專案占比為 Assumed。",
          "印度無風險利率只有單一來源（Trading Economics 10 年期，Interested-party）；β 原始值 0.81 取 TopStockResearch 對 NIFTY50 的 4 年月報酬值，其他資料商 0.65–1.06 且多未揭露基準指數（Analogy，區間 0.5–1.1）。",
          _t("相對倍數其他取法：前一版把 P/S 與 P/S÷成長兩個讀數平均，得出 {geo}；只用後者為 {psg}。TCS 未來一年美元成長低於 2%，歷史成長又含盧比貶值，兩者都不採用。"),
          _t("同業比較沒有計入 MHP 營收，因為買價只有營收的 0.43 倍；若照 TCS 的倍數計入，加權目標價為 {mhpc}。"),
          "資料中心事業 HyperVault 視為價值中性，報酬低於資金成本會拖累現金流（對照案列在敏感度）。",
          "終值照規格以盧比口徑永續成長率（含盧比貶值）計再投資率；美元口徑再投資率的對照案列在敏感度。"],
)
