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


NET, ERO, NEW, INF = "AI 淨效果（", "AI 淨效果之一", "AI 淨效果之二", "AI 淨效果之三"


def _bn(v, n=1):
    return ("−" if v < 0 else "") + f"{abs(v) / 1000:.{n}f}"


def _pc(v, n=1):
    return f"{v * 100:.{n}f}%"


def _case(K, key, side=None):   # 「加權目標價 X（上檔 Y，評等）」
    t = _sc(K, key, side)["tp"]
    return f"{K.F(t)} 美元（{_sg(K.U(t))}，{K.rating(K.U(t))}）"


def _cm_at(K, u):   # 加權上檔（對最新收盤）等於 u 時的相對倍數；同業比較對相對倍數為線性，權重一半
    b = _in(K, "cm_adj")[1]
    dcf, cmp_ = _v(K, "Val", "DCF 目標價（情境加權", "B"), _v(K, "Val", "Comparable 目標價（P/S 主腿", "B")
    return (2 * (1 + u) * K.px2 - dcf) / cmp_ * b


def _x(K):
    lo, b, hi = _in(K, "cm_adj")
    s = lambda p, n=1: _v(K, "Seg", p, "L", n)
    dn, up_ = _cm_at(K, -.25), _cm_at(K, .25)
    n8 = _v(K, "Val", "改用近 8 季中位", "B")
    side = (f"同業比較用的相對倍數要到約 {up_:.2f} 倍才升為買進，近五年最高是 {hi:.2f} 倍；" if K.rating(K.U(K.tp)) == "中立" else "") + (f"降為放空要到約 {dn:.2f} 倍，近五年最低是 {lo:.2f} 倍" if dn > 0 else "單靠相對倍數不會降為放空")
    return dict(K.V, net=_bn(s(NET)), new=_bn(s(NEW)), ero=_bn(s(ERO)), inf=_bn(s(INF), 2), netA=_bn(s(NET, 0)), netC=_bn(s(NET, 2)),
                om27=_pc(_v(K, "PL", "營業利益率", "G")), om32=_pc(_v(K, "PL", "營業利益率", "L")), mimp=_pc(_v(K, "RevDCF", "現價隱含的 FY2032 營業利益率", "B")),
                rev26=f"{_v(K, 'PL', '營收', 'F') / 1000:.2f}", g26=_pc(_v(K, "PL", "營收年增率", "F")), g27=_pc(_v(K, "PL", "營收年增率", "G")), g32=_pc(_v(K, "PL", "營收年增率", "L")),
                cm=f"{b:.2f}", cm8=f"{n8:.2f}", now=f"{_v(K, 'Val', '現行 P/S ÷ 同業中位 P/S', 'B'):.2f}", m8=_case(K, "cm_adj:med8q"), m8cs=_case(K, "cm_adj:med8q+cs"), one=_pc(K.U(_v(K, "Val", "與同業同倍數（1.00）", "C")), 0), oner=K.rating(K.U(_v(K, "Val", "與同業同倍數（1.00）", "C"))), onetp=K.F(_v(K, "Val", "與同業同倍數（1.00）", "C")),
                flip=side, cs_hi=_case(K, "cs", "高"), cs_lo=_case(K, "cs", "低"), c0_hi=_case(K, "c0_dr", "高"), ill=_case(K, "acq_ill", "高"), oh0=f"{_v(K, 'Val', '近 20 季同業中位 P/S', 'B'):.1f}", oh1=f"{_v(K, 'Val', '近 20 季同業中位 P/S', 'C'):.1f}")


def _t(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Cognizant',
    title='Cognizant 高知特',
    code='CTSH',
    tk='CTSH',
    un='美元',
    mu="百萬美元",
    gaap="美國 GAAP（公司另列調整後口徑）",
    lede=_t("模型假設 AI 讓營收成長放緩到低個位數，但省下的人力大半留在公司，利益率仍緩步上升。現金流折現 {up_dcf}、同業比較 {up_cmp}，兩個方法方向相反，平均後是{rate}。"),
    thesis=_t("Cognizant 按投入的人力收費。AI 讓每個專案需要的工時變少，客戶會要求降價；模型情境 B 到 FY2032，定價侵蝕減少營收 {ero} 十億美元，新專案增加 {new} 十億美元，淨效果 {net} 十億美元，營收年增由 FY2026 的 {g26} 降到約 {g32}。"
              "利益率反而上升，由 FY2027 的 {om27} 到 FY2032 的 {om32}，因為模型假設自動化省下的人力成本有六成留在公司 [Assumed]，管理費用率也續降。所以這不是「被 AI 侵蝕而獲利下滑」的論點。"
              "市場現價反映的利益率較低，約 {mimp}（把所有差距都放進利益率的算術結果），現金流折現因此 {up_dcf}。同業比較 {up_cmp}，因為模型讓股價對同業的折價由現行 {now} 倍回到近五年中位 {cm} 倍。兩法加權目標價 {tp} 美元，上檔 {up}，{rate}。"),
    core="AI 讓每個專案需要的人力變少後，省下的成本會留在公司，還是讓給客戶？",
    rate_note=_t("最弱的輸入是對同業的相對倍數 {cm} 倍（公司自家近五年中位，Derived）。早期同業中位 P/S 達 {oh0} 倍，現在只有 {oh1} 倍，當時的折價未必還適用；改用近兩年中位 {cm8} 倍，目標價是 {m8}。{flip}。兩個方法方向相反，{rate}是平均出來的。"),
    why=_t("FY2026E 營收年增 {g26}（九個月實績加第四季指引中點），FY2027E {g27}。營業成本率每年升 0.1 個百分點（假設，是為了讓利益率升速接近實績而配的值）、管理費用率每年降 0.3 個百分點，利益率每年約升 0.3 個百分點，與近三年實績的速度相近。"),
    evid="2026 Q3 財報（2026-10-29，公司公告）：營收年增 4.6%，調整後營業利益率 16.3%。新簽合約單季年減 7%，但最近十二個月仍年增 4%，約為營收的 1.3 倍。",
    risk=_t("省下的人力成本只留三成時，{cs_lo}；營業成本率每年升 0.5 個百分點時，{c0_hi}。兩個主要分部約占營收 53%，Q3 都小幅負成長，成長靠 Financial Services 與併購。"),
    watch="太樂觀的證據：最近十二個月新簽合約低於營收，或調整後營業利益率跌破 15.5%。太保守的證據：營業利益率連續兩季高於 16.5%。下一次：第四季財報與 2027 年指引（約 2027-02）。",
    pend=[_t("收購 illumifin（長照險行政，約 2,900 人）已於 2026-12-02 完成，公司沒有揭露金額與營收。模型假設買價等於所得價值；若付 5 億美元而沒有帶進任何價值，目標價為 {ill}。等 10-K 公布併購現金後補實數。"),
          _t("相對倍數兩種結果並列：近五年中位（本版）{tp} 美元、{rate}；近兩年中位 {m8}；近兩年中位再加上省下成本留住八成，{m8cs}。與同業同倍數時 {onetp} 美元（上檔 {one}，{oner}）。沒有直接改用近兩年，是因為軟體線各檔用同一條規則。"),
          "利用率、計費工時、時薪、價量拆分與 AI 營收未揭露；自動化比例、價格保留率、新專案占比、成本節省留存比例為 Assumed。",
          "DyFlex 收購（預計 2027 Q1 交割）、India 上市評估與 2026-12-08 開庭的訴訟未入模型。",
          "成長調整後的相對倍數有效點不足 12，只用 P/S 讀數；無風險利率是 2026-12-02 的值，已逾期。"],
)
