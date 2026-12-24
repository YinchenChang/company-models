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
    ownm = _m_of(K, "cm_adj:own_rel")   # 模型現價日的溢價
    return dict(K.V, net=_bn(s("AI 淨效果（")), new=_bn(s("AI 淨效果之二")), ero=_bn(s("AI 淨效果之一")), inf=_bn(s("AI 淨效果之三"), 2),
                netA=_bn(s("AI 淨效果（", 0)), netC=_bn(s("AI 淨效果（", 2)), infp=_pc(s("AI 淨效果之三") / s("合併營收"), 2),
                rev27=f"{_v(K, 'PL', '營收', 'F'):,.0f}", g27=_pc(_v(K, "PL", "營收年增率", "F")), g28=_pc(_v(K, "PL", "營收年增率", "G")), om27=_pc(_v(K, "PL", "營業利益率", "F")), om32=_pc(_v(K, "PL", "營業利益率", "K")), eps27=f"{_v(K, 'PL', 'EPS', 'F'):.2f}",
                glo=f"{_v(K, 'Recon', '營收（US$M）', 'C') / 1000:.1f}", ghi=f"{_v(K, 'Recon', '營收（US$M）', 'D') / 1000:.1f}",
                mimp=_pc(_v(K, "RevDCF", "現價隱含的 FY2032 營業利益率", "B")), cm=f"{b:.2f}", cml=f"{lo:.2f}", cmh=f"{hi:.2f}", ownm=f"{ownm:.2f}", own=_case(K, "cm_adj:own_rel"), own_cmp=_sg(_comp_up(K, ownm)),
                m8=_case(K, "cm_adj:med8q"), lo_c=_case(K, "cm_adj", "低"), be_dn=f"{_cm_at(K, -.25):.2f}", be_up=f"{_cm_at(K, .25):.2f}", cs_lo=_case(K, "cs", "低"), fx=_pc(abs(_in(K, "fx27")[1]), 0))


def _t(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Accenture',
    title='Accenture 埃森哲',
    code='ACN',
    tk='ACN',
    un='美元',
    mu="百萬美元",
    gaap="美國 GAAP",
    fy="會計年度到 8 月底（FY2027＝2026 年 9 月至 2027 年 8 月）。",
    lede=_t("模型假設 AI 讓按人力計價的專案變便宜，新專案只補回大部分，營收維持低個位數成長。現金流折現 {up_dcf}、同業比較 {up_cmp}，兩者相抵為{rate}；同業比較較高，前提是股價對同業的溢價回到五年中位。"),
    thesis=_t("Accenture 按投入的人力收費。AI 讓同一個專案需要的工時變少，客戶會要求分享省下的成本，這是定價侵蝕；AI 導入專案則帶來新營收。模型情境 B 到 FY2032，新專案增加 {new} 十億美元、定價侵蝕減少 {ero} 十億美元，淨效果 {net} 十億美元，所以營收仍每年成長約 {g28}，只是比沒有 AI 時慢。營業利益率由 FY2027 的 {om27} 升到 FY2032 的 {om32}，來自費用率逐年小幅下降，以及自動化省下的人力成本有六成留在公司 [Assumed]。"
              "市場給它的 P/S 是同業中位數的 {ownm} 倍，低於自己近五年的中位 {cm} 倍（推論：投資人已把 AI 侵蝕算進溢價）。我們與市場的差別在這裡：同業比較假設溢價回到 {cm} 倍，得出 {up_cmp}；溢價停在現況時，同業比較只有 {own_cmp}，加權目標價 {own}。現金流折現 {up_dcf}，因為現價需要 FY2032 營業利益率到 {mimp}（其他假設不變的算術結果），高於模型。兩法加權目標價 {tp} 美元，上檔 {up}，{rate}。"),
    core="AI 讓每個專案需要的人力變少後，新專案能否補回按人力計價的營收？",
    rate_note=_t("最弱的輸入是股價對同業的溢價，模型用自家五年中位 {cm} 倍（Derived）。溢價低於約 {be_dn} 倍才降為放空、高於約 {be_up} 倍才升為買進，都在五年範圍 {cml}～{cmh} 倍之外。現金流折現（{up_dcf}）看成長，同業比較（{up_cmp}）看溢價回升，方向相反，{rate}是互相抵銷的結果。{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_t("情境 B FY2027E 營收 {rev27} 百萬美元、年增 {g27}，在公司指引換成美元的 {glo}～{ghi} 十億美元之內（當地幣 +3%～6%、匯率約 −{fx}）；營業利益率 {om27}、每股盈餘 {eps27} 美元也在指引內。推論成本只占營收 {infp}，AI 影響的是定價與人力。"),
    evid="FY2027 Q1 財報（2026-12-17，公司公告）：員工 815 千人、季增約 1 千人，book-to-bill 1.1，Managed Services 簽約年減 4%，10-Q 稱定價相對穩定。數字還看不到營收被 AI 明顯侵蝕。",
    risk=_t("侵蝕快於模型：保守情境 FY2032 AI 淨效果 {netC} 十億美元，上檔 {upC}；自動化省下的成本若只留三成，目標價 {cs_lo}。指引的成長約 2.5 個百分點來自併購，長期債務一年由 5.1 增到 10.1 十億美元。"),
    watch="太樂觀的證據：book-to-bill 跌破 1.0、10-Q 再出現「許多領域降價」，或員工數與營收同步下降。太保守的證據：每員工營收年增連續兩季高於 3%（歷史約 2%）。下一次：FY2027 Q2 財報（2027-03）。",
    scen_note=_t("三情境差在自動化比例、價格保留率與新專案占比；FY2032 AI 淨效果 A／B／C 為 {netA}／{net}／{netC} 十億美元。"),
    pend=["公司不揭露計費工時、時薪與價量拆分；時薪由營收與員工數反推（Derived），自動化比例、價格保留率、新專案占比為 Assumed。",
          "無風險利率日期 2026-12-02 逾期；EV/EBIT 對照列的同業倍數為 2026-10 報價，不進目標價。",
          "2026-12 美洲區負責人離任，公司說明為違反內部規範，與營運及財務無關（8-K，2026-12-06），模型未調整。",
          "推論成本以 Tokenomics 任務類比，token 價格路徑待登錄。",
          _t("相對倍數其他取法：近 8 季中位得出 {m8}，五年最低得出 {lo_c}。")],
)
