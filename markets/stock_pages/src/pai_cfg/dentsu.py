# 電通集團（Dentsu Group，4324.T）閱讀頁 v2.1 設定。命題、理由、風險、情境與待判斷寫成函式 f(K)：文字裡的模型數字一律以 K.s.N 從成品活頁簿讀出並登錄來源格（ledger/dentsu.json）。
def _n(K, fig, sh, prefix, col, label, nth=0):
    s = K.s
    return s.N(fig, label, sh, f"{col}{s.find(sh, prefix, nth)}")


def _p(v, d=1):
    return f"{v * 100:.{d}f}%"


def _sens(K, fig, key, side, label):
    s = K.s
    r = next(i for i in sorted(s.idx["Sens"]) if s.idx["Sens"][i].get("F") == key and s.idx["Sens"][i].get("C") == side)
    return s.N(fig, label, "Sens", f"D{r}")


def _beta(K, fig):
    """β 的評等脆弱性：分界 β（Sens 頁割線法）、同業 β 對照案、同業 β＋相對倍數實測讀數組合案。"""
    U = K.U
    bb = _n(K, fig, "Sens", "β（Blume 調整後", "D", "β 評等分界（Blume 後；加權上檔 +50%）")
    br = _n(K, fig, "Sens", "β 原始值（beta_raw）", "D", "β 評等分界（原始值）")
    pe = _sens(K, fig, "beta_raw:peer", "對照", "β 改用四家同業中位的加權目標價（Sens）")
    jt = _sens(K, fig, "joint:beta_peer+cm_read", "組合", "同業 β＋相對倍數實測讀數的加權目標價（Sens）")
    return (f"強力買進主要靠低實測 β（兩來源 Blume 後 0.49）：β（Blume 後）達約 {bb:.2f}（原始 {br:.2f}）時，"
            f"上檔降到強力買進門檻 +50%。改用四家同業中位 β（Blume 後 0.81）為 {K.F(pe)} 日圓（{U(pe) * 100:+.1f}%，{K.rating(U(pe))}）；"
            f"再加相對倍數實測讀數 0.81 為 {K.F(jt)} 日圓（{U(jt) * 100:+.1f}%，{K.rating(U(jt))}）。")


def _net(K, fig, nth):
    return _n(K, fig, "Seg", "AI 淨效果（新服務", "K", "FY2032 AI 淨效果（情境 %s；JPY M）" % "ABC"[nth], nth)


def _thesis(K):
    V = K.V
    om = "調整後營業利益率（分母為 net revenue"
    o26 = _n(K, "命題", "PL", om, "E", "FY2026E 調整後營業利益率（淨營收口徑，情境 B）")
    o28 = _n(K, "命題", "PL", om, "G", "FY2028E 調整後營業利益率（淨營收口徑，情境 B）")
    o32 = _n(K, "命題", "PL", om, "K", "FY2032E 調整後營業利益率（淨營收口徑，情境 B）")
    mi = _n(K, "命題", "RevDCF", "現價隱含的 FY2032 營業利益率", "B", "現價隱含的 FY2032 營業利益率（營收口徑）")
    m32 = _n(K, "命題", "RevDCF", "情境 B FY2032E 營業利益率", "B", "情境 B FY2032E 營業利益率（營收口徑）")
    evm = _n(K, "命題", "Val", "電通現行 EV ÷ FY2026E EBITA", "B", "現行 EV ÷ FY2026E EBITA")
    psr = _n(K, "命題", "Val", "現行 P/S ÷ 同業中位 P/S", "B", "現行 P/S ÷ 同業中位 P/S")
    nB = _net(K, "命題", 1)
    return ("電通位在軟體地圖「廣告代理與行銷服務」次產業，本庫判斷 AI 方向為「侵蝕」，對照評中立的 Omnicom 與方向分歧的 Publicis。"
            "電通的不同在兩點：日本國內市占極高（FY2025 日本占淨營收 42%、分部利益率 24.4%，公司揭露），國際三分部（Americas、EMEA、APAC）長年虧損或減損、正在自行重組（FY2025 商譽減損 3,961 億圓）。"
            f"模型情境 B 的 FY2032 AI 淨效果為 {nB / 1000:,.0f} 十億圓，淨營收口徑調整後營業利益率 FY2026 {_p(o26)} → FY2028 {_p(o28)}（國際重組只取公司目標一半 [Assumed]）→ FY2032 {_p(o32)}。"
            f"市場的定價（推論）：EV／FY2026E EBITA 約 {evm:.1f} 倍、P/S（含非控制權益口徑）為同業中位的 {psr:.2f} 倍，現價隱含 FY2032 營收口徑營業利益率 {_p(mi)}，模型情境 B 為 {_p(m32)}；等於市場假設 AI 侵蝕與客戶流失讓利益率大幅下滑，或營收長期負成長。"
            f"所以現金流折現 {V['up_dcf']}、同業比較 {V['up_cmp']}，兩法加權 {V['up']}，{V['rate']}。" + _beta(K, "命題") + "上檔也承重在永續價值，不全在 AI 命題。")


def _why(K):
    s = K.s
    nr = s.N("理由", "FY2026E 淨營收（情境 B；JPY M）", "PL", f"E{s.find('PL', '情境 B｜淨營收（net revenue）')}")
    o26 = _n(K, "理由", "PL", "調整後營業利益率（分母為 net revenue", "E", "FY2026E 調整後營業利益率（情境 B）")
    gate = _n(K, "理由", "Val", "入不敷出判定用", "B", "收支關卡（情境 B，FY2026–FY2030；JPY M）")
    wacc = _n(K, "理由", "Val", "WACC", "B", "WACC")
    tvs = _n(K, "理由", "Val", "永續價值占 EV 比例", "D", "永續價值占 EV（情境 B）")
    return (f"情境 B FY2026E 淨營收 {nr / 1000:,.0f} 十億圓、調整後營業利益率 {_p(o26)}，貼近公司指引（1,230 十億圓、13% 區間）；"
            f"收支關卡（情境 B）{gate:+,.0f} 百萬圓，通過。WACC {_p(wacc)}、永續價值占 EV {_p(tvs, 0)}，現金流折現遠高於現價。")


def _risk(K):
    b1 = _sens(K, "風險", "beta_raw", "高", "β 取 1.0 的加權目標價（Sens）")
    rl = _sens(K, "風險", "ronic_sp", "低", "RONIC＝WACC−2 點的加權目標價（Sens）")
    cl = _sens(K, "風險", "cs", "低", "cs 取低案的加權目標價（Sens）")
    wl = _sens(K, "風險", "w_dcf", "低", "DCF 權重取 0.3 的加權目標價（Sens）")
    U = K.U
    return (f"β 取 1.0 時加權目標價 {K.F(b1)} 日圓（{U(b1) * 100:+.0f}%，{K.rating(U(b1))}）；"
            f"長期再投資報酬率低 2 點時 {K.F(rl)}（{U(rl) * 100:+.1f}%，{K.rating(U(rl))}）；DCF 權重 0.3 時 {K.F(wl)}（{U(wl) * 100:+.1f}%，{K.rating(U(wl))}）；"
            f"省工比例取低案時 {K.F(cl)}（{U(cl) * 100:+.1f}%，{K.rating(U(cl))}）。未建模：日圓回升、商譽再減損。")


def _scen(K):
    a, b, c = (_net(K, "情境", i) for i in range(3))
    return (f"三情境差在國際的 AI 自動化工時比例、價格保留率、新服務、客戶自製流失與日本 AI 淨效果；FY2032 AI 淨效果 A／B／C 為 {a / 1000:,.0f}／{b / 1000:,.0f}／{c / 1000:,.0f} 十億圓。")


def _rm(K):
    rm = K.s.N("待判斷", "相對倍數 cm_adj（退路值）", "In", f"E{K.s.find('In', 'cm_adj')}")
    lo = K.s.N("待判斷", "相對倍數敏感度低端（序列最小值）", "In", f"D{K.s.find('In', 'cm_adj')}")
    hi = K.s.N("待判斷", "相對倍數敏感度高端（序列最大值）", "In", f"F{K.s.find('In', 'cm_adj')}")
    return (f"相對倍數用規格退路值 {rm:.2f}：relmult_hist 的 PS 有效點 10 < 12（同業三家只有半年資料），電通是季報公司，半年報例外不適用；序列 {lo:.2f}–{hi:.2f}，參考讀數 0.81 只作對照。")


C = dict(
    dir="software_ai",
    name='電通集團',
    title='電通集團（Dentsu Group）',
    code='DENTSU',
    tk='4324',
    un='日圓',
    mu="百萬日圓",
    gaap="IFRS",
    fy="會計年度＝日曆年；季報公司。FY2026 為前三季實際＋第四季估計；資產負債表日 2026-09-30。",
    lede=lambda K: (f"現價隱含 FY2032 營收口徑營業利益率 {_p(_n(K, '導言', 'RevDCF', '現價隱含的 FY2032 營業利益率', 'B', '現價隱含的 FY2032 營業利益率'))}，"
                    f"模型情境 B 在國際重組只取一半目標 [Assumed] 下做到 {_p(_n(K, '導言', 'RevDCF', '情境 B FY2032E 營業利益率', 'B', '情境 B FY2032E 營業利益率'))}；"
                    f"合為{K.V['rate']}。強力買進主要靠低實測 β（0.49），β 達約 {_n(K, '導言', 'Sens', 'β（Blume 調整後', 'D', 'β 評等分界（Blume 後）'):.2f} 就降為買進，改用同業 β（0.81）也是買進。"),
    thesis=_thesis,
    core="日本的有機成長與利益率能否守住、國際三分部的重組能否止血（不出售），以及 AI 侵蝕國際按工時計費收入的速度有多快？",
    rate_note="上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}；樂觀 {upA}、保守 {upC}。{nsens} 項敏感度（含低高兩案與對照、組合案）中 {nfl} 項改變評等，{fl_sum}。",
    why=_why,
    evid="2026 第三季（公司公告經媒體轉載，Interested-party）：有機 −3.7%（日本 −2.4%、Americas −6.5%、EMEA −7.1%），全年有機指引下修到約 −1%，調整後營業利益指引 166.3 十億圓維持；中期計畫：FY2027 無虧損市場、FY2028 利益率目標 16%。",
    risk=_risk,
    watch="日本有機成長是否連續兩季為負；Americas FY2027 有機是否仍低於 −3%；國際利益率與總部費用是否依計畫改善；是否再減損或改為出售。",
    scen_note=_scen,
    pend=["β 只有兩個公開來源（0.35、0.14）且都很低，Blume 後 0.49；四家同業原始 β 中位 0.715（OMC 0.69、PUB 0.64、WPP 0.74、Havas 1.03，Havas 上市未滿 5 年；Blume 後 0.81）只作對照。",
          _rm,
          "各分部人事費、AI 營收金額未揭露；人事費率、自動化比例、價格保留率、新服務、自製流失與日本 AI 淨效果皆為 Assumed。",
          "前三季損益、分部、現金流與 9-30 資產負債表取自公司決算短信原檔；前三季租賃利息未單列，以 FY2025 全年 7,152 百萬日圓的四分之三估計。終值已扣稅後租賃利息。",
          "博報堂 DY（2433.T）不在收盤檔，未列入同業；印度相關或有請求約 90 億圓未入模型。"],
    seg_skip_empty=True,
    seg_note="公司揭露日本、Americas、EMEA、APAC 四個報告分部的淨營收；營收另含營業成本（轉嫁）。FY2024 分部金額未回填，只有合計。",
)
