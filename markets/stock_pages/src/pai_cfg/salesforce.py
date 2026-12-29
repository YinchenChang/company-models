# Salesforce 閱讀頁設定（v2.1 起對應模型 v0.6）。文字中的模型數字一律以 K.s.N 讀 software_ai/salesforce/dist 成品的儲存格；
# 公司公告數字標明出處與標記；上檔與評等一律用最新收盤重算。


def _row(K, sh, prefix, nth=0):
    if sh == "In":
        return next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    return K.s.find(sh, prefix, nth)


def _v(K, sh, prefix, col, nth=0, fig="命題"):
    r = _row(K, sh, prefix, nth)
    return K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")


def _m(K, sh, prefix, col, nth=0, d=0, pct=False, k=1.0):
    v = _v(K, sh, prefix, col, nth) * k
    return (f"{v * 100:.{d}f}%" if pct else f"{v:,.{d}f}").replace("-", "−")


def _show(K, v):
    u = v / K.px2 - 1
    return f"{v:,.0f} 美元（{u * 100:+.1f}%，{K.rating(u)}）".replace("-", "−")


def _alt(K, pre):
    return _v(K, "Val", "方法對照：" + pre, "C", fig="重點觀察")


def _need(K, edge):
    """加權目標價到評等界線 edge 所需的相對倍數係數（同業法與係數成正比）。"""
    dcf, cmp_ = _v(K, "Val", "DCF 目標價（情境加權", "B"), _v(K, "Val", "Comparable 目標價（", "B")
    m = _v(K, "In", "cm_adj", "E")
    return K.s.calc("重點觀察", f"評等界線 {edge:+.0%} 所需的相對倍數係數", (2 * K.px2 * (1 + edge) - dcf) / (cmp_ / m),
                    "（2 × 最新收盤 ×（1＋界線）− 現金流折現）÷（同業比較 ÷ 係數）")


B = 1   # Seg 頁情境 B 為第二個區塊


def _thesis(K):
    return ("Salesforce 賣前台客戶管理軟體，按席位收費。AI 代理會取代一部分客服與業務席位，公司則用按任務計價的 Agentforce 補回來。"
            f"模型的基準情境裡，這兩件事大致抵銷：FY2032 代理營收 {_m(K, 'Seg', 'AI 淨效果之二', 'K', B, 1, k=1e-3)} 十億美元，席位流失 {_m(K, 'Seg', 'AI 淨效果之一', 'K', B, 1, k=1e-3)}，"
            f"推論成本 {_m(K, 'Seg', 'AI 淨效果之三', 'K', B, 1, k=1e-3)}，淨效果 {_m(K, 'Seg', 'AI 淨效果（增量', 'K', B, 1, k=1e-3)}；席位與代理的拆分公司沒有揭露 [Assumed]。"
            f"所以營收靠其餘席位、漲價與資料產品成長：FY2027 年增 {_m(K, 'PL', '營收年增率', 'F', 0, 1, True)}（含 2025-11 併入的 Informatica），FY2028 降到 {_m(K, 'PL', '營收年增率', 'G', 0, 1, True)}，FY2032 {_m(K, 'PL', '營收年增率', 'K', 0, 1, True)}。"
            f"營業利益率由 FY2027 的 {_m(K, 'PL', '營業利益率', 'F', 0, 1, True)}（公司指引）升到 FY2032 的 {_m(K, 'PL', '營業利益率', 'K', 0, 1, True)}，只因收購攤銷逐年減少，費用率沒有改善。"
            f"市場價格要成立，FY2032 營業利益率得到 {_m(K, 'RevDCF', '現價隱含的 FY2032 營業利益率', 'B', 0, 1, True)}（推論：市場預期費用率會再下降）；我們沒有這樣假設，因為公司沒有給 FY2028 以後的利益率目標。"
            f"現金流折現得 {K.V['dcf']} 美元、同業比較得 {K.V['cmp']} 美元，兩法各半的目標價是 {K.V['tp']} 美元（{K.V['up']}），{K.rate}。")


def _rate_note(K):
    base, ev, lo = _alt(K, "基準（市值口徑"), _alt(K, "企業價值口徑"), _alt(K, "係數用近 20 季最低")
    both = K.s.calc("重點觀察", "係數取最低且扣淨負債的加權目標價", ev + lo - base, "企業價值口徑＋係數最低 − 基準（兩項影響可相加）")
    return (f"最弱的輸入是同業法的相對倍數係數 {_m(K, 'In', 'cm_adj', 'E', d=2)}，由歷史倍數推得，不是公司數據。"
            f"低到 {_need(K, -0.25):.2f} 才放空、高到 {_need(K, 0.25):.2f} 才買進，都在近 20 季 {_m(K, 'In', 'rm_min', 'E', d=2)}–{_m(K, 'In', 'rm_max', 'E', d=2)} 之外。"
            f"本版同業法用市值倍數，目標價 {_show(K, base)}；改用企業價值倍數並扣淨負債 {_m(K, 'Val', '淨現金（評價日', 'B', d=1, k=-1e-3)} 十億美元，是 {_show(K, ev)}。"
            f"再把係數取歷史最低，是 {_show(K, both)}。"
            f"用自由現金流倍數看比較樂觀，主因是它沒有扣股票薪酬；同業現金流是 10 到 11 月的資料，所以不進目標價。若以它取代同業法，加權目標價是 {_show(K, _fcf(K)[2])}。").format(**K.V)


def _fcf(K):
    """自由現金流倍數對照（情境 B，不進目標價；市值已換成現價日收盤）：同業中位、公司自身現行倍數、同業中位取代同業法時的兩法平均。"""
    a, b = _v(K, "Val", "P／FCF 對照目標價：同業中位", "B", fig="重點觀察"), _v(K, "Val", "P／FCF 對照目標價：自身倍數", "B", fig="重點觀察")
    dcf, w = _v(K, "Val", "DCF 目標價（情境加權", "B"), _v(K, "In", "w_dcf", "E")
    mix = K.s.calc("重點觀察", "同業法改用同業自由現金流倍數時的加權目標價", w * dcf + (1 - w) * a, "DCF 權重 × 現金流折現 ＋（1 − 權重）× 自由現金流倍數目標價")
    return a, b, mix


def _why(K):
    ox = next(x for x in K.s.sens_rows if x["key"] == "opx_dr" and x["side"] == "高")
    hi = K.s.calc("重點觀察", "FY2027 營收對指引上緣", _v(K, "Recon", "營收（US$M）", "B") / _v(K, "Recon", "營收（US$M）", "D") - 1, "Recon!B ÷ D − 1")
    am = [_m(K, "In", k, "E") for k in ("am28", "am31")]
    return (f"FY2027 營收 {_m(K, 'PL', '營收', 'F')} 百萬美元，對公司指引上緣 {hi * 100:+.1f}%。全年利益率採公司指引。"
            f"收購攤銷照 10-Q 攤銷表由 FY2028 的 {am[0]} 降到 FY2031 的 {am[1]} 百萬美元 [Verified]。"
            f"費用率若每年再降 {_m(K, 'In', 'opx_dr', 'F', d=1, k=100)} 個百分點，目標價是 {_show(K, ox['tp'])}。")


C = dict(
    dir="software_ai",
    name='Salesforce',
    title='Salesforce',
    code='CRM',
    tk='CRM',
    un='美元',
    pe_note="（FY2027 的 GAAP 每股盈餘含前三季策略投資利益，屬一次性業外，倍數因此偏低）",
    mu="百萬美元",
    gaap="美國 GAAP（公司另列 non-GAAP 口徑）",
    fy="會計年度到 1 月底（FY2027＝2026 年 2 月至 2027 年 1 月）。",
    lede=lambda K: ("Agentforce 代理營收在模型裡大致只補回席位流失（假設），FY2028 成長降到 " + _m(K, "PL", "營收年增率", "G", 0, 1, True)
                    + "，費用率不再改善。但用自由現金流倍數看比較樂觀：套同業中位倍數是 " + _show(K, _fcf(K)[0]) + "，套自身現行倍數是 " + _show(K, _fcf(K)[1]) + "。").format(**K.V),
    thesis=_thesis,
    core="Agentforce 按任務收的錢，能否大於代理取代人工席位的流失與推論成本？",
    rate_note=_rate_note,
    why=_why,
    evid="Q3 FY27 財報（2026-12-02）：營收 116 億美元、年增 13%，不含 Informatica 約 9%；cRPO 年增 14%；公司指引 FY27 GAAP 營業利益率 20.0%（Interested-party）。",
    risk="公司不揭露席位數與淨留存率。歷史倍數多數取自舉債回購之前。Braze、Cresta 併購未交割，未計入。",
    watch="Q4 FY27 財報（約 2027-02）。往上推翻：FY2028 指引的營業利益率明顯高於 20%，或固定匯率 cRPO 年增高於公司指引約 10%。往下推翻：cRPO 年增低於 10%、席位年增轉負，或每任務推論成本占單價超過模型的 13%。",
    pend=["簽約併購 Cresta（約 27 億美元）未交割，沒有計入；11 月完成的 Listen Labs（19 億美元）已扣現金，但它的營收沒有資料、沒有計入。",
          "Braze 交割後的現金支出與營收；Q3 交割併購的營收貢獻公司未逐案揭露，Q4 增量以 0 假設。",
          "FY2031 之後的收購攤銷，10-Q 只給合計，FY2032 分攤為假設；重組與併購相關費用約 0.9% 營收沒有另外遞減。",
          "每任務 token 為舊口徑推得值，與新口徑 Agentic Work Units 不可比；席位與代理營收的拆分為 Assumed。",
          "共用無風險利率停在 2026-12-02；自由現金流倍數對照已把市值換成最新收盤，現金流仍是資料商 10 到 11 月的近四季值；用當時舊市值算的 318 與 221 美元已失真，不再引用。"],
)
