# Atlassian 閱讀頁 v2.3 設定。模型數字以 K.s.N 讀 software_ai/atlassian/dist 成品的儲存格並登錄來源格；公司公告數字在文字內標來源。
DCF_LAB, CMP_LAB = "DCF 目標價（情境加權）", "Comparable 目標價（"


def _row(K, sh, prefix, nth):
    if sh == "In":
        return next(i for i in sorted(K.s.idx[sh]) if K.s.idx[sh][i].get("A") == prefix)
    ex = [i for i in sorted(K.s.idx[sh]) if K.s.idx[sh][i].get("A") == prefix]   # 列名完全相同者優先（「營收」不可抓到「營收年增率」）
    return ex[nth] if len(ex) > nth else K.s.find(sh, prefix, nth)


def _raw(K, sh, prefix, col, nth=0, fig="命題"):
    r = _row(K, sh, prefix, nth)
    return K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False):
    v = _raw(K, sh, prefix, col, nth, fig)
    return (f"{v * 100:.{d}f}%" if pct else f"{v:,.{d}f}").replace("-", "−")


def _sens(K, key, side, fig="重點觀察"):
    x = next(x for x in K.s.sens_rows if x["key"] == key and x["side"] == side)
    return K.s.N(fig, f"敏感度 {key} {side}", "Sens", f"D{x['r']}")


def _tp(K, v):
    return f"{K.F(v)} {K.V['un']}（{K.rating(K.U(v))}）"


def _edge(K, key, side, bound, fig="重點觀察"):
    """單一輸入要到多少，加權目標價才會到評等分界（bound＝−0.25 或 +0.25）：以 Sens 該案與基準兩點線性換算。"""
    b = _raw(K, "In", key, "E", 0, fig)
    h = _raw(K, "In", key, "D" if side == "低" else "F", 0, fig)
    return b + (h - b) * ((1 + bound) * K.px2 - K.tp) / (_sens(K, key, side, fig) - K.tp)


def _vs(K, lab_):
    """某一方法的目標價和最新收盤相比（換價後自動改字）。"""
    u = K.U(_raw(K, "Val", lab_, "B"))
    return "遠低於現價" if u < -0.25 else "低於現價" if u < -0.05 else "接近現價" if u <= 0.05 else "高於現價" if u <= 0.25 else "遠高於現價"


def _two(K):
    """兩個單法各自的評等。"""
    a, b = _raw(K, "Val", DCF_LAB, "B"), _raw(K, "Val", CMP_LAB, "B")
    return K.rating(K.U(a)), K.rating(K.U(b))


def _lede(K):
    return ("Cloud 還在快速成長，但 Data Center 正在退場，股票薪酬又占營收近兩成。"
            f"把股票薪酬當費用的現金流折現{_vs(K, DCF_LAB)}，照同業營收倍數算則{_vs(K, CMP_LAB)}，兩者平均後的評等是{K.rate}。")


def _thesis(K):
    P = lambda lab_, c, **k: _m(K, "PL", lab_, c, 1, **k)
    T = lambda lab_, c, n=1, **k: _m(K, "Thesis", lab_, c, n, **k)
    ev = _m(K, "RevDCF", "現價所需 EV 為模型的倍數", "B", d=1)
    a, b = _two(K)
    return (f"Cloud 靠席位成長、漲價和客戶從自架版搬遷而增加，自架版 Data Center 則依公告在 2029 年終止。模型基準情境的營收年增由 FY2027 的 {P('營收年增率', 'F', pct=True)} 降到 FY2029 的 {P('營收年增率', 'H', pct=True)}，"
            f"主因是 Data Center 由 {P('Data Center（', 'F')} 減到 {P('Data Center（', 'H')} 百萬美元；AI 讓席位變少的累計損失同期只有 {T('AI 侵蝕：', 'H')} 百萬美元。"
            f"到 FY2032，席位損失 {T('AI 侵蝕：', 'K')} 百萬美元仍大於 AI 額度收入 {T('AI 額度用量營收', 'K')}，但 Cloud 有 {P('Cloud', 'K')}，AI 不是目標價的主要來源。"
            f"利潤被股票薪酬壓住：模型取占營收 {_m(K, 'In', 'sbc_p', 'E', d=1, pct=True)}，是公司 FY2027 指引換算的水準，低於最近四季的 {_m(K, 'In', 'sbc_ltm_r', 'E', d=1, pct=True)}。"
            f"以現金流折現看，現價需要的企業價值是基準情境的 {ev} 倍，所以單看這個方法是{a}，上檔 {K.V['up_dcf']}；"
            f"同業比較給 {_m(K, 'In', 'rel_mult', 'E', d=2)} 倍的相對倍數，上檔 {K.V['up_cmp']}，單看是{b}。兩者各半，加權上檔 {K.V['up']}。")


def _rate_note(K):
    lo, hi = _edge(K, "rel_mult", "低", -0.25), _edge(K, "rel_mult", "高", 0.25)
    a, b = _two(K)
    return (f"最弱的輸入是相對倍數 {_m(K, 'In', 'rel_mult', 'E', d=2, fig='重點觀察')}，由歷史溢價與成長差換算，不是公司數據。"
            f"其他輸入不變，降到約 {lo:.2f} 碰到 −25% 的評等分界，升到約 {hi:.2f} 碰到 +25%；2026 年上半年兩季只有 0.75 和 0.77，所以把握偏低。"
            f"兩法方向相反：只看現金流折現是{a}，只看同業比較是{b}。"
            f"利益率照指引、股票薪酬照第 1 季、相對倍數取 0.95 同時發生時，目標價 {_tp(K, _sens(K, 'm_adj+sbc_p+rel_mult+bad', '低'))}。")


def _why(K):
    P = lambda lab_, c, **k: _m(K, "PL", lab_, c, 1, fig="重點觀察", **k)
    return (f"模型 FY2027 營收 {P('營收', 'F')} 百萬美元，GAAP 營業利益率由 {P('營業利益率（GAAP）', 'F', d=1, pct=True)} 升到 FY2031 的 {P('營業利益率（GAAP）', 'J', d=1, pct=True)}。"
            f"同業比較{_vs(K, CMP_LAB)}，扣掉股票薪酬後的現金流折現{_vs(K, DCF_LAB)}。AI 取代席位全設為零，目標價也只到 {_tp(K, _sens(K, 'repl_all+zero', '高'))}。")


def _risk(K):
    P = lambda lab_, c, **k: _m(K, "PL", lab_, c, 1, fig="風險", **k)
    return (f"模型 FY2027 的 non-GAAP 營業利益率 {P('非 GAAP 營業利益率', 'F', d=1, pct=True)}，高於指引的約 25.5%，依據只有第 1 季實績 32.5% 這一季。"
            f"股票薪酬回到最近四季占比時，目標價 {_tp(K, _sens(K, 'sbc_p', '高', '風險'))}。")


C = dict(
    dir="software_ai",
    name='Atlassian',
    title='Atlassian',
    code='TEAM',
    tk='TEAM',
    un='美元',
    mu="百萬美元",
    gaap="美國 GAAP（公司另列 non-GAAP 口徑）",
    fy="會計年度到 6 月底（FY2027＝2026 年 7 月至 2027 年 6 月）。",
    lede=_lede,
    thesis=_thesis,
    core="Data Center 退場後，Cloud 能否靠搬遷、漲價和 AI 用量維持成長，同時把股票薪酬占比降下來？",
    rate_note=_rate_note,
    why=_why,
    evid="FY2027 第 1 季財報（2026-11-05，公司公告）：營收 1,772 百萬美元、Cloud 年增 30.6%，股票薪酬占營收 20.1%，去年同季 24.5%。FY2027 指引 GAAP 營業利益率約 5%、non-GAAP 約 25.5%，換算股票薪酬約占 18.9%。",
    risk=_risk,
    watch="FY2027 第 2 季財報（約 2027 年 2 月上旬）。若股票薪酬占比降到 19% 以下、non-GAAP 營業利益率守在三成以上，代表我們太保守；若用量計價自 12 月強制執行後 Cloud 明顯減速，或利益率回到 25.5% 附近，代表我們太樂觀。",
    pend=["席位數、按席位計價的占比、精確的淨營收留存率與 Rovo 營收都沒有揭露；席位取代率與 AI 額度營收為 Assumed。",
          "相對倍數的成長比用未來 12 個月年增，同業中四家用賣方共識；monday.com 與 Zoom 沒有讀到未來一年數字，以最近一季年增代替，DocuSign 用本年度公司指引。",
          "同業 7 家沒有開發工具公司，相對倍數的可比性有限。",
          "延伸期股票薪酬收斂到營收 11.5% 只有 2 家同業的類比。"],
)
