# ServiceNow 閱讀頁 v2.1 設定。模型數字以 K.s.N 讀 software_ai/servicenow/dist 成品的儲存格並登錄來源格；公司公告數字在文字內標來源。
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
    return ("訂閱營收年增仍有兩成左右，但併購和 AI 成本讓毛利率下滑，近四季股票薪酬仍占營收約 15%。"
            f"扣掉股票薪酬的現金流折現{_vs(K, DCF_LAB)}，同業比較因為成長較快而{_vs(K, CMP_LAB)}，兩者平均後的評等是{K.rate}。")


def _thesis(K):
    P = lambda lab_, c, **k: _m(K, "PL", lab_, c, 1, **k)
    T = lambda lab_, c, n=1, **k: _m(K, "Thesis", lab_, c, n, **k)
    a, b = _two(K)
    ev = _m(K, "RevDCF", "現價所需 EV 為模型的倍數", "B", d=1)
    return (f"企業把更多流程放上同一個平台，訂閱仍是成長主力；模型基準情境的營收由 FY2026 的 {P('營收', 'F')} 百萬美元增到 FY2030 的 {P('營收', 'J')}，年增由 {P('營收年增率', 'F', pct=True)} 降到 {P('營收年增率', 'J', pct=True)}。"
            f"壓住利潤的是股票薪酬與併購：從 FY2024 到最近四季，每多 1 元營收，股票薪酬就增加 {_m(K, 'In', 'sbc_inc', 'E', d=2)} 元，非 GAAP 營業利益只多 {_m(K, 'In', 'inc_m', 'E', d=2)} 元，所以 GAAP 營業利益率到 FY2030 也只有 {P('營業利益率（GAAP）', 'J', d=1, pct=True)}。"
            f"AI 的影響到 FY2032 是席位損失 {T('AI 侵蝕：', 'L')} 百萬美元對 AI 用量營收 {T('AI 用量營收', 'L')}，和同年營收 {P('營收', 'L')} 相比不大，不是目標價的主要來源。"
            f"以現金流折現看，現價需要的企業價值是基準情境的 {ev} 倍，等於要利潤率擴張得比模型多；單看這個方法是{a}，上檔 {K.V['up_dcf']}。"
            f"同業比較則因未來一年成長 {_m(K, 'In', 'g_cy_co', 'E', pct=True)}、同業中位約 {_m(K, 'In', 'g_cy_peer', 'E', pct=True)}，給 {_m(K, 'In', 'rel_mult', 'E', d=2)} 倍的相對倍數，上檔 {K.V['up_cmp']}，單看是{b}。兩者各半，加權上檔 {K.V['up']}。")


def _rate_note(K):
    lo, hi = _edge(K, "rel_mult", "低", -0.25), _edge(K, "rel_mult", "高", 0.25)
    a, b = _two(K)
    R = lambda k: _m(K, "In", k, "E", d=2, fig="重點觀察")
    mn, mx = _raw(K, "In", "rm_min", "E", 0, "重點觀察"), _raw(K, "In", "rm_max", "E", 0, "重點觀察")
    out = "都在" if lo < mn and hi > mx else "其中一個已經落在" if (lo < mn) != (hi > mx) else "兩個都落在"
    tail = "之外" if out == "都在" else "之內"
    return (f"最弱的輸入是相對倍數 {R('rel_mult')}，由歷史溢價與成長差換算。"
            f"降到約 {lo:.2f} 才變放空，升到約 {hi:.2f} 才變買進，{out}近 20 季的 {R('rm_min')} 到 {R('rm_max')} {tail}。只用 P/S 溢價 {R('rm_ps')}、不看成長差，目標價 {_tp(K, _sens(K, 'rel_mult+ps_only', '低'))}。"
            + ("但兩法方向相反，把握仍低：" if a != b else "兩法看法相同：") + f"只看現金流折現是{a}，只看同業比較是{b}。"
            f"相對倍數、增量利益率與 FY2027 成長同時取低時，目標價 {_tp(K, _sens(K, 'rel_mult+inc_m+g_up_27+bad', '低'))}。")


def _why(K):
    P = lambda lab_, c, **k: _m(K, "PL", lab_, c, 1, fig="重點觀察", **k)
    return (f"成長比同業快，同業比較{_vs(K, CMP_LAB)}；股票薪酬當成費用後，GAAP 營業利益率由 FY2026 的 {P('營業利益率（GAAP）', 'F', d=1, pct=True)} 到 FY2030 只升到 {P('營業利益率（GAAP）', 'J', d=1, pct=True)}，現金流折現{_vs(K, DCF_LAB)}。"
            f"AI 取代席位不是關鍵：全設為零也只到 {_tp(K, _sens(K, 'repl_all+zero', '高'))}。")


def _risk(K):
    return (f"股票薪酬的增加含併購留任獎酬，併購消化後若回到 FY2023 到 FY2025 的步調，目標價 {_tp(K, _sens(K, 'sbc_inc', '低', '風險'))}；占比若一直不降，目標價  {_tp(K, _sens(K, 'sbc_inc+flat', '低', '風險'))}。"
            f"往下的風險是席位侵蝕看不到：席位數與淨留存率沒有揭露，只有續約率 98% 可參考。")


C = dict(
    dir="software_ai",
    name='ServiceNow',
    title='ServiceNow',
    code='NOW',
    tk='NOW',
    un='美元',
    mu="百萬美元",
    gaap="美國 GAAP（公司另列 non-GAAP 口徑）",
    lede=_lede,
    thesis=_thesis,
    core="併購消化之後，股票薪酬占營收能不能下降，讓營收成長變成股東拿得到的現金？",
    rate_note=_rate_note,
    why=_why,
    evid="2026 年第 3 季財報（2026-10-28，公司公告）：營收 4,106 百萬美元，未來 12 個月合約年增 20.5%，訂閱毛利率 74%，去年同期 80%。第 4 季訂閱營收指引 4,245 至 4,255 百萬美元，模型取中點；FY2026 non-GAAP 營業利益率指引 31.5%。",
    risk=_risk,
    watch="2026 年第 4 季財報與 FY2027 指引（約 2027 年 1 月下旬）。若股票薪酬占營收降到 14% 以下、FY2027 non-GAAP 營業利益率指引高於 32.5%，代表我們太保守；若扣掉併購的訂閱成長低於 15%，或續約率跌破 98%，代表我們太樂觀。",
    pend=["FY2026 AI 用量營收起點 250 百萬美元，區間 100 至 600，為 Assumed；每個任務的 token 數公司沒有揭露，以 Tokenomics 類比。",
          "Armis、Moveworks、Veza 的營收貢獻沒有揭露，相對倍數的成長比可能偏高。",
          "同業未來 12 個月年增取自賣方共識，與 Workday、SAP 兩頁同一張表；各家更新日在 2026-11 到 12 月之間，不是同一天。",
          lambda K: f"FY2032 股票薪酬占營收約 {_raw(K, 'PL', '股票薪酬', 'L', 1, '資料狀態') / _raw(K, 'PL', '營收', 'L', 1, '資料狀態') * 100:.0f}%，本版沒有另設收斂的延伸期。"],
)
