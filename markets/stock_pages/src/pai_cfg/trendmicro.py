# 趨勢科技閱讀頁 v2.1 設定。模型數字以 K.s.N 讀 software_ai/trendmicro/dist 成品的儲存格並登錄來源格；公司公告數字在文字內標來源。
DCF_LAB, CMP_LAB = "DCF 目標價（情境加權）", "Comparable 目標價（情境加權）"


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
    return ("新平台 Vision One 的雲端訂閱（SaaS）成長快，但公司整體訂閱年化營收只增 6%，其餘業務合計在縮。AI 推論成本又壓低今年利潤。"
            f"模型已假設利潤率明年回升，加權目標價{_vs(K, '加權目標價（DCF')}，評等是{K.rate}。")


def _thesis(K):
    P = lambda lab_, c, n=1, **k: _m(K, "PL", lab_, c, n, **k)
    d = _raw(K, "RevDCF", "現價隱含 FY2028", "B") - _raw(K, "RevDCF", "模型情境 B FY2028", "B")
    gap = "兩者很接近，我們和市場的看法差不多" if abs(d) < 0.02 else "市場比我們樂觀" if d > 0 else "市場比我們保守"
    return (f"客戶把端點、雲端和 AI 代理的防護集中到 Vision One，其中雲端訂閱（SaaS）的年化營收年增 46%；但公司總訂閱年化營收 17.6 億美元只增 6%，相減後其餘業務合計年減約 6%。其餘業務裡有年增 15% 的 Sovereign 產品線與年增 25% 的服務，也有在縮的舊產品，所以「新平台取代自家舊產品」是推論。模型照這個比例推，基準情境的 Vision One 營收由 FY2026 的 {P('Vision One 營收', 'F')} 增到 FY2030 的 {P('Vision One 營收', 'J')} 十億日圓，合併營收只由 {P('合併營收', 'F')} 增到 {P('合併營收', 'J')}。"
            f"AI 帶來的新增營收，大致被單價下滑和推論成本抵掉：FY2030 AI 淨效果在樂觀、基準、保守情境是 {P('AI 淨效果（增量', 'J', 0, d=1)}、{P('AI 淨效果（增量', 'J', 1, d=1)}、{P('AI 淨效果（增量', 'J', 2, d=1)} 十億日圓。"
            f"現價隱含 FY2028 到 FY2032 的營業利益率約 {_m(K, 'RevDCF', '現價隱含 FY2028', 'B', d=1, pct=True)}，模型是 {_m(K, 'RevDCF', '模型情境 B FY2028', 'B', d=1, pct=True)}，{gap}。"
            f"所以現金流折現上檔 {K.V['up_dcf']}；同業比較給同業中位數 {_m(K, 'In', 'cm_adj', 'E', d=2)} 倍的營收倍數，上檔 {K.V['up_cmp']}；加權上檔 {K.V['up']}。")


def _rate_note(K):
    fb = lambda c: _m(K, "In", "fade_b", c, d=2, fig="重點觀察")
    return (f"最弱的輸入是 Vision One 成長的減速速度，這是假設：模型讓非 AI 成長每年只保留前一年的 {fb('E')}，提高到 {fb('F')} 時目標價就是 {_tp(K, _sens(K, 'fade_b', '高'))}。"
            f"往下最敏感的是推論成本：token 市價取高且降價變慢，目標價 {_tp(K, _sens(K, 'ptok、defl', '高'))}。營業費用每年只增 3% 也是假設，每年多 2 點是 {_tp(K, _sens(K, 'opxg_adj', '高'))}。"
            f"同業比較的相對倍數 {_m(K, 'In', 'cm_adj', 'E', d=2, fig='重點觀察')} 取自身近 20 季最低，和現在的 {_m(K, 'Val', '現行倍數 ÷', 'B', d=2, fig='重點觀察')} 差不多，不算獨立證據。")


def _why(K):
    P = lambda lab_, c, n=1, **k: _m(K, "PL", lab_, c, n, fig="重點觀察", **k)
    return (f"模型 FY2026 營收 {P('合併營收', 'F', d=1)} 十億日圓、營業利益 {P('營業利益', 'F', d=1)}，與公司指引相同。FY2027 營業利益跳到 {P('營業利益', 'G', d=1)}，主要靠費用只增 3%，以及今年離職費用不再發生。"
            f"FY2028 營業利益率 {P('營業利益率', 'H', 0, d=1, pct=True)}，低於管理層口頭目標 28%。")


def _risk(K):
    return ("推論成本若再推升，利益指引可能再下修。"
            f"反方向的風險是其餘業務少減 1.8 點，目標價 {_tp(K, _sens(K, 'gosh_adj', '高', '風險'))}。模型不含收購溢價。")


C = dict(
    dir="software_ai",
    name='趨勢科技',
    title='趨勢科技 Trend Micro',
    code='4704',
    tk='4704',
    un='日圓',
    mu="十億日圓",
    gaap="日本會計準則",
    lede=_lede,
    thesis=_thesis,
    core="Vision One 的成長，有多少是真正的新增，有多少只是取代自家其他產品？",
    rate_note=_rate_note,
    why=_why,
    evid="2026 年第 3 季決算（2026-11-12，公司公告）：總訂閱年化營收 17.6 億美元、年增 6%，其中 Vision One SaaS 5.64 億、年增 46%；營收年增 9%。總訂閱年增逐季加快，第 1 季 3%、第 2 季 5%、第 3 季 6%，和模型假設其餘業務持續萎縮的方向相反。全年營業利益指引在 8 月由 56.4 下修到 44.4 十億日圓，公司歸因於 token 與雲端成本。",
    risk=_risk,
    watch="FY2026 全年決算與 FY2027 指引（約 2027 年 2 月）。若總訂閱年化營收年增升到 8% 以上、FY2027 費用幾乎持平，代表我們太保守；若總訂閱年增低於 5%，或費用年增高於營收年增，代表我們太樂觀。",
    pend=["受保護單位數、模組數、單價與 AI 營收未揭露；每百萬美元 ARR 的 AI 任務數為 Assumed。",
          "營業費用年增 3% 為 Assumed，沒有直接依據，敏感度列出每年多 2 點與少 1 點。",
          "Check Point 沒有讀到 2027 年指引，未來 12 個月年增以最近一季代替，對同業中位數沒有影響。",
          "EPS 共識與第二個 β 來源未找到；買回庫藏股沒有計入目標時點股數。",
          "本版起資本支出包含資本化軟體，約占營收 8.3%（前版只計有形資產 0.6%），並扣掉退職給付負債 60 億日圓；10 月以後的買回與選擇權行使還沒有滾入。"],
)
