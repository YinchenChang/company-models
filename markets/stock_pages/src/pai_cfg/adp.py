# ADP（Automatic Data Processing）閱讀頁 v2.0 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/adp/dist 成品的儲存格並登錄來源格；
# 公司公告數字（KPI、指引、股利、收購）標明出處與標記。

def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False, k=1.0):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}") * k
    t = f"{v * 100:.{d}f}%" if pct else f"{v:,.{d}f}"
    return t.replace("-", "−")


def _c(K, text, side=None):
    """Sens 一案：標籤含 text（必要時限定方向）→「目標價、評等」由最新收盤算。"""
    x = next(x for x in K.s.sens_rows if text in x["label"] and (side is None or x["side"] == side))
    return K.F(x["tp"]), K.rating(K.U(x["tp"]))


def _need(K, up, key):
    """上檔剛好等於 up 時，相對倍數係數要是多少（同業比較與係數成正比）。"""
    get = lambda sh, p, col: K.s.N("命題", p + "（門檻反算）", sh, f"{col}{K.s.find(sh, p) if sh != 'In' else next(i for i in sorted(K.s.idx['In']) if K.s.idx['In'][i].get('A') == p)}")
    dcf, cmp_, k = get("Val", "DCF 目標價", "B"), get("Val", CMP, "B"), get("In", key, "E")
    return f"{k * (2 * K.px2 * (1 + up) - dcf) / cmp_:.2f}"


CMP = "Comparable 目標價"
B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _pe(K):
    """P/S 一腿改用同業盈餘倍數時的加權目標價與評等（Val 對照列；只作對照）。"""
    out = []
    for p in ("對照：同業 GAAP 本益比中位", "對照：同業 GAAP EV／EBIT 中位"):
        v = K.s.N("命題", p, "Val", f"C{K.s.find('Val', p)}")
        out.append((K.F(v), K.rating(K.U(v))))
    return out


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i) for i in range(3)]
    return ("ADP 替企業處理薪資、扣繳與勞動法遵。流程受法規約束，算錯要罰款，客戶很少更換（留存率約 92%），所以營收穩定，但成長也慢："
            f"情境 B 營收年增由 FY2027 的 {_m(K, 'PL', '營收年增率', 'F', B, d=1, pct=True)} 降到 FY2033 的 {_m(K, 'PL', '營收年增率', 'L', B, d=1, pct=True)}，"
            f"調整後 EBIT 利益率大致停在 {_m(K, 'PL', '調整後 EBIT 利益率', 'L', B, d=1, pct=True)}。"
            f"現價反映的是穩定性溢價（推論）：現價日 P/S 是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=2)} 倍，高於近五年最高的 {_m(K, 'In', 'rm_max', 'E', d=2)} 倍。"
            f"這個比值上升主要是同業變便宜，同業 P/S 中位由 2022–2025 年約 8–10 倍跌到 {_m(K, 'In', 'ps_peer', 'E', d=2)} 倍，ADP 自己沒有明顯變貴。"
            "我們不把同業的重估當成 ADP 的永久溢價；它的成長仍慢於同業，"
            f"未來 12 個月營收年增 {_m(K, 'In', 'g_own', 'E', d=1, pct=True)} 對同業中位 {_m(K, 'In', 'rm_pg', 'E', d=1, pct=True)}。"
            f"AI 減少白領人數是假設，公司數據目前看不到，影響也小：FY2033 AI 淨效果在樂觀／基準／保守情境為 {net[0]}／{net[1]}／{net[2]} 百萬美元，不是評等的理由。"
            f"同業比較採用的 P/S 是 {_m(K, 'In', 'ps_impl', 'E', d=2)} 倍，低於 ADP 自己近 18 季最低的 {_m(K, 'In', 'adp_ps_min', 'E', d=2)} 倍，偏保守。"
            "現金流折現得 {dcf} 美元、同業比較得 {cmp} 美元，加權目標價 {tp} 美元，上檔 {up}。").format(**K.V)


def _rate(K):
    pe, _ = _pe(K)
    now = _c(K, "現行相對值")
    j = K.s.find("Val", "隱含 P/E（÷ 本模型 NTM")
    pn, pt = (K.s.N("命題", f"{t}隱含本益比（未來 12 個月調整後 EPS）", "Val", f"{c}{j}") for t, c in (("現價", "B"), ("目標價", "C")))
    only = K.s.N("命題", "只看本益比的每股價值", "Val", f"B{K.s.find('Val', '對照：同業 GAAP 本益比中位')}")
    ou = K.U(only)
    return (f"評等最依賴同業倍數係數 {_m(K, 'In', 'rel_mult', 'E', d=2)}，它借用過去對同業的折價，不是公司數據；到 {_need(K, -0.25, 'rel_mult')} 就變中立，現價日實際是 {_m(K, 'Val', '現行相對倍數', 'B', d=2)}。"
            f"同業比較改用本益比，目標價 {pe[0]}、{pe[1]}；係數維持現狀，{now[0]}、{now[1]}。"
            f"目標價等於未來 12 個月每股盈餘的 {pt:.1f} 倍，現價是 {pn:.1f} 倍，也就是本益比要降 {(1 - pt / pn) * 100:.0f}%。只用同業本益比估是 {K.F(only)} 美元（{'+' if ou >= 0 else '−'}{abs(ou) * 100:.0f}%，{K.rating(ou)}）{'，與加權後的評等不同，所以把握偏低' if K.rating(ou) != K.rating(K.U(K.tp)) else ''}。"
            "兩法同向：現金流折現 {up_dcf}、同業比較 {up_cmp}。").format(**K.V)


def _alt(K):
    pay, tv = _c(K, "同業只用薪資公司"), _c(K, "終值每年只需再投資")
    return (f"兩種還沒採用的算法：同業只留最像的薪資公司 Paychex 與 Paycom，目標價 {pay[0]} 美元、{pay[1]}；"
            f"終值的再投資比照明確期最後一年（約 2%，模型終值用 34%，對輕資產公司偏保守），目標價 {tv[0]} 美元、{tv[1]}。")


def _why(K):
    z = _c(K, "白領職務不因 AI 減少")
    return (f"現價是 FY2027 每股盈餘的 {K.V['pe27']} 倍，買到的是中個位數營收成長與持平的利益率。"
            f"現價要成立，企業價值須為情境 B 的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=2)} 倍。"
            f"AI 不是主因：白領職務完全不減少時，目標價也只到 {z[0]} 美元、{z[1]}。")


def _risk(K):
    lo = _c(K, "相對倍數係數", "低")
    return (f"若同業跌價是市場擔心 AI 衝擊軟體，而 ADP 較不受影響，歷史折價就不再適用，評等會回到中立。"
            f"反方向，係數回到歷史最低時目標價 {lo[0]} 美元、{lo[1]}。")


C = dict(
    dir="software_ai",
    name='ADP',
    title='ADP（Automatic Data Processing）',
    code='ADP',
    tk='ADP',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（另列公司調整後口徑；調整後 EBIT 不排除股票薪酬）",
    fy="會計年度到 6 月底（FY2027＝2026 年 7 月至 2027 年 6 月）。",
    lede=("薪資與勞動法遵業務穩定但成長慢，現價給的同業溢價高於自身歷史；評等由估值決定，AI 減少白領人數的影響小。"),
    thesis=_thesis,
    core="ADP 對軟體同業的估值溢價，是市場重新定價穩定性，還是同業跌價造成的暫時現象？",
    rate_note=_rate,
    why=_why,
    evid=("Q1 FY2027 財報：每客戶受薪人數年增 2%（FY2027 指引約 1%）、客戶資金收益率 3.6%（指引約 3.8%）（Interested-party）。"
          "2026-11 股利調升 12%；ZenBusiness 收購 2026-11-19 完成，金額未揭露（Verified）。"),
    risk=_risk,
    watch=("Q2 FY2027 財報（約 2027-01 下旬）與 FY2028 指引（約 2027-07）。會推翻看空的情況：FY2028 指引營收年增 6% 以上且調整後 EBIT 利益率再擴張 70 個基點以上、"
           "每客戶受薪人數年增維持 2% 以上，或 ADP 對同業的 P/S 比值連續幾季守在 1 倍以上。"),
    pend=[_alt,
          "ZenBusiness 的對價未揭露，模型還沒從淨現金扣除；每 5 億美元約使目標價少 0.7 美元。",
          "按受薪人數計價的營收占比、受薪人口的白領比例、AI 減少率都未揭露，為 Assumed。",
          "客戶資金投資組合的逐年到期表未揭露，每年重新定價比例為 Assumed。",
          "β 只有 StockAnalysis 一個來源（Yahoo 顯示「--」）；token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
