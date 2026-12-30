def _val(K, lab_, name):
    return K.s.N("命題與重點觀察", name, "Val", f"B{K.s.find('Val', lab_, 0, 0)}")


def _in(K, k, name):
    r = next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == k)
    return K.s.N("命題與重點觀察", f"{name}（In!E{r}）", "In", f"E{r}")


def _sens(K, key, side):
    """Sens 一列（鍵＋低／高）的上檔與評等，依最新收盤。"""
    x = next(x for x in K.s.sens_rows if x["key"] == key and x["side"] == side)
    u = K.U(x["tp"])
    return f"{u * 100:+.0f}%".replace("-", "−"), K.rating(u)


def _rev(K, i, what):
    assert what in K.s.raw("Recon", f"A{i}"), i
    return K.s.N("命題與重點觀察", f"反解：{K.s.raw('Recon', f'A{i}')} {K.s.raw('Recon', f'B{i}')}", "Recon", f"C{i}")


def _lede(K):
    gap = (K.U(K.tp) - 0.25) * 100
    assert K.rate == "買進" and 0 < gap < 15, "評等或離買進線的距離變了，論述要重寫"
    return ("倉儲機器人已有實際營收與訂單，模型預估 FY2026 起營業利益轉正；股價跌回後，上檔重新超過買進線，但獲利很薄，"
            f"只比買進線高 {gap:.1f} 個百分點，具身智能沒有計入營收。")


def _rate(K):
    gap = (K.U(K.tp) - 0.25) * 100
    b, r = _sens_w(K)
    return (f"上檔 {K.V['up']}，比買進線（+25%）高 {gap:.1f} 個百分點；股價漲回約 {K.F(K.tp / 1.25)} 港元以上，就退回中立。"
            f"只看基準情境是 {b}（{r}），保守情境 {K.V['tpC']} 港元（{K.V['upC']}）。讀法：方向偏多，買進的把握中等。")


def _sens_w(K):
    x = next(x for x in K.s.sens_rows if "只看情境 B" in x["label"])
    u = K.U(x["tp"])
    return f"{u * 100:+.0f}%".replace("-", "−"), K.rating(u)


def _thesis(K):
    ev, med = _val(K, "現行 EV ÷ 近四季營收：極智嘉", "極智嘉現行企業價值 ÷ 營收"), _val(K, "同業 EV ÷ 近四季營收中位數", "同業企業價值 ÷ 營收中位數")
    a, b = _sens(K, "w_dcf", "低"), _sens(K, "w_dcf", "高")
    return ("極智嘉對上主軸的是倉儲自動化，不是人形：貨到人機器人已有客戶與營收，具身智能沒有營收揭露，模型只放在費用與敏感度。"
            f"市場把它當仍在虧損的機器人股定價（推論）：企業價值 ÷ 營收 {ev:.2f} 倍，系統整合同業中位數 {med:.2f} 倍（Symbotic、KION、大福、Ocado）。"
            "模型認為的營運現實是營收跟著行動機器人市場成長、毛利率 35.7% 持平，營業利益由 FY2025 的 −54.6 轉為 FY2030 的 565.5 百萬人民幣。"
            f"現金流折現 {K.V['dcf']} 港元（{K.V['up_dcf']}），比現價高一些；同業比較 {K.V['cmp']} 港元（{K.V['up_cmp']}），上檔主要來自這一法。"
            "差距大的原因：折現法反映未來幾年獲利很薄，同業法給的是成熟系統商的營收倍數。倍數會不會補上來證據不足，所以現金流折現占七成、同業比較占三成。"
            f"這個權重會決定評等：兩法各半是 {a[0]}（{a[1]}），現金流折現占九成是 {b[0]}（{b[1]}）。")


def _why(K):
    nc = _in(K, "cash_v", "現金與金融資產") - _in(K, "debt_v", "銀行借款") - _in(K, "lease_v", "租賃負債") - _in(K, "bb_post", "6 月底後買回付出現金")
    sh = K.s.calc("命題與重點觀察", "淨現金 ÷ 市值", nc * _in(K, "hkcny", "港元 ÷ 人民幣") / (K.px2 * _in(K, "sh_v", "評價日股數")), "淨現金 × 匯率 ÷（最新收盤 × 股數）")
    return ("生意在變好，但要的證據還沒到。過去一年營收多 32%、三項費用只多約 21%，模型照這個比例往後推，營業利益率由 FY2026 的 1.1% 升到 FY2030 的 7.5%；"
            f"這個比例只有一年實績。帳上淨現金約 {nc / 100:.1f} 億人民幣，約是市值的 {sh * 100:.0f}%，撐住下檔。")


def _risk(K):
    f = lambda k, sd: _sens(K, k, sd)[0]
    rows = [("e_ox", "高"), ("gm0", "低"), ("us_cut", "高"), ("ev_med", "低"), ("rel_k", "低")]
    assert all(_sens(K, *x)[1] == "中立" for x in rows)
    single = [x for x in K.s.sens_rows if not x["key"].startswith("w_") or x["key"] == "w_dcf"]
    assert not any("放空" in K.rating(K.U(x["tp"])) for x in single)
    return (f"往下的單項沒有一項變成放空，下面這幾項會退回中立：費用增速接近營收（彈性 0.85）時上檔 {f(*rows[0])}；毛利率由 35.7% 降到 33% 時 {f(*rows[1])}；美國營收全數流失時 {f(*rows[2])}；同業倍數改用 KION 的 {_sens_in(K, 'ev_med', '低'):.2f} 倍時 {f(*rows[3])}；"
            f"市場維持現在的折價時 {f(*rows[4])}。要保守情境整組成立才會變放空。退回中立不難：毛利率降到 {_rev(K, 19, '降一級') * 100:.1f}%、或同業倍數降到 {_rev(K, 22, '降一級'):.2f} 倍就會。")


def _sens_in(K, key, side):
    x = next(x for x in K.s.sens_rows if x["key"] == key and x["side"] == side)
    return K.s.N("命題與重點觀察", f"敏感度輸入值 {x['label'][:30]}", "Sens", f"D{x['r']}")


def _watch(K):
    return (f"2026 年全年業績（約 2027-03）：下半年營業利益是否轉正（模型 {K.s.N('命題與重點觀察', '下半年隱含營業利益', 'Recon', 'B6'):.0f} 百萬人民幣）、新簽訂單年增是否維持正數、"
            f"毛利率跌到 {_rev(K, 19, '降一級') * 100:.1f}% 就退回中立，站上 {_rev(K, 18, '升一級') * 100:.1f}% 變強力買進（模型 35.7%）。")


C = dict(no_pe=True, name='極智嘉', title='極智嘉 Geek+', code='2590', tk='2590', un="港元", mu="百萬人民幣", gaap="IFRS",
    lede=_lede,
    thesis=_thesis,
    core="費用能不能繼續長得比營收慢，讓薄薄的營業利益變成真的獲利？",
    rate_note=_rate,
    why=_why,
    evid="2026 中期業績（2026-08-28，公司公告）：營收年增約 25%、新簽訂單年增 35.5%、毛利率維持 35% 以上。FY2025 營業虧損收斂到 −54.6 百萬人民幣（毛利減費用；公司口徑另含其他收入，是 −28.8）。",
    risk=_risk,
    watch=_watch,
    seg_note="倉儲履約營收＝行動機器人市場 × 份額，基準情境份額持平。",
    pend=["具身智能（人形 Gino、移動操作）若開始揭露營收或出貨，要另建營收列；目前只在費用與敏感度呈現。",
          "同業的淨負債與近四季營收取自 9 至 10 月頁面，要在同一估值日重抓。"])
