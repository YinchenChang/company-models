# Fortinet 閱讀頁設定。模型數字由 _x(K) 讀 software_ai/fortinet/dist 成品儲存格，評等一律用最新收盤套公式算，不手寫；公司公告數字標明出處。


def _m(K, sh, prefix, col, d=0, pct=False, raw=False):
    if sh == "In":
        r = next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    else:
        r = K.s.find(sh, prefix, 0)
    v = K.s.N("命題", prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    return v if raw else (f"{v * 100:+.{d}f}%".replace("-", "−") if pct else f"{v:,.{d}f}".replace("-", "−"))


def _x(K):
    v = dict(K.V)
    rt = lambda t: K.rating(K.U(t))
    up = lambda t: f"{K.U(t) * 100:+.1f}%".replace("-", "−")
    KEEP, PRE = "同業處理：保留 Zscaler（最新收盤，含收購溢價）：加權目標價", "同業處理：保留 Zscaler 但用公告前股價"
    for k, p in dict(keep=KEEP, pre=PRE, p6="同業處理：另加 NET、OKTA、S", xpanw="同業處理：再拿掉 PANW", xchkp="同業處理：再拿掉 CHKP", xcrwd="同業處理：再拿掉 CRWD", amin="基準與上列各處理的加權目標價：最低", amax="基準與上列各處理的加權目標價：最高", cur="相對倍數改用現行值", cya="Palo Alto 營收補足 CyberArk 後").items():
        t = _m(K, "Val", p, "B", raw=True)
        v[k], v[k + "_r"], v[k + "_u"] = K.F(t), rt(t), up(t)
    for k, t in (("dhi", _m(K, "Sens", "現金流折現上緣", "E", raw=True)), ("pso", _m(K, "Sens", "歷史相對倍數：PS 單獨", "E", raw=True))):
        v[k], v[k + "_r"], v[k + "_u"] = K.F(t), rt(t), up(t)
    v["dhi_d"] = K.F(_m(K, "Sens", "現金流折現上緣", "G", raw=True))
    med = _m(K, "Val", "同業中位 P/S（3 家", "B", raw=True)
    dcf, cmp = _m(K, "Val", "DCF 目標價（三情境加權）", "B", raw=True), _m(K, "Val", "Comparable 目標價（同業 P/S 法", "B", raw=True)
    rel = _m(K, "Val", "歷史相對倍數", "B", raw=True)
    U0 = K.U(_m(K, "Val", "加權目標價（DCF", "B", raw=True))
    g_ = lambda u: (2 * K.px2 * (1 + u) - dcf) / cmp      # 上檔剛好為 u 時，同業比較要變成現在的幾倍（兩法各半）
    # 中立：跌破哪裡變放空、升到哪裡變買進；已是放空則寫回到中立的條件
    v["edge"] = (f"中位數降到 {med * g_(-0.25):.1f} 倍以下就變放空，升到 {med * g_(0.25):.1f} 倍以上才是買進" if -0.25 <= U0 < 0.25
                 else f"中位數升到 {med * g_(-0.25):.1f} 倍以上就回到中立" if U0 < -0.25 else f"中位數降到 {med * g_(0.25):.1f} 倍以下就回到中立")
    pc = _m(K, "Val", "對照：Palo Alto P/S 補足", "B", raw=True)
    rc = _m(K, "Val", "對照：Fortinet 現價 P/S", "B", raw=True) / med
    v["panwx"], v["rcur"], v["rmin"], v["rerate"] = f"{pc:.1f}", f"{rc:.3f}", _m(K, "RelHist", "PS 歷史最低／最高", "B", d=3), f"{(rel / rc - 1) * 100:.0f}%"
    v["edge_rel"] = f"{rel * g_(0.25):.2f}"
    f26, f27 = _m(K, "PL", "自由現金流（扣股利前", "E", raw=True), _m(K, "PL", "自由現金流（扣股利前", "F", raw=True)
    eps = _m(K, "Val", "FY2028 Non-GAAP EPS", "C", raw=True)
    v.update(f26=f"{f26:,.0f}", f27=f"{f27:,.0f}", f27g=f"{(f27 / f26 - 1) * 100:+.0f}%".replace("-", "−"), nwc=_m(K, "In", "nwc_r", "E", d=2), pe28=f"{K.px2 / eps:.0f}", run=f"{(K.px2 / 147.84 - 1) * 100:.0f}%")
    v.update(gp=_m(K, "In", "gp_27", "E", pct=True), med=f"{med:.2f}", rel=f"{rel:.2f}", 
             net=[_m(K, s_, "AI 淨效果", "K") for s_ in ("PL_A", "PL", "PL_C")],
             frz=f"{(_m(K, 'Sens', '凍結全部 AI 變數', 'D', raw=True) / _m(K, 'Val', '加權目標價（DCF', 'B', raw=True) - 1) * 100:+.1f}%".replace("-", "−"),
             gp_hi=K.F(_m(K, "Sens", "Product 營收年增 FY2027", "E", raw=True)), gp_hi_r=rt(_m(K, "Sens", "Product 營收年增 FY2027", "E", raw=True)), gp_hi_u=up(_m(K, "Sens", "Product 營收年增 FY2027", "E", raw=True)))
    return v


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Fortinet',
    title='Fortinet',
    code='FTNT',
    tk='FTNT',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（另列 Non-GAAP）",
    lede=_f("Zscaler 已簽約被 CrowdStrike 收購，留不留在同業會改變結論：剔除（本頁採用）{tp}、{rate}；用公告前股價 {pre}、{pre_r}；保留最新收盤 {keep}、{keep_r}。剔除後只有三家同業（Palo Alto、Check Point、CrowdStrike），所以評等不穩。"),
    thesis=_f("Fortinet 賣防火牆硬體（Product，占營收近四成）與訂閱及支援（Service，占六成多）。AI 代理增加會擴大需要防護的範圍，對 Service 有幫助：情境 B 的 FY2032 AI 淨效果為 {net[1]} 百萬美元（樂觀 {net[0]}、保守 {net[2]}）。但這對估值影響很小，把全部 AI 變數凍結，目標價只變 {frz}，所以這檔的看法不建立在 AI 上，而是建立在硬體循環與倍數上。"
              "2026 年 Product 前九個月年增 43%，含漲價與提前下單；模型假設 2027 年放慢到 {gp}，與上一輪 2022 年大增 42% 之後第一年的 +8.2% 相同 [Analogy]，Service 則維持 13% 左右。市場現在的價格需要硬體高成長延續，或同業的高倍數延續。"
              "依模型的現金流，折現後只有 {dcf} 美元（{up_dcf}）；依同業倍數是 {cmp} 美元（{up_cmp}），因為資安同業的股價營收比仍高。兩法各半，加權 {tp} 美元，上檔 {up}。"),
    core="2026 年的硬體高成長是漲價與提前下單墊高的，還是會延續？市場願意給資安公司的高倍數能維持多久？",
    rate_note=_f("最弱的輸入是同業中位股價營收比 {med} 倍，剛好就是 Palo Alto 一家的倍數；{edge}。它的近四季營收少算 CyberArk 併入前的部分，補足後是 {panwx} 倍、目標價 {cya}（{cya_u}，{cya_r}）。採用的相對倍數 {rel} 要回升才成立：現況 {rcur} 低於近 20 季最低 {rmin}，等於假設重估 {rerate}；維持現況是 {cur}（{cur_u}，{cur_r}）。同業另加 NET、OKTA、S 是 {p6}（{p6_u}，{p6_r}）。"),
    why=_f("Product 前九個月年增 43%，含漲價與提前下單；模型假設 2027 年仍成長 {gp}，沒有吐回墊高的基數。兩法方向相反：現金流折現 {up_dcf}，同業比較 {up_cmp}。"),
    evid="支持：Q3 Product 營收季減 1%，毛利率 64.4%，上年同季 67.7%。反證：營收年增 20%，高於指引中點；non-GAAP 營業利益率 38.2%，高於指引上緣；Billings 年增 29%；公司說 2027 年 Service 成長會高於 2026 年（10-28 財報與法說稿）。",
    risk=_f("Zscaler 併購若破局，它會回到同業，評等照上面的並列結果改變。往上：2027 年 Product 仍成長兩位數（取 +18% 時 {gp_hi}，{gp_hi_r}）。往下：現價已是模型 2028 年 non-GAAP 每股盈餘的 {pe28} 倍，靠的是同業的高倍數。12-02 到 12-23 股價漲約 {run}。"),
    watch=_f("2026Q4 財報（約 2027 年 2 月）：Product 營收能否高於第三季的 765.0 百萬美元、毛利率是否止跌；2027 年指引可檢驗 {gp} 的假設。"),
    pend=[_f("同業只剩三家，另加哪幾家沒有客觀答案，因此各種組合並列：再拿掉 Palo Alto 是 {xpanw}（{xpanw_u}，{xpanw_r}）、Check Point 是 {xchkp}（{xchkp_r}）、CrowdStrike 是 {xcrwd}（{xcrwd_u}，{xcrwd_r}）；歷史相對倍數只用 P/S 讀數是 {pso}（{pso_r}）。同業缺少同期間的未來一年營收，成長比較一律用近四季。"),
          "CyberArk 於 2026-02-11 併入 Palo Alto，市值已完整反映，近四季營收卻少約三個半月。補足是把 CyberArk 2025 年第四季營收 372.7 百萬美元按天數加回的粗估，歷史相對倍數沒有重算，所以只作對照，不進目標價。",
          _f("模型的自由現金流由 2026 年的 {f26} 降到 2027 年的 {f27} 百萬美元（{f27g}），因為成長帶來的營運資金流入係數取 {nwc}，低於最近四季的 0.71。係數與終值都取上緣時，現金流折現也只有 {dhi_d}，加權 {dhi}（{dhi_r}）。"),
          "Zscaler 併購案尚未交割；若破局，會重新放回同業。",
          "Zscaler 模型有五年延伸期，Fortinet 沒有；粗估加上後目標價約多 3 美元，本版只揭露，不採用。",
          "無風險利率為 2026-12-02 資料；同業前瞻本益比為 11 月資料，只作對照。受保護單位數、每單位年價、模組數公司不揭露（Assumed）。"],
)
