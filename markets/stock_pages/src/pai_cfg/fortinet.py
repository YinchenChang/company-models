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
    for k, p in dict(p7="同業改為 Zscaler 模型用的 7 家", xpanw="同業改為 4 家拿掉 PANW", xchkp="同業改為 4 家拿掉 CHKP", xzs="同業改為 4 家拿掉 ZS", xcrwd="同業改為 4 家拿掉 CRWD", amin="上列各組合的加權目標價：最低", amax="上列各組合的加權目標價：最高").items():
        t = _m(K, "Val", p, "B", raw=True)
        v[k], v[k + "_r"], v[k + "_u"] = K.F(t), rt(t), up(t)
    med = _m(K, "Val", "同業中位 P/S", "B", raw=True)
    dcf, cmp = _m(K, "Val", "DCF 目標價（三情境加權）", "B", raw=True), _m(K, "Val", "Comparable 目標價（同業 P/S 法", "B", raw=True)
    rel = _m(K, "Val", "歷史相對倍數", "B", raw=True)
    need = 1.5 * K.px2 - dcf    # 要回到中立（−25%）同業比較須達的每股價值（兩法各半）
    v.update(gp=_m(K, "In", "gp_27", "E", pct=True), med=f"{med:.2f}", rel=f"{rel:.2f}", brk_med=f"{med * need / cmp:.1f}", brk_rel=f"{rel * need / cmp:.2f}", dgap=f"{abs(K.U(_m(K, 'Val', '加權目標價（DCF', 'B', raw=True)) + 0.25) * 100:.1f}",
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
    lede=_f("這個評等由「拿哪幾家當同業」決定。我們用 4 家（Palo Alto、Check Point、Zscaler、CrowdStrike）；改用 Zscaler 模型那 7 家是 {p7} 美元、{p7_r}；4 家拿掉任一家，結果在 {amin} 到 {amax} 美元之間，從{amin_r}到{amax_r}都有。"),
    thesis=_f("Fortinet 賣防火牆硬體（Product，占營收近四成）與訂閱及支援（Service，占六成多）。AI 代理增加會擴大需要防護的範圍，對 Service 有幫助：情境 B 的 FY2032 AI 淨效果為 {net[1]} 百萬美元（樂觀 {net[0]}、保守 {net[2]}）。但這對估值影響很小，把全部 AI 變數凍結，目標價只變 {frz}，所以這檔的看法不建立在 AI 上，而是建立在硬體循環與倍數上。"
              "2026 年 Product 前九個月年增 43%，含漲價與提前下單；模型假設 2027 年放慢到 {gp}，與上一輪 2022 年大增 42% 之後第一年的 +8.2% 相同 [Analogy]，Service 則維持 13% 左右。市場現在的價格需要硬體高成長延續，或同業的高倍數延續。"
              "依模型的現金流，折現後只有 {dcf} 美元（{up_dcf}）；依同業倍數是 {cmp} 美元（{up_cmp}）。兩法各半，加權 {tp} 美元，上檔 {up}。"),
    core="2026 年的硬體高成長是漲價與提前下單墊高的，還是會延續？市場願意給資安公司的高倍數能維持多久？",
    rate_note=_f("最弱的輸入是我們自選的同業組合。中位股價營收比 {med} 倍是 Zscaler 與 Palo Alto 的平均，升到 {brk_med} 倍以上就回到中立。拿掉 Check Point 是 {xchkp}（{xchkp_r}），拿掉 Zscaler 是 {xzs}（{xzs_r}），拿掉 CrowdStrike 是 {xcrwd}（{xcrwd_r}），拿掉 Palo Alto 是 {xpanw}（{xpanw_r}）。兩法方向相反：現金流折現 {up_dcf}，同業比較 {up_cmp}。"),
    why=_f("Product 前九個月年增 43%，含漲價 5–20% 與提前下單。模型假設 2027 年仍成長 {gp}，沒有吐回墊高的基數；上一輪 2023 年 +8%、2024 年 −1%。Service 年增 12.6%，AI 淨增量為正，但不足以改變估值。"),
    evid="支持：Q3 Product 營收季減 1%，毛利率 64.4%，上年同季 67.7%。反證：營收 2,078 百萬美元、年增 20%，高於指引中點；non-GAAP 營業利益率 38.2%，高於指引上緣；Billings 年增 29%；公司說 2027 年 Service 成長會高於 2026 年（10-28 財報與法說稿）。",
    risk=_f("代表我們錯的情況：2027 年 Product 仍成長兩位數（取 +18% 時 {gp_hi} 美元，{gp_hi_r}）；對同業的相對倍數站穩 {brk_rel} 以上（模型 {rel}）。12-02 到 12-18 股價漲 28%，第三方歸因於後量子加密換機題材，金額無法量化。"),
    watch=_f("2026Q4 財報（約 2027 年 2 月）：Product 營收能否高於第三季的 765.0 百萬美元、毛利率是否止跌、Service 是否加速；若給 2027 年指引，可檢驗 {gp} 的假設。"),
    pend=["兩個自家模型用了不同的同業組合，哪一組較合適沒有客觀答案，因此兩組並列；同業缺少同期間的未來一年營收，成長比較一律用近四季。",
          "Zscaler 已簽約由 CrowdStrike 換股收購，兩家的倍數不再互相獨立，兩家都在同業組合內。",
          "Zscaler 模型有五年延伸期，Fortinet 沒有；粗估加上後目標價約多 3 美元，本版只揭露，不採用。",
          "無風險利率為 2026-12-02 資料；同業前瞻本益比為 11 月資料，只作對照。受保護單位數、每單位年價、模組數公司不揭露（Assumed）。"],
)
