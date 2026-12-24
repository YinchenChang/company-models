# Zscaler 閱讀頁設定。模型數字由 _x(K) 讀 software_ai/zscaler/dist 成品儲存格，評等一律用最新收盤套公式算，不手寫；公司公告數字標明出處。


def _m(K, sh, prefix, col, d=0, pct=False, raw=False):
    if sh == "In":
        r = next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    else:
        r = K.s.find(sh, prefix, 0)
    v = K.s.N("命題", prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    return v if raw else (f"{v * 100:.{d}f}%".replace("-", "−") if pct else f"{v:,.{d}f}".replace("-", "−"))


def _x(K):
    v = dict(K.V)
    rt = lambda t: K.rating(K.U(t))
    up = lambda t: f"{K.U(t) * 100:+.1f}%".replace("-", "−")
    def put(k, t):
        v[k], v[k + "_r"], v[k + "_u"] = K.F(t), rt(t), up(t)
    M, T = "併購加權價值（CRWD 用市價", "併購加權價值（CRWD 用本庫模型目標價"
    for k, p, c_ in (("mk", M, "B"), ("mkl", M, "C"), ("mkh", M, "D"), ("tt", T, "B"), ("ttl", T, "C"), ("tth", T, "D"), ("dmv", "交割價值：1.135 × CRWD 市價", "B"), ("dtv", "交割價值：1.135 × 本庫", "B"),
                     ("d2", "破局改回到未受干擾價 194.34：併購加權價值（CRWD 用市價", "B"), ("dt2", "破局改回到未受干擾價 194.34：併購加權價值（CRWD 用本庫", "B"),
                     ("x4", "對照同業組合：Fortinet 模型那組", "B"), ("xc", "對照同業組合：7 家拿掉 CRWD", "B"), ("now", "對照：相對倍數改用現行值", "B")):
        put(k, _m(K, "Val", p, c_, raw=True))
    tp, dtv = _m(K, "Val", "加權目標價（DCF", "B", raw=True), _m(K, "Val", "交割價值：1.135 × 本庫", "B", raw=True)
    dcf, cmp = _m(K, "Val", "DCF 目標價（三情境加權）", "B", raw=True), _m(K, "Val", "Comparable 目標價（同業 P/S 法", "B", raw=True)
    rel, med = _m(K, "Val", "歷史相對倍數（geo_base", "B", raw=True), _m(K, "Val", "同業中位 P/S（7 家", "B", raw=True)
    ct, cm = _m(K, "In", "dl_crwd_tp", "E", raw=True), _m(K, "In", "dl_crwd", "E", raw=True)
    lo = 0.75 * K.px2
    ra, rb = _m(K, "RelHist", "PS 讀數（歷史中位", "B", raw=True), _m(K, "RelHist", "PSG 讀數（歷史中位", "B", raw=True)
    v.update(ps=f"{ra:.2f}", psg=f"{rb:.2f}")
    v.update(p=_m(K, "Val", "交割機率（Assumed）", "B", pct=True), pl=_m(K, "Val", "交割機率（Assumed）", "C", pct=True), ph=_m(K, "Val", "交割機率（Assumed）", "D", pct=True),
             be=f"{max(0, (tp - lo) / (tp - dtv)) * 100:.0f}%", rel=f"{rel:.2f}", med=f"{med:.2f}", brk=f"{rel * (2 * lo - dcf) / cmp:.2f}",
             ctp=f"{ct:.0f}", cpx=f"{cm:.2f}", cr=K.rating(ct / cm - 1), cap=_m(K, "Val", "換股需發行的 CRWD 股數", "B", d=0, pct=True), disc=f"{(1 - K.px2 / _m(K, 'Val', '交割價值：1.135 × CRWD 市價', 'B', raw=True)) * 100:.1f}%",
             net=[_m(K, s_, "AI 淨效果", "K") for s_ in ("PL_A", "PL", "PL_C")],
             g27=_m(K, "PL", "年增率（營收）", "F", pct=True), gu27=_m(K, "In", "gu_27", "E", pct=True), gu32=_m(K, "In", "gu_32", "E", pct=True), em=_m(K, "PL", "GAAP EBIT 利益率", "K", d=1, pct=True), sb=_m(K, "PL", "股票薪酬（現金流量表口徑）占營收", "K", pct=True), st=_m(K, "In", "sbc_term", "E", d=1, pct=True))
    return v


def _f(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Zscaler',
    title='Zscaler',
    code='ZS',
    tk='ZS',
    un='美元',
    mu="百萬美元",
    gaap="美國 GAAP（公司另列 non-GAAP 口徑）",
    fy="會計年度到 7 月底（FY2027＝2026 年 8 月至 2027 年 7 月）。",
    lede=_f("這是獨立公司估值，但它已簽約由 CrowdStrike 換股收購（1 股換 1.135 股），股價跟著對方走。按交易條件加權（交割機率 {p}）：CrowdStrike 用市價是 {mk} 美元、{mk_r}；用我們模型的目標價 {ctp} 美元是 {tt} 美元、{tt_r}。"),
    thesis=_f("Zscaler 按使用者與模組收費，提供零信任連線與資安檢查。AI 代理會產生更多需要檢查的連線，擴大受保護範圍，情境 B 的 FY2032 AI 淨效果為 {net[1]} 百萬美元（樂觀 {net[0]}、保守 {net[2]}）。營運面我們偏正面：FY2027 營收仍成長 {g27}，之後逐年放慢，利益率逐年改善。"
              "弱點是股票薪酬占營收近四分之一。把它當成真正的費用，現金流折現只有 {dcf} 美元（{up_dcf}）；同業比較用股價營收比，看不到這筆費用，得到 {cmp} 美元（{up_cmp}）。兩法平均是 {tp} 美元（{up}），所以{rate}是兩個相反答案的折衷，不是有把握的判斷。"
              "市場現在定價的主要是換股條款：最新收盤比換股價值只低 {disc}。買進或放空 Zscaler，實質上是對 CrowdStrike 股價與交易能否完成下判斷。"),
    core="併購會不會完成、完成時 CrowdStrike 值多少？若交易破局，扣除股票薪酬後的現金流能不能撐起獨立價值？",
    rate_note=_f("最弱的輸入是歷史相對倍數 {rel}，它假設倍數回到過去水準；代入現行值是 {now} 美元（{now_r}），低於 {brk} 就變放空。兩法方向相反：現金流折現 {up_dcf}，同業比較 {up_cmp}。同業中位 {med} 倍剛好是 Fortinet 一家的倍數。採用我們的 CrowdStrike 目標價時，交割機率超過 {be} 就是放空。"),
    why=_f("模型 FY2027 營收成長 {g27}，與 Q1 的 20% 相近。FY2032 GAAP 營業利益率只有 {em}，因為股票薪酬仍占營收 {sb}；之後假設降到 {st}，依據只有兩家類比。"),
    evid="FY2027 Q1 營收 949.3 百萬美元、年增 20%；ARR 年增 21%。合併協議期限 2027-11-23，只差監管核准時延到 2028-02-23；約 34% 投票權已簽支持；公司預計約 2027 年 8 月到 2028 年 1 月交割。",
    risk=_f("交割就等於持有 CrowdStrike；破局時股價可能往公告前的 194.34 美元靠近，而協議沒有約定 CrowdStrike 付終止費，股東拿不到補償。破局改用這個價格，按交易條件加權是 {d2} 美元（{d2_r}），用我們的 CrowdStrike 目標價則是 {dt2} 美元（{dt2_r}）。CrowdStrike 增發上限估計已用約 {cap}，超過改付現金。"),
    watch="CrowdStrike 股價；S-4 與股東會日期（到 12-23 都還沒有申報）；反壟斷審查。公司已撤回指引。FY2027 Q2 財報（約 2027 年 3 月）看 ARR 年增能否守住兩成、股票薪酬占營收是否下降。",
    pend=[_f("交割機率 {p} 是假設，參考最新收盤對換股價值的折讓，沒有監管或表決結果佐證；特定情形下 Zscaler 要付 14 億美元終止費。預計交割時間與本頁 12 個月的目標時點重疊，到時可能還沒有交割。"),
          "CrowdStrike 的模型目標價在建置時讀取，CrowdStrike 換版後本檔要跟著重建。",
          _f("歷史相對倍數的兩個讀數（{ps} 與 {psg}）分歧超過 30%，取幾何平均。成長率剔除併購時，Zscaler 用不含 Red Canary 的年度經常性營收，Palo Alto 用年報揭露的收購營收扣除；其他同業沒有調整。"),
          "受保護單位數、每單位年價、模組數公司未揭露（Assumed）；無風險利率為 2026-12-02 資料，共識為 2026-11-26 資料。"],
)
