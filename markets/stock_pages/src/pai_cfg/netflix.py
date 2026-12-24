from stocklib import spct, pct
from swp import rating

_MEMO = {}


def _x(K):
    """命題與觀察要用的模型讀數（全部由活頁簿讀出或換算，不手寫）。同一頁只讀一次。"""
    if id(K.s) not in _MEMO:
        _MEMO[id(K.s)] = _x0(K)
    return _MEMO[id(K.s)]


def _x0(K):
    s, calc = K.s, K.s.calc
    N = lambda lab_, sh, cell: s.N("命題", lab_, sh, cell)
    V = lambda lab_, pre, col="B": N(lab_, "Val", f"{col}{s.find('Val', pre)}")
    R = lambda lab_, pre: N(lab_, "RevDCF", f"B{s.find('RevDCF', pre)}")
    I = lambda lab_, key: N(lab_, "In", f"E{next(i for i in sorted(s.idx['In']) if str(s.idx['In'][i].get('A', '')).strip() == key)}")
    rel, dcf, cmp_ = I("採用的相對倍數", "rel_adj"), V("現金流折現目標價（情境加權）", "DCF 目標價（情境加權"), V("同業比較目標價（情境加權）", "Comparable 目標價（P/S")
    own = V("本公司現行 P/S ÷ 同業中位", "本公司現行倍數 ÷ 同業中位數")
    be = calc("命題", "升為買進所需的相對倍數", rel * (2 * 1.25 * s.px2 - dcf) / cmp_, "（2 x 1.25 x 最新收盤 − 現金流折現）÷ 同業比較 x 相對倍數")
    case = lambda key: next(r for r in s.sens_rows if r["key"] == key)
    U = lambda tp: spct(tp / s.px2 - 1, 0)
    c1, c2, c3 = case("rel_adj,own"), case("rel_adj,one"), case("rel_adj,ttm")
    d = {}
    for k, c in (("o", c1), ("n", c2), ("t", c3)):
        d.update({k + "tp": K.F(c["tp"]), k + "up": U(c["tp"]), k + "rt": rating(c["tp"] / s.px2 - 1)})
    dj = s.find("Val", "DCF 情境價值推到 12 個月後")
    side = "採用值高於分界" if rel >= be else "採用值低於分界"
    return dict(K.V, **d, rel=f"{rel:.2f}", own=f"{own:.2f}", be=f"{be:.2f}", side=side,
                wacc=pct(V("WACC", "WACC"), 1),
                dcC=K.F(N("現金流折現情境 C", "Val", f"D{dj}")), dcCu=U(N("現金流折現情境 C", "Val", f"D{dj}")),
                imp=pct(R("現價隱含 FY2028–FY2032 EBIT 利益率", "現價隱含 FY2028–FY2032 EBIT 利益率"), 0), mm=pct(R("模型情境 B FY2028–FY2032 平均 EBIT 利益率", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), 0))


def _t(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Netflix',
    title='Netflix 網飛',
    code='NFLX',
    tk='NFLX',
    un='美元',
    mu="百萬美元",
    gaap="US GAAP（美元；每股普通股，2025-11 已 10 比 1 分割）",
    fy="會計年度＝曆年（FY2026＝2026 年 1 月至 12 月；FY2026E＝前三季實績＋第四季預測）。",
    lede=_t("上檔幾乎全靠一個估值假設：Netflix 的股價營收比相對同業，要由現在的 {own} 倍回升到 {rel} 倍。這樣算目標價 {tp} 美元（{up}），評等{rate}；倍數若停在現在的水準，目標價 {otp} 美元（{oup}），評等{ort}。現金流折現 {dcf} 美元（{up_dcf}），本身看不到上檔。"),
    thesis=_t("Netflix 的營收來自會員數乘上每位會員收入，再加上廣告；最大的成本是內容攤銷，2025 年占營收 36.3%（10-K）。"
              "成長正在放慢：2026 年第三季營收年增 11.8%，公司把 2026 年廣告營收由約 30 億下修到約 27 億美元（股東信）。"
              "AI 有兩個相反的作用：它讓內容製作變便宜，也讓短影音與 AI 內容分走使用時間。模型假設省下的成本約三分之一留在公司，會員與單價年增則各被扣掉 0.5 個百分點，兩者都是假設。"
              "基準情境的營業利益率由 2026 年約三成升到 2032 年約四成。以 {wacc} 的折現率計算，現價需要 FY2028–FY2032 營業利益率達到 {imp}，模型只有 {mm}，所以現金流折現認為現價並不便宜。"
              "上檔來自同業比較。過去五年 Netflix 的股價營收比多半高於同業，2026 年降到 {own} 倍。我們假設它回升到 {rel} 倍：這是歷史中位 1.43 倍，再按 Netflix 明年成長低於同業往下調的結果。我們的解讀是市場把成長放慢當成長期降級；我們沒有直接證據證明溢價會回來。"
              "兩法平均得到目標價 {tp} 美元，評等{rate}。"),
    core="付費會員與 ARM 能否續增、廣告層能否放大，以及 AI 降低的內容成本有多少留在公司（而不是被內容供給暴增與使用時間流失抵掉）？",
    rate_note=_t("評等最弱的支撐是相對倍數 {rel} 倍，它由歷史推得，不是公司數據。分界是 {be} 倍，{side}。停在現行 {own} 倍時目標價 {otp} 美元（{ort}），1.00 倍時 {ntp} 美元（{nrt}），改用近四季成長讀法時 {ttp} 美元（{trt}）。"
                 "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}。{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_t("兩個算法方向相反。現金流折現 {up_dcf}，反映成長放慢與 {wacc} 的折現率；同業比較 {up_cmp}，大部分來自假設溢價回升。保守情境的加權目標價 {upC}，也是因為同業比較只看 2027 年營收、幾乎不隨情境改變；保守情境的現金流折現只有 {dcC} 美元（{dcCu}）。"),
    evid="2026 年第三季股東信：營收 128.7 億美元、營業利益 44.6 億美元；第四季指引營收 134.4 億、營業利益 35.0 億美元，模型已對齊。",
    risk="溢價不回來是最大的風險。侵蝕若比基準嚴重，會員與單價年增各被扣 1.5 個百分點，FY2032 訂閱營收少約 131 億美元。媒體報導 Netflix 取得 2030 與 2034 年世界盃美國轉播權，總額約 40 億美元，付款時程未揭露，尚未計入模型。",
    watch="2027-01 第四季財報。2027 年營收指引年增低於 10%、廣告指引低於 35 億美元，代表溢價回升的理由變弱；兩項都高於這個水準、觀看時數成長加快，則支持溢價回升。",
    scen_note="三情境只在三組輸入分化：廣告營收成長（FY2027 40%／30%／18%、FY2032 15%／12%／7%）、短影音與 AI 內容對會員與 ARM 年增的侵蝕（每年各 0／0.5／1.5 個百分點）、GenAI 內容成本節省的留存比例（60%／35%／10%）。同業比較腿按目標時點近四季營收計算，三情境差距小，所以三個情境目標價差距不大。",
    seg_skip_empty=True,
    seg_note="地區營收為公司報告的四區（UCAN、EMEA、LATAM、APAC，含廣告與避險損益）。FY2023A 的地區營收本模型未取（地區實績只收 2024 年起 11 季），圖中不畫 FY2023A（未取，不是營收為 0）；FY2023A 合併營收 33,723 百萬美元見表 5。",
    pend=["2025 年起各地區會員數與 ARM、各地區廣告營收未揭露：會員年增與地區廣告占比為 [Assumed]，FY2025 會員合計 326 百萬，與公司「超過 325M」的說法相符。",
          "GenAI 節省的內容成本金額未揭露：可節省比例（FY2032 10%）與留存比例為 [Assumed]。",
          "同業名單缺華納兄弟探索、Paramount Skydance、Roku、Comcast（收盤檔沒有）；Spotify 報表為歐元，歷史相對倍數程式的換匯表已收錄（2026-12-21，年增改用歐元口徑）。",
          "待判斷：相對倍數要不要假設回到歷史中位。成長比本版兩邊都用 2027 年前瞻營收成長；資料庫原讀法兩邊都用近四季成長，得到 1.65 倍。",
          "世界盃轉播權（2030、2034 年）的金額來自媒體報導，付款時程與收入未揭露，模型未計。無風險利率取共用檔 2026-12-02 的 5.08%，已逾期。"],
)
