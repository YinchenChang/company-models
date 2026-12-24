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
    rel, dcf, cmp_ = I("採用的相對倍數", "cm_adj"), V("現金流折現目標價（情境加權）", "DCF 目標價（情境加權"), V("同業比較目標價（情境加權）", "Comparable 目標價（P/S 主腿；情境加權")
    alt = V("對照：相對倍數 1.00 的加權目標價", "對照：相對倍數用規格退路值 1.00")
    be = calc("命題", "升為買進所需的相對倍數", rel * (2 * 1.25 * s.px2 - dcf) / cmp_, "（2 x 1.25 x 最新收盤 − 現金流折現）÷ 同業比較 x 相對倍數")
    gm = next(i for i in sorted(s.idx["Seg"]) if i > 38 and str(s.idx["Seg"][i].get("A", "")).startswith("核心營收（FY2025 合併可比基期"))
    c26, c27 = N("核心營收 FY2026E（情境 B）", "Seg", f"E{gm}"), N("核心營收 FY2027E（情境 B）", "Seg", f"F{gm}")
    ai = [N(f"AI 淨效果 FY2032E 情境 {k}", "Seg", f"K{j}") for k, j in zip("ABC", [i for i in sorted(s.idx["Seg"]) if str(s.idx["Seg"][i].get("A", "")).startswith("AI 淨效果（新服務")])]
    case = lambda key, side=None: next((r for r in s.sens_rows if r["key"] == key and (side is None or r["side"] == side)), None)
    cslo, bhi = case("cs", "低"), case("beta_raw", "高")
    U = lambda tp: spct(tp / s.px2 - 1, 0)
    side = "目前採用值高於分界，所以評等靠這一項撐住" if rel >= be else "目前採用值低於分界，所以還差一點才到買進"
    return dict(K.V, hg=pct(I("人力服務量成長", "hg"), 0), rg=pct(I("每工時價格成長", "rg"), 0), gm=pct(I("媒體與商務毛額成長", "gm"), 0), rel=f"{rel:.2f}", be=f"{be:.2f}", side=side, alt=K.F(alt), aup=U(alt), art=rating(alt / s.px2 - 1),
                imp=pct(R("現價隱含的 FY2032 營業利益率", "現價隱含的 FY2032 營業利益率"), 1), mm=pct(R("情境 B FY2032E 營業利益率", "情境 B FY2032E 營業利益率"), 1),
                med=f"{V('同業中位 P/S', '同業中位數 P/S'):.2f}", own=f"{V('現行 P/S ÷ 同業中位', '現行 P/S ÷ 同業中位'):.2f}",
                g27=pct(calc("命題", "核心營收年增 FY2027E", c27 / c26 - 1, "Seg 頁核心營收 FY2027E ÷ FY2026E − 1"), 1),
                aiA=f"{ai[0] / 1000:+.1f}".replace("-", "−"), aiBn=f"{-ai[1] / 1000:.1f}", aiC=f"{ai[2] / 1000:+.1f}".replace("-", "−"), aiB=f"{ai[1] / 1000:+.1f}".replace("-", "−"),
                cstp=K.F(cslo["tp"]), csrt=rating(cslo["tp"] / s.px2 - 1), btp=K.F(bhi["tp"]), brt=rating(bhi["tp"] / s.px2 - 1))


def _t(t):
    return lambda K: t.format(**_x(K))


C = dict(
    dir="software_ai",
    name='Omnicom',
    title='Omnicom 宏盟',
    code='OMC',
    tk='OMC',
    un='美元',
    mu="百萬美元",
    gaap="美國 GAAP",
    fy="會計年度＝日曆年；2025-11-26 併入 Interpublic（IPG），FY2026 起為合併後數字。",
    lede=_t("評等{rate}，但取決於一個估值輸入。現金流折現 {up_dcf}、同業比較 {up_cmp}，兩個算法方向相反。相對倍數用自身歷史的 {rel} 倍時目標價 {tp} 美元（{up}，{rate}）；用不調整的 1.00 倍時 {alt} 美元（{aup}，{art}）。"),
    thesis=_t("Omnicom 的營收分成兩塊：按人力計價的服務費，以及自己買進媒體再賣給客戶的媒體與商務營收。"
              "2026 年第三季核心有機成長 7.2%（公司公告，有立場的一方），主力是媒體這一塊；服務費則面臨 AI 取代創意與製作工時，以及客戶收回自製。"
              "模型讓核心營收在 FY2027 只成長 {g27}，低於最近一季，因為我們只假設人力服務量每年增 {hg}、價格增 {rg}、媒體與商務增 {gm}（都是假設），AI 還會讓 FY2032 淨營收比沒有 AI 時少 {aiBn} 十億美元。"
              "這是成長變慢，不是營收下降。利潤則受惠於合併 Interpublic（IPG）的成本綜效，公司目標到 2028 年 15 億美元，模型只計一部分。"
              "現價隱含 FY2032 營業利益率 {imp}，模型基準情境是 {mm}；我們的解讀是市場認為綜效與自動化省下的成本大多留不住，而我們假設自動化省下的成本留得住六成、2026 年後新增的綜效實現七成五，所以現金流折現 {up_dcf}。"
              "同業比較看法相反：四家同業的中位股價營收比只有 {med} 倍，而 Omnicom 現在是同業中位的 {own} 倍。"
              "我們改用自身歷史的 {rel} 倍。歷史大多來自併購 IPG 之前，口徑是否可比要先確認：併購後的兩個讀數改用兩家公司合併營收重算後是 1.65 與 1.40，落在併購前 0.99 到 1.66 的範圍內，因此大致可比；但各家毛額營收的定義不同，三家同業也只有半年資料。"
              "兩法平均得到目標價 {tp} 美元，評等{rate}。"),
    core="AI 讓創意與製作的人力變少、客戶改用平台工具後，合併 IPG 的規模與資料能否用媒體與商務營收補回人力服務的流失？",
    rate_note=_t("評等最弱的支撐是相對倍數 {rel} 倍，它借用自身歷史，不是公司數據。分界是 {be} 倍，{side}；用 1.00 倍時目標價 {alt} 美元、評等{art}。"
                 "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}；樂觀 {upA}、保守 {upC}。{nsens} 項敏感度中 {nfl} 項改變評等。"),
    why=_t("上檔幾乎全部來自現金流折現，它依賴 FY2032 營業利益率 {mm}，高於現價隱含的 {imp}。其中自動化省下的人力成本有六成留在公司是假設，只留三成時目標價 {cstp} 美元（{csrt}）；β 取 1.0 時 {btp} 美元（{brt}）。"),
    evid="2026 年第三季財報（公司公告，2026-10-22）：核心有機成長前三季依序為 3.9%、6.1%、7.2%。合併綜效目標 2026、2027、2028 年為 9、13、15 億美元。同業 WPP 前三季淨營收年減 3.9%（6-K）。",
    risk=_t("AI 侵蝕比模型快：保守情境 FY2032 AI 淨效果 {aiC} 十億美元，基準是 {aiB}。整合也有人事風險：公司 2026-12-15 公告，原 IPG 執行長辭去共同總裁兼共同營運長，留任董事（8-K）。"),
    watch="2027-02 第四季財報。核心有機成長維持 5% 以上、綜效反映在利益率，代表我們對成長太保守；有機成長跌回 3% 以下、員工數下降而核心營收持平，代表侵蝕較快。第四季營運資金是否回流也會影響現金流折現。",
    scen_note=_t("三情境差在自動化比例、價格保留率、新服務、客戶自製流失與媒體淨效果；FY2032 AI 淨效果樂觀、基準、保守為 {aiA}、{aiB}、{aiC} 十億美元。"),
    pend=["公司不揭露計費工時、時薪、自營媒體毛利與 AI 營收。時薪由營收與員工數反推（Derived）；自動化比例、價格保留率、新服務、自製流失、媒體淨效果與加成皆為 Assumed。",
          "同業 P/S 的分母都是毛額營收，但各家毛額對淨營收的差距不同，口徑只近似可比。相對倍數的歷史有效點只有 10 點，未達規格的 12 點；本版仍採用歷史中位並列出 1.00 倍的結果，是否維持 12 點門檻待專案負責人決定。無風險利率日期 2026-12-02 逾期。",
          "自營媒體的毛利加成與增量銷管（10%、1%）都是 Assumed；公司若揭露自營媒體毛額與費用，要回頭校準。",
          "FY2025 合併可比基期是公司自編的 OMC＋IPG 算術加總，未依 S-X Article 11 編製。",
          "第四季營運資金回流比例 0.83 是假設：前三季流出中約 3.9 億美元是支付遣散費，不屬季節性。或有對價負債與第三季法說逐字稿未查。"],
)
