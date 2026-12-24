# Snowflake 閱讀頁 v2.2 設定。模型數字一律以 K.s.N 讀 software_ai/snowflake/dist 成品的儲存格並登錄來源格；
# 公司公告數字標明出處與標記；金額單位統一為億美元。換一種做法的評等由 K.rating 依最新收盤即時判定，不寫死。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, k=1.0):
    r = K.s.find(sh, prefix, nth)
    return f"{K.s.N(fig, prefix.rstrip('（：') + f'（{sh}!{col}{r}）', sh, f'{col}{r}') * k:,.{d}f}".replace("-", "−")


def _pc(K, sh, prefix, col, nth=0, fig="命題", d=0):
    return _m(K, sh, prefix, col, nth, fig, d, 100.0) + "%"


def _alt(K, prefix, fig="重點觀察"):
    r = K.s.find("Val", prefix, 0)
    v = K.s.N(fig, prefix + f"（Val!B{r}）", "Val", f"B{r}")
    return f"{v:,.0f} 美元（{K.U(v) * 100:+.0f}%）".replace("-", "−"), K.rating(K.U(v))


def _in(K, key):
    r = next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == key)
    return K.s.N("重點觀察", f"{key}（In!E{r}）", "In", f"E{r}")


def _thesis(K):
    return (f"Snowflake 按用量收費，客戶在平台上跑越多 AI 工作，用量越大。產品營收已連續四季加速，Q3 FY27 年增 45%（公司公告）。"
            f"模型假設這股力道延續但逐年放慢：FY2028 產品營收 {_m(K, 'Seg', 'Product revenue（產品營收）', 'G', 1, k=0.01)} 億美元；到 FY2032，AI 相關營收 {_m(K, 'Seg', 'AI 營收增量', 'K', 1, k=0.01)} 億美元，占產品營收 {_pc(K, 'Seg', 'AI 營收占產品營收', 'K', 1)}，"
            f"扣掉被取代的核心用量 {_m(K, 'Seg', '核心侵蝕（B×e）', 'K', 1, k=0.01)} 億與推論成本 {_m(K, 'Seg', '推論成本（市場價；US$M）', 'K', 1, k=0.01)} 億，淨貢獻仍是正的。公司沒有單獨公布 AI 營收，占比是本模型的假設。"
            f"代價是 AI 用量的毛利較低，產品毛利率由 FY2027 的 {_pc(K, 'Seg', '產品毛利率（非 GAAP）', 'F', 1)} 降到 {_pc(K, 'Seg', '產品毛利率（非 GAAP）', 'K', 1)}。"
            f"市場給的價格要求更多：只看扣掉股票薪酬後的現金流，現價要成立，FY2032 營業利益率要到 {_pc(K, 'RevDCF', '現價隱含的 FY2032 EBIT 率', 'B')}，模型只有 {_pc(K, 'RevDCF', '情境 B FY2032E EBIT 率', 'B')}。"
            "我們認同成長，和市場不同的是成長能留下多少利潤。兩種方法各半，目標價 {tp} 美元，相對最新收盤 {up}，評等{rate}。").format(**K.V)


def _rate(K):
    a, ra = _alt(K, "對照：相對倍數維持現況")
    b, rb = _alt(K, "對照：不乘相對倍數")
    c, rc = _alt(K, "對照：同業法除以稀釋股數")
    g = _in(K, "g_b28")
    return (f"把握低。最弱的一環是 FY2028 核心用量年增 {g * 100:.0f}%，這是參考 Q3 實績訂的假設，公司還沒給指引；降到 25% 左右，評等就變放空。"
            "{rate}是同業比較 {up_cmp} 與現金流折現 {up_dcf} 的平均。"
            f"換做法都更低：相對倍數維持現況是 {a}，評等{ra}；直接用同業中位倍數是 {b}，評等{rb}；除以稀釋股數是 {c}，評等{rc}。"
            f"股價高於 {K.tp / 0.75:,.0f} 美元就是放空。").format(**K.V)


def _why(K):
    return (f"成長快，留下的利潤少。兩種方法每股差 {_m(K, 'Val', 'Comparable 減 DCF（情境 B）', 'B')} 美元，其中 {_m(K, 'Val', '其中：股票薪酬', 'B')} 美元來自股票薪酬。"
            f"模型的 FY2028 GAAP 營業利益率是 {_pc(K, 'Recon', 'GAAP 營業利益率 FY2028', 'B')}；公司目標是第四季單季達到 GAAP 獲利（含利息收入），模型比公司保守。")


C = dict(
    dir="software_ai",
    name='Snowflake',
    title='Snowflake',
    code='SNOW',
    tk='SNOW',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（損益表為非 GAAP 口徑；GAAP 營業利益與 EPS 為參考列）",
    fy="會計年度到 1 月底（FY2027＝2026 年 2 月至 2027 年 1 月）。",
    lede=lambda K: "AI 工作讓產品營收連四季加速，但轉售推論壓低毛利率，股票薪酬仍占營收很大一塊。同業比較高於現價，現金流折現遠低於現價，平均後是{rate}，離放空的分界很近，把握低。".format(**K.V),
    thesis=_thesis,
    core="AI 帶來的用量，扣掉推論成本、被取代的核心用量與股票薪酬之後，能留下多少利潤？",
    rate_note=_rate,
    why=_why,
    evid=lambda K: ("Q3 FY27 財報（2026-12-02，公司公告）：產品營收 16.8 億美元、年增 45%。"
                    f"FY2027 產品營收指引上調到 62.3 億美元（Interested-party），模型是 {_m(K, 'Recon', '產品營收（US$M）', 'B', k=0.01, d=1)} 億。"
                    "股票薪酬相關費用占營收一年內由 37% 降到 27%，GAAP 營業利益率由 −27% 改善到 −13%。"),
    risk=("往下：用量放慢、AI 轉售再壓低毛利率，或同業倍數下跌，都會變放空。往上：公司真的達到 GAAP 獲利。"
          "財務長在 2026 年 12 月更換，由內部人選接任（8-K，2026-12-02），獲利目標是前任提出的。"),
    watch=("Q4 FY27 財報與 FY2028 指引（約 2027 年 2 月下旬）：FY2028 產品營收年增能否在 33% 以上；毛利率是否止跌；新財務長是否重申 GAAP 獲利目標。"
           "兩條警戒線已經觸發：Q3 毛利率 72.6%（警戒 74%）、剩餘履約義務年增 21%（警戒 25%）。"),
    scen_note="三情境差在 AI 工作負載、核心被替代、轉售加成與股票薪酬占比。",
    pend=["公司沒有單獨公布 AI 營收，核心與 AI 的拆分是假設。",
          "AI Credit 計價切換的生效日各來源互相矛盾，影響 AI 營收認列口徑。",
          "token 價格路徑待 AI供應鏈 登錄；推論成本以 Tokenomics 快照市場價為準。",
          "股票薪酬照最近一年的實際邊際推估，沒有直接採用公司的 GAAP 獲利目標；採用較低的路徑時，見敏感度。"],
)
