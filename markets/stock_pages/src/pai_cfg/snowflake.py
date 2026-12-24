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


def _ing(K, key, col):
    r = next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == key)
    return K.s.N("重點觀察", f"{key}（In!{col}{r}）", "In", f"{col}{r}")


def _thesis(K):
    return (f"Snowflake 按用量收費，客戶在平台上跑越多 AI 工作，用量越大。產品營收已連續四季加速，Q3 FY27 年增 45%（公司公告）。"
            f"模型假設這股力道延續但逐年放慢：FY2028 產品營收 {_m(K, 'Seg', 'Product revenue（產品營收）', 'G', 1, k=0.01)} 億美元；到 FY2032，AI 相關營收 {_m(K, 'Seg', 'AI 營收增量', 'K', 1, k=0.01)} 億美元，占產品營收 {_pc(K, 'Seg', 'AI 營收占產品營收', 'K', 1)}，"
            f"扣掉被取代的核心用量 {_m(K, 'Seg', '核心侵蝕（B×e）', 'K', 1, k=0.01)} 億與推論成本 {_m(K, 'Seg', '推論成本（市場價；US$M）', 'K', 1, k=0.01)} 億，淨貢獻仍是正的。公司沒有單獨公布 AI 營收，占比是本模型的假設。"
            f"代價是 AI 用量的毛利較低，產品毛利率由 FY2027 的 {_pc(K, 'Seg', '產品毛利率（非 GAAP）', 'F', 1)} 降到 {_pc(K, 'Seg', '產品毛利率（非 GAAP）', 'K', 1)}。"
            f"市場給的價格要求更多：只看扣掉股票薪酬後的現金流，現價要成立，FY2032 營業利益率要到 {_pc(K, 'RevDCF', '現價隱含的 FY2032 EBIT 率', 'B')}，模型只有 {_pc(K, 'RevDCF', '情境 B FY2032E EBIT 率', 'B')}。"
            f"同業比較的相對倍數看未來 12 個月的成長差，本公司 {_in(K, 'g_ntm') * 100:.0f}% 對同業中位 {_in(K, 'pg_med') * 100:.0f}%；若改用過去四季的成長差，目標價是 {_alt(K, '對照：成長比改用過去四季', '命題')[0]}，{_alt(K, '對照：成長比改用過去四季', '命題')[1]}。{_edge(K, '美元')}。"
            "我們認同成長，和市場不同的是成長能留下多少利潤。兩種方法各半，目標價 {tp} 美元，相對最新收盤 {up}，評等{rate}。").format(**K.V)

def _edge(K, unit):
    """評等離分界的收盤價；已是放空時改寫成回到中立的條件。"""
    u = K.U(K.tp)
    if u < -0.25:
        return f"收盤回到 {K.F(K.tp / 0.75)} {unit}以下才回到中立"
    return f"收盤高於 {K.F(K.tp / 0.75)} {unit}就變放空" if u < 0.25 else f"收盤高於 {K.F(K.tp / 1.25)} {unit}就降為中立"


def _rate(K):
    a, ra = _alt(K, "對照：相對倍數維持現況")
    p, rp_ = _alt(K, "對照：相對倍數只用 P/S 讀數")
    z, rz = _alt(K, "對照：放回 Zscaler")
    lo, rlo = _alt(K, "對照：七家再拿掉一家，結果最低")
    hi, rhi = _alt(K, "對照：七家再拿掉一家，結果最高")
    v = lambda lab: K.s.N("重點觀察", lab, "Val", f"B{K.s.find('Val', lab, 0)}")
    med, dcf, cmp_ = v("同業中位 P/S（現價；主腿）"), v("DCF 目標價（情境加權"), v("Comparable 目標價（情境加權")
    g = lambda u: med * (2 * K.px2 * (1 + u) - dcf) / cmp_
    return (("還不能判斷：{rate}只是兩個極端的平均，只看現金流折現 {up_dcf}、只看同業比較 {up_cmp}。").format(**K.V) +
            f"最弱的輸入是同業中位股價營收比 {med:.1f} 倍，就是 Datadog 一家的倍數，低於 {g(-0.25):.1f} 倍是放空，高於 {g(0.25):.1f} 倍是買進。"
            f"再拿掉一家，由 {lo}、{rlo}，到 {hi}、{rhi}。最低是拿掉 CrowdStrike，它是 Zscaler 的收購方；放回 Zscaler 是 {z}，{rz}。"
            f"相對倍數只用 P/S 讀數是 {p}，{rp_}；維持現況是 {a}，{ra}。")


def _g28(K):
    lo = next(x["tp"] for x in K.s.sens_rows if x["key"] == "g_b28" and x["side"] == "低")
    r0, r1 = K.rating(K.U(K.tp)), K.rating(K.U(lo))
    return (f"FY2028 核心用量年增 {_in(K, 'g_b28') * 100:.0f}% 是參考 Q3 實績訂的假設，取低值 {_ing(K, 'g_b28', 'D') * 100:.0f}% 時目標價 {lo:,.0f} 美元，" + (f"評等仍是{r1}。" if r0 == r1 else f"評等變成{r1}。"))


def _why(K):
    return (f"成長快，留下的利潤少。兩種方法每股差 {_m(K, 'Val', 'Comparable 減 DCF（情境 B）', 'B')} 美元，其中 {_m(K, 'Val', '其中：股票薪酬', 'B')} 美元來自股票薪酬。"
            f"模型的 FY2028 GAAP 營業利益率是 {_pc(K, 'Recon', 'GAAP 營業利益率 FY2028', 'B')}；公司目標是第四季達到 GAAP 獲利，模型較保守。")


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
    lede=lambda K: "還不能判斷。AI 工作讓產品營收連四季加速，但轉售推論壓低毛利率，股票薪酬仍占營收很大一塊。只看同業比較是 {cmp} 美元，只看現金流折現是 {dcf} 美元，{rate}只是兩個極端的平均；而同業比較又取決於 Datadog 一家的倍數。".format(**K.V),
    thesis=_thesis,
    core="AI 帶來的用量，扣掉推論成本、被取代的核心用量與股票薪酬之後，能留下多少利潤？",
    rate_note=_rate,
    why=_why,
    evid=lambda K: ("Q3 FY27 財報（2026-12-02，公司公告）：產品營收 16.8 億美元、年增 45%。"
                    f"FY2027 產品營收指引上調到 62.3 億美元（Interested-party），模型 {_m(K, 'Recon', '產品營收（US$M）', 'B', k=0.01, d=1)} 億。"
                    "股票薪酬相關費用占營收一年內由 37% 降到 27%，GAAP 營業利益率由 −27% 改善到 −13%。"),
    risk=("往下：用量放慢、毛利率再降，或同業倍數下跌。往上：公司真的達到 GAAP 獲利。"
          "財務長 2026 年 12 月由內部接任（8-K，2026-12-02），獲利目標是前任提出的。"),
    watch=("Q4 FY27 財報與 FY2028 指引（約 2027 年 2 月下旬）：FY2028 產品營收年增能否在 33% 以上；毛利率是否止跌。"
           "已觸發兩條警戒：Q3 毛利率 72.6%（警戒 74%）、剩餘履約義務年增 21%（警戒 25%）。"),
    scen_note="三情境差在 AI 工作負載、核心被替代、轉售加成與股票薪酬占比。",
    pend=[_g28,
          "本公司財報後的賣方共識沒有找到，未來 12 個月成長用本模型基準情境；Cloudflare、CrowdStrike、Palantir 三家同業的共識頁早於最近一次財報。",
          "公司沒有單獨公布 AI 營收，核心與 AI 的拆分是假設。",
          "AI Credit 計價切換的生效日各來源互相矛盾，影響 AI 營收認列口徑。",
          "token 價格路徑待 AI供應鏈 登錄；推論成本以 Tokenomics 快照市場價為準。",
          "股票薪酬照最近一年的實際邊際推估，沒有直接採用公司的 GAAP 獲利目標；採用較低的路徑時，見敏感度。"],
)
