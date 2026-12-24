# MongoDB 閱讀頁 v2.1 設定。模型數字一律以 K.s.N 讀 software_ai/mongodb/dist 成品的儲存格並登錄來源格；
# 公司公告數字標明出處與標記。換一種做法的評等由 K.rating 依最新收盤即時判定，不寫死。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, k=1.0):
    r = K.s.find(sh, prefix, nth)
    return f"{K.s.N(fig, prefix.rstrip('（：') + f'（{sh}!{col}{r}）', sh, f'{col}{r}') * k:,.{d}f}"


def _pc(K, sh, prefix, col, nth=0, fig="命題", d=0):
    return _m(K, sh, prefix, col, nth, fig, d, 100.0) + "%"


def _alt(K, prefix, fig="重點觀察"):
    r = K.s.find("Val", prefix, 0)
    v = K.s.N(fig, prefix + f"（Val!B{r}）", "Val", f"B{r}")
    return f"{v:,.0f} 美元（{K.U(v) * 100:+.0f}%）".replace("-", "−"), K.rating(K.U(v))


def _ing(K, key, col="E"):
    r = next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == key)
    return K.s.N("待補", f"{key}（In!{col}{r}）", "In", f"{col}{r}")


def _ps(K):
    own = _m(K, "Val", "MongoDB 自身 P/S", "B", d=1)
    use = _m(K, "Val", "套用 P/S", "C", d=1)
    med = _m(K, "Val", "同業中位 P/S（現價；主腿）", "B", d=1)
    return own, use, med


def _thesis(K):
    own, use, med = _ps(K)
    return (f"MongoDB 的雲端資料庫 Atlas 按用量收費，AI 應用要存資料、做檢索，用量就會增加。最新一季 Atlas 營收年增 29%（公司公告）。"
            f"模型假設這個趨勢延續：FY2032 AI 相關營收 {_m(K, 'PL', 'AI 工作負載營收（命題子列）', 'K')} 百萬美元，占 Atlas 的 {_pc(K, 'Seg', 'AI 營收占 Atlas-related 營收', 'K', 1)}；"
            f"扣掉被 AI 代理取代的核心用量 {_m(K, 'Seg', '核心侵蝕（B×e）', 'K', 1)} 與推論成本 {_m(K, 'Seg', '推論成本（市場價；US$M）', 'K', 1)}，淨貢獻是正的。公司沒有單獨公布 AI 營收，這個占比是本模型的假設。"
            f"市場目前給 MongoDB {own} 倍營收，同業中位是 {med} 倍；可能的原因之一是執行長更替後的折價（推論）。模型假設倍數在 12 個月內回到 {use} 倍，也就是自己過去對同業的平均折價，這是和市場最大的分歧。"
            "反過來，若只看扣掉股票薪酬後的現金流，現價要成立，"
            f"FY2032 營業利益率要到 {_pc(K, 'RevDCF', '現價隱含的 FY2032 EBIT 率', 'B')}，模型只有 {_pc(K, 'RevDCF', '情境 B FY2032E EBIT 率', 'B')}。"
            "兩種方法各半，目標價 {tp} 美元，相對最新收盤 {up}，評等{rate}。").format(**K.V)


def _rate(K):
    own, use, med = _ps(K)
    r = K.s.find("Val", "對照：相對倍數維持現況", 0)
    ua = K.U(K.s.N("重點觀察", "相對倍數維持現況", "Val", f"B{r}"))
    a, ra = _alt(K, "對照：相對倍數維持現況")
    near = f"，就在放空的分界上（上檔 {ua * 100:.1f}%，分界 −25%）".replace("-", "−") if abs(ua + 0.25) < 0.01 else ""
    b, rb = _alt(K, "對照：同業法除以稀釋股數")
    lo, rlo = _alt(K, "對照：五家同業拿掉一家，結果最低")
    hi, rhi = _alt(K, "對照：五家同業拿掉一家，結果最高")
    u0 = K.U(K.tp)
    edge = (f"收盤低於 {K.tp / 1.25:,.0f} 美元才是買進，高於 {K.tp / 0.75:,.0f} 美元是放空" if -0.25 <= u0 < 0.25
            else f"收盤高於 {K.tp / 1.25:,.0f} 美元就降為中立" if u0 >= 0.25 else f"收盤回到 {K.tp / 0.75:,.0f} 美元以下才回到中立")
    return (f"最弱的輸入是股價營收倍數由 {own} 倍升到 {use} 倍，依據是自己過去 20 季的平均折價，還沒有發生。"
            f"倍數維持現況時是 {a}，{ra}{near}。"
            f"同業中位 {med} 倍就是五家裡 Datadog 一家的倍數，拿掉任一家，結果在 {lo}、{rlo}，到 {hi}、{rhi}之間。"
            f"同業比較除以稀釋股數是 {b}，{rb}。{edge}。" "{nsens} 項敏感度有 {nfl} 項改變評等。").format(**K.V)


def _why(K):
    return (f"營運假設不激進：FY2027 營收 {_m(K, 'PL', '營收', 'F')} 百萬美元，略高於公司指引；FY2028 年增 {_pc(K, 'PL', '營收年增率', 'G')}，接近公司 20% 以上的中期目標，之後逐年放慢。"
            f"非 GAAP 營業利益率由 {_pc(K, 'PL', '營業利益率', 'F')} 升到 FY2032 的 {_pc(K, 'PL', '營業利益率', 'K')}；訂閱毛利率由 {_pc(K, 'Seg', '訂閱毛利率（非 GAAP）', 'F', 1, d=1)} 降到 {_pc(K, 'Seg', '訂閱毛利率（非 GAAP）', 'K', 1, d=1)}。爭議在倍數，不在營運。"
            "兩法差很遠：現金流折現 {up_dcf}，同業比較 {up_cmp}。").format(**K.V)


C = dict(
    dir="software_ai",
    name='MongoDB',
    title='MongoDB',
    code='MDB',
    tk='MDB',
    un='美元',
    mu="百萬美元",
    gaap="損益表為公司 non-GAAP 口徑；現金流折現扣股票薪酬（另列美國 GAAP 參考）",
    fy="會計年度到 1 月底（FY2027＝2026 年 2 月至 2027 年 1 月）。",
    lede=lambda K: ("AI 應用帶動 Atlas 用量，營運面站得住；但評等{rate}靠的是股價倍數由 " + _ps(K)[0] + " 倍回升到 " + _ps(K)[1]
                    + " 倍。同業比較遠高於現價，扣掉股票薪酬的現金流折現遠低於現價，結果是兩個極端的平均，把握低。").format(**K.V),
    thesis=_thesis,
    core="AI 應用帶來的資料儲存與檢索用量，能不能讓市場願意把 MongoDB 的倍數拉回過去的水準？",
    rate_note=_rate,
    why=_why,
    evid=("Q3 FY27 財報（2026-12-01，公司公告）：營收年增 24%、Atlas 年增 29%，FY2027 營收指引上調到 3,055–3,060 百萬美元（Interested-party）。"
          "執行長 9 月離任，由前任暫代。"),
    risk=("倍數可能不回升：現在的折價也許反映成長輸給同業，而不只是執行長更替。股票薪酬扣掉之後利潤很薄；核心用量若被 AI 代理取代，價值會再下修。"),
    watch=("Q4 FY27 財報（約 2027 年 3 月）：Atlas 年增是否守在 25% 以上，跌破 20% 表示倍數回升的理由消失；FY2028 指引年增是否在 20% 以上；永久執行長人選；"
           "折價若是靠同業下跌縮小，目標價會跟著降。"),
    pend=["公司沒有單獨公布 AI 營收，核心與 AI 的拆分是假設；Tokenomics 沒有嵌入與重排序任務的價格，以推理聊天作上界代理。",
          "賣方共識與目標價是財報前的讀數，已逾期。",
          lambda K: f"模型 FY2027 自由現金流 {_m(K, 'PL', '公司口徑自由現金流', 'F')} 百萬美元，已計入前九個月營運資金淨流入 5.4 百萬美元（10-31 財報現金流量表）；之後每增加 1 美元營收，假設營運資金流出 {_ing(K, 'fc_wc') * 100:.0f}%。",
          "Firebolt 併購（2026-11-16 交割）：約 164 百萬美元淨付現已從現金扣除，營收貢獻未揭露、未計入。",
          "模型的 Q4 營收高於公司指引上緣，因為 Q3 實績也高於指引；改到指引附近時目標價略降，見敏感度。"],
)
