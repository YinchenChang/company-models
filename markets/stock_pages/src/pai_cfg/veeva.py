# Veeva Systems 閱讀頁 v2.1 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/veeva/dist 成品的儲存格並登錄來源格；
# 公司公告數字（客戶承諾數、協議日期、AI 加價率）標明出處與標記。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _alt(K, prefix, fig="重點觀察"):
    r = K.s.find("Val", prefix, 0)
    v = K.s.N(fig, prefix + f"（Val!B{r}）", "Val", f"B{r}")
    return f"{v:,.0f} 美元（{K.U(v) * 100:+.0f}%）".replace("-", "−"), K.rating(K.U(v))


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i).replace("-", "−") for i in range(3)]
    return ("Veeva 賣軟體給藥廠，兩塊業務的方向不同。商業端的客戶關係系統按業務代表人數收費，藥廠若用 AI 減少業務代表，收費的人頭就變少；Salesforce 也回頭搶這塊生意。"
            "研發與品質端管理臨床、安全與法規文件，受法規約束，AI 代理也要用這些資料，所以比較穩。"
            f"模型把兩塊分開算：FY2033 商業訂閱 {_m(K, 'Thesis', '商業解決方案訂閱：含侵蝕與流失', 'L', B)} 百萬美元，其中少掉的業務代表吃掉 {_m(K, 'Thesis', 'AI 侵蝕：業務代表減少', 'L', B)}、"
            f"轉往 Salesforce 吃掉 {_m(K, 'Thesis', '競爭流失：轉往 Salesforce', 'L', B)}；研發與品質訂閱 {_m(K, 'Thesis', 'R&D 與品質訂閱：含侵蝕', 'L', B)}。"
            f"樂觀、基準、保守三個情境的 AI 淨效果是 {net[0]}／{net[1]}／{net[2]} 百萬美元，所以 AI 對 Veeva 是小影響，不是評等的主因。業務代表減少的速度與流失比例都沒有公開數據，是假設。"
            f"我們和市場的分歧在價格：Veeva 的股價營收倍數是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=1)} 倍，接近自己近 20 季的最高值 {_m(K, 'Recon', 'VEEV 對同業 P/S 相對值', 'D', d=1)} 倍；"
            f"模型假設溢價回到 {_m(K, 'In', 'rel_use', 'E', d=1)} 倍。現價要成立，企業價值得是模型的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=1)} 倍。"
            "目標價 {tp} 美元，相對最新收盤 {up}，評等{rate}。").format(**K.V)


def _rate(K):
    a, ra = _alt(K, "對照：相對倍數維持現況")
    b, rb = _alt(K, "對照：同業法除以含 RSU")
    v = K.s.N("重點觀察", "Comparable 目標價（Val!B7）", "Val", f"B{K.s.find('Val', 'Comparable 目標價', 0)}")
    d = K.s.N("重點觀察", "DCF 目標價（Val!B6）", "Val", f"B{K.s.find('Val', 'DCF 目標價', 0)}")
    fr = K.s.find("Val", "放空與中立的分界", 0)
    # 分界依最新收盤重算：加權目標價＝最新收盤 75% 所需的相對倍數
    use = K.s.N("重點觀察", f"採用的相對倍數（Val!C{fr}）", "Val", f"C{fr}")
    w = 0.5
    need = ((0.75 * K.px2 - w * d) / (1 - w)) / (v / use)
    return (f"把握低，{{rate}}只有現金流折現支撐：它單獨看是 {{up_dcf}}（{K.rating(K.U(d))}），同業比較單獨看是 {{up_cmp}}（{K.rating(K.U(v))}）。"
            f"最弱的一環是同業倍數的溢價：模型用 {use:.2f} 倍，到 {need:.2f} 倍就是中立，而現在是 {_m(K, 'Val', '現行相對倍數', 'B', d=2, fig='重點觀察')} 倍。"
            f"溢價維持現況時，目標價是 {a}，評等{ra}；除以稀釋股數（前版做法）是 {b}，評等{rb}。"
            f"股價低於 {K.tp / 0.75:,.0f} 美元就是中立。" "{nsens} 項敏感度有 {nfl} 項改變評等。").format(**K.V)


def _why(K):
    return (f"現價已經付了利潤率再升高的錢。非 GAAP 營業利益率近兩年持平在 {_m(K, 'PL', '非 GAAP 營業利益率', 'F', B, d=0, pct=True)} 左右，模型讓它升到 FY2033 的 {_m(K, 'PL', '非 GAAP 營業利益率', 'L', B, d=0, pct=True)}，仍撐不起現價。"
            f"股票薪酬當成費用後每股少 {_m(K, 'Val', '落差分解 1', 'B', d=0)} 美元。成長假設已貼著最新一季（商業 {_m(K, 'In', 'g_com_28', 'E', d=1, pct=True)}、研發與品質 {_m(K, 'In', 'g_rd_28', 'E', d=0, pct=True)}），評等仍是{{vrate}}。").format(**K.V)


C = dict(
    dir="software_ai",
    name='Veeva Systems',
    title='Veeva Systems',
    code='VEEV',
    tk='VEEV',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（另列 Non-GAAP）",
    fy="會計年度到 1 月底（FY2027＝2026 年 2 月至 2027 年 1 月）。",
    lede=lambda K: ("藥廠減少業務代表、Salesforce 搶客戶，在模型裡都有影響但金額不大；研發與品質訂閱照常成長。"
                    "評等{rate}來自估值，而且把握低：只有現金流折現支撐，同業比較單獨看是" + K.rating(K.U(K.s.N("摘要", "Comparable 目標價", "Val", f"B{K.s.find('Val', 'Comparable 目標價', 0)}"))) + "。").format(**K.V),
    thesis=_thesis,
    core="業務代表減少與 Salesforce 搶客戶造成的流失，研發與品質業務的成長補不補得回來？補回來之後，還夠不夠撐住現在的倍數溢價？",
    rate_note=_rate,
    why=_why,
    evid=("Q3 FY2027 財報與 10-Q（2026-12-03、12-04）：商業訂閱年增 13.9%、研發與品質 18.0%，都沒有放慢，對我們不利。"
          "前 20 大藥廠有 14 家承諾採用 Vault CRM（Interested-party）；Salesforce 稱部分大型客戶將改用它的產品。"),
    risk=("看空最怕溢價不回落。另有兩個不利我們的算法（手算近似，沒有進目標價）："
          "成長率在 FY2033 後分 5–10 年慢慢降到永續水準，目標價約高 6–12 美元，落在放空與中立的分界上下；用 5 家同業的 EV/EBIT 比，約 213–246 美元。"),
    watch=("2027 年 3 月上旬的 Q4 財報與 FY2028 指引。總營收年增若看到 18% 左右，或利潤率明顯加速，看空就站不住；"
           "商業訂閱守在 13% 以上還不夠，模型已經這樣假設。商業訂閱年增掉到個位數、更多大藥廠轉往 Salesforce，看空才有把握。"),
    pend=["CRM 營收與席位數、業務代表減少的量化證據都未揭露，席位占比與減少率是假設。",
          "Salesforce 流失比例（6 家未承諾者的營收占比）未揭露，是假設。",
          "FY2028 公司指引要到 2027 年 3 月上旬才公布；FY2028 市場共識未取得。",
          "token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
