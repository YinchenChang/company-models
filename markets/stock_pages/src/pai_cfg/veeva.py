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
            f"我們和市場的分歧在價格：Veeva 的股價營收倍數是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=1)} 倍，已經超過自己近 20 季的最高值 {_m(K, 'Recon', 'VEEV 對同業 P/S 相對值', 'D', d=1)} 倍；"
            f"模型把過去的溢價和未來一年的成長差距各算一次再平均，假設溢價回到 {_m(K, 'In', 'rel_use', 'E', d=1)} 倍。現價要成立，企業價值得是模型的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=1)} 倍。"
            "目標價 {tp} 美元，相對最新收盤 {up}，評等{rate}。").format(**K.V)


def _rate(K):
    t, rt = _alt(K, "對照：成長比兩邊都改用過去四季")
    q, rq = _alt(K, "對照：只用 P/S 歷史讀數")
    v = K.s.N("重點觀察", "Comparable 目標價（Val!B7）", "Val", f"B{K.s.find('Val', 'Comparable 目標價', 0)}")
    d = K.s.N("重點觀察", "DCF 目標價（Val!B6）", "Val", f"B{K.s.find('Val', 'DCF 目標價', 0)}")
    fr = K.s.find("Val", "放空與中立的分界", 0)
    use = K.s.N("重點觀察", f"採用的相對倍數（Val!C{fr}）", "Val", f"C{fr}")
    need = ((0.75 * K.px2 - 0.5 * d) / 0.5) / (v / use)      # 分界依最新收盤重算
    return (f"把握低，評等會隨成長率用哪一段期間而變。Veeva 和同業都用未來 12 個月（{_m(K, 'In', 'g_own', 'E', d=1, pct=True, fig='重點觀察')} 對同業中位 {_m(K, 'In', 'pg_med', 'E', d=1, pct=True, fig='重點觀察')}）時，評等是{{rate}}；"
            f"兩邊都改用過去四季，目標價是 {t}，評等{rt}。完全不看成長、只用過去的股價營收倍數是 {q}，評等{rq}。同業成長率是資料商整理的賣方共識，不是公司數字。"
            f"相對倍數的分界在 {need:.2f} 倍，模型用 {use:.2f} 倍，現在是 {_m(K, 'Val', '現行相對倍數', 'B', d=2, fig='重點觀察')} 倍。"
            f"現金流折現單獨看是 {{up_dcf}}（{K.rating(K.U(d))}），同業比較單獨看是 {{up_cmp}}（{K.rating(K.U(v))}）。"
            f"股價高於 {K.tp / 0.75:,.0f} 美元就是放空。" "{nsens} 項敏感度有 {nfl} 項改變評等。").format(**K.V)


def _lede(K):
    t, rt = _alt(K, "對照：成長比兩邊都改用過去四季", "摘要")
    s = "藥廠減少業務代表、Salesforce 搶客戶，在模型裡都有影響但金額不大；研發與品質訂閱照常成長。目標價低於現價是因為估值。"
    r = K.V["rate"]
    return s + (f"評等{r}的把握低：同業比較的成長率改用過去四季，評等就變成{rt}（{t}）。" if rt != r else f"評等{r}；同業比較的成長率改用過去四季，評等不變（{t}）。")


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
    lede=_lede,
    thesis=_thesis,
    core="業務代表減少與 Salesforce 搶客戶造成的流失，研發與品質業務的成長補不補得回來？補回來之後，還夠不夠撐住現在的倍數溢價？",
    rate_note=_rate,
    why=_why,
    evid=("Q3 FY2027 財報與 10-Q（2026-12-03、12-04）：商業訂閱年增 13.9%、研發與品質 18.0%，都沒有放慢。"
          "前 20 大藥廠有 14 家承諾採用 Vault CRM（Interested-party）；Salesforce 稱部分大型客戶將改用它的產品。"),
    risk=("風險在兩側。往下：同業未來成長比共識快，評等就變放空。往上：現在的溢價維持不變。"
          "成長率在 FY2033 後分 5–10 年慢慢降，目標價約再高 6–12 美元（手算，未進目標價）。"),
    watch=("2027 年 3 月上旬的 Q4 財報與 FY2028 指引。總營收年增若看到 18% 左右，或利潤率明顯加速，評等往上修；"
           "商業訂閱年增掉到個位數、更多大藥廠轉往 Salesforce，評等就往放空修。"),
    pend=["CRM 營收與席位數、業務代表減少的量化證據都未揭露，席位占比與減少率是假設。",
          "Salesforce 流失比例（6 家未承諾者的營收占比）未揭露，是假設。",
          "FY2028 公司指引要到 2027 年 3 月上旬才公布；Veeva 自己的 FY2028 市場共識未取得，用模型情境 B。同業共識是 2026 年 10 到 12 月的頁面，ServiceNow 是 2 月。",
          "token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
