# ADP（Automatic Data Processing）閱讀頁 v2.0 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/adp/dist 成品的儲存格並登錄來源格；
# 公司公告數字（KPI、指引、股利、收購）標明出處與標記。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i) for i in range(3)]
    fhc = [_m(K, "PL", "客戶資金利息", "L", i) for i in range(3)]
    return ("ADP 在本庫軟體地圖的「人資、薪酬與招聘平台」次產業，AI 方向為分歧：薪資、扣繳稅務與勞動法遵是受法規約束的必要流程，AI 不易取代處理本身；"
            "但 ADP 多數服務按受薪人數收費，AI 若減少白領人數，每客戶受薪人數、PEO 共同雇用員工數與代管的客戶薪資資金都會成長變慢。"
            f"模型把三條營收分開推導：情境 B 的每客戶受薪人數年增 {_m(K, 'Thesis', '每客戶受薪人數年增', 'G', B, d=1, pct=True)}（不含 AI 的基礎值 1%，公司 KPI 近三年 1–2%），"
            f"到 FY2033 人數侵蝕累積 {_m(K, 'Thesis', 'AI 侵蝕合計', 'L', B)} 百萬美元，AI 計價營收 {_m(K, 'Thesis', 'AI 計價營收', 'L', B)} 百萬美元；"
            f"AI 淨效果 A／B／C 為 {net[0]}／{net[1]}／{net[2]} 百萬美元。白領比例與 AI 減少率都沒有公開數據 [Assumed]。"
            f"客戶資金利息是另一個核心問題：FY2027E 占調整後 EBIT {_m(K, 'Recon', 'FY2027 客戶資金策略淨效果占調整後 EBIT', 'B', d=0, pct=True)}；"
            f"FY2033 情境 A／B／C（再投資利率 5.0%／4.25%／3.25%；基準 4.25% 已假設降息，低於公司說的新買入混合殖利率約 5.3%）為 {fhc[0]}／{fhc[1]}／{fhc[2]} 百萬美元。"
            f"市場給的價格高於模型（推論：市場把 ADP 的穩定性——連續 52 年調升股利、留存率約 92%——定價成溢價）：現價日 P/S 是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=2)} 倍，"
            f"高於近 18 季相對值的最高 {_m(K, 'Recon', 'ADP 對同業 P/S 相對值', 'D', d=2)}（中位 {_m(K, 'Recon', 'ADP 對同業 P/S 相對值', 'B', d=2)}）；"
            f"這個相對值上升主要是同業變便宜：同業 P/S 中位由 2022–2025 年約 8–10 倍跌到現價日 {_m(K, 'In', 'ps_peer', 'E', d=2)} 倍，ADP 自身 P/S 多在 5–6 倍（近 18 季最低 {_m(K, 'In', 'adp_ps_min', 'E', d=2)}、中位 {_m(K, 'In', 'adp_ps_med', 'E', d=2)}）。"
            f"模型採用的相對倍數係數 {_m(K, 'In', 'rel_mult', 'E', d=2)}（歷史 P/S 與 PSG 兩讀數的幾何平均）對應 ADP P/S {_m(K, 'In', 'ps_impl', 'E', d=2)} 倍，低於 ADP 自身 18 季最低；"
            "也就是同業比較假設 ADP 回到對同業的歷史折價，而不是回到自身的歷史估值 [Derived]。"
            f"反向 DCF：現價要成立，所需企業價值為模型情境 B 的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=2)} 倍；"
            f"換成 FY2029 起營收與營業利益等比例放大，須為情境 B 的 {_m(K, 'RevDCF', '現價隱含的營收倍數', 'B', d=2)} 倍。"
            "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法都低於現價。").format(**K.V)


def _why(K):
    return (f"命題變數對目標價的影響小：AI 白領減少率三情境加倍或歸零、再投資利率再降 100bp 或維持 5%，加權目標價都只移動幾個百分點（見敏感度）。"
            f"承重的是估值：相對倍數係數、β（只有一個來源）與終值方法；永續期 RONIC＝WACC，WACC {_m(K, 'Val', 'WACC（含敏感度調整）', 'B', d=2, pct=True)}。"
            f"調整後 EBIT 利益率 FY2027E {_m(K, 'PL', '調整後 EBIT 利益率', 'F', B, d=1, pct=True)}、FY2033E {_m(K, 'PL', '調整後 EBIT 利益率', 'L', B, d=1, pct=True)}，"
            f"核心部分依 FY2024–FY2026 的增量斜率延伸 [Assumed]；現價隱含 NTM 調整後 P/E {_m(K, 'Val', '現價隱含 P/E', 'B', d=1)} 倍。")


C = dict(
    dir="software_ai",
    name='ADP',
    title='ADP（Automatic Data Processing）',
    code='ADP',
    tk='ADP',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（另列公司調整後口徑；調整後 EBIT 不排除股票薪酬）",
    fy="會計年度到 6 月底（FY2027＝2026 年 7 月至 2027 年 6 月）。",
    px_src="Yahoo Finance 收盤（markets/invest_map/data/closes_extra_20261221_b2.csv，寫入模型 In 頁現價；尚未接上 AI 軟體地圖每週換價）",
    px_foot="markets/invest_map/data/closes_extra_20261221_b2.csv，已寫入模型",
    lede=lambda K: ("AI 減少白領人數對 ADP 的按人數計價是真的侵蝕、但金額不大；降息會壓縮客戶資金利息，也只移動幾個百分點。"
                    "評等由估值決定：現金流折現與回到歷史相對倍數的同業比較都低於現價，合為{rate}。").format(**K.V),
    thesis=_thesis,
    core="AI 減少白領人數會不會拖慢每客戶受薪人數的成長；降息下客戶資金利息還剩多少？",
    rate_note=lambda K: ("上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法同向；樂觀 {upA}、保守 {upC}。"
                         "{nsens} 項敏感度中有 {nfl} 項改變評等，{fl_sum}。").format(**K.V),
    why=_why,
    evid=("Q1 FY2027 財報：每客戶受薪人數年增 2%（FY2027 指引約 1%）、客戶資金收益率 3.6%（指引約 3.8%）（Interested-party）。"
          "2026-11 股利調升 12%、宣布收購 ZenBusiness（金額未揭露）（Verified）。"),
    risk=("看空最怕溢價維持：相對倍數維持現行相對值，評等改為中立；相對倍數取歷史高值貼近中立界線；若同業 P/S 的下跌是 AI 重估軟體、ADP 較不受影響，歷史折價可能不再適用。"
          "反向風險是降息更快或受薪人數轉負。"),
    watch=("Q2 FY2027 財報（約 2027-01 下旬）：每客戶受薪人數年增是否守住正值、客戶資金收益率是否續升；"
           "FY2028 指引（約 2027-07）；ZenBusiness 交割金額。"),
    pend=["按受薪人數計價的營收占比、受薪人口的白領比例、AI 減少率都未揭露，為 Assumed。",
          "客戶資金投資組合的逐年到期表未揭露，每年重新定價比例為 Assumed。",
          "β 只有 StockAnalysis 一個來源（Yahoo 顯示「--」）；token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
