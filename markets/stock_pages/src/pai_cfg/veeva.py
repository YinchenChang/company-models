# Veeva Systems 閱讀頁 v2.0 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/veeva/dist 成品的儲存格並登錄來源格；
# 公司公告數字（客戶承諾數、協議日期、AI 加價率）標明出處與標記。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i) for i in range(3)]
    return ("Veeva 在本庫軟體地圖的「垂直軟體與專業資訊」次產業，AI 方向為分歧：商業端按業務代表等使用者席位收費，生技醫藥若用 AI 減少業務代表，計價基礎縮小；"
            "R&D 與品質端（臨床、安全、品質、法規文件）是受法規約束的系統紀錄，AI 代理要讀寫這些資料，是垂直護城河。"
            f"模型把兩條分開推導：情境 B 的 FY2033 商業訂閱 {_m(K, 'Thesis', '商業解決方案訂閱：含侵蝕與流失', 'L', B)} 百萬美元，其中業務代表減少的累積損失 {_m(K, 'Thesis', 'AI 侵蝕：業務代表減少', 'L', B)}、"
            f"轉往 Salesforce 的競爭流失 {_m(K, 'Thesis', '競爭流失：轉往 Salesforce', 'L', B)}（非 AI）；R&D 與品質訂閱 {_m(K, 'Thesis', 'R&D 與品質訂閱：含侵蝕', 'L', B)}。"
            f"AI 淨效果 A／B／C 為 {net[0]}／{net[1]}／{net[2]} 百萬美元，情境 C 才明顯；業務代表減少率與 Salesforce 流失比例都沒有公開數據 [Assumed]。"
            f"市場給的價格遠高於模型（推論：市場把 Veeva 當成長與利潤率都能維持的垂直平台）：現價日 P/S 是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=2)} 倍，"
            f"高於模型採用的相對倍數係數 {_m(K, 'In', 'rel_mult', 'E', d=2)} 倍（近 20 季 P/S 與 PSG 兩讀數的幾何平均，是合成值）；"
            f"單看 P/S，近 20 季相對值中位 {_m(K, 'Recon', 'VEEV 對同業 P/S 相對值', 'B', d=2)}、最高 {_m(K, 'Recon', 'VEEV 對同業 P/S 相對值', 'D', d=2)}，現行值已接近歷史高點。"
            f"反向 DCF：現價要成立，所需企業價值為模型情境 B 的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=2)} 倍；"
            f"換成 FY2029 起營收與營業利益等比例放大，須為情境 B 的 {_m(K, 'RevDCF', '現價隱含的營收倍數', 'B', d=2)} 倍。"
            "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法都低於現價。").format(**K.V)


def _why(K):
    return (f"命題變數對目標價的影響小：業務代表減少率三情境加倍或歸零、Salesforce 流失加倍或歸零，加權目標價都只移動幾個百分點（見敏感度）。"
            f"承重的是估值：股票薪酬依規格費用化（落差分解中股票薪酬占 {_m(K, 'Val', '落差分解 1', 'B', d=2)} 美元／股），"
            f"永續期 RONIC＝WACC，WACC {_m(K, 'Val', 'WACC（含敏感度調整）', 'B', d=2, pct=True)}；"
            f"非 GAAP 營業利益率 FY2027E {_m(K, 'PL', '非 GAAP 營業利益率', 'F', B, d=1, pct=True)}、FY2033E {_m(K, 'PL', '非 GAAP 營業利益率', 'L', B, d=1, pct=True)}，依增量利益率 48% 延伸 [Assumed]。")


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
    px_src="Yahoo Finance 收盤（markets/invest_map/data/closes_extra_20261221_b2.csv，寫入模型 In 頁現價；尚未接上 AI 軟體地圖每週換價）",
    px_foot="markets/invest_map/data/closes_extra_20261221_b2.csv，已寫入模型",
    lede=lambda K: ("CRM 席位的侵蝕與 Salesforce 競爭流失在模型裡是真的、但金額不大；R&D 與品質訂閱照常成長。"
                    "評等由估值決定：股票薪酬費用化後的現金流折現與回到歷史溢價的同業比較都低於現價，合為{rate}。").format(**K.V),
    thesis=_thesis,
    core="AI 減少業務代表與 Salesforce 分手後的競爭，使 CRM 席位流失；R&D 與品質 Vault 和資料的成長，能否大於這個流失？",
    rate_note=lambda K: ("上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法同向；樂觀 {upA}、保守 {upC}。"
                         "{nsens} 項敏感度中有 {nfl} 項改變評等，{fl_sum}。").format(**K.V),
    why=_why,
    evid=("Q3 FY2027 財報（2026-12-03）：前 20 大藥廠 14 家承諾 Vault CRM；Vault AI 代理採 10% 加價（Interested-party）。"
          "10-Q：Salesforce 稱部分大型 Veeva CRM 客戶將轉用其 CRM；Veeva CRM 支援到 2029-12-31（Verified）。"),
    risk=("看空最怕溢價維持：相對倍數取歷史高值或維持現行相對值，評等改為中立；增量利益率取歷史斜率、終值改用替代法，都貼近中立界線。"
          "反向風險是未承諾的前 20 大藥廠實際轉走、業務代表減少快於模型。"),
    watch=("Q4 FY2027 財報與 FY2028 指引（約 2027-03 上旬）：商業解決方案訂閱年增是否守住、R&D 與品質訂閱年增是否維持高位；"
           "Vault CRM 上線家數與前 20 大的遷移進度；公司是否揭露 AI 代理營收。"),
    pend=["CRM 營收與席位數、業務代表減少的量化證據都未揭露，CRM 席位占比與減少率為 Assumed。",
          "Salesforce 流失比例（6 家未承諾者的營收占比）未揭露，為 Assumed。",
          "token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
