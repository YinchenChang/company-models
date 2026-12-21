# Autodesk 閱讀頁 v2.0 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/autodesk/dist 成品的儲存格並登錄來源格；
# 公司公告數字（產品家族年增、NTM 期間效果、直接營收占比）標明出處與標記。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i) for i in range(3)]
    return ("Autodesk 在本庫軟體地圖的「設計、文件與協作生產力」次產業，AI 方向為分歧；與 Adobe 同屬設計群組，但 CAD／BIM 的工程資料與檔案格式（DWG、RVT、Fusion 資料模型）護城河較深。"
            "侵蝕面：AutoCAD 與 AutoCAD LT 按席位收費，以 2D 製圖與文件為主的席位最容易被 AI 自動化取代 [Assumed]；受益面：AEC（Revit、ACC、Forma）與 MFG（Fusion、Inventor、Vault）承載跨團隊、可稽核的工程紀錄，AI 生成設計也要讀寫這些資料。"
            f"模型把兩條分開推導：情境 B 的 FY2033 AutoCAD 與 LT 營收 {_m(K, 'Thesis', 'AutoCAD 與 LT：含侵蝕', 'L', B)} 百萬美元，其中 AI 製圖席位侵蝕的累積損失 {_m(K, 'Thesis', 'AI 侵蝕：AutoCAD 與 LT 席位損失', 'L', B)}；"
            f"AEC {_m(K, 'Thesis', 'AEC：含侵蝕', 'L', B)}、MFG {_m(K, 'Thesis', 'MFG：含侵蝕', 'L', B)}。"
            f"AI 淨效果 A／B／C 為 {net[0]}／{net[1]}／{net[2]} 百萬美元；可取代席位占比、席位減少率與 AI 加價率都沒有公開數據 [Assumed]。"
            f"市場給的價格與模型大致相同：現價日 P/S 是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=2)} 倍，"
            f"略低於模型採用的相對倍數係數 {_m(K, 'In', 'rel_mult', 'E', d=2)} 倍（P/S 讀數與同口徑前瞻 PSG 讀數的幾何平均，是合成值）；"
            f"單看 P/S，近 20 季相對值中位 {_m(K, 'Recon', 'ADSK 對同業 P/S 相對值', 'B', d=2)}、最低 {_m(K, 'Recon', 'ADSK 對同業 P/S 相對值', 'C', d=2)}、最高 {_m(K, 'Recon', 'ADSK 對同業 P/S 相對值', 'D', d=2)}。"
            f"反向 DCF：現價要成立，所需企業價值為模型情境 B 的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=2)} 倍；"
            f"換成 FY2029 起營收與營業利益等比例放大，須為情境 B 的 {_m(K, 'RevDCF', '現價隱含的營收倍數', 'B', d=2)} 倍"
            f"（反向 DCF 表中的「FY2029 年增 {_m(K, 'RevDCF', '現價隱含的 FY2029 營收年增率', 'B', d=1, pct=True)}」是把這個放大一次全部加在 FY2029 的換算讀法，FY2030 起年增與模型相同；不是預測，也不代表市場預期 FY2029 一年跳升）。")


def _why(K):
    return (f"命題變數對目標價的影響小：席位減少率三情境加倍或歸零、AEC 年增取低或高、AI 採用歸零，加權目標價都只移動幾個百分點（見敏感度）。"
            f"兩法相反的原因在估值口徑：現金流折現依規格把股票薪酬費用化（落差分解中股票薪酬占 {_m(K, 'Val', '落差分解 1', 'B', d=2)} 美元／股），"
            f"WACC {_m(K, 'Val', 'WACC（含敏感度調整）', 'B', d=2, pct=True)}、永續期 RONIC＝WACC；同業比較則以略高於現行的相對倍數乘目標時點營收。"
            f"非 GAAP 營業利益率 FY2027E {_m(K, 'PL', '非 GAAP 營業利益率', 'F', B, d=1, pct=True)}、FY2033E {_m(K, 'PL', '非 GAAP 營業利益率', 'L', B, d=1, pct=True)}，依增量利益率 {_m(K, 'In', 'inc_m', 'E', d=0, pct=True)} 延伸 [Assumed]。")


C = dict(
    dir="software_ai",
    name='Autodesk',
    title='Autodesk',
    code='ADSK',
    tk='ADSK',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（另列 Non-GAAP）",
    fy="會計年度到 1 月底（FY2027＝2026 年 2 月至 2027 年 1 月）。",
    px_src="Yahoo Finance 收盤（markets/invest_map/data/closes_extra_20261221_b2.csv，寫入模型 In 頁現價；尚未接上 AI 軟體地圖每週換價）",
    px_foot="markets/invest_map/data/closes_extra_20261221_b2.csv，已寫入模型",
    lede=lambda K: ("AutoCAD 製圖席位的 AI 侵蝕在模型裡是真的 [Assumed]、但金額不大；AEC 與 MFG 的工程資料平台照常成長 [Assumed]。"
                    "評等由估值決定：股票薪酬費用化後的現金流折現低於現價、同業比較高於現價，合為{rate}。").format(**K.V),
    thesis=_thesis,
    core="按席位的 AutoCAD 被 AI 製圖自動化侵蝕多少，對比 AEC／MFG 雲端與工程資料平台的成長，誰大？",
    rate_note=lambda K: ("上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法相反；樂觀 {upA}、保守 {upC}。"
                         "{nsens} 項敏感度中有 {nfl} 項改變評等，{fl_sum}。").format(**K.V),
    why=_why,
    evid=("Q3 FY2027 財報與 10-Q（2026-11-24）：AEC 年增 19%、AutoCAD 與 LT 11%、MFG 12.6%，cRPO 年增 10%（Verified）；"
          "新交易模式使 FY2027 營收約多 1.5 個百分點、FY2028 上半年轉為逆風（法說會，Interested-party）。"),
    risk=("下檔：相對倍數取近 20 季低值，或 AI 製圖自動化連帶侵蝕 AEC 與 MFG 席位；兩者單獨發生都仍為中立（見敏感度）。"
          "上檔：相對倍數取高值，仍未到買進界線。"),
    watch=("Q4 FY2027 財報與 FY2028 指引（約 2027-02 下旬）：NTM 逆風幅度、AutoCAD 與 LT 年增是否放緩、AEC 年增能否維持在兩位數；"
           "公司是否開始對代理自動化收費並揭露 AI 營收；MaintainX 整合進度。"),
    pend=["各產品家族的席位數與單價都未揭露，可取代席位占比與席位減少率為 Assumed。",
          "AI 營收與計價結構未揭露，AI 加價率與採用率為 Assumed；NTM 在 FY2028 的逆風幅度未揭露。",
          "token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
