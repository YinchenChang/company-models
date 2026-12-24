# Autodesk 閱讀頁設定（v2.2 起對應模型 v0.2）。文字中的模型數字一律以 K.s.N 讀 software_ai/autodesk/dist 成品的儲存格並登錄來源格；
# 公司公告數字（產品家族年增、NTM 期間效果、直接營收占比）標明出處與標記。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx["In"]) if K.s.idx["In"][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


def _alt(K, pre):
    """Val 頁方法對照表的加權目標價 → 「金額（上檔，評等）」；上檔與評等用最新收盤重算。"""
    r = K.s.find("Val", "方法對照：" + pre, 0)
    v = K.s.N("重點觀察", f"方法對照：{pre}", "Val", f"D{r}")
    return f"{v:,.0f} 美元（{v / K.px2 - 1:+.1%}，{K.rating(v / K.px2 - 1)}）".replace("-", "−")


def _need(K, edge):
    """加權目標價到評等界線 edge 所需的相對倍數係數（同業法與係數成正比）。"""
    s = K.s
    dcf = s.N("重點觀察", "現金流折現目標價", "Val", f"B{s.find('Val', 'DCF 目標價（情境加權）', 0)}")
    cmp_ = s.N("重點觀察", "同業比較目標價", "Val", f"B{s.find('Val', 'Comparable 目標價（', 0)}")
    m = float(_m(K, "In", "rel_mult", "E", d=6))
    return s.calc("重點觀察", f"評等界線 {edge:+.0%} 所需的相對倍數係數", (2 * K.px2 * (1 + edge) - dcf) / (cmp_ / m), "（2 × 最新收盤 ×（1＋界線）− 現金流折現）÷（同業比較 ÷ 係數）")


B = 1   # Thesis／PL 頁情境 B 為第二個區塊


def _thesis(K):
    net = [_m(K, "Thesis", "AI 淨效果（US$M）", "L", i) for i in range(3)]
    return ("Autodesk 靠工程設計軟體的訂閱成長，AI 對它有增有減；與 Adobe 同屬設計軟體，但 CAD／BIM 的工程資料與檔案格式（DWG、RVT、Fusion 資料模型）護城河較深。"
            "侵蝕面：AutoCAD 與 AutoCAD LT 按席位收費，以 2D 製圖與文件為主的席位最容易被 AI 自動化取代 [Assumed]；受益面：AEC（Revit、ACC、Forma）與 MFG（Fusion、Inventor、Vault）承載跨團隊、可稽核的工程紀錄，AI 生成設計也要讀寫這些資料。"
            f"模型把兩條分開推導：情境 B 的 FY2033 AutoCAD 與 LT 營收 {_m(K, 'Thesis', 'AutoCAD 與 LT：含侵蝕', 'L', B)} 百萬美元，其中 AI 製圖席位侵蝕的累積損失 {_m(K, 'Thesis', 'AI 侵蝕：AutoCAD 與 LT 席位損失', 'L', B)}；"
            f"AEC {_m(K, 'Thesis', 'AEC：含侵蝕', 'L', B)}、MFG {_m(K, 'Thesis', 'MFG：含侵蝕', 'L', B)}。"
            f"AI 淨效果 A／B／C 為 {net[0]}／{net[1]}／{net[2]} 百萬美元；可取代席位占比、席位減少率與 AI 加價率都沒有公開數據 [Assumed]。"
            f"市場的價格反映的是成長照舊：現價日 P/S 是同業中位的 {_m(K, 'Val', '現行相對倍數', 'B', d=2)} 倍，"
            f"模型採用的相對倍數係數是 {_m(K, 'In', 'rel_mult', 'E', d=2)} 倍（P/S 讀數與按未來一年成長調整後的讀數的幾何平均，本公司成長用模型自己的 FY2028）；"
            f"單看 P/S，近 20 季相對值中位 {_m(K, 'Recon', 'ADSK 對同業 P/S 相對值', 'B', d=2)}、最低 {_m(K, 'Recon', 'ADSK 對同業 P/S 相對值', 'C', d=2)}、最高 {_m(K, 'Recon', 'ADSK 對同業 P/S 相對值', 'D', d=2)}。"
            f"反向 DCF：現價要成立，所需企業價值為模型情境 B 的 {_m(K, 'RevDCF', '現價所需 EV 為模型的倍數', 'B', d=2)} 倍；"
            f"換成 FY2029 起營收與營業利益等比例放大，須為情境 B 的 {_m(K, 'RevDCF', '現價隱含的營收倍數', 'B', d=2)} 倍"
            f"（反向 DCF 表中的「FY2029 年增 {_m(K, 'RevDCF', '現價隱含的 FY2029 營收年增率', 'B', d=1, pct=True)}」是把這個放大一次全部加在 FY2029 的換算讀法，FY2030 起年增與模型相同；不是預測，也不代表市場預期 FY2029 一年跳升）。"
            f"我們和市場的差別在現金流：把股票薪酬當成本後，現金流折現是 {K.V['dcf']} 美元（{K.V['up_dcf']}）；同業倍數不扣這項成本，是 {K.V['cmp']} 美元（{K.V['up_cmp']}）。兩法各半的目標價是 {K.V['tp']} 美元（{K.V['up']}），{K.rate}。")


def _why(K):
    return (f"現金流折現低、同業比較高，原因在估值口徑：折現把股票薪酬當成本，約少 {_m(K, 'Val', '落差分解 1', 'B', d=0)} 美元，折現率 {_m(K, 'Val', 'WACC（含敏感度調整）', 'B', d=1, pct=True)}；"
            "同業比較看營收倍數，不扣這一項。"
            f"非 GAAP 營業利益率由 FY2027 的 {_m(K, 'PL', '非 GAAP 營業利益率', 'F', B, d=1, pct=True)} 升到 FY2033 的 {_m(K, 'PL', '非 GAAP 營業利益率', 'L', B, d=1, pct=True)} [Assumed]。")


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
    lede=lambda K: ("AutoCAD 製圖席位的 AI 侵蝕在模型裡是真的 [Assumed]、但金額不大；AEC 與 MFG 的工程資料平台照常成長 [Assumed]。"
                    "評等由估值決定：股票薪酬當成本後的現金流折現 {up_dcf}、同業比較 {up_cmp}，合為{rate}。").format(**K.V),
    thesis=_thesis,
    core="按席位的 AutoCAD 被 AI 製圖自動化侵蝕多少，對比 AEC／MFG 雲端與工程資料平台的成長，誰大？",
    rate_note=lambda K: ("最弱的輸入是同業法的相對倍數係數 " + _m(K, "In", "rel_mult", "E", d=2) + "，由歷史倍數推得，不是公司數據。"
                         "現金流折現單看 {up_dcf}（" + K.rating(K.U(float(K.V["dcf"].replace(",", "")))) + "），同業比較單看 {up_cmp}，靠後者把加權撐在{rate}。"
                         f"係數低到 {_need(K, -0.25):.2f} 才放空、高到 {_need(K, 0.25):.2f} 才買進，都在近 20 季 " + _m(K, "In", "rm_min", "E", d=2) + "–" + _m(K, "In", "rm_max", "E", d=2) + " 之外。"
                         "同業中位就是成長最快的 Figma 的倍數；拿掉它，目標價是 " + _alt(K, "同業去掉 Figma") + "。").format(**K.V),
    why=_why,
    evid=("Q3 FY2027 財報與 10-Q（2026-11-24）：AEC 年增 19%、AutoCAD 與 LT 11%、MFG 12.6%，cRPO 年增 10%（Verified）；"
          "新交易模式使 FY2027 營收約多 1.5 個百分點、FY2028 上半年轉為逆風（法說會，Interested-party）。"),
    risk=("往下：同業倍數回落，或 AI 製圖自動化連帶減少 AEC 與 MFG 席位；一次一項時評等不變，幾項同時發生可能到放空。"
          "往上：現金流折現沒有計入 FY2033 之後成長遞減的過渡期，因長度沒有來源。"),
    watch=("Q4 FY2027 財報與 FY2028 指引（約 2027-02 下旬）：AutoCAD 與 LT 年增是否放緩、AEC 年增能否維持兩位數、新交易模式的逆風幅度；"
           "公司是否開始對代理自動化收費並揭露 AI 營收。"),
    pend=["各產品家族的席位數與單價都未揭露，可取代席位占比與席位減少率為 Assumed。",
          "AI 營收與計價結構未揭露，AI 加價率與採用率為 Assumed；NTM 在 FY2028 的逆風幅度未揭露。",
          "token 價格年降待 AI供應鏈 登錄；本版未做先驗。"],
)
