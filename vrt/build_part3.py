# build_vrt.py 的第三段：README、列位置輸出、存檔
RD = wb.create_sheet("README", 0)
tx = lambda ref, f: f'TEXT({ref},"{f}")'
TPW, DCFV, CMPA, UPW = f"Val!B{T['tpw']}", f"Val!B{T['dcftp']}", f"Val!B{T['compadj']}", f"Val!B{T['upw']}"
PLB = lambda key, y: f"PL!{FC[y]}{PB['B'][key]}"
R_ = {}
def put(key, text, bold=False):
    r = RD.max_row + 1 if RD.max_row > 1 or RD["A1"].value else 1
    RD.cell(r, 1, text)
    if bold: RD.cell(r, 1).font = BOLD
    R_[key] = r
    return r
put("head", f"個股模型 v{VER}（{BUILT}）　Vertiv（VRT）　AI 供應鏈：電源與散熱（機房設施端）　build_id {BUILD_ID}", True)
put("scope", "範圍：Vertiv 的機房電力（UPS、配電）、熱管理（含液冷 CDU）與服務。命題＝Vertiv 的資料中心設施營收是 Wattonomics 機房設施市場（機櫃外）乘以 Vertiv 份額；份額由訂單與出貨校準。")
put("basis", "會計年度＝日曆年（FY(t)＝CY(t)）；金額十億美元（US$B）；EPS 美元（GAAP 稀釋）；歸屬普通股淨利。FY2026＝1Q–3Q 實績＋4Q 假設（公司 4Q 指引中位）。FY2027–FY2030 營收讀 Wattonomics 設施市場；FY2031–FY2032 設施市場持平（Assumed）；FY2030 起利益率收斂。")
put("tags", "標記：Verified（公司原文）、Interested-party（賣方、管理層指引、資料商；另寫來源誘因）、Analogy、Assumed、Derived。公司原文＝Vertiv 新聞稿與 10-Q；Yahoo 只作交叉核對（差異見 Recon）。")
put("mkt", "產業變數：機房設施市場讀 Wattonomics v0.5.0（WIF 配電、UPS、冷卻；機櫃內屬 IT 端，由台達電模型負責，不計入）。不讀 Siliconomics 的電源與散熱。Vertiv 份額為 Derived，區間進 Sens。")
put("sp1", "")
put("h_thesis", "命題", True)
put("p1", "命題一：Vertiv 的資料中心設施營收等於機櫃外設施市場（配電、UPS、冷卻）乘以 Vertiv 份額；市場來自 Wattonomics，份額由 2026 年出貨校準；在手訂單與預收款只作對照，沒有公式讀它。")
put("p2", "命題二：設施市場成長放緩後，營業費用的規模效應與毛利率能否撐住營業利益率，決定現價隱含的成長是否合理。")
put("p3", "命題三：Vertiv 的估值取決於市場成長在 FY2029 之後能否延續；Wattonomics 路徑是 2029 年下降、2030 年回升；2031–2032 年本模型假設持平（上游原路徑是下降，但上游自己註明那是收斂假設）。公司自己的目標是 2030 年營收約 260 億美元。這是模型與公司最大的分歧，也是評等會不會翻的關鍵。")
put("q", "設施市場在 Wattonomics 基準下成長放緩後，Vertiv 的份額與利潤率能否撐住現價隱含的成長")
put("h_reply", "命題回覆", True)
put("r1", f'="現價合不合理？答："&IF({UPW}<0,"現價高於本模型的合理價值。","現價低於本模型的合理價值。")&"加權目標價約 "&{tx(TPW, "#,##0")}&" 美元（DCF "&{tx(DCFV, "#,##0")}&"、同業倍數法調整後 "&{tx(CMPA, "#,##0")}&"），比現價 "&{tx("px", "#,##0.0")}&" 美元"&IF({UPW}<0,"低 ","高 ")&{tx("ABS(" + UPW + ")", "0.0%")}&"，投資建議"&{REC}&"。"')
put("r2", f'="市場成長放緩後營業利益撐得住嗎？答：情境 B 設施市場 FY2027 成長 "&{tx("Units!E10", "0%")}&"、FY2029 僅 "&{tx("Units!G10", "0.0%")}&"；營收 FY2026–FY2029 年均成長 "&{tx(f"({PLB("rev", 2029)}/{PLB("rev", 2026)})^(1/3)-1", "0.0%")}&"，營業利益率由 "&{tx(PLB("opm", 2026), "0.0%")}&" 到 "&{tx(PLB("opm", 2029), "0.0%")}&"，FY2029 EPS "&{tx(PLB("eps", 2029), "0.00")}&" 美元。"')
put("r3", f'="現價隱含什麼？答：現價隱含的企業價值約為模型情境 B 的 "&{tx("RevDCF!B7", "0.00")}&" 倍（若全以營收倍數吸收，相當於 FY2027 營收 "&{tx("RevDCF!B8", "0.0")}&" 十億美元），但這是現價隱含值，不是模型值；模型 FY2027 營收 "&{tx("RevDCF!C8", "0.0")}&" 十億美元，已接近共識 "&{tx("cons_rev27", "0.0")}&" 十億美元（"&{tx("RevDCF!C12", "0.000")}&" 倍）。差距來自 WACC "&{tx("wacc", "0.0%")}&"、情境 B 終值隱含 EV／EBITDA 約 "&{tx("RevDCF!C13", "0.0")}&" 倍（顯性期 FCFF 不變時，現價需約 "&{tx("RevDCF!B13", "0.0")}&" 倍），以及 FY2028 後成長能否延續。"')
put("r4", f'="份額怎麼解讀？答：兩種解釋。其一，Vertiv 於出貨認列、市場以裝機年度計支出，FY2025 份額 "&{tx("Units!C12", "0.0%")}&" 到 FY2026 的 "&{tx("Units!D12", "0.0%")}&" 是認列落後，基準因此假設份額小幅回升（相對值 "&{tx("rel_27", "0.00")}&"／"&{tx("rel_28", "0.00")}&"／"&{tx("rel_29", "0.00")}&"）；其二，Vertiv 實際上在流失份額，預測應停在較低份額。基準不改；份額隨認列落後回升到 FY2025 水準（FY2028–29 約 15%）的組合案例使加權目標價 "&TEXT(Sens!C{CASE_ROWS["share_back"]},"#,##0")&" 美元（"&TEXT(Sens!D{CASE_ROWS["share_back"]},"+0.0%;-0.0%")&"），見 Sens 組合案例。"')
put("sp2", "")
put("h_obs", "重點觀察", True)
put("o1", f'="目標價 "&{tx(TPW, "#,##0")}&" 美元（DCF "&{tx(DCFV, "#,##0")}&"、同業倍數法調整後 "&{tx(CMPA, "#,##0")}&" 各半），比現價 "&{tx("px", "#,##0.0")}&" 美元"&IF({UPW}<0,"低 ","高 ")&{tx("ABS(" + UPW + ")", "0.0%")}&"，級距 "&Val!B{T["grade"]}&"，投資建議"&{REC}&"。"')
put("o2", f'="最重要的假設是終值所在的 2031–2032 年：本模型設施市場持平（Assumed），加權 "&{tx(TPW, "#,##0")}&" 美元；照 Wattonomics 原路徑 "&TEXT(Sens!C{CASE_ROWS["watt_path"]},"#,##0")&" 美元；改採公司 2030 年目標 "&TEXT(Sens!C{CASE_ROWS["co_target"]},"#,##0")&" 美元（"&TEXT(Sens!C{CASE_ROWS["co_target"]}/px-1,"+0.0%;-0.0%")&"）。設施市場 2028 年起高 5% 是 "&TEXT(Sens!C{CASE_ROWS["mkt_up5"]},"#,##0")&"、高 10% 是 "&TEXT(Sens!C{CASE_ROWS["mkt_up10"]},"#,##0")&" 美元；中立的門檻是 "&TEXT(px*0.75,"#,##0.0")&" 美元。差距主因在 DCF：WACC "&{tx("wacc", "0.0%")}&"、永續成長率 "&{tx("g_tv", "0.0%")}&" 下，終值隱含 EV／EBITDA 僅 "&{tx(f"Val!C{SDCF['mult']}", "0.0")}&" 倍，DCF 價值 "&{tx(DCFV, "#,##0")}&" 美元，約為現價的 "&{tx(DCFV + "/px", "0%")}&"；同業倍數法（調整後 "&{tx(CMPA, "#,##0")}&" 美元）與現價相當；設施市場 FY2029 年增僅 "&{tx("Units!G10", "0.0%")}&"。"')
put("o3", f'="份額：FY2025 Vertiv 資料中心設施產品營收約占可及市場 "&{tx("Units!C12", "0.0%")}&"，FY2026 降到 "&{tx("Units!D12", "0.0%")}&"（市場 FY2026 成長 "&{tx("Units!D10", "0%")}&"，營收成長 "&{tx("Coord!C15", "0%")}&"）；基準假設為 backlog 與營收認列落後使份額被低估（FY2027 份額相對值 "&{tx("rel_27", "0.00")}&"）；另一種解釋是 Vertiv 實際上在流失份額，見命題回覆與 Sens 組合案例。"')
put("o4", f'="EPS：情境 B FY2027 GAAP EPS "&{tx(PLB("eps", 2027), "0.00")}&" 美元，共識（調整後）"&{tx("cons_eps27", "0.00")}&" 美元，差 "&{tx("Val!B" + str(T["geps"]), "0.0%")}&"（含攤銷口徑差）；FY2026 錨點 GAAP EPS "&{tx("a26_eps", "0.00")}&" 美元，公司 GAAP 指引中位 6.29 美元。"')
put("o5", f'="敏感度：WACC ±1pt 使加權目標價 "&TEXT(Sens!F{TPS0 + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!D{TPS0 + 2},"+0.0%;-0.0%")&"；DCF 權重 0.3／0.7 使其 "&TEXT(Sens!D{TPS0 + 11},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{TPS0 + 11},"+0.0%;-0.0%")&"；業務主因見 Sens 業務主因表。"')
put("rec", f'="投資建議："&{REC}&"（依加權目標價與現價的固定規則；上檔空間 "&{tx(UPW, "+0.0%;-0.0%")}&"）"', True)
put("banner", f'="Vertiv：加權目標價 "&{tx(TPW, "#,##0")}&" 美元，現價 "&{tx("px", "#,##0.0")}&" 美元，上檔空間 "&{tx(UPW, "+0.0%;-0.0%")}&"，評等"&{REC}&"。市場讀 Wattonomics 基準；現價為 2026-11-20 收盤。"')
put("valn", "估值：加權目標價＝標準版 DCF 與 Comparable（機房電力同業前瞻 P/E 中位數 × 相對倍數調整係數）各半；DCF 以 GAAP 營業利益為 EBIT；同業法的 EPS 為目標時點（現價日＋12 個月）起算的未來 12 個月，並加回收購攤銷，與同業口徑一致。")
put("co", f'="公司自己的數字（對照，未進基準）：2025 年底在手訂單 "&TEXT(co_bl25*10,"0")&" 億美元（年增 109%，公司已停止揭露季度數）；客戶預付款（流動遞延收入）九個月由 "&TEXT(co_dr25*10,"0.0")&" 億升到 "&TEXT(co_dr3q*10,"0.0")&" 億美元；2030 年目標營收約 "&TEXT(co_rev30*10,"0")&" 億美元、調整後營業利益率約 "&TEXT(co_opm30,"0%")&" 以上。模型 FY2030 營收 "&TEXT({PLB("rev", 2030)}*10,"0")&" 億美元、GAAP 營業利益率 "&TEXT({PLB("opm", 2030)},"0.0%")&"。改採公司目標時，加權目標價 "&TEXT(Sens!C{CASE_ROWS["co_target"]},"#,##0")&" 美元，對現價 "&TEXT(Sens!C{CASE_ROWS["co_target"]}/px-1,"+0.0%;-0.0%")&"。"')
put("co2", f'="兩種方法各自的結論：只看 DCF "&TEXT({DCFV},"#,##0")&" 美元（"&TEXT({DCFV}/px-1,"+0%;-0%")&"）；只看同業 "&TEXT({CMPA},"#,##0")&" 美元（"&TEXT({CMPA}/px-1,"+0%;-0%")&"）；同業法不做相對倍數調整時，加權 "&TEXT((Val!B{T["dcftp"]}*tp_w_dcf+(1-tp_w_dcf)*Val!B{T["comptp"]}),"#,##0")&" 美元。放空的結論由 DCF 撐住。"')
put("sp3", "")
put("h_lim", "已知限制", True)
put("lim", "限制：公司未揭露產品線營收與資料中心占比（dcp 為 Assumed）；backlog 與 book-to-bill 只取得 FY2025 底（150 億美元、約 2.9），公司 2026 年起停止揭露季度在手訂單；Wattonomics 市場為裝機年度支出，與 Vertiv 認列時點有落差；FY2030–FY2032 的利益率為收斂假設；2031–2032 年設施市場持平為假設，沒有外部證據。β 只有單一來源（2.11）。")
put("ver", f"版本：v{VER}（{BUILT}）2030 年營收改讀 Wattonomics 設施市場（舊版自行收斂，方向與上游相反），2031–2032 年設施市場改為持平（Assumed；上游原路徑是收斂假設，並列在 Sens 組合案例）；毛利率與費用率以 4Q26 為起點（gm_x 0 → +0.4 點、opx_adj 0 → −1.07 點）；稅率 22% → 24%（公司 2027–2030 年指引）；同業法的 EPS 改為目標時點起算的未來 12 個月並加回收購攤銷；同業倍數改用 3Q26 財報後的未來 12 個月共識 EPS；新增公司 2030 年目標、在手訂單、預收款對照與並列讀法。v0.1.5（2026-12-21）股利改依 2026-11-13 8-K：年度股利調高為每股 0.40 美元（評價日後 12 個月扣 0.40；第四季 0.10 於 12-17 發放，併入 stub 期已發放股利），其他輸入不變（Gemini G-A01R2 vrt-01）。v0.1.4（2026-12-19）機房設施市場改讀 Wattonomics v0.4.1（Oracle 個股模型 v0.6.1 寫回值換新；可及市場各年變動 0.03% 以內；其他輸入不變）。v0.1.3（2026-12-16）改讀 Wattonomics v0.4.0（Wattonomics 把 2029、2030 年全市場新增 GW 扣「政治與融資折減」〔假設值〕；本模型讀到 2029 年：可及市場 2029 年 153.76 → 138.50，−9.9%；2026–2028 年不變；其他輸入不變）。v0.1.2（2026-12-04）改讀 Wattonomics v0.3.9（v0.1.1 讀 v0.3.6；可及市場 2025 年 47.06 → 49.66、2027 年 132.60 → 133.52、2028 年 152.42 → 153.25，2026、2029 年不變）；租賃負債補計流動部分（0.3397 → 0.4284）；債務由帳面改本金（2.9285 → 2.9552）；出處皆為 3Q26 10-Q。v0.1.1（2026-11-21）現價與同業報價改 2026-11-20 收盤（工作單 px1120；VRT 202.07 → 166.24，同業 Eaton、Schneider、台達電前瞻 P/E 隨收盤重算，共識與假設不變）。v0.1.0（2026-11-17）新建：Vertiv 個股模型初版（機房設施市場讀 Wattonomics v0.3.6；滾入 3Q26 實績與 4Q26 指引；DCF、Comparable、Sens、Coord、RevDCF、Recon；HTML 與地圖檔 profiles/VRT.md）。2026-11-17 獨立核對後修正：profile 出處儲存格錯位更正；反向 DCF 文字改為差距來自 WACC、終值 EV／EBITDA 與 FY2028 後成長（不再推論現價預期高於 Wattonomics 的市場或份額）；份額加註「實際流失份額」解釋並新增 Sens 組合案例。")
put("sp4", "")
put("h_todo", "待判斷（判斷題；已先決定並標範圍，Andy 可改 In 頁黃底或藍字輸入）", True)
TODO = ["資料中心設施產品占營收比例 dcp：FY2026 取 0.72（範圍 0.65–0.80；公司未揭露，由 10-Q 產品占 83% 推估）；範圍進 Sens。",
        "情境倍數：設施市場 2028／2029 倍數 A 1.10／1.15、B 1.00／1.00、C 0.80／0.65（個股自訂 Assumed；建議由 Wattonomics 提供官方上下情境）。",
        "份額路徑：FY2027／28／29 相對 FY2026 取 1.03／1.02／1.00（範圍 0.95–1.10），依 backlog 與訂單。FY2025 份額高於 FY2026 有兩種解釋：認列落後（基準採此，不當作趨勢），或 Vertiv 實際上在流失份額；基準不改，Sens 組合案例「份額隨認列落後回升到 FY2025 水準（FY2028–29 約 15%）」量化前者若成立的目標價影響，兩者待 Andy 判斷。",
        "長期路徑（v0.2.0）：FY2029–FY2030 營收讀 Wattonomics 設施市場，FY2031–FY2032 設施市場持平（年增 0%，範圍 −15%–+5%）；上游原路徑的結果並列在 Sens 組合案例；營業利益率仍收斂（係數 0.85，範圍 0.75–0.95）。並列讀法：採公司 2030 年目標（營收約 260 億美元、利益率不收斂），結果見 Sens 組合案例；公司目標為 Interested-party，且遠超過訂單能見度，所以不當基準。",
        "UtilityInnovation 收購（2026-10-26，現金 14.5 億美元）：基準視為價值中性，不扣淨現金也不加營收；Sens 另列「現金計為純流出」下緣（約為淨現金 14.5 億美元）。",
        "β：Yahoo 原始 2.11、Blume 調整 1.74，只有單一來源；Sens 區間 1.45–2.05（Analogy／Assumed）。",
        "同業：Eaton、Schneider Electric、台達電三家（機房電力與電氣；沿用 delta 模型同業前瞻 EPS）；Vertiv 自身 Bloomberg 前瞻 P/E 歷史有 7 年，剛好達相對倍數調整門檻，係數受夾值 0.5–2.0 限制；Vertiv 只有 7 年、同業用 10 年，期間不對齊（共用工具，未改）。",
        "EPS 口徑：同業共識為調整後口徑，本公司 GAAP EPS 較低；不調整的話同業法會偏低（舊版把方向寫反）。v0.2.0 起加回收購攤銷約 0.50 美元（0.40–0.86），或有對價與重組不加回。",
        "稀釋股數：評價用 3Q26 稀釋加權 392.7M（流通 385.1M），較保守。",
        "折現率：無風險利率 5.00%（同 NVIDIA 模型）、β 1.74、ERP 5% 使 WACC 約 13.3%（β 區間 1.45–2.05 對應 WACC 約 11.9%–14.8%）；終值隱含 EV／EBITDA 僅約 5 倍，是 DCF 遠低於同業倍數法的主因，不另行調整。",
        "Coord／alt 讀數：不適用（電力與機房範圍定案 2026-11-17）：機房設施供應商只讀 Wattonomics 廠房拆分，該數字只有 Wattonomics 一個權威層、沒有 Siliconomics 側的另一讀數，三層協調 C4 兩讀數不適用；與 Wattonomics 的差異走對帳單。"]
for i, t in enumerate(TODO, 1): put(f"todo{i}", f"{i}. {t}")
put("sp5", "")
put("h_sug", "建議補進 Siliconomics／Wattonomics（本模型以 Assumed 暫代，不自行改上游）", True)
SUG = ["Wattonomics：機房設施市場（機櫃外配電、UPS、冷卻）的官方上下情境，取代本模型個股自訂的 2028／2029 倍數。",
       "Wattonomics：2030–2032 新增容量下降之外，補設施端更換與服務需求（Vertiv 服務與備品約占營收 17%–18%），避免市場層在 2030 年後系統性偏低。",
       "Siliconomics／Wattonomics：登錄機櫃內與機櫃外的邊界與每 GW 內容對照（本模型邊界：機櫃內歸 IT 端台達電；CDU 歸設施冷卻）。",
       "Wattonomics：揭露市場支出與廠商出貨認列的時差（backlog 轉營收約 2–4 季），便於各公司校準份額。"]
for i, t in enumerate(SUG, 1): put(f"sug{i}", f"{i}. {t}")
RD["A1"].value = RD["A1"].value  # build_id 已含於 A1
RD.column_dimensions["A"].width = 180
for rr_ in range(1, RD.max_row + 1): RD.cell(rr_, 1).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")

order = ["README", "In", "Q", "Hist", "Units", "PL", "Val", "Coord", "DCF", "RevDCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
if os.environ.get("VRT_ROWMAP"):
    json.dump({"T": {k: v for k, v in T.items() if isinstance(v, int)}, "RM": T["rm"], "SDCF": SDCF, "SUMR": {f"{s}|{k}": v for (s, k), v in SUMR.items()}, "PB": PB, "SRW": SRW, "README": R_,
               "TPS0": TPS0, "FD_FIRST": _tvs[0], "FD_LAST": SE_FD_LAST, "BIZR": BIZR, "BR0": BR0, "BIZ_LAST": BIZ_LAST, "BID_ROW": BID_ROW, "SCHK": SCHK, "SEGR": SEGR, "RD_": {k: v for k, v in RD_.items() if isinstance(v, (int, str))},
               "INLAST": INLAST, "SEC_LABELS": {k: [x[1] for x in BIZ if x[0] == k] for k, _, _ in BIZ}},
              open(os.environ["VRT_ROWMAP"], "w"), ensure_ascii=False, indent=1, default=str)
out = sys.argv[1]
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "vrt")  # 每週換價（tools/weekly_px/README.md）
wb.save(out)
print("saved", out, BUILD_ID)
