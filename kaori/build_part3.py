# build_kaori.py 的第三段：README、列位置輸出、存檔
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
put("head", f"個股模型 v{VER}（{BUILT}）　高力熱處理（8996.TW）　AI 供應鏈：電源與散熱（液冷）與現場發電（燃料電池熱組件）　build_id {BUILD_ID}", True)
put("scope", "範圍：高力的板式熱交換器（含加熱器與其他）、液冷（機櫃外：In-Row CDU、浸沒槽、後門熱交換器；機櫃內：In-Rack CDU、機架分歧管，營收拆分未揭露）與燃料電池熱組件（Bloom Energy 固態氧化物燃料電池 Hot Box）。命題＝高力的熱能產品營收是 Wattonomics 機櫃外冷卻市場與自建發電市場乘以高力份額（機櫃內占比 lc_in 基準 0，機櫃內部分讀 Siliconomics AI 液冷成長）；份額由實績校準，FY2027 起用相對值。")
put("basis", "會計年度＝日曆年（FY(t)＝CY(t)）；金額十億新台幣（NT$B）；EPS 新台幣（基本）；歸屬母公司淨利以合併稅後淨利近似（非控制權益 < 1%）。FY2026＝1Q–3Q 實績＋4Q 假設（營收季增 q4g）。FY2030 起為收斂法。價格錨點＝2026-11-20 收盤（In 頁 px；12-04 收盤 1,305 元只作註記，不進估值）。")
put("tags", "標記：Verified（公司財報科目，取自公開資訊觀測站與其轉載）、Interested-party（賣方、管理層說法、資料商與媒體轉述；另寫來源誘因）、Analogy、Assumed、Derived。公司簡報與年報原文本次未能全文取得，法說內容取自媒體與 AI 整理摘要。")
put("mkt", "產業變數：液冷讀 Wattonomics v0.4.1 機房設施冷卻（WIF_Spend_fac_cool）；燃料電池讀 Wattonomics v0.4.1 自建發電設備支出（WIF_Spend_self_gen）。基準不讀 Siliconomics；僅機櫃內占比 lc_in＞0 時機櫃內部分讀 Siliconomics v0.24 AI 液冷市場成長（理由見分層判斷）。板式熱交換器與其他：無上游基準，個股 Assumed 成長率。")
put("sp1", "")
put("h_thesis", "命題", True)
put("p1", "命題一：高力的熱能產品營收＝上游市場（機櫃外冷卻、自建發電）× 高力份額；AI 資料中心的液冷與現場發電同時放量，讓高力營收在 FY2026–FY2028 成長遠高於板式熱交換器本業。")
put("p2", "命題二：高力是 Bloom Energy 的熱組件供應商（客戶集中），燃料電池線的成敗取決於 Bloom 出貨與高力供應比重；液冷線取決於新廠投產與新平台客戶。")
put("p3", "命題三：高力現價隱含的成長與利潤率能否在擴產（橋科、中壢、泰國、新液冷廠）後維持，由毛利率約 28%、營業費用率約 10%、資本支出與營運資金吸走的現金決定；Wattonomics 基準 FY2029 後市場轉降是模型最大的上游不確定來源。")
put("q", "AI 資料中心的液冷與現場發電需求放量後，高力的份額、毛利率與擴產資本支出，能否支撐現價隱含的成長")
put("h_reply", "命題回覆", True)
put("r1", f'="現價合不合理？答："&IF({UPW}<0,"現價高於本模型的合理價值。","現價低於本模型的合理價值。")&"加權目標價約 "&{tx(TPW, "#,##0")}&" 元（DCF "&{tx(DCFV, "#,##0")}&"、同業倍數法 "&{tx(CMPA, "#,##0")}&"），比現價 "&{tx("px", "#,##0")}&" 元"&IF({UPW}<0,"低 ","高 ")&{tx("ABS(" + UPW + ")", "0.0%")}&"，投資建議"&{REC}&"。12-04 收盤 1,305 元（兩週 +41%）只作註記：同一目標價對它的上檔空間見下。"')
put("r2", f'="上游放緩後營業利益撐得住嗎？答：情境 B 設施冷卻市場 FY2027 成長 "&{tx("Units!E6", "0%")}&"、FY2029 僅 "&{tx("Units!G6", "0.0%")}&"，自建發電市場 FY2029 僅 "&{tx("Units!G7", "0.0%")}&"；營收 FY2026–FY2029 年均成長 "&{tx(f"({PLB('rev', 2029)}/{PLB('rev', 2026)})^(1/3)-1", "0.0%")}&"，營業利益率由 "&{tx(PLB("opm", 2026), "0.0%")}&" 到 "&{tx(PLB("opm", 2029), "0.0%")}&"，FY2029 EPS "&{tx(PLB("eps", 2029), "0.00")}&" 元。"')
put("r3", f'="現價隱含什麼？答：現價隱含的企業價值約為模型情境 B 的 "&{tx("RevDCF!B7", "0.00")}&" 倍（相當於 FY2027 營收 "&{tx("RevDCF!B8", "0.0")}&" 十億元，模型為 "&{tx("RevDCF!C8", "0.0")}&" 十億元），但這是現價隱含值，不是模型值；差距來自 WACC "&{tx("wacc", "0.0%")}&"、情境 B 終值隱含 EV／EBITDA 約 "&{tx("RevDCF!C13", "0.0")}&" 倍（顯性期 FCFF 不變時，現價需約 "&{tx("RevDCF!B13", "0.0")}&" 倍），以及擴產期資本支出吸走的現金。"')
put("r4", f'="份額怎麼解讀？答：高力 FY2026 營收成長 "&{tx("Coord!C17", "0%")}&"，遠高於上游市場，推導份額因此大幅上升（液冷 "&{tx("Units!C10", "0.00%")}&" 到 "&{tx("Units!D10", "0.00%")}&"，燃料電池 "&{tx("Units!C12", "0.00%")}&" 到 "&{tx("Units!D12", "0.00%")}&"）。FY2027–FY2029 份額相對值基準為液冷 "&{tx("rel_lc_27", "0.00")}&"／"&{tx("rel_lc_28", "0.00")}&"／"&{tx("rel_lc_29", "0.00")}&"、燃料電池 "&{tx("rel_fc_27", "0.00")}&"／"&{tx("rel_fc_28", "0.00")}&"／"&{tx("rel_fc_29", "0.00")}&"（Assumed）；若兩條份額都停在 FY2026 水準（相對值 1.00），加權目標價 "&TEXT(Sens!C{CASE_ROWS["fc_stall"]},"#,##0")&"（燃料電池）、"&TEXT(Sens!C{CASE_ROWS["lc_stall"]},"#,##0")&"（液冷）元，見 Sens 組合案例。"')
put("sp2", "")
put("h_obs", "重點觀察", True)
put("o1", f'="目標價 "&{tx(TPW, "#,##0")}&" 元（DCF "&{tx(DCFV, "#,##0")}&"、同業倍數法 "&{tx(CMPA, "#,##0")}&" 各半），比現價 "&{tx("px", "#,##0")}&" 元"&IF({UPW}<0,"低 ","高 ")&{tx("ABS(" + UPW + ")", "0.0%")}&"，級距 "&Val!B{T["grade"]}&"，投資建議"&{REC}&"。"')
put("o2", f'="DCF 與同業倍數法的差距：WACC "&{tx("wacc", "0.0%")}&"、永續成長率 "&{tx("g_tv", "0.0%")}&" 下，終值隱含 EV／EBITDA "&{tx(f"Val!C{SDCF['mult']}", "0.0")}&" 倍，DCF 價值約為現價的 "&{tx(DCFV + "/px", "0%")}&"；同業倍數法（8 家同業前瞻 P/E 中位數 "&{tx(f"Val!B{T['pmed']}", "0.0")}&" 倍）約為現價的 "&{tx(CMPA + "/px", "0%")}&"；擴產期資本支出（基準 13% 營收，Assumed）壓低 FY2027–FY2028 自由現金流。"')
put("o3", f'="營收結構：FY2026 錨點營收 "&{tx("a26_rev", "0.0")}&" 十億元，其中板式熱交換器約 "&{tx("phe_26", "0%")}&"、液冷約 "&{tx("a26_lc/a26_rev", "0%")}&"、燃料電池約 "&{tx("a26_fc/a26_rev", "0%")}&"（公司只揭露板式熱交換器與熱能產品兩組；液冷與燃料電池拆分為 Assumed，見資料缺口）。"')
put("o4", f'="EPS：FY2026 錨點 EPS "&{tx("a26_eps", "0.00")}&" 元（公司前三季 14.39 元，共識財報前 "&{tx("cons_eps26", "0.00")}&" 元，差 "&{tx("Val!B" + str(T["geps"]), "0.0%")}&"）；情境 B FY2027 EPS "&{tx(PLB("eps", 2027), "0.00")}&" 元、FY2028 "&{tx(PLB("eps", 2028), "0.00")}&" 元。"')
put("o5", f'="敏感度：WACC ±1pt 使加權目標價 "&TEXT(Sens!F{TPS0 + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!D{TPS0 + 2},"+0.0%;-0.0%")&"；DCF 權重 0.3／0.7 使其 "&TEXT(Sens!D{TPS0 + 11},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{TPS0 + 11},"+0.0%;-0.0%")&"；業務主因見 Sens 業務主因表。"')
put("rec", f'="投資建議："&{REC}&"（依加權目標價與現價的固定規則；上檔空間 "&{tx(UPW, "+0.0%;-0.0%")}&"）"', True)
put("banner", f'="高力：加權目標價 "&{tx(TPW, "#,##0")}&" 元，現價 "&{tx("px", "#,##0")}&" 元，上檔空間 "&{tx(UPW, "+0.0%;-0.0%")}&"，評等"&{REC}&"。液冷與燃料電池讀 Wattonomics 基準；現價為 2026-11-20 收盤。"')
put("px1204", f'="參考（不進估值）：2026-12-04 收盤 1,305 元，同一加權目標價的上檔空間 "&{tx(TPW + "/1305-1", "+0.0%;-0.0%")}&"；價格錨點依工作單為 11-20，每週換價機制另處理。"')
put("valn", "估值：加權目標價＝標準版 DCF 與 Comparable（8 家同業前瞻 P/E 中位數 × 相對倍數調整係數）各半；高力無 Bloomberg 前瞻倍數歷史，相對倍數係數＝1（不調整）。DCF 以 IFRS 營業利益為 EBIT。")
put("sp3", "")
put("h_split", "分層判斷（工程判斷）", True)
put("split1", "液冷：高力的液冷產品線同時有機櫃內與機櫃外。機櫃內：In-Rack CDU（250kW 機櫃式 CDU 與 CDM，工商時報 2024-06）、D2C In-Rack CDU 與 MGX 機架分歧管（Computex 2025）；機櫃外：In-Row CDU、浸沒式冷卻槽、後門熱交換器（公司原文與媒體）。兩個來源都沒有營收拆分：未找到。")
put("split2", "處理：基準 lc_in＝0（液冷營收全數讀 Wattonomics 機櫃外設施冷卻，比照 Vertiv 模型）；機櫃內占比 lc_in 為 Assumed（區間 0–30%），機櫃內部分改讀 Siliconomics v0.24 AI 液冷市場（SIF_LiqMkt_Base）的成長指數（比照雙鴻、奇鋐）；Sens 案例 10%／20%／30%（判斷題 B）。")
put("split3", "燃料電池：Bloom Energy 的 SOFC Hot Box（800–900°C 熱核心模組；Bloom 約 20 年合作、高力供應占其 Hot Box 一半以上）。驅動是 Bloom 出貨與資料中心現場發電需求；Wattonomics v0.4.1 有「自建發電」設備支出（WIF_Spend_self_gen），故讀它；該變數不分技術別，燃料電池只是其中一部分，高力份額因此只是校準比例。Bloom 指引（2026 營收 4.4–4.6 十億美元、產能 1→2 GW）標 Interested-party，只在 Recon 對帳，不進模型。")
put("split4", "份額寫回：份額為個股假設，不寫回上游。Siliconomics 市占表的殘差（餘額，點名「酷碼、富世達、Boyd、CoolIT、Vertiv」等）已含高力，機櫃內占比若寫回上游會雙重計算，故不寫回。")
put("sp3b", "")
put("h_lim", "已知限制", True)
put("lim", "限制：公司未揭露液冷與燃料電池金額（lcs 為 Assumed）；板式熱交換器只有比重（FY2025 約 26%，1H26 約 17%，前三季略低於 20%）；CB 40 億元的轉換價、票面利率、賣回條件未找到；FY2026 資本支出與 FY2027 以後指引未揭露；2026-11 月營收尚未公布；FY2030–FY2032 為收斂法。")
put("ver", f"版本：v{VER}（{BUILT}）依官方 115Q3 合併財報更正（Gemini G-A01R2 第 11 批 A02-kaori-01～03）：(1) 按攤銷後成本衡量之金融資產（定期存款 99.7 百萬元）附註未質押，改計入現金；(2) Hist 頁 FY2024 EPS 由稀釋 6.35 改為基本 6.56；(3) CB 募得現金補區間、換價說明更正。v0.1.2（2026-12-19）改讀 Wattonomics v0.4.1（Oracle 個股模型 v0.6.1 寫回值換新；設施冷卻與自建發電市場各年變動 0.01% 以內；其他輸入不變）。v0.1.1（2026-12-16）改讀 Wattonomics v0.4.0（Wattonomics 把 2029、2030 年全市場新增 GW 扣「政治與融資折減」〔假設值〕；本模型讀到 2029 年：設施冷卻與自建發電市場 2029 年各 −9.9%，2027–2028 年不變；其他輸入不變）。v0.1.0（2026-12-07）新建：高力熱處理（8996.TW）個股模型初版（液冷讀 Wattonomics v0.3.9 設施冷卻；燃料電池讀 Wattonomics v0.3.9 自建發電；滾入 3Q26 實績；DCF、Comparable、Sens、Coord、RevDCF、Recon；HTML 與地圖檔 profiles/8996.md）。價格錨點 2026-11-20 收盤。")
put("sp4", "")
put("h_gap", "資料缺口（未找到者不編造，標 Assumed 並列範圍；哪些鍵進 Sens 見 Sens 頁「鍵」欄與豁免列）", True)
GAPS = ["年度報告 IFRS 8 分部原文與前三大客戶比重：未取得；公司只揭露「板式熱交換器」與「熱能產品」兩組比重（MoneyDJ 百科）。",
        "液冷與燃料電池的金額或占比：公司未揭露（只說前三季合計近 80%、液冷略大於燃料電池）；lcs_26 取 0.52，範圍 0.45–0.60（Assumed）。",
        "FY2026 板式熱交換器占比：前三季「略低於 20%」、1H26 為 17.3%，FY2026 取 0.15，範圍 0.13–0.18（Assumed）。",
        "可轉債（第五、六次，40 億元）轉換價格、票面利率、賣回條件：公開資訊觀測站重大訊息全文未取得；轉換價取 1,800（Assumed，範圍見 In 頁）；現價價外，規格 3a 列債務。發行完成時點 10 月（簡報主文）或 3Q（問答）不一致，採 10 月期後事項。",
        "FY2026 資本支出金額與橋科廠逐年支出：公司只說「明顯高於 2025（約 3.1 億元）」、橋科廠總投資 32.5 億元；fc_cx 取營收 13%（Assumed；已知專案合計粗估 60–70 億元）；Sens 另列資本支出 +5pt。",
        "FY2027、FY2028 共識 EPS 與營收：資料商付費，未找到；只有 FY2026 共識（財報前）與單一投顧預估（時報資訊 2026-12-01 轉述，列在 Recon，Interested-party）。",
        "高力 Bloomberg 前瞻倍數歷史：tools/data/fwd_mult_hist.csv 無 8996.TW，相對倍數係數＝1（不調整），不編造。",
        "按攤銷後成本衡量之金融資產（流動 0.071、非流動 0.028 十億元）：115Q3 附註九為定期存款、附註三三未列質押，v0.1.3 起計入現金（cash_ac＝1；Sens 另列不計）。",
        "2026 年 11 月月營收與 4Q26 實績：尚未公布；4Q26 營收以 q4g（基準 +25%，10 月已公布值 ×3 為 +21.5%）假設。",
        "同業前瞻 EPS 的頁面日期與 11-20 收盤不完全一致（富世達、Bloom、Alfa Laval 頁面晚於或早於收盤日）；已於 Val 頁各列註明，不另行校正。",
        "股票每週換價：8996.TW、BE、ALFA.ST 已在 markets/prices/closes_latest.csv，隨每週換價更新（v0.1.3 更正原「不在收盤檔」的說明）。"]
for i, t in enumerate(GAPS, 1): put(f"gap{i}", f"{i}. {t}")
put("sp5", "")
put("h_todo", "待判斷（判斷題；已先決定並標範圍，可改 In 頁藍字輸入）", True)
TODO = ["液冷與燃料電池拆分 lcs_26：取 0.52（液冷略大於燃料電池；範圍 0.45–0.60）。",
        "機櫃內液冷（In-Rack CDU、機架分歧管）占比 lc_in：基準 0、區間 0–30%（Assumed）；機櫃內部分讀 Siliconomics AI 液冷成長；Sens 10%／20%／30%。預設：基準 0（公司未揭露拆分），見判斷題 B。",
        "份額相對值：液冷 FY2027／28／29 取 1.25／1.30／1.30、燃料電池取 1.10／1.20／1.25（Assumed）；組合案例「份額停滯」量化下行。預設：維持基準。",
        "情境倍數：設施冷卻市場 2028／2029 倍數 A 1.10／1.15、B 1.00／1.00、C 0.80／0.65；自建發電 A 1.10／1.15、C 0.75／0.55（個股自訂；建議由 Wattonomics 提供官方上下情境）。",
        "CB 處理：價外、列債務（cb_conv＝0），現金與債務同加 40 億元；Sens 另列視為轉換（cb_conv＝1）。預設：價外列債務。",
        "資本支出：FY2027–FY2028 取營收 13%（Sens ±1pt 與 +5pt）、穩態（FY2032）由終值假設推導（資本支出＝折舊＋營運資金增加＋ g ÷ RONIC × NOPAT；規格 v1.1 第 1 節）。預設：維持。",
        "FY2030–FY2032 不讀 Wattonomics（FY2029 後市場轉降）：營收年增由 FY2029 線性收斂到 3%（A／C 為 ±2pt）、營業利益率收斂係數 0.85。預設：維持。",
        "同業 8 家含海外（Vertiv、Bloom、Alfa Laval）以工作單為準；Bloom 前瞻 P/E 29 倍拉高中位數，預設：維持工作單清單。",
        "β：自算 TW 散熱／電源同業中位數 1.30（Blume 後 1.20）；高力自身 β 1.68（資料商，第三方）較高、單一來源，Sens 區間 ±0.3；見判斷題 E。預設：維持產業 β。",
        "價格錨點：2026-11-20 收盤（工作單）；12-04 收盤 1,305 元只作註記。預設：維持 11-20 錨點。"]
for i, t in enumerate(TODO, 1): put(f"todo{i}", f"{i}. {t}")
put("sp6a", "")
put("h_meth", "方法判斷題（待決策者；以下均不改基準）", True)
put("meth_a", "A. FY2030–FY2032 不讀上游：Wattonomics 2032 ÷ 2029 約 −37%，本模型以收斂法（FY2029 後成長線性收斂到 3%）而不跟隨上游轉降；若改為跟隨 Wattonomics，加權目標價約 500–510（獨立核對者估算，未納入基準）。")
put("meth_b", f'="B. 機櫃內占比 lc_in：基準 0；Sens 案例 10%／20%／30% 的加權目標價為 "&TEXT(Sens!C{CASE_ROWS["lc_in10"]},"#,##0")&"／"&TEXT(Sens!C{CASE_ROWS["lc_in20"]},"#,##0")&"／"&TEXT(Sens!C{CASE_ROWS["lc_in30"]},"#,##0")&"（相對基準 "&TEXT(Sens!D{CASE_ROWS["lc_in10"]},"+0.0%")&"／"&TEXT(Sens!D{CASE_ROWS["lc_in20"]},"+0.0%")&"／"&TEXT(Sens!D{CASE_ROWS["lc_in30"]},"+0.0%")&"）；評等要在占比約 70% 以上才由放空轉中立（整本重算試算：占比 50% 時加權目標價 657、上檔空間 −28.9%，仍放空；70% 時 694、−24.8%，中立；超出 0–30% 區間，只作門檻檢驗）。機櫃內占比與份額不寫回上游（Siliconomics 市占表殘差已含高力）。"')
put("meth_c", "C. DCF 約為 Comparable 的 0.5 倍：主因 RONIC＝WACC（成長不創造價值）與 g＝rf（1.98%，受無風險利率封頂），終值再投資率 g ÷ RONIC 約 22%；同業倍數法隱含高於 WACC 的長期報酬。DCF 權重 0.3／0.7 見 Sens。屬方法選擇，不改基準。")
put("meth_e", "E. β 單一來源：基準用產業 β（同業中位數 Blume 調整後約 1.20 再加槓桿），不含高力自身 β 1.68（資料商）；若納入自身 β 並取中位數，β 約 1.39，加權目標價約 −3%（核對者估算，未納入基準）。")
put("sp6", "")
put("h_sug", "建議補進 Siliconomics／Wattonomics（本模型以 Assumed 暫代，不自行改上游）", True)
SUG = ["Wattonomics：自建發電設備支出（WIF_Spend_self_gen）拆技術別（燃料電池、燃氣渦輪、往復機），讓高力與 Bloom 能直接掛到燃料電池市場，而不是整個自建發電市場。",
       "Wattonomics：設施冷卻與自建發電的官方上下情境，取代本模型個股自訂的 2028／2029 倍數；補 2030–2032 更換與服務需求。",
       "Siliconomics／Wattonomics：登錄機櫃內與機櫃外液冷的邊界與每 GW 內容對照（本模型邊界：CDU 與熱交換歸設施冷卻；機櫃內冷板與歧管歸 Siliconomics AI 液冷）。",
       "Siliconomics 或 Wattonomics：板式熱交換器（熱泵、加熱器等通用熱交換）無上游變數，本模型以個股成長率代替。"]
for i, t in enumerate(SUG, 1): put(f"sug{i}", f"{i}. {t}")
RD["A1"].value = RD["A1"].value
RD.column_dimensions["A"].width = 180
for rr_ in range(1, RD.max_row + 1): RD.cell(rr_, 1).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")

order = ["README", "In", "Q", "Hist", "Units", "PL", "Val", "Coord", "DCF", "RevDCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
if os.environ.get("KAORI_ROWMAP"):
    json.dump({"T": {k: v for k, v in T.items() if isinstance(v, int)}, "RM": T["rm"], "SDCF": SDCF, "SUMR": {f"{s}|{k}": v for (s, k), v in SUMR.items()}, "PB": PB, "SRW": SRW, "README": R_,
               "TPS0": TPS0, "FD_FIRST": _tvs[0], "FD_LAST": SE_FD_LAST, "BIZR": BIZR, "BR0": BR0, "BIZ_LAST": BIZ_LAST, "BID_ROW": BID_ROW, "SCHK": SCHK, "SEGR": SEGR, "RD_": {k: v for k, v in RD_.items() if isinstance(v, (int, str))},
               "INLAST": INLAST, "SEC_LABELS": {k: [x[1] for x in BIZ if x[0] == k] for k, _, _ in BIZ}},
              open(os.environ["KAORI_ROWMAP"], "w"), ensure_ascii=False, indent=1, default=str)
sys.path.insert(0, os.path.join(ROOT, "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, f"v{VER}", BUILT)  # In 頁版面（個股模型原則第 8 節；數值不變）
out = sys.argv[1]
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "kaori")  # 每週換價（tools/weekly_px/README.md）
wb.save(out)
print("saved", out, BUILD_ID)
