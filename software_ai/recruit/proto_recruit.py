"""「本次產業的單位經濟原型」文字（單一來源）：build_recruit.py 寫入 README 頁，README.md 由 make_readme_proto.py 取同一份。"""
TITLE = "本次產業的單位經濟原型（人資：招聘量 × 每職缺價格；Staffing 為人力）"
PROTO = [
    ("1. 營收恆等式",
     "HR Technology（Indeed、Glassdoor；按效果計價的職缺平台，原型 A 的變形）：營收＝Σ區域［日均付費職缺數 × 每職缺營收 ARPJ］。ARPJ 為公司定義：美國 HR Technology 營收 ÷ 美國日均職缺數（FY2025 簡報 slide 40），"
     "美國是唯一揭露職缺與 ARPJ 年增的區域（FY2025 美國營收 US$5,314m，占 HR Technology 美元營收 55%）；歐洲及其他、日本只揭露區域營收，本模型以區域成長率推算。"
     "對照原型 A「查詢 × 廣告負載 × 點擊率 × 每次點擊價格」：職缺數取代查詢量，ARPJ（含 Sponsored Jobs 競價與 Premium 升級）取代每次點擊價格；需求側是雇主的招聘預算與招聘量，不是消費者流量。"),
    ("", "Staffing（原型 L）：營收＝派遣與安置人數 × 利用率 × 計費時薪（含加成）。公司不揭露時數與人數（未找到），只揭露日本、歐美澳兩條營收；本模型以營收成長 ×（1 − 人力替代率）簡化，並標「待 unit_economics 擴充」。"),
    ("", "MMT（Beauty、Dining、Travel、Housing 的送客，以及 SaaS）：營收＝送客流量 × 每次送客收益＋SaaS 訂閱；公司只揭露 Lifestyle、Housing & Real Estate、Others 三條營收，本模型以成長率 ×（1 − 流量分流）簡化。"),
    ("2. AI 進入的變數",
     "增量：AI 配對與排序提高每筆成交的價值，反映為 ARPJ 上升（lift，三情境 FY2032 為 15%／7%／0%）。證據邊界：公司只揭露 AI 推薦的應徵占比約 70%、Career Scout 使用者季增 65%、Talent Scout 使用企業季增 40%（皆 Interested-party，無絕對數、無營收歸因）；ARPJ 年增 H1 FY2026 +37% 的驅動公司歸於 Premium Sponsored Jobs 升級銷售與新客戶，不是 AI，因此 lift 為 Assumed。"),
    ("", "侵蝕：人力替代率＝企業因 AI 少招人（招聘量↓）、以 AI 代理直接篩選而繞過付費職缺曝光，以及求職者 AI 代理大量自動投遞使雇主改向 AI 篩選；在 HR Technology 表現為職缺數與付費曝光流失，在 Staffing 表現為派遣與安置時數被取代，在 MMT 表現為送客流量被 AI 代理分流（三情境 FY2032 HR Technology 4%／10%／22%、Staffing 2%／6%／15%、MMT 1%／4%／10%，皆 Assumed）。"
     "淨效果取決於「ARPJ 價格留存」與「招聘量流失」誰大：職缺數與 ARPJ 同時被觀察（美國：FY2025 職缺 −7%、ARPJ +17%；H1 FY2026 職缺 −3%、ARPJ +37%），表示過去兩年是價格增量大於量的流失，本模型把此關係外推為情境差異。"),
    ("", "推論成本：求職者 AI 代理（Career Scout）與雇主 AI 代理（Talent Scout）的互動次數 × 每次 token 數 × Tokenomics 市場價（讀 Tokenomics v22.0 的 IF_PriceRef 名稱，不自行估價）；公司未揭露 token 量，使用者數與互動次數為 Assumed，成本占營收比極低（見 Sens）。"),
    ("3. 可證偽指標",
     "(1) 美國日均職缺數與 ARPJ 的年增符號：若職缺年增低於 −10% 且 ARPJ 年增同時掉到 +10% 以下，人力替代率高於情境 B；若職缺回升而 ARPJ 維持兩位數，替代率低於情境 A。"
     " (2) 求職者 AI 代理的絕對使用人數與每人投遞份數公布後，與 In 頁 js_u0 區間（0.5–15 百萬人）比對。"
     " (3) HR Technology EBITDA+S 率：H1 FY2026 47.5%、公司 FY2026 指引 46.5%（Interested-party）；若成本美元年增超過 8%（In 頁 cg27 高案 12%），「成本近乎持平」的規模經濟假設即被推翻。"
     " (4) Staffing 歐美澳營收年增（H1 +18%，含匯率）對 Randstad、ManpowerGroup 同期；落後同業超過 5 個百分點表示替代率或份額流失高於基準。"
     " (5) 每任務或每使用者推論成本占 HR Technology 營收比：高於 1% 即須重新校準。"),
    ("4. 與既有五原型（S／U／L／A／P）的對應或差異",
     "HR Technology＝A 的變形：對應項為「查詢→職缺、每次點擊價格→每職缺營收」；差異有二：(a) 需求側是雇主預算而非消費者流量，AI 同時可能提高單價與減少量（雙向）；(b) 公司揭露的是營收除以日均職缺（ARPJ），不是點擊或轉換。S（席位）不適用：Indeed 不按席位計價。"
     "Staffing＝L 完全對應（人數 × 利用率 × 計費時薪；AI 變數＝任務自動化比例與價格保留率），本模型未拆是因揭露不足。MMT＝A 的變形（送客）加 S（SaaS）。"),
    ("", "自建變數（待 unit_economics 擴充）：post_i（美國日均職缺指數）、arpj_i（ARPJ 指數）、rep_hrt（HR Technology 人力替代率）、lift（AI 配對 ARPJ 增量）、rep_stf（Staffing 替代率）、rep_mmt（MMT 分流）、js_u／em_n（AI 代理使用人數）；以上皆無公司揭露的絕對值。"),
    ("5. 日後同次產業複製（SEEK、Persol、Randstad、ManpowerGroup 等）的規格要點",
     "(1) HR Technology 型：先查「付費職缺數」與「每職缺營收」兩個揭露（多數公司只揭露其一或僅給成長率），無者以區域營收成長代替並標明；(2) 成本結構用固定＋變動（美元計）而非全期持平利益率，需附最近兩個半年的成本年增作證據；(3) Staffing 型：查時數、安置人數、分部毛利率，缺則同本模型簡化；(4) 歷史相對倍數的本公司序列若為全公司，須檢查分部間倍數是否同質，不同質者該分部 rel_mult 取 1.00 並列為承重輸入。"),
]
