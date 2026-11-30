# Recruit Holdings（東證 6098）個股模型 v0.1

資料截止日 2026-11-27 收盤（FY2026 第 2 季決算 2026-11-11；現價 16,700 日圓）。本版沒有做先驗：投資觀點全由 Assumed 輸入與公開資料推出。公開 repo，不含個人情境。

## 命題
人力替代率 × 招聘量。HR Technology（Indeed、Glassdoor）為原型 A 變形：營收＝美國日均付費職缺指數 × ARPJ 指數（歐洲與日本以成長率），以美元建模、匯率凍結 159.2；Staffing 為原型 L（以營收成長 ×（1 − 人力替代率）簡化）；MMT 簡化為營收成長加分流。三情境 A／B／C 只在四個 AI 驅動分化：FY2032 人力替代率 4%／10%／22%、ARPJ 增量 15%／7%／0%，權重 25／50／25（Assumed）。推論成本只讀 Tokenomics v22.0 快照（`data/tokenomics_snapshot_v22.0.json`），不自行估 token 價格。

## 分部口徑
採 2025-04-01 重編後的最新分部：HR Technology、Staffing、Marketing Matching Technologies（MMT），加 Adjustments（分部間消除）。重編內容與對照見 `data/research_recruit.md`；`segments.json` 供 `tools/segment_check` 對帳（4 個分部、3 條子列、1 個核對列通過）。

## 股數與買回
稀釋股數＝發行 1,472.504 百萬 − 庫藏 86.326 百萬 ＋ 股票交付信託 41.858 百萬 ×（1 − 沒收率 0.666）＋ 選擇權。買回授權餘額視為價值中性（以公平價買回不改每股價值，已買回部分已反映在庫藏股與現金）。淨債務＝借款 ＋ 租賃負債 − 現金（淨現金 7,077.76 億日圓）。

## 結論（v0.1 建置結果，以 xlsx 為準）
DCF 目標價 11,022 日圓、Comparable 6,891 日圓（三分部 rel_mult 皆取 1.00）、加權目標價 8,956 日圓，對現價 16,700 日圓上檔 −46.4%，評等放空。DCF 單獨約 −34%，Comparable 約 −59%。SBC 加回的 DCF 目標價見 xlsx（對照，不進加權）。Comparable 腿在 HR Technology 可信度低（見下）。

同版修正紀錄（2026-11-30 獨立核對必修）：原版 HR Technology 與 MMT 的 rel_mult 取 Recruit 全公司歷史相對值（0.32、1.71），口徑錯誤已修（見下）；原版結論為 DCF 11,043／Comparable 3,539／加權 7,291／−56.3%／強力放空，修正後 11,022（β 改 Blume 調整 0.99 → 0.993 所致）／6,891／8,956／−46.4%／放空。

## G3 合理性關卡
原版觸發：投資建議為強力放空。診斷改寫如下（全文見 README 工作表 A42，原文：`diag_recruit.py`）：原版 Comparable 腿的 rel_mult 把 Recruit 全公司的歷史相對值（HR Technology 0.32、MMT 1.71）套到分部。全公司被低利潤的 Staffing 稀釋，套到高利潤的 HR Technology 等於重複扣一次，且違反複製規則 (4)「分部間不同質者，該分部 rel_mult 取 1.00」；此口徑錯誤已修，三分部 rel_mult 皆取 1.00（In 頁承重 Assumed，區間 0.7–1.5）。修正後關卡未觸發（DCF ÷ 現價約 0.66、EV 為正、FY2026E 營收／EBITDA+S／營業利益對公司指引差距皆在 ±1%）。DCF 讀數（單獨約 −34%）與 Comparable 讀數（約 −59%）並列：兩法同向，「放空」站得住；「強力放空」取決於 rel_mult 口徑，且同業價格 13 列中 10 列逾期（Sens 加權目標價：三分部同取 0.7 為 7,921（−52.6%，強力放空）、全公司對分部加權同業 P/S 的歷史中位 0.640 乘在加總上為 7,714（−53.8%，強力放空）、三分部取工具輸出讀數為 8,789（−47.4%，放空）、修正前口徑為 7,280）。反解：現價需 FY2028–FY2032 營業利益率約 44%（基準約 26%），或美國 ARPJ 年增整體平移約 +17 個百分點（修正前約 +20）。

## 與標準規格的偏離與 Assumed 重點
1. 三分部 rel_mult 皆取 1.00：工具輸出讀數（HR Technology 0.32、Staffing 7.75、MMT 1.71）是 Recruit 全公司序列對各分部同業的歷史相對值，分部間不同質，套到分部會重複扣除或重複計入；Sens 以『各分部取工具輸出讀數』『全公司對分部加權同業 P/S 的歷史中位 0.640（20 季，範圍 0.20–1.72）乘在加總上』『修正前口徑』三案對照。
2. psg_only 不可算（有效點不足 12），ps_only 等於基準。
3. HR Technology 以美元建模，匯率凍結 159.2（H1 FY2026 平均）。
4. MMT 子列差異 0.162 超過 0.15 的四捨五入界線，核對容差設 0.2 並於程式註明。
5. 同業 P/S 價格日多數逾期（10 列，共 13 列），已在 Peers 與 Val 標示。

## 承重 Assumed 輸入（Sens 加權目標價區間，基準 8,956；以下皆為加權目標價的變動，DCF 目標價另見 Sens 頁 DCF 欄）
- ARPJ 年增路徑 arpj27 低／高 7,471–10,909、arpj32 8,417–9,540、arpj26 8,421–9,313；整體平移 arpj_shift ±5 個百分點 7,511–10,721。
- 相對倍數（三分部 Assumed 1.00，區間 0.7–1.5）：rel_hrt 8,098–10,387、rel_stf 8,889–9,068、rel_mmt 8,847–9,139；三分部同時 0.7／1.5 為 7,921／10,681；同業中位 P/S（HR Technology）psm_hrt 8,045–13,076。
- 美國職缺指數 post27 7,664–9,993；HR Technology 成本年增 cg27 低／高 9,335／7,979；DCF 權重 8,130–9,782；β（0.8–1.2）9,679–8,363。

## 未找到
職缺數與 ARPJ 絕對水準、Career Scout 與 Talent Scout 絕對使用數、AI 營收、AI 推論成本金額、Staffing 時數與安置人數與分部毛利率、使用權資產取得金額、選擇權／可轉債數量、第二來源 β（β 取單一來源經 Blume 調整：0.67 × 0.99 ＋ 0.33 ＝ 0.993，記於 In 頁 beta 列）、FY2026／FY2027 共識營收與 EPS（kabuyoho 被限流）。詳見研究包第 9 節。

## 本次產業的單位經濟原型（人資：招聘量 × 每職缺價格；Staffing 為人力）

### 1. 營收恆等式

HR Technology（Indeed、Glassdoor；按效果計價的職缺平台，原型 A 的變形）：營收＝Σ區域［日均付費職缺數 × 每職缺營收 ARPJ］。ARPJ 為公司定義：美國 HR Technology 營收 ÷ 美國日均職缺數（FY2025 簡報 slide 40），美國是唯一揭露職缺與 ARPJ 年增的區域（FY2025 美國營收 US$5,314m，占 HR Technology 美元營收 55%）；歐洲及其他、日本只揭露區域營收，本模型以區域成長率推算。對照原型 A「查詢 × 廣告負載 × 點擊率 × 每次點擊價格」：職缺數取代查詢量，ARPJ（含 Sponsored Jobs 競價與 Premium 升級）取代每次點擊價格；需求側是雇主的招聘預算與招聘量，不是消費者流量。

Staffing（原型 L）：營收＝派遣與安置人數 × 利用率 × 計費時薪（含加成）。公司不揭露時數與人數（未找到），只揭露日本、歐美澳兩條營收；本模型以營收成長 ×（1 − 人力替代率）簡化，並標「待 unit_economics 擴充」。

MMT（Beauty、Dining、Travel、Housing 的送客，以及 SaaS）：營收＝送客流量 × 每次送客收益＋SaaS 訂閱；公司只揭露 Lifestyle、Housing & Real Estate、Others 三條營收，本模型以成長率 ×（1 − 流量分流）簡化。

### 2. AI 進入的變數

增量：AI 配對與排序提高每筆成交的價值，反映為 ARPJ 上升（lift，三情境 FY2032 為 15%／7%／0%）。證據邊界：公司只揭露 AI 推薦的應徵占比約 70%、Career Scout 使用者季增 65%、Talent Scout 使用企業季增 40%（皆 Interested-party，無絕對數、無營收歸因）；ARPJ 年增 H1 FY2026 +37% 的驅動公司歸於 Premium Sponsored Jobs 升級銷售與新客戶，不是 AI，因此 lift 為 Assumed。

侵蝕：人力替代率＝企業因 AI 少招人（招聘量↓）、以 AI 代理直接篩選而繞過付費職缺曝光，以及求職者 AI 代理大量自動投遞使雇主改向 AI 篩選；在 HR Technology 表現為職缺數與付費曝光流失，在 Staffing 表現為派遣與安置時數被取代，在 MMT 表現為送客流量被 AI 代理分流（三情境 FY2032 HR Technology 4%／10%／22%、Staffing 2%／6%／15%、MMT 1%／4%／10%，皆 Assumed）。淨效果取決於「ARPJ 價格留存」與「招聘量流失」誰大：職缺數與 ARPJ 同時被觀察（美國：FY2025 職缺 −7%、ARPJ +17%；H1 FY2026 職缺 −3%、ARPJ +37%），表示過去兩年是價格增量大於量的流失，本模型把此關係外推為情境差異。

推論成本：求職者 AI 代理（Career Scout）與雇主 AI 代理（Talent Scout）的互動次數 × 每次 token 數 × Tokenomics 市場價（讀 Tokenomics v22.0 的 IF_PriceRef 名稱，不自行估價）；公司未揭露 token 量，使用者數與互動次數為 Assumed，成本占營收比極低（見 Sens）。

### 3. 可證偽指標

(1) 美國日均職缺數與 ARPJ 的年增符號：若職缺年增低於 −10% 且 ARPJ 年增同時掉到 +10% 以下，人力替代率高於情境 B；若職缺回升而 ARPJ 維持兩位數，替代率低於情境 A。 (2) 求職者 AI 代理的絕對使用人數與每人投遞份數公布後，與 In 頁 js_u0 區間（0.5–15 百萬人）比對。 (3) HR Technology EBITDA+S 率：H1 FY2026 47.5%、公司 FY2026 指引 46.5%（Interested-party）；若成本美元年增超過 8%（In 頁 cg27 高案 12%），「成本近乎持平」的規模經濟假設即被推翻。 (4) Staffing 歐美澳營收年增（H1 +18%，含匯率）對 Randstad、ManpowerGroup 同期；落後同業超過 5 個百分點表示替代率或份額流失高於基準。 (5) 每任務或每使用者推論成本占 HR Technology 營收比：高於 1% 即須重新校準。

### 4. 與既有五原型（S／U／L／A／P）的對應或差異

HR Technology＝A 的變形：對應項為「查詢→職缺、每次點擊價格→每職缺營收」；差異有二：(a) 需求側是雇主預算而非消費者流量，AI 同時可能提高單價與減少量（雙向）；(b) 公司揭露的是營收除以日均職缺（ARPJ），不是點擊或轉換。S（席位）不適用：Indeed 不按席位計價。Staffing＝L 完全對應（人數 × 利用率 × 計費時薪；AI 變數＝任務自動化比例與價格保留率），本模型未拆是因揭露不足。MMT＝A 的變形（送客）加 S（SaaS）。

自建變數（待 unit_economics 擴充）：post_i（美國日均職缺指數）、arpj_i（ARPJ 指數）、rep_hrt（HR Technology 人力替代率）、lift（AI 配對 ARPJ 增量）、rep_stf（Staffing 替代率）、rep_mmt（MMT 分流）、js_u／em_n（AI 代理使用人數）；以上皆無公司揭露的絕對值。

### 5. 日後同次產業複製（SEEK、Persol、Randstad、ManpowerGroup 等）的規格要點

(1) HR Technology 型：先查「付費職缺數」與「每職缺營收」兩個揭露（多數公司只揭露其一或僅給成長率），無者以區域營收成長代替並標明；(2) 成本結構用固定＋變動（美元計）而非全期持平利益率，需附最近兩個半年的成本年增作證據；(3) Staffing 型：查時數、安置人數、分部毛利率，缺則同本模型簡化；(4) 歷史相對倍數的本公司序列若為全公司，須檢查分部間倍數是否同質，不同質者該分部 rel_mult 取 1.00 並列為承重輸入（本模型三分部皆如此處理）。

## 目錄與建置
- `build_recruit.py` 建模型；`sens_recruit.py` 逐案重算敏感度；`gen_html_json.py` 產 html.json；`check_recruit.py` 專屬核對；`facts_recruit.py` 事實單一來源；`proto_recruit.py` 單位經濟原型文字（README 工作表與本檔共用）；`diag_recruit.py` 關卡診斷文字；`segments.json` 分部對帳設定。
- `data/`：研究包（research_recruit.md、facts_recruit.csv、segments.json）、Tokenomics 快照、敏感度結果。
- 建置：`SENS=1 JOBS=2 bash software_ai/recruit/make_v01.sh`（不加 SENS=1 沿用既有敏感度 JSON）。成品在 `dist/`（xlsx 與 html）。
- 共用區新增檔：`software_ai/data/relmult_hist/companies.d/recruit.json`、`peer_ps.d/20261127/recruit.csv`、`raw/` 下各同業檔。
