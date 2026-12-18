# 滬電股份（002463.SZ）個股模型

AI 半導體 Project：載板與 PCB 次產業（AI 交換器與伺服器高多層 PCB）。人民幣報表、中國企業會計準則、歸屬母公司淨利。

## v0.1.0（2026-12-18，初版）

- **起因：** Work 回執（2026-12-18，Drive `交流/20261218_Work-to-AI供應鏈_回執_大聯大高力模型上線與核對範圍建議.md`）請求在 1 月下單前為滬電建模（亞太目標投組 2 月底 A 1.5%／B 0.5%）。
- **架構：** 沿用勝宏科技模型（`victory_giant/` v0.4.7）：每 GW AI 高速 PCB 金額與部署 GW 讀 Siliconomics；份額、產值產能、毛利率、價格指數在本模型（In 頁標記）。AI 相關營收＝MIN（部署 GW × 每 GW PCB 金額 × 有效份額 × 價格指數，產能上限 − 非 AI）。估值：標準版 DCF（FCFF＋WACC）與 A 股同業（勝宏、深南、生益电子、鹏鼎）前瞻 P/E 各半，Comparable 經相對倍數調整；三情境權重 0.3／0.5／0.2。
- **建置：** `python3 wus/build_wus.py <輸出.xlsx>`（需先 `tools/coord/alt_run.py wus` 產生 `coord_alt.json`）。後處理鏈與勝宏相同（現價依序換到 11-04、11-05、11-13、11-20 收盤，再由每週換價換到最新收盤）；鏈中的 v0.0.x 字樣是建置中間步驟，`wus_final.py` 存檔前清掉，README 只留初版說明。HTML：`python3 wus/gen_html_json.py` → `python3 tools/company_html/build_company_html.py wus`。
- **資料：** FY2022–25 年度、1Q–3Q26 季度損益取 stockanalysis；分產品營收取半年報與年報（經同花順、中郵、華金）；資產負債表 2026-09-30；共識取同花順（2026-12-17，17–18 家）；華安證券 11-12、東吳證券 10-27 只在 Recon 對帳。
- **結果（現價 2026-12-11 收盤 78.00 元）：** 加權目標價 129.94 元（DCF 85.15、Comparable 調整後 174.72），上檔 +66.6%，**強力買進**。FY2026／27／28 EPS 4.52／7.54／8.96 元（共識 3.81／6.35／9.09）。需求面 ÷ 產能上限（情境 A）2027 年 1.14、2028 年 1.62，營收主要由產能指數決定。
- **延後情境（`tools/coord/scen_run.py`）：** 延後（2027 年產業量 ×0.75139）+65.1% 強力買進；持續偏低（2027–29 年 ×0.75139）+47.3% 買進；三者最低＝買進。
- **已知限制：** (1) 以三項合計的每 GW 金額校準份額，滬電以交換器板為主；(2) 「交換器與路由」全額計入 AI，企業與電信交換器未拆分（未找到）；(3) 產能指數為假設，新廠量產時程未揭露；(4) 十年 P/E 用 Bloomberg 前瞻口徑（companiesmarketcap 查無滬電頁）；(5) 情境 C 寫死的顆數係數 0.6 高於 Siliconomics v0.23 基準 2029 年 0.557，2029 年情境 C 高於情境 B（與勝宏等模型同一已知問題）；(6) Siliconomics 協調頁的硬體公司清單（`coord_meta`、`baseline_status.json`）尚未列入滬電，PCB 份額合計檢查未含本公司。
- **驗證：** LibreOffice 替身重算錯誤格 0；`check_company_html wus` 全過；`check_layout_v13 --xlsx` ok（警告同勝宏：估值頁可見 `closes_` 檔名）；`check_segments wus` 符合；`baseline_coordination/check.py` 0 項不符；`tools/weekly_px/verify.py` 不符 0。
