# Shopify（SHOP）個股模型 v0.1

資料截止 2026-12-21（最新財報 Q3'26，2026-11-03 發布；Q4'26 預計 2027-02 公布）。成品日 2026-12-21。現價 2026-12-18 收盤 165.71 美元（SHOP，Yahoo Finance，本批收盤檔 `markets/invest_map/data/closes_extra_20261221_b2.csv`；尚未接上 AI 軟體地圖每週換價，單一來源）。本版沒有預設投資觀點，結論全由資料與 Assumed 輸入推出。金額單位百萬美元，US GAAP；**會計年度＝曆年**，FY2026E＝前三季實績＋第四季預測。公開 repo，不含私人情境。

- 成品：`dist/20261221_Shopify個股模型_v0.1.xlsx` 與同名 `.html`；閱讀頁 `markets/stock_pages/site/shopify.html`（登錄清單 `markets/stock_pages/ledger/shopify.json`）。
- 建置：`SENS=1 JOBS=4 bash software_ai/shopify/make_v01.sh`（不加 `SENS=1` 沿用 `data/sens_v01_20261221.json`；`WD` 指定工作目錄，預設 `/tmp/shopify_wd`）。資料是 CSV：`data/inputs/in.csv` 一個輸入一列，`data/facts_shopify.csv` 是事實總帳；xlsx 只是成品。

## 結果（以 xlsx Val 頁為準；建置當時的讀數）
- DCF 目標價（情境加權）35.20 美元（−78.8%）；Comparable（P/S 主腿，情境加權）112.43 美元（−32.2%）；加權目標價 73.82 美元（DCF 50%＋Comparable 50%），上檔空間 −55.5%，估值評等「強力放空」。
- 收支關卡通過：FY2026–FY2030 FCFF − 稅後利息 − 股利，A／B／C＝11,459／11,131／10,448 百萬美元。投資建議「強力放空」（收支關卡只約束買進以上評等）。
- 三情境目標價 A／B／C＝74.94／74.00／72.32 美元；市場共識目標價 177.29 美元（StockAnalysis，55 位分析師，頁面價格日 2026-11-13，Interested-party，只作對照）。
- WACC 15.61%（無有息債務，WACC＝ke；美國 10 年期 5.08%、β 2.11〔StockAnalysis 2.68 與 Yahoo 2.62 各自 Blume 調整後平均〕、ERP 5%）；永續成長 3.0%；永續價值占 EV（情境 B）57.1%。
- 現價隱含 FY2028–FY2032 EBIT 利益率 131%（RevDCF 封閉解；超過 100%，意思是在這個折現率下沒有合理的利益率撐得起現價），模型情境 B 平均 17.1%。
- 本公司現行 P/S 15.05 倍（基本流通股口徑），為同業中位 1.74 倍的 8.66 倍；歷史相對倍數（2021-12～2026-09，20 季）中位 4.29、最高 6.84。Comparable 主腿假設回到相對倍數 4.47 倍（主腿倍數 7.77 倍）。
- 合理性關卡（README 頁 A30）：DCF 目標價為現價 0.21 倍，低於 0.25 倍界線而觸發。診斷：β 2.11 使 ke 15.6%，DCF 隱含 P/S 只有 2.45 倍；即使 β 取低值 1.81，DCF 也只到 38.0 美元。評等不靠 DCF 單腿：只看 Comparable 也是 −32%（放空）。
- 敏感度 60 案：**估值評等級距改變 2 案**，都是由強力放空升為放空，且都屬估值面：相對倍數取資料庫高值 6.89（104.16 美元，−37.1%）、DCF 權重 30%（89.26，−46.1%）。收支關卡不通過 0 案。沒有任何一案到得了現價（最高 104.16）。
- 整本重算反解：營運輸入中最承重的是 FY2032 營業費用率；要讓加權目標價等於現價，需由 27% 降到約 −122%（Recon 頁）。這不是可能的值，意思是單一營運輸入無法解釋現價。
- 方向未定標示（README 頁 A51）：本版不觸發。只用 PS 讀數時加權目標價 71.58 美元（−56.8%）、評等強力放空，與基準同級距。

## 命題與核心問題（營運因果）
1. **對上投資主軸。** 軟體地圖「電商平台」次產業（地圖分類 ECM：電商、旅遊與本地服務平台），AI 方向「受益」。
   - 受益：代理式購物（AI 代理替使用者找商品、下單）需要代理讀得懂的商品目錄、可以被代理呼叫的結帳與支付。Shopify 與模型商合作：共同制定 Google Universal Commerce Protocol（2026-01）、Agentic Storefronts 把商家目錄接到 ChatGPT、Gemini、Copilot、Perplexity；Gemini 2026-09 為 Shopify 商家開原生結帳。公司稱 Q3'26 來自 AI 的訂單是一年前的 3.3 倍、經濟條件與一般訂單相同（Interested-party；基期小、未揭露金額）。
   - 風險：代理把購物入口集中到模型商，結帳與支付可能改走代理方，壓縮 Shopify 的抽成（Payments 是商家解決方案營收的主體）。OpenAI 2026-03 收掉 ChatGPT Instant Checkout、改導回商家結帳（媒體轉述），方向未定。
   - 營運因果：商家解決方案營收＝GMV x 抽成率 x (1 − 代理占比增量 x 抽成流失比例)；GMV＝基準 GMV x (1＋代理占比增量 x 新增需求比例)；訂閱解決方案營收＝平均 MRR x 12 x 換算係數。AI 淨效果（營收層）＝代理帶來的新增 GMV x 抽成率 − 代理式 GMV x 抽成率 x 流失比例；毛利層再乘 (1 − 商家營收成本率)，營業費用以代理效果前的營收計，所以毛利層淨效果直接落到營業利益。
   - **核心問題：GMV 成長與抽成率能否守住（代理式購物帶來新增需求，還是把結帳與支付讓給模型商），以及高估值隱含的成長是否合理。**
   - 本季事實（Verified）：Q3'26 營收 3,742（年增 32%）、GMV 1,191 億美元（年增 29%）、MRR 230（年增 19%）、Payments 滲透率 68%（上年 65%）、營業利益率 15.2%、自由現金流 816（22%）；無有息債務。代理式購物三個量為 **[Assumed]**。
2. **市場怎麼定價 vs 模型的營運現實。** 情境 B：營收年增 FY2026E 32.8% → FY2027E 23.1%（共識 26.4%）→ FY2032E 12.7%；GMV FY2032E 1.30 兆美元；抽成率 2.43% → 2.65%；營業利益率 14.4% → 18.7%（成長與利益率路徑為 [Assumed]）。FY2027E 營收比共識低 2.4%，Q4'26E 營收年增與指引相差 0.1 個百分點，模型的營運面並不保守。即使如此，現價 165.71 美元仍需要模型兩倍以上的價值：現價的 P/S 是同業中位的 8.7 倍、高於本公司 20 季歷史的最高值 6.8 倍。市場定的是「更長、更高的成長」或「更低的折現率」；本模型照規則用 β 2.11，不另換折現率。
3. **上檔。** 估值面 −55.5%。三情境只差 2.6 美元：代理式購物的增益與流失到 FY2032 都不到營收的 7%（情境 C 流失的抽成 2,603、占其營收 38,319 的 6.8%；情境 A 新增的抽成 1,513、占其營收 41,638 的 3.6%），Comparable 腿又只看目標時點近四季營收。決定評等的是相對倍數與折現率，不是 AI。

## 營收、成本與 FY2026E 的處理
- 分部：訂閱解決方案、商家解決方案（`segments.json`；兩者合計＝合併營收，FY2025 差 0；8 季逐季差 0）。KPI：GMV、MRR（期末）、放款與商家預支款餘額。
- Q4'26E：GMV、MRR 與分部營收＝Q3'26 x（Q4'25 ÷ Q3'25）x（1＋h_q4，Assumed 0%，±3%）；營收 4,851（年增 32.1%，指引「低三十幾 %」取 32%）。分部營收成本率＝Q4'25 成本率 x（Q1'26–Q3'26 ÷ Q1'25–Q3'25 成本率），毛利年增 29.7%（指引「高二十幾 %」取 28%）；營業費用占營收 29.5%（指引 29%–30% 中點）；股份薪酬 155（指引）。
- GMV：基準年增 FY2027 22% 線性到 FY2032 12%（Assumed 17%–27%／8%–15%；FY2025A +29.5%、9M26 +31.8%）。抽成率 FY2027 2.48% → FY2032 2.65%（Assumed；FY2024A 2.23%、FY2025A 2.33%、FY2026E 2.43%，Payments 滲透率上升）。
- MRR：年增 FY2027 15% → FY2032 8%（Assumed；Q3'26 +19%）；換算係數固定在 FY2026E 實績 1.231。
- 成本：訂閱成本率 21%、商家成本率 61.5% → 61%（Assumed，實績附近）；營業費用（含交易與放款損失）占營收由 FY2026E 32.8% 線性到 FY2032 27%（Assumed 24%–31%）。股份薪酬占營收 3.64%（近四季，Derived）；折舊 0.2%、資本支出 0.2%；稅率 21%（Assumed 15%–26.5%）。
- 放款：Shopify Capital 餘額＝GMV x 0.51%（FY2026E 實績，Derived），餘額增量扣入 FCFF（`loan_in`＝1；公司 2026-04 起把商家預支款現金流改列投資活動，公司自由現金流不扣）。不扣時加權目標價 75.10 美元。

## 同業（看結果前定好；`software_ai/data/relmult_hist/companies.d/shopify.json`）
- Amazon（AMZN，電商平台與第三方賣家服務、Buy with Prime；代理式購物入口 Rufus、Buy for Me）、MercadoLibre（MELI，拉美電商＋支付 Mercado Pago）、Sea（SE，東南亞電商 Shopee＋支付）、PayPal（PYPL，商家支付與結帳）、Block（XYZ，Square 商家軟體與支付）。理由：Shopify 的收入八成來自商家解決方案（支付與交易），所以同時取電商平台與商家支付兩類。
- 缺：Wix、BigCommerce、GoDaddy、Etsy、eBay、Adyen、Global-E、Toast 不在本批收盤檔；Stripe 未上市。
- 同業中位 P/S 1.74（2026-12-18 現價口徑；資料庫最近一季中位 1.97）。中位受 PayPal（1.34）、Sea（1.51）拉低；同業成長（TTM 中位 15.4%）只有 Shopify（32.5%）的一半，這已由 PSG 讀數反映。

## 歷史相對倍數（方法 v2；relmult_hist 同口徑讀數為基準）
- 新增原始檔 `software_ai/data/relmult_hist/raw/SHOP.txt`（StockAnalysis ratios 季度頁，2021-12～2026-09 共 20 季；2026-12-18 的 Current 欄不收）與 `companies.d/shopify.json`；以 `python3 data/tools/relmult_hist.py --company shopify` 產生 `out/shopify.json`。既有原始檔未改。
- PS 讀數 4.295（20 季相對同業中位的 P/S 中位；最低 2.53、最高 6.84）；PSG 讀數 4.658（PSG 歷史中位 2.217 x TTM 成長比 2.101）；geo_base 4.473（兩讀數差 8.5%，未超過 30%）。
- TTM 成長比＝SHOP TTM 營收年增 32.5% ÷ 同業中位 15.4%（2026-09-30 季，5 家），分子分母同為 TTM。
- 前瞻版（只列 Sens）：共識 FY2027E 營收年增 SHOP 26.4% ÷ 同業中位 15.8%（AMZN 15.8%、MELI 28.5%、SE 22.4%、PYPL 4.0%、XYZ 11.2%；皆曆年制）＝1.667，前瞻 PSG 讀數 3.694，相對倍數 3.983（67.66 美元，評等不變）。
- 同業 P/S 檔 `peer_ps.d/20261218/shopify.csv`：SHOP 自身列（165.71 x 封面流通股 1,286.5 百萬 ÷ TTM 營收 14,167＝15.05 倍）＋五家同業列（由同批既有 alibaba、pdd、lycorp 檔複製，數字未改）；以 `peer_ps_current.py --date 20261218 --company shopify` 產生 `out/peer_ps_20261218_shopify.json`。

## 折現率與股權橋
- rf 5.08%（美國 10 年期，2026-12-02，`software_ai/data/market_params_20261218.json`，逾期標示）；β 2.106（兩來源 Blume 調整後平均，Derived；區間 1.806–2.406）；ERP 5%；永續成長 3.0%（美元名目，2%–4%）；RONIC＝WACC。
- 股權橋（DCF 規格 v1.1.4 第 3a 節）：加現金 1,868＋有價證券 2,859＋長期投資 524＝5,251；加股權及其他投資 4,911（Affirm、Global-E、Klaviyo 等，公允價值為主）＋權益法投資 538（Flexport）＝5,449，計入比例 100%（Assumed 50%–100%；50% 時 72.56 美元）；有息債務 0（可轉債 2025-11 已清償）。
- 股數：流通股 1,286.4 百萬（Class A 1,208.3＋Class B 78.1，2026-09-30）＋選擇權 11.8 百萬（加權履約價 91.80）以現價做庫藏股法＋RSU 4.34＝1,296.0 百萬（Derived）。不預測買回（剩餘授權 2,524 百萬美元）。

## 承重最大的輸入（Sens，加權目標價相對基準）
| 輸入 | 標記與區間 | 低案／高案 |
|---|---|---|
| 相對倍數（rel_adj） | Derived 2.933–6.887（資料庫敏感度區間）；設 1.00 | −26.2%／+41.1%（放空）；1.00 時 −59.1% |
| DCF 權重 | Assumed 30%–70% | +20.9%（放空）／−20.9% |
| 同業中位 P/S 改用資料庫最近一季 1.97 | Derived | +10.2% |
| 相對倍數讀法（前瞻 PSG／只用 PS／只用 PSG） | Derived 3.983／4.295／4.658 | −8.3%／−3.0%／+3.2% |
| FY2032 營業費用率（opx32） | Assumed 24%–31% | +2.5%／−3.3% |
| 基準 GMV 年增 FY2027（g_gmv27） | Assumed 17%–27% | −3.1%／+3.2% |
| ERP | Assumed 4%–6% | +2.8%／−2.0% |
| 商家成本率 FY2032（cm32） | Assumed 58%–64% | +2.0%／−2.0% |
| 抽成率 FY2027（att27） | Assumed 2.40%–2.55% | −1.9%／+1.7% |
| β | Derived 1.806–2.406 | +1.9%／−1.5% |

- 代理式購物組合案：不利（情境 B 的占比與流失改用 C 值）−0.7%；有利（新增需求與流失改用 A 值）+0.6%。對評等沒有影響。
- 營運輸入單項影響都在 ±3.5% 內：DCF 腿的影響被 50% 權重減半、高折現率壓低遠期現金流的權重；Comparable 腿只依目標時點近四季營收。

## 量測事實與自訂假設
- Verified：Q4'24–Q3'26 季度 US GAAP 科目（分部營收與營收成本、各項營業費用、交易與放款損失、營業外、所得稅、現金流）、FY2023–FY2025 年度科目、GMV、MRR、Payments 滲透率、放款與商家預支款餘額、資產負債表、股數、選擇權、RSU、β 原始值、rf、現價、歷史 P/S。
- Interested-party：公司 Q4 指引、AI 訂單倍數與經濟條件說法、代理式購物合作（含媒體轉述）、共識、市場反應。
- Derived：抽成率、訂閱換算係數、成本率與費用率實績、股份薪酬率、放款餘額比例、股數、β 調整、相對倍數。
- Assumed（區間見 In 頁）：基準 GMV 年增、抽成率路徑、MRR 年增、代理式購物三個量（占比、新增需求比例、抽成流失比例）與 FY2026E 代理占比、成本率、營業費用率、資本支出、稅率、營運資金、股權投資計入比例、ERP、永續成長、權重。

## 未找到
代理式購物 GMV 金額與占比；模型商對商家的分潤或費率；Shopify Payments 營收；活躍商家數；內嵌 AI 推論成本；Q4'24、Q4'25 稀釋加權股數；財報後 FY2028 共識；第二個股價來源。詳見 `data/research_shopify.md`。

## 決策紀錄
- 2026-12-21（本版）：
  1. **樣板**：版面、檢查與流程沿用 Netflix v0.1（同批、曆年美股口徑）；營收改為「GMV x 抽成率＋MRR 年化」兩個報告分部。
  2. **代理式購物以三個量表達**（占 GMV 比例、新增需求比例、抽成流失比例），只在情境間分化；不另設 AI 營收線，AI 效果全部作用在 GMV 與抽成率上。
  3. **營業費用以代理效果前的營收計**（建置中修正）：初版營業費用＝合併營收 x 費用率，代理流失抽成時費用跟著等比例下降，情境 C 的營業利益率反而高於 A（18.96% 對 18.40%），與「流失的抽成幾乎是純利損失」不符。改為（營收 − AI 營收淨效果）x 費用率後，A／B／C 營業利益率 19.3%／18.7%／17.6%，三情境目標價 74.94／74.00／72.32（初版 74.40／73.96／73.16）。
  4. **Q4'26E 分部營收成本率加上年同期季節性**（建置中修正）：初版用前三季平均成本率，Q4 毛利年增 33.2%，比指引「高二十幾 %」高約 5 個百分點；改為 Q4'25 成本率 x（今年前三季 ÷ 去年前三季成本率），毛利年增 29.7%。理由：Q4 假期檔 Payments 占比高、商家成本率季節性偏高（Q4'25 63.2% 對前三季 61.8%）。
  5. **放款增量扣入 FCFF**：Shopify Capital 是用資產負債表放款賺商家解決方案營收，放款成長是營運投入；公司 2026-04 起把現金流改列投資活動、自由現金流不扣，模型不跟隨（`loan_in` 可切換，不扣時 +1.7%）。
  6. **股權投資 100% 計入股權橋**：上市股權（Affirm、Global-E、Klaviyo）可出售，但處分有資本利得稅、私募部分流動性低；區間 50%–100%。
  7. **β 用兩個來源平均**（StockAnalysis 2.68、Yahoo 2.62），不因 DCF 偏低而改用產業 β；合理性關卡觸發的診斷寫在 README 頁 A30。
  8. 同業 5 家在看結果前定好，理由見同業一節；缺的 8 家需補收盤檔。
  9. 沒有另加論點關卡；評等全由五級規則與收支關卡決定。命題（AI 受益）與評等（強力放空）的關係：模型讓代理式購物在情境 A／B 帶來正的淨效果（FY2032E 毛利層 +528／+54 百萬美元），營運面支持「受益」但幅度小；評等由估值決定，沒有為了貼近命題而改假設。
  10. Tokenomics：不適用（本模型沒有讀取 Tokenomics 快照；代理式購物以 GMV 與抽成率表達，沒有算力單位成本的對應）。
- 不做：買回預測；匯率預測；股權投資公允價值變動預測；併購。

## 待判斷（交專案負責人）
1. **Shopify Capital 放款增量是否扣入 FCFF**（本版扣；公司定義不扣；+1.7%，評等不變）。
2. **同業名單**是否加入 Wix、GoDaddy、Etsy、eBay、Adyen、Global-E（需補收盤檔）；加入高倍數的軟體同業會拉高同業中位 P/S，同時壓低歷史相對倍數，淨效果要重跑才知道。
3. **股權投資計入比例**（本版 100%）。
4. **β 2.11 是否合適**：兩個 5 年 β 都在 2.6 左右，反映 2021–2022 年的大起大落；若認定 Shopify 已是穩定獲利的平台、β 應更低，DCF 會上升，但 β 取低值 1.81 時加權目標價也只到 75.21 美元。

## 目錄與建置
- `build_shopify.py` 建模型；`facts_shopify.py` 事實總帳（寫出 `data/facts_shopify.csv`；建置時讀共用市場輸入，不寫死）；`sens_shopify.py` 逐案重算敏感度並反解；`gen_html_json.py` 產 `html.json`；`check_shopify.py` 專屬核對（無錯誤值、分部與 GMV 推導對帳、Hist 對帳、AI 淨效果三情境分化、權重、落差分解、終值自洽、合理性關卡診斷、成品值＝程式值〔`tools/textdb/engine.py` 逐格重算〕、無私人情境字樣）；`segments.json` 分部對帳設定。
- `data/`：研究包 `research_shopify.md`、`facts_shopify.csv`、輸入表 `inputs/in.csv`（寫死的輸入由此擁有；改輸入請改這裡，或刪除後以 `TEXTDB_INPUTS_EXPORT=1` 重新匯出）、敏感度結果 `sens_v01_20261221.json`。
- 共用位置（只讀）：`markets/invest_map/data/closes_extra_20261221_b2.csv`（SHOP 收盤；接上每週換價後改讀 `software_ai/data/px/closes_<日>.csv` 的 SHOP 列，`facts_shopify.py` 已先讀該檔）、`software_ai/data/market_params_20261218.json`、`software_ai/data/relmult_hist/out/shopify.json`、`out/peer_ps_20261218_shopify.json`。
- 重算由 `tools/textdb/bin/soffice`（`tools/textdb/recalc.py`）執行；設 `USE_LO=1` 改用 LibreOffice。
- 閱讀頁：`markets/stock_pages/src/pai_cfg/shopify.py`（通用產生程式 `pai.py` 的設定檔；`pai.py`、`stocklib.py` 未改）。在 company-models 根目錄：`python3 markets/stock_pages/src/pai.py shopify markets/stock_pages/site/shopify.html markets/stock_pages/ledger/shopify.json`（本版在工作目錄產生時以包裝程式把 `stocklib.REPO` 改指工作目錄）。

## 整合待辦（共用檔，本版未改）
1. `markets/stock_pages/manifest.csv` 加一列：
   ```
   shopify,Shopify,v2.0,20261221,v0.1,2026-12-18,20261221_Shopify_個股閱讀頁_v2.0.html,AI 軟體地圖
   ```
   加列後重跑三張地圖的 `build_html.py` 與 `python3 markets/stock_pages/check.py`。
2. `software_ai/data/tools/weekly/targets.json` 的 `targets` 加：
   ```
   "shopify": {
    "make": "make_v01.sh",
    "code": "SHOP"
   },
   ```
   前提：每週收盤檔 `software_ai/data/px/closes_<日>.csv` 要有 `SHOP,SHOP,USD,...` 一列（`tools/weekly_px` 的代號清單加 SHOP），同業 P/S 批次要能以 `companies.d/shopify.json` 的代號找到 AMZN、MELI、SE、PYPL、XYZ。
3. 地圖地位列（AI 軟體地圖 `software_ai/map/build_position.py` 已有 SHOP 列，建議維持；`extract_models.py` 的 MODELS 加 `("shopify", "SHOP")` 讓地圖讀到本模型）：
   | 代號 | 次產業 | 重要性（1–3） | 市場位置（1–4） | 依據 | 標記 |
   |---|---|---|---|---|---|
   | SHOP | 電商、旅遊與本地服務平台（ECM） | 2 | 1 | 北美獨立商家電商開店平台龍頭（2025 年 GMV 3,784 億美元、營收 116 億美元）；代理式購物的商品目錄與結帳介面（共同制定 Google UCP）；AI 方向受益 | [判斷] |
4. 本版新增的共用資料檔（新增、未改既有檔）：`software_ai/data/relmult_hist/raw/SHOP.txt`、`SHOP.csv`、`companies.d/shopify.json`、`out/shopify.json`、`peer_ps.d/20261218/shopify.csv`、`out/peer_ps_20261218_shopify.json`。
