# Booking Holdings（BKNG）個股模型 v0.1

資料截止 2026-12-21（最新財報 Q3'26，2026-11-03 發布；Q4'26 預計 2027-02 公布）。成品日 2026-12-21。現價 2026-12-18 收盤 153.22 美元（BKNG，Yahoo Finance，本批收盤檔 `markets/invest_map/data/closes_extra_20261221_b2.csv`；2026-04-02 一拆二十五後；尚未接上 AI 軟體地圖每週換價，單一來源）。本版沒有預設投資觀點，結論全由資料與 Assumed 輸入推出。

- 成品：`dist/20261221_Booking個股模型_v0.1.xlsx` 與同名 `.html`；閱讀頁 `markets/stock_pages/site/booking.html`（登錄清單 `markets/stock_pages/ledger/booking.json`）。
- 建置：`SENS=1 JOBS=4 bash software_ai/booking/make_v01.sh`（不加 `SENS=1` 沿用 `data/sens_v01_20261221.json`；`WD` 指定工作目錄，預設 `/tmp/booking_wd`）。資料是 CSV：`data/inputs/in.csv` 一個輸入一列，`data/facts_booking.csv` 是事實總帳；xlsx 只是成品。

## 結果（以 xlsx Val 頁為準；建置當時的讀數）
- DCF 目標價（情境加權）160.86 美元（+5.0%）；Comparable（P/S 主腿，情境加權）129.57 美元（−15.4%）；加權目標價 145.21 美元（DCF 50%＋Comparable 50%），上檔空間 −5.2%，估值評等「中立」。
- 收支關卡通過：FY2026–FY2030 FCFF − 稅後利息 − 股利，A／B／C＝37,507／36,137／32,585 百萬美元。投資建議「中立」。
- 三情境目標價 A／B／C＝154.21／147.76／131.12 美元；市場共識目標價 215.53 美元（StockAnalysis，36 位分析師，頁面價格日 2026-11-13，Interested-party，只作對照）。
- WACC 9.53%（美國 10 年期 4.98%〔2026-12-18〕、β 1.09〔StockAnalysis 1.14 與 Yahoo 1.13 各自 Blume 調整後平均〕、ERP 5%、有息債務 20,061 百萬美元、股權權重 85%）；永續成長 3.0%；永續價值占 EV（情境 B）59.3%。
- 現價隱含 FY2028–FY2032 EBIT 利益率 35.2%（RevDCF 封閉解），模型情境 B 平均 34.4%：現價與模型基準情境的營運路徑相近。現價＝情境 B FY2027E 本益比 13.7 倍（GAAP、不預測買回）。
- 本公司現行 P/S 4.06 倍（基本流通股口徑），為同業中位 2.69 倍的 1.51 倍；Comparable 主腿假設回到歷史相對倍數 1.17 倍（主腿倍數 3.15 倍），這是 Comparable 低於現價的主因（落差分解：相對倍數重估 −37.9 美元／股）。
- 合理性關卡（README 頁 A30）：DCF 目標價為現價 1.05 倍，未觸發；終值自洽。
- 敏感度 84 案（單項、組合、診斷）：**估值評等級距改變 1 案**——相對倍數取資料庫低值 0.437（104.64 美元，−31.7%，放空），屬估值面。收支關卡不通過 0 案。營運面最差的組合案（AI 極端不利＋抽成率同時降到 13%）116.15 美元（−24.2%），仍在中立區間但已貼近放空界線。
- 整本重算反解：營運輸入中最承重的是 FY2032 行銷費用占總預訂額；要讓加權目標價等於現價，需由 4.6% 降到約 4.07%（Recon 頁）。這是一個可能的值（FY2024–FY2025 實績 4.40%），意思是現價只需要行銷效率小幅改善就站得住，模型沒有找到明顯錯價。

## 命題與核心問題（營運因果）
1. **對上投資主軸。** 軟體地圖「電商、旅遊與本地服務平台」次產業（地圖分類 ECM），AI 方向「分歧」，是「被 AI 代理侵蝕」的代表命題。
   - 侵蝕：AI 代理（ChatGPT、Gemini、Google AI Mode）可以直接替使用者比價訂房，繞過 Booking 最大的獲客入口（付費搜尋與 SEO），把比價權與通路費拿走、壓低抽成。Google AI Mode 2026-08 起在美國提供對話內訂房，夥伴同時有 Booking.com、Priceline、Expedia、Trip.com 與 Marriott、Hilton、IHG 等直訂連鎖（Skift，Interested-party）。
   - 後端：代理要完成訂房仍需要庫存、價格、評論、會員與支付；在 Google AI Mode 裡飯店或 OTA 仍是交易方（merchant of record），公司也與 OpenAI 做付費轉介。
   - 可驗證的現況：AI 轉介的間夜「遠低於」Booking.com 間夜的 1%（公司法說，Interested-party）；行銷費用占總預訂額 Q3'26 4.75%（上年 4.71%），10-Q 寫明 SEO 下降、聯盟行銷成長較快（Verified）；直接通路約五成五，2026 年起說法由「年增」改為「與上年相近」（Interested-party）。
   - 營運因果：總預訂額＝間夜數 x 每間夜總預訂額 x (1＋AI 代理占比增量 x 新增需求比例)；商家／代理營收＝各自總預訂額 x 抽成率 x (1 − 代理占比增量 x 抽成流失比例)；廣告及其他另以年增推。AI 代理三個量（占總預訂額、新增需求比例、抽成流失比例）都是 **[Assumed]**。
   - **核心問題：間夜成長與抽成率能否維持（AI 代理帶來新增需求、讓 Booking 成為代理的後端，還是繞過搜尋入口並壓低抽成），以及直接流量占比能否守住。**
2. **市場怎麼定價 vs 模型的營運現實。** 情境 B：間夜 FY2025A 1,235 → FY2032E 1,690 百萬（FY2027 +5% 線性到 +4%）；每間夜總預訂額 150.7 → 179.2 美元；整體抽成率 13.82% → 13.14%（AI 代理占總預訂額 FY2032 15%、其中新增需求 15%、抽成流失 25%）；營業利益率 FY2027E 35.2% → FY2032E 33.9%。AI 代理使 FY2032E 營業利益淨減 1,059 百萬美元（情境 C 淨減 4,342）。現價隱含的利益率（35.2%）與情境 B（34.4%）相近，所以「市場已在定價一段溫和的侵蝕」與模型一致；這是對照計算，不是對市場心理的推論。共識目標價 215.53 比現價高 41%，賣方的 AI 假設未揭露。FY2027E 營收 31,221 百萬美元，比共識低 0.9%；Q4'26E 間夜、總預訂額、營收年增對齊公司指引中點。
3. **上檔。** −5.2%，中立。三情境只差 23 美元；單一 AI 輸入的影響在 ±2% 內（目標時點的 Comparable 腿只看近四季營收，AI 效果到 FY2032 才放大，又被 DCF 50% 權重減半）；只有極端組合（−15% 至 −20%）才接近評等界線。決定評等方向的是相對倍數，不是 AI。

## 營收、成本與 FY2026E 的處理
- 營收三類：商家、代理、廣告及其他（`segments.json`；FY2025 合計＝合併營收 26,917，差 0；8 季逐季差 0，Q3'26 含 FTC 減項 −900）。Booking 只有一個報告部門。KPI：間夜、商家與代理總預訂額。
- Q4'26E：各列＝Q3'26 x（Q4'25 ÷ Q3'25）x（1＋調整係數）；間夜用 h_q4rn −4.5%、總預訂額 h_q4 −6.0%、營收 h_q4rv −7.1%（Assumed，區間＝指引上下緣），分別對齊指引中點 2%、3%、1%。季節性外推本身會得到總預訂額年增約 9.6%，指引反映 10 月起中東衝突與機票上漲。
- 間夜年增 FY2027 5%（Assumed 2%–8%；FY2024 9.1%、FY2025 8.0%、9M26 6.0%）線性到 FY2032 4%（2%–6%）；每間夜總預訂額年增 2.5% → 2.0%（含匯率、房價、機票組合）。
- 商家占比 FY2026E 73.4% → FY2032 85%（Assumed 78%–90%；Booking.com 持續由代理轉商家）；抽成率商家 13.6%、代理 13.8%（FY2032，Assumed 13.0%–14.0%／13.0%–14.5%）。
- 費用：行銷占總預訂額 4.6%、銷售及其他（交易成本）1.9%（皆以總預訂額計）；固定費用（人事＋一般及行政＋資訊科技）占營收 16.5%（以代理效果前營收計）；折舊、資本支出占營收；股份薪酬計為費用；稅率 21%。FY2026E 的 FTC 減項（營收 −900、一般及行政 +100）與轉型成本只在當年，費用率起點剔除。

## 同業（看結果前定好；`software_ai/data/relmult_hist/companies.d/booking.json`）
- Expedia（EXPE，線上旅行社與 B2B；Google AI Mode 夥伴）、Airbnb（ABNB，另類住宿，Booking.com 另類住宿的主要對手）、Trip.com（TCOM，亞洲線上旅行社）。理由：Booking 的營收九成以上是住宿訂房抽成，最直接的比較是同樣靠訂房抽成的平台。
- 缺：MakeMyTrip、TripAdvisor、trivago、Despegar 不在本批收盤檔。
- 同業中位 P/S 2.69（2026-12-18 現價口徑＝Trip.com；資料庫最近一季中位 2.48）。只有 3 家，中位數就是中間那家；兩端 Airbnb 7.77、Expedia 1.72 差距大。

## 歷史相對倍數（方法 v2；relmult_hist 同口徑讀數為基準）
- 新增原始檔 `software_ai/data/relmult_hist/raw/BKNG.txt`、`EXPE.txt`、`ABNB.txt`（StockAnalysis ratios 季度頁，2021-12～2026-09 共 20 季；Current 欄不收）與 `companies.d/booking.json`；以 `python3 data/tools/relmult_hist.py --company booking` 產生 `out/booking.json`（同時產生 `BKNG.csv`、`EXPE.csv`、`ABNB.csv`）。既有原始檔（含 TCOM）未改。
- PS 讀數 1.237；PSG 讀數 1.106（TTM 成長比 0.631＝BKNG TTM 營收年增 8.1% ÷ 同業中位 12.8%，2026-09-30 季，分子分母同為 TTM）；geo_base 1.169（兩讀數差 11%）。
- 敏感度：BKNG TTM 含 FTC 一次性減項，剔除後年增 11.5%、相對倍數 1.395（157.71 美元）；前瞻版（共識 FY2027E 營收年增：BKNG 10.56% ÷ 同業中位 9.05%）1.591（168.56 美元）。兩者都只列 Sens，評等不變。
- 同業 P/S 檔 `peer_ps.d/20261218/booking.csv`：BKNG 自身列（153.22 x 封面流通股 743.7 百萬 ÷ TTM 營收 28,126）＋EXPE、ABNB（StockAnalysis Current，2026-12-18）＋TCOM（由同批既有 meituan 檔複製，數字未改）；以 `peer_ps_current.py --date 20261218 --company booking` 產生 `out/peer_ps_20261218_booking.json`。

## 折現率與股權橋
- rf 4.98%（美國 10 年期，2026-12-18，美國財政部數據經 Advisor Perspectives 轉載；Verified；與現價同日）。共用檔 `market_params_20261218.json` 的 US 值取值日 2026-12-02、已逾期，本模型不用，共用檔未改。稅前負債成本＝rf＋0.5%。
- 股權橋（評價日 2026-09-30）：EV＋現金 15,814＋長期投資 435 x inv_k（100%）− 有息債務 20,061（短期 1,987＋長期 18,074，帳面值、多為歐元債）− 法律應計負債 1,469 x legal_k（100%；FTC 1,000 列應計費用、西班牙 CNMC 469 列其他長期負債，兩者皆已認列、尚未付現）。
- **期後股利不漏扣、不重複**：第四季每股 0.42 美元已於 2026-11-03 宣告、2026-12-31 支付，評價日資產負債表未列。它只在 DCF 由評價日推到目標時點時扣一次（Val 頁 dcf12：每股價值 x (1＋ke) − 0.42 − 1.68 x 已過天數 ÷ 365），股權橋不扣。
- **或有對價**：10-Q（2026-09-30）與 10-K（FY2025）全文沒有或有對價（contingent consideration、earn-out）負債；債務只含票據與短期借款，沒有重複計入。2026-11-13 期後新發債券，現金與債務同增，股權橋不調整。
- 股數：流通股 746.0 百萬（2026-09-30）＋RSU 5.39＋PSU 2.45＋選擇權 0.129 百萬（履約價 56.44 美元，庫藏股法）＝753.9 百萬（Derived）。不預測買回（前三季買回 9,900、剩餘授權 12,400 百萬美元）。

## 承重最大的輸入（Sens，加權目標價相對基準）
| 輸入 | 標記與區間 | 低案／高案 |
|---|---|---|
| 相對倍數（rel_adj） | Derived 0.437–1.720（資料庫敏感度區間） | −27.9%（放空）／+21.0% |
| 相對倍數讀法（前瞻 PSG／剔除 FTC／1.00） | Derived 1.591／1.395／1.000 | +16.1%／+8.6%／−6.5% |
| β | Derived 0.79–1.39 | +8.2%／−6.3% |
| FY2032 行銷費用占總預訂額（mk32） | Assumed 4.0%–5.2% | +6.3%／−6.3% |
| 間夜年增 FY2027（g_rn27） | Assumed 2%–8% | −5.1%／+5.3% |
| ERP | Assumed 4%–6% | +5.7%／−4.7% |
| 商家抽成率 FY2032（tm32） | Assumed 13.0%–14.0% | −4.3%／+2.9% |
| 每間夜總預訂額年增 FY2027（g_ad27） | Assumed 0%–4% | −4.3%／+2.7% |
| AI 代理單項（agp_B、agu_B、agc_B） | Assumed（A／C 值） | 各 −2.1% 至 +1.6% |

- AI 組合案：不利（情境 B 的占比與流失改用 C 值）−5.0%；有利 +2.4%；極端不利（代理占四成、無新增需求、流失六成）−15.2%；極端不利＋抽成率降到 13% −20.0%（116.15 美元，−24.2%）；代理後端多方組合（AI 有利＋間夜 8%＋商家抽成 14%）+11.1%。都不改變評等。
- 承重的三個輸入：相對倍數（Derived）、FY2032 行銷費用占總預訂額（Assumed）、AI 代理抽成流失與占比（Assumed，以組合案計）。

## 量測事實與自訂假設
- Verified：Q4'24–Q3'26 季度 US GAAP 科目（營收三類、各項營業費用、營業外、所得稅、現金流、買回與股利）、FY2023–FY2025 年度科目、間夜、商家與代理總預訂額、資產負債表、法律應計負債、股數、RSU、PSU、選擇權、已宣告股利、β 原始值、rf、現價、歷史 P/S。
- Interested-party：公司 Q4 指引、直接通路說法、AI 轉介與轉換率說法、Google AI Mode 報導、共識。
- Derived：每間夜總預訂額、商家占比、抽成率、費用率實績、股份薪酬率、股數、β 調整、相對倍數。
- Assumed（區間見 In 頁）：Q4 三個調整係數、間夜與每間夜總預訂額年增、商家占比、抽成率、廣告年增、AI 代理三個量與 FY2026E 代理占比、費用率、資本支出、稅率、營運資金、法律負債與長期投資計入比例、ERP、永續成長、權重。

## 未找到
AI 代理成交的間夜與總預訂額占比；Google、OpenAI 對 OTA 的通路費率或分潤；平均房價金額；直接通路比例精確值；分品牌營收；財報後 FY2028 共識；第二個股價來源。詳見 `data/research_booking.md`。

## Tokenomics 連結
不適用：本模型沒有讀取 Tokenomics 快照。AI 代理以「占總預訂額、新增需求、抽成流失」表達，作用在訂房抽成上，沒有算力單位成本的對應；Booking 不自建 AI 算力。

## 決策紀錄
- 2026-12-21（本版）：
  1. **樣板**：版面、檢查與流程沿用 Shopify v0.1（同批、平台抽成結構、曆年美股口徑），美股口徑參照 HubSpot；營收改為「間夜 x 每間夜總預訂額 x 商家／代理抽成率＋廣告及其他」。
  2. **以每間夜總預訂額代替 ADR**：公司不揭露平均房價金額；每間夜總預訂額（含機票、租車）可由已揭露的總預訂額與間夜精確算出。
  3. **AI 代理以三個量表達**（占總預訂額、新增需求比例、抽成流失比例），只在情境間分化；不另設 AI 營收線。代理通路的分潤視為抽成流失，不另算行銷節省（保守）。
  4. **Q4'26E 改用三個調整係數**（建置中修正）：初版只用一個係數 −6%，總預訂額對齊指引中點，但間夜年增 0.4%（低於指引下緣 1%）、營收 2.2%（高於上緣 2%）。改為間夜、總預訂額、營收各自一個係數，三列都對齊指引中點；加權目標價 145.50 → 145.21 美元，評等不變。
  5. **法律應計負債視同債務**（FTC 1,000、西班牙 469；legal_k＝100%）：兩者已認列、預期以現金支付；不扣時 +0.8%。
  6. **第四季已宣告股利只扣一次**（DCF 推到目標時點時），股權橋不扣。
  7. **相對倍數用 TTM 同口徑讀數**（含 FTC 減項的 TTM 年增）；剔除 FTC 與前瞻版只列 Sens。
  8. **營運資金不計**（wc_k＝0）：商家模式的旅客預付款帶來流入，但隨代理轉商家的速度變動大；低案 −15% 只 +0.8%。
  9. 同業 3 家在看結果前定好，理由見同業一節；缺的 4 家需補收盤檔。
  10. 沒有另加論點關卡；評等全由五級規則與收支關卡決定。命題（AI 分歧）與評等（中立）的關係：模型讓情境 B 承擔溫和侵蝕、情境 C 承擔明顯侵蝕，評等不因命題而調整假設。
- 不做：買回預測；匯率預測；歐元債匯兌與股權投資損益預測；併購。

## 待判斷（交專案負責人）
1. **法律應計負債是否全額扣入股權橋**（本版扣 1,469；不扣 +0.8%，評等不變）。
2. **同業名單**是否加入 MakeMyTrip、TripAdvisor、trivago、Despegar（需補收盤檔）；3 家的中位數就是 Trip.com 一家的倍數。
3. **營運資金流入**（商家模式旅客預付款）本版不計。
4. **相對倍數讀法**：本版用含 FTC 一次性減項的 TTM 成長比（規則要求同口徑讀數）；剔除後相對倍數 1.395、加權目標價 157.71（+2.9%），評等不變。

## 目錄與建置
- `build_booking.py` 建模型；`facts_booking.py` 事實總帳（寫出 `data/facts_booking.csv`；建置時讀共用市場輸入，不寫死）；`sens_booking.py` 逐案重算敏感度並反解；`gen_html_json.py` 產 `html.json`；`check_booking.py` 專屬核對（無錯誤值、類別與總預訂額推導對帳、Hist 對帳、AI 淨效果三情境分化、權重、落差分解、終值自洽、合理性關卡、無私人情境字樣、成品值＝程式值）。
- `data/`：研究包 `research_booking.md`、`facts_booking.csv`、輸入表 `inputs/in.csv`（寫死的輸入由此擁有；改輸入請改這裡，或刪除後以 `TEXTDB_INPUTS_EXPORT=1` 重新匯出）、敏感度結果 `sens_v01_20261221.json`。
- 共用位置（只讀）：`markets/invest_map/data/closes_extra_20261221_b2.csv`（BKNG 收盤；接上每週換價後改讀 `software_ai/data/px/closes_<日>.csv` 的 BKNG 列）、`software_ai/data/relmult_hist/out/booking.json`、`out/peer_ps_20261218_booking.json`。
- 重算由 `tools/textdb/bin/soffice`（`tools/textdb/recalc.py`）執行；設 `USE_LO=1` 改用 LibreOffice。
- 閱讀頁：`markets/stock_pages/src/pai_cfg/booking.py`（通用產生程式 `pai.py` 的設定檔；命題與觀察裡的數字全由活頁簿讀出並登錄來源格；`pai.py`、`stocklib.py` 未改）。在 company-models 根目錄：`python3 markets/stock_pages/src/pai.py booking markets/stock_pages/site/booking.html markets/stock_pages/ledger/booking.json`（本版在工作目錄產生時以包裝程式把 `stocklib.REPO` 改指工作目錄）。

## 整合待辦（共用檔，本版未改）
1. `markets/stock_pages/manifest.csv` 加一列：
   ```
   booking,Booking Holdings,v2.0,20261221,v0.1,2026-12-18,20261221_Booking Holdings_個股閱讀頁_v2.0.html,AI 軟體地圖
   ```
   加列後重跑三張地圖的 `build_html.py` 與 `python3 markets/stock_pages/check.py`。
2. `software_ai/data/tools/weekly/targets.json` 的 `targets` 加：
   ```
   "booking": {
    "make": "make_v01.sh",
    "code": "BKNG"
   },
   ```
   前提：每週收盤檔 `software_ai/data/px/closes_<日>.csv` 要有 BKNG 一列（`tools/weekly_px` 的代號清單加 BKNG），同業 P/S 批次要能以 `companies.d/booking.json` 的代號找到 EXPE、ABNB、TCOM。
3. 地圖地位列（AI 軟體地圖 `software_ai/map/build_position.py` 已有 BKNG 列〔ECM、重要性 2、市場位置 1、AI 分歧〕，建議維持；`extract_models.py` 的 MODELS 加 `("booking", "BKNG")` 讓地圖讀到本模型）：
   | 代號 | 次產業 | 重要性（1–3） | 市場位置（1–4） | 依據 | 標記 |
   |---|---|---|---|---|---|
   | BKNG | 電商、旅遊與本地服務平台（ECM） | 2 | 1 | 全球最大線上旅遊平台（FY2025 間夜 12.35 億、總預訂額 1,861 億美元、營收 269 億美元）；被 AI 代理繞過搜尋入口的代表命題，同時是 Google AI Mode 訂房夥伴；AI 方向分歧 | [判斷] |
4. 本版新增的共用資料檔（新增、未改既有檔）：`software_ai/data/relmult_hist/raw/BKNG.txt`、`EXPE.txt`、`ABNB.txt`、`BKNG.csv`、`EXPE.csv`、`ABNB.csv`、`companies.d/booking.json`、`out/booking.json`、`peer_ps.d/20261218/booking.csv`、`out/peer_ps_20261218_booking.json`。
