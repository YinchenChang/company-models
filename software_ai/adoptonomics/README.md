# Adoptonomics｜AI 滲透與閉環帳

**命題：** AI 的能力與算力供給成長很快；使用者（企業與個人）用了多少、用得多深、花了多少錢、拿回多少回報。前三項是「滲透」，第四項是「閉環」。
**位置：** AI 軟體應用 專案的需求層模型，介於上游（Tokenomics：token 量與價格）與下游（AI 軟體地圖、個股模型）之間。

## 檔案

| 檔案 | 內容 |
|---|---|
| `dist/<日期>_Adoptonomics_<版本>.xlsx` | 由 `data/*.csv` 產生的計算成品，**不是事實來源，不要在裡面改值**（事實來源是 `data/`；給人讀的是閱讀頁）。工作表：README、Ladder、Defs、In、Bridge、Vendors、Closure、Velocity、Basket、Subst、TokCal、Axis、TS、Gaps、Decisions、Checks。 |
| `data/indicators.csv` | 指標登錄與最新讀數（一列一個資料源；可用 Excel 開啟編輯）。 |
| `data/bridge_inputs.csv` | 對帳橋與閉環檢驗的原始輸入。 |
| `data/timeseries.csv` | 時間序列（長表）。 |
| `data/vendor_refs.csv` | 模型商營收的取數位置（v0.5）：只存檔案與來源 id，值在建置時由 `anthropic/data/inputs/src.csv`、`openai/data/inputs/src.csv` 讀出。 |
| `data/velocity.csv` | 速度頁的指標清單：本期、前期、再前期的取值位置（`IN:`＝In 最新值、`INP:`＝In 前值、`BR:`＝Bridge 名稱、`TS:`＝時間序列、`NUM:`＝數字）與起訖年月（季頻以季末月、年度資料以年中計）。 |
| `data/ai_rev_basket.csv` | 季頻 AI 營收籃子（v0.2）：一列一個公司揭露（序列 ID、季末、值、分母、是否納入彙總、是否供給端同源、口徑備註、網址）。口徑改變就換序列 ID。 |
| `data/subst_it.csv`、`data/subst_nrr.csv` | 替代面間接量（v0.2）：IT 服務公司人數與營收、軟體公司淨留存率；取自 `software_ai/<公司>/data/facts_*.csv`。 |
| `data/subst_risk.csv` | 替代風險軸（v0.3）：30 家逐家 R1–R3、分數、等級、依據（引用 repo 檔案）。 |
| `data/occupations.csv` | 22 個職業與 FRED 代號對照（節省工時、輔助工時）；值在 `timeseries.csv` 的 `OCC_TS_xx`、`OCC_AS_xx`。 |
| `data/tk_names.txt`、`data/tk_snapshot.json` | 取用的 Tokenomics 契約名稱與唯讀快照（`tools/tokenomics/import_tokenomics.py` 產生）。 |
| `build_adoptonomics.py` | 讀 `data/` 產生 xlsx、重算、跑核對。 |
| `check_adoptonomics.py` | 核對：錯誤值、防空轉、Checks 頁、由輸入檔獨立重算關鍵輸出、公開檔字樣。CI 以 `python3 check_adoptonomics.py <xlsx>` 執行。 |

## 網頁（閱讀頁）

站上 `software_ai/adoptonomics/index.html`。五張 Nomics 閱讀頁（Tokenomics、Wattonomics、Siliconomics、Adoptonomics、Robonomics）由 `tools/nomics_pages/` 產生、核對與發布，見 `tools/nomics_pages/README.md`。本頁直接讀 `data/*.csv`：改了 `data/` 之後，CI `nomics-pages-check` 會要求重產閱讀頁（做法見該 README「資料改了之後」）。2026-12-16 以前的展示頁（`build_html.py`、`dist/*.html`）、趨勢帶（`trend/`）與 `publish_adoptonomics.sh` 已退場，程式在 git 歷史。

## 更新流程（每次有新讀數）

```
# 1. 改 data/*.csv（新讀數放「值」，原值移到「前值」；timeseries.csv 加一列）
# 2. Tokenomics 升版時重取快照
python3 tools/tokenomics/import_tokenomics.py --tokenomics <Tokenomics clone> --names software_ai/adoptonomics/data/tk_names.txt --out software_ai/adoptonomics/data/tk_snapshot.json
# 3. 重建（會自動重算並跑核對；未通過時結束代碼非 0）
python3 software_ai/adoptonomics/build_adoptonomics.py
# 4. 重產閱讀頁、獨立核對、發布（需指示）：見 tools/nomics_pages/README.md
```

升版時改 `build_adoptonomics.py` 的 `VERSION` 與 `DATE`；`dist/` 只留現行版一份 xlsx。Ladder 頁的「現況判讀」與 Closure 頁各段的判讀文字是寫定的，讀數更新後要重寫。

## 固定規格

1. **四層 × 兩端。** 觸及、強度、金額、回報；企業端與消費端按「誰付錢」切。AI 的範圍只算生成式 AI 與代理人；平台廣告的 AI 產品另列。替代面只列觀察清單。
2. **不給單一滲透率。** 滲透率是比率，且 AI 有免費使用、嵌入既有產品、一人用多家三個性質；這是題目本身的性質（分不出來）。
3. **讀法規則。** 只在主指標與對照方向一致時下結論；方向相反只報告分歧，不取平均。來源有利害關係的數字只當對照或上限，不當基準。標 Analogy 或 Assumed 的輸入不得作主指標、不得當點值（Checks K3）。
4. **滲透率不進帳。** 上游用量（token、GW）對帳、下游用金額（營收、成本）對帳，滲透率負責解釋金額為什麼動。金額橋目前只有一條獨立路徑（需求側估計部分取自供應商營收，兩邊相符是恆等式，不是驗證）。
5. **token 一律先校準層級。** 不同層級模型的 token 品質與價格不同。凡用到 token 量，先以 Tokenomics 的 `IF_PriceRef_*` 對 Sol 的價格比換成 Sol 當量（TokCal 頁第 1 段），並列成功率比作另一種基礎；未校準的數字一律標示「未校準」。層級組合套到 OpenAI 以外的供應商屬 Analogy。
6. **上游只讀。** token 價格、任務 token 數、成功率、層級組合只讀 Tokenomics 快照（只取 `IF_`／`IFC_`，註明版本與 commit），不自行重估。本檔引用的公開 token 量（例如 Google 每月 token）只作試算輸入，權威在 AI供應鏈。
7. **閉環檢驗不給基準倍數。** 回報倍數取決於實現率（節省的工時轉成產出或成本下降的比例）與間接投入倍數，兩者都沒有實證依據；只給敏感度表與成立條件（打平實現率）。
8. **速度對供給端比（v0.1.1）。** Velocity 頁把需求端各指標換成年化倍數與加速度，對 Wattonomics 的全市場年平均上線 GW 倍數（只讀 `wattonomics/data/CURRENT_SNAPSHOT` 指向的快照的 `WIF_MktGW_YE_*`、`WIF_MktGW_Avg_*`、`WIF_Evidence_*`；v0.4 起同期供給倍數用同一涵蓋範圍：每年倍數＝（前一年底＋當年新增毛額 `WIF_MktGW_Add_*`）÷ 前一年底，連乘成鏈結指數後在年內等比內插、取各列自己的起訖月，因為 2025 年底值含當年才納入統計的既有存量（新納入玩家當年成長未知，Velocity 頁 A 段另列「當年不成長」的下限敏感度，2025 年約 1.62，取下限時 2025 年籃子各季與消費端付費訂閱的錯配比會大於 1）；起點早於 2024 年底的列不計）。只回答方向（誰長得快）；缺口多久收斂需要水準差與 token 單價路徑，權威在 AI供應鏈。新雲逐家的合約與債務帳不在本檔。比率型指標接近上限時倍數自然下降，不解讀為需求減速。v0.1.2 起每列標「端」（企業、消費、混合），錯配比依「端 × 計量」分格彙總；供給端沒有拆兩端，每格都是對同一個總供給比。
9. **季頻 AI 營收籃子（v0.2）。** 只登錄公司揭露的實績（目標與指引不入表，未揭露的季度不補估，「超過 X」照 X 登錄並標下限）；口徑改名或擴大就換序列 ID，速度只在同一序列的相鄰兩次揭露之間算；每家公司每季只有一個序列「納入彙總」；自建算力的雲端大廠標「供給端同源」，列出但不進彙總。重判條件第 7 項由 Basket 頁 C 段判定，每個日曆季至少 3 個序列才判。
10. **公開檔。** 不寫人名（決策者寫「專案負責人」）、不寫個人情境；`check_adoptonomics.py` 檢查。

## 分類軸

主軸是 `software_ai/unit_economics/` 的營收單位五原型（S 席位、L 人力、A 廣告、U 用量、P 防護）；每個原型對應的滲透指標見 Axis 頁。次產業保留為標籤。量測欄「AI 營收滲透階段」v0.2 起由 Basket 頁 D 段產出；Axis 頁另列 22 個職業的節省與輔助工時，對應到原型（建置者預設）。v0.3 起 Axis 頁「附一」逐家列出被模型直接替代的風險（30 家；規則見 Decisions n，建置者預設可撤回）。「推論成本吸收能力」多數公司不揭露，尚未做。地圖頁首已連到本頁。

## 已知限制（v0.5.1）
- v0.5.1（2026-12-26）改了什麼（判讀結論都沒變）：
  - 供給端改讀 Wattonomics v0.5.2：同一涵蓋範圍倍數 2025 年 2.47 → 2.52、2026 年 1.75 → 1.78、2027 年 1.57 → 1.62；Velocity、Basket 頁的錯配比小幅改變，沒有任何一格跨過 1。
  - Tokenomics 快照改讀 v22.6：取用的 23 個名稱數值全部不變。
  - OpenAI 2025 上半年營收改讀 openai 模型的 SRC_OAI_161（值不變），刪除 `BR_OaiH1_2025`。
  - `subst_risk.csv` 刪除抄自軟體地圖的 AI 方向欄與 `OUT_RiskConflict`；方向以軟體地圖為唯一來源。
- v0.5（2026-12-26 總檢查）改了什麼：
  - 接入兩家模型商的實際營收（Vendors 頁）。先前本檔沒有這筆資料，頁上卻寫「營收沒有跟上用量、單價大跌、價值不在應用層」，該推論已刪除：Anthropic 單季營收一年約 12 倍，比 Google token 一年 6.7 倍還快。
  - 更新讀數：歐盟 2026 年 32.5%、美國 BTOS 24.7%（前值改用同一問法的 17.2%）、Ramp 57.8%、聯準調查 2026Q4（工作使用率、輔助與節省工時都連兩季下降）；補 Gallup 作員工端第二來源。
  - 籃子補 TCS、快手可靈；IT 服務人數補 TCS（FY2026 減 3.9%）。
  - 重判條件第 5 項（工時連兩季不升而 token 倍增）觸發；第 1 項（歐盟年增低於 3 個百分點）未觸發。
- 企業 AI 支出仍只有 Menlo 一個總額來源，而它是 Anthropic 的股東；它估的三家模型商（含 Google）企業收入高於由兩家公司營收推算的企業端，口徑不同，不能據此判斷它是否高估。
- 沒有「AI 原生應用公司」的獨立籃子：應用層 77% 由 AI 原生業者拿走，只有 Menlo 一個來源。
- v0.4（2026-12-06）改了四件事：同期供給倍數改用同一涵蓋範圍（Velocity、Basket 頁；各格大於或小於 1 的結論未變，數值上升）；Tokenomics 快照由 v22.0 改讀 v22.3（只有 Astra 的參考價變動，影響 TokCal 頁）；`subst_nrr.csv` 登錄 Snowflake 截至 2026-10 的季度；Basket 頁 E 段一個列標籤更正。Adobe FY2026 Q4 財報在建置日尚未公布，公布後另行滾入。

- 季頻籃子每個日曆季只有一到四個序列，重判條件第 7 項多數季判不了；來源全部是公司自報，多為下限值，兩輪獨立核對：算式全部重算、來源約 70 個數字逐列對原文（工作單核對紀錄）。
- 揭露在退場：Microsoft 2026-09 季未更新 Copilot 席位（CFO：本季不揭露）、Salesforce FY27Q3 未揭露 Agentforce ARR（改報 Agentic Work Units）、Accenture 於 FY26Q1 法說宣布該季為最後一次單獨揭露 AI、Datadog 2025Q4 未揭露占比；ServiceNow、Salesforce、Adobe、Workday 的 AI 指標逐季改名或擴大範圍。
- 替代面只有 Accenture、Cognizant、TCS 有近年可比年度的人數與每人營收；淨留存率多數大型軟體公司不揭露。替代風險軸為規則分級（v0.3），依據只引用 repo 內檔案，邊界家數多（見 Axis 頁附一備註）。
- 韓國企業只有數位產業口徑。印度不在範圍內（專案決定，2026-11-16 起暫不考慮）。
- 回報層只有美國；企業層回報調查全部有利害關係；抽樣誤差未取得。
