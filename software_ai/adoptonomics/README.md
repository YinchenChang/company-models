# Adoptonomics｜AI 滲透與閉環帳

**命題：** AI 的能力與算力供給成長很快；使用者（企業與個人）用了多少、用得多深、花了多少錢、拿回多少回報。前三項是「滲透」，第四項是「閉環」。
**位置：** AI 軟體應用 專案的需求層模型，介於上游（Tokenomics：token 量與價格）與下游（AI 軟體地圖、個股模型）之間。

## 檔案

| 檔案 | 內容 |
|---|---|
| `dist/<日期>_Adoptonomics_<版本>.xlsx` | **唯一事實基礎。** 全部計算以 Excel 公式寫入並經 LibreOffice 重算。工作表：README、Ladder、Defs、In、Bridge、Closure、Velocity、Basket、Subst、TokCal、Axis、TS、Gaps、Decisions、Checks。 |
| `dist/<同名>.html` | 展示頁。只呈現 xlsx 重算後的值，不做任何計算。發布為站上 `software_ai/adoptonomics/index.html`。 |
| `data/indicators.csv` | 指標登錄與最新讀數（一列一個資料源；可用 Excel 開啟編輯）。 |
| `data/bridge_inputs.csv` | 對帳橋與閉環檢驗的原始輸入。 |
| `data/timeseries.csv` | 時間序列（長表）。 |
| `data/velocity.csv` | 速度頁的指標清單：本期、前期、再前期的取值位置（`IN:`＝In 最新值、`INP:`＝In 前值、`BR:`＝Bridge 名稱、`TS:`＝時間序列、`NUM:`＝數字）與起訖年月（季頻以季末月、年度資料以年中計）。 |
| `data/ai_rev_basket.csv` | 季頻 AI 營收籃子（v0.2）：一列一個公司揭露（序列 ID、季末、值、分母、是否納入彙總、是否供給端同源、口徑備註、網址）。口徑改變就換序列 ID。 |
| `data/subst_it.csv`、`data/subst_nrr.csv` | 替代面間接量（v0.2）：IT 服務公司人數與營收、軟體公司淨留存率；取自 `software_ai/<公司>/data/facts_*.csv`。 |
| `data/subst_risk.csv` | 替代風險軸（v0.3）：30 家逐家 R1–R3、分數、等級、依據（引用 repo 檔案）。 |
| `data/occupations.csv` | 22 個職業與 FRED 代號對照（節省工時、輔助工時）；值在 `timeseries.csv` 的 `OCC_TS_xx`、`OCC_AS_xx`。 |
| `data/tk_names.txt`、`data/tk_snapshot.json` | 取用的 Tokenomics 契約名稱與唯讀快照（`tools/tokenomics/import_tokenomics.py` 產生）。 |
| `build_adoptonomics.py` | 讀 `data/` 產生 xlsx、重算、跑核對。 |
| `build_html.py` | 讀 xlsx 產生展示頁。 |
| `check_adoptonomics.py` | 核對：錯誤值、防空轉、Checks 頁、由輸入檔獨立重算關鍵輸出、公開檔字樣。CI 以 `python3 check_adoptonomics.py <xlsx>` 執行。 |
| `publish_adoptonomics.sh` | 發布到 gh-pages `software_ai/adoptonomics/`（預設 dry run；`--push` 才發布；需專案負責人明確指示）。 |

## 網頁開頭：五張圖＋五張表（2026-12-06 起五張圖；2026-12-15 起依規格 v2.0 加導讀、目錄、五張表）

規格：`docs/plan/nomics趨勢圖規格.md` v2.0（畫法沿用 v1.1）；共用畫圖、寫檔、檢查程式在 `tools/trend_charts/`（只呼叫，不複製改寫；要改經交流訊息向 AI供應鏈 提出）。同時適用 `docs/plan/高不確定性預估工作原則.md`：實績、公司自揭、本庫基準分開畫。

| 檔 | 用途 |
|---|---|
| `trend/build_trend.py` | 從現行基準活頁簿（`dist/` 內唯一的 Adoptonomics xlsx）產生趨勢活頁簿並寫 `trend/CURRENT`；`--verify` 逐點、逐格對回基準儲存格，並重產比對全部圖卡、點、表、表列、數字格與導讀 |
| `trend/<日期>_Adoptonomics_Trend_v<基準版號>-t<序號>.xlsx` | 趨勢活頁簿（`Trend_Charts` 每張圖一列、`Trend` 每一點一列、`Trend_Tables` 每張表一列、`Trend_TableRows` 表上每一列、`Trend_TableCells` 表上每個數字格的來源式子；README 有「導讀」列）；不含公式、不是基準，基準版號不因它而變。舊檔留著，`CURRENT` 只指向現行一份 |
| `trend/CURRENT` | 現行趨勢活頁簿檔名；`build_html.py` 預設讀它 |

沒有 `trend/seed_actuals.csv` 與 `trend/data/`：五張圖的每一點都已在基準活頁簿（TS、Basket、Subst、Velocity 頁）裡，不需要另外的實績種子檔或外部資料檔。日後要畫基準活頁簿沒有的外部序列時，原始資料放 `trend/data/` 並附 README（來源、授權、取得日）。

| 圖 | 內容 | 畫法 |
|---|---|---|
| A1（P｜最重要） | 美國就業者的 AI 輔助工時、節省工時占總工時比（全體、電腦與數學職業） | 四條線（實績；TS 頁），各標最新一季 |
| A2（A｜最重要） | 公司自揭的 AI 營收 ÷ 同口徑營收（Salesforce、Workday、Accenture） | 空心點連線（Basket 頁 K 欄）；口徑改變處換序列、線斷開；各標第一點與最後一點（推算值不標） |
| A3（A｜最需追蹤） | AI 營收與全市場上線 IT GW，各換成自己第一點＝1 的倍數 | 需求：Salesforce、Adobe、Workday 的 AI 年化經常性營收（Basket 頁 H 欄相除）；供給：Velocity 頁抄自 Wattonomics 快照的年底值（2025 年底＝1，虛線） |
| A4（I｜最需追蹤） | 軟體公司淨留存率（Snowflake、HubSpot 新舊口徑、CrowdStrike、Datadog） | 空心點連線（Subst 頁 B 段） |
| A5（A｜最需追蹤） | Accenture、Cognizant 的營收與員工數，各換成 FY2022＝1 的倍數 | 四條線（Subst 頁 A 段 F、D 欄相除）；營收為實績、員工數為公司自揭（空心點） |

固定做法：

- 圖上每一點只來自基準活頁簿的一個儲存格，或同一欄兩個儲存格相除（換成同一序列基期的倍數，標 Derived，備註寫算式與原值）。「來源」欄＝`檔案路徑｜式子`，`--verify` 以同一份式子重算。儲存格依序列 ID 或公司名掃描定位，不寫死列號；表頭變動即停。
- `build_trend.py` 不放手打數字：摘要、讀數、圖說裡的數值都由點值格式化（`trend_svg.fmt`，四位有效數字）。摘要對走勢的描述（例如「沒有高於一年前」「逐期上升」）逐句對點值斷言，新資料使描述不成立時程式停下，要求重寫。
- 摘要上限 120 字（`build_trend.py` 與 `check_trend.py` [8] 都會擋），寫「看什麼、走勢如何、最重要的一個限制」，不放儲存格位址；公司自揭數字的限定詞（超過、接近）放圖說與各點備註。
- 供給端（全市場上線 IT GW）權威在 AI供應鏈：A3 只讀 Velocity 頁的值並與 `wattonomics/data/` 現行快照的 `WIF_MktGW_YE_*` 交叉比對，註明 Wattonomics 版本，不另估。只畫 2025 年底到 2026 年底；2024 年底到 2025 年底含涵蓋範圍擴大（新納入存量），不畫。
- A3 各線起點不同，只能比斜率，摘要第一句寫明；圖說列出相反的證據（人數與工時類指標比供給慢）。
- A4、A5 的橫軸為了不讓標籤重疊：年度值放在會計年度結束所在的年底（或會計年度）那一格，A4 的最新一季放在該季中間月份所屬的日曆季（8–10 月的季度與 7–9 月的季度都放 Q3），實際期末月寫在各點備註與圖說。
- 沒有畫 Google 每月 token（權威在 AI供應鏈，Tokenomics 首頁 T5 已畫）、Copilot 席位（供給端同源、公司已停止更新）、Ramp 企業付費率（第三方、授權不明，照規格不畫線）。
- 公開檔不寫人名；`check_adoptonomics.py` 的公開檔字樣檢查涵蓋展示頁。

五張表（v2.0；表補圖做不到的並列比較、拆解、錯配比、承重輸入、追蹤清單）：

| 表 | 內容 | 取自基準活頁簿 |
|---|---|---|
| 表1（最重要） | 各家公司最新一次 AI 營收揭露：最新值、前一次、占同口徑營收、相鄰兩次的年化倍數（Salesforce 兩個口徑、Microsoft、Accenture、ServiceNow、Workday、Adobe、Snowflake） | Basket 頁 A 段 |
| 表2（最重要） | 回報倍數的敏感度：實現率 25–100% × 三種投入口徑，加打平所需的實現率 | Closure 頁 B 段 |
| 表3（最需追蹤） | 需求各指標的年化倍數、同期供給年化倍數、需求 ÷ 供給（依後者排序），加企業金額格與非金額計量的中位數 | Velocity 頁 B、C、D 段 |
| 表4（最需追蹤） | 承重輸入與區間：節省工時占比、薪資總額、AI 投入、間接投入倍數、實現率、2025／2026 年供給倍數（低值＝敏感度） | Closure、In、Velocity 頁；Wattonomics 現行快照（只計站點的年底值） |
| 表5（最需追蹤） | 追蹤清單：最新值、前值、下一個資料點、要看什麼（工時占比、三家 AI 營收、兩家淨留存率、兩家每人營收、Copilot 席位、歐盟企業使用率） | In、Basket、Subst、Gaps 頁 |

- 表上每個數字格只來自基準活頁簿（或 Wattonomics 現行快照）的一格、兩格相除，或一格乘 100（換成百分比）；式子登錄在 `Trend_TableCells`（`檔案路徑｜式子`），`--verify` 依同一份式子重算。相除或換算的列標 Derived。網頁不做計算；數字在網頁上以四位有效數字顯示。
- 文字格（公司名、期間、下一個資料點、要看什麼）由 `build_trend.py` 寫定；「下一個資料點」由最近一期與頻率推得，Gaps 頁的待補說明與重判條件變動時程式停下。摘要與導讀裡的數值由表上的值四捨五入而來，對走勢的描述逐句對值斷言。
- 本庫沒有登錄的數字（軟體類股指數、以 AI 為理由的裁員統計等）不進表、不寫成結論。
- 頁面的全域表格與 `nav` 樣式只套用在內頁與分頁列；`build_html.py` 對表卡（`#trend-band .tb-t`）另設樣式，目錄（`nav.tb-toc`）不受分頁列的黏頂樣式影響。

改圖或基準升版後的流程：

```
python3 software_ai/adoptonomics/trend/build_trend.py --seq N    # 重產趨勢活頁簿（基準升版時 -t 序號從 1 起；同一基準重產時序號加 1）
python3 software_ai/adoptonomics/trend/build_trend.py --verify   # 逐點對回
python3 tools/trend_charts/check_trend.py software_ai/adoptonomics/trend/$(cat software_ai/adoptonomics/trend/CURRENT)   # 0 ERROR
python3 software_ai/adoptonomics/build_html.py                   # 導讀、目錄、五張圖、五張表插在標題下方、分頁列之前
# 發布前：未參與製作的代理逐點核對圖上數字與文字
```

`build_html.py` 的行為：預設讀 `trend/CURRENT`；檔不存在就不插入趨勢帶、不報錯；趨勢活頁簿有檢查 ERROR，或它記錄的基準活頁簿不是本次建頁的 xlsx（基準已升版而趨勢活頁簿還沒重產），也不插入，並在 stderr 提示。`--no-trend` 不插入（輸出與加入趨勢帶之前相同）。

## 更新流程（每次有新讀數）

```
# 1. 改 data/*.csv（新讀數放「值」，原值移到「前值」；timeseries.csv 加一列）
# 2. Tokenomics 升版時重取快照
python3 tools/tokenomics/import_tokenomics.py --tokenomics <Tokenomics clone> --names software_ai/adoptonomics/data/tk_names.txt --out software_ai/adoptonomics/data/tk_snapshot.json
# 3. 重建（會自動重算並跑核對；未通過時結束代碼非 0）
python3 software_ai/adoptonomics/build_adoptonomics.py
python3 software_ai/adoptonomics/build_html.py
# 4. 發布（需指示）
bash software_ai/adoptonomics/publish_adoptonomics.sh --push
```

升版時改 `build_adoptonomics.py` 的 `VERSION` 與 `DATE`；`dist/` 只留現行版一份 xlsx 與一份 html。Ladder 頁的「現況判讀」與 Closure 頁各段的判讀文字是寫定的，讀數更新後要重寫。

## 固定規格

1. **四層 × 兩端。** 觸及、強度、金額、回報；企業端與消費端按「誰付錢」切。AI 的範圍只算生成式 AI 與代理人；平台廣告的 AI 產品另列。替代面只列觀察清單。
2. **不給單一滲透率。** 滲透率是比率，且 AI 有免費使用、嵌入既有產品、一人用多家三個性質；這是題目本身的性質（分不出來）。
3. **讀法規則。** 只在主指標與對照方向一致時下結論；方向相反只報告分歧，不取平均。來源有利害關係的數字只當對照或上限，不當基準。標 Analogy 或 Assumed 的輸入不得作主指標、不得當點值（Checks K3）。
4. **滲透率不進帳。** 上游用量（token、GW）對帳、下游用金額（營收、成本）對帳，滲透率負責解釋金額為什麼動。金額橋目前只有一條獨立路徑（需求側估計部分取自供應商營收，兩邊相符是恆等式，不是驗證）。
5. **token 一律先校準層級。** 不同層級模型的 token 品質與價格不同。凡用到 token 量，先以 Tokenomics 的 `IF_PriceRef_*` 對 Sol 的價格比換成 Sol 當量（TokCal 頁第 1 段），並列成功率比作另一種基礎；未校準的數字一律標示「未校準」。層級組合套到 OpenAI 以外的供應商屬 Analogy。
6. **上游只讀。** token 價格、任務 token 數、成功率、層級組合只讀 Tokenomics 快照（只取 `IF_`／`IFC_`，註明版本與 commit），不自行重估。本檔引用的公開 token 量（例如 Google 每月 token）只作試算輸入，權威在 AI供應鏈。
7. **閉環檢驗不給基準倍數。** 回報倍數取決於實現率（節省的工時轉成產出或成本下降的比例）與間接投入倍數，兩者都沒有實證依據；只給敏感度表與成立條件（打平實現率）。
8. **速度對供給端比（v0.1.1）。** Velocity 頁把需求端各指標換成年化倍數與加速度，對 Wattonomics 的全市場年平均上線 GW 倍數（只讀 `wattonomics/data/CURRENT_SNAPSHOT` 指向的快照的 `WIF_MktGW_YE_*`、`WIF_MktGW_Avg_*`、`WIF_Evidence_*`；v0.4 起同期供給倍數用同一涵蓋範圍：每年倍數＝（前一年底＋當年新增毛額 `WIF_MktGW_Add_*`）÷ 前一年底，連乘成鏈結指數後在年內等比內插、取各列自己的起訖月，因為 2025 年底值含當年才納入統計的既有存量（新納入玩家當年成長未知，Velocity 頁 A 段另列「當年不成長」的下限敏感度，2025 年約 1.60，取下限時 2025 年籃子各季與消費端付費訂閱的錯配比會大於 1）；起點早於 2024 年底的列不計）。只回答方向（誰長得快）；缺口多久收斂需要水準差與 token 單價路徑，權威在 AI供應鏈。新雲逐家的合約與債務帳不在本檔。比率型指標接近上限時倍數自然下降，不解讀為需求減速。v0.1.2 起每列標「端」（企業、消費、混合），錯配比依「端 × 計量」分格彙總；供給端沒有拆兩端，每格都是對同一個總供給比。
9. **季頻 AI 營收籃子（v0.2）。** 只登錄公司揭露的實績（目標與指引不入表，未揭露的季度不補估，「超過 X」照 X 登錄並標下限）；口徑改名或擴大就換序列 ID，速度只在同一序列的相鄰兩次揭露之間算；每家公司每季只有一個序列「納入彙總」；自建算力的雲端大廠標「供給端同源」，列出但不進彙總。重判條件第 7 項由 Basket 頁 C 段判定，每個日曆季至少 3 個序列才判。
10. **公開檔。** 不寫人名（決策者寫「專案負責人」）、不寫個人情境；`check_adoptonomics.py` 檢查。

## 分類軸

主軸是 `software_ai/unit_economics/` 的營收單位五原型（S 席位、L 人力、A 廣告、U 用量、P 防護）；每個原型對應的滲透指標見 Axis 頁。次產業保留為標籤。量測欄「AI 營收滲透階段」v0.2 起由 Basket 頁 D 段產出；Axis 頁另列 22 個職業的節省與輔助工時，對應到原型（建置者預設）。v0.3 起 Axis 頁「附一」逐家列出被模型直接替代的風險（30 家；規則見 Decisions n，建置者預設可撤回）。「推論成本吸收能力」多數公司不揭露，尚未做。地圖頁首已連到本頁。

## 已知限制（v0.4）
- v0.4（2026-12-06）改了四件事：同期供給倍數改用同一涵蓋範圍（Velocity、Basket 頁；各格大於或小於 1 的結論未變，數值上升）；Tokenomics 快照由 v22.0 改讀 v22.3（只有 Astra 的參考價變動，影響 TokCal 頁）；`subst_nrr.csv` 登錄 Snowflake 截至 2026-10 的季度；Basket 頁 E 段一個列標籤更正。Adobe FY2026 Q4 財報在建置日尚未公布，公布後另行滾入。

- 季頻籃子每個日曆季只有一到三個序列，重判條件第 7 項多數季判不了；來源全部是公司自報，多為下限值，兩輪獨立核對：算式全部重算、來源約 70 個數字逐列對原文（工作單核對紀錄）。
- 揭露在退場：Microsoft 2026-09 季未更新 Copilot 席位（CFO：本季不揭露）、Salesforce FY27Q3 未揭露 Agentforce ARR（改報 Agentic Work Units）、Accenture 於 FY26Q1 法說宣布該季為最後一次單獨揭露 AI、Datadog 2025Q4 未揭露占比；ServiceNow、Salesforce、Adobe、Workday 的 AI 指標逐季改名或擴大範圍。
- 替代面只有 Accenture、Cognizant 有可比年度的人數與每人營收；淨留存率多數大型軟體公司不揭露。替代風險軸為規則分級（v0.3），依據只引用 repo 內檔案，邊界家數多（見 Axis 頁附一備註）。
- 韓國企業只有數位產業口徑。印度不在範圍內（專案決定，2026-11-16 起暫不考慮）。
- 回報層只有美國；企業層回報調查全部有利害關係；抽樣誤差未取得。
