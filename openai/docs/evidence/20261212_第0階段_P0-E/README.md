> 查證日期：2026-12-12
> 性質：唯讀查證，未改模型
> 讀取等級說明：外部網頁多為摘要工具讀一次（等級 3），未逐字複核
# P0-E：OpenAI 算力由下而上盤點（唯讀查證，2026-12-12）

適用「高不確定性預估工作原則」（company-models/docs/plan/高不確定性預估工作原則.md）。本輪只做量測，不改任何值。
讀法代號：R＝repo 既有登錄（附路徑）；S＝搜尋結果摘錄；F1＝WebFetch 摘要讀一次；F2＝兩次相符；V＝逐字全文。本輪沒有任何一筆屬於 V。
性質標記：Verified／Interested-party（寫明是誰）／Analogy／Assumed／Derived。

## 0. 先講結論
1. **OpenAI 自己從未公布 2026 年任何時點的「已上線」GW 或 GPU 顆數。** 公司層級的實體數字只有 Friar 的 2025 年底 1.9 GW（IT 或設施沒說）。2026-04 的「10 GW」是簽約量。
2. **由下而上、只用實體資訊（Epoch 站點 MW 加上已知的上線狀態）：**
   - 2025 年底：Epoch 追蹤的 21 個 OpenAI 相關站點合計 0.51–1.13 GW IT。只占 Friar 1.9 GW 的 27–59%，其餘 0.77–1.39 GW 沒有站點資料（多半是 Azure 的舊機房）。
   - 2026 平均：站點部分 1.0–2.06 GW。另加未追蹤部分（假設維持 2025 年底的量）後，合計約 2.4–2.8 GW。
   - 2026 年底：站點部分 1.56–2.99 GW；加未追蹤部分約 3.0–3.8 GW。AWS 若如期交付，還要再加 0.4 GW 以上（下限）。
   - 範圍的上下限來自 OpenAI 的使用占比（Assumed），這是由下而上法本身分不開的部分。
3. **模型總量 2.83 GW（2026）和實體估計大致相近，但這是幾個錯誤互相抵銷的結果。** 逐合約來看差很多：
   - Oracle 一欄：模型 2026 年是 0；實際 Abilene 年底約 0.82 GW IT 已上線。
   - AWS Trainium：模型 2026 年 0.25 GW；公司說 2027 年才開始爬坡。
   - Cerebras：模型 0.125 GW；用營收推回來只有約 0.04 GW，公司也自承交付落後。
   - Azure：模型 1.98 GW 是用付款反推的；Fairwater 兩站加上 Goodyear、Osmium，在 100% 計入時 2026 平均為 1.15 GW。
4. **世代組合：**
   - 能確認的 Blackwell 站點：Abilene（GB200）、Fairwater Wisconsin（GB200）、Fairwater Atlanta（GB200 和 GB300 都有，比例未揭露）。2026 年底合計 1.83 GW（Fairwater 以 100% 計入）。
   - VR200：找不到任何 OpenAI 專屬上線的證據。模型 2026 年給 0.05。
   - GB300 對 GB200 各半（模型 2026 年各 0.275）沒有實體依據。已揭露的主力站以 GB200 為主。
5. **算力怎麼分配：**
   - 只有 2024 年（Epoch）和 2025 年（外流文件：推論 84 億美元，其中付費 45 億、免費 39 億；付給 Microsoft 的研發費 105.9 億美元）有數字。
   - 2026 年只有計畫數：推論 141 億美元；全部算力 500 億美元（Brockman）。
   - 研發實驗和內部使用沒有任何量化數字。
6. **token 量：** 最新可核實的是 API 在 2026-03-31 超過每分鐘 150 億 token。之後沒有新數字（2026 DevDay 沒有公布用量統計）。ChatGPT 每日訊息數停在 2025-08 的 30 億則。Codex 沒有絕對量。

## 1. 表一：逐合約／逐站點

GW 口徑：Epoch 的數字是 IT 電力；公司數字多半沒說口徑。「模型 GW」取自 company-models/openai/model/20261212_OpenAI_v0.6.7.xlsx 的 Compute 頁第 79–87 列（data_only 讀值）。

| 對手方／站點 | 公告日 | 晶片 | 公開顆數 | 公開 MW／GW（口徑） | 上線進度（證據） | 金額／期間 | 模型怎麼算（2025／2026 GW） |
|---|---|---|---|---|---|---|---|
| Microsoft Azure 增量承諾 | 2025-10-28 | 未揭露 | 未揭露 | 未揭露（R：wattonomics A_us_cloud.csv「GW 與年期不存在」） | — | 2,500 億美元；期間未揭露（Verified：Microsoft 8-K）| 0.992／1.984＝付款 ÷ 每 GW 年價 120 億（Analogy）；期間 2025–2030（Assumed）|
| └ Fairwater Atlanta | 2025-11-12 | GB200＋GB300（Microsoft Source，R：TK 20261025_決定變數_B段/證據原稿.md）| 「hundreds of thousands」；Epoch 估約 30.4 萬（computeatlas 2026-10-07，R）| 636 MW IT（Epoch 2026-06-14，Analogy，R）| 第 1–4 棟上線（Epoch 衛星）；OpenAI 占比未揭露，屬不可分離 | 含在上一列 | 含在 Azure 列 |
| └ Fairwater Wisconsin | 2025-09 | GB200 | Epoch 估約 17.6 萬（R）| 369 MW IT（Epoch；2026-04-16 第 1 棟）| Nadella：「going live, ahead of schedule」（TechNews 轉引，R）；全站 2,263 MW 預計 2028 | 同上 | 同上 |
| └ Goodyear AZ、Project Osmium | — | 未核對（推定 Hopper 世代） | — | 202／190 MW IT（Epoch：OpenAI 標 likely／speculative，R：J7 csv）| 2025 年即已上線 | — | 同上 |
| └ 首個 GB300 叢集 | 2025-10-09 | GB300 NVL72 | 「more than 4,600」（Azure 部落格，F1；Tom's Hardware 寫 4,608 顆 GPU）| 約 9 MW（Derived：4,608 × 約 2 kW）| 已上線（Microsoft） | — | — |
| Oracle：Stargate Abilene（Crusoe 建、Oracle 承租） | 2025-01 | GB200（OpenAI 2026-04-29：「runs NVIDIA GB200 systems」，F1） | Bloomberg 2025-03：「as many as 400,000」（容量，非已裝，F1）；Oracle 說 FY27Q1 在 Abilene 交付 13.1 萬顆（Fool 逐字稿，R：oracle_facts）| Oracle：「6 of the 8 campus buildings, representing 618 megawatts」（2026-09-10，Interested-party：Oracle，R）；Epoch 2026-11-01 估 824 MW IT（F1）| 8 棟全上線（Epoch 估計；Oracle 未確認最後 2 棟）；擴建 0.6–0.8 GW 已取消（2026-03）| Abilene 租約金額未揭露 | **模型沒有這一列**（Oracle 列從 2027 起）→ 0／0 |
| Oracle：4.5 GW 擴大合約 → Shackelford、Doña Ana、Port Washington、Saline | 2025-07-22／09-23 | 未揭露 | 未揭露 | 合約 4.5 GW（OpenAI 自述）；Epoch 設施電力 2.0／2.2／1.3／1.4 GW（R）| Shackelford：Oracle 說「115MW of power capacity is already available online」（DCD 2026-06-11，F1；Interested-party：Oracle）；Epoch 預測首棟 2027-08，兩者衝突。Doña Ana：2027 上半年開始交付，Oracle 已發不可抗力通知。Port Washington、Saline：2027 下半年 | 約 3,000 億美元／5 年（WSJ 報導，雙方未發稿）| 0／0；2027 起 4.5（揭露值，期間內固定）|
| SoftBank／SB Energy：Milam TX | 2025-09 | 未揭露 | — | 1.2 GW（設施）；Epoch 857 MW IT | Epoch 2026-05-22：0 MW，第 1 棟仍在施工（F1）| — | 不在模型內 |
| SoftBank：Lordstown OH | 2025-09 | — | — | 不到 0.3 GW；Epoch 214 MW IT（預測 2027-03）| 2026-07 還沒有任何一棟上線 | — | 不在模型內 |
| SB Energy Ports Pike OH | 2026-08-17 | NVIDIA（獨家） | — | 首期 4.25 GW IT；全園區 8 GW IT（NVIDIA 新聞稿，Interested-party，R）| 2028 起分期 | 20 年租約；NVIDIA 擔保最多 1,050 億美元（WSJ 轉述）| 不在模型內 |
| OpenAI Effingham GA（Georgia Power） | 2026-08-26 | — | — | 3,200 MW 負載（Verified：喬治亞州公用事業委員會核准，R）| 2028–2032 | — | 不在模型內 |
| CoreWeave（三份合約） | 2025-03／05／09 | 未揭露（Denton 推定 Blackwell，未核對） | 未揭露 | 未揭露；Epoch 把 Denton 262 MW（likely）和 8 個 speculative 站標為 OpenAI 相關（R）| Denton 2026 年中全站上線（CoreWeave 法說，R）；CoreWeave 全公司 >1.7 GW active（S&P 2026-11-16，F1；OpenAI 未出現）| 119＋40＋65＝224 億美元；至 2029–2031 | 0.124／0.249＝付款 ÷ 120 億 |
| AWS（NVIDIA） | 2025-11-03 | GB200＋GB300 | 「hundreds of thousands」（Amazon，F1）| 未揭露 | 「all capacity targeted to be deployed before the end of 2026」（目標，F1）；實際交付量未揭露 | 380 億美元／7 年 | 0.113／0.226＝付款 ÷ 120 億 |
| AWS（Trainium） | 2026-02-27 | Trainium3／Trainium4 | — | 約 2 GW（Amazon Q1 新聞稿，R）；WSJ 另說推論 3 GW＋訓練 2 GW | 「2027 起爬坡」（R）| 1,000 億美元／8 年 | 0／0.25（揭露 2 GW，期間內線性爬升）→ **2026 年與公司說法不符** |
| Google Cloud | 2025-05（Reuters） | 未揭露 | — | 未揭露 | 已搜尋，未找到 MW 或上線資料 | 未揭露 | 不在模型內 |
| Cerebras | 2025-12（簽約）；2026-01（報導）| CS-3（WSE-3），每台 23 kW | 750 MW ≈ 3.28 萬台（Next Platform 的推算，R）| 750 MW（CS-3 系統 IT；S-1，Verified）＋1.25 GW 選擇權 | 2026-09-30 時交付「fell short of the contractual schedule」（XenoSpectrum 2026-11-13 轉述 Q3 財報，F1）；Q3 來自 OpenAI 營收 7,240 萬美元 | >200 億美元；每批 3–4 年 | 0／0.125（750 MW 線性爬升）|
| AMD | 2025-10-06 | MI450（Helios 機架） | — | 6 GW（處理器功耗口徑，Interested-party）；首批 1 GW 從 2026 下半年 | AMD 2026-11-03：OpenAI「already running workloads on the first Helios rack-scale systems」（24/7 Wall St，F1）；MW 未揭露 | 認股權證，不是採購金額 | 歸在「自研／其他」世代占比，沒有 GW 列 |
| Broadcom（Jalapeño 自研） | 2025-10-13 | Jalapeño，700 W TDP（Hot Chips 2026，R）| — | 10 GW 到 2029；Broadcom 說 2027 部署 1.3 GW、2028 超過 5 GW（R）| 2026 年底首批部署（目標）；Broadcom 2026-12-09 法說沒提 OpenAI（F1）| 未揭露 | 同上 |
| NVIDIA 意向書 | 2025-09-22 | Vera Rubin | — | 10 GW；首批「second half of 2026」（OpenAI，R）| 已搜尋，未找到 OpenAI 的 VR 上線證據（Microsoft FY27Q1 說已交機第一批 VR，但沒說給誰，R）| 意向書；後改為 300 億美元股權投資（報導）| 比較用，不計入 |
| Stargate UAE（G42／Khazna） | 2025-05-22 | 未揭露（只寫「thousands of specialised processors」）| — | 第一期 200 MW；屬於 1 GW 叢集，再屬於 5 GW 園區（不可相加）| Khaleej Times 2026-12-08：兩棟完工、「entered the commissioning phase」，**還沒上線**（F1）| — | 不在模型內 |
| Stargate UK、Norway（Nscale） | 2025 | — | — | — | 2026-04 暫停；Norway 改由 Microsoft 承接（R）| — | 不在模型內 |

## 2. 表二：由下而上的 GW 與晶片組成（只用實體資訊）

做法：用 Epoch 各站 IT MW 的時間表（R：TK J7 csv，121 列）做階梯式加總，再補上兩筆更新：Abilene 依 Epoch 2026-11-01 頁面為 412→618（9-10）→824（11-01）MW；UAE 2026 年不計入（還在試運轉）。用逐日平均算出 2026 平均。OpenAI 使用占比用三種情境（Assumed，與 J7 相同）：confident／likely／speculative 分別計入 低 1／0.5／0、中 1／0.75／0.25、高 1／1／1。

| 時點 | Epoch 站點合計（低／中／高）| 未追蹤部分＝1.9 − 2025 年底站點合計（假設 2026 不變）| 合計（低／中／高）| 模型現值 |
|---|---|---|---|---|
| 2025 年底 | 0.51／0.74／1.13 | 1.39／1.17／0.77 | 1.9（恆等式）| 2025 供給 1.23；SRC 1.9 |
| 2026 平均 | 1.01／1.41／2.06 | 同上 | **2.40／2.58／2.83** | 合約供給 2.83（付款 ÷ 價＋揭露）；P×Q 口徑二 3.0（2.5–3.8，Assumed）|
| 2026 年底 | 1.56／2.10／2.99 | 同上 | **2.95／3.27／3.76**；AWS 若如期交付再加 ≥0.4 | P×Q 口徑三 4.6（3.5–5.7，Assumed）|

缺什麼：
- 未追蹤部分沒有站點資料。2026 年它可能新增（Azure 其他機房、Oracle 其他機房），也可能退租。
- AWS 的實際交付顆數。
- AMD 和 Cerebras 已上線的 MW。
- Fairwater 的 OpenAI 占比（不可分離）。

### 按世代分（2026 年底，100% 計入）

| 世代 | 有實體證據的站點 | MW IT | 備註 |
|---|---|---|---|
| H100（Hopper） | Goodyear、Osmium（推定 Hopper，未核對）；未追蹤部分多半在這裡 | 0.39＋未追蹤 0.77–1.39 | 未追蹤部分也可能有 A100，模型沒有 A100 這個世代 |
| GB200 | Abilene 824、Fairwater WI 369；Atlanta 有一部分 | 1.19＋部分 Atlanta | 以公司說法為據 |
| GB300 | Atlanta 有一部分、Azure 4,608 顆叢集、AWS 有一部分 | 無法拆分 | GB200／GB300 的比例沒有人揭露 |
| VR200 | 無 | 0（已搜尋，未找到）| 模型 2026 年給 0.05 |
| 其他 | AMD Helios 已在跑；Cerebras Q3 約 0.04 GW（Derived，算式見下） | 未揭露 | 模型「自研／其他」給 0.05 |
| 世代未揭露 | Denton 262、CoreWeave 各 speculative 站 507 | 0.77 | |

Cerebras 換算（Derived；這是用「合約本身的價格」推的，不是用假設的每 GW 合約價）：每年價值 ≈ 200 億 ÷ 3.5 年 ≈ 57 億美元／750 MW，即每 MW 年約 760 萬美元。Q3 營收 7,240 萬加回認股權攤提 320 萬，約 7,560 萬美元，年化約 3 億美元 → 約 40 MW。假設輸入：期間 3.5 年（Assumed）、金額取下限 200 億。

模型與實體差最多的地方：
- (a) Oracle／Abilene：模型 0；實體年底 0.82 GW。
- (b) Azure：模型 1.98 是用付款反推，靠不住。
- (c) Trainium 在 2026 年的 0.25。
- (d) 世代：GB300 占 0.275 和 VR200 占 0.05 都沒有實體依據。

整體 GW 落在相近範圍，是因為 (a) 與 (b)(c) 互相抵銷。

### 公司或高層自己講過的總量（對照）

| 說法 | 值 | 來源 | 性質 |
|---|---|---|---|
| 2023／2024／2025 年底算力 | 0.2／0.6／1.9 GW | Friar（DCD 2026-01-21，R）| Interested-party：OpenAI |
| 2025 年底前 GPU 顆數 | 「well over 1 million」 | Altman（R：TK G03）| Interested-party：OpenAI |
| 已簽約 | >10 GW；90 天內新增 >3 GW | OpenAI 2026-04-29（F1）| Interested-party；屬簽約，不是上線 |
| 2027 目標 | 「low double-digit」GW | 投資人備忘錄（Tae Kim、Epoch 轉述，R）| Interested-party；二手 |
| 2030 規劃 | 30 GW | 同上 | 同上 |
| 2025-12 的 H100 等值 | 174.3 萬（區間 125–219 萬）| Epoch 2026-09-09（F1）| Analogy；是由 1.9 GW 推出來的，不是獨立證據 |
| 2026 年底（第三方） | 約 5 GW | SemiAnalysis，經 NextBigFuture 轉述（R）| Analogy |

## 3. 表三：算力怎麼分配

| 期間 | 項目 | 值 | 來源與讀法 | 等級 |
|---|---|---|---|---|
| 2024 | 全部雲端算力 | 約 70 億美元 | Epoch data insight（2025-10，F1）| Analogy（Epoch 推估）|
| 2024 | 推論／研發 | 約 20 億（圖上 18 億）／約 50 億；研發「most」用於研究、實驗和未發布模型，不是最終訓練 | 同上 | Analogy |
| 2025 | 推論合計 | 84 億美元（付費 45 億、免費 39 億）| 模型 SRC_OAI_047–049 記為 The Information 2026-02；TechTimes 2026-06-16 則說 84 億是 Sacra 的估計（F1）→ **出處互相衝突** | Interested-party：外流文件；等級 3 |
| 2025 | 免費用戶占推論支出 | 46%（＝3.9 ÷ 8.4）| Derived | |
| 2025 | 付給 Microsoft 的研發費 | 105.9 億美元；全年付 Microsoft 172 億美元（營業成本 60.47 億）| 外流的經查核財報（Zitron 公布、FT 證實；TechTimes 轉述，F1）| Interested-party；二手 |
| 2025 H1 | Azure 推論 | 50.2 億美元；2024 到 2025 Q3 合計 124.3 億美元 | 同上 | 同上 |
| 2025 | 研發與推論占比 | 「divided roughly evenly between R&D and inference」 | Epoch 2026-09-09（F1）| Analogy |
| 2026（計畫） | 推論 | 141 億美元；2030 年 850 億美元 | The Information 2026-02（R：SRC_OAI_050／051）| Interested-party；二手 |
| 2026（計畫） | 全部算力 | 500 億美元 | Brockman 出庭證詞（Bloomberg Law 2026-05-05，R）| Interested-party |
| 訓練單次 | GPT-6 Astra | 約 10 萬顆以上 Grace Blackwell NVL72 | 黃仁勳（PC Gamer 2026-09-07，R；原話只到此，「40 萬顆」是記者的寫法）| Interested-party：NVIDIA |
| 研發實驗 | — | 2026 年：已搜尋，未找到 | — | — |
| 內部使用 | Codex 占內部輸出 token 的 99.8% | 只有比例，沒有量（Axios 2026-06-25，R）| Interested-party |
| 付費與免費的推論 GW | — | 不存在公開數字；模型的 G38／G39 是用 token 換算的 | — | — |

## 4. 表四：token 與營收的揭露

| 項目 | 值 | 時點 | 來源 | 等級 |
|---|---|---|---|---|
| API 每分鐘 token | 60 億 | 2025-10 | Altman DevDay（R）| Interested-party |
| API 每分鐘 token | 「超過」150 億 | 2026-03-31 | OpenAI 融資公告（R：SRC_OAI_145，等級 1）| Interested-party |
| API 之後的新值 | 已搜尋，未找到；2026-09-29 DevDay 只公布速度規格（每秒 300 token）| — | wccftech、FourWeekMBA（F1）| — |
| GPT-5-Codex | 約 3 週服務超過 40 兆 token | 2025-10 | Epoch 用量資料集（R）| Interested-party |
| Codex 占（Codex＋ChatGPT）輸出 token | 組織用戶 63.3%；個人用戶 16.5% | 截至 2026-06-11 的 28 天 | arXiv 2606.26959（R）| Interested-party；沒有絕對量 |
| Codex 週活 | 160 萬（2026-03）→ 300 萬（04）→ 500 萬（06）；「ChatGPT Work＋Codex」1,000 萬（定義不明）| — | R；搜尋標題 | Interested-party |
| ChatGPT 每日訊息 | 25 億（2025-07）；30 億（2025-08，全部方案）；消費方案 26.3 億（2025-06，NBER）| — | R | Interested-party |
| 週活 | 9 億（2026-02）→ 超過 10 億（2026-09-08）→ 12 億（DevDay 回顧；Friar 2026-11）| — | R；Pulse 2.0 2026-11-09（F1）| Interested-party |
| 付費訂閱 | 5,000 萬（2026-02）→ 超過 1 億（2026 Q3）| — | R；INSIDE 2026-11-11（F1）| Interested-party |
| 付費企業用戶 | 超過 900 萬（2026-02）；企業客戶超過 200 萬家 | — | R | Interested-party |
| 企業對消費營收 | 60／40（2026 年初）→ 8 月企業超過消費 → 50／50（2026 Q3）| — | Friar（R）| Interested-party |
| API 對訂閱營收占比 | 已搜尋，未找到 | — | — | — |
| 各等級模型占比 | 不存在公開數字（模型的層級組合是 Demand 頁推出的 Assumed）| — | — | — |
| 年化營收的口徑衝突 | Axios 約 680 億美元（DevDay，經 wccftech）對 WSJ 11 月底約 500 億美元 | 2026-09／11 | F1 | 口徑不同，不可直接比 |

## 5. 結論：哪些格子現在能由下而上、哪些只能假設

**現在就能由下而上（實體證據）：**
- Abilene 的 MW 和時程（Oracle 說法加 Epoch）。
- Fairwater 兩站的 MW（Epoch）。
- CoreWeave 各站的 MW（Epoch）。
- 2025 年底總量的錨點（Friar）。

**只能假設：**
- Fairwater 的 OpenAI 占比：缺分配比例。
- 未追蹤的 Azure 舊機隊：缺站點清單。
- AWS 已交付量：缺顆數或 MW。
- AMD、Cerebras 已上線的 MW：缺交付量。
- GB200 對 GB300 的比例：缺機型組合。
- VR200 何時上線：缺 OpenAI 的確認。
- 付費、免費、訓練、實驗的 GW 拆分：2026 年缺任何揭露。
- 2026 年的 token 量：缺 OpenAI 的新揭露。

**補證方法（依 CP 值排序）：**
1. **首選（成本低、影響大）：**
   - 每月重抓一次 Epoch 的站點 CSV（用 Andy 電腦上的內建瀏覽器，J7 已證實可行）。
   - 讀 Oracle Q2 FY27 法說（2026-12-14）：確認 Abilene 第 7、8 棟、Shackelford 的 115 MW，以及交付的 GPU 顆數。
   - 能直接修正表二的 Oracle 列和年底值。
2. **次佳：** 讀交易對手的強制揭露。
   - Cerebras 10-Q：交付量對合約時程。
   - Amazon 10-K／10-Q：OpenAI 相關部分。
   - AMD Q4 法說。
   - Microsoft 10-Q 依 ASC 850 揭露的 OpenAI 營收（每季 100 億美元）。這一項要換成 GW 還是得用價格，只能當對照，不能當實體證據。
3. **第三：** 付費來源。
   - The Information 的 2026 年算力分配。
   - SemiAnalysis 的資料中心模型。
   - 證據力最強，但成本高，而且要 Andy 的帳號。

**停損點：** 未追蹤部分（0.77–1.39 GW）的不確定性，和年底範圍的寬度屬於同一個量級。在 Microsoft 揭露 Fairwater 的分配比例之前，再查 CoreWeave 的 speculative 小站，翻不了結論。

## 6. 沒做到或無法核對的事
- **WebFetch 權限逾時被擋**（照指示沒有重試）：
  - Yahoo Finance 的 Friar 2026-11-10 專訪原文
  - investor.oracle.com
  - Epoch 的 Fairwater Atlanta 與 Wisconsin 目錄頁
- **其他讀不到的頁面：**
  - Next Platform 的 Cerebras 文章被導向 tollbit，沒讀。
  - The Information、Bloomberg 在付費牆後，沒讀。
  - 沒有對 sec.gov 發出請求。
- **還沒發生：** Oracle Q2 FY27 要到 2026-12-14 才發布，本報告沒有 Oracle 的最新數字。
- **已搜尋，未找到：**
  - OpenAI 的 Vera Rubin 上線
  - Google Cloud 給 OpenAI 的 MW
  - Jalapeño 的實際部署
  - AWS 的實際交付顆數
  - 2026 年的 token 新值
  - API 對訂閱營收的占比
  - 2026 年研發實驗的算力
- **未核對：**
  - Goodyear、Osmium 的晶片世代
  - Denton、CoreWeave 各站的晶片
  - Stargate India、韓國、日本等海外計畫（本輪沒搜尋）
- **口徑與時效風險：**
  - 表二的未追蹤部分假設 2026 年不變，可能低估新增、也可能漏掉退租。
  - AWS 自 2025-11 起的容量可能已經含在 1.9 GW 裡，有重複計算的風險。
  - Shackelford 的 115 MW 是「供電容量」，不等於已裝好的 GPU。
- 每一筆網頁數字都是摘要工具讀一次（F1），沒有逐字全文；短引用以工具回傳的引號內容為準。
