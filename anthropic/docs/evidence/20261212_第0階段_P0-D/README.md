> 查證日期：2026-12-12
> 性質：唯讀查證，未改模型
> 讀取等級說明：外部網頁多為摘要工具讀一次（等級 3），未逐字複核
# P0-D 查證報告：Anthropic 算力由下而上盤點（唯讀）

本題適用高不確定性預估工作原則（`company-models/docs/plan/高不確定性預估工作原則.md`，已讀全文）。沒有改任何檔，也沒有 commit。

**讀取說明**
- 模型讀的是最新版 v0.2.5：`company-models/anthropic/model/20261207_Anthropic_v0.2.5.xlsx`（2026-12-07）。工作單寫的 v0.2.3 已被取代。用 openpyxl data_only 讀了 Compute 第 63–255 列和 SRC_ANT 全頁；Cost、Inputs 頁沒有逐列讀。
- **網站阻擋**：sec.gov 和 efts.sec.gov 都被代理擋下（403），我沒有繞道。另有兩個網址等使用者授權逾時、沒有讀到：anthropic.com/news/higher-limits-spacex 和 axios.com/2026/05/20/anthropic-spacex-compute。
- 招股書原文一律用 repo 既有摘錄：
  - `anthropic/docs/reports/20261111_Prospectus原文摘錄.md`（2026-11-10 初步招股書）
  - `20261103_S1A原文摘錄.md`（S-1/A No.1）
  - `20261102_S1原文核對.md`
  - `Tokenomics/docs/evidence/20261026_Anthropic_S1/S1_原文摘錄.md`（S-1 原文逐字）
- **缺口**：repo 沒有 S-1/A No.3（2026-11-17）與最終招股書的全文摘錄。報導指 IPO 在 2026-11-20 完成。

**讀法代號**（表內「讀法」欄用）
- R＝repo 既有摘錄（S-1 部分是 chat 端以瀏覽器逐字讀過原文）
- F1＝WebFetch 摘要一次
- S＝只看到搜尋結果標題

---

## 一句話結論

**目前能由下而上落到實體的，只有 4 個站點：**
- AWS New Carlisle：1,037 MW
- Google Cloud TPU：「遠超過 1 GW」，以 100 萬顆 Ironwood 換算約 1.09 GW
- Colossus 1：340 MW
- Fluidstack 鏈的幾個 TPU 機房：42–546 MW

加總後，2026 年底約 2.4–4.1 GW（IT），與 NYT 11-03 報導的「2026 年底超過 3.5 GW」相容。

**模型的 2026 年平均 3.04 GW 落在這個區間上緣以上。** 主要多在兩列，兩列都是用付款 ÷ 合約價反推的：
- SpaceX：模型 0.83 GW，實體只有 0.20
- 「S-1 承諾未歸屬餘額」：2027 年 2.375 GW，沒有任何實體對應

**（此處一段涉及非公開文件，已移除，不進公開 repo）**

---

## 表一：逐合約／逐站點

GW 口徑：凡未註明者為「未明」。模型值取 Compute 頁年平均 GW（2026／2027）。

| # | 對手方／站點 | 公告日 | 晶片 | 公開顆數 | 公開 MW／GW（口徑） | 站點與上線時程 | 金額與期間（招股書，$B） | 模型現值與算法 |
|---|---|---|---|---|---|---|---|---|
| 1 | AWS 既有＋Project Rainier（New Carlisle, IN） | 2024-11、2025-10 啟用 | Trainium2 | 2025-10 約 50 萬顆，2025 年底目標 100 萬（AWS，經 Converge Digest，R，Interested-party AWS）；2026-04「超過 100 萬顆使用中」（Anthropic 新聞稿，R，Interested-party Anthropic） | 園區上限 2.2 GW（設施，AWS）；Epoch 衛星估 IT：2025-12 626 MW、2026-10 1,037 MW（另一頁 910）、2028Q1 1,925 MW（R，Analogy） | 2025-10 啟用；South Campus 775 MW 在建，滿載不早於 2027 年底（AWS 濕地申請，經 Measured AI 轉述，R） | 2025 前合約未單列 | 「既有雲端」2025 年 0.88 GW（其中 Trn2 0.35），2026 年 0.29 GW；算法：2025 算力費用 $7.326B ÷ 加權合約價 $8.33B／GW／年，晶片組合是假設值 |
| 1b | AWS Ridgeland、Canton（MS） | — | 未揭露 | Epoch 估約 21.4 萬 H100 當量 | Ridgeland 228–284、Canton 284 MW（IT，Epoch） | 使用者是 Anthropic 屬「推測」（Wattonomics `S_sites.csv`） | — | 未單列 |
| 2 | Amazon 擴大協議 | 2026-04-20 | Trainium2–4 | — | 最多 5 GW（上限）；2026 年底前新增近 1 GW（Anthropic 新聞稿，R，Interested-party） | 站點未揭露 | ≥110.0，2026-05～2036-04（R，Verified） | 2026 年 0.79、2027 年 1.58 GW；金額型（付款 ÷ $7.32B／GW） |
| 3 | Google Cloud TPU | 2025-10-23 | TPU v7 Ironwood | 最多 100 萬顆（Anthropic 新聞稿，R，Interested-party） | 2026 年上線「遠超過 1 GW」 | 站點未揭露 | ≥121.3，2026-04～2033-07（S-1/A，R，Verified） | 2026 年 0.96、2027 年 1.93 GW；金額型（付款 ÷ $8.4B） |
| 3b | Google 額外 TPU | S-1 揭露 | TPU | — | — | 2028–2031 交付 | 125–150，不在承諾表內（R，Verified） | 含在「S-1 承諾未歸屬餘額」情境裡 |
| 4 | Google／Broadcom 次世代 TPU | 2026-04-06 | 次世代 TPU | — | 約 3.5 GW，2027 起（Broadcom 8-K 經 Boardroom Alpha 轉載，R，Verified）；「multiple GW」（Anthropic）；2026-05 Anthropic 稱約 5 GW（R，Interested-party） | 設施由他方營運；招股書說租賃「一部分 2026 年已上線，其餘 2027 起」（R，Verified） | Broadcom 設備租賃 161.2（不含利息），其中 2026 租約 125.2，五年（R，Verified） | 2026 年 0、2027 年 1.75、2028 年 3.5 GW；直接用揭露的 GW |
| 5 | Microsoft Azure＋NVIDIA | 2025-11-18 | Grace Blackwell、Vera Rubin | — | 最多 1 GW（Anthropic 新聞稿，R，Interested-party） | 未揭露 | ≥47.2，最高 49.2，2026-11～2033-06（初步招股書，R，Verified） | 2027 年 0.30、2028 年 0.61 GW；金額型（$12B，GB300） |
| 6 | AMD | 2026-07-22 | MI450 系列（MI455X／Helios） | — | 最多 2 GW，第一個 1 GW 2027H1 起（AMD 新聞稿，R，Interested-party AMD） | 已知第一個站點：Riot Rockdale，96 MW（IT）2027-12、95 MW 2028-06（Riot 簡報；客戶身分是 Bloomberg 報導，R） | >20（初始容量全數採購時），可再加購約等量（R，Verified） | 2027 年 0.8、2028 年 1.6 GW；2 GW × 計入比例 0.8 |
| 7 | SpaceX／xAI Colossus 1（Memphis） | 2026-05-06 | NVIDIA H100／H200／GB200 | Anthropic 稱「超過 22 萬顆」（R）；Epoch 拆分：15 萬 H100＋5 萬 H200＋3 萬 B200（F1，Analogy） | Anthropic 稱「300 MW 以上」（口徑未明）；Epoch 估 340 MW（IT），2025-07 起持平（F1，Analogy） | Epoch 假設 2026-06-01 起由 Anthropic 使用；有報導說主要用於推論（S，Tom's Hardware 標題） | ≤120.5 至 2029；全部交付後每月約 3.1，預期 2026-12；2027-01／03 後任一方可 90 天通知取消（R，Verified）。SpaceX 申報的舊合約是每月 1.25（R，Verified） | 2026 年 0.83、2027 年 1.25 GW；每月 $1.25B × 12 ÷ $12B（Hopper） |
| 7b | SpaceX 其他容量 | 2026-11-18 | NVIDIA | — | Musk 說 Anthropic「最可能」再要 10 GW（DealBook，經 IBTimes，F1，Interested-party SpaceX） | 未定 | 月費由 1.25 升到 3.1，代表 Colossus 1 以外還有容量，但 MW 未揭露 | 未計 |
| 8 | Nscale Monarch（WV）Building 1 | 2026-08-27 | Vera Rubin | — | 460 MW（口徑未明；DCD 引 Bloomberg，R，Interested-party） | 2027 年底起 | ≤44.6 至 2033（R，Verified） | 2028 年 0.23、2029 年 0.46 GW；直接用揭露 MW |
| 9 | Lambda | 2026-09 | NVIDIA | — | 350 MW（口徑未明；WSJ 經 VKTR，R） | 可能是 Hut 8 Beacon Point（媒體報導） | 41.3 至 2034；其中 34.9 因 Lambda 未在期限內取得場地租約，任一方可終止（R，Verified） | 2027 年 0.175、2028 年 0.35 GW；揭露 MW |
| 10 | Volta Infra（Bitdeer Tydal，挪威） | 2026-08-05 | Vera Rubin | — | 121 MW（IT），由 133 MW（設施）支撐；兩期等量（Bitdeer 新聞稿，Wattonomics `S_sites.csv`，R） | 第一期 2026-12-31、第二期 2027-03-31 起算 | 約 10（媒體） | 2027 年 0.0665、2028 年 0.133 GW：**把 133 MW 設施口徑當成 IT，多算約 10%** |
| 11 | Akamai | 2026-05 | RTX PRO 6000 Blackwell | 未揭露 | 未揭露 | 未揭露 | 約 1.8，七年（媒體） | 2026 年 0.012 GW；金額型 |
| 12 | CoreWeave | 2026-04-10 | 「多種 NVIDIA 晶片」（CEO 對 Bloomberg 說） | 未揭露 | 未揭露 | 美國資料中心，2026 下半年起（SiliconANGLE，F1） | 未揭露 | 不計入 |
| 13 | Fluidstack 自建（$50B） | 2025-11-12 | Google TPU（第三方說法） | — | 首批德州、紐約站點未揭露；DCD 推測單站 168–360 MW（R，Analogy） | — | — | 0（視為租用，已含在承諾內） |
| 13a | Fluidstack 鏈：TeraWulf Lake Mariner（NY）CB-3／4／5 | — | TPU（推定） | — | 42／168／168 MW（IT） | CB-3 2026-07 交付；CB-4 原訂 2026Q3 通電，已延後；CB-5 延到 2027Q1（TeraWulf 財報，R）。使用者 Anthropic 屬媒體說法 | — | 未單列 |
| 13b | Fluidstack 鏈：Abernathy（TX）合資 | — | TPU（推定） | — | 168 MW（IT） | 2026 下半年 | — | 未單列 |
| 13c | Fluidstack 鏈：Cipher Barber Lake（TX） | — | TPU v7（Epoch 歸屬） | — | 168＋39 MW（IT） | 168 MW 2026Q4–2027Q1 分批；39 MW 2027-01 前；承租方只寫「a leading AI lab」 | — | 對照列（不計） |
| 13d | Fluidstack 鏈：Hut 8 River Bend（LA） | — | TPU | — | 245 MW（IT） | 2027Q2 首個資料廳（Hut 8 新聞稿，R） | 7.0，15 年 | 對照列 |
| 14 | 直接承租的機房（不另計晶片） | — | — | — | TeraWulf Kentucky 401 MW（IT，8-K，Verified）2027H2–2028 初；Nexus Hubbard 首期 500 MW（口徑未明，FT），但州政府建照工期到 2027-10 | — | — | 對照列；硬體已含在 TPU 或 AMD 合約 |
| 15 | 「S-1 承諾未歸屬餘額」 | 招股書 | 未指定 | — | — | — | 承諾總額 900.9 的未對應部分 | 2026 年 0.146、2027 年 2.375、2028 年 2.80 GW；付款 ÷ 通用合約價 |

---

## 表二：由下而上的 GW（只用顆數 × 每顆功耗，或揭露的 MW；IT 口徑）

**每顆功耗（Analogy，只能當區間用）**
- Ironwood：Google 說 9,216 顆一個 pod，網路共「近 10 MW」（Google 部落格 2025-04-09，F1）。換算 10 ÷ 9,216 ≈ 每顆 1.085 kW，算上限。
- Colossus 1：340 MW ÷ 23 萬顆 ≈ 每顆 1.48 kW。

| 列 | 2025 年底 | 2026 平均 | 2026 年底 | 算式與假設 | 模型 2026 平均（2027） |
|---|---|---|---|---|---|
| 1 Rainier | 0.626 | ≈0.83 | 1.037 | Epoch 值；年平均以兩點線性內插（Assumed） | Trn2 0.116＋擴大 0.791＝0.907（1.58） |
| 1b Ridgeland／Canton | 0 | 0（上限 0.5） | 0（上限 0.57） | 使用者是推測，不入基準 | — |
| 2 Amazon 擴大 | 0 | 0–0.5 | 0–1.0 | 只有公司「近 1 GW」目標；可能與 1 的 South Campus 重疊 | 見上 |
| 3 Google Cloud TPU | 0（新約） | 0.27–1.0（線性約 0.54） | 1.0–1.09 | 1,000,000 × 1.085 kW＝1.085 GW；公司下限「>1 GW」 | 0.963（1.925） |
| 3 之前的 TPU、NVIDIA 舊雲 | 缺 | 缺 | 缺 | 顆數與 MW 都未揭露 | 2025 TPU v6e 0.44＋Hopper 0.088（組合是假設） |
| 4 Broadcom 次世代 | 0 | 0 | 0 | 2027 起最多 3.5 GW，爬坡速度未揭露 | 0（1.75） |
| 13a–c Fluidstack 鏈 | 0 | 0.03–0.08 | 0.04–0.55 | 42＋（0–168）＋（0–168）＋（0–168）MW，依交付時程 | 0 |
| 5 Azure | 0 | 0 | ≈0 | 付款 2026-11 起，上線 MW 未揭露 | 0（0.30） |
| 6 AMD | 0 | 0 | 0 | 已知第一個站點 2027-12 | 0（0.8） |
| 7 Colossus 1 | 0 | 0.20 | 0.34 | 0.34 × 7 ÷ 12 | **0.833（1.25）** |
| 7b SpaceX 其他 | 0 | 缺 | 缺 | 月費升到 3.1 代表還有容量，MW 未揭露 | — |
| 8 Nscale | 0 | 0 | 0 | 2027 年底起 0.46 | 0（0） |
| 9 Lambda | 0 | 0 | 0 | 2027 起 0.35，可能被終止 | 0（0.175） |
| 10 Volta | 0 | 0 | 0–0.06 | 2027 平均 ≈ 60.5＋60.5 × 0.75＝0.106；滿載 0.121 | 0（0.0665） |
| 11 Akamai、12 CoreWeave、13 Fluidstack 自有 | 缺 | 缺 | 缺 | 顆數與 MW 都未揭露 | 0.012；0；0 |
| 15 S-1 未歸屬餘額 | — | 缺 | 缺 | 沒有任何實體資訊 | **0.146（2.375）** |
| **合計（可識別部分）** | **≥0.63** | **約 1.3–2.6，另有缺口** | **約 2.4–4.1，另有缺口** | — | **3.04（10.25）** |

**對照值**
- 2025 年底 1.4 GW：媒體轉述投資人資料；Measured AI 也估 1.4（Analogy）。
- 2026 年底「超過 3.5 GW」：NYT 2026-11-03，記者引述知情人士，經 Crypto Briefing 與 roic.ai 轉述，F1 兩次相符，Interested-party。
- 2027 年「大約再翻倍」：同一則 NYT 報導。
- 模型對照列 C155 仍用 NYT 09-18 的「2026 年底約 5 GW」，已被 11-03 的報導取代。
- 模型 C154 的「年底近似」6.64 GW，是本年與次年平均值的線性近似，2026 年被 2027 年拉高，不宜當年底值看。

**差最多的幾列與原因**
1. **SpaceX（2026 年 0.83 對 0.20；2027 年 1.25 對 ≥0.34）。** 模型用每月 $1.25B ÷ 每 GW 年 $12B。若 $1.25B 只對應 Colossus 1 的 340 MW，隱含每 GW 年付約 $44B。要讓模型成立，SpaceX 必須在 2027 初交付約 0.9 GW Colossus 1 以外的容量。可觀測量是 SpaceX 或 Anthropic 年報揭露的 MW。
2. **S-1 承諾未歸屬餘額（2027 年 2.375 GW）。** 純金額反推，實體依據是零。
3. **Google Cloud TPU（2027 年 1.93 對約 1.09）。** 100 萬顆的上限換算約 1.09 GW。模型若要成立，Google 代管的 TPU 必須超過 100 萬顆，或每顆功耗更高。
4. **AMD（2027 年 0.8）。** 已知第一個站點 2027-12 才交付 96 MW，2027 平均 0.8 偏早。
5. **Amazon 可能偏低。** 2026 年 Rainier 一處約 0.83，加上「近 1 GW 新增」，模型 0.91 落在區間低端。
6. **Volta** 把設施口徑當 IT，多算約 10%。量小，不值得專門補證。

---

## 表三：算力怎麼分配（正式揭露）

| 項目 | 揭露 | 位置與讀法 | 等級 |
|---|---|---|---|
| 算力費用定義 | 費用涵蓋「research, model development, serving customers, and internal usage of Claude」 | S-1 MD&A，`S1_原文摘錄.md`（R，逐字） | Verified（發行人） |
| 營收成本（付費服務的算力） | 2025 年 2,773、2026 上半年 2,380、前九月 4,812（$M）。腳註：營收成本「substantially all」是服務客戶工作負載的算力 | Note 8 功能別費用；初步招股書 SRC_ANT_596（R） | Verified |
| 研發（訓練、研究、內部使用的算力＋人事等） | 2025 年 6,338、2026 上半年 9,741、前九月 19,240 | Note 8（R）；前九月經 sec-api.io 轉述（F1） | Verified |
| 免費存取的算力 | 列在銷售行銷裡，金額未單獨揭露 | Note 8 腳註 (3)（R，逐字） | Verified |
| 拆分比例上限（Derived） | 付費服務 ≤ 營收成本 ÷ 算力費用：2025 年 37.9%、上半年 26.6%、前九月 25.6%、Q3 單季 24.7%。免費 ≤（功能別銷售行銷 − 性質別銷售行銷與合作夥伴）÷ 算力費用：2025 年 4.7%、前九月（6.62−5.529）÷18.808＝5.8%。研發＋內部使用 ≥ 2025 年 57%、前九月 69%、Q3 71% | 自算；假設通路費全歸功能別銷售行銷（原文未明說） | Derived |
| 訓練與實驗是否拆開 | **找不到**。正式文件只有研發一個總數 | S-1、S-1/A、初步招股書摘錄都沒有；sec-api 摘要也說沒有 | — |
| 2025 訓練 $4.1B | 媒體轉述的 2025 年底預測，不是正式文件 | SRC_ANT_253（R） | Interested-party |
| 內部使用的量化 | S-1/A No.3（2026-11-17）：內部使用 Claude 按牌價計算的價值，2026 年 1 月到 9 月成長超過 250 倍；4 月起每月超過人事費（不含股權報酬）。**沒有金額、token 數或占比** | FourWeekMBA 轉述 S-1/A No.3（F1），原文未讀到 | Verified（二手） |
| 閒置或預留產能 | **找不到**量化揭露。公司只說算力提前 12–18 個月簽約，短期近乎固定（sec-api 摘要，F1）。模型的閒置 10% 是 Assumed | — | — |
| 算力承諾 | 總額 900.9；2030 年底前 451.6；附條件或可終止 186.2；未來 12 個月 70.7（其中附條件 4.2）；表內逐年 5.231／29.165／44.357／47.752／45.070／之後 148.418；未起租租賃 451.2（2026–2028 起租）；無固定金額的安排 150–175；9-30 後新簽 105.7（$B） | 初步招股書第 177–180 頁、F-35、F-67（R） | Verified |

（此處一段涉及非公開文件，已移除，不進公開 repo）

---

## 表四：token 與營收的揭露

| 項目 | 揭露 | 期間 | 來源與讀法 | 等級 |
|---|---|---|---|---|
| token 量 | **找不到**（招股書摘錄與 sec-api 摘要都沒有） | — | — | — |
| 各模型或各等級的營收占比 | **找不到** | — | — | — |
| 用量計價對訂閱 | 3,796／789（83%／17%） | 2025 | S-1 Note 2（R，逐字） | Verified |
| 同上 | 13,064／3,222（80%／20%） | 2026 上半年 | 同上 | Verified |
| 同上 | 26.3B／6.9B（79%／21%） | 前九月 | sec-api.io 摘要（F1） | Verified（二手） |
| 衝突說法 | The New Stack 寫「token usage 占上半年 50%」，與 80% 不符，不採用 | — | F1 | — |
| 雲端市集通路占營收 | 約 48% | 2025 前九月、2026 上半年 | SRC_ANT_462（R） | Verified |
| 同上 | 44% | 2026 前九月 | sec-api（F1） | Verified（二手） |
| Bedrock、Vertex 個別占比 | **找不到** | — | — | — |
| Bedrock 上使用 Claude 的客戶數 | 約 10 萬家 | 2026-04 | Anthropic 新聞稿（R） | Interested-party |
| 年營收 ≥ $100K 的客戶 | 950 → 11,900，合計 $26.1B，占近 12 月營收 74%；其餘約 4,000 萬客戶占 26% | 2025-09 → 2026-09 | 招股書（R）；占比經 sec-api（F1） | Verified |
| 客戶集中度 | 前五大約占前九月營收 25%；Customer C 占上半年 11% | — | R | Verified |
| 違反使用政策客戶的營收 | 約 5%–7% | 2026 前九月 | S-1（R，逐字） | Verified |
| Run-rate 營收 | 約 $81B（10-31）；約 $71B（9-30，推算） | 2026 | 初步招股書第 202 頁（R） | Verified；後者 Derived |
| 付費與免費用戶數 | **找不到**正式揭露。只有第三方估計，例如 App 月活 4,500 萬–6,700 萬（Analogy） | — | — | — |

---

## 結論：哪些格子現在就能由下而上

**能做（實體證據，但多半只有 1 條獨立路徑）**
- Rainier 的 MW（Epoch 衛星）
- Google Cloud TPU 2026 年底下限（公司說 >1 GW，並可用 100 萬顆 × Ironwood 每顆功耗交叉）
- Colossus 1 的 340 MW
- Fluidstack 鏈、Volta、Nscale、Lambda、TeraWulf、Riot 各站的 MW 與時程（出租方申報）

**只能假設**

| 格子 | 缺什麼 |
|---|---|
| 舊雲（2025 年前的 TPU 與 NVIDIA） | 顆數與 MW 都缺 |
| Amazon「近 1 GW」 | 站點缺，也不知道是否與 Rainier 重疊 |
| SpaceX 超出 Colossus 1 的部分 | MW 缺 |
| Azure | 上線時程與 MW 缺 |
| Broadcom 3.5 GW 的爬坡 | 逐年 MW 缺 |
| AMD 2027 | 站點與 MW 缺（只知 Riot 96 MW） |
| Akamai、CoreWeave、Fluidstack 自有站 | 顆數與 MW 都缺 |
| 「未歸屬餘額」 | 完全沒有實體資訊 |
| 訓練與實驗的拆分 | 公司只揭露研發總數 |
| 內部使用量、閒置率 | 沒有數值 |

**補證方法（依 CP 值排序）**
1. **首選：讀 S-1/A No.3 與最終招股書（424B4）全文，搜 megawatt、gigawatt、internal usage、utilization。**
   - 成本：一次瀏覽器直讀，與先前讀 S-1 的做法相同。sec.gov 在本環境被擋，需在 Andy 的桌面瀏覽器做。
   - 證據強度：Verified，而且能補內部使用的原句。
   - 之後：2027 年 2–3 月的首份 10-K 是重判觸發點。
2. **次佳：Epoch AI 資料中心目錄逐站 IT MW 時序。**
   - 範圍：Rainier、Ridgeland、Canton、Colossus 1／2、Lake Mariner、Barber Lake、Abernathy、River Bend、TeraWulf Kentucky、Nexus。
   - 成本：低。證據強度：Analogy，但與公司說法彼此獨立。
3. **第三：對手方的季報與法說。**
   - SpaceX 10-K（Customer B 34.5%、出租容量）、Broadcom FY26Q4（12 月，Anthropic 機櫃出貨）、AMD Q4（MI450 部署）、TeraWulf／Cipher／Hut 8／Riot／Bitdeer 交付 MW。
   - 成本：中等。

**停損**：SpaceX、未歸屬餘額、Google 2027 三列決定總量方向，值得查。Volta、Akamai 量小，不值得補。

---

## 沒做到或無法核對的事

- sec.gov 被擋，沒有讀到 S-1/A No.2、No.3 和最終招股書原文。No.2 只有模型 SRC 的幾列；No.3 的內部使用句是二手轉述。
- Anthropic 官網和 Axios 兩頁等授權逾時，沒有讀到。所以「Colossus 2 GB200 由 Anthropic 租用」這個說法（只出現在 Wattonomics 的筆記）無法核對。
- 沒有逐列讀模型 Cost、Inputs 頁。合約價 $12B／GW／年（區間 8–20）引自 Compute 頁的敏感度列。
- Trainium2 每顆功耗沒有找到獨立來源，所以 Rainier 只用 MW，沒有用顆數 × 功耗交叉驗證。
- （此處一段涉及非公開文件，已移除，不進公開 repo）
- 所有 MW 中口徑寫「未明」的，我沒有做設施對 IT 的換算。

**本次參考的主要網頁**
- [FourWeekMBA：內部用量 250 倍](https://fourweekmba.com/ai-anthropic-filing-its-own-claude-use-grew-250x-jan-to-sep/)
- [sec-api.io S-1/A 分析](https://sec-api.io/insights/anthropic-ant-s-1-and-s-1-a-ipo-filings-analysis-q3-2026-revenue-17-0bn-and-895bn-compute-commitments)
- [Crypto Briefing：3.5 GW](https://cryptobriefing.com/anthropic-3-5-gw-compute-capacity-2026/)
- [roic.ai：3.5 GW 出處為 NYT](https://www.roic.ai/news/anthropic-targets-35gw-computing-capacity-by-end-2026-ipo-filing-reveals-895b-in-commitments-11-03-2026)
- [Let's Data Science：Gerstner 500 MW](https://letsdatascience.com/news/investor-gerstner-reportedly-says-anthropic-could-support-20-723a3e71)
- [IBTimes：SpaceX 與 Musk 10 GW](https://www.ibtimes.co.uk/musk-says-anthropic-may-seek-10-gigawatts-spacex-1834235)
- [Epoch：Colossus 1](https://epoch.ai/data/ai-data-centers/directory/colossus-1)
- [Google：Ironwood](https://blog.google/innovation-and-ai/infrastructure-and-cloud/google-cloud/ironwood-tpu-age-of-inference/)
- [Akamai 技術揭露](https://www.akamai.com/newsroom/press-release/2026/akamai-discloses-technical-details-on-ai-cluster-deal)
- [SiliconANGLE：CoreWeave](https://siliconangle.com/2026/04/10/coreweave-inks-multiyear-cloud-deal-anthropic/)
- [The New Stack](https://thenewstack.io/claude-codes-enterprise-20-to-1/?p=22841725)
