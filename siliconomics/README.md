# Siliconomics — AI 半導體產業基準庫

AI 半導體 Project 的「唯一事實」Excel：加速器顆數、記憶體與 HBM、網通、CoWoS、載板、伺服器組裝、電源散熱、設備等**行業變數只有一個值**，各公司模型與市場層只讀這裡。規格比照 `YinchenChang/Tokenomics`；與 Tokenomics 相關的數據一律讀 Tokenomics、不自行重估。

| 項目 | 內容 |
|---|---|
| 現行版本 | 見 `model/CURRENT`（v0.22，2026-11-19；會改值：讀回 Wattonomics v0.3.8 的換算值，2028、2029 年基準依連續法由 35.05／35.42 變 36.19／36.47；v0.21：2027 NVIDIA 顆數改自建估計、2028 連續法、每 GW NVIDIA 內容改認列口徑；Wattonomics v0.3.8、Tokenomics v22.0、規則 v1.5.3） |
| 伺服器 CPU 出貨顆數（v0.22 r1，2026-12-16） | In 頁 M33、`SIF_scpu_gp／ai／tot_<年>`（2025–2027；DIGITIMES，二手）。只是登錄，沒有任何基準或個股計算讀取；原地修補、未升版（決策 S60） |
| **2027 年基準註記** | **2027 年 NVIDIA 顆數為自建估計（區間 400–839 萬封裝），2027 年 2 月重估**（Andy 2026-11-18；決策 S56；`SIF_RecoNote_2027`） |
| 下游快照 | `data/CURRENT_SNAPSHOT` 指向的 `data/siliconomics_snapshot_v*.json`（由 `tools/export_snapshot.py` 產生） |
| Tokenomics 快照 | `data/tokenomics_snapshot_v22.0.json`（v0.20 起；名稱清單 `data/tokenomics_names.txt`；下游 chip_bridge 仍讀 `v21.7`，見 Checks K3） |
| 協調狀態檔 | `data/baseline_status.json`（`tools/export_baseline_status.py`；逐年狀態的唯一權威，規則 v1.4.3 C3；2026-11-18 起含 `method`、`generated`、`source_sha256`、`wattonomics_source_sha256`、`bridge`〔協調橋接檔名與雜湊〕與逐年 `timing_cum`／`timing_cum_ratio`） |
| Recon 快照 | `data/CURRENT_RECON` 指向的 `data/recon_snapshot_v*.json`（`tools/recon.py`；每市場 kind／status／殘差列，見檔頭） |
| 規劃書 | `docs/plan/Siliconomics_規劃書.md` |
| 下游契約 | `docs/Siliconomics_downstream_contract.md` |
| 變更紀錄 | `CHANGELOG.md` |

## 建置（每個 Excel 新版本）

```bash
# 0) 有輸入變更時直接改輸入表 siliconomics/data/inputs/in.csv（2026-12-12 起輸入由 CSV 擁有；規則檔《範圍_AI供應鏈》第 28 條）。
#    一個輸入一列：name（鍵）、value（基準）、unit、tag、low、high、source、date、note_zh（項目名稱）、source2。新增輸入列仍放 builder/seed/rows_added_v*.json（列的位置與標籤），值寫在 CSV。
#    舊工具 tools/apply_inputs.py（把變更寫進 Excel）已停用：builder 不再讀回 Excel 的 In 頁。
# 1) 產生（--base 只用來沿用檔名的版本與日期；In 頁輸入一律讀輸入表）
python3 siliconomics/builder/build.py --out build/raw/<YYYYMMDD>_Siliconomics_vX.Y.xlsx
# 2) LibreOffice headless 重算存檔（錯誤格須為 0、Checks 的 SGOV_Errors 須為 0）
soffice --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir siliconomics/model build/raw/<檔名>.xlsx
# 3) 匯出快照並指向它
python3 siliconomics/tools/export_snapshot.py siliconomics/model/<檔名>.xlsx siliconomics/data/siliconomics_snapshot_vX.Y.json
echo siliconomics_snapshot_vX.Y.json > siliconomics/data/CURRENT_SNAPSHOT
#    快照記錄的 source.sha256 必須等於 model/ 內該檔的實際 SHA-256：匯出須是「定稿後的最後一步」——之後任何 LibreOffice 重算存檔（含 cascade 的 K1 自舉重建）都會改變檔案位元組，
#    須重跑本步驟（值不變時只有 sha256 一格不同）。`export_snapshot.py --check` 與 `tools/baseline_coordination/check.py` 第 [13] 項（CI）會擋住不一致（v0.20 曾發生：快照記 cf29d2bb…，檔案 ad8dfaaf…，原因＝快照匯出後 cascade 又重存活頁簿）
# 4) 對帳（v0.11 起每次升版都跑）：R4 橋接 → Recon 快照 → 以快照重建本版（Recon 頁）
python3 siliconomics/tools/r4_bridge.py build/r4_raw.xlsx && soffice --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir build build/r4_raw.xlsx
cp build/r4_raw.xlsx siliconomics/docs/reports/r4_bridge/<YYYYMMDD>_R4對帳橋接_Siliconomics側_r<N>.xlsx
python3 siliconomics/tools/recon.py siliconomics/docs/reports/r4_bridge/<該檔> siliconomics/data/recon_snapshot_vX.Y.json   # 第三參數預設 model/CURRENT（讀 Recon D1、Coord 狀態）
echo recon_snapshot_vX.Y.json > siliconomics/data/CURRENT_RECON   # 之後回到步驟 1 以 --base 重建一次
# 5) 狀態檔與協調檢查（v0.19 起）：python3 siliconomics/tools/export_baseline_status.py && python3 tools/baseline_coordination/check.py（須 0 項不符）
# 6) 下游全部重建（CI ai-semis-build；本機 tools/cascade.sh，並行時設 LO_PROFILE）：數值變動須全部落在本版預期範圍內。
#    K1（本庫 HBM 市場 vs SK 海力士成品）須先以暫用快照重建 SK 海力士再重建本庫（K1 自舉）
```

**顆數單位（v0.20 r1 加註）：** In 頁 M2 顆數（`u_<平台>_<年>`）、Units 頁、Interface 的 `SIF_u_*`、`SIF_UnitsPlat_*`、`SIF_Units_Total` 一律是**封裝（package）數，非晶粒數**（依據 `docs/reports/20261118_三層對帳/unit-basis/20261118_顆數來源口徑查核.md`：兩層顆數都是封裝數；Tokenomics `IF_GPUsPerGW` 為每 GW 封裝數）。引用 NVIDIA 2025 年「Blackwell 顆數」（GTC 2025、GTC DC，晶粒口徑）等外部數字前須先換算。In 頁顆數列的單位欄仍寫「百萬顆」（記憶體模型逐字重播 M2 節，改單位欄會改動下游），口徑寫在 In 頁 K 欄。

**只顯示的列（v0.20 r1；規則 v1.5 草案，待 Andy 逐條核可）：** Coord 頁 D 節「觀測數列」（中間估計 (i)(ii)(iii) 與顯示區間、衰減寫法 λ＝0／0.5／1；標「權重未校準」）、Recon 頁 G 節「季節權重讀數」（C0 第 11 點第三讀數；權重＝NVIDIA 資料中心營收 FY2024／FY2025／FY2026 上半年占比 30.7%／42.4%／41.4%，低＝最小、基準＝中位數、高＝最大）與其輸入 In 頁 M31。**不輸出 Interface 名稱、不進基準鏈與 `crd_k`、不進 Recon E 節彙總與 Coord `c0f`／`c0_fail`、不進任何個股計算**；`builder/build.py` 的 `_display_only_guard` 在建置時掃描全活頁簿公式與名稱，任何引用即中止。狀態檔逐年 `observations`（`display_only: true`）只供顯示。核對工具：`tools/seasonal_h1_reading.py`（重算季節讀數並與活頁簿逐格核對）。

對帳狀態（Recon 頁）：|比值 − 1| ≤ 容差＝一致；超出且有已寄出的 `交流/` 證據送件（登錄在 `builder/seed/recon_evidence_v*.json`）＝時差；其餘＝待診斷（Checks K9）。只加總覆蓋個股的**基準情境**（工作方式 v1.7）。
v0.20 起（規則 v1.4.3）：B 節（R4）狀態讀 Coord 頁、不自判；D 節由下往上市場（D1 GPU／ASIC 晶片金額）＝已建模個股加總＋殘差＝市場值，公司實績以主讀數（已公布期間累計 ÷ 層級同期間）與第二讀數（最近一季年化）判定，兩者同號超出 ±15% 才不一致、一內一外為時差邊界；F 節 NVIDIA 資料中心營收主讀數＝純實績，含指引的比值只列參考。甲年任一實績對帳點不過 → Coord 標「有條件一致」（`SIF_RecoC0Fail_<年>`）。

## 欄位語義（`SIF_DeployGW_*`；三層對帳工作單 A7，2026-11-18）

Interface E 節有五組部署 GW 欄位。**每一組只有一種語義**；寫新程式、新個股模型時只能照下表用，不得用「名稱聽起來像」來猜。

| 名稱 | 語義（唯一） | 2029 現值（GW） | 誰可以讀、怎麼用 |
|---|---|---|---|
| `SIF_DeployGW_Base`（向量，欄 E–H＝2026–2029） | **依規則的基準**（規則 v1.4.3 C3：甲／乙／丙／待定／連續法決定）。成本等值、出貨年 | 42.680（v0.21：35.420；v0.22：36.466） | 硬體個股**計算基準的唯一來源**；個股不裁決 |
| `SIF_DeployGW_Supply_<年>` | 供給側讀數＝原始顆數部署 GW（不乘任何係數；情境 A） | 60.139 | 只並列顯示與對照（個股 Coord 頁、對帳）；**不得進基準計算** |
| `SIF_DeployGW_Demand_<年>` | 需求側讀數＝Wattonomics 換算值（平滑法 x2，由 `tools/baseline_bridge.py` 重算） | 28.482 | 只用於 Coord 頁判定與狀態檔；個股**不得讀** |
| `SIF_DeployGW_Alt_<年>`／`SIF_DeployGW_AltRatio_<年>` | 另一側讀數（未被採為基準的那一條）及其 ÷ 基準 | 28.482／0.667 | 只用於對帳中年份的並列顯示與**兩讀數目標價（情境）**；不得取代基準 |
| `SIF_DeployGW_LegacyS33_<年>`（v0.20 r1 新增；Interface E2 節） | **舊取法**＝原始顆數 × 情境 B 顆數係數（舊 S33 係數；v0.18 基準）。**不是基準**；Coord 頁 A 節 `cur` 列「舊取法（原始 × 情境 B 顆數係數；非基準）」 | 51.118 | 只供「改前現行值」對照與中間估計 (ii)；**任何程式不得拿它算基準** |
| ~~`SIF_DeployGW_Current_<年>`~~ | **v0.21 已刪除**（決策 S58）；原為 `SIF_DeployGW_LegacyS33_<年>` 的相容別名 | — | 讀取端 `nvidia/coord_post.py`、`export_baseline_status.py` 已改讀 `LegacyS33` |

**誰在讀（2026-11-18 全 repo 盤點；逐支用途見 `docs/reports/20261118_三層對帳_s-gov_A1A4A7A8.md` 第 2 節）：**

- `Current`：`nvidia/coord_post.py`（Coord 頁「改前現行值」對照欄；另有一條「讀不到 Base 就退回讀 Current」的路徑，已另開 PR 改成報錯）、`siliconomics/tools/export_baseline_status.py`（狀態檔 `legacy_s33`／`current_s33`，無下游讀取者）。
- `Demand`：`nvidia/coord_post.py`（註解與摘錄清單）、`export_baseline_status.py`（狀態檔 `converted`）。
- `Supply`：`foxconn`、`quanta`、`wistron`、`wiwynn` 的 `*_post.py`（Coord 頁「情境 A 供給側讀數」並列列）、`nvidia/coord_post.py`（並列與一致性核對）、`supply_evidence_ratio.py`（分母核對）、`export_baseline_status.py`。
- `Alt`／`AltRatio`：約 60 支個股 `*_post.py`／`c13.py`（並列顯示與兩讀數目標價）、`siliconomics/reader.py`、`tools/coord/coord.py`。
- **以上沒有任何一支用 `Current`、`Supply`、`Demand`、`Alt` 計算基準。**

**v0.20 r1（2026-11-18）已套用：** Interface 新增 `SIF_DeployGW_LegacyS33_<年>`（放在 Interface 最後的 E2 節，不移動既有名稱列位），`Current` 標籤改為「相容別名，下一版刪除」；狀態檔 `legacy_s33` 改讀新名。採「原地修補 v0.20、不升版」（理由與驗證見 CHANGELOG「v0.20 r1」）。

**改名方案（選風險較低者）：「新增新名＋舊名保留一版作別名」，不直接改名。** 理由：(1) 直接改名＝刪除 Interface 名稱，依下游契約屬主版變動，且需同步所有讀取端；(2) 讀取端雖只有 2 支，但舊快照（v0.19／v0.19-trial／`nvidia/coord_inputs.json` 的 trial 摘錄）仍含舊名；(3) 新增名稱屬次版、不影響既有讀取者。
**為何本 PR 不改活頁簿：** 新增名稱必須升版（連帶 SIL.VERSION 文字改變）→ 約 65 個下游模型須整批重建（`tools/cascade.sh` 兩輪），超出本單範圍與只動 `siliconomics/`、`tools/baseline_coordination/` 的邊界。已驗證的 builder 修補與驗證結果寫在報告第 3 節，等下一個 Siliconomics 版本一併套用。本 PR 做的是：語義寫入 README／契約、狀態檔讀取端先支援新名（有 `LegacyS33` 就讀它）、`tools/baseline_coordination/check.py` 第 [14] 項在 CI 擋住誤用。

## 每 GW NVIDIA 內容的兩種口徑（v0.21；決策 S57）

- `SIF_NVContentGW_GB200／VR200_26／VR200／RU`：**NVIDIA 認列的資料中心營收**口徑（含 NVIDIA 自賣網通與軟體）＝In 頁 M28b 每封裝營收（`ppr_bw`、`ppr_rb`；rubin-price 報告）× Tokenomics 每 GW 封裝數；Rubin Ultra＝VR200 × Tokenomics 每 GW IT capex 結構比。用途：Recon F（R4 橋接 n2）、Recon D1、Wattonomics Compare F、NVIDIA 個股 Coord F3——都是拿來對 NVIDIA 公司資料中心營收。
- `SIF_NVContentGW_GB300／H100` 與 `SIF_nvr_*`：**機架內 NVIDIA 內容**（晶片內容橋接表；不含機架外 scale-out 網通）。GB300 依每封裝證據同法 20.94–26.79，現值 24.88 在區間內，不動。
- 改每 GW 內容只動對帳點，不動基準與換算值 x2。

## 原則（比照 Tokenomics CLAUDE.md）

- **事實來源（依規則檔《範圍_AI供應鏈》v1.5 第 28 條修訂，Andy 2026-12-12）：** 輸入以 `data/inputs/in.csv` 為準。計算在搬家驗收通過之前仍以活頁簿公式為準（`builder/` 只產生公式頁與格式，不得在程式內新增或省略計算機制）；搬家後改為算式表加程式計算，Excel 只是成品或檢視。
- **輸入由 CSV 擁有（2026-12-12 起）：** `data/inputs/in.csv`。要改值直接改 CSV，builder 重建時讀它；活頁簿 In 頁是由它產生的檢視，手改不會被讀回。核對：`python3 siliconomics/tools/inputs_csv.py check <活頁簿>`（CSV 與 In 頁逐鍵逐欄相同）。搬家驗收（v0.22）：由 CSV 建置並經 LibreOffice 重算後，與 `model/` 現行檔逐格相同（值差異 0、公式文字與舊建置路徑逐字相同）。現行 v0.22 活頁簿 In!A1 與 README 頁仍寫「由本活頁簿擁有」，下一次升版時改字（本次搬家不改任何儲存格）。計算仍由活頁簿公式執行，改成算式表加程式計算是下一步。`builder/seed/` 只用於 v0.1 首建與各版新增列的位置。
- 下游只讀 Interface 的 `SIF_` 名稱（經快照）；不得連結 In、Mkt 等內部頁。
- Tokenomics 權威的量（每 GW 顆數、機架數、機架價、功率、每 GW 資本支出、NonNV 比例、產業部署路徑）只在 `TK_In` 頁鏡像；Tokenomics 升版時重抽快照、重建，Checks K3 列出下游仍用舊版的格數。
- 本 repo 為公開 repo：不得放 Andy 的個人情境、先驗或校準紀錄。

## 網頁版（展示層）

- 線上版：https://yinchenchang.github.io/company-models/siliconomics/ （GitHub Pages，公司內可直接開啟；Andy 2026-10-30 要求，比照 AI 算力地圖〔原名 AI 投資地圖，Andy 2026-11-16 改稱〕）。
- 產生：`python3 siliconomics/tools/build_html.py <輸出.html>`（讀 `model/CURRENT`）；`markets/invest_map/publish_pages.sh` 發布時自動產生，不在 repo 另存 HTML。數字全部取自重算後的 xlsx，程式不做計算；每格 title 標註來源儲存格。
- Siliconomics 升版合併後，重跑 `publish_pages.sh` 即更新線上版。

## 趨勢帶（網頁開頭的 5 張趨勢圖＋5 張表）

**v2.0（2026-12-15，規格 `docs/plan/nomics趨勢圖規格.md` 最上方）：** 頁首改為導讀（≤150 字）→ 目錄 → 五張圖（S1–S5，沿用 v1.1）→ 五張表。趨勢活頁簿 `20261215_Siliconomics_Trend_v0.22-t3.xlsx` 起多三張表：`Trend_Tables`、`Trend_TableRows`（共用格式）與本層自有的 `Trend_TableCells`（表上每個數字格的來源式，寫法同 Trend 表的「來源」欄，另可用 －；`--verify` 逐格重算對回，算式格所在列須標 Derived）。

| 表 | 內容 | 來源 |
|---|---|---|
| 表1（A，拆解） | 各平台 2026–28 基準顆數、2027 每顆金額（＝金額 ÷ 顆數）、2027–28 晶片金額 | Units、Coord 第 38 列、Recon D1 節 |
| 表2（I，並列） | GPU／ASIC 晶片金額由誰拿走：NVIDIA、AMD、Broadcom、Marvell、聯發科、世芯、殘差，2026–29 與 2027 占比 | Recon 第 41–50 列 |
| 表3（P，瓶頸） | CoWoS、HBM 需求與供給及比值；ABF 需求、供給指數與缺口（本庫對外部） | Cap、ABF、In 頁 abf_gap_* |
| 表4（P，並列） | 每 GW 金額＝市場 ÷ 本庫基準部署 GW：IT 資本支出、晶片、HBM、ODM 組裝、電源、液冷、PCB、CCL | Deploy、Recon、Mkt、Rack、PGW |
| 表5（A，承重輸入與追蹤） | NVIDIA、Broadcom 最新一季實績對本庫季均；2027 NVIDIA 顆數、CoWoS 產能、HBM 供給成長與單價的區間；下一個資料點 | Recon、In、seed_actuals.csv |

導讀、表摘要裡的數字都由表格值格式化而來；方向性的句子（例如「低於」「都在供給內」）在 `build_trend.py` 有對應的檢查，條件不成立即停止，須改寫文字。舊的趨勢活頁簿保留在 `trend/`。


規格：`docs/plan/nomics趨勢圖規格.md` v1.1（共用畫圖、寫檔、檢查程式在 `tools/trend_charts/`）；同時適用 `docs/plan/高不確定性預估工作原則.md`：實績與本庫基準分開畫，找不到「這一期是實績」的依據就標基準。v1.1（2026-12-04）：易讀第一、重點是趨勢；一張圖一列、與頁面內容欄同寬；每張圖有最多三行的摘要，口徑與限制放「詳細說明與限制」（預設折疊）；價格類用月頻。

| 檔 | 用途 |
|---|---|
| `trend/build_trend.py` | 從現行基準活頁簿（`model/CURRENT`）、`trend/seed_actuals.csv` 與 `trend/data/*.csv` 產生趨勢活頁簿，並寫 `trend/CURRENT`；`--verify` 逐點對回來源儲存格或資料檔的列 |
| `trend/seed_actuals.csv` | 實績點與出處（每列必有 repo 內的來源檔、工作表、儲存格；值與該儲存格不符即中止）。現有 7 列：NVIDIA 資料中心營收 FY26 Q1～FY27 Q3，取自 NVIDIA 個股模型 Q 頁第 5 列 |
| `trend/data/` | 外部月資料與說明（`README.md` 寫來源、引用性質、取得日、限制；csv 每列有出處網址）。現有兩檔：韓國銀行積體電路出口物價月指數（官方統計）、TrendForce 月均固定交易價（媒體轉述的二手數字） |
| `trend/<日期>_Siliconomics_Trend_v<基準版號>-t<序號>.xlsx` | 趨勢活頁簿（`Trend_Charts` 每張圖一列、`Trend` 每一點一列）；不含公式、不是基準，基準版號不因它而變 |
| `trend/CURRENT` | 現行趨勢活頁簿檔名；`tools/build_html.py` 預設讀它 |

五張圖與畫法：

| 圖 | 內容 | 畫法 |
|---|---|---|
| S1（P） | 加速器顆數與 GPU／ASIC 組成 | GPU、ASIC 堆疊柱（標數字）＋本庫基準合計線（標數字）＋供給側原始顆數合計線（只標與基準不同的年份） |
| S2（P） | CoWoS、HBM 需求 ÷ 供給 | 兩條線，每點標數字 |
| S3（I） | 記憶體價格（月頻） | 同一個軸，單位「2025Q1＝1 的倍數」：韓國銀行積體電路出口物價月指數（實績、實線）、TrendForce DDR4 8Gb 與 NAND 128Gb MLC 月合約價（第三方參照，各自上色）＝當月原值 ÷ 2025 年 1–3 月平均；本庫 Path 頁季度價格路徑（基準、虛線，只標一般 DRAM 最高一季）。月序列各標最新一個月 |
| S4（A） | NVIDIA 季度資料中心營收對層級隱含全年值 ÷ 4 | 公司實績為柱（標數字）、層級隱含值為虛線（每個會計年度標一次） |
| S5（A） | 市場金額 | AI IT 資本支出與晶片金額為並排柱（左軸，每點標數字）；HBM 市場、晶圓前段設備為線（右軸，標 2026 與 2029 年） |

固定做法：

- 圖上每一點只來自基準活頁簿的儲存格、種子檔指向的 repo 內模型檔儲存格，或 `trend/data/` 資料檔的一列。「來源」欄是可重算的式子：`工作表!儲存格`、`工作表!儲存格 ÷ 4`（年度值平均分成四季）、`（儲存格＋…）× 儲存格`（平台顆數加總 × 基準係數）；後兩種標 Derived、備註寫算式。外部月資料寫成 `siliconomics/trend/data/<檔>.csv｜<序列鍵>｜<期間>｜÷2025Q1平均`。
- `build_trend.py` 不放手打數字：摘要、讀數與圖說裡的數值都由儲存格值或資料檔的值格式化而來（`trend_svg.fmt`，四位有效數字）。
- 摘要寫「這張圖看什麼、現在走勢如何、最重要的一個限制」，不放儲存格位址；上限 120 字（`build_trend.py` 與 `check_trend.py` [8] 都會擋），實際寫到 90 字以內，手機寬度（420px）才不會超過三行。
- 圖卡的「單位」可寫完整口徑（共用程式 v1.1 把軸單位靠圖的左右邊緣放，不會被裁）。
- S3 月頻（Andy 2026-12-04：頻率改為月；韓國銀行指數與 TrendForce 合約價兩條都畫）：三種單位（指數 2020＝100、美元、本庫路徑 2025Q1＝1）只有兩個軸，而且雙軸不能比水準，所以月序列一律換算成「2025 年 1–3 月平均＝1 的倍數」，與本庫 Path 頁季度路徑同軸。換算只有一步除法，標 Derived，各點備註寫算式、原值與原值的標記。韓國銀行指數含記憶體與系統晶片，不是純記憶體報價；TrendForce 是單一規格（DDR4 8Gb 是舊世代產品）、媒體轉述的二手數字；摘要與圖說都要寫明口徑不同。本庫季度路徑整條標基準（活頁簿沒有標示哪幾季是實績，而且指數是逐季連乘；日後 In 頁若加「實績截至」欄，再依該欄切分）。月資料放月底、季資料放季底；圖上月份寫成 YY-MM。缺月留空，不內插，不把季度值攤成月，不加移動平均。
- 兩個外部來源的授權都不完全乾淨（見 `trend/data/README.md`）：韓國銀行統計是否屬可自由利用的公共資料未能確認；TrendForce 是付費資料庫、只從媒體報導取得。圖說保留這段限制與逐筆出處位置。
- 由公式推得的輸出標 Derived，承重輸入的標記與低／高區間寫在各點備註。基準活頁簿只有輸入層的低／高（In 頁 D、F 欄），沒有輸出層的低／高值，所以除了直接等於輸入的點（S5 的 2025 年 HBM 市場）以外沒有色帶。
- S5 的 2025 年 HBM 市場是市場規模估計（Micron、Yole），標基準並畫 In 頁的低／高，不當實績；實績只收公司財報、官方統計等已公布的數字。
- 輸出層沒有低／高值時不在活頁簿外重算區間（規格第 3 節）：圖說寫明承重輸入是假設、未畫區間；讀數取自狀態未定的年份時，讀數說明標示該年狀態。
- 圖卡的「內頁錨點」寫工作表名（例如 `#Units`），`build_html.py` 轉成對應分頁。

更新流程：

```bash
# 基準升版（model/CURRENT 改指向新檔）時同一輪重產；NVIDIA 等公司公布新一季實績時，先在 seed_actuals.csv 加一列（指向已合併的模型檔儲存格）再重產
# 每月：韓國銀行公布前一月出口物價（月中）、TrendForce 公布當月固定交易價（月底）後，在 trend/data/ 的 csv 各加一列（附出處網址）再重產
python3 siliconomics/trend/build_trend.py --seq <序號>          # 檔名日期預設今天；序號與規格版次對齊（v1.0＝t1、v1.1＝t2），同一版次內重產覆寫同一檔
python3 tools/trend_charts/check_trend.py siliconomics/trend/<新檔>.xlsx   # 須 0 ERROR
python3 siliconomics/trend/build_trend.py --verify              # 逐點對回基準活頁簿、其他模型檔與 trend/data 月資料；須「不符 0」
python3 siliconomics/tools/build_html.py <輸出.html>            # 目視（寬 1400 與 420 各看一次）：一張圖一列、數字標記不重疊、軸與單位都在、摘要不超過三行、詳細說明預設折疊、深色模式可讀
```

舊的趨勢活頁簿從 repo 移除（git 歷史可查）。發布前由未參與製作的代理逐點核對圖上數字與來源（規格第 5 節）。

`tools/build_html.py` 的行為：預設讀 `trend/CURRENT`，檔不存在就不插入趨勢帶、不報錯；趨勢活頁簿有檢查 ERROR，或它記錄的基準活頁簿檔名不是本次建頁的 xlsx（基準已升版而趨勢活頁簿還沒重產），也不插入，並在 stderr 提示。`--trend <檔>` 指定趨勢活頁簿，`--no-trend` 不插入；不插入時輸出與加入趨勢帶之前逐位元組相同。
