# company-models

個股收支與評價模型。三個研究專案共用本 repo；路徑歸屬與跨專案修改規則見 [`docs/OWNERSHIP.md`](docs/OWNERSHIP.md)。

## 本 repo 的三個專案

| 專案 | 頂層資料夾 | 說明 | 索引位置 |
|---|---|---|---|
| AI供應鏈 | 除 `software_ai/`、`physical_ai/` 以外的全部資料夾（各公司資料夾、`siliconomics/`、`wattonomics/`、`markets/`、`mag/`、`docs/` 等）；共用區 `tools/`、`markets/invest_map/`、`docs/plan/`、`.github/` 亦由本專案維護 | AI 算力投入與收入的可持續性、AI 硬體供應鏈各環節的個股模型與產業基準（Siliconomics、Wattonomics）、AI 算力地圖 | Drive `02-Projects/02-AI供應鏈/`；下方總表 |
| AI實體應用 | `physical_ai/`（目前只在分支 `physical-ai-v0.1`，尚未併入 main） | 實體 AI（機器人、自駕等）個股模型與實體 AI 地圖 | `physical_ai/README.md` |
| AI軟體應用 | `software_ai/` | AI 軟體應用個股模型與 AI 對軟體單位經濟 | `software_ai/`（各公司資料夾內的 `README.md`） |

- 一個 PR 只改自己專案的路徑；需要動到其他專案或共用區時，PR 標題以「[跨專案]」開頭並在說明寫明交流訊息或理由（`ownership-check` CI 會檢查）。
- 成品（`dist/` 內的 xlsx、html）與 Drive 閱讀資料夾的對照：`tools/drive_sync/manifest.csv`（說明見 `tools/drive_sync/README.md`）。

## AI供應鏈：個股模型總表

每家公司一個資料夾，各自完整可建置（CRWV 模板的副本＋該公司的 company.json 與資料）。

| 資料夾 | 公司 | 來源模板 | 狀態 |
|---|---|---|---|
| `nebius/` | Nebius（NBIS） | `YinchenChang/crwv-model` @ `01b13ad`（v4.5） | v0.6.1（成品：`nebius/dist/20261115_Nebius個股模型_v0.6.1.xlsx`、`20261115_Nebius個股模型_v0.6.1.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `coreweave/` | CoreWeave（CRWV） | `YinchenChang/crwv-model` @ `01b13ad`（v4.5；2026-10-07 起在此維護，改接 Tokenomics 中，見 `coreweave/docs/workorders/`） | v5.0.3（成品：`coreweave/dist/20261114_CoreWeave個股模型_v5.0.3.xlsx`、`20261114_CoreWeave個股模型_v5.0.3.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `openai/` | OpenAI（未上市） | `YinchenChang/openai-model` @ `13c16f0`（v0.6-P1；原 repo 停用，歷史留在原處） | v0.6.5（成品：`openai/dist/20261115_OpenAI收支模型_v0_6_5.xlsx`、`20261115_OpenAI個股模型_v0_6_5.html`、`20261115_OpenAI收支模型_v0_6_5.html`；未上市，模型無 Val 頁、無目標價與評等） |
| `oracle/` | Oracle（ORCL） | `nebius/` @ `642d144`（CRWV v4.5＋Nebius v0.1b）；v0.4 起命題＋官方分部 | v0.5.2（成品：`oracle/dist/20261115_Oracle個股模型_v0.5.2.xlsx`、`20261115_Oracle個股模型_v0.5.2.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `minimax/` | MiniMax（00100.HK） | 比照 `openai/` 結構（MW 主軸、P×Q 回本比值、TK v19.0 官方快照）；獨立的 Python→Excel 產生器 | v0.2.3（成品：`minimax/dist/20261115_MiniMax收支模型_v0_2_3.xlsx`、`20261115_MiniMax個股模型_v0_2_3.html`、`20261115_MiniMax收支模型_v0_2_3.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `zhipu/` | 智譜（智譜華章，02513.HK） | `openai/` v0.6（`claude/openai-s6-release` @ `e91df57`）的架構；骨架經 Anthropic A0 | v0.1.6（成品：`zhipu/dist/20261115_智譜個股模型_v0_1_6.xlsx`、`20261115_智譜個股模型_v0_1_6.html`、`20261115_智譜收支模型_v0_1_6.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `anthropic/` | Anthropic（未上市） | `openai/`（v0.6，`claude/openai-s6-release` @ `e91df57`）的架構與工具鏈 | v0.2.2（成品：`anthropic/dist/20261114_Anthropic收支模型_v0_2_2.xlsx`、`20261114_Anthropic個股模型_v0_2_2.html`、`20261114_Anthropic收支模型_v0_2_2.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `whitefiber/` | WhiteFiber（WYFI） | `oracle/` @ `e4540c3`（Oracle v0.2 分支） | v0.4.7（成品：`whitefiber/dist/20261222_WhiteFiber個股模型_v0.4.7.xlsx`、`20261222_WhiteFiber個股模型_v0.4.7.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `amazon/` | Amazon（AMZN） | 個股模型（命題＋官方分部 → 損益表；獨立 Python→Excel 產生器 `amazon/build_amazon.py`；v0.2.2 舊引擎在 `amazon/legacy_v0.2/`） | v0.3.7（成品：`amazon/dist/20261115_Amazon個股模型_v0.3.7.xlsx`、`20261115_Amazon個股模型_v0.3.7.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `alphabet/` | Alphabet（GOOGL） | 個股模型（命題＋官方分部 → 損益表；獨立 Python→Excel 產生器 `alphabet/build_alphabet.py`；v0.2.2 舊引擎在 `alphabet/legacy_v0.2/`） | v0.3.9（成品：`alphabet/dist/20261114_Alphabet個股模型_v0.3.9.xlsx`、`20261114_Alphabet個股模型_v0.3.9.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `microsoft/` | Microsoft（MSFT） | v0.3 起：命題＋官方營收分部架構的獨立 Python→Excel 產生器（`microsoft/build_microsoft.py`；舊 MAG 共用引擎在 `microsoft/legacy_v0.2/`） | v0.3.8（成品：`microsoft/dist/20261115_Microsoft個股模型_v0.3.8.xlsx`、`20261115_Microsoft個股模型_v0.3.8.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `siliconomics/` | **AI 半導體產業基準庫 Siliconomics**（比照 Tokenomics）：行業變數唯一值（加速器顆數、HBM、記憶體價格路徑；其餘子產業分段併入）、Tokenomics 鏡像、跨模型衝突登錄；下游經 `siliconomics/data/` 快照取數（`markets/memory/market.py` 已改讀）；見 `siliconomics/README.md` | 新建（AI 半導體 Project） | v0.19（`siliconomics/model/CURRENT`＝`20261114_Siliconomics_v0.19.xlsx`；下游快照 `siliconomics/data/siliconomics_snapshot_v0.19.json`） |
| `markets/` | 市場層（AI 半導體）：每 GW 晶片內容橋接表等，見 `markets/README.md` | 新建（AI 半導體 Project） | chip_bridge v0.2.3、network v0.2.3、equipment v0.1.3、overview v0.6、invest_map（AI 算力地圖，2026-11-16 前稱 AI 投資地圖）v0.6.50（成品 `markets/invest_map/dist/20261116_AI算力地圖_資料_v0.6.50.xlsx`、`index.html`） |
| `skhynix/` | SK 海力士（000660.KS） | 記憶體樣板 `tools/memory_model`（AI 半導體 Project） | v0.7.7（成品：`skhynix/dist/20261114_SK海力士個股模型_v0.7.7.xlsx`、`20261114_SK海力士個股模型_v0.7.7.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `micron/` | 美光（MU） | 記憶體樣板（複製測試） | v0.5.5（成品：`micron/dist/20261115_美光個股模型_v0.5.5.xlsx`、`20261115_美光個股模型_v0.5.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `samsung/` | 三星電子（005930.KS） | 記憶體樣板（集團公司：只建模記憶體，其餘事業為輸入） | v0.5.5（成品：`samsung/dist/20261115_三星電子個股模型_v0.5.5.xlsx`、`20261115_三星電子個股模型_v0.5.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `tsmc/` | 台積電（2330.TW） | 獨立產生器（CoWoS 供需上限＋損益估值；AI 半導體 Project） | v0.5.5（成品：`tsmc/dist/20261115_台積電個股模型_v0.5.5.xlsx`、`20261115_台積電個股模型_v0.5.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `markets/equipment/` | 半導體設備市場模型：記憶體、代工邏輯資本支出 → 設備需求；三情境、對帳、瓶頸表 | 新建（AI 半導體 Project 步驟 5） | v0.1.3（成品：`markets/equipment/dist/20261023_半導體設備市場模型_v0.1.3.xlsx`；台積電設備占比查證，數值不變） |
| `advantest/` | Advantest（6857.T）：SoC／記憶體測試機收支與 P/E 估值；三情境、對帳、敏感度；見 `advantest/README.md` | 獨立產生器（比照 `tsmc/`；AI 半導體 Project 步驟 5 第一家公司） | v0.7.5（成品：`advantest/dist/20261115_Advantest個股模型_v0.7.5.xlsx`、`20261115_Advantest個股模型_v0.7.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `disco/` | Disco（6146.T）：研削／切割裝置與消耗品收支、P/E 估值；HBM 工序與 CoWoS 片數驅動、三情境、混合鍵合開關、對帳、敏感度；見 `disco/README.md` | 獨立產生器（比照 `advantest/`；AI 半導體 Project 步驟 5 第二家公司） | v0.3.5（成品：`disco/dist/20261115_Disco模型_v0.3.5.xlsx`、`20261115_Disco模型_v0.3.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `nvidia/` | NVIDIA（NVDA）：運算顆數 × 每顆售價＋網通附掛的收支與 P/E 估值；三情境、FY2027 錨點、對帳、敏感度、金額份額可重用函式；見 `nvidia/README.md` | 獨立產生器（比照 `advantest/`；AI 半導體 Project 運算層第一個樣板，之後 AVGO、AMD 複製） | v0.3.10（成品：`nvidia/dist/20261114_NVIDIA個股模型_v0.3.10.xlsx`、`20261114_NVIDIA個股模型_v0.3.10.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `arista/` | Arista Networks（ANET）：AI 後端乙太網路交換器市場 × Arista 份額＋非 AI 的收支與 P/E 估值；三情境、FY2026 錨點、對帳、敏感度；Arista 份額為本專案權威；見 `arista/README.md` | 獨立產生器（比照 `nvidia/`、`avgo/`；AI 半導體 Project 網通系統端樣板） | v0.5.5（成品：`arista/dist/20261115_Arista個股模型_v0.5.5.xlsx`、`20261115_Arista個股模型_v0.5.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `delta/` | 台達電（2308）：部署 GW ×（AI 電源每 kW 內容 × 台達電份額＋液冷每 GW 營收）＋非 AI 的收支與 P/E 估值；三情境、FY2026 錨點、對帳、敏感度；AI 電源內容、份額、液冷每 GW 為本專案權威；見 `delta/README.md` | 獨立產生器（比照 `arista/`；AI 半導體 Project 電源與散熱樣板） | v0.5.7（成品：`delta/dist/20261114_台達電個股模型_v0.5.7.xlsx`、`20261114_台達電個股模型_v0.5.7.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `quanta/` | 廣達（2382）：部署 GW × 每 GW ODM 整櫃價值 × 廣達有效份額 ×（1 − 客供比例）＋非 AI 的收支與 P/E 估值；三情境、FY2026 錨點、對帳、敏感度；組裝市場、份額、ODM 每櫃價格、客供比例為本專案權威；見 `quanta/README.md` | 獨立產生器（比照 `delta/`；AI 半導體 Project 伺服器組裝樣板） | v0.4.8（成品：`quanta/dist/20261114_廣達個股模型_v0.4.8.xlsx`、`20261114_廣達個股模型_v0.4.8.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `innolight/` | 中際旭創（300308.SZ）：AI 可插拔光模組市場 × 中際旭創份額 × 單價係數＋CPO 光學 × CPO 份額＋其他營收的收支與 P/E 估值；三情境、FY2026 錨點（1H26 實績＋2H26 假設）、市場隱含 FY2028 EPS、對帳、敏感度；光模組份額為本專案權威；見 `innolight/README.md` | 獨立產生器（比照 `arista/`；AI 半導體 Project 網通次產業內複製——光模組） | v0.4.5（成品：`innolight/dist/20261115_中際旭創個股模型_v0.4.5.xlsx`、`20261115_中際旭創個股模型_v0.4.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `markets/overview/` | AI 半導體總覽儀表板 | 彙整橋接表、記憶體、網通、台積電模型；估值規則；記憶體三家 P/E 對照、美光買回加回 P/B；設備分頁（設備市場、Advantest、Disco；設備股共用循環位置規則） | v0.6 |
| `ajinomoto/` | 味之素（2802.T）：ABF 增層膜（ファンクショナルマテリアルズ）＝加速器顆數 × 載板面積層數 × 份額 × 可出貨量上限 × 價格，其他事業以成長率推的收支與 P/E 估值；三情境、FY2026 錨點、DCF＋Comparable（食品同業）加權目標價、SOTP 與現價隱含 ABF 價值、對帳、敏感度；見 `ajinomoto/README.md` | 獨立產生器（比照 `ibiden/`、`dell/`；AI 半導體 Project 載板與 PCB 次產業的材料端） | v0.3.5（成品：`ajinomoto/dist/20261115_味之素個股模型_v0.3.5.xlsx`、`20261115_味之素個股模型_v0.3.5.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `kinsus/` | 景碩（3189.TW）：ABF 載板＝MIN（需求, 產能），需求含 NVIDIA CPU（Grace／Vera）載板、GPU 與 ASIC 加速器載板（與 Ibiden、欣興、南電同口徑）、其他 AI 與非 AI ABF；BT 與其他載板以情境年增推，晶碩（隱形眼鏡）扣非控制權益；三情境、FY2026 錨點、DCF（淨利＋折舊－資本支出）＋Comparable 加權目標價、對帳、敏感度；見 `kinsus/README.md` | 獨立產生器（比照 `nanya_pcb/`、`unimicron/`；AI 半導體 Project 載板與 PCB 次產業） | v0.4.4（成品：`kinsus/dist/20261115_景碩個股模型_v0.4.4.xlsx`、`20261115_景碩個股模型_v0.4.4.html`；目標價與評等見成品 Val 頁，本表不列數字） |
| `cbrs/` | Cerebras Systems（CBRS）：推論雲端（平均計費 MW × 每 MW 年營收）＋系統銷售的收支與估值；三情境、FY2026 錨點（指引）、標準版 DCF＋Comparable（同業前瞻 P/S）加權目標價、RPO 與 Tokenomics 對帳、敏感度；見 `cbrs/README.md` | 獨立產生器（比照 `nvidia/` v0.3.4；AI 半導體 Project 運算層） | v0.1.3（成品：`cbrs/dist/20261115_Cerebras個股模型_v0.1.3.xlsx`、`20261115_Cerebras個股模型_v0.1.3.html`；目標價與評等見成品 Val 頁，本表不列數字） |

規則：
- 事實來源與分層：算力相關的產業與物理層資料取自 Tokenomics（`YinchenChang/Tokenomics` 的 Interface／L1／SRC，X8）；公司專屬資料放各公司的 `company.json` 與 `data/`。
- 範圍：做到 CRWV 目前水準（v4.5）；CRWV 尚未完成的待辦（5a 精簡、5b 只讀檢視器、折舊修正、機率加權目標價、GPU 批次與續約價格衰退），各公司也先不做（Andy 2026-10-07）。
- 流程：chat 端（Claude）寫工作單（`<公司>/docs/workorders/`）→ 建置代理執行 → chat 端審查並合併；成品（HTML、Excel）由 chat 端放到 Andy 的 Google Drive 對應資料夾。
- 各公司資料夾內的 `CLAUDE.md` 沿用各自來源模板的工作守則；與本 README 衝突時，以本 README 的流程與範圍為準。
- **高不確定性預估工作原則（Andy 2026-11-19；工作方式卡 v1.12 第 9 節，適用所有專案與所有被指派的工作）：** 題目屬於高不確定性預估（未發生、關鍵輸入未揭露、來源差距大或互相引用）時，依 [`docs/plan/高不確定性預估工作原則.md`](docs/plan/高不確定性預估工作原則.md) 執行：證據到哪裡判斷到哪裡，追求真理也要追求 CP 值。派代理的工作單須寫明適用並附此路徑。
- **代理模型分工（Andy 2026-11-14；工作方式卡 v1.11 第 6 節，適用所有 repo）：** 網路查證、工作單已寫清楚的建置，派代理時指定 Sonnet；獨立核對與需要判斷的工作（證據等級、判斷題、規則解讀）用 Opus；執行中的代理不中途更換。
- CI：各公司一個 workflow，只在該資料夾有變動時執行（`.github/workflows/<公司>-*.yml`）。2026-12-16 起只在 PR 與 main 的 push 執行，分支上的 push 不觸發（要在分支上看檢查結果就開 PR，可用草稿）；同一個 PR 推新提交會取消舊提交還在跑的那一輪。
- 成品的 Drive 位置：`02-AI供應鏈/個股模型/<類別>/`（雲端大廠、模型商、算力平台、硬體供應鏈；扁平排列、不開公司資料夾；Andy 2026-11-17），對照表 `tools/drive_sync/manifest.csv`。

## 資料、計算與成品（2026-12-12 起；規則檔《範圍_AI供應鏈》第 28 條）
- **輸入**：各模型建置程式裡寫成常數的輸入列由 `<模型>/data/inputs/in.csv` 擁有（約 180 個模型；Siliconomics、Wattonomics、AI 算力地圖各有自己的輸入表）。建置時經 `tools/textdb/textdb_inputs.py` 讀回；由上游資料或程式算出的列不進輸入表（`program_fields` 欄逐列註明）。改輸入：改 CSV，不改建置程式裡的常數（兩邊不同時以 CSV 為準並印出提醒）。
- **計算**：公式由 `tools/textdb/engine.py` 計算（對齊 LibreOffice 的計算語意）；建置流程裡的 `soffice` 呼叫由替身 `tools/textdb/bin/soffice` 接手（把 `tools/textdb/bin` 放在 PATH 最前面）。GitHub Actions 的建置、每週換價、軟體 AI 換價、MiniMax 建置都已不裝 LibreOffice；只有 openai、anthropic、zhipu 三個 parity 工作流程仍裝（另一條工作線）。
- **成品**：`dist/` 的 xlsx 與 HTML 是產出，不是事實來源；不要在 xlsx 上手改。
- **核對**：`python3 tools/textdb/engine_all.py`（全部現行成品逐格重算比對）、`python3 tools/textdb/recalc_all.py <暫存夾>`（整本重算後與成品比對）、`python3 tools/weekly_px/check_sens_flat.py`（敏感度快照不得大面積等於基準）。詳見 `tools/textdb/README.md`。
- 各模型 README 裡「LibreOffice 重算」的寫法沿用舊名，實際執行的是上述替身。

## 共用工具：五張 Nomics 閱讀頁（`tools/nomics_pages/`）
- Tokenomics、Wattonomics、Siliconomics、Adoptonomics、Robonomics 在網站上的首頁（各資料夾的 `index.html`）由 `tools/nomics_pages/` 從底層資料產生；成品與數字登錄清單在 `tools/nomics_pages/site/`、`tools/nomics_pages/ledger/`。核對 `python3 tools/nomics_pages/check.py`（CI `nomics-pages-check`）；發布 `bash tools/nomics_pages/publish_nomics_pages.sh [--push]`。規格、更新做法與已退場的舊程式清單見 `tools/nomics_pages/README.md`。

## 共用工具：公司模型 HTML 展示層（`tools/company_html/`）
- HTML 讀程式計算後的成品 xlsx；`<公司>/html.json` ＋ 共用產生器 → `<公司>/dist/<日期>_<公司>模型_v<版本>.html`（單頁自含、每個數字標註來源儲存格）。檢核（重現性、抽數、無手寫數字）在 `ai-semis-build` CI。說明見 `tools/company_html/README.md`。目前：Advantest、Disco、SK 海力士、美光、三星、台積電、NVIDIA、Arista、台達電、廣達、中際旭創、Cerebras 等。風格比照 AI 半導體價值鏈儀表板：白底、青綠主色，不做深色模式。

## 共用工具：Tokenomics 取數（`tools/tokenomics/import_tokenomics.py`）
- **用途**：把 Tokenomics 的 Interface（`IF_`、四層瀑布 `IFW_`、用途欄 `IFC_`）、L1（`L1_`）與來源（`SRC_`，限 Active）具名範圍讀成版本固定的快照 JSON（記錄檔名、`model/CURRENT`、commit、擷取日；每個值記名稱、世代、成本情境、單位、工作表!儲存格），供各公司 `company.json` → `tokenomics.snapshotFile` 引用。公司模型只讀快照，不直接讀 Tokenomics。
- **產生快照**：`python3 tools/tokenomics/import_tokenomics.py --tokenomics <Tokenomics 唯讀 clone> --names <公司>/data/tokenomics_names.txt --out <公司>/data/tokenomics_snapshot_v<版本>.json`
  （唯讀 clone：`GIT_LFS_SKIP_SMUDGE=1 git clone --depth 1 https://github.com/YinchenChang/tokenomics <路徑>`；讀 `model/CURRENT` 指向的 xlsx。）
- **重現檢查**：`python3 tools/tokenomics/import_tokenomics.py --check <快照.json> [--tokenomics <clone>]`：重新讀取快照記錄的同一個 xlsx，任何值差異（相對誤差 > 1e-9）即失敗；找不到 clone 時警告並略過（`TOKENOMICS_DIR` 環境變數可指定路徑）。
- **名稱規則**（Tokenomics 下游資料契約第 2 條第 1 項）：只接受 `IF_`（不含 `IF_Hdr*`）、`IFW_`、`IFC_`、`L1_`、`SRC_`，其他名稱報錯；`IFW_` 須四層（`_100`／`_Util`／`_Prod`／`_Life`）一起取（契約第 2 條第 2 項）；`IFC_Use` 等用途欄存成 {列上的 IF_／IFW_ 名稱: 值}，標「上限，不得作預測」者不得當收入預測；`SRC_` 只取狀態 Active 的紀錄，另存同列的低／高、口徑、日期、出處、來源等級；不得引用 Inputs、DC_Cost 等內部頁。名稱清單一行一個，行尾 `optional`（或 `--optional`）＝Tokenomics 尚未提供時記為 `{"missing": true}` 並警告。世代 × 成本情境範圍依 `IF_HdrGen`、`IF_HdrCost` 拆成 `{世代: {低成本, 基準, 高成本}}`；模型主值一律取「基準」，低／高只作敏感度。Tokenomics 的「每 GW」＝IT 關鍵電力；公司 MW 口徑不同時在公司端換算。
- 快取值缺漏時自動以 LibreOffice headless 重算暫存副本再讀（`--force-recalc` 可強制；v5.24 實測重算值＝快取值）。
