# software_ai/ — AI 軟體應用

本資料夾由 AI 軟體應用 專案擁有（歸屬見 `docs/OWNERSHIP.md`）。公開 repo：不放任何個人情境，檔案內不寫人名（決策者寫「專案負責人」）。

| 位置 | 內容 |
|---|---|
| `unit_economics/` | AI 對軟體單位經濟（五原型：S 按席位、U 按用量、L 按人力、A 按廣告、P 按防護範圍） |
| `<公司>/` | 個股模型（`build_<公司>.py`、`data/` 研究包與 facts、`dist/` 現行 xlsx＋html；舊版在 `dist/_待刪除/`） |
| `data/relmult_hist/` | 歷史相對倍數庫（P/S、PSG）與同業現價 P/S |
| `adoptonomics/` | Adoptonomics（AI 滲透與閉環帳）：觸及、強度、金額、回報四層的需求層模型；事實來源是 `data/` 的 CSV，Excel 是計算成品，網頁在站上 `software_ai/adoptonomics/`（見 `adoptonomics/README.md`） |
| `map/` | AI 軟體地圖（見 `map/README.md`）；`map/profiles/` 為公司檔案 |
| `docs/workorders/` | 工作單（規格與決策的權威紀錄） |

規格沿用 repo 共用文件：`docs/plan/個股模型原則_命題加營收分部.md`、`docs/plan/個股DCF標準規格.md`、`docs/plan/個股HTML版面規格.md`；本專案的補充規則在工作單 G2–G10。
推論單價、token 價格只讀 Tokenomics 快照，不自行重估。

**Excel 具名範圍相容（2026-12-03）：** 具名範圍不得長得像 Excel 儲存格位址（A1 形如 `gai28`、`acq27`；R1C1 形如 `r32_A`）。LibreOffice 照算，Microsoft Excel 會重算歸零或開檔修復時把公式改成固定值。新名稱避免「1–3 個字母＋數字」與「r 或 c 緊接數字」；既有模型在建置腳本重算後執行 `python3 tools/model_governance/excel_names.py --fix <成品.xlsx>`（名稱前加底線，只改名稱與公式文字，數值不變；In 頁與 Sens 頁的名稱文字欄仍顯示原名）。CI `software-ai-build` 對 `software_ai/` 全部現行 xlsx 檢查。

**全批市場輸入（工作單 G14，2026-12-03）：** 個股建置程式不寫死現價、匯率、無風險利率、同業現價 P/S、相對倍數，一律在建置時讀 `data/px/closes_<日期>.csv`、`data/market_params_<日期>.json`（以 `data/tools/px.py` 讀）、`data/relmult_hist/out/peer_ps_<日期>_<公司>.json`、`data/relmult_hist/out/<公司>.json`；不在各公司 `data/` 另存副本。換價流程：新增一份收盤檔與利率檔 → `python3 data/tools/make_peer_ps_batch.py --date <日期>`（在 `software_ai/` 下）→ 各家重建。匯率輸入若原定義是公司指引假設或期間平均，維持原定義，不改讀即期。
**終值折現慣例（G14）：** 明確期與延伸期各年現金流期中折現；永續價值視為最後一個預測年度年底的價值，折現到該年底（與 `tools/fcff_dcf.py` 相同）。
**被取代的資料檔：** 舊的敏感度、反解、同業檔副本移各公司 `data/_待刪除/`，不直接刪除。

