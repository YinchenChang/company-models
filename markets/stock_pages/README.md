# markets/stock_pages — 個股閱讀頁（三張地圖共用）

個股模型的閱讀版：先講結論，再看估值（目標價對現價）、敏感度、反向 DCF、損益與驅動因子。頁上每個數字都讀自各公司 `<資料夾>/dist/*.xlsx`（計算程式輸出），逐格登錄在 `ledger/<資料夾>.json`（頁、圖表、標籤、值、來源格）。

## 檔案

| 位置 | 內容 |
|---|---|
| `manifest.csv` | 一頁一列：資料夾、公司名、閱讀頁版本、日期、原始檔名、主圖（AI 算力地圖／實體 AI 地圖／AI 軟體地圖） |
| `site/<資料夾>.html` | 閱讀頁成品（單檔、可離線開） |
| `ledger/<資料夾>.json` | 該頁每個數字的來源格（獨立核對用） |
| `src/` | 產生程式快照（2026-12-17）：`stocklib.py`、`lib.py` 為共用元件，`hwfam.py`、`simple.py`、`odm.py`、`memstock.py`、`hyper.py` 等為各類個股的版面，其餘為單檔程式 |
| `pages.py` | 三張地圖的 `build_html.py` 讀 manifest 用 |
| `refresh_px.py` | 每週換價：更新每頁頁首的「最新價格」框與 `px_status.csv`（`--check` 只核對） |
| `check.py` | 核對 manifest／成品／登錄清單一對一、三張地圖都接上、Nomics 風格覆寫段三張一致（CI：`invest-map-check`）；加 `--body` 另核對內文評等、目標價（差 10% 以內）、模型版本和地圖一致，發布內文前必過 |
| `body_facts.py` | 讀出每頁內文的評等與目標價，和地圖逐檔比對；評等已變時 `refresh_px.py` 會在價格框標明內文過時 |
| `publish_stock_pages.sh` | 發布到 gh-pages `stocks/`（只換這個目錄） |

## 和地圖的接法（2026-12-17 起）

- 三張地圖公司檔案的「個股模型」分頁：資料夾在 `manifest.csv` 裡的公司改嵌閱讀頁（`stocks/<資料夾>.html`；算力與實體 AI 地圖另附模型 Excel 下載）；閱讀頁讀的模型版本或現價日與地圖不同時，分頁上方會註明，評等以地圖卡片為準；沒有閱讀頁的公司維持原模型 HTML。實體 AI 地圖的跨圖公司（NVIDIA、台積電、Amazon、鴻海）與 Tesla、AI 軟體地圖的騰訊同樣接上。
- 新增或改版一頁：把成品放進 `site/`、登錄清單放進 `ledger/`、在 `manifest.csv` 加或改一列 → 重跑三張地圖的 `build_html.py` → `python3 markets/stock_pages/check.py` → PR → 發布（`publish_stock_pages.sh`，再發布地圖）。對外發布要有明確指示。
- 閱讀頁內文是某一天的快照。**現價、目標價、上檔空間、評等每週自動更新**（2026-12-21 起）：`refresh_px.py` 在每頁頁首放「最新價格」框，數字讀三張地圖的 data.json；由 workflow `stock-pages-px` 在三張地圖換價後執行並發布（只換框，不發布內文改動）。內文與框不同時以框為準；評等已變或差距大時要重出內文。
- **每個交易日**（2026-12-21 起）：`stock-pages-px` 另在台北週二至週六早上抓前一日收盤（`daily_px.py` → `px_daily.csv`），更新網站上價格框的現價、上檔空間、評等。目標價、三張地圖與模型仍是每週更新；`site/` 只存每週版的框。變動超過 ±40%、有分割或抓不到的個股沿用地圖收盤。
- `px_status.csv`：每檔的收盤日、模型現價日與狀態（最新／模型落後／觀察名單／無目標價），隨換價更新。

## 產生程式的現況

`src/` 是 2026-12-17 定版時的快照，供查算法與日後接進 repo 流程用。目前各頁在專案的工作區產生（在 company-models 根目錄執行，例如 `python3 src/simple.py innolight 輸出.html 清單.json`；`src/build_all.py` 的 manifest 路徑仍指向工作區暫存檔），尚未接成 repo 內一鍵重建；接好之前，成品以 `site/` 為準。

## 樣式

閱讀頁沿用 Nomics 閱讀頁（`tools/nomics_pages/lib.py`）的色票與元件。三張地圖 2026-12-17 起也改成同一套風格：覆寫段在 `markets/invest_map/template.html` 的 `<style>` 最後（實體 AI 地圖的 `build_html.py` 取用同一段），AI 軟體地圖的 `template.html` 放逐字相同的一段，由 `check.py` 核對。

## 觀察名單（2026-12-19 起）

`markets/prices/observe_list.csv` 的 9 家閱讀頁升 v2.1：頁首下方加「觀察名單」說明框（停止每週換價與季報滾入，頁上數字停在現價日與模型版本），其餘內容與 v2.0 相同；兩張地圖的列與公司檔案標「觀察」。
