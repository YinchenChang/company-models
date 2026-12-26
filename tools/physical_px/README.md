# 實體 AI 地圖每週換價（tools/physical_px）

2026-12-17 起。實體 AI 地圖的收盤每週換一次、核對通過後自動發布（沿用每週換價的常設授權，限價格）。

- 排程：`.github/workflows/physical-px.yml`，在 AI 算力地圖的每週換價（weekly-px）跑完後執行；也可手動觸發（`publish=no` 只跑不發布）。
- `fetch_closes.py`：依 `physical_ai/map/data/prices.csv` 的 yahoo 欄抓最近一個交易日收盤（只能在 GitHub Actions 跑；雲端工作環境連不到 Yahoo）。
- `update_prices.py`：換 prices.csv 的收盤、日期、出處；`build_xlsx.py` 小版號 +1、DATE；`build_html.py` 的 CLOSE_DATE、BUILT。
  抓不到、原收盤日後有分割、單週變動超過 ±50% 的代號沿用原值並列出；沿用超過一成整份停下。`--prune` 在重建後只留 dist 現行版活頁簿。
- `peer_prices.csv`（2026-12-22 起）：兩張地圖都沒有、只在模型裡當同業或子公司的代號（2026-12-26 起另含 32 檔，如吉利、三菱重工、IHI、Cognex、SKF、富士通；另有起亞、豐田、GM、福特、Sony Financial、任天堂、環球音樂、Okuma、DMG Mori、Ambarella、小馬智行港股、百度港股）；抓收盤與換價的規則同上。
  `build_with_px.py` 遇到 `px_inputs.json` 有列、三份收盤檔都沒有的代號會報錯停下（以前靜默停在 11-20 價）。
- 之後照常 `build_xlsx.py` → `build_html.py` → `check_map.py` → `publish_physical_map.sh`。

## 範圍與限制
- **個股模型以新收盤重算（2026-12-21 起）**：有 `physical_ai/<模型>/px_inputs.json` 的 各檔（2026-12-24 起 24 檔接入，僅 Unitree 等無報價者未接），在 `update_prices.py` 之後由 `rebuild_models.sh` 逐檔重建
  （`build_with_px.py`：合併 `markets/prices/closes_latest.csv` 與本圖 `prices.csv` 取最新收盤，建置時以 `tools/weekly_px/hook.py` 換現價、同業收盤、同業倍數與 11-20 日期；
  接著 gen_html_json → build_company_html → check_company_html）。一檔失敗只隔離該檔（還原成已提交版本，目標價沿用上一版）；失敗達一成整份停下。
  匯率是營運假設，不換。Symbotic（模型價 12-16）與 Unitree（無報價）未接，仍只換分母。個股閱讀頁本身不隨週重出，只換頁首最新價格框。
- `make_px_inputs.py <模型資料夾>`：掃描現行活頁簿產生 `px_inputs.json`（新模型接入時跑一次，檢查「疑似漏列」）。
- 跨圖公司（NVIDIA、台積電、Amazon、Teradyne、台達電、鴻海）的目標價讀 AI 算力地圖 data.json；其中硬體供應鏈模型與 Amazon（2026-12-17 起）每週以新收盤重算。
- check_map.py：模型現價日與收盤同日時必須同值；收盤日不可早於模型現價日。
- 觀察名單（`markets/prices/observe_list.csv`，2026-12-19 起）：名單代號的收盤不換、不計入一成門檻；說明見 `tools/weekly_px/README.md`「觀察名單」。
