# 實體 AI 地圖每週換價（tools/physical_px）

2026-12-17 起。實體 AI 地圖的收盤每週換一次、核對通過後自動發布（沿用每週換價的常設授權，限價格）。

- 排程：`.github/workflows/physical-px.yml`，在 AI 算力地圖的每週換價（weekly-px）跑完後執行；也可手動觸發（`publish=no` 只跑不發布）。
- `fetch_closes.py`：依 `physical_ai/map/data/prices.csv` 的 yahoo 欄抓最近一個交易日收盤（只能在 GitHub Actions 跑；雲端工作環境連不到 Yahoo）。
- `update_prices.py`：換 prices.csv 的收盤、日期、出處；`build_xlsx.py` 小版號 +1、DATE；`build_html.py` 的 CLOSE_DATE、BUILT。
  抓不到、原收盤日後有分割、單週變動超過 ±50% 的代號沿用原值並列出；沿用超過一成整份停下。`--prune` 在重建後只留 dist 現行版活頁簿。
- 之後照常 `build_xlsx.py` → `build_html.py` → `check_map.py` → `publish_physical_map.sh`。

## 範圍與限制
- **個股模型不重算**：本專案個股模型的現價日仍是最後一次重建時（2026-11-20），目標價是該版模型的值，只有收盤（上檔空間的分母）換新。
  與 AI 算力地圖對尚未接入每週換價的算力買賣方（Meta、Oracle 等）做法相同。地圖頁「可投資性」說明框與「先講結論」都寫明這一點。
- 跨圖公司（NVIDIA、台積電、Amazon、Teradyne、台達電、鴻海）的目標價讀 AI 算力地圖 data.json；其中硬體供應鏈模型與 Amazon（2026-12-17 起）每週以新收盤重算。
- check_map.py：模型現價日與收盤同日時必須同值；收盤日不可早於模型現價日。
- 要讓模型本身也隨收盤重算，需比照 `tools/weekly_px` 為各模型做 `px_inputs.json` 與 hook（屬實體 AI 專案的模型，未做）。
- 觀察名單（`markets/prices/observe_list.csv`，2026-12-19 起）：名單代號的收盤不換、不計入一成門檻；說明見 `tools/weekly_px/README.md`「觀察名單」。
