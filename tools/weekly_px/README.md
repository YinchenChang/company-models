# 每週換價（tools/weekly_px）

## 固定規格（Andy 2026-11-30）
- 個股模型（Excel、HTML）的現價、同業報價、上檔空間、評等，以及 AI 算力地圖的收盤價，**每週更新一次**。
- **更新完自動發布**（Andy 常設授權，限「價格與近期重點」；其他改版仍需 Andy 在對話中說「發布」）。
- 換價不得用 AI 代理逐家改（px1120 一次約 US$41）；改由程式重算，在 GitHub Actions 標準 runner 執行（公開 repo 免費）。
- 三張地圖的「近期重點」每週一次：Gemini 起草、Claude 查出處後寫入（不在本工具範圍）。

## 做法
1. **錨點**：2026-11-20 收盤（`markets/prices/anchor_20261120.csv`）。各公司建置程式裡寫的價格就是錨點，**之後不再逐週改寫建置程式**。
2. **換價清單** `<公司>/px_inputs.json`：哪些格隨收盤變動。由 `make_manifest.py` 比對 px1120（PR #711）換價前後的成品自動產生：
   - `value`：現價、子公司股價等輸入格 → 最新收盤
   - `sub`：公式裡寫著錨點收盤的同業倍數或換算匯率 → 把該數字換成最新收盤（公式裡看得到新價格）
   - `scale`：程式算好寫入的同業倍數 → 錨點倍數 × 最新收盤 ÷ 錨點收盤
   - `date`：「股價（2026-11-20 收盤）」等標籤 → 該代號最新收盤日
   - `note`：同列出處說明 → 末尾加註「已換至某日收盤」（原文保留為錨點說明）
   換算方法與 px1113、px1120 工作單相同（共識 EPS、rf、β 輸入、預測匯率、營運假設、情境權重、三層基準讀數都不變）。
3. **掛鉤** `hook.py`：各建置程式在最後 `wb.save` 前一行呼叫 `hook.apply(wb, "<公司>")`。最新收盤等於錨點時不動任何格。
   錨點對不上（模型改版移動了儲存格）或錨點日後有股票分割時直接報錯，不猜。
4. **每週流程** `run.sh`：快照重跑（`sens_<公司>.py`、`tools/coord/alt_run.py`）→ `siliconomics/tools/cascade.sh` 兩輪 → HTML → `markets/overview/extract.py`。
   地圖：`update_map.py`（prices.csv、版號、說明文字）→ `extract_models.py` → `build_xlsx.py` → `build_html.py`。
5. **核對** `verify.py`：模型輸入格逐格對收盤重算、無 STALE 與錯誤格；地圖現價＝prices.csv、上檔空間與估值分級重算一致。另跑 `check_zero_rows.py`、`check_company_html.py`。全過才推 main 並發布。
6. **排程**：`.github/workflows/weekly-px.yml`，每週六 06:17（台北）。也可手動觸發（可設 `publish=no` 只跑不發布）。

## 驗證紀錄（2026-11-30 建置時）
- 台積電：以 11-13 收盤重播，Val 頁同業 P/E、Comparable、加權目標價 2,280.31、上檔空間 −2.97% 與 v0.5.6（px1113 版）逐值相同；Sens、Coord 快照與 v0.5.6 的 sens.json（46 值）、coord_alt.json（11 值）相同。
- 66 家硬體供應鏈模型清單：自身代號 66／66 對到、無歧義、無位移項。

## 改模型時要注意
- 模型改版（列號位移、同業換人）後重跑 `make_manifest.py`；若該版本身也換了錨點，先更新 `anchor_*.csv` 與本 README。
- 尚未接入：算力買賣方 13 家（Alphabet、Amazon、Microsoft、Meta、Oracle、CoreWeave、Nebius、WhiteFiber、OpenAI、Anthropic、智譜、MiniMax、SpaceX）建置流程不同，下一批接入；接入前地圖上檔空間仍以最新收盤計。
- 實體 AI、軟體 AI 兩專案的模型與地圖屬其他專案（docs/OWNERSHIP.md），可直接採用本工具。
