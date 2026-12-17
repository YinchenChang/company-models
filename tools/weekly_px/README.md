# 每週換價（tools/weekly_px）

## 固定規格（Andy 2026-11-30）
- 個股模型（Excel、HTML）的現價、同業報價、上檔空間、評等，以及 AI 算力地圖的收盤價，**每週更新一次**。
- **更新完自動發布**（Andy 常設授權，限「價格與近期重點」；其他改版仍需 Andy 在對話中說「發布」）。
- 換價不得用 AI 代理逐家改（px1120 一次約 US$41）；改由程式重算，在 GitHub Actions 標準 runner 執行（公開 repo 免費）。
- 三張地圖的「近期重點」每週一次：Gemini 起草、Claude 查出處後寫入（不在本工具範圍）。
- **一檔有問題只隔離那一檔，不擋整週發布**（Andy 2026-11-30 19:41）：可疑收盤（單週變動超過 ±40% 未放行）或缺值的代號，由 `screen.py` 改沿用上週確認過的收盤並記入 `markets/prices/quarantine.csv`，其他個股照常換價發布；地圖說明列出被隔離者。整週停下只限系統性問題：隔離＋缺值超過一成、建置或快照失敗、核對發現公式或數值錯誤。

## 做法
1. **錨點**：2026-11-20 收盤（`markets/prices/anchor_20261120.csv`）。各公司建置程式裡寫的價格就是錨點，**之後不再逐週改寫建置程式**。
2. **換價清單** `<公司>/px_inputs.json`：哪些格隨收盤變動。由 `make_manifest.py` 比對 px1120（PR #711）換價前後的成品自動產生，再併入 `manual_items.json`（比對抓不到的：px1120 前後收盤相同、單位不同）：
   - `value`：現價、子公司股價等輸入格 → 最新收盤
   - `sub`：公式裡寫著錨點收盤的同業倍數、子公司或少數股權市值、換算匯率 → 該數字每一處都換成最新收盤（依小數位數比對，33.026 與 33.026299 都算台幣匯率；公式裡看得到新價格）
   - `scale`：程式算好寫入的同業倍數，與本公司「換算到收盤」的前瞻 P/E（共識 EPS＝現價 ÷ 前瞻 P/E，要跟著現價走才不變）→ 錨點值 × 最新收盤 ÷ 錨點收盤
   - `date`：「股價（2026-11-20 收盤）」等標籤、README 以公式帶現價的句子 → 該代號最新收盤日（同格多處只換第一處，其餘是版本沿革）
   - `datefn`：`=DATE(2026,11,20)` 的現價日（目標時點 t_tgt 依此計算）→ 最新收盤日
   - `note`：同列出處說明 → 末尾加註「已換至某日收盤」（原文保留為錨點說明）
   換算方法與 px1113、px1120 工作單相同（共識 EPS、rf、β 輸入、預測匯率、營運假設、情境權重、三層基準讀數都不變）。
3. **掛鉤** `hook.py`：各建置程式在最後 `wb.save` 前一行呼叫 `hook.apply(wb, "<公司>")`。最新收盤與錨點相差在 1e-6 以內時不動任何格（數值與改造前相同；成品只因 build_id 不同而同版重建）。
   錨點對不上（模型改版移動了儲存格）或錨點日後有股票分割時直接報錯，不猜。
4. **每週流程** `run.sh`：快照重跑（`sens_<公司>.py`、`tools/coord/alt_run.py`）→ `siliconomics/tools/cascade.sh` 三輪（第 1 輪後以 `gov_refresh.py` 更新治理快照） → HTML → `markets/overview/extract.py`。
   地圖：`update_map.py`（prices.csv、版號、說明文字、頁首建置日 `BUILT`）→ `extract_models.py` → `build_xlsx.py` → `build_html.py` → `prune_map_dist.py`（dist 只留現行版地圖活頁簿；必須在 build_xlsx 之後，因升版時要讀回上一版黃底輸入）。
5. **篩檢與核對**：抓價後 `screen.py` 隔離可疑或缺值的代號（見固定規格；確認屬實後把「代號,收盤日,收盤」加進 `markets/prices/px_move_ok.csv`：放行該日，且查證過的收盤成為下週的比較基準，下週新日期的收盤只和它比。2026-12-07 起由 Gemini G-W02 每週五查證、Claude 週六近期重點排程核對後寫入）。`verify.py`：模型 value／scale 格逐格對收盤重算；sub 公式已換成新收盤；日期與 DATE() 已換；被隔離者確實沿用上週收盤；無 STALE 與錯誤格；地圖現價＝prices.csv、上檔空間與估值分級重算一致。另跑 `check_zero_rows.py`、`check_company_html.py`。全過才推 main 並發布。
6. **排程**：`.github/workflows/weekly-px.yml`，每週六 06:17（台北）。也可手動觸發（可設 `publish=no` 只跑不發布）。

## 驗證紀錄（2026-11-30 建置時；獨立核對後修正版）
- 台積電：以 11-13 收盤重播，Val 頁同業 P/E、Comparable、加權目標價 2,280.31、上檔空間 −2.97% 與 v0.5.6（px1113 版）逐值相同；Sens、Coord 快照與 v0.5.6 的 sens.json（46 值）、coord_alt.json（11 值）相同。
- 66 家硬體供應鏈模型清單：自身代號 66／66 對到、無歧義、無位移項。

## 股票分割
`fetch_latest.py` 把錨點日後、尚未處理的分割寫進 `markets/prices/splits_since_anchor.csv`。只要有一筆，用到該代號的建置（含它當同業的模型）在正式建置時報錯，**整個當週流程停下、所有模型與地圖都不發布**（不會發布錯數字）。處理：
1. 受影響模型照舊例人工改分割後口徑（股數、每股數字）；
2. 直接改各 `px_inputs.json` 裡該代號的 `anchor`／`anchor_close`（與 sub 的 `text`）為分割調整後的值，並同步改建置程式裡的錨點價（make_manifest.py 是比對 px1120 前後成品，改錨點後重跑會對不上，不要用它）；
3. 在 `markets/prices/splits_handled.csv`（symbol,date）加一列；之後 `fetch_latest.py` 不再列這次分割。
單週變動篩檢只隔離 ±40% 以上；3:2、5:4 這類比例較小又沒被 yfinance 標記的分割擋不到，靠 Gemini 每日稽核與次週查核。

## 已知限制（2026-11-30 獨立核對）
- 每週流程從開始到推 main 通常 2–3 小時（逾時上限約 7 小時）；期間 main 若合併了改同一批成品的 PR，rebase 會衝突，該週不發布（job 失敗、看得到），下週再跑。
- 敏感度程式重跑時，README 裡「v0.x 目標價變動拆解」沿革列會以當週價格重算（px1113、px1120 時也是如此），讀者可能誤以為是當時紀錄。**待 M 線處理**：改為凍結歷史值或在列內註明「以最新收盤重算」。
- 核對不看 note 與自由文字；寫死數字的說明格靠 make_manifest 與 manual_items.json 補列（2026-11-30 已補 delta、ajinomoto）。
- 模型改版若新增價格格（新同業、新子公司），要重跑 `make_manifest.py` 或補 `manual_items.json`，否則該格不會換價。
- 快照分片在 cascade 之前跑：下游模型讀上游成品的鍵（顆數、售價等）不含價格，實測不受影響。

## 改模型時要注意
- 模型改版（列號位移、同業換人）後重跑 `make_manifest.py`；若該版本身也換了錨點，先更新 `anchor_*.csv` 與本 README。
- 尚未接入：算力買賣方 13 家（Alphabet、Amazon、Microsoft、Meta、Oracle、CoreWeave、Nebius、WhiteFiber、OpenAI、Anthropic、智譜、MiniMax、SpaceX）建置流程不同，下一批接入；接入前地圖上檔空間仍以最新收盤計。
- 實體 AI、軟體 AI 兩專案的模型與地圖屬其他專案（docs/OWNERSHIP.md），可直接採用本工具。 實體 AI 地圖的收盤自 2026-12-17 起由 `tools/physical_px`（workflow physical-px，在本流程之後）每週換價，模型不重算。
