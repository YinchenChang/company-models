# 每週換價（tools/weekly_px）

## 固定規格（Andy 2026-11-30）
- 個股模型（Excel、HTML）的現價、同業報價、上檔空間、評等，以及 AI 算力地圖的收盤價，**每週更新一次**。
- **更新完自動發布**（Andy 常設授權，限「價格與近期重點」；其他改版仍需 Andy 在對話中說「發布」）。
- 換價不得用 AI 代理逐家改（px1120 一次約 US$41）；改由程式重算，在 GitHub Actions 標準 runner 執行（公開 repo 免費）。
- 三張地圖的「近期重點」每週一次：Gemini 起草、Claude 查出處後寫入（不在本工具範圍）。
- **一檔有問題只隔離那一檔，不擋整週發布**（Andy 2026-11-30 19:41）：可疑收盤（單週變動超過 ±40% 未放行）或缺值的代號，由 `screen.py` 改沿用上週確認過的收盤並記入 `markets/prices/quarantine.csv`，其他個股照常換價發布；地圖說明列出被隔離者。整週停下只限系統性問題：隔離＋缺值超過一成、全體步驟失敗、核對發現公式或數值錯誤。
- **模型換價失敗也只隔離那一檔**（2026-12-19 起，同一原則延伸到建置）：某個模型的快照、建置、HTML 失敗時，該模型資料夾還原成已提交版本（沿用上週價格、目標價、評等），記入 `markets/prices/model_skipped.csv`，其他模型照常推 main 與發布，並自動開一張 issue。隔離超過有換價清單模型的一成（`skip_report.py`），或沒有換價清單的上游（橋接表、網通、設備等）建置失敗、治理快照、產業總表、敏感度防呆、`verify.py` 失敗，才整週停下。

## 為什麼反覆失敗（2026-12-19 檢討）與對策
11-30 以來 8 次失敗，除了首日建置與 12-12 rebase 衝突，其餘都是同一型：**模型改版或新接入合併時沒有走過換價流程，到週六排程才爆，而且一檔失敗就擋下整週全部模型。**
- 12-05：光通訊三家改版把公式字串切在日期中間，嚴格模式找不到錨點。
- 12-13：硬體 10 檔輸入搬進 in.csv，AMD、Astera Labs 的敏感度快照壞掉（PR 的 CI 不跑敏感度快照）。
- 12-19：買賣方 8 家 12-17、12-18 接入後一次都沒在 GitHub 上跑過（本機 Python 3.12、runner 3.11，7 家 SyntaxError）；Tesla 的建置腳本掃 physical_ai 全部成品，12-18 合併的 Symbotic 有不相容名稱 r12，Tesla 失敗、整週停下。
對策：(1) 模型失敗只隔離該檔（上一節）；(2) **PR 試跑**：weekly-px 也在 PR 觸發，`preflight_scope.py` 判斷改到有換價清單的模型、上游或換價工具時，在同一 workflow、同一環境用已提交收盤跑一遍（快照、買賣方重建、cascade、核對；不推 main、不發布），任何模型會被隔離就讓 PR 失敗；(3) Tesla 只查自己的成品，physical_ai 全部成品的名稱檢查移到 PR 階段（zero-rows-check）。

## 觀察名單（2026-12-19 起）
- 名單：`markets/prices/observe_list.csv`（資料夾、地圖代號、列入日、凍結收盤）。依據：2026-12-19〈200 檔重新檢視：股票池與地圖去留 v1.0〉建議的第 2 項：次產業追隨者＋公司重要性 3＋評等中立的 9 檔（GlobalFoundries、BESI、東京精密、WhiteFiber、貝斯特、越疆、大銀微、東元、玉晶光）。
- 做法：**閱讀頁與地圖列保留並標「觀察」；停止每週換價與季報滾入。**
  - 有換價清單的模型（gfs、besi、accretech）：`hook.apply` 改讀 `frozen_closes`（`closes_frozen_20261219.csv`，列入當週的收盤檔原樣複本），上游改版時照常重建，但價格停在列入當週；凍結日之後的分割不影響這些模型。`hook.latest()`／`ratio()` 不看名單（名單內的模型都沒用到；之後加入用到的模型要先改）。
  - 地圖：`update_map.py`（AI 算力地圖）與 `tools/physical_px/update_prices.py`（實體 AI 地圖）跳過名單代號，收盤維持 `map_close`／`map_close_date`；實體 AI 地圖這幾列不計入「沿用超過一成」門檻。
  - `verify.py` H 項：名單模型對凍結檔核；兩張地圖該列收盤必須等於凍結值。
  - 季報滾入：不再為名單內公司開滾入工作；要重新納入時，先從名單移除該列（模型改回讀最新收盤），再滾入最新財報、重出閱讀頁。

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
- 算力買賣方（2026-12-17 接入 6 家上市股：Alphabet、Amazon、Microsoft、Nebius、CoreWeave、智譜）：建置流程不同，不走 cascade，由 `run_buyers.sh` 先重跑各家敏感度（與反向 DCF）快照、再以 `WEEKLY_PX_STRICT=1` 跑各家 make 腳本（建置、核對、HTML）；workflow 的 `buyers` 工作與硬體股快照並行，成品交給 `weekly` 一起核對與推 main。
  - 換價清單同樣由 `make_manifest.py` 比對 px1120 前後成品產生；人工補列（`manual_items.json`）：Nebius、CoreWeave 互為同業的股價與 Oracle 股價（列名寫公司名、不寫代號，比對抓不到）。`kind: skip`＝該格不列：Microsoft 遊戲倍數（同業中位數）、智譜 `_Defaults`（preserve 用的 builder 預設值紀錄）。
  - 在建置程式裡用 Python 算好再寫入的價格衍生數字，換價清單表達不了，改在建置時讀 `hook.latest()`／`hook.ratio()`：Microsoft 五組同業倍數與中位數（一般同業倍數 × 收盤比；ORCL、CRM 分離淨負債；自身市值法，同 `microsoft/px1120_peers.py`）、Alphabet 自身倍數（市值法）與說明文字裡的 META 倍數。最新收盤等於錨點時結果與錨點版逐位相同。`verify.py` 不核這些中位數（只核清單內的格）。
  - Microsoft 的 C10 重解與變動拆解（`attrib_v031.py`）是重播舊版本，不隨換價重跑（px1113、px1120 同樣沿用）。
  - 智譜（Excel 是事實來源）：`zhipu/tools/weekly_px.py`，以現行 model 為 `--base` 重建三次（換價 → 情境快照 → 敏感度快照）再重產 dist；builder 在存檔前把清單內價格格放回錨點、再呼叫 `hook.apply`。Tokenomics 固定 f2907cf、OpenAI 固定 v0.6.2（v0.1.9 的建置輸入），換這兩個屬模型改版。
  - 2026-12-18 加 SpaceX、Tesla：
    - SpaceX（SPCX）：`spacex/px_inputs.json` 只列現價、日期格；同業 8 家的 EV／NTM EBITDA 在 `build_spacex.py` 載入同業檔後以 `hook.latest()`／`ratio()` 重算（分離淨負債，同 `px1120_peers.py`：EV 新＝淨負債＋11-20 市值 × 收盤比），In、Recon、Val 的同業列與說明跟著換。快照：`kreq_v02.py`（支持現價所需 k）與 `sens_v02.py`。`check_v02.py` 的現價列名接受換價後日期。
    - Tesla（TSLA，實體 AI）：原底稿在 repo 外，改用 `physical_ai/tesla/make_base.py` 由成品還原的 `data/base_post3Q26.xlsx`（拿掉建置新增的工作表與具名範圍、Non-GAAP 改回原式；錨點價重建與原成品逐格相同，只差 build_id 與 LibreOffice／替身的公式引號寫法）。TSLA 加入錨點清單（2026-11-20 收盤 345.820007）。建置：`physical_ai/tesla/make_tesla.sh`（Sens 在建置內整本重算）。`verify.py` 另掃 `physical_ai/*/px_inputs.json`。
    - 接入當天（12-18）TSLA 用 physical-px 抓到的 2026-12-16 收盤（363.56），其他代號仍是 12-11；下次排程起同一天。
  - 2026-12-21 加 Qualcomm（QCOM，AI 算力地圖運算）：模型是純程式（`qualcomm/model_qualcomm.py`，輸入 `data/inputs/in.csv`），不用換價清單與掛鉤。`model_qualcomm.py` 讀 `closes_latest.csv`（或 `WEEKLY_PX_FILE`）：QCOM 最新收盤日晚於 in.csv 現價日時，現價換成最新收盤，同業前瞻 P/E（聯發科、Arm、NXP、Broadcom、AMD）與本公司前瞻 P/E 依「最新收盤 ÷ 現價日收盤」換算（共識 EPS 不變；現價日收盤讀 in.csv px 列所指的收盤檔），出處欄加註；不晚於時不動任何值（成品與接入前逐格相同）。快照：`sens_qualcomm.py`（整本重算）；建置：`qualcomm/make_v01.sh`（內含核對與 HTML）。PR 試跑範圍（`preflight_scope.py` BUYERS）加 `qualcomm`。代號已在錨點清單（QCOM、2454.TW、ARM、NXPI、AVGO、AMD），不需加。
  - 2026-12-21 加 Amphenol（APH，AI 算力地圖網通）：做法同 Qualcomm（`amphenol/model_amphenol.py` 讀 `closes_latest.csv` 或 `WEEKLY_PX_FILE`；APH 最新收盤日晚於 in.csv 現價日時，現價換成最新收盤，同業前瞻 P/E〔TE Connectivity、Corning、Credo、嘉澤〕與本公司前瞻 P/E 依收盤比換算；不晚於時不動任何值）。快照：`sens_amphenol.py`；建置：`amphenol/make_v01.sh`。PR 試跑範圍加 `amphenol`。APH、TEL、3533.TW 原本不在錨點清單，加入 `anchor_20261120.csv`（只作抓價代號清單；沒有 11-20 收盤，列的是接入日 2026-12-18 收盤，Yahoo 日線，取自 `markets/invest_map/data/closes_extra_20261221_b1.csv`；這三檔沒有 px_inputs.json，不經 `hook.latest()`，該函式不可用於這三檔）與 `closes_latest.csv`（同值）；GLW、CRDO 已在清單。
  - 2026-12-21 加 Celestica（CLS，AI 算力地圖伺服器組裝）：做法同 Amphenol（`celestica/model_celestica.py` 讀 `closes_latest.csv` 或 `WEEKLY_PX_FILE`；CLS 最新收盤日晚於 in.csv 現價日時，現價換成最新收盤，同業前瞻 P/E〔Flex、Jabil、鴻海、廣達、緯穎〕與本公司前瞻 P/E 依收盤比換算；不晚於時不動任何值）。快照：`sens_celestica.py`，之後重跑三層協調兩讀數快照 `tools/coord/alt_run.py celestica`（Celestica 列在 Siliconomics coord_meta 的硬體個股清單，Coord 頁以現行加權目標價比對快照，換價後不重跑即 STALE）；建置：`celestica/make_v01.sh`。PR 試跑範圍加 `celestica`。CLS、FLEX、JBL、2317.TW、2382.TW、6669.TW 已在錨點清單，不需加。
  - 2026-12-21 加 Anthropic（ANT）：2026-11-19 已上市，但本 README 一直寫「未上市」而沒接，模型現價停在 11-20 的 88.91（12-18 收盤 155.07）。做法同智譜：`anthropic/tools/weekly_px.py`（Tokenomics 固定 f2907cf、OpenAI 固定 v0.6.4）；`anthropic/px_inputs.json` 列現價與五家同業（DDOG、PLTR、CRWD、NET、SNOW）收盤，同業倍數由活頁簿公式換算，所以目標價會跟著動。一次約 10 分鐘（情境重算）。
  - 未接（模型停在舊價，地圖與閱讀頁只換分母）：Oracle、MiniMax；WhiteFiber 在觀察名單。OpenAI 未上市。Meta 2026-12-21 起由 `run_buyers.sh` 重建。實體 AI：Tesla 在本流程；另 27 檔有 `px_inputs.json` 的模型 2026-12-21 起由 physical-px 重算（`tools/physical_px/rebuild_models.sh`）；Symbotic、Unitree 未接。逐檔狀態見 `markets/stock_pages/px_status.csv`。
- **新股上市或新模型接上地圖時，要同時接上本流程**：`px_status.csv` 的 status 為「模型落後」就是沒接上或被隔離。
- 實體 AI、軟體 AI 兩專案的模型與地圖屬其他專案（docs/OWNERSHIP.md），可直接採用本工具。 實體 AI 地圖的收盤自 2026-12-17 起由 `tools/physical_px`（workflow physical-px，在本流程之後）每週換價，模型不重算。
