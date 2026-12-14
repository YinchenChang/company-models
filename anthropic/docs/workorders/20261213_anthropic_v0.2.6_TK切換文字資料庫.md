# 工作單：Anthropic v0.2.6——Tokenomics 改讀文字資料庫名稱快照（TK v21.10 → 文字資料庫 @ 0b9c177）

- 發單：AI供應鏈 chat，2026-12-13；Andy 19:24「可以开始切换」（方案：Drive `02-AI供應鏈/報告與規劃/20261213_下游切換方案_v1.1.html`）。
- 分支：`claude/anthropic-v026-tk-textdb`（從 `claude/openai-v068-tk-textdb` 分出，共用其 `tools/tokenomics/snapshot_workbook.py` 與 OpenAI tk_link 的做法）。
- 適用 Andy 的「高不確定性預估工作原則」（company-models `docs/plan/高不確定性預估工作原則.md`）：本單不新增判斷，只換 Tokenomics 來源；數字變動照實列出。
- 預估 1.5–2 小時，一段。**不要合併、不要推 main**；做完開 PR、寫報告、貼 PR comment，停下來回報。

## 1. 背景與範圍
- 現行成品 v0.2.5 的 TK_Link 是 Tokenomics **v21.10**。本版變動＝(甲) v21.10→v22.6 ＋ (乙) v22.6→文字資料庫現行值。
- 已驗證：以 v22.6 基線快照（`names_snapshot_v22_6.json`）代替活頁簿，`anthropic/builder/tk_link.py` 的 `read_snapshot` 108 名、`read_nonnv` 21 格（NonNV 產出比／持有比、Inputs PUE）與讀活頁簿逐字相同（B4_MixPaid 由快照 tables 節的 definedNames 提供）。
- **OpenAI 輸入（`--oai-xlsx`）維持 v0.2.5 建置時用的同一份**（看 v0.2.5 CHANGELOG／報告寫的版本），不換成 OpenAI v0.6.8：本單只換 Tokenomics，讓變動可歸因。
- **不碰** `anthropic/textdb/`（每 GW 產出帳；PR #814 另案）與 anthropic 以外的資料夾。

## 2. 要做的事
1. `anthropic/builder/tk_link.py`：比照 OpenAI（`claude/openai-v068-tk-textdb` 的 `openai/builder/tk_link.py`）加 `source` 參數（snapshot／snapshot-baseline／xlsx，預設 snapshot），`read_snapshot` 與 `read_nonnv` 都走同一來源；`build.py` 加 `--tk-source`；`tools/check_tk_snapshot.py`（若有）同。
2. 版本相關固定文字與檢查（例：Checks 對 TK 版本的 eq 檢查、README 的版本說明、build.py 第 310 列一帶「由 builder 從 Tokenomics master 的 model/CURRENT 讀出」）改成新來源說明；不改公式邏輯。
3. 建三本：(A) 現行 v0.2.5（不重建）；(B) `--tk-source snapshot-baseline` 放 `build_out/`；(C) `--tk-source snapshot` 正式 v0.2.6 `model/20261213_Anthropic_v0.2.6.xlsx`，`--base model/20261207_Anthropic_v0.2.5.xlsx`；舊版 `git mv` 進 `model/archive/`，更新 `model/CURRENT`。`--date` 沿用 v0.2.5 的做法（看 CHANGELOG）。
4. 對照表（報告主體，非工程語言）：表甲（A→B）與表乙（B→C）：TK_Link 與 TK_NNV 每個值不同的名稱（舊、新）；主要輸出（營收、毛利、研發支出、算力支出、資金缺口、估值或目標價等，取該模型既有的主要具名範圍）FY2025–2030 的舊、新、差。表乙的輸出變動歸到名稱組（研發占比與 N×k、全成本與訓練成本、L1_Ans3、其他），做法比照 OpenAI 的 `openai/tools/tk_attribution.py`（一次換一組、LibreOffice 重算）。
5. 測試：parity 全套、`test_builder.py` 等既有測試；`scenarios.yaml` 期望值有意識地更新（報告表 1 列出）；新增「snapshot-baseline 與 xlsx（Tokenomics v22.6 活頁簿）讀出的 rows、nonnv 逐字相同」測試。
6. `dist/` HTML 重產（若有）；CHANGELOG；報告 `docs/reports/20261213_v0.2.6.md`；CI 若有 `--tk-dir tokenomics-master` 的建置或快照檢查步驟，加 `--tk-source snapshot`。

## 3. 驗收
- (B) 的 TK_Link、TK_NNV 與 v22.6 活頁簿逐字相同；(C) 與 `names_snapshot.json` 逐值相同（1e-9）。
- parity 全過；LibreOffice 錯誤 0；restore_log unmatched 0。
- 與 v0.2.5 逐格比較：差異只能來自 TK 值、本單第 2 項文字、README、Checks、`_Defaults` 及連動公式結果；SRC、Inputs 0 差異。

## 4. 環境與限制
- 記憶體約 7 GB：LibreOffice 一次一個、長命令背景執行寫檔。Tokenomics checkout `/home/claude/tokenomics` 只讀。
- 判斷類事項列「待 Project 判斷」，不自行決定。評等或目標價若因本單改變，照實列出，不要調整任何輸入去維持原評等。
- 檢查列若因 TK 版本差（不是本模型錯誤）轉 ERR：比照 OpenAI v0.6.8 的處理（改 WARN、說明欄寫明差異來自 TK 版本、測試改查 WARN 而不刪），並在報告列出。
