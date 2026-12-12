# tools/textdb：模型 Excel 的文字版（過渡工具）

依據：規則檔《範圍_AI供應鏈》v1.5 第 28 條（Andy 2026-12-12）——資料以 CSV 儲存、計算由程式執行、呈現用 HTML 或文字；尚未搬家的模型，現行 Excel 仍是它的事實來源，直到搬家驗收通過。

本資料夾是**過渡期**用的工具，做兩件事：

1. 讓代理與稽核者不必開 Excel 就能讀任何現行模型（每格的值與公式文字、全部具名範圍）。
2. 當搬家驗收的標準答案：新形態（輸入 CSV＋算式表＋程式計算）算出來的值，要逐格等於這裡匯出的值。

| 檔案 | 用途 |
|---|---|
| `export_cells.py` | 一個 xlsx → `cells.csv`（sheet, cell, type, value, formula）、`names.csv`、`sheets.csv`；`--check` 重讀 Excel 逐格核對匯出檔 |
| `current_models.py` | 列出 repo 內的現行模型 Excel |
| `run_all.py` | 對全部現行模型匯出並核對，寫 `summary.csv` |

```bash
python3 tools/textdb/export_cells.py nvidia/dist/<檔>.xlsx --out /tmp/nvda     # 單一模型
python3 tools/textdb/run_all.py /tmp/textdb --jobs 2                             # 全部現行模型（兩核約 2.5 分鐘）
```

## 固定規格

- **匯出檔不進版控。** 全部現行模型的文字版約 102 MB（Excel 本身約 44 MB），而且每次重建都會整批變動。需要時用工具即時產生（一個模型約 1 秒）。搬家完成的模型，權威是它自己的輸入 CSV 與算式表，不需要這份。
- 匯出的是 Excel 裡**存下來的值**（LibreOffice 重算後的快取值），本工具不做任何計算。
- 數值用 Python `repr` 寫出，可無損還原。
- `type` 為 `f` 的格是公式結果為空字串（或檔案沒經過重算）；不是錯誤。
- 文字資料庫的正式規格（輸入表、算式表的欄位）只有一份，在 Tokenomics repo `docs/plan/`；本工具不定義那份規格。

## 2026-12-12 首次全量結果（main `d1b97c4`）

現行模型 223 個檔，全部匯出並逐格核對通過；儲存格 2,030,180、公式 1,003,055；錯誤值 0。
