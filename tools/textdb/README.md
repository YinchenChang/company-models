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

## 計算器 `engine.py`（2026-12-12）：不經 Excel／LibreOffice，由程式把整本算一遍

| 檔案 | 用途 |
|---|---|
| `engine.py` | 讀活頁簿裡的公式文字，用 Python 逐格計算，並與活頁簿存下的值（LibreOffice 重算結果）逐格比對 |
| `engine_all.py` | 對全部現行模型跑 `engine.py` |
| `perturb_test.py` | 擾動測試：把每個非整數輸入乘上隨機倍數，LibreOffice 與 `engine.py` 各算一次，逐格比對（需要 LibreOffice；手動跑） |

```bash
python3 tools/textdb/engine.py nvidia/dist/<檔>.xlsx --show 10      # 單一模型
python3 tools/textdb/engine_all.py --jobs 2                         # 全部現行模型（兩核約 80 秒）
python3 tools/textdb/perturb_test.py /tmp/pt <檔1.xlsx> <檔2.xlsx>   # 擾動測試
```

定位：現行模型的算式仍是各建置程式寫出的儲存格公式。`engine.py` 讓這些算式由 repo 內的程式計算（第 28 條「計算由程式執行」），
不需要 LibreOffice。它**不是**文字資料庫規格裡「用名稱寫的算式表」的計算器（那是 Tokenomics repo 的 `calc/`）；
把算式改寫成名稱版是逐模型進行的另一件事，`engine.py` 是那之前的計算器，也是搬家驗收的對照工具。

固定規格：
- 只實作 repo 內現行模型實際用到的函式（清單見 `engine.py` 的 `FUNCS`）。遇到沒實作的函式會報「不支援」並讓檢查失敗，不會猜。新增函式時要同時跑全量與擾動測試。
- 數值行為對齊 LibreOffice（現行成品都是它算的）：相等比較與加減採近似相等（相對 2^-48）；`PERCENTRANK` 取 3 位有效數字；`ROUND` 與數字格式先收斂到 15 位有效數字。
- 比對門檻：數值相對誤差 ≤ 1e-9（同 `tools/xlsx_diff.py`）；文字逐字相同。
- `engine.py` 不含任何模型參數。
- 已知限制：文字格裡嵌入超過約 9 位有效數字的數值時（只在輸入被改到不合理、反解發散成 1e19 這類數值時出現），文字可能與 LibreOffice 在第 12 位以後不同；數值格不受影響。

2026-12-12 首次結果（main `64cc4b7`）：
- 現行模型 223 個、公式 1,003,055 格：**不一致 0 格**；兩核 81 秒。Tokenomics v22.6（另一個 repo）60,502 格：不一致 0 格；12 秒。
- 擾動測試（41 個模型：三層、地圖資料、主要大型模型加隨機 22 檔）：輸入 ±10%（29,103 個輸入被改）全部逐格一致；−30%／+40% 時 41 個裡 40 個逐格一致，1 個模型有 1 格文字屬上述已知限制。

## 固定規格

- **匯出檔不進版控。** 全部現行模型的文字版約 102 MB（Excel 本身約 44 MB），而且每次重建都會整批變動。需要時用工具即時產生（一個模型約 1 秒）。搬家完成的模型，權威是它自己的輸入 CSV 與算式表，不需要這份。
- 匯出的是 Excel 裡**存下來的值**（LibreOffice 重算後的快取值），本工具不做任何計算。
- 數值用 Python `repr` 寫出，可無損還原。
- `type` 為 `f` 的格是公式結果為空字串（或檔案沒經過重算）；不是錯誤。
- 文字資料庫的正式規格（輸入表、算式表的欄位）只有一份，在 Tokenomics repo `docs/plan/`；本工具不定義那份規格。

## 2026-12-12 首次全量結果（main `d1b97c4`）

現行模型 223 個檔，全部匯出並逐格核對通過；儲存格 2,030,180、公式 1,003,055；錯誤值 0。
