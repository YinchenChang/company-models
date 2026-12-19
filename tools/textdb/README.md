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

### 取代 LibreOffice 重算那一步：`recalc.py` 與 `bin/soffice`

| 檔案 | 用途 |
|---|---|
| `recalc.py` | `python3 tools/textdb/recalc.py <輸入.xlsx> <輸出.xlsx>`：把 `engine.py` 算出的值寫回每個公式格；公式文字、名稱不動；格式只在 DATE()、DATEVALUE() 的結果是「通用」時改成日期格式（見下） |
| `bin/soffice` | LibreOffice 的替身。把 `tools/textdb/bin` 放到 PATH 最前面，既有建置程式呼叫 `soffice … --convert-to xlsx --outdir …` 的地方就改由 `recalc.py` 計算，建置程式一行都不用改 |
| `recalc_all.py` | 全量驗收：每個現行模型清掉值 → 程式重算寫回 → 與現行成品逐格比對 |

```bash
export PATH="$PWD/tools/textdb/bin:$PATH"      # 之後任何建置指令都由程式計算，不需要安裝 LibreOffice
python3 tools/textdb/recalc_all.py /tmp/rc --jobs 2
```

為了讓結果與現行成品逐格相同，`recalc.py` 與 `engine.py` 對齊 LibreOffice 的三個行為：
- 公式裡的字樣同時是儲存格位址也是具名範圍時（例如名稱 `vr26`），當成名稱（不分大小寫）。`recalc.py` 會列出這種情形。
- `DATE()`、`DATEVALUE()` 的結果（以及引用它們的格、日期加減天數）在格式是「通用」時套日期格式。
- `Sheet!A1:Sheet!B2` 這種兩端都帶工作表名的範圍。

2026-12-12 結果：
- `recalc_all.py`：223 個現行模型，222 個與現行成品逐格相同。唯一不同的是 `physical_ai/tesla_robotaxi` 的 In!E54：值相同（46342），程式把 `=DATE(…)` 顯示成日期、現行檔是數字；那份成品不是 LibreOffice 存的檔。
- 用替身實際跑 `ai-semis-build` 的 72 個建檔指令（Siliconomics、4 個市場模型、67 檔硬體個股）：由建置程式剛寫出的檔經程式重算後，全部與 dist 成品逐格相同。
- **發現一個疑似既有錯誤：** NAND 市場模型 v0.3 的 `Ann!G27` 公式是 `=G24+G25`，但活頁簿有一個名稱叫 `g25`，LibreOffice 把 `G25` 讀成那個名稱而不是儲存格。現行成品的值 0.2585 是「名稱 g25」算的；照儲存格算是 0.2450。72 個裡只有這一處是大小寫不同的相撞。本工具照現行成品的讀法算（搬家不改值），要不要修由 L2 線另開改值 PR。

2026-12-13 更新：
- NAND `Ann!G27` 已修正（#820，25.85% → 24.50%）；21 個實體 AI 模型的 `PL!F38:PL!J38` 範圍誤讀已修正（#819）。
- 替身補上 LibreOffice 存檔時「名稱加底線」的行為（`gm26` → `_gm26`，Excel 不接受像儲存格位址的名稱；#822）。
- 公式用到沒有定義的名稱時算成 `#NAME?` 並印出提醒，與 LibreOffice 相同，不再中止整本（#822）。
- 每週換價、軟體 AI 換價、MiniMax 建置、換價代理四個工作流程改由替身計算（#817）。切換前以 `publish=no` 試跑三次，抓到並修掉三個由輸入搬家帶進來的問題（#822、#823）。
- 程式計算產生的成品，公式文字保留建置程式原本寫的常數寫法（`0.670`、`1E-6`、17 位有效數字）；LibreOffice 存檔時會改寫成 `0.67`、`0.000001`、15 位。值相同。

### 輸入表 `textdb_inputs.py`（2026-12-12～13）
- `own(rows, 建置程式路徑)`：整份輸入清單交給輸入表；`own_row(row, 建置程式路徑)`：`inp()` 一列一列加的寫法。輸入表在建置程式同一層的 `data/inputs/in.csv`。
- 只接管原始碼裡寫成常數的列；其他列（讀上游、程式算出）原樣通過，匯出時記在 `program_fields`。
- `has_src2=False`：第 9 個元素不是第二來源（是備註、誘因或旗標）時用。
- `variant=True`：建置程式在跑「不是現行版」的變體（版本沿革逐項拆解）時，輸入表不套用（amd、nvidia、alab、salesforce）。
- 執行時被覆寫過的值（與原始碼常數不同，例如敏感度案例）保留，不被輸入表蓋回（kaori、vrt 曾因此讓敏感度表全部等於基準；#823）。
- 重新匯出：`TEXTDB_INPUTS_EXPORT=1` 跑一次建置。單位欄目前不由輸入表接管（改單位要改建置程式）。
- `program_fields` 列了 `low`／`value`／`high`／`tag`：建置程式在套用輸入表之後又改寫這一格（例：`fade_mA` 連到 PL 頁、`sbc_rev` 改成最近四季公式）。這些欄位不套用輸入表；輸入表裡的值是成品內容的副本，給人讀（2026-12-14，Gemini S01-818-01、A02-tsmc-01、A02-mediatek-01；46 個模型 159 個欄位；含 amd sbc_rev、tsmc beta_de 兩列的來源）。要讓輸入表真正擁有這一格：先刪掉建置程式裡的改寫，再把欄位從 `program_fields` 拿掉（各模型下次改版時做）。
- `check_inputs_vs_dist.py`：逐列對照輸入表與成品 In 頁（低、基準、高、標記）；範本寫法（`{pe_rng}` 對 `Val!C5:C9`）結構相同即視為一致，輸入表仍擁有。輸入表擁有的欄位不等於成品＝改了沒生效；由程式產生的欄位副本過時＝要更新。兩者都讓 `textdb-export-check` 失敗；`--fix` 把差異改成成品內容並標為由程式產生（不改成品）。不查：每週換價掛鉤換過的格、範本寫法（`«…»`、`{…}` 等）、只差數字寫法或 `$`、來源欄（多數建置程式把網址改寫成短標籤）、沒有 In 頁的模型（實體 AI 五條線、MiniMax）。
- 未搬：chip_bridge（每列兩組低／基準／高，欄位不同）。tesla 2026-12-19 已搬：In 頁輸入 `physical_ai/tesla/data/inputs/in.csv`，原檔引擎底稿改存文字檔 `physical_ai/tesla/data/base/`（`base_text.py`）。
- OpenAI、Anthropic、智譜（2026-12-19）：欄位多於 In 頁格式，另用 `rows_csv.py`（型別無損的通用列格式），輸入在各模型 `data/inputs/*.csv`；建置不再讀前一版 xlsx。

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
