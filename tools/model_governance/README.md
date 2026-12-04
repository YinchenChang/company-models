# tools/model_governance — 個股模型治理核對

起因：2026-11-09 SpaceX v0.2.5 驗收報告（M1 Sens 失同步、M8 標記混用）。原則見 `docs/plan/個股模型原則_命題加營收分部.md` 第 10 節。

`python3 tools/model_governance/check_governance.py <重算後 xlsx> [--html <成品 html>]`

| 檢查 | 失敗條件 |
|---|---|
| build_id | Sens 頁無「build_id」列；README!A1 或 HTML 不含同一字串 |
| 模型狀態 | Sens 頁「模型狀態」不是 CURRENT |
| 單一標記 | In 頁 G 欄、Q 頁「標記」欄不是 Verified／Interested-party／Analogy／Assumed／Derived／— 之一；來源以「…；Derived）」或「…；Interested-party）」結尾卻標 Verified |
| 來源誘因 | 沒有「來源誘因」欄，或 Interested-party 列該欄空白 |

已套用：SpaceX v0.2.6。其他個股於下次改版時加入建置腳本（做法照 `spacex/build_spacex.py` 的 `BUILD_ID`、`norm_tag`、Sens 指紋三段）。

## 展示層數字一致性（原則第 10 節第 51 條；2026-11-11 起，首例 NVIDIA v0.3.5）

`python3 tools/model_governance/check_display.py <公司資料夾>`（或 `check_governance.py <xlsx> --html <html> --display <公司資料夾>`）

| 檢查 | 失敗條件 |
|---|---|
| README 頁 | 關鍵數字（`display_check.json` 的 items：目標價、上檔空間、EPS、倍數等）的格式化值未出現在非沿革列；pattern 擷取到與來源儲存格不同的數字（手寫舊數字） |
| HTML | 指向來源儲存格的數字 data-v 與來源不同；關鍵數字未出現；HTML 內 README 頁文字與 xlsx 快取值不同 |
| repo README.md | 版本表（`<!-- version-table: … -->` 標記）與成品重算不一致；沒有以目前 dist 成品為最後一欄的版本表 |

版本表由 `python3 tools/model_governance/version_table.py <公司資料夾> --update` 從 dist（及 `_待刪除/`）的成品產生，不手寫。設定檔 `<公司>/display_check.json`（items、history_re、table_rows）。其他個股於下次改版時加入。

## 收支關卡評等檢查（原則第 10 節第 63 條）

`python3 tools/model_governance/check_rating_gate.py <成品.xlsx>`：基準情境收支合計為負而「投資建議」為買進或強力買進時失敗（應為「收支不足」）；沒有「收支關卡」列的模型回報「不適用」。`--map markets/invest_map/dist/data.json` 盤點地圖判定關卡不通過、估值評等卻為買進以上的公司。新建與改版的個股模型在建置腳本內必跑。

## 核對列與錯誤值掃描（2026-11-20 起；CI `zero-rows-check`）

`python3 tools/model_governance/check_zero_rows.py --all --baseline tools/model_governance/zero_rows_baseline.json`

| 檢查 | 失敗條件 |
|---|---|
| 核對列 | 標籤含「應為 0」的列（或「應為 0」節標題下以「核對：」「檢查：」開頭的列）有數值的絕對值超過容差（預設 0.005；標籤寫明「捨入」者 0.2） |
| 錯誤值 | 任何工作表出現 `#REF!`、`#NAME?`、`#VALUE!`、`#DIV/0!`、`#N/A`、`#NUM!`、`#NULL!` 或 `Err:` |

不判的列：以「差額」開頭（刻意揭露）、「應接近 0」（逆向 DCF 搜尋殘差）、只有部分欄或部分情境應為 0、Sens 頁。

基準清單是已知待修項目，只減不增。寫新的核對列時，請讓標籤含「應為 0」，並用具名輸入或來源常數產生核對式，不要手寫會過期的數字（起因見 `docs/reports/20261120_核對列掃描與查因.md`）。

容差：標籤寫「捨入」或「四捨五入」的列用 `--tol-round`；標籤寫明數字（例：「四捨五入差 < 0.01」）時用標籤的數字（2026-11-20 第二波 W2-3）。

淨現金核對列的寫法：建置腳本存檔前呼叫 `tools/fcff_dcf.py` 的 `sync_nc_check(wb)`，核對式由 In 頁 `cash_v`、`inv_v`、`debt_v`、`lease_v`、`mi_v` 當下的內容產生（台積電、智邦、Astera Labs 已改；其餘模型仍是 `write_checks(nc_bs=…)` 的手寫數字，改版時一併換）。

## 公式格快取值檢查（`check_cached_values.py`；2026-11-20 第二波 W2-6）

`python3 tools/model_governance/check_cached_values.py --all`（CI `zero-rows-check` 的第二步）

成品的公式格沒有快取值即失敗。openpyxl 直接寫出的檔沒有計算結果；存進 `dist/` 前要經 LibreOffice 重算。直接由腳本存檔的活頁簿（兩本地圖活頁簿）在存檔後呼叫 `tools/xlsx_recalc.py` 的 `recalc_inplace(路徑)`。公式重算後回傳空字串的格不算失敗。

## 其他檢查遇到不適用的檔案時（2026-11-20 第二波 W2-7、W2-9）

| 檢查 | 情況 | 行為 |
|---|---|---|
| `check_display.py` | `dist/` 內不是剛好一個 xlsx、找不到 README.md | 回報失敗項目，不丟例外 |
| `check_display.py`、`version_table.py` | README 版本表引用的舊成品已不在工作樹（`dist/` 只留現行版） | 該欄凍結：沿用 README 既有文字，只檢查還在樹上的欄；整張表都不在時略過並列出數量 |
| `check_display.py` | 路徑分隔符 | 一律以「/」比對，Windows 上也對得上 |
| `check_governance.py` | 活頁簿沒有 In 頁（OpenAI、Anthropic、MiniMax、智譜的模型商結構） | 回報「不適用」，結束碼 0 |

## 舊範本治理項目共用補齊函式（`stamp_governance.py`；外部稽核優化 W3-6，2026-11-23）

建置腳本在 `wb.save()` 之前呼叫 `stamp_governance.apply(wb, here, slug, ver, snapshot_tp=None, sens_keys=None, exempt=None)`，一次補上 `check_governance.py` 檢查的四項與 Sens 鍵：

| 項目 | 做法 |
|---|---|
| build_id | `<slug>-v<版號>-<公司資料夾內建置腳本、後處理補丁與資料 json 的雜湊>`；寫在 Sens 頁底與 README!A1 末尾。HTML 由 `tools/company_html/build_company_html.py` 頁尾自動帶出（內文沒有同一字串時） |
| 模型狀態 | Sens 頁底「輸入指紋」：In 頁低／基準／高欄的手填數字（不含公式格）加權加總，建置時寫死一份、活頁簿內即時重算一份，不同即 STALE；有整本重算快照的模型再比加權目標價 |
| 單一主要標記、來源誘因欄 | 混標改成一個主要標記（取最近一期那一段；有公司指引時取 Interested-party），原混標文字寫進來源誘因欄；可用 `tag_override` 逐列指定 |
| Sens 鍵 | 估值參數表的鍵附到 B 欄（設定）文字後；`sens_keys` 補整本重算快照等案例列的鍵；`exempt` 寫豁免句（理由由各家負責人提供） |

只新增列、欄與文字，不動既有數值格。已套用：Coherent、旺矽（試作）。盤點與逐家狀況見 `docs/reports/20261123_W3-6_治理項目盤點.md`；盤點腳本 `tools/audit_w3_agent/inventory.py`。

## Excel 具名範圍相容（2026-12-03；Gemini G-T07、G-A01 第 06–10 批）

Microsoft Excel 把「像儲存格位址」的名稱當成位址：A1 形（`vr26`、`nim10`、`pub27`，1–3 個字母接數字）重算歸零；R1C1 形（`r32_A`、`c26_tel`，R 或 C 緊接數字）開檔觸發修復、公式被改成固定值。LibreOffice 不會報錯，所以建置時看不到。

- 檢查：`python3 tools/model_governance/excel_names.py --check --all`（CI `zero-rows-check` 同一步驟；本專案全部現行 dist 與 `*/model/`，不含 `software_ai/`、`physical_ai/`）。
- 修正：`python3 tools/model_governance/excel_names.py --fix <成品.xlsx>`：名稱前加底線（`vr26` → `_vr26`，與 LibreOffice 26.2 自動改名一致），公式同步改；只改 XML，快取值一字不動。
- `siliconomics/tools/cascade.sh`（含每週換價）在 LibreOffice 重算後自動 `--fix`。**不經 cascade 建置的模型（雲端大廠、模型商、手動建置）存進 dist 前要跑 `--fix`。** 建置腳本裡的舊名稱可以不改；新寫的名稱請避開上述兩種形狀（例如用 `vr_26`）。
- 首次全庫修正：58 檔（含 Siliconomics v0.22、NVIDIA v0.3.16、NAND 與設備市場模型）。驗證：修正前後逐格快取值差異 0；修正後以 LibreOffice 重算再比對原檔，差異 0（名稱全數解析）；Siliconomics 快照與狀態檔 sha256 重匯；個股 HTML 只有雜湊指紋改變。

## 上游快照版本檢查（2026-12-04）
- `python3 tools/model_governance/check_upstream_snapshot.py`（CI `zero-rows-check` 的一個步驟）：建置程式裡寫的 `wattonomics_snapshot_v<版>.json` 必須等於 `wattonomics/data/CURRENT_SNAPSHOT`。
- 起因：Wattonomics v0.3.7–v0.3.9 升版時 Vertiv、ABB 沒有同輪重建，成品停在 v0.3.6（Gemini G-A01 第 11、12 批）。
- 已知落後、待 S1／L2 線下次改版處理的 18 個檔案（含讀 `wattonomics_c0_v*.json` 摘錄檔者）列在 `upstream_snapshot_baseline.json`（只減不增）。`--list` 列出全部讀快照的程式與狀態。
- Wattonomics 升版的 PR 會改 `CURRENT_SNAPSHOT`，本檢查隨即失敗，直到 Vertiv、ABB 等直接讀快照進模型的建置程式改讀新版並重建。
- 限制：只認程式裡寫出的字面檔名；不查成品是否已重建；清單只減不增靠審查。
- 範圍不含 `software_ai/`、`physical_ai/`；Tokenomics 快照（各公司 `data/tokenomics_snapshot_*.json`、智譜 `TK_Link`）尚未納入。
