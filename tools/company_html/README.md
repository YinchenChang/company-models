# tools/company_html — 公司模型 HTML 展示層

Excel 是計算事實的來源；HTML 只負責呈現，給 Andy 與投資處同事閱讀。每家公司一個 `html.json`，由共用產生器讀取 `dist/*.xlsx`（LibreOffice 重算後的值）輸出單一自含 HTML。

| 檔案 | 內容 |
|---|---|
| `build_company_html.py` | 產生器：`python3 tools/company_html/build_company_html.py <公司資料夾>`，輸出 `<公司>/dist/<xlsx 同名>.html`（版本號與 xlsx 相同） |
| `check_company_html.py` | 檢核（CI 的 `ai-semis-build` 執行）：重現性、抽數、無手寫數字、自含、結構 |
| `layout_check.py` | 版面檢查（Playwright／Chromium）：寬 1280 與 390 截圖，檢查無水平捲動、無空白圖；截圖不入 repo |

## 頁面七章（`html.json` 的 `sections` 須依此順序）

`thesis` 命題與核心問題 → `drivers` 驅動因子→推導量 → `pl` 三情境損益（表格＋折線圖）→ `valuation` 估值 → `recon` 對帳 → `sens` 敏感度 → `status` 資料狀態。

## `html.json` 格式

頂層：`company`、`ticker`、`thesis`（儲存格參照，取自 xlsx README 頁的命題）、`question`（核心問題，純文字）、`scenarios`（`[{key, name}]`）、`sections`。每章：`id`、`title`、可選 `intro`、`blocks`。

儲存格規格字串：`@工作表!儲存格[:範圍][,…][|格式]`，例如 `@PL!C5:G5|n0`。範圍在表格列內自動展開成多格；其他字串是純文字。格式碼：`n0–n3` 數字、`p0–p2` 百分比（值×100）、`sp0–sp2` 帶正負號百分比、`x1` 倍數、`yr` 年、`tag`（標記欄加底色）、空白＝依型別（文字原樣、數字通用）。`$version`、`$date`、`$sha`、`$xlsx` 是中繼資料（取自檔名與 xlsx 雜湊）。

區塊型別：`table`（`head`＋`rows`，或 `rowgen`：依工作表列號與欄產生，可用 `row_fmt` 逐列覆蓋格式；`collapse`＋`summary` 可摺疊）、`pl`（每個指標一張情境×年度表，`chart:true` 另畫折線圖）、`bars`（隱含價長條與現價標線）、`tornado`（敏感度長條，依絕對值排序）、`kv`、`note`、`list`、`h3`、`scan`（掃描指定工作表中含關鍵字，如「未找到」的儲存格）、`upstream`（掃描 In 頁引用的上游 `dist/*.xlsx`，列出 repo 內現況與上游標題）。

## 規格與檢核

- **不得手寫數字**：設定檔的文字除年度（FY／CY＋四位數）與日期外不得含阿拉伯數字，建置時即報錯；所有數字與標籤取自 xlsx，並帶 `data-ref="工作表!儲存格"`（滑鼠懸停顯示，或按頁首按鈕顯示在數字旁）。
- **抽數檢核**：每個數字（含圖上的點）的 `data-v` 與 xlsx 重算值相對誤差 < 1e-9；顯示字串與值的差在顯示精度內；文字標籤與儲存格文字完全相同。
- **重現性**：重跑兩次輸出逐位元組相同，且與已提交的 HTML 相同；因此 xlsx 或設定檔變動後，須重建 HTML 一併提交。
- **自含**：內嵌 CSS 與 inline SVG；無外部網址、無 JavaScript；風格比照 AI 半導體價值鏈儀表板（白底、青綠主色；Andy 2026-10-23 指定，不做深色模式）；手機（390）與桌機（1280）無水平捲動。
- **建置 commit 的替代**：HTML 無法寫入自己的 commit（寫入即改變 commit），且 squash 合併會改 hash。改記**來源 xlsx 的雜湊指紋**（內容決定、可重算）與上游成品清單。

## 版面固定規格（Andy 2026-11-05，於 SpaceX；完整規格 `docs/plan/個股HTML版面規格.md`）

- 命題分點（編號或項目符號），不寫成一段；重點觀察用白話寫（README 頁另設白話列，原 A3／A6–A8 保留給下游）。
- 驅動 → 推導對照表、版本要點是查核用，放頁尾附錄（摺疊）。
- 單一參數區間、校準與起始值、命題模組表**依業務性質分塊**（例：SpaceX＝發射／Starlink／xAI 算力／全公司），每塊列該業務用到的參數，塊內再分小組；有敏感度區間的參數直接顯示，其餘固定輸入摺疊。
- 說明文字延伸到頁面全寬（`wide_text: true`），減少行數。
- 投資建議放在第一章上方，全寬、大字、依建議著色（放空紅、買進青綠、中立金），並列兩個目標價：加權目標價（DCF 與 Comparable 加權，投資建議依此判定）與只看 Comparable 的目標價，各附上檔空間（頂層 `hero`）。
- 估值章：說明 → 目標價與現價長條圖 → 結論主要項目；DCF 的折現率（WACC、股權成本、稅後債務成本、RONIC、永續成長率）必須直接顯示、緊接在 DCF 彙總之前（Andy 2026-11-05 19:09），組成細項才摺疊；DCF 彙總、分部加總各只列約五條主要項目，其餘與折現率、同業倍數摺疊。
- 對帳章：每節只列主要對帳要點，其餘摺疊。
- 命題回覆：依模型計算逐一回答開頭的命題，答案文字由 xlsx 公式帶數字（Andy 2026-11-05 19:13）；**放在第一章命題清單正下方、預設摺疊**，讀者可先看結論或讀完再展開（Andy 19:22 改定；可選章節 `conclusion` 保留但 SpaceX 不用）。
- 敏感度章：龍捲風圖只顯示變動達兩位數百分比（絕對值 ≥ 10%）的案例，其餘摺疊。
- 產生器可選功能：表格 `rows` 內 `{"sub": "小標"}` 分組列；日期格（datetime）以 YYYY-MM-DD 文字標籤顯示、檢核比對同一格式（Microsoft v0.3.6 起）；`list` 的 `ordered: true` 編號；頂層 `wide_text`、`hero`（`rec`、`tiles`、`note`、`ai_note`〔v1.1，自用 AI 讀法 2 一行〕）；可選章節 `conclusion`（須在 `sens` 與 `status` 之間）。

- 可選節（2026-11-10）：`funding`（收支型個股的資金缺口與融資，須緊接 `thesis`）、`revdcf`（反向 DCF，須緊接 `valuation`）。首例 Oracle v0.5.0；未使用的公司輸出不變。

- 分區主題圖（2026-11-11，Andy 於 Anthropic 新版面後要求套到硬體個股；樣板 NVIDIA）：
  - `theme`：大圖（寬 900，手機可左右滑），放在章節開頭。`bars`（`stack: true` 堆疊，否則並列；每段 `name`、`y`、可選 `color`）＋`lines`（`axis: "r"` 用右軸、`fmt_r` 右軸格式、`dash`、`labels: true|"below"` 顯示數值）；`total` 指向 xlsx 合計列（產生器不自行加總）；`pad` 左軸上方留白倍數；`caption` 圖說。
  - `compare`：對照長條，每組自有尺度（`groups`：`name`、`fmt`、`items`〔`name`、`v`、`ref: true`＝指引或共識，灰色〕）。
  - 長條段（`rect.pt`）、折線點（`circle.pt`）、數值標籤（`text.x`）都帶 `data-ref`／`data-v`，檢核一併比對。
  - 只有用到這兩種區塊的公司才輸出額外 CSS，其餘公司 HTML 逐位元組不變。
  - 範例：NVIDIA（`nvidia/gen_html_json.py` 的 `_theme_blocks()`；四張：加速器市場金額與份額 → `drivers`；營收分部 × 三情境、毛利率 vs HBM 成本占比 → `pl`；FY2028 模型 vs 指引 vs 共識 → `recon`）；Andy 2026-11-12 認可）。

## 版面規格 v1.3 檢查（`check_layout_v13.py`）
`python3 tools/company_html/check_layout_v13.py <html>...`：依 `docs/plan/個股HTML版面規格.md` v1.3 檢查章節順序（命題→估值→敏感度→反向 DCF→損益→驅動→個別模組→對帳→資料狀態）、橫幅說明 ≤200 字且無參數代號、重點觀察 ≤5 點且 ≤750 字、標準損益表必備列與 3＋5 年、除反向 DCF／對帳／資料狀態外每章至少一張圖。v1.3 試作公司（Anthropic、CoreWeave、NVIDIA）必過；其餘公司下次改版套用後必過。

`--xlsx <xlsx>` 時加查 I 項（對帳中）。會計年度對應 `co_fy_lag`（FY 減 CY）：預設具名格旗標 1、Coord 頁旗標 0；會計年度與日曆年錯開者在 xlsx 宣告具名格 `co_fy_lag` 或 Coord 頁 A 欄「會計年度對應（FY 減 CY）」列（B 欄值），依賴的會計年度＝FY(t) 對 CY(t − co_fy_lag)＋延伸期一年（首例 Dell v0.2.6 設 1）。未宣告者判讀不變。

收支型個股的 v1.3 產生器：`fundmodel_v13.py`（profile 設 `layout="v13"` 時由 `fundmodel_v2.py` 呼叫；目前只有 Anthropic）。新增章節：反向 DCF（讀 xlsx `RevDCF` 頁 `RVD_*`：隱含 WACC、營收倍數、終值期營業利益率、Comparable 倍數；管理層目標反推摺疊）、敏感度（v1.3 H 節：讀 Val `VAL_SensPct` 的相對基準 % 與白話標籤）、損益（讀 xlsx `PL` 頁具名範圍 `PL_*`）、驅動因子（分部營收推導表＋圖、成本面）；重用圖表的 SVG 提示文字去掉具名範圍代號。

- 頂層 `"layout": "v1.3"`（可選，2026-11-14，首例 CoreWeave v5.0.2）：產生器與 `check_company_html.py` 改依 v1.3 章節順序檢查（`thesis → valuation → sens → revdcf → pl → drivers →` 個別模組 0 到多個（id 自訂）`→ recon → status`；函式 `v13_order_error`）。未設此鍵的公司沿用七章順序，輸出逐位元組不變。

- 頂層 `"unlisted": true`（可選，2026-11-29，AI實體應用 11-23 經 `交流/` 提出）：未上市、無市場價格的模型，估值章輸出 `<section id="valuation" data-unlisted="1">`（版面規格 J 節 a）；`check_layout_v13.py` 據此不檢查 G、H，估值章免圖，且開頭章節不含 `revdcf`（設此鍵的公司須自行拿掉 `revdcf` 章或改為個別模組）。只接受布林值 true；未設此鍵的公司輸出逐位元組不變。已上市但未建目標價的模型（J 節 b，`data-novaluation`）不適用此鍵。

## 橫幅的共用提示（外部稽核優化第三波，2026-11-23）
`render_hero` 會先呼叫 `hero_w3`，由 xlsx 判斷後自動加上以下內容，各家 `html.json` 不必改；判斷不成立時輸出與原本逐位元組相同。
- **未調整的 Comparable 格**（W3-1）：Val 頁有「Comparable 目標價（相對倍數調整後）」列，且橫幅某格的主值指向未調整的 Comparable 列時，該格標籤加「〔未調整，不進加權〕」，副值並列「相對倍數調整後（進加權）」的值；兩值相同（調整係數為一）時只在標籤說明。沒有調整後列的模型（Comparable 直接進加權）不動。
- **兩讀數評等不同**（W3-3）：Coord 頁「投資建議」列 B、C 欄的評等不同時，橫幅加一行 `.hero-flag`。
- **Comparable 單腿**（W3-8）：Val 頁「DCF 目標價（情境加權）」為零而加權目標價為正時，橫幅加一行 `.hero-flag`。
提示列用 `.hero-flag`，不是 `.hero-note`，不計入版面檢查的橫幅說明字數。
