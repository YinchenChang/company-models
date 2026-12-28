# OpenAI 收支模型（company-models/openai）

> **2026-12-19 輸入改由 CSV 擁有、不再讀前一版 xlsx（優先於本檔其餘各節）**
> - 依據：規則檔《範圍_AI供應鏈》第 28 條（資料以 CSV 儲存、計算由程式執行；Excel 只是成品）。
> - 輸入的唯一來源：data/inputs/src.csv（SRC_OAI）、data/inputs/inp.csv（Inputs）；`builder/inputs_csv.py` 在 `v05_map.build_map()` 最後把每一列換成輸入表內容。格式見 `../tools/textdb/rows_csv.py`。改輸入一律改 CSV。
> - `builder/build.py` 的 `--base` 與「Excel 優先」（preserve.merge、restore_log）已移除：重建只讀輸入表、Tokenomics 快照（與上游模型成品），不讀本模型前一版 xlsx。隱藏頁 `_Defaults` 保留，只記錄本次寫入的輸入值。
> - 本檔其餘各節說「Excel 是唯一事實來源」「藍字由 Excel 擁有」「--base」之處，一律以此取代。重算由 `../tools/textdb` 的程式執行（`soffice` 替身）。

OpenAI 收支模型（v0.6，建置中）。2026-10-07 由 `YinchenChang/openai-model`（`main@13c16f0`，停用）搬入本資料夾；以下指令都在 `openai/` 內執行。交接檔：`docs/handoff/OpenAI_handoff.md`；進度：`docs/reports/20261007_openai_進度.md`。命題：OpenAI 每 VR 等值 GW 的營收能否覆蓋每 GW 全成本；若不能，缺口由誰、以什麼條件融資。FY2025–FY2030，曆年制。

- Excel 為唯一計算引擎：`model/CURRENT` 指向現行檔。
- 工作規範見 `CLAUDE.md`；工作單見 `docs/workorders/`；每包報告見 `docs/reports/`；版本紀錄見 `CHANGELOG.md`。
- 本地建置：`pip install -r requirements-dev.txt`；`python3 builder/build.py --tk-dir <Tokenomics> --out model/<檔名>.xlsx --base model/<現行>.xlsx`；測試 `python3 -m pytest tests/parity`。
- 需要 LibreOffice Calc（Ubuntu：`apt-get install -y --no-install-recommends libreoffice-calc-nogui`）。

## v0.6.10：付給 Oracle 的錢照交付速度（2026-12-28）

2027 年付款 60 → 26.4、供給 4.5 → 1.98 GW（INP_322–327）；2027 年自由現金流 −116.0 → −82.4（十億美元）。報告 `docs/reports/20261228_v0.6.10.md`。

## v0.6.9：牌價年跌幅改用有依據的估計（2026-12-26）

牌價年變動率 −30%／−40% → −9%（−20%～+5%）。營收與自由現金流不變，因為價格彈性合計假設為 −1；詳見 `CHANGELOG.md`。

## v0.6.8：Tokenomics 來源改讀文字資料庫名稱快照

**依據：** 工作單 `docs/workorders/20261213_openai_v0.6.8_TK切換文字資料庫.md`。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout> --tk-source snapshot --out model/20261213_OpenAI_v0.6.8.xlsx --base model/archive/20261212_OpenAI_v0.6.7.xlsx --date 2026-12-13`。TK_Link 值改取自 `data/results/names_snapshot.json`；公式邏輯與公司財務輸入不變。Checks C166／C167／C178 為 WARN 等級（證據檔待以新 TK 值重做），詳見 `docs/reports/20261213_v0.6.8.md`。

## v0.6.7：2026 Q3 實績與 11 月落後內部目標（只登錄與對照，基準不改）

**依據：** 工作單 `docs/workorders/20261212_openai_v0.6.7_Q3實績與Q4落後內部目標.md`（WSJ 2026-12-11 報導與財務長 2026-11-10 受訪）。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout@8309fdb> --out model/20261212_OpenAI_v0.6.7.xlsx --base model/archive/20261115_OpenAI_v0.6.6.xlsx --date 2026-12-12 --tk-date 2026-10-29`（TK_Link 仍為 Tokenomics v21.7 快照，逐格不變）。

- SRC_OAI 新增 12 列（SRC_OAI_149–160：第三季營收與企業／消費組成、11 月底年化營收、11 月月增率、落後內部目標的各項比例），Inputs 新增 1 列（INP_321：12 月月營收月增率假設）；全部只對照，不回饋基準。
- Revenue 新增第九節 R53–R61（FY2026 實績推估＝Q1＋Q2＋Q3＋以 11 月底年化營收推算的 Q4；對模型總額、管理層目標、企業端占比、FY2027 倍數的對照；基準／低／高在 E／F／G 欄）；R41 標籤加註「v0.6.7 起以 R57 為準」。Checks 新增 C185、C186（C186 超過 5% 為 WARN）。
- 既有計算頁數值與 v0.6.6 逐格相同（`tools/xlsx_diff.py`）；差異只在 README、SRC_OAI／Inputs 新列、Revenue 第九節與 R41 標籤、Checks、隱藏頁 `_Defaults`，以及 Coord 三格來源說明文字（Wattonomics 現行快照已是 v0.3.9，數值不變）。
- HTML：收支頁第③節新增 2026 全年對實績的對照段落，版本要點加一條。

## v0.6.6：Coord 改讀 Wattonomics v0.3.5（營業現金流對照改 F06）

**依據：** Wattonomics v0.3.5（#618，main `2debcc7`）②：OpenAI 在 Wattonomics 的營業現金流不再加回自有資本支出（`gocf_oai`＝本模型 Funding F06；SRC_GL_319 匯入 v0.6.5 dist）。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout@8309fdb> --out model/20261115_OpenAI_v0.6.6.xlsx --base model/archive/20261115_OpenAI_v0.6.5.xlsx --date 2026-11-15 --tk-date 2026-10-29`（Coord 頁隨 `../wattonomics/data/CURRENT_SNAPSHOT`＝`wattonomics_snapshot_v0.3.5.json`）。

- Coord B 節「營業現金流 2026–2030」：本模型側由「F06＋Cost 自有資本支出」改為 F06（`FND_FCF`），與 Wattonomics v0.3.5 同口徑；兩側 −39.42／−116.02／−134.88／−137.62／−131.91，差 0（殘差 < 1e-6，來自快照取 6 位小數）。v0.6.5 時兩側皆含自有資本支出（−19.42…−61.91），差亦為 0。
- 「Wattonomics 讀本模型的版本」改由快照 `gocf_oai` 出處自動帶出（v0.6.5 dist，commit `6f922c8`）；自有資本支出（20／30／45／60／70）、2025 年底現金 40 對照差 0。
- 追溯列重跑 `tools/coord/trace_wattonomics.py --player oai`（v0.3.5 xlsx）：Gap 列位移動，Interface 的 CapexAI 取 `Gap!G572＝IF(G571<>"",G567,G552)`，G571 是空字串常數，故取 G552（GW 法）＝0；其餘結論不變。C 節 T1 配置（Oracle→OpenAI 2026 年底 0.824）與 v0.3.2 相同，C0 判定（對帳中 0）不變。
- 其餘工作表數值與 v0.6.5 逐格相同（`tools/xlsx_diff.py`：差異只在 README 列位移與 Coord 頁）。未上市，無目標價與評等（不適用）。

## v0.6.5 三層協調（Coord 頁）：模型商（複製自 Anthropic v0.2.2）

**依據：** 三層基準協調規則 v1.4.2 C0 第 2 點（Andy 2026-11-14 17:40）；工作單 `docs/workorders/20261114_第二批13家_v1.3與三層協調.md`。數值計算頁逐格不變（與 v0.6.4 比對：既有計算頁 0 差異；只新增 Coord 頁、PL 頁、Checks 4 列、README 列位移）。TK_Link 仍為 Tokenomics v21.7（master 現為 v22.0，本輪不換快照）。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout@8309fdb> --out model/20261115_OpenAI_v0.6.5.xlsx --base model/archive/20261029_OpenAI_v0.6.4.xlsx --date 2026-11-15 --tk-date 2026-10-29`。

**Coord 頁（builder/p7.py；只列示，不被計算頁引用）：** A 參數；B 讀取層級（同源，不判定：Tokenomics v21.7；Wattonomics 讀本模型的自有資本支出、營業現金流、2025 年底現金，與本模型現值差皆為 0）；C 層級隱含值（Wattonomics T1 配置給 OpenAI 的年底 GW：2025 年底 0、2026 年底 0.824〔Oracle Abilene〕，2026 年平均 0.412 GW × Tokenomics L1_RevGW_PQ_VR200 49.5（36.2–78.5）＝CY2026 隱含營收 20.4）；D C0；E 層級之間（參考）。

**追溯 Wattonomics oai、usr_oai（tools/coord/trace_wattonomics.py＋人工確認）：** T1 配置為輸入列（Oracle 公告）；自建 GW 2025–2026 為 0、自建 AI 資本支出 2026 為 0；CapexAIModel 讀本模型 Cost（只進對照欄）；Interface 的 CapexAI 取 `IF(G475<>"",G471,G460)`，G475 是空字串常數故取 GW 法＝0（巢狀 IF 已人工確認）；營業現金流、期初現金讀本模型（影響資金缺口，不影響 GW）；usr_oai 只在 Matrix 對照列被讀取，不進計算。

**C0 判定（對帳中 0）：**
- 營收：2026 Q1 5.7＋Q2 6.7＝H1 12.4（SRC_OAI_004／005，公司告知投資人，二手轉載）對層級 20.4 × 6/12＝10.2（＋21.6%）；Q2×4＝26.8 對 20.4（＋31.4%）。**同源：** Tokenomics 的 m 由 OpenAI 營收校準，標「參考（同源校準）」、結論「無可比實績（層級值同源）」，不計入；機械判定欄另列（若不計同源為「對帳中」，僅供參考）。
- 在役算力：公司 CFO 揭露 2025 年底約 1.9 GW（SRC_OAI_090）對層級 T1 配置 0（Wattonomics 只計有逐站證據的配置，空白＝未分配，層級值為下界）：無可比實績；層級值 0，百分比無定義。建議 Wattonomics 端以公司揭露補 2025 年底配置（證據回饋 C5，非本輪判定）。
- 資本支出：OpenAI 無已發生資本支出揭露（計畫值不算）；層級自建 AI 資本支出 0；Wattonomics 的 20 為本模型回寫（同源）：無可比實績。
- 算力承諾：Oracle 4.5 GW（SRC_OAI_061）與 Wattonomics ctr_orcl_oai 4.5 讀同一份公司公告：無可比實績（層級讀同一份公告）。
- 不做兩讀數目標價（模型商，非硬體股）。

**HTML：** `tools/company_html/fundmodel_v2.py` 新增 `coord_c0_generic`（有 `COORD_C0` 才輸出；其他版本逐位元組不變，已以 v0.6.4 重建驗證）；對帳章新增三層協調表，數字全取自 xlsx。

**版面 v1.3（未上市、無市場價格；主控決定，Andy 授權照建議進行，2026-11-15）：** OpenAI 未上市，無市場價格與目標價，依 `docs/plan/個股HTML版面規格.md` J 節處理：估值章改為「估值：不適用（未上市、無市場價格）」（只列已到位融資 87 十億美元為參考，不給目標價與評等）；反向 DCF 章不適用；G、H 位置規定不適用；其餘章節照做。新增 `PL` 頁（builder/p8.py；FY2023–FY2030 標準損益表；歷史只放外流財報有揭露者：FY2024 營收、FY2025 營收／營業成本／營業費用／營業損失，其餘標「未揭露」，預測的其他收入至稅後淨利標「未建模」、EPS「不適用」；營業利益預測＝Cost 差額，Checks C183／C184 核對）；個股 HTML 由新版面生成器 `tools/company_html/fundmodel_v13u.py` 產生（profile `openai` 的 `layout="v13u"`）：命題、估值（不適用）、敏感度（對累計外部資金需求的案例長條圖）、損益（含圖）、驅動因子（分部營收推導：用戶×ARPU、token×單價，含圖）、資金／每 GW 收支／算力／回本比值（新增回本比值圖）、對帳（含 C0）、資料狀態。`check_layout_v13.py` 支援豁免（估值章帶 `data-unlisted`），OpenAI 個股頁全過（只剩 recon 章層級名稱的參數代號警告）；其他 68 份既有個股頁的檢查輸出與改動前逐字相同。

## v0.6.4：口徑一 Q2 GW 採 B／C 段、D2 推導式、衍生值移 Inputs（Tokenomics v21.7）
- 口徑一 Q2 季平均 GW 2.26（2.17–2.35）；`PxQ` 新增第 8.4 節（D2 推導式，候選因子）與第九節（Microsoft 10-Q 對照）；SRC_OAI_141–143 退役、改為 Inputs 公式列；`TK_Link` 改取 v21.7。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout@8309fdb> --out model/20261029_OpenAI_v0.6.4.xlsx --base model/archive/20261025_OpenAI_v0.6.3.xlsx --date 2026-10-29 --tk-date 2026-10-29`。範圍外變動比較：`python3 tools/diff_v064.py <v0.6.3> <v0.6.4>`。報告 `docs/reports/20261029_v0.6.4.md`。

## v0.6.3：PxQ 比值 2026 三口徑（Tokenomics v21.4）
- `PxQ` 頁 11 欄：2025 指數／線性 + 2026 口徑一（Q2 年化營收÷Q2 季平均 GW，主）／口徑二（FY2026 營收÷全年平均 GW）／口徑三（9 月底 run-rate÷年底 GW）× 低／基準／高；新增 Fairwater 六情境（第七節）與 GW 路線 token 帳（第八節）。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout> --out model/20261025_OpenAI_v0.6.3.xlsx --base model/archive/20261022_OpenAI_v0.6.2.xlsx --date 2026-10-25 --tk-date 2026-10-25`。報告 `docs/reports/20261025_v0.6.3.md`。

## v0.6.2：Tokenomics 同步 v19.0（單一快照）
- `TK_Link` 改取 Tokenomics master `model/CURRENT`（v19.0）；`TK_PxQ`／`TKQ_` 退役。建置只需一份 Tokenomics：`python3 builder/build.py --tk-dir <Tokenomics checkout> --out model/20261022_OpenAI_v0.6.2.xlsx --base model/archive/20261022_OpenAI_v0.6.1.xlsx --date 2026-10-22`。報告 `docs/reports/20261022_v0.6.2_TK同步.md`；歸因 `tools/tk_attribution.py`。（以下 v0.6.1 的 `TK_PxQ`／`--tk-pxq-dir` 說明為歷史紀錄。）

## v0.6.1：P×Q 與回本比值
- 新增 `PxQ` 頁與 `TK_PxQ`（Tokenomics v19.0 第二快照，具名範圍 `TKQ_`）；`TK_Link` 仍為 v5.26（63 名不變）。建置需兩份 Tokenomics：`python3 builder/build.py --tk-dir <v5.26 checkout> --tk-pxq-dir <v19.0 checkout> --out model/20261022_OpenAI_v0.6.1.xlsx --base model/archive/20261008_OpenAI_v0.6.xlsx --date 2026-10-22 --tk-date 2026-10-08`。
- 主輸出：比值＝實際 m×L ÷ 所需 m×L＝營收 ÷ 算力成本，2025（指數／線性內插）與 2026（2.5／3.0／3.5 GW）。規格（Andy 原話）見 `docs/handoff/OpenAI_handoff.md` 第 9 節；測試把關：`tests/parity/test_builder.py` 的 PxQ 引用白名單與 E6。
- 逐格比對工具：`python3 tools/diff_workbooks.py <舊版> <新版>`；對照 Excel：`tools/make_pxq_report.py`。
