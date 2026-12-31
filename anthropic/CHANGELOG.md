# CHANGELOG（Anthropic 收支模型）

每次同步記錄：Excel 版本、段別、commit 與變動摘要。

## A0 骨架（2026-10-08，Excel 尚無）
- 新增 `anthropic/`：CLAUDE.md、規格 r0（D1–D20）、共同規則、A1–A5 工作單、進度檔、交接檔；engine、tools、tests 基礎檔沿用 OpenAI v0.6（`claude/openai-s6-release` @ `e91df57`），待 A2 改寫。

## v0.1-A2 需求與營收（2026-10-08；Excel `model/20261008_Anthropic_v0.1.xlsx`）
- commit：`aa06cb2`（步驟 1 骨架）、`52d8dd5`（2 NonNV）、`7609b7c`（3 Inputs）、`691b46f`（4–6 Demand／Revenue／Checks）、`d9c6284`（7 測試與 CI）、`fd5db5b`（每任務 token 改取 Tokenomics）；報告提交見 PR #22 留言。
- 新建活頁簿 9 頁：README、SRC_ANT（379 列；新增 377–379；Derived 12 列：11 公式、1 保留報導值）、TK_Link（Tokenomics v5.26：63＋5 名＋NonNV 18 格）、OAI_Link（OpenAI v0.6 命題輸出 17 名）、Inputs（105 列；INP_067–069 退役）、Demand、Revenue、Checks（C01–C48）、_Defaults。
- 結果：2025 營收 4.60（校準差 0）；2026 48.73（半校準）；2030 總額 214.9、雲端平台抽成 18.1、淨額 196.8（$B）。
- 工具：`builder/build.py`（分段模組 a2／a3／a4）、`builder/a2.py`、`builder/oai_link.py`；`tools/check_tk_snapshot.py` 支援 NonNV 讀表；`tools/make_report_tables.py` 改寫；`tools/export_csv.py` 改 SRC_ANT；`engine/core.py` 檔名規則改 Anthropic。
- 測試：parity 19 情境、test_builder（E6、穩定 ID、OAI_Link 隔離、Derived 公式化）；54 項全過。CI：`.github/workflows/anthropic-parity.yml`（GitHub 帳號付款／用量上限，job 未啟動）。

## v0.1-A3 算力與成本（2026-10-08；Excel `model/20261008_Anthropic_v0.1.xlsx`，同檔名覆寫）
- 新增 `builder/a3.py`：Compute（加速器族 × 世代 9 族、逐合約供給 GW 10 份＋既有雲端＋自建、η、推論／研發 GW、容量上限、VR 等值、敏感度 A／B／C、對照列與機房租約）、Cost（逐合約實付、自建資本支出、供應商持有成本與雲端毛利、經濟口徑、非算力成本與股權報酬、推論／研發拆分、命題表、TK 單位成本參考、D22 對照、$518B 對帳）。
- Revenue `REV_CapFactor` 改接 Compute `CMP_CapFactor`（2025、2026 固定 1）；Inputs 佔位 INP_016 退役。Inputs 160 列（新增 INP_109–164）。TK_Link 加讀 Tokenomics Inputs 頁 PUE（`TK_PUE`、`_Lo`、`_Hi`；讀表，非具名）；`tools/check_tk_snapshot.py` 通用化讀表比對（OK 89）。
- Checks C49–C82；CHK_Errors＝0、CHK_Warnings＝0。parity 情境 27 個（A3 新增 10 個：合約價、η、產出比、人數成長、自建資本支出、PUE、Broadcom 5 GW＋爬坡、容量截頂、兩個 ERR 情境；移除 A2 的容量上限佔位情境 2 個）。
- 結果（$B；每 VR 等值 GW 為 $B/GW/年）：2030 供給 10.4 GW（VR 等值 7.7）、算力成本 90.8、全成本 110.3、營收淨額 196.8；每 VR 等值 GW 差額 2026 −6.5、2027 −5.2、2028 −2.9、2029 ＋5.1、2030 ＋11.2；覆蓋率 2030 1.79（OpenAI v0.6：−10.1、0.46）。

## v0.1 融資與反向（A4，2026-10-08；Excel `model/20261008_Anthropic_v0.1.xlsx`，同檔名覆寫）＝v0.1 模型完成
- commit：`07565be`（步驟 1–3）；完成報告與對照 Excel 的提交見 PR #22 留言。
- 新增 `builder/a4.py`：Funding（自由現金流、來源順序 D16 r1、已到位融資 $100B、條件式與 IPO、最低現金 D17、外部資金需求、情境 S1–S7、或有負債、回流對照 D18）、Reverse（管理層目標 → 倍數與反向資金，D19）；Cost 第十二–十五節（逐家合約總額對招股書、錨定招股書敏感度、機房租金敏感度、D22 量化）；`COST_PropGap_GW` 具名範圍。
- Inputs 175 列（新增 INP_165–179）。Checks C83–C105；CHK_Errors＝0、CHK_Warnings＝1（C89 逐家合約 WARN，AMD ×3.9，chat 端要求）。parity 情境 34 個（A4 新增 7）；`test_reverse_not_fed_back`、`test_named_outputs_v01`；基準 WARN 數改由 scenarios.yaml `base_warnings` 設定。
- 工具：`tools/sensitivity.py`（engine 重算 14 個驅動的區間端點）；`tools/make_report_tables.py --stage A4`（④A1–A4 預設彙總、⑤敏感度）；`builder/a2.py` 列鍵記號支援 F、X；`build.py` 加 Reverse 隔離掃描。
- 結果：累計外部資金需求 2026–2030＝0（無缺口年；只靠已到位融資的現金谷底 2028 年 $80.2B）；2030 年底現金 218.4；每 VR 等值 GW 差額不變（−6.5／−5.2／−2.9／＋5.1／＋11.2）。OpenAI v0.6：累計 442.8。反向（管理層舊目標、同一支出）累計 25.2。
- Tokenomics：CURRENT 仍為 v5.26（master 前進到 `70d859e`，只新增文件）；check_tk_snapshot OK 89。

## v0.1 成品（A5，2026-10-08；Excel `model/20261008_Anthropic_v0.1.xlsx` 未改動）
- commit：`5d08b70`（產生器、測試、dist、截圖、CI）、`210faf0`（命題與驅動對照表）、`82e88e7`（交接檔、根目錄 README）；成品報告提交見 PR #22 完成留言。
- `tools/build_html.py` 改寫為 Anthropic 版（9 節：結論、每 VR 等值 GW、營收結構與 run-rate 里程碑、算力與逐家合約對帳、現金與融資（含 S1–S7、回流對照）、三個關鍵驅動與「要成立必須」、與 OpenAI v0.6 並排、Andy 待審 5 項、資料與版本）；取位支援「頁!列 ID:欄」；`tools/html_scenarios.yaml` 20 個情境（含 TK NonNV 區間）；`tools/screenshot_html.py` 預設檔名改 v0.1。
- 成品：`dist/20261008_Anthropic收支模型_v0_1.html`（818 個可追溯數字、無外部資源）、`dist/20261008_Anthropic收支模型_v0_1.xlsx`（＝現行模型）；截圖 `docs/reports/img/20261008_v0.1_成品_*.png`。
- 測試：新增 `tests/test_html.py`（HTML＝engine 重算、無外部引用、dist xlsx＝現行模型、文字主張、單一驅動不產生外部資金需求）；`.github/workflows/anthropic-parity.yml` governance 加 HTML 測試一步。
- 文件：`docs/plan/20261008_Anthropic_命題與驅動對照表.md`；交接檔更新為 v0.1 完成；報告 `docs/reports/20261008_v0.1_成品.md`。

## v0.1.1 草擬 S-1 與 Q3 簡報更新（2026-10-21；Excel `model/20261021_Anthropic_v0.1.1.xlsx`；v0.1 移至 `model/archive/`）
- 依據：工作單 `docs/workorders/20261021_anthropic_v0.1.1_S1草稿更新.md`（patch 版，非新階段）。commit 見 PR 留言。
- 資料：SRC_ANT 409 列（新增 380–409，30 列；WSJ 草擬 S-1 轉述與 Q3 簡報，Interested-party）；`not_found` 新增 4 項（2026-06-30 現金、WSJ 逐字措辭、SemiAnalysis 第二來源、付款排程與股權報酬）。Inputs 182 列（新增 INP_180–186：u1_switch、q4_growth、u2_switch、spend_warn_threshold、lambda_end、neg_start_year、neg_term_years）。
- U1 2026 半年校準 D15 r2（H1 實際＋Q3 實際＋Q4＝Q3）：2026 營收 48.73→49.90。U2 Nscale＋Lambda 錨定 86（MW 比例分攤）。U3 逐家改對照 S-1、總額三口徑。U4 2026 算力支出對照（C116 WARN）。U5 D22 加 Q3 11%。U6 談判中 $150B 情境（Cost 第二十節、Funding S8）。U7 非現金 72 列示。U8 資料缺口。開關 INP_180／INP_182＝0 時輸出回到 v0.1。
- 結果：差額 2026–2030 −5.4／−4.9／−2.6／＋5.2／＋11.2；覆蓋率 2030 1.80；累計外部資金需求 0；現金谷底 84.2。CHK_Errors 0、CHK_Warnings 2（C89、C116）。
- 檔案：新增列皆附加在各頁尾，既有列編號不變。`engine/core.py` 檔名規則允許三段版號。`tools/build_html.py` 新增「①之二 v0.1.1 更新了什麼」，`tools/html_scenarios.yaml` 新增 3 情境（v010、only_u1、only_u2）。parity 新增 6 情境。報告 `docs/reports/20261021_v0.1.1.md` 與 `_對照.xlsx`。

## v0.1.2 Tokenomics 快照 v5.26 → v18.0（2026-10-21；Excel `model/20261021_Anthropic_v0.1.2.xlsx`；v0.1.1 移至 `model/archive/`）
- Tokenomics：master `868e2cc`，`20261021_Tokenomics_v18.0.xlsx`（SHA-256 `e654876e…`）；TK_Link 重讀同一份 68 名＋NonNV 18＋PUE 3，新增 14 個 v18.0 對照名稱（`L1_RevGW_PQ_VR200` 系列、`L1_TokGW_PaidPQ_VR200` 系列、`L1_TokLedger_2026Q2`、`L1_M`；只對照）。check_tk_snapshot：OK 103。
- 公式未改。η 0.888→0.527；供給 VR 等值 GW 2030 8.044→8.067；每 VR 等值 GW 差額 2026–2030 −5.446／−4.921／−2.648／＋5.185／＋11.172 → −5.365／−4.888／−2.633／＋5.166／＋11.139；覆蓋率 2030 1.804、累計外部資金需求 0、現金谷底 84.23 不變。
- 新增：Cost 第二十一節 K240–K255（TK P × Q 對照）、Checks C124–C126（info）、具名 `COST_TKPQ`／`COST_TKPQRatio`／`COST_TKTokLedger`；TK_Link C3 記錄 TK 檔案 SHA-256。說明文字更正 5 處（見報告③）。
- 測試：parity 情境 +2（ha、hb）；HTML 情境 +3（v011、only_tokgw、only_hold），v010／only_u1／only_u2 改為同時把 TK 回到 v5.26（spec `prev`）；期望值 formula_cells 5878、defined_names 1146、tk_values 82。
- 成品 `dist/20261021_Anthropic收支模型_v0_1_2.html／.xlsx`；v0.1.1 成品移至 `dist/_待刪除/`。報告 `docs/reports/20261021_v0.1.2.md`＋`_對照.xlsx`。

## v0.1.3 A 段（2026-10-22；Excel `model/20261022_Anthropic_v0.1.3.xlsx`；分支 `claude/anthropic-v0.1.3`，PR #69）
- 採納外部驗收報告（v0.1.2）：TK 快照改 v19.0（103 個值與 v18.0 相同）；U2 新法（chat 端更正公式：Nscale、Lambda 供給 GW 取揭露容量，付款路徑不變＝『最高 86』按 MW 比例的攤提；隱含每 GW 年付款 Nscale 19.3／Lambda 14.2／合計 17.1；Inputs `u2_method`＝INP_187）；資金三層（Funding 第十節）；持續擴張情境（Cost 第二十二、二十三節、Funding 第十一節；Inputs INP_188–194）；HTML 結論改條件式並新增「①之三」。
- 結果：每 VR 等值 GW 差額 2026–2030 −5.37／−4.91／−2.70／＋5.38／＋11.60（v0.1.2：−5.37／−4.89／−2.63／＋5.17／＋11.14）；覆蓋率 2030 1.80（不變）；營運自由現金流首次轉正 2029；三層累計外部資金需求 41.9／0／0；現金谷底 84.2（不變）。
- 公式格 6,543、具名範圍 1,243（A 段原記 6,550／1,240，B 段以 engine 實測更正）、Inputs 190、Checks 至 C142；CHK_Errors＝0、CHK_Warnings＝2。報告 `docs/reports/20261022_v0.1.3-A.md`。


## v0.1.3 B 段（2026-10-22；Excel `model/20261022_Anthropic_v0.1.3.xlsx` 同檔名重建；分支 `claude/anthropic-v0.1.3`，PR #69）
- 新增 `builder/a5.py`：**Bridge 頁**（Cost 之後；109 列；需求 → token → GW → 成本逐層；每列來源編號、2025–2030、標記；低／高＝2030 敏感度包絡或 2025 Inputs 區間；末節與 TK 對照）與 **EtaDiag 頁**（37 列；η（2025）＝計價口徑 f_P × 利用率 f_U × 工作負載組合 f_W × 未解釋殘差；並列 TK L1_Gap*）。兩頁唯讀，不被計算頁引用（Checks e1_iso；`test_bridge_not_fed_back`）；η 的值不變。
- TK_Link 尾端 +23 名（IF_UtilActual 含低高、L1_TokGW_PaidCap_VR200、B4_MixPaid、L1_Gap{Prompt,SpendBasis,ISL,Util,Product,Unexplained} 各含低高），只供 EtaDiag；`check_tk_snapshot`：OK 126。Checks C143–C152（5 個 OK 類、5 個 info）；具名範圍 +29（TK 23、ETA_ 6）。
- 既有頁（Inputs、Demand、Revenue、Funding、Reverse）對 v0.1.2 逐格比對 0 差異；Compute、Cost 的差異全為 U2 新法鏈（A 段）；`u2_method`＝0 時與 v0.1.2 逐格相同（僅 5 格說明文字）。公式格 6,543 → 7,231；具名範圍 1,243 → 1,272；Inputs 190（不變）。
- `anthropic/CLAUDE.md` 新增第 8 節：公開 S-1／經審計資料出現時的替換程序。
- 成品：`tools/build_html.py`「①之三」改名「v0.1.3 更新了什麼」並加 η 拆解、Bridge 逐層對照（HTML 1,134 個數字）；`tools/read_html_screen.py`（Playwright 逐節讀畫面並截圖，桌機 1280／手機 390，無水平捲動、無外部請求、畫面文字與 data-v 0 不符）；`dist/20261022_Anthropic收支模型_v0_1_3.html／.xlsx`。
- 報告 `docs/reports/20261022_v0.1.3.md`＋`_對照.xlsx`（`tools/make_report_v013b.py`）。

## v0.1.4 Tokenomics v19.1 同步、η 診斷補充（2026-10-22；Excel `model/20261022_Anthropic_v0.1.4.xlsx`；v0.1.3 移至 `model/archive/`；分支 `claude/anthropic-v0.1.3`，PR #69）
- 工作單 `docs/workorders/20261022_anthropic_v0.1.4_TK19.1.md`。commit 見 git log「Anthropic v0.1.4 步驟 1–6」。
- TK 快照 v19.0 → v19.1（master `c2ecb71`）：39 個名稱值變動（check_tk_snapshot 重建後 OK 126、DIFF 0）；僅 `IF_TokGW_Luna` 進計算（Compute）；其餘為參考列、診斷或僅快照。命題輸出與 v0.1.3 逐位相同；η 0.52730 → 0.52543，有效推論 GW 2030 ＋0.0043、研發 GW −0.0043。
- 新列（皆在尾端）：TK_Link ＋`IF_ProdDerate`；EtaDiag 第七節 E38–E47（`ETA_fU_Prod`、`ETA_Prod2`、`ETA_Resid2`）；Checks C153–C156。具名範圍 1,272 → 1,276、公式格 7,231 → 7,256。η 值不因診斷改變。
- 刪除 `dist/_待刪除/` 與 v0.1.3 dist 檔；HTML「①之三」前端加 v0.1.4 摘要、逐群拆解表、η 各版本小表；`tools/html_scenarios.yaml` 加 `tk19_*` 群組與 `v013`、`v14_only_luna`、`v14_only_rest` 情境（舊情境加 `tk19_back` 以保持當時數字）。
- 測試：`tests/parity/scenarios.yaml` 預期值（formula_cells 7,256、defined_names 1,276、tk_values 105）；`test_builder` 新增 `test_eta_prod_derate_section`，η 預期值改 0.525427732668394。報告 `docs/reports/20261022_v0.1.4.md`；工具 `tools/make_report_v014.py`。

## v0.1.5 Tokenomics v21.2 同步（2026-10-24；Excel `model/20261024_Anthropic_v0.1.5.xlsx`；v0.1.4 移至 `model/archive/`；分支 `claude/anthropic-v0.1.5`）
- 工作單 `docs/workorders/20261024_anthropic_v0.1.5_TK21.2.md`。commit 見 git log「anthropic v0.1.5 步驟 1–5」。
- TK 快照 v19.1 → v21.2（master `45ce1ca`；計價倍數 AL_SpendBasis 0.85 → 1.8）：127 個值中 10 個變動（`L1_TokLedger_2026Q2`、`L1_GapSpendBasis`／`GapProduct`／`GapUnexplained` 各含低高）；重建後 check_tk_snapshot OK 127。全部只進對照列（Cost E272／E279、Bridge E123、EtaDiag D–F38／41／42／56–58、Checks C130／C159）；命題輸出、η、資金、擴張與 v0.1.4 逐位相同。
- 說明文字：a4 `c2_tkled`、a5 第八節標題不再寫死「約 6.26」；README 加「v0.1.5 更新」。公式、具名範圍數、公式格數不變。
- HTML：「①之三」改名 v0.1.3＋v0.1.4＋v0.1.5，前端加 v0.1.5 摘要與 10 名稱新舊值表；η 各版本小表加 v0.1.4（v19.1）、v0.1.5（v21.2）欄；`tools/html_scenarios.yaml` 加 `tk14_back`、`v014`。dist 改 `20261024_Anthropic收支模型_v0_1_5.html／.xlsx`，v0.1.4 dist 檔已 git rm。
- 報告 `docs/reports/20261024_v0.1.5.md`＋`_對照.xlsx`（`tools/make_report_v015.py`）。

## v0.1.6 正式公開 S-1（2026-10-31；Excel `model/20261031_Anthropic_v0.1.6.xlsx`；v0.1.5 移至 `model/archive/`；分支 `claude/anthropic-v0.1.6`）
- 工作單 `docs/workorders/20261031_anthropic_v0.1.6_S1正式版.md`。commit 見 git log「anthropic v0.1.6 步驟 1–4」。
- W1：SRC_ANT_410–464（55 列；Anthropic, PBC Form S-1，2026-10-26，CIK 0002130357）。年度／上半年營收、算力與基礎設施費用、營業損益、6-30 現金、NRR 直讀 S-1（Verified；期中未經查核）；季度、Note 8 營收成本、營業現金流、承諾三段、逐家金額、集中度經二手轉載（Interested-party；sec.gov 擋自動工具）。草擬版 31 列只在備註註明對應正式列，值不改。not_found +5。
- W2：Revenue h1act 改讀正式 S-1 上半年 16.286（Inputs INP_195 `s1f_switch`；0＝v0.1.5 逐格重現）；INP_196 `s1f_warn_threshold`（5%）。2026 營收 49.900 → 49.886；每 VR 等值 GW 差額 2026–2030 −5.377／−4.915／−2.702／＋5.373／＋11.595（v0.1.5：−5.365／−4.910／−2.698／＋5.379／＋11.602）；覆蓋率 2030 1.804；累計外部資金需求 0；現金谷底 84.16。
- W3：`builder/a6.py` Cost 第二十四節（K281–K332；只對照，Checks f1_iso＝0）：(a) S-1 上半年算力費用 8.945 vs 模型合約實付折半 +44%、含自建 +137%；自建資本支出為 S-1 年化資本支出 17.3 倍；(b) 營收成本 2.773 vs 模型 2025 推論 3.23（−14%）；(c) η_2026H1＝0.604（基準 0.525 不改）、B 情境對差額與覆蓋率影響 0；(d) 承諾三段 832.0 vs 模型新合約 598.3（−28%）。Checks C157–C181。
- 規模：公式格 7,609、具名範圍 1,358、SRC_ANT 464、Inputs 192；CHK_Errors 0、CHK_Warnings 2。parity 情境 +4（ia–id）；test_builder +2。
- HTML：新增「①之四 v0.1.6 更新了什麼」；⑦ OpenAI 並排加 2026 每 GW 營收（42.58 vs OAI_Link v0.6 23.66；OpenAI v0.6.4 為 21.89，文字並列）；`tools/html_scenarios.yaml` 加 `s1f_off` 群組與 `v015`，歷史情境加 `s1f_off`。dist 改 `20261031_Anthropic收支模型_v0_1_6.html／.xlsx`（v0.1.5 dist git rm）。
- 報告 `docs/reports/20261031_v0.1.6.md`＋`_對照.xlsx`（`tools/make_report_v016.py`）。

## v0.1.6 HTML 版面（2026-10-31；Excel 不變 `model/20261031_Anthropic_v0.1.6.xlsx`）
- 依 Andy 10-31 指示：一頁摘要 ① 命題與一句話結論之後直接接 ② 圖；①之二～①之四（各版更新紀錄）移到頁尾（⑨ 之後），前加一行說明。只改 `tools/build_html.py` 段落順序；重建後各段 HTML 與前版逐字相同（只有順序與新增說明行不同），`tests/test_html.py` 6 項通過。

## v0.1.7 正式 S-1 全面套用＋自建資本支出改 GW 法＋快照同步（2026-10-31；Excel `model/20261031_Anthropic_v0.1.7.xlsx`；v0.1.6 移至 `model/archive/`；分支 `claude/anthropic-v0.1.7`）
- 工作單 `docs/workorders/20261031_anthropic_v0.1.7_S1全面套用.md`。commit 見 git log「anthropic v0.1.7 步驟 1–3」。每項都有 Inputs 開關（0＝v0.1.6 口徑）；四個開關設 0 且 TK 回 v21.2 時 Demand～Reverse 與 v0.1.6 逐格相同（`test_v017_switches_off_reproduce_v016`）。
- W1（INP_197 `s1f_commit_switch`）：Google 114.5、Amazon 110.0、Microsoft 44.9、Broadcom 161.2（容量維持 3.5 GW）、Nscale 44.6、Lambda 41.3 改讀正式 S-1；SpaceX 沿用月費（上限 120.5 只作區間，INP_200 可切換）；AMD 維持 GW 型。S-1 三段 832 − 模型逐家 573.3（不含 AMD）＝未歸屬餘額 258.7，以通用合約價（VR200 族）換 GW、2027–2033 平均（INP_198–199；快 2027–2031／慢 2028–2036）。Google 額外 TPU 125–150 只作情境（INP_201–203）。
- W2（INP_204 `own_capex_method`）：自建資本支出＝自建 GW 增量（Wattonomics v0.1.7：各年 0；INP_205–210）× TK IF_CapexIT＋IF_CapexFacility（廠房 lag 18 個月，INP_211）；Fluidstack $50B 不另計。TK_Link 新增 IF_CapexIT、IF_CapexFacility。
- W3（INP_212）：2025 校準 4.585／7.326（SRC_ANT_412、424）；η 重校。W4（INP_213–214）：2026 非算力成本＝S-1（上半年＋Q2 × 2）的營收 − 算力與基礎設施 − 營業損益，扣平台抽成與股權報酬＝10.79（v0.1.6 算法 5.94，+82%；**首版**，核對後改 11.75、+98%，見下方）。W5：TK v21.7（master `90f7deb`；29 值變動，TPU v7／Trainium3 持有比下降使 η 0.5254→0.4676）、OAI_Link 改 OpenAI v0.6.4。W6：Amazon 2026 流入 10.0 與 10-Q 一致，不改（Funding 第十二節）。
- **首版（核對前，已被下方「核對後修正」取代）**結果（$B/GW/年）：每 VR 等值 GW 差額 2026–2030 +4.708／−6.938／−5.504／−1.300／+3.092（v0.1.6：−5.377／−4.915／−2.702／+5.373／+11.595）；覆蓋率 2030 1.195；累計外部資金需求 0；現金谷底 17.57（2029）。不進基準（W1 關閉）：+4.978／−2.545／−1.411／+4.495／+10.845、谷底 116.35。
- 新列：Compute 第十六節、Cost 第二十五節、Funding 第十二節、Checks C182–C192、Inputs INP_197–214；Cost 合約總額、U2 錨定、每人年成本 2026、Revenue 2025 校準等改式。builder：`a7.py`；列鍵記號延後解析（a2）＋build.py 終檢。首版規模：公式格 7,774、具名範圍 1,394、Inputs 210（核對後：7,838、1,409、213；Checks C01–C197）；CHK_Errors 0、CHK_Warnings 4（C54、C69、C70、C89）。
- 測試：parity 情境 +9（je–jm）；test_builder +4；test_html 敘述主張改寫。HTML：新增「①之五」（頁尾紀錄區最前；瀑布、兩讀、逐家、W2–W6、替代讀法）、①～⑨ 依新結果改寫，①之二～①之四以 v0.1.6 當時輸出呈現（情境 v016）；`tools/html_scenarios.yaml` 新增 v0.1.7 開關群組與 `tk16_back`（prev16），歷史情境加上這些群組。dist 改 v0_1_7（v0.1.6 dist git rm）。
- 報告 `docs/reports/20261031_v0.1.7.md`＋`_對照.xlsx`（`tools/make_report_v017.py`）。
- **核對後修正（2026-11-01；獨立核對「有條件通過」）**：「不進基準」讀法改 W1、W2 皆關（只關 W1 保留為說明列）；AMD 未改讀 S-1（表 1 改部分完成），新增 INP_215 AMD＝20 情境；W4 下半年改與營收同期（INP_216，Q3 隱含、Q4＝Q3）、股權報酬以 S-1「調整後 − GAAP 營業損益」代理（INP_217；SRC_ANT_465–471）；新增 `COST_GapPosSustainYear`、`FND_FCFPosSustainYear`、6-30 現金對照 `FND_Cash0630Gap`。結果：差額 2026–2030 +2.66／−7.36／−5.89／−1.74／+2.60、覆蓋率 2030 1.159、**累計外部資金需求 1.19（首次 2029）**、谷底 11.86；「不進基準」（W1、W2 皆關）谷底 62.51。W4＝11.75（+98%）。規模：公式格 7,838、具名範圍 1,409、Inputs 213、SRC_ANT 471、Checks C01–C197。parity 情境 +3（jn–jp），共 60。

## v0.1.7.1 正式 S-1 原文落地＋已到位融資更正（2026-11-02；Excel `model/20261102_Anthropic_v0.1.7.1.xlsx`；v0.1.7 移至 `model/archive/`；分支 `claude/anthropic-v0.1.7.1`）
- 工作單 `docs/workorders/20261102_anthropic_v0.1.7.1_S1原文落地.md`（V1–V6）；依據 chat 端 2026-11-02 SEC 原文核對（`docs/reports/20261102_S1原文核對.md`）。commit 見 git log「anthropic v0.1.7.1 步驟 1–3」。
- V1：S-1 二手轉載 46 列改 Verified（party、url、source、retrieved、備註加原文位置；原二手來源移入備註）；SRC_ANT_421 只改備註；446／445／459 出處更正；427–431 改原文精度（只對照列）。
- V2（基準變動）：新增 SRC_ANT_472–481、487（特別股發行收入 110.432、Series G 30.2、Series G-2 15.0〔Google 38.6 百萬股、Amazon 19.3 百萬股，每股 259.1364〕、Series H 65.2〔含 Google 10.0、Amazon 5.0〕、Broadcom 受限現金 2.5）；`googl_upfront_switch`（INP_168）0 → 1（Google G-2＝股數 × 每股 ÷ 1000＝10.003）；新開關 `s1f_round_switch`（INP_218；Series G／H 30.2／65.2）；2026 已到位融資 100 → 110.40（對 S-1 差 −0.03；Checks C198，門檻 INP_220＝0.5）。Funding 第十三節尾補受限現金與 6-30 差額拆解（其餘 −0.008）、第十四節 S-1 各輪對帳與最低流動性對照。
- V3（只動情境）：Google 條件式 30 → 20（SRC_ANT_482；IPO 認購選擇權 10 只對照，483）、Amazon 15（484）；新開關 `s1f_cond_switch`（INP_219）。V4（只對照）：A&R 循環額度 15.0（485，第六節改指，同值）、最低流動性 5.0（486）；第四節說明。V5：v0.1.7 報告「上半年股權報酬未單獨揭露」「約 0.111 未說明」更正為股權報酬 2.185＋非現金捐贈 0.126＝2.311（數值不變）。
- 結果：命題 1 不變（差額 2026–2030 +2.66／−7.36／−5.89／−1.74／+2.60、覆蓋率 2030 1.159、持續轉正年 2030）；**命題 2：累計外部資金需求 1.19（2029）→ 0；現金谷底 11.86 → 22.26（2029；最低現金 13.05）**。最低現金 3／6／12 個月：0／0／3.83（2029）。V2、V3 開關設 0 時 v0.1.7 全部計算具名範圍 1,696 個值逐位相同（`test_v0171_switches_off_reproduce_v017`）；逐格比對 9,566 個數值格只有 V1 對照列與 Checks 列數／摘要列位置 12 格不同（報告 ④）。
- 規模：SRC_ANT 487、Inputs 216、公式格 7,945、具名範圍 1,434、Checks C01–C202；CHK_Errors 0、CHK_Warnings 4。parity 情境 +2（jq、jr），共 62。builder：新增 `a8.py`；`a4.py` Funding 第二、三、六、七節改式；`engine/core.py` 檔名規則容許四段版本。
- HTML：頁尾紀錄區最前新增「①之六」；①之五 改以 v0.1.7 當時輸出呈現（情境 v017 與 v017_*）；① 結論改寫（條件式：最低現金 6 個月）；`tools/html_scenarios.yaml` 新增 v2_off、v3_off、g2_off、round_off、mc_lo、mc_hi 群組，歷史情境加 v2_off、v3_off。dist 改 v0_1_7_1（v0.1.7 dist git rm）。
- 報告 `docs/reports/20261102_v0.1.7.1.md`＋`_對照.xlsx`（`tools/make_report_v0171.py`）；逐格比對工具 `tools/diff_xlsx.py`。TK 快照 v21.7（master `ccb3498`，與 `90f7deb` 同一檔）OK 129、DIFF 0。

## v0.1.8 S-1/A 第 1 號修訂滾動（2026-11-03；Excel `model/20261103_Anthropic_v0.1.8.xlsx`；v0.1.7.1 移至 `model/archive/`；分支 `claude/anthropic-v0.1.8`，PR #306）
- 工作單 `docs/workorders/20261102_anthropic_v0.1.8_S1A滾動.md`（R1、R2 已於 v0.1.7.1；本版 R3–R7、R5a–R5f）；數字依據 `docs/reports/20261103_S1A原文摘錄.md`（S-1/A No.1，2026-11-02，accession 0001628280-26-068676；chat 端瀏覽器直讀）。commit 見 git log「anthropic v0.1.8 步驟 1–3」。
- 新增 SRC_ANT_488–521（Verified，S-1/A）：Q3 營收 16.956、算力 9.863、營業損益 −0.567、股權報酬 1.070、非現金捐贈 1.960、調整後 2.463（15%）；承諾總額 895.4、表內 319.993 與逐年表（2026Q4 5.231／29.165／44.357／47.752／45.070／之後 148.418）、短期 17.4、未起租 451.2（加權 10 年）、9-30 後 100.2、期後短期 6.6、附條件 213.8、未來 12 個月 69.8（附條件 4.3）、無固定金額 150–175、可再發行可轉債 77.0、Google 121.3、Microsoft 至 2033-06、SpaceXAI 滿載每月 3.1；9-30 現金＋短期投資 131.9、受限現金 2.6、前九月營業現金流 6.569、資本支出 0.925、租賃資產預付 1.955、特別股收入 110.432。舊列 384、385、445–447、450 標取代，452 加註。
- 開關（Inputs INP_221–231；全關＝v0.1.7.1）：R4 `s1f_spacex_fee_switch`（基準 0；S-1 路徑：線性爬升、12 月起每月 3.1、上限 120.5）；R5a `s1a_q3_switch`（Q3 營收、W4 下半年非算力 4.630／季、股權報酬代理（1.070＋1.960）× 2）；R5b `s1a_commit_switch`（三段 832 → 871.4、Google 121.3）；R5c `s1a_unalloc_switch`（未歸屬餘額付款依 S-1/A 結構合成；起租年 `s1a_lease_start` 2027、之後 2031–2036）；R5d `s1a_cond_deduct_switch`（基準 0；扣除 213.8）；`m_9m`。
- 新列：Cost 第二十六節（K382–K433）、Funding 第十五節（F262–F273，9-30 現金對照與 R5f 對帳）、Checks C203–C216；改式：Revenue 營收基準、Cost 第二節 SpaceX 付款、第十一節 Google／SpaceX 總額、第二十五節 W1(b) 三段／差額／未歸屬餘額付款、W4 下半年、股權報酬代理。builder 新增 `a9.py`。
- 結果：命題 1 差額 2026–2030 +2.66／−7.36／−5.89／−1.74／+2.60 → **−0.94／−6.64／−5.48／−1.29／+3.27**（2026 單年轉負；捐贈只計一次則 +0.44）、覆蓋率 2030 1.159 → 1.202、持續轉正年 2030；**命題 2：累計外部資金需求 0（不變）、谷底 22.26 → 40.23（2029）**；最低現金 3／6／12 個月皆 0（v0.1.7.1：0／0／3.83）。並列：R4 → 22.01（2029）；R5d → 谷底 92.25、持續轉正 2029；R5b 單獨 → 7.92（2029）；殘差法（並列，INP_233）→ 持續轉正 2029、谷底 90.45。Funding F07 2026–2030：7.034／−42.289／−49.563／−5.631／42.833（F03 皆 0）。
- 規模：SRC_ANT 521、Inputs 229、公式格 8,277、具名範圍 1,503、Checks C01–C217；CHK_Errors 0、CHK_Warnings 4。parity 情境 +8（js–jz），共 70。逐格比對：R5a–R5c 關閉時 v0.1.7.1 的 9,685 個數值格只有 Checks 列數與摘要列位置 5 格不同。
- HTML：頁尾紀錄區最前新增「①之七」；①之六 改以 v0.1.7.1 當時輸出呈現（情境 v0171、v0171_*）；① 結論改寫；`tools/html_scenarios.yaml` 新增 v018_off、r5a_off、r5b_off、r5c_off、r4_on、r5d_on、s1u_slow37、lease_lo／hi 群組，s1u_fast／s1u_slow 改含 R5c 關閉，歷史情境加 v018_off（105 情境、2,521 個數字）。dist 改 v0_1_8（v0.1.7.1 dist git rm）。
- 報告 `docs/reports/20261103_v0.1.8.md`＋`_對照.xlsx`（`tools/make_report_v018.py`）。TK 快照 v21.7（master `ccb3498`）OK 129、DIFF 0。
- **獨立核對後修正（2026-11-03；「有條件通過」）**：A 下半年一次性非現金捐贈 3.92 不進每人股權報酬基準（Cost 第二十六節兩列；2026 全成本另計，判斷題 INP_232 `s1a_chr_q4_switch`；Checks C217）——2027–2030 股權報酬 10.88／…／16.52 → 5.79／6.94／7.99／8.78，差額 2027–2030 改善（見上），現金不變；B 殘差法並列（INP_233 `s1a_resid_switch`，基準 0；`COST_S1aUnallocResid`）；C 標籤與 HTML 文字（W4 下半年、C115／C182／C194、第十九節舊對照、Google 合約來源、SRC_ANT_511 期間、① 谷底方塊、最低現金 3 個月＋R4＝15.99）。

## v0.1.9 Tokenomics v21.7 → v21.10 同步（2026-11-04；Excel `model/20261104_Anthropic_v0.1.9.xlsx`；v0.1.8 移至 `model/archive/`；分支 `claude/anthropic-v0.1.9`）
- 工作單 `docs/workorders/20261104_anthropic_v0.1.9_TK21.10.md`。Tokenomics master `eded8e6`（PR #193），CURRENT `20261104_Tokenomics_v21.10.xlsx`（SHA-256 `500cac80…`）。commit 見 git log「anthropic v0.1.9 步驟 1–6」。
- check_tk_snapshot（v21.7 快照 vs v21.10）：OK 113、DIFF 16——TPU v7 產出比 0.6／0.8／1.1 → 0.35／0.66／0.84、Trainium3 0.3／0.5／0.8 → 0.14／0.28／0.50（進計算）；IF_HoldEcon、IF_FullCost_*、IF_TrainCost_*、IF_FullCostDefault_* 只有高成本欄（v21.8 IT 折舊 4 → 5 年；只進高成本敏感度與對照列）。持有比不變。重建後 OK 129。
- 公式未改；README 新增「v0.1.9 更新」列（其後 3 列下移）、OAI_Link 說明註明兩家 TK 版本不同。
- 結果：η 0.4676 → 0.6040（C54 警示消失，CHK_Warnings 4 → 3）；供給 VR 等值 GW 2030 10.42 → 9.32；命題 1 差額 2026–2030 −0.94／−6.64／−5.48／−1.29／+3.27 → **−1.20／−7.54／−6.14／−1.44／+3.65**（只因分母變小），覆蓋率、持續轉正年 2030 不變；**合約付款、營收、現金、命題 2（累計外部資金 0、谷底 40.23〔2029〕）逐位不變**；Funding F07 不變。拆解：只動 TPU η 0.520、只動 Trainium3 η 0.535、其他 DIFF 對基準 0。敏感度：TK 低端（＝v21.9 原生精度）η 0.989、2030 差額 +4.59；高端 η 0.455、+3.20；兩個命題皆不翻轉。
- 逐格比對 v0.1.8 → v0.1.9：29,669 格中不同 1,272（數值 862、文字 410）；Demand、Revenue、Reverse、SRC_ANT、Inputs、合約付款、基準現金 0 格；Funding 51 格全在持續擴張情境。
- 測試：parity 期望值 base_warnings 4 → 3、u_nnv_out_low 改新低端；builder 測試 η 0.6040、歷史回歸加 TK 回到 v21.7、新增 `test_v019_tk_back_reproduces_v018`、`test_v019_contract_pay_and_cash_unchanged`。
- HTML：標頭與 ① 加 v0.1.9 摘要；新增「①之八」（TK 新舊值、拆解、反向檢查、敏感度、既有替代讀法在 v0.1.9 基準下、η 各版本）；①之七 改以 v0.1.8 當時輸出呈現（情境 v018、v018_*）；歷史情境加 tk18_back；①之三 η 小表加 v21.7、v21.10 欄；⑦、⑨ 改 TK 版本說明。`tools/build_html.py` 只存值（記憶體）、`ANT_HTML_CACHE`；dist 改 v0_1_9（v0.1.8 dist git rm）。
- 報告 `docs/reports/20261104_v0.1.9.md`＋`_對照.xlsx`（`tools/make_report_v019.py`）。


## v0.2.0 初步招股說明書（2026-11-10）滾入＋估值頁與評等（2026-11-11；Excel `model/20261111_Anthropic_v0.2.0.xlsx`）
- 工作單 `docs/workorders/20261111_anthropic_v0.2.0_Prospectus與估值.md`；原文摘錄 `docs/reports/20261111_Prospectus原文摘錄.md`；分支 `claude/anthropic-v0.2.0`。
- SRC_ANT_522–592（71 列：發行條件、股數、pro forma、Run-Rate Revenue、承諾、股權報酬、rf 與同業市場資料）；舊列 332、341、452、482、495、506、508–510、514 備註標「已被取代」（值不改）。Inputs INP_234–276（43 列）。
- 開關（全關＝v0.1.9 逐位）：B1 `p_ipo_base_switch`（IPO＋私募淨額 80.8 進 2026 基準）、B2 `p_cond_pp_switch`（Google 10、NVIDIA 0、AMD 2.5）、C1–C3（105.7、Microsoft 47.2、附條件 186.2）、C4 Lambda 扣除（基準 0）、D1 `p_q4_rr_switch`（Q4＝81 ÷ 4）、E1 `p_sbc_ipo_switch`（14.2）、E2 `p_sbc_floor_switch`（攤銷下限）、超額配售（基準 0）。新列：Cost 第二十七節（含第二十七之一節 D1／D2）、Funding 第十六節；改式：Revenue 營收基準、Cost 第五節 sbc、Microsoft 合約總額、第二十五節 s1u_raw、第二十六節 s1a_post／s1a_cond、Funding F21–F27、S1／S2。
- 新頁 Val（`builder/a11.py`）：DCF（FCFF）三情境＋Comparable（市場主流與 FCF 利益率調整）＋評等；情境 A／C 快照 `data/val_scenarios.yaml`（`tools/val_snapshots.py`）、Sens 表 `data/val_sens.yaml`（`tools/val_sens.py`；共用 `tools/val_recalc.py`）。Checks C218–C233。
- 結果：2026–2030 營收總額 53.49／89.03／133.85／183.31／236.34；F07 10.320／−37.387／−42.210／4.640／56.259（持續轉正 2029）；累計外部資金需求 0；現金谷底 142.21（2028）；命題 1 差額 −11.00／−7.71／−5.54／−0.35／+5.07、持續轉正 2030、覆蓋率 2030 1.281。估值：WACC 11.09%、ke 11.10%、DCF A／B／C 132.07／32.58／0、加權 49.31；Comparable 市場主流 143.39、調整後 103.88；加權目標價 76.60、上檔空間 +3.5%、評等中立。CHK_Errors 0、CHK_Warnings 4（＋C231 終值占 EV > 80%）。
- 測試：builder 33 項（新增 v0.2.0 回歸與恆等式 5 項；歷史回歸先關 v0.2.0 開關）；parity 情境 70 → 78、workbook_expectations 更新；HTML 新增 ①之九 與 ① 投資建議 kpi，①之八 改以 v0.1.9 當時輸出（情境 v019、v019_*），歷史情境加 v020_off（HTML 情境 177）。
- 報告 `docs/reports/20261111_v0.2.0.md`＋`_對照.xlsx`（`tools/make_report_v020.py`）。
- 獨立核對後修正（2026-11-11）：估值 EBIT 加回既有獎酬股權報酬（`val_sbc_addback_switch`）、NTM 改 2026Q4 實值（`val_ntm_q4_switch`，J9）、DCF 與 Comparable 下限改淨現金每股、融資租賃改現值 1.674（SRC_ANT_593）、D18 回流對照與 HTML 資金節隨 B1／B2、HTML 數字綁 SRC／INP、Q4 均值讀法 `p_q4_avg_switch`（Sens）、原文摘錄頁碼更正。估值改為：DCF A／B／C 133.99／34.60／14.28、加權 54.37；Comparable 153.44／111.06；加權目標價 82.71、上檔空間 +11.8%、評等中立（修正前 76.60、+3.5%）。命題 1、2 與 F07 不變。SRC_ANT 593、Inputs 275、公式格 9,262、具名範圍 1,715。

## v0.2.1 個股 HTML 版面規格 v1.3 試作（2026-11-14；Excel `model/20261114_Anthropic_v0.2.1.xlsx`；v0.2.0 移至 `model/archive/`）
- 依據：Andy 2026-11-14 08:11 指示、`docs/plan/個股HTML版面規格.md` v1.3（試作版，請勿合併）。只改展示層＋補標準損益表；目標價、評等與既有數值格不變。
- 新頁 PL（`builder/a12.py`）：標準損益表（GAAP），2023–2025 與 2026 前九月取 S-1/A，2026–2030 取基準情境（營收＝營收總額截頂後；營業成本＝推論算力；營業利益＝Funding F06；其他收入＝現金利息；所得稅抵用 NOL；EPS＝淨利 ÷ 評價股數）；情境 A／B／C 營收與營業利益對照；歷史淨利勾稽列（應為 0）。只列示，不被任何計算頁引用。
- 新增 SRC_ANT_594–621（28 列；S-1/A 損益表：營收成本、營業損益、其他收入、所得稅、淨損、每股淨損、加權股數、利息收入、9-30 現金、聯邦 NOL）；Inputs pl_cash_yield（4%，3–4.5%，Assumed）、pl_q4_oth_other（0，Decision）。Checks 列數上限改 800 列。
- 逐格比對（v0.2.0 → v0.2.1，既有 33,473 格、其中數值 11,375 格）：數值差異只有 Checks 的 SRC_ANT／Inputs 列數（593 → 621、275 → 277）；其餘為版本字串、README、讀取日期與 OAI_Link 建置提交。Val、Funding、Cost 等計算頁 0 差異；加權目標價 82.71、評等中立不變。
- 成品：`dist/20261114_Anthropic個股模型_v0_2_1.html`（v1.3 版面，產生器 `tools/company_html/fundmodel_v13.py`，由 `fundmodel_v2.py --profile anthropic` 呼叫；OpenAI 輸出逐位不變）、`dist/20261114_Anthropic收支模型_v0_2_1.html／.xlsx`；v0.2.0 三檔移 `dist/_待刪除/`。
- 追加（同日，Andy 11-14 09:03／09:16）：
  - 新頁 RevDCF（`builder/a12.py` build_revdcf）：以現價（IPO 區間中點 74）反解 (a) 隱含 WACC 5.1%（模型 11.1%；二分法）、(b) 隱含營收倍數 2.97（2030 營收總額 701 對 236；二分法，虧損扣抵逐年重算）、(c) 隱含終值期營業利益率 68.4%（模型 21.9%；封閉解）、(d) Comparable 隱含 EV／NTM 營收 11.54 倍（模型調整後 21.02、同業中位數 26.32；係數 0.44 對 0.80）；各段核對列＝0。只列示，不被任何頁引用。Inputs 新增二分法區間 4 列（INP_282–285）。
  - Val 敏感度表新增 F–J 欄（加權目標價相對基準 %、白話標籤；白話標籤來源 `data/val_sens_plain.yaml`），具名 VAL_SensPct；既有格不變。
  - HTML：橫幅現價附依據與日期；估值章並排四個目標價（市場共識：不適用，尚未掛牌）；敏感度主圖改為加權目標價相對基準的雙向長條（輸入取低值／取高值各一張，v1.3 H 節）；反向 DCF 章改為現價隱含表，管理層目標反推移至摺疊。

## v0.2.2 版面 v1.3 收尾＋三層協調（2026-11-14；Excel `model/20261114_Anthropic_v0.2.2.xlsx`；v0.2.1 移至 `model/archive/`）
- 接續 PR #469（v0.2.1 版面 v1.3 試作，未合併）：補檢查 G（估值章第一區塊為四個目標價與現價圖）、H（敏感度章前兩區塊為相對基準低案、高案主圖）；其餘必修／建議項以 `check_layout_v13` 為準。
- 新頁 Coord（builder/a13.py）：讀取層級、C0（實績）、層級之間（參考）；Checks 新增 2 列（C234、C235）；HTML 對帳章新增「三層協調」表。詳見 README「v0.2.2 三層協調」。
- 既有工作表逐格不變（目標價 82.71、評等中立）。

## v0.2.3 Coord 改讀 Wattonomics v0.3.5（2026-11-15；Excel `model/20261115_Anthropic_v0.2.3.xlsx`；v0.2.2 移至 `model/archive/`）
- Coord（builder/a13.py）隨 `wattonomics/data/CURRENT_SNAPSHOT` 改讀 v0.3.5：營業現金流對照（`FND_FCF`＝Funding F07 vs `gocf_ant`）2026–2030 差 0（v0.2.2：3.29／4.90／7.35／10.27／13.43，層級匯入落後）；B 節說明改自快照帶出版本與出處。
- 既有計算頁逐格不變（加權目標價 82.71、評等中立）；對帳中 0。`dist/` 重產，v0.2.2 成品移 `dist/_待刪除/`。

## v0.2.4 現價與同業報價改 2026-11-20 收盤（2026-11-21；Excel `model/20261121_Anthropic_v0.2.4.xlsx`；v0.2.3 移 `model/archive/`）
- 工作單 px1120。新增 Inputs `mkt_px`＝88.91（ANT 2026-11-20 收盤，Verified），Val 現價（VAL_Px）、上檔空間、評等、反向 DCF 讀它；`ipo_px` 還原為 74（區間 70–78），淨募資 80.8、私募股數、選擇權庫藏股、pro forma 現金照舊讀 ipo_px，數值回到 v0.2.3。五家同業倍數換到 11-20（新增 SRC_ANT_622–636）。加權目標價 82.71 → 83.84、上檔空間 +11.8% → −5.7%、評等中立不變。第三輪（同版補正）：現價與發行價分開。細節見 README。

## v0.2.5 評價股數補計 Amazon 滾存可轉換票據（2026-12-07；Excel `model/20261207_Anthropic_v0.2.5.xlsx`；v0.2.4 移 `model/archive/`）
- Gemini G-A01 第 20 批 A01-anthropic-01（高）：S-1/A 第 2 號修訂第 25 頁 Additional Adjustments 的 Rollover notes 1,563,617,444 股原未計入。依個股 DCF 標準規格 v1.1.3 第 3a 節（深度價內：現價 88.91 ÷ 較高轉換價 5.0478＝17.6 倍）視為已轉換，Val 新增 sh_roll（Inputs `val_roll_switch`＝1）、sh_addl（收購增發、收購保留、捐贈配對已發行合計 31.0M 股）、roll_itm 對照列；SRC_ANT_637–642（建置代理 2026-12-07 自 SEC EDGAR 直讀原文）。
- 評價股數 16.418 → 18.013；DCF 54.36 → 49.55；調整後 Comparable 113.33 → 103.30；加權目標價 83.84 → 76.42；上檔空間 −5.7% → −14.0%；評等中立不變。Sens 新增 roll 案（不計：83.69）。
- A01-anthropic-03（低）：`tools/build_html.py` ①之九標題改 v0.2.0、上檔空間標籤改對現價、歷史節 Tokenomics 版號（W5 v21.7、v0.1.5 v21.2、v0.1.4 v19.1）、標頭與資料節印 dist 檔名；Coord 標題版號；Inputs `pl_q4_oth_other` 說明更正。
- 未改：TK_Link 仍為 Tokenomics v21.10（A01-anthropic-02 留待 Tokenomics 快照換版工作）；OAI_Link 仍為 OpenAI v0.6.4；正式招股書 424B4 未滾入。

## v0.2.6 Tokenomics 來源改讀文字資料庫名稱快照（2026-12-13；Excel `model/20261213_Anthropic_v0.2.6.xlsx`；v0.2.5 移 `model/archive/`；分支 `claude/anthropic-v026-tk-textdb`，疊在 OpenAI v0.6.8〔#821〕之上）
- TK_Link 的 108 個具名範圍＋21 格讀表（NonNV、PUE）改由 Tokenomics `data/results/names_snapshot.json` 供值（`--tk-source snapshot`，預設；`snapshot-baseline`＝v22.6 基線、`xlsx`＝舊做法）。版本字串 `textdb@a5be5ee`（Tokenomics checkout HEAD；快照產生提交 0b9c177）。公式邏輯、SRC_ANT、Inputs、OAI_Link（仍為 OpenAI v0.6.4 同一份）不變。
- 變動兩段：v21.10 → v22.6 為 29 個名稱；v22.6 → 現行為 20 個名稱。變動全落在對照列（Cost 第二十一節、K111–K113、Compute 研發 GW 占對照、Coord C0 的每 GW 營收、Bridge、EtaDiag、Checks 資訊列）；營收、成本、資金、η、供給 GW、目標價 76.42、評等中立，FY2025–2030 逐位不變。詳見 `docs/reports/20261213_v0.2.6.md`。
- 工具：`builder/tk_link.py` 加 `source` 參數；`tools/check_tk_snapshot.py` 加 `--tk-source`；新增 `tools/tk_attribution.py`；新增測試「snapshot-baseline 與 v22.6 活頁簿讀出逐字相同」；`test_v020_switches_off_reproduce_v019` 補 TK 回到 v21.10。CI 的建置與快照檢查步驟加 `--tk-source snapshot`。

## v0.3.0 營收改以公司自己的數據為起點重估（2026-12-24；`model/20261224_Anthropic_v0.3.0.xlsx`；v0.2.6 移 `model/archive/`）
- 新頁 RevEst（`builder/revest.py`）；2027、2028 年營收取三種方法中位數，停用沿用 OpenAI 的任務數成長率。成本隨營收放大、上市改用最終招股說明書、2026 年訂閱改用前九月實績；都有開關。
- 收盤改 2026-12-23（152.91）。目標價 93.05 → 123.14，評等放空 → 中立。同業倍數一致口徑另列（91.06，放空），未進基準。
- 新工具 `tools/val_effects.py`、`tools/input_scan.py`；摘要 HTML 重寫。報告 `docs/reports/20261224_v0.3.0.md`。

## v0.3.1 同業倍數改用一致算法（2026-12-25；`model/20261225_Anthropic_v0.3.1.xlsx`；v0.3.0 移 `model/archive/`）
- Inputs `val_comp_method` 0 → 1：每家同業用自己的企業價值 ÷ 自由現金流。目標價 123.14 → 91.06，評等中立 → 放空；營收、成本、現金流折現不變。
- 敏感度兩案改寫；逐項影響與 151 項掃描重跑。報告 `docs/reports/20261225_v0.3.1.md`。

## v0.3.2（2026-12-28；Excel `model/20261228_Anthropic_v0.3.2.xlsx`）
- Inputs `s1f_spacex_fee_switch` 0 → 1（Andy 2026-12-28）；新增 INP_317 `spacex_gw_price`＝31.1。SpaceX 供給 GW 改用本合約每 GW 年付款換算，不隨月費放大。
- 目標價 91.15 → 90.45，放空不變；自由現金流 2026–2029 累計 +16.1 → −34.2（十億美元）；營收不變。

## v0.3.3（2026-12-31；Excel `model/20261231_Anthropic_v0.3.3.xlsx`；v0.3.2 移 `model/archive/`）
- Inputs 新增 INP_318 `val_ntm_fwd_switch`＝1（Andy 2026-12-31）：同業法改乘目標時點起算 12 個月的營收，淨現金推到目標時點。
- 目標價 90.45 → 131.42，放空 → 中立；營收、成本、現金流折現不變。敏感度「NTM 營收舊讀法」換成「改回評價日起算」。
