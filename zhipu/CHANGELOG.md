# CHANGELOG（智譜個股模型；v0.1.1 以前稱收支模型）

## v0.2（2026-12-24）— 目標價與論述一致性檢查 — Excel `model/20261224_Zhipu_v0.2.xlsx`
- Inputs：g_task_2h26 2.24 → 5.85（3.66／7.67）、val_t_tgt 1.35 → 1.468、val_ntm_w26 0.153425 → 0.035616；g_task_2027 標記改 Analogy。`tools/val_snapshots.py` 新增 task27 敏感度。
- 加權目標價 HK$150.7 → 180.5（同一收盤 510），強力放空不變；FY2027 營收 80.3 → 135.6 億。Tokenomics f2907cf、OpenAI v0.6.2 不變。

## v0.1.9（2026-12-13，建置代理）— Tokenomics 來源改讀文字資料庫名稱快照 — Excel `model/20261213_Zhipu_v0.1.9.xlsx`
- 工作單 `docs/workorders/20261213_zhipu_v0.1.9_TK切換文字資料庫.md`。`builder/tk_link.py`：`read_snapshot(source=)`（snapshot／snapshot-baseline／xlsx；快照走 `tools/tokenomics/snapshot_workbook.py`，含讀表頁）；TK 版本字串＝`textdb@`＋Tokenomics checkout HEAD 前 7 碼；HEAD 或快照產生提交為空、或 checkout 有未提交的已追蹤檔改動時中止。`builder/build.py --tk-source`；Checks C11 改為檢查版本字串＝`textdb@`＋TK_Commit 前 7 碼（ID C11 沿用，registry 只改標籤）；`tools/check_tk_snapshot.py --tk-source`；`tools/tk_attribution.py --preset bc`；CI 兩處加 `--tk-source snapshot`。
- 數值：TK_Link 84 名（77 具名＋7 讀表）中 v19.0 → v22.6 有 48 個不同、v22.6 → 現行值 22 個不同；營收、Val 目標價與評等不變；收支關卡 −281.2 → −272.1；基準 2030 累計外部資金需求 7.5 → 0；PL 毛利、營業利益、淨利 FY2026 起上升。全部來自 IF_CostPre／Cache／Dec_*（A→B 歸因 100%）。
- 重建輸入：Tokenomics a5be5ee（快照 0b9c177）、OpenAI v0.6.2（SHA-256 同 v0.1.8）、`--base model/archive/20261121_Zhipu_v0.1.8.xlsx --date 2026-10-22`；`tools/val_snapshots.py scen|sens` 重跑。v0.1.8 移 `model/archive/`；v0.1.8 成品移 `dist/_待刪除/`。
- HTML：命題 2 的文字改為依基準外部資金需求是否為 0 條件式；翻轉點 JSON 重算（`docs/reports/20261213_v0.1.9_敏感度.json`），三個命題 2 翻轉情境（flip_*_ext）因基準已為 0 而移除；`test_narrative_claims` 的「累計外部資金需求 > 0」有意識改為「== 0」。
- r1（獨立核對後）：改以 Tokenomics f2907cf 重建；命題 2 翻轉點改往變差方向重搜（f_px_ext −8.56%、f_rd_ext 0.3036、f_rdfee_ext 0.7236、f_mgm_ext 0.47%）並補回 4 個情境與測試；①節成因文字更正；Coord!L14 說明更新、L15 標籤改「來源活頁簿 SHA-256」；TK 讀取日獨立（`--tk-date`）。
- r2：Funding 第十二節新增顯示列 FND_CashMargin2030（F100）供 HTML 引用；研發占比翻轉點文字更正；翻轉點測試補方向與前後 0.01 斷言；scenarios.yaml 公式格 6975、具名範圍 1699。
- 新測試：`test_tk_snapshot_baseline_equals_v22_6_xlsx`（rows、讀表列、hdr 逐字相同）、`test_tk_link_textdb_source_strings`。

## v0.1.8（2026-11-21，建置代理）— 現價與同業報價改 2026-11-20 收盤 — Excel `model/20261121_Zhipu_v0.1.8.xlsx`
- 工作單 `docs/workorders/20261121_px1120_現價與同業報價換11-20收盤.md`。SRC_ZP_1055 408.4 → 334.0、SRC_ZP_1056 152.4 → 102.4，period、來源、取得日同步，來源欄保留舊值；builder 標籤、README 頁 v0.1.8 列、HTML 文字改 11-20。
- 同業 EV／NTM 營收 4.79 → 2.38；Comparable 141.61（舊 183.85）；DCF 114.99 不變；加權目標價 149.42 → 128.30（上檔空間 −63.4% → −61.6%）；評等、投資建議強力放空不變；收支關卡 −281.2 不變。
- 重建輸入：Tokenomics v19.0（1916a06）、OpenAI v0.6.2、`--base model/archive/20261116_Zhipu_v0.1.7.xlsx --date 2026-10-22`；`tools/val_snapshots.py scen|sens` 重跑後再建。v0.1.7 移 `model/archive/`。

## v0.1.7（2026-11-16，建置代理）— 現價與同業報價改 2026-11-13 收盤 — Excel `model/20261116_Zhipu_v0.1.7.xlsx`
- 工作單 `docs/workorders/20261116_px1113_現價與同業報價換11-13收盤.md`。SRC_ZP_1055（智譜收盤價）476.0 → 408.4、SRC_ZP_1056（MiniMax 收盤價）170.2 → 152.4，period、來源、取得日同步，來源欄保留舊值；SRC_ZP_1065 註記改 11-13；builder 標籤（z4 收盤價列、z6 Val 標題與同業說明）、README 頁 v0.1.7 列、HTML 文字改 11-13。
- 同業 EV／NTM 營收 5.65 → 4.79；Comparable 目標價 198.88 → 183.85；DCF 114.99 不變；加權目標價 156.94 → 149.42（上檔空間 −67.0% → −63.4%）；評等、投資建議強力放空不變；收支關卡 −281.2 不變。
- xlsx 逐格比對 v0.1.6：差異只在 SRC_ZP 價格列、Funding D59（現價 ÷ 換股價）、Reverse（市值、隱含營收）、Val、RevDCF、Checks（C91、C92 市場隱含年）、README A1，以及 Coord C15、L15 的 Wattonomics 快照版本文字（v0.3.3 → v0.3.5，repo 現行檔）。
- 重建輸入：Tokenomics v19.0（1916a06）、OpenAI v0.6.2、`--base model/archive/20261115_Zhipu_v0.1.6.xlsx --date 2026-10-22`；`tools/val_snapshots.py scen|sens` 重跑後再建。v0.1.6 移 `model/archive/`。

## v0.1.6（2026-11-15，建置代理）— 估值頁 Val、反向 DCF 頁 RevDCF；成品命名對齊 MiniMax — Excel `model/20261115_Zhipu_v0.1.6.xlsx`
- Andy 2026-11-15 決定給目標價與評等。新模組 `builder/z6.py`、`builder/valcore.py`（與 MiniMax 共用）；`tools/val_snapshots.py`；`data/val_scenarios.yaml`、`data/val_sens.yaml`；SRC_ZP_1056–1064、Inputs 26 列（INP_141–166）。
- 加權目標價 HK$156.94（DCF 114.99、Comparable 198.88（三情境加權；199.74 為情境 B））、上檔空間 −67.0%、估值評等與投資建議「強力放空」；收支關卡（F09 五年合計）−281.2 億元不通過。
- 成品：v1.3 頁改名 `智譜個股模型`、一頁摘要改 `智譜收支模型`（`tools/build_html.py`、`tools/build_html_v13.py`、`tests/test_html.py`）。scenarios.yaml 預期值更新（工作表、公式格 6,974、具名範圍 1,698、SRC 1,064、Inputs 166）。
- xlsx_diff 對 v0.1.5：既有格只差版本字串與 SRC／Inputs 列數；其餘為新增格。

- **獨立核對文字修正（同版重建，PR #588）：** Comparable 改寫為三情境加權 198.88（199.74 為情境 B）；Val!K40 股數說明改「受限制股份有揭露（SRC_ZP_876）、未計入評價股數；全部為增量約 13.6% → 加權目標價約 138–140，評等不變」；v1.3 頁估值章加稀釋未計、β 同業名單、DCF 淨現金下限未扣燒錢（模型目標時點淨現金 → 約 142）、與 MiniMax 互為唯一同業，摺疊反向檢驗加淨現金／EV 與同業倍數口徑說明。Coord!C15、L15 隨 main 換 Wattonomics v0.3.3 快照。數值格不變（xlsx_diff 三格文字）。

## v0.1.5（2026-11-15，建置代理）— 版面 v1.3＋三層協調（讀取層級、C0 實績）— Excel `model/20261115_Zhipu_v0.1.5.xlsx`
- 工作單 `docs/workorders/20261114_第二批13家_v1.3與三層協調.md`；規則 v1.4.2 C0 第 2 點。新模組 `builder/z5.py`：PL、Coord 兩頁，只列示（`test_v015_coord_pl_not_fed_back`）。
- PL：標準損益表 FY2023–FY2030（非 IFRS 經調整，人民幣億元）；歷史取 SRC_ZP（營收、銷售成本、研發／銷售／管理、股權報酬、其他收入、財務成本、經調整淨虧損），稅前與所得稅「未揭露」、另列未拆項目；預測取 Cost／Funding（營業成本＝推論算力＋本地化交付；營業費用＝研發＋閒置算力＋非算力），稅前＝Funding 自由現金流（核對 0），所得稅「未建模」，EPS＝稅後淨利 ÷ 配售後總股本（未計稀釋）。
- Coord：讀取層級（Tokenomics v19.0 快照；不讀 Wattonomics、亦不被讀；Siliconomics 不適用）；C0 四列（1H2026 營收 9.54、1H2026 資本開支 3.91〔主要為收購〕、算力 GW 未揭露、應付＋預付算力服務費 26.71）皆「無可比實績（層級無此玩家）」，對帳中 0。
- 具名範圍 1,568 → 1,589（PL_ 18、COORD_ 3）；公式格 6,247 → 6,375；scenarios.yaml 預期值更新。其餘工作表與 v0.1.4 逐格相同（xlsx_diff：只差 README A1、Checks A1 版本字串與新增格）。
- 個股頁（版面 v1.3）`tools/build_html_v13.py` → `dist/20261115_智譜個股頁_v0_1_5.html`（本模型無目標價，估值章標不適用；同版修正後帶 data-novaluation）；`tests/test_html.py` 新增個股頁數字逐一比對。重建輸入：Tokenomics v19.0（1916a06）、OpenAI v0.6.2、`--base model/archive/20261106_Zhipu_v0.1.4.xlsx --date 2026-10-22`。
- **同版修正（2026-11-15，PR #573 審查後）：** ① PL 核對列（營業利益 − Cost 差額 − 股權報酬）`ROUND(x,9)` 改 `IF(ABS(x)<1E-9,0,x)`：pycel ROUND 在 `w_dc1gw_on`、`aq_owned_opex_amort` 情境遇 numpy 浮點數 Decimal 轉換失敗（InvalidOperation），parity 失敗 6 項；全簿已無 ROUND，其他核對列不含 ROUND。② Coord「Wattonomics」列說明補：Wattonomics Decisions D43（GL01-37）已將智譜移出 Gap。③ 個股頁估值章改帶 `data-novaluation`（規格 J 節 (b)，本 PR 擴充），補反向檢驗圖（模型營收 vs 市值隱含年營收、分析師共識）；橫幅「本模型未建目標價與評等」；共識營收 FY2029–FY2030 標明為沿用值。xlsx_diff 對修正前：值 0 差異（除 Coord!L15 說明文字）；完整 parity 全部情境通過。
- **同業倍數日期加註（2026-11-15，PR #573 合併後；只加註，數值不變）：** 個股頁估值章「同業（MiniMax）企業價值 ÷ 年化營收」列與一頁摘要同業倍數說明，註明 MiniMax 市值取 2026-10-07 盤中、與智譜股價 2026-11-05 收盤不同日。只改 `tools/build_html_v13.py`、`tools/build_html.py` 文字，同版 v0.1.5 重建 HTML（xlsx 位元組相同）；test_html、test_builder、parity base 情境通過；`check_layout_v13 --xlsx` 全過。

## Z0（2026-10-08，chat 端）
- 建立 `zhipu/`：骨架（builder／engine／tools／tests 基礎自 OpenAI v0.6 經 Anthropic A0 複製，名稱待 Z2 改寫）、規格 r0（D1–D26）、共同規則、Z1–Z5 工作單、進度檔、交接檔。

## Z1（2026-10-08，chat 端＋三個研究代理）
- `data/zhipu_src.yaml`：SRC_ZP_001–604（財報 240、價格用量算力 251、融資市值 113），找不到 41 項；規格 r1（第 6 節：D2r、D8r、D9r、D10r、D11r、D14r、D16r、D21r、D22r、D24r）。

## v0.1-Z2（2026-10-08，建置代理）— Excel `model/20261008_Zhipu_v0.1.xlsx`
- commit：e425dce（步驟 1–3：builder 骨架、TK_Link 讀表 7 列、OAI_Link、Inputs 草稿）、6a177f6（步驟 4–6：Demand、Revenue、Checks）、569d362（步驟 7：parity 20 情境、test_builder、`zhipu-parity.yml`）、本節報告 commit。
- 新頁：README、SRC_ZP（604 列）、TK_Link（63 名＋7 讀表列）、OAI_Link（OpenAI v0.6 命題輸出 14 列）、Inputs（73 列）、Demand、Revenue、Checks（C01–C42）。
- 營收（RMB 億）：2025 7.24（校準差距 0）、2026 37.14（1H 實際 9.54＋2H 27.60）、2027 69.55、2030 226.66；雲端 2H26 年化 40.4 對 MaaS ARR 107.8 → WARN −63%。
- 驗收：pytest 59 passed；CHK_Errors＝0；TK 快照 OK 70。報告 `docs/reports/20261008_v0.1-Z2.md`＋`_對照.xlsx`。
- 工具：engine／tools 名稱改智譜；`check_tk_snapshot.py` 支援讀表列；`make_report_tables.py` 改為產生本模型對照 Excel。

## v0.1-Z3（2026-10-08，建置代理）— Excel `model/20261008_Zhipu_v0.1.xlsx`（Z2 版移 `model/archive/20261008_Zhipu_v0.1-Z2.xlsx`）
- commit：aada6aa（第 0 步：chat 端審查改動 R1 INP_038 1.3→2.24、R2 INP_069 1→0）、34451f8（步驟 1–3：Compute、Cost、Checks）、fc9e969（步驟 4：parity、報告）。
- 新頁：Compute（G01–G130：晶片族 Hopper／H20／國產每 GW 產能與組合、token 換算 GW、算力服務費→供給 GW、η 2025 49.05／1H26 38.35、研發 GW 殘差、容量上限、VR 等值、10 萬國產晶片對照、R4 對帳、敏感度）、Cost（K01–K65：算力成本、供應商持有成本與雲端毛利、本地化交付成本、非算力成本、股權報酬、命題表 RMB 億與 $B、TK 單位成本參考）。
- Inputs ＋46（INP_074–120）；INP_072（容量佔位）退役；Revenue 容量上限列改引用 Compute；Checks C43–C67（C42 退役）。
- 命題：每 VR 等值 GW 差額（含股權報酬）−17,949／−6,310／−2,447／+599／+2,961／+4,859 RMB 億（−266／−94／−36／+9／+44／+72 $B）；2025 全成本對財報差距 0。
- parity 情境 33（＋12）；報告 `docs/reports/20261008_v0.1-Z3.md`＋`_對照.xlsx`；`tools/make_report_tables.py` 加 `--seg z3`。

## v0.1-Z3b（2026-10-08，建置代理；η≫1 處理）— Excel `model/20261008_Zhipu_v0.1.xlsx`（Z3 版移 `model/archive/20261008_Zhipu_v0.1-Z3.xlsx`）
- commit：1a9e3f3（F1–F3）、bf2e702（F5）、本節報告 commit。
- F1：token 換算推論 GW 改依 token 類型（新鮮 prefill／快取命中／decode）× TK `IF_CostPre／Cache／Dec_*` ÷ `IF_HoldEcon` ÷ `IF_Util`；TK_Link ＋9 名；Inputs ＋3（INP_121–123）。F2：η 2025 49.05→12.44、1H26 38.35→9.46，η>1 基準沿用 1H26、收斂至 1 列情境。F3：舊法保留對照列。F4：供給機制列為 chat 端確認預設。F5：CI pytest 加 `-p no:warnings`。
- 命題：每 VR 等值 GW 差額 −17,949／−6,503／−3,439／−1,618／−747／−231 RMB 億（−266／−96／−51／−24／−11／−3.4 $B）；2030 前無轉正年；覆蓋率 2030 0.96。
- parity 35 情境；pytest 88 passed；CHK_Errors＝0；TK 快照 OK 79。報告 `docs/reports/20261008_v0.1-Z3b.md`＋`_對照.xlsx`。

## v0.1（Z4，2026-10-08，建置代理）— Excel `model/20261008_Zhipu_v0.1.xlsx`（Z3b 版移 `model/archive/20261008_Zhipu_v0.1-Z3b.xlsx`）
- commit：1c020e5（Funding、Reverse、Checks C68–C92、parity ＋8、`tools/sensitivity_z4.py`）、3a60b39（Cost 第九節每實體 GW、Funding 第十節美元口徑、除以 0 防護）、本節報告 commit。
- 新頁：Funding（F01–F74：自由現金流、投資活動、已到位融資（IPO 42.07、2026-07 配售 269.58、2026-09 配售 134.59、可換股債券 202.92 RMB 億）、最低現金與外部資金需求、可轉債轉股情境、或有、配售用途對照、回流對照、2025／1H26 現金對帳、美元口徑）、Reverse（X01–X62：管理層目標不存在、共識 3 筆平均、所需倍數、反向資金、市值隱含營收）。
- Inputs ＋12（INP_124–135）；SRC_ZP ＋6（SRC_ZP_605–610，由既有 note 拆出數值）；OAI_Link ＋3 列；Cost ＋第九節（`COST_PropGap_Phys(_USD)`）。
- 命題 2：累計外部資金需求 2026–2030 全為 0；年底現金 624.2／382.7／352.4／330.8／321.2 RMB 億（可轉債轉股 624.2／584.1／553.8／532.2／522.6）；命題 1 不變（2030 −231 RMB 億／VR 等值 GW；每實體 GW −12.96，−$0.19B）。
- 反向：共識 2028 平均 324.7 億＝正向 2.47 倍；市值隱含營收 62.7 億（MiniMax 39.8 倍），正向 2027 達到。
- 驗收：pytest（見報告）；CHK_Errors＝0；TK 快照 OK 79（Tokenomics master 70d859e，CURRENT 仍 v5.26）。報告 `docs/reports/20261008_v0.1.md`＋`_對照.xlsx`＋`_敏感度.json`。

## v0.1 成品（Z5，2026-10-08，建置代理）— Excel 未改（`model/20261008_Zhipu_v0.1.xlsx`）
- commit：9c60ffa（HTML 一頁摘要、dist、test_html、截圖）、e391320（命題與驅動對照表）、本節交接檔／README／報告 commit。
- `dist/20261008_智譜收支模型_v0_1.html`：11 節（命題與兩種讀法＋四個翻轉點、每 GW、營收與共識、算力、現金與外部資金、敏感度、主要風險／與實際觀察的落差、市值對照、與 OpenAI v0.6 並排（美元）、最該審的 5 項預設、資料與版本）；686 個數字皆讀自 LibreOffice 重算後的 Excel（19 個情境），附 Excel 位置；單一檔案、無外部資源、圖表內嵌 SVG。
- `dist/20261008_智譜收支模型_v0_1.xlsx`＝model 複本；`tools/build_html.py` 改寫為智譜（Inputs 欄位 F／G／H、OAI_Link F–K 欄位移、半年欄 K／L、翻轉點取自敏感度 JSON）；`tools/html_scenarios.yaml`；`tests/test_html.py`（6 項）。
- `docs/plan/20261008_Zhipu_命題與驅動對照表.md`；交接檔改為 v0.1 完成狀態（未解問題、v0.2 建議）；根目錄 README 智譜列「v0.1」。

## v0.1 r2（Z5b，2026-10-08，建置代理；獨立查核後修正 V1–V9）— Excel `model/20261008_Zhipu_v0.1.xlsx`（Z4 版移 `model/archive/20261008_Zhipu_v0.1-Z4.xlsx`）
- commit：d10b940（V1–V3 Excel）、8c0ea1e（V4–V9 HTML、報告、成品）、本節 commit（parity 期望值、CHANGELOG、README）。
- V1：2H26 起每 GW 租價＝MAX（觀察租價, 供應商持有成本 ×（1＋最低毛利 INP_136，Assumed 0，0–0.2））；Compute 第十四節 G161–G171；Cost K15／K16 改名「供應商推算毛利（率）」；Checks C93。
- V2：TK_Link ＋IF_OpexGW、IF_DeprLifeIT；自有算力投產後營運費用計入算力成本（Compute G172–G173、Cost K74）；攤提口徑並列（Compute G174–G175、Cost K75–K79：`COST_FullAmort`、`COST_PropGap_VR_Amort`、`COST_Coverage_Amort`）。
- V3：Reverse X42 淨現金扣 2026-07 配售款已動用（Funding F52）。
- 命題 1：2030 每 VR 等值 GW 差額 −231 → −2,275 RMB 億（−$33.8B），覆蓋率 0.96 → 0.72，2028 年後不再收斂；命題 2：累計外部資金需求 2030 0 → 18.9 億（首次缺口年 2030）。翻轉點只剩研發占比 ≤0.572。
- V4–V9：翻轉點重算（`tools/sensitivity_r2.yaml` → `docs/reports/20261008_v0.1-r2_敏感度.json`）；HTML 措辭（命題 2 可信度低、ARR 與支出落差對稱）、晶片同口徑、OpenAI 並排加註；`docs/reports/20261008_v0.1.md` 標頭與口徑欄；成品重出；報告 `docs/reports/20261008_v0.1-r2_查核修正.md`。
- parity：44 情境（＋ap_min_gm_02、aq_owned_opex_amort）；workbook_expectations 更新（公式格 4,810、具名範圍 1,111、Inputs 135、TK 74）。

## v0.1 r2（招股章程 P1–P5＋Z5b V1–V9 重驗，2026-10-08，建置代理）— Excel `model/20261008_Zhipu_v0.1.xlsx`（Z5b 版移 `model/archive/20261008_Zhipu_v0.1-Z5b.xlsx`）
- commit：3928712（P1）、1f83c31（P2）、be9ef59（P3–P4）、e1466f4（V4–V7＋P5：翻轉點、HTML、成品、截圖）、本節 commit（報告、對照 Excel、交接檔、對照表、進度檔）；另 ea6a2ca 合併遠端（chat 端已合併 main）。
- SRC_ZP 寫入招股章程 444 列（SRC_ZP_611–1054；共 1,054 列）；Checks C01／C02 範圍改 A5:A2000。
- P1（取代規格 D8r）：
  - 總算力費＝營業成本計算服務費（API 銷售成本 × INP_102）＋研發開支 × INP_137（0.718）；供給 GW＝總算力費 ÷ 每 GW 價格；推論 GW＝token 換算 GW ÷ η，η 基準 1（INP_138），校準期研發殘差 < 訓練最低占比時上調並 WARN（C94）；研發 GW＝殘差。
  - 舊法以 INP_139 開關與 Compute 第十五節保留對照。
  - η 1H26 9.46→3.91、2025 12.44→1.13；研發占比起點 0.70→0.30；2030 供給 0.829→0.856 GW。
- P2：客戶 A 改 SRC_ZP_785／786；資本開支權責 vs 現金對照（Funding 第十一節）；媒體口徑 note 更正；一手列取代。
- P3：租賃（使用權資產、租賃負債 5.45 億 `FND_LeaseLiab`、到期、4.75%、售後租回）只列；租賃付款不另加。
- P4：政府補助沖減開支，只列；D20 說明改寫。
- P5：HTML ⑦ 並列招股章程「無計劃自建資料中心」與 2026-07「已落地 1GW」。
- 命題 1：2030 每 VR 等值 GW 差額 −2,275 → −2,394 RMB 億（−$35.5B）、覆蓋率 0.72 → 0.71；每實體 GW −$1.99B。
- 命題 2：累計外部資金需求 2030 18.9 → 43.6 億（首次缺口年 2030；轉股 0；1 GW 915.8、2026）。
- 翻轉點：命題 1 只剩研發項下算力費占比 ≤0.316；命題 2：該占比 ≤0.661、INP_102 ≤0.805、最低毛利 ≤−4.8%。
- parity：46 情境（＋ar_eta_old_method、as_rd_fee_share_low）；aa_rd_fee_too_high 改用 INP_137；workbook_expectations：公式格 6,214、具名範圍 1,559、SRC_ZP 1,054、Inputs 139。
- HTML 782 個數字（基準＋22 情境）；`tests/test_html.py` 定性主張更新。
- 報告 `docs/reports/20261008_v0.1-r2_查核修正.md`＋`_對照.xlsx`＋`_r2_敏感度.json`。

## v0.1.1（2026-10-22，建置代理）— Excel `model/20261022_Zhipu_v0.1.1.xlsx`（v0.1 移 `model/archive/20261008_Zhipu_v0.1.xlsx`）
- Tokenomics 同步 v5.26 → **v19.0**（master `1916a06`，`20261022_Tokenomics_v19.0.xlsx`，SHA-256 `d1728705…`）；`OAI_Link` 更新至 **OpenAI v0.6.2**（`main@f645e19`）。工作單 `docs/workorders/20261022_zhipu_TK同步v19.md`，分支 `claude/zhipu-tk-v19-sync`，PR #73。
- TK_Link 新增 `RNG_IF_AllocRDGW_Lo／_Hi`、`RNG_StaleFlag`（工程類）；Checks 新增 C96（取代舊 C08 標籤，C08 退役）、C97–C99；Compute 並列列說明改寫；公式格 6,214 → 6,218，具名範圍 1,559 → 1,562。
- 結果：命題 1 結論不變（每年差額為負；2030 −2,394 → −1,804 RMB 億；覆蓋率 0.708 → 0.734；η 2025 1.126 → 1.000、1H26 3.908 → 3.137）；累計外部資金需求 2030 43.6 → 7.5 RMB 億（首次缺口年仍 2030）。歸因：①IF_TokGW_*（VR 等值係數）②IF_HoldEcon／IF_OpexGW（租價下限）③IF_Cost*（η）；IF_AllocRDGW 對輸出貢獻 0。反證：全部名稱改回 v5.26 與 v0.1 七頁 10,322 格逐格相同。
- 工具：`tools/tk_attribution.py`、`tools/make_v011_report.py`；`build_html.py` 檢查編號範圍讀 Excel；`engine/core.py` 檔名規則允許三段版號；敏感度與翻轉點重算（`docs/reports/20261022_v0.1.1_敏感度.json`）。
- 成品：`dist/20261022_智譜收支模型_v0_1_1.html／.xlsx`（舊版移 `dist/_待刪除/`）。報告 `docs/reports/20261022_v0.1.1_TK同步.md`＋`_對照.xlsx`。

## v0.1.2（2026-10-30，建置代理；官方分部對帳）— Excel `model/20261030_Zhipu_v0.1.2.xlsx`（v0.1.1 移 `model/archive/20261022_Zhipu_v0.1.1.xlsx`）
- 工作單 `docs/workorders/20261030_zhipu_v0.1.2_分部對帳.md`；分支 `claude/zhipu-v0.1.2`，PR #250。commit：7577104（builder）、9e14f2f（Excel、parity 情境）、8949c6f（segments.json）、本節 commit（README、CHANGELOG、dist）、報告 commit。
- 修補版：**所有既有數值不變**（與 v0.1.1 逐格比對，差異只在新增列、Checks、版本字串）；Tokenomics 快照仍 v19.0（`1916a06`），OAI_Link 仍 OpenAI v0.6.2。
- Revenue 第七節「官方分部對帳（部署方式）」R84–R99：FY2025 本地化部署 年報 5.3396 vs 模型 5.3395（差 −0.0001，四捨五入，OK）、雲端部署 1.9038 vs 1.9038；1H2026 本地化部署 中期公告 1.2872 vs ②＋③＋④ 子項 1.2872、雲端部署 8.2518 vs ① 8.2518；具名 `REV_SegGap_*` 4 名。
- Inputs ＋1：INP_141 `seg_recon_tol` 分部對帳容差 0.001 RMB 億（Decision）。Checks ＋4：C100–C103（容差取 Inputs）；CHK_Errors 涵蓋。公式格 6,218 → 6,244；具名範圍 1,562 → 1,567。
- parity 情境＋1：`at_seg_recon_1h26_onprem`（SRC_ZP_178 1.2872→1.5；期望 C102 ERR）。
- `segments.json`（官方分部：本地化部署、雲端部署；子列 ①–④；核對列＝第七節四列對帳差額）；`check_segments.py zhipu`＝符合。
- builder：`--tk-sha`（TK 快照檔非 git checkout 時記錄提交）；Checks 判定種類 `tolinp`。
- 成品改名「個股模型」：`dist/20261030_智譜個股模型_v0_1_2.html／.xlsx`（`tools/build_html.py`、`tests/test_html.py` 檔名與標題）；v0.1.1 成品移 `dist/_待刪除/`。報告 `docs/reports/20261030_v0.1.2.md`。

## v0.1.3（2026-11-04，建置代理；文件與核對小修）— Excel `model/20261104_Zhipu_v0.1.3.xlsx`（v0.1.2 移 `model/archive/20261030_Zhipu_v0.1.2.xlsx`）
- **數值不變**：與 v0.1.2 逐格比對（公式＋LibreOffice 重算值，13 頁），只差 3 格字串：README A1（「收支模型 v0.1.2（2026-10-22）」→「個股模型 v0.1.3（2026-11-04）」）、README B4（加 v0.1.3 說明）、Checks A1（版本）。具名範圍不變；restore matched 3,582、unmatched 0。
- builder：`VERSION_DATE`（README A1 顯示版本日期；`--date 2026-10-22` 仍為快照讀取日）；docstring 與 `engine/core.py` 改稱「個股模型」。
- `CLAUDE.md` 標題與成品命名改「個股模型」；parity `k2_rev_total_mismatch` 預期 [C17] → [C17, C101]（v0.1.2 起只改 API 營收不改官方雲端部署分部時 C101 亦轉 ERR，原只列 C17）。
- 成品 `dist/20261104_智譜個股模型_v0_1_3.html／.xlsx`（HTML 文字差異只在版本、日期、檔名）；v0.1.2 成品移 `dist/_待刪除/`。報告 `docs/reports/20261104_v0.1.3.md`。


## v0.1.4（2026-11-06，只換現價；報告 `docs/reports/20261106_v0.1.4.md`）
- Andy 2026-11-06 07:32「請所有個股都換成十一月五號的收盤價」：新增 SRC_ZP_1055 `price_20261105`（2026-11-05 收盤 HK$476，Verified；Yahoo Finance、StockAnalysis 兩來源一致）；Reverse「收盤價」與 Funding「現價 ÷ 換股價」改讀 SRC_ZP_1055（v0.1.3 以前讀 SRC_ZP_569，10-07 收盤 696）。
- 數值差異只在 Reverse（市值 3,393.6 → 2,320.9 HKD 億、EV、市值隱含營收 65.1 → 41.9 RMB 億等 17 格）、Funding D59（價內比 0.780 → 0.533）、Checks C91 預覽與 SRC 筆數；其他計算頁 0 差異。同業 MiniMax 市值（Reverse 第 57 列）不更新。
- 重建：Tokenomics v19.0（1916a06）、OpenAI v0.6.2、`--base model/archive/20261104_Zhipu_v0.1.3.xlsx --date 2026-10-22`；restore matched 3,582、unmatched 0；e6 0、OAI 引用 0。parity `src_rows` 1054 → 1055。
- 成品 `dist/20261106_智譜個股模型_v0_1_4.html／.xlsx`；v0.1.3 成品移 `dist/_待刪除/`、Excel 移 `model/archive/`。
