# spacex/ — SpaceX（Nasdaq: SPCX，含 xAI）個股模型 v0.3（v0.3 起始租金倍數改用公司已簽合約；命題＋官方營收分部 → 損益表；v0.2.13 Gemini G-A01 第 20 批〔非營業投資入淨現金橋、Apollo 融資租賃 Sens；會改值〕；v0.2.12 外部稽核優化第三波〔W3-7 同業換價分離淨負債、W3-5 Tokenomics 快照 v22.0；會改值〕；v0.2.11 只換現價與同業倍數為 2026-11-20 收盤〔工作單 px1120〕；v0.2.10 只換現價與同業倍數為 2026-11-13 收盤〔工作單 px1113〕；v0.2.2 Tokenomics 快照 v21.9、v0.2.3 換 v21.10、v0.2.4 只改展示層、v0.2.5 只換現價、v0.2.6 依驗收報告補治理與揭露、v0.2.7 計入 RSU 與選擇權稀釋並統一同業口徑、v0.2.8 版面 v1.3＋Coord 三層協調、v0.2.9 Coord 改讀 Wattonomics v0.3.3）

**v0.3（2026-12-24，目標價與論述一致性檢查；會改值）：**
- **起始租金倍數 k0：1.87 → 3.20（1.87～4.82）。** 前版用 2026Q3 實績（SI 營收 ÷ 平均在役 GW），看不到 2026Q4 才上線的新約，模型 2027Q1 營收 20.8 對公司指引 33–37。改用公司已簽合約月費（In 頁 `ct_ant` 3.1、`ct_goog` 0.92、`ct_4th` 1.11 十億美元／月）× 12 ÷（2026 年底名目算力 2.75 × 對外占比 72%）÷ 持有成本；**不以營收指引反推**（G2 決定不變）。`k0_cal`＝4；3、2 為前版口徑。第四份合約對手方未具名、單一二手來源、可能與 Anthropic 增補重複，不計時目標價 45.9。
- **情境 A 的 FY2030 k：1.6 → 2.3（1.6～3.05，Assumed）。** 前版理由「維持 2026Q3 校準值附近」不再成立；改取 Tokenomics 2026 新約倍數上緣。情境 B 1.25 不變，標記改 Analogy（借用 Alphabet）、高值 1.5 → 2.3；情境 C 1.0 不變。
- **更正：** 法說「每瓦 30–50 美元」改讀為每年（前版除以 3 年；Google 合約每顆 GPU 每年約 10 萬美元與每年口徑一致），只影響 Recon 對照列。

- **目標日 2027-10-30 → 2027-12-23**（`t_tgt` 449/365、`w_ntm27` 8/365）：目標價是現價日起 12 個月後的價格；前版少約兩個月。只改日期 48.40 → 49.03。分部加總乘目標日往後 12 個月（幾乎等於 FY2028）的 EBITDA 與營收，與 DCF 同一時點。

| 同一收盤（2026-12-23，154.91） | v0.2.13 | v0.3 |
|---|---|---|
| DCF 目標價 | 22.56 | 37.79 |
| 分部加總目標價 | 43.33 | 60.27 |
| 加權目標價 | 32.94 | 49.03 |
| 上檔空間／投資建議 | −78.7%／強力放空 | −68.3%／強力放空 |
| 2027Q1 合併營收（指引 33–37） | 20.8 | 27.2 |

- **最脆弱處：租金收斂。** 租金一直維持已簽合約水準（3.20 倍）目標價 143.8（−7.2%，中立）；維持 3.39 倍等於現價；三情境 2030 年都守住 2.3 倍 95.0（−38.7%，放空）。單改基準情境到 2.3 倍 77.4，剛好貼著強力放空的界線 77.5。分部加總的 xAI 出租部分用同一條現金流折現，兩個方法不是獨立證據。
- **要多相信「租金永遠不降」才會改評等：** 把「一直維持 3.20 倍」與本模型混合，前者機率約 30% 就離開強力放空，約 71% 才到中立。
- **為什麼仍用 1.25：** 支持下降的有合約 90 天可終止、同業五年長約每 MW 約 970～1,700 萬美元（持有成本 0.9～1.5 倍）、現貨降價；反證是 Evercore 估 2027 年新約每 MW 約 3,500 萬美元（約 3 倍），高於模型 2027 年平均。沒有任何來源給 2030 年全機隊平均租金，所以這是判斷，不是推導。
- **12 月證據（二手，SemiAnalysis 經 https://finance.biggo.com/news/afbd83ab-2453-42b8-b1d0-2fa8ed90fa61 、https://www.fool.com/investing/2026/12/20/spacexs-2-biggest-ai-customers-pay-it-billions-of-dollars-a-year-heres-what-happens-to-the-stock-if-ai-spending-stalls/ ；公司未證實）：** 小型 Blackwell 叢集現貨每 GPU-hour 15 → 10–12 美元；Anthropic 不續約約 5 萬顆 H200。支持收斂方向，但降後價仍約等於 Google 合約（0.92 × 10^9 ÷ 11 萬顆 ÷ 730 小時 ≈ 11.5 美元），不支持已收斂到成本。
- 快照：`KREQ=1 SENS=1 JOBS=3 bash spacex/make_v02.sh`（`data/kreq_03.json`、`data/sens_v03_20261224.json`）。成品 `dist/20261224_SpaceX個股模型_v0.3.xlsx`、`.html`；v0.2.13 已移除。

**v0.2.13（2026-12-07，Gemini G-A01 第 20 批；會改值，現價不變）：**
- **A01-spacex-01（成立）：** 淨現金橋加計非營業投資 0.950（10-Q 2026Q3 附註 7：Other assets 內長期政府債券 283、長期公司債券 14〔公允價值〕；附註 8：未合併關聯企業權益法投資 653，含 The Boring Company 公允價值選擇權；個股 DCF 標準規格 v1.1.3 第 3a 節）。事實總帳新增 `inv.ltGov／inv.ltCorp／inv.eqMethod／inv.nonOp.20260930`；In 頁 `inv_nop`；Val 的 DCF（`hold`）與分部加總（`shold`）兩邊都加。權益法投資非上市，帳面不等於可變現價值。受限現金（Other assets 內 1,393＋144）不計。
- **A01-spacex-02（部分成立）：** Apollo GPU 設備主融資租賃：8-K 2026-10-26（10-24 約束性承諾書，本金約 40、租期 5–5.25 年、2027H1 起租）與 8-K 2026-12-04（12-01 正式簽約；購價上限約 51.3，其中融資本金約 43.6、期初租金約 7.7，加權利率約 8.28%）寫入 In 頁 `r_debt` 說明。模型的 SI 資本支出由 CF 頁現金與新債支應，未單獨建這筆租賃；基準新債利率維持 2026Q3 實績 7.10%，Sens 新增 `r_debt` 8.28% 案（加權 32.86）。12-04 8-K 晚於上一版成品日，屬期後事項。
- **A01-spacex-03（成立）：** README 頁 v1.3 白話列現價日改 2026-11-20；Val 同業檔名改 `peers_connectivity_20261120.json`；本檔投資建議段更新。

| 項目 | v0.2.12 | v0.2.13 |
|---|---|---|
| 現價（SPCX，US$） | 127.79（11-20） | 127.79（11-20） |
| DCF 目標價 | 22.49 | 22.57 |
| Comparable（分部加總）目標價 | 43.12 | 43.19 |
| 加權目標價 | 32.81 | 32.88 |
| 上檔空間／投資建議 | −74.3%／強力放空 | −74.3%／強力放空 |

- 快照：`KREQ=1 SENS=1 JOBS=1 bash spacex/make_v02.sh`（`data/kreq_0213.json`：flat 2.95、conv k0 22.8；`data/sens_v0213_20261207.json`）；v0.2.12 的 `sens_v0212_20261124.json`、`kreq_0212.json` 移 `data/_待刪除/`。make 腳本補 `excel_names.py --fix`。全部檢查通過。
- 成品：`dist/20261207_SpaceX個股模型_v0.2.13.xlsx`、`.html`；v0.2.12 已移除。
- 未做：現價換到 12-04（地圖已用 132.01，屬 weekly_px 接入範圍）；Tokenomics 快照 v22.0 → v22.4（所讀 14 名稱值相同，Gemini 確認）、Coord 讀 Wattonomics v0.3.3（只對帳）。

**v0.2.12（2026-11-24，外部稽核優化第三波；會改值，現價不變）：**
- **W3-7 同業 EV／NTM EBITDA 換價改為分離淨負債：** 企業價值只有市值部分隨股價變、淨負債不變，由 2026-11-06 原值直接換到 11-20（`px1120_peers.py`、`data/peers_connectivity_20261120.json`、`peers_si_20261120.json`）；原式（整個倍數 × 收盤比）對照留在 Recon 第 7 節 H 欄。Connectivity 中位數 6.46x → 6.42x；SI 中位數 5.40x → 6.29x（SI 只影響讀法 1）。
- **W3-5 Tokenomics 快照 v21.10 → v22.0：** 本模型讀的名稱數值相同，只有版本與出處文字改變（build_id 隨輸入檔指紋改變）。

| 項目 | v0.2.11 | v0.2.12 |
|---|---|---|
| 現價（SPCX，US$） | 127.79（11-20） | 127.79（11-20） |
| DCF 目標價 | 22.49 | 22.49 |
| Comparable 目標價 | 43.19 | 43.12 |
| 加權目標價 | 32.84 | 32.81 |
| 上檔空間／投資建議 | −74.3%／強力放空 | −74.3%／強力放空 |

- 快照：`KREQ=1 SENS=1 bash spacex/make_v02.sh` 整本重跑（`data/kreq_0212.json`、`data/sens_v0212_20261124.json`；支持現價所需 k：flat 2.95、conv k0 22.8）。`make_v02.sh` 內全部檢查通過（事實總帳、check_v02、in_layout、sens_coverage、segment_check、check_company_html、check_governance）。
- 成品：`dist/20261124_SpaceX個股模型_v0.2.12.xlsx`、`.html`；v0.2.11 已移除。

**命題（一句話）：** SI 分部的算力投入（9M26 SI 資本支出約 400 億美元、名目算力 1.7 GW；Q3 法說：Q4 資本支出 350–400 億、年底 2.5–3 GW）能否由 SI 營收（對外算力出租＋Grok／Cursor／X）回本；Connectivity（Starlink）現金流與 IPO 資金能支撐多久。

**核心問題（S2）：** FY2028 SI 每 GW 年營收 ÷ Tokenomics 每 GW 年持有成本（與 OpenAI PxQ 頁同口徑）；收支關卡＝FY2026–FY2030 自由現金流合計（扣融資租賃本金與以其他融資取得之 PP&E；Valor 失敗售後租回本金列融資、不扣；公司口徑 FCF 並列）。

**（以下為 v0.2.13 時的文字；現值見上方 v0.3 節）投資建議：在 k 依情境路徑收斂、自用 AI 採讀法 2（假設自用打平資金成本）的基準假設下為強力放空**（v0.2.13；加權目標價 US$32.88〔DCF 22.57、分部加總 43.19〕，比現價 127.79〔2026-11-20 收盤〕低 74.3%；v0.2.12 為 32.81）。讀法 1 目標價 21.45（−83.2%）。評等邊界：目標價 ≥ 63.90（現價 × 0.5）才離開強力放空。市場共識目標價 244.97（MarketBeat 46 位）。

**支持現價所需的 k（Recon 第 6 節，`spacex/kreq_v02.py` 整本重算反解；只作對照）：** 三情境 k 由 Q4 26 起長期維持約 **2.95 倍**持有成本（v0.2.10 為 3.14〔現價 139.11〕、v0.2.9 為 2.88〔現價 123.62〕、v0.2.6 為 2.79），加權目標價才等於現價 127.79（2026Q3 校準 1.87 倍；公司 2027Q1 營收指引隱含約 4.82 倍）。若 k 仍依基準在 FY2030 收斂到情境值，起始 k0 須約 22.8 倍（v0.2.10 為 25.2、v0.2.9 為 21.9）——收斂路徑下現價無法由起點高價支撐。驗收報告所寫「約 4.8 倍」是指引反解的 k0，不是支持現價所需的 k。**2.95 是目標價＝現價的點，不是評等門檻**：k 只要不收斂、維持 2026Q3 約 1.87 倍，目標價已升到 64.61、離開強力放空——結論承重的是「收斂」本身。

> 標籤修正批 labels（2026-11-17，同版同檔名原地重建，數值不變）：Val!E139 引用改 `data/peers_connectivity_20261113.json`（2026-11-13 收盤）；同批順修 Val!E140 `peers_si_20261113.json`；build_id 隨之更新。

## v0.2.11 改了什麼（2026-11-21；現價與同業報價改 2026-11-20 收盤；工作單 px1120）
- 現價與同業報價改 2026-11-20 收盤（工作單 px1120）：現價 139.11（11-13）→ 127.79（Yahoo Finance 日線，`markets/invest_map/data/closes_20261109_20261120.csv`）；加權目標價 32.97 → 32.84；上檔空間 −76.3% → −74.3%；投資建議強力放空不變（Comparable 上檔空間 −68.8% → −66.2%；讀法 1 目標價 21.41 → 21.52，上檔 −84.6% → −83.2%）。持有期間顯示列改 2026-11-20 → 2027-10-30。
- 同業倍數：`px1120_peers.py` 讀 `peers_*_20261113.json`（v0.2.10 的 11-13 近似值），倍數與 EV 各乘 11-20 ÷ 11-13 收盤，輸出 `data/peers_connectivity_20261120.json`、`data/peers_si_20261120.json`；仍為「倍數 × 價格比」近似 [Derived]（無市值，淨負債不變假設使變動被高估）。Connectivity 同業中位數 6.63x → 6.46x；SI 同業中位數 7.70x → 5.40x（CRWV、NBIS、ORCL 11-20 收盤較 11-13 跌約 17–26%，只影響讀法 1）。EBITDA、營收、淨負債與 NTM 權重仍為 11-06 原值。**未換價同業：無（8 家皆在收盤檔）。**
- 重跑 `KREQ=1 SENS=1`（`JOBS=1`）：`data/kreq_0211.json`（支持現價所需 k：flat 3.14 → 2.95，conv k0 25.2 → 22.8）、`data/sens_v0211_20261121.json`；v0.2.10 的 `kreq_0210.json`、`sens_v0210_20261116.json` 移 `data/_待刪除/`。
- 共識、rf、β、ERP、假設與情境權重不變；版號：`build_spacex.py` `VER`、`v028_post.py`、`gen_html_json.py` 斷言、`make_v02.sh` 預設 0.2.11／20261121 同步；v0.2.10 成品 xlsx 移 `dist/_待刪除/`，舊 HTML 移除。
- 檢查：`make_v02.sh` 內各檢查全過；`check_layout_v13.py --xlsx`、`tools/baseline_coordination/check.py`（0 項不符）通過。

## v0.2.10 改了什麼（2026-11-16；現價與同業報價改 2026-11-13 收盤；工作單 px1113）
- 現價與同業報價改 2026-11-13 收盤（工作單 px1113）：現價 123.62（11-05）→ 139.11（Yahoo Finance 日線，`markets/invest_map/data/closes_20261020_20261113.csv`）；加權目標價 32.73 → 32.97（+0.24，來自同業倍數與庫藏股法等隨價公式）；上檔空間 −73.5% → −76.3%；投資建議強力放空不變（Comparable 上檔空間 −65.2% → −68.8%；讀法 1 目標價 21.41，上檔 −84.6%）。持有期間顯示列改 2026-11-13 → 2027-10-30。
- 同業倍數（MarketScreener EV／NTM EBITDA，2026-11-06 收盤）換到 11-13：`peers_v0210.py` 讀 `peers_*_20261106.json`，倍數與 EV 各乘 11-13 ÷ 11-06 收盤（`closes_20261020_20261113.csv`），輸出 `data/peers_connectivity_20261113.json`、`data/peers_si_20261113.json`。**同業檔沒有市值，故為「倍數 × 價格比」近似 [Derived]（淨負債不變的假設；變動幅度被高估）**，In 頁來源欄同時列 11-06 原值與收盤比。Connectivity 同業（IRDM、TMUS、T、CMCSA、SATS）中位數 6.32x → 6.63x；SI 同業（CRWV、NBIS、ORCL）中位數 7.73x → 7.70x。EBITDA、營收、淨負債與 NTM 權重仍為 11-06 原值。SATS 檔內參考價 94.62 與收盤檔 11-06 的 94.27 不同，換算比以收盤檔為準。**未換價同業：無（8 家皆在收盤檔）。**
- 現價日與同業報價日同為 11-13，Recon 第 7 節的「差一個交易日」註記改寫。評價日股價與 WACC 權益權重（`px_val`）、共識、rf 與其他假設不變。
- 重跑 `KREQ=1 SENS=1`（`JOBS=1`）：`data/kreq_0210.json`（支持現價所需 k：flat 2.88 → 3.14，conv k0 21.9 → 25.2）、`data/sens_v0210_20261116.json`；v0.2.9 的 `kreq_029.json`、`sens_v029_20261115.json` 移 `data/_待刪除/`（`peers_*_20261106.json` 留在 `data/`，供 `peers_v0210.py` 讀）。
- 版號：`build_spacex.py` `VER`、`v028_post.py`、`gen_html_json.py` 斷言、`make_v02.sh` 預設 0.2.10／20261116 同步；README 頁本版要點第一列改為換價說明，v0.2.9 原文保留為下一列。v0.2.9 成品移 `dist/_待刪除/`。
- 檢查：`make_v02.sh` 內各檢查（`check_v02.py`、`tools/in_layout`、敏感度覆蓋、segment_check、`check_company_html.py`、`check_governance`）全過；`check_layout_v13.py`（只有全頁參數代號警告）、`tools/baseline_coordination/check.py` 0 項不符。

## v0.2.9 改了什麼（2026-11-15；Coord 改讀 Wattonomics v0.3.3；估值數值格 0 差異）
- **依據：** Wattonomics v0.3.3（PR #581，已合併）吸收對帳單「20261115 SpaceX／xAI 2025 年底算力實績對 Wattonomics」（Drive `02-AI供應鏈/對帳/`，處理後移 `已處理/`）：xai 2025 年底上線 GW 改讀 SpaceX 424B4 揭露的 0.8 GW（Wattonomics In!J113 `mw_xai` 2025＝800 MW，Decisions GL01-108）；`WIF_PlayerGW_YE_xai_2025` 0.5698 → 0.8000、`_2026` 2.1768 → 2.4070，資本支出與個股模型寫回值不變。
- **快照：** `data/wattonomics_c0_v0.3.3.json`（由 `wattonomics/data/wattonomics_snapshot_v0.3.3.json` 摘同一組名稱與 In 列）；追公式 `data/wattonomics_trace_v0.3.3.json`（main 版 `tools/coord/trace_wattonomics.py wattonomics/model/20261115_Wattonomics_v0.3.3.xlsx … --player xai --year 2026 --manual "mw_xai=公司揭露（…）"`；工具以關鍵字旗標不會自動標 J113，以 `--manual` 補標）。2025 年底路徑改為 F182←F176←F174←In!J113（生效），Epoch 晶片功耗 308 MW × 1.85（F175）變為分支未生效。v0.3.2 兩個 json 移 `data/_待刪除/`。
- **Coord F2 名目算力（規則 v1.4.2 C0 第 2 點）：** 主讀數改「參考（同源校準）」（公司 0.8 vs 層級 0.8，差 0）；原替代讀數改為「對照（已吸收）」＝v0.3.2 舊層級 Epoch × 1.85＝0.570（+40%，即對帳單原差距）；判定列「無可比實績（層級值吸收公司揭露）」；**對帳中 1 → 0**；無可比實績列 4 → 5。xai 路徑上已無可做獨立 C0 的量，要恢復檢驗力需 Wattonomics 對 xai 改用獨立證據（對帳單第四節 (3)，Wattonomics 待辦）。README 頁 v1.3 重點觀察 5 與 HTML 對帳章同步改寫。
- **估值不讀層級 GW：** 加權目標價 32.73、強力放空不變；`tools/xlsx_diff.py` 對 v0.2.8：差異只在 Coord（100 格：版本文字、2025／2026 年底 GW、追公式傾印值、F2 名目算力區塊與計數）、README（A1、build_id、重點觀察 5、版本列）、Sources（Wattonomics 快照列）、Recon!E77–E78（`kreq_029.json` 檔名）、Sens!D104（build_id）。Sens 與 `kreq` 檔改名 v029（內容不變；In 頁輸入指紋不變，模型狀態 CURRENT）。
- **驗證：** `bash spacex/make_v02.sh` 全套（事實總帳、check_v02、in_layout、sens_coverage、segment_check、check_company_html、check_governance）、`tools/company_html/check_layout_v13.py --xlsx`（警告與 v0.2.8 相同）、`tools/baseline_coordination/check.py`（0 項不符）全過。v0.2.8 成品移 `dist/_待刪除/`。
- **獨立核對必修（同版重建，2026-11-15，PR #589；數值格不變）：** Coord!H462（HTML 對帳章「名目算力 2026 年底」說明）原寫「層級 2026 年底 2.177 GW（同源於個股模型寫回）」是 v0.3.2 值，改為 v0.3.3 的 2.407 GW，說明改「2025 年底公司揭露 0.8 GW＋2026 新增 GW（個股模型寫回），兩段皆同源」；`v028_post.py` 改讀快照 `data/wattonomics_c0_v0.3.3.json` 的 `WIF_PlayerGW_YE_xai_2026`／`_2025`，不再寫死。xlsx_diff 對修正前：只差 Coord!H462 與 build_id 文字（README!A1、A61、Sens!D104）。`bash spacex/make_v02.sh` 全套、`check_layout_v13 --xlsx`（警告與修正前相同）、`tools/baseline_coordination/check.py`（0 項不符）全過。

## v0.2.8 改了什麼（2026-11-15；版面 v1.3＋三層協調；數值格 0 差異）
- **依據：** 工作單 `docs/workorders/20261114_第二批13家_v1.3與三層協調.md`（Alphabet v0.3.9 為版面樣板、Oracle 為資金觀點樣板）、`docs/plan/三層基準協調規則.md` v1.4.2 C0 第 2 點、`tools/coord/README.md`、`docs/plan/個股HTML版面規格.md` v1.3。後處理在 `v028_post.py`（只新增、不改既有格），HTML 在 `gen_html_json.py` 的 `_v13()`。
- **版面：** 章節順序＝命題→估值→敏感度→反向 DCF→損益→驅動因子→資金（個別模組）→對帳→資料狀態；估值章第一塊為四個目標價與現價圖，敏感度章前兩塊為加權目標價相對基準龍捲風圖（低案、高案；標籤白話，`TOR_PLAIN`）。PL 頁末新增標準損益表（FY2023A–FY2025A 取 424B4、FY2026E–FY2032E 情境 B、9M26A；GAAP；營業成本與營業費用在預測期按 9M26A 成本占比分攤〔Assumed，不影響營業利益以下〕）。新增 RevDCF 頁（現價隱含：營收規模約 6 倍、企業價值約 7 倍；WACC 反解下界放寬到永續成長率＋0.01 個百分點後有解，3.48%，幾乎等於永續成長率 3%，不具經濟意義；模型 11.4%）。收支關卡與情境 B 現金流移到「資金」模組並加圖。
- **Coord 頁（新）：** F1 讀取層級（Tokenomics v21.10；Wattonomics 不進模型）；F1b 追公式（`tools/coord/trace_wattonomics.py`，main 版，玩家碼 **xai**；傾印存 `data/wattonomics_trace_v0.3.2.json`，v0.2.9 起 v0.3.3）；F2 C0（實績）。
- **追公式結論：** Wattonomics xai 的 2026 年資本支出與新增 GW、2025 年資本支出值都由本模型 v0.2.1 寫回值（In!K215、K216、L215、M215）換算＝同源（寫回值與 v0.2.8 的 CF 頁 FY2026E 相同，無過期差）；只有 2025 年底上線 GW 0.570（Epoch 晶片功耗 308 MW × 1.85）與公司揭露獨立。工具旗標以關鍵字判斷會漏「目標」，人工補標 mw_xai、tgt_xai_27 為公司目標。
- **C0（實績）結果：** 名目算力 2025-12-31 公司 0.8 GW（424B4，IT 口徑，Interested-party KPI）vs 層級 0.570 GW：主讀數 +40%、替代讀數（存量無時差，改用係數區間上緣 0.641；差距最小、最保守的讀法）+25% → **對帳中 1 項**；公司值取捨入下限 0.75 時為 +32%、+17%，判定不變；兩側皆 IT 口徑，換算係數需 2.60（> Epoch 設施係數 2.5）才補足，差距主要來自範圍（含 Colossus II）或 Epoch 時點（估值不讀層級 GW，不觸發兩讀數目標價；對帳單由主控開）。SI 資本支出 9M26 39.995 vs 層級 CY2026 × 9/12 的 −35%、Q3 × 4 的 −20%：層級值同源，標「參考（同源校準）／無可比實績（層級值同源）」，不計入。2026 年底算力、客戶別出租無可比實績；SpaceXAI 每月 1.25 × 36＝45 為既定基準（Andy 11-04「依建議」），S-1 月費路徑（滿載每月約 3.1、上限 120.5、2027Q1 後可 90 天通知取消）只並列，公司 Backlog 62.959 為總額。不做兩讀數目標價（非硬體股）。
- **驗證：** `tools/xlsx_diff.py` 與逐格比對：既有格只差版本與 build_id 文字、`kreq_028.json` 檔名；加權目標價 32.73、評等強力放空不變。`check_company_html`、`check_layout_v13 --xlsx`、`tools/baseline_coordination/check.py`、`check_governance` 全過。Sens 與 `kreq` 檔改名為 v028（內容不變）。舊成品移 `dist/_待刪除/`。

## v0.2.7 改了什麼（2026-11-09；驗收報告採用項中會改數值者；Andy 同日確認採用規劃書）
- **稀釋（J1 選 b）：** 評價股數＝流通股 13.581＋`dil_base` 0.513（RSU 0.142 − Cursor／Mesh 收購授予 0.028；選擇權以庫藏股法：A 股 (0.158 − 收購授予 0.065) × (1 − 27.65 ÷ 現價)、B 股 0.350 × (1 − 8.22 ÷ 現價)；履約價取 424B4 的 2026-03-31 加權值）＝14.094（＋3.8%），用於 DCF。收購授予的選擇權與 RSU（淨 0.092B 股，`dil_cur_net`）只計入分部加總股數：DCF 以 NOPAT 扣股權報酬、`sbc_cur_left` 已在預測期扣除，計入股數會重複；分部加總用調整後 EBITDA（不含股權報酬），必須計入（獨立核對 11-09）。`sbc_cur_left` 22.159 不能逐筆對應這 93M 股（以交割價估約 13.0），收購前服務的替代獎酬 4.181 進了收購對價。績效獎酬 1.333 與 EchoStar 0.262 仍只列 Sens（`dil_x`）：前者達標機率無證據；後者頻譜按成本、價值中性，且 2027-11-30 交割晚於目標日。
- **同業（B3）：** Connectivity 五家、SI 三家改為同一估值日 2026-11-06 收盤、EV／NTM EBITDA（MarketScreener 估值頁，內建瀏覽器讀取；`spacex/peers_v027.py` → `data/peers_*_20261106.json`）。Connectivity 中位數 7.13（FY2026 口徑）→ **6.32**（TMUS）；SI 中位數 → 7.73（只影響讀法 1）。新增 Recon 第 7 節同業可比性（營收成長、EBITDA 率、淨負債 ÷ EBITDA、FCF ÷ EBITDA；資本支出率來源未列，未取得）；不做迴歸（每組 3–5 家）。模型現價日 11-05、同業 11-06（差一個交易日）。
- **Sens 新增兩案：** 不計 RSU 與選擇權 34.10；融資受限（FY2027 起 pace × 0.5）27.56（收支關卡 B −86.1，五年舉債大減）。
- **目標價歸因：** 34.79 →（同業 NTM 口徑）34.10（−0.69）→（RSU 與選擇權稀釋）32.73（−1.37）。評等不變。
- 敏感度 95 案（`data/sens_v027_20261109.json`）：目標價 14.91–236.71；離開強力放空的仍只有 G2 校準＋k 不收斂（236.71，強力買進）、IF_HoldEcon 四世代高成本（70.01，放空）、k 不收斂（64.51，放空）。另依獨立核對：In 頁由兩個原文數字相加減的列（cash_0、cash_ye25、spec_2h、spec_27、debt_1H、eq_1H）改標 Derived；失效條件 1 改寫為「收斂與否」而非 2.9 倍門檻。v0.2.6 成品、敏感度、反解與舊同業檔移 `_待刪除/`。

## v0.2.6 改了什麼（2026-11-09；驗收報告採用項，數值格 0 差異；採用規劃書 Drive `個股模型/SpaceX/20261109_SpaceX驗收v0.2.5_採用規劃書.md`）
- **build_id 與模型狀態（A1）：** `build_id`＝版本＋建置輸入雜湊（`build_spacex.py` 與 `data/` 下非敏感度 json），README!A1、Sens 頁底部、HTML 橫幅與資料狀態三處相同。Sens 頁新增輸入指紋（In 頁 D:F 數值 ×（列 × 3＋欄）加總）：敏感度重算時記下基準檔指紋，與本檔即時指紋或基準目標價不同即顯示 **STALE**（只在 Excel 改 In 頁而未重跑 `SENS=1 bash spacex/make_v02.sh`）。核對：`tools/model_governance/check_governance.py`（make 必跑）。
- **標記（A2）：** In、Q 頁每列單一主要標記；Q 頁以最近一期（2026Q3）原文的標記為主，取自新聞稿的欄位寫在新增的「來源誘因」欄；In!G7 `sh_out` 改 Derived（A＋B 股相加）。Interested-party 列寫來源誘因（公司自揭、法說口頭、賣方）。
- **期間（A3）：** Val 頁並列模型折現期間 395 天（評價日起）與持有期間 359 天（現價日起）。
- **條件式結論（A4）與失效條件（A6）：** Val 頁 `rec_cond`、README 命題回覆、HTML 橫幅改條件式；README 新增主要失效條件三條、風險登錄五項（B5）。
- **刪除未查核數字（A5）：** In!I57 小型發射商「約 10× 以上」。
- **Recon 第 6 節（A6、B1、B2）：** 支持現價所需的 k；k 分項與可觀察程度（公司定價陳述、Tokenomics v21.8 現貨與已實現倍數、AL_SpendBasis 新約區間；每 GPU-hour 價、利用率、合約期限、客戶集中度皆未揭露）；三條 k 路徑（長約鎖價／現貨收斂／供給過剩）對應既有案例；讀法 2 影子效益對已可觀察 AI 產品 EBITDA（FY2027 約 8.7 倍）。
- **融資可行性檢查（B4）：** CF 頁每年淨負債 ÷ 合併調整後 EBITDA（上限 `lev_max` 4.5）與利息保障倍數（下限 `icr_min` 3），超過只 WARN；基準三情境 FY2027–32 皆 OK（情境 C 槓桿最高 1.88）。
- 敏感度整本重跑（`data/sens_v026_20261109.json`）：93 案目標價與 v0.2.5 逐案相同。v0.2.5 成品與敏感度檔移 `_待刪除/`。
- **不採用（見 Drive `個股模型/20261109_個股模型驗收_不需驗收項目.md`）：** 取消 DCF 與 Comparable 加權、驗收者自擬情境機率、開檔雜湊；自用 AI 主值維持讀法 2（Andy 2026-10-27）。

## v0.2.5 改了什麼（2026-11-06；只換現價）
- Andy 2026-11-06 07:32「請所有個股都換成十一月五號的收盤價」：In 頁 `px` 143.89（10-29）→ 123.62（11-05 收盤；Yahoo Finance、Benzinga 兩來源，`docs/reports/20261105_收盤價_個股換價來源.md`）。
- WACC 權益權重用評價日股價 `px_val`（9-30 收盤 150.86），不受現價影響，故 DCF、分部加總、加權目標價 34.79 全部不變；上檔空間 −75.8% → −71.9%，強力放空不變；現價隱含 NTM EV/EBITDA 隨之下降。
- 敏感度整本重跑（`sens_v025_20261106.json`）：93 案目標價逐案與 v0.2.4 相同；評等依新現價重判，`k_flat` 高 由強力放空改為放空。v0.2.4 成品移 `dist/_待刪除/`。

## v0.2.4 改了什麼（2026-11-05；只改展示層，數值格 0 差異）
- HTML 新版面（Andy 2026-11-05 18:43–19:24，規格 `docs/plan/個股HTML版面規格.md`、`tools/company_html/README.md`）：投資建議橫幅（加權與 Comparable 兩個目標價）置頂；命題分三點、命題回覆摺疊在命題下方；重點觀察白話；參數依業務分「發射／Starlink／xAI 算力／全公司」四塊；估值、對帳、敏感度只列主要項目其餘摺疊；DCF 折現率直接顯示；版本要點與驅動 → 推導對照表移附錄。
- README 頁新增「展示層」與「命題回覆」兩段（公式帶數字），A3、A6–A8 原文保留給下游。敏感度未重跑（基準不變），`sens_v023_20261104.json` 改名 `sens_v024_20261105.json`；v0.2.3 成品移 `dist/_待刪除/`。

## v0.2.3 改了什麼（2026-11-04；報告 `docs/reports/20261104_spacex_v0.2.3_TK快照v21.10.md`）
- Tokenomics 快照 v21.9 → v21.10（`data/tokenomics_snapshot_v21.10.json`，`20261104_Tokenomics_v21.10.xlsx`，master eded8e6；名稱清單同 Alphabet；`--check` 通過）。契約名稱值的變動只在 `IF_NonNV_Out_TPU`（本模型不讀）。
- 與 v0.2.2 逐格比對 17 格不同，全是版本與快照說明文字；數值格 0 差異，加權目標價 34.79、強力放空不變。敏感度 93 筆重跑，逐一相同（`data/sens_v023_20261104.json`）。G2 校準未重解。v21.9 快照、`sens_v022_20261104.json`、v0.2.2 成品移 `_待刪除/`。

## v0.2.2 改了什麼（2026-11-04；報告 `docs/reports/20261104_spacex_v0.2.2_TK快照v21.9.md`）
- Tokenomics 快照 v21.7 → v21.9（`data/tokenomics_snapshot_v21.9.json`，master 7276259；名稱清單同 Alphabet）。契約名稱值的變動只在高成本欄（v21.8）與 `IF_NonNV_Out_TPU`（本模型不讀）。
- 與 v0.2.1 逐格比對：只有版本與快照說明文字、In 頁 F77:F80（`he_*` 敏感度高）、Sens 第 66、68 列不同；加權目標價 34.79、強力放空與其他數值全部相同。
- Sens：`he_all` 高 87.15 → 73.58（放空，同級）；`tk_all` 高 65.59 → 52.94（強力放空，同級）。G2 校準 `data/g2cal_v021_20261030.json` 未重解（基準不變）。v21.7 快照、`sens_v021_20261030.json`、v0.2.1 成品移 `_待刪除/`。

## v0.2.1 改了什麼（工作單 `docs/workorders/20261030_SpaceX_v0.2.1_一致性小修.md`；報告 `docs/reports/20261030_spacex_v0.2.1.md`）
- **以融資取得 PP&E 的算法統一（第 1 點）**：pace 的 SI 投資季速 `si_cx_rr`＝Q4 SI 現金資本支出 34.06 ÷ (1 − fin_sh 8.93%)＝37.40（＝Thesis Q4 26 SI 投資；融資比例隨建置規模放大），不再「＋9M 以融資取得 PP&E 季均 1.307」（v0.2 35.37）。目標價 +0.62。
- **pace 分母改 FY2027 新增世代組合（第 2 點）**：Thesis 新增 `cxgw27`＝am_27 × GB300 IT＋(1 − am_27) × VR200 IT＋自建 × 機房＝46.31（v0.2 用 GB300 43.64）；pace＝4 × 37.40 ÷ 46.31＝3.23 GW／年（v0.2 3.24）。FY2027 SI 投資＝4 × Q4 26 SI 投資＝149.61（差 0；check_v02 容差 1%）。目標價 −0.66。
- **In 頁 pace 低／高（第 3 點）**：採「build 時由同一函式產生、check 比對」——`build_spacex.py` 的 `pace_of(cx)` 同時產生基準參考值與低／高（Q4 指引 35／40 → 2.99／3.47），`check_v02.py` 以重算後模型的 q4cash、fin_sh、cxgw27 同式重算低／基準／高三欄比對（容差 5e-4）。不改成 Excel 公式的理由：`sens_v02.py` 從未重算的建置檔讀 D／F 欄數值，公式會讀成字串；且 D／F 欄公式須引用 cx_q4 的 D／F 欄，觸及原則第 8 節「主模型不讀敏感度欄」的檢查。
- **G2 記錄 Andy 決定**：2027Q1 營收指引只校準、不硬套——Andy 2026-10-30 17:15 回覆「同意，請繼續」（原為預設）。G2 校準 k0 因 FY2027 營收隨 pace 變動而重解：4.8197 → 4.8227（`data/g2cal_v021_20261030.json`）。
- 腳本沿用 v02 名稱：`make_v02.sh` 以 `VER`（現預設 0.2.7）決定成品與敏感度檔名，`G2CAL=1` 先重解 G2；`waterfall_v02.py` 以 `WF`（預設 v021＝v0.2 → v0.2.1 兩步；`WF=v02`＝v0.1 → v0.2）區分；`build_spacex.py` 的 `SPCX_STAGE` 新增 8、9。v0.2 成品、敏感度與 G2 校準檔移 `dist/_待刪除/`、`data/_待刪除/`。

## v0.2 改了什麼（工作單 `docs/workorders/20261030_SpaceX_v0.2_原文換版與法說指引.md`；報告 `docs/reports/20261030_spacex_v0.2.md`）
- **原文換版（G5）**：`facts_v02.py` → `data/spacex_facts_v02.json`（424B4 最終招股書 FY2025／FY2024、2026Q2 10-Q 附註、兩次法說的指引數字與 ≤10 字短句；逐字稿不入庫）。FY2025 分部對帳差額 0；Space FY2025 資本支出 3.832 原文確認（v0.1 判為媒體混用，有誤）；2024 年底名目算力 0.3（v0.1 判斷 0.15）。Q 頁新增 2025Q4（＝FY2025 − 9M25）。
- **法說指引入基準（G1、G3）**：Q4 26 合併資本支出 37.5（SI＝37.5 − Space − Connectivity 3.437＝34.06，隱含 SI 占 90.8%）；2026 年底名目算力 2.75 GW；FY2027–28 pace＝(34.06＋以融資取得 PP&E 季均 1.307) × 4 ÷ 每 GW 投資 43.64＝3.24 GW／年（二修：與 Q4 同一拆法，不再用 9M 占比 83.2%；v0.1 1.63）。
- **只作檢查或 Sens（G2、G3、G4、G6、G7）**：2027Q1 營收指引 33–37 與 12 月 ARR 1,000 億列 Recon 第 5 節（模型 2027Q1 約 20.8，低於下緣；G2 不硬套指引：Andy 2026-10-30 同意）；Musk 2027 年底 13 GW 列 Sens「管理層路徑」；k0 以 2026Q2 校準列 Sens；Cursor 法說口徑與 backlog 列 Recon。 二修新增 Sens「G2 校準：k0 使 2027Q1 營收＝35」（k0 4.82）與「G2 校準＋k 不收斂」。
- **v0.1 遺留小修**：(a) 分部加總讀法 2 刪除無對應扣除的自用 AI 營運成本加回（−0.51／股；讀法 1 改扣）；(b) FY2027 年底淨現金只扣融資租賃年底餘額（+0.01）。
- **目標價歸因**（`waterfall_v02.py` → `data/waterfall_v02_20261030.json`）：28.76 →(a) −0.51 →(b) +0.01 → G5 −0.02 → G1 資本支出 −1.81 → G1 年底 GW +3.01 → G3 pace（9M 占比）+4.51 → pace 一致性（Q4 拆法）+0.88 → 34.83。

## 重點觀察（數字取自成品 Excel）
1. 目標價 32.73＝DCF 22.49 與分部加總 42.97 各半；情境 A／B／C 為 50.95／31.39／17.20（v0.2.7）。現價隱含 EV ÷ 目標時點 NTM 調整後 EBITDA 約 15.9 倍，本模型分部加總隱含 6.5 倍（情境 B）。FY2027 營收 106.2（v0.2 106.3、v0.1 86.2）。
2. S2 比值：2026Q3 校準 k0＝1.87；FY2028 A／B／C＝1.73／1.56／1.43（k 假設路徑內插，v0.2.1 未改）。名目算力 2026 年底 2.75、FY2028 年底 9.21 GW；SI 投資 FY2027 149.6（＝4 × Q4 26 SI 投資 37.40）、FY2028 158.3。
3. 收支關卡 A／B／C＝−176.6／−248.5／−300.9（v0.2 B −249.7、v0.1 B −84.1）；公司口徑 −121.0／−192.9／−245.3；五年新增舉債 B 138.2（FY2027 61.6）。指引的資本支出步調使 IPO 現金在 FY2027 用盡。

## 結構（三層）
| 層 | 內容 | 頁 |
|---|---|---|
| 命題模組 | SI 名目算力（IT 口徑 GW，評價日 1.7；2026 年底 2.75 指引中值）＋每年新增 pace＝SI 投資季速（Q4 SI 現金資本支出 34.06〔37.5 − Space − Connectivity〕÷ (1 − fin_sh)＝Q4 SI 投資 37.40）× 4 ÷ FY2027 新增世代組合每 GW 投資（GB300／VR200 IT 各半＋自建 90% × 機房 46.31）＝3.23 GW／年（FY2027–28，FY2029 起收斂）；對外 GW＝× ext_sh 72%（Customer B 衍生）；每 GW 年營收＝k × 機隊持有成本（k 由 k0 1.87 線性收斂到 FY2030 情境值）；GW → SI 投資 → AI 折舊；自用 GW → 讀法 2 影子效益 | Thesis、Seg |
| 營收分部 | **Space**（Launch Services＝客戶發射 × 每次收入；Launch & Development）、**Connectivity**（Consumer＝平均訂戶 × ARPU × uplift 1.178；Enterprise & Government）、**SI**（Advertising；SI Solutions & Infrastructure＝SI 對外雲端服務＋Grok／Cursor／X 訂閱、資料授權與 API 兩條命題子列）。**情境軸＝SI 的 k（A 1.6／B 1.25／C 1.0）與 Starlink FY2027 淨增（7.0／5.5／4.0 百萬）** | Seg |
| 損益表 | 分部調整後 EBITDA（Space 利益率 −5.9% → 20%；Connectivity 63.9%；SI＝對外出租營收 − Tokenomics 營運費用＋SI 其他 × 16.9% − 自用增量營運費用）− 折舊 − 股權報酬（含 Cursor 收購後服務期 22.2，直線到 2029-06）→ 分部營業利益 → 合併 → 利息、稅（明確期 12%）→ EPS | PL |

之後：CF（收支關卡口徑與公司口徑；Valor 失敗售後租回本金列融資；EchoStar 頻譜按成本、價值中性）、Val（DCF 50%＋分部加總 50%；情境 25／50／25；SOTP：Connectivity 電信同業 EV／NTM EBITDA 中位數 6.32×（v0.2.7；v0.2.6 為 FY2026 口徑 7.13×）、SI 其他 EV／NTM 營收 5×、SI 對外出租自身 DCF、Space EV／營收 3×；明確期稅率 12%、終值期 21%）、Recon（v0.2 新增第 5 節：法說指引校準檢查 G2 與對照 G3、G6、G7）、Sens（92 案整本重算）、Sources。

**敏感度（v0.2.1 時的 92 案描述，最新見 v0.2.7 段：95 案 14.99–237.54）**：G2 校準＋k 不收斂 247.14（+610.5%，強力買進）與 IF_HoldEcon 四世代高成本 87.15（+150.5%，放空）是僅有的兩案離開強力放空；其次 k 不收斂 +95.1%、Tokenomics 一致高成本 +88.6%、IF_HoldEcon 低成本 −53.3%、G2 校準（k0 4.82）+40.2%、讀法 1 −35.1%、管理層路徑 13 GW +32.9%；k0 以 2026Q2 校準 −15.1%。設計特性：k0 隨持有成本重新校準、FY2030 k 為固定倍數，故持有成本同時推動營收。FY2028 S2 比值是 k 假設路徑的內插，不是模型產出。

## 已知限制
- **SOTP 的 NTM 含 FY2027 11–12 月**（v0.2 獨立核對非阻擋建議 3；v0.2.1 只註明、不改）：目標時點 2027-10-30，分部加總的 NTM 指標＝FY2027 × w_ntm27（62 ÷ 365，即 2027 年 11–12 月）＋FY2028 ×(1 − w_ntm27)，以年度值按天數加權近似，未拆季度路徑。
- FY2027 SI 投資＝4 × Q4 26 SI 投資只在基準成立；管理層路徑案（mgmt_gw27＝1）FY2027 新增改為 13 − 2026 年底，不適用。FY2028 新增全為 VR200 錨，FY2028 SI 投資 ÷ pace 高於 cxgw27（每 GW 投資隨世代上升，屬設計）。

## 驅動 → 推導對照表
| 頁 | 輸入（In 頁鍵） | 推導量 | 因果方向 |
|---|---|---|---|
| Thesis | gw_0、si_cx_rr → pace、ext_sh、mix0_*、selfb、Tokenomics IF_HoldEcon／OpexGW／CapexIT／Facility | SI 名目算力、對外／自用 GW、SI 投資、AI 折舊、自用增量成本、影子效益 | SI 投資 ÷ 每 GW 投資 → GW；GW → 投資 → 折舊 → SI 營業利益 |
| Seg | k30_A／B／C、conv_k、g27_nr、gl_nr、gl_ads、nl_*、g_rpl、gl_ld、nadd_A／B／C、g_arpu、gl_eg | 三分部、六條官方子列、兩條 SI 命題子列、合併營收 | 對外 GW × k × 持有成本；發射 × 每次收入；訂戶 × ARPU |
| PL | m_spl、m_cn、m_so、sbcr_*、sbc_cur_left、da_*、tax | 分部調整後 EBITDA、分部營業利益、淨利、EPS | 分部營收 → EBITDA − 折舊 − SBC → 營業利益 → EPS |
| CF | wc_k、cx_cn、cx_spl、fin_sh、mat_*、lease_*、spec_*、min_cash | 兩種口徑 FCF、新債、淨現金、收支關卡 | 淨利＋折舊＋SBC − 資本支出 → FCF → 舉債 |
| Val | rf、beta、erp、kd、g_tv、ronic、同業倍數、evs_space、tp_w*、w_dcf | DCF、分部加總、目標價、評等 | 無槓桿 FCF 折現＋分部 EBITDA × 倍數 → 情境加權 → 50／50 |
| Sens | In 頁敏感度低／高 | 加權目標價變動 | 一次改一個輸入 |

## 口徑與資料說明
- **名目算力（nameplate compute）**：10-Q 定義為安裝 GPU × all-in power，排除冷卻與設施負載 → IT 口徑，與 Tokenomics Interface 第 1 列 IT 關鍵電力同口徑，不乘 PUE；含對外出租、推定不含第三方雲（S6）。設施口徑讀法只列 Recon 對照。
- **歷史欄**：Q 頁 2025Q2–2026Q3、9M25、9M26、FY2025（424B4 原文，比較期依共同控制追溯重編）、2025Q4（衍生）。成長起點仍用 9M 年增：近四季年增需 2024Q4（9M2024 未揭露），FY2025 的 Connectivity、SI 子列 424B4 亦未揭露（G5 無法改用近四季）。
- **Cursor**（2026-08-14 併入，Q3 只含約 1.5 月）：預測以備考全季為起點（Q4 26 加 0.539）。
- **同業樣本小**：Connectivity 五家、SI 三家（v0.2.7 起皆為 MarketScreener 2026-11-06 收盤、EV／NTM EBITDA）；Space 無直接上市同業（EV／營收判斷）。
- **敏感度欄只用於 Sens 頁**；主模型公式不讀 In 頁 D／F 欄（check_in_layout 無警告）。
- **Tesla 合併評估**（董事會特別委員會）不建模，列事件風險；EchoStar 交割發行約 261.8M 股與績效獎酬等稀釋只在 Sens（dil_x）。

## 檔案
| 檔案 | 內容 |
|---|---|
| `build_spacex.py` | Python → Excel 產生器（openpyxl，全部活公式；藍字輸入、黑字公式、黃底判斷題） |
| `facts_2026q3.py` | 10-Q 與新聞稿兩讀 → `data/spacex_facts_2026q3.json`（A 段；B 段依審查修正） |
| `facts_v02.py` | v0.2 事實增補（424B4、2026Q2 10-Q、法說指引；逐字稿不入庫，本機有逐字稿時重讀核對）→ `data/spacex_facts_v02.json` |
| `sens_v02.py` | 敏感度：一次改一個 In 頁輸入、整本 LibreOffice 重算 → `data/sens_v025_20261106.json`（v0.2.4 沿用 v0.2.3 結果；v0.1～v0.2.2 結果在 `data/_待刪除/`） |
| `waterfall_v02.py` | 目標價歸因瀑布：`WF=v021`（預設）v0.2 → v0.2.1（SPCX_STAGE 7–9）→ `data/waterfall_v021_20261030.json`；`WF=v02` v0.1 → v0.2（0–7）→ `data/waterfall_v02_20261030.json` |
| `g2cal_v02.py` | 二修：解 G2 校準 k0（情境 B 的 2027Q1 營收＝35）→ `data/g2cal_v021_20261030.json`（v0.2.1 重解 4.8227；只供 Sens 的 k0_ovr；v0.2 的 4.8197 在 `data/_待刪除/`） |
| `check_v02.py` | 成品核對：公式錯誤 0、核對列 0（分部對帳、子列、命題子列）、敏感度未過期、固定列標籤存在 |
| `gen_html_json.py` | 由列號對照產生 `html.json`（勿手改 html.json） |
| `make_v02.sh` | 一次跑完：事實總帳（v0.1＋v0.2）→（敏感度）→ 建置 → 重算 → check_v02 → check_in_layout → check_sens_coverage → check_segments → HTML 與檢核 |
| `segments.json` | 官方分部宣告（`tools/segment_check/check_segments.py spacex` 符合） |
| `dist/20261109_SpaceX個股模型_v0.2.7.xlsx`／`.html` | 成品（v0.1～v0.2.6 成品移 `dist/_待刪除/`） |
| `docs/reports/20261030_spacex_v0.2.1.md` | v0.2.1 報告；v0.2 報告 `docs/reports/20261030_spacex_v0.2.md`；v0.1 B 段報告 `docs/reports/20261030_spacex_v0.1.md`；A 段事實總帳報告 `docs/reports/20261030_spacex_v0.1_A段_事實總帳.md` |

## 建置
```
bash spacex/make_v02.sh            # 沿用已提交的敏感度結果（VER 預設 0.2.7、VDATE 預設 20261109；KREQ=1 重解支持現價所需的 k、SENS=1 重跑敏感度）
SENS=1 bash spacex/make_v02.sh     # 改了任何輸入或公式時重跑敏感度（約 2 分鐘，JOBS＝2）
G2CAL=1 SENS=1 bash spacex/make_v02.sh   # 影響 FY2027 營收的改動（如 pace）：先重解 G2 校準 k0
python3 spacex/waterfall_v02.py /tmp/wf spacex/data/waterfall_v021_20261030.json   # 歸因瀑布 v0.2 → v0.2.1（WF=v02 為 v0.1 → v0.2）
```
**工作表**：README → In → Q → Thesis → Seg → PL → CF → Val → Recon → Sens → Sources。金額 US$B；FY2026＝9M 實績＋Q4 模型（欄 E＝9M26A、F＝Q4 26E）；明確期到 FY2032；評價日 2026-09-30；目標價時點 2027-10-30。
