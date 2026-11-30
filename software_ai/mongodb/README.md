# software_ai/mongodb/ — MongoDB（MDB）個股模型 v0.1（原型 U：Atlas 按用量計價＋Enterprise Advanced 授權訂閱）

**v0.1（2026-11-29；第二批工作單 G11）：** 首版，樣板 `software_ai/snowflake/`（v0.2.3）、參照 `software_ai/datadog/`。資料截止 2026-11-29；最新已公布季 Q2 FY27（截至 2026-07-31）；**Q3 FY27 尚未公布（預計約 2026-12-01），未納入**。股價基準日 2026-11-27（收盤 320.12 美元；單一來源）。本版未做事前驗證。

**建置：** `bash software_ai/mongodb/make_v01.sh`（`SENS=1 JOBS=2` 重跑敏感度與反解，101 案＋2 項反解約 20 分鐘）。成品 `dist/20261129_MongoDB個股模型_v0.1.xlsx`／`.html`。數字由成品公式組字（README 頁、HTML）；本檔只記結論摘要與診斷。

**結論（情境加權；US$）：** DCF 95.01、Comparable（P/S 主腿）476.66、加權目標價 285.84（50／50），上檔 −10.7%，估值評等與投資建議皆為**中立**；收支關卡通過（FY2026–FY2030 公司口徑自由現金流合計 4,006 百萬美元）。三情境加權目標價 A／B／C＝306.58／285.19／266.38。

## 命題與結構
**命題：** AI 進入按用量計價的資料庫後，Atlas 營收＝核心 Atlas 消耗＋AI 工作負載；AI 淨效果＝AI 營收增量 − 核心被替代的侵蝕 − 推論成本。AI 營收＝基準消耗 B ×（代理工作負載乘數 w ＋ 呼叫數 j × 每次推論成本 ×（1＋轉售加成 U_mk））。推論成本只讀 Tokenomics v22.0 快照（`data/tokenomics_snapshot_v22.0.json`，任務 2「推理聊天」作為嵌入／重排序呼叫的上界代理），不自行估 token 價格。**EA and other（授權訂閱）與 Services 為獨立營收線，不受 AI 命題驅動**；EA 下半年年增 +8%（Assumed，−5%～+20%），因 H1 FY27 受多年期授權認列時點墊高。

**結構：** README、In、Q（歷史、規模經濟迴歸、營運資金）、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources。營收分部列：營收合計（單一營運分部）、Subscription revenue、Atlas-related revenue、MongoDB Enterprise Advanced and other、Services revenue，加命題子列（核心 Atlas 消耗、AI 工作負載營收）。損益表為非 GAAP 口徑；DCF 的 EBIT＝非 GAAP 營業利益 − 股票薪酬及相關費用（SBC 不加回；採非 GAAP 調節項，含雇主薪資稅與中國 SAR）。無借款、無非控制權益；股權橋用 RSU、PSU（基準 0，Sens 計入）、選擇權庫藏股法，評價股數 85.27 百萬。

## 估值要點（US$）
- 無風險利率讀 `software_ai/data/batch2_market_params.json`：US 4.85%（FRED DGS10，2026-11-25）；Beta 1.74 單一來源（5 年，StockAnalysis），Blume 調整後 1.496；WACC 12.3%。
- **P/S 主腿（G7）：** 同業現價中位 P/S 13.99（五家：SNOW 17.92、DDOG 13.99、NET 38.92、DT 6.17〔價格日 2026-11-24，逾期〕、ESTC 4.76；MDB 自身 9.27）× rel_mult 0.801 ＝ 套用 11.21 倍 × 目標時點 TTM 營收（FY2027 與 FY2028 依日數加權）÷ 評價股數。rel_mult 讀共用庫 `relmult_hist/out/mongodb.json`：PS 讀數 0.829、PSG 讀數 0.774、geo_base 0.801；divergence 6.6%；Sens 低／高 0.499／1.272。
- **對照：** 同業現價中位 P/S 若改為資料庫最近一季（2026-06-30）中位 18.7，加權目標價 366.1。
- **SBC 加回 DCF 對照讀數**（EBIT 不扣 SBC；只作對照，不進加權）：DCF 目標價 175.15（比標準 DCF 高 80.14）。
- **DCF 與 Comparable 落差**（情境 B）382.9 美元，其中 SBC（DCF 扣、P/S 未扣）約 81.4，其餘為倍數水準、時點與槓桿的殘差。MDB 目前 P/S 9.27 倍遠低於 P/S 主腿所套用的 11.21 倍；若 MDB 回到同業中位 P/S，隱含價格 483（Val 頁 rerate）。
- **反解**（Recon，整本重算二分法）：加權目標價＝現價需 opx_v 降至 0.229（基準 0.361）或 rel_mult 升至 0.916（基準 0.801）。
- **敏感度**：評等對 rel_mult（0.499 → 放空，−31.4%；1.272 → 買進，+49.0%）與 w_dcf（0.3 → +26.7%；0.7 → −26.7%，放空）最敏感；營業費用與股票薪酬全期持平於 LTM 為 −13.6%。

## 合理性關卡診斷（G3 第 4 條；當期判定見 Recon 第 6 節、README 頁 A41）
**觸發 0／4：** DCF 目標價÷現價 29.7%（未低於 25%，但接近門檻）；三情境企業價值最小值 2,763 百萬美元（為正）；評等中立；FY2027 營收差距 +2.5%（本模型 3,086 對指引中點 3,010）、非 GAAP 營業利益率差距 +8.9%（22.6% 對 20.8%）均未超過 10%。

**但有三項接近或超過門檻的偏離，須如實揭露（不影響關卡判定，影響信任度）：**
- **非 GAAP 營業利益金額高於指引：** 本模型 FY2027 為 698.7 百萬美元，指引 616.3–636.3（中點 626.3），差 +11.6%；FY2027 非 GAAP EPS 7.18 對指引 6.39–6.58（共識 6.54），差約 +9.8%（對共識）；FY2028 EPS 9.53 對共識約 7.85（推算值），差約 +21%。原因：營業費用依實績迴歸（固定 490.4＋變動 0.361×營收）得 FY2027 營業費用 1,605（占營收 52.0%，低於 LTM 53.8%），規模經濟外推使營業利益率高於指引；H1 非 GAAP 營業利益率 24%（Q2）受 EA 授權時點墊高，Q3 指引約 20%，模型下半年隱含約 24%。這是迴歸對近期規模經濟外推偏樂觀，本版未對指引校準（G3：不得用指引反推參數），僅在此揭露；Sens 的全期持平與六點斜率案例提供下緣。
- **DCF 對現價僅 29.7%：** 原因與 Snowflake 同構：(1) SBC 約占營收 20%，扣除後 FY2032 EBIT 率偏低（見 Val／RevDCF）；(2) WACC 12.3%（Beta 1.74、無風險利率 4.85%）；(3) 標準規格終值從 FY2033 起 g＝3%、RONIC＝WACC，成長不創造價值，永續價值占 EV 約 79%，對仍有約 11% 年增的 FY2032 系統性偏低。
- **Comparable 遠高於現價（477 對 320）：** 來自同業中位 P/S 13.99 倍（五家小樣本，NET 38.9 與 SNOW 17.9 拉高；ESTC 4.8 與 DT 6.2 拉低），且 rel_mult 0.801 高於 MDB 當前相對值（9.27÷13.99＝0.66）。主腿對同業選擇高度敏感；不調整、只揭露。

結論：中立（−10.7%）由兩條互不一致的腿平均而成，評等對 w_dcf 與 rel_mult 敏感（見上），不應視為高信賴結論。是否採信由 專案負責人判斷。

## G2 十條逐項
1. 以揭露校準 token 與推論成本：部分做到。MongoDB 未揭露 token／嵌入／重排序呼叫量；僅以任務 2 推理聊天市場價作上界代理；推論成本占訂閱營業成本比例（FY2032 情境 B）見 README 頁 A8，無公司揭露可對照。
2. 聯動 Sens：做到（`g_px` 與 `g_px_rs` 聯動；w、e、mk、sbc_v 三情境同步案例）。
3. 費用率持平：改為規模經濟；持平放 Sens 下緣。
4. 股數、RSU、選擇權：做到（10-Q 2026-07-31；RSU 4.633M、PSU 0.207M〔基準不計〕、選擇權 0.081M@10.22；Sens 含不計案例）。
5. 淨債務不含營業租賃：做到（債務 0；融資租賃 26.4 計入；營業租賃 28.6 不計）。
6. P/S 口徑一致：做到（股權口徑，不加淨現金；無非控制權益，不扣）。
7. 收支關卡列：做到（`check_rating_gate --strict` 通過）。
8. 公式組字 README 與 DCF／P/S 分解：做到。
9. 反解寫入 Recon：做到（opx_v 0.229；rel_mult 0.916）。
10. 逾期標記：做到（DT 價格日 2026-11-24 標逾期；其餘同業價格日 2026-11-27；rf 日期 2026-11-25）。

## 核對結果（本次實際執行，`make_v01.sh` 與其輸出）
LibreOffice 重算錯誤值 0；`scan_excel_compat.py`（定義名稱 92 個、公式 2,082 格、最長字串常值 138 字元、不合規 0）；`check_segments`、`check_in_layout`、`check_sens_coverage --require-keycol`（43 鍵皆有案例）、`check_company_html`、`check_layout_v13`、`check_governance --html`、`check_rating_gate --strict` 皆通過。`check_layout_v13` 有四項「可見文字含參數代號」警告（rel_mult、g_px 等，樣板同型），未擋關。HTML 無外部網址、無人名。

## 檔案
`build_mongodb.py`（Excel 產生器，全部活公式）、`sens_mongodb.py`、`gen_html_json.py`、`scan_excel_compat.py`（G11 第 8 條掃描）、`facts_mongodb.py`（產生 `data/facts_mongodb.csv`）、`segments.json`（副本 `data/segments.json`）、`html.json`、`make_v01.sh`、`data/`（`research_mongodb.md`、`facts_mongodb.csv`、Tokenomics 快照、`peer_ps_20261127.json`、`relmult_mongodb.json`、`sens_v01_20261129.json`、`kreq_v01.json`、`tk_names.txt`）、`dist/`。共用路徑只新增：`data/relmult_hist/companies.d/mongodb.json`、`peer_ps.d/20261127/mongodb.csv`（及其 `out/` 產物）；`raw/MDB.txt` 與五家同業 raw 已存在，未覆寫。

## 固定規格（寫入 README 以便檢查）
列標籤與 Val 頁相同：「DCF」「Comparable」「加權目標價」「估值評等／入不敷出判定／投資建議」；用語 P/S；Comparable 主腿＝同業現價中位 P/S × rel_mult（geo_base）× 目標時點 TTM 營收 ÷ 稀釋股數；Sens 含 ps_only、psg_only、sens.low／high 與同業 P/S 資料庫最近一季案；定義名稱不得像儲存格位址或以 R／C 加數字開頭，公式字串常值不超過 255 字元（`scan_excel_compat.py`）；HTML 無外部網址與人名；共用 `tools/fcff_dcf.py` 固定字樣含人名，於 `build_mongodb.py` 寫檔前替換為「專案負責人」。

## 不適用與未做
- Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：不適用（MongoDB 不自建算力）。
- 三層基準協調（Coord、C0、兩讀數）：不適用（非 Siliconomics 覆蓋）。
- 事前驗證：未做。獨立數字核對：本代理未能另派未參與製作的代理，僅做 facts CSV 與 xlsx Q 頁的程式比對（見交付回報）。
- 分部營業利益：無（單一營運分部）。展示層數字一致性檢查（`check_display.py`）：本版未建。
- 同業前瞻 P/S、前瞻 P/E：本版不使用（已移除樣板中的前瞻對照表）。
- Firebolt 收購（2026-11-17 公告，價格未揭露、未交割）：未入模型。執行長辭任（2026-09-28）與繼任：無法量化，未建模。

## 已知限制與未找到
- Q3 FY27 實績尚未公布；FY2027 Q3、Q4 為假設（q3g、q4g、ea_h2g、ps_h2r）。
- 未找到：AI 營收金額與占比（只稱 AI 原生客戶為 Atlas 營收低個位數百分比）、AI 專屬毛利率、NRR、Atlas 與 EA 分開的毛利、FY2022–FY2023 的 Atlas／EA 拆分、嵌入與重排序的 Tokenomics 價格、數值型 FCF 指引、第二來源 Beta、第二來源 2026-11-27 收盤價、2026-10-12 的 8-K（Item 5.02）內容、2026-09-29 後新增 10 億美元買回授權（二手來源，未核對）。
- DT 價格日 2026-11-24（逾期）；ESTC TTM 營收為四捨五入值；FY2028 共識由年增率反推。
- Comparable 同業僅五家；中位數與 rel_mult 對同業組成敏感。
