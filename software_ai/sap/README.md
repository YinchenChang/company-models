# software_ai/sap/ — SAP（SAP.DE，法蘭克福 Xetra，EUR，IFRS）個股模型 v0.1（原型 S：記錄系統 × 代理取用費）

**本版未做事前驗證。** 工作單：`software_ai/docs/workorders/20261129_第二批_個股模型.md`（G11）與 `20261116_第一批_研究包與單位經濟.md`（G、G2–G10）。本家為 ERP 次產業的樣板（G11 第 10 條）。

**建置：** `bash software_ai/sap/make_v01.sh`（`SENS=1` 重跑敏感度與反解；`WD`、`JOBS` 可由環境變數指定）。成品 `dist/20261129_SAP個股模型_v0.1.xlsx`／`.html`。投資建議、目標價與各數字見成品 README 頁與 HTML（由公式組字，本檔不手寫數字）。

**命題：** AI 進入企業軟體後，SAP 每單位營收的 AI 淨效果＝代理取用費增量 − ERP 計價基礎被代理替代的侵蝕 − 推論成本。Cloud ERP Suite 沿「無代理替代的對照路徑」成長，情境自 FY2028 起分化：依使用者計價的比例（`ex`）× 替代率（`rho`），加代理加深（＋）或繞過（−）記錄系統的額外增減（`ds`）；代理取用費增量（歸 Cloud，本模型拆分、非公司揭露）＝動作數 × 每動作實現單價（AI Units 計價）；推論成本＝動作數 × 每動作 token × 市場價，只讀 Tokenomics v22.0 快照（`data/tokenomics_snapshot_v22.0.json`）。

**結構：** README、In、Q（法定申報歷史）、Q4E（FY2026＝9M 實績＋第四季預估，三情境共用）、Seg（命題與營收推導）、PL（標準損益表、分部營收與對帳、三情境）、DCF、Val、RevDCF、Recon、Sens、Sources。官方分部兩個（20-F 附註 C.1）：Applications, Technology & Support 與 Core Services；營收列取公司揭露的營收類別與 Cloud 三條產品線。

**情境：** A 樂觀／B 基準／C 保守，在 `rho`、`ds`、`gt0`、`dp` 上分化（依據與標記見 In 頁）；權重 25／50／25。

**估值：** FCFF DCF（FY2026 評價日後一小段到 FY2032，期中折現，RONIC＝WACC，g＝3%）與 Comparable（主腿 P／S：同業中位 P／S × rel_mult × 目標日 TTM 營收，減非控制權益，÷ 評價股數）50／50 加權。同業為 CRM、NOW、WDAY、ADBE、INTU 五家（價格日 2026-11-25／27；HUBS 價格過舊且客群為中小企業而排除）；同業價格與 TTM 取自另一代理建檔的 `peer_ps.d/20261127/adobe.csv`（唯讀引用，已於 `sap.csv` 標示）。

**檔案：** `build_sap.py`（Excel 產生器，全部活公式）、`sens_sap.py`（敏感度，整本重算）、`kreq_sap.py`（主導變數整本重算反解）、`gen_html_json.py`、`html.json`、`segments.json`、`make_v01.sh`、`data/`（研究包 `research_sap.md`、`facts_sap.csv`、`consensus_sap.json`、Tokenomics 快照與 `tk_names.txt`、`sens_v01_20261129.json`、`kreq_v01.json`）、`dist/`。另新增 `software_ai/data/relmult_hist/companies.d/sap.json`、`out/sap.json`、`peer_ps.d/20261127/sap.csv`、`out/peer_ps_20261127_sap.json`。

## 本次產業的單位經濟原型（G11 第 10 條；ERP 次產業樣板）
- **營收恆等式：** 營收＝Cloud（Cloud ERP Suite ＋ Extension Suite ＋ IaaS ＋ 代理取用費增量）＋ Software licenses ＋ Software support ＋ Services。Cloud ERP Suite（FY2025 占營收 49%）＝無替代對照路徑 −（依使用者計價比例 × 替代率）＋ 代理加深／繞過額外項；代理取用費增量＝動作數 × 每動作實現單價；支援與授權為遞減的存量；成本端 Cost of cloud 率（9M26 25.7%）、授權與支援成本黏著、服務成本率（約 75%）、營業費用以對營收的彈性 η 成長。ERP 與 SaaS 不同處：計價單位為「模組＋使用者＋交易量」的混合，且記錄系統的資料與權限是代理的來源，所以代理可能加深而不只是侵蝕。
- **AI 變數：** `ex`（依使用者計價比例）、`rho`（替代率）、`ds`（加深或繞過）、`ag27`（FY2027 代理取用費）、`p0`（每動作實現單價）、`gt0`／`gt_dec`（動作量成長）、`dp`（單價年變動）、`ctx_m` 與模型組合（每動作 token 與價格）。公司只揭露 AI Units 的消耗單位（Joule Agents 每動作 0.02 AI Units）與 Business AI 納入約三分之二新雲端訂單，**未揭露 AI 營收、AI Unit 歐元單價與動作量**，故皆為 Assumed／Analogy。
- **可證偽指標：** current cloud backlog 年增（2026-09-30 為 +26% 固定匯率）、Cloud ERP Suite 單季年增（Q3 2026 為 +29%）、Business AI 納入新雲端訂單比例、每動作推論成本占單價比、Software support 年增（約 −8%）。
- **對應 S／U／L／A／P：** S（記錄系統）＝命題主軸；U（使用量）＝動作量 `tasks`；L（定價槓桿）＝`p0`、`dp`；A（替代）＝`ex`×`rho`；P（推論成本）＝Tokenomics 市場價。

## 結果與 G3 合理性關卡診斷（數字見成品；此處只列判讀）
- **加權目標價低於現價約三成、評等「放空」，主要由 Comparable 腿造成，DCF 腿接近現價。** DCF 目標價高於現價約 5%（情境 B 評價日每股價值 193.5 與現價 194.56 幾乎相等）；Comparable 目標價約 58 歐元（現價的 30%）。G3 第 3 條四個觸發條件皆不成立：DCF 目標價為現價的 1.05 倍（不在 0.25–4 倍之外）、EV 為正、評等為放空而非強力放空、FY2026 營收（40.5B）與賣方共識 40.4B 及公司 Cloud 指引相符，FY2027 無公司金額指引可比；IFRS 營業利益（FY2026E 11.3B）對公司 non-IFRS 指引 11.8–12.2B 口徑不同（9M 兩者差 326；依此差距調整後約低於指引下緣 0.4%）。
- **落差來源（Val 頁公式分解，情境 B）：** Comparable 低於 DCF 約 147 歐元／股，其中相對倍數調整（rel_mult 0.41）約 −84、倍數與口徑殘差約 −99、股票薪酬口徑約 +35、淨現金與非控制權益約 +1。**這是經濟判斷與資料口徑，不是建模錯誤，但結論對 rel_mult 非常敏感**：rel_mult 取 sens.high 則加權目標價 +37%（中立），僅 PS 讀數 +12.7%（中立），反解需 rel_mult 約 1.30 才使加權目標價等於現價。
- **三個機械原因：** (1) 同業 P／S 中位 3.69 倍（SaaS 同業 2026 年大幅下修）；(2) SAP 現行 P／S 5.66 倍，為同業的 1.53 倍，歷史相對 P／S 中位僅 0.64（PS 讀數 0.6435），Comparable 以「回到歷史相對位置」為假設，對正在享受轉型溢價的 SAP 是強折價；(3) PSG 讀數 0.261 偏低——資料庫的 SAP 序列為美國 ADR 美元計，**PSG 的成長率受匯率換算扭曲**（美元 TTM 年增約 4.4%，歐元帳面為 +7.9%），改用歐元帳面成長的幾何平均約 0.55（Sens 案「PSG 歐元」，加權目標價 +7.5%）。兩讀數分歧 59%（`divergence_gt_30pct` 為真）：分歧源自成長比被匯率與樣本（僅 2 家同業有 PSG 序列）影響。基準仍依工作單採 geo_base 0.4098，未自行改共用資料庫；改版方向由專案負責人決定。

## 不適用與未做
- Tokenomics 自用 AI 讀法 2、Wattonomics 對照、三層協調（Coord、C0、兩讀數）：不適用：SAP 不自建算力於本模型範圍（推論成本為向模型商購買），非 Siliconomics 覆蓋。
- 事前驗證：未做。分部營業利益：公司附註揭露，本模型不預測。Non-IFRS 預測：未建，只在 Recon 對照公司指引。
- 價格與成本聯動案（`tk_pscale`＋`link_pass`）：結果與基準相同，因為代理取用費以 FY2027 收入（`ag27`）為錨——價格倍增使動作數減半、成本不變；此為模型結構，不是遺漏。
- 展示層數字一致性檢查（`check_display.py`、`display_check.json`、版本表）：本版未建，下次改版補。
- **未找到／未查清單：** 見 `data/research_sap.md` 第 9 節。要點：AI 營收與 AI Unit 歐元單價、金融資產與財務負債的構成（2026 年財務負債由 8.1B 增至 10.6B 的原因）、2026-09-30 非控制權益與季末股數、第二個獨立 Beta 來源、公司債利率、FY2027 賣方共識、FY2023 Extension Suite／IaaS 分列、9M 分部數字、同業財報後 TTM 更新（CRM、WDAY、ADBE、INTU）。

## Excel 相容掃描（G11 第 8 條）
- 具名範圍：只有 `PL_hdr`（含底線，非儲存格位址形式）：通過。
- 公式內字串常值長度：全部 ≤ 255 字元：通過（以 openpyxl 掃描全部工作表公式）。

## 已知限制
- 公司指引為固定匯率，本模型為歐元帳面；2026 年歐元走強使帳面 Cloud 成長低於固定匯率，Recon 已並列，未調整。
- FY2026 第四季為預估（Q4E 頁）；FY2027 起為情境預測；IFRS 18 自 2027-01-01 起適用，損益表分類可能改變，未調整。
- 同業 CRM（11-25）、WDAY、ADBE、INTU 的 TTM 營收為上一個已公布季；P／S 為比值，不受 USD／EUR 影響，但 TTM 非 NTM（原則第 10 節第 7 條，以 TTM 代理）。
- 10-K／20-F 頁碼為檢視時的 F 頁，待回 SEC 原檔核對；FY2025 營業利益採 20-F（9,617），與 2026-01 新聞稿（9,830）不同，差異來自 Teradata 訴訟準備調整。
- 流通股數（In 頁 `sh_out`）為 2025-12-31 的 1,167.6M 減回購後推算（Derived），季末實際股數未揭露。
