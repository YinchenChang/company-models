# software_ai/fortinet/ — Fortinet（FTNT）個股模型 v0.1（原型 P：按防護範圍計價）

**本版未做先驗**（工作單 G 節：先驗跳過）。工作單：`software_ai/docs/workorders/20261129_第二批_個股模型.md`（G11、G12）與 `20261116_第一批_研究包與單位經濟.md`（共同規則、研究包格式、G、G2–G10）。樣板：`software_ai/paloalto/`，參照 `software_ai/crowdstrike/`。

**建置：** `bash software_ai/fortinet/make_fortinet.sh`（約 6 分鐘；含敏感度整本重算、html.json、HTML 與全部核對，含 `check_rating_gate.py --strict` 與第 8 條掃描 `data/check_clause8.py`）。暫存目錄 `WD`（預設 `/home/claude/scratch/fortinet/wd`）。成品 `dist/20261129_Fortinet個股模型_v0.1.xlsx`／`.html`。投資建議、目標價與各數字見成品 README 頁與 HTML（由公式組字，本檔只寫規則、假設與未做項目，不手寫數字結論）。

**命題：** AI 讓資安的受保護範圍從人與端點擴大到代理（非人類身分）與 AI 基礎設施流量。**Service 營收（Security subscription 與 Technical support and other）＝ 受保護單位 × 每單位營收**；每單位營收 ＝ R0 ×（1 − 價格侵蝕 ＋ 模組加購 ＋ 代理身分數 × 代理單價比）；推論成本 ＝ 分析次數 × 每次 token × 市場價，只讀 Tokenomics v22.0 快照（`data/tokenomics_snapshot_v22.0.json`）。**Fortinet 另有一條硬體 Product 營收，與 Service 並存**，以成長路徑驅動（Analogy／Assumed），不在命題模組內；FY2026 Product 占營收約 37%，這是與 Palo Alto 樣板最大的結構差異。變數名稱與 `software_ai/unit_economics` 的 P 原型一致（P_mod、P_px、P_rho、P_n26／P_n32_*、P_m26／P_m32_*、P_e26／P_e32_*、P_k26／P_k32_*、P_tier、g_px、g_tok、ovh）。

**結構：** README、In、Q、Hist、TK、PL（情境 B）、PL_A、PL_C、Val、RevDCF、Recon、Sens、RelHist、Sources。官方分部只有一個；營收列取 Product 與 Service，其下 Security subscription、Technical support and other 為 10-K 固定子列。估值＝FCFF DCF（至 FY2032，期中折現，終值 NOPAT×(1−g/RONIC)/(WACC−g)，RONIC＝WACC）與同業 P/S 的 Comparable 各半，情境 25／50／25。

**與樣板的差異（結構性）：**
- 會計年度＝曆年；評價日 2026-09-30（最近一期法定資產負債表）。FY2026 欄＝前九個月實績（Hist 頁）＋第四季預測（PL 頁「FY2026 第四季」區）；DCF 以第四季作 stub（評價日之後的現金流），FY2027 起整年。
- 沒有 ARR：Fortinet 不揭露 ARR 或受保護單位數。單位數由 FY2026 Service 營收與 Assumed 每單位營收反推，只用比例。
- 淨現金＝2026-09-30 現金與投資 − 債務本金 500；選擇權以庫藏股法計入、RSU 全額、PSU 只在 Sens（G12 第 1 條）。
- 無風險利率讀 `software_ai/data/batch2_market_params.json` 的 US：4.85%（2026-11-25；現價日前一個交易日，未逾期）。
- 逾期天數的 `NETWORKDAYS` 已扣 2026-11-26 感恩節（樣板未扣）。
- Recon 差距欄單位依 G12 第 4 條：相對差距寫「%」，比率之差寫「個百分點」；Recon 6b 為 DCF 與 Comparable 落差分解（G12 第 3 條）。

**檔案：** `build_fortinet.py`（Excel 產生器，全部活公式；含敏感度整本重算）、`gen_html_json.py`（依列標籤產生 `html.json`）、`segments.json`、`make_fortinet.sh`、`data/`（`research_fortinet.md`、`facts_fortinet.csv`、`make_research.py`、`check_clause8.py`、`sens_v01_20261129.json`、`tk_names.txt`、`tokenomics_snapshot_v22.0.json`）、`dist/`。共用位置三處（各一檔）：`software_ai/data/relmult_hist/companies.d/fortinet.json`、`peer_ps.d/20261127/fortinet.csv`；`raw/FTNT.txt` 已存在，未修改。共用庫產物 `out/fortinet.json`、`out/peer_ps_20261127_fortinet.json` 由 `data/tools/relmult_hist.py`、`peer_ps_current.py` 產生（工作單 G11 第 7 條 c、d）。

## 偏離工作單處（照實寫）
- G11 第 6 條要求複製 `hubspot/data/tokenomics_snapshot_v22.0.json`；該檔只有 18 個名稱，缺本模型需要的 IF_PriceRef／IF_TaskSucc／IF_FullCost。改以 `tools/tokenomics/import_tokenomics.py --tokenomics /home/claude/tokenomics --names data/tk_names.txt` 重新產生 45 個名稱的快照（版本同為 v22.0，commit 79f6b30073；`--check` 通過；名稱清單取自 `unit_economics`）。
- 同業四家（PANW、CHKP、ZS、CRWD）2026-11-27 收盤價未取得，P/S 與前瞻本益比改用各頁面最新價格日（2026-11-13 至 2026-11-25；與現價日差 1 至 9 個交易日），`peer_ps.d` 每列寫實際價格日，README 頁與 Recon 第 4 節標逾期。
- 專案指示的「由未參與製作的代理獨立核對數字」本次**未做**（建置代理沒有可用的派工工具）；只跑了檢查程式與自己的掃描。

## G3 合理性關卡診斷
**未觸發。** DCF 目標價（三情境加權）約為現價的 46%（高於 25% 門檻、低於 4 倍）；企業價值為正；評等為「中立」（不是強力買進或強力放空）；FY2026 營收與 non-GAAP 營業利益率對公司指引的差距在 10% 內（模型 FY2026 營收落在指引區間內）。以上由成品 README 頁「合理性關卡診斷」列的公式即時判斷。
仍須誠實寫明的現象（不屬關卡觸發條件）：
- **DCF 與 Comparable 差距大**：DCF 約 64 美元、Comparable 約 146 美元，加權約 105。Recon 6b 分解（目標時點，US$/股）：股票薪酬項 +4.4（加回版 DCF 68.4）；殘差約 +88（Comparable 以本公司現行 P/S 156.6 − 加回版 DCF）；相對倍數由現行 0.81 回到歷史基準 0.76 的重估 −10.4。殘差是市場以現行 P/S 隱含的成長持續期與報酬率，與 DCF 的 RONIC＝WACC 假設之差，**分不出來**，本模型無法再拆。反向 DCF 只解核心 Non-GAAP 營業利益率，現價需要約 89%（超出可能範圍），意思是單靠利益率不可能解釋現價，現價依賴的是更長的高成長與更高的報酬率。
- **評等貼近邊界**：加權上檔空間約 −24.7%，距「中立／放空」邊界（−25%）只有約 0.3 個百分點；Val 頁「距邊界揭露」列由公式組字。輸入的微小變動即可使評等在中立與放空間翻動，不應把「中立」讀成有把握。
- 最樂觀疊加（費用率改善、SBC 下降、折現率下調、終值替代法同時取）DCF 約 101.5、加權約 123.9：即使如此 DCF 仍低於現價，說明 DCF 偏低不是單一輸入造成。

## 量測到的事實與自訂假設（G11 第 3 條）
**量測（Verified，來源逐列見 `data/facts_fortinet.csv`）：** FY2021–FY2025 與 2026 前九個月的營收分部、損益、現金流；2026-09-30 資產負債表（現金與投資 5,318.4、債務本金 500.0）；股數 734.7 百萬（2026-10-27）、RSU 7.7、選擇權 5.5（加權履約價 59.15）；現價 139.48（2026-11-27；僅一個來源可核到當日）；rf 4.85%；β 兩來源皆 1.04（Blume 1.027）；TTM 營收 7,880.9、TTM Non-GAAP 營業利益率 37.4%（公司定義，Interested-party）、TTM SBC 占營收 3.9%；2026 Q3 營收年增 +20%（Product +36.8%、Service +12.7%）。
**自訂假設（Assumed／Analogy，In 頁逐列有區間）：** 受保護單位的 R0、模組數與單價（只作比例尺）；代理身分數、加購、侵蝕、分析次數（情境 A／B／C 三組 FY2032 值）；Product 路徑（第四季年增 12%／25%／40%；FY2027 年增 −10%／5%／18%，Analogy；FY2032 1%／4%／7%，Analogy）；Service 單位成長（FY2026 11%／12.5%／14%；FY2032 4%／7%／10%）；核心利益率每年改善、SBC 占營收每年下降（有歷史斜率為依據的 Derived，低案全期持平）；現金稅率 14%／17%／21%；g、ERP、WACC 加減、權重 w、情境權重；模型 API 單價年變化 −50%／−25%／0（`g_px`，待 AI供應鏈 登錄）。

## 承重最大的三個 Assumed／Analogy（依 Sens 對加權目標價的影響；數字為加權目標價或 DCF 單法，已分別標明）
1. **目標價中 DCF 的權重 w（0.3／0.5／0.7，Assumed）**：加權目標價 121.6／105.1／88.6（±15.7%）。
2. **FY2027 Product 年增（−10%／5%／18%，Analogy）**：加權目標價 98.5／105.1／111.7（±6.3%）；DCF 單法 57.5／64.0／71.4。Product 路徑同時取低（`hw_down`）使加權目標價降到 97.2（−7.5%）。
3. **模型 API 單價年變化（−50%／−25%／0，Assumed）**：高案（單價不再下降）加權目標價 100.6（−4.3%），DCF 單法 55.0（−14%）；與模型層級同取高案（`cost_link`）時 DCF 44.7。
另：歷史相對倍數 `rel_adj`（Derived，0.48／0.76／1.13）對加權目標價 77.9／105.1／140.4，影響比上列都大，但屬共用庫的 Derived 讀數，不是 Assumed；**AI 情境驅動（代理身分、加購、侵蝕、分析次數）對加權目標價幾乎無影響**：三情境分化歸零（`scn_collapse`）加權目標價 105.7（+0.6%）、DCF 65.1（+1.8%）。換句話說，這版的估值結果主要由 Product 硬體路徑、核心利益率、折現率與同業 P/S 決定，AI 命題變數的貢獻小到在現有 Assumed 區間內看不出來。

## 股票薪酬加回 DCF 讀數（只作對照，不進加權目標價）
DCF 三情境加權：標準（股票薪酬費用化）約 64.0 美元；加回版約 68.4 美元（情境 A／B／C 75.0／69.5／59.6）。差距小，因為 Fortinet 的 SBC 占營收只有約 4%（FY2032 模型 2.1%）。

## 不適用與未做
- 不適用：Wattonomics 對照與自用算力：Fortinet 不自建算力，推論成本為向模型商購買的市場價。
- 不適用：Tokenomics 每 MW 持有成本（IF_HoldEcon）群組與 he_all 案。
- 不適用：三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋。
- 不適用：分部加總（SOTP）：單一應報導分部。
- 不適用：收支模組與融資瀑布：淨現金為正。
- 不適用：新次產業樣板加做項（G11 第 10 條）：資安已有樣板。
- 未做：先驗；獨立核對（見上）。

## 未找到／未查（缺哪個數字）
**未找到（查過、來源沒有）：** 受保護單位數、每單位年價、模組採用分布；Fortinet 總 ARR 與 Unified SASE ARR；token 量或代理任務量與 AI 營收（G2 第 1 條：無揭露可校準，用 Tokenomics 快照的任務 token，層級選擇屬類比）；FY2027 公司指引；2026-09-30 流通 PSU 數（以 2025-09-30 的 0.2 類比，且不進基準股數）；2026 前九個月逐項收購無形資產攤銷（non-GAAP 調節表只列單季；FY2026 攤銷列留空、GAAP 營業利益直接取實績）；FY2021 non-GAAP 數字；FY2027 共識家數與範圍（只有 9.13 十億營收與 3.90 EPS 兩個數字）；併購對營收的貢獻。
**未查（沒做）：** 同業四家 2026-11-27 當日收盤價（缺 PANW、CHKP、ZS、CRWD 的當日價）；Nasdaq 官方收盤價（現價只有一個來源可核到當日）；10-Q MD&A 對 FortiAI、Unified SASE、SecOps 的質性段落；Yahoo β 頁面的資料日期；通路與經銷商庫存。
**分不出來（有資料但無法區分）：** FY2026 Product 前三季 +43% 中漲價、記憶體成本轉嫁、AI 基礎設施需求與循環性回補各占多少；Product 毛利率下降（Q3 64.4% 對 67.7%）中成本與組合各占多少；Service 單位成長與每單位營收變動的拆分；DCF 與 Comparable 殘差的拆分（見 G3 診斷）。

## 已知限制
- 現價 139.48 取自 financialcontent.com 歷史價格頁，與 StockAnalysis 在 2026-11-20、11-25 兩日相符，2026-11-27 當日只有一個來源；2026-11-27 為感恩節次日半日交易。
- 同業 P/S（價格日 2026-11-13 至 11-25）與前瞻本益比逾期；FTNT 資料商前瞻本益比 33.85（價格日 2026-11-13）亦逾期，只作對照。
- 模型 FY2026 Non-GAAP EPS 為公式推算（(Non-GAAP 營業利益＋其他收入)×(1−18%)÷股數），略高於公司指引上緣（見 Recon 1）；不作任何判斷依據。
- 本模型成本不隨價格侵蝕下降；Product 與 Service 的毛利率差異不直接建模（以核心 Non-GAAP 營業利益率驅動）。
- 第 8 條掃描（Excel 相容）：定義名稱 404 個、公式 2,713 條、字串常值最長 240 字元，違規 0（`data/check_clause8.py`）。LibreOffice 重算後無錯誤值。
