# software_ai/tcs/ — TCS（Tata Consultancy Services）個股模型 v0.1（原型 L：按人力計價）

**本版未做事前驗證。** 工作單：`software_ai/docs/workorders/` 第一批（C 節 IT 服務、G–G10）、第二批（G11、G12）、G14、G16 節。樣板：`software_ai/accenture/` v0.4（原型 L），Val 與 RevDCF 的 P/S 主腿版面取 `software_ai/cognizant/`。

**建置：** `bash software_ai/tcs/make_v01.sh`（`SENS=1` 重跑敏感度與反解；`WD=<暫存目錄>` 指定暫存與 LibreOffice 設定檔位置，`JOBS=1` 敏感度並行數；`VDATE` 為成品檔名日期，預設 20261219）。成品 `dist/20261219_TCS個股模型_v0.1.xlsx`／`.html`。輸入由 `data/inputs/in.csv` 擁有（xlsx 只是成品）；市場輸入（股價、USDINR、兩地無風險利率）只經 `software_ai/data/tools/px.py` 讀共用資料檔。投資建議、目標價與各數字見成品 README 頁與 HTML（由公式組字，本檔不手寫）。

**版本表（由建置成品產生，不手寫）：**

<!-- version-table: dist/20261219_TCS個股模型_v0.1.xlsx -->
| 項目 | v0.1 |
|---|---|
| 現價 | 2,540.00 |
| DCF 目標價 | 1,984.67 |
| Comparable（P/S 主腿）目標價 | 3,305.74 |
| 加權目標價（上檔空間） | 2,645.20（+4.1%） |
| 投資建議 | 中立 |
| 收支關卡 A／B／C（FY2027–FY2031，INR crore） | 86,998.2／69,029.3／40,344.9 |
<!-- /version-table -->

**命題：** AI 讓每個專案需要的人力變少，按人力計價的營收被侵蝕；AI 新專案（公司揭露的年化 AI 營收，含既有工作轉型）與資料中心等新業務能補回多少；現價隱含多高的成長與利潤率。AI 前營收 R0＝交付人力 × 利用率 × 可用工時 × 美元時薪；AI 後美元營收＝R0 −（被自動化工時 × 時薪 ×（1−價格保留率））＋ R0 × 新專案占比；推論成本＝被自動化工時 ÷ 任務長度 × 每成功任務成本，只讀 Tokenomics v22.0 快照（`data/tokenomics_snapshot_v22.0.json`，任務 5）。盧比營收＝美元營收 × USDINR ÷ 10（crore）。

**結構：** README、In、Q（財報歷史與 FY2027 H1）、Seg（命題、美元到盧比、六分部營收）、PL（標準損益表、分部營收與分部業績、三情境）、DCF（含收支關卡）、Val、RevDCF、Recon（含整本重算反解）、Sens、Sources。官方報告分部六個（Ind AS 108，依產業別）；分部營收合計與合併值差 0，分部業績合計＝營業利益＋折舊攤銷。

**情境：** A 樂觀／B 基準／C 保守，在 AI 淨效果上分化（自動化比例 `a32`、價格保留率 `r`、新專案占比 `n32`），權重 25／50／25；依據與標記見 In 頁。

**檔案：** `build_tcs.py`、`sens_tcs.py`（敏感度與反解，整本重算）、`gen_html_json.py`、`segments.json`、`html.json`、`display_check.json`、`make_v01.sh`、`data/`（`inputs/in.csv`、研究包 `research_tcs.md`、事實總帳 `facts_tcs.csv`、Tokenomics 快照與名稱清單、`sens_v01_20261219.json`、`rev_solve_v01.json`）、`dist/`。

## 與 Accenture 樣板的差異

1. **離岸人力：** TCS 交付人力多數在印度，時薪遠低於 Accenture（模型由 FY2026 美元營收與平均人力反推混合時薪，Derived）。自動化省下的是低時薪工時，侵蝕的金額相對營收比例與 Accenture 相近，但每單位工時的推論成本占比較高（仍遠低於營收的 1%）。
2. **盧比成本、美元營收：** 命題模組以美元計，再乘 USDINR 換成盧比；FY2027 匯率＝上半年實績平均與現貨的平均，FY2028 起依利率平價逐年貶值（`fx_g`＝(1＋印度 rf)÷(1＋美國 rf)−1，建置時由兩地 rf 算出，Derived）。成本率不隨匯率變動（假設盧比貶值的利益率紅利由加薪與定價回饋抵銷）。折現率以盧比口徑（印度 rf、盧比永續成長率＝(1＋美元口徑 g)×(1＋fx_g)−1），與現金流同幣別。
3. **人力減少：** FY2026 期末員工 584,519，較 FY2025 減少 3.9%（2025 年裁員、重組費用 1,388 crore 列例外項目），同期美元營收 −0.5%；Q1、Q2 FY27 員工回升至 598,056。模型的 AI 前人力以 FY2026 平均人力為基期，`hg` 為 AI 前淨人力成長（含併購併入）。
4. **租賃：** Ind AS 116 下租賃本息不在營業現金流；本模型把租賃現金支出（`lease_pct`）在 FCFF 扣除，租賃負債基準不列債務（避免重複），Sens 另列「租賃負債列債務」對照案。
5. **股票薪酬：** TCS 沒有股份基礎給付費用，股票薪酬占營收以 0 計；SBC 加回讀數與標準讀數相同（只作格式對照）；G13 不適用。
6. **非控制權益：** 少數股權子公司（含強制可轉換特別股）自股權價值扣除；P/S 主腿亦扣除。
7. **不給數字指引：** TCS 不提供營收或利益率指引，Recon 與合理性關卡的參照改用「上半年實績年化」與單一賣方預估（Interested-party），共識未找到。

## 歷史相對倍數的兩讀數差距（PSG 比 PS 高約 35%）

`relmult_hist/out/tcs.json` 的 PS 讀數 1.862、PSG 讀數 2.515，差約 35%（超過 30% 標示）。診斷：PSG 相對值＝相對 P/S ÷ 相對營收成長；PSG 讀數高於 PS 讀數，代表歷史 20 季中 TCS 的 TTM 營收年增大多低於同業中位，以成長調整後 TCS 的溢價看起來更大。成長率以各自報表幣別計（方法 v2：TCS、WIT、HCLTECH 為盧比，INFY、ACN、CTSH、GIB 為美元），盧比口徑含匯率貶值，使比較有雜訊；這是資料口徑問題而非建模錯誤。本版不改方法，照方法 v2 取幾何平均（geo_base 2.164），並把 `ps_only`、`psg_only` 列為 Sens 案例。歷史上 TCS 的 P/S 約為同業中位的 1.6–2.1 倍，現行約 1.70 倍。

## 不適用與未做

- Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：不適用：TCS 不自建模型算力，推論成本為向模型商購買。HyperVault 是資料中心租賃業務，基準視為價值中性（只出不回列 Sens `hv_out`）。
- 三層協調（Coord 頁、C0、兩讀數）：不適用：非 Siliconomics 覆蓋。
- 事前驗證：未做。
- 未找到：利用率（2026 年新聞稿未列）、計費工時與時薪、價量拆分、AI 營收的增量與轉型拆分、token 量與代理任務量、印度 IT 服務公司的 Blume β 第二來源、平均賣方目標價與共識預估、同業 NTM 倍數、MHP 收購金額的公司公告。
- 無風險利率只有單一來源（Trading Economics 印度 10 年期，Interested-party）；β 原始值 0.13（StockAnalysis 0.18、Yahoo 0.08 兩來源平均，Analogy，區間 0–0.6），股權成本對 β 不敏感的原因是 β 很低。

## 已知限制

- 同業 P/S 的準則與幣別不一（Ind AS、IFRS、US GAAP；盧比與美元），P/S 本身分子分母同幣別，不受匯率影響。
- 人力成長含併購併入，對應 FCFF 內併購現金；分部比重以 FY2026 為基期線性漂移（`d_bfsi`、`d_cmt`），Others 為殘差。
- 展示層與治理檢查見 make 腳本末段。
