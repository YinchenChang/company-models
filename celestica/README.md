# Celestica（CLS）個股模型 v0.1

- 版本日：2026-12-21；現價：2026-12-18 收盤 243.80 美元（`markets/invest_map/data/closes_extra_20261221_b2.csv`）。
- 會計年度：曆年制。資產負債表日 2026-09-30（第三季 10-Q），評價日 2026-12-31；2026 年＝前三季實績＋第四季指引中點（營收 6.425、調整後營業利益率 8.7%、調整後 EPS 3.47、GAAP EPS 3.278）。
- 結論：加權目標價 212.86 美元、上檔 −12.7%，**中立**。DCF（情境加權）217.80（A 278／B 220／C 154）；Comparable 207.91（同業中位數 10.63 倍 × 2028 年調整後 EPS 22.09 × 相對倍數調整 0.905）；各占一半。收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B）+6.77 十億美元，通過（評等為中立，關卡不影響）。
- 上游：Siliconomics v0.24 快照（`SIF_AIITCapex_Base`、`SIF_UnitsPlat_tpu`、`SIF_UnitsPlat_oth`、`SIF_UnitsCoef_Base`、`SIF_it_TPU`、`SIF_it_ASIC`、`SIF_DeployGW_AltRatio_*`）、AI 網通市場模型 v0.2.3（`markets/network`，Mkt 頁「資料中心交換器」÷「AI IT 資本支出」＝交換器強度）；建置時逐值核對。

## 檔案與建置

| 檔案 | 內容 |
|---|---|
| `data/inputs/in.csv` | 全部輸入（名稱、值、單位、標記、低、高、來源、日期、說明），129 列 |
| `data/facts_celestica.csv` | 歷史財報帳本（FY2023–FY2025 與 2026 前三季；SEC 10-K、10-Q、8-K 新聞稿、XBRL；99 列，加總核對 0） |
| `model_celestica.py` | 模型（三情境 FY2027–FY2032、DCF、Comparable、反推 DCF）；每個數字同時帶 Python 值與 Excel 算式 |
| `sens_celestica.py` | 敏感度 81 案（整本重算），寫 `data/sens_v01.json` |
| `build_celestica.py` | 寫活頁簿（README、In、Hist、PL、DCF、Val、RevDCF、Recon、Sens、Coord、Sources） |
| `check_celestica.py` | 核對：成品值＝程式值、錯誤值 0、核對列 0、評等＝規則、不得出現的字樣 0 |
| `gen_html_json.py`、`html.json` | 公司 HTML 的設定 |
| `make_v01.sh` | 一鍵建置（`SENS=1` 重跑敏感度） |
| `dist/20261221_Celestica個股模型_v0.1.xlsx`、`.html` | 成品 |
| `markets/stock_pages/src/celestica.py` | 個股閱讀頁 v2.0 產生程式（`site/celestica.html`、`ledger/celestica.json`） |

```
SENS=1 bash celestica/make_v01.sh
python3 markets/stock_pages/src/celestica.py markets/stock_pages/site/celestica.html markets/stock_pages/ledger/celestica.json
bash celestica/make_v01.sh   # 再跑一次，核對也掃閱讀頁
```

## 方法

- 營收分兩個分部（公司揭露口徑）：CCS（Connectivity & Cloud Solutions：Communications＝Networking＋其他、Enterprise＝Compute & Storage）與 ATS（航太國防、工業、醫療、資本設備）。
- **AI 營收拆成兩條，各自讀上游的量**：
  - **AI 資料中心交換器**（Networking 中 AI 部分；800G／1.6T 白牌與 JDM 交換器）＝AI IT 資本支出（Siliconomics v0.24）× 交換器強度（網通模型 v0.2.3：資料中心交換器市場 ÷ AI IT 資本支出）× CLS 份額（2026 年校準 19.9%）× 份額路徑倍數 `swk*`。
  - **AI 客製 ASIC 運算平台**（Compute & Storage 中 AI 部分；TPU 等 ASIC 整機櫃）＝ASIC 系統市場（Siliconomics：TPU 與其他 ASIC 出貨顆數 × 每顆 IT 資本支出 × 基準顆數係數）× CLS 份額（2026 年校準 3.85%）× 份額路徑倍數 `cpk*`。
  - 2026 年校準：Networking 11.8 中 AI 85%、Compute & Storage 5.6 中 AI 80%（公司只說「大部分」，標 [Assumed]）。
- **非 AI**：Networking 非 AI、儲存、ATS 各自成長率（三情境）。
- **2026 錨點**：三塊營收（Networking、Compute & Storage、ATS）依公司第三季法說的全年說法，按「前三季實績＋第四季指引」縮放（係數 1.00001）。
- 獲利：調整後營業利益＝CCS 營收 × CCS 分部利益率＋ATS 營收 × ATS 分部利益率（公司口徑「segment margin」）。GAAP＝調整後 − 股票薪酬 − 無形資產攤銷 − 重組與其他；再扣淨財務成本、稅（21%）。
- DCF：FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金變動；WACC 由 CAPM，β＝自算產業 β「US 伺服器／EMS」β_u 1.322（Analogy）依市值 D/E 以 Hamada 重新加槓桿＝1.357；rf 4.98%（2026-12-18 美國 10 年期公債）；WACC 11.52%；終值＝NOPAT ×（1＋g）×（1 − g／RONIC）÷（WACC − g），g 3%；期中折現；2026 第四季自由現金流（Assumed 0.475）計入淨現金；推到 12 個月後。
- Comparable：同業前瞻 P/E 中位數 × 2028 年調整後 EPS（目標時點起算的 12 個月），乘相對倍數調整（本公司 10 年前瞻 P/E 中位數 9.28 ÷ 同業 10 年中位數，夾在 0.5–2；`tools/relative_multiple.py` 規則）＝0.905。
- 評等依常設規則；收支關卡未過且評等為買進以上時改為「收支不足」。不另加論點關卡。

## 命題與核心問題（依序）

1. **對上投資主軸**：算力硬體屬「靠出貨量」的段，12-15 方向表為偏空。Celestica 不同在兩點：交換器以 JDM（共同設計）供應雲端大客戶的 800G／1.6T 白牌交換器，AI 客製 ASIC（TPU 等）整機櫃是設計參與而非只組裝；2026E AI 營收約 14.5 十億美元、占營收 69%，模型基準 2027 年 82%。核心問題：這份設計參與能不能把份額守住到 2028 年以後，因為量本身會跟著 ASIC 出貨走。
2. **市場定價與營運現實**：現價是 2027 年共識調整後 EPS 22.24 的 10.96 倍，略高於 5 家同業中位數 10.63 倍；反向 DCF 要 WACC 9.35%（模型 11.52%）、或長期利益率 10.1%（模型基準 8.25%）、或營收 ×1.27。模型基準 2027 年營收 40.0、調整後 EPS 21.45（公司 2027 年說法 40、21.5，共識 22.24，差 −3.5%）；差在 2028 年以後：Siliconomics v0.24 的基準顆數係數 2028 年 0.653、2029 年 0.557，ASIC 系統市場 2027 年 227.5 → 2028 年 179.6 十億美元（−21%），基準營收 2028 年 41.18、2029 年 40.69 持平。最主要證據可驗證：公司法說的 2026／2027 營收與 EPS 說法、Siliconomics 出貨顆數。承重而沒有實證的是 2027–2029 年份額路徑倍數 `swk*`、`cpk*` 與 2026 年 AI 比例 [Assumed]。
3. **上檔空間**：DCF 217.80、同業法 207.91，各半得 212.86（−12.7%），中立。分析師平均目標價 450.29，模型低一半以上，主因是 2028 年 ASIC 顆數打折（係數＝1 時 255.73、+4.9%，仍中立）。下行：份額全取區間低值 159.32（−34.6%）、AI 營收 ×0.8 177.99（−27.0%）皆為放空。

## 敏感度

- 81 案，**4 案改變評等**（全部變放空）：份額全取區間低值（159.32）、AI 營收 2027–2032 ×0.8（177.99）、AI IT 資本支出與 ASIC 系統市場 2027 年起持平在 2026 年（142.86，極端案）、情境權重全押 C（154.54）。沒有一案變買進；最高為份額全取高值 253.20（+3.9%）、ASIC 顆數係數＝1 255.73（+4.9%）。評等邊界：到買進要 304.75（+43.2%），到放空是 182.85（−14.1%）。
- 承重輸入：
  1. AI 份額路徑倍數 `swk*`、`cpk*` [Assumed]：交換器 ×0.85／×1.15 −6.7%／+5.9%；ASIC ×0.85／×1.15 −5.0%／+4.0%；全取低／高 −25.1%／+19.0%；2028 年起不再增加 −8.1%。
  2. Siliconomics 量 `aic_*`、`u_tpu`、`u_oth`、`ucoef_*` [Derived：Siliconomics v0.24]：顆數係數＝1 +20.1%；CY2027–CY2029 AI IT 資本支出 ×0.8／×1.2 ∓6.3%；ASIC 系統市場 ×0.8／×1.2 ∓4.4%；改讀 Wattonomics −10.8%。
  3. CCS 分部利益率 `mccs*` [Interested-party：公司 2027 年 9% 說法，之後 Assumed]：±1pt ∓10.8%。
- 同業名單：只用美股 EMS（Flex、Jabil）288.69（較基準 +35.6%、上檔 +18.4%，中立）；只用台灣伺服器代工 185.92；不含 Jabil 197.80；不加相對倍數調整 223.82；改用本公司倍數 227.45。
- 估值：β_u ∓0.3 +7.0%／−5.3%；WACC ∓1pt +5.0%／−4.2%；ERP 4%／6% +6.1%／−4.8%。

## 同業（看結果前定好）

| 同業 | 代號 | 理由 |
|---|---|---|
| Flex | FLEX | 美股 EMS，資料中心電源與機櫃整合 |
| Jabil | JBL | 美股 EMS，雲端與 AI 資料中心基礎設施 |
| 鴻海 | 2317.TW | 整櫃組裝最大廠，也做交換器 |
| 廣達 | 2382.TW | 雲端 ODM，含 ASIC 機櫃 |
| 緯穎 | 6669.TW | 雲端白牌伺服器 ODM（直接對手） |

缺：Sanmina（SANM）、Accton 智邦（2345.TW）收盤檔沒有。同業前瞻 P/E 原值日期 10-21 至 11-06，按 12-18 收盤換算（假設共識 EPS 不變）；Jabil 12 月財報後股價跳漲，倍數可能偏高（敏感度一案）。

## 決策紀錄

- D1（2026-12-21）：同業名單在看結果前依業務重疊定為 5 家（上表）。相對倍數調整照 `tools/relative_multiple.py`（本公司與 5 家同業都在十年倍數資料檔）。
- D2（2026-12-21）：AI 營收拆成交換器與 ASIC 運算平台兩條，量各讀上游：交換器讀網通模型的「強度」（交換器市場 ÷ AI IT 資本支出），金額讀 Siliconomics v0.24；ASIC 讀 Siliconomics 出貨顆數 × 每顆 IT 資本支出 × 基準顆數係數。網通模型 v0.2.3 的 CY2028–CY2029 AI IT 資本支出高於 Siliconomics，不讀其金額（同 Amphenol D3）。
- D3（2026-12-21）：2026 年 AI 比例 Networking 85%、Compute & Storage 80%（公司只說「大部分」，Assumed，區間 0.75–0.95／0.65–0.9）。
- D4（2026-12-21）：β 用自算產業 β「US 伺服器／EMS」（Analogy）。
- D5（2026-12-21）：2027 年份額路徑倍數（交換器 1.225、ASIC 1.75，基準）校準到公司 2027 年營收說法 40 十億美元附近；2028 年以後倍數是判斷 [Assumed]，三情境分開。
- D6（2026-12-21）：毛利與營業費用拆分只作顯示（`opx_r` 2.2%），不影響營業利益（營業利益由分部利益率決定）。
- D7（2026-12-21）：遞延稅資產、退休金負債未計入估值橋（金額小，同專案其他美股模型口徑）。

## 資料缺口與待確認

- AI 營收公司不揭露（只說 CCS 大部分是 AI 與雲端）；兩條 AI 營收的 2026 年比例為假設（D3）。
- 2023 年調整後 EPS 未取得（Hist 只列 2024 年起）。
- 2027 年以後共識：stockanalysis 細項需付費；2027 年 EPS 22.24 取自 TIKR（11-03）；2028 年共識未取得。
- 同業前瞻 P/E 原值日期較舊（10-21 至 11-06）；Sanmina、智邦不在收盤檔。
- Siliconomics 2028 年基準顆數係數 0.653 是本模型最大的單點來源差（係數＝1 時 +20%），值得在 Siliconomics 端複核。

## 待判斷

- 2028 年以後 ASIC 出貨量讀 Siliconomics 打折後（基準）或打折前：預設讀基準。交方法線複核。
- 同業名單是否改為美股 EMS 為主：只用 Flex、Jabil 時加權 288.69（+18.4%），仍中立。預設維持 5 家。
- 是否另外建立「EMS／ODM」自算 β 組。

## 整合待辦

以下共用檔本輪沒有修改，由整合者加入：

- 閱讀頁清單 `markets/stock_pages/manifest.csv` 加一列：
  `celestica,Celestica,v2.0,20261221,v0.1,2026-12-18,20261221_Celestica_個股閱讀頁_v2.0.html,AI 算力地圖`
- 每週換價 `software_ai/data/tools/weekly/targets.json` 加一列（現行格式）：
  `"celestica": {"make": "make_v01.sh", "code": "CLS"}`
  （Amphenol 等硬體模型是由 `tools/weekly_px/run_buyers.sh` 重建；若沿用該作法，改在 run_buyers.sh 加 `celestica`（快照 `sens_celestica.py` → `make_v01.sh`），並把 CLS、FLEX、JBL 加入抓價清單。`model_celestica.py` 已有換價程式，`PX_SYM` 見檔內。）
- `tools/drive_sync/manifest.csv` 加：`celestica/dist/*,02-AI供應鏈/個股模型/硬體供應鏈/,硬體供應鏈,AI供應鏈`
- AI 算力地圖 `markets/invest_map/data/inputs/judgement.csv` 地位兩列（建議次產業「伺服器組裝」，次產業內優先序 7；市場位置依優先序換算 ≥6→4；標 [判斷]）：

| 代號 | 次產業 | 重要性（1–3） | 市場位置（1–4） | 依據 | 標記 |
|---|---|---|---|---|---|
| CLS | 伺服器組裝 | 2 | 4 | 雲端大客戶 800G／1.6T 白牌與 JDM 交換器、AI 客製 ASIC 整機櫃主要供應者；CCS 占 2026E 營收約 83%、2026 年營收約 21.0 十億美元（公司法說與第四季指引，Interested-party）；AI 約占營收 69%（本專案個股模型 v0.1，Assumed） | [Interested-party]／[Assumed] |

  對應列格式：`地位,CLS,公司重要性（1–3）,2,Celestica,<依據>`、`地位,CLS,市場位置（1–4）,4,Celestica,<依據>`。實體 AI 地圖、AI 軟體地圖不列。
- `markets/invest_map/data/model_status.csv` 可加：`CLS,新建模型 v0.1（2026-12-21）；2026 第三季 10-Q 已滾入；模型現價為 12-18 收盤`。
