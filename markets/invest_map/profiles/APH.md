---
ticker: APH
name: Amphenol
name_full: Amphenol Corporation（安費諾）
listing: NYSE｜APH
hq: 美國康乃狄克州沃靈福德 [外部・未經本專案檢核；待核]
founded: 1932 [外部・未經本專案檢核；待核]
employees: 本專案未建立
fiscal_year_end: 12 月 31 日 [本專案：amphenol/README.md（曆年制）]
asof: 2026-12-21
---

## 一句話定位
全球主要的連接器與互連系統廠，AI 機櫃裡的銅背板、線纜匣、高速線、電源與光纖連接都有供貨；在 AI 算力地圖屬「網通」次產業，但 2026 年約六成八營收來自國防、航太、工業、汽車、行動裝置與通訊網路等非 AI 市場 [本專案：amphenol/README.md 命題 1；dist/20261221_Amphenol個股模型_v0.1.xlsx PL 頁]。

## 公司在做什麼
- 連接器與互連系統：把電訊號、電源或光訊號從一塊板子、一條線接到另一處的零件與組件；用在資料中心、車子、飛機、工廠與手機 [本專案：amphenol/README.md 方法]。
- AI 資料中心：機櫃內 GPU 之間的銅背板與線纜匣（scale-up 互連，即同一機櫃內晶片互相直連的高速通道）、高速線、電源連接與光纖連接 [本專案：amphenol/README.md 命題 1]。
- 2026-01-09 以約 105 億美元現金併入 CommScope 的 CCS（連接與纜線事業），補足光纖與建築佈線；公司預期 CCS 2026 年營收約 51 億美元 [本專案：data/inputs/in.csv ccs_px、ccs_26，Verified／Interested-party]。
- 三個報導分部：Communications Solutions、Harsh Environment Solutions（嚴苛環境，國防與航太為主）、Interconnect and Sensor Systems（汽車與工業感測）[本專案：data/facts_amphenol.csv，Verified：FY2025 10-K]。

## 主要產品與營收占比
FY2025 合併營收 US$23.09B；2026 前三季 US$26.61B [本專案：data/facts_amphenol.csv，Verified：SEC XBRL、第三季 8-K]。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| Communications Solutions | 資料中心、通訊網路、行動裝置的連接器與線纜 | 52.2%（US$12.06B） | FY2025 | [本專案：facts_amphenol.csv；占比＝12.056÷23.0947，換算] |
| Harsh Environment Solutions | 國防、航太、工業用耐嚴苛環境連接器 | 25.5%（US$5.88B） | FY2025 | [本專案：facts_amphenol.csv；換算] |
| Interconnect and Sensor Systems | 汽車、工業的連接器與感測器 | 22.3%（US$5.16B） | FY2025 | [本專案：facts_amphenol.csv；換算] |

| 終端市場 | 營收占比 | 期間 | 標記 |
|---|---|---|---|
| IT datacom（含 AI） | 約 36% | FY2025 | [本專案：facts_amphenol.csv m_it，Verified：10-K 第 1 項約略值] |
| 工業 | 約 19% | FY2025 | 同上 |
| 汽車 | 約 15% | FY2025 | 同上 |
| 通訊網路 | 約 10% | FY2025 | 同上 |
| 國防 | 約 9% | FY2025 | 同上 |
| 行動裝置 | 約 6% | FY2025 | 同上 |
| 商用航太 | 約 5% | FY2025 | 同上 |

- 公司第三季法說：IT datacom 占第三季營收約 48%，其中 AI 約四分之三 [本專案：amphenol/README.md 命題 2，Interested-party：公司法說]。
- 模型 2026E AI 營收約 US$11.98B（占營收 32%；假設全年 AI 占 IT datacom 七成）[本專案：amphenol/README.md 方法、D6，Assumed]。
- 調整後營業利益率約 29%（公司調整後口徑只排除併購費用與一次性稅務）[本專案：amphenol/README.md 命題 1]。

## 市場定位與產業位置
- AI 算力地圖：「網通」次產業，公司重要性 1、市場位置 4（次產業內優先序 10 換算，同滬電、Qualcomm 新增時的做法）[本專案：markets/invest_map/data/inputs/judgement.csv，判斷]。
- NVIDIA 機櫃 scale-up 銅互連以 Amphenol 為主要供應商 [Interested-party：專家講座 2026-12-18，轉寫品質差，可信度中；本專案：amphenol/README.md D5]。
- 模型校準：2026 年約占 AI 銅互連市場兩成（20.7%），份額是模型推論，公司不揭露 [本專案：amphenol/README.md 方法，Assumed]。
- 份額風險：NVIDIA 把下一代連接器 IO 規格收回並授權多家，基準情境假設 2029 年份額降到 2026 年的 0.85 倍 [Interested-party：專家講座；本專案：amphenol/README.md D5，Assumed]。
- 轉光風險：機櫃內 scale-up 改走光（CPO）會減少銅互連用量；網通模型已含 2029 年 scale-up 光學兩成 [本專案：amphenol/data/inputs/in.csv cpo*；markets/network 網通模型 v0.2.3]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 董事長暨執行長 | R. Adam Norwitt | 未查證 | [外部・未經本專案檢核：公司 2026 第三季財報新聞稿，2026-10-28] |

- 資本配置：新 3 年 40 億美元買回（2027-01 起）；第三季宣布季股利由 0.125 提高到 0.15 美元（+20%）[本專案：in.csv bb_r；外部新聞：公司財報新聞稿 2026-10-28]。
- 以併購擴張：2026 年完成 CommScope CCS、Empire，另有 AdvancedPCB、Humanetics Sensors、Dexgreen 已簽約（合計約 16 億美元）[本專案：in.csv acq_27；外部新聞：公司財報新聞稿 2026-10-28]。
- 經營風格：本專案尚未研究。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| TE Connectivity | 連接器與感測器（汽車、工業、資料中心） | 本專案未建立 | [本專案：amphenol 模型同業名單] |
| Corning | 光纖與光連接（對 CCS） | 本專案未建立 | [本專案：amphenol 模型同業名單] |
| Credo | AI 主動銅纜（AEC） | 個股模型 crdo/ | [本專案：amphenol 模型同業名單] |
| 嘉澤 | AI 伺服器連接器與 CPU 插座 | 本專案未建立 | [本專案：amphenol 模型同業名單] |
| Molex、鴻騰精密、貿聯 | 連接器、線纜組件 | 本專案未建立 | [本專案：amphenol/README.md 同業「缺」] |

- 規格授權多家（FIT 等）會讓 AI 機櫃連接器的競爭變多 [Interested-party：專家講座；本專案：amphenol/README.md D5]。
- 替代技術：共同封裝光學（CPO）與近封裝光學（NPO）；下一代機櫃預期「銅光並存」[Interested-party：專家講座；本專案：in.csv cpo27_A 說明]。

## 主要客戶
- 財報客戶集中度：本版未查（本專案模型未收錄）。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| NVIDIA | AI 機櫃 scale-up 銅互連 | 專家講座 | [外部・未經本專案檢核：專家講座 2026-12-18，轉寫品質差] |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1 | BlackRock | 8.32% | [外部・未經本專案檢核：Simply Wall St，資料日 2026-11-30] |
| 2 | Vanguard Capital Management | 7.11% | 同上 |
| 3 | Capital Research and Management | 6.43% | 同上 |
| 4 | State Street Investment Management | 4.75% | 同上 |
| 5 | FMR | 4.51% | 同上 |
| 6 | T. Rowe Price Group | 2.92% | 同上 |
| 7 | Vanguard Portfolio Management | 2.92% | 同上 |
| 8 | Geode Capital Management | 2.54% | 同上 |
| 9 | JP Morgan Asset Management | 1.80% | 同上 |
| 10 | Norges Bank Investment Management | 1.55% | 同上 |

- 口徑：13F 機構持股彙總（二手），資料日 2026-11-30。

## 近期重大事件
- 2026-10-28｜第三季營收 102.3 億美元（年增約 65%），第四季營收指引 103–105 億美元、調整後 EPS 0.81–0.83、GAAP EPS 0.80–0.82｜IT datacom（AI）是主要成長來源 [外部新聞：公司財報新聞稿；本專案：in.csv q4_rev、q4_eps、q4_eps_g]
- 2026-10-28｜股利提高 20%、新 3 年 40 億美元買回（2027-01-01 起）｜資本配置 [外部新聞：公司財報新聞稿]
- 2026-10-28｜宣布併購 AdvancedPCB、Humanetics Sensors、Dexgreen（預計 2026Q4／2027Q1 完成）｜2027 年併購營收增量約 0.64 十億美元 [外部新聞：公司財報新聞稿；本專案：in.csv acq_27]
- 2026-09-02｜股票一拆二｜每股數字口徑改變 [本專案：amphenol/README.md]
- 2026-09｜完成併購 Empire Electronics（2026 年營收約 3.2 億美元）｜汽車與工業 [外部新聞：公司財報新聞稿]

## 需要觀察的事項
- AI 銅互連份額｜NVIDIA 規格授權多家後的份額路徑是模型承重假設 [本專案：amphenol/README.md D5]｜NVIDIA 下一代機櫃（Rubin 世代）供應商名單。
- scale-up 轉光時點｜轉光折減直接乘在銅營收上 [本專案：in.csv cpo*]｜CPO 良率與導入時程。
- AI IT 資本支出 2028–2029｜Siliconomics v0.24 的 2029 年比 2028 年少，是模型 2029 年 AI 營收下滑的主因 [本專案：amphenol/README.md 命題 2]｜Siliconomics 下一版。
- 2027 年拉貨時點｜專家講座說 VR200 拉貨延後 [本專案：amphenol/README.md 待判斷]｜2027 年第一季財報。
- 非 AI 市場成長｜約六成八營收，決定 AI 放慢時營收撐不撐得住 [本專案：amphenol/README.md 命題 2]｜每季終端市場成長說法。

## 來源
1. [Amphenol Reports Record Third Quarter 2026 Results（ariva.de 轉載新聞稿）](https://www.ariva.de/news/amphenol-reports-record-third-quarter-2026-results-and-12184992)（2026-10-28）
2. [Simply Wall St：Amphenol ownership](https://simplywall.st/stocks/us/tech/nyse-aph/amphenol/ownership)（資料日 2026-11-30）
3. 本專案：`amphenol/README.md`、`amphenol/data/inputs/in.csv`、`amphenol/data/facts_amphenol.csv`、`amphenol/dist/20261221_Amphenol個股模型_v0.1.xlsx`
