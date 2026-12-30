---
ticker: MRVL
name: Marvell（邁威爾）
name_full: Marvell Technology, Inc.
listing: Nasdaq｜MRVL
hq: 美國加州聖塔克拉拉（營運總部）[外部・未經本專案檢核]
founded: 1995 [外部・未經本專案檢核]
employees: 本專案未建立
fiscal_year_end: 1 月底前後（FY2027＝2026-02-01～2027-01-30；FY(t) 對應 CY(t−1)）[本專案：mrvl/README.md 開頭]
asof: 2026-12-26
---

## 一句話定位
資料中心網通與客製 AI 晶片的設計公司：靠光互連晶片（光模組裡的 DSP）、客製 XPU（ASIC）與交換器晶片賺錢；資料中心營收＝客製 XPU＋光互連＋交換器與其他 [本專案：mrvl/README.md 開頭]。

## 公司在做什麼
- 光互連：光模組裡負責訊號處理的 PAM4 DSP、TIA／驅動器、相干 DSP，用來把 AI 伺服器之間的電訊號轉成光訊號傳遞 [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!J13]。
- 客製 XPU（ASIC，為單一雲端客戶量身設計的 AI 晶片）與 XPU 周邊晶片（attach）；主要平台是 AWS Trainium 部分世代與其他雲端自研晶片 [本專案：20261224_邁威爾個股模型_v0.5.xlsx Units!A5:A16；In!H45]。
- 交換器晶片、AEC（主動式電纜）與 retimer（訊號中繼晶片）、儲存控制晶片 [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!A10:A12]。
- 非資料中心：企業網通、電信、消費、車用／工業（合稱「通訊與其他」）[本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!A6]。

## 主要產品與營收占比
| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| 資料中心：光互連 | 光模組 DSP 等（資料中心差額推得） | 42.1%（US$3.45B ÷ 8.19B） | FY2026 | [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B13、Q!B4，Derived；占比為換算] |
| 資料中心：客製 | XPU＋XPU attach | 18.3%（US$1.5B） | FY2026 | [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B7，法說二手；換算] |
| 資料中心：儲存與其他 | 儲存控制晶片等 | 7.9%（US$0.65B） | FY2026 | [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B12，Assumed；換算] |
| 資料中心：交換器 | 乙太網路交換器晶片 | 3.7%（US$0.3B） | FY2026 | [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B10，二手；換算] |
| 資料中心：AEC 與 retimer | 主動式電纜、訊號中繼 | 2.4%（US$0.2B） | FY2026 | [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B11，二手；換算] |
| 通訊與其他 | 企業網通、電信、消費、車用 | 25.6%（US$2.09B） | FY2026 | [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B6；換算] |
| 合計 | — | 100% | FY2026 | — |

- 資料中心合計占 74.4%（US$6.10B）；FY2027 錨點升到 82.3%（10.05B ÷ 12.21B）[本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B5、Q!G5、Q!G4，換算]。
- 成長最快的線：光互連 FY2027 錨點 US$6.39B，年增 85.2%（高於公司較早的說法「超過 70%」）[本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!G13、Q!G14、Q!J14]。
- non-GAAP 毛利率：FY2026 59.5%、FY2027 錨點 59.0%；模型情境 A 的 FY2030 降到 55.5%（本版假設 HBM 不由 Marvell 代購）[本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!B16、Q!G16、PL!G11]。

## 市場定位與產業位置
- 本專案假設 Marvell 占 AWS Trainium 顆數 10%／10%／8%、其他 ASIC 5%／6%／15%、Google TPU 0／0／5%（CY2026／27／28；皆 Assumed）[本專案：20261224_邁威爾個股模型_v0.5.xlsx Units!C5:E5、Units!C9:E9、Units!C13:E13]。
- 外部對 Marvell ASIC 份額的估計：2027 約 8%（Counterpoint）／10–12%（JPMorgan）[本專案：先驗比對_AVGO_20261023.md 資料表]。
- Trainium 3 主供應商為世芯，Marvell 做 Trainium 2.5（二手）[本專案：20261224_邁威爾個股模型_v0.5.xlsx In!H45]。
- 光晶片組：模型的 Marvell 光互連約等於本專案光晶片組市場的 115%（CY2026），代表光互連包含 AI 後端可插拔光模組以外的產品，或市場層光學偏低 [本專案：20261224_邁威爾個股模型_v0.5.xlsx Units!C27、Recon!J24]。
- 客製晶片若由 Marvell 代客戶採購 HBM，毛利率會被拉低；Marvell 是否代購公司未揭露，模型基準假設代購比例 0%、高值 60% [本專案：20261224_邁威爾個股模型_v0.5.xlsx In!D35、F35、H35，Assumed]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 董事長兼執行長 | Matt Murphy | 2016 | [外部・未經本專案檢核] |
| 財務長 | Dan Durn | 2026-06-15 | 前 Adobe、Applied Materials、NXP 財務長；接替 Willem Meintjes [外部・未經本專案檢核] |

- 經營風格：本專案尚未研究。
- 近期人事：財務長於 2026-06 更換（見上表）[外部・未經本專案檢核]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Broadcom | 客製 ASIC、交換器 | 占 Google TPU 顆數 80%、其他 ASIC 55%（CY2027 假設） | [本專案：20261224_Broadcom個股模型_v0.7.xlsx Units!D5、Units!D11] |
| 世芯-KY | Trainium 設計服務 | 占 Trainium 顆數 55%（CY2027，情境 A 假設） | [本專案：20261225_世芯-KY個股模型_v0.3.xlsx Units!D6] |
| 聯發科 | Google TPU | 占 TPU 顆數 15%（CY2027 假設） | [本專案：20261224_聯發科個股模型_v0.4.xlsx Units!D6] |
| 中際旭創等光模組廠 | 光互連（Marvell 為其晶片供應商） | 中際旭創模型 FY2026 營收錨點約人民幣 1,027 億元 | [本專案：20261225_中際旭創個股模型_v0.5.xlsx PL!D5] |

- 本專案以「份額加總不超過 100%」檢查各家：CY2028 Google TPU 為 Broadcom 75%＋Marvell 5%＋聯發科 18%＝98% [本專案：20261224_Broadcom個股模型_v0.7.xlsx Units!E5；20261224_聯發科個股模型_v0.4.xlsx Units!E13]。
- 線性直驅（LPO，不用 DSP 的光模組）是光互連的替代技術；比例 +10pt 使情境 A 的 FY2028 EPS −5.9% [本專案：20261224_邁威爾個股模型_v0.5.xlsx Sens!G18]。

## 主要客戶
- 財報集中度原文口徑（10-Q Q2 FY2027，占總營收 ≥10% 的客戶）：Direct Customer：Customer A 16%（Q2 FY2027）、16%（去年同季）、16%（上半年）、16%（去年同期上半年）；Distributor：Distributor A 44%（Q2 FY2027）、34%（去年同季）、45%（上半年）、35%（去年同期上半年）。 [外部・未經本專案檢核：Marvell Form 10-Q，期間至 2026-08-01，2026-08-28]
- FY2026 10-K：Customer A 14%（FY2025 13%、FY2024 低於 10%）；Distributor A 37%（FY2025 34%、FY2024 24%）。 [外部・未經本專案檢核：Marvell Form 10-K，FY2026（期間至 2026-01-31），2026-03-11]
- 客戶認股權證：FY2025 發行給一家客戶最多 420 萬股、行使價 87.77 美元，依該客戶達成合格產品營收里程碑歸屬，列為營收減項（已歸屬 120 萬股，至 2026/8/1）；FY2026 另發給一家客戶最多 100 萬股、行使價 87.00 美元（尚無歸屬）。10-Q 未具名客戶。 [外部・未經本專案檢核：Marvell Form 10-Q，期間至 2026-08-01，2026-08-28]
- 財報未具名 Customer A 與 Distributor A。 [外部・未經本專案檢核]
- 公開已知具名客戶：AWS（2024-12-02 五年協議）、Meta（2024-10-14 客製網卡），都是公司公告。市場另普遍稱 Marvell 的 custom silicon／光互連客戶含 Amazon（AWS）、Microsoft、Google、Meta 等，但未經本次查證，僅供線索，不可當作已證實。10-K 競爭者名單提及 Alchip、Astera Labs、Broadcom、Cisco、Credo、GUC、Lightmatter、MACOM、MediaTek、Nvidia 等（為競爭者，非客戶）。 [外部・未經本專案檢核：Marvell Form 10-K，FY2026（期間至 2026-01-31），2026-03-11]

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1 | BlackRock Inc. | 9.77% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 2 | Vanguard Capital Management LLC | 6.60% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 3 | FMR, LLC | 6.49% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 4 | State Street Corporation | 4.77% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 5 | Invesco Ltd. | 3.45% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 6 | Geode Capital Management, LLC | 2.41% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 7 | Vanguard Portfolio Management LLC | 2.40% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 8 | Goldman Sachs Group Inc | 1.68% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 9 | Norges Bank | 1.62% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 10 | JPMorgan Chase & Co | 1.58% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance MRVL Holders，13F 至 2026-06-30，擷取日 2026-10-27] |

- 口徑：13F 機構持股（資料日 2026/6/30；Yahoo Finance，% Out = 占流通在外股數）。Yahoo 摘要：內部人 0.50%、機構 81.73%、機構家數 2,969。對照 2026 proxy（受益所有權，資料日 2026/1/31）：FMR LLC 126,698,928 股（14.95%）、The Vanguard Group 79,610,185 股（9.40%）、BlackRock 60,534,116 股（7.14%）。proxy 的 FMR 比例較 Yahoo 13F 高（Yahoo 僅計 FMR, LLC 6.49%），因申報主體與日期不同，請以口徑為準。 [外部・未經本專案檢核]

## 近期重大事件
- 2026-12-01｜3Q FY27 財報：淨營收 US$31.55 億（年增 52%，資料中心年增 75%）、non-GAAP 毛利率 58.4%、non-GAAP EPS US$1.11；4Q 指引營收 US$39.00 億 ±5%、non-GAAP EPS US$1.47 ±0.09，並再上調 FY28 營收展望；同日申報收購 Lumentum 的 Form S-4，目標 CY2027 年底前交割，提出 FY31 合併後 non-GAAP EPS 逾 US$35 的目標｜短期營收軌道上修，併購進入 S-4 審查 [外部新聞：公司公告（SEC 8-K、S-4）]
- 2026-11-12｜任命 Donna C. Morris、Douglas R. Bettinger（Lam Research 財務長）、Sasan K. Goodarzi 為獨立董事，董事會由 7 席擴為 10 席｜因應併購與規模擴張的治理調整 [外部新聞：公司公告（SEC 8-K）]
- 2026-11-02｜宣布以全股票收購 Lumentum（協議日 11-01；每股 LITE 換 4.500 股 MRVL，隱含企業價值 US$1,150 億，預期年化成本綜效逾 US$10 億）｜納入光元件與雷射，合併後股本與營收規模大幅改變 [外部新聞：公司公告（SEC 8-K）]
- 2026-10-06｜投資人日把 FY2028 營收展望上修到 US$20B、資料中心 18B；FY2029 客製逾 12B [本專案：20261224_邁威爾個股模型_v0.5.xlsx Recon!B9；In!H139]；其後 Q3 FY27 法說再上修到超過 US$22B，一年內共上修六次 [本專案：20261224_邁威爾個股模型_v0.5.xlsx Recon!B6、Recon!J6]｜投資人日目標高於市場預期 [外部新聞：KSL]
- 2026-08-27｜FY2027 Q2 財報：營收 US$2.74B、資料中心 2.17B；當時 Q3 指引營收 3.15B [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!D4、Q!D5]｜Q3 實績營收 3.155B、毛利率 58.4% [本專案：20261224_邁威爾個股模型_v0.5.xlsx Q!E4、Q!E16]
- 2026-08-18｜授予 Google 認股權證：最多 5,897 萬股、行使價 US$206.58，多數依每 US$5 億客製營收分批歸屬，至 FY2033；涵蓋 TPU 相關客製晶片 [外部新聞：Verdict]｜模型暫以 CY2028 TPU 份額 5% 反映 [本專案：mrvl/README.md 最大限制]
- 2026-06-11｜宣布財務長交接（Dan Durn 6-15 上任）[外部新聞：Storage Newsletter]
- 2026-03｜NVIDIA 投資 20 億美元，並合作 NVLink Fusion｜資金與生態系背書；客製晶片客戶同時也是 NVIDIA 想留住的客戶 [外部新聞：Marvell 8-K、Tom’s Hardware]

## 需要觀察的事項
- FY2028 營收超過 US$22B 的可達性｜模型情境 A 19.0B、差 13.4%（情境 B 19.2B、差 12.7%）；要補上需資料中心 ×1.18 或客製 ×1.74（情境 A）[本專案：20261224_邁威爾個股模型_v0.5.xlsx Recon!C6、Recon!D6、Recon!E6、Recon!F6、Recon!C12、Recon!C14]｜Q4 FY2027 財報（依往年節奏約 2027 年 3 月上旬）[本專案：20261224_邁威爾個股模型_v0.5.xlsx README!A22]
- 光互連規模｜光互連 ×1.2 使情境 A 的 FY2028 EPS +11.2%；每模組晶片組 ×0.8 為 −11.2% [本專案：20261224_邁威爾個股模型_v0.5.xlsx Sens!G19、G17]｜同上
- 客製代購 HBM 比例與毛利率｜模型情境 A 的 FY2030 毛利率 55.5% vs 公司 FY2031 目標中點 57.5% [本專案：20261224_邁威爾個股模型_v0.5.xlsx Recon!C32、Recon!B32]｜同上
- Google TPU 份額（認股權證案）｜TPU 份額 +5pt 使情境 A 的 FY2028 EPS +8.7% [本專案：20261224_邁威爾個股模型_v0.5.xlsx Sens!G10]｜Google 下一代 TPU 供應商消息
- 校準係數｜k_x 0.80、k_o 1.44 為顆數、份額、單價的合併係數，無法分開識別 [本專案：20261224_邁威爾個股模型_v0.5.xlsx Units!C30、Units!C31]｜下一版模型

## 來源
1. 本專案：`mrvl/README.md`；`mrvl/dist/20261224_邁威爾個股模型_v0.5.xlsx`（README、In、Q、Units、PL、Sens、Recon）；`avgo/dist/20261224_Broadcom個股模型_v0.7.xlsx`（Units）；`alchip/dist/20261225_世芯-KY個股模型_v0.3.xlsx`（Units）；`mediatek/dist/20261224_聯發科個股模型_v0.4.xlsx`（Units）；`innolight/dist/20261225_中際旭創個股模型_v0.5.xlsx`（PL）；AI半導體 `先驗比對_AVGO_20261023.md`
2. [Marvell raises 2028 revenue forecast on strong AI data center demand](https://www.ksl.com/article/51632987/marvell-raises-2028-revenue-forecast-on-strong-ai-data-center-demand)（2026-10）
3. [Marvell gives Google right to buy shares](https://www.verdict.co.uk/marvell-google-to-buy-shares/)（2026-08-20）
4. [Marvell FY2027 Q2 8-K](https://www.sec.gov/Archives/edgar/data/0001835632/000183563226000022/q227_8kx812026ex-991.htm)（2026-08-27）
5. [Marvell Announces CFO Transition](https://investor.marvell.com/news-events/press-releases/detail/1025/marvell-announces-cfo-transition)（2026-06-11）
6. [Marvell Q3 FY2027 Results（SEC 8-K Exhibit 99.1）](https://www.sec.gov/Archives/edgar/data/1835632/000110465926133339/tm2630963d1_ex99-1.htm)（2026-12-01）
7. [Marvell Form S-4（Lumentum 合併）](https://www.sec.gov/Archives/edgar/data/1835632/000110465926133358/tm2630233-1_s4.htm)（2026-12-01）
8. [Marvell appoints three independent directors（SEC 8-K Exhibit 99.1）](https://www.sec.gov/Archives/edgar/data/1835632/000183563226000026/a20261112pressrelease.htm)（2026-11-12）
9. [Marvell Form 8-K（Lumentum 合併協議）](https://www.sec.gov/Archives/edgar/data/1835632/000119312526442717/d352474d8k.htm)（2026-11-02）
