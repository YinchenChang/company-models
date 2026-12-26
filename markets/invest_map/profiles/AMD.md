---
ticker: AMD
name: AMD
name_full: Advanced Micro Devices, Inc.
listing: Nasdaq｜AMD
hq: 美國加州聖塔克拉拉 [外部・未經本專案檢核]
founded: 1969 [外部・未經本專案檢核]
employees: 本專案未建立
fiscal_year_end: 12 月最後一個週六（FY(t)＝CY(t)，不平移）[本專案：amd/README.md 開頭]
asof: 2026-12-26
---

## 一句話定位
AI 加速器（GPU）市場中 NVIDIA 以外的第二大 GPU 供應商，同時賣伺服器 CPU；資料中心 GPU 營收＝加速器市場金額 × AMD 金額份額 [本專案：20261225_AMD模型_v0.5.xlsx README!A3]。

## 公司在做什麼
- 賣資料中心晶片：Instinct GPU（MI355X、MI450／MI455X，用來訓練與執行 AI 模型）、EPYC 伺服器 CPU、DPU、FPGA；另有個人電腦（Client）、遊戲主機與顯示卡（Gaming）、嵌入式（Embedded）[本專案：20261225_AMD模型_v0.5.xlsx Q!A5:A10]。
- Helios 是 AMD 的整櫃 AI 系統（MI455X GPU＋EPYC CPU＋網通），把 GPU 賣成整櫃，對標 NVIDIA 的 NVL72 [外部・未經本專案檢核]。
- 大客戶以「GW（十億瓦）」為單位簽約：OpenAI 6 GW、Meta 6 GW（兩案合計 12 GW）、Anthropic 最多 2 GW、Oracle 首批 5 萬顆 MI450 [本專案：20261225_AMD模型_v0.5.xlsx In!E126、In!E112、In!E128、In!E129]。
- 公司不揭露資料中心內 GPU 與 CPU 的拆分；本專案的 GPU 金額是假設拆分（Assumed）[本專案：20261225_AMD模型_v0.5.xlsx Q!M6]。

## 主要產品與營收占比
| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| Data Center | Instinct GPU、EPYC CPU、DPU、FPGA | 48.0%（US$16.6B ÷ 34.6B） | FY2025 | [本專案：20261225_AMD模型_v0.5.xlsx Q!F5、Q!F4，占比為換算] |
| Client | 個人電腦 CPU | 30.7%（US$10.6B） | FY2025 | [本專案：20261225_AMD模型_v0.5.xlsx Q!F8，換算] |
| Gaming | 遊戲主機晶片、顯示卡 | 11.3%（US$3.9B） | FY2025 | [本專案：20261225_AMD模型_v0.5.xlsx Q!F9，換算] |
| Embedded | 工業、車用、通訊用嵌入式晶片 | 10.0%（US$3.5B） | FY2025 | [本專案：20261225_AMD模型_v0.5.xlsx Q!F10，換算] |
| 合計 | — | 100% | FY2025 | — |

- FY2026 錨點（Q1–Q3 實績＋Q4 指引中點，Q4 分部為假設）營收 US$52.2B，其中 Data Center 33.9B（65.0%）[本專案：20261225_AMD模型_v0.5.xlsx Q!A2、Q!K4、Q!K5，占比為換算]。
- 資料中心 GPU：FY2025 約 US$6.5B、FY2026 錨點約 15.9B，皆為假設拆分 [本專案：20261225_AMD模型_v0.5.xlsx Q!F6、Q!K6]；模型基準情境 FY2027 為 39.2B [本專案：20261225_AMD模型_v0.5.xlsx Recon!E17]。
- non-GAAP 毛利率：FY2025 52.4%、FY2026 錨點 55.6%、模型基準情境 FY2027 52.0%（由「HBM 2027 年漲一倍、AMD 吸收一半」推得值與公司參考點約 55% 取中間，假設）[本專案：20261225_AMD模型_v0.5.xlsx Q!F13、Q!K13、Recon!E11、Recon!J18]。

## 市場定位與產業位置
- 本專案推算 CY2027 AI 加速器**金額份額** AMD 7.3%、**顆數份額** 7.5%；NVIDIA 金額份額 72.8% [本專案：20261225_AMD模型_v0.5.xlsx Recon!C30、C31、C32]。
- 同一題 AI半導體 先驗比對的推導值為 3–6%，比模型的 7.3% 低，兩者並列 [本專案：先驗比對_NVDA_20261023.md N5c；universe_ai_semis_v0.2.2.csv AMD 列]。
- 每顆售價水準：FY2026 隱含每顆認列售價約 US$21.3K，低於 HSBC 估 MI355X 約 23K [本專案：20261225_AMD模型_v0.5.xlsx Recon!C21、Recon!B21]。
- 大單附帶認股權證：OpenAI、Meta 合計上限 3.2 億股，約為 FY2026 股數的 19%，依出貨 GW 分批歸屬 [本專案：20261225_AMD模型_v0.5.xlsx In!E111、Recon!J28]。
- 上游依賴 HBM（高頻寬記憶體）：HBM 是 AMD 的成本，漲價時 AMD 吸收多少由模型假設決定 [本專案：amd/README.md 驅動因子]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 董事長兼執行長 | 蘇姿丰（Lisa Su） | 2014 | [外部・未經本專案檢核] |
| 財務長 | Jean Hu | 2022 | 2026-09 仍以財務長身分公開發言 [外部・未經本專案檢核] |

- 經營風格：本專案尚未研究。
- 本專案記錄到的資本配置事實：2026 上半年買回僅 US$0.22B [本專案：20261225_AMD模型_v0.5.xlsx In!H110]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| NVIDIA | AI GPU、整櫃系統 | CY2027 加速器金額份額 72.8% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D32] |
| Google TPU（Broadcom、聯發科設計） | 自研 AI 晶片 | CY2027 金額份額 10.8% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D34] |
| AWS Trainium（世芯、Marvell 設計） | 自研 AI 晶片 | CY2027 金額份額 3.3% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D35] |
| 其他 ASIC（MTIA、Maia、昇騰等） | 自研 AI 晶片 | CY2027 金額份額 5.9% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D36] |

- AMD 與 NVIDIA 模型用同一份顆數與每顆價，所以份額可互相加總 [本專案：20261225_AMD模型_v0.5.xlsx Recon!J32]。
- 伺服器 CPU（與 Intel、Arm 架構自研 CPU 競爭）的份額：本專案未建立。

## 主要客戶
- 財報客戶集中度揭露：AMD 近年 10-K／10-Q 未列出「某客戶占營收 x%」的具名百分比（已在 FY2025 10-K 與 Q2 2026 10-Q 全文搜尋，僅有風險因子）。原文：「We depend on a small number of customers for a substantial portion of our business and we expect that a small number of customers will continue to account for a significant part of our revenue and receivables in the future.」國際銷售（以直接購買客戶的帳單地點）占 Q2 2026 營收 70%、上半年 72%。 [外部・未經本專案檢核：AMD Form 10-Q，期間至 2026-06-27，2026-08-05]
- 公開已知客戶／合作對象：
- OpenAI：2025 年 10 月（及 2026 年 2 月）發行認股權證，可購最多 1.6 億股 AMD 普通股，行使價 0.01 美元，依 OpenAI 及其關聯方採購 AMD Instinct GPU 的里程碑與股價目標分批生效；Q2 2026 新聞稿列為 Helios 機櫃部署方。 [外部・未經本專案檢核：AMD Form 10-Q，期間至 2026-06-27，2026-08-05；AMD Reports Second Quarter 2026 Financial Results（轉載），2026-08-05]
- Meta：同樣獲得 1.6 億股的 Instinct 採購里程碑認股權證（10-Q 原文）；列為 Helios 部署方。 [外部・未經本專案檢核：AMD Form 10-Q，期間至 2026-06-27，2026-08-05；AMD Reports Second Quarter 2026 Financial Results（轉載），2026-08-05]
- Anthropic：Q2 2026 新聞稿揭露策略合作，部署最高 2 GW 的 MI450 系列 GPU（Helios 機櫃），並多年期合作以 Claude 最佳化 Instinct GPU 與 ROCm。 [外部・未經本專案檢核：AMD Reports Second Quarter 2026 Financial Results（轉載），2026-08-05]
- Microsoft：擴大合作，在 Azure 大規模部署 Helios 機櫃，新增兩個 EPYC VM 系列並擴大 Pensando DPU 部署；另為 Xbox Series S/X 的 semi-custom SoC 客戶。 [外部・未經本專案檢核：AMD Reports Second Quarter 2026 Financial Results（轉載），2026-08-05；AMD Form 10-K，FY2025（期間至 2025-12-27），2026-02-04]
- Sony：PlayStation 5 的 semi-custom SoC 客戶（10-K 產品描述）。 [外部・未經本專案檢核：AMD Form 10-K，FY2025（期間至 2025-12-27），2026-02-04]
- Oracle、HUMAIN、Cirrascale、Tensorwave、Vultr：新聞稿列為 Helios 部署方（僅列名，無金額）。 [外部・未經本專案檢核：AMD Reports Second Quarter 2026 Financial Results（轉載），2026-08-05]
- Cerebras、Cisco：合作夥伴（非主要採購方）。 [外部・未經本專案檢核：AMD Reports Second Quarter 2026 Financial Results（轉載），2026-08-05]
- 提醒：以上均無官方營收占比；Valve Steam Machine 亦採 AMD semi-custom（10-K）。 [外部・未經本專案檢核：AMD Form 10-K，FY2025（期間至 2025-12-27），2026-02-04]

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1 | BlackRock Inc. | 9.21% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 2 | Vanguard Capital Management LLC | 6.52% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 3 | State Street Corporation | 4.56% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 4 | Invesco Ltd. | 3.26% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 5 | JPMorgan Chase & Co | 2.47% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 6 | Geode Capital Management, LLC | 2.42% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 7 | Vanguard Portfolio Management LLC | 2.32% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 8 | T. Rowe Price Associates Inc | 2.20% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 9 | FMR, LLC | 1.57% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |
| 10 | Morgan Stanley | 1.49% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance AMD Holders，13F 至 2026-06-30，擷取日 2026-10-27] |

- 口徑：13F 機構持股（資料日 2026/6/30；Yahoo Finance，% Out = 占流通在外股數）。Yahoo 摘要：內部人 0.42%、機構 75.32%、機構家數 5,139。對照 2026 proxy（受益所有權，資料日 2026/3/19，流通股 1,630,338,779）：Vanguard Group 142,442,745 股（8.8%）、BlackRock 124,945,206 股（7.7%，依 2024/2/1 的 13G/A）。 [外部・未經本專案檢核]

## 近期重大事件
- 2026-12-08｜技術長 Mark Papermaster 升任總裁兼技術長；資料中心解決方案事業群總經理 Forrest Norrod 通知將於 2027-09-16 退休，即日轉任顧問職｜資料中心事業群高管交棒，牽動產品路線執行延續性 [外部新聞：公司公告（SEC 8-K）]
- 2026-12-01｜與 Waymo 簽多年期策略合作，Waymo 採用 AMD 嵌入式運算（含 x86 嵌入式處理器）支援自駕車載運算｜嵌入式事業切入自駕車載運算長約 [外部新聞：Waymo 官方部落格]
- 2026-11-03｜3Q26 財報：營收 US$133.77 億（年增 45%、季增 16%）、資料中心營收 US$85 億（年增 97%）、non-GAAP 毛利率 56%、non-GAAP EPS US$2.09（年增 74%）；4Q26 營收指引約 US$170 億 ±3%（中點年增約 66%、季增約 27%）、non-GAAP 毛利率約 55%｜驗證 Instinct GPU 與 EPYC 放量速度 [外部新聞：公司公告（SEC 8-K）]
- 2026-10-07｜MI455 加速器與 Helios 整櫃（使用 HBM4）開始出貨｜MI450 世代的售價是模型最敏感的變數之一 [外部新聞：Cryptopolitan]
- 2026-09-28｜宣布以全股票約 US$8.2B 收購 AI 研究實驗室 World Labs（李飛飛共同創辦），預計 2026 年底前完成｜股數稀釋，模型未納入 [外部新聞：Northeast Times]
- 2026-09-28｜Advancing AI 2026 大會展示 Helios 整櫃 [外部新聞：Stocktwits]
- 2026-08-04｜Q2 2026 財報：營收 US$11.5B、Data Center 6.7B；Q3 營收指引 13.0B [本專案：20261225_AMD模型_v0.5.xlsx Q!H4、Q!H5、In!E88]；法說稱 2027 資料中心「逾一倍」（二手）[本專案：20261225_AMD模型_v0.5.xlsx Recon!I7]

## 需要觀察的事項
- 每顆售價（認列係數 k_rec 0.708 是否延續）｜改用市場層每顆價時，基準情境 FY2027 EPS +11.2% [本專案：20261225_AMD模型_v0.5.xlsx Recon!C20、Sens!E8]｜Q4 2026 財報（2027-02 初）[本專案：amd/README.md v0.3 重點觀察]
- HBM 漲價吸收比例｜0 或 1 使基準情境 FY2027 EPS ±7.6%；FY2028 起情境 A／B／C 取 0.2／0.5／0.7 [本專案：20261225_AMD模型_v0.5.xlsx Sens!E9、E10、In!E186:E188]｜HBM4 合約價消息
- 2027 資料中心「逾一倍」可達性｜模型基準情境 FY2027 資料中心 US$75.1B，比公司說法換算的 67.8B 高 10.9%；保守情境 56.5B（低 16.6%）[本專案：20261225_AMD模型_v0.5.xlsx Recon!E7、B7、F7、G7、H7]｜同上
- 模型 EPS 與共識的落差｜FY2027 基準情境 15.15 vs 共識 17.65（Yahoo Finance，二手），差 −14.2% [本專案：20261225_AMD模型_v0.5.xlsx Recon!E13、B13、F13]｜同上
- 認股權證歸屬與 World Labs 增發｜權證占 FY2029 股數 8.6%（情境 A）[本專案：20261225_AMD模型_v0.5.xlsx Recon!C28]；World Labs 增發的股數本專案未建立｜收購完成（預計 2026 年底）

## 來源
1. 本專案：`amd/README.md`；`amd/dist/20261225_AMD模型_v0.5.xlsx`（README、In、Q、PL、Recon、Sens）；`nvidia/dist/20261224_NVIDIA個股模型_v0.4.xlsx`（Units）；AI半導體 `先驗比對_NVDA_20261023.md`；`markets/invest_map/data/universe_ai_semis_v0.2.2.csv`
2. [AMD to Buy AI Research Lab World Labs in $8.2 Billion Stock Deal](https://northeasttimes.com/2026/09/28/amd-to-buy-ai-research-lab-world-labs-in-8-2-billion-stock-deal)（2026-09-28）
3. AMD MI455／Helios 開始出貨（Cryptopolitan，2026-10-07；經 [autobound 新聞彙整](https://www.autobound.ai/companies/amd/news) 取得，僅標題）
4. [AMD Helios in production（igor'sLAB 轉述 Reuters）](https://www.igorslab.de/en/amd-helios-in-production-mi455x-epyc-venice-openai-challenge-nvidia-ai-racks/)（日期未標示）
5. [AMD Reports Second Quarter 2026 Financial Results（8-K）](https://www.sec.gov/Archives/edgar/data/0000002488/000000248826000121/q22026991.htm)（2026-08）
6. [AMD CFO Jean Hu（247wallst）](https://247wallst.com/investing/2026/09/09/amd-rises-3-as-cfo-lifts-ai-chip-market-forecast-toward-3-trillion-intel-ticks-up/)（2026-09-09）
7. [AMD Reports Third Quarter 2026 Financial Results（SEC 8-K Exhibit 99.1）](https://www.sec.gov/Archives/edgar/data/2488/000000248826000188/q32026991.htm)（2026-11-03）
8. [Waymo x AMD（Waymo 部落格）](https://waymo.com/blog/2026/12/waymoxamd/)（2026-12-01）
9. [AMD Form 8-K Item 5.02](https://www.sec.gov/Archives/edgar/data/2488/000000248826000223/amd-20261202.htm)（2026-12-08）
