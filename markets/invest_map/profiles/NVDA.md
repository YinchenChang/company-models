---
ticker: NVDA
name: NVIDIA
name_full: NVIDIA Corporation
listing: Nasdaq｜NVDA
hq: 美國加州聖塔克拉拉 [外部・未經本專案檢核]
founded: 1993 [外部・未經本專案檢核]
employees: 本專案未建立
fiscal_year_end: 1 月底（FY(t)＝t−1 年 2 月～t 年 1 月）[本專案：nvidia/README.md 開頭]
asof: 2026-12-26
---

## 一句話定位
AI 加速器（GPU）與整櫃系統的最大供應商，靠「加速器顆數 × 每顆售價＋網通附掛」賺錢 [本專案：nvidia/README.md 開頭]。

## 公司在做什麼
- 賣 AI 運算晶片（GPU，圖形處理器，現在主要用來訓練與執行 AI 模型）與整櫃伺服器系統，客戶是雲端業者、AI 實驗室與企業 [外部・未經本專案檢核]。
- 產品世代：Blackwell（B200／B300）、Rubin、Rubin Ultra；本專案以各世代顆數建模 [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!A6:A9]。
- 網通（把成千上萬顆 GPU 連起來的交換器、網卡、NVLink）約占資料中心營收兩成：FY2027 Q1 運算 US$60.4B、網通 US$14.8B [本專案：先驗比對_NVDA_20261023.md 資料表、N3]。
- 公司自 FY2027 Q1 起只揭露 Data Center 與 Edge Computing 兩個平台 [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Q!M6]。

## 主要產品與營收占比
| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| Data Center | GPU、整櫃系統、網通 | 89.7%（US$193.7B ÷ 215.9B） | FY2026 | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Q!F5、Q!F4，占比為換算] |
| Edge Computing | 舊 Gaming＋ProViz＋Auto＋OEM 合計 | 10.3%（US$22.2B） | FY2026 | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Q!F6] |
| 合計 | — | 100% | FY2026 | — |

- FY2027 Q2 單季 Data Center 占比升到 92.5%（89.0 ÷ 96.2）[本專案：20261224_NVIDIA個股模型_v0.4.xlsx Q!H5、Q!H4，換算]。
- 毛利率：FY2026 71.1%；FY2027 錨點 73.9% [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Q!F9、Q!K9]。
- 資料中心內運算與網通的全年拆分：本專案未建立（README 記為未找到）。

## 市場定位與產業位置
- 本專案推算 CY2027 加速器**金額份額** NVIDIA 70.9%，但**顆數份額**只有 28.6%：ASIC 每顆便宜很多 [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D32、Units!D26]。
- 同一題 Broadcom 模型現算出 70.9%，與本模型一致 [本專案：20261224_Broadcom個股模型_v0.7.xlsx Recon!C24]；低於先驗比對推導區間 75–82% [本專案：先驗比對_NVDA_20261023.md N5a]。
- 上游依賴：台積電（晶圓、CoWoS 封裝）與 HBM（高頻寬記憶體）；本專案台積電模型 2027 年 CoWoS 需求 ÷ 可用產能 74%、HBM 需求低於供給約 5%，兩者都還不構成瓶頸，但 HBM 已接近供需平衡 [本專案：20261225_台積電個股模型_v0.6.xlsx CoWoS!C17、C18]。
- 中國：公司 FY2027 Q3 指引假設中國資料中心運算營收為 0 [本專案：nvidia/README.md 驅動因子]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 創辦人、執行長 | 黃仁勳（Jensen Huang） | 1993 | 共同創辦人 [外部・未經本專案檢核] |
| 財務長 | Colette Kress | 2013 | 2026 年仍在任，未見異動 [外部・未經本專案檢核] |

- 經營風格：本專案尚未研究。
- 公司供應與產能承諾 US$390B（Q3 FY27；前兩季 119、279），其中 FY2028 到期 203 [本專案：20261224_NVIDIA個股模型_v0.4.xlsx README!A93]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Google TPU（Broadcom 設計） | 自研 AI 晶片 | CY2027 金額份額 11.5% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D34] |
| AMD Instinct | GPU | CY2027 金額份額 7.8% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D33] |
| AWS Trainium | 自研 AI 晶片 | CY2027 金額份額 3.5% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D35] |
| 其他 ASIC（MTIA、Maia、昇騰等） | 自研 AI 晶片 | CY2027 金額份額 6.3% | [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D36] |

- ASIC 顆數 2027 年已過半（JPMorgan 54%），但金額只占約 14–19% [本專案：先驗比對_NVDA_20261023.md N5b]。
- 本模型情境 A 的 NVIDIA 加速器顆數 CY2027 約 5.6M、CY2028 約 6.6M、CY2029 約 7.3M [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Units!D6:D9、E6:E9、F6:F9]。

## 主要客戶
- 直接客戶（direct customers）集中度，10-Q 原文口徑（占總營收）：
- Q2 FY27：「one direct customer represented 16% of total revenue, which was primarily attributable to the Compute & Networking segment.」FY27 上半年：「three direct customers represented 16%, 15%, and 13% of total revenue」，均主要屬 Compute & Networking。去年同期 Q2 FY26 為兩家 23% 與 16%；FY26 上半年 20% 與 15%。 [外部・未經本專案檢核：NVIDIA Form 10-Q，期間至 2026-07-26，2026 年 8 月下旬]
- Q1 FY27：三家直接客戶分別占 21%、17%、16%（Q1 FY26 為 16%、14%）。 [外部・未經本專案檢核：NVIDIA Form 10-Q，期間至 2026-04-26，2026 年 5 月]
- 應收帳款集中度：2026/7/26 五家直接客戶占應收 22%、14%、13%、11%、10%（2026/4/26 為三家 30%、18%、16%）。 [外部・未經本專案檢核：NVIDIA Form 10-Q，期間至 2026-07-26，2026 年 8 月下旬；NVIDIA Form 10-Q，期間至 2026-04-26，2026 年 5 月]
- 間接客戶：10-Q 稱營收集中於少數直接與間接客戶，部分間接客戶個別占營收 10% 以上；並估計「one AI research and deployment company」透過向 NVIDIA 客戶購買雲端服務，貢獻了「meaningful amount」營收。直接客戶多為系統整合商與經銷商，間接客戶含 CSP、AI clouds、AI model makers、企業與公部門。 [外部・未經本專案檢核：NVIDIA Form 10-Q，期間至 2026-07-26，2026 年 8 月下旬]
- 結構性說明：Q1 FY27 CFO 稱 Hyperscaler 約占 Data Center 營收 50%；Q2 FY27 Hyperscale 48,710 ÷ Data Center 89,023 ≈ 55%（本檔計算）。 [外部・未經本專案檢核：NVIDIA Form 10-Q，期間至 2026-04-26，2026 年 5 月；NVIDIA Q2 FY27 CFO Commentary（8-K），2026-08-26]
- 10-Q 未具名直接客戶（Customer A/B…）；外部媒體曾推測為鴻海/Foxconn、Quanta、Wistron、Dell、Supermicro 等 ODM/OEM（推測，未獲 NVIDIA 證實，本次未取得可引用的原文來源）。 [外部・未經本專案檢核]
- 公開具名客戶／合作對象（Q2 FY27 法說會逐字稿，2026/8/26） [外部・未經本專案檢核：NVIDIA Q2 FY2027 Earnings Call 逐字稿，2026-08-26]：
- AWS：宣布本季起額外部署 200 萬顆 GPU 與 Vera CPU。 [外部・未經本專案檢核]
- Oracle（OCI）：Vera CPU 首批出貨的 lead partner。 [外部・未經本專案檢核]
- SpaceXAI：與 OCI 並列 Vera CPU lead partner。 [外部・未經本專案檢核]
- OpenAI：現有與規劃承諾約 12 GW NVIDIA Compute，含 4.25 GW Portsmouth 站點。 [外部・未經本專案檢核]
- CoreWeave、Nebius、Nscale：neocloud，NVIDIA 稱協助其建立基礎設施業務；Nebius 預計為 Groq 3 LPX 系統量產首批客戶。 [外部・未經本專案檢核]
- 區域 neocloud：Firebird、Cassava Technologies、GMI Cloud、Yotta、Neysa、Firmus、YTL AI Cloud。 [外部・未經本專案檢核]
- 企業/主權：Bristol Myers Squibb（Vera Rubin AI factory）、Roche、Lilly、Samsung Electronics（cuLitho）、Hudson River Trading、Jane Street、Noetra（日本）、LG、Hyundai Motor Group。 [外部・未經本專案檢核]
- Anthropic、Meta、Google（Gemini）、xAI(Grok)：逐字稿僅列為在 NVIDIA 上運行的模型，未稱為購買方。Microsoft 未出現在該逐字稿。 [外部・未經本專案檢核]
- 結論：未找到 NVIDIA 官方揭露各客戶占營收具名比例。 [外部・未經本專案檢核]

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1 | BlackRock Inc. | 8.06% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 2 | Vanguard Capital Management LLC | 6.39% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 3 | FMR, LLC（Fidelity） | 4.26% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 4 | State Street Corporation | 4.19% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 5 | Geode Capital Management, LLC | 2.52% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 6 | Vanguard Portfolio Management LLC | 2.15% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 7 | JPMorgan Chase & Co | 1.86% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 8 | T. Rowe Price Associates Inc | 1.53% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 9 | Morgan Stanley | 1.48% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |
| 10 | Invesco Ltd. | 1.37% | [外部・未經本專案檢核：資料日 2026/6/30；Yahoo Finance NVDA Holders，資料截至 2026-06-30，擷取日 2026-10-27；InsiderSet NVDA Institutional Ownership，13F 2026-06-30，擷取日 2026-10-27] |

- 口徑：13F 機構持股（資料日期 2026/6/30，Yahoo Finance 整理，% Out = 占流通在外股數）。同一集團下 Vanguard 分為兩個申報主體，已照原表列示。Yahoo 另列：內部人持股 4.01%、機構持股 71.41%、機構家數 7,703。創辦人 Jensen Huang 為內部人，未列在該 13F 表，最新 proxy beneficial ownership 比例本次未查。 [外部・未經本專案檢核]

## 近期重大事件
- 2026-12-07｜薪酬委員會核定：黃仁勳 11-11 辭職時沒收約 US$1.89 億未歸屬股權，復職後至 FY2028 底年薪 US$1、不參與現金激勵且 2027 年 3 月不獲新股權；另核給 Colette Kress 代理執行長現金津貼 US$25 萬與 US$2,000 萬兩年期 RSU，四位高管各 US$1,500 萬兩年期留任 RSU（12-09 申報）｜高層復職後的薪酬與留任安排，關乎治理穩定與股權激勵費用 [外部新聞：公司公告（SEC 8-K）]
- 2026-11-23｜董事會一致表決，即日恢復黃仁勳總裁、執行長與董事職務；Colette Kress 卸下代理執行長，續任財務長｜11-11 執行長異動的不確定性解除 [外部新聞：公司公告（SEC 8-K）]
- 2026-11-17｜FY2027 Q3 財報：營收 US$115.8B（高於公司原指引 108B）、Data Center 107.6B；Q4 指引 130B（含多一週）｜FY2027 錨點改為前三季實績＋第四季指引 [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Q!I4、Q!I5、Q!J4]
- 2026-11-11｜董事會接受創辦人黃仁勳辭去總裁、執行長與董事，即日生效（11-12 公告）；財務長 Colette Kress 兼任代理執行長，董事會開始遴選正式執行長；Harvey C. Jones 出任公司首位董事會主席｜模型基準不因此改變，只列敏感度與風險登錄（溢價保留、情境權重、WACC 加點三組案例，參數無實證）[Verified：NVIDIA 8-K（事件日 2026-11-11）與公司新聞稿 2026-11-12；模型處理見本專案 20261224_NVIDIA個股模型_v0.4.xlsx Sens 頁「執行長異動敏感度」]
- 2026-10-19｜在德國投資高峰會與德國政府簽署「實體 AI」合作備忘錄，並宣布在歐洲投資新創與研究機構｜歐洲主權 AI 需求 [外部新聞：The Next Web]
- 2026-10-14｜IDC 報告指 NVIDIA 在中國 AI 晶片的份額於 2026 上半年明顯下滑，本土晶片（華為等）替代｜中國營收難回升 [外部新聞：GuruFocus 引 IDC]
- 2026-10-10｜FT 報導 NVIDIA 正探討與 AI 新創 Reflection AI 的交易（含收購）｜往模型端延伸 [外部新聞：Bloomberg 轉述 FT]
- 2026-08-27｜首批 H200 依美國新許可制度出貨中國，金額很小｜Q3 指引仍假設中國資料中心運算為 0 [外部新聞：SCMP]

## 需要觀察的事項
- 營收水準係數 k_rec（0.812）｜FY2027 由下而上營收比公司錨點高約 23%，差額來源未驗證。第三季已公布（錨點＝前三季實績＋第四季指引）：累計實績只比 Siliconomics 同期間換算值低 1.6%，已大致相符；最近一季年化則高 16.8%，略超過 ±15% 的對帳門檻，所以判定仍是「時差邊界」。最近一季年化在成長年度本來就會偏高，不能直接當成全年水準｜FY2027 Q4 財報（約 2027-02）[本專案：20261224_NVIDIA個股模型_v0.4.xlsx Coord!D130、Coord!F163、Coord!F164、Coord!G163:G165、Coord!D127]
- FY2028 毛利率｜模型情境 B 71.1% vs 公司 72–73%，差在 HBM 成本吸收比例（假設 0.5）[本專案：20261224_NVIDIA個股模型_v0.4.xlsx Recon!E8、Recon!B8]｜同上
- ASIC 金額份額｜±5 個百分點使 FY2028 EPS ±7.0% [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Sens!E9、E10]｜Broadcom 2026-12 財報
- 2028 後顆數持平｜CY2029 顆數持平時 FY2030 EPS 只成長 1.9%（情境 A 原為 14.6%）；基準情境 B 更弱，EPS 在 FY2029 年減 12.5%、FY2030 再減 8.3%[本專案：20261224_NVIDIA個股模型_v0.4.xlsx Sens!N18、README!A45]｜CoWoS、HBM 2027–28 擴產消息
- 中國恢復｜恢復 10／20／40（US$B）使 FY2028 EPS +1.7%／+3.3%／+6.6% [本專案：20261224_NVIDIA個股模型_v0.4.xlsx Sens!E13、E14、E15]｜美國許可與中國採購政策

## 來源
1. 本專案：`nvidia/README.md`；`nvidia/dist/20261224_NVIDIA個股模型_v0.4.xlsx`（README、Q、Units、Recon、Sens、Coord）；`avgo/dist/20261224_Broadcom個股模型_v0.7.xlsx`（Recon）；`tsmc/dist/20261225_台積電個股模型_v0.6.xlsx`（CoWoS）；AI半導體 `先驗比對_NVDA_20261023.md`
2. [Germany signs AI partnership with Nvidia at Berlin investment summit](https://thenextweb.com/news/germany-nvidia-ai-partnership-berlin-summit)（2026-10-20）
3. [Nvidia's Market Share in China AI Chips Drops Amid U.S. Export Restrictions](https://www.gurufocus.com/news/9122830/nvidias-market-share-in-china-ai-chips-drops-amid-us-export-restrictions-nvda)（2026-10-14）
4. [Nvidia Explores Deal Options With Reflection AI, Financial Times Says](https://www.bloomberg.com/news/articles/2026-10-10/nvidia-is-in-talks-to-acquire-reflection-ai-the-ft-reports)（2026-10-10，僅標題）
5. [Nvidia ships first H200 chips to China, but forecasts no data-centre computing revenue](https://www.scmp.com/tech/big-tech/article/3365383/nvidia-ships-first-h200s-china-forecasts-no-data-centre-computing-revenue)（2026-08-27）
6. [NVIDIA fiscal 2Q27 financial results](https://www.storagenewsletter.com/2026/08/27/nvidia-fiscal-2q27-financial-results/)（2026-08-27）
7. [Nvidia Earnings Date: Q3 FY2027](https://www.cmelitegroup.com/knowledge-hub/nvidia-earnings-date/)（2026-10-21，日期未確認）
8. [NVIDIA reinstates Jensen Huang（SEC 8-K Exhibit 99.1）](https://www.sec.gov/Archives/edgar/data/1045810/000104581026000090/nov23pressrelease.htm)（2026-11-23）
9. [NVIDIA Form 8-K Item 5.02](https://www.sec.gov/Archives/edgar/data/1045810/000104581026000100/nvda-20261207.htm)（2026-12-07）
