---
ticker: PUB
name: Publicis
name_full: Publicis Groupe S.A.
listing: Euronext Paris｜PUB
hq: 本專案未查
founded: 本專案未查
employees: 約 114,000（2025-12-31）[本專案：data/facts_publicis.csv，Interested-party（公司自揭約數）]
fiscal_year_end: 12 月底（半年報為主，另有季營收公告）
asof: 2026-12-26
---

## 一句話定位
全球前三大廣告集團中資料與科技轉型最深的一家：替品牌做媒體採購、創意製作、第一方資料與科技顧問，收入多按人力與專案計費；AI 方向「分歧」：AI 會壓縮按工時計價的製作與採購人力，但資料平台（Epsilon、2026 年第四季併入的 LiveRamp）有機會把收費轉成資料與平台費 [本專案：software_ai/publicis/README.md 命題 1，判斷]。

## 公司在做什麼
- Connected Media：媒體策劃與採購、Epsilon 第一方資料與身分辨識、零售與電商行銷；占淨營收約 62%（2026 第三季）[本專案：data/facts_publicis.csv，Interested-party]。
- Intelligent Creativity：廣告創意與內容製作；占淨營收約 25% [本專案：同上，Interested-party]。
- Technology：Publicis Sapient 數位轉型與科技顧問；占淨營收約 13% [本專案：同上，Interested-party]。
- LiveRamp：資料串接與隱私安全的資料協作平台，企業價值 2,167 百萬美元，2026-11 完成併購 [本專案：README「LiveRamp 併購的處理」，Interested-party]。
- 公司以淨營收（營收扣除代墊給第三方的費用）管理，代墊（pass-through）幾乎零毛利 [本專案：data/segments.json]。

## 主要產品與營收占比
FY2025 營收 17,399 百萬歐元，其中代墊 2,852、淨營收 14,547 [本專案：data/facts_publicis.csv，Verified]。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| Connected Media | 媒體採購、Epsilon 資料、商務行銷 | 約 62%（淨營收） | 2026 第三季 | [本專案：facts_publicis.csv，Interested-party] |
| Intelligent Creativity | 創意與內容製作 | 約 25%（淨營收） | 2026 第三季 | [本專案：同上，Interested-party] |
| Technology | Sapient 科技顧問 | 約 13%（淨營收） | 2026 第三季 | [本專案：同上，Interested-party] |
| 代墊 | 代客戶支付的第三方費用，零毛利 | 16.4%（營收） | FY2025 | [本專案：facts_publicis.csv；2,852÷17,399，換算] |

- 公司不把三大業務列為報告分部，也不揭露各線金額與利益率；模型依第三季占比分攤 [本專案：data/segments.json，Derived]。
- 營業利潤 2,648 百萬歐元（FY2025，淨營收口徑利潤率 18.2%）；2026 年指引淨營收有機成長 +4.5%～+5%、利潤率略高於 18.2% [本專案：facts_publicis.csv，Verified／Interested-party]。
- 美國占淨營收約 59%（2026 第三季）[本專案：facts_publicis.csv，Interested-party]。

## 市場定位與產業位置
- 本圖歸在廣告代理與行銷服務次產業（AGY），重要性 1、市場位置 1，AI 方向「分歧」[本專案：software_ai/map/build_position.py PUB 列，判斷]。
- 個股模型在本圖（software_ai/publicis），掛在本列 [本專案：software_ai/map/extract_models.py]。
- 淨營收有機成長 FY2025 +5.6%、2026 前九月 +4.8%，領先多數同業 [本專案：facts_publicis.csv，Interested-party]。
- 人事成本占淨營收 65.6%（2026 上半年，上年同期 66.7%），AI 省下的工時是承重變數 [本專案：facts_publicis.csv；README 承重輸入 2]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 管理層名單 | 本專案未查 | — | — |

- 經營風格：本專案尚未研究。
- 資本配置：FY2025 每股股利 3.75 歐元（2026-07 發放）；以併購補資料與科技能力（Epsilon、Sapient、LiveRamp）[本專案：facts_publicis.csv；README 命題 1，Verified]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Omnicom（OMC） | 全球最大廣告集團（已併 Interpublic）；本圖另列 | P/S 1.01 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_publicis.json] |
| WPP | 歐洲最大，業務組成最接近 | P/S 0.33 倍 | [本專案：同上] |
| 電通 Dentsu | 日本最大，海外業務占比高 | P/S 0.61 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_publicis.json] |
| Havas | 歐洲，2024 年自 Vivendi 分拆 | P/S 0.61 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_publicis.json] |

- 同業 P/S 中位 0.61 倍，Publicis 1.46 倍（2026-12-24 現價口徑）；歷史相對倍數在 2023-12 前後斷成兩段（1.01–1.27 對 1.95–2.61）[本專案：20261224_Publicis個股模型_v0.2.xlsx Val!B73、B90、README!A17，Derived]。
- Stagwell、S4 Capital 不在共用收盤檔，Accenture Song 等沒有單獨掛牌，未列為同業 [本專案：README 同業節]。

## 主要客戶
- 財報揭露的客戶集中度：本專案未查。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| 具名客戶 | 本專案未查 | — | — |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1–10 | 本專案未查 | — | — |

- 口徑：本專案未查。

## 近期重大事件
- 2026-11｜完成併購 LiveRamp（每股 38.50 美元，企業價值 2,167 百萬美元）｜資料平台占比再提高 [本專案：README，Interested-party]
- 2026-10-13｜第三季營收：淨營收 3,808 百萬歐元、有機 +5.0%；全年指引有機 +4.5%～+5% [本專案：facts_publicis.csv，Verified／Interested-party]
- 2026-07｜上半年業績：營收 8,734、淨營收 7,229 百萬歐元 [本專案：facts_publicis.csv，Verified]

## 需要觀察的事項
- 淨營收有機成長是否持續領先同業｜模型 Connected Media 成長是第三承重輸入 [本專案：README 承重輸入 3]｜2027-02 全年業績
- 相對同業 P/S 倍數｜2023-12 後的重估能否維持，是評等最敏感的輸入 [本專案：README 承重輸入 1]｜每週換價
- AI 省下的人力成本與讓價比例｜決定利潤率升或降 [本專案：README 承重輸入 2]｜半年報人事成本率
- LiveRamp 的收購價分攤與整合後成長｜商譽攤銷與成長率尚為假設 [本專案：README「LiveRamp 併購的處理」]｜2027-02 全年業績

## 來源
1. 本專案：`software_ai/publicis/data/facts_publicis.csv`；`software_ai/publicis/README.md`；`software_ai/publicis/data/segments.json`；`software_ai/data/relmult_hist/companies.d/publicis.json`；`software_ai/data/relmult_hist/peer_ps.d/20261218/publicis.csv`；`software_ai/map/build_position.py`
