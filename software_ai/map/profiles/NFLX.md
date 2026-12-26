---
ticker: NFLX
name: Netflix
name_full: Netflix, Inc.（網飛）
listing: Nasdaq｜NFLX（2025-11 已 10 比 1 分割）
hq: 本專案未查
founded: 本專案未查
employees: 本專案未查
fiscal_year_end: 12 月底（會計年度＝曆年）
asof: 2026-12-26
---

## 一句話定位
全球串流影音龍頭，靠付費會員的月費（訂閱）與廣告方案賺錢；AI 方向「分歧」：AI 讓內容製作變便宜，但同一股力量讓內容供給暴增、使用者時間被短影音與 AI 內容分走 [本專案：software_ai/netflix/README.md 命題]。

## 公司在做什麼
- 串流影音訂閱：會員每月付費觀看影集、電影與節目；營收＝平均付費會員 × 每會員月收入（ARM）× 12，再加廣告營收 [本專案：software_ai/netflix/README.md 命題]。
- 廣告方案：較便宜、含廣告的訂閱方案；公司稱 2025 年廣告營收「超過 15 億美元」，2026 年指引由約 30 億下修到約 27 億美元 [本專案：data/research_netflix.md 2，Interested-party]。
- 最大成本是內容攤銷（自製與授權內容的成本分年認列），2025 年占營收 36.3% [本專案：README 命題，Verified]。
- AI：公司稱 2026 年約 300 部作品用了 GenAI（生成式 AI）製作工作流程（以後期製作為主），並收購 GenAI 製片工具 InterPositive [本專案：research_netflix.md 2，Interested-party]。
- 2025 年起公司不再揭露各地區付費會員數與 ARM；本專案模型的會員與 ARM 為假設，以地區營收實績校準 [本專案：README 命題，Assumed]。

## 主要產品與營收占比
FY2025 合併營收 45,183 百萬美元、營業利益 13,327 百萬美元 [本專案：data/facts_netflix.csv，Verified]。公司按地區揭露營收（金額含廣告）。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| 美國與加拿大（UCAN） | 最大市場 | 44.2%（19,957 百萬美元） | FY2025 | [本專案：software_ai/netflix/segments.json；占比＝19,957÷45,183，換算] |
| 歐洲、中東與非洲（EMEA） | 第二大市場 | 32.1%（14,515 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| 拉丁美洲（LATAM） | — | 11.9%（5,358 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| 亞太（APAC） | — | 11.8%（5,354 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| 合計 | US GAAP 合併 | 100%（45,183 百萬美元） | FY2025 | [本專案：facts_netflix.csv] |

- Q3'26 營收 12,874 百萬美元、年增 11.8%，營業利益率 34.6% [本專案：README 命題，Verified]。
- 公司 2026 年指引：營收約 511 億美元（年增約 13%）、營業利益率 31.5%、自由現金流約 120 億美元 [本專案：research_netflix.md 2，Interested-party]。
- 2025 年底付費會員「超過 325M」（公司說法）；模型推得 FY2025 會員合計 326.3 百萬 [本專案：README 命題；facts_netflix.csv]。

## 市場定位與產業位置
- 本圖歸在內容、串流與 IP 次產業（CNT），重要性 1、市場位置 1，AI 方向「分歧」[本專案：software_ai/map/build_position.py NFLX 列，判斷]。
- 個股模型在本圖（software_ai/netflix），掛在本列 [本專案：software_ai/map/extract_models.py]。
- 受益面：內容攤銷是最大成本，GenAI 節省一點就有感；侵蝕面：觀看時數 2025 年只增 1.5%、2026 上半年增 2%，YouTube、Reels、TikTok 同時爭奪時間與廣告預算 [本專案：README 命題，Interested-party]。
- 市場在 2026 年把 Netflix 的 P/S 從同業的約 1.5 倍降到目前的 0.86 倍；新聞歸因成長放緩、觀看資料揭露減少、廣告層進度慢 [本專案：README 命題；research_netflix.md 3，Interested-party]。
- 2026-02 華納兄弟探索合併協議終止，公司收到終止費 28 億美元（列營業外）[本專案：research_netflix.md 1，Verified]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 管理層名單 | 本專案未查 | — | — |

- 經營風格：本專案尚未研究。
- 資本配置：剩餘買回授權 223 億美元；本專案模型不預測買回 [本專案：README 折現率與股權橋]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Disney（DIS） | 串流（Disney+、Hulu）與影視內容 | P/S 2.28 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_netflix.json] |
| Spotify（SPOT） | 訂閱制媒體＋廣告層（音訊） | P/S 6.33 倍；本圖另列 | [本專案：data/relmult_hist/out/peer_ps_20261225_netflix.json] |
| Alphabet（GOOGL；YouTube） | 使用時間與影音廣告 | P/S 7.64 倍；本圖另列 | [本專案：data/relmult_hist/out/peer_ps_20261225_netflix.json] |
| Meta（META） | 短影音（Reels）分走使用時間 | P/S 7.81 倍；本圖另列 | [本專案：data/relmult_hist/out/peer_ps_20261225_netflix.json] |
| Take-Two（TTWO） | 娛樂 IP | P/S 6.17 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_netflix.json] |

- 同業 P/S 中位 6.33 倍，本公司 5.42 倍（2026-12-24 現價口徑）[本專案：20261224_Netflix個股模型_v0.2.xlsx Val!B53、B71、B72，Derived]。
- 華納兄弟探索、Paramount Skydance、Roku、Comcast 不在收盤檔，未納入同業 [本專案：research_netflix.md 4]。

## 主要客戶
- 財報揭露的客戶集中度：未找到；客戶為大量個人付費會員與廣告主。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| 具名客戶 | 未找到 | 消費者訂閱業務，公司不列客戶清單 | [本專案：research_netflix.md] |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1–10 | 本專案未查 | — | — |

- 口徑：本專案未查（下次滾入財報時補代理委託書主要股東表）。

## 近期重大事件
- 2026-10-20｜Q3'26 財報：營收年增 11.8%、營業利益率 34.6%；2026 年廣告營收指引下修到約 27 億美元，財報後股價下跌 [本專案：research_netflix.md 1、2、3，Verified／Interested-party]
- 2026-07-17｜Q2'26 財報：GenAI 用於約 300 部作品；觀看時數上半年 +2%，之後改為每年第一季公布一次；財報後盤前跌逾 10% [本專案：research_netflix.md 1、2、3]
- 2026 年第一季｜Q1'26 財報：華納兄弟終止費 28 億美元列營業外 [本專案：research_netflix.md 1，Verified]
- 2026-02-27｜華納兄弟探索合併協議終止 [本專案：research_netflix.md 1，Verified]

## 需要觀察的事項
- UCAN 訂閱 ARM 年增｜模型營運輸入中最承重的一項 [本專案：software_ai/netflix/README.md 結果]｜Q4'26 財報（約 2027-01）
- 廣告營收進度｜2026 年指引已由約 30 億下修到約 27 億美元 [本專案：research_netflix.md 2]｜同上
- 相對同業的 P/S 倍數｜估值上檔主要來自倍數重估；若 2026 年是結構性降級，倍數應低於歷史中位 [本專案：README 待判斷]｜每週換價
- 觀看時數與使用時間｜AI 內容與短影音侵蝕的直接指標 [本專案：README 命題]｜2027 年第一季公布
- GenAI 節省的內容成本｜受益面的承重量，目前沒有金額揭露 [本專案：research_netflix.md 5]｜公司揭露時

## 來源
1. 本專案：`software_ai/netflix/data/research_netflix.md`；`software_ai/netflix/data/facts_netflix.csv`；`software_ai/netflix/segments.json`；`software_ai/netflix/README.md`；`software_ai/data/relmult_hist/companies.d/netflix.json`；`software_ai/map/build_position.py`
