---
ticker: BKNG
name: Booking Holdings
name_full: Booking Holdings Inc.
listing: Nasdaq｜BKNG（2026-04-02 已 1 拆 25）
hq: 本專案未查
founded: 本專案未查
employees: 本專案未查
fiscal_year_end: 12 月底（曆年）
asof: 2026-12-26
---

## 一句話定位
全球最大線上旅遊平台（Booking.com、Priceline 等），靠住宿與旅遊訂房的抽成賺錢；AI 方向「分歧」：AI 代理（ChatGPT、Gemini、Google AI Mode）可能繞過它最大的獲客入口並壓低抽成，但代理完成訂房仍需要它的庫存、價格、評論與支付 [本專案：software_ai/booking/README.md 命題 1，判斷]。

## 公司在做什麼
- 線上訂房：旅客透過 Booking.com 等網站訂住宿、機票、租車；公司按成交金額抽成。FY2025 間夜（訂出的房間晚數）12.35 億、總預訂額 1,861 億美元 [本專案：README 整合待辦第 3 項，Verified]。
- 兩種收款模式：商家模式（公司向旅客收款、再付給飯店）與代理模式（旅客直接付給飯店、公司收佣金）；Booking.com 持續由代理轉為商家模式 [本專案：README 營收一節，Verified／Assumed]。
- 獲客：行銷費用占總預訂額 Q3'26 4.75%（上年 4.71%），10-Q 寫明 SEO（搜尋引擎自然流量）下降、聯盟行銷成長較快；直接通路約五成五 [本專案：README 命題 1，Verified／Interested-party]。
- AI：Google AI Mode 2026-08 起在美國提供對話內訂房，Booking.com、Priceline 是夥伴之一；公司也與 OpenAI 做付費轉介；AI 轉介的間夜「遠低於」Booking.com 間夜的 1% [本專案：README 命題 1，Interested-party]。

## 主要產品與營收占比
FY2025 合併營收 26,917 百萬美元 [本專案：software_ai/booking/segments.json，Verified]。公司只有一個報告部門，按收款模式揭露三類營收。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| 商家營收 | 公司向旅客收款的訂房 | 66.0%（17,755 百萬美元） | FY2025 | [本專案：segments.json；占比＝17,755÷26,917，換算] |
| 代理營收 | 旅客直接付給飯店、公司收佣金 | 29.6%（7,968 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| 廣告及其他 | 廣告與其他收入 | 4.4%（1,194 百萬美元） | FY2025 | [本專案：segments.json；換算] |

- 近四季營收 28,126 百萬美元（2025 第四季至 2026 第三季；第三季含 FTC 案一次性營收減項 −900）[本專案：data/relmult_hist/peer_ps.d/20261218/booking.csv，Derived（四季合計）]。
- 每間夜總預訂額（總預訂額 ÷ 間夜，含機票、租車）FY2025 約 150.7 美元；公司不揭露平均房價金額 [本專案：README 命題 2，Derived]。

## 市場定位與產業位置
- 本圖歸在電商、旅遊與本地服務平台次產業（ECM），重要性 2、市場位置 1，AI 方向「分歧」[本專案：software_ai/map/build_position.py BKNG 列，判斷]。
- 個股模型在本圖（software_ai/booking），掛在本列 [本專案：software_ai/map/extract_models.py]。
- 本專案把它當作「被 AI 代理侵蝕」的代表命題：比價權與通路費若被代理拿走，最先反映在行銷費用占總預訂額與抽成率 [本專案：README 命題 1，判斷]。
- 現行 P/S 4.05 倍（基本流通股口徑），為同業中位 2.74 倍的 1.48 倍 [本專案：data/relmult_hist/out/peer_ps_20261225_booking.json，Derived]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 管理層名單 | 本專案未查 | — | — |

- 經營風格：本專案尚未研究。
- 資本配置：季配股利（2026 第四季每股 0.42 美元）；2026 前三季買回 9,900 百萬美元、剩餘授權 12,400 百萬美元，模型不預測買回；有息債務 20,061 百萬美元，多為歐元債 [本專案：README 折現率與股權橋，Verified]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Expedia（EXPE） | 線上旅行社與 B2B；Google AI Mode 夥伴 | P/S 1.73 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_booking.json] |
| Airbnb（ABNB） | 另類住宿，Booking.com 另類住宿的主要對手 | P/S 7.78 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_booking.json] |
| Trip.com（TCOM） | 亞洲線上旅行社 | P/S 2.74 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_booking.json] |

- 同業取同樣靠訂房抽成的平台，因為 Booking 營收九成以上是住宿訂房抽成 [本專案：README 同業節，判斷]。
- 只有 3 家同業，中位數實際由 Trip.com 一家決定；MakeMyTrip、TripAdvisor、trivago、Despegar 不在共用收盤檔，未列入 [本專案：README 同業節]。
- 直訂連鎖（Marriott、Hilton、IHG）也是 Google AI Mode 的訂房夥伴，AI 代理可能讓直訂與 OTA 站在同一個入口競爭 [本專案：README 命題 1，Interested-party（Skift）]。

## 主要客戶
- 財報揭露的客戶集中度：本專案未查；旅客與住宿供應商分散 [本專案：README 未找到]。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| 具名客戶 | 本專案未查 | — | — |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1–10 | 本專案未查 | — | — |

- 口徑：本專案未查；10-Q 封面流通股 743.7 百萬股（2026-10-26）[本專案：README 股權橋，Verified]。

## 近期重大事件
- 2026-11-13｜期後發行新債，現金與債務同增 [本專案：README 股權橋，Verified]
- 2026-11-03｜第三季財報；第三季營收含 FTC 案一次性減項 −900 百萬美元；第四季指引間夜、總預訂額、營收年增中點 2%、3%、1%，反映 10 月起中東衝突與機票上漲 [本專案：README 營收一節，Verified／Interested-party]
- 2026-08｜Google AI Mode 在美國提供對話內訂房，Booking.com、Priceline、Expedia、Trip.com 與直訂連鎖同為夥伴 [本專案：README 命題 1，Interested-party（Skift）]
- 2026-04-02｜股票 1 拆 25 [本專案：README，Verified]

## 需要觀察的事項
- 行銷費用占總預訂額｜AI 代理若拿走比價權，獲客成本會先上升；模型 FY2032 假設 4.6%，是營運面最承重的輸入 [本專案：README 結果、承重輸入]｜各季財報
- 間夜年增與抽成率｜模型情境 B FY2027 間夜 +5%、整體抽成率 FY2032 降到 13.14% [本專案：README 命題 2]｜2027-02 第四季財報
- AI 代理成交的間夜占比與通路費率｜模型三個 AI 代理量都是假設 [本專案：README 未找到]｜公司或模型商揭露時
- 直接通路比例｜公司說法由「年增」改為「與上年相近」[本專案：README 命題 1，Interested-party]｜各季法說

## 來源
1. 本專案：`software_ai/booking/data/facts_booking.csv`；`software_ai/booking/README.md`；`software_ai/booking/segments.json`；`software_ai/data/relmult_hist/companies.d/booking.json`；`software_ai/data/relmult_hist/peer_ps.d/20261218/booking.csv`；`software_ai/map/build_position.py`
