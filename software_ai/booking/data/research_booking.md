# Booking Holdings（BKNG）研究包（v0.1，2026-12-21）

本檔記錄建模前蒐集的資料、出處與「未找到」項目。逐筆數字在 `facts_booking.csv`（事實總帳，由 `facts_booking.py` 產生）；本檔只寫來源與判讀。公開 repo，不含私人情境。

## 1. 官方資料（Verified；SEC EDGAR，CIK 1075531）
| 文件 | 用途 | 網址 |
|---|---|---|
| Q3'26 新聞稿（8-K 附件 99.1，2026-11-03） | Q3'26 損益、營收三類、間夜、總預訂額、FTC 減項、資產負債表、Q4 指引、股利宣告 | https://www.sec.gov/Archives/edgar/data/1075531/000107553126000044/q3-26bkngearningsrelease.htm |
| Q2'26、Q1'26 新聞稿 | 各季損益與營運統計 | https://www.sec.gov/Archives/edgar/data/1075531/000107553126000036/q2-26bkngearningsrelease.htm 、https://www.sec.gov/Archives/edgar/data/1075531/000107553126000024/q1-26bkngearningsrelease.htm |
| Q4'25、Q3'25、Q2'25、Q1'25、Q4'24 新聞稿 | 各季損益；FY2023–FY2025 年度欄 | 網址見 `facts_booking.csv` 出處欄 |
| 10-Q（2026-09-30） | 股數（發行、庫藏、封面）、RSU、PSU、長期投資、FTC 與西班牙 CNMC 應計負債（附註 13）、行銷費用與 SEO 說明、商家與代理總預訂額 | https://www.sec.gov/Archives/edgar/data/1075531/000107553126000045/bkng-20260930.htm |
| 10-Q（2026-06-30、2026-03-31、2025-09-30） | 各季間夜與總預訂額（前九個月口徑推 Q4） | 見 `facts_booking.py` SRC |
| 10-K（FY2025、FY2024） | 年度科目、營收分類（附註）、選擇權、單一報告部門、FY2023 間夜與總預訂額 | https://www.sec.gov/Archives/edgar/data/1075531/000107553126000009/bkng-20251231.htm |
| SEC XBRL companyfacts | 季度與年度數字交叉核對、每股股利 | https://data.sec.gov/api/xbrl/companyfacts/CIK0001075531.json |

對帳：每季營收＝商家＋代理＋廣告及其他（＋Q3'26 FTC 減項 −900；8 季差 0）；營收 − 營業費用 − 營業利益＝0（FY2023–FY2025）；FY2025 營收＝Q 頁四季加總；稅前 − 所得稅 − 淨利＝0。Q4 各季的間夜與總預訂額＝全年 − 前九個月（Derived）。

拆股：2026-04-02 一拆二十五。所有股數、每股股利、每股價值、選擇權履約價都以拆股後表示；拆股前的 10-K 數字（選擇權 5,158 股、履約價 1,411 美元）已換算。

## 2. 公司說法與指引（Interested-party）
- Q4 2026 指引（Q3 新聞稿）：間夜年增 1%–3%、總預訂額 2%–4%、調整後營收 0%–2%（匯率約 −2 個百分點）；反映 10 月起中東衝突的直接與間接影響、機票上漲。模型以三個調整係數（h_q4rn、h_q4、h_q4rv）讓 Q4'26E 對齊三個中點。
- 直接通路：近四季間夜經直接通路的比例「五成五左右」；2025 年各季說法為「且年增」，2026 年起改為「與上年相近」。
- AI（Q3'26 法說，PhocusWire 整理）：大型語言模型轉介的間夜「遠低於」Booking.com 間夜的 1%，近幾週加速；與 OpenAI 有付費轉介；Priceline、Agoda AI 助理使用者轉換率約兩倍；執行長稱消費端代理普及在歐洲等地可能比預期慢。
- 一次性：FTC 案（Q3'26）營收減項 900＋一般及行政 100，合計 1,000 已列應計負債、尚未付現；西班牙 CNMC 罰款 469 列其他長期負債、上訴中。

## 3. 媒體與第三方（Interested-party）
- Google AI Mode 對話內訂房（Skift 2026-08-27）：美國上線，夥伴含 Booking.com、Priceline、Expedia、Trip.com 與 Marriott、Hilton、IHG 等連鎖；飯店或 OTA 為交易方（merchant of record），Google 收費條件未揭露。https://skift.com/2026/08/27/googles-agentic-hotel-booking-tool-comes-to-ai-mode/
- Q3'26 法說整理（PhocusWire）：https://www.phocuswire.com/news/finance/booking-holdings-q3-2026-earnings

## 4. 市場資料
- 現價：BKNG 2026-12-18 收盤 153.22 美元（`markets/invest_map/data/closes_extra_20261221_b2.csv`，Yahoo Finance；拆股後）。
- rf：美國 10 年期 4.98%（2026-12-18，美國財政部數據，經 Advisor Perspectives 轉載）；共用檔 `market_params_20261218.json` 的 US 值取值日 2026-12-02、已逾期，本模型不用。
- β：StockAnalysis 5 年 1.14（頁面快照 2026-12-12）、Yahoo Finance 5 年月報酬 1.13（頁面快照 2026-10-20）；各自 Blume 調整後平均 1.09。
- 共識（StockAnalysis，Interested-party，頁面價格日 2026-11-13）：目標價平均 215.53（36 位分析師；中位 213、低 150、高 267）；FY2026 營收 28.50B（未註明是否含 FTC 減項）、FY2027 31.50B（+10.56%）、FY2027 EPS 12.23（非 GAAP）。
- 同業前瞻營收年增（FY2027E，StockAnalysis forecast 頁）：Expedia 7.01%、Airbnb 11.57%、Trip.com 9.05%（人民幣）。
- 歷史 P/S：StockAnalysis ratios 頁（季度，2021-12 至 2026-09，20 季；Current 欄不收），存 `software_ai/data/relmult_hist/raw/BKNG.txt`、`EXPE.txt`、`ABNB.txt`（新增；TCOM 沿用既有檔）。

## 5. 同業（看結果前定好）
Expedia（EXPE，線上旅行社、B2B；Google AI Mode 夥伴）、Airbnb（ABNB，另類住宿，Booking.com 另類住宿的主要對手）、Trip.com（TCOM，亞洲線上旅行社）。理由：Booking 的營收九成以上來自住宿訂房的抽成，最直接的比較是同樣靠訂房抽成的平台。MakeMyTrip、TripAdvisor、trivago、Despegar 不在本批收盤檔（缺）。

## 6. 未找到（試過的來源）
- AI 代理成交的間夜數與總預訂額占比：公司新聞稿、10-Q、法說整理（PhocusWire）、Skift；公司只說「遠低於 1%」。
- Google、OpenAI 向 OTA 收取的代理通路費率或分潤：Skift、PhocusWire、公司 IR；皆未揭露。
- 平均每日房價（ADR）金額：10-Q 只揭露年增百分比；以「每間夜總預訂額」代替。
- 直接通路比例的精確數字：新聞稿只有「五成五左右」。
- 分品牌（Booking.com、Priceline、Agoda、KAYAK、OpenTable）營收：10-K 只有單一部門與三類營收。
- 財報後 FY2028 共識：StockAnalysis 免費頁只到 FY2027。
- 第二個股價來源：本批收盤檔只有 Yahoo Finance 一個來源；StockAnalysis 報價頁的收盤未另取。
