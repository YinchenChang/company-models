# Shopify（SHOP）研究包（v0.1，2026-12-21）

本檔記錄建模前蒐集的資料、出處與「未找到」項目。逐筆數字在 `facts_shopify.csv`（事實總帳，由 `facts_shopify.py` 產生）；本檔只寫來源與判讀。公開 repo，不含私人情境。

## 1. 官方資料（Verified；SEC EDGAR，CIK 1594805）
| 文件 | 用途 | 網址 |
|---|---|---|
| Q3'26 新聞稿（8-K 附件 99.1，2026-11-03） | Q3'26 損益、分部營收與成本、GMV、MRR、Payments 滲透率、自由現金流、Q4 指引 | https://www.sec.gov/Archives/edgar/data/1594805/000159480526000067/exhibit991pressreleaseq320.htm |
| Q2'26、Q1'26 新聞稿 | 各季損益與 KPI | https://www.sec.gov/Archives/edgar/data/1594805/000159480526000046/exhibit991pressreleaseq220.htm 、https://www.sec.gov/Archives/edgar/data/1594805/000159480526000018/exhibit991pressreleaseq120.htm |
| Q4'25、Q3'25、Q2'25、Q1'25、Q4'24 新聞稿 | 各季損益與 KPI；FY2023–FY2025 年度欄 | 網址見 `facts_shopify.csv` 出處欄 |
| 10-Q（2026-09-30） | 股數（Class A、Class B、封面）、選擇權與 RSU、股權投資明細、放款與商家預支款、Payments GMV | https://www.sec.gov/Archives/edgar/data/1594805/000159480526000068/shop-20260930.htm |
| 10-K（FY2025） | 年度科目、營收分類、可轉債清償 | https://www.sec.gov/Archives/edgar/data/1594805/000159480526000007/shop-20251231.htm |
| SEC XBRL companyfacts | 季度與年度數字交叉核對 | https://data.sec.gov/api/xbrl/companyfacts/CIK0001594805.json |

對帳：每季營收＝訂閱＋商家（8 季差 0）；營收 − 營收成本 − 營業費用 − 營業利益＝0（FY2023–FY2025）；FY2025 營收＝Q 頁四季加總。FY2023 營業費用含出售物流事業的減損與重組 1,340（Hist 頁 y_ox）。

## 2. 公司說法與指引（Interested-party）
- Q4 2026 指引：營收年增「低三十幾 %」（模型取 32%）、毛利年增「高二十幾 %」（取 28%）、營業費用占營收 29%–30%、股份薪酬 155、自由現金流利益率與 Q4 2025（19.5%）相當。
- AI：Q3'26 來自 AI 搜尋的訂單為一年前 3.3 倍、AI 流量 2.6 倍；財務長稱代理通路的商家經濟條件與一般通路「完全相同」，未揭露分潤；首度見到使用者透過私人 AI 代理委託購買。
- 代理式購物合作：Google Universal Commerce Protocol（2026-01，Shopify 共同主導）、Gemini／AI Mode 原生結帳（2026-09）、Microsoft Copilot 結帳（2026-01）；OpenAI 2026-03 終止 ChatGPT Instant Checkout、改導回商家結帳（媒體轉述）。
- 會計：2026-04 起商家預支款（Shopify Capital）的現金流由營業活動改列投資活動，公司自由現金流不再扣放款增量。

## 3. 市場資料
- 現價：SHOP 2026-12-18 收盤 165.71 美元（`markets/invest_map/data/closes_extra_20261221_b2.csv`，Yahoo Finance）。
- β：StockAnalysis 5 年 2.68（2026-12-20）、Yahoo Finance 5 年月報酬 2.62（頁面快照 2026-10-19）。
- 共識（StockAnalysis，Interested-party）：目標價平均 177.29（55 位分析師，中位 180、低 120、高 220；頁面價格日 2026-11-13）；FY2026 營收 15.31B、FY2027 19.36B（+26.4%）、FY2027 EPS 2.46（非 GAAP）。
- 同業前瞻營收年增（FY2027E）：Amazon 15.8%、MercadoLibre 28.5%、Sea 22.4%、PayPal 4.0%、Block 11.2%（StockAnalysis forecast 頁）。
- 歷史 P/S：StockAnalysis ratios 頁（季度，2021-12 至 2026-09），存 `software_ai/data/relmult_hist/raw/SHOP.txt`。

## 4. 未找到
- 代理式購物（AI 代理）成交 GMV 金額與占比（公司只揭露倍數成長）。
- 代理業者（模型商）對 Shopify 商家的分潤或費率。
- Shopify Payments 營收金額（只揭露滲透率與經 Payments 的 GMV）。
- 各季活躍商家數。
- Sidekick 等內嵌 AI 推論成本金額。
- Q4 2024、Q4 2025 稀釋加權股數（XBRL 年度減九個月不可用）。
- 財報後 FY2028 共識（付費頁）。
- 第二個股價來源。
