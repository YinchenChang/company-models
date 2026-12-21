# Netflix（NFLX）研究包（v0.1，2026-12-21）

本檔記錄建模前蒐集的資料、出處與「未找到」項目。逐筆數字在 `facts_netflix.csv`（事實總帳，由 `facts_netflix.py` 產生）；本檔只寫來源與判讀。公開 repo，不含私人情境。

## 1. 官方資料（Verified；SEC EDGAR，CIK 1065280）
| 文件 | 用途 | 網址 |
|---|---|---|
| Q3'26 股東信（8-K 附件 99.1，2026-10-20） | Q3'26 損益、現金流、地區營收（F/X 中性調節表 As Reported 欄）、2026 年與 Q4 指引 | https://www.sec.gov/Archives/edgar/data/1065280/000106528026000290/ex991_q326.htm |
| Q2'26 股東信 | Q2'26 損益；GenAI 用於約 300 部作品；觀看時數 H1'26 +2% | https://www.sec.gov/Archives/edgar/data/1065280/000106528026000211/ex991_q226.htm |
| Q1'26 股東信 | Q1'26 損益；華納兄弟終止費 2,800 列營業外 | https://www.sec.gov/Archives/edgar/data/1065280/000106528026000137/ex991_q126.htm |
| Q4'25 股東信 | Q4'25 與 FY2025；2026 年內容攤銷年增約 10% 指引 | https://www.sec.gov/Archives/edgar/data/1065280/000106528026000033/ex991_q425.htm |
| Q4'24 股東信 | 最後一次逐區揭露的付費會員與 ARM（2023、2024 年底；Q4'24 ARM） | https://www.sec.gov/Archives/edgar/data/1065280/000106528025000033/ex991_q424.htm |
| 10-Q（2026-09-30） | 流通股 4,106,325,903 股（封面）、選擇權與 RSU、債務本金與調整、現金與短期投資、內容負債 | https://www.sec.gov/Archives/edgar/data/1065280/000106528026000291/nflx-20260930.htm |
| 10-K（FY2025） | FY2023–FY2025 年度科目 | https://www.sec.gov/Archives/edgar/data/1065280/000106528026000034/nflx-20251231.htm |
| 8-K（2026-02-27） | 華納兄弟探索合併協議終止、收到終止費 28 億美元 | https://www.sec.gov/Archives/edgar/data/1065280/000119312526082247/d120618d8k.htm |

對帳：每季營收 − 營收成本 − 營業費用 − 營業利益＝0；稅前、淨利恆等式＝0；四地區營收合計＝合併營收（Q1'24–Q3'26 共 11 季，差 0）。Q1'25 UCAN 由網頁表格擷取時欄位錯位，人工依原表改為 4,617.098（四區合計核對為 0）。

## 2. 公司說法與指引（Interested-party）
- 2026 年：營收約 511 億美元（年增約 13%）、營業利益率 31.5%（含裁員費用約 30bp）、自由現金流約 120 億（由約 125 億下修，主因 Q4 不動產交易）、內容現金支出約為攤銷的 1.1 倍、廣告營收約 27 億（由約 30 億下修：部分廣告產品功能推出慢於預期）。
- Q4'26：營收 13,442、營業利益 3,500（營業利益率 26.0%，含裁員約 120bp）。
- 2025 年廣告營收「超過 15 億美元」、2025 年底付費會員「超過 325M」。
- GenAI：約 300 部作品使用 GenAI 製作工作流程（以後期製作為主），收購 InterPositive（GenAI 製片工具）。
- 觀看時數：2025 年 +1.5%、2026 上半年 +2%；之後改為每年第一季公布一次。

## 3. 市場資料
- 現價：2026-12-18 收盤 61.53 美元（`markets/invest_map/data/closes_extra_20261221_b2.csv`，Yahoo Finance，單一來源）。容器內無法直接抓 Yahoo、StockAnalysis，經網頁擷取工具讀 StockAnalysis。
- β：StockAnalysis 5 年 1.59（Blume 調整後 1.395）；第二個 β 來源未找到。
- 共識（StockAnalysis，Interested-party）：目標價平均 83.81（52 位分析師，2026-12-11；中位 81.50、低 57、高 126）；FY2026 營收 51,130、FY2027 營收 56,540、FY2027 EPS 3.76。
- 市場反應（新聞，Interested-party）：Q2'26 財報後盤前跌逾 10%（成長放緩、觀看資料揭露減少、廣告層慢、華納兄弟競購失利），距 2025-06 高點約 −44%；Q3'26 財報後再跌（約三年來最慢成長、廣告指引下修）。
- 同業 P/S（2026-12-18 現價口徑；`software_ai/data/relmult_hist/peer_ps.d/20261218/netflix.csv`）：DIS 2.16、SPOT 5.76、GOOGL 7.37、META 7.55、TTWO 6.13；中位 6.13；本公司 5.08（同表口徑）。
- 歷史 P/S 與市值季度序列（StockAnalysis，2021-12-31～2026-09-30）：新增 `relmult_hist/raw/NFLX.txt`、`DIS.txt`、`SPOT.txt`。

## 4. 同業選擇理由（看結果前定好）
- Disney（DIS）：串流（Disney+、Hulu）＋影視內容，最直接的同業。
- Spotify（SPOT）：訂閱制媒體＋廣告層，商業模式最像（會員 x ARPU ＋ 廣告）。
- Alphabet（GOOGL）：YouTube 是爭奪使用時間與影音廣告的最大對手。
- Meta（META）：短影音（Reels）分走使用時間，是「侵蝕」來源的代表。
- Take-Two（TTWO）：娛樂 IP 與內容支出型公司。
- 缺：華納兄弟探索（WBD）、Paramount Skydance（PSKY）、Roku（ROKU）、Comcast（CMCSA）不在收盤檔，未納入。

## 5. 未找到（不估計；模型以 Assumed 輸入並標明）
1. 2025 年起各地區付費會員數與 ARM（公司停止揭露）。
2. 各地區廣告營收。
3. GenAI 對內容製作成本的節省金額。
4. 觀看時數按來源（自製、授權）的季度數字。
5. Q4 不動產交易的金額與性質。
6. 第二個 β 來源。
7. 財報後 FY2028 共識（付費頁）。
8. 第二個股價來源。
