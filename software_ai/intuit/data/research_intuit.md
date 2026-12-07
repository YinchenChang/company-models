# Intuit 研究包（ERP 次產業複製 SAP 樣板：中小企業記錄系統 × 消費者報稅 × Credit Karma 轉介）

擷取日 2026-12-07。會計年度為 7 月制（FY2026＝2025-08-01～2026-07-31）。最新已公布季＝Q1 FY2027（2026-08-01～2026-10-31，2026-11-19 公布）；Q2 FY2027 預計 2027-02 下旬公布。報表準則 US GAAP，幣別 USD；金額單位 US$ M，除非註明。
標記：Verified／Interested-party／Analogy／Assumed／Derived；逐列紀錄見 `facts_intuit.csv`（欄位：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
取得方式：SEC 原文（10-K、10-Q、8-K 與新聞稿）以 curl 直接讀 `www.sec.gov/Archives/` 原檔並逐表核對（Verified）；公司 IR 的 Fact Sheet（PDF）、StockAnalysis 與 Yahoo Finance 頁面經 WebFetch 摘要模型轉錄，未逐字人工核對，標記為 Interested-party 或 Derived 並寫明。搜尋只用來找網址。

## (1) 公司一句話
Intuit Inc.（Nasdaq：INTU）提供三類產品：中小企業的記錄系統與周邊服務（QuickBooks 線上與桌面、薪資與支付、Mailchimp）、消費者與小型事務所的報稅（TurboTax、ProTax），以及 Credit Karma 的金融產品轉介市集（個人貸款、信用卡、保險）。FY2026 營收 21,448（+13.9%），GAAP 營業利益 5,884（27.4%），淨利 4,566。營收季節性強：TurboTax 與 ProTax 集中在 FY 第 3 季（2–4 月；FY2026 Q3 營收 8,558，占全年 40%）。Q1 FY2027 營收 4,354（+12.1%），GAAP 營業利益 868。

## (2) 官方報告分部與固定揭露營收線
- **官方營運分部：** Q1 FY2027 10-Q（附註 12）為三個：Global Business Solutions（GBS，不含 Mailchimp）、Consumer、Mailchimp（自 2026-08-01 起獨立；Q1 FY2026 比較欄已重編）。FY2026 10-K（附註 14）仍為兩個：GBS（含 Mailchimp，FY2026 12,864）與 Consumer（8,584）。
- **與工作單的差異：** 工作單把「Global Business Solutions、Consumer、Credit Karma、ProTax」並列為報告分部；申報文件裡 TurboTax、Credit Karma、ProTax 是 Consumer 分部內的營收線（10-K 附註 14 營收分類），不是分部；Mailchimp 才是第三個分部。本模型依申報文件。
- **營收線（附註 14／12）：** GBS：QuickBooks Online Accounting、Online Services、QuickBooks Desktop Accounting、Desktop Services and Supplies；Consumer：TurboTax、Credit Karma、ProTax。FY2026 以前 Online Services 含 Mailchimp；FY2025、FY2026 的 Mailchimp 分列取自公司 Fact Sheet（Interested-party 文件），其與 10-K 合計一致。
- 分部利潤：公司於附註揭露分部營業利益（FY2026：GBS 含 MC 9,887、Consumer 6,308；重編 GBS 不含 MC 8,928、Mailchimp 604；Q1 FY2027：GBS 2,353、Consumer 628、Mailchimp 202，利潤率 65%），本模型不預測分部利潤。

## (3) 分部與營收線（US$ M）
| 項目 | FY2024 | FY2025 | FY2026 | Q1 FY2026 | Q1 FY2027 | 標記 |
|---|---|---|---|---|---|---|
| 合併營收 | 16,285 | 18,831 | 21,448 | 3,885 | 4,354 | Verified（10-K p.55；10-Q p.3） |
| QuickBooks Online Accounting | 3,379 | 4,120 | 5,051 | 1,206 | 1,434 | Verified |
| Online Services（含 Mailchimp；舊口徑） | 3,513 | 4,182 | 4,867 | 1,145 | 1,312（999＋313，Derived） | Verified |
| Online Services（不含 Mailchimp） | 未找到 | 2,895 | 3,595 | 828 | 999 | FY2025／26：Interested-party（Fact Sheet）；Q1：Verified |
| Mailchimp | 未找到 | 1,287 | 1,272 | 317 | 313 | FY2025／26：Interested-party；Q1：Verified |
| QuickBooks Desktop Accounting | 1,575 | 1,672 | 1,801 | 356 | 364 | Verified |
| Desktop Services and Supplies | 1,066 | 1,103 | 1,145 | 284 | 286 | Verified |
| GBS（舊口徑，含 Mailchimp） | 9,533 | 11,077 | 12,864 | 2,991 | 3,396 | Verified |
| GBS（不含 Mailchimp） | 未找到 | 9,790 | 11,592 | 2,674 | 3,083 | 同上 |
| TurboTax | 4,508 | 4,933 | 5,296 | 198 | 199 | Verified |
| Credit Karma | 1,645 | 2,200 | 2,641 | 651 | 708 | Verified |
| ProTax | 599 | 621 | 647 | 45 | 51 | Verified |
| Consumer | 6,752 | 7,754 | 8,584 | 894 | 958 | Verified |

FY2026 各季（Fact Sheet；各線合計與 SEC 年度數一致）：

| 營收線 | Q1 | Q2 | Q3 | Q4 |
|---|---|---|---|---|
| QuickBooks Online | 1,206 | 1,248 | 1,278 | 1,319 |
| Online Services（不含 MC） | 828 | 899 | 904 | 964 |
| Desktop Accounting | 356 | 408 | 507 | 530 |
| Desktop Services and Supplies | 284 | 289 | 281 | 291 |
| TurboTax | 198 | 581 | 4,364 | 153 |
| Credit Karma | 651 | 616 | 631 | 743 |
| ProTax | 45 | 290 | 278 | 34 |
| Mailchimp | 317 | 320 | 315 | 320 |
| 合併營收 | 3,885 | 4,651 | 8,558 | 4,354 |

成本與利潤（US$ M，10-K／10-Q 損益表）：

| 項目 | FY2024 | FY2025 | FY2026 | Q1 FY2026 | Q1 FY2027 |
|---|---|---|---|---|---|
| Cost of service | 3,250 | 3,624 | 4,016 | 824 | 992 |
| Cost of product and other | 69 | 68 | 63 | 15 | 14 |
| 取得技術攤銷 | 146 | 156 | 174 | 44 | 44 |
| S&M | 4,312 | 5,035 | 5,534 | 1,082 | 1,134 |
| R&D | 2,754 | 2,928 | 3,376 | 843 | 788 |
| G&A | 1,418 | 1,601 | 1,623 | 422 | 382 |
| 其他取得無形資產攤銷 | 483 | 481 | 485 | 121 | 121 |
| 重組 | 223 | 15 | 293 | 0 | 11 |
| 營業利益 | 3,630 | 4,923 | 5,884 | 534 | 868 |
| 稅後淨利 | 2,963 | 3,869 | 4,566 | 446 | 695 |
| 稀釋 EPS（US$） | 10.43 | 13.67 | 16.46 | 1.59 | 2.59 |

## (4) 本原型關鍵營運指標歷史
- **TurboTax：** 美國聯邦申報件數 39.0M（FY2026）對 39.9M（FY2025），−2%（桌面 4.1M、線上 34.9M）；TurboTax Live（專家協助）占 TurboTax 營收 53%，營收年增 37%（Interested-party，新聞稿）。TurboTax 營收 FY2026 +7.4%，成長來自 Live 組合與價格而非件數。
- **QuickBooks／Online Ecosystem：** Online Ecosystem 付費客戶 +3%、每客戶平均營收（ARPC）+15%（FY2026，10-K p.41；公司自揭 KPI）。QuickBooks Online 年增 FY2025 21.9%、FY2026 22.6%、Q1 FY2027 18.9%（Derived）。
- **Credit Karma：** FY2026 營收 +20.0%（個人貸款 +235、信用卡 +101、保險 +85）；Q1 FY2027 +8.8%（個人貸款 +52、保險 +21、信用卡 −16；10-Q 稱受較高利率與消費者行為轉變影響）。公司 FY2027 指引自 +11–13% 下修為 +3–7%（2026-11-19；Interested-party）。
- **員工：** 約 18,600 人（2026-07-31；10-K Item 1）。2026 年 5 月重組計畫總成本 315、已認列 304（Q1 FY2027 附註 13）；Q1 FY2027 營業費用年減 1.8%。
- **資本回報：** FY2026 回購 5.4B（現金流量表）、Q1 FY2027 回購 1.47B；授權餘額 6.4B；季股利 1.38（+15%）。

## (5) AI 相關揭露
- **未揭露：** 10-K、10-Q、新聞稿與 Fact Sheet 皆未揭露 AI 營收、代理任務數、每任務價格或每任務 token（未找到）。公司以產品名描述（Intuit Assist、Intuit Intelligence、AI agents 與「AI-enabled human experts」提供 done-for-you 體驗）。故代理取用費增量（`ag27`）、每任務單價（`p0`，Analogy）、任務量成長與每任務 token 皆為 Assumed／Analogy。
- **風險文字（10-K Item 1A；Verified）：** 通用型 AI 供應商可能降低進入障礙；第三方可能以降低客戶對本公司產品需求的方式部署 AI。無量化。
- **推論成本：** 只讀 Tokenomics v22.5 快照（Luna／Terra／Sol 價格與任務 token 向量），不自行估 token 價格；Q1 FY2027 Cost of service 占營收 22.8%（去年同期 21.2%，+1.6 點），10-Q 稱與雲端及 AI 相關成本增加有關（公司自揭）。

## (6) 毛利率、營業利益率、員工數、股票薪酬
- 毛利率（不含取得無形資產攤銷）：FY2024 79.6%、FY2025 80.4%、FY2026 81.0%（Derived）；含技術攤銷後 GAAP 毛利率 FY2026 80.2%。
- GAAP 營業利益率：FY2024 22.3%、FY2025 26.1%、FY2026 27.4%、Q1 FY2027 19.9%（Q1 為淡季）。營業費用成長對營收成長的彈性：FY2025 0.81、FY2026 0.73（Derived；FY2024 的 FY2023 營收未取得，未算）。
- **股票薪酬（現金流量表加回）：** FY2024 1,940（11.9%）、FY2025 1,968（10.5%）、FY2026 2,056（9.6%）、Q1 FY2027 495（11.4%）（Derived）。公司自 2026-08-01 起 non-GAAP 不再排除股票薪酬（以前年度已重編）。G13（15% 門檻）不適用，見 README 與 Val 頁。
- 有效稅率：FY2026 24.1%；Q1 FY2027 28%（含離散項目，排除後約 24%）。

## (7) 市場共識（Interested-party；只作對照，不作基準）
- 公司 FY2027 指引（2026-11-19）：營收 23,081–23,365（+8–9%）；GBS 13,068–13,158；TurboTax 5,377–5,453；Credit Karma 2,721–2,826；ProTax 659–662；Consumer 8,757–8,941；Mailchimp 1,256–1,266；GAAP 營業利益 7,408–7,490；GAAP EPS 20.12–20.36；股票薪酬約 2,020；資本支出約 255；稀釋股數約 264。Q2 FY2027：營收 4,931–4,954；GAAP 營業利益 971–988。
- 賣方（S&P Global，StockAnalysis 預測頁，更新 2026-11-11，早於 Q1 財報）：平均目標價 407.89（34 位；中位 400、高 732、低 290）；FY2027 營收平均 23.4B、non-GAAP EPS 23.80。FY2028 以後共識為付費牆內容（未找到）。
- 市場：現價 276.65（2026-12-04 收盤，讀 `px/closes_20261204.csv`）；52 週變動約 −57%（高 689.17、低 252.84）；Beta 0.98（StockAnalysis，2026-12-06）、1.01（Yahoo，快取 2026-10-21）。

## (8) 爭議（多方、空方各 3 點）
多方：
1. 中小企業記錄系統（QuickBooks Online 年增近 19–23%）仍在高速成長，Online Ecosystem 的 ARPC +15%；Intuit Assist 以帳務資料為來源，代理可能加深而非繞過記錄系統。
2. 2026 年 5 月重組後營業費用下降，Q1 FY2027 營業利益年增 62%（868 對 534），FY2027 GAAP 營業利益指引 +26–27%；回購與股利持續（FY2026 回購 5.4B）。
3. 股價較 52 週高點低約 57%，P/S 3.33 倍低於同業中位 4.65 倍；歷史上相對同業為溢價（rel_mult 約 1.13）。
空方：
1. 通用模型直接完成報稅，使自助型 TurboTax 的價格與件數受壓（FY2026 美國聯邦件數 −2%、公司自陳 AI 降低進入障礙）；TurboTax 營收成長已仰賴 Live 組合與價格。
2. Credit Karma 的轉介營收受利率與消費者信用周期影響（Q1 FY2027 信用卡 −16、FY2027 指引下修），且代理可能繞過比價平台。
3. Cost of service 率上升（Q1 FY2027 +1.6 點）顯示 AI 推論與雲端成本在吃毛利；股東集體訴訟與衍生訴訟（2026 年 7–8 月）、安大略省集體訴訟已認證並上訴，結果未估計。

## (9) 未找到清單（沒找到與分不出來分開寫）
未找到（查過下列文件仍無；網址為 SEC 原檔路徑，檔名見 `facts_intuit.csv` 出處欄）：
- AI 營收、代理任務數、每任務價格與每任務 token：10-K FY2026、10-Q Q1 FY2027、Q1 FY2027 新聞稿與 Fact Sheet 皆未列。
- FY2024 的 Mailchimp 與 Online Services（不含 Mailchimp）分列：FY2024 10-K 與 FY2025 10-K 未分列（本批未讀 FY2024／FY2025 10-K 原文，只讀 FY2026 10-K 與三份 FY2026 10-Q；FY2025 分列取自 Fact Sheet）。
- FY2023 營收：未取得，故 FY2024 的年增率與費用彈性未算。
- FY2028 以後賣方共識：付費牆（stockanalysis.com 預測頁）。
- 績效型（市場條件）RSU 與服務型的分列：10-Q 附註 10 未分列；Sens 以低端 11.0M 處理。
- 長期投資 371 的構成（權益 vs 債權）、優先票據的信用評等與有效利率（未取得）。
- TurboTax 與 Credit Karma 各自受通用模型影響的比例：公司未揭露；皆為 Assumed。
- FY2032、FY2033 逐年取得無形資產攤銷：10-Q 只列「FY2032 以後合計 1,708」。
未查（未讀）：
- FY2025 與 FY2024 10-K 原文、Q2／Q3 FY2026 10-Q 的細項（只用於交叉核對 FY26 單季合計）；Credit Karma 月活躍會員數（10-K 無此 KPI，Fact Sheet 未列）；公司 Q1 FY2027 財報電話會議逐字稿（本批未取得；管理層對 AI 代理與定價的說法未讀）。
- 官方 IR 文件網址：https://investors.intuit.com （Fact Sheet 經 WebFetch 讀取；curl 被代理擋，403）。
