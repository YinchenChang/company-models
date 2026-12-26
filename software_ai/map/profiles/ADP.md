---
ticker: ADP
name: ADP
name_full: Automatic Data Processing, Inc.
listing: Nasdaq｜ADP
hq: 本專案未查
founded: 本專案未查
employees: 本專案未查
fiscal_year_end: 6 月底（FY2027＝2026-07-01 至 2027-06-30）
asof: 2026-12-26
---

## 一句話定位
美國最大的薪酬外包商：替雇主處理薪資、扣繳稅務、人資與勞動法遵，多數服務按受薪人數（每名員工每月）收費，另賺客戶薪資資金在付出前的利息；AI 方向「分歧」：薪資與稅務是受法規約束的必要流程，AI 不易取代處理本身，但若 AI 減少白領人數，按人數計價的基礎會成長變慢 [本專案：software_ai/adp/README.md 命題 1]。

## 公司在做什麼
- 雇主服務（Employer Services）：薪資處理、扣繳稅務、人資、福利、時間與出勤、退休計畫等，客戶從小企業到跨國企業 [本專案：README 命題 1；data/facts_adp.csv 分部營收，Verified]。
- PEO 服務（共同雇用）：ADP 成為客戶員工的共同雇主，代辦薪資、福利與保險；營收以總額認列，含零毛利的福利代收付 [本專案：README 同業節；facts_adp.csv，Verified]。
- 客戶資金利息：薪資與稅款付出前，ADP 代管的客戶資金（FY2026 平均餘額 404 億美元）投資債券賺取利息 [本專案：facts_adp.csv，Interested-party（公司 KPI）]。
- 規模：約 110 萬家客戶、約 4,200 萬名受薪者（FY2026）[本專案：README 整合待辦第 3 項，Verified（10-K FY2026）]。
- AI：ADP Assist 與代理等 AI 加購已推出，營收未揭露 [本專案：README 命題 1；未找到清單]。

## 主要產品與營收占比
FY2026 營收 21,947.4 百萬美元 [本專案：facts_adp.csv，Verified]。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| 雇主服務核心 | 薪資、稅務、人資等服務費（不含客戶資金利息與 PEO） | 61.4%（13,476.8 百萬美元） | FY2026 | [本專案：facts_adp.csv；占比＝13,476.8÷21,947.4，換算] |
| PEO（含福利代收付） | 共同雇用；其中零毛利福利代收付 4,607.3 | 32.4%（7,115.8 百萬美元） | FY2026 | [本專案：facts_adp.csv；換算] |
| 客戶資金利息 | 代管薪資資金的利息收入 | 6.2%（1,354.8 百萬美元） | FY2026 | [本專案：facts_adp.csv；換算] |
| 合計 | US GAAP 合併 | 100%（21,947.4 百萬美元） | FY2026 | [本專案：facts_adp.csv] |

- 官方兩個應報導分部：雇主服務 14,831.4、PEO 服務 7,128.1 百萬美元（FY2026；分部營收含客戶資金利息分配）[本專案：facts_adp.csv，Verified]。
- 調整後 EBIT 5,874.6 百萬美元（FY2026，利益率約 26.8%），公司口徑不排除股票薪酬 [本專案：facts_adp.csv，Interested-party；利益率換算]。
- 客戶資金利息約占調整後 EBIT 四分之一；平均收益率 FY2024 2.9% → FY2026 3.4% → Q1 FY2027 3.6% [本專案：README 命題 1；facts_adp.csv，Interested-party]。

## 市場定位與產業位置
- 本圖歸在人資、薪酬與招聘平台次產業（HCM），重要性 1、市場位置 1，AI 方向「分歧」[本專案：software_ai/map/build_position.py ADP 列，判斷]。
- 個股模型在本圖（software_ai/adp），掛在本列 [本專案：software_ai/map/extract_models.py]。
- 美國每客戶受薪人數（pays per control）年增 FY2024 2% → FY2025、FY2026 1%，Q1 FY2027 2%；這是 AI 減少白領人數時最直接受影響的 KPI [本專案：facts_adp.csv，Interested-party]。
- PEO 平均共同雇用員工（WSE）FY2024 72.9 萬 → FY2026 76.2 萬 → Q1 FY2027 77.1 萬 [本專案：facts_adp.csv，Interested-party]。
- 股利連續調升 52 年 [本專案：README 命題 2，Interested-party]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 管理層名單 | 本專案未查 | — | — |

- 經營風格：本專案尚未研究。
- 資本配置：股利支付 FY2026 2,626.3 百萬美元；2026-11-11 每季股利由 1.70 調升 12% 至 1.90 美元 [本專案：facts_adp.csv，Verified]。
- 2026-11-19 宣布收購 ZenBusiness（小企業設立與合規服務），金額未揭露 [本專案：README 命題 1；未找到清單，Verified]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Paychex（PAYX） | 中小企業薪資、人資外包與 PEO；含 Paycor | P/S 6.09 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_adp.json] |
| Paycom（PAYC） | 單一資料庫的薪資與人資 SaaS（中型企業） | P/S 4.96 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_adp.json] |
| Workday（WDAY） | 大型企業人資雲，按員工數訂閱；本圖另列 | P/S 3.81 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_adp.json] |
| Intuit（INTU） | QuickBooks Payroll，與 ADP 中小企業薪資直接競爭；本圖另列 | P/S 3.42 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_adp.json] |

- 同業 P/S 中位 4.39 倍，ADP 5.63 倍（2026-12-24 現價口徑；ADP 營收含 PEO 福利代收付，扣除後倍數更高）[本專案：20261224_ADP個股模型_v0.2.xlsx In!E53、E57；README 同業節，Derived]。
- 同業 P/S 中位由 2022–2025 年約 8–10 倍跌到 2025 年底以來 4.0–5.8 倍，ADP 自身跌幅較小 [本專案：README「相對倍數怎麼讀」，Derived]。
- Paylocity、TriNet、Insperity、Dayforce 不在共用收盤檔，未列為同業 [本專案：README 同業節]。

## 主要客戶
- 財報揭露的客戶集中度：本專案未查到集中度揭露；客戶約 110 萬家，分散 [本專案：README 整合待辦第 3 項]。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| 具名客戶 | 未找到 | 公司不列具名客戶 | [本專案：README 未找到清單] |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1–10 | 本專案未查 | — | — |

- 口徑：本專案未查（下次滾入財報時補代理委託書主要股東表）。

## 近期重大事件
- 2026-11-19｜宣布收購 ZenBusiness（金額未揭露）[本專案：README 命題 1，Verified]
- 2026-11-11｜每季股利調升 12% 至 1.90 美元（2027-01-01 起發放）[本專案：facts_adp.csv，Verified]
- 2026-10-28｜Q1 FY2027 財報：每客戶受薪人數 +2%、平均 WSE 77.1 萬、客戶資金平均收益率 3.6%；FY2027 營收指引約 +6% [本專案：facts_adp.csv；README 結果，Verified／Interested-party]
- 2026-07-29｜FY2026 財報：營收 21,947.4 百萬美元、客戶資金利息 1,354.8 百萬美元 [本專案：facts_adp.csv，Verified]

## 需要觀察的事項
- 每客戶受薪人數｜AI 減少白領人數的最直接量；模型的白領比例與 AI 減少率都沒有直接證據 [本專案：README 命題 1]｜各季財報
- 客戶資金再投資利率｜模型基準已假設降息（情境 B 4.25%，低於現價日 10 年期 4.98%）[本專案：README 承重輸入 3]｜各季財報與利率變化
- PEO 共同雇用員工與福利代收付｜代收付零毛利但年增高於總營收，影響 P/S 口徑 [本專案：README 同業節]｜各季財報
- 相對同業的 P/S 倍數｜現行相對值高於歷史最高，是唯一能翻評等的輸入 [本專案：README 承重輸入 1]｜每週換價
- AI 加購營收與 ZenBusiness 收購金額｜目前皆未揭露 [本專案：README 未找到清單]｜公司揭露時

## 來源
1. 本專案：`software_ai/adp/data/facts_adp.csv`；`software_ai/adp/README.md`；`software_ai/data/relmult_hist/companies.d/adp.json`；`software_ai/data/relmult_hist/peer_ps.d/20261218/adp.csv`；`software_ai/map/build_position.py`
