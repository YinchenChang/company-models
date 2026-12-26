---
ticker: SPGI
name: S&P Global
name_full: S&P Global Inc.（標普全球）
listing: NYSE｜SPGI
hq: 本專案未查
founded: 本專案未查
employees: 本專案未查
fiscal_year_end: 12 月底
asof: 2026-12-26
---

## 一句話定位
信用評等雙寡占之一（另一家為 Moody's）兼 S&P 道瓊指數的擁有者，另有能源與商品資料（Energy）及金融資料終端（Market Intelligence，含 Capital IQ）；AI 方向「分歧」：專有資料可能是授權給模型商的護城河，也可能被通用代理繞過，最受威脅的是 Market Intelligence [本專案：software_ai/spgi/README.md 命題]。

## 公司在做什麼
- Ratings（信用評等）：替企業與政府發行的債券評等，收入隨發債量變動 [本專案：software_ai/spgi/README.md 命題]。
- Indices（S&P Dow Jones Indices）：S&P 500 等指數的授權費，收入隨追蹤指數的資產規模變動；CME 集團持有該分部 27% [本專案：segments.json；data/research_spgi.md 1，Verified]。
- Energy（原 Commodity Insights）：能源與商品價格評估、資料與研究；2026-07 起含自 MI 移入的 451 Research 與 Maritime & Trade [本專案：segments.json，Verified]。
- Market Intelligence（MI）：Capital IQ 終端、研究與資料工具，賣給金融機構與企業；2026-10 公司宣布對 Capital IQ 與相關資料進行策略檢討 [本專案：research_spgi.md 1，Verified]。
- Mobility（汽車資料）已於 2026-07-01 分拆為 Mobility Global，列終止營業，不在模型內 [本專案：README 開頭，Verified]。

## 主要產品與營收占比
FY2025 持續經營合併營收 13,589 百萬美元（2026-07-06 重編口徑，已扣分部間沖銷 −200）[本專案：data/facts_spgi.csv；segments.json，Verified]。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| Ratings | 信用評等 | 34.8%（4,724 百萬美元） | FY2025 | [本專案：segments.json；占比＝4,724÷13,589，換算] |
| Indices | S&P 道瓊指數授權 | 13.6%（1,850 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| Energy | 能源與商品資料（新口徑） | 18.6%（2,525 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| Market Intelligence | Capital IQ 終端與資料（新口徑） | 34.5%（4,690 百萬美元） | FY2025 | [本專案：segments.json；換算] |
| 分部間沖銷 | — | −1.5%（−200 百萬美元） | FY2025 | [本專案：facts_spgi.csv] |

- Ratings 與 Indices 兩個寡占業務近四季占分部調整後營業利益 63% [本專案：software_ai/spgi/README.md 整合待辦地位列，判斷依據]。
- Q3 2026 營收 3,678 百萬美元、調整後營業利益 1,969 百萬美元；2026 年營收成長指引 7.4%–8.4% [本專案：research_spgi.md 1，Verified／Interested-party]。
- 管理層稱 AI 產品對 MI 成長貢獻約 0.5 個百分點、MI ACV 成長約 6.5% [本專案：research_spgi.md 2，Interested-party]。

## 市場定位與產業位置
- 本圖歸在垂直軟體與專業資訊次產業（VRT），重要性 1、市場位置 1，AI 方向「分歧」[本專案：software_ai/map/build_position.py SPGI 列，判斷]。
- 個股模型在本圖（software_ai/spgi），掛在本列 [本專案：software_ai/map/extract_models.py]。
- 本專案模型的承重結構假設：Ratings、Indices 的營收由發行量與資產規模驅動，不受通用代理替代 [本專案：README 決策紀錄 5，Assumed]；MI 與 Energy 則以替代率三情境建模 [本專案：README 結構]。
- 市場仍按資料與基準業務的倍數定價：現價 P/S 約為 6 家同業中位的 1.04 倍，歷史相對倍數讀數 1.02 [本專案：20261224_SPGlobal個股模型_v0.2.xlsx Val!B72、In!E29，Derived；推論]。
- 非控制權益：CME 持有 S&P DJI 27%（可贖回非控制權益 5,348 百萬美元）[本專案：research_spgi.md 1，Verified]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 管理層名單 | 本專案未查 | — | — |

- 經營風格：本專案尚未研究。
- 資本配置：2026 年加速股份買回（7 月付 26 億美元），管理層預期全年買回逾 70 億美元；季配息 0.97 美元 [本專案：research_spgi.md 1、2，Verified／Interested-party]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Moody's（MCO） | 信用評等雙寡占的另一家 | P/S 10.23 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spgi.json] |
| MSCI | 指數與分析 | P/S 13.62 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spgi.json] |
| ICE | 交易所、固定收益資料與指數 | P/S 9.32 倍（總營收口徑，偏低） | [本專案：data/relmult_hist/out/peer_ps_20261225_spgi.json] |
| LSEG | Workspace 終端與資料（與 Capital IQ 直接競爭） | P/S 5.42 倍（英鎊、半年報） | [本專案：data/relmult_hist/out/peer_ps_20261225_spgi.json] |
| FactSet（FDS） | 終端與研究工具（AI 替代最直接的對照） | P/S 4.41 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spgi.json] |
| Verisk（VRSK） | 垂直資料分析 | P/S 8.69 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spgi.json] |

- 同業 P/S 中位 9.00 倍（2026-12-24 現價口徑）[本專案：20261224_SPGlobal個股模型_v0.2.xlsx In!E32，Derived]。
- 通用代理繞過終端與研究工具時，FactSet 與 LSEG 同受壓 [本專案：README 風險表]。
- Morningstar、Nasdaq、CME 不在收盤檔，未列入同業 [本專案：research_spgi.md 4]。

## 主要客戶
- 財報揭露的客戶集中度：未找到。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| 具名客戶 | 未找到 | 公司不列客戶清單；MI 客戶數或席位數亦未揭露 | [本專案：research_spgi.md 4] |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1–10 | 本專案未查 | — | — |

- 口徑：本專案未查（下次滾入財報時補代理委託書主要股東表）。

## 近期重大事件
- 2026-11-16｜發行 20 億美元票據（2031／2034／2036 年到期）[本專案：research_spgi.md 1，Verified]
- 2026-10-27｜Q3 2026 財報：營收 3,678 百萬美元；宣布對 Capital IQ 與相關資料進行策略檢討 [本專案：research_spgi.md 1，Verified]
- 2026-07-06｜分部重編：451 Research 與 Maritime & Trade 由 MI 移到 Energy，費用分攤改依用量 [本專案：research_spgi.md 1，Verified]
- 2026-07-01｜Mobility 分拆完成（Mobility Global）[本專案：README 開頭，Verified]

## 需要觀察的事項
- MI 有機成長與 ACV 成長｜AI 替代暴露最大的分部；目前 ACV 成長約 6.5% [本專案：markets/stock_pages/src/pai_cfg/spgi.py 觀察項；research_spgi.md 2]｜Q4 2026 財報與 2027 年指引（約 2027-02）
- Capital IQ 策略檢討結果｜若出售，MI 的營收、利潤與替代暴露都會改變 [本專案：README 待判斷]｜公司公告時
- Ratings、Indices 是否仍不受替代｜模型的承重結構假設；模型商自建評等或基準被市場接受即為反證 [本專案：README 決策紀錄 5]｜持續觀察
- AI 產品營收與 token 量｜目前未揭露，模型以假設代入 [本專案：research_spgi.md 4]｜公司揭露時

## 來源
1. 本專案：`software_ai/spgi/data/research_spgi.md`；`software_ai/spgi/data/facts_spgi.csv`；`software_ai/spgi/segments.json`；`software_ai/spgi/README.md`；`software_ai/data/relmult_hist/companies.d/spgi.json`；`software_ai/map/build_position.py`
