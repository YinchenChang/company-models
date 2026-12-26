---
ticker: SPOT
name: Spotify
name_full: Spotify Technology S.A.
listing: NYSE｜SPOT
hq: 本專案未查
founded: 本專案未查
employees: 本專案未查
fiscal_year_end: 12 月底（曆年；報表歐元，IFRS）
asof: 2026-12-26
---

## 一句話定位
全球音樂串流龍頭，靠 Premium 訂閱月費與免費方案的廣告賺錢，最大成本是付給唱片公司與詞曲版權方的版稅；AI 方向「分歧」：AI 生成音樂可能壓低版稅占比，也可能稀釋平台內容與使用時間 [本專案：software_ai/spotify/README.md 命題 1，判斷]。

## 公司在做什麼
- Premium（訂閱）：付費用戶每月付費、無廣告收聽；營收＝平均訂閱數 × ARPU（每用戶月收入）× 12。Q3'26 訂閱數 306 百萬（年增 8.9%）、ARPU 4.95 歐元 [本專案：README 命題 1，Verified]。
- Ad-Supported（廣告）：免費收聽、插播廣告；營收＝平均廣告 MAU（月活躍用戶）× 廣告 ARPU × 12 [本專案：README 命題 1]。
- 2025 年營收 172 億歐元、MAU 7.5 億、Premium 訂閱 2.9 億 [本專案：README 整合待辦第 3 項，Verified]。
- 版稅：公司稱 2025 年支付超過 110 億美元；換算約占營收 56.6%（下限）[本專案：README 營收一節，Interested-party／Derived]。毛利率 FY2023 25.6% → FY2025 32.0% → 2026 前三季 33.1% [本專案：README 命題 1，Verified]。
- AI：AI DJ 近 1 億 Premium 用戶使用、Prompted Playlist 擴到美加；2025-09 前 12 個月移除逾 7,500 萬首垃圾曲目 [本專案：README 命題 1，Interested-party]。

## 主要產品與營收占比
FY2025 合併營收 17,186 百萬歐元（重編後分部口徑）[本專案：software_ai/spotify/segments.json，Verified]。

| 產品／部門 | 內容（白話） | 營收占比 | 期間 | 標記 |
|---|---|---|---|---|
| Premium（訂閱） | 付費訂閱月費 | 89.6%（15,391 百萬歐元） | FY2025 | [本專案：segments.json；占比＝15,391÷17,186，換算] |
| Ad-Supported（廣告） | 免費方案的廣告收入 | 10.4%（1,795 百萬歐元） | FY2025 | [本專案：segments.json；換算] |

- 2026-01-01 起公司把部分營收活動由 Ad-Supported 移到 Premium 並重編 2023 年起各期；每季只搬移約 7–15 百萬歐元，合併數字不變 [本專案：segments.json，Verified]。
- Q3'26 營收 4,969 百萬歐元（年增 16.3%）、毛利率 33.0% [本專案：README 命題 1，Verified]。

## 市場定位與產業位置
- 本圖歸在內容、串流與 IP 次產業（CNT），重要性 2、市場位置 1，AI 方向「分歧」[本專案：software_ai/map/build_position.py SPOT 列，判斷]。
- 個股模型在本圖（software_ai/spotify），掛在本列 [本專案：software_ai/map/extract_models.py]。
- 現行 P/S 6.36 倍（基本流通股口徑），為同業中位 6.53 倍的 0.97 倍；模型相對倍數取 0.51 倍；過去 20 季相對同業的 P/S 中位只有 0.54 倍（窗口含 2021–2024 虧損期）[本專案：20261224_Spotify個股模型_v0.2.xlsx Val!B54、B57、B71、B76，Derived]。
- 市值由 2025-06 季末約 1,573 億美元降到 2026-09 季末約 1,002 億美元 [本專案：README 命題 2，Verified]。

## 管理層與經營風格
| 職位 | 姓名 | 任職起 | 背景 |
|---|---|---|---|
| 管理層名單 | 本專案未查 | — | — |

- 經營風格：本專案尚未研究。
- 資本配置：從未宣告股利；2026 年至 10-21 買回 11 億美元；可交換票據 1,304 百萬歐元已於 Q1'26 償還，無銀行借款與公司債；持有騰訊音樂約 9% 股權 [本專案：README 折現率與股權橋，Verified]。

## 同業與競爭態勢
| 同業 | 重疊領域 | 市占或規模 | 標記 |
|---|---|---|---|
| Netflix（NFLX） | 訂閱制串流＋廣告層 | P/S 5.42 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spotify.json] |
| Disney（DIS） | 串流與內容 IP | P/S 2.28 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spotify.json] |
| Alphabet（GOOGL） | YouTube Music 直接競爭，也爭奪影音廣告 | P/S 7.64 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spotify.json] |
| Meta（META） | 注意力、短影音與 AI 內容 | P/S 7.81 倍 | [本專案：data/relmult_hist/out/peer_ps_20261225_spotify.json] |

- 同業取訂閱串流與爭奪使用時間的平台 [本專案：README 同業節，判斷]。
- 騰訊音樂、環球音樂、華納音樂、Sirius XM、Apple 不在共用收盤檔，未列為同業 [本專案：README 同業節]。
- 競爭：使用時間可能被 YouTube 與短影音分走；AI 生成曲目暴增既可能降低版稅、也可能稀釋內容 [本專案：README 命題 1，判斷]。

## 主要客戶
- 財報揭露的客戶集中度：本專案未查；用戶為個人消費者，分散 [本專案：README 未找到]。

| 客戶 | 關係 | 依據 | 標記 |
|---|---|---|---|
| 具名客戶 | 本專案未查 | — | — |

## 前十大股東
| 排名 | 股東 | 持股比例 | 標記 |
|---|---|---|---|
| 1–10 | 本專案未查 | — | — |

- 口徑：本專案未查；2026-09-30 流通股 205.525 百萬股（已發行 210.741 − 庫藏 5.216）[本專案：README 股權橋，Verified]。

## 近期重大事件
- 2026-12-09｜6-K 公告裁員費用（模型 Q4'26 取中點 42.5 百萬歐元）[本專案：README 營收一節，Verified]
- 2026-10-22｜第三季財報：營收 4,969 百萬歐元（年增 16.3%）、Premium 訂閱 306 百萬；第四季指引營收約 52 億歐元、毛利率 33.8% [本專案：README 命題 1，Verified／Interested-party]
- 2026-01-01｜分部重編：部分營收活動由 Ad-Supported 移到 Premium [本專案：segments.json，Verified]
- 2026 第一季｜可交換票據 1,304 百萬歐元償還 [本專案：README 股權橋，Verified]

## 需要觀察的事項
- Premium 訂閱數與 ARPU 年增｜模型情境 B FY2027 訂閱數約 +8.0%、ARPU 約 +5.5% [本專案：20261224_Spotify個股模型_v0.2.xlsx PL!F44、G44、F45、G45]｜2027-02 第四季財報
- 毛利率與版稅占比｜AI 音樂若能導向低費率內容會先反映在這裡；公司未揭露版稅占比 [本專案：README 命題 1、未找到]｜各季財報
- AI 生成曲目的播放占比與費率｜模型的版稅下降路徑是假設 [本專案：README 未找到]｜公司或唱片公司揭露時
- 相對同業的 P/S 倍數與折現率｜評等主要由相對倍數與折現率決定 [本專案：README 命題 3]｜每週換價

## 來源
1. 本專案：`software_ai/spotify/data/facts_spotify.csv`；`software_ai/spotify/README.md`；`software_ai/spotify/segments.json`；`software_ai/data/relmult_hist/companies.d/spotify.json`；`software_ai/data/relmult_hist/peer_ps.d/20261218/spotify.csv`；`software_ai/map/build_position.py`
