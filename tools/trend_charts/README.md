# tools/trend_charts — nomics 網頁開頭趨勢圖（共用）

規格：`docs/plan/nomics趨勢圖規格.md` v1.1（Andy 2026-12-03 指示；12-04 改版：一張圖一列、摘要三行＋詳細說明折疊、雙軸、柱上標數字、寬窄兩版 SVG）。

| 檔 | 用途 |
|---|---|
| `trend_svg.py` | 讀趨勢活頁簿（`Trend_Charts`、`Trend` 兩張表）→ 產生自含 HTML 片段（inline SVG，不載入外部資源）。不做任何計算 |
| `trend_xlsx.py` | 趨勢活頁簿寫入器（三層同一格式） |
| `check_trend.py` | 趨勢活頁簿檢查：圖數 3–5、P／A／I 三類齊全、每點有標記與來源、實績不晚於今天、Analogy／Assumed 必帶區間、資料新鮮度 |
| `test_trend.py` | 自我測試（假資料；含兩個反例） |

各層自己的程式：`<層>/trend/build_trend.py`（從基準活頁簿與實績種子檔產生趨勢活頁簿；`--verify` 把基準列逐點對回基準活頁簿）、`<層>/trend/seed_actuals.csv`（實績、自揭、參照點與出處）、`<層>/trend/CURRENT`。

Tokenomics repo 的 `site/trend_svg.py`、`site/trend_xlsx.py`、`site/check_trend.py` 是本資料夾的副本；改本資料夾後同步過去（該 repo 的測試比對雜湊）。

改圖或加點的流程：改種子檔或 build_trend → 重產趨勢活頁簿 → `check_trend.py` 0 ERROR → 重建網頁 → 未參與製作的代理逐點核對 → 發布。
