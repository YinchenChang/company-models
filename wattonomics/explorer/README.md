# Wattonomics 互動頁（explorer）

- 線上版（Artifact，私人）：https://claude.ai/artifact/JxC86we7i8tKkd84xThNyu
- 資料：`wattonomics/data/explorer_v*.json` 經 `build_page.py` 壓成 data.json 後替換 `template.html` 的 `__DATA__`。
- 驗收（v0.1.1，2026-10-28）：未參與代理比對 971 個值與 Excel 0 差異；修正園區計入旗標判斷、2025 年增加含新納入存量的標示、資金比例部分期間註記。
- 驗收（v0.1.2，2026-10-28）：未參與代理比對 explorer JSON 2,176 項、頁面資料 1,736 項與 Excel 0 差異；園區歸因自算與快照差距 0（`wattonomics/docs/verify/20261028_v0.1.2_verify.md`）。
- 規劃：AI 投資地圖（現名 AI 算力地圖，Andy 2026-11-16）v0.6（PR #190）上線後，以 v0.7 分頁併入，讀同一份 explorer JSON（Andy 2026-10-28 同意）。
- v0.1.7（2026-10-31）：需求、延遲選擇器正下方新增「整個市場當一間公司：要蓋這麼多資料中心，錢夠嗎？」區塊（年度需要 vs 來源堆疊柱＋尚需新融資折線、2026–2030 累計四線、判讀兩讀、逐年表、每 GW 拆項表、玩家表）；資料為 explorer JSON 的 kind＝gap（只讀 WIF_Gap_*）。純 SVG，沿用既有色票，未加外部 CDN。待未參與代理核對。
- 趨勢帶 v1.1 版面（2026-12-04；Andy 看過實物後指示）：五張圖改成一張一列，趨勢帶與 `.wrap` 內容欄同寬（移除 v1.0 撐到 1400px 的負邊距）；每張圖卡是標題＋讀數、摘要（三行內）、圖、圖例、折疊的「詳細說明與限制」。`template.html` 對共用樣式有三個覆寫：`#trend-band svg{overflow:visible}`、堆疊柱內數字用 `--ink` 加 `--panel` 描邊、寬 720px 以下摘要 13px；底色與線色仍跟 `--panel`、`--rule`、`--muted`（跟隨 `data-theme` 與系統深色）。畫法與摘要都寫在趨勢活頁簿，見 `wattonomics/README.md`「趨勢帶」。待未參與代理核對。
- 趨勢帶（2026-12-03）：標題區之後、控制列之前插入五張趨勢圖（W1–W5）。`template.html` 的 `__TREND__` 由 `build_page.py` 以 `tools/trend_charts/trend_svg.render_band` 產生，只讀 `wattonomics/trend/CURRENT` 指向的趨勢活頁簿（第三個參數可覆寫），建頁前先跑 `check_trend` 檢查，有 ERROR 即停。圖卡底色用頁面的 `--panel`（跟隨淺色／深色主題）。既有區塊與數字未改。`build_page.py` 的輸出仍是片段（第一行不是 `<!doctype html>`），發布時由 `markets/invest_map/publish_pages.sh` 補文件骨架。做法與更新流程見 `wattonomics/README.md`「趨勢帶」。待未參與代理逐點核對。
