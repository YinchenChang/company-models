# 延後情境重算：以 2026-12-18 收盤重跑 4 檔（2026-12-19）

- 定義與做法同 `docs/reports/20261218_延後情境重算/README.md`（延後情境＝2027 年產業量 × 0.75139；持續偏低＝2027–2029 年都 × 0.75139；`tools/coord/scen_run.py`）。
- 本次只重跑閱讀頁要引用的 4 檔（ter、umc、unimicron、wus），模型為 main cda78fcd（每週換價 12-18 收盤）。
- 個股閱讀頁產生程式 `markets/stock_pages/src/simple.py` 先讀本資料夾，沒有的檔再讀 12-18 那一輪。
