# 延後情境重算：14 檔算力多方候選（2026-12-19）

- 定義與做法同 `docs/reports/20261218_延後情境重算/README.md`：延後情境＝2027 年產業量 × 0.75139（2028–2029 回原路徑）；持續偏低＝2027–2029 年都 × 0.75139。工具 `tools/coord/scen_run.py`（`tools/textdb/bin` 的 LibreOffice 替身），模型為 main 90eb8b82，價格為各模型現價（多為 12-18 收盤）。
- 14 檔：innolight、kioxia、foxconn、eoptolink、quanta、wpg、wistron、nanya_pcb、auras、wiwynn、gce、victory_giant、kinsus、smci。
- 大聯大（wpg）的模型不讀上游產業量（通路商營收是轉手量），`scen_run.py` 不適用。改用近似（`產生程式/wpg_proxy.py`）：In 頁 `ai_pct`（AI 曝險 20%，Assumed，區間 10–30%）× 2027 年產業量 −24.861%，同比例調降 FY2027 兩產品線營收；延後＝FY2028 補回，持續偏低＝不補回。`wpg_proxy.json` 另有曝險 30% 的結果。
- `delay14.csv`：每檔三組上檔與評等、三者最低、FY2027 AI 營收占比（現行情境 B）、持續偏低下 FY2027／FY2028 EPS 變動（`產生程式/metrics.py`，讀情境建置重算後的 PL 頁）。
- 結果：三者最低仍為買進以上 10 檔（廣達降為買進），掉到中立 4 檔：中際旭創、新易盛、南電、勝宏科技。
- 本資料夾只供報告引用，沒有改任何模型；個股閱讀頁（`markets/stock_pages/src/simple.py` 的 `SCEN_DIRS`）尚未讀本資料夾。
