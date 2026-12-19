# 硬體 17 檔延後情境重算（2026-12-18）

- 情境只供目標價對照，不改任何模型基準、評等或 dist 活頁簿。
- 延後情境：2027 年產業量 × 0.75139（Wattonomics v0.4.0 的 WIF_MktGW_Add_2026 ÷ WIF_MktGW_Add_2027，即「2027 年新增與 2026 年持平」）；2028、2029 年 ×1。
- 持續偏低：2027–2029 年都 × 0.75139。
- 做法：`tools/coord/scen_run.py <資料夾> <r27,r28,r29> <輸出.json>`；走三層協調 C4 的兩讀數掛鉤（`siliconomics/reader.py` 的 `SIL_SCEN_RATIO`；情境 B、C 縮放、情境 A 不縮放）。高力（kaori）在建檔程式內三情境同乘；世界先進（vis）不讀 AI 產業量。
- 17 檔的「現行」建置目標價與各自 dist 最新活頁簿逐檔相同；獨立核對重跑 5 檔 × 2 情境結果相同。
- 結果：`delay/`、`persist/` 每檔一個 JSON（base＝現行，scen＝情境）。
