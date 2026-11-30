# software_ai/thomsonreuters/ — Thomson Reuters（TRI）個股模型 v0.1（垂直資訊樣板；原型 S 為底）

**本版未做事前驗證。** 工作單：`software_ai/docs/workorders/20261129_第二批_個股模型.md` 與 `20261116_第一批_研究包與單位經濟.md`。

**建置：** `bash software_ai/thomsonreuters/make_v01.sh`（`SENS=1` 重跑敏感度與反解；`WD=/home/claude/scratch/thomsonreuters/wd`；敏感度 `JOBS=2`）。成品 `dist/20261129_ThomsonReuters個股模型_v0.1.xlsx`／`.html`。投資建議、目標價與各數字見成品 README 頁與 HTML（由公式組字，本檔不手寫）。

**檔案：** `build_thomsonreuters.py`（Excel 產生器，全部活公式）、`sens_thomsonreuters.py`、`kreq_thomsonreuters.py`（主導變數整本重算反解）、`gen_html_json.py`、`html.json`、`segments.json`、`make_v01.sh`、`gen_facts_thomsonreuters.py`、`data/`（`research_thomsonreuters.md`、`facts_thomsonreuters.csv`、Tokenomics v22.0 快照與 `tk_names.txt`、`sens_v01_20261129.json`、`kreq_v01.json`）、`dist/`。共用位置（一家一檔）：`software_ai/data/relmult_hist/{raw/、companies.d/、peer_ps.d/20261127/}` 與 `out/` 產物。

## 命題與結構
專有資料訂閱 × 模型替代。Big 3 各分部營收＝客戶（席位）指數 × 每客戶年費；Reuters 單列成長；分部間沖銷按比例。AI 淨效果＝GenAI 加價與滲透的營收增量 − 通用模型與 AI 原生工具替代造成的客戶縮減 − 推論成本。推論成本只讀 Tokenomics v22.0 快照（`IF_Price*_Sol` 依 `IF_TaskTok*` workload E 混合，標類比；全成本 `IF_FullCostDefault_Sol` 只作下限對照）。頁面：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources。

## 本次產業的單位經濟原型（垂直資訊；日後同次產業複製的規格來源）
- **營收恆等式：** 分部營收 ＝ 客戶（席位）指數 × 每客戶年費。公司不揭露客戶或席位數，故客戶指數以毛成長 `gs_*` 表示，年費＝非 GenAI 價格組合提升 `pu_*` ＋ GenAI 溢價（`prem` × 占比年增點數 `ds`）。三條路徑：對照（無加價無替代）、有加價無替代、有替代（實際）。
- **AI 進入的變數：** 增量＝GenAI 產品占 ACV 比例 `s` 的提升 × 溢價 `prem`（`ds0` 逐年衰減、上限 `s_max`）；侵蝕＝替代年縮減率 `rho` × 分部暴露係數 `e_*`（Legal 為 1.00 基準）；推論成本＝GenAI 產品營收（`s`×經常性占比×Big 3 營收）× 每 US$1k 營收 token 量 `tok_k` × 市場價 `ptok`；只有超出 TTM 利潤率已內含的部分進 EBITDA。
- **可證偽指標：** Big 3 有機成長（連兩季低於 8%）、GenAI 占 ACV 季增、經常性占比、調整後 EBITDA 利益率（含 LLM 成本）、併購支出。
- **與既有五原型（S／U／L／A／P）：** 結構同 S（單位數 × 單價），差異在 (1) 單位數不可觀察（無席位數），改用指數；(2) 增量是「溢價 × 滲透」而非新單位（無任務計價，與 U 不同）；(3) 侵蝕是客戶端專業人員減少加競品替代，而非自家席位減少。
- **自建變數（待 unit_economics 擴充）：** 客戶指數與 `gs_*`、`pu_*`、`prem`、`s`（GenAI 占 ACV）、`e_*`、`rho`、`tok_k`、`rec_pct`。
- 同次產業複製（Wolters Kluwer、RELX 等）：以本模型為樣板，替換分部、TTM 利潤率與 GenAI 揭露；`tok_k` 在公司不揭露時一律承重 Assumed。

## 不適用與未做
- Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照、三層協調：不適用（不自建算力；非 Siliconomics 覆蓋）。
- 事前驗證：未做。併購與處分（含 Print 剩餘 49% 與權利金）不入預測。同業 EV／FCF 對照：未蒐集。
- 無風險利率：`batch2_market_params.json` US＝4.85%（FRED DGS10，2026-11-25；11-26 休市）。

## 數據口徑要點
- 美股掛牌交易所：資料商顯示 Nasdaq（工作單寫 NYSE），價格以資料商為準；收盤價 111.72（2026-11-27）有兩個來源：Quiver Quantitative 歷史價與 Motley Fool 報價頁 last close（兩者一致）。
- 持續經營口徑；Global Print 為終止營業單位，51% 於 2026-10-01 出售。FY2026E＝前三季實績＋Q4 假設（Q4 利潤率取 Q4 2025 重編實績）。
- rel_mult 只有 PS 讀數 0.957（PSG 有效點 11＜12，不可算；PSG 參考讀數 1.56 不進基準）；Sens 的 `psg_only` 案因此缺。同業 P/S 中位 6.85（6 家；RELX、WKL 2026-10-23、FDS 2026-11-20 逾期）；RELX、WKL 只有半年資料；2021–2024 TRI 市值含 LSEG 持股。
- 基準利率與利潤率持平於 TTM 實績（原則：比率不外推改善；改善路徑只放 Sens）。
- **股數：** 基準股數含 TRSU 0.916M，不含 PRSU 0.532M（績效型；沒有達標機率證據，工作單 G12 第 1 條）；PRSU 全數達標只放 Sens 一案（`prsu`，Assumed）。
- **β：** 兩來源（頁面約 2026-11-03）：StockAnalysis 5 年 β 0.20、Yahoo 5 年月 β 0.19，基準取中位數 0.195（Blume 後 0.46）；Motley Fool 0.51（方法不明）只作區間參照，不入中位數；0.9 為假設案。經濟面保留意見：β 約 0.2 對含 AI 替代風險的資訊服務公司偏低（ke 約 7.2%）；0.19–0.9 整個區間評等不變（見下列由 Sens 帶出的數字）。
- **稅前債務成本：** 基準取 2033 年票面 5.75%（利差 0.90%），是 2026-09 新發各券中最高者（2028 年券 5.10%，利差 0.25%）；Sens 低端即 0.25% 一案。
- **時點：** 淨現金用 2026-09-30，明確期 FCFF 只計評價日（2026-11-27）之後，2026-10-01 至 11-27（58 天）的現金流兩邊都未計，方向為低估 DCF，量級見下列由成品算出的數字；永續價值折現期用實際日數（FY2032 年底減評價日，÷365）。
- **同業組成：** 同業 6 家混合兩類——指數與評等類（MCO、SPGI）與法律稅務資訊及資料類（RELX、WKL、FDS；VRSK 為風險分析資料）。中位數對組成敏感；Sens 列「只用 RELX、WKL、FDS」一案（換同業組後相對倍數 rel_mult 未重算，只作方向）。RELX、WKL 價格日 2026-10-23，維持標逾期。

## 合理性關卡（G3）診斷
<!-- g3-diag:start -->
未觸發：DCF 目標價約 79.5，為現價 111.72 的 71%（在 25%–400%）；EV 為正（情境 B 約 36.0B）；評等中立、非強力買進或放空；FY2026E 營收 7.69B 對公司指引換算約 7.65B 差 +0.5%（未滿 10%），調整後 EBITDA 利益率 37.9% 對指引約 39% 低約 1.1 點（Corporate Center 模型 216 對指引 190–195，Q4 利潤率取 Q4 2025 實績）。

DCF 低於 Comparable（79.5 對 123.7）：落差主要來自 (a) P/S 相對倍數 0.957 套在同業中位 6.84 上，同業含 MCO、SPGI 等高利潤高倍數公司（中位數對組成敏感）；(b) 本模型 WACC 約 7.0%（β 兩來源中位數 0.195，Blume 後 0.46，ke 7.2%，偏低；Sens 拉高 β 做敏感度）；(c) 利潤率持平於 TTM 實績，不外推改善。

Sens 實測（先寫 DCF 變動，再寫加權目標價變動，兩者不是同一個數）：
- β 拉高至 0.9：DCF 目標價 79.54 → 59.76（DCF -24.9%）；加權目標價 101.61 → 91.72（加權目標價 -9.7%）；評等 中立
- β＝0.51（Motley Fool，區間參照）：DCF 目標價 79.54 → 69.35（DCF -12.8%）；加權目標價 101.61 → 96.52（加權目標價 -5.0%）；評等 中立
- β 低端 0.19、0.51、0.9 三案評等皆同基準（中立）；整個 β 區間評等不變。
- PRSU 0.532M 全數達標計入股數：DCF 目標價 79.54 → 79.44（DCF -0.1%）；加權目標價 101.61 → 101.49（加權目標價 -0.1%）；評等 中立
- 稅前債務成本改用 2028 年券 5.10%（利差 0.25%）：DCF 目標價 79.54 → 80.05（DCF +0.6%）；加權目標價 101.61 → 101.87（加權目標價 +0.3%）；評等 中立
- 同業 P/S 只用 RELX、WKL、FDS 三家中位 4.44（換組後 rel_mult 未重算，只作方向）：DCF 目標價 79.54 → 79.54（DCF +0.0%）；加權目標價 101.61 → 79.84（加權目標價 -21.4%）；評等 放空
- 同業組成對評等有影響：只用 RELX、WKL、FDS 時評等為放空（基準中立），表示結論取決於同業組成，不只取決於 β 等折現率輸入（方向參考）。
- 結論對 `cm_adj` 與同業 P/S 敏感：相對倍數低端 0.57 評等放空（加權目標價 76.56）、高端 1.63 評等買進（144.86）；同業 P/S 取資料庫最近一季中位 4.26 時評等放空（78.26）。
- 時點：2026-10-01 至 11-27（58 天）的 FCFF 在明確期與淨現金（9-30）都未計，低估 DCF 約 FY2026E FCFF 1908M × 58÷365 ÷ 評價股數 434.4M ≈ 0.70 美元／股（方向：低估；未納入）。永續價值折現期已改用實際日數。

無須阻擋發布。

- 反解（`kreq_v01.json`）：加權目標價＝現價需 `rel_mult`＝1.11（基準 0.957）；`tok_k`、`ptok`、`rho` 在區間內無解（替代率降到 0 仍低於現價）。
<!-- g3-diag:end -->

## 未找到／未查
GenAI 營收與席位、token 量、推論成本（公司未揭露）；Motley Fool β 0.51 的方法與期間；FY2024 重編 EBITDA 與營業利益；Q2 2026 GenAI ACV（30% 對 32% 衝突）；重編後與 FY2027 共識；PSG 讀數（點數不足）；NTM 同業倍數；Print 稅後淨額與 49% 股權價值；Q3 後 RSU 與選擇權。詳見 `data/research_thomsonreuters.md` 第 9 節與成品 HTML「未找到」清單。

## 已知限制
- `tok_k`（每 US$1k GenAI 營收 token 量）、替代率 `rho`、暴露係數、GenAI 占比路徑為承重 Assumed／Analogy，區間見 In 頁與 Sens。
- 價格路徑 `px_dec` 與向模型商購買的層級待 AI供應鏈 登錄；公司未揭露其推論供應商。
- 展示層數字一致性程式（`check_display.py`）本版未建。
