# software_ai/nec/ — NEC（東證 6701）個股模型 v0.1（原型 L：按人力計價，套用於 IT Services）

**v0.1（2026-11-29，第二批 G11；2026-11-30 依獨立核對必修項同版重建，版號與檔名不變）：** 首版，未做先驗。價格基準 2026-11-27 收盤 4,659 日圓；無風險利率 2.704%（財務省 10 年期，2026-11-26，取自 `software_ai/data/batch2_market_params.json`）。

**建置：** `bash software_ai/nec/make_v01.sh`（`SENS=1` 重跑敏感度與反解，JOBS=2；`RELMULT=1` 在暫存副本重跑相對倍數與同業 P/S，只把 NEC 的兩個 json 拷回 `data/relmult_hist/out/`，不改共用 CSV）。成品 `dist/20261129_NEC個股模型_v0.1.xlsx`／`.html`。目標價、評等與各數字見成品 README 頁與 HTML（由公式組字，本檔不手抄）。

**命題：** AI 進入 IT 服務後，人力計價營收＝人數 × 利用率 × 每人年工時 × 實現小時單價；AI 淨效果＝AI 新專案增量 − 價格侵蝕（客戶分享生產力）− 推論成本，營業利益再加省下的人力成本。恆等式驅動 IT Services（Domestic＋International）；Social Infrastructure（Aerospace／National Security、Submarine Systems、Network Infrastructure）與 Others 另列成長與利益率驅動，**無 AI 機制，三情境相同**（防衛預算與海纜訂單屬政策與合約驅動）。推論成本只讀 Tokenomics v22.0 快照（`data/tokenomics_snapshot_v22.0.json`、`data/tk_names.txt`）。

**結構：** README、In、Hist、Q、Thesis、PL、CF、Val、RevDCF、Recon、Sens、Sources。官方分部取 2026-04 新口徑（IT Services［Domestic、International］、Social Infrastructure［三條子分部］、Others）；分部利益為公司定義的非 GAAP 營業利益（Interested-party），經調節表（M&A 攤銷、M&A 費用、結構改革與減損、股票薪酬、其他）回到 IFRS 營業利益。FY2024A 新口徑分部未找到，分部欄留白。2H27 利益率＝2H26 利益率＋延續比例 ×（1H27 − 1H26 利益率變化）；FY2028 起持平於 FY2027E（G2-3）。股票分割：2025-04-01 一分五，所有每股數字為分割後。非控制權益（80.2 十億日圓，2026-09-30）在 Comparable 與 DCF 各扣一次。

**檔案：** `build_nec.py`、`facts_nec.py`（事實總帳，產出 `data/facts_nec.csv`）、`sens_nec.py`、`kreq_nec.py`、`gen_html_json.py`、`segments.json`、`html.json`、`display_check.json`、`make_v01.sh`、`data/`（`research_nec.md`、`facts_nec.csv`、Tokenomics 快照、`relmult_hist_nec.json`、`peer_ps_20261127_nec.json`、`sens_v01_20261129.json`、`kreq_v01.json`）、`dist/`。共用位置（一檔一家）：`software_ai/data/relmult_hist/companies.d/nec.json`、`peer_ps.d/20261127/nec.csv`、`out/nec.json`、`out/peer_ps_20261127_nec.json`。

## G3 合理性關卡診斷
關卡項目：DCF 目標價 ÷ 現價（界線 0.25–4）、EV 為負、評等強力買進／強力放空、FY2027 營收或利益率與指引差 > 10%。**本版皆未觸發**（數字見成品 README 頁 A11）。仍須說明的落差：
- **Comparable 低於 DCF 與現價：** Comparable 主腿的 rel_mult 取歷史 PS 相對值 geo_base＝0.587（20 季中位；PSG 有效點 11 少於 12，無 PSG 讀數可併，只有 PS），而 NEC 現行相對值（P/S 1.64 ÷ 同業中位 1.765）約 0.93。這個差距**分不出來**：可能是 NEC 相對同業的基本面轉好（同期 IFRS 營業利益率由 FY2022 的 4.4% 升到 FY2026 的 10.0%）已被市場定價，也可能是 P/S 重估過頭；能把兩者分開的獨立證據（同業同期利益率、NEC 相對同業的利益率差）未取得，所以結論停在「分不出來」，不寫成機械結果或基本面差距。對照讀數（不進基準）：rel_mult＝最近 8 季中位 0.824 的 Comparable 約 4,321 日圓、現行相對值約 4,880 日圓、rel_mult＝1.00 約 5,256 日圓；Sens 另列 ps_only、最近 8 季中位、現行相對值與資料庫中位案例。
- **DCF 偏高的風險：** β 取兩來源（StockAnalysis 0.32、Yahoo 0.34；頁面日期不明）各自 Blume 調整後的中位 0.551，ke 5.5%、WACC 5.2%，終值占 EV 約 79%。β 低案（基準 −0.3，Analogy）使加權目標價約 5,106；高案取富士通原始 0.74（同業參照；Blume 0.826）約 3,635（−12.4%，評等仍中立）。原始 β（兩來源同值）約 0.89 以上時，加權上檔空間低於 −25%，評等由中立翻放空（Recon 第 11 節反解；非「目標價＝現價」門檻）。
- **FY2027 基準高於公司指引：** 營收 +5.3%、非 GAAP 營業利益 +9.1%（Recon）；差距主要在 Domestic（指引隱含 2H 營收年減約 10%，原因公司稱地方政府標準化需求退潮與事業移轉，但 1H27 實績 +0.8%，無法分辨是保守或是 2H26 基期含一次性項目）；Network Infrastructure 與 Others 營收也高於指引。模型 2H 以 1H 年增與利益率變化的延續比例推，不以指引反推（指引為 Interested-party）。**Sens 新增「Domestic 2H27 基期下移」兩案（下移從 2H27 進入 FY2027E，FY2028 起以 FY2027E 為基期成長，所以下移延續到其後各年，不是單年；基準不改）：** 取指引隱含值（2H27 Domestic＝指引 2,175.0 − 1H27 實績 1,020.7＝1,154.3，較基準 2H27 低 10.9%）時，加權目標價 3,977（−4.2%）、DCF 目標價 5,006（−237.6），評等仍中立；2H27 扣 100 十億日圓（地方政府標準化退潮；Q&A 摘要，Interested-party；較基準低 7.7%）時，加權目標價 4,028（−3.0%）、DCF 5,077（−167.5），評等仍中立。兩案的數字是 Sens 的加權目標價與 DCF 目標價變動，不是基準。本版只做「FY2027E 水準下移並延續」；若以 2H 的年化速率（2H27 × 2）當 FY2028 基期，下移會更大，這一種未做。

## 不適用與未做
- 先驗：未做。三層基準協調、Wattonomics 對照：不適用（非 Siliconomics 覆蓋、不自建算力）。
- 未找到（逐項見 `data/research_nec.md` 第 9 節）：2026-10-28 中間期決算短信本體（致 1H27 稅額與非控制權益、2026-09-30 封面股數與租賃負債缺）、FY2022–FY2024 新口徑分部、財報後與 FY2028 共識、2026-11-27 現價第二來源、AI 的 token 與代理任務量、數值利用率與單價、員工數原始來源、CSG 價購分攤、配息政策與庫藏股計畫。
- 前瞻 P/E：不採（EPS 共識未取得，Comparable 主腿為 P/S）。

## 已知限制
- 財報數字經 WebFetch 摘要模型轉錄與第二來源，非逐字人工核對；FY2022–FY2024（與 FY2025 每股股利）取自 StockAnalysis（S&P Global）的數字為資料商第二來源，標 Derived，未對法定申報核對；現價 11-27 單一來源（Traders Web）；rf 單一來源；β 兩來源（皆資料商迴歸值，Yahoo 與富士通值由獨立核對轉達、頁面日期不明、本版未重取）；同業 P/S 兩家逾期（BIPROGY 2026-11-04、NS Solutions 2026-11-20）。
- 每任務 token 與價格層級為 Analogy；利用率、單價、價格保留率、自動化比例、每人年成本、延續比例為 Assumed。International 含 CSG 軟體營收，原型 L 恆等式對其為近似，隱含人數為上界。
- 1H27 稅額由稅前利益與歸屬母公司淨利反推（有效稅率約 17%，Derived），2H27 起用 FY2025–FY2026 平均有效稅率。

## 2026-11-30 同版重建（獨立核對必修項；改值與影響）
改在建置腳本，未手改 xlsx。基準加權目標價 4,154.60 → 4,151.24（上檔 −10.8% → −10.9%）；DCF 5,255.87 → 5,244.05；Comparable 3,053.33 → 3,058.43；評等、投資建議不變（中立）。各項單獨影響（還原該項、其餘維持新值的重算差）：
- PSU 移出基準股數（G12-1）：In!dil_sh 由 2.627344 改為 RSU 0.413129，評價日稀釋股數 1,328.971 → 1,326.757 百萬股；DCF +8.8、Comparable +5.1、加權 +6.9。PSU 只放 Sens 高案（加權 4,144.3、−0.2%）。
- β 第二來源（Yahoo 0.34）：β 0.544 → 0.551（兩來源 Blume 後取中位），ke 5.43% → 5.46%，WACC 5.15% → 5.19%；DCF −31.5、加權 −15.7。
- FY2027 DPS 取公司指引 40（Interested-party；中間 20 已除權，期末 20）：持有期間股利 57.0 → 46.2 日圓（PL 的 FY2027 DPS 仍為模型值 50.8，供收支關卡）；DCF +10.8、加權 +5.4。
- 其餘：Sens 新增 Domestic 2H27 基期下移兩案、β 高案改為富士通 0.74（舊為 +0.3）、oth_2h 區間 ±4.6、最近 8 季中位 rel_mult 對照（Val 對照列與 Sens）、FY2022–FY2024 StockAnalysis 數字標 Derived；不影響基準。

<!-- version-table: dist/20261129_NEC個股模型_v0.1.xlsx -->
| 項目 | v0.1 |
|---|---|
| 現價 | 4,659.00 |
| DCF 目標價 | 5,244.05 |
| Comparable 目標價 | 3,058.43 |
| 加權目標價（上檔空間） | 4,151.24（-10.9%） |
| 投資建議 | 中立 |
| 收支關卡 A／B／C | 1,123.1／1,018.6／897.7 |
<!-- /version-table -->
