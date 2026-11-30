# 歷史相對倍數規格：PS 與 PSG（software_ai，2026-11-17）

**依據：** 專案負責人 2026-11-17 07:38：「跟同業比的歷史估值溢價或折價：除了市銷率（PS），也用市銷率／營收增長率（PSG，ps/g）。其他按預設。」本規格適用 `software_ai/` 所有個股模型的 Comparable 相對倍數（原則第 18、47 條；工作單 G3 第 4 條）。

## 1. 定義
- **PS**＝市值 ÷ TTM 營收（季末，市值取季末收盤 × 季末流通股）。
- **PSG**＝PS ÷ TTM 營收年增率（以百分點計，例：成長 25% → 25）。TTM 營收年增率 < 2% 或為負時該點記 N/M，不進統計。
- **相對值：** 本公司 PS ÷ 同業中位 PS；本公司 PSG ÷ 同業中位 PSG。同業組與本模型 Comparable 同業相同；同業該季資料缺漏時以其餘家計中位數，少於 2 家該季記 N/M。
- **期間：** 最近 5 年、每季一點；有效點 < 12 的序列視為取不到（讀數只作參考、不進基準），由 `relmult_hist.py` 強制。各公司會計季末不同時，以日曆季末最近的財季對齊，寫明對齊方式。

## 2. 用法
1. 兩條歷史序列各取中位數（基準）、最低、最高（Sens 區間）。
2. **PS 讀數**＝PS 歷史相對中位數。
3. **PSG 讀數**＝PSG 歷史相對中位數 × 目前「本公司 ÷ 同業中位」的 NTM（取不到則 TTM）營收成長比——即把歷史上「每單位成長的溢價」換算成今天應有的 PS 相對值。
4. **rel_mult 基準＝兩讀數的幾何平均**（Derived）；Sens 另列「只用 PS」「只用 PSG」兩案。〔Claude 預設，專案負責人 可撤回〕
5. 兩讀數差異 > 30% 時，README 與 HTML 寫明原因（通常是本公司與同業成長差距改變）。
6. 取不到任何一條時，用可取得的一條並寫明；兩條都取不到才用 1.00 並列承重輸入。

## 3. 資料
- 共用資料庫：`software_ai/data/relmult_hist/`（每家一個 CSV：季末日、市值、TTM 營收、TTM 營收年增、PS、PSG、來源、擷取日）與 `software_ai/data/tools/relmult_hist.py`（計算相對序列與第 2 節讀數，輸出 JSON 供各模型讀取）。
- 來源以公開財報與公開股價為主（標 Derived）；資料商頁面為第二來源。shell 對外網路受限時以 WebFetch 取得後存 CSV。
- 本資料庫歸 AI軟體應用；若 AI供應鏈 建同類庫，兩邊經 `交流/` 協調口徑，不建兩份可改副本。

## 4. 2026-11-30 修正（方法 v2；生效日 2026-11-30）
**來源：** 第二批獨立核對發現兩項系統性缺陷。**適用範圍：** 第二批（`data/relmult_hist/companies.d/` 載入的公司）起採 v2；第一批 14 家（`relmult_hist.py` 內 `COMPANIES` 表，`FIRST_BATCH`）維持 v1，已發布成品與 `out/<公司>.json` 位元不變，12 月初全批更新時以 `--method v2` 重產。`docs/plan/高不確定性預估工作原則.md` 適用。

**A. 幣別口徑（年增以報表幣別計）。** 資料商（StockAnalysis）對 ADR／海外掛牌序列以**季末即期匯率**把 TTM 營收換成掛牌幣別，年增因而含匯率變動（例：SAP 美元年增 4.43%＝歐元 +7.93% × 匯率 −3.25%）。v2 對「序列幣別 ≠ 報表幣別」的代號（`FX_CONV`），以季末匯率把反推的 TTM 營收換回報表幣別後再算年增、PSG 與單季跳動旗標；**PS 不變**（市值與營收同幣別，比值不受匯率影響）。
- 換匯代號（序列→報表）：SAP USD→EUR、GIB USD→CAD、WIT USD→INR、RELX USD→GBP、BIDU USD→CNY、BZ USD→CNY、KUAISHOU HKD→CNY、TENCENT HKD→CNY。確認方式：raw 檔頭幣別＋以季末匯率換回後與公司原報年度營收比對（差 ≤0.2%）。
- 不需換（序列＝報表）：INFY（20-F 以 USD 報，反推值＝原報 USD）、WB（以 USD 報）、日股（JPY）、韓股（KRW）、RANDSTAD／WKL（EUR）、SEEK（AUD）、NAUKRI（INR）。
- 匯率：`data/relmult_hist/fx/<幣對>.csv`（EURUSD、USDCAD、USDINR、GBPUSD、USDCNY、USDHKD；欄位 日期、匯率、來源網址、擷取日），來源 FRED H.10（DEXUSEU、DEXCAUS、DEXINUS、DEXUSUK、DEXCHUS、DEXHKUS）季頻 eop（季內最後一個有值交易日），WebFetch 取得，涵蓋 2021-03-31 至 2026-09-30。RMB←HKD 以 USDCNY ÷ USDHKD 交叉。某季匯率缺時該點年增記 N/M。
- 換匯代號的 `<代號>.csv` 以 v2 寫（年增欄標報表幣別，另加「季末匯率」「報表幣別 TTM 營收」兩欄）；第一批 out json 仍以 v1 計算，不讀這兩欄。

**B. 成長比的同業家數門檻。** v1 取「本公司與 ≥2 家同業皆有年增的最近日曆季」，因會計年度錯開，最近季常只有 2 家（例：Adobe 最近季只有 NOW、TEAM）。v2〔Claude 預設，專案負責人 可撤回〕：取「同業有年增者 ≥ max(3, ⌈同業家數/2⌉)」且本公司有值的最近日曆季；無任何季達標時，退到同業有值家數最多（≥2）的最近季。輸出 `growth_ratio` 記 `n_peers`、`n_peers_listed`、`threshold`、`quarter_rule`、`peers_used`。
- **每季相對 PS／PSG 的同業中位維持 ≥2 家（不套用新門檻）。** 理由（2026-11-30 對第二批 16 家量測）：套用後 PSG 有效點 cyberagent 12→11、capcom 12→11（跌破 12 點門檻，PSG 讀數將退出基準）、thomsonreuters 11→8、samsungsds 7→6，SAP 相對 PS 中位 0.644→0.595（−7.6%）；損失集中在視窗兩端因會計年度錯開而家數不足的季，非資料品質問題。12 月全批更新時再量測一次。

**C. raw/KAKAO.txt 修正（2026-11-30）。** 資料商 2024Q4 單季營收缺，致 2025-03-31／06-30／09-30 三季 P/S 以 3 季營收計（3.03／4.69／4.56，隱含 TTM 僅 5.6–5.7 兆韓元）。改以 StockAnalysis 季度損益表單季營收＋Kakao 2025-02-13 新聞稿 2024Q4 連結營收 1조9,591억원 四季加總自算 TTM，P/S＝市值÷TTM（Derived）：2.25／3.48／3.40；2024-12-31 原空白一併補 2.13。細節寫在 raw 檔頭。**第一批 naver（同業含 KAKAO）的 out json 仍為修正前的值，12 月初全批更新時重產**（以 v1 試算，修正後 naver 基準 0.562→0.615）。

**D. 同業現價檔（`peer_ps_current.py --date --company`）。** 同代號多列取價格日最新者；同一價格日資料夾內其他公司檔有同代號且價格日較新者改取該列，JSON 記 `taken_from_other_file`。
