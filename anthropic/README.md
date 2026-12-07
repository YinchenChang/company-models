# Anthropic 收支模型

Anthropic 每 VR 等值 GW 的年營收能否覆蓋每 GW 年全成本；若不能，缺口由誰、以什麼條件融資（FY2025–FY2030）。架構比照 `openai/`（v0.6），算力物理取自 Tokenomics。

- 規格：`docs/plan/20261008_Anthropic_v0.1_規格.md`
- 交接：`docs/handoff/Anthropic_handoff.md`；進度：`docs/reports/20261008_anthropic_進度.md`
- 工作規範：`CLAUDE.md`

## v0.2.6：正式招股書 424B4 與 IPO 完成 8-K 滾入（2026-12-07；Andy 2026-12-07 核可）

- **來源：** 正式招股說明書 424B4（2026-11-19；Drive `anthropic_424B4_2026-11-19_anthropicpbc-424b4.htm`，建置代理直讀原文，頁碼為招股書頁尾頁碼）；IPO 完成 8-K（2026-11-25 申報，accession 0001628280-26-075973，SEC EDGAR 直讀）。新增 SRC_ANT_643–656；被取代的 S-1/A 列（522–524、533–535、537、539、551、560、637、638）保留原值並註明取代。
- **發行價：** Inputs `ipo_px` 74（初步區間 70–78 中點）→ **83**（424B4 封面）。淨募資、RSU 代扣稅款、私募股數、選擇權庫藏股、pro forma 現金以 424B4 在 $83 的原文值為錨（每 $1 敏感度沿用初步招股說明書，只在 Sens 反事實案用到）。

| 項目 | S-1/A（v0.2.5，$74） | 424B4（v0.2.6，$83） | 424B4 頁 |
|---|---|---|---|
| 公司發行新股 | 801,351,354 | 956,351,354（發行總數 980,000,000，含售股股東 23,648,646） | 封面 |
| 同步私募 Class N | 351,351,348 | 313,253,007 | 26、27 |
| IPO 時可轉債轉換 | 276,827,518 | 292,768,653 | 23 |
| 發行後有經濟權利股數 | 13,086,672,593 | 13,219,642,274（另 Class T、F 各 1 股） | 20–21 |
| Amazon 滾存可轉換票據 | 1,563,617,444 | **1,547,676,309**（轉換＋滾存合計 1,840,444,962 不變） | 26（另見 122、321） |
| 選擇權庫藏股法後 | 1,774.34M × (1 − 2.91 ÷ 74) | 1,712,133,811 | 26 |
| 股數表合計（A＋N＋選擇權＋RSU） | 18,013M | 18,137,587,873 | 26 |
| 超額配售 | 123,750,000（不計） | 147,000,000，**8-K Item 8.01：已全額行使 → 計入基準** | 21、27；8-K |
| 公司淨募資（不含／含超額配售） | 84.6／93.7 | 104.8／117.0 | 21、129 |
| RSU 淨結算代扣稅款 | 3.8 | 4.3 | 129 |
| pro forma as adjusted 現金與短投 | 212.684 | 232.351（含超額配售 244.6） | 132 |
| Amazon 可轉債帳面（只對照） | 110.873 | 109.742 | 132 |
| RSU 修改追加股權報酬（非現金） | 14.2 | 14.7 | 131 |

- 評價股數（超額配售前）＝424B4 第 26 頁股數表合計，差 0（Val 新增 `fd424` 對照列）；超額配售開關 `p_overallot_switch` 0 → 1（已發生事件），股數＋147.0M、現金＋12.2。

| 項目 | v0.2.5 | v0.2.6 |
|---|---|---|
| 評價股數（十億股） | 18.013 | 18.285 |
| 淨現金（$B） | 211.0 | 242.9 |
| DCF 目標價 | 49.55 | 50.75 |
| 調整後 Comparable | 103.30 | 103.51 |
| 加權目標價（現價 88.91，2026-11-20） | 76.42 | **77.13** |
| 上檔空間／評等 | −14.0%／中立 | −13.3%／中立 |

- Sens：發行價案改為「若依初步區間 70／78 定價」的反事實（76.27／76.80）；超額配售案改為「不計」（77.04）；滾存票據不計 84.26。
- 未改：營運、Tokenomics（v21.10）、OpenAI 對照（v0.6.4）、Wattonomics（v0.3.5）快照。
- 重建：`python3 builder/build.py --tk-dir <Tokenomics@eded8e6> --oai-xlsx ../openai/model/archive/20261029_OpenAI_v0.6.4.xlsx --out model/20261207_Anthropic_v0.2.6.xlsx --base model/archive/20261207_Anthropic_v0.2.5.xlsx --date 2026-12-07`；`VAL_WORKERS=1 python3 tools/val_sens.py model/20261207_Anthropic_v0.2.6.xlsx` 後重建；`tools/build_html.py`；`tools/build_html_v2.py --html dist/20261207_Anthropic收支模型_v0_2_6.html --xlsx dist/20261207_Anthropic收支模型_v0_2_6.xlsx --out dist/20261207_Anthropic個股模型_v0_2_6.html`。

## v0.2.5：評價股數補計 Amazon 滾存可轉換票據（2026-12-07；Gemini G-A01 第 20 批）

- **A01-anthropic-01（高，成立）：** S-1/A 第 2 號修訂（2026-11-10）第 25 頁股數表 Additional Adjustments 列 `Rollover notes (2) 1,563,617,444` 股：Amazon 選擇不豁免 12% 持股上限（第 63–64 頁），2023／2024 NPA 本金 2,186／4,017（轉換價 2.0928／5.0478，第 172 頁）在 IPO 時只轉 276,827,518 股（已在發行後股數 SRC_ANT_539），其餘改發無息滾存票據、IPO 後每季在上限內自動轉換。v0.2.0 起股數與債務兩邊都沒有計入，且 Inputs `pl_q4_oth_other` 誤寫「於 IPO 時轉換」。
  - 依個股 DCF 標準規格 v1.1.3 第 3a 節：現價 88.91 ÷ 較高轉換價 5.0478＝17.6 倍（≥ 3 倍，深度價內）→ 視為已轉換，股數計入（Val `sh_roll`，Inputs `val_roll_switch`＝1），帳面公允價值 110.873（第 130 頁 Capitalization）不列債務、只對照（SRC_ANT_638）。
  - 同表另 3 項（收購增發 561,963＋848,882、收購保留 1,590,190、9-30 後捐贈配對已發行 27,991,850）合計 31.0M 股一併計入（Val `sh_addl`）；計入後評價股數與公司同表完全稀釋合計一致（18.013 十億股）。
  - 新增 SRC_ANT_637–642（建置代理 2026-12-07 自 SEC EDGAR 直讀 S-1/A 原文）。

| 項目 | v0.2.4 | v0.2.5 |
|---|---|---|
| 評價股數（十億股） | 16.418 | 18.013 |
| DCF 目標價 | 54.36 | 49.55 |
| 調整後 Comparable | 113.33 | 103.30 |
| 加權目標價（現價 88.91，2026-11-20） | 83.84 | 76.42 |
| 上檔空間／評等 | −5.7%／中立 | −14.0%／中立 |

- Sens 新增「滾存票據不計」案（加權 83.69，即 v0.2.4 口徑加小額增發）。
- **A01-anthropic-03（低）：** HTML ①之九標題改為 v0.2.0、上檔空間標籤改「對現價」、歷史節 Tokenomics 版號更正（W5 v21.7、v0.1.5 v21.2、v0.1.4 v19.1）、標頭與資料節改印 dist 檔名；Coord 標題版號。個股版 HTML 的「待掛牌」與重點觀察「對 IPO 區間中點」寫在共用產生器 `tools/company_html/fundmodel_v2.py` 的 anthropic profile，本版未改（交主串）。
- **A01-anthropic-02（中，部分成立）：** TK_Link 仍為 Tokenomics v21.10（已註明版本；Gemini 測得加權目標價不受影響、只動 Coord C0 與對照列），換快照留待 Tokenomics 快照換版工作。
- 未滾入：正式招股書 424B4（$83 定價、超額配售全額、未轉換滾存票據 1,547,676,309 股）；v0.2.6 已滾入。
- 重建：`python3 builder/build.py --tk-dir <Tokenomics@eded8e6> --oai-xlsx ../openai/model/archive/20261029_OpenAI_v0.6.4.xlsx --out model/20261207_Anthropic_v0.2.5.xlsx --base model/archive/20261121_Anthropic_v0.2.4.xlsx --date 2026-12-07`；`VAL_WORKERS=1 python3 tools/val_sens.py model/20261207_Anthropic_v0.2.5.xlsx` 後重建；`tools/build_html.py`；`tools/build_html_v2.py --html dist/20261207_Anthropic收支模型_v0_2_5.html --xlsx dist/20261207_Anthropic收支模型_v0_2_5.xlsx --out dist/20261207_Anthropic個股模型_v0_2_5.html`。

## v0.2.4：現價與同業報價改 2026-11-20 收盤（工作單 px1120）

- 現價與同業報價改 2026-11-20 收盤。現價 74（IPO 區間中點）→ 88.91（ANT 2026-11-20 收盤）；同業 EV／遠期營收中位數 26.32 → 26.93；加權目標價 82.71 → 83.84；上檔空間 ＋11.8% → −5.7%；評等 中立 → 中立（模型公式重算，未手改）。
- **現價與發行價分開（第三輪，同版補正）：** 新增 Inputs `mkt_px`＝88.91（ANT 2026-11-20 收盤，Verified，來源 `markets/invest_map/data/closes_20261109_20261120.csv`）。Val 的 VAL_Px、上檔空間、評等、股權市值（WACC 權重）、反向 DCF 讀 `mkt_px`。`ipo_px` 還原為 74（初步招股說明書區間 70–78 中點；Sens 用 70／78），淨募資（80.8）、私募股數、選擇權庫藏股、pro forma 現金照舊讀 `ipo_px`，數值回到 v0.2.3。實際 IPO 定價 83 與加碼發行屬正式招股書滾入，不在本版。前兩輪把 `ipo_px` 直接改成 88.91，使淨募資變 91.8，已更正。
- 同業五家（DDOG、PLTR、CRWD、NET、SNOW）EV／遠期營收換到 11-20 收盤（倍數 × 11-20 收盤 ÷ 原報價日收盤；EV 沒有市值可用，以倍數 × 價格比近似，標 Derived；SRC_ANT_622–636，SRC_ANT_590 改為公式）。價格只用 `closes_20261109_20261120.csv`、`closes_20261020_20261113.csv`、`closes_extra_20261120.csv`。無未換價同業。
- 共識、rf、β、ERP、營運假設、情境權重不變；Sens 與 Val 情境快照已重跑。
- Coord 維持讀 Wattonomics v0.3.5 快照（`CURRENT_SNAPSHOT` 已到 v0.3.9，不在本版範圍）。
- 重建：`python3 builder/build.py --tk-dir <Tokenomics@eded8e6> --oai-xlsx ../openai/model/archive/20261029_OpenAI_v0.6.4.xlsx --out model/20261121_Anthropic_v0.2.4.xlsx --base model/archive/20261115_Anthropic_v0.2.3.xlsx --date 2026-11-21`；再 `tools/val_sens.py`、`tools/val_snapshots.py` 後重建；`tools/build_html.py`、`tools/build_html_v2.py --html … --xlsx … --out dist/20261121_Anthropic個股模型_v0_2_4.html`。

## v0.2.3：Coord 改讀 Wattonomics v0.3.5（營業現金流對照差 0）

**依據：** Wattonomics v0.3.5（#618，main `2debcc7`）②⑥：Anthropic 在 Wattonomics 的營業現金流不加回自建資本支出（`gocf_ant`＝本模型 Funding F07；F03 恆為 0），且 Y9 重取改讀本模型 v0.2.2 dist（SRC_GL_320，commit `90ab689`）。建置：`python3 builder/build.py --tk-dir <Tokenomics checkout@eded8e6> --oai-xlsx ../openai/model/archive/20261029_OpenAI_v0.6.4.xlsx --out model/20261115_Anthropic_v0.2.3.xlsx --base model/archive/20261114_Anthropic_v0.2.2.xlsx --date 2026-11-15`（OAI_Link 仍為 OpenAI v0.6.4，與 v0.2.2 相同；Coord 頁隨 `../wattonomics/data/CURRENT_SNAPSHOT`＝`wattonomics_snapshot_v0.3.5.json`）。

- Coord B 節「營業現金流 2026–2030」：本模型 `FND_FCF`（Funding F07）10.32／−37.39／−42.21／4.64／56.26 對 Wattonomics `WIF_Gap_Player_ant_<年>_OCF` 同值，差 0（殘差 < 1e-6，來自快照取 6 位小數）。v0.2.2 時 Wattonomics 匯入停在 v0.1.8（7.03／−42.29／−49.56／−5.63／42.83），差 3.3 至 13.4（層級匯入落後），本版已消除；說明文字改由快照 `gocf_ant` 出處自動帶出。
- 自建 IT GW 年新增對照（Inputs vs `WIF_Gap_Player_ant_<年>_CapexAIGW`）改寫為對照 v0.3.5 快照，差 0。追溯重跑 `tools/coord/trace_wattonomics.py --player ant`（v0.3.5 xlsx）：自建 GW＝0、CapexAI 取 GW 法＝0、CapexAIModel＝0，結論不變。C 節 T1 配置（AWS 1.037、Google 1.0、2025 年底 0.626）與 v0.3.2 相同，C0 判定（營收「時差邊界（參考）」、對帳中 0）不變。
- 其餘工作表數值與 v0.2.2 逐格相同（`tools/xlsx_diff.py`：差異只在 README 列位移、TK_Link／OAI_Link 讀取日與建置提交、Coord、Checks 標題）；加權目標價 82.71、評等中立不變。

## v0.2.2 三層協調（Coord 頁）：模型商樣板（OpenAI 複製用）

**依據：** 三層基準協調規則 v1.4.2 C0 第 2 點（Andy 2026-11-14 17:40：「有意義的對帳要拿公司實績去對層級值」）；工作單 `docs/workorders/20261114_第二批13家_v1.3與三層協調.md`、`20261114_C0實績對帳補列_七家.md`。同輪完成版面 v1.3 收尾（檢查 G、H 位置規定，見 `tools/company_html/fundmodel_v13.py`）。版號：#469 的 v0.2.1 未合併，本 PR 直接收為 v0.2.2（v0.2.1 檔移 `model/archive/`、`dist/_待刪除/`）。

**Coord 頁結構（builder/a13.py；只列示，不被任何計算頁引用，Checks 除外；既有格逐格不變）：**
1. A 參數：差距門檻 ±15%、季化倍數 4（藍字）；月數取 Inputs 定義常數。
2. B 讀取層級（同源，不判定）：本模型實際讀的層級與版本——Tokenomics 快照 v21.10（Tokenomics master 已是 v22.0，本輪不換快照）；Wattonomics 只在 v0.1.7 把自建 GW 與廠房提前月數寫進 Inputs（逐年與 v0.3.2 快照對照，差 0）；Wattonomics Gap 頁匯入的 Anthropic 營業現金流停在 v0.1.8，與本模型現值差 3 至 13（層級匯入落後，非證據分歧，待 Wattonomics 重匯）。另有「追溯」列，寫明 Wattonomics 的 Anthropic GW 與資本支出路徑公式讀什麼。
3. C 層級隱含值：Wattonomics T1（營運者→使用者）配置給 Anthropic 的年底 GW（AWS 1.037、Google 1.0；2025 年底 0.626）取 2026 年平均 1.33 GW × Tokenomics L1_RevGW_PQ_VR200（49.5，低 36.2、高 78.5 十億美元／GW／年）＝CY2026 隱含營收 65.9（48.2–104.5）。
4. D C0（實績）：
   - 營收：S-1/A 2026 前九月 33.242（SRC_ANT_547）、Q3 16.956（SRC_ANT_488）。主讀數＝33.242 對 65.9 × 9/12＝49.4，差距 −32.8%；第二讀數＝Q3 × 4＝67.8 對 65.9，差距 ＋2.9%。只有主讀數超過 ±15%，判「時差邊界（參考）」，不開對帳單。
   - 自建資本支出：S-1/A 前九月購置不動產及設備 0.925（SRC_ANT_519）vs 層級自建 AI 資本支出 0（Wattonomics 認定無自建 GW）：口徑不同（辦公與小型設施 vs 自建 AI 算力），層級值為 0 無百分比，列示、不計入。
   - 算力承諾：S-1/A 以美元揭露、Wattonomics 以 GW：無可比實績（缺層級每 GW 合約價）。
5. E 層級之間（參考）：Wattonomics 內部 usr_ant 報導 GW（2026 年底 5，NYT 轉述的目標）對 T1 配置（2.037）；不計入 C0。

**設計決定（OpenAI 複製時照做，數字自行換）：**
- 層級側只用「不讀本模型輸出」的值：Tokenomics 每 GW 營收（以 OpenAI 營收與牌價校準，非 Anthropic 值）、Wattonomics T1 配置 GW。追溯 Wattonomics 公式後確認：T1 是輸入列（只進 Matrix）、玩家路徑自建＝0、Gap 頁只匯入本模型現金流（影響資金缺口，不影響 GW）；Google 1 GW 為公司公告的規劃容量（公司揭露，非本模型輸出）。OpenAI 複製時須重新追溯（OpenAI 在 Wattonomics 有玩家 oai 與 usr_oai，查是否有公司目標寫入 GW）。
- 本模型自層級讀入的值（TK_Link、Inputs 的 Wattonomics 值）只放 B 節，差距恆為 0 或屬匯入落後，不判定、不計入對帳中。
- 偏誤方向依期間中點說明（主讀數期間中點 5 月中，早於全年中點；Q3 × 4 是 8 月中的年化速率，晚於全年中點），不寫成「夾住真值」。
- 已知限制與敏感度（Coord D2 節、HTML 對帳章同表，不計入判定）：同一組實績只換層級側取法，判定都翻成「對帳中」：
  - 每 GW 營收 ÷ 2.0（Tokenomics 自註「誤差全在產能側時實際約為該值 ÷ 2.0–2.1」，OpenAI 2026 口徑）：主讀數 ＋34.5%、Q3×4 ＋105.8%。
  - 機隊以 Trainium／TPU 為主：每 GW 營收是 VR200 口徑，用 Tokenomics NonNV 產出比（Trainium3 0.28、TPU v7 0.66）換算，AWS 配置全當 Trainium3、Google 全當 TPU v7（下界估計），年平均約 0.56 GW 等值（C 節），兩讀數約 ＋59%、＋143%。
  - GW 改取 Wattonomics 報導值 usr_ant（2026 年底 5 GW，NYT 轉述目標）：兩讀數 −72%、−57%。
  判定對 GW 取法與每 GW 營收口徑敏感，所以營收列只作量級檢驗，維持「時差邊界（參考）」，不據以開對帳單。
- 實績為 GAAP 總額（含雲端市集銷售，未扣平台抽成），層級每 GW 營收的 m 以 OpenAI 營收口徑校準，兩者口徑不同，差距含口徑差（Coord 營收列說明已寫）。
- Coord 的 T1 配置 GW 由 builder 依鍵（al_amzn_ant、al_googl_ant、al_neo_ant；使用者＝ant、形式＝GW）從 wattonomics 快照 JSON 讀入，並以斷言確認鍵與欄位。
- HTML 對帳章新增「三層協調」表（`fundmodel_v13.py` 的 `coord_v13`），數字全由 xlsx 具名範圍 COORD_C0、COORD_C0Sum、COORD_C0Verdict 取值。
- **OpenAI 複製注意（同源）：** Tokenomics 的 m 由 OpenAI 營收 ÷（付費 token × 牌價）校準，OpenAI 的營收 C0 與層級每 GW 營收同源，OpenAI 營收列應標「參考（同源校準）」、結論「無可比實績（層級值同源）」，改比不同源的量（例如資本支出、在役 MW、算力承諾）。
- **建置前提：** 本模型建置須 Tokenomics checkout 在 commit `eded8e6`（v21.10；`--tk-dir` 指向該 checkout，`model/CURRENT` 為 `20261104_Tokenomics_v21.10.xlsx`），並以 `--base` 指向現行 xlsx；CI 重建只作比對，須固定此 ref，不可取 Tokenomics master（現為 v22.0，TK_Link 值會變）。
- 不做兩讀數目標價（模型商，非硬體股）。

**驗證：** 見 CHANGELOG v0.2.2。xlsx 逐格比對 v0.2.1：既有計算頁 0 差異（加權目標價 82.71、評等中立不變）；新增 Coord 頁與 Checks 2 列；README 列位移。
