# Wattonomics（瓦帳）— 全市場 AI 資料中心 GW 唯一基準事實

**Wattonomics（瓦帳）＝全市場 GW 唯一基準事實，與 Tokenomics（token）、Siliconomics（矽）成系列；舊名 GW 帳／gwledger。**

> **只給基準（v0.2 起）**：三層只給基準（Andy 2026-11-02 15:58）。基準＝上線時點「公司公告時程＋已確認延遲」；v0.2 起需求 B、C 與延遲 D1、D2 已全部刪除。新名稱 `WIF_MktGW_<YE|Avg|Add>_<yyyy>`（無情境字樣）；舊名 `*_A_D0_*` 同值保留（A_D0 為舊名，v0.3 刪）。
>
> **v0.3.1 起三層基準協調看證據比例 `WIF_Evidence_<yyyy>`**（規則 v1.1 全市場分母；見「三層基準協調（v0.3.1）」；v0.3.6 起另給區間 `WIF_Evidence_Lo_<yyyy>`／`WIF_Evidence_Hi_<yyyy>`）；**v0.3.6 起逐年協調狀態的唯一權威是 Siliconomics `siliconomics/data/baseline_status.json`**（規則 v1.4.3），Compare H3 的 Wattonomics 自評只作參考；舊 `WIF_Coverage_<yyyy>` 保留不改義。**v0.3.2 起七家以外買方（新雲、主權）由 W-1 路徑入主路徑**（見「七家以外買方路徑（v0.3.2）」）。
>
> **下游取用 2027 年後數值前看覆蓋率**（`WIF_Coverage_<yyyy>`＝有證據支撐的新增 GW ÷ 主路徑新增 GW；< 0.5 時 Checks WARN）。2026 起主路徑七家（MSFT、GOOGL、AMZN、META、ORCL、CRWV、NBIS）由資本支出推得（甲2，讀 In Y9 個股模型基準，付款年轉上線年），xAI 由 SpaceX 個股模型 AI 資本支出推得，「其他（企業、學研）」隨市場成長；純站點證據版另出 `_SiteOnly`。

算力收支 R4「產業部署路徑」的實作：市場總 GW、各玩家 GW（營運者／使用者）、部署管線與基建延遲情景的**唯一事實** Excel。每 GW 係數只讀 Tokenomics（TK）快照（v21.9 起快照已含 `IF_FacilityGW`；舊版 `builder/seed/tk_extra_v21.7.json` 只在快照缺名稱時使用）、加速器顆數與情景係數只讀 Siliconomics 快照，不重估兩者權威的量。

| 項目 | 內容 |
|---|---|
| 現行版本 | 見 `model/CURRENT` |
| 下游快照 | `data/CURRENT_SNAPSHOT` 指向的 `data/wattonomics_snapshot_v*.json`（`tools/export_snapshot.py` 產生；名稱前綴 `WIF_`） |
| TK 快照 | `wattonomics/data/tokenomics_snapshot_v22.0.json`（v0.3.6；Tokenomics main 79f6b30；本庫讀的 23 名與 v21.10 逐值相同）；`wattonomics/data/tokenomics_snapshot_v21.10.json`（v0.3–v0.3.5；先前 v21.9）`wattonomics/data/tokenomics_snapshot_v21.9.json`（v0.2 起自抽：`tools/tokenomics/import_tokenomics.py`，名稱清單＝Siliconomics 清單＋`IF_FacilityGW`；Siliconomics 仍為 v21.7） |
| Siliconomics 快照 | `siliconomics/data/CURRENT_SNAPSHOT` 指向者（**v0.3.8 起 v0.22**：2027 年 NVIDIA 顆數為自建估計、每 GW NVIDIA 內容為 NVIDIA 認列營收口徑，NVIDIA 對帳點 2025 年比值 0.826 → 1.017；v0.3.6–v0.3.7 為 v0.19；協調狀態另讀 `siliconomics/data/baseline_status.json` 寫入 In S14；v0.3.1–v0.3.5 為 v0.18，R7 為營收口徑；v0.3 起 v0.13.1，另讀 R7 `SIF_NVContentGW_*`、逐買方 `SIF_nvsh_*`、`SIF_CapOnlineGW_Base`；只讀基準名稱 `*_Base`：`SIF_DeployGW_Base`、`SIF_AIITCapex_Base`、`SIF_UnitsCoef_Base`、`SIF_CapGW_Base` 等，不讀 A／B／C） |
| 規劃書 | `docs/plan/20261028_全市場GW帳_規劃.md` |
| 工作單 | `wattonomics/docs/workorders/` |
| 證據（查證代理產出，chat 端複核後才入 In） | `wattonomics/evidence_raw/`；`tools/import_evidence.py` → `builder/seed/evidence_v0.1.json`（DB_Evidence，附 C 段判定）；`tools/import_funding.py` → `builder/seed/funding_v<版>.json`（FundRaw、Facility，附 G／H／Q 段判定與更正） |
| 公開網頁（公司內可開） | https://yinchenchang.github.io/company-models/wattonomics/ （gh-pages 分支 `wattonomics/index.html`；由 `markets/invest_map/publish_pages.sh` 隨地圖一併發布，取 `model/CURRENT` 對應的 explorer）；私人版 claude.ai artifact 同內容 |
| 互動頁取數 | `data/explorer_v*.json`（`tools/export_explorer.py`；扁平紀錄，含標記與來源 ID） |
| AI半導體 次產業比例 | `markets/invest_map/data/segments_ai_semis_v0.2.3.csv`（SegIn 頁鏡像；Spend 拆分） |

## 建置（每個 Excel 新版本）

```bash
# 0) 證據有更新時：python3 wattonomics/tools/import_evidence.py; python3 wattonomics/tools/import_funding.py
# 0b) 個股模型更新且 In Y9 要重取時（v0.1.7 起；平常 In 為權威）：python3 wattonomics/tools/import_gap_models.py（逐家列位寫死並核對標籤，不符即停；models_extract.json 未更新的個股在工具內 MODEL_OVERRIDE 覆寫路徑），
#     之後 build.py 加 --refresh-y9（In Y9 改讀 builder/seed/gap_models_v<版>.json，其餘 In 仍讀 --base）
# 0c) In 頁輸入更正（例如 T2 已確認延遲、延遲證據）：直接改輸入表 wattonomics/data/inputs/in.csv（2026-12-12 起輸入由 CSV 擁有；規則檔《範圍_AI供應鏈》第 28 條）。各版的更正紀錄仍可寫成 wattonomics/edits/v<版>_In_edits.csv 存檔（鍵、欄、舊值、新值、來源、理由），但值以輸入表為準；舊工具 tools/apply_in_edits.py（把更正寫進 Excel）已停用
# 1) 產生（--base wattonomics/model/<現行>.xlsx 只用來沿用檔名的版本與日期；In 頁輸入一律讀輸入表）
python3 wattonomics/builder/build.py --base <base.xlsx> --version vX.Y --date <YYYYMMDD> --out build/raw/<YYYYMMDD>_Wattonomics_vX.Y.xlsx   # --version 一律明寫
#    單層改值 PR（例：對帳單吸收）要固定上游 Siliconomics 版本時加 --sil-snapshot siliconomics_snapshot_v<版>.json（v0.3.3 起；預設讀 siliconomics/data/CURRENT_SNAPSHOT）
# 2) LibreOffice headless 重算存檔（錯誤格須為 0）
soffice --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir wattonomics/model build/raw/<檔名>.xlsx
# 3) 匯出快照並指向它
python3 wattonomics/tools/export_snapshot.py wattonomics/model/<檔名>.xlsx wattonomics/data/wattonomics_snapshot_vX.Y.json
echo wattonomics_snapshot_vX.Y.json > wattonomics/data/CURRENT_SNAPSHOT; echo <檔名> > wattonomics/model/CURRENT
# 3b) 互動頁取數
python3 wattonomics/tools/export_explorer.py wattonomics/model/<檔名>.xlsx wattonomics/data/explorer_vX.Y.json
# 4) 核對（錯誤格 0、Checks 全過〔WGOV_Errors＝0〕、In 每列有標記與來源、快照一致、本 README 含固定規格）
python3 wattonomics/tools/check.py wattonomics/model/<檔名>.xlsx wattonomics/data/wattonomics_snapshot_vX.Y.json
```

Gap 頁敏感度（lag_bldg、ai_sh 低／高；只在暫存目錄改輸入格並以 LibreOffice 重算）：`python3 wattonomics/tools/gap_sensitivity.py wattonomics/model/<檔名>.xlsx`

## 趨勢帶（網頁開頭五張趨勢圖；2026-12-03 增訂，2026-12-04 改 v1.1 版面）

- **規格**：`docs/plan/nomics趨勢圖規格.md` v1.1（Andy 2026-12-03 指示與核可；2026-12-04 看過實物後改版：易讀第一、一張圖一列、摘要三行、詳細說明折疊、雙軸與柱上數字）；同時適用 `docs/plan/高不確定性預估工作原則.md`（實績與本庫基準分開畫；證據到哪，實線畫到哪）。共用程式 `tools/trend_charts/`（三層共用，本層不改）。
- **檔案**（都在 `wattonomics/trend/`）：`build_trend.py`（產生與核對）、`seed_actuals.csv`（公司模型歷史頁的季度資本支出實績，逐格登錄檔名、工作表、儲存格）、`<日期>_Wattonomics_Trend_v<基準版號>-t<序號>.xlsx`（趨勢活頁簿：`Trend_Charts`、`Trend` 兩張表）、`CURRENT`（指向現行趨勢活頁簿）。
- **資料權威**：基準活頁簿（`model/CURRENT` 指向的 xlsx）；具名範圍另與 `data/CURRENT_SNAPSHOT` 快照的 names 交叉比對，不同即停。趨勢活頁簿不是基準：不含公式、不新增具名範圍，基準版號不因趨勢圖而變動。
- **五張圖**：W1 市場上線 IT GW（P；`WIF_MktGW_YE_*`、`WIF_MktGW_YE_A_D0_SiteOnly_*`、`WIF_MktGW_Add_*`，2024–2032）｜W2 資金缺口（A；`WIF_Gap_NeedOwn_A_D0_*`、`WIF_Gap_NonAI_*`〔兩段相加＝`WIF_Gap_Need_A_D0_*`〕、`WIF_Gap_OCF_*`、`WIF_Gap_Short_A_D0_*`、`WIF_Gap_CumUnarranged_A_D0_*`，2026–2030）｜W3 季度資本支出實績對模型路徑（A；Microsoft、Alphabet、Amazon、Meta 四家 Q 頁單季實績合計，對 CapexGW「曆年資本支出」四家合計 ÷ 4）｜W4 資金來源結構（I；`WIF_Funding_<玩家>_<yyyy>_gross_ext_pct`，Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave）｜W5 錢花到哪裡（A；`WIF_Spend_it_sum_*`、`WIF_Spend_fac_sum_*`、`WIF_Spend_self_gen_*`，2024–2032）。
- **五張表（v2.0，2026-12-15；規格 v2.0「五張圖＋五張表」）**：頁首依序為導讀（README「導讀」列）→ 目錄 → W1–W5 → 表1–表5。表1 11 家玩家 2027 年逐家（年底 GW、AI／非 AI 資本支出、營業現金流、缺口、2025 年底現金、判讀；Interface `WIF_Gap_Player_*`、`WIF_PlayerGW_YE_*`、`WIF_Gap_PlayerCash_*`、`WIF_Gap_PlayerVerdict_*`）｜表2 需要的錢逐年拆解（2026–2030；需要合計 − 營業現金流 − 推得融資租賃＝當年尚需新融資，build 時逐年斷言）｜表3 各家最新一期資金來源實績（Funding 頁 E、J–M、O、R、W、AL 欄；標記取 FundRaw 採用列）｜表4 承重輸入與區間（輸入表 `data/inputs/in.csv`，逐格核對與基準 In 頁同值）｜表5 追蹤清單（四家 2026Q3 實績對本庫隱含 2026Q4＝CapexGW 2026 曆年 − 前三季實績；Oracle FY27Q1、CoreWeave 指引與在役 GW）。表上數字格另登錄於趨勢活頁簿的 `Trend_TableCells`（表號、列序、欄、值、算式〔＝／Σ／差／差:k〕、來源），`build_trend.py --verify` 逐格重讀來源、照算式重算並與重產結果比對。頁面端（`explorer/template.html`）另覆寫表卡樣式：頁面全域 th、td 靠右不換行的規則不套用到表卡，第一欄在窄螢幕橫向捲動時固定。
- **v1.1 版面與畫法**（Andy 2026-12-04；數值、來源、性質、標記沿用 v1.0，只有 W2 的「需要的錢」改成兩段）：
  - 一張圖一列，寬度同頁面內容欄（`.wrap`）；每張圖有「摘要」（≤120 字，實際寫在 80 字上下，寬 390px 的手機上三行內放得完）與折疊的「詳細說明與限制」（＝趨勢活頁簿的「圖說」）。標題用中性問句（W3 改為「大廠每季實際資本支出，和模型路徑差多少？」；實績高於路徑＝模型低估支出與資金需求，無關好壞）。
  - 摘要裡的數字只能是該圖 Trend 表某一點的顯示值（`trend_svg.fmt`）；例外逐一列在 `build_trend.py` 的 `SUMMARY_OTHER`（目前只有 W2 的「11」家）。走勢描述（哪幾年不足、哪幾家升降、何時見頂）在 `build()` 內對基準值斷言，不符即停；`--verify` 另查摘要數字與字數。
  - 各圖畫法：

    | 圖 | 左軸 | 右軸 | 圖上標數字 |
    |---|---|---|---|
    | W1 | 年新增＝柱（IT GW／年） | 年底上線兩條線（IT GW） | 柱每根；主路徑年底線 2025 年起每點（2024 年與柱上數字重疊，不標）；只計站點證據的線不標 |
    | W2 | 需要的錢＝堆疊柱（下段 AI 資料中心、上段非 AI）；營業現金流＝線 | 當年尚需新融資、累計尚未安排＝線 | 柱的兩段；右軸兩條線只標各自最高的一年；營業現金流不標 |
    | W3 | 四家季度實績＝柱；模型路徑＝線 | — | 柱每根；路徑每年一點（25Q1、26Q4、27Q4） |
    | W4 | 六家各一條線（倍） | — | 每家最新一點 |
    | W5 | IT 設備、廠房、自建發電＝堆疊柱 | — | 每段（自建發電一段太矮，共用程式自動略過） |
  - W2 的 AI／非 AI：活頁簿 Gap 頁本來就有兩個數——第 708 列「需要①：11 家 AI 資料中心資本支出」（`WIF_Gap_NeedOwn_A_D0_*`）與第 703 列「需要②：11 家非 AI 資本支出」（＝第 671 列，`WIF_Gap_NonAI_*`），第 709 列需要合計＝①＋②（`WIF_Gap_Need_A_D0_*`）。兩段同為 11 家、同為曆年，所以直接畫成堆疊柱，不另計算；`build()` 斷言 ①＋②＝合計。每點備註第一行寫「合計＝AI＋非 AI」與三個名稱。非 AI 的口徑：七家＝全公司曆年資本支出 − AI（AI 占比 ai_sh 是假設，只影響兩段怎麼分），SpaceX／xAI 取個股模型值，WhiteFiber、OpenAI、Anthropic 無模型值、以 0 計（`WIF_Gap_NonAIZeroCells_*`＝3，斷言）。序列順序把「非 AI」排在最後，讓前四個序列的顏色與 v1.0 相同（橘＝營業現金流、綠＝當年尚需新融資、紫＝累計尚未安排）。
  - 頁面端（`explorer/template.html`）對共用樣式的三個覆寫：SVG `overflow:visible`（軸單位文字靠外對齊，否則被裁）；堆疊柱內數字改用頁面文字色加底色描邊（基準柱是淡色，共用樣式的白字看不清）；寬 720px 以下摘要字級 13px。
- **固定做法**：
  - 圖上每一點只有三種來路：直接抄一個基準儲存格；直接抄或加總種子檔登錄的公司模型儲存格；為與季度實績同軸，把基準曆年值加總後 ÷ 4（標 Derived，備註以「算式：」開頭）。不另算成長率或比值；圖卡讀數是 Trend 表某一點的值。
  - 來源欄可機器讀回：`檔名｜名稱 WIF_…｜工作表!儲存格` 或 `檔名｜工作表!儲存格`，多格以「；」分隔。
  - 性質：活頁簿 Deploy、Gap、Spend 頁整列為基準，圖上一律畫基準（虛線、淡色虛框），2024–2025 也不當實績（市場 GW 來自站點觀測與第三方推估，不是公司公布值）。W3 的季度財報與法說值為實績（合計點的標記取成分中最弱者）。W4 逐點回 FundRaw 查分子各採用列的標記：全為 Verified → 實績／Verified；只含 Verified 與由財報換算的 Derived → 實績／Derived；含 Interested-party 或媒體報導列 → 自揭／Interested-party（空心點），備註列出分子組成、F# 編號與標記。本輪不畫第三方參照。
  - 輸出層無區間（規格第 3 節）：活頁簿沒有市場 GW、Gap、Spend 輸出層的低／高值，不在活頁簿外重算；不畫色帶，圖說寫明承重輸入是假設、未畫區間，各點備註列承重輸入與標記。
  - `WIF_Evidence_<yyyy>`（低／基準／高；2026–2030）是「該年新增 GW 有證據支撐的比例」，分母含主路徑年新增、覆蓋缺口與 W2，不是 GW 的區間，所以不畫成色帶；只寫進 W1 圖說與年新增各點的備註。圖說的定性描述由 `build_trend.py` 對基準值斷言，不符即停。
  - W3 實績口徑：Microsoft 公司口徑含融資租賃、Alphabet 購置不動產與設備、Amazon 現金淨額、Meta 含融資租賃本金。與 CapexGW 曆年路徑相比，Alphabet、Amazon、Meta 各年同口徑；Microsoft 只有 2026 年起同口徑，路徑的 FY2024、FY2025 取 In Y2（現金 PP&E；CapexGW 第 14 列「Y2（代入）」），所以 2025 年以前兩線的差距是 Microsoft 口徑差。W2 的「當年尚需新融資」＝需要 − 營業現金流 − 推得融資租賃（`WIF_Gap_FinLeaseSrc_*`，圖上未畫）。W5 的自建發電不在 Tokenomics 內，用 Wattonomics 自有參數（self_sh、self_gw、self_px）。Oracle（財年季與曆季差一個月）、CoreWeave 與 Nebius（歷史頁只有 2026 年季度）未納入。
- **更新流程**（基準升版、或每個財報季公司模型滾入新一季後）：
```bash
python3 wattonomics/trend/build_trend.py --reseed     # 公司模型升版或新增一季時：由各公司模型 dist 內現行 xlsx 重抄種子檔（列位與標籤不符即停；新增一季要先在 build_trend.py 的 QUARTERS、SEED_MAP 加欄）
python3 wattonomics/trend/build_trend.py              # 重產趨勢活頁簿並寫 CURRENT（改檔名日期與序號：build_trend.py 的 TREND_DATE、TREND_SEQ；repo 內只留現行檔，舊檔 `git rm`）
python3 tools/trend_charts/check_trend.py wattonomics/trend/$(cat wattonomics/trend/CURRENT) --json build/wattonomics_trend_check.json   # 須 0 ERROR
python3 wattonomics/trend/build_trend.py --verify     # 逐點對回基準與公司模型檔，並重產比對；不同即結束碼 1
python3 wattonomics/explorer/build_page.py wattonomics/data/explorer_vX.Y.json <out.html>   # 預設讀 trend/CURRENT；第三個參數可指定趨勢活頁簿
```
- 改版面後要截圖看：寬 1400 與寬 420 各一張，確認一張一列、柱上數字不重疊、左右軸刻度與單位都在、摘要三行內沒有被截斷（`.tb-sum` 的 scrollHeight 不大於 clientHeight）、詳細說明預設折疊。
- 發布前由未參與製作的代理逐點核對圖上數字與來源（規格第 5 節）。`資料至`超過 4 個月，圖卡自動顯示「已 N 個月未更新」。

## Excel 相容（2026-11-25 增訂；Andy 以 Excel 開檔發現）

模型以 LibreOffice 重算與核對，但 Andy 用 Excel 開檔，兩者有兩處行為不同，建置時須遵守：

- **比較式的運算元不得是邏輯值。** Excel 比較時邏輯值恆大於任何數字（`FALSE>0` 為 TRUE），LibreOffice 把 FALSE 當 0。`(條件)` 的結果要進比較或累加時，一律寫成 `(條件)*1`。v0.3.9 以前 CapexGW「已知值累計個數」首欄是邏輯值，Oracle、CoreWeave、Nebius 的補值列在 Excel 重算時變 #VALUE!，一路傳到 Deploy 主路徑（LibreOffice 看不到）。
- **單一公式不得超過 8,192 字元**（Excel 上限；超過者開檔時整格被移除）。`tools/check.py` 以 8,000 字元為界報錯。Checks G-K2 因此拆成逐家小計（該列 J 欄起），C 欄加總。
- 核對紀錄：`docs/verify/20261125_v0.3.9_Excel相容修正.md`。

## 原則

- **事實來源（依規則檔《範圍_AI供應鏈》v1.5 第 28 條修訂，Andy 2026-12-12）：** 輸入以 `data/inputs/in.csv` 為準。計算在搬家驗收通過之前仍以活頁簿公式為準（`builder/` 只產生公式頁與格式）；搬家後改為算式表加程式計算，Excel 只是成品或檢視。`builder/seed/` 只用於 v0.1 首建與各版新增列的定義。
- **輸入由 CSV 擁有（2026-12-12 起）：** `data/inputs/in.csv`（In 頁每個輸入列一列，照 In 頁欄位原樣攤開；欄位說明見 `tools/inputs_csv.py` 檔頭）。要改值直接改 CSV，builder 重建時讀它；活頁簿 In 頁是由它產生的檢視，手改不會被讀回。核對：`python3 wattonomics/tools/inputs_csv.py check <活頁簿>`。搬家驗收（v0.3.9）：由 CSV 建置並經 LibreOffice 重算後，全部儲存格的值、公式文字、具名範圍與舊建置路徑逐字相同；與 `model/` 現行檔只差 4 個記錄建置當下 commit 與快照雜湊的文字格（舊路徑重建也一樣差這 4 格），數值差異 0。現行 v0.3.9 活頁簿 In!A1 與 README 頁仍寫「由本活頁簿擁有」，下次升版改字。每列有標記（Verified／Interested-party／Analogy／Assumed／Derived／待證據）、來源 ID（Sources 頁）、口徑（IT／設施／未說明）。Assumed 與 Analogy 純量一律給低／基準／高。
- 單位（規劃書 r1，Requests R1 裁定）：主口徑 **IT GW＝TK GW（IT 關鍵電力）**；設施電力＝IT × TK `IF_FacilityGW`（基準 1.2，1.1–1.3）。公司標設施者 ÷ `IF_FacilityGW`；口徑未說明者基準取 IT 讀法，Players 另列設施讀法；Epoch 晶片功耗 × `k_chip2it`（[Analogy] 1.65／1.85／2.08）。
- 季報滾動（Q 段，v0.1.3 起）：新一季財報列附在 F_funding.csv 末尾，交未參與代理開原文核對（`evidence_raw/Q_review_<季>.md`）後才列入 `Q_TRUE`；同期間較舊或已含在新期間現金流量表內的列（例如上半年各列、期內個別發債）列入 `Q_SUPERSEDED`（採用＝0，保留作事件紀錄）；`BUCKET` 的 2026 期間標籤隨之改（例如 2026H1 → 9M2026）。
- 證據：只用 `evidence_raw/C_review.md` 判「屬實」或已更正的列；「錯誤」「無法核對」「未抽查」的站點列在 In T2 但納入＝0。
- 站點時程補證據（J 段，v0.1.5 起）：Epoch 站點時間線的增量只取 2027 年以後的點（相對該站 2026 年底最後一點；2026 年底仍＝觀測＋T2），每點須經未參與代理逐頁重開核對（`evidence_raw/J_review_2027.md`）；發電容量、供電合約、晶片／算力合約不算站點容量；公司層級目標只作對照。覆蓋率報告同時列「七家逐家以主路徑為上限」的覆蓋率（`docs/verify/20261031_v0.1.5_coverage.md` 第 1 節）。
- 電力證據路徑（K 段，v0.1.6 起）：T2「納入」＝2 的列為監理機關已核准、指定單一園區的供電合約（只計確定 MW），不入 Players／Pipeline，只進 `WIF_Coverage_Power_<yyyy>`（參考用，Checks 不以此判定）；未核准合約列納入＝0。K4 乙（Andy 2026-11-02 18:36；v0.2 起）：SiteOnly 2030–2032 年新增直接加總站點證據（不再用前年 × g），主路徑 2030–2032 仍＝前一年年底 × g；覆蓋率 2030–2032 因此＝站點證據 ÷ 主路徑。
- 資金缺口（Gap 頁，規劃 `docs/plan/20261031_主要玩家資金缺口_規劃.md`；Andy 2026-10-31 規格）：成本＝AI 資料中心資本支出＝新增 GW × 每 GW 建置成本（土地、廠房、設備；TK `IF_CapexTotal`，與 Spend 頁供應商營收同一套；Andy 2026-10-31 10:22），每 GW 只在擁有者計一次，大玩家之間的租賃不重複計算；資金來源＝全公司營業現金流（本業＋AI）；不扣股票買回與股利（Andy 2026-10-31 04:20：資金不夠時可能減少，寬容處理；另列備忘）；輸出自籌比、缺口與所需融資（股權、債務、租賃與表外合資），並與已觀測融資對比；判讀「OpenAI 型」（持續需要大規模融資）或「Anthropic 型」（數年後轉正）。互動頁以「整個市場當一間公司」畫逐年「需要多少錢 vs 錢從哪來」與尚需新融資（10:22）；只用基準，逐家表含「新增 GW」欄，合計＝逐年數字（Andy 11-02 15:13）。v0.2 起承租玩家只算 IT＋自付／融資租賃廠房（見固定規格「承租玩家只算 IT」）。
  - Andy 原話（2026-10-31）：04:13「他們大玩家之間的租賃什麼的，就不要重複計算到了」「營收賺的不只是 AI 帶來的營收，還有…他們的本業」；04:20「那個股票買回跟股利就先不要算好了，寬容一點。畢竟如果他們真的資金不夠的時候，有可能會減少股票買回跟股利」；10:22「依照我們…追蹤到這個市場總共要蓋幾 G 瓦的 data center，然後每座 data center 要花多少錢來判斷」「以建設 data center 所需要的土地、廠房、設備，所需要花的錢作為依據，這樣才可以跟對得上那些供應商的營收」「把整個市場當做一間公司，他要蓋那麼多的 data center，需要多少錢？然後目前錢準備夠了嗎？」
  - chat 端定案（v0.1.7）：(a) 已簽未起租租賃與表外合資承諾屬市場內部移轉，只列備忘，不作資金來源；主讀法「累計仍未安排」＝累計尚需 − 期初現金。(b) 玩家有營業現金流、但無 GW 證據致 AI 資本支出為 0 的年份，改用個股模型 AI 資本支出並標示。(c) 並列讀法 `*_ModelCapex`：七家 2027–2030 改用個股模型 AI 資本支出。(d) 模型無非 AI 拆分時，非 AI＝In Y2 資本支出（曆年化）×（1 − AI 占比），使七家需要量合計等於其資本支出。(e) 不扣買回與股利。(f) 玩家以自己的世代與晶片組合計每 GW 成本（與 CapexGW 由資本支出換算 GW 同一組成本，避免換算來回不一致）；r5（Andy 12:58）起市場其餘不進收支，只留參考列。
- 資金缺口的範圍（Andy 2026-10-31 12:58）：「我們的那個主要玩家其實就是不要放…中國公司」「就拿我們那十一家當做代表來計算就好了，這樣是比較單純一點」「但是呢，我們還是要保留中國還有其他廠商，因為他們的需求會影響到我們下游，例如 Siliconomics…還有更下面的個股的營收」「不然上面需求有寫那個其他，可是算現金流的時候又沒有，那其實也是很奇怪」。規則：Gap 收支只算 **11 家代表玩家（本專案覆蓋，不含中國）**——Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、Nebius、WhiteFiber、SpaceX／xAI、OpenAI、Anthropic；中國與其他廠商（其他新雲、主權 AI、OpenAI／Stargate SPV、企業學研）的需求保留在全市場 GW、Deploy、Spend 與 Gap 參考列（`WIF_Gap_MktRestMemo_<yyyy>`），供 Siliconomics 與個股讀取，不納入收支；v0.2 起只剩基準，情景比例 r 恆＝1（列保留以維持舊名）。互動頁（13:04）：區塊內只留一行 11 家占全市場比例。
- TK 或 Siliconomics 權威的量需要改值 → 停，寫進 Requests 頁。
- 三層對帳與更新原則（Andy 2026-10-31 11:18、12:43，於 AI半導體；算力收支 10-31 13:20 定稿採用）：原話節錄「整套体系从 Tokenomics 到 Wattonomics 到 Siliconomics 都用这样的做法…个别更新，然后交叉比对，然后再 sync」。三層分工：Tokenomics＝每 GW 成本與營收；Wattonomics＝全市場 GW 的收入與成本（基準層）；Siliconomics＝其上的零組件營收（原則上跟隨 Wattonomics）。規則：(1) 各層各自更新；(2) 每次升版對上一層與下一層跑對帳，逐年標「一致（容差內，預設 ±15%＝In `tolband`）／時差（對方尚未納入我方已送證據，附送件日期）／待診斷」；(3)「時差」必須對應一則已寄出的 `交流/` 證據送件，否則為「待診斷」；(4) 升版時在 `交流/` 註明已納入哪些對方送件；(5) 兩邊都更新後仍有落差 → 診斷錯在哪一方，錯的一方修正，涉及 Andy 觀點者交 Andy；(6) 公司公布實績優先於第三方估計，依賴方向不變（Tokenomics → Wattonomics → Siliconomics → 個股），反方向只送證據。Wattonomics 端：對 Tokenomics 是快照版本與係數一致檢查（Wattonomics 不重估每 GW 係數）；對 Siliconomics 用 Compare 頁與 `siliconomics/tools/r4_bridge.py` 的結果；Wattonomics 側殘差歸因用 `tools/r4_attrib.py`（讀 `model/CURRENT` 與 Siliconomics 側 r1 橋接活頁簿；輸出 `docs/verify/<日期>_R4_Wattonomics側歸因_r<n>.xlsx`，LibreOffice 重算；不改模型）。
- 下游只讀 Interface 的 `WIF_` 名稱（經快照）。
- 本 repo 為公開 repo：不放 Andy 的個人情境或先驗。

## 固定規格（Andy 2026-10-28；規劃書第 3、4 節；2026-11-02 增訂）

### 三層只給基準（Andy 2026-11-02）

- 原話（11-02 15:58）：「Tokenomics(1GW單位基準)，Wattonomics(tokoenomics的全市場版)及Siliconomics(Wattonomics的零部件版)都只要提供基準版的數據就好。情境只留在下游取用的個股。個股才根據自身狀況作情境分析與預估。Siliconomics對帳的時候，只對個股的基準情境加總。Tokenomics及Wattonomics也是照這個原則處理。」
- Wattonomics 基準＝公告時程＋已確認延遲（Pipeline 基準時點＝公告上線年月＋In T2 M 欄已確認延遲月）。v0.2 起需求 B、C 與延遲 D1、D2 的欄位、公式、Checks、`WIF_` 名稱（含 `WIF_ShippedNotOnline_*`、Gap 頁非基準衍生名稱、`WIF_Gap_PlayerCumGap_A_D1_*`）與 explorer 紀錄全部刪除。
- 名稱：新增無情境字樣別名 `WIF_MktGW_<YE|Avg|Add>_<yyyy>`；舊名 `*_A_D0_*` 同值保留（A_D0 為舊名，v0.3 刪；下游在讀）。Excel 標籤、README、Decisions 不寫需求代號，改「基準（公告時程＋已確認延遲）」（Andy 11-04 07:44）。保留三列名：Deploy「年新增 IT GW（毛額，未扣汰換〔汰換列 v0.2〕；不含新納入存量）」「年底上線 IT GW」、Compare「瓦帳 年新增 IT GW（淨；SiteOnly）」（AI半導體 `r4_bridge.py` 依列名讀取；B 欄改「基準」）。
- 資金缺口（Gap）、互動頁、判讀、累計只讀基準。

### 地位鏈與對帳方向（Andy 2026-11-02）

- 原話（11-02 16:22）：「3-nomics與個股的地位鏈應該是Tokenomics->Wattonomics->Siliconomics->覆蓋個股；對帳的時候則反過來: 覆蓋個股->Siliconomics->Wattonomics->Tokenomics。若對帳時差很大……則先用自己的數字，在較上游趕快更新後彼此對帳。」
- 地位鏈：Tokenomics → Wattonomics → Siliconomics → 覆蓋個股；對帳方向：覆蓋個股 → Siliconomics → Wattonomics → Tokenomics，只對基準情境加總。落差很大時各層先用自己的數字，較上游儘快更新後再對帳。

### 已確認延遲門檻（工作單 20261102 E12；判斷題，交 Andy，預設如下）

- 寫入基準（In T2 M 欄）的條件：**公司本身揭露，或兩家以上獨立可信媒體報導且公司未否認**；每筆須由未參與代理開原文核對（`evidence_raw/D_review_<日期>.md`），判「屬實」才寫入，並在 T2 P 欄填證據 ID、Q 欄填確認等級（Checks D-K2）。公司否認者（例：D#16 Oracle，Bloomberg 報導、Oracle 否認）只列 Delay 頁追蹤「報導、公司否認」，M＝0。公司公告時程本身屬 Interested-party。
- 逐站追蹤：Delay 頁與 `WIF_Delay_<玩家|Rest|Mkt>_<AnnGW|DelayedGW|AvgMo|Share>`；互動頁「延遲逐站追蹤」區塊。

### NVIDIA 資料中心營收對帳點（工作單 20261102 v0.1.9 F4–F8；Andy 2026-11-02 16:22）

- Compare 頁 F 節，2025–2027 逐年：(1) 上線年新增 IT GW（基準）→ (2) 出貨年 GW（上線年反推：出貨_t＝(1−L)·上線_t＋L·上線_t+1＋inv·(上線_t+1 − 上線_t)，L＝`lag_on` ÷ 12、inv＝`inv_on`）→ (3) 非 NVIDIA 占比（Players `nnv_mkt`，出貨年）→ (4) NVIDIA 出貨 GW → (5) 每 IT GW NVIDIA 內容（世代加權）→ (6) 隱含 NVIDIA 資料中心營收 → (7) NVIDIA 實績／指引（低、基準、高）→ (8) 比值與 `tolband` 判定 → (9) 反解所需每 GW 內容；另列 Siliconomics 欄（v0.2.2 起直接讀出貨年 `SIF_DeployGW_Base`，不再由 r1 上線值往返換算）。
- **2025 實績年依 C0 判讀（v0.3.6；Checks N-K0）**：已公布實績年份（2025）隱含 ÷ 實績超出 ±`tolband` 為 WARN（不是 INFO），說明欄「依協調規則 v1.4.3 C0：實績年份帶外須開對帳單」；2026 對帳點以曆年計、含 Q3 指引與 Q4 假設，Q1–Q2 純實績無法分開，不在 N-K0。v0.3.6 2025 比值 0.826（隱含 160.0 vs 實績 193.7），水準受非 NVIDIA 占比口徑影響，已開對帳單（Drive 02-AI供應鏈/對帳/）。
- **只並列、不校準**：基準數值不因對帳點改變；帶外標「待診斷」，各層先用自己的數字，上游（Tokenomics 每 GW 內容）先更新再對帳（Andy 11-02 16:22）。NVIDIA 公司指引（FY2028 年增約 70%）屬 Interested-party，只作對帳點，不入基準。
- (5) 的推導：Siliconomics `nvc_gb_tk`（20.84）＝TK `IF_GPUsPerGW` GB300 × Siliconomics `nv_content`（每顆 NVIDIA 內容，GB300）；H100、GB200 以同一 NVIDIA 占機架價比 × TK 各自機架價（Analogy）；VR200、Rubin Ultra 用 GB300 值〔Assumed；TK 無權威分世代值〕；markets/chip_bridge v0.2.2 Bridge 第 44 列（AI半導體產品，非 TK）的 VR200 拆分 23.47（2026 HBM 價）／21.85（2027 HBM 價、NVIDIA 吸收）只列備忘（`WIF_Recon_NV_*Memo*`）；Requests R7 請 Tokenomics 採用權威分世代值。
- 名稱 `WIF_Recon_NV_<ShipGW|NVGW|ContentPerGW|ImpliedRev|ActualRev|Ratio|ReqContent>_<2025–2027>`；Checks N-K1（INFO，不計入 ERROR／WARN）；v0.3.6 加 N-K0（2025 實績年，WARN）。互動頁不加此節。
- v0.2 方法修正（工作單 20261104 V4；2027 時差來源診斷「現在可做」）：(2) 七家與 xAI 直接用付款年 GW（CapexGW），其餘玩家逐家以上線年鏡像式反推；(3)(4) NVIDIA GW 逐家（各家非 NVIDIA 占比），中國 NVIDIA 占比 0（2025–2027 一致）；v0.3 Y2／Y3：每 GW 內容改讀 R7 `SIF_NVContentGW_*`；非 NVIDIA 占比改讀逐買方 `SIF_nvsh_*`（金額份額 s 換 GW 份額＝s ÷（s＋（1−s）÷ c），c＝非 NVIDIA ÷ NVIDIA 每 GW IT capex），取代殘差法。（以下為 v0.2.1 紀錄）v0.2.1 W1：非 NVIDIA 占比改殘差法——逐家值（In S5 覆寫、中國 1）維持，其餘玩家共用殘差＝（市場 GW 占比 × Σ 出貨 − 逐家值玩家非 NVIDIA 出貨）÷ 其餘出貨，市場 $ 占比先換 GW 占比，殘差 < 0 設 0 並 WARN；只用於對帳點，AI半導體 提供逐買方份額後改讀；新增 2026 校準係數 λ、所需內容成長（2027÷2026）、模型內容成長、校準後比值，**判定以成長比較**（`WIF_Recon_NV_<Calib_2026|ReqGrowth_2027|ContentGrowth_2027|CalibRatio_2027>`）；營收口徑內容（GB300 24.88、VR200 26.13，不含 scale-out）與黃仁勳每 GW（**晶片口徑，Andy 11-04**；÷ `k_chip2it` 換成每 IT GW）只列備忘。Requests R7 收件人改 AI半導體。

### 對帳鏈（每一環都是一列「左值、右值、比、容許帶、狀態」）

瓦帳的單位一律用 **TK GW＝IT 關鍵電力**，另列設施電力（× TK `IF_FacilityGW`，基準 1.2）；公司公布值逐筆標記 IT／設施／未說明（規劃書 r1）。

| 環 | 恆等式或比對 | 左側 | 右側 | 主要口徑陷阱 | 版本 |
|---|---|---|---|---|---|
| C0 | 市場總 GW ＝ Σ 主要玩家 GW ＋ 其他 | 由下而上加總（兩讀：含中國／不含中國） | 第三方總量（Epoch 設施 ÷ IF_FacilityGW；McKinsey 第二列；只作佐證） | 重複計算：OpenAI 在 Oracle／Microsoft／CoreWeave 的容量、Anthropic 在 Google／AWS 的容量。以「營運者 × 使用者」矩陣處理，列和＝欄和＝總量 | v0.1 |
| C1 | 玩家資本支出 ＝ Σ 世代 新增 GW × TK `IF_CapexTotal`（NonNV 乘持有比）＋ 非 AI 資本支出 ＋ 時間差 | 瓦帳推算 | 個股模型 | 建物比晶片早 12–24 個月入帳；融資租賃與表外 SPV；租用容量不在租用方資本支出 | v0.1 |
| C2 | 加速器顆數 ＝ Σ 平台 新增 GW × 每 GW 顆數 | 瓦帳推算 | Siliconomics Units | ASIC 每 GW 顆數 TK 尚無；出貨年 ≠ 上線年 | v0.2 |
| C3 | HBM 位元 ＝ 顆數 × 每顆 HBM | 由 C2 帶出 | markets/memory 供給 | 位元供給先於需求兩年鎖定 | v0.2 |
| C4 | 電廠 GW ＝ 設施 GW ＋ 備援；併網 ＋ 自建發電 ≥ 上線 GW | 瓦帳推算 | 電力公司大負載合約、併網佇列、自建電廠公告 | 併網是延遲的主要來源 | v0.3 |
| C5 | 發電機組 ＝ 自建發電 GW 與備援需求 | 瓦帳推算 | 燃氣渦輪、往復式機組、燃料電池、柴油備援廠商訂單與產能 | 訂單積壓 ≠ 年交付量 | v0.3 |
| C6 | 電源與散熱 ＝ 新增 GW × 每 GW 內容（Siliconomics） | 瓦帳推算 | 台達電、光寶科、奇鋐、雙鴻、Vertiv 等營收與指引 | 份額與單價 | v0.4 |
| C7 | AI 算力地圖個股：個股模型的 AI 子列 ≈ 瓦帳切片 × 份額 | 瓦帳切片 | 各個股模型 `segments.json` 的 AI 子列 | AI 只是官方分部下的子列 | v0.4 |

- 容許帶預設 ±15%（[Assumed]，In `tolband`）；雙方皆 [Verified] 才判「對得上／偏差」，否則標「證據不足」（附帶內／帶外）。超出容許帶時列出可能原因，不自動調參數。
- 推導方向：公司公告 GW 屬 [Interested-party]。瓦帳同時算兩條：(甲) 公告路徑；(乙) 實體可支撐路徑＝MIN（CoWoS→顆數→GW、HBM、併網、發電機組、變壓器）。主輸出是兩者差距與最先綁定的瓶頸，不以公告值反推參數。v0.1 只有 (甲)。

### 三層基準協調（v0.3.1）（工作單 20261114 Z2–Z7；規則 `docs/plan/三層基準協調規則.md` v1.1）

- **④ 覆蓋缺口（七家以外買方未入）兩讀法並列、不入基準**（Compare H1）：原值 1.84／4.81／8.28；實績下限讀法 0.06／3.03／7.36（(a) 七家多花改 10-Q 實績外推下限 0.06〔0–0.92〕）；扣 Oracle 重疊 0.77 讀法另列；每項列證據等級與升級觀察點；CoreWeave 項標「未取得」（不是 0）。輸入在 In S12（`g4_*`、`w2gap`）。
- **證據比例 `WIF_Evidence_<yyyy>`（2026–2030；Compare H2）**＝MIN(1,（站點證據年新增〔SiteOnly，等級 3，按上線年〕＋七家已公布資本支出實績支撐、超出該家站點證據的部分）÷（主路徑年新增＋④〔實績下限讀法基準〕＋W2））。七家實績：付款年比例＝`ev_actyr` 之前 1、當年＝年初至今實績（In `act26_<p>`）÷ 同口徑曆年路徑資本支出、之後 0，× 甲2 付款年 GW，再經 `lag_on`、`inv_on` 轉上線年。**不跨口徑相加金額**：Microsoft 含融資租賃、Meta 含融資租賃本金、Amazon 現金淨額、CoreWeave 公司口徑（應計）、Alphabet／Oracle／Nebius 現金；Oracle 財年錯開 1 個月。逐家取站點與實績較大者（不重複計入）；工作單字面讀法（相加）列為對照。2030 的 ④、W2 延續 2029（`gap_carry30`）。Checks E-K1：0–1。
- **證據比例區間（v0.3.6；檢核清單 A 節第 3 項；Andy 2026-11-16 22:22「我同意你的建议，然后去把它解决」）**：`WIF_Evidence_Lo_<yyyy>`、`WIF_Evidence_Hi_<yyyy>`（2026–2030；Compare H2 evlo、evlit 列），三者同分母。**低＝只計站點證據**（SiteOnly 分子 1 − W-1 假設部分；不計七家已公布資本支出實績支撐的部分）；**基準＝現行** `WIF_Evidence`（逐家取站點與實績較大者）；**高＝工作單字面讀法（相加）**（站點＋七家實績支撐全額、不去重），上限 1。Checks E-K2：低 ≤ 基準 ≤ 高（ERROR）。v0.3.6 值：2026 0.599／0.857／1.000、2027 0.435／0.472／0.630、2028–2030 低＝基準＝高（七家實績只撐到 2027 上線年）。**v0.3.7（C4a，[Assumed]）：2028、2029 改走分母 ④ 軸**——七家實績支撐在 2028 起為 0，分子軸塌縮；改以 H1 ④ 實績下限讀法的高／低（5.91／0.06 GW）當分母端點（Compare H2 `evden_lo`、`evden_hi`）：2028 0.454／0.518／0.545、2029 0.182／0.208／0.218；2026–27、2030 不變（2030 仍低＝基準＝高，列待 Andy 判斷）。
- **H3 改為參考（v0.3.6；規則 v1.4.3）**：逐年協調狀態的唯一權威是 Siliconomics `siliconomics/data/baseline_status.json`。build.py 建置時讀 `years.<年>.status／label` 與 `siliconomics.evidence_share` 寫入 In S14（`sil_bs_lab_<yyyy>`、`sil_bs_ev_<yyyy>`；Derived；SRC_GL_351；每次建置由 json 重寫、不讀 --base）；Compare H3 第一列「Siliconomics 權威狀態」讀之。csil 改讀 `sil_bs_ev_*`（取代過時的 In `sil_ev_*` 0.44／0／0／0／0，標停用）；cpw、cps、cfw、cfs、cst、cst67、clead、ctag 標「Wattonomics 側自評（參考，不作判定）」——自評未含規則 v1.3「區間跨線即待定」與 v1.4 連續法，與權威不同時以權威為準。
- **逐年協調狀態**（Compare H3；v0.3.6 起為 Wattonomics 側自評、只作參考）：甲／乙／丙只看證據比例，門檻 `coord_thr` 50%（首次判定；67% 對照）；Siliconomics 證據比例暫讀 In `sil_ev_<yyyy>`（AI半導體 橋接表），Siliconomics 自量後改讀其快照。覆蓋未補齊（`coord_cov_done`＝0，v0.3.2 前）時，丙與 Wattonomics 有證據的乙標「對帳中」，基準維持現值。舊「2028–29 只警示」的判定已取消。
- **調整後比值**（H4）：（年新增＋④＋W2）÷ `SIF_DeployGW_Base`，④ 兩讀法並列。**NVIDIA 對帳點（W-3）**：(5) 為每 IT GW NVIDIA 營收（R7 營收口徑，VR200 低 19.67／基準 26.13）；2027 對 NVIDIA 指引只作參照列、不作校準目標；2026 實績校準保留。**W-4**（H5）：五家資本支出與 Siliconomics 逐買方份額、自研顆數、S33 係數並排。
- **Z1 財報季證據**：`evidence_raw/Z1_earnings_20261114.md`（核對 `Z1_earnings_20261114_verify.md`：屬實 51、小誤 1、部分子項無法核對 6、錯誤 0）。入基準只有 IREN Childress Horizon 2–4（150 MW IT）延至 2027-01（T2 cp_neo_iren M＝1，公司自揭；`mw_neo` 2026 同步扣 150，已確認延遲只移動時點、不增加總量）；Nebius 新澤西、共置站點與 Microsoft 第三方容量量未揭露，只在 Delay 頁追蹤。CoreWeave（現金 23.558）、Nebius（現金 15.431）Q1–Q3 實績入證據比例（`z1_act_on`＝1）；未核對子項不入分子。

### 七家以外買方路徑（v0.3.2）（工作單 20261114 W-1；X1–X8；證據 `evidence_raw/20261114_W1/`）

- **取代 neo、sov 站點路徑**：新雲（其他新雲＝IREN、TeraWulf、Cipher、Hut 8、Nscale、Crusoe 等；**不含 CoreWeave、Nebius**，兩家仍在甲2 資本支出路徑，Compare I 節只作容量交叉檢核）與主權（中國以外）的 2026–2029 主路徑由 In T2 納入列推得；`mw_neo` 2026 輸入清空（原 1,150）。OEM（Dell、HPE、Supermicro、Lenovo）AI 伺服器營收與在手訂單只作交叉檢核列（Compare I 節線 3，不入基準）。
- **入基準的只有實績與已簽約（等級 1、2）及已確認站點（等級 3，只撐到上線年）**；計畫、目標、MOU、指引、媒體標題只入 Sens（Compare I 節 Sens(a)）。主權：只有已簽約站點入基準（E12）。2028–29 只有實績與已簽約撐住的部分入基準，其餘 [Assumed]＋區間；外部預測只入 Sens。
- **與七家去重（X2）**：先扣已公開的對七家合約（T2 納入＝0，改回 1 即還原；Compare I 節 Sens(b) 列還原量）；其餘未揭露客戶部分基準取 50%（`w1_und`，區間 0–100%，Compare I 節 Sens(c)）。Assumed 部分入主路徑但不算證據，自證據比例分子 1 扣除（Compare H2 `evw1u`）。**Anthropic 經 Fluidstack 租用（TeraWulf、Cipher、Hut 8；Google 擔保只是信用支持）算 Anthropic（七家以外）**；出租方與承租方同一批 MW 只算一次（以最終使用者計）。
- **口徑**：MW 未標口徑者基準取 IT 讀法；Crusoe 原文明寫 gross，× 0.66（Galaxy 526 MW IT ÷ 800 MW 毛電力，Analogy）換 IT；Abilene 為 OpenAI 站點全額扣除。
- **④ 的 (b3) 主權、(b4) 其他新雲與 Anthropic 夥伴：r1 改為「Assumed 點值入基準＋區間」（X6）**：新雲、主權每年基準年新增＝MAX（有證據撐住的年增量, 原 ④ Assumed 年增：主權 0.65〔0–2.71〕、新雲 0.80〔0–2.00〕），2027–2029 起算（2030 起由主路徑年增率延續）；證據部分先算、Assumed 只補差額；Assumed 部分入基準、不入證據比例分子、留在分母；b3、b4 自 ④ 合計移出避免分母重複；低＝只有證據、高＝原區間高；Players 維持站點（SiteOnly 不含 Assumed），補差額走 CapexGW 主路徑調整（與七家 甲2 同機制）。W2 維持；「NVIDIA 稱約占一半」查無直接引語，只作參照列。`coord_cov_done`＝1（覆蓋視為補齊）。
- **r1 其他**：CoreWeave 2026 年底至少 1.7 GW（2026Q3 在役 >1.7 GW，In `w1_crwv_q3`）；Mistral 96 MW 移 Sens；Lake Mariner CB-4／CB-5、Barber Lake 168、Abernathy 168 依原文入列；協調緩衝區 55%／45% 進公式（In `prev_ev_w_*`、`prev_ev_s_*`、`coord_enter`、`coord_buf_on`）；Compare I2 節 CoreWeave、Nebius 容量交叉檢核與 X2 去重可見性。Decisions GL01-101 至 GL01-106。
- **新名稱**（Interface K 節）：`WIF_W1_NeoAdd_<yyyy>`、`WIF_W1_SovAdd_<yyyy>`、`WIF_W1_Lo_<yyyy>`、`WIF_W1_Hi_<yyyy>`（2026–2029）、`WIF_W1_NeoAsm_<yyyy>`、`WIF_W1_SovAsm_<yyyy>`（Assumed 部分；r1）。Checks `E-W1`（T2 MW 與 S13 參數一致）、`E-W2`（基準內無七家使用者列）。Decisions GL01-93 至 GL01-100。

### 承租玩家只算 IT（Andy 2026-11-04；工作單 20261104 V1、V1b）

- 原話（11-04 08:06）：「要，這才是Oracle真正付出的資本開支，其他的改租賃->營業現金流降低這條線」；（11-04 08:21）融資租賃「處理上應該就要走資本開支那條線」。
- 承租玩家（Oracle、CoreWeave、Nebius）的甲2 每 GW 成本與 Gap AI 需要＝IT＋（1 − 承租比例 ×（1 − 融資租賃占比））× 廠房（In S9：`lease_<p>`、`finl_<p>`）。**融資租賃走資本支出線**：融資租賃廠房算承租方資本支出（會計擁有者），其金額為資金來源③（同 Funding「新增融資租賃」類，2026 起；`WIF_Gap_FinLeaseSrc_<yyyy>`）；營業租賃廠房歸**出租方**列（`WIF_Gap_LessorFacility_<yyyy>`；含在市場其餘參考列與 Spend 備忘，Spend 合計不變），不入 11 家收支。
- 營業現金流：個股模型已扣租金（Oracle v0.4.2 Thesis 第 57 列 → CF!55），不另扣；融資租賃部分加回租金中的本金＝Σ（2026 起融資租賃廠房上線年金額）÷ `lease_term`（直線法，Assumed 15–20 年；`WIF_Gap_FinLeasePrincipalAddback_<yyyy>`），利息留在營業現金流。融資租賃本金償還屬籌資活動、不在營業現金流；日後若改用財報實際營業現金流，須另扣融資租賃本金。

### 供給上限（v0.2.2；校準原則第 2 條）

- v0.3 起主檢查：Deploy 毛額年新增 ≤ `SIF_CapOnlineGW_Base`（可支撐新增上線 IT GW，毛額；Checks X4-K1）；以下成本等值比較改為第二口徑（X4-K2）。
- 基準 GW＝需求側錨點，但不得超過供給產能（Andy 11-04）。Compare G 節：Wattonomics 出貨年 GW（全市場一律以上線年新增鏡像反推；F2 對七家與 xAI 則用付款年，若 G 節也改用付款年，2026 headroom 為 6.4%）× 成本等值係數（Wattonomics 每 IT GW IT capex ÷ `SIF_ITCapexPerGW`）對 `SIF_CapGW_Base`，逐年 headroom；超過時 Checks X4-K1 WARN。只檢查，不自動截斷（判斷題，預設不截斷）。限制：2026 年上限等於 Siliconomics 自己的需求（CapHead 0、HBM 利用率 1.0），2026 年只是與 Siliconomics 需求對帳，不是獨立的供給檢驗；成本等值係數以 $ 占比當 GW 權重、市場含中國而上限多半不含，兩項都使 Wattonomics 偏高（保守方向），各讀法下 2026 headroom 介於 6%–18%。

### 汰換（v0.2；工作單 20261104 V7）

- Deploy 主路徑汰換 IT GW＝t − `life_ret` 年的裝機量（年新增毛額）＋新納入存量攤提（v0.2.1 W2：2023 年底存量與 2024–2025 新納入存量平均攤到認列年與前 5 年共 6 個年份，即攤到認列年前後到期；站點或 In 有年份資料者以資料為準）；壽命 6 年〔TK 折舊年限〕，Assumed 5–7；世代別依該年 Players 世代組合與非 NVIDIA 占比。淨新增＝毛額 − 汰換（`WIF_MktGW_Retire_<yyyy>`、`WIF_MktGW_AddNet_<yyyy>`）。既有毛額列不改值、列名不變；R4 比較讀淨額或毛額由 AI半導體 決定。

### 已刪的情境（v0.2）

- 需求情景 A／B／C 與基建延遲情景 D0／D1／D2 的定義紀錄見 v0.1.9 版 README（git 歷史）；v0.2 起只剩基準（GL01-67）。延遲只以「已確認延遲」進基準（上節門檻），逐站追蹤見 Delay 頁。

## 頁面

| 頁 | 內容 |
|---|---|
| README | 命題、驅動 → 推導圖、頁面、版本 |
| In | S 純量（單位換算、容許帶、lag_bldg、g_lt、延遲 D1／D2、玩家最新觀測、合約與租賃、NonNV 覆寫、財年月）；Y 年度（玩家年底 MW、個股資本支出、非 AI 資本支出、使用者總量、第三方總量、世代組合）；T1 營運者→使用者分攤；T2 園區管線；v0.1.8：S7 Wattonomics 自有參數 `lag_on`（4.5 月；3–6）、`inv_on`（0.10；0.05–0.20）、`oth_gmult`（1；0–1.5）；T2 M 欄改稱「已確認延遲月」（進基準），新增 P 欄（延遲證據 ID）、Q 欄（確認等級／追蹤狀態）；v0.1.9：頁尾 S8（NVIDIA 資料中心營收 `nv_dc_cy25`、`nv_dc_cy26`、FY2027 共識 `nv_fy27_tot`、FY2028 指引年增 `nv_fy28_g`、資料中心占比 `nv_dc_sh`；Siliconomics r1 上線值 `sil_r1_on`），既有列位不動 |
| TK_In、SIL_In | 鏡像（綠字） |
| Players | 玩家 × 年 IT GW（甲：公告路徑；輸入→晶片換算→觀測→內插→園區延伸），低／高、年平均、年新增、新納入存量、設施 GW；規則見 Decisions GL01-03 |
| Matrix | 營運者 × 使用者（2025–2027 年底；In T1 逐筆分配），無揭露者在未分配欄 |
| Pipeline | 園區＋未分園區殘差；基準時點＝公告＋已確認延遲（In T2 M 欄）；v0.2 刪除 D1／D2 欄位與矩陣（欄位重排：N 基準上線年、O 有效納入、P 已確保電力） |
| Delay（v0.1.8） | 延遲逐站追蹤：逐家（11 家＋其餘＋全市場）公告上線 GW（T2 有效納入、公告上線年 ≥ 2026）、已確認延遲 GW、平均延遲月（IT GW 加權）、延遲占比；明細（T2 有延遲證據或 M＞0 的園區）；無 T2 列的候選追蹤表（D#16、D#19）；`WIF_Delay_*` |
| CapexGW | 甲2：七家資本支出（個股模型 annualEstimates／指引）× AI 占比（`ai_sh` 0.75／0.85／0.95，Amazon 0.68）÷ TK `IF_CapexTotal`（世代加權，NonNV × 持有比；建物提前 `lag_bldg`）＝年新增 IT GW；敏感度列；v0.1.8：七家改讀 In Y9（缺年用 Y2，標代入），t−1、t−2 缺值代入（缺 t−2 用 t−1、兩者皆缺用當年），付款年經 `lag_on`、`inv_on` 轉上線年，2026 起進主路徑；另列 xAI（SpaceX 模型 AI 資本支出 ÷ Gap 同式每 GW；E8）與其他（隨市場成長；E9），主路徑調整 2026–2029 |
| Deploy | 基準（主路徑、SiteOnly）；主路徑 2030–32 年底 GW 年增率由 2029 線性收斂到 `g_lt`（0.10，0.05–0.15）；SiteOnly 2030–32 直接加總站點證據（K4 乙）；v0.2 汰換列（世代別）與淨新增列；覆蓋率自 2026 起計算 |
| C0、C1、Compare | 對帳與並列；C1 七家 2027 起標「同源（不對帳）」，C1b 廣義口徑（資本支出含融資租賃＋尚未起租變化；Microsoft 改列營業租賃問題）；Compare 含 xAI 宣稱（不入主路徑）、AI 占比、lag 敏感度；v0.1.8 起「同源」自 2026 起（含 xAI）；v0.1.9：F 節 NVIDIA 資料中心營收對帳點（見固定規格） |
| Funding、FundRaw | 玩家 × 期間（2024、2025、2026 最新）營業現金流、資本支出（現金／含融資租賃）、自由現金流、債（公司債、定期貸款、GPU 擔保債、私募信貸）、淨負債變化、新增融資租賃、尚未起租、表外合資、股權、供應商融資、買回＋股利；資金來源比例兩種口徑：【支付順序】內部→租賃→股權→債→其餘（外部資金排在營業現金流之後，營業現金流足以支付時外部比例為 0）；【總額】期間外部資金全額（發債＋定期貸款＋GPU 債＋私募信貸＋新增融資租賃＋表外合資＋股權）÷ 資本支出，與營業現金流 ÷ 資本支出並列（可合計 > 100%）；互動頁預設總額口徑；循環融資 17 條。只用 G 段判屬實或已更正列 |
| Gap（v0.1.7） | 資金缺口（v0.2：承租玩家只算 IT＋自付／融資租賃廠房、出租方列、來源③融資租賃、營業現金流本金加回）：每 IT GW 建置成本（IT＝Spend 同式、廠房＝CapexGW 同式；土地、建築、配電、冷卻、發電機、IT 等項目展開）；玩家層 11 家代表玩家（本專案覆蓋，不含中國）× 2024–2030：AI 資料中心資本支出（新增 GW × 每 GW，擁有者口徑，廠房提前 `lag_bldg`）、非 AI 資本支出、營業現金流（個股模型基準，In Y9）、自籌比、缺口、買回＋股利備忘、已觀測融資與推算尚需、判讀；「11 家代表玩家當一間公司」（基準；v0.2 起情境已刪）：需要兩層（11 家 AI、11 家非 AI）、來源兩層（營業現金流、已觀測外部融資 2024–2025）、尚需新融資、累計尚需與累計仍未安排（扣期初現金；承諾只列備忘）；市場其餘只留一列參考；無 GW 證據的玩家年份改用個股模型 AI 資本支出；並列讀法「七家依個股模型資本支出」、判讀；敏感度 M1（每 GW 用市場平均）。判斷題 G1–G6 見 Decisions GL01-25 至 GL01-38 |
| Facility | 每 IT GW 廠房 12.67（TK）拆分：配電、備援發電機（1.6 × 1.0）、UPS、冷卻、建築、人工設計、其他專業服務、網路消防、土地、殘差；自建發電另列（1.44 GW × 1.6 $M/MW，× 自建比例 0.10／0.20／0.35）；主變 2.0 GVA 為判斷值；市場層＝主路徑年新增 × 每 GW |
| SegIn、Spend | AI半導體 次產業「GB300 對照 ÷ IT」比例鏡像；年 × 項目市場金額（IT 8 項＋廠房＋自建發電） |
| Interface | v0.2：`WIF_MktGW_<YE|Avg|Add>_<yyyy>`（新別名）、`WIF_MktGW_<Retire|AddNet>_<yyyy>`、`WIF_Gap_<LessorFacility|FinLeaseSrc|FinLeasePrincipalAddback>_<yyyy>`、`WIF_Recon_NV_<Calib|ReqGrowth|ContentGrowth|CalibRatio>_<yyyy>`；非基準名稱已刪。以下為 v0.1.x 紀錄：`WIF_Coverage_<yyyy>`；`WIF_Spend_<項目>_<yyyy>`、`WIF_Facility_<項目>_<yyyy>`、`WIF_Funding_<玩家>_<期間>_<項目>`；`WIF_MktGW_YE／Avg／Add_<A|B|C>_<D0|D1|D2>_<yyyy>`、`WIF_ShippedNotOnline_<A|B|C>_<D1|D2>_<yyyy>`、`WIF_PlayerGW_YE_<player>_<yyyy>`（主路徑），同名加 `_SiteOnly` 後綴＝只有 甲；2024–2032；v0.1.7 起 `WIF_Gap_*`（2024–2030）：`WIF_Gap_PerGW_<yyyy>`、`WIF_Gap_Item_<項目>_<yyyy>`、`WIF_Gap_Need／NeedOwn／Short／MktAdd／Ratio／Share11_<A|B|C>_<D0|D1|D2>_<yyyy>`、`WIF_Gap_CumNeed／CumUnarranged_<s>_<D>_<yyyy>`（2026–2030；仍未安排＝累計尚需 − 期初現金）、`*_MemoInclCommitted`（再扣承諾，只作備忘）、並列讀法 `*_ModelCapex_*`（七家 2027–2030 依個股模型 AI 資本支出）、`WIF_Gap_Fallback(Cells)_<yyyy>`（無 GW 證據的模型值替代）、`WIF_Gap_NonAI／OCF／Buyback／OCFMissing_<yyyy>`、`WIF_Gap_ExtObs_<yyyy>`（2024–2025）、`WIF_Gap_OpenCash`、`WIF_Gap_Committed`、`WIF_Gap_ExtObs2026Memo`、`WIF_Gap_BufferCum`、`WIF_Gap_Verdict(_ModelCapex)_<s>_<D>`（文字）、`WIF_Gap_MktRestMemo_<yyyy>`、`WIF_Gap_PlayerCumGap_A_D1_<player>`、`WIF_Gap_CumUnarranged_M1_<s>_<D>_<yyyy>`、`WIF_Gap_Player_<player>_<yyyy>_<OCF|CapexAI|CapexNonAI|Gap|SelfFund|Buyback|CapexAIModel|CapexAIGW|CapexAIMC>`、`WIF_Gap_PlayerCash／PlayerCommitted／PlayerVerdict_<player>`；v0.1.8：`WIF_Gap_Player_<player>_<yyyy>_AddGW`、`WIF_Gap_Add11_<yyyy>`（＝Σ逐家）、`WIF_Delay_<玩家|Rest|Mkt>_<AnnGW|DelayedGW|AvgMo|Share>`；v0.1.9：`WIF_Recon_NV_<項>_<2025–2027>`（21 名）與備忘 `WIF_Recon_NV_<ContentMemoCB26|RatioMemoCB26|ContentMemoCB27|RatioMemoCB27>_<yyyy>`（12 名）；非基準名稱說明欄標〔停用，v0.2 刪〕 |
| Checks | 錯誤格 0、Matrix 列和＝欄和＝總量、Pipeline D0＝Players（0.01 GW）、殘差恆等、延遲單調、In 標記與來源、`WGOV_Errors`＝0；v0.1.8：K17b（主路徑上線年新增 < 0，WARN）、G-K2 改（2026 起、含 xAI）、G-K11（Σ逐家 AddGW＝Add11）、D-K1–D-K3（Delay 恆等、M＞0 須有屬實證據、基準時點）；v0.1.9：N-K1（INFO 類，NVIDIA 對帳點 2026 比值是否在 ±tolband 內；不計入 ERROR／WARN）；v0.2：刪 K3、K6 延遲參數、K9、K18、K19、G-K3c；新增 C-K1（七家園區年底存量 vs 甲2 年底，WARN）、R-K1（汰換恆等式）；K8 改 OK |
| Decisions、DB_Evidence、Sources、Requests | v0.3.6：GL01-117 至 GL01-122、SRC_GL_351（baseline_status.json）、SRC_GL_349 重複列刪除、SRC_GL_070／317／319／320 改指現行檔；決策（GL01-01 起）、證據、來源 ID、對 TK／Siliconomics 的請求；v0.1.9：GL01-55 至 GL01-61、DB_Evidence N#1、SRC_GL_331–333、Requests R7 |

## 版本紀錄（摘要；完整見活頁簿 README 頁）

- v0.3.7（2026-11-18）：由 #650 拆出的 PR 甲（草稿、待 Andy 確認；Siliconomics 快照仍固定 v0.19）。只含 C4a：2028–29 證據比例區間改走分母 ④ 軸 [Assumed]。**既有 `WIF_` 名稱 4 個變動（`WIF_Evidence_Lo／Hi_2028、2029`）、0 新增／刪除**；部署與市場 GW、Spend、Gap、NVIDIA 對帳點不變。C4b（xAI 前一年存量）連動 Gap 頁，另案 v0.3.8。報告 `docs/verify/20261118_v0.3.7_build.md`；Decisions GL01-123。
- v0.3.8（2026-11-19）：上游換讀 Siliconomics v0.22（原固定 v0.19；Andy 2026-11-19 13:43「其他照預設。」、15:04「按預設繼續進行。」）。沒有改任何輸入與公式；既有 `WIF_` 510 個改值、0 個新增或刪除：年新增 IT GW 2027 25.50 → 25.68、2028 29.31 → 29.47；證據比例 2027 0.472 → 0.469、2028 0.518 → 0.515（2028 低值 0.4522，離 0.45 剩 0.002）；NVIDIA 資料中心營收對帳點 2025 0.826 → 1.017（Checks N-K0 轉 OK；原因是 Siliconomics 每 GW NVIDIA 內容改認列口徑，不是本庫 GW 被驗證）、2026 0.998、2027 0.834；Gap 逐年缺口變動 0.01% 以內。原定佔用 v0.3.8 的 C4b（xAI 前一年存量，草稿 #658）改排 v0.3.9。Decisions GL01-124；報告 `docs/verify/20261119_v0.3.8_build.md`；影響分析 `docs/reports/20261118_三層對帳/watt-v038-impact/`。
- v0.3.9（2026-11-19；Andy 19:29 決定合併）：C4b——In `mw_xai` 2023＝0、2024＝300 MW（SpaceX 424B4），xAI 2025 新納入存量 0.8 → 年新增 0.5（2024 年新增 0.3）。既有 `WIF_` 122 個改值、0 新增、0 刪除；部署與市場 GW 只動 2024–2025；NVIDIA 對帳點 2025 年 1.017 → 1.080；Gap 頁 xAI AI 資本支出 2024 10.18 → 21.60、2025 25.18 → 38.19（GW 推算口徑；424B4 實際 5.633／12.727；修法選項待 Andy）。原草稿 #658（當時版號 v0.3.8）以新版為底重做。Decisions GL01-125；報告 `docs/verify/20261119_v0.3.9_build.md`。 **H1（同日 19:16 Andy 選定）**：Gap 頁 2024–2025 AI 資本支出主讀法改讀實績——七家讀 CapexGW「曆年 AI 資本支出」，xAI 讀 424B4 現金口徑 5.633／12.727（In S15）；GW 推算保留為並列讀法 A；`WIF_Gap_*` 2024–25 年 66 個改值，2026 年起不變；開關 `WO_OFF=H1`。H1b（19:29）：xAI 同兩年非 AI 資本支出補 424B4 Space＋Connectivity 5.530／8.010，再改 16 個 `WIF_Gap_*`。Decisions GL01-126。
- v0.4.0（2026-12-16；Andy 決定卡選「改基準點值」）：2029、2030 年主路徑年新增 IT GW 扣「政治與融資折減」。In 頁 S16 新增四個比例（Assumed，附低／高）：四大雲端 2029 年 10%（−5%～20%）、2030 年 5%（−10%～15%）；靠融資的買方（Oracle、OpenAI、xAI、CoreWeave、Nebius、WhiteFiber、其他新雲、主權、Anthropic）兩年各 15%（0～40%）。年新增 2029 年 29.57 → 26.63（區間 23.0–30.5）、2030 年 29.86 → 28.01（區間 24.6–31.6）；2028 年以前與 2031–32 年年新增不變；年底上線 2030 年 159.4 → 154.7；支出合計 2029 年 1480 → 1334、2030 年 1495 → 1402（十億美元）。中國、「其他」與 SiteOnly 不折減；g 與 2031–32 年走未折減鏈。新名稱 `WIF_MktGW_AddPolLo_<年>`、`WIF_MktGW_AddPolHi_<年>`（區間）。既有列位不動（新列都在 CapexGW、Deploy 頁尾）。已知限制：Gap 頁付款年資本支出金額仍讀個股模型，不隨 GW 折減；折減幅度是假設，證據比例上升只因分母變小。同輪：協調橋接 `siliconomics/docs/reports/20261216_協調橋接_v0.4.0.xlsx`、狀態檔重匯（換算值 2028 年 28.27 → 26.93、2029 年 28.48 → 26.16 GW；Siliconomics 基準未改，另案處理）；直接讀本快照的 ABB v0.1.3、Vertiv v0.1.3、高力 v0.1.1 重建；趨勢活頁簿 v0.4.0-t1。報告 `docs/reports/20261216_新增GW是否下修_2028至2030年_v1.0.html`、建置紀錄 `docs/verify/20261216_v0.4.0_build.md`；Decisions GL01-127。
- v0.3.6（2026-11-16）：檢核清單 A 節修補，依據 **Andy 2026-11-16 22:22「我同意你的建议，然后去把它解决」**；Wattonomics 單層 PR。報告 `docs/verify/20261116_v0.3.6_build.md`；Decisions GL01-117 至 GL01-122。**既有 `WIF_` 名稱 0 變動（基準 GW、`WIF_MktGW_Add_2026–2030` 不變）**；新增 10 名（`WIF_Evidence_Lo_<yyyy>`、`WIF_Evidence_Hi_<yyyy>`，2026–2030）。
  - ① 上游換讀：Siliconomics 改讀 main 現行 v0.19（CURRENT_SNAPSHOT，不再 `--sil-snapshot` 固定 v0.18；v0.19 只改 2029 年 `*_Base`，只影響 Compare／Checks 並列值，例如 `SIF_DeployGW_Base` 2029 51.12 → 42.70、X4-K1 headroom 2029 43% → 37%）；Tokenomics 改讀 v22.0（`tools/tokenomics/import_tokenomics.py` 自 Tokenomics main 79f6b30 抽 `data/tokenomics_snapshot_v22.0.json`；本庫讀的 23 名與 v21.10 逐值相同）。
  - ② Checks N-K0（2025 實績年 NVIDIA 對帳點帶外 WARN；協調規則 v1.4.3 C0）；Compare F (8) 說明改為「2025 為實績年，依 C0 判讀；水準受非 NVIDIA 占比口徑影響，已開對帳單」。
  - ③ `WIF_Evidence_Lo／Hi`（見固定規格「三層基準協調」）與 Checks E-K2。
  - ④ Compare H3 改為參考，權威狀態改讀 `siliconomics/data/baseline_status.json`（In S14）。
  - ⑤ 小項：Sources 第 46 列 SRC_GL_349（`campus_v0.3.2_add.json` 種子來源，與第 74 列 v0.3.5 改號說明列同 ID 同路徑）刪除；SRC_GL_317／319／320 改指 WhiteFiber v0.4.2、OpenAI v0_6_6、Anthropic v0_2_3（`import_gap_models.py --only oai,ant,wyfi` 重取，In Y9 值逐值相同，`--refresh-y9-only oai,ant,wyfi`；種子 `builder/seed/gap_models_v0.3.6.json`）；SRC_GL_070（`mw_wyfi`、`nnv_wyfi`、`fye_wyfi`）原寫 `whitefiber/company.json`（已移 `legacy_v02/`）→ 改指 `whitefiber/legacy_v02/company.json`（數值實際出處；`edits/v0.3.6_In_edits.csv` 更正說明欄）。現行 WhiteFiber v0.4.2 的 2026／2027 年底 MW 為 14.5／35（`mw_wyfi` 14.574／16.548），本版不改值，列下版待辦。
  - ⑥ 「AI 投資地圖」改稱「AI 算力地圖」（Andy 2026-11-16 22:06；英文名、repo 路徑 `markets/invest_map` 與網址不變）：build.py、`tools/export_snapshot.py`、本 README、`explorer/README.md`（歷史敘述保留原名並加註）。
  - 檔案：v0.3.5 xlsx、explorer 移 `model/archive/`、`data/archive/`（repo 內無程式以路徑讀取）；**v0.3.5 快照留 `data/`**：`coreweave/build_coreweave.py`、`nebius/build_nebius.py`、`whitefiber/build_whitefiber.py` 以路徑讀 `wattonomics_snapshot_v0.3.5.json`，各家改指後再移 archive。v0.3.2 檔照 v0.3.3 節說明留原位。
  - 未做（下版）：加速器占比校準；G3b 88 列（年度／分攤列 Assumed、Analogy）補區間；`mw_wyfi` 對齊 WhiteFiber v0.4.2。

- v0.3.5（2026-11-15）：依據 **Andy 2026-11-15 19:15「合并并发布。照预设」**（v0.3.4 報告 §6 判斷題全部照建議預設）。Siliconomics 固定 v0.18、Tokenomics v21.10 不變。報告 `docs/verify/20261115_v0.3.5_build.md`；Decisions GL01-110 至 GL01-116（GL01-110 為選項 B）。
  - ① Gap 主讀法改付款年實際花費（主控決定採選項 B，落實 Andy 同意的 ① 原意）：七家與 xAI 2026 起 Gap AI 資本支出＝CapexGW 曆年（付款年）AI 資本支出金額，廠房提前款在 B 年不另計（不重複）；2024–2025 與 WhiteFiber、OpenAI、Anthropic＝GW 推算。並列欄：選項 A 付款年 GW × 每 GW（`WIF_Gap_Player_<p>_<yyyy>_CapexAIPayGW`）、上線年回推（`_CapexAIOnline`）、`_AddGWPay`；`AddGW`（上線年）不變。Checks G-K12（OK）：七家＋xAI（主讀法 − 上線年）＝（付款年資本支出 − 上線年）逐年相同，2026–2028＝136.5／170.2／69.8（v0.3.4 報告九家 137.0／170.7／70.1，殘差只來自 WhiteFiber）。更正 v0.3.4 報告：選項 A 並非「與 CapexGW 輸入自洽」（CapexGW 的 GW 換算用前兩年廠房款，Gap 又前瞻加廠房，A 只補回約 75%／49%／10%）。B 年（2026–2030）七家非 AI＝CapexGW 曆年資本支出 − B 主讀法 AI，使 AI＋非 AI＝公司合計（Checks G-K13，OK）。2024–2025 仍用 A（廠房提前款按付款年 GW，有同一平移偏差；不進累計）。11 家尚需新融資（`WIF_Gap_Short_A_D0`）2026–2028：34.6／192.6／160.9 → 184.5／394.8／256.3；累計仍未安排 2028：−142.8 → ＋304.6。市場其餘參考列改為市場上線年 GW 推算 − 11 家上線年並列（同口徑），2026＝274.6。
  - ② OpenAI、Anthropic 營業現金流不加回自有資本支出（`gocf_oai`＝F06、`gocf_ant`＝F07）：OpenAI 2026–2030 −19.4／−86.0／−89.9／−77.6／−61.9 → −39.4／−116.0／−134.9／−137.6／−131.9；Anthropic F03 皆 0，變動來自模型 v0_1_9 → v0_2_2（7.03 → 10.32 等）。
  - ③ 期初現金觀測（FundRaw F#276–278，公司 Q4／FY2025 財報新聞稿）：CoreWeave 3.161（舊 3.127＋有價證券 0.034）、Nebius 3.6781（同值）、WhiteFiber 0.1144（不在 Funding 玩家表，仍讀 In 同值）。
  - ④ X2：Nscale→Microsoft Texas 240（2026-12，自 2026Q3 分期、細節未揭露）、Narvik 230（2027-12）、Sines 增量 200（2027-09，Epoch）納入 0→1、記在出租方（查無直接證據；兩處 MW 口徑未說明，依規則取 IT 讀法，若為設施電力約高估 17%）；IREN→Microsoft 維持 0：推論（未經公司證實）——財務長只說第三方容量交付延遲，The Information 引未具名消息指 Microsoft 資本支出缺口與 IREN 延遲有關，「融資租賃起租才入資本支出」是轉述文作者的解釋。neo 年新增 2026 0.231 → 0.471、2027 0.800 → 1.173；市場年新增 2026 19.044 → 19.294、2027 25.112 → 25.501。Sens(b) 移除三列；Checks E-W2 排除三列。In 更正表 `edits/v0.3.5_In_edits.csv`。風險與查證觸發：若推論成立，同一會計處理可能也適用於 Nscale（0.67 GW 會重複）與 CoreWeave、Nebius 對 Microsoft 容量；若不成立則 IREN 200 MW 漏計；IREN 下一份 10-K／10-Q 或 Microsoft FY2027 10-K（2027-07）揭露後重判。Sources：W-1 證據由 SRC_GL_346 改號 349（原與 SpaceX 撞號），Nscale 另開 350。
  - ⑤ Microsoft 列承租玩家：`lease_msft` 0（0–1.0；推不出可信值，基準 0）、`finl_msft` 0.721（0.443–0.844；10-Q 租賃附註原文，高值的 FY2026 各季數為二手）；CapexGW 新敏感度列 `s_leasehi`（Microsoft 2026 付款年 3.081 → 3.931 GW）。 風險：Microsoft 2026-07 起新租約改營業租賃，基準 0 可能低估 Microsoft GW；查證觸發：Microsoft FY2027 10-K（2027-07）租賃附註。
  - ⑥ 11 家 In Y9 全部重取：Meta v0.2.1（情境 B 第 53 列）、Oracle v0.5.2（表頭第 17 列、情境 B 第 55 列）列位修正；`MODEL_OVERRIDE` 清空（Anthropic 讀 v0_2_2）；`build.py --refresh-y9`。七家資本支出值不變；營業現金流 Meta +0.2%～+3.5%、Oracle −1.2%～−5.8%；變動 >15% 只有 OpenAI（②）與 Anthropic（模型改版）。
  - ⑦ CoreWeave 2026 資本支出維持應計；Gap 加備忘列「現金口徑差額」＝37.736 − 30.644＝7.09（In `capcash26_crwv`；不進缺口）。
  - 檔案：v0.3.4 xlsx、快照、explorer 移 archive；v0.3.2 快照與 xlsx 維持原位。

- v0.3.4（2026-11-15）：工程修正（R 線兩張對帳單結案後排入；依三層基準協調規則 C5 屬既有設計，不是因對帳單改值）——`tools/import_gap_models.py` 的 crwv、nbis、wyfi 原讀「各期收支」頁，CoreWeave v5.0、Nebius v0.6、WhiteFiber v0.4 起已無此頁，改讀：資本支出＝Thesis 情境 B「資本支出合計（公司口徑；Q4 起模型）」（Nebius、CoreWeave 第 66 列、WhiteFiber 第 70 列）；營業現金流＝CF 情境 B 第 47 列「營運現金流」；期初現金：新版模型無 2025-12-31 列（模型無此列），沿用前一種子值，CF 第 51 列 2026-09-30 值只列說明；非 AI、買回＋股利：模型無此列。新增 `extra` 核對（第二頁的區塊標題與表頭），不符即停。種子 `builder/seed/gap_models_v0.3.4.json`（`--only crwv,nbis,wyfi --from gap_models_v0.2.1.json`）；`build.py --refresh-y9-only crwv,nbis,wyfi --sil-snapshot siliconomics_snapshot_v0.18.json`（Siliconomics 固定 v0.18，同 v0.3.3；Tokenomics v21.10 不變）。gcap_nbis FY2026–2030 26.046／27.597／29.149／29.149／37.692 → 24.185／31.989／32.962／33.338／31.459。市場年新增 2026–2030 19.060／25.000／29.198／29.469／29.781 → 19.044／25.112／29.311／29.569／29.885；既有 `WIF_` 549 名變動、新增 0、刪除 0；Checks ERROR 0、WARN 8（不變）。其他 8 家 Y9 未重取（Meta、Oracle 現行模型列位已變，Anthropic 覆寫路徑已不存在，另案）。v0.3.3 xlsx、快照、explorer 移 archive（repo 內無程式以路徑讀取）；v0.3.2 快照與 xlsx 維持原位。另附診斷（只出報告、不改基準）：Gap 頁以上線年 GW 回推 AI 資本支出，在擴張年低估當年資金需求（9 家合計 2026／2027／2028 低估 137／171／70）；Microsoft 2026 新增 GW 對公司口頭年化 4.0 GW 為部分解釋；neocloud 歸屬可能漏計 IREN、Nscale 對 Microsoft 容量。Decisions GL01-109。報告 `docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md`（附同名 xlsx 底稿）。

- v0.3.3（2026-11-15）：對帳單 `02-AI供應鏈/對帳/20261115_對帳單_SpaceX_xAI2025年底算力實績對Wattonomics.md`（C0 實績對帳「對帳中」）——In `mw_xai` 2025 年底空白 → 800 MW（SpaceX 424B4 Nameplate Compute Draw 2025-12-31 0.8 GW；Interested-party：公司自訂 KPI、法定文件揭露的期末值；IT 口徑；`SRC_GL_346`），C113 未說明 → IT（數值不變）。xai 2025 年底 0.5698（Epoch chip_xai 308 MW × k_chip2it 1.85）→ 0.8，2026 起年底同加 0.2302；市場年底 2025 +0.230、2026 +0.223；年新增 2026–2030 −0.007～−0.017（「其他」隨市場成長率回饋）；`WIF_Evidence_2026` 0.866 → 0.854，協調狀態不變。只改 Wattonomics 一層；Siliconomics 固定 v0.18（`--sil-snapshot`，與 v0.3.2 相同）。v0.3.2 快照留在 `data/`（多個個股 build 以路徑讀取，下游改指後再移 archive）。**v0.3.2 xlsx 暫留 `model/`**：`amazon/extract_wattonomics_c0.py`、`microsoft/extract_wattonomics_c0.py`（第 20 行寫死路徑）與 `meta/build_meta.py` 出處文字（約第 1523 行）引用 `wattonomics/model/20261114_Wattonomics_v0.3.2.xlsx`，待各家改指 v0.3.3 後再移 archive；`model/CURRENT` 仍指 v0.3.3。其他讀者（隨 CURRENT 自動換讀、不受移檔影響）：`anthropic/builder/a13.py`、`openai/builder/p7.py`、`minimax/coord_pl.py`、`zhipu/builder/z5.py` 動態讀 `data/CURRENT_SNAPSHOT`；`wattonomics/tools/r4_attrib.py`、`siliconomics/tools/r4_bridge.py` 讀 `model/CURRENT`。待辦：本版 Siliconomics 固定讀 v0.18，下次 Wattonomics 升版換讀 v0.19（main 現行）。Decisions GL01-108。報告 `docs/verify/20261115_v0.3.3_build.md`。

- 2026-11-05（不改版）：`tools/import_gap_models.py` 的 Anthropic `MODEL_OVERRIDE` 改指 `anthropic/dist/20261104_Anthropic收支模型_v0_1_9.xlsx`（#327 已移除 v0_1_8）；重跑 `--only ant` 與 `builder/seed/gap_models_v0.2.1.json` 逐項相同（Funding F07／F03 2026–2030 與 v0.1.8 逐位相同，只有 file／commit 欄不同），種子與成品不重建。

- v0.3.2（2026-11-14）：W-1 七家以外買方路徑——新雲與主權主路徑改由 T2 納入列推得（先扣對七家合約、未揭露客戶 × 50%、Anthropic 經 Fluidstack 算七家以外、Crusoe gross × 0.66）；OEM 交叉檢核；④ 的 (b3)(b4) 改 0；證據比例分子扣 Assumed 部分；`coord_cov_done`＝1。報告 `docs/verify/20261114_v0.3.2_build.md`。

- v0.3.1（2026-11-14）：三層基準協調規則 v1.1 落地——④ 兩讀法（Z2）、SIL v0.18 與逐年協調狀態、調整後比值、W-3、W-4（Z3）、`WIF_Evidence_2026–2030`（Z4）、Z5 個股模型 2028–29 推法查核、Z1 證據已核對（IREN H2–4 延遲入基準：2026 年底 −0.156、2027 年新增 +0.156，2027 起年底與 v0.3 相同）。報告 `docs/verify/20261114_v0.3.1_build.md`。

- v0.3（2026-11-05）：Siliconomics v0.13.1、Tokenomics v21.10（Y1）；R7 分世代內容（Y2）；逐買方 NVIDIA 份額（Y3）；供給上限主檢查改可支撐上線 GW（Y4）。基準 GW 不變。報告 `docs/verify/20261105_v0.3_build.md`。

- v0.2.2（2026-11-04）：Siliconomics 改讀 v0.13 `*_Base`（X1）；Deploy 不乘 Siliconomics 顆數係數（X2，地位鏈）；Compare F3 改讀 Siliconomics 出貨年（X3）；供給上限檢查 Compare G 節與 Checks X4-K1（X4，只檢查不截斷）。基準 GW 不變。報告 `docs/verify/20261104_v0.2.2_build.md`。

- v0.2.1（2026-11-04）：W1 對帳點非 NVIDIA 殘差法、W2 新納入存量汰換攤提、W3 Oracle 三園區 Epoch IT 容量、W4 Anthropic v0.1.8；基準 GW 不變。工作單 `docs/workorders/20261104_Wattonomics_v0.2.1.md`；報告 `docs/verify/20261104_v0.2.1_build.md`；R4 r4。

- v0.2（2026-11-04）：承租玩家只算 IT＋融資租賃走資本支出線（V1、V1b）、Oracle AI 占比讀個股模型拆分（V2）、Oracle 2028 園區分期與 Shackelford 1,400 MW IT（V3）、NVIDIA 對帳點方法修正（V4）、刪停用情境（V5）、K4 乙（V6）、汰換列（V7）、Tokenomics 快照 v21.9（V8）。工作單 `docs/workorders/20261104_Wattonomics_v0.2.md`；報告 `docs/verify/20261104_v0.2_build.md`；R4 r3 `docs/verify/20261104_R4_Wattonomics側歸因_r3.md`。

- v0.1.9（2026-11-02）：NVIDIA 資料中心營收對帳點與小修（工作單 `20261102_Wattonomics_v0.1.9_NVIDIA對帳點與小修.md`）——Compare 新節 F（2025–2027；只並列、不校準）與 Siliconomics r1 欄（r1 淨額、Wattonomics 毛額）；In 頁尾 S8；SIL_In 加 `nv_content`；新名稱 `WIF_Recon_NV_*` 33 名（含備忘 12 名）；Checks N-K1（INFO）；Requests R7（Tokenomics：每 IT GW NVIDIA 內容分世代）；核對意見 D1–D3 修正（GL01-19 文字、`tools/export_explorer.py` 資本支出說明與 `capex_gw` 的 `basis: "付款年"`、Pipeline D1／D2 輔助矩陣標題〔停用，v0.2 刪〕）。對帳點比值 2025／2026／2027＝0.911／0.939／0.653（2027 帶外，待診斷）。既有 `WIF_` 變動 0。報告 `docs/verify/20261102_v0.1.9_build.md`。
- v0.1.8（2026-11-02）：基準化與上游更新（工作單 `20261102_Wattonomics_v0.1.8_基準化與上游更新.md`）——三層只給基準：基準＝公告時程＋已確認延遲，其餘情境標停用（v0.2 已刪）；主路徑 2026 起七家一律甲2（讀 In Y9，缺年 Y2 代入；付款年經 `lag_on`、`inv_on` 轉上線年；t−1、t−2 缺值代入），xAI 2026 起以 SpaceX 模型 AI 資本支出推得，「其他（企業、學研）」2026 起隨市場成長；Y9 重取（Anthropic v0.1.7 自建＝0）；新頁 Delay 與 `WIF_Delay_*`；新名稱 `WIF_Gap_Player_<p>_<yyyy>_AddGW`、`WIF_Gap_Add11_<yyyy>`；已確認延遲本版 0 筆（待未參與代理核對）。基準年新增 2026–2030＝19.06／25.67／29.13／27.73／27.88 GW（v0.1.7：12.52／23.96／26.92／27.66／28.07）。既有 `WIF_` 1,613 名變動、新增 136 名。報告 `docs/verify/20261102_v0.1.8_build.md`；R4 r2 `docs/verify/20261102_R4_Wattonomics側歸因_r2.md`。
- v0.1.7（2026-10-31）：新增 Gap 頁（資金缺口）與互動頁「整個市場當一間公司」區塊（需求、延遲選擇器正下方）；In 新節 Y9（12 家個股模型基準值，`tools/import_gap_models.py`）；`WIF_Gap_*` 1,823 個新名稱（r5：11 家代表玩家）；Checks G-K1–G-K10；Gap 未改動任何既有 `WIF_` 名稱。另合併 Amazon、Meta 2026Q3 10-Q 證據（F#258–275，Q_review 第五節；F#77 由 F#258 取代），因此既有名稱只有 `WIF_Funding_amzn_2026_lnc` 變動（137.214 → 164.922）。報告 `docs/verify/20261031_v0.1.7_gap.md`。
- v0.1.6（2026-10-31）：K 段 2028H2–2032 證據、`WIF_Coverage_Power_<yyyy>`。
