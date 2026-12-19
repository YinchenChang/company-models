# software_ai/omnicom/ — Omnicom（OMC）個股模型 v0.1（原型 L＋A：人力服務費＋媒體量佣金與自營媒體）

**本版未做事前驗證**（依專案負責人指示）。2025-11-26 Omnicom 完成併購 Interpublic（IPG），本版以合併後的 FY2026 為基期。

**建置：** `bash software_ai/omnicom/make_v01.sh`（`SENS=1` 重跑敏感度與反解；`WD=<暫存目錄>` 指定暫存與 LibreOffice 設定檔位置，`JOBS=1` 敏感度並行數；`VDATE` 成品日，預設 20261219）。成品 `dist/20261219_Omnicom個股模型_v0.1.xlsx`／`.html`。投資建議、目標價與各數字見成品 README 頁與 HTML（由公式組字，本檔不手寫）。

**資料：** 輸入值在 `data/inputs/in.csv`（一個輸入一列：名稱、值、單位、來源標記、低與高、來源、日期、說明），計算由 `build_omnicom.py` 產生的公式執行；xlsx 只是成品。現價、匯率與無風險利率在建置時經 `software_ai/data/tools/px.py` 讀 `data/px/closes_<日期>.csv`（Yahoo Finance（GitHub Actions））與 `data/market_params_<日期>.json`，不寫死。

**版本表（由建置成品產生，不手寫）：**

<!-- version-table: dist/20261219_Omnicom個股模型_v0.1.xlsx -->
| 項目 | v0.1 |
|---|---|
| 現價 | 86.29 |
| DCF 目標價 | 140.14 |
| Comparable（P/S 主腿）目標價 | 51.83 |
| 加權目標價（上檔空間） | 95.99（+11.2%） |
| 投資建議 | 中立 |
| 收支關卡 A／B／C（FY2027–FY2031，US$M） | 11,171.0／9,959.5／7,779.7 |
<!-- /version-table -->

**命題：** 生成式 AI 讓創意與製作的人力變少，客戶也可能把工作收回自製，或直接用 Meta、Google 的 AI 投放工具（看空）；合併 IPG 後的規模與資料（Acxiom 身分資料、Omni 平台、Flywheel 電商）則可能讓 Omnicom 拿到更多自營媒體與商務毛額（看多）。本模型要回答：現價隱含哪一種結果。

## 與樣板的差異

結構樣板為 `software_ai/accenture/`（原型 L：按人力計價）。Omnicom 與 Accenture 的差別在營收恆等式多了一條媒體量的腿（`software_ai/unit_economics` 原型 A；做法參考 `software_ai/cyberagent/` 的廣告代理）：

- **營收恆等式：** 核心營收＝人力服務費（labor-based fees：人力 × 工時 × 時薪）＋自營媒體與商務毛額（principal media 與製作，以第三方服務成本 ×（1＋加成）表示；媒體量佣金與自營媒體差價都在這一腿）＋代墊費用（按成本轉嫁，零毛利）。
  - 時薪由 FY2026 人力服務營收、員工數（約 120,000 人，10-K）與假設工時反推（Derived）。
  - 加成 `k_pm` 為 Assumed；公司未揭露自營媒體毛利率。
- **AI 淨效果有五項（淨營收口徑）：** 新服務增量（rl0 × n）、定價侵蝕（rl0 × a ×（1−r））、客戶自製與平台自助流失（rl0 × d）、媒體與商務淨增量（rm0 × u × k ÷（1＋k））、推論成本（Tokenomics 任務 5 市場價）。
  - 前四項的情境分化見 In 頁 `a32`、`r`、`n32`、`d32`、`u32`。
  - Accenture 只有新專案、侵蝕與推論成本三項。
- **業務線：** 只有單一報告分部，四個代理網路合併為一個報告分部（10-Q Segment Reporting）。營收依公司揭露的五大業務線呈現。
  - 五大業務線為 Integrated Media、Advertising、Health、Public Relations、Experiential & Other；FY2026 另列已處分與待售業務。
  - Integrated Media 含全部自營媒體毛額，另加人力服務與代墊的一部分，這部分的比例以 FY2026 校準。其餘四線按 2026 前三季核心營收比例分配。
- **Comparable：** 主腿為 P/S（同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 股數）。
  - 同業為 WPP、Publicis、Dentsu、Havas。WPP 擇倫敦普通股（`WPP_L`，便士），TTM 營收換成便士；不用美國 ADR，因為 1 ADR＝5 股且需換匯。
  - 各家 P/S 分母都是毛額營收，但毛額對淨營收的差距不同，口徑只近似可比。WPP 2026 前三季毛額 9,647 對淨營收 7,156 百萬英鎊。
  - EV／EBIT 同業列不放：各家攤銷與重組口徑差異大。

## IPG 併購的處理

- **可比基期：** FY2025 報告數只含 IPG 一個月（2025-11-26 完成），不可比。
  - Seg 頁 FY2025 用公司自編的 OMC＋IPG 合併核心營收（2025 前三季 16,459.9 百萬美元，扣處分與待售）。這是算術加總，未依 S-X Article 11 編製，標記 Interested-party。
  - 2025 第四季合併核心營收 6,338.1 取自 Q3 2026 簡報 p.33（同為公司自編算術加總）；FY2025 可比基期合計 22,798.0。
- **FY2026：** 等於前三季實績加第四季估計。
  - 營收為核心加已處分與待售業務：前三季 1,606.8，第四季估 300。FY2027 起假設處分完成、只剩核心。
  - 成本：薪資、第三方服務與代墊按第四季核心營收比例估；辦公室、銷管與折舊按前三季平均季額估。
  - DCF 只計全年 FCFF 減前三季已實現。前三季營運資金流出 2,315 百萬美元，第四季季節性回流。
- **合併綜效：** 公司目標 2026／2027／2028 為 900／1,300／1,500 百萬美元（Interested-party）。
  - 本模型把 2026 的 900 視為已在 2026 前三季成本率內。
  - 2027 起只計增量的 `syn_r`（基準 0.75，Assumed，0.5–1.0）。
- **整合費用：**
  - FY2026：前三季重組與整合 275.7，加第四季估 100，減處分淨利益 72.5。
  - FY2027／FY2028：公司估達成費用 100／50。
- **股數增加：**
  - 換 IPG 發行 124,352,188 股，對價 8,893.5 百萬美元。
  - 之後 ASR 25 億美元，2026-05 結算時另收 7.5M 股；2026 前三季回購共 3,210 百萬美元。
  - 2026-10-20 流通 272.8M 股。評價股數加 PRSU 與認股權庫藏股法。

## 已知限制與未取得

- **rel_mult 歷史序列：** 未取得。StockAnalysis 季度比率頁本次經權限擋下，`raw/OMC.txt`、`WPP_L`、`PUB`、`DENTSU`、`HAVAS` 都未建立。
  - `out/omnicom.json` 只有 gaps，依規格第 2 節第 6 條用 1.00，列為承重輸入（cm_adj 0.75–1.25，Assumed）。
  - Sens 另列「cm_adj＝本公司現行 P/S ÷ 同業中位」對照案。
- **其他未取得：** Beta 第二來源、賣方共識 EPS 與目標價、自營媒體毛利率、AI 相關營收、員工計費工時。詳見 `data/research_omnicom.md`。
- **Dentsu 股數：** 取第三方研究報告值（259.6M），非公司公告。

## 檔案

- `build_omnicom.py`：建置程式。
- `sens_omnicom.py`：敏感度與反解，整本重算。
- `gen_html_json.py`、`segments.json`、`html.json`、`display_check.json`、`make_v01.sh`。
- `data/`：
  - 輸入表 `inputs/in.csv`；
  - 研究包 `research_omnicom.md`；
  - 事實總帳 `facts_omnicom.csv`；
  - Tokenomics 快照 `tokenomics_snapshot_v22.0.json`；
  - 敏感度與反解結果 `sens_v01_20261219.json`、`rev_solve_v01.json`。
- `dist/`：成品。
