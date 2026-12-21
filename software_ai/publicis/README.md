# software_ai/publicis/ — Publicis Groupe（PUB）個股模型 v0.1（原型 L＋D：人力服務費＋資料與平台收費）

**本版未做事前驗證。** 公司以半年報為主（6 月、12 月），另有季營收公告。FY2026 以上半年實際加下半年估計組成；資產負債表日為 2026-06-30。LiveRamp 於 2026 年第四季併入。

**建置：** `bash software_ai/publicis/make_v01.sh`。
- `SENS=1`：重跑敏感度與反解。
- `WD=<暫存目錄>`：指定暫存與 LibreOffice 設定檔位置。
- `JOBS=1`：敏感度並行數。
- `VDATE`：成品日，預設 20261221。

成品為 `dist/20261221_Publicis個股模型_v0.1.xlsx` 與同名 `.html`。投資建議、目標價與各數字以成品 README 頁與 HTML 為準（由公式組字）；本檔的數字只是摘錄。

**資料：**
- 輸入值在 `data/inputs/in.csv`，一個輸入一列：名稱、值、單位、來源標記、低與高、來源、日期、說明。
- 計算由 `build_publicis.py` 產生的公式執行；xlsx 只是成品。
- 事實帳在 `data/facts_publicis.csv`，研究包在 `data/research_publicis.md`。
- 現價、匯率與無風險利率在建置時經 `software_ai/data/tools/px.py` 讀入，不寫死：
  - 現價讀 `data/px/closes_20261218.csv`，代號 PUB（PUB.PA）；2026-12-18 收盤 101.70 歐元，與 `markets/invest_map/data/closes_extra_20261221_b2.csv` 相同。
  - 無風險利率經 `px.rf("FR")` 讀 `data/market_params_20261218.json`。
- 改輸入：改 in.csv 後重跑 make。新增輸入時先改 builder，再以 `TEXTDB_INPUTS_EXPORT=1` 匯出。

**版本表（由建置成品產生，不手寫）：**

<!-- version-table: dist/20261221_Publicis個股模型_v0.1.xlsx -->
| 項目 | v0.1 |
|---|---|
| 現價 | 101.70 |
| DCF 目標價 | 130.48 |
| Comparable（P/S 主腿）目標價 | 94.53 |
| 加權目標價（上檔空間） | 112.50（+10.6%） |
| 投資建議 | 中立 |
| 收支關卡 A／B／C（FY2026–FY2030，EUR M） | 3,511.0／2,936.0／1,974.8 |
<!-- /version-table -->

## 命題與核心問題

1. **對上投資主軸。** Publicis 在軟體地圖「廣告代理與行銷服務」次產業，本庫判斷 AI 方向為「分歧」；對照同次產業、方向「侵蝕」、評中立的 Omnicom。
   - AI 會壓縮廣告製作與媒體採購的人力工時，按工時計費的收入因此被侵蝕。
   - Publicis 的 Epsilon（第一方資料與身分辨識，2026 年第四季再併入 LiveRamp）與 Sapient（科技顧問）占比較高，有機會把收費從按人力轉成資料與平台費 [Assumed]。
   - 業務組成依 Q3 2026 公告：Connected Media 約 62%、Intelligent Creativity 約 25%、Technology 約 13%（Interested-party）。
   - **核心問題：** 淨營收有機成長能否持續領先同業？AI 取代人力之後，利潤率是升還是降？
2. **市場怎麼定價、與模型的營運現實差在哪。**
   - 現價約為 EV/EBITA 9.6 倍，隱含 FY2032 營收口徑營業利益率 11.3%。
   - 模型情境 B 為 14.1%。淨營收口徑的營業利益率由 FY2026 的 18.3% 只微升到 FY2032 的 18.5%。
   - 也就是說，模型假設 AI 省下的人力大部分讓價給客戶 [Assumed]，沒有假設利益率擴張。
   - 情境 B 的 FY2032 AI 淨效果為 −0.88 十億歐元（A +0.86、C −3.75）。
   - 市場的價格（推論）等於把 Publicis 當成與同業一起被侵蝕的代理商。差距取決於 Connected Media 的成長，以及資料平台的利益率能否守住 [Assumed]。
3. **上檔空間。**
   - 現金流折現上檔約 +28%。
   - 同業比較約 −7%：同業 P/S 中位僅 0.59 倍，本公司歷史相對倍數 2.02 倍。
   - 兩法加權後目標價 112.50 歐元，上檔 +10.6%，評等中立。
   - 要升為買進，相對倍數需要到 2.65 以上，高於敏感度高案 2.61。

## 與樣板（omnicom）的差異

- **原型 L＋D。** 淨營收（NR）＝ Connected Media ＋ Intelligent Creativity ＋ Technology ＋ LiveRamp；營收＝NR＋代墊（pass-through）。
  - 三業務線的金額依 Q3 2026 占比 62／25／13 分攤（Derived）。公司不揭露各線金額與利益率。
- **半年報處理比照 teleperformance。** FY2026＝H1 實際＋H2 估計；資產負債表日 2026-06-30；DCF 的 FY2026 取全年 FCFF 減上半年已實現。
- **公司指引口徑。** 營業利潤率以淨營收為分母（公司指引口徑）；反向 DCF 另列營收口徑。
- **租賃。** FCFF 扣除租賃付款；租賃負債（2,142 百萬歐元）不計入負債，避免重複扣除。
- **收支關卡依工作單取 FY2026–FY2030。** omnicom 取 FY2027–FY2031。
- **貨幣為歐元。** 美元數字（LiveRamp）以 fxu＝1.15 換算（Assumed，區間另列）。

## LiveRamp 併購的處理

- 每股 38.50 美元，企業價值 2,167 百萬美元；2026-11-03 前完成交割。來源為新聞稿轉載，屬 Interested-party。
- LiveRamp 近四季營收 847 百萬美元，FY2026 GAAP 營業利益 83.5 百萬美元，股票薪酬 83.0 百萬美元（SEC XBRL，Verified）。
- 模型處理：
  - FY2026 H2 現金流出企業價值。
  - FY2026 併入約 2 個月營收，之後全年併入。成長率 lr_g 與利益率 lr_om 為 Assumed。
  - 收購價分攤與交割日匯率尚未公布，因此商譽與無形資產攤銷未分列。
- FY2027 起併購支出設為 0，視為價值中性（Assumed）。敏感度另做年 700 百萬歐元一案。

## 同業與相對倍數

**同業組在看結果前固定**為 OMC、WPP_L、DENTSU、HAVAS，四家都在收盤檔內。

- **Omnicom：** 全球最大、同次產業。
- **WPP：** 歐洲最大、業務組成最接近。
- **電通 Dentsu：** 第三大、日本以外業務占比高。
- **Havas：** 歐洲、2024 年自 Vivendi 分拆。

**排除：**
- Stagwell、S4 Capital：不在收盤檔內。
- Accenture Song、IBM iX：沒有單獨掛牌。
- Interpublic：已併入 Omnicom。

**相對倍數 rel_mult：**
- 以 relmult_hist 同基準讀數為基準，新增 `software_ai/data/relmult_hist/companies.d/publicis.json`，產生 `out/publicis.json`。
- 基準為半年點幾何平均 2.0246（Derived）；有效點數依覆蓋規則符合。
- 敏感度：低 1.011、高 2.606。
- 對照案：
  - 重估前中位 1.208（2021-12～2023-06 的 4 個半年點）；
  - 現行 P/S 比 2.379；
  - 規格退路值 1.00。
- 前瞻版本只作敏感度，不作基準。
- 同業 P/S 由 `make_peer_ps_batch.py --date 20261218 --company publicis` 產生 `peer_ps.d/20261218/publicis.csv`。
  - 中位 0.5915（OMC 0.951、WPP_L 0.330、DENTSU 0.587、HAVAS 0.596）。
  - 本公司 P/S 1.407。

## 承重輸入

1. **cm_adj（相對倍數，Derived）。** 用重估前中位時目標價 −17%，用退路值時 −21%，取高案時 +12%。
2. **cs（客戶留存的省工比例，Assumed）。** 取高案時 +8%。反解：cs 降到 0.14 時，目標價等於現價（在設定區間 0.3–1 之外）。
3. **g_cm（Connected Media 成長，Assumed／Interested-party 指引推導）。** ±7%。
   - 次要承重：w_dcf（現金流折現權重）±6%、β 取高案 −7%（單一來源 0.64）、ronic_sp 取低案 −8%。

## 敏感度結果

- 共 88 案（各輸入低高兩案，加上相對倍數對照案與兩個組合案 `te_lo+cm_lo`、`cs_hi+u_hi`）。**改變評等的有 0 案。**
- 上檔最大的一案是 cm_adj 高案，目標價 126.05，上檔 +23.9%，仍未達 +25%。
- 下檔最大的一案是退路值，目標價 88.61，上檔 −12.9%，仍在中立範圍。

## 已知限制與資料缺口

以下未取得或未公布。已試過的來源列在 `data/research_publicis.md`。

- 或有對價（earn-out）與買斷承諾負債：未列入負債。
- 各業務線的營收與利益率金額；Epsilon、Sapient 的單獨數字；AI 營收（簡報標示不清）。
- β 第二來源；IFRS 每股盈餘共識。
- LiveRamp 收購價分攤與交割日匯率。
- 本公司 P/S 的股數用 2025-12-31 數。
- 歐元兌美元 2026-12-18 為 1.073，低於公司指引基準 1.161；匯兌對淨營收的影響未入模型。
- 模型 FY2026 營運資金前自由現金流 1,822 百萬歐元，低於公司指引約 2,200。差在非現金加回與稅款時點；模型偏保守（見 Recon 頁）。
- 無風險利率 4.52%（px.rf("FR")，Interested-party）。

## 決策紀錄

- 收支關卡期間依工作單取 FY2026–FY2030（情境 B）。三情境皆通過，不觸發「收支不足」。
- 未加論點關卡：評等完全由模型上檔決定。
- 租賃負債不計入負債，因為 FCFF 已扣租賃付款。
- FY2027 起併購支出為 0（價值中性）；敏感度另列年 700 百萬歐元。
- 相對倍數依半年點覆蓋規則採 relmult_hist 讀數 2.02，不用退路值 1.00。退路值列為對照案。
- FY2026 自由現金流與指引的差距保留，不調整假設去貼合指引，只在 Recon 頁註明。
- Q 頁「H1＋Q3 對 9M」差 1 百萬歐元屬進位差，改為對照列，不列入檢核。

## 檔案

- `build_publicis.py`：產生活頁簿（README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources）。
- `sens_publicis.py`：敏感度與反解，輸出 `data/sens_v01_20261221.json`、`data/rev_solve_v01.json`。
- `check_publicis.py`：本模型檢查。
  - 錯誤值、engine 重算、in.csv 對 In 頁；
  - 獨立重算 ke、WACC、淨現金、同業中位、DCF、目標價、上檔、關卡與評等；
  - README 內容與禁用字。
- `gen_html_json.py`、`display_check.json`、`html.json`：成品 HTML。
- `make_v01.sh`：建置腳本。
- `segments.json`、`data/segments.json`：分部定義。
- `data/inputs/in.csv`：輸入；`data/facts_publicis.csv`：事實帳；`data/research_publicis.md`：研究包；`data/tokenomics_snapshot_v22.0.json`：Tokenomics 快照。
- 閱讀頁：
  - 產生程式 `markets/stock_pages/src/pai_cfg/publicis.py`（以 `pai.make("publicis", …)` 產生）；
  - 輸出 `markets/stock_pages/site/publicis.html` 與 `markets/stock_pages/ledger/publicis.json`，頁首戳記「v2.0（從底層資料重做）」。

## 整合待辦

以下由主持者整合；本分支沒有修改這些共用檔。

1. **`markets/stock_pages/manifest.csv` 新增一列：**
   ```
   publicis,Publicis 陽獅集團,v2.0,20261221,v0.1,2026-12-18,20261221_Publicis 陽獅集團_個股閱讀頁_v2.0.html,AI 軟體地圖
   ```
2. **`software_ai/data/tools/weekly/targets.json` 的 `targets` 新增一項**（依字母序，放在 `palantir` 之後的適當位置）：
   ```json
   "publicis": {
    "make": "make_v01.sh",
    "code": "PUB"
   },
   ```
3. **地圖地位列。** `software_ai/map/build_position.py` 的 AGY 段已有 PUB 一列，只需更新依據並註明已建模：

   | 代號 | 次產業 | 重要性 | 市場位置 | 依據 | 標記 |
   |---|---|---|---|---|---|
   | PUB | AGY 廣告代理與行銷服務 | 1 | 1 | 廣告集團中資料與科技轉型最深（Epsilon、Sapient，2026 年第四季併入 LiveRamp）；AI 方向分歧；個股模型 v0.1 評中立 | [判斷]（業務組成：Interested-party，2026 Q3 營收公告） |

4. **相對倍數。** 新增檔 `software_ai/data/relmult_hist/companies.d/publicis.json`、`out/publicis.json`、`out/peer_ps_20261218_publicis.json`、`peer_ps.d/20261218/publicis.csv`。整合時一併合入；既有 relmult 檔未改。
5. **雲端同步。** `tools/drive_sync/manifest.csv` 已有 `software_ai/*/dist/*` 通配，不需新增。
