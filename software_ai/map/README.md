# software_ai/map — AI 軟體地圖

仿 AI 算力地圖（`markets/invest_map/`）的軟體版：五層 × 17 次產業的價值鏈地圖、產業地位、可投資性（55 家個股模型的估值與評等）、公司檔案、方法與來源。公開 repo，不含任何個人情境。頁面版本號以 `build_html.py` 的 `VERSION` 為準；地位活頁簿檔名的 v0.2 是活頁簿自己的版次。

## 檔案

| 檔案 | 內容 |
|---|---|
| `build_position.py` | 產生地位活頁簿 `dist/AI軟體地圖_產業地位_v*.xlsx`（17 次產業、個股地位、次產業優先序） |
| `extract_models.py` | 讀 `software_ai/<公司>/dist/` 最新成品 xlsx（依日期＋版號，排除 `_待刪除/`）、`data/relmult_hist/out/<公司>.json`、`unit_economics/dist/` 最新 xlsx（LibreOffice 重算後讀值）→ `data/models_extract.json`（每值附檔名與儲存格；缺值為 null，網頁顯示「—」）。以列標籤定位，不寫死儲存格；`--include-superseded` 只供開發測試 |
| `build_html.py`、`template.html` | 重算地位活頁簿＋抽數檔 → `dist/index.html`（單一自足 HTML）、`dist/data.json`；並把各模型最新 HTML 複製到 `dist/models/<公司>.html`（本機預覽，不進版控） |
| `data/ai_direction.csv`、`direction.py` | AI 影響標籤：實績方向（正／負／看不出）、實績文字、讀數範圍（讀數不是該次產業本身時填）；判定與顯示分類寫在 `direction.py`，家數正負一律以營收 ±1% 為界 |
| `data/lead_facts.csv` | 導讀第一點與卡片「已揭露的 AI 收入占比」用的公司實績；Snowflake 占比由 Adoptonomics 帶入 |
| `data/confidence.csv` | 把握程度（人工檢查）：代號、把握程度（可以依據／還不能判斷）、檢查時評等、翻轉點或原因、檢查日期。不在名單的公司，頁面顯示「未做此檢查」；換價後評等與「檢查時評等」不同者，頁面自動改列「還不能判斷」。重做檢查時改這一份 |
| `data/subsector_answers.csv` | 每個次產業卡的目前答案、依據、營收池口徑、檢查日期（關鍵問題本身在地位活頁簿） |
| `data/ai_net_basis.csv` | 各家「AI 淨效果」的口徑、單位，以及相除用的同年營收列標籤 |
| `data/disclosed_ai_share_extra.csv` | 席位軟體的 AI 營收占比中，Adoptonomics 沒有、由件數 × 單價自行換算者（目前只有 HubSpot） |
| `profiles/<代號>.md` | 公司檔案，每家已建模公司一份。格式照 `markets/invest_map/profiles/00_格式規格.md`；解析程式引用 `markets/invest_map/profiles_md.py`（不複製）。數字只取本專案檔案並標出處；管理層、主要客戶、前十大股東、近期事件為外部資料並標記；不寫目標價與評等 |
| `check_map.py` | 交付前核對：(1) 評等、投資建議、加權目標價等於模型成品值（重讀儲存格；確認引用 dist/ 最新成品）；(2) 次產業、公司數、地位分數等於活頁簿，單位經濟數字等於重算後成品；(3) 無外部網址、無錯誤值字樣；(4) 無個人情境字樣、頁面骨架 |
| `publish_software_map.sh` | 在 gh-pages 追加一個 commit，只動站上 `software_ai/`（`index.html`＋`models/<公司>.html`）。**需專案負責人點名「發布」才可執行**；例外：每週近期重點以 `SOFTWARE_MAP_SCOPE=events` 執行，先過 `publish_scope_gate.py`（見下方「每週近期重點」） |
| `publish_scope_gate.py` | 每週自動發布的範圍關卡：去掉各公司檔案「近期重大事件」後，即將發布的資料須與站上完全相同（不比 meta.built、meta.extract_date）；否則結束碼 3、不發布。2026-12-03 起（`--site`）同時比對 `index.html` 外殼（挖掉內嵌資料後逐位元相同）與 `models/*.html`（檔名清單與內容逐位元相同）：每週授權不含版面與模型頁 |

## 重建

```
python3 software_ai/map/build_position.py     # 只有改地位輸入時
python3 software_ai/map/extract_models.py
python3 software_ai/map/build_html.py
python3 software_ai/map/check_map.py          # 全部通過結束碼 0
```
個股模型改版後，重跑後三步。Adoptonomics 改版後也重跑後三步：AI 營收占比中位數、省工時、淨留存率、替代風險都由它的最新成品與資料檔帶入。導讀三點、家數、名單、兩種方法的方向全部由程式計算，換價後自動更新。

## 頁面
分頁名稱與 AI 算力地圖一致（第一個為產業地圖）：
1 產業地圖（五層 × 17 次產業的關鍵問題與目前答案；五個次產業 2030 年營收增減與去向；五種收費方式的淨增減與區間；兩套營收池對照）；2 產業地位（可依次產業篩選）；3 可投資性（把握程度與兩種方法摘要、地位 × 上檔空間散布圖、依評等篩選的估值表、三種情境與 AI 淨效果占同年營收、股票薪酬口徑說明）；4 公司檔案（卡片索引）；附 方法與來源。頁首站際切換「算力｜實體 AI｜軟體 AI」。

**固定規格（專案負責人 2026-11-23）：**
- 點任何已建模的個股（產業地圖的公司標籤、產業地位表、可投資性的表與散布圖、公司檔案卡片）一律開「公司檔案」抽屜，不直接連到個股模型。
- 抽屜：頁首（層級、掛牌、一句話定位、基本資料）＋四格（產業位置、地位分數、評等、上檔空間）＋分頁 概要｜產業與競爭｜客戶與股東｜管理層｜動態與觀察｜個股模型｜來源｜估值 →。個股模型成品嵌在「個股模型」分頁。
- 可投資性的分級篩選鈕固定列出：全部、強力買進、買進、中立、放空、強力放空、收支不足、未上市（沒有公司的分級顯示 0 並停用）。
- 散布圖：X 軸地位分數、Y 軸上檔空間（加權目標價 ÷ 現價 − 1）；實心點＝檢查後可以依據，空心點＝還不能判斷或未檢查。

## 規則
- 營收池是手填的外部估計，只用於地位分數的分量分級，與單位經濟模型的營收池口徑不同，不互相取代。
- 網頁不計算；數字全部來自 `data.json`。評等色與 AI 算力地圖相同。
- 版面不載入外部字型或腳本，離線可開。外部網址只允許出現在公司檔案的「來源」節。
- 個人情境字樣檢查：頁面骨架與非檔案資料用原清單（排除分頁名稱『可投資性』這一個詞）；公司檔案另用不含職稱與會計用語的清單。
- v0.2 才有的欄位（股票薪酬加回 DCF、相對倍數讀數）缺值顯示「—」，並列入方法頁「限制與未找到摘要」。

## 版本紀錄
- 2026-12-26（重建，不升版；目標價、評等、個股模型、單位經濟參數 0 改變）：導讀改為三點結論並由程式計算；估值表加「把握」「兩種方法」；次產業卡加關鍵問題與目前答案；人資、設計、廣告、遊戲四個次產業與 Adobe、Capcom、任天堂、萬代南夢宮不再標受益或侵蝕；標籤改用白話分類（可能流失尚未證實、各家不一、只有一家無法判斷等）；阿里巴巴、快手、Thomson Reuters 的實績方向改為正；席位收費標「正負未定」並列轉正條件；廣告原型限定為查詢型廣告；淨效果改以占同年營收表示；HubSpot 市場位置 2→3；Anysphere 改為 SpaceX 旗下；不再顯示按人力計價的 2032 毛利率。
- v0.2（2026-12-21 重建，版面不變）：加入電通集團（`software_ai/dentsu`，掛 4324 列）與美圖公司（`software_ai/meitu`，掛 1357 列）兩家個股模型 v0.1 與公司檔案 `profiles/4324.md`、`profiles/1357.md`（共 55 家）；兩列重要性與市場位置不變（4324：2、2；1357：3、2），依據文字加註「個股模型在本圖」。兩家接上每週換價（`data/tools/weekly/targets.json`；收盤檔補 MEITU〔1357.HK〕一列、同業基本資料補 MEITU 一列，DENTSU 與兩家同業原已在檔；同業基本資料的 DENTSU 列改用電通模型的公司股數 259.586 百萬與精確前三季營收，與 `peer_ps.d/20261218/dentsu.csv` 一致，原值留在備註；美圖改讀每週收盤檔，2026-12-18 重建數值逐格不變，只換現價出處文字）與個股閱讀頁 v2.0。共用 `relmult_hist.py` 換匯表加 MEITU 一列：全批重跑後 out/*.json 只有美圖自己用到（其他公司逐位元不變；`summary.md` 補 dentsu、meitu 兩列）。其他 53 家目標價與評等 0 改變（`models_extract.json` 逐家比對）。
- v0.2（2026-12-21 重建，版面不變）：加入 Booking Holdings（`software_ai/booking`，掛 BKNG 列）與 Spotify（`software_ai/spotify`，掛 SPOT 列）兩家個股模型 v0.1 與公司檔案（共 53 家）；兩列重要性與市場位置不變，依據文字加註「個股模型在本圖」。兩家接上每週換價（`data/tools/weekly/targets.json`；收盤檔與同業基本資料補 BKNG、EXPE、ABNB 三列，SPOT 與其同業原已在檔；2026-12-18 重建數值逐格不變，Booking 只換現價出處文字）與個股閱讀頁 v2.0。共用 `relmult_hist.py` 換匯表加 SPOT（Spotify 歐元報表）後，同業含 SPOT 的 Netflix 依新口徑重跑（相對倍數 1.251→1.216，加權目標價 80.03→78.56 美元，上檔 +30.1%→+27.7%，評等買進不變），閱讀頁重出 v2.1；relmult 同業含 SPOT 的只有 Netflix。其他 51 家目標價與評等 0 改變（`models_extract.json` 逐家比對；Netflix 除外，只有目標價與 Comparable 變動）。
- v0.2（2026-12-21 重建，版面不變）：加入 Publicis（`software_ai/publicis`，掛 PUB 列）與 Shopify（`software_ai/shopify`，掛 SHOP 列）兩家個股模型 v0.1 與公司檔案（共 51 家）；兩列重要性與市場位置不變，依據文字加註「個股模型在本圖」。兩家接上每週換價（`data/tools/weekly/targets.json`；收盤檔與同業基本資料補 SHOP 一列，PUB 與兩家同業原已在檔；2026-12-18 重建數值逐格不變，Shopify 只換現價出處文字）與個股閱讀頁 v2.0。`extract_models.py` 的 AI 淨效果列排除條件由「之一～之三」放寬為「之＋中文數字」：Publicis 與 Omnicom 的命題模組有「之四」分項，原本會被誤讀成合計；Omnicom 地圖上的 FY2032 AI 淨效果因此由分項 1.30／0.43／−0.87 改為模型合計 0.53／−1.99／−6.12 十億美元（與模型 README 相同）。其他 49 家目標價與評等 0 改變（`models_extract.json` 逐家比對）。
- v0.2（2026-12-21 重建，版面不變）：加入 Autodesk（`software_ai/autodesk`，掛 ADSK 列）與 ADP（`software_ai/adp`，掛 ADP 列）兩家個股模型 v0.1 與公司檔案（共 49 家）；兩列重要性與市場位置不變，依據文字加註「個股模型在本圖」。兩家接上每週換價（`data/tools/weekly/targets.json`；收盤檔與同業基本資料補 ADP、PAYX、PAYC、PTC、BSY、TRMB、FIG，2026-12-18 重建數值逐格不變，只換現價出處文字）與個股閱讀頁 v2.0。Intuit、Atlassian 因共用的 ADSK 歷史倍數原始檔補 2026-10-31 一列而重建（目標價 395.61→396.87、114.99→114.02，評等不變），閱讀頁重出 v2.1。
- v0.2（2026-12-21 重建，版面不變）：加入 Netflix（`software_ai/netflix`，掛 NFLX 列）、S&P Global（`software_ai/spgi`，掛 SPGI 列）、Veeva（`software_ai/veeva`，掛 VEEV 列）三家個股模型 v0.1 與公司檔案（共 47 家）；三列重要性與市場位置不變，依據文字加註「個股模型在本圖」。三家接上每週換價（`data/tools/weekly/targets.json`；收盤檔補 NFLX、DIS、SPOT、MSCI、ICE、LSEG〔便士〕、VEEV、IQV 八列，同業基本資料補同八列）與個股閱讀頁 v2.0。其他 44 家目標價與評等 0 改變（`models_extract.json` 逐家比對）。
- v0.2（2026-12-21 重建，版面不變）：加入阿里巴巴（`software_ai/alibaba`，掛 BABA-EC 列；該列地位依據改「整家公司模型在本圖」、主圖改本圖，重要性 1、市場位置 1 不變）與拼多多（`software_ai/pdd`，掛 PDD 列）兩家個股模型 v0.1 與公司檔案（共 44 家）；兩家接上每週換價（`data/tools/weekly/targets.json`；收盤檔補 ALIBABA〔9988.HK〕、AMZN、SE、MELI 四列，同業基本資料補 AMZN、SE、MELI）與個股閱讀頁 v2.0。其他 42 家目標價與評等 0 改變（`models_extract.json` 逐家比對）。
- v0.2（2026-12-21 重建，版面不變）：覆蓋檢視（AI供應鏈〈三張地圖覆蓋檢視 v1.0〉）拿掉 97 列沒有模型、地位不足或同次產業已有代表的公司（170 → 73 列）；Sony、百度兩列改註模型在實體 AI 地圖。模型與數字不變，排名重算。待建模：阿里巴巴（整家公司，主圖 AI 算力地圖）、拼多多、Netflix、S&P Global、Veeva、Autodesk、ADP、Publicis、Shopify、Booking、Spotify、電通、美圖。
- v0.2（2026-12-19 重建，版面不變）：加入 Teleperformance、TCS、Omnicom、美團 四家個股模型 v0.1（`software_ai/<slug>/`）與公司檔案（共 42 家）；四家接上每週換價（`data/tools/weekly/targets.json`）與個股閱讀頁 v2.0。
- v0.2（2026-12-15 重建並發布，版面不變）：加入騰訊個股模型（`software_ai/tencent/` v0.1）與公司檔案（共 38 家）；地位活頁簿騰訊兩列（0700-ADS、0700-GAM）改為主圖在本圖，模型掛在 0700-GAM 列（同一公司多列時，模型只掛一列）。
- v0.2（2026-12-07 重建並發布，版面不變）：加入第三批 7 家（任天堂、Nexon、萬代南夢宮、Workday、Atlassian、Intuit、RELX）個股模型與公司檔案（共 37 家）；工作單 `software_ai/docs/workorders/20261207_G16_第三批_個股模型.md`。
- v0.2（2026-11-30 重建，版面不變）：加入第二批 16 家個股模型與公司檔案（共 30 家）；擷取名單見 `extract_models.py` MODELS。工作單 `software_ai/docs/workorders/20261129_第二批_個股模型.md`。
- v0.2（2026-11-23）：分頁名稱對齊 AI 算力地圖；估值與評等改為可投資性（加散布圖與分級篩選）；我們的模型改為公司檔案（14 家）；點個股開公司檔案抽屜，個股模型移入其分頁。工作單 `software_ai/docs/workorders/20261123_AI軟體地圖_v0.2_版面對齊與公司檔案.md`。
- v0.1（2026-11-17）：首版。

## 每週近期重點（固定規格，專案負責人 2026-12-02）
- AI供應鏈 每週六依 Gemini 草稿查證出處後，寫入 `profiles/<代號>.md` 的「## 近期重大事件」一節（只新增條目、保留舊條目，格式照 `markets/invest_map/profiles/00_格式規格.md`，每條附出處標記），其他節與檔頭不動；PR 標題加「[跨專案]」。
- 同週本專案也改同一份公司檔案時，以本專案版本為底合併。
- 發布一律 `SOFTWARE_MAP_SCOPE=events bash software_ai/map/publish_software_map.sh`。站上與 main 除近期重大事件、「來源」末尾新增的出處、小數末位差異（後兩項 2026-12-26 增訂，由 `publish_scope_gate.py` 判斷；評等、目標價、股價與其他內容的變動照擋）外有差異（例如尚未點名的改版）時自動略過該週發布；改由專案負責人點名後以一般方式發布。
- 本專案地圖收盤與個股模型現價尚未接入 `tools/weekly_px/`，維持本專案流程；預定 12 月全批更新後接入。
