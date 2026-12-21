# Netflix（NFLX）個股模型 v0.1

資料截止 2026-12-21（最新財報 Q3'26，2026-10-20 發布；Q4'26 預計 2027-01 公布）。成品日 2026-12-21。現價 2026-12-18 收盤 61.53 美元（NFLX，Yahoo Finance，本批收盤檔 `markets/invest_map/data/closes_extra_20261221_b2.csv`，單一來源）。本版沒有預設投資觀點，結論全由資料與 Assumed 輸入推出。金額單位百萬美元，US GAAP；**會計年度＝曆年**，FY2026E＝前三季實績＋第四季預測。2025-11 已 10 比 1 分割，股數與每股值均為分割後。公開 repo，不含私人情境。

- 成品：`dist/20261221_Netflix個股模型_v0.1.xlsx` 與同名 `.html`；閱讀頁 `markets/stock_pages/site/netflix.html`（登錄清單 `markets/stock_pages/ledger/netflix.json`）。
- 建置：`SENS=1 JOBS=4 bash software_ai/netflix/make_v01.sh`（不加 `SENS=1` 沿用 `data/sens_v01_20261221.json`；`WD` 指定工作目錄，預設 `/tmp/netflix_wd`）。資料是 CSV：`data/inputs/in.csv` 一個輸入一列，`data/facts_netflix.csv` 是事實總帳；xlsx 只是成品。

## 結果（以 xlsx Val 頁為準；建置當時的讀數）
- DCF 目標價（情境加權）56.38 美元（−8.4%）；Comparable（P/S 主腿，情境加權）136.43 美元（+121.7%）；加權目標價 96.41 美元（DCF 50%＋Comparable 50%），上檔空間 +56.7%，估值評等「強力買進」。
- 收支關卡通過：FY2026–FY2030 FCFF − 稅後利息 − 股利，A／B／C＝80,035／76,645／71,862 百萬美元。投資建議「強力買進」。
- 三情境目標價 A／B／C＝100.18／96.77／91.89 美元；市場共識目標價 83.81 美元（StockAnalysis 2026-12-11，52 位分析師，Interested-party，只作對照）。
- WACC 11.67%（ke 12.06%；美國 10 年期 5.08%、β 1.40〔StockAnalysis 5 年 1.59 的 Blume 調整〕、ERP 5%）；永續成長 3.0%；永續價值占 EV（情境 B）59.9%。
- 現價隱含 FY2028–FY2032 EBIT 利益率 49.1%（RevDCF 封閉解），模型情境 B 平均 37.6%：**以本模型的折現率，現金流折現認為現價並不便宜**。
- 本公司現行 P/S 5.13 倍，為同業中位 6.13 倍的 0.84 倍；Comparable 主腿假設回到相對倍數 1.65 倍（主腿倍數 10.1 倍）。**上檔幾乎全部來自相對倍數重估**：Comparable − DCF 落差 79.82 美元／股中，相對倍數重估占 67.19。
- 敏感度 102 案：**估值評等級距改變 7 案**（5 案降為買進、2 案降為中立；收支關卡不通過 0 案）。加權上檔只比 +50% 門檻高 6.7 個百分點，所以評等容易降一級。
  - 降為中立：相對倍數取資料庫低值 0.996（69.47 美元，−27.9%）、相對倍數設 1.00（69.62 美元）。
  - 降為買進：DCF 權重 70%（80.40）、只用 PS 讀數（87.30）、侵蝕組合案（情境 B 侵蝕改用 C 值，89.63）、UCAN ARM 年增取低值 3%（90.08）、EMEA ARM 年增取低值 2%（91.30）。
- 整本重算反解：營運輸入中最承重的是 UCAN 訂閱 ARM 年增；要讓加權目標價等於現價，需由每年 +6% 降到約 −9.7%（Recon 頁）——也就是說營運輸入很難單獨把評等推翻，真正承重的是估值面的相對倍數。
- 方向未定標示（README 頁 A51）：只用 PS 讀數時加權目標價 87.30 美元、評等買進，與基準（強力買進）不同級距，依規則並列兩讀數。

## 命題與核心問題（營運因果）
1. **對上投資主軸。** 軟體地圖「內容、串流與 IP」次產業，AI 方向「分歧」。
   - 受益：AI 讓內容製作變便宜。公司稱 2026 年約 300 部作品用了 GenAI 製作工作流程（以後期製作為主）、收購 GenAI 製片工具 InterPositive（Interested-party）。內容攤銷是最大成本，2025 年占營收 36.3%（Verified），節省一點就有感。
   - 侵蝕：同一股力量讓內容供給暴增，使用者時間被短影音與 AI 內容分走。觀看時數 2025 年只增 1.5%、2026 上半年增 2%（Interested-party）；YouTube、Reels、TikTok 同時爭奪時間與廣告預算。
   - 營運因果：地區營收＝平均付費會員 x 訂閱 ARM x 12 ＋ 分攤廣告；內容攤銷＝營收 x 基準內容強度 x（1 − GenAI 可節省比例 x 留存比例）。AI 淨效果（營業利益層）＝留存的內容成本節省 − 侵蝕造成的訂閱營收損失 x 貢獻率。
   - **核心問題：付費會員與 ARM 能否續增、廣告層能否放大，以及 AI 降低的內容成本有多少留在公司。**
   - 本季事實：Q3'26 營收 12,874（年增 11.8%）、營業利益率 34.6%（Verified）；2026 年廣告營收指引由約 30 億下修到約 27 億（Interested-party）。2025 年起公司不再揭露會員數與 ARM，模型的會員與 ARM 為 **[Assumed]**，以地區營收實績校準（FY2025 會員合計 326.3 百萬，對照公司「超過 325M」）。
2. **市場怎麼定價 vs 模型的營運現實。** 情境 B：營收年增 FY2026E 13.2% → FY2027E 10.2% → FY2032E 6.8%，營業利益率 31.1% → 40.6%，廣告營收 FY2032E 84 億（占營收 10.1%）（成長與利益率路徑為 [Assumed]）。在 WACC 11.67% 下，這條路徑的現金流折現值低於現價：現價隱含 FY2028–FY2032 EBIT 利益率 49.1%，高於模型的 37.6%。市場在 2026 年把 Netflix 的 P/S 從同業的約 1.5 倍降到 0.84 倍（Q2、Q3 財報後的下跌，新聞歸因成長放緩、觀看資料揭露減少、廣告層慢；Interested-party）。兩種讀法都說得通：用現金流看，現價已反映不少成長；用相對倍數看，現價反映了「成長被侵蝕」的擔憂，若這個擔憂沒有成真，溢價有回來的空間。
3. **上檔。** 估值面 +56.7%，但幾乎全部來自 Comparable 腿的相對倍數重估（回到過去五年中位附近）。三情境只差 8 美元，因為 Comparable 腿只依目標時點近四季營收，對 FY2028 以後的侵蝕與 AI 節省幾乎不敏感；三情境的分化主要出現在 DCF（62.15／56.86／49.64 美元，目標時點）與 FY2032E AI 淨效果（+1,630／−3,100／−11,056 百萬美元）。

## 營收、成本與 FY2026E 的處理
- 地區：UCAN、EMEA、LATAM、APAC（`segments.json`；四區合計＝合併營收，FY2025 差 0）。地區營收含廣告與避險損益，預測年不預測匯率。
- Q4'26E：各地區＝Q3'26 x（Q4'25 ÷ Q3'25）x（1＋h_q4，Assumed 0%，±3%）；結果 13,477，對公司指引 13,442 高 0.3%。內容攤銷 Q4＝FY2025 x（1＋10%，公司指引）− 前三季；營業費用 Q4＝Q4'25 x（1＋前三季年增 17.7%）。營業利益 Q4 3,278，比指引 3,500 低 6.3%（指引含裁員費用；模型照規則不改用指引）。
- 會員：FY2025、FY2026 各地區年增為 Assumed（mg25、mg26），FY2027 起由 FY2027 值線性走到 FY2032 值，再扣情境侵蝕（erm）。ARM：FY2024A、FY2025A、FY2026E 由地區訂閱營收 ÷ 平均會員推得（Derived）；FY2027 起年增 ag（Assumed）再扣情境侵蝕（era）。推得的 FY2026E 訂閱 ARM 與 Q4'24 最後揭露的 ARM 差 −3.0%～+6.7%（Recon 頁）。
- 廣告：FY2025 1,500、FY2026E 2,700（公司說法，Interested-party）；FY2027 起依情境成長（A／B／C FY2027 40%／30%／18% 線性到 FY2032 15%／12%／7%）。地區分攤占比（UCAN 60%、EMEA 22%、LATAM 10%、APAC 8%）為 Assumed，只影響地區內拆分，不影響合併營收。
- 內容：基準內容強度 FY2027 34%、FY2032 30%（Assumed；FY2025A 36.3%）；GenAI 可節省比例 FY2027 1% → FY2032 10%（Assumed 3%–20%）；留存比例 A／B／C＝60%／35%／10%。內容現金支出＝攤銷 x 比率（FY2026E 1.10〔公司指引〕、FY2027 1.08 → FY2032 1.04，Assumed）。
- 其他：其他營收成本占營收 13.9%（前三季實績，Derived）；營業費用占營收由 FY2026E 線性到 FY2032 16.5%（Assumed）；資本支出 Q4'26 800（含不動產交易，Assumed 300–1,300）、FY2027 起占營收 1.6%；稅率 15%（Assumed 12.5%–21%）。

## 同業（看結果前定好；`software_ai/data/relmult_hist/companies.d/netflix.json`）
- Disney（DIS，串流＋影視內容）、Spotify（SPOT，訂閱＋廣告層的媒體）、Alphabet（GOOGL，YouTube 爭奪時間與影音廣告）、Meta（META，短影音侵蝕的代表）、Take-Two（TTWO，娛樂 IP）。
- 缺：華納兄弟探索（WBD）、Paramount Skydance（PSKY）、Roku（ROKU）、Comcast（CMCSA）不在收盤檔。
- 本版新增共用資料檔（不改既有檔）：`relmult_hist/raw/NFLX.txt`、`DIS.txt`、`SPOT.txt`（StockAnalysis 季度市值與 P/S）、`relmult_hist/companies.d/netflix.json`、`relmult_hist/peer_ps.d/20261218/netflix.csv`，以及由共用程式產生的 `relmult_hist/out/netflix.json`、`NFLX.csv`、`DIS.csv`、`SPOT.csv`、`out/peer_ps_20261218_netflix.json`（`summary.md` 未變）。

## 歷史相對倍數（方法 v2）
- 資料庫：PS 讀數 1.427（2021-12～2026-09 共 20 季相對同業中位的 P/S 中位；最低 0.683、最高 1.785）、PSG 讀數 2.718（PSG 歷史中位 1.613 x TTM 成長比 1.685）、geo_base 1.969；兩讀數差 90%（大於 30%）。
- TTM 成長比 1.685＝NFLX TTM 營收年增 14.5% ÷ 同業中位 8.6%；但 Netflix 成長正在放慢（模型 FY2027E 10.2%），用 TTM 會高估 PSG 讀數。**本版 PSG 成長比改用模型情境 B FY2027E 營收年增 ÷ 同業中位 TTM 年增＝1.178**（Adobe v0.3 先例），PSG 讀數 1.900，相對倍數＝√(1.427 x 1.900)＝1.647（Derived）。資料庫原讀法 1.969 列為 Sens 案（109.78 美元，+13.9%）。

## 折現率與股權橋
- rf 5.08%（美國 10 年期，2026-12-02，`software_ai/data/market_params_20261218.json`，逾期標示）；β 1.395（StockAnalysis 5 年 1.59 的 Blume 調整，Derived；區間 1.095–1.695）；ERP 5%；稅前負債成本 rf＋1%；永續成長 3.0%（美元名目，2%–4%）；RONIC＝WACC。
- 股權橋（DCF 規格 v1.1.4 第 3a 節）：加現金及短期投資 8,223；減有息債務本金口徑 15,337（帳面 15,132 加回發行成本、折價與避險調整 204）；無非控制權益、無權益法投資。內容負債（約 252 億）屬營運負債，已由內容現金支出 ÷ 攤銷反映，不另扣。
- 股數：流通股 4,106.3 百萬（10-Q 封面）＋選擇權 120.2 百萬（加權履約價 41.24）以現價做庫藏股法＋RSU 1.87＝4,147.8 百萬（Derived）。不預測買回（剩餘授權 223 億美元）。

## 承重最大的輸入（Sens，加權目標價相對基準）
| 輸入 | 標記與區間 | 低案／高案 |
|---|---|---|
| 相對倍數（rel_adj） | Derived 0.996–5.763（資料庫敏感度區間） | −27.9%（中立）／+176.9% |
| DCF 權重 | Assumed 30%–70% | +16.6%／−16.6%（70% 時買進） |
| 相對倍數讀法（只用 PS／只用 PSG／資料庫 TTM） | Derived 1.427／2.718／1.969 | −9.4%（買進）／+46.0%／+13.9% |
| 侵蝕組合案（情境 B 侵蝕改用 C 值） | Assumed | −7.0%（買進） |
| UCAN 訂閱 ARM 年增（ag_ucan） | Assumed 3%–8% | −6.6%（買進）／+4.4% |
| EMEA 訂閱 ARM 年增（ag_emea） | Assumed 2%–7% | −5.3%（買進）／+3.6% |
| β | Derived 1.095–1.695 | +4.2%／−3.2% |
| ERP | Assumed 4%–6% | +3.8%／−3.0% |

- rel_adj 高值 5.763 來自資料庫 PSG 序列的極端值（PSG 相對值最高 11.0），不具經濟意義，照規則列出。
- 內容與 AI 相關輸入（ci32、ais32、opx32、kp）單項影響都在 ±2% 內：Comparable 腿對它們不敏感，DCF 腿的影響被 50% 權重減半。

## 量測事實與自訂假設
- Verified：Q4'24–Q3'26 季度 US GAAP 科目、FY2023–FY2025 年度科目、地區營收 11 季（對帳差 0）、2023–2024 年底各地區會員與 Q4'24 ARM、資產負債表、股數、選擇權、債務、β 原始值、rf、現價。
- Interested-party：公司指引（2026 年營收、營業利益率、自由現金流、廣告營收、現金÷攤銷、內容攤銷年增、Q4 營收與營業利益）、會員與廣告說法、GenAI 作品數、觀看時數、共識、新聞的市場歸因。
- Derived：ARM、比率參數（其他營收成本率、折舊率、股份薪酬率、營業費用年增）、股數、β 調整、相對倍數、債務本金口徑。
- Assumed（區間見 In 頁）：會員年增、ARM 年增、廣告地區占比與情境成長、侵蝕、內容強度、GenAI 可節省比例與留存比例、營業費用率、現金÷攤銷路徑、資本支出、稅率、營運資金、ERP、永續成長、權重。

## 未找到
2025 年起各地區會員數與 ARM；各地區廣告營收；GenAI 節省的內容成本金額；觀看時數按來源的季度數字；Q4 不動產交易金額與性質；第二個 β 來源；財報後 FY2028 共識；第二個股價來源。詳見 `data/research_netflix.md`。

## 決策紀錄
- 2026-12-21（本版）：
  1. **樣板**：版面、檢查與流程沿用阿里巴巴 v0.1（同批最新）；訂閱營收拆法參照 Adobe（會員 x 單價）、內容與 IP 參照任天堂；內容攤銷與內容現金支出分列（攤銷進損益，現金支出進 FCFF）。
  2. **會員與 ARM 為 Assumed**：公司 2025 年起停止揭露，改以地區營收實績校準；FY2025 會員合計 326.3 百萬對照公司「超過 325M」。
  3. **PSG 成長比改用前瞻成長**（見歷史相對倍數一節）：TTM 成長比 1.685 會高估正在放慢的成長；改後相對倍數 1.969→1.647，Comparable 由約 163 降到 136 美元（以資料庫原讀法的 Sens 案 109.78 對照基準 96.41 推得）。原讀法列 Sens 與待判斷。
  4. **華納兄弟終止費 2,800 只進 FY2026E 營業外**（Q1'26 實績），不進 EBIT 與 FCFF；FY2026E EPS 因此偏高（3.63 美元）。
  5. **Q4'26 依「最新季 x 上年同期季節性」規則**，不改用公司指引；營業利益比指引低 6.3%，照實列在 Recon 頁。
  6. 同業 5 家在看結果前定好，理由見同業一節；缺的 4 家需補收盤檔。
  7. 沒有另加論點關卡；評等全由五級規則與收支關卡決定。命題（AI 方向分歧）與評等（強力買進）的關係：DCF 與現價相近、上檔來自相對倍數重估，這點在結論、閱讀頁與 A51 方向未定標示寫明，沒有為了貼近命題而改假設。
  8. Tokenomics：不適用（本模型沒有讀取 Tokenomics 快照；Netflix 的 AI 效果以內容成本節省比例表達，沒有算力單位成本的對應）。
- 不做：買回預測（剩餘授權 223 億美元）；匯率預測；併購。

## 待判斷（交專案負責人）
1. **相對倍數 PSG 成長比用前瞻（本版）或 TTM（方法規格原讀法）**：影響加權目標價 96.41 vs 109.78 美元，評等都是強力買進；兩讀數差 90%。
2. **相對倍數的歷史期間**：2021–2025 年 Netflix 多數季度是同業中位的 1.1–1.8 倍（2022 年中低點 0.68 倍），2026 年第二、三季降到 0.99、0.96 倍（現價口徑 0.84 倍）。若認定 2026 年是結構性降級（成長被短影音與 AI 侵蝕），相對倍數應低於歷史中位；相對倍數 1.0 時評等中立。本版照規則取歷史中位。
3. 同業名單是否加入 WBD、Paramount Skydance、Roku、Comcast（需補收盤檔）。
4. Spotify 報表幣別歐元：`relmult_hist.py` 的換匯表未收錄，歷史年增以資料商美元序列計（共用程式，本版未改）。
5. β 只有一個來源（StockAnalysis）；找到第二個來源後是否取代。

## 目錄與建置
- `build_netflix.py` 建模型；`facts_netflix.py` 事實總帳（寫出 `data/facts_netflix.csv`；建置時讀共用市場輸入，不寫死）；`sens_netflix.py` 逐案重算敏感度並反解；`gen_html_json.py` 產 `html.json`；`check_netflix.py` 專屬核對（無錯誤值、地區與 Hist 對帳、AI 淨效果三情境分化、權重、落差分解、終值自洽、合理性關卡診斷、成品值＝程式值〔`tools/textdb/engine.py` 逐格重算〕、無私人情境字樣）；`segments.json` 地區對帳設定。
- `data/`：研究包 `research_netflix.md`、`facts_netflix.csv`、輸入表 `inputs/in.csv`（寫死的輸入由此擁有；改輸入請改這裡，或刪除後以 `TEXTDB_INPUTS_EXPORT=1` 重新匯出）、敏感度結果 `sens_v01_20261221.json`。
- 共用位置（只讀）：`markets/invest_map/data/closes_extra_20261221_b2.csv`（NFLX 與同業收盤）、`software_ai/data/market_params_20261218.json`、`software_ai/data/relmult_hist/out/netflix.json`、`out/peer_ps_20261218_netflix.json`。
- 重算由 `tools/textdb/bin/soffice`（`tools/textdb/recalc.py`）執行；設 `USE_LO=1` 改用 LibreOffice。本版 make 全部步驟通過：重算錯誤 0、G11-8、專屬核對、In 版面（情境專屬 18 列）、敏感度覆蓋（49 鍵、豁免 0）、地區對帳（4 分部、8 子列、2 核對列）、收支關卡評等、HTML 三項、治理、Excel 名稱、輸入對成品、engine 2,419 格一致。另以 LibreOffice 7 實際重算同一份原始檔：錯誤 0 格，3,249 個數值格與成品逐格相同。
- 閱讀頁：`markets/stock_pages/src/pai_cfg/netflix.py`（通用產生程式 `pai.py` 的設定檔；`pai.py` 未改）。產生方式：在 repo 根目錄 `python3 markets/stock_pages/src/pai.py netflix markets/stock_pages/site/netflix.html markets/stock_pages/ledger/netflix.json`（`stocklib.py` 的 REPO 指向 company-models 主目錄；本版在工作目錄產生時以包裝程式把 REPO 改指工作目錄，`stocklib.py` 未改）。

## 整合待辦（共用檔，本版未改）
1. `markets/stock_pages/manifest.csv` 加一列：
   ```
   netflix,Netflix 網飛,v2.0,20261221,v0.1,2026-12-18,20261221_Netflix 網飛_個股閱讀頁_v2.0.html,AI 軟體地圖
   ```
   加列後重跑三張地圖的 `build_html.py` 與 `python3 markets/stock_pages/check.py`。
2. `software_ai/data/tools/weekly/targets.json` 的 `targets` 加：
   ```
   "netflix": {
    "make": "make_v01.sh",
    "code": "NETFLIX"
   },
   ```
   前提：每週收盤檔 `software_ai/data/px/closes_<日>.csv` 要有 `NETFLIX,NFLX,USD,...` 一列（`tools/weekly_px` 的代號清單加 NFLX）。`facts_netflix.py` 已先讀該檔的 NETFLIX 列，沒有時才讀本批收盤檔。
3. 地圖地位列（AI 軟體地圖 `software_ai/map/build_position.py` 已有 NFLX 列，建議維持；`extract_models.py` 的 MODELS 加 `("netflix", "NFLX")` 讓地圖讀到本模型）：
   | 代號 | 次產業 | 重要性（1–3） | 市場位置（1–4） | 依據 | 標記 |
   |---|---|---|---|---|---|
   | NFLX | 內容、串流與 IP（CNT） | 1 | 1 | 全球串流影音龍頭（2025 年營收 452 億美元、付費會員超過 3.25 億）；AI 方向分歧：GenAI 降低製作成本，但短影音與 AI 內容分走使用時間 | [判斷] |
4. （選做）`software_ai/data/tools/relmult_hist.py` 的換匯表加 SPOT（歐元報表）。
