# kaori — 高力熱處理（8996.TW）個股模型 v0.1.2（2026-12-19）

AI 供應鏈：電源與散熱（液冷）與現場發電（燃料電池熱組件）。命題＝高力的熱能產品營收是 Wattonomics 機櫃外冷卻市場與自建發電市場乘以高力份額（液冷機櫃內占比 lc_in 基準 0，機櫃內部分讀 Siliconomics AI 液冷成長）；板式熱交換器為個股成長率。單位：十億新台幣（NT$B）、EPS 新台幣（基本）；會計年度＝日曆年；歸屬母公司淨利以合併稅後淨利近似（非控制權益 < 1%）。

價格錨點：2026-11-20 收盤 923 元（工作單；`markets/invest_map/data/closes_extra_20261207_new2.csv`）。2026-12-04 收盤 1,305 元（兩週 +41%）只作註記，不進估值；同一加權目標價對 1,305 元的上檔空間見 xlsx README 頁。同業收盤取自 `markets/prices/anchor_20261120.csv`（雙鴻 3324.TWO 794）與同一額外收盤檔。

## v0.1.2（2026-12-19）：改讀 Wattonomics v0.4.1（Oracle 寫回值換新）
- 來源：Wattonomics v0.4.1（Oracle 個股模型 v0.6.1 的資本支出與現金流寫回值換新；機械同步）。設施冷卻與自建發電市場各年變動 0.01% 以內；其他輸入與股價（2026-12-18 收盤）不變。
- 結果：加權目標價 582.92 → 582.93 元，上檔空間 −57.1%，評等強力放空不變。Sens 快照已重跑；舊版成品移到 `dist/_待刪除/`。

## v0.1.1（2026-12-16）：改讀 Wattonomics v0.4.0（2029 年新增 GW 下修）
- 來源：Wattonomics v0.4.0（Andy 2026-12-16 決定下修 2029、2030 年全市場新增 GW：扣「政治與融資折減」，假設值、附區間；Wattonomics Decisions GL01-127）。專案規則：Wattonomics 升版後同輪重建讀它快照的個股。
- Wattonomics 快照 v0.3.9 → v0.4.0：本模型讀到 2029 年。機房設施冷卻 2029 年 56.18 → 50.61、自建發電設備支出 2029 年 13.63 → 12.27（十億美元，各 −9.9%）；2027–2028 年不變。其他輸入不變。本檔以下各節提到「Wattonomics v0.3.9」處是 v0.1.0 首建時的說明，現行讀 v0.4.0。
- 結果（同一組收盤價，2026-12-11 收盤 1,215 元）：加權目標價約 580 → 547 元（DCF 367 → 300；同業倍數法 794 不變），上檔空間 −52.2% → −55.0%，評等強力放空不變。Sens 快照已重跑。
- 舊版成品移到 `dist/_待刪除/`。檢查：重建與成品逐格相同、錯誤格 0；`check_company_html.py`、`check_governance.py --html` 全部通過。

## 檔案
- `build_kaori.py`、`build_part2.py`、`build_part3.py`：建置（`python3 kaori/build_kaori.py <xlsx>`，再以 `tools/xlsx_recalc.py` 重算；part2／part3 由 build_kaori.py 載入）。8996.TW、BE、ALFA.ST 已列入 `markets/prices/closes_latest.csv`（2026-12-07，地圖 v0.6.75），一般建置用最新收盤；要重現 v0.1.0 首建（11-20 收盤）時才設 `WEEKLY_PX_FILE=markets/prices/anchor_20261120.csv`。
- `sens_kaori.py`、`sens.json`：業務主因敏感度快照（整本重建；In 頁改動後重跑，否則 Sens 頁模型狀態為 STALE）。
- `px_inputs.json`：每週換價清單（手寫；`8996.TW`、`BE`、`ALFA.ST` 已於 2026-12-07 補進 `markets/prices` 的錨點檔與收盤檔，資料缺口 11 已解決）。
- `rowmap.json`、`gen_html_json.py`、`html.json`：HTML 設定（html.json 由產生器寫，勿手改）。
- `segments.json`：分部宣告。
- `dist/`：xlsx（LibreOffice 重算）與 html 各一個（檔名日期 20261207）。

## 營收分部與上游讀取
| 產品線 | 公司揭露 | 模型列 | 讀取的上游層（名稱、版本） |
|---|---|---|---|
| 板式熱交換器（含加熱器與其他） | 公司只揭露比重（FY2025 約 26%、1H26 17.3%、前三季略低於 20%）；加熱器未單列 | PL 板式熱交換器 | 無上游基準：個股 Assumed 成長率（建議補進 Siliconomics／Wattonomics） |
| 液冷（機櫃外：In-Row CDU、浸沒槽、後門熱交換器；機櫃內：In-Rack CDU、機架分歧管） | 熱能產品之下；公司未揭露金額與機櫃內外拆分，前三季「液冷略大於燃料電池」 | PL 液冷＝機櫃外（冷卻市場 × 匯率 × 份額）＋機櫃內（FY2026 液冷營收 × lc_in × AI 液冷市場成長指數 × 份額相對值；基準 lc_in＝0） | Wattonomics v0.3.9 `WIF_Spend_fac_cool_<年>`（sha256 d3a6f86a8ed0…）；機櫃內部分（lc_in＞0 時）Siliconomics v0.22 `SIF_LiqMkt_Base`（只用成長指數） |
| 燃料電池（SOFC Hot Box；主要客戶 Bloom Energy） | 熱能產品之下；金額未揭露 | PL 燃料電池＝自建發電市場 × 匯率 × 份額 | Wattonomics v0.3.9 `WIF_Spend_self_gen_<年>` |

基準不讀 Siliconomics（lc_in＝0）；僅機櫃內占比 lc_in＞0 時，機櫃內部分讀 Siliconomics v0.22 AI 液冷市場成長。份額為 Derived（營收 ÷ 市場），FY2027 起用相對值（Assumed）；不寫回上游。

## 分層判斷（工程判斷）
- 液冷：產品線同時有機櫃內與機櫃外。機櫃內：In-Rack CDU（250kW 機櫃式 CDU 與 CDM；工商時報 2024-06 https://www.ctee.com.tw/news/20240604700492-431202）、D2C In-Rack CDU 與 MGX 機架分歧管（Computex 2025 https://refindustry.com/news/news-events/kaori-thermal-showcased-liquid-cooling-solutions-for-ai-servers-at-computex-2025/）；機櫃外：In-Row CDU、浸沒式冷卻槽、後門熱交換器。兩個來源都沒有營收拆分（未找到）。基準 lc_in＝0（全數讀 Wattonomics 機櫃外設施冷卻，比照 `vrt/`）；新增輸入「液冷營收中機櫃內占比」lc_in（Assumed，區間 0–30%），機櫃內部分讀 Siliconomics v0.22 AI 液冷市場成長指數（比照 `auras/`、`avc/`）；Sens 案例 10%／20%／30%（加權目標價 +3.4%／+6.7%／+10.0%）。
- 燃料電池：驅動是 Bloom Energy 出貨與資料中心現場發電。Wattonomics v0.3.9 有「自建發電」設備支出變數（不分技術別），故讀它；高力份額因此只是校準比例，不代表供應整個自建發電市場。Bloom 指引（2026 營收 4.4–4.6 十億美元；產能約 1 GW 增至 2 GW）標 Interested-party，只在 Recon 對帳。
- 份額寫回：不寫回上游。Siliconomics 市占表的殘差（餘額，已點名酷碼、富世達、Boyd、CoolIT、Vertiv）已含高力，機櫃內占比若寫回上游會雙重計算。

## 結果（情境 B 基準；價格 2026-11-20 收盤 923 元）
每週換價後的現行數字見 dist（2026-12-07 起換至 12-04 收盤 1,305 元；本段為 v0.1.0 首建時的 11-20 數字）。
- 加權目標價 563 元＝DCF 369（三情境 A 乘 0.3、B 0.5、C 0.2）與 Comparable 758（8 家同業前瞻 P/E 中位數 19.3 倍 × 12 個月後前瞻 EPS 39.3；相對倍數調整係數 1，因無高力 Bloomberg 歷史）各半。上檔空間 −39.0%，級距 −25%～−50%，投資建議放空。對 12-04 收盤 1,305 元為 −56.8%（落強力放空級距）；評等對價格錨點敏感，僅供註記。
- 營收 FY2026 14.15（錨點）、FY2027 21.15、FY2028 25.48；EPS 21.45、33.57、41.58（FY2027 起股數以 2026-09-30 流通股數 0.09313 十億股為底）。FY2026 錨點對財報前共識（EPS 20.74、營收 13.5）高約 3% 與 5%；對單一投顧 12-01 預估（2027 EPS 35.14、2028 48.77）低 4% 與 15%（Recon）。
- DCF 偏低的主因：終值隱含 EV／EBITDA 約 7.6 倍（WACC 8.8%、g 1.98%＝10 年期公債殖利率上限、RONIC＝WACC；終值再投資率 g ÷ RONIC 約 22%，延伸期終點年資本支出已由此推導，FCFF ÷ NOPAT＝1 − g ÷ RONIC）、終值占 EV 80%、擴產期資本支出（基準 13% 營收）使情境 B 的 FY2027 FCFF 為負、FY2028 約為零；現價隱含企業價值約為模型情境 B 的 2.6 倍。Comparable 以同業 P/E 19.3 倍計，仍低於現價 18%。兩者都低於現價是結果，不是調參的目標。
- 敏感度：加權目標價最敏感的是毛利率（−2.5pt 時 −14.6%）、營業費用率（±2pt 時 ∓11.7%）、自建發電與冷卻市場倍數（±25%／±15% 時 ±11%／±8%）；所有單一案例都不改變放空評等。

## 五個最重要的假設
1. 4Q26 營收季增 25%（範圍 15–35%；Interested-party，10 月已公布值 ×3 為 +21.5%）、毛利率 28%。
2. 液冷占熱能產品 0.52（0.45–0.60）；板式熱交換器占 FY2026 營收 15%（13–18%）（兩者均 Assumed）。
3. FY2027–FY2029 份額相對值：液冷 1.25／1.30／1.30、燃料電池 1.10／1.20／1.25（Assumed；Sens 下緣 1.00）。
4. 資本支出占營收 13%（FY2027–FY2028；Assumed，Sens +5pt 使目標價 −6.1%）；穩態（FY2032）由終值假設推導（資本支出＝折舊＋營運資金增加＋ g ÷ RONIC × NOPAT）。
5. 可轉債 40 億元（2026-10 完成，期後事項）價外列債務，轉換價 1,800（Assumed）；視為轉換使目標價 +3.0%（轉換價 1,500／2,100 時 +2.8%／+3.1%）。

## 待判斷（已先決定並標範圍；列於 xlsx README 頁與 HTML 資料狀態章）
1. 液冷與燃料電池拆分 lcs_26＝0.52。
2. 機櫃內液冷占比 lc_in：基準 0、區間 0–30%（Assumed）；預設維持，見方法判斷題 B。
3. 份額相對值（Assumed）；組合案例「份額停滯」使目標價 −8.5%（燃料電池）、−12.4%（液冷）。
4. 情境倍數（個股自訂）；建議由 Wattonomics 提供官方上下情境。
5. CB 價外列債務；預設維持。
6. 資本支出 13% 營收（穩態由終值假設推導）；預設維持。
7. FY2030–FY2032 收斂法；預設維持。
8. 同業 8 家依工作單（含 Bloom 前瞻 P/E 29 倍）；預設維持。
9. β：產業 β 1.30（Blume 後 1.20）對高力自身 1.68（資料商，第三方；單一來源）；預設維持產業 β，見方法判斷題 E。
10. 價格錨點 11-20；預設維持。

## 資料缺口（未找到者不編造）
1. 年報 IFRS 8 分部原文與前三大客戶比重。
2. 液冷與燃料電池金額（lcs_26 Assumed）。
3. FY2026 板式熱交換器占比（phe_26 Assumed）。
4. CB 轉換價、票面利率、賣回條件；發行完成時點簡報主文（10 月）與問答（3Q）不一致，採 10 月期後事項。
5. FY2026 資本支出金額與橋科廠逐年支出。
6. FY2027／FY2028 共識（只有單一投顧 12-01 預估，列在 Recon）。
7. 高力 Bloomberg 前瞻倍數歷史（`tools/data/fwd_mult_hist.csv` 無 8996.TW，係數＝1）。
8. 按攤銷後成本衡量之金融資產－流動 0.071 十億元是否質押：未找到，不計入現金。
9. 11 月月營收與 4Q26 實績尚未公布。
10. 同業前瞻 EPS 頁面日期與 11-20 收盤不一致（富世達、Bloom、Alfa Laval）。
11. 價格檔缺 8996.TW、BE、ALFA.ST：每週換價不會更新這三個代號，需主串補價格檔。（2026-12-07 已補進錨點檔與收盤檔，地圖 v0.6.75。）

## 方法判斷題（待決策者；均不改基準）
- A. FY2030–FY2032 不讀上游：Wattonomics 2032 ÷ 2029 約 −37%，本模型用收斂法而不跟隨；若改為跟隨 Wattonomics，加權目標價約 500–510（獨立核對者估算，未納入基準）。
- B. 機櫃內占比 lc_in：基準 0；10%／20%／30% 加權目標價 +3.4%／+6.7%／+10.0%；評等要在占比約 70% 以上才由放空轉中立（整本重算試算：50% 時 657、−28.9%，70% 時 694、−24.8%；超出 0–30% 區間，只作門檻檢驗）。
- C. DCF 約為 Comparable 的 0.5 倍：主因 RONIC＝WACC 與 g＝rf（1.98%，受無風險利率封頂）；同業 P/E 法隱含高於 WACC 的長期報酬。DCF 權重 0.3／0.7 見 Sens。
- E. β 單一來源：基準用產業 β，不含高力自身 β 1.68；若納入自身 β 並取中位數，β 約 1.39、加權目標價約 −3%（核對者估算，未納入基準）。

## 建議補進 Siliconomics／Wattonomics
1. Wattonomics：自建發電設備支出拆技術別（燃料電池、燃氣渦輪、往復機）。
2. Wattonomics：設施冷卻與自建發電的官方上下情境；2030–2032 更換與服務需求。
3. Siliconomics／Wattonomics：機櫃內外液冷邊界與每 GW 內容對照。
4. 板式熱交換器（熱泵、加熱器等通用熱交換）上游變數。

## 主串處理（本版不做）
- CI 建檔目標（`.github/workflows/ai-semis-build.yml`）、`peers.csv`／`universe.csv`（相對倍數用高力 Bloomberg 歷史）、地圖整合（`extract_models.py`、`build_xlsx.py`、`prices.csv`、`model_status.csv`、地圖版號）。
- 版本文字：新建模型，無前一版，未使用 `tools/ver_note.py`（該工具只改既有 README 的前版文字）。

## 檢查結果（2026-12-07）
check_company_html、check_layout_v13 --xlsx（ok；全頁參數代號警告為上游變數名與共用模組標籤）、check_sens_coverage --require-keycol（39 鍵皆涵蓋或合格豁免）、check_governance --html、check_display（不適用）、baseline_coordination（0 項不符）、check_zero_rows、check_segments、check_cached_values、check_rating_gate（不適用）、check_in_layout 皆通過；xlsx 無錯誤值；DCF 頁 WACC 與淨現金（nc_bs）核對列為 0。
