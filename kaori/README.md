# kaori — 高力熱處理（8996.TW）個股模型 v0.1.0（2026-12-07）

AI 供應鏈：電源與散熱（機櫃外液冷）與現場發電（燃料電池熱組件）。命題＝高力的熱能產品營收是 Wattonomics 機櫃外冷卻市場與自建發電市場乘以高力份額；板式熱交換器為個股成長率。單位：十億新台幣（NT$B）、EPS 新台幣（基本）；會計年度＝日曆年；歸屬母公司淨利以合併稅後淨利近似（非控制權益 < 1%）。

價格錨點：2026-11-20 收盤 923 元（工作單；`markets/invest_map/data/closes_extra_20261207_new2.csv`）。2026-12-04 收盤 1,305 元（兩週 +41%）只作註記，不進估值；同一加權目標價對 1,305 元的上檔空間見 xlsx README 頁。同業收盤取自 `markets/prices/anchor_20261120.csv`（雙鴻 3324.TWO 794）與同一額外收盤檔。

## 檔案
- `build_kaori.py`、`build_part2.py`、`build_part3.py`：建置（`WEEKLY_PX_FILE=markets/prices/anchor_20261120.csv python3 kaori/build_kaori.py <xlsx>`，再以 `tools/xlsx_recalc.py` 重算；part2／part3 由 build_kaori.py 載入）。**建置必須指定錨點收盤檔**，否則每週換價掛鉤會用最新收盤覆蓋同業報價。
- `sens_kaori.py`、`sens.json`：業務主因敏感度快照（整本重建；In 頁改動後重跑，否則 Sens 頁模型狀態為 STALE）。
- `px_inputs.json`：每週換價清單（手寫；`8996.TW`、`BE`、`ALFA.ST` 不在 `markets/prices` 的收盤檔，換價時略過，見資料缺口 11）。
- `rowmap.json`、`gen_html_json.py`、`html.json`：HTML 設定（html.json 由產生器寫，勿手改）。
- `segments.json`：分部宣告。
- `dist/`：xlsx（LibreOffice 重算）與 html 各一個（檔名日期 20261207）。

## 營收分部與上游讀取
| 產品線 | 公司揭露 | 模型列 | 讀取的上游層（名稱、版本） |
|---|---|---|---|
| 板式熱交換器（含加熱器與其他） | 公司只揭露比重（FY2025 約 26%、1H26 17.3%、前三季略低於 20%）；加熱器未單列 | PL 板式熱交換器 | 無上游基準：個股 Assumed 成長率（建議補進 Siliconomics／Wattonomics） |
| 液冷（機櫃外 CDU、浸沒槽、熱交換） | 熱能產品之下；公司未揭露金額，前三季「液冷略大於燃料電池」 | PL 液冷＝冷卻市場 × 匯率 × 份額 | Wattonomics v0.3.9 `WIF_Spend_fac_cool_<年>`（sha256 d3a6f86a8ed0…） |
| 燃料電池（SOFC Hot Box；主要客戶 Bloom Energy） | 熱能產品之下；金額未揭露 | PL 燃料電池＝自建發電市場 × 匯率 × 份額 | Wattonomics v0.3.9 `WIF_Spend_self_gen_<年>` |

不讀 Siliconomics v0.22（含 AI 液冷變數）。份額為 Derived（營收 ÷ 市場），FY2027 起用相對值（Assumed）；不寫回上游。

## 分層判斷（工程判斷）
- 液冷：公司原文為浸沒式冷卻槽與客製 CDU 模組、近一二年增加直接晶片冷卻；媒體補充水冷歧管、後門熱交換器。這些都在機櫃外或機櫃邊，歸設施冷卻，讀 Wattonomics 廠房拆分，比照 `vrt/`。機櫃內冷板與機櫃內歧管若有營收，占比未揭露（未找到）；本版視為 0，避免把機櫃外 CDU 重複計入機櫃內市場。若日後取得占比，需拆出讀 Siliconomics 的子線。
- 燃料電池：驅動是 Bloom Energy 出貨與資料中心現場發電。Wattonomics v0.3.9 有「自建發電」設備支出變數（不分技術別），故讀它；高力份額因此只是校準比例，不代表供應整個自建發電市場。Bloom 指引（2026 營收 4.4–4.6 十億美元；產能約 1 GW 增至 2 GW）標 Interested-party，只在 Recon 對帳。
- 份額表：Siliconomics 份額表餘額已點名酷碼、富世達、Boyd、CoolIT、Vertiv，高力屬餘額。

## 結果（情境 B 基準；價格 2026-11-20 收盤 923 元）
- 加權目標價 569 元＝DCF 379（三情境 A 乘 0.3、B 0.5、C 0.2）與 Comparable 759（8 家同業前瞻 P/E 中位數 19.3 倍 × 12 個月後前瞻 EPS 39.4；相對倍數調整係數 1，因無高力 Bloomberg 歷史）各半。上檔空間 −38.3%，級距 −25%～−50%，投資建議放空。對 12-04 收盤 1,305 元為 −56.4%（落強力放空級距）；評等對價格錨點敏感，僅供註記。
- 營收 FY2026 14.15（錨點）、FY2027 21.15、FY2028 25.48；EPS 21.45、33.63、41.66。FY2026 錨點對財報前共識（EPS 20.74、營收 13.5）高約 3% 與 5%；對單一投顧 12-01 預估（2027 EPS 35.14、2028 48.77）低 4% 與 15%（Recon）。
- DCF 偏低的主因：終值隱含 EV／EBITDA 約 7.6 倍（WACC 8.8%、g 1.98%＝10 年期公債殖利率上限）、終值占 EV 80%、擴產期資本支出（基準 13% 營收）使情境 B 的 FY2027 FCFF 為負、FY2028 約為零；現價隱含企業價值約為模型情境 B 的 2.5 倍。Comparable 以同業 P/E 19.3 倍計，仍低於現價 18%。兩者都低於現價是結果，不是調參的目標。
- 敏感度：加權目標價最敏感的是毛利率（−2.5pt 時 −14.7%）、營業費用率（±2pt 時 ∓11.8%）、自建發電與冷卻市場倍數（±25%／±15% 時 ±11%／±8%）；所有單一案例都不改變放空評等。

## 五個最重要的假設
1. 4Q26 營收季增 25%（範圍 15–35%；Interested-party，10 月已公布值 ×3 為 +21.5%）、毛利率 28%。
2. 液冷占熱能產品 0.52（0.45–0.60）；板式熱交換器占 FY2026 營收 15%（13–18%）（兩者均 Assumed）。
3. FY2027–FY2029 份額相對值：液冷 1.25／1.30／1.30、燃料電池 1.10／1.20／1.25（Assumed；Sens 下緣 1.00）。
4. 資本支出占營收 13%（FY2027–FY2028；Assumed，Sens +5pt 使目標價 −6.1%）；穩態收斂到折舊 ×（1＋5g）。
5. 可轉債 40 億元（2026-10 完成，期後事項）價外列債務，轉換價 1,800（Assumed）；視為轉換使目標價 +2.9%。

## 待判斷（已先決定並標範圍；列於 xlsx README 頁與 HTML 資料狀態章）
1. 液冷與燃料電池拆分 lcs_26＝0.52。
2. 機櫃內液冷占比視為 0；預設維持。
3. 份額相對值（Assumed）；組合案例「份額停滯」使目標價 −8.5%（燃料電池）、−12.4%（液冷）。
4. 情境倍數（個股自訂）；建議由 Wattonomics 提供官方上下情境。
5. CB 價外列債務；預設維持。
6. 資本支出 13% 營收；預設維持。
7. FY2030–FY2032 收斂法；預設維持。
8. 同業 8 家依工作單（含 Bloom 前瞻 P/E 29 倍）；預設維持。
9. β：產業 β 1.30（Blume 後 1.20）對高力自身 1.68；預設維持產業 β。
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
11. 價格檔缺 8996.TW、BE、ALFA.ST：每週換價不會更新這三個代號，需主串補價格檔。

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
