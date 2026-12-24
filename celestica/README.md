# Celestica（CLS）個股模型 v0.2

## v0.2（2026-12-25）：樂觀情境的產業量改回不打折、同業加智邦並改用未來 12 個月共識

起因：2026-12-24 逐檔檢查發現舊版三個情境都讀打折後的產業量，與全庫定義（樂觀＝原始顆數）不符；之後由沒有參與製作的代理重算挑戰，本節是兩輪修正後的最終結果。以下都對 2026-12-23 收盤 227.73 美元；「修正前」＝v0.1 換到同一收盤價。

| 改動 | 舊 | 新（低–高） | 標記 | 只改這一項 | 依序累加 |
|---|---|---|---|---|---|
| 樂觀情境 2028、2029 年產業量 | ×0.653、×0.557（同基準） | ×1；基準不變 | 定義更正 | 245.22（+7.7%） | 245.22 |
| 保守情境 2028、2029 年產業量 | ×0.653、×0.557（同基準） | ×0.600、×0.512（上游保守係數） | Assumed | 209.21（−8.1%） | 242.92 |
| 同業名單與未來 12 個月每股盈餘 | 5 家；10–11 月頁面倍數 | 加智邦；六家都用收盤 ÷ 共用同業表（Flex 11.9、Jabil 12.7、鴻海 9.5、廣達 9.1、緯穎 8.0、智邦 12.5 倍） | 判斷；Interested-party | 201.58（−11.5%） | 231.71 |
| 同業法每股盈餘的時點 | FY2028 全年 | 股價日＋12 個月起算 12 個月，依天數加權（12-23：FY2028 占 97.8%），由 `ntm_x` 自動推算 | Derived | 211.46（−7.1%） | 231.40（+1.6%） |

- **目標價 211.51（−7.1%，中立）→ 231.40（+1.6%，中立）。** 現金流折現 254.24、同業比較未調整 261.43、調整後 208.56（係數 0.798，中位數 10.74 倍）。另一側讀數 207.30（−9.0%，中立）。
- **做法**：`um28/29_A／B／C` 讀現行 `markets/memory/market.py` 的 `SCEN_UNITS`。ASIC 與交換器兩個市場一起改，因為 AI IT 資本支出（`SIF_AIITCapex_Base`）已含同一個基準係數；係數只在市場端乘一次，份額另計，沒有重複折減。只有 ASIC 市場不打折、交換器仍打折是 212.69（−6.6%，中立）。
- **同一批客製晶片的另一種讀法**：Broadcom 等檔對 TPU 與其他客製晶片用 0.95（2028）、0.805（2029），本檔基準用全庫共用的 0.653、0.557。依裁定基準不改，並列：只改 ASIC 系統市場的基準與保守情境是 249.96（+9.8%，中立）。
- **目標價上修全部來自樂觀情境，而且是三件事疊加**：產業量不打折、ASIC 份額升到 2026 年的 2.3 倍、CCS 利益率 9.8%–10%；資本支出又只占營收 2%（2026 前三季 5.1%）。樂觀的份額與利益率改用基準值是 213.21（−6.4%）；2028 年起資本支出占 3.5% 是 220.23（−3.3%）；都是中立。
- **兩種方法是否一致**：只看現金流折現 +11.6%、只看同業（調整後）−8.4%、不做歷史倍數調整 257.84（+13.2%），都是中立。
- **會翻評等的條件**：三個情境都不打折 300.18（+31.8%，買進）；AI 市場停在 2026 年 152.86（−32.9%，放空）；份額全取低值 167.53（−26.4%，放空）。同業只用美股兩家是 283.71（+24.6%，中立），貼近買進線 284.66。只用台灣三家 206.03、不加智邦 232.08、情境權重 30／50／20 是 243.46（+6.9%），都是中立。放空線 170.80。
- **智邦的共識是財報前的**：FactSet 2026-10-14，早於 11 月第三季財報，也早於出口管制名單事件；股價已因單一事件大跌。它不是決定中位數的兩家（鴻海、Flex），現在影響是零；倍數跌破 11.9 倍以後會開始拉低中位數。
- **最脆弱的假設**：2028 年的產業量與份額。
- **沒改**：份額路徑、利益率、資本支出占比、情境權重 25／50／25（其他幾檔是 30／50／20，由主線統一）；鴻海、廣達的共識是 10-12 頁面，早於第三季財報，財報後數字查不到。

> 以下各節是 v0.1（2026-12-21，12-18 收盤）的說明；數字以本節為準，欄位與檔案說明仍適用。


- 版本日：2026-12-21；現價：2026-12-18 收盤 243.80 美元（`markets/invest_map/data/closes_extra_20261221_b2.csv`）。
- 會計年度：曆年制。資產負債表日 2026-09-30（第三季 10-Q），評價日 2026-12-31；2026 年＝前三季實績＋第四季指引中點（營收 6.425、調整後營業利益率 8.7%、調整後 EPS 3.47、GAAP EPS 3.278）。
- 結論：加權目標價 212.86 美元、上檔 −12.7%，**中立**。DCF（情境加權）217.80（A 278／B 220／C 154）；Comparable 207.91（同業中位數 10.63 倍 × 2028 年調整後 EPS 21.63〔三情境加權；情境 B 22.09〕× 相對倍數調整 0.905）；各占一半。收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B）+6.77 十億美元，通過（評等為中立，關卡不影響）。
- **兩讀數（三層協調 C4）**：Siliconomics v0.24 把 CY2027–CY2029 標為「待定／對帳中」，並列兩讀數（Coord 頁；`coord_alt.json`）：現行基準讀數 212.86（−12.7%，中立）；另一側讀數（情境 B、C 的產業量 × Wattonomics 換算比值 0.781）186.78（−23.4%，中立）。照固定規格情境 A 不縮放；若情境 A 也縮放為 174.67（−28.4%，放空），只供對照、不進兩讀數表（見待判斷）。
- 上游：Siliconomics v0.24 快照（`SIF_AIITCapex_Base`、`SIF_UnitsPlat_tpu`、`SIF_UnitsPlat_oth`、`SIF_UnitsCoef_Base`、`SIF_it_TPU`、`SIF_it_ASIC`、`SIF_DeployGW_AltRatio_*`）、AI 網通市場模型 v0.2.3（`markets/network`，Mkt 頁「資料中心交換器」÷「AI IT 資本支出」＝交換器強度）；建置時逐值核對。

## 檔案與建置

| 檔案 | 內容 |
|---|---|
| `data/inputs/in.csv` | 全部輸入（名稱、值、單位、標記、低、高、來源、日期、說明），143 列（含兩讀數係數 `wta_27`／`28`／`29`，現行＝1） |
| `data/facts_celestica.csv` | 歷史財報帳本（FY2023–FY2025 與 2026 前三季；SEC 10-K、10-Q、8-K 新聞稿、XBRL；99 列，加總核對 0） |
| `model_celestica.py` | 模型（三情境 FY2027–FY2032、DCF、Comparable、反推 DCF）；每個數字同時帶 Python 值與 Excel 算式 |
| `sens_celestica.py` | 敏感度 89 案（整本重算），寫 `data/sens_v01.json` |
| `build_celestica.py` | 寫活頁簿（README、In、Hist、PL、DCF、Val、RevDCF、Recon、Sens、Coord、Sources）；Coord 頁上半是兩讀數表（`tools/coord/coord.py` add_sheet），下半是讀取的上游層級 |
| `coord_alt.json` | 兩讀數快照（`tools/coord/alt_run.py celestica` 整本建置兩次、LibreOffice 重算後讀 Val 頁） |
| `check_celestica.py` | 核對：成品值＝程式值、錯誤值 0、核對列 0、評等＝規則、不得出現的字樣 0 |
| `gen_html_json.py`、`html.json` | 公司 HTML 的設定 |
| `make_v01.sh` | 一鍵建置（`SENS=1` 重跑敏感度） |
| `dist/20261225_Celestica個股模型_v0.2.xlsx`、`.html` | 成品 |
| `markets/stock_pages/src/celestica.py` | 個股閱讀頁 v2.0 產生程式（`site/celestica.html`、`ledger/celestica.json`） |

```
# 改了輸入或算式後先重跑兩讀數快照（alt_run.py 的建檔指令取自 .github/workflows/ai-semis-build.yml targets；
# targets 尚未列 celestica 時，用只含下列一行的暫存 workflow 跑同一支 alt_run.py：
#   "celestica|python3 celestica/build_celestica.py --sens celestica/data/sens_v01.json|celestica/dist"）
python3 tools/coord/alt_run.py celestica
SENS=1 bash celestica/make_v01.sh
python3 markets/stock_pages/src/celestica.py markets/stock_pages/site/celestica.html markets/stock_pages/ledger/celestica.json
bash celestica/make_v01.sh   # 再跑一次，核對也掃閱讀頁
```

## 方法

- 營收分兩個分部（公司揭露口徑）：CCS（Connectivity & Cloud Solutions：Communications＝Networking＋其他、Enterprise＝Compute & Storage）與 ATS（航太國防、工業、醫療、資本設備）。
- **AI 營收拆成兩條，各自讀上游的量**：
  - **AI 資料中心交換器**（Networking 中 AI 部分；800G／1.6T 白牌與 JDM 交換器）＝AI IT 資本支出（Siliconomics v0.24）× 交換器強度（網通模型 v0.2.3：資料中心交換器市場 ÷ AI IT 資本支出）× CLS 份額（2026 年校準 19.9%）× 份額路徑倍數 `swk*`。
  - **AI 客製 ASIC 運算平台**（Compute & Storage 中 AI 部分；TPU 等 ASIC 整機櫃）＝ASIC 系統市場（Siliconomics：TPU 與其他 ASIC 出貨顆數 × 每顆 IT 資本支出 × 基準顆數係數）× CLS 份額（2026 年校準 3.85%）× 份額路徑倍數 `cpk*`。
  - 2026 年校準：Networking 11.8 中 AI 85%、Compute & Storage 5.6 中 AI 80%（公司只說「大部分」，標 [Assumed]）。下限錨點：10-Q 揭露 HPS（設計參與）前三季營收約 59 億美元（寫在 Networking 段落），約占 Networking 前三季 83.27 億的 71%；HPS 之外還有代工的 AI 交換器，所以 85% 高於此錨點。Compute & Storage 沒有可直接對照的揭露。
  - **兩讀數**：情境 B、C 的 AI IT 資本支出與 ASIC 系統市場 CY2027 起 × `wta_27`／`28`／`29`（現行＝1；另一側讀數建置時＝`SIF_DeployGW_AltRatio_<年>`，CY2030 起沿 `wta_29`）；情境 A 不縮放；2026 年校準份額讀未縮放值（`tools/coord/README.md` 固定規格）。
- **非 AI**：Networking 非 AI、儲存、ATS 各自成長率（三情境）。
- **2026 錨點**：三塊營收（Networking、Compute & Storage、ATS）依公司第三季法說的全年說法，按「前三季實績＋第四季指引」縮放（係數 1.00001）。
- 獲利：調整後營業利益＝CCS 營收 × CCS 分部利益率＋ATS 營收 × ATS 分部利益率（公司口徑「segment margin」）。GAAP＝調整後 − 股票薪酬 − 無形資產攤銷 − 重組與其他；再扣淨財務成本、稅（21%）。
- DCF：FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金變動；WACC 由 CAPM，β＝自算產業 β「US 伺服器／EMS」β_u 1.322（Analogy）依市值 D/E 以 Hamada 重新加槓桿＝1.357；rf 4.98%（2026-12-18 美國 10 年期公債）；WACC 11.52%；終值＝NOPAT ×（1＋g）×（1 − g／RONIC）÷（WACC − g），g 3%；期中折現；2026 第四季自由現金流 `stub_fcf` 0.0475 十億美元（Interested-party：全年指引 4.6 億 − 前三季 4.125 億）計入淨現金；推到 12 個月後。
- Comparable：同業前瞻 P/E 中位數 × 2028 年調整後 EPS（目標時點起算的 12 個月），乘相對倍數調整（本公司 10 年前瞻 P/E 中位數 9.28 ÷ 同業 10 年中位數，夾在 0.5–2；`tools/relative_multiple.py` 規則）＝0.905。
- 評等依常設規則；收支關卡未過且評等為買進以上時改為「收支不足」。不另加論點關卡。

## 命題與核心問題（依序）

1. **對上投資主軸**：算力硬體屬「靠出貨量」的段，12-15 方向表為偏空。Celestica 不同在兩點：交換器以 JDM（共同設計）供應雲端大客戶的 800G／1.6T 白牌交換器，AI 客製 ASIC（TPU 等）整機櫃是設計參與而非只組裝 [Interested-party：公司法說]；2026E AI 營收約 14.5 十億美元、占營收 69%，模型基準 2027 年 82%。核心問題：這份設計參與能不能把份額守住到 2028 年以後，因為量本身會跟著 ASIC 出貨走。
2. **市場定價與營運現實**：現價是 2027 年共識調整後 EPS 22.24 的 10.96 倍，略高於 5 家同業中位數 10.63 倍；反向 DCF 要 WACC 9.35%（模型 11.52%）、或長期利益率 10.1%（模型基準 8.25%）、或營收 ×1.27。模型基準 2027 年營收 40.0、調整後 EPS 21.45（公司 2027 年說法 40、21.5，共識 22.24，差 −3.5%）；差在 2028 年以後：Siliconomics v0.24 的基準顆數係數 2028 年 0.653、2029 年 0.557，ASIC 系統市場 2027 年 227.5 → 2028 年 179.6 十億美元（−21%），基準營收 2028 年 41.18、2029 年 40.69 持平。最主要證據可驗證：公司法說的 2026／2027 營收與 EPS 說法、Siliconomics 出貨顆數。承重而沒有實證的是 2027–2029 年份額路徑倍數 `swk*`、`cpk*` 與 2026 年 AI 比例 [Assumed]。
3. **上檔空間**：DCF 217.80、同業法 207.91，各半得 212.86（−12.7%），中立；兩讀數的另一側 186.78（−23.4%，中立）。分析師平均目標價 450.29（約 2027 年共識 EPS 22.24 的 20.2 倍），模型低一半以上，**主因是估值水準**：同業法用 5 家同業中位數 10.63 倍 × 相對倍數調整 0.905（約 9.6 倍）× 2028 年 EPS，DCF 用 WACC 11.52%。ASIC 顆數打折不是主因：係數＝1 時只到 255.73（+4.9%，仍中立）。下行：份額全取區間低值 159.32（−34.6%）、AI 營收 ×0.8 177.99（−27.0%）皆為放空。

## 敏感度

- 82 案，**5 案改變評等**（全部變放空）：份額全取區間低值（159.32）、AI 營收 2027–2032 ×0.8（177.99）、AI IT 資本支出與 ASIC 系統市場 2027 年起持平在 2026 年（142.86，極端案）、情境權重全押 C（154.54）、另一側讀數連情境 A 也縮放（174.67，只供對照）。照 C4 規格的另一側讀數（186.78、−12.3%）仍中立。沒有一案變買進；最高為份額全取高值 253.20（+3.9%）、ASIC 顆數係數＝1 255.73（+4.9%）。評等邊界：到買進要 304.75（+43.2%），到放空是 182.85（−14.1%）。
- 承重輸入：
  1. AI 份額路徑倍數 `swk*`、`cpk*` [Assumed]：交換器 ×0.85／×1.15 −6.7%／+5.9%；ASIC ×0.85／×1.15 −5.0%／+4.0%；全取低／高 −25.1%／+19.0%；2028 年起不再增加 −8.1%。
  2. Siliconomics 量 `aic_*`、`u_tpu`、`u_oth`、`ucoef_*` [Derived：Siliconomics v0.24]：顆數係數＝1 +20.1%；CY2027–CY2029 AI IT 資本支出 ×0.8／×1.2 ∓6.3%；ASIC 系統市場 ×0.8／×1.2 ∓4.4%；另一側讀數（情境 B、C 縮放）−12.3%、三情境都縮放 −17.9%。
  3. CCS 分部利益率 `mccs*` [Interested-party：公司 2027 年 9% 說法，之後 Assumed]：±1pt ∓10.8%。
- 同業名單：只用美股 EMS（Flex、Jabil）288.69（較基準 +35.6%、上檔 +18.4%，中立）；只用台灣伺服器代工 185.92；不含 Jabil 197.80；不加相對倍數調整 223.82；改用本公司倍數 227.45。
- 估值：β_u ∓0.3 +7.0%／−5.3%；WACC ∓1pt +5.0%／−4.2%；ERP 4%／6% +6.1%／−4.8%。

## 同業（看結果前定好）

| 同業 | 代號 | 理由 |
|---|---|---|
| Flex | FLEX | 美股 EMS，資料中心電源與機櫃整合 |
| Jabil | JBL | 美股 EMS，雲端與 AI 資料中心基礎設施 |
| 鴻海 | 2317.TW | 整櫃組裝最大廠，也做交換器 |
| 廣達 | 2382.TW | 雲端 ODM，含 ASIC 機櫃 |
| 緯穎 | 6669.TW | 雲端白牌伺服器 ODM（直接對手） |

缺：Sanmina（SANM）、Accton 智邦（2345.TW）收盤檔沒有。同業前瞻 P/E 原值日期 10-21 至 11-06，按 12-18 收盤換算（假設共識 EPS 不變）；Jabil 12 月財報後股價跳漲，倍數可能偏高（敏感度一案）。

## 決策紀錄

- D1（2026-12-21）：同業名單在看結果前依業務重疊定為 5 家（上表）。相對倍數調整照 `tools/relative_multiple.py`（本公司與 5 家同業都在十年倍數資料檔）。
- D2（2026-12-21）：AI 營收拆成交換器與 ASIC 運算平台兩條，量各讀上游：交換器讀網通模型的「強度」（交換器市場 ÷ AI IT 資本支出），金額讀 Siliconomics v0.24；ASIC 讀 Siliconomics 出貨顆數 × 每顆 IT 資本支出 × 基準顆數係數。網通模型 v0.2.3 的 CY2028–CY2029 AI IT 資本支出高於 Siliconomics，不讀其金額（同 Amphenol D3）。
- D3（2026-12-21）：2026 年 AI 比例 Networking 85%、Compute & Storage 80%（公司只說「大部分」，Assumed，區間 0.75–0.95／0.65–0.9）。
- D4（2026-12-21）：β 用自算產業 β「US 伺服器／EMS」（Analogy）。
- D5（2026-12-21）：2027 年份額路徑倍數（交換器 1.225、ASIC 1.75，基準）校準到公司 2027 年營收說法 40 十億美元附近；2028 年以後倍數是判斷 [Assumed]，三情境分開。
- D6（2026-12-21）：毛利與營業費用拆分只作顯示（`opx_r` 2.2%），不影響營業利益（營業利益由分部利益率決定）。
- D7（2026-12-21）：遞延稅資產、退休金負債未計入估值橋（金額小，同專案其他美股模型口徑）。
- D8（2026-12-21，獨立核對後修正，版本仍 v0.1）：依三層協調規則 C4 並列兩讀數。新增 `wta_27`／`28`／`29`（現行＝1）、`coord_alt.json`、Coord 頁兩讀數表（`tools/coord/coord.py`；另加具名範圍 `tp_comp_adj` 供並列調整後 Comparable），橫幅與閱讀頁並列。前：只有 Sens 一案「AI 營收 × 讀數比 ÷ 2026 讀數比」189.85（−22.1%）；後：另一側讀數 186.78（−23.4%，中立；照規格情境 A 不縮放、不重算校準份額），刪除原重新校準一案，改為照規格的一案（186.78，與 Coord 相同）＋對照一案「三情境都縮放」174.67（−28.4%，放空）。基準 212.86、中立不變；敏感度 81 → 82 案、改變評等 4 → 5 案。
- D9（2026-12-21，獨立核對後更正）：模型低於分析師共識的歸因。前：「主因是 2028 年 ASIC 顆數打折」；後：主因是估值水準（同業 10.63 倍 × 0.905、WACC 11.52%；共識目標價約 2027 年 EPS 的 20.2 倍），顆數係數改 1 只到 255.73。命題（README、活頁簿 README!A5、閱讀頁重點觀察）同步改。數值不變。
- D10（2026-12-21，獨立核對後更正）：文字更正。Comparable 的 EPS 前寫 22.09（情境 B），後改 21.63（三情境加權，Val!B35）；stub 前寫「Assumed 0.475」，後改 0.0475 十億美元、Interested-party（與 in.csv 一致）。數值不變。
- D11（2026-12-21，獨立核對後更正）：標記。閱讀頁「白牌交換器與客製 ASIC 平台由它設計」加 [Interested-party]（活頁簿 README!A3 同）；`nwc_r` 0.08 由 Derived 改標 Assumed（區間 0.04–0.12，in.csv 說明欄記更正）。數值不變。
- D12（2026-12-21，獨立核對後補充）：AI 比例 85%／80% 的下限錨點：HPS 前三季約 59 億美元、約占 Networking 71%（2026 第三季 10-Q），寫進 in.csv `ai_net26`、`ai_cs26` 說明與本檔「方法」。數值不變（仍 85%／80%）。

## 資料缺口與待確認

- AI 營收公司不揭露（只說 CCS 大部分是 AI 與雲端）；兩條 AI 營收的 2026 年比例為假設（D3）。
- 2023 年調整後 EPS 未取得（Hist 只列 2024 年起）。
- 2027 年以後共識：stockanalysis 細項需付費；2027 年 EPS 22.24 取自 TIKR（11-03）；2028 年共識未取得。
- 同業前瞻 P/E 原值日期較舊（10-21 至 11-06）；Sanmina、智邦不在收盤檔。
- Siliconomics 2028 年基準顆數係數 0.653 是本模型最大的單點來源差（係數＝1 時 +20%），值得在 Siliconomics 端複核。

## 待判斷

- 另一側讀數要不要連情境 A 一起縮放：固定規格以「情境 A＝供給側讀數」為由不縮放，但本公司三情境的上游市場相同（情境 A 讀 Siliconomics 基準、差在份額）。照規格 186.78（中立）；連 A 一起縮放 174.67（放空）。預設照規格，交方法線判斷。

- 2028 年以後 ASIC 出貨量讀 Siliconomics 打折後（基準）或打折前：預設讀基準。交方法線複核。
- 同業名單是否改為美股 EMS 為主：只用 Flex、Jabil 時加權 288.69（+18.4%），仍中立。預設維持 5 家。
- 是否另外建立「EMS／ODM」自算 β 組。

## 整合（2026-12-21 完成）

- AI 算力地圖 v0.6.87 新增 CLS（伺服器組裝；次產業內優先序 7；公司重要性 2、市場位置 4，依優先序換算，標 [判斷]）；`universe_ai_semis_v0.2.7.csv`、`judgement.csv`、`model_status.csv`、`prices.csv`、`extract_models.py` SEMIS_V2、公司檔案 `markets/invest_map/profiles/CLS.md`；`tools/target_summary/universe.csv`、`peers.csv`。實體 AI 地圖、AI 軟體地圖不列。
- 閱讀頁清單加一列（主圖 AI 算力地圖）；`tools/drive_sync/manifest.csv` 加 `celestica/dist`；`ai-semis-build.yml` 觸發路徑與重建比對 targets 加 `celestica`（`alt_run.py` 的建檔指令改由此讀）。
- 每週換價：同 Amphenol，由 `tools/weekly_px/run_buyers.sh` 重建（快照 `sens_celestica.py`，之後 `tools/coord/alt_run.py celestica` 重跑兩讀數快照 → `make_v01.sh`）；PR 試跑範圍（`preflight_scope.py`）加 `celestica`。CLS、FLEX、JBL、2317.TW、2382.TW、6669.TW 原已在抓價清單。
- 兩讀數：`siliconomics/builder/seed/coord_meta_v0.20.json` 的 `hardware_companies` 與 `depends_on_years`（CY2026–CY2029，同其他硬體個股）加 `celestica`，重匯 `siliconomics/data/baseline_status.json`；`tools/baseline_coordination/check.py` 0 項不符（第 6 項：成品 HTML 含「對帳中」「兩讀數目標價」）。Siliconomics 閱讀頁（`tools/nomics_pages`）的硬體個股家數 62 → 63 隨之重產。

以下為建置者原列的整合待辦（保留紀錄）：

以下共用檔本輪沒有修改，由整合者加入：

- `.github/workflows/ai-semis-build.yml` targets 加一列（`tools/coord/alt_run.py` 的建檔指令取自這裡）：
  `"celestica|python3 celestica/build_celestica.py --sens celestica/data/sens_v01.json|celestica/dist"`
- `siliconomics/builder/seed/coord_meta_v*.json` 的 `hardware_companies` 加 `celestica`，重匯 `baseline_status.json`（`tools/coord/README.md` 第 5 步）。

- 閱讀頁清單 `markets/stock_pages/manifest.csv` 加一列：
  `celestica,Celestica,v2.0,20261221,v0.1,2026-12-18,20261221_Celestica_個股閱讀頁_v2.0.html,AI 算力地圖`
- 每週換價 `software_ai/data/tools/weekly/targets.json` 加一列（現行格式）：
  `"celestica": {"make": "make_v01.sh", "code": "CLS"}`
  （Amphenol 等硬體模型是由 `tools/weekly_px/run_buyers.sh` 重建；若沿用該作法，改在 run_buyers.sh 加 `celestica`（快照 `sens_celestica.py` → `make_v01.sh`），並把 CLS、FLEX、JBL 加入抓價清單。`model_celestica.py` 已有換價程式，`PX_SYM` 見檔內。）
- `tools/drive_sync/manifest.csv` 加：`celestica/dist/*,02-AI供應鏈/個股模型/硬體供應鏈/,硬體供應鏈,AI供應鏈`
- AI 算力地圖 `markets/invest_map/data/inputs/judgement.csv` 地位兩列（建議次產業「伺服器組裝」，次產業內優先序 7；市場位置依優先序換算 ≥6→4；標 [判斷]）：

| 代號 | 次產業 | 重要性（1–3） | 市場位置（1–4） | 依據 | 標記 |
|---|---|---|---|---|---|
| CLS | 伺服器組裝 | 2 | 4 | 雲端大客戶 800G／1.6T 白牌與 JDM 交換器、AI 客製 ASIC 整機櫃主要供應者；CCS 占 2026E 營收約 83%、2026 年營收約 21.0 十億美元（公司法說與第四季指引，Interested-party）；AI 約占營收 69%（本專案個股模型 v0.1，Assumed） | [Interested-party]／[Assumed] |

  對應列格式：`地位,CLS,公司重要性（1–3）,2,Celestica,<依據>`、`地位,CLS,市場位置（1–4）,4,Celestica,<依據>`。實體 AI 地圖、AI 軟體地圖不列。
- `markets/invest_map/data/model_status.csv` 可加：`CLS,新建模型 v0.1（2026-12-21）；2026 第三季 10-Q 已滾入；模型現價為 12-18 收盤`。
