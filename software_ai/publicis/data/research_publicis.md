# Publicis Groupe（PUB）研究包

擷取日：2026-12-21。
- 金額單位為百萬歐元（EUR M），另註者除外。
- 標記用 Verified／Interested-party／Analogy／Assumed／Derived。
- 逐筆數字見 `facts_publicis.csv`（78 筆，每筆附出處與標記）。
- SEC 請求的 User-Agent 用通用名稱。

## (1) 公司一句話

Publicis Groupe 是全球前兩大（以淨營收計，推論）的廣告與行銷服務集團，總部在巴黎，掛牌於 Euronext Paris（PUB.PA）。

公司自 2026 年起以三條業務線揭露占比：
- **Connected Media：** 媒體企劃與購買、Epsilon 資料、商務。
- **Intelligent Creativity：** 創意與製作。
- **Technology：** Publicis Sapient 技術顧問。

LiveRamp（資料連結與身分辨識）於 2026-11-03 前完成收購。

## (2) 報告分部與揭露

- **報告分部：** 單一報告分部（IFRS 8）。
- **地區：** 依地區揭露淨營收與有機成長。
- **業務線：** 只揭露占比，不揭露金額或利益率（Q3 2026 營收公告：約 62／25／13，Interested-party）。
- **口徑：** 公司以淨營收（營收扣代墊）為主要口徑；營業利潤率以淨營收為分母。

## (3) 使用的來源

| 來源 | 用途 | 標記 |
|---|---|---|
| FY2025 業績新聞稿（2026-02-03，publicisgroupe.com PDF） | FY2024、FY2025 損益、現金流、資產負債 | Verified |
| 2026 上半年業績新聞稿（2026-07，publicisgroupe.com PDF） | H1 2026 損益、2026-06-30 資產負債、指引 | Verified／指引為 Interested-party |
| 2026 上半年法說簡報（documents.publicisgroupe.com） | 地區、業務、指引補充 | Interested-party |
| 2026 第三季營收新聞稿（menafn 轉載，2026-10-13） | Q3 淨營收 3,808、前九月 11,038；業務占比；2026-09-30 淨負債 1,598 | Interested-party |
| SEC XBRL companyconcept（LiveRamp，CIK 0000733269） | LiveRamp 營收、營業利益、股票薪酬 | Verified |
| exchange4media（2026-11-03） | LiveRamp 交割、每股 38.50 美元、企業價值 2,167 百萬美元 | Interested-party |
| StockAnalysis（EPA:PUB statistics、forecast） | β 0.64；共識目標價與營收共識 | Interested-party |
| software_ai/data/px/closes_20261218.csv | 現價 101.70 歐元（2026-12-18） | Verified（Yahoo Finance） |
| software_ai/data/market_params_20261218.json | 無風險利率（FR）4.52%、匯率 | Interested-party |

## (4) 已試過但未取得的資料

**直接下載 publicisgroupe.com：**
- 用 curl 經代理下載時回 403。
- 改用網頁擷取工具，可以讀到新聞稿 PDF。

**Q3 2026 營收新聞稿原文：**
- 公司網站的 PDF 路徑未取得，改用 menafn 轉載。
- 數字與上半年報加總一致（H1＋Q3＝11,037，公告 9M 為 11,038，進位差）。

**或有對價（earn-out）與買斷承諾負債：**
- 上半年法說簡報的毛債務表把 Earn out / Buy out 列為毛債務的一部分（2026-06-30 為 550）。
- 模型的金融負債用公司毛債務 3,326，已含這兩項，不必另扣。
- 年報附註（Universal Registration Document）的逐項明細未取得。

**各業務線金額、Epsilon 與 Sapient 單獨營收與利益率：**
- 新聞稿、法說簡報與 Q3 公告都只有占比。

**AI 相關營收：**
- 上半年簡報有 AI 相關標示，但口徑不清。
- 未作為輸入。

**β 第二來源：**
- 試過 StockAnalysis，取得 0.64。
- 其他公開來源未取得可讀數值。

**IFRS 每股盈餘共識：**
- 公開來源多為公司調整後 EPS（headline diluted EPS）。
- 未取得 IFRS 口徑。

**LiveRamp：**
- 收購價分攤與交割日匯率：公司尚未公布（下次年報才會揭露）。
- LiveRamp 最後一份 10-Q 之後的數字：交割後下市，沒有新申報。

## (5) 判讀要點

- **有機成長：** Publicis 2025–2026 的淨營收有機成長高於 WPP 與 Omnicom（公司公告，Interested-party）。同業 WPP 2026 前三季 LFL 為 −3.9%（見 omnicom 研究包）。
- **AI 的分歧效果：**
  - Connected Media 與資料（Epsilon＋LiveRamp）可能把收費轉向資料與平台費（看多，[Assumed]）。
  - Intelligent Creativity 與按工時計費的部分會被 AI 壓縮（看空）。
- **匯率：** 公司指引以歐元兌美元 1.161 為基準（自由現金流指引 1.155），2026-12-18 為 1.073。
  - 1.073 低於 1.161，代表美元走強。美國約占淨營收 59%，換成歐元時對淨營收是順風，粗估約 +4～5%。
  - 本版未入模型，所以模型偏保守；這一項不算下檔風險。
- **權益法投資與其他非流動金融資產（2026-06-30）：**
  - 權益法投資 45：權益法損益不在 FCFF 內，以帳面值加進估值橋。
  - 其他非流動金融資產 304：新聞稿未揭露組成，此類科目通常含押金、保證金與非合併投資，多與營運相連，不計入。若計入，評價日每股約 +1.2 歐元。
- **股利：** FY2025 股利 936（每股 3.75）在 2026 年 7 月發放，晚於資產負債表日，因此自 6-30 淨現金扣除。
- **稅款：** 2026 上半年付現稅 266，帳面所得稅 281（2025 上半年付現 350）。
