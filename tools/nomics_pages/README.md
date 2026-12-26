# tools/nomics_pages — 五張 Nomics 閱讀頁

Tokenomics、Wattonomics、Siliconomics、Adoptonomics、Robonomics 各一張給人讀的網頁（2026-12-16 起的現行版；取代先前各層自己的展示頁與「趨勢帶」）。
目的是讓讀者看懂產業趨勢：以圖表為主，每頁大約五張圖、五張表（需要時可增減）。

線上位置（GitHub Pages，分支 `gh-pages`）：https://yinchenchang.github.io/company-models/ 底下的
`tokenomics/`、`wattonomics/`、`siliconomics/`、`software_ai/adoptonomics/`、`physical_ai/robonomics/`（各資料夾的 `index.html`）。

## 檔案

| 檔 | 用途 |
|---|---|
| `lib.py` | 共用元件：SVG 圖、表格、頁面骨架、數字登錄（`reg()`）。只用標準函式庫。 |
| `tokenomics.py`、`wattonomics.py`、`siliconomics.py`、`adoptonomics.py`、`robonomics.py` | 各頁的產生程式：讀底層資料、計算、寫出 HTML 與數字登錄清單。用法 `python3 <程式> <輸出.html> <清單.json>`。 |
| `pages.py` | 五頁的清單（產生程式 ↔ 網站資料夾）與共用的建置函式。 |
| `build.py` | 重新產生五頁，寫進 `site/` 與 `ledger/`。 |
| `check.py` | 核對：重新產生後與 `site/`、`ledger/` 逐位元組比對；頁面、清單、程式與說明不含人名。CI `nomics-pages-check` 執行。 |
| `publish_nomics_pages.sh` | 發布：在 gh-pages 上追加一個 commit，只換五個 `index.html`（預設 dry run；`--push` 才發布）。 |
| `site/<網站資料夾>/index.html` | 成品，與線上版逐位元組相同。 |
| `ledger/<頁>.json` | 數字登錄清單：頁上每一個數字的頁、圖表代號、標籤、值、來源，供獨立核對。 |
| `data/` | Tokenomics 名稱快照的副本（來源與版本見 `data/SOURCE.md`）。 |

## 各頁讀什麼

| 頁 | 資料 | 跟著資料走的方式 |
|---|---|---|
| Tokenomics | `data/tokenomics_names_snapshot_20261226.json`（Tokenomics repo **現行**名稱快照的副本）、`data/tokenomics_extras_20261226.csv`（區間與情境）、`openai/`、`anthropic/` 的 `model/CURRENT` 活頁簿（圖 4、圖 5、表 2） | Tokenomics 改值後照 `data/SOURCE.md` 更新；兩家模型換版後重產 |
| Wattonomics | `wattonomics/data/wattonomics_snapshot_v0.5.1.json` | 檔名寫在程式裡，必須等於 `CURRENT_SNAPSHOT`，否則 `check.py` 不過 |
| Siliconomics | `siliconomics/data/siliconomics_snapshot_v0.26.json`、`siliconomics/data/baseline_status.json` | 快照檔名寫在程式裡，必須等於 `CURRENT_SNAPSHOT`；`baseline_status.json` 一改，核對就不過 |
| Adoptonomics | `software_ai/adoptonomics/data/*.csv` | 直接讀現行檔；資料一改，核對就不過 |
| Robonomics | `physical_ai/lines/*/dist/` 各線最新成品 xlsx 的「下游取數」表 | 直接讀現行檔；各線升版，核對就不過 |

## 固定規格

1. **只用底層資料。** 頁上的數字全部由產生程式從上表的資料算出，程式裡不放手打的資料值；每個數字經 `reg()` 登錄到 `ledger/`。
2. **每張卡的順序：** 問句標題 → 一句重點 → 圖或表 → 收合的「算法與來源」。頁首先講結論。
3. **文字也要對資料。** 重點句與結論是人寫的句子，寫在產生程式裡；資料改了，句子可能就不成立。方向、比較、區間的說法要逐句對資料；推論要標「推論」；口徑不同的序列不相接、不相比；模型假設要寫成假設，不寫成事實。
4. **獨立核對。** 內容有變動（資料或文字）的頁，發布前由沒有參與製作的代理對照底層資料核對數字與文字；核對者只看底層資料與 `ledger/`，不看舊版頁面。
5. **成品進版控。** `site/` 與 `ledger/` 是提交的成品（資料夾不叫 `dist/`：它是網站的檔案樹，不進 Drive 成品對照表 `tools/drive_sync/manifest.csv`）；`check.py` 保證它們等於從底層資料重新產生的結果，發布腳本只發布通過核對的成品。
6. 本 repo 為公開 repo：頁面與程式不放任何個人情境。
7. **頁首寫版本與日期。** 每頁頁首列出所讀模型的版本與日期（取自成品檔名 `YYYYMMDD_名稱_vX`）與「本頁最後更新」。頁上的數字或文字有任何改動，就把 `lib.py` 的 `UPDATED` 改成當天日期；`check.py` 檢查它不早於模型日期。
8. Robonomics 表 4 的供應商與份額是外部報告的資料，放在 `data/robonomics_smartcar_suppliers.csv`（每列附口徑、出處、網址、標記），不是模型輸出；換資料時改這個檔。

## 資料改了之後（或要改頁面內容時）

```
python3 tools/nomics_pages/build.py      # 重產 site/ 與 ledger/
git diff --stat tools/nomics_pages/      # 看哪幾頁變了；用 ledger 的差異找出變動的數字
# 逐頁檢查產生程式裡的重點句、結論是否仍成立，不成立就改寫再重產
# 由未參與製作的代理獨立核對（固定規格第 4 條）
python3 tools/nomics_pages/check.py      # 須通過
# 提交 PR（資料、產生程式、site/、ledger/ 一起）；合併後：
bash tools/nomics_pages/publish_nomics_pages.sh          # dry run，看會變動的檔案
bash tools/nomics_pages/publish_nomics_pages.sh --push   # 發布（對外發布需專案負責人明確指示）
```

- Wattonomics、Siliconomics 換版時，同一個 PR 要把閱讀頁改讀新版快照，再照上面做，並重看靠這些數字的每句敘述。沒有換讀，`check.py` 就不過。理由：2026-12-26 發現兩頁落後模型一到兩版，而舊做法只印提醒、沒人處理。
- 只因資料改動而核對不過、來不及重寫文字時：先重產並提交（頁上的數字會是新的），在 PR 說明寫明「文字待核對」，發布前補完獨立核對。

## 與其他發布腳本的關係

- `markets/invest_map/publish_pages.sh`（以全新歷史覆寫整個 gh-pages）：`siliconomics/`、`wattonomics/` 取本資料夾 `site/` 的成品；`tokenomics/`、`software_ai/`、`physical_ai/` 由現有 gh-pages 原樣帶過來。
- Tokenomics repo 的 `site/publish_to_company_models_pages.sh` 發布 `tokenomics/` 底下的其他頁面，`tokenomics/index.html` 保留為本資料夾的閱讀頁。
- `software_ai/adoptonomics/`、`physical_ai/robonomics/` 在站上原有的 xlsx 下載檔不由本腳本更新（閱讀頁沒有連到它們）。

## 已退場（程式在 git 歷史）

`siliconomics/tools/build_html.py`、`wattonomics/explorer/`、`software_ai/adoptonomics/build_html.py` 與 `publish_adoptonomics.sh`、`physical_ai/robonomics/build_html.py` 與 `publish_robonomics.sh`、四層的 `trend/build_trend.py` 與趨勢活頁簿、`tools/trend_charts/`、`docs/plan/nomics趨勢圖規格.md`、CI `trend-check`。
`siliconomics/trend/data/`、`physical_ai/robonomics/trend/data/` 的外部資料保留。
