# tools/nomics_pages/data — Tokenomics 閱讀頁讀的副本

| 檔 | 來源 | 取得 |
|---|---|---|
| `tokenomics_names_snapshot_20261226.json` | `YinchenChang/Tokenomics` 的 `data/results/names_snapshot.json`（文字資料庫計算程式的**現行**輸出，v22.6 之後的改值都已納入），逐位元組複製 | Tokenomics commit `822b03d`（PR #271）；SHA-256 `148370e933488b6c1c1a1fb4d4d675190744087a16b0077f0af0a9f1453fac8e` |
| `tokenomics_extras_20261226.csv` | 名稱快照沒有收的區間：每 GW 產出的低高值（`data/results/perf_cases.csv`、`perf_nonnv_cases.csv`，單位換成兆 token）、牌價年變化假設（`data/inputs/cap_in.csv` `ci_r226`）、Rubin Ultra 兩晶粒情境（`docs/evidence/20261226_RubinUltra_雙晶粒查證.md` 第 5 節）、牌價迴歸的分廠商與分時段值（`docs/reports/20261018_L證據A段.md` 第 1.2 節）、壽命期價格係數在年降價 15%／20% 的重算值、兩家模型商年底 GW 的報導值（`wattonomics/data/inputs/in.csv` `usr_oai`、`usr_ant`）；每列註明出處 | 同上 |

- 只有 Tokenomics 閱讀頁（`../tokenomics.py`）讀它們。副本的用意：本 repo 的核對與發布不必另外取得 Tokenomics repo，而且頁上的文字是對著這一份資料核對過的。
- 2026-12-26 起改讀**現行**快照；先前讀的是 `names_snapshot_v22_6.json`（v22.6 基線，改值不會進去），頁面因此落後。
- 這不是取數契約的快照（契約快照見 `tools/tokenomics/import_tokenomics.py`），個股模型不得讀它。
- Tokenomics 改值後更新：把新的名稱快照複製進來（檔名帶日期）、更新 extras、改 `../tokenomics.py` 的 `DATE`、更新本表，再照 `../README.md`「資料改了之後」重產與獨立核對。
- 兩家模型商的數字直接讀 `openai/model/CURRENT`、`anthropic/model/CURRENT` 指向的活頁簿（同名範圍），不另存副本；這兩個模型換版後，本頁要重產並重看圖 4、圖 5、表 2 的文字。
