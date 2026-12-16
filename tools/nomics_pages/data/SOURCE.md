# tools/nomics_pages/data — Tokenomics 名稱快照的副本

| 檔 | 來源 | 取得 |
|---|---|---|
| `tokenomics_names_snapshot_v22_6.json` | `YinchenChang/Tokenomics` 的 `data/results/names_snapshot_v22_6.json`（文字資料庫計算程式的輸出），逐位元組複製 | Tokenomics master `ac5b0ee`（2026-12-16）；SHA-256 `6681f1355d4f391acc0e71a96be0d00c016e5826c4bfda845945ea3ce8a6d891` |

- 只有 Tokenomics 閱讀頁（`../tokenomics.py`）讀它。副本的用意：本 repo 的核對與發布不必另外取得 Tokenomics repo，而且頁上的文字是對著這一份資料核對過的。
- 這不是取數契約的快照（契約快照見 `tools/tokenomics/import_tokenomics.py`），個股模型不得讀它。
- Tokenomics 升版後更新：把新的名稱快照複製進來（檔名帶版本）、改 `../tokenomics.py` 的 `SRC`、更新本表，再照 `../README.md`「資料改了之後」重產與獨立核對。
