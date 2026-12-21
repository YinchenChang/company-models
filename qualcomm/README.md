# Qualcomm（QCOM）個股模型 v0.1

- 版本日：2026-12-21；現價：2026-12-18 收盤 168.85 美元（`markets/invest_map/data/closes_extra_20261221_b1.csv`）。
- 會計年度：9 月底結束（FY2026＝2025-09 至 2026-09-27）。資產負債表日 2026-09-27，評價日 2026-12-31。
- 結論：加權目標價 199.25 美元、上檔 +18.0%，**中立**。DCF（情境加權）73.99；Comparable（相對倍數調整後）324.51；各占一半。收支關卡 +17.29 十億美元，通過。
- 上游：Siliconomics v0.24 快照（`SIF_DeployGW_Base` 部署 GW、`SIF_ITCapexPerGW` 每 GW IT 資本支出），建置時核對快照值。

## 檔案與建置

| 檔案 | 內容 |
|---|---|
| `data/inputs/in.csv` | 全部輸入（名稱、值、單位、標記、低、高、來源、日期、說明），137 列 |
| `data/facts_qualcomm.csv` | 歷史財報帳本（FY2023–FY2026，SEC 10-K／10-Q；分部、non-GAAP 調節） |
| `model_qualcomm.py` | 模型（三情境 FY2027–FY2032、DCF、Comparable、反推 DCF）；每個數字同時帶 Python 值與 Excel 算式 |
| `sens_qualcomm.py` | 敏感度 86 案（整本重算），寫 `data/sens_v01.json` |
| `build_qualcomm.py` | 寫活頁簿（README、In、Hist、PL、DCF、Val、RevDCF、Recon、Sens、Coord、Sources） |
| `check_qualcomm.py` | 核對：成品值＝程式值、錯誤值 0、核對列 0、評等＝規則、不得出現的字樣 0 |
| `gen_html_json.py`、`html.json` | 公司 HTML 的設定 |
| `make_v01.sh` | 一鍵建置（`SENS=1` 重跑敏感度） |
| `dist/20261221_Qualcomm個股模型_v0.1.xlsx`、`.html` | 成品 |
| `markets/stock_pages/src/qualcomm.py` | 個股閱讀頁 v2.0 產生程式（`site/qualcomm.html`、`ledger/qualcomm.json`） |

```
SENS=1 bash qualcomm/make_v01.sh
python3 markets/stock_pages/src/qualcomm.py markets/stock_pages/site/qualcomm.html markets/stock_pages/ledger/qualcomm.json
bash qualcomm/make_v01.sh   # 再跑一次，核對也掃閱讀頁
```

## 方法

- 分部：QCT 手機（Apple 與非 Apple 分開；Apple 晶片營收以留存率遞減，明列流失）、車用、IoT（含 PC）、QTL 授權，另立資料中心推論線（AI200／AI250）。
- 資料中心營收＝份額 × AI IT 資本支出（部署 GW × 每 GW IT 資本支出；會計年度＝0.25 × 前一曆年＋0.75 × 當年）。
- DCF：FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金變動；股票薪酬視為費用不加回；WACC 由 CAPM（Blume 調整 β）；終值＝NOPAT ×（1＋g）×（1 − g／RONIC）÷（WACC − g）；期中折現；推到 12 個月後（×（1＋ke）− 股利）。
- Comparable：同業前瞻 P/E 中位數 × 12 個月後的前瞻 non-GAAP EPS（0.75 × FY2028＋0.25 × FY2029），乘相對倍數調整係數（本公司 10 年中位數 ÷ 同業 10 年中位數的中位數，夾在 0.5–2；`tools/relative_multiple.py` 同法）。
- 評等依常設規則：上檔 >25% 買進、>50% 強力買進；下檔 >25% 放空、>50% 強力放空；其餘中立。收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B）未過且評等為買進以上時改為「收支不足」。不另加論點關卡。

## 命題（依序）

1. **對上投資主軸**：算力硬體段多為中性偏空。高通的資料中心推論是新進者、規模小（FY2026 非報導分部營收 4.76 億美元、稅前虧損 6.07 億美元）；手機是成熟市場，Apple 改用自研數據機是確定的逆風；車用與邊緣 AI 是成長線。核心問題：資料中心推論與車用能否抵銷手機與 Apple 的流失。
2. **市場定價與營運現實**：現價約為共識前瞻 P/E 17.55 倍，同業中位數 34.04 倍；高通 10 年來一直比同業便宜（比值 0.84）。模型基準 FY2027 non-GAAP EPS 8.97（共識 9.57）；FY2029 12.80，低於公司目標 18 美元以上，差在資料中心份額（基準 FY2029 營收 8.88 十億美元，公司 15 以上）與 IoT。資料中心份額沒有實證，標 [Assumed]。
3. **上檔空間**：DCF 只有 73.99 美元，同業法 324.51；各半得 199.25（+18.0%），中立。兩法差距大，評等主要由同業名單決定：去掉 Arm、AMD 後加權目標價 131.37（−34.1%，相對現價 −22%）。

## 敏感度

- 86 案，7 案改變評等：資料中心份額 ×1.4（買進）、資料中心毛利率 +10pt（買進）、非 Apple 手機年增 +4pt（買進）、DCF 權重 30%（買進）、情境權重全押 C（放空）、全押 A（強力買進）、同業法不加相對倍數調整（買進）。
- 承重輸入：資料中心份額 `dc_s27`–`dc_s29` [Assumed]（±9.7–9.9%）；同業名單與前瞻 P/E `pe_*` [Interested-party：stockanalysis 共識]（去掉 Arm、AMD −34.1%）；非 Apple 手機年增 `hs_g*` [Assumed]（−6.2%／+6.7%）；資料中心毛利率 `gdc` [Assumed]（±6.6%）。
- 產業部署改讀 Wattonomics 換算值：加權目標價 −4.1%，仍中立。

## 同業（看結果前定好）

| 同業 | 代號 | 理由 |
|---|---|---|
| 聯發科 | 2454.TW | 手機 SoC 直接對手、ASIC |
| Arm | ARM | 授權與權利金（對 QTL） |
| NXP | NXPI | 車用與 IoT |
| Broadcom | AVGO | 客製晶片、連網、射頻 |
| AMD | AMD | 資料中心推論、PC |

缺：Samsung System LSI、Apple 自研晶片部門（非獨立掛牌）；收盤檔沒有其他手機 SoC。Arm（2023 年上市）與 NXP（`tools/data/fwd_mult_hist.csv` 未收）沒有 10 年資料，相對倍數調整只用 3 家。

## 決策紀錄

- D1（2026-12-21）：同業名單在看結果前依業務重疊定為 5 家；相對倍數調整只用有 10 年資料的 3 家。
- D2（2026-12-21）：車用 FY2027 基準年增由 25% 改為 38%：FY2026 第四季車用 19.90 億美元已年化約 80 億美元，25% 會低於現有出貨速度（論點與數據不符時改假設，不另加關卡）。營業費用年增下限 `opx_gmin` 由 4% 改為 3%（區間 1–5%）。
- D3（2026-12-21）：Comparable 用 non-GAAP EPS（與同業共識前瞻 P/E 同口徑）；DCF 用 GAAP 營業利益、股票薪酬不加回（`docs/plan/個股DCF標準規格.md` 預設）。
- D4（2026-12-21）：Apple FY2026 晶片營收 65 億美元為推論（兩大客戶各占 22%、20%，扣 QTL 權利金），公司未揭露，標 [Assumed]，區間 5.5–7.5。

## 資料缺口與待確認

- 無風險利率 rf 5.08% 取 2026-12-02 值（`software_ai/data/market_params_20261218.json`），未換到 12-18。
- Apple 晶片營收公司不揭露（D4）。
- FY2028 共識（營收、EPS）未取得；只對照 FY2027 共識與公司 FY2029 目標。
- NXP 前瞻 P/E 原值日期 2026-10-27（已按 12-18 收盤換算）；Arm 為 12-11 值換算。
- Amazon 認股權證最多 2,500 萬股（`amzn_w`）：基準未計入稀釋股數；全數計入時加權目標價 −2.3%。
- 資料中心份額、毛利率沒有外部實證；AI200／AI250 客戶僅 Humain 等公司說法。

## 整合待辦（本版沒有改任何共用檔，請主持者整合）

1. `markets/stock_pages/manifest.csv` 新增一列：

```
qualcomm,Qualcomm,v2.0,20261221,v0.1,2026-12-18,20261221_Qualcomm_個股閱讀頁_v2.0.html,AI 算力地圖
```

2. `software_ai/data/tools/weekly/targets.json` 的 `targets` 新增（現有格式；`QCOM` 需先加入 `software_ai/data/px/closes_<日期>.csv` 的換價清單，目前 12-18 檔沒有）：

```
"qualcomm": {
 "make": "make_v01.sh",
 "code": "QCOM"
}
```

3. 地圖位置：

| 地圖 | 代號 | 次產業 | 重要性 | 市場位置 | 依據 | 標記 |
|---|---|---|---|---|---|---|
| AI 算力地圖（`markets/invest_map`，新增） | QCOM | 運算（資料中心推論加速器 AI200／AI250、邊緣 AI） | 3（低） | 資料中心推論新進者，FY2026 非報導分部營收 4.76 億美元，份額 <1% | 公司揭露營收與虧損；份額為模型假設 | [Interested-party：公司揭露]／[Assumed] |
| 實體 AI 地圖（`physical_ai/map`，維持現有列） | QCOM | CMP 運算晶片（車用 SoC） | 2 | 2：FY2026 車用營收 60.04 億美元，第四季年化約 80 億美元 | 10-K 分部營收 | [Verified：SEC 10-K] |
| AI 軟體地圖（`software_ai/map`） | — | 不列（非軟體業務） | — | — | — | — |

建議：實體 AI 地圖原列「權威：AI供應鏈，只讀」，模型建好後可改指向本模型；AI 算力地圖「本專案狀態」記為「已建 v0.1（2026-12-21）」。
