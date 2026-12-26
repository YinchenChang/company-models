# Siliconomics 下游資料契約 v0.7.1（2026-10-28；對應 Siliconomics v0.7.1、Tokenomics v21.7）

適用對象：`company-models` 內 AI 半導體 Project 的市場層（`markets/*`）與公司模型（每家公司一個資料夾），以及其他專案取用晶片產業資料時（經 Drive `00-共用情境/交流/`）。

## 1. 三層邊界

| 層 | 內容 | 持有者 |
|---|---|---|
| 算力層（第 0 層） | 每 GW 顆數、機架數、機架價、功率、每 GW 資本支出、NonNV 產出比與持有成本比、產業年度部署路徑（R4） | Tokenomics／算力收支（本庫只鏡像於 `TK_In`） |
| 產業層（本庫） | 加速器顆數與每顆內容、HBM 與記憶體價格路徑、各市場規模、技術替代滲透率（CPO、銅轉光、液冷、混合鍵合）、同一市場各供應商份額表、供需缺口、情境 A／B／C 定義 | Siliconomics |
| 公司層 | 會計年度錨點、毛利率與費用、資本支出、股數、估值參數、公司特有的份額相對值 | 各公司模型 |

## 2. 取數規則

1. 只取 `SIF_` 具名範圍（Interface 頁）；`SGOV_Errors` 須為 0 的版本才可匯出快照。不得連結 In、Path、Mkt、Checks 等內部頁。
2. 經快照取數：`data/CURRENT_SNAPSHOT` 指向的 JSON（`tools/export_snapshot.py` 產生，記錄 xlsx 檔名、版本、sha256）。公司模型在來源欄寫明快照版本。
3. 低／高（`SIF_<鍵>_lo`、`_hi`）只作敏感度；主值一律取基準。
4. 情境（v0.12 起；工作方式 v1.7，Andy 2026-11-02 15:58；v0.16 完成過渡）：本庫只給基準（＝原情境 B），下游基準讀 `*_Base` 名稱。產業情境 A、C 的參考值自 v0.16 起由市場層 `markets/scen/`（`scen.py`、`industry_scen_v*.json`）持有，本庫 In 頁與各推導頁不再有 A／C（決策 S41）。公司模型的 A／C 預設讀市場層同字母情境（Andy 2026-10-25 情境一致性），覆寫時在說明欄寫明相對市場層的倍數與產業 GW 相對 Wattonomics 基準 ±%（`reader.scen_note()`、`SIF_GWvsWT_Base`）。行業變數的基準值仍不得在公司模型內另訂一套。
5. Tokenomics 的量：經本庫 `SIF_TK_*` 取（值＝Tokenomics 現行快照，版本見 Interface 第 2 列），或直接讀 Tokenomics 快照；兩者不得混用不同版本。
6. 公司模型發現行業變數需要修正：改本庫 In 頁（同一 repo 的 PR），不在公司模型覆寫。
7. 三層基準協調（2026-11-14，Andy 確認；規則本文 `docs/plan/三層基準協調規則.md`，本條只摘要）：本庫基準的取法依各年份證據狀態（甲：兩層都有證據→對帳；乙：一層有證據→以它為準；丙：兩層都外推→本庫基準＝Wattonomics 上線 GW 經橋接換算的出貨量，以供給上限為頂），不看數值高低。原始顆數保留為「供給側讀數」，不再乘 [Assumed] 係數作基準（取代決策 S33，數值於規則落地步驟 5 才改）。對帳未結案的年份標「對帳中」，依賴該年份的公司模型並列兩個讀數的目標價；公司模型不在兩層之間自行取值。

## 3. 版本與引用

| 版本 | 日期 | 契約名稱 | 說明 |
|---|---|---|---|
| v0.1 | 2026-10-27 | `SIF_` 輸入 161 個（＋ `_lo`／`_hi`）、推導 20 列、`SIF_TK_*` 鏡像；`SGOV_Errors`、`SGOV_Warn` | 由 `markets/memory/market.py` 逐字搬入（加速器顆數、每顆 HBM、情境係數、DRAM／NAND 季價、HBM 市場、對帳參考）；`market.py` 改讀快照，38 個下游建檔程式不需修改、重建後逐格相同 |
| v0.2 | 2026-10-27 | 新增輸入 `SIF_g29_*`（8 個，2029 平台別顆數成長）；新增推導 `SIF_UnitsPlat_*`（平台別、合計、A／B／C 合計，2026–2029）、`SIF_UnitsGrowth29`；既有名稱的基準值不變，Assumed 列補 `_lo`／`_hi` | `market.py` 新增 `G29`、`G_U29`；tsmc、network 讀 `G29`，nand 讀 `G_U29` |
| v0.3 | 2026-10-27 | 新增輸入 `SIF_pa_*`、`SIF_core_*`、`SIF_f_hbm`、`SIF_sh_*`、`SIF_msh_*`、`SIF_mtk_*`、`SIF_al*`（35 個）；推導 `SIF_ASICShareSum_*`（5 列） | 新增 `siliconomics/reader.py`（`row8`／`row9`／`V`／`NAMES`）；nvidia、avgo、mrvl、mediatek、alchip 改讀；取數規則第 2 條：公司建檔程式可直接 import reader，不必經 market.py |
| v0.4 | 2026-10-27 | 新增輸入 `SIF_c_*`（54）、`SIF_it_*`（9）、`SIF_suopt_*`、`SIF_su_cu`、`SIF_cpo_*`（12）、`SIF_vr26`；推導 `SIF_AIITCapex_*`、`SIF_ITCapexPerGW`、`SIF_DeployGW_*` | 新增 `reader.vals()`；markets/chip_bridge 改讀 `siliconomics/data/tokenomics_snapshot_v21.7.json`（本專案唯一一份 TK 快照） |
| v0.4.1 | 2026-10-27 | 新增輸入 `SIF_cposh_*`（15 個，CPO 光學金額份額 2027–2029）；推導 `SIF_CPOShareSum`（四家模組與雷射廠合計，不含 Fabrinet） | lite、cohr、innolight、eoptolink、fabrinet 改讀 `SIL.row9("cposh_<公司>_<年>")` |
| v0.5 | 2026-10-27 | 新增輸入 `SIF_abf_*`（37 個：Ibiden 份額與相對值、非 NVIDIA 權重、`v_ot`、`g_asp`、`pp_*`、欣興／南電／景碩份額、外部缺口）、`SIF_cw_*`（20 個：CoWoS 每片封裝數、其他用途、年底月產能、委外補充、MS 需求）；推導 `SIF_ABFShareSum_nv`、`SIF_ABFShareSum_ot`（2026–2029） | ibiden、unimicron、nanya_pcb、kinsus、tsmc 改讀；份額不同的公司以 `row9`，保留自家文字者以 `vals` |
| v0.5.1 | 2026-10-27 | 新增輸入 `SIF_abfm_*`、`SIF_abf_ai26`、`SIF_abf_accsh26`、`SIF_abf_oai_el`、`SIF_abf_gnai`、`SIF_abfrev_*`、`SIF_abfcap_*`、`SIF_abffilm_*`（28 個）；推導 `SIF_ABFDemIdx_*`、`SIF_ABFSubCapIdx`、`SIF_ABFFilmIdx`、`SIF_ABFSupIdx`、`SIF_ABFGap_*`（2026–2029） | unimicron、nanya_pcb、kinsus、ajinomoto 的 `cap_*` 改讀 `row9` |
| v0.5.2 | 2026-10-27 | 新增輸入 `SIF_pcb_*`、`SIF_ccl_*`（24 個）；推導 `SIF_PCBperGW`、`SIF_CCLperGW`、`SIF_PCBMkt_*`、`SIF_CCLMkt_*`（2026–2029） | victory_giant、emc 改讀 `row9` |
| v0.6 | 2026-10-27 | 新增輸入 `SIF_pwr_*`（16 個：每 kW 內容、台達電與光寶份額相對值、FY2026 有效份額快照、凱基與 UBS 錨點）、`SIF_asm_*`（3 個：ODM 每櫃價格、緯穎 AI 占比）；推導 `SIF_ODMValPerGW`、`SIF_AsmMkt_*`、`SIF_SysValGB`／`VR`、`SIF_SysUnitsGB`／`VR`、`SIF_GPUSysMkt_*`、`SIF_PwrMkt_*`、`SIF_PwrShareSum_*`（2026–2029） | delta、liteon、quanta 改讀 `row9`；wiwynn、wistron 讀 `vals("asm_wyai_26")`；dell、smci 建檔時核對 `SIF_GPUSysMkt_A`，liteon 核對 `pwr_dsh_26` 與台達電成品一致（不一致即建檔失敗） |
| v0.6.1 | 2026-10-27 | 新增輸入 `SIF_lc_*`（20 個：機架內液冷每架內容、分歧管、內容調整、滲透率、TrendForce 對照、奇鋐與雙鴻 FY2026 份額快照、奇鋐份額相對值、健策冷板元件份額）；推導 `SIF_LiqPerGW`、`SIF_LiqPen_*`、`SIF_LiqMkt_*`、`SIF_LiqShareSum_*`（2026–2029） | markets/chip_bridge 的 `cool` 改讀 `vals`；avc、jentech 改讀 `row9`；auras 改讀 `vals`（雙鴻份額相對值＝`lc_avrel_*`）；jentech 建檔時核對 `SIF_LiqMkt_*` |
| v0.7 | 2026-10-28 | 新增輸入 `SIF_eq_*`（55 個：SEMI 年中預測、2029 外推、其他晶圓廠設備成長與 2025 資本支出、設備情境係數、AI 分類、券商 WFE）、`SIF_ts_*`（18 個：測試機市場錨點、非 AI SoC、每顆測試時間係數、HBM 權重、泰瑞達區間）；推導 `SIF_SEMI_*`（2025–2029）、`SIF_TestSoCMkt_*`、`SIF_TestWFE_SEMI`、`SIF_TestWFE_SoC` | markets/equipment、advantest、ter 的 `inp` 遇到本庫有的鍵（加前綴 `eq_`／`ts_`）自動改讀 `row9`；ter 建檔時核對 Advantest 成品的 SoC 測試機市場 |
| v0.7.1 | 2026-10-28 | 新增輸入 `SIF_hbm_*`（18 個：核心晶粒容量、堆疊層數、混合鍵合占比 2025–2030）、`SIF_nd_*`（61 個：NAND 市場輸入）；推導 `SIF_HBMHybrid_*`（2025–2029） | disco、markets/nand 的 `inp` 遇到本庫鍵（前綴 `hbm_`／`nd_`）改讀 `row9`；hanmi、besi 由讀 Disco 成品改讀 `vals` |
| v0.8 | 2026-10-28 | 新增輸入 `SIF_hbmsh_*`（15 個：SK 海力士、三星、美光 HBM 營收份額 2025–2029）；推導 `SIF_HBMShareSum`（2025–2029） | skhynix、samsung、micron 的 company.py 以 `vals` 讀 sh25–sh29（標籤與來源文字留在公司檔）；tsmc 的 `hbm_gap27` 改由 `SIF_HBM_GapEB_A ÷ SIF_HBM_SupplyEB` 推得 |
| v0.8.1 | 2026-10-28 | 新增輸入 `SIF_asm_*`（17 個：廣達、鴻海、緯創本體、緯穎 FY2026 有效份額快照與 2027–29 份額相對值、緯穎 ASIC 比重）；推導 `SIF_AsmShareSum`、`SIF_AsmWyTilt`、`SIF_AsmShare_wy`（2026–2029） | quanta、foxconn、wistron 的 `rel_*`，wiwynn 的 `rel_*`、`asic_mix` 改以 `vals` 讀（標籤與來源文字留在公司檔） |
| v0.8.2 | 2026-10-28 | 新增輸入 `SIF_fx_twd`、`SIF_fx_rmb`、`SIF_fx_krw` | 新台幣：quanta、delta、avc、emc、kyec、jentech、gce 以 `vals` 讀，accton、tsmc、mediatek、guc、alchip 只讀 `base`（保留自己的區間），unimicron、nanya_pcb、kinsus 讀 `base`（32.5 → 32.0）；人民幣：victory_giant、innolight、eoptolink 以 `vals` 讀（7.1 → 6.72）；韓元：skhynix、samsung、hanmi 以 `vals` 讀。日圓不共用 |

版本號：只改證據、標記、文字為修補版（v0.1.x）；輸入值或公式改變為次版（v0.x）；Interface 名稱刪除或定義改變為主版（v1.0 前只新增名稱以次版處理）。
| v0.12 | 2026-11-03 | 新增 `*_Base`（57 組，等同原 B 名稱，例 `SIF_DeployGW_Base`、`SIF_um28_Base`、`SIF_cpo_Base_27`、`SIF_cqBase_8`）、`SIF_GWvsWT_Base`（2026–2029）；A／B／C 名稱標停用過渡（v0.13 刪） | 35 個公司模型與 tsmc 的情境係數列改標「個股自訂」，說明欄由 `reader.scen_note()` 產生；數值不變（cascade 第二輪 64 個全部 SAME） |
| v0.16 | 2026-11-05 | 刪除 In 頁層情境名稱 `SIF_cqA_*`／`SIF_cqC_*`、`SIF_nqA_*`／`SIF_nqC_*`、`SIF_um28_A`／`_C`、`SIF_um29_A`／`_C`、`SIF_hbm_p28_A`／`_C`、`SIF_hbm_p29_A`／`_C`、`SIF_al27_A`／`_C`、`SIF_al28_A`／`_C`、`SIF_cpo_A_*`／`SIF_cpo_C_*`、`SIF_eq_ck_C_*`（含 `_lo`／`_hi`；值移到 `markets/scen`）；新增 `SIF_CapGW_CoWoS_Base`、`SIF_CapGW_HBM_Base`、`SIF_CapOnlineGW_CoWoS_Base`、`SIF_CapOnlineGW_HBM_Base`；`SIF_TestWFE_SoC` 2028–29 改為基準；`SIF_TK_*` 鏡像改 Tokenomics v21.10 | market.py 以 `markets/scen` 合併列序（記憶體公司 In 頁逐列相同）；network、ase、mpi、alchip、tuc、arm、umc、vis 改讀 `markets/scen`；下游數值不變（cascade 第二輪 SAME） |
| v0.19-trial（試作，不合併） | 2026-11-14 | 新增 Interface E 節逐年名稱 `SIF_DeployGW_Supply_<年>`（供給側讀數＝原始顆數）、`SIF_DeployGW_Demand_<年>`（需求側讀數＝Wattonomics 換算值）、`SIF_DeployGW_Current_<年>`（S33 取法）、`SIF_DeployGW_Alt_<年>`／`SIF_DeployGW_AltRatio_<年>`（另一側讀數，C4 兩讀數目標價用）、`SIF_RecoStatus／Lead／Label／Flag／UseConv_<年>`；輸入 `SIF_crd_*`。`SIF_DeployGW_Base` 等 *_Base 改由規則決定（`SIF_UnitsCoef_Base`＝依規則的基準係數）；cov_done＝0 時逐值同 v0.18 | 試作；NVIDIA 只確認名稱可讀，未改 |

## v0.19：情境 B 基準顆數係數（三層基準協調規則 v1.4）

- 下游讀 `um28_B`、`um29_B`（經 `siliconomics/reader.py`、`markets/scen/scen.py`、`markets/memory/market.py`）時，基準值＝`SIF_UnitsCoef_Base` 的 2028、2029 值（`siliconomics/coef_rule.py`）；In 頁同名列保留原 S33 值只作參照。低、高依同比例縮放。
- 新建檔程式一律經上述讀取點取值，不得直接讀 In 頁或快照 rows 的 um28_B／um29_B 原值。
- 對帳中年份（`SIF_RecoFlag_<年>`＝1）的硬體個股，依規則 C4 並列兩讀數目標價（`SIF_DeployGW_AltRatio_<年>`；樣板 NVIDIA v0.3.8）。


## v0.20：C0 實績對帳、有條件一致、Recon D1（三層基準協調規則 v1.4.3）

| 版本 | 日期 | 名稱變動 | 下游影響 |
|---|---|---|---|
| v0.20 | 2026-11-16 | 新增 `SIF_RecoC0Fail_<年>`（C0 公司實績對帳超出 ±15%；1＝是）、`SIF_GpuAsicMkt_Base`、`SIF_GpuAsicResid_Base`（Recon D1 GPU／ASIC 晶片金額市場值與殘差，欄 E–H＝2026–2029）、`SIF_core_trn`（Trainium 核心價，Derived）；`SIF_RecoLabel_2026` 由「一致」改「有條件一致」；換算值 `SIF_crd_x2_*`／`SIF_DeployGW_Demand_*`／`SIF_DeployGW_Alt*` 改讀 Wattonomics v0.3.6；`SIF_crd_ew_*` 低／高改讀 `WIF_Evidence_Lo_／Hi_`；`SIF_TK_*` 鏡像改 Tokenomics v22.0（值不變） | 基準值只有 2029 連續法機械性變動（`SIF_DeployGW_Base` 2029 42.70 → 42.68、`SIF_UnitsCoef_Base` 2029 0.7101 → 0.7097）；`SIF_WTAnchor_Base`、`SIF_GWvsWT_Base` 隨 Wattonomics v0.3.6 改值（個股「Wattonomics 錨定」敏感度案例） |

- **有條件一致（規則 v1.4.3 C0 第 8 點）：** 甲年的 C0 公司實績對帳點（Recon F 節 NVIDIA 資料中心營收純實績、D 節市場層兩讀數）同號超出 ±15% 時，`SIF_RecoLabel_<年>`＝「有條件一致」、`SIF_RecoC0Fail_<年>`＝1。個股**不**因此並列兩讀數目標價（C0 第 8 點例外於 C4；`SIF_RecoFlag_<年>` 仍為 0），只在 Coord 頁與橫幅標「有條件一致」並連結對帳單（`data/baseline_status.json` 的 `c0_recon_doc`）。
- **狀態的唯一權威（C3）：** 逐年狀態只讀 `data/baseline_status.json` 或 `SIF_RecoStatus／Label／Flag／C0Fail_<年>`；Recon B 節不再自判（v0.20 刪除「兩邊都不錨定」）。
- **Recon 快照（`data/recon_snapshot_v*.json`）結構：** 每個市場有 `kind`（market／structural／layer／actual）、`status`、`status_by_year`；market 類有 `market`、`modeled_sum` 與「其他（未建模）」殘差列（`residual: true`），`tools/baseline_coordination/check.py` 第 [9] 項據此檢查 C0 恆等式。

## 欄位語義補充（2026-11-18，三層對帳工作單 A7）

`SIF_DeployGW_*` 五組欄位的唯一語義、誰可以讀與改名方案見 `siliconomics/README.md`「欄位語義」。取數規則補一條：**硬體個股計算基準只能讀 `SIF_DeployGW_Base`**；`Supply`、`Alt`、`AltRatio` 只可並列顯示或作情境（兩讀數目標價）；`Current`（舊 S33 取法）與 `Demand`（Wattonomics 換算值）硬體個股不得讀（唯一登錄例外：`nvidia/coord_post.py` 的「改前現行值」對照欄）。`tools/baseline_coordination/check.py` 第 [14] 項在 CI 檢查。下一個 Siliconomics 版本新增 `SIF_DeployGW_LegacyS33_<年>`（＝`Current`，同值），`Current` 保留一版作相容別名後刪除。

## v0.20 r1（2026-11-18；原地修補、不升版、既有名稱逐值不變）

| 版本 | 日期 | 名稱變動 | 下游影響 |
|---|---|---|---|
| v0.20 r1 | 2026-11-18 | 新增 `SIF_DeployGW_LegacyS33_<年>`（2026–2029；舊取法＝原始 × 情境 B 顆數係數；值同 `SIF_DeployGW_Current_<年>`；Interface E2 節）。`SIF_DeployGW_Current_<年>` 改標「相容別名，下一版刪除」。顆數相關名稱（`SIF_u_*`、`SIF_UnitsPlat_*`、`SIF_Units_Total`）的單位標示改為「百萬顆（封裝）」（只改 Interface 單位欄文字）。其餘 1,931 個名稱逐值不變；快照 `rows` 只在 M30 之後插入 M31 節（`sw_h1*`、`crd_lam_*`，不輸出 Interface 名稱） | 無：全部下游重建後與 dist 逐格相同（見 CHANGELOG v0.20 r1）。讀 `Current` 的程式請改讀 `LegacyS33`（目前只有 `nvidia/coord_post.py` 的對照欄） |

- **顆數單位：** 本庫所有加速器顆數都是**封裝（package）數，非晶粒數**（`docs/reports/20261118_三層對帳/unit-basis/20261118_顆數來源口徑查核.md`）。下游若把本庫顆數與外部「GPU 數」比較，先確認對方口徑（NVIDIA 2025 年的 Blackwell 數字是晶粒口徑）。
- **只顯示的觀測數列與季節讀數（規則 v1.5 草案）：** Coord 頁 D 節、Recon 頁 G 節、狀態檔 `years.<年>.observations` 只供顯示，**不提供 Interface 名稱**；個股不得讀取（規則 v1.5 草案第 10 節第 15 項，`check.py` 實作由共用區另案）。


## v0.21（2026-11-18；會改值；Andy 2026-11-18 21:13／21:20；決策 S54–S58）

**2027 年 NVIDIA 顆數為自建估計（區間 400–839 萬封裝），2027 年 2 月重估。** 下游讀 2027 年部署量時，請把這句話視為該年基準的前提（`SIF_RecoNote_2027`；`SIF_RecoLabel_2027` 也含此句）。

| 版本 | 日期 | 名稱變動 | 下游影響 |
|---|---|---|---|
| v0.21 | 2026-11-18 | **刪除** `SIF_DeployGW_Current_<年>`（4 個；改讀 `SIF_DeployGW_LegacyS33_<年>`，同值）。**新增** `SIF_RecoNote_<年>`（產業基準註記；2027＝上句，其餘年份空白）、`SIF_ppr_bw`、`SIF_ppr_rb`（每封裝 NVIDIA 資料中心營收，千美元，含 _lo／_hi）、`SIF_crd_pc_28`（含 _lo／_hi）、`SIF_u_bw_27_lo／_hi`、`SIF_u_rb_27_lo／_hi`。**改值** 84 個名稱：2027 平台顆數（`SIF_u_*_27`、`SIF_UnitsPlat_*`）、2027–2029 基準鏈（`SIF_DeployGW_Base` 30.45／35.05／35.42、`SIF_UnitsCoef_Base` 2028／2029 0.664／0.589、HBM、ABF、組裝、電源、液冷、PCB、CCL、測試、GPU 系統等市場）、`SIF_DeployGW_AltRatio_2027–2029`（0.804）、`SIF_RecoLabel_2027／2028`、`SIF_RecoLead_2028`、`SIF_NVContentGW_GB200／VR200_26／VR200／RU`（改 NVIDIA 認列口徑）、`SIF_GpuAsicMkt_Base`（含 2026） | 硬體個股 2027–2029 量隨之改變（目標價、評等見 `docs/reports/20261118_v0.21_build.md`）。**2026 年基準不變**；2026 年只有 `SIF_NVContentGW_VR200_26` 與 `SIF_GpuAsicMkt_Base` 2026 欄改值（對帳用）。`SIF_NVContentGW_*` 的口徑由「機架內 NVIDIA 內容」改為「NVIDIA 認列的資料中心營收」（GB200、VR200、RU；GB300、H100 不變），機架內口徑仍在 `SIF_nvr_*`。Wattonomics `SIL_In` 鏡像下次升版時跟著變 |

## v0.26（2026-12-26；會改值；決策 S65–S68）

| 版本 | 日期 | 名稱變動 | 下游影響 |
|---|---|---|---|
| v0.26 | 2026-12-26 | 刪除 0 個。新增 `SIF_UnitsShip_<平台>`、`SIF_UnitsShip_Total`、`SIF_UnitsShip_Total_Base`（認列出貨口徑；五格＝2025–2029）、`SIF_us_*_26`、`SIF_pa_hbm_pass`。**口徑改變**：`SIF_UnitsPlat_*` 的 2026 年是「生產（封裝產出）」；部署 GW、組裝、電源、液冷、PCB／CCL、CPU、晶片金額改由認列出貨推得 | 上游（晶圓代工、HBM、載板、測試）讀 `SIF_UnitsPlat_*`；下游（伺服器、電源、散熱）讀 `SIF_UnitsShip_*` 或部署 GW。2026 年份額校準的分母變小，2027 年起營收對 2027 年部署 GW 更敏感。`SIF_DeployGW_Base` 2026–2029＝20.2／27.8／29.0／26.0；`SIF_DeployGW_AltRatio_2027–2029`＝0.835（需求側 ÷ 基準） |

## v0.25（2026-12-24；會改值；決策 S64）

| 版本 | 日期 | 名稱變動 | 下游影響 |
|---|---|---|---|
| v0.25 | 2026-12-24 | 刪除 0 個。新增 32 個：`SIF_nqB_8–15`、`SIF_nqBase_8–15` 的 `_lo`／`_hi`（原本沒有區間）。改值：`SIF_nqB_8–19`、`SIF_nqBase_8–19`（NAND 季價）；`SIF_GWvsWT_Base`、`SIF_WTAnchor_Base` 只差 0.005% 以內（R4 橋接改讀 Wattonomics v0.4.1） | NAND 市場層、記憶體三檔、SanDisk、Kioxia 改值；其餘個股因市場層情境 C 的 `um29_C`（markets/scen v0.2）改值，見 `docs/reports/20261224_v0.25_build.md` |
