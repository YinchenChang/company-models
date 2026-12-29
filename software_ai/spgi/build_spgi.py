#!/usr/bin/env python3
"""S&P Global 個股模型 v0.3（垂直軟體與專業資訊：專有資料與基準 × 模型替代；以 RELX／Thomson Reuters 樣板為底；命題＋營收分部 → 損益表 → FCFF DCF＋Comparable）。
報表幣別美元（US GAAP，曆年制，季報）；持續經營口徑（Mobility 於 2026-07-01 分拆為 Mobility Global，已列終止營業）。
用法：python3 build_spgi.py <raw.xlsx> [--sens data/sens_v03_20261229.json] [--kreq data/kreq_v03.json] [--rowmap rowmap.json] [--set 鍵=值 ...]
所有計算為活公式；輸入在 In 頁（藍字）；寫死的輸入值由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。LibreOffice 重算後才有快取值。
"""
import csv, datetime, hashlib, importlib.util, json, os, sys
import statistics as _st
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

OUT = sys.argv[1]
SENS = sys.argv[sys.argv.index("--sens") + 1] if "--sens" in sys.argv else None
KREQ = sys.argv[sys.argv.index("--kreq") + 1] if "--kreq" in sys.argv else None
ROWMAP = sys.argv[sys.argv.index("--rowmap") + 1] if "--rowmap" in sys.argv else None
SETS = {}
for _i, _a in enumerate(sys.argv):
    if _a == "--set":
        _k, _v = sys.argv[_i + 1].split("=", 1)
        SETS[_k] = _v if "-" in _v[1:] else float(_v)   # 日期（YYYY-MM-DD）或數值；只供影響拆解與回復用
VER, VDATE = "0.3", "20261229"
_HERE = os.path.dirname(os.path.abspath(__file__)); _SA = os.path.dirname(_HERE)
RHD = os.path.join(_SA, "data", "relmult_hist")
# 市場輸入在建置時讀共用資料檔（不寫死）：現價（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）。
# 無風險利率：共用檔 market_params 的 US 列為 2026-12-02 讀數；本模型取與現價同日（2026-12-18）的美國財政部讀數，放在 in.csv 的 rf 列（不改共用檔）。
_PXP = os.path.join(_SA, "data", "tools", "px.py")
_sp = importlib.util.spec_from_file_location("swai_px", _PXP); PX = importlib.util.module_from_spec(_sp); _sp.loader.exec_module(PX)
PXC = PX.close("SPGI"); MP_SH = PX.rf("US")
PXD = datetime.date.fromisoformat(PXC["date"])
PXS = PXD.isoformat(); PXF = "closes_%s.csv" % PX.DATE
PPDATE = PX.DATE
# MSCI、ICE、LSEG 收盤：2026-12-18 的同業檔取自本批收盤檔；2026-12-21 起每週換價檔已有這三列（之後各日只讀 data/px）
PP_XTRA = " 與 markets/invest_map/data/closes_extra_20261221_b2.csv" if PPDATE == "20261218" else ""
PPF = "peer_ps_%s_spgi.json" % PPDATE
_PPJ = json.load(open(os.path.join(RHD, "out", PPF), encoding="utf-8"))
PP = _PPJ["companies"]["spgi"]["groups"]["all"]
PPD = _PPJ["as_of"]
assert PPD == PXS, "同業 P/S 價格日與現價日不一致"
_RMJ = json.load(open(os.path.join(RHD, "out", "spgi.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]; RM_METHOD = _RMJ["method_version"].split("（")[0]
PPCSV = list(csv.DictReader(open(os.path.join(RHD, "peer_ps.d", PPDATE, "spgi.csv"), encoding="utf-8-sig")))
TK = json.load(open(os.path.join(_HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]


def blend(tier, i):  # Tokenomics v22.6：每次嘗試新鮮／快取／decode token 的混合價（US$/M token），workload 欄 C–G 的第 i 欄
    f, c, o = (TKI[f"IF_Price{x}_{tier}"]["values"] for x in ("Fresh", "Cached", "Out"))
    tf, tc, td = (TKI[k]["values"][i] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"))
    return (tf * f + tc * c + td * o) / (tf + tc + td)


PT_LO, PT_BASE, PT_HI = round(blend("Luna", 2), 4), round(blend("Sol", 2), 4), round(blend("Sol", 1), 4)
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

# ---------------------------------------------------------------- 歷史資料（公司申報；進 Q 頁，公式只引用 Q 頁）
D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
ER3 = "S&P Global Q3 2026 業績新聞稿（8-K 附件 99.1，2026-10-27；SEC 0000064040-26-000053）"
Q3K = "S&P Global Q3 2026 Form 10-Q（2026-10-28；SEC 0000064040-26-000058）"
RC6 = "S&P Global 2026-07-06 重編新聞稿（8-K/A 附件 99.1；SEC 0001104659-26-080571；扣 Mobility、分部轉移與費用分攤重編）"
PF6 = "S&P Global 2026-07-06 未經審計備考財務報表（8-K/A 附件 99.2；SEC 0001104659-26-080571；Mobility 列終止營業，S-X Article 11）"
K25 = "S&P Global FY2025 Form 10-K（2026-02-11；SEC 0000064040-26-000013）"
NTS = "S&P Global 2026-11-16 新聞稿（8-K 附件 99.2，SEC 0001104659-26-128718）：發行 2031／2034／2036 年到期優先票據 7.5／6.0／6.5 億美元"
YR = ["FY2023", "FY2024", "FY2025"]
QC = {y: "BCD"[i] for i, y in enumerate(YR)}          # Q 頁年度欄
UC = 2 + len(YR)                                       # 單位欄（之後依序為來源、標記、來源誘因）
# 年度分部營收（US$M）：Ratings、Indices 不受重編影響（重編新聞稿）；Energy／MI 新口徑只有 FY2025（重編新聞稿），FY2023–FY2024 為舊口徑 Commodity Insights／MI（10-K）
SEGY = {"rat": (3332, 4370, 4724), "idx": (1403, 1628, 1850), "en": (None, None, 2525), "mi": (None, None, 4690), "elim": (-177, -186, -200),
        "ci_old": (1946, 2142, 2299), "mi_old": (4376, 4645, 4916), "mob": (1484, 1609, 1747), "eng": (133, 0, 0), "rev_rep": (12497, 14208, 15336), "rev_cont": (11013, 12599, 13589)}
for _i in range(3):
    assert SEGY["rat"][_i] + SEGY["idx"][_i] + SEGY["ci_old"][_i] + SEGY["mi_old"][_i] + SEGY["mob"][_i] + SEGY["eng"][_i] + SEGY["elim"][_i] == SEGY["rev_rep"][_i]
assert SEGY["rat"][2] + SEGY["idx"][2] + SEGY["en"][2] + SEGY["mi"][2] + SEGY["elim"][2] == SEGY["rev_cont"][2]
# FY2025 重編分部調整後營業利益（重編新聞稿 12 個月表）
A25 = {"rat": 3076, "idx": 1301, "en": 1159, "mi": 1549, "cc": -179, "eq": 69}
AOP25 = sum(A25.values())
# 單季（持續經營、重編後）：Q4 2025、Q1 2026（重編新聞稿）；Q3 2026（Q3 新聞稿）；Q2 2026＝9M 2026 − Q1 − Q3（Derived）
SEGK = ("rat", "idx", "en", "mi")
LAB = {"rat": "Ratings", "idx": "Indices", "en": "Energy", "mi": "Market Intelligence"}
Q4_25 = {"rat": 1187, "idx": 498, "en": 629, "mi": 1211, "elim": -53}
Q1_26 = {"rat": 1302, "idx": 519, "en": 724, "mi": 1224, "elim": -52}
Q3_26 = {"rat": 1271, "idx": 554, "en": 645, "mi": 1263, "elim": -55}
M9_26 = {"rat": 3912, "idx": 1606, "en": 1992, "mi": 3723, "elim": -159}
M9_25 = {"rat": 3537, "idx": 1352, "en": 1896, "mi": 3479, "elim": -147}
Q2_26 = {k: M9_26[k] - Q1_26[k] - Q3_26[k] for k in M9_26}
AQ4_25 = {"rat": 735, "idx": 340, "en": 272, "mi": 377, "cc": -48}
AQ1_26 = {"rat": 878, "idx": 379, "en": 348, "mi": 402, "cc": -40}
AQ3_26 = {"rat": 835, "idx": 398, "en": 310, "mi": 457, "cc": -31}
AM9_26 = {"rat": 2630, "idx": 1158, "en": 954, "mi": 1304, "cc": -113}
AM9_25 = {"rat": 2341, "idx": 961, "en": 887, "mi": 1172, "cc": -131, "eq": 69}
AQ2_26 = {k: AM9_26[k] - AQ1_26[k] - AQ3_26[k] for k in AM9_26}
for k in SEGK:
    assert A25[k] - AM9_25[k] == AQ4_25[k], k                       # 重編 FY2025 − 9M 2025 ＝ Q4 2025（兩份文件互核）
    assert SEGY[k if k in ("rat", "idx") else k][2] - M9_25[k] == Q4_25[k], k
TTM_REV = {k: Q4_25[k] + M9_26[k] for k in SEGK + ("elim",)}
TTM_A = {k: AQ4_25[k] + AM9_26[k] for k in SEGK + ("cc",)}
MTTM = {k: TTM_A[k] / TTM_REV[k] for k in SEGK}; MQ4 = {k: AQ4_25[k] / Q4_25[k] for k in SEGK}
TTM_TOT = sum(TTM_REV.values())
assert TTM_TOT == 13589 - 10117 + 11074 == 14546
assert sum(M9_26.values()) == 11074 and sum(AM9_26.values()) == 5933 and sum(AQ3_26.values()) == 1969 and sum(Q3_26.values()) == 3678
REV_Q = {"Q4 2025": 3472, "Q1 2026": 3717, "Q2 2026": 3679, "Q3 2026": 3678}
assert sum(Q4_25.values()) == 3472 and sum(Q1_26.values()) == 3717 and sum(Q2_26.values()) == 3679

INP = []


# 寫死的輸入由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------------------------------------------------------- In 頁輸入
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s 代號 SPGI（Yahoo Finance 日線收盤；經 data/tools/px.py 讀取；與 markets/invest_map/data/closes_extra_20261221_b2.csv 同值）" % PXF)
add("px", "現價（%s 收盤；NYSE）" % PXS, "US$/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 SPGI：%s（單一來源，未還原股利；全批統一）" % (PXF, PXC["source"]))
add("sh_out", "流通股數（2026-09-30 期末）", "M股", None, 289.9, None, D0, ER3 + " Exhibit 1：Actual shares outstanding at period end 289.9M（2026-09-30）")
add("asr_add", "2026-07-29 加速買回（ASR）於 2026-10-26 完成時追加交付的股數（現金已於 Q3 付出；自股數扣除）", "M股", None, 1.3, None, D0, Q3K + " Note 8：2026-07-29 ASR 付款 26 億美元、初始交付 5.0M 股；2026-10-26 完成，追加 1.3M 股，合計 6.3M 股、均價 412.99 美元；現金在 9-30 前已付出，故 9-30 的現金已反映、股數須扣追加的 1.3M")
add("rsu", "未歸屬限制性股票與其他股票獎勵（時間型與績效型合計 0.9M；拆分未揭露，基準計入一半）", "M股", 0.0, 0.45, 0.9, AS, K25 + " Note 8：2025-12-31 未歸屬 0.9M（含績效型與非績效型，未拆分）；績效型沒有達標機率證據不進基準（工作單 G12 第 1 條），拆分未揭露，基準取一半 0.45M（Assumed）；低端 0、高端全數 0.9M；Q3 2026 10-Q：前九個月授予 0.5M。選擇權流通不到 0.1M（10-K），不計")
add("cash", "現金、約當現金與受限制現金（2026-09-30）", "US$M", None, 2441, None, D0, ER3 + " Exhibit 2")
add("eq_inv", "權益法投資（未合併子公司；2026-09-30；帳面）", "US$M", 0, 624, 624, D0, ER3 + " Exhibit 2：Equity investments in unconsolidated subsidiaries 624；以帳面計入股權價值（低端 0＝不計入）")
add("debt", "債務合計（短期 2,448＋長期 10,614；含商業本票 700；2026-09-30）", "US$M", None, 13062, None, D0, Q3K + " Note 4 債務表：Total debt 13,062（帳面）；2026-11-18 另發行 20 億美元票據（" + NTS + "），屬評價日前新增借款、現金同步增加，淨額不變，未計入；營業租賃負債（US GAAP，流動 118＋非流動 403）不計入債務：營業租賃費用已在營業利益內扣除，口徑一致")
add("div_acc", "已宣告未付股利（Q4 每股 0.97；登記日 2026-11-25、發放 2026-12-10，早於現價日；現金仍在 9-30 餘額內）", "US$M", None, round(0.97 * (289.9 - 1.3), 1), None, DE, "S&P Global 2026-09-29 新聞稿（Declares Fourth Quarter Dividend）：每股 0.97、2026-12-10 發放、登記日 2026-11-25；× 流通股（289.9−1.3）＝280（Derived 乘法）")
add("nci", "非控制權益價值（可贖回 5,348＋不可贖回 120；2026-09-30）", "US$M", 5000, 5468, 8000, DE, Q3K + " 資產負債表與 Note 8：可贖回非控制權益 5,348（其中 5,346 為 CME 集團持有 S&P Dow Jones Indices 27% 的權益；公司每期調整到估計贖回價值，即公允價值，Level 3）＋權益內非控制權益 120；只在 DCF 扣一次（v0.2：市值型 P/S 得到的已是母公司股東市值，Comparable 不再扣；規格第 5 節第 2 條）。高端 8,000＝27% × 指數分部稅後營業利益 TTM 約 1,160 × 約 25 倍（Assumed；若市場給 S&P DJI 的價值高於公司估計）")
# v0.2：資產負債表日（9-30）到評價日之間的現金流補進淨現金（舊版兩邊都沒算）
add("nci_dist", "支付給非控制權益（主要為 CME）的分配，全年", "US$M", None, 321, None, D0, K25 + " 現金流量表 FY2025：321；用於把 9-30 之後的自由現金流滾進淨現金時，先扣掉不屬於母公司股東的部分")
add("dps", "每股股利（年化；2026 季配 0.97 × 4）", "US$/股", None, 3.88, None, D0, Q3K + " Note 8：董事會 2026-01-14 核准 2026 年季配每股 0.97（2025 年 0.96）；年化 3.88")
add("rf", "無風險利率（美國 10 年期公債殖利率；2026-12-18，是否逾期見 Sens 頁首）", "比例", 0.0448, 0.0498, 0.0548, D0, "美國財政部 Daily Treasury Par Yield Curve Rates（home.treasury.gov，2026 年 CSV，10 Yr 欄）：2026-12-18 為 4.98%%（12-17 為 4.99%%）；共用檔 software_ai/data/market_params_%s.json 的 US 列為 %.2f%%（%s），本模型改取與現價同日的財政部讀數、不改共用檔；區間 ±0.5 個百分點" % (PX.DATE, MP_SH["value"] * 100, MP_SH["date"]))
add("rf_date", "無風險利率資料日期", "日期", None, datetime.date(2026, 12, 18), None, D0, "美國財政部殖利率曲線 2026-12-18")
add("data_date", "資料截止日（市場輸入）", "日期", None, PXD, None, D0, "市場輸入截止日（現價、rf、同業 P/S）；財報最新季為 Q3 2026（截至 2026-09-30，2026-10-27 公布）；2026-12-21 查 SEC EDGAR 申報清單（data.sec.gov submissions），10-Q 之後只有 8-K（2026-11-16／17 發債、2026-11-17 董事任命、2026-11-18 發債完成），沒有新季度實績")
add("build_date", "成品日", "日期", None, datetime.date(2026, 12, 24), None, D0, "本版建置日")
add("beta_raw", "Beta（5 年；兩來源中位數）", "—", 0.85, 1.02, 1.2, D0, "兩來源：StockAnalysis 5 年 β 1.02（統計頁，價格日 2026-12-11）、Yahoo Finance 5 年月 β 1.02（頁面快取 2026-12-04）；兩者相同；Blume 後 1.013。低 0.85／高 1.20 為區間假設（同業 ICE 0.82、MSCI 1.24，StockAnalysis）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.0070, 0.0088, 0.0120, DE, NTS + "：2036 年票據殖利率 6.001%、2031 年票據 5.635%（發行日 2026-11-16）；同日財政部 10 年期 5.12%、5 年期 4.93%（財政部殖利率曲線）→ 10 年期利差 0.88%（基準）、5 年期利差 0.70%（低端）；高端 1.20% 為假設")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC；本公司資產輕、明確期 FCFF÷NOPAT 約 1.1，與 RONIC＝WACC 隱含的再投資率不連續（見 README 診斷），採用哪一個待專案負責人裁示")
add("tax", "稅率（用於 NOPAT）", "比例", 0.21, 0.225, 0.24, IP, "公司 2026 指引 GAAP 與調整後稅率皆 22%–23%（Q3 新聞稿，Interested-party）；9M 2026 GAAP 有效稅率 1,220÷5,370＝22.7%（Derived）；FY2025 持續經營 1,338÷5,853＝22.9%（備考，Derived）；取 22.5%", "公司指引")
add("wacc_adj", "WACC 平移（加在計算出的 WACC 上；DCF 規格 4 節 WACC ±1 點；RONIC 隨之平移）", "比例", -0.01, 0.0, 0.01, AS, "DCF 標準規格 v1.1.4 第 4 節：WACC ±1 點敏感度；基準 0")
add("tv_alt", "終值方法開關：0＝NOPAT×(1+g)×(1−g/RONIC)（基準）；1＝最後預測年度 FCFF×(1+g)（替代法；Sens 用）", "0／1", 0, 0, 1, AS, "DCF 標準規格 v1.1.4 第 4 節替代法；替代法不假設再投資率，只作對照")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
# 2026-12-24：歷史 P/S 更正後 PSG 有效點由 11 變 15，工具會自動改用兩讀數幾何平均。但 PSG 的分母是營收年增，2022-02-28 併入 IHS Markit
# 使 2022-12 至 2023-12 五季的年增含併購（12%–38%），規格第 5 節第 4 條要求剔除併購；剔除後剩 10 點，少於 12，只用 PS 讀數。另兩種算法並列（rel_geo、rel_geox）。
_PSGX = [x["rel"] for x in RM["psg_series"] if x["rel"] is not None and x["q"] >= "2024-03-31"]
assert len(_PSGX) < 12, "剔除併購季後 PSG 有效點已達 12，須改回兩讀數幾何平均"
CM = RM["ps_reading"]; CM_LO, CM_HI = RM["ps_stats"]["min"], RM["ps_stats"]["max"]
_clamp = lambda x: min(max(x, CM_LO), CM_HI)
add("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位數；乘在同業中位 P／S 上）", "倍", CM_LO, CM, CM_HI, DE,
    "讀 software_ai/data/relmult_hist/out/spgi.json（方法 %s）：PS 讀數 %.4f（%d 個有效點）；低／高＝PS 序列單季最小與最大 %.4f／%.4f。PSG 讀數不進基準：併入 IHS Markit（2022-02-28 完成）使 2022-12 至 2023-12 五季的營收年增含併購，依規格第 5 節第 4 條剔除後剩 %d 點，少於 12。S&P Global 6 季與 Verisk 12 季的歷史營收已於 2026-12-24 依 SEC 申報更正（資料商少算一季或缺值），更正前基準為 1.087。2026-09 起為持續經營口徑，之前的營收含已分拆的 Mobility。2022-03（%.3f，即高端）受併購完成時點影響偏高" % (RM_METHOD, CM, RM["valid_points"]["ps"], CM_LO, CM_HI, len(_PSGX), CM_HI))
add("rel_geo", "相對倍數：PS 與 PSG 兩讀數幾何平均，不剔除併購季（對照；Sens 用）", "倍", None, _clamp(RM["geo_base"]), None, DE, "relmult_hist JSON geo_base %.4f（PSG 歷史中位 %.3f × 過去四季成長比 %.3f）；併購季的 PSG 被壓低，所以係數偏低" % (RM["geo_base"], RM["psg_stats"]["median"], RM["growth_ratio"]["value"]))
add("rel_geox", "相對倍數：PS 與 PSG 兩讀數幾何平均，剔除併購季（對照；Sens 用）", "倍", None, _clamp((CM * _st.median(_PSGX) * RM["growth_ratio"]["value"]) ** 0.5), None, DE, "PSG 只取 2024-03 起 %d 點，中位 %.3f × 過去四季成長比 %.3f；點數不足 12，只作對照" % (len(_PSGX), _st.median(_PSGX), RM["growth_ratio"]["value"]))
add("ps_peer", "同業中位 P／S（現價日；Comparable 主腿）", "倍", None, PP["peer_median_ps"], None, DE, "software_ai/data/relmult_hist/out/%s（價格＝%s 收盤；股數與 TTM 營收見 peer_ps.d/%s/spgi.csv；市值÷最新 TTM 營收；同業 %d 家中位數；逾期 %d 家：%s）" % (PPF, PPD, PPDATE, PP["n_peers"], PP["n_stale"], "、".join(PP["stale"]) or "無"))
add("ps_peer_date", "同業 P／S 價格日（目標日；個別同業逾期見說明）", "日期", None, datetime.date.fromisoformat(PPD), None, DE, "peer_ps JSON as_of；逾期同業 %s（照原則第 15 條標示）" % ("、".join(PP["stale"]) or "無"))
PSR_ = {r_["代號"]: r_ for r_ in PPCSV}
_ps = lambda t: float(PSR_[t]["市值（百萬，幣別同左）"]) / float(PSR_[t]["最新 TTM 營收（百萬）"])
PS_SUB = _st.median(_ps(t) for t in ("MCO", "MSCI", "ICE"))
PS_SUB2 = _st.median(_ps(t) for t in ("FDS", "LSEG"))
add("ps_peer_sub", "同業中位 P／S：只用 MCO、MSCI、ICE（評等與指數寡占類；Sens 用）", "倍", None, PS_SUB, None, DE, "MCO、MSCI、ICE 三家 P／S（peer_ps %s 檔）中位數。注意：換同業組後相對倍數 rel_mult（%.3f）未重算，只作方向參考" % (PPDATE, CM))
add("ps_peer_sub2", "同業中位 P／S：只用 FDS、LSEG（金融資料終端與資料平台類，與 Market Intelligence 直接競爭；Sens 用）", "倍", None, PS_SUB2, None, DE, "FDS、LSEG 兩家 P／S（peer_ps %s 檔）中位數；換組後 rel_mult 未重算，只作方向參考；LSEG 為半年報、英鎊" % PPDATE)
add("ps_peer_db", "同業中位 P／S：資料庫最近一季中位（對照；Sens 用）", "倍", None, PP["db_last_quarter"]["median"], None, DE, "peer_ps JSON db_last_quarter（季末 %s，%d 家）" % (PP["db_last_quarter"]["q"], PP["db_last_quarter"]["n_peers"]))
_h = [x["rel"] for x in RM["ps_series"] if x["rel"] is not None and x["q"][5:7] in ("06", "12") and x["n_peers"] >= 5]
REL_H = _st.median(_h)
add("rel_half", "相對倍數：只取 6 月底與 12 月底的季點（LSEG 只有半年資料；Sens 用）", "倍", None, REL_H, None, DE, "relmult_hist/out/spgi.json 的 ps_series 只取半年點（%d 點）中位數；LSEG 只有半年資料，3 月與 9 月底的同業中位少一家；規格未訂此做法，只作對照" % len(_h))
add("rel_one", "相對倍數：＝1.00 對照（Sens 用；非量測值）", "倍", None, 1.0, None, AS, "對照案；基準為量測值 %.3f" % CM)
# 分部基期與 Q4 2026 假設
GQ4 = {"rat": (0.0, 0.01, 0.03), "idx": (0.06, 0.12, 0.18), "en": (0.01, 0.035, 0.06), "mi": (0.025, 0.045, 0.065)}
GQ4_SRC = {"rat": "Q3 2026 年增 +2.5%、9M +10.6%（Verified）；公司稱再融資牆約 11 兆美元（CEO，Interested-party）；公司 12-08 會議稱全年發行量年增 6.5%–8% 可能落在下緣（第三方會議摘要，Interested-party）；Q4 取 +1%（v0.1 為 +3%）",
           "idx": "Q3 2026 年增 +20%、9M +19%（ETF 資產管理規模創新高 6.5 兆美元，CFO，Interested-party）；資產連動費隨市場；Q4 取 +12%（市場持平下的年增仍受年初以來 AUM 增加支撐）",
           "en": "Q3 2026 年增 +5.9%（有機 +6%）、9M +5.1%；Q4 取 +3.5%（2026 前三季含處分影響約 −1 點）",
           "mi": "Q3 2026 年增 +6.8%（有機 +7%）、9M +7.0%；MI ACV 成長約 6.5%（CFO，Interested-party）；Q4 取 +4.5%（2025 年 Q4 有 EDM 與 thinkFolio 處分前的營收）"}
for k in SEGK:
    add("r9_" + k, f"{LAB[k]} 營收：2026 前三季", "US$M", None, M9_26[k], None, D0, ER3 + " Exhibit 4（持續經營、重編後分部）")
    add("q4_" + k, f"{LAB[k]} 營收：Q4 2025（重編後）", "US$M", None, Q4_25[k], None, D0, RC6 + "：三個月截至 2025-12-31 表")
    add("gq4_" + k, f"{LAB[k]} Q4 2026 營收年增（相對 Q4 2025 重編）", "比例", GQ4[k][0], GQ4[k][1], GQ4[k][2], AS, GQ4_SRC[k] + "（Assumed；公司全年指引總營收成長 7.4%–8.4% 只作參照，不反推）")
    add("a9_" + k, f"{LAB[k]} 調整後營業利益：2026 前三季", "US$M", None, AM9_26[k], None, D0, ER3 + " Exhibit 5")
    add("mq4_" + k, f"{LAB[k]} Q4 2026 調整後營業利益率（取 Q4 2025 重編實績；Q4 季節性）", "比例", MQ4[k] - 0.02, MQ4[k], MQ4[k] + 0.02, DE, "Q4 2025 重編調整後營業利益 %d ÷ 營收 %d（%s）" % (AQ4_25[k], Q4_25[k], RC6))
add("e9_elim", "分部間沖銷：2026 前三季", "US$M", None, M9_26["elim"], None, D0, ER3 + " Exhibit 4")
add("q4_elim", "分部間沖銷：Q4 2025（重編後）", "US$M", None, Q4_25["elim"], None, D0, RC6)
add("elim_pct", "分部間沖銷占分部營收合計（FY2027 起）", "比例", None, 0.0142, None, DE, "9M 2026 159÷（3,912＋1,606＋1,992＋3,723）＝1.42%；FY2025 200÷13,789＝1.45%（Derived；沖銷主要是 MI 向 Ratings 支付的資料使用費）")
add("cc9", "公司未分配費用（調整後）：2026 前三季", "US$M", None, 113, None, D0, ER3 + " Exhibit 5：Adjusted corporate unallocated expense 113")
add("cc_q4", "公司未分配費用（調整後）：Q4 2026（假設）", "US$M", 35, 50, 60, AS, "公司 2026 指引調整後 160–170（Interested-party）→ Q4 隱含 47–57；Q4 2025 重編 48；取 50")
add("cc_pct", "公司未分配費用（調整後）占營收（FY2027 起）", "比例", 0.009, 0.011, 0.013, DE, "TTM（Q4 2025＋9M 2026）161÷14,546＝1.1%%；FY2025 重編 179÷13,589＝1.3%%（%s）" % RC6)
add("opg26", "處分利得（FY2026 前三季實績；Q4 假設 0；不進 NOPAT 與 DCF）", "US$M", None, 386, None, D0, ER3 + " Exhibit 1：Gain on dispositions 386（Energy 200、MI 172、公司 14）")
add("acq9", "收購相關無形資產攤銷：2026 前三季", "US$M", None, 598, None, D0, ER3 + " Exhibit 5：Deal-related amortization 598（現金流量表 Amortization of intangibles 598）")
add("acq_q4", "收購相關無形資產攤銷：Q4 2026（假設）", "US$M", None, 200, None, DE, "公司 2026 指引約 800（Interested-party）− 9M 598 ≈ 202；Q3 2026 單季 199（Derived）")
add("acq_dec", "收購攤銷逐年衰減率（FY2027 起；不含新併購）", "比例/年", 0.0, 0.03, 0.08, AS, "FY2024 775、FY2025 766（備考持續經營，%s）、FY2026E 約 800（含 2026 年小型併購）；IHS Markit 無形資產攤銷期長，衰減慢；區間 0–8%%" % PF6)
add("adj9", "其他調整項（重組、併購與處分相關、法務等；不含處分利得與收購攤銷）：2026 前三季", "US$M", None, 94, None, DE, ER3 + " Exhibit 5：非 GAAP 調整合計 −292（利益）＝處分利得 386 減其他費用；故其他費用＝386−292＝94（Derived）；核對：調整後營業利益 5,933 − 收購攤銷 598 − 94 ＋ 386 ＝ GAAP 營業利益 5,627")
add("adj_q4", "其他調整項：Q4 2026（假設）", "US$M", 80, 100, 120, AS, "依公司 2026 GAAP 稀釋 EPS 指引 16.25–16.50（Interested-party）反推 Q4 約 80–120（模型內每 1 百萬美元其他調整使 FY2026 GAAP EPS 約減 0.0024 美元；Derived 反推）；9M 2026 平均約 31／季，Q4 另含 Capital IQ 策略檢討與 Mobility 分拆後續成本；v0.1 修正前為 30（區間 10–80），使 FY2026 GAAP EPS 16.53 略高於指引上限；取 100")
add("adj_oth", "其他調整項（FY2027 起每年；現金性質，不加回）", "US$M/年", 60, 120, 340, AS, "9M 2026 94（年化約 125）；FY2025 持續經營約 336（重編調整後營業利益 6,975 − 收購攤銷 807（含權益法 41）＋處分利得 273 − GAAP 營業利益 6,105；含分拆前成本，Derived）；取 120，高端 340＝FY2025 水準")
add("dep_pct", "折舊占營收（含內部使用軟體；不含收購攤銷）", "比例", None, 0.0078, None, DE, "9M 2026 86÷11,074＝0.78%%（%s）；FY2025 持續經營 96÷13,589＝0.71%%（%s）" % (ER3, PF6))
add("dep9", "折舊：2026 前三季", "US$M", None, 86, None, D0, ER3 + " Exhibit 3")
add("capex_pct", "資本支出占營收", "比例", 0.008, 0.011, 0.015, DE, "公司 2026 指引 155–165（Interested-party）÷ FY2026E 營收約 14.7B ≈ 1.1%；9M 2026 93÷11,074＝0.84%（Verified 比例 Derived）；FY2025 含 Mobility 195÷15,336＝1.3%（10-K）")
add("wc_k", "營運資金流入占營收增量比例", "比例", -0.05, 0.05, 0.15, AS, "預收收入 3,767（9-30）與營收同向成長、帶來流入；9M 2026 營業資產負債淨變動 −766（季節性：Q1 支付年度獎金、預收收入在 Q4 入帳）；取 5%，區間 −5%–15%")
add("sbc_pct", "股票薪酬占營收（只用於 DCF 加回對照與落差分解；不進目標價）", "比例", 0.009, 0.0115, 0.014, DE, "9M 2026 127÷11,074＝1.15%（Q3 2026 10-Q Note 7）；FY2025 含 Mobility 236÷15,336＝1.54%（10-K）；遠低於 G13 門檻 15%")
add("oth26", "FY2026 業外淨額（淨利息＋其他收益；GAAP）", "US$M", None, -375, None, DE, "9M 2026 淨利息 −267、其他收益 +10（Verified）；公司 2026 GAAP 淨利息指引 380–390（Interested-party）→ Q4 約 −118（含 2026-11 新發 20 億美元票據）；合計約 −375")
add("oth_run", "FY2027 起每年業外淨額（淨利息）", "US$M", -560, -460, -400, AS, "債務 13,062＋2026-11 新發 2,000＝15,062；Q3 2026 淨利息 87／季（年化約 350）＋新票據約 117（5.6%–6.0%）≈ 465；以借款支應買回時債務再增，區間 −560 至 −400")
add("nci_pct", "非控制權益淨利占持續經營淨利（僅 EPS 顯示）", "比例", None, 0.078, None, DE, "TTM：（FY2025 349 − 9M 2025 259 ＋ 9M 2026 323）÷（4,515 − 3,350 ＋ 4,150）＝413÷5,315＝7.8%%（%s；%s；Derived；主要為 CME 持有 S&P DJI 27%%）" % (ER3, PF6))
add("sh26", "FY2026 加權稀釋股數（僅用於 EPS 顯示）", "M股", None, 293.3, None, DE, "9M 2026 加權稀釋 294.9M、Q3 291.6M（Q3 新聞稿）；Q4 約 288.6M；全年約 293.3M")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.01, 0.03, 0.045, AS, "2025 年加權稀釋 305.1→Q3 2026 291.6M（約 −4%／年）；公司預期 2026 年買回逾 70 億美元（Interested-party）；僅影響 EPS 顯示")
add("sh_pb", "對照：Q4 2026 續買回後的估計流通股數（Sens 用）", "M股", None, 283.6, None, AS, "公司預期 2026 全年買回逾 70 億美元（Q3 新聞稿，Interested-party），前三季 41 億 → Q4 約 29 億；以均價約 460 美元估 6.3M 股；期末流通 289.9 − 6.3 ＝ 283.6（評價股數公式另扣 ASR 追加 1.3M，與基準同口徑；Assumed；只用於 Sens 組合案，股數與現金同步調整）")
add("cash_pb", "對照：Q4 2026 續買回後的現金（Sens 用）", "US$M", None, 2441 - 2900, None, AS, "現金 2,441 − 買回 2,900（Assumed；同 sh_pb 組合案；負值代表需新增借款，2026-11 新發票據 20 億即為此類）")
# 命題模組（原型 S：專有資料與基準 × 模型替代）
add("s_ttm_mi", "Market Intelligence：AI 產品與 AI 通路（Kensho LLM-ready API、MCP 連接、ChatIQ）占 ACV 比例：近四季平均（已內含於 TTM 利潤率）", "比例", 0.02, 0.04, 0.08, AS, "公司未揭露占比；CFO（2026-10-27 法說，Interested-party）：獨立 AI 產品對 Kensho Data & Platforms 營收成長貢獻約 0.5 個百分點；CEO：AI 客戶的 ACV 成長為非 AI 客戶的 1.8 倍、API 呼叫量年增逾 40 倍；占比 Assumed")
add("s_end26_mi", "Market Intelligence：AI 產品占 ACV 比例：FY2026 年底", "比例", 0.03, 0.05, 0.10, AS, "同上；年底取 5%")
add("s_ttm_en", "Energy：AI 產品（CERA Titan 等）占 ACV 比例：近四季平均", "比例", 0.0, 0.02, 0.05, AS, "CEO（2026-10-27）：Energy 的 AI 客戶 ACV 成長約為非 AI 客戶 3 倍（Interested-party）；占比未揭露，Assumed")
add("s_end26_en", "Energy：AI 產品占 ACV 比例：FY2026 年底", "比例", 0.01, 0.03, 0.06, AS, "同上；Assumed")
add("adopt_en", "Energy 的 AI 占比增速相對 Market Intelligence 的倍數", "倍", 0.2, 0.5, 1.0, AS, "Platts 以基準價授權為主（交易所與合約引用），AI 產品集中在 CERA 研究與資料；倍數 Assumed")
add("rec_mi", "Market Intelligence 訂閱營收占比（把 ACV 占比轉為營收占比的代理）", "比例", None, 0.826, None, DE, "9M 2026 訂閱 3,076 ÷ 3,723 ＝ 82.6%（Q3 新聞稿 Exhibit 6；其餘為經常性變動費 518 與非訂閱 129）")
add("rec_en", "Energy 訂閱營收占比", "比例", None, 0.857, None, DE, "9M 2026 訂閱 1,708 ÷ 1,992 ＝ 85.7%（Q3 新聞稿 Exhibit 6）")
add("s_max", "AI 產品占 ACV 比例上限", "比例", 0.40, 0.60, 0.85, AS, "無證據；上限只影響遠期")
add("dec", "AI 占比年增點數逐年衰減係數", "倍", 0.5, 0.7, 0.9, AS, "無證據；判斷題")
add("gs_mi", "Market Intelligence 客戶／使用量毛成長（未扣替代）", "比例/年", 0.01, 0.03, 0.05, AS, "公司未揭露席位與客戶數；有機固定匯率成長 9M 2026 +7%（Verified）、ACV 約 +6.5%（CFO）無法拆量與價")
add("pu_mi", "Market Intelligence 每客戶年費的非 AI 價格與組合提升", "比例/年", 0.02, 0.035, 0.05, AS, "無揭露；判斷題")
add("gs_en", "Energy 客戶／使用量毛成長", "比例/年", 0.0, 0.02, 0.04, AS, "有機成長 9M 2026 +5%、Q3 +6%（Verified）；量價無法拆")
add("pu_en", "Energy 每客戶年費的非 AI 價格與組合提升", "比例/年", 0.015, 0.03, 0.045, AS, "無揭露；Platts 基準價授權有定價權（判斷題）")
add("e_mi", "Market Intelligence 對通用代理替代的暴露係數（基準＝1.00）", "倍", 0.7, 1.0, 1.3, AS, "以 MI 為 1.00 基準：Capital IQ 終端、研究與篩選工具最可能被「通用代理＋第三方資料」繞過；Kensho Data（Compustat、財務與預估）本身是代理要用的資料，暴露較低；公司已就 Capital IQ 與相關資料業務啟動策略檢討（Q3 新聞稿）")
add("e_en", "Energy 對替代的暴露係數", "倍", 0.1, 0.35, 0.6, AS, "Platts 基準價為交易與合約引用的標準，通用模型無法產生；CERA 研究與資料較可被替代；假設")
add("g_rat", "Ratings 營收成長（FY2027 起；不受通用代理替代，與 AI 命題分開）", "比例/年", 0.03, 0.055, 0.08, AS, "FY2023→FY2025 年增 31%→8%（3,332→4,370→4,724，10-K；發行量循環回升）、TTM 5,099；9M 2026 +11%、Q3 +2.5%；CEO：未來 4 年再融資牆約 11 兆美元（Interested-party）；評等受 NRSRO 監管與債券發行慣例保護，AI 不改變發行人付費需求（Assumed）；基準 5.5%")
add("g_idx", "Indices 營收成長（FY2027 起；資產連動費、交易所衍生品與授權；不受通用代理替代）", "比例/年", 0.04, 0.08, 0.11, AS, "FY2023→FY2025 年增 16%→14%（1,403→1,628→1,850）、9M 2026 +19%；資產連動費隨市場與資金流（ETF 規模 6.5 兆美元、淨流入逾 6,000 億，CFO 與 CEO，Interested-party）；基準 8% 不假設市場持續大漲；費率壓縮為非 AI 風險")
add("g_idx27", "Indices FY2027 額外成長：Cboe 新授權合約", "比例", 0.0, 0.02, 0.02, IP, "公司 2026-12-08 於 Goldman Sachs 金融服務會議稱 Cboe 新合約 2027 年多貢獻約 2 個百分點（第三方會議摘要：https://quartr.com/events/s-p-global-inc-spgi-goldman-sachs-2026-u-s-financial-services-conference_3eENuvLC；未取得逐字稿）；只加在 FY2027 一年，之後留在營收基期內；低端 0＝不採", "公司管理層說法")
add("tok_k", "每 1,000 美元 AI 產品營收對應的年 token 量", "M token／US$1k", 10, 30, 100, AS, "公司未揭露 token 量或推論成本（未找到）；沿用專業資訊樣板（RELX、Thomson Reuters）基準 30；SPGI 的 AI 通路有相當部分是把資料交給客戶自己的模型（MCP、LLM-ready API），推論由客戶付費，故實際可能偏低；承重 Assumed")
add("ptok", "向模型商購買的每百萬 token 混合價（Sol 層級、workload E 的新鮮／快取／輸出組合；類比）", "US$/M token", PT_LO, PT_BASE, PT_HI, AN, "Tokenomics v22.6：IF_PriceFresh／Cached／Out_Sol 依 IF_TaskTokFresh／Cached／Dec 的 workload E 加權＝%.4f；低端＝Luna 層級同組合 %.4f；高端＝Sol workload D 輸出佔比高的組合 %.4f（上界：只動成本一邊）。SPGI 向誰、以何價購買未揭露，故標類比" % (PT_BASE, PT_LO, PT_HI))
add("px_dec", "每百萬 token 市場價逐年變動（FY2027 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準 0（不降價，保守）；低端每年降 25%")
SC = {
    "rho": ("客戶使用量被通用代理替代的年縮減率（以 Market Intelligence 暴露＝1.00 計；FY2027 起）", "比例/年", 0.005, 0.015, 0.04, AS, "無揭露；到目前為止 MI 有機成長未見放緩（9M 2026 +7%、ACV 約 6.5% 且由 6% 上升，Verified／Interested-party）；同業 FactSet P/S 4.3 倍、市場對終端被替代的擔憂見於倍數，但不是營運證據；三情境以替代率分化", ""),
    "ds0": ("AI 產品占 ACV 比例 FY2027 增加點數（之後逐年衰減；MI 基準）", "比例", 0.04, 0.025, 0.01, AS, "AI 產品對 MI 成長貢獻約 0.5 個百分點（CFO）；以溢價 0.30 換算約對應每年增加 1.7 點；三情境為採用速度假設", ""),
    "prem": ("AI 產品（含授權給模型商與 MCP 通路）相對傳統產品的每客戶年費溢價（以占比增加點數乘之成為年費提升）", "倍", 0.35, 0.30, 0.20, AS, "CEO：與前沿模型的資料授權「以穩健定價保護智慧財產」（Interested-party）；溢價幅度未揭露", ""),
    "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
for k in SEGK:
    add("m_" + k, f"{LAB[k]} 調整後營業利益率（近四季 TTM，含已內含的推論成本；全期持平）", "比例", MTTM[k] - 0.02, MTTM[k], MTTM[k] + 0.02, DE, "（Q4 2025 重編 ＋ 9M 2026）分部調整後營業利益 ÷ 同期營收：%d÷%d（%s；%s；原則第 35 條：比率以最近實績為起點、改善路徑只放 Sens）" % (TTM_A[k], TTM_REV[k], RC6, ER3))

for _k, _v in SETS.items():
    for _i, _row in enumerate(INP):
        if _row[0] == _k:
            INP[_i] = _row[:4] + ((datetime.date.fromisoformat(_v) if isinstance(_v, str) else _v),) + _row[5:]

ws = SH["In"]
ws["A1"] = "S&P Global 個股模型 v0.3 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M（US GAAP），會計年度＝曆年（FY2026＝2026-01-01～2026-12-31）；持續經營口徑（Mobility 2026-07-01 分拆，列終止營業）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 _A／_B／_C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
IR = {}
r = 4
for key, label, unit, lo, base, hi, tag, src, inc in INP:
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
            if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
    ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
    r += 1
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        IR[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        ws.cell(r, 5, v).font = BLUE
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1):
    ws.cell(r, j, h).font = BOLD
SCN_H = r
r += 1
SCN_ROWS = {}
for pre, key in (("rho", "scn_rho"), ("ds0", "scn_ds0"), ("prem", "scn_prem"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1


def I(key):
    return f"In!$E${IR[key]}"


def _fp():
    return hashlib.sha256(json.dumps([(k, (ws.cell(IR[k], 5).value if not isinstance(ws.cell(IR[k], 5).value, datetime.date) else str(ws.cell(IR[k], 5).value))) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]


fp0 = _fp()

# ---------------------------------------------------------------- Q 頁（公司申報的歷史數字；每列一個出處）
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025"]
Q = SH["Q"]
Q["A1"] = "Q 頁：公司申報的歷史數字（US$M，US GAAP）。Mobility 於 2026-07-01 分拆（Mobility Global，NYSE：MBGL），自 Q3 2026 起列終止營業；持續經營口徑的 FY2023–FY2025 取自 2026-07-06 備考財務報表（8-K/A 附件 99.2）。"
Q["A2"] = "分部重編（2026-07-06）：451 Research 與 Maritime & Trade 由 MI 移到 Energy（原 Commodity Insights），並改變費用分攤；新口徑的分部數字只有 FY2025 與各季。FY2023–FY2024 的 Energy／MI 只有舊口徑（列為對照，兩者合計可比）。每列單一標記。"
for j, h in enumerate(["指標"] + YR + ["單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
rr = 4


def qrow(key, lab, vals, unit, src, tag, inc=""):
    global rr
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in enumerate(vals, 2):
        if v is not None:
            Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, UC, unit); Q.cell(rr, UC + 1, src); Q.cell(rr, UC + 2, tag); Q.cell(rr, UC + 3, inc)
    rr += 1


qrow("rat", "Ratings 營收", SEGY["rat"], "US$M", K25 + " 分部附注（重編不影響 Ratings 營收：" + RC6 + "）", D0)
qrow("idx", "Indices 營收", SEGY["idx"], "US$M", K25 + " 分部附注（重編不影響）", D0)
qrow("en", "Energy 營收（新口徑；FY2025 重編）", SEGY["en"], "US$M", RC6 + "：FY2025 2,525＝原 Commodity Insights 2,299＋自 MI 轉入 226", D0)
qrow("mi", "Market Intelligence 營收（新口徑；FY2025 重編）", SEGY["mi"], "US$M", RC6 + "：FY2025 4,690＝原 4,916 − 轉出 226", D0)
qrow("ci_old", "對照：Commodity Insights 營收（舊口徑，重編前）", SEGY["ci_old"], "US$M", K25, D0)
qrow("mi_old", "對照：Market Intelligence 營收（舊口徑，重編前）", SEGY["mi_old"], "US$M", K25, D0)
qrow("mob", "對照：Mobility 營收（2026-07-01 分拆，終止營業）", SEGY["mob"], "US$M", K25, D0)
qrow("eng", "對照：Engineering Solutions 營收（2023-05 出售）", SEGY["eng"], "US$M", K25, D0)
qrow("elim", "分部間沖銷", SEGY["elim"], "US$M", K25 + "；FY2025 重編後同值（" + RC6 + "）", D0)
qrow("rev_rep", "合併營收（當年申報，含 Mobility）", SEGY["rev_rep"], "US$M", K25, D0)
qrow("rev_cont", "合併營收（持續經營，扣 Mobility）", SEGY["rev_cont"], "US$M", PF6, D0)
Q.cell(rr, 1, "核對：舊口徑分部合計（含 Mobility 與 Engineering）＋沖銷 − 當年申報營收（應為 0）"); QR["chk"] = rr
for y, col in QC.items():
    Q.cell(rr, 2 + YR.index(y), "=" + "+".join(f"{col}{QR[k]}" for k in ("rat", "idx", "ci_old", "mi_old", "mob", "eng", "elim")) + f"-{col}{QR['rev_rep']}")
rr += 1
Q.cell(rr, 1, "核對：持續經營＝當年申報 − Mobility（Engineering Solutions 2023-05 出售、未列終止營業，仍含在持續經營內；應為 0）"); QR["chk_c"] = rr
for y, col in QC.items():
    Q.cell(rr, 2 + YR.index(y), f"={col}{QR['rev_rep']}-{col}{QR['mob']}-{col}{QR['rev_cont']}")
rr += 1
Q.cell(rr, 1, "核對：新口徑分部合計＋沖銷 − 持續經營營收（FY2025；應為 0）"); QR["chk_n"] = rr
Q.cell(rr, 4, f"=D{QR['rat']}+D{QR['idx']}+D{QR['en']}+D{QR['mi']}+D{QR['elim']}-D{QR['rev_cont']}")
rr += 1
for k in SEGK:
    qrow("a_" + k, LAB[k] + " 調整後營業利益（FY2025 重編）", (None, None, A25[k]), "US$M", RC6 + " 12 個月表 Adjusted (as recast)", D0)
qrow("a_cc", "公司未分配費用（調整後；FY2025 重編）", (None, None, A25["cc"]), "US$M", RC6, D0)
qrow("a_eq", "權益法投資收益（調整後；OSTTRA，2025-10-10 出售）", (None, None, A25["eq"]), "US$M", RC6 + "；" + Q3K + "（OSTTRA 出售）", D0)
qrow("aop", "調整後營業利益（合計；FY2025 重編）", (None, None, AOP25), "US$M", "上列六項相加（Derived；公司未在重編新聞稿列總額）", DE)
qrow("ebit", "營業利益（GAAP，持續經營）", (None, 5206, 6105), "US$M", PF6 + "（持續經營小計欄；FY2025 不含交易會計調整 35）", D0)
qrow("gain", "處分利得（GAAP）", (None, 59, 273), "US$M", PF6, D0)
qrow("dep", "折舊（持續經營）", (None, 83, 96), "US$M", PF6, D0)
qrow("amort", "無形資產攤銷（持續經營；全屬收購相關）", (None, 775, 766), "US$M", PF6, D0)
qrow("eqinc", "權益法投資收益（GAAP）", (None, 43, 28), "US$M", PF6, D0)
qrow("int", "淨利息費用（持續經營）", (None, 298, 288), "US$M", PF6, D0)
qrow("othinc", "其他收益淨額（持續經營）", (None, 25, 36), "US$M", PF6, D0)
qrow("pbt", "持續經營稅前利益", (None, 4933, 5853), "US$M", PF6, D0)
qrow("taxh", "所得稅（持續經營）", (None, 1049, 1338), "US$M", PF6, D0)
qrow("ni", "持續經營淨利（含非控制權益）", (None, 3884, 4515), "US$M", PF6, D0)
qrow("ncih", "非控制權益淨利", (None, 315, 349), "US$M", PF6, D0)
qrow("ni_a", "歸屬 S&P Global 的持續經營淨利", (None, 3569, 4166), "US$M", PF6, D0)
qrow("sh_c", "加權稀釋股數（M）", (None, 311.9, 305.1), "M股", PF6, D0)
qrow("capex_r", "資本支出（含 Mobility；當年申報）", (143, 124, 195), "US$M", K25 + " 現金流量表；持續經營口徑未揭露（未找到）", D0)
qrow("sbc_r", "股票薪酬（含 Mobility；當年申報）", (171, 247, 236), "US$M", K25 + " Note 8", D0)
qrow("divp", "普通股股利支付", (1147, 1134, 1170), "US$M", K25 + " 現金流量表", D0)
qrow("bbk", "庫藏股買回", (3301, 3301, 5001), "US$M", K25 + " 現金流量表", D0)
qrow("ncid", "支付非控制權益（主要為 CME 集團）", (280, 287, 321), "US$M", K25 + " 現金流量表", D0)
rr += 1
# 單季表
Q.cell(rr, 1, "單季（持續經營、重編後；US$M）").font = BOLD
for j, h in enumerate(["指標", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026", "TTM", "標記", "單位", "來源", "來源誘因"], 1):
    Q.cell(rr + 1, j, h).font = BOLD
QQ = {}
rr += 2
SRC_Q = "Q4 2025 與 Q1 2026＝" + RC6 + "；Q3 2026＝" + ER3 + "；Q2 2026＝9M 2026 − Q1 − Q3（Derived）；TTM＝四季相加"
for k in SEGK + ("elim",):
    QQ[k] = rr
    Q.cell(rr, 1, "單季營收：" + (LAB.get(k) or "分部間沖銷"))
    for j, d_ in enumerate((Q4_25, Q1_26, Q2_26, Q3_26), 2): Q.cell(rr, j, d_[k]).font = BLUE
    Q.cell(rr, 6, f"=SUM(B{rr}:E{rr})"); Q.cell(rr, 8, "US$M"); Q.cell(rr, 9, SRC_Q); Q.cell(rr, 7, DE)
    rr += 1
QQ["rev"] = rr
Q.cell(rr, 1, "單季營收：合併（持續經營）")
for j, v in enumerate(REV_Q.values(), 2): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 6, f"=SUM(B{rr}:E{rr})"); Q.cell(rr, 8, "US$M"); Q.cell(rr, 9, PF6 + "（Q4 2025、Q1 2026）；" + ER3 + "（Q3 2026、9M）；Q2＝9M 11,074 − 3,717 − 3,678"); Q.cell(rr, 7, D0)
rr += 1
QQ["chk"] = rr
Q.cell(rr, 1, "核對：單季分部合計＋沖銷 − 合併（應為 0）")
for col in "BCDEF":
    Q.cell(rr, " BCDEF".index(col) + 1, "=" + "+".join(f"{col}{QQ[k]}" for k in SEGK + ("elim",)) + f"-{col}{QQ['rev']}")
rr += 1
for k in SEGK + ("cc",):
    QQ["a_" + k] = rr
    Q.cell(rr, 1, "單季調整後營業利益：" + (LAB.get(k) or "公司未分配費用"))
    for j, d_ in enumerate((AQ4_25, AQ1_26, AQ2_26, AQ3_26), 2): Q.cell(rr, j, d_[k]).font = BLUE
    Q.cell(rr, 6, f"=SUM(B{rr}:E{rr})"); Q.cell(rr, 8, "US$M"); Q.cell(rr, 9, SRC_Q.replace("營收", "調整後營業利益")); Q.cell(rr, 7, DE)
    rr += 1
QQ["aop"] = rr
Q.cell(rr, 1, "單季調整後營業利益：合計")
for j, col in enumerate("BCDEF", 2):
    Q.cell(rr, j, "=" + "+".join(f"{col}{QQ['a_'+k]}" for k in SEGK + ("cc",)))
Q.cell(rr, 8, "US$M"); Q.cell(rr, 9, "上列相加；Q3 2026 1,969、9M 2026 5,933 與新聞稿 Exhibit 5 一致"); Q.cell(rr, 7, DE)
rr += 1
QQ["ttm"] = rr
Q.cell(rr, 1, "TTM 營收（Q4 2025 至 Q3 2026；US$M）"); Q.cell(rr, 2, f"=F{QQ['rev']}"); Q.cell(rr, 8, "US$M"); Q.cell(rr, 9, "四季相加（Derived）＝FY2025 13,589 − 9M 2025 10,117 ＋ 9M 2026 11,074"); Q.cell(rr, 7, DE)
rr += 1
QQ["share"] = rr
Q.cell(rr, 1, "Ratings＋Indices 占分部調整後營業利益（TTM）")
Q.cell(rr, 2, f"=(F{QQ['a_rat']}+F{QQ['a_idx']})/(F{QQ['a_rat']}+F{QQ['a_idx']}+F{QQ['a_en']}+F{QQ['a_mi']})"); Q.cell(rr, 8, "比例"); Q.cell(rr, 9, "命題核心問題：兩個寡占業務的獲利占比（Derived）"); Q.cell(rr, 7, DE)
rr += 1
QQ["share_mi"] = rr
Q.cell(rr, 1, "Market Intelligence 占分部調整後營業利益（TTM）")
Q.cell(rr, 2, f"=F{QQ['a_mi']}/(F{QQ['a_rat']}+F{QQ['a_idx']}+F{QQ['a_en']}+F{QQ['a_mi']})"); Q.cell(rr, 8, "比例"); Q.cell(rr, 9, "Derived"); Q.cell(rr, 7, DE)
rr += 1
QQ["org"] = rr
Q.cell(rr, 1, "有機固定匯率營收成長（9M 2026，公司定義）：合併／Ratings／Indices／Energy／MI")
for j, v in enumerate((0.09, 0.10, 0.18, 0.05, 0.07), 2): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 8, "比例"); Q.cell(rr, 9, ER3 + " Exhibit 7"); Q.cell(rr, 7, D0)
rr += 1
QQ["sub"] = rr
Q.cell(rr, 1, "訂閱營收占比（9M 2026）：MI／Energy／Indices")
for j, v in enumerate((3076 / 3723, 1708 / 1992, 258 / 1606), 2): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 8, "比例"); Q.cell(rr, 9, ER3 + " Exhibit 6（訂閱 3,076／1,708／258 ÷ 分部營收；Derived）"); Q.cell(rr, 7, DE)
rr += 1


def QH(key, y):
    return f"Q!${QC[y]}${QR[key]}"


# ---------------------------------------------------------------- Seg 頁（命題模組＋營收分部）
S = SH["Seg"]
S["A1"] = "命題模組（專有資料與基準；原型 S 為底）：Market Intelligence 與 Energy 營收＝客戶（使用量）指數 × 每客戶年費；AI 淨效果＝AI 產品與 AI 通路（含授權給模型商）帶來的營收增量 − 通用代理繞過終端與研究工具造成的客戶縮減（侵蝕）− 推論成本（Tokenomics 市場價）。Ratings 與 Indices 不受通用代理替代，單列成長，與命題分開。"
S["A2"] = "FY2026 為前三季實績加 Q4 假設，三情境相同；情境分化自 FY2027 起（替代率 rho、AI 占比增加點數 ds0、年費溢價 prem）。自建變數（待 unit_economics 擴充）：客戶指數、年費溢價 prem、AI 占 ACV 比例 s（MI、Energy 各自）、暴露係數 e、每 US$1k AI 營收 token 量 tok_k。FY2024 的 Energy／MI 為舊口徑（重編前），只作展示。"
SEGLAB = ["ds", "s_mi", "s_en", "rat", "idx", "cf_en", "up_en", "en", "cf_mi", "up_mi", "mi", "ai2", "elim", "rev", "ai_rev", "inf", "inf_full", "extra", "incr", "eros", "net", "chk1"]
LABS = {"ds": "MI 的 AI 占比年增點數 ds（Energy 乘倍數 adopt_en）", "s_mi": "Market Intelligence：AI 產品占 ACV 比例 s（期末）", "s_en": "Energy：AI 產品占 ACV 比例 s（期末）",
        "rat": "Ratings（不受通用代理替代；單列成長）", "idx": "Indices（不受通用代理替代；單列成長）",
        "cf_en": "Energy：無 AI 對照路徑（無加價、無替代）", "up_en": "Energy：有加價、無替代", "en": "Energy",
        "cf_mi": "Market Intelligence：無 AI 對照路徑（無加價、無替代）", "up_mi": "Market Intelligence：有加價、無替代", "mi": "Market Intelligence",
        "ai2": "AI 暴露兩分部合計（Energy＋MI）", "elim": "分部間沖銷", "rev": "合併營收（持續經營）",
        "ai_rev": "AI 產品營收（Σ s × 訂閱占比 × 分部營收）", "inf": "AI 淨效果之三：推論成本（全額；Tokenomics 市場價）",
        "inf_full": "對照：以模型商全成本計的推論成本（IF_FullCostDefault_Sol，只作成本下限，不進模型）", "extra": "推論成本中超出 TTM 利潤率已內含的部分（進 PL）",
        "incr": "AI 淨效果之二：AI 加價與授權營收增量（有加價無替代 − 對照）", "eros": "AI 淨效果之一：替代侵蝕（有加價無替代 − 有替代）", "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）",
        "chk1": "檢查：四分部＋沖銷 − 合併營收"}
SR = {}
SCNAME = {"A": "樂觀：替代低、AI 採用快且溢價高", "B": "基準", "C": "保守：替代高、採用慢且溢價低"}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{SCNAME[s]}）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P_ = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            S[R("rat")] = f"={QH('rat', y)}"; S[R("idx")] = f"={QH('idx', y)}"
            if y == "FY2025":
                S[R("en")] = f"={QH('en', y)}"; S[R("mi")] = f"={QH('mi', y)}"
            else:
                S[R("en")] = f"={QH('ci_old', y)}"; S[R("mi")] = f"={QH('mi_old', y)}"
            S[R("elim")] = f"={QH('elim', y)}"
            S[R("ai2")] = f"={R('en')}+{R('mi')}"; S[R("rev")] = f"={R('rat')}+{R('idx')}+{R('ai2')}+{R('elim')}"
            S[R("chk1")] = f"={R('rev')}-{QH('rev_cont', y)}"
            continue
        n = YEARS.index(y) - YEARS.index("FY2026")
        if y == "FY2026":
            for k in SEGK:
                S[R(k)] = f"={I('r9_'+k)}+{I('q4_'+k)}*(1+{I('gq4_'+k)})"
            for k in ("en", "mi"):
                S[R("cf_" + k)] = f"={R(k)}"; S[R("up_" + k)] = f"={R(k)}"
                S[R("s_" + k)] = f"={I('s_end26_'+k)}"
            S[R("elim")] = f"={I('e9_elim')}+{I('q4_elim')}"
            S[R("ds")] = None
        else:
            S[R("ds")] = f"=MAX(0,MIN({I('ds0_'+s)}*{I('dec')}^{n-1},{I('s_max')}-{P_('s_mi')}))"
            S[R("rat")] = f"={P_('rat')}*(1+{I('g_rat')})"
            S[R("idx")] = f"={P_('idx')}*(1+{I('g_idx')}" + (f"+{I('g_idx27')}" if y == "FY2027" else "") + ")"
            for k, ad in (("en", I("adopt_en")), ("mi", "1")):
                S[R("s_" + k)] = f"=MIN({I('s_max')},{P_('s_'+k)}+{ad}*{R('ds')})"
                S[R("cf_" + k)] = f"={P_('cf_'+k)}*(1+{I('gs_'+k)})*(1+{I('pu_'+k)})"
                S[R("up_" + k)] = f"={P_('up_'+k)}*(1+{I('gs_'+k)})*(1+{I('pu_'+k)}+{I('prem_'+s)}*{ad}*{R('ds')})"
                S[R(k)] = f"={P_(k)}*(1+{I('gs_'+k)}-{I('rho_'+s)}*{I('e_'+k)})*(1+{I('pu_'+k)}+{I('prem_'+s)}*{ad}*{R('ds')})"
            S[R("elim")] = f"=-{I('elim_pct')}*({R('rat')}+{R('idx')}+{R('en')}+{R('mi')})"
        S[R("ai2")] = f"={R('en')}+{R('mi')}"
        S[R("rev")] = f"={R('rat')}+{R('idx')}+{R('ai2')}+{R('elim')}"
        S[R("ai_rev")] = "=" + "+".join(f"{R('s_'+k)}*{I('rec_'+k)}*{R(k)}" for k in ("mi", "en"))
        S[R("inf")] = f"={R('ai_rev')}*{I('tok_k')}*{I('ptok')}*(1+{I('px_dec')})^{n}/1000"
        S[R("inf_full")] = f"={R('ai_rev')}*{I('tok_k')}*{TKI['IF_FullCostDefault_Sol']['values']['VR200 NVL72']['基準']}/1000"
        S[R("extra")] = f"={R('inf')}-(" + "+".join(f"{I('s_ttm_'+k)}*{I('rec_'+k)}*{R(k)}" for k in ("mi", "en")) + f")*{I('tok_k')}*{I('ptok')}/1000"
        S[R("incr")] = f"=({R('up_en')}+{R('up_mi')})-({R('cf_en')}+{R('cf_mi')})"
        S[R("eros")] = f"=({R('up_en')}+{R('up_mi')})-{R('ai2')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("chk1")] = f"={R('rat')}+{R('idx')}+{R('en')}+{R('mi')}+{R('elim')}-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：Tokenomics 價格兩欄：(1) 向模型商購買的市場價（In 頁 ptok，IF_Price*_Sol 依 workload 混合；低端 Luna 層級、高端 Sol 輸出佔比高）進模型；(2) 全成本（IF_FullCostDefault_Sol，VR200 基準）只列為「模型商自己做這件事的成本下限」對照。公司未揭露 token 量與推論成本（未找到），tok_k 為承重 Assumed。").font = BOLD

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表（US GAAP，持續經營，US$M）：官方報告分部為 Ratings、Indices（S&P Dow Jones Indices，CME 集團持有 27%）、Energy（原 Commodity Insights）、Market Intelligence；Mobility 已於 2026-07-01 分拆。"
P["A2"] = "公司按性質列示費用、不報毛利：本頁「營業成本」＝營收減調整後營業利益（含折舊）；「毛利」＝調整後營業利益層級（FY2024–FY2026 另含處分利得）；「營業費用」＝收購相關攤銷＋其他調整項（GAAP 營業利益＝調整後營業利益 − 收購攤銷 − 其他調整項 ＋ 處分利得）。FY2024A–FY2025A 取自 Q 頁；FY2026E 為前三季實績加 Q4 假設；FY2027E–FY2032E 為情境預測。"
PLB = ["rev", "aopx", "inf", "cc", "aop", "cogs", "gp", "opg", "opex", "acq", "adjo", "ebit", "dep", "da", "capex", "nopat", "dwc", "fcff", "sbc", "fcf_u", "oth", "fcf_cf", "fcfl", "ebt", "taxx", "nci_ni", "ni", "shs", "eps"]
PLL = {"rev": "營收", "aopx": "分部調整後營業利益合計（TTM 利潤率；含已內含推論成本）", "inf": "推論成本中超出 TTM 已含的部分", "cc": "公司未分配費用（調整後）", "aop": "調整後營業利益（公司定義；FY2025 含權益法收益）",
       "cogs": "營業成本與費用（營收減調整後營業利益）", "gp": "毛利（調整後營業利益層級＋處分利得）", "opg": "處分利得（一次性；不進 NOPAT）", "opex": "營業費用（收購攤銷＋其他調整項）",
       "acq": "收購相關無形資產攤銷", "adjo": "其他調整項（重組、併購處分相關等；現金性質）", "ebit": "營業利益（GAAP）", "dep": "折舊", "da": "折舊與攤銷合計（FCFF 加回）", "capex": "資本支出",
       "nopat": "NOPAT（（營業利益−處分利得）− MAX(0,同)×稅率；股票薪酬不加回）", "dwc": "營運資金增加（負值＝流入）", "fcff": "無槓桿自由現金流 FCFF（合併，含非控制權益的部分）", "sbc": "股票薪酬（DCF 加回對照用）",
       "fcf_u": "無槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬）", "fcf_cf": "有槓桿公司口徑自由現金流（FCFF＋股票薪酬＋稅後業外淨額；僅供對照）", "fcfl": "收支關卡用自由現金流（FCFF＋稅後業外淨額−股利）",
       "oth": "業外淨額（淨利息＋其他收益）", "ebt": "稅前利益", "taxx": "所得稅", "nci_ni": "非控制權益淨利", "ni": "歸屬 S&P Global 的持續經營淨利", "shs": "稀釋股數（M）", "eps": "EPS（持續經營稀釋，美元）"}
PR = {}
BASE0 = 70
for si, s in enumerate("ABC"):
    r0 = BASE0 + si * (len(PLB) + 4)
    P.cell(r0, 1, f"情境 {s} 損益與現金流").font = BOLD
    for y, c in YC.items():
        P[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); P[f"{c}{r0+1}"].font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(PLB)}
    PR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        P.cell(rw, 1, f"情境 {s}｜{PLL[k]}")
    sr = SR[s]
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        if y in HIST:
            if y == "FY2025":
                P[R("aopx")] = "=" + "+".join(QH("a_" + k, y) for k in SEGK) + "+" + QH("a_eq", y); P[R("inf")] = 0; P[R("cc")] = f"=-{QH('a_cc', y)}"
                P[R("aop")] = f"={R('aopx')}-{R('cc')}-{R('inf')}"
                P[R("cogs")] = f"={R('rev')}-{R('aop')}"
                P[R("acq")] = f"={QH('amort', y)}+41"
                P[R("adjo")] = f"={R('aop')}-{R('acq')}+{R('opg')}-{R('ebit')}"
            else:
                for k in ("aopx", "inf", "cc", "aop", "cogs", "acq", "adjo"):
                    P[R(k)] = "未找到"
            P[R("opg")] = f"={QH('gain', y)}"; P[R("ebit")] = f"={QH('ebit', y)}"
            P[R("gp")] = f"={R('aop')}+{R('opg')}" if y == "FY2025" else "未找到"
            P[R("opex")] = f"={R('gp')}-{R('ebit')}" if y == "FY2025" else "未找到"
            P[R("dep")] = f"={QH('dep', y)}"; P[R("da")] = f"={QH('dep', y)}+{QH('amort', y)}"
            P[R("capex")] = "未找到"; P[R("sbc")] = "未找到"
            P[R("oth")] = f"=-{QH('int', y)}+{QH('othinc', y)}"
            P[R("ebt")] = f"={QH('pbt', y)}"; P[R("taxx")] = f"={QH('taxh', y)}"; P[R("nci_ni")] = f"={QH('ncih', y)}"; P[R("ni")] = f"={QH('ni_a', y)}"
            P[R("shs")] = f"={QH('sh_c', y)}"; P[R("eps")] = f"={R('ni')}/{R('shs')}"
            continue
        n = YEARS.index(y) - YEARS.index("FY2026")
        if y == "FY2026":
            P[R("aopx")] = "=" + "+".join(f"{I('a9_'+k)}+(Seg!{c}{sr[k]}-{I('r9_'+k)})*{I('mq4_'+k)}" for k in SEGK)
            P[R("inf")] = 0
            P[R("cc")] = f"={I('cc9')}+{I('cc_q4')}"
            P[R("opg")] = f"={I('opg26')}"
            P[R("acq")] = f"={I('acq9')}+{I('acq_q4')}"
            P[R("adjo")] = f"={I('adj9')}+{I('adj_q4')}"
            P[R("dep")] = f"={I('dep9')}+{I('dep_pct')}*({R('rev')}-(" + "+".join(I("r9_" + k) for k in SEGK) + f"+{I('e9_elim')}))"
            P[R("oth")] = f"={I('oth26')}"
        else:
            P[R("aopx")] = "=" + "+".join(f"Seg!{c}{sr[k]}*{I('m_'+k)}" for k in SEGK)
            P[R("inf")] = f"=Seg!{c}{sr['extra']}"
            P[R("cc")] = f"={I('cc_pct')}*{R('rev')}"
            P[R("opg")] = 0
            P[R("acq")] = f"={Pv('acq')}*(1-{I('acq_dec')})"
            P[R("adjo")] = f"={I('adj_oth')}"
            P[R("dep")] = f"={I('dep_pct')}*{R('rev')}"
            P[R("oth")] = f"={I('oth_run')}"
        P[R("aop")] = f"={R('aopx')}-{R('cc')}-{R('inf')}"
        P[R("cogs")] = f"={R('rev')}-{R('aop')}"
        P[R("gp")] = f"={R('aop')}+{R('opg')}"
        P[R("opex")] = f"={R('acq')}+{R('adjo')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}"
        P[R("da")] = f"={R('dep')}+{R('acq')}"
        P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
        P[R("nopat")] = f"=({R('ebit')}-{R('opg')})-MAX(0,{R('ebit')}-{R('opg')})*{I('tax')}"
        P[R("dwc")] = f"=-{I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}"
        P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        P[R("fcf_u")] = f"={R('fcff')}+{R('sbc')}"
        P[R("fcf_cf")] = f"={R('fcf_u')}+{R('oth')}*(1-{I('tax')})"
        P[R("fcfl")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*({I('sh_out')}-{I('asr_add')})"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
        P[R("nci_ni")] = f"=({R('ebt')}-{R('taxx')})*{I('nci_pct')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}-{R('nci_ni')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni')}/{R('shs')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（US GAAP，持續經營；US$M，EPS 為美元；情境 B）：FY2024A–FY2025A 實績、FY2026E–FY2032E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else f"={c}{STR['營收']}/Q!B{QR['rev_cont']}-1"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f'=IF(ISNUMBER({c}{STR["毛利"]}),{c}{STR["毛利"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f'=IF(ISNUMBER({c}{STR["營業利益"]}),{c}{STR["營業利益"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f'=IF(ISNUMBER({c}{STR["稅後淨利"]}),{c}{STR["稅後淨利"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['EPS（GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f'=IF(AND(ISNUMBER({c}{STR["稅後淨利"]}),ISNUMBER({p}{STR["稅後淨利"]})),{c}{STR["稅後淨利"]}/{p}{STR["稅後淨利"]}-1,"未找到")' if y != "FY2024" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "稅後淨利為歸屬 S&P Global 的持續經營淨利（扣非控制權益，主要為 CME 集團持有 S&P DJI 27%）；FY2024–FY2025 為備考持續經營。FY2026E 營業利益含前三季處分利得 386；預測期不預測併購與處分損益。FY2024 的調整後營業利益未依新口徑重編（未找到）。")
P.cell(23, 1, "分部營收（情境 B；官方報告分部；FY2024 的 Energy／MI 為重編前舊口徑）").font = BOLD
SEGP = {"營收合計（持續經營）": "rev", "Ratings": "rat", "Indices": "idx", "Energy": "en", "Market Intelligence": "mi", "分部間沖銷": "elim"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = 24 + len(SEGP) + 2
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收")
P.cell(CK + 1, 1, "檢查：四分部＋沖銷 − 合併營收（三情境）")
P.cell(CK + 2, 1, "檢查：分部合計 − 公司揭露持續經營營收（FY2024–FY2025）")
P.cell(CK + 3, 1, "檢查：Q 頁單季與年度分部合計 − 合併")
for y, c in YC.items():
    P[f"{c}{CK}"] = f"=ABS({c}{SPR['Ratings']}+{c}{SPR['Indices']}+{c}{SPR['Energy']}+{c}{SPR['Market Intelligence']}+{c}{SPR['分部間沖銷']}-{c}{SPR['營收合計（持續經營）']})"
    P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s_]['chk1']})" for s_ in "ABC") + ")"
    P[f"{c}{CK+2}"] = f"=ABS({c}{SPR['營收合計（持續經營）']}-{QH('rev_cont', y)})" if y in HIST else 0
    P[f"{c}{CK+3}"] = 0
P[f"E{CK+3}"] = (f"=SUMPRODUCT(ABS(Q!B{QQ['chk']}:F{QQ['chk']}))+SUMPRODUCT(ABS(Q!B{QR['chk']}:D{QR['chk']}))+SUMPRODUCT(ABS(Q!B{QR['chk_c']}:D{QR['chk_c']}))+ABS(Q!D{QR['chk_n']})")
CHK_ROWS = (CK, CK + 3)

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格 v1.1.4）：明確期 FY2026E 剩餘期間（評價日至年底）～FY2032E（無延伸期）；永續價值 ＝ NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現；永續價值視為 FY2032 年底的價值。評價日＝股價基準日。三情境各算一次。FCFF 為合併口徑，非控制權益在股權橋扣除。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄，不讀敏感度欄）。"
DR = {}
EXP = YEARS[2:]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 9
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(["fcff", "frac", "t", "df", "pv"])}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in EXP:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(["fcff", "frac", "t", "df", "pv"], ["FCFF（US$M）", "計入比例（FY2026 只計評價日之後）", "折現時點（年）", "折現因子", "現值（US$M）"]):
        Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in EXP:
        c = YC[y]
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_b", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "cashr", "ndebt", "netcash", "nci_v", "sh", "shb", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "rv", "psm", "ps_eq", "psc12", "mult_note", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "peerh", "pe1", "pe2", "pe3", "pe4", "pe5", "pe6", "pe_med", "pe_n", "pe_own", "pe_ratio", "pe_reval", "sp7", "dh", "d_sbc", "d_lev", "d_mult", "d_tot", "uh", "u_dcf", "u_comp", "u_adj", "u_tot", "sp8", "sbh", "sb_pvx", "sb_tvpv", "sb_ev", "sb_eq", "sb_vps0", "sb_dcf12", "sb_tp", "sb_up", "sb_tpw",
         "sp9", "tvh", "tv_ebit", "tv_rank", "tv_ratio", "tv_flag", "sp10", "thh", "th_share", "th_share32", "th_mi_cf", "th_mi_eros", "th_net",
         "sp11", "amh", "am_dcf12", "am_tp", "am_tpw"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF，美元現金流與美國 10 年期 rf）與 Comparable（P／S 主腿：同業中位 P／S × rel_mult × 目標日 TTM 營收，再 ÷ 基本流通股數）加權。目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "口徑一致：PS 歷史相對值已內含本公司與同業的利潤率差，故主腿用 P／S，不套在盈餘型倍數（工作單 G6）。同業 P／S 取 " + PPF + "（價格日 " + PPD + "；逾期 " + str(PP["n_stale"]) + " 家）；P／S 一律股權口徑。同業家數 6，不做迴歸；LSEG 為半年報、英鎊；ICE 營收為資料商總營收口徑；同業會計準則見下表。相對倍數基準為歷史 PS 讀數 %.3f（量測值；PSG 剔除併購季後有效點不足）。" % CM)
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


vrow("px", "現價（US$）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
wr = lambda s: I("tp_w" + s)
vrow("dcf_tp", "DCF 目標價（情境加權；US$）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P／S 主腿；情境加權；US$）", f"={wr('A')}*C{VR['psc12']}+{wr('B')}*D{VR['psc12']}+{wr('C')}*E{VR['psc12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
vrow("val_rec", "估值評等（依上檔空間五級；未套收支關卡）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
vrow("gate", "收支關卡（FY2026–FY2030 FCFF − 稅後利息 − 股利 合計；US$M；情境 A／B／C）", None, *(f"=SUM(PL!E{PR[s_]['fcfl']}:I{PR[s_]['fcfl']})" for s_ in "ABC"))
vrow("gate_b", "入不敷出判定用（情境 B 收支合計；US$M）", f"=D{VR['gate']}")
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate_b"]}>=0,"通過（FY2026–FY2030 FCFF 扣稅後利息與股利合計為正）","不通過（資金缺口，不得買進）")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（美國 10 年期 rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差；利差取 2026-11 新發 10 年期票據對同日公債）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（US$M；現價×評價股數）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "債務（帳面；US$M）", f"={I('debt')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}+{I('wacc_adj')}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金與非控制權益（2026-09-30 資產負債表；滾到評價日；US$M）").font = BOLD
vrow("cashx", "現金、約當現金與受限制現金＋權益法投資（帳面）", f"={I('cash')}+{I('eq_inv')}")
vrow("cashr", "＋2026-10-01 至評價日的自由現金流（FY2026E 情境 B 的 FCFF＋稅後業外淨額 − 支付非控制權益，按天數比例）", f"=(PL!E{PR['B']['fcff']}+PL!E{PR['B']['oth']}*(1-{I('tax')})-{I('nci_dist')})*({I('px_date')}-DATE(2026,9,30))/365")
vrow("ndebt", "債務＋已宣告未付股利（Q4 股利 12-10 已付、9-30 現金仍含）＋非控制權益", f"={I('debt')}+{I('div_acc')}+{I('nci')}")
vrow("netcash", "淨現金（負值＝淨債務；已扣非控制權益）", f"=B{VR['cashx']}+B{VR['cashr']}-B{VR['ndebt']}")
vrow("nci_v", "其中：非控制權益（可贖回 5,348＋不可贖回 120；CME 持有 S&P DJI 27%）", f"={I('nci')}")
vrow("shb", "基本流通股數（M；Comparable 每股用，與同業及歷史 P／S 的市值口徑一致）＝期末流通股 − ASR 追加交付", f"={I('sh_out')}-{I('asr_add')}")
vrow("sh", "評價股數（M；DCF 每股用）＝期末流通股 − ASR 追加交付＋未歸屬股票獎勵（基準計一半）", f"={I('sh_out')}-{I('asr_add')}+{I('rsu')}")
vrow("dps", "期間股利（US$/股；持有期間；年化 0.97×4）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境；US$M，每股為 US$）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
TVT = lambda s_: f"DCF!K{DR[s_]['pv']+1}"
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!E{pvr}:K{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=IF({I('tv_alt')}=1,PL!K{PR[s]['fcff']}*(1+$B${VR['g']}),PL!K{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']}))/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s)}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f'=IF({col}{VR["ev"]}>0,{col}{VR["tvpv"]}/{col}{VR["ev"]},"N/M")'
    V[f"{col}{VR['rv']}"] = f"=((DATE(2026,12,31)-{I('px_date')})/365)*PL!E{PR[s]['rev']}+(1-(DATE(2026,12,31)-{I('px_date')})/365)*PL!F{PR[s]['rev']}"
    V[f"{col}{VR['psm']}"] = f"={I('ps_peer')}*{I('cm_adj')}"
    V[f"{col}{VR['ps_eq']}"] = f"={col}{VR['rv']}*{col}{VR['psm']}"
    V[f"{col}{VR['psc12']}"] = f"={col}{VR['ps_eq']}/$B${VR['shb']}"   # v0.2：市值型 P/S 已是母公司股東市值，不再扣 CME 的非控制權益；除以基本股數
vrow("pvx", "明確期 FCFF 現值（US$M）"); vrow("tvpv", "永續價值現值（US$M）"); vrow("ev", "企業價值 EV（US$M）"); vrow("eq", "股權價值（EV＋淨現金；已扣非控制權益；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（目標日 TTM 營收 × 同業中位 P／S × rel_mult）").font = BOLD
vrow("rv", "目標日 TTM 營收（FY2026E 剩餘天數與 FY2027E 按日數加權；US$M）")
vrow("psm", "套用倍數（同業中位 P／S，價格日 " + PPD + "，逾期 " + str(PP["n_stale"]) + " 家；分母期間 TTM；×rel_mult）")
vrow("ps_eq", "P／S 股權價值（目標日；US$M；不加淨現金、不扣非控制權益）"); vrow("psc12", "Comparable 情境目標價（P／S 主腿；US$；股權價值÷基本流通股數）")
vrow("mult_note", "註：本公司無盈餘型倍數對照列（同業 EV／FCF、P／FCF 未蒐集；列為未查項目，見 README），Comparable 只有 P／S 主腿。")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
V[f"C{VR['wa']}"] = f"={wr('A')}"; V[f"D{VR['wa']}"] = f"={wr('B')}"; V[f"E{VR['wa']}"] = f"={wr('C')}"; V.cell(VR["wa"], 1, "情境權重 A／B／C")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['psc12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["peerh"], 1, "同業 P／S（StockAnalysis；市值÷TTM 營收；家數 6，少於 8 不做迴歸）").font = BOLD
for j, h in enumerate(["P／S（TTM 分母）", "市值（百萬，幣別見備註）", "TTM 營收（百萬）", "收盤價日", "會計準則", "租賃處理與備註", "逾期（相對現價日超過 2 個交易日）"], 2):
    V.cell(VR["peerh"], j, h).font = BOLD
PSROWS = {r_["代號"]: r_ for r_ in PPCSV}
PEERS = [("Moody's（MCO）", "MCO", "US GAAP", "評等雙寡占的另一家＋Moody's Analytics；營業租賃不計入債務"),
         ("MSCI（MSCI）", "MSCI", "US GAAP", "指數與分析；營業租賃不計入債務"),
         ("Intercontinental Exchange（ICE）", "ICE", "US GAAP", "交易所、固定收益資料與指數；營收為資料商總營收口徑（未扣交易相關費用）"),
         ("London Stock Exchange Group（LSEG；GBP）", "LSEG", "IFRS", "Data & Analytics（Workspace）與 FTSE Russell；半年報；市值與營收為英鎊；IFRS 16 租賃不影響股權口徑 P／S"),
         ("FactSet（FDS）", "FDS", "US GAAP", "金融資料終端（與 Capital IQ 直接競爭）；會計年度 8 月"),
         ("Verisk（VRSK）", "VRSK", "US GAAP", "專有資料與分析（保險）；營業租賃不計入債務")]
for i, (nm, tk, acc, ls) in enumerate(PEERS):
    r_ = VR[f"pe{i+1}"]; d_ = PSROWS[tk]
    V.cell(r_, 1, nm)
    V.cell(r_, 3, float(d_["市值（百萬，幣別同左）"])).font = BLUE; V.cell(r_, 4, float(d_["最新 TTM 營收（百萬）"])).font = BLUE
    V.cell(r_, 2, f"=C{r_}/D{r_}")
    V.cell(r_, 5, datetime.date.fromisoformat(d_["價格日"])).number_format = "yyyy-mm-dd"; V.cell(r_, 5).font = BLUE
    V.cell(r_, 6, acc); V.cell(r_, 7, ls)
    V.cell(r_, 8, f'=IF(NETWORKDAYS(E{r_},{I("px_date")})-1>2,"逾期","")')
vrow("pe_med", "同業中位數 P／S（TTM）", f"=MEDIAN(B{VR['pe1']}:B{VR['pe6']})")
vrow("pe_n", "家數", f"=COUNT(B{VR['pe1']}:B{VR['pe6']})"); V[f"B{VR['pe_n']}"].number_format = "0"
r_ = VR["pe_own"]; V.cell(r_, 1, "S&P Global 自身（%s）P／S（市值＝現價×評價股數；TTM 營收取持續經營口徑 14,546，見 Q 頁；資料商統計頁 TTM 16.29B 含已分拆的 Mobility，不採）" % PXS)
V.cell(r_, 3, f"={I('px')}*B{VR['shb']}"); V.cell(r_, 4, f"=Q!B{QQ['ttm']}"); V.cell(r_, 2, f"=C{r_}/D{r_}")
V.cell(r_, 5, PXD).number_format = "yyyy-mm-dd"; V.cell(r_, 6, "US GAAP"); V.cell(r_, 7, "營業租賃不計入債務")
vrow("pe_ratio", "本公司現行 P／S ÷ 同業中位數", f"=B{VR['pe_own']}/B{VR['pe_med']}")
vrow("pe_reval", "調整後 Comparable 需要的相對重估（rel_mult ÷ 本公司現行相對值 − 1；僅供對照）", f"={I('cm_adj')}/B{VR['pe_ratio']}-1")
V.cell(VR["dh"], 1, "DCF 與 Comparable 的落差分解（情境 B；US$／股；公式）").font = BOLD
vrow("d_sbc", "股票薪酬：DCF 把股票薪酬當費用、不加回（DCF 加回讀數 − DCF）", f"=D{VR['sb_dcf12']}-D{VR['dcf12']}")
vrow("d_lev", "槓桿與淨債務：DCF 以 EV＋淨現金（負）取股權，P／S 主腿為股權口徑不另扣（−淨現金（已扣非控制權益）÷股數×(1+ke)）", f"=-B{VR['netcash']}/B{VR['sh']}*(1+B{VR['ke']})")
vrow("d_mult", "倍數與口徑殘差（P／S 主腿相對 DCF；含利潤率差、rel_mult、成長與時點、折現）", f"=D{VR['psc12']}-D{VR['dcf12']}-B{VR['d_sbc']}-B{VR['d_lev']}")
vrow("d_tot", "落差合計（Comparable 目標價 − DCF 目標價；情境 B）", f"=D{VR['psc12']}-D{VR['dcf12']}")
V.cell(VR["sbh"], 1, "DCF（股票薪酬加回）讀數：只作對照，不進加權目標價（工作單 G5 第 3 條）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbh']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]
    V[f"{col}{VR['sb_pvx']}"] = f"={col}{VR['pvx']}+SUMPRODUCT(PL!E{PR[s_]['sbc']}:K{PR[s_]['sbc']},DCF!E{DR[s_]['frac']}:K{DR[s_]['frac']},DCF!E{DR[s_]['df']}:K{DR[s_]['df']})"
    V[f"{col}{VR['sb_tvpv']}"] = f"=IF({I('tv_alt')}=1,(PL!K{PR[s_]['fcff']}+PL!K{PR[s_]['sbc']})*(1+$B${VR['g']}),(PL!K{PR[s_]['nopat']}+PL!K{PR[s_]['sbc']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']}))/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s_)}"
    V[f"{col}{VR['sb_ev']}"] = f"={col}{VR['sb_pvx']}+{col}{VR['sb_tvpv']}"
    V[f"{col}{VR['sb_eq']}"] = f"={col}{VR['sb_ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['sb_vps0']}"] = f"={col}{VR['sb_eq']}/$B${VR['sh']}"
    V[f"{col}{VR['sb_dcf12']}"] = f"={col}{VR['sb_vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
V.cell(VR["sb_pvx"], 1, "加回後明確期現值（FCFF＋股票薪酬；US$M）"); V.cell(VR["sb_tvpv"], 1, "加回後永續價值現值（(NOPAT＋股票薪酬)×(1−g÷RONIC)；US$M）")
V.cell(VR["sb_ev"], 1, "加回後企業價值（US$M）"); V.cell(VR["sb_eq"], 1, "加回後股權價值（US$M）"); V.cell(VR["sb_vps0"], 1, "加回後每股價值（評價日；US$；股數未計股票薪酬稀釋）")
V.cell(VR["sb_dcf12"], 1, "加回後 DCF 情境目標價（12 個月後；US$）")
vrow("sb_tp", "DCF（股票薪酬加回）目標價（情境加權；US$；不進加權目標價）", f"={wr('A')}*C{VR['sb_dcf12']}+{wr('B')}*D{VR['sb_dcf12']}+{wr('C')}*E{VR['sb_dcf12']}")
vrow("sb_up", "DCF（股票薪酬加回）目標價相對現價", f"=B{VR['sb_tp']}/B{VR['px']}-1")
vrow("sb_tpw", "對照：以加回版 DCF 取代 DCF 的加權目標價（US$；僅對照）", f"={I('w_dcf')}*B{VR['sb_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
V.cell(VR["uh"], 1, "上檔空間三段歸因（原則第 47 條；加權上檔空間＝三項合計）").font = BOLD
vrow("u_dcf", "DCF 貢獻（DCF 目標價權重 ×（DCF 目標價 ÷ 現價 − 1））", f"={I('w_dcf')}*(B{VR['dcf_tp']}/B{VR['px']}-1)")
vrow("u_comp", "未調整 Comparable 貢獻（rel_mult＝1 的 Comparable）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}/{I('cm_adj')}/B{VR['px']}-1)")
vrow("u_adj", "相對倍數調整貢獻（rel_mult − 1 的部分；基準為歷史相對倍數）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}-B{VR['comp_tp']}/{I('cm_adj')})/B{VR['px']}")
vrow("u_tot", "加權上檔空間（檢查：等於上列三項合計）", f"=B{VR['u_dcf']}+B{VR['u_comp']}+B{VR['u_adj']}")
V.cell(VR["tvh"], 1, "終值自洽檢查（DCF 規格 v1.1；只標示，不擋建置）").font = BOLD
vrow("tv_ebit", "終端年（FY2032）營業利益是否為正（情境 A／B／C）", None, *(f'=IF(PL!K{PR[s_]["ebit"]}>0,"是","否")' for s_ in "ABC"))
vrow("tv_rank", "三情境企業價值排序與情境好壞一致（A≥B≥C）", f'=IF(AND(C{VR["ev"]}>=D{VR["ev"]},D{VR["ev"]}>=E{VR["ev"]}),"一致","不一致")')
vrow("tv_ratio", "終端年（FY2032）FCFF÷NOPAT（情境 A／B／C；B 欄＝永續價值公式隱含的 1−g÷RONIC；本模型無延伸期，兩者可不連續）", f"=1-B{VR['g']}/B{VR['ronic']}", *(f"=PL!K{PR[s_]['fcff']}/PL!K{PR[s_]['nopat']}" for s_ in "ABC"))
vrow("tv_flag", "終值假設是否自洽", f'=IF(AND(C{VR["tv_ebit"]}="是",D{VR["tv_ebit"]}="是",E{VR["tv_ebit"]}="是",B{VR["tv_rank"]}="一致"),"終值假設自洽（三情境終端年營業利益為正、企業價值排序與情境好壞一致）","終值假設不自洽：該情境 DCF 不作估值依據")')
V.cell(VR["thh"], 1, "命題核心問題（讀數；情境 A／B／C）").font = BOLD
SEGA_SUM = lambda col, s_: "+".join(f"Seg!{col}{SR[s_][k]}*{I('m_'+k)}" for k in SEGK)
vrow("th_share", "Ratings＋Indices 占分部調整後營業利益：TTM 實績（B 欄）", f"=Q!B{QQ['share']}")
vrow("th_share32", "Ratings＋Indices 占分部調整後營業利益：FY2032E（情境 A／B／C；TTM 利潤率）", None, *(f"=(Seg!K{SR[s_]['rat']}*{I('m_rat')}+Seg!K{SR[s_]['idx']}*{I('m_idx')})/({SEGA_SUM('K', s_)})" for s_ in "ABC"))
vrow("th_mi_cf", "Market Intelligence FY2032E 營收相對無 AI 對照路徑（有替代 ÷ 對照 − 1；情境 A／B／C）", None, *(f"=Seg!K{SR[s_]['mi']}/Seg!K{SR[s_]['cf_mi']}-1" for s_ in "ABC"))
vrow("th_mi_eros", "Market Intelligence＋Energy FY2032E 替代侵蝕占當年合併營收（情境 A／B／C）", None, *(f"=Seg!K{SR[s_]['eros']}/Seg!K{SR[s_]['rev']}" for s_ in "ABC"))
vrow("th_net", "AI 淨效果 FY2032E（US$M；增量 − 侵蝕 − 推論成本；情境 A／B／C）", None, *(f"=Seg!K{SR[s_]['net']}" for s_ in "ABC"))
V.cell(VR["amh"], 1, "待判斷對照：終值 NOPAT 加回稅後收購攤銷（收購攤銷為非現金）；RONIC 改口徑見 Sens 的 ronic_sp 案；只作對照，不進加權目標價與評等").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['amh']}"] = lab
def _am_tv(s_, ronic):
    return (f"IF({I('tv_alt')}=1,D_TV,(PL!K{PR[s_]['nopat']}+PL!K{PR[s_]['acq']}*(1-{I('tax')}))*(1+$B${VR['g']})*(1-$B${VR['g']}/({ronic}))/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s_)})")
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]
    for k_, ron in (("am_dcf12", f"$B${VR['ronic']}"),):
        tv_ = _am_tv(s_, ron).replace("D_TV", f"{col}{VR['tvpv']}")
        V[f"{col}{VR[k_]}"] = f"=({col}{VR['pvx']}+{tv_}+$B${VR['netcash']})/$B${VR['sh']}*(1+$B${VR['ke']})-$B${VR['dps']}"
V.cell(VR["am_dcf12"], 1, "終值 NOPAT 加回稅後收購攤銷（RONIC＝基準）的 DCF 情境目標價（12 個月後；US$）")
vrow("am_tp", "對照：加回收購攤銷的 DCF 目標價（情境加權；US$）", f"={wr('A')}*C{VR['am_dcf12']}+{wr('B')}*D{VR['am_dcf12']}+{wr('C')}*E{VR['am_dcf12']}")
vrow("am_tpw", "對照：加回收購攤銷時的加權目標價（US$；上檔空間見右）", f"={I('w_dcf')}*B{VR['am_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['am_tpw']}/B{VR['px']}-1")
for s in "ABC":
    d = DR[s]
    for y in EXP:
        c = YC[y]; i = YEARS.index(y) - 2
        if y == "FY2026":
            Dp[f"{c}{d['frac']}"] = f"=(DATE(2026,12,31)-{I('px_date')})/365"
            Dp[f"{c}{d['t']}"] = f"={c}{d['frac']}/2"
        else:
            Dp[f"{c}{d['frac']}"] = 1
            Dp[f"{c}{d['t']}"] = f"=$E{d['frac']}+{i-1}+0.5"
        Dp[f"{c}{d['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{d['t']}"
        Dp[f"{c}{d['pv']}"] = f"={c}{d['fcff']}*{c}{d['frac']}*{c}{d['df']}"
    Dp.cell(d["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；實際日數：FY2032 年底−評價日，÷365；＝最後預測年度年底）"); Dp[f"K{d['pv']+1}"] = f"=(DATE(2032,12,31)-{I('px_date')})/365"
    Dp.cell(d["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊攤銷−資本支出−營運資金增加）−FCFF（應為 0）")
    for y in EXP:
        c = YC[y]
        Dp[f"{c}{d['pv']+2}"] = f"={c}{d['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']})"
Dp.cell(33, 1, "終值自洽檢查（v1.1）：見 Val 頁「終值自洽檢查」各列；DCF 各情境終端年營業利益、FCFF÷NOPAT 與企業價值排序在該處。").font = BOLD

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC ±1 點案例）。金額 US$M。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率（現價成立所需的讀數，實際上不可能達到）"),
           ("ev0", "情境 B 企業價值（US$M）"), ("ev_imp", "現價隱含的企業價值（US$M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("mult_imp", "現價隱含的 P／S（現價市值÷目標日 TTM 營收，情境 B）"), ("mult_peer", "同業中位數 P／S（TTM）"), ("ps", "分部加總：不適用（Comparable 以全公司 P／S；分部間倍數差未建模）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in EXP)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=Val!B{VR['emkt']}/Val!D{VR['rv']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['pe_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（指引與共識為 Interested-party，只作參照、不作基準；找不到者寫「未找到」）。口徑不同者不判定差異。"
RCR = {}
G_LO, G_HI = round(13589 * 1.074), round(13589 * 1.084)
rec_rows = [
 ("h1", "1. 合併層：FY2026（情境 B；公司 2026-10-27 更新指引，持續經營）", None),
 ("rev26", "營收（US$M）；公司指引：營收成長 7.4%–8.4%（以 FY2025 持續經營 13,589 計）", ("=PL!E%d" % STR["營收"], G_LO, G_HI, "未找到", "指引為 Interested-party；模型 FY2026 為前三季實績＋Q4 分部假設，不向指引收斂")),
 ("aopm26", "調整後營業利益率：指引較 FY2025 擴大 75–100bp（FY2025 重編 6,975÷13,589＝51.3%）", ("=PL!E%d/PL!E%d" % (PR["B"]["aop"], PR["B"]["rev"]), 6975 / 13589 + 0.0075, 6975 / 13589 + 0.0100, "未找到", "FY2025 含 OSTTRA 權益法收益 69（指引另列不含 OSTTRA 擴大 125–150bp）")),
 ("cc26", "公司未分配費用（調整後；US$M）：指引 160–170", ("=PL!E%d" % PR["B"]["cc"], 160, 170, "未找到", "模型為前三季實績 113＋Q4 假設 50")),
 ("acq26", "收購相關攤銷（US$M）：指引約 800", ("=PL!E%d" % PR["B"]["acq"], 800, 800, "未找到", "")),
 ("int26", "業外淨額（US$M）：GAAP 淨利息指引 380–390（另有其他收益）", ("=PL!E%d" % PR["B"]["oth"], -390, -380, "未找到", "模型含 9M 其他收益 +10")),
 ("capex26", "資本支出（US$M）：指引 155–165", ("=PL!E%d" % PR["B"]["capex"], 155, 165, "未找到", "模型以比例 capex_pct × 營收")),
 ("eps26", "GAAP 稀釋 EPS（持續經營）：指引 16.25–16.50", ("=PL!E%d" % PR["B"]["eps"], 16.25, 16.50, "未找到", "模型 FY2026 股數為加權稀釋假設 sh26；稅率 22.5%")),
 ("h2", "2. 共識（口徑不同，不判定）", None),
 ("c1", "調整後 EPS 指引 2026：17.70–17.95（Q3 新聞稿 Exhibit 8；非 GAAP）", ("—", 17.70, 17.95, None, "本模型為 GAAP EPS，不與調整後口徑直接比較")),
 ("c2", "賣方平均目標價：533.14（24 位分析師，共識評等 Strong Buy；StockAnalysis 統計頁，2026-12-11 價格日）", ("=Val!B%d" % VR["tp"], None, None, 533.14, "Interested-party；FY2027 營收與 EPS 共識未取得（頁面只列 3 年成長預估：營收 3.08%、EPS 8.31%，口徑可能含 Mobility，不採）")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r
    Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "指引低", "指引高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None: Rc.cell(r, j, v)
    r += 1
Rc.cell(r + 1, 1, "3. 同業日期與口徑").font = BOLD
Rc.cell(r + 2, 1, "同業 P／S 價格日 " + PPD + "（收盤價讀 data/px/" + PXF + PP_XTRA + "；股數與 TTM 營收見 peer_ps.d/" + PPDATE + "/spgi.csv；逾期 " + str(PP["n_stale"]) + " 家）；家數 6，少於 8 不做迴歸；LSEG 只有半年資料；SPGI 歷史 P/S 以含 Mobility 營收計；未取得 NTM 口徑倍數，以 TTM 代理。收盤檔沒有 CME、Nasdaq、Morningstar，未列入。")
Rc.cell(r + 3, 1, "4. 最新已公布季為 Q3 2026（截至 2026-09-30，2026-10-27 公布）；Q4／FY2026 預計 2027-02 公布。")
Rc.cell(r + 4, 1, "5. 分部重編：2026-07-06 起 451 Research 與 Maritime & Trade 由 MI 移到 Energy、費用分攤改依用量；新口徑只有 FY2025 與各季，FY2024 的 Energy／MI 為舊口徑。Mobility 2026-07-01 分拆，所有期間改列終止營業。")
Rc.cell(r + 5, 1, "6. 未找到清單：見 README「未找到／未查」與 research_spgi.md；另 AI 產品營收或占 ACV 比例的書面揭露、token 量與推論成本、MI 席位或使用者數、Capital IQ 營收（分析師引用約占營收 6%，非公司揭露）、FY2024 新口徑分部、持續經營口徑的 FY2025 資本支出與股票薪酬、FY2027 共識皆未找到。")
Rc.cell(r + 7, 1, "7. 其他對照與註記").font = BOLD
Rc.cell(r + 8, 1, "Capital IQ 策略檢討（2026-10-27 宣布）：檢討範圍為 Kensho Data & Platforms 的大部分（Capital IQ 與相關資料業務），保留 RatingsDirect、RatingsXpress 與 Enterprise Solutions；沒有時間表、可能沒有交易；公司指引假設 MI 全年完整貢獻。本模型不預測處分，MI 以現行範圍建模。")
Rc.cell(r + 9, 1, "AI 揭露（2026-10-27 法說，Interested-party）：AI 產品對 MI 成長貢獻約 0.5 個百分點；AI 客戶 ACV 成長為非 AI 客戶 1.8 倍（Energy 約 3 倍）；API 呼叫量季增近 50%、年增逾 40 倍；Q3 推出 Ratings、Energy 與 Visible Alpha 資料的 MCP 連接；未揭露授權對象與金額。")
Rc.cell(r + 10, 1, "債務成本對照：2026-11-16 定價的 2031／2034／2036 年票據殖利率 5.635%／5.814%／6.001%（Verified）；模型 kd＝rf＋0.88%（本版 " + format((0.0498 + 0.0088) * 100, ".2f") + "%）。")
Rc.cell(r + 6, 1, "評價日（" + PXS + "）與資產負債表日（2026-09-30）之間 %d 天的自由現金流 v0.2 起已滾進淨現金（扣利息與支付非控制權益）；同期 Q4 買回（公司預期全年逾 70 億美元）與 11 月新發債未入基準，方向見 Sens 的買回組合案。" % (PXD - datetime.date(2026, 9, 30)).days)
RCR["dom_h"] = r + 12
Rc.cell(r + 12, 1, "8. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): Rc.cell(r + 13, j, h).font = BOLD
kq = json.load(open(KREQ, encoding="utf-8")) if KREQ else None
for i_, row_ in enumerate(kq["rows"] if kq else []):
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): Rc.cell(r + 14 + i_, j, v)
    Rc.cell(r + 14 + i_, 1, row_["label"])
nk = len(kq["rows"]) if kq else 0
if kq: Rc.cell(r + 14 + nk, 1, "反解結果對應輸入指紋 " + str(kq["fingerprint"]) + "；" + ("與本檔一致" if kq["fingerprint"] == fp0 else "與本檔不一致（過期，須重跑）"))
Rc.cell(r + 14 + nk + 2, 1, "9. DCF 股票薪酬加回對照（不進加權目標價）").font = BOLD
Rc.cell(r + 14 + nk + 3, 1, f'="DCF（股票薪酬加回）每股價值（評價日）：情境 A／B／C＝"&TEXT(Val!C{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!D{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!E{VR["sb_vps0"]},"0.00")&" 美元；不加回＝"&TEXT(Val!C{VR["vps0"]},"0.00")&"／"&TEXT(Val!D{VR["vps0"]},"0.00")&"／"&TEXT(Val!E{VR["vps0"]},"0.00")&" 美元"')
Rc.cell(r + 14 + nk + 4, 1, f'="DCF（股票薪酬加回）目標價（情境加權）"&TEXT(Val!B{VR["sb_tp"]},"0.00")&" 美元，相對現價 "&TEXT(Val!B{VR["sb_up"]},"0.0%")&"；不加回 DCF 目標價 "&TEXT(Val!B{VR["dcf_tp"]},"0.00")&" 美元；股票薪酬占營收約 "&TEXT({I("sbc_pct")},"0.0%")&"（遠低於 G13 門檻 15%，G13 不適用）。"')

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon；he_all）本模型不適用：資訊服務公司不持有算力，推論成本為向模型商購買。"
fp = fp0
BUILD_ID = f"spgi-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"], 1):
    Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []; SEROW = {}
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); SEROW[(case["key"], case["side"])] = rr; rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用。含 PSG 的兩案（不剔除與剔除併購季）列為 cm_adj 的「含PSG」「含PSG剔併購」；相對倍數＝1.00 對照案列為 cm_adj 的「1.00」案（rel_one）。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_PriceFresh／Cached／Out_Luna／Terra／Sol、IF_TaskTokFresh／Cached／Dec、IF_FullCostDefault_Sol（data/tokenomics_snapshot_v22.6.json；tk_names.txt）"),
            ("研究包", "software_ai/spgi/data/research_spgi.md、facts_spgi.csv"),
            ("公司申報", "S&P Global Q3 2026 業績新聞稿（2026-10-27）與 10-Q（2026-10-28）；2026-07-06 重編新聞稿與備考財務報表（8-K/A）；2026-07-01 分拆完成新聞稿；FY2025 Form 10-K（2026-02-11）；2026-11-16 發債新聞稿；2026-09-29 股利新聞稿"),
            ("同業倍數", "software_ai/data/relmult_hist/out/" + PPF + "（來源檔 peer_ps.d/" + PPDATE + "/spgi.csv；價格＝" + PXF + PP_XTRA.replace("markets/invest_map/data/", "") + "）；歷史相對倍數 out/spgi.json（方法 " + RM_METHOD + "；本版新建 raw/MSCI.txt、ICE.txt、LSEG.txt）"),
            ("市場資料", "現價：software_ai/data/px/" + PXF + "（SPGI，" + PXS + "）；無風險利率：美國財政部殖利率曲線 2026-12-18 10 年期 4.98%（in.csv rf 列；共用檔 market_params 的 US 列為 " + MP_SH["date"] + " 讀數，未改）"),
            ("本版事前驗證", "未做（工作單 G11：本版未做先驗）")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = (f'="S&P Global 個股模型 v{VER}｜資料截止 "&TEXT({I("data_date")},"yyyy-mm-dd")&"（最新已公布季 Q3 2026，截至 2026-09-30）｜成品日 "&TEXT({I("build_date")},"yyyy-mm-dd")&"｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜Tokenomics {TK["source"]["version"]}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。持續經營口徑（Mobility 2026-07-01 分拆）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
SB = SR["B"]
Rm["A3"] = (f'="命題：專有資料與基準 × 通用代理替代。Ratings 與 Indices 是兩個寡占業務（TTM 占分部調整後營業利益 "&TEXT({VB("th_share")},"0%")&"），不受通用代理替代 [Assumed]，單列成長；Market Intelligence 與 Energy 營收＝客戶（使用量）指數 × 每客戶年費，AI 淨效果＝AI 產品與授權通路的營收增量 − 通用代理繞過終端與研究工具造成的客戶縮減 − 推論成本。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!K{SB["net"]}/1000,"0.00")&" 十億美元（增量 "&TEXT(Seg!K{SB["incr"]}/1000,"0.00")&" − 侵蝕 "&TEXT(Seg!K{SB["eros"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!K{SB["inf"]}/1000,"0.00")&"）；MI FY2032 營收相對無 AI 對照路徑 "&TEXT({VB("th_mi_cf","D")},"+0.0%;-0.0%")&"（情境 C "&TEXT({VB("th_mi_cf","E")},"+0.0%;-0.0%")&"）。"')
Rm["A4"] = "命題的可證偽指標：Market Intelligence 有機成長（連續兩季低於 5% 即須重估替代率）、MI ACV 成長（Q3 2026 約 6.5%）、AI 產品對成長的貢獻（約 0.5 個百分點）、Capital IQ 策略檢討結果、Ratings 發行量與再融資、Indices 資產連動費（ETF 資產規模）；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在替代率落在情境 A 到 C 區間、每 1,000 美元 AI 營收的 token 量 "&TEXT({I("tok_k")},"0")&" 百萬為 Assumed、價格取 Tokenomics 市場價且不降價、相對倍數取歷史 PS 讀數 "&TEXT({I("cm_adj")},"0.00")&" 的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("val_rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）；收支關卡（FY2026–FY2030 FCFF − 稅後利息 − 股利，情境 B）"&TEXT({VB("gate_b")}/1000,"0.0")&" 十億美元"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("d_tot")},"0.0")&" 美元＝股票薪酬 "&TEXT({VB("d_sbc")},"0.0")&"、淨債務與非控制權益口徑 "&TEXT({VB("d_lev")},"0.0")&"、倍數與口徑殘差 "&TEXT({VB("d_mult")},"0.0")&"。"')
Rm["A7"] = (f'="二、情境 B FY2026 營收 "&TEXT(PL!E{STR["營收"]}/1000,"0.00")&" 十億美元（年增 "&TEXT(PL!E{STR["營收年增率"]},"0.0%")&"；公司指引 7.4%–8.4%）；Ratings＋Indices 占分部調整後營業利益 FY2032E 情境 B "&TEXT({VB("th_share32","D")},"0%")&"（TTM "&TEXT({VB("th_share")},"0%")&"）；MI＋Energy 的替代侵蝕 FY2032E 占合併營收 "&TEXT({VB("th_mi_eros","D")},"0.0%")&"（情境 C "&TEXT({VB("th_mi_eros","E")},"0.0%")&"）。"')
Rm["A8"] = (f'="三、情境 B FY2032 推論成本全額 "&TEXT(Seg!K{SB["inf"]}/Seg!K{SB["ai_rev"]},"0.0%")&" 占 AI 產品營收（公司未揭露 token 量，tok_k 為承重 Assumed，基準 "&TEXT({I("tok_k")},"0")&"，區間見 Sens）；以模型商全成本計僅約 "&TEXT(Seg!K{SB["inf_full"]}/Seg!K{SB["ai_rev"]},"0.0%")&"（只作下限對照）。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（這是讓現價成立所需的讀數，實際上不可能達到，只說明現價與 DCF 的距離；情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）、現價隱含企業價值為情境 B DCF 的 "&TEXT(RevDCF!B{RV["scale"]},"0.00")&" 倍；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、上檔空間 "&TEXT({VB("u_tot")},"0.0%")&"＝DCF 貢獻 "&TEXT({VB("u_dcf")},"0.0%")&"＋未調整 Comparable 貢獻 "&TEXT({VB("u_comp")},"0.0%")&"＋相對倍數調整貢獻 "&TEXT({VB("u_adj")},"0.0%")&"；相對倍數 rel_mult＝"&TEXT({I("cm_adj")},"0.00")&"（只用 PS 讀數，Derived；PSG 受 IHS Markit 併購扭曲，剔除後點數不足），套在同業中位 P／S 上（口徑一致，G6）；本公司現行 P／S 為同業中位數的 "&TEXT({VB("pe_ratio")},"0.00")&" 倍。"')
Rm["A12"] = "v1.3 展示層"
_up, _tp, _px = VB("up"), VB("tp"), VB("px")
Rm["B30"] = f"=MIN(ABS({_up}-0.5),ABS({_up}-0.25),ABS({_up}+0.25),ABS({_up}+0.5))*100"
Rm["B31"] = f"=(((0.75*{_px}-{I('w_dcf')}*{VB('dcf_tp')})/(1-{I('w_dcf')})))/{VB('comp_tp')}*{I('cm_adj')}"
_s_lo = SEROW.get(("cm_adj", "低")); _s_one = SEROW.get(("cm_adj", "1.00"))
_lo_txt = (f'TEXT(Sens!D{_s_lo},"0.00")&" 美元、評等"&Sens!I{_s_lo}' if _s_lo else '"（未跑）"')
_s_geo = SEROW.get(("cm_adj", "含PSG")); _geo_txt = (f'TEXT(Sens!D{_s_geo},"0.00")&" 美元、評等"&Sens!I{_s_geo}' if _s_geo else '"（未跑）"')
_one_txt = (f'TEXT(Sens!D{_s_one},"0.00")&" 美元、評等"&Sens!I{_s_one}' if _s_one else '"（未跑）"')
Rm["A30"] = (f'="合理性關卡診斷與評等邊界：加權上檔空間 "&TEXT({_up},"+0.0%;-0.0%")&"，距最近的評等邊界 "&TEXT(B30,"0.0")&" 個百分點。只動相對倍數時，低於約 "&TEXT(B31,"0.000")&"（基準 "&TEXT({I("cm_adj")},"0.000")&"，歷史 PS 讀數）加權目標價即低於現價的 75%（"&TEXT(0.75*{_px},"0.00")&" 美元，放空邊界）；Sens 低端 {CM_LO:.3f} 讀數 "&{_lo_txt}&"；PS 與 PSG 兩讀數平均、不剔除併購季（"&TEXT({I("rel_geo")},"0.00")&"）"&{_geo_txt}&"；相對倍數＝1.00 對照案 "&{_one_txt}&"。終值自洽："&{VB("tv_flag")}&"。重判觸發點：(1) 現價低於 "&TEXT({_tp}/1.25,"0.00")&" 或高於 "&TEXT({_tp}/0.75,"0.00")&" 美元；(2) 每週換價後同業中位 P／S 變動使 Comparable 目標價移動；(3) FY2026 全年業績（預計 2027-02）或 Capital IQ 策略檢討結果使營收或利潤率偏離本模型；任一發生即重跑。"')
Rm["A13"] = (f'="S&P Global："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"）；本版未做事前驗證。"&IF(B30<5," 加權上檔距評等邊界只差 "&TEXT(B30,"0.0")&" 個百分點（成立條件與重判觸發點見估值章）。","")')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方報告分部四個（Ratings、Indices、Energy、Market Intelligence）；Mobility 2026-07-01 分拆為 Mobility Global，所有期間列終止營業；2026-07-06 重編把 451 Research 與 Maritime & Trade 由 MI 移到 Energy。Ratings 與 Indices 不受通用代理替代，預測與 AI 命題分開。"
Rm["A16"] = "命題變數（客戶指數、年費溢價 prem、AI 占 ACV 比例 s（MI、Energy 各自）、暴露係數 e、tok_k）為本模型自建，標「待 unit_economics 擴充」；公司不揭露 MI 席位或客戶數，營收只能以指數表示；AI 產品占比未揭露（只有對成長貢獻約 0.5 個百分點的口述）。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照（價格為 IF_Price*_Sol 依 workload 混合，標類比），不自行估 token 價格；公司未揭露推論成本，tok_k 為承重 Assumed。"
Rm["A18"] = "未做事項：事前驗證（本版跳過）；三層基準協調不適用：非 Siliconomics 覆蓋；Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照不適用：S&P Global 不自建算力；併購、處分與 Capital IQ 策略檢討不入預測。"
Rm["A19"] = (f'="DCF（股票薪酬加回）每股價值（情境 B，評價日）"&TEXT({VB("sb_vps0","D")},"0.00")&" 美元、目標價（情境加權）"&TEXT({VB("sb_tp")},"0.00")&" 美元（相對現價 "&TEXT({VB("sb_up")},"0.0%")&"），不加回的 DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元；僅作對照，不進加權目標價。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率（美國 10 年期，財政部）日期 "&TEXT({I("rf_date")},"yyyy-mm-dd")&IF(NETWORKDAYS({I("rf_date")},{I("px_date")})-1>2,"（逾期）","（相差 "&(NETWORKDAYS({I("rf_date")},{I("px_date")})-1)&" 個交易日）")&"；同業 P／S 價格日 "&TEXT(MIN(Val!E{VR["pe1"]}:E{VR["pe6"]}),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Val!E{VR["pe1"]}:E{VR["pe6"]}),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!H{VR["pe1"]}:H{VR["pe6"]},"逾期")&" 家；股數取 2026-09-30（10-26 ASR 追加 1.3M 股已扣），淨債務自 2026-09-30 滾到評價日（Q4 續買回與 11 月發債未計，方向見 Sens 的買回組合案）；財報最新季 Q3 2026。"')
Rm["A22"] = (f'="主要失效條件（可觀察）：MI 有機成長連續兩季低於 5% 或 ACV 成長轉降；Capital IQ 以低於本模型隱含的價值出售；Ratings 發行量循環反轉（年增轉負）；Indices 資產規模因市場下跌而縮減；每 1,000 美元 AI 營收的推論成本超過本頁基準 "&TEXT(Seg!K{SB["inf"]}/Seg!K{SB["ai_rev"]},"0.0%")&"。"')
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("通用代理繞過 Capital IQ 終端與研究工具（前沿模型＋第三方資料、FactSet 與 LSEG 同受壓）", "是", "rho 三情境與暴露係數（MI 1.0、Energy 0.35）", "MI 有機成長、ACV 成長、Capital IQ 策略檢討"),
         ("推論成本侵蝕利潤率", "是", "tok_k、ptok 與 Tokenomics 市場價", "MI 與 Energy 調整後營業利益率"),
         ("Ratings 發行量循環（利率、利差與再融資）", "部分", "單列成長 g_rat 與 Q4 假設；不納入 AI 命題", "Ratings 交易型營收、全球債券發行量"),
         ("Indices 資產連動費隨股市與 ETF 流量；費率壓縮", "部分", "單列成長 g_idx；CME 持有 S&P DJI 27%（非控制權益在股權橋扣除）", "ETF 資產規模、資產連動費年增"),
         ("Capital IQ 與相關資料業務可能分離（策略檢討）", "否", "沒有時間表與價格；本模型以現行範圍建模", "公司後續公告；交易價格對 MI 營收倍數")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "gq4_*、g_rat、g_idx、gs_*、pu_*、e_*、rho_A／B／C、ds0_A／B／C、prem_A／B／C、s_end26_*、adopt_en、tok_k、ptok、px_dec", "分部營收（MI 與 Energy 以客戶指數×年費；Ratings 與 Indices 單列）、AI 產品營收、推論成本、AI 淨效果", "客戶指數 × 每客戶年費（含 AI 溢價）−替代 → MI 與 Energy；AI 營收 × token × 市場價 → 推論成本"),
      ("PL", "m_*（TTM 利潤率）、mq4_*、cc_pct、acq_*、adj_oth、dep_pct、capex_pct、wc_k、tax、oth_run、nci_pct", "調整後營業利益、GAAP 營業利益、FCFF、淨利、EPS", "分部營收 × 利潤率 − 未分配費用 − 超額推論成本 → 調整後營業利益 → GAAP → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、ps_peer、nci、eq_inv", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業 P／S × rel_mult × TTM 營收 → 加權（非控制權益只在 DCF 扣）"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.2（2026-12-24）：同業比較法不再扣 CME 的非控制權益（舊版扣兩次）、改除基本股數；9-30 之後的自由現金流滾進淨現金；Ratings Q4 成長與 Indices FY2027 新合約依 12-08 公司說法更新；逐項影響見 README.md。v0.1（2026-12-21）首版；垂直軟體與專業資訊樣板複製（RELX／Thomson Reuters）；持續經營口徑（Mobility 分拆後）；市場輸入讀資料檔（2026-12-18）；未做事前驗證。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
for name, rng in (("PL_hdr", "PL!$C$5:$K$5"),):
    wb.defined_names[name] = DefinedName(name, attr_text=rng)
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "QQ": QQ, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
if os.environ.get("ROWMAP"): json.dump(rowmap, open(os.environ["ROWMAP"], "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
