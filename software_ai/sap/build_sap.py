#!/usr/bin/env python3
"""SAP 個股模型（原型 S：記錄系統 × 代理取用費；命題＋營收分部 → 損益表 → FCFF DCF＋Comparable）。
用法：python3 build_sap.py <raw.xlsx> [--sens data/sens_v04_20261229.json] [--kreq data/kreq_v04.json] [--rowmap rowmap.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。報表幣別 EUR（百萬歐元，除另註）。
公開 repo：只含公司與市場事實，不含任何個人情境。本版未做事前驗證。
"""
import csv, datetime, hashlib, importlib.util, json, os, sys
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
VER, VDATE = "0.4", "20261229"
_HERE = os.path.dirname(os.path.abspath(__file__)); _SA = os.path.dirname(_HERE)
RHD = os.path.join(_SA, "data", "relmult_hist")
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價與匯率、rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）
_PXP = os.path.join(_SA, "data", "tools", "px.py")
_sp = importlib.util.spec_from_file_location("swai_px", _PXP); PX = importlib.util.module_from_spec(_sp); _sp.loader.exec_module(PX)
PXC, FXC, MP = PX.close("SAP_DE"), PX.fx("EURUSD"), PX.rf("DE")
PXADR = PX.close("SAP")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(MP["date"])
PXS = PXD.isoformat(); PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_sap.json" % PX.DATE
PPJ = json.load(open(os.path.join(RHD, "out", PPF), encoding="utf-8"))
PP = PPJ["companies"]["sap"]["groups"]["all"]
PPD = PPJ["as_of"]
_RMJ = json.load(open(os.path.join(RHD, "out", "sap.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]; RM_METHOD = _RMJ["method_version"].split("（")[0]
PPCSV = list(csv.DictReader(open(os.path.join(RHD, "peer_ps.d", PX.DATE, "sap.csv"), encoding="utf-8-sig")))
TK = json.load(open(os.path.join(_HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Q4E", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"


def tkv(name, i=None):
    v = TKI[name]["values"]
    return v if i is None else v[i]


# ---------------------------------------------------------------- In 頁
D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
Q3S = "SAP Quarterly Statement Q3 2026（6-K 附件 99.1，2026-10-21；SEC 0001104659-26-118617）"
F20 = "Form 20-F FY2025（SEC 0001104659-26-020058，2026-02）"
TKS = f"Tokenomics {TK['source']['version']} 快照（data/tokenomics_snapshot_v22.6.json）"
SAPAI = "SAP 官網 AI plans and pricing／AI Units 頁（2026-11-29 讀取）"
INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s 代號 SAP_DE（Yahoo Finance SAP.DE，法蘭克福 Xetra；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 法蘭克福收盤）" % PXS, "EUR/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 SAP_DE；資料檔備註：%s（即該價為報價中繼資料的最近成交價，不是日線收盤；單一來源）；ADR（代號 SAP）同日收 %.2f 美元，僅對照" % (PXF, PXC["note"], PXADR["close"]))
add("sh_out", "流通股數（不含庫藏股；2026-09-30 推算）", "M股", 1142, 1146, 1150, DE, f"{F20} 封面：2025-12-31 已發行 1,228,504,232 股含庫藏 60,945,184 股＝流通 1,167,559,048；減 {Q3S} p.3 累計回購 25,205,983 股（至 2026-09-30）；庫藏股交付員工（Move 單位以庫藏股交付，F-26）使流通數略增，低端＝不計交付、高端≈Q3 加權基本股數 1,150（p.8）；季末流通股數未揭露（未找到）；股數只推到 2026-09-30，10–11 月回購未計（約 0.4%，方向為股數較低、每股值略高）")
add("rsu_vest", "未歸屬權益結算 Move 單位（預計歸屬；2025-12-31）", "M股", 7.5, 7.5, 7.7, DE, f"{F20} 附註 B.3 F-26：權益結算 Move（2023–2025 tranches）流通 7,737（千單位；與 Q3 稀釋減基本加權股數 7M 相符）；LTI 2024／2020 為現金結算，不在此數內（v0.1 初版標籤「Move／LTI」更正）；2025 年沒收 269 單位（約 3.5%）→ 預計歸屬約 7.5M；高端＝全額。G12 第 1 條（績效型不進基準股數）：Move 含 RSU（僅服務條件）與 PSU（營業利益與 Cloud 營收兩個 KPI，達標 0–200%，KPI 在授予年度即結算：2025 年 107.2%、2024 年 134.5%，F-25）；流通表已含「依 KPI 達成率調整」（2024 +151、2025 −16 千單位），故 PSU 的績效條件在授予年度已實現、剩餘為服務條件，不需達標機率假設，維持在基準股數；RSU／PSU 的分列數未揭露（未找到），無法拆出；殘餘風險＝2025 年 tranche 的 107.2% 若尚未計入 12/31 流通數，上限約 +0.36M 股（≤4,934 千股授予 × 7.2%），約占評價股數 0.03%，影響可忽略（Sens 高端 7.7 比基準多 0.2M）")
add("cash", "現金及約當現金（2026-09-30）", "EUR M", None, 9364, None, D0, f"{Q3S} p.10 資產負債表")
add("fin_cur", "其他流動金融資產（2026-09-30；構成未查，只依比例計入）", "EUR M", None, 1633, None, D0, f"{Q3S} p.10；明細（定期存款、債券、衍生等）未取得，見 In「計入比例」")
add("fin_cur_hc", "其他流動金融資產計入淨現金的比例", "比例", 0.5, 0.84, 1.0, DE, "Form 20-F FY2025 附註 E.3（F-63、F-64）：流動金融資產 1,552 中定期存款與債券 1,311 屬公司自己定義的集團流動性＝84%；用同一比例套 2026-09-30 的 1,633（季報無明細）；低端＝v0.2 的一半")
add("fin_nc", "其他非流動金融資產（2026-09-30；含股權投資、債權、衍生等，構成未查）", "EUR M", None, 8300, None, D0, f"{Q3S} p.10；2025-12-31 為 7,269（{F20} F-7）")
add("fin_nc_hc", "其他非流動金融資產計入股權價值的比例（股權投資，以帳面值）", "比例", 0.4, 0.81, 0.92, DE, "Form 20-F FY2025 附註 D.6／E.3（股權投資表）：2025-12-31 股權證券 6,574＋聯營 142＝6,716，占非流動金融資產 7,269 的 92%。基準只計 6,716 ÷ 2026-09-30 餘額 8,300＝81%（不計今年新增部分，季報無明細）；高端＝92% 全比例；低端 40% 反映多為第三層公允價值的非上市股權、變現折價與稅")
add("debt", "財務負債合計（流動 2,053＋非流動 8,535；含 IFRS 16 租賃負債與衍生等，2026-09-30）", "EUR M", None, 10588, None, D0, f"{Q3S} p.10；本模型把全部財務負債視為債務（含租賃，IFRS 16 無營業租賃）；2025-12-31 為 8,071（流動 2,050＋非流動 6,021，Integrated Report 財務狀況表），2026 年增加約 2.5bn：上半年新發歐元債 3,500、償還 1,100（半年報第 15 頁與附註 E.2）")
add("pens", "確定給付退休金淨負債（2025-12-31）", "EUR M", None, 230, None, D0, f"{F20} 附註 B.4；以稅後金額自股權價值扣除")
add("nci_bs", "非控制權益（2026-09-30）", "EUR M", None, 513, None, D0, f"{Q3S} p.10 財務狀況表（Non-controlling interests 513；2025-12-31 為 488，{F20} F-7）。v0.1 初版誤記為「未找到」並用 488；2026-11-30 獨立核對後更正")
add("dps", "每股股利（年；持有期間內將配發者）", "EUR/股", 2.50, 2.50, 2.90, DE, "FY2025 股利 2.50 歐元（Integrated Report 2025 五年摘要；2026 年配發）；FY2026 股利尚未公布，基準沿用 2.50（假設不變），高端 2.90 為假設")
add("rf", "無風險利率（10 年期德國公債）", "比例", MP["value"] - 0.004, MP["value"], MP["value"] + 0.004, MP["tag"], "software_ai/data/market_params_%s.json（px.rf(\"DE\")；全批統一，G14）：%s；%s；低／高 ±0.4 點為本模型區間（Sens 另有 rf ±0.4 點案）" % (PX.DATE, MP["source"], MP["note"]), "非官方收盤；單一來源")
add("rf_date", "無風險利率資料日期", "日期", None, RFD, None, MP["tag"], "software_ai/data/market_params_%s.json DE.date" % PX.DATE, "同上")
add("data_date", "資料截止日（市場輸入）", "日期", None, PXD, None, D0, "市場輸入截止日（現價、匯率、rf、同業 P/S）；財報最新季仍為 Q3 2026（研究包 2026-11-29 擷取；2026-12-02 查 SEC EDGAR 申報清單，6-K 2026-10-26 之後無新申報）")
add("build_date", "成品日", "日期", None, datetime.date(int(VDATE[:4]), int(VDATE[4:6]), int(VDATE[6:])), None, D0, "本版建置日")
add("crpo_g", "2026 年 current cloud backlog 年增指引（固定匯率；公司：略為減速，2025＝25%）", "比例", None, 0.25, None, IP, f"{Q3S} p.4（只作對照；實際值 Q3：+26% cc）", "公司指引")
add("beta_raw", "Beta（5 年；兩個讀數 0.76 與 0.70 平均）", "—", 0.6, 0.73, 1.0, DE, "StockAnalysis SAP（XETRA）統計頁 beta 0.76（頁面檢查日 2026-10-26）與 SAP ADR 統計頁 0.70（2026-11-20 收盤頁）；兩者同一資料商，非獨立來源（Blume 規格要求兩來源取中位，第二獨立來源未找到）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）；德國市場未另估")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.003, 0.008, 0.015, AS, "公司債有效利率 3.23%（20-F 附註 E.3，F-64）；SAP 為投資級，利差為假設；負債權重約 5%，影響小")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）；基準與 rf 接近，判斷題")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC")
add("tax", "稅率（用於 NOPAT 與稅前利益）", "比例", 0.25, 0.28, 0.30, DE, f"IFRS 有效稅率 FY2025 28.7%（2,944÷10,270，{F20} F-5）、2026 前 9 月 26.6%（{Q3S} p.13）；公司 non-IFRS 稅率指引約 29%（Interested-party，只作對照）")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("pg_crm", "同業未來 12 個月營收年增：Salesforce FY2028E（2028-01 止）", "比例", None, 0.0910, None, DE, "賣方共識：https://stockanalysis.com/stocks/crm/forecast/（頁面 2026-12-15）：50.56B；賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）")
add("pg_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "比例", None, 0.1869, None, DE, "賣方共識：https://ca.finance.yahoo.com/quote/NOW/analysis（頁面 2026-12-06）：19.26B 對 16.23B，46 位；賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）")
add("pg_wday", "同業未來 12 個月營收年增：Workday FY2028E（2028-01 止）", "比例", None, 0.1044, None, DE, "賣方共識：https://finance.yahoo.com/quote/WDAY/analysis/（頁面 2026-11-01）：11.78B 對 10.67B，40 位；StockAnalysis 2026-12-21 擷取相同；賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）")
add("pg_adbe", "同業未來 12 個月營收年增：Adobe FY2027E（2027-11 止）", "比例", None, 0.0524, None, DE, "賣方共識：https://stockanalysis.com/stocks/adbe/forecast/（頁面 2026-12-14）；賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）")
add("pg_intu", "同業未來 12 個月營收年增：Intuit FY2027E（2027-07 止；次年 7.97%）", "比例", None, 0.0796, None, DE, "賣方共識：https://stockanalysis.com/stocks/intu/forecast/（頁面 2026-12-13）；賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）")
add("pg_med", "同業中位：未來 12 個月營收年增（五家）", "比例", None, "=MEDIAN({pg_crm},{pg_now},{pg_wday},{pg_adbe},{pg_intu})", None, DE, "pg_* 五列中位；成長比的分母")
add("g_own", "SAP 未來 12 個月營收年增（本模型情境 B：FY2026、FY2027 依日數加權；歐元）", "比例", None, "=((DATE(2026,12,31)-{px_date})*PL!F7+(365-DATE(2026,12,31)+{px_date})*PL!G7)/365", None, DE, "PL 頁標準損益表營收年增 × 現價日後 12 個月落在兩個年度的日數；與 DCF 用同一條營收路徑；公司稱 2027 年固定匯率營收成長加速（Interested-party）")
add("rel_psgh", "相對 PSG 歷史中位（未乘成長比）", "倍", None, RM["psg_stats"]["median"], None, DE, "relmult_hist JSON psg_stats.median")
add("rel_psgn", "相對倍數：PSG 讀數（歷史中位 × 未來 12 個月成長比）", "倍", None, "={rel_psgh}*{g_own}/{pg_med}", None, DE, "rel_psgh × g_own ÷ pg_med；成長比兩邊都用未來 12 個月（v0.3；原為過去四季）")
add("rel_min", "歷史相對 P／S：近 20 季最低（係數下限）", "倍", None, RM["ps_stats"]["min"], None, DE, "relmult_hist JSON ps_stats.min")
add("rel_max", "歷史相對 P／S：近 20 季最高（係數上限）", "倍", None, RM["ps_stats"]["max"], None, DE, "relmult_hist JSON ps_stats.max")
add("rel_ttm", "相對倍數：過去四季成長比版（geo_base；v0.2 基準；Sens 用）", "倍", None, RM["geo_base"], None, DE, "relmult_hist JSON geo_base；成長比 %.3f（%s 季）；同業過去四季成長含併購與 2026 年上半的高基期，與未來一年的方向相反" % (RM["growth_ratio"]["value"], RM["growth_ratio"]["quarter"]))
add("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位數；PS 讀數與未來 12 個月 PSG 讀數的幾何平均，夾在自身歷史最低～最高；乘在同業中位 P／S 上）", "倍", RM["ps_stats"]["min"], "=MAX({rel_min},MIN({rel_max},SQRT({rel_ps}*{rel_psgn})))", RM["ps_stats"]["max"], DE,
    "讀 software_ai/data/relmult_hist/out/sap.json（方法 %s，產生日 %s）：PS 讀數 %.3f、PSG 歷史中位 × 未來 12 個月成長比；低／高＝近 %d 季相對 P／S 最低／最高；同業 CRM、NOW、WDAY、ADBE、INTU（5 家）；兩讀數分歧大，因為 SAP 的成長已從低於同業變成高於同業，PS 讀數仍停在 2021–2024 年的折價" % (RM_METHOD, _RMJ["generated"], RM["ps_reading"], RM["valid_points"]["window_quarters"]))
PSS = [r for r in PPCSV if r["代號"] == "SAP"][0]
add("ps_peer", "同業中位 P／S（%s 為目標；Comparable 主腿）" % PXS, "倍", None, PP["peer_median_ps"], None, DE, "software_ai/data/relmult_hist/out/%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；市值÷最新 TTM 營收；同業 %d 家中位數；價格日非 %s 者：%s）" % (PPF, PXF, PX.DATE, PP["n_peers"], PXS, "、".join(PP["stale"]) or "無"))
add("ps_peer_date", "同業 P／S 價格日（目標日；個別同業逾期見說明）", "日期", None, datetime.date.fromisoformat(PPD), None, DE, "%s as_of；逾期同業 %s（照原則第 15 條標示）" % (PPF, "、".join(PP["stale"]) or "無"))
add("ps_peer_db", "同業中位 P／S：資料庫最近一季中位（對照；Sens 用）", "倍", None, PP["db_last_quarter"]["median"], None, DE, "%s db_last_quarter（季末 %s，%d 家）；相對現價日逾期" % (PPF, PP["db_last_quarter"]["q"], PP["db_last_quarter"]["n_peers"]))
add("rel_ps", "相對倍數：僅 PS 讀數（ps_only；Sens 用）", "倍", None, RM["sens"]["ps_only"], None, DE, "relmult_hist JSON sens.ps_only")
add("rel_psg", "相對倍數：過去四季 PSG 讀數（psg_only；對照）", "倍", None, RM["sens"]["psg_only"], None, DE, "relmult_hist JSON sens.psg_only")
add("rel_div", "相對倍數：PS 與 PSG 兩讀數分歧度（divergence）", "比例", None, RM["divergence"], None, DE, "relmult_hist JSON divergence；divergence_gt_30pct＝" + str(RM["divergence_gt_30pct"]))
add("rel_gr", "相對倍數：成長比（本公司 TTM 營收年增 ÷ 同業中位；方法 v2：本公司年增以歐元報表幣別計）", "比例", None, RM["growth_ratio"]["value"], None, DE, "relmult_hist JSON growth_ratio（方法 %s；%s 季末；本公司 %.1f%%（歐元）、同業中位 %.1f%%（%d 家，門檻 %d）；%s）" % (RM["growth_ratio"]["method"], RM["growth_ratio"]["quarter"], RM["growth_ratio"]["company_g"] * 100, RM["growth_ratio"]["peer_median_g"] * 100, RM["growth_ratio"]["n_peers"], RM["growth_ratio"]["threshold"], RM["growth_ratio"]["quarter_rule"]))
add("ttm_g_eur", "對照：本公司 TTM 營收年增（歐元帳面；2026-09-30 對 2025-09-30；成長比取 2026-06-30 季，故與表列不同季）", "比例", None, 39387 / 36493 - 1, None, DE, f"TTM 2026Q3＝FY2025 36,800 − 9M25 27,116 ＋ 9M26 29,703＝39,387；TTM 2025Q3＝Q4 2024 9,377 ＋ 9M25 27,116＝36,493（Q4 2024 數字取自 Q4 2025 statement 2026-01-29 比較欄，經 nasdaq.com 鏡像）；相除")
add("rel_v1", "相對倍數：方法 v1 對照（舊 geo_base；Sens 用）", "倍", None, 0.4098159069889585, None, DE, "方法 v1（2026-11-30 前）out/sap.json 舊值（git HEAD 版本）：PS 讀數 0.6435、PSG 讀數 0.2610（成長比 0.261＝本公司美元年增 4.4% ÷ 同業中位 17.0%，僅 2 家同業、2026-09-30 季）、geo_base 0.4098；已被方法 v2 取代（幣別口徑與成長比家數門檻），只作 Sens 對照，不進基準")
# FY2026 第四季假設（9M 實績在 Q 頁）
add("erp_q4g", "Q4 2026 Cloud ERP Suite 營收年增（對 Q4 2025 實績）", "比例", 0.23, 0.27, 0.30, AS, "Q3 2026 年增 29%（Q2 25%、Q1 23%；固定匯率 Q3 28%）；Q4 2025 基期含匯率逆風（歐元走強），本季匯率轉為順風；判斷題")
add("ext_q4g", "Q4 2026 Extension Suite 營收年增", "比例", 0.04, 0.09, 0.12, AS, "Q3 2026 年增 10%（固定匯率 8%）、9M 9%")
add("iaas_q4g", "Q4 2026 IaaS 營收年增", "比例", -0.40, -0.30, -0.20, AS, "Q3 2026 年增 -27%、9M -29%")
add("lic_q4g", "Q4 2026 Software licenses 營收年增", "比例", -0.35, -0.20, -0.05, AS, "Q3 2026 年增 -9%、9M -27%；Q4 2025 基期 0.45 十億歐元（-34%）；波動大")
add("sup_q4g", "Q4 2026 Software support 營收年增", "比例", -0.07, -0.05, -0.03, AS, "Q3 2026 年增 -5%（固定匯率 -6%）、9M -8%；公司稱固定匯率下降幅度將在未來幾年加速（Interested-party，只作方向參照）")
add("svc_q4g", "Q4 2026 Services 營收年增", "比例", -0.06, -0.04, -0.02, AS, "Q3 2026 年增 -4%、9M -4%")
add("oth26_q4", "Q4 2026 其他營業損益淨額與重組（費用為正）", "EUR M", 0, 25, 100, AS, "9M26 重組 16、其他營業 58；Q3 為 20")
add("fin26_q4", "Q4 2026 業外與財務收益淨額（不含股權證券損益）", "EUR M", -150, -60, 0, AS, "9M26 財務收益淨額 481 含股權證券利得 680、其他非營業 -39；去除利得後約 -238（9M）")
# 預測期（FY2027 起）
add("g_cf27", "FY2027 Cloud ERP Suite 營收年增（三情境相同；反事實成長路徑起點）", "比例", 0.19, 0.23, 0.27, AS, "FY2026E 約 +26%；current cloud backlog 年增 +26%（固定匯率，Q3 2026，Verified）；歷史 FY2025 年底 backlog 21,052 對 FY2026 雲營收約 1.23 倍（Derived）；公司稱 2027 總營收成長將加速（Interested-party，不作基準）；承重 Assumed 之一")
add("gc_dec", "ERP 成長逐年衰減係數（FY2028 起，年增＝前一年年增 × 係數）", "倍", 0.80, 0.86, 0.92, AS, "無直接證據；Cloud 年增 FY2024 25.4%→FY2025 22.6%（Derived）；承重 Assumed 之二")
add("gx", "Extension Suite 營收年增（FY2027；之後同樣以衰減係數遞減）", "比例", 0.04, 0.08, 0.12, AS, "FY2025 +5%、9M26 +9%（Derived）")
add("gi", "IaaS 營收年增", "比例/年", -0.30, -0.15, 0.0, AS, "FY2025 -36%、9M26 -29%")
add("l_g", "Software licenses 營收年增（FY2027 起）", "比例/年", -0.30, -0.20, -0.10, AS, "FY2025 -29%、9M26 -27%（Derived）")
add("s27", "Software support 營收年增：FY2027", "比例", -0.13, -0.09, -0.07, AS, "FY2025 -6.8%、9M26 -7.9%（Derived）；公司稱降幅將加速（Interested-party）；幅度為假設")
add("s_acc", "Software support 年增每年再下降（加速）幅度", "百分點/年", 0.0, 0.015, 0.03, AS, "公司稱固定匯率下降加速（Interested-party）；無量化")
add("g_svc", "Services 營收年增（FY2027 起）", "比例/年", -0.05, -0.02, 0.02, AS, "FY2025 -1.9%、9M26 -4.4%（Derived）")
add("svc_ats", "ATS 分部內服務（訓練等）占 Services 的比例", "比例", None, 309 / 4262, None, DE, f"{F20} 附註 C.1 F-36：ATS 服務 309 ÷ 全部 Services 4,262（FY2025）")
# 命題模組（原型 S：記錄系統 × 代理取用費）
add("ag27", "FY2027 代理取用費增量營收（AI Units 計價；含於 Cloud；FY2026 以前已含於公司揭露的雲端營收）", "EUR M", 60, 150, 400, AS, "公司未揭露 AI 營收、AI Units 單價與用量（未找到）；Q4 2025 Business AI 約含於三分之二的雲端訂單（Interested-party，是訂單含量不是營收）；承重 Assumed 之三", "公司自揭 Business AI 納入訂單比例，非營收")
add("p0", "每個代理動作實現單價（FY2027）", "EUR/動作", 0.02, 0.05, 0.10, AN, f"{SAPAI}：SAP 交付代理 2026 年每動作 0.02 AI Units（Verified），AI Unit 歐元單價未揭露；類比 Salesforce 每動作定價 0.10 美元（Agentforce Flex Credits，research_salesforce.md）作上緣；實現價格為假設")
add("gs0", "（保留）每動作單價基準年", "—", None, 2027, None, D0, "FY2027 為動作單價與任務量的基準年")
add("gt_dec", "任務量成長逐年衰減係數", "倍", 0.5, 0.75, 0.9, AS, "無證據；判斷題")
add("ex", "ERP 營收中依使用者（人）數計價、可能被代理替代的比例", "比例", 0.20, 0.35, 0.50, AS, "公司未揭露計價單位占比（未找到）；RISE 為混合（價值指標、使用者、交易量）；承重 Assumed")
add("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 1＝一般聊天基準，向量第 1 欄）", "tok", None, tkv("IF_TaskTokFresh", 0), None, AN, TKS + "；公司未揭露每動作 token（未找到），以 Tokenomics 工作負載為類比，不標 Verified")
add("tok_cache", "Tokenomics IF_TaskTokCached（向量第 1 欄）", "tok", None, tkv("IF_TaskTokCached", 0), None, AN, TKS)
add("tok_dec", "Tokenomics IF_TaskTokDec（向量第 1 欄）", "tok", None, tkv("IF_TaskTokDec", 0), None, AN, TKS)
add("ctx_m", "每個計價動作相對基準聊天的 token 倍數（上下文、多步驟）", "x", 1, 3, 10, AS, "SAP 動作＝代理的離散步驟（規劃、工具呼叫、推理循環；SAP Learning 頁）；ERP 上下文偏長；無揭露；承重 Assumed")
for nm, lab in (("L", "Luna"), ("T", "Terra"), ("S", "Sol")):
    for k, kk, lb in (("f", "Fresh", "新鮮輸入"), ("c", "Cached", "快取輸入"), ("o", "Out", "輸出")):
        add(f"tkp_{k}{nm}", f"{lab} {lb}價（US$／百萬 token）", "US$/M", None, tkv(f"IF_Price{kk}_{lab}"), None, DE, TKS + "；市場價，不自行重估")
add("mix_L", "模型組合：Luna 占比", "比例", None, 0.2, None, AN, "選哪一層價格屬類比（工作單 G2.1）；SAP 不揭露所用模型")
add("mix_T", "模型組合：Terra 占比", "比例", None, 0.6, None, AN, "同上")
add("mix_S", "模型組合：Sol 占比", "比例", None, 0.2, None, AN, "同上")
add("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, AS, "工作單 G2.2：模型組合案例；只用於敏感度")
add("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, AS, "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動；聯動案另列）")
add("link_pass", "token 價格是否同步傳導到每動作售價（0＝否；1＝是）", "0／1", None, 0, 1, AS, "工作單 G2.2：價格與成本聯動案例；只用於敏感度")
add("pd_tok", "token 價格逐年變動（FY2028 起；待 AI供應鏈 登錄）", "比例/年", -0.25, 0.0, 0.0, AS, "Tokenomics 無年降幅登錄；基準 0（不降價，保守）；低端每年降 25%")
add("fx", "美元兌歐元匯率（USD 每 EUR；把 Tokenomics 美元價換成歐元）", "USD/EUR", 1.05, FXC["rate"], 1.15, DE, "software_ai/data/px/%s 代號 FX_EURUSD（%s；%s）；公司 2026 指引假設 1.13、2026-09-30 匯率 1.14（Q3 statement p.4）；低／高 1.05／1.15 為本模型區間" % (PXF, FXC["date"], FXC["unit"]))
# 成本與現金流
add("cc_dr", "雲端營業成本率逐年變動（基準持平於 2026 前 9 月）", "百分點/年", -0.005, 0.0, 0.005, AS, "基準＝2026 前 9 月 cost of cloud ÷ Cloud 營收 25.7% 全期持平（原則第 35 條）；雲端毛利率（IFRS）FY2025 73.9%、9M26 74.3%（Derived）：改善已趨緩，Q3 74% 較去年同期 -0.7 點")
add("ls_dr", "授權與支援營業成本率逐年上升（固定成本去槓桿）", "百分點/年", 0.0, 0.003, 0.008, AS, "9M26 cost of licenses and support ÷（授權＋支援營收）10.6%；收入下降而成本黏著；幅度為假設")
add("sv_dr", "服務營業成本率逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "9M26 服務成本率 75.4%、FY2025 74.9%（Derived）")
add("opx_eta", "營業費用成長對營收成長的彈性（opex 年增 ÷ 營收年增）", "比例", 0.34, 0.65, 0.90, DE, "歷史實績（Derived）：FY2024 0.33（opex +3.2%／營收 +9.5%）、FY2025 0.08（含 FY2024 重組基期效應）、9M26 0.61（歐元帳面）；規模經濟有歷史證據，依固定＋變動成本延伸（G3 第 1 條）；低端＝歷史平均 0.34；高端 0.90 為假設；v0.3 起只用於 Q4 2026 與 FY2028 以後，FY2027 改用公司指引（exp_ratio27）；基準 0.65 相當於總成本費用以營收成長的約 81% 增加，判斷題；Sens 另列全期持平費用率案（η＝1.0）")
add("exp_ratio27", "FY2027 總成本費用年增 ÷ 營收年增（營業成本＋營業費用＋其他；FY2027 營業費用為殘差）", "比例", 0.80, 0.85, 0.90, IP, f"{Q3S} p.4 原文：Total operating expenses (non-IFRS) to grow at 80% to 90% of total revenue growth in 2027；取中點。公司 non-IFRS 損益表的 Total operating expenses 含營業成本；套到 IFRS 成本，口徑近似（兩者差股票薪酬與重組）", "公司指引，傾向呈現營運槓桿")
add("oth_run", "其他營業損益淨額與重組（FY2027 起每年費用）", "EUR M", 0, 50, 150, AS, "FY2023–FY2025 約 4–85（不含重組 3,144 與 215）；9M26 74")
add("da_pct", "折舊與攤銷占營收", "比例", 0.028, 0.032, 0.036, AS, f"FY2025 1,311÷36,800＝3.6%、9M26 954÷29,703＝3.2%（Derived；{Q3S} p.11）")
add("capex_pct", "資本支出占營收（不含租賃還本）", "比例", 0.015, 0.018, 0.022, AS, f"FY2025 739÷36,800＝2.0%、9M26 521÷29,703＝1.8%（Derived）")
add("lease_pct", "新增租賃（以租賃本金還款代理）占營收", "比例", 0.006, 0.007, 0.008, DE, f"租賃本金還款：FY2025 299÷36,800＝0.81%、9M26 182÷29,703＝0.61%、近四季（299−204＋182）277÷39,387＝0.70%（{Q3S} p.11；{F20} 現金流量表）。租賃負債已列債務，折舊加回含使用權資產，所以每年新增的租賃要像資本支出一樣扣掉（v0.3）")
add("wc_k", "營運資金流入（遞延收入等）占營收增量比例", "比例", 0.0, 0.02, 0.06, DE, "FY2025 合約負債 6,725（流動 6,581＋非流動 144）÷營收 18.3% 對 流動應收 6,675÷營收 18.1%，兩者近乎相消（20-F F-7；Derived）；現金流量表營運資金明細未取得（未找到）")
add("sbc_pct", "股票薪酬占營收（只用於 DCF 加回對照與落差分解；不進目標價）", "比例", 0.038, 0.042, 0.048, DE, f"FY2025 1,695÷36,800＝4.6%、9M26 1,227÷29,703＝4.1%（{Q3S} p.21）；含現金結算部分")
add("oth_run_n", "FY2027 起每年業外與財務收益淨額（不含股權證券損益）", "EUR M", -400, -200, 0, AS, "9M26 財務收益淨額 481 含股權證券利得 680 → 不含利得約 -199（non-IFRS，Q3 statement p.14）；利得未預測")
add("nci_pct", "非控制權益占稅後淨利比例（僅 EPS 顯示）", "比例", 0.01, 0.015, 0.025, DE, "FY2025 165÷7,326＝2.3%；9M26 約 1.1%（基本 EPS 5.50×1,155 對 稅後淨利 6,424；Derived）")
add("sh26", "FY2026 加權稀釋股數（僅用於 EPS 顯示）", "M股", 1155, 1159, 1163, DE, f"9M26 稀釋 1,161（{Q3S} p.9）；Q4 因回購略降（假設 1,155）")
add("bb", "FY2027 起每年稀釋股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.015, 0.025, AS, "最高 100 億歐元回購至 2027-12-31（2026 前 9 月已回購約 42 億，Q3 statement p.3）；2028 起未公布，假設延續")
SC = {  # 情境專屬列（A 樂觀／B 基準／C 保守）
    "rho": ("使用者（席位）被代理替代造成的 ERP 計價基礎年縮減率（FY2028 起）", "比例/年", 0.01, 0.03, 0.06, AS, "無揭露；管理層稱代理使 Business AI 納入約三分之二雲端訂單（Q4 2025）與「客戶讓代理做原本使用者做的工作」（2026-07 法說，第三方轉述；Interested-party）；三情境以替代率分化（原則第 10 節第 46 條：有機制無證據者標假設）", ""),
    "gt0": ("每動作任務量 FY2028 年增", "比例", 1.4, 1.0, 0.5, AS, "無 SAP 揭露；SAP 稱 2026 年底超過 400 個自治套件代理（Interested-party，第三方轉述）；逐年以 gt_dec 衰減；三情境分化為假設", ""),
    "dp": ("每動作實現單價逐年變動（FY2028 起）", "比例/年", -0.03, -0.08, -0.15, AS, "SAP 管理層稱 AI 讓價格參照點「重設」並走向價值／成果計價（2026-07 法說，第三方轉述；Interested-party）；單價路徑為假設", ""),
    "ds": ("代理加深（＋）或繞過（−）記錄系統對 ERP 營收年增的額外影響（FY2028 起）", "百分點/年", 0.01, 0.0, -0.015, AS, "命題核心：代理以 SAP 為資料與權限來源（加深）或由外部模型繞過 ERP 介面（繞過）；無量化證據；基準 0", ""),
    "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}

for _k, _v in SETS.items():
    for _i, _row in enumerate(INP):
        if _row[0] == _k:
            INP[_i] = _row[:4] + ((datetime.date.fromisoformat(_v) if isinstance(_v, str) else _v),) + _row[5:]

ws = SH["In"]
ws["A1"] = "SAP 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 EUR M（百萬歐元），會計年度為曆年（FY2026＝2026-01-01～2026-12-31）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 A／B／C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
IR = {}
r = 4
for key, label, unit, lo, base, hi, tag, src, inc in INP:
    if key == "gs0":
        continue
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
for pre, key in (("rho", "scn_rho"), ("gt0", "scn_gt0"), ("dp", "scn_dp"), ("ds", "scn_ds"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1
IN_LAST = r


def I(key):
    return f"In!$E${IR[key]}"


import re as _re
FKEYS = []      # In 頁中由公式算出的列（{鍵} 換成同頁儲存格）
for _k, _r in IR.items():
    _v = ws.cell(_r, 5).value
    if isinstance(_v, str) and _v.startswith("="):
        ws.cell(_r, 5).value = _re.sub(r"\{(\w+)\}", lambda m: f"$E${IR[m.group(1)]}", _v)
        ws.cell(_r, 5).font = Font(); FKEYS.append(_k)


def _fp():
    return hashlib.sha256(json.dumps([(k, (ws.cell(IR[k], 5).value if not isinstance(ws.cell(IR[k], 5).value, datetime.date) else str(ws.cell(IR[k], 5).value))) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]


fp0 = _fp()

# ---------------------------------------------------------------- 年度欄位
YEARS = ["FY2023", "FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2023", "FY2024", "FY2025"]
LASTC = "L"
Q3S2 = "Q3 2026 statement"
# ---------------------------------------------------------------- Q 頁（法定申報歷史；每格一列出處）
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報的歷史數字（EUR M，每股為歐元）；會計年度為曆年（FY2025＝2025-01-01～2025-12-31）；FY2024、FY2023 取自 FY2025 20-F 比較欄（Qualtrics 已列為停止營運，口徑為重編後）。9M＝1–9 月累計。每列單一標記。"
Q["A2"] = "FY2023 Extension Suite 與 IaaS 未分列（未找到）。分部（附註 C.1）FY2024 與損益表有公司自述 1 百萬歐元四捨五入差，在「附註四捨五入差」列顯示。"
for j, h in enumerate(["指標", "FY2023", "FY2024", "FY2025", "9M25", "9M26", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
A5 = f"{F20} F-5 合併損益表"
A5b = "FY2023 欄：FY2023 20-F F-6（SEC 0001104659-24-029038）與 Integrated Report 五年摘要；Qualtrics 重編前後的差異未逐項核對"
SRC9 = f"9M 欄：{Q3S}"
nf = "未找到"
qdata = [
 ("erp", "Cloud ERP Suite 營收", [10626, 14165, 18119, 13258, 16662], "EUR M", "FY2024/25：20-F 營收分類附註（F-3x）；" + SRC9, D0),
 ("ext", "Extension Suite 營收", [nf, 2436, 2559, 1889, 2062], "EUR M", "同上", D0),
 ("iaas", "IaaS 營收", [nf, 540, 345, 266, 187], "EUR M", "同上", D0),
 ("cloud", "Cloud 營收（公司揭露）", [13664, 17141, 21023, 15413, 18911], "EUR M", A5 + "；" + SRC9, D0),
 ("lic", "Software licenses 營收", [1764, 1399, 990, 538, 395], "EUR M", A5 + "；" + SRC9, D0),
 ("sup", "Software support 營收", [11496, 11290, 10525, 7969, 7342], "EUR M", A5 + "；" + SRC9, D0),
 ("svc", "Services 營收", [4283, 4346, 4262, 3196, 3055], "EUR M", A5 + "；" + SRC9, D0),
 ("rev", "合併營收（公司揭露）", [31207, 34176, 36800, 27116, 29703], "EUR M", A5 + "；" + SRC9, D0),
 ("c_cloud", "Cost of cloud", [3884, 4660, 5480, 3912, 4867], "EUR M", A5 + "；" + SRC9, D0),
 ("c_ls", "Cost of software licenses and support", [1383, 1262, 1313, 909, 822], "EUR M", A5 + "；" + SRC9, D0),
 ("c_svc", "Cost of services", [3407, 3321, 3193, 2397, 2304], "EUR M", A5 + "；" + SRC9, D0),
 ("rd", "Research and development", [6324, 6514, 6633, 4935, 5411], "EUR M", A5 + "；" + SRC9, D0),
 ("sm", "Sales and marketing", [8828, 9090, 8879, 6576, 6738], "EUR M", A5 + "；" + SRC9, D0),
 ("ga", "General and administration", [1364, 1435, 1633, 1083, 1174], "EUR M", A5 + "；" + SRC9, D0),
 ("restr", "Restructuring", [215, 3144, 3, 0, 16], "EUR M", A5 + "；" + SRC9, D0),
 ("othop", "Other operating income／expense, net（費用為正）", [4, 85, 49, 27, 58], "EUR M", A5 + "；" + SRC9, D0),
 ("ebit", "IFRS 營業利益（公司揭露）", [5799, 4665, 9617, 7276, 8313], "EUR M", A5 + "；FY2025 20-F 數字 9,617 與 2026-01 新聞稿 9,830 不同（20-F 調整 Teradata 訴訟準備），本模型採 20-F；" + SRC9, D0),
 ("othno", "Other non-operating income／expense, net", [-3, -298, 118, 53, -39], "EUR M", A5 + "；" + SRC9, D0),
 ("fin_inc", "Finance income", [857, 1429, 1911, 1246, 1383], "EUR M", A5 + "；" + SRC9 + "（9M26 含股權證券利得 680）", D0),
 ("fin_cost", "Finance costs", [1313, 1031, 1377, 859, 902], "EUR M", A5 + "；" + SRC9, D0),
 ("ebt", "稅前利益（公司揭露）", [5341, 4764, 10270, 7715, 8755], "EUR M", A5 + "；" + SRC9, D0),
 ("tax", "所得稅", [1741, 1614, 2944, 2119, 2331], "EUR M", A5 + "；" + SRC9, D0),
 ("ni", "稅後淨利（合併，含非控制權益）", [3600, 3150, 7326, 5596, 6424], "EUR M", A5 + "；" + SRC9, D0),
 ("eps", "稀釋 EPS（歸屬母公司；EUR）", [3.08, 2.65, 6.10, 4.67, 5.48], "EUR", A5 + "；" + SRC9, D0),
 ("sh", "加權平均稀釋股數（M）", [1180, 1180, 1175, 1175, 1161], "M股", A5 + "；" + SRC9, D0),
 ("da", "折舊與攤銷", [1373, 1280, 1311, 986, 954], "EUR M", f"{F20} F-9 現金流量表；{SRC9} 現金流量表", D0),
 ("capex", "資本支出（PP&E 與無形資產購入）", [785, 797, 739, 559, 521], "EUR M", f"{F20} F-9；{SRC9}", D0),
 ("sbc", "股票薪酬（現金流量表加回；含現金結算）", [2220, 2385, 1695, 1379, 1227], "EUR M", f"{F20} F-9；{SRC9} p.21", D0),
 ("ocf", "營運現金流", [6134, 5207, 9156, 7859, 8586], "EUR M", f"{F20} F-9；{SRC9}（對照用）", D0),
 ("fcf", "自由現金流（公司定義：營運現金流減資本支出與租賃還本）", [5116, 4222, 8239, 7205, 7968], "EUR M", f"{F20}／{SRC9}（公司定義，對照用）", IP),
 ("ebit_ni", "Non-IFRS 營業利益（公司定義；加回股票薪酬等；對照用）", [6514, 8153, 10419, 7590, 8639], "EUR M", f"{F20}／{SRC9}（FY2023 定義可能不同，五年摘要註 2）", IP),
 ("seg_ats", "分部：Applications, Technology & Support（ATS）營收", [27359, 30248, 32847, nf, nf], "EUR M", f"{F20} 附註 C.1 F-35/36（FY2024 起 Services Sales 重編）；9M 分部 Q3 statement 摘要未取得", D0),
 ("seg_core", "分部：Core Services 營收", [3848, 3927, 3953, nf, nf], "EUR M", f"{F20} 附註 C.1", D0),
 ("seg_rnd", "附註四捨五入差（分部合計與損益表）", [0, 1, 0, nf, nf], "EUR M", f"{F20} 附註 C.2（FY2024 公司自述差 1）", D0),
 ("seg_int", "ATS 分部內的服務營收（訓練等）", [nf, 418, 309, nf, nf], "EUR M", f"{F20} 附註 C.1 F-36", D0),
]
for key, lab, vals, unit, src, tag in qdata:
    rr = 4 + len(QR); QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in enumerate(vals, 2):
        Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 7, unit); Q.cell(rr, 8, src); Q.cell(rr, 9, tag)
    Q.cell(rr, 10, "公司自報指標，非經審計之 non-IFRS 口徑" if tag == IP else "")
rr = 4 + len(QR)
QCHK = {}
for key, lab, fm in (("chk_rev", "核對：Cloud＋授權＋支援＋服務－合併營收（應為 0）", "={c}{cloud}+{c}{lic}+{c}{sup}+{c}{svc}-{c}{rev}"),
                     ("chk_cloud", "核對：Cloud ERP＋Extension＋IaaS－Cloud（應為 0；FY2023 未分列）", "={c}{erp}+{c}{ext}+{c}{iaas}-{c}{cloud}"),
                     ("chk_seg", "核對：ATS＋Core Services＋四捨五入差－合併營收（應為 0；9M 無分部）", "={c}{seg_ats}+{c}{seg_core}+{c}{seg_rnd}-{c}{rev}")):
    QCHK[key] = rr; Q.cell(rr, 1, lab)
    for j, col in enumerate("BCDEF", 2):
        if key == "chk_cloud" and col == "B": Q.cell(rr, j, "未找到"); continue
        if key == "chk_seg" and col in "EF": Q.cell(rr, j, "未找到"); continue
        Q.cell(rr, j, fm.format(c=col, **{k: QR[k] for k in QR}))
    rr += 1
QCHK["n1"] = rr
Q.cell(rr, 1, "註：重算營業利益（營收－三項成本－三項費用－重組－其他）與公司揭露營業利益相差 0 至 1 百萬歐元（公司四捨五入），不以平差處理；PL 頁歷史營業利益取公司揭露值。")


def QV(key, y):
    return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"


def Q9(key, which):  # which: 25 or 26
    return f"Q!${'E' if which == 25 else 'F'}${QR[key]}"


# ---------------------------------------------------------------- Q4E 頁（FY2026＝9M26 實績＋Q4 預估；三情境共用）
E4 = SH["Q4E"]
E4["A1"] = "Q4E 頁：FY2026E＝1–9 月實績（Q 頁）＋第四季預估。Q4 2025＝FY2025 減 9M25（Derived）；Q4 2026E 由 In 頁的年增率與成本率推算。三情境共用（情境分化自 FY2028 起）。EUR M。"
for j, h in enumerate(["項目", "Q4 2025（FY2025−9M25）", "Q4 2026E", "FY2026E（9M26＋Q4E）", "Q4E 驅動"], 1):
    E4.cell(3, j, h).font = BOLD
Q4R = {}
q4lines = [("erp", "Cloud ERP Suite", "erp_q4g"), ("ext", "Extension Suite", "ext_q4g"), ("iaas", "IaaS", "iaas_q4g"), ("cloud", "Cloud", None),
           ("lic", "Software licenses", "lic_q4g"), ("sup", "Software support", "sup_q4g"), ("svc", "Services", "svc_q4g"), ("rev", "合併營收", None),
           ("c_cloud", "Cost of cloud", None), ("c_ls", "Cost of licenses and support", None), ("c_svc", "Cost of services", None),
           ("opex", "R&D＋S&M＋G&A", None), ("oth_op", "重組＋其他營業費用（淨）", "oth26_q4"), ("ebit", "IFRS 營業利益（推算）", None),
           ("nonop", "稅前利益與營業利益之差（業外＋財務淨額）", "fin26_q4")]
for i, (k, lab, drv) in enumerate(q4lines):
    Q4R[k] = 4 + i; E4.cell(4 + i, 1, lab)
R4 = lambda k: Q4R[k]
for k, lab, drv in q4lines:
    r_ = Q4R[k]
    if k in ("erp", "ext", "iaas", "lic", "sup", "svc"):
        E4[f"B{r_}"] = f"=Q!$D${QR[k]}-Q!$E${QR[k]}"
        E4[f"C{r_}"] = f"=B{r_}*(1+{I(drv)})"
        E4[f"E{r_}"] = f"=\"Q4 年增 \"&TEXT({I(drv)},\"0%\")"
    elif k == "cloud":
        E4[f"B{r_}"] = f"=B{Q4R['erp']}+B{Q4R['ext']}+B{Q4R['iaas']}"; E4[f"C{r_}"] = f"=C{Q4R['erp']}+C{Q4R['ext']}+C{Q4R['iaas']}"
    elif k == "rev":
        E4[f"B{r_}"] = f"=B{Q4R['cloud']}+B{Q4R['lic']}+B{Q4R['sup']}+B{Q4R['svc']}"; E4[f"C{r_}"] = f"=C{Q4R['cloud']}+C{Q4R['lic']}+C{Q4R['sup']}+C{Q4R['svc']}"
    elif k == "c_cloud":
        E4[f"B{r_}"] = f"=Q!$D${QR[k]}-Q!$E${QR[k]}"; E4[f"C{r_}"] = f"=C{Q4R['cloud']}*{Q9('c_cloud',26)}/{Q9('cloud',26)}"; E4[f"E{r_}"] = "9M26 成本率持平"
    elif k == "c_ls":
        E4[f"B{r_}"] = f"=Q!$D${QR[k]}-Q!$E${QR[k]}"; E4[f"C{r_}"] = f"=(C{Q4R['lic']}+C{Q4R['sup']})*{Q9('c_ls',26)}/({Q9('lic',26)}+{Q9('sup',26)})"; E4[f"E{r_}"] = "9M26 成本率持平"
    elif k == "c_svc":
        E4[f"B{r_}"] = f"=Q!$D${QR[k]}-Q!$E${QR[k]}"; E4[f"C{r_}"] = f"=C{Q4R['svc']}*{Q9('c_svc',26)}/{Q9('svc',26)}"; E4[f"E{r_}"] = "9M26 成本率持平"
    elif k == "opex":
        E4[f"B{r_}"] = f"=(Q!$D${QR['rd']}+Q!$D${QR['sm']}+Q!$D${QR['ga']})-(Q!$E${QR['rd']}+Q!$E${QR['sm']}+Q!$E${QR['ga']})"
        E4[f"C{r_}"] = f"=B{r_}*(1+{I('opx_eta')}*(C{Q4R['rev']}/B{Q4R['rev']}-1))"; E4[f"E{r_}"] = "Q4 2025 費用 ×(1＋費用彈性 × Q4 營收年增)"
    elif k == "oth_op":
        E4[f"B{r_}"] = f"=(Q!$D${QR['restr']}+Q!$D${QR['othop']})-(Q!$E${QR['restr']}+Q!$E${QR['othop']})"; E4[f"C{r_}"] = f"={I(drv)}"; E4[f"E{r_}"] = "In 頁假設值"
    elif k == "ebit":
        E4[f"B{r_}"] = f"=B{Q4R['rev']}-B{Q4R['c_cloud']}-B{Q4R['c_ls']}-B{Q4R['c_svc']}-B{Q4R['opex']}-B{Q4R['oth_op']}"
        E4[f"C{r_}"] = f"=C{Q4R['rev']}-C{Q4R['c_cloud']}-C{Q4R['c_ls']}-C{Q4R['c_svc']}-C{Q4R['opex']}-C{Q4R['oth_op']}"
    elif k == "nonop":
        E4[f"B{r_}"] = f"=(Q!$D${QR['ebt']}-Q!$D${QR['ebit']})-(Q!$E${QR['ebt']}-Q!$E${QR['ebit']})"; E4[f"C{r_}"] = f"={I(drv)}"; E4[f"E{r_}"] = "In 頁假設值（不含股權證券損益）"
    # FY2026E 欄 D
    if k == "opex":
        E4[f"D{r_}"] = f"=({Q9('rd',26)}+{Q9('sm',26)}+{Q9('ga',26)})+C{r_}"
    elif k == "oth_op":
        E4[f"D{r_}"] = f"=({Q9('restr',26)}+{Q9('othop',26)})+C{r_}"
    elif k == "ebit":
        E4[f"D{r_}"] = f"=D{Q4R['rev']}-D{Q4R['c_cloud']}-D{Q4R['c_ls']}-D{Q4R['c_svc']}-D{Q4R['opex']}-D{Q4R['oth_op']}"
    elif k == "nonop":
        E4[f"D{r_}"] = f"=({Q9('ebt',26)}-{Q9('ebit',26)})+C{r_}"
    elif k in ("cloud", "rev"):
        E4[f"D{r_}"] = f"=D{Q4R['erp']}+D{Q4R['ext']}+D{Q4R['iaas']}" if k == "cloud" else f"=D{Q4R['cloud']}+D{Q4R['lic']}+D{Q4R['sup']}+D{Q4R['svc']}"
    else:
        E4[f"D{r_}"] = f"={Q9(k,26)}+C{r_}"
r_ = 4 + len(q4lines)
E4.cell(r_ + 1, 1, "註：Q4 2025 營收為 9,684（FY2025 36,800 減 9M25 27,116）；Q3 2026 單季營收 10,270、營業利益 2,930（Q3 statement）。")

# ---------------------------------------------------------------- Seg 頁（命題模組＋營收分部）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 S：記錄系統 × 代理取用費）：Cloud ERP Suite 沿「無代理替代的對照路徑」成長，情境分化自 FY2028 起：計價基礎中依使用者計價的部分（ex）被代理替代而縮減、"
           "並加上代理加深（＋）或繞過（−）記錄系統的額外增減；另有代理取用費增量營收（AI Units 計價；歸 Cloud）＝任務數 × 每動作實現單價；推論成本＝任務數 × 每動作 token × Tokenomics 市場價。")
S["A2"] = "FY2026 為 9M 實績加 Q4 預估（Q4E 頁），三情境相同。代理取用費增量與 AI 淨效果為本模型拆分（Assumed／Analogy），不是公司揭露；公司未揭露 AI 營收。變數名稱與 software_ai/unit_economics 一致。"
TOP = {}
tops = [("pf", "有效新鮮輸入價（US$／百萬 token；組合價，route＝1 時全 Luna）", "=IF({route}=1,{fL},{mL}*{fL}+{mT}*{fT}+{mS}*{fS})"),
        ("pc", "有效快取輸入價（US$／百萬 token）", "=IF({route}=1,{cL},{mL}*{cL}+{mT}*{cT}+{mS}*{cS})"),
        ("po", "有效輸出價（US$／百萬 token）", "=IF({route}=1,{oL},{mL}*{oL}+{mT}*{oT}+{mS}*{oS})"),
        ("cpa_usd", "每個計價動作的推論成本（US$；含 token 價格倍數 tk_pscale）", None),
        ("cpa", "每個計價動作的推論成本（EUR；FY2027 價格水準）", None),
        ("cpa_full", "對照：以模型商全成本計的每動作成本（EUR；IF_FullCostDefault_Sol VR200 基準，只作成本下限對照，不進模型）", None)]
for i, (k, lab, fm) in enumerate(tops):
    TOP[k] = 4 + i; S.cell(4 + i, 1, lab)
    if fm:
        S[f"C{4+i}"] = fm.format(route=I("route"), **{n: I("tkp_" + n) for n in ("fL", "cL", "oL", "fT", "cT", "oT", "fS", "cS", "oS")}, mL=I("mix_L"), mT=I("mix_T"), mS=I("mix_S"))
S[f"C{TOP['cpa_usd']}"] = f"={I('ctx_m')}*({I('tok_fresh')}*C{TOP['pf']}+{I('tok_cache')}*C{TOP['pc']}+{I('tok_dec')}*C{TOP['po']})/1000000*{I('tk_pscale')}"
S[f"C{TOP['cpa']}"] = f"=C{TOP['cpa_usd']}/{I('fx')}"
S[f"C{TOP['cpa_full']}"] = f"={I('ctx_m')}*({I('tok_fresh')}+{I('tok_cache')}+{I('tok_dec')})*{TKI['IF_FullCostDefault_Sol']['values']['VR200 NVL72']['基準']}/1000000/{I('fx')}"
SEGLAB = ["gcf", "tasks", "price", "agent", "erp_cf", "erp", "ext", "iaas", "cloud", "lic", "sup", "svc", "rev", "ats", "core", "eros", "incr", "inf", "net", "inf_full", "chk_cloud", "chk_rev", "chk_seg"]
LABS = {"gcf": "Cloud ERP Suite 對照路徑年增（無代理替代）", "tasks": "代理計價動作數（十億次）", "price": "每動作實現單價（EUR）", "agent": "代理取用費增量營收（命題子列；歸 Cloud）",
        "erp_cf": "Cloud ERP Suite：無 AI 替代的對照路徑", "erp": "Cloud ERP Suite", "ext": "Extension Suite", "iaas": "IaaS", "cloud": "Cloud", "lic": "Software licenses", "sup": "Software support", "svc": "Services",
        "rev": "合併營收", "ats": "Applications, Technology & Support（ATS）", "core": "Core Services", "eros": "AI 淨效果之一：ERP 營收侵蝕（對照路徑減實際）", "incr": "AI 淨效果之二：代理取用費增量",
        "inf": "AI 淨效果之三：推論成本（Tokenomics 市場價）", "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）", "inf_full": "對照：以模型商全成本計的推論成本（只作成本下限對照，不進模型）",
        "chk_cloud": "檢查：ERP＋Extension＋IaaS＋代理取用費－Cloud", "chk_rev": "檢查：Cloud＋授權＋支援＋服務－合併營收", "chk_seg": "檢查：ATS＋Core Services－合併營收"}
SR = {}
SEG0 = 14
for si, s in enumerate("ABC"):
    r0 = SEG0 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：使用者替代低、代理加深、任務量與單價佳','B':'基準','C':'保守：使用者替代高、代理繞過、任務量與單價差'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "EUR M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1); yi = YEARS.index(y)
        R = lambda k: f"{c}{rows[k]}"
        P = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            for k in ("erp", "ext", "iaas", "cloud", "lic", "sup", "svc", "rev"):
                S[R(k)] = f"={QV(k, y)}"
            S[R("ats")] = f"={QV('seg_ats', y)}"; S[R("core")] = f"={QV('seg_core', y)}"
            for k in ("agent", "tasks", "price", "erp_cf", "gcf"):
                S[R(k)] = "未找到" if k in ("agent", "tasks", "price") else (f"={R('erp')}" if k == "erp_cf" else None)
            S[R("chk_cloud")] = 0 if y == "FY2023" else f"={R('erp')}+{R('ext')}+{R('iaas')}-{R('cloud')}"
            S[R("chk_rev")] = f"={R('cloud')}+{R('lic')}+{R('sup')}+{R('svc')}-{R('rev')}"
            S[R("chk_seg")] = f"={R('ats')}+{R('core')}+{QV('seg_rnd', y)}-{R('rev')}"
            continue
        if y == "FY2026":
            for k in ("erp", "ext", "iaas", "lic", "sup", "svc"):
                S[R(k)] = f"=Q4E!$D${Q4R[k]}"
            S[R("erp_cf")] = f"={R('erp')}"; S[R("agent")] = 0; S[R("tasks")] = 0; S[R("price")] = "—"; S[R("inf")] = 0; S[R("inf_full")] = 0
            S[R("gcf")] = f"={R('erp')}/{P('erp')}-1"
        else:
            n = yi - 4
            if y == "FY2027":
                S[R("gcf")] = f"={I('g_cf27')}"
                S[R("erp_cf")] = f"={P('erp_cf')}*(1+{R('gcf')})"; S[R("erp")] = f"={R('erp_cf')}"
                S[R("sup")] = f"={P('sup')}*(1+{I('s27')})"
                S[R("price")] = f"={I('p0')}*{I('tk_pscale')}^{I('link_pass')}"
                S[R("agent")] = f"={I('ag27')}"; S[R("tasks")] = f"={R('agent')}/({R('price')}*1000)"
            else:
                S[R("gcf")] = f"={P('gcf')}*{I('gc_dec')}"
                S[R("erp_cf")] = f"={P('erp_cf')}*(1+{R('gcf')})"
                S[R("erp")] = f"={P('erp')}*(1+{R('gcf')}+{I('ds_'+s)}-{I('ex')}*{I('rho_'+s)})"
                S[R("sup")] = f"={P('sup')}*(1+{I('s27')}-{I('s_acc')}*{n})"
                S[R("price")] = f"={P('price')}*(1+{I('dp_'+s)})"
                S[R("tasks")] = f"={P('tasks')}*(1+{I('gt0_'+s)}*{I('gt_dec')}^{n-1})"
                S[R("agent")] = f"={R('tasks')}*{R('price')}*1000"
            S[R("ext")] = f"={P('ext')}*(1+{I('gx')}*{I('gc_dec')}^{n})"
            S[R("iaas")] = f"={P('iaas')}*(1+{I('gi')})"
            S[R("lic")] = f"={P('lic')}*(1+{I('l_g')})"
            S[R("svc")] = f"={P('svc')}*(1+{I('g_svc')})"
            S[R("inf")] = f"={R('tasks')}*$C${TOP['cpa']}*(1+{I('pd_tok')})^{n}*1000"
            S[R("inf_full")] = f"={R('tasks')}*$C${TOP['cpa_full']}*1000"
        S[R("cloud")] = f"={R('erp')}+{R('ext')}+{R('iaas')}+{R('agent')}"
        S[R("rev")] = f"={R('cloud')}+{R('lic')}+{R('sup')}+{R('svc')}"
        S[R("ats")] = f"={R('cloud')}+{R('lic')}+{R('sup')}+{R('svc')}*{I('svc_ats')}"
        S[R("core")] = f"={R('svc')}*(1-{I('svc_ats')})"
        S[R("incr")] = f"={R('agent')}"
        S[R("eros")] = f"={R('erp_cf')}-{R('erp')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("chk_cloud")] = f"={R('erp')}+{R('ext')}+{R('iaas')}+{R('agent')}-{R('cloud')}"
        S[R("chk_rev")] = f"={R('cloud')}+{R('lic')}+{R('sup')}+{R('svc')}-{R('rev')}"
        S[R("chk_seg")] = f"={R('ats')}+{R('core')}-{R('rev')}"
SEG_END = SEG0 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：Tokenomics 價格兩欄：(1) 軟體公司向模型商購買的市場價（Luna／Terra／Sol 三層公開價，組合比例為 Analogy）進模型；(2) 全成本（IF_FullCostDefault_Sol）只列為成本下限對照。每動作 token 數取 Tokenomics 工作負載（任務向量第 1 欄＝一般聊天基準）乘 ctx_m 倍（Assumed）；SAP 未揭露每動作 token。")

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = ("損益表（IFRS；公司的 non-IFRS 口徑加回股票薪酬等，不是 GAAP 也不是本模型預測對象）：官方營運分部為 Applications, Technology & Support（ATS）與 Core Services 兩個；"
           "營收列另列公司揭露的營收類別（Cloud 及其三條產品線、Software licenses、Software support、Services），命題子列為代理取用費增量（歸 Cloud）。")
P["A2"] = "FY2023A–FY2025A 取自 Q 頁；FY2026E＝9M26 實績加 Q4 預估（Q4E 頁）；FY2027E–FY2032E 為情境預測。金額 EUR M，EPS 為歐元。IFRS 18 自 2027-01-01 起適用，可能改變損益表分類，本模型未調整。"
PLB = ["rev", "c_cloud", "inf", "c_ls", "c_svc", "cogs", "gp", "opex", "oth_op", "ebit", "da", "capex", "lease", "nopat", "dwc", "fcff", "sbc", "fcf_u", "oth", "fcf_cf", "fcfl", "ebt", "taxx", "ni", "nci", "shs", "eps"]
PLL = {"rev": "營收", "c_cloud": "Cost of cloud（不含代理推論）", "inf": "代理推論成本（併入 Cost of cloud 的增量）", "c_ls": "Cost of software licenses and support", "c_svc": "Cost of services",
       "cogs": "營業成本", "gp": "毛利", "opex": "營業費用（R&D＋S&M＋G&A）", "oth_op": "重組與其他營業費用（淨）", "ebit": "營業利益（IFRS）", "da": "折舊與攤銷", "capex": "資本支出", "lease": "新增租賃（以租賃本金還款代理）",
       "nopat": "NOPAT（營業利益×(1−稅率)；股票薪酬不加回）", "dwc": "營運資金增加（負值＝流入）", "fcff": "無槓桿自由現金流 FCFF", "sbc": "股票薪酬",
       "fcf_u": "無槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬；對照用）", "oth": "業外與財務收益淨額", "fcf_cf": "有槓桿公司口徑自由現金流（FCFF＋股票薪酬＋稅後業外淨額；對照用）",
       "fcfl": "收支關卡用：FCFF＋稅後業外淨額－股利", "ebt": "稅前利益", "taxx": "所得稅", "ni": "稅後淨利（合併）", "nci": "非控制權益", "shs": "加權稀釋股數（M）", "eps": "稀釋 EPS（歸屬母公司；EUR）"}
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
        p = chr(ord(c) - 1); yi = YEARS.index(y)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("rev")] = f"={QV('rev', y)}"
            P[R("c_cloud")] = f"={QV('c_cloud', y)}"; P[R("inf")] = 0; P[R("c_ls")] = f"={QV('c_ls', y)}"; P[R("c_svc")] = f"={QV('c_svc', y)}"
            P[R("cogs")] = f"={R('c_cloud')}+{R('inf')}+{R('c_ls')}+{R('c_svc')}"; P[R("gp")] = f"={R('rev')}-{R('cogs')}"
            P[R("opex")] = f"={QV('rd', y)}+{QV('sm', y)}+{QV('ga', y)}"; P[R("oth_op")] = f"={QV('restr', y)}+{QV('othop', y)}"
            P[R("ebit")] = f"={QV('ebit', y)}"
            P[R("da")] = f"={QV('da', y)}"; P[R("capex")] = f"={QV('capex', y)}"; P[R("sbc")] = f"={QV('sbc', y)}"
            P[R("ebt")] = f"={QV('ebt', y)}"; P[R("taxx")] = f"={QV('tax', y)}"; P[R("ni")] = f"={QV('ni', y)}"
            P[R("eps")] = f"={QV('eps', y)}"; P[R("shs")] = f"={QV('sh', y)}"; P[R("oth")] = f"={R('ebt')}-{R('ebit')}"
            P[R("nci")] = "未找到"
            continue
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"; P[R("inf")] = f"=Seg!{c}{sr['inf']}"
        if y == "FY2026":
            P[R("c_cloud")] = f"=Q4E!$D${Q4R['c_cloud']}"; P[R("c_ls")] = f"=Q4E!$D${Q4R['c_ls']}"; P[R("c_svc")] = f"=Q4E!$D${Q4R['c_svc']}"
            P[R("opex")] = f"=Q4E!$D${Q4R['opex']}"; P[R("oth_op")] = f"=Q4E!$D${Q4R['oth_op']}"
            P[R("oth")] = f"=Q4E!$D${Q4R['nonop']}"
            P[R("taxx")] = f"={Q9('tax',26)}+({R('ebt')}-{Q9('ebt',26)})*{I('tax')}"
            P[R("shs")] = f"={I('sh26')}"
        else:
            sg = f"Seg!{p}{sr['cloud']}-Seg!{p}{sr['agent']}"
            P[R("c_cloud")] = f"=(Seg!{c}{sr['cloud']}-Seg!{c}{sr['agent']})*({Pv('c_cloud')}/({sg})+{I('cc_dr')})"
            P[R("c_ls")] = f"=(Seg!{c}{sr['lic']}+Seg!{c}{sr['sup']})*({Pv('c_ls')}/(Seg!{p}{sr['lic']}+Seg!{p}{sr['sup']})+{I('ls_dr')})"
            P[R("c_svc")] = f"=Seg!{c}{sr['svc']}*({Pv('c_svc')}/Seg!{p}{sr['svc']}+{I('sv_dr')})"
            P[R("opex")] = f"={Pv('opex')}*(1+{I('opx_eta')}*({R('rev')}/{Pv('rev')}-1))"
            P[R("oth_op")] = f"={I('oth_run')}"
            if y == "FY2027":      # 公司指引：總成本費用年增＝營收年增的 80–90%；營業費用為殘差（v0.3；原式用 opx_eta，隱含約 81%，貼近最樂觀的一端）
                P[R("opex")] = f"=({Pv('cogs')}+{Pv('opex')}+{Pv('oth_op')})*(1+{I('exp_ratio27')}*({R('rev')}/{Pv('rev')}-1))-{R('cogs')}-{R('oth_op')}"
            P[R("oth")] = f"={I('oth_run_n')}"
            P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
            P[R("shs")] = f"={Pv('shs')}*(1-{I('bb')})"
        P[R("cogs")] = f"={R('c_cloud')}+{R('inf')}+{R('c_ls')}+{R('c_svc')}"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}-{R('oth_op')}"
        P[R("da")] = f"={R('rev')}*{I('da_pct')}"; P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"; P[R("lease")] = f"={R('rev')}*{I('lease_pct')}"
        P[R("nopat")] = f"={R('ebit')}*(1-{I('tax')})"
        P[R("dwc")] = f"=-{I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('lease')}-{R('dwc')}"
        P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        P[R("fcf_u")] = f"={R('fcff')}+{R('sbc')}"
        P[R("fcf_cf")] = f"={R('fcf_u')}+{R('oth')}*(1-{I('tax')})"
        P[R("fcfl")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{I('sh_out')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = f"={R('ni')}*{I('nci_pct')}"
        P[R("eps")] = f"=({R('ni')}-{R('nci')})/{R('shs')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（IFRS 稀釋，歐元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（IFRS；EUR M，EPS 為歐元；情境 B）：FY2023A–FY2025A 實績、FY2026E（9M 實績＋Q4 預估）、FY2027E–FY2032E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2023" else "未找到"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}+{ref('oth_op')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（IFRS 稀釋，歐元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2023" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "營業利益與稅後淨利為 IFRS 口徑：FY2024 含重組 3,144（含 Qualtrics 以外部分）；FY2026E 稅前利益含 1–9 月股權證券利得 680（不再預測）；歷史 EPS 為歸屬母公司。公司 non-IFRS 營業利益（加回股票薪酬等）FY2025 為 10,419，本模型不預測，只在 Recon 對照。")
P.cell(23, 1, "分部營收（情境 B；官方營運分部＋營收類別與產品線）").font = BOLD
assert STR["營收年增率"] == 7, "In 頁 g_own 引用 PL 第 7 列"
SEGP = {"Applications, Technology & Support（ATS）": "ats", "Core Services": "core", "營收合計（兩個營運分部合計）": "rev", "Cloud": "cloud", "Cloud ERP Suite": "erp", "Extension Suite": "ext", "IaaS": "iaas",
        "代理取用費增量（命題子列；歸 Cloud）": "agent", "Software licenses": "lic", "Software support": "sup", "Services": "svc"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收（含附註四捨五入差；三情境）")
P.cell(CK + 1, 1, "檢查：Cloud 三產品線＋代理取用費 − Cloud（三情境）")
P.cell(CK + 2, 1, "檢查：營收類別（Cloud、授權、支援、服務）合計 − 合併營收（三情境）")
P.cell(CK + 3, 1, "檢查：營收類別合計 − 公司揭露合併營收（歷史年度；實績期）")
P.cell(CK + 4, 1, "檢查：營業利益 − (毛利 − 營業費用 − 重組與其他)（預測期）")
for y, c in YC.items():
    P[f"{c}{CK}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk_seg']})" for s in "ABC") + ")"
    P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk_cloud']})" for s in "ABC") + ")"
    P[f"{c}{CK+2}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk_rev']})" for s in "ABC") + ")"
    if y in HIST:
        P[f"{c}{CK+3}"] = f"=ABS({c}{SPR['Cloud']}+{c}{SPR['Software licenses']}+{c}{SPR['Software support']}+{c}{SPR['Services']}-{QV('rev', y)})"
        P[f"{c}{CK+4}"] = 0
    else:
        P[f"{c}{CK+3}"] = 0
        P[f"{c}{CK+4}"] = "=MAX(" + ",".join(f"ABS(PL!{c}{PR[s]['ebit']}-({c}{PR[s]['gp']}-{c}{PR[s]['opex']}-{c}{PR[s]['oth_op']}))" for s in "ABC") + ")"
CHK_ROWS = (CK, CK + 4)

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：明確期 FY2026E 剩餘期間（評價日至 2026-12-31）～FY2032E；永續價值 ＝ NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。評價日＝股價基準日。三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄，不讀敏感度欄）。FY2026E 只計評價日之後的一小段（計入比例＝(2026-12-31−評價日)÷365）。"
DR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * 9
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(["fcff", "frac", "t", "df", "pv"])}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in YEARS[3:]:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(["fcff", "frac", "t", "df", "pv"], ["FCFF", "計入比例（FY2026 只計評價日之後）", "折現時點（年）", "折現因子", "現值"]):
        Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in YEARS[3:]:
        Dp[f"{YC[y]}{DR[s]['fcff']}"] = f"=PL!{YC[y]}{PR[s]['fcff']}"

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_b", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "cash_roll", "ndebt", "pensv", "netcash", "nci", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "rv", "psm", "ps_eq", "ps_nci", "psc12", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "peerh", "pp1", "pp2", "pp3", "pp4", "pp5", "pp_med", "pp_n", "pp_own", "pp_ratio", "pp_own_hist", "pp_rev", "sp7", "dh", "d_sbc", "d_lev", "d_rel", "d_mult", "d_tot", "uh", "u_dcf", "u_comp", "u_adj", "u_tot",
         "sp8", "sbh", "sb_pvx", "sb_tvpv", "sb_ev", "sb_eq", "sb_vps0", "sb_dcf12", "sb_tp", "sb_up", "sb_tpw"]
for i, k in enumerate(vrows): VR[k] = 1 + i
FRAC = f"((DATE(2026,12,31)-{I('px_date')})/365)"
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P／S 主腿：同業中位 P／S × rel_mult × 目標日 TTM 營收 ÷ 基本流通股數；市值型倍數，不另扣非控制權益）以 50／50 加權；本模型不另設 P／FCF 對照腿（SAP 的自由現金流與同業的股票薪酬口徑不一致）。目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "口徑一致：PS／PSG 歷史相對值已內含本公司與同業的利潤率差，主腿用 P／S。同業為 CRM、NOW、WDAY、ADBE、INTU 五家（美國 GAAP、美元；SAP 為 IFRS、歐元；P／S 為無單位比值，匯率不影響）；價格日 " + PPD + "（逾期 " + str(PP["n_stale"]) + " 家，標示）；HUBS 因價格過舊且客群為中小企業而排除。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


vrow("px", "現價（EUR；Xetra）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
wr = lambda s: I("tp_w" + s)
vrow("dcf_tp", "DCF 目標價（情境加權；EUR）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P／S 主腿；情境加權；EUR）", f"={wr('A')}*C{VR['psc12']}+{wr('B')}*D{VR['psc12']}+{wr('C')}*E{VR['psc12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；EUR）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
vrow("val_rec", "估值評等（依上檔空間五級；未套收支關卡）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
vrow("gate", "收支關卡（FY2027–FY2031 自由現金流扣股利合計；EUR M；情境 A／B／C）", None, *(f"=SUM(PL!G{PR[s_]['fcfl']}:K{PR[s_]['fcfl']})" for s_ in "ABC"))
vrow("gate_b", "入不敷出判定用（情境 B 收支合計；EUR M）", f"=D{VR['gate']}")
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate_b"]}>=0,"通過（FY2027–FY2031 自由現金流扣股利合計為正）","不通過（資金缺口，不得買進）")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（EUR M；現價×評價股數）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "財務負債（EUR M；含租賃）", f"={I('debt')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-09-30 資產負債表；EUR M）").font = BOLD
vrow("cashx", "現金＋其他流動金融資產×計入比例＋其他非流動金融資產×計入比例", f"={I('cash')}+{I('fin_cur')}*{I('fin_cur_hc')}+{I('fin_nc')}*{I('fin_nc_hc')}")
vrow("cash_roll", "＋資產負債表日（2026-09-30）到評價日的自由現金流（FY2026E FCFF 按日數；同期買回未揭露，股數與現金都未動）", f"=PL!F{PR['B']['fcff']}*({I('px_date')}-DATE(2026,9,30))/365")
vrow("ndebt", "財務負債（流動＋非流動；含 IFRS 16 租賃負債）", f"={I('debt')}")
vrow("pensv", "退休金淨負債（稅後）", f"={I('pens')}*(1-{I('tax')})")
vrow("netcash", "淨現金（評價日；負值＝淨債務）", f"=B{VR['cashx']}+B{VR['cash_roll']}-B{VR['ndebt']}-B{VR['pensv']}")
vrow("nci", "非控制權益（2026-09-30 帳面；EUR M）", f"={I('nci_bs')}")
vrow("sh", "評價股數（M）＝推算流通股數＋預計歸屬 Move／LTI 單位", f"={I('sh_out')}+{I('rsu_vest')}")
vrow("dps", "期間股利（EUR/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!F{pvr}:L{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=PL!L{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!L{pvr+1}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"=MAX({col}{VR['ev']},0)+$B${VR['netcash']}-$B${VR['nci']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    V[f"{col}{VR['rv']}"] = f"={FRAC}*PL!F{PR[s]['rev']}+(1-{FRAC})*PL!G{PR[s]['rev']}"
    V[f"{col}{VR['psm']}"] = f"={I('ps_peer')}*{I('cm_adj')}"
    V[f"{col}{VR['ps_eq']}"] = f"={col}{VR['rv']}*{col}{VR['psm']}"
    V[f"{col}{VR['ps_nci']}"] = f"={I('sh_out')}"      # v0.3：同業市值以基本股數計，還原每股也用基本股數；市值型倍數已反映少數股權，不另扣
    V[f"{col}{VR['psc12']}"] = f"={col}{VR['ps_eq']}/{col}{VR['ps_nci']}"
vrow("pvx", "明確期 FCFF 現值（EUR M）"); vrow("tvpv", "永續價值現值（EUR M）"); vrow("ev", "企業價值 EV（EUR M）"); vrow("eq", "股權價值（EV 下限 0＋淨現金−非控制權益；EUR M；G9 第 1 條，EV 原始讀數見上列）")
vrow("vps0", "每股價值（評價日；EUR）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；EUR）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（目標日 TTM 營收 × 同業中位 P／S × rel_mult）").font = BOLD
vrow("rv", "目標日 TTM 營收（FY2026E 與 FY2027E 按日數加權；EUR M）")
vrow("psm", "套用倍數（同業中位 P／S，價格日 " + PPD + "，分母期間 TTM；× rel_mult）")
vrow("ps_eq", "P／S 股權價值（目標日；EUR M）"); vrow("ps_nci", "÷ 基本流通股數（M）"); vrow("psc12", "Comparable 情境目標價（P／S 主腿；EUR）")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
for col, nm in zip("CDE", "ABC"): V[f"{col}{VR['wa']}"] = f"={wr(nm)}"
V.cell(VR["wa"], 1, "情境權重 A／B／C")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；EUR）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['psc12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["peerh"], 1, "同業 P／S（TTM；市值÷最新 TTM 營收；家數 5，少於 8 不做迴歸）").font = BOLD
for j, h in enumerate(["P／S", "市值（百萬，原幣）", "TTM 營收（百萬，原幣）", "價格日", "幣別", "逾期（相對現價日超過 2 個交易日）"], 2):
    V.cell(VR["peerh"], j, h).font = BOLD
pcsv = {r["代號"]: r for r in PPCSV}
for i, tk_ in enumerate(["NOW", "INTU", "CRM", "WDAY", "ADBE"]):
    r_ = VR[f"pp{i+1}"]; rw = pcsv[tk_]
    V.cell(r_, 1, tk_)
    V.cell(r_, 3, float(rw["市值（百萬，幣別同左）"])).font = BLUE; V.cell(r_, 4, float(rw["最新 TTM 營收（百萬）"])).font = BLUE
    V.cell(r_, 2, f"=C{r_}/D{r_}")
    V.cell(r_, 5, datetime.date.fromisoformat(rw["價格日"])).number_format = "yyyy-mm-dd"; V.cell(r_, 5).font = BLUE
    V.cell(r_, 6, rw["幣別"])
    V.cell(r_, 7, f'=IF(NETWORKDAYS(E{r_},{I("px_date")})-1>2,"逾期","")')
vrow("pp_med", "同業中位數 P／S（TTM）", f"=MEDIAN(B{VR['pp1']}:B{VR['pp5']})")
vrow("pp_n", "家數", f"=COUNT(B{VR['pp1']}:B{VR['pp5']})")
r_ = VR["pp_own"]; V.cell(r_, 1, "SAP 自身 P／S（" + PXS + "；市值＝Xetra 收盤×推算流通股數；TTM 營收 EUR）")
V.cell(r_, 3, f"={I('px')}*{I('sh_out')}"); V.cell(r_, 4, 39387).font = BLUE
V.cell(r_, 2, f"=C{r_}/D{r_}"); V.cell(r_, 5, PXD).number_format = "yyyy-mm-dd"; V.cell(r_, 6, "EUR")
vrow("pp_ratio", "SAP 現行 P／S ÷ 同業中位數", f"=B{VR['pp_own']}/B{VR['pp_med']}")
vrow("pp_own_hist", "對照：資料庫歷史相對 P／S 中位（本公司÷同業；PS 讀數）", f"={I('rel_ps')}")
vrow("pp_rev", "隱含重估（rel_mult ÷ 現行相對值 − 1；現行相對值＝SAP 現行 P／S ÷ 同業中位；負值＝Comparable 假設相對位置自現行回到歷史）", f"={I('cm_adj')}/B{VR['pp_ratio']}-1")
V[f"B{VR['pp_rev']}"].number_format = "0.0%"
V.cell(VR["dh"], 1, "DCF 與 Comparable 的落差分解（情境 B；EUR／股；公式）").font = BOLD
vrow("d_sbc", "股票薪酬口徑：DCF 不加回股票薪酬；加回版 DCF 較高（同業 P／S 倍數以不扣股票薪酬的營收市值為基礎，口徑較接近加回版）", f"=D{VR['sb_dcf12']}-D{VR['dcf12']}")
vrow("d_lev", "淨現金與非控制權益：DCF 加淨現金減 NCI；P／S 市值法已內含於倍數（此處為 DCF 中該項的反向）", f"=-(B{VR['netcash']}-B{VR['nci']})*(1+B{VR['ke']})/B{VR['sh']}")
vrow("d_rel", "相對倍數調整：rel_mult 使 Comparable 高於或低於同業原始倍數（Comparable − Comparable÷rel_mult）", f"=D{VR['psc12']}*(1-1/{I('cm_adj')})")
vrow("d_mult", "倍數與口徑殘差（同業原始 P／S 倍數相對加回版 DCF；含利潤率差、成長差、折現與兩法股數口徑差）", f"=D{VR['psc12']}-D{VR['dcf12']}-B{VR['d_sbc']}-B{VR['d_lev']}-B{VR['d_rel']}")
vrow("d_tot", "落差合計（Comparable 目標價 − DCF 目標價；情境 B）", f"=D{VR['psc12']}-D{VR['dcf12']}")
V.cell(VR["sbh"], 1, "DCF（股票薪酬加回）讀數：只作對照，不進加權目標價（工作單 G5 第 3 條）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbh']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]
    V[f"{col}{VR['sb_pvx']}"] = f"={col}{VR['pvx']}+SUMPRODUCT(PL!F{PR[s_]['sbc']}:L{PR[s_]['sbc']},DCF!F{DR[s_]['frac']}:L{DR[s_]['frac']},DCF!F{DR[s_]['df']}:L{DR[s_]['df']})"
    V[f"{col}{VR['sb_tvpv']}"] = f"=(PL!L{PR[s_]['nopat']}+PL!L{PR[s_]['sbc']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!L{DR[s_]['pv']+1}"
    V[f"{col}{VR['sb_ev']}"] = f"={col}{VR['sb_pvx']}+{col}{VR['sb_tvpv']}"
    V[f"{col}{VR['sb_eq']}"] = f"=MAX({col}{VR['sb_ev']},0)+$B${VR['netcash']}-$B${VR['nci']}"
    V[f"{col}{VR['sb_vps0']}"] = f"={col}{VR['sb_eq']}/$B${VR['sh']}"
    V[f"{col}{VR['sb_dcf12']}"] = f"={col}{VR['sb_vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
V.cell(VR["sb_pvx"], 1, "加回後明確期現值（FCFF＋股票薪酬；EUR M）"); V.cell(VR["sb_tvpv"], 1, "加回後永續價值現值（(NOPAT＋股票薪酬)×(1−g÷RONIC)；EUR M）")
V.cell(VR["sb_ev"], 1, "加回後企業價值（EUR M）"); V.cell(VR["sb_eq"], 1, "加回後股權價值（EV 下限 0；EUR M）"); V.cell(VR["sb_vps0"], 1, "加回後每股價值（評價日；EUR；股數未計股票薪酬稀釋）")
V.cell(VR["sb_dcf12"], 1, "加回後 DCF 情境目標價（12 個月後；EUR）")
vrow("sb_tp", "DCF（股票薪酬加回）目標價（情境加權；EUR；不進加權目標價）", f"={wr('A')}*C{VR['sb_dcf12']}+{wr('B')}*D{VR['sb_dcf12']}+{wr('C')}*E{VR['sb_dcf12']}")
vrow("sb_up", "DCF（股票薪酬加回）目標價相對現價", f"=B{VR['sb_tp']}/B{VR['px']}-1")
vrow("sb_tpw", "對照：以加回版 DCF 取代 DCF 的加權目標價（EUR；僅對照）", f"={I('w_dcf')}*B{VR['sb_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
V.cell(VR["uh"], 1, "上檔空間三段歸因（原則第 47 條；加權上檔空間＝三項合計）").font = BOLD
vrow("u_dcf", "DCF 貢獻（DCF 目標價權重 ×（DCF 目標價 ÷ 現價 − 1））", f"={I('w_dcf')}*(B{VR['dcf_tp']}/B{VR['px']}-1)")
C0 = f"(B{VR['comp_tp']}/{I('cm_adj')})"
vrow("u_comp", "未調整 Comparable 貢獻（rel_mult＝1 的 Comparable）", f"=(1-{I('w_dcf')})*({C0}/B{VR['px']}-1)")
vrow("u_adj", "相對倍數調整貢獻（rel_mult − 1 的部分；基準為歷史相對倍數）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}-{C0})/B{VR['px']}")
vrow("u_tot", "加權上檔空間（檢查：等於上列三項合計）", f"=B{VR['u_dcf']}+B{VR['u_comp']}+B{VR['u_adj']}")
# DCF 頁公式補完
for s in "ABC":
    d = DR[s]
    for y in YEARS[3:]:
        c = YC[y]; i = YEARS.index(y) - 3
        if i == 0:
            Dp[f"{c}{d['frac']}"] = f"={FRAC}"
            Dp[f"{c}{d['t']}"] = f"={c}{d['frac']}/2"
        else:
            Dp[f"{c}{d['frac']}"] = 1
            Dp[f"{c}{d['t']}"] = f"=$F{d['frac']}+{i-1}+0.5"
        Dp[f"{c}{d['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{d['t']}"
        Dp[f"{c}{d['pv']}"] = f"={c}{d['fcff']}*{c}{d['frac']}*{c}{d['df']}"
    Dp.cell(d["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年）"); Dp[f"L{d['pv']+1}"] = f"=$F{d['frac']}+6"
    Dp.cell(d["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊−資本支出−新增租賃−營運資金增加）−FCFF（應為 0）")
    for y in YEARS[3:]:
        c = YC[y]
        Dp[f"{c}{d['pv']+2}"] = f"={c}{d['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['lease']}-PL!{c}{PR[s]['dwc']})"

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 rf、ERP 與永續成長率案例）。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；EUR）"), ("px", "現價（EUR）"), ("gap", "現價與 DCF 每股價值之差（股權價值；EUR M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（EUR M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（EUR M）"), ("ev_imp", "現價隱含的企業價值（EUR M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("ps_imp", "現價隱含的 P／S 倍數（現價市值÷目標日 TTM 營收，情境 B）"), ("ps_peer", "同業中位數 P／S（TTM）"), ("ps", "分部加總：不適用（本模型 Comparable 以 P／S 主腿，不做分部 EV／S 加總）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in YEARS[3:])
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!L{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!L{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!L{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}+Val!B{VR['nci']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['ps_imp']}"] = f"=Val!B{VR['emkt']}/Val!D{VR['rv']}"
RD[f"B{RV['ps_peer']}"] = f"=Val!B{VR['pp_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異。公司指引為固定匯率（constant currency）。"
RCR = {}
CONS = os.path.join(_HERE, "data", "consensus_sap.json")
cons = json.load(open(CONS, encoding="utf-8")) if os.path.exists(CONS) else {}
cg = lambda k: cons.get(k, nf)
rec_rows = [
 ("h1", "1. 合併層：FY2026（9M 實績＋Q4 預估；三情境相同）", None),
 ("cloud26", "Cloud 營收（EUR M）", (f"=PL!F{SPR['Cloud']}", 25800, 26200, cg("cloud26"), "公司 2026 指引（固定匯率；Q3 statement p.4；Q3 更新為傾向區間上緣）；本模型為歐元帳面，匯率影響未調整")),
 ("cs26", "Cloud 與 Software 營收（Cloud＋授權＋支援；EUR M）", (f"=PL!F{SPR['Cloud']}+PL!F{SPR['Software licenses']}+PL!F{SPR['Software support']}", 36300, 36800, cg("cs26"), "公司 2026 指引（固定匯率）；同上")),
 ("rev26", "合併營收（EUR M）", (f"=PL!F{STR['營收']}", nf, nf, cg("rev26"), "公司稱 2026 總營收成長與 2025（+10.6%）相近；未給金額；共識見右欄（SAP 官網彙整，2026-11-10，20 位）")),
 ("ebit26", "IFRS 營業利益（EUR M）vs 公司 non-IFRS 營業利益指引", (f"=PL!F{STR['營業利益']}", 11800, 12200, cg("ebit26"), "口徑不同，不判定：指引為 non-IFRS 營業利益（加回股票薪酬等；9M26 non-IFRS 8,639 對 IFRS 8,313，差 326）；本模型為 IFRS")),
 ("fcf26", "自由現金流（EUR M；本模型取 FCFF＋股票薪酬）", (f"=PL!F{PR['B']['fcf_u']}", 10000, 10000, nf, "公司指引約 100 億歐元（歐元帳面）；公司 FCF 為營運現金流減資本支出與租賃還本，與本模型 FCFF＋股票薪酬口徑不同，只作量級對照")),
 ("tax26", "稅率", (f"={I('tax')}", 0.29, 0.29, nf, "公司 non-IFRS 稅率指引約 29%；IFRS 有效稅率 9M26 為 26.6%；本模型取 28%")),
 ("h2", "2. 共識", None),
 ("c1", "FY2026 EPS 共識（EUR；non-IFRS adjusted，口徑不同不判定）", (f"=PL!F{STR['EPS（IFRS 稀釋，歐元）']}", None, None, cg("eps26"), cg("c1_note") if cons else "未找到")),
 ("c2", "FY2027 營收共識（EUR M）", (f"=PL!G{STR['營收']}", None, None, cg("rev27"), cg("c2_note") if cons else "未找到")),
 ("c2e", "FY2027 營業利益：本模型 IFRS 對共識 non-IFRS（EUR M）", (f"=PL!G{STR['營業利益']}", None, None, cg("ebit27"), cg("ebit27_note") if cons else "未找到")),
 ("c3", "賣方平均目標價與家數", (f"=Val!B{VR['tp']}", None, None, cg("tp"), cg("c3_note") if cons else "未找到；StockAnalysis ETR 統計頁（2026-10-23 價格日）列 29 位分析師平均目標價 236.90 歐元，頁面檢查日 2026-10-26，過舊，不採用為對照")),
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
Rc.cell(r + 2, 1, "同業 P／S 為 CRM、NOW、WDAY、ADBE、INTU（%s 收盤，%s；逾期 %d 家）；P／S＝市值÷最新 TTM 營收，部分同業 TTM 為上一個已公布季（資料檔標註 CRM 的 TTM 可能落後一季，WDAY、INTU 的季末為推定）；" % (PPD, PPF, PP["n_stale"]) + "同業為美國 GAAP、美元，SAP 為 IFRS、歐元，P／S 為比值。未取得 NTM 口徑倍數（原則第 10 節第 7 條），以 TTM 倍數代理。")
Rc.cell(r + 3, 1, "4. 最新已公布季為 Q3 2026（2026-10-21 公布）；Q4 2026 預計 2027-01 下旬公布。本版 FY2026 為 9M 實績加 Q4 預估（Q4E 頁）。")
Rc.cell(r + 4, 1, "5. 公司未揭露：AI 營收、AI Units 歐元單價、代理動作量、每動作 token 數、Cloud ERP Suite 內依使用者計價的占比：未找到，皆為 Assumed／Analogy。")
Rc.cell(r + 5, 1, "6. 未找到清單：見 research_sap.md 第 9 節；另 Blume β 兩個讀數同屬單一資料商、其他金融資產與財務負債的構成、季末流通股數、公司債有效利率、賣方共識明細（視本版取得情況）。")
Rc.cell(r + 7, 1, "7. 其他對照與註記").font = BOLD
Rc.cell(r + 8, 1, "FY2025 IFRS 營業利益：2026-01 新聞稿 9,830、20-F 9,617（Teradata 訴訟準備調整）；本模型一律採 20-F。FY2025 與以前年度為 Qualtrics 停止營運後的重編口徑。")
Rc.cell(r + 9, 1, "股數：流通股數為 2025-12-31 的 1,167.6M 減 2026 年回購推算（In 頁 sh_out，Derived；季末實際股數未揭露）；若以 Q3 加權基本股數 1,150M 計，目標價約低 0.4%。")
RCR["dom_h"] = r + 11
Rc.cell(r + 11, 1, "8. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): Rc.cell(r + 12, j, h).font = BOLD
kq = json.load(open(KREQ, encoding="utf-8")) if KREQ else None
for i_, row_ in enumerate(kq["rows"] if kq else []):
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): Rc.cell(r + 13 + i_, j, v)
    Rc.cell(r + 13 + i_, 1, row_["label"])
if kq: Rc.cell(r + 13 + len(kq["rows"]), 1, "反解結果對應輸入指紋 " + str(kq["fingerprint"]) + "；" + ("與本檔一致" if kq["fingerprint"] == fp0 else "與本檔不一致（過期，須重跑）"))
nk = len(kq["rows"] if kq else [])
Rc.cell(r + 13 + nk + 2, 1, "9. DCF 股票薪酬加回對照（不進加權目標價）").font = BOLD
Rc.cell(r + 13 + nk + 3, 1, f'="DCF（股票薪酬加回）每股價值（評價日）：情境 A／B／C＝"&TEXT(Val!C{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!D{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!E{VR["sb_vps0"]},"0.00")&" 歐元；不加回＝"&TEXT(Val!C{VR["vps0"]},"0.00")&"／"&TEXT(Val!D{VR["vps0"]},"0.00")&"／"&TEXT(Val!E{VR["vps0"]},"0.00")&" 歐元"')
Rc.cell(r + 13 + nk + 4, 1, f'="DCF（股票薪酬加回）目標價（情境加權）"&TEXT(Val!B{VR["sb_tp"]},"0.00")&" 歐元，相對現價 "&TEXT(Val!B{VR["sb_up"]},"0.0%")&"；不加回 DCF 目標價 "&TEXT(Val!B{VR["dcf_tp"]},"0.00")&" 歐元；差額來自股票薪酬占營收約 4%（SAP 的 non-IFRS 口徑本身即把股票薪酬加回）。"')

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。另列價格與成本聯動、相對倍數單讀數等組合案例。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon）本模型不適用（軟體公司不持有算力）。"
fp = fp0
BUILD_ID = f"sap-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（歐元）", "投資建議"], 1):
    Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskTok*、IF_Price*_Luna／Terra／Sol、IF_FullCostDefault_Sol（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", "software_ai/sap/data/research_sap.md、facts_sap.csv"),
            ("公司申報", "SAP Quarterly Statement Q1／Q2／Q3 2026（6-K 附件 99.1；Q3＝2026-10-21，SEC 0001104659-26-118617）；Form 20-F FY2025（SEC 0001104659-26-020058）；FY2023 20-F；Integrated Report 2025 五年摘要；SAP AI plans and pricing 頁"),
            ("同業倍數", "software_ai/data/relmult_hist/out/%s（來源檔 peer_ps.d/%s/sap.csv；價格＝%s 收盤，股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv）；歷史相對倍數 software_ai/data/relmult_hist/out/sap.json（方法 %s）" % (PPF, PX.DATE, PXF, PX.DATE, RM_METHOD)),
            ("市場資料", "SAP 現價與匯率：software_ai/data/px/%s（SAP_DE 法蘭克福，%s；資料檔備註為報價中繼資料的最近成交價；FX_EURUSD）；無風險利率：software_ai/data/market_params_%s.json（德國 10 年期，%s，非官方收盤）" % (PXF, PXS, PX.DATE, MP["tag"])),
            ("本版事前驗證", "未做")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = (f'="SAP 個股模型 v{VER}｜市場輸入截止 "&TEXT({I("data_date")},"yyyy-mm-dd")&"（最新已公布季 Q3 2026，截至 2026-09-30）｜成品日 "&TEXT({I("build_date")},"yyyy-mm-dd")&"｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
SBr = SR["B"]
Rm["A3"] = (f'="命題：SAP 正把既有 ERP 客戶搬到雲端，Cloud ERP Suite 年增近三成，帶動情境 B 營收年增由 FY2026E 的 "&TEXT(PL!F{STR["營收年增率"]},"0.0%")&" 到 FY2027E 的 "&TEXT(PL!G{STR["營收年增率"]},"0.0%")&"；"'
            f'&"公司指引 2027 年成本費用增速只有營收增速的八到九成，IFRS 營業利益率由 "&TEXT(PL!F{STR["營業利益率"]},"0.0%")&" 升到 FY2032E 的 "&TEXT(PL!L{STR["營業利益率"]},"0.0%")&"。"'
            f'&"現價的 P／S 已是同業中位的 "&TEXT(Val!B{VR["pp_ratio"]},"0.00")&" 倍，高於自身近五年最高的 "&TEXT({I("rel_max")},"0.00")&" 倍，好消息大多已在股價裡，所以評等為"&{VB("rec")}&"。"'
            f'&"代理侵蝕按使用者計價的 ERP 是假設，影響小：情境 B 的 FY2032 AI 淨效果 "&TEXT(Seg!L{SBr["net"]}/1000,"0.00")&" 十億歐元，占當年營收 "&TEXT(-Seg!L{SBr["net"]}/PL!L{STR["營收"]},"0.0%")&"。"')
Rm["A4"] = "命題的可證偽指標：current cloud backlog 年增（2026-09-30 為 +26% 固定匯率）、Cloud ERP Suite 年增、每動作推論成本占實現單價的比例、Business AI 納入新雲端訂單的比例；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在 Cloud ERP Suite 計價基礎替代率落在情境 A 到 C 區間、推論成本取 Tokenomics 市場價且不降價、同業 P／S 與 SAP 的歷史相對倍數不變的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("val_rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 歐元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 歐元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&" 收盤）；DCF "&TEXT({VB("dcf_tp")},"0.00")&" 歐元、Comparable "&TEXT({VB("comp_tp")},"0.00")&" 歐元。"')
Rm["A6"] = (f'="一、評等最依賴相對倍數係數 "&TEXT({I("cm_adj")},"0.00")&"（借用 SAP 自己的歷史折溢價，不是公司數據）：改用過去四季成長比的 "&TEXT({I("rel_ttm")},"0.00")&"，加權目標價為 "&TEXT({VB("tp")}-(1-{I("w_dcf")})*{VB("comp_tp")}*(1-{I("rel_ttm")}/{I("cm_adj")}),"0")&" 歐元；係數降到 "&TEXT({I("cm_adj")}*(0.75*{VB("px")}-{I("w_dcf")}*{VB("dcf_tp")})/((1-{I("w_dcf")})*{VB("comp_tp")}),"0.00")&" 以下才會變成放空。"'
            f'&"DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 歐元；情境 B 落差 "&TEXT({VB("d_tot")},"0.0")&" 歐元＝股票薪酬口徑 "&TEXT({VB("d_sbc")},"0.0")&"、淨現金與非控制權益 "&TEXT({VB("d_lev")},"0.0")&"、相對倍數調整 "&TEXT({VB("d_rel")},"0.0")&"、倍數與口徑殘差 "&TEXT({VB("d_mult")},"0.0")&"。"')
Rm["A7"] = (f'="二、FY2026E Cloud 營收 "&TEXT(PL!F{SPR["Cloud"]}/1000,"0.0")&" 十億歐元，公司指引 "&TEXT(Recon!C{RCR["cloud26"]}/1000,"0.0")&" 至 "&TEXT(Recon!D{RCR["cloud26"]}/1000,"0.0")&" 十億歐元（固定匯率；Recon）；情境 B FY2027E 營收 "&TEXT(PL!G{STR["營收"]}/1000,"0.0")&" 十億歐元，其中代理取用費約 "&TEXT(Seg!G{SBr["agent"]},"0")&" 百萬歐元（Assumed；公司未揭露 AI 營收）。"')
Rm["A8"] = (f'="三、每動作推論成本（Tokenomics 市場價）占實現單價 "&TEXT(Seg!C{TOP["cpa"]}/Seg!G{SBr["price"]},"0%")&"；以模型商全成本計僅約 "&TEXT(Seg!C{TOP["cpa_full"]}/Seg!G{SBr["price"]},"0%")&"（只作下限對照）；FY2027 推論成本約 "&TEXT(Seg!G{SBr["inf"]},"0")&" 百萬歐元。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"；現價隱含 P／S "&TEXT(RevDCF!B{RV["ps_imp"]},"0.0")&" 倍，同業中位 "&TEXT(RevDCF!B{RV["ps_peer"]},"0.0")&" 倍。"')
Rm["A10"] = (f'="五、上檔空間 "&TEXT({VB("u_tot")},"0.0%")&"＝DCF 貢獻 "&TEXT({VB("u_dcf")},"0.0%")&"＋未調整 Comparable 貢獻 "&TEXT({VB("u_comp")},"0.0%")&"＋相對倍數調整貢獻 "&TEXT({VB("u_adj")},"0.0%")&"；相對倍數 rel_mult＝"&TEXT({I("cm_adj")},"0.00")&"（PS 歷史讀數與未來 12 個月 PSG 讀數的幾何平均，夾在自身歷史區間，Derived；PS 讀數 "&TEXT({I("rel_ps")},"0.00")&"、PSG 讀數 "&TEXT({I("rel_psgn")},"0.00")&"，分歧大是因為 SAP 的成長已由低於同業轉為高於同業；過去四季成長比版 "&TEXT({I("rel_ttm")},"0.00")&" 列為 Sens 案）；SAP 現行 P／S 為同業的 "&TEXT(Val!B{VR["pp_ratio"]},"0.00")&" 倍，rel_mult 隱含重估 "&TEXT({VB("pp_rev")},"0.0%")&"；同業中位 P／S "&TEXT({I("ps_peer")},"0.00")&"，SAP 現行 "&TEXT(Val!B{VR["pp_own"]},"0.00")&"。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="SAP："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 歐元（上檔 "&TEXT({VB("up")},"0.0%")&"）；DCF 高於同業倍數法；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方營運分部為 Applications, Technology & Support 與 Core Services 兩個；營收列取公司揭露的營收類別（Cloud 及其三條產品線、授權、支援、服務），不另造分部。"
Rm["A16"] = "命題子列（代理取用費增量、ERP 侵蝕）為本模型拆分（Assumed／Analogy），不是公司揭露；公司未揭露 AI 營收、AI Units 歐元單價與代理動作量。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照，不自行估 token 價格；每動作 token 與模型組合為 Analogy，待 AI供應鏈 登錄。"
Rm["A19"] = (f'="DCF（股票薪酬加回）每股價值（情境 B，評價日）"&TEXT({VB("sb_vps0","D")},"0.00")&" 歐元、目標價（情境加權）"&TEXT({VB("sb_tp")},"0.00")&" 歐元（相對現價 "&TEXT({VB("sb_up")},"0.0%")&"），不加回的 DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 歐元；僅作對照，不進加權目標價。"')
Rm["A18"] = "未做事項：事前驗證（本版跳過）；三層基準協調（Coord、C0、兩讀數）不適用：非 Siliconomics 覆蓋；Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照不適用：SAP 不自建算力於本模型範圍；SAP 官方 non-IFRS 絕對數預測：未找到（FY2027 賣方共識已取自 SAP 官網彙整，見 Recon）。"
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率日期 "&TEXT({I("rf_date")},"yyyy-mm-dd")&IF(NETWORKDAYS({I("rf_date")},{I("px_date")})-1>2,"（逾期）","")&"；同業 P／S 價格日 "&TEXT(MIN(Val!E{VR["pp1"]}:E{VR["pp5"]}),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Val!E{VR["pp1"]}:E{VR["pp5"]}),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!G{VR["pp1"]}:G{VR["pp5"]},"逾期")&" 家；同業 TTM 營收為各家上一個已公布季。"')
Rm["A22"] = (f'="失效條件（可觀察）：會讓看法轉弱的是 current cloud backlog 年增（固定匯率）低於 "&TEXT({I("crpo_g")}-0.05,"0%")&"（2026-09-30 為 26%）；Cloud ERP Suite 單季年增降至 20% 以下；Business AI 納入新雲端訂單比例（Q4 2025 約三分之二）下降；每動作推論成本占單價超過本頁基準 "&TEXT(Seg!C{TOP["cpa"]}/Seg!G{SBr["price"]},"0%")&" 的兩倍；2027 年總成本費用增速達營收增速的九成以上。會讓看法轉強：FY2027 指引營收成長高於 "&TEXT(PL!G7,"0%")&"、成本費用增速落在八成。"')
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("依使用者計價的 ERP 基礎被代理替代", "是", "ex × rho 三情境", "current cloud backlog、Cloud ERP Suite 年增、使用者數"), ("推論成本侵蝕毛利", "是", "Tokenomics 市場價與每動作 token", "Cost of cloud 毛利率（9M26 74.3%）"),
         ("定價模式轉變（AI Units、成果計價）", "部分", "以每動作單價與其年變動代理", "AI Units 單價與 Premium AI 採用率"),
         ("支援營收加速下滑與授權終止", "是", "s27、s_acc、l_g", "Software support 年增（9M26 −8%）"), ("回購、Teradata 訴訟與併購（TechWolf、Pigment 未交割）", "部分", "回購只影響股數；訴訟已計入 FY2025 20-F；TechWolf 未建模；Pigment 於 2026-12-22 公告獨家協商，金額未揭露、預計 2027 上半年完成，未建模", "季末股數、現金流")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Q4E、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "g_cf27、gc_dec、ex、rho_A／B／C、ds_A／B／C、ag27、p0、gt0_A／B／C、dp_A／B／C、gt_dec、tok_*、ctx_m、mix_*、tkp_*、route、tk_pscale、link_pass、pd_tok、fx", "Cloud ERP Suite、代理取用費、推論成本、AI 淨效果", "計價基礎 × 替代率 → ERP 侵蝕；動作數 × 單價 → 代理取用費；動作數 × token × 市場價 → 推論成本"),
      ("PL", "exp_ratio27、opx_eta、cc_dr、ls_dr、sv_dr、da_pct、capex_pct、lease_pct、wc_k、tax、oth_run、oth_run_n、sbc_pct", "毛利、營業利益、FCFF、淨利、EPS", "營收 − 成本 − 費用 → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、ps_peer、淨現金相關", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業 P／S × 相對倍數 × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.3（2026-12-24）：FY2027 總成本費用改依公司指引（營收增速的 85%）；明確期扣新增租賃；相對倍數係數改用未來 12 個月成長比並夾在自身歷史區間；同業法改除以基本股數、不扣非控制權益；股權投資與流動金融資產依 20-F 明細計入；命題與失效條件改寫。v0.2（2026-12-03）G14：市場輸入改讀共用資料檔（現價與匯率讀 px.py、rf、同業現價 P/S、歷史相對倍數方法 v2；日期見 In 頁）；終值折現量測為最後預測年度年底，未改；截至 2026-12-02 無新季度實績；v0.1（2026-11-29）首版，2026-11-30 同版修正（rel_mult 方法 v2、非控制權益 513、績效型股票獎酬說明）；未做事前驗證。"

# ---------------------------------------------------------------- 樣式與輸出
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJKL": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$L$5")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "TOP": TOP, "Q4R": Q4R}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
