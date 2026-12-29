#!/usr/bin/env python3
"""Omnicom 個股模型 v0.3（原型 L＋A：按人力計價的服務費＋按媒體量計價的自營媒體與商務；命題＋五大業務線營收 → 損益表 → FCFF DCF＋P/S Comparable）。
用法：python3 build_omnicom.py <raw.xlsx> [--sens data/sens_v03_20261229.json] [--rowmap rowmap.json] [--rev data/rev_solve_v03.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字），寫死的輸入值由 data/inputs/in.csv 擁有。LibreOffice 重算後才有快取值。本版未做事前驗證。
樣板：software_ai/accenture（原型 L）；媒體量一腿參照 software_ai/cyberagent 與 software_ai/unit_economics 的 A 原型。
"""
import datetime, hashlib, importlib.util, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1]
def arg(name): return sys.argv[sys.argv.index(name) + 1] if name in sys.argv else None
SENS, ROWMAP, REVS = arg("--sens"), arg("--rowmap"), arg("--rev")
SETS = {}
for i, a in enumerate(sys.argv):
    if a == "--set":
        k, v = sys.argv[i + 1].split("=", 1); SETS[k] = float(v)
VER, VDATE = "0.3", os.environ.get("VDATE", "20261229")
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC = PX.close("OMC"), PX.rf("US")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"])
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_omnicom.json" % PX.DATE
PP = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PPC = PP["companies"]["omnicom"]["groups"]["all"]
RM = json.load(open(os.path.join(DATA, "relmult_hist", "out", "omnicom.json"), encoding="utf-8"))
# 歷史相對倍數：序列已建立，但有效點未達 12 點（valid_points.meets_12＝false）時，依規格第 1 節與第 2 節第 6 條用退路值 1.00 並列承重輸入（Assumed）；
# 讀數只作參考。2026-12-19 依獨立核對，專案預設：RM_OK 看 meets_12，不看 geo_base 有沒有值（geo_base 1.00 是退路值，不是推導值）。
RM_VP = RM.get("valid_points") or {}
RM_OK = bool(RM_VP.get("meets_12")) and RM.get("geo_base") is not None
IPG_Q = "2025-12-31"   # IPG 於 2025-11-26 併入：這一季起市值含換股新股、TTM 營收只部分含 IPG，相對值失真
RM_PTS = [(p["q"], p["rel"]) for p in RM["groups"]["all"]["ps_series"] if p.get("rel") is not None]
RM_PRE = sorted(v for q, v in RM_PTS if q < IPG_Q)
RM_PRE_MED = (RM_PRE[len(RM_PRE) // 2] + RM_PRE[(len(RM_PRE) - 1) // 2]) / 2 if RM_PRE else None
RM_IPGPT = next((v for q, v in RM_PTS if q == IPG_Q), None)
RM_PSR = RM.get("ps_reading")
RM_NPS = RM_VP.get("ps", 0)
# v0.2（2026-12-24）：1.00 只是「點數不足」的退路值，不是量測。本公司是季報、20 季都有值；同業 WPP、Publicis、Havas 只有半年報，
# 同業中位因此只在 6 月底與 12 月底算得出來，10 點＝5 年內全部的半年點，涵蓋期間已滿 5 年，加長等待也湊不到 12 點。
# 同一組公司、同樣 10 點，Publicis 的模型依「只出半年報的公司看涵蓋期間」採用讀數；這裡用同一個判準。
# IPG 2025-11-26 併入後，市值含換股新股、報告 TTM 營收只含部分 IPG，2025-12 與 2026-06 兩點失真；
# 分母改用公司自編的 OMC＋IPG 合併營收（備考）重算，才與併購前（單獨 OMC 市值 ÷ 單獨 OMC 營收）同口徑。
PF_TTM = {   # 季末 → [(期間, 百萬美元)…]：2025 年為 OMC＋IPG 合併（公司自編算術加總），2026 年為報告數
    "2025-12-31": [("2025 前三季合併", 19096.5), ("2025 Q4 合併", 7228.5)],
    "2026-06-30": [("2025 Q3 合併", 6531.1), ("2025 Q4 合併", 7228.5), ("2026 Q1 報告", 6242.9), ("2026 Q2 報告", 6562.5)]}
PF_SRC = "8-K 2026-10-22 Q3 2026 法說簡報（SEC 0000029989-26-000024）p.28（2025 Q3 合併 6,531.1、前三季 19,096.5）、p.32（2026 Q1 6,242.9、Q2 6,562.5）、p.33（2025 Q4 合併 7,228.5）"
import csv as _csv
_CAP = {r_["季末日（對齊日曆季末）"]: float(r_["市值（百萬）"]) for r_ in _csv.DictReader(open(os.path.join(DATA, "relmult_hist", "OMC.csv"), encoding="utf-8-sig"))}
_PM = {p["q"]: p["peer_median"] for p in RM["groups"]["all"]["ps_series"]}
RM_FIX = [(q, v, (_CAP[q] / sum(x for _, x in PF_TTM[q]) / _PM[q]) if q in PF_TTM else v) for q, v in RM_PTS]   # (季末, 資料庫值, 更正值)
_s2 = sorted(x[2] for x in RM_FIX)
RM_FIXMED = (_s2[len(_s2) // 2] + _s2[(len(_s2) - 1) // 2]) / 2
RM_SPAN = (datetime.date.fromisoformat(RM_FIX[-1][0]) - datetime.date.fromisoformat(RM_FIX[0][0])).days / 365.25 + 0.5   # 首尾間隔＋最後一個半年期
RM_USE = RM_OK or RM_SPAN >= 4.9
RM_BASE = round(RM_FIXMED, 4) if RM_USE else 1.0
RM_LO = 1.0
RM_HI = round(max(_s2), 2)
RM_TXT = ("資料庫 PS 有效點 %d 點（同業 WPP、Publicis、Havas 只有半年報，中位數只在 6 月底與 12 月底算得出來），涵蓋 %.1f 年；%s 一點資料庫值 %.2f，因市值含 IPG 換股、營收只含 IPG 一個月而失真，"
          "2025-12 與 2026-06 兩點改用 OMC＋IPG 合併營收重算後，%d 點中位 %.2f（%.2f–%.2f）；只看併購前 %d 點中位 %.2f；規格 12 點門檻的退路值為 1.00" % (
          RM_NPS, RM_SPAN, IPG_Q[:7], RM_IPGPT or float("nan"), len(_s2), RM_FIXMED, _s2[0], _s2[-1], len(RM_PRE), RM_PRE_MED or float("nan")))
RM_METHOD = (RM.get("method_version") or "v2").split("（")[0]
OWN_REL = PP["companies"]["omnicom"]["own_ps"] / PPC["peer_median_ps"]
# 備考 TTM：報告 TTM（2026 前三季 19,228.2＋2025 Q4 報告 5,528.8，後者只含 IPG 一個月）換成 2025 Q4 合併報告 7,228.5；OWN_REL_PF 在 In 頁 r4c_25 讀入後計算
PXS = PXD.isoformat()
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]


def task_cost(tier):  # 每成功任務推論成本（Task 5：長程代理，人類 8 小時）＝每次嘗試成本 ÷ 成功率
    g = lambda n: TKI[n]["values"]
    f, c, d = (g(k)[4] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"))
    return (f * g(f"IF_PriceFresh_{tier}") + c * g(f"IF_PriceCached_{tier}") + d * g(f"IF_PriceOut_{tier}")) / 1e6 / g(f"IF_TaskSucc_{tier}")[4]


CPS = {t: task_cost(t) for t in ("Terra", "Sol", "Astra")}
TLEN = TKI["IF_TaskLen"]["values"][4]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
K25 = "10-K FY2025（SEC 0000029989-26-000006，申報 2026-02-20）https://www.sec.gov/Archives/edgar/data/29989/000002998926000006/omc-20251231.htm"
Q10Q = "10-Q 2026 Q3（截至 2026-09-30；SEC 0000029989-26-000026，申報 2026-10-23）https://www.sec.gov/Archives/edgar/data/29989/000002998926000026/omc-20260930.htm"
Q3PR = "8-K 2026-10-22 Q3 2026 財報新聞稿 Ex.99.1（SEC 0000029989-26-000024，a2026q3earningsrelease.htm）"
Q3IP = "8-K 2026-10-22 Q3 2026 法說簡報 Ex.99.2（SEC 0000029989-26-000024，a2026q3investorpresentat.htm）"
Q4IP = "8-K 2026-02-18 Q4 2025 法說簡報 Ex.99.2（SEC 0000029989-26-000002，a2025q4investorpresentat.htm）"
RES = "software_ai/omnicom/data/research_omnicom.md、facts_omnicom.csv"
CS = "StockAnalysis 預測頁 https://stockanalysis.com/stocks/omc/forecast/（S&P Global 共識；頁面更新 2026-10-26，Q3 財報後）"
INP = []

# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if tag == IP and not inc: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s（Yahoo Finance 日線收盤，未還原股利；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤）" % PXS, "US$/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 OMC（Yahoo Finance 日線收盤；單一來源）" % PXF)
add("bs_date", "資產負債表日（2026 Q3 季底）", "日期", None, datetime.date(2026, 9, 30), None, D0, Q10Q + " 資產負債表")
add("sh_basic", "普通股流通股數（2026-10-20）", "M股", None, 272.847, None, D0, Q10Q + " 封面：2026-10-20 流通 272,847,468 股（ASR 已於 2026-05 結算，另收 7.5M 股）")
add("prsu", "未分配績效限制股單位 PRSU（2025-12-31）", "M股", None, 0.356, None, D0, K25 + " 股份獎酬附註：PRSU 356,057 單位；限制股 3,388,711 股已發行、含在流通股內，不重複計入")
add("opt_n", "流通在外員工認股權（2025-12-31；含 IPG 轉換 86,000）", "M股", None, 8.828, None, D0, K25 + " 股份獎酬附註：Options outstanding 8,828,208，加權履約價 75.82 美元")
add("opt_k", "認股權加權平均履約價", "US$/股", None, 75.82, None, D0, K25 + " 股份獎酬附註")
add("cash", "現金及約當現金（2026-09-30；季節性低點）", "US$M", None, 3796.4, None, D0, Q10Q + " 資產負債表（2025-12-31 為 6,881.1；營運資金在第四季回流）")
add("debt", "債務本金（2026-09-30；優先票據面額 10,182.6＋短期借款 60.5＋融資租賃 104.5；不含營業租賃）", "US$M", None, 10347.6, None, D0, Q10Q + " Note 6 Long-Term Debt, Gross 10,182.6（帳面 9,957.8，未攤銷折價 185.3 與發行成本 39.5）＋Short-term debt 60.5；依 DCF 標準規格 3a 用本金；Q3 簡報 Total Debt, Gross 10,243.1 相符；融資租賃 104.5：10-K 2025 Note 17（2025-12-31，最近一次揭露）")
add("eqinv", "權益法投資（56.7）與有價股權證券（0.9）（2026-09-30）", "US$M", None, 57.6, None, D0, Q10Q + " 資產負債表與 Note 15；損益不在 FCFF 內，以帳面值計入")
add("nci", "非控制權益（375.1）＋可贖回非控制權益（266.9）（2026-09-30）", "US$M", None, 642.0, None, D0, Q10Q + " 資產負債表；帳面值，只作對照：DCF 改按獲利占比扣（見 nci_mode）；Comparable 不扣（市值型 P/S 已只屬母公司股東）")
add("nci_mode", "DCF 非控制權益扣法（1＝占合併淨利的比例 nci_pct × 整個股權價值；0＝扣帳面 nci）", "開關", None, 1, None, DE, "少數股東拿走的獲利是永續的；帳面 642 只約其年化淨利 70 的 9 倍，低於同一個 DCF 給全公司的倍數；software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 8 條")
add("pens", "確定給付退休金短絀（2025-12-31）", "US$M", None, 263.2, None, D0, K25 + " Note 12：Funded status (263.2)；最近一次揭露為年底")
add("pemp", "離職後給付負債（2025-12-31）", "US$M", None, 143.5, None, D0, K25 + " Note 12：Postemployment Arrangements Funded status (143.5)")
add("sevl", "未付遣散與終止合約負債（2026-09-30）", "US$M", None, 229.5, None, D0, Q10Q + " Note 10：遣散 186.5＋終止合約及其他 43.0；已在損益認列、尚未付現")
add("dvp", "已宣告、資產負債表日未付的普通股股利（2026 Q3）", "US$M", None, 219.0, None, DE, Q10Q + "：第三季宣告 219.0；前三季現金股利 703.3 約等於前三次宣告額合計，研判第三季股利在 9-30 後支付")
add("dv4x", "2026 Q4 股利除息日", "日期", None, datetime.date(2026, 12, 18), None, D0, "公司 2026-12-03 公告（https://finviz.com/news/430039/omnicom-declares-dividend 轉載新聞稿）：登記日 2026-12-18，美股現行制度除息日＝登記日；2027-01-08 發放")
add("dv4", "2026 Q4 每股股利（現價日已除息、尚未發放時自股權橋扣除）", "US$/股", None, 0.80, None, D0, "公司 2026-12-03 公告（https://finviz.com/news/430039/omnicom-declares-dividend 轉載新聞稿）：每股 0.80 美元，2027-01-08 發放給 2026-12-18 登記的股東；現價日之後買進的人領不到，股權價值從 2026-09-30 資產負債表起算，尚未扣到")
add("earno", "或有對價（併購尾款；2026-09-30）", "US$M", None, 266.7, None, D0, Q10Q + " Note 15 公允價值表 Contingent purchase price obligations 266.7（2025-12-31 為 214.9）；過去併購的未付價款，與 Publicis 模型同樣列類債務；FY2027 起每年併購現金（acq_run）的依據不含這類付款，不重複")
add("dlk", "類債務項目計入股權橋的比例（退休金短絀、離職後給付、遣散負債〔稅後〕、未付股利與或有對價）", "比例", 0.0, 1.0, 1.0, AS, "各項皆已認列、預期以現金支付；低案 0＝不扣（v0.1 的做法）")
add("dps", "每股股利（年；2026 Q3 宣告 0.80×4）", "US$/股", None, 3.20, None, D0, Q3PR + " Dividends Declared Per Common Share 0.80（2025 Q3 為 0.70）")
add("rf_date", "無風險利率基準日", "日期", None, RFD, None, D0, "software_ai/data/market_params_%s.json（px.rf(\"US\")；全批統一，G14）" % PX.DATE)
add("rf", "無風險利率（10 年美債）", "比例", 0.045, RFC["value"], 0.055, RFC["tag"], "software_ai/data/market_params_%s.json：%s；第二來源：%s" % (PX.DATE, RFC["source"], RFC["second_source"]))
add("beta_raw", "Beta（Blume 調整後用；兩來源 0.69／0.70）", "—", 0.6, 0.69, 1.0, D0, "Fox Business OMC 報價頁 Key Data Beta 0.69（頁面更新 2026-12-18；期間定義未載明）；第二來源 StockAnalysis 統計頁 Beta (5Y) 0.70（https://stockanalysis.com/stocks/omc/statistics/，頁面更新 2026-10-26）；兩者相差 0.01，基準取 0.69")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前債務信用利差（相對 rf）", "比例", 0.005, 0.009, 0.015, AS, "票面利率 0.8%–5.4%，美元 2033–2036 年新票據 5.0%–5.3%（10-Q Note 6，Verified）；以利差假設（BBB+ 級）")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("tax", "稅率（NOPAT 與損益）", "比例", 0.24, 0.255, 0.27, AS, "2026 前三季 GAAP 有效稅率 26.0%、調整後 25.7%（Q3 簡報 p.31）；Q3 單季 24.3% 含不確定稅務和解；基準 25.5%")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("cm_adj", "Comparable 倍數調整係數（本公司對同業中位數的歷史相對倍數；rel_mult 基準）", "倍", RM_LO, RM_BASE, RM_HI, DE if RM_USE else AS,
    "software_ai/data/relmult_hist/out/omnicom.json（方法 %s）與 OMC.csv 市值：%s。備考營收來源：%s。低案 1.00＝規格退路值；高案＝更正後序列最高點。明細見 Val 頁「歷史相對倍數逐點」" % (RM_METHOD, RM_TXT, PF_SRC))
add("sbc_pct", "股票薪酬占營收（只用於「股票薪酬加回」DCF 對照讀數）", "比例", None, 0.0043, None, DE, "2026 前三季股票薪酬 83.3 ÷ 營收 19,228.2＝0.43%（10-Q 現金流量表；FY2025 100.8÷17,271.9＝0.58%）；低於 15%，G13 延伸期收斂不適用")
# ---------------- FY2026 基期（2026 前三季實績＋第四季估計；核心業務＝扣除已處分與待售業務）
add("c9_26", "2026 前三季核心業務營收（扣處分與待售）", "US$M", None, 17621.4, None, D0, Q3IP + " p.14／p.16：Core Operations 17,621.4（合併報告 19,228.2 減處分與待售 1,606.8）")
add("c9_25", "2025 前三季合併核心營收（OMC＋IPG 算術加總、扣處分與待售；2026 口徑）", "US$M", None, 16459.9, None, IP, Q3IP + " p.16 Prior period combined revenue from Core Operations（未依 S-X Article 11 編製）", "公司自編的合併比較基期，非法定申報數")
add("c4_25", "2025 Q4 合併核心營收（OMC＋IPG 算術加總 7,228.5 減處分與待售 890.4；2026 口徑）", "US$M", None, 6338.1, None, IP, Q3IP + " p.33 FOURTH QUARTER - 2025 Core Operations（未依 S-X Article 11 編製；同頁核心調整後 EBITA 率 16.5%）", "公司自編的合併比較基期，非法定申報數")
add("g4q", "2026 Q4 核心營收相對 2025 Q4 核心營收估計的成長", "比例", 0.03, 0.06, 0.09, AS, "2026 Q1／Q2／Q3 核心有機成長 3.9%／6.1%／7.2%（Q3 簡報 p.3）、Q3 匯率 +0.1%；基準 6%；2025 Q4 合併核心營收 6,338.1 取自 Q3 2026 簡報 p.33")
add("dis9", "2026 前三季已處分與待售業務營收", "US$M", None, 1606.8, None, D0, Q3IP + " p.14")
add("dis4", "2026 Q4 已處分與待售業務營收（估計）", "US$M", 150, 300, 450, AS, "Q1／Q2／Q3 為 627.2／567.5／412.1（Q3 簡報 p.32、p.13），公司稱剩下少數處分近期完成；基準 300")
add("dis_m", "處分與待售業務調整後營業利益率", "比例", 0.04, 0.071, 0.10, DE, "2026 前三季 113.3 ÷ 1,606.8＝7.1%（Q3 簡報 p.14）；FY2027 起為 0（假設全部完成處分）")
add("tps_pct", "第三方服務成本占營收（2026 前三季；自營媒體與製作的毛額部分）", "比例", None, 0.22863, None, DE, Q3PR + " Detail of Operating Expenses：4,396.1 ÷ 19,228.2（FY2025 23.8%、FY2024 21.3%，10-K MD&A）")
add("inc_pct", "第三方代墊費用占營收（2026 前三季；按成本轉嫁）", "比例", None, 0.03372, None, DE, Q3PR + " Detail of Operating Expenses：648.3 ÷ 19,228.2")
add("sh_im", "Integrated Media 占核心營收（2026 前三季）", "比例", None, 0.5237, None, DE, Q3IP + " p.17：9,228.5 ÷ 17,621.4")
add("im_adv", "Advertising 核心營收（2026 前三季）", "US$M", None, 2821.5, None, D0, Q3IP + " p.17")
add("im_hea", "Health 核心營收（2026 前三季）", "US$M", None, 1658.0, None, D0, Q3IP + " p.17")
add("im_pr", "Public Relations 核心營收（2026 前三季）", "US$M", None, 2017.2, None, D0, Q3IP + " p.17")
add("im_exp", "Experiential & Other 核心營收（2026 前三季）", "US$M", None, 1896.2, None, D0, Q3IP + " p.17")
# ---------------- 命題（原型 L＋A）
add("k_pm", "自營媒體與製作的毛利加成（毛額營收＝第三方服務成本 ×〔1＋加成〕）", "比例", 0.05, 0.10, 0.20, AS, "公司不揭露自營（principal）媒體的毛利；第三方服務成本 FY2023→FY2025 2,917.9→3,348.6→4,113.7（10-K，Verified）；加成為假設，決定媒體腿的利潤貢獻")
add("hc26", "員工數（2025-12-31，OMC＋IPG）", "千人", None, 120, None, IP, K25 + " Item 1 Human Capital：約 120,000 人（含後來待售業務人員）", "公司自揭約數")
add("hrs", "每人年可計費工時", "小時/年", 1400, 1600, 1800, AS, "公司不揭露；廣告代理業無利用率揭露，取低於 IT 服務（1,880×利用率）的值；只影響時薪與代理任務數（推論成本），不影響營收")
add("hg", "AI 前人力服務量成長（不含併購）", "比例/年", 0.0, 0.01, 0.02, AS, "OMC 薪資相關成本 FY2024 +3.2%、FY2025 +4.5%（10-K MD&A，含併購與匯率，Derived）；IPG 併入後公司整併人力，基準 1%")
add("rg", "AI 前每工時價格與組合成長（含工資轉嫁）", "比例/年", 0.0, 0.02, 0.03, AS, "代理費多為按投入工時與人力成本加成計價（10-K 收入認列：advisory and consulting services at an agreed-upon level of effort）；工資通膨轉嫁假設 2%")
add("gm", "AI 前自營媒體與商務毛額成長", "比例/年", 0.02, 0.06, 0.12, AS, "OMC 第三方服務成本 FY2024 +14.8%、FY2025 +22.8%（10-K，含 Flywheel 等併購與 IPG 一個月，Derived）；Integrated Media 為 2026 成長主力（10-Q MD&A）；基準 6% 不外推併購期高成長")
add("a27", "AI 自動化工時占比 FY2027（相對 FY2026 基期的增量；情境共同）", "比例", 0.0, 0.02, 0.05, AS, "10-K 風險因子：客戶自建 AI 能力可能使服務吸引力下降（Verified 文字），無量化；起點取 unit_economics L_a 區間下緣")
add("n27", "AI 新服務營收占 AI 前人力服務營收 FY2027（Omni、資料、AI 製作；情境共同）", "比例", 0.0, 0.01, 0.03, AS, "公司未揭露 AI 營收；Omni 新一代 2026-01 推出（10-Q）、Acxiom 併入；起點為假設")
add("d27", "客戶自製或改用平台 AI 工具流失的人力服務營收占比 FY2027（情境共同）", "比例", 0.0, 0.01, 0.03, AS, "WPP 2026 前三季 revenue less pass-through costs LFL −3.9%、Q3 WPP Creative −5.1%（6-K 2026-10-29，Verified）為同業侵蝕訊號；OMC 未揭露流失客戶金額")
add("u27", "AI 對自營媒體與商務毛額的淨效果 FY2027（資料與身分帶來的增量 − 平台自助投放的分流；情境共同）", "比例", -0.02, 0.01, 0.03, AS, "Integrated Media 為 2026 有機成長主力（10-Q MD&A）；Meta Advantage+、Google PMax 等平台 AI 投放工具的分流未揭露；起點為假設")
add("tlen", "代理任務長度（人類完成時間）", "小時", None, TLEN, None, D0, "Tokenomics v22.6 IF_TaskLen 第 5 項（8 小時；長程代理任務）；快照 data/tokenomics_snapshot_v22.6.json")
add("cps", "每成功任務推論成本（Sol 層級市場價；Terra 為低、Astra 為高）", "US$/件", CPS["Terra"], CPS["Sol"], CPS["Astra"], AN,
    "Tokenomics v22.6：任務 5 每次嘗試 token × 層級有效牌價 ÷ 成功率（IF_TaskTok*、IF_Price*、IF_TaskSucc）；公司未揭露 token 量與代理任務量；廣告創意與媒體規劃任務以長程代理任務類比。高端＝只動成本一邊的上界")
add("px_dec", "每件推論成本逐年變動（FY2028 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準持平（保守）；低端每年降 25%")
add("cs", "自動化工時省下的人力成本比例（相對人力成本全額）", "比例", 0.3, 0.6, 1.0, AS, "無揭露；2026 起合併綜效以人力為主（2026／2027／2028 人力相關 645／920／1,000，Q4 2025 簡報 p.5，Interested-party）；0.6＝省下的人力一部分被再培訓、工具與資料成本吃掉")
# ---------------- 成本結構（2026 前三季比率；FY2026 起）
add("sal9", "2026 前三季薪資與相關成本", "US$M", None, 8894.9, None, D0, Q3PR + " Detail of Operating Expenses（員工薪酬福利與外包人力）")
add("occ_pct", "辦公室與其他成本占營收（2026 前三季）", "比例", None, 0.07962, None, DE, Q3PR + "：1,531.0 ÷ 19,228.2（FY2025 7.9%）")
add("sga_pct", "銷售與一般管理費用占營收（不含整合與併購費用；2026 前三季）", "比例", None, 0.02572, None, DE, Q3IP + " p.31：494.5 ÷ 19,228.2")
add("dep_pct", "折舊與其他占營收（不含無形資產攤銷）", "比例", None, 0.00752, None, DE, Q3IP + " p.27：Depreciation and other 144.6 ÷ 19,228.2")
add("m_opx", "自營媒體與商務毛額的增量營業費用（銷管；占該毛額；辦公室與折舊不隨毛額增加）", "比例", 0.0, 0.01, 0.02, AS, "公司不揭露自營媒體的費用；自營媒體多為程式化採購與商務交易，主要成本是第三方服務成本本身（k_pm 決定）；辦公室、銷管、折舊改按服務費（營收扣自營媒體毛額）比例攤，媒體腿只負擔 1%（0–2%）的增量銷管。2026-12-19 依獨立核對，專案預設")
add("am26", "FY2026 無形資產攤銷（前三季 355.2＋第四季約 120）", "US$M", None, 475.2, None, DE, Q3PR + "：前三季 355.2、Q3 單季 120.1；第四季以 Q3 單季計")
add("am_run", "FY2027 起每年無形資產攤銷", "US$M", 380, 440, 480, AS, "取得的無形資產淨額 4,682.8（10-Q Note 4，Verified）；季攤銷約 113–120，逐年遞減")
add("occ_dr", "辦公室與其他成本率逐年變動（FY2027 起）", "百分點/年", -0.002, 0.0, 0.002, AS, "規則：比率無證據時持平；不動產綜效另列在合併綜效")
add("syn26", "合併成本綜效 2026 目標（年度）", "US$M", None, 900, None, IP, Q4IP + " p.5：2026／2027／2028 綜效 900／1,300／1,500（人力 645／920／1,000、不動產 180／220／240、G&A／IT／採購 75／160／260）；Q3 2026 新聞稿稱 2026 年 900 達標在望", "公司目標，未經查核")
add("syn27", "合併成本綜效 2027 目標", "US$M", None, 1300, None, IP, Q4IP + " p.5", "公司目標")
add("syn28", "合併成本綜效 2028 目標", "US$M", None, 1500, None, IP, Q4IP + " p.5", "公司目標")
add("syn_r", "2026 之後綜效增量的實現比例（扣再投資）", "比例", 0.5, 0.75, 1.0, AS, "公司稱邊實現綜效邊再投資（Q3 簡報 p.4：while reinvesting for future growth）；增量相對 2026 前三季成本率")
add("int9", "2026 前三季重組與整合費用（重組 135.8＋整合 139.9；不含處分利得 72.5）", "US$M", None, 275.7, None, D0, Q3PR + " Non-GAAP 調節表")
add("int4", "2026 Q4 重組與整合費用（估計）", "US$M", 50, 100, 200, AS, "公司估 2026／2027／2028 達成綜效的費用 250／100／50（Q4 2025 簡報 p.5，Interested-party），前三季已 275.7，超出目標；基準 Q4 再 100")
add("gain9", "2026 前三季處分與待售業務淨利益（營業利益內，抵減費用）", "US$M", None, 72.5, None, D0, Q3PR + " 損益表 Net gain on held for sale and dispositions (72.5)")
add("occ9", "2026 前三季辦公室與其他成本", "US$M", None, 1531.0, None, D0, Q3PR + " Detail of Operating Expenses")
add("sga9", "2026 前三季銷售與一般管理費用（不含整合費用 139.9）", "US$M", None, 494.5, None, D0, Q3IP + " p.31：SG&A 634.4 減整合 139.9")
add("dep9", "2026 前三季折舊與其他（不含無形資產攤銷）", "US$M", None, 144.6, None, D0, Q3IP + " p.27")
add("rq4_24", "OMC 單獨 2024 Q4 報告營收（季節比用）", "US$M", None, 4322.2, None, D0, K25 + " 季度資料；FY2024 15,689.1 減前三季 11,366.9")
add("r9_cmb", "OMC＋IPG 2025 前三季合併報告營收（季節比用）", "US$M", None, 19096.5, None, IP, Q4IP + " p.22（公司自編算術加總）", "公司自編的合併比較數")
add("r4_cmb", "OMC＋IPG 2024 Q4 合併報告營收（季節比用）", "US$M", None, 7179.2, None, IP, Q4IP + " p.22（公司自編算術加總）", "公司自編的合併比較數")
add("om9_adj", "2026 前三季調整後營業利益率（非 GAAP；FY2026 利益率參照高欄）", "比例", None, 0.1437, None, IP, Q3IP + " p.31 調整後營業利益率", "公司自訂非 GAAP 調整")
add("int27", "FY2027 重組與整合費用", "US$M", 50, 100, 300, IP, Q4IP + " p.5：Estimated fees & costs to achieve 2027 為 100", "公司估計；2026 已超出")
add("int28", "FY2028 重組與整合費用", "US$M", 0, 50, 200, IP, Q4IP + " p.5：2028 為 50", "公司估計")
add("capex_pct", "資本支出占營收", "比例", 0.007, 0.009, 0.012, DE, "2026 前三季 172.8 ÷ 19,228.2＝0.90%；FY2025 0.87%（10-K）")
add("wc_k", "營運資金增加占營收增量比例（負值＝流入）", "比例", -0.10, 0.0, 0.10, AS, "代理商應付媒體款大於應收（應付 18,148.8 對應收 13,223.6，2026-09-30）；年度營運資金變動 FY2023 −462.9、FY2024 −231.2、FY2025 +712.1（10-K，含 IPG 併入，Derived），方向不穩，基準 0")
add("acq26", "FY2026 併購與買回非控制權益現金（前三季 303.5＋第四季 50）", "US$M", None, 353.5, None, DE, Q3IP + " p.20：前三季 303.5（併購 7.1＋買回非控制權益 288.5＋或有對價 7.9）；第四季以 50 估")
add("acq_run", "FY2027 起每年併購與買回非控制權益現金", "US$M", 100, 250, 600, AS, "FY2023／FY2024 併購淨額 93.3／902.1（10-K；2024 含 Flywheel）、買回非控制權益 87.6／53.6；整合期以小型併購為主")
add("nci_bb", "每年併購現金中屬於買回既有非控制權益的部分（FY2027–FY2032 不進 FCFF，因為股權橋已按獲利占比扣掉全部非控制權益）", "US$M", 0, 86.0, 116.7, DE, "10-K FY2025 現金流量表 Acquisition of additional noncontrolling interests：FY2023／FY2024／FY2025 87.6／53.6／116.7，三年平均 86.0；六年合計 516，小於股權橋已扣的金額；低案 0＝兩邊都扣（重複），高案＝FY2025。收支檢查仍照付現扣除")
add("disp26", "FY2026 處分業務收現（前三季 413.9；第四季假設 0）", "US$M", None, 413.9, None, D0, Q10Q + " 現金流量表 Proceeds from assets held for sale and dispositions 413.9；待售資產 490.8 對待售負債 684.7，剩餘處分收現不大，第四季假設 0")
add("q_ocf", "2026 前三季營業現金流（含營運資金季節性流出 2,315.4）", "US$M", None, 37.8, None, D0, Q10Q + " 現金流量表")
add("q_wc9", "2026 前三季營運資金季節性流出（營業現金流量表 Changes in operating capital）", "US$M", None, 2315.4, None, D0, Q10Q + " 現金流量表")
add("wc_q4r", "前三季營運資金流出在第四季回流的比例（FY2026 FCFF 的季節性承重假設）", "比例", 0.5, 0.83, 1.0, AS, "v0.2 由 1.0 改 0.83：前三季流出 2,315.4 中，遣散與終止合約負債由 619.8 付到 229.5（10-Q Note 10），淨減 390.3 是付掉合併成本、不是季節性，不會回流（1 − 390.3 ÷ 2,315.4＝0.83）；其餘假設第四季回流（代理商應付媒體款在年底集中收付；年度營運資金變動 FY2023 −462.9、FY2024 −231.2 流入、FY2025 +712.1 含 IPG 併入，10-K，Derived）；資產負債表日用季節性低點現金 3,796.4，口徑一致；低案只回流一半")
add("q_sbc", "2026 前三季股票薪酬（現金流量表加回）", "US$M", None, 83.3, None, D0, Q10Q + " 現金流量表")
add("q_capex", "2026 前三季資本支出", "US$M", None, 172.8, None, D0, Q10Q + " 現金流量表")
add("q_acq", "2026 前三季併購與買回非控制權益現金", "US$M", None, 303.5, None, D0, Q3IP + " p.20")
add("q_oth", "2026 前三季業外淨額（利息淨額 −269.5＋權益法投資 2.7）", "US$M", None, -266.8, None, D0, Q3PR + " 損益表")
add("oth26", "FY2026 業外淨額（前三季 −266.8＋第四季約 −105）", "US$M", None, -371.8, None, DE, "前三季見 q_oth；第四季以 Q3 利息淨額 −104.2 計（10-Q）")
add("oth_net", "FY2027 起業外淨額（利息淨額＋權益法投資）", "US$M", -450, -380, -300, AS, "2026 Q3 利息淨額 −104.2（年化約 −417）；債務本金 10,243 加權票面約 3.7%（Derived）；現金季節性波動使利息收入不穩")
add("nci_pct", "非控制權益占淨利比例", "比例", 0.025, 0.031, 0.04, DE, "2026 前三季 52.8 ÷ 1,698.8＝3.1%（10-Q）；FY2024 93.4÷1,574.0＝5.9%（OMC 單獨），併入 IPG 後下降")
add("sh26", "FY2026 加權稀釋股數（四季平均；僅 EPS 顯示）", "M股", None, 282.4, None, DE, "Q1／Q2／Q3 299.2／281.0／275.4（Q3 簡報 p.30）＋Q4 約 274 的平均")
add("cons_eps26", "賣方共識 FY2026 EPS（9 家；多為調整後 EPS，與 GAAP 不可比；僅 Recon 對照）", "US$/股", None, 10.18, None, IP, CS + "：平均 10.18（9.83–10.33）", "賣方預估；調整後口徑")
add("cons_rev26", "賣方共識 FY2026 營收（僅 Recon 對照）", "US$M", None, 26000, None, IP, CS + "：平均 26.0B（25.8B–26.2B）", "賣方預估")
add("cons_eps27", "賣方共識 FY2027 EPS（調整後口徑；僅 Recon 對照）", "US$/股", None, 11.20, None, IP, CS + "：摘要欄 next year EPS 11.20", "賣方預估；調整後口徑")
add("cons_rev27", "賣方共識 FY2027 營收（僅 Recon 對照）", "US$M", None, 25190, None, IP, CS + "：摘要欄 next year revenue 25.19B（含處分業務退出）", "賣方預估")
add("cons_tp", "賣方平均目標價（13 家；僅 Recon 對照）", "US$/股", None, 101.17, None, IP, CS + "：平均 101.17、中位 100、低 77、高 130；共識評等 Buy", "賣方預估")
add("r4c_25", "OMC＋IPG 2025 Q4 合併報告營收（備考 TTM 用；僅 Sens 對照案）", "US$M", None, 7228.5, None, IP, Q3IP + " p.33 FOURTH QUARTER - 2025 合併報告營收 7,228.5（未依 S-X Article 11 編製）", "公司自編的合併比較數")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.02, 0.04, AS, "50 億美元回購授權已用 32 億（10-Q Item 2），2026 另計畫 5–10 億（Q4 2025 簡報 p.6，Interested-party）；僅影響 EPS 顯示")
SC = {
 "a32": ("AI 自動化工時占比 FY2032（占 AI 前工時；線性自 a27）", "比例", 0.10, 0.15, 0.25, AS, "三情境分化依據：創意與製作的自動化強度。unit_economics L_a32 區間 0.15–0.60（Assumed）；廣告代理的媒體購買已高度程式化，人力集中在創意、策略與客服，取區間下段", ""),
 "r": ("價格保留率（被自動化工時中仍向客戶收取的比例）", "比例", 0.50, 0.35, 0.20, AS, "分化依據：計價模式。代理費多按投入工時與成本加成（10-K），工時減少時客戶會要求降費；改按成果計價的比例未揭露；unit_economics L_r 0.10–0.70", ""),
 "n32": ("AI 新服務營收占 AI 前人力服務營收 FY2032（線性自 n27）", "比例", 0.10, 0.06, 0.03, AS, "分化依據：Omni、Acxiom 資料與 AI 製作能否收費。公司未揭露 AI 營收；同業 WPP 稱 AI 驅動的媒體與製作需求健康但無金額（6-K 2026-10-29）", ""),
 "d32": ("客戶自製或改用平台 AI 工具流失的人力服務營收占比 FY2032（線性自 d27）", "比例", 0.03, 0.06, 0.12, AS, "分化依據：客戶把創意與製作收回自製或直接用 Meta、Google 的 AI 廣告工具。同業 WPP 2026 前三季淨營收 LFL −3.9%、Dentsu Q3 有機 −3.7%（Verified），OMC 2026 前三季核心有機 +5.8%（Interested-party 口徑）", ""),
 "u32": ("AI 對自營媒體與商務毛額的淨效果 FY2032（相對 AI 前路徑；線性自 u27）", "比例", 0.15, 0.05, -0.10, AS, "分化依據：規模與資料（Acxiom、Omni、Flywheel）讓代理商拿到更多自營媒體與商務毛額，或平台 AI 自助投放繞過代理商；無量化證據", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
for k, v in SETS.items():
    for i, row in enumerate(INP):
        if row[0] == k: INP[i] = row[:4] + (v,) + row[5:]
    for p in SC:
        for j, s in enumerate("ABC"):
            if k == (f"{p}{s}" if p == "tp_w" else f"{p}_{s}"):
                t = list(SC[p]); t[2 + j] = v; SC[p] = tuple(t)

ws = SH["In"]
ws["A1"] = "Omnicom 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M，會計年度＝日曆年。2025-11-26 併入 IPG；FY2026 起為合併後公司。"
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
        ws.cell(r, 5, v).font = BLUE; ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1): ws.cell(r, j, h).font = BOLD
SCN_H = r; r += 1
SCN_ROWS = {}
SCNK = (("a32", "scn_a32"), ("r", "scn_r"), ("n32", "scn_n32"), ("d32", "scn_d32"), ("u32", "scn_u32"), ("tp_w", "scn_w"))
for pre, key in SCNK:
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks): ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r; r += 1


def I(key): return f"In!$E${IR[key]}"


# ---------------- Q 頁
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025"]
FC = YEARS[2:]          # 預測年度（FY2026 為前三季實績＋第四季估計）
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報歷史數字（US$M；FY2024–FY2025 為 Omnicom 單獨報告數，FY2025 含 IPG 2025-11-26 起約一個月）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "合併前後不可比：FY2025 報告數含 IPG 一個月、重組費用 1,247.0 與處分損失 547.1；可比基期（OMC＋IPG 算術加總、扣處分與待售）見本頁下方 2026 前三季對照與 Seg 頁。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(3, j, h).font = BOLD
QR = {}
qdata = [
 ("rev", "營收（報告數）", 15689.1, 17271.9, "US$M", K25 + " 損益表", D0, ""),
 ("sal", "薪資與相關成本", 7441.4, 7777.9, "US$M", K25 + " Note 費用明細", D0, ""),
 ("tps", "第三方服務成本（自營媒體與製作）", 3348.6, 4113.7, "US$M", K25 + " Note 費用明細", D0, ""),
 ("inc", "第三方代墊費用", 642.5, 752.4, "US$M", K25 + " Note 費用明細", D0, ""),
 ("occ", "辦公室與其他成本", 1274.4, 1366.7, "US$M", K25 + " 損益表", D0, ""),
 ("sev", "重組費用", 57.8, 1247.0, "US$M", K25 + " 損益表", D0, ""),
 ("dsp", "待售資產與處分損失（利得）", 0.0, 547.1, "US$M", K25 + " 損益表", D0, ""),
 ("sga", "銷售與一般管理費用（含併購費用 14.6／347.3）", 408.1, 745.7, "US$M", K25 + " 損益表", D0, ""),
 ("da", "折舊與攤銷", 241.7, 276.7, "US$M", K25 + " 損益表", D0, ""),
 ("ebit", "營業利益（GAAP）", 2274.6, 444.7, "US$M", K25 + " 損益表", D0, ""),
 ("intexp", "利息費用", -247.9, -263.4, "US$M", K25 + " 損益表", D0, ""),
 ("intinc", "利息收入", 100.9, 96.9, "US$M", K25 + " 損益表", D0, ""),
 ("ebt", "稅前利益", 2127.6, 278.2, "US$M", K25 + " 損益表", D0, ""),
 ("tax", "所得稅", 560.5, 242.2, "US$M", K25 + " 損益表", D0, ""),
 ("eqi", "權益法投資收益", 6.9, 7.7, "US$M", K25 + " 損益表", D0, ""),
 ("ni_all", "淨利（含非控制權益）", 1574.0, 43.7, "US$M", K25 + " 損益表", D0, ""),
 ("ni", "歸屬 Omnicom 淨利", 1480.6, -54.5, "US$M", K25 + " 損益表", D0, ""),
 ("eps", "稀釋 EPS（GAAP）", 7.46, -0.27, "US$/股", K25 + " 損益表", D0, ""),
 ("sh", "稀釋加權股數", 198.6, 204.9, "M股", K25 + " 每股盈餘附註", D0, ""),
 ("am", "無形資產攤銷（現金流量表）", 105.6, 131.6, "US$M", K25 + " 現金流量表", D0, ""),
 ("capex", "資本支出", 140.6, 149.8, "US$M", K25 + " 現金流量表", D0, ""),
 ("sbc", "股票薪酬費用", 91.4, 100.8, "US$M", K25 + " 現金流量表", D0, ""),
 ("ocf", "營業現金流", 1733.5, 2938.2, "US$M", K25 + " 現金流量表", D0, ""),
 ("hc", "期末員工數（千人，約；FY2025 含 IPG）", None, 120, "千人", K25 + " Item 1 Human Capital", IP, "公司自揭約數"),
]
rr = 4
for key, lab, a, b, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3), (a, b)):
        if v is not None: Q.cell(rr, j, v).font = BLUE
        else: Q.cell(rr, j, "未取得")
    Q.cell(rr, 4, unit); Q.cell(rr, 5, src); Q.cell(rr, 6, tag); Q.cell(rr, 7, inc)
    rr += 1
CHKQ = []
for lab, f in (("核對：營收－各項成本費用－營業利益（應為 0）", "{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d" % (QR["rev"], QR["sal"], QR["tps"], QR["inc"], QR["occ"], QR["sev"], QR["dsp"], QR["sga"], QR["da"], QR["ebit"])),
               ("核對：營業利益＋利息－稅前利益（應為 0）", "{c}%d+{c}%d+{c}%d-{c}%d" % (QR["ebit"], QR["intexp"], QR["intinc"], QR["ebt"])),
               ("核對：稅前利益－所得稅＋權益法－淨利（應為 0）", "{c}%d-{c}%d+{c}%d-{c}%d" % (QR["ebt"], QR["tax"], QR["eqi"], QR["ni_all"]))):
    Q.cell(rr, 1, lab)
    for j, col in zip((2, 3), "BC"): Q.cell(rr, j, "=ROUND(" + f.format(c=col) + ",3)")
    CHKQ.append(rr); rr += 1

rr += 1
Q.cell(rr, 1, "2026 前三季實績（合併後；對照 2025 前三季 OMC 單獨報告數與 OMC＋IPG 合併核心數）：US$M").font = BOLD
rr += 1
for j, h in enumerate(["指標", "2025 前三季", "2026 前三季", "單位", "來源", "標記", "來源誘因", "年增"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
Q9R = {}
q9data = [
 ("q9_rev", "營收（報告數；2025 為 OMC 單獨）", 11743.1, 19228.2, "US$M", Q3PR + " 損益表", D0, ""),
 ("q9_core", "核心業務營收（2025 為 OMC＋IPG 合併、扣處分與待售）", 16459.9, 17621.4, "US$M", Q3IP + " p.14、p.16", IP, "2025 合併數為公司自編算術加總"),
 ("q9_dis", "已處分與待售業務營收", 2636.6, 1606.8, "US$M", Q3IP + " p.14", IP, "公司自編切分"),
 ("q9_sal", "薪資與相關成本（2025 為 OMC 單獨）", 5386.8, 8894.9, "US$M", Q3PR + " 費用明細", D0, ""),
 ("q9_tps", "第三方服務成本（2025 為 OMC 單獨）", 2670.8, 4396.1, "US$M", Q3PR + " 費用明細", D0, ""),
 ("q9_inc", "第三方代墊費用（2025 為 OMC 單獨）", 542.8, 648.3, "US$M", Q3PR + " 費用明細", D0, ""),
 ("q9_ebit", "營業利益（GAAP；2025 為 OMC 單獨）", 1421.9, 2560.4, "US$M", Q3PR + " 損益表", D0, ""),
 ("q9_aebita", "核心業務調整後 EBITA（2025 為合併）", 2445.6, 2998.5, "US$M", Q3IP + " p.14", IP, "非 GAAP，公司自訂調整"),
 ("q9_im", "Integrated Media（報告數；2025 為 OMC 單獨，2026 新分類回溯）", 5860.1, 9493.8, "US$M", Q10Q + " Note 2", D0, ""),
 ("q9_adv", "Advertising（報告數）", 2111.3, 3150.8, "US$M", Q10Q + " Note 2", D0, ""),
 ("q9_pr", "Public Relations（報告數）", 1103.4, 2095.4, "US$M", Q10Q + " Note 2", D0, ""),
 ("q9_hea", "Health（報告數）", 950.1, 1759.5, "US$M", Q10Q + " Note 2", D0, ""),
 ("q9_exp", "Experiential & Other（報告數）", 1718.2, 2728.7, "US$M", Q10Q + " Note 2", D0, ""),
 ("q9_sh", "稀釋加權股數（M）", 196.4, 285.2, "M股", Q3PR + " 損益表", D0, ""),
 ("q9_eps", "稀釋 EPS（GAAP）", 4.51, 5.77, "US$/股", Q3PR + " 損益表", D0, ""),
]
for key, lab, a, b2, unit, src, tag, inc in q9data:
    Q9R[key] = rr
    Q.cell(rr, 1, lab); Q.cell(rr, 2, a).font = BLUE; Q.cell(rr, 3, b2).font = BLUE
    Q.cell(rr, 8, f"=C{rr}/B{rr}-1"); Q.cell(rr, 4, unit); Q.cell(rr, 5, src); Q.cell(rr, 6, tag); Q.cell(rr, 7, inc)
    rr += 1
_qv = {k: (x, y_) for k, _l, x, y_, *_ in qdata}; _q9v = {k: (x, y_) for k, _l, x, y_, *_ in q9data}; _inv = {row[0]: row[4] for row in INP}
_ttm_rep = _q9v["q9_rev"][1] + _qv["rev"][1] - _q9v["q9_rev"][0]          # 19,228.2 ＋（17,271.9 − 11,743.1）＝24,757.0
_ttm_pf = _q9v["q9_rev"][1] + _inv["r4c_25"]                               # 19,228.2 ＋ 7,228.5＝26,456.7
OWN_REL_PF = PP["companies"]["omnicom"]["own_ps"] * _ttm_rep / _ttm_pf / PPC["peer_median_ps"]
Q.cell(rr, 1, "核對：2026 前三季核心＋處分與待售－報告營收（應為 0）"); Q.cell(rr, 3, f"=ROUND(C{Q9R['q9_core']}+C{Q9R['q9_dis']}-C{Q9R['q9_rev']},3)"); CHKQ.append(rr); rr += 1
Q.cell(rr, 1, "核對：2026 前三季五大業務線合計－報告營收（應為 0）"); Q.cell(rr, 3, "=ROUND(" + "+".join(f"C{Q9R[k]}" for k in ("q9_im", "q9_adv", "q9_pr", "q9_hea", "q9_exp")) + f"-C{Q9R['q9_rev']},3)"); CHKQ.append(rr); rr += 1
Q.cell(rr, 1, "核心有機成長（公司口徑；2026 前三季 5.8%：Q1 3.9%、Q2 6.1%、Q3 7.2%；匯率 +1.3%）"); Q.cell(rr, 3, 0.058).font = BLUE; Q.cell(rr, 4, "比例"); Q.cell(rr, 5, Q3IP + " p.3、p.16"); Q.cell(rr, 6, IP); Q.cell(rr, 7, "公司自算，以合併算術加總為基期"); Q9R["q9_org"] = rr; rr += 1
Q.cell(rr, 1, "同業對照（Verified，各公司公告）：WPP 2026 前三季 revenue less pass-through costs LFL −3.9%（Q3 −2.1%）；Publicis 前三季淨營收有機 +4.8%（Q3 +5.0%）；Dentsu Q3 有機 −3.7%；Havas Q3 有機 +2.4%。AI 相關營收：OMC、WPP、Havas 皆未揭露金額。")
Q_END = rr


def QH(key, y): return f"Q!${'BC'[HIST.index(y)]}${QR[key]}"
def Q9(key, col="C"): return f"Q!${col}${Q9R[key]}"


# ---------------- Seg 頁（命題模組；原型 L＋A）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 L＋A）：核心營收＝人力服務營收（人力 × 工時 × 時薪；AI 後扣自動化定價侵蝕與客戶自製流失、加 AI 新服務）＋自營媒體與商務毛額（第三方服務成本 ×（1＋加成）；AI 後乘淨效果 u）＋代墊費用（隨人力服務營收）。"
           "AI 淨效果（淨營收口徑）＝新服務增量 − 定價侵蝕 − 自製流失 ＋ 媒體毛額增量 × 加成÷(1＋加成) − 推論成本（Tokenomics v22.6 快照）。")
S["A2"] = ("FY2026 為基期（前三季核心實績＋第四季估計；扣已處分與待售業務）；a、n、d、u 皆為相對基期的增量，三情境自 FY2027 起以 a32、r、n32、d32、u32 分化。變數沿用 software_ai/unit_economics 的 L_a、L_r、L_n 與 A 原型的分流 d；"
           "FY2025 欄為合併可比基期（OMC＋IPG 算術加總、扣處分；第四季為推估），FY2024 欄空白（合併前口徑不可比）。")
SEGLAB = ["t", "core", "rm0", "u", "m_incr", "m_net", "rm", "hc0", "rate", "rl0", "a", "n", "d", "hauto", "tasks", "cps", "eros", "dis", "incr", "inf", "net", "hc_ai", "rl", "rinc", "rev",
          "im_l", "seg_im", "seg_adv", "seg_hea", "seg_pr", "seg_exp", "chk1"]
LABS = {"t": "年序（FY2026＝0）", "core": "核心營收（FY2025 合併可比基期；FY2026 前三季實績＋第四季估計）",
        "rm0": "AI 前自營媒體與商務毛額（第三方服務成本 ×（1＋加成））", "u": "AI 對自營媒體與商務毛額的淨效果 u（相對 AI 前路徑）",
        "m_incr": "AI 淨效果之四：媒體與商務毛額增量（rm0 × u）", "m_net": "AI 淨效果之四（淨營收口徑）：毛額增量 × 加成 ÷（1＋加成）",
        "rm": "自營媒體與商務毛額（AI 後）", "hc0": "AI 前人力（千人）", "rate": "人力服務時薪（FY2026 營收反推；US$/小時）",
        "rl0": "AI 前人力服務營收（人力 × 工時 × 時薪）", "a": "自動化工時占比 a（相對 FY2026 基期）", "n": "AI 新服務占 AI 前人力服務營收 n", "d": "客戶自製與平台自助流失占比 d",
        "hauto": "被自動化工時（百萬小時）", "tasks": "代理任務數（百萬件）", "cps": "每成功任務推論成本（US$；Tokenomics）",
        "eros": "AI 淨效果之一：定價侵蝕（rl0 × a ×（1−價格保留率））", "dis": "AI 淨效果之二：客戶自製與平台自助流失（rl0 × d）",
        "incr": "AI 淨效果之三：AI 新服務營收增量（rl0 × n）", "inf": "AI 淨效果之五：推論成本（Tokenomics 市場價）",
        "net": "AI 淨效果（新服務 − 侵蝕 − 流失 ＋ 媒體淨增量 − 推論成本；淨營收口徑）", "hc_ai": "AI 後所需人力（千人）",
        "rl": "人力服務營收（AI 後：rl0 − 侵蝕 − 流失 ＋ 新服務）", "rinc": "代墊費用營收（按 FY2026 對人力服務營收比例）", "rev": "核心營收（人力服務＋自營媒體與商務＋代墊）",
        "im_l": "Integrated Media 中人力服務與代墊的占比（FY2026 校準，之後持平）", "seg_im": "Integrated Media", "seg_adv": "Advertising", "seg_hea": "Health",
        "seg_pr": "Public Relations", "seg_exp": "Experiential & Other", "chk1": "檢查：五大業務線營收合計 − 核心營收"}
SR = {}
OTH = ("adv", "hea", "pr", "exp")
OTHSUM = "(" + "+".join(I("im_" + k) for k in OTH) + ")"
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：自動化低、價格保留高、新服務多、流失少、媒體增量大','B':'基準','C':'保守：自動化高、價格保留低、新服務少、流失多、平台分流媒體'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P = lambda k: f"{p}{rows[k]}"
        if y == "FY2024":
            continue
        if y == "FY2025":
            S[R("core")] = f"={I('c9_25')}+{I('c4_25')}"
            continue
        if y == "FY2026":
            S[R("t")] = 0
            S[R("core")] = f"={I('c9_26')}+({P('core')}-{I('c9_25')})*(1+{I('g4q')})"
            S[R("rm0")] = f"={R('core')}*{I('tps_pct')}*(1+{I('k_pm')})"
            S[R("u")] = 0; S[R("m_incr")] = 0; S[R("m_net")] = 0
            S[R("rm")] = f"={R('rm0')}"
            S[R("rinc")] = f"={R('core')}*{I('inc_pct')}"
            S[R("rl")] = f"={R('core')}-{R('rm')}-{R('rinc')}"
            S[R("rl0")] = f"={R('rl')}"
            S[R("hc0")] = f"={I('hc26')}"
            S[R("rate")] = f"={R('rl')}*1000000/({R('hc0')}*1000*{I('hrs')})"
            for k in ("a", "n", "d", "hauto", "tasks", "eros", "dis", "incr", "inf", "net"): S[R(k)] = 0
            S[R("cps")] = f"={I('cps')}"
            S[R("hc_ai")] = f"={R('hc0')}"
            S[R("rev")] = f"={R('rl')}+{R('rm')}+{R('rinc')}"
            S[R("im_l")] = f"=({I('sh_im')}*{R('rev')}-{R('rm')})/({R('rl')}+{R('rinc')})"
        else:
            S[R("t")] = f"={P('t')}+1"
            S[R("rm0")] = f"={P('rm0')}*(1+{I('gm')})"
            S[R("u")] = f"={I('u27')}+({I('u32_'+s)}-{I('u27')})*({R('t')}-1)/5"
            S[R("m_incr")] = f"={R('rm0')}*{R('u')}"
            S[R("m_net")] = f"={R('m_incr')}*{I('k_pm')}/(1+{I('k_pm')})"
            S[R("rm")] = f"={R('rm0')}+{R('m_incr')}"
            S[R("hc0")] = f"={P('hc0')}*(1+{I('hg')})"
            S[R("rate")] = f"={P('rate')}*(1+{I('rg')})"
            S[R("rl0")] = f"={R('hc0')}*1000*{I('hrs')}*{R('rate')}/1000000"
            S[R("a")] = f"={I('a27')}+({I('a32_'+s)}-{I('a27')})*({R('t')}-1)/5"
            S[R("n")] = f"={I('n27')}+({I('n32_'+s)}-{I('n27')})*({R('t')}-1)/5"
            S[R("d")] = f"={I('d27')}+({I('d32_'+s)}-{I('d27')})*({R('t')}-1)/5"
            S[R("hauto")] = f"={R('hc0')}*1000*{I('hrs')}*{R('a')}/1000000"
            S[R("tasks")] = f"={R('hauto')}/{I('tlen')}"
            S[R("cps")] = f"={I('cps')}*(1+{I('px_dec')})^MAX({R('t')}-1,0)"
            S[R("eros")] = f"={R('rl0')}*{R('a')}*(1-{I('r_'+s)})"
            S[R("dis")] = f"={R('rl0')}*{R('d')}"
            S[R("incr")] = f"={R('rl0')}*{R('n')}"
            S[R("inf")] = f"={R('tasks')}*{R('cps')}"
            S[R("net")] = f"={R('incr')}-{R('eros')}-{R('dis')}+{R('m_net')}-{R('inf')}"
            S[R("hc_ai")] = f"={R('hc0')}*(1-{R('a')}-{R('d')})+{R('incr')}*1000000/({R('rate')}*{I('hrs')})/1000"
            S[R("rl")] = f"={R('rl0')}-{R('eros')}-{R('dis')}+{R('incr')}"
            S[R("rinc")] = f"={R('rl')}*$E${rows['rinc']}/$E${rows['rl']}"
            S[R("rev")] = f"={R('rl')}+{R('rm')}+{R('rinc')}"
            S[R("core")] = f"={R('rev')}"
            S[R("im_l")] = f"={P('im_l')}"
        S[R("seg_im")] = f"={R('rm')}+({R('rl')}+{R('rinc')})*{R('im_l')}"
        for k in OTH:
            S[R("seg_" + k)] = f"=({R('rev')}-{R('seg_im')})*{I('im_' + k)}/{OTHSUM}"
        S[R("chk1")] = f"=ROUND({R('seg_im')}+{R('seg_adv')}+{R('seg_hea')}+{R('seg_pr')}+{R('seg_exp')}-{R('rev')},6)"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本取 Tokenomics 市場價（有效牌價）；公司未揭露 token 量與代理任務量，每任務 token 取 Tokenomics 任務 5 值（類比）。自營媒體毛額的加成 k_pm 為假設；五大業務線為公司揭露的營收細分（單一報告分部），Integrated Media 以外四線按 FY2026 前三季比例分攤。").font = BOLD

# ---------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：單一報告分部（四個代理網路合併為一個報告分部；10-Q Segment Reporting）；營收另依五大業務線（Integrated Media、Advertising、Health、Public Relations、Experiential & Other）揭露。US$M。"
P["A2"] = "FY2024A–FY2025A 取自 Q 頁（OMC 單獨報告數）；FY2026E＝前三季實績（含已處分與待售業務）＋第四季估計：營收為第四季核心＋處分業務，薪資、第三方服務與代墊按第四季核心營收比例，辦公室、銷管與折舊按前三季平均季額（固定成本不隨季節營收放大）；FY2027E 起只有核心業務，成本率取 2026 前三季（已含 IPG）；辦公室、銷管、折舊按服務費（營收扣自營媒體毛額）比例攤，自營媒體毛額只負擔第三方服務成本與增量銷管（In 頁「自營媒體與商務毛額的增量營業費用」列）（2026-12-19 依獨立核對修正：原按含媒體毛額的總營收攤，使媒體多做一元營業利益反而減少）；合併綜效增量另列。"
PLB = ["core", "disr", "rev", "sal", "tpsc", "incc", "occ", "sga", "syn", "integ", "disc", "dep", "am", "ebit", "ebita", "nopat", "da", "capex", "dwc", "acq", "dsp", "fcff", "oth", "ebt", "taxx", "ni", "nci", "ni_own", "shs", "eps", "gate"]
PLL = {"core": "核心業務營收", "disr": "已處分與待售業務營收", "rev": "營收", "sal": "薪資與相關成本（人力服務；扣自動化節省）", "tpsc": "第三方服務成本（自營媒體與製作）", "incc": "第三方代墊費用",
       "occ": "辦公室與其他成本", "sga": "銷售與一般管理費用（不含整合費用）", "syn": "合併綜效增量（相對 2026；負值＝費用減少）", "integ": "重組與整合費用（FY2026 減處分淨利益）", "disc": "已處分與待售業務成本",
       "dep": "折舊與其他", "am": "無形資產攤銷", "ebit": "營業利益", "ebita": "EBITA（營業利益＋無形資產攤銷）", "nopat": "NOPAT（營業利益×(1−稅率)；股票薪酬已在費用內，不加回）",
       "da": "折舊與攤銷", "capex": "資本支出", "dwc": "營運資金增加", "acq": "併購現金（FY2026 含買回非控制權益；FY2027 起不含，因股權橋已扣）", "dsp": "處分業務收現",
       "fcff": "無槓桿自由現金流 FCFF（NOPAT＋折舊攤銷−資本支出−營運資金增加−併購＋處分收現）", "oth": "業外淨額（利息淨額＋權益法投資）", "ebt": "稅前利益", "taxx": "所得稅",
       "ni": "淨利（含非控制權益）", "nci": "非控制權益", "ni_own": "歸屬 Omnicom 淨利", "shs": "稀釋股數（M）", "eps": "EPS（GAAP 稀釋，美元）", "gate": "收支（FCFF＋稅後業外淨額−股利−買回非控制權益）"}
PR = {}
BASE0 = 70
MEDR = f"({I('tps_pct')}*(1+{I('k_pm')}))"   # 2026 前三季自營媒體毛額占營收
SVCR = f"(1-{MEDR})"                            # 2026 前三季服務費（營收扣自營媒體毛額）占營收
SALR = f"({I('sal9')}/({Q9('q9_rev')}-{Q9('q9_rev')}*{I('tps_pct')}*(1+{I('k_pm')})-{Q9('q9_rev')}*{I('inc_pct')}))"   # 薪資÷人力服務營收（2026 前三季）
for si, s in enumerate("ABC"):
    r0 = BASE0 + si * (len(PLB) + 4)
    P.cell(r0, 1, f"情境 {s} 損益與現金流").font = BOLD
    for y, c in YC.items():
        P[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); P[f"{c}{r0+1}"].font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(PLB)}
    PR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): P.cell(rw, 1, f"情境 {s}｜{PLL[k]}")
    sr = SR[s]
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("rev")] = f"={QH('rev', y)}"; P[R("sal")] = f"={QH('sal', y)}"; P[R("tpsc")] = f"={QH('tps', y)}"; P[R("incc")] = f"={QH('inc', y)}"
            P[R("occ")] = f"={QH('occ', y)}"; P[R("sga")] = f"={QH('sga', y)}"; P[R("integ")] = f"={QH('sev', y)}+{QH('dsp', y)}"
            P[R("dep")] = f"={QH('da', y)}-{QH('am', y)}"; P[R("am")] = f"={QH('am', y)}"
            P[R("ebit")] = f"={R('rev')}-{R('sal')}-{R('tpsc')}-{R('incc')}-{R('occ')}-{R('sga')}-{R('integ')}-{R('dep')}-{R('am')}"
            P[R("ebita")] = f"={R('ebit')}+{R('am')}"
            P[R("da")] = f"={QH('da', y)}"; P[R("capex")] = f"={QH('capex', y)}"
            P[R("oth")] = f"={QH('intexp', y)}+{QH('intinc', y)}+{QH('eqi', y)}"; P[R("ebt")] = f"={R('ebit')}+{R('oth')}"; P[R("taxx")] = f"={QH('tax', y)}"
            P[R("ni")] = f"={QH('ni_all', y)}"; P[R("nci")] = f"={QH('ni_all', y)}-{QH('ni', y)}"; P[R("ni_own")] = f"={QH('ni', y)}"
            P[R("shs")] = f"={QH('sh', y)}"; P[R("eps")] = f"={QH('eps', y)}"
            continue
        P[R("core")] = f"=Seg!{c}{sr['rev']}"
        P[R("disr")] = f"={I('dis9')}+{I('dis4')}" if y == "FY2026" else "=0"
        P[R("rev")] = f"={R('core')}+{R('disr')}"
        if y == "FY2026":
            # FY2026＝前三季實績（含處分業務）＋第四季估計：變動成本按第四季核心營收比例、固定成本按前三季平均季額
            F4 = f"((Seg!{c}{sr['rev']}-{I('c9_26')})/Seg!{c}{sr['rev']})"
            P[R("sal")] = f"={I('sal9')}+{SALR}*Seg!{c}{sr['rl0']}*{F4}"
            P[R("tpsc")] = f"={Q9('q9_tps')}+Seg!{c}{sr['rm']}/(1+{I('k_pm')})*{F4}"
            P[R("incc")] = f"={Q9('q9_inc')}+Seg!{c}{sr['rinc']}*{F4}"
            P[R("occ")] = f"={I('occ9')}*(1+1/3)"
            P[R("sga")] = f"={I('sga9')}*(1+1/3)"
        else:
            P[R("sal")] = f"={SALR}*(Seg!{c}{sr['rl0']}*(1-{I('cs')}*Seg!{c}{sr['a']}-Seg!{c}{sr['d']})+Seg!{c}{sr['incr']})"
            P[R("tpsc")] = f"=Seg!{c}{sr['rm']}/(1+{I('k_pm')})"
            P[R("incc")] = f"=Seg!{c}{sr['rinc']}"
            # 辦公室、銷管、折舊按服務費（核心營收扣自營媒體毛額）比例攤：比率＝前三季占營收比 ÷ 前三季服務費占營收比；媒體腿只負擔 m_opx 增量銷管
            P[R("occ")] = f"=(Seg!{c}{sr['rl']}+Seg!{c}{sr['rinc']})*({I('occ_pct')}/{SVCR}+{I('occ_dr')}*Seg!{c}{sr['t']})"
            P[R("sga")] = f"=(Seg!{c}{sr['rl']}+Seg!{c}{sr['rinc']})*({I('sga_pct')}-{I('m_opx')}*{MEDR})/{SVCR}+Seg!{c}{sr['rm']}*{I('m_opx')}"
        P[R("syn")] = "=0" if y == "FY2026" else (f"=-({I('syn27')}-{I('syn26')})*{I('syn_r')}" if y == "FY2027" else f"=-({I('syn28')}-{I('syn26')})*{I('syn_r')}")
        P[R("integ")] = {"FY2026": f"={I('int9')}+{I('int4')}-{I('gain9')}", "FY2027": f"={I('int27')}", "FY2028": f"={I('int28')}"}.get(y, "=0")
        P[R("disc")] = f"={I('dis4')}*(1-{I('dis_m')})" if y == "FY2026" else f"={R('disr')}*(1-{I('dis_m')})"
        P[R("dep")] = f"={I('dep9')}*(1+1/3)" if y == "FY2026" else f"=(Seg!{c}{sr['rl']}+Seg!{c}{sr['rinc']})*{I('dep_pct')}/{SVCR}"
        P[R("am")] = f"={I('am26')}" if y == "FY2026" else f"={I('am_run')}"
        P[R("ebit")] = f"={R('rev')}-{R('sal')}-{R('tpsc')}-{R('incc')}-{R('occ')}-{R('sga')}-{R('syn')}-{R('integ')}-{R('disc')}-{R('dep')}-{R('am')}"
        P[R("ebita")] = f"={R('ebit')}+{R('am')}"
        P[R("nopat")] = f"=MAX(0,{R('ebit')})*(1-{I('tax')})+MIN(0,{R('ebit')})"
        P[R("da")] = f"={R('dep')}+{R('am')}"; P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
        P[R("dwc")] = f"={I('wc_k')}*({R('rev')}-{Pv('rev')})" if y != "FY2026" else f"=(1-{I('wc_q4r')})*{I('q_wc9')}"
        P[R("acq")] = f"={I('acq26')}" if y == "FY2026" else f"={I('acq_run')}-{I('nci_bb')}"
        P[R("dsp")] = f"={I('disp26')}" if y == "FY2026" else "=0"
        # 買回既有非控制權益＝清償股權橋已按獲利占比扣除的權利，FCFF 再扣就重複；只留併購現金。終值採 NOPAT×(1−g/RONIC)，本來就不含這一列
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}-{R('acq')}+{R('dsp')}"
        P[R("oth")] = f"={I('oth26')}" if y == "FY2026" else f"={I('oth_net')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"; P[R("taxx")] = f"=MAX(0,{R('ebt')})*{I('tax')}"; P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = f"={R('ni')}*{I('nci_pct')}"; P[R("ni_own")] = f"={R('ni')}-{R('nci')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni_own')}/{R('shs')}"
        P[R("gate")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{R('shs')}" + ("" if y == "FY2026" else f"-{I('nci_bb')}")
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（GAAP；US$M，EPS 為美元；情境 B）：FY2024A–FY2025A 實績（OMC 單獨）、FY2026E–FY2032E 預測（合併後）；營業成本＝薪資＋第三方服務＋代墊＋辦公室＋處分業務成本；營業費用＝銷管＋綜效＋整合＋折舊攤銷").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else "未找到"
    cogs = f"{ref('sal')}+{ref('tpsc')}+{ref('incc')}+{ref('occ')}" + ("" if y in HIST else f"+{ref('disc')}")
    P[f"{c}{STR['營業成本']}"] = f"={cogs}"; P[f"{c}{STR['毛利']}"] = f"={c}{STR['營收']}-{c}{STR['營業成本']}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={c}{STR['毛利']}-{ref('ebit')}"; P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"; P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"; P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni_own')}"; P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y not in ("FY2024", "FY2026") else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "FY2025A 含重組費用 1,247.0、處分損失 547.1 與併購費用 347.3，歸屬淨利為 −54.5；FY2026 淨利年增率因基期為負不計（未找到可比值）。FY2024 年增率需 FY2023 同口徑資料，本表未列（未找到）。FY2026E 起為合併後公司，與 FY2025A 不可比。")
P.cell(23, 1, "營收依業務線（情境 B；單一報告分部之下的五大業務線；FY2026 起合併後新分類）").font = BOLD
SEGP = {"Integrated Media": "seg_im", "Advertising": "seg_adv", "Health": "seg_hea", "Public Relations": "seg_pr", "Experiential & Other": "seg_exp", "已處分與待售業務": None, "營收合計（單一報告分部）": None}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw; P.cell(rw, 1, lab)
    for y, c in YC.items():
        if y in HIST:
            P[f"{c}{rw}"] = f"={QH('rev', y)}" if lab.startswith("營收合計") else "—"
            continue
        if k: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
        elif lab.startswith("已處分"): P[f"{c}{rw}"] = f"={c}{b['disr']}"
        else: P[f"{c}{rw}"] = f"=SUM({c}{rw-6}:{c}{rw-1})"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CHKL = ["檢查：業務線營收合計 − 合併營收", "檢查：業務線營收合計 − 公司揭露合併營收（歷史年度）", "檢查：營收 − 營業成本 − 營業費用 − 營業利益", "檢查：三情境業務線營收合計 − 核心營收"]
for i, l in enumerate(CHKL): P.cell(CK + i, 1, l)
for y, c in YC.items():
    P[f"{c}{CK}"] = f"=ROUND({c}{SPR['營收合計（單一報告分部）']}-{c}{STR['營收']},6)"
    P[f"{c}{CK+1}"] = f"=ROUND({c}{SPR['營收合計（單一報告分部）']}-{QH('rev', y)},6)" if y in HIST else 0
    P[f"{c}{CK+2}"] = f"=ROUND({c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['營業費用']}-{c}{STR['營業利益']},6)"
    P[f"{c}{CK+3}"] = 0 if y in HIST else "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
CHK_ROWS = (CK, CK + 3)
# 歷史年度另列合併前業務線（舊分類，不可比）
P.cell(CK + 5, 1, "註：FY2024–FY2025 為合併前舊分類（Media & Advertising、Precision Marketing、Public Relations、Healthcare、Branding & Retail Commerce、Experiential、Execution & Support），2026 起改為五大業務線並回溯，不與預測年度並列；FY2025 Media & Advertising 10,015.9、Precision Marketing 1,938.5（10-K Note 2）。")

# ---------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：FY2026E～FY2032E；永續價值＝NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。現金流自資產負債表日（2026-09-30）起算：FY2026 只計全年 FCFF 減前三季已實現（In 頁 q_*；含營運資金季節性流出 2,315.4；第四季回流比例 wc_q4r 基準 100%，Sens 另列只回流一半），折現到股價基準日；三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄）。年度起訖日：FY(y)＝y-01-01～y-12-31。"
DR = {}
KEYS = ["start", "end", "fcff", "ytd", "frac", "t", "df", "pv"]
KLAB = ["年度起日", "年度迄日", "FCFF（全年）", "資產負債表日前已實現 FCFF（同口徑：營業現金流−股票薪酬−資本支出−併購＋處分收現−稅後業外；只在資產負債表日落在該年度內時）", "計入比例（資產負債表日之後；只用於折現時點與跨年判斷）", "折現時點（年；自股價基準日到期中）", "折現因子", "現值"]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 11
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(KEYS)}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in FC:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(KEYS, KLAB): Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in FC:
        c = YC[y]; yy = int(y[2:])
        Dp[f"{c}{DR[s]['start']}"] = f"=DATE({yy},1,1)"; Dp[f"{c}{DR[s]['end']}"] = f"=DATE({yy},12,31)"
        for k in ("start", "end"): Dp[f"{c}{DR[s][k]}"].number_format = "yyyy-mm-dd"
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        st, en = f"{c}{DR[s]['start']}", f"{c}{DR[s]['end']}"
        Dp[f"{c}{DR[s]['frac']}"] = f"=MAX(0,MIN(1,({en}-MAX({st}-1,{I('bs_date')}))/({en}-{st}+1)))"
        Dp[f"{c}{DR[s]['t']}"] = f"=MAX(0,((MAX({st},{I('bs_date')}+1)+{en})/2-{I('px_date')})/365)"
        Dp[f"{c}{DR[s]['ytd']}"] = f"=IF(AND({I('bs_date')}>={st},{I('bs_date')}<{en}),{I('q_ocf')}-{I('q_sbc')}-{I('q_capex')}-{I('q_acq')}+{I('disp26')}-{I('q_oth')}*(1-{I('tax')}),0)"
        fr = f"{c}{DR[s]['frac']}"
        Dp[f"{c}{DR[s]['pv']}"] = f"=IF(AND({fr}>0,{fr}<1),{c}{DR[s]['fcff']}-{c}{DR[s]['ytd']},{c}{DR[s]['fcff']}*{fr})*{c}{DR[s]['df']}"
    Dp.cell(DR[s]["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；FY2032 年底）"); Dp[f"K{DR[s]['pv']+1}"] = f"=(K{DR[s]['end']}-{I('px_date')})/365"
    Dp.cell(DR[s]["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊攤銷−資本支出−營運資金增加−併購＋處分收現）−FCFF（應為 0）")
    for y in FC:
        c = YC[y]
        Dp[f"{c}{DR[s]['pv']+2}"] = f"=ROUND({c}{DR[s]['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']}-PL!{c}{PR[s]['acq']}+PL!{c}{PR[s]['dsp']}),6)"
GATE = 4 + 3 * 11 + 1
Dp.cell(GATE, 1, "收支關卡：自由現金流扣股利（FY2027–FY2031 五年合計；US$M；欄 B／C／D＝情境 A／B／C）")
for col, s in zip("BCD", "ABC"):
    Dp[f"{col}{GATE}"] = f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})"
Dp.cell(GATE + 1, 1, "檢查：收支關卡 B − 逐年加總（應為 0）"); Dp[f"B{GATE+1}"] = f"=ROUND(C{GATE}-(PL!F{PR['B']['gate']}+PL!G{PR['B']['gate']}+PL!H{PR['B']['gate']}+PL!I{PR['B']['gate']}+PL!J{PR['B']['gate']}),6)"
Dp.cell(GATE + 3, 1, "終值自洽檢查（DCF 標準規格 v1.1.4；情境 B）").font = BOLD
TVC = GATE + 4

RCR_REV27, RCR_OM27 = 5, 6
# ---------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "valr", "gate", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "eqinvv", "ndebt", "dlike", "netcash", "sh_opt", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "ncid", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ttm_rev", "mult", "ev_c", "comp12", "ref1",
         "sp8", "g3h", "g3_dcf", "g3_ev", "g3_rate", "g3_rev", "g3_om", "g3_flag", "sp7", "gaph", "gap", "gap_t", "gap_m", "gap_sbc", "gap_lev", "ownh", "nciv", "own_ev", "own_mult", "own_ps", "own_ratio", "rerate", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "stale_rf",
         "sp10", "psh", "ps1", "ps2", "ps3", "ps4", "ps_med", "ps_n", "ps_note",
         "sp9", "sbch", "sbc_pv", "sbc_tv", "sbc_ev", "sbc_vps", "sbc_dcf12", "sbc_cmp", "sbc_w", "sbc_note", "sp11", "cm_be", "alt100", "sp12", "rmh"] + ["rmp%d" % i for i in range(len(RM_FIX))] + ["rmmed"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 基本流通股數）加權；目標價為 12 個月後（股價基準日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "同業 4 家（WPP、Publicis、Dentsu、Havas；少於 8 家，不做迴歸）；P/S 分母皆為毛額營收（含自營媒體與代墊），各家毛額與淨營收的差距不同（WPP 2026 前三季毛額 9,647 對淨營收 7,156 百萬英鎊），P/S 口徑只近似可比。rel_mult：" + RM_TXT + "（承重輸入，見 In 頁 cm_adj；買進的分界見本頁「評等分界」列）。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


wr = lambda s: I("tp_w" + s)
vrow("px", "現價（US$）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
vrow("dcf_tp", "DCF 目標價（情境加權；US$）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P/S 主腿；情境加權；US$）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
tier = lambda u: f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
vrow("valr", "估值評等（DCF 與 Comparable 加權，只看上檔空間）", "=" + tier(f"B{VR['up']}"))
vrow("gate", "入不敷出判定用：基準情境 FY2027–FY2031 收支合計（US$M）", f"=DCF!C{GATE}")
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["valr"]}="買進",B{VR["valr"]}="強力買進")),"收支不足",B{VR["valr"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（US$M；評價股數 × 現價）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "債務本金（US$M）", f"={I('debt')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-09-30 資產負債表；US$M；債務為本金，營業租賃不計；現金為季節性低點，DCF 的 FY2026 第四季含營運資金回流）").font = BOLD
vrow("cashx", "現金及約當現金", f"={I('cash')}")
vrow("eqinvv", "＋權益法投資與有價股權證券", f"={I('eqinv')}")
vrow("ndebt", "債務本金", f"={I('debt')}")
vrow("nciv", "非控制權益帳面（含可贖回；只用於本列以下的現行倍數）", f"={I('nci')}")
vrow("dlike", "類債務項目（退休金短絀＋離職後給付＋未付遣散，稅後；加第三季未付股利、現價日已除息的第四季股利、或有對價）× 計入比例", f"=(({I('pens')}+{I('pemp')}+{I('sevl')})*(1-{I('tax')})+{I('dvp')}+IF({I('px_date')}>={I('dv4x')},{I('dv4')}*{I('sh_basic')},0)+{I('earno')})*{I('dlk')}")
vrow("netcash", "淨現金減類債務項目（負值＝淨債務；未扣非控制權益）", f"=B{VR['cashx']}+B{VR['eqinvv']}-B{VR['ndebt']}-B{VR['dlike']}")
vrow("sh_opt", "認股權庫藏股法增加股數（M；現價高於履約價時）", f"=MAX(0,{I('opt_n')}*(1-{I('opt_k')}/{I('px')}))")
vrow("sh", "評價股數（M；流通＋PRSU＋認股權庫藏股法）", f"={I('sh_basic')}+{I('prsu')}+B{VR['sh_opt']}")
vrow("dps", "期間股利（US$/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!E{pvr}:K{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=PL!K{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    # 非控制權益按獲利占比扣整個股權價值（含淨債務），不按帳面（規格第 5 節第 8 條）；nci_mode＝0 改扣帳面
    V[f"{col}{VR['ncid']}"] = f"=IF({I('nci_mode')}=1,{I('nci_pct')}*MAX(0,{col}{VR['ev']}+$B${VR['netcash']}),{I('nci')})"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}-{col}{VR['ncid']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    # Comparable：目標日 TTM（窗口＝[股價基準日, 目標日]）：FY2026 占 w、FY2027 占 1−w
    w = f"MIN(1,(DCF!$E${DR[s]['end']}-{I('px_date')})/365)"
    V[f"{col}{VR['ttm_rev']}"] = f"={w}*PL!E{PR[s]['rev']}+(1-{w})*PL!F{PR[s]['rev']}"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['ps_med']}*{I('cm_adj')}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ttm_rev']}*{col}{VR['mult']}"   # 市值型 P/S 已只屬母公司股東，不再扣非控制權益（規格第 5 節第 2 條）
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['ev_c']}/{I('sh_basic')}"   # 同業市值＝價格×基本流通股，每股也除以基本流通股（規格第 5 節第 1 條）
    V[f"{col}{VR['ref1']}"] = f"={col}{VR['ttm_rev']}*$B${VR['ps_med']}*$B${VR['own_ratio']}/{I('sh_basic')}"
    V[f"{col}{VR['wb']}"] = f"={I('w_dcf')}*{col}{VR['dcf12']}+(1-{I('w_dcf')})*{col}{VR['comp12']}"
    V[f"{col}{VR['wc']}"] = f"={col}{VR['wb']}/$B${VR['px']}-1"
vrow("pvx", "明確期 FCFF 現值（US$M）"); vrow("tvpv", "永續價值現值（US$M）"); vrow("ev", "企業價值 EV（US$M）"); vrow("ncid", "− 非控制權益（占合併淨利比例 × 扣除前的股權價值；US$M）"); vrow("eq", "股權價值（EV＋淨現金−類債務項目−非控制權益；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標日 TTM 營收 ÷ 股數）").font = BOLD
vrow("ttm_rev", "目標日 TTM 營收（US$M；FY2026 與 FY2027 依目標日窗口加權）"); vrow("mult", "套用 P/S（同業中位 P/S × rel_mult〔cm_adj〕）"); vrow("ev_c", "Comparable 股權價值（P/S × 目標日 TTM 營收；US$M；市值口徑，不再扣非控制權益）"); vrow("comp12", "Comparable 情境目標價（P/S 主腿；US$；股權價值÷基本流通股數）")
vrow("ref1", "對照（不進加權）：同業中位 P/S × 本公司現行 P/S 相對值（US$）")
V.cell(VR["gaph"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 US$；公式組成）").font = BOLD
vrow("gap", "落差：DCF 情境 B 目標價 − Comparable 情境 B 目標價", f"=D{VR['dcf12']}-D{VR['comp12']}")
vrow("gap_t", "其中時點：DCF 自評價日滾到 12 個月後（每股價值×ke−股利）", f"=D{VR['dcf12']}-D{VR['vps0']}")
vrow("gap_m", "其中倍數：評價日 DCF 每股價值 − Comparable 目標價（DCF 隱含的 P/S 對同業 P/S × rel_mult）", f"=D{VR['vps0']}-D{VR['comp12']}")
vrow("gap_sbc", "其中股票薪酬：兩法皆以已扣股票薪酬的營業利益為基礎", 0)
vrow("gap_lev", "其中槓桿：DCF 為企業價值加淨現金；P/S 為股權口徑（同業 P/S 已含各自槓桿）", 0)
V.cell(VR["ownh"], 1, "本公司現行倍數 ÷ 同業中位數與隱含重估（原則第 47 條）").font = BOLD
vrow("own_ev", "Omnicom 現行企業價值（現價 × 評價股數 ＋ 債務 ＋ 非控制權益 − 現金；US$M）", f"=B{VR['emkt']}+B{VR['dmkt']}+B{VR['nciv']}-B{VR['cashx']}")
vrow("own_mult", "Omnicom 現行 EV ÷ FY2026E EBITA（情境 B）", f"=B{VR['own_ev']}/PL!E{PR['B']['ebita']}")
vrow("own_ps", "Omnicom 現行 P/S（%s；市值 ÷ TTM 營收至 2026-09-30）" % PPF, PP["companies"]["omnicom"]["own_ps"])
vrow("own_ratio", "現行 P/S ÷ 同業中位 P/S", f"=B{VR['own_ps']}/B{VR['ps_med']}")
vrow("rerate", "若 P/S 回到同業中位數的隱含股價變動", f"=1/B{VR['own_ratio']}-1")
V.cell(VR["g3h"], 1, "合理性關卡（工作單 G3 第 3 條；發布前必查）").font = BOLD
vrow("g3_dcf", "DCF 目標價 ÷ 現價（小於 0.25 或大於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}")
vrow("g3_ev", "三情境企業價值最小值（US$M；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_rate", "估值評等為強力買進或強力放空（1＝觸發）", f'=IF(OR(B{VR["valr"]}="強力買進",B{VR["valr"]}="強力放空"),1,0)')
vrow("g3_rev", "FY2026 營收（情境 B）對季節比推算區間中點差距（公司無營收指引；超過 10% 觸發）", f"=ABS(Recon!B{RCR_REV27}/AVERAGE(Recon!C{RCR_REV27}:D{RCR_REV27})-1)")
vrow("g3_om", "FY2026 GAAP 營業利益率對前三季實績區間中點差距（相對值，超過 10% 觸發）", f"=ABS(Recon!B{RCR_OM27}/AVERAGE(Recon!C{RCR_OM27}:D{RCR_OM27})-1)")
vrow("g3_flag", "合理性關卡是否觸發（1＝觸發）", f"=IF(OR(B{VR['g3_dcf']}<0.25,B{VR['g3_dcf']}>4,B{VR['g3_ev']}<0,B{VR['g3_rate']}=1,B{VR['g3_rev']}>0.1,B{VR['g3_om']}>0.1),1,0)")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）"); vrow("wc", "各情境上檔空間")
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ROUND(ABS({wr('A')}*C{VR['wb']}+{wr('B')}*D{VR['wb']}+{wr('C')}*E{VR['wb']}-B{VR['tp']}),6)")
V.cell(VR["stale_rf"], 1, "rf 基準日與現價日相差（交易日；超過 2 個交易日標逾期）")
V[f"B{VR['stale_rf']}"] = f"=NETWORKDAYS(MIN({I('rf_date')},{I('px_date')}),MAX({I('rf_date')},{I('px_date')}))-1"
V[f"C{VR['stale_rf']}"] = f'=IF(B{VR["stale_rf"]}>2,"逾期","未逾期")'
V.cell(VR["psh"], 1, "同業 P/S（G14：software_ai/data/relmult_hist/out/%s；價格日 %s；市值＝收盤×股數，P/S＝市值÷TTM 毛額營收，各幣別自身口徑）" % (PPF, PP["as_of"])).font = BOLD
_STALE = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in PPC["stale"]}
_NAMES = {"WPP_L": "WPP（倫敦普通股 WPP.L；便士）", "PUB": "Publicis（PUB.PA；歐元）", "DENTSU": "Dentsu（4324.T；日圓）", "HAVAS": "Havas（HAVAS.AS；歐元）"}
for i, tk in enumerate(PPC["peers"]):
    rw = VR[f"ps{i+1}"]
    _d = datetime.date.fromisoformat(_STALE.get(tk, PP["as_of"]))
    V.cell(rw, 1, _NAMES[tk]); V.cell(rw, 2, PPC["peers"][tk]).font = BLUE; V.cell(rw, 3, _d).number_format = "yyyy-mm-dd"; V.cell(rw, 4, "%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）" % (PPF, PXF, PX.DATE))
    V.cell(rw, 5, f'=IF(NETWORKDAYS(MIN(C{rw},{I("px_date")}),MAX(C{rw},{I("px_date")}))-1>2,"逾期","")')
vrow("ps_med", "同業中位數 P/S（現價日同業 P/S）", f"=MEDIAN(B{VR['ps1']}:B{VR['ps4']})")
vrow("ps_n", "家數", f"=COUNT(B{VR['ps1']}:B{VR['ps4']})")
V.cell(VR["ps_note"], 1, "G14：同業 P/S 取 %s 現價日（逾期家數 %d／%d）；WPP 擇倫敦普通股（便士）並把 TTM 營收換成便士，不用美國 ADR 列（1 ADR＝5 股、需換匯）；%s。Omnicom 自身 P/S %.4f。rel_mult：%s。" % (
    PP["as_of"], PPC["n_stale"], PPC["n_listed"],
    ("資料庫最近一季（%s）同業中位 %.2f（%d 家），現價日中位相對它 %+.1f%%" % (PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["median"], PPC["db_last_quarter"]["n_peers"], PPC["change_vs_db"] * 100)) if PPC.get("db_last_quarter") else "資料庫最近一季中位無資料",
    PP["companies"]["omnicom"]["own_ps"], "採用 %.2f（Derived）；%s" % (RM_BASE, RM_TXT)))

V.cell(VR["sbch"], 1, "股票薪酬加回 DCF 對照讀數（G5 第 3 條；只作對照，不進加權目標價；FCFF 與永續價值的營業利潤基礎各加回股票薪酬＝營收 × 股票薪酬占營收）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbch']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s_]["pv"]
    terms_ = "+".join(f"PL!{YC[y]}{PR[s_]['rev']}*DCF!{YC[y]}{DR[s_]['frac']}*DCF!{YC[y]}{DR[s_]['df']}" for y in FC)
    V[f"{col}{VR['sbc_pv']}"] = f"={I('sbc_pct')}*({terms_})"
    V[f"{col}{VR['sbc_tv']}"] = f"={I('sbc_pct')}*PL!K{PR[s_]['rev']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['sbc_ev']}"] = f"={col}{VR['ev']}+{col}{VR['sbc_pv']}+{col}{VR['sbc_tv']}"
    V[f"{col}{VR['sbc_vps']}"] = f"=({col}{VR['sbc_ev']}+$B${VR['netcash']}-IF({I('nci_mode')}=1,{I('nci_pct')}*MAX(0,{col}{VR['sbc_ev']}+$B${VR['netcash']}),{I('nci')}))/$B${VR['sh']}"
    V[f"{col}{VR['sbc_dcf12']}"] = f"={col}{VR['sbc_vps']}*(1+$B${VR['ke']})-$B${VR['dps']}"
vrow("sbc_pv", "加回股票薪酬：明確期現值（US$M）"); vrow("sbc_tv", "加回股票薪酬：永續價值現值（US$M）"); vrow("sbc_ev", "企業價值（股票薪酬加回；US$M）")
vrow("sbc_vps", "每股價值（股票薪酬加回；評價日；US$）")
vrow("sbc_dcf12", "DCF（股票薪酬加回）情境目標價（US$；12 個月後）", f"={wr('A')}*C{VR['sbc_dcf12']}+{wr('B')}*D{VR['sbc_dcf12']}+{wr('C')}*E{VR['sbc_dcf12']}")
vrow("sbc_cmp", "對照：DCF（股票薪酬加回；情境加權）相對標準 DCF 目標價的差距", f"=B{VR['sbc_dcf12']}/B{VR['dcf_tp']}-1")
vrow("sbc_w", "對照：若 DCF 改用加回讀數，加權目標價（US$）與上檔空間", f"={I('w_dcf')}*B{VR['sbc_dcf12']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['sbc_w']}/B{VR['px']}-1")
vrow("cm_be", "評等分界：加權上檔達 +25%（買進）所需的 Comparable 倍數調整係數 cm_adj（其他輸入不變；Comparable 對 cm_adj 為線性）",
     f"=((1.25*B{VR['px']}-{I('w_dcf')}*B{VR['dcf_tp']})/(1-{I('w_dcf')})*{I('sh_basic')})/(B{VR['ps_med']}*({wr('A')}*C{VR['ttm_rev']}+{wr('B')}*D{VR['ttm_rev']}+{wr('C')}*E{VR['ttm_rev']}))")
vrow("alt100", "對照：相對倍數用規格退路值 1.00 時的加權目標價（US$）、上檔空間與評等", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}/{I('cm_adj')}", f"=B{VR['alt100']}/B{VR['px']}-1", "=" + tier(f"C{VR['alt100']}"))
V.cell(VR["rmh"], 1, "歷史相對倍數逐點（本公司 P/S ÷ 同業中位 P/S；B＝資料庫值、C＝IPG 併入後兩點改用合併營收重算、D＝說明）").font = BOLD
for i, (q_, v0_, v1_) in enumerate(RM_FIX):
    if q_ in PF_TTM:
        cap_, med_ = _CAP[q_], _PM[q_]
        vrow("rmp%d" % i, q_, v0_, "=%r/(%s)/%r" % (cap_, "+".join(repr(x) for _, x in PF_TTM[q_]), med_), "市值 %s ÷ 合併近四季營收（%s）÷ 同業中位 %.3f" % (format(cap_, ",.0f"), "＋".join("%s %s" % (n_, format(x, ",.1f")) for n_, x in PF_TTM[q_]), med_))
    else:
        vrow("rmp%d" % i, q_, v0_, f"=B{VR['rmp%d' % i]}", "併購前，單獨 OMC" if q_ < IPG_Q else "")
vrow("rmmed", "中位數（C 欄為 In 頁 cm_adj 的基準）", f"=MEDIAN(B{VR['rmp0']}:B{VR['rmp0']+len(RM_FIX)-1})", f"=MEDIAN(C{VR['rmp0']}:C{VR['rmp0']+len(RM_FIX)-1})", f'=IF(ABS(C{VR["rmmed"]}-{I("cm_adj")})<0.001,"與 In 頁一致","In 頁已覆寫")')
V.cell(VR["sbc_note"], 1, "標準 DCF 把股票薪酬當費用（營業利益已扣）；加回讀數未計入加回後的稀釋，因此高估，只作與標準讀數對照；不進加權目標價、不改評等。Omnicom 股票薪酬占營收不到 1%，兩讀數差距小。")

for s in "ABC":
    for y in FC:
        c = YC[y]
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{DR[s]['t']}"
# 終值自洽檢查列（DCF 規格 v1.1.4）
tv_rows = [("終值隱含 EV／FY2032 NOPAT（倍）", f"=Val!D{VR['tvpv']}*(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1}/PL!K{PR['B']['nopat']}"),
           ("規格公式值 (1+g)×(1−g÷RONIC)÷(WACC−g)（倍）", f"=(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})"),
           ("檢查：兩者之差（應為 0）", f"=ROUND(B{TVC}-B{TVC+1},6)"),
           ("終值隱含 FY2033 再投資率（g÷RONIC）", f"=Val!B{VR['g']}/Val!B{VR['ronic']}"),
           ("FY2032 FCFF ÷ NOPAT（明確期最後一年；延伸期終點再投資對照）", f"=PL!K{PR['B']['fcff']}/PL!K{PR['B']['nopat']}"),
           ("永續價值占 EV（情境 B）", f"=Val!D{VR['tvsh']}")]
for i, (lab, f) in enumerate(tv_rows):
    Dp.cell(TVC + i, 1, lab); Dp.cell(TVC + i, 2, f)
TV_END = TVC + len(tv_rows) - 1

# ---------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；主導變數的整本重算反解在 Recon 第 4 節。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（全公司股權價值，含非控制權益；US$M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（US$M）"), ("ev_imp", "現價隱含的企業價值（US$M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B）"),
           ("mult_imp", "現價隱含的 P/S（目標日 TTM 營收；情境 B）"), ("mult_peer", "同業中位數 P/S"), ("ps", "說明：P/S 為股權口徑")]
for i, (k, lab) in enumerate(rv_rows): RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}/IF({I('nci_mode')}=1,1-{I('nci_pct')},1)"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in FC)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=IF({I('nci_mode')}=1,B{RV['px']}*Val!B{VR['sh']}/(1-{I('nci_pct')}),B{RV['px']}*Val!B{VR['sh']}+{I('nci')})-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['px']}*{I('sh_basic')}/Val!D{VR['ttm_rev']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['ps_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引、前三季實績與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。Omnicom 不給營收與利益率指引，只給合併綜效目標；說明欄的數字由公式組字。"
RCR = {}
rec_rows = [
 ("h1", "1. 合併層：FY2026（情境 B）", None),
 ("g27", "核心營收年增率（本模型對 FY2025 合併可比基期；公司前三季核心成長 7.1%）", (f"=Seg!E{SR['B']['rev']}/Seg!D{SR['B']['core']}-1", f"={Q9('q9_core')}/{Q9('q9_core','B')}-1", f"={Q9('q9_core')}/{Q9('q9_core','B')}-1", "未找到", "")),
 ("rev27", "營收（報告數；US$M）", (f"=PL!E{STR['營收']}", None, None, f"={I('cons_rev26')}", "")),
 ("om27", "GAAP 營業利益率", (f"=PL!E{STR['營業利益率']}", f"={Q9('q9_ebit')}/{Q9('q9_rev')}", f"={I('om9_adj')}", "未找到", "")),
 ("syn", "合併成本綜效（US$M；2026／2027／2028 目標 900／1,300／1,500）", ("=-PL!G%d+%s" % (b_["syn"], I("syn26")), f"={I('syn26')}", f"={I('syn28')}", "未找到", "本模型列 FY2028 計入的綜效＝2026 目標＋增量 × 實現比例；指引低高欄為 2026 與 2028 目標（Q4 2025 簡報 p.5，Interested-party）")),
 ("eps27", "GAAP 稀釋 EPS（US$）", (f"=PL!E{STR['EPS（GAAP 稀釋，美元）']}", f"={Q9('q9_eps')}", None, f"={I('cons_eps26')}", "前三季 GAAP EPS 5.77（調整後 7.25）；共識 10.18 為 StockAnalysis 預測頁 9 家平均（2026-10-26），多為調整後 EPS，與本模型 GAAP 不可比")),
 ("capex27", "資本支出（US$M）", (f"=PL!E{b_['capex']}", f"={I('q_capex')}", None, "未找到", "指引低欄為前三季實績")),
 ("h2", "2. FY2027（情境 B）", None),
 ("eps28", "GAAP 稀釋 EPS（US$）", (f"=PL!F{STR['EPS（GAAP 稀釋，美元）']}", None, None, f"={I('cons_eps27')}", "共識 11.20 為 StockAnalysis 預測頁摘要（2026-10-26；調整後口徑，與 GAAP 不可比）")),
 ("rev28", "營收（US$M）", (f"=PL!F{STR['營收']}", None, None, f"={I('cons_rev27')}", "共識 25.19B 為 StockAnalysis 預測頁摘要（2026-10-26；含處分業務退出）")),
 ("h3", "3. 賣方目標價（個別，Interested-party）", None),
 ("tp1", "賣方平均目標價（US$；本模型欄為加權目標價）", ("=Val!B%d" % VR["tp"], None, None, f"={I('cons_tp')}", "StockAnalysis 預測頁：13 家平均 101.17、中位 100、低 77、高 130，共識評等 Buy（2026-10-26；S&P Global）；個別賣方目標價未逐家列")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r; Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "指引低", "指引高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None and v != "": Rc.cell(r, j, v)
    r += 1
# FY2026 營收參照區間：前三季實績 ÷ 前三季占全年比（OMC 2024 單獨 與 OMC＋IPG 2024Q4–2025Q3 合併兩種季節比）
_rv1 = f"{Q9('q9_rev')}/(({QH('rev','FY2024')}-{I('rq4_24')})/{QH('rev','FY2024')})"
_rv2 = f"{Q9('q9_rev')}/({I('r9_cmb')}/({I('r9_cmb')}+{I('r4_cmb')}))"
Rc[f"C{RCR['rev27']}"] = f"=MIN({_rv1},{_rv2})"   # 參照低＝兩個季節比推算值較小者（2026-12-19 依獨立核對排序）
Rc[f"D{RCR['rev27']}"] = f"=MAX({_rv1},{_rv2})"
Rc[f"F{RCR['rev27']}"] = (f'="參照區間＝2026 前三季報告營收 19,228.2 ÷ 前三季占全年比（OMC 2024 單獨 72.5%：Q4 2024 4,322.2；OMC＋IPG 2025 前三季 19,096.5 對 Q4 2024 7,179.2 為 72.7%；Q4 2025 簡報 p.22）；公司無營收指引。本模型 "&TEXT(B{RCR["rev27"]},"#,##0")&"，低於參照低 "&TEXT(B{RCR["rev27"]}/C{RCR["rev27"]}-1,"0.0%")&"（第四季處分業務減少）；StockAnalysis 共識 26.0B（25.8B–26.2B，2026-10-26）。"')
Rc[f"F{RCR['om27']}"] = (f'="本模型 FY2026 GAAP 營業利益率 "&TEXT(B{RCR["om27"]},"0.0%")&"；參照低欄＝前三季 GAAP 13.3%、高欄＝前三季調整後 14.4%（Q3 簡報 p.31；第四季季節性較高）。"')
Rc[f"F{RCR['g27']}"] = (f'="本模型 FY2026 核心營收 "&TEXT(Seg!E{SR["B"]["rev"]},"#,##0")&"（FY2025 合併可比基期 "&TEXT(Seg!D{SR["B"]["core"]},"#,##0")&"，第四季核心年增假設 "&TEXT({I("g4q")},"0%")&"）；公司前三季核心有機 5.8%＋匯率 1.3%。"')
assert RCR["rev27"] == RCR_REV27 and RCR["om27"] == RCR_OM27
r += 1
Rc.cell(r, 1, "4. 反解（整本重算）：支持現價所需的主導變數值（原則第 4 條）").font = BOLD
RC_REV = r + 1
revs = json.load(open(REVS, encoding="utf-8")) if REVS and os.path.exists(REVS) else None
Rc.cell(RC_REV, 1, "主導變數（Sens 頁 AI 命題與營運參數中對加權目標價影響最大者）")
Rc.cell(RC_REV + 1, 1, "基準值"); Rc.cell(RC_REV + 2, 1, "支持現價所需值（整本重算二分／割線法；加權目標價＝現價）"); Rc.cell(RC_REV + 3, 1, "說明")
if revs:
    Rc.cell(RC_REV, 2, revs["label"]); Rc.cell(RC_REV + 1, 2, revs["base"]); Rc.cell(RC_REV + 2, 2, revs["solved"]); Rc.cell(RC_REV + 3, 2, revs["note"])
else:
    Rc.cell(RC_REV, 2, "未解（尚未跑反解）")
r = RC_REV + 5
Rc.cell(r, 1, "5. 口徑與未找到").font = BOLD
Rc.cell(r + 1, 1, "同業 P/S 取自 %s（現價日 %s；逾期 %d 家）；分母為各家毛額營收，股數與 TTM 營收取公司公告（Dentsu 股數為第三方研究報告值）；歷史相對倍數：%s；rel_mult 用 %.2f。" % (PPF, PP["as_of"], PPC["n_stale"], RM_TXT, RM_BASE))
Rc.cell(r + 2, 1, "2026 Q3（截至 2026-09-30）已滾入：資產負債表日 2026-09-30（現金、債務本金、非控制權益、股數）；DCF 的 FY2026 只計全年 FCFF 減前三季已實現。FY2025 合併可比基期為公司自編的 OMC＋IPG 算術加總（未依 S-X Article 11），第四季核心營收為推估。")
Rc.cell(r + 3, 1, "未找到：營收與利益率指引（公司不提供）、賣方 GAAP EPS 共識（資料商只列調整後口徑）、個別賣方目標價、自營媒體毛利率、AI 相關營收、客戶自製或改用平台工具的流失金額、員工利用率與計費工時；詳見 research_omnicom.md。")
RC_END = r + 3

r = RC_END + 2
Rc.cell(r, 1, "6. 股票薪酬加回 DCF 讀數（G5 第 3 條；只作對照，不進加權目標價）").font = BOLD
RC_SBC = r + 1
Rc.cell(RC_SBC, 1, "DCF 目標價（標準：股票薪酬費用化；情境加權；US$）"); Rc.cell(RC_SBC, 2, f"=Val!B{VR['dcf_tp']}")
Rc.cell(RC_SBC + 1, 1, "DCF 目標價（股票薪酬加回；情境加權；US$）"); Rc.cell(RC_SBC + 1, 2, f"=Val!B{VR['sbc_dcf12']}")
Rc.cell(RC_SBC + 2, 1, "每股價值（評價日；情境 B；標準／股票薪酬加回；US$）"); Rc.cell(RC_SBC + 2, 2, f"=Val!D{VR['vps0']}"); Rc.cell(RC_SBC + 2, 3, f"=Val!D{VR['sbc_vps']}")
Rc.cell(RC_SBC + 3, 1, "說明")
Rc.cell(RC_SBC + 3, 2, f'="股票薪酬加回使 DCF 目標價由 "&TEXT(B{RC_SBC},"0.00")&" 升至 "&TEXT(B{RC_SBC+1},"0.00")&" 美元（"&TEXT(Val!B{VR["sbc_cmp"]},"+0.0%")&"）；若改用加回讀數，加權目標價為 "&TEXT(Val!B{VR["sbc_w"]},"0.00")&" 美元（上檔 "&TEXT(Val!C{VR["sbc_w"]},"+0.0%;-0.0%")&"）。只作對照，不進加權目標價。"')
RC_END2 = RC_SBC + 3

# ---------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "token 價格高案（cps 高）只動成本一邊，標「上界」；另列價格與自動化量聯動、模型路由（改用便宜模型）的組合案（原則第 44 條），以及 rel_mult 的對照案（規格退路值 1.00、併購前中位、PS 參考讀數、本公司現行 P/S 相對值：報告 TTM 與備考 TTM），與 FY2026 第四季營運資金只回流一半的案。群組 IF_HoldEcon 不適用。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"omnicom-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS and os.path.exists(SENS) else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"], 1): Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用：Omnicom 不持有算力。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"; So.cell(2, 1, "項目"); So.cell(2, 2, "內容")
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_PriceFresh／Cached／Out_Terra／Sol／Astra、IF_TaskSucc_Terra／Sol／Astra（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", RES), ("公司申報", "10-Q 2026 Q3（SEC 0000029989-26-000026，2026-10-23）；8-K 2026-10-22 Q3 2026 新聞稿與法說簡報（0000029989-26-000024）；10-K FY2025（0000029989-26-000006，2026-02-20）；8-K 2026-02-18 Q4 2025 新聞稿與簡報（0000029989-26-000002）"),
            ("同業", "WPP：SEC 6-K（2026-10-29 Q3 Trading Update、2026-12-01 Total Voting Rights）與 20-F FY2025 XBRL；Publicis：FY2025 新聞稿（publicisgroupe.com）、Q3 2026 新聞稿（menafn 轉載）；Dentsu：決算短信 2026-02-13（group.dentsu.com）、Q3 FY2026（medianews4u 轉載）、股數取 Edison 2026-05-20；Havas：FY2025 與 H1 2026 新聞稿（havas.com）、Q3 2026（medianews4u 轉載）"),
            ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/%s（價格日 %s）" % (PPF, PP["as_of"])), ("歷史相對倍數", "software_ai/data/relmult_hist/out/omnicom.json：%s" % ("採用 %.4f：%s" % (RM_BASE, RM_TXT))),
            ("市場資料", "software_ai/data/px/%s（OMC 收盤 %s）；software_ai/data/market_params_%s.json（美 10 年期 rf %s）；Beta：Fox Business OMC 報價頁（2026-12-18）與 StockAnalysis 統計頁（2026-10-26）；賣方共識：StockAnalysis 預測頁（2026-10-26）" % (PXF, PXS, PX.DATE, RFD.isoformat())),
            ("本版事前驗證", "未做")]
for i, (a, b2) in enumerate(src_rows, 3): So.cell(i, 1, a); So.cell(i, 2, b2)

# ---------------- README 頁
Rm = SH["README"]
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
sb = SR["B"]
Rm["A1"] = (f'="Omnicom 個股模型 v{VER}｜市場輸入截止 {PXS}、財報最新年度 FY2025、最新季度 2026 Q3（資產負債表日 "&TEXT({I("bs_date")},"yyyy-mm-dd")&"）｜成品日 {VDATE}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
Rm["A3"] = (f'="命題：生成式 AI 讓創意與製作的人力變少、客戶把工作收回自製或直接用平台 AI 工具，侵蝕按人力計價的服務費；規模與資料（Acxiom、Omni、Flywheel）則可能讓代理商拿到更多自營媒體與商務毛額。本模型把核心營收拆成人力服務、自營媒體與商務、代墊三塊，情境 B 在 FY2032 的 AI 淨效果（淨營收口徑）為 "&TEXT(Seg!K{sb["net"]}/1000,"0.00")&" 十億美元（新服務 "&TEXT(Seg!K{sb["incr"]}/1000,"0.00")&" − 定價侵蝕 "&TEXT(Seg!K{sb["eros"]}/1000,"0.00")&" − 自製流失 "&TEXT(Seg!K{sb["dis"]}/1000,"0.00")&" ＋ 媒體淨增量 "&TEXT(Seg!K{sb["m_net"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!K{sb["inf"]}/1000,"0.00")&"），AI 後所需人力 "&TEXT(Seg!K{sb["hc_ai"]},"0")&" 千人（AI 前 "&TEXT(Seg!K{sb["hc0"]},"0")&" 千人）。"')
Rm["A4"] = "命題的可證偽指標：核心有機成長是否主要來自第三方服務成本（自營媒體毛額）而薪資成本占比下降、員工數是否持續減少而核心營收持平、Advertising 業務線是否持續落後、同業 WPP 的淨營收是否止跌；任何一項偏離情境區間即須重估。"
Rm["A5"] = (f'="投資建議（在自動化、價格保留、新服務、客戶自製流失與媒體淨效果五項落在情境 A 到 C 區間的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("gap")},"+0.00;-0.00")&" 美元，其中時點 "&TEXT({VB("gap_t")},"+0.00;-0.00")&"、倍數 "&TEXT({VB("gap_m")},"+0.00;-0.00")&"、股票薪酬 0、槓桿 0。"')
Rm["A7"] = (f'="二、情境 B FY2026 營收 "&TEXT(PL!E{STR["營收"]}/1000,"0.0")&" 十億美元（核心 "&TEXT(Seg!E{sb["rev"]}/1000,"0.0")&"、處分與待售 "&TEXT(PL!E{b["disr"]}/1000,"0.0")&"），GAAP 營業利益率 "&TEXT(PL!E{STR["營業利益率"]},"0.0%")&"；FY2028 合併綜效計入 "&TEXT(-PL!G{b["syn"]}+{I("syn26")},"#,##0")&" 百萬美元後 EBITA 率 "&TEXT(PL!G{b["ebita"]}/PL!G{b["rev"]},"0.0%")&"。"')
Rm["A8"] = (f'="三、每任務推論成本（Tokenomics Sol 層級）"&TEXT({I("cps")},"0.00")&" 美元，FY2032 推論成本僅占營收 "&TEXT(Seg!K{sb["inf"]}/Seg!K{sb["rev"]},"0.00%")&"；AI 對 Omnicom 的影響在人力服務的定價與流失、以及自營媒體毛額的份額，不在推論成本。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；現行 P/S "&TEXT({VB("own_ps")},"0.00")&" 倍，為同業中位數 "&TEXT({VB("ps_med")},"0.00")&" 倍的 "&TEXT({VB("own_ratio")},"0.00")&" 倍；現行 EV／FY2026E EBITA "&TEXT({VB("own_mult")},"0.0")&" 倍；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 美元；FY2032 AI 淨效果 A／B／C 為 "&TEXT(Seg!K{SR["A"]["net"]}/1000,"0.00")&"／"&TEXT(Seg!K{SR["B"]["net"]}/1000,"0.00")&"／"&TEXT(Seg!K{SR["C"]["net"]}/1000,"0.00")&" 十億美元。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Omnicom："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "單一報告分部（四個代理網路合併）；營收依公司揭露的五大業務線（Integrated Media、Advertising、Health、Public Relations、Experiential & Other）呈現，合計與合併營收差 0；FY2026 另列已處分與待售業務。"
Rm["A16"] = "命題模組為原型 L＋A：人力服務營收（時薪由 FY2026 營收、員工數與假設工時反推，Derived）＋自營媒體與商務毛額（第三方服務成本 ×（1＋加成），加成為 Assumed）＋代墊；自動化比例、價格保留率、新服務、客戶自製流失與媒體淨效果為 Assumed，情境分化依據見 In 頁。"
Rm["A17"] = "IPG 併購：FY2025 報告數只含 IPG 一個月，不可比；可比基期用公司自編的 OMC＋IPG 算術加總（扣處分與待售）。合併綜效 2026／2027／2028 目標 900／1,300／1,500 百萬美元（公司目標），本模型只計 2026 之後增量的一部分（syn_r）；整合費用 FY2026／FY2027／FY2028 分列；發行約 124.4 百萬股換 IPG，之後回購 32 億美元。Comparable 主腿為 P/S（同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 股數）；rel_mult：" + RM_TXT + "；買進與中立的 cm_adj 分界見 Val 頁「評等分界」列與 README 合理性關卡列。"
Rm["A18"] = "未做事項：股票薪酬加回 DCF 只作對照（不進加權目標價；股票薪酬占營收 0.4%，G13 不適用）；事前驗證；三層基準協調不適用（非 Siliconomics 覆蓋）；Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照不適用：Omnicom 不自建算力。"
Rm["A19"] = (f'="合理性關卡（工作單 G3 第 3 條）："&IF({VB("g3_flag")}=1,"觸發，須診斷：","未觸發；")&"DCF 目標價÷現價 "&TEXT({VB("g3_dcf")},"0.00")&"、EV 最小值 "&TEXT({VB("g3_ev")}/1000,"0.0")&" 十億美元、FY2026 營收對參照區間中點差 "&TEXT({VB("g3_rev")},"0.0%")&"、營業利益率相對差 "&TEXT({VB("g3_om")},"0.0%")&"、評等 "&{VB("valr")}&"。診斷：兩法落差主要在倍數項（同業 P/S 中位數低、rel_mult 採用 {RM_BASE:.2f}；用規格退路值 1.00 時兩法平均為 "&TEXT({VB("alt100")},"0.00")&" 美元、評等 "&{VB("alt100","D")}&"），見 Val 的落差分解與現行 P/S÷同業中位數；cm_adj 高於 "&TEXT({VB("cm_be")},"0.00")&" 為買進、低於則為中立；恆等式核對皆為 0。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率 "&TEXT({I("rf_date")},"yyyy-mm-dd")&"（與現價日相差 "&TEXT({VB("stale_rf")},"0")&" 個交易日，"&{VB("stale_rf","C")}&"）；同業 P/S 價格日 {PP["as_of"]}（逾期 {PPC["n_stale"]} 家）；無風險利率取 {RFC["source"].split("（")[0]}（全批統一，G14）。2026 Q3（截至 2026-09-30，2026-10-22 公布）已滾入。"')
Rm["A22"] = "主要失效條件（可觀察）：核心有機成長跌回 3% 以下（2026 Q1／Q2／Q3 為 3.9%／6.1%／7.2%，公司口徑）、第三方服務成本占營收持續上升而薪資成本占比下降（自營媒體取代人力服務）、員工數下降而核心營收持平、同業 WPP 淨營收 LFL 持續衰退（2026 前三季 −3.9%）、2027 綜效增量未見於利益率。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("AI 取代創意與製作工時（定價侵蝕）", "是", "a32 與 r 三情境", "薪資成本占營收、員工數"), ("客戶自製或改用平台 AI 工具", "是", "d32 三情境", "Advertising 業務線成長、大客戶流失"),
         ("自營媒體與商務毛額（份額與平台分流）", "是", "gm、u32、k_pm", "第三方服務成本、Integrated Media 成長"), ("合併綜效與整合", "是", "syn_r、int27、int28", "調整後 EBITA 率、重組費用"),
         ("推論成本", "是", "Tokenomics 任務 5 成本，Sens 上界", "毛利率")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "c9_26、g4q、tps_pct、inc_pct、k_pm、hc26、hrs、hg、rg、gm、a27、a32_A/B/C、r_A/B/C、n27、n32_A/B/C、d27、d32_A/B/C、u27、u32_A/B/C、tlen、cps、px_dec", "人力服務營收、自營媒體毛額、定價侵蝕、自製流失、新服務、推論成本、AI 後人力、五大業務線營收", "人力 × 工時 × 時薪 → 人力服務；第三方服務 ×（1＋加成）→ 媒體毛額；自動化與流失 → 侵蝕"),
      ("PL", "sal9、occ9、sga9、dep9、gain9、cs、occ_pct、sga_pct、dep_pct、m_opx、q_wc9、wc_q4r、am26、am_run、syn26–28、syn_r、int9、int4、int27、int28、dis9、dis4、dis_m、capex_pct、wc_k、acq26、acq_run、nci_bb、disp26、tax、oth26、oth_net、nci_pct", "營業利益、EBITA、FCFF、淨利、EPS", "營收 − 成本 − 綜效 − 整合 → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、股數與淨現金", "WACC、DCF、P/S Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.2（2026-12-24）：相對倍數由規格退路值 1.00 改用自身歷史（IPG 併入後兩點改用合併營收重算）；Comparable 不再扣非控制權益、每股改除以基本流通股；股權橋加扣退休金短絀、離職後給付、未付遣散、第三季未付股利、已除息的第四季股利與或有對價；買回既有非控制權益不再同時從 FCFF 與股權橋扣兩次；DCF 的非控制權益由扣帳面 642 百萬美元改為按獲利占比 3.1% 扣整個股權價值；第四季營運資金回流比例 1.0 改 0.83。v0.1（2026-12-19）：首版；結構以 Accenture（原型 L）為樣板，加自營媒體與商務一腿（A 原型）；IPG 併入後以 FY2026 為基期；資料為 CSV（data/inputs/in.csv）＋建置程式。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$K$5")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "Q9R": Q9R, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GATE": GATE, "TVC": TVC, "TV_END": TV_END, "RC_REV": RC_REV, "RC_END": RC_END, "RC_SBC": RC_SBC, "RC_END2": RC_END2, "CPS": CPS, "OWN_REL": OWN_REL, "RM_OK": RM_OK, "OWN_REL_PF": OWN_REL_PF, "RM_PRE_MED": RM_PRE_MED, "RM_PSR": RM_PSR}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
