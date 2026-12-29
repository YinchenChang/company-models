#!/usr/bin/env python3
"""Thomson Reuters 個股模型 v0.4（垂直資訊樣板：專有資料訂閱 × 模型替代；原型 S 為底；命題＋營收分部 → 損益表 → FCFF DCF＋Comparable）。
用法：python3 build_thomsonreuters.py <raw.xlsx> [--sens data/sens_v04_20261229.json] [--kreq data/kreq_v04.json] [--rowmap rowmap.json] [--set 鍵=值 ...]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。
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
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價與 rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）
_PXP = os.path.join(_SA, "data", "tools", "px.py")
_sp = importlib.util.spec_from_file_location("swai_px", _PXP); PX = importlib.util.module_from_spec(_sp); _sp.loader.exec_module(PX)
PXC, MP = PX.close("TRI"), PX.rf("US")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(MP["date"])
PXS = PXD.isoformat(); PXF = "closes_%s.csv" % PX.DATE
PPDATE = os.environ.get("TR_PEER_DATE", PX.DATE)   # 只供「以舊輸入重現前一版」使用（TR_PEER_DATE=20261127）；成品一律用 PX.DATE
PPF = "peer_ps_%s_thomsonreuters.json" % PPDATE
_PPJ = json.load(open(os.path.join(RHD, "out", PPF), encoding="utf-8"))
PP = _PPJ["companies"]["thomsonreuters"]["groups"]["all"]
PPD = _PPJ["as_of"]
_RMJ = json.load(open(os.path.join(RHD, "out", "thomsonreuters.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]; RM_METHOD = _RMJ["method_version"].split("（")[0]
PPCSV = list(csv.DictReader(open(os.path.join(RHD, "peer_ps.d", PPDATE, "thomsonreuters.csv"), encoding="utf-8-sig")))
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

# ---------------------------------------------------------------- 歷史資料（Python 常數；進 Q 頁，公式只引用 Q 頁）
D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
Q3PR = "Q3 2026 新聞稿（6-K 附件 99.1，2026-11-03；SEC 0001193125-26-444408）"
Q3MD = "Q3 2026 MD&A（6-K 附件 99.1，2026-11-02；SEC 0001193125-26-447349）附錄 A–C"
Q1PR = "Q1 2026 新聞稿（6-K，2026-05-05）附錄 A（含重編後 FY2025、FY2024 分部營收）"
Q4PR = "Q4／FY2025 新聞稿（6-K 附件 99.1，2026-02-05；SEC 0001193125-26-038480）"
Q4PR24 = "Q4／FY2024 新聞稿（2025-02-06）"
Q4PR23 = "Q4／FY2023 新聞稿（6-K 附件 99.1，2024-02；SEC 0001193125-24-027479）"
Q4PR22 = "Q4／FY2022 新聞稿（6-K 附件 99.1，2023-02-09；SEC 0001193125-23-029191）"
# 年度分部營收：FY2021–FY2023 為當年揭露（含 Global Print、舊客戶歸屬）；FY2024–FY2025 為 2026-01-01 分部重編後（Q1 2026 新聞稿附錄 A）
YR = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
SEGY = {  # 名稱: (FY2021..FY2025)
    "legal": (2712, 2803, 2807, 2902, 2843), "corp": (1440, 1536, 1620, 1875, 2023), "tax": (915, 986, 1058, 1154, 1291),
    "reu": (694, 733, 769, 832, 853), "print": (609, 592, 562, 519, 490), "elim": (-22, -23, -22, -24, -24), "rev_rep": (6348, 6627, 6794, 7258, 7476)}
# 重編前 FY2024／FY2025（Q4 2025 新聞稿；僅作對照）
SEG_OLD = {"legal": (2922, 2868), "corp": (1844, 1987), "tax": (1165, 1302)}
# 持續經營（扣 Global Print）：FY2025 6,986、FY2024 6,739（Q3 2026 MD&A 修正後）
REV_CONT = (6739, 6986)
# 9M 2026 與 9M 2025（重編後，持續經營）
S9 = {"legal": (2316, 2113), "corp": (1689, 1517), "tax": (997, 879), "reu": (673, 621), "elim": (-24, -17), "rev": (5651, 5113)}
# 調整後 EBITDA：FY2025 重編、9M 2025（重編）、9M 2026
E_FY25 = {"legal": 1354, "corp": 727, "tax": 614, "reu": 174, "cc": -252}; E_9M25 = {"legal": 1028, "corp": 564, "tax": 394, "reu": 126, "cc": -182}
E_9M26 = {"legal": 1104, "corp": 640, "tax": 424, "reu": 138, "cc": -166}
# 單季（持續經營）：Q4'25＝FY2025 − 9M 2025（Derived）；Q1'26、Q3'26 公布；Q2'26＝9M − Q1 − Q3（Derived）
QS = {"legal": (730, 756, 772, 788), "corp": (506, 608, 537, 544), "tax": (412, 410, 311, 276), "reu": (232, 212, 229, 232), "elim": (-7, -11, -6, -7), "rev": (1873, 1975, 1843, 1833)}
TTM_REV = {k: S9[k][0] - S9[k][1] + (SEGY[k][4] if k in SEGY else 0) for k in ("legal", "corp", "tax", "reu")}
TTM_E = {k: E_FY25[k] - E_9M25[k] + E_9M26[k] for k in ("legal", "corp", "tax", "reu", "cc")}
MTTM = {k: TTM_E[k] / TTM_REV[k] for k in ("legal", "corp", "tax", "reu")}
Q4E = {"legal": 326, "corp": 163, "tax": 220, "reu": 48}   # Q4 2025 重編分部 EBITDA＝FY2025 − 9M 2025（Derived）
MQ4 = {k: Q4E[k] / QS[k][0] for k in Q4E}
assert sum(TTM_REV.values()) + (-24 + 17 - 24) == 7524 and abs(sum(TTM_E.values()) - 2827) < 1.5, (TTM_REV, TTM_E)

INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------------------------------------------------------- In 頁輸入
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s 代號 TRI（Yahoo Finance 日線收盤；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤；美股掛牌）" % PXS, "US$/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 TRI：%s（單一來源，未還原股利；全批統一，G14）。美股掛牌交易所：資料商顯示 Nasdaq，工作單寫 NYSE，以資料商為準並在 README 註記" % (PXF, PXC["source"]))
add("sh_out", "流通股數（公司新聞稿）", "M股", None, 433.5, None, D0, Q3PR + "：約 433.5M 普通股（2026-10-30）；2026-05-04 股份合併後（1 股換 0.98456 股）")
add("rsu_vest", "TRSU（時間型 RSU）與已歸屬遞延股份單位（全額計入；未扣沒收）", "M股", None, 1.461, None, DE, "Q3 2026 MD&A p.21：2026-11-02 TRSU＋PRSU 合計 2.131 百萬股，依 2025 年底 TRSU 占比 63.26% 拆出 1.348；另加已歸屬遞延股份單位 0.113（附註 10）。績效型 PRSU 不進基準股數（工作單 G12 第 1 條），見下列 prsu")
add("prsu", "PRSU（績效型 RSU）流通——基準不計入；只放 Sens（假設全數達標）", "M股", None, 0.0, 0.783, AS, "Q3 2026 MD&A p.21 合計 2.131 百萬股扣估計的 TRSU 1.348；沒有達標機率證據，基準 0；高端 0.783＝全數達標計入（Sens 一案，Assumed）")
add("opt_n", "選擇權：履約價低於現價的部分", "M股", None, 0.652, None, D0, "2025 年報附註 26 分層表：履約價 54.36（34 千股）、75.96（265）、88.87（175）、102.00（178）四層低於現價，合計 652 千股、加權履約價 85.41。2026-11-02 流通合計 1.860 百萬股（Q3 2026 MD&A p.21），新增部分的履約價未揭露、未計入")
add("opt_k", "選擇權：價內部分的加權平均履約價", "US$/股", None, 85.41, None, DE, "2025 年報附註 26 分層表：履約價 54.36（34 千股）、75.96（265）、88.87（175）、102.00（178）四層低於現價，合計 652 千股、加權履約價 85.41；全部流通的加權履約價 115.75，一起平均會把價內部分蓋掉；庫藏股法：淨股數＝數量×max(0,1−履約價÷現價)")
add("cash", "現金及約當現金（2026-09-30）", "US$M", None, 1394, None, D0, Q3MD + " 淨債務表／財務狀況表")
add("cash_r", "其中受限制現金（自淨現金扣除）", "US$M", None, 129, None, D0, "Q3 2026 財報附註 11 p.57")
add("print_cash", "Global Print 51% 出售總收入（2026-10-01 交割，現金；稅與交易成本未揭露）", "US$M", 400, 500, 500, D0, Q3PR + "：約 5 億美元總收入；低端 400 為稅與成本的假設扣除（Assumed）")
add("print_stake", "保留 Westbridge Print 49% 股權與特許權利金的價值（不入營運預測）", "US$M", 0, 240, 480, AS, "依交易條件推算：51% 換約 500 → 100% 約 980、49% 約 480（Derived）；基準打五折反映保證最低報酬（對 KKR）與流動性；權利金（Professional 營收 20%）未建模；區間 0–480")
add("div_acc", "已宣告未付股利（每股 0.655；2026-12-10 付息，除息日 2026-11-18 早於現價日）", "US$M", None, 284, None, D0, Q3PR + "：季股利 0.655 × 433.5M ＝ 284（Derived 乘法）；現價已除息，現金仍在 9 月底餘額內，故視為類債")
add("debt", "債務（流動 565＋長期 3,247；2026-09-30）", "US$M", None, 3812, None, D0, Q3MD + " 淨債務表：Total debt 3,812（含 2026-09 新發 20 億）")
add("debt_h", "避險後債務高於帳面的差額（3,957 − 3,812 − 已付擔保金 44）", "US$M", None, 101, None, DE, Q3MD + " 淨債務表 p.15：避險後、不含未攤銷費用的債務 3,957；交換合約擔保金 44")
add("pref", "Series II 特別股（6,000,000 股；清償順位在普通股之前）", "US$M", None, 110, None, D0, "Q3 2026 MD&A p.21；2025 年報附註 25")
add("pens", "確定給付退休金淨缺口（負債 454 − 盈餘計畫 103）", "US$M", 351, 351, 454, D0, "Q3 2026 財報附註 14 p.61；高端＝不以盈餘計畫抵銷")
add("inv_n", "非營業投資淨額（股權投資 195＋權益法 163＋出售 FindLaw 應收款 85 − 或有對價 10）", "US$M", 270, 433, 433, D0, "Q3 2026 資產負債表與附註；低端＝不計權益法投資 163（含虧損中的 3XSQ，另有 385 的連帶保證）")
add("lease", "租賃負債（IFRS 16；流動 63＋非流動 165）", "US$M", None, 228, None, D0, Q3MD + "；IFRS 16 不分融資／營業租賃，全額計入（EBITDA 已排除租賃成本，口徑一致）")
add("dps", "每股股利（年化）", "US$/股", None, 2.62, None, D0, Q3PR + "：年化 2.62（+10%，第 33 年連續調升）")
add("rf", "無風險利率（10 年美債）", "比例", 0.045, MP["value"], 0.055, MP["tag"], "software_ai/data/market_params_%s.json（px.rf(\"US\")；全批統一，G14）：%s；%s；區間 4.5%%–5.5%% 為本模型沿用區間（Sens 另有 rf 低／高案）" % (PX.DATE, MP["source"], MP["note"]))
add("rf_date", "無風險利率資料日期", "日期", None, RFD, None, MP["tag"], "software_ai/data/market_params_%s.json US.date" % PX.DATE)
add("data_date", "資料截止日（市場輸入）", "日期", None, PXD, None, D0, "市場輸入截止日（現價、rf、同業 P/S）；財報最新季仍為 Q3 2026（研究包 2026-11-29 擷取；2026-12-02 查 SEC EDGAR 申報清單，Q3 6-K 之後無新季度實績申報）")
add("build_date", "成品日", "日期", None, datetime.date(2026, 12, 24), None, D0, "本版建置日")
add("beta_raw", "Beta（5 年；兩來源中位數）", "—", 0.19, 0.195, 0.9, D0, "兩來源（頁面約 2026-11-03）：StockAnalysis 5 年 β 0.20、Yahoo 5 年月 β 0.19，取中位數 0.195（原版只有 StockAnalysis 0.20）；區間參照另有 Motley Fool 0.51（方法不明，不入中位數，見 beta_fool）；高端 0.9 為假設（資訊服務同業的典型水準，未查核）。經濟面保留意見：β 約 0.2 對應 ke 約 7.2%，對含 AI 替代風險的資訊服務公司偏低，列為承重輸入；β 0.51 與 0.9 兩案評等不變（見 Sens）")
add("beta_fool", "Beta 區間參照：Motley Fool 0.51（方法不明；只作 Sens 一案）", "—", None, 0.51, None, D0, "Motley Fool TRI 報價頁 β 0.51（方法與期間未揭露）；不入基準中位數，Sens 以 beta_raw＝0.51 重算")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.0025, 0.009, 0.02, D0, "2026-09 新發 2033 年到期 5.75% 票據（Q3 2026 新聞稿）：5.75% − 2026-11-25 的 rf 4.85%（非發行日 rf；發行日 rf 未取得）＝0.90%（原則第 10 節第 21 條：用事件實際定價）；利差為固定輸入，rf 換到現行值後 kd＝rf＋0.90% 不再等於票面 5.75%（G14 換 rf 的機械結果，見 Val 頁 kd 列與 README）；注意：5.75% 是 2026-09 新發各券中最高者（2028 年 5.10% 票據對應較短天期，利差 0.25%）；基準取最長天期票面，偏保守，低端 0.25% 即 2028 年券 Sens 一案")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC")
add("tax", "稅率（用於 NOPAT）", "比例", 0.17, 0.20, 0.25, IP, "公司 2026 調整後盈餘稅率指引約 19%；IFRS 有效稅率 9M2026＝235÷(1,102＋235)＝17.6%、FY2025 重編＝372÷(1,225＋372)＝23.3%（Derived）；取 20%", "公司指引（調整後口徑）")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
# 2026-12-24：歷史 P/S 補齊後 PSG 有效點由 11 變 15，工具會自動改用兩讀數幾何平均。但 PSG 的分母是帳面營收年增，TRI 的帳面年增受出售事業壓低：
# FY2023 帳面 3%、有機 6%（出售 Elite 多數股權，淨處分 −3 點）；FY2025 帳面 3%、有機 7%（2024-12 出售 FindLaw 等，淨處分 −4 點）。
# 受影響的季（2023 全年與 2025 全年，至少 8 季）依規格第 5 節第 4 條剔除，剩不到 12 點，只用 PS 讀數；兩讀數平均的結果並列（rel_geo）。
_PSGX = [x["rel"] for x in RM["psg_series"] if x["rel"] is not None and x["q"][:4] not in ("2023", "2025")]
assert len(_PSGX) < 12, "剔除處分季後 PSG 有效點已達 12，須改回兩讀數幾何平均"
CM = RM["ps_reading"]; CM_LO, CM_HI = RM["ps_stats"]["min"], RM["ps_stats"]["max"]
add("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位數；乘在同業中位 P／S 上）", "倍", CM_LO, CM, CM_HI, DE,
    "讀 software_ai/data/relmult_hist/out/thomsonreuters.json（方法 %s）：PS 讀數 %.4f（%d 個有效點）；低／高＝PS 序列單季最小與最大 %.3f／%.3f。PSG 讀數 %.3f 不進基準：帳面營收年增受出售事業壓低（FY2023 帳面 3%%、有機 6%%；FY2025 帳面 3%%、有機 7%%；公司 6-K，SEC 0001193125-24-027479、0001193125-26-038480），剔除這兩年後剩 %d 點，少於 12（規格第 5 節第 4 條）。同業 S&P Global、Verisk 的歷史營收與 TRI 缺的四季已於 2026-12-24 依 SEC 申報更正，更正前基準為 0.957。歷史含 LSEG 持股期（2021–2024 市值含 LSEG 股票，PS 偏高）；RELX、WKL 只有半年資料" % (RM_METHOD, CM, RM["valid_points"]["ps"], CM_LO, CM_HI, RM["psg_reading"], len(_PSGX)))
add("ps_peer", "同業中位 P／S（現價日；Comparable 主腿）", "倍", None, PP["peer_median_ps"], None, DE, "software_ai/data/relmult_hist/out/%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；市值÷最新 TTM 營收；同業 %d 家中位數；逾期 %d 家：%s）" % (PPF, PPD, PPDATE, PP["n_peers"], PP["n_stale"], "、".join(PP["stale"]) or "無"))
add("ps_peer_date", "同業 P／S 價格日（目標日；個別同業逾期見說明）", "日期", None, datetime.date.fromisoformat(PPD), None, DE, "peer_ps JSON as_of；逾期同業 %s（照原則第 15 條標示）" % ("、".join(PP["stale"]) or "無"))
PSR_ = {r_["代號"]: r_ for r_ in PPCSV}
import statistics as _st
PS_SUB = _st.median(float(PSR_[t]["市值（百萬，幣別同左）"]) / float(PSR_[t]["最新 TTM 營收（百萬）"]) for t in ("RELX", "WKL", "FDS"))
add("ps_peer_sub", "同業中位 P／S：只用 RELX、WKL、FDS（法律稅務資訊與資料服務類；Sens 用）", "倍", None, PS_SUB, None, DE, "RELX、WKL、FDS 三家 P／S（peer_ps %s 檔）中位數；排除指數與評等類 MCO、SPGI 與 VRSK。注意：換同業組後相對倍數 rel_mult（%.3f）未重算，只作方向參考；RELX、WKL 只有半年資料" % (PPDATE, CM))
add("ps_peer_db", "同業中位 P／S：資料庫最近一季中位（對照；Sens 用）", "倍", None, PP["db_last_quarter"]["median"], None, DE, "peer_ps JSON db_last_quarter（季末 %s，%d 家）；相對現價日逾期（最近一季為 2026-06-30，資料庫尚無 2026-09-30）" % (PP["db_last_quarter"]["q"], PP["db_last_quarter"]["n_peers"]))
add("rel_geo", "相對倍數：PS 與 PSG 兩讀數幾何平均，不剔除出售事業的季（對照；Sens 用）", "倍", None, min(max(RM["geo_base"], CM_LO), CM_HI), None, DE, "relmult_hist JSON geo_base %.4f，夾在近 20 季相對 P／S 高低之間；帳面成長被出售事業壓低，PSG 偏高，所以係數偏高" % RM["geo_base"])
_h = [x["rel"] for x in RM["ps_series"] if x["rel"] is not None and x["q"][5:7] in ("06", "12") and x["n_peers"] >= 5]
add("rel_half", "相對倍數：只取 6 月底與 12 月底的季點（RELX、WKL 只有半年資料；Sens 用）", "倍", None, _st.median(_h), None, DE, "relmult_hist/out/thomsonreuters.json 的 ps_series 只取半年點（%d 點，每點有五到六家同業）中位數；RELX、WKL 只有半年資料，3 月與 9 月底的同業中位只剩四家且偏高，相對值因此偏低。規格未訂此做法，只作對照，不進基準" % len(_h))
add("rel_psg_ref", "相對倍數：PSG 讀數（只作參考，不進基準；剔除出售事業的季後有效點不足 12）", "倍", None, RM["psg_reading"], None, DE, "relmult_hist JSON psg_reading")
add("rel_gr", "相對倍數：成長比（本公司 TTM 營收年增 ÷ 同業中位；TTM，NTM 未取得）", "比例", None, RM["growth_ratio"]["value"], None, DE, "relmult_hist JSON growth_ratio（本公司 %.1f%%、同業中位 %.1f%%，%s 季末；同業只 %d 家有季資料）" % (RM["growth_ratio"]["company_g"] * 100, RM["growth_ratio"]["peer_median_g"] * 100, RM["growth_ratio"]["quarter"], RM["growth_ratio"]["n_peers"]))
# 營收基期（Verified）
for k, lab in (("legal", "Legal Professionals"), ("corp", "Corporates"), ("tax", "Tax, Audit & Accounting Professionals"), ("reu", "Reuters")):
    add("r9_" + k, f"{lab} 營收：2026 前三季", "US$M", None, S9[k][0], None, D0, Q3MD + " 附錄（Revenue by Segment，九個月）")
    add("q4_" + k, f"{lab} 營收：Q4 2025（重編）", "US$M", None, QS[k][0], None, DE, "FY2025 重編（Q1 2026 新聞稿附錄 A）減 9M 2025 重編（Q3 2026 MD&A）；兩端皆 Verified，相減為 Derived")
add("e9_elim", "分部間沖銷：2026 前三季", "US$M", None, S9["elim"][0], None, D0, Q3MD)
add("q4_elim", "分部間沖銷：Q4 2025（重編；FY2025 −24 減 9M −17）", "US$M", None, -7, None, DE, "Derived")
add("ebitda_9m", "調整後 EBITDA：2026 前三季（持續經營；含 Corporate Center −166）", "US$M", None, 2140, None, D0, Q3PR + "；9M 利益率 37.9%")
for k, lab in (("legal", "Legal Professionals"), ("corp", "Corporates"), ("tax", "Tax, Audit & Accounting Professionals"), ("reu", "Reuters")):
    add("mq4_" + k, f"{lab} Q4 調整後 EBITDA 利益率（取 Q4 2025 重編實績）", "比例", MQ4[k] - 0.02, MQ4[k], MQ4[k] + 0.02, DE, "Q4 2025 分部 EBITDA（FY2025 重編減 9M 2025 重編）÷ Q4 2025 分部營收；Q4 季節性高於全年平均，故 FY2026 Q4 用本季實績而非 TTM")
add("cc_q4", "Corporate Center 成本：Q4 2026（假設）", "US$M", 24, 27, 50, IP, "公司 2026-11-03 指引全年 190–195，減 9M2026 實績 166＝24–29，取 27；高端 50＝前三季平均 55 附近（v0.2 基準 50，當時沒有採用指引，使 FY2026 全年 216 高於指引上緣）", "公司指引（管理層）")
add("gq4", "Big 3 Q4 2026 營收年增（相對 Q4 2025 重編）", "比例", 0.075, 0.09, 0.105, AS, "前三季重編後總營收年增 10.7%／10.3%／10.6%（Derived），有機成長 8%／10%／10%；Q4 指引有機約 8%（Interested-party，只作參照）；區間涵蓋兩者")
add("gq4_r", "Reuters Q4 2026 營收年增", "比例", 0.03, 0.06, 0.09, AS, "前三季有機 6%／7%／12%（含生成式 AI 內容授權，多屬一次性交易型）；Q4 2025 有機 +5%")
add("da_q4", "折舊與攤銷：Q4 2026（軟體＋其他無形＋折舊；以 Q3 2026 計）", "US$M", 235, 250, 265, DE, "Q3 2026：軟體 202＋其他無形 23＋折舊 24＝249（Q3 2026 MD&A 調節表）；Q4 沿用")
add("da9", "折舊與攤銷：2026 前三季（軟體 596＋其他無形 72＋折舊 75）", "US$M", None, 743, None, D0, Q3MD + " 調節表")
add("opg26", "其他營業利得（9M2026 實績；Q4 假設 0；不進 NOPAT 與 DCF）", "US$M", None, 72, None, D0, Q3MD + " 調節表：Other operating gains, net (72)")
add("acq0", "已收購軟體與無形資產攤銷（FY2026：軟體 232＋其他無形約 95）", "US$M", None, 327, None, DE, "9M 軟體收購攤銷 174＋Q3 58 推 Q4≈58＝232；其他無形 72＋Q4≈23＝95（Derived）")
add("acq_dec", "已收購攤銷逐年衰減率（不含新併購）", "比例/年", 0.08, 0.15, 0.25, AS, "無證據；預測期不含併購支出（併購營收也不入預測），攤銷隨既有資產到期遞減")
add("da_int", "內部開發軟體攤銷＋折舊占營收（不含收購攤銷）", "比例", 0.080, 0.087, 0.095, DE, "FY2026E：軟體攤銷（≈798）減收購部分（232）＋折舊（≈100）≈666 ÷ 營收 ≈7.7B ＝ 8.7%；與應計資本支出 8.8%（FY2025 614÷6,986）同量級")
add("capex_pct", "資本支出＋租賃本金占營收（現金）", "比例", 0.09, 0.0985, 0.105, DE, "資本支出 9.0%＋租賃本金約 0.85%：租賃本金 FY2025 64÷6,986＝0.9%、9M2026 45÷5,651＝0.8%（Q3 2026 MD&A 自由現金流調節表）。EBITDA 已排除租賃成本、折舊加回含使用權資產，續租支出必須在現金流扣一次；低端 9.0%＝不另扣（租賃負債 228 已列債務，與其中一年有部分重疊）。資本支出：FY2025 重編 632÷6,986＝9.0%；9M2026 508÷5,651＝9.0%（Derived）；公司指引應計約 8.5–9.0%（只作參照）")
add("wc_k", "營運資金流入占營收增量比例", "比例", 0.0, 0.10, 0.20, AS, "公司現金流量表「營運資金及其他」FY2024 +176（營收增量 464）、FY2025 +43（增量 218）、9M2026 −168（Verified；Derived 比例 38%／20%／負值）；季節性大，取 10%")
add("sbc_pct", "股票薪酬占營收（只用於 DCF 加回對照與落差分解；不進目標價）", "比例", 0.015, 0.019, 0.023, DE, "9M2026 106÷5,651＝1.9%；FY2025 111÷7,476＝1.5%（2025 年報 Note 26；Derived）")
add("oth26", "FY2026 業外淨額（淨利息＋其他財務＋權益法；不含營業利得）", "US$M", -215, -190, -165, DE, "9M2026：淨利息 −137、其他財務 +19、權益法損失 −16；Q4 以 Q3 利息 −51 外推（含 2026-09 新發債）；Derived／Assumed 混合，標 Derived")
add("oth_run", "FY2027 起每年業外淨額（淨利息）", "US$M", -260, -200, -140, AS, "Q3 2026 淨利息 51／季（新增債務 20 億後約 −204／年）；現金 1.4B＋Print 現金 0.5B 的利息收入未預測")
add("sh26", "FY2026 加權稀釋股數（僅用於 EPS 顯示）", "M股", 434, 436.5, 440, DE, "9M2026 加權稀釋 439.1M、Q3 434.0M（Q3 2026 新聞稿）")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.015, 0.03, AS, "公司表示將以自由現金流 75% 回饋股東（Interested-party，口述）；FY2025 買回 1,000＝2.2%；僅影響 EPS 顯示")
# 命題模組（原型 S：專有資料訂閱 × 模型替代；變數待 unit_economics 擴充）
add("s_ttm", "GenAI 產品占年化合約值（ACV）比例：近四季平均（已內含於 TTM 利潤率）", "比例", 0.27, 0.30, 0.33, IP, "公司揭露 Q3 2025 24%、Q2 2026 30%（或 32%，逐字稿兩處不一致）、Q3 2026 34%（Q3 2026 法說逐字稿，webull 轉錄；單一來源）；四季平均約 30% 為推算（Derived）", "公司自揭 KPI；定義與涵蓋範圍未揭露（Big 3 或全公司）")
add("s_end26", "GenAI 產品占 ACV 比例：FY2026 年底", "比例", 0.35, 0.37, 0.40, AS, "Q3 2026 為 34%（Interested-party）；近一年每季約 +2 至 +4 點；年底取 37%")
add("s_max", "GenAI 產品占 ACV 比例上限", "比例", 0.70, 0.85, 1.0, AS, "無證據；上限只影響 FY2030 後")
add("dec", "GenAI 占比年增點數逐年衰減係數", "倍", 0.5, 0.7, 0.9, AS, "無證據；判斷題")
add("rec_pct", "Big 3 經常性營收占比（用於把 ACV 占比轉為營收占比）", "比例", 0.80, 0.85, 0.90, DE, "9M2026 經常性營收 4,814÷5,651＝85.2%（全公司；Q3 單季 88%）")
add("gs_legal", "Legal Professionals 席位／客戶毛成長（未扣替代）", "比例/年", 0.01, 0.03, 0.05, AS, "公司未揭露客戶或席位數（「我們不是席位計價，多為企業授權」IR 口述）；有機成長 FY2023–FY2026 約 6%→9%（Verified）無法拆出量與價")
add("gs_corp", "Corporates 席位／客戶毛成長", "比例/年", 0.02, 0.04, 0.06, AS, "同上；Corporates 有機成長 FY2025 9%、2026 前三季 10%")
add("gs_tax", "Tax, Audit & Accounting 席位／客戶毛成長", "比例/年", 0.015, 0.035, 0.055, AS, "同上；Tax 有機成長 FY2025 11%、2026 前三季 10%")
add("pu_legal", "Legal 每客戶年費的非 GenAI 價格與組合提升", "比例/年", 0.02, 0.035, 0.05, AS, "公司稱過去兩年 Westlaw Advantage 與 CoCounsel 有漲價（IR 口述，幅度未揭露）；折為每年 3.5% 為假設")
add("pu_corp", "Corporates 每客戶年費的非 GenAI 價格與組合提升", "比例/年", 0.02, 0.035, 0.05, AS, "同上")
add("pu_tax", "Tax 每客戶年費的非 GenAI 價格與組合提升", "比例/年", 0.02, 0.04, 0.055, AS, "同上；Tax 為重編後 GoSystem、SafeSend、SurePrep 等產品組合")
add("e_legal", "Legal 對通用模型／AI 原生工具替代的暴露係數", "倍", 0.7, 1.0, 1.3, AS, "以 Legal 為 1.00 基準；Anthropic 2026-02-03 法律外掛（Westlaw、Practical Law、CoCounsel 重疊）、Harvey ARR 逾 4 億美元且客戶 3,000+（2026-09，Interested-party）")
add("e_corp", "Corporates 對替代的暴露係數", "倍", 0.4, 0.7, 1.0, AS, "Corporates 含法律部門（CoCounsel Legal）與稅務、風險產品（CLEAR、Pagero 等），暴露低於 Legal；假設")
add("e_tax", "Tax, Audit & Accounting 對替代的暴露係數", "倍", 0.2, 0.5, 0.8, AS, "會計師事務所與企業稅務工作流，專有稅法內容與整合（GoSystem、SafeSend）；假設")
add("g_r", "Reuters 營收成長（FY2027 起）", "比例/年", 0.015, 0.035, 0.06, AS, "有機成長 FY2024 6%、FY2025 1%、2026 前三季 7%（含 GenAI 內容授權）；授權屬交易型、延續性未知")
add("elim_pct", "分部間沖銷占分部營收合計", "比例", 0.003, 0.0042, 0.006, DE, "9M2026 24÷(5,002＋673)＝0.42%；FY2025 24÷7,010＝0.34%")
add("tok_k", "每 1,000 美元 GenAI 產品營收對應的年 token 量", "M token／US$1k", 10, 30, 100, AS, "公司未揭露 token 量、任務量或推論成本（未找到）；以重度律師使用情境推：約 3.75 億 token／年／席位 ÷ 席位約 4,000 美元＝約 94M／US$1k（上界）；一般使用取 10–30；基準 30 為判斷題（承重 Assumed）。公司稱 LLM 成本上升、以溢價版與模型路由（Thomson LLM）抵銷（Q3 2026 法說，Interested-party）")
add("ptok", "向模型商購買的每百萬 token 混合價（Sol 層級、workload E 的新鮮／快取／輸出組合；類比）", "US$/M token", PT_LO, PT_BASE, PT_HI, AN, "Tokenomics v22.6：IF_PriceFresh／Cached／Out_Sol（1.6／0.08／8.0）依 IF_TaskTokFresh／Cached／Dec 的 workload E（6,840／18,360／2,400 token）加權＝%.4f；低端＝Luna 層級同組合 %.4f（路由到便宜模型）；高端＝Sol workload D 輸出佔比高的組合 %.4f（上界：只動成本一邊）。TR 實際向誰、以何價購買未揭露，故標類比" % (PT_BASE, PT_LO, PT_HI))
add("px_dec", "每百萬 token 市場價逐年變動（FY2027 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準 0（不降價，保守）；低端每年降 25%")
SC = {
    "rho": ("客戶人力與席位被替代的年縮減率（以 Legal 暴露＝1.00 計；FY2027 起）", "比例/年", 0.005, 0.015, 0.04, AS, "無揭露；到目前為止有機成長未見放緩（FY2024 9%→FY2025 9%→2026 前三季 9–10%，Verified）；Harvey 年增 ARR 約 2 億美元以上相對 Legal＋Corporates 法律訂閱約 4.5B 的上界約 4–5%（Analogy 推算）；三情境以替代率分化", ""),
    "ds0": ("GenAI 產品占 ACV 比例 FY2027 增加點數（之後逐年衰減）", "比例", 0.10, 0.08, 0.04, AS, "近一年 +10 點（24%→34%，Interested-party）；三情境為採用速度假設", ""),
    "prem": ("GenAI 產品相對傳統產品的每客戶年費溢價（以占比增加點數乘之成為年費提升）", "倍", 0.35, 0.30, 0.20, AS, "公司稱溢價版 CoCounsel 定價抵銷 LLM 成本（Interested-party）；溢價幅度未揭露", ""),
    "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
# 利潤率基準（TTM 持平）
for k, lab in (("legal", "Legal Professionals"), ("corp", "Corporates"), ("tax", "Tax, Audit & Accounting Professionals"), ("reu", "Reuters")):
    add("m_" + k, f"{lab} 調整後 EBITDA 利益率（近四季 TTM，含已內含的推論成本；全期持平）", "比例", MTTM[k] - 0.02, MTTM[k], MTTM[k] + 0.02, DE, "（FY2025 重編 − 9M2025 重編 ＋ 9M2026）分部 EBITDA ÷ 同期營收：%d÷%d（Q3 2026 MD&A、Q1 2026 新聞稿；原則第 35 條：比率以最近實績為起點、改善路徑只放 Sens）" % (TTM_E[k], TTM_REV[k]))
add("cc_pct", "Corporate Center 成本占營收（全期持平於 2026 指引換算值）", "比例", 0.024, 0.025, 0.034, IP, "公司 2026-11-03 指引全年 190–195 ÷ 指引換算營收約 7,650＝2.5%；低端 2.4%；高端 3.4%。9M2026 166÷5,651＝2.94%、TTM 3.1% 含 Print 剝離後的留存成本，公司指引顯示 Q4 起下降（v0.2 基準 2.94%）", "公司指引（管理層）")

for _k, _v in SETS.items():
    for _i, _row in enumerate(INP):
        if _row[0] == _k:
            INP[_i] = _row[:4] + ((datetime.date.fromisoformat(_v) if isinstance(_v, str) else _v),) + _row[5:]

ws = SH["In"]
ws["A1"] = "Thomson Reuters 個股模型 v0.4 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M，會計年度＝曆年（FY2026＝2026-01-01～2026-12-31），持續經營口徑（Global Print 已列終止營業單位）。"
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

# ---------------------------------------------------------------- Q 頁（法定申報歷史；每格一列出處）
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025"]
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報與新聞稿的歷史數字（US$M）；FY2021–FY2023 為當年揭露（含 Global Print、舊客戶歸屬），FY2024–FY2025 為 2026-01-01 分部重編後（Q1 2026 新聞稿附錄 A）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "持續經營口徑（扣 Global Print）：FY2025 6,986、FY2024 6,739（Q3 2026 MD&A）。重編前後與口徑差異見各列來源。"
QH_ = ["指標"] + YR + ["單位", "來源", "標記", "來源誘因"]
for j, h in enumerate(QH_, 1):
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
    Q.cell(rr, 7, unit); Q.cell(rr, 8, src); Q.cell(rr, 9, tag); Q.cell(rr, 10, inc)
    rr += 1


SRC_SEG = "FY2021–FY2022：" + Q4PR22 + "；FY2023：" + Q4PR23 + "；FY2024–FY2025：" + Q1PR
qrow("legal", "Legal Professionals 營收", SEGY["legal"], "US$M", SRC_SEG, D0)
qrow("corp", "Corporates 營收", SEGY["corp"], "US$M", SRC_SEG, D0)
qrow("tax", "Tax, Audit & Accounting Professionals 營收（FY2021–FY2023 名稱 Tax & Accounting Professionals）", SEGY["tax"], "US$M", SRC_SEG, D0)
qrow("reu", "Reuters 營收（FY2021–FY2023 名稱 Reuters News）", SEGY["reu"], "US$M", SRC_SEG, D0)
qrow("print", "Global Print 營收（2026-10-01 起列終止營業單位）", SEGY["print"], "US$M", SRC_SEG + "；Q3 2026 MD&A：Global Print 重分類為終止營業單位", D0)
qrow("elim", "分部間沖銷與四捨五入", SEGY["elim"], "US$M", SRC_SEG, D0)
qrow("rev_rep", "合併營收（當年揭露，含 Global Print）", SEGY["rev_rep"], "US$M", SRC_SEG, D0)
qrow("rev_cont", "合併營收（持續經營，扣 Global Print；修正後）", (None, None, None, REV_CONT[0], REV_CONT[1]), "US$M", Q3MD + "（FY2025 修正後 6,986、FY2024 6,739）", D0)
Q.cell(rr, 1, "核對：分部合計（含 Global Print）＋沖銷 − 合併營收（應為 0）"); QR["chk"] = rr
for j, col in enumerate("BCDEF", 2):
    Q.cell(rr, j, f"={col}{QR['legal']}+{col}{QR['corp']}+{col}{QR['tax']}+{col}{QR['reu']}+{col}{QR['print']}+{col}{QR['elim']}-{col}{QR['rev_rep']}")
rr += 1
Q.cell(rr, 1, "核對：持續經營分部合計（不含 Global Print）＋沖銷 − 持續經營營收（FY2024–FY2025；應為 0）"); QR["chk_c"] = rr
for j, col in ((5, "E"), (6, "F")):
    Q.cell(rr, j, f"={col}{QR['legal']}+{col}{QR['corp']}+{col}{QR['tax']}+{col}{QR['reu']}+{col}{QR['elim']}-{col}{QR['rev_cont']}")
rr += 1
qrow("legal_o", "對照：Legal 重編前（Q4 2025 新聞稿口徑）", (None, None, None, SEG_OLD["legal"][0], SEG_OLD["legal"][1]), "US$M", Q4PR, D0)
qrow("corp_o", "對照：Corporates 重編前", (None, None, None, SEG_OLD["corp"][0], SEG_OLD["corp"][1]), "US$M", Q4PR, D0)
qrow("tax_o", "對照：Tax, Audit & Accounting 重編前", (None, None, None, SEG_OLD["tax"][0], SEG_OLD["tax"][1]), "US$M", Q4PR, D0)
qrow("org", "有機營收成長（合併，當年揭露口徑）", (0.06, 0.06, 0.06, 0.07, 0.07), "比例", "FY2022：" + Q4PR22 + "（6%）；FY2023：" + Q4PR23 + "（6%）；FY2024：" + Q4PR24 + "（7%）；FY2025：" + Q4PR + "（7%）；FY2021 未找到可比口徑，以 FY2022 值占位不採用", D0)
Q.cell(QR["org"], 2, "未找到")
qrow("ebitda", "調整後 EBITDA（當年揭露，含 Global Print）", (1970, 2329, 2678, 2779, 2936), "US$M", SRC_SEG, D0)
qrow("ebitda_c", "調整後 EBITDA（FY2025 持續經營重編）", (None, None, None, "未找到", 2617), "US$M", Q3MD + " 調節表：FY2025 Revised 2,617；FY2024 重編值未找到", D0)
qrow("opm_c", "營業利益（FY2025 持續經營＝四季重編加總 488＋365＋517＋453）", (None, None, None, "未找到", 1823), "US$M", Q3MD + " 附錄 C 單季營業利益（Q1 2025 至 Q4 2025）相加", DE)
qrow("da_c", "折舊攤銷合計（FY2025 重編：軟體 720＋其他無形 98＋折舊 103）", (None, None, None, 913 + 8, 921), "US$M", Q3MD + " 調節表；FY2024：2025 年報 Note 4（含 Print）折舊 113＋軟體 618＋其他無形 91＝822", D0)
Q.cell(QR["da_c"], 5, 822)
qrow("capex_c", "資本支出（現金；FY2025 重編）", (None, None, None, 607, 632), "US$M", Q3MD + "（FY2025 Revised 632）；FY2024 607 為含 Print 口徑（" + Q4PR24 + "）", D0)
qrow("tax_c", "所得稅（持續經營；FY2025 重編）", (None, None, None, "未找到", 372), "US$M", Q3MD + " 調節表", D0)
qrow("ni_c", "持續經營淨利（FY2025 重編）", (None, None, None, "未找到", 1225), "US$M", Q3MD + " 調節表", D0)
qrow("int_c", "淨利息費用與其他財務（FY2025：143＋55）", (None, None, None, "未找到", 198), "US$M", Q3MD + " 調節表：淨利息 143、其他財務 55", DE)
qrow("sh_c", "加權稀釋股數（M；FY2025）", (None, None, None, "未找到", 449.5), "M股", Q3MD + " 調整後盈餘調節表", D0)
qrow("sbc", "股票薪酬費用", (None, None, None, 87, 111), "US$M", "2025 年報 Note 26（2025：111；2024：87）", D0)
qrow("acq", "併購支出（現金，淨）", (18, 191, 1216, 622, 843), "US$M", "FY2021：" + Q4PR22 + "；FY2022：同；FY2023：" + Q4PR23 + "（1,216）；FY2024、FY2025：2025 年報現金流量表", D0)
qrow("fcf", "自由現金流（公司定義）", (1256, 1340, 1871, 1828, 1950), "US$M", SRC_SEG, D0)
qrow("div", "普通股股利支付", (773, 834, 887, 944, 1035), "US$M", SRC_SEG + "；FY2024、FY2025：2025 年報現金流量表", D0)
qrow("bbk", "普通股買回", (1400, 1282, 1079, 639, 1000), "US$M", SRC_SEG + "；FY2024、FY2025：2025 年報現金流量表", D0)
qrow("emp", "員工數", (None, None, None, None, 27100), "人", "2025 年報 Human Capital Management（2025-12-31：Americas 14,400／APAC 8,600／EMEA 4,100）", D0)
qrow("genai", "GenAI 產品占 ACV 比例（期末）", (None, None, None, None, None), "比例", "Q3 2025 24%、Q2 2026 30% 或 32%（逐字稿兩處不一致）、Q3 2026 34%：webull 轉錄 Q3 2026 法說逐字稿；FY 年底值公司只在法說口述，未找到書面揭露", IP, "公司自揭 KPI；定義與涵蓋範圍未揭露")
Q.cell(QR["genai"], 6, "Q3 2026：34%")
rr += 1
# 單季表
Q.cell(rr, 1, "單季（持續經營）").font = BOLD
for j, h in enumerate(["指標", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026", "", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(rr + 1, j, h).font = BOLD
QQ = {}
rr += 2
SRC_Q = "Q4 2025＝FY2025 重編 − 9M2025 重編（Derived）；Q1 2026＝" + Q1PR + "；Q2 2026＝9M2026 − Q1 − Q3（Derived）；Q3 2026＝" + Q3PR
for k, lab in (("legal", "Legal Professionals"), ("corp", "Corporates"), ("tax", "Tax, Audit & Accounting Professionals"), ("reu", "Reuters"), ("elim", "分部間沖銷")):
    QQ[k] = rr
    Q.cell(rr, 1, f"單季營收：{lab}")
    for j, v in enumerate(QS[k], 2): Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 7, "US$M"); Q.cell(rr, 8, SRC_Q); Q.cell(rr, 9, DE)
    rr += 1
QQ["rev"] = rr
Q.cell(rr, 1, "單季營收：合併（持續經營）")
for j, v in enumerate(QS["rev"], 2): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 7, "US$M"); Q.cell(rr, 8, Q3MD + " 附錄 C（Revised for Global Print）"); Q.cell(rr, 9, D0)
rr += 1
QQ["chk"] = rr
Q.cell(rr, 1, "核對：單季分部合計＋沖銷 − 合併（應為 0）")
for j, col in enumerate("BCDE", 2):
    Q.cell(rr, j, f"={col}{QQ['legal']}+{col}{QQ['corp']}+{col}{QQ['tax']}+{col}{QQ['reu']}+{col}{QQ['elim']}-{col}{QQ['rev']}")
rr += 1
QQ["ttm"] = rr
Q.cell(rr, 1, "TTM 營收（Q4 2025 至 Q3 2026；US$M）"); Q.cell(rr, 2, f"=SUM(B{QQ['rev']}:E{QQ['rev']})"); Q.cell(rr, 7, "US$M"); Q.cell(rr, 8, "上列四季相加"); Q.cell(rr, 9, DE)
rr += 1


def QH(key, y):
    return f"Q!${'EF'[HIST.index(y)]}${QR[key]}"


# ---------------------------------------------------------------- Seg 頁（命題模組＋營收分部）
S = SH["Seg"]
S["A1"] = "命題模組（垂直資訊樣板；原型 S 為底）：Big 3 各分部營收＝客戶（席位）指數 × 每客戶年費；AI 淨效果＝GenAI 產品加價與滲透帶來的營收增量 − 通用模型與 AI 原生工具替代造成的客戶縮減（侵蝕）− 推論成本（Tokenomics 市場價）。"
S["A2"] = "FY2026 為前三季實績加 Q4 假設，三情境相同；情境分化自 FY2027 起（替代率 rho、GenAI 占比增加點數 ds0、年費溢價 prem）。自建變數（待 unit_economics 擴充）：客戶指數、每客戶年費溢價 prem、GenAI 占 ACV 比例 s、暴露係數 e、每 US$1k GenAI 營收 token 量 tok_k。"
SEGLAB = ["s", "ds", "cf_legal", "up_legal", "legal", "cf_corp", "up_corp", "corp", "cf_tax", "up_tax", "tax", "big3", "reu", "elim", "rev", "genai_rev", "inf", "inf_full", "extra", "incr", "eros", "net", "chk1"]
LABS = {"s": "GenAI 產品占 ACV 比例 s（期末）", "ds": "占比年增點數 ds", "cf_legal": "Legal Professionals：無 AI 對照路徑（無加價、無替代）", "up_legal": "Legal Professionals：有加價、無替代",
        "legal": "Legal Professionals", "cf_corp": "Corporates：無 AI 對照路徑", "up_corp": "Corporates：有加價、無替代", "corp": "Corporates", "cf_tax": "Tax, Audit & Accounting Professionals：無 AI 對照路徑",
        "up_tax": "Tax, Audit & Accounting Professionals：有加價、無替代", "tax": "Tax, Audit & Accounting Professionals", "big3": "Big 3 合計", "reu": "Reuters", "elim": "分部間沖銷與四捨五入", "rev": "合併營收（持續經營）",
        "genai_rev": "GenAI 產品營收（s × 經常性占比 × Big 3 營收）", "inf": "AI 淨效果之三：推論成本（全額；Tokenomics 市場價）", "inf_full": "對照：以模型商全成本計的推論成本（IF_FullCostDefault_Sol，只作成本下限，不進模型）",
        "extra": "推論成本中超出 TTM 利潤率已內含的部分（進 PL）", "incr": "AI 淨效果之二：GenAI 加價營收增量（有加價無替代 − 對照）", "eros": "AI 淨效果之一：替代侵蝕（有加價無替代 − 有替代）", "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）",
        "chk1": "檢查：Big 3＋Reuters＋沖銷 − 合併營收"}
SR = {}
SCNAME = {"A": "樂觀：替代低、GenAI 採用快且溢價高", "B": "基準", "C": "保守：替代高、採用慢且溢價低"}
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
            S[R("legal")] = f"={QH('legal', y)}"; S[R("corp")] = f"={QH('corp', y)}"; S[R("tax")] = f"={QH('tax', y)}"; S[R("reu")] = f"={QH('reu', y)}"
            S[R("elim")] = f"={QH('elim', y)}"; S[R("big3")] = f"={R('legal')}+{R('corp')}+{R('tax')}"; S[R("rev")] = f"={R('big3')}+{R('reu')}+{R('elim')}"
            S[R("chk1")] = f"={R('rev')}-{QH('rev_cont', y)}"
            continue
        n = YEARS.index(y) - YEARS.index("FY2026")
        if y == "FY2026":
            for k in ("legal", "corp", "tax"):
                S[R(k)] = f"={I('r9_'+k)}+{I('q4_'+k)}*(1+{I('gq4')})"
                S[R("cf_" + k)] = f"={R(k)}"; S[R("up_" + k)] = f"={R(k)}"
            S[R("reu")] = f"={I('r9_reu')}+{I('q4_reu')}*(1+{I('gq4_r')})"
            S[R("elim")] = f"={I('e9_elim')}+{I('q4_elim')}"
            S[R("s")] = f"={I('s_end26')}"
            S[R("ds")] = None
        else:
            for k in ("legal", "corp", "tax"):
                S[R("cf_" + k)] = f"={P_('cf_'+k)}*(1+{I('gs_'+k)})*(1+{I('pu_'+k)})"
                S[R("up_" + k)] = f"={P_('up_'+k)}*(1+{I('gs_'+k)})*(1+{I('pu_'+k)}+{I('prem_'+s)}*{R('ds')})"
                S[R(k)] = f"={P_(k)}*(1+{I('gs_'+k)}-{I('rho_'+s)}*{I('e_'+k)})*(1+{I('pu_'+k)}+{I('prem_'+s)}*{R('ds')})"
            S[R("reu")] = f"={P_('reu')}*(1+{I('g_r')})"
            S[R("ds")] = f"=MIN({I('ds0_'+s)}*{I('dec')}^{n-1},{I('s_max')}-{P_('s')})"
            S[R("s")] = f"={P_('s')}+{R('ds')}"
            S[R("elim")] = f"=-{I('elim_pct')}*({R('big3')}+{R('reu')})"
        S[R("big3")] = f"={R('legal')}+{R('corp')}+{R('tax')}"
        S[R("rev")] = f"={R('big3')}+{R('reu')}+{R('elim')}"
        S[R("genai_rev")] = f"={R('s')}*{I('rec_pct')}*{R('big3')}"
        S[R("inf")] = f"={R('genai_rev')}*{I('tok_k')}*{I('ptok')}*(1+{I('px_dec')})^{n}/1000"
        S[R("inf_full")] = f"={R('genai_rev')}*{I('tok_k')}*{TKI['IF_FullCostDefault_Sol']['values']['VR200 NVL72']['基準']}/1000"
        S[R("extra")] = f"={R('inf')}-{I('s_ttm')}*{I('rec_pct')}*{R('big3')}*{I('tok_k')}*{I('ptok')}/1000"
        S[R("incr")] = f"=({R('up_legal')}+{R('up_corp')}+{R('up_tax')})-({R('cf_legal')}+{R('cf_corp')}+{R('cf_tax')})"
        S[R("eros")] = f"=({R('up_legal')}+{R('up_corp')}+{R('up_tax')})-{R('big3')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("chk1")] = f"={R('big3')}+{R('reu')}+{R('elim')}-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：Tokenomics 價格兩欄：(1) 向模型商購買的市場價（In 頁 ptok，IF_Price*_Sol 依 workload 混合；低端 Luna 層級、高端 Sol 輸出佔比高）進模型；(2) 全成本（IF_FullCostDefault_Sol，VR200 基準）只列為「模型商自己做這件事的成本下限」對照。公司未揭露 token 量與任務量（未找到），tok_k 為承重 Assumed。").font = BOLD

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表（IFRS，持續經營，US$M）：官方報告分部為 Legal Professionals、Corporates、Tax, Audit & Accounting Professionals、Reuters、Global Print（Print 自 2026-10-01 起為終止營業單位，51% 已出售，故不併入持續經營合計；列在分部營收段供對照）。"
P["A2"] = "公司按性質列示費用、不報毛利：本頁「營業成本」＝營收減調整後 EBITDA（現金營業費用，含股票薪酬）；「毛利」＝EBITDA 層級（調整後 EBITDA；FY2026E 另含 9M 其他營業利得）；「營業費用」＝折舊與攤銷。FY2024A–FY2025A 取自 Q 頁；FY2026E 為前三季實績加 Q4 假設；FY2027E–FY2032E 為情境預測。"
PLB = ["rev", "ebx", "inf", "cc", "ebitda", "cogs", "gp", "opex", "opg", "ebit", "da", "capex", "nopat", "dwc", "fcff", "sbc", "fcf_u", "oth", "fcf_cf", "fcfl", "ebt", "taxx", "ni", "shs", "eps"]
PLL = {"rev": "營收", "ebx": "分部調整後 EBITDA 合計（TTM 利潤率；含已內含推論成本）", "inf": "推論成本中超出 TTM 已含的部分", "cc": "Corporate Center 成本", "ebitda": "調整後 EBITDA", "cogs": "營業成本（營收減調整後 EBITDA）",
       "gp": "毛利（EBITDA 層級）", "opex": "營業費用（折舊與攤銷）", "opg": "其他營業利得（一次性；不進 NOPAT）", "ebit": "營業利益（IFRS）", "da": "折舊與攤銷（含收購攤銷）", "capex": "資本支出", "nopat": "NOPAT（（營業利益−其他營業利得）×(1−稅率)；股票薪酬不加回）",
       "dwc": "營運資金增加（負值＝流入）", "fcff": "無槓桿自由現金流 FCFF", "sbc": "股票薪酬（DCF 加回對照用）", "fcf_u": "無槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬）",
       "fcf_cf": "有槓桿公司口徑自由現金流（FCFF＋股票薪酬＋稅後業外淨額；僅供對照）", "fcfl": "收支關卡用自由現金流（FCFF＋稅後業外淨額−股利）", "oth": "業外淨額（淨利息＋其他財務＋權益法）", "ebt": "稅前利益", "taxx": "所得稅", "ni": "持續經營稅後淨利", "shs": "稀釋股數（M）", "eps": "EPS（持續經營稀釋，美元）"}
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
        if y in HIST:
            P[R("rev")] = f"=Seg!{c}{sr['rev']}"
            if y == "FY2025":
                P[R("ebitda")] = f"={QH('ebitda_c', y)}"; P[R("cogs")] = f"={R('rev')}-{R('ebitda')}"; P[R("gp")] = f"={R('ebitda')}"
                P[R("da")] = f"={QH('da_c', y)}"; P[R("opex")] = f"={R('da')}"; P[R("ebit")] = f"={QH('opm_c', y)}"
                P[R("opg")] = f"={R('ebit')}-({R('ebitda')}-{R('da')})"
                P[R("capex")] = f"={QH('capex_c', y)}"; P[R("sbc")] = f"={QH('sbc', y)}"
                P[R("taxx")] = f"={QH('tax_c', y)}"; P[R("ni")] = f"={QH('ni_c', y)}"; P[R("ebt")] = f"={R('ni')}+{R('taxx')}"
                P[R("oth")] = f"={R('ebt')}-{R('ebit')}"; P[R("shs")] = f"={QH('sh_c', y)}"; P[R("eps")] = f"={R('ni')}/{R('shs')}"
                P[R("cc")] = f"=-{E_FY25['cc'] * -1}"
            else:
                for k in ("ebitda", "cogs", "gp", "da", "opex", "ebit", "opg", "capex", "sbc", "taxx", "ni", "ebt", "oth", "shs", "eps", "cc"):
                    P[R(k)] = "未找到"
                P[R("da")] = f"={QH('da_c', y)}"; P[R("capex")] = f"={QH('capex_c', y)}"; P[R("sbc")] = f"={QH('sbc', y)}"
            continue
        if y == "FY2026":
            m9 = lambda k: f"Seg!{c}{sr[k]}"
            P[R("rev")] = f"=Seg!{c}{sr['rev']}"
            q4eb = "+".join(f"{I('q4_'+k)}*(1+{I('gq4' if k != 'reu' else 'gq4_r')})*{I('mq4_'+k)}" for k in ("legal", "corp", "tax", "reu"))
            P[R("ebx")] = f"={I('ebitda_9m')}+{(-E_9M26['cc'])}+{q4eb}"
            P[R("cc")] = f"=-({E_9M26['cc'] * -1}+{I('cc_q4')})"
            P[R("inf")] = 0
            P[R("da")] = f"={I('da9')}+{I('da_q4')}"
            P[R("opg")] = f"={I('opg26')}"
            P[R("oth")] = f"={I('oth26')}"
        else:
            P[R("rev")] = f"=Seg!{c}{sr['rev']}"
            P[R("ebx")] = "=" + "+".join(f"Seg!{c}{sr[k]}*{I('m_'+k)}" for k in ("legal", "corp", "tax", "reu"))
            P[R("cc")] = f"=-{I('cc_pct')}*{R('rev')}"
            P[R("inf")] = f"=Seg!{c}{sr['extra']}"
            n = YEARS.index(y) - YEARS.index("FY2026")
            P[R("da")] = f"={I('da_int')}*{R('rev')}+{I('acq0')}*(1-{I('acq_dec')})^{n}"
            P[R("opg")] = 0
            P[R("oth")] = f"={I('oth_run')}"
        P[R("ebitda")] = f"={R('ebx')}+{R('cc')}-{R('inf')}"
        P[R("cogs")] = f"={R('rev')}-{R('ebitda')}"
        P[R("gp")] = f"={R('ebitda')}+{R('opg')}"
        P[R("opex")] = f"={R('da')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}"
        P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
        P[R("nopat")] = f"=({R('ebit')}-{R('opg')})*(1-{I('tax')})"
        P[R("dwc")] = f"=-{I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}"
        P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        P[R("fcf_u")] = f"={R('fcff')}+{R('sbc')}"
        P[R("fcf_cf")] = f"={R('fcf_u')}+{R('oth')}*(1-{I('tax')})"
        P[R("fcfl")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{I('sh_out')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni')}/{R('shs')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（IFRS，非 US GAAP；稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（IFRS，持續經營；US$M，EPS 為美元；情境 B）：FY2024A–FY2025A 實績、FY2026E–FY2032E 預測").font = BOLD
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
    P[f"{c}{STR['EPS（IFRS，非 US GAAP；稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f'=IF(AND(ISNUMBER({c}{STR["稅後淨利"]}),ISNUMBER({p}{STR["稅後淨利"]})),{c}{STR["稅後淨利"]}/{p}{STR["稅後淨利"]}-1,"未找到")' if y != "FY2024" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "稅後淨利與 EPS 為持續經營（扣終止營業的 Global Print 盈餘；FY2025 總淨利 1,502、稀釋 EPS 3.33 含 Print 與終止營業）。FY2026E 營業利益含前三季其他營業利得 72；預測期不預測併購與處分損益。")
P.cell(23, 1, "分部營收（情境 B；官方報告分部與持續經營合計）").font = BOLD
SEGP = {"營收合計（持續經營）": "rev", "Legal Professionals": "legal", "Corporates": "corp", "Tax, Audit & Accounting Professionals": "tax", "Reuters": "reu", "分部間沖銷與四捨五入": "elim"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
PRW = 24 + len(SEGP); SPR["Global Print"] = PRW
P.cell(PRW, 1, "Global Print")
P[f"C{PRW}"] = f"={QH('print', 'FY2024')}"; P[f"D{PRW}"] = f"={QH('print', 'FY2025')}"
for y in YEARS[2:]:
    P[f"{YC[y]}{PRW}"] = "終止營業（2026-10-01 起 51% 出售；不併入預測）"
CK = PRW + 2
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收")
P.cell(CK + 1, 1, "檢查：Big 3＋Reuters＋沖銷 − 合併營收（三情境）")
P.cell(CK + 2, 1, "檢查：分部合計 − 公司揭露持續經營營收（FY2024–FY2025）")
P.cell(CK + 3, 1, "檢查：Q 頁單季與年度分部合計 − 合併")
for y, c in YC.items():
    P[f"{c}{CK}"] = f"=ABS({c}{SPR['Legal Professionals']}+{c}{SPR['Corporates']}+{c}{SPR['Tax, Audit & Accounting Professionals']}+{c}{SPR['Reuters']}+{c}{SPR['分部間沖銷與四捨五入']}-{c}{SPR['營收合計（持續經營）']})"
    P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s_]['chk1']})" for s_ in "ABC") + ")"
    if y in HIST:
        P[f"{c}{CK+2}"] = f"=ABS({c}{SPR['營收合計（持續經營）']}-{QH('rev_cont', y)})"
    else:
        P[f"{c}{CK+2}"] = 0
    P[f"{c}{CK+3}"] = 0
P[f"E{CK+3}"] = f"=ABS(Q!B{QQ['chk']})+ABS(Q!C{QQ['chk']})+ABS(Q!D{QQ['chk']})+ABS(Q!E{QQ['chk']})"
CHK_ROWS = (CK, CK + 3)

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：明確期 FY2026E 剩餘期間（評價日至年底）～FY2032E；永續價值 ＝ NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。評價日＝股價基準日。三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄，不讀敏感度欄）。"
DR = {}
EXP = YEARS[2:]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 9
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(["fcff", "frac", "t", "df", "pv"])}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in EXP:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(["fcff", "frac", "t", "df", "pv"], ["FCFF", "計入比例（FY2026 只計評價日之後）", "折現時點（年）", "折現因子", "現值"]):
        Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in EXP:
        c = YC[y]
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_b", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "cashr", "ndebt", "netcash", "sh", "shb", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "rv", "psm", "ps_eq", "psc12", "mult_note", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "peerh", "pe1", "pe2", "pe3", "pe4", "pe5", "pe6", "pe_med", "pe_n", "pe_own", "pe_ratio", "pe_reval", "sp7", "dh", "d_sbc", "d_lev", "d_mult", "d_tot", "uh", "u_dcf", "u_comp", "u_adj", "u_tot", "sp8", "sbh", "sb_pvx", "sb_tvpv", "sb_ev", "sb_eq", "sb_vps0", "sb_dcf12", "sb_tp", "sb_up", "sb_tpw"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P／S 主腿：同業中位 P／S × rel_mult × 目標日 TTM 營收 ÷ 基本流通股數）加權。目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "口徑一致：PS 歷史相對值已內含本公司與同業的利潤率差，故主腿用 P／S，不套在盈餘型倍數（工作單 G6）。同業 P／S 取 " + PPF + "（價格日 " + PPD + "；逾期 " + str(PP["n_stale"]) + " 家" + ("：" + "、".join(PP["stale"]) if PP["stale"] else "") + "）；P／S 一律股權口徑。同業家數 6，不做迴歸；RELX、WKL 只有半年資料；同業會計準則見下表。")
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
vrow("gate", "收支關卡（FY2027–FY2031 自由現金流扣股利合計；US$M；情境 A／B／C）", None, *(f"=SUM(PL!F{PR[s_]['fcfl']}:J{PR[s_]['fcfl']})" for s_ in "ABC"))
vrow("gate_b", "入不敷出判定用（情境 B 收支合計；US$M）", f"=D{VR['gate']}")
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate_b"]}>=0,"通過（FY2027–FY2031 自由現金流扣股利合計為正）","不通過（資金缺口，不得買進）")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差 0.90%；利差＝票面 5.75% − 2026-11-25 rf 4.85%（非發行日 rf），本版沿用固定利差，現 rf 較高故高於票面）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（US$M；現價×評價股數）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "債務本金＋租賃負債（US$M）", f"={I('debt')}+{I('lease')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-09-30 資產負債表＋2026-10-01 Print 交割；US$M）").font = BOLD
vrow("cashx", "現金（扣受限制現金）＋Print 出售現金＋保留 49% 股權價值（×計入）＋非營業投資淨額", f"={I('cash')}-{I('cash_r')}+{I('inv_n')}+{I('print_cash')}+{I('print_stake')}")
vrow("cashr", "＋2026-10-01 至評價日的自由現金流（FY2026E 情境 B 的 FCFF＋稅後業外淨額，按天數比例；已宣告股利另列負債）", f"=(PL!E{PR['B']['fcff']}+PL!E{PR['B']['oth']}*(1-{I('tax')}))*({I('px_date')}-DATE(2026,9,30))/365")
vrow("ndebt", "債務本金（避險後）＋租賃負債＋已宣告未付股利＋特別股＋退休金淨缺口", f"={I('debt')}+{I('debt_h')}+{I('pref')}+{I('pens')}+{I('lease')}+{I('div_acc')}")
vrow("netcash", "淨現金（負值＝淨債務）", f"=B{VR['cashx']}+B{VR['cashr']}-B{VR['ndebt']}")
vrow("sh", "評價股數（M；DCF 每股用）＝流通股＋TRSU 與遞延股份單位＋PRSU（基準 0）＋價內選擇權庫藏股法淨股數", f"={I('sh_out')}+{I('rsu_vest')}+{I('prsu')}+MAX(0,{I('opt_n')}*(1-{I('opt_k')}/{I('px')}))")
vrow("shb", "基本流通股數（M；Comparable 每股用，與同業及歷史 P／S 的市值口徑一致）", f"={I('sh_out')}")
vrow("dps", "期間股利（US$/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
TVT = lambda s_: f"DCF!K{DR[s_]['pv']+1}"
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!E{pvr}:K{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=PL!K{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s)}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f'=IF({col}{VR["ev"]}>0,{col}{VR["tvpv"]}/{col}{VR["ev"]},"N/M")'
    V[f"{col}{VR['rv']}"] = f"=((DATE(2026,12,31)-{I('px_date')})/365)*PL!E{PR[s]['rev']}+(1-(DATE(2026,12,31)-{I('px_date')})/365)*PL!F{PR[s]['rev']}"
    V[f"{col}{VR['psm']}"] = f"={I('ps_peer')}*{I('cm_adj')}"
    V[f"{col}{VR['ps_eq']}"] = f"={col}{VR['rv']}*{col}{VR['psm']}"
    V[f"{col}{VR['psc12']}"] = f"={col}{VR['ps_eq']}/$B${VR['shb']}"
vrow("pvx", "明確期 FCFF 現值（US$M）"); vrow("tvpv", "永續價值現值（US$M）"); vrow("ev", "企業價值 EV（US$M）"); vrow("eq", "股權價值（EV＋淨現金；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（目標日 TTM 營收 × 同業中位 P／S × rel_mult）").font = BOLD
vrow("rv", "目標日 TTM 營收（FY2026E 剩餘天數與 FY2027E 按日數加權；US$M）")
vrow("psm", "套用倍數（同業中位 P／S，價格日 " + PPD + "，逾期 " + str(PP["n_stale"]) + " 家；分母期間 TTM；×rel_mult）")
vrow("ps_eq", "P／S 股權價值（目標日；US$M；不加淨現金、無非控制權益）"); vrow("psc12", "Comparable 情境目標價（P／S 主腿；US$；股權價值÷基本流通股數）")
vrow("mult_note", "註：本公司無盈餘型倍數對照列（同業 EV／FCF、P／FCF 未蒐集；列為未查項目，見 README），Comparable 只有 P／S 主腿。")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
V[f"C{VR['wa']}"] = f"={wr('A')}"; V[f"D{VR['wa']}"] = f"={wr('B')}"; V[f"E{VR['wa']}"] = f"={wr('C')}"; V.cell(VR["wa"], 1, "情境權重 A／B／C")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['psc12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["peerh"], 1, "同業 P／S（StockAnalysis；市值÷TTM 營收；家數 6，少於 8 不做迴歸）").font = BOLD
for j, h in enumerate(["P／S（TTM 分母）", "市值（百萬，幣別見備註）", "TTM 營收（百萬）", "收盤價日", "會計準則", "租賃處理與備註", "逾期（相對現價日超過 2 個交易日）"], 2):
    V.cell(VR["peerh"], j, h).font = BOLD
import csv as _csv
PSROWS = {r_["代號"]: r_ for r_ in PPCSV}
PEERS = [("RELX（RELX；美國 ADR，USD）", "RELX", "IFRS", "IFRS 16 租賃負債計入債務（EV 口徑；本表為股權口徑 P／S，不受影響）；半年報"),
         ("Wolters Kluwer（WKL；EUR）", "WKL", "IFRS", "同上；半年報；市值為 EUR"),
         ("Verisk（VRSK）", "VRSK", "US GAAP", "營業租賃不計入債務（US GAAP）"),
         ("FactSet（FDS）", "FDS", "US GAAP", "營業租賃不計入債務；會計年度 8 月"),
         ("S&P Global（SPGI）", "SPGI", "US GAAP", "營業租賃不計入債務"),
         ("Moody's（MCO）", "MCO", "US GAAP", "營業租賃不計入債務")]
for i, (nm, tk, acc, ls) in enumerate(PEERS):
    r_ = VR[f"pe{i+1}"]; d_ = PSROWS[tk]
    V.cell(r_, 1, nm)
    V.cell(r_, 3, float(d_["市值（百萬，幣別同左）"])).font = BLUE; V.cell(r_, 4, float(d_["最新 TTM 營收（百萬）"])).font = BLUE
    V.cell(r_, 2, f"=C{r_}/D{r_}")
    V.cell(r_, 5, datetime.date.fromisoformat(d_["價格日"])).number_format = "yyyy-mm-dd"; V.cell(r_, 5).font = BLUE
    V.cell(r_, 6, acc); V.cell(r_, 7, ls)
    V.cell(r_, 8, f'=IF(NETWORKDAYS(E{r_},{I("px_date")})-1>2,"逾期","")')
vrow("pe_med", "同業中位數 P／S（TTM）", f"=MEDIAN(B{VR['pe1']}:B{VR['pe6']})")
vrow("pe_n", "家數", f"=COUNT(B{VR['pe1']}:B{VR['pe6']})")
r_ = VR["pe_own"]; V.cell(r_, 1, "Thomson Reuters 自身（%s）P／S（市值＝現價×流通股數 %.0f；TTM 營收取公司 MD&A 持續經營口徑，見 Q 頁）" % (PXS, PXC["close"] * 433.5))
V.cell(r_, 3, f"={I('px')}*{I('sh_out')}"); V.cell(r_, 4, f"=Q!B{QQ['ttm']}"); V.cell(r_, 2, f"=C{r_}/D{r_}")
V.cell(r_, 5, PXD).number_format = "yyyy-mm-dd"; V.cell(r_, 6, "IFRS"); V.cell(r_, 7, "IFRS 16 租賃（不影響股權口徑 P／S）")
vrow("pe_ratio", "本公司現行 P／S ÷ 同業中位數", f"=B{VR['pe_own']}/B{VR['pe_med']}")
vrow("pe_reval", "調整後 Comparable 需要的相對重估（rel_mult ÷ 本公司現行相對值 − 1；僅供對照）", f"={I('cm_adj')}/B{VR['pe_ratio']}-1")
V.cell(VR["dh"], 1, "DCF 與 Comparable 的落差分解（情境 B；US$／股；公式）").font = BOLD
vrow("d_sbc", "股票薪酬：DCF 把股票薪酬當費用、不加回（DCF 加回讀數 − DCF）", f"=D{VR['sb_dcf12']}-D{VR['dcf12']}")
vrow("d_lev", "槓桿與淨債務：DCF 以 EV＋淨現金（負）取股權，P／S 主腿為股權口徑不另扣（−淨現金÷股數×(1+ke)）", f"=-B{VR['netcash']}/B{VR['sh']}*(1+B{VR['ke']})")
vrow("d_mult", "倍數與口徑殘差（P／S 主腿相對 DCF；含利潤率差、rel_mult、成長與時點、折現）", f"=D{VR['psc12']}-D{VR['dcf12']}-B{VR['d_sbc']}-B{VR['d_lev']}")
vrow("d_tot", "落差合計（Comparable 目標價 − DCF 目標價；情境 B）", f"=D{VR['psc12']}-D{VR['dcf12']}")
V.cell(VR["sbh"], 1, "DCF（股票薪酬加回）讀數：只作對照，不進加權目標價（工作單 G5 第 3 條）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbh']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]
    V[f"{col}{VR['sb_pvx']}"] = f"={col}{VR['pvx']}+SUMPRODUCT(PL!E{PR[s_]['sbc']}:K{PR[s_]['sbc']},DCF!E{DR[s_]['frac']}:K{DR[s_]['frac']},DCF!E{DR[s_]['df']}:K{DR[s_]['df']})"
    V[f"{col}{VR['sb_tvpv']}"] = f"=(PL!K{PR[s_]['nopat']}+PL!K{PR[s_]['sbc']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s_)}"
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
    Dp.cell(d["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；實際日數：FY2032 年底−評價日，÷365）"); Dp[f"K{d['pv']+1}"] = f"=(DATE(2032,12,31)-{I('px_date')})/365"
    Dp.cell(d["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊−資本支出−營運資金增加）−FCFF（應為 0）")
    for y in EXP:
        c = YC[y]
        Dp[f"{c}{d['pv']+2}"] = f"={c}{d['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']})"

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC ±1 點案例）。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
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
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party，只作參照、不作基準；找不到者寫「未找到」）。口徑不同者不判定差異。"
RCR = {}
G26 = 6986 * 1.095
rec_rows = [
 ("h1", "1. 合併層：FY2026（情境 B；公司 2026-11-03 更新指引，持續經營）", None),
 ("rev26", "營收（US$M）；公司指引：總營收成長約 9.5%（以重編 FY2025 6,986 計約 7,650；低高端同值）", ("=PL!E%d" % STR["營收"], round(G26), round(G26), "未找到", "指引為 Interested-party；共識營收 8.1B（2026-10-20，含 Global Print 的舊口徑，不可比）")),
 ("bm26", "Big 3 營收成長（%）：指引 9.5%–10.0%", ("=Seg!E%d/(Seg!D%d)-1" % (SR["B"]["big3"], SR["B"]["big3"]), 0.095, 0.10, "未找到", "指引為總成長與有機成長相同；模型 FY2026 為前三季實績＋Q4 假設（差異來自匯率與 Q4 假設）")),
 ("em26", "調整後 EBITDA 利益率：指引約 39%", ("=PL!E%d/PL!E%d" % (PR["B"]["ebitda"], PR["B"]["rev"]), 0.39, 0.39, "未找到", "指引含 Print 終止營業效果；Q4 指引約 42%（Interested-party，只作參照）")),
 ("cc26", "Corporate Center 成本（US$M）：指引 190–195", ("=-PL!E%d" % PR["B"]["cc"], 190, 195, "未找到", "模型以前三季實績 166＋Q4 假設 27；差距屬假設，不向指引收斂")),
 ("capex26", "資本支出占營收：指引（應計）8.5%–9.0%", ("=In!E%d" % IR["capex_pct"], 0.085, 0.09, "未找到", "模型為現金口徑 9.0%（9M 實績）加租賃本金 0.85%")),
 ("fcf26", "自由現金流（公司定義，US$M）：指引約 2,100", ("=PL!E%d+PL!E%d*(1-%s)-PL!E%d*0" % (PR["B"]["fcff"], PR["B"]["oth"], I("tax"), PR["B"]["sbc"]), 2100, 2100, "未找到", "模型為 FCFF＋稅後業外淨額（已扣租賃本金、未扣優先股股利），口徑不同，不判定差異")),
 ("h2", "2. 共識（口徑不同，不判定）", None),
 ("c1", "EPS 共識（調整後）2026：4.43（高 4.57、低 4.30；18 位分析師，S&P Global；StockAnalysis 2026-10-20，財報前，只作歷史對照）", ("—", None, None, None, "本模型為 IFRS 持續經營 EPS，不與調整後共識直接比較")),
 ("c2", "賣方平均目標價：121.79（低 100、高 146、中位 122；18 家；2026-10-22；財報前）", ("=Val!B%d" % VR["tp"], None, None, 121.79, "同日期可引用的平均目標價在 Q3 財報（2026-11-03）後未找到更新")),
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
Rc.cell(r + 2, 1, "同業 P／S 價格日 " + PPD + "（收盤價讀 data/px/" + PXF + "，股數與 TTM 營收讀 data/px/peer_fundamentals_" + PPDATE + ".csv；逾期 " + str(PP["n_stale"]) + " 家）；家數 6，少於 8 不做迴歸；RELX、WKL 只有半年資料，歷史 PSG 剔除出售事業的季後有效點不足 12，rel_mult 只用 PS 讀數；2021–2024 歷史中本公司市值含 LSEG 持股，PS 偏高。未取得 NTM 口徑倍數，以 TTM 代理。")
Rc.cell(r + 3, 1, "4. 最新已公布季為 Q3 2026（截至 2026-09-30，2026-11-03 公布）；Q4／FY2026 預計 2027-02 公布。")
Rc.cell(r + 4, 1, "5. 分部重編：2026-01-01 起客戶在 Legal／Corporates／Tax 之間重新歸屬，FY2024–FY2025 以重編後數字列示；FY2021–FY2023 為當年揭露口徑，與重編後不可逐項比較。Global Print 自 Q3 2026 起為終止營業單位，FY2025 持續經營營收修正為 6,986。")
Rc.cell(r + 5, 1, "6. 未找到清單：見 README「未找到／未查」與 research_thomsonreuters.md 第 9 節；另客戶或席位數、token 量與推論成本、GenAI 營收的書面揭露、FY2024 持續經營重編 EBITDA 與營業利益、FY2027 以後指引與共識皆未找到。")
Rc.cell(r + 7, 1, "7. 其他對照與註記").font = BOLD
Rc.cell(r + 8, 1, "GenAI ACV 占比：Q3 2026 34%（逐字稿單一來源）；前一季逐字稿兩處分別寫 30% 與 32%，未能裁定；公司 Q3 新聞稿不含此數。此為 Interested-party 自揭 KPI，定義與涵蓋範圍（Big 3 或全公司）未揭露。")
Rc.cell(r + 9, 1, "FY2026E 其他營業利得 72 為前三季實績，Q4 假設 0；Print 出售稅前利得預計入 Q4 終止營業損益，不在持續經營預測內。")
Rc.cell(r + 10, 1, "債務成本對照：2026-09 新發 2033 年票據 5.75%、2028 年票據 5.10%（Verified）；模型利差 0.90% 取自 2033 年票面（5.75%，為 2026-09 新發各券中最高者）與 2026-11-25 的 rf 4.85% 之差（非發行日 rf；發行日 rf 未取得），kd＝現 rf＋0.90%（本版 rf " + format(MP["value"] * 100, ".2f") + "% 時 " + format((MP["value"] + 0.009) * 100, ".2f") + "%，高於票面）；Sens 另列 2028 年券 5.10%（利差 0.25%）一案。")
Rc.cell(r + 6, 1, "評價日（" + PXS + "）與淨現金日（2026-09-30）之間 %d 天的自由現金流：v0.3 起按天數滾進淨現金（Val 頁「2026-10-01 至評價日的自由現金流」），不再漏計" % (PXD - datetime.date(2026, 9, 30)).days + "（用模型現金流分攤，不是公司實績；明確期只計評價日之後）。永續價值折現期用實際日數。")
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
Rc.cell(r + 14 + nk + 4, 1, f'="DCF（股票薪酬加回）目標價（情境加權）"&TEXT(Val!B{VR["sb_tp"]},"0.00")&" 美元，相對現價 "&TEXT(Val!B{VR["sb_up"]},"0.0%")&"；不加回 DCF 目標價 "&TEXT(Val!B{VR["dcf_tp"]},"0.00")&" 美元；股票薪酬占營收約 "&TEXT({I("sbc_pct")},"0.0%")&"。"')

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon；he_all）本模型不適用：資訊服務公司不持有算力，推論成本為向模型商購買。"
fp = fp0
BUILD_ID = f"thomsonreuters-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"], 1):
    Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用。psg_only 案：PSG 讀數剔除出售事業的兩年後只剩 7 個有效點（不足 12），未列；資料庫未剔除時有 15 點、讀數 1.90。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_PriceFresh／Cached／Out_Luna／Terra／Sol、IF_TaskTokFresh／Cached／Dec、IF_FullCostDefault_Sol（data/tokenomics_snapshot_v22.6.json；tk_names.txt）"),
            ("研究包", "software_ai/thomsonreuters/data/research_thomsonreuters.md、facts_thomsonreuters.csv"),
            ("公司申報", "Thomson Reuters 6-K 附件 99.1（2026-11-03 Q3 2026；2026-08 Q2 2026；2026-05-05 Q1 2026；2026-02-05 Q4／FY2025）；Q3 2026 MD&A 與財務報表（2026-11-02）；2025 年報（Form 40-F，2026-03-05）；FY2021–FY2024 Q4 新聞稿"),
            ("同業倍數", "software_ai/data/relmult_hist/out/" + PPF + "（來源檔 peer_ps.d/" + PPDATE + "/thomsonreuters.csv；價格＝" + PXF + "，股數與 TTM 營收見 data/px/peer_fundamentals_" + PPDATE + ".csv）；歷史相對倍數 out/thomsonreuters.json（方法 " + RM_METHOD + "）"),
            ("市場資料", "現價：software_ai/data/px/" + PXF + "（TRI，" + PXS + "）；無風險利率：software_ai/data/market_params_" + PX.DATE + ".json（美 10 年期，" + MP["date"] + "）"),
            ("本版事前驗證", "未做（工作單 G11：本版未做先驗）")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = (f'="Thomson Reuters 個股模型 v{VER}｜資料截止 "&TEXT({I("data_date")},"yyyy-mm-dd")&"（最新已公布季 Q3 2026，截至 2026-09-30）｜成品日 "&TEXT({I("build_date")},"yyyy-mm-dd")&"｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
SB = SR["B"]
Rm["A3"] = (f'="命題：專有資料訂閱 × 模型替代。Big 3 營收＝客戶（席位）指數 × 每客戶年費；AI 淨效果＝GenAI 產品加價與滲透的營收增量 − 通用模型與 AI 原生法律工具替代造成的客戶縮減 − 推論成本。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!K{SB["net"]}/1000,"0.00")&" 十億美元（營收增量 "&TEXT(Seg!K{SB["incr"]}/1000,"0.00")&" − 替代侵蝕 "&TEXT(Seg!K{SB["eros"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!K{SB["inf"]}/1000,"0.00")&"）。"')
Rm["A4"] = "命題的可證偽指標：Big 3 有機營收成長（連續兩季低於 8% 即須重估替代率）、GenAI 產品占 ACV 比例的季增、經常性營收占比、調整後 EBITDA 利益率（含 LLM 成本）、併購支出；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在替代率落在情境 A 到 C 區間、每 1,000 美元 GenAI 營收的 token 量 "&TEXT({I("tok_k")},"0")&" 百萬為 Assumed、價格取 Tokenomics 市場價且不降價的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("val_rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）；收支關卡（FY2027–FY2031 自由現金流扣股利合計，情境 B）"&TEXT({VB("gate_b")}/1000,"0.0")&" 十億美元"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("d_tot")},"0.0")&" 美元＝股票薪酬 "&TEXT({VB("d_sbc")},"0.0")&"、淨債務口徑 "&TEXT({VB("d_lev")},"0.0")&"、倍數與口徑殘差 "&TEXT({VB("d_mult")},"0.0")&"。"')
Rm["A7"] = (f'="二、情境 B FY2026 營收 "&TEXT(PL!E{STR["營收"]}/1000,"0.00")&" 十億美元，公司指引（總成長約 9.5%）換算約 "&TEXT(Recon!C{RCR["rev26"]}/1000,"0.00")&" 十億美元（Recon）；Big 3 FY2027 營收年增 "&TEXT(Seg!F{SB["big3"]}/Seg!E{SB["big3"]}-1,"0.0%")&"（FY2026 "&TEXT(Seg!E{SB["big3"]}/Seg!D{SB["big3"]}-1,"0.0%")&"）。"')
Rm["A8"] = (f'="三、情境 B FY2032 推論成本全額 "&TEXT(Seg!K{SB["inf"]}/Seg!K{SB["genai_rev"]},"0.0%")&" 占 GenAI 產品營收（公司未揭露 token 量，tok_k 為承重 Assumed，基準 "&TEXT({I("tok_k")},"0")&"，區間見 Sens）；以模型商全成本計僅約 "&TEXT(Seg!K{SB["inf_full"]}/Seg!K{SB["genai_rev"]},"0.0%")&"（只作下限對照）。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、上檔空間 "&TEXT({VB("u_tot")},"0.0%")&"＝DCF 貢獻 "&TEXT({VB("u_dcf")},"0.0%")&"＋未調整 Comparable 貢獻 "&TEXT({VB("u_comp")},"0.0%")&"＋相對倍數調整貢獻 "&TEXT({VB("u_adj")},"0.0%")&"；相對倍數 rel_mult＝"&TEXT({I("cm_adj")},"0.00")&"（只有 PS 讀數，Derived；PSG 讀數 "&TEXT({I("rel_psg_ref")},"0.00")&" 受出售事業扭曲，只作參考），套在同業中位 P／S 上（口徑一致，G6）；本公司現行 P／S 為同業中位數的 "&TEXT({VB("pe_ratio")},"0.00")&" 倍。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Thomson Reuters："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方報告分部五個（Legal Professionals、Corporates、Tax, Audit & Accounting Professionals、Reuters、Global Print）；Global Print 自 Q3 2026 起為終止營業單位（51% 於 2026-10-01 出售），預測為持續經營四分部，Print 列在分部營收段供對照。"
Rm["A16"] = "命題變數（客戶指數、年費溢價 prem、GenAI 占 ACV 比例 s、暴露係數 e、tok_k）為本模型自建，標「待 unit_economics 擴充」；公司未揭露客戶或席位數，Big 3 營收只能以指數表示。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照（價格為 IF_Price*_Sol 依 workload 混合，標類比），不自行估 token 價格；公司未揭露 token 量與推論成本（未找到），tok_k 為承重 Assumed。"
Rm["A18"] = "未做事項：事前驗證（本版跳過）；三層基準協調不適用：非 Siliconomics 覆蓋；Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照不適用：Thomson Reuters 不自建算力；併購與處分（含 Print 剩餘 49% 與權利金）不入預測。"
Rm["A19"] = (f'="DCF（股票薪酬加回）每股價值（情境 B，評價日）"&TEXT({VB("sb_vps0","D")},"0.00")&" 美元、目標價（情境加權）"&TEXT({VB("sb_tp")},"0.00")&" 美元（相對現價 "&TEXT({VB("sb_up")},"0.0%")&"），不加回的 DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元；僅作對照，不進加權目標價。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率日期 "&TEXT({I("rf_date")},"yyyy-mm-dd")&IF(NETWORKDAYS({I("rf_date")},{I("px_date")})-1>2,"（逾期）","（相差 "&(NETWORKDAYS({I("rf_date")},{I("px_date")})-1)&" 個交易日）")&"；同業 P／S 價格日 "&TEXT(MIN(Val!E{VR["pe1"]}:E{VR["pe6"]}),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Val!E{VR["pe1"]}:E{VR["pe6"]}),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!H{VR["pe1"]}:H{VR["pe6"]},"逾期")&" 家；股數取公司新聞稿（2026-10-30）；財報最新季仍為 Q3 2026（2026-12-02 查 SEC EDGAR 無新季度實績）。"')
Rm["A22"] = (f'="主要失效條件（可觀察）：Big 3 有機成長連續兩季低於 8%；GenAI 占 ACV 比例季增轉為 0；Legal Professionals 調整後 EBITDA 利益率在 Q4 2026 未回到 2025 年同期水準；每 1,000 美元 GenAI 營收的推論成本超過本頁基準 "&TEXT(Seg!K{SB["inf"]}/Seg!K{SB["genai_rev"]},"0.0%")&"。"')
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("通用模型與 AI 原生法律工具替代（Anthropic 法律外掛、Harvey、Legora）", "是", "rho 三情境與暴露係數", "Big 3 有機成長、GenAI 占 ACV 比例"), ("推論成本侵蝕利潤率", "是", "tok_k、ptok 與 Tokenomics 市場價", "Legal 與 Corporates EBITDA 利益率"),
         ("定價模式（企業授權為主、無席位計價）與 CoCounsel 溢價版", "部分", "以每客戶年費溢價 prem 與 GenAI 占比代理", "CoCounsel 活躍使用者、溢價版占比"), ("併購與處分（Print 49% 保留與權利金、後續 bolt-on）", "否", "預測期不含併購營收與支出", "併購支出、Print 權利金"), ("終止營業、重編與股份合併造成的口徑落差", "部分", "以持續經營口徑與重編分部建模", "公司後續是否再次重編")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "gs_*、pu_*、e_*、rho_A／B／C、ds0_A／B／C、prem_A／B／C、s_end26、tok_k、ptok、px_dec、g_r", "Big 3 營收（客戶指數×年費）、GenAI 營收、推論成本、AI 淨效果", "客戶指數 × 每客戶年費（含 GenAI 溢價）−替代 → Big 3；GenAI 營收 × token × 市場價 → 推論成本"),
      ("PL", "m_*（TTM 利潤率）、cc_pct、da_int、acq0、capex_pct、wc_k、tax、oth_run", "調整後 EBITDA、營業利益、FCFF、淨利、EPS", "分部營收 × 利潤率 − Corporate Center − 超額推論成本 → EBITDA → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、ps_peer、print_stake", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業 P／S × rel_mult × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.4（2026-12-29）Gemini 稽核第 34 批修正：淨債務補上避險後債務差額 101、受限制現金 129、特別股 110、退休金淨缺口 351，並加回非營業投資 433（合計 −258 百萬美元）；股份獎酬改用 2026-11-02 數字，選擇權只算價內部分。v0.1（2026-11-29）首版；垂直資訊次產業樣板；未做事前驗證。v0.2（2026-12-03，G14）：現價、rf、同業 P/S 改讀共用資料檔（2026-12-02）；終值折現量測為最後預測年度年底，未改；無新季度實績，未滾入。v0.3（2026-12-24，全面複核）：同業法改除基本流通股數；9-30 之後的現金流滾入淨現金；資本支出加計租賃本金；Corporate Center 成本改用公司指引；同業 P／S 改讀更正後的共用檔。2026-12-07 簽約收購巴西電子發票平台 Qive，價格未揭露，未入模型；2026-11-11 宣布的 5 億美元買回未入股數。"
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
print("built", OUT, BUILD_ID)
