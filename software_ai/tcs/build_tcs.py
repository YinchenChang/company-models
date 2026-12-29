#!/usr/bin/env python3
"""Tata Consultancy Services（TCS）個股模型 v0.3（原型 L：按人力計價；命題＋官方分部營收 → 損益表 → FCFF DCF＋P/S Comparable）。
樣板：software_ai/accenture/（v0.4），Val 與 RevDCF 的 P/S 口徑參照 software_ai/cognizant/（v0.2）。
用法：python3 build_tcs.py <raw.xlsx> [--sens data/sens_v01_20261219.json] [--rowmap rowmap.json] [--rev data/rev_solve_v01.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字；寫死的輸入由 data/inputs/in.csv 擁有）。LibreOffice 重算後才有快取值。本版未做事前驗證。
金額單位：INR crore（千萬盧比）；命題模組（Seg 頁人力與時薪）以美元計，再以 USDINR 換成盧比。
"""
import datetime, hashlib, importlib.util, json, os, sys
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
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價與匯率、rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC, RFU, FXC = PX.close("TCS"), PX.rf("IN"), PX.rf("US"), PX.fx("USDINR")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"]); FXD = datetime.date.fromisoformat(FXC["date"])
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_tcs.json" % PX.DATE
PP = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PPC = PP["companies"]["tcs"]["groups"]["all"]
RM = json.load(open(os.path.join(DATA, "relmult_hist", "out", "tcs.json"), encoding="utf-8"))   # 歷史相對倍數（PS 與 PSG；方法 v2）
RM_METHOD = RM["method_version"].split("（")[0]
PXS = PXD.isoformat()
FXG = (1 + RFC["value"]) / (1 + RFU["value"]) - 1     # 利率平價：盧比對美元的年貶值率（Derived；建置時由兩地 rf 算出）
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]


def task_cost(tier):  # 每成功任務推論成本（Task 5：Coding agent 長程，人類 8 小時）＝每次嘗試成本 ÷ 成功率（美元）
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
IRS = "tcs.com 投資人關係（Investor Relations → Financial Statements）"
R27Q2 = "TCS Q2 FY27 Ind AS 合併財報（截至 2026-09-30；2026-10-08 公布）" + IRS + " 2026-27/q2/IND AS/Consolidated.pdf"
P27Q2 = "TCS Q2 FY27 新聞稿（Ind AS，INR；2026-10-08）" + IRS + " 2026-27/q2/IND AS/Press Release - INR.pdf"
U27Q2 = "TCS Q2 FY27 新聞稿（IFRS，USD；2026-10-08）" + IRS + " 2026-27/q2/IFRS/Press Release - USD.pdf"
R27Q1 = "TCS Q1 FY27 財務結果（Reg. 33 格式，含分部；2026-07-09）tcs.com corporate-actions 2026-27/financial-results-qr-june-30-2026.pdf"
P27Q1 = "TCS Q1 FY27 新聞稿（Ind AS，INR；2026-07-09）" + IRS + " 2026-27/q1/IND AS/Press Release - INR.pdf"
R26 = "TCS FY26 經查核財務結果（Reg. 33 格式，含分部；2026-04-09）tcs.com corporate-actions 2025-26/financial-results-qr-mar-31-2026.pdf"
C26 = "TCS FY26 Ind AS 合併財報（2026-04-09）" + IRS + " 2025-26/q4/IND AS/Consolidated.pdf"
U26 = "TCS Q4 FY26 新聞稿（IFRS，USD；2026-04-09）" + IRS + " 2025-26/q4/IFRS/Press Release - USD.pdf"
R25 = "TCS FY25 經查核財務結果（Reg. 33 格式，含分部；BSE 公告 2025-04-10）"
U25 = "TCS Q4 FY25 新聞稿（IFRS，USD；2025-04-10）" + IRS + " 2024-25/q4/IFRS/Press Release - USD.pdf"
U24 = "TCS Q4 FY24 新聞稿（IFRS，USD；2024-04-12）" + IRS + " 2023-24/q4/IFRS/Press Release - USD.pdf"
RES = "software_ai/tcs/data/research_tcs.md、facts_tcs.csv"
INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if tag == IP and not inc: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "Yahoo Finance（GitHub Actions）日線收盤，未還原股利")
add("px", "現價（%s 收盤；NSE）" % PXS, "INR/股", None, PXC["close"], None, D0, "Yahoo Finance（GitHub Actions）TCS.NS 日線收盤；單一來源")
add("fx_date", "匯率基準日", "日期", None, FXD, None, D0, "Yahoo Finance（GitHub Actions）INR=X 收盤")
add("fx_spot", "USDINR 即期（每 1 美元的盧比）", "INR/US$", None, FXC["rate"], None, D0, "Yahoo Finance（GitHub Actions）INR=X 收盤；單一來源；每週換價更新")
add("bs_date", "資產負債表日（FY2027 Q2 季底）", "日期", None, datetime.date(2026, 9, 30), None, D0, R27Q2 + " 資產負債表")
add("sh_basic", "流通股數（面額 ₹1；2026-09-30）", "M股", None, 3618.087518, None, D0, R27Q2 + " 股本：361,80,87,518 股（與 2026-03-31 相同）")
add("rsu", "股份基礎給付的潛在稀釋（RSU／選擇權）", "M股", None, 0, None, DE, R27Q2 + "：股本 2026-03-31 至 09-30 不變，現金流量表與損益表未列股份基礎給付費用；TCS 未見員工認股或 RSU 計畫，以 0 計（未逐頁核對附註全文，見 README）")
add("cash", "現金及約當現金＋其他銀行存款＋投資（流動與非流動；2026-09-30）", "INR crore", None, 54898, None, D0, R27Q2 + " 資產負債表：現金及約當現金 5,106＋其他銀行存款 8,952＋流動投資 40,582＋非流動投資 258＝54,898；公司間存款（2026 H1 新放 1,000）未計（帳列其他金融資產，金額未逐項核對）")
add("debt", "借款本金（2026-09-30；資產負債表無借款列）", "INR crore", None, 0, None, D0, R27Q2 + " 資產負債表：無借款科目；租賃負債 11,808（流動 1,749＋非流動 10,059）不列債務，其現金支出已在 FCFF 扣除（見 lease_pct 與 README）")
add("lease_v", "租賃負債列為債務（Sens 對照；基準 0＝租賃現金支出已在 FCFF 扣除）", "INR crore", 0, 0, 11808, AS, R27Q2 + " 租賃負債 11,808（流動 1,749＋非流動 10,059）；Ind AS 116 下租賃折舊在折舊攤銷、利息在財務成本（營業利益之下）；本模型 FCFF 扣租賃本金與利息付款，故基準不再列債務；高案＝改列債務（同一義務扣兩次，作上界）")
add("div_paid", "減：FY2027 第二次期中股利（每股 12 盧比；2026-10-14 除息、10-30 支付，資產負債表日之後、現價日之前）", "INR crore", None, 4341.7, None, D0, "TCS 董事會 2026-10-08 宣告每股 12 盧比（goodreturns 2026-10-13 轉載公司公告：record date 2026-10-14、payment date 2026-10-30）× 流通 3,618.09 百萬股 ÷ 10＝4,341.7；9-30 現金未扣、現價已除息，故自淨現金扣除（2026-12-24 補）")
add("nci", "非控制權益（1,008）＋子公司 Class B 強制可轉換特別股（126）（2026-09-30）", "INR crore", None, 1134, None, D0, R27Q2 + " 資產負債表：非控制權益 1,008；Class B CCPS 126（1,26,12,745 股，H1 無變動）；自企業價值扣除")
add("dps", "每股股利（年；最近一個完整會計年度實付）", "INR/股", None, 109.00, None, DE, C26 + " 現金流量表：FY26 支付股利 39,437 ÷ 流通股數 3,618.09＝109.00（DCF 規格 3a 的 dps_tgt；FY26 宣告每股 110＝期中 79＋期末 31）")
add("rf_date", "無風險利率基準日", "日期", None, RFD, None, D0, "software_ai/data/market_params_%s.json（px.rf(\"IN\")；全批統一，G14）" % PX.DATE)
add("rf", "無風險利率（10 年期印度公債）", "比例", 0.065, RFC["value"], 0.08, RFC["tag"], "software_ai/data/market_params_%s.json：%s；第二來源：%s" % (PX.DATE, RFC["source"], RFC["second_source"]), "非官方收盤，資料商單一來源")
add("beta_raw", "Beta（對印度大盤；Blume 調整後用）", "—", 0.5, 0.81, 1.1, AN, "基準 0.81＝TopStockResearch NSE:TCS Long Term Beta（對 NIFTY50，4 年月報酬，2026-12-19 讀取）；對照：GuruFocus NSE:TCS 1.06（3 年，2026-12-19 版；基準指數未揭露，印度掛牌預設為本地大盤）、Aditya Birla Capital 1.02（1 年，2026-12-18；基準未揭露）、TopStockResearch 週報酬 1 年 0.65／2 年 0.76。v0.1 初版用 StockAnalysis 0.18 與 Yahoo 0.08 的平均 0.13，兩者基準疑為美國大盤，與印度 rf 口徑不一致，2026-12-19 依獨立核對改用對印度大盤的 β；區間 0.5–1.1（專案預設）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）；印度國家風險溢酬未另加（rf 已用印度公債殖利率）")
add("kd_sp", "稅前債務信用利差（相對 rf）", "比例", 0.006, 0.010, 0.02, AS, "無借款；只用於 WACC 權重為 0 的債務成本列")
add("g_tv", "永續成長率（美元口徑；盧比口徑另乘盧比貶值率，見 Val 頁）", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）；本模型現金流為盧比，永續成長率＝(1＋g)×(1＋fx_g)−1（利率平價，見 fx_g）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("wacc_adj", "WACC 平移（敏感度用；基準 0）", "比例", -0.01, 0.0, 0.01, AS, "DCF 標準規格第 4 節：敏感度至少涵蓋 WACC ±1 個百分點")
add("tv_alt", "終值算法切換（0＝NOPAT×(1−g÷RONIC)；1＝FCFF×(1＋g) 替代法；敏感度用）", "旗標", 0, 0, 1, AS, "DCF 標準規格第 4 節：終值改用 FCFF ×(1＋g) 的替代法列敏感度")
add("tv_usd", "終值再投資率口徑（0＝盧比口徑 g÷RONIC，規格做法；1＝美元口徑 g÷美元 RONIC；Sens 對照）", "旗標", 0, 0, 1, AS, "2026-12-19 依獨立核對，專案預設：基準維持 DCF 規格做法（盧比口徑永續成長率含盧比貶值，再投資率＝盧比 g÷盧比 RONIC）；盧比貶值帶來的名目成長對美元計價營收不需再投資，故另列美元口徑對照案：再投資率＝美元 g_tv÷((1＋RONIC)÷(1＋fx_g)−1)")
add("tax", "稅率（NOPAT 與損益）", "比例", 0.23, 0.25, 0.27, DE, "有效稅率：FY2026 16,033÷65,487＝24.5%；FY2027 H1 9,228÷36,582＝25.2%（" + R26 + "；" + R27Q2 + "；Derived）；預測期持平")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
# 規格第 5 節（2026-12-24）：第 4 條 本公司成長率在 DCF 與同業法要一致；DCF 的未來 12 個月美元成長（不含 MHP）低於 2%，且歷史 PSG 的盧比年增 10% 含貶值，
#   → PSG 讀數記 N/M，只用 PS 讀數。第 3 條 係數與低、高夾在本公司近 20 季相對 P/S 的最低～最高（前一版 2.164 高於五年內任何一季）。
_PMIN, _PMAX = RM["ps_stats"]["min"], RM["ps_stats"]["max"]
CM_BASE = min(max(RM["ps_reading"], _PMIN), _PMAX)
add("cm_adj", "Comparable 倍數調整係數（本公司對同業中位數的歷史相對倍數；只用 PS 讀數）", "倍", _PMIN, CM_BASE, _PMAX, DE,
    "software_ai/data/relmult_hist/out/tcs.json（產生日 %s；方法 %s）：PS 讀數 %.4f＝近 20 季相對 P/S 中位；低／高＝近 20 季最低 %.4f／最高 %.4f；PSG 讀數 %.4f 記 N/M（規格第 5 節第 4 條：未來 12 個月美元成長低於 2%%，歷史盧比年增含貶值）；v0.1 用兩讀數幾何平均 %.4f，超出歷史範圍，列 Sens 對照；同業 INFY、WIT、HCLTECH、ACN、CTSH、GIB" % (RM["generated"], RM_METHOD, RM["ps_reading"], _PMIN, _PMAX, RM["psg_reading"], RM["geo_base"]))
add("ps_use_db", "同業 P/S 來源切換（0＝現價日同業 P/S；1＝資料庫最近一季中位；Sens 對照案）", "旗標", None, 0, None, AS, "G7 第 2 條：Sens 對照案，基準 0")
add("ps_med_db", "同業 P/S：資料庫最近一季中位（對照用）", "倍", None, PPC["db_last_quarter"]["median"], None, DE, PPF + " db_last_quarter（季末 %s，%d 家；Derived）" % (PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"]))
add("sbc_pct", "股票薪酬占營收（只用於「股票薪酬加回」DCF 對照讀數）", "比例", None, 0, None, DE, "TCS 財報未列股份基礎給付費用（" + C26 + " 現金流量表調整項）；以 0 計，故加回讀數＝標準讀數；G13 不適用")
# ---------------- 命題（原型 L；人力與時薪以美元計）
add("hc_y25", "期末員工數 FY2025（2025-03-31）", "千人", None, 607.979, None, IP, U25 + "：607,979（公司自揭 KPI，未經查核；facts_tcs.csv 同標 Interested-party）", "公司自揭 KPI")
add("hc_y26", "期末員工數 FY2026（2026-03-31）", "千人", None, 584.519, None, IP, U26 + "：584,519（FY2026 淨減 23,460 人，−3.9%；Derived）", "公司自揭 KPI")
add("util", "利用率（全預測期持平）", "比例", 0.80, 0.85, 0.90, AS, "未找到：2026 年各季新聞稿未列利用率（查過 Q4 FY26、Q1 FY27、Q2 FY27 新聞稿）；0.85 為假設；只影響時薪反推與被自動化工時的絕對數（營收恆等式中可抵銷）")
add("hrs", "每人年可用工時", "小時/年", 1800, 1880, 1960, AS, "unit_economics L_hrs 基準 1,880（約 47 週 × 40 小時）；公司未揭露；與 L_util、L_rate 同名")
add("hg", "AI 前淨人力成長（含一般併購併入；MHP 的營收另列一項）", "比例/年", -0.01, 0.01, 0.03, AS, "期末員工數年增：FY2025 +1.1%（601,546→607,979）、FY2026 −3.9%（含重組，例外項目 1,388 crore）；FY2027 H1 由 584,519 增至 598,056（+2.3%，半年）（Derived）；基準 1%")
add("rg", "AI 前每工時美元價格與組合成長", "比例/年", 0.0, 0.01, 0.02, AS, "每員工美元營收 FY2025→FY2026 +0.9%（30,179÷604.8 千人 → 30,017÷596.2 千人；Derived）；公司不揭露量價拆分")
add("fx_h1", "FY2027 H1 平均匯率（盧比營收 ÷ 美元營收）", "INR/US$", None, 95.285, None, DE, P27Q2 + "、" + U27Q2 + "：H1 盧比營收 145,463 crore ÷ 美元營收 15,266 百萬（7,624＋7,642）＝95.29（Derived）；FY2026 全年 267,021÷30,017＝88.96")
add("fx_g", "盧比對美元年貶值率（FY2028 起；利率平價）", "比例/年", 0.0, FXG, 0.04, DE, "(1＋印度 10 年期 %.2f%%，%s)÷(1＋美國 10 年期 %.2f%%，%s)−1＝%.2f%%（software_ai/data/market_params_%s.json；Derived；美國 rf 資料日早於現價日者照共用檔原值）；FY2016–FY2026 平均匯率年貶約 3%%（FY2016 約 65.5、FY2026 88.96，未逐年核對，只作參照）" % (RFC["value"] * 100, RFC["date"], RFU["value"] * 100, RFU["date"], FXG * 100, PX.DATE))
add("a27", "AI 自動化工時占比 FY2027（相對 FY2026 基期的增量；情境共同）", "比例", 0.0, 0.02, 0.05, AS, "基期營收已含 FY2026 以前的 AI 影響；FY2026 員工 −3.9%、美元營收 −0.5%（固定匯率 −2.4%），人力減少與營收持平並存（Derived），但重組與需求疲弱分不開；起點取 unit_economics L_a26 區間下緣的一部分")
add("n27", "AI 新專案營收占 AI 前營收 FY2027（情境共同）", "比例", 0.0, 0.015, 0.04, AS, "公司揭露年化 AI 營收：Q4 FY26 逾 23 億、Q1 FY27 26 億、Q2 FY27 31 億美元（逾營收 10%；Interested-party）；但 AI 營收含舊工作轉型，不得直接當增量；起點為假設")
add("tlen", "代理任務長度（人類完成時間）", "小時", None, TLEN, None, D0, "Tokenomics v22.6 IF_TaskLen 第 5 項（8 小時；長程 Coding agent）；快照 data/tokenomics_snapshot_v22.6.json")
add("cps", "每成功任務推論成本（Sol 層級市場價；Terra 為低、Astra 為高）", "US$/件", CPS["Terra"], CPS["Sol"], CPS["Astra"], AN,
    "Tokenomics v22.6：任務 5 每次嘗試 token（IF_TaskTok*）× 層級有效牌價（IF_PriceFresh／Cached／Out）÷ 成功率（IF_TaskSucc）；公司未揭露 token 量與代理任務量；選哪一層屬類比。高端＝只動成本一邊的上界")
add("px_dec", "每件推論成本逐年變動（FY2028 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準持平（保守）；低端每年降 25%")
add("cs", "自動化工時省下的交付成本比例（相對交付成本全額）", "比例", 0.3, 0.6, 1.0, AS, "無揭露；員工成本占營收 FY2025 57.1%→FY2026 58.0%（員工數減少但加薪與重組使比率上升；Derived）；0.6＝省下的人力一部分被再培訓、閒置與工具成本吃掉")
add("c0_dr", "交付成本率（員工＋設備與軟體授權，不含推論）逐年變動（FY2027 起）", "百分點/年", -0.003, 0.0, 0.003, AS, "規則：比率無證據時持平於 FY2026 實績（59.70%）；FY2024 59.71%、FY2025 61.66%（含 BSNL 設備）；改善或惡化只放敏感度")
add("opx_h1w", "FY2027 起其他營業費用率基準：FY2027 H1 實績的權重（0＝FY2026 全年實績；1＝FY2027 H1 實績）", "比例", 0.0, 1.0, 1.0, AS, "2026-12-19 依獨立核對：FY2027 H1 其他費用率 21,359÷145,463＝14.68%，高於 FY2026 全年 13.19%（FY2026 H1 12.67%，下半年季節性偏高）；H1 營業利益率 24.0%。已有 H1 證據，基準改持平於最新實績（權重 1）；低端 0＝v0.1 初版的 FY2026 全年持平（H1 原因未揭露，屬假設）")
add("opx_dr", "其他營業費用率逐年變動（FY2027 起）", "百分點/年", -0.003, 0.0, 0.003, AS, "其他營業費用占營收 FY2024 13.60%、FY2025 11.94%、FY2026 13.19%（Derived），無單向趨勢；持平")
add("d_bfsi", "BFSI 營收占比逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "持平於 FY2026（38.71%）；FY2024 37.75%→FY2026 38.71%（Derived）")
add("d_cmt", "Communication, Media & Technology 營收占比逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "持平於 FY2026（14.78%）；FY2025 含 BSNL 等設備營收 17.97%（Derived）")
add("da_pct", "折舊與攤銷占營收", "比例", 0.017, 0.019, 0.021, DE, "FY2026 5,560÷267,021＝2.08%；FY2027 H1 2,501÷145,463＝1.72%（Derived）；取 1.9%")
add("capex_pct", "資本支出占營收（不動產廠房設備＋無形資產＋使用權資產預付）", "比例", 0.012, 0.0152, 0.025, DE, "FY2026（3,670＋367）÷267,021＝1.51%；FY2027 H1（1,926＋107＋214）÷145,463＝1.54%（" + C26 + "；" + R27Q2 + "；Derived）；高端 2.5%＝資料中心等新業務加碼")
add("lease_pct", "租賃現金支出占營收（租賃本金＋租賃利息；FCFF 內）", "比例", 0.008, 0.0096, 0.012, DE, R27Q2 + "：H1 租賃本金償還 991＋租賃利息 409（附註 9）＝1,400 ÷ 145,463＝0.96%（Derived）")
add("li_pct", "租賃利息占租賃現金支出的比例（終值扣稅後租賃利息用）", "比例", 0.25, 0.292, 0.33, DE, R27Q2 + " 附註 9：H1 租賃利息 409 ÷ 租賃現金支出 1,400（本金 991＋利息 409）＝29.2%；低／高為約 ±4 點")
add("wc_k", "營運資金增加占營收增量比例", "比例", 0.05, 0.15, 0.25, AS, "未找到可直接計算的歷史比率（營業現金流不含利息收入、含例外項目付款）；應收帳款約為營收的兩成（未逐期核對），取 15%")
add("acq27", "FY2027 併購現金支出（全年；FCFF 內）", "INR crore", 0, 3450, 5000, IP, "擬收購 Porsche 旗下 MHP，對價約 3.2 億歐元（約 3.73 億美元；2026-08-24 公告、待主管機關核准；Q2 FY27 新聞稿稱 subject to regulatory approvals）；H1 無併購付款（" + R27Q2 + " 現金流量表）；3.73 億美元 × 92.3＝3,443，取 3,450", "公司公告的交易對價，交割與否未定")
add("mhp_rev", "收購 MHP 帶來的年營收（FY2028 起；持平）", "US$M", 0, 796, 865, IP, "MHP 2025 年營收 7.42 億歐元（The Next Web 2026-08，https://thenextweb.com/news/porsche-tcs-mhp-sale-ai-deal）× EURUSD 1.073（2026-12-18 收盤）＝796；高＝以公告時 3.2 億歐元＝3.73 億美元的匯率 1.166 換算 865；低 0＝未交割。收購是與 Porsche 五年 14 億美元合作的一部分，公告預期三到四個月內交割（Entrepreneur India、The Next Web 2026-08）；這筆合作是否為新增營收未揭露，未計入，平均每年約 2.8 億美元、不到營收 1%。2026-12-24 查無交割公告（Porsche 新聞稿只寫 coming months），FY2027 不計營收；併購現金見 acq27", "交易當事人與媒體揭露的營收，交割與否未定")
add("mhp_m", "MHP 營業利益率（收購標的本身）", "比例", 0.0, 0.067, 0.15, AS, "未揭露。以「買價等於價值」反推：買價 3.2 億歐元 × WACC 11.6% ÷（1−稅率 25%）÷ 營收 7.42 億歐元＝6.7%（RONIC＝WACC 時價值＝NOPAT÷WACC）；買價只有營收的 0.43 倍，不能假設等於集團的約 24%；低 0%、高 15%")
add("mhp_comp", "MHP 營收是否照 TCS 的 P/S 計入同業法（0＝不計，買價已付、價值約抵銷；1＝計入；Sens 對照）", "旗標", 0, 0, 1, AS, "基準 0：買價約為營收 0.43 倍，套用 TCS 的約 3.5 倍會憑空多出價值；規格第 5 節第 4 條：併購要剔除或兩邊同列")
add("acq_run", "FY2028 起每年併購現金支出（FCFF 內）", "INR crore", 1000, 3000, 6000, AS, "FY2025 併購 0＋資產收購 1,063；FY2026 子公司收購 6,750＋資產收購 554（Coastal Cloud 6,386、ListEngage 612；" + C26 + "；Derived）；與 hg 的人力併入配套")
add("hv_out", "HyperVault 資料中心：TCS 每年股權出資且不計回報（FY2028–FY2030；敏感度用；基準 0＝價值中性）", "INR crore", 0, 0, 3060, AS, "TCS 新聞稿（2025-11-20）：TCS 與 TPG 合計最多 18,000 crore，TPG 最多 8,820 crore、最終持股 27.5%–49%；TCS 部分約 9,180 crore（相減，Derived）；基準視為價值中性（回報＝資本成本），高案＝三年各 3,060 只出不回（下界）")
# ---------------- FY2027 H1 已實現現金流（資產負債表日之前；DCF 的 FY2027 只計全年 FCFF 減這一段）
add("q1_ocf", "FY2027 H1 營業現金流", "INR crore", None, 25801, None, D0, R27Q2 + " 現金流量表（H1 FY26 為 24,944）")
add("q1_capex", "FY2027 H1 資本支出（不動產廠房設備 1,926＋無形資產 107＋使用權資產預付 214）", "INR crore", None, 2247, None, D0, R27Q2 + " 現金流量表")
add("q1_lease", "FY2027 H1 租賃現金支出（本金 991＋利息 409）", "INR crore", None, 1400, None, D0, R27Q2 + " 現金流量表（租賃本金）與附註 9（租賃利息）")
add("q1_acq", "FY2027 H1 併購現金", "INR crore", None, 0, None, D0, R27Q2 + " 現金流量表：無子公司收購付款")
add("q1_oth", "FY2027 H1 業外淨額（其他收入 2,905－財務成本 525；只供對照，Ind AS 營業現金流已排除，不自 H1 已實現 FCFF 扣除）", "INR crore", None, 2380, None, D0, R27Q2 + " 損益表")
add("oth_net", "業外淨額（其他收入－財務成本；FY2027 起每年）", "INR crore", 3000, 4000, 5000, AS, "FY2024 3,644、FY2025 3,166、FY2026 3,175、FY2027 H1 2,380（Derived）；主要為約 5.5 萬 crore 現金與投資的利息")
add("nci_pct", "非控制權益占淨利比例", "比例", 0.003, 0.0049, 0.007, DE, "FY2026 244÷49,454＝0.49%（" + R26 + "；Derived）")
add("sh27", "FY2027 加權股數（EPS 顯示）", "M股", None, 3618.087518, None, D0, R27Q2 + "：361,80,87,518 股，H1 無變動")
add("bb", "FY2028 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.0, 0.01, AS, "最近一次庫藏股買回在 FY2024（股數由約 3,659 降至 3,618 百萬）；FY2025–FY2027 H1 無；基準 0")
SC = {
 "a32": ("AI 自動化工時占比 FY2032（占 AI 前工時；線性自 a27）", "比例", 0.18, 0.25, 0.35, AS, "三情境分化依據：自動化強度。TCS 以離岸交付的應用維運、測試、基礎架構託管占比高（較 Accenture 的顧問比重更易被代理取代）；unit_economics L_a32 區間 0.15–0.60（Assumed）", ""),
 "r": ("價格保留率（被自動化工時中仍向客戶收取的比例）", "比例", 0.55, 0.40, 0.25, AS, "分化依據：定價模式。FY2026 美元營收 −0.5%（固定匯率 −2.4%）、Q2 FY27 美元年增 +2.4%，TCV 仍 9.5–9.6 億美元／季（Interested-party）；生產力讓利多寡未揭露；unit_economics L_r 0.10–0.70", ""),
 "n32": ("AI 新專案營收占 AI 前營收 FY2032（線性自 n27）", "比例", 0.12, 0.08, 0.04, AS, "分化依據：新工作量。年化 AI 營收 Q2 FY27 31 億美元、逾營收 10%（Interested-party，含舊工作轉型）；HyperVault 資料中心與 OpenAI 等合作尚無營收揭露；unit_economics L_n32 0.03–0.25", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
for k, v in SETS.items():
    for i, row in enumerate(INP):
        if row[0] == k: INP[i] = row[:4] + (v,) + row[5:]

ws = SH["In"]
ws["A1"] = "TCS 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 INR crore（千萬盧比），命題模組的時薪與推論成本為美元；會計年度 3 月制（FY2027＝2026-04-01～2027-03-31）。"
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
for pre, key in (("a32", "scn_a32"), ("r", "scn_r"), ("n32", "scn_n32"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks): ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r; r += 1


def I(key): return f"In!$E${IR[key]}"


# ---------------- Q 頁
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025", "FY2026"]
SEGS = [("bfsi", "Banking, Financial Services and Insurance（BFSI）"), ("mfg", "Manufacturing"), ("cons", "Consumer Business"),
        ("cmt", "Communication, Media and Technology"), ("lsh", "Life Sciences and Healthcare"), ("oth", "Others（區域市場與其他）")]
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定公告歷史數字（INR crore；FY2024–FY2026 為會計年度，3 月制）。每列單一標記；Interested-party 列有來源誘因。分部為 Ind AS 108 報告分部（六個；分部業績未扣折舊攤銷與財務成本，未分攤費用＝折舊攤銷＋財務成本＋例外項目）。"
Q["A2"] = "來源：FY2024–FY2025 取自 FY25 經查核財務結果（BSE 2025-04-10）；FY2026 取自 FY26 經查核財務結果（2026-04-09）；美元營收與員工數取自各年 Q4 IFRS 美元新聞稿。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "FY2026", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(3, j, h).font = BOLD
QR = {}
SEGV = {"bfsi": ((90928, 94597, 103363), (23574, 25135, 27011)), "mfg": ((23491, 25170, 26614), (7268, 8225, 8051)), "cons": ((39357, 40197, 42432), (10252, 11222, 12090)),
        "cmt": ((39391, 45893, 39474), (10918, 9582, 11473)), "lsh": ((26745, 26456, 27745), (7611, 7448, 7504)), "oth": ((20981, 23011, 27393), (4673, 5795, 6269))}
SRC3 = R25 + "（FY2024、FY2025）；" + R26 + "（FY2026）"
qdata = [(f"seg_{k}", f"{nm} 營收", *SEGV[k][0], "INR crore", SRC3 + " 分部資訊", D0, "") for k, nm in SEGS]
qdata += [(f"sr_{k}", f"{nm} 分部業績", *SEGV[k][1], "INR crore", SRC3 + " 分部資訊", D0, "") for k, nm in SEGS]
qdata += [
 ("rev", "合併營收", 240893, 255324, 267021, "INR crore", SRC3 + " 損益表", D0, ""),
 ("emp", "員工福利費用", 140131, 145788, 154994, "INR crore", SRC3 + " 損益表", D0, ""),
 ("equip", "設備與軟體授權成本", 3702, 11648, 4399, "INR crore", SRC3 + " 損益表（FY2025 含 BSNL 等設備專案）", D0, ""),
 ("othx", "其他費用", 32764, 30481, 35230, "INR crore", SRC3 + " 損益表", D0, ""),
 ("da", "折舊與攤銷", 4985, 5242, 5560, "INR crore", SRC3 + " 損益表", D0, ""),
 ("fin", "財務成本（主要為租賃利息）", 778, 796, 1227, "INR crore", SRC3 + " 損益表", D0, ""),
 ("oinc", "其他收入", 4422, 3962, 4402, "INR crore", SRC3 + " 損益表", D0, ""),
 ("exc", "例外項目（FY2024 法律和解 958；FY2026 重組 1,388＋新勞動法 2,128＋法律訴訟準備 1,010）", 958, 0, 4526, "INR crore", SRC3 + " 損益表", D0, ""),
 ("pbt", "稅前利益", 61997, 65331, 65487, "INR crore", SRC3 + " 損益表", D0, ""),
 ("tax", "所得稅", 15898, 16534, 16033, "INR crore", SRC3 + " 損益表", D0, ""),
 ("ni_all", "本期淨利（含非控制權益）", 46099, 48797, 49454, "INR crore", SRC3 + " 損益表", D0, ""),
 ("ni", "歸屬股東淨利", 45908, 48553, 49210, "INR crore", SRC3 + " 損益表", D0, ""),
 ("eps", "EPS（基本與稀釋相同；盧比）", 125.88, 134.19, 136.01, "INR/股", SRC3 + " 損益表", D0, ""),
 ("sh", "加權股數（＝歸屬股東淨利 × 10 ÷ EPS）", 3646.966, 3618.088, 3618.088, "M股", "由上兩列反推（Derived；FY2024 含庫藏股買回前的期間）", DE, ""),
 ("capex", "資本支出（不動產廠房設備＋無形資產）", "未找到", 3861, 4037, "INR crore", C26 + " 現金流量表（FY2025 2,917＋944；FY2026 3,670＋367）；FY2024 未查", D0, ""),
 ("ocf", "營業現金流", "未找到", 48908, 52094, "INR crore", C26 + " 現金流量表；FY2024 未查", D0, ""),
 ("rev_usd", "美元營收（IFRS 新聞稿）", 29080, 30179, 30017, "US$M", U24 + "；" + U25 + "；" + U26, D0, ""),
 ("hc", "期末員工數（千人）", 601.546, 607.979, 584.519, "千人", U24 + "；" + U25 + "；" + U26, IP, "公司自揭 KPI"),
]
rr = 4
for key, lab, a, b, c_, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3, 4), (a, b, c_)): Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 5, unit); Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, inc)
    rr += 1
CHKQ = []
segsum = lambda pre: "+".join("{c}%d" % QR[f"{pre}_{k}"] for k, _ in SEGS)
for lab, f in (("核對：六分部營收合計－合併營收（應為 0）", segsum("seg") + "-{c}%d" % QR["rev"]),
               ("核對：分部業績合計－折舊攤銷－財務成本－例外項目－（稅前利益－其他收入）（應為 0）", segsum("sr") + "-{c}%d-{c}%d-{c}%d-({c}%d-{c}%d)" % (QR["da"], QR["fin"], QR["exc"], QR["pbt"], QR["oinc"])),
               ("核對：營收－各項費用－財務成本－例外項目＋其他收入－稅前利益（應為 0）", "{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d+{c}%d-{c}%d" % (QR["rev"], QR["emp"], QR["equip"], QR["othx"], QR["da"], QR["fin"], QR["exc"], QR["oinc"], QR["pbt"])),
               ("核對：稅前利益－所得稅－本期淨利（應為 0）", "{c}%d-{c}%d-{c}%d" % (QR["pbt"], QR["tax"], QR["ni_all"]))):
    Q.cell(rr, 1, lab)
    for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, "=" + f.format(c=col))
    CHKQ.append(rr); rr += 1

rr += 1
Q.cell(rr, 1, "FY2027 H1 實績（2026-04-01～2026-09-30；對照 FY2026 H1）：INR crore 除另註").font = BOLD
rr += 1
for j, h in enumerate(["指標", "FY2026 H1", "FY2027 H1", "年增", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
Q1R = {}
h1data = [
 ("h1_rev", "合併營收", 129236, 145463, "INR crore", R27Q2 + " 損益表（六個月）", D0, ""),
 ("h1_emp", "員工福利費用", 76321, 84027, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_equip", "設備與軟體授權成本", 1693, 2706, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_othx", "其他費用", 16369, 21359, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_da", "折舊與攤銷", 2774, 2501, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_fin", "財務成本", 424, 525, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_oinc", "其他收入", 2527, 2905, "INR crore", R27Q2 + " 損益表（FY2026 H1 含訴訟獲償 191）", D0, ""),
 ("h1_pbt0", "例外項目前稅前利益", 34182, 37250, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_exc", "例外項目（FY2026 H1 重組 1,135；FY2027 H1 法律訴訟和解 668）", 1135, 668, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_tax", "所得稅", 8097, 9228, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_ni", "歸屬股東淨利", 24835, 27233, "INR crore", R27Q2 + " 損益表", D0, ""),
 ("h1_eps", "EPS（盧比）", 68.64, 75.27, "INR/股", R27Q2 + " 損益表", D0, ""),
 ("h1_ocf", "營業現金流", 24944, 25801, "INR crore", R27Q2 + " 現金流量表", D0, ""),
 ("q1_usd", "第一季美元營收（Q1 FY26／Q1 FY27）", 7421, 7624, "US$M", "TCS Q1 FY26 新聞稿（2025-07-10，US$7,421M）；Q1 FY27 新聞稿（US$7,624M）", D0, ""),
 ("q2_usd", "第二季美元營收（Q2 FY26／Q2 FY27；美元年增 +2.4%、固定匯率 +2.8%）", 7466, 7642, "US$M", U27Q2, D0, ""),
 ("q1s_bfsi", "Q1 單季：BFSI 營收（Q1 FY26／Q1 FY27）", 24736, 27990, "INR crore", R27Q1 + " 分部資訊", D0, ""),
 ("q1s_mfg", "Q1 單季：Manufacturing 營收", 6401, 7110, "INR crore", R27Q1 + " 分部資訊", D0, ""),
 ("q1s_cons", "Q1 單季：Consumer Business 營收", 10155, 11146, "INR crore", R27Q1 + " 分部資訊", D0, ""),
 ("q1s_cmt", "Q1 單季：Communication, Media and Technology 營收", 9436, 10614, "INR crore", R27Q1 + " 分部資訊", D0, ""),
 ("q1s_lsh", "Q1 單季：Life Sciences and Healthcare 營收", 6422, 7429, "INR crore", R27Q1 + " 分部資訊", D0, ""),
 ("q1s_oth", "Q1 單季：Others 營收", 6287, 7986, "INR crore", R27Q1 + " 分部資訊", D0, ""),
 ("q1s_rev", "Q1 單季：合併營收", 63437, 72275, "INR crore", R27Q1, D0, ""),
 ("q1s_sr", "Q1 單季：分部業績合計", 16875, 18556, "INR crore", R27Q1 + " 分部資訊", D0, ""),
]
for key, lab, a, b2, unit, src, tag, inc in h1data:
    Q1R[key] = rr
    Q.cell(rr, 1, lab); Q.cell(rr, 2, a).font = BLUE; Q.cell(rr, 3, b2).font = BLUE
    Q.cell(rr, 4, f"=C{rr}/B{rr}-1"); Q.cell(rr, 5, unit); Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, inc)
    rr += 1
for lab, f in (("核對：H1 營收－各項費用－財務成本＋其他收入－例外項目前稅前利益（應為 0）", "{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d+{c}%d-{c}%d" % tuple(Q1R[k] for k in ("h1_rev", "h1_emp", "h1_equip", "h1_othx", "h1_da", "h1_fin", "h1_oinc", "h1_pbt0"))),
               ("核對：Q1 六分部營收合計－合併營收（應為 0）", "+".join("{c}%d" % Q1R[f"q1s_{k}"] for k, _ in SEGS) + "-{c}%d" % Q1R["q1s_rev"])):
    Q.cell(rr, 1, lab)
    for j, col in zip((2, 3), "BC"): Q.cell(rr, j, "=" + f.format(c=col))
    CHKQ.append(rr); rr += 1
KPI_R = rr + 1
kpis = [("期末員工數：2026-03-31 584,519 → 2026-06-30 593,798 → 2026-09-30 598,056（公司新聞稿；Interested-party）；IT 服務近 12 個月離職率 13.3%（Q2 FY27）。", IP),
        ("年化 AI 營收：Q4 FY26 逾 23 億美元 → Q1 FY27 26 億美元（季增 13.6%）→ Q2 FY27 31 億美元（逾營收 10%）（公司新聞稿；Interested-party，公司自訂口徑，含既有工作轉為 AI 交付）。", IP),
        ("新簽約總值（TCV）：FY2026 407 億美元；Q1 FY27 95 億、Q2 FY27 96 億美元（公司新聞稿；Interested-party）。公司不提供數字指引。", IP)]
for i, (t, tag) in enumerate(kpis):
    Q.cell(KPI_R + i, 1, t); Q.cell(KPI_R + i, 7, tag); Q.cell(KPI_R + i, 8, "公司自揭 KPI")


def QH(key, y): return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"
def QV(key, col): return f"Q!${col}${Q1R[key]}"


# ---------------- Seg 頁（命題模組；原型 L；美元 → 盧比）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 L：按人力計價）：美元營收＝AI 前營收 R0（人力 × 利用率 × 可用工時 × 美元時薪）−（被自動化工時 × 時薪 ×（1−價格保留率））＋ AI 新專案營收；推論成本＝被自動化工時 ÷ 任務長度 × 每成功任務成本（Tokenomics v22.6 快照，不自行估價）。"
           "AI 淨效果＝新專案增量 − 定價侵蝕 − 推論成本。盧比營收＝美元營收 × USDINR ÷ 10（INR crore）。")
S["A2"] = ("變數沿用 software_ai/unit_economics：L_util、L_hrs、L_rate、a（自動化比例）、r（價格保留率）、n（新專案占比）、tier；該模型 v0.1 完成前在本模型 In 頁自建。"
           "FY2026 基期營收已含既有 AI 影響，a 與 n 皆為相對基期的增量；三情境自 FY2027 起以 a32、r、n32 分化。匯率：FY2027＝H1 實績平均與即期的平均，FY2028 起即期 ×（1＋fx_g）^(年序−1)。")
SEGLAB = ["t", "hc0", "rate", "r0", "a", "n", "hauto", "tasks", "cps", "eros", "incr", "inf", "net", "hc_ai", "mhp", "rev_usd", "fx", "rev"] + [f"sh_{k}" for k, _ in SEGS] + [f"seg_{k}" for k, _ in SEGS] + ["chk1"]
LABS = {"t": "年序（FY2026＝0）", "hc0": "AI 前有效人力（年平均，千人）", "rate": "混合計費時薪（FY2026 美元營收反推；US$/小時）", "r0": "AI 前營收 R0（人力 × 利用率 × 可用工時 × 時薪；US$M）",
        "a": "自動化工時占比 a（相對 FY2026 基期）", "n": "AI 新專案營收占 R0 比例 n", "hauto": "被自動化工時（百萬小時）", "tasks": "代理任務數（百萬件）", "cps": "每成功任務推論成本（US$；Tokenomics）",
        "eros": "AI 淨效果之一：定價侵蝕（R0 × a ×（1−價格保留率）；US$M）", "incr": "AI 淨效果之二：新專案營收增量（R0 × n；US$M）", "inf": "AI 淨效果之三：推論成本（Tokenomics 市場價；US$M）",
        "net": "AI 淨效果（增量 − 侵蝕 − 推論成本；US$M）", "hc_ai": "AI 後所需交付人力（千人；人力替代的結果）", "mhp": "MHP 併購營收（FY2028 起；US$M；不套 AI 參數）", "rev_usd": "美元營收（R0 − 侵蝕 + 增量 + MHP；US$M）", "fx": "USDINR（年平均；INR/US$）",
        "rev": "合併營收（INR crore＝美元營收 × USDINR ÷ 10）", "chk1": "檢查：六分部營收合計 − 合併營收"}
for k, nm in SEGS:
    LABS[f"sh_{k}"] = f"{nm.split('（')[0]} 營收占比" + ("（殘差）" if k == "oth" else "")
    LABS[f"seg_{k}"] = nm
SR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：自動化低、價格保留高、新專案多','B':'基準','C':'保守：自動化高、價格保留低、新專案少'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$M／INR crore 依列註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            S[R("rev")] = f"={QH('rev', y)}"; S[R("rev_usd")] = f"={QH('rev_usd', y)}"; S[R("fx")] = f"={R('rev')}*10/{R('rev_usd')}"
            for k, _ in SEGS:
                S[R(f"seg_{k}")] = f"={QH('seg_'+k, y)}"; S[R(f"sh_{k}")] = f"={R('seg_'+k)}/{R('rev')}"
            S[R("chk1")] = "=" + "+".join(R(f"seg_{k}") for k, _ in SEGS) + f"-{R('rev')}"
            if y == "FY2026":
                S[R("t")] = 0
                S[R("hc0")] = f"=({I('hc_y25')}+{I('hc_y26')})/2"
                S[R("rate")] = f"={R('rev_usd')}*1000000/({R('hc0')}*1000*{I('util')}*{I('hrs')})"
                S[R("r0")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('rate')}/1000000"
            continue
        S[R("t")] = f"={P('t')}+1"
        S[R("hc0")] = f"={P('hc0')}*(1+{I('hg')})"
        S[R("rate")] = f"={P('rate')}*(1+{I('rg')})"
        S[R("r0")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('rate')}/1000000"
        S[R("a")] = f"={I('a27')}+({I('a32_'+s)}-{I('a27')})*({R('t')}-1)/5"
        S[R("n")] = f"={I('n27')}+({I('n32_'+s)}-{I('n27')})*({R('t')}-1)/5"
        S[R("hauto")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('a')}/1000000"
        S[R("tasks")] = f"={R('hauto')}/{I('tlen')}"
        S[R("cps")] = f"={I('cps')}*(1+{I('px_dec')})^MAX({R('t')}-1,0)"
        S[R("eros")] = f"={R('r0')}*{R('a')}*(1-{I('r_'+s)})"
        S[R("incr")] = f"={R('r0')}*{R('n')}"
        S[R("inf")] = f"={R('tasks')}*{R('cps')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("hc_ai")] = f"={R('hc0')}*(1-{R('a')})+{R('incr')}*1000000/({R('rate')}*{I('util')}*{I('hrs')})/1000"
        S[R("mhp")] = 0 if y == "FY2027" else f"={I('mhp_rev')}"
        S[R("rev_usd")] = f"={R('r0')}-{R('eros')}+{R('incr')}+{R('mhp')}"
        S[R("fx")] = f"=({I('fx_h1')}+{I('fx_spot')})/2" if y == "FY2027" else f"={I('fx_spot')}*(1+{I('fx_g')})^({R('t')}-1)"
        S[R("rev")] = f"={R('rev_usd')}*{R('fx')}/10"
        S[R("sh_bfsi")] = f"={P('sh_bfsi')}+{I('d_bfsi')}"; S[R("sh_cmt")] = f"={P('sh_cmt')}+{I('d_cmt')}"
        for k in ("mfg", "cons", "lsh"): S[R(f"sh_{k}")] = f"={P('sh_'+k)}"
        S[R("sh_oth")] = "=1-" + "-".join(R(f"sh_{k}") for k, _ in SEGS if k != "oth")
        for k, _ in SEGS: S[R(f"seg_{k}")] = f"=({R('rev')}-{R('mhp')}*{R('fx')}/10)*{R('sh_'+k)}" + (f"+{R('mhp')}*{R('fx')}/10" if k == "mfg" else "")   # MHP 客戶以車廠為主，列製造業分部
        S[R("chk1")] = "=" + "+".join(R(f"seg_{k}") for k, _ in SEGS) + f"-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本取 Tokenomics 市場價（有效牌價）；公司未揭露 token 量與代理任務量，故每任務 token 取 Tokenomics 任務 5 值（類比），不以聊天基數乘倍數。MHP 營收全數列在 Manufacturing，占比列不含 MHP；分部占比除 BFSI 與 CMT 有敏感度參數外持平於 FY2026，Others 為殘差。").font = BOLD

# ---------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：官方報告分部六個（Ind AS 108；BFSI、Manufacturing、Consumer Business、CMT、Life Sciences and Healthcare、Others），營收與分部業績為公司法定公告口徑。INR crore（EPS 為盧比）。"
P["A2"] = "FY2024A–FY2026A 取自 Q 頁；FY2027E–FY2032E 為情境預測（不含例外項目）。營業利益＝營收−員工−設備與授權−其他費用−折舊攤銷（未扣財務成本，即公司新聞稿的營業利益率口徑）。分部營收＝合併營收 × 占比；分部業績（未扣折舊攤銷）＝分部營收 ×（FY2026 分部利益率＋全公司共同平移），平移使六分部合計恆等於營業利益＋折舊攤銷。"
PLB = ["rev", "c0", "cogs_x", "inf", "cogs", "gp", "opx_r", "opex", "da", "ebit", "capex", "nopat", "dwc", "acq", "fcff", "oth", "ebt", "taxx", "ni", "nci", "ni_own", "shs", "eps", "gate", "kshift"] + [f"oi_{k}" for k, _ in SEGS] + ["chk_oi"]
PLL = {"rev": "營收", "c0": "交付成本率（員工＋設備與授權，不含推論）", "cogs_x": "交付成本（員工＋設備與授權，不含代理推論）", "inf": "代理推論成本", "cogs": "交付成本合計", "gp": "毛利（營收−交付成本）", "opx_r": "其他費用率", "opex": "其他費用",
       "da": "折舊與攤銷", "ebit": "營業利益", "capex": "資本支出（含租賃現金支出）", "nopat": "NOPAT（營業利益 − MAX(0,營業利益)×稅率；股票薪酬為 0）", "dwc": "營運資金增加", "acq": "併購與 HyperVault 出資現金",
       "fcff": "無槓桿自由現金流 FCFF（NOPAT＋折舊−資本支出（含租賃）−營運資金增加−併購）", "oth": "業外淨額（其他收入−財務成本；歷史年度另含例外項目）", "ebt": "稅前利益", "taxx": "所得稅", "ni": "淨利（含非控制權益）", "nci": "非控制權益",
       "ni_own": "歸屬股東淨利", "shs": "加權股數（M）", "eps": "EPS（稀釋，盧比）", "gate": "收支（FCFF＋稅後業外淨額−股利）", "kshift": "分部利益率共同平移", "chk_oi": "檢查：六分部業績合計 −（營業利益＋折舊攤銷）"}
for k, nm in SEGS: PLL[f"oi_{k}"] = f"{nm.split('（')[0]} 分部業績（折舊攤銷前的分部營業利益）"
PR = {}
BASE0 = 70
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
            P[R("rev")] = f"={QH('rev', y)}"; P[R("cogs")] = f"={QH('emp', y)}+{QH('equip', y)}"; P[R("gp")] = f"={R('rev')}-{R('cogs')}"
            P[R("opex")] = f"={QH('othx', y)}"; P[R("da")] = f"={QH('da', y)}"; P[R("ebit")] = f"={R('gp')}-{R('opex')}-{R('da')}"
            P[R("capex")] = f"={QH('capex', y)}"
            P[R("oth")] = f"={QH('pbt', y)}-{R('ebit')}"; P[R("ebt")] = f"={QH('pbt', y)}"; P[R("taxx")] = f"={QH('tax', y)}"
            P[R("ni")] = f"={QH('ni_all', y)}"; P[R("nci")] = f"={QH('ni_all', y)}-{QH('ni', y)}"; P[R("ni_own")] = f"={QH('ni', y)}"
            P[R("shs")] = f"={QH('sh', y)}"; P[R("eps")] = f"={QH('eps', y)}"
            for k, _ in SEGS: P[R(f"oi_{k}")] = f"={QH('sr_'+k, y)}"
            P[R("chk_oi")] = "=" + "+".join(R(f"oi_{k}") for k, _ in SEGS) + f"-({R('ebit')}+{R('da')})-({QH('exc', y)}*0)"
            continue
        fx = f"Seg!{c}{sr['fx']}/10"
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        P[R("c0")] = f"=(({QH('emp', 'FY2026')}+{QH('equip', 'FY2026')})/{QH('rev', 'FY2026')})+{I('c0_dr')}*Seg!{c}{sr['t']}"
        P[R("cogs_x")] = f"={R('c0')}*(Seg!{c}{sr['r0']}*(1-{I('cs')}*Seg!{c}{sr['a']})+Seg!{c}{sr['incr']})*{fx}+Seg!{c}{sr['mhp']}*{fx}*(1-{I('mhp_m')}-{R('opx_r')}-{I('da_pct')})"   # MHP 的成本使其營業利益率＝mhp_m
        P[R("inf")] = f"=Seg!{c}{sr['inf']}*{fx}"
        P[R("cogs")] = f"={R('cogs_x')}+{R('inf')}"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("opx_r")] = f"=({QH('othx', 'FY2026')}/{QH('rev', 'FY2026')})+{I('opx_h1w')}*({QV('h1_othx','C')}/{QV('h1_rev','C')}-{QH('othx', 'FY2026')}/{QH('rev', 'FY2026')})+{I('opx_dr')}*Seg!{c}{sr['t']}"
        P[R("opex")] = f"={R('rev')}*{R('opx_r')}"
        P[R("da")] = f"={R('rev')}*{I('da_pct')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}-{R('da')}"
        P[R("capex")] = f"={R('rev')}*({I('capex_pct')}+{I('lease_pct')})"
        P[R("nopat")] = f"={R('ebit')}-MAX(0,{R('ebit')})*{I('tax')}"
        P[R("dwc")] = f"={I('wc_k')}*({R('rev')}-{Pv('rev')})" if y != "FY2028" else f"={I('wc_k')}*({R('rev')}-Seg!{c}{sr['mhp']}*{fx}-{Pv('rev')})"   # MHP 併入時的營運資金已含在買價
        P[R("acq")] = f"={I('acq27')}" if y == "FY2027" else (f"={I('acq_run')}+{I('hv_out')}" if y in ("FY2028", "FY2029", "FY2030") else f"={I('acq_run')}")
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}-{R('acq')}"
        P[R("oth")] = f"={I('oth_net')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"; P[R("taxx")] = f"=MAX(0,{R('ebt')})*{I('tax')}"; P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = f"={R('ni')}*{I('nci_pct')}"; P[R("ni_own")] = f"={R('ni')}-{R('nci')}"
        P[R("shs")] = f"={I('sh27')}" if y == "FY2027" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni_own')}*10/{R('shs')}"
        P[R("gate")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{R('shs')}/10"
        base_oi = "+".join(f"Seg!{c}{sr['seg_'+k]}*{QH('sr_'+k,'FY2026')}/{QH('seg_'+k,'FY2026')}" for k, _ in SEGS)
        P[R("kshift")] = f"=({R('ebit')}+{R('da')}-({base_oi}))/{R('rev')}"
        for k, _ in SEGS:
            P[R(f"oi_{k}")] = f"=Seg!{c}{sr['seg_'+k]}*({QH('sr_'+k,'FY2026')}/{QH('seg_'+k,'FY2026')}+{R('kshift')})"
        P[R("chk_oi")] = "=" + "+".join(R(f"oi_{k}") for k, _ in SEGS) + f"-({R('ebit')}+{R('da')})"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
EPSL = "EPS（稀釋，盧比）"
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", EPSL, "淨利年增率"]
P.cell(4, 1, "標準損益表（Ind AS；INR crore，EPS 為盧比；情境 B）：FY2024A–FY2026A 實績、FY2027E–FY2032E 預測；營業成本＝員工＋設備與授權（＋代理推論），營業費用＝其他費用＋折舊攤銷；其他收入＝其他收入−財務成本（歷史年度另含例外項目）；稅後淨利＝歸屬股東").font = BOLD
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
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"; P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}+{ref('da')}"; P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"; P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"; P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni_own')}"; P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR[EPSL]}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2024" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "歷史年度的營業利益為例外項目前（FY2024 例外 958、FY2026 例外 4,526 列在其他收入一列）；預測期不含例外項目。FY2024 年增率需 FY2023 同口徑資料，本模型未列（未找到）。")
P.cell(23, 1, "分部營收與分部業績（情境 B；官方報告分部，Ind AS 108）").font = BOLD
SEGP = {}
for k, nm in SEGS: SEGP[nm] = (f"seg_{k}", "rev")
SEGP["營收合計（六分部）"] = (None, "rev")
for k, nm in SEGS: SEGP[f"{nm.split('（')[0]} 分部業績（折舊攤銷前的分部營業利益）"] = (f"oi_{k}", "oi")
SEGP["分部業績合計（六分部；＝營業利益＋折舊攤銷）"] = (None, "oi")
SPR = {}
for i, (lab, (k, kind)) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw; P.cell(rw, 1, lab)
    for y, c in YC.items():
        if k and kind == "rev": P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
        elif k: P[f"{c}{rw}"] = f"={c}{b[k]}"
        else: P[f"{c}{rw}"] = f"=SUM({c}{rw-6}:{c}{rw-1})"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CHKL = ["檢查：分部營收合計 − 合併營收", "檢查：分部業績合計 −（營業利益＋折舊攤銷）", "檢查：分部營收合計 − 公司揭露合併營收（歷史年度）", "檢查：營收 − 營業成本 − 營業費用 − 營業利益（歷史年度）", "檢查：三情境分部營收合計 − 合併營收"]
for i, l in enumerate(CHKL): P.cell(CK + i, 1, l)
for y, c in YC.items():
    P[f"{c}{CK}"] = f"={c}{SPR['營收合計（六分部）']}-{c}{STR['營收']}"
    P[f"{c}{CK+1}"] = f"={c}{SPR['分部業績合計（六分部；＝營業利益＋折舊攤銷）']}-({c}{b['ebit']}+{c}{b['da']})"
    P[f"{c}{CK+2}"] = f"={c}{SPR['營收合計（六分部）']}-{QH('rev', y)}" if y in HIST else 0
    P[f"{c}{CK+3}"] = f"={c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['營業費用']}-{c}{STR['營業利益']}" if y in HIST else 0
    P[f"{c}{CK+4}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
assert CK - 1 < BASE0

# ---------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：FY2027E～FY2032E；永續價值＝（NOPAT − 稅後租賃利息）(FY2033)×(1−g÷RONIC)÷(WACC−g)（tv_alt＝1 時改 FCFF(FY2032)×(1＋g)÷(WACC−g)）；期中折現。現金流自資產負債表日（2026-09-30，FY2027 Q2 季底）起算：FY2027 只計全年 FCFF 減 H1 已實現（In 頁 q1_*），折現到股價基準日；三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄）。年度起訖日：FY(y)＝(y−1)-04-01～y-03-31。金額 INR crore。"
DR = {}
KEYS = ["start", "end", "fcff", "ytd", "frac", "t", "df", "pv"]
KLAB = ["年度起日", "年度迄日", "FCFF（全年）", "資產負債表日前已實現 FCFF（營業現金流−資本支出−租賃現金支出−併購；Ind AS 營業現金流已排除利息與投資收益、未扣財務成本，故不再扣稅後業外；只在資產負債表日落在該年度內時）", "計入比例（資產負債表日之後；只用於折現時點與跨年判斷）", "折現時點（年；自股價基準日到期中）", "折現因子", "現值"]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 13
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(KEYS)}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in YEARS[3:]:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(KEYS, KLAB): Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in YEARS[3:]:
        c = YC[y]; yy = int(y[2:])
        Dp[f"{c}{DR[s]['start']}"] = f"=DATE({yy-1},4,1)"; Dp[f"{c}{DR[s]['end']}"] = f"=DATE({yy},3,31)"
        for k in ("start", "end"): Dp[f"{c}{DR[s][k]}"].number_format = "yyyy-mm-dd"
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        st, en = f"{c}{DR[s]['start']}", f"{c}{DR[s]['end']}"
        Dp[f"{c}{DR[s]['frac']}"] = f"=MAX(0,MIN(1,({en}-MAX({st}-1,{I('bs_date')}))/({en}-{st}+1)))"
        Dp[f"{c}{DR[s]['t']}"] = f"=MAX(0,((MAX({st},{I('bs_date')}+1)+{en})/2-{I('px_date')})/365)"
        Dp[f"{c}{DR[s]['ytd']}"] = f"=IF(AND({I('bs_date')}>={st},{I('bs_date')}<{en}),{I('q1_ocf')}-{I('q1_capex')}-{I('q1_lease')}-{I('q1_acq')},0)"
        fr = f"{c}{DR[s]['frac']}"
        Dp[f"{c}{DR[s]['pv']}"] = f"=IF(AND({fr}>0,{fr}<1),{c}{DR[s]['fcff']}-{c}{DR[s]['ytd']},{c}{DR[s]['fcff']}*{fr})*{c}{DR[s]['df']}"
    Dp.cell(DR[s]["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；FY2032 年底）"); Dp[f"K{DR[s]['pv']+1}"] = f"=(K{DR[s]['end']}-{I('px_date')})/365"
    Dp.cell(DR[s]["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊−資本支出−營運資金增加−併購）−FCFF（應為 0）")
    for y in YEARS[3:]:
        c = YC[y]
        Dp[f"{c}{DR[s]['pv']+2}"] = f"={c}{DR[s]['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']}-PL!{c}{PR[s]['acq']})"
    DR[s]["tv_ebit"] = DR[s]["pv"] + 3
    Dp.cell(DR[s]["tv_ebit"], 1, f"情境 {s}｜終端年（FY2032E）營業利益（終值自洽檢查用）"); Dp[f"K{DR[s]['tv_ebit']}"] = f"=PL!K{PR[s]['ebit']}"
    DR[s]["tv_ratio"] = DR[s]["pv"] + 4
    Dp.cell(DR[s]["tv_ratio"], 1, f"情境 {s}｜對照：明確期最後一年 FCFF ÷ NOPAT（本模型無延伸期；終值隱含 1−g÷RONIC）"); Dp[f"K{DR[s]['tv_ratio']}"] = f"=PL!K{PR[s]['fcff']}/PL!K{PR[s]['nopat']}"
GATE = 4 + 3 * 13 + 1
Dp.cell(GATE, 1, "收支關卡：自由現金流扣股利（FY2027–FY2031 五年合計；INR crore；欄 B／C／D＝情境 A／B／C）")
for col, s in zip("BCD", "ABC"):
    Dp[f"{col}{GATE}"] = f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})"
Dp.cell(GATE + 1, 1, "檢查：收支關卡 B − 逐年加總（應為 0）"); Dp[f"B{GATE+1}"] = f"=C{GATE}-(PL!F{PR['B']['gate']}+PL!G{PR['B']['gate']}+PL!H{PR['B']['gate']}+PL!I{PR['B']['gate']}+PL!J{PR['B']['gate']})"

RCR_REV27, RCR_OM27 = 5, 6   # Recon 列號（h1=3、g27=4、rev27=5、om27=6；建置後斷言）
# ---------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "valr", "gate", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "leasex", "nciv", "divv", "netcash", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ttm_rev", "mult", "ev_c", "comp12",
         "sp8", "g3h", "g3_dcf", "g3_ev", "g3_rate", "g3_rev", "g3_om", "g3_flag", "sp11", "tvh", "tv_chk", "sbc_last", "g13", "sp7", "gaph", "gap", "gap_t", "gap_m", "gap_sbc", "gap_lev", "gap_rr", "gap_sum", "ownh", "own_ev", "own_ps", "own_ratio", "rerate", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp10", "psh", "ps1", "ps2", "ps3", "ps4", "ps5", "ps6", "ps_med", "ps_n", "stale_rf", "ps_note",
         "sp9", "sbch", "sbc_pv", "sbc_tv", "sbc_ev", "sbc_vps", "sbc_dcf12", "sbc_cmp", "sbc_w", "sbc_note"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 基本股數）加權；目標價為 12 個月後（股價基準日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。金額 INR crore，每股 INR。")
V.cell(VR["hint"], 1, "G6：主腿為 P/S，與歷史相對倍數（PS／PSG）同口徑；PS／PSG 相對值已含利潤率差，套到盈餘型倍數會重複計入。本版未列 EV／EBIT 對照列（同業 EV 與營業利益未取，不進目標價）。同業 6 家（少於 8 家，不做迴歸）；P/S 不受匯率影響（分子分母同幣別）。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


wr = lambda s: I("tp_w" + s)
vrow("px", "現價（INR）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
vrow("dcf_tp", "DCF 目標價（情境加權；INR）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P/S 主腿；情境加權；INR）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；INR）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
tier = lambda u: f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
vrow("valr", "估值評等（DCF 與 Comparable 加權，只看上檔空間）", "=" + tier(f"B{VR['up']}"))
vrow("gate", "入不敷出判定用：基準情境 FY2027–FY2031 收支合計（INR crore）", f"=DCF!C{GATE}")
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate"]}>=0,"通過（FY2027–FY2031 自由現金流扣股利合計為正）","不通過（資金缺口，不得買進）")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["valr"]}="買進",B{VR["valr"]}="強力買進")),"收支不足",B{VR["valr"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF；盧比口徑）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（INR crore；評價股數 × 現價 ÷ 10）", f"={I('px')}*B{VR['sh']}/10")
vrow("dmkt", "債務本金（INR crore；含 Sens 的租賃負債案）", f"={I('debt')}+{I('lease_v')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC（含 wacc_adj 平移）", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}+{I('wacc_adj')}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率（盧比口徑＝(1＋g 美元口徑)×(1＋盧比年貶值率)−1）", f"=(1+{I('g_tv')})*(1+{I('fx_g')})-1")
V.cell(VR["ndh"], 1, "淨現金（2026-09-30 資產負債表；INR crore；無借款；租賃負債基準不列（其現金支出已在 FCFF））").font = BOLD
vrow("cashx", "現金及約當現金＋其他銀行存款＋投資", f"={I('cash')}")
vrow("ndebt", "借款本金", f"={I('debt')}")
vrow("leasex", "租賃負債（基準 0；Sens 高案 11,808）", f"={I('lease_v')}")
vrow("nciv", "非控制權益（含子公司 Class B 強制可轉換特別股；自股權價值扣除）", f"={I('nci')}")
vrow("divv", "減：資產負債表日後、現價日前已付股利（2026-10-30；每股 12 盧比）", f"={I('div_paid')}")
vrow("netcash", "淨現金減非控制權益與已付股利（負值＝淨債務）", f"=B{VR['cashx']}-B{VR['ndebt']}-B{VR['leasex']}-B{VR['nciv']}-B{VR['divv']}")
vrow("sh", "評價股數（M；流通＋股份基礎給付潛在稀釋）", f"={I('sh_basic')}+{I('rsu')}")
vrow("dps", "期間股利（INR/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!F{pvr}:K{pvr})"
    # IFRS 16（Ind AS 116）：租賃負債不列債務，營業利益只含使用權資產折舊，所以終值要另扣稅後租賃利息（預測期 FCFF 已扣租賃本金＋利息）
    tv_n = f"(PL!K{PR[s]['nopat']}-PL!K{PR[s]['rev']}*{I('lease_pct')}*{I('li_pct')}*(1-{I('tax')}))*(1+$B${VR['g']})*(1-IF({I('tv_usd')}=1,{I('g_tv')}/((1+$B${VR['ronic']})/(1+{I('fx_g')})-1),$B${VR['g']}/$B${VR['ronic']}))"
    tv_f = f"PL!K{PR[s]['fcff']}*(1+$B${VR['g']})"
    V[f"{col}{VR['tvpv']}"] = f"=IF({I('tv_alt')}=1,{tv_f},{tv_n})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}*10/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    # Comparable：目標日 TTM（窗口＝[股價基準日, 目標日]）：FY2027 占 w、FY2028 占 1−w
    w = f"MIN(1,(DCF!$F${DR[s]['end']}-{I('px_date')})/365)"
    V[f"{col}{VR['ttm_rev']}"] = f"={w}*PL!F{PR[s]['rev']}+(1-{w})*(PL!G{PR[s]['rev']}-(1-{I('mhp_comp')})*Seg!G{SR[s]['mhp']}*Seg!G{SR[s]['fx']}/10)"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['ps_med']}*{I('cm_adj')}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ttm_rev']}*{col}{VR['mult']}"   # 規格第 5 節第 2 條：不再扣少數股權
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['ev_c']}*10/{I('sh_basic')}"   # 規格第 5 節第 1 條：除以基本流通股數
    V[f"{col}{VR['wb']}"] = f"={I('w_dcf')}*{col}{VR['dcf12']}+(1-{I('w_dcf')})*{col}{VR['comp12']}"
    V[f"{col}{VR['wc']}"] = f"={col}{VR['wb']}/$B${VR['px']}-1"
vrow("pvx", "明確期 FCFF 現值（INR crore）"); vrow("tvpv", "永續價值現值（INR crore）"); vrow("ev", "企業價值 EV（INR crore）"); vrow("eq", "股權價值（EV＋淨現金減非控制權益；INR crore）")
vrow("vps0", "每股價值（評價日；INR）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；INR）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標日 TTM 營收 ÷ 股數）").font = BOLD
vrow("ttm_rev", "目標日 TTM 營收（INR crore；FY2027 與 FY2028 依目標日窗口加權；不含 MHP 收購營收）"); vrow("mult", "套用 P/S（同業中位 P/S × rel_mult〔cm_adj，PS 讀數〕）"); vrow("ev_c", "Comparable 股權價值（P/S × 目標日 TTM 營收；已是母公司股東市值，不扣非控制權益；INR crore）"); vrow("comp12", "Comparable 情境目標價（P/S 主腿；INR；股權價值÷基本流通股數）")
V.cell(VR["g3h"], 1, "合理性關卡（工作單 G3 第 3 條；發布前必查）").font = BOLD
vrow("g3_dcf", "DCF 目標價 ÷ 現價（小於 0.25 或大於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}")
vrow("g3_ev", "三情境企業價值最小值（INR crore；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_rate", "估值評等為強力買進或強力放空（1＝觸發）", f'=IF(OR(B{VR["valr"]}="強力買進",B{VR["valr"]}="強力放空"),1,0)')
vrow("g3_rev", "FY2027 營收（情境 B）對參照區間中點差距（TCS 不給數字指引；參照＝H1 年化與單一賣方預估；超過 10% 觸發）", f"=ABS(Recon!B{RCR_REV27}/AVERAGE(Recon!C{RCR_REV27}:D{RCR_REV27})-1)")
vrow("g3_om", "FY2027 營業利益率對 H1 實績差距（相對值，超過 10% 觸發）", f"=ABS(Recon!B{RCR_OM27}/AVERAGE(Recon!C{RCR_OM27}:D{RCR_OM27})-1)")
vrow("g3_flag", "合理性關卡是否觸發（1＝觸發）", f"=IF(OR(B{VR['g3_dcf']}<0.25,B{VR['g3_dcf']}>4,B{VR['g3_ev']}<0,B{VR['g3_rate']}=1,B{VR['g3_rev']}>0.1,B{VR['g3_om']}>0.1),1,0)")
V.cell(VR["tvh"], 1, "終值自洽檢查（DCF 規格 v1.1；只標示，不擋建置）").font = BOLD
vrow("tv_chk", "終值假設是否自洽（任一情境終端年 EBIT 為負，或三情境 EV 排序與情境好壞不一致）",
     f'=IF(OR(DCF!K{DR["A"]["tv_ebit"]}<0,DCF!K{DR["B"]["tv_ebit"]}<0,DCF!K{DR["C"]["tv_ebit"]}<0,C{VR["ev"]}<D{VR["ev"]},D{VR["ev"]}<E{VR["ev"]}),"終值假設不自洽（該情境 DCF 不作估值依據）","通過")')
vrow("sbc_last", "明確期最後一年（FY2032E）股票薪酬占營收（現金流量表口徑）", f"={I('sbc_pct')}")
vrow("g13", "G13 是否適用（最後一年占營收高於 15% 才適用）", f'=IF(B{VR["sbc_last"]}>0.15,"適用","不適用（低於 15%）")')
V.cell(VR["gaph"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 INR；公式組成）").font = BOLD
vrow("gap", "落差：DCF 情境 B 目標價 − Comparable 情境 B 目標價", f"=D{VR['dcf12']}-D{VR['comp12']}")
vrow("gap_t", "其中時點：DCF 自評價日滾到 12 個月後（每股價值×ke−股利）", f"=D{VR['dcf12']}-D{VR['vps0']}")
vrow("gap_m", "其中倍數（餘項）：評價日標準 DCF 每股價值 − Comparable 目標價 − 股票薪酬項 − 槓桿項（DCF 隱含的 P/S 對同業 P/S × rel_mult）", f"=D{VR['vps0']}-D{VR['comp12']}-B{VR['gap_sbc']}-B{VR['gap_lev']}")
vrow("gap_sbc", "其中股票薪酬：加回版 DCF 情境 B 目標價 − 標準 DCF 情境 B 目標價（TCS 無股份基礎給付，故為 0）", f"=D{VR['sbc_dcf12']}-D{VR['dcf12']}")
vrow("gap_lev", "其中槓桿：P/S 主腿是股權口徑，不加淨現金；DCF 由 EV 加淨現金減非控制權益，差＝淨現金減非控制權益與已付股利 ×10÷評價股數×(1+ke)", f"=B{VR['netcash']}*10/B{VR['sh']}*(1+B{VR['ke']})")
vrow("gap_rr", "（倍數項之中，不另加）相對倍數由現行值回到歷史相對倍數基準所隱含的重估：Comparable 情境 B 以現行相對倍數計與基準之差", f"=D{VR['comp12']}*(B{VR['own_ratio']}/{I('cm_adj')}-1)")
vrow("gap_sum", "檢查：時點＋倍數＋股票薪酬＋槓桿 − 落差（應為 0）", f"=B{VR['gap_t']}+B{VR['gap_m']}+B{VR['gap_sbc']}+B{VR['gap_lev']}-B{VR['gap']}")
V.cell(VR["ownh"], 1, "本公司現行倍數 ÷ 同業中位數與隱含重估（原則第 47 條；P/S 口徑）").font = BOLD
vrow("own_ev", "TCS 現行企業價值（現價 × 評價股數 ＋ 債務 ＋ 非控制權益 − 現金；INR crore）", f"=B{VR['emkt']}+B{VR['dmkt']}+B{VR['nciv']}-B{VR['cashx']}")
vrow("own_ps", "TCS 現行 P/S（股權市值 ÷ TTM 營收＝FY2026 營收 − FY2026 H1 ＋ FY2027 H1；分母期間 2026-09-30）", f"=B{VR['emkt']}/({QH('rev','FY2026')}-{QV('h1_rev','B')}+{QV('h1_rev','C')})")
vrow("own_ratio", "現行 P/S ÷ 同業中位 P/S（現價日）", f"=B{VR['own_ps']}/B{VR['ps_med']}")
vrow("rerate", "隱含重估：若相對 P/S 回到歷史相對倍數（rel_mult 基準）的股價變動", f"={I('cm_adj')}/B{VR['own_ratio']}-1")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；INR）"); vrow("wc", "各情境上檔空間")
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({wr('A')}*C{VR['wb']}+{wr('B')}*D{VR['wb']}+{wr('C')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["psh"], 1, "同業 P/S（G14：software_ai/data/relmult_hist/out/%s；價格日 %s；市值÷最新 TTM 營收，Derived）" % (PPF, PP["as_of"])).font = BOLD
_STALE = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in PPC["stale"]}
_NAMES = {"INFY": "Infosys（INFY）", "WIT": "Wipro（WIT）", "HCLTECH": "HCL Technologies（HCLTECH）", "ACN": "Accenture（ACN）", "CTSH": "Cognizant（CTSH）", "GIB": "CGI（GIB）"}
_ACC = {"INFY": "IFRS（NYSE ADR，美元；3 月制）", "WIT": "IFRS（NYSE ADR，美元價、盧比報表；3 月制）", "HCLTECH": "Ind AS（NSE，盧比；3 月制）", "ACN": "US GAAP；9 月至 8 月會計年度", "CTSH": "US GAAP；曆年", "GIB": "IFRS（加拿大；9 月制；NYSE 掛牌）"}
for i, tk in enumerate(PPC["peers"]):
    rw = VR[f"ps{i+1}"]
    _d = datetime.date.fromisoformat(_STALE.get(tk, PP["as_of"]))
    V.cell(rw, 1, _NAMES[tk]); V.cell(rw, 2, PPC["peers"][tk]).font = BLUE; V.cell(rw, 3, _d).number_format = "yyyy-mm-dd"; V.cell(rw, 4, "%s（價格＝Yahoo Finance（GitHub Actions）收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）；" % (PPF, PX.DATE) + _ACC[tk])
    V.cell(rw, 5, f'=IF(NETWORKDAYS(MIN(C{rw},{I("px_date")}),MAX(C{rw},{I("px_date")}))-1>2,"逾期","")')
assert len(PPC["peers"]) == 6
vrow("ps_med", "同業中位數 P/S（現價日同業 P/S；Sens 對照案可切換為資料庫最近一季中位）", f"=IF({I('ps_use_db')}=1,{I('ps_med_db')},MEDIAN(B{VR['ps1']}:B{VR['ps6']}))")
vrow("ps_n", "家數", f"=COUNT(B{VR['ps1']}:B{VR['ps6']})")
V.cell(VR["stale_rf"], 1, "rf 基準日與現價日相差（交易日；超過 2 個交易日標逾期）")
V[f"B{VR['stale_rf']}"] = f"=NETWORKDAYS(MIN({I('rf_date')},{I('px_date')}),MAX({I('rf_date')},{I('px_date')}))-1"
V[f"C{VR['stale_rf']}"] = f'=IF(B{VR["stale_rf"]}>2,"逾期","未逾期")'
V.cell(VR["ps_note"], 1, "G14：同業 P/S 取 %s 現價日（市值÷最新 TTM 營收；逾期家數 %d／%d）；資料庫最近一季中位（%.2f，%s，%d 家）列為 Sens 對照案。TCS 自身 P/S %.4f（%s）。rel_mult 只取 PS 讀數（方法 %s，Derived；PS 讀數 %.3f；PSG 讀數 %.3f 不採用，差 %.0f%%）。" % (PP["as_of"], PPC["n_stale"], PPC["n_listed"], PPC["db_last_quarter"]["median"], PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"], PP["companies"]["tcs"]["own_ps"], PPF, RM_METHOD, RM["ps_reading"], RM["psg_reading"], RM["divergence"] * 100))
V.cell(VR["sbch"], 1, "股票薪酬加回 DCF 對照讀數（G5 第 3 條；只作對照，不進加權目標價；TCS 股票薪酬占營收為 0，加回讀數＝標準讀數）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbch']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s_]["pv"]
    terms_ = "+".join(f"PL!{YC[y]}{PR[s_]['rev']}*DCF!{YC[y]}{DR[s_]['frac']}*DCF!{YC[y]}{DR[s_]['df']}" for y in YEARS[3:])
    V[f"{col}{VR['sbc_pv']}"] = f"={I('sbc_pct')}*({terms_})"
    V[f"{col}{VR['sbc_tv']}"] = f"={I('sbc_pct')}*PL!K{PR[s_]['rev']}*(1+$B${VR['g']})*(1-IF({I('tv_usd')}=1,{I('g_tv')}/((1+$B${VR['ronic']})/(1+{I('fx_g')})-1),$B${VR['g']}/$B${VR['ronic']}))/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['sbc_ev']}"] = f"={col}{VR['ev']}+{col}{VR['sbc_pv']}+{col}{VR['sbc_tv']}"
    V[f"{col}{VR['sbc_vps']}"] = f"=({col}{VR['sbc_ev']}+$B${VR['netcash']})*10/$B${VR['sh']}"
    V[f"{col}{VR['sbc_dcf12']}"] = f"={col}{VR['sbc_vps']}*(1+$B${VR['ke']})-$B${VR['dps']}"
vrow("sbc_pv", "加回股票薪酬：明確期現值（INR crore）"); vrow("sbc_tv", "加回股票薪酬：永續價值現值（INR crore）"); vrow("sbc_ev", "企業價值（股票薪酬加回；INR crore）")
vrow("sbc_vps", "每股價值（股票薪酬加回；評價日；INR）")
vrow("sbc_dcf12", "DCF（股票薪酬加回）情境目標價（INR；12 個月後）", f"={wr('A')}*C{VR['sbc_dcf12']}+{wr('B')}*D{VR['sbc_dcf12']}+{wr('C')}*E{VR['sbc_dcf12']}")
vrow("sbc_cmp", "對照：DCF（股票薪酬加回；情境加權）相對標準 DCF 目標價的差距", f"=B{VR['sbc_dcf12']}/B{VR['dcf_tp']}-1")
vrow("sbc_w", "對照：若 DCF 改用加回讀數，加權目標價（INR）與上檔空間", f"={I('w_dcf')}*B{VR['sbc_dcf12']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['sbc_w']}/B{VR['px']}-1")
V.cell(VR["sbc_note"], 1, "TCS 財報未列股份基礎給付費用，股票薪酬占營收以 0 計；加回讀數與標準讀數相同，只作格式對照；不進加權目標價、不改評等。")

for s in "ABC":
    for y in YEARS[3:]:
        c = YC[y]
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{DR[s]['t']}"

# ---------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；主導變數的整本重算反解在 Recon 第 4 節。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。金額 INR crore。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；INR）"), ("px", "現價（INR）"), ("gap", "現價與 DCF 每股價值之差（股權價值；INR crore）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（INR crore）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（INR crore）"), ("ev_imp", "現價隱含的企業價值（INR crore）"), ("scale", "現價隱含的營收規模倍數（相對情境 B）"),
           ("mult_imp", "現價隱含的 EV／營收倍數（情境 B；目標日 TTM 營收）"), ("mult_peer", "同業中位數 P/S（現價日；對照）")]
for i, (k, lab) in enumerate(rv_rows): RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}/10"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in YEARS[3:])
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-IF({I('tv_usd')}=1,{I('g_tv')}/((1+Val!B{VR['ronic']})/(1+{I('fx_g')})-1),Val!B{VR['g']}/Val!B{VR['ronic']}))/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}/10-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['ev_imp']}/Val!D{VR['ttm_rev']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['ps_med']}"

# ---------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 參照值（TCS 不提供數字指引；參照為 H1 實績年化與賣方預估，賣方為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異；說明欄的數字由公式組字。"
RCR = {}
rec_rows = [
 ("h1", "1. 合併層：FY2027（情境 B）", None),
 ("g27", "營收年增率（盧比）", (f"=PL!F{STR['營收年增率']}", f"=C{RCR_REV27}/PL!E{STR['營收']}-1", f"=D{RCR_REV27}/PL!E{STR['營收']}-1", "未找到", "")),
 ("rev27", "營收（INR crore）", (f"=PL!F{STR['營收']}", f"=2*{QV('h1_rev','C')}", 293649, "未找到", "")),
 ("om27", "營業利益率（新聞稿口徑：未扣財務成本、不含例外項目）", (f"=PL!F{STR['營業利益率']}", f"=({QV('h1_rev','C')}-{QV('h1_emp','C')}-{QV('h1_equip','C')}-{QV('h1_othx','C')}-{QV('h1_da','C')})/{QV('h1_rev','C')}", f"=C{RCR_OM27}", "未找到", "")),
 ("eps27", "EPS（盧比）", (f"=PL!F{STR[EPSL]}", f"=2*{QV('h1_eps','C')}", "未找到", "未找到", "H1 FY27 EPS 75.27（含例外項目 668）× 2；賣方 EPS 共識未找到")),
 ("usd27", "美元營收（US$M）", (f"=Seg!F{SR['B']['rev_usd']}", f"=2*({QV('q2_usd','C')}+{QV('q1_usd','C')})", "未找到", "未找到", "參照低＝H1 美元營收 15,266（Q1 7,624＋Q2 7,642）× 2")),
 ("h2", "2. FY2028（情境 B）", None),
 ("rev28", "營收（INR crore）", (f"=PL!G{STR['營收']}", None, 305475, "未找到", "單一賣方預估 305,475（Geojit，經第三方彙整 2026-11-07；Interested-party）")),
 ("eps28", "EPS（盧比）", (f"=PL!G{STR[EPSL]}", None, None, "未找到", "")),
 ("h3", "3. 賣方目標價（個別，Interested-party）", None),
 ("tp1", "個別賣方目標價（INR）", ("=Val!B%d" % VR["tp"], 1800, 2630, "未找到", "Q2 FY27 後六家目標價 1,800（Jefferies）至 2,630（Nomura）；48 位分析師 29 買進、13 持有、6 賣出（第三方彙整 2026-11-07，Interested-party）；平均目標價未找到")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r; Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "參照低", "參照高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None and v != "": Rc.cell(r, j, v)
    r += 1
Rc[f"F{RCR['rev27']}"] = (f'="參照低＝H1 實績 "&TEXT({QV("h1_rev","C")},"#,##0")&" crore × 2（未計下半年季節性）；參照高＝單一賣方預估 293,649（Geojit，經第三方彙整 2026-11-07；Interested-party）。本模型 "&TEXT(B{RCR["rev27"]},"#,##0")&"，FY2027 匯率 "&TEXT(Seg!F{SR["B"]["fx"]},"0.00")&"（H1 實績 "&TEXT({I("fx_h1")},"0.00")&" 與即期 "&TEXT({I("fx_spot")},"0.00")&" 的平均）。"')
Rc[f"F{RCR['g27']}"] = (f'="本模型 FY2027 美元營收 "&TEXT(Seg!F{SR["B"]["rev_usd"]},"#,##0")&" 百萬（年增 "&TEXT(Seg!F{SR["B"]["rev_usd"]}/Seg!E{SR["B"]["rev_usd"]}-1,"0.0%")&"），盧比年增 "&TEXT(B{RCR["g27"]},"0.0%")&"；AI 前成長＝人力 "&TEXT({I("hg")},"0.0%")&"＋價格 "&TEXT({I("rg")},"0.0%")&"，AI 淨效果 "&TEXT(Seg!F{SR["B"]["net"]},"#,##0")&" 百萬美元。"')
Rc[f"F{RCR['om27']}"] = (f'="本模型 "&TEXT(B{RCR["om27"]},"0.0%")&"，H1 實績 "&TEXT(C{RCR["om27"]},"0.0%")&"（新聞稿 24.0%）；FY2026 為 25.0%。交付成本率持平於 FY2026；其他費用率改持平於 H1 實績 "&TEXT({QV("h1_othx","C")}/{QV("h1_rev","C")},"0.0%")&"（FY2026 全年 "&TEXT({QH("othx","FY2026")}/{QH("rev","FY2026")},"0.0%")&"；In 頁 H1 實績權重 "&TEXT({I("opx_h1w")},"0")&"，2026-12-19 依獨立核對）；與 H1 的差距來自折舊攤銷率（模型 "&TEXT({I("da_pct")},"0.0%")&"、H1 "&TEXT({QV("h1_da","C")}/{QV("h1_rev","C")},"0.0%")&"）與推論成本等 AI 淨效果。"')
assert RCR["rev27"] == RCR_REV27 and RCR["om27"] == RCR_OM27
r += 1
Rc.cell(r, 1, "4. 反解（整本重算）：支持現價所需的主導變數值（原則第 4 條）").font = BOLD
RC_REV = r + 1
revs = json.load(open(REVS, encoding="utf-8")) if REVS else None
Rc.cell(RC_REV, 1, "主導變數（Sens 頁 AI 命題參數中對加權目標價影響最大者）")
Rc.cell(RC_REV + 1, 1, "基準值"); Rc.cell(RC_REV + 2, 1, "支持現價所需值（整本重算二分／割線法；加權目標價＝現價）"); Rc.cell(RC_REV + 3, 1, "說明")
if revs:
    Rc.cell(RC_REV, 2, revs["label"]); Rc.cell(RC_REV + 1, 2, revs["base"]); Rc.cell(RC_REV + 2, 2, revs["solved"]); Rc.cell(RC_REV + 3, 2, revs["note"])
else:
    Rc.cell(RC_REV, 2, "未解（尚未跑反解）")
r = RC_REV + 5
Rc.cell(r, 1, "5. 口徑與未找到").font = BOLD
Rc.cell(r + 1, 1, "同業 P/S 取自 %s（現價日 %s；逾期 %d 家）；同業 6 家，準則（IFRS、Ind AS、US GAAP）與會計年度各異，未逐家調整；P/S 不受租賃處理與匯率影響。未取得 NTM 口徑倍數，以現價日 P/S 乘目標日 TTM 營收。" % (PPF, PP["as_of"], PPC["n_stale"]))
Rc.cell(r + 2, 1, "FY2027 H1（2026-04-01 至 09-30）實績已滾入：資產負債表日 2026-09-30（現金與投資、非控制權益、股數）；DCF 的 FY2027 只計全年 FCFF 減 H1 已實現；Q 頁列 H1 實績與 Q1 分部。年度預測參數未向 H1 或賣方預估收斂。Q3 FY27（截至 2026-12-31）預計 2027-01 公布，截至 2026-12-19 尚未公布。")
Rc.cell(r + 3, 1, "未找到：利用率（2026 年新聞稿未列）、計費工時與時薪、價量拆分、AI 營收的增量與轉型拆分、token 量與代理任務量、第二個寫明基準指數的對 Nifty β 來源、賣方共識（EPS 與營收的家數與中位數）、FY2024 資本支出與營業現金流（未查）；詳見 research_tcs.md 第 9 節。")
RC_END = r + 3

r = RC_END + 2
Rc.cell(r, 1, "6. 股票薪酬加回 DCF 讀數（G5 第 3 條；只作對照，不進加權目標價）").font = BOLD
RC_SBC = r + 1
Rc.cell(RC_SBC, 1, "DCF 目標價（標準：股票薪酬費用化；情境加權；INR）"); Rc.cell(RC_SBC, 2, f"=Val!B{VR['dcf_tp']}")
Rc.cell(RC_SBC + 1, 1, "DCF 目標價（股票薪酬加回；情境加權；INR）"); Rc.cell(RC_SBC + 1, 2, f"=Val!B{VR['sbc_dcf12']}")
Rc.cell(RC_SBC + 2, 1, "每股價值（評價日；情境 B；標準／股票薪酬加回；INR）"); Rc.cell(RC_SBC + 2, 2, f"=Val!D{VR['vps0']}"); Rc.cell(RC_SBC + 2, 3, f"=Val!D{VR['sbc_vps']}")
Rc.cell(RC_SBC + 3, 1, "說明")
Rc.cell(RC_SBC + 3, 2, f'="TCS 無股份基礎給付費用，股票薪酬加回後 DCF 目標價仍為 "&TEXT(B{RC_SBC+1},"0.00")&" 盧比（標準 "&TEXT(B{RC_SBC},"0.00")&"；差 "&TEXT(Val!B{VR["sbc_cmp"]},"+0.0%;-0.0%")&"）。只作對照，不進加權目標價。"')
RC_END2 = RC_SBC + 3

# ---------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "token 價格高案（cps 高）只動成本一邊，標「上界」；另列價格與自動化量聯動、模型路由（改用便宜模型）的組合案（原則第 44 條）。群組 IF_HoldEcon 不適用。WACC ±1 個百分點（wacc_adj）與終值替代法（tv_alt）依 DCF 規格第 4 節列入。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"tcs-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS and os.path.exists(SENS) else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（盧比）", "投資建議"], 1): Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用：TCS 不持有對外出租的算力（HyperVault 資料中心以 hv_out 案處理）。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"; So.cell(2, 1, "項目"); So.cell(2, 2, "內容")
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_PriceFresh／Cached／Out_Terra／Sol／Astra、IF_TaskSucc_Terra／Sol／Astra（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", RES), ("公司公告", "Q2 FY27 Ind AS 合併財報與新聞稿（INR、USD；2026-10-08）；Q1 FY27 財務結果與新聞稿（2026-07-09）；FY26 經查核財務結果、合併財報與 Q4 新聞稿（2026-04-09）；FY25 經查核財務結果（BSE 2025-04-10）與 Q4 新聞稿；Q4 FY24 美元新聞稿；HyperVault 新聞稿（2025-11-20）。皆自 tcs.com 投資人關係頁取得"),
            ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/%s（價格日 %s）；無 EV／EBIT 對照列" % (PPF, PP["as_of"])), ("歷史相對倍數", "software_ai/data/relmult_hist/out/tcs.json（產生日 %s；方法 %s；PS %d 點、PSG %d 點）" % (RM["generated"], RM_METHOD, RM["valid_points"]["ps"], RM["valid_points"]["psg"])),
            ("市場資料", "Yahoo Finance（GitHub Actions）收盤（TCS %s；USDINR %s）；software_ai/data/market_params_%s.json（印度 10 年期 rf %s；美國 10 年期 rf 只用於利率平價的盧比貶值率）；Beta：TopStockResearch NSE:TCS（對 NIFTY50，4 年月報酬，2026-12-19 讀取）；對照 GuruFocus 1.06" % (PXS, FXD.isoformat(), PX.DATE, RFD.isoformat())),
            ("本版事前驗證", "未做")]
for i, (a, b2) in enumerate(src_rows, 3): So.cell(i, 1, a); So.cell(i, 2, b2)

# ---------------- README 頁
Rm = SH["README"]
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
sb = SR["B"]
Rm["A1"] = (f'="TCS 個股模型 v{VER}｜市場輸入截止 {PXS}、財報最新年度 FY2026、最新期間 FY2027 H1（資產負債表日 "&TEXT({I("bs_date")},"yyyy-mm-dd")&"）｜成品日 {VDATE}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
Rm["A3"] = (f'="命題：AI 讓每個專案需要的人力變少，按人力計價的營收被侵蝕；AI 新專案（年化 AI 營收已逾營收一成，含既有工作轉型）與資料中心等新業務能補回多少。本模型以交付人力 × 利用率 × 工時 × 美元時薪推 AI 前營收，再依自動化比例、價格保留率與新專案占比推 AI 後營收並換成盧比。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!K{sb["net"]}/1000,"0.00")&" 十億美元（新專案 "&TEXT(Seg!K{sb["incr"]}/1000,"0.00")&" − 定價侵蝕 "&TEXT(Seg!K{sb["eros"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!K{sb["inf"]}/1000,"0.00")&"），AI 後所需交付人力 "&TEXT(Seg!K{sb["hc_ai"]},"0")&" 千人（AI 前 "&TEXT(Seg!K{sb["hc0"]},"0")&" 千人）。"')
Rm["A4"] = "命題的可證偽指標：美元營收與員工數的相對走勢（FY2026 員工 −3.9%、美元營收 −0.5%）、每員工美元營收年增是否明顯高於約 1%、年化 AI 營收增速與季度 TCV 是否維持、固定匯率營收成長是否轉正並持續；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在自動化、價格保留與新專案三項落在情境 A 到 C 區間的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 盧比，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 盧比，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 盧比；情境 B 落差 "&TEXT({VB("gap")},"+0.00;-0.00")&" 盧比，其中時點 "&TEXT({VB("gap_t")},"+0.00;-0.00")&"、倍數 "&TEXT({VB("gap_m")},"+0.00;-0.00")&"、股票薪酬 0、槓桿（淨現金）"&TEXT({VB("gap_lev")},"+0.00;-0.00")&"；倍數項之中相對倍數回到歷史基準的重估約 "&TEXT(-{VB("gap_rr")},"+0.00;-0.00")&" 盧比。"')
Rm["A7"] = (f'="二、情境 B FY2027 營收 "&TEXT(PL!F{STR["營收"]},"#,##0")&" crore（盧比年增 "&TEXT(PL!F{STR["營收年增率"]},"0.0%")&"；美元年增 "&TEXT(Seg!F{sb["rev_usd"]}/Seg!E{sb["rev_usd"]}-1,"0.0%")&"），參照區間 "&TEXT(Recon!C{RCR["rev27"]},"#,##0")&"–"&TEXT(Recon!D{RCR["rev27"]},"#,##0")&"；營業利益率 "&TEXT(PL!F{STR["營業利益率"]},"0.0%")&"，H1 實績 "&TEXT(Recon!C{RCR["om27"]},"0.0%")&"（TCS 不給數字指引；Recon）。"')
Rm["A8"] = (f'="三、每任務推論成本（Tokenomics Sol 層級）"&TEXT({I("cps")},"0.00")&" 美元，FY2032 推論成本僅占美元營收 "&TEXT(Seg!K{sb["inf"]}/Seg!K{sb["rev_usd"]},"0.00%")&"；AI 對 TCS 的影響主要在定價侵蝕與新專案，不在推論成本。"')
Rm["A11"] = (f'="終值與幣別：盧比口徑永續成長率 "&TEXT({VB("g")},"0.00%")&"＝美元口徑 "&TEXT({I("g_tv")},"0.0%")&" 疊加盧比年貶值 "&TEXT({I("fx_g")},"0.00%")&"；基準照 DCF 規格以盧比 g÷盧比 RONIC 計再投資率（"&TEXT({VB("g")}/{VB("ronic")},"0%")&"）。盧比貶值帶來的名目成長對美元計價營收不需再投資，美元口徑對照（tv_usd＝1，再投資率 "&TEXT({I("g_tv")}/((1+{VB("ronic")})/(1+{I("fx_g")})-1),"0%")&"）列在 Sens 頁。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；現行 P/S "&TEXT({VB("own_ps")},"0.00")&" 倍，為同業中位數 "&TEXT({VB("ps_med")},"0.00")&" 倍的 "&TEXT({VB("own_ratio")},"0.00")&" 倍（歷史相對倍數基準 "&TEXT({I("cm_adj")},"0.00")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"；WACC "&TEXT({VB("wacc")},"0.0%")&"、盧比口徑永續成長率 "&TEXT({VB("g")},"0.0%")&"。終值自洽檢查「"&{VB("tv_chk")}&"」；G13「"&{VB("g13")}&"」。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 盧比；分化主要來自自動化比例、價格保留率與新專案占比（FY2032 AI 淨效果 A／B／C 為 "&TEXT(Seg!K{SR["A"]["net"]}/1000,"0.00")&"／"&TEXT(Seg!K{SR["B"]["net"]}/1000,"0.00")&"／"&TEXT(Seg!K{SR["C"]["net"]}/1000,"0.00")&" 十億美元）。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="TCS："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 盧比（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方報告分部六個（Ind AS 108：BFSI、Manufacturing、Consumer Business、Communication, Media and Technology、Life Sciences and Healthcare、Others）；分部營收與分部業績取公司法定公告，六分部合計與合併值差 0；分部業績未扣折舊攤銷與財務成本。"
Rm["A16"] = "命題模組為原型 L；公司不揭露利用率、計費工時、時薪、價量拆分，時薪由 FY2026 美元營收與員工數反推（Derived），自動化比例、價格保留率、新專案占比為 Assumed。與 Accenture 樣板的差異：離岸人力比重高、成本為盧比而營收以美元計（匯率為獨立輸入，交付成本率持平、其他費用率持平於 FY2027 H1 實績）、員工數 FY2026 減少 3.9%（重組 1,388 crore）。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照任務 5（類比）。Comparable 主腿為 P/S：同業中位 P/S（現價日 " + PXS + "，" + PPF + "，逾期 " + str(PPC["n_stale"]) + " 家）× 相對倍數（只用 PS 讀數，" + "%.2f" % CM_BASE + "，Derived）× 目標時點 TTM 營收 ÷ 基本流通股數。未來 12 個月美元成長低於 2%，歷史盧比年增又含貶值，PSG 讀數記 N/M；前一版兩讀數平均 " + "%.2f" % RM["geo_base"] + " 高於近 20 季最高 " + "%.2f" % _PMAX + "，未採用，列 Sens 對照。"
Rm["A18"] = "未做事項：事前驗證；三層基準協調（Coord、C0、兩讀數）不適用：非 Siliconomics 覆蓋；HyperVault 資料中心基準視為價值中性（只出不回列 Sens）；MHP 收購查無交割公告：FY2027 只計併購現金，FY2028 起計營收，利益率以買價等於價值反推（Assumed），同業法不計其營收。"
Rm["A19"] = (f'="合理性關卡（工作單 G3 第 3 條）："&IF({VB("g3_flag")}=1,"觸發，須診斷：","未觸發；")&"DCF 目標價÷現價 "&TEXT({VB("g3_dcf")},"0.00")&"、EV 最小值 "&TEXT({VB("g3_ev")},"#,##0")&" crore、FY2027 營收對參照中點差 "&TEXT({VB("g3_rev")},"0.0%")&"、營業利益率相對 H1 實績差 "&TEXT({VB("g3_om")},"0.0%")&"、評等 "&{VB("valr")}&"。兩法落差主要在倍數項：DCF 以 WACC "&TEXT({VB("wacc")},"0.0%")&" 與 RONIC＝WACC 折現，Comparable 套用 TCS 近 20 季對同業溢價的中位數（rel_mult "&TEXT({I("cm_adj")},"0.00")&"，現行 "&TEXT({VB("own_ratio")},"0.00")&"）；屬經濟判斷而非建模錯誤；恆等式核對皆為 0。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率 "&TEXT({I("rf_date")},"yyyy-mm-dd")&"（與現價日相差 "&TEXT({VB("stale_rf")},"0")&" 個交易日，"&{VB("stale_rf","C")}&"）；USDINR "&TEXT({I("fx_date")},"yyyy-mm-dd")&"；同業 P/S 價格日 {PP["as_of"]}（逾期 {PPC["n_stale"]} 家）；無風險利率取 Trading Economics 印度 10 年期（Interested-party，單一來源）。FY2027 H1（截至 2026-09-30，2026-10-08 公布）已滾入。"')
Rm["A22"] = "主要失效條件（可觀察）：員工數再度下降而美元營收持平或成長（Q2 FY27 員工 598,056、季增約 4 千人）、固定匯率營收年增跌破 0（Q2 FY27 +2.8%）、季度 TCV 跌破 80 億美元（Q2 為 96 億）、年化 AI 營收停止成長（Q2 為 31 億美元）；營業利益率跌破 23%（Q2 為 24.0%）。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("AI 取代交付工時（定價侵蝕）", "是", "a32 與 r 三情境", "每員工美元營收、員工數、固定匯率成長"), ("新專案不足以填補", "是", "n32 三情境", "年化 AI 營收、TCV"), ("推論成本", "是", "Tokenomics 任務 5 成本，Sens 上界", "營業利益率"),
         ("盧比匯率", "部分", "營收以美元換算；成本率不隨匯率變動；fx_g 敏感度；終值再投資率美元口徑對照（tv_usd）", "USDINR、盧比與美元營收成長差"), ("資料中心投資（HyperVault）", "部分", "基準價值中性；hv_out 只出不回案", "資本支出、TPG 出資進度")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "hc_y26、util、hrs、hg、rg、a27、a32_A/B/C、r_A/B/C、n27、n32_A/B/C、tlen、cps、px_dec、fx_h1、fx_spot、fx_g、d_bfsi、d_cmt、mhp_rev", "AI 前營收、定價侵蝕、新專案增量、推論成本、AI 後人力、美元與盧比營收、六分部營收", "人力 × 利用率 × 工時 × 時薪 → R0；自動化與價格保留 → 侵蝕；任務 × 成本 → 推論；× USDINR → 盧比"),
      ("PL", "cs、c0_dr、opx_h1w、opx_dr、da_pct、capex_pct、lease_pct、mhp_m、wc_k、acq27、acq_run、hv_out、tax、oth_net、nci_pct", "交付成本、營業利益、分部業績、FCFF、淨利、EPS", "營收 − 成本 − 費用 → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、fx_g、ronic_sp、wacc_adj、tv_alt、tv_usd、w_dcf、cm_adj、mhp_comp、li_pct、div_paid、股數與淨現金", "WACC、DCF、P/S Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × 相對倍數 × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.2（2026-12-24）：同業法照歷史相對倍數規格第 5 節改為只用 PS 讀數並夾在歷史範圍、除以基本股數、不扣非控制權益；淨現金扣 10 月已付股利；終值扣稅後租賃利息；FY2028 起加入 MHP 營收；v0.1（2026-12-19）首版；樣板 software_ai/accenture/ v0.4，Val 與 RevDCF 的 P/S 口徑參照 software_ai/cognizant/ v0.2；FY2027 H1 實績滾入（資產負債表日 2026-09-30）。2026-12-19 依獨立核對修正（專案預設）：β 改用對印度大盤（0.81，區間 0.5–1.1）；H1 已實現 FCFF 不再扣稅後業外（Ind AS 營業現金流已排除）；其他費用率持平於 H1 實績；新增終值再投資率美元口徑對照案。未做事前驗證。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$K$5")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "Q1R": Q1R, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "PP_PATH": os.path.join(DATA, "relmult_hist", "out", PPF), "HDR_R": hdr_r, "GATE": GATE, "RC_REV": RC_REV, "RC_END": RC_END, "RC_SBC": RC_SBC, "RC_END2": RC_END2, "CPS": CPS, "EPSL": EPSL}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
