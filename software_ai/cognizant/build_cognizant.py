#!/usr/bin/env python3
"""Cognizant 個股模型 v0.3（原型 L：按人力計價；命題＋官方分部營收 → 損益表 → FCFF DCF＋P/S 主腿 Comparable）。
用法：python3 build_cognizant.py <raw.xlsx> [--sens data/sens_v03_20261224.json] [--rowmap rowmap.json] [--rev data/rev_solve_v03.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。本版未做事前驗證。
樣板：software_ai/accenture/（原型 L）；曆年制、資產負債表日 2026-09-30，FY2026 欄＝9M 實績＋Q4E，DCF 第一期為 Q4 2026 的剩餘天數比例。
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
VER, VDATE = "0.3", "20261224"
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價、rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC = PX.close("CTSH"), PX.rf("US")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"])
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_cognizant.json" % PX.DATE
PP = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PPC = PP["companies"]["cognizant"]["groups"]["all"]
RMF = json.load(open(os.path.join(DATA, "relmult_hist", "out", "cognizant.json"), encoding="utf-8"))   # 歷史相對倍數（PS 與 PSG）
RM = RMF["groups"]["all"]
RM_METHOD = RMF["method_version"].split("（")[0]
PXS = PXD.isoformat()
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]


def task_cost(tier):  # 每成功任務推論成本（Task 5：Coding agent 長程，人類 8 小時）＝每次嘗試成本 ÷ 成功率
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
K25 = "10-K FY2025（SEC 0001058290-26-000008，申報 2026-02-12）https://www.sec.gov/Archives/edgar/data/1058290/000105829026000008/ctsh-20251231.htm"
Q3Q = "10-Q Q3 2026（SEC 0001058290-26-000041，申報 2026-10-29）https://www.sec.gov/Archives/edgar/data/1058290/000105829026000041/ctsh-20260930.htm"
PR3 = "8-K 2026-10-29 Q3 2026 財報新聞稿（https://www.sec.gov/Archives/edgar/data/0001058290/000105829026000039/exhibit9919302026.htm）"
CALL3 = "Q3 2026 法說逐字稿（Webull 轉錄；第三方，非官方 PDF）"
RES = "software_ai/cognizant/data/research_cognizant.md、facts_cognizant.csv"
INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if tag == IP and not inc: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s（Yahoo Finance 日線收盤，未還原股利；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤）" % PXS, "US$/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 CTSH（Yahoo Finance 日線收盤；單一來源）" % PXF)
add("bs_date", "資產負債表日（2026 Q3 末）", "日期", None, datetime.date(2026, 9, 30), None, D0, Q3Q + " 資產負債表")
add("sh_basic", "Class A 流通股數（庫藏股已扣；2026-10-23）", "M股", None, 447.030, None, D0, Q3Q + " 封面：447,030,425 股（2026-10-23）")
add("rsu", "未歸屬 RSU 2.7（2025-12-31；不含 PSU）", "M股", None, 2.7, None, D0, K25 + " 股份獎酬附註：RSU 2.7M；2026-09-30 的數量未取得（10-Q 附註摘要未列），沿用年底值")
add("psu", "未歸屬 PSU 1.6（2025-12-31；以最高績效計；基準 0＝不計入股數，只放 Sens）", "M股", None, 0, 1.6, DE, K25 + " 股份獎酬附註：PSU（最高績效）1.6M；G12 第 1 條：沒有達標機率證據（公司未揭露達標機率；目標未達即不歸屬），不進基準股數；Sens 高案＝全額 1.6M 計入（×(1−沒收比例)）")
add("rsu_fx", "RSU 預期沒收比例（以全額計入評價股數再扣沒收）", "比例", 0.0, 0.077, 0.15, DE, "FY2025 沒收 0.4M ÷（期初 2.8M＋授予 2.4M）＝7.7%（10-K 股份獎酬附註；Derived）")
add("cash", "現金及約當現金 1,515＋短期投資 37（2026-09-30）", "US$M", None, 1552, None, D0, Q3Q + " 資產負債表；長期投資 107 不計；2026-10 起借款調整見債務列")
add("debt", "債務本金（Term Loan 553＋循環信用借款 1,000；不含營業租賃 580）", "US$M", None, 1553, None, D0, Q3Q + " Note 6：長期債務淨額 1,552＋未攤銷融資費 1；營業租賃負債不計入淨債務；融資租賃 10-Q 未單列（年底餘額見 fin_lease）；2026-10-05 新信用協議（Term Loan 550＋循環 1,850，2031 到期）以同額借款置換，本金不變")
add("nci", "非控制權益", "US$M", None, 0, None, D0, Q3Q + " 資產負債表無非控制權益列")
add("ltinv", "長期投資（2026-09-30；帳面，視為非營運資產計入淨現金）", "US$M", 0, 107, None, D0, Q3Q + " 資產負債表：長期投資 107（2025-12-31 為 111）；主要為權益法投資（2025-12-31 為 104，科技業，FY2025 10-K 附註 1）；低端 0＝不計")
add("div_q4", "Q4 季股利（每股 0.33；2026-11-25 支付，在現價日之前；現金已離開公司）", "US$M", None, 147.5, None, DE, Q3Q + " 附註：2026-10-28 宣告每股 0.33、11-25 支付；金額＝0.33 × 流通股 447.03M ＝147.5（Derived；對照 Q3 季宣告股利 150，含股權獎酬等價物）。9-30 資產負債表現金尚含此筆")
add("acq_ill", "illumifin 收購款（2026-12-02 完成；金額未揭露，基準 0＝買價等於所得價值）", "US$M", None, 0, 500, AS, "Cognizant 2026-12-02 公告已完成收購 illumifin（長照險行政與營運，約 2,900 人；https://finviz.com/news/428958/），公司未揭露金額。基準 0＝假設買價等於所得價值，對目標價中性，不填假數；高＝500 百萬美元全數付出而沒有帶進任何價值的壓力測試（Assumed）。2026 Q4 的 10-K 公布併購現金後補實數")
add("fin_lease", "融資租賃負債（2025-12-31；2026-09-30 未單列）", "US$M", 0, 22, 100, D0, "FY2025 10-K 附註 6 Leases（F-21 頁）：融資租賃負債流動 10＋非流動 12＝22（2024-12-31 為 8＋15＝23）；2026 Q3 10-Q 只列「Term Loan 與融資租賃還款」合併 9M 34，9-30 餘額未單列，沿用年底值；低端 0＝已還清，高案 100 為 Assumed 上界")
add("dps", "每股股利（年）", "US$/股", None, 1.32, None, DE, "季股利 0.33 × 4（10-Q Note：2026-10-28 宣告，11-25 支付）；未計 2027 年初可能的調升（2026-02 曾調升 6.5%）")
add("rf_date", "無風險利率基準日", "日期", None, RFD, None, D0, "software_ai/data/market_params_%s.json（px.rf(\"US\")；全批統一，G14）" % PX.DATE)
add("rf", "無風險利率（10 年美債）", "比例", 0.040, RFC["value"], 0.055, RFC["tag"], "software_ai/data/market_params_%s.json：%s；第二來源：%s" % (PX.DATE, RFC["source"], RFC["second_source"]))
add("beta_raw", "Beta（5 年；兩來源平均；Blume 調整後用）", "—", 0.7, 0.84, 1.0, D0, "兩來源：StockAnalysis CTSH 統計頁 Beta (5Y) 0.83（頁面更新 2026-11-27）；Yahoo Finance 5 年月 β 0.85（主串於 2026-11-29 提供；本次建置環境無法連線 Yahoo，未重新抓取）；基準取平均 0.84；區間 0.70–1.00 為 Assumed（兩來源僅差 0.02，區間不由來源決定）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前債務信用利差（相對 rf）", "比例", 0.006, 0.010, 0.02, AS, "未找到公司債票面與有效利率（借款為銀行定期貸款與循環信用）；以利差假設")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("tax", "稅率（NOPAT 與損益）", "比例", 0.24, 0.26, 0.28, DE, "9M 2026 GAAP 有效稅率 26.0%（含 APA 一次性利益 34；Q3 2026 為 27.5%；FY2023 24.0%、FY2024 24.3%；FY2025 36.2% 含 OBBBA 一次性 390，排除後約 24.9%）；預測期持平於 9M 2026，區間為敏感度")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("cm_adj", "Comparable 倍數調整係數（本公司對同業中位數的歷史相對倍數；rel_mult 基準）", "倍", RM["sens"]["low"], RM["geo_base"], RM["sens"]["high"], DE,
    "software_ai/data/relmult_hist/out/cognizant.json（產生日 %s；方法 %s）：基準＝%s；PS 讀數 %.4f（%d 點）；PSG 讀數 %.4f 僅供參考（有效點 %d < 12，不進基準）；低／高＝PS 序列歷史最低／最高；同業 ACN、INFY、GIB、EPAM、GLOB、WIT" % (RMF["generated"], RM_METHOD, RM["base_source"], RM["ps_reading"], RM["valid_points"]["ps"], RM["psg_reading_ref_only"], RM["psg_stats"]["n"]))
add("ps_use_db", "同業 P/S 來源切換（0＝現價日同業 P/S；1＝資料庫最近一季中位；Sens 對照案）", "旗標", None, 0, None, AS, "G7 第 2 條：Sens 對照案，基準 0")
add("ps_med_db", "同業 P/S：資料庫最近一季中位（對照用）", "倍", None, PPC["db_last_quarter"]["median"], None, DE, PPF + " db_last_quarter（季末 %s，%d 家；Derived）" % (PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"]))
add("sbc_pct", "股票薪酬占營收（只用於「股票薪酬加回」DCF 對照讀數）", "比例", None, 0.0090, None, DE, "9M 2026 股票薪酬 149 ÷ 營收 16,558＝0.90%（10-Q 現金流量表；FY2025 0.86%；Derived）；預測期持平；對照讀數不進加權目標價")
# ---------------- FY2026 Q4E 與一次性
add("q4_25", "Q4 2025 營收（Q4E 的基期）", "US$M", None, 5333, None, D0, "Q4／FY2025 新聞稿 2026-02-04（https://news.cognizant.com/2026-02-04-Cognizant-Reports-Fourth-Quarter-and-Full-Year-2025-Results）")
add("q4_g", "Q4 2026 營收年增率（Q4E）", "比例", 0.030, 0.038, 0.046, IP, "公司 Q4 指引營收 54.9–55.7 億美元（+3.0%～+4.5%；8-K 2026-10-29），取中點約 +3.8%；低＝指引下緣，高＝Q3 實績年增 4.6%（v0.2.1 的基準，略高於指引上緣）", "公司指引；過去多落在區間內或上緣")
add("q4_restr", "Q4 2026 重組費用（Project Leap；Q4E）", "US$M", 5, 15, 25, IP, "10-Q Note 4 與法說：Project Leap 2026 年預計 140–160，9M 已認列 135，故 Q4 約 5–25；其餘至 2027 Q1", "公司預估成本，可能低估或遞延；列一次性項目（GAAP 口徑）")
add("restr27", "FY2027 重組費用（Project Leap 剩餘；一次性）", "US$M", 20, 60, 110, IP, "Project Leap 總成本 180–250 減 2026 年預計 140–160＝20–110（10-Q Note 4、法說 2026-10-29）；一次性放入 FY2027（GAAP），不改經常性費用率", "公司預估成本，可能低估或遞延")
add("sh_q4", "Q4 2026 加權稀釋股數（僅 EPS 顯示）", "M股", 440, 446, 450, AS, "Q3 2026 加權稀釋 450、2026-10-23 流通 447.0；Q4 持續回購（2026 年預計回饋 2.6B）；僅影響 EPS 顯示")
# ---------------- 命題（原型 L）
add("hc_y25", "期末員工數 FY2025", "千人", None, 351.6, None, IP, "Q4／FY2025 新聞稿（2025-12-31 總員工 351,600）", "公司自揭 KPI（含約數與定義變動）")
add("hc_y26", "期末員工數 FY2026E（以 2026-09-30 值代）", "千人", None, 359.9, None, IP, "8-K 2026-10-29：總員工 359,900（較 2025-09-30 增 10,100）；年底值未公布，以最近一季代", "公司自揭 KPI；年底值為推定")
add("util", "利用率（計費工時 ÷ 可用工時；全預測期持平）", "比例", 0.72, 0.80, 0.88, AS, "公司不揭露利用率（CEO 僅稱 high utilization，無數字）；沿用 unit_economics L_util 區間 72%–88%（基準 80%）；時薪由營收反推，故利用率只影響推論成本與時薪的絕對水準")
add("hrs", "每人年可用工時", "小時/年", 1800, 1880, 1960, AS, "unit_economics L_hrs 基準 1,880（約 47 週 × 40 小時）；公司未揭露；與 L_util、L_rate 同名")
add("hg", "AI 前淨人力成長（含併購併入）", "比例/年", -0.010, 0.010, 0.030, AS, "期末員工數年變動：FY2023 −2.1%、FY2024 −3.1%、FY2025 +4.4%、2025-12→2026-09 九個月 +2.4%（Derived，含 3Cloud、Astreya 併入；平均約 +0.4%～+1.4%）；基準取 1.0%；對應併購現金 acq27、acq_run")
add("rg", "AI 前每工時價格與組合成長（含工資轉嫁）", "比例/年", 0.000, 0.015, 0.030, AS, "營收／平均員工：FY2024 +4.7%、FY2025 +6.3%、FY2026E 約 +1.5%（Derived；含併購與匯率）；公司稱 Q3 每員工營收 +3%（Interested-party）；公司不揭露量價拆分")
add("a27", "AI 自動化工時占比 FY2027（相對 FY2026 基期的增量；情境共同）", "比例", 0.0, 0.02, 0.05, AS, "基期營收已含既有 AI 影響（公司稱逾 50% 軟體開發已 AI 輔助，Interested-party）；無量化的營收替代；起點取 unit_economics L_a26 區間下緣的一部分")
add("n27", "AI 新專案營收占 AI 前營收 FY2027（情境共同）", "比例", 0.0, 0.015, 0.04, AS, "公司稱 AI 順風服務線約占營收 40%、成長為有機服務的 2–3 倍（Interested-party），但含既有業務轉型，不得相加；不揭露 AI 專屬營收；起點為假設")
add("tlen", "代理任務長度（人類完成時間）", "小時", None, TLEN, None, D0, "Tokenomics v22.6 IF_TaskLen 第 5 項（8 小時；長程 Coding agent）；快照 data/tokenomics_snapshot_v22.6.json")
add("cps", "每成功任務推論成本（Sol 層級市場價；Terra 為低、Astra 為高）", "US$/件", CPS["Terra"], CPS["Sol"], CPS["Astra"], AN,
    "Tokenomics v22.6：任務 5 每次嘗試 token（新鮮 200,400／快取 1,263,600／decode 30,000；IF_TaskTok*）× 層級有效牌價（IF_PriceFresh／Cached／Out）÷ 成功率（IF_TaskSucc）；公司未揭露 token 量與代理任務量可校準；選哪一層屬類比。高端＝只動成本一邊的上界")
add("px_dec", "每件推論成本逐年變動（FY2028 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準持平（保守）；低端每年降 25%")
add("cs", "自動化工時省下的交付成本比例（相對交付成本全額）", "比例", 0.3, 0.6, 1.0, AS, "無揭露；9M 2026 營收／員工 +3%、調整後營業利益／員工 +5%（Interested-party）；0.6＝省下的人力一部分被再培訓、閒置與工具成本吃掉")
add("c0_dr", "營業成本率（不含推論）逐年變動（FY2027 起）", "百分點/年", -0.003, 0.001, 0.005, AS, "配平值，不是歷史外推：配合管理費用率每年 −0.3 點，使利益率每年約升 0.3 點。營業成本率歷史每年上升約 0.4～0.7 點（FY2022 64.07%→FY2025 66.28%→9M 2026 66.68%），SG&A 費用率每年下降約 0.7 點，合起來調整後營業利益率每年只升約 0.2～0.3 點（FY2023 15.1%→9M 2026 16.0%）。v0.2.1 讓成本率持平而費用率續降，情境 B 利益率每年升約 0.4 點，快過歷史；成本率每年升 0.1 點後回到約 0.3 點。低端 −0.3 點、高端 +0.5 點")
add("opx_dr", "SG&A 費用率逐年變動（FY2027 起）", "百分點/年", -0.0069, -0.0030, 0.0, AS, "G3 第 1 條：歷史有規模經濟證據——SG&A 金額 FY2023–FY2025 約 3.2B 持平而營收 +9%，費用率 16.80%→16.33%→15.35%→9M 2026 14.74%（扣 India DC 迴轉利益 81；Derived），三段平均 −0.69 點／年（低端）；其中含 NextGen／Project Leap 的一次性節省，不能全額外推，基準取約 0.45 倍（−0.30）；高端 0＝全期持平（下緣）")
add("d_fs", "FS 營收占比逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "持平於 9M 2026（31.1%）；FY2023 30.0%→FY2025 29.2%→9M 2026 31.1%（Derived），趨勢方向分不出來")
add("d_pr", "P&R 營收占比逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "持平於 9M 2026（24.2%）；FY2023 23.9%→FY2025 25.0%→9M 2026 24.2%")
add("d_cmt", "CMT 營收占比逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "持平於 9M 2026（16.1%）；FY2023 16.8%→FY2025 15.6%→9M 2026 16.1%")
add("da_pct", "折舊與攤銷占營收（FY2027 起；損益表單列）", "比例", 0.023, 0.0262, 0.029, DE, "9M 2026 433÷16,558＝2.62%（FY2025 2.61%；含收購無形資產攤銷；持平）；FY2026E 直接取 9M 實績比例")
add("capex_pct", "資本支出占營收", "比例", 0.012, 0.0145, 0.017, DE, "FY2023 1.64%、FY2024 1.50%、FY2025 1.36%、9M 2026 1.53%（Derived），基準取平均約 1.5%；公司未給資本支出指引")
add("wc_k", "營運資金增加占營收增量比例（正值＝使用現金）", "比例", -0.05, 0.25, 0.62, DE, "現金流量表五項（應收、其他資產、應付、遞延收入、其他負債）：FY2025 淨使用 338÷營收增量 1,372＝24.6%（基準）；FY2023–FY2025 合計 1,037÷1,680＝62%（高端）；9M 2026 淨流入 168（低端為負）；歷史雜訊大（Derived；第 23 條，注意正負號）")
add("acq27", "FY2027 併購現金支出（FCFF 內）", "US$M", 210, 800, 1600, AS, "公司不提供 2027 計畫；已知 DyFlex 約 210（2027 Q1 交割，法說）；歷史 FY2023–FY2026 9M：409／1,615／0／1,313，平均約 830；公司資本配置框架約 50% FCF 供併購與回購（10-K p.37，Interested-party）")
add("acq_run", "FY2028 起每年併購現金支出（FCFF 內）", "US$M", 0, 800, 1600, AS, "同上平均約 830；與 hg 的人力併入配套（公司稱併購約貢獻 150 bps 成長）")
add("oth_net", "業外淨額（利息收入－利息費用＋匯兌等）", "US$M", -100, -35, 40, AS, "FY2025 +90、9M 2026 +16、Q3 2026 −9（Derived）；2026-10 起循環借款 1,000 使利息費用上升、現金下降使利息收入減少")
add("sh27", "FY2027 加權稀釋股數（僅 EPS 顯示）", "M股", 435, 440, 448, AS, "2026-10-23 流通 447.0M；2026 年已回購（9M 1.9B，含 500 ASR）；僅影響 EPS 顯示")
add("bb", "FY2028 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.02, 0.04, AS, "FY2024–FY2026 年度加權稀釋股數 497→489→約 460（−1.6%、−6%）；僅影響 EPS 顯示")
SC = {
 "a32": ("AI 自動化工時占比 FY2032（占 AI 前工時；線性自 a27）", "比例", 0.15, 0.20, 0.30, AS, "三情境分化依據：自動化強度。unit_economics L_a32 區間 0.15–0.60（Assumed）；公司稱逾 50% 開發已 AI 輔助（Interested-party）", ""),
 "r": ("價格保留率（被自動化工時中仍向客戶收取的比例）", "比例", 0.60, 0.45, 0.25, AS, "分化依據：定價模式。CEO 稱「re-baselining of productivity has already happened to a large extent」、看到按成果計價機會（Interested-party，無量化）；unit_economics L_r 0.10–0.70", ""),
 "n32": ("AI 新專案營收占 AI 前營收 FY2032（線性自 n27）", "比例", 0.12, 0.08, 0.04, AS, "分化依據：新工作量。AI 順風服務線約占營收 40%（Interested-party）；unit_economics L_n32 0.03–0.25", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
SCN_RNG = {  # 情境輸入的敏感度區間：以相鄰情境的值為界，最外側再往外推一段（Assumed；只供 Sens 頁一次動一個）
 "a32": ((0.10, 0.20), (0.15, 0.30), (0.20, 0.45)), "r": ((0.45, 0.70), (0.25, 0.60), (0.10, 0.45)), "n32": ((0.08, 0.16), (0.04, 0.12), (0.0, 0.08)),
}
for k, v in SETS.items():
    for i, row in enumerate(INP):
        if row[0] == k: INP[i] = row[:4] + (v,) + row[5:]

ws = SH["In"]
ws["A1"] = "Cognizant 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M，會計年度＝曆年（FY2026＝2026-01-01～2026-12-31；最近實績至 2026 Q3，FY2026 欄＝9M 實績＋Q4E）。"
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
    ws.cell(r, 7, tag); ws.cell(r, 8, re.sub(r"https?://\S+", "（網址見 facts 總帳）", src) if "未找到" in src else src); ws.cell(r, 9, inc)
    r += 1
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        IR[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        for col, v_ in zip((4, 6), SCN_RNG.get(pre, ((None, None),) * 3)["ABC".index(s)]):
            if v_ is not None: ws.cell(r, col, v_).font = BLUE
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


# ---------------- Q 頁（法定申報歷史數字）
YEARS = ["FY2023", "FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2023", "FY2024", "FY2025"]
FCY = YEARS[3:]               # FY2026E–FY2032E（FY2026E＝9M 實績＋Q4E）
C1, C2, CL = YC["FY2026"], YC["FY2027"], YC["FY2032"]     # F、G、L
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報歷史數字（US$M；FY2023–FY2025 為曆年會計年度；E／F 欄為 2026 前九個月與 2025 前九個月）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "來源為 10-K FY2025 與 10-Q Q3 2026（經 WebFetch 摘要轉錄，恆等式核對皆通過，見下方核對列）。分部營業利益口徑 2026 Q1 起改變：FY2023–FY2025 為舊口徑（10-K），9M 為新口徑（10-Q），兩者不可相加。"
for j, h in enumerate(["指標", "FY2023", "FY2024", "FY2025", "9M 2026", "9M 2025", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(3, j, h).font = BOLD
QR = {}
qdata = [
 ("seg_hs", "Health Sciences 營收", 5674, 5932, 6347, 4738, 4726, "US$M", K25 + " Note 17（FY2023–FY2025）；" + Q3Q + " Note 2（9M）", D0, ""),
 ("seg_fs", "Financial Services 營收", 5809, 5753, 6173, 5144, 4587, "US$M", "同上", D0, ""),
 ("seg_pr", "Products and Resources 營收", 4628, 4782, 5285, 4014, 3967, "US$M", "同上", D0, ""),
 ("seg_cmt", "Communications, Media and Technology 營收", 3242, 3269, 3303, 2662, 2495, "US$M", "同上", D0, ""),
 ("rev", "合併營收", 19353, 19736, 21108, 16558, 15775, "US$M", K25 + " 損益表；" + PR3, D0, ""),
 ("cogs", "營業成本（Cost of revenues，不含 D&A）", 12664, 12958, 13991, 11041, 10457, "US$M", "同上", D0, ""),
 ("sga", "SG&A（報告值）", 3252, 3223, 3240, 2360, 2434, "US$M", "同上；9M 2026 含 India DC 準備迴轉利益 81", D0, ""),
 ("restr", "重組費用（NextGen／Project Leap）", 229, 134, 0, 135, 0, "US$M", "同上", D0, ""),
 ("da", "折舊與攤銷（損益表單列）", 519, 529, 550, 433, 410, "US$M", "同上", D0, ""),
 ("gain", "處分不動產利益（正＝利益；FY2025 印度辦公園區）", 0, 0, 62, 0, 62, "US$M", "同上", D0, ""),
 ("ebit", "營業利益（GAAP）", 2689, 2892, 3389, 2589, 2536, "US$M", "同上", D0, ""),
 ("dcb", "SG&A 內的一次性利益：India DC 準備迴轉（正＝利益）", 0, 0, 0, 81, 0, "US$M", "10-Q Q3 2026 Note 12 與 Q2 新聞稿：Q2 2026 部分迴轉 2019 India Defined Contribution Obligation（記於 SG&A）", D0, ""),
 ("oth", "其他收入（費用）淨額", 98, 46, 90, 16, 65, "US$M", K25 + " 損益表；" + PR3, D0, ""),
 ("ebt", "稅前利益", 2787, 2938, 3479, 2605, 2601, "US$M", "同上", D0, ""),
 ("tax", "所得稅", 668, 713, 1258, 676, 1023, "US$M", "同上；FY2025 含 OBBBA 一次性 390", D0, ""),
 ("eqm", "權益法投資損益", 7, 15, 9, -4, 4, "US$M", "同上", D0, ""),
 ("ni", "淨利（歸屬股東；無非控制權益）", 2126, 2240, 2230, 1925, 1582, "US$M", "同上", D0, ""),
 ("eps", "稀釋 EPS（GAAP）", 4.21, 4.51, 4.56, 4.14, 3.22, "US$/股", "同上", D0, ""),
 ("sh", "稀釋加權股數", 505, 497, 489, 465, 491, "M股", "同上", D0, ""),
 ("capex", "資本支出", 317, 297, 288, 254, 211, "US$M", K25 + " 現金流量表；" + Q3Q, D0, ""),
 ("sbc", "股票薪酬費用", 176, 175, 181, 149, 137, "US$M", "同上", D0, ""),
 ("cfo", "營業活動現金流", 2330, 2124, 2883, 1836, 2025, "US$M", "同上", D0, ""),
 ("hc", "期末員工數（千人；E／F 欄為 2026-09-30／2025-09-30）", 347.7, 336.8, 351.6, 359.9, 349.8, "千人", "Q4／FY 新聞稿；" + PR3 + "；10-Q Q3 2026", IP, "公司自揭 KPI"),
 ("attr", "自願離職率（Tech Services，近 12 個月；E／F 為 Q3 2026／Q3 2025 新定義）", 0.138, 0.159, 0.139, 0.126, 0.126, "比例", "同上；2026 Q1 起定義改變並重編", IP, "公司自揭 KPI；定義變動"),
 ("sop_hs", "分部營業利益（新口徑）HS（9M；E／F 欄）", None, None, None, 948, 891, "US$M", Q3Q + " Note 12（營收減 other segment items 驗證 HS／FS 標籤）", DE, ""),
 ("sop_fs", "分部營業利益（新口徑）FS（9M）", None, None, None, 812, 758, "US$M", "同上", DE, ""),
 ("sop_pr", "分部營業利益（新口徑）P&R（9M）", None, None, None, 530, 524, "US$M", "同上", D0, ""),
 ("sop_cmt", "分部營業利益（新口徑）CMT（9M）", None, None, None, 353, 301, "US$M", "同上", D0, ""),
 ("old_hs", "分部營業利益（舊口徑，10-K）HS", 1352, 1073, 1233, None, None, "US$M", K25 + " Note 17（FY2024 重編；FY2023 未重編）", D0, ""),
 ("old_fs", "分部營業利益（舊口徑，10-K）FS", 1156, 915, 1029, None, None, "US$M", "同上", D0, ""),
 ("old_pr", "分部營業利益（舊口徑，10-K）P&R", 984, 771, 787, None, None, "US$M", "同上", D0, ""),
 ("old_cmt", "分部營業利益（舊口徑，10-K）CMT", 625, 393, 436, None, None, "US$M", "同上", D0, ""),
 ("rev_py", "上年營收（FY2022；僅供 FY2023 年增率）", 19428, None, None, None, None, "US$M", "8-K FY2023 新聞稿（2024-02）", D0, ""),
 ("ni_py", "上年淨利（FY2022；僅供 FY2023 年增率）", 2290, None, None, None, None, "US$M", "同上", D0, ""),
]
rr = 4
for key, lab, a, b, c_, d, e, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3, 4, 5, 6), (a, b, c_, d, e)):
        if v is not None: Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 7, unit); Q.cell(rr, 8, src); Q.cell(rr, 9, tag); Q.cell(rr, 10, inc)
    rr += 1
CHKQ = []
for lab, f, cols in (("核對：四分部營收合計－合併營收（應為 0）", "{c}%d+{c}%d+{c}%d+{c}%d-{c}%d" % (QR["seg_hs"], QR["seg_fs"], QR["seg_pr"], QR["seg_cmt"], QR["rev"]), "BCDEF"),
               ("核對：營收－營業成本－SG&A－重組－D&A＋處分利益－營業利益（應為 0）", "{c}%d-{c}%d-{c}%d-{c}%d-{c}%d+{c}%d-{c}%d" % (QR["rev"], QR["cogs"], QR["sga"], QR["restr"], QR["da"], QR["gain"], QR["ebit"]), "BCDEF"),
               ("核對：營業利益＋其他－稅前利益（應為 0）", "{c}%d+{c}%d-{c}%d" % (QR["ebit"], QR["oth"], QR["ebt"]), "BCDEF"),
               ("核對：稅前利益－所得稅＋權益法－淨利（應為 0）", "{c}%d-{c}%d+{c}%d-{c}%d" % (QR["ebt"], QR["tax"], QR["eqm"], QR["ni"]), "BCDEF"),
               ("核對：新口徑分部營業利益合計－（營業利益＋重組－處分利益－India DC 利益；應為 0）", "{c}%d+{c}%d+{c}%d+{c}%d-({c}%d+{c}%d-{c}%d-{c}%d)" % (QR["sop_hs"], QR["sop_fs"], QR["sop_pr"], QR["sop_cmt"], QR["ebit"], QR["restr"], QR["gain"], QR["dcb"]), "EF"),
               ("核對：舊口徑分部營業利益合計－未分攤＝營業利益（FY2025：3,485−96；FY2024：3,152−260；FY2023：4,117−1,428；應為 0）", None, "BCD")):
    Q.cell(rr, 1, lab)
    if f is None:
        for col, un in zip("BCD", (1428, 260, 96)):
            Q[f"{col}{rr}"] = f"={col}{QR['old_hs']}+{col}{QR['old_fs']}+{col}{QR['old_pr']}+{col}{QR['old_cmt']}-{un}-{col}{QR['ebit']}"
    else:
        for col in cols: Q[f"{col}{rr}"] = "=" + f.format(c=col)
    CHKQ.append(rr); rr += 1


def QH(key, y):
    col = {"FY2023": "B", "FY2024": "C", "FY2025": "D", "9M26": "E", "9M25": "F"}[y]
    return f"Q!${col}${QR[key]}"


# ---------------- Seg 頁（命題模組；原型 L）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 L：按人力計價）：營收＝AI 前營收 R0（人力 × 利用率 × 可用工時 × 時薪）−（被自動化工時 × 時薪 ×（1−價格保留率））＋ AI 新專案營收；推論成本＝被自動化工時 ÷ 任務長度 × 每成功任務成本（Tokenomics v22.6 快照，不自行估價）。"
           "AI 淨效果＝新專案增量 − 定價侵蝕 − 推論成本。")
S["A2"] = ("變數沿用 software_ai/unit_economics：L_util、L_hrs、L_rate、a（自動化比例）、r（價格保留率）、n（新專案占比）、tier；該模型完成前在本模型 In 頁自建（待其完成後改讀；本版未改）。"
           "FY2026E 為 9M 實績＋Q4E（基期，a＝n＝0；基期營收已含既有 AI 影響）；FY2027E 起三情境以 a32、r、n32 分化。")
SEGLAB = ["t", "hc0", "rate", "r0", "a", "n", "hauto", "tasks", "cps", "eros", "incr", "inf", "net", "hc_ai", "rev", "sh_fs", "sh_pr", "sh_cmt", "sh_hs", "seg_hs", "seg_fs", "seg_pr", "seg_cmt", "chk1"]
LABS = {"t": "年序（FY2026＝0）", "hc0": "AI 前有效人力（年平均，千人）", "rate": "混合計費時薪（FY2026E 營收反推；US$/小時）", "r0": "AI 前營收 R0（人力 × 利用率 × 可用工時 × 時薪）",
        "a": "自動化工時占比 a（相對 FY2026 基期）", "n": "AI 新專案營收占 R0 比例 n", "hauto": "被自動化工時（百萬小時）", "tasks": "代理任務數（百萬件）", "cps": "每成功任務推論成本（US$；Tokenomics）",
        "eros": "AI 淨效果之一：定價侵蝕（R0 × a ×（1−價格保留率））", "incr": "AI 淨效果之二：新專案營收增量（R0 × n）", "inf": "AI 淨效果之三：推論成本（Tokenomics 市場價）",
        "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）", "hc_ai": "AI 後所需交付人力（千人；人力替代的結果）", "rev": "合併營收（R0 − 侵蝕 + 增量）",
        "sh_fs": "FS 營收占比", "sh_pr": "P&R 營收占比", "sh_cmt": "CMT 營收占比", "sh_hs": "HS 營收占比（殘差）",
        "seg_hs": "Health Sciences", "seg_fs": "Financial Services", "seg_pr": "Products and Resources", "seg_cmt": "Communications, Media and Technology",
        "chk1": "檢查：四分部營收合計 − 合併營收"}
SEGK = [("hs", "seg_hs"), ("fs", "seg_fs"), ("pr", "seg_pr"), ("cmt", "seg_cmt")]
SR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：自動化低、價格保留高、新專案多','B':'基準','C':'保守：自動化高、價格保留低、新專案少'}[s] }）").font = BOLD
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
        if y in HIST:
            S[R("rev")] = f"={QH('rev', y)}"
            for k in ("seg_hs", "seg_fs", "seg_pr", "seg_cmt"): S[R(k)] = f"={QH(k, y)}"
            for sg in ("fs", "pr", "cmt", "hs"): S[R("sh_" + sg)] = f"={R('seg_' + sg)}/{R('rev')}"
            S[R("chk1")] = f"={R('seg_hs')}+{R('seg_fs')}+{R('seg_pr')}+{R('seg_cmt')}-{R('rev')}"
            continue
        if y == "FY2026":
            S[R("t")] = 0
            S[R("rev")] = f"={QH('rev', '9M26')}+{I('q4_25')}*(1+{I('q4_g')})"
            S[R("hc0")] = f"=({I('hc_y25')}+{I('hc_y26')})/2"
            S[R("rate")] = f"={R('rev')}*1000000/({R('hc0')}*1000*{I('util')}*{I('hrs')})"
            S[R("r0")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('rate')}/1000000"
            for sg in ("fs", "pr", "cmt"): S[R("sh_" + sg)] = f"={QH('seg_' + sg, '9M26')}/{QH('rev', '9M26')}"
            S[R("sh_hs")] = f"=1-{R('sh_fs')}-{R('sh_pr')}-{R('sh_cmt')}"
            for sg in ("hs", "fs", "pr", "cmt"): S[R("seg_" + sg)] = f"={R('rev')}*{R('sh_' + sg)}"
            S[R("chk1")] = f"={R('seg_hs')}+{R('seg_fs')}+{R('seg_pr')}+{R('seg_cmt')}-{R('rev')}"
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
        S[R("rev")] = f"={R('r0')}-{R('eros')}+{R('incr')}"
        S[R("sh_fs")] = f"={P('sh_fs')}+{I('d_fs')}"; S[R("sh_pr")] = f"={P('sh_pr')}+{I('d_pr')}"; S[R("sh_cmt")] = f"={P('sh_cmt')}+{I('d_cmt')}"
        S[R("sh_hs")] = f"=1-{R('sh_fs')}-{R('sh_pr')}-{R('sh_cmt')}"
        for sg in ("hs", "fs", "pr", "cmt"): S[R("seg_" + sg)] = f"={R('rev')}*{R('sh_' + sg)}"
        S[R("chk1")] = f"={R('seg_hs')}+{R('seg_fs')}+{R('seg_pr')}+{R('seg_cmt')}-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本取 Tokenomics 市場價（有效牌價）；公司未揭露 token 量與代理任務量，故每任務 token 取 Tokenomics 任務 5 值（類比），不以聊天基數乘倍數。全成本對照（IF_FullCostDefault）本版未列。FY2026E 欄的「AI 前人力」以年初年末平均計（年末以 2026-09-30 代）。").font = BOLD

# ---------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：官方報告分部四個產業別（HS、FS、P&R、CMT；10-K Note 17），營收為公司法定附註口徑（GAAP）；分部營業利益採 2026 新口徑（含原未分攤公司成本與攤銷；一次性項目列未分攤）。US$M。"
P["A2"] = "FY2023A–FY2025A 取自 Q 頁；FY2026E＝9M 2026 實績＋Q4E；FY2027E–FY2032E 為情境預測。分部營業利益＝分部營收 ×（9M 2026 分部利益率＋全公司共同平移），平移使四分部合計恆等於調整後營業利益；舊口徑歷史分部利益不可比，不列入本表（見 Q 頁）。"
PLB = ["rev", "c0", "cogs_x", "inf", "cogs", "gp", "sga_r", "sga", "da", "oneoff", "ebit", "adj", "capex", "nopat", "dwc", "acq", "fcff", "oth", "ebt", "taxx", "eqm", "ni", "ni_own", "shs", "eps", "adj_eps", "gate", "kshift", "oi_hs", "oi_fs", "oi_pr", "oi_cmt", "un", "chk_oi"]
PLL = {"rev": "營收", "c0": "營業成本率（不含推論）", "cogs_x": "營業成本（不含代理推論）", "inf": "代理推論成本", "cogs": "營業成本", "gp": "毛利（營收減不含 D&A 的營業成本）", "sga_r": "SG&A 費用率（不含一次性）", "sga": "SG&A（不含一次性利益）",
       "da": "折舊與攤銷（損益表單列）", "oneoff": "一次性項目淨額（重組費用、處分與準備迴轉利益；正＝利益）", "ebit": "營業利益（GAAP）", "adj": "調整後營業利益（營業利益減一次性項目；＝新口徑分部合計）",
       "capex": "資本支出", "nopat": "NOPAT（營業利益×(1−稅率)；股票薪酬已在費用內，不加回）", "dwc": "營運資金增加", "acq": "併購現金支出（FY2026 欄為 Q4E；9M 實績已在資產負債表日現金內）",
       "fcff": "無槓桿自由現金流 FCFF（NOPAT＋折舊−資本支出−營運資金增加−併購）", "oth": "業外淨額", "ebt": "稅前利益", "taxx": "所得稅", "eqm": "權益法投資損益", "ni": "淨利", "ni_own": "歸屬股東淨利（無非控制權益）",
       "shs": "稀釋股數（M）", "eps": "EPS（GAAP 稀釋，美元）", "adj_eps": "EPS（調整後估算：扣除一次性項目稅後；僅對照公司 non-GAAP）", "gate": "收支（FCFF＋稅後業外淨額−股利）", "kshift": "分部利益率共同平移",
       "oi_hs": "Health Sciences 營業利益", "oi_fs": "Financial Services 營業利益", "oi_pr": "Products and Resources 營業利益", "oi_cmt": "Communications, Media and Technology 營業利益", "un": "未分攤（一次性項目）", "chk_oi": "檢查：分部營業利益合計＋未分攤 − 合併營業利益"}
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
    cE = YC["FY2025"]
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("rev")] = f"={QH('rev', y)}"; P[R("cogs")] = f"={QH('cogs', y)}"; P[R("gp")] = f"={R('rev')}-{R('cogs')}"
            P[R("c0")] = f"={R('cogs')}/{R('rev')}"
            P[R("sga")] = f"={QH('sga', y)}+{QH('dcb', y)}"; P[R("sga_r")] = f"={R('sga')}/{R('rev')}"; P[R("da")] = f"={QH('da', y)}"
            P[R("oneoff")] = f"={QH('gain', y)}+{QH('dcb', y)}-{QH('restr', y)}"
            P[R("ebit")] = f"={R('gp')}-{R('sga')}-{R('da')}+{R('oneoff')}"; P[R("adj")] = f"={R('ebit')}-{R('oneoff')}"
            P[R("capex")] = f"={QH('capex', y)}"
            P[R("oth")] = f"={QH('ebt', y)}-{QH('ebit', y)}"; P[R("ebt")] = f"={QH('ebt', y)}"; P[R("taxx")] = f"={QH('tax', y)}"; P[R("eqm")] = f"={QH('eqm', y)}"
            P[R("ni")] = f"={QH('ni', y)}"; P[R("ni_own")] = f"={QH('ni', y)}"
            P[R("shs")] = f"={QH('sh', y)}"; P[R("eps")] = f"={QH('eps', y)}"
            continue
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        if y == "FY2026":
            P[R("c0")] = f"={QH('cogs', '9M26')}/{QH('rev', '9M26')}"
            P[R("sga_r")] = f"=({QH('sga', '9M26')}+{QH('dcb', '9M26')})/{QH('rev', '9M26')}"
            P[R("da")] = f"={R('rev')}*{QH('da', '9M26')}/{QH('rev', '9M26')}"
            P[R("oneoff")] = f"={QH('gain', '9M26')}+{QH('dcb', '9M26')}-{QH('restr', '9M26')}-{I('q4_restr')}"
            P[R("capex")] = f"={QH('capex', '9M26')}+({R('rev')}-{QH('rev', '9M26')})*{I('capex_pct')}"
            P[R("acq")] = 0
            P[R("oth")] = f"={QH('oth', '9M26')}+{I('oth_net')}/4"
            P[R("taxx")] = f"={QH('tax', '9M26')}+({R('ebt')}-{QH('ebt', '9M26')})*{I('tax')}"
            P[R("eqm")] = f"={QH('eqm', '9M26')}"
            P[R("shs")] = f"=0.75*{QH('sh', '9M26')}+0.25*{I('sh_q4')}"
        else:
            P[R("c0")] = f"=${C1}{rows['c0']}+{I('c0_dr')}*Seg!{c}{sr['t']}"
            P[R("sga_r")] = f"=${C1}{rows['sga_r']}+{I('opx_dr')}*Seg!{c}{sr['t']}"
            P[R("da")] = f"={R('rev')}*{I('da_pct')}"
            P[R("oneoff")] = f"=-{I('restr27')}" if y == "FY2027" else 0
            P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
            P[R("acq")] = f"={I('acq27')}" if y == "FY2027" else f"={I('acq_run')}"
            P[R("oth")] = f"={I('oth_net')}"
            P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
            P[R("eqm")] = 0
            P[R("shs")] = f"={I('sh27')}" if y == "FY2027" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("cogs_x")] = f"={R('c0')}*(Seg!{c}{sr['r0']}*(1-{I('cs')}*N(Seg!{c}{sr['a']}))+N(Seg!{c}{sr['incr']}))"
        P[R("inf")] = f"=N(Seg!{c}{sr['inf']})"
        P[R("cogs")] = f"={R('cogs_x')}+{R('inf')}"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("sga")] = f"={R('rev')}*{R('sga_r')}"
        P[R("ebit")] = f"={R('gp')}-{R('sga')}-{R('da')}+{R('oneoff')}"
        P[R("adj")] = f"={R('ebit')}-{R('oneoff')}"
        P[R("nopat")] = f"={R('ebit')}*(1-{I('tax')})"
        P[R("dwc")] = f"={I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}-{R('acq')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}+{R('eqm')}"; P[R("ni_own")] = f"={R('ni')}"
        P[R("eps")] = f"={R('ni_own')}/{R('shs')}"
        P[R("adj_eps")] = f"=({R('ni_own')}-{R('oneoff')}*(1-{I('tax')}))/{R('shs')}"
        P[R("gate")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{R('shs')}"
        P[R("kshift")] = f"=({R('adj')}-(" + "+".join(f"Seg!{c}{sr['seg_'+sg]}*{QH('sop_'+sg, '9M26')}/{QH('seg_'+sg, '9M26')}" for sg in ("hs", "fs", "pr", "cmt")) + f"))/{R('rev')}"
        for sg in ("hs", "fs", "pr", "cmt"):
            P[R(f"oi_{sg}")] = f"=Seg!{c}{sr['seg_'+sg]}*({QH('sop_'+sg, '9M26')}/{QH('seg_'+sg, '9M26')}+{R('kshift')})"
        P[R("un")] = f"={R('oneoff')}"
        P[R("chk_oi")] = f"={R('oi_hs')}+{R('oi_fs')}+{R('oi_pr')}+{R('oi_cmt')}+{R('un')}-{R('ebit')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（GAAP；US$M，EPS 為美元；情境 B）：FY2023A–FY2025A 實績、FY2026E（9M 實績＋Q4E）、FY2027E–FY2032E 預測；稅後淨利＝歸屬股東（含權益法損益）").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2023" else f"={c}{STR['營收']}/{QH('rev_py', 'FY2023')}-1"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"; P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('sga')}+{ref('da')}-{ref('oneoff')}"; P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"; P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"; P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni_own')}"; P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2023" else f"={c}{STR['稅後淨利']}/{QH('ni_py', 'FY2023')}-1"
P.cell(STR["淨利年增率"] + 1, 1, "營業費用＝SG&A＋D&A−一次性項目淨額（FY2023A–FY2025A 含重組費用 229／134／0 與 FY2025 處分利益 62；FY2026E 含 Project Leap 與 India DC 迴轉；FY2027E 含 Project Leap 剩餘）。FY2026E 的 GAAP EPS 為模型自 9M 實績與 Q4E 組合，不等於公司調整後 EPS。")
P.cell(23, 1, "分部營收與營業利益（情境 B；官方報告分部 Note 17；營業利益為 2026 新口徑，預測期）").font = BOLD
SEGP = {"Health Sciences": ("seg_hs", "rev"), "Financial Services": ("seg_fs", "rev"), "Products and Resources": ("seg_pr", "rev"), "Communications, Media and Technology": ("seg_cmt", "rev"), "營收合計（四分部）": (None, "rev4"),
        "Health Sciences 營業利益": ("oi_hs", "oi"), "Financial Services 營業利益": ("oi_fs", "oi"), "Products and Resources 營業利益": ("oi_pr", "oi"), "Communications, Media and Technology 營業利益": ("oi_cmt", "oi"),
        "營業利益合計（四分部；新口徑＝調整後營業利益）": (None, "oi4"), "未分攤（一次性項目）": ("un", "oi")}
SPR = {}
for i, (lab, (k, kind)) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw; P.cell(rw, 1, lab)
    for y, c in YC.items():
        if kind == "rev": P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
        elif kind == "oi":
            if y not in HIST: P[f"{c}{rw}"] = f"={c}{b[k]}"
        elif kind == "rev4": P[f"{c}{rw}"] = f"=SUM({c}{rw-4}:{c}{rw-1})"
        elif kind == "oi4" and y not in HIST: P[f"{c}{rw}"] = f"=SUM({c}{rw-4}:{c}{rw-1})"
CK = 24 + len(SEGP) + 2
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CHKL = ["檢查：分部營收合計 − 合併營收", "檢查：分部營業利益合計＋未分攤與一次性 − 合併營業利益（預測期）", "檢查：分部營收合計 − 公司揭露合併營收（歷史年度）", "檢查：營收 − 營業成本 − 營業費用 − 營業利益", "檢查：三情境分部營收合計 − 合併營收"]
for i, l in enumerate(CHKL): P.cell(CK + i, 1, l)
for y, c in YC.items():
    P[f"{c}{CK}"] = f"={c}{SPR['營收合計（四分部）']}-{c}{STR['營收']}"
    if y not in HIST: P[f"{c}{CK+1}"] = f"={c}{SPR['營業利益合計（四分部；新口徑＝調整後營業利益）']}+{c}{SPR['未分攤（一次性項目）']}-{c}{b['ebit']}"
    P[f"{c}{CK+2}"] = f"={c}{SPR['營收合計（四分部）']}-{QH('rev', y)}" if y in HIST else 0
    P[f"{c}{CK+3}"] = f"={c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['營業費用']}-{c}{STR['營業利益']}"
    P[f"{c}{CK+4}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
CHK_ROWS = (CK, CK + 4)
P.cell(CK + 5, 1, "註：FY2023A–FY2025A 的分部營業利益為舊口徑（10-K；不含公司成本與部分 D&A），與預測期新口徑不可比，不列入本表；舊口徑數字見 Q 頁。新口徑 FY2025 全年的分部拆分未揭露（缺 Q4 2025 重編；未找到）。")

# ---------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：FY2026E（僅 Q4 剩餘天數）～FY2032E；永續價值＝NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。現金流自資產負債表日（2026-09-30）起算，折現到股價基準日；三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄）。年度起訖日：曆年（FY(y)＝y-01-01～y-12-31）。FY2026E 欄＝全年流量（營業部分）乘「計入比例」（Q4 天數 ÷ 全年天數）；併購現金 9M 實績已在資產負債表日現金內，FY2026 Q4 併購假設為 0（DyFlex 約 210 預計 2027 Q1 交割，在 FY2027 併購列內）。"
DR = {}
KEYS = ["start", "end", "fcff", "frac", "t", "df", "pv"]
KLAB = ["年度起日", "年度迄日", "FCFF", "計入比例（資產負債表日之後）", "折現時點（年；自股價基準日到期中）", "折現因子", "現值"]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 11
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(KEYS)}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in FCY:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(KEYS, KLAB): Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in FCY:
        c = YC[y]; yy = int(y[2:])
        Dp[f"{c}{DR[s]['start']}"] = f"=DATE({yy},1,1)"; Dp[f"{c}{DR[s]['end']}"] = f"=DATE({yy},12,31)"
        for k in ("start", "end"): Dp[f"{c}{DR[s][k]}"].number_format = "yyyy-mm-dd"
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        st, en = f"{c}{DR[s]['start']}", f"{c}{DR[s]['end']}"
        Dp[f"{c}{DR[s]['frac']}"] = f"=MAX(0,MIN(1,({en}-MAX({st}-1,{I('bs_date')}))/({en}-{st}+1)))"
        Dp[f"{c}{DR[s]['t']}"] = f"=MAX(0,((MAX({st},{I('bs_date')}+1)+{en})/2-{I('px_date')})/365)"
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B$%d)^{c}{DR[s]['t']}"  # 補 WACC 列號
        Dp[f"{c}{DR[s]['pv']}"] = f"={c}{DR[s]['fcff']}*{c}{DR[s]['frac']}*{c}{DR[s]['df']}"
    Dp.cell(DR[s]["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；FY2032 年底）"); Dp[f"{CL}{DR[s]['pv']+1}"] = f"=({CL}{DR[s]['end']}-{I('px_date')})/365"
    Dp.cell(DR[s]["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊−資本支出−營運資金增加−併購）−FCFF（應為 0）")
    for y in FCY:
        c = YC[y]
        Dp[f"{c}{DR[s]['pv']+2}"] = f"={c}{DR[s]['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']}-PL!{c}{PR[s]['acq']})"
GATE = 4 + 3 * 11 + 1
GA, GZ = YC["FY2027"], YC["FY2031"]
Dp.cell(GATE, 1, "收支關卡：自由現金流扣股利（FY2027–FY2031 五年合計；US$M；欄 B／C／D＝情境 A／B／C）")
for col, s in zip("BCD", "ABC"):
    Dp[f"{col}{GATE}"] = f"=SUM(PL!{GA}{PR[s]['gate']}:{GZ}{PR[s]['gate']})"
Dp.cell(GATE + 1, 1, "檢查：收支關卡 B − 逐年加總（應為 0）")
Dp[f"B{GATE+1}"] = f"=C{GATE}-(" + "+".join(f"PL!{YC[y]}{PR['B']['gate']}" for y in ("FY2027", "FY2028", "FY2029", "FY2030", "FY2031")) + ")"

RCR_REV26, RCR_OM26 = 5, 6   # Recon 列號（h1=3、g26=4、rev26=5、om26=6；建置後斷言）
# ---------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "valr", "gate", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "nciv", "ltinv", "divq4", "finl", "netcash", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ttm_rev", "mult", "ev_c", "comp12",
         "sp8", "g3h", "g3_dcf", "g3_ev", "g3_rate", "g3_rev", "g3_om", "g3_flag", "g3_cons", "sp7", "gaph", "gap", "gap_t", "gap_m", "gap_sbc", "gap_lev", "gap_rr", "gap_sum", "ownh", "own_ev", "own_ps", "own_ratio", "rerate", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp10", "psh", "ps1", "ps2", "ps3", "ps4", "ps5", "ps6", "ps_med", "ps_n", "stale_rf", "ps_note",
         "sp9", "sbch", "sbc_pv", "sbc_tv", "sbc_ev", "sbc_vps", "sbc_dcf12", "sbc_cmp", "sbc_w", "sbc_note",
         "sp11", "alth", "alt_b", "alt_8q", "alt_now", "alt_one", "alt_up", "alt_dn", "alt_ug", "alt_oh", "alt_note"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 基本流通股數）加權；目標價為 12 個月後（股價基準日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "G6：主腿為 P/S，與歷史相對倍數（PS／PSG）同口徑；PS／PSG 相對值已含利潤率差，套到盈餘型倍數會重複計入。本版未列 EV／EBIT 對照列（同業 EV 與營業利益未取，不進目標價）。同業 6 家（少於 8 家，不做迴歸）。")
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
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate"]}>=0,"通過（FY2027–FY2031 自由現金流扣股利合計為正）","不通過（資金缺口，不得買進）")')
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
V.cell(VR["ndh"], 1, "淨現金（2026-09-30 資產負債表；US$M；營業租賃不計）").font = BOLD
vrow("cashx", "現金及約當現金＋短期投資", f"={I('cash')}")
vrow("ndebt", "債務本金", f"={I('debt')}")
vrow("nciv", "非控制權益（無；自股權價值扣除）", f"={I('nci')}")
vrow("ltinv", "＋ 長期投資（帳面 107）", f"={I('ltinv')}")
vrow("divq4", "－ Q4 股利已於 2026-11-25 支付（資產負債表日後、現價日前）", f"=-{I('div_q4')}")
vrow("finl", "－ 融資租賃負債（2025-12-31 餘額 22；Sens 高案 100）", f"=-{I('fin_lease')}")
vrow("netcash", "淨現金減非控制權益（負值＝淨債務；已扣 illumifin 收購款輸入）", f"=-{I('acq_ill')}+B{VR['cashx']}-B{VR['ndebt']}-B{VR['nciv']}+B{VR['ltinv']}+B{VR['divq4']}+B{VR['finl']}")
vrow("sh", "評價股數（M；流通＋(RSU＋PSU)×(1−預期沒收)；PSU 基準 0，只在 Sens）", f"={I('sh_basic')}+({I('rsu')}+{I('psu')})*(1-{I('rsu_fx')})")
vrow("dps", "期間股利（US$/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!{C1}{pvr}:{CL}{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=PL!{CL}{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!{CL}{pvr+1}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    # Comparable：目標日 TTM（窗口＝[股價基準日, 目標日]）：FY2026 占 w、FY2027 占 1−w
    w = f"MIN(1,(DCF!${C1}${DR[s]['end']}-{I('px_date')})/365)"
    V[f"{col}{VR['ttm_rev']}"] = f"={w}*PL!{C1}{PR[s]['rev']}+(1-{w})*PL!{C2}{PR[s]['rev']}"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['ps_med']}*{I('cm_adj')}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ttm_rev']}*{col}{VR['mult']}"   # P/S 的市值只含母公司股東，不扣非控制權益（規格第 5 節第 2 條；本公司為 0）
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['ev_c']}/{I('sh_basic')}"   # 同業與歷史 P/S 的市值用基本流通股數，每股也要除以基本流通股數（規格第 5 節第 1 條）
    V[f"{col}{VR['wb']}"] = f"={I('w_dcf')}*{col}{VR['dcf12']}+(1-{I('w_dcf')})*{col}{VR['comp12']}"
    V[f"{col}{VR['wc']}"] = f"={col}{VR['wb']}/$B${VR['px']}-1"
vrow("pvx", "明確期 FCFF 現值（US$M）"); vrow("tvpv", "永續價值現值（US$M）"); vrow("ev", "企業價值 EV（US$M）"); vrow("eq", "股權價值（EV＋淨現金減非控制權益；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標日 TTM 營收 ÷ 基本流通股數）").font = BOLD
vrow("ttm_rev", "目標日 TTM 營收（US$M；FY2026 與 FY2027 依目標日窗口加權）"); vrow("mult", "套用 P/S（同業中位 P/S × rel_mult〔cm_adj，PS 歷史相對倍數；PSG 因有效點不足只作參考〕）"); vrow("ev_c", "Comparable 股權價值（P/S × 目標日 TTM 營收；市值口徑，不扣非控制權益；US$M）"); vrow("comp12", "Comparable 情境目標價（P/S 主腿；US$；股權價值÷基本流通股數）")
V.cell(VR["gaph"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 US$；公式組成）").font = BOLD
vrow("gap", "落差：DCF 情境 B 目標價 − Comparable 情境 B 目標價", f"=D{VR['dcf12']}-D{VR['comp12']}")
vrow("gap_t", "其中時點：DCF 自評價日滾到 12 個月後（每股價值×ke−股利）", f"=D{VR['dcf12']}-D{VR['vps0']}")
vrow("gap_m", "其中倍數（餘項）：評價日標準 DCF 每股價值 − Comparable 目標價 − 股票薪酬項 − 槓桿項（DCF 隱含的 P/S 對同業 P/S × rel_mult）", f"=D{VR['vps0']}-D{VR['comp12']}-B{VR['gap_sbc']}-B{VR['gap_lev']}")
vrow("gap_sbc", "其中股票薪酬：加回版 DCF 情境 B 目標價 − 標準 DCF 情境 B 目標價（標準 DCF 的營業利益已扣股票薪酬，P/S 主腿的同業倍數不扣股票薪酬，故差在 DCF 這一側）", f"=D{VR['sbc_dcf12']}-D{VR['dcf12']}")
vrow("gap_lev", "其中槓桿：P/S 主腿是股權口徑，不加淨現金；DCF 由 EV 加淨現金減非控制權益，差＝淨現金÷評價股數×(1+ke)；本模型淨現金接近 0，故約 0（不是「兩法同加淨現金」）", f"=B{VR['netcash']}/B{VR['sh']}*(1+B{VR['ke']})")
vrow("gap_rr", "（倍數項之中，不另加）相對倍數由現行值回到歷史中位所隱含的重估：Comparable 情境 B 以現行相對倍數計與基準之差", f"=D{VR['comp12']}*(B{VR['own_ratio']}/{I('cm_adj')}-1)")
vrow("gap_sum", "檢查：時點＋倍數＋股票薪酬＋槓桿 − 落差（應為 0）", f"=B{VR['gap_t']}+B{VR['gap_m']}+B{VR['gap_sbc']}+B{VR['gap_lev']}-B{VR['gap']}")
V.cell(VR["ownh"], 1, "本公司現行倍數 ÷ 同業中位數與隱含重估（原則第 47 條；P/S 口徑）").font = BOLD
vrow("own_ev", "Cognizant 現行企業價值（現價 × 評價股數 ＋ 債務 ＋ 非控制權益 − 現金；US$M）", f"=B{VR['emkt']}+B{VR['dmkt']}+B{VR['nciv']}-B{VR['cashx']}")
vrow("own_ps", "Cognizant 現行 P/S（現價 × 基本流通股數 ÷ TTM 營收＝Q4 2025＋9M 2026；分母期間 2026-09-30）", f"={I('px')}*{I('sh_basic')}/({I('q4_25')}+{QH('rev', '9M26')})")
vrow("own_ratio", "現行 P/S ÷ 同業中位 P/S（現價日）", f"=B{VR['own_ps']}/B{VR['ps_med']}")
vrow("rerate", "隱含重估：若相對 P/S 回到歷史相對倍數（rel_mult 基準）的股價變動", f"={I('cm_adj')}/B{VR['own_ratio']}-1")
V.cell(VR["g3h"], 1, "合理性關卡（工作單 G3 第 3 條；發布前必查）").font = BOLD
vrow("g3_dcf", "DCF 目標價 ÷ 現價（小於 0.25 或大於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}")
vrow("g3_ev", "三情境企業價值最小值（US$M；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_rate", "估值評等為強力買進或強力放空（1＝觸發）", f'=IF(OR(B{VR["valr"]}="強力買進",B{VR["valr"]}="強力放空"),1,0)')
vrow("g3_rev", "FY2026E 營收（情境 B）對公司指引中點差距（FY2027 指引尚未提供；超過 10% 觸發）", f"=ABS(Recon!B{RCR_REV26}/AVERAGE(Recon!C{RCR_REV26}:D{RCR_REV26})-1)")
vrow("g3_om", "FY2026E 調整後營業利益率對指引（約 16.1%）差距（相對值，超過 10% 觸發）", f"=ABS(Recon!B{RCR_OM26}/AVERAGE(Recon!C{RCR_OM26}:D{RCR_OM26})-1)")
vrow("g3_flag", "合理性關卡是否觸發（1＝觸發）", f"=IF(OR(B{VR['g3_dcf']}<0.25,B{VR['g3_dcf']}>4,B{VR['g3_ev']}<0,B{VR['g3_rate']}=1,B{VR['g3_rev']}>0.1,B{VR['g3_om']}>0.1),1,0)")
vrow("g3_cons", "資訊列（不入觸發）：FY2027E 營收（情境 B）對賣方共識 22,980 的差距", f"=PL!{C2}{STR['營收']}/22980-1")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）"); vrow("wc", "各情境上檔空間")
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({wr('A')}*C{VR['wb']}+{wr('B')}*D{VR['wb']}+{wr('C')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["psh"], 1, "同業 P/S（G14：software_ai/data/relmult_hist/out/%s；價格日 %s；市值÷最新 TTM 營收，Derived）" % (PPF, PP["as_of"])).font = BOLD
_STALE = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in PPC["stale"]}
_NAMES = {"ACN": "Accenture（ACN）", "INFY": "Infosys（INFY）", "GIB": "CGI（GIB）", "EPAM": "EPAM（EPAM）", "GLOB": "Globant（GLOB）", "WIT": "Wipro（WIT）"}
_ACC = {"ACN": "US GAAP；9 月至 8 月會計年度", "INFY": "IFRS（ADR；3 月制）", "GIB": "IFRS（加拿大；9 月制；NYSE 掛牌）", "EPAM": "US GAAP；曆年", "GLOB": "IFRS（ADR）；曆年", "WIT": "IFRS（ADR；3 月制）"}
for i, tk in enumerate(PPC["peers"]):
    rw = VR[f"ps{i+1}"]
    _d = datetime.date.fromisoformat(_STALE.get(tk, PP["as_of"]))
    V.cell(rw, 1, _NAMES[tk]); V.cell(rw, 2, PPC["peers"][tk]).font = BLUE; V.cell(rw, 3, _d).number_format = "yyyy-mm-dd"; V.cell(rw, 4, "%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）；" % (PPF, PXF, PX.DATE) + _ACC[tk])
    V.cell(rw, 5, f'=IF(NETWORKDAYS(MIN(C{rw},{I("px_date")}),MAX(C{rw},{I("px_date")}))-1>2,"逾期","")')
assert len(PPC["peers"]) == 6
vrow("ps_med", "同業中位數 P/S（現價日同業 P/S；Sens 對照案可切換為資料庫最近一季中位）", f"=IF({I('ps_use_db')}=1,{I('ps_med_db')},MEDIAN(B{VR['ps1']}:B{VR['ps6']}))")
vrow("ps_n", "家數", f"=COUNT(B{VR['ps1']}:B{VR['ps6']})")
V.cell(VR["stale_rf"], 1, "rf 基準日與現價日相差（交易日；超過 2 個交易日標逾期）")
V[f"B{VR['stale_rf']}"] = f"=NETWORKDAYS(MIN({I('rf_date')},{I('px_date')}),MAX({I('rf_date')},{I('px_date')}))-1"
V[f"C{VR['stale_rf']}"] = f'=IF(B{VR["stale_rf"]}>2,"逾期","未逾期")'
V.cell(VR["ps_note"], 1, "G14：同業 P/S 取 %s 現價日（市值÷最新 TTM 營收；逾期家數 %d／%d）；資料庫最近一季中位（%.2f，%s，%d 家）列為 Sens 對照案。各同業會計準則與租賃處理不同（IFRS 與 US GAAP 的 P/S 不受租賃處理影響）。Cognizant 自身 P/S %.4f（%s）。rel_mult 取 PS 歷史相對倍數（方法 %s，Derived；PSG 有效點 %d < 12 只作參考）。" % (PP["as_of"], PPC["n_stale"], PPC["n_listed"], PPC["db_last_quarter"]["median"], PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"], PP["companies"]["cognizant"]["own_ps"], PPF, RM_METHOD, RM["psg_stats"]["n"]))
V.cell(VR["sbch"], 1, "股票薪酬加回 DCF 對照讀數（G5 第 3 條；只作對照，不進加權目標價；FCFF 與永續價值的營業利潤基礎各加回股票薪酬＝營收 × 股票薪酬占營收）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbch']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s_]["pv"]
    terms_ = "+".join(f"PL!{YC[y]}{PR[s_]['rev']}*DCF!{YC[y]}{DR[s_]['frac']}*DCF!{YC[y]}{DR[s_]['df']}" for y in FCY)
    V[f"{col}{VR['sbc_pv']}"] = f"={I('sbc_pct')}*({terms_})"
    V[f"{col}{VR['sbc_tv']}"] = f"={I('sbc_pct')}*PL!{CL}{PR[s_]['rev']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!{CL}{pvr+1}"
    V[f"{col}{VR['sbc_ev']}"] = f"={col}{VR['ev']}+{col}{VR['sbc_pv']}+{col}{VR['sbc_tv']}"
    V[f"{col}{VR['sbc_vps']}"] = f"=({col}{VR['sbc_ev']}+$B${VR['netcash']})/$B${VR['sh']}"
    V[f"{col}{VR['sbc_dcf12']}"] = f"={col}{VR['sbc_vps']}*(1+$B${VR['ke']})-$B${VR['dps']}"
vrow("sbc_pv", "加回股票薪酬：明確期現值（US$M）"); vrow("sbc_tv", "加回股票薪酬：永續價值現值（US$M）"); vrow("sbc_ev", "企業價值（股票薪酬加回；US$M）")
vrow("sbc_vps", "每股價值（股票薪酬加回；評價日；US$）")
vrow("sbc_dcf12", "DCF（股票薪酬加回）情境目標價（US$；12 個月後）", f"={wr('A')}*C{VR['sbc_dcf12']}+{wr('B')}*D{VR['sbc_dcf12']}+{wr('C')}*E{VR['sbc_dcf12']}")
vrow("sbc_cmp", "對照：DCF（股票薪酬加回；情境加權）相對標準 DCF 目標價的差距", f"=B{VR['sbc_dcf12']}/B{VR['dcf_tp']}-1")
vrow("sbc_w", "對照：若 DCF 改用加回讀數，加權目標價（US$）與上檔空間", f"={I('w_dcf')}*B{VR['sbc_dcf12']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['sbc_w']}/B{VR['px']}-1")
import statistics as _st
PS8 = _st.median([x["rel"] for x in RM["ps_series"][-8:]])   # 近 8 季中位：同業中位 P/S 由 2021 年的約 6 倍降到現在的 1.6 倍，早期的折價來自當時同業的高成長溢價
V.cell(VR["alth"], 1, "相對倍數改與不改的結果並列（不進目標價；評等由公式算；Comparable 對相對倍數為線性）").font = BOLD
for _c, _h in zip("BCDEF", ("相對倍數", "加權目標價（US$）", "上檔空間", "評等", "Comparable 目標價（US$）")): V[f"{_c}{VR['alth']}"] = _h
for _k, _lab, _x in (("alt_b", "本版：近 20 季中位（軟體線統一規則）", f"={I('cm_adj')}"), ("alt_8q", "改用近 8 季中位（同業溢價已消退後的期間）", PS8), ("alt_now", "維持現行相對倍數", f"=B{VR['own_ratio']}"), ("alt_one", "與同業同倍數（1.00）", 1)):
    _r = VR[_k]; V.cell(_r, 1, _lab); V[f"B{_r}"] = _x
    V[f"F{_r}"] = f"=B{VR['comp_tp']}*B{_r}/{I('cm_adj')}"; V[f"C{_r}"] = f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*F{_r}"
    V[f"D{_r}"] = f"=C{_r}/B{VR['px']}-1"; V[f"E{_r}"] = "=" + tier(f"D{_r}")
for _k, _lab, _u in (("alt_up", "升為買進所需的相對倍數（加權上檔 +25%）", 0.25), ("alt_dn", "降為放空所需的相對倍數（加權上檔 −25%）", -0.25)):
    _r = VR[_k]; V.cell(_r, 1, _lab); V[f"B{_r}"] = f"=((1+{_u})*B{VR['px']}-{I('w_dcf')}*B{VR['dcf_tp']})/(1-{I('w_dcf')})/B{VR['comp_tp']}*{I('cm_adj')}"
vrow("alt_ug", "Comparable 未乘相對倍數的目標價（US$）", f"=B{VR['comp_tp']}/{I('cm_adj')}")
vrow("alt_oh", "近 20 季同業中位 P/S：最早一季／最近一季（倍；資料庫）", RM["ps_series"][0]["peer_median"], RM["ps_series"][-1]["peer_median"])
V.cell(VR["alt_note"], 1, "為什麼不直接改用近 8 季：軟體線各檔用同一條規則（近 20 季中位），只改這一檔會變成挑結果。但 2021 至 2023 年同業中位含 EPAM、Globant 的高成長溢價，那段期間的折價未必適用現在，所以兩種結果並列。")
V.cell(VR["sbc_note"], 1, "標準 DCF 把股票薪酬當費用（營業利益已扣）、評價股數已含 RSU 淨沒收（PSU 基準為 0，只在 Sens）；加回讀數同時未計入加回後的稀釋，因此高估，只作與標準讀數對照；不進加權目標價、不改評等。")

for s in "ABC":
    for y in FCY:
        c = YC[y]
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{DR[s]['t']}"

# ---------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；主導變數的整本重算反解在 Recon 第 4 節。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（US$M）"), ("ev_imp", "現價隱含的企業價值（US$M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B）"),
           ("mult_imp", "現價隱含的 EV／營收倍數（情境 B；目標日 TTM 營收）"), ("mult_peer", "同業中位數 P/S（現價日；對照）")]
for i, (k, lab) in enumerate(rv_rows): RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in FCY)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!{CL}{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!{CL}{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!{CL}{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['ev_imp']}/Val!D{VR['ttm_rev']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['ps_med']}"

# ---------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異；說明欄的數字由公式組字。"
RCR = {}
fy26 = lambda k: f"PL!{C1}{b_[k]}"
rec_rows = [
 ("h1", "1. 合併層：FY2026E（情境 B；公司已提供 FY2026 指引）", None),
 ("g26", "營收年增率（美元；指引由營收區間換算）", (f"=PL!{C1}{STR['營收年增率']}", "=C%d/PL!%s%d-1" % (0, YC["FY2025"], STR["營收"]), "=D%d/PL!%s%d-1" % (0, YC["FY2025"], STR["營收"]), "=E%d/PL!%s%d-1" % (0, YC["FY2025"], STR["營收"]), "")),
 ("rev26", "營收（US$M）", (f"=PL!{C1}{STR['營收']}", 22050, 22140, 22110, "指引 22.05–22.14B（2026-10-29，Interested-party）；共識 22.11B（28 位；StockAnalysis／S&P Global，頁面更新 2026-11-24）")),
 ("om26", "調整後營業利益率（新口徑；＝GAAP 營業利益減一次性項目）", (f"=PL!{C1}{b_['adj']}/PL!{C1}{b_['rev']}", 0.161, 0.161, "未找到", "")),
 ("eps26", "調整後稀釋 EPS 估算（US$；扣除一次性項目稅後）", (f"=PL!{C1}{b_['adj_eps']}", 5.72, 5.79, 5.77, "")),
 ("restr26", "Project Leap 2026 年重組費用（US$M；9M 實績 135＋Q4E）", (f"={QH('restr', '9M26')}+{I('q4_restr')}", 140, 160, "未找到", "公司預計 2026 年 140–160（10-Q Note 4；法說）")),
 ("h2", "2. FY2027E（公司尚未提供指引：2027 年初發布；僅對照共識）", None),
 ("g27", "營收年增率（美元）", (f"=PL!{C2}{STR['營收年增率']}", "未提供", "未提供", "=E%d/E%d-1" % (0, 0), "")),
 ("rev27", "營收（US$M）", (f"=PL!{C2}{STR['營收']}", "未提供", "未提供", 22980, "共識 22.98B（StockAnalysis 摘要；分析師數與範圍為付費內容，未找到）")),
 ("eps27", "調整後稀釋 EPS 估算（US$）", (f"=PL!{C2}{b_['adj_eps']}", "未提供", "未提供", 6.27, "共識 6.27（調整後口徑；單一來源）")),
 ("om27", "GAAP 營業利益率", (f"=PL!{C2}{STR['營業利益率']}", "未提供", "未提供", "未找到", "")),
 ("h3", "3. 賣方目標價（Interested-party）", None),
 ("tp1", "賣方目標價平均（US$）", ("=Val!B%d" % VR["tp"], None, None, 69.42, "平均 69.42、中位 69、低 47、高 84（30 位；9 強力買進、3 買進、18 持有；2026-11-24；StockAnalysis／S&P Global）")),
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
Rc[f"C{RCR['g26']}"] = f"=C{RCR['rev26']}/PL!{YC['FY2025']}{STR['營收']}-1"; Rc[f"D{RCR['g26']}"] = f"=D{RCR['rev26']}/PL!{YC['FY2025']}{STR['營收']}-1"; Rc[f"E{RCR['g26']}"] = f"=E{RCR['rev26']}/PL!{YC['FY2025']}{STR['營收']}-1"
Rc[f"E{RCR['g27']}"] = f"=E{RCR['rev27']}/E{RCR['rev26']}-1"
Rc[f"F{RCR['g26']}"] = (f'="本模型 FY2026E 營收 "&TEXT(B{RCR["rev26"]}/1000,"0.00")&" 十億美元（年增 "&TEXT(B{RCR["g26"]},"0.0%")&"）＝9M 實績 "&TEXT({QH("rev","9M26")}/1000,"0.00")&" 十億＋Q4E "&TEXT(({I("q4_25")}*(1+{I("q4_g")}))/1000,"0.00")&" 十億（Q4 2025 營收 × (1＋"&TEXT({I("q4_g")},"0.0%")&")，公司 Q4 指引中點）；指引 22.05–22.14B。"')
Rc[f"F{RCR['om26']}"] = (f'="本模型 "&TEXT(B{RCR["om26"]},"0.00%")&"，指引約 16.1%；9M 2026 實績 15.96%（新口徑，分部合計 2,643）。落差＝"&TEXT((B{RCR["om26"]}-AVERAGE(C{RCR["om26"]}:D{RCR["om26"]}))*100,"+0.00;-0.00")&" 點：Q4E 的成本率持平於 9M 實績，公司指引隱含 Q4 毛利率續擴（CFO 口述）。"')
Rc[f"F{RCR['eps26']}"] = (f'="本模型估算 "&TEXT(B{RCR["eps26"]},"0.00")&"（GAAP 淨利扣除一次性項目稅後÷稀釋股數 "&TEXT(PL!{C1}{b_["shs"]},"0")&"M）；公司 non-GAAP 另排除其他項目（例如匯兌），口徑不同，不判定差異。"')
Rc[f"F{RCR['rev27']}"] = (f'="本模型 FY2027E 營收 "&TEXT(B{RCR["rev27"]}/1000,"0.00")&" 十億美元（年增 "&TEXT(B{RCR["g27"]},"0.0%")&"）：AI 前成長＝人力 "&TEXT({I("hg")},"0.0%")&"＋價格 "&TEXT({I("rg")},"0.0%")&"，AI 淨效果 "&TEXT(Seg!{C2}{SR["B"]["net"]}/1000,"0.00")&" 十億美元；共識 22.98B（年增 "&TEXT(E{RCR["g27"]},"0.0%")&"）為賣方預估，不作基準。"')
assert RCR["rev26"] == RCR_REV26 and RCR["om26"] == RCR_OM26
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
Rc.cell(r + 1, 1, "同業 P/S 取自 %s（市值÷最新 TTM 營收；逾期 %d 家）；6 家同業；" % (PPF, PPC["n_stale"]) + "IFRS 與 US GAAP 並存；未取得同業 NTM 口徑倍數（原則第 10 節第 7 條），以 TTM 倍數乘目標日 TTM 營收；本版未列 EV／EBIT 對照列。")
Rc.cell(r + 2, 1, "2026-10-29 的 10-Q（2026 Q3）之後沒有新季報。FY2026 Q4 與全年實績預計 2027-02 上旬公布；本版以 2026 Q3（截至 2026-09-30）為最新一季。FY2027 公司指引預計 2027 年初提供（屆時重判）。")
Rc.cell(r + 3, 1, "未找到：利用率、計費工時與時薪、AI 專屬營收與訂單、新口徑 FY2025 全年分部營業利益、公司債有效利率、2026-09-30 融資租賃餘額（10-Q 未單列）、FY2027–FY2028 共識範圍與分析師數、2026-09-30 的未歸屬 RSU／PSU 數；詳見 research_cognizant.md 第 9 節。")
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
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列一次只動一個情境的值（區間以相鄰情境為界）；情境權重不列。"
Se["A2"] = "token 價格高案（cps 高）只動成本一邊，標「上界」；另列價格與自動化量聯動、模型路由（改用便宜模型）的組合案（原則第 44 條）。群組 IF_HoldEcon 不適用。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"cognizant-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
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
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）不列；he_*（Tokenomics 持有成本）不適用：Cognizant 不持有算力。PSG 讀數（%.2f）只作參考案列出（有效點 %d < 12，不進基準）。" % (RM["psg_reading_ref_only"], RM["psg_stats"]["n"]))
SE_END = hdr_r + len(SE_ROWS)

# ---------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"; So.cell(2, 1, "項目"); So.cell(2, 2, "內容")
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_PriceFresh／Cached／Out_Terra／Sol／Astra、IF_TaskSucc_Terra／Sol／Astra（data/tokenomics_snapshot_v22.6.json；import_tokenomics.py --check 通過）"),
            ("研究包", RES), ("公司申報", "10-K FY2025（SEC 0001058290-26-000008，2026-02-12）；10-K FY2024；10-Q Q1 2026、Q3 2026（SEC 0001058290-26-000041，2026-10-29）；8-K 2026-07-29 與 2026-10-29 新聞稿；經 WebFetch 摘要轉錄並以恆等式核對"),
            ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/%s（價格日 %s；來源 relmult_hist/peer_ps.d/%s/cognizant.csv）；同業 ACN、INFY、GIB、EPAM、GLOB、WIT" % (PPF, PP["as_of"], PX.DATE)), ("歷史相對倍數", "software_ai/data/relmult_hist/out/cognizant.json（產生日 %s；方法 %s；PS %d 點、PSG %d 點）" % (RMF["generated"], RM_METHOD, RM["valid_points"]["ps"], RM["valid_points"]["psg"])),
            ("市場資料", "software_ai/data/px/%s（CTSH 收盤 %s）；software_ai/data/market_params_%s.json（美 10 年期 rf %s）；Beta：StockAnalysis CTSH 統計頁（2026-11-27 版）與 Yahoo 5 年月 β（2026-11-29 主串提供）" % (PXF, PXS, PX.DATE, RFD.isoformat())),
            ("本版事前驗證", "未做（工作單 G11：本批未做先驗）")]
for i, (a, b2) in enumerate(src_rows, 3): So.cell(i, 1, a); So.cell(i, 2, b2)

# ---------------- README 頁
Rm = SH["README"]
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
Rm["A1"] = (f'="Cognizant 個股模型 v{VER}｜市場輸入截止 {PXS}、財報資料截止 2026-11-29（最新一季 2026 Q3，截至 "&TEXT({I("bs_date")},"yyyy-mm-dd")&"；最新完整年度 FY2025）｜成品日 {VDATE}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
sb = SR["B"]
Rm["A3"] = (f'="命題：AI 進入按人力計價的 IT 服務後，每單位營收＝AI 新專案增量 − 定價侵蝕 − 推論成本。本模型以交付人力 × 利用率 × 可用工時 × 時薪推 AI 前營收，再依自動化比例、價格保留率與新專案占比推 AI 後營收。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!{CL}{sb["net"]}/1000,"0.0")&" 十億美元（新專案 "&TEXT(Seg!{CL}{sb["incr"]}/1000,"0.0")&" − 定價侵蝕 "&TEXT(Seg!{CL}{sb["eros"]}/1000,"0.0")&" − 推論成本 "&TEXT(Seg!{CL}{sb["inf"]}/1000,"0.00")&"），AI 後所需交付人力 "&TEXT(Seg!{CL}{sb["hc_ai"]},"0")&" 千人（AI 前 "&TEXT(Seg!{CL}{sb["hc0"]},"0")&" 千人）。"')
Rm["A4"] = "命題的可證偽指標：每員工營收年增是否明顯高於歷史（約 2%–3%）、員工數下降而營收持平、TTM bookings 與 book-to-bill（約 1.3）是否跌破 1.0、定價與固定價格合約比重的變化；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在自動化、價格保留與新專案三項落在情境 A 到 C 區間的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("gap")},"+0.00;-0.00")&" 美元，其中時點 "&TEXT({VB("gap_t")},"+0.00;-0.00")&"、倍數 "&TEXT({VB("gap_m")},"+0.00;-0.00")&"、股票薪酬 "&TEXT({VB("gap_sbc")},"+0.00;-0.00")&"（加回版 DCF − 標準 DCF）、槓桿 "&TEXT({VB("gap_lev")},"+0.00;-0.00")&"（P/S 為股權口徑、不加淨現金；DCF 淨現金近 0）。"&"倍數項中約 "&TEXT({VB("gap_rr")},"0.0")&" 美元是相對倍數由現行 "&TEXT({VB("own_ratio")},"0.000")&" 回到歷史中位 "&TEXT({I("cm_adj")},"0.000")&" 所隱含的 "&TEXT({VB("rerate")},"+0%;-0%")&" 重估；用現行相對值時 Comparable 約 "&TEXT({VB("comp_tp")}*{VB("own_ratio")}/{I("cm_adj")},"0.0")&" 美元。"')
Rm["A7"] = (f'="二、情境 B FY2026E 營收 "&TEXT(PL!{C1}{STR["營收"]}/1000,"0.00")&" 十億美元（年增 "&TEXT(PL!{C1}{STR["營收年增率"]},"0.0%")&"，9M 實績＋Q4E），FY2027E "&TEXT(PL!{C2}{STR["營收"]}/1000,"0.00")&" 十億美元（年增 "&TEXT(PL!{C2}{STR["營收年增率"]},"0.0%")&"）；FY2026E 調整後營業利益率 "&TEXT(Recon!B{RCR["om26"]},"0.0%")&"（指引約 16.1%，Recon），FY2027E GAAP 營業利益率 "&TEXT(PL!{C2}{STR["營業利益率"]},"0.0%")&"（含 Project Leap 剩餘費用）。"')
Rm["A8"] = (f'="三、每任務推論成本（Tokenomics Sol 層級）"&TEXT({I("cps")},"0.00")&" 美元，FY2032 推論成本僅占營收 "&TEXT(Seg!{CL}{sb["inf"]}/Seg!{CL}{sb["rev"]},"0.00%")&"；AI 對 Cognizant 的影響主要在定價侵蝕與新專案，不在推論成本。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；現行 P/S "&TEXT({VB("own_ps")},"0.00")&" 倍，為同業中位數 "&TEXT({VB("ps_med")},"0.00")&" 倍的 "&TEXT({VB("own_ratio")},"0.00")&" 倍（歷史相對倍數基準 "&TEXT({I("cm_adj")},"0.00")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 美元；分化主要來自自動化比例、價格保留率與新專案占比（FY2032 AI 淨效果 A／B／C 為 "&TEXT(Seg!{CL}{SR["A"]["net"]}/1000,"0.0")&"／"&TEXT(Seg!{CL}{SR["B"]["net"]}/1000,"0.0")&"／"&TEXT(Seg!{CL}{SR["C"]["net"]}/1000,"0.0")&" 十億美元）。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Cognizant："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方報告分部四個產業別（HS、FS、P&R、CMT）；分部營收合計與合併營收差 0。分部營業利益 2026 Q1 起改新口徑（含原未分攤公司成本與攤銷），模型預測期採新口徑（合計＝調整後營業利益）；FY2023–FY2025 舊口徑不可比，僅列於 Q 頁。"
Rm["A16"] = "命題模組為原型 L；公司不揭露利用率、計費工時、時薪、價量拆分與 AI 營收，時薪由 FY2026E 營收與員工數、利用率（Assumed）反推（Derived），自動化比例、價格保留率、新專案占比為 Assumed，情境分化依據見 In 頁。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照任務 5（類比）；公司未揭露 token 量與代理任務量，不以聊天基數乘倍數；token 價格路徑待 AI供應鏈 登錄。Comparable 主腿為 P/S 口徑：同業中位 P/S（現價日 "+PXS+"，"+PPF+"，逾期 "+str(PPC["n_stale"])+" 家）× rel_mult（PS 歷史相對倍數，Derived；PSG 有效點 10 < 12 只作參考）× 目標時點 TTM 營收 ÷ 基本流通股數；PS 與 PSG 兩讀數的差異只在參考層，不進基準。"
Rm["A18"] = "未做事項：股票薪酬加回 DCF 只作對照（Val 與 Recon 並列，不進加權目標價）；事前驗證（本批工作單 G11 未做）；三層基準協調（Coord、C0、兩讀數）不適用：非 Siliconomics 覆蓋；Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照不適用：Cognizant 不自建算力；EV／EBIT 對照列未做（同業 EV 與營業利益未取）；待 unit_economics 完成後改讀（本版未改）。illumifin 收購（2026-12-02 完成）金額未揭露，視為價值中性，敏感度列 500 百萬美元；DyFlex（約 210，預計 2027 Q1 交割）、India 上市評估與 2026-12-08 開庭的訴訟（未列應計）未入模型。"
Rm["A19"] = (f'="合理性關卡（工作單 G3 第 3 條）："&IF({VB("g3_flag")}=1,"觸發，須診斷：","未觸發；")&"DCF 目標價÷現價 "&TEXT({VB("g3_dcf")},"0.00")&"、EV 最小值 "&TEXT({VB("g3_ev")}/1000,"0.0")&" 十億美元、FY2026E 營收對指引中點差 "&TEXT({VB("g3_rev")},"0.0%")&"、調整後營業利益率相對差 "&TEXT({VB("g3_om")},"0.0%")&"、評等 "&{VB("valr")}&"（FY2027 指引尚未提供，FY2027E 營收對共識差 "&TEXT({VB("g3_cons")},"+0.0%;-0.0%")&"，僅供參考）。診斷結論：本模型評等由 DCF 與同業 P/S 的落差決定，不是由 AI 淨效果決定——AI 淨效果在三情境間分化，但相對 DCF 與 Comparable 的落差較小；落差的來源見 Val 的落差分解與現行 P/S÷同業中位數，屬經濟判斷而非建模錯誤；恆等式核對皆為 0。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤（單一來源）；無風險利率 "&TEXT({I("rf_date")},"yyyy-mm-dd")&"（與現價日相差 "&TEXT({VB("stale_rf")},"0")&" 個交易日，"&{VB("stale_rf","C")}&"）；同業 P/S 價格日 {PP["as_of"]}（逾期 {PPC["n_stale"]} 家，見 Val 頁）；無風險利率取 {RFC["source"].split("（")[0]}（全批統一，G14）。2026-10-29 的 10-Q（2026 Q3）之後沒有新季報。"&"β 兩來源：StockAnalysis 0.83、Yahoo 5 年月 0.85（基準取平均 "&TEXT({I("beta_raw")},"0.00")&"，區間 0.70–1.00 為 Assumed；Sens 有 β 案）。"&"PSU 1.6M（最高績效）不進基準股數，只在 Sens。淨現金另納入長期投資 "&TEXT({VB("ltinv")},"0")&"、Q4 股利（每股 0.33，2026-11-25 已付）"&TEXT({VB("divq4")},"0.0")&" 百萬美元，淨現金 "&TEXT({VB("netcash")},"0.0")&" 百萬美元；"&"融資租賃負債取 FY2025 10-K 的 2025-12-31 餘額 22 百萬美元（約 0.05 美元／股；10-Q 未單列 9-30 餘額；Sens 高案 100 百萬美元）。"')
Rm["A22"] = "主要失效條件（可觀察）：2027 年初 FY2027 指引、2027-02 FY2026 Q4 實績；TTM bookings 與 book-to-bill 跌破 1.0；HS／P&R 持續負成長；每員工營收年增明顯高於 3% 且員工數下降（AI 替代人力的證據）。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("AI 取代交付工時（定價侵蝕）", "是", "a32 與 r 三情境", "每員工營收、員工數、毛利率"), ("新專案不足以填補", "是", "n32 三情境", "新訂單、HS／P&R 成長"), ("推論成本", "是", "Tokenomics 任務 5 成本，Sens 上界", "毛利率"),
         ("併購依賴", "部分", "acq27、acq_run 進 FCFF；人力成長含併入；illumifin 金額未揭露、視為價值中性；DyFlex 未入模型", "併購現金、商譽、債務"), ("匯率、印度成本與地緣", "否", "美元口徑，未建模匯率與盧比", "當地幣成長 vs 美元成長、營業利益率")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "hc_y26、util、hrs、hg、rg、q4_g、a27、a32_A/B/C、r_A/B/C、n27、n32_A/B/C、tlen、cps、px_dec、d_fs、d_pr、d_cmt", "AI 前營收、定價侵蝕、新專案增量、推論成本、AI 後人力、四分部營收", "人力 × 利用率 × 工時 × 時薪 → R0；自動化與價格保留 → 侵蝕；任務 × 成本 → 推論"),
      ("PL", "cs、c0_dr、opx_dr、da_pct、capex_pct、wc_k、acq27、acq_run、restr27、q4_restr、tax、oth_net", "毛利、營業利益、分部營業利益、FCFF、淨利、EPS", "營收 − 成本 − 費用 → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、股數與淨現金", "WACC、DCF、P/S 主腿 Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × rel_mult × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.3（2026-12-24，軟體線 43 檔目標價與論述檢查）：Q4 2026 營收年增由 4.6% 改為公司指引中點 3.8%；營業成本率由持平改為每年升 0.1 點，使利益率升幅回到歷史；Comparable 每股改除以基本流通股數；加入 illumifin 收購款輸入（金額未揭露，基準 0，敏感度 500 百萬美元）；相對倍數維持近 20 季中位，並列近 8 季中位與現行值的結果（Val 頁最後一節）。v0.2.1（2026-12-24，Gemini 稽核第 26 批）：融資租賃負債由 0 改為 22 百萬美元（FY2025 10-K 附註 6）；推論價格上界改讀 Tokenomics v22.6；9 列情境輸入補區間；營運預測不變。v0.2（2026-12-03）G14：市場輸入改讀共用資料檔（現價與 rf 讀 px.py、同業現價 P/S、歷史相對倍數方法 v2；日期見 In 頁；不再留資料副本）；終值折現量測為最後預測年度年底，未改；截至 2026-12-02 無新季度實績，財報未滾入；v0.1（2026-11-29）首版：第二批個股模型（工作單 G11），樣板 software_ai/accenture（v0.2.3）；曆年制、FY2026E＝9M 實績＋Q4E；分部營業利益採 2026 新口徑；Comparable 主腿 P/S（G6–G8）；同業 6 家；未做事前驗證。"


# ---------------- Excel 相容：公式內字串常值超過 255 字元者拆段（工作單 G11 第 8 條）；具名範圍只留 PL_hdr
def split_literals(f, lim=240):
    if not (isinstance(f, str) and f.startswith("=")): return f
    out, i, n = [], 0, len(f)
    while i < n:
        ch = f[i]
        if ch != '"':
            out.append(ch); i += 1; continue
        j = i + 1; buf = []
        while j < n:
            if f[j] == '"':
                if j + 1 < n and f[j + 1] == '"': buf.append('""'); j += 2; continue
                break
            buf.append(f[j]); j += 1
        parts, cur, curlen = [], [], 0
        for tok in buf:
            if curlen + len(tok) > lim: parts.append("".join(cur)); cur, curlen = [], 0
            cur.append(tok); curlen += len(tok)
        parts.append("".join(cur))
        out.append("&".join('"' + p + '"' for p in parts)); i = j + 1
    return "".join(out)


for ws_ in wb.worksheets:
    for row in ws_.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                nv = split_literals(c.value)
                if nv != c.value: c.value = nv
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJKL": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$L$5")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GATE": GATE, "RC_REV": RC_REV, "RC_END": RC_END, "RC_SBC": RC_SBC, "RC_END2": RC_END2, "CPS": CPS}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
