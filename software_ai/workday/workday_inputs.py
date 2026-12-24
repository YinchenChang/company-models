# Workday（WDAY）個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_workday.py 匯入。
# 金額 US$M；股數百萬股；每股 US$。會計年度截止 1 月 31 日（FY2027＝2026-02-01 至 2027-01-31）；評價日 2026-10-31（Q3 FY2027 季底）。
# 所有數字的逐列出處見 data/facts_workday.csv（facts_workday.py 產生）。
import datetime as dt
import importlib.util
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
D = dt.datetime
SEC = "#"
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.5.json"), encoding="utf-8"))
TKS = "data/tokenomics_snapshot_v22.5.json（Tokenomics v22.5 快照，commit 2750785；工作單 G2.1：無 token 揭露時以快照為 Analogy）"

# ───────── 市場輸入（工作單 G14）：一律讀資料檔，不寫死；換價時只換資料檔 ─────────
_SA = os.path.dirname(HERE)                                   # software_ai/
_sp = importlib.util.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_sp)
_sp.loader.exec_module(PX)
PXD = PX.DATE
PXC = PX.close("WDAY")
PXR = PX.rf("US")
PPF = f"peer_ps_{PXD}_workday.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["workday"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["workday"]["own_ps"]
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "workday.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]
RM_GEN, RM_METHOD = _RMJ["generated"], _RMJ["method_version"]
PXDATE = dt.datetime.fromisoformat(PXC["date"])
RFDATE = dt.datetime.fromisoformat(PXR["date"])
assert PXC["date"] == PPD, (PXC["date"], PPD)
PP_STALE = "、".join(PP["stale"]) if PP["stale"] else "無"
PP_N = PP["n_peers"]
PEER = PP["peers"]
GR = RM["growth_ratio"]


def _tk(name):
    d = TK.get("items", TK)
    v = d[name]
    return v["values"] if isinstance(v, dict) else v


def tkv(name, idx=None):
    v = _tk(name)
    if isinstance(v, list):
        return float(v[idx if idx is not None else 0])
    return float(v)


E = "https://www.sec.gov/Archives/edgar/data/"
K26 = E + "1327811/000132781126000014/wday-20260131.htm（10-K FY2026）"
Q3Q = E + "0001327811/000132781126000058/wday-20261031.htm（10-Q Q3 FY2027）"
Q3PR = E + "0001327811/000132781126000057/wday-10312026x991.htm（8-K 附件 99.1 Q3 FY2027 新聞稿，2026-11-24）"
Q2PR = E + "0001327811/000132781126000042/wday-07312026x991.htm（8-K 附件 99.1 Q2 FY2027 新聞稿）"
Q1PR = E + "0001327811/000132781126000024/wday-04302026x991.htm（8-K 附件 99.1 Q1 FY2027 新聞稿）"
Q4PR = E + "1327811/000132781126000010/wday-01312026x991.htm（8-K 附件 99.1 Q4／FY2026 新聞稿，2026-02-24）"
Q4PR25 = E + "1327811/000132781125000040/wday-1312025x991.htm（8-K 附件 99.1 Q4／FY2025 新聞稿，2025-02-25）"
SAS = "https://stockanalysis.com/stocks/wday/statistics/（頁面檢查日 2026-11-29；價格 2026-11-27 盤中）"
YHS = "https://finance.yahoo.com/quote/WDAY/key-statistics/（頁面無明確資料日；內含 2026-09-18 收盤價，為舊快取）"
VEND = "資料商整理值，非法定文件；口徑未核"
CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
RELJ = "software_ai/data/relmult_hist/out/workday.json"
PSJ = f"software_ai/data/relmult_hist/out/{PPF}"
PPS = lambda t: PSJ + f"：peers.{t}（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PXD}.csv）"
PSN = "分母＝最新 TTM 營收；租賃處理未核"
EXRNG = "區間豁免：每任務成本乘數，量級不確定性由 ctx_m（2／6／20，10 倍）與 tk_pscale（0.5／1／2，4 倍）涵蓋，單獨再加區間會重複計算"
MIXRNG = "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 為組合價的 0.10 倍（route 案，Sens 有）、全 Sol 為 1.96 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間"

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-10-31；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績為 2026-11-24 公布的 Q3 FY2027）", "日期", None, PXDATE, None, "Derived", f"software_ai/data/px/closes_{PXD}.csv 價格日；賣方共識與 β 為 2026-11-29 頁面值（只作對照或承重區間）", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/closes_{PXD}.csv（代號 WDAY）價格日", "全批統一現價日（工作單 G14）", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 10, 31), None, "Verified", Q3Q + " 資產負債表日", "Q4 FY2027 財報預計 2027-02 下旬", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PXD}.csv（代號 WDAY），經 software_ai/data/tools/px.py 讀取；{PXC['source']}", "對照：StockAnalysis 頁面 2026-11-27 盤中 181.93（Derived 對照，不進模型）", None),
    ("sh_basic", "流通股數（10-Q 封面：Class A 約 194 百萬＋Class B 約 44 百萬，2026-11-20）", "百萬股", None, 238.0, None, "Verified", Q3Q + " 封面：『approximately 194 million Class A and 44 million Class B』（2026-11-20）；StockAnalysis 238.00M（" + VEND + "）", "封面日期晚於評價日 20 天：11 月回購金額未揭露（未找到），若有回購則現金（取 10-31 值）未同步扣減，高估每股現金；Q3 回購 750／3.825 百萬股為量級參照（Q3 平均 196.05 美元）", None),
    ("rsu_dil", "未歸屬 RSU＋PSU（2026-10-31；10-Q 合計值，PSU 另列僅 9M 授予 0.073 百萬）", "百萬股", None, 20.075, None, "Verified", Q3Q + " 股票薪酬附註：RSU 與 PSU 流通 20,075 千股，加權授予日公允價值 167.33 美元；9M 授予 15,669 千 RSU、73 千 PSU；未認列成本 29 億美元（約 3 年）", "時間型 RSU 全數計入評價股數（DCF 標準規格第 3 節）；PSU 數量極小（9M 授予 73 千）未另扣；PVU（CEO 市場型）見 prsu", None),
    ("prsu", "CEO 市場型 RSU（0.5 百萬）：不進基準股數，只放 Sens 一案", "百萬股", None, 0.0, 0.5, "Assumed", Q3Q + " 股票薪酬附註：PVU 授予 0.5 百萬股，加權公允價值 107.22 美元，未認列成本 42 百萬（約 4 年）", "基準 0（工作單 G12 第 1 條：無達標機率證據不進基準股數）；高案＝全數計入 0.5", None),
    ("forfeit", "RSU 預期沒收率", "%", 0.0, 0.0, 0.15, "Assumed", "10-Q 附註：9M 沒收 5,425 千股（期初數未取得）；未計預期沒收", "基準 0 為保守；高案 15% 為敏感度。對照：9M 沒收 5.425 百萬股相當於期末流通的 27%，但含 2026-09 與 2026-02 兩次裁員的集中沒收，不外推", None),
    ("opt_n", "選擇權流通數（2026-10-31）", "百萬股", None, 0.0, None, "Verified", Q3Q + " 股票薪酬附註：未見選擇權流通數（未找到）；10-K FY2026 同（未找到）", "未找到視為 0；若實際有少量價內選擇權，每股價值略低估", None),
    ("opt_k", "選擇權加權平均履約價", "US$", None, 0.0, None, "Verified", "同上（未找到）", "整批加權履約價；無選擇權時為 0", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, "=MAX(0,opt_n*(1-opt_k/px))", 0.0, "Derived", "庫藏股法（opt_n、opt_k、現價）", "無選擇權資料", None),
    ("sh_wd", "對照：最近一期稀釋加權股數（Q3 FY2027，三個月；GAAP）", "百萬股", None, 245.958, None, "Verified", Q3Q + " 損益表：Weighted-average shares used to compute net income per share, diluted 245,958 千股（上年同季 268,629）", "與評價股數（流通股 238.0＋RSU＋PSU 20.075＝258.075）差 4.9%（超過 1%）；DCF 標準規格 3a 兩條股數規則並存，基準維持現行（流通股＋RSU 全額），待專案負責人裁示", None),
    ("sh_alt", "股數口徑切換（0＝流通股＋RSU＋PSU 全額＋選擇權；1＝最近一期稀釋加權股數；只用於敏感度）", "0／1", 0, 0, 1, "Assumed", "DCF 標準規格 3a：差距超過 1% 時放一個 Sens 案", "基準用現行規則；高案＝稀釋加權股數（較少，目標價較高）", None),
    ("cash_0", "現金、現金等價物與有價證券（2026-10-31）", "US$M", None, 5643.0, None, "Verified", Q3PR + " 資產負債表：現金 2,500＋有價證券 3,143＝5,643", "ConductorOne（2026-11 交割，約 8.5 億美元）為評價日後事件：基準視為價值中性（支付現金等值於取得之價值，不調整），Sens 有『現金支出不計價值』一案（acq_cash）", None),
    ("acq_cash", "ConductorOne 交割現金（約 850；評價日後；基準視為價值中性，Sens 一案不計其價值）", "US$M", None, 0.0, 850.0, "Assumed", Q3Q + " 附註：『completed the acquisition for approximately $850 million』（2026-11；收購價格分攤進行中）；被併購公司營收、利益與攤銷未揭露（未找到）", "基準 0＝以現金換等值資產（價值中性）；高案＝850 全數自淨現金扣除而不計入任何價值（下緣，非預期值）；收購攤銷與整合費用未計（未找到）", None),
    ("strat_inv", "非流通權益投資帳面值（2026-10-31；非營業資產）", "US$M", None, 230.0, None, "Verified", Q3Q + " 附註 3 公允價值表：『Non-marketable equity investments measured using the measurement alternative』（其他資產）2026-10-31 與 2026-01-31 皆 230；附註 8『Non-marketable equity and other investments』232（2026-01-31 為 233）", "DCF 標準規格第 3 節：非營業權益投資以帳面值計入（低案折價比照 Assumed 不另設）；P/S 主腿為股權口徑，不另加；取附註 3 的 230（量測選擇法部分），附註 8 的 232 含其他投資", None),
    ("debt_0", "債務本金（優先債券；2026-10-31）", "US$M", None, 5500.0, None, "Verified", Q3Q + " 債務附註：3.500% 2027 1,000；3.700% 2029 750；3.800% 2032 1,250；5.700% 2029 750；6.000% 2031 500；6.300% 2033 750；6.500% 2036 500；合計 5,500（帳面 5,462；一年內到期 999）；循環信貸 15 億美元（2031 到期）無提用", "營業租賃負債 739（127＋612）不計（工作單 G2.5）；2026-10 發行 25 億美元新債（費用約 28）已含", None),
    ("kd_pre", "稅前債務成本（債務組合加權票面）", "%", 0.035, 0.0478, 0.065, "Derived", Q3Q + " 債務附註：各檔票面依本金加權＝26,275÷5,500＝4.78%", "票面加權；2026-10 新發行 5.7–6.5%，高案取最長天期票面 6.5%；低案取 2027–2032 舊債票面 3.5%", None),
    ("sh_eps0", "Q4 FY2027 稀釋加權股數（EPS 用）", "百萬股", None, 243.5, None, "Derived", Q3PR + "：Q3 稀釋加權 245.958 與基本加權 240.490 之差 5.468（稀釋增量）；加 10-Q 封面股數 238.0＝243.5", "回購持續下 Q4 加權股數可能再低；影響每股盈餘對照，不進 DCF", None),
    ("bb_q4", "Q4 FY2027 回購金額", "US$M", 0, 750, 1500, "Assumed", Q3Q + "：Q3 回購 750（3.825 百萬股，均價 196.05）；授權餘額 33 億美元（2026-08 授權 40 億）", "沿用 Q3 節奏；公司 9M 回購 3,674 遠高於自由現金流 1,767（以發債與現金支應）", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], f"software_ai/data/market_params_{PXD}.json rf.US（經 px.py 讀取）：{PXR['source']}", "本版隨全批統一值；FRED 公布後應複核", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", f"market_params_{PXD}.json rf.US.date", "供逾期核對（Recon）", None),
    ("beta_sa", "原始 β：StockAnalysis（5 年）", "x", None, 1.01, None, "Analogy", SAS, "未載報酬頻率", None),
    ("beta_yh", "原始 β：Yahoo Finance（5 年月報酬）", "x", None, 1.08, None, "Analogy", YHS, "頁面無資料日，標未核", None),
    ("blume_a", "Blume 調整權重", "x", None, 0.67, None, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", 0.73, "=AVERAGE(blume_a*beta_sa+1-blume_a,blume_a*beta_yh+1-blume_a)", 1.33, "Derived", "兩來源 Blume 調整後平均；低／高＝基準 ∓ 0.3（Analogy）", "兩來源（StockAnalysis 1.01、Yahoo 1.08）只差 0.07，不足以代表 β 的不確定度；低／高區間比照 docs/plan/自算產業β_20261105.md 的『β ± 0.3』規則（區間寬度為類比）；Sens 有低／高兩案（工作單 G12 第 2 條）", None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("tax", "稅率（NOPAT 與損益）", "%", 0.19, 0.21, 0.25, "Analogy", "基準 21%：美國法定稅率，與本庫 ServiceNow、Salesforce 模型同口徑；低 19%：公司非 GAAP 固定稅率（Interested-party，" + Q3PR + "）；高 25%：v0.1 基準。" + Q3PR + "：GAAP 有效稅率 FY2026 31.3%（316÷1,009）、FY2025 17.6%、Q1 FY2027 37.5%、Q3 FY2027 28.2%（Derived）；Q2 FY2027 有 305 的稅務利益（內部法人重組之智慧財產移轉，遞延稅資產 374；10-Q 附註）使 9M 為利益 79，屬一次性", "v0.2 由 25% 改為 21%：GAAP 有效稅率高是因股票薪酬扣抵與法人重組的一次性項目，公司自用的長期稅率為 19%；25% 列為 Sens 高案；遞延稅資產 1,080 的使用節奏未建模", None),
    ("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格 v1.0 第 3 節：預設 3%（2–4%）", None, None),
    ("ronic_sp", "永續期 RONIC 相對 WACC 的差", "%", 0, 0, 0.05, "Assumed", "個股 DCF 標準規格：預設 RONIC＝WACC", None, None),
    ("mid", "期中慣例：年度現金流距期初", "年", None, 0.5, None, "Derived", "個股 DCF 標準規格", None, None),
    ("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "個股 DCF 標準規格：預設 25／50／25", None, None),
    ("tp_wB", "情境權重 B", "%", None, 0.5, None, "Assumed", "同上", None, None),
    ("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", None, None),
    ("w_dcf", "目標價中 DCF 的權重（其餘＝Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設 DCF 50%＋Comparable 50%", None, None),
    ("t_tgt", "折現期間：評價日 → 目標時點", "年", None, "=(tp_date-val_date)/365", None, "Derived", "(tp_date − val_date) ÷ 365", None, None),
    ("t_hold", "持有期間：股價基準日 → 目標時點", "年", None, "=(tp_date-px_date)/365", None, "Derived", "(tp_date − px_date) ÷ 365", None, None),
    ("wacc_adj", "WACC 調整（只用於敏感度；基準 0）", "%", -0.01, 0.0, 0.01, "Assumed", "個股 DCF 標準規格第 4 節：WACC ±1pt", None, None),
    ("tv_alt", "終值方法開關（0＝NOPAT 價值驅動式；1＝FCFF×(1+g) 替代法）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 4 節", "只用於敏感度", None),
    ("sbc_ab", "DCF 是否加回股票薪酬（0＝不加回；1＝加回）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 1 節：預設不加回", "只用於敏感度", None),
    ("psp_crm", "同業 P/S：Salesforce（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["CRM"], None, "Derived", PPS("CRM"), PSN, None),
    ("psp_now", "同業 P/S：ServiceNow（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["NOW"], None, "Derived", PPS("NOW"), PSN, None),
    ("psp_adbe", "同業 P/S：Adobe（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["ADBE"], None, "Derived", PPS("ADBE"), PSN, None),
    ("psp_intu", "同業 P/S：Intuit（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["INTU"], None, "Derived", PPS("INTU"), PSN, None),
    ("psp_sap", "同業 P/S：SAP（美元 ADR；IFRS）（價格日 " + PPD + "）", "x", None, PEER["SAP"], None, "Derived", PPS("SAP"), "IFRS，與美國 GAAP 的租賃與開發成本資本化處理不同，未調整；股數為 ADR 等值反推，營收以美元列示", None),
    ("psp_team", "同業 P/S：Atlassian（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["TEAM"], None, "Derived", PPS("TEAM"), PSN, None),
    ("psp_hubs", "同業 P/S：HubSpot（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["HUBS"], None, "Derived", PPS("HUBS"), PSN, None),
    ("ps_peer", "同業中位 P/S（" + str(PP_N) + " 家；價格日 " + PPD + "）", "x", None, "=MEDIAN(psp_crm,psp_now,psp_adbe,psp_intu,psp_sap,psp_team,psp_hubs)", None, "Derived", PSJ + f"：groups.all.peer_median_ps＝{PP['peer_median_ps']:.4f}（n_peers {PP_N}；n_stale {PP['n_stale']}）", f"Comparable 主腿；{PP_N} 家同業中位；逾期同業 {PP['n_stale']} 家（{PP_STALE}）；{PP_N} 家少於約 8 家，不做迴歸", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, dt.datetime.fromisoformat(PPD), None, "Verified", PSJ + f"（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + f"；僅 {PP['db_last_quarter']['n_peers']} 家同業有該季資料，Sens 對照案）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", PSJ + f"：groups.all.db_last_quarter.median（n_peers {PP['db_last_quarter']['n_peers']}）", "只供 Sens 對照案；不進主模型", None),
    ("wday_ps_now", "WDAY 現價日 P/S（市值÷近四季營收；" + PPD + "）", "x", None, PP_OWN, None, "Derived", PSJ + "：own_ps", "只供對照（Val 與 Recon 的現行相對值）；不進主模型", None),
    ("rel_ps_now", "WDAY 現行 P/S 相對值（現價日 WDAY ÷ 同業中位）", "x", None, "=wday_ps_now/ps_peer", None, "Derived", "wday_ps_now ÷ ps_peer", "只供對照；不進主模型", None),
    ("pg_crm", "同業未來 12 個月營收年增：Salesforce FY2028E（2028-01 止）", "%", None, 0.0910, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/crm/forecast/（頁面 2026-12-15）：50.56B", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "%", None, 0.1869, None, "Derived", "賣方共識：https://ca.finance.yahoo.com/quote/NOW/analysis（頁面 2026-12-06）：19.26B 對 16.23B，46 位", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_adbe", "同業未來 12 個月營收年增：Adobe FY2027E（2027-11 止）", "%", None, 0.0524, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/adbe/forecast/（頁面 2026-12-14）", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_intu", "同業未來 12 個月營收年增：Intuit FY2027E（2027-07 止；次年 7.97%）", "%", None, 0.0796, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/intu/forecast/（頁面 2026-12-13）", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_sap", "同業未來 12 個月營收年增：SAP 2027E（曆年；歐元）", "%", None, 0.1180, None, "Derived", "賣方共識：SAP 官網彙整共識 https://www.sap.com/investors/en/financial-documents-and-events/consensus.html（2026-11-10，20 位，中位）：45,226 ÷ 40,454 − 1", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_team", "同業未來 12 個月營收年增：Atlassian FY2027E 與 FY2028E 平均（6 月底年度）", "%", None, 0.1440, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/team/forecast/（頁面 2026-11-19）：14.00% 與 14.80%", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_hubs", "同業未來 12 個月營收年增：HubSpot 2027E（曆年）", "%", None, 0.1098, None, "Derived", "賣方共識：https://finance.yahoo.com/quote/HUBS/analysis（頁面 2026-12-20）：4.09B 對 3.69B，32 位", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("pg_med", "同業中位：未來 12 個月營收年增（七家）", "%", None, "=MEDIAN(pg_crm,pg_now,pg_adbe,pg_intu,pg_sap,pg_team,pg_hubs)", None, "Derived", "pg_* 七列中位", "成長比的分母", None),
    ("g_own", "WDAY 未來 12 個月營收年增（本模型情境 B：FY2027、FY2028 依日數加權）", "%", None, "=((DATE(2027,1,31)-(tp_date-365))*PL!F{GB}+(tp_date-DATE(2027,1,31))*PL!G{GB})/365", None, "Derived", "PL 頁情境 B 營收年增 × 目標時點前 12 個月落在兩個年度的日數", "與 DCF 用同一條營收路徑", None),
    ("rm_psgh", "相對 PSG 歷史中位（未乘成長比）", "x", None, RM["psg_stats"]["median"], None, "Derived", RELJ + "：psg_stats.median", f"近 {RM['psg_stats']['n']} 季", None),
    ("rm_psgn", "PSG 讀數（PSG 歷史中位 × 未來 12 個月成長比）", "x", None, "=rm_psgh*g_own/pg_med", None, "Derived", "rm_psgh × g_own ÷ pg_med", "成長比兩邊都用未來 12 個月（v0.2；原為過去四季）", None),
    ("rm_min", "歷史相對 P/S：近 20 季最低（係數下限）", "x", None, RM["ps_stats"]["min"], None, "Derived", RELJ + "：ps_stats.min", "係數不得低於 WDAY 自己曾出現過的相對倍數", None),
    ("rm_max", "歷史相對 P/S：近 20 季最高（係數上限）", "x", None, RM["ps_stats"]["max"], None, "Derived", RELJ + "：ps_stats.max", "係數不得高於 WDAY 自己曾出現過的相對倍數", None),
    ("rel_mult", "相對倍數係數（WDAY 對同業中位：P/S 歷史讀數與未來 12 個月 PSG 讀數的幾何平均，夾在自身歷史最低～最高）", "x", RM["ps_stats"]["min"], "=MAX(rm_min,MIN(rm_max,SQRT(rm_ps*rm_psgn)))", RM["ps_stats"]["max"], "Derived",
     RELJ + f"（方法 {RM_METHOD}，生成日 {RM_GEN}）：SQRT(ps_only × PSG 中位 × 未來 12 個月成長比)；低／高＝ps_stats 最低／最高；同業 {len(RM['peers'])} 家",
     f"過去四季成長比版 geo_base {RM['geo_base']:.3f}（成長比 {GR['value']:.3f}，{GR['quarter']}）列為 Sens 案；Workday 歷史上對同業中位折價，現行相對值（rel_ps_now）高於歷史最高 {RM['ps_stats']['max']:.2f}，見 Val 與 Recon", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RM["sens"]["ps_only"], None, "Derived", RELJ + "：sens.ps_only", "與 rm_psgn 取幾何平均成為 rel_mult", None),
    ("rm_psg", "relmult_hist：psg_only 讀數（PSG 相對值歷史中位數 × 現行成長比）", "x", None, RM["sens"]["psg_only"], None, "Derived", RELJ + "：sens.psg_only", "只供 Sens 案例；不進主模型", None),
    (SEC, "C. 命題驅動：核心訂閱（按客戶員工數計價）年增與 AI 代理使客戶員工數減少的侵蝕；AI 按任務／用量計價（Flex Credits 與代理用量，增量）；S 原型：員工數計價＋用量混合"),
    ("q4_yoy", "Q4 FY2027 訂閱營收年增（相對 Q4 FY2026 的 2,360）", "%", 0.1017, 0.11, 0.123, "Assumed", "低＝公司指引 2,600（年增 10.17%＝2,600÷2,360−1；Interested-party，只放低案）；基準 11.0%＝指引再加近三季平均超標幅度約 0.75%（Q1 2,354 對 2,335、Q2 2,471 對 2,455、Q3 2,532 對 2,515，Derived）；高＝12 個月訂閱 backlog 年增 12.3%（Q3，Interested-party）", "公司指引年增 10%（約 2,600）；Q3 實績年增 12.8%（2,532÷2,244−1，Derived）；Q4 對比基期含 Paradox 與 Sana（FY2026 取得）", None),
    ("g_up_28", "FY2028 核心訂閱營收年增（不含員工數侵蝕與按任務計價）", "%", 0.08, 0.11, 0.13, "Assumed", "趨勢：訂閱營收年增 Q1 14.3%、Q2 13.9%、Q3 12.8%、Q4 指引 10%（Derived／Interested-party）；12 個月訂閱 backlog 年增 15.5%→14.2%→12.3%（Q1–Q3，Interested-party）；總 backlog 年增 10.9%→8.0%→6.1%", "承重 Assumed 之一；線性收斂到 FY2033 值；backlog 年增逐季下滑，高案取 13%（未再減速）", None),
    ("g_up_33", "FY2033 核心訂閱營收年增", "%", 0.04, 0.06, 0.09, "Assumed", "收斂假設；類比（Analogy）：同業 TTM 營收年增中位 13.9%（relmult_hist growth_ratio，" + GR["quarter"] + "）為上界參照；無直接證據", "承重 Assumed 之一", None),
    ("seat_sh", "核心訂閱營收中按客戶員工數計價的占比", "%", 0.60, 0.80, 0.95, "Assumed", K26 + "：『our subscription-based model is largely based on the size of our customers\\' employee headcount』；訂閱營收由『number of workers at each customer』驅動；占比未揭露（未找到）", "承重 Assumed 之一；Financials（Adaptive、Expenses 等）、Spend 與 AI 方案不全按員工數計價，故不取 100%", None),
    ("repl_A", "情境 A：每年因 AI 代理而減少的客戶員工數占比（淨）", "%", None, 0.005, None, "Assumed", "情境設定：減少慢", "員工數減少率 × 員工數計價占比 ＝ 核心訂閱營收年侵蝕", None),
    ("repl_B", "情境 B：每年因 AI 代理而減少的客戶員工數占比（淨）", "%", None, 0.015, None, "Assumed", "情境設定：基準；證據只有間接：總營收留存約 97%（Verified，10-K）；客戶員工數與 under-contract 人數未揭露（未找到）；10-K 風險因子只泛稱客戶『reductions in force』，未連結 AI（Verified）", "公司自身 2026-02 與 2026-09 兩次約 2% 裁員為同業行為旁證，非客戶數據", None),
    ("repl_C", "情境 C：每年因 AI 代理而減少的客戶員工數占比（淨）", "%", None, 0.03, None, "Assumed", "情境設定：減少快", None, None),
    ("ai_rev_27", "FY2027 AI 用量計價營收（Flex Credits 與代理用量，超出訂閱額度部分）", "US$M", 40.0, 120.0, 300.0, "Assumed",
     "10-K FY2026：Flex Credits 為『a new subscription-based flexible pricing model for certain AI solutions and platform capabilities』（Verified，無金額）；Q3 FY2027 AI 產品新增 ACV 近 1.5 億美元，為去年同期 3 倍以上（Interested-party；ACV 不等於營收，含訂閱加價）；Q2 AI 占新增 ACV 逾 25%", "用量計價營收金額未揭露（未找到）；區間為本專案設定：下緣＝單季新增 ACV 的約 1/4，上緣＝三季累計新增 ACV 量級", None),
    ("price_0", "每計價任務單價（FY2027）", "US$", 0.25, 0.50, 1.00, "Assumed", "公司未揭露 Flex Credits 單價與每任務價格（未找到）；以 HubSpot 公開每解決任務 0.50 美元作量級類比（Analogy，不同公司、不同任務定義）；對照：公司稱 FY2026 全平台 17 億次 AI 動作（Interested-party，非計價任務）", "承重 Assumed 之一", None),
    ("tg_A", "情境 A：FY2028 計價任務數年增（之後線性減速）", "%", None, 0.90, None, "Assumed", "情境設定：放量", None, None),
    ("tg_B", "情境 B：FY2028 計價任務數年增", "%", None, 0.60, None, "Assumed", "情境設定：基準", None, None),
    ("tg_C", "情境 C：FY2028 計價任務數年增", "%", None, 0.35, None, "Assumed", "情境設定：慢", None, None),
    ("tg_fade", "任務年增每年減速幅度（占 FY2028 年增的比例）", "%", 0.08, 0.12, 0.16, "Assumed", "無證據；使 FY2033 年增降至 FY2028 的約 40%", "承重 Assumed 之一", None),
    ("dp_A", "情境 A：每任務單價年變動", "%", None, 0.0, None, "Assumed", "情境設定：價格持平", None, None),
    ("dp_B", "情境 B：每任務單價年變動", "%", None, -0.05, None, "Assumed", "情境設定：年降 5%", None, None),
    ("dp_C", "情境 C：每任務單價年變動", "%", None, -0.10, None, "Assumed", "情境設定：年降 10%", None, None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "公司未揭露每任務 token（未找到）；以 Tokenomics 工作負載為類比，不標 Verified。" + EXRNG, None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, EXRNG, None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, EXRNG, None),
    ("ctx_m", "代理工作流任務相對 0.1 小時任務的 token 倍數", "x", 2, 6, 20, "Assumed", "多步驟工作流與資料庫檢索使每計價任務 token 高於基礎任務；無揭露", "承重 Assumed 之一", None),
    ("succ", "任務成功率（IF_TaskSucc_Terra 任務 1）", "x", None, tkv("IF_TaskSucc_Terra", 1), None, "Analogy", TKS, "每解決任務成本＝每次嘗試成本 ÷ 成功率。區間豁免：成功率是每任務成本的除數，與 tok_*、tk_pscale 同為乘數，由 ctx_m 與 tk_pscale 涵蓋", None),
    ("tkp_fL", "Luna 新鮮輸入價（US$／百萬 token）", "US$", None, tkv("IF_PriceFresh_Luna"), None, "Derived", TKS, "市場價，不自行重估", None),
    ("tkp_cL", "Luna 快取輸入價", "US$", None, tkv("IF_PriceCached_Luna"), None, "Derived", TKS, None, None),
    ("tkp_oL", "Luna 輸出價", "US$", None, tkv("IF_PriceOut_Luna"), None, "Derived", TKS, None, None),
    ("tkp_fT", "Terra 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Terra"), None, "Derived", TKS, None, None),
    ("tkp_cT", "Terra 快取輸入價", "US$", None, tkv("IF_PriceCached_Terra"), None, "Derived", TKS, None, None),
    ("tkp_oT", "Terra 輸出價", "US$", None, tkv("IF_PriceOut_Terra"), None, "Derived", TKS, None, None),
    ("tkp_fS", "Sol 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Sol"), None, "Derived", TKS, None, None),
    ("tkp_cS", "Sol 快取輸入價", "US$", None, tkv("IF_PriceCached_Sol"), None, "Derived", TKS, None, None),
    ("tkp_oS", "Sol 輸出價", "US$", None, tkv("IF_PriceOut_Sol"), None, "Derived", TKS, None, None),
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；Workday 不揭露所用模型（與 Anthropic 等合作，細節未揭露）", MIXRNG, None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", MIXRNG, None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", MIXRNG, None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與任務售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到任務售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度；1＝任務售價乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌（未計價）AI 推論成本占營收（FY2027；已含於近四季成本率）", "%", 0.003, 0.01, 0.025, "Assumed", "10-Q：訂閱服務成本 9M 1,298 對上年 1,115（+16.4%，營收 +13.7%）；GAAP 訂閱毛利率 9M 82.4%（上年 82.8%，Derived）；2026-10 簽 19 億美元五年第三方託管基礎設施採購承諾（Verified，10-Q）；AI 推論未單列（未找到）", "內嵌 AI 推論成本未揭露", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 1.0, "Assumed", "公司稱 FY2026 17 億次 AI 動作（Interested-party）；基期與增速未載", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；比率基準持平於近四季，有歷史規模經濟證據者依工作單 G3.1 延伸）"),
    ("ng_cogs", "非 GAAP 營業成本率（GAAP 營業成本扣成本科目內 SBC；Derived，未扣購入無形資產攤銷與雇主薪資稅）", "%", None, "=h_ngcogs_9m27/h_rev_9m27", 0.235, "Derived", "9M FY2027（Hist 頁）：Workday 不揭露非 GAAP 營業成本，成本科目 SBC 取 10-Q 附註（成本—訂閱 121＋成本—專業服務 84）", "只決定成本與費用的劃分，不影響營業利益；高案＝毛利下降 2pt", None),
    ("ng_opex", "非 GAAP 營業費用率（只用於 Q4 FY2027 單季；FY2028 起改依增量利益率 inc_m）", "%", None, "=h_ngopx_9m27/h_rev_9m27", None, "Derived", "9M FY2027（Hist 頁）：營收 − 非 GAAP 營業成本 − 非 GAAP 營業利益", "Q4 為單季預測，持平於 9M", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量）：FY2028 起", "%", 3257 / 10429, "=(h_ngoi_26-h_ngoi_24)/(h_rev_26-h_rev_24)", 0.55, "Derived",
     "FY2024 至 FY2026 斜率：非 GAAP 營業利益 1,741→2,824、營收 7,259→9,552（Hist 頁）；非 GAAP 營業利益率 FY2024 24.0%、FY2025 25.9%、FY2026 29.6%、近四季 31.2%（歷史有規模經濟，工作單 G3.1）",
     "固定加變動成本拆分：營業利益＝近四季營業利益＋斜率×營收增量。低案＝近四季利益率持平（下緣，工作單 G2.3）；高案 55% 為 Assumed。注意：FY2025–FY2027 的利益率上升同時伴隨三次裁員（2025-02 約 7.5%、2026-02 約 2%、2026-09 約 2%；10-Q），斜率可能含一次性成本節省，不一定可持續；承重 Assumed", None),
    ("sbc_pct", "股票薪酬占營收（只用於 Q4 FY2027 單季；FY2028 起改依增量 sbc_inc）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "近四季現金流量表 SBC ÷ 營收（Hist 頁；Q4 FY2026 SBC 為 FY 減 9M 推得）", "Q4 為單季預測", None),
    ("sbc_inc", "增量股票薪酬率（營收每增 1 美元的 SBC 增量）：FY2028 起", "%", 0.06, "=(h_sbc_26-h_sbc_24)/(h_rev_26-h_rev_24)", 1699 / 10429, "Derived", "FY2024 至 FY2026 斜率：SBC 1,416→1,626（Hist 頁）；SBC 占營收 FY2024 19.5%、FY2025 18.0%、FY2026 17.0%、近四季 16.3%", "SBC＝近四季 SBC＋斜率×營收增量；高案＝近四季占比持平（16.3%）。最後明確年占比見 Recon 與 README（G13）", None),
    ("am_q4", "Q4 FY2027 購入無形資產攤銷（10-Q 預估未來攤銷表）", "US$M", None, 34.0, None, "Verified", Q3Q + " 無形資產附註（本專案前一輪擷取）：FY2027 剩餘 34、FY2028 132、FY2029 122、FY2030 106、FY2031 60、其後 122，合計 576（＝資產負債表帳面 576）", "已交割併購（Paradox、Sana、Pipedream、Flowise 等）的攤銷；ConductorOne（2026-11 交割）未含；同一 10-Q 另一處列出 18 的小額表（口徑不同，未採）", None),
    ("am_28", "FY2028 購入無形資產攤銷", "US$M", None, 132.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_29", "FY2029 購入無形資產攤銷", "US$M", None, 122.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_30", "FY2030 購入無形資產攤銷", "US$M", None, 106.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_31", "FY2031 購入無形資產攤銷", "US$M", None, 60.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_32", "FY2032 購入無形資產攤銷（FY2031 後合計 122 的分配）", "US$M", None, 70.0, None, "Assumed", Q3Q + " 同上：其後合計 122；年別分配未揭露", "FY2032 與 FY2033 合計＝122。區間：合計 122 為 Verified，只有年別分配未揭露；兩鍵須同動，故不單列區間，Sens 以成對案涵蓋", None),
    ("am_33", "FY2033 購入無形資產攤銷（FY2031 後合計 122 的分配）", "US$M", None, 52.0, None, "Assumed", Q3Q + " 同上", "FY2032＋FY2033＝122。區間見 am_32（成對案，Sens 有）", None),
    ("oadj_pct", "非 GAAP 調節其他項（SBC 雇主薪資稅與併購相關費用；不含 SBC 與購入無形資產攤銷）占營收：FY2028 起", "%", 0.0058, 0.0075, 0.0098, "Assumed", Q3PR + "：雇主薪資稅 FY2026 62、9M FY2027 44；併購相關費用 FY2026 62、9M FY2027 12；近四季合計 102（約 0.98%，Derived）；薪資稅（約 0.58%）為持續性現金費用，併購費用假設減半", "低＝僅薪資稅；高＝近四季水準；重組費用另列", None),
    ("restr_q4", "Q4 FY2027 重組、併購相關費用與雇主薪資稅（GAAP 與非 GAAP 營業利益的其餘調節項；不含攤銷）", "US$M", 26, 36, 70, "Assumed", Q3Q + "：2026-09 計畫預估總費用約 65、Q3 已認列 53（餘約 12）；雇主薪資稅 Q1–Q3 平均 14（19／13／11）；併購相關費用 Q1–Q3 平均 4（7／2／4），ConductorOne 交割加計約 10", "Q4 實際金額未揭露；三部分合計 12＋14＋10＝36", None),
    ("ps_pct", "專業服務與其他營收 ÷ 訂閱營收", "%", 0.06, "=h_ps_ltm/h_sub_ltm", 0.081, "Derived", "近四季（Hist 頁）；FY2024 9.9%、FY2025 9.4%、FY2026 8.1%，逐年下降（專業服務毛利為負：9M FY2027 成本 604 對營收 539）", "全期持平於近四季；低案＝續降（比例下移）；高案＝回到 FY2026 比率", None),
    ("dep_pct", "折舊與其他攤銷（不含購入無形資產攤銷）占營收", "%", 0.017, "=(h_da_ltm-h_am_ltm)/h_rev_ltm", 0.03, "Derived", "近四季 D&A（現金流量表）扣購入無形資產攤銷（Q4 FY2026 39、9M FY2027 105；新聞稿）", "近四季比率持平", None),
    ("cx_pct", "資本支出占營收", "%", 243 / 10429, 0.025, 0.032, "Assumed", "近四季資本支出 243（Q4 FY2026 60＋9M FY2027 183；占營收 2.3%）；FY2024／FY2025／FY2026 為 3.2%／3.2%／1.7%；基準取 2.5%（約等於折舊率，維持資產基礎）", "低案＝近四季持平；高案＝FY2024–FY2025 比率；現金流量表未見資本化軟體單列（視為含於資本支出，未核）", None),
    ("nwc_k", "營運資金與其他非現金項流入 ÷ 營收增量（全年；含遞延成本攤銷，以現金流量表恆等式推得）", "x", -0.0552, "=AVERAGE(h_nwc_25/(h_rev_25-h_rev_24),h_nwc_26/(h_rev_26-h_rev_25),h_nwc_ltm/(h_rev_ltm-h_rev_ltm1_ltm))", 0.0, "Derived", "FY2025、FY2026、近四季三個比率的平均（營運資金＝營業現金流 − 淨利、折舊攤銷、SBC、遞延所得稅、非現金租賃費用；Hist 頁）；低＝三者最負者（FY2026 −5.5%）；高＝0", "此口徑把遞延成本攤銷視為營運資金的一部分（資本化佣金之現金流出與攤銷費用相抵，避免 FCFF 重複扣除）；比率為負，反映遞延營收增長放緩與應收款回收", None),
    ("nwc_q4r", "Q4 單季營運資金流入 ÷ Q4 營收（季節性：第四季收款旺季）", "%", 0.10, "=(h_nwc_26-h_nwc_9m26)/h_rev_q426", 0.30, "Derived", "FY2026 營運資金 −61 減 9M FY2026 −593＝Q4 FY2026 532（Hist 頁）÷ Q4 FY2026 營收 2,532＝21.0%", "只有一年可量（FY2025 的 9M 數未取得）；低／高區間為 Assumed", None),
    ("int_y", "現金與投資收益率", "%", 0.02, 0.027, 0.04, "Assumed", Q3Q + "：Q3 FY2027 利息收入 38（上年同期 84）年化 152 ÷ 期末現金與有價證券 5,643＝2.7%（Derived）", "利息收入大降主因現金用於回購與發債後再投資期限；收益率為粗估", None),
    ("bb_pct", "回購占自由現金流比例（FY2028 起）", "%", 0.3, 0.6, 1.0, "Assumed", "FY2025 回購 700 對 CFO−資本支出 2,192＝32%；FY2026 2,895 對 2,777＝104%；9M FY2027 3,674 對 1,767＝208%（Derived）", "不影響 DCF（FCFF），只影響每股盈餘與期末現金", None),
    (SEC, "E. 公司指引、賣方共識與其他對照（只作對照，不進模型）"),
    ("g_sub_q4", "指引 Q4 FY2027 訂閱營收", "US$M", None, 2600.0, None, "Interested-party", Q3PR + "：2.600B（年增 10%）", NOTM, CO),
    ("g_ngm_q4", "指引 Q4 FY2027 非 GAAP 營業利益率", "%", None, 0.317, None, "Interested-party", Q3PR + "：31.7%", NOTM, CO),
    ("g_sub27", "指引 FY2027 訂閱營收", "US$M", None, 9958.0, None, "Interested-party", Q3PR + "：9.958B（年增 13%；已含 Q3 實績）", NOTM, CO),
    ("g_ngm27", "指引 FY2027 非 GAAP 營業利益率", "%", None, 0.315, None, "Interested-party", Q3PR + "：31.5%", NOTM, CO),
    ("g_fcfm27", "近四季自由現金流率（營業現金流 − 資本支出）÷ 營收（公司未提供 FY2027 自由現金流指引，未找到）", "%", None, "=(h_cfo_ltm-h_ppe_ltm-h_capsw_ltm)/h_rev_ltm", None, "Derived", "Hist 頁近四季：營業現金流 3,228（Q4 FY2026 1,278＋9M 1,950）減資本支出 243 ÷ 營收 10,429", "對照用實績；與公司『自由現金流』口徑（營業現金流減資本支出，Q3 691）一致", None),
    ("g_fcfadd9m", "（保留列）併購相關現金流調節：本公司自由現金流不另加回", "US$M", None, 0.0, None, "Verified", Q3PR + "：Free cash flows（non-GAAP）9M 1,767＝營業現金流 1,950 − 資本支出 183，無其他調節", NOTM, None),
    ("g_blog_q4", "12 個月訂閱營收 backlog 年增（Q3 FY2027；上一季 14.2%、再上一季 15.5%）", "%", None, 0.123, None, "Interested-party", Q3PR + "：9.216B，年增 12.3%（總 backlog 27.548B，年增 6.1%）", NOTM + "；Workday 揭露的是 backlog 而非 cRPO，口徑不同", CO),
    ("c_tp", "賣方平均目標價（42 位；Buy）", "US$", None, 201.66, None, "Interested-party", SAS + "：average price target $201.66（42 analysts）", NOTM + "；日期為頁面檢查日 2026-11-29，各家目標價更新日不一", SELL),
    ("c_date", "共識資料日", "日期", None, D(2026, 11, 29), None, "Verified", "StockAnalysis 頁面檢查日", NOTM, None),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "每年因 AI 代理而減少的客戶員工數占比", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_tg", "FY2028 計價任務數年增", "%", ("tg_A", "tg_B", "tg_C")),
    ("scn_dp", "每任務單價年變動", "%", ("dp_A", "dp_B", "dp_C")),
    ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC")),
]

# ───────── Hist ─────────
# 欄：C FY2024, D FY2025, E FY2026, F 9M FY2026, G 9M FY2027, H Q4 FY2026, I LTM(Q4 FY2026＋9M FY2027), J Q1 FY2027, K Q2 FY2027, L Q3 FY2027
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
HSUF = ["24", "25", "26", "9m26", "9m27", "q426", "ltm", "q127", "q227", "q327"]
HLAB = ["FY2024", "FY2025", "FY2026", "9M FY2026", "9M FY2027", "Q4 FY2026", "近四季（Q4 FY2026＋9M FY2027）", "Q1 FY2027", "Q2 FY2027", "Q3 FY2027"]
N = None
# (鍵, 項目, [FY24, FY25, FY26, 9M26, 9M27, Q4'26, (LTM), Q1'27, Q2'27, Q3'27], 標記)
HIST = [
    ("sub", "訂閱營收", [6603, 7718, 8833, 6473, 7358, 2360, "sum", 2354, 2471, 2532], "Verified"),
    ("ps", "專業服務與其他營收", [656, 728, 719, 547, 539, 172, "sum", 188, 178, 173], "Verified"),
    ("rev", "營收合計", [7259, 8446, 9552, 7020, 7897, 2532, "sum", 2542, 2649, 2705], "Verified"),
    ("cogs", "營業成本（GAAP；訂閱成本＋專業服務成本）", [1771, 2069, 2321, 1710, 1902, 611, "sum", 604, 652, 644], "Verified"),
    ("oi", "營業利益（GAAP）", [183, 415, 721, 547, 979, 174, "sum", 338, 313, 329], "Verified"),
    ("pt", "稅前利益", [356, 638, 1009, 745, 1012, 264, N, 355, 327, 330], "Verified"),
    ("tx", "所得稅費用（FY2024、9M FY2027、Q2 FY2027 為利益）", [-1025, 112, 316, 197, -79, 119, N, 133, -305, 93], "Verified"),
    ("ni", "稅後淨利（GAAP）", [1381, 526, 693, 548, 1091, 145, "sum", 222, 632, 237], "Verified"),
    ("eps", "EPS 稀釋（GAAP；US$）", [5.21, 1.95, 2.59, 2.03, 4.38, 0.55, N, 0.87, 2.57, 0.96], "Verified"),
    ("dsh", "稀釋加權股數（百萬股）", [265.285, 269.205, 268.117, 269.700, 248.779, 263.411, N, 254.313, 246.307, 245.958], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [1416, 1519, 1626, 1227, 1300, 399, "sum", 409, 462, 429], "Verified"),
    ("da", "折舊與攤銷（含購入無形資產攤銷）", [282, 326, 347, 250, 275, 97, "sum", 92, 91, 92], "Verified"),
    ("am", "購入無形資產攤銷（非 GAAP 調節項）", [75, 79, 106, 67, 105, 39, "sum", 36, 34, 34], "Verified"),
    ("ppe", "資本支出（現金流量表）", [232, 269, 162, 102, 183, 60, "sum", 80, 59, 44], "Verified"),
    ("capsw", "資本化軟體（現金流量表無單列；視為已含於資本支出）", [0, 0, 0, 0, 0, 0, "sum", 0, 0, 0], "Derived"),
    ("cfo", "營業現金流", [2149, 2461, 2939, 1661, 1950, 1278, "sum", 696, 519, 735], "Verified"),
    ("ngoi", "營業利益（非 GAAP）", [1741, 2186, 2824, 2050, 2483, 774, "sum", 809, 824, 850], "Interested-party"),
    ("ngcogs", "非 GAAP 營業成本（Derived：GAAP 營業成本扣成本科目 SBC；Workday 不揭露）", [N, N, N, N, 1697, N, N, N, N, 576], "Derived"),
    ("ngopx", "非 GAAP 營業費用（Derived：營收 − 非 GAAP 營業成本 − 非 GAAP 營業利益）", [N, N, N, N, 3717, N, N, N, N, 1279], "Derived"),
    ("ngeps", "非 GAAP 稀釋 EPS（US$）", [N, 7.30, 9.23, 6.76, 8.23, 2.47, N, N, N, 2.82], "Interested-party"),
    ("nwc", "營運資金與其他非現金項合計（＝營業現金流 − 淨利、折舊攤銷、SBC、遞延所得稅、非現金租賃費用；含遞延成本攤銷）", [32, -46, -61, -593, -571, N, "=E{r}+G{r}-F{r}", -152, -312, -107], "Derived"),
    ("blog12", "12 個月訂閱營收 backlog（期末，百萬美元）", [N, 7600, 8833, N, N, 8833, N, 8806, 9034, 9216], "Interested-party"),
    ("blogt", "總訂閱營收 backlog（期末，百萬美元）", [N, 25056, 28101, N, N, 28101, N, 27294, 27403, 27548], "Interested-party"),
    ("cust", "客戶組織數（期末；『more than』）", [N, N, 11500, N, N, N, N, N, N, 11500], "Interested-party"),
    ("intinc", "利息收入", [N, N, N, 263, 130, N, N, N, N, 38], "Verified"),
    ("cashinv", "現金＋有價證券（期末）", [7813, 8017, 5443, N, N, 5443, N, N, N, 5643], "Verified"),
    ("rev_q425", "Q4 FY2025 營收（近四季前一年同期增量用）", [N, 2211, N, N, N, N, N, N, N, N], "Verified"),
    ("rev_ltm1", "近四季前一年同期營收（Q4 FY2025＋9M FY2026；增量用）", [N, N, N, N, N, N, "=F{rev}+D{rev_q425}", N, N, N], "Derived"),
    ("emp", "全職員工（期末）", [N, N, 21070, N, N, N, N, N, N, N], "Verified"),
]
