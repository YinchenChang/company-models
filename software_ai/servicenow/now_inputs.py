# ServiceNow（NOW）個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_servicenow.py 匯入。
# 金額 US$M；股數百萬股；每股 US$（FY2025 年報與 2026 年報表均已依 2025-12-17 的 5 對 1 股票分割重編）。
# 所有數字的逐列出處見 data/facts_servicenow.csv（facts_servicenow.py 產生）。
import datetime as dt
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
D = dt.datetime
SEC = "#"
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKS = "data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6 快照，commit 79f6b30；工作單 G2.1：無 token 揭露時以快照為 Analogy）"


# ───────── 市場輸入（工作單 G14）：一律讀資料檔，不寫死；換價時只換資料檔 ─────────
import importlib.util

_SA = os.path.dirname(HERE)                                   # software_ai/
_sp = importlib.util.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_sp)
_sp.loader.exec_module(PX)
PXD = PX.DATE                                                 # 例 20261202
PXC = PX.close("NOW")
PXR = PX.rf("US")
PPF = f"peer_ps_{PXD}_servicenow.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["servicenow"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["servicenow"]["own_ps"]
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "servicenow.json"), encoding="utf-8"))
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


E = "https://www.sec.gov/Archives/edgar/data/1373715/"
K25 = E + "000137371526000007/now-20251231.htm（10-K FY2025）"
Q3Q = E + "000137371526000096/now-20260930.htm（10-Q 2026Q3）"
Q3PR = E + "000137371526000092/erq3fy26.htm（8-K 附件 Q3 2026 新聞稿，2026-10-28）"
Q2PR = E + "000137371526000072/erq2fy26.htm（8-K 附件 Q2 2026 新聞稿，2026-07-22）"
Q4PR = "https://newsroom.servicenow.com/press-releases/details/2026/ServiceNow-Reports-Fourth-Quarter-and-Full-Year-2025-Financial-Results-Board-of-Directors-Authorizes-Additional-5B-for-Share-Repurchase-Program/default.aspx（Q4／FY2025 新聞稿，2026-01-28）"
SAH = "https://stockanalysis.com/stocks/now/history/（收盤價 2026-11-27）"
SAS = "https://stockanalysis.com/stocks/now/statistics/（2026-11-27 收盤頁，檢查日 2026-11-28）"
VEND = "資料商整理值，非法定文件；口徑未核"
CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
RELJ = "software_ai/data/relmult_hist/out/servicenow.json"
PSJ = f"software_ai/data/relmult_hist/out/{PPF}"

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-09-30；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績仍為 2026-10-28 公布的 Q3 2026）", "日期", None, PXDATE, None, "Derived", f"software_ai/data/px/closes_{PXD}.csv 價格日；賣方共識與 β 為 2026-11-27／28 舊值（只作對照或承重區間）", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/closes_{PXD}.csv（代號 NOW）價格日", "全批統一現價日（工作單 G14）；v0.1 為 2026-11-27", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 9, 30), None, "Verified", Q3Q + " 資產負債表日", "Q4 2026 財報預計 2027-01 下旬", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PXD}.csv（代號 NOW），經 software_ai/data/tools/px.py 讀取；{PXC['source']}", "v0.1 現價 92.80（2026-11-27）；2026-10-28 財報後盤後約 −17%（124.45，媒體）", None),
    ("sh_basic", "流通股數（10-Q 資產負債表，2026-09-30）", "百萬股", None, 1037.917, None, "Verified", Q3Q + " 資產負債表（1,037,917 千股）", "10-Q 封面列 2026-09-30 約 1,038 百萬股，與本列一致", None),
    ("rsu_dil", "未歸屬 RSU（2026-09-30；不含績效型 PRSU 2.5 百萬）", "百萬股", None, 39.308, None, "Verified", Q3Q + " 股票薪酬附註：RSU 41.808 百萬，其中績效條件 PRSU 2.5 百萬（支付 0–250%），41.808 − 2.5 ＝ 39.308（Derived）", "時間型 RSU 全數計入評價股數（DCF 標準規格第 3 節；扣預期沒收見 forfeit）；含 Armis 承接之 RSU 5.9 百萬；PRSU 見 prsu（工作單 G12 第 1 條）", None),
    ("prsu", "績效型 PRSU（2026-09-30 目標數 2.5 百萬）：不進基準股數，只放 Sens 一案", "百萬股", None, 0.0, 2.5, "Assumed", Q3Q + " 股票薪酬附註：PRSU 2.5 百萬，支付 0–250%；達標機率與支付率無證據（未找到）", "基準 0（工作單 G12 第 1 條：無達標機率證據不進基準股數）；高案＝目標數 100% 全數計入 2.5；支付上限 250%（6.25 百萬）未另列", None),
    ("forfeit", "RSU 預期沒收率", "%", 0.0, 0.0, 0.15, "Assumed", "10-Q 附註未載沒收率；工作單 G2.4 要求扣除預期沒收", "基準 0 為保守（未找到）；高案 15% 為敏感度", None),
    ("opt_n", "選擇權流通數（2026-09-30）", "百萬股", None, 6.9, None, "Verified", Q3Q + " 股票薪酬附註：6.9 百萬股，加權履約價 82.79 美元（可行使 2.981 百萬，97.84 美元）", "庫藏股法：淨增股數＝數量 ×(1 − 履約價 ÷ 現價)", None),
    ("opt_k", "選擇權加權平均履約價", "US$", None, 82.79, None, "Verified", Q3Q + " 同上", "整批加權履約價，未分價內／價外批次", None),
    ("opt_n2", "其中：併購滾轉選擇權（2026 年前九個月新授）", "百萬股", None, 2.695, None, "Verified", Q3Q + " 附註 14（第 22 頁）", "含 Armis 滾轉 2.3 百萬股", None),
    ("opt_k2", "併購滾轉選擇權加權履約價", "US$", None, 13.15, None, "Verified", Q3Q + " 附註 14（第 22 頁）", "", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, "=MAX(0,opt_n2*(1-opt_k2/px))+MAX(0,(opt_n-opt_n2)*(1-(opt_n*opt_k-opt_n2*opt_k2)/(opt_n-opt_n2)/px))", 6.9, "Derived", "分兩批庫藏股法：併購滾轉選擇權 2.695 百萬股、履約價 13.15 美元；其餘 4.205 百萬股、履約價 127.4 美元（由整批 82.79 倒推），高於現價。前版用整批平均，算成 0", "高案＝全數視為價內（上界）", None),
    ("cash_0", "現金、短期與長期有價證券（2026-09-30）", "US$M", None, 6961.0, None, "Verified", Q3PR + " 資產負債表：現金 2,393＋短期有價證券 2,214＋長期有價證券 2,354", "不含策略性投資（另列 strat_inv）", None),
    ("strat_inv", "策略性投資帳面值（2026-09-30；非營業資產）", "US$M", 1025.0, 2050.0, None, "Verified", Q3PR + " 資產負債表 Strategic investments 2,050（含未實現評價損益，9M26 公允價值利益 367）", "DCF 標準規格第 3 節：持股與非營業資產計入股權價值；低案＝折價 50%（Assumed）；P/S 主腿為股權口徑，不另加", None),
    ("debt_0", "債務本金（優先債券＋商業本票；2026-09-30）", "US$M", None, 7600.0, None, "Verified", Q3Q + " 債務附註：優先債券 5,500（1.40% 2030 1,500；4.25% 2028 750；4.70% 2031 600；5.05% 2033 650；5.40% 2036 1,250；6.30% 2056 750）＋商業本票 2,100（加權 4.05%）；循環信貸 30 億美元未動用", "營業租賃負債 891 不計（工作單 G2.5）；融資租賃餘額未找到，視為 0；定期貸款 40 億已於 2026-05 償還", None),
    ("kd_pre", "稅前債務成本（債務組合加權票面）", "%", 0.035, 0.0413, 0.055, "Derived", Q3Q + " 債務附註：各檔票面與商業本票 4.05% 依本金加權（1.40/4.25/4.70/5.05/5.40/6.30%＋CP 4.05%）＝4.13%", "票面加權；新發行成本較高（2036 年期 5.40%、2056 年期 6.30%），高案 5.5%", None),
    ("sh_eps0", "Q4 2026 稀釋加權股數（EPS 用）", "百萬股", None, 1043.0, None, "Verified", Q3PR + "：Q3 2026 稀釋加權 1,043 百萬（公司 Q4 指引 1.05B 只作對照，Interested-party）", "沿用 Q3 實績；Q4 無回購假設下稀釋略升", None),
    ("bb_q4", "Q4 2026 回購金額", "US$M", 0, 250, 1000, "Assumed", Q3Q + "：Q3 2026 無公開市場回購；9M 回購 2,225（含 20 億 ASR）；授權餘額約 42 億", "Q3 為零與 CP 融資併購後去槓桿並存；無證據支持恢復節奏", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], f"software_ai/data/market_params_{PXD}.json rf.US（經 px.py 讀取）：{PXR['source']}", "v0.1 為 4.85%（FRED DGS10，2026-11-25）；本版隨全批統一值；FRED 公布 12-02 值後應複核", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", f"market_params_{PXD}.json rf.US.date", "供逾期核對（Recon）", None),
    ("beta_sa", "原始 β：StockAnalysis（5 年）", "x", None, 0.98, None, "Analogy", SAS, "未載報酬頻率", None),
    ("beta_yh", "原始 β：Yahoo Finance（5 年月報酬）", "x", None, 0.99, None, "Analogy", "https://finance.yahoo.com/quote/NOW/key-statistics（頁面無日期，其 P/S 9.96 顯示為股價大跌前快取）", "無資料日，標未核", None),
    ("blume_a", "Blume 調整權重", "x", None, 0.67, None, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", 0.69, "=AVERAGE(blume_a*beta_sa+1-blume_a,blume_a*beta_yh+1-blume_a)", 1.29, "Derived", "兩來源 Blume 調整後平均；低／高＝基準 0.990 ∓ 0.3（Analogy）", "兩來源（StockAnalysis 0.98、Yahoo 0.99）只相差 0.01，不足以代表 β 的不確定度；低／高區間比照 docs/plan/自算產業β_20261105.md 的『β ± 0.3』規則（該檔無軟體同業組，區間寬度為類比）；Sens 有低／高兩案（工作單 G12 第 2 條）", None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("tax", "稅率（NOPAT 與損益）", "%", 0.17, 0.21, 0.25, "Assumed", Q3PR + "：非 GAAP 淨利 1,039 ÷（非 GAAP 營業利益 1,338＋淨利息與其他）≈ 21%；GAAP 有效稅率 FY2025 22.7%、9M26 29.5%、Q3 25.1%、9M25 21.7%（Derived，10-Q 與新聞稿）", "未建現金稅橋（現金稅率未取得）；列未做", None),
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
    ("psp_crm", "同業 P/S：Salesforce（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["CRM"], None, "Derived", PSJ + "：peers.CRM（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "分母＝最新 TTM 營收；租賃處理未核", None),
    ("psp_wday", "同業 P/S：Workday（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["WDAY"], None, "Derived", PSJ + "：peers.WDAY（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "分母＝最新 TTM 營收；租賃處理未核", None),
    ("psp_adbe", "同業 P/S：Adobe（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["ADBE"], None, "Derived", PSJ + "：peers.ADBE（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "分母＝最新 TTM 營收；租賃處理未核", None),
    ("psp_intu", "同業 P/S：Intuit（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["INTU"], None, "Derived", PSJ + "：peers.INTU（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "分母＝最新 TTM 營收；租賃處理未核", None),
    ("psp_sap", "同業 P/S：SAP（美元 ADR；IFRS）（價格日 " + PPD + "）", "x", None, PEER["SAP"], None, "Derived", PSJ + "：peers.SAP（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "IFRS，與美國 GAAP 的租賃與開發成本資本化處理不同，未調整；股數為 ADR 等值反推，營收以美元列示", None),
    ("psp_team", "同業 P/S：Atlassian（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["TEAM"], None, "Derived", PSJ + "：peers.TEAM（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "分母＝最新 TTM 營收；租賃處理未核", None),
    ("psp_hubs", "同業 P/S：HubSpot（美國 GAAP）（價格日 " + PPD + "）", "x", None, PEER["HUBS"], None, "Derived", PSJ + "：peers.HUBS（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_" + PXD + ".csv）", "分母＝最新 TTM 營收；租賃處理未核", None),
    ("ps_peer", "同業中位 P/S（" + str(PP_N) + " 家；價格日 " + PPD + "）", "x", None, "=MEDIAN(psp_crm,psp_wday,psp_adbe,psp_intu,psp_sap,psp_team,psp_hubs)", None, "Derived", PSJ + f"：groups.all.peer_median_ps＝{PP['peer_median_ps']:.4f}（n_peers {PP_N}；n_stale {PP['n_stale']}）", f"Comparable 主腿；{PP_N} 家同業中位；逾期同業 {PP['n_stale']} 家（{PP_STALE}）；v0.1 為 3.69（2026-11-13 至 11-27 混合價格日，3 家逾期）；{PP_N} 家少於約 8 家，不做迴歸；已知限制：部分同業 TTM 營收落後一季（資料商快照早於最近財報），P/S 略偏高（見 peer_fundamentals 備註）", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, dt.datetime.fromisoformat(PPD), None, "Verified", PSJ + f"（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + f"；僅 {PP['db_last_quarter']['n_peers']} 家同業有該季資料，Sens 對照案）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", PSJ + f"：groups.all.db_last_quarter.median（n_peers {PP['db_last_quarter']['n_peers']}）", "只供 Sens 對照案；不進主模型；僅 3 家同業有 9 月季底資料（財年錯開）", None),
    ("now_ps_now", "NOW 現價日 P/S（市值÷近四季營收；" + PPD + "）", "x", None, PP_OWN, None, "Derived", PSJ + "：own_ps", "只供對照（Val 與 Recon 的現行相對值）；不進主模型", None),
    ("rel_ps_now", "NOW 現行 P/S 相對值（現價日 NOW ÷ 同業中位）", "x", None, "=now_ps_now/ps_peer", None, "Derived", "now_ps_now ÷ ps_peer", "只供對照；不進主模型", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RM["sens"]["ps_only"], None, "Derived", RELJ + "：sens.ps_only", "幾何平均的一個讀數；另有 Sens 單讀數案", None),
    ("rm_psg_med", "relmult_hist：PSG 相對值歷史中位數（未乘成長比）", "x", None, RM["psg_stats"]["median"], None, "Derived", RELJ + "：psg_stats.median", "只供前瞻 PSG 讀數使用", None),
    ("rm_min", "近 20 季相對 P/S 最低（係數下限）", "x", None, RM["ps_stats"]["min"], None, "Derived", RELJ + "：ps_stats.min", "規格第 5 節第 3 條：係數不得超出自身歷史範圍", None),
    ("rm_max", "近 20 季相對 P/S 最高（係數上限）", "x", None, RM["ps_stats"]["max"], None, "Derived", RELJ + "：ps_stats.max", "同上", None),
    ("g_cy_co", "NOW 未來 12 個月營收年增（FY2027 對 FY2026；模型情境 B）", "%", None, "=PL!G46/PL!F46-1", None, "Derived", "PL 頁情境 B 營收", "與 DCF 用同一條營收路徑；股價基準日起 12 個月約為曆年 2027。仍含 Armis 在 2027 年 1 至 4 月的未滿年效應，貢獻未揭露；Sens 有扣 1 個百分點的案例", None),
    ("gp_crm", "同業未來 12 個月營收年增：Salesforce FY2028E（2028-01 止）", "%", None, 0.0910, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/crm/forecast/（頁面 2026-12-15）：50.56B", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("gp_wday", "同業未來 12 個月營收年增：Workday FY2028E（2028-01 止）", "%", None, 0.1044, None, "Derived", "賣方共識：https://finance.yahoo.com/quote/WDAY/analysis/（頁面 2026-11-01）：11.78B 對 10.67B，40 位；StockAnalysis 2026-12-21 擷取相同", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("gp_adbe", "同業未來 12 個月營收年增：Adobe FY2027E（2027-11 止）", "%", None, 0.0524, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/adbe/forecast/（頁面 2026-12-14）", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("gp_intu", "同業未來 12 個月營收年增：Intuit FY2027E（2027-07 止；次年 7.97%）", "%", None, 0.0796, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/intu/forecast/（頁面 2026-12-13）", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("gp_sap", "同業未來 12 個月營收年增：SAP 2027E（曆年；歐元）", "%", None, 0.1180, None, "Derived", "賣方共識：SAP 官網彙整共識 https://www.sap.com/investors/en/financial-documents-and-events/consensus.html（2026-11-10，20 位，中位）：45,226 ÷ 40,454 − 1", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("gp_team", "同業未來 12 個月營收年增：Atlassian FY2027E 與 FY2028E 平均（6 月底年度）", "%", None, 0.1440, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/team/forecast/（頁面 2026-11-19）：14.00% 與 14.80%", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("gp_hubs", "同業未來 12 個月營收年增：HubSpot 2027E（曆年）", "%", None, 0.1098, None, "Derived", "賣方共識：https://finance.yahoo.com/quote/HUBS/analysis（頁面 2026-12-20）：4.09B 對 3.69B，32 位", "賣方預估整理值，賣方有評等與投行業務關係；workday、servicenow、sap 三檔用同一組數字（2026-12-24 統一）", None),
    ("g_cy_peer", "同業未來 12 個月年增中位數（7 家）", "%", None, "=MEDIAN(gp_crm,gp_wday,gp_adbe,gp_intu,gp_sap,gp_team,gp_hubs)", None, "Derived", "上列七家中位", "兩邊同為未來 12 個月（規格第 5 節第 4 條）", None),
    ("rm_psg", "前瞻 PSG 讀數＝PSG 歷史中位數 × 未來 12 個月成長比（任一方低於 2% 時改用 P/S 讀數）", "x", None, "=IF(MIN(g_cy_co,g_cy_peer)<0.02,rm_ps,rm_psg_med*g_cy_co/g_cy_peer)", None, "Derived", "In 頁 rm_psg_med、g_cy_co、g_cy_peer", f"工具原方法用過去 12 個月成長比 {GR['value']:.2f}（NOW {GR['company_g']:.1%}、同業 {GR['peer_median_g']:.1%}），讀數 {RM['psg_reading']:.3f}", None),
    ("rm_raw", "兩讀數幾何平均（未夾在歷史範圍內）", "x", None, "=SQRT(rm_ps*rm_psg)", None, "Derived", "In 頁 rm_ps、rm_psg", "並列用", None),
    ("rel_mult", "相對倍數係數（NOW 對同業中位數；P/S 歷史讀數與前瞻 PSG 讀數的幾何平均，夾在近 20 季範圍內）", "x", max(RM["sens"]["low"], RM["ps_stats"]["min"]), "=MIN(rm_max,MAX(rm_min,rm_raw))", min(RM["sens"]["high"], RM["ps_stats"]["max"]), "Derived",
     RELJ + f"（方法 {RM_METHOD}，生成日 {RM_GEN}）；窗口 2021-12-31 至 2026-09-30，同業 {len(RM['peers'])} 家；低／高＝歷史低與高讀數夾在相對 P/S 範圍內",
     f"v0.3 改法：成長比由過去 12 個月改為兩邊都用未來 12 個月，與 DCF 同一條營收路徑。舊法係數 {RM['geo_base']:.3f}。窗口最後一季只有 3 家同業有資料", None),
    ("inc_m_old", "對照：FY2023–FY2025 增量非 GAAP 營業利益率（v0.2 基準）", "%", None, "=(h_ngoi_25-h_ngoi_23)/(h_rev_25-h_rev_23)", None, "Derived", "Hist 頁", "只作對照", None),
    ("sbc_inc_old", "對照：FY2023–FY2025 增量股票薪酬率（v0.2 基準）", "%", None, "=(h_sbc_25-h_sbc_23)/(h_rev_25-h_rev_23)", None, "Derived", "Hist 頁", "只作對照", None),
    (SEC, "C. 命題驅動：核心訂閱（席位計價）年增與 AI 取代席位的侵蝕；AI 按任務／用量計價（增量，Assist pack 與代理用量）；v0.2 改讀 unit_economics（S 原型：席位＋用量混合）"),
    ("q4_yoy", "Q4 2026 訂閱營收年增（相對 Q4 2025 的 3,466）", "%", 0.209, 0.226, 0.23, "Interested-party", "https://www.sec.gov/Archives/edgar/data/1373715/000137371526000092/erq3fy26.htm（8-K 新聞稿 2026-10-28）：Q4 訂閱營收指引 4,245–4,255，年增 22.5%–23%；中點 4,250÷3,466−1＝22.6%", "v0.3 由 Q3 實績年增 20.9% 改為指引中點：舊值 4,190 低於指引下緣，而 Q3 各項達指引高端以上。指引含 Armis 整季與匯率順風，拆分未揭露；低案＝Q3 實績年增", CO),
    ("g_up_27", "FY2027 核心訂閱營收年增（不含席位侵蝕與按任務計價；含 Armis 於 2027 年初的未滿年效應）", "%", 0.15, 0.18, 0.205, "Assumed", "cRPO 年增 20.5%（2026-09-30，Verified；含 Armis，其貢獻未揭露）與 Q4 指引 18.5%（Interested-party，只作對照）；FY2026 訂閱成長 Q3 20.9%；未計 Armis 於 2026-04-20 前的基期缺口（未找到）", "承重 Assumed 之一；線性收斂到 FY2032 值；高案＝cRPO 年增（未減速）", None),
    ("g_up_32", "FY2032 核心訂閱營收年增", "%", 0.08, 0.11, 0.14, "Assumed", "收斂假設；類比（Analogy）：Salesforce 營收年增 11.2%（StockAnalysis 2026-11-20，規模 440 億美元）；無直接證據", "承重 Assumed 之一", None),
    ("seat_sh", "核心訂閱營收中按席位計價的占比", "%", 0.45, 0.65, 0.85, "Assumed", "10-K FY2025 Item 1：主要為訂閱合約，部分 AI 與資料方案含超出服務額度的用量計價；席位占比未揭露（未找到）", "承重 Assumed 之一；Pro Plus 為席位加價（升級），Assist pack 為用量", None),
    ("repl_A", "情境 A：每年被 AI 代理取代的席位占比", "%", None, 0.008, None, "Assumed", "情境設定：取代慢", "席位被取代率 × 席位占比 ＝ 核心訂閱營收年侵蝕", None),
    ("repl_B", "情境 B：每年被 AI 代理取代的席位占比", "%", None, 0.02, None, "Assumed", "情境設定：基準；證據只有間接（續約率 98%，Verified；客戶席位數與淨留存率未揭露，未找到）", "公司說法『AI 讓軟體更有價值』為 Interested-party，不作依據", None),
    ("repl_C", "情境 C：每年被 AI 代理取代的席位占比", "%", None, 0.04, None, "Assumed", "情境設定：取代快", None, None),
    ("ai_rev_26", "FY2026 AI 用量計價營收（Assist pack／代理用量，超出訂閱服務額度部分）", "US$M", 100.0, 250.0, 600.0, "Assumed",
     "10-K FY2025 Item 1：部分 AI 與資料方案含超出服務額度的用量計價（Verified，無金額）；公司稱 2026 年 AI net new ACV 目標 17 億美元（原 10 億；Interested-party，定義含席位加價與用量，非用量營收）；9M26 起『agentic AI 用量年增逾 13 倍』（Interested-party，基期未載）", "用量計價營收金額未揭露（未找到）；區間下緣／上緣為本專案設定，非公司數字", None),
    ("price_0", "每計價任務單價（Assist／代理任務；FY2026）", "US$", 0.25, 0.50, 1.00, "Assumed", "公司未揭露 Assist pack 單價與每任務價格（未找到）；以 HubSpot 公開每解決任務 0.50 美元作量級類比（Analogy，不同公司、不同任務定義）", "承重 Assumed 之一；CEO 稱用量可使每使用者營收提高『5 倍』（Interested-party，無基期）", None),
    ("tg_A", "情境 A：FY2027 計價任務數年增（之後線性減速）", "%", None, 0.90, None, "Assumed", "情境設定：放量；『agentic 用量年增逾 13 倍』（Interested-party，2026 年初至今）為上界參照", None, None),
    ("tg_B", "情境 B：FY2027 計價任務數年增", "%", None, 0.60, None, "Assumed", "情境設定：基準", None, None),
    ("tg_C", "情境 C：FY2027 計價任務數年增", "%", None, 0.35, None, "Assumed", "情境設定：慢", None, None),
    ("tg_fade", "任務年增每年減速幅度（占 FY2027 年增的比例）", "%", 0.08, 0.12, 0.16, "Assumed", "無證據；使 FY2032 年增降至 FY2027 的約 40%", "承重 Assumed 之一", None),
    ("dp_A", "情境 A：每任務單價年變動", "%", None, 0.0, None, "Assumed", "情境設定：價格持平", None, None),
    ("dp_B", "情境 B：每任務單價年變動", "%", None, -0.05, None, "Assumed", "情境設定：年降 5%", None, None),
    ("dp_C", "情境 C：每任務單價年變動", "%", None, -0.10, None, "Assumed", "情境設定：年降 10%", None, None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "公司未揭露每任務 token（未找到）；以 Tokenomics 工作負載為類比，不標 Verified。區間豁免：tok_fresh／tok_cache／tok_dec 與 succ、mix、tk_pscale 同為每任務成本的乘數（成本＝ctx_m×token 向量×價格×tk_pscale÷succ），不另列區間；量級不確定性由 ctx_m（2／6／20，10 倍）與 tk_pscale（0.5／1／2，4 倍）涵蓋，單獨再加區間會重複計算", None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, "區間豁免：同 tok_fresh（每任務成本乘數，由 ctx_m 與 tk_pscale 涵蓋）", None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, "區間豁免：同 tok_fresh（每任務成本乘數，由 ctx_m 與 tk_pscale 涵蓋）", None),
    ("ctx_m", "代理工作流任務相對 0.1 小時任務的 token 倍數", "x", 2, 6, 20, "Assumed", "多步驟工作流與資料庫檢索使每計價任務 token 高於基礎任務；無揭露", "承重 Assumed 之一", None),
    ("succ", "任務成功率（IF_TaskSucc_Terra 任務 2）", "x", None, tkv("IF_TaskSucc_Terra", 1), None, "Analogy", TKS, "每解決任務成本＝每次嘗試成本 ÷ 成功率。區間豁免：成功率是每任務成本的除數，與 tok_*、tk_pscale 同為乘數，由 ctx_m 與 tk_pscale 涵蓋", None),
    ("tkp_fL", "Luna 新鮮輸入價（US$／百萬 token）", "US$", None, tkv("IF_PriceFresh_Luna"), None, "Derived", TKS, "市場價，不自行重估", None),
    ("tkp_cL", "Luna 快取輸入價", "US$", None, tkv("IF_PriceCached_Luna"), None, "Derived", TKS, None, None),
    ("tkp_oL", "Luna 輸出價", "US$", None, tkv("IF_PriceOut_Luna"), None, "Derived", TKS, None, None),
    ("tkp_fT", "Terra 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Terra"), None, "Derived", TKS, None, None),
    ("tkp_cT", "Terra 快取輸入價", "US$", None, tkv("IF_PriceCached_Terra"), None, "Derived", TKS, None, None),
    ("tkp_oT", "Terra 輸出價", "US$", None, tkv("IF_PriceOut_Terra"), None, "Derived", TKS, None, None),
    ("tkp_fS", "Sol 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Sol"), None, "Derived", TKS, None, None),
    ("tkp_cS", "Sol 快取輸入價", "US$", None, tkv("IF_PriceCached_Sol"), None, "Derived", TKS, None, None),
    ("tkp_oS", "Sol 輸出價", "US$", None, tkv("IF_PriceOut_Sol"), None, "Derived", TKS, None, None),
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；ServiceNow 不揭露所用模型（與 OpenAI、Anthropic 等合作，細節未揭露）", "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 為組合價的 0.10 倍（route 案，Sens 有）、全 Sol 為 1.96 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間", None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 為組合價的 0.10 倍（route 案，Sens 有）、全 Sol 為 1.96 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間", None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 為組合價的 0.10 倍（route 案，Sens 有）、全 Sol 為 1.96 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間", None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與任務售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到任務售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度；1＝任務售價乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌（未計價）AI 推論成本占營收（FY2026；已含於近四季成本率）", "%", 0.005, 0.015, 0.03, "Assumed", "10-Q：訂閱毛利率 Q3 74%（去年同期 80%），成本增加來自併購無形資產攤銷、第三方雲端成本 +79 百萬（Q3 對去年同期）、資料中心折舊 +56 百萬；AI 推論未單列（未找到）", "Pro Plus 等席位加價方案內含的 AI 推論成本未揭露", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 1.0, "Assumed", "『agentic 用量年增逾 13 倍』（Interested-party）為上界參照；基期未載", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；比率基準持平於近四季，有歷史規模經濟證據者依工作單 G3.1 延伸）"),
    ("ng_cogs", "非 GAAP 營業成本率（營收 − 公司非 GAAP 毛利；含內嵌 AI 推論）", "%", None, "=h_ngcogs_ltm/h_rev_ltm", 0.2336, "Derived", "近四季＝Q4 2025＋9M 2026（Hist 頁）", "基準全期持平；高案＝毛利下降 2pt（公司預期 2026 訂閱毛利率下降，10-Q）", None),
    ("ng_opex", "非 GAAP 營業費用率（只用於 Q4 2026 單季；FY2027 起改依增量利益率 inc_m）", "%", None, "=h_ngopx_ltm/h_rev_ltm", None, "Derived", "近四季（Hist 頁）", "Q4 為單季預測，持平於近四季", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量）：FY2027 起", "%", 0.307, 0.3501, 0.385, "Derived",
     "FY2024 到最近四季（截至 2026-09-30）的斜率：非 GAAP 營業利益（4,811 − 3,254）÷ 營收（15,431 − 10,984）＝35.0%；https://www.sec.gov/Archives/edgar/data/1373715/000137371526000092/erq3fy26.htm 與 10-K FY2025。低案＝9M26 對 9M25 實績 30.7%；高案＝FY2023–FY2025 斜率 38.5%",
     "2026-12-24 第二輪改值：第一輪寫的期間是 FY2024 到最近四季，實際卻是 FY2025 實績對 FY2026 指引的 32.6%；改照所寫期間計算，兩個斜率同一段期間。含併購稀釋，無法拆分；營業利益＝近四季營業利益＋斜率×營收增量。承重輸入之一", None),
    ("sbc_pct", "股票薪酬占營收（只用於 Q4 2026 單季；FY2027 起改依增量 sbc_inc）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "近四季現金流量表 SBC ÷ 營收（Hist 頁）", "Q4 為單季預測", None),
    ("sbc_inc", "增量股票薪酬率（營收每增 1 美元的 SBC 增量）：FY2027 起", "%", 0.0815, 0.1298, 0.171, "Derived", "FY2024 到最近四季（截至 2026-09-30）的斜率：股票薪酬（2,323 − 1,746）÷ 營收（15,431 − 10,984）＝13.0%；https://www.sec.gov/Archives/edgar/data/1373715/000137371526000096/now-20260930.htm（10-Q 現金流量表）與 10-K FY2025。低案＝FY2023–FY2025 斜率 8.15%；高案＝9M26 對 9M25 斜率 17.1%", "2026-12-24 第二輪改值：第一輪的 15.05% 是最近四季股票薪酬占營收的平均，不是斜率；占比持平另列 Sens。含併購留任獎酬，無法拆分。DCF 不加回 SBC", None),
    ("am_q4", "Q4 2026 購入無形資產攤銷（10-Q 預估未來攤銷表）", "US$M", None, 197.0, None, "Verified", Q3Q + " 商譽與無形資產附註：2026 年剩餘 197、2027 783、2028 730、2029 702、2030 649、其後 533", "已交割併購（Moveworks 2025-12-15、Veza 2026-03-02、Armis 2026-04-20）的攤銷；未交割併購依 G10 不入", None),
    ("am_27", "FY2027 購入無形資產攤銷", "US$M", None, 783.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_28", "FY2028 購入無形資產攤銷", "US$M", None, 730.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_29", "FY2029 購入無形資產攤銷", "US$M", None, 702.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_30", "FY2030 購入無形資產攤銷", "US$M", None, 649.0, None, "Verified", Q3Q + " 同上", None, None),
    ("am_31", "FY2031 購入無形資產攤銷（2030 年後合計 533 的分配）", "US$M", None, 350.0, None, "Assumed", Q3Q + " 同上：2030 年後合計 533；年別分配未揭露", "FY2031 與 FY2032 合計＝533（未再有攤銷）。區間：合計 533 為 Verified，只有年別分配未揭露；兩鍵須同動，故 Sens 以成對案（均分 266.5／266.5；全放 FY2031 533／0）取代單鍵低／高", None),
    ("am_32", "FY2032 購入無形資產攤銷（2030 年後合計 533 的分配）", "US$M", None, 183.0, None, "Assumed", Q3Q + " 同上", "FY2031＋FY2032＝533。區間見 am_31（成對案，Sens 有）", None),
    ("oadj_pct", "非 GAAP 調節其他項（併購與整合費用、資遣等；不含 SBC 與購入無形資產攤銷）占營收：FY2027 起", "%", 0.0, 0.005, 0.029, "Assumed", Q3PR + "：9M26 併購相關費用 153、資遣 167（10-Q：2026 年員工優化計畫預期於 2026 年大致完成）；近四季合計 443＝營收 2.9%（高案＝持平）", "FY2027 起基準 0.5%：一次性事項不持平延伸（有證據顯示集中在 2025Q4–2026）", None),
    ("restr_q4", "Q4 2026 併購整合費用與資遣（GAAP 一次性；不含攤銷）", "US$M", 35, 107, 150, "Assumed", Q3PR + "：9M26 併購相關 153＋資遣 167＝320，平均每季 107（Derived）；Q3 為 35＋87＝122", "Q4 實際金額未揭露；以近三季平均為基準", None),
    ("ps_pct", "專業服務與其他營收 ÷ 訂閱營收", "%", 0.025, "=h_ps_ltm/h_sub_ltm", 0.032, "Derived", "近四季（Hist 頁）", "全期持平", None),
    ("dep_pct", "折舊與其他攤銷（不含購入無形資產攤銷）占營收", "%", 0.038, "=(h_da_ltm-h_am_ltm)/h_rev_ltm", 0.058, "Derived", "近四季 D&A（現金流量表）扣購入無形資產攤銷（Q4'25 41、9M26 494；10-Q／新聞稿）", "近四季比率持平；低案＝近四季資本支出率", None),
    ("cx_pct", "資本支出占營收", "%", 584 / 15431, 0.05, 0.065, "Assumed", "近四季資本支出 584（占營收 3.8%，公司稱 2026 年下調資本支出，Interested-party）；FY2023–FY2025 為 7.7%／7.8%／6.5%；基準取兩者之間 5.0%", "低案＝近四季持平；高案＝FY2025 比率；DCF 終值年資本支出（5.0%）略高於折舊（約 4.8%）以符合成長中資產基礎", None),
    ("nwc_k", "營運資金流入 ÷ 營收增量（全年；遞延營收與應收等）", "x", 0.0, "=AVERAGE(h_nwc_24/(h_rev_24-h_rev_23),h_nwc_25/(h_rev_25-h_rev_24),h_nwc_ltm/(h_rev_ltm-h_rev_ltm1_ltm))", 527 / 2294, "Derived", "FY2024、FY2025、近四季三個比率的平均（營運資金變動＝營業現金流 − 非營運資金項目，現金流量表；Hist 頁）", "比率波動大（6.5%／23.0%／2.5%）；高案＝FY2025 比率；Q4 單季另用季節性比率 nwc_q4r", None),
    ("nwc_q4r", "Q4 單季營運資金流入 ÷ Q4 營收（季節性：第四季收款旺季）", "%", 0.30, "=(h_nwc_25-h_nwc_9m25)/h_rev_q425", 0.40, "Derived", "FY2025 營運資金流入 527 減 9M25 −797＝Q4'25 1,324（Hist 頁）÷ Q4'25 營收 3,568＝37.1%", "9M26 營運資金為 −1,254（9M25 為 −797），收款季節性集中於第四季；低案 30%", None),
    ("int_y", "現金與投資收益率", "%", 0.025, 0.039, 0.045, "Assumed", "Q3 2026 利息收入 69 年化 276 ÷ 期末現金與有價證券 6,961＝4.0%（Derived）", "收益率由利息收入年化÷期末現金投資粗估，標 Assumed", None),
    ("bb_pct", "回購占自由現金流比例（FY2027 起）", "%", 0.2, 0.5, 0.8, "Assumed", "FY2025 回購 1,840 對 CFO−資本支出 4,576＝40%；9M26 2,225 對 2,750＝81%（Derived）", "不影響 DCF（FCFF），只影響每股盈餘與期末現金", None),
    (SEC, "E. 公司指引、賣方共識與其他對照（只作對照，不進模型）"),
    ("g_sub_q4", "指引 Q4 2026 訂閱營收（中點）", "US$M", None, 4250.0, None, "Interested-party", Q3PR + "：4,245–4,255", NOTM, CO),
    ("g_ngm_q4", "指引 Q4 2026 非 GAAP 營業利益率", "%", None, 0.32, None, "Interested-party", Q3PR + "：32%", NOTM, CO),
    ("g_sub26", "指引 FY2026 訂閱營收（中點）", "US$M", None, 15785.0, None, "Interested-party", Q3PR + "：15,780–15,790", NOTM, CO),
    ("g_ngm26", "指引 FY2026 非 GAAP 營業利益率", "%", None, 0.315, None, "Interested-party", Q3PR + "：31.5%", NOTM, CO),
    ("g_fcfm26", "指引 FY2026 非 GAAP 自由現金流率", "%", None, 0.36, None, "Interested-party", Q3PR + "：36%（較前次上調 1 個百分點）", NOTM, CO),
    ("g_fcfadd9m", "公司非 GAAP 自由現金流：加回併購相關成本（2026 前三季）", "US$M", None, 371.0, None, "Interested-party", Q3PR + " 非 GAAP 自由現金流調節表（數字由派工單轉達自該調節表；本版未重新取得原表）", "公司非 GAAP 自由現金流＝營業現金流 − 資本支出，再加回併購相關成本；模型自由現金流未加回，口徑差異見 Recon 第 1 節；Q4 加回額與全年加回額未揭露", CO),
    ("g_crpo_q4", "指引 Q4 2026 cRPO 年增（GAAP）", "%", None, 0.185, None, "Interested-party", Q3PR + "：18.5%", NOTM, CO),
    ("c_tp", "賣方平均目標價（49 位；Strong Buy）", "US$", None, 154.88, None, "Interested-party", SAS + "：average price target $154.88（49 analysts）", NOTM + "；日期為頁面檢查日 2026-11-28，各家目標價更新日不一", SELL),
    ("c_date", "共識資料日", "日期", None, D(2026, 11, 28), None, "Verified", "StockAnalysis 頁面檢查日", NOTM, None),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "每年被 AI 代理取代的席位占比", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_tg", "FY2027 計價任務數年增", "%", ("tg_A", "tg_B", "tg_C")),
    ("scn_dp", "每任務單價年變動", "%", ("dp_A", "dp_B", "dp_C")),
    ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC")),
]

# ───────── Hist ─────────
# 欄：C FY2023, D FY2024, E FY2025, F 9M25, G 9M26, H Q4'25, I LTM(Q4'25+9M26), J Q1'26, K Q2'26, L Q3'26
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
HSUF = ["23", "24", "25", "9m25", "9m26", "q425", "ltm", "q126", "q226", "q326"]
HLAB = ["FY2023", "FY2024", "FY2025", "9M25", "9M26", "Q4'25", "近四季（Q4'25＋9M26）", "Q1'26", "Q2'26", "Q3'26"]
N = None
# (鍵, 項目, [FY23, FY24, FY25, 9M25, 9M26, Q4'25, (LTM), Q1'26, Q2'26, Q3'26], 標記)
HIST = [
    ("sub", "訂閱營收", [8680, 10646, 12883, 9417, 11536, 3466, "sum", 3671, 3877, 3988], "Verified"),
    ("ps", "專業服務與其他營收", [291, 338, 395, 293, 327, 102, "sum", 99, 110, 118], "Verified"),
    ("rev", "營收合計", [8971, 10984, 13278, 9710, 11863, 3568, "sum", 3770, 3987, 4106], "Verified"),
    ("cogs", "營業成本（GAAP）", [1921, 2287, 2983, 2149, 3320, 834, "sum", 940, 1169, 1211], "Verified"),
    ("oi", "營業利益（GAAP）", [762, 1364, 1824, 1381, 1050, 443, "sum", 503, 162, 385], "Verified"),
    ("pt", "稅前利益", [1008, 1738, 2261, 1720, 1481, 541, N, N, N, 370], "Verified"),
    ("tx", "所得稅費用（FY2023 為利益）", [-723, 313, 513, 373, 437, 140, N, N, N, 93], "Verified"),
    ("ni", "稅後淨利（GAAP）", [1731, 1425, 1748, 1347, 1044, 401, "sum", 469, 298, 277], "Verified"),
    ("eps", "EPS 稀釋（GAAP；US$，分割後）", [1.68, 1.37, 1.67, 1.29, 1.01, 0.38, N, N, 0.29, 0.27], "Verified"),
    ("dsh", "稀釋加權股數（百萬股，分割後）", [1027.953, 1042.113, 1046.691, 1047, 1039, 1047, N, N, 1034, 1043], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [1604, 1746, 1955, 1461, 1829, 494, "sum", N, N, 630], "Verified"),
    ("da", "折舊與攤銷（含購入無形資產攤銷）", [562, 564, 738, 526, 1055, 212, "sum", 258, 407, 390], "Verified"),
    ("am", "購入無形資產攤銷（非 GAAP 調節項）", [N, N, 120, N, 494, 41, "sum", N, N, 198], "Verified"),
    ("ppe", "購置不動產與設備", [694, 852, 868, 630, 346, 238, "sum", 141, 114, 91], "Verified"),
    ("capsw", "購置其他無形資產（現金流量表；無資本化軟體單列）", [3, 40, 43, 43, 0, 0, "sum", 0, 0, 0], "Verified"),
    ("cfo", "營業現金流", [3398, 4267, 5444, 3206, 3096, 2238, "sum", 1670, 587, 839], "Verified"),
    ("ngoi", "營業利益（非 GAAP）", [2489, 3254, 4149, 3048, 3710, 1101, "sum", 1199, 1173, 1338], "Interested-party"),
    ("ngcogs", "非 GAAP 營業成本（營收 − 公司非 GAAP 毛利）", [N, N, 2517, N, 2593, 703, "sum", 782, 880, 931], "Interested-party"),
    ("ngopx", "非 GAAP 營業費用（公司非 GAAP 毛利 − 非 GAAP 營業利益）", [N, N, N, N, 5560, 1764, "sum", 1789, 1934, 1837], "Interested-party"),
    ("ngeps", "非 GAAP 稀釋 EPS（US$，分割後）", [N, N, 3.51, 2.57, 2.87, 0.92, N, N, 0.90, 1.00], "Interested-party"),
    ("nwc", "營運資金變動合計（營業現金流 − 非營運資金項目；現金流量表六項）", [N, 131, 527, -797, -1254, N, "=E{r}+G{r}-F{r}", N, N, N], "Derived"),
    ("crpo", "cRPO（期末，百萬美元）", [N, N, 12850, N, N, 12850, N, N, 13200, 13650], "Interested-party"),
    ("rpo", "RPO（期末，百萬美元）", [N, N, 28200, N, N, 28200, N, N, 29000, 29700], "Interested-party"),
    ("c5m", "年化合約價值（ACV）超過 500 萬美元的客戶數（期末）", [N, N, 603, N, N, 603, N, N, 658, 680], "Interested-party"),
    ("intinc", "利息收入", [302, 419, 451, 346, 227, 105, N, N, N, 69], "Verified"),
    ("cashinv", "現金＋短期與長期有價證券（期末）", [N, 9873, 10055, N, N, 10055, N, N, N, 6961], "Verified"),
    ("rev_q424", "Q4 2024 營收（近四季前一年同期增量用）", [N, 2957, N, N, N, N, N, N, N, N], "Verified"),
    ("rev_ltm1", "近四季前一年同期營收（Q4'24＋9M25；增量用）", [N, N, N, N, N, N, "=F{rev}+D{rev_q424}", N, N, N], "Derived"),
    ("emp", "全職員工（期末）", [N, N, 29187, N, N, N, N, N, N, N], "Verified"),
]
