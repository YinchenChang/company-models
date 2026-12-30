# Veeva Systems（VEEV）個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_veeva.py 匯入。
# 金額 US$M；股數百萬股；每股 US$。會計年度截止 1 月 31 日（FY2027＝2026-02-01 至 2027-01-31）；評價日 2026-10-31（Q3 FY2027 季底）。
# 所有數字的逐列出處見 data/facts_veeva.csv（facts_veeva.py 產生）。寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。
import csv
import datetime as dt
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
D = dt.datetime
SEC = "#"
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.5.json"), encoding="utf-8"))
TKS = "data/tokenomics_snapshot_v22.5.json（Tokenomics v22.5 快照，commit 2750785；工作單 G2.1：無 token 揭露時以快照為 Analogy）"

# ───────── 市場輸入（工作單 G14）：讀資料檔，不寫死；換價時只換資料檔 ─────────
_SA = os.path.dirname(HERE)                                   # software_ai/
import importlib.util as _ilu
_ps = _ilu.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py"))
PX = _ilu.module_from_spec(_ps); _ps.loader.exec_module(PX)
PXD = PX.DATE                                                  # 每週換價：讀 software_ai/data/px 下最新一份收盤檔（2026-12-21 接上）
CLOSES = f"software_ai/data/px/closes_{PXD}.csv"
_w = PX.close("VEEV")
PXC = {"close": _w["close"], "date": _w["date"], "source": f"{CLOSES}（{_w['source']}；代號 VEEV）"}
PXR = {"value": 0.0498, "date": "2026-12-18", "source": "美國財政部 Daily Treasury Par Yield Curve Rates（home.treasury.gov，10 Yr 欄）：2026-12-18 為 4.98%（12-17 4.99%、12-16 4.90%）", "tag": "Verified"}
PPF = f"peer_ps_{PXD}_veeva.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["veeva"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["veeva"]["own_ps"]
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "veeva.json"), encoding="utf-8"))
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


E = "https://www.sec.gov/Archives/edgar/data/1393052/"
K26 = E + "000139305226000014/veev-20260131.htm（10-K FY2026）"
Q3Q = E + "000139305226000050/veev-20261031.htm（10-Q Q3 FY2027）"
Q3PR = E + "000139305226000046/veev-20261031xex991.htm（8-K 附件 99.1 Q3 FY2027 新聞稿，2026-12-03）"
Q2PR = E + "000139305226000032/veev-20260731xex991.htm（8-K 附件 99.1 Q2 FY2027 新聞稿，2026-08-26）"
Q1PR = E + "000139305226000022/veev-20260430xex991.htm（8-K 附件 99.1 Q1 FY2027 新聞稿，2026-06-03）"
Q4PR = E + "000139305226000007/veev-20260131q426xex991.htm（8-K 附件 99.1 Q4／FY2026 新聞稿，2026-03-04）"
Q4PR25 = E + "000139305225000006/veev-20250131q425xex991.htm（8-K 附件 99.1 Q4／FY2025 新聞稿，2025-03-05）"
Q4PR24 = E + "000139305224000008/veev-2024131q424xex991.htm（8-K 附件 99.1 Q4／FY2024 新聞稿，2024-02-29）"
IDAY = E + "000139305226000039/a2026veevainvestordayexv.htm（8-K 附件 99.1 投資人日，2026-11-05）"
SAS = "https://stockanalysis.com/stocks/veev/statistics/（頁面更新 2026-11-29；價格 2026-11-27 收盤）"
YHS = "https://finance.yahoo.com/quote/VEEV/key-statistics/（頁面價格 2026-12-18 收盤 270.53）"
VEND = "資料商整理值，非法定文件；口徑未核"
CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
RELJ = "software_ai/data/relmult_hist/out/veeva.json"
PSJ = f"software_ai/data/relmult_hist/out/{PPF}"
PPS = lambda t: PSJ + f"：peers.{t}（市值＝收盤×股數，÷最新 TTM 營收；逐列來源見 data/relmult_hist/peer_ps.d/{PXD}/veeva.csv）"
PSN = "分母＝最新 TTM 營收；租賃處理未核"
EXRNG = "區間豁免：每任務成本乘數，量級不確定性由 ctx_m（2／6／20，10 倍）與 tk_pscale（0.5／1／2，4 倍）涵蓋，單獨再加區間會重複計算"
MIXRNG = "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 為組合價的 0.10 倍（route 案，Sens 有）、全 Sol 為 1.96 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間"

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-10-31；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績為 2026-12-03 公布的 Q3 FY2027）", "日期", None, PXDATE, None, "Derived", f"{CLOSES} 價格日；β 與賣方共識為頁面值（只作承重區間或對照）", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{CLOSES}（代號 VEEV）價格日", "全批統一現價日（工作單 G14）", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 10, 31), None, "Verified", Q3Q + " 資產負債表日", "Q4 FY2027 財報預計 2027-03 上旬", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", PXC["source"], "對照：Yahoo 統計頁同日收盤 270.53（Derived 對照）", None),
    ("sh_basic", "流通股數（10-Q 附註 10：2026-10-31）", "百萬股", None, 163.717, None, "Verified", Q3Q + " 附註 10：『As of October 31, 2026, we had 163,717,201 shares of common stock outstanding』；封面 2026-12-01 為 163,769,007", "與現金同日（10-31）；Q3 回購 0.298 百萬股、均價 233.75（10-Q）", None),
    ("rsu_dil", "未歸屬 RSU（2026-10-31）", "百萬股", None, 3.367, None, "Verified", Q3Q + " 附註 10 RSU 表：Balance at October 31, 2026 3,367,464（加權授予日公允價值 176.69）；未認列成本 4.89 億美元（約 2.7 年）", "時間型 RSU 全數計入評價股數（DCF 標準規格第 3 節）；2026-04 起長期激勵改為四年懸崖歸屬 RSU", None),
    ("prsu", "績效型股權（未見另列）：不進基準股數", "百萬股", None, 0.0, None, "Verified", Q3Q + " 附註 10：只列選擇權與 RSU 兩表，未見績效型股權另列（未找到）", "無績效型股權資料", None),
    ("forfeit", "RSU 預期沒收率", "%", 0.0, 0.0, 0.10, "Assumed", Q3Q + " 附註 10：9M 沒收 0.202 百萬（期初 0.890、授予 4.024）", "基準 0 為保守；高案 10%", None),
    ("opt_n", "選擇權流通數（2026-10-31）", "百萬股", None, 12.819, None, "Verified", Q3Q + " 附註 10 選擇權表：Options outstanding at October 31, 2026 12,819,487（其中已既得 7,600,390，履約價 150.82）", "全數以庫藏股法計入（含未既得；已既得與預期既得合計即 12.819 百萬）", None),
    ("opt_k", "選擇權加權平均履約價", "US$", None, 178.82, None, "Verified", Q3Q + " 附註 10 選擇權表：weighted average exercise price 178.82", "整批加權履約價（價內程度以整批平均近似）", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, "=MAX(0,opt_n*(1-opt_k/px))", None, "Derived", "庫藏股法（opt_n、opt_k、現價）", "現價下約 4.3 百萬股", None),
    ("sh_wd", "對照：最近一期稀釋加權股數（Q3 FY2027，三個月；GAAP）", "百萬股", None, 167.650, None, "Verified", Q3PR + " 損益表：Weighted-average shares diluted 167,650 千股（上年同季 168,935）", "與評價股數（流通 163.717＋RSU 3.367＋選擇權庫藏股淨增）差距見 Val；差距超過 1% 時以 Sens 一案呈現", None),
    ("sh_alt", "股數口徑切換（0＝流通股＋RSU 全額＋選擇權庫藏股法；1＝最近一期稀釋加權股數；只用於敏感度）", "0／1", 0, 0, 1, "Assumed", "DCF 標準規格 3a：差距超過 1% 時放一個 Sens 案", "基準用現行規則；高案＝稀釋加權股數", None),
    ("cash_0", "現金、現金等價物與短期投資（2026-10-31）", "US$M", None, 7727.203, None, "Verified", Q3PR + " 資產負債表：現金 1,869.028＋短期投資 5,858.175＝7,727.203", "無債務；Ostro（2026-03 併購，淨現金支出 81.8）已在報表內", None),
    ("acq_cash", "（保留列）評價日後併購現金：未見", "US$M", None, 0.0, None, "Verified", Q3Q + " 後續事項：未見評價日後交割的併購（未找到）", "本公司無評價日後併購；保留列使樣板公式不變", None),
    ("strat_inv", "非流通權益投資帳面值", "US$M", 0.0, 0.0, 51.798, "Assumed", Q3Q + " 資產負債表與附註：未見非流通權益投資單列（其他長期資產 54.107 含受限現金 2.309，其餘 51.798 未拆分，未找到）", "以 0 計（保守）；高＝其他長期資產扣受限現金後的 51.798 全數視為非流通權益投資（上限）；v0.1 核對後由 Verified 改 Assumed：0 是假設，不是查到的值", None),
    ("debt_0", "債務本金（2026-10-31）", "US$M", None, 0.0, None, "Verified", Q3PR + " 資產負債表：無借款科目；10-Q 流動性一節『financed our operations primarily through cash generated from operations』", "營業租賃負債 148.0（16.0＋131.9）不計（工作單 G2.5）", None),
    ("kd_pre", "稅前債務成本（無債務；權重 0）", "%", None, 0.0, None, "Verified", "無債務（同上）", "債務權重 0，不影響 WACC", None),
    ("sh_eps0", "Q4 FY2027 稀釋加權股數（EPS 用）", "百萬股", None, 167.7, None, "Derived", Q3PR + "：Q3 稀釋加權 167.650、基本加權 162.661；Q4 假設與 Q3 持平", "影響每股盈餘對照，不進 DCF", None),
    ("bb_q4", "Q4 FY2027 回購金額", "US$M", 0, 100, 400, "Assumed", Q3Q + " 附註 10：Q3 回購 69.6（0.298 百萬股、均價 233.75）、9M 536.4；授權餘額 13 億美元（2026-01 授權 20 億、兩年期）", "介於 Q3 實績與授權餘額的分攤之間", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], PXR["source"], "與股價日同日；共用檔 market_params_20261218.json 的 rf.US 仍為 2026-12-02 的 5.08%，本模型不用", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", "同上", "供逾期核對（Recon）", None),
    ("beta_sa", "原始 β：StockAnalysis（5 年）", "x", None, 0.88, None, "Verified", SAS, "未載報酬頻率", None),
    ("beta_yh", "原始 β：Yahoo Finance（5 年月報酬）", "x", None, 0.92, None, "Verified", YHS, "Beta (5Y Monthly)", None),
    ("blume_a", "Blume 調整權重", "x", None, 0.67, None, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", 0.63, "=AVERAGE(blume_a*beta_sa+1-blume_a,blume_a*beta_yh+1-blume_a)", 1.23, "Derived", "兩來源 Blume 調整後平均；低／高＝基準 ∓ 0.3（Analogy）", "專案自算產業 β 表（docs/plan/自算產業β_20261105.md）沒有軟體組，照軟體樣板（Workday）取兩資料商 β 的 Blume 平均；區間比照該表『β ± 0.3』規則；Sens 有低／高兩案（工作單 G12 第 2 條）", None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("tax", "稅率（NOPAT 與損益）", "%", 0.19, 0.21, 0.25, "Assumed", Q3Q + "：有效稅率 Q3 FY2027 19.1%（上年 24.5%）、9M 21.9%（上年 24.2%），下降主因 OBBBA 的 FDDEI 扣除；" + Q3PR + "：管理層非 GAAP 估計年稅率 21.0%（Interested-party）", "基準 21%（與 9M 實績及非 GAAP 估計一致）；低＝Q3 實績、高＝FY2026 前水準", None),
    ("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格 v1.0 第 3 節：預設 3%（2–4%）", None, None),
    ("ronic_sp", "永續期 RONIC 相對 WACC 的差", "%", 0, 0, 0.05, "Assumed", "個股 DCF 標準規格：預設 RONIC＝WACC", None, None),
    ("mid", "期中慣例：年度現金流距期初", "年", None, 0.5, None, "Derived", "個股 DCF 標準規格", None, None),
    ("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "個股 DCF 標準規格：預設 25／50／25", "三權重須同動；以 Sens 的三情境單獨讀數（Val 情境加權目標價列）呈現", None),
    ("tp_wB", "情境權重 B", "%", None, 0.5, None, "Assumed", "同上", "同上", None),
    ("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", "同上", None),
    ("w_dcf", "目標價中 DCF 的權重（其餘＝Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設 DCF 50%＋Comparable 50%", None, None),
    ("t_tgt", "折現期間：評價日 → 目標時點", "年", None, "=(tp_date-val_date)/365", None, "Derived", "(tp_date − val_date) ÷ 365", None, None),
    ("t_hold", "持有期間：股價基準日 → 目標時點", "年", None, "=(tp_date-px_date)/365", None, "Derived", "(tp_date − px_date) ÷ 365", None, None),
    ("wacc_adj", "WACC 調整（只用於敏感度；基準 0）", "%", -0.01, 0.0, 0.01, "Assumed", "個股 DCF 標準規格第 4 節：WACC ±1pt", None, None),
    ("tv_alt", "終值方法開關（0＝NOPAT 價值驅動式；1＝FCFF×(1+g) 替代法）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 4 節", "只用於敏感度", None),
    ("sbc_ab", "DCF 是否加回股票薪酬（0＝不加回；1＝加回）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 1 節：預設不加回", "只用於敏感度", None),
    ("psp_crm", "同業 P/S：Salesforce（美國 GAAP；CRM 直接競爭）（價格日 " + PPD + "）", "x", None, PEER["CRM"], None, "Derived", PPS("CRM"), PSN, None),
    ("psp_iqv", "同業 P/S：IQVIA（美國 GAAP；生技醫藥資料與商業軟體競爭，營收以 CRO 服務為主）（價格日 " + PPD + "）", "x", None, PEER["IQV"], None, "Derived", PPS("IQV"), PSN + "；IQVIA 營收以臨床研究服務為主，P/S 結構性偏低", None),
    ("psp_wday", "同業 P/S：Workday（美國 GAAP；按席位企業 SaaS、一月底年度）（價格日 " + PPD + "）", "x", None, PEER["WDAY"], None, "Derived", PPS("WDAY"), PSN, None),
    ("psp_now", "同業 P/S：ServiceNow（美國 GAAP；工作流平台）（價格日 " + PPD + "）", "x", None, PEER["NOW"], None, "Derived", PPS("NOW"), PSN, None),
    ("psp_tri", "同業 P/S：Thomson Reuters（美國 GAAP；垂直專業資訊）（價格日 " + PPD + "）", "x", None, PEER["TRI"], None, "Derived", PPS("TRI"), PSN, None),
    ("psp_relx", "同業 P/S：RELX（美元 ADR；IFRS；垂直專業資訊）（價格日 " + PPD + "）", "x", None, PEER["RELX"], None, "Derived", PPS("RELX"), "IFRS；TTM 營收至 2026-06（半年報），落後一季", None),
    ("psp_wkl", "同業 P/S：Wolters Kluwer（歐元；IFRS；醫療與合規資訊）（價格日 2026-12-17，逾期）", "x", None, PEER["WKL"], None, "Derived", PPS("WKL"), "IFRS；歐元計價（價格與營收同幣別）；價格日 2026-12-17 標逾期；TTM 至 2026-06", None),
    ("psp_vrsk", "同業 P/S：Verisk（美國 GAAP；受監管產業資料）（價格日 " + PPD + "）", "x", None, PEER["VRSK"], None, "Derived", PPS("VRSK"), PSN, None),
    ("ps_peer", "同業中位 P/S（" + str(PP_N) + " 家；價格日 " + PPD + "）", "x", None, "=MEDIAN(psp_crm,psp_iqv,psp_wday,psp_now,psp_tri,psp_relx,psp_wkl,psp_vrsk)", None, "Derived", PSJ + f"：groups.all.peer_median_ps＝{PP['peer_median_ps']:.4f}（n_peers {PP_N}；n_stale {PP['n_stale']}）", f"Comparable 主腿；{PP_N} 家同業中位；逾期同業 {PP['n_stale']} 家（{PP_STALE}）；名單在看結果前定好，理由見 README「同業」", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, dt.datetime(2026, 12, 17), None, "Verified", PSJ + f"（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + f"；僅 {PP['db_last_quarter']['n_peers']} 家同業有該季資料，Sens 對照案）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", PSJ + f"：groups.all.db_last_quarter.median（n_peers {PP['db_last_quarter']['n_peers']}）", "只供 Sens 對照案；不進主模型", None),
    ("veev_ps_now", "VEEV 現價日 P/S（市值÷近四季營收；" + PPD + "）", "x", None, PP_OWN, None, "Derived", PSJ + "：own_ps", "只供對照；不進主模型", None),
    ("rel_ps_now", "VEEV 現行 P/S 相對值（現價日 VEEV ÷ 同業中位）", "x", None, "=veev_ps_now/ps_peer", None, "Derived", "veev_ps_now ÷ ps_peer", "只供對照；不進主模型", None),
    # 2026-12-24：成長比兩邊同為未來 12 個月（規格第 5 節第 4 條）。同業 8 家與 Comparable 名單相同；來源與本庫 Workday、SAP 模型相同（同一資料商的共識頁）
    ("pg_crm", "同業未來 12 個月營收年增：Salesforce FY2028E（2028-01 止）", "%", None, 0.091, None, "Derived", "https://stockanalysis.com/stocks/crm/forecast/（賣方共識營收年增），頁面 2026-12-15；與本庫 Workday、SAP 模型同一來源", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_iqv", "同業未來 12 個月營收年增：IQVIA 2027E（曆年）", "%", None, 0.0606, None, "Derived", "https://stockanalysis.com/stocks/iqv/forecast/（賣方共識營收年增），頁面 2026-10-20：18.47B 對 17.42B", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_wday", "同業未來 12 個月營收年增：Workday FY2028E（2028-01 止）", "%", None, 0.1044, None, "Derived", "https://stockanalysis.com/stocks/wday/forecast/（賣方共識營收年增），頁面 2026-10-16；與本庫 SAP 模型同一來源", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "%", None, 0.1869, None, "Derived", "https://stockanalysis.com/stocks/now/forecast/（賣方共識營收年增），頁面 2026-02（較舊；高於中位很多，更新不影響中位）；與本庫 Workday、SAP 模型同一來源", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_tri", "同業未來 12 個月營收年增：Thomson Reuters 2027E（曆年）", "%", None, 0.0749, None, "Derived", "https://stockanalysis.com/stocks/tri/forecast/（賣方共識營收年增），頁面 2026-10-20：8.71B 對 8.10B", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_relx", "同業未來 12 個月營收年增：RELX 2027E（曆年；英鎊）", "%", None, 0.0669, None, "Derived", "https://stockanalysis.com/stocks/relx/forecast/（賣方共識營收年增），頁面 2026-11-25：10.73B 對 10.06B 英鎊", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_wkl", "同業未來 12 個月營收年增：Wolters Kluwer 2027E（曆年；歐元）", "%", None, 0.0578, None, "Derived", "https://stockanalysis.com/quote/ams/WKL/forecast/（賣方共識營收年增），頁面 2026-10-20：6.64B 對 6.28B 歐元", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_vrsk", "同業未來 12 個月營收年增：Verisk 2027E（曆年）", "%", None, 0.0675, None, "Derived", "https://stockanalysis.com/stocks/vrsk/forecast/（賣方共識營收年增），頁面 2026-10-15：3.44B 對 3.22B", "賣方共識為 Interested-party 性質；資料商整理值，口徑未核；以報表幣別計", None),
    ("pg_med", "同業中位：未來 12 個月營收年增（八家）", "%", None, "=MEDIAN(pg_crm,pg_iqv,pg_wday,pg_now,pg_tri,pg_relx,pg_wkl,pg_vrsk)", None, "Derived", "pg_* 八列中位", "成長比的分母", None),
    ("pg_med6", "同業中位：未來 12 個月營收年增（只算有季報成長資料的六家；對照）", "%", None, "=MEDIAN(pg_crm,pg_iqv,pg_wday,pg_now,pg_tri,pg_vrsk)", None, "Derived", "pg_* 扣除 RELX、Wolters Kluwer", "PSG 歷史中位只算得到這六家（RELX、WKL 只出半年報）；分母也只用這六家的對照案，見 Val 頁與 Sens", None),
    ("g_own", "VEEV 未來 12 個月營收年增（本模型情境 B：FY2027、FY2028 依日數加權）", "%", None, "=((DATE(2027,1,31)-(tp_date-365))*PL!F{GB}+(tp_date-DATE(2027,1,31))*PL!G{GB})/365", None, "Derived", "PL 頁情境 B 營收年增 × 目標時點前 12 個月落在兩個年度的日數", "與 DCF 用同一條營收路徑", None),
    ("rm_psgh", "PSG 相對值歷史中位（近 20 季）", "x", None, RM["psg_stats"]["median"], None, "Derived", RELJ + f"：psg_stats.median（{RM['psg_stats']['n']} 個有效點）", None, None),
    ("rm_psgn", "PSG 讀數（PSG 歷史中位 × 未來 12 個月成長比）", "x", None, "=rm_psgh*g_own/pg_med", None, "Derived", "rm_psgh × g_own ÷ pg_med", "成長比兩邊都用未來 12 個月", None),
    ("rel_ttm", "相對倍數係數：成長比兩邊改用過去四季（對照；不進主模型）", "x", None, "=SQRT(rm_ps*rm_psg)", None, "Derived", RELJ + f"：{GR['quarter']} 季末 VEEV {GR['company_g']:.1%}、同業中位 {GR['peer_median_g']:.1%}（{GR['n_peers']} 家），成長比 {GR['value']:.3f}", "2026-12-24 前的基準口徑；評等可能與基準不同，見 Val 頁對照列", None),
    ("rel_mult", "相對倍數係數（VEEV 對同業中位：P/S 歷史讀數與未來 12 個月 PSG 讀數的幾何平均）", "x", RM["ps_stats"]["min"], "=SQRT(rm_ps*rm_psgn)", RM["ps_stats"]["max"], "Derived",
     RELJ + f"（方法 {RM_METHOD}，生成日 {RM_GEN}）：SQRT(ps_only × PSG 歷史中位 × 未來 12 個月成長比)；低／高＝ps_stats 最低／最高；同業 {len(RM['peers'])} 家",
     "兩讀數差距大於 30%：P/S 讀數反映過去的溢價；未來一年 Veeva 的預估成長約為同業中位的兩倍，高於歷史上的差距，所以 PSG 讀數較高", None),
    ("rm_lo", "相對倍數下限：VEEV 對同業 P/S 相對值近 20 季最低", "x", None, RM["ps_stats"]["min"], None, "Derived", RELJ + "：ps_stats.min", "v0.2：相對倍數不得超出自己近 20 季實際出現過的範圍", None),
    ("rm_hi", "相對倍數上限：VEEV 對同業 P/S 相對值近 20 季最高", "x", None, RM["ps_stats"]["max"], None, "Derived", RELJ + "：ps_stats.max", "同上", None),
    ("rel_use", "採用的相對倍數（rel_mult 限制在近 20 季高低之間）", "x", None, "=MIN(MAX(rel_mult,rm_lo),rm_hi)", None, "Derived", "rel_mult、rm_lo、rm_hi", "基準值在範圍內，沒有觸發上下限；敏感度低案與高案會被上下限截住", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RM["sens"]["ps_only"], None, "Derived", RELJ + "：sens.ps_only", "只供 Sens 案例；不進主模型", None),
    ("rm_psg", "relmult_hist：psg_only 讀數（PSG 相對值歷史中位數 × 過去四季成長比；對照）", "x", None, RM["sens"]["psg_only"], None, "Derived", RELJ + "：sens.psg_only", "只供 Sens 案例；不進主模型", None),
    (SEC, "C. 命題驅動：商業解決方案（CRM 按席位：業務代表減少的侵蝕＋與 Salesforce 分手後的流失）與 R&D 與品質解決方案（受法規約束的流程與文件）分開推導；AI 代理按訂閱加價 10% 計價（增量）"),
    ("q4_yoy", "Q4 FY2027 訂閱營收年增（相對 Q4 FY2026 的 707.7）", "%", 0.14, 0.155, 0.17, "Assumed", "趨勢：訂閱營收年增 Q1 15.0%、Q2 16.3%、Q3 16.1%（Derived）；低＝較 Q3 減速 2 個百分點；高＝再加速 1 個百分點", "公司只給總營收指引（950–953）；本列與 q4_ps_yoy 合計的 Q4 營收對指引的差距見 Recon（過去三季實績均超過指引上緣約 1–2%）", None),
    ("q4_ps_yoy", "Q4 FY2027 專業服務與其他營收年增（相對 Q4 FY2026 的 128.2）", "%", 0.12, 0.18, 0.24, "Assumed", "趨勢：專業服務年增 Q1 22.9%、Q2 24.1%、Q3 25.2%（Derived；含 Vault CRM 遷移與 Ostro）；Q4 季節性較低", "低／高＝明顯減速／持平於前三季", None),
    ("g_com_28", "FY2028 商業解決方案訂閱年增（不含業務代表減少與 Salesforce 流失；不含 AI 加價）", "%", 0.10, 0.139, 0.15, "Assumed", "v0.2：錨定 Q3 FY2027 實績 13.9%（10-Q，2026-12-04；原 12% 低於最近兩季）；商業解決方案訂閱年增 Q1 10.6%、Q2 13.0%、Q3 13.9%（Derived）；FY2025／FY2026 為 11.0%／13.8%；含 Vault CRM 套件（Campaign Manager、Patient CRM）、資料雲與 Crossix", "承重 Assumed 之一；線性收斂到 FY2033 值", None),
    ("g_com_33", "FY2033 商業解決方案訂閱年增（同上口徑）", "%", 0.05, 0.07, 0.09, "Assumed", "收斂假設；無直接證據", "承重 Assumed 之一", None),
    ("g_rd_28", "FY2028 R&D 與品質解決方案訂閱年增（不含席位侵蝕與 AI 加價）", "%", 0.14, 0.18, 0.20, "Assumed", "v0.2：錨定 Q3 FY2027 實績 18.0%（10-Q，2026-12-04；原 16% 低於近三季任一季）；R&D 與品質訂閱年增 Q1 19.1%、Q2 19.3%、Q3 18.0%（Derived）；FY2025／FY2026 為 30.2%（含會計口徑）／20.9%；臨床（EDC、eTMF、CTMS、RTSM）、安全、品質（LIMS）與法規；IQVIA 採用 eTMF／CTMS 標準化（Interested-party，Q3 新聞稿）", "承重 Assumed 之一", None),
    ("g_rd_33", "FY2033 R&D 與品質解決方案訂閱年增", "%", 0.07, 0.09, 0.12, "Assumed", "收斂假設；無直接證據", "承重 Assumed 之一", None),
    ("crm_sh", "商業解決方案訂閱中按 CRM 使用者席位計價的占比", "%", 0.40, 0.55, 0.70, "Assumed", K26 + "：訂閱營收取決於『the number of end users or other subscription usage metric』；『If a customer adds end users … to an existing order for a CRM application』；CRM 營收占比未揭露（未找到）；商業解決方案另含資料雲（OpenData、Link、Compass）、Crossix 與 PromoMats 等內容產品，不全按席位", "承重 Assumed 之一", None),
    ("repl_A", "情境 A：每年因 AI 而減少的生技醫藥業務代表（CRM 席位）占比（淨）", "%", None, 0.01, None, "Assumed", "情境設定：減少慢", "業務代表減少率 × CRM 席位占比 ＝ 商業訂閱年侵蝕", None),
    ("repl_B", "情境 B：每年因 AI 而減少的生技醫藥業務代表（CRM 席位）占比（淨）", "%", None, 0.03, None, "Assumed", "情境設定：基準；公司未揭露 CRM 席位數與淨留存率（未找到）；商業解決方案訂閱 9M 年增 12.5%（Derived）尚未見席位萎縮", "證據只有間接；由於 Vault CRM 加入 AI 代理（Agentic Call Report 等），每席位價值上升可抵銷部分", None),
    ("repl_C", "情境 C：每年因 AI 而減少的生技醫藥業務代表（CRM 席位）占比（淨）", "%", None, 0.06, None, "Assumed", "情境設定：減少快", None, None),
    ("rd_fac", "R&D 與品質使用者席位受 AI 侵蝕的比例（相對業務代表減少率）", "x", 0.0, 0.25, 0.5, "Assumed", "臨床、品質、法規流程受 GxP 與 21 CFR Part 11 等法規約束，系統紀錄與稽核軌跡需保留；AI 代理也在 Vault 上執行（Vault AI、Falcon）；無量化證據", "R&D 年侵蝕＝repl_s × rd_fac", None),
    ("sf_A", "情境 A：CRM 席位營收因轉往 Salesforce 等競爭者而累計流失的比例（FY2029–FY2031 分攤）", "%", None, 0.08, None, "Assumed", "情境設定：流失少", None, None),
    ("sf_B", "情境 B：CRM 席位營收累計流失比例", "%", None, 0.15, None, "Assumed", Q3PR + "：前 20 大藥廠的 CRM 決定已全部完成，其中 14 家承諾 Vault CRM（Interested-party）→ 6 家未承諾；" + K26 + "：前 10 大客戶占總營收 28%（FY2024–FY2026）；" + Q3Q + "：Salesforce 已宣布若干大型 Veeva CRM 客戶承諾改用其產品（Verified）", "6／20 家前 20 大未留下；前 20 大占 CRM 營收比例未揭露（未找到）；以約 25–30% 的 CRM 營收屬未承諾者、其中約一半實際流失推得 15%（Assumed）", None),
    ("sf_C", "情境 C：CRM 席位營收累計流失比例", "%", None, 0.25, None, "Assumed", "情境設定：流失多（未承諾者幾乎全部流失，且中型客戶跟進）", None, None),
    ("sf_n0", "Salesforce 流失開始的年數（自 FY2027 起算；2＝FY2029）", "年", 1, 2, 3, "Assumed", Q3Q + "：Veeva CRM 支援到 2029-12-31；與 Salesforce 的平台協議 2030-09-01 完全終止（Verified）", "舊版 CRM 合約在支援期內陸續到期；低＝提早一年、高＝延後一年", None),
    ("sf_len", "Salesforce 流失分攤年數", "年", 2, 3, 4, "Assumed", "同上：2026–2030 的遷移窗口", None, None),
    ("ai_rev_27", "FY2027 AI 代理加價營收（Vault AI 代理與 Falcon）", "US$M", 5.0, 15.0, 40.0, "Assumed",
     Q3PR + "：Vault AI 代理『supported by a simple 10% pricing model』、Falcon MLR 已有客戶上線（Interested-party）；AI 營收金額未揭露（未找到）", "首批代理 2025-12 釋出；區間為本專案設定", None),
    ("ai_px", "AI 代理加價率（占所適用應用訂閱的比例）", "%", None, 0.10, None, "Interested-party", Q3PR + "：『a simple 10% pricing model』", "公司揭露的定價結構；適用範圍（全部應用或部分應用）未揭露", CO),
    ("ad_A", "情境 A：FY2033 AI 代理採用率（占訂閱基礎）", "%", None, 0.50, None, "Assumed", "情境設定：放量", "FY2028 起由 FY2027 隱含採用率線性升到 FY2033 值", None),
    ("ad_B", "情境 B：FY2033 AI 代理採用率", "%", None, 0.30, None, "Assumed", "情境設定：基準；無採用率揭露（未找到）", None, None),
    ("ad_C", "情境 C：FY2033 AI 代理採用率", "%", None, 0.12, None, "Assumed", "情境設定：慢", None, None),
    ("price_0", "每 AI 代理任務的等效售價（只用於換算任務數與推論成本）", "US$", 0.25, 0.50, 1.00, "Assumed", "公司未揭露每任務價格（未找到）；以 HubSpot 公開每解決任務 0.50 美元作量級類比（Analogy，不同公司、不同任務定義）", "任務數＝AI 加價營收 ÷ 等效售價", None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "公司未揭露每任務 token（未找到）；以 Tokenomics 工作負載為類比。" + EXRNG, None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, EXRNG, None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, EXRNG, None),
    ("ctx_m", "代理工作流任務相對 0.1 小時任務的 token 倍數", "x", 2, 6, 20, "Assumed", "多步驟工作流與文件檢索（MLR 審查、臨床資料錄入）使每任務 token 高於基礎任務；無揭露", None, None),
    ("succ", "任務成功率（IF_TaskSucc_Terra 任務 1）", "x", None, tkv("IF_TaskSucc_Terra", 1), None, "Analogy", TKS, "每解決任務成本＝每次嘗試成本 ÷ 成功率。區間豁免：與 tok_*、tk_pscale 同為乘數，由 ctx_m 與 tk_pscale 涵蓋", None),
    ("tkp_fL", "Luna 新鮮輸入價（US$／百萬 token）", "US$", None, tkv("IF_PriceFresh_Luna"), None, "Derived", TKS, "市場價，不自行重估", None),
    ("tkp_cL", "Luna 快取輸入價", "US$", None, tkv("IF_PriceCached_Luna"), None, "Derived", TKS, None, None),
    ("tkp_oL", "Luna 輸出價", "US$", None, tkv("IF_PriceOut_Luna"), None, "Derived", TKS, None, None),
    ("tkp_fT", "Terra 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Terra"), None, "Derived", TKS, None, None),
    ("tkp_cT", "Terra 快取輸入價", "US$", None, tkv("IF_PriceCached_Terra"), None, "Derived", TKS, None, None),
    ("tkp_oT", "Terra 輸出價", "US$", None, tkv("IF_PriceOut_Terra"), None, "Derived", TKS, None, None),
    ("tkp_fS", "Sol 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Sol"), None, "Derived", TKS, None, None),
    ("tkp_cS", "Sol 快取輸入價", "US$", None, tkv("IF_PriceCached_Sol"), None, "Derived", TKS, None, None),
    ("tkp_oS", "Sol 輸出價", "US$", None, tkv("IF_PriceOut_Sol"), None, "Derived", TKS, None, None),
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；" + Q3Q + "：產品使用第三方提供的大型語言模型（未揭露廠商與用量）", MIXRNG, None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", MIXRNG, None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", MIXRNG, None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與任務售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到 AI 加價售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度；1＝AI 加價營收乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌（未計價）AI 推論成本占營收（FY2027；已含於近四季成本率）", "%", 0.002, 0.005, 0.015, "Assumed", Q3Q + "：訂閱成本 9M 增加中計算基礎設施與資料成本增 42（使用者數與使用量增加）；非 GAAP 訂閱毛利率 9M 86.9%（上年 87.0%）；AI 推論未單列（未找到）", "內嵌 AI 推論成本未揭露", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 1.0, "Assumed", "無揭露；Vault CRM 內嵌代理（Agentic Call Report）與 Vault AI 使用量增加", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；比率基準持平於近四季，有歷史規模經濟證據者依工作單 G3.1 延伸）"),
    ("ng_cogs", "非 GAAP 營業成本率（公司揭露：訂閱成本＋專業服務成本扣 SBC 與購入無形資產攤銷）", "%", None, "=h_ngcogs_9m27/h_rev_9m27", 0.245, "Derived", "9M FY2027（Hist 頁）：非 GAAP 訂閱成本 299.3＋非 GAAP 專業服務成本 333.2（Q3 新聞稿調節表）", "只決定成本與費用的劃分，不影響營業利益；高案＝毛利下降約 1.5pt", None),
    ("ng_opex", "非 GAAP 營業費用率（只用於 Q4 FY2027 單季；FY2028 起改依增量利益率 inc_m）", "%", None, "=h_ngopx_9m27/h_rev_9m27", None, "Derived", "9M FY2027（Hist 頁）：營收 − 非 GAAP 營業成本 − 非 GAAP 營業利益", "Q4 為單季預測，持平於 9M", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量）：FY2028 起", "%", "=h_ngoi_ltm/h_rev_ltm", 0.48, "=(h_ngoi_26-h_ngoi_24)/(h_rev_26-h_rev_24)", "Assumed",
     "非 GAAP 營業利益率 FY2024 35.6%、FY2025 42.0%、FY2026 44.9%、近四季 44.8%；FY2027 指引 1,662÷3,715.5＝44.7%（Interested-party）；FY2024→FY2026 斜率 71.1%，但 FY2026→近四季斜率約 44%（利益率持平，投入 AI 與 Vault CRM 遷移）",
     "低＝近四季利益率持平（下緣，工作單 G2.3）；基準 48% 為小幅規模經濟（Assumed）；高＝FY2024–FY2026 斜率。承重 Assumed", None),
    ("sbc_pct", "股票薪酬占營收（只用於 Q4 FY2027 單季；FY2028 起改依增量 sbc_inc）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "近四季現金流量表 SBC ÷ 營收（Hist 頁）", "Q4 為單季預測", None),
    ("sbc_inc", "增量股票薪酬率（營收每增 1 美元的 SBC 增量）：FY2028 起", "%", 0.06, "=(h_sbc_26-h_sbc_24)/(h_rev_26-h_rev_24)", "=h_sbc_ltm/h_rev_ltm", "Derived", "FY2024 至 FY2026 斜率：SBC 393.7→472.7（Hist 頁）；SBC 占營收 FY2024 16.7%、FY2025 15.9%、FY2026 14.8%、近四季 14.0%", "SBC＝近四季 SBC＋斜率×營收增量；高案＝近四季占比持平。最後明確年占比見 Val（G13）", None),
    ("am_q4", "Q4 FY2027 購入無形資產攤銷（10-Q 預估未來攤銷表）", "US$M", None, 4.132, None, "Verified", Q3Q + " 無形資產附註：Remaining for 2027 4.132、2028 14.828、2029 14.194、2030 10.634、2031 4.283、Thereafter 3.199，合計 51.270（＝資產負債表帳面）", "含 Ostro（2026-03 併購）", None),
    ("am_28", "FY2028 購入無形資產攤銷", "US$M", None, 14.828, None, "Verified", Q3Q + " 同上", None, None),
    ("am_29", "FY2029 購入無形資產攤銷", "US$M", None, 14.194, None, "Verified", Q3Q + " 同上", None, None),
    ("am_30", "FY2030 購入無形資產攤銷", "US$M", None, 10.634, None, "Verified", Q3Q + " 同上", None, None),
    ("am_31", "FY2031 購入無形資產攤銷", "US$M", None, 4.283, None, "Verified", Q3Q + " 同上", None, None),
    ("am_32", "FY2032 購入無形資產攤銷（FY2031 後合計 3.199 的分配）", "US$M", None, 2.0, None, "Assumed", Q3Q + " 同上：其後合計 3.199；年別分配未揭露", "金額極小（每股不到 0.01 美元），不設區間", None),
    ("am_33", "FY2033 購入無形資產攤銷（FY2031 後合計 3.199 的分配）", "US$M", None, 1.199, None, "Assumed", Q3Q + " 同上", "同上", None),
    ("oadj_pct", "非 GAAP 調節其他項（訴訟和解等一次性項目）占營收：FY2028 起", "%", None, 0.0, 0.003, "Assumed", Q3PR + "：非 GAAP 調節只有 SBC、購入無形資產攤銷與訴訟和解相關費用（FY2026 30.6、FY2025 5.0、9M FY2027 0）", "基準 0（一次性）；高案 0.3% 為一次性項目重現", None),
    ("restr_q4", "Q4 FY2027 訴訟和解等其他調節項", "US$M", None, 0.0, 10.0, "Assumed", Q3PR + "：9M FY2027 無此類項目", "高案為一次性費用", None),
    ("ps_pct", "專業服務與其他營收 ÷ 訂閱營收（FY2028 起）", "%", 0.16, "=h_ps_ltm/h_sub_ltm", 0.22, "Derived", "近四季（Hist 頁）；FY2024 24.3%、FY2025 20.2%、FY2026 19.0%、近四季 20.1%（Vault CRM 遷移服務使近期回升）", "低案＝遷移結束後回落；高案＝持續偏高", None),
    ("dep_pct", "折舊與其他攤銷（不含購入無形資產攤銷）占營收", "%", 0.005, "=(h_da_ltm-h_am_ltm)/h_rev_ltm", 0.012, "Derived", "近四季 D&A（現金流量表）扣購入無形資產攤銷（Hist 頁）", "近四季比率持平", None),
    ("cx_pct", "資本支出占營收（現金流量表『Long-term assets』）", "%", "=h_ppe_ltm/h_rev_ltm", 0.008, 0.011, "Assumed", "近四季 21.0（占營收 0.58%）；FY2024／FY2025／FY2026 為 1.11%／0.75%／0.91%（Hist 頁）", "基準取 0.8%（約等於折舊率）；低＝近四季、高＝FY2024", None),
    ("nwc_k", "營運資金與其他非現金項流入 ÷ 營收增量（全年）", "x", "=MIN(h_nwc_25/(h_rev_25-h_rev_24),h_nwc_26/(h_rev_26-h_rev_25),h_nwc_ltm/(h_rev_ltm-h_rev_ltm1_ltm))", "=AVERAGE(h_nwc_25/(h_rev_25-h_rev_24),h_nwc_26/(h_rev_26-h_rev_25),h_nwc_ltm/(h_rev_ltm-h_rev_ltm1_ltm))", 0.2, "Derived", "FY2025、FY2026、近四季三個比率的平均（營運資金＝營業現金流 − 淨利、折舊攤銷、SBC、遞延所得稅、使用權資產減少；Hist 頁）；低＝三者最負者；高＝20%（遞延營收隨營收增長的典型 SaaS 水準，Assumed）", "含短期投資折價攤提（非現金利息收入）與資本化佣金等", None),
    ("nwc_q4r", "Q4 單季營運資金流入 ÷ Q4 營收（季節性：第四季開票、第一季收款）", "%", -0.45, "=h_nwc_q426/h_rev_q426", -0.20, "Derived", "Q4 FY2026 營運資金 −281.9（FY2026 −81.9 減 9M −200.0；Hist 頁）÷ Q4 FY2026 營收 836.0", "第四季為現金淡季（10-Q：第一季為收款最強的一季）；基準持平", None),
    ("int_y", "現金與投資收益率（其他收入淨額 ÷ 現金與投資）", "%", 0.025, 0.036, 0.042, "Assumed", Q3PR + "：Q3 FY2027 其他收入淨額 74.3 年化 297 ÷ 期末現金與短期投資 7,727＝3.85%（Derived）；其他收入含利息收入與匯兌", "基準略低於近期（利率下行）", None),
    ("bb_pct", "回購占自由現金流比例（FY2028 起）", "%", 0.2, 0.4, 0.8, "Assumed", "9M FY2027 回購 546.4 對營業現金流 − 資本支出 1,588.6＝34%（Derived）；FY2026 回購 169.9", "授權 20 億、兩年期（2026-01）；之後的授權為假設", None),
    ("g_rev_q4", "指引 Q4 FY2027 總營收（中點）", "US$M", None, 951.5, None, "Interested-party", Q3PR + "：Total revenues between $950 and $953 million", NOTM, CO),
    ("g_ngop_q4", "指引 Q4 FY2027 非 GAAP 營業利益", "US$M", None, 415.0, None, "Interested-party", Q3PR + "：Non-GAAP operating income of about $415 million", NOTM, CO),
    ("g_rev27", "指引 FY2027 總營收（中點）", "US$M", None, 3715.5, None, "Interested-party", Q3PR + "：Total revenues between $3,714 and $3,717 million（已含 Q3 實績）", NOTM, CO),
    ("g_ngm27", "指引 FY2027 非 GAAP 營業利益率（1,662 ÷ 3,715.5）", "%", None, "=1662/g_rev27", None, "Interested-party", Q3PR + "：Non-GAAP operating income of about $1,662 million", NOTM, CO),
    ("g_fcfm27", "近四季自由現金流率（營業現金流 − 資本支出）÷ 營收", "%", None, "=(h_cfo_ltm-h_ppe_ltm-h_capsw_ltm)/h_rev_ltm", None, "Derived", "Hist 頁近四季：營業現金流 Q4 FY2026 106.8＋9M 1,602.6，減資本支出 21.0，÷ 營收 3,600.3", "對照用實績（公司未提供 FY2027 自由現金流指引，未找到）", None),
    ("g_fcfadd9m", "（保留列）併購相關現金流調節：本公司自由現金流不另加回", "US$M", None, 0.0, None, "Verified", Q3PR + "：營業現金流非 GAAP 調節只扣超額稅務利益（9M 18.3）", NOTM, None),
    ("g_run30", "管理層目標：2030 年營收年化規模（run rate）", "US$M", None, 6000.0, None, "Interested-party", Q4PR + "：『our trajectory toward our $6 billion revenue run rate target by 2030』", NOTM + "；run rate 定義未載（以 2030 年某季營收 × 4 理解）", CO),
    ("c_tp", "賣方平均目標價（30 位；Buy）", "US$", None, 325.51, None, "Interested-party", SAS + "：average price target $325.51（30 analysts）", NOTM + "；頁面日期早於 Q3 財報（2026-12-03）", SELL),
    ("c_date", "共識資料日", "日期", None, D(2026, 11, 29), None, "Verified", "StockAnalysis 頁面更新日", NOTM, None),
]
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "每年因 AI 而減少的業務代表（CRM 席位）占比", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_sf", "CRM 席位營收轉往競爭者的累計流失比例", "%", ("sf_A", "sf_B", "sf_C")),
    ("scn_ad", "FY2033 AI 代理採用率", "%", ("ad_A", "ad_B", "ad_C")),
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
    ("sub", "訂閱營收", [1901.593, 2284.659, 2684.194, 1976.449, 2289.138, 707.745, "sum", 730.175, 766.764, 792.199], "Verified"),
    ("subcom", "訂閱營收：商業解決方案（Veeva Commercial Solutions）", [995.803, 1104.888, 1257.568, 930.584, 1047.093, 326.984, "sum", 337.866, 347.389, 361.838], "Verified"),
    ("subrd", "訂閱營收：R&D 與品質解決方案（Veeva R&D and Quality Solutions）", [905.790, 1179.771, 1426.626, 1045.865, 1242.045, 380.761, "sum", 392.309, 419.375, 430.361], "Verified"),
    ("ps", "專業服務與其他營收", [462.080, 461.960, 511.117, 382.911, 475.209, 128.206, "sum", 152.773, 161.199, 161.237], "Verified"),
    ("rev", "營收合計", [2363.673, 2746.619, 3195.311, 2359.360, 2764.347, 835.951, "sum", 882.948, 927.963, 953.436], "Verified"),
    ("cogs", "營業成本（GAAP；訂閱成本＋專業服務成本）", [677.291, 699.636, 782.019, 568.542, 687.750, 213.477, "sum", 220.924, 232.012, 234.814], "Verified"),
    ("oi", "營業利益（GAAP）", [429.334, 691.435, 916.369, 670.493, 850.254, 245.876, "sum", 273.112, 275.018, 302.124], "Verified"),
    ("oth", "其他收入淨額（利息收入、投資折價攤提、匯兌）", [158.689, 227.946, 278.139, 206.478, 223.259, 71.661, "sum", 74.418, 74.512, 74.329], "Verified"),
    ("pt", "稅前利益", [588.023, 919.381, 1194.508, 876.971, 1073.513, 317.537, "sum", 347.530, 349.530, 376.453], "Verified"),
    ("tx", "所得稅費用", [62.318, 205.243, 285.602, 212.269, 234.639, 73.333, "sum", 86.594, 76.101, 71.944], "Verified"),
    ("ni", "稅後淨利（GAAP）", [525.705, 714.138, 908.906, 664.702, 838.874, 244.204, "sum", 260.936, 273.429, 304.509], "Verified"),
    ("eps", "EPS 稀釋（GAAP；US$）", [3.22, 4.32, 5.44, 3.96, 5.00, 1.45, N, 1.57, 1.66, 1.82], "Verified"),
    ("dsh", "稀釋加權股數（百萬股）", [163.486, 165.232, 166.995, 167.953, 167.666, 168.261, N, 165.989, 165.057, 167.650], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [393.733, 437.350, 472.703, 354.444, 384.913, 118.259, "sum", 119.259, 136.803, 128.851], "Verified"),
    ("da", "折舊與攤銷（含購入無形資產攤銷）", [32.628, 39.383, 37.972, 29.654, 33.580, 8.318, "sum", 11.587, 10.871, 11.122], "Verified"),
    ("am", "購入無形資產攤銷（非 GAAP 調節項）", [19.459, 18.558, 14.146, 11.810, 11.444, 2.336, "sum", 3.005, 4.062, 4.377], "Verified"),
    ("ppe", "資本支出（現金流量表『Long-term assets』）", [26.196, 20.519, 29.131, 22.102, 14.015, 7.029, "sum", 1.751, 8.022, 4.242], "Verified"),
    ("capsw", "資本化軟體（現金流量表無單列；視為已含於資本支出）", [0, 0, 0, 0, 0, 0, "sum", 0, 0, 0], "Derived"),
    ("cfo", "營業現金流", [911.339, 1090.051, 1415.225, 1308.378, 1602.565, 106.847, "sum", 1127.116, 238.709, 236.740], "Verified"),
    ("ngoi", "營業利益（非 GAAP）", [842.526, 1152.343, 1433.845, 1067.374, 1246.611, 366.471, "sum", 395.376, 415.883, 435.352], "Interested-party"),
    ("ngcogs", "非 GAAP 營業成本（公司調節表：非 GAAP 訂閱成本＋非 GAAP 專業服務成本）", [612.553, 636.808, 713.537, 517.167, 632.565, 196.370, "sum", 204.338, 212.777, 215.450], "Interested-party"),
    ("ngopx", "非 GAAP 營業費用（Derived：營收 − 非 GAAP 營業成本 − 非 GAAP 營業利益）", [908.594, 957.468, 1047.929, 774.819, 885.171, 273.110, "sum", 283.234, 299.303, 302.634], "Derived"),
    ("ngeps", "非 GAAP 稀釋 EPS（US$）", [4.84, 6.60, 8.10, 5.99, 6.93, 2.06, N, 2.24, 2.35, 2.40], "Interested-party"),
    ("nwc", "營運資金與其他非現金項合計（＝營業現金流 − 淨利、折舊攤銷、SBC、遞延所得稅、使用權資產減少）", [52.956, -0.094, -81.949, 199.988, 280.967, -281.937, "=E{r}+G{r}-F{r}", 717.718, -198.345, -238.406], "Derived"),
    ("dtax", "遞延所得稅（現金流量表）", [-105.374, -112.273, 65.094, 50.185, 53.235, 14.909, "sum", 14.337, 12.192, 26.706], "Verified"),
    ("cust", "客戶數（期末；總數／商業／R&D 與品質，總數為不重複計）", [1432, 1477, 1552, N, N, 1552, N, N, N, N], "Interested-party"),
    ("cashinv", "現金＋短期投資（期末）", [4027.756, 5150.227, 6560.814, N, N, 6560.814, N, 7312.719, 7242.947, 7727.203], "Verified"),
    ("rev_q425", "Q4 FY2025 營收（近四季前一年同期增量用）", [N, 720.886, N, N, N, N, N, N, N, N], "Verified"),
    ("rev_ltm1", "近四季前一年同期營收（Q4 FY2025＋9M FY2026；增量用）", [N, N, N, N, N, N, "=F{rev}+D{rev_q425}", N, N, N], "Derived"),
    ("emp", "員工（期末）", [N, N, 7928, N, N, N, N, N, N, N], "Verified"),
]
