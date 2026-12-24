# Autodesk（ADSK）個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_autodesk.py 匯入。
# 金額 US$M；股數百萬股；每股 US$。會計年度截止 1 月 31 日（FY2027＝2026-02-01 至 2027-01-31）；評價日 2026-10-31（Q3 FY2027 季底）。
# 所有數字的逐列出處見 data/facts_autodesk.csv（facts_autodesk.py 產生）。寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。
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
_w = PX.close("ADSK")
PXC = {"close": _w["close"], "date": _w["date"], "source": f"{CLOSES}（{_w['source']}；代號 ADSK）"}
PXR = {"value": 0.0498, "date": "2026-12-18", "source": "美國財政部 Daily Treasury Par Yield Curve Rates（home.treasury.gov，10 Yr 欄）：2026-12-18 為 4.98%（12-17 4.99%、12-16 4.90%）", "tag": "Verified"}
PPF = f"peer_ps_{PXD}_autodesk.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["autodesk"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["autodesk"]["own_ps"]
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "autodesk.json"), encoding="utf-8"))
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


E = "https://www.sec.gov/Archives/edgar/data/769397/"
K26 = E + "000076939726000015/adsk-20260131.htm（10-K FY2026）"
Q3Q = E + "000076939726000071/adsk-20261031.htm（10-Q Q3 FY2027）"
Q3PR = E + "000076939726000069/q327pressrelease.htm（8-K 附件 99.1 Q3 FY2027 新聞稿，2026-11-24）"
Q2PR = E + "000076939726000059/q227pressrelease.htm（8-K 附件 99.1 Q2 FY2027 新聞稿）"
Q1PR = E + "000076939726000041/q127pressrelease.htm（8-K 附件 99.1 Q1 FY2027 新聞稿）"
Q4PR = E + "000076939726000010/q426pressrelease.htm（8-K 附件 99.1 Q4／FY2026 新聞稿）"
CALL = "Q3 FY2027 法說會逐字稿（2026-11-24；管理層說法）"
SAS = "https://stockanalysis.com/stocks/adsk/statistics/（頁面 2026-12-05；價格 2026-12-04 收盤）"
SAF = "https://stockanalysis.com/stocks/adsk/forecast/（頁面 2026-11-18）"
YHS = "https://finance.yahoo.com/quote/ADSK/key-statistics/（頁面 2026-10-23 存檔）"
VEND = "資料商整理值，非法定文件；口徑未核"
CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
RELJ = "software_ai/data/relmult_hist/out/autodesk.json"
PSJ = f"software_ai/data/relmult_hist/out/{PPF}"
PPS = lambda t: PSJ + f"：peers.{t}（市值＝收盤×股數，÷最新 TTM 營收；逐列來源見 data/relmult_hist/peer_ps.d/{PXD}/autodesk.csv）"
PSN = "分母＝最新 TTM 營收；租賃處理未核"
SAFP = lambda t, d: f"https://stockanalysis.com/stocks/{t}/forecast/（Revenue Next Year 卡片；頁面 {d}）"
EXRNG = "區間豁免：每任務成本乘數，量級不確定性由 ctx_m（2／6／20，10 倍）與 tk_pscale（0.5／1／2，4 倍）涵蓋，單獨再加區間會重複計算"
MIXRNG = "區間豁免：模型組合只決定有效 token 單價；全 Luna 為組合價的約 0.1 倍（route 案，Sens 有）、全 Sol 約 2 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間"
NTMN = "新交易模式（NTM）：通路夥伴從『轉售』改為『代理』，公司直接向客戶開票並以總額認列營收，夥伴佣金改列營業費用"

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-10-31；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績為 2026-11-24 公布的 Q3 FY2027）", "日期", None, PXDATE, None, "Derived", f"{CLOSES} 價格日；β 與賣方共識為頁面值（只作承重區間或對照）", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{CLOSES}（代號 ADSK）價格日", "全批統一現價日（工作單 G14）", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 10, 31), None, "Verified", Q3Q + " 資產負債表日", "Q4 FY2027 財報預計 2027-02 下旬", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", PXC["source"], "全批共用現價檔", None),
    ("sh_basic", "流通股數（10-Q 封面 2026-11-19）", "百萬股", None, 208.0, None, "Verified", Q3Q + " 封面：流通普通股 208 百萬股（XBRL dei 208,000,000；四捨五入到百萬）", "10-Q 未另列 10-31 流通股；封面日晚於評價日 19 天，期間回購金額小", None),
    ("rsu_dil", "未歸屬 RSU 與 PSU（10-K：2026-01-31）", "百萬股", None, 4.477, None, "Verified", K26 + " 股票薪酬附註：未歸屬 RSU 與績效型股權合計 4.477 百萬股（2026-01-31）；" + Q3Q + "：9M FY2027 授予 RSU 4 百萬、PSU 0.35 百萬", "10-Q 未揭露 10-31 餘額（未找到）；以 1-31 餘額近似（授予與歸屬大致相抵）", None),
    ("prsu", "績效型股權另列：已含於上列", "百萬股", None, 0.0, None, "Verified", K26 + "：RSU 與 PSU 合併計入上列", "避免重複", None),
    ("forfeit", "RSU 預期沒收率", "%", 0.0, 0.0, 0.066, "Assumed", K26 + "：FY2026 沒收 0.529 百萬（約占期初加授予 6.6%）", "基準 0 為保守；高案＝FY2026 沒收比例", None),
    ("opt_n", "選擇權流通數", "百萬股", None, 0.0, None, "Verified", K26 + "：無流通選擇權（只發 RSU 與 PSU）", "保留列使樣板公式不變", None),
    ("opt_k", "選擇權加權平均履約價（無選擇權）", "US$", None, 0.0, None, "Verified", "同上", "保留列", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, "=MAX(0,opt_n*(1-opt_k/px))", None, "Derived", "庫藏股法（opt_n、opt_k、現價）", "無選擇權，為 0", None),
    ("sh_wd", "對照：最近一期稀釋加權股數（Q3 FY2027，三個月；GAAP）", "百萬股", None, 210.0, None, "Verified", Q3PR + " 損益表與 XBRL：稀釋加權股數 210 百萬股", "與評價股數（208＋4.477）差距見 Val", None),
    ("sh_alt", "股數口徑切換（0＝流通股＋RSU 全額；1＝最近一期稀釋加權股數；只用於敏感度）", "0／1", 0, 0, 1, "Assumed", "DCF 標準規格 3a：差距超過 1% 時放一個 Sens 案", "基準用現行規則；高案＝稀釋加權股數", None),
    ("cash_0", "現金、有價證券（含長期有價證券；2026-10-31）", "US$M", None, 1901.0, None, "Verified", Q3PR + " 資產負債表：現金 1,677＋有價證券 36＋長期有價證券 188＝1,901", "MaintainX（2026-08-03 交割，淨現金支出 3,538）已在報表內", None),
    ("acq_cash", "（保留列）評價日後併購現金：未見", "US$M", None, 0.0, None, "Verified", Q3Q + " 後續事項：未見評價日後交割的併購（未找到）", "保留列使樣板公式不變", None),
    ("strat_inv", "策略性投資帳面值（長期其他資產內）", "US$M", 286.0, 392.0, 392.0, "Verified", Q3Q + " 策略性投資附註：帳面 392；2026-11 出售一筆策略性投資，第四季入帳價款 286（10-Q 後續事項）", "以帳面計；低案＝只計已出售那筆的價款（其餘歸零，保守）", None),
    ("debt_0", "債務本金（2026-10-31）", "US$M", None, 4500.0, None, "Verified", Q3Q + " 借款附註：優先票據本金 3,500（3.50% 2027-06 500、2.85% 2030 500、2.40% 2031 1,000、5.05% 2029 500、5.65% 2033 500、5.30% 2035 500）＋商業本票 1,000（4.30%）", "營業租賃負債 234（53＋181）不計（工作單 G2.5）", None),
    ("kd_pre", "稅前債務成本（本金加權票面）", "%", None, "=(500*0.035+500*0.0285+1000*0.024+500*0.0505+500*0.0565+500*0.053+1000*0.043)/debt_0", None, "Derived", "上列各債券票面以本金加權（約 3.97%）", "票面低於現行市場殖利率；債務權重約 9%，WACC 影響小", None),
    ("sh_eps0", "Q4 FY2027 稀釋加權股數（EPS 用）", "百萬股", 208.5, 209.5, 210.0, "Assumed", Q3PR + "：Q3 稀釋加權 210；Q4 回購約 1 百萬股", "影響每股盈餘對照，不進 DCF", None),
    ("bb_q4", "Q4 FY2027 回購金額", "US$M", 150, 250, 400, "Assumed", Q3Q + "：9M 回購 1,251（6 百萬股、均價 226.03）；" + CALL + "：FY2027 回購約 15 億美元（Interested-party）", "基準＝15 億減 9M 實績", None),
    ("tx_q4adj", "Q4 FY2027 稅務準備迴轉（GAAP 稅費減項）", "US$M", None, -163.0, None, "Interested-party", Q3PR + " 指引附註：Q4 含約 1.63 億美元稅務準備迴轉", "只影響 GAAP 淨利與 EPS，不進 NOPAT 與 DCF", CO),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], PXR["source"], "與股價日同日", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", "同上", "供逾期核對（Recon）", None),
    ("beta_sa", "原始 β：StockAnalysis（5 年）", "x", None, 1.24, None, "Verified", SAS, "未載報酬頻率", None),
    ("beta_yh", "原始 β：Yahoo Finance（5 年月報酬）", "x", None, 1.33, None, "Verified", YHS, "Beta (5Y Monthly)；頁面存檔日較早", None),
    ("blume_a", "Blume 調整權重", "x", 0.5, 0.67, 0.8, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", 0.89, "=AVERAGE(blume_a*beta_sa+1-blume_a,blume_a*beta_yh+1-blume_a)", 1.49, "Derived", "兩來源 Blume 調整後平均；低／高＝基準 ∓ 0.3（Analogy）", "照軟體樣板（Veeva、Workday）取兩資料商 β 的 Blume 平均；Sens 有低／高兩案", None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("tax", "稅率（NOPAT 與損益）", "%", 0.17, 0.21, 0.25, "Assumed", "GAAP 有效稅率 FY2024 20.2%、FY2025 19.7%、FY2026 29.9%（含一次性）、9M FY2027 9.9%（含稅務準備迴轉；Hist 頁 Derived）", "基準 21%（扣一次性後的常態水準）", None),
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
    ("psp_adbe", "同業 P/S：Adobe（設計軟體同一次產業；已建模）（價格日 " + PPD + "）", "x", None, PEER["ADBE"], None, "Derived", PPS("ADBE"), PSN, None),
    ("psp_ptc", "同業 P/S：PTC（CAD／PLM，製造業直接競爭）（價格日 " + PPD + "）", "x", None, PEER["PTC"], None, "Derived", PPS("PTC"), PSN + "；會計年度 9 月底", None),
    ("psp_bsy", "同業 P/S：Bentley Systems（基礎建設工程軟體，AEC 直接競爭）（價格日 " + PPD + "）", "x", None, PEER["BSY"], None, "Derived", PPS("BSY"), PSN, None),
    ("psp_trmb", "同業 P/S：Trimble（營建與測量軟硬體，AEC 競爭）（價格日 " + PPD + "）", "x", None, PEER["TRMB"], None, "Derived", PPS("TRMB"), PSN + "；含硬體，P/S 結構性偏低", None),
    ("psp_fig", "同業 P/S：Figma（設計協作，按席位 SaaS）（價格日 " + PPD + "）", "x", None, PEER["FIG"], None, "Derived", PPS("FIG"), PSN + "；上市僅 5 季，歷史序列短", None),
    ("ps_peer", "同業中位 P/S（" + str(PP_N) + " 家；價格日 " + PPD + "）", "x", None, "=MEDIAN(psp_adbe,psp_ptc,psp_bsy,psp_trmb,psp_fig)", None, "Derived", PSJ + f"：groups.all.peer_median_ps＝{PP['peer_median_ps']:.4f}（n_peers {PP_N}；n_stale {PP['n_stale']}）", f"Comparable 主腿；{PP_N} 家同業中位；名單在看結果前定好，理由見 README「同業」；Dassault、Synopsys、Cadence 不在共用現價檔（未納入）", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, PXDATE, None, "Verified", PSJ + f"（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + f"；{PP['db_last_quarter']['n_peers']} 家，Sens 對照案）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", PSJ + f"：groups.all.db_last_quarter.median（n_peers {PP['db_last_quarter']['n_peers']}）", "只供 Sens 對照案；不進主模型", None),
    ("adsk_ps_now", "ADSK 現價日 P/S（市值÷近四季營收；" + PPD + "）", "x", None, PP_OWN, None, "Derived", PSJ + "：own_ps", "只供對照；不進主模型", None),
    ("rel_ps_now", "ADSK 現行 P/S 相對值（現價日 ADSK ÷ 同業中位）", "x", None, "=adsk_ps_now/ps_peer", None, "Derived", "adsk_ps_now ÷ ps_peer", "只供對照；不進主模型", None),
    # v0.2（G4）：本公司成長率改用模型情境 B 的 FY2028 年增，與 DCF 同一個數字（v0.1 用賣方 10.43%，DCF 用 9.8%，兩邊不同）。
    ("g_ntm_cons", "對照：ADSK 前瞻營收年增（賣方共識 FY2028 對 FY2027 指引中點；v0.1 的分子）", "%", None, 0.1043, None, "Derived", SAF + "：Revenue Next Year 9.24B ÷ FY2027 指引中點 g_rev27 8,367.5 − 1＝10.43%", "只供對照，不進模型", SELL),
    ("g_ntm_co", "ADSK 前瞻營收年增（模型情境 B 的 FY2028，與 DCF 同一個成長率）", "%", None, "=PL!G49/PL!F49-1", None, "Derived", "PL 頁情境 B 營收 FY2028 ÷ FY2027 − 1", "PSG 成長比的公司端；同業端為賣方共識次一會計年度，都是未來一年。FY2028 含新交易模式逆風約 0.7 個百分點，未剔除（幅度公司未揭露）", None),
    ("g_ntm_adbe", "Adobe 前瞻營收年增（FY2027 公司指引中點，扣第 53 週）", "%", None, 0.0314, None, "Interested-party", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000177/adbeex991q426.htm（FY2027 指引 27,900–28,100，含第 53 週約 520；(28,000 − 520) ÷ 26,642 − 1）", "v0.2 由賣方 5.24%（含第 53 週）改為剔除一次性的公司指引；不是中位數，不影響係數", "公司指引"),
    ("g_ntm_ptc", "PTC 前瞻營收年增（賣方共識 FY2027，9 月底年度）", "%", None, 0.0637, None, "Interested-party", SAFP("ptc", "2026-12"), "同上", SELL),
    ("g_ntm_bsy", "Bentley 前瞻營收年增（賣方共識 FY2027）", "%", None, 0.1051, None, "Interested-party", SAFP("bsy", "2026-12"), "同上", SELL),
    ("g_ntm_trmb", "Trimble 前瞻營收年增（賣方共識 FY2027）", "%", None, 0.0787, None, "Interested-party", SAFP("trmb", "2026-12"), "同上", SELL),
    ("g_ntm_fig", "Figma 前瞻營收年增（賣方共識 FY2027）", "%", None, 0.2392, None, "Interested-party", SAFP("fig", "2026-12"), "同上", SELL),
    ("g_ntm_peer", "同業前瞻營收年增中位數（5 家）", "%", None, "=MEDIAN(g_ntm_adbe,g_ntm_ptc,g_ntm_bsy,g_ntm_trmb,g_ntm_fig)", None, "Derived", "上列五家中位（約 7.9%）", "前瞻成長比＝g_ntm_co ÷ g_ntm_peer", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RM["sens"]["ps_only"], None, "Derived", RELJ + "：sens.ps_only", "幾何平均的一個讀數", None),
    ("rm_psg_med", "relmult_hist：PSG 相對值歷史中位數（未乘成長比）", "x", None, RM["psg_stats"]["median"], None, "Derived", RELJ + "：psg_stats.median", "只供前瞻 PSG 讀數使用", None),
    ("rm_psg", "前瞻 PSG 讀數＝PSG 歷史中位數 × 前瞻成長比", "x", None, "=rm_psg_med*g_ntm_co/g_ntm_peer", None, "Derived", "In 頁 rm_psg_med、g_ntm_co、g_ntm_peer", f"工具的 psg_only 用 TTM 成長比 {GR['value']:.3f}（ADSK TTM 年增 {GR['company_g']:.1%}、同業中位 {GR['peer_median_g']:.1%}，含 NTM 營收墊高）；本版改用前瞻同口徑", None),
    ("rm_min", "近 20 季 ADSK 相對 P/S 的最低值（係數下限）", "x", None, RM["ps_stats"]["min"], None, "Derived", RELJ + "：ps_stats.min", "v0.2（G3）：係數代表回到歷史上出現過的相對位置", None),
    ("rm_max", "近 20 季 ADSK 相對 P/S 的最高值（係數上限）", "x", None, RM["ps_stats"]["max"], None, "Derived", RELJ + "：ps_stats.max", "v0.2（G3）", None),
    ("rel_mult_raw", "相對倍數係數（未夾在歷史範圍內）＝√（P/S 歷史讀數 × 前瞻 PSG 讀數）", "x", None, "=SQRT(rm_ps*rm_psg)", None, "Derived", "In 頁 rm_ps、rm_psg", "並列用；任一方前瞻年增低於 2% 時 PSG 讀數不可用（檢查見 Val 頁方法對照表）", None),
    ("rel_mult", "相對倍數係數（ADSK 對同業中位數；P/S 歷史讀數與前瞻 PSG 讀數的幾何平均，夾在近 20 季最低到最高之間）", "x", RM["sens"]["low"], "=MIN(rm_max,MAX(rm_min,rel_mult_raw))", RM["sens"]["high"], "Derived",
     RELJ + f"（方法 {RM_METHOD[:2]}，生成日 {RM_GEN}）：ps_only {RM['ps_reading']:.3f}；前瞻 PSG 見 rm_psg；低／高＝工具 sens.low／sens.high（歷史相對值的低與高）",
     f"ADSK 近 {RM['ps_stats']['n']} 季對同業 P/S 相對值中位 {RM['ps_stats']['median']:.2f}（最低 {RM['ps_stats']['min']:.2f}、最高 {RM['ps_stats']['max']:.2f}）；工具原方法 geo_base {RM['geo_base']:.3f}（TTM 成長比）", None),
    (SEC, "C. 命題驅動：AutoCAD／LT（按席位，AI 製圖自動化的席位侵蝕）與 AEC、MFG（雲端與工程資料平台）分開推導；其他產品（M&E＋營運維護 MaintainX）另列；NTM 期間效果明列；AI 計價為增量"),
    ("q4_yoy", "Q4 FY2027 三大產品家族（AEC＋AutoCAD＋MFG）營收年增（相對 Q4 FY2026 的 1,852.7）", "%", 0.12, 0.135, 0.15, "Assumed", "三大家族年增 Q1 16.2%、Q2 15.8%、Q3 15.5%（Derived；Q1 含 NTM 墊高約 3.5 個百分點，Q3 起無 NTM 效果，" + CALL + "）", "公司只給總營收指引（2,220–2,235）；對指引差距見 Recon", None),
    ("q4_ps_yoy", "Q4 FY2027 其他產品營收年增（相對 Q4 FY2026 的 104.3；含 MaintainX 整季）", "%", 0.25, 0.32, 0.40, "Assumed", "其他產品年增 Q3 35%（135 對 100；MaintainX 2026-08-03 起併入，Derived）", "低／高＝MaintainX 貢獻少／多", None),
    ("g_acad_28", "FY2028 AutoCAD 與 AutoCAD LT 年增（席位 × 單價；不含 AI 席位侵蝕與 NTM）", "%", 0.06, 0.08, 0.10, "Assumed", "AutoCAD 與 LT 年增 Q3 11%（固定匯率 9%）、9M 13.5%（含 NTM）、FY2026 13.4%（含 NTM 與 FY2025 年度開票轉換）（Derived）", "承重 Assumed；線性收斂到 FY2033 值", None),
    ("g_acad_33", "FY2033 AutoCAD 與 LT 年增（同上口徑）", "%", 0.03, 0.05, 0.07, "Assumed", "收斂假設；無直接證據", None, None),
    ("g_aec_28", "FY2028 AEC 年增（雲端與 BIM 平台；不含 AI 侵蝕與 NTM）", "%", 0.10, 0.12, 0.15, "Assumed", "AEC 年增 Q3 19%、9M 18.9%（含 NTM 墊高；Derived）；Forma、ACC 與 Revit 訂閱", "承重 Assumed", None),
    ("g_aec_33", "FY2033 AEC 年增", "%", 0.05, 0.07, 0.09, "Assumed", "收斂假設；無直接證據", "承重 Assumed", None),
    ("g_mfg_28", "FY2028 MFG 年增（Fusion、Inventor、Vault 等；不含 AI 侵蝕與 NTM）", "%", 0.08, 0.10, 0.12, "Assumed", "MFG 年增 Q3 12.6%、9M 15.6%（含 NTM；Derived）", None, None),
    ("g_mfg_33", "FY2033 MFG 年增", "%", 0.04, 0.06, 0.08, "Assumed", "收斂假設；無直接證據", None, None),
    ("g_oth_28", "FY2028 其他產品年增（M&E＋營運維護；含 MaintainX 由 6 個月變 12 個月）", "%", 0.12, 0.22, 0.30, "Assumed", "其他產品 9M 年增 20.6%；MaintainX FY2027 貢獻約 6,000 萬美元（約半年；法說會分析師問答，Interested-party）", "低＝MaintainX 成長放慢；高＝M&E 與 MaintainX 雙雙加速", None),
    ("g_oth_33", "FY2033 其他產品年增", "%", 0.05, 0.08, 0.12, "Assumed", "收斂假設；無直接證據", None, None),
    ("acad_exp", "AutoCAD 與 LT 中以 2D 製圖與文件為主、可被 AI 自動化取代的席位占比", "%", 0.40, 0.60, 0.80, "Assumed", K26 + "：AutoCAD LT 以 2D 製圖為主；AutoCAD 含 3D 與產業工具組；席位數未揭露（未找到）", "承重 Assumed；年侵蝕＝repl × acad_exp", None),
    ("repl_A", "情境 A：每年因 AI 製圖自動化而淨減少的可取代席位占比", "%", 0.0, 0.01, 0.03, "Assumed", "情境設定：侵蝕慢", "AutoCAD 年侵蝕＝repl × acad_exp", None),
    ("repl_B", "情境 B：每年因 AI 製圖自動化而淨減少的可取代席位占比", "%", 0.01, 0.03, 0.06, "Assumed", "情境設定：基準；公司未揭露席位數（未找到）；AutoCAD 與 LT 營收 Q3 仍年增 11%（尚未見席位萎縮），NR3 在 100–110% 上緣（Interested-party）", "證據只有間接", None),
    ("repl_C", "情境 C：每年因 AI 製圖自動化而淨減少的可取代席位占比", "%", 0.03, 0.06, 0.10, "Assumed", "情境設定：侵蝕快", None, None),
    ("plat_fac", "AEC 與 MFG 席位受 AI 侵蝕的比例（相對 AutoCAD 可取代席位的減少率）", "x", 0.0, 0.25, 0.5, "Assumed", "BIM 與 CAD／CAM 檔案格式（RVT、DWG、Fusion 資料模型）承載工程資料與跨團隊協作，模型需要可稽核的設計紀錄；AI 生成設計也在 Autodesk 平台上執行；無量化證據", "AEC 與 MFG 年侵蝕＝repl × plat_fac", None),
    ("ntm_27", "對照：NTM 對 FY2027 營收年增的墊高（已含於實績）", "%", None, 0.015, None, "Interested-party", CALL + "：NTM 使 FY2027 全年營收年增約多 1.5 個百分點（Q1 約 3.5 個百分點，Q3、Q4 無效果）；" + NTMN, NOTM + "；說明 FY2027 實績已含墊高", CO),
    ("ntm_28", "NTM 對 FY2028 三大家族營收的水準效果（Q1–Q2 FY2028 轉為逆風）", "%", -0.015, -0.007, 0.0, "Assumed", CALL + "：NTM 在 FY2028 上半年轉為營收年增逆風（Interested-party；幅度未揭露，未找到）；以 Q1 FY2027 墊高 3.5 與 Q2 約 2 個百分點的一半延續推得全年約 −0.7%（Assumed）", "水準效果自 FY2028 起延續；管理層稱 NTM 對營業利益金額與自由現金流大致中性，模型以非 GAAP 營業利益扣除此營收（不影響利益）", None),
    ("ai_rev_27", "FY2027 AI 計價營收（AI 功能點數、代理自動化與用量計價）", "US$M", 0.0, 10.0, 30.0, "Assumed", CALL + "：尚未對無頭代理自動化收費；AI 營收未揭露（未找到）", "區間為本專案設定", None),
    ("ai_px", "AI 計價加價率（占所適用產品訂閱的比例）", "%", 0.05, 0.10, 0.15, "Assumed", "公司未揭露 AI 計價結構（未找到）；以 Veeva 公開的 10% 加價作量級類比（Analogy，不同公司、不同產業）", "承重 Assumed 之一", None),
    ("ad_A", "情境 A：FY2033 AI 計價採用率（占三大家族訂閱）", "%", 0.20, 0.40, 0.60, "Assumed", "情境設定：工程資料與代理自動化放量", "FY2028 起由 FY2027 隱含採用率線性升到 FY2033 值", None),
    ("ad_B", "情境 B：FY2033 AI 計價採用率", "%", 0.08, 0.20, 0.40, "Assumed", "情境設定：基準；無採用率揭露（未找到）；Fusion 限制條件統計 380 萬次（法說會，Interested-party）只顯示使用量", None, None),
    ("ad_C", "情境 C：FY2033 AI 計價採用率", "%", 0.0, 0.08, 0.20, "Assumed", "情境設定：慢", None, None),
    ("price_0", "每 AI 任務的等效售價（只用於換算任務數與推論成本）", "US$", 0.25, 0.50, 1.00, "Assumed", "公司未揭露每任務價格（未找到）；以 HubSpot 公開每解決任務 0.50 美元作量級類比（Analogy）", "任務數＝AI 計價營收 ÷ 等效售價", None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "公司未揭露每任務 token（未找到）；以 Tokenomics 工作負載為類比。" + EXRNG, None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, EXRNG, None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, EXRNG, None),
    ("ctx_m", "設計代理任務相對 0.1 小時任務的 token 倍數", "x", 2, 6, 20, "Assumed", "多步驟設計與檔案檢索（圖紙、BIM 模型、限制條件）使每任務 token 高於基礎任務；無揭露", None, None),
    ("succ", "任務成功率（IF_TaskSucc_Terra 任務 2）", "x", None, tkv("IF_TaskSucc_Terra", 1), None, "Analogy", TKS, "每解決任務成本＝每次嘗試成本 ÷ 成功率。區間豁免：與 tok_*、tk_pscale 同為乘數，由 ctx_m 與 tk_pscale 涵蓋", None),
    ("tkp_fL", "Luna 新鮮輸入價（US$／百萬 token）", "US$", None, tkv("IF_PriceFresh_Luna"), None, "Derived", TKS, "市場價，不自行重估", None),
    ("tkp_cL", "Luna 快取輸入價", "US$", None, tkv("IF_PriceCached_Luna"), None, "Derived", TKS, None, None),
    ("tkp_oL", "Luna 輸出價", "US$", None, tkv("IF_PriceOut_Luna"), None, "Derived", TKS, None, None),
    ("tkp_fT", "Terra 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Terra"), None, "Derived", TKS, None, None),
    ("tkp_cT", "Terra 快取輸入價", "US$", None, tkv("IF_PriceCached_Terra"), None, "Derived", TKS, None, None),
    ("tkp_oT", "Terra 輸出價", "US$", None, tkv("IF_PriceOut_Terra"), None, "Derived", TKS, None, None),
    ("tkp_fS", "Sol 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Sol"), None, "Derived", TKS, None, None),
    ("tkp_cS", "Sol 快取輸入價", "US$", None, tkv("IF_PriceCached_Sol"), None, "Derived", TKS, None, None),
    ("tkp_oS", "Sol 輸出價", "US$", None, tkv("IF_PriceOut_Sol"), None, "Derived", TKS, None, None),
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；公司未揭露所用模型與用量（未找到）", MIXRNG, None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", MIXRNG, None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", MIXRNG, None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與任務售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到 AI 計價售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌（未計價）AI 推論成本占營收（FY2027；已含於近四季成本率）", "%", 0.002, 0.005, 0.015, "Assumed", Q3Q + "：訂閱成本 9M 增加含雲端託管成本；非 GAAP 毛利率約 93%（Derived）；AI 推論未單列（未找到）", "內嵌 AI 推論成本未揭露", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 1.0, "Assumed", "無揭露；Autodesk Assistant 與 Fusion 內嵌 AI 使用量增加", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；比率基準持平於近四季）"),
    ("ng_cogs", "非 GAAP 營業成本率（GAAP 營業成本扣開發技術攤銷與成本內 SBC）", "%", None, "=h_ngcogs_9m27/h_rev_9m27", 0.085, "Derived", "9M FY2027（Hist 頁）：營業成本 555 − 開發技術攤銷 90 − 成本內 SBC 40（訂閱 29＋其他 11）＝425", "只決定成本與費用的劃分，不影響營業利益；高案＝毛利下降約 1.6pt", None),
    ("q4_ngm", "Q4 FY2027 非 GAAP 營業利益率", "%", 0.37, 0.38, 0.395, "Assumed", "Q4 FY2026 非 GAAP 營業利益率 38.3%（750 ÷ 1,957）；9M FY2027 39.8%（Derived）；Q4 季節性偏低（行銷活動）", "公司 FY2027 指引 39.2–39.3% 隱含 Q4 約 37.8%（Interested-party，只在 Recon 對照）", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量；不含 NTM 營收）：FY2028 起", "%", "=h_ngoi_ltm/h_rev_ltm", 0.47, 0.55, "Assumed",
     "非 GAAP 營業利益率 FY2024 35.7%、FY2025 36.4%、FY2026 38.0%、近四季 39.4%（Hist 頁 Derived）；FY2024→FY2026 斜率 45.3%（Derived）；" + Q4PR + "：FY2029 非 GAAP 營業利益率目標 41%（Interested-party）",
     "低＝近四季利益率持平（下緣）；基準 47% 約略對應 FY2029 達 41%；高＝加速規模經濟。承重 Assumed", None),
    ("sbc_pct", "股票薪酬占營收（只用於 Q4 FY2027 單季；FY2028 起改依增量 sbc_inc）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "近四季現金流量表 SBC ÷ 營收（Hist 頁）", "Q4 為單季預測", None),
    ("sbc_inc", "增量股票薪酬率（營收每增 1 美元的 SBC 增量）：FY2028 起", "%", 0.0, "=(h_sbc_26-h_sbc_24)/(h_rev_26-h_rev_24)", "=h_sbc_ltm/h_rev_ltm", "Derived", "FY2024 至 FY2026 斜率：SBC 703→788（Hist 頁）；SBC 占營收 FY2024 12.8%、FY2025 11.1%、FY2026 10.9%、近四季 8.7%；" + CALL + "：FY2027 約 9%（Interested-party）", "SBC＝近四季 SBC＋斜率×營收增量；高案＝近四季占比持平；低案＝金額持平", None),
    ("am_q4", "Q4 FY2027 開發技術與購入無形資產攤銷", "US$M", None, 61.0, None, "Assumed", "延用 Q3 實績（Assumed）；" + Q3PR + "：Q3 FY2027 開發技術攤銷 41＋購入無形資產攤銷 20＝61（含 MaintainX 整季）", "以 Q3 實績延續；金額小（Q4 單季），不設區間", None),
    ("am_28", "FY2028 無形資產攤銷", "US$M", None, 187.0, None, "Derived", K26 + " 無形資產附註預估表（FY2028 105、FY2029 80、FY2030 31、FY2031 16、其後 79）＋MaintainX 直線攤銷（" + Q3Q + "：開發技術 262、客戶關係 216、商標約 40；年限 5／10／5 年為推估（10-Q 未逐項揭露），合計每年約 82）；未納入：9M FY2027 另購無形資產 96（10-Q）的攤銷", "10-Q 未更新預估表（未找到）；9M 另購無形資產 96 未納入攤銷表（若按 5 年攤約每年 19，每股約 0.07 美元）", None),
    ("am_29", "FY2029 無形資產攤銷", "US$M", None, 162.0, None, "Derived", "同上（80＋82）", None, None),
    ("am_30", "FY2030 無形資產攤銷", "US$M", None, 113.0, None, "Derived", "同上（31＋82）", None, None),
    ("am_31", "FY2031 無形資產攤銷", "US$M", None, 98.0, None, "Derived", "同上（16＋82）", None, None),
    ("am_32", "FY2032 無形資產攤銷", "US$M", None, 92.0, None, "Assumed", "10-K 其後合計 79 的年別分配未揭露；約 40＋MaintainX（開發技術半年 26、客戶關係 22、商標 4）", "金額小（每股約 0.3 美元），不設區間", None),
    ("am_33", "FY2033 無形資產攤銷", "US$M", None, 61.0, None, "Assumed", "同上：約 39＋MaintainX 客戶關係 22", "同上", None),
    ("oadj_pct", "非 GAAP 調節其他項（重組、併購費用）占營收：FY2028 起", "%", 0.0, 0.005, 0.015, "Assumed", Q4PR + "：重組 FY2025 15、FY2026 216；併購費用 FY2025 47、FY2026 16；9M FY2027 重組 30、併購費用約 64（Derived）", "Autodesk 近年反覆出現重組與併購費用；基準 0.5%", None),
    ("restr_q4", "Q4 FY2027 重組與併購費用", "US$M", 10.0, 30.0, 45.0, "Assumed", Q3PR + " Q4 指引 EPS 調節：重組 0.07–0.02、併購費用 0.14–0.09（每股，Interested-party）× 約 210 百萬股≈ 15–44", "以指引調節區間估計", None),
    ("dep_pct", "折舊與其他攤銷（不含無形資產攤銷）占營收", "%", 0.005, "=(h_da_ltm-h_am_ltm)/h_rev_ltm", 0.012, "Derived", "近四季 D&A（現金流量表『折舊、攤銷與增值』）扣無形資產攤銷（Hist 頁）", "近四季比率持平", None),
    ("cx_pct", "資本支出占營收", "%", 0.005, "=h_ppe_ltm/h_rev_ltm", 0.010, "Derived", "近四季 61（占營收 0.75%）；FY2024／FY2025／FY2026 為 0.56%／0.65%／0.60%（Hist 頁）；FY2027 指引約 70（Interested-party）", "近四季比率持平", None),
    ("nwc_k", "營運資金與其他非現金項流入 ÷ 營收增量（全年）", "x", "=MIN(h_nwc_25/(h_rev_25-h_rev_24),(h_nwc_26-ntm_b_q426)/(h_rev_26-h_rev_25),(h_nwc_ltm-ntm_b_q426)/(h_rev_ltm-h_rev_ltm1_ltm))", "=AVERAGE((h_nwc_26-ntm_b_q426)/(h_rev_26-h_rev_25),(h_nwc_ltm-ntm_b_q426)/(h_rev_ltm-h_rev_ltm1_ltm))", 0.4, "Derived",
     "FY2026 與近四季兩個比率的平均（營運資金＝營業現金流 − 淨利、折舊攤銷、SBC；Hist 頁）；兩個分子都含 Q4 FY2026，先扣 NTM 開票墊高 ntm_b_q426（185），與 nwc_q4r 同口徑；FY2025 為多年期合約改年度開票的轉換年（現金流出），列為低案", "FY2025 −0.58、FY2026（扣墊高）0.149、近四季（扣墊高）−0.015；年度開票轉換的現金時點效果在 FY2025 已過，NTM 對現金大致中性（管理層說法）", None),
    ("ntm_b_q426", "Q4 FY2026 NTM 帶來的開票墊高（扣出 Q4 營運資金基期）", "US$M", None, 185.0, None, "Interested-party", Q4PR + " 與 Q4 FY2026 法說會：NTM 使 Q4 開票約多 1.85 億美元、營收約多 1.07 億美元", "用於 nwc_q4r 基準，扣出一次性墊高", CO),
    ("nwc_q4r", "Q4 單季營運資金流入 ÷ Q4 營收（第四季為開票旺季）", "%", 0.0, 0.0501, "=(h_nwc_q426-ntm_b_q426)/h_rev_q426", "Derived", "校到公司指引隱含的 Q4 自由現金流：FY2027 指引中點 g_fcf27 2,737.5 − 9M FY2027 實績自由現金流 1,942（營業現金流 1,986 − 資本支出 44；Hist 頁）＝Q4 隱含 795.5；模型 Q4 自由現金流扣營運資金後的其餘項 683.3（Q4E 頁）→ 所需營運資金 112.2 ÷ Q4 營收 2,240.5＝5.01%（指引含 MaintainX 交易費用約 45，Interested-party）；高＝Q4 FY2026 實績扣 NTM 開票墊高 185（442 − 185）÷ 1,957＝13.1%；低＝0（Q4 無營運資金流入，Assumed）", "Q4 為開票與收款旺季；基準為常數（Q4E 其餘項改變時不自動重校）", None),
    ("int_y", "現金與投資收益率", "%", 0.025, 0.035, 0.042, "Assumed", Q3PR + "：利息與其他收入淨額 9M 24（含利息收入 67、利息費用 90 與策略性投資損益；Q3 10-Q）", "基準略低於近期（利率下行）", None),
    ("bb_pct", "回購占自由現金流比例（FY2028 起）", "%", 0.4, 0.6, 0.8, "Assumed", "FY2026 回購 1,402 對自由現金流 2,409＝58%；9M FY2027 回購 1,251 對自由現金流 1,942＝64%（Derived）", "授權餘額 12.3 億＋50 億美元（10-Q）", None),
    ("g_rev_q4", "指引 Q4 FY2027 總營收（中點）", "US$M", None, 2227.5, None, "Interested-party", Q3PR + "：Q4 營收 22.20–22.35 億美元", NOTM, CO),
    ("g_rev27", "指引 FY2027 總營收（中點）", "US$M", None, 8367.5, None, "Interested-party", Q3PR + "：FY2027 營收 83.60–83.75 億美元（含 MaintainX）", NOTM, CO),
    ("g_ngm27", "指引 FY2027 非 GAAP 營業利益率（中點）", "%", None, 0.3925, None, "Interested-party", Q3PR + "：非 GAAP 營業利益率 39.2–39.3%", NOTM, CO),
    ("g_fcf27", "指引 FY2027 自由現金流（中點）", "US$M", None, 2737.5, None, "Interested-party", Q3PR + "：自由現金流 27.25–27.50 億美元（含 MaintainX 交易費用約 4,500 萬）", NOTM, CO),
    ("g_bill27", "指引 FY2027 開票（billings，中點）", "US$M", None, 8625.0, None, "Interested-party", Q3PR + "：開票 86.00–86.50 億美元", NOTM, CO),
    ("g_ngm29", "管理層目標：FY2029 非 GAAP 營業利益率", "%", None, 0.41, None, "Interested-party", Q4PR + " 與 " + CALL + "：重申 FY2029 41%", NOTM, CO),
    ("c_tp", "賣方平均目標價（36 位）", "US$", None, 307.69, None, "Interested-party", SAS + "：average price target $307.69（36 analysts）", NOTM + "；預測頁 2026-11-18 為 309.6（中位 310、低 215、高 375）", SELL),
    ("c_rev28", "賣方共識 FY2028 營收", "US$M", None, 9240.0, None, "Interested-party", SAF + "：Revenue Next Year 9.24B", NOTM, SELL),
    ("c_date", "共識資料日", "日期", None, D(2026, 12, 5), None, "Verified", "StockAnalysis 統計頁存檔日", NOTM, None),
]
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "每年因 AI 製圖自動化而淨減少的可取代席位占比", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_ad", "FY2033 AI 計價採用率", "%", ("ad_A", "ad_B", "ad_C")),
    ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC")),
]

# ───────── Hist ─────────
# 欄：C FY2024, D FY2025, E FY2026, F 9M FY2026, G 9M FY2027, H Q4 FY2026, I LTM(Q4 FY2026＋9M FY2027), J Q1 FY2027, K Q2 FY2027, L Q3 FY2027
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
HSUF = ["24", "25", "26", "9m26", "9m27", "q426", "ltm", "q127", "q227", "q327"]
HLAB = ["FY2024", "FY2025", "FY2026", "9M FY2026", "9M FY2027", "Q4 FY2026", "近四季（Q4 FY2026＋9M FY2027）", "Q1 FY2027", "Q2 FY2027", "Q3 FY2027"]
N = None
# 產品家族新口徑（Q3 FY2027 起：舊「其他」併入各家族，M&E 與營運維護併為「其他產品」）。9M FY2026、9M FY2027、Q3 FY2027 為公司新口徑（Verified）；
# FY2024、FY2025、Q4 FY2026、Q1、Q2 FY2027 以 9M 重分類比例（舊「其他」→ AEC 2／AutoCAD 42／MFG 8／其他產品 40，共 92）換算（Derived）。
_AEC = [2582.109, 2939.565, 3585.717, 2610.0, 3104.0, 975.717, "sum", 973.844, 1033.156, 1097.0]
_ACAD = [1506.283, 1625.870, 1844.065, 1351.0, 1533.0, 493.065, "sum", 490.338, 517.662, 525.0]
_MFG = [1071.435, 1199.261, 1389.870, 1006.0, 1163.0, 383.870, "sum", 370.844, 389.156, 403.0]
_SUB = [x if x == "sum" else round(a + b + x, 3) for a, b, x in zip([v if v != "sum" else 0 for v in _AEC], [v if v != "sum" else 0 for v in _ACAD], _MFG)]
# (鍵, 項目, [FY24, FY25, FY26, 9M26, 9M27, Q4'26, (LTM), Q1'27, Q2'27, Q3'27], 標記)
HIST = [
    ("aec", "營收：AEC（建築、工程與營建；新口徑）", _AEC, "Verified"),
    ("acad", "營收：AutoCAD 與 AutoCAD LT（新口徑）", _ACAD, "Verified"),
    ("mfg", "營收：MFG（製造；新口徑）", _MFG, "Verified"),
    ("sub", "營收：三大產品家族合計（AEC＋AutoCAD＋MFG）", _SUB, "Derived"),
    ("ps", "營收：其他產品（M&E＋營運維護，含 MaintainX；新口徑）", [337.174, 366.304, 386.348, 282.0, 340.0, 104.348, "sum", 98.974, 106.026, 135.0], "Verified"),
    ("rev", "營收合計", [5497.0, 6131.0, 7206.0, 5249.0, 6140.0, 1957.0, "sum", 1934.0, 2046.0, 2160.0], "Verified"),
    ("cogs", "營業成本（GAAP；含開發技術攤銷）", [511.0, 578.0, 650.0, 484.0, 555.0, 166.0, "sum", 175.0, 176.0, 204.0], "Verified"),
    ("oi", "營業利益（GAAP）", [1128.0, 1354.0, 1578.0, 1147.0, 1691.0, 431.0, "sum", 541.0, 599.0, 551.0], "Verified"),
    ("oth", "利息與其他收入淨額", [8.0, 30.0, 25.0, 11.0, 24.0, 14.0, "sum", 58.0, -6.0, -28.0], "Verified"),
    ("pt", "稅前利益", [1136.0, 1384.0, 1603.0, 1158.0, 1715.0, 445.0, "sum", 599.0, 593.0, 523.0], "Verified"),
    ("tx", "所得稅費用（負值＝利益）", [230.0, 272.0, 479.0, 350.0, 169.0, 129.0, "sum", 108.0, 101.0, -40.0], "Verified"),
    ("ni", "稅後淨利（GAAP）", [906.0, 1112.0, 1124.0, 808.0, 1546.0, 316.0, "sum", 491.0, 492.0, 563.0], "Verified"),
    ("eps", "EPS 稀釋（GAAP；US$）", [4.19, 5.12, 5.23, 3.76, 7.33, 1.48, N, 2.32, 2.33, 2.68], "Verified"),
    ("dsh", "稀釋加權股數（百萬股）", [216.0, 217.0, 215.0, 215.0, 211.0, 213.5, N, 212.0, 211.0, 210.0], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [703.0, 683.0, 788.0, 607.0, 525.0, 181.0, "sum", 155.0, 184.0, 186.0], "Verified"),
    ("da", "折舊、攤銷與增值（現金流量表；含無形資產攤銷）", [139.0, 180.0, 195.0, 145.0, 190.0, 50.0, "sum", N, N, N], "Verified"),
    ("am", "開發技術與購入無形資產攤銷（非 GAAP 調節項）", [84.0, 129.0, 139.0, 113.0, 135.0, 34.0, "sum", 37.0, 37.0, 61.0], "Verified"),
    ("ppe", "資本支出", [31.0, 40.0, 43.0, 26.0, 44.0, 17.0, "sum", 17.0, 14.0, 13.0], "Verified"),
    ("capsw", "資本化軟體（現金流量表無單列；視為已含於資本支出）", [0, 0, 0, 0, 0, 0, "sum", 0, 0, 0], "Derived"),
    ("cfo", "營業現金流", [1313.0, 1607.0, 2452.0, 1463.0, 1986.0, 989.0, "sum", 893.0, 575.0, 518.0], "Verified"),
    ("ngoi", "營業利益（非 GAAP）", [1962.0, 2231.0, 2737.0, 1987.0, 2442.0, 750.0, "sum", 764.0, 835.0, 843.0], "Interested-party"),
    ("ngcogs", "非 GAAP 營業成本（營業成本 − 開發技術攤銷 − 成本內 SBC）", [N, N, N, N, 425.0, N, N, N, N, N], "Derived"),
    ("ngopx", "非 GAAP 營業費用（Derived：營收 − 非 GAAP 營業成本 − 非 GAAP 營業利益）", [N, N, N, N, 3273.0, N, N, N, N, N], "Derived"),
    ("ngeps", "非 GAAP 稀釋 EPS（US$）", [7.60, 8.47, 10.43, 7.58, 9.49, 2.85, N, 2.99, 3.30, 3.20], "Interested-party"),
    ("nwc", "營運資金與其他非現金項合計（＝營業現金流 − 淨利、折舊攤銷、SBC）", [-435.0, -368.0, 345.0, -97.0, -275.0, 442.0, "=E{r}+G{r}-F{r}", N, N, N], "Derived"),
    ("bill", "開票（billings；公司 KPI）", [N, N, 7771.0, N, N, 2804.0, N, N, N, 2070.0], "Interested-party"),
    ("rpo", "剩餘履約義務 RPO（期末）", [N, N, 8300.0, N, N, 8300.0, N, N, N, 7592.0], "Verified"),
    ("crpo", "一年內剩餘履約義務 cRPO（期末）", [N, N, 5479.0, N, N, 5479.0, N, N, N, 5302.0], "Verified"),
    ("direct", "直接營收占比（公司官網商店與直接開票；NTM 後上升）", [N, 0.42, 0.63, N, N, N, N, N, N, N], "Verified"),
    ("cashinv", "現金＋有價證券（含長期；期末）", [N, N, 2973.0, N, N, 2973.0, N, N, N, 1901.0], "Verified"),
    ("rev_q425", "Q4 FY2025 營收（近四季前一年同期增量用）", [N, 1639.0, N, N, N, N, N, N, N, N], "Verified"),
    ("rev_ltm1", "近四季前一年同期營收（Q4 FY2025＋9M FY2026；增量用）", [N, N, N, N, N, N, "=F{rev}+D{rev_q425}", N, N, N], "Derived"),
    ("emp", "員工（期末）", [N, N, 14300, N, N, N, N, N, N, N], "Verified"),
]
# 前瞻 PSG 與幾何平均的 Python 對照值（只供 Sens 案例標籤與設定值；In 頁以公式計算同一值）
import statistics as _st
_IV = {it[0]: it[4] for it in INP if it[0] != SEC}
_G_PEER = _st.median([_IV[k] for k in ("g_ntm_adbe", "g_ntm_ptc", "g_ntm_bsy", "g_ntm_trmb", "g_ntm_fig")])
G_CO_REF = 0.0983   # In 頁 g_ntm_co 是公式（情境 B FY2028 年增）；這裡只供 Sens 案例標籤的高低方向，check_autodesk.py 核對與 In 頁一致
PSG_FWD = RM["psg_stats"]["median"] * G_CO_REF / _G_PEER
RM_FWD = (RM["sens"]["ps_only"] * PSG_FWD) ** 0.5
PS_XFIG = _st.median([v for k, v in PEER.items() if k != "FIG"])   # 同業去掉 Figma 的中位（Sens 對照案）
