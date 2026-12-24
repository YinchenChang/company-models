# ADP（Automatic Data Processing）個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_adp.py 匯入。
# 金額 US$M；股數百萬股；每股 US$。會計年度截止 6 月 30 日（FY2027＝2026-07-01 至 2027-06-30）；評價日 2026-09-30（Q1 FY2027 季底）。
# 所有數字的逐列出處見 data/facts_adp.csv（facts_adp.py 產生）。寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。
import csv
import datetime as dt
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
D = dt.datetime
SEC = "#"
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.5.json"), encoding="utf-8"))
TKS = "data/tokenomics_snapshot_v22.5.json（Tokenomics v22.5 快照，commit 2750785；無 token 揭露時以快照為 Analogy）"

# ───────── 市場輸入：讀資料檔，不寫死；換價時只換資料檔 ─────────
_SA = os.path.dirname(HERE)                                   # software_ai/
import importlib.util as _ilu
_ps = _ilu.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py"))
PX = _ilu.module_from_spec(_ps); _ps.loader.exec_module(PX)
PXD = PX.DATE                                                  # 每週換價：讀 software_ai/data/px 下最新一份收盤檔（2026-12-21 接上）
CLOSES = f"software_ai/data/px/closes_{PXD}.csv"
_w = PX.close("ADP")
PXC = {"close": _w["close"], "date": _w["date"], "source": f"{CLOSES}（{_w['source']}；代號 ADP）"}
PXR = {"value": 0.0498, "date": "2026-12-18", "source": "美國財政部 Daily Treasury Par Yield Curve Rates（home.treasury.gov，10 Yr 欄）：2026-12-18 為 4.98%（12-17 4.99%、12-16 4.90%）", "tag": "Verified"}
PPF = f"peer_ps_{PXD}_adp.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["adp"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["adp"]["own_ps"]
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "adp.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]
RM_GEN, RM_METHOD = _RMJ["generated"], _RMJ["method_version"]
PXDATE = dt.datetime.fromisoformat(PXC["date"])
RFDATE = dt.datetime.fromisoformat(PXR["date"])
assert PXC["date"] == PPD, (PXC["date"], PPD)
PP_STALE = "、".join(PP["stale"]) if PP["stale"] else "無"
PP_N = PP["n_peers"]
PEER = PP["peers"]
GR = RM["growth_ratio"]
_aps = sorted((x["company"], x["q"]) for x in RM["ps_series"])
ADP_PS = {"min": _aps[0][0], "min_q": _aps[0][1], "max": _aps[-1][0], "n": len(_aps),
          "median": (_aps[len(_aps) // 2 - 1][0] + _aps[len(_aps) // 2][0]) / 2 if len(_aps) % 2 == 0 else _aps[len(_aps) // 2][0]}


def _tk(name):
    d = TK.get("items", TK)
    v = d[name]
    return v["values"] if isinstance(v, dict) else v


def tkv(name, idx=None):
    v = _tk(name)
    if isinstance(v, list):
        return float(v[idx if idx is not None else 0])
    return float(v)


E = "https://www.sec.gov/Archives/edgar/data/8670/"
K26 = E + "000000867026000030/adp-20260630.htm（10-K FY2026）"
K25 = E + "000000867025000037/adp-20250630.htm（10-K FY2025）"
Q1Q = E + "000000867026000044/adp-20260930.htm（10-Q Q1 FY2027）"
Q1PR = E + "000000867026000033/q1fy27exhibit99.htm（8-K 附件 99 Q1 FY2027 新聞稿，2026-10-28）"
Q4PR = E + "000000867026000025/q4fy26exhibit99.htm（8-K 附件 99 Q4／FY2026 新聞稿，2026-07-29）"
Q4PR25 = E + "000000867025000026/q4fy25exhibit99.htm（8-K 附件 99 Q4／FY2025 新聞稿，2025-07-30）"
ZEN = E + "000095014226003130/eh260857214_ex9901.htm（8-K 附件 99.1，2026-11-19：完成收購 ZenBusiness，金額未揭露）"
DIVPR = "https://s205.q4cdn.com/887941133/files/doc_news/ADP-Increases-Cash-Dividend-Marks-52nd-Consecutive-Year-of-Dividend-Increases-2026.pdf（ADP 股利新聞稿，2026-11-11）"
SAS = "https://stockanalysis.com/stocks/adp/statistics/（頁面 2026-12-05；Beta (5Y) 0.75）"
SAF = "https://stockanalysis.com/stocks/adp/forecast/（頁面 2026-12-19）"
YHS = "https://finance.yahoo.com/quote/ADP/key-statistics/（2026-12-21 擷取：Beta (5Y Monthly) 顯示「--」，未取得）"
SAFP = "https://stockanalysis.com/stocks/{t}/forecast/（2026-12-21 擷取；營收預估年增）"
VEND = "資料商整理值，非法定文件；口徑未核"
CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
RELJ = "software_ai/data/relmult_hist/out/adp.json"
PSJ = f"software_ai/data/relmult_hist/out/{PPF}"
PPS = lambda t: PSJ + f"：peers.{t}（市值＝收盤×股數，÷最新 TTM 營收；逐列來源見 data/relmult_hist/peer_ps.d/{PXD}/adp.csv）"
PSN = "分母＝最新 TTM 營收；租賃處理未核"
EXRNG = "區間豁免：每任務成本乘數，量級不確定性由 ctx_m（2／6／20，10 倍）與 tk_pscale（0.5／1／2，4 倍）涵蓋，單獨再加區間會重複計算"
MIXRNG = "三占比合計須為 100%，區間成對使用：偏便宜＝Luna 40%／Terra 50%／Sol 10%，偏貴＝Luna 10%／Terra 60%／Sol 30%（Sens 兩案三列同動，不單列）；另有全 Luna 的 route 案"

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-09-30；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績為 2026-10-28 公布的 Q1 FY2027）", "日期", None, PXDATE, None, "Derived", f"{CLOSES} 價格日；β 與賣方共識為頁面值（只作承重區間或對照）", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{CLOSES}（代號 ADP）價格日", "全批統一現價日", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 9, 30), None, "Verified", Q1Q + " 資產負債表日", "Q2 FY2027 財報預計 2027-01 下旬", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", PXC["source"], "與同業 P/S 檔同一價格日", None),
    ("sh_basic", "流通股數（10-Q 封面：2026-10-27）", "百萬股", None, 394.759, None, "Verified", Q1Q + " 封面：394,759,432 shares outstanding as of October 27, 2026", "與同業 P/S 檔同一股數；Q1 回購 2.9 百萬股（758.8）", None),
    ("rsu_dil", "未歸屬時間型 RSU（2026-09-30）", "百萬股", None, 1.288, None, "Verified", Q1Q + " 股票薪酬附註：time-based restricted stock units outstanding 1.288 百萬", "時間型 RSU 全數計入評價股數（DCF 標準規格第 3 節）", None),
    ("prsu", "績效型股票單位（PSU；2026-09-30）：基準不計，高案計入", "百萬股", 0.0, 0.0, 0.882, "Assumed", Q1Q + " 股票薪酬附註：performance-based restricted stock units outstanding 0.882 百萬", "PSU 依績效條件歸屬，基準 0；高案全數計入（每股價值下降約 0.2%）", None),
    ("forfeit", "RSU 預期沒收率", "%", 0.0, 0.0, 0.10, "Assumed", Q1Q + " 股票薪酬附註（沒收數量小）", "基準 0 為保守；高案 10%", None),
    ("opt_n", "選擇權流通數（2026-09-30）", "百萬股", None, 0.745, None, "Verified", Q1Q + " 股票薪酬附註：options outstanding 0.745 百萬", "全數以庫藏股法計入", None),
    ("opt_k", "選擇權加權平均履約價", "US$", None, 165.0, None, "Verified", Q1Q + " 股票薪酬附註：weighted average exercise price 約 165", "整批加權履約價", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, "=MAX(0,opt_n*(1-opt_k/px))", None, "Derived", "庫藏股法（opt_n、opt_k、現價）", "現價下約 0.35 百萬股", None),
    ("sh_wd", "對照：最近一期稀釋加權股數（Q1 FY2027，三個月；GAAP）", "百萬股", None, 397.6, None, "Verified", Q1PR + " 損益表：Diluted weighted average shares 397.6", "與評價股數差距見 Val；差距超過 1% 時以 Sens 一案呈現", None),
    ("sh_alt", "股數口徑切換（0＝流通股＋RSU＋選擇權庫藏股法；1＝最近一期稀釋加權股數；只用於敏感度）", "0／1", 0, 0, 1, "Assumed", "DCF 標準規格 3a：差距超過 1% 時放一個 Sens 案", "基準用現行規則；高案＝稀釋加權股數", None),
    ("cash_0", "公司自有現金與投資（Corporate investments；2026-09-30；不含受限現金）", "US$M", None, 3522.2, None, "Verified", Q1Q + " 附註（Corporate investments and funds held for clients）：現金 3,277.0＋短期有價證券 50.0＋長期有價證券 195.2＝3,522.2；受限現金 22.2 排除", "不含客戶資金（Funds held for clients 44,733.3）：客戶資金與客戶資金義務（46,039.6）對沖，其利息收入已在營收（Thesis 頁）計入，不再計入淨現金", None),
    ("acq_cash", "評價日後併購現金：ZenBusiness（金額未揭露）", "US$M", 0.0, 0.0, 1000.0, "Assumed", ZEN + "；Futurum 等報導亦未見金額（未找到）", "已於 2026-11-19 完成（8-K：completion of its acquisition）；付出現金在評價日之後、金額未揭露，故基準 0、高案 10 億美元（本專案設定的量級上限）；Q2 FY2027 10-Q 揭露後更新", None),
    ("strat_inv", "策略性投資（ADP Ventures 等）帳面值", "US$M", 0.0, 0.0, 300.0, "Assumed", Q1Q + "：未見策略性投資單列（未找到）", "以 0 計（保守）；高案 3 億美元為量級上限（Assumed）", None),
    ("debt_0", "債務本金（2026-09-30；含附買回義務）", "US$M", None, 5213.5, None, "Verified", Q1Q + " 債務附註：五檔各 10 億美元票券（1.70% 2028、1.25% 2030、4.75% 2032、4.45% 2034、5.00% 2036）＋其他 15.2；帳面長期債務 4,965.3（含折價與發行成本）；商業本票 0；附買回義務 198.3（擔保品＝長期有價證券 195.2＋現金 3.1，已計入現金與投資，故義務同列債務）", "票券 5,000＋其他 15.2＋附買回 198.3＝5,213.5", None),
    ("kd_pre", "稅前債務成本（五檔票面本金加權平均）", "%", 0.030, 0.0343, 0.040, "Derived", Q1Q + " 債務附註：(1.70＋1.25＋4.75＋4.45＋5.00)÷5＝3.43%", "低／高＝再融資成本較低／較高（Assumed）", None),
    ("sh_eps0", "Q2–Q4 FY2027 稀釋加權股數（EPS 用）", "百萬股", 393.0, 395.0, 397.0, "Assumed", Q1PR + "：Q1 稀釋加權 397.6；封面流通 394.759（10-27）", "依回購節奏推估；影響每股盈餘對照，不進 DCF", None),
    ("bb_s", "Q2–Q4 FY2027 回購金額", "US$M", 0, 1500, 2500, "Assumed", Q1Q + "：Q1 回購 758.8（2.9 百萬股）；" + K26 + "：FY2026 回購 2,083.3；授權 60 億（2026-01），2026-06-30 餘額 4,864", "基準約等於 FY2026 年度水準扣 Q1", None),
    ("dps_q2", "已宣告股利（2026-10-01 發放；每股）", "US$", None, 1.70, None, "Verified", Q1Q + "：2026-08 宣告每股 1.70", "Q2 FY2027 發放", None),
    ("dps_new", "新股利（2026-11-11 宣告，+12%，2027-01-01 起發放；每股每季）", "US$", None, 1.90, None, "Verified", DIVPR + "：quarterly dividend $1.90（前為 1.70），連續第 52 年調升", "Q3、Q4 FY2027 各發放一次", None),
    ("div_int", "評價日到目標時點之間會發放的股利（每股）", "US$", None, "=dps_q2+4*dps_new", None, "Derived", "dps_q2（2026-10-01）＋dps_new × 4（2027-01、2027-04、2027-07、2027-10）", "目標價是除息後的股價，DCF 以 ke 滾到目標時點後要扣掉期間股利（v0.2）；後三次依現行每季 1.90 美元假設，若 2027-11 再調升也在 2028-01 才發放", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], PXR["source"], "與股價日同日", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", "同上", "供逾期核對（Recon）", None),
    ("beta_sa", "原始 β：StockAnalysis（5 年）", "x", None, 0.75, None, "Verified", SAS, "Yahoo Finance 統計頁 Beta 顯示「--」（" + YHS + "），只有單一來源", None),
    ("blume_a", "Blume 調整權重", "x", 0.5, 0.67, 0.8, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整；單一來源）", "x", 0.53, "=blume_a*beta_sa+1-blume_a", 1.13, "Derived", "StockAnalysis β 的 Blume 調整；低／高＝基準 ∓ 0.3（Analogy）", "Yahoo 未取得，只用一個來源；區間比照專案『β ± 0.3』規則；Sens 有低／高兩案", None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("tax", "稅率（NOPAT 與損益）", "%", 0.21, 0.23, 0.25, "Assumed", Q4PR + "：FY2026 有效稅率 23.0%（1,316.8 ÷ 5,730.3）；" + Q1PR + "：FY2027 調整後有效稅率指引約 23%（Interested-party）", "基準 23%", None),
    ("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格 v1.0 第 3 節：預設 3%（2–4%）", None, None),
    ("ronic_sp", "永續期 RONIC 相對 WACC 的差", "%", 0, 0, 0.05, "Assumed", "個股 DCF 標準規格：預設 RONIC＝WACC", None, None),
    ("mid", "期中慣例：年度現金流距期初", "年", None, 0.5, None, "Derived", "個股 DCF 標準規格", None, None),
    ("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "個股 DCF 標準規格：預設 25／50／25", "三權重須同動；以 Sens 的三情境單獨讀數呈現", None),
    ("tp_wB", "情境權重 B", "%", None, 0.5, None, "Assumed", "同上", "同上", None),
    ("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", "同上", None),
    ("w_dcf", "目標價中 DCF 的權重（其餘＝Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設 DCF 50%＋Comparable 50%", None, None),
    ("t_tgt", "折現期間：評價日 → 目標時點", "年", None, "=(tp_date-val_date)/365", None, "Derived", "(tp_date − val_date) ÷ 365", None, None),
    ("t_hold", "持有期間：股價基準日 → 目標時點", "年", None, "=(tp_date-px_date)/365", None, "Derived", "(tp_date − px_date) ÷ 365", None, None),
    ("wacc_adj", "WACC 調整（只用於敏感度；基準 0）", "%", -0.01, 0.0, 0.01, "Assumed", "個股 DCF 標準規格第 4 節：WACC ±1pt", None, None),
    ("tv_alt", "終值方法開關（0＝NOPAT 價值驅動式；1＝FCFF×(1+g) 替代法）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 4 節", "只用於敏感度", None),
    ("sbc_ab", "DCF 是否加回股票薪酬（0＝不加回；1＝加回）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 1 節：預設不加回", "只用於敏感度", None),
    ("psp_payx", "同業 P/S：Paychex（美國 GAAP；中小企業薪資、人資外包與 PEO；5 月底年度）（價格日 " + PPD + "）", "x", None, PEER["PAYX"], None, "Derived", PPS("PAYX"), PSN + "；含 Paycor（2025-04 併購）；PEO 營收以淨額認列為主，ADP 含福利代收付總額（P/S 口徑差異，未調整）", None),
    ("psp_payc", "同業 P/S：Paycom（美國 GAAP；單一資料庫的薪資與人資 SaaS）（價格日 " + PPD + "）", "x", None, PEER["PAYC"], None, "Derived", PPS("PAYC"), PSN, None),
    ("psp_wday", "同業 P/S：Workday（美國 GAAP；大型企業人資與財務雲，按員工數訂閱；1 月底年度）（價格日 " + PPD + "）", "x", None, PEER["WDAY"], None, "Derived", PPS("WDAY"), PSN, None),
    ("psp_intu", "同業 P/S：Intuit（美國 GAAP；中小企業財務、薪資與稅務軟體；7 月底年度）（價格日 " + PPD + "）", "x", None, PEER["INTU"], None, "Derived", PPS("INTU"), PSN + "；QuickBooks Payroll 與 ADP 中小企業薪資直接競爭", None),
    ("ps_peer", "同業中位 P/S（" + str(PP_N) + " 家；價格日 " + PPD + "）", "x", None, "=MEDIAN(psp_payx,psp_payc,psp_wday,psp_intu)", None, "Derived", PSJ + f"：groups.all.peer_median_ps＝{PP['peer_median_ps']:.4f}（n_peers {PP_N}；n_stale {PP['n_stale']}）", f"Comparable 主腿；{PP_N} 家同業中位；Paylocity、TriNet、Insperity、Dayforce 不在共用收盤檔（未列入）；名單在看結果前定好，理由見 README「同業」", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, dt.datetime(2026, 12, 18), None, "Verified", PSJ + f"（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + f"；僅 {PP['db_last_quarter']['n_peers']} 家同業有該季資料，Sens 對照案）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", PSJ + f"：groups.all.db_last_quarter.median（n_peers {PP['db_last_quarter']['n_peers']}）", "只供 Sens 對照案；不進主模型", None),
    ("adp_ps_now", "ADP 現價日 P/S（市值÷近四季營收；" + PPD + "）", "x", None, PP_OWN, None, "Derived", PSJ + "：own_ps", "只供對照；不進主模型；ADP 營收含 PEO 福利代收付（零毛利，近四季約 4,705）", None),
    ("rel_ps_now", "ADP 現行 P/S 相對值（現價日 ADP ÷ 同業中位）", "x", None, "=adp_ps_now/ps_peer", None, "Derived", "adp_ps_now ÷ ps_peer", "只供對照；不進主模型", None),
    ("rm_ps", "relmult_hist：P/S 相對值歷史中位數（ps_only 讀數）", "x", None, RM["sens"]["ps_only"], None, "Derived", RELJ + "：sens.ps_only", f"近 {RM['ps_stats']['n']} 季；最低 {RM['ps_stats']['min']:.2f}、最高 {RM['ps_stats']['max']:.2f}", None),
    ("rm_psgh", "relmult_hist：PSG 相對值歷史中位數（未乘成長比）", "x", None, RM["psg_stats"]["median"], None, "Derived", RELJ + "：psg_stats.median", f"近 {RM['psg_stats']['n']} 季", None),
    ("rm_psg", "relmult_hist：psg_only 讀數（PSG 歷史中位 × TTM 成長比）", "x", None, RM["sens"]["psg_only"], None, "Derived", RELJ + f"：sens.psg_only（TTM 成長比 {GR['value']:.3f}＝ADP {GR['company_g']:.1%} ÷ 同業中位 {GR['peer_median_g']:.1%}，{GR['quarter']}）", "TTM 版只供對照（v0.2 起不進主模型）：Paychex 併入 Paycor 使截至 2026-05 的近四季成長約 17%，最新一季只有約 4.4%，TTM 同業成長被一次性併購墊高", None),
    ("pfg_payx", "同業前瞻營收年增：Paychex FY2027E（2027-05 止）", "%", None, 0.0541, None, "Derived", SAFP.format(t="payx"), "賣方共識整理值（" + VEND + "）；Derived：營收預估 ÷ 上年 − 1", SELL),
    ("pfg_payc", "同業前瞻營收年增：Paycom 2027E（曆年）", "%", None, 0.0746, None, "Derived", SAFP.format(t="payc"), "同上", SELL),
    ("pfg_wday", "同業前瞻營收年增：Workday FY2028E（2028-01 止）", "%", None, 0.1044, None, "Derived", SAFP.format(t="wday"), "v0.2 由 FY2027E（2027-01 止）11.67% 改為 FY2028E 10.44%：後者的期間才與未來 12 個月重疊；中位不受影響", SELL),
    ("pfg_intu", "同業前瞻營收年增：Intuit FY2027E（2027-07 止）", "%", None, 0.0796, None, "Derived", SAFP.format(t="intu"), "同上", SELL),
    ("rm_pg", "同業中位前瞻營收年增（四家中位）", "%", None, "=MEDIAN(pfg_payx,pfg_payc,pfg_wday,pfg_intu)", None, "Derived", "pfg_* 四列中位", "成長比的分母（v0.2 起進主模型）；分子＝本模型情境 B 的 g_own，另列賣方共識版 rel_fwd", None),
    ("cg_27", "ADP 賣方共識 FY2027E 營收年增", "%", None, 0.0609, None, "Interested-party", SAF + "：FY2027 revenue 23.28B（+6.09%）", "只供 Sens 賣方共識案的分子；" + VEND, SELL),
    ("cg_28", "ADP 賣方共識 FY2028E 營收年增", "%", None, 0.0571, None, "Interested-party", SAF + "：摘要 Revenue Next Year 24.61B（+5.71%；年度表 FY2028E 需付費，未顯示）", "只供 Sens 賣方共識案的分子；" + VEND, SELL),
    ("rm_psgf", "前瞻 PSG 讀數（PSG 歷史中位 × 前瞻成長比：ADP 賣方共識 ÷ 同業中位前瞻；只供 Sens）", "x", None, "=rm_psgh*AVERAGE(cg_27,cg_28)/rm_pg", None, "Derived", "rm_psgh × AVERAGE(cg_27, cg_28) ÷ rm_pg", "分子分母都用賣方共識；分子用賣方共識，與本模型 DCF 的成長率不同，故只作對照", None),
    ("rel_fwd", "相對倍數係數：前瞻 PSG 版（P/S 讀數與前瞻 PSG 讀數的幾何平均；只供 Sens）", "x", None, "=SQRT(rm_ps*rm_psgf)", None, "Derived", "SQRT(rm_ps × rm_psgf)", "Sens 一案以本值取代 rel_mult", None),
    ("g_own", "ADP 未來 12 個月營收年增（本模型情境 B：FY2027、FY2028 依日數加權）", "%", None, "=((DATE(2027,6,30)-(tp_date-365))*PL!F{GB}+(tp_date-DATE(2027,6,30))*PL!G{GB})/365", None, "Derived", "PL 頁情境 B 營收年增 × 目標時點前 12 個月落在兩個年度的日數", "與 DCF 用同一條營收路徑；同業分母也是前瞻年度共識，兩邊同期間", None),
    ("rm_psgn", "PSG 讀數（PSG 歷史中位 × 未來 12 個月成長比）", "x", None, "=rm_psgh*g_own/rm_pg", None, "Derived", "rm_psgh × g_own ÷ rm_pg", "成長比兩邊都用未來 12 個月（v0.2；原為 TTM 成長比）", None),
    ("rm_min", "歷史相對 P/S：近 20 季最低（係數下限）", "x", None, RM["ps_stats"]["min"], None, "Derived", RELJ + "：ps_stats.min", "係數不得低於 ADP 自己曾出現過的相對倍數", None),
    ("rm_max", "歷史相對 P/S：近 20 季最高（係數上限）", "x", None, RM["ps_stats"]["max"], None, "Derived", RELJ + "：ps_stats.max", "係數不得高於 ADP 自己曾出現過的相對倍數", None),
    ("rel_mult", "相對倍數係數（ADP 對同業中位：P/S 歷史讀數與未來 12 個月 PSG 讀數的幾何平均，夾在自身歷史最低～最高）", "x", RM["ps_stats"]["min"], "=MAX(rm_min,MIN(rm_max,SQRT(rm_ps*rm_psgn)))", RM["ps_stats"]["max"], "Derived",
     RELJ + f"（方法 {RM_METHOD}，生成日 {RM_GEN}）：SQRT(ps_only × PSG 中位 × 未來 12 個月成長比)；低／高＝ps_stats 最低／最高",
     f"同業 {len(RM['peers'])} 家；TTM 版 geo_base {RM['geo_base']:.3f} 列為 Sens 案（成長比 {GR['value']:.3f}，受 Paychex 併購 Paycor 扭曲）；賣方共識版見 rel_fwd；現行相對值 {PP_OWN / PP['peer_median_ps']:.2f} 高於近 {RM['ps_stats']['n']} 季最高 {RM['ps_stats']['max']:.2f}", None),
    ("pe_peer", "對照：同業 GAAP 本益比中位（現價 ÷ 近四季稀釋 EPS）", "x", None, 22.45, None, "Derived", "收盤 2026-12-18 ÷ SEC XBRL 近四季 EPS：Paychex 21.7、Paycom 23.2、Workday 33.2、Intuit 15.9", "只作對照，不進目標價；ADP 自身 27.6", None),
    ("eveb_peer", "對照：同業 GAAP EV／EBIT 中位（近四季）", "x", None, 16.0, None, "Derived", "收盤 2026-12-18 市值＋淨債務 ÷ SEC XBRL 近四季營業利益：Paychex 16.5、Paycom 15.5、Workday 33.7、Intuit 12.2", "只作對照，不進目標價；ADP 自身 21.0", None),
    ("ps_impl", "係數對應的 ADP P/S（同業中位 P/S × 相對倍數係數）", "x", None, "=ps_peer*rel_mult", None, "Derived", "ps_peer × rel_mult", "與 ADP 自身近 18 季 P/S（adp_ps_min／adp_ps_med）對照", None),
    ("adp_ps_min", "ADP 自身 P/S：近 18 季最低", "x", None, ADP_PS["min"], None, "Derived", RELJ + f"：groups.all.ps_series[].company 最低（{ADP_PS['min_q']}）", "只作對照，不進模型", None),
    ("adp_ps_med", "ADP 自身 P/S：近 18 季中位", "x", None, ADP_PS["median"], None, "Derived", RELJ + f"：groups.all.ps_series[].company 中位（最高 {ADP_PS['max']:.2f}）", "只作對照，不進模型", None),
    (SEC, "C. 命題驅動：雇主服務（按受薪人數計價；AI 減少白領人數拖慢每客戶受薪人數成長）、PEO（按共同雇用員工 WSE 計價）與客戶資金利息（餘額 × 收益率，收益率依再投資利率路徑滾動）分開推導"),
    ("gx_28", "FY2028 雇主服務核心營收年增：不含每客戶受薪人數成長的部分（新客戶、價格、加購與留存）", "%", 0.030, 0.040, 0.050, "Assumed", Q1PR + "：FY2027 雇主服務營收指引約 6%（含客戶資金利息）；扣利息成長後的核心約 4.8%，其中受薪人數貢獻約 0.75 個百分點（Derived）；" + Q4PR + "：FY2026 新簽約 bookings 22 億、+6%，留存率 92.1%（Interested-party）", "承重 Assumed 之一；線性收斂到 FY2033 值", None),
    ("gx_33", "FY2033 雇主服務核心營收年增（同上口徑）", "%", 0.020, 0.030, 0.040, "Assumed", "收斂假設；無直接證據", "承重 Assumed 之一", None),
    ("emp_sh", "雇主服務核心營收中按受薪人數（per employee per month）計價的占比", "%", 0.60, 0.75, 0.90, "Assumed", K26 + "：薪資與人資服務費依受薪人數、處理次數與所選模組收取；按人數計價占比未揭露（未找到）", "受薪人數成長 × 占比＝核心營收的人數貢獻", None),
    ("ppc0", "每客戶受薪人數（pays per control）年增：不含 AI 影響的勞動市場基礎值", "%", 0.0, 0.010, 0.015, "Assumed", Q4PR + "：美國每客戶受薪人數年增 FY2024 2%、FY2025 1%、FY2026 1%；" + Q1PR + "：Q1 FY2027 2%，FY2027 指引約 1%（Interested-party）", "公司 KPI 只揭露整數百分比", CO),
    ("wc_sh", "ADP 受薪人口中屬 AI 可替代白領職務的比例", "%", 0.30, 0.40, 0.50, "Assumed", "無直接揭露（未找到）；ADP 客戶涵蓋 110 萬家、約 4,200 萬名受薪者（" + K26 + "），行業組成未拆分", "AI 年減少率 × 本比例＝每客戶受薪人數與 WSE 的年侵蝕", None),
    ("repl_A", "情境 A：AI 可替代白領職務每年淨減少比例", "%", 0.0, 0.003, 0.010, "Assumed", "情境設定：減少慢（AI 主要改變工作內容、少減人）", "減少率 × 白領比例＝人數年侵蝕", None),
    ("repl_B", "情境 B：AI 可替代白領職務每年淨減少比例", "%", 0.003, 0.010, 0.020, "Assumed", "情境設定：基準；目前 ADP 的每客戶受薪人數年增仍為正（Q1 FY2027 2%），尚未見人數萎縮（Verified KPI）", "證據只有間接", None),
    ("repl_C", "情境 C：AI 可替代白領職務每年淨減少比例", "%", 0.010, 0.020, 0.040, "Assumed", "情境設定：減少快", None, None),
    ("rr_A", "情境 A：客戶資金長期再投資利率（新買入債券殖利率）", "%", 0.0425, 0.050, 0.060, "Assumed", "情境設定：利率維持高檔（約等於 2026-12-18 美國 10 年期 4.98%）", "收益率每年向此值收斂 roll 的比例", None),
    ("rr_B", "情境 B：客戶資金長期再投資利率", "%", 0.0325, 0.0425, 0.050, "Assumed", "情境設定：基準已假設降息——低於 2026-12-18 美國 10 年期 4.98%，也低於公司揭露的新買入混合殖利率約 5.3%；" + Q1PR + "：FY2027 客戶資金平均收益率指引約 3.8%（Interested-party）", "高於現行投資組合收益率 3.6%（Q1），收益率仍緩升；Sens 有只動情境 B 至 5.0% 與 5.3% 兩案", CO),
    ("rr_C", "情境 C：客戶資金長期再投資利率", "%", 0.0225, 0.0325, 0.0425, "Assumed", "情境設定：降息（再投資利率低於現行組合收益率，收益率回落）", None, None),
    ("roll", "客戶資金投資組合每年重新定價的比例", "%", 0.20, 0.30, 0.40, "Assumed", K26 + "：客戶資金分短期、延伸與長期組合，長期組合以債券階梯持有（年限分布未逐年揭露，未找到）；" + Q4PR + "：利率每變動 25bp，FY2027 稅前約變動 2,100 萬美元（Interested-party）", "重新定價比例越高，降息時收益率下跌越快", CO),
    ("g_balx", "客戶資金平均餘額年增：不含每客戶受薪人數成長的部分（薪資上漲、新客戶）", "%", 0.025, 0.035, 0.045, "Assumed", Q4PR + "：客戶資金平均餘額 FY2024 354 億、FY2025 376 億、FY2026 404 億美元（+7.4%）；" + Q1PR + "：FY2027 指引 +4–5%（Interested-party）", "餘額年增＝本列＋每客戶受薪人數年增", CO),
    ("g_wse0", "PEO 共同雇用員工（WSE）年增：不含 AI 影響", "%", 0.010, 0.020, 0.030, "Assumed", Q4PR + "：平均 WSE FY2024 72.9 萬、FY2025 74.8 萬、FY2026 76.2 萬；" + Q1PR + "：FY2027 指引約 2%（Interested-party）", "AI 侵蝕另扣（repl × wc_sh）", CO),
    ("g_rpw", "PEO 每 WSE 營收（不含福利代收付）年增", "%", 0.010, 0.020, 0.030, "Assumed", "FY2026 不含代收付的 PEO 營收 2,508.5（+4.9%）、WSE +1.9% → 每 WSE +3.0%（Derived）；FY2027 指引不含代收付 +3–5%、WSE 約 2%（Interested-party）", "", None),
    ("g_ppw", "PEO 每 WSE 福利代收付（健保、勞保）年增", "%", 0.030, 0.045, 0.060, "Assumed", "FY2026 代收付 4,607.3（+7.4%）、每 WSE +5.4%（Derived）", "代收付零毛利：影響營收、不影響利益", None),
    ("cext_y", "客戶資金延伸策略淨額（公司資金借給客戶資金的利息 − 短期融資費用；FY2028 起每年）", "US$M", -40.0, 0.0, 20.0, "Assumed", Q4PR + "：客戶資金策略淨效果 − 客戶資金利息＝FY2024 −145.7、FY2025 −115.8、FY2026 −40.2；Q1 FY2027 +3.6（Derived）", "短期利率下降時融資成本下降；低案＝回到 FY2026 水準", None),
    ("ai_rev_27", "FY2027 AI 計價營收（ADP Assist 與代理功能的加購）", "US$M", 0.0, 30.0, 150.0, "Assumed", Q1PR + " 與 " + K26 + "：ADP Assist 與 AI 代理已上線，未揭露營收（未找到）", "多數 AI 功能內嵌在既有方案，不單獨計價；區間為本專案設定", None),
    ("ai_g", "AI 計價營收年增（FY2028 起）", "%", 0.10, 0.30, 0.60, "Assumed", "無揭露；本專案設定", "", None),
    ("price_0", "每 AI 任務的等效售價（只用於換算任務數與推論成本）", "US$", 0.25, 0.50, 1.00, "Assumed", "公司未揭露每任務價格（未找到）；以 HubSpot 公開每解決任務 0.50 美元作量級類比（Analogy，不同公司、不同任務定義）", "任務數＝AI 營收 ÷ 等效售價", None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "公司未揭露每任務 token（未找到）；以 Tokenomics 工作負載為類比。" + EXRNG, None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, EXRNG, None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, EXRNG, None),
    ("ctx_m", "代理工作流任務相對 0.1 小時任務的 token 倍數", "x", 2, 6, 20, "Assumed", "多步驟工作流（薪資異常排查、合規問答）使每任務 token 高於基礎任務；無揭露", None, None),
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
    ("mix_L", "模型組合：Luna 占比", "%", 0.1, 0.2, 0.4, "Analogy", "選哪一層價格屬類比；公司未揭露使用的語言模型與用量（未找到）", MIXRNG, None),
    ("mix_T", "模型組合：Terra 占比", "%", 0.5, 0.6, 0.6, "Analogy", "同上", MIXRNG, None),
    ("mix_S", "模型組合：Sol 占比", "%", 0.1, 0.2, 0.3, "Analogy", "同上", MIXRNG, None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與任務售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到 AI 計價售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "價格與成本聯動案例", "只用於敏感度；1＝AI 營收乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌（未計價）AI 推論成本占營收（FY2027；已含於近四季成本率）", "%", 0.001, 0.004, 0.010, "Assumed", Q1Q + "：AI 推論成本未單列（未找到）", "內嵌 AI 推論成本未揭露", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 1.0, "Assumed", "無揭露；ADP Assist 使用量增加", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. Q2–Q4 FY2027 與損益、現金流驅動（GAAP 與公司調整後口徑；ADP 調整後 EBIT 不排除股票薪酬）"),
    ("q_esx", "Q2–Q4 FY2027 雇主服務核心營收年增（相對 Q2–Q4 FY2026）", "%", 0.040, 0.048, 0.055, "Assumed", "Q1 FY2027 雇主服務核心營收年增 4.8%（3,356.2 對 3,203.5，Derived）；FY2026 6.2%", "低／高＝減速／回升", None),
    ("q_peox", "Q2–Q4 FY2027 PEO 營收（不含代收付）年增", "%", 0.025, 0.035, 0.050, "Assumed", "Q1 FY2027 不含代收付 PEO 營收 576.6 對 553.9＝+4.1%（Derived）；FY2027 指引 +3–5%（Interested-party）", "", None),
    ("q_pass", "Q2–Q4 FY2027 PEO 福利代收付年增", "%", 0.050, 0.070, 0.090, "Assumed", "Q1 FY2027 代收付 1,228.6 對 1,131.0＝+8.6%（Derived）", "零毛利", None),
    ("q_bal", "FY2027 客戶資金平均餘額年增", "%", 0.035, 0.045, 0.055, "Assumed", Q1PR + "：指引 +4–5%（Interested-party）；Q1 FY2027 +5.7%（369 對 349 億，Derived）", "", None),
    ("q_yld", "FY2027 客戶資金平均收益率", "%", 0.0375, 0.0385, 0.0395, "Assumed", Q1PR + "：指引約 3.8%（Interested-party）；Q1 FY2027 3.6%、Q4 FY2026 3.5%（Verified）；新買入混合殖利率約 5.3%（Interested-party）", "FY2027 客戶資金利息＝FY2026 平均餘額 ×（1＋q_bal）× 本列；Q2–Q4＝全年 − Q1 實績", None),
    ("q_mexp", "Q2–Q4 FY2027 核心調整後 EBIT 利益率相對近四季的變動（不含客戶資金與代收付）", "%", -0.005, 0.0, 0.008, "Assumed", "Q1 FY2027 核心利益率 28.9%、上年同期 28.1%；Q2–Q4 FY2026 核心利益率 28.7%，與近四季相同（無明顯季節性；Derived）；" + Q1PR + "：FY2027 調整後 EBIT 利益率指引 +70–90bp（含客戶資金利息上升，Interested-party）", "基準 0＝近四季核心利益率持平，此時全年調整後 EBIT 利益率約 +0.9pt（指引上緣）；指引中點隱含 Q2–Q4 核心利益率約 −0.2pt；高案＝延續 Q1 的改善", None),
    ("q_cext", "Q2–Q4 FY2027 客戶資金延伸策略淨額", "US$M", -30.0, 5.0, 20.0, "Assumed", "Q1 FY2027 +3.6、Q4 FY2026 +0.1（Derived）", "", None),
    ("q_one", "Q2–Q4 FY2027 一次性項目（重組、出售資產等；GAAP 減項）", "US$M", 0.0, 0.0, 100.0, "Assumed", Q4PR + "：FY2026 一次性項目 104.6（Q4 106.1）；Q1 FY2027 0", "高案＝FY2026 水準重現", None),
    ("inc_m", "增量核心調整後 EBIT 利益率（核心營收每增 1 美元的核心調整後 EBIT 增量；FY2028 起）", "%", "=h_coreebit_ltm/h_corerev_ltm", "=(h_coreebit_26-h_coreebit_24)/(h_corerev_26-h_corerev_24)", 0.35, "Assumed",
     "核心＝營收 − 客戶資金利息 − 福利代收付；核心調整後 EBIT＝調整後 EBIT − 客戶資金策略淨效果（Hist 頁）；核心利益率 FY2024 28.2%、FY2025 28.3%、FY2026 28.5%、近四季 28.7%；FY2024→FY2026 斜率 30.8%",
     "基準＝FY2024–FY2026 斜率（小幅規模經濟）；低＝近四季利益率持平；高＝35%（加速規模經濟，Assumed）。承重 Assumed", None),
    ("ngc", "營業成本率（GAAP 營業成本扣代收付 ÷ 營收扣代收付；只決定成本與費用劃分）", "%", None, "=(h_cogs_ltm-h_pass_ltm)/(h_rev_ltm-h_pass_ltm)", None, "Derived", "近四季（Hist 頁）", "不影響營業利益", None),
    ("sbc_pct", "股票薪酬占營收（現金流量表；已含在調整後 EBIT 內，只用於現金流加回）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "近四季（Hist 頁）", "ADP 調整後 EBIT 不排除股票薪酬", None),
    ("one_pct", "一次性項目占營收（FY2028 起）", "%", 0.0, 0.0, 0.003, "Assumed", "FY2024 43.4、FY2025 19.0、FY2026 104.6（占營收 0.2%／0.1%／0.5%）", "基準 0（一次性）", None),
    ("dep_pct", "折舊與攤銷占營收", "%", 0.024, "=h_da_ltm/h_rev_ltm", 0.030, "Derived", "近四季 D&A ÷ 營收（Hist 頁）", "含資本化軟體與購入無形資產攤銷（ADP 調整後 EBIT 不排除攤銷）", None),
    ("cx_pct", "資本支出＋無形資產增加（資本化軟體等）占營收", "%", 0.028, "=(h_ppe_ltm+h_intan_ltm)/h_rev_ltm", 0.035, "Derived", "近四季：資本支出＋Additions to intangibles（Hist 頁）；FY2024／FY2025／FY2026 為 2.9%／2.7%／3.0%", "低／高＝Assumed", None),
    ("nwc_k", "營運資金與其他非現金項流入 ÷ 營收增量（全年）", "x", -0.10, 0.0, 0.05, "Assumed", "營運資金（營業現金流 − 淨利、折舊攤銷、SBC、遞延所得稅）FY2024 −362.4、FY2025 −25.5、FY2026 42.8（Hist 頁）", "無穩定方向，基準 0", None),
    ("nwc_sr", "Q2–Q4 營運資金流入 ÷ Q2–Q4 營收（季節性）", "%", 0.02, "=h_nwc_s26/h_rev_s26", 0.06, "Derived", "Q2–Q4 FY2026（FY2026 減 Q1 FY2026；Hist 頁）", "Q1 為現金淡季（Q1 FY2027 −777.0）；Q2–Q4 回補", None),
    ("int_y", "公司自有現金與投資收益率（其他利息收入 ÷ 公司自有現金與投資）", "%", 0.020, 0.030, 0.040, "Assumed", "FY2026 其他利息收入 92.9（Q4PR；不含延伸給客戶資金的部分）÷ 公司自有現金與投資約 35 億＝2.7%（Derived）", "", None),
    ("div_g", "每股股利年增（FY2028 起）", "%", 0.04, 0.08, 0.12, "Assumed", DIVPR + "：+12%（1.70→1.90）；FY2024–FY2026 股利支付 2,183.1→2,626.3（Verified）", "股利總額＝上年 ×（1＋本列）；回購使股數下降的節省不計（保守，避免與回購循環參照）", None),
    ("bb_pct", "回購占（自由現金流 − 股利）的比例（FY2028 起）", "%", 0.5, 0.8, 1.0, "Assumed", "FY2026 回購 2,083.3 對自由現金流 4,776.1 − 股利 2,626.3＝2,149.8（97%，Derived）", "", None),
    ("peo_ish", "客戶資金利息歸屬 PEO 分部的比例（分部對帳用）", "%", None, "=h_fhcpeo_26/h_fhc_26", None, "Derived", K26 + " 分部附註：FY2026 客戶資金利息 1,354.8，其中 PEO 12.4", "只用於分部列", None),
    (SEC, "E. 公司指引與賣方共識（Interested-party；只在 Recon 對照，不進基準）"),
    ("g_revg27", "指引 FY2027 營收年增（約 6%）", "%", None, 0.06, None, "Interested-party", Q1PR + "：FY2027 revenue growth of approximately 6%（2026-10-28 重申）", NOTM, CO),
    ("g_rev27", "指引 FY2027 營收（FY2026 × (1＋約 6%)）", "US$M", None, "=h_rev_26*(1+g_revg27)", None, "Interested-party", "同上", NOTM, CO),
    ("g_mexp27", "指引 FY2027 調整後 EBIT 利益率擴張（70–90bp 中點）", "%", None, 0.008, None, "Interested-party", Q1PR + "：adjusted EBIT margin expansion of 70 to 90 basis points", NOTM, CO),
    ("g_ngm27", "指引 FY2027 調整後 EBIT 利益率（FY2026 26.8%＋擴張）", "%", None, "=h_ngoi_26/h_rev_26+g_mexp27", None, "Interested-party", "同上", NOTM, CO),
    ("g_fhc27", "指引 FY2027 客戶資金利息（15.9–16.1 億中點）", "US$M", None, 1600.0, None, "Interested-party", Q1PR + "：client funds interest revenue of $1.59 billion to $1.61 billion", NOTM, CO),
    ("g_epsg27", "指引 FY2027 調整後 EPS 年增（10–12% 中點）", "%", None, 0.11, None, "Interested-party", Q1PR + "：adjusted diluted EPS growth of 10% to 12%", NOTM, CO),
    ("g_fcfm27", "近四季自由現金流率（營業現金流 − 資本支出 − 無形資產增加）÷ 營收", "%", None, "=(h_cfo_ltm-h_ppe_ltm-h_intan_ltm)/h_rev_ltm", None, "Derived", "Hist 頁近四季", "對照用實績（公司未提供 FY2027 自由現金流指引，未找到）", None),
    ("c_tp", "賣方平均目標價（20 位；Hold）", "US$", None, 314.06, None, "Interested-party", SAF + "：average price target $314.06（20 analysts，Hold）", NOTM, SELL),
    ("c_rev27", "賣方共識 FY2027 營收", "US$M", None, 23280.0, None, "Interested-party", SAF + "：FY2027 revenue 23.28B（+6.09%）", NOTM, SELL),
    ("c_eps27", "賣方共識 FY2027 EPS", "US$", None, 12.37, None, "Interested-party", SAF + "：FY2027 EPS 12.37", NOTM, SELL),
    ("c_date", "共識資料日", "日期", None, D(2026, 12, 19), None, "Verified", "StockAnalysis 頁面日", NOTM, None),
]
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "AI 可替代白領職務每年淨減少比例", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_rr", "客戶資金長期再投資利率", "%", ("rr_A", "rr_B", "rr_C")),
    ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC")),
]

# ───────── Hist ─────────
# 欄：C FY2024, D FY2025, E FY2026, F Q1 FY2026, G Q1 FY2027, H Q2–Q4 FY2026（＝FY2026 − Q1 FY2026）, I 近四季（＝H＋G）, J Q4 FY2026
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J"]
HSUF = ["24", "25", "26", "q126", "q127", "s26", "ltm", "q426"]
HLAB = ["FY2024", "FY2025", "FY2026", "Q1 FY2026", "Q1 FY2027", "Q2–Q4 FY2026", "近四季（Q2–Q4 FY2026＋Q1 FY2027）", "Q4 FY2026"]
N = None
d, s, T = "d", "sum", "T"      # d＝E−F；sum＝H＋G；T＝套用本列樣板（逐欄）
# (鍵, 項目, [FY24, FY25, FY26, Q1'26, Q1'27, Q2–Q4'26, 近四季, Q4'26], 標記, 樣板)
HIST = [
    ("core", "營收：雇主服務核心（Revenues, other than interest on funds held for clients and PEO revenues）", [11953.6, 12692.2, 13476.8, 3203.5, 3356.2, d, s, 3342.1], "Verified", None),
    ("fhc", "營收：客戶資金利息（Interest on funds held for clients）", [1024.7, 1189.1, 1354.8, 286.8, 329.3, d, s, 355.4], "Verified", None),
    ("peo", "營收：PEO（含福利代收付）", [6224.3, 6679.6, 7115.8, 1684.9, 1805.2, d, s, 1776.3], "Verified", None),
    ("rev", "營收合計", [19202.6, 20560.9, 21947.4, 5175.2, 5490.7, d, s, 5473.8], "Verified", None),
    ("pass", "PEO 福利代收付（零毛利；PEO pass-through costs）", [3975.9, 4289.0, 4607.3, 1131.0, 1228.6, d, s, 1180.2], "Verified", None),
    ("peox", "PEO 營收（不含代收付）", [T, T, T, T, T, T, T, T], "Derived", "={c}{peo}-{c}{pass}"),
    ("corerev", "核心營收＝營收 − 客戶資金利息 − 福利代收付", [T, T, T, T, T, T, T, T], "Derived", "={c}{rev}-{c}{fhc}-{c}{pass}"),
    ("cogs", "營業成本（GAAP；Operating expenses，含代收付）", [10476.7, 11097.3, 11760.2, 2836.1, 2965.2, d, s, 2962.5], "Verified", None),
    ("sga", "銷售、一般與管理費用（GAAP）", [3778.9, 4051.7, 4408.2, 1006.3, 1062.8, d, s, 1252.3], "Verified", None),
    ("intexp", "利息費用（GAAP；含客戶資金短期融資）", [361.4, 455.9, 459.3, 135.4, 148.1, d, s, 121.0], "Verified", None),
    ("pt", "稅前利益", [4872.3, 5310.1, 5730.3, 1307.5, 1454.9, d, s, 1257.8], "Verified", None),
    ("tx", "所得稅費用", [1120.3, 1230.4, 1316.8, 294.5, 329.7, d, s, 279.2], "Verified", None),
    ("ni", "稅後淨利（GAAP）", [3752.0, 4079.7, 4413.5, 1013.0, 1125.2, d, s, 978.6], "Verified", None),
    ("eps", "EPS 稀釋（GAAP；US$）", [9.10, 9.98, 10.94, 2.49, 2.83, N, N, 2.45], "Verified", None),
    ("dsh", "稀釋加權股數（百萬股）", [412.2, 408.7, 403.3, 406.5, 397.6, N, N, 399.7], "Verified", None),
    ("ngoi", "調整後 EBIT（公司口徑；含股票薪酬費用、含客戶資金策略淨效果）", [4890.1, 5347.1, 5874.6, 1318.3, 1470.0, d, s, 1372.0], "Interested-party", None),
    ("ngeps", "調整後稀釋 EPS（US$）", [9.18, 10.01, 11.12, 2.49, 2.82, N, N, 2.64], "Interested-party", None),
    ("one", "一次性項目（調整後與 GAAP 之差的營業部分：重組、出售資產損益等）", [43.4, 19.0, 104.6, 0.0, 0.0, d, s, 106.1], "Interested-party", None),
    ("oii", "其他利息收入（All other interest income；公司自有資金）", [97.0, 94.2, 92.9, 22.8, 27.6, d, s, 29.5], "Interested-party", None),
    ("oie", "其他利息費用（All other interest expense；公司債）", [71.4, 114.8, 141.0, 33.6, 45.6, d, s, 41.8], "Interested-party", None),
    ("cfni", "客戶資金策略淨效果（客戶資金利息＋延伸給客戶資金的公司資金利息 − 短期融資費用）", [879.0, 1073.3, 1314.6, 263.7, 332.9, d, s, 355.5], "Interested-party", None),
    ("cext", "客戶資金延伸策略淨額＝策略淨效果 − 客戶資金利息", [T, T, T, T, T, T, T, T], "Derived", "={c}{cfni}-{c}{fhc}"),
    ("oi", "營業利益（GAAP 推導）＝調整後 EBIT − 一次性項目", [T, T, T, T, T, T, T, T], "Derived", "={c}{ngoi}-{c}{one}"),
    ("coreebit", "核心調整後 EBIT＝調整後 EBIT − 客戶資金策略淨效果", [T, T, T, T, T, T, T, T], "Derived", "={c}{ngoi}-{c}{cfni}"),
    ("sbc", "股票薪酬（現金流量表）", [243.5, 266.1, 242.6, 58.7, 67.2, d, s, N], "Verified", None),
    ("da", "折舊與攤銷", [561.9, 582.4, 585.9, 146.7, 155.0, d, s, N], "Verified", None),
    ("dtax", "遞延所得稅（現金流量表）", [-37.4, 37.0, 156.4, 64.8, 80.6, d, s, N], "Verified", None),
    ("cfo", "營業現金流", [4157.6, 4939.7, 5441.2, 642.3, 651.0, d, s, N], "Verified", None),
    ("ppe", "資本支出（Capital expenditures）", [208.4, 168.7, 196.6, 46.7, 52.7, d, s, N], "Verified", None),
    ("intan", "無形資產增加（Additions to intangibles；資本化軟體等）", [355.0, 378.3, 468.5, 94.1, 117.1, d, s, N], "Verified", None),
    ("div", "股利支付", [2183.1, 2398.9, 2626.3, 626.7, 677.0, d, s, N], "Verified", None),
    ("bb", "庫藏股買回", [1231.7, 1280.5, 2083.3, 366.0, 758.8, d, s, N], "Verified", None),
    ("nwc", "營運資金與其他非現金項合計（＝營業現金流 − 淨利 − 折舊攤銷 − SBC − 遞延所得稅）", [T, T, T, T, T, T, T, N], "Derived", "={c}{cfo}-{c}{ni}-{c}{da}-{c}{sbc}-{c}{dtax}"),
    ("fcf", "自由現金流＝營業現金流 − 資本支出 − 無形資產增加", [T, T, T, T, T, T, T, N], "Derived", "={c}{cfo}-{c}{ppe}-{c}{intan}"),
    ("bal", "客戶資金平均餘額（US$B）", [35.4, 37.6, 40.4, 34.9, 36.9, N, N, 41.0], "Interested-party", None),
    ("yld", "客戶資金平均收益率", [0.029, 0.032, 0.034, 0.033, 0.036, N, N, 0.035], "Interested-party", None),
    ("ppc", "美國每客戶受薪人數年增（pays per control）", [0.02, 0.01, 0.01, 0.0, 0.02, N, N, 0.01], "Interested-party", None),
    ("wse", "PEO 平均共同雇用員工（千人）", [729, 748, 762, 754, 771, N, N, 775], "Interested-party", None),
    ("fhcpeo", "客戶資金利息：歸屬 PEO 分部（分部附註）", [N, N, 12.4, N, N, N, N, N], "Verified", None),
    ("seg_es", "分部營收：雇主服務（Employer Services）", [12980.8, 13883.1, 14831.4, 3491.2, 3685.4, d, s, 3696.7], "Verified", None),
    ("seg_peo", "分部營收：PEO 服務（PEO Services）", [6233.6, 6690.4, 7128.1, 1687.5, 1808.1, d, s, 1779.5], "Verified", None),
    ("seg_oth", "分部營收：其他與沖銷（Other）＝營收合計 − 兩分部", [T, T, T, T, T, T, T, T], "Derived", "={c}{rev}-{c}{seg_es}-{c}{seg_peo}"),
]
