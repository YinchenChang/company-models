# Atlassian（TEAM）個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_atlassian.py 匯入。
# 金額 US$M；股數百萬股；每股 US$。會計年度 7 月 1 日至 6 月 30 日（FY2026＝2025-07-01 至 2026-06-30）。
# 所有數字的逐列出處見 data/facts_atlassian.csv（facts_atlassian.py 產生）。
import datetime as dt
import importlib.util
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
D = dt.datetime
SEC = "#"
TKFILE = "tokenomics_snapshot_v22.5.json"
TK = json.load(open(os.path.join(HERE, "data", TKFILE), encoding="utf-8"))
TKS = f"data/{TKFILE}（Tokenomics v22.5 快照，commit 2750785；工作單 G2.1：無 token 揭露時以快照為 Analogy）"

# ───────── 市場輸入（工作單 G14、G16 第 2 節）：一律讀資料檔，不寫死；換價時只換資料檔 ─────────
_SA = os.path.dirname(HERE)                                   # software_ai/
_sp = importlib.util.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_sp)
_sp.loader.exec_module(PX)
PXD = PX.DATE                                                 # 例 20261204
PXC = PX.close("TEAM")
PXR = PX.rf("US")
PPF = f"peer_ps_{PXD}_atlassian.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["atlassian"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["atlassian"]["own_ps"]
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "atlassian.json"), encoding="utf-8"))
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


E = "https://www.sec.gov/Archives/edgar/data/1650372/"
K26 = E + "000165037226000036/team-20260630.htm（10-K FY2026，截至 2026-06-30）"
Q1Q = E + "000165037226000054/team-20260930.htm（10-Q FY2027 第 1 季，截至 2026-09-30）"
Q1PR = E + "000165037226000049/ex991q1fy27.htm（8-K 附件 FY2027 第 1 季新聞稿，2026-11-05）"
Q4PR = E + "000165037226000031/ex991q4fy26.htm（8-K 附件 FY2026 第 4 季新聞稿，2026-08-06）"
Q3PR = E + "000165037226000024/ex991q3fy26.htm（8-K 附件 FY2026 第 3 季新聞稿）"
Q2PR = E + "000165037226000008/ex991q2fy26.htm（8-K 附件 FY2026 第 2 季新聞稿）"
Q1PR26 = E + "000165037225000064/ex991q1fy26.htm（8-K 附件 FY2026 第 1 季新聞稿，2025-10-30）"
Q4PR25 = E + "000165037225000028/ex991q4fy25.htm（8-K 附件 FY2025 第 4 季新聞稿，2025-08-07）"
TRANS = "https://s206.q4cdn.com/270053503/files/doc_financials/2027/q1/Atlassian-First-Quarter-Fiscal-Year-2027-Earnings_Transcript.pdf（FY2027 第 1 季電話會議逐字稿）"
SAS = "https://stockanalysis.com/stocks/team/statistics/（頁面標示 2026-12-06 更新）"
SAF = "https://stockanalysis.com/stocks/team/forecast/（頁面標示 2026-11-19 更新、2026-11-20 收盤價）"
YHB = "https://finance.yahoo.com/quote/TEAM/key-statistics/（頁面為 2026-10-23 收盤快取）"
VEND = "資料商整理值，非法定文件；口徑未核"
CO = "公司自訂指標、指引或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
RELJ = "software_ai/data/relmult_hist/out/atlassian.json"
PSJ = f"software_ai/data/relmult_hist/out/{PPF}"
G13TXT = ("G13（專案負責人 2026-12-02）：區間 8%–15% 由專案負責人指定；區間依據只有 2 家本 repo 同業類比（現金流量表口徑）：Adobe FY2023–FY2025 為 8.9%、8.5%、8.2%（近四季 8.0%）；"
          "HubSpot 為 19.9%、19.2%、16.9%（近四季 14.0%）。Atlassian 自身 FY2024–FY2026 為 24.8%、26.1%、24.4%（現金流量表 SBC ÷ 營收；Hist 頁），沒有下降趨勢，故收斂只有同業類比")

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-09-30＝FY2027 第 1 季末；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績最新為 2026-11-05 公布的 FY2027 第 1 季）", "日期", None, PXDATE, None, "Derived", f"software_ai/data/px/closes_{PXD}.csv 價格日；賣方共識為 2026-11-19 至 12-06 頁面值（只作對照）", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/closes_{PXD}.csv（代號 TEAM）價格日", "全批統一現價日（工作單 G14、G16）", None),
    ("val_date", "評價日（FY2027 第 1 季 10-Q 資產負債表日；DCF 標準規格 3a：新一期已申報不得沿用前一期）", "日期", None, D(2026, 9, 30), None, "Verified", Q1Q + " 資產負債表日", "照 ServiceNow 樣板：評價日移到最近一期已申報資產負債表日；FY2027 剩餘三季另設 stub（全年 FCFF 減第 1 季實績 FCFF，見 CF 頁 q1f 列）；淨現金與股數取同期（現金 9-30、股數取 10-30 封面，差異見 sh_basic）", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PXD}.csv（代號 TEAM），經 software_ai/data/tools/px.py 讀取；{PXC['source']}", "Class A 於 Nasdaq 掛牌（Class B 條件未逐項核）", None),
    ("sh_basic", "流通股數（Class A 157.719357＋Class B 94.133617，10-Q 封面 2026-10-30；含 RSA）", "百萬股", None, 251.852974, None, "Verified", Q1Q + " 封面（2026-10-30：Class A 157,719,357；Class B 94,133,617 股）", "DCF 標準規格 3a：取最新封面股數（比資產負債表日晚 30 天）。對照 2026-09-30 資產負債表 Class A 158,022,970＋Class B 94,133,617＝252.156587（差 0.303613 百萬股，約 0.12%，為 10-1 至 10-30 回購／歸屬淨額）；現金為 9-30，股數為 10-30，期間回購現金流出未扣，影響約 0.3 百萬股×股價，列 Recon", None),
    ("rsu_dil", "未歸屬 RSU（2026-09-30；全為時間型，未見 PSU）", "百萬股", None, 23.194502, None, "Verified", Q1Q + " 附註：未歸屬 RSU 期末 23,194,502 股（期初 22,306,885＋授予 4,099,212－歸屬 2,095,225－沒收／取消 1,116,370）", "全數計入評價股數（DCF 標準規格第 3 節；扣預期沒收見 forfeit）。未找到 PSU 或績效型單位", None),
    ("forfeit", "RSU 預期沒收率", "%", 0.0, 0.0, 0.166, "Assumed", Q1Q + " 附註：本季沒收 1,116,370 股，約占（期初未歸屬 22.31＋本季授予 4.10）的 4.2%；FY2026 沒收 6,075,673 股占（期初 16.58＋授予 20.01）的 16.6%（Derived；含第 3 季約 10% 人力縮編）", "基準 0%：不扣預期沒收（全數 RSU 計入評價股數，DCF 標準規格第 3 節；保守側）；10% 與 FY2026 實測 16.6% 放 Sens（10% 為 Sens 額外案，16.6% 為高案）", None),
    ("opt_n", "選擇權流通數（2026-06-30）", "百萬股", None, 0.0, None, "Verified", K26 + " 附註 16：只列 RSU 與 RSA，未見選擇權（摘要）", "未見選擇權；若有則庫藏股法淨增股數＝數量×(1 − 履約價 ÷ 現價)", None),
    ("opt_k", "選擇權加權平均履約價", "US$", None, 0.0, None, "Verified", K26 + " 同上", "無選擇權", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, "=MAX(0,opt_n*(1-opt_k/px))", None, "Derived", "庫藏股法（opt_n、opt_k、現價）", "無選擇權，為 0", None),
    ("sh_wd", "對照：最近一期稀釋加權股數（FY2027 第 1 季；GAAP 與 non-GAAP 皆 256.850，因第 1 季 GAAP 淨利為正）", "百萬股", None, 256.85, None, "Verified", Q1PR + " 損益表與 non-GAAP 調節表（稀釋股數 256,850 千股）", "DCF 標準規格 3a 兩條股數規則並存：本模型用 11-09 規則（流通＋RSU 全額），與稀釋加權差距見 Val 頁與 Sens（sh_alt）；請專案負責人裁示", None),
    ("sh_alt", "股數口徑切換（0＝流通股＋RSU 全額＋選擇權；1＝最近一期稀釋加權股數 sh_wd；只用於敏感度）", "0／1", 0, 0, 1, "Assumed", "DCF 標準規格 3a：兩條股數規則並存，差距超過 1% 時放一個 Sens 案", "基準用 11-09 規則；高案＝稀釋加權股數（較少，目標價較高）", None),
    ("cash_0", "現金與約當現金（2026-09-30；無有價證券）", "US$M", None, 1120.504, None, "Verified", Q1Q + " 資產負債表（現金 1,120,504 千美元；無有價證券列）", "不含策略性投資（另列 strat_inv）；未找到受限現金", None),
    ("strat_inv", "策略性投資帳面值（2026-09-30；非營業資產）", "US$M", 96.351, 192.702, None, "Verified", Q1Q + " 資產負債表 Strategic investments 192,702", "DCF 標準規格第 3 節：非營業權益投資以帳面值計入；低案＝折價 50%（Assumed）；P/S 主腿為股權口徑，不另加", None),
    ("debt_0", "債務本金（優先債券；2026-09-30）", "US$M", None, 1000.0, None, "Verified", Q1Q + " 附註：5.250% 2029 年債 500,000＋5.500% 2034 年債 500,000（千美元）；長期債務帳面 990,045；7.5 億美元循環信貸（至 2029-08）未動用", "營業租賃負債（2026-09-30 為 236.923）不計入（工作單 G2.5；Sens 有計入案）；無融資租賃", None),
    ("lease_op", "營業租賃負債（2026-09-30；不計入基準債務，只放 Sens 一案）", "US$M", None, 0.0, 236.923, "Verified", Q1Q + " 資產負債表：營業租賃負債流動 49,784＋非流動 187,139＝236,923（千美元）", "高案＝計入債務（DCF 標準規格 3a 未決事項：營業租賃費用已在 EBIT 內，列入債務會重複扣）", None),
    ("kd_pre", "稅前債務成本（兩檔債券票面加權）", "%", 0.0525, 0.05375, 0.065, "Derived", K26 + " 附註 11：5.250%×500＋5.500%×500＝5.375%", "票面加權；高案 6.5% 為新發行假設", None),
    ("sh_eps0", "EPS 用稀釋加權股數（FY2027 第 1 季；GAAP 稀釋）", "百萬股", None, 256.85, None, "Verified", Q1PR + "：Q1 FY2027 稀釋加權 256,850 千股", "只用於 EPS 起點；DCF 用評價股數", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], f"software_ai/data/market_params_{PXD}.json rf.US（經 px.py 讀取）：{PXR['source']}", "隨全批統一值（資料日早現價日 2 天，見 Recon 逾期標示）", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", f"market_params_{PXD}.json rf.US.date", "供逾期核對（Recon）", None),
    ("beta_sa", "原始 β：StockAnalysis（5 年）", "x", 1.03, 1.21, 1.39, "Analogy", SAS, "未載報酬頻率", None),
    ("beta_yh", "原始 β：Yahoo Finance（5 年月報酬）", "x", 1.05, 1.23, 1.41, "Analogy", YHB, "頁面為 2026-10-23 快取，距現價日較遠，標未核", None),
    ("blume_a", "Blume 調整權重", "x", 0.5, 0.67, 0.8, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", 0.9, "=AVERAGE(blume_a*beta_sa+1-blume_a,blume_a*beta_yh+1-blume_a)", 1.5, "Derived", "兩來源 Blume 調整後平均；低／高＝基準 1.14 ∓ 0.3（Analogy）", "兩來源（1.21、1.23）只差 0.02，不足以代表 β 的不確定度；低／高區間比照 docs/plan/自算產業β_20261105.md 的『β ± 0.3』規則；Sens 有低／高兩案（工作單 G12 第 2 條）", None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.1.4 第 2 節預設 5%（4–6%）", None, None),
    ("tax", "稅率（NOPAT 與損益；虧損年度不認列稅盾）", "%", 0.17, 0.24, 0.25, "Assumed", Q4PR + "：公司 non-GAAP 稅率 FY2026 24%、FY2025 26%（Interested-party）；GAAP 有效稅率無意義（FY2026 稅前 22.1、稅 75.9；美國遞延稅資產備抵 3.4 十億美元）", "未建現金稅橋：FY2026 實付所得稅 160.7（Derived，現金流量表）低於 24% 估值；聯邦 NOL 稅額效果 566.0 未入（備抵已全額）；列未做", CO),
    ("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格 v1.1.4 第 3 節：預設 3%（2–4%）", None, None),
    ("ronic_sp", "永續期 RONIC 相對 WACC 的差", "%", 0, 0, 0.05, "Assumed", "個股 DCF 標準規格：預設 RONIC＝WACC", None, None),
    ("mid", "期中慣例：年度現金流距期初", "年", None, 0.5, None, "Derived", "個股 DCF 標準規格", None, None),
    ("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "個股 DCF 標準規格：預設 25／50／25", None, None),
    ("tp_wB", "情境權重 B", "%", None, 0.5, None, "Assumed", "同上", None, None),
    ("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", None, None),
    ("w_dcf", "目標價中 DCF 的權重（其餘＝Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設 DCF 50%＋Comparable 50%", None, None),
    ("t_tgt", "折現期間：評價日 → 目標時點", "年", None, "=(tp_date-val_date)/365", None, "Derived", "(tp_date − val_date) ÷ 365", None, None),
    ("t_hold", "持有期間：股價基準日 → 目標時點", "年", None, "=(tp_date-px_date)/365", None, "Derived", "(tp_date − px_date) ÷ 365", None, None),
    ("wacc_adj", "WACC 調整（只用於敏感度；基準 0）", "%", -0.01, 0.0, 0.01, "Assumed", "個股 DCF 標準規格第 4 節：WACC ±1pt", None, None),
    ("tv_alt", "終值方法開關（0＝NOPAT 價值驅動式；1＝FCFF×(1+g) 替代法）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 4 節", "只用於敏感度；有延伸期且 ext_cx＝1 時與基準同值，無鑑別力（規格 v1.1 第 4 節），Sens 註明", None),
    ("sbc_ab", "DCF 是否加回股票薪酬（0＝不加回；1＝加回）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 1 節：預設不加回", "只用於敏感度", None),
    ("ev_floor", "DCF 情境企業價值下限（1＝以 MAX(0, EV) 計入加權用每股價值；0＝撤回）", "0／1", 0, 1, None, "Assumed", "G9-1（工作單 G13b 保留）：預設、可撤回", "三情境 EV 皆為正時不起作用；原始 EV 照列", None),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
_peers = [("mndy", "MNDY", "Monday.com", "美國 GAAP"), ("zm", "ZM", "Zoom", "美國 GAAP"), ("docu", "DOCU", "DocuSign", "美國 GAAP"), ("hubs", "HUBS", "HubSpot", "美國 GAAP"),
          ("now", "NOW", "ServiceNow", "美國 GAAP"), ("adsk", "ADSK", "Autodesk", "美國 GAAP"), ("wday", "WDAY", "Workday", "美國 GAAP")]
for _k, _t, _n, _a in _peers:
    INP.append((f"psp_{_k}", f"同業 P/S：{_n}（{_a}）（價格日 {PPD}）", "x", None, PEER[_t], None, "Derived", PSJ + f"：peers.{_t}（市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PXD}.csv）", "分母＝最新 TTM 營收；租賃處理未核", None))
INP += [
    ("ps_peer", "同業中位 P/S（" + str(PP_N) + " 家；價格日 " + PPD + "）", "x", None, "=MEDIAN(" + ",".join(f"psp_{k}" for k, *_ in _peers) + ")", None, "Derived", PSJ + f"：groups.all.peer_median_ps＝{PP['peer_median_ps']:.4f}（n_peers {PP_N}；n_stale {PP['n_stale']}）", f"Comparable 主腿；{PP_N} 家同業中位；逾期同業 {PP['n_stale']} 家（{PP_STALE}）；部分同業 TTM 營收落後一季，P/S 略偏高（見 peer_fundamentals 備註）", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, dt.datetime.fromisoformat(PPD), None, "Verified", PSJ + f"（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + f"；{PP['db_last_quarter']['n_peers']} 家同業）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", PSJ + f"：groups.all.db_last_quarter.median（n_peers {PP['db_last_quarter']['n_peers']}）", "只供 Sens 對照案；不進主模型", None),
    ("team_ps_own", "TEAM 現價日 P/S（市值÷近四季營收；" + PPD + "）", "x", None, PP_OWN, None, "Derived", PSJ + "：own_ps", "只供對照（Val 與 Recon 的現行相對值）；不進主模型", None),
    ("rel_ps_own", "TEAM 現行 P/S 相對值（現價日 TEAM ÷ 同業中位）", "x", None, "=team_ps_own/ps_peer", None, "Derived", "team_ps_own ÷ ps_peer", "只供對照；不進主模型", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RM["sens"]["ps_only"], None, "Derived", RELJ + "：sens.ps_only", "幾何平均的一個讀數；另有 Sens 單讀數案", None),
    ("rm_psg_med", "relmult_hist：PSG 相對值歷史中位數（未乘成長比）", "x", None, RM["psg_stats"]["median"], None, "Derived", RELJ + "：psg_stats.median", "只供前瞻 PSG 讀數使用", None),
    ("rm_min", "近 20 季相對 P/S 最低（係數下限）", "x", None, RM["ps_stats"]["min"], None, "Derived", RELJ + "：ps_stats.min", "規格第 5 節第 3 條：係數不得超出自身歷史範圍", None),
    ("rm_max", "近 20 季相對 P/S 最高（係數上限）", "x", None, RM["ps_stats"]["max"], None, "Derived", RELJ + "：ps_stats.max", "同上", None),
    ("g_rest27", "FY2027 剩餘三季營收年增（模型情境 B）", "%", None, "=(PL!F48-h_rev_q127)/h_rev_rem26-1", None, "Derived", "PL 頁情境 B FY2027 營收減第 1 季實績，對 FY2026 第 2 至第 4 季實績", "剩餘三季以同一年增推估，用來換算曆年", None),
    ("g_cy_co", "TEAM 未來 12 個月營收年增（曆年 2027 對 2026；模型情境 B）", "%", None, "=((h_rev_q326+h_rev_q426)*(1+g_rest27)+(h_rev_q127+h_rev_q226*(1+g_rest27))*PL!G48/PL!F48)/(h_rev_q326+h_rev_q426+h_rev_q127+h_rev_q226*(1+g_rest27))-1", None, "Derived", "Hist 頁季實績與 PL 頁情境 B FY2027、FY2028 營收", "與 DCF 用同一條營收路徑；股價基準日 2026-12-18 起 12 個月約為曆年 2027。TTM 年增 26.1% 含 DX 等併購與 Data Center 終止前的提前購買，不再使用", None),
    ("gp_mndy", "同業未來 12 個月年增：monday.com（以最近一季年增代理）", "%", None, 0.19, None, "Interested-party", "https://www.sec.gov/Archives/edgar/data/0001845338/000117891326005085/exhibit_99-1.htm（2026 年第 3 季營收年增 19%，2026-11-09）", "公司展望指向放緩；只要高於中位那一家，中位不受影響", CO),
    ("gp_zm", "同業未來 12 個月年增：Zoom（以最近一季年增代理）", "%", None, 0.0494, None, "Verified", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001585521.json（2026-10-31 季 1,290.6 ÷ 去年同季 1,229.8）", "前瞻值未取得；只要低於中位那一家，中位不受影響", None),
    ("gp_docu", "同業未來 12 個月營收年增：DocuSign（以本年度公司指引代用）", "%", None, 0.09, None, "Interested-party", "本年度公司指引約 9%（下年度指引未公布）：https://www.sec.gov/Archives/edgar/data/1261333/000126133326000108/q327ex-991er.htm", "下年度指引未公布；與本庫 Adobe、Atlassian 模型用同一個數字", "公司指引"),
    ("gp_hubs", "同業未來 12 個月營收年增：HubSpot 2027E（曆年）", "%", None, 0.1098, None, "Derived", "賣方共識：https://finance.yahoo.com/quote/HUBS/analysis（頁面 2026-12-20）：4.09B 對 3.69B，32 位", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("gp_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "%", None, 0.1869, None, "Derived", "賣方共識：https://ca.finance.yahoo.com/quote/NOW/analysis（頁面 2026-12-06）：19.26B 對 16.23B，46 位", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("gp_adsk", "同業未來 12 個月營收年增：Autodesk FY2028E（2028-01 止）", "%", None, 0.1043, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/adsk/forecast/（頁面 2026-11-18）：9.24B ÷ FY2027 指引中點 8,367.5 百萬美元 − 1；與本庫 Autodesk 模型的 g_ntm_cons 同值", "賣方預估整理值，賣方有評等與投行業務關係；本庫各模型用同一個數字", "賣方預估"),
    ("gp_wday", "同業未來 12 個月營收年增：Workday FY2028E（2028-01 止）", "%", None, 0.1044, None, "Derived", "賣方共識：https://finance.yahoo.com/quote/WDAY/analysis/（頁面 2026-11-01）：11.78B 對 10.67B，40 位；StockAnalysis 2026-12-21 擷取相同", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("g_cy_peer", "同業未來 12 個月年增中位數（7 家）", "%", None, "=MEDIAN(gp_mndy,gp_zm,gp_docu,gp_hubs,gp_now,gp_adsk,gp_wday)", None, "Derived", "上列七家中位", "兩邊同為未來 12 個月（規格第 5 節第 4 條）", None),
    ("rm_psg", "前瞻 PSG 讀數＝PSG 歷史中位數 × 未來 12 個月成長比（任一方低於 2% 時改用 P/S 讀數）", "x", None, "=IF(MIN(g_cy_co,g_cy_peer)<0.02,rm_ps,rm_psg_med*g_cy_co/g_cy_peer)", None, "Derived", "In 頁 rm_psg_med、g_cy_co、g_cy_peer", f"工具原方法用過去 12 個月成長比 {GR['value']:.2f}（TEAM {GR['company_g']:.1%}、同業 {GR['peer_median_g']:.1%}），讀數 {RM['psg_reading']:.3f}", None),
    ("rm_raw", "兩讀數幾何平均（未夾在歷史範圍內）", "x", None, "=SQRT(rm_ps*rm_psg)", None, "Derived", "In 頁 rm_ps、rm_psg", "並列用", None),
    ("rel_mult", "相對倍數係數（TEAM 對同業中位數；P/S 歷史讀數與前瞻 PSG 讀數的幾何平均，夾在近 20 季範圍內）", "x", max(RM["sens"]["low"], RM["ps_stats"]["min"]), "=MIN(rm_max,MAX(rm_min,rm_raw))", min(RM["sens"]["high"], RM["ps_stats"]["max"]), "Derived",
     RELJ + f"（方法 {RM_METHOD}，生成日 {RM_GEN}）；窗口 {_RMJ['window']['first']} 至 {_RMJ['window']['last']}，同業 {len(RM['peers'])} 家；低／高＝歷史低與高讀數夾在相對 P/S 範圍內",
     f"v0.2 改法：成長比由過去 12 個月改為兩邊都用未來 12 個月，與 DCF 同一條營收路徑。舊法係數 {RM['geo_base']:.3f}。同業沒有開發工具公司；窗口最後一季只有 {RM['ps_series'][-1]['n_peers']} 家同業有資料", None),
    ("sbc_ltm_r", "對照：近四季股票薪酬占營收", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "Hist 頁", "v0.1 的 sbc_p 基準；只作對照", None),
    (SEC, "C. 命題驅動：Cloud（按席位計價）核心營收與 AI 取代／增加席位的淨侵蝕；Data Center 依公告時程退場；AI 額度（Rovo、用量計價）按任務計價為增量；v0.2 改讀 unit_economics（S 原型：席位＋用量混合）"),
    ("g_cl_27", "FY2027 Cloud 核心營收年增（不含 AI 額度用量；第 1 季已實現）", "%", 0.23, 0.27, 0.305, "Assumed", Q1PR + "：Cloud 第 1 季 1,302.5，年增 30.6%（Derived：1,302.462÷997.708−1），FY2025、FY2026 全年 Cloud 年增 27.7%、27.9%（Derived：3,447.427÷2,698.899−1；4,410.627÷3,447.427−1）；高案＝第 1 季實績年增（不減速）；低案＝減速到 23%", "基準 27%＝第 1 季實績與逐季減速的折衷（Assumed）；公司 FY2027 Cloud 指引約 26%（Interested-party，只作對照）；含 DX（2025-11 併購）、Browser Company（2025-10）與 Data Center 遷移貢獻（CFO：第 1 季遷移貢獻 Cloud 成長約中到高個位數百分點，Interested-party）", None),
    ("g_up_28", "FY2028 Cloud 核心營收年增（不含席位侵蝕與 AI 額度；之後線性收斂到 FY2032）", "%", 0.17, 0.21, 0.25, "Assumed", "FY2027 起 DX 併購進入基期；遷移貢獻隨 Data Center 退場遞減（2028 年 3 月停止既有客戶擴增、2029 年 3 月終止維護）；無直接證據", "承重 Assumed 之一", None),
    ("g_up_32", "FY2032 Cloud 核心營收年增", "%", 0.08, 0.11, 0.14, "Assumed", "收斂假設；類比（Analogy）：本 repo ServiceNow 模型 FY2032 同口徑約 11%（未逐項重查）；無直接證據", "承重 Assumed 之一", None),
    ("dc_27", "FY2027 Data Center 營收年增", "%", -0.20, -0.10, 0.0, "Assumed", Q1PR + "：Data Center 第 1 季 390.7，年增 4.8%（Derived：390.706÷372.648−1），CFO 稱第 1 季優於指引約 33 百萬美元，來自 ASC 606 提前認列（Interested-party）；公司 FY2027 指引約 −17%（Interested-party，只作對照）", "FY2026 Data Center 年增 24.8%，含 2025-09 公告終止後的買進與提前續約（Hist 頁）；基準 −10%（Assumed，高於公司指引）；承重", None),
    ("dc_28", "FY2028 Data Center 營收年增（2028 年 3 月停止既有客戶擴增與定期授權銷售）", "%", -0.20, -0.30, -0.45, "Assumed", K26 + " 第 1 項與 1A：2026 年 3 月起不再賣給新客戶；2028 年 3 月停止既有客戶定期授權與擴增；2029 年 3 月終止維護與支援（有限例外）。逐年路徑未揭露", "區間依序為『退場較慢（低）／基準／較快（高）』", None),
    ("dc_29", "FY2029 Data Center 營收年增", "%", -0.35, -0.55, -0.70, "Assumed", "同上：2029 年 3 月終止維護與支援，FY2029 第 4 季起僅剩例外", "逐年路徑為本專案設定", None),
    ("dc_30", "FY2030 Data Center 營收年增（維護終止後僅剩例外）", "%", -0.70, -0.90, -0.97, "Assumed", "同上", "逐年路徑為本專案設定", None),
    ("dc_tail", "FY2031–FY2032 Data Center 營收年增（殘存）", "%", -0.30, -0.50, -0.70, "Assumed", "同上", "殘存營收占比極小", None),
    ("g_mk_27", "FY2027 Marketplace 與其他營收年增", "%", 0.08, 0.15, 0.27, "Assumed", Q1PR + "：第 1 季 79.0，年增 27.0%（Derived：78.982÷62.197−1）；FY2026 年增 10.0%；公司 FY2027 指引約 15%（Interested-party，只作對照）", "高案＝第 1 季年增", None),
    ("g_mk", "FY2028 起 Marketplace 與其他營收年增", "%", 0.06, 0.10, 0.14, "Assumed", "FY2025、FY2026 年增 9.9%、10.0%（Derived：300.710÷273.561−1；330.740÷300.710−1）", None, None),
    ("seat_sh", "Cloud 營收中按席位計價的占比", "%", 0.70, 0.85, 0.95, "Assumed", "10-K Item 1：Jira、Confluence、Jira Service Management、Loom 等為按使用者（席位）分級計價；席位占比未揭露（未找到）", "承重 Assumed 之一；其餘為用量與附加元件", None),
    ("repl_A", "情境 A：每年席位淨減少占比（開發者生產力提高抵銷後）", "%", 0.0, 0.005, 0.015, "Assumed", "情境設定：淨侵蝕小——AI 寫程式使每團隊席位減少，與軟體產量增加使工單與協作量增加兩方向大致抵銷", "席位淨減少率 × 席位占比 ＝ Cloud 核心營收年侵蝕", None),
    ("repl_B", "情境 B：每年席位淨減少占比", "%", 0.005, 0.015, 0.04, "Assumed", "情境設定：基準；證據只有間接——公司稱第 1 季同店席位擴增強勁、淨留存率『遠高於 120』、競爭置換席位年增逾 40%（Interested-party，定義未揭露）；席位數與留存率未揭露（未找到）", "公司說法為 Interested-party，不作依據", CO),
    ("repl_C", "情境 C：每年席位淨減少占比", "%", 0.015, 0.04, 0.07, "Assumed", "情境設定：AI 代理取代席位快", None, None),
    ("ai_rev_27", "FY2027 AI 額度與用量計價營收（Rovo 額度、用量計價；已含於 Cloud 營收）", "US$M", 0.0, 20.0, 100.0, "Assumed", TRANS + "：用量計價（UBP）功能 2026-12 初開始強制執行，CEO 稱『不是近期營收驅動力』『FY2027 不假設有意義的 UBP 營收』（Interested-party）；Rovo 已含於 Premium、Enterprise、Standard 方案（10-K 1A）", "金額未揭露（未找到）；區間為本專案設定", CO),
    ("price_0", "每計價任務（Rovo 額度）單價（FY2027）", "US$", 0.10, 0.25, 0.50, "Assumed", "公司未揭露 Rovo 額度單價與每任務價格（未找到）；區間為本專案設定，無外部錨點（未找到可查的同業每任務定價，不憑記憶引用）", "承重 Assumed 之一", None),
    ("tg_A", "情境 A：FY2028 計價任務數年增（之後線性減速）", "%", 1.0, 2.0, 3.0, "Assumed", "情境設定：放量；『agentic 自動化年增 9 倍、MCP 每日 1,500 萬次工具呼叫』（Interested-party，非計價任務）為上界參照", None, CO),
    ("tg_B", "情境 B：FY2028 計價任務數年增", "%", 0.5, 1.0, 2.0, "Assumed", "情境設定：基準", None, None),
    ("tg_C", "情境 C：FY2028 計價任務數年增", "%", 0.2, 0.5, 1.0, "Assumed", "情境設定：慢", None, None),
    ("tg_fade", "任務年增每年減速幅度（占 FY2028 年增的比例）", "%", 0.08, 0.12, 0.16, "Assumed", "無證據；使 FY2032 年增降至 FY2028 的約 52%", "承重 Assumed 之一", None),
    ("dp_A", "情境 A：每任務單價年變動", "%", -0.05, 0.0, 0.02, "Assumed", "情境設定：價格持平", None, None),
    ("dp_B", "情境 B：每任務單價年變動", "%", -0.10, -0.05, 0.0, "Assumed", "情境設定：年降 5%", None, None),
    ("dp_C", "情境 C：每任務單價年變動", "%", -0.20, -0.10, -0.05, "Assumed", "情境設定：年降 10%", None, None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "公司未揭露每任務 token（未找到）；以 Tokenomics 工作負載為類比，不標 Verified。區間豁免：tok_fresh／tok_cache／tok_dec 與 succ、mix、tk_pscale 同為每任務成本的乘數（成本＝ctx_m×token 向量×價格×tk_pscale÷succ），不另列區間；量級不確定性由 ctx_m（2／6／20，10 倍）與 tk_pscale（0.5／1／2，4 倍）涵蓋，單獨再加區間會重複計算", None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, "區間豁免：同 tok_fresh（每任務成本乘數，由 ctx_m 與 tk_pscale 涵蓋）", None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, "區間豁免：同 tok_fresh（每任務成本乘數，由 ctx_m 與 tk_pscale 涵蓋）", None),
    ("ctx_m", "代理工作流任務相對 0.1 小時任務的 token 倍數", "x", 2, 6, 20, "Assumed", "多步驟代理與跨產品檢索（Teamwork Graph）使每計價任務 token 高於基礎任務；無揭露", "承重 Assumed 之一", None),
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
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；Atlassian 稱混用多家模型並提升 token 效率（逐字稿，Interested-party），細節未揭露", "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 為組合價的 0.10 倍（route 案，Sens 有）、全 Sol 為 1.96 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間", None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", "區間豁免：同 mix_L（不單獨列區間；route 案與 tk_pscale 涵蓋）", None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", "區間豁免：同 mix_L（不單獨列區間；route 案與 tk_pscale 涵蓋）", None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與任務售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到任務售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度；1＝任務售價乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌（未計價）AI 推論成本占營收（FY2027；已含於近四季成本率）", "%", 0.005, 0.015, 0.03, "Assumed", TRANS + "：管理層稱毛利率年增約 3 個百分點（逐字稿，Interested-party），並稱以模型混用與 token 效率控制成本（Interested-party）；AI 推論未單列（未找到）", "Rovo 已含於方案內、不另收費，推論成本內嵌於成本率", CO),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 1.0, "Assumed", "『agentic 自動化年增 9 倍』（Interested-party）為上界參照；基期未載", "成本＝使用量 ×（1＋token 價格年變動）", CO),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；比率基準持平於近四季，有歷史規模經濟證據者依工作單 G3.1 延伸）"),
    ("ng_cogs", "非 GAAP 營業成本率（營收 − 公司非 GAAP 毛利；含內嵌 AI 推論）", "%", None, "=h_ngcogs_26/h_rev_26", 0.14, "Derived", "FY2026（Hist 頁；公司 non-GAAP 毛利 5,777.389 ÷ 營收 6,572.308，約 12.1%）；Q 別 non-GAAP 毛利未取得，故以全年為基期", "基準全期持平；高案 14%＝毛利下降約 2 個百分點（公司 FY2027 指引 non-GAAP 毛利率約 86.5%，即成本率約 13.5%，Interested-party，只作對照）", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量）：FY2027 起", "%", (1287.347 - 1014.104) / (5215.304 - 4358.603), "=(h_ngoi_26-h_ngoi_24)/(h_rev_26-h_rev_24)", (1996.479 - 1287.347) / (6572.308 - 5215.304), "Derived",
     "FY2024 至 FY2026 斜率：non-GAAP 營業利益 1,014.1→1,996.5、營收 4,358.6→6,572.3（Hist 頁）；non-GAAP 營業利益率 FY2024 23.3%、FY2025 24.7%、FY2026 30.4%、近四季 32.5%。低案＝FY2024→FY2025 斜率 31.9%、高案＝FY2025→FY2026 斜率 52.3%（皆為實測斜率）",
     "固定加變動成本拆分：營業利益＝近四季營業利益＋斜率×營收增量。FY2026 斜率受第 3 季約 10% 人力縮編與 FY2026 重組（約 285 百萬美元）影響，是否持續分不出來；承重 Assumed 之一", None),
    ("m_adj", "非 GAAP 營業利益率水準調整（FY2027 起，占營收；全期持續）", "%", -0.08, -0.04, 0.0, "Assumed", Q1PR + "：公司 FY2027 指引 non-GAAP 營業利益率約 25.5%（Q4PR 為約 25.0%），第 1 季實績 32.5%（Derived：575.819÷1,772.150），第 1 季指引 28.5% 對實績 32.5%；第 2 季指引約 26%（Interested-party）", "基準 −4 個百分點＝介於近四季水準（調整 0）與指引隱含全年水準（約 −8）之間的中點，證據只有第 1 季一次指引低於實績約 4 個百分點，無法驗證該中點；承重 Assumed 之一；管理層稱投資 AI 與市場進入（逐字稿，Interested-party）", CO),
    ("sbc_p", "股票薪酬占營收（現金流量表口徑；FY2027–FY2032 水準）：錨定公司 FY2027 指引", "%", 0.17, 0.189, 0.2332, "Interested-party", "https://www.sec.gov/Archives/edgar/data/1650372/000165037226000049/ex991q1fy27.htm（8-K 附件 99.1，2026-11-05）財測調節表：non-GAAP 對 GAAP 營業利益率的股票薪酬項 FY2027 為 18.9 個百分點、第 2 季 19.8", "v0.2 由近四季 23.3% 改為公司指引 18.9%：第 1 季實測已是 20.1%（356.487÷1,772.150，去年同季 24.5%）。指引只涵蓋 FY2027，之後持平為假設。高案＝近四季 1,611.9÷6,911.9＝23.3%（舊基準）；低案 17% 為 Assumed", CO),
    ("sbc_old", "SBC 舊錨點切換（0＝sbc_p 占比；1＝舊錨點：近四季 SBC＋sbc_inc×營收增量；只用於敏感度與 v0.1 回推）", "0／1", 0, 0, 1, "Assumed", "v0.1 舊做法（FY2024→FY2026 斜率 23.7%；FY2027 約 23.4%、FY2032 約 23.5%）", "高案＝v0.1 舊錨點，供比對", None),
    ("sbc_inc", "舊錨點增量股票薪酬率（營收每增 1 美元的 SBC 增量；只在 sbc_old＝1 時使用）", "%", None, "=(h_sbc_26-h_sbc_24)/(h_rev_26-h_rev_24)", None, "Derived", "FY2024 至 FY2026 斜率：SBC 1,081.4→1,606.6（Hist 頁，現金流量表）", "v0.1 做法；Atlassian 的 non-GAAP 營業利益已扣除 SBC 但未排除雇主薪資稅，薪資稅留在 non-GAAP 成本內（現金費用），故不另列", None),
    ("am_27", "FY2027 購入無形資產攤銷", "US$M", None, 120.007, None, "Verified", K26 + " 附註 8：預估攤銷 2027 120,007、2028 117,244、2029 87,814、2030 73,839、2031 31,108、其後 2,246（千美元）", "已交割併購；未交割併購依 G10 不入", None),
    ("am_28", "FY2028 購入無形資產攤銷", "US$M", None, 117.244, None, "Verified", K26 + " 同上", None, None),
    ("am_29", "FY2029 購入無形資產攤銷", "US$M", None, 87.814, None, "Verified", K26 + " 同上", None, None),
    ("am_30", "FY2030 購入無形資產攤銷", "US$M", None, 73.839, None, "Verified", K26 + " 同上", None, None),
    ("am_31", "FY2031 購入無形資產攤銷", "US$M", None, 31.108, None, "Verified", K26 + " 同上", None, None),
    ("am_32", "FY2032 購入無形資產攤銷（『其後』合計 2.246 全放此年）", "US$M", None, 2.246, None, "Assumed", K26 + " 同上：2031 年後合計 2,246，年別分配未揭露", "金額極小（占營收 0.02% 以下），不另列區間：不影響結論，豁免", None),
    ("oadj_pct", "非 GAAP 調節其他項（併購與重組費用等；不含 SBC 與購入無形資產攤銷）占營收：FY2027 起", "%", 0.0, 0.0, 0.01, "Assumed", Q4PR + "：FY2026 重組調節 279.5（占營收 4.3%，Q1 55.7、Q3 223.8），FY2025、FY2024 無；FY2027 第 1 季無（Q1PR）；2026-06-30 重組準備餘額 12.9（10-K 附註 14）", "一次性事項不持平延伸；高案＝每年 1%（再度重組）", None),
    ("dep_pct", "折舊與其他攤銷（不含購入無形資產攤銷）占營收", "%", 0.003, "=(h_da_26-h_am_26)/h_rev_26", 0.008, "Derived", "FY2026 現金流量表 D&A 140.668 扣購入無形資產攤銷 101.486（Hist 頁）", "FY2026 比率持平；Q 別 D&A 僅 Q1 FY2027 取得", None),
    ("cx_pct", "資本支出占營收（購置不動產與設備）", "%", 0.0037, 0.005, 0.010, "Assumed", "近四季資本支出 25.9（占營收 0.4%，Derived）；FY2024–FY2026 為 0.8%、0.9%、0.5%；基準 0.5%", "低案＝近四季持平；高案＝約 FY2025 比率；DCF 終值年資本支出由 c37 規則決定（ext_cx）", None),
    ("nwc_k", "營運資金流入 ÷ 營收增量（全年；遞延營收與應收等）", "x", -0.251, "=AVERAGE(h_nwc_25/(h_rev_25-h_rev_24),h_nwc_26/(h_rev_26-h_rev_25))", 0.306, "Derived", "FY2025、FY2026 兩個比率的平均（營運資金與其他＝營業現金流 − 淨利 − D&A − SBC，現金流量表；Hist 頁）", "兩年差異大（0.31／−0.25）：FY2026 含重組現金支出（金額未單獨查證）；低／高案＝兩個實測比率", None),
    ("int_y", "現金與投資收益率", "%", 0.02, 0.033, 0.045, "Assumed", "FY2026 利息收入 69.710 ÷ 期初期末現金與有價證券平均 2,088.3＝3.3%（10-K FY2026 損益表，Hist 頁）；區間為本專案設定", "只影響 EPS 與期末現金，不影響 DCF", None),
    ("bb_pct", "回購占自由現金流比例（FY2027 起）", "%", 0.6, 1.0, 1.3, "Assumed", "FY2026 回購約 1,800（約 19.1 百萬股，10-K）對自由現金流 1,319.1（營業現金流 1,353.135 − 資本支出 34.060，Derived）約 136%；FY2027 第 1 季 10-Q 回購 3.34 百萬股、583.8；授權餘額 19 億美元（2026-06-30）", "不影響 DCF（FCFF），只影響每股盈餘與期末現金", None),
    (SEC, "E. 延伸期與股票薪酬收斂（G13／G13b：FY2026 SBC 占營收 24.4% 高於 15%，適用；命名與規則同 CrowdStrike、Zscaler）"),
    ("ext_on", "是否設延伸期 FY2033–FY2037（1＝設；0＝撤回，終值接 FY2032 年底）", "0／1", 0, 1, None, "Assumed", "G13b（專案負責人 2026-12-02）：FY2032 營收年增仍高於 10% 就接永續價值不自洽；延伸期內營收年增線性收斂到 g_tv", "撤回時終值折現 6 年（FY2032 年底）；設延伸期折 11 年（FY2037 年底）", None),
    ("sbc_term", "延伸期終點（FY2037）與終值期股票薪酬（現金流量表口徑，不含雇主薪資稅）占營收", "%", 0.08, 0.115, 0.15, "Analogy", G13TXT, "區間類比、不是點估計；成品文字並列區間兩端；樣本少（2 家），且不含 repo 外大型成熟軟體公司", None),
    ("sbc_conv", "延伸期 SBC 占營收是否向 sbc_term 收斂（1＝收斂；0＝撤回，維持 FY2032 占比）", "0／1", 0, 1, None, "Assumed", "G13（專案負責人 2026-12-02）：股票薪酬維持費用化，終值期占比向成熟同業區間收斂", "隱含假設：占比下降的部分全數變成 GAAP 營業利益（non-GAAP 利益率不變、沒有改發現金薪酬）", None),
    ("sbc_cash", "延伸期 SBC 占比下降部分改發現金薪酬的比例（0＝全數變成 GAAP 營業利益；1＝全數改發現金）", "%", 0.0, 0.0, 0.5, "Assumed", "G13 第 5 條：Sens 列 50% 案", "Atlassian 的 non-GAAP 營業利益已排除 SBC，若改發現金，non-GAAP 利益率下降", None),
    ("ext_cx", "延伸期資本支出占營收是否走到終值隱含再投資水準（1＝是；0＝維持 FY2032 比率）", "0／1", 0, 1, None, "Assumed", "G13b 定稿（2026-12-02）：c37＝折舊占營收＋FY2037 營運資金淨流入占營收＋(g÷RONIC)×MAX(0,NOPAT37)÷營收37；使 FY2037 FCFF＝NOPAT×(1−g÷RONIC)", "工程決定；Sens 列 ext_cx 低案", None),
    (SEC, "F. 公司指引、賣方共識與其他對照（只作對照，不進模型）"),
    ("g_rev_g27", "指引 FY2027 總營收年增（中點約）", "%", None, 0.1375, None, "Interested-party", Q1PR + "：FY2027 總營收年增約 13.75%（Q4PR 為約 13.0%）", NOTM, CO),
    ("g_cl_g27", "指引 FY2027 Cloud 營收年增", "%", None, 0.26, None, "Interested-party", Q1PR + "：約 26.0%（Q4PR 為約 25.5%）", NOTM, CO),
    ("g_dc_g27", "指引 FY2027 Data Center 營收年增", "%", None, -0.16, None, "Interested-party", Q1PR + "：約 −16.0%（Q4PR 為約 −17.0%）", NOTM, CO),
    ("g_mk_g27", "指引 FY2027 Marketplace 與其他年增", "%", None, 0.15, None, "Interested-party", Q1PR + "：約 15.0%（Q4PR 為約 12.0%）", NOTM, CO),
    ("g_ngm27", "指引 FY2027 non-GAAP 營業利益率", "%", None, 0.255, None, "Interested-party", Q1PR + "：約 25.5%（Q4PR 為約 25.0%）", NOTM, CO),
    ("g_gm27", "指引 FY2027 GAAP 營業利益率", "%", None, 0.05, None, "Interested-party", Q1PR + "：約 5.0%（Q4PR 為約 4.5%）", NOTM, CO),
    ("g_q2_rev", "指引 FY2027 第 2 季總營收（中點）", "US$M", None, 1830.0, None, "Interested-party", Q1PR + "：1,825–1,835", NOTM, CO),
    ("g_q1_rev", "前次指引 FY2027 第 1 季總營收（中點；Q4PR 2026-08-06）", "US$M", None, 1710.0, None, "Interested-party", Q4PR + "：1,705–1,715；實績 1,772.15（Hist 頁）", "用於評估指引相對實績的偏離（只作對照）", CO),
    ("g_q1_ngm", "前次指引 FY2027 第 1 季 non-GAAP 營業利益率", "%", None, 0.285, None, "Interested-party", Q4PR + "：約 28.5%；實績 32.5%", NOTM, CO),
    ("c_tp", "賣方平均目標價（34 位；Buy）", "US$", None, 218.48, None, "Interested-party", SAS + "：average price target $218.48（34 analysts）；中位 206.61、低 150、高 480", NOTM + "；各家目標價更新日不一", SELL),
    ("c_date", "共識資料日（賣方目標價頁面更新日）", "日期", None, D(2026, 12, 6), None, "Verified", "StockAnalysis 頁面標示 Last updated：Dec 6, 2026", NOTM, None),
    ("c_rev27", "賣方共識 FY2027 營收（32 位）", "US$M", None, 7490.0, None, "Interested-party", SAF + "：7.49B（年增 14.00%；高 7.8B、低 7.4B）", NOTM + "；頁面日期 2026-11-19，早於現價日 15 個日曆日", SELL),
    ("c_eps27", "賣方共識 FY2027 non-GAAP EPS", "US$", None, 5.48, None, "Interested-party", SAF + "：5.48（高 6.24、低 5.05）", NOTM, SELL),
    ("c_rev_date", "共識營收與 EPS 資料日", "日期", None, D(2026, 11, 19), None, "Verified", "StockAnalysis 預測頁標示 Last updated：Nov 19, 2026", NOTM, None),
]
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "每年席位淨減少占比", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_tg", "FY2028 計價任務數年增", "%", ("tg_A", "tg_B", "tg_C")),
    ("scn_dp", "每任務單價年變動", "%", ("dp_A", "dp_B", "dp_C")),
    ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC")),
]

# ───────── Hist ─────────
# 欄：C FY2024, D FY2025, E FY2026, F Q1'26, G Q1'27, H Q2–Q4'26（＝FY2026 − Q1'26）, I 近四季（Q2–Q4'26＋Q1'27）, J Q2'26, K Q3'26, L Q4'26
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
HSUF = ["24", "25", "26", "q126", "q127", "rem26", "ltm", "q226", "q326", "q426"]
HLAB = ["FY2024", "FY2025", "FY2026", "Q1'26（2025-07–09）", "Q1'27（2026-07–09）", "Q2–Q4'26（FY2026 − Q1'26）", "近四季（Q2–Q4'26＋Q1'27）", "Q2'26", "Q3'26", "Q4'26"]
N = None
R_ = "rem"      # H 欄＝E−F
S_ = "sum"      # I 欄＝H＋G
# (鍵, 項目, [FY24, FY25, FY26, Q1'26, Q1'27, (rem), (ltm), Q2'26, Q3'26, Q4'26], 標記)
HIST = [
    ("cloud", "Cloud 營收", [2698.899, 3447.427, 4410.627, 997.708, 1302.462, R_, S_, 1067.027, 1132.436, 1213.456], "Verified"),
    ("dc", "Data Center 營收", [1208.498, 1467.167, 1830.941, 372.648, 390.706, R_, S_, 435.616, 560.733, 461.944], "Verified"),
    ("srv", "Server 營收（已終止銷售；FY2025 起不單列）", [177.645, 0, 0, N, N, N, N, N, N, N], "Verified"),
    ("mkt", "Marketplace 與其他營收", [273.561, 300.710, 330.740, 62.197, 78.982, R_, S_, 83.672, 93.802, 91.069], "Verified"),
    ("rev", "營收合計", [4358.603, 5215.304, 6572.308, 1432.553, 1772.150, R_, S_, 1586.315, 1786.971, 1766.469], "Verified"),
    ("subs", "訂閱營收（損益表口徑）", [3924.389, 4930.604, 6262.194, 1374.502, 1697.818, N, N, N, N, N], "Verified"),
    ("othr", "其他營收（損益表口徑）", [434.214, 284.700, 310.114, 58.051, 74.332, N, N, N, N, N], "Verified"),
    ("cogs", "營業成本（GAAP）", [803.495, 894.851, 996.830, 257.924, 261.918, R_, S_, 237.691, 262.762, 238.453], "Verified"),
    ("oi", "營業利益（GAAP）", [-117.077, -130.392, 10.355, -96.337, 188.793, R_, S_, -47.747, -56.284, 210.723], "Verified"),
    ("pt", "稅前利益", [-85.407, -98.895, 22.050, -56.324, 170.195, N, N, N, N, N], "Verified"),
    ("tx", "所得稅費用", [215.112, 157.792, 75.878, -4.454, 79.474, N, N, N, N, N], "Verified"),
    ("ni", "稅後淨利（GAAP）", [-300.519, -256.687, -53.828, -51.870, 90.721, R_, S_, -42.645, -98.389, 139.076], "Verified"),
    ("dsh", "稀釋加權股數（百萬股；GAAP）", [259.133, 261.787, 260.163, 262.991, 256.850, N, N, N, N, N], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [1081.433, 1362.222, 1606.561, 351.127, 356.487, R_, S_, 452.624, 408.335, 394.475], "Verified"),
    ("da", "折舊與攤銷（現金流量表，含購入無形資產攤銷）", [78.738, 92.375, 140.668, N, 39.654, N, N, N, N, N], "Verified"),
    ("am", "購入無形資產攤銷（非 GAAP 調節項）", [49.748, 55.517, 101.486, 13.650, 30.539, R_, S_, N, N, N], "Verified"),
    ("ppe", "購置不動產與設備（資本支出）", [33.112, 44.850, 34.060, 14.112, 5.976, R_, S_, N, N, N], "Verified"),
    ("cfo", "營業現金流", [1448.159, 1460.393, 1353.135, 128.715, 468.530, R_, S_, N, N, N], "Verified"),
    ("iinc", "利息收入（損益表）", [96.663, 112.324, 69.710, 29.845, 12.084, N, N, N, N, N], "Verified"),
    ("iexp", "利息費用（損益表）", [34.077, 30.550, 49.450, 8.636, 14.197, N, N, N, N, N], "Verified"),
    ("ngoi", "營業利益（non-GAAP）", [1014.104, 1287.347, 1996.479, 322.686, 575.819, R_, S_, 430.230, 607.223, 636.340], "Interested-party"),
    ("ngcogs", "non-GAAP 營業成本（營收 − 公司 non-GAAP 毛利）", [694.816, 771.326, 794.919, N, N, N, N, N, N, N], "Interested-party"),
    ("ngeps", "non-GAAP 稀釋 EPS（US$）", [2.93, 3.68, 5.85, 1.04, 1.65, N, N, N, N, N], "Interested-party"),
    ("rstr", "重組費用（non-GAAP 調節：營業利益口徑）", [0, 0, 279.509, 55.678, N, N, N, N, 223.831, N], "Verified"),
    ("nwc", "營運資金與其他（＝營業現金流 − 淨利 − D&A − SBC；含重組現金支出與其他非現金項）", ["=C{cfo}-C{ni}-C{da}-C{sbc}", "=D{cfo}-D{ni}-D{da}-D{sbc}", "=E{cfo}-E{ni}-E{da}-E{sbc}", N, N, N, N, N, N, N], "Derived"),
    ("rpo", "剩餘履約義務 RPO（期末，百萬美元；公司稱『約』）", [N, N, 4800, N, 4746, N, N, N, N, N], "Interested-party"),
    ("c10k", "Cloud ARR 逾 1 萬美元客戶數（期末）", [N, 51978, N, 53017, N, N, N, 55369, 55913, N], "Interested-party"),
    ("cashinv", "現金＋有價證券（期末）", [N, 2937.142, 1239.512, N, 1120.504, N, N, N, N, 1239.512], "Verified"),
    ("emp", "全職員工（期末）", [N, N, 13301, N, N, N, N, N, N, N], "Verified"),
]
