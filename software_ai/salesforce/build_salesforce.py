#!/usr/bin/env python3
"""Salesforce 個股模型 v0.7（原型 S：按席位計價；命題＋營收分部 → 損益表 → FCFF DCF＋Comparable）。
用法：python3 build_salesforce.py <raw.xlsx> [--sens data/sens_v01.json] [--rowmap rowmap.json]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。
"""
import datetime, hashlib, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName

OUT = sys.argv[1]
SENS = sys.argv[sys.argv.index("--sens") + 1] if "--sens" in sys.argv else None
KREQ = sys.argv[sys.argv.index("--kreq") + 1] if "--kreq" in sys.argv else None
ROWMAP = sys.argv[sys.argv.index("--rowmap") + 1] if "--rowmap" in sys.argv else None
VER, VDATE = "0.7", "20261229"
# 工作單 G15：財報滾入分組開關（影響拆解與回復用）。預設全開＝v0.4；G15_STEPS="" 以 v0.3 的輸入與營收公式重建（回復方式，可重現 v0.3 數字）。
#   rev＝營收（前三季實績＋Q4 季節性；關閉＝上半年實績＋下半年假設）；cost＝費用率基準期（前三季；關閉＝上半年）；bs＝資產負債表（2026-10-31；關閉＝2026-07-31）；
#   sh＝股數（ASR 已結算 -30M；關閉＝ASR 未結算且區間 -40M～0）；acq＝併購假設（Q4 併購增量 0；關閉＝acq27 全年 200M）；oth＝其他（股利、股票薪酬占比、業外淨額、EPS 股數、cRPO 指引、指引對照列等）
STEPS = {x for x in os.environ.get("G15_STEPS", "rev,cost,bs,sh,oth,acq").split(",") if x}
assert STEPS <= {"rev", "cost", "bs", "sh", "oth", "acq"}, STEPS
FULL = STEPS == {"rev", "cost", "bs", "sh", "oth", "acq"}
_IMPP = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "impact_v04.json")   # 影響拆解（impact_v04.py 產生；文字引用其數字）
IMP = json.load(open(_IMPP, encoding="utf-8"))["rows"] if os.path.exists(_IMPP) else None
_HERE = os.path.dirname(os.path.abspath(__file__)); _SA = os.path.dirname(_HERE)   # 外部稽核優化 W3-9（2026-11-23）：輸入檔路徑由寫死的容器路徑改為相對於本腳本位置
# 市場輸入（工作單 G14）：一律讀資料檔，不寫死（現價、rf：data/tools/px.py；同業 P/S：peer_ps_<日期>_salesforce.json；相對倍數：relmult_hist/out/salesforce.json）
import importlib.util
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXD = PX.DATE   # 例 20261202
PPF = f"peer_ps_{PXD}_salesforce.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PP = _PPJ["companies"]["salesforce"]["groups"]["all"]
PPD = _PPJ["as_of"]
PXC = PX.close("CRM"); PXR = PX.rf("US")
PXDATE = datetime.date.fromisoformat(PXC["date"]); RFDATE = datetime.date.fromisoformat(PXR["date"])
assert PXC["date"] == PPD, (PXC["date"], PPD)
PP_STALE = "、".join(PP["stale"]) if PP["stale"] else "無"
_RMJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "salesforce.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]; RM_GEN = _RMJ["generated"]; RM_METHOD = _RMJ["method_version"]
TK = json.load(open(os.path.join(_HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); YEL = PatternFill("solid", fgColor="FFF2CC"); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

# ---------------------------------------------------------------- In 頁
D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
Q2PR = "Q2 FY27 財報新聞稿（8-K 2026-08-26 附件 99.1）https://s205.q4cdn.com/626266368/files/doc_financials/2027/q2/CRM-Q2-FY27-Earnings-Press-Release.pdf"
Q3PR = "Q3 FY27 財報新聞稿（8-K 2026-12-02 附件 99.1）https://www.sec.gov/Archives/edgar/data/1108524/000110852426000258/crm-q3fy27xexhibit991.htm（數字取自工作單 G15 第 2、8 節，由專案主串讀原文列出；本建置者未自行開原文）"
# Q3→Q4 歷史季節性（工作單 G15 第 8 節 (d)；各年 Q3、Q4 財報新聞稿，SEC 原文；US$M）。FY2026 Q4 含 Informatica 併入，列出但不進基準
SEAS = {"sub": {"FY2024": (8141, 8748), "FY2025": (8879, 9451), "FY2026": (9726, 10675)},
        "ps": {"FY2024": (579, 539), "FY2025": (565, 542), "FY2026": (533, 526)}}
_gq = lambda k, ys: [SEAS[k][y][1] / SEAS[k][y][0] - 1 for y in ys]
SEAS_BASE_YEARS = ("FY2024", "FY2025")
SUB_G = _gq("sub", SEAS_BASE_YEARS); PS_G = _gq("ps", SEAS_BASE_YEARS)
SUB_LOW, SUB_BASE, SUB_HIGH = round(min(SUB_G), 4), round(sum(SUB_G) / 2, 4), round(max(SUB_G), 4)   # 0.0644／0.0695／0.0746
PS_LOW, PS_BASE, PS_HIGH = round(min(PS_G), 4), round(sum(PS_G) / 2, 4), round(max(PS_G), 4)         # -0.0691／-0.0549／-0.0407
SEAS_TXT = "；".join("%s 訂閱與支援 %d→%d（%+.2f%%）、專業服務 %d→%d（%+.2f%%）%s" % (y, *SEAS["sub"][y], (SEAS["sub"][y][1] / SEAS["sub"][y][0] - 1) * 100, *SEAS["ps"][y], (SEAS["ps"][y][1] / SEAS["ps"][y][0] - 1) * 100, "" if y in SEAS_BASE_YEARS else "（Q4 含 Informatica 併入，不進基準）") for y in SEAS["sub"])
INP = []  # (key,label,unit,lo,base,hi,tag,source,incentive)


def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    INP.append((key, label, unit, lo, base, hi, tag, src, inc))


add("px_date", "股價基準日（收盤）", "日期", None, PXDATE, None, D0, f"software_ai/data/px/closes_{PXD}.csv（代號 CRM；{PXC['source']}）")
add("px", "現價（%s 收盤）" % PXC["date"], "US$/股", None, PXC["close"], None, D0, f"software_ai/data/px/closes_{PXD}.csv（代號 CRM），經 software_ai/data/tools/px.py 讀取")
add("sh_out", "流通股數（10-Q 封面，2026-11-27）", "M股", None, 796.0, 819.0, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）封面 796M 股；$25.0B ASR 於 10 月最終結算，合計 133M 股已全數反映。高＝Q1 FY27 封面 819M，只作敏感度")
add("rsu_vest", "限制性股票：未歸屬流通數（全額計入，不扣預期沒收）", "M股", 34, 40, None, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）股權報酬附註：未歸屬 40M、預計歸屬 34M。v0.6 由 34 改 40：本庫規則是限制性股票全額計入，與 ServiceNow、Workday 同口徑；低＝扣預期沒收")
add("opt_n", "選擇權流通數（2026-10-31）", "M股", None, 6, None, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）股權報酬附註")
add("opt_k", "選擇權加權平均履約價（2026-10-31）", "US$/股", None, 200.15, None, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）股權報酬附註；庫藏股法：淨股數＝數量×max(0,1−履約價÷現價)")
add("asr_sh", "ASR 再交付股數（已含於封面股數，設 0）", "M股", None, 0, None, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）：ASR 於 2026 年 10 月最終結算，封面股數日 2026-11-27 晚於結算日；另扣會重複")
_BS = "bs" in STEPS; _BSD = "2026-10-31" if _BS else "2026-07-31"; _BSP = (Q3PR if _BS else Q2PR) + " 資產負債表"
add("cash", f"現金及約當現金（{_BSD}）", "US$M", None, 6624 if _BS else 8310, None, D0, _BSP + ("（2026-01-31：7,327）" if _BS else ""))
add("msec", f"有價證券（{_BSD}）", "US$M", None, 702 if _BS else 3093, None, D0, _BSP + ("（2026-01-31：2,238）" if _BS else ""))
add("strat", f"策略投資（{_BSD}）", "US$M", None, 12226 if _BS else 11324, None, D0, _BSP + ("（2026-01-31：7,591）" if _BS else ""))
add("div_q4", "已除息未支付的季股利（登記日 2026-12-17、2027-01-07 支付；每股 0.44）", "US$M", None, 350.24, None, D0, "Salesforce 2026-12-03 公告：每股 0.44 美元 × 流通股 796.0 百萬；現價已除息，自現金扣除")
add("acq_li", "期後已付現的併購：Listen Labs（2026-11）", "US$M", None, 1900, None, D0, "Q3 FY27 10-Q 附註 13 期後事項；併入的業務沒有計入營收預測，所以這一扣使目標價偏保守")
add("strat_hc", "策略投資計入淨現金的比例", "比例", 0.5, 1.0, 1.0, AS, "預設全額計入（帳面）；低端打五折反映流動性與評價風險；判斷題")
add("debt", "債務本金（2026-10-31；流動為 0）", "US$M", None, 39500, None, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）債務附註本金合計 39,500（帳面值 39,295，差額為折價與發行成本）；標準規格 3a 用本金")
add("lease", "融資租賃負債（營業租賃不計）", "US$M", None, 560, None, D0, "Q3 FY27 10-Q（2026-12-03 申報，SEC 0001108524-26-000260）租賃附註；營業租賃 2,408 不計入淨債務（美國準則口徑）")
add("bs_date", "資產負債表日", "日期", None, datetime.date(2026, 10, 31), None, D0, "Q3 FY27 10-Q（SEC 0001108524-26-000260）；用於把現金滾到評價日（Val 頁 cash_roll）")
_O = "oth" in STEPS
add("dps", "每股股利：評價日到目標日之間除息的四季（每季 0.44）", "US$/股", None, 1.76, None, DE, "Q3 FY27 10-Q 股利表：FY2027 前三季每季宣告 0.44 美元（Verified）× 4；後續是否調升未公布，持平為假設。v0.6 由 FY2026 的 1.664 改：每股價值滾到目標日時，該扣的是這 12 個月會發的股利")
add("rf", "無風險利率（10 年美債）", "比例", 0.045, PXR["value"], 0.055, PXR["tag"], f"software_ai/data/market_params_{PXD}.json rf.US（經 px.py 讀取）：{PXR['source']}；敏感度低／高為固定區間 4.5%／5.5%")
add("rf_date", "無風險利率資料日期", "日期", None, RFDATE, None, D0, f"market_params_{PXD}.json rf.US.date")
add("data_date", "資料截止日", "日期", None, datetime.date(2026, 12, 24), None, D0, "現價為財報公布後收盤；財報實績滾入 Q3 FY27（截至 2026-10-31，2026-12-02 公布）")
add("build_date", "成品日", "日期", None, datetime.date(2026, 12, 29), None, D0, "本版建置日")
if _O:
    add("crpo_g", "Q4 FY27 cRPO 年增指引（固定匯率約 10%；名目約 9%，匯率影響 −300M）", "比例", None, 0.10, None, IP, Q3PR + "。Q3 FY27 實績 cRPO 33.6B，年增 14%（固定匯率 15%），高於 Q2 新聞稿的 Q3 指引 14%：失效條件未觸發；本列改記 Q4 指引", "公司指引")
else:
    add("crpo_g", "Q3 FY27 cRPO 年增指引（固定匯率；不含 Contentful 與 Fin）", "比例", None, 0.14, None, IP, "Q2 FY27 新聞稿 Q3 指引", "公司指引")
add("beta_raw", "Beta（5 年，單一來源）", "—", 1.0, 1.23, 1.4, D0, "StockAnalysis CRM statistics 2026-11-15；規格要兩來源取 Blume 中位數，本次只取得一個（未找到第二來源）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.0, 0.012, 0.02, AS, "對照：Q3 FY27 10-Q 加權平均利率 4.64%，低於 rf＋利差，因票面為發行時利率（Recon 對照）；負債權重約 19%，影響小")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("tax", "稅率（用於 NOPAT）", "比例", 0.18, 0.21, 0.25, IP, "公司 FY2027 non-GAAP 稅率 20.5%（Q2、Q3 FY27 新聞稿，未變）；GAAP 有效稅率 FY2026＝2,063÷9,520＝21.7%（Derived）；Q3 FY27 前三季實際 GAAP 有效稅率 2,323÷9,990＝23.3%、公司指引 GAAP 稅率 Q4 約 21.3%、FY27 約 23.0%（含策略投資利得的稅）；基準 21% 不變，區間 18%–25% 已涵蓋 GAAP 讀數" if _O else "公司 FY2027 non-GAAP 稅率 20.5%（Q2 FY27 新聞稿）；GAAP 有效稅率 FY2026＝2,063÷9,520＝21.7%（Derived）", "公司自訂 non-GAAP 稅率")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
PSS = RM["ps_series"][-1]; PS_ST = RM["ps_stats"]; PSG_MED = RM["psg_stats"]["median"]
# v0.6（2026-12-24）相對倍數三項修正：
#  (1) 成長比兩邊改為同一期間（未來一年）。v0.5 用過去 12 個月：本公司 11%～12% 含 2025-11 併入的 Informatica（不含約 9%），且與 DCF 用的 FY2028 成長不是同一組數字。
#  (2) 係數夾在本公司近 20 季相對 P/S 的最低到最高之間，不外推到沒發生過的水準；未夾的值並列在 rel_raw 與 Val 頁方法對照表。
#  (3) 本公司成長直接引用 PL 頁情境 B，DCF 與同業法因此用同一組成長。
_GOWN = "=@G_OWN@"   # 引用 PL 頁，由程式填，不進輸入表
add("g_own", "本公司未來一年營收年增（PL 頁情境 B 的 FY2028；與 DCF 同一組）", "比例", None, _GOWN, None, DE, "PL 頁情境 B：FY2028E 營收 ÷ FY2027E 營收 − 1；公司 Q4 FY27 指引年增 8%–10%、cRPO 固定匯率約 10% 為對照，FY2028 指引未公布")
add("pg_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "比例", None, 0.1869, None, DE, "賣方共識：https://ca.finance.yahoo.com/quote/NOW/analysis（頁面 2026-12-06）：19.26B 對 16.23B，46 位", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）")
add("pg_adbe", "同業未來 12 個月營收年增：Adobe FY2027E（2027-11 止）", "比例", None, 0.0524, None, DE, "賣方共識：https://stockanalysis.com/stocks/adbe/forecast/（頁面 2026-12-14）", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）")
add("pg_wday", "同業未來 12 個月營收年增：Workday FY2028E（2028-01 止）", "比例", None, 0.1044, None, DE, "賣方共識：https://finance.yahoo.com/quote/WDAY/analysis/（頁面 2026-11-01）：11.78B 對 10.67B，40 位；StockAnalysis 2026-12-21 擷取相同", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）")
add("pg_intu", "同業未來 12 個月營收年增：Intuit FY2027E（2027-07 止；次年 7.97%）", "比例", None, 0.0796, None, DE, "賣方共識：https://stockanalysis.com/stocks/intu/forecast/（頁面 2026-12-13）", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）")
add("pg_hubs", "同業未來 12 個月營收年增：HubSpot 2027E（曆年）", "比例", None, 0.1098, None, DE, "賣方共識：https://finance.yahoo.com/quote/HUBS/analysis（頁面 2026-12-20）：4.09B 對 3.69B，32 位", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）")
add("pg_sap", "同業未來 12 個月營收年增：SAP 2027E（曆年；歐元）", "比例", None, 0.118, None, DE, "賣方共識：SAP 官網彙整共識 https://www.sap.com/investors/en/financial-documents-and-events/consensus.html（2026-11-10，20 位，中位）：45,226 ÷ 40,454 − 1", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）")
add("peer_g", "同業中位營收年增（未來一年；6 家，與 P/S 同業相同）", "比例", 0.0796, "=MEDIAN(pg_now,pg_adbe,pg_wday,pg_intu,pg_hubs,pg_sap)", 0.118, DE, "上列 6 家的中位數；低、高＝第二低（Intuit）與第二高（SAP）")
add("rel_gr_ttm", "對照：成長比（過去 12 個月；v0.5 的值，本公司含 Informatica）", "比例", None, RM["growth_ratio"]["value"], None, DE, "relmult_hist JSON growth_ratio（本公司 %.1f%%、同業中位 %.1f%%，%s 季末）；只作對照" % (RM["growth_ratio"]["company_g"]*100, RM["growth_ratio"]["peer_median_g"]*100, RM["growth_ratio"]["quarter"]))
add("rel_gr", "相對倍數：成長比（本公司 ÷ 同業中位；兩邊都是未來一年）", "比例", None, "=g_own/peer_g", None, DE, "In 頁 g_own、peer_g；任一邊低於 2% 時 PSG 讀數不適用，只用 PS 讀數（檢查見 Val 頁方法對照表）")
add("rel_ps", "相對倍數：僅 PS 讀數（近 20 季中位；ps_only；Sens 用）", "倍", None, RM["sens"]["ps_only"], None, DE, "relmult_hist JSON sens.ps_only")
add("psg_med", "PSG 相對值歷史中位數", "倍", None, PSG_MED, None, DE, "relmult_hist JSON psg_stats.median")
add("rel_psg", "相對倍數：僅 PSG 讀數（PSG 歷史中位 × 成長比；psg_only；Sens 用）", "倍", None, "=psg_med*rel_gr", None, DE, "In 頁 psg_med、rel_gr")
add("rel_div", "相對倍數：PS 與 PSG 兩讀數分歧度（大者 ÷ 小者 − 1）", "比例", None, "=MAX(rel_ps,rel_psg)/MIN(rel_ps,rel_psg)-1", None, DE, "In 頁 rel_ps、rel_psg")
add("rm_min", "相對倍數係數下限：近 20 季相對 P/S 最低", "倍", None, PS_ST["min"], None, DE, "relmult_hist JSON ps_stats.min")
add("rm_max", "相對倍數係數上限：近 20 季相對 P/S 最高", "倍", None, PS_ST["max"], None, DE, "relmult_hist JSON ps_stats.max")
add("rel_raw", "相對倍數係數（未夾在歷史範圍內）＝√（PS 讀數 × PSG 讀數）", "倍", None, "=SQRT(rel_ps*rel_psg)", None, DE, "In 頁 rel_ps、rel_psg；並列用")
add("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位數；乘在同業中位 P／S 上；夾在近 20 季最低到最高之間）", "倍", PS_ST["min"], "=MIN(rm_max,MAX(rm_min,rel_raw))", PS_ST["max"], DE, "讀 software_ai/data/relmult_hist/out/salesforce.json（方法 v2，生成日 " + RM_GEN + "）與本頁未來一年成長比；低／高＝近 20 季相對 P/S 的最低／最高")
add("ps_peer", "同業中位 P／S（現價日；Comparable 主腿）", "倍", None, PP["peer_median_ps"], None, DE, "software_ai/data/relmult_hist/out/" + PPF + "（市值÷最新 TTM 營收；價格日 %s；同業 %d 家中位數；逾期 %d 家：%s）" % (PPD, PP["n_peers"], PP["n_stale"], PP_STALE))
add("ttm_rev", "近四季營收（Q4 FY26 11,201＋FY27 前三季 34,108）", "US$M", None, 45309, None, DE, Q3PR + "；Q4 FY26 11,201 見 Q4 FY26 財報新聞稿。只用於現行相對 P/S 對照")
add("ps_peer_date", "同業 P／S 價格日（目標日；個別同業逾期見說明）", "日期", None, datetime.date.fromisoformat(PPD), None, DE, PPF + " as_of；逾期同業 %s（照原則第 15 條標示）" % PP_STALE)
add("ps_peer_db", "同業中位 P／S：資料庫最近一季中位（對照；Sens 用，即 v0.2.1 的值）", "倍", None, PP["db_last_quarter"]["median"], None, DE, PPF + " db_last_quarter（季末 %s，%d 家）；相對現價日逾期" % (PP["db_last_quarter"]["q"], PP["db_last_quarter"]["n_peers"]))
# 營收基期（Verified：公司揭露）
_R = "rev" in STEPS; _C = "cost" in STEPS
if _R:
    add("apps_9m", "Agentforce Apps 營收：FY2027 前三季", "US$M", None, 21499, None, D0, Q3PR + " Revenue by Service Offering 九個月欄（＝上半年 14,102＋Q3 7,397）")
    add("apps_q3", "Agentforce Apps 營收：Q3 FY27", "US$M", None, 7397, None, D0, Q3PR)
    add("data_9m", "Data 360, Headless Platform, and Other 營收：FY2027 前三季", "US$M", None, 10994, None, D0, Q3PR + "（＝上半年 7,299＋Q3 3,695）")
    add("data_q3", "Data 360, Headless Platform, and Other 營收：Q3 FY27", "US$M", None, 3695, None, D0, Q3PR + "；Informatica 貢獻 Q3 訂閱與支援 454、合併 470")
    add("hedge27", "Hedging gains（前三季實績；Q4 假設 0）", "US$M", None, 20, None, D0, Q3PR + "（Q3 為 8；Q2 為 9；Q1 為 3）")
    add("ps_9m", "專業服務與其他營收：FY2027 前三季", "US$M", None, 1595, None, D0, Q3PR + "（＝上半年 1,065＋Q3 530）")
    add("ps_q3", "專業服務與其他營收：Q3 FY27", "US$M", None, 530, None, D0, Q3PR)
else:
    add("apps_h1", "Agentforce Apps 營收：FY2027 上半年", "US$M", None, 14102, None, D0, Q2PR + " Revenue by Service Offering 六個月欄")
    add("apps_q2", "Agentforce Apps 營收：Q2 FY27", "US$M", None, 7193, None, D0, Q2PR)
    add("data_h1", "Data 360, Headless Platform, and Other 營收：FY2027 上半年", "US$M", None, 7299, None, D0, Q2PR)
    add("data_q2", "Data 360, Headless Platform, and Other 營收：Q2 FY27", "US$M", None, 3618, None, D0, Q2PR)
    add("hedge27", "Hedging gains（上半年；下半年假設 0）", "US$M", None, 12, None, D0, Q2PR)
    add("ps_h1", "專業服務與其他營收：FY2027 上半年（540＋525）", "US$M", None, 1065, None, DE, "Q1 FY27 新聞稿 540 ＋ Q2 FY27 新聞稿 525，相加")
    add("ps_q2", "專業服務與其他營收：Q2 FY27", "US$M", None, 525, None, D0, Q2PR)
# 費用率基準期（鍵名沿用 *_9m；cost 步驟關閉時值為上半年，僅用於影響拆解）
if _C:
    add("cogs_9m", "營業成本：FY2027 前三季", "US$M", None, 7800, None, D0, Q3PR + " 九個月欄（＝上半年 5,219＋Q3 2,581）")
    add("rev_9m", "合併營收：FY2027 前三季", "US$M", None, 34108, None, D0, Q3PR + " 九個月欄（＝上半年 22,478＋Q3 11,630）")
    add("ebit_9m", "營業利益：FY2027 前三季（2,347＋2,331＋2,657）", "US$M", None, 7335, None, D0, Q3PR + " 九個月欄直接揭露 7,335（＝Q1 2,347＋Q2 2,331＋Q3 2,657）")
else:
    add("cogs_9m", "營業成本：FY2027 上半年（影響拆解用：費用率基準期維持上半年）", "US$M", None, 5219, None, D0, Q2PR + " 六個月欄")
    add("rev_9m", "合併營收：FY2027 上半年（影響拆解用：費用率基準期維持上半年）", "US$M", None, 22478, None, D0, Q2PR + " 六個月欄")
    add("ebit_9m", "營業利益：FY2027 上半年（2,347＋2,331；影響拆解用）", "US$M", None, 4678, None, DE, "Q1 FY27 新聞稿 2,347 ＋ Q2 FY27 新聞稿 2,331，相加")
# v0.6：FY2027 全年利益率另設一鍵。v0.5 用前三季 21.5% 當全年並延伸到終值，但公司第四季利益率歷年都低於前三季（FY2026：前三季 21.3%、全年 20.1%），前三季不能代表全年。
add("om27", "FY2027 全年 GAAP 營業利益率（往後各年扣除收購攤銷後持平）", "比例", 0.195, 0.20, 0.215, IP, Q3PR + "：FY27 GAAP 營業利益率指引 20.0%，隱含 Q4 約 16%；低＝再低 0.5 個百分點（Assumed）；高＝前三季實績 21.5%（v0.5 的值）", "公司指引")
_AMS = "Q3 FY27 10-Q（SEC 0001108524-26-000260）無形資產附註的未來攤銷表：https://www.sec.gov/Archives/edgar/data/1108524/000110852426000260/crm-20261031.htm"
add("am27", "收購無形資產攤銷 FY2027（前三季 1,545＋Q4 489）", "US$M", None, 2034, None, DE, _AMS + "（Q4 489）；前三季 1,545 見 Q3 FY27 財報新聞稿 non-GAAP 調節表。約占營收 4.4%，與公司指引的調節項一致")
add("am28", "收購無形資產攤銷 FY2028", "US$M", None, 1779, None, D0, _AMS)
add("am29", "收購無形資產攤銷 FY2029", "US$M", None, 1456, None, D0, _AMS)
add("am30", "收購無形資產攤銷 FY2030", "US$M", None, 1020, None, D0, _AMS)
add("am31", "收購無形資產攤銷 FY2031", "US$M", None, 707, None, D0, _AMS)
add("am32", "收購無形資產攤銷 FY2032", "US$M", 439, 585, 877, AS, _AMS + "：FY2031 之後合計 1,754，未分年；基準分 3 年、低分 4 年、高分 2 年。Braze 等尚未交割的併購不計")
# 第四季（或下半年）假設
if _R:
    add("q4g_apps", "Agentforce Apps Q4 相對 Q3 的季增（公司歷史 Q3→Q4 季節性；套用訂閱與支援整體讀數）", "比例", SUB_LOW, SUB_BASE, SUB_HIGH, AN, "公司自己的歷史季節性（工作單 G15 第 8 節 (d)；各年 Q3、Q4 財報新聞稿 SEC 原文）：" + SEAS_TXT + "。基準＝FY2024、FY2025 平均 %+.2f%%，低／高＝兩年最小／最大（僅 2 個獨立樣本，故標 Analogy）。新二分類 Apps 沒有 Q4 的歷史值，套用訂閱與支援整體的季節性（類比）。不向公司指引收斂；Sens 另列「以公司 Q4 指引中值隱含的季增」對照案" % (SUB_BASE * 100))
    add("q4g_data", "Data 360 等 Q4 相對 Q3 的季增（同上，套用訂閱與支援整體讀數）", "比例", SUB_LOW, SUB_BASE, SUB_HIGH, AN, "同 q4g_apps：新二分類 Data 360 等沒有 Q4 的歷史值，套用訂閱與支援整體季節性（類比）；Informatica 已於 FY2026 Q4 併入、Q3 FY27 已含完整季，故 Q4 無該項增量")
    add("q4g_ps", "專業服務 Q4 相對 Q3 的季增（公司歷史 Q3→Q4）", "比例", PS_LOW, PS_BASE, PS_HIGH, AN, "公司自己的歷史季節性（同上）：" + SEAS_TXT + "；基準＝FY2024、FY2025 平均 %+.2f%%，低／高＝兩年最小／最大（僅 2 個樣本）" % (PS_BASE * 100))
else:
    add("h_apps", "Agentforce Apps 下半年平均季度相對 Q2 的增幅", "比例", 0.0, 0.035, 0.06, AS, "Q1→Q2 季增 4.1%（6,910→7,193，Derived）；下半年兩季平均高於 Q2 約 3.5% 為假設")
    add("h_data", "Data 360 等 下半年平均季度相對 Q2 的增幅", "比例", 0.0, 0.03, 0.06, AS, "Q1→Q2 季減 1.8%（3,683→3,618，Derived）；下半年假設平均高於 Q2 3%，含 Informatica 與資料需求；判斷題")
    add("ps_h2g", "專業服務下半年平均季度相對 Q2 的增幅", "比例", -0.05, -0.02, 0.0, AS, "Q2 年減 3.8%（Derived）；假設延續微幅下滑")
if "acq" in STEPS:
    add("acq_q4", "Q4 併購增量（Contentful、Fin 等 Q3 後完整一季相對 Q3 部分季的增量；歸 Data 360 等）", "US$M", 0, 0, 100, AS, "Q3 現金流量表併購支出 4,719（前三季 6,223），表示有交易已於 Q3 交割、部分營收已在 Q3 實績內；新聞稿只提 Informatica 貢獻（Q3 訂閱與支援 454），Fin、Qualified 只在 AWU 口徑說明中出現，Contentful、Braze 完全沒有出現，各交易交割日與營收貢獻不可分（10-Q 附註 6 只給合計）。故原 acq27（FY2027 全年 200M）不再整筆加入；基準 0、低 0、高 100M（原 200M 的一半，表示 Q3 只認列很少、Q4 才是第一個完整季；Assumed）。缺的數字：Q3 交割交易於 Q3 已認列的營收與其年化營收。Braze（2026-10-20 簽約）未見交割，不計入")
else:
    add("acq27", "Contentful 與 Fin 併入 FY2027 的營收（歸 Data 360 等）", "US$M", 0, 200, 200, IP, "財務長法說：指引含約 200M 來自預期交割（Q2 FY27 逐字稿）；歸類到 Data 360 等 為假設", "公司指引，交割未完成")
# 命題模組（原型 S）
add("agent27", "Agentforce 代理營收：FY2027（歸 Agentforce Apps）", "US$M", 1200, 1500, 1800, IP, "Futurum Q2 FY27 摘要：on track for roughly $1.5B revenue this year；Q2 Agentforce ARR 逾 1.5B（公司自揭，且自 Q2 起納入 Slackbot 與 Headless 360）；歸入 Apps 為假設", "公司自揭 KPI；ARR 口徑 Q2 擴大")
add("p0", "每任務實現單價（FY2027）", "US$/任務", 0.05, 0.10, 0.15, AS, "list price 為每動作 $0.10（20 Flex Credits；2025-05-15 新聞稿）；實際混合 Flex Credits、每席位無限量與 AELA，實現單價未揭露")
add("gs", "席位毛成長（客戶人員成長與新客，未扣替代）", "比例/年", 0.01, 0.03, 0.05, AS, "公司未揭露席位數；Q2 FY27 法說稱銷售、服務、Slack 席位年增（口述）；數值為假設")
add("pu", "每席位淨價格／版本組合提升", "比例/年", 0.01, 0.03, 0.05, AS, "2025-08-01 list price 平均 +6%（官方）；高階版溢價 60–80% 但採用約 5%（口述）；折為每年 3% 為假設")
add("gt_dec", "任務量成長逐年衰減係數", "倍", 0.5, 0.75, 0.9, AS, "無證據；判斷題")
add("tok_task", "每個代理任務（AWU）的總 token 數", "token/任務", 7000, 7526, 8333, DE, "公司累計 token ÷ 累計 AWU：Q1 FY27 28.6 兆 ÷ 3.8B＝7,526；Q4 FY26 約 20 兆 ÷ 2.4B＝8,333（Q4 FY26／Q1 FY27 新聞稿與 Futurum 轉述；累計值對累計值，AWU 2.4→3.8→7.0B 與 Q2 單季 3.2B 一致）。公司自揭分子分母，另標 Interested-party 性質")
add("ptok", "向模型商購買的每百萬 token 價格（IF_PriceRef_Sol 層級；類比）", "US$/M token", 0.0804, 1.568, 6.272, AN, "Tokenomics v22.6 IF_PriceRef_Sol 1.568（OpenAI 有效價、參考請求混合）；低端 Luna 0.0804（模型組合路由到便宜模型）；高端 Astra 6.272（v22.5 起下調，v22.6 為 8.0356；上界：只動成本一邊，不含售價同步）。Salesforce 實際向誰以何價購買未揭露，故標類比")
add("px_dec", "每百萬 token 市場價逐年變動（FY2028 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準 0（不降價，保守）；低端每年降 25%")
add("gd0", "Data 360 等 FY2028 年增", "比例", 0.08, 0.12, 0.16, AS, "Q2 FY27 年增 +20.3%（含 Informatica 併入，Derived）；有機成長低於此；假設 FY2028 為 12%")
add("gd_term", "Data 360 等 FY2032 年增", "比例", 0.04, 0.06, 0.08, AS, "線性收斂；判斷題")
add("ps_g", "專業服務與其他逐年成長（FY2028 起）", "比例/年", -0.06, -0.03, 0.0, AS, "FY2023–FY2026 專業服務由 2,331 降到 2,137（Derived）")
# 成本與現金流
add("cogs_dr", "營業成本率（不含代理推論）逐年下降（基準持平）", "百分點/年", -0.005, 0.0, 0.005, AS, ("基準＝前三季營業成本率 22.87%（Q3 單季 22.19%）扣 FY2027 推論成本後全期持平（原則第 35 條）" if _C else "基準＝上半年營業成本率扣 FY2027 推論成本後全期持平（原則第 35 條）") + "；FY2024–FY2026 毛利率 75.5%→77.7%（Derived）")
add("opx_dr", "營業費用率逐年下降（基準持平於最近實績，改善只放敏感度）", "百分點/年", -0.005, 0.0, 0.013, AS, ("基準＝FY2027 全年營業費用率（由 om27 倒算）扣除收購攤銷後全期持平（原則第 35 條）；前三季 55.6%（Q3 單季 55.0%）；FY2026 57.6%、上半年 56.0%、前三季 55.6%（Derived）" if _C else "基準＝上半年營業費用率 56.0% 全期持平（原則第 35 條）；FY2026 57.6%、上半年 56.0%（Derived）") + "；高端 1.3 點/年為假設收斂，低端 −0.5 點為惡化。FY2027 營業利益率用 om27（20.0%，與公司指引一致）")
add("da_pct", "折舊與攤銷占營收", "比例", 0.075, 0.085, 0.095, AS, "FY2026 3,631÷41,525＝8.7%、FY2025 9.2%（Derived）；Informatica 無形資產攤銷使其上升或持平")
add("capex_pct", "資本支出占營收", "比例", 0.012, 0.015, 0.02, IP, ("公司 FY2027 指引約 1.5%（Q3 FY27 新聞稿，未變）；前三季實際 484÷34,108＝1.4%；FY2026 594÷41,525＝1.4%" if _O else "公司 FY2027 指引約 1.5%（Q2 FY27 新聞稿）；FY2026 594÷41,525＝1.4%"), "公司指引")
add("wc_k", "營運資金流入（負營運資金）占營收增量比例", "比例", 0.05, 0.10, 0.15, AS, "獨立核對者由 10-K 現金流量表推得歷史比率：FY2025 約 8%、FY2026 約 11%（本代理未重算）；取約 10%")
add("sbc_pct", "股票薪酬占營收（只用於 P／FCF 對照列與落差分解、DCF 加回對照；不進目標價）", "比例", 0.07, 0.0807 if _O else 0.08, 0.09, DE, "現金流量表口徑：前三季 2,753÷34,108＝8.07%（Q3 單季 990÷11,630＝8.5%）；FY2026 8.4%（Derived）。費用別附註口徑另有數字：non-GAAP 調節（不含重組）Q3 993、前三季 2,767，損益表附註重組相關 2、14；新聞稿未解釋與現金流量表 990、2,753 的差異；模型沿用現金流量表口徑（數字取自工作單 G15 第 8 節 (f)）" if _O else "Q2 FY27 904÷11,345＝8.0%、FY2026 8.4%（Derived）")
if _O:
    # 前三季實績業外淨額＝稅前 9,990－營業利益 7,335＝2,655（利息 -1,257、策略投資利益 +3,653、其他收入 +259；Verified）；Q4 假設只計利息 -467（Q3 水準），不預測策略投資損益
    add("oth27", "FY2027 業外淨額（前三季實績 2,655＋Q4 假設 −467；僅影響 EPS 顯示與收支關卡）", "US$M", 1900, 2188, 2655, AS, Q3PR + "：前三季稅前淨利 9,990－營業利益 7,335＝2,655（利息費用 -1,257、策略投資利益 +3,653、其他收入 +259；Verified）；Q4 假設＝Q3 利息費用 -467、策略投資損益與其他收入為 0（Assumed）；低端＝Q4 另有 -288 的策略投資損失；高端＝Q4 淨額為 0。原區間 0–2,000 已低於前三季實績，故一併更新（不進目標價，只影響 EPS 顯示與收支關卡）")
else:
    add("oth27", "FY2027 業外淨額（含 Q2 策略投資利得 2,613 減利息）", "US$M", 0, 700, 2000, AS, "Q2 利得 2,613（Verified）、利息費用 Q2 473（Verified）；全年合計為假設")
add("oth_run", "FY2028 起每年業外淨額（利息費用淨額）", "US$M", -1800, -1200, -600, AS, ("Q3 FY27 利息費用 467／季、前三季 1,257（Verified，Q3 新聞稿；Q2 為 473）" if _O else "Q2 FY27 利息費用 473／季（Verified）") + "；利息收入與策略投資損益未預測；假設淨約 −1,200（值未變；Q3 利息費用年化 1,868，高於此假設的部分未建模，低端 −1,800 已涵蓋）")
if _O:
    add("sh27", "FY2027 加權稀釋股數（僅用於 EPS 顯示）", "M股", 825, 830, 840, IP, "前三季加權稀釋股數 838M（Verified）與公司 Q4 稀釋股數指引 807M（不含 Q4 可能的買回，Interested-party）：(838×3＋807)÷4＝830.25，公司 FY27 稀釋股數指引 830M；僅影響 EPS 顯示", "公司指引")
else:
    add("sh27", "FY2027 加權稀釋股數（僅用於 EPS 顯示）", "M股", 850, 880, 900, AS, "Q2 FY27 稀釋股數約 822（Derived）；上半年較高；僅影響 EPS 顯示")
add("bb", "FY2028 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.02, 0.04, AS, "$50B 授權（Q4 FY26 新聞稿）；僅影響 EPS 顯示")
# 公司指引（Interested-party；只作對照，不進模型：僅供 Recon 與 README 引用，不得作為基準或反推參數）
if "oth" in STEPS:
    add("guid_fy_lo", "公司指引：FY2027 營收下緣（對照；只作對照，不進模型）", "US$M", None, 46250, None, IP, Q3PR + "：FY27 營收 46.25–46.40B；只作對照，不進模型", "公司指引")
    add("guid_fy_hi", "公司指引：FY2027 營收上緣（對照；只作對照，不進模型）", "US$M", None, 46400, None, IP, Q3PR + "；只作對照，不進模型", "公司指引")
    add("guid_q4_lo", "公司指引：Q4 FY27 營收下緣（對照；只作對照，不進模型）", "US$M", None, 12140, None, IP, Q3PR + "：Q4 營收 12.14–12.29B（年增 8%–10%；固定匯率 9%–10%，匯率影響 −50M）；只作對照，不進模型", "公司指引")
    add("guid_q4_hi", "公司指引：Q4 FY27 營收上緣（對照；只作對照，不進模型）", "US$M", None, 12290, None, IP, Q3PR + "；只作對照，不進模型", "公司指引")
    add("guid_eps_lo", "公司指引：FY2027 GAAP 稀釋 EPS 下緣（對照；只作對照，不進模型）", "US$", None, 10.63, None, IP, Q3PR + "：FY27 GAAP 稀釋 EPS 10.63–10.65（non-GAAP 17.31–17.33）；只作對照，不進模型", "公司指引")
    add("guid_eps_hi", "公司指引：FY2027 GAAP 稀釋 EPS 上緣（對照；只作對照，不進模型）", "US$", None, 10.65, None, IP, Q3PR + "；只作對照，不進模型", "公司指引")
    add("guid_om", "公司指引：FY2027 GAAP 營業利益率（Recon 對照用；模型的 om27 採同一數字）", "比例", None, 0.20, None, IP, Q3PR + "：GAAP 20.0%、non-GAAP 34.3%（GAAP 加攤銷 4.4%、股票薪酬 9.0%、重組與併購相關 0.9%＝non-GAAP）", "公司指引")
SC = {  # 情境專屬列（A 樂觀／B 基準／C 保守）：key 前綴 → (標籤, 單位, A, B, C, 標記, 來源, 誘因)
 "rho": ("客戶人力替代造成的席位年縮減率（FY2028 起）", "比例/年", 0.01, 0.025, 0.05, AS, "無揭露；Q2 FY27 法說稱席位仍年增（口述，Interested-party）；三情境以替代率分化", ""),
 "gt0": ("每任務動作量 FY2028 年增", "比例", 1.0, 0.7, 0.4, AS, "公司稱 Agentforce ARR 年增逾 240%（Q2 FY27，Interested-party）；FY2027 為推得值；逐年以 gt_dec 衰減；三情境分化為假設", ""),
 "dp": ("每任務實現單價逐年變動（FY2028 起）", "比例/年", -0.05, -0.10, -0.18, AS, "list price $0.10 對照前代每對話 $2（2024-10；2025-05-15 新聞稿）；單價下降速度為假設", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}

ws = SH["In"]
ws["A1"] = "Salesforce 個股模型 v0.7 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M，會計年度 2 月制（FY2027＝2026-02-01～2027-01-31）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 A／B／C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
# 2026-12-13：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）。
# 第 9 個元素是來源誘因，不是第二來源；G15_STEPS 不是全套時（版本沿革逐項拆解）輸入列與現行版不同，不套輸入表。
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False, variant=(STEPS != {"rev", "cost", "bs", "sh", "oth", "acq"}))
IR = {}  # key -> row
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
for pre, key in (("rho", "scn_rho"), ("gt0", "scn_gt0"), ("dp", "scn_dp"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1
IN_LAST = r
# 公式輸入的鍵名換成本頁儲存格；g_own 引用 PL 頁，位置要等 PL 頁排好才填（見 PL 頁之後）
import re as _re0
for _k, _r in IR.items():
    _v = ws.cell(_r, 5).value
    if isinstance(_v, str) and _v.startswith("=") and "@G_OWN@" not in _v:
        ws.cell(_r, 5).value = _re0.sub(r"[a-z]\w+", lambda m: f"$E${IR[m.group(0)]}", _v); ws.cell(_r, 5).font = Font(color="000000")
for k in ("px_date", "px"):
    pass


def I(key):
    return f"In!$E${IR[key]}"


def _fp():
    return hashlib.sha256(json.dumps([(k, (ws.cell(IR[k], 5).value if not isinstance(ws.cell(IR[k], 5).value, datetime.date) else str(ws.cell(IR[k], 5).value))) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
fp0 = _fp()

# ---------------------------------------------------------------- Q 頁（法定申報歷史；每格一列出處）
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025", "FY2026"]
K26 = "10-K FY2026（SEC 0001108524-26-000060；經第三方鏡像讀取，待回 SEC 原檔核對頁碼）MD&A"
K25 = "10-K FY2025 Item 7；https://www.sec.gov/Archives/edgar/data/1108524/000110852425000006/crm-20250131.htm"
PR4 = "Q4 FY26 新聞稿 https://s205.q4cdn.com/626266368/files/doc_financials/2026/q4/CRM-Q4-FY26-Earnings-Press-Release.pdf"
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報與新聞稿的歷史數字（US$M）；FY2024–FY2026 為會計年度（2 月制）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "FY2024 稅前利益以下科目本次未讀到，標「未找到」。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "FY2026", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
qdata = [
 ("sub", "訂閱與支援營收", 32537, 35679, 39388, K26, D0),
 ("ps", "專業服務與其他營收", 2320, 2216, 2137, K26, D0),
 ("rev", "合併營收（公司揭露）", 34857, 37895, 41525, K26, D0),
 ("cogs", "營業成本", 8541, 8643, 9270, K26 + "；FY2026 另見 " + PR4, D0),
 ("gp", "毛利", 26316, 29252, 32255, K26, D0),
 ("ebit", "營業利益", 5011, 7205, 8331, K26, D0),
 ("ebt", "稅前利益", 4950, 7438, 9520, PR4, D0),
 ("tax", "所得稅", 814, 1241, 2063, PR4, D0),
 ("ni", "淨利", 4136, 6197, 7457, PR4, D0),
 ("eps", "稀釋 EPS（US$）", 4.20, 6.36, 7.80, PR4, D0),
 ("sh", "加權平均稀釋股數（M）", 984, 974, 956, PR4, D0),
 ("da", "折舊與攤銷", 3959, 3477, 3631, PR4, D0),
 ("capex", "資本支出", 736, 658, 594, PR4, D0),
 ("sbc", "股票薪酬（含重組相關）", 2787, 3183, 3509, "10-K FY2025 Item 7（FY2024、FY2025）；FY2026＝Q4 FY26 新聞稿 3,480＋重組相關 29（Derived）", DE),
]
rr = 4
for key, lab, a, b, c_, src, tag in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3, 4), (a, b, c_)):
        Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 5, "US$M" if key not in ("eps", "sh") else ("US$" if key == "eps" else "M股"))
    Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, "")
    rr += 1
Q.cell(rr, 1, "核對：訂閱與支援＋專業服務－合併營收（應為 0）"); QR["chk"] = rr
for j, col in zip((2, 3, 4), "BCD"):
    Q.cell(rr, j, f"={col}{QR['sub']}+{col}{QR['ps']}-{col}{QR['rev']}")
rr += 1
Q.cell(rr, 1, "核對：營收－營業成本－毛利（應為 0）"); QR["chk2"] = rr
for j, col in zip((2, 3, 4), "BCD"):
    Q.cell(rr, j, f"={col}{QR['rev']}-{col}{QR['cogs']}-{col}{QR['gp']}")


# Q3 FY27 實績與前三季（Verified；8-K 附件 99.1，2026-12-02；數字取自工作單 G15）
rr += 3
Q.cell(rr, 1, "Q3 FY27 實績與前三季（US$M 除另註；截至 2026-10-31；8-K 附件 99.1，2026-12-02）").font = BOLD
rr += 1
for j, h in enumerate(["指標（單位）", "Q3 FY27", "前三季 FY27", "Q3 FY26", "前三季 FY26", "來源", "標記", "來源誘因"], 1): Q.cell(rr, j, h).font = BOLD
Q3SRC = "https://www.sec.gov/Archives/edgar/data/1108524/000110852426000258/crm-q3fy27xexhibit991.htm（數字經專案主串讀原文列於工作單 G15，建置者未自行開原文）；擷取日 2026-12-03"
q3rows = [("sub", "訂閱與支援營收", (11100, 32513, 9726, 28713)), ("ps", "專業服務與其他營收", (530, 1595, 533, 1611)), ("rev", "合併營收", (11630, 34108, 10259, 30324)),
          ("cogs", "營業成本", (2581, 7800, 2255, 6762)), ("gp", "毛利", (9049, 26308, 8004, 23562)),
          ("rd", "研發", (1704, 5018, 1433, 4374)), ("sm", "銷售與行銷", (3865, 11493, 3456, 10328)), ("ga", "一般管理", (752, 2217, 667, 2098)), ("rs", "重組", (71, 245, 260, 300)),
          ("opex", "營業費用合計", (6392, 18973, 5816, 17100)), ("ebit", "營業利益", (2657, 7335, 2188, 6462)),
          ("int", "利息費用", (-467, -1257, -67, -202)), ("strat", "策略投資利益", (482, 3653, 263, 206)), ("oth", "其他收入", (45, 259, 128, 426)),
          ("ebt", "稅前淨利", (2717, 9990, 2512, 6892)), ("tax", "所得稅", (-683, -2323, -426, -1378)), ("ni", "淨利", (2034, 7667, 2086, 5514)),
          ("eps", "稀釋 EPS（US$）", (2.47, 9.15, 2.19, 5.73)), ("shb", "加權股數：基本（M）", (813, 834, 948, 955)), ("shd", "加權股數：稀釋（M）", (823, 838, 952, 962)),
          ("apps", "Agentforce Apps（訂閱與支援）", (7397, 21499, 6778, 19805)), ("data", "Data 360, Headless Platform, and Other", (3695, 10994, 2948, 8908)), ("hedge", "Hedging gains", (8, 20, 0, 0)),
          ("ocf", "營業現金流", (1634, 9604, 2316, 9532)), ("capex", "資本支出", (-168, -484, -139, -453)), ("sbc", "股票薪酬（現金流量表口徑；模型沿用）", (990, 2753, 819, 2426)),
          ("da", "折舊與攤銷", (925, 2876, 851, 2511)), ("acq", "企業併購（扣取得現金）", (-4719, -6223, -978, -1032)), ("bb", "買回庫藏股", (-2, -27334, -3801, -8659)), ("div", "股利", (-366, -1095, -395, -1196))]
Q3R = {}
for k, lab, vals in q3rows:
    rr += 1; Q3R[k] = rr
    Q.cell(rr, 1, lab if k in ("eps", "shb", "shd") else lab + "（US$M）")
    for j, v in enumerate(vals, 2): Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 6, Q3SRC); Q.cell(rr, 7, D0)
rr += 1; Q.cell(rr, 1, "股票薪酬（non-GAAP 調節附註，不含重組）／重組相關（損益表附註）（US$M）"); Q.cell(rr, 2, "993／2"); Q.cell(rr, 3, "2,767／14"); Q.cell(rr, 6, Q3SRC + "；新聞稿未解釋與現金流量表 990、2,753 的差異（工作單 G15 第 8 節 (f)）"); Q.cell(rr, 7, D0)
for lab, f in (("核對：訂閱與支援＋專業服務－合併營收（應為 0）", lambda c: f"={c}{Q3R['sub']}+{c}{Q3R['ps']}-{c}{Q3R['rev']}"),
               ("核對：營收－營業成本－毛利（應為 0）", lambda c: f"={c}{Q3R['rev']}-{c}{Q3R['cogs']}-{c}{Q3R['gp']}"),
               ("核對：研發＋銷售行銷＋管理＋重組－營業費用合計（應為 0）", lambda c: f"={c}{Q3R['rd']}+{c}{Q3R['sm']}+{c}{Q3R['ga']}+{c}{Q3R['rs']}-{c}{Q3R['opex']}"),
               ("核對：毛利－營業費用－營業利益（應為 0）", lambda c: f"={c}{Q3R['gp']}-{c}{Q3R['opex']}-{c}{Q3R['ebit']}"),
               ("核對：營業利益＋利息＋策略投資＋其他收入－稅前淨利（應為 0）", lambda c: f"={c}{Q3R['ebit']}+{c}{Q3R['int']}+{c}{Q3R['strat']}+{c}{Q3R['oth']}-{c}{Q3R['ebt']}"),
               ("核對：稅前淨利＋所得稅－淨利（應為 0）", lambda c: f"={c}{Q3R['ebt']}+{c}{Q3R['tax']}-{c}{Q3R['ni']}"),
               ("核對：Apps＋Data 360 等＋Hedging－訂閱與支援（應為 0）", lambda c: f"={c}{Q3R['apps']}+{c}{Q3R['data']}+{c}{Q3R['hedge']}-{c}{Q3R['sub']}")):
    rr += 1; Q.cell(rr, 1, lab)
    for j, c in zip((2, 3, 4, 5), "BCDE"): Q.cell(rr, j, f(c))
rr += 1; Q.cell(rr, 1, "核對：前三季＝上半年（模型舊輸入）＋Q3：營收 22,478＋Q3－前三季（應為 0）"); Q.cell(rr, 3, f"=22478+B{Q3R['rev']}-C{Q3R['rev']}")
rr += 1; Q.cell(rr, 1, "核對：前三季營業利益 4,678＋Q3－前三季（應為 0）"); Q.cell(rr, 3, f"=4678+B{Q3R['ebit']}-C{Q3R['ebit']}")
# 第四季季節性（FY2024、FY2025 為基準；FY2026 Q4 含 Informatica 併入，列出但不進基準）
rr += 3
Q.cell(rr, 1, "Q3→Q4 歷史季節性（US$M；工作單 G15 第 8 節 (d)；各年 Q3、Q4 財報新聞稿 SEC 原文，標記 Verified）").font = BOLD
rr += 1
for j, h in enumerate(["年度／項目（US$M）", "Q3", "Q4", "Q4 相對 Q3 季增", "進基準？", "來源", "標記", "來源誘因"], 1): Q.cell(rr, j, h).font = BOLD
SEAS_ROWS = {}
for k, lab in (("sub", "訂閱與支援"), ("ps", "專業服務與其他")):
    for y in ("FY2024", "FY2025", "FY2026"):
        rr += 1; SEAS_ROWS[(k, y)] = rr
        Q.cell(rr, 1, f"{y} {lab}")
        Q.cell(rr, 2, SEAS[k][y][0]).font = BLUE; Q.cell(rr, 3, SEAS[k][y][1]).font = BLUE
        Q.cell(rr, 4, f"=C{rr}/B{rr}-1"); Q.cell(rr, 5, "是" if y in SEAS_BASE_YEARS else "否（Q4 含 Informatica 併入）")
        Q.cell(rr, 6, "Q3 FY25／Q4 FY25 財報新聞稿（SEC 0001108524-24-000033、0001108524-25-000002）；FY2026 見 facts_salesforce.csv" if y != "FY2026" else "Q3 FY26、Q4 FY26 財報新聞稿（facts_salesforce.csv）"); Q.cell(rr, 7, D0)
    rr += 1; Q.cell(rr, 1, f"基準（FY2024、FY2025 平均）／低／高：{lab}")
    Q.cell(rr, 2, f"=AVERAGE(D{SEAS_ROWS[(k, 'FY2024')]}:D{SEAS_ROWS[(k, 'FY2025')]})"); Q.cell(rr, 3, f"=MIN(D{SEAS_ROWS[(k, 'FY2024')]}:D{SEAS_ROWS[(k, 'FY2025')]})"); Q.cell(rr, 4, f"=MAX(D{SEAS_ROWS[(k, 'FY2024')]}:D{SEAS_ROWS[(k, 'FY2025')]})")
    Q.cell(rr, 5, "僅 2 個樣本"); Q.cell(rr, 6, "進 In 頁 q4g_* 為四捨五入到 0.01 個百分點（B 欄＝基準、C 欄＝低、D 欄＝高）"); Q.cell(rr, 7, DE); SEAS_ROWS[(k, "base")] = rr


def QH(key, y):  # 歷史值引用
    return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"


# ---------------------------------------------------------------- Seg 頁（命題模組＋營收分部）
S = SH["Seg"]
S["A1"] = "命題模組（原型 S：按席位計價）：Agentforce Apps ＝ 席位型營收（席位 × 每席位年費，扣客戶人力替代）＋ 代理營收（任務數 × 每任務單價）；推論成本＝任務數 × 每任務 token × 向模型商購買的市場價（Tokenomics v22.6 快照，不自行重估）。AI 淨效果＝代理營收增量 − 席位侵蝕 − 推論成本。"
S["A2"] = "FY2027 為前三季實績加 Q4 假設（Q4 相對 Q3 的季增取公司自己的 FY2024、FY2025 歷史 Q3→Q4 季節性，不向公司指引收斂），三情境相同；情境分化自 FY2028 起（席位替代率、任務量成長、每任務單價）。變數名稱與 software_ai/unit_economics 一致；該模型 v0.1 完成前在本頁自建（v0.2 改讀 unit_economics）。"
# FY2027 營收公式（前三季實績＋Q4 假設；rev 步驟關閉時為上半年實績＋下半年假設，僅影響拆解與回復用）
_ACQ = I("acq_q4") if "acq" in STEPS else I("acq27")
if "rev" in STEPS:
    APPS27 = f"={I('apps_9m')}+{I('apps_q3')}*(1+{I('q4g_apps')})"
    DATA27 = f"={I('data_9m')}+{I('data_q3')}*(1+{I('q4g_data')})+{_ACQ}"
    PS27 = f"={I('ps_9m')}+{I('ps_q3')}*(1+{I('q4g_ps')})"
else:
    APPS27 = f"={I('apps_h1')}+2*{I('apps_q2')}*(1+{I('h_apps')})"
    DATA27 = f"={I('data_h1')}+2*{I('data_q2')}*(1+{I('h_data')})+{_ACQ}"
    PS27 = f"={I('ps_h1')}+2*{I('ps_q2')}*(1+{I('ps_h2g')})"
SEGLAB = ["tasks", "price", "agent", "seat", "seat_cf", "apps", "data", "hedge", "sub", "ps", "rev", "eros", "incr", "inf", "net", "inf_full", "chk1", "chk2"]
LABS = {"tasks": "代理任務數（十億次）", "price": "每任務實現單價（US$）", "agent": "Agentforce 代理營收（命題子列；歸 Agentforce Apps）", "seat": "席位型營收（命題子列；歸 Agentforce Apps）",
        "seat_cf": "席位型營收：無 AI 替代的對照路徑（rho＝0）", "apps": "Agentforce Apps", "data": "Data 360, Headless Platform, and Other", "hedge": "Hedging gains",
        "sub": "訂閱與支援", "ps": "專業服務與其他", "rev": "合併營收", "eros": "AI 淨效果之一：席位侵蝕（對照路徑減實際）", "incr": "AI 淨效果之二：代理營收增量",
        "inf": "AI 淨效果之三：推論成本（Tokenomics 市場價）", "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）", "inf_full": "對照：以模型商全成本計的推論成本（IF_FullCostDefault_Sol，只作成本下限對照，不進模型）",
        "chk1": "檢查：Apps＋Data＋Hedging－訂閱與支援", "chk2": "檢查：訂閱與支援＋專業服務－合併營收"}
SR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：席位替代低、任務量與單價佳','B':'基準','C':'保守：席位替代高、任務量與單價差'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$M 除另註");
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        S.cell(rw, 1, LABS[k])
    T = "tasks"
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            S[R("sub")] = f"={QH('sub', y)}"; S[R("ps")] = f"={QH('ps', y)}"; S[R("rev")] = f"={QH('rev', y)}"
            S[R("chk2")] = f"={R('sub')}+{R('ps')}-{R('rev')}"
            for k in ("apps", "data"): S[R(k)] = "未找到（FY2026 以前未回溯至新二分類）"
            continue
        if y == "FY2027":
            S[R("price")] = f"={I('p0')}"
            S[R("agent")] = f"={I('agent27')}"
            S[R("tasks")] = f"={R('agent')}/({R('price')}*1000)"
            S[R("apps")] = APPS27
            S[R("seat")] = f"={R('apps')}-{R('agent')}"
            S[R("seat_cf")] = f"={R('seat')}"
            S[R("data")] = DATA27
            S[R("hedge")] = f"={I('hedge27')}"
            S[R("ps")] = PS27
        else:
            n = YEARS.index(y) - YEARS.index("FY2028")
            S[R("price")] = f"={P('price')}*(1+{I('dp_'+s)})"
            S[R("tasks")] = f"={P('tasks')}*(1+{I('gt0_'+s)}*{I('gt_dec')}^{n})"
            S[R("agent")] = f"={R('tasks')}*{R('price')}*1000"
            S[R("seat")] = f"={P('seat')}*(1+{I('gs')}-{I('rho_'+s)})*(1+{I('pu')})"
            S[R("seat_cf")] = f"={P('seat_cf')}*(1+{I('gs')})*(1+{I('pu')})"
            S[R("apps")] = f"={R('seat')}+{R('agent')}"
            S[R("data")] = f"={P('data')}*(1+{I('gd0')}+({I('gd_term')}-{I('gd0')})*{n}/4)"
            S[R("hedge")] = 0
            S[R("ps")] = f"={P('ps')}*(1+{I('ps_g')})"
        if y == "FY2027":
            S[R("apps")] = f"={R('seat')}+{R('agent')}"
            S[R("seat")] = APPS27 + f"-{R('agent')}"
        S[R("sub")] = f"={R('apps')}+{R('data')}+{R('hedge')}"
        S[R("rev")] = f"={R('sub')}+{R('ps')}"
        yrs = YEARS.index(y) - YEARS.index("FY2027")
        S[R("inf")] = f"={R('tasks')}*{I('tok_task')}*{I('ptok')}*(1+{I('px_dec')})^{max(yrs-0,0) if yrs>0 else 0}/1000"
        S[R("inf_full")] = f"={R('tasks')}*{I('tok_task')}*{TKI['IF_FullCostDefault_Sol']['values']['VR200 NVL72']['基準']}/1000"
        S[R("incr")] = f"={R('agent')}"
        S[R("eros")] = f"={R('seat_cf')}-{R('seat')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("chk1")] = f"={R('apps')}+{R('data')}+{R('hedge')}-{R('sub')}"
        S[R("chk2")] = f"={R('sub')}+{R('ps')}-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：Tokenomics 價格兩欄：(1) 軟體公司向模型商購買的市場價（In 頁 ptok，IF_PriceRef_Sol；低端 Luna、高端 Astra）進模型；(2) 全成本（IF_FullCostDefault_Sol，VR200 基準 0.128 US$/M）只列為「模型商自己做這件事的成本下限」對照。").font = BOLD

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：單一官方營運分部（10-K：one operating segment），營收列＝公司揭露的營收型態與兩項固定產品線（Agentforce Apps；Data 360, Headless Platform, and Other）；命題子列為席位型與代理營收。GAAP 口徑，US$M。"
P["A2"] = "FY2024A–FY2026A 取自 Q 頁；FY2027E 為前三季實績加 Q4 假設；FY2028E–FY2032E 為情境預測。Non-GAAP 營業利益率為公司定義，本模型不預測，只在 Recon 對照。"
PLB = ["rev", "cogs_x", "inf", "cogs", "gp", "opex", "amort", "ebit", "da", "capex", "nopat", "dwc", "fcff", "sbc", "fcf_u", "oth", "fcf_cf", "fcfl", "ebt", "taxx", "ni", "shs", "eps"]
PLL = {"rev": "營收", "cogs_x": "營業成本（不含代理推論）", "inf": "代理推論成本", "cogs": "營業成本", "gp": "毛利", "opex": "營業費用", "amort": "其中：收購無形資產攤銷（部分在營業成本；遞減的影響全列在營業費用）", "ebit": "營業利益", "da": "折舊與攤銷",
       "capex": "資本支出", "nopat": "NOPAT（營業利益×(1−稅率)；股票薪酬不加回）", "dwc": "營運資金增加（負值＝流入）", "fcff": "無槓桿自由現金流 FCFF", "sbc": "股票薪酬（Comparable 現金流口徑用）",
       "fcf_u": "無槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬）", "fcf_cf": "有槓桿公司口徑自由現金流（FCFF＋股票薪酬＋稅後業外淨額；對應同業 OCF 減資本支出；僅供 Comparable）", "fcfl": "收支關卡用自由現金流（FCFF＋稅後業外淨額−股利）", "oth": "其他收入（業外淨額）", "ebt": "稅前利益", "taxx": "所得稅", "ni": "稅後淨利", "shs": "稀釋股數（M）", "eps": "EPS（GAAP 稀釋，美元）"}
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
            P[R("rev")] = f"={QH('rev', y)}"; P[R("cogs")] = f"={QH('cogs', y)}"; P[R("gp")] = f"={QH('gp', y)}"; P[R("ebit")] = f"={QH('ebit', y)}"
            P[R("opex")] = f"={R('gp')}-{R('ebit')}"
            P[R("sbc")] = f"={QH('sbc', y)}"
            if y != "FY2024":
                P[R("da")] = f"={QH('da', y)}"; P[R("capex")] = f"={QH('capex', y)}"
                P[R("ebt")] = f"={QH('ebt', y)}"; P[R("taxx")] = f"={QH('tax', y)}"; P[R("ni")] = f"={QH('ni', y)}"; P[R("eps")] = f"={QH('eps', y)}"; P[R("shs")] = f"={QH('sh', y)}"
                P[R("oth")] = f"={R('ebt')}-{R('ebit')}"
            else:
                for k in ("da", "capex", "ebt", "taxx", "ni", "eps", "shs", "oth"): P[R(k)] = "未找到"
            continue
        yi = YEARS.index(y)
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        P[R("inf")] = f"=Seg!{c}{sr['inf']}"
        if y == "FY2027":
            # 前三季營業成本率（含推論）扣掉 FY2027 推論占比＝不含推論成本率（cost 步驟關閉時為上半年）
            P[R("cogs_x")] = f"={R('rev')}*({I('cogs_9m')}/{I('rev_9m')})-{R('inf')}"
            P[R("opex")] = f"={R('rev')}*(1-{I('cogs_9m')}/{I('rev_9m')}-{I('om27')})"   # v0.6：全年營業利益率＝om27（公司指引），不再用前三季
        else:
            P[R("cogs_x")] = f"={R('rev')}*({Pv('cogs_x')}/{Pv('rev')}-{I('cogs_dr')})"
            P[R("opex")] = f"={R('rev')}*(({Pv('opex')}-{Pv('amort')})/{Pv('rev')}-{I('opx_dr')})+{R('amort')}"   # v0.6：扣除收購攤銷後的費用率持平；攤銷照 10-Q 攤銷表
        P[R("amort")] = f"={I('am' + y[4:])}"
        P[R("cogs")] = f"={R('cogs_x')}+{R('inf')}"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}"
        P[R("da")] = f"={R('rev')}*({I('da_pct')}-$F{rows['amort']}/$F{rows['rev']})+{R('amort')}"   # 折舊與攤銷同步扣掉攤銷遞減，現金流只剩稅盾差異
        P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
        P[R("nopat")] = f"={R('ebit')}*(1-{I('tax')})"
        P[R("dwc")] = f"=-{I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}"
        P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        P[R("fcf_u")] = f"={R('fcff')}+{R('sbc')}"
        P[R("oth")] = f"={I('oth27')}" if y == "FY2027" else f"={I('oth_run')}"
        P[R("fcf_cf")] = f"={R('fcf_u')}+{R('oth')}*(1-{I('tax')})"
        P[R("fcfl")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*({I('sh_out')}+{I('asr_sh')})"   # 股利以扣除 ASR 再交付後的基本股數計（G15 核對修正）
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("shs")] = f"={I('sh27')}" if y == "FY2027" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni')}/{R('shs')}"
ws.cell(IR["g_own"], 5).value = f"=PL!$G${PR['B']['rev']}/PL!$F${PR['B']['rev']}-1"
PL_END = BASE0 + 3 * (len(PLB) + 4)
# 標準損益表（情境 B；v1.3 必備列）
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（GAAP；US$M，EPS 為美元；情境 B）：FY2024A–FY2026A 實績、FY2027E–FY2032E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    if y != "FY2024": P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1"
    else: P[f"{c}{STR['營收年增率']}"] = "未找到"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f'=IF(ISNUMBER({c}{STR["稅後淨利"]}),{c}{STR["稅後淨利"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['EPS（GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f'=IF(AND(ISNUMBER({c}{STR["稅後淨利"]}),ISNUMBER({p}{STR["稅後淨利"]})),{c}{STR["稅後淨利"]}/{p}{STR["稅後淨利"]}-1,"未找到")' if y != "FY2024" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "GAAP 稅後淨利 FY2027E 含前三季策略投資利益 3,653（Verified；Q4 不預測）；FY2028E 起不預測策略投資損益。Non-GAAP 營業利益率（公司定義）：FY2026 34.1%、FY2027 指引 34.3%，見 Recon。")
# 分部營收段（情境 B；官方營收型態與固定產品線）
P.cell(23, 1, "分部營收（情境 B；單一營運分部下的營收型態與固定產品線）").font = BOLD
SEGP = {"營收合計（單一營運分部）": "rev", "訂閱與支援": "sub", "專業服務與其他": "ps", "Agentforce Apps": "apps", "Data 360, Headless Platform, and Other": "data", "Hedging gains": "hedge",
        "Agentforce 代理營收（命題子列）": "agent", "席位型營收（命題子列）": "seat"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        if y in HIST and k in ("apps", "data", "hedge", "agent", "seat"):
            P[f"{c}{rw}"] = "未找到"
        elif y in HIST and k == "rev": P[f"{c}{rw}"] = f"={QH('rev', y)}"
        else: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收")
P.cell(CK + 1, 1, "檢查：Apps＋Data＋Hedging − 訂閱與支援（三情境）")
P.cell(CK + 2, 1, "檢查：席位型＋代理 − Agentforce Apps（三情境）")
P.cell(CK + 3, 1, "檢查：分部合計 − 公司揭露合併營收（歷史年度；實績期）")
P.cell(CK + 4, 1, "檢查：營收 − 營業成本 − 毛利（FY2024A–FY2026A）")
for y, c in YC.items():
    refs = []
    for s in "ABC":
        refs.append(f"ABS(Seg!{c}{SR[s]['sub']}+Seg!{c}{SR[s]['ps']}-Seg!{c}{SR[s]['rev']})")
    P[f"{c}{CK}"] = "=MAX(" + ",".join(refs) + ")"
    if y in HIST:
        P[f"{c}{CK+1}"] = 0; P[f"{c}{CK+2}"] = 0
        P[f"{c}{CK+3}"] = f"=ABS({c}{SPR['訂閱與支援']}+{c}{SPR['專業服務與其他']}-{c}{SPR['營收合計（單一營運分部）']})"
        P[f"{c}{CK+4}"] = f"=ABS({c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['毛利']})"
    else:
        P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
        P[f"{c}{CK+2}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['seat']}+Seg!{c}{SR[s]['agent']}-Seg!{c}{SR[s]['apps']})" for s in "ABC") + ")"
        P[f"{c}{CK+3}"] = 0 if y != "FY2027" else f"=ABS({c}{SPR['訂閱與支援']}+{c}{SPR['專業服務與其他']}-{c}{SPR['營收合計（單一營運分部）']})"
        P[f"{c}{CK+4}"] = 0
CHK_ROWS = (CK, CK + 4)

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：明確期 FY2027E 剩餘期間～FY2032E；永續價值 ＝ NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。評價日＝股價基準日。三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄，不讀敏感度欄）。"
DR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * 9
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(["fcff", "frac", "t", "df", "pv"])}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in YEARS[3:]:
        c = YC[y]; Dp[f"{c}{r0}"] = y + "E"
    for k, lab in zip(["fcff", "frac", "t", "df", "pv"], ["FCFF", "計入比例（FY2027 只計評價日之後）", "折現時點（年）", "折現因子", "現值"]):
        Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in YEARS[3:]:
        c = YC[y]; i = YEARS.index(y) - 3
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        Dp[f"{c}{DR[s]['frac']}"] = "=Val!$B$%d" % 0  # placeholder，稍後覆寫
DCF_ROWS = DR

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_b", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "cash_roll", "post_out", "ndebt", "netcash", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "rv", "psm", "ps_eq", "psc12", "ntm", "mult", "ev_c", "comp12", "ref_cur", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "peerh", "pe1", "pe2", "pe3", "pe4", "pe5", "pe6", "pe_med", "pe_n", "pe_own", "pe_ratio", "pe_reval", "ev_med", "ev_own", "ev_ratio", "sp7", "dh", "d_sbc", "d_lev", "d_time", "d_mult", "d_tot", "uh", "u_dcf", "u_comp", "u_adj", "u_tot", "sp8", "sbh", "sb_pvx", "sb_tvpv", "sb_ev", "sb_eq", "sb_vps0", "sb_dcf12", "sb_tp", "sb_up", "sb_tpw", "sp9", "alth", "alt_base", "alt_ev", "alt_raw", "alt_ttm", "alt_ps", "alt_cur", "alt_one", "alt_lo", "alt_hi", "alt_dil", "alt_chk", "alt_app", "sp10", "pfh", "pf_med", "pf_own", "pf_tp", "pf_owntp"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V["A1"] = None
for k in ("intro", "hint", "cap"): pass
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P／S 主腿：同業中位 P／S × rel_mult × 目標日 TTM 營收 ÷ 流通在外基本股數；市值口徑，倍數已含負債的影響，不再扣淨負債）加權；P／FCF Comparable 只作對照列，不進加權。目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "口徑一致：PS／PSG 歷史相對值已內含本公司與同業的利潤率差，故主腿用 P／S；若把它套在 P／FCF 等盈餘型倍數會重複計入利潤率差（工作單 G6）。同業 P／S 取 " + PPF + "（現價日 " + PPD + "；逾期同業：" + PP_STALE + "）；P／S 一律股權口徑；P／FCF 對照列給 rel_mult＝1.00 與本公司現行相對值兩讀數。同業家數 6，不做迴歸。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD
hdrs = {"A": "項目", "B": "數值", "C": "情境 A", "D": "情境 B", "E": "情境 C"}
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
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（US$M；現價×評價股數）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "債務本金＋融資租賃（US$M）", f"={I('debt')}+{I('lease')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（%s 資產負債表；US$M）" % _BSD).font = BOLD
vrow("cashx", "現金＋有價證券＋策略投資×計入比例", f"={I('cash')}+{I('msec')}+{I('strat')}*{I('strat_hc')}")
vrow("ndebt", "債務本金＋融資租賃（營業租賃不計）", f"={I('debt')}+{I('lease')}")
# v0.6：評價日是現價日，現金卻停在資產負債表日；中間產生的自由現金流（扣稅後利息）要補上，否則這幾週的現金既不在淨現金、也不在 DCF 的剩餘期間
vrow("cash_roll", "資產負債表日到評價日之間的自由現金流（FY2027E FCFF 加稅後業外淨額，按日數；US$M；回購未揭露）", f"=({I('px_date')}-{I('bs_date')})/365*(PL!F{PR['B']['fcff']}+{I('oth_run')}*(1-{I('tax')}))")
vrow("post_out", "− 期後現金流出：已除息股利與 Listen Labs 併購款", f"={I('div_q4')}+{I('acq_li')}")
vrow("netcash", "淨現金（評價日；負值＝淨債務）", f"=B{VR['cashx']}+B{VR['cash_roll']}-B{VR['post_out']}-B{VR['ndebt']}")
vrow("sh", "評價股數（M）＝封面流通股（已含 ASR）＋未歸屬 RSU（全額）＋選擇權庫藏股法淨股數", f"={I('sh_out')}+{I('asr_sh')}+{I('rsu_vest')}+MAX(0,{I('opt_n')}*(1-{I('opt_k')}/{I('px')}))")
vrow("dps", "期間股利（US$/股；評價日到目標日）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
# v0.6：同業法的每股除以流通在外基本股數。同業 P/S 的市值是股價 × 流通股數，乘回來也要用同一口徑；DCF 才用含限制性股票與選擇權的評價股數
SHB = f"({I('sh_out')}+{I('asr_sh')})"
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!F{pvr}:K{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=PL!K{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{DR[s]['t']+0}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    # Comparable
    V[f"{col}{VR['rv']}"] = f"=((DATE(2027,1,31)-{I('px_date')})/365)*PL!F{PR[s]['rev']}+(1-(DATE(2027,1,31)-{I('px_date')})/365)*PL!G{PR[s]['rev']}"
    V[f"{col}{VR['psm']}"] = f"={I('ps_peer')}*{I('cm_adj')}"
    V[f"{col}{VR['ps_eq']}"] = f"={col}{VR['rv']}*{col}{VR['psm']}"
    V[f"{col}{VR['psc12']}"] = f"={col}{VR['ps_eq']}/{SHB}"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['pe_med']}"
    V[f"{col}{VR['ref_cur']}"] = f"={col}{VR['ntm']}*$B${VR['pe_own']}/{SHB}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ntm']}*{col}{VR['mult']}"
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['ev_c']}/{SHB}"
    V[f"{col}{VR['wa']}"] = None
vrow("pvx", "明確期 FCFF 現值（US$M）"); vrow("tvpv", "永續價值現值（US$M）"); vrow("ev", "企業價值 EV（US$M）"); vrow("eq", "股權價值（EV＋淨現金；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（目標時點 TTM 營收 × 同業 P／S × 相對倍數；EV／FCF 只作對照）").font = BOLD
vrow("rv", "目標日 TTM 營收（FY2027E 與 FY2028E 按日數加權；US$M）"); vrow("psm", "套用倍數（同業中位 P／S，現價日 " + PPD + "，逾期同業：" + PP_STALE + "；分母期間 TTM；×rel_mult）"); vrow("ps_eq", "P／S 股權價值（目標日；US$M）"); vrow("psc12", "Comparable 情境目標價（P／S 主腿；US$；股權價值÷流通在外基本股數；市值口徑，不再扣淨負債）")
vrow("ntm", "對照列（不進加權）：目標日 TTM 有槓桿自由現金流（FY2027E 與 FY2028E 按日數加權；US$M）"); vrow("mult", "對照列：套用倍數（同業中位 P／FCF，TTM；rel_mult＝1.00）"); vrow("ev_c", "對照列：P／FCF 股權價值（rel_mult＝1.00；US$M）"); vrow("comp12", "對照列：P／FCF 目標價（rel_mult＝1.00；US$；不進加權）")
vrow("ref_cur", "對照列：P／FCF 目標價（本公司現行相對值＝本公司現行 P／FCF；US$；不進加權）")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
for col, nm in zip("CDE", ("A", "B", "C")): pass
V[f"B{VR['wa']}"] = None
V[f"C{VR['wa']}"] = f"={wr('A')}"; V[f"D{VR['wa']}"] = f"={wr('B')}"; V[f"E{VR['wa']}"] = f"={wr('C')}"
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['psc12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["peerh"], 1, "同業倍數（StockAnalysis；P／FCF＝市值÷（EV÷(EV／FCF)）；家數 6，少於 8 不做迴歸）").font = BOLD
for j, h in enumerate(["P／FCF（TTM 分母）", "市值（US$B）", "EV（US$B）", "EV／FCF（TTM）", "資料日", "會計準則", "租賃處理", "逾期（相對現價日超過 2 個交易日）"], 2):
    V.cell(VR["peerh"], j, h).font = BOLD
PEERS = [("ServiceNow（NOW）", 105.84, 107.29, 22.59, datetime.date(2026, 11, 6), "US GAAP", "營業租賃不計入債務（US GAAP；StockAnalysis EV 未載明）"),
         ("Adobe（ADBE）", 93.14, 94.28, 8.90, datetime.date(2026, 11, 6), "US GAAP", "營業租賃不計入債務（US GAAP；未載明）"),
         ("Workday（WDAY）", 50.25, 50.62, 17.70, datetime.date(2026, 10, 26), "US GAAP", "營業租賃不計入債務（US GAAP；未載明）"),
         ("Intuit（INTU）", 91.31, 92.54, 10.68, datetime.date(2026, 11, 13), "US GAAP", "營業租賃不計入債務（US GAAP；未載明）"),
         ("HubSpot（HUBS）", 13.16, 12.06, 15.13, datetime.date(2026, 10, 26), "US GAAP", "營業租賃不計入債務（US GAAP；未載明）"),
         ("SAP（SAP）", 273.96, 274.08, 26.73, datetime.date(2026, 10, 26), "IFRS", "IFRS 16 租賃負債通常計入債務（推定；未載明）")]
for i, (nm, mc, ev, evf, dt, acc, ls) in enumerate(PEERS):
    r_ = VR[f"pe{i+1}"]
    V.cell(r_, 1, nm)
    for j, v in zip((3, 4, 5), (mc, ev, evf)): V.cell(r_, j, v).font = BLUE
    V.cell(r_, 2, f"=C{r_}/(D{r_}/E{r_})")
    V.cell(r_, 6, dt).number_format = "yyyy-mm-dd"; V.cell(r_, 6).font = BLUE
    V.cell(r_, 7, acc); V.cell(r_, 8, ls)
    V.cell(r_, 9, f'=IF(NETWORKDAYS(F{r_},{I("px_date")})-1>2,"逾期","")')
# 2026-12-24：P／FCF 對照列另用現價日市值重算。上表市值停在 10-26～11-13，之後股價下跌、本公司又大量買回，倍數已失真；
# 自由現金流沿用上表隱含值（市值 ÷ P／FCF），只換市值（現價日 P／S × TTM 營收＝市值）。只作對照，不進目標價。
import csv as _csv
_PF = {r["代號"]: float(r["最新 TTM 營收（百萬）"]) for r in _csv.DictReader(open(os.path.join(_SA, "data", "px", f"peer_fundamentals_{PXD}.csv"), encoding="utf-8-sig"))}
for j, h in ((10, "市值（US$B；%s 收盤）" % PPD), (11, "P／FCF（只換市值）")): V.cell(VR["peerh"], j, h).font = BOLD
for i, tk_ in enumerate(("NOW", "ADBE", "WDAY", "INTU", "HUBS", "SAP")):
    r_ = VR[f"pe{i+1}"]; V.cell(r_, 10, f"={PP['peers'][tk_]!r}*{_PF[tk_]!r}/1000"); V.cell(r_, 11, f"=J{r_}/(D{r_}/E{r_})")
V.cell(VR["pe_own"], 10, f"={I('px')}*{SHB}/1000"); V.cell(VR["pe_own"], 11, f"=J{VR['pe_own']}/(D{VR['pe_own']}/E{VR['pe_own']})")
V.cell(VR["pfh"], 1, "P／FCF 對照：市值換成 %s 收盤（自由現金流仍是資料商 10–11 月的近四季值；不進加權；情境 B）" % PPD).font = BOLD
vrow("pf_med", "同業中位數 P／FCF（市值已更新）", f"=MEDIAN(K{VR['pe1']}:K{VR['pe6']})")
vrow("pf_own", "Salesforce 自身 P／FCF（市值已更新）", f"=K{VR['pe_own']}")
vrow("pf_tp", "P／FCF 對照目標價：同業中位（市值已更新；US$）", f"=D{VR['ntm']}*B{VR['pf_med']}/{SHB}")
vrow("pf_owntp", "P／FCF 對照目標價：自身倍數（市值已更新；US$）", f"=D{VR['ntm']}*B{VR['pf_own']}/{SHB}")
vrow("pe_med", "同業中位數 P／FCF（TTM）", f"=MEDIAN(B{VR['pe1']}:B{VR['pe6']})")
vrow("pe_n", "家數", f"=COUNT(B{VR['pe1']}:B{VR['pe6']})")
r_ = VR["pe_own"]; V.cell(r_, 1, "Salesforce 自身（2026-11-13）P／FCF（TTM；StockAnalysis 市值 179.28、EV 210.26、EV／FCF 13.87）")
for j, v in zip((3, 4, 5), (179.28, 210.26, 13.87)): V.cell(r_, j, v).font = BLUE
V.cell(r_, 2, f"=C{r_}/(D{r_}/E{r_})"); V.cell(r_, 6, datetime.date(2026, 11, 13)).number_format = "yyyy-mm-dd"; V.cell(r_, 7, "US GAAP"); V.cell(r_, 8, "營業租賃不計入債務（推定）")
vrow("pe_ratio", "本公司現行倍數 ÷ 同業中位數（P／FCF）", f"=B{VR['pe_own']}/B{VR['pe_med']}")
vrow("pe_reval", "調整後 Comparable 需要的相對重估（同業中位數 ÷ 本公司現行倍數 − 1；僅供對照，基準改用歷史相對倍數）", f"=1/B{VR['pe_ratio']}-1")
vrow("ev_med", "對照：同業中位數 EV／FCF（TTM；舊口徑）", f"=MEDIAN(E{VR['pe1']}:E{VR['pe6']})")
vrow("ev_own", "對照：本公司 EV／FCF（TTM）", f"=E{VR['pe_own']}")
vrow("ev_ratio", "對照：EV／FCF 的本公司 ÷ 同業中位數", f"=B{VR['ev_own']}/B{VR['ev_med']}")
V.cell(VR["dh"], 1, "DCF 與 Comparable 的落差分解（情境 B；US$／股；公式）").font = BOLD
tt = f"PL!F{PR['B']['fcf_u']}"
vrow("d_sbc", "股票薪酬：P／FCF 對照口徑加回股票薪酬（DCF 不加回；以 rel_mult＝1.00 計）", f"=D{VR['mult']}*((DATE(2027,1,31)-{I('px_date')})/365*PL!F{PR['B']['sbc']}+(1-(DATE(2027,1,31)-{I('px_date')})/365)*PL!G{PR['B']['sbc']})/{SHB}")
vrow("d_lev", "槓桿：有槓桿自由現金流扣除稅後利息（Comparable 對股權；為負）", f"=D{VR['mult']}*((DATE(2027,1,31)-{I('px_date')})/365*PL!F{PR['B']['oth']}+(1-(DATE(2027,1,31)-{I('px_date')})/365)*PL!G{PR['B']['oth']})*(1-{I('tax')})/{SHB}")
vrow("d_time", "時點：Comparable 取目標日 TTM 現金流，相對以 FY2027E 現金流計的成長", f"=D{VR['mult']}*(((DATE(2027,1,31)-{I('px_date')})/365)*PL!F{PR['B']['fcff']}+(1-(DATE(2027,1,31)-{I('px_date')})/365)*PL!G{PR['B']['fcff']}-PL!F{PR['B']['fcff']})/{SHB}")
vrow("d_mult", "倍數與口徑殘差（P／S 主腿相對 DCF；含利潤率差、rel_mult、淨現金差、折現）", f"=D{VR['psc12']}-D{VR['dcf12']}-B{VR['d_sbc']}-B{VR['d_lev']}-B{VR['d_time']}")
vrow("d_tot", "落差合計（Comparable 目標價 − DCF 目標價；情境 B）", f"=D{VR['psc12']}-D{VR['dcf12']}")
V.cell(VR["sbh"], 1, "DCF（股票薪酬加回）讀數：只作對照，不進加權目標價（工作單 G5 第 3 條）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbh']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]
    V[f"{col}{VR['sb_pvx']}"] = f"={col}{VR['pvx']}+SUMPRODUCT(PL!F{PR[s_]['sbc']}:K{PR[s_]['sbc']},DCF!F{DR[s_]['frac']}:K{DR[s_]['frac']},DCF!F{DR[s_]['df']}:K{DR[s_]['df']})"
    V[f"{col}{VR['sb_tvpv']}"] = f"=(PL!K{PR[s_]['nopat']}+PL!K{PR[s_]['sbc']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{DR[s_]['pv']+1}"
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
V.cell(VR["alth"], 1, "方法對照（公式；只供比較，不進目標價）").font = BOLD
for _c, _h in zip("BCDE", ("同業法目標價（US$）", "加權目標價（US$）", "相對現價", "評等")): V[f"{_c}{VR['alth']}"] = _h; V[f"{_c}{VR['alth']}"].font = BOLD
def _alt(k, lab, comp):
    r_ = VR[k]; V.cell(r_, 1, "方法對照：" + lab); V[f"B{r_}"] = comp
    V[f"C{r_}"] = f"={I('w_dcf')}*$B${VR['dcf_tp']}+(1-{I('w_dcf')})*B{r_}"; V[f"D{r_}"] = f"=C{r_}/$B${VR['px']}-1"
    V[f"E{r_}"] = f'=IF(D{r_}>0.5,"強力買進",IF(D{r_}>0.25,"買進",IF(D{r_}>=-0.25,"中立",IF(D{r_}>=-0.5,"放空","強力放空"))))'
_cb = f"$B${VR['comp_tp']}"; _m = lambda x: f"={_cb}/{I('cm_adj')}*{x}"
_alt("alt_base", "基準（市值口徑、係數夾在歷史範圍、÷ 流通在外基本股數）", f"={_cb}")
_alt("alt_ev", "企業價值口徑（把同業倍數當企業價值倍數，乘出後扣本公司淨負債）", f"={_cb}+$B${VR['netcash']}/{SHB}")
_alt("alt_raw", "係數不夾在歷史範圍", _m(I("rel_raw")))
_alt("alt_ttm", "成長比改用過去 12 個月（v0.5 的做法，含 Informatica 併入）", _m(f"SQRT({I('rel_ps')}*{I('psg_med')}*{I('rel_gr_ttm')})"))
_alt("alt_ps", "只用 PS 讀數，不調成長", _m(I("rel_ps")))
_alt("alt_cur", "係數用現行相對 P/S（現價 × 流通股數 ÷ 近四季營收，除以同業中位）", _m(f"({I('px')}*{SHB}/{I('ttm_rev')}/{I('ps_peer')})"))
_alt("alt_one", "係數設 1（與同業中位同倍數）", _m("1"))
_alt("alt_lo", "係數用近 20 季最低", _m(I("rm_min")))
_alt("alt_hi", "係數用近 20 季最高", _m(I("rm_max")))
_alt("alt_dil", "同業法改除以評價股數（v0.5 的做法）", f"={_cb}*{SHB}/$B${VR['sh']}")
V.cell(VR["alt_chk"], 1, "檢查：基準列與加權目標價之差（應為 0）"); V[f"B{VR['alt_chk']}"] = f"=ABS(C{VR['alt_base']}-B{VR['tp']})"
V.cell(VR["alt_app"], 1, "檢查：PSG 讀數適用嗎（兩邊未來一年成長都要 2% 以上）"); V[f"B{VR['alt_app']}"] = f'=IF(MIN({I("g_own")},{I("peer_g")})>=0.02,"適用","不適用：改只用 PS 讀數")'
V.cell(VR["uh"], 1, "上檔空間三段歸因（原則第 47 條；加權上檔空間＝三項合計）").font = BOLD
vrow("u_dcf", "DCF 貢獻（DCF 目標價權重 ×（DCF 目標價 ÷ 現價 − 1））", f"={I('w_dcf')}*(B{VR['dcf_tp']}/B{VR['px']}-1)")
vrow("u_comp", "未調整 Comparable 貢獻（rel_mult＝1 的 Comparable）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}/{I('cm_adj')}/B{VR['px']}-1)")
vrow("u_adj", "相對倍數調整貢獻（rel_mult − 1 的部分；基準為歷史相對倍數）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}-B{VR['comp_tp']}/{I('cm_adj')})/B{VR['px']}")
vrow("u_tot", "加權上檔空間（檢查：等於上列三項合計）", f"=B{VR['u_dcf']}+B{VR['u_comp']}+B{VR['u_adj']}")
# DCF 頁公式補完（需 Val 位置）
for s in "ABC":
    d = DR[s]
    for y in YEARS[3:]:
        c = YC[y]; i = YEARS.index(y) - 3
        if y == "FY2027":
            Dp[f"{c}{d['frac']}"] = f"=(DATE(2027,1,31)-{I('px_date')})/365"
            Dp[f"{c}{d['t']}"] = f"={c}{d['frac']}/2"
        else:
            Dp[f"{c}{d['frac']}"] = 1
            Dp[f"{c}{d['t']}"] = f"=$F{d['frac']}+{i-1}+0.5"
        Dp[f"{c}{d['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{d['t']}"
        Dp[f"{c}{d['pv']}"] = f"={c}{d['fcff']}*{c}{d['frac']}*{c}{d['df']}"
    # 永續價值折現時點＝FY2032 年底 ＝ 剩餘期間 ＋5 年
    Dp.cell(d["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年）"); Dp[f"K{d['pv']+1}"] = f"=$F{d['frac']}+5"
    Dp.cell(d["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊−資本支出−營運資金增加）−FCFF（應為 0）")
    for y in YEARS[3:]:
        c = YC[y]
        Dp[f"{c}{d['pv']+2}"] = f"={c}{d['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']})"
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    V[f"{col}{VR['tvpv']}"] = f"=PL!K{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{DR[s]['pv']+1}"
    V[f"{col}{VR['ntm']}"] = f"=((DATE(2027,1,31)-{I('px_date')})/365)*PL!F{PR[s]['fcf_cf']}+(1-(DATE(2027,1,31)-{I('px_date')})/365)*PL!G{PR[s]['fcf_cf']}"

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC ±1 點案例）。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（US$M）"), ("ev_imp", "現價隱含的企業價值（US$M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("mult_imp", "現價隱含的 P／FCF 倍數（現價市值÷目標日 TTM 有槓桿自由現金流，情境 B）"), ("mult_peer", "同業中位數 P／FCF（TTM）"), ("ps", "分部加總：不適用（本模型為單一營運分部，Comparable 以現金流倍數）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
# k_m：每年 rev*(1-t)*0.01*DF*frac 之和 ＋ 永續項
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in YEARS[3:])
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=Val!B{VR['emkt']}/Val!D{VR['ntm']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['pe_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異。"
RCR = {}
NEWG = "oth" in STEPS
if "rev" in STEPS:
    SUB9 = f"({I('apps_9m')}+{I('data_9m')}+{I('hedge27')})"; REV9 = f"({SUB9}+{I('ps_9m')})"
    Q4REV = f"(PL!F{STR['營收']}-{REV9})"; Q4SUB = f"(Seg!F{SR['B']['sub']}-{SUB9})"; Q4PSM = f"(Seg!F{SR['B']['ps']}-{I('ps_9m')})"
    Q3EX = f"({I('apps_q3')}+{I('data_q3')})"; Q4EX = f"(Seg!F{SR['B']['apps']}+Seg!F{SR['B']['data']}-{I('apps_9m')}-{I('data_9m')})"
rec_rows = [
 ("h1", "1. 合併層：FY2027（情境 B）", None),
 ("rev27", "營收（US$M）", ("=PL!F%d" % STR["營收"], f"={I('guid_fy_lo')}", f"={I('guid_fy_hi')}", "未找到", "公司指引 46.25–46.40B（Q3 FY27 新聞稿，2026-12-02；舊指引 Q2 新聞稿 46.1–46.4B）；財報後共識未取得（財報前共識 46.11B 已過期，不採用），Interested-party") if NEWG else ("=PL!F%d" % STR["營收"], 46100, 46400, 46110, "公司指引 46.1–46.4B（Q2 FY27 新聞稿）；共識 46.11B 為財報前（Futurum 轉述），Interested-party")),
 ("q4rev", "Q4 營收（模型＝FY2027E 減前三季實績；US$M）", (f"={Q4REV}", f"={I('guid_q4_lo')}", f"={I('guid_q4_hi')}", "—",
    f'="與公司指引並列，不向指引收斂：模型 Q4 營收比指引下緣 "&TEXT(B{{r}}-C{{r}},"+#,##0;-#,##0")&"、中值 "&TEXT(B{{r}}-(C{{r}}+D{{r}})/2,"+#,##0;-#,##0")&"、上緣 "&TEXT(B{{r}}-D{{r}},"+#,##0;-#,##0")&" 百萬美元；模型 Q4 年增 "&TEXT(B{{r}}/11201-1,"0.0%")&"（公司指引 8%–10%）；模型 FY2027 營收比指引區間 "&TEXT(PL!F{STR["營收"]}-{I("guid_fy_hi")},"+#,##0;-#,##0")&"（相對上緣）、"&TEXT(PL!F{STR["營收"]}-{I("guid_fy_lo")},"+#,##0;-#,##0")&"（相對下緣）百萬美元"') ) if "rev" in STEPS and NEWG else ("q4rev", "Q4 營收（本步驟不適用）", ("—", None, None, None, "營收步驟關閉（影響拆解用）")),
 ("q4sub", "Q4 差在哪一項：訂閱與支援（模型；US$M）", (f"={Q4SUB}", None, None, "—",
    f'="模型 Q4 訂閱與支援（Apps＋Data 360 等，不含 Hedging）季增 "&TEXT({Q4EX}/{Q3EX}-1,"0.00%")&"（取公司 FY2024、FY2025 歷史 Q3→Q4 季節性 {SUB_BASE*100:.2f}%，區間 {SUB_LOW*100:.2f}%–{SUB_HIGH*100:.2f}%）；模型 Q4 專業服務 "&TEXT({Q4PSM},"#,##0")&"（季增 "&TEXT({Q4PSM}/{I("ps_q3")}-1,"0.0%")&"）。若專業服務同模型，公司 Q4 指引中值 "&TEXT(({I("guid_q4_lo")}+{I("guid_q4_hi")})/2,"#,##0")&" 隱含訂閱與支援季增 "&TEXT((({I("guid_q4_lo")}+{I("guid_q4_hi")})/2-{Q4PSM})/{Q3EX}-1,"0.00%")&"：模型與指引的差距全部在訂閱與支援的季增（模型專業服務假設與指引隱含無法分開，指引未拆項）。公司 Q4 實績與其指引的歷史差距未驗證（本版未做）"') ) if "rev" in STEPS and NEWG else ("q4sub", "Q4 訂閱與支援（本步驟不適用）", ("—", None, None, None, "營收步驟關閉（影響拆解用）")),
 ("om27", "GAAP 營業利益率", ("=PL!F%d" % STR["營業利益率"], f"={I('guid_om')}", f"={I('guid_om')}", "未找到", "公司 FY2027 GAAP 營業利益率指引 20.0%（Q3 FY27 新聞稿；舊指引 20.1%）。v0.6 起全年直接採公司指引：公司第四季利益率歷年低於前三季（FY2025 前三季營業費用率 57.7%、Q4 59.6%；FY2026 前三季營業利益率 21.3%、全年 20.1%），前三季 21.5% 不能代表全年，也不該延伸到終值；高案保留 21.5%") if NEWG else ("=PL!F%d" % STR["營業利益率"], 0.201, 0.201, "未找到", "公司指引 GAAP 20.1%（Q2 FY27 新聞稿）；本模型 FY2027 以上半年費用率外推，高於指引的差額來自下半年重組與費用假設")),
 ("q4ebit", "Q4 營業利益（模型＝FY2027E 減前三季實績；指引欄＝GAAP 營業利益率指引 × FY 營收指引 − 前三季實績，隱含值；US$M）", (f"=PL!F{STR['營業利益']}-{I('ebit_9m')}", f"={I('guid_om')}*{I('guid_fy_lo')}-{I('ebit_9m')}", f"={I('guid_om')}*{I('guid_fy_hi')}-{I('ebit_9m')}", "—",
    f'="模型 Q4 營業利益率 "&TEXT(B{{r}}/{Q4REV},"0.0%")&"（全年 "&TEXT({I("om27")},"0.0%")&" 減前三季實績 "&TEXT({I("ebit_9m")}/{I("rev_9m")},"0.0%")&"），指引隱含約 "&TEXT(C{{r}}/{I("guid_q4_lo")},"0.0%")&"；Q4 營業利益模型比指引隱含值高 "&TEXT(B{{r}}-(C{{r}}+D{{r}})/2,"#,##0")&" 百萬美元（中值），來自模型營收略高於指引"') ) if "rev" in STEPS and NEWG and "cost" in STEPS else ("q4ebit", "Q4 營業利益（本步驟不適用）", ("—", None, None, None, "步驟關閉（影響拆解用）")),
 ("eps27", "GAAP 稀釋 EPS（US$）", ("=PL!F%d" % STR["EPS（GAAP 稀釋，美元）"], f"={I('guid_eps_lo')}", f"={I('guid_eps_hi')}", "未找到", "公司指引 10.63–10.65（Q3 FY27 新聞稿）；前三季實績 9.15（Verified）。模型略高，差在稅率：模型用 21%，公司 GAAP 稅率指引約 23.0%；本模型業外淨額（前三季實績＋Q4 利息假設）、稅率 21%（前三季實際 GAAP 稅率 23.3%）與股數 830M 為輸入假設，EPS 僅作顯示") if NEWG else ("=PL!F%d" % STR["EPS（GAAP 稀釋，美元）"], 10.21, 10.25, "未找到", "公司 GAAP EPS 指引 10.21–10.25；本模型業外淨額與股數為假設（Assumed），差異主要來自股數與策略投資利得")),
 ("capex27", "資本支出占營收", ("=In!E%d" % IR["capex_pct"], 0.015, 0.015, "未找到", "公司指引約 1.5%（Q3 FY27 新聞稿，未變），本模型直接採用（Interested-party）；前三季實際 1.4%") if NEWG else ("=In!E%d" % IR["capex_pct"], 0.015, 0.015, "未找到", "公司指引約 1.5%，本模型直接採用（Interested-party）")),
 ("h2", "2. 共識（EPS 口徑不同，不判定）", None),
 ("c1", "FY2027 EPS 共識 16.7553；FY2028 EPS 共識 16.0067（247wallst 2026-09-29；口徑未載明，與 non-GAAP 指引 16.67–16.71 一致，含策略投資利得）", ("—", None, None, None, "本模型為 GAAP，不與 non-GAAP 共識直接比較；non-GAAP 預測本版未建；上列為財報前共識，已過期，本版未更新")),
 ("c2", "FY2028 營收共識", ("=PL!G%d" % STR["營收"], None, None, "未找到", "FY2028 營收共識未找到（stockanalysis 頁面為 2025-04 舊資料，不採用）")),
 ("c3", "賣方平均目標價與家數", ("=Val!B%d" % VR["tp"], None, None, "未找到", "同日期可引用的平均目標價與家數未找到；247wallst 2026-09-29：56 則評等，40 買進、14 持有、2 強力賣出；TIKR 引 Guggenheim 2026-07-01 稱 Street 平均約 246 美元（單點）；均為財報前，已過期")),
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
            if isinstance(v, str) and "{r}" in v: v = v.replace("{r}", str(r))
            if v is not None: Rc.cell(r, j, v)
    r += 1
Rc.cell(r + 1, 1, "3. 同業日期與口徑").font = BOLD
Rc.cell(r + 2, 1, "同業 EV／FCF（P／FCF 對照列，不進加權）取自 StockAnalysis 的日期為 2026-10-26 至 2026-11-13，本版未換到現價日 " + PPD + "（資料庫無同業 FCF 現價檔），相對現價日全部逾期；家數 6，少於 8 不做迴歸；EV／FCF 的 FCF 口徑加回股票薪酬，本模型以 FCFF 加股票薪酬對應。未取得 NTM 口徑倍數（原則第 10 節第 7 條），以 TTM 倍數代理。")
Rc.cell(r + 3, 1, "4. Q3 FY27 實績（截至 2026-10-31，2026-12-02 公布）已滾入：Hist 改為前三季實績、毛利率基準為前三季（營業利益率 v0.6 起改採全年指引）、資產負債表（現金、有價證券、策略投資、債務）改 2026-10-31、股數改用 10-Q 封面；數字取自工作單 G15（專案主串讀 8-K 附件 99.1 原文），本建置者未自行開原文。v0.5 起股數、RSU、選擇權、融資租賃、債務本金改用 Q3 FY27 10-Q（2026-12-03 申報）：封面股數 796M（2026-11-27）已含 ASR 最終再交付，不再另扣；附註 6 列出併購對價 Qualified 約 1.2B、Contentful 約 1.5B、Fin 約 3.4B，未列各案營收貢獻，故 Q4 併購增量以 0（區間 0–100M）假設，缺的數字是 Q3 交割交易於 Q3 已認列的營收與其年化營收。新聞稿未揭露 Agentforce ARR、AI bookings、token 量；agent27 無新讀數，不更新。Agentic Work Units（AWU）新口徑：Q1 1.8、Q2 4.0、Q3 7.2 十億次，累計 15.2 十億次（Q1、Q2 重述，納入併購而來的活動）；舊口徑累計 Q4 FY26 2.4、Q1 3.8、Q2 7.0 十億次（單季 Q2 3.2）；新數列三季相加 1.8＋4.0＋7.2＝13.0，與公布累計 15.2 差 2.2（新聞稿未逐季列出差額來源，未硬湊）；兩口徑不可比，tok_task（累計 token ÷ 累計 AWU，舊口徑 Q1 FY27 28.6 兆 ÷ 3.8B）不得用舊口徑 token 對新 AWU，待 AI供應鏈 登錄；失效條件改觀察 AWU 與 cRPO。") if NEWG else Rc.cell(r + 3, 1, "4. 本步驟關閉（影響拆解用）。")
Rc.cell(r + 4, 1, "5. 新二分類 Agentforce Apps／Data 360 等 於 FY2026 全年與 Q3、Q4 FY26 未回溯：未找到，FY2027 以後才有可比基期；Q4 季節性因此套用訂閱與支援整體的歷史讀數（類比）。")
Rc.cell(r + 6, 1, "7. 其他對照與註記").font = BOLD
Rc.cell(r + 7, 1, "負債成本對照：本模型稅前 kd＝rf＋利差；Q3 FY27 10-Q 債務加權平均利率 4.64%（本金 39,500M）；負債權重約 19%，兩者差距對 WACC 影響小。Q3 利息費用 467（前三季 1,257）顯示債務增加後利息成本大幅上升，oth_run 假設 −1,200 低於 Q3 年化 1,868，低端 −1,800 已涵蓋（未調整基準）。")
Rc.cell(r + 8, 1, "公司指引新舊並列（US$M；舊＝Q2 FY27 新聞稿 2026-08-26，新＝Q3 FY27 新聞稿 2026-12-02）：FY2027 營收 46,100–46,400 → 46,250–46,400；GAAP 營業利益率 20.1% → 20.0%（non-GAAP 34.3%）；Q4 營收（新增）12,140–12,290；cRPO 年增（固定匯率）Q3 指引 14% → Q4 指引約 10%（名目約 9%）；資本支出約營收 1.5%（未變）；non-GAAP 稅率 20.5%（未變）；GAAP 稅率 Q4 約 21.3%、FY27 約 23.0%；稀釋股數 Q4 807M、FY27 830M（不含 Q4 可能的買回；基本股數 Q4 797M、FY27 825M）；FY27 營業現金流與自由現金流年增約 4%–5%；GAAP EPS 10.21–10.25 → 10.63–10.65（non-GAAP 17.31–17.33）。" if NEWG else "Hedging gains：Q2 FY27 新聞稿列 9。")
Rc.cell(r + 9, 1, "FY2028 起每年的 FCFF 逐年不連續：FY2027E 為前三季實績加 Q4 假設外推、FY2028 起為情境路徑，營運資金流入與業外淨額採新基準（Assumed）。股票薪酬口徑：現金流量表 Q3 990、前三季 2,753；non-GAAP 調節附註（不含重組）Q3 993、前三季 2,767；損益表附註另列重組相關 2、14；新聞稿未解釋差異，模型沿用現金流量表口徑（sbc_pct＝前三季 8.07%）。股數讀數：同業法用 10-Q 封面流通股 796M（2026-11-27），公司 Q4 基本股數指引 797M；DCF 用評價股數 836M（加未歸屬 RSU 40M 全額；選擇權履約價高於現價，淨增 0），高於公司 Q4 稀釋股數指引 807M，因公司用庫藏股法、本庫規則為全額計入。")
RCR["dom_h"] = r + 11
Rc.cell(r + 11, 1, "8. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): Rc.cell(r + 12, j, h).font = BOLD
kq = json.load(open(KREQ, encoding="utf-8")) if KREQ else None
for i_, row_ in enumerate(kq["rows"] if kq else []):
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): Rc.cell(r + 13 + i_, j, v)
    Rc.cell(r + 13 + i_, 1, row_["label"])
if kq: Rc.cell(r + 13 + len(kq["rows"]), 1, "反解結果對應輸入指紋 " + str(kq["fingerprint"]) + "；" + ("與本檔一致" if kq["fingerprint"] == fp0 else "與本檔不一致（過期，須重跑）"))
Rc.cell(r + 13 + len(kq["rows"] if kq else []) + 2, 1, "9. DCF 股票薪酬加回對照（不進加權目標價）").font = BOLD
Rc.cell(r + 13 + len(kq["rows"] if kq else []) + 3, 1, f'="DCF（股票薪酬加回）每股價值（評價日）：情境 A／B／C＝"&TEXT(Val!C{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!D{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!E{VR["sb_vps0"]},"0.00")&" 美元；不加回＝"&TEXT(Val!C{VR["vps0"]},"0.00")&"／"&TEXT(Val!D{VR["vps0"]},"0.00")&"／"&TEXT(Val!E{VR["vps0"]},"0.00")&" 美元"')
Rc.cell(r + 13 + len(kq["rows"] if kq else []) + 4, 1, f'="DCF（股票薪酬加回）目標價（情境加權）"&TEXT(Val!B{VR["sb_tp"]},"0.00")&" 美元，相對現價 "&TEXT(Val!B{VR["sb_up"]},"0.0%")&"；不加回 DCF 目標價 "&TEXT(Val!B{VR["dcf_tp"]},"0.00")&" 美元；差額主要來自股票薪酬占營收約 8%（加回後 DCF 與 Comparable 的現金流口徑一致）。"')
Rc.cell(r + 5, 1, "6. 未找到清單：見 research_salesforce.md 第 9 節；另 Blume β 只有單一來源、財報後共識與賣方目標價未找到。")

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon）本模型不適用（軟體公司不持有算力）。"
base_vals = {k: IR[k] for k in IR}
fp = fp0
BUILD_ID = f"salesforce-v{VER}-{fp}"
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
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskTokMult、IF_PriceRef_Luna／Sol／Astra、IF_FullCostDefault_Sol／Luna、IF_FullCost_Sol（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", "software_ai/salesforce/data/research_salesforce.md、facts_salesforce.csv"),
            ("公司申報", "Salesforce 8-K 附件 99.1（2026-12-02 Q3 FY27，https://www.sec.gov/Archives/edgar/data/1108524/000110852426000258/crm-q3fy27xexhibit991.htm；2026-08-26 Q2 FY27；2026-05 Q1 FY27；2026-02-25 Q4 FY26；2025-12-03 Q3 FY26）；10-K FY2026（2026-03-02）；10-K FY2025"),
            ("同業倍數", "StockAnalysis statistics 頁（NOW、ADBE、WDAY、INTU、HUBS、SAP、CRM）"),
            ("本版事前驗證", "未做（專案負責人 2026-11-16 23:27）"),
            ("市場輸入（G14）", f"現價 software_ai/data/px/closes_{PXD}.csv（CRM）；rf software_ai/data/market_params_{PXD}.json（US）；同業 P／S software_ai/data/relmult_hist/out/{PPF}；相對倍數 software_ai/data/relmult_hist/out/salesforce.json（{RM_METHOD}）"),
            ("財報實績（G15）", "Q3 FY27（截至 2026-10-31，2026-12-02 公布）已滾入：數字取自工作單 G15 第 2、8 節（專案主串讀 8-K 附件 99.1 原文列出），本建置者未自行開原文；v0.5 起資產負債與股數附註改用 Q3 FY27 10-Q（SEC 0001108524-26-000260）。Q3→Q4 歷史季節性：Q3 FY25 與 Q3 FY24 欄 https://www.sec.gov/Archives/edgar/data/1108524/000110852424000033/crm-q3fy25xexhibit991.htm；Q4 FY25 與 Q4 FY24 欄 https://www.sec.gov/Archives/edgar/data/0001108524/000110852425000002/crm-q4fy25xexhibit991.htm；FY2026 兩季見 facts_salesforce.csv。ASR：Q1 FY27 10-Q SEC 0001108524-26-000127、Q2 FY27 10-Q 0001108524-26-000190"),
            ("市場輸入與財報的時點差", "現價與同業 P／S 為每週換價後收盤（財報公布後）；無風險利率與相對倍數沿用最近一次更新，日期見 In 頁")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = (f'="Salesforce 個股模型 v{VER}｜資料截止 "&TEXT({I("data_date")},"yyyy-mm-dd")&"（模型內最新實績季 Q3 FY27，截至 2026-10-31）｜成品日 "&TEXT({I("build_date")},"yyyy-mm-dd")&"｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
Rm["A3"] = ('="命題：AI 進入席位型軟體後，每單位營收＝AI 帶來的代理營收增量 − 席位被替代的侵蝕 − 推論成本；本模型以 Salesforce 的席位型營收（席位 × 每席位年費，扣替代）加上代理任務數 × 每任務單價推導 Agentforce Apps，其餘沿用公司揭露口徑。情境 B 在 FY"'
            f'&"2032 的 AI 淨效果為 "&TEXT(Seg!K{SR["B"]["net"]}/1000,"0.0")&" 十億美元（代理營收 "&TEXT(Seg!K{SR["B"]["incr"]}/1000,"0.0")&" − 席位侵蝕 "&TEXT(Seg!K{SR["B"]["eros"]}/1000,"0.0")&" − 推論成本 "&TEXT(Seg!K{SR["B"]["inf"]}/1000,"0.0")&"）。"')
Rm["A4"] = "命題的可證偽指標：每任務推論成本占實現單價的比例、席位年增、Agentforce 營收占比；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在席位替代率落在情境 A 到 C 區間、推論成本取每任務 token 公司揭露推得值與 Tokenomics 市場價且不降價的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("val_rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）；收支關卡（FY2027–FY2031 自由現金流扣股利合計，情境 B）"&TEXT({VB("gate_b")}/1000,"0.0")&" 十億美元"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("d_tot","D") if False else VB("d_tot")},"0.0")&" 美元＝股票薪酬 "&TEXT({VB("d_sbc")},"0.0")&"、槓桿 "&TEXT({VB("d_lev")},"0.0")&"、時點 "&TEXT({VB("d_time")},"0.0")&"、倍數殘差 "&TEXT({VB("d_mult")},"0.0")&"。"')
Rm["A7"] = (f'="二、情境 B FY2027 營收 "&TEXT(PL!F{STR["營收"]}/1000,"0.0")&" 十億美元，公司指引 "&TEXT(Recon!C{RCR["rev27"]}/1000,"0.00")&" 至 "&TEXT(Recon!D{RCR["rev27"]}/1000,"0.00")&" 十億美元（Recon；本模型不向指引收斂，差距見 Recon）；其中 Agentforce 代理營收約 "&TEXT(Seg!F{SR["B"]["agent"]}/1000,"0.0")&" 十億美元（公司自揭 ARR，Interested-party）。"')
Rm["A8"] = (f'="三、每任務推論成本（公司揭露的 token 數 × Tokenomics 市場價）占實現單價 "&TEXT(Seg!G{SR["B"]["inf"]}/Seg!G{SR["B"]["agent"]},"0%")&"；以模型商全成本計僅約 "&TEXT(Seg!G{SR["B"]["inf_full"]}/Seg!G{SR["B"]["agent"]},"0%")&"（只作下限對照）。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、上檔空間 "&TEXT({VB("u_tot")},"0.0%")&"＝DCF 貢獻 "&TEXT({VB("u_dcf")},"0.0%")&"＋未調整 Comparable 貢獻 "&TEXT({VB("u_comp")},"0.0%")&"＋相對倍數調整貢獻 "&TEXT({VB("u_adj")},"0.0%")&"；相對倍數 rel_mult＝"&TEXT({I("cm_adj")},"0.00")&"（PS 與 PSG 歷史相對值幾何平均，成長比兩邊都用未來一年，夾在近 20 季最低到最高之間，Derived；PS 單用 "&TEXT({I("rel_ps")},"0.00")&"、PSG 單用 "&TEXT({I("rel_psg")},"0.00")&"），套在同業中位 P／S 上（口徑一致，G6）；兩讀數分歧 "&TEXT({I("rel_div")},"0%")&IF({I("rel_div")}>0.3,"，超過 30%：原因為成長比 "&TEXT({I("rel_gr")},"0.00")&"（本公司營收年增低於同業）","，未超過 30%")&"；本公司現行 P／FCF 為同業中位數的 "&TEXT({VB("pe_ratio")},"0.00")&" 倍。"')
Rm["A12"] = "v1.3 展示層"
FLIP_TXT = ""; GUID_TXT = ""
_iv = {x[0]: x[4] for x in INP}
G_Q4 = ((_iv["guid_q4_lo"] + _iv["guid_q4_hi"]) / 2 - _iv["ps_q3"] * (1 + _iv["q4g_ps"])) / (_iv["apps_q3"] + _iv["data_q3"]) - 1 if "guid_q4_lo" in _iv and "q4g_ps" in _iv else 0
if IMP and FULL:
    _r = IMP; _d = lambda a, b: _r[b]["tp"] - _r[a]["tp"]; _cross = _r[0]["rec"] != _r[-1]["rec"]
    _bound = _r[-1]["px"] * 0.75; _dist = (_r[-1]["up"] + 0.25) * 100
    _stepnames = ["營收", "費用率", "資產負債表", "股數（ASR 結算）", "併購假設", "其他"]
    _contrib = "、".join("%s %+.2f" % (_stepnames[i - 1], round(_d(i - 1, i), 2) + 0.0) for i in range(1, 7))
    _q4eff = max([abs(c["tp"] - sens["base_tp"]) for c in (sens["cases"] if sens else []) if c["key"].startswith("q4g_") and c["side"] in ("低", "高")] or [0])
    # Sens 單項區間：與基準評等不同者（只算有 low／high 的單項案，不含對照案）
    _single = [c for c in (sens["cases"] if sens else []) if c["side"] in ("低", "高")]
    _flip = [c for c in _single if c["rec"] != _r[-1]["rec"]]
    _cnt = {t_: sum(1 for c in _single if c["rec"] == t_) for t_ in ("放空", "中立", "買進")}
    FLIP_TXT = ("Sens %d 個單項案加 %d 個價格與成本聯動組合案（低／高端各算一案）的評等：放空 %d、中立 %d、買進 %d，兩端不同向者多（評等不穩健）；基準以外另有對照案（現價 ×0.90、Q4 季增取指引隱含讀數等）見 Sens 頁。" % (len(_single) - 2, 2, _cnt["放空"], _cnt["中立"], _cnt["買進"])) if sens else ""
    _shc = next((c for c in sens["cases"] if c["key"] == "sh_out" and c["side"] == "高"), None) if sens else None
    _q4c = next((c for c in sens["cases"] if c["key"] == "q4g_apps,q4g_data"), None) if sens else None
    GUID_TXT = ""
    if _shc and _q4c:
        GUID_TXT = (f"兩個公司指引讀數都落在放空側：公司 Q4 基本股數指引 797M 比模型的 789M 多 8M，照此讀法（封面口徑 827M）評價股數約 {_r[-1]['sh'] + _iv['sh_out'] * 0 + 8:.0f}M，加權目標價約 {_shc['tp']:.1f}、上檔約 {_shc['up'] * 100:.1f}%，評等{_shc['rec']}；"
                    f"Q4 季增改取公司指引中值隱含的 {G_Q4 * 100:+.2f}% 時加權 {_q4c['tp']:.2f}、上檔 {_q4c['up'] * 100:.2f}%，評等{_q4c['rec']}；兩者都是利害關係方讀數（公司指引），本模型不採為基準。")
    if _cross:
        _cross_at = next(i for i in range(1, 7) if _r[i]["rec"] != _r[0]["rec"])
        _sh_flip = _r[-1]["sh"] * (_r[-1]["tp"] / _bound)
        CROSS_TXT = (f"評等由{_r[0]['rec']}跨級為{_r[-1]['rec']}，距邊界僅 {_dist:.2f} 個百分點（加權目標價 {_r[-1]['tp']:.2f}，邊界 {_bound:.2f}，差 {_r[-1]['tp'] - _bound:.2f} 美元）。"
                     f"唯一原因：本版財報滾入（市場輸入未動），跨級發生在「{_stepnames[_cross_at - 1]}」一步；各步對加權目標價的貢獻（美元，依序累加，貢獻隨加入順序而異）：{_contrib}。"
                     f"依據等級：股數為公司原文兩端相減（ASR 合計 133M－初次交付 103M＝30M，Derived）；營收取公司自己 2 年歷史季節性（Analogy，只有 2 個樣本）；費用率持平於前三季實績（原則第 35 條）；資產負債表 Verified。"
                     f"成立條件：評價股數 {_r[-1]['sh']:.1f}M 不再增加（約多 {_sh_flip - _r[-1]['sh']:.1f}M 股、{(_sh_flip / _r[-1]['sh'] - 1) * 100:.1f}% 即回到放空），且同業 P／S、相對倍數維持 2026-12-02 資料檔。{GUID_TXT}"
                     f"{FLIP_TXT}差距遠小於多數單項區間的影響，但大於 Q4 季節性區間本身的影響（單項最大 {_q4eff:.2f} 美元）：換言之 Q4 季節性假設單獨翻不了評等，跨級來自股數結算；放空與中立在現有證據上分不出來（不是沒找到）：這是在證據邊界外做的讀法，不應當作評等變動訊號。"
                     "重判觸發點：Q3 FY27 10-Q 封面股數與企業合併附註取得時；Q4 FY27 實績（約 2027-02）；下次換價（財報後現價）。")
        CROSS_SHORT = f"評等由{_r[0]['rec']}跨級，唯一原因為財報滾入；邊界上分不出來，兩個公司指引讀數都落在放空側。"
    else:
        CROSS_TXT = "評等未跨級（%s），距 −25%% 邊界 %.2f 個百分點。%s" % (_r[-1]["rec"], _dist, FLIP_TXT)
        CROSS_SHORT = "評等未跨級。"
    CROSS_TXT = FLIP_TXT; CROSS_SHORT = ""   # v0.5：跨級說明是 v0.4 當時的紀錄，留在 A16 與 README.md
    Rm["A5"] = Rm["A5"].value + '&"。' + CROSS_TXT + '"'
else:
    CROSS_TXT = ""; CROSS_SHORT = ""
Rm["A13"] = (f'="Salesforce："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"；距 −25% 邊界 "&TEXT(({VB("up")}+0.25)*100,"0.00")&" 個百分點）；{CROSS_SHORT}本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = ("本版（v0.6，2026-12-24）：FY2027 全年營業利益率改採公司指引 20.0%（原用前三季 21.5%）；收購無形資產攤銷照 10-Q 攤銷表遞減（原永久持平）；同業法改除以流通在外基本股數；成長比兩邊改為未來一年並把係數夾在近 20 季範圍；補上資產負債表日到評價日之間的現金流；限制性股票改全額計入；期間股利改為每季 0.44。評等不變。前一版（v0.5）改用 Q3 FY27 10-Q 的股數、租賃、債務本金。現價為財報公布後收盤。單一營運分部（10-K）；營收分部取公司新二分類；命題子列（席位型、代理營收）為本模型拆分（Assumed）；推論成本單價讀 Tokenomics（基準與 v22.6 相同），不自行估 token 價格；每任務 token 為舊口徑 AWU 推得值（AWU 口徑已重述，不可比，待 AI供應鏈 登錄），ptok 為 Analogy。")
if IMP and FULL:
    Rm["A16"] = ("影響拆解（整本重算；加權目標價，美元）：v0.3 %.2f（上檔 %.1f%%，%s）→ ＋營收（前三季實績與 Q4 季節性）%.2f → ＋費用率（前三季基準）%.2f → ＋資產負債表 %.2f → ＋股數（ASR 結算）%.2f → ＋併購假設 %.2f → ＋其他＝v0.4 %.2f（上檔 %.1f%%，%s）；這是 v0.4 建置當時的紀錄（當時以 v0.3 的輸入重建得到 %.2f；v0.5 起輸入已換，不再能重現）；v0.5 到 v0.6 的拆解與細表見資料夾 README.md。"
                 % (IMP[0]["tp"], IMP[0]["up"] * 100, IMP[0]["rec"], IMP[1]["tp"], IMP[2]["tp"], IMP[3]["tp"], IMP[4]["tp"], IMP[5]["tp"], IMP[6]["tp"], IMP[6]["up"] * 100, IMP[6]["rec"], IMP[0]["tp"]))
else:
    Rm["A16"] = "影響拆解：見資料夾 README.md（本檔為非全開分組建置，僅供影響拆解用）。"
if "rev" in STEPS and NEWG:
    Rm["A17"] = (f'="Q4 假設（公司自己的歷史 Q3→Q4 季節性，不向指引收斂）：訂閱與支援季增 {SUB_BASE*100:.2f}%（區間 {SUB_LOW*100:.2f}%–{SUB_HIGH*100:.2f}%，FY2024、FY2025；FY2026 因 Informatica 併入不進基準）、專業服務 {PS_BASE*100:.2f}%（{PS_LOW*100:.2f}%–{PS_HIGH*100:.2f}%），皆 Analogy（僅 2 個樣本）；模型 Q4 營收 "&TEXT(Recon!B{RCR["q4rev"]},"#,##0")&"，公司 Q4 指引 "&TEXT(Recon!C{RCR["q4rev"]},"#,##0")&"–"&TEXT(Recon!D{RCR["q4rev"]},"#,##0")&"（百萬美元）；FY2027 營收 "&TEXT(PL!F{STR["營收"]},"#,##0")&" 對指引 "&TEXT({I("guid_fy_lo")},"#,##0")&"–"&TEXT({I("guid_fy_hi")},"#,##0")&"；差距全在訂閱與支援的季增，見 Recon。FY2027 GAAP 營業利益率 "&TEXT(PL!F{STR["營業利益率"]},"0.0%")&" 採公司指引 "&TEXT({I("guid_om")},"0.0%")&"。"')
else:
    Rm["A17"] = "Q4 假設：見 Recon（本檔為非全開分組建置）。"
Rm["A18"] = "未做事項與缺口：事前驗證（專案負責人 指示本版跳過）；三層基準協調（Coord、C0、兩讀數）不適用：非 Siliconomics 覆蓋；Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照不適用：Salesforce 不自建算力；Q3 交割併購的營收貢獻與 Q4 增量以 0（區間 0–100M）假設，10-Q 附註 6 未列各案營收；Braze（現金收購，企業價值約 5.7B）未交割，不計入淨債務；Agentforce ARR、AI bookings、token 量新聞稿未揭露，agent27 不動；非 GAAP 預測、新二分類 FY2026 回溯值：未找到。"
Rm["A11"] = (f'="同業法的口徑：基準是市值口徑，同業市值 ÷ 營收乘回本公司營收後直接除以流通股數，不扣淨負債，加權目標價 "&TEXT(Val!C{VR["alt_base"]},"0.00")&" 美元（"&TEXT(Val!D{VR["alt_base"]},"0.0%")&"，"&Val!E{VR["alt_base"]}&"）；若把倍數當成企業價值倍數再扣淨負債 "&TEXT(-{VB("netcash")}/1000,"0.0")&" 十億美元，加權目標價 "&TEXT(Val!C{VR["alt_ev"]},"0.00")&" 美元（"&TEXT(Val!D{VR["alt_ev"]},"0.0%")&"，"&Val!E{VR["alt_ev"]}&"）。舉債回購後本公司淨負債高於同業，市值口徑偏寬，兩種結果都列。"')
Rm["A19"] = (f'="DCF（股票薪酬加回）每股價值（情境 B，評價日）"&TEXT({VB("sb_vps0","D")},"0.00")&" 美元、目標價（情境加權）"&TEXT({VB("sb_tp")},"0.00")&" 美元（相對現價 "&TEXT({VB("sb_up")},"0.0%")&"），不加回的 DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元；僅作對照，不進加權目標價。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率日期 "&TEXT({I("rf_date")},"yyyy-mm-dd")&IF(NETWORKDAYS({I("rf_date")},{I("px_date")})-1>2,"（逾期）","")&"；P／FCF 對照列同業倍數日期 "&TEXT(MIN(Val!F{VR["pe1"]}:F{VR["pe6"]}),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Val!F{VR["pe1"]}:F{VR["pe6"]}),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!I{VR["pe1"]}:I{VR["pe6"]},"逾期")&" 家；同業 P／S 價格日 "&TEXT({I("ps_peer_date")},"yyyy-mm-dd")&"（逾期 {PP["n_stale"]} 家：{PP_STALE}）；財報實績為 Q3 FY27（截至 2026-10-31，2026-12-02 公布），現價為財報公布後收盤；股數取 Q3 FY27 10-Q 封面 796M（2026-11-27，已含 ASR 最終再交付）。"')
Rm["A22"] = (f'="主要失效條件（可觀察）：Q4 FY27 實績（約 2027-02 公布）的 cRPO 年增（固定匯率）低於 Q3 新聞稿指引約 "&TEXT({I("crpo_g")},"0%")&"（上期條件：Q3 實績 cRPO 年增 14%、固定匯率 15%，高於 Q2 指引 14%，未觸發）；Agentforce ARR（Q2 FY27 逾 1.5 十億美元）新聞稿已不再揭露，改觀察 Agentic Work Units（新口徑 Q3 7.2 十億次，與舊口徑不可比）與 cRPO；席位年增轉為負；每任務推論成本占單價超過本頁基準 "&TEXT(Seg!G{SR["B"]["inf"]}/Seg!G{SR["B"]["agent"]},"0%")&"。"')
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("席位壓縮", "是", "rho 三情境", "席位年增、cRPO"), ("推論成本侵蝕毛利", "是", "Tokenomics 市場價與 token 數", "毛利率、每任務成本"), ("定價模式轉變（AELA、Flex Credits）", "部分", "以每任務單價與其年變動代理", "高階版採用率、Flex Credits 續購占比"),
         ("Informatica 與 Contentful、Fin 整合；Braze 未交割", "部分", "Informatica 已含於前三季實績；Q3 交割交易的 Q4 增量為 0–100M 假設（Assumed）；Braze 簽約未見交割，不計入", "Data 360 等 年增（固定匯率）、10-Q 企業合併附註"), ("槓桿與回購", "部分", "ASR 已結算（再交付 30M 股）；非流動債務 39.3B 的利息以 oth_run 假設", "非流動債務、利息費用、股數")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "gs、pu、rho_A／B／C、gt0_A／B／C、dp_A／B／C、agent27、p0、tok_task、ptok、px_dec、gd0、gd_term、ps_g", "席位型營收、代理營收、Data 360 等、推論成本、AI 淨效果", "席位 × 每席位年費＋任務數 × 單價 → Apps；任務數 × token × 市場價 → 推論成本"),
      ("PL", "om27、am27–am32、cogs_dr、opx_dr、da_pct、capex_pct、wc_k、tax、oth27、oth_run", "毛利、營業利益、FCFF、淨利、EPS", "營收 − 成本 − 費用 → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、策略投資比例", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業倍數 × NTM 現金流 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.6（2026-12-24）：利益率改採全年指引、收購攤銷照表遞減、同業法股數與成長期間、評價日現金與股利修正。v0.5（2026-12-22）：Gemini 稽核 A01-CRM-01～04，改用 Q3 FY27 10-Q 的股數、租賃、債務本金與股利。v0.4（2026-12-03）工作單 G15：滾入 Q3 FY27 財報實績（前三季實績加 Q4 季節性假設、費用率基準前三季、資產負債表 2026-10-31、ASR 最終結算股數、併購假設改為 Q4 增量），市場輸入維持 2026-12-02 財報公布前資料檔，拆解見資料夾 README.md；v0.1（2026-11-16）首版；未做事前驗證；v0.2.3（2026-11-17）依工作單 G8 只改文字；v0.3（2026-12-03）工作單 G14：市場輸入改讀資料檔並換到 " + PXC["date"] + "（現價、rf、同業 P／S）、相對倍數 rel_mult 由方法 v1 改 v2（0.725→" + "%.3f" % RM["geo_base"] + "）、終值折現年數量測後不改（本來就是最後一個預測年度年底）；Q3 FY27 實績當時未滾入（讀不到原文），本版（v0.4）補做。"

# ---------------------------------------------------------------- 樣式與輸出
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
for name, rng in (("PL_hdr", "PL!$C$5:$K$5"),):
    wb.defined_names[name] = DefinedName(name, attr_text=rng)
# 公式內字串常值不得超過 255 字元（G11-8）：超過 200 字元者切成以 & 串接的片段
import re
_LIT = re.compile(r'"((?:[^"]|"")*)"')
def _split_lit(m):
    t = m.group(1)
    if len(t) <= 200: return m.group(0)
    parts = []
    while t:
        cut = min(len(t), 180)
        while cut < len(t) and t[cut - 1] == '"' : cut += 1   # 不切在跳脫的雙引號中間
        parts.append(t[:cut]); t = t[cut:]
    return "&".join('"' + x + '"' for x in parts)
for ws_ in wb.worksheets:
    for row_ in ws_.iter_rows():
        for c_ in row_:
            if isinstance(c_.value, str) and c_.value.startswith("=") and len(c_.value) > 200:
                c_.value = _LIT.sub(_split_lit, c_.value)
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
