#!/usr/bin/env python3
"""Snowflake 個股模型 v0.6（原型 U：按用量計價；命題＋營收分部 → 非 GAAP 損益表 → FCFF DCF＋Comparable）。
用法：python3 build_snowflake.py <raw.xlsx> [--sens data/sens_v01.json] [--rowmap rowmap.json]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。
"""
import datetime, hashlib, json, os, shutil, sys
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), 'tools'))
import fcff_dcf as FD
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1]
SENS = sys.argv[sys.argv.index("--sens") + 1] if "--sens" in sys.argv else None
ROWMAP = sys.argv[sys.argv.index("--rowmap") + 1] if "--rowmap" in sys.argv else None
VER, VDATE = "0.6", "20261229"
# ---- 建置步驟（拆解表用；成品一律 "new"）：market＝現價、rf、同業 P/S 讀 2026-12-02 檔；pl＝Q3 FY27 實績滾入（營收錨點、LTM 迴歸、指引股數）；gm＝U_gm0 依最近四季重新校準；bs＝2026-10-31 資產負債表（現金、可轉債、股數）；ptx＝雇主薪資稅現金費用（股票薪酬口徑統一）
STEP = os.environ.get("SNOW_STEP", "new")
_STEPS = {"old": (0, 0, 0, 0, 0), "m": (0, 0, 0, 0, 1), "x": (1, 0, 0, 0, 1), "xq": (1, 1, 0, 0, 1), "xr": (1, 1, 1, 0, 1), "new": (1, 1, 1, 1, 1)}
F_MKT, F_PL, F_GM, F_BS, F_PTX = _STEPS[STEP]
import importlib.util
_px_p = os.path.join(HERE, "..", "data", "tools", "px.py")
_px_s = importlib.util.spec_from_file_location("swai_px", _px_p); PX = importlib.util.module_from_spec(_px_s); _px_s.loader.exec_module(PX)
PXC = PX.close("SNOW"); PXRF = PX.rf("US")
PS_DATE = PX.DATE if F_MKT else "20261113"            # 現行＝最新一份資料檔（每週換價時自動跟到）
_pp = f"peer_ps_{PX.DATE}_snowflake.json" if F_MKT else "peer_ps_20261113.json"
PPJ = json.load(open(os.path.join(HERE, "../data/relmult_hist/out", _pp), encoding="utf-8"))
PPS = PPJ["companies"]["snowflake"]; PPG = PPS["groups"]["all"]
RMJ = json.load(open(os.path.join(HERE, "../data/relmult_hist/out/snowflake.json"), encoding="utf-8"))
RMG = RMJ["groups"]["all"]
TK = json.load(open(os.path.join(HERE, "data/tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if "http" in src: src = src.replace("未找到", "未取得")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


U = "https://www.sec.gov/Archives/edgar/data/1640147/"
Q2PR = "Q2 FY27 財報新聞稿（8-K 附件 99.1，2026-09-02）" + U + "000164014726000033/fy2027q2earnings.htm"
Q3PR = "Q3 FY27 財報新聞稿（8-K 附件 99.1，2026-12-02）" + U + "000164014726000046/fy2027q3earnings.htm"
Q3Q = "10-Q Q3 FY27（截至 2026-10-31，封面 2026-11-20；SEC EDGAR companyfacts，CIK 1640147）"
CVPR = "可轉債定價新聞稿（8-K 附件 99.2，2026-09-28）" + U + "000164014726000043/exhibit992-pricingpressrel.htm"
Q2Q = "10-Q Q2 FY27（截至 2026-07-31）" + U + "000164014726000037/snow-20260731.htm"
SA = "StockAnalysis SNOW statistics／forecast 頁（2026-11-13 收盤；第二來源，非交易所）https://stockanalysis.com/stocks/snow/statistics/"
PXSRC = "software_ai/data/px/closes_" + PX.DATE + ".csv（SNOW；" + PXC["source"] + "）"
if F_MKT:
    PX_DATE = datetime.date.fromisoformat(PXC["date"]); PX_VAL = PXC["close"]
    PX_SRC = "讀 " + PXSRC + "；收盤價 " + format(PXC["close"], ".2f") + "（2026-12-02；Q3 FY27 財報於該日美股收盤後公布，故此價尚未反映 Q3 實績）" if PX_DATE.isoformat() <= "2026-12-02" else "讀 " + PXSRC + "；收盤價 " + format(PXC["close"], ".2f") + "（Q3 FY27 財報 2026-12-02 盤後公布，此價已反映）"
else:
    PX_DATE = datetime.date(2026, 11, 13); PX_VAL = 291.00
    PX_SRC = SA + "；收盤 291.00，盤後 290.00"
PX_DAYS_TO_FY27 = (datetime.date(2027, 1, 31) - PX_DATE).days
TKS = "Tokenomics v22.6（data/tokenomics_snapshot_v22.6.json）"

# ---- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PX_DATE, None, D0, PX_SRC if F_MKT else SA)
add("px", "現價（" + PX_DATE.isoformat() + " 收盤）", "US$/股", None, PX_VAL, None, D0, PX_SRC)
if F_BS:
    add("sh_out", "流通股數（10-Q 封面，2026-11-20）", "M股", None, 356.2, None, D0, Q3Q + " 封面 356.2 百萬股；v0.3 用 Q3 FY27 基本加權平均 353.467（當時 10-Q 尚未取得），v0.4 改為封面數")
else:
    add("sh_out", "流通股數（10-Q 封面，2026-08-21）", "M股", None, 352.8, None, D0, Q2Q + " 封面：352.8 百萬股（2026-08-21）；法定申報為主來源，StockAnalysis 352.46M 為第二來源")
# v0.5：同業法的市值是「股價 × 基本流通股數」，每股須除以目標時點的基本流通股數；稀釋股數只用在 DCF
add("sh_net", "目標時點基本流通股數相對現在的淨增率（12 個月；同業法分母）", "比例", 0.0, 0.0407, None, DE, "Q3 FY27 基本加權平均股數 353.467 百萬股 ÷ Q3 FY26 339.648 百萬股 − 1＝4.07%（公司 Q3 FY27 新聞稿 https://www.sec.gov/Archives/edgar/data/1640147/000164014726000046/fy2027q3earnings.htm 損益表，已含買回與員工認股的淨效果）；假設未來 12 個月步調相同；敏感度低＝0（不計淨增）")
add("tax", "稅率（非 GAAP 稅與 NOPAT 稅）", "比例", 0.2, 0.25, 0.28, DE, "FY2024–FY2026 非 GAAP 淨利相對（非 GAAP 營業利益＋利息與其他收支）的隱含稅率約 26.0%、25.5%、24.0%（Derived；公司未揭露非 GAAP 稅前與稅額）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.008, 0.012, 0.02, AS, "可轉債票息 0；10-Q 揭露的有效利率 0.26%–0.50% 只是發行成本攤銷（2027 票據 0.50%、2029 票據 0.27%、2029-B 票據 0.43%、2031 票據 0.26%），不是無轉換權的借款成本，故仍以利差假設")
add("rsu", "在外 RSU／PSU（2026-10-31；沒收率未揭露，全額計入）", "M股", 21.738, 23.173, 23.173, D0, Q3Q + " 股權獎酬附註：未歸屬 RSU（含領導層 PRSU）22,470 千股；低案扣掉 1,435 千股負債分類 PRSU（2026-10-31，10-Q 附註 12）；另含併購計畫外未歸屬限制型股票 703 千股；沒收率未揭露；v0.3 為 2026-07-31 的 24.964")
add("opt_n", "在外選擇權（2026-10-31）", "M股", None, 7.684, None, D0, Q3Q + " 股權獎酬附註：7,684 千股；v0.3 為 2026-07-31 的 9.277")
add("opt_k", "選擇權加權平均履約價", "US$/股", None, 35.54, None, D0, Q3Q + " 股權獎酬附註：US$35.54（庫藏股法，價格用現價）")
CVT = ("Old", "N29", "N31")
CVX = "3"   # DCF 規格第 3a 節：現價 ÷ 轉換價達此倍數才視為轉股
# ---- 可轉換優先票據（三組：A＝舊票據 2027／2029，轉換價 157.50；B＝2029-B 新票據；C＝2031 新票據；現價高於轉換價者依 if-converted 視為股權、債務 0，否則以本金計債務、不加股數）
if F_BS:
    add("cvOld_prin", "可轉債舊票據組（2027 年票據餘額 888.2＋2029 年票據 1,150；轉換價 157.50）本金", "US$M", None, 2038.161, None, D0, Q3PR + " 現金流量表與正文：2026-09 以 548.4 現金購回 2027 年票據本金 261.8（定價新聞稿 8-K 附件 99.2 同）；原各 1,150（" + Q2Q + " Note 10）→ 2027 年票據 1,150−261.8＝888.2、2029 年票據 1,150 不變；與 10-Q Q3 FY27 可轉債附註的 2,038.161 相符")
    add("cvOld_px", "可轉債舊票據組轉換價", "US$/股", None, 157.50, None, D0, Q2Q + " Note 10：2027 與 2029 年票據轉換價皆為 US$157.50")
    add("cvOld_sh", "可轉債舊票據組轉換股數（本金 ÷ 1,000 × 6.3492）", "M股", None, round(2038.161 * 14.603 / 2300, 3), None, DE, "Q2 10-Q 每股盈餘附註 14,603 千股對應本金 2,300（每 1,000 美元 6.3492 股）；按本金餘額 2,038.161 比例推得（Derived）")
    add("cvOld_cap", "可轉債舊票據組 capped call 上限價", "US$/股", None, 225.00, None, D0, Q2Q + " MD&A：capped call 上限價 US$225.00；2027 年票據購回 261.8 對應的 capped call 是否提前結清、結清所得均未見於 8-K（Assumed：按餘額本金比例沿用）；v0.4 起現價未達轉換價 3 倍，舊票據以本金計債務，capped call 不進評價")
    add("cvN29_prin", "可轉債 2029-B 組（2029-B 年票據；0%）本金", "US$M", None, 2300, None, D0, Q3PR + "：2026-10 完成 23 億美元 2029 年票據（0.00%，2029-10-15 到期；原發行 20 億加 3 億增額選擇權）")
    add("cvN29_px", "可轉債 2029-B 組轉換價（約）", "US$/股", None, 500.38, None, D0, CVPR + "：轉換率 1.9985 股／千美元，轉換價約 US$500.38（溢價約 52.5%）；增額票據同條件為 Assumed")
    add("cvN29_sh", "可轉債 2029-B 組轉換股數", "M股", None, round(2300 * 1.9985 / 1000, 3), None, DE, "本金 2,300 × 1.9985 ÷ 1,000")
    add("cvN29_cap", "可轉債 2029-B 組 capped call 上限價", "US$/股", None, 820.30, None, D0, CVPR + "：上限價 US$820.30（溢價 150%）；capped call 總成本 439.6（Q3 FY27 現金流量表）")
    add("cvN31_prin", "可轉債 2031 組（2031 年票據；0%）本金", "US$M", None, 2000, None, D0, Q3PR + "：2026-10 完成 20 億美元 2031 年票據（0.00%，2031-10-15 到期；原發行 17.5 億加 2.5 億增額選擇權）")
    add("cvN31_px", "可轉債 2031 組轉換價（約）", "US$/股", None, 483.98, None, D0, CVPR + "：轉換率 2.0662 股／千美元，轉換價約 US$483.98（溢價約 47.5%）；增額票據同條件為 Assumed")
    add("cvN31_sh", "可轉債 2031 組轉換股數", "M股", None, round(2000 * 2.0662 / 1000, 3), None, DE, "本金 2,000 × 2.0662 ÷ 1,000")
    add("cvN31_cap", "可轉債 2031 組 capped call 上限價", "US$/股", None, 820.30, None, D0, CVPR + "：上限價 US$820.30（溢價 150%）")
else:
    add("cvOld_prin", "可轉換優先票據本金（2027 與 2029 年票據各 1,150）", "US$M", None, 2300, None, D0, Q2Q + " Note 10：各 1.15B 本金")
    add("cvOld_px", "可轉債轉換價", "US$/股", None, 157.50, None, D0, Q2Q + " Note 10：2027 與 2029 年票據轉換價皆為 US$157.50")
    add("cvOld_sh", "可轉債轉換股數（兩檔合計）", "M股", None, 14.603, None, D0, Q2Q + " 每股盈餘附註：轉換選擇權基礎股數 14,603 千股")
    add("cvOld_cap", "Capped call 上限價", "US$/股", None, 225.00, None, D0, Q2Q + " MD&A：capped call 上限價 US$225.00（履約價 157.50）；現價高於轉換價時以 if-converted 計入股數、債務為 0，並扣 capped call 在 157.50–225 區間的回收股數")
    for _t in ("N29", "N31"):
        add(f"cv{_t}_prin", f"可轉債 {_t} 組本金（2026-07-31 無此組）", "US$M", None, 0, None, D0, Q2Q)
        add(f"cv{_t}_px", f"可轉債 {_t} 組轉換價（無此組）", "US$/股", None, 500.0, None, D0, Q2Q)
        add(f"cv{_t}_sh", f"可轉債 {_t} 組轉換股數（無此組）", "M股", None, 0, None, D0, Q2Q)
        add(f"cv{_t}_cap", f"可轉債 {_t} 組 capped call 上限價（無此組）", "US$/股", None, 820.30, None, D0, Q2Q)
_NP = len(PPG["peers"])
add("peer_ps", "同業中位 P/S（主腿；現價日市值÷TTM 營收；Val 頁表）", "倍", None, "=Val!$B$@@PSMED@@", None, DE, "讀 software_ai/data/relmult_hist/out/" + _pp + "（價格日 " + PPJ["as_of"] + "；Derived）：" + str(_NP) + " 家同業" + ("（CRWD 缺值已排除）" if PPG.get("missing") else "全部有值") + "；逾期者：" + ("、".join(PPG["stale"]) if PPG["stale"] else "無") + "；Sens 對照案＝資料庫最近一季（" + PPG["db_last_quarter"]["q"] + "）中位 " + str(PPG["db_last_quarter"]["median"]))
add("rel_mult", "相對倍數 rel_mult（本公司 P/S 相對同業中位數；PS 讀數與未來 12 個月 PSG 讀數的幾何平均，夾在近 20 季範圍）", "倍", "=Val!$B$@@RELLO@@", "=Val!$B$@@RELM@@", "=Val!$B$@@RELHI@@", DE, "讀 software_ai/data/relmult_hist/out/snowflake.json（" + RMJ["generated"] + " 產生，" + RMJ["method_version"][:2] + "）的 PS 讀數與 PSG 歷史中位；成長比改用未來 12 個月（g_ntm ÷ pg_med）；低／高＝sens.low／sens.high（近 20 個財季 PS 與 PSG 相對值的區間）；主腿為同業現價 P/S（TTM 營收），與庫內相對值同口徑")
# 2026-12-24 第二輪：成長比兩邊改用未來 12 個月（規格第 5 節第 4 條）
add("pg_ddog", "同業未來 12 個月營收年增：Datadog 2027E（曆年）", "比例", None, 0.23, None, DE, "賣方共識：https://tikr.com/blog/datadog-sinks-13-as-flat-q4-revenue-outlook-overshadows-earnings-beat（2026-11-09，Q3 財報後；二手整理）；Yahoo 2026-10-24 為 22.64%；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_mdb", "同業未來 12 個月營收年增：MongoDB FY2028E（2028-01 止）", "比例", None, 0.1985, None, DE, "賣方共識：https://finance.yahoo.com/quote/MDB/analysis（頁面 2026-12-01 收盤）：3.63B 對 3.03B，36 位；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_net", "同業未來 12 個月營收年增：Cloudflare 2027E（曆年）", "比例", None, 0.2871, None, DE, "賣方共識：https://finance.yahoo.com/quote/NET/analysis（頁面 2026-10-20，財報前）；高於中位很多，更新不影響中位；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_crwd", "同業未來 12 個月營收年增：CrowdStrike FY2028E（2028-01 止）", "比例", None, 0.2282, None, DE, "賣方共識：https://finance.yahoo.com/quote/CRWD/analysis（頁面 2026-11-01，財報前）：7.38B 對 6.01B，50 位；目前就是中位；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "比例", None, 0.1869, None, DE, "賣方共識：https://ca.finance.yahoo.com/quote/NOW/analysis（頁面 2026-12-06）：19.26B 對 16.23B，46 位（與 Workday、SAP 模型同值）；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_pltr", "同業未來 12 個月營收年增：Palantir 2027E（曆年）", "比例", None, 0.5037, None, DE, "賣方共識：https://finance.yahoo.com/quote/PLTR/analysis（頁面 2026-10-24，財報前）；高於中位很多，更新不影響中位；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_estc", "同業未來 12 個月營收年增：Elastic FY2028E（2028-04 止）", "比例", None, 0.1463, None, DE, "賣方共識：https://finance.yahoo.com/quote/ESTC/analysis（頁面 2026-12-24）：28 位；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_zs", "同業未來 12 個月營收年增：Zscaler FY2027E 與 FY2028E 平均（7 月底年度；併購標的，只供「放回」對照）", "比例", None, 0.1709, None, DE, "賣方共識：https://finance.yahoo.com/quote/ZS/analysis（頁面 2026-12-01）：17.67% 與 16.50%；賣方預估整理值，賣方有評等與投行業務關係")
add("pg_med", "同業中位：未來 12 個月營收年增（七家）", "比例", None, "=MEDIAN(pg_ddog,pg_mdb,pg_net,pg_crwd,pg_now,pg_pltr,pg_estc)", None, DE, "上列七家中位（不含 Zscaler）；成長比的分母")
add("g_ntm", "Snowflake 未來 12 個月營收年增（本模型情境 B）", "比例", None, "=((DATE(2027,1,31)-px_date)*PL!F7+(365-DATE(2027,1,31)+px_date)*PL!G7)/365", None, DE, "PL 頁標準損益表（情境 B）營收年增 × 現價日後 12 個月落在兩個年度的日數；與 DCF 用同一條營收路徑。未找到財報後的 Snowflake 賣方共識，FY2028 核心用量年增是 Assumed，所以這一邊的把握較低")
add("opx_a", "非 GAAP 營業費用：固定部分（US$M；營業費用＝固定＋變動×營收）", "US$M", 500, "=Q!$B$@@OPXA@@", 1000, DE, "Q 頁迴歸（FY2022–FY2027 實績）：最近三點（FY2025、FY2026、LTM 至 " + ("Q3" if F_PL else "Q2") + " FY27）的截距，原則 G3 第 1 條；「全期持平」（固定 0、變動＝最近四季營業費用率）為 Sens 下緣案例")
add("opx_v", "非 GAAP 營業費用：變動部分（每增加 1 美元營收增加的營業費用）", "比例", 0.40, "=Q!$B$@@OPXV@@", "=Q!$B$@@OPXV6@@", DE, "Q 頁迴歸：最近三點斜率；低案 0.40 較強規模經濟（假設）；高案＝六點全樣本斜率（Q 頁 opxv6；較弱的規模經濟）")
add("sbc_a", "股票薪酬：固定部分（US$M；股票薪酬＝固定＋變動×營收）", "US$M", 800, "=Q!$B$@@SBCA@@", 1500, DE, "Q 頁：最近兩點（FY2026 與最近四季）推得，使最近四季等於實績 1,669；v0.5 由三點迴歸截距改來，理由見 sbc_v；「全期持平」（占營收比固定為最近四季）為 Sens 下緣案例")
add("ext_on", "是否設延伸期 FY2033–FY2037（1＝設；0＝撤回，終值接 FY2032 年底，即 v0.2.3 口徑）", "0／1", 0, 1, None, AS, "G13b（專案負責人 2026-12-02 決定，G13 第 4 條）：明確期到 FY2032 時情境 B 營收年增仍約 13%，終值直接接在高成長期之後，不符個股 DCF 標準規格的延伸期理由；故加 5 年延伸期：營收年增由 FY2032 線性收斂到永續成長率 g_tv，non-GAAP 營業利益率鎖在 FY2032 水準（Assumed），折舊、營運資金沿用 FY2032 比率規則，資本支出見 ext_cx；終值改接 FY2037 年底。只影響 FY2033 起的現金流與終值；明確期（FY2027–FY2032）所有列不變；改 0 即回到 v0.2.3 讀數")
add("sbc_term", "延伸期終點（FY2037）與終值期股票薪酬（現金流量表口徑，不含雇主薪資稅）占營收", "比例", 0.08, 0.115, 0.15, AN, "G13（專案負責人 2026-12-02）：區間 8%–15% 由專案負責人指定。類比依據只有 2 家（本 repo 模型 Hist 頁，現金流量表口徑、不含雇主薪資稅，與本項同口徑）：Adobe FY2023–FY2025 為 8.9%、8.5%、8.2%，近四季 8.0%；HubSpot FY2023–FY2025 為 19.9%、19.2%、16.9%，近四季 14.0%（三年降約 6 個百分點，支持「占比隨成熟下降」，但 FY2025 仍高於區間上緣 15%）。基準取區間中點 11.5%（區間類比，不是點估計；低／高＝8%／15% 見 Sens）。本公司自身（本檔 Q 頁，現金流量表口徑）：FY2022–FY2026 占營收 49.6%、41.7%、41.6%、40.8%、34.2%，近四季（Q4 FY26–Q3 FY27）28.0%，逐年下降；明確期模型已依固定＋變動迴歸把它外推到 FY2032 約 16%（情境 B），延伸期再降到本項是在同業類比上的進一步外推，沒有公司自身證據支持 FY2032 以後的路徑。FY2033–FY2037 由 FY2032 占比線性收斂到本值，終值期沿用。理由：營收年增降到永續成長率的成熟公司仍發放占營收一成五以上的股票薪酬、GAAP 營業利益近零，不是自洽的終值狀態。口徑（G14 第 2 節第 6 點，2026-12-03）：本項、Q 頁歷史列、迴歸輸入 sbc_a／sbc_v 與明確期預測列同為現金流量表口徑（不含雇主薪資稅）；v0.2.4 的說明文字曾寫本項含雇主薪資稅，數值未因此調整，區間 8%／11.5%／15% 不變。雇主薪資稅是現金支出，另列 ptx 從 EBIT 扣除（In 頁 ptx_on、ptx；Q 頁「股票薪酬口徑量測」）。另一項假設（Assumed）：占比降下來的部分全數變成 GAAP 營業利益，即 non-GAAP 營業利益率鎖在 FY2032 水準、沒有改發現金薪酬；改發現金的比例見 sbc_cash（Sens 有 50% 案）")
add("sbc_conv", "延伸期股票薪酬占營收是否向 sbc_term 收斂（1＝收斂；0＝撤回，維持 FY2032 占比）", "0／1", 0, 1, None, AS, "G13（專案負責人 2026-12-02）：預設收斂、可撤回；只在 ext_on＝1 時有作用。只影響 FY2033 起的 EBIT 與終值；明確期不變")
add("sbc_cash", "延伸期股票薪酬占比下降部分改發現金薪酬的比例（0＝全數變成 GAAP 營業利益；1＝全數改發現金，利益率不變）", "比例", 0, 0, 0.5, AS, "G13 獨立核對補充（2026-12-02）：基準 0 沒有證據；高值 0.5 只作敏感度。可證偽指標：non-GAAP 營業利益率是否隨股票薪酬占比下降而下降")
add("ptx_on", "是否把雇主薪資稅（員工股票交易）當現金費用從 EBIT 扣除（1＝扣；0＝不扣，即 v0.2.4 以前口徑）", "0／1", 0, 1 if F_PTX else 0, None, AS, "G14 第 2 節第 6 點（專案負責人 2026-12-03 決定的股票薪酬口徑統一）：股票薪酬占營收一律用現金流量表口徑（不含雇主薪資稅）；雇主薪資稅是現金支出，留在現金費用。公司非 GAAP 營業利益排除「股票薪酬相關費用（含雇主薪資稅）」，故 v0.2.4 以前 EBIT＝非 GAAP 營業利益−現金流量表口徑 SBC 沒有扣到這筆現金稅（Q 頁量測：占營收 1.2%–2.4%，視讀法）；本版以 ptx 單列扣除。改 0 回到前一版口徑（Sens 並列）")
add("ptx", "雇主薪資稅（員工股票交易相關；現金費用，非 GAAP 營業利益已排除）占營收", "比例", 0.010, 0.014, 0.024, AS, "Q 頁「股票薪酬口徑量測」四個讀數：(a) Q3 FY27 新聞稿揭露約 23.7（占當季營收 1.4%；公司約數，Interested-party）；(b) 現金支付的薪資稅淨額占營收 FY2024–FY2026 為 1.1%、1.6%、1.5%，FY2027 前九個月 1.2%；(c) 非 GAAP 調節表「股票薪酬相關費用」減現金流量表 SBC，FY2025、FY2026 為 2.3%、2.4%（上界讀數，含薪資稅以外的差異；Q3 FY26 與 Q3 FY27 此差各超出揭露的薪資稅約 0.5 個百分點）。三組讀數方向一致、數值不同：基準取 (a)(b) 的 1.4%，低案 1.0%，高案 (c) 的 2.4%；證據等級 Assumed（沒有逐年揭露；占營收比固定是簡化，薪資稅實際隨 RSU 歸屬價值而非營收變動）。延伸期沿用同一占營收比（EBIT 率鎖在 FY2032 水準）", "公司定義之非 GAAP 數字")
add("ext_cx", "延伸期資本支出占營收是否由 FY2032 比率走向維持再投資的目標比率 c37（1＝照規則；0＝維持 FY2032 比率）", "0／1", 0, 1, None, AS, "G13b 定稿規則（2026-12-02）：延伸期第 k 年資本支出占營收＝c32＋ext_cx×(c37−c32)×k÷5，可升可降；c32＝FY2032 資本支出占營收（原規則下的明細列，含 fc_cx_d）；c37＝d32＋w37＋(g÷RONIC)×MAX(0,NOPAT37)÷營收37（d32＝FY2032 折舊攤銷占營收，不含收購無形資產攤銷；w37＝FY2037 營運資金淨流入÷營收37）。結果 FY2037 FCFF＝NOPAT×(1−g÷RONIC)（NOPAT 為正時），與終值公式隱含的再投資率一致，FY2037 到終值年沒有斷點。理由不是「重複扣再投資」（延伸期資本支出支應的是 FY2033–FY2037 的成長），而是前後自洽。本公司 c37 高於 c32，資本支出占營收在延伸期上升；ext_cx＝0 維持 FY2032 比率（Sens 並列）")
add("sbc_reg", "延伸期股票薪酬沿公司自身迴歸延伸、不向 sbc_term 收斂（1＝延伸期股票薪酬＝FY2032 金額＋該情境 sbc_v×營收增量；0＝向 sbc_term 收斂，基準）", "0／1", None, 0, 1, AS, "G13b 核對後補充（2026-12-02）：並列「只用公司自身證據」的讀數；本公司 FY2022–FY2026 占營收逐年下降，迴歸延伸到 FY2037 時情境 A／B／C 的占比約為 9.2%／14.2%／21.6%（隨營收規模，非收斂）；只在 ext_on＝1 時有作用，＝1 時 sbc_conv、sbc_term 不作用")
add("sbc_sp", "延伸期收斂目標分情境（1＝情境 A／B／C A 收斂到 sbc_term_A、B 收斂到 sbc_term、C 收斂到 sbc_term_C；0＝三情境共用 sbc_term，基準）", "0／1", None, 0, 1, AS, "G13b 核對後補充（2026-12-02）：共用目標會壓縮情境差異（三情境 FY2032 占比 12.6%／16.3%／20.9% 都收斂到同一 11.5%）；分情境讀數作為 Sens 並列；情境 A 取低（8%）、情境 C 取高（15%）符合「股票薪酬較重者收斂較慢」的方向，但沒有各情境自身的證據")
add("sbc_term_A", "情境 A 的延伸期終點股票薪酬占營收（只在 sbc_sp＝1 使用）", "比例", None, 0.08, None, AS, "G13b 核對後補充：取 sbc_term 區間下緣；情境 A 股票薪酬占比本來較低，方向合理，但沒有情境自身的證據")
add("sbc_term_C", "情境 C 的延伸期終點股票薪酬占營收（只在 sbc_sp＝1 使用）", "比例", None, 0.15, None, AS, "G13b 核對後補充：取 sbc_term 區間上緣；情境 C 股票薪酬占比較高、收斂較慢；沒有情境自身的證據")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
# ---- FY2027 錨點（H1 實績＋下半年假設）
add("q1p", "產品營收 Q1 FY27（實績）", "US$M", None, 1334.329, None, D0, "Q1 FY27 財報新聞稿 " + U + "000164014726000027/fy2027q1earnings.htm")
add("q2p", "產品營收 Q2 FY27（實績）", "US$M", None, 1491.861, None, D0, Q2PR)
add("q1s", "專業服務及其他營收 Q1 FY27（實績）", "US$M", None, 56.622, None, D0, "Q1 FY27 財報新聞稿")
add("q2s", "專業服務及其他營收 Q2 FY27（實績）", "US$M", None, 54.932, None, D0, Q2PR)
if F_PL:
    add("q3p", "產品營收 Q3 FY27（實績）", "US$M", None, 1681.723, None, D0, Q3PR + " 損益表／Note：產品營收 1,681,723 千美元（年增 45%）；前一版 Q3 為假設（基準季增 7%，1,596.2）")
    add("q3s", "專業服務及其他營收 Q3 FY27（實績）", "US$M", None, 53.652, None, D0, Q3PR + "：專業服務及其他 53,652 千美元（合併營收 1,735,375）")
    add("q4g", "產品營收 Q4 FY27 季增率（自 Q3 實績起算）", "比例", 0.03, 0.055, 0.08, AS, "基準 5.5% 與前一版相同、未向指引收斂：Q3 FY27 實績季增 12.7%、Q2 11.8%、Q4 FY26 5.9%（Derived）；公司 Q4 指引 1,719–1,724（季增 2.2–2.5%，Interested-party）只在 Recon 對照；公司 Q3 指引 1,588–1,593 對實績 1,681.7 的差距（+5.6%）說明指引偏保守")
else:
    add("q3g", "產品營收 Q3 FY27 季增率", "比例", 0.04, 0.07, 0.10, AS, "公司 Q3 指引 1,588–1,593（季增約 6.5–6.8%，Interested-party）只作 Recon 對照，不進基準；基準 7% 為假設，未找到 Q3 實績（尚未公布）")
    add("q4g", "產品營收 Q4 FY27 季增率", "比例", 0.03, 0.055, 0.08, AS, "Q4 FY26 季增 5.9%、Q2 FY27 季增 11.8%（Derived）；基準 5.5% 為假設")
add("ps_h2r", "專業服務及其他：下半年營收÷上半年營收" + ("（Q4＝上半年×本值−Q3 實績）" if F_PL else ""), "倍", 0.95, 1.0, 1.05, AS, "FY2026 下半年 111.9 對上半年 99.7（Derived）；Q2 FY27 54.9 年減；基準持平為假設" + ("；Q3 FY27 實績 53.7，下半年合計仍由上半年起算" if F_PL else ""))
# ---- 命題模組（原型 U；名稱與 software_ai/unit_economics 一致）
add("g_px", "模型 API 市場單價年變化（同一層級、同一 token 類型）｜待 AI供應鏈 登錄", "比例/年", -0.5, -0.25, 0.0, AS, "Tokenomics 無未來價格路徑，待 AI供應鏈 登錄；與 software_ai/unit_economics 同值（-50%／-25%／0%）")
add("g_px_rs", "AI 功能轉售的價格路徑（售價隨成本的年變化；基準＝成本路徑，成本加成定價）", "比例/年", -0.5, -0.25, 0.0, AS, "基準與 g_px 同值＝成本加成、售價隨成本聯動；只動 g_px 而不動本列＝成本上升但售價不隨之變動，為「上界」案例（原則第 44 條）；Cortex 以 AI Credit 定價，價目調整頻率未揭露")
add("g_tok", "每任務 token 數年變化（代理迴圈加長、思考加深）", "比例/年", 0.0, 0.2, 0.5, AS, "與 software_ai/unit_economics 同值（0%／20%／50%）；無直接量測")
add("ovh", "實際工作負載 token ÷ Tokenomics 參考工作負載", "倍", 1.0, 3.0, 8.0, AN, "與 software_ai/unit_economics 同值（1／3／8）；Snowflake 實際 Cortex 呼叫的 token 數未揭露")
add("U_tier", "AI 功能使用的模型層級（1 Luna／2 Terra／3 Sol／4 Astra）", "序號", 1, 2, 3, AN, "Cortex 價目同時提供 Anthropic、OpenAI、Llama 多家模型（Service Consumption Table 6(a)）；預設中低層級；各層級使用比重未揭露")
if F_GM:
    add("U_gm0", "AI 前核心消耗的產品毛利率（非 GAAP；基期 FY2027）", "比例", 0.74, 0.751, 0.762, IP, "公司 FY2027 非 GAAP 產品毛利率指引由 74.0% 下修到 73.5%（Q3 FY27 新聞稿 2026-12-02，Interested-party），Q3 單季實績 72.6%（1,221.6÷1,681.7，Derived）；本值使模型 FY2027 含 AI 後的產品毛利率等於 73.5%；低 0.740 使其約等於 Q3 單季水準，高 0.762 為前版值（最近四季簡單平均 74.4%）；Q3 下滑是否為趨勢未知", "公司指引：預期管理誘因")
else:
    add("U_gm0", "AI 前核心消耗的產品毛利率（非 GAAP；基期 FY2027）", "比例", 0.74, 0.77, 0.79, AS, "校準到最近四季實績：Q3 FY26 至 Q2 FY27 非 GAAP 產品毛利率 75.9／75.1／75.1／74.7%，平均約 75.2%（Derived）；本值使 FY2027 含 AI 後的產品毛利率約 75%；公司指引 74.0% 只在 Recon 對照")
add("gm_dr", "核心產品毛利率逐年變化（FY2028 起；基準持平，改善只放 Sens）", "百分點/年", 0.0, 0.0, 0.005, AS, "基準全期持平於最近四季實績（原則第 35 條）；FY2024→FY2026 非 GAAP 產品毛利率 77.8%→75.8% 是下滑（Derived），雲端費用占產品營業成本 67%→71%（Verified），故無改善證據；高案 +0.5 點/年僅為敏感度")
add("U_w26", "代理工作負載乘數（占 AI 前用量）— 基期 FY2027（對應 unit_economics 的 2026）", "比例", 0.01, 0.04, 0.08, AS, "公司稱 AI 產品貢獻成長加速約一半（Q2 FY27 CEO 口述，Interested-party）；AI 年化營收 100M 於 Q3 FY26（管理層口述，主要為產品組合）；與 unit_economics 同值")
add("U_e26", "工作負載被替代（模型直接讀資料、開放格式外移）— 基期 FY2027", "比例", 0.0, 0.01, 0.03, AS, "無直接量測；與 unit_economics 同值")
add("U_j26", "AI 功能呼叫數（每 1 美元 AI 前用量）— 基期 FY2027", "次/$", 0.1, 0.5, 1.0, AS, "任務固定為 Tokenomics 任務 2「推理聊天」；與 unit_economics 同值；Snowflake 未揭露呼叫數")
add("U_j32", "AI 功能呼叫數 — FY2032", "次/$", 1.0, 4.0, 10.0, AS, "與 unit_economics 同值；使用 Snowflake AI 功能的帳號 7,300（Q3 FY26）→9,100（Q4）→13,600（Q1 FY27，口徑放寬；Interested-party）只顯示採用方向")
add("g_b28", "AI 前基準消耗年增 FY2028（扣除 AI 工作負載與替代）", "比例", 0.22, 0.27, 0.33, AS, "錨定 Q3 FY27 實績：產品營收年增 45%、季增 12.7%，連四季加速（公司新聞稿 2026-12-02，Verified）；27% 使 FY2028 產品營收年增約 35%，等於每季季增約 7%，和 FY2026 四季平均季增約 6.8% 相近，也就是假設最近兩季的加速不延續；低 22% 為前版值（當時只錨定上半年年增 34–37%），高 33% 約等於每季季增 9%。FY2028 指引要到 2027-02 下旬才有")
add("g_b32", "AI 前基準消耗年增 FY2032", "比例", 0.06, 0.10, 0.14, AS, "線性收斂；無證據，判斷題")
add("ps_g", "專業服務及其他逐年成長（FY2028 起）", "比例/年", -0.05, 0.03, 0.08, AS, "FY2022–FY2026 年增 61%／10%／17%／29%（Derived）；占營收約 4.5%，影響小")
add("gm_ps", "專業服務及其他非 GAAP 毛利率", "比例", -0.05, 0.0, 0.05, DE, "FY2026 非 GAAP 合計毛利 3,388.431 減產品毛利 3,388.382＝0.049（約 0%）；FY2025 3.3%、FY2024 5.0%（Derived，" + U + "000162828026011631/fy2026q4earnings.htm）")
# ---- 費用與現金流
add("yld", "現金與投資的利息收益率（用於非 GAAP 其他收入）", "比例", 0.03, 0.04, 0.05, AS, "FY2026 利息收入 190.6 對現金與投資（Derived）；現金餘額不隨年度滾動，為簡化")
if F_PL:
    add("sh_ng", "FY2027 非 GAAP 稀釋加權股數（僅用於 EPS 顯示）", "M股", 379, 383, 387, IP, "公司 FY2027 非 GAAP 稀釋加權股數指引 383M（Q3 FY27 新聞稿；前一版 380M；含可轉債 if-converted 稀釋，Q4 指引 391M）", "公司指引")
else:
    add("sh_ng", "FY2027 非 GAAP 稀釋加權股數（僅用於 EPS 顯示）", "M股", 376, 380, 384, IP, "公司 FY2027 非 GAAP 稀釋加權股數指引 380M（含可轉債 if-converted 約 10M 股；Q2 FY27 新聞稿）", "公司指引")
add("sh_g", "FY2028 起每年稀釋股數增加（僅 EPS 顯示）", "比例/年", 0.0, 0.01, 0.03, AS, "FY2024–FY2026 非 GAAP 稀釋股數 362.1／363.4／372.3（Verified）；年增約 0.4–2.5%")
add("gaap_adj", "GAAP 與非 GAAP 營業利益差異中 SBC 以外的調整占營收（僅參考列）", "比例", 0.04, 0.06, 0.07, DE, "FY2026：非 GAAP 營業利益 489.7 減 SBC 1,599.5 減 GAAP 營業損失（−1,435.2）＝325.3，占營收 6.9%（Derived）；僅用於參考列的 GAAP 營業利益近似，不進估值")
# ---- Tokenomics v22.6 快照（只讀，不自行估 token 價格）
TIERS = ["Luna", "Terra", "Sol", "Astra"]
for t in TIERS:
    v = lambda n: TKI[n]["values"]
    add(f"IF_PriceFresh_{t}", f"新鮮輸入 $/M — {t}（OpenAI 有效）", "US$/M token", None, v(f"IF_PriceFresh_{t}"), None, AN, TKS + " IF_PriceFresh_" + t)
    add(f"IF_PriceCached_{t}", f"快取輸入 $/M — {t}", "US$/M token", None, v(f"IF_PriceCached_{t}"), None, AN, TKS + " IF_PriceCached_" + t)
    add(f"IF_PriceOut_{t}", f"可見輸出與思考 $/M — {t}（思考依輸出計費）", "US$/M token", None, v(f"IF_PriceOut_{t}"), None, AN, TKS + " IF_PriceOut_" + t + "（IF_PriceThink 同值）")
    add(f"IF_TaskSucc_{t}", f"任務 2 成功率 — {t}", "比例", None, v(f"IF_TaskSucc_{t}")[1], None, AN, TKS + " IF_TaskSucc_" + t + " 第 2 項")
    add(f"IF_FullCost_{t}", f"全成本 $/M — {t}（VR200 基準；對照用，不進模型）", "US$/M token", None, v(f"IF_FullCost_{t}")["VR200 NVL72"]["基準"], None, AN, TKS + " IF_FullCost_" + t + "（自下而上攤提；參考請求混合口徑，只作量級對照）")
add("IF_TaskTokFresh", "任務 2「推理聊天」新鮮輸入 token", "token", None, TKI["IF_TaskTokFresh"]["values"][1], None, AN, TKS + " IF_TaskTokFresh 第 2 項（用途欄＝情境、相對比較、反轉門檻；信心 B）")
add("IF_TaskTokCached", "任務 2 快取輸入 token", "token", None, TKI["IF_TaskTokCached"]["values"][1], None, AN, TKS + " IF_TaskTokCached 第 2 項")
add("IF_TaskTokDec", "任務 2 decode token（思考＋可見輸出）", "token", None, TKI["IF_TaskTokDec"]["values"][1], None, AN, TKS + " IF_TaskTokDec 第 2 項")
SC = {
 "U_w32": ("代理工作負載乘數 — FY2032", "比例", 0.40, 0.25, 0.10, AS, "unit_economics 同名參數 2032 為 10%／40%／90%（低／基準／高）；Snowflake 以基準 25%、樂觀 40%、保守 10% 分化：AI 營收占比與採用速度為最大不確定性，無公司揭露的 AI 占比（未找到）", ""),
 "U_e32": ("工作負載被替代 — FY2032", "比例", 0.04, 0.08, 0.15, AS, "unit_economics 2032 為 0%／8%／20%；Snowflake 自身開放表格式（Iceberg）與模型直讀資料的外移速度為假設；無量測", ""),
 "U_mk": ("AI 功能轉售加成（售價÷推論成本−1）", "比例", 0.5, 0.3, 0.1, AS, "Cortex 價目：claude-sonnet-4-5 輸入 1.8／輸出 9.0 AI Credit 每百萬 token，AI Credit 全域 US$2＝US$3.6／18 每百萬 token（公司公開價目，Verified）；模型商牌價本版未取，故加成為假設；unit_economics 區間 0%／30%／100%", ""),
 "sbc_v": ("股票薪酬：變動部分（每增加 1 美元營收增加的股票薪酬）", "比例", 0.0285, "=Q!$B$@@SBCV@@", "=Q!$B$@@SBCV3@@", DE, "基準（B）＝FY2026 到最近四季的實際邊際約 5.5%（Q 頁，Derived；Q3 FY27 單季年增的邊際為 5.2%，相符）；樂觀（A）2.85% 為假設（Assumed），使 FY2028 金額約等於 Q3 FY27 年化，方向依公司 2026-12-02 重申的「Q4 FY2028 達 GAAP 獲利」目標（Interested-party）；保守（C）＝最近三點迴歸斜率約 8.0%（前版基準，Derived；FY2025 的點已被最近一年的減速取代）", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}

ws = SH["In"]
ws["A1"] = f"Snowflake 個股模型 v{VER} 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M，會計年度 2 月制（FY2027＝2026-02-01～2027-01-31）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 A／B／C）由「情境驅動對照」節並列。本版未做事前驗證。"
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
# ---- 標準版 DCF 參數（tools/fcff_dcf.py in_rows；定義名稱 key／key_lo／key_hi）
_I = lambda k: f"In!$E${IR[k]}"
PFD = dict(
    date=PX_DATE.isoformat(), ccy="US$", amt="US$M", shu="M股",
    rf=((PXRF["value"], "讀 software_ai/data/market_params_" + PX.DATE + ".json：" + PXRF["source"] + "；日期 " + PXRF["date"] + "；標記 " + PXRF["tag"] + "；" + PXRF["note"], "software_ai/data/market_params_" + PX.DATE + ".json", "無風險利率（10 年美債；" + PXRF["date"] + "）") if F_MKT else
        (0.051, "FRED DGS10（美國 10 年期公債）2026-11-12：5.10%；股價日 2026-11-13 前 1 個交易日（工作單 G5 第 2 條統一取值）", "https://fred.stlouisfed.org/series/DGS10", "無風險利率（10 年美債；FRED DGS10，2026-11-12）")),
    betas=[("StockAnalysis（5 年）", 1.32, SA + "（beta 1.32）；第二來源未取得；docs/plan/自算產業β_20261105.md 的軟體產業 β 本版未套用")],
    beta_lohi=(1.0, 1.5, "單一來源，區間為 Assumed"),
    erp=(0.04, 0.05, 0.06, "DCF 標準規格預設 5%（4–6%）"),
    kd=("=rf+" + _I("kd_sp"), "Derived", "rf＋信用利差（kd_sp）", "可轉債 0 票息；若轉換則債務為 0"),
    tax_w=("=" + _I("tax"), "Derived", "同 In 頁 tax（非 GAAP 隱含稅率）", "—"),
    debt=("=" + "+".join("IF(" + _I("px") + ">=" + CVX + "*" + _I(f"cv{t}_px") + ",0," + _I(f"cv{t}_prin") + ")" for t in CVT), "Derived", "可轉債本金：DCF 規格第 3a 節，現價達轉換價 3 倍以上才視為股權（債務 0，股數加項見 sh_v），否則以本金計債務、不加股數。舊票據組轉換價 157.50，3 倍為 472.50，高於現價，本金 2,038.161 計債務；2029-B 與 2031 組本金 4,300 計債務。v0.3 只要現價高於轉換價就轉股，已更正。未計入的一項：舊票據在現價下的轉換價值約 38 億美元，扣 capped call 內含價值約 9 億後仍比本金高約 9 億美元（每股約 2 美元），方向是本模型略高估", Q3PR + "；" + Q3Q),
    lease=(0, "Assumed", "10-Q 未列融資租賃負債，以 0 計；營業租賃 486.077（流動 72.880＋非流動 413.197，2026-10-31，10-Q Q3 FY27 資產負債表）依規格不計入淨債務", "—"),
    cash=((7561.355, "Verified", Q3PR + " 資產負債表（2026-10-31）：現金及約當現金 4,850.102＋短期投資 542.410＋長期投資 2,168.843；含 2026-10 發行 43 億美元可轉債所得（淨額已扣發行費 55.2、capped call 439.6、購回 2027 年票據 548.4）", "—") if F_BS else (4329.177, "Verified", Q2Q + " 資產負債表：現金及約當現金 1,707.187＋短期投資 637.508＋長期投資 1,984.482", "—")),
    inv=(318.184, "Verified", "策略投資帳面值（2026-10-31，" + Q3Q + "）：無活絡市價權益證券 307.810＋權益法 5.374＋其他 5.000；不含在現金與短長期投資 7,561.355 內。v0.3 誤記為已含於現金而填 0", "—"),
    mi=(0, "Assumed", "無少數股權（10-Q 損益表淨損失歸屬他方金額極小，未計）", "—"),
    sh=("=" + _I("sh_out") + "+" + _I("rsu") + "+" + _I("opt_n") + "*MAX(0,1-" + _I("opt_k") + "/" + _I("px") + ")" + "".join("+IF(" + _I("px") + ">=" + CVX + "*" + _I(f"cv{t}_px") + "," + _I(f"cv{t}_sh") + "-" + _I(f"cv{t}_sh") + "*(MIN(" + _I("px") + "," + _I(f"cv{t}_cap") + ")-" + _I(f"cv{t}_px") + ")/" + _I("px") + ",0)" for t in CVT),
        "Derived", "評價日股數＝流通股 " + ("356.2（10-Q 封面 2026-11-20）" if F_BS else "352.8") + "＋RSU（全額）＋選擇權庫藏股法＋各組可轉債（現價達轉換價 3 倍以上者）if-converted 股數減 capped call 回收（DCF 規格第 3 節）", "RSU 沒收率未揭露（未找到），全額計入；RSU、選擇權為 2026-10-31 數字；ASR 未建模"),
    fc_da=(0.0186, 0.0236, 0.0286, "Derived", "非 GAAP 營業利益已排除被併購無形資產攤銷，故只加回其餘折舊攤銷：FY2026（220.443−110.113）÷4,683.9＝2.36%、FY2025（182.508−96.882）÷3,626.4＝2.36%（Q4 FY26 新聞稿 GAAP 到非 GAAP 調節表；v0.1 誤用含無形資產攤銷的 4.5%，雙重加回）", "—"),
    fc_cx=(0.015, 0.022, 0.03, "Derived", "FY2026 101.628÷4,683.9＝2.2%、FY2025 2.1%、FY2024 2.5%（營業現金流減公司自由現金流；10-K MD&A）", "—"),
    fc_cx_ss=(0.0245, "Assumed", "長期穩態：資本支出占營收略高於折舊（終值要求資本支出 ≥ 折舊×(1+g)；FY2030–FY2032 線性收斂）", "—"),
    fc_wc=(-0.363, -0.25, -0.15, "Interested-party", "營運資金增加÷營收增量，負值＝流入（原則第 23 條）：v0.5 改為 −0.25，使模型 FY2027 與 FY2028 自由現金流率接近公司 FY2027 指引 23%（調整後；Q3 FY27 新聞稿 2026-12-02）；前版用 FY2026 單年的 −0.363（現列低案），模型的自由現金流率比指引高約 4 至 5 個百分點；高案 −0.15 為假設", "10-K FY2026 MD&A：FY2026 流入 383.8 ÷ 營收增量 1,057.6＝36.3%"),
)
FDROWS = FD.in_rows(PFD)
for tup in FDROWS:
    if tup[0] == "sec":
        ws.cell(r, 1, tup[1]).font = BOLD; r += 1; continue
    key, label, unit, lo, base, hi, tag, s1, s2 = tup
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
    ws.cell(r, 7, tag); ws.cell(r, 8, s1 + ("" if s2 in ("—", "") else "；" + s2)); ws.cell(r, 9, s2 if tag in ("Interested-party",) else "")
    for nm, colx in ((key, "E"), (key + "_lo", "D"), (key + "_hi", "F")):
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"In!${colx}${r}")
    r += 1
SCK = {}
for _s in "ABC": pass
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        SCK.setdefault(pre, []).append(k)
        IR[k] = r
        if pre == "tp_w": wb.defined_names[k] = DefinedName(k, attr_text=f"In!$E${r}")
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        ws.cell(r, 5, v).font = BLUE
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
LAST_PARAM_ROW = max(v for k, v in IR.items() if not k.startswith(("U_w32_", "U_e32_", "U_mk_", "sbc_v_", "tp_w")))
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1):
    ws.cell(r, j, h).font = BOLD
SCN_H = r
r += 1
SCN_ROWS = {}
for pre, key in (("U_w32", "scn_w32"), ("U_e32", "scn_e32"), ("U_mk", "scn_mk"), ("sbc_v", "scn_sbc_v"), ("tp_w", "scn_w")):
    ks = SCK[pre]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1
ws.cell(r, 1, "scn_sbc_term"); ws.cell(r, 2, "延伸期終點股票薪酬占營收（A＝sbc_term_A、B＝sbc_term、C＝sbc_term_C；A、C 只在 sbc_sp＝1 使用）"); ws.cell(r, 3, "比例")
for j, k in zip((4, 5, 6), ("sbc_term_A", "sbc_term", "sbc_term_C")): ws.cell(r, j, f"=E{IR[k]}")
ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 sbc_term_A／sbc_term／sbc_term_C；三情境並排，只引用上方輸入列")
SCN_ROWS["scn_sbc_term"] = r
r += 1


def I(key):
    return f"In!$E${IR[key]}"


# ---------------------------------------------------------------- Q 頁
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025", "FY2026"]
NF = "未找到"
K26 = "10-K FY2026（" + U + "000164014726000008/snow-20260131.htm）"
PR4 = "Q4 FY26 財報新聞稿（8-K 附件 99.1）" + U + "000162828026011631/fy2026q4earnings.htm"
PR24 = "Q4 FY24 財報新聞稿 " + U + "000164014724000031/fy2024q4earnings.htm"
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報與新聞稿的歷史數字（US$M；EPS 為美元）；FY2024–FY2026 為會計年度（2 月制）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "非 GAAP 口徑為公司定義（排除股票薪酬與相關薪資稅、無形資產攤銷等）；公司未揭露非 GAAP 稅前與稅額，下方「其他收入」與「稅額」為推算（Derived）。FY2024 資本支出本次未讀到，標「未找到」。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "FY2026", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
qdata = [
 ("prod", "Product revenue（產品營收）", 2666.849, 3462.422, 4472.317, "US$M", K26 + " Note 3", D0, ""),
 ("ps", "Professional services and other revenue", 139.640, 163.974, 211.629, "US$M", K26 + " Note 3", D0, ""),
 ("rev", "合併營收（公司揭露）", 2806.489, 3626.396, 4683.946, "US$M", K26 + " 損益表", D0, ""),
 ("cogs_g", "GAAP 營業成本", 898.558, 1214.673, 1537.805, "US$M", K26 + " 損益表", D0, ""),
 ("gp_g", "GAAP 毛利", 1907.931, 2411.723, 3146.141, "US$M", K26 + " 損益表", D0, ""),
 ("opx_g", "GAAP 營業費用", 3002.704, 3867.733, 4581.306, "US$M", K26 + " 損益表", D0, ""),
 ("oi_g", "GAAP 營業利益（損失）", -1094.773, -1456.010, -1435.165, "US$M", K26 + " 損益表", D0, ""),
 ("ni_g", "GAAP 淨利（損失）", -837.990, -1289.212, -1329.035, "US$M", K26 + " 損益表", D0, ""),
 ("eps_g", "GAAP 每股盈餘（US$）", -2.55, -3.86, -3.95, "US$", K26 + " 損益表", D0, ""),
 ("gp_n", "非 GAAP 毛利", 2082.899, 2648.711, 3388.431, "US$M", PR4 + " Reconciliations；FY2024 由 " + PR24 + " 推得（Derived）", IP, "公司定義之非 GAAP 數字"),
 ("opx_n", "非 GAAP 營業費用", 1853.189, 2416.988, 2898.713, "US$M", PR4 + " Reconciliations", IP, "公司定義之非 GAAP 數字"),
 ("oi_n", "非 GAAP 營業利益", 229.710, 231.723, 489.718, "US$M", PR4 + " Reconciliations", IP, "公司定義之非 GAAP 數字"),
 ("ni_n", "非 GAAP 淨利", 351.692, 299.991, 465.953, "US$M", PR4 + " Reconciliations", IP, "公司定義之非 GAAP 數字"),
 ("eps_n", "非 GAAP 稀釋每股盈餘（US$）", 0.98, 0.83, 1.25, "US$", PR4 + " Reconciliations", IP, "公司定義之非 GAAP 數字"),
 ("sh_n", "非 GAAP 稀釋加權股數（M）", 362.064, 363.374, 372.323, "M股", PR4 + " Reconciliations", IP, "公司定義之非 GAAP 數字"),
 ("sbc", "股票薪酬（現金流量表）", 1168.015, 1479.314, 1599.547, "US$M", K26 + " 現金流量表", D0, ""),
 ("da", "折舊與攤銷", 119.903, 182.508, 220.443, "US$M", K26 + " 現金流量表", D0, ""),
 ("capex", "資本支出（含資本化軟體；營業現金流減公司自由現金流）", 69.219, 75.712, 101.628, "US$M", K26 + " 現金流量表；FY2025 959.764−884.052、FY2026 1,221.942−1,120.314（Derived）", DE, ""),
 ("fcf", "公司口徑自由現金流", 778.903, 884.052, 1120.314, "US$M", PR4, IP, "公司定義之非 GAAP 數字"),
 ("inti", "利息收入", 200.663, 209.009, 190.556, "US$M", K26 + " 損益表", D0, ""),
 ("inte", "利息費用", 0, -2.759, -8.298, "US$M", K26 + " 損益表（FY2024 未單列，以 0 計）", D0, ""),
 ("othn", "其他收支淨額", 44.887, -35.339, -59.003, "US$M", K26 + " 損益表（FY2024 為「其他收入（費用）淨額」合併列）", D0, ""),
]
rr = 4
for key, lab, a, b, c_, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3, 4), (a, b, c_)):
        Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 5, unit); Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, inc)
    rr += 1
# 推算列
Q.cell(rr, 1, "其他收入（推算＝利息收入＋利息費用＋其他收支淨額；假設非 GAAP 不調整此三項）"); QR["oth"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['inti']}+{col}{QR['inte']}+{col}{QR['othn']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "由上列相加"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "非 GAAP 稅前（推算＝非 GAAP 營業利益＋其他收入）"); QR["ebt_n"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['oi_n']}+{col}{QR['oth']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "由上列相加"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "非 GAAP 稅額（推算＝非 GAAP 稅前−非 GAAP 淨利）"); QR["tax_n"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['ebt_n']}-{col}{QR['ni_n']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "由上列相減；隱含稅率見 In 頁 tax"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "核對：Product＋Professional services−合併營收（應為 0）"); QR["chk"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['prod']}+{col}{QR['ps']}-{col}{QR['rev']}")
rr += 1
Q.cell(rr, 1, "核對：非 GAAP 毛利−營業費用−營業利益（應為 0）"); QR["chk2"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['gp_n']}-{col}{QR['opx_n']}-{col}{QR['oi_n']}")
rr += 1
Q.cell(rr, 1, "核對：GAAP 營收−營業成本−毛利（應為 0）"); QR["chk3"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['rev']}-{col}{QR['cogs_g']}-{col}{QR['gp_g']}")

# ---- 規模經濟迴歸與營運資金比率（原則 G3 第 1、2 條）
rr += 2
Q.cell(rr, 1, "規模經濟迴歸（FY2022–FY2027 實績；營業費用與股票薪酬＝固定＋變動×營收；US$M；一期一列）").font = BOLD; rr += 1
RG = rr
for j_, h in enumerate(["期間", "營收", "非 GAAP 產品毛利（專業服務非 GAAP 毛利約 0，以產品毛利代理合計）", "非 GAAP 營業利益", "非 GAAP 營業費用（＝毛利−營業利益）", "股票薪酬", "標記", "來源"], 1): Q.cell(rr, j_, h).font = BOLD
rr += 1
# 季度實績（US$M）：營收、非 GAAP 產品毛利、非 GAAP 營業利益、股票薪酬（損益表／現金流量表口徑，不含雇主薪資稅）；Q3 FY27 股票薪酬＝9 個月現金流量表 1,265.280 − Q1 402.470 − Q2 423.582
QTR = [("Q3 FY26", 1212.909, 879.165, 131.313, 412.278), ("Q4 FY26", 1283.994, 921.462, 139.175, 403.592), ("Q1 FY27", 1390.951, 1002.695, 165.753, 402.470),
       ("Q2 FY27", 1546.793, 1114.084, 237.000, 423.582), ("Q3 FY27", 1735.375, 1221.600, 288.207, round(1265.280 - 402.470 - 423.582, 3))]
_L = QTR[1:] if F_PL else QTR[:-1]
LTM = tuple(round(sum(q[i] for q in _L), 3) for i in (1, 2, 3, 4)) if F_PL else (5434.653, 3917.406, 673.241, 1641.922)   # 前一版 LTM 營收手填 5434.653，四季相加為 5434.647（差 0.006，既有小誤差；只在重現前一版的步驟沿用）
LTM_LAB = "LTM（" + _L[0][0] + "–" + _L[-1][0] + "）"
LTM_SRC = "四季合計（" + _L[0][0] + " 至 " + _L[-1][0] + " 新聞稿，facts_snowflake.csv 與 Q 頁下方季度表）：營收 " + "＋".join(format(q[1], ",.3f") for q in _L) + "；非 GAAP 產品毛利、營業利益與 SBC 同法加總" + ("；Q3 FY27 取自 " + Q3PR + "，SBC 為 9 個月現金流量表減 Q1、Q2" if F_PL else "")
REG = [("FY2022", 1219.327, 844.623, -31.175, 605.095, "FY2022 10-K 損益、Q4 FY23 新聞稿 FY2022 非 GAAP 調節表與 MD&A SBC 表"),
       ("FY2023", 2065.659, 1457.382, 95.283, 861.533, "FY2023 10-K、Q4 FY23 新聞稿非 GAAP 調節表與 MD&A SBC 表"),
       ("FY2024", None, None, None, None, "取自上方 Q 表（FY2024）"), ("FY2025", None, None, None, None, "取自上方 Q 表（FY2025）"), ("FY2026", None, None, None, None, "取自上方 Q 表（FY2026）"),
       (LTM_LAB,) + LTM + (LTM_SRC,)]
QG = {}
for n_, (lab, rv_, pg_, oi_, sb_, src_) in enumerate(REG):
    QG[n_] = rr
    Q.cell(rr, 1, lab)
    if rv_ is not None:
        for j_, v_ in zip((2, 3, 4, 6), (rv_, pg_, oi_, sb_)): Q.cell(rr, j_, v_).font = BLUE
        Q.cell(rr, 5, f"=C{rr}-D{rr}")
    else:
        col_ = "BCD"[n_ - 2]
        Q.cell(rr, 2, f"={col_}{QR['rev']}"); Q.cell(rr, 5, f"={col_}{QR['opx_n']}"); Q.cell(rr, 6, f"={col_}{QR['sbc']}")
        Q.cell(rr, 3, f"={col_}{QR['gp_n']}"); Q.cell(rr, 4, f"={col_}{QR['oi_n']}")
    Q.cell(rr, 7, IP); Q.cell(rr, 8, src_)
    rr += 1
r_a, r_b, r_c, r_l = QG[0], QG[2], QG[3], QG[5]
rr += 1
RS = {}
for key, lab, f in (("opxv", "營業費用變動部分（最近三點＝FY2025、FY2026、LTM 的斜率）", f"=SLOPE(E{r_c}:E{r_l},B{r_c}:B{r_l})"), ("opxa", "營業費用固定部分（最近三點截距；US$M）", f"=INTERCEPT(E{r_c}:E{r_l},B{r_c}:B{r_l})"),
                    ("opxv6", "營業費用變動部分（六點全樣本斜率）", f"=SLOPE(E{r_a}:E{r_l},B{r_a}:B{r_l})"), ("opxa6", "營業費用固定部分（六點全樣本截距）", f"=INTERCEPT(E{r_a}:E{r_l},B{r_a}:B{r_l})"),
                    ("opxltm", "營業費用率（LTM；全期持平案用）", f"=E{r_l}/B{r_l}"),
                    ("sbcv2", "股票薪酬變動部分（最近兩點 FY2026→LTM 的邊際；基準）", f"=(F{r_l}-F{r_l-1})/(B{r_l}-B{r_l-1})"), ("sbca2", "股票薪酬固定部分（最近兩點；使 LTM 等於實績；US$M；基準）", f"=F{r_l}-(F{r_l}-F{r_l-1})/(B{r_l}-B{r_l-1})*B{r_l}"),
                    ("sbcv", "股票薪酬變動部分（最近三點斜率）", f"=SLOPE(F{r_c}:F{r_l},B{r_c}:B{r_l})"), ("sbca", "股票薪酬固定部分（最近三點截距；US$M）", f"=INTERCEPT(F{r_c}:F{r_l},B{r_c}:B{r_l})"),
                    ("sbcv6", "股票薪酬變動部分（六點全樣本斜率）", f"=SLOPE(F{r_a}:F{r_l},B{r_a}:B{r_l})"), ("sbca6", "股票薪酬固定部分（六點全樣本截距；US$M）", f"=INTERCEPT(F{r_a}:F{r_l},B{r_a}:B{r_l})"),
                    ("sbcltm", "股票薪酬占營收（LTM；全期持平案用）", f"=F{r_l}/B{r_l}")):
    RS[key] = rr; Q.cell(rr, 1, lab); Q.cell(rr, 2, f); Q.cell(rr, 7, DE); Q.cell(rr, 8, "迴歸（SLOPE／INTERCEPT）自上表；固定部分為成本結構的不隨營收項（規模經濟）"); rr += 1
rr += 1
Q.cell(rr, 1, "營運資金（10-K FY2026 MD&A 營運資產負債變動；負值＝流入，原則第 23 條）").font = BOLD; rr += 1
WCR = rr
for j, h in enumerate(["指標", "FY2025", "FY2026", "來源", "標記"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
Q.cell(rr, 1, "營運資產負債變動合計（現金流入；US$M）"); Q.cell(rr, 2, 443.6).font = BLUE; Q.cell(rr, 3, 383.8).font = BLUE
Q.cell(rr, 4, K26 + " MD&A Liquidity：FY2026 合計 383.8（遞延收入 +755.2、遞延佣金 −305.1、應收 −380.0、應計 +393.3、營運租賃 −26.9、預付 −44.5）；FY2025 443.6"); Q.cell(rr, 5, D0); WC1 = rr; rr += 1
Q.cell(rr, 1, "營收增量（US$M）"); Q.cell(rr, 2, f"=C{QR['rev']}-B{QR['rev']}"); Q.cell(rr, 3, f"=D{QR['rev']}-C{QR['rev']}"); Q.cell(rr, 5, DE); rr += 1
Q.cell(rr, 1, "營運資金增加÷營收增量（負值＝流入）"); Q.cell(rr, 2, f"=-B{WC1}/B{WC1+1}"); Q.cell(rr, 3, f"=-C{WC1}/C{WC1+1}"); Q.cell(rr, 5, DE); WCRAT = rr; rr += 1
Q.cell(rr, 1, "其中遞延收入增加（FY2026；US$M）"); Q.cell(rr, 3, 755.2).font = BLUE; Q.cell(rr, 4, K26 + " MD&A"); Q.cell(rr, 5, D0); rr += 1
Q.cell(rr, 1, "差異：In 頁 fc_wc 基準（依公司 FY2027 自由現金流率指引校準）− FY2026 實績比率"); Q.cell(rr, 3, f"=ROUND(In!$E${IR['fc_wc']}-C{WCRAT},3)"); WCCK = rr; rr += 1

# ---- 季度實績與股票薪酬口徑量測（G14；Q 頁尾）
rr += 1
Q.cell(rr, 1, "季度實績（US$M；LTM 與迴歸的來源；股票薪酬為損益表／現金流量表口徑，不含雇主薪資稅）").font = BOLD; rr += 1
for j_, h in enumerate(["季度", "營收", "非 GAAP 產品毛利", "非 GAAP 營業利益", "股票薪酬", "來源"], 1): Q.cell(rr, j_, h).font = BOLD
rr += 1
QQR0 = rr
for q_ in QTR:
    for j_, v_ in enumerate(q_, 1):
        c_ = Q.cell(rr, j_, v_)
        if j_ > 1: c_.font = BLUE
    Q.cell(rr, 6, ("Q3 FY27 新聞稿（8-K 附件 99.1）：營收 1,735.375、非 GAAP 產品毛利 1,221.600、非 GAAP 營業利益 288.207；股票薪酬＝9 個月現金流量表 1,265.280 減 Q1、Q2" if q_[0] == "Q3 FY27" else "各季新聞稿與 10-Q（facts_snowflake.csv）"))
    rr += 1
Q.cell(rr, 1, "核對：LTM 列（迴歸表）− 本表對應四季合計（應為 0）"); QR["ltmck"] = rr
_n0 = 1 if F_PL else 0
for j_, col_ in zip((2, 3, 4, 5), "BCDE"):
    src_col = {2: "B", 3: "C", 4: "D", 5: "E"}[j_]
    Q.cell(rr, j_, f"=ROUND(SUM({col_}{QQR0 + _n0}:{col_}{QQR0 + _n0 + 3})-{ {2: 'B', 3: 'C', 4: 'D', 5: 'F'}[j_] }{r_l},3)")
rr += 2
Q.cell(rr, 1, "股票薪酬口徑量測（G14 第 2 節第 6 點；現金流量表口徑＝不含雇主薪資稅；US$M）").font = BOLD; rr += 1
for j_, h in enumerate(["指標", "FY2024", "FY2025", "FY2026", "單位", "來源", "標記"], 1): Q.cell(rr, j_, h).font = BOLD
rr += 1
SBM = {}
SBM["cf"] = rr; Q.cell(rr, 1, "股票薪酬（現金流量表口徑；＝上方 Q 表 sbc 列；模型歷史列、迴歸輸入 sbc_a／sbc_v 與 sbc_term 的類比讀數同此口徑）")
for j_, col_ in zip((2, 3, 4), "BCD"): Q.cell(rr, j_, f"={col_}{QR['sbc']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "Q 表 sbc 列（10-K 現金流量表）"); Q.cell(rr, 7, DE); rr += 1
SBM["rc"] = rr; Q.cell(rr, 1, "非 GAAP 調節表：股票薪酬相關費用（含雇主薪資稅；公司非 GAAP 營業利益排除的金額）")
Q.cell(rr, 2, "未取得"); Q.cell(rr, 3, 1564.293).font = BLUE; Q.cell(rr, 4, 1710.685).font = BLUE
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "Q4 FY26 新聞稿（8-K 附件 99.1）營業損益調節表（十二個月）；FY2024 未讀取"); Q.cell(rr, 7, IP); Q.cell(rr, 8, "公司自揭的非 GAAP 調節表：預期管理誘因，口徑由公司定義（含雇主薪資稅）"); rr += 1
SBM["gap"] = rr; Q.cell(rr, 1, "差＝調節表金額 − 現金流量表口徑（雇主薪資稅與其他不在現金流量表 SBC 內的項目；上界讀數）")
for j_, col_ in zip((3, 4), "CD"): Q.cell(rr, j_, f"={col_}{SBM['rc']}-{col_}{SBM['cf']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 7, DE); rr += 1
SBM["gap_p"] = rr; Q.cell(rr, 1, "差占營收")
for j_, col_ in zip((3, 4), "CD"): Q.cell(rr, j_, f"={col_}{SBM['gap']}/{col_}{QR['rev']}").number_format = "0.00%"
Q.cell(rr, 5, "比例"); Q.cell(rr, 7, DE); rr += 1
SBM["cash"] = rr; Q.cell(rr, 1, "現金支付的員工股票交易薪資稅淨額（調整後自由現金流 − 自由現金流）")
for j_, v_ in zip((2, 3, 4), (31.282, 57.474, 72.356)): Q.cell(rr, j_, v_).font = BLUE
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "調整後自由現金流 810.185／941.526／1,192.670 減公司自由現金流 778.903／884.052／1,120.314（facts_snowflake.csv；公司新聞稿）"); Q.cell(rr, 7, IP); Q.cell(rr, 8, "公司定義之非 GAAP 數字"); rr += 1
SBM["cash_p"] = rr; Q.cell(rr, 1, "現金支付的薪資稅占營收")
for j_, col_ in zip((2, 3, 4), "BCD"): Q.cell(rr, j_, f"={col_}{SBM['cash']}/{col_}{QR['rev']}").number_format = "0.00%"
Q.cell(rr, 5, "比例"); Q.cell(rr, 7, DE); rr += 1
SBM["q3"] = rr; Q.cell(rr, 1, "Q3 FY27 雇主薪資稅相關費用（新聞稿揭露約數；占 Q3 營收）")
Q.cell(rr, 2, 23.7).font = BLUE; Q.cell(rr, 3, f"=B{rr}/B{QQR0 + 4}").number_format = "0.00%"
Q.cell(rr, 5, "US$M；比例"); Q.cell(rr, 6, "Q3 FY27 新聞稿調節表附註：股票薪酬相關費用 470.867 含雇主薪資稅約 23.7（約數）；Q3 FY26 約 19.6"); Q.cell(rr, 7, IP); Q.cell(rr, 8, "公司定義之非 GAAP 數字"); rr += 1
SBM["m9"] = rr; Q.cell(rr, 1, "FY2027 前九個月現金支付的薪資稅淨額（占前九個月營收）")
Q.cell(rr, 2, 57.280).font = BLUE; Q.cell(rr, 3, f"=B{rr}/4673.119").number_format = "0.00%"
Q.cell(rr, 5, "US$M；比例"); Q.cell(rr, 6, "Q3 FY27 新聞稿自由現金流調節表（九個月 57.280）；九個月營收 4,673.119"); Q.cell(rr, 7, IP); Q.cell(rr, 8, "公司定義之非 GAAP 數字"); rr += 1


def QH(key, y):
    return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"


# ---------------------------------------------------------------- Seg 頁
S = SH["Seg"]
S["A1"] = "命題模組（原型 U：按用量計價）：產品營收＝核心平台消耗＋AI 工作負載。AI 工作負載＝基準消耗 B×代理工作負載乘數 w＋AI 功能轉售（呼叫數 j×每次推論成本×(1＋轉售加成 U_mk)）；侵蝕＝B×被替代比例 e；推論成本＝B×j×每次成功呼叫市場價（Tokenomics v22.6 任務 2「推理聊天」）。AI 淨效果＝AI 營收增量−核心侵蝕−推論成本。"
S["A2"] = "FY2027 為 Q1–Q3 實績加 Q4 假設（Q4 自 Q3 實績起算），三情境共用產品營收錨點；情境分化自 FY2028 起（w、e、轉售加成、SBC 占比）。變數名稱與 software_ai/unit_economics 一致；v0.2 改讀 unit_economics。基準消耗 B 是「沒有 AI 工作負載與替代時」的消耗路徑，FY2027 由錨點反解。"
S["A4"] = "Tokenomics v22.6 任務 2「推理聊天」每次成功呼叫的成本（US$/次；2026 快照；市場價＝逐類 token×OpenAI 有效單價÷成功率；全成本＝總 token÷成功率×IF_FullCost（VR200 基準），只作量級對照）"
S["A5"] = "層級"; S["B5"] = "市場價（US$/次）"; S["C5"] = "全成本對照（US$/次）"
for i, t in enumerate(TIERS):
    rw = 6 + i
    S.cell(rw, 1, f"{i+1} {t}")
    S.cell(rw, 2, f"=({I('IF_TaskTokFresh')}*{I('IF_PriceFresh_'+t)}+{I('IF_TaskTokCached')}*{I('IF_PriceCached_'+t)}+{I('IF_TaskTokDec')}*{I('IF_PriceOut_'+t)})/1000000/{I('IF_TaskSucc_'+t)}")
    S.cell(rw, 3, f"=({I('IF_TaskTokFresh')}+{I('IF_TaskTokCached')}+{I('IF_TaskTokDec')})/1000000/{I('IF_TaskSucc_'+t)}*{I('IF_FullCost_'+t)}")
S["A10"] = "所選層級（U_tier）"; S["B10"] = f"=INDEX(B6:B9,{I('U_tier')})"; S["C10"] = f"=INDEX(C6:C9,{I('U_tier')})"
S["A12"] = ("FY2027 產品營收錨點（Q1、Q2、Q3 實績；Q4 為假設，自 Q3 實績起算；公司指引不進基準，只在 Recon 對照）" if F_PL else "FY2027 產品營收錨點（Q1、Q2 實績；Q3、Q4 為假設；公司指引不進基準，只在 Recon 對照）")
for j, h in enumerate(["Q1A", "Q2A", "Q3A" if F_PL else "Q3E", "Q4E", "FY2027E"], 2): S.cell(12, j, h)
S["A13"] = "產品營收（US$M）"
S["B13"] = f"={I('q1p')}"; S["C13"] = f"={I('q2p')}"; S["D13"] = f"={I('q3p')}" if F_PL else f"=C13*(1+{I('q3g')})"; S["E13"] = f"=D13*(1+{I('q4g')})"; S["F13"] = "=SUM(B13:E13)"
S["A14"] = "專業服務及其他營收（US$M；下半年＝上半年×比值" + ("，Q4＝下半年−Q3 實績）" if F_PL else "）")
S["B14"] = f"={I('q1s')}"; S["C14"] = f"={I('q2s')}"; S["D14"] = f"={I('q3s')}" if F_PL else f"=(B14+C14)*{I('ps_h2r')}/2"; S["E14"] = f"=(B14+C14)*{I('ps_h2r')}-D14" if F_PL else f"=(B14+C14)*{I('ps_h2r')}/2"; S["F14"] = "=SUM(B14:E14)"
SEGLAB = ["n", "gb", "B", "w", "e", "j", "pxidx", "cps", "infc", "resale", "wl", "air", "eros", "core", "prod", "ps", "rev", "net", "aish", "inf_full", "gm0n", "cogsx", "pgm", "chk1", "chk2"]
LABS = {"n": "年數（FY2027＝0）", "gb": "基準消耗年增（AI 前）", "B": "基準消耗 B（AI 前的消耗路徑；US$M）", "w": "代理工作負載乘數 w", "e": "工作負載被替代比例 e", "j": "AI 功能呼叫數 j（次/美元）",
        "pxidx": "路徑指數（ovh×((1+g_px)(1+g_tok))^n）", "cps": "每次成功呼叫推論成本（市場價；US$）", "infc": "推論成本（市場價；US$M）", "resale": "AI 功能轉售營收（推論成本×(1＋U_mk)）",
        "wl": "代理工作負載營收（B×w）", "air": "AI 營收增量（命題子列；工作負載＋轉售）", "eros": "核心侵蝕（B×e）", "core": "核心平台消耗（命題子列；B−侵蝕）", "prod": "Product revenue（產品營收）",
        "ps": "Professional services and other revenue", "rev": "合併營收", "net": "AI 淨效果（AI 營收增量−核心侵蝕−推論成本）", "aish": "AI 營收占產品營收",
        "inf_full": "對照：以全成本計的推論成本（不進模型；量級對照）", "gm0n": "核心產品毛利率（U_gm0＋逐年變化）", "cogsx": "產品營業成本：核心與工作負載（不含推論；US$M）", "pgm": "產品毛利率（非 GAAP）",
        "chk1": "檢查：核心平台消耗＋AI 營收增量−產品營收", "chk2": "檢查：產品營收＋專業服務−合併營收"}
SR = {}
BLK0 = 17
for si, s in enumerate("ABC"):
    r0 = BLK0 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：AI 工作負載高、被替代低、轉售加成高','B':'基準','C':'保守：AI 工作負載低、被替代高、轉售加成低'}[s] }）").font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$M 除另註")
    for k, rw in rows.items(): S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            S[R("prod")] = f"={QH('prod', y)}"; S[R("ps")] = f"={QH('ps', y)}"; S[R("rev")] = f"={QH('rev', y)}"
            S[R("chk2")] = f"={R('prod')}+{R('ps')}-{R('rev')}"
            for k in ("B", "w", "e", "j", "core", "air", "eros", "net"): S[R(k)] = "未找到（AI 營收未單列）" if k in ("air", "core") else None
            continue
        n = YEARS.index(y) - 3
        S[R("n")] = n
        S[R("w")] = f"={I('U_w26')}+({I('U_w32_'+s)}-{I('U_w26')})*{R('n')}/5"
        S[R("e")] = f"={I('U_e26')}+({I('U_e32_'+s)}-{I('U_e26')})*{R('n')}/5"
        S[R("j")] = f"={I('U_j26')}+({I('U_j32')}-{I('U_j26')})*{R('n')}/5"
        S[R("pxidx")] = f"={I('ovh')}*((1+{I('g_px')})*(1+{I('g_tok')}))^{R('n')}"
        S[R("cps")] = f"=$B$10*{R('pxidx')}"
        if y == "FY2027":
            S[R("B")] = f"=$F$13/(1+{R('w')}-{R('e')}+{R('j')}*{R('cps')}*(1+{I('U_mk_'+s)}))"
            S[R("ps")] = "=$F$14"
        else:
            S[R("gb")] = f"={I('g_b28')}+({I('g_b32')}-{I('g_b28')})*({R('n')}-1)/4"
            S[R("B")] = f"={Pv('B')}*(1+{R('gb')})"
            S[R("ps")] = f"={Pv('ps')}*(1+{I('ps_g')})"
        S[R("infc")] = f"={R('B')}*{R('j')}*{R('cps')}"
        S[R("resale")] = f"={R('infc')}*(1+{I('U_mk_'+s)})*((1+{I('g_px_rs')})/(1+{I('g_px')}))^{R('n')}"
        S[R("wl")] = f"={R('B')}*{R('w')}"
        S[R("air")] = f"={R('wl')}+{R('resale')}"
        S[R("eros")] = f"={R('B')}*{R('e')}"
        S[R("core")] = f"={R('B')}-{R('eros')}"
        S[R("prod")] = f"={R('core')}+{R('air')}"
        S[R("rev")] = f"={R('prod')}+{R('ps')}"
        S[R("net")] = f"={R('air')}-{R('eros')}-{R('infc')}"
        S[R("aish")] = f"={R('air')}/{R('prod')}"
        S[R("inf_full")] = f"={R('B')}*{R('j')}*$C$10*((1+{I('g_tok')})^{R('n')})*{I('ovh')}"
        S[R("gm0n")] = f"={I('U_gm0')}+{I('gm_dr')}*{R('n')}"
        S[R("cogsx")] = f"={R('B')}*(1+{R('w')}-{R('e')})*(1-{R('gm0n')})"
        S[R("pgm")] = f"=1-({R('cogsx')}+{R('infc')})/{R('prod')}"
        S[R("chk1")] = f"={R('core')}+{R('air')}-{R('prod')}"
        S[R("chk2")] = f"={R('prod')}+{R('ps')}-{R('rev')}"
SEG_END = BLK0 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本只讀 Tokenomics v22.6 快照（市場價）；未來單價路徑 g_px 待 AI供應鏈 登錄（Assumed 區間）。全成本為「模型商自己做這件事的成本下限」對照，不進損益。").font = BOLD

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表（非 GAAP 口徑，公司與賣方共識的口徑；單一官方營運分部：10-K 附註 one operating segment）：營收列取公司固定揭露的 Product revenue 與 Professional services and other revenue；命題子列為核心平台消耗與 AI 營收增量。US$M。"
P["A2"] = "非 GAAP 排除股票薪酬與相關薪資稅、無形資產攤銷等。DCF 的 EBIT＝非 GAAP 營業利益−股票薪酬（SBC 不加回；非 GAAP→FCFF 橋接見各情境區塊）。GAAP 營業利益與 EPS 為參考列（本版 GAAP 預測為近似，不進估值）。FY2024A–FY2026A 取自 Q 頁。"
PLB = ["rev", "cogs", "gp", "opex", "oi", "sbc", "ptx", "ebit", "da", "capex", "nopat", "dwc", "fcff", "oth", "ebt", "taxx", "ni", "shs", "eps", "gaap_oi", "fcf_co"]
PLL = {"rev": "營收", "cogs": "營業成本（非 GAAP）", "gp": "毛利（非 GAAP）", "opex": "營業費用（非 GAAP）", "oi": "營業利益（非 GAAP）", "sbc": "股票薪酬（現金流量表口徑，不含雇主薪資稅）", "ptx": "雇主薪資稅（員工股票交易；現金費用，非 GAAP 營業利益已排除；In 頁 ptx×ptx_on）",
       "ebit": "DCF 的 EBIT（非 GAAP 營業利益−股票薪酬−雇主薪資稅）", "da": "折舊與攤銷", "capex": "資本支出", "nopat": "NOPAT（EBIT×(1−稅率)；取自 DCF 頁）",
       "dwc": "營運資金增加（負值＝流入；取自 DCF 頁）", "fcff": "無槓桿自由現金流 FCFF（取自 DCF 頁）", "oth": "其他收入（利息等；非 GAAP）", "ebt": "稅前（非 GAAP）", "taxx": "所得稅（非 GAAP）",
       "ni": "淨利（非 GAAP）", "shs": "稀釋股數（M；非 GAAP）", "eps": "EPS（非 GAAP 稀釋，美元）", "gaap_oi": "參考：GAAP 營業利益（近似＝非 GAAP 營業利益−SBC−其他調整）", "fcf_co": "參考：公司口徑自由現金流（FCFF＋SBC＋稅後其他收入－虧損期稅盾）"}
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
            P[R("rev")] = f"={QH('rev', y)}"; P[R("gp")] = f"={QH('gp_n', y)}"; P[R("cogs")] = f"={R('rev')}-{R('gp')}"
            P[R("opex")] = f"={QH('opx_n', y)}"; P[R("oi")] = f"={QH('oi_n', y)}"; P[R("sbc")] = f"={QH('sbc', y)}"
            P[R("ebit")] = f"={R('oi')}-{R('sbc')}"
            P[R("da")] = f"={QH('da', y)}"; P[R("capex")] = f"={QH('capex', y)}"
            P[R("oth")] = f"={QH('oth', y)}"; P[R("ebt")] = f"={QH('ebt_n', y)}"; P[R("taxx")] = f"={QH('tax_n', y)}"; P[R("ni")] = f"={QH('ni_n', y)}"
            P[R("shs")] = f"={QH('sh_n', y)}"; P[R("eps")] = f"={QH('eps_n', y)}"; P[R("gaap_oi")] = f"={QH('oi_g', y)}"
            continue
        n = YEARS.index(y) - 3
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        P[R("cogs")] = f"=Seg!{c}{sr['cogsx']}+Seg!{c}{sr['infc']}+Seg!{c}{sr['ps']}*(1-{I('gm_ps')})"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("opex")] = f"={I('opx_a')}+{I('opx_v')}*{R('rev')}"
        P[R("oi")] = f"={R('gp')}-{R('opex')}"
        P[R("sbc")] = f"=({I('sbc_a')}+{I('sbc_v_B')}*$F{rows['rev']})+{I('sbc_v_'+s)}*({R('rev')}-$F{rows['rev']})"
        P[R("ptx")] = f"={I('ptx_on')}*{I('ptx')}*{R('rev')}"
        P[R("ebit")] = f"={R('oi')}-{R('sbc')}-{R('ptx')}"
        P[R("da")] = f"={R('rev')}*({I('fc_da')}+({I('fc_da_ss')}-{I('fc_da')})*MAX(0,{n}-2)/3)"
        P[R("capex")] = f"={R('rev')}*({I('fc_cx')}+({I('fc_cx_ss')}-{I('fc_cx')})*MAX(0,{n}-2)/3)"
        P[R("oth")] = f"={I('yld')}*{I('cash_v')}"
        P[R("ebt")] = f"={R('oi')}+{R('oth')}"
        P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("shs")] = f"={I('sh_ng')}" if y == "FY2027" else f"={Pv('shs')}*(1+{I('sh_g')})"
        P[R("eps")] = f"={R('ni')}/{R('shs')}"
        P[R("gaap_oi")] = f"={R('oi')}-{R('sbc')}-{I('gaap_adj')}*{R('rev')}"
        P[R("fcf_co")] = f"={R('fcff')}+{R('sbc')}+{R('oth')}*(1-{I('tax')})+MIN({R('ebit')},0)*tax_w"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（非 GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（非 GAAP；US$M，EPS 為美元；情境 B）：FY2024A–FY2026A 實績、FY2027E–FY2032E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {nm: 6 + i for i, nm in enumerate(STD)}
for nm, rw in STR.items(): P.cell(rw, 1, nm)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else f"=Q!B{QR['rev']}/2065.659-1"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('oi')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（非 GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2024" else "未找到"
P[f"A{STR['淨利年增率']+1}"] = "非 GAAP 稅前、稅額與其他收入的歷史值為推算（公司未揭露；見 Q 頁）。FY2024 營收年增率分母為 FY2023 營收 2,065.659（10-K FY2024 損益表）。GAAP 參考列見下。"
# GAAP 參考列
assert STR["營收年增率"] == 7, "In 頁 g_ntm 引用 PL 第 7 列"
GR0 = STR["淨利年增率"] + 3
P.cell(GR0 - 1, 1, "參考：GAAP 與股票薪酬（GAAP 預測為近似，不進估值）").font = BOLD
P.cell(GR0, 1, "GAAP 營業利益（損失）"); P.cell(GR0 + 1, 1, "股票薪酬"); P.cell(GR0 + 2, 1, "GAAP 營業利益率"); P.cell(GR0 + 3, 1, "公司口徑自由現金流（FY2027E 起為模型值）"); P.cell(GR0 + 4, 1, "公司口徑自由現金流率")
for y, c in YC.items():
    P[f"{c}{GR0}"] = f"={c}{b['gaap_oi']}"; P[f"{c}{GR0+1}"] = f"={c}{b['sbc']}"; P[f"{c}{GR0+2}"] = f"={c}{GR0}/{c}{STR['營收']}"
    P[f"{c}{GR0+3}"] = f"={QH('fcf', y)}" if y in HIST else f"={c}{b['fcf_co']}"
    P[f"{c}{GR0+4}"] = f"={c}{GR0+3}/{c}{STR['營收']}"
P.cell(GR0 - 2, 1, None)
SEGROW0 = GR0 + 7
P.cell(SEGROW0 - 1, 1, "分部營收（情境 B；單一營運分部下的固定揭露營收線與命題子列）").font = BOLD
SEGP = {"營收合計（單一營運分部）": "rev", "Product revenue": "prod", "Professional services and other revenue": "ps", "核心平台消耗（命題子列）": "core", "AI 工作負載營收（命題子列）": "air"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = SEGROW0 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        if y in HIST and k in ("core", "air"): P[f"{c}{rw}"] = "未找到"
        elif y in HIST and k == "rev": P[f"{c}{rw}"] = f"={QH('rev', y)}"
        else: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = SEGROW0 + len(SEGP) + 2
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收")
P.cell(CK + 1, 1, "檢查：核心平台消耗＋AI 營收增量 − Product revenue（三情境）")
P.cell(CK + 2, 1, "檢查：分部合計 − 公司揭露合併營收（歷史年度；實績期）")
P.cell(CK + 3, 1, "檢查：營收 − 營業成本 − 毛利（FY2024A–FY2032E）")
for y, c in YC.items():
    P[f"{c}{CK}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['prod']}+Seg!{c}{SR[s]['ps']}-Seg!{c}{SR[s]['rev']})" for s in "ABC") + ")"
    if y in HIST:
        P[f"{c}{CK+1}"] = 0
        P[f"{c}{CK+2}"] = f"=ABS({c}{SPR['Product revenue']}+{c}{SPR['Professional services and other revenue']}-{QH('rev', y)})"
    else:
        P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
        P[f"{c}{CK+2}"] = 0
    P[f"{c}{CK+3}"] = f"=ABS({c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['毛利']})"

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格；tools/fcff_dcf.py）：明確期 FY2027E 剩餘期間～FY2032E（本頁上半，同 v0.2.3）；延伸期 FY2033–FY2037 見明細下方「延伸期」區塊（In 頁 ext_on；＝0 撤回，終值接 FY2032 年底）；永續價值＝NOPAT×(1+g)×(1−g÷RONIC)÷(WACC−g)（ext_on＝1 時用 FY2037 NOPAT，折現年數＋5）；期中折現；評價日＝股價基準日。三情境各算一次。EBIT 已扣股票薪酬（SBC 不加回）。"
Dp["A2"] = "non-GAAP→FCFF 橋接：非 GAAP 營業利益−SBC＝EBIT；EBIT 稅後＋折舊攤銷−資本支出−營運資金增加＝FCFF（遞延收入增加為現金流入，fc_wc 為負值）；公司口徑自由現金流（PL 頁）＝FCFF＋SBC＋稅後其他收入。折舊與資本支出取 PL 頁（FY2027–FY2029 為近期比例，FY2030–FY2032 線性收斂到穩態比例 fc_da_ss／fc_cx_ss）。"
DYR = [2027, 2028, 2029, 2030, 2031, 2032]
DPATHS = []
for s in "ABC":
    pr = PR[s]
    DPATHS.append(dict(name=s, label=f"情境 {s}", rev={y: f"PL!{YC['FY'+str(y)]}{pr['rev']}" for y in DYR}, rev0=f"PL!E{pr['rev']}",
                       ebit={y: f"PL!{YC['FY'+str(y)]}{pr['ebit']}" for y in DYR}, tax={y: "tax_w" for y in DYR},
                       da={y: f"PL!{YC['FY'+str(y)]}{pr['da']}" for y in DYR}, cx={y: f"PL!{YC['FY'+str(y)]}{pr['capex']}" for y in DYR}))
FRAC0 = PX_DAYS_TO_FY27 / 365   # 現價日 → 2027-01-31（FY2027 年底）；讀自 PX_DATE，不寫死
FDR = FD.write_detail(Dp, 4, DPATHS, DYR, FRAC0)
DCOL = FDR["col"]
for s in "ABC":
    pr = PR[s]; D = FDR["paths"][s]
    for y in ("FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"):
        c = YC[y]; dc = DCOL[int(y[2:])]
        P[f"{c}{pr['nopat']}"] = f"=DCF!{dc}{D['nopat']}"; P[f"{c}{pr['dwc']}"] = f"=DCF!{dc}{D['dwc']}"; P[f"{c}{pr['fcff']}"] = f"=DCF!{dc}{D['fcff']}"

FDR_REV0 = {p["name"]: p["rev0"] for p in DPATHS}
# ---- 延伸期區塊（G13b；FY2033–FY2037；讀上方明細既有列，不改 tools/fcff_dcf.py；ext_on 在此切換）
EXC = {y: get_column_letter(3 + i) for i, y in enumerate(range(2027, 2038))}   # C..M；H＝FY2032
EXL = [("yr", "年度"), ("gr", "營收年增率（FY2033 起由 FY2032 線性收斂到永續成長率 g）"), ("rev", "營收"), ("sbcp", "股票薪酬占營收（FY2033 起向 In 頁 sbc_term 線性收斂；sbc_conv＝0 維持 FY2032 占比；sbc_reg＝1 沿公司自身迴歸延伸；sbc_sp＝1 分情境目標）"),
       ("sbc", "股票薪酬金額"), ("ebit", "EBIT＝非 GAAP 營業利益 − 股票薪酬（延伸期：〔FY2032 EBIT 率＋(1−sbc_cash)×(FY2032 占比 − 當年占比)〕× 營收）"), ("ebitm", "EBIT 利益率（＝GAAP 營業利益率的模型口徑；未再扣 gaap_adj）"),
       ("tax", "稅率"), ("nopat", "NOPAT＝EBIT ×（1 − 稅率）"), ("da", "＋折舊攤銷（占營收比率＝FY2032）"), ("cx", "− 資本支出＝營收 × 資本支出占營收（含 fc_cx_d）"), ("cxp", "資本支出占營收（FY2033–FY2037 由 FY2032 比率線性走到 c37；ext_cx＝0 則維持 FY2032 比率）"), ("dap", "折舊攤銷占營收（延伸期＝FY2032）"),
       ("dwc", "− 營運資金增加（fc_wc × 營收增量；負值＝流入）"), ("fcff", "FCFF"), ("t", "折現年數（期中，距評價日；延伸期＝FY2032 ＋ k）"), ("df", "折現因子"),
       ("pv", "現值（FCFF × 評價日後比例 × 折現因子；延伸期比例＝1）"), ("fab", "對照：FCFF（股票薪酬加回）＝FCFF ＋（1 − 稅率）× 股票薪酬"), ("pvab", "對照：加回 FCFF 現值")]
EXR = {}
r_x = FDR["end"] + 1
Dp.cell(r_x, 1, "延伸期 FY2033–FY2037（G13b；ext_on＝1 時進 EV；ext_on＝0 時本區塊只作展示、終值接 FY2032 年底，數字同 v0.2.3）").font = BOLD
r_x += 1
Dp.cell(r_x, 1, "營收年增率線性收斂到永續成長率 g；股票薪酬占營收向 sbc_term 線性收斂（sbc_conv）；non-GAAP 營業利益率鎖在 FY2032 水準（Assumed）；折舊、營運資金沿用 FY2032 比率規則，資本支出占營收由 FY2032 比率線性走到 c37（維持再投資的目標比率；可升可降；In 頁 ext_cx，＝0 維持 FY2032 比率）；稅率沿用模型原有的線性稅規則（NOPAT＝EBIT×(1−稅率)，EBIT 為負也計稅盾，不是工作單括號寫的「EBIT 為負不計稅盾」；情境 C FY2033–FY2034 EBIT 為負，稅盾現值見各情境區塊）；終值公式同明確期（FY2037 NOPAT×(1+g)×(1−g÷RONIC)÷(WACC−g)），折現年數＝原終值折現年數＋5。")
r_x += 2
for s_ in "ABC":
    pr = PR[s_]; D_ = FDR["paths"][s_]; X = {}
    Dp.cell(r_x, 1, f"情境 {s_}：延伸期").font = BOLD
    for cc in range(1, 14): Dp.cell(r_x, cc).fill = PatternFill("solid", fgColor="EDEDED")
    r_x += 1
    for k_, lab_ in EXL:
        X[k_] = r_x; Dp.cell(r_x, 1, lab_); r_x += 1
    SC_ = {}
    for k_, lab_ in (("pvx0", "明確期 FCFF 現值（FY2027–FY2032；同上方明細）"), ("pvext", "延伸期 FCFF 現值（FY2033–FY2037）"), ("tv", "終值（FY2037 年底）＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）"),
                     ("pvtv", "終值現值（折現年數＝原終值折現年數＋5）"), ("evx", "延伸期口徑企業價值 EV＝明確期＋延伸期＋終值現值"), ("ck", "檢查：延伸期 FCFF 各列加總 − FCFF（應為 0）"),
                     ("s_pvext", "採用：延伸期 FCFF 現值（ext_on＝0 時為 0）"), ("s_pvtv", "採用：終值現值（ext_on＝1 用 FY2037 年底終值；0 用原終值）"), ("s_ev", "採用：企業價值 EV（進 Val 頁）"),
                     ("s_val", "採用：每股價值（評價日）＝MAX(0,(EV＋淨現金與投資) ÷ 股數)"), ("s_v12", "採用：每股價值推到目標時點 ×（1＋ke）^t_tgt − 期間股利"), ("s_tvsh", "採用：終值現值占 EV"),
                     ("s_mult", "採用：隱含終值 EV／EBITDA"), ("s_ck", "檢查：採用 EV − 對應口徑 EV（ext_on＝0 對原明細 EV、＝1 對延伸期口徑 EV；應為 0）"),
                     ("ab_pv_x", "股票薪酬加回（對照）：明確期股票薪酬現值（稅前；× 評價日後比例 × 折現因子）"), ("ab_pv_e", "股票薪酬加回（對照）：延伸期股票薪酬現值（稅前）"),
                     ("ab_tv_x", "股票薪酬加回（對照）：終值期股票薪酬現值（接 FY2032；ext_on＝0 用）"), ("ab_tv_e", "股票薪酬加回（對照）：終值期股票薪酬現值（接 FY2037，用收斂後占比；ext_on＝1 用）"),
                     ("ab_s", "採用：股票薪酬加回合計（稅前；Recon 第 7 節與 Val 落差分解用）"),
                     ("c37", "c37＝FY2037 資本支出目標占營收＝d32＋w37＋(g÷RONIC)×MAX(0,NOPAT37)÷營收37"), ("w37", "w37＝FY2037 營運資金淨流入 ÷ 營收37"), ("fn37", "FY2037 FCFF ÷ NOPAT"),
                     ("tvck", "終值一致性：FY2037 FCFF ÷ NOPAT − (1 − g ÷ RONIC)（ext_cx＝1 且 NOPAT 為正時應為 0；ext_cx＝0 照實顯示斷點）"), ("s_ssck", "採用：終值前一年資本支出 ≥ 折舊 ×（1＋g）？（ext_on＝1 看 FY2037，＝0 看 FY2032）"),
                     ("s_tvck", "採用：終值現值占 EV 是否超過 80%（規格第 4 節；超過時在報告標示）"),
                     ("shield", "對照：延伸期負 EBIT 年度若認列稅盾會多出的現值（US$M；規格規定虧損年不認列稅盾，2026-12-30 起未計入 FCFF）")):
        SC_[k_] = r_x; Dp.cell(r_x, 1, lab_); r_x += 1
    X.update(SC_)
    EXR[s_] = X
    r_x += 1
    cH = EXC[2032]
    for y in range(2027, 2038):
        c = EXC[y]; pc = EXC[y - 1] if y > 2027 else None
        k = y - 2032
        w = lambda key, f, fm="#,##0.0": (Dp.__setitem__(f"{c}{X[key]}", f), setattr(Dp[f"{c}{X[key]}"], "number_format", fm))
        w("yr", f"FY{y}E" + ("（延伸期）" if y > 2032 else ""), "@"); Dp[f"{c}{X['yr']}"].font = BOLD
        if y <= 2032:
            ycol = YC["FY" + str(y)]
            w("gr", f"={c}{X['rev']}/{pc}{X['rev']}-1" if pc else f"={c}{X['rev']}/{FDR_REV0[s_]}-1", "0.0%")
            w("rev", f"={c}{D_['rev']}")
            w("sbcp", f"={c}{X['sbc']}/{c}{X['rev']}", "0.0%")
            w("sbc", f"=PL!{ycol}{pr['sbc']}")
            w("ebit", f"={c}{D_['ebit']}"); w("tax", f"={c}{D_['tax']}", "0.0%"); w("nopat", f"={c}{D_['nopat']}")
            w("da", f"={c}{D_['da']}"); w("cx", f"={c}{D_['cx']}"); w("cxp", f"={c}{X['cx']}/{c}{X['rev']}", "0.00%"); w("dap", f"={c}{X['da']}/{c}{X['rev']}", "0.00%"); w("dwc", f"={c}{D_['dwc']}"); w("fcff", f"={c}{D_['fcff']}")
            w("t", f"={c}{FDR['t']}", "0.000"); w("df", f"={c}{D_['df']}", "0.0000"); w("pv", f"={c}{D_['pv']}")
            w("pvab", f"={c}{X['fab']}*{c}{FDR['frac']}*{c}{X['df']}")
        else:
            w("gr", f"=${cH}{X['gr']}+(g_tv-${cH}{X['gr']})*{k}/5", "0.0%")
            w("rev", f"={pc}{X['rev']}*(1+{c}{X['gr']})")
            _tr = IR["sbc_term"]; _term = {"A": f"IF({I('sbc_sp')}=1,{I('sbc_term_A')},{I('sbc_term')})", "B": I("sbc_term"), "C": f"IF({I('sbc_sp')}=1,{I('sbc_term_C')},{I('sbc_term')})"}[s_]
            w("sbcp", f"=IF({I('sbc_reg')}=1,(${cH}{X['sbc']}+{I('sbc_v_' + s_)}*({c}{X['rev']}-${cH}{X['rev']}))/{c}{X['rev']},${cH}{X['sbcp']}-{I('sbc_conv')}*(${cH}{X['sbcp']}-{_term})*{k}/5)", "0.0%")
            w("sbc", f"={c}{X['sbcp']}*{c}{X['rev']}")
            w("ebit", f"=(${cH}{X['ebit']}/${cH}{X['rev']}+(1-{I('sbc_cash')})*(${cH}{X['sbcp']}-{c}{X['sbcp']}))*{c}{X['rev']}")
            w("tax", "=tax_w", "0.0%"); w("nopat", f"={c}{X['ebit']}-MAX(0,{c}{X['ebit']})*{c}{X['tax']}")
            w("dap", f"=${cH}{X['dap']}", "0.00%"); w("da", f"={c}{X['rev']}*{c}{X['dap']}")
            w("cxp", f"=${cH}{X['cxp']}+{I('ext_cx')}*($C{X['c37']}-${cH}{X['cxp']})*{k}/5", "0.00%"); w("cx", f"={c}{X['rev']}*{c}{X['cxp']}"); w("dwc", f"=fc_wc*({c}{X['rev']}-{pc}{X['rev']})")
            w("fcff", f"={c}{X['nopat']}+{c}{X['da']}-{c}{X['cx']}-{c}{X['dwc']}")
            w("t", f"=${cH}{FDR['t']}+{k}", "0.000"); w("df", f"=1/(1+wacc)^{c}{X['t']}", "0.0000"); w("pv", f"={c}{X['fcff']}*{c}{X['df']}")
            w("pvab", f"={c}{X['fab']}*{c}{X['df']}")
        w("ebitm", f"={c}{X['ebit']}/{c}{X['rev']}", "0.0%")
        w("fab", f"={c}{X['fcff']}+(1-tax_w)*{c}{X['sbc']}")
    cI, cM, cC = EXC[2033], EXC[2037], EXC[2027]
    S1 = lambda key, f, fm="#,##0.00": (Dp.__setitem__(f"C{X[key]}", f), setattr(Dp[f"C{X[key]}"], "number_format", fm))
    S1("pvx0", f"=C{D_['pvx']}"); S1("pvext", f"=SUM({cI}{X['pv']}:{cM}{X['pv']})")
    S1("tv", f"={cM}{X['nopat']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)")
    S1("pvtv", f"=C{X['tv']}/(1+wacc)^({FDR['tvt']}+5)")
    S1("evx", f"=C{X['pvx0']}+C{X['pvext']}+C{X['pvtv']}")
    S1("ck", f"=SUM({cI}{X['nopat']}:{cM}{X['nopat']})+SUM({cI}{X['da']}:{cM}{X['da']})-SUM({cI}{X['cx']}:{cM}{X['cx']})-SUM({cI}{X['dwc']}:{cM}{X['dwc']})-SUM({cI}{X['fcff']}:{cM}{X['fcff']})", "0.000000")
    S1("s_pvext", f"=IF({I('ext_on')}=1,C{X['pvext']},0)")
    S1("s_pvtv", f"=IF({I('ext_on')}=1,C{X['pvtv']},C{D_['pvtv']})")
    S1("s_ev", f"=C{D_['pvx']}+C{X['s_pvext']}+C{X['s_pvtv']}")
    S1("s_val", f"=MAX(0,(C{X['s_ev']}+dcf_nc)/sh_v)")
    S1("s_v12", f"=C{X['s_val']}*(1+ke)^t_tgt-dps_tgt")
    S1("s_tvsh", f'=IF(C{X["s_ev"]}<=0,"N/M",C{X["s_pvtv"]}/C{X["s_ev"]})', "0.0%")
    S1("s_tvck", f'=IF(ISNUMBER(C{X["s_tvsh"]}),IF(C{X["s_tvsh"]}>0.8,"超過 80%，需在報告標示","未超過"),"N/M（EV 非正）")', "@")
    S1("s_mult", f"=IF({I('ext_on')}=1,C{X['tv']}/(({cM}{X['ebit']}+{cM}{X['da']})*(1+g_tv)),C{D_['mult']})", "0.0")
    S1("s_ck", f"=C{X['s_ev']}-IF({I('ext_on')}=1,C{X['evx']},C{D_['ev']})", "0.000000")
    S1("ab_pv_x", f"=SUMPRODUCT({cC}{X['sbc']}:{cH}{X['sbc']},{cC}{FDR['frac']}:{cH}{FDR['frac']},{cC}{X['df']}:{cH}{X['df']})")
    S1("ab_pv_e", f"=SUMPRODUCT({cI}{X['sbc']}:{cM}{X['sbc']},{cI}{X['df']}:{cM}{X['df']})")
    S1("ab_tv_x", f"={cH}{X['sbc']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)/(1+wacc)^{FDR['tvt']}")
    S1("ab_tv_e", f"={cM}{X['sbc']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)/(1+wacc)^({FDR['tvt']}+5)")
    S1("ab_s", f"=IF({I('ext_on')}=1,C{X['ab_pv_x']}+C{X['ab_pv_e']}+C{X['ab_tv_e']},C{X['ab_pv_x']}+C{X['ab_tv_x']})")
    S1("w37", f"=-{cM}{X['dwc']}/{cM}{X['rev']}", "0.00%")
    S1("c37", f"=${cH}{X['dap']}+C{X['w37']}+(g_tv/ronic)*MAX(0,{cM}{X['nopat']})/{cM}{X['rev']}", "0.00%")
    S1("fn37", f"=IF({cM}{X['nopat']}>0,{cM}{X['fcff']}/{cM}{X['nopat']},\"n/m\")", "0.000")
    S1("tvck", f"=IF({cM}{X['nopat']}>0,C{X['fn37']}-(1-g_tv/ronic),\"n/m\")", "0.000000")
    S1("s_ssck", f'=IF({I("ext_on")}=1,IF({cM}{X["cx"]}>={cM}{X["da"]}*(1+g_tv),"通過","未通過"),C{D_["ssck"]})', "@")
    S1("shield", f"=SUMPRODUCT(({cI}{X['ebit']}:{cM}{X['ebit']}<0)*{cI}{X['ebit']}:{cM}{X['ebit']}*{cI}{X['df']}:{cM}{X['df']})*(-tax_w)")
    # N/M 覆寫同明確期口徑
for s_ in "ABC":
    for cc in "BCDEFGHIJKLM": Dp.column_dimensions[cc].width = 14

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_use", "gate_res", "rec", "tp_ref", "alt_h", "alt_cur", "alt_one", "alt_ps", "alt_zs", "alt_lo", "alt_hi", "alt_ttm", "alt_dil", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "netcash", "sh", "dps", "sp3", "sumh", "pvx", "pvext", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ntm", "mult", "eqc", "comp12", "sp5", "scenh", "wa", "wb", "wc", "chk_w", "dec_h", "dec_gap", "dec_sbc", "dec_res", "rerate",
         "sp6", "peerh", "pe1", "pe2", "pe3", "pe4", "pe5", "pe6", "pe7", "pe8", "pe_med", "pe_n", "pe_own", "pe_pe", "cu_h", "cu1", "cu2", "cu3", "cu4", "cu5", "cu6", "cu7", "cu8", "cu_med", "cu_own", "cu_db", "cu_pe", "fwd_h", "fwd_ntm", "fwd_cmp", "rmx"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF；EBIT 已扣股票薪酬；明確期至 FY2032，再加延伸期 FY2033–FY2037，In 頁 ext_on＝0 可撤回）與 Comparable（同業現價 P/S 中位×rel_mult×目標時點 TTM 營收）加權；目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "Comparable 主腿＝同業現價中位 P/S（市值÷TTM 營收，與 rel_mult 的 P/S 相對值同為 TTM 口徑）× rel_mult × 目標時點 TTM 營收 ÷ 目標時點基本流通股數；前瞻 P/S（StockAnalysis statistics 頁，期間與 TTM 不一）改為對照列，不進加權目標價。P/E 只作對照（非 GAAP EPS 與 DCF 口徑不同）。")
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
vrow("comp_tp", "Comparable 目標價（情境加權；US$）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
vrow("val_rec", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
gsum = lambda s_: f"Q!$D${QR['fcf']}+SUM(PL!F{PR[s_]['fcf_co']}:I{PR[s_]['fcf_co']})"
vrow("gate", "收支關卡（FY2026–FY2030 公司口徑自由現金流合計，未扣股利因無股利；情境 A／B／C；US$M）", None, f"={gsum('A')}", f"={gsum('B')}", f"={gsum('C')}")
vrow("gate_use", "入不敷出判定用（情境 B 期間合計；US$M）", f"=D{VR['gate']}")
vrow("gate_res", "入不敷出判定", f'=IF(B{VR["gate_use"]}<0,"不通過（入不敷出）","通過")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_use"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
# v0.5 並列結果：方法選擇不同時的加權目標價，數值與評等一律由公式算
_rate = lambda c_: f'=IF({c_}>0.5,"強力買進",IF({c_}>0.25,"買進",IF({c_}>=-0.25,"中立",IF({c_}>=-0.5,"放空","強力放空"))))'
def alt_row(k_, lab_, cmp_):
    r_ = VR[k_]; V.cell(r_, 1, lab_)
    V[f"B{r_}"] = f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*({cmp_})"; V[f"C{r_}"] = f"=B{r_}/B{VR['px']}-1"; V[f"D{r_}"] = _rate(f"C{r_}")
V.cell(VR["alt_h"], 1, "並列結果：換一種做法的加權目標價（欄：目標價、上檔空間、評等；不進主結果）").font = BOLD
alt_row("alt_cur", "對照：相對倍數維持現況（自身 P/S ÷ 同業中位），不回到歷史中位", f"B{VR['comp_tp']}/{I('rel_mult')}*B{VR['cu_own']}/B{VR['cu_med']}")
alt_row("alt_one", "對照：不乘相對倍數（直接用同業中位 P/S）", f"B{VR['comp_tp']}/{I('rel_mult')}")
# 2026-12-24：Zscaler 已宣布由 CrowdStrike 換股收購，移出同業（規格第 5 節第 6 條）。並列「放回 Zscaler」與「七家再拿掉一家」：
# 每一種組合都用共用程式與同一批歷史資料重算自己的相對倍數，只讀共用庫、不寫檔。
def _peer_alts():
    import importlib.util, statistics
    sp = importlib.util.spec_from_file_location("swai_rmh", os.path.join(HERE, "../data/tools/relmult_hist.py"))
    rm = importlib.util.module_from_spec(sp); sp.loader.exec_module(rm); rm.write_csv = lambda R: None
    base = list(PPG["peers"]); ps = dict(PPG["peers"])
    ps["ZS"] = json.load(open(os.path.join(HERE, "../data/relmult_hist/out", _pp.replace("snowflake", "zscaler")), encoding="utf-8"))["companies"]["zscaler"]["own_ps"]
    res = rm.analyse("snowflake_alt", "SNOW", {"all": base, "ZS": base + ["ZS"], **{"x" + k: [q for q in base if q != k] for k in base}})[0]["groups"]
    if abs(res["all"]["geo_base"] - RMJ["geo_base"]) > 1e-9: raise SystemExit("共用庫重算的七家係數與 out/snowflake.json 不同")
    # 每種組合：同業中位倍數；相對倍數公式＝√(PS 讀數 × PSG 歷史中位 × g_ntm ÷ 該組合的同業未來年增中位)，夾在該組合的近 20 季範圍
    gv = {k_[3:].upper(): row_[4] for row_ in INP for k_ in [row_[0]] if k_.startswith("pg_") and k_ != "pg_med"}
    def f(k, q):
        s_, a_ = res[k]["sens"], res[k]["ps_stats"]; m_ = statistics.median([ps[x] for x in q]); g_ = statistics.median([gv[x] for x in q])
        cf = f"MIN({a_['max']!r},MAX({a_['min']!r},SQRT({s_['ps_only']!r}*{res[k]['psg_stats']['median']!r}*g_ntm/MEDIAN({','.join('pg_' + x.lower() for x in q)}))))"
        return m_, cf, m_ * (s_["ps_only"] * res[k]["psg_stats"]["median"] / g_) ** 0.5
    loo = sorted(((k,) + f("x" + k, [q for q in base if q != k]) for k in base), key=lambda x: x[3])
    return f("ZS", base + ["ZS"]), loo[0], loo[-1]
_AZ, _ALO, _AHI = _peer_alts()
_c0 = f"B{VR['comp_tp']}/{I('rel_mult')}/{I('peer_ps')}"
alt_row("alt_ps", "對照：相對倍數只用 P/S 讀數（不與 PSG 平均）", f"B{VR['comp_tp']}/{I('rel_mult')}*{RMJ['sens']['ps_only']!r}")
alt_row("alt_zs", f"對照：放回 Zscaler（併購標的，股價含收購溢價；中位 {_AZ[0]:.2f} 倍，相對倍數照八家重算）", f"{_c0}*{_AZ[0]!r}*{_AZ[1]}")
alt_row("alt_lo", f"對照：七家再拿掉一家，結果最低（拿掉 {_ALO[0]}；中位 {_ALO[1]:.2f} 倍，相對倍數重算）", f"{_c0}*{_ALO[1]!r}*{_ALO[2]}")
alt_row("alt_hi", f"對照：七家再拿掉一家，結果最高（拿掉 {_AHI[0]}；中位 {_AHI[1]:.2f} 倍，相對倍數重算）", f"{_c0}*{_AHI[1]!r}*{_AHI[2]}")
alt_row("alt_ttm", "對照：成長比改用過去四季（前一輪做法）", f"B{VR['comp_tp']}/{I('rel_mult')}*{min(max(RMJ['geo_base'], RMJ['groups']['all']['ps_stats']['min']), RMJ['groups']['all']['ps_stats']['max'])!r}")
alt_row("alt_dil", "對照：同業法除以稀釋股數（前版做法）", f"B{VR['comp_tp']}*{I('sh_out')}*(1+{I('sh_net')})/B{VR['sh']}")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×(ERP＋CRP)；β＝Blume 調整；DCF 摘要區，見下）", "=ke")
vrow("kd", "稅前債務成本（rf＋利差）", "=kd")
vrow("kdat", "稅後債務成本", "=kd_at")
vrow("emkt", "股權市值（US$M；現價×評價股數）", f"={I('px')}*sh_v")
vrow("dmkt", "債務本金＋租賃（US$M）", "=debt_v+lease_v")
vrow("ewt", "股權權重", "=w_e")
vrow("wacc", "WACC", "=wacc")
vrow("ronic", "RONIC（＝WACC＋利差）", "=ronic")
vrow("g", "永續成長率", "=g_tv")
V.cell(VR["ndh"], 1, "淨現金（2026-10-31；US$M；債務為尚未轉換之可轉債本金）" if F_BS else "淨現金（2026-07-31；US$M）").font = BOLD
vrow("cashx", "現金、約當現金與投資", "=cash_v")
vrow("ndebt", "債務（可轉債未轉換時）＋租賃負債", "=debt_v+lease_v")
vrow("netcash", "淨現金（負值＝淨債務）", "=dcf_nc")
vrow("sh", "評價股數（M；流通股＋RSU＋選擇權庫藏股法＋可轉債 if-converted 淨增）", "=sh_v")
vrow("dps", "期間股利（US$/股）", "=dps_tgt")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
vrow("pvx", "明確期 FCFF 現值（US$M；FY2027–FY2032）"); vrow("pvext", "延伸期 FCFF 現值（US$M；FY2033–FY2037；In 頁 ext_on＝0 時為 0）"); vrow("tvpv", "永續價值現值（US$M；ext_on＝1 為 FY2037 年底終值、＝0 為 FY2032 年底終值）"); vrow("ev", "企業價值 EV（US$M）"); vrow("eq", "股權價值（EV＋淨現金；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 目標時點基本流通股數（市值以基本股數計，分母須同口徑）；P/S 為股權口徑，不加淨現金；無非控制權益（Q3 FY27 新聞稿資產負債表無此列，Q3 與前九個月歸屬非控制權益損益為 0），故不扣；原則 G6、G7、G8）").font = BOLD
vrow("ntm", "目標時點 TTM 營收（FY2027 與 FY2028 依日數加權；US$M）"); vrow("mult", "套用 P/S（同業現價中位×rel_mult）"); vrow("eqc", "Comparable 股權價值（US$M）"); vrow("comp12", "Comparable 情境目標價（US$；P/S 已是股權口徑，不加淨現金）")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['comp12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["dec_h"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 US$；目標時點）").font = BOLD
sb = PR["B"]
_DB = FDR["paths"]["B"]
_XB = EXR["B"]
vrow("dec_gap", "Comparable 減 DCF（情境 B）", f"=D{VR['comp12']}-D{VR['dcf12']}")
vrow("dec_sbc", "其中：股票薪酬（DCF 扣除、P/S 未扣；稅後現值加永續價值，推到目標時點；ext_on＝1 含延伸期與收斂後終值期占比）", f"=(1-{I('tax')})*DCF!$C${_XB['ab_s']}/B{VR['sh']}*(1+B{VR['ke']})")
vrow("dec_res", "其餘：槓桿（淨債務）、時點、前瞻期間與倍數水準差（殘差）", f"=B{VR['dec_gap']}-B{VR['dec_sbc']}")
vrow("rerate", "SNOW P/S 調整到同業現價中位數所隱含的價格（現價×同業中位數÷SNOW 自身；US$）", f"=B{VR['px']}*B{VR['cu_med']}/B{VR['cu_own']}")
V.cell(VR["peerh"], 1, "對照：同業前瞻倍數（StockAnalysis statistics；七家，Zscaler 為併購標的，另列不進中位；欄：前瞻 P/S、前瞻 P/E、市值 US$B、日期；不進加權目標價）").font = BOLD
PEERS = [("Datadog（DDOG）", 12.73, 61.83, 66.49, "2026-11-13"), ("MongoDB（MDB）", 7.67, 45.04, 25.20, "2026-11-06（逾期）"), ("Cloudflare（NET）", 29.98, 174.39, 109.60, "2026-11-13"),
         ("CrowdStrike（CRWD）", 22.82, 115.53, 122.72, "頁面未載日期"), ("ServiceNow（NOW）", 5.75, 22.46, 105.84, "2026-11-06（逾期）"), ("Palantir（PLTR）", 33.91, 73.10, 404.77, "2026-11-13"),
         ("Elastic（ESTC）", 4.36, 24.48, 9.04, "2026-11-06（逾期）"), ("Zscaler（ZS；併購標的，不進中位）", 7.98, 39.22, 31.38, "2026-11-13")]
for i, (nm, ps_, pe_, mc, dt) in enumerate(PEERS):
    rw = VR[f"pe{i+1}"]
    V.cell(rw, 1, f"{nm}｜{dt}" + ("；逾期（早於現價日 " + PX_DATE.isoformat() + "；本版未更新）" if F_MKT else ""))
    V.cell(rw, 2, ps_).font = BLUE; V.cell(rw, 3, pe_).font = BLUE; V.cell(rw, 4, mc).font = BLUE
    V.cell(rw, 5, "Verified（第二來源）"); V.cell(rw, 6, "US GAAP；P/S＝市值÷營收，租賃處理不影響分子分母；分母期間：前瞻（見 Recon）")
vrow("pe_med", "同業中位數前瞻 P/S", f"=MEDIAN(B{VR['pe1']}:B{VR['pe7']})", f"=MEDIAN(C{VR['pe1']}:C{VR['pe7']})")
V.cell(VR["pe_med"], 4, "（C 欄＝同業中位數前瞻 P/E，只作對照）")
vrow("pe_n", "家數", f"=COUNT(B{VR['pe1']}:B{VR['pe7']})")
vrow("pe_own", "Snowflake 自身前瞻 P/S（2026-11-13" + ("，逾期；未更新" if F_MKT else "") + "；僅對照）", 14.31, 115.37, 102.56)
V.cell(VR["pe_own"], 5, "C＝前瞻 P/E；D＝市值 US$B；隱含前瞻營收（US$M）見 Recon")
for col in "BCD": V[f"{col}{VR['pe_own']}"].font = BLUE
vrow("pe_pe", "Snowflake 前瞻 P/S 相對同業中位數", f"=B{VR['pe_own']}/B{VR['pe_med']}-1")
# ---- 主腿同業現價 P/S（G7）
V.cell(VR["cu_h"], 1, "主腿同業 P/S（現價日 " + PPJ["as_of"] + "：市值÷最新 TTM 營收；" + str(_NP) + " 家" + ("，CRWD 缺值已排除" if PPG.get("missing") else "") + "；欄：P/S、逾期標示）").font = BOLD
for i_, (tk_, v_) in enumerate(PPG["peers"].items()):
    rw = VR[f"cu{i_+1}"]; st_ = [x for x in PPG["stale"] if x.startswith(tk_ + "(")]
    V.cell(rw, 1, tk_); V.cell(rw, 2, v_).font = BLUE; V.cell(rw, 3, ("逾期：" + st_[0]) if st_ else "價格日 " + PPJ["as_of"]); V.cell(rw, 5, "Derived（" + _pp + "）")
vrow("cu_med", "同業中位 P/S（現價；主腿）", f"=MEDIAN(B{VR['cu1']}:B{VR['cu' + str(_NP)]})")
vrow("cu_own", "Snowflake 自身 P/S（現價；僅對照）", PPS["own_ps"]); V[f"B{VR['cu_own']}"].font = BLUE
vrow("cu_db", "同業中位 P/S（資料庫最近一季 " + PPG["db_last_quarter"]["q"] + "；v0.2 舊值；Sens 對照案）", PPG["db_last_quarter"]["median"]); V[f"B{VR['cu_db']}"].font = BLUE
vrow("cu_pe", "Snowflake P/S 相對同業中位（現價）", f"=B{VR['cu_own']}/B{VR['cu_med']}-1")
V.cell(VR["fwd_h"], 1, "對照列（不進加權目標價）：前瞻 P/S 中位 × rel_mult × NTM 營收（v0.2 口徑；前瞻 P/S 與 rel_mult 的 TTM 口徑不一，只作對照）").font = BOLD
vrow("fwd_ntm", "目標時點 NTM 營收（FY2028 與 FY2029 按剩餘月數加權；US$M）")
vrow("fwd_cmp", "對照：前瞻 P/S 口徑 Comparable 情境目標價（US$）")
# rel_mult 表與 FD 摘要區在 DCF 檢查之後（見下）
# ---- rel_mult：讀共用庫 JSON（工作單 G5 第 1 條；Derived）
RM0 = VR["rmx"] + 1
V.cell(RM0, 1, "相對倍數 rel_mult：讀 software_ai/data/relmult_hist/out/snowflake.json（七家同業，不含 Zscaler；近 20 個財季 PS 相對值與 PSG 相對值；Derived）").font = BOLD
RMROWS = [("ps", "PS 讀數（相對值 20 季中位）", RMG["ps_reading"]), ("psg", "PSG 讀數（PSG 相對值 16 季中位 × 未來 12 個月成長比）", None), ("psgm", "PSG 相對值 16 季中位（未乘成長比）", RMG["psg_stats"]["median"]),
          ("geo", "兩讀數幾何平均（未夾住）", None), ("psmin", "近 20 季相對 P/S 最低", RMG["ps_stats"]["min"]), ("psmax", "近 20 季相對 P/S 最高", RMG["ps_stats"]["max"]), ("use", "採用值＝兩讀數幾何平均，限制在近 20 季最低到最高之間（＝rel_mult 基準）", None), ("low", "sens.low", RMG["sens"]["low"]), ("high", "sens.high", RMG["sens"]["high"]),
          ("div", "兩讀數差距 divergence（> 30% 時須說明成長比）", None), ("gr", "成長比（未來 12 個月：SNOW 本模型情境 B ÷ 同業中位賣方共識）", None), ("grt", "對照：成長比（過去四季；" + RMG["growth_ratio"]["quarter"] + "）", RMG["growth_ratio"]["value"]), ("ttm", "對照：過去四季成長比的兩讀數幾何平均（geo_base；前一輪基準）", RMG["geo_base"])]
RMX = {}
for i_, (k_, lab_, v_) in enumerate(RMROWS):
    rw = RM0 + 1 + i_; RMX[k_] = rw
    V.cell(rw, 1, lab_)
    if v_ is not None: V.cell(rw, 2, v_).font = BLUE
V[f"B{RMX['geo']}"] = f"=SQRT(B{RMX['ps']}*B{RMX['psg']})"
V[f"B{RMX['gr']}"] = "=g_ntm/pg_med"; V[f"B{RMX['psg']}"] = f"=B{RMX['psgm']}*B{RMX['gr']}"; V[f"B{RMX['div']}"] = f"=ABS(B{RMX['ps']}-B{RMX['psg']})/B{RMX['ps']}"
V.cell(RMX["ttm"], 3, "Derived；用本頁讀數重算後與 JSON 的差（應為 0）："); V[f"D{RMX['ttm']}"] = f"=ROUND(SQRT(B{RMX['ps']}*B{RMX['psgm']}*B{RMX['grt']})-B{RMX['ttm']},6)"
V[f"C{RMX['div']}"] = f'=IF(B{RMX["div"]}>0.3,"超過 30%：兩讀數差距來自成長比","未超過 30%")'
RMR = RM0 + 1 + len(RMROWS)
V[f"B{RMX['use']}"] = f"=MIN(MAX(B{RMX['geo']},B{RMX['psmin']}),B{RMX['psmax']})"   # 規格第 5 節第 3 點
RELM_ROW = RMX["use"]
# ---- FD 摘要區（折現率、DCF 彙總）
FS0 = RMR + 3
FDR_SEL = dict(FDR); FDR_SEL["paths"] = {s_: {k_: EXR[s_]["s_" + k_] for k_ in ("ev", "val", "v12", "tvsh", "mult")} | {"pvx": FDR["paths"][s_]["pvx"], "pvtv": EXR[s_]["s_pvtv"]} for s_ in "ABC"}
FS = FD.write_summary(wb, V, FS0, FDR_SEL, ["A", "B", "C"], ["tp_wA", "tp_wB", "tp_wC"], px="px", beta_note="Blume 調整；單一來源")
_r1, _r2 = FS["pvtv"], FS["dcf"]
V.move_range(f"A{_r1}:F{_r2}", rows=1, translate=True)
for _k in list(FS):
    if isinstance(FS[_k], int) and FS[_k] >= _r1: FS[_k] += 1
FS["pvext"] = _r1
wb.defined_names["dcf_nc"] = DefinedName("dcf_nc", attr_text=f"Val!$B${FS['nc']}")
V.cell(_r1, 1, "延伸期 FCFF 現值（FY2033–FY2037；In 頁 ext_on＝0 時為 0）")
for _j, _s in enumerate("ABC"):
    V.cell(_r1, 2 + _j, f"=DCF!$C${EXR[_s]['s_pvext']}").number_format = "#,##0.00"
V.cell(_r1, 5, "延伸期各年 FCFF 現值（DCF 頁延伸期區塊）；EV＝明確期＋延伸期＋終值現值")
V.cell(FS["pvx"], 5, "FY2027–FY2032 明確期 FCFF 現值（DCF 頁）；延伸期 FY2033–FY2037 現值另列於上方 DCF 彙總「延伸期 FCFF 現值」（ext_on＝1）")
V.cell(FS["pvtv"], 5, "終值現值：ext_on＝1 為 FY2037 年底終值（NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g））折到評價日；ext_on＝0 為 FY2032 年底終值")
V.cell(FS["ev"], 5, "EV＝明確期＋延伸期（ext_on＝1）＋終值現值")
V.cell(FS["mult"], 5, "終值 ÷ 終值前一年（ext_on＝1 為 FY2037，否則 FY2032）後一年 EBITDA（EBIT＋折舊）")
fd_ = lambda k, col: f"=DCF!$C${FDR['paths'][col][k]}"
for s_ in "ABC":   # 原則第 56 條：EV ≤ 0 時終值占比顯示 N/M
    D_ = FDR["paths"][s_]
    Dp[f"C{D_['tvsh']}"] = f'=IF({I("ext_on")}=1,"見延伸期區塊（採用口徑）",IF(C{D_["ev"]}<=0,"N/M",C{D_["pvtv"]}/C{D_["ev"]}))'
    Dp[f"C{D_['ck_tv']}"] = f'=IF({I("ext_on")}=1,"見延伸期區塊（採用口徑）",IF(ISNUMBER(C{D_["tvsh"]}),IF(C{D_["tvsh"]}>0.8,"超過 80%，需在報告標示","未超過"),"N/M（EV 非正）"))'
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; D_ = FDR["paths"][s_]
    X_ = EXR[s_]
    V[f"{col}{VR['pvx']}"] = f"=DCF!$C${D_['pvx']}"; V[f"{col}{VR['pvext']}"] = f"=DCF!$C${X_['s_pvext']}"; V[f"{col}{VR['tvpv']}"] = f"=DCF!$C${X_['s_pvtv']}"; V[f"{col}{VR['ev']}"] = f"=DCF!$C${X_['s_ev']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"; V[f"{col}{VR['vps0']}"] = f"=DCF!$C${X_['s_val']}"
    V[f"{col}{VR['dcf12']}"] = f"=DCF!$C${X_['s_v12']}"; V[f"{col}{VR['tvsh']}"] = f"=DCF!$C${X_['s_tvsh']}"
    V[f"{col}{VR['ntm']}"] = f"=((DATE(2027,1,31)-($B${VR['tp_date']}-365))/365)*PL!F{PR[s_]['rev']}+(1-(DATE(2027,1,31)-($B${VR['tp_date']}-365))/365)*PL!G{PR[s_]['rev']}"
    V[f"{col}{VR['fwd_ntm']}"] = f"=((DATE(2028,1,31)-$B${VR['tp_date']})/365)*PL!G{PR[s_]['rev']}+(1-(DATE(2028,1,31)-$B${VR['tp_date']})/365)*PL!H{PR[s_]['rev']}"
    V[f"{col}{VR['fwd_cmp']}"] = f"={col}{VR['fwd_ntm']}*$B${VR['pe_med']}*{I('rel_mult')}/$B${VR['sh']}"
    V[f"{col}{VR['mult']}"] = f"={I('peer_ps')}*{I('rel_mult')}"
    V[f"{col}{VR['eqc']}"] = f"={col}{VR['ntm']}*{col}{VR['mult']}"
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['eqc']}/({I('sh_out')}*(1+{I('sh_net')}))"   # v0.5：目標時點基本股數（規格第 5 節第 1 點）
wb.defined_names["px"] = DefinedName("px", attr_text=f"In!$E${IR['px']}")
for _k in IR:   # 未來 12 個月成長比用到的輸入以名稱引用
    if _k.startswith("pg_") or _k in ("g_ntm", "px_date"): wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${IR[_k]}")

for _row in SH['In'].iter_rows():
    for _c in _row:
        if isinstance(_c.value, str) and "@@" in _c.value:
            _c.value = (_c.value.replace("@@PSMED@@", str(VR["cu_med"])).replace("@@RELM@@", str(RELM_ROW)).replace("@@RELLO@@", str(RMX["low"])).replace("@@RELHI@@", str(RMX["high"])).replace("@@OPXA@@", str(RS["opxa"])).replace("@@OPXV@@", str(RS["opxv"]))
                        .replace("@@SBCA@@", str(RS["sbca2"])).replace("@@SBCV@@", str(RS["sbcv2"])).replace("@@SBCV3@@", str(RS["sbcv"])).replace("@@OPXV6@@", str(RS["opxv6"])))

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對 EBIT 率與營收規模都是線性）；ext_on＝1 時延伸期各年也吃到 EBIT 率平移與營收規模變動，終值年份與折現年數（＋5 年）跟著換，與 Val 頁切換後的結構一致（延伸期資本支出目標 c37 含 NOPAT37，EBIT 率平移也會改延伸期資本支出，已計入）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC 相關案例）。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。EBIT 率是扣除股票薪酬後的口徑。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$M）"),
           ("k_m", "EBIT 率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的 EBIT 率平移（百分點）"), ("m_fy32", "情境 B FY2032E EBIT 率（非 GAAP 營業利益率−SBC 占營收）"), ("m_imp", "現價隱含的 FY2032 EBIT 率"),
           ("ev0", "情境 B 企業價值（US$M）"), ("ev_imp", "現價隱含的企業價值（US$M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("mult_imp", "現價隱含的 EV／目標時點 TTM 營收倍數（情境 B）"), ("mult_peer", "同業現價中位 P/S"), ("ps", "分部加總：不適用（本模型為單一營運分部，Comparable 以前瞻 P/S）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC['FY'+str(y)]}{b_['rev']}*DCF!{DCOL[y]}${FDR['frac']}*DCF!{DCOL[y]}{FDR['paths']['B']['df']}" for y in DYR)
_XB = EXR["B"]
_g_, _ro_, _wa_ = f"Val!B{VR['g']}", f"Val!B{VR['ronic']}", f"Val!B{VR['wacc']}"
_terms_k = "+".join(f"DCF!{EXC[y]}{_XB['rev']}*DCF!{EXC[y]}{_XB['df']}*{y - 2032}/5" for y in range(2033, 2038))
_terms_e = "+".join(f"DCF!{EXC[y]}{_XB['rev']}*DCF!{EXC[y]}{_XB['df']}" for y in range(2033, 2038))
RD[f"B{RV['k_m']}"] = (f"=0.01*(1-tax_w)*IF({I('ext_on')}=1,({terms})+({_terms_e})-{I('ext_cx')}*({_g_}/{_ro_})*({_terms_k})+DCF!{EXC[2037]}{_XB['rev']}*(1+{_g_})*(1-{_g_}/{_ro_})/({_wa_}-{_g_})/(1+{_wa_})^({FDR['tvt']}+5),"
                       f"({terms})+PL!K{b_['rev']}*(1+{_g_})*(1-{_g_}/{_ro_})/({_wa_}-{_g_})/(1+{_wa_})^{FDR['tvt']})")
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{b_['ebit']}/PL!K{b_['rev']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['ev_imp']}/Val!D{VR['ntm']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['cu_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異。"
RCR = {}
G27 = "公司 FY2027 指引（Q3 FY27 新聞稿，2026-12-02；括號內為前一版 Q2 FY27 新聞稿 2026-09-02 的指引）"
rec_rows = [
 ("h1", "1. 合併層：FY2027（情境 B）", None),
 ("prod27", "產品營收（US$M）", (f"=PL!F{SPR['Product revenue']}", 6232, 6232, "未找到", G27 + "：產品營收 6,232（年增 39%；前 6,070）；本模型 Q1–Q3 為實績、Q4 為假設（Assumed，自 Q3 實績起算、季增 5.5%，不向指引收斂；公司 Q4 指引 1,719–1,724 對應季增 2.2–2.5%）；公司 Q3 指引 1,588–1,593 對實績 1,681.7 高出 5.6%，指引偏保守（Interested-party）；共識的產品營收未找到")),
 ("prodq4", "Q4 FY27 產品營收（US$M）", ("=Seg!E13", 1719, 1724, "未找到", G27 + "：Q4 產品營收 1,719–1,724（年增 40–41%）、非 GAAP 營業利益率 15.5%、非 GAAP 稀釋股數 391M；本模型 Q4 為假設（Q3 實績 × 1.055），只作對照，不進基準")),
 ("rev27", "合併營收（US$M）", (f"=PL!F{STR['營收']}", None, None, 6320, "賣方共識 6,320（StockAnalysis／S&P，2026-11-12，47 家，早於 Q3 FY27 實績，已逾期；Interested-party）")),
 ("om27", "非 GAAP 營業利益率", (f"=PL!F{STR['營業利益率']}", 0.15, 0.15, "未找到", G27 + "：15.0%（前 14.5%）；本模型由規模經濟（營業費用固定＋變動拆分，FY2022–FY2027 實績迴歸，Derived）推得，未對指引校準")),
 ("omgap", "FY2027 非 GAAP 營業利益率：本模型相對指引的差距（百分比；合理性關卡門檻 10%）", ("", None, None, "未找到", "＝本模型÷指引−1；絕對值超過 10% 觸發合理性關卡診斷（見 README）")),
 ("prodgap", "FY2027 產品營收：本模型相對指引的差距（百分比；門檻 10%）", ("", None, None, "未找到", "＝本模型÷指引−1；本模型 Q4 為假設，Q1–Q3 為實績；公司指引通常保守")),
 ("gm27", "非 GAAP 產品毛利率", (f"=Seg!F{SR['B']['pgm']}", 0.735, 0.735, "未找到", G27 + "：73.5%（前 74.0%）；Q3 FY27 單季 72.6%；本模型為 U_gm0（依最近四季實績重新校準）與 AI 推論成本的結果（含 AI 稀釋），未向指引收斂")),
 ("fcf27", "公司口徑自由現金流率（調整後）", (f"=PL!F{GR0+4}", 0.23, 0.23, "未找到", G27 + "：調整後自由現金流率 23%（前 23%）；模型口徑為 FCFF＋SBC＋稅後其他收入，已扣雇主薪資稅（公司調整後口徑加回該稅），非同一口徑")),
 ("gaap28", "GAAP 營業利益率 FY2028（公司目標：Q4 FY2028 達 GAAP 獲利，以 0 為對照）", (f"=PL!G{GR0+2}", 0, 0, "未找到", "公司 2026-12-02 法說會重申 Q4 FY2028 達 GAAP 獲利仍在軌道上（Interested-party）；公司目標是單季、且口徑含利息收入，模型是全年營業利益率的近似，兩者不完全可比。模型沒有照公司目標設假設；Q3 FY27 實績 −13%，一年前 −27%")),
 ("sh27", "非 GAAP 稀釋加權股數（M）", (f"={I('sh_ng')}", 383, 383, "未找到", G27 + "：383M（前 380M；含可轉債 if-converted，Q4 指引 391M）；本模型直接採用指引（Interested-party）")),
 ("h2", "2. 共識（EPS 為非 GAAP；口徑相同）", None),
 ("eps27", "FY2027 非 GAAP EPS（US$）", (f"=PL!F{STR['EPS（非 GAAP 稀釋，美元）']}", None, None, 2.23, "賣方平均 2.23（區間 2.07–2.56；2026-11-12，早於 Q3 FY27 實績，已逾期；Interested-party）")),
 ("rev28", "FY2028 營收（US$M）", (f"=PL!G{STR['營收']}", None, None, 8160, "賣方平均 8,160（頁面摘要欄，早於 Q3 FY27 實績，已逾期；Interested-party）")),
 ("eps28", "FY2028 非 GAAP EPS（US$）", (f"=PL!G{STR['EPS（非 GAAP 稀釋，美元）']}", None, None, 3.06, "賣方平均 3.06（早於 Q3 FY27 實績，已逾期；Interested-party）")),
 ("tp", "賣方平均目標價與本模型加權目標價（US$）", (f"=Val!B{VR['tp']}", None, None, 434.09, "StockAnalysis 51 家平均 434.09、中位 447、區間 280–540（2026-11-12）；MarketBeat 41 家 414.24（2026-11-16 讀取）；共識早於 Q3 FY27 實績與現價日（2026-12-02），已逾期、未更新；本模型加權目標價見左（Interested-party 共識）")),
 ("fwdps", "SNOW 前瞻 P/S 隱含的前瞻營收（US$M；市值÷前瞻 P/S）", (f"=Val!D{VR['pe_own']}*1000/Val!B{VR['pe_own']}", None, None, "未找到", "約 7.2B，介於 FY2027 與 FY2028 共識營收之間，故同業前瞻 P/S 的期間約為 NTM 附近；各同業的前瞻期間未逐一反推")),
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
Rc[f"B{RCR['omgap']}"] = f"=B{RCR['om27']}/C{RCR['om27']}-1"; Rc[f"B{RCR['prodgap']}"] = f"=B{RCR['prod27']}/C{RCR['prod27']}-1"
KREQ = os.path.join(HERE, "data/kreq_v06.json")
if os.path.exists(KREQ):
    for n_, kq in enumerate(json.load(open(KREQ, encoding="utf-8"))):
        RCR["kreq" if n_ == 0 else "kreq2"] = r
        Rc.cell(r, 1, "反解（整本重算）：" + kq["label"] + " 為多少時，加權目標價＝現價")
        Rc.cell(r, 2, kq["base"]); Rc.cell(r, 5, kq["req"]); Rc.cell(r, 6, kq["note"])
        r += 1
Rc.cell(r + 1, 1, "3. 同業日期與口徑").font = BOLD
Rc.cell(r + 2, 1, "主腿同業 P/S 讀 " + _pp + "（現價日 " + PPJ["as_of"] + " 市值÷TTM 營收；" + str(_NP) + " 家" + ("，逾期 " + str(PPG["n_stale"]) + " 家" if PPG.get("n_stale") else "，無逾期") + "）；前瞻 P/S（StockAnalysis statistics 頁，價格日 2026-11-13／11-06，早於現價日，已逾期、本版未更新）只作對照列，不進加權目標價。")
Rc.cell(r + 3, 1, "4. Q3 FY27 實績（截至 2026-10-31）已於 2026-12-02 美股收盤後公布（8-K 附件 99.1），v0.3 已滾入損益（營收錨點、LTM 迴歸、毛利率校準）與資產負債表（現金、可轉債）；v0.4 再以 Q3 FY27 10-Q 更新封面股數、RSU、選擇權、可轉債本金與策略投資；v0.5 依 Q3 實績與公司指引更新 FY2028 核心成長、毛利率、營運資金與股票薪酬。")
Rc.cell(r + 6, 1, "6. 合理性關卡（工作單 G3 第 4 條）：觸發條件 DCF 目標價低於現價 25% 或高於 4 倍；任一情境企業價值為負；評等為強力放空或強力買進；FY2027 營收或營業利益率與指引差距超過 10%").font = BOLD
RCR["g_dcf"] = r + 7; RCR["g_ev"] = r + 8; RCR["g_rec"] = r + 9; RCR["g_gap"] = r + 10; RCR["g_n"] = r + 11
Rc.cell(r + 7, 1, "DCF 目標價÷現價（觸發：低於 25% 或高於 400%）"); Rc[f"B{r+7}"] = f"=Val!B{VR['dcf_tp']}/Val!B{VR['px']}"; Rc[f"C{r+7}"] = f"=IF(OR(B{r+7}<0.25,B{r+7}>4),1,0)"
Rc.cell(r + 8, 1, "三情境企業價值最小值（US$M；觸發：為負）"); Rc[f"B{r+8}"] = f"=MIN(Val!C{VR['ev']}:E{VR['ev']})"; Rc[f"C{r+8}"] = f"=IF(B{r+8}<0,1,0)"
Rc.cell(r + 9, 1, "估值評等（觸發：強力放空或強力買進）"); Rc[f"B{r+9}"] = f"=Val!B{VR['val_rec']}"; Rc[f"C{r+9}"] = f'=IF(OR(B{r+9}="強力放空",B{r+9}="強力買進"),1,0)'
Rc.cell(r + 10, 1, "FY2027 營收與營業利益率相對指引差距之絕對值較大者（觸發：超過 10%）"); Rc[f"B{r+10}"] = f"=MAX(ABS(B{RCR['prodgap']}),ABS(B{RCR['omgap']}))"; Rc[f"C{r+10}"] = f"=IF(B{r+10}>0.1,1,0)"
Rc.cell(r + 11, 1, "觸發數（0–4；C 欄為各項是否觸發）"); Rc[f"B{r+11}"] = f"=SUM(C{r+7}:C{r+10})"
Rc.cell(r + 5, 1, "5. 未找到：AI 營收占比（公司只稱 meaningful step-up）、AI 專屬毛利率、2027 年票據購回對應 capped call 的結清情形、第二來源 Beta、FY2029 以後公司長期目標、共識的產品營收（含 Q3 後更新的共識）。")

# ---- 7. DCF（股票薪酬加回）對照讀數（工作單 G5 第 3 條；只作對照，不進加權目標價）
rb = RCR["g_n"] + 2
RCR["sb_h"] = rb
Rc.cell(rb, 1, "7. DCF（股票薪酬加回）對照讀數：EBIT 改為非 GAAP 營業利益（SBC 不扣），其餘同標準 DCF；只作對照，不進加權目標價").font = BOLD
RCR["sb_v0"], RCR["sb_v12"], RCR["sb_w"], RCR["sb_d"] = rb + 1, rb + 2, rb + 3, rb + 4
Rc.cell(rb + 1, 1, "每股價值（評價日；SBC 加回；US$）"); Rc.cell(rb + 2, 1, "DCF 情境目標價（12 個月後；SBC 加回；US$）")
Rc.cell(rb + 3, 1, "DCF 目標價（情境加權；SBC 加回；US$）"); Rc.cell(rb + 4, 1, "相對標準 DCF 目標價的差（US$）")
for si_, s_ in enumerate("ABC"):
    col_ = "BCD"[si_]; pr_ = PR[s_]; Dd = FDR["paths"][s_]
    Rc[f"{col_}{rb+1}"] = f"=MAX(0,DCF!$C${EXR[s_]['s_val']}+(1-tax_w)*DCF!$C${EXR[s_]['ab_s']}/sh_v)"
    Rc[f"{col_}{rb+2}"] = f"={col_}{rb+1}*(1+ke)^t_tgt-dps_tgt"
Rc[f"B{rb+3}"] = f"={I('tp_wA')}*B{rb+2}+{I('tp_wB')}*C{rb+2}+{I('tp_wC')}*D{rb+2}"
Rc[f"B{rb+4}"] = f"=B{rb+3}-Val!B{VR['dcf_tp']}"
RCR["sb_tp"], RCR["sb_rec"] = rb + 5, rb + 6
Rc.cell(rb + 5, 1, "加權目標價（股票薪酬加回對照；＝DCF 權重 × 加回 DCF 目標價 ＋（1 − DCF 權重）× Comparable 目標價；US$）")
Rc[f"B{rb+5}"] = f"={I('w_dcf')}*B{rb+3}+(1-{I('w_dcf')})*Val!B{VR['comp_tp']}"
Rc.cell(rb + 6, 1, "估值評等（股票薪酬加回對照；只看上檔空間；不進投資建議）")
Rc[f"B{rb+6}"] = f'=IF(B{rb+5}/Val!B{VR["px"]}-1>0.5,"強力買進",IF(B{rb+5}/Val!B{VR["px"]}-1>0.25,"買進",IF(B{rb+5}/Val!B{VR["px"]}-1>=-0.25,"中立",IF(B{rb+5}/Val!B{VR["px"]}-1>=-0.5,"放空","強力放空"))))'
Rc.cell(rb + 1, 6, "每股價值＝標準 DCF 每股價值＋(1−稅率)×(SBC 現值＋SBC 永續價值現值)÷股數；ext_on＝1 時延伸期與終值期用收斂後的 SBC 占營收（與費用口徑一致；明細見 DCF 頁延伸期區塊）；SBC 費用化是標準規格，加回讀數等於假設 SBC 無經濟成本（上界）")
for j_, h_ in enumerate(["情境 A", "情境 B", "情境 C"], 2): Rc.cell(rb, j_, h_).font = BOLD

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon）本模型不適用（軟體公司向模型商購買推論，不持有算力）。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"snowflake-v{VER}-{fp}"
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
SENS_R = {}
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); SENS_R.setdefault((case["key"], case["side"]) if (case["key"], case["side"]) not in SENS_R else (case["key"] + "|2", case["side"]), rr); rr += 1
    Se.cell(rr, 1, "股票薪酬加回（對照；公式讀 Recon 第 7 節，非整本重算；不進加權目標價）"); Se.cell(rr, 2, "EBIT 不扣股票薪酬（延伸期與終值期用收斂後占比）"); Se.cell(rr, 3, "對照")
    Se.cell(rr, 4, f"=Recon!B{RCR['sb_tp']}"); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, "sbc_ab"); Se.cell(rr, 7, f"=Recon!B{RCR['sb_w']}"); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, f"=Recon!B{RCR['sb_rec']}")
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；IF_HoldEcon（Tokenomics 持有成本）不適用。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_PriceFresh／Cached／Out／TaskSucc／FullCost（Luna、Terra、Sol、Astra）、IF_TaskTokFresh／Cached／Dec（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", "software_ai/snowflake/data/research_snowflake.md、facts_snowflake.csv"),
            ("公司申報", "Snowflake 8-K 附件 99.1（Q3 FY27 2026-12-02；Q2 FY27 2026-09-02；Q1 FY27 2026-05-27；Q4 FY26 2026-02-25；Q3 FY26 2025-12）；8-K 附件 99.2 可轉債定價（2026-09-28）；10-K FY2026；10-Q Q2 FY27、Q3 FY27"),
            ("同業倍數與股價", "主腿：software_ai/data/relmult_hist/out/" + _pp + "（價格日 " + PPJ["as_of"] + "）；現價、rf：software_ai/data/px/closes_" + PX.DATE + ".csv、market_params_" + PX.DATE + ".json；對照用前瞻 P/S 與共識：StockAnalysis（2026-11-06／11-13／11-12，逾期，未更新）"),
            ("本版事前驗證", "未做（專案負責人 2026-11-16 23:27）")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = f"Snowflake 個股模型 v{VER}｜資料截止 2026-12-24（最新已公布季 Q3 FY27，截至 2026-10-31，8-K 與 10-Q）｜成品日 {VDATE}｜股價基準日 {PX_DATE.isoformat()}｜build_id {BUILD_ID}｜本版未做事前驗證"
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
SB = SR["B"]
Rm["A3"] = ('="命題：AI 進入按用量計價的資料平台後，產品營收＝核心平台消耗＋AI 工作負載；AI 淨效果＝AI 營收增量−核心被替代的侵蝕−推論成本。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!K' + str(SB["net"]) + '/1000,"0.0")&" 十億美元（AI 營收 "&TEXT(Seg!K' + str(SB["air"]) + '/1000,"0.0")&" − 核心侵蝕 "&TEXT(Seg!K' + str(SB["eros"]) + '/1000,"0.0")&" − 推論成本 "&TEXT(Seg!K' + str(SB["infc"]) + '/1000,"0.0")&"），AI 營收占產品營收 "&TEXT(Seg!K' + str(SB["aish"]) + ',"0%")&"。"')
Rm["A4"] = "命題的可證偽指標：扣除價格因素後的用量成長（工作負載乘數）、AI 功能消耗的 credit 占比、產品毛利率是否因 AI 轉售而下降；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在 AI 工作負載與被替代落在情境 A 到 C 區間、推論成本取 Tokenomics 市場價的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）；估值評等 "&{VB("val_rec")}&"；收支關卡（FY2026–FY2030 公司口徑自由現金流合計 "&TEXT({VB("gate_use")},"#,##0")&" 百萬美元）"&{VB("gate_res")}')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 兩者相差 "&TEXT({VB("dec_gap")},"0.00")&" 美元，其中股票薪酬約 "&TEXT({VB("dec_sbc")},"0.00")&"、其餘（槓桿、時點與倍數）約 "&TEXT({VB("dec_res")},"0.00")&" 美元；同業現價中位 P/S "&TEXT({VB("cu_med")},"0.0")&" 倍，SNOW 自身 "&TEXT({VB("cu_own")},"0.0")&" 倍（"&IF({VB("cu_pe")}>0,"高於","低於")&"中位數 "&TEXT(ABS({VB("cu_pe")}),"0%")&"），調整到中位數隱含價格 "&TEXT({VB("rerate")},"0.00")&" 美元。"')
Rm["A7"] = (f'="二、情境 B FY2027 產品營收 "&TEXT(PL!F{SPR["Product revenue"]}/1000,"0.00")&" 十億美元，"&IF(PL!F{SPR["Product revenue"]}>Recon!C{RCR["prod27"]},"高於","低於")&"公司指引 "&TEXT(Recon!C{RCR["prod27"]}/1000,"0.00")&" 十億美元；非 GAAP 營業利益率 "&TEXT(PL!F{STR["營業利益率"]},"0.0%")&"，"&IF(PL!F{STR["營業利益率"]}>Recon!C{RCR["om27"]},"高於","低於")&"公司指引 "&TEXT(Recon!C{RCR["om27"]},"0.0%")&"（營業費用與股票薪酬依 FY2022–FY2027 實績迴歸的固定＋變動拆分推得，未對指引校準；差距見 Recon）。"')
Rm["A8"] = (f'="三、情境 B FY2032 推論成本（市場價）占產品營業成本 "&TEXT(Seg!K{SB["infc"]}/(Seg!K{SB["infc"]}+Seg!K{SB["cogsx"]}),"0%")&"，產品毛利率由 FY2027 的 "&TEXT(Seg!F{SB["pgm"]},"0.0%")&" 變為 "&TEXT(Seg!K{SB["pgm"]},"0.0%")&"；以全成本計的推論成本僅 "&TEXT(Seg!K{SB["inf_full"]}/1000,"0.0")&" 十億美元（對照用）。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 EBIT 率（扣股票薪酬）"&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 美元；分化來自 AI 工作負載、被替代、轉售加成與股票薪酬占比。"')
Rm["A11"] = (f'="評等最弱的一環：FY2028 核心消耗年增 "&TEXT({I("g_b28")},"0%")&" 是假設，不是公司數據，公司要到 2027-02 下旬才給 FY2028 指引；兩種方法方向相反（現金流折現 "&TEXT({VB("dcf_tp")}/{VB("px")}-1,"0%")&"、同業比較 "&TEXT({VB("comp_tp")}/{VB("px")}-1,"0%")&"），評等是兩者的平均。離放空界線（目標價低於現價 25%）"&TEXT(({VB("up")}+0.25)*100,"0.0")&" 個百分點，把握低。相對倍數維持現況時加權目標價 "&TEXT({VB("alt_cur")},"0.00")&" 美元、評等"&{VB("alt_cur","D")}&"；不乘相對倍數時 "&TEXT({VB("alt_one")},"0.00")&" 美元、評等"&{VB("alt_one","D")}&"。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Snowflake："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "單一營運分部（10-K）；營收列取公司固定揭露的 Product revenue 與 Professional services and other revenue；AI 營收不單列（未找到），核心與 AI 為本模型拆分（Assumed）。"
Rm["A16"] = "損益表為非 GAAP 口徑（公司與賣方共識口徑）；DCF 的 EBIT 扣除股票薪酬，GAAP 營業利益與 EPS 為參考列。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照，不自行估 token 價格；未來價格路徑待 AI供應鏈 登錄，以 Assumed 區間作敏感度。"
Rm["A18"] = "未做事項：事前驗證（專案負責人 指示本版跳過）。不適用：三層基準協調（Coord、C0、兩讀數）：非 Siliconomics 覆蓋；Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：Snowflake 不自建算力，推論成本為向模型商購買。"
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤（讀 software_ai/data/px/closes_{PX.DATE}.csv；Q3 FY27 財報 2026-12-02 盤後公布，2026-12-03 起的收盤價已反映）；無風險利率 "&TEXT(rf,"0.00%")&"（讀 market_params_{PX.DATE}.json：CBOE 10 年期殖利率指數 ^TNX 收盤，日期 {PXRF["date"]}，{PXRF["tag"]}）；同業現價 P/S 價格日 {PPJ["as_of"]}（{_NP} 家，逾期 {PPG["n_stale"]} 家；讀 {_pp}）；對照用前瞻 P/S 與賣方共識為 2026-11-06 至 11-13，已逾期、本版未更新。"')
Rm["A22"] = "主要失效條件（可觀察）。會讓評等往放空走：FY2028 產品營收年增低於約 33%（模型為 35%；公司指引通常保守，要看季增步調）；非 GAAP 產品毛利率再低於 Q3 的 72.6%；淨營收留存率跌破 120%（Q3 為 129%）。會讓目標價往上走：每季季增維持 9% 以上（對應 FY2028 年增約 41%）；GAAP 營業利益率照公司目標在 Q4 FY2028 轉正。已觸發：RPO 年增低於 25%（Q3 為 21%）、產品毛利率跌破 74%（Q3 單季 72.6%，模型已改用公司下修後的指引）；RPO 不是模型的營收輸入，此觸發沒有改任何輸入。下一個重判點：Q4 FY27 財報（2027-02 下旬）。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("核心消耗被模型直讀資料或開放格式替代", "是", "U_e32 三情境", "淨營收留存率、儲存與運算 credit 成長"), ("AI 推論成本侵蝕產品毛利", "是", "Tokenomics 市場價×呼叫數", "產品毛利率、第三方雲端費用占產品營業成本"),
         ("股票薪酬與稀釋", "是", "DCF 扣 SBC（現金流量表口徑）與雇主薪資稅 ptx（In 頁 ptx_on 可撤回）；sbc_v 三情境（變動部分）、sbc_a（固定部分）；延伸期占比向 sbc_term 收斂（類比，In 頁 ext_on、sbc_conv 可撤回）", "SBC 占營收、稀釋股數"), ("同業倍數與大盤評價", "部分", "Comparable 倍數 rel_mult（共用庫 geo_base）與同業中位 P/S", "同業前瞻 P/S"), ("併購（Observe、Natoma）與整合", "否", "營收錨點已含 Observe", "產品營收指引含併購貢獻"), ("財務長更換（8-K，2026-12-02 申報，accession 0001628280-26-076732）：由內部人選接任", "否", "無法量化；GAAP 獲利目標與長期利潤率目標由前任財務長任內提出，新任是否維持待確認", "Q4 FY27 法說會是否重申 Q4 FY2028 GAAP 獲利目標")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(32, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "q3p（實績）、q4g、U_w26、U_w32_A／B／C、U_e26、U_e32_A／B／C、U_j26、U_j32、U_mk_A／B／C、g_px、g_tok、ovh、U_tier、g_b28、g_b32", "基準消耗、AI 營收、核心侵蝕、推論成本、AI 淨效果", "基準消耗×(1＋w−e)＋轉售營收 → 產品營收；呼叫數×每次成本 → 推論成本"),
      ("PL", "U_gm0、gm_dr、opx_a、opx_v、sbc_a、sbc_v_A／B／C、ptx_on、ptx、fc_da、fc_cx、fc_wc、tax、yld", "毛利、非 GAAP 營業利益、EBIT、FCFF、EPS", "營收 − 成本 − 費用 → 非 GAAP 營業利益 → 扣 SBC 與雇主薪資稅 → NOPAT → FCFF"),
      ("Val", "rf、beta_1、erp、kd_sp、g_tv、ronic_sp、w_dcf、rel_mult、rsu、opt_n、cvOld_px、cvN29_px、cvN31_px、ptx", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業現價 P/S 中位 × rel_mult × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.1（2026-11-16）首版；v0.1.1（2026-11-17）依工作單 G3 修正：規模經濟延伸、DCF 改接 tools/fcff_dcf.py、rel_mult 自算、補讀 RSU／選擇權／可轉債、合理性關卡診斷；v0.2（2026-11-17）依工作單 G5：rel_mult 改讀共用庫 relmult_hist JSON（geo_base）、無風險利率統一為 FRED DGS10 5.10%、並列股票薪酬加回 DCF 對照讀數；未做事前驗證。；v0.2.2（2026-11-17）依工作單 G8：只改文字（個人情境用語中性化），數字不變；查 10-Q（截至 2026-07-31）無非控制權益，P/S 主腿與 DCF 股權橋不扣；v0.2.3（2026-11-24）依工作單 G8、G9：只改文字（檔內去人名，決策者寫專案負責人）；列標籤維持 Comparable（主腿口徑為 P/S），與同批模型及地圖擷取一致；數值逐格與 v0.2.2 相同"
Rm["A40"] = "合理性關卡診斷（工作單 G3 第 4 條；觸發條件與當期判定見 Recon 第 6 節；診斷全文見 README.md）"
Rm["A41"] = (f'="觸發數 "&TEXT(Recon!B{RCR["g_n"]},"0")&"／4：DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元為現價 "&TEXT(Recon!B{RCR["g_dcf"]},"0%")&"；情境 C 企業價值 "&TEXT(Val!E{VR["ev"]},"#,##0")&" 百萬美元；評等 "&{VB("val_rec")}&"；FY2027 營收與營業利益率相對指引差距 "&TEXT(Recon!B{RCR["prodgap"]},"0.0%")&"／"&TEXT(Recon!B{RCR["omgap"]},"0.0%")&"。"')
Rm["A42"] = "診斷：這不是計算錯誤。FCFF 營運資金符號（遞延收入增加為流入）、股數（RSU、選擇權、可轉債）、折舊攤銷（排除已被非 GAAP 排除的無形資產攤銷）、WACC 與終值公式已逐項核對；低 DCF 來自輸入：營業費用與股票薪酬的規模經濟只取自實績迴歸（不預設槓桿）、AI 推論使毛利率下降，使 FY2032 的 EBIT（扣股票薪酬）率僅個位數；現價隱含的 EBIT 率見 RevDCF。判斷屬經濟判斷：DCF 對股票薪酬與規模經濟的路徑高度敏感，Comparable 則由同業倍數與 rel_mult 決定，兩者落差分解見 Val。"


# ---- G13b：README 文字（公式組字；Excel 文字常值每段 ≤255 字，故分段）
def tf(*parts):
    out = []
    for p_ in parts:
        if isinstance(p_, str):
            for i_ in range(0, len(p_), 120): out.append('"' + p_[i_:i_ + 120].replace('"', '""') + '"')
        elif p_[0] == "raw": out.append(p_[1])
        else: out.append(f'TEXT({p_[0]},"{p_[1]}")')
    return "=" + "&".join(out)
SR_ = lambda key, side, col: (f"Sens!{col}{SENS_R[(key, side)]}" if (key, side) in SENS_R else "0")
XB_ = EXR["B"]
DX = lambda key, y: f"DCF!{EXC[y]}{XB_[key]}"
XA_, XC_ = EXR["A"], EXR["C"]
DXs = lambda sc, key, y: f"DCF!{EXC[y]}{EXR[sc][key]}"
CX_ = lambda key: f"DCF!$C${XB_[key]}"
Rm["A19"] = tf("G13b 延伸期與股票薪酬收斂（v0.2.4 起，本版沿用；專案負責人 2026-12-02 決定，工作單 G13、G13b）：DCF 在 FY2032 後加 5 年延伸期（FY2033–FY2037），營收年增線性收斂到永續成長率，終值改接 FY2037 年底；FY2033 起股票薪酬占營收向成熟同業區間 8%–15% 的中點 ",
               (I("sbc_term"), "0.0%"), " 線性收斂（Analogy；區間類比不是點估計），股票薪酬維持費用化。情境 B：FY2032 營收年增 ", (DX("gr", 2032), "0.0%"), "、股票薪酬占營收 ", (DX("sbcp", 2032), "0.0%"), "、EBIT（GAAP 營業利益的模型口徑）率 ", (DX("ebitm", 2032), "0.0%"),
               "；FY2037 為 ", (DX("gr", 2037), "0.0%"), "、", (DX("sbcp", 2037), "0.0%"), "、", (DX("ebitm", 2037), "0.0%"), "；永續價值占 EV ", (f"Val!D{VR['tvsh']}", "0%"),
               "。資本支出：延伸期占營收由 FY2032 的 ", (DX("cxp", 2032), "0.00%"), " 線性走到 FY2037 的 ", (DX("cxp", 2037), "0.00%"), "（c37＝折舊占營收＋營運資金淨流入占營收＋(g÷RONIC)×NOPAT÷營收，可升可降），使 FY2037 FCFF ÷ NOPAT＝", (CX_("fn37"), "0.000"), "（＝1−g÷RONIC，與終值公式隱含的再投資率一致，終值前後無斷點）；c37 是使 FY2037 淨再投資對齊終值隱含再投資率的平衡項，不是資本支出強度的預測：上升主要是吸收營運資金淨流入（w37＝", (CX_("w37"), "0.00%"), "）；相對 ext_cx＝0（資本支出維持 FY2032 比率）的影響：DCF 目標價 ", (f'Val!B{VR["dcf_tp"]}-{SR_("ext_cx", "低", "G")}', "+0.00;-0.00"), "、加權目標價 ", (f'Val!B{VR["tp"]}-{SR_("ext_cx", "低", "D")}', "+0.00;-0.00"), "（ext_cx＝0 時 DCF ", (SR_("ext_cx", "低", "G"), "0.00"),
               "）。DCF 目標價（加權目標價）讀數，美元，市場輸入與財報為本版的值：撤回延伸期（ext_on＝0）", (SR_("ext_on", "低", "G"), "0.00"), "（", (SR_("ext_on", "低", "D"), "0.00"), "）→只加延伸期（sbc_conv＝0、ext_cx＝0）", (SR_("sbc_conv|2", "低", "G"), "0.00"), "（", (SR_("sbc_conv|2", "低", "D"), "0.00"), "）→加資本支出規則（sbc_conv＝0、ext_cx＝1）", (SR_("sbc_conv", "低", "G"), "0.00"), "（", (SR_("sbc_conv", "低", "D"), "0.00"),
               "）→基準（收斂到 ", (I("sbc_term"), "0.0%"), "）", (f"Val!B{VR['dcf_tp']}", "0.00"), "（", (f"Val!B{VR['tp']}", "0.00"), "）；sbc_term 取 15%／8% 時 DCF 目標價 ", (SR_("sbc_term", "高", "G"), "0.00"), "／", (SR_("sbc_term", "低", "G"), "0.00"),
               "；占比下降部分一半改發現金薪酬（sbc_cash＝0.5）", (SR_("sbc_cash", "高", "G"), "0.00"),
               "；公司自身迴歸延伸、不向同業收斂（sbc_reg＝1）DCF ", (SR_("sbc_reg", "高", "G"), "0.00"), "（加權 ", (SR_("sbc_reg", "高", "D"), "0.00"), "）；三情境分別收斂到 8%／11.5%／15%（sbc_sp＝1）DCF ", (SR_("sbc_sp", "高", "G"), "0.00"), "（加權 ", (SR_("sbc_sp", "高", "D"), "0.00"),
               "）。邊界：收斂的類比只有 2 家（Adobe、HubSpot）；本公司自身股票薪酬占營收 FY2022–FY2026 逐年下降（49.6%、41.7%、41.6%、40.8%、34.2%，近四季 28.0%），明確期已依迴歸外推，FY2033 起再降到同業區間是外推、沒有公司自身證據；三情境共用同一收斂目標會壓縮情境差異（見 sbc_sp 讀數）；延伸期 non-GAAP 營業利益率持平於 FY2032 水準是 Assumed。",
               "基準下股票薪酬金額在延伸期絕對下降：情境 C 由 FY2032 ", (DXs("C", "sbc", 2032), "#,##0"), " 降到 FY2037 ", (DXs("C", "sbc", 2037), "#,##0"), " 百萬美元（同期營收增 ", (f'DCF!{EXC[2037]}{XC_["rev"]}/DCF!{EXC[2032]}{XC_["rev"]}-1', "0%"), "），情境 B 峰值 ", (f'MAX(DCF!{EXC[2032]}{XB_["sbc"]}:{EXC[2037]}{XB_["sbc"]})', "#,##0"), " 後降到 ", (DX("sbc", 2037), "#,##0"),
               "；前提是 sbc_cash＝0（員工人數增加卻少發股票、也沒改發現金，沒有證據）。撤回方法：In 頁 ext_on＝0（回到 v0.2.3）、sbc_conv＝0（只加延伸期）、ext_cx＝0（資本支出維持 FY2032 比率）。")
Rm["A43"] = tf("已知限制與揭露（G13b 核對後）：(1) 虧損年度不認列稅盾（NOPAT＝EBIT−MAX(0,EBIT)×稅率；個股DCF標準規格 v1.1，2026-12-30 起改用，之前多認列了稅盾）；情境 C 的 FY2033、FY2034 EBIT 為 ", (DXs("C", "ebit", 2033), "#,##0"), "、", (DXs("C", "ebit", 2034), "#,##0"),
               " 百萬美元，未認列的稅盾現值 ", (f"DCF!$C${XC_['shield']}", "0.0"), " 百萬美元，若認列約使情境 C DCF 目標價多 ", (f'DCF!$C${XC_["shield"]}/sh_v*(1+ke)^t_tgt', "0.00"), " 美元（加權 DCF 目標價多其四分之一）。(2) ", ("raw", f'IF({I("ext_on")}=1,"終值前一年（FY2037）資本支出 ≥ 折舊×(1+g)：情境 A／B／C "&DCF!$C${XA_["s_ssck"]}&"／"&DCF!$C${XB_["s_ssck"]}&"／"&DCF!$C${XC_["s_ssck"]}&"；FY2037 FCFF÷NOPAT 與 1−g÷RONIC 的差（終值一致性）："&TEXT(DCF!$C${XB_["tvck"]},"0.000000")&"。","ext_on＝0：終值前一年為 FY2032，資本支出 ≥ 折舊×(1+g)：情境 A／B／C "&DCF!$C${XA_["s_ssck"]}&"／"&DCF!$C${XB_["s_ssck"]}&"／"&DCF!$C${XC_["s_ssck"]}&"（延伸期一致性檢查不適用）。")'),
               " 永續價值占 EV 是否超過 80%（規格第 4 節）：情境 A／B／C ", ("raw", f'DCF!$C${XA_["s_tvck"]}&"／"&DCF!$C${XB_["s_tvck"]}&"／"&DCF!$C${XC_["s_tvck"]}'), "（採用口徑；占比 ", (f'DCF!$C${XA_["s_tvsh"]}', "0.0%"), "／", (f'DCF!$C${XB_["s_tvsh"]}', "0.0%"), "／", (f'DCF!$C${XC_["s_tvsh"]}', "0.0%"), "；超過者照實標示，不改參數）。",
               " (3) 股票薪酬口徑（G14，本版處理）：歷史列、迴歸輸入 sbc_a／sbc_v、明確期預測列與 sbc_term 的類比讀數皆為現金流量表口徑（不含雇主薪資稅），三處口徑一致、差 0 個百分點；v0.2.4 文字把 sbc_term 寫成含雇主薪資稅，已更正。真正的缺口在別處：公司非 GAAP 營業利益排除含雇主薪資稅的「股票薪酬相關費用」，EBIT＝非 GAAP 營業利益−現金流量表 SBC 因此漏掉這筆現金稅（Q 頁量測占營收 1.2%–2.4%，基準 1.4%），本版以 ptx 單列從 EBIT 扣除；ptx_on＝0 回到前一版口徑（Sens 並列）。(4) 市場輸入（現價、rf、同業中位 P/S）讀 " + PX.DATE + " 資料檔；相對倍數 rel_mult 數值與前一版相同。")
Rm["A39"] = Rm["A39"].value + "；v0.2.4（2026-12-02）依工作單 G13、G13b：DCF 在 FY2032 後加延伸期 FY2033–FY2037（新增 In 頁 ext_on、sbc_term、sbc_conv、sbc_cash、ext_cx、sbc_reg、sbc_sp；DCF 頁新增延伸期區塊；Val 頁新增「延伸期 FCFF 現值」列；股票薪酬加回對照與落差分解、反向 DCF 同步切換）；股價基準日、同業 P/S、相對倍數與所有既有輸入的基準值未更新，ext_on＝0 時各讀數與 v0.2.3 逐格相同"
Rm["A39"] = Rm["A39"].value + "；v0.3（2026-12-03）依工作單 G14：市場輸入改讀資料檔（現價、rf、同業 P/S）、股票薪酬口徑統一（新增 In 頁 ptx_on、ptx；PL 頁新增雇主薪資稅列）、Q3 FY27 實績滾入（營收錨點、LTM 迴歸、U_gm0、資產負債表與可轉債三組）；終值折現年數量測無需修改；明細見 README.md；v0.4（2026-12-22）依 Gemini 稽核與 Q3 FY27 10-Q：舊可轉債改以本金計債務（現價未達轉換價 3 倍）、加入策略投資 318.184、股數／RSU／選擇權更新到最新申報"
Rm["A42"] = tf("診斷：這不是計算錯誤。FCFF 營運資金符號（遞延收入增加為流入）、股數（RSU、選擇權、可轉債）、折舊攤銷（排除已被非 GAAP 排除的無形資產攤銷）、WACC 與終值公式已逐項核對；低 DCF 的來源是輸入：營業費用與股票薪酬的規模經濟只取自實績迴歸（不預設槓桿）、AI 推論使毛利率下降，明確期 FY2032 情境 B EBIT（扣股票薪酬）率僅 ",
               (DX("ebitm", 2032), "0.0%"), "，且營收年增仍約 ", (DX("gr", 2032), "0%"), "。",
               ("raw", f'IF({I("ext_on")}=1,"目前 ext_on＝1：加延伸期（v0.2.4 起）並讓股票薪酬占營收收斂後，情境 B FY2037 EBIT 率 "&TEXT({DX("ebitm", 2037)},"0.0%")&"（"&IF({DX("ebitm", 2037)}>0,"為正","非正")&"），","目前 ext_on＝0：延伸期撤回，終值直接接 FY2032 年底（v0.2.3 口徑），")'),
               "三情境 EV（US$M）A／B／C 為 ", (f"Val!C{VR['ev']}", "#,##0"), "／", (f"Val!D{VR['ev']}", "#,##0"), "／", (f"Val!E{VR['ev']}", "#,##0"), "，",
               ("raw", f'IF(AND(Val!C{VR["ev"]}>=Val!D{VR["ev"]},Val!D{VR["ev"]}>=Val!E{VR["ev"]}),"排序與情境好壞一致（A 不小於 B 不小於 C）","排序與情境好壞不一致（照實列出）")'),
               "；DCF 目標價 ", (f"Val!B{VR['dcf_tp']}", "0.00"), " 美元", ("raw", f'IF(Val!B{VR["dcf_tp"]}<Val!B{VR["px"]},"仍低於現價，現價由 P/S 倍數承擔","")'), "；DCF 對股票薪酬與規模經濟的路徑高度敏感，Comparable 則由同業倍數與 rel_mult 決定，兩者落差分解見 Val。")

# ---- v0.5：本版改了什麼與評等邊界（v0.3 的逐步影響拆解見 README.md 與 data/decomp_v03_20261203.json）
Rm["A44"] = tf("v0.5（2026-12-24）改了什麼：(1) 同業法每股改除以目標時點的基本流通股數（", (f"{I('sh_out')}*(1+{I('sh_net')})", "0.0"), " 百萬股），不再除以稀釋股數（", ("sh_v", "0.0"), " 百萬股），因為 P/S 用的市值就是基本股數市值；(2) FY2028 核心消耗年增由 22% 改為 ", (I("g_b28"), "0%"), "，錨定 Q3 實績；(3) 產品毛利率與自由現金流率改對齊公司下修後的 FY2027 指引（往下修）；(4) 股票薪酬改用最近一年的實際邊際；(5) 同業最新一季營收更新；(6) Zscaler 已宣布被 CrowdStrike 收購，移出同業，同業由 8 家變 7 家。逐項影響見 README.md。")
_pxv, _dcf, _w = "Val!$B$" + str(VR["px"]), "Val!$B$" + str(VR["dcf_tp"]), I("w_dcf")
_cb = lambda th: f"(({th})*{_pxv}-{_w}*{_dcf})/(1-{_w})"
Rm["A45"] = tf("評等邊界：現上檔 ", (f"Val!B{VR['up']}", "0.0%"), "，和放空界線（−25%）相差 ", (f"ABS(Val!B{VR['up']}+0.25)*100", "0.0"), " 個百分點，和買進界線（+25%）相差 ", (f"(0.25-Val!B{VR['up']})*100", "0.0"), " 個百分點。")
Rm["A46"] = tf("評等邊界說明：其餘輸入取基準時，同業中位 P/S 低於約 ", (f"{I('peer_ps')}*{_cb(0.75)}/Val!B{VR['comp_tp']}", "0.0"), " 倍（現為 ", (I("peer_ps"), "0.0"), " 倍）或相對倍數低於約 ", (f"{I('rel_mult')}*{_cb(0.75)}/Val!B{VR['comp_tp']}", "0.00"), "（現為 ", (I("rel_mult"), "0.00"), "），評等就是放空。七家同業 P/S 分成高低兩群，中位數就是 Datadog 一家，往下一家是 MongoDB，差距大，再拿掉一家結果就會大幅移動（見 Val 頁並列結果）。DCF 權重取 0.3／0.7 時評等為 ", ("raw", SR_("w_dcf", "低", "I")), "／", ("raw", SR_("w_dcf", "高", "I")), "。")
Rm["A39"] = Rm["A39"].value + "；v0.5（2026-12-24）：見 A44"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$K$5")
_NM = "A" + "ndy"   # 共用檔內的人名字樣（此處拆字，避免本檔出現人名）
for ws_ in wb.worksheets:   # 共用 tools/fcff_dcf.py 的固定字樣內含人名：寫檔前統一改為專案負責人（只動文字）
    for row_ in ws_.iter_rows():
        for c_ in row_:
            if isinstance(c_.value, str) and _NM in c_.value:
                c_.value = c_.value.replace(_NM, "專案負責人")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": FDR, "FS": FS, "RM": {"rel_mult": RELM_ROW, "first": RM0 + 1, "last": RMR - 1, **RMX}, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "RS": RS, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS, "EXR": EXR, "EXC": {str(k): v for k, v in EXC.items()},
          "QLTM": r_l, "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GR0": GR0, "LAST_PARAM_ROW": LAST_PARAM_ROW}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
