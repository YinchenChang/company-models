# Ouster（OUST，Nasdaq）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：感知 LiDAR；下游為 Robotaxi、智慧車、倉儲與機器人）
# 用法：python3 physical_ai/ouster/build_ouster.py   → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、segments.json、sens.json
# 會計年度＝曆年（12 月決算，US GAAP）。金額：百萬美元；LiDAR 出貨：千顆；ASP：美元／顆；股數：百萬股；EPS、股價與目標價：美元。
# 結構：README、In、Hist、Q（季度）、PL（三情境：命題模組→分部營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數：physical_ai/lines/components（線 6）的「下游取數」（LiDAR 需求量與市場規模 2030），另讀同檔「輸入」頁 LiDAR 單價年降幅與「計算」頁逐年需求（不在下游取數，於對帳頁註明）。
# 不讀 Siliconomics／Tokenomics／Wattonomics。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。適用 docs/plan/高不確定性預估工作原則.md。
# 範本：physical_ai/xpeng（虧損公司、EV ÷ 營收、具名儲存格合規、跨頁範圍寫法合規）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, re, csv, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261224"
NAME = f"{DATE}_Ouster個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
HISTY = (2023, 2024, 2025)
LIDX = {"A": "hi", "B": "b", "C": "lo"}

# ---------------- 收盤檔（現價只取自此檔） ----------------
CLOSE_REL = "physical_ai/data/closes2_20261109_20261120.csv"
CL = {}
for _r in csv.DictReader(open(os.path.join(ROOT, CLOSE_REL), encoding="utf-8")):
    if _r["date"] == "2026-11-20": CL[_r["symbol"]] = float(_r["close"])
PX = CL["OUST"]

# ---------------- 線模型（線 6 共用零組件） ----------------
LINE_REL = "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx"
_lwb = openpyxl.load_workbook(os.path.join(ROOT, LINE_REL), data_only=True)
_ld = _lwb["下游取數"]
LINE = {}
for _r in range(1, _ld.max_row + 1):
    k = _ld.cell(_r, 1).value
    if isinstance(k, str) and k.startswith("LiDAR"):
        LINE[k] = dict(row=_r, lo=_ld.cell(_r, 2).value, b=_ld.cell(_r, 3).value, hi=_ld.cell(_r, 4).value)
LDEM = "LiDAR 需求量 2030"; LMKT = "LiDAR 市場規模 2030"
def lref(k, col="C"): return f"{LINE_REL} 下游取數!{col}{LINE[k]['row']}（{k}）"
# 計算頁逐年需求（萬顆；C＝2026 … I＝2032）：低＝列 65、基準＝列 132、高＝列 199（列 A 欄＝LDR）
_lc = _lwb["計算"]
CROW = {"lo": 65, "b": 132, "hi": 199}
for _k, _rr in CROW.items(): assert _lc.cell(_rr, 1).value == "LDR", (_k, _rr)
LDY = {k: {2026 + j: _lc.cell(rr, 3 + j).value for j in range(7)} for k, rr in CROW.items()}
for _k in ("lo", "b", "hi"): assert abs(LDY[_k][2030] - LINE[LDEM][_k]) < 1e-6, "計算頁 2030 與下游取數不一致"
def cref(k, y): return f"{LINE_REL} 計算!{'CDEFGHI'[y - 2026]}{CROW[k]}（LiDAR 需求量 {y}，{'低' if k == 'lo' else '基準' if k == 'b' else '高'}；不在下游取數頁，2030 值與下游取數!{'BCD'[['lo','b','hi'].index(k)]}{LINE[LDEM]['row']} 相同）"
_li = _lwb["輸入"]
assert _li.cell(112, 1).value == "LDR"
LASD = {"lo": _li.cell(112, 7).value, "b": _li.cell(112, 8).value, "hi": _li.cell(112, 9).value}   # 年降幅：低／基準／高
LASP26 = _li.cell(112, 5).value
def iref(col): return f"{LINE_REL} 輸入!{col}112（LiDAR 單價年降幅；不在下游取數頁）"

# ---------------- 出處 ----------------
Q3R = "公司 2026 年第三季業績新聞稿（SEC 8-K 附件 99.1，2026-11-03）https://www.sec.gov/Archives/edgar/data/0001816581/000162828026069487/exhibit991-9302026.htm（原文頁本輪未能直接讀取；數字經 Earnings Whispers 轉載新聞稿全文核對 https://www.earningswhispers.com/article/OUST/2611034281）"
CALL = "公司 2026 年第三季法說會逐字稿（2026-11-03；Webull 轉載）https://www.webull.com/news/15862332202247168"
FY25 = "公司 2025 年第四季及全年業績新聞稿（2026-03-02，Business Wire）https://www.businesswire.com/news/home/20260302613164/en/Ouster-Announces-Results-for-Fourth-Quarter-and-Full-Year-2025"
FY24 = "公司 2024 年第四季及全年業績新聞稿（SEC 8-K 附件 99.1，2025-03-20；含 FY2023 對照數）https://www.sec.gov/Archives/edgar/data/1816581/000119312525059238/d836986dex991.htm"
STL = "公司收購 StereoLabs 新聞稿（2026-02-09，Business Wire；2026-02-04 完成）https://www.businesswire.com/news/home/20260209715094/en/Ouster-Acquires-StereoLabs-Creating-a-World-Leading-Physical-AI-Sensing"
SAST = "stockanalysis.com OUST statistics（資料商；頁面 2026-11-21，價格為 2026-11-20 收盤）https://stockanalysis.com/stocks/oust/statistics/"
SAFC = "stockanalysis.com OUST forecast（資料商；頁面日期 2025-04-24，過期，只作歷史對照）https://stockanalysis.com/stocks/oust/forecast/"
HZN = "physical_ai/horizon/build_horizon.py 同業 EV／營收輸入（stockanalysis.com 各股 statistics 頁，2026-10 下旬；市值以 2026-11-20 收盤重算；本輪未重讀，跨模型一致）"
YCL = f"Yahoo Finance 日線 2026-11-20 收盤（{CLOSE_REL}）"
UST = "美國 10 年期公債殖利率 5.10%（FRED DGS10 2026-11-12；與 physical_ai/novanta、physical_ai/symbotic 同一取值，跨模型一致；逾期：與股價基準日相差逾 2 個交易日）"
CO = "發行公司（立場：自家業績、指引與前景）"
DV = "資料商彙整（立場：中立彙整；來源為公司申報與賣方）"

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點（前三季實績見 Q 頁；第四季取公司指引與假設）")
for s, v, lo, hi, note in (("A", 64.0, None, None, "指引上緣"), ("B", 62.5, 61.0, 64.0, "指引中點；敏感度低／高＝指引下緣／上緣"), ("C", 61.0, None, None, "指引下緣")):
    inp(f"rev_q4_{s}", f"情境 {s}：2026 年第四季營收（公司指引 61–64 百萬美元，含權利金約 3）", "US$m", lo, v, hi, "Interested-party", Q3R + "：第四季營收指引；" + note, "第三季營收 59.3，年增 50%；不含權利金的指引中點年增約 48%（" + CALL + "）", CO)
inp("roy_q4", "2026 年第四季權利金營收（公司估計約 3）", "US$m", 1.5, 3.0, 4.5, "Interested-party", CALL + "：第四季指引含約 3 百萬美元權利金", "第三季權利金 3.293、第二季 1.863（Q 頁）", CO)
inp("cam_fy26", "FY2026 相機（StereoLabs）營收（2026-02-04 起併表，約 11 個月）", "US$m", 15.0, 25.0, 35.0, "Assumed",
    STL + "：StereoLabs 2025 年未經審核營收約 16 百萬美元、EBITDA 為正、累計出貨逾 9 萬台 ZED 相機", "公司未揭露相機營收（法說會拒絕逐季揭露 StereoLabs）；第三季出貨相機約 2 萬台（" + CALL + "）；LiDAR 與解決方案營收＝產品營收 − 本列（殘差）")
inp("lu_fy26", "FY2026 LiDAR 出貨量（千顆）", "千顆", 26.0, 29.0, 33.0, "Assumed", FY25 + "：FY2025 出貨逾 2.5 萬顆、Q4'25 逾 8,100 顆", "Q3'26 逾 7,000 顆（" + CALL + "）；Q1、Q2 未取得；FY2026 ASP＝LiDAR 營收 ÷ 本列（推導值）")
inp("pgm_q4", "2026 年第四季產品毛利率（GAAP，不含權利金）", "%", 0.38, 0.41, 0.44, "Assumed", "產品毛利率（推導＝(毛利 − 權利金) ÷ 產品營收）：Q2'26 47.0%（含前期關稅退款約 5）、Q3'26 39.2%（Q 頁）", "權利金視為無成本")
inp("ox_q4", "2026 年第四季營業費用（GAAP，含股份支付）", "US$m", 43.0, 46.0, 49.0, "Assumed", "Q1'26 40.0、Q2'26 46.7、Q3'26 44.5（Q 頁）", "公司稱 FY2026 營業費用年增 5–8%（排除就業稅退款與一次性併購成本；" + CALL + "）")
inp("oi_q4", "2026 年第四季業外淨額（利息收入為主）", "US$m", 3.0, 4.0, 5.0, "Assumed", "Q3'26 其他收入淨額 4.385（利息收入 4.159；Q 頁）", "")
inp("fcf_q4", "2026 年第四季自由現金流（營業現金流 − 資本支出；含利息收入）", "US$m", -25.0, -12.0, 0.0, "Assumed", "前九個月營業現金流 −49.4、資本支出 −10.9（Q 頁）；第四季調整後 EBITDA 改善但存貨與產能投入續增", "Stub 期現金流；不含併購與增資")

sec("B. 命題模組：LiDAR 營收＝出貨量 × ASP（ASP 年降幅讀線 6）；相機為成長路徑；權利金不預測成長")
for s, v, lo, hi in (("A", 0.70, None, None), ("B", 0.50, 0.30, 0.70), ("C", 0.25, None, None)):
    inp(f"lug_{s}", f"情境 {s}：LiDAR 出貨量年增（FY2027；之後每年 × 衰減係數）", "%", lo, v, hi, "Assumed",
        "FY2025 出貨逾 2.5 萬顆（年增未取得：FY2024 出貨量未查）；公司長期框架營收年增 30–50%（" + FY25 + "，Interested-party）；產能 2027 年底年化 10 萬顆（不是出貨承諾；" + CALL + "）",
        "B 以公司框架下緣為錨：ASP 年降 10% 下，出貨年增 50% 約對應營收年增三成；自設：線 6 五線歸因需求以車用為主（2026→2027 基準 +59%），Ouster 主要市場（工業、測繪、國防、智慧基礎設施）不在線模型口徑內，故不直接套用線需求成長，只作對照")
inp("fade_lu", "LiDAR 出貨年增每年衰減係數（FY2028 起 ×本值）", "x", 0.75, 0.85, 0.95, "Assumed", "基數放大後增速遞減", "")
for s, k in (("A", "lo"), ("B", "b"), ("C", "hi")):
    lo_, hi_ = (LASD["lo"], LASD["hi"]) if s == "B" else (None, None)
    inp(f"asd_{s}", f"情境 {s}：LiDAR ASP 年降幅（FY2027 起；線 6 {'低' if k == 'lo' else '基準' if k == 'b' else '高'}）", "%/年", lo_, LASD[k], hi_, "Derived",
        iref("GHI"[["lo", "b", "hi"].index(k)]), "照取線模型；情境 A＝降幅低、C＝降幅高。線模型以車用與機器人 LiDAR 為口徑（2026 基準單價 " + f"{LASP26:.0f}" + " 美元），Ouster 工業 LiDAR 單價約 6,000 美元級（推導），降幅是否相同未驗證")
for s, v, lo, hi in (("A", 0.50, None, None), ("B", 0.30, 0.10, 0.50), ("C", 0.10, None, None)):
    inp(f"cmg_{s}", f"情境 {s}：相機營收年增（FY2027；之後每年 × 衰減係數）", "%", lo, v, hi, "Assumed", STL + "：公司稱 StereoLabs 為高成長、EBITDA 為正", "第三季相機出貨約 2 萬台、單季創新高（" + CALL + "）；營收未揭露")
inp("fade_cm", "相機營收年增每年衰減係數（FY2028 起 ×本值）", "x", 0.75, 0.85, 0.95, "Assumed", "", "")
inp("roy_lt", "FY2027 起權利金營收（每年）", "US$m", 2.0, 8.0, 14.0, "Assumed", FY25 + "：FY2025 權利金 22.8，主要為一次性（長期專利授權合約）", "2026 年各季 0.3／1.9／3.3（Q 頁）＋第四季約 3；公司長期框架排除權利金")

sec("C. 毛利與費用")
for s, v, lo, hi in (("A", 0.43, None, None), ("B", 0.40, 0.36, 0.44), ("C", 0.36, None, None)):
    inp(f"pgm_{s}", f"情境 {s}：產品毛利率（GAAP，不含權利金；FY2027 起）", "%", lo, v, hi, "Assumed",
        FY25 + "：公司長期框架 GAAP 毛利率 35–40%（排除權利金；Interested-party）", "實績產品毛利率：FY2024 36.4%、FY2025 41.4%、2026 前九個月 42.8%（含關稅退款；Hist、Q 頁）；A 高於框架上緣、C 為框架中段")
inp("pgm_adj", "產品毛利率平移（FY2027 起，三情境同動；只用於 Sens 與反解）", "pt", -0.04, 0.0, 0.04, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.05, None, None), ("B", 0.08, 0.05, 0.12), ("C", 0.10, None, None)):
    inp(f"oxg_{s}", f"情境 {s}：營業費用年增（FY2027 起，GAAP 含股份支付）", "%", lo, v, hi, "Assumed",
        FY25 + "：公司長期框架 GAAP 營業費用以 2025 年為基期年增 5–8%（Interested-party）", "FY2026 約 +13%（含併購的 StereoLabs 費用與一次性成本）；C：產能、國防認證與相機整合使費用高於框架")
inp("oxg_adj", "營業費用年增平移（FY2027 起，三情境同動；只用於 Sens 與反解）", "pt", -0.04, 0.0, 0.04, "Assumed", "", "")
inp("int_r", "現金部位收益率（FY2027 起；業外＝本列 × 前一年末淨現金）", "%", 0.030, 0.038, 0.045, "Assumed", "Q3'26 利息收入 4.159 × 4 ÷ 現金部位約 420＝約 4.0%（Q 頁）", "利率走低；只計正的淨現金")
inp("tax_w", "所得稅率（FY2027 起，只對正的稅前利益）", "%", 0.0, 0.05, 0.21, "Assumed", "累計虧損約 10.2 億美元（2026-09-30 累積虧損），淨營業虧損扣抵使有效稅率低；美國聯邦法定 21%", "")
inp("sh_fy26", "FY2026 加權平均股數", "百萬股", None, "=(49.735/0.75*3+sh_v)/4", None, "Derived", Q3R + "：前九個月淨損 49.735 ÷ 每股 0.75＝約 66.3 百萬股；第四季以評價日股數代", "七月承銷增資（淨額 191.85）與 ATM（淨額 97.99）使股數上升")
inp("pay_r", "配息率", "%", None, 0.0, None, "Interested-party", FY25 + "：未派息；公司虧損", "只用於收支關卡", CO)

sec("D. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（2026-11-20 收盤，美元）", "US$", None, PX, None, "Verified", YCL + f"：OUST 2026-11-20 收盤 {PX:.2f}", "2026-11-09 收盤 38.57，兩週下跌約 38%")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日股數（流通在外）", "百萬股", None, 73.0, 77.0, "Interested-party", SAST + "：流通股數 73.00 百萬（季增 8.3%）", "Q3'26 加權平均 71.47（" + Q3R + "）；高＝加計約 5% 未歸屬 RSU 與 StereoLabs 分期釋出股份 0.7 百萬的假設值（RSU 數量未取得）", DV)
inp("cash_v", "現金部位（2026-09-30；現金及約當現金 88.899＋短期投資 330.897）", "US$m", None, "=88.899+330.897", None, "Derived", Q3R + "：公司揭露含受限制現金合計約 421", "未計受限制現金約 1")
inp("debt_v", "借款（2026-09-30）", "US$m", None, 0.0, None, "Verified", FY24 + "：2024 年已清償全部債務；" + Q3R + "：資產負債表無借款", "")
inp("lease_v", "租賃負債（2026-09-30；資料商「債務」欄）", "US$m", None, 15.36, None, "Interested-party", SAST + "：債務 15.36 百萬（無借款，判讀為營業租賃負債）", "2025-12-31 營業租賃負債 17.08（流動 4.142＋非流動 12.938，" + FY25 + "）", DV)
inp("fcf_9m", "2026 前九個月自由現金流（營業現金流 − 資本支出）", "US$m", None, "=-49.388-10.882", None, "Derived", Q3R + "：營業現金流 −49.388、購置不動產與設備 −10.882", "不含 StereoLabs 併購淨支出 27.493 與增資淨額 289.8")
inp("rf", "無風險利率（美國 10 年期公債）", "%", None, 0.051, None, "Verified", UST, "")
inp("crp", "國家風險溢酬（美國）", "%", None, 0.0, None, "Assumed", "美國＝0", "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*3.49+0.33,0.67*MEDIAN(1.47,1.24)+0.33)", "=E{r}+0.3", "Derived",
    SAST + "：OUST 5 年 β 3.49；同業：禾賽 1.47（physical_ai/hesai 模型 In 頁）、Mobileye 1.24（physical_ai/mobileye 模型 In 頁）", "Blume 0.67β＋0.33；兩來源差距大（2.67 對 1.24），中位數即兩者平均；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本（只有租賃負債）", "%", None, "=rf+0.015", None, "Assumed", "rf ＋ 1.5pt", "負債占資本不到 1%，對 WACC 幾無影響")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("fc_da", "折舊攤銷 ÷ 營收", "%", 0.045, 0.055, 0.07, "Derived", Q3R + "：2026 前九個月折舊攤銷 9.694 ÷ 營收 162.529＝6.0%；FY2025 4.6%", "基準 5.5%（含 StereoLabs 無形資產攤銷）")
inp("fc_cx", "資本支出 ÷ 營收", "%", 0.04, 0.06, 0.10, "Assumed", "FY2025 14.7%（自建產能，24.9 ÷ 169.4）；2026 前九個月 6.7%（10.9 ÷ 162.5）", "與代工廠 Benchmark 合作擴產至 2027 年底年化 10 萬顆（" + CALL + "）")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起）", "%", 0.05, 0.15, 0.25, "Assumed", "2026-09-30 應收 39.3、存貨 36.5；2025-12-31 應收 27.8、存貨 23.6（含併購帶入）", "應付帳款未取得，以應收＋存貨增量粗估")
inp("dps_tgt", "評價日到目標時點之每股股利", "US$", None, 0.0, None, "Assumed", "未派息", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：EV ÷ 營收）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("E. Comparable：同業 EV ÷ 未來 12 個月營收（市值以 2026-11-20 收盤重算；股數、淨現金、前瞻營收沿用本專案地平線模型的同一輸入）")
PEERS = [("ev_mbly", "Mobileye MBLY（ADAS 晶片＋方案；美股）", f"(850.19*{CL['MBLY']}-1360)/(5660/2.86)", "感知晶片與系統", "股數 850.19M、淨現金 1.36B、市值 5.66B 時 Forward PS 2.86 → NTM 營收 1,979M"),
         ("ev_amba", "Ambarella AMBA（視覺 AI 晶片；美股）", f"(44.14*{CL['AMBA']}-259.69)/(2940/6.33)", "感知晶片與系統", "股數 44.14M、淨現金 259.69M、市值 2.94B 時 Forward PS 6.33"),
         ("ev_hsai", "禾賽 HSAI（LiDAR；美股 ADS）", f"(156.44*{CL['HSAI']}-897.23)/(1850/2.44)", "LiDAR", "股數 156.44M、淨現金 897.23M、Forward PS 2.44"),
         ("ev_rs", "速騰聚創 2498.HK（LiDAR；港元；分母為 TTM）", f"(471.24*{CL['2498.HK']}-2300)/2510", "LiDAR", "股數 471.24M、淨現金 2.30B、TTM 營收 2.51B 港元（資料商無前瞻值）")]
for k, lab, f, grp, note in PEERS:
    inp(k, f"EV ÷ 營收：{lab}", "x", None, "=" + f, None, "Derived", HZN + "：" + note + f"；× 2026-11-20 收盤（{YCL}）",
        f"群組 {grp}；前瞻營收＝市值 ÷ Forward PS（資料商共識，Interested-party）；會計口徑 MBLY、AMBA、OUST 為 US GAAP，禾賽、速騰為中國公司 IFRS；EV 含租賃與否依資料商（未逐家核對）", DV)
inp("ev_med", "同業 EV ÷ 營收中位數（4 家，進 Comparable）", "x", "=MEDIAN(ev_hsai,ev_rs)", "=MEDIAN(ev_mbly,ev_amba,ev_hsai,ev_rs)", "=ev_amba", "Derived",
    "少於 8 家，不做迴歸（第 10 節第 7 條）；同組與 physical_ai/horizon 模型相同（跨模型一致）。Innoviz、Aeva 等美國 LiDAR 公司收盤檔無 2026-11-20 報價（報價日未取得），不納入", "敏感度低＝LiDAR 兩家（禾賽、速騰）中位數；高＝Ambarella（美國、無晶圓廠視覺晶片，4 家中最高）")
inp("ev_self", "Ouster 現行 EV ÷ 未來 12 個月營收（2026-11-20；只作對照）", "x", None, "=(px*sh_v-(cash_v-debt_v-lease_v))/(px*sh_v/6.21)", None, "Derived", SAST + "：Forward PS 6.21（以 2026-11-20 收盤 23.80 計）→ 未來 12 個月營收＝市值 ÷ 6.21", "近四季營收 224.7（FY2025 169.384 − 2025 前九個月 107.206 ＋ 2026 前九個月 162.529）時 EV ÷ 近四季營收約 5.9")
inp("rel_k", "相對倍數調整係數（1.00＝未調整）", "x", None, 1.0, 3.0, "Assumed",
    "同業毛利率：禾賽 40.4%、Mobileye 48.6%、速騰 24.5%（資料商）；Ouster 近四季 46.3%（資料商）。Ouster 在美國國防與政府基礎設施的非中國供應商地位可能支持溢價，但缺可量化的歷史相對倍數（10 年比值未取得）", "高＝Ouster 現行相對倍數（現行 EV ÷ 營收 ÷ 同業中位數；建置時寫入常數）＝市場目前給的溢價維持不變；本係數為承重輸入")

sec("F. 市場共識（只作對照）")
inp("tp_cons", "賣方平均目標價（美元；6 位分析師；資料商頁面 2026-11-21）", "US$", None, 50.83, None, "Interested-party", SAST, "同一資料商 forecast 頁顯示平均 14.33（低 11、高 17），頁面日期 2025-04-24、已過期，兩頁不一致；只作對照，不進模型", "賣方（立場：承銷與交易佣金關係；共識評等強力買進）；只作對照，不進模型")
inp("cs_rev_fy27", "賣方共識 FY2027 營收（3 位；資料商頁面 2025-04-24，過期）", "US$m", 305.6, 318.0, 327.4, "Interested-party", SAFC, "過期資料；只作對照，不進模型", "賣方；只作對照，不進模型")


def scn_fams():
    ks = [r[0] for r in ROWS if r[0] != "sec"]
    fams = []
    for k in ks:
        if k.endswith("_A") and not k.startswith("w_") and k[:-2] + "_B" in ks and k[:-2] + "_C" in ks: fams.append(k[:-2])
    return fams
LABOF = {r[0]: r[1] for r in ROWS if r[0] != "sec"}


def build(path, ov=None, sens=None, rev=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    NAMES = []
    def dn(name, ref):
        assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name) and not re.match(r"^[RrCc][0-9]", name), name
        wb.defined_names[name] = DefinedName(name, attr_text=ref); NAMES.append(name)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬美元、LiDAR 出貨千顆、ASP 美元／顆、股數百萬股、EPS 與股價美元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」或「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec": r += 1; continue
        KR[row[0]] = r; r += 1
    r = 4
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); r += 1
    LAST_IN = r - 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f in scn_fams():
        lab = re.sub(r"^情境 A：", "", LABOF[f + "_A"]); lab = re.sub(r"；線 6 (低|基準|高)）", "；線 6）", lab)
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 70

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；US GAAP；百萬美元）。公式只引用本頁儲存格（定義名稱 h_*）。FY2024–FY2025 取 2025 年全年新聞稿；FY2023 取 2024 年全年新聞稿的對照數"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    S2 = FY24 + "（FY2023、FY2024）；" + FY25 + "（FY2024、FY2025）"
    HR = [("h_prod", "產品營收", 83.279, 111.101, 146.578, "Verified", S2 + "；FY2023 新聞稿未分拆產品與權利金，全數列產品（權利金視為 0）"),
          ("h_roy", "權利金營收", 0.0, 0.0, 22.806, "Verified", S2 + "；FY2025 權利金主要為一次性（長期專利授權合約）"),
          ("h_rev", "營收", 83.279, 111.101, 169.384, "Verified", S2),
          ("h_cogs", "營業成本", 74.965, 70.641, 85.948, "Verified", S2),
          ("h_gp", "毛利", 8.314, 40.460, 83.436, "Verified", S2),
          ("h_rd", "研發費用", 91.210, 58.084, 65.170, "Verified", S2),
          ("h_sm", "銷售及行銷費用", 41.639, 27.852, 27.624, "Verified", S2),
          ("h_ga", "一般及管理費用", 81.982, 58.701, 64.641, "Verified", S2),
          ("h_imp", "商譽減損", 166.675, 0.0, 0.0, "Verified", S2 + "；FY2023 與 Velodyne 合併後的商譽減損"),
          ("h_ox", "營業費用合計", 381.506, 144.637, 157.435, "Verified", S2),
          ("h_op", "營業利益", -373.192, -104.177, -73.999, "Verified", S2),
          ("h_oi", "業外淨額（利息收入、利息費用、其他）", "=9.038-9.303-0.13", "=8.846-1.823+0.646", "=9.485+1.202", "Derived", S2 + "：三項相加"),
          ("h_pbt", "稅前利益", -373.587, -96.508, -63.312, "Verified", S2),
          ("h_tax", "所得稅費用（利益為負）", 0.523, 0.537, -2.935, "Verified", S2),
          ("h_ni", "淨利", -374.110, -97.045, -60.377, "Verified", S2),
          ("h_eps", "每股盈餘（基本及稀釋，美元）", -10.10, -2.08, -1.07, "Verified", S2),
          ("h_sh", "加權平均股數（百萬股）", 37.042081, 46.584479, 56.334911, "Verified", S2),
          ("h_sbc", "股份支付費用", 57.725, 40.459, 40.824, "Verified", S2),
          ("h_da", "折舊攤銷（現金流量表）", 17.148, 9.836, 7.781, "Verified", S2),
          ("h_cx", "資本支出（購置不動產與設備）", 3.006, 3.756, 24.893, "Verified", S2),
          ("h_ocf", "營業現金流", -137.890, -33.694, -39.956, "Verified", S2)]
    for i, (k, lab, a, b, c, tg, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)): H.cell(i, 2 + j, v).font = BLUE
        H.cell(i, 5, tg); H.cell(i, 6, src)
        for j, y in enumerate(("23", "24", "25")): dn(f"{k}_{y}", f"Hist!${'BCD'[j]}${i}")
    i = 3 + len(HR)
    HRR = {k: 3 + n for n, (k, *_) in enumerate(HR)}
    chk = [("檢查：產品＋權利金 − 營收（應為 0）", f"=ROUND({{c}}{HRR['h_prod']}+{{c}}{HRR['h_roy']}-{{c}}{HRR['h_rev']},3)"),
           ("檢查：營收 − 營業成本 − 毛利（應為 0）", f"=ROUND({{c}}{HRR['h_rev']}-{{c}}{HRR['h_cogs']}-{{c}}{HRR['h_gp']},3)"),
           ("檢查：研發＋銷售＋管理＋減損 − 營業費用（應為 0）", f"=ROUND({{c}}{HRR['h_rd']}+{{c}}{HRR['h_sm']}+{{c}}{HRR['h_ga']}+{{c}}{HRR['h_imp']}-{{c}}{HRR['h_ox']},3)"),
           ("檢查：毛利 − 營業費用 − 營業利益（應為 0）", f"=ROUND({{c}}{HRR['h_gp']}-{{c}}{HRR['h_ox']}-{{c}}{HRR['h_op']},3)"),
           ("檢查：營業利益＋業外 − 稅前（應為 0）", f"=ROUND({{c}}{HRR['h_op']}+{{c}}{HRR['h_oi']}-{{c}}{HRR['h_pbt']},3)"),
           ("檢查：稅前 − 所得稅 − 淨利（應為 0）", f"=ROUND({{c}}{HRR['h_pbt']}-{{c}}{HRR['h_tax']}-{{c}}{HRR['h_ni']},3)")]
    for j, (l, f) in enumerate(chk):
        H.cell(i + j, 1, l)
        for c in "BCD": H[f"{c}{i + j}"] = f.format(c=c)
    i += len(chk) + 1
    H.cell(i, 1, "LiDAR 出貨量（千顆；FY2025 為「逾 2.5 萬顆」下限）"); H.cell(i, 2, "未取得"); H.cell(i, 3, "未取得"); H.cell(i, 4, 25.0).font = BLUE; H.cell(i, 5, "Verified"); H.cell(i, 6, FY25); dn("h_lu_25", f"Hist!$D${i}"); i += 1
    H.cell(i, 1, "產品毛利率（推導＝(毛利 − 權利金) ÷ 產品營收；權利金視為無成本）")
    for c in "BCD": H[f"{c}{i}"] = f"=({c}{HRR['h_gp']}-{c}{HRR['h_roy']})/{c}{HRR['h_prod']}"; H[f"{c}{i}"].number_format = "0.0%"
    H.cell(i, 5, "Derived"); i += 2
    H.cell(i, 1, "2025-12-31 資產負債表").font = BOLD; i += 1
    BS = [("h_cash_25", "現金部位（現金及約當現金 67.413＋短期投資 141.172）", "=67.413+141.172"), ("h_lease_25", "營業租賃負債（流動 4.142＋非流動 12.938）", "=4.142+12.938"),
          ("h_ar_25", "應收帳款", 27.753), ("h_inv_25", "存貨", 23.566)]
    for k, lab, v in BS:
        H.cell(i, 1, lab); H.cell(i, 4, v).font = BLUE; H.cell(i, 5, "Derived" if isinstance(v, str) else "Verified"); H.cell(i, 6, FY25 + "；" + Q3R); dn(k, f"Hist!$D${i}"); i += 1
    H.cell(i + 1, 1, "註：FY2025 第四季權利金 21.2（多為一次性）使該季營業利益轉正 0.9；扣除權利金後仍虧損。FY2023 營業成本與費用含與 Velodyne 合併的重組與存貨調整。")
    H.column_dimensions["A"].width = 58

    # ---------------- Q（季度） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益（百萬美元）。Q3'25、Q2'26、Q3'26 與 2026 前九個月為公司新聞稿原文（Verified）；Q1'26＝前九個月 − Q2'26 − Q3'26（Derived）"
    hdr(Q, 2, ["項目", "Q3'25", "Q1'26", "Q2'26", "Q3'26", "2026 前九個月", "標記", "來源", "來源誘因"])
    QV = [("prod", "產品營收", 39.487, 52.763, 56.032, 157.026),
          ("roy", "權利金營收", 0.038, 1.863, 3.293, 5.503),
          ("rev", "營收", 39.525, 54.626, 59.325, 162.529),
          ("cogs", "營業成本", 22.866, 27.941, 34.066, 89.747),
          ("gp", "毛利", 16.659, 26.685, 25.259, 72.782),
          ("ox", "營業費用（GAAP）", 40.910, 46.730, 44.519, 131.299),
          ("op", "營業利益", -24.251, -20.045, -19.260, -58.517),
          ("ni", "淨利", -21.733, -18.114, -14.156, -49.735)]
    QR = {k: 3 + i for i, (k, *_ ) in enumerate(QV)}
    for k, lab, a, d, e, f9 in QV:
        rr = QR[k]; Q.cell(rr, 1, lab)
        for c, v in (("B", a), ("D", d), ("E", e), ("F", f9)): Q[f"{c}{rr}"] = v; Q[f"{c}{rr}"].font = BLUE
        Q[f"C{rr}"] = f"=F{rr}-D{rr}-E{rr}"
        Q.cell(rr, 7, "Verified"); Q.cell(rr, 8, Q3R + "；Q1'26 欄為推導值（前九個月 − Q2'26 − Q3'26）"); Q.cell(rr, 9, CO)
    e = 3 + len(QV)
    chks = [("檢查：產品＋權利金 − 營收（應為 0）", "=ROUND({c}%d+{c}%d-{c}%d,3)" % (QR['prod'], QR['roy'], QR['rev'])),
            ("檢查：營收 − 營業成本 − 毛利（應為 0）", "=ROUND({c}%d-{c}%d-{c}%d,3)" % (QR['rev'], QR['cogs'], QR['gp'])),
            ("檢查：毛利 − 營業費用 − 營業利益（應為 0）", "=ROUND({c}%d-{c}%d-{c}%d,3)" % (QR['gp'], QR['ox'], QR['op']))]
    for j, (l, f) in enumerate(chks):
        Q.cell(e + j, 1, l)
        for c in "BCDEF": Q[f"{c}{e + j}"] = f.format(c=c)
        Q.cell(e + j, 7, "Derived")
    e += len(chks)
    Q.cell(e, 1, "產品毛利率（推導＝(毛利 − 權利金) ÷ 產品營收）")
    for c in "BCDEF": Q[f"{c}{e}"] = f"=({c}{QR['gp']}-{c}{QR['roy']})/{c}{QR['prod']}"; Q[f"{c}{e}"].number_format = "0.0%"
    Q.cell(e, 7, "Derived"); dn("q9m_pgm", f"Q!$F${e}"); e += 1
    for k in ("prod", "roy", "rev", "cogs", "gp", "ox", "op", "ni"): dn(f"q9m_{k}", f"Q!$F${QR[k]}")
    e += 1
    extra = [("q9m_tax", "2026 前九個月所得稅（Q3'26 利益 −0.719；Q1、Q2 未取得，假設 0）", -0.719, "Assumed"),
             ("q9m_pbt", "2026 前九個月稅前利益（＝淨利＋所得稅）", "=q9m_ni+q9m_tax", "Derived"),
             ("q9m_oi", "2026 前九個月業外淨額（＝稅前 − 營業利益；Q3'26 其他收入淨額 4.385）", "=q9m_pbt-q9m_op", "Derived"),
             ("q9m_sbc", "2026 前九個月股份支付", 30.365, "Verified"), ("q9m_da", "2026 前九個月折舊攤銷", 9.694, "Verified"),
             ("q9m_ocf", "2026 前九個月營業現金流", -49.388, "Verified"), ("q9m_cx", "2026 前九個月資本支出", 10.882, "Verified"),
             ("q9m_eq", "2026 前九個月增資淨額（承銷 191.850＋ATM 97.985）", "=191.85+97.985", "Derived"),
             ("q9m_acq", "2026 前九個月併購 StereoLabs 淨支出（扣除取得現金）", 27.493, "Verified"),
             ("q9m_rev_py", "2025 前九個月營收", 107.206, "Verified")]
    for k, lab, v, tg in extra:
        Q.cell(e, 1, lab); Q.cell(e, 6, v)
        if not isinstance(v, str): Q.cell(e, 6).font = BLUE
        Q.cell(e, 7, tg); Q.cell(e, 8, Q3R); Q.cell(e, 9, CO); dn(k, f"Q!$F${e}"); e += 1
    Q.cell(e + 1, 1, "註：Q3'26 出貨感測器逾 2.7 萬台（LiDAR 約 27%，即逾 7,000 顆；相機約 2 萬台）；Q2'26 毛利含前期關稅退款約 5；營業費用含股份支付（前九個月 30.4）。" + CALL)
    Q.column_dimensions["A"].width = 60

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（LiDAR 出貨 × ASP〔ASP 年降幅讀線 6〕＋相機＋權利金）→ 分部營收（產品、權利金）→ 標準損益表（US GAAP）→ 現金流（百萬美元；FY2023–FY2025 實績、FY2026 起模型）"
    PR = {}
    rr = 3
    KEYS = ["mkt", "shr", "lu", "lasp", "lid", "cam", "prod", "roy", "rev", "chk", "chk2", "gr", "cogs", "gp", "gm", "pgm", "ox", "op", "opm", "oi", "pbt", "tax", "ni", "nm", "nig",
            "sh", "eps", "da", "cx", "dwc", "fcff", "div", "fcfad", "ncash"]
    LABS = ["命題模組：線 6 五線歸因 LiDAR 需求量（萬顆；只作對照）", "Ouster LiDAR 出貨占線 6 需求（只作對照）", "LiDAR 出貨量（千顆）", "LiDAR ASP（美元／顆；含解決方案營收）",
            "產品：LiDAR 與解決方案（命題子列）", "產品：相機（StereoLabs 子列）", "產品營收", "權利金營收", "營收（合併）",
            "檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 產品營收（應為 0）", "營收年增率", "營業成本", "毛利", "毛利率", "產品毛利率（不含權利金）",
            "營業費用（GAAP，含股份支付）", "營業利益", "營業利益率", "其他收入淨額（業外：利息收入為主）",
            "稅前利益", "所得稅", "稅後淨利", "淨利率", "淨利年增率", "加權平均股數（百萬股）", "EPS（基本及稀釋，美元）",
            "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加；FY2026 為公司自由現金流）", "股利", "自由現金流扣股利（收支關卡用）", "年末淨現金（不含新增增資；FY2026 起）"]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" + ("" if y in HISTY else "E") for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        R["hdr"] = rr + 1
        for i, l in enumerate(LABS): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            yy = str(y)[2:]
            if y in HISTY:
                for k in ("mkt", "shr", "dwc", "fcff", "fcfad", "ncash"): w(k, "未取得" if k not in ("mkt", "shr") else "—")
                if y == 2025:
                    w("lu", "=h_lu_25"); w("lasp", f"={cell('lid')}/{cell('lu')}*1000")
                else:
                    w("lu", "未取得"); w("lasp", "未取得")
                w("lid", f"=h_prod_{yy}"); w("cam", 0); w("prod", f"=h_prod_{yy}"); w("roy", f"=h_roy_{yy}"); w("rev", f"=h_rev_{yy}")
                w("cogs", f"=h_cogs_{yy}"); w("gp", f"=h_gp_{yy}"); w("ox", f"=h_ox_{yy}"); w("op", f"=h_op_{yy}")
                w("oi", f"=h_oi_{yy}"); w("pbt", f"=h_pbt_{yy}"); w("tax", f"=h_tax_{yy}"); w("ni", f"=h_ni_{yy}")
                w("sh", f"=h_sh_{yy}"); w("eps", f"=h_eps_{yy}"); w("da", f"=h_da_{yy}"); w("cx", f"=h_cx_{yy}"); w("div", 0)
                w("gr", f"={cell('rev')}/{prev('rev')}-1" if y >= 2024 else "未取得（FY2022 未列）")
                w("nig", "N/M（前一年虧損）")
            else:
                w("mkt", f"=ldem_fy{yy}_{s}"); w("shr", f"={cell('lu')}/({cell('mkt')}*10)")
                if y == 2026:
                    w("rev", f"=q9m_rev+rev_q4_{s}"); w("roy", "=q9m_roy+roy_q4"); w("cam", "=cam_fy26")
                    w("prod", f"={cell('rev')}-{cell('roy')}"); w("lid", f"={cell('prod')}-{cell('cam')}")
                    w("lu", "=lu_fy26"); w("lasp", f"={cell('lid')}/{cell('lu')}*1000")
                    w("cogs", f"=q9m_cogs+(rev_q4_{s}-roy_q4)*(1-pgm_q4)")
                    w("ox", "=q9m_ox+ox_q4"); w("oi", "=q9m_oi+oi_q4"); w("tax", "=q9m_tax")
                    w("sh", "=sh_fy26"); w("fcff", "=fcf_9m+fcf_q4"); w("dwc", "未取得（FY2026 用公司自由現金流）")
                    w("ncash", "=cash_v-debt_v-lease_v+fcf_q4")
                else:
                    w("lu", f"={prev('lu')}*(1+lug_{s}*fade_lu^{y - 2027})"); w("lasp", f"={prev('lasp')}*(1-asd_{s})")
                    w("lid", f"={cell('lu')}*{cell('lasp')}/1000")
                    w("cam", f"={prev('cam')}*(1+cmg_{s}*fade_cm^{y - 2027})")
                    w("prod", f"={cell('lid')}+{cell('cam')}"); w("roy", "=roy_lt"); w("rev", f"={cell('prod')}+{cell('roy')}")
                    w("cogs", f"={cell('prod')}*(1-pgm_{s}-pgm_adj)")
                    w("ox", f"={prev('ox')}*(1+oxg_{s}+oxg_adj)")
                    w("oi", f"=int_r*MAX(0,{prev('ncash')})"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("sh", "=sh_v")
                    w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                    w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
                    w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                    w("ncash", f"={prev('ncash')}+{cell('fcfad')}+{cell('oi')}")
                if y == 2026: w("da", "=q9m_da/3*4"); w("cx", "=q9m_cx/3*4")
                w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("gp", f"={cell('rev')}-{cell('cogs')}")
                w("op", f"={cell('gp')}-{cell('ox')}"); w("pbt", f"={cell('op')}+{cell('oi')}"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("nig", f'=IF({prev("ni")}>0,{cell("ni")}/{prev("ni")}-1,"N/M（前一年虧損）")')
                w("eps", f"={cell('ni')}/{cell('sh')}")
                w("div", f"=pay_r*MAX(0,{cell('ni')})"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("chk", f"=ROUND({cell('prod')}+{cell('roy')}-{cell('rev')},6)"); w("chk2", f"=ROUND({cell('lid')}+{cell('cam')}-{cell('prod')},6)")
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("pgm", f"=({cell('gp')}-{cell('roy')})/{cell('prod')}")
            w("opm", f"={cell('op')}/{cell('rev')}"); w("nm", f"={cell('ni')}/{cell('rev')}")
        P.cell(R["mkt"], 2, "線 6 計算頁逐年需求（2030 與下游取數相同）；情境 A＝高、B＝基準、C＝低；不進營收公式")
        P.cell(R["shr"], 2, "Ouster 出貨（千顆）÷ 線 6 需求（萬顆 ×10）；Ouster 主要市場多在線模型口徑外")
        P.cell(R["lu"], 2, "FY2026 假設（Q3'26 逾 7,000 顆）；之後＝前一年 ×(1＋年增 × 衰減^(年−2027))")
        P.cell(R["lasp"], 2, "FY2026＝LiDAR 營收 ÷ 出貨（推導）；之後 ×(1 − 年降幅〔線 6〕)")
        P.cell(R["lid"], 2, "FY2026＝產品營收 − 相機（殘差）；之後＝出貨 × ASP")
        P.cell(R["cam"], 2, "FY2026 假設；之後＝前一年 ×(1＋年增 × 衰減^(年−2027))")
        P.cell(R["roy"], 2, "FY2026＝前九個月＋第四季公司估計；之後為固定假設")
        P.cell(R["rev"], 2, "FY2026＝前九個月實績＋第四季指引")
        P.cell(R["cogs"], 2, "FY2026＝前九個月＋第四季產品營收 ×(1 − 產品毛利率)；之後＝產品營收 ×(1 − 產品毛利率)；權利金無成本")
        P.cell(R["ox"], 2, "FY2026＝前九個月＋第四季假設；之後＝前一年 ×(1＋年增)")
        P.cell(R["oi"], 2, "FY2027 起＝收益率 × 前一年末淨現金（只計正值）")
        P.cell(R["tax"], 2, "FY2026＝前九個月（第四季假設 0）；之後只對正的稅前利益課稅")
        P.cell(R["da"], 2, "FY2026＝前九個月 ×4/3；之後＝比率 × 營收")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率；股份支付不加回（視為成本）")
        P.cell(R["ncash"], 2, "FY2026＝2026-09-30 淨現金＋第四季自由現金流；之後＋自由現金流扣股利＋業外收入")
        for k in ("gr", "gm", "pgm", "opm", "nm", "nig", "shr"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%" if k != "shr" else "0.00%"
        for k in KEYS:
            if k in ("gr", "gm", "pgm", "opm", "nm", "nig", "shr", "eps", "chk", "chk2"): continue
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "#,##0.0"
        for y in YRS: P[f"{COL[y]}{R['eps']}"].number_format = "0.00"
        PR[s] = R; rr = b + len(LABS) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "lid", "cam", "prod", "roy", "fcfad", "lu"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），美元，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；股權價值為負時依有限責任取 0"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬美元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（借款＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g（上限 3% 與 rf 取小）"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30）＝現金部位 − 借款 − 租賃"; D["B10"] = "=cash_v-debt_v-lease_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "檢查：淨現金 − 資產負債表重算（應為 0）"; D["B12"] = f"=ROUND(dcf_nc-(In!E{KR['cash_v']}-In!E{KR['debt_v']}-In!E{KR['lease_v']}),6)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 14
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}E" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}-MAX(0,{c}{b})*tax_w"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},6)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
            for q in (0, 1, 2, 3, 4, 5, 9): D[f"{c}{b+q}"].number_format = "#,##0.0"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期現金流（2026 年第四季自由現金流）", f"=PL!F{R['fcff']}-fcf_9m"),
                 ("股權價值（百萬美元）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，美元）", f"=MAX(0,B{t+7})/sh_v"),
                 ("DCF 情境價值推到 12 個月後（美元；×(1＋ke)^t − 期間股利）", f"=B{t+8}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+3}>=0,B{t+10}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(G{b+1}>0,B{t+2}/G{b+1},\"N/M\")"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（美元，推到 12 個月後）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6})/sh_v*(1+ke)^t_tgt-dps_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 9, ps=t + 8, ev=t + 4, tvs=t + 10, alt=t + 13, chk=b + 6, stub=t + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+9}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 64

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價（美元）：DCF（權重見 In 頁，基準一半）＋ Comparable（EV ÷ 營收；其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後（美元）", [f"=dcf_{s}" for s in SC], "DCF 頁")
    cf = lambda s, k: f"PL!H{PR[s][k]}"
    r_cu = vrow("Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2028 營收 ＋ FY2027 年底淨現金（美元）", [f"=MAX(0,ev_med*{cf(s,'rev')}+PL!G{PR[s]['ncash']})/sh_v" for s in SC],
                "取用年度 FY2028：目標價是 2027 年 12 月的價格，同業倍數的分母是「未來 12 個月」營收，到那時就是 FY2028；淨現金同步取 FY2027 年底（已扣 2027 年燒掉的現金）。速騰是近四季倍數，嚴格說應乘 FY2027，但中位數由其他三家與它共同決定，未另拆")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"=MAX(0,ev_med*rel_k*{cf(s,'rev')}+PL!G{PR[s]['ncash']})/sh_v" for s in SC], "相對倍數係數基準 1.00（未調整）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note="", fmt=None):
        nonlocal vr
        V.cell(vr, 1, lab); c = V.cell(vr, 2, f); V.cell(vr, 6, note)
        if fmt: c.number_format = fmt
        vr += 1; return vr - 1
    r_tp = one("加權目標價（美元）", f"=E{r_tps}", "", "#,##0.00"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權，美元）", f"=E{r_dcf}", "", "#,##0.00")
    r_cmpt = one("Comparable 目標價（EV ÷ 營收，情境加權，進加權，美元）", f"=E{r_ca}", "", "#,##0.00")
    r_cmpu = one("Comparable 目標價（未調整，情境加權，美元）", f"=E{r_cu}", "", "#,##0.00")
    r_px = one("現價（In 頁 px，美元）", "=px", "", "#,##0.00")
    r_up = one("上檔空間", f"=B{r_tp}/px-1", "", "0.0%"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬美元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}", "", "#,##0.0")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    nb = PR["B"]["ncash"]
    r_lq = one("期間流動性：情境 B 最低年末淨現金（FY2026 至 FY2030，百萬美元；不含新增增資）", f"=MIN(PL!F{nb}:J{nb})", "第 10 節第 55 條；為正表示期間不需新增增資", "#,##0.0")
    nc_ = PR["C"]["ncash"]
    r_lqc = one("期間流動性：情境 C 最低年末淨現金（FY2026 至 FY2032，百萬美元；不含新增增資）", f"=MIN(PL!F{nc_}:L{nc_})", "", "#,##0.0")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100", "", "0.0")
    r_bnd = one("翻轉目標價：升一級／降一級（美元）", f'=IF(B{r_up}>0.5,"無（已是最高級）",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"0.00"))&"／"&IF(B{r_up}<-0.5,"無（已是最低級）",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"0.00"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)", "", "+0.0%;-0.0%")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)", "", "+0.0%;-0.0%")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px", "", "+0.0%;-0.0%")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt", "", "0.00")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬", "0.00")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_evs = one("現行 EV ÷ 未來 12 個月營收：Ouster", "=ev_self", "分母：市值 ÷ 資料商 Forward PS", "0.00")
    r_evm = one("同業 EV ÷ 營收中位數（4 家）", "=ev_med", "", "0.00")
    r_rel = one("現行相對倍數（Ouster ÷ 同業中位數）", "=ev_self/ev_med", "無 10 年比值（未取得）；要讓 Comparable 等於現行市值，相對倍數係數須約等於本列", "0.00")
    r_sg1 = one("子群中位數（純展示）：LiDAR（禾賽、速騰）", "=MEDIAN(ev_hsai,ev_rs)", "第 10 節第 18 條", "0.00")
    r_sg2 = one("子群中位數（純展示）：感知晶片與系統（Mobileye、Ambarella）", "=MEDIAN(ev_mbly,ev_amba)", "", "0.00")
    r_ipe = one("隱含 EV ÷ FY2027 營收（加權目標價，情境 B 營收）", f"=(B{r_tp}*sh_v-dcf_nc)/PL!G{PR['B']['rev']}", "分母：模型情境 B FY2027 營收", "0.00")
    r_pxrev = one("現價隱含 EV ÷ FY2027 營收（情境 B 營收）", f"=(px*sh_v-dcf_nc)/PL!G{PR['B']['rev']}", "", "0.00")
    r_pe = one("隱含 P/E：加權目標價 ÷ 情境 B FY2030 EPS", f'=IF(PL!J{PR["B"]["eps"]}>0,B{r_tp}/PL!J{PR["B"]["eps"]},"N/M（情境 B FY2030 仍虧損）")', "分母：模型情境 B FY2030 EPS", "0.0")
    r_cons = one("市場共識目標價（顯示用；賣方平均，美元；6 位，資料商頁面 2026-11-21）", "=tp_cons", "只作對照，不進模型", "#,##0.00")
    r_pai = one("實體 AI 分部占合併營收：依地圖分組（線 6 感知零組件，整家）", 1, "Ouster 營收全部為感測器（LiDAR、相機）與其專利權利金，地圖整家歸線 6；五線歸因（工業機器人、人形、AMR、智慧車、Robotaxi）口徑的占比未揭露（公司不揭露垂直市場比重）", "0%")
    V.cell(r_up, 2).number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for L in "BCD": V[f"{L}{r_gate}"].number_format = "#,##0.0"
    V.column_dimensions["A"].width = 74; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, gj=r_gj, wk=r_wk, evs=r_evs, evm=r_evm, rel=r_rel, sg1=r_sg1, sg2=r_sg2, ipe=r_ipe, lq=r_lq, lqc=r_lqc, px=r_px, vg=r_vg,
              cons=r_cons, pai=r_pai, pxrev=r_pxrev)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司指引、長期框架、實績、市場共識與線模型同口徑對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或對照", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2027 營收（模型）vs 現價隱含的未來 12 個月營收（市值 ÷ Forward PS 6.21）", f"=PL!G{B_['rev']}", "=px*sh_v/6.21", "Forward PS 為資料商共識（Interested-party）；兩者口徑不同（FY2027 對 2026-11 起 12 個月），模型較晚一季"),
          ("FY2027 營收（模型）vs 賣方共識（3 位，資料商頁面 2025-04，過期）", f"=PL!G{B_['rev']}", "=cs_rev_fy27", "過期資料，只作歷史對照"),
          ("FY2027 營收年增（模型）vs 公司長期框架下緣（30%）", f"=PL!G{B_['gr']}", 0.30, "框架為 30–50%（Interested-party，" + "2026-03-02 全年新聞稿）；差為負＝模型基準低於框架"),
          ("FY2027 產品毛利率（模型）vs 公司長期框架上緣（40%）", f"=PL!G{B_['pgm']}", 0.40, "框架 35–40%（不含權利金）；2026 前九個月實績 42.8%"),
          ("FY2027 營業費用年增（模型）vs 公司長期框架上緣（8%）", f"=PL!G{B_['ox']}/PL!F{B_['ox']}-1", 0.08, "框架以 2025 年為基期 5–8%"),
          ("FY2026 營業費用年增（模型）vs 公司說法上緣（8%，排除一次性）", f"=PL!F{B_['ox']}/h_ox_25-1", 0.08, "模型含就業稅退款與一次性併購成本前後的全部 GAAP 費用，口徑不同"),
          ("2026 年第四季營業利益（模型隱含）vs Q3'26 實績", f"=PL!F{B_['op']}-q9m_op", f"=Q!E{QR['op']}", "第四季營收較第三季多約 3"),
          ("FY2027 LiDAR 出貨（千顆）vs 公司產能（2027 年底年化 100 千顆）", f"=PL!G{B_['lu']}", 100, "公司說明產能不是出貨承諾"),
          ("FY2030 LiDAR 出貨占線 6 五線 LiDAR 需求", f"=PL!J{B_['shr']}", f"=PL!F{B_['shr']}", "對照欄為 FY2026；線 6 需求以車用為主，Ouster 多在口徑外"),
          ("FY2030 LiDAR 與解決方案營收（模型）÷ 線 6 LiDAR 市場規模 2030（基準）", f"=PL!J{B_['lid']}/lmkt_fy30", 0, "線 6 市場規模（百萬美元，五線歸因、不含割草機、測繪、國防）；Ouster 營收含口徑外需求與解決方案，比值只作量級對照"),
          ("LiDAR ASP 年降幅（情境 B）vs 線 6 基準", "=asd_B", LASD["b"], "照取線 6 基準；Ouster 工業 LiDAR 單價約 6,000 美元級，遠高於線 6 基準 180 美元"),
          ("加權目標價（美元）vs 賣方平均目標價", f"=Val!B{r_tp}", "=tp_cons", "賣方以營收高成長延續與實體 AI 敘事溢價為前提；本模型以同業營收倍數與 GAAP 現金流計價"),
          ("2026 前九個月自由現金流 vs 增資淨額", "=fcf_9m", "=q9m_eq", "前九個月現金消耗約 60，增資約 290；現金部位由 208.6 增至 419.8")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
        for c in "BCD": RC[f"{c}{i}"].number_format = "#,##0.00"
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式分批格點搜尋後線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高或指定值），整本重建並以 LibreOffice 重算後讀加權目標價（不是閉式近似）；結果為常數快照"
    SE["A2"] = "build_id"; SE["A3"] = "模型狀態"; SE["A4"] = "In 頁輸入指紋（Sens 計算時）"; SE["A5"] = "In 頁輸入指紋（本檔即時）"
    SE["D5"] = f"=SUMPRODUCT(In!E4:E{LAST_IN},ROW(In!E4:E{LAST_IN}))"
    hdr(SE, 7, ["驅動", "設定", "鍵", "輸入值", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "情境 B 收支合計（百萬美元）", "投資建議（套收支關卡）"])
    if sens:
        SE["D2"] = sens["build_id"]; SE["D4"] = sens["fp"]
        SE["D3"] = f'=IF(AND(ABS(D5-D4)<1E-6,ABS(Val!B{r_tp}-{sens["base"]["tp"]})<0.0001),"CURRENT","STALE")'
        sr = 8
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            if isinstance(cs.get("val"), (int, float)): SE.cell(sr, 4, cs["val"])
            SE.cell(sr, 5, cs["tp"]).number_format = "0.00"; SE.cell(sr, 6, cs["tp"] / sens["base"]["tp"] - 1).number_format = "+0.0%;-0.0%"
            SE.cell(sr, 7, cs["dcf"]).number_format = "0.00"
            SE.cell(sr, 8, (cs["dcf"] / sens["base"]["dcf"] - 1) if sens["base"]["dcf"] > 0 else 0).number_format = "+0.0%;-0.0%"
            SE.cell(sr, 9, cs["rt"]); SE.cell(sr, 10, cs["gate"]).number_format = "#,##0.0"; SE.cell(sr, 11, cs["rec"]); sr += 1
        sr += 1
        SE.cell(sr, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（第 10 節第 32 條）。情境專屬驅動以「情境 B 改為敏感度低／高」呈現，情境 A／C 不動。")
        SE.cell(sr + 1, 1, "說明：折舊、資本支出隨營收等比例（第 44 條）。相對倍數係數基準 1.00，高案為現行相對倍數。tp_cons、cs_rev_fy27 只作對照，不列案例。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 40

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = f"對帳 — 本模型使用的線層級變數（讀 {LINE_REL} 的「下游取數」頁，另讀同檔計算頁逐年需求與輸入頁單價年降幅；與線模型不一致的自設值標明理由）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（低／基準／高）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    def lv(d): return f"{d['lo']:,.1f}／{d['b']:,.1f}／{d['hi']:,.1f}"
    rec = [("LiDAR 需求量 2030", "6 共用零組件", lv(LINE[LDEM]), "萬顆", "五線歸因（工業機器人含協作、人形、AMR、智慧車、Robotaxi；不含割草機等）", lref(LDEM, "B") + "：C、D 欄", "Derived", "In ldem_fy30_A／B／C → PL 對照列（Ouster 出貨占線需求）；不進營收公式", "一致（A＝高、B＝基準、C＝低）"),
           ("LiDAR 需求量 2026–2029、2031–2032", "6 共用零組件", "見 In 頁 ldem_fy*", "萬顆", "同上", f"{LINE_REL} 計算!C65:I65（低）、C132:I132（基準）、C199:I199（高）；不在下游取數頁", "Derived", "PL 對照列", "照取；2030 值與下游取數相同（建置時核對）"),
           ("LiDAR 市場規模 2030", "6 共用零組件", lv(LINE[LMKT]), "百萬美元", "五線歸因", lref(LMKT, "B") + "：C、D 欄", "Derived", "In lmkt_fy30 → Recon 量級對照", "一致"),
           ("LiDAR 單價年降幅", "6 共用零組件", f"{LASD['lo']:.0%}／{LASD['b']:.0%}／{LASD['hi']:.0%}", "%/年", "線 6 LiDAR 單價路徑（2026 基準 180 美元／顆）", iref("G") + "：G、H、I 欄；不在下游取數頁", "Derived", "In asd_A／B／C → PL LiDAR ASP（情境 A 讀低降幅、C 讀高降幅）", "照取；但線模型單價口徑（車用與機器人 LiDAR，約 180 美元）與 Ouster 工業 LiDAR（約 6,000 美元級）差距大，降幅是否適用未驗證"),
           ("Ouster LiDAR 出貨年增", "6 共用零組件", "25%／50%／70%（C／B／A）", "%", "本模型自設", "線模型無 Ouster 份額（份額頁只列禾賽、速騰）", "Assumed", "In lug_A／B／C → PL LiDAR 出貨", "不一致（自設）：線 6 需求 2026→2027 基準 +59%，以車用為主；Ouster 主要市場（工業、測繪、國防、智慧基礎設施）不在線模型口徑內，故不套用線需求成長"),
           ("AMR、人形每台 LiDAR 用量", "6 共用零組件", "未讀", "顆/台", "線 6 輸入頁", f"{LINE_REL} 輸入頁", "—", "無：Ouster 未揭露機器人用途出貨量，無法以用量推導", "不適用"),
           ("實體 AI 分部占營收與估值（第四批補充第 5 點）", "—", "100%（整家屬線 6）", "%", "地圖分組：感知零組件；五線歸因口徑占比未揭露", "Val 頁「實體 AI 分部占合併營收」列", "Derived", "評等由 LiDAR 與解決方案營收（占產品營收約九成）的成長、產品毛利率與營業費用增速決定", "—")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 34; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("中國 LiDAR 廠商降價與工業、機器人市場競爭（禾賽、速騰機器人 LiDAR 出貨快速成長）", "部分（ASP 年降幅讀線 6、情境 C 出貨年增低）", "Ouster 工業 LiDAR 單價與中國廠差距大，降幅未驗證", "季度出貨量與產品營收（推算 ASP）"),
             ("美國國防與政府採購的非中國供應商政策（正面：Blue UAS、NDAA 合規）", "否", "相關營收未揭露；可能支持相對倍數溢價（Sens：相對倍數係數高案）", "國防訂單公告、法說會垂直市場說明"),
             ("持續增資稀釋（2026 前九個月承銷與 ATM 淨額約 290）", "部分（評價日股數高案；年末淨現金列）", "公司稱不需新增資本即可達成營運目標（Interested-party）", "季度股數、ATM 使用量"),
             ("股份支付占營收比重高（2026 前九個月 30.4，占營收約 19%）", "是（GAAP 營業費用含股份支付；FCFF 不加回）", "", "季度股份支付"),
             ("權利金收入的持續性（FY2025 22.8 主要為一次性）", "是（FY2027 起固定假設，區間 2–14）", "授權合約內容未揭露", "季度權利金營收"),
             ("StereoLabs 整合與相機營收", "部分（相機子列為假設）", "相機營收未揭露", "公司是否開始揭露相機營收"),
             ("產能擴張（與 Benchmark 合作，2027 年底年化 10 萬顆）的資本支出與存貨", "部分（資本支出比率、營運資金比率）", "擴產金額未揭露", "季度資本支出、存貨"),
             ("關稅（Q2'26 含前期關稅退款約 5）", "否", "關稅政策變動不可預測", "季度產品毛利率")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 54; RK.column_dimensions["C"].width = 60

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([Q3R, CALL, FY25, FY24, STL, SAST, SAFC, HZN, YCL, UST, LINE_REL + "（下游取數、計算、輸入）", "physical_ai/map/profiles/OUST.md（背景）",
                            "physical_ai/hesai、physical_ai/mobileye 模型 In 頁（同業 β）",
                            "本輪未能直接讀取：SEC 8-K 原文頁（權限請求逾時）；改用 Earnings Whispers 轉載全文核對"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    Bp = PR["B"]
    RD["A1"] = f'="Ouster（OUST）個股模型 {VER}｜build_id "&Sens!D2&"｜資料截止日 2026-11-29｜成品日 2026-12-24｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'
    RD["A2"] = '="資料截止日 2026-11-29（財報為 2026 年第三季業績，2026-11-03）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 美元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Ouster 的股價由「LiDAR 出貨成長能否快過單價下滑、並讓營收增速遠高於營業費用增速，使 GAAP 虧損收斂」決定——LiDAR 營收＝出貨量 × ASP（ASP 年降幅讀線 6），相機（StereoLabs）與權利金為次要；現價對應的營收倍數遠高於同業，等於市場已預付高成長"
    RD["A4"] = (f'="在情境 B FY2026 營收 "&TEXT(PL!F{Bp["rev"]},"#,##0.0")&" 百萬美元（前九個月實績＋第四季指引中點）、FY2027 LiDAR 出貨年增 "&TEXT(lug_B,"0%")&"、ASP 年降 "&TEXT(asd_B,"0%")&"（線 6 基準）、產品毛利率 "&TEXT(pgm_B,"0%")&"、營業費用年增 "&TEXT(oxg_B,"0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 美元（DCF "&TEXT(Val!B{r_dcft},"0.00")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 百萬美元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 美元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"；現行 EV ÷ 未來 12 個月營收 "&TEXT(Val!B{r_evs},"0.00")&" 倍、同業中位數 "&TEXT(Val!B{r_evm},"0.00")&" 倍（相對 "&TEXT(Val!B{r_rel},"0.00")&"）"'
    RD["A6"] = "失效條件（可觀察）：季度營收年增連兩季低於 25%；產品毛利率連兩季低於 35%；季度 GAAP 營業費用超過 52 百萬美元而營收未達 75 百萬美元；季度 LiDAR 出貨連兩季低於 7,000 顆；現金部位跌破 250 百萬美元"
    RD["A7"] = "範圍：不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。垂直市場（工業、機器人、智慧基礎設施、汽車、國防）營收比重未揭露，未分拆；LiDAR 與相機營收公司未分別揭露（相機為假設、LiDAR 為殘差）；FY2024 以前 LiDAR 出貨量未取得；權利金不預測成長；未建新增增資與稀釋。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = f'="實體 AI 比重：依地圖分組，Ouster 整家屬線 6 共用零組件（感知 LiDAR 與相機，占營收 "&TEXT(Val!B{r_pai},"0%")&"）；五線歸因（工業機器人、人形、AMR、智慧車、Robotaxi）口徑的占比公司未揭露。評等由 LiDAR 與解決方案營收的成長、產品毛利率與營業費用增速決定"'
    RD["A9"] = (f'="問：營收增速能否遠高於費用增速、讓 GAAP 虧損收斂？答：情境 B 營業利益 FY2026 "&TEXT(PL!F{Bp["op"]},"#,##0.0")&" → FY2028 "&TEXT(PL!H{Bp["op"]},"#,##0.0")&" → FY2030 "&TEXT(PL!J{Bp["op"]},"#,##0.0")&" 百萬美元（營業利益率 "&TEXT(PL!J{Bp["opm"]},"0.0%")&"）；情境 A FY2030 為 "&TEXT(PL!J{PR["A"]["op"]},"#,##0.0")&"、情境 C 為 "&TEXT(PL!J{PR["C"]["op"]},"#,##0.0")&"。問：現金撐得住嗎？答：情境 B FY2026–30 自由現金流合計 "&TEXT(Val!C{r_gate},"#,##0.0")&" 百萬美元，期間最低年末淨現金 "&TEXT(Val!B{r_lq},"#,##0.0")&" 百萬美元；情境 C 到 FY2032 最低 "&TEXT(Val!B{r_lqc},"#,##0.0")&"。問：現價隱含什麼？答：現價對 FY2027 營收（情境 B）的 EV 倍數 "&TEXT(Val!B{r_pxrev},"0.0")&" 倍，同業中位數 "&TEXT(Val!B{r_evm},"0.00")&" 倍。"')
    RD["A10"] = (f'="相對公司說法：公司長期框架為營收年增 30–50%、GAAP 毛利率 35–40%、營業費用年增 5–8%；模型情境 B FY2027 營收年增 "&TEXT(PL!G{Bp["gr"]},"0%")&"（"&IF(PL!G{Bp["gr"]}<0.3,"低於","在")&"框架下緣）；賣方平均目標價 "&TEXT(tp_cons,"0.00")&" 美元，加權目標價"&IF(Val!B{r_tp}<tp_cons,"低於","高於")&"它 "&TEXT(ABS(Val!B{r_tp}/tp_cons-1),"0%")')
    s_last = 7 + len(sens["cases"]) if sens else 8
    RD["A11"] = (f'="收支關卡的穩健性：情境 B 合計 "&TEXT(Val!C{r_gate},"#,##0.0")&" 百萬美元，相當於 FY2026–30 累計營收的 "&TEXT(Val!C{r_gate}/SUM(PL!F{Bp["rev"]}:J{Bp["rev"]}),"+0.0%;-0.0%")&"；敏感度 "&COUNTA(Sens!K8:K{s_last})&" 案中有 "&COUNTIF(Sens!I8:I{s_last},"強力放空")&" 案的估值評等為強力放空、"&COUNTIF(Sens!I8:I{s_last},"放空")&" 案為放空"')
    if sens:
        fr = {c["drv"].split("（")[0]: 8 + i for i, c in enumerate(sens["cases"])}
        kr = {(c["key"] + ("_lo" if c["drv"].endswith("（低）") else "_hi" if c["drv"].endswith("（高）") else "")): 8 + i for i, c in enumerate(sens["cases"])}
        rw, rt2 = fr[FLIP_WACC], fr[FLIP_TOP2]
        ends = [kr[k] for k in ("ev_med_hi", "rel_k_hi", "w_C", "w_A") if k in kr] + [rw, rt2]
        anyflip = "OR(" + ",".join(f"Sens!I{r}<>Val!B{r_rt}" for r in ends) + ")"
        RD["A12"] = (f'="評等穩健性："&IF({anyflip},"不穩健（基準估值評等"&Val!B{r_rt}&"只在點值成立）","穩健")&"。翻轉條件：WACC 由 "&TEXT(wacc-wacc_adj,"0.00%")&" 降到 9% 時加權目標價 "&TEXT(Sens!E{rw},"0.00")&" 美元（上檔 "&TEXT(Sens!E{rw}/px-1,"+0.0%;-0.0%")&"），估值評等為"&Sens!I{rw}&"；同業倍數改取最高兩家的中位數（"&TEXT(Sens!D{rt2},"0.00")&" 倍，基準 "&TEXT(ev_med,"0.00")&" 倍）時 "&TEXT(Sens!E{rt2},"0.00")&" 美元（上檔 "&TEXT(Sens!E{rt2}/px-1,"+0.0%;-0.0%")&"），估值評等為"&Sens!I{rt2}&"。"')
    wb.save(path)
    return VR, PR, DR, NAMES

# ---------------- 線變數 In 列（逐年需求；放在 B 節之後讀；以函式插入避免列序混亂） ----------------
def _add_line_rows():
    idx = next(i for i, r in enumerate(ROWS) if r[0] == "fade_lu") + 1
    new = []
    for y in range(2026, 2033):
        for s in SC:
            k = LIDX[s]
            src = cref(k, y) if y != 2030 else lref(LDEM, "BCD"[["lo", "b", "hi"].index(k)])
            new.append((f"ldem_fy{y % 100}_{s}", f"情境 {s}：線 6 五線歸因 LiDAR 需求量 {y}（{'高' if s == 'A' else '基準' if s == 'B' else '低'}；只作對照）", "萬顆", None, LDY[k][y], None, "Derived", src, "照取線模型；不進營收公式（PL 對照列與 Recon）"))
    new.append(("lmkt_fy30", "線 6 五線歸因 LiDAR 市場規模 2030（基準）", "US$m", None, LINE[LMKT]["b"], None, "Derived", lref(LMKT), "只作量級對照（Recon）"))
    for j, row in enumerate(new): ROWS.insert(idx + j, row + ("",))
_add_line_rows()
LABOF = {r[0]: r[1] for r in ROWS if r[0] != "sec"}

# ---------------- 重算與讀值 ----------------
LO = "file://" + os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_ouster_profile")
def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for attempt in range(2):
        try:
            subprocess.run(["soffice", f"-env:UserInstallation={LO}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + srcs,
                           check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=295)
            break
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", "lo_ouster_profile"])
            if attempt: raise
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value, gate=V[f"C{VR['gate']}"].value, rec=V[f"B{VR['rec']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        d["alt_dcf"] = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_tp"] = wd * d["alt_dcf"] + (1 - wd) * d["cmp"]
        d["fp"] = wb["Sens"]["D5"].value
    return d

def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="ou_"); paths = []; VRs = {}
    for n, (tag, ov) in enumerate(ovs):
        p = os.path.join(d, f"c_{n}.xlsx"); VR, _, DR, _ = build(p, ov); paths.append(p); VRs[tag] = (VR, DR)
    outs = []
    for i in range(0, len(paths), 25):
        outs += recalc_many(paths[i:i + 25], os.path.join(d, "o"))
    res = {}
    for (tag, _), o in zip(ovs, outs):
        VR, DR = VRs[tag]; res[tag] = read_vals(o, VR, DR if tag == "base" else None)
    shutil.rmtree(d, ignore_errors=True); return res

def in_row(k):
    for row in ROWS:
        if row[0] == k: return row
    raise KeyError(k)
def in_val(k, col): return in_row(k)[{"lo": 3, "base": 4, "hi": 5}[col]]

def rating(u): return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

SHORT = {"rev_q4_B": "第四季營收（情境 B）", "roy_q4": "第四季權利金", "cam_fy26": "FY2026 相機營收", "lu_fy26": "FY2026 LiDAR 出貨量", "pgm_q4": "第四季產品毛利率", "ox_q4": "第四季營業費用",
         "oi_q4": "第四季業外淨額", "fcf_q4": "第四季自由現金流", "lug_B": "LiDAR 出貨年增 FY2027（情境 B）", "fade_lu": "LiDAR 出貨年增衰減係數", "asd_B": "LiDAR ASP 年降幅（情境 B，線 6）",
         "cmg_B": "相機營收年增（情境 B）", "fade_cm": "相機年增衰減係數", "roy_lt": "FY2027 起權利金", "pgm_B": "產品毛利率（情境 B）", "pgm_adj": "產品毛利率平移（三情境）",
         "oxg_B": "營業費用年增（情境 B）", "oxg_adj": "營業費用年增平移（三情境）", "int_r": "現金收益率", "tax_w": "所得稅率", "sh_v": "評價日股數", "erp": "股權風險溢酬", "beta": "β",
         "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC ±1pt", "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "營運資金增加 ÷ 營收增量",
         "w_dcf": "DCF 權重", "ev_med": "同業 EV ÷ 營收倍數", "rel_k": "相對倍數係數"}
SKIP = {"tp_cons", "cs_rev_fy27"}

def write_readme(path, VR, PR, DR, sens, revs, scan, checks=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    IV = {I.cell(r, 1).value: I.cell(r, 5).value for r in range(4, I.max_row + 1) if I.cell(r, 1).value}
    f2 = lambda x: f"{x:,.2f}"; f1 = lambda x: f"{x:,.1f}"; pc = lambda x: f"{x*100:+.1f}%"
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    gate = [g(f"{c}{VR['gate']}") for c in "BCD"]
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['ca'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {f1(gate[i])} |" for i, s in enumerate(SC))
    def yr(s, k, fmt="{:,.1f}"):
        out = []
        for y in YRS:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rts = sorted(set(c["rt"] for c in sens["cases"]))
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']} | {r['note']} |" for r in revs)
    sens_by = {c["key"] + ("_lo" if c["drv"].endswith("（低）") else "_hi" if c["drv"].endswith("（高）") else ""): c for c in sens["cases"]}
    def sc(k): c = sens_by.get(k); return f"{f2(c['tp'])} 美元（上檔 {pc(c['up'])}，{c['rt']}）" if c else "—"
    ends = [sens_by[k]["rt"] for k in ("ev_med_hi", "rel_k_hi", "w_C", "w_A") if k in sens_by]
    base_rt = g(f"B{VR['rt']}")
    robust = (f"端點案例（同業倍數高案、維持現行相對倍數、只看情境 C、只看情境 A）的估值評等都是{base_rt}（區間穩健性：穩健）。" if all(e == base_rt for e in ends) else
              f"端點案例（同業倍數高案、維持現行相對倍數、只看情境 C、只看情境 A）的估值評等為{'、'.join(ends)}；基準估值評等{base_rt}只在點值成立（區間穩健性：不穩健）。")
    tpl = lambda k: g(f"B{VR[k]}")
    pev = tpl("pe"); pes = pev if isinstance(pev, str) else format(pev, ".1f") + " 倍"
    ck = "\n".join(f"| {a} | {b} | {c} |" for a, b, c in (checks or []))
    _P = lambda s, r, c: wb["PL"][f"{c}{PR[s][r]}"].value
    old_c = sum(w * max(0, tpl("evm") * _P(s, "rev", "G") + wb["DCF"][f"B{DR[s]['stub']}"].value + wb["DCF"]["B10"].value) / IV["sh_v"] for s, w in (("A", 0.25), ("B", 0.5), ("C", 0.25)))
    old_t = (dcf + old_c) / 2
    txt = f"""# physical_ai/ouster — Ouster（OUST，Nasdaq）個股模型 {VER}

{RD['A2'].value}｜build_id `{sens['build_id']}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

報表與股價皆為美元、US GAAP。所屬線：線 6 共用零組件（感知：LiDAR；`physical_ai/lines/components/`），下游涉及 Robotaxi、智慧車、倉儲與機器人。本 README 的數字由 `build_ouster.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** 垂直市場（工業、機器人、智慧基礎設施、汽車、國防）營收比重公司未揭露，未分拆；LiDAR 與相機（StereoLabs）營收公司未分別揭露——相機為假設值、LiDAR 為殘差，FY2026 LiDAR ASP 是推導值；FY2024 以前 LiDAR 出貨量未取得；2026 年 Q1、Q2 的所得稅與 LiDAR 出貨未取得；未歸屬 RSU 數量、應付帳款未取得；權利金不預測成長；新增增資與稀釋未建模（年末淨現金列只顯示不增資時的現金軌跡）；SEC 8-K 原文頁本輪無法直接讀取，季報數字以轉載的新聞稿全文核對（單一路徑）；賣方共識只有資料商彙整、兩個頁面不一致。

**{RD['A8'].value}**

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

命題回覆：{RD['A9'].value}

{RD['A11'].value}。

{RD['A10'].value}。

**結論的證據邊界：** DCF 三情境為 {f2(g('B'+str(VR['dcfr'])))}／{f2(g('C'+str(VR['dcfr'])))}／{f2(g('D'+str(VR['dcfr'])))} 美元（股權價值為負的情境依有限責任取 0），情境加權 {f2(dcf)} 美元（{pc(dcf/IV['px']-1)}）；只看 Comparable 為 {f2(cmp_)} 美元（{pc(cmp_/IV['px']-1)}）；只看情境 B：{sc('w_B')}；只看情境 A：{sc('w_A')}；只看情境 C：{sc('w_C')}。Comparable 用同業 EV ÷ 營收中位數 {tpl('evm'):.2f} 倍（Analogy；Mobileye／Ambarella／禾賽／速騰為 {IV['ev_mbly']:.2f}／{IV['ev_amba']:.2f}／{IV['ev_hsai']:.2f}／{IV['ev_rs']:.2f} 倍），Ouster 現行 {tpl('evs'):.2f} 倍（相對 {tpl('rel'):.2f}）。同業倍數取最高的 Ambarella：{sc('ev_med_hi')}；維持現行相對溢價（係數 {sens['rel_now']:.2f}）：{sc('rel_k_hi')}。{robust}

**{RD['A12'].value}**

結論主要建立在 Analogy（同業倍數）與 Assumed（出貨年增、產品毛利率、營業費用增速）輸入上；Verified 的實績錨定 FY2023–FY2025 與 2026 前三季，Interested-party 的第四季指引錨定 FY2026。

## 估值（評價日 2026-12-31；目標時點約 12 個月；美元）
| 情境 | DCF（推到 12 個月後） | Comparable（EV ÷ 營收 × FY2028 營收） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，百萬美元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 美元**（DCF {f2(dcf)}、Comparable {f2(cmp_)}），現價 {IV['px']:.2f}（{str(IV['px_date'])[:10]} 收盤），上檔 {pc(up)}，估值評等 **{tpl('rt')}**；收支關卡 {tpl('gj')}（情境 B {f1(gate[1])} 百萬美元）→ 投資建議 **{tpl('rec')}**。情境 B 期間最低年末淨現金 {f1(tpl('lq'))} 百萬美元、情境 C 到 FY2032 最低 {f1(tpl('lqc'))}（皆不含新增增資）。賣方平均目標價 {IV['tp_cons']:.2f} 美元（6 位，資料商頁面 2026-11-21，只作對照）。
- 方法：DCF 標準版 FCFF（WACC／ke／g／RONIC＝{tpl('wk')}）50%＋Comparable 50%（同業 4 家 EV ÷ 未來 12 個月營收中位數 × 相對倍數係數 1.00〔未調整〕× FY2028 營收＋FY2027 年底淨現金）。取 FY2028 是因為目標價在 2027 年 12 月、倍數看的是之後 12 個月；若照舊版乘 FY2027 營收、加現在的淨現金，Comparable 為 {old_c:.2f} 美元、加權目標價 {old_t:.2f} 美元；Ouster 在情境 B FY2027 仍虧損，前瞻 P/E 不可用，故用 EV ÷ 營收。同業組與 `physical_ai/horizon` 模型相同（股數、淨現金、前瞻營收沿用該模型輸入；禾賽、Mobileye 在本專案另有模型）。
- 隱含 EV ÷ FY2027 營收（加權目標價）{tpl('ipe'):.2f} 倍；現價隱含 {tpl('pxrev'):.2f} 倍；隱含 P/E（÷ 情境 B FY2030 EPS）{pes}。

## 營收與標準損益（情境 B，百萬美元；FY2023–FY2025 實績、FY2026 起模型；US GAAP）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| LiDAR 出貨量（千顆） | {yr('B','lu')} |
| LiDAR ASP（美元／顆） | {yr('B','lasp','{:,.0f}')} |
| 產品：LiDAR 與解決方案 | {yr('B','lid')} |
| 產品：相機（StereoLabs） | {yr('B','cam')} |
| 權利金 | {yr('B','roy')} |
| 營收（合併） | {yr('B','rev')} |
| 營收年增率 | {yr('B','gr','{:.1%}')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 產品毛利率 | {yr('B','pgm','{:.1%}')} |
| 營業費用（GAAP） | {yr('B','ox')} |
| 營業利益 | {yr('B','op')} |
| 稅後淨利 | {yr('B','ni')} |
| EPS（美元） | {yr('B','eps','{:.2f}')} |
| FCFF | {yr('B','fcff')} |
| 年末淨現金（不含增資） | {yr('B','ncash')} |

- 命題模組：LiDAR 出貨 FY2027 起＝前一年 ×(1＋年增 × 衰減^(年−2027))，年增 A／B／C＝{IV['lug_A']:.0%}／{IV['lug_B']:.0%}／{IV['lug_C']:.0%}（Assumed），衰減 {IV['fade_lu']:.2f}；ASP 年降 A／B／C＝{IV['asd_A']:.0%}／{IV['asd_B']:.0%}／{IV['asd_C']:.0%}（線 6 輸入頁低／基準／高，Derived）。相機 FY2026 {IV['cam_fy26']:.1f}（Assumed），之後年增 A／B／C＝{IV['cmg_A']:.0%}／{IV['cmg_B']:.0%}／{IV['cmg_C']:.0%}。權利金 FY2027 起每年 {IV['roy_lt']:.1f}（Assumed）。
- FY2026＝前九個月實績（Q 頁）＋第四季（營收取公司指引上緣／中點／下緣；產品毛利率 {IV['pgm_q4']:.0%}、營業費用 {IV['ox_q4']:.1f} 為假設）。
- 費用：營業費用（GAAP，含股份支付）FY2027 起每年 ×(1＋年增)，A／B／C＝{IV['oxg_A']:.0%}／{IV['oxg_B']:.0%}／{IV['oxg_C']:.0%}（公司長期框架 5–8%，Interested-party）。
- FY2026 的 FCFF 列為公司自由現金流（前九個月實績＋第四季假設，含利息收入）；FY2027 起為 FCFF。業外收入＝現金收益率 × 前一年末淨現金。

## 主要驅動與標記
- LiDAR 出貨年增（`lug_*`）：Assumed（B 區間 25%–55%），錨點為公司長期框架與產能（Interested-party）。
- ASP 年降幅（`asd_*`）：Derived（線 6 輸入頁），口徑差距未驗證。
- 產品毛利率（`pgm_*`）與營業費用年增（`oxg_*`）：Assumed，錨點為公司長期框架（Interested-party）。
- 同業倍數（`ev_med`）與相對倍數係數（`rel_k`）：Derived／Analogy／Assumed。
- 結論主要建立在 Analogy 與 Assumed 輸入上。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| LiDAR 出貨年增 | 季度 LiDAR 出貨量（Q3'26 逾 7,000 顆） |
| ASP 年降幅 | 產品營收 ÷ 出貨量；相機營收若開始揭露可分離 |
| 產品毛利率 | 季度 GAAP 毛利率扣除權利金（Q3'26 39.2%） |
| 營業費用年增 | 季度 GAAP 營業費用（Q3'26 44.5） |
| 第四季與 FY2026 | 2026 年第四季業績（約 2027-02／03）：營收 61–64 |
| Comparable 倍數（Analogy） | 同業 EV ÷ 營收；Ouster 自身倍數是否向同業收斂 |

失效條件：{RD['A6'].value.replace('失效條件（可觀察）：', '')}。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算，格點搜尋後線性內插；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 6（`{LINE_REL}`）：下游取數 `LiDAR 需求量 2030`、`LiDAR 市場規模 2030`（照取，只作對照）；計算頁逐年 LiDAR 需求（列 65／132／199，不在下游取數頁，2030 值核對相同）只作對照列；輸入頁 LiDAR 單價年降幅（G112:I112，不在下游取數頁）進 ASP 推導。
- 不一致（自設並說明）：Ouster LiDAR 出貨年增不套用線 6 需求成長——線 6 需求以車用為主（基準 2026→2027 +59%），Ouster 主要市場（工業、測繪、國防、智慧基礎設施）不在線模型口徑內。線 6 單價口徑（車用與機器人 LiDAR，2026 基準 {LASP26:.0f} 美元）與 Ouster 工業 LiDAR（約 6,000 美元級，推導）差距大，降幅照取但未驗證。
- 線 6 份額頁沒有 Ouster；Ouster FY2030 出貨占線 6 五線需求約 {P[f"J{PR['B']['shr']}"].value:.2%}（情境 B，模型輸出）。

## 核對結果
| 核對 | 結果 | 摘要 |
|---|---|---|
{ck}

## 限制、未取得資料與待查
- 未找到／未取得：垂直市場營收比重、LiDAR 與相機營收拆分、FY2024 以前 LiDAR 出貨量、Q1／Q2'26 LiDAR 出貨與所得稅、未歸屬 RSU 數量、應付帳款、StereoLabs 單獨毛利率、國防相關營收、10 年相對倍數歷史。
- SEC 8-K 原文頁（2026-11-03）本輪無法直接讀取（權限請求逾時）；季報數字取自 Earnings Whispers 轉載的新聞稿全文，FY2025 取 Business Wire 新聞稿，FY2023 取 SEC 8-K（2025-03-20）。
- 賣方共識：同一資料商 statistics 頁（2026-11-21）平均目標價 50.83（6 位），forecast 頁（2025-04-24，過期）平均 14.33；兩頁不一致，只作對照。
- β：Ouster 自身 5 年 β 3.49（資料商）與同業 β 差距大，兩來源中位數 {IV['beta']:.2f}；ke 對 β 敏感。
- rf 沿用本專案其他美股模型取值（逾期，跨模型一致）。DCF 為本模型自寫，公式與 `docs/plan/個股DCF標準規格.md` 相同。
- 現價：{str(IV['px_date'])[:10]} 收盤 {IV['px']:.2f}；2026-11-09 收盤 38.57、11-20 收盤 23.80，兩個月內波動很大。
- 具名儲存格掃描：{scan}。
- 未做：獨立核對（待外層流程）；check_display（無 display_check.json）。

## 檔案
- `build_ouster.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（2026-12-24）：Comparable 改乘 FY2028 營收、淨現金改取 FY2027 年底（舊版乘 FY2027，等於少推一年）；現價 {IV['px']:.2f} 美元；加權目標價 {f2(tp)}、上檔 {pc(up)}、估值評等 {tpl('rt')}、投資建議 {tpl('rec')}。
- v0.1（2026-11-29）：初版；同一收盤價（2026-12-23）下加權目標價 11.50 美元、上檔 -60.1%、強力放空。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(txt)


FLIP_WACC = "翻轉條件：WACC 降到 9%"
FLIP_TOP2 = "翻轉條件：同業倍數取最高兩家的中位數"


def main():
    tmpd = tempfile.mkdtemp(prefix="ou0_"); p0 = os.path.join(tmpd, "b.xlsx"); VR0, _, _, _ = build(p0); o0 = recalc_many([p0], os.path.join(tmpd, "o"))[0]
    wv = openpyxl.load_workbook(o0, data_only=True); rel_now = wv["Val"][f"B{VR0['rel']}"].value
    evmed = wv["Val"][f"B{VR0['evm']}"].value
    wacc0 = wv["DCF"]["B7"].value
    shutil.rmtree(tmpd, ignore_errors=True)
    for i, row in enumerate(ROWS):
        if row[0] == "rel_k": ROWS[i] = row[:5] + (round(rel_now, 4),) + row[6:]
    base = run_cases([("base", {})])["base"]; px0 = PX
    print("基準", base)
    # 讀低／高的數值（公式型低高以重算後值為準）
    tmpd = tempfile.mkdtemp(prefix="ou1_"); p1 = os.path.join(tmpd, "b.xlsx"); build(p1); o1 = recalc_many([p1], os.path.join(tmpd, "o"))[0]
    INV = {r_[0]: r_ for r_ in openpyxl.load_workbook(o1, data_only=True)["In"].iter_rows(values_only=True) if r_[0]}
    shutil.rmtree(tmpd, ignore_errors=True)
    jobs = []; meta = {}
    for row in ROWS:
        if row[0] == "sec" or row[0] in SKIP: continue
        k = row[0]
        for side, ci in (("lo", 3), ("hi", 5)):
            if row[ci] is None: continue
            v = INV[k][ci]; b_ = INV[k][4]
            if not isinstance(v, (int, float)) or abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v}))
            meta[tag] = dict(drv=SHORT[k] + ("（低）" if side == "lo" else "（高）"), set=f"{k}＝{v:.4g}", key=k, val=v)
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
        meta[tag] = dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}", val=None)
    # 翻轉條件案例（獨立核對 2026-11-30）：WACC 9%；同業倍數取最高兩家的中位數
    v = 0.09 - (wacc0 - INV["wacc_adj"][4]); jobs.append(("flip_wacc9", {"wacc_adj": v}))
    meta["flip_wacc9"] = dict(drv=FLIP_WACC, set=f"wacc_adj＝{v:.4f}（WACC＝9.00%）", key="wacc_adj", val=v)
    top2 = sorted(((INV[k][4], lab.split("（")[0].split(" ")[0]) for k, lab, *_ in PEERS), reverse=True)[:2]
    v = statistics.median([x for x, _ in top2]); jobs.append(("flip_top2", {"ev_med": v}))
    meta["flip_top2"] = dict(drv=FLIP_TOP2 + "（" + "、".join(n for _, n in top2) + "）", set=f"ev_med＝{v:.4g}", key="ev_med", val=v)
    res = run_cases(jobs)
    cases = []
    for tag, _ in jobs:
        r = res[tag]; cases.append(dict(**meta[tag], tp=r["tp"], dcf=r["dcf"], cmp=r["cmp"], up=r["up"], rt=r["rt"], gate=r["gate"], rec=r["rec"]))
        print(tag, round(r["tp"], 3), r["rt"])
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", val=None, tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"], rec=("收支不足" if base["gate"] < 0 and rating(up_) in ("買進", "強力買進") else rating(up_))))
    tiers = [0.5, 0.25, -0.25, -0.5]; up0 = base["up"]
    upper = min([t for t in tiers if t > up0], default=None)
    targets = [("目標價＝現價（上檔 0%）", 0.0)] + ([(f"升一級邊界（上檔 {upper:+.0%}）", upper)] if upper is not None else [])
    SOLVE = [("rel_k", 0.5, 6.0, "相對倍數係數（Comparable 相對同業中位數的倍數；DCF 不動）"),
             ("oxg_adj", -0.10, 0.04, "營業費用年增平移（FY2027 起，三情境同動；其他不變，整本重算）"),
             ("lug_B", 0.0, 1.5, "情境 B 的 LiDAR 出貨年增 FY2027（情境 A／C 不動）")]
    revs = []
    for key, lo, hi, note in SOLVE:
        brackets = {lab: (lo, hi) for lab, _ in targets}; fin = {}
        for rnd in range(2):
            jobs = []
            for lab, tgt in targets:
                a, b2 = brackets[lab]
                if a is None: continue
                for j in range(9):
                    x = a + (b2 - a) * j / 8; jobs.append((f"{key}|{lab}|{j}", {key: x}))
            if not jobs: break
            rs = run_cases(jobs)
            for lab, tgt in targets:
                a, b2 = brackets[lab]
                if a is None: continue
                xs = [a + (b2 - a) * j / 8 for j in range(9)]; fs = [rs[f"{key}|{lab}|{j}"]["up"] - tgt for j in range(9)]
                br = None
                for j in range(8):
                    if fs[j] == 0 or fs[j] * fs[j + 1] < 0:
                        br = (xs[j], xs[j + 1]); fin[lab] = xs[j] + (xs[j + 1] - xs[j]) * (0 - fs[j]) / (fs[j + 1] - fs[j]) if fs[j + 1] != fs[j] else xs[j]; break
                brackets[lab] = br if br else (None, None)
        bv = INV[key][4]
        for lab, tgt in targets:
            a, b2 = brackets[lab]
            revs.append(dict(label=lab, key=key, val=fin[lab] if a is not None else f"區間 {lo:g}～{hi:g} 內無解", base=round(float(bv), 4), note=note))
            print("反解", key, lab, revs[-1]["val"])
    sens = dict(base=base, cases=cases, fp=base["fp"], rel_now=rel_now, evmed=evmed)
    fpr = hashlib.sha1(json.dumps(ROWS, ensure_ascii=False, default=str).encode()).hexdigest()[:10]
    sens["build_id"] = f"{VER}-{fpr}"
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="ouf_"); raw = os.path.join(tmp, NAME)
    VR, PR, DR, NAMES = build(raw, {}, sens, revs); out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    finalize(VR, PR, DR, sens, revs)

def finalize(VR=None, PR=None, DR=None, sens=None, revs=None):
    dist = os.path.join(HERE, "dist"); X = os.path.join(dist, NAME)
    if VR is None:   # 只重寫 README／segments（不重算）：由 sens.json 與暫存建置取得列號
        sens = json.load(open(os.path.join(HERE, "sens.json"), encoding="utf-8")); revs = sens.get("revs", [])
        tmp = tempfile.mkdtemp(prefix="ouz_"); VR, PR, DR, _ = build(os.path.join(tmp, "x.xlsx"), {}, sens, revs); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(X, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("模型狀態", wbv["Sens"]["D3"].value)
    wbf = openpyxl.load_workbook(X)
    allnames = list(wbf.defined_names.keys())
    bad = [n for n in allnames if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    scan = f"成品共 {len(allnames)} 個具名儲存格，以 ^[A-Za-z]{{1,3}}[0-9]+$ 與 ^[RrCc][0-9] 掃描，不合規 {len(bad)} 個" + (f"（{bad}）" if bad else "")
    print(scan); assert not bad
    badf = [(ws.title, c.coordinate, c.value) for ws in wbf for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=") and re.search(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\b", c.value)]
    print("跨頁範圍公式不合規", len(badf), badf[:5]); assert not badf
    sens["revs"] = revs
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    checks = run_checks(X)
    write_readme(X, VR, PR, DR, sens, revs, scan, checks)
    json.dump(dict(company="Ouster", ticker="OUST", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=v, unit="USD m", source=FY25)
                                      for n, l, v in (("產品（Product）", "產品營收", 146.578), ("權利金（Royalties）", "權利金營收", 22.806))],
                   sublines=[dict(parent="產品（Product）", labels=["產品：LiDAR 與解決方案（命題子列）", "產品：相機（StereoLabs 子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 產品營收（應為 0）"],
                   note="公司為單一營運分部，營收分類為產品與權利金（季度與年度新聞稿）；PL 頁營收列直接用這兩類，Hist 頁（FY2023–FY2025）與 Q 頁另有分部合計核對。產品營收之下的 LiDAR 與相機子列公司未揭露：相機為假設、LiDAR 為殘差（FY2026），FY2027 起各自推導"),
              open(os.path.join(HERE, "segments.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

def run_checks(X):
    rel = os.path.relpath(X, ROOT); out = []
    for name, cmd in (("tools/in_layout/check_in_layout.py", ["tools/in_layout/check_in_layout.py", rel]),
                      ("tools/sens_coverage/check_sens_coverage.py --require-keycol", ["tools/sens_coverage/check_sens_coverage.py", rel, "--require-keycol"]),
                      ("tools/model_governance/check_governance.py", ["tools/model_governance/check_governance.py", rel]),
                      ("tools/model_governance/check_rating_gate.py --strict", ["tools/model_governance/check_rating_gate.py", rel, "--strict"]),
                      ("tools/model_governance/check_zero_rows.py", ["tools/model_governance/check_zero_rows.py", rel]),
                      ("tools/model_governance/check_cached_values.py", ["tools/model_governance/check_cached_values.py", rel])):
        p = subprocess.run([sys.executable] + cmd, cwd=ROOT, capture_output=True, text=True)
        msg = " ".join((p.stdout + p.stderr).split())[-160:].replace("|", "／")
        out.append((f"`{name}`", "通過（結束碼 0）" if p.returncode == 0 else f"未通過（結束碼 {p.returncode}）", msg))
        print(name, p.returncode, msg)
    html = X[:-5] + ".html"
    if os.path.exists(html):
        hrel = os.path.relpath(html, ROOT)
        for name, cmd in (("tools/segment_check/check_segments.py", ["tools/segment_check/check_segments.py", "physical_ai/ouster"]),
                          ("tools/company_html/check_company_html.py", ["tools/company_html/check_company_html.py", "physical_ai/ouster"]),
                          ("tools/company_html/check_layout_v13.py --xlsx", ["tools/company_html/check_layout_v13.py", hrel, "--xlsx", rel])):
            p = subprocess.run([sys.executable] + cmd, cwd=ROOT, capture_output=True, text=True)
            msg = " ".join((p.stdout + p.stderr).split())[-160:].replace("|", "／")
            out.append((f"`{name}`", "通過（結束碼 0）" if p.returncode == 0 else f"未通過（結束碼 {p.returncode}）", msg))
            print(name, p.returncode, msg)
    return out

if __name__ == "__main__":
    sys.path.insert(0, HERE)
    if len(sys.argv) > 1 and sys.argv[1] == "--readme": finalize()
    else: main()
