# 小鵬汽車 XPeng（9868.HK）個股模型 v0.2 — AI實體應用 Project（線 1b 智慧車；另涉線 4 人形機器人、線 1 Robotaxi）
# 用法：python3 physical_ai/xpeng/build_xpeng.py   → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、segments.json、sens.json
# 會計年度＝曆年（12 月決算，US GAAP）。金額：百萬人民幣；交付量：千台；單車營收：千元人民幣／台；股數：百萬股；EPS：人民幣元；股價與目標價：港元。
# 結構：README、In、Hist、Q（季度）、PL（三情境：命題模組→分部營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數：physical_ai/lines/smart_car（中國城市 NOA 滲透率與新車數）、physical_ai/lines/humanoid（全球人形出貨、全尺寸售價與製造成本）的「下游取數」，建置時讀值並寫明儲存格。
# 不讀 Siliconomics／Tokenomics／Wattonomics。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。適用 docs/plan/高不確定性預估工作原則.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, re, csv
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_小鵬汽車個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
HISTY = (2023, 2024, 2025)
LCOL = {"A": "E", "B": "D", "C": "C"}          # 線模型下游取數：情境 A 讀高（E 欄）、B 讀基準（D 欄）、C 讀低（C 欄）
LIDX = {"A": "hi", "B": "b", "C": "lo"}

# ---------------- 收盤檔（現價、匯率只取自此檔） ----------------
CLOSE_REL = "physical_ai/data/closes2_20261109_20261120.csv"
CL = {}
for _r in csv.DictReader(open(os.path.join(ROOT, CLOSE_REL), encoding="utf-8")):
    if _r["date"] == "2026-11-20": CL[_r["symbol"]] = float(_r["close"])
PX = CL["9868.HK"]

# ---------------- 線模型（下游取數） ----------------
LINE_REL = "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx"
_ld = openpyxl.load_workbook(os.path.join(ROOT, LINE_REL), data_only=True)["下游取數"]
LINE = {}
for _r in range(3, _ld.max_row + 1):
    k, y = _ld.cell(_r, 1).value, _ld.cell(_r, 2).value
    if k and isinstance(y, int): LINE[f"{k}|{y}"] = dict(row=_r, lo=_ld.cell(_r, 3).value, b=_ld.cell(_r, 4).value, hi=_ld.cell(_r, 5).value)
NOA = "中國城市 NOA 新車數"; PEN = "中國城市 NOA 滲透率"
def lref(k, y, col="D"): return f"{LINE_REL} 下游取數!{col}{LINE[f'{k}|{y}']['row']}（{k} {y}）"
HUM_REL = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
_hd = openpyxl.load_workbook(os.path.join(ROOT, HUM_REL), data_only=True)["下游取數"]
HUM = {}
for _r in range(1, _hd.max_row + 1):
    k = _hd.cell(_r, 1).value
    if isinstance(k, str) and re.match(r"^[A-Z_0-9]+$", k): HUM[k] = dict(row=_r, lo=_hd.cell(_r, 3).value, b=_hd.cell(_r, 4).value, hi=_hd.cell(_r, 5).value)
def href(k, col="D"): return f"{HUM_REL} 下游取數!{col}{HUM[k]['row']}（{k}）"

# ---------------- 出處 ----------------
Q3R = "公司 2026 年第三季未經審核業績新聞稿（SEC 6-K 附件 99.1，2026-11-16）https://www.sec.gov/Archives/edgar/data/0001810997/000119312526461897/d182197dex991.htm"
Q1R = "公司 2026 年第一季未經審核業績新聞稿（SEC 6-K 附件 99.1）https://www.sec.gov/Archives/edgar/data/0001810997/000119312526243143/d139430dex991.htm"
FY25 = "公司 2025 年第四季及全年未經審核業績新聞稿（2026-03-20）https://ir.xiaopeng.com/news-releases/news-release-details/xpeng-reports-fourth-quarter-and-fiscal-year-2025-unaudited/"
FY23 = "公司 2023 年第四季及全年未經審核業績新聞稿（SEC 6-K 附件 99.1，2024-03）https://www.sec.gov/Archives/edgar/data/1810997/000119312524071275/d773900dex991.htm"
Q1R25 = "公司 2025 年第一季業績新聞稿（SEC 6-K；2024 年各季交付量）https://www.sec.gov/Archives/edgar/data/1810997/000119312525123650/d13244dex991.htm"
CALL = "公司 2026 年第三季業績新聞稿與法說會（2026-11-16；經 Finviz 轉載新聞稿、KrASIA 2026-11-18 報導）https://kr-asia.com/xpeng-targets-iron-robot-deliveries-in-second-quarter-of-2027"
CNEV = "CnEVPost 2026-11-16：小鵬 2026 年第三季業績 https://cnevpost.com/2026/11/16/xpeng-q3-2026-earnings"
SACF = "stockanalysis.com HKG:9868 現金流量表（資料商彙整；讀取 2026-11-29）https://stockanalysis.com/quote/hkg/9868/financials/cash-flow-statement/"
SAST = "stockanalysis.com HKG:9868 statistics（資料商；頁面更新 2026-10-18）https://stockanalysis.com/quote/hkg/9868/statistics/"
SAFC = "stockanalysis.com HKG:9868 forecast（資料商轉 S&P Global 共識；更新 2026-09-29，第三季財報前）https://stockanalysis.com/quote/hkg/9868/forecast/"
YCL = f"Yahoo Finance 日線 2026-11-20 收盤（{CLOSE_REL}）"
CNRF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與本專案其他中國模型同一取值，跨模型一致；逾期：與股價基準日相差逾 2 個交易日）"
DAMO = "Damodaran Country Risk Premium（2026-01-05）：China 0.91%（與其他中國模型同值）"
CO = "發行公司（立場：自家業績、指引與前景）"
YBETA = "Yahoo Finance 9868.HK 報價頁（讀取 2026-11-30；頁面未標日期）https://finance.yahoo.com/quote/9868.HK"
DAM = "Damodaran 全球產業 β 表（資料截至 2026 年 1 月）https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/BetasGlobal.html：Auto & Truck 165 家，槓桿 β 1.41、無槓桿 β 1.04、扣除現金後無槓桿 β 1.15"
QCALL = "第三季法說會報導（36氪轉載車東西，2026-11）https://eu.36kr.com/zh/p/4073047812985731"
DV = "資料商彙整（立場：中立彙整；來源為公司申報與賣方）"

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點（前三季實績見 Q 頁；第四季取公司指引與假設）")
for s, v, lo, hi, note in (("A", 174.0, None, None, "指引上緣"), ("B", 171.5, 169.0, 174.0, "指引中點；敏感度低／高＝指引下緣／上緣"), ("C", 169.0, None, None, "指引下緣")):
    inp(f"del_q4_{s}", f"情境 {s}：2026 年第四季交付量（公司指引 169,000–174,000 台）", "千台", lo, v, hi, "Interested-party", Q3R + "：第四季交付指引；" + note, "10 月交付 50,237 台；公司預期 11 月首次超過 6 萬台", CO)
for s, v, lo, hi, note in (("A", 31800.0, None, None, "指引上緣"), ("B", 31100.0, 30400.0, 31800.0, "指引中點"), ("C", 30400.0, None, None, "指引下緣")):
    inp(f"rev_q4_{s}", f"情境 {s}：2026 年第四季營收（公司指引 304–318 億人民幣）", "RMB m", lo, v, hi, "Interested-party", Q3R + "：第四季營收指引；" + note, "第三季營收 242.8 億，高於指引上緣 234 億約 3.8%（" + CNEV + "）", CO)
inp("sv_q4", "2026 年第四季服務及其他營收", "RMB m", 2400.0, 2700.0, 3200.0, "Assumed", "前三季各季 2,034／2,697／2,647（Q 頁）；2025 年第四季約 3,180（含技術研發服務里程碑集中認列）", "第四季汽車銷售營收＝第四季營收 − 本列")
inp("ov_fy26", "2026 全年海外交付量", "千台", 95.0, 100.0, 110.0, "Interested-party", CALL + "：第四季海外約 4 萬台，全年首次超過 10 萬台（年增超過一倍）；第三季海外占車輛銷量逾兩成", "國內交付＝全年交付 − 本列；2025 年海外交付量未取得原始數字", CO)

sec("B. 命題模組：國內交付＝前一年 ×(1＋捕捉率 × 中國城市 NOA 新車年增〔線 1b〕)；海外交付為成長路徑；人形 IRON＝全球人形出貨〔線 4〕× 份額 × 爬坡")
for y in (2026, 2027, 2028, 2030, 2032):
    for s in SC:
        d = LINE[f"{PEN}|{y}"]; v = d[LIDX[s]]
        lo_, hi_ = (d["lo"], d["hi"]) if s == "B" else (None, None)
        inp(f"pen_fy{y % 100}_{s}", f"情境 {s}：中國城市 NOA 滲透率 {y}（線 1b {'高' if s=='A' else '基準' if s=='B' else '低'}）", "%", lo_, v, hi_, "Derived",
            lref(PEN, y, LCOL[s]) + "：國內乘用車零售口徑", "敏感度低／高＝線模型低／高（五年同動，一案）" if s == "B" else "情境 A＝線模型高、C＝線模型低")
for s in SC:
    inp(f"noa_fy26_{s}", f"情境 {s}：中國城市 NOA 新車數 2026", "萬台", None, LINE[f"{NOA}|2026"][LIDX[s]], None, "Derived", lref(NOA, 2026, LCOL[s]), "之後各年＝滲透率 × 國內零售（零售＝本值 ÷ 2026 滲透率，線模型為常數）")
for s, v, lo, hi in (("A", 0.60, None, None), ("B", 0.35, 0.15, 0.55), ("C", 0.10, None, None)):
    inp(f"capt_{s}", f"情境 {s}：捕捉率（小鵬國內交付年增 ÷ 中國城市 NOA 新車年增；FY2027 起）", "x", lo, v, hi, "Assumed",
        "城市 NOA 由少數自研車廠擴散到多數品牌，小鵬在 NOA 新車中的占比下降，只吃到市場成長的一部分；2026 年國內交付（全年 − 海外約 10 萬）低於 2025 年，同期城市 NOA 滲透率上升——實績捕捉率為負",
        "基準 0.35 另參考第四季指引的出貨水準（季 17 萬台，新車型 L03、L05 放量）；A：新車型週期延續；C：價格戰與標配化")
for s, v, lo, hi in (("A", 1.30, None, None), ("B", 1.00, 0.60, 1.30), ("C", 0.60, None, None)):
    inp(f"gov_{s}", f"情境 {s}：海外交付年增（FY2027）", "%", lo, v, hi, "Assumed", QCALL + "：公司說 2027 年海外銷量較 2026 年至少翻倍（Interested-party）；" + CALL + "：2026 年第四季海外約 4 萬台，單季年化已 16 萬台", "B＝翻倍（20 萬台），比第四季年化高 25%；C＝全年停在第四季年化水準（16 萬台）；A 高於公司說法。v0.1 的 B 只取 +70%，幾乎等於第四季年化、沒有再成長")
inp("fade_ov", "海外交付年增每年衰減係數（FY2028 起 ×本值）", "x", 0.40, 0.50, 0.60, "Assumed", "基數放大後增速遞減", "FY2027 起點調高後同步加快衰減（v0.1 為 0.60），避免把一年的翻倍外推成長期高成長")
for s, v, lo, hi in (("A", 0.0, None, None), ("B", -0.02, -0.06, 0.02), ("C", -0.05, None, None)):
    inp(f"dasp_{s}", f"情境 {s}：單車營收年變化（FY2027 起）", "%/年", lo, v, hi, "Assumed", "FY2024 188.5 → FY2025 159.2 → FY2026 約 171 千元（Hist、PL 頁）；低價車型（L03、L05）放量與價格戰壓低，海外占比提高拉高", "國內外單車營收公司未分別揭露")
for s, v, lo, hi in (("A", 0.25, None, None), ("B", 0.15, 0.05, 0.25), ("C", 0.05, None, None)):
    inp(f"gsv_{s}", f"情境 {s}：服務及其他（既有業務）營收年增（FY2027）", "%", lo, v, hi, "Assumed", "FY2024 +89%（2,665→5,037）、FY2025 +66%、FY2026 約 +21%（含技術研發服務、零件、充電、碳權；里程碑認列使季度波動）", "技術研發服務對象與金額公司未揭露於新聞稿；未找到")
inp("fade_sv", "服務及其他年增每年衰減係數（FY2028 起 ×本值）", "x", 0.70, 0.85, 1.00, "Assumed", "隨保有量成長，增速遞減", "")
for y in range(2027, 2033):
    for s in SC:
        k = f"SHIP_{y}"
        inp(f"hum_ship_fy{y % 100}_{s}", f"情境 {s}：全球人形機器人出貨 {y}（線 4 {'高' if s=='A' else '基準' if s=='B' else '低'}）", "台", None, HUM[k][LIDX[s]], None, "Derived", href(k, LCOL[s]) + "：全球、含小型機", "照取線模型；情境 A＝高、C＝低")
inp("hum_px_fy26", "全尺寸人形售價 2026（線 4 基準）", "USD/台", None, HUM["HUM_PRICE_2026"]["b"], None, "Derived", href("HUM_PRICE_2026"), "製造成本 ÷（1 − 毛利率）")
for y in (2028, 2030, 2035):
    for s in SC:
        k = f"HUM_PRICE_{y}"
        inp(f"hum_px_fy{y % 100}_{s}", f"情境 {s}：全尺寸人形售價 {y}（線 4；出貨越高售價越低）", "USD/台", None, HUM[k][LIDX[s]], None, "Derived", href(k, LCOL[s]), "線模型：低欄＝低出貨情境（售價較高）；中間年份取幾何內插")
inp("hum_shr", "小鵬 IRON 占全球人形出貨份額（穩態；三情境相同）", "%", 0.005, 0.02, 0.05, "Assumed", CALL + "：IRON 2027 年 1 月 1 日開始量產、第一季自家門市試用、第二季起交付外部商業客戶；公司未給出貨量與售價", "沒有任何出貨實績；份額為假設區間（宇樹、優必選、Tesla、Figure 等競爭）")
inp("hum_ramp_fy27", "IRON 爬坡係數 FY2027（第二季起對外交付）", "x", 0.10, 0.25, 0.50, "Assumed", "同上", "")
inp("hum_ramp_fy28", "IRON 爬坡係數 FY2028", "x", 0.30, 0.60, 1.00, "Assumed", "同上；FY2029 起為 1", "")
inp("hum_gm", "人形機器人毛利率（線 4 隱含：1 − 製造成本 ÷ 售價）", "%", 0.10, f"=1-{HUM['HUM_MFG_2026']['b']}/{HUM['HUM_PRICE_2026']['b']}", 0.35, "Analogy", href("HUM_MFG_2026") + "；" + href("HUM_PRICE_2026"), "類比線模型全尺寸人形的定價假設；小鵬自身成本未揭露")

sec("C. 毛利與費用（比率以最近實績為起點）")
inp("vm_q4", "2026 年第四季車輛毛利率", "%", 0.115, 0.13, 0.14, "Assumed", Q3R + "：車輛毛利率 Q1 12.1%、Q2 12.1%、Q3 13.1%（改善主因車型組合）", "公司在法說會說第四季低價的 MONA L05 開始交付，毛利率可能比第三季略低（" + QCALL + "）；基準取 13.0%")
for s, v, lo, hi in (("A", 0.010, None, None), ("B", 0.005, 0.0, 0.010), ("C", -0.005, None, None)):
    inp(f"vmd_{s}", f"情境 {s}：車輛毛利率每年變化（FY2027–FY2030；之後持平）", "pt/年", lo, v, hi, "Assumed", "FY2023 −1.6% → FY2024 8.3% → FY2025 12.8% → 2026 前三季 12.5%（Hist、Q 頁）", "A：海外占比（公司稱單車獲利遠高於國內）與自研晶片降本；C：價格戰")
inp("vm_adj", "車輛毛利率平移（FY2027 起一次性；只用於 Sens 與反解）", "pt", -0.02, 0.0, 0.02, "Assumed", "三情境同動", "")
inp("gm_sv", "服務及其他（既有業務）毛利率（2026 年第四季起）", "%", 0.58, 0.66, 0.72, "Assumed", "FY2024 57.2%、FY2025 68.2%；2026 年 Q1 66.5%、Q2 75.1%、Q3 67.1%（" + Q3R + "）", "技術研發服務里程碑多寡影響")
inp("rd_q4", "2026 年第四季研發費用", "RMB m", 2850.0, 3000.0, 3300.0, "Assumed", "前三季各季 2,907／2,914／2,853（Q 頁）", "")
inp("sga_q4", "2026 年第四季銷售及管理費用", "RMB m", 2900.0, 3300.0, 3700.0, "Assumed", "Q1 1,883（6.3 萬台）、Q2 2,496（10.3 萬台）、Q3 2,776（11.8 萬台）；第四季指引 17 萬台", "隨交付量上升（佣金、行銷）")
inp("oth_q4", "2026 年第四季其他營業收益淨額（其他收益＋或有對價衍生負債公允價值變動）", "RMB m", 100.0, 300.0, 800.0, "Assumed", "前三季合計 695（Q 頁）；2025 年第四季約 880（政府補助集中）", "")
inp("e_rd", "研發費用對營收成長的彈性（FY2027 起；FY2024→FY2026 兩年實績與第四季假設）", "x", 0.40, "=((q9m_rd+rd_q4)/h_rd_24-1)/((q9m_rev+rev_q4_B)/h_rev_24-1)", 1.00, "Derived", "FY2024→FY2026：研發 +81%、營收 +116%（" + FY25 + "；" + Q3R + "）", "舊做法只看 FY2024→FY2025（0.54），那年營收年增 88%，漏掉公司自己 2026 年的數字：全年研發約 +23%、營收約 +15%（單年彈性約 1.5）。取兩年合計；低 0.40、高 1.00 為假設")
inp("e_sga", "銷售及管理費用對營收成長的彈性（FY2027 起；FY2024→FY2026 兩年實績與第四季假設）", "x", 0.25, "=((q9m_sga+sga_q4)/h_sga_24-1)/((q9m_rev+rev_q4_B)/h_rev_24-1)", 0.80, "Derived", "FY2024→FY2026：銷管 +52%、營收 +116%（" + FY25 + "；" + Q3R + "）", "舊做法只看 FY2024→FY2025（0.42）；低／高為假設")
inp("oth_lt", "FY2027 起其他營業收益淨額（政府補助等；不預測公允價值變動）", "RMB m", 200.0, 500.0, 1200.0, "Assumed", "FY2023 495、FY2024 823、FY2025 1,644、FY2026 約 995（Hist、PL 頁；含公允價值變動）", "")
inp("nonop_q4", "2026 年第四季業外淨額（利息、投資、匯兌等）", "RMB m", -100.0, 100.0, 250.0, "Assumed", "前三季合計 −111（利息淨收入 +310，投資與匯兌損失 −563；Q 頁）", "")
inp("nonop_lt", "FY2027 起業外淨額（利息淨收入；不預測匯兌與投資損益）", "RMB m", 0.0, 400.0, 800.0, "Assumed", "2026 前三季利息收入 719、利息費用 409", "借款增加使利息淨收入下降；FCFF 不含本列")
inp("tax_q4", "2026 年第四季所得稅費用", "RMB m", 0.0, 20.0, 80.0, "Assumed", "前三季合計 109（Q 頁）", "")
inp("tax_w", "所得稅率（FY2027 起，只對正的稅前利益）", "%", 0.05, 0.15, 0.25, "Analogy", "中國高新技術企業 15%（類比法定優惠稅率）；累計虧損抵減未建模", "")
inp("sh_fy26", "FY2026 加權平均股數", "百萬股", None, "=(1910.568643+1912.73438+1914.466759*2)/4", None, "Derived", Q1R + "；" + Q3R + "：Q1–Q3 加權平均普通股；第四季以第三季代", "")
inp("pay_r", "配息率", "%", None, 0.0, None, "Interested-party", FY25 + "：未見派息；公司虧損", "只用於收支關卡", CO)

sec("D. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（2026-11-20 收盤，港元）", "HK$", None, PX, None, "Verified", YCL + f"：9868.HK 2026-11-20 收盤 {PX:.2f}", f"同檔美股 XPEV 2026-11-20 收盤 {CL['XPEV']:.2f} 美元（每 ADS＝2 股），換算每股約 {CL['XPEV']/2*CL['HKD=X']:.2f} 港元，低於港股收盤（美股較晚收盤）；只作參考")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx_hk", "美元兌港元（2026-11-20）", "HKD/USD", None, CL["HKD=X"], None, "Verified", f"Yahoo Finance HKD=X 2026-11-20（{CLOSE_REL}）", "")
inp("fx_cn", "美元兌人民幣（2026-11-20）", "CNY/USD", None, CL["CNY=X"], None, "Verified", f"Yahoo Finance CNY=X 2026-11-20（{CLOSE_REL}）", "")
inp("hkcny", "港元 ÷ 人民幣（每 1 人民幣兌港元）", "HKD/CNY", None, "=fx_hk/fx_cn", None, "Derived", "＝HKD=X ÷ CNY=X", "目標價＝人民幣每股價值 × 本列")
inp("sh_v", "評價日股數（2026 年第三季加權平均普通股；A 類＋B 類）", "百萬股", None, 1914.466759, 1960.0, "Derived", Q3R + "：第三季加權平均普通股 1,914,466,759 股（期末流通股數新聞稿未列；資料商美股頁 ADS 流通 9.5697 億份 ×2＝19.139 億股，相符）", "高＝加計約 2.4% 未歸屬限制性股份單位的假設值（RSU 與選擇權數量未取得；年報股份激勵附註未查）")
inp("cash_v", "現金部位（2026-09-30；現金、短期投資、定期存款；不含受限制現金與受限制存款 95.7 億）", "RMB m", None, "=19240.708+3012.696+4673.762+5932.175+2976.669", "=E{r}+(7251.42+824.197+580.865+912.876)", "Derived",
    Q3R + "：公司揭露現金部位 454.1 億，扣除受限制現金與受限制存款四項 95.7 億", "DCF 標準規格第 3a 節：受限制現金排除（多為應付票據保證金，等於已經押給供應商）。高＝公司口徑 454.1 億（v0.1 舊做法）")
inp("debt_v", "借款（2026-09-30；短期 10,681.3＋長期一年內到期 1,683.5＋長期 8,365.0）", "RMB m", None, "=10681.285+1683.452+8364.951", None, "Derived", Q3R, "2025-12-31 為 12,708.8；九個月增加約 80 億")
inp("lease_v", "融資租賃負債（2026-09-30；一年內 62.7＋非流動 4,639.8；營業租賃 303.9＋1,987.9 不計）", "RMB m", None, "=62.734+4639.818", None, "Derived", Q3R,
    "DCF 標準規格第 2、3 節：負債與淨現金只納入融資租賃。營業租賃成本在 US GAAP 下列入營業費用，已在營業利益（EBIT）與 FCFF 內扣除，視為營業成本，不再列負債（WACC 權重與淨現金同口徑）；2025-12-31 融資租賃 796.2、營業租賃 4,692.5，兩類分布與本期差異大，原文分類未二次核對")
inp("fcf_9m", "2026 前九個月自由現金流（推導＝現金部位變動 − 借款變動）", "RMB m", None, "=((19240.708+7251.42+3012.696+4673.762+824.197+5932.175+580.865+2976.669+912.876)-h_cash_25)-((10681.285+1683.452+8364.951)-h_debt_25)", None, "Derived", Q3R + "；" + FY25 + "：季度新聞稿不含現金流量表，以資產負債表兩期差推導", "含利息、租賃本金、長期投資等非 FCFF 項目，為近似；Stub（第四季）FCFF＝FY2026 模型 FCFF − 本列")
inp("wc_fy26", "FY2026 全年營運資金增加（存貨＋應收 − 應付帳款 − 應付票據）", "RMB m", 0.0, 3000.0, 8400.0, "Assumed", "前九個月增加 8,404（存貨 10,381→16,860 為第四季新車備貨；應付票據 19,162→15,407；Hist、Q 頁）", "基準假設第四季交付 17 萬台後回收約 54 億；高＝完全不回收、低＝全數回收")
inp("rf", "無風險利率（人民幣 10 年期國債）", "%", None, 0.0161, None, "Verified", CNRF, "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Interested-party", DAMO, "", "Damodaran（學者整理；由評等機構違約利差推得）")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("beta", "β（全球車廠產業 β：扣除現金後無槓桿 1.15，依本公司負債 ÷ 市值重新加槓桿）", "x", "=E{r}-0.3", "=1.15*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v/hkcny))", "=E{r}+0.3", "Analogy",
    DAM, "與理想模型用同一個 1.15。舊做法取小鵬股票 β（1.07、0.98）的 Blume 中位數 1.02，沒有反映負債約占資本三成；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=rf+0.015", None, "Assumed", "rf ＋ 1.5pt；2026 前三季利息費用年化約 545 ÷ 借款與融資租賃平均約 190 億＝約 2.9%", "")
inp("g_cap", "永續成長率上限", "%", 0.01, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("fc_da", "折舊攤銷 ÷ 營收", "%", 0.030, "=h_da_25/h_rev_25", 0.045, "Derived", SACF + "：FY2025 折舊攤銷 2,815 ÷ 營收 76,720", "FY2024 5.8%、FY2023 6.9%（規模小時較高）")
inp("fc_cx", "資本支出 ÷ 營收", "%", 0.035, 0.045, 0.065, "Assumed", SACF + "：FY2025（資本支出 3,156＋無形資產 191）÷ 營收＝4.4%；FY2024 5.9%", "人形產線、海外在地化、晶片投入使下限不低於 3.5%")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起；負值＝成長時應付款帶來現金流入）", "%", -0.30, -0.15, 0.0, "Assumed", "營運資金 ÷ 營收：2025-12-31 −32%（−24,786 ÷ 76,720）、2026-09-30 約 −21%（−16,382 ÷ 近四季營收）", "車廠對供應商帳期長；基準取實績水準的一半，高＝0（成長不再帶來營運資金流入）")
inp("dps_tgt", "評價日到目標時點之每股股利", "RMB", None, 0.0, None, "Assumed", "未派息", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：EV ÷ 營收）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("E. Comparable：同業 EV ÷ 近四季營收（比亞迪與對照組的市值以最新收盤與最新匯率重算，吉利、零跑、蔚來與比亞迪模型 v0.2 同一算式，股價隨每週換價更新；股數、淨現金、近四季營收取資料商頁面或本專案模型）")
TSLA_SRC = "physical_ai/tesla/dist/20261224_Tesla個股模型_v0.7.xlsx Hist 頁（SEC XBRL，2026-09-30）：稀釋股數 3,541、現金 17,853＋短期投資 27,594 − 債務 9,284 − 融資租賃 256、近四季營收＝4Q25 24,901.2＋9M26 78,669（百萬美元）"
PEERS = [("ev_byd", "比亞迪 1211.HK（H 股股價 × 總股數）", f"(9.117198*{CL['1211.HK']}/hkcny+96.637465+8.999736-71.723452)/804.001617", "中國車廠", "17.9%", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁（2026-09-30）：總股數 91.17 億、有息借款 966.4 億、租賃 90.0 億、現金與交易性金融資產 717.2 億、近四季營收 8,040.0 億人民幣（2025 年第四季到 2026 年第三季，Hist 頁）；A 股股價較高，以 H 股價乘總股數為近似；與理想模型同一算式"),
         ("ev_li", "理想汽車 2015.HK（只作對照，不進中位數）", f"(2003.5*{CL['2015.HK']}/hkcny-69895.4)/106259.6", "中國車廠", "13.6%", "physical_ai/li_auto 模型（2026-09-30 淨現金扣租賃 69,895、近四季營收 106,260 百萬人民幣、股數約 2,003.5 百萬股）；理想與小鵬同時估值，互不當對方的同業"),
         ("ev_xm", "小米集團 1810.HK（只作對照，不進中位數；手機與 IoT 為主）", f"(25.72*{CL['1810.HK']}-89.36)/505.77", "智慧車敘事", "21.4%", "stockanalysis.com HKG:1810 statistics（頁面更新 2026-11-23）：總股數 257.2 億、淨現金 893.6 億、近四季營收 5,057.7 億港元"),
         ("ev_tsla", "Tesla TSLA（只作對照，不進中位數）", f"(3541*{CL['TSLA']}-(17853+27594-9284-256))/(24901.2+78669)", "智慧車敘事", "未取得", TSLA_SRC)]
for k, lab, f, grp, gm, src in PEERS:
    inp(k, f"EV ÷ 近四季營收：{lab}", "x", None, "=" + f, None, "Derived", src + f"；× 2026-11-20 收盤（{YCL}）", f"群組 {grp}；毛利率 {gm}；資料商的負債含租賃、各家口徑未逐一核對；比亞迪、小米為 IFRS／中國準則，Tesla 與小鵬為 US GAAP")
inp("ev_med", "同業 EV ÷ 近四季營收中位數（比亞迪、吉利、零跑、蔚來 4 家；與理想模型同一組）", "x", "=ev_leap", "=MEDIAN(ev_byd,ev_geely,ev_leap,ev_nio)", "=ev_byd", "Analogy",
    "少於 8 家，不做迴歸（第 10 節第 7 條）；中位數＝吉利與蔚來的平均", "v0.1 用比亞迪、理想、小米、Tesla 四家，中位數 0.93 倍由小米決定；小米以手機為主，Tesla 倍數來自自駕與機器人期權，都不是可比的中國車廠，改列對照。敏感度低／高＝最低的零跑／最高的比亞迪")
inp("ev_self", "小鵬現行 EV ÷ 近四季營收（現價；只作對照）", "x", None, "=(px*sh_v/hkcny-(cash_v-debt_v-lease_v-lease_op))/(h_rev_25-q9m_rev_py+q9m_rev)", None, "Derived", "市值（現價 × 股數 ÷ 匯率）− 淨現金，÷ 近四季營收（FY2025 − 2025 前九個月 ＋ 2026 前九個月）", "")
inp("rel_k", "相對倍數調整係數（1.00＝未調整）", "x", 0.7, 1.0, 1.7, "Assumed",
    "小鵬成長較快、有技術服務收入，但仍虧損；缺歷史相對倍數，不調整", "高＝小鵬現行相對倍數（現行 EV ÷ 營收 ÷ 同業中位數；建置時寫入）＝市場目前給的溢價維持不變；本係數為承重輸入")

sec("F. 市場共識（只作對照）")
inp("tp_cons", "賣方平均目標價（港元；27 位分析師；2026-09-29，第三季財報前，只作歷史對照）", "HK$", 30.02, 71.48, 96.75, "Interested-party", SAFC, "低／高＝最低／最高目標價", "賣方（立場：承銷與交易佣金關係；多數為買進評等）；只作對照，不進模型")
inp("cs_rev_fy26", "賣方共識 FY2026 營收（25 位；2026-09-29，財報前）", "RMB m", 80600.0, 87000.0, 98500.0, "Interested-party", SAFC, "財報前資料", "賣方；只作對照，不進模型")
inp("cs_eps_fy26", "賣方共識 FY2026 每股盈餘（Non-GAAP，人民幣；25 位；2026-09-29，財報前）", "RMB", -2.27, -1.70, -0.72, "Interested-party", SAFC + "：資料商未標明每股或每 ADS，依數值量級判讀為每股", "財報前資料", "賣方；只作對照，不進模型")

sec("G. 2026-12-25 修正新增：同業倍數、租賃與方法開關（1＝採用、0＝v0.1 舊做法；0 只進 Sens）")
inp("ev_geely", "EV ÷ 營收：吉利汽車 0175.HK（2026-11-20 收盤）", "x", None, "=(95.38+13.27*10.787-142.69)/(95.38/0.22)", None, "Derived", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁 evs_geely 同一算式：企業價值 95.38、市值 142.69（十億港元）與倍數 0.22 為 stockanalysis 2026 年 11 月 23 日頁面 https://stockanalysis.com/quote/hkg/0175/statistics/ ；股數 10.787 十億股＝149.292 ÷ 12 月 21 日收盤 13.84 港元（搜狐轉述金融界）https://www.sohu.com/a/1117837590_114984", "淨現金與營收沿用頁面值；毛利率 17.7%、營業利益率 4.5%")
inp("ev_leap", "EV ÷ 營收：零跑汽車 9863.HK（2026-11-20 收盤；淨現金與營收為第三季財報後）", "x", None, "=(30.48*1.4218-(37.962-15.851))/(15.851/0.17)", None, "Derived", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁 evs_leap 同值：stockanalysis 頁面（收盤 26.70 港元，2026 年 12 月 8 日）市值 37.962、企業價值 15.851 十億港元、EV ÷ 營收 0.17 https://stockanalysis.com/quote/hkg/9863/financials/ratios/ ；收盤 × 1.4218 十億股（市值 37.962 ÷ 26.70）− 頁面淨現金 22.111，÷ 頁面隱含營收 93.241", "毛利率 13.3%、營業利益率 0.6% 是 10 月頁面值")
inp("ev_nio", "EV ÷ 營收：蔚來 9866.HK（2026-11-20 收盤；淨現金與營收為第三季財報前）", "x", None, "=(62.88+21*2.50985-67.37)/131.74", None, "Derived", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁 evs_nio 同一算式：企業價值 62.88、市值 67.37、營收 131.74（十億港元）為 stockanalysis 2026 年 10 月 21 日頁面 https://stockanalysis.com/quote/hkg/9866/statistics/ ；股數 2.50985 十億股＝53.761 ÷ 12 月 23 日收盤 21.42 港元（金融界）https://finance.jrj.com.cn/2026/12/23170359625042.shtml", "毛利率 17.4%、營業利益率 −3.3% 是 10 月頁面值")
inp("lease_op", "營業租賃負債（2026-09-30；流動 303.9＋非流動 1,987.9；只用於 Comparable 的淨現金）", "RMB m", None, "=303.884+1987.909", None, "Derived", Q3R, "資料商同業 EV 的負債含租賃，Comparable 同口徑扣除；DCF 不扣（租金已在營業利益內）。與理想模型同一做法")
inp("tv_wind", "終端年仍虧損時的終值：1＝在「永久虧損」與「收攤並付清供應商淨欠款」中取損失較小者；0＝永久虧損", "x", 0.0, 1.0, None, "Assumed", "DCF 標準規格第 4 節（v1.1）：終端年 EBIT 為負即終值假設不自洽", "公司不會永遠虧損下去；收攤要把營運資金負值還給供應商。與理想模型同一做法")
inp("nc_roll", "Comparable 的淨現金時點：1＝FY2027 年底（與目標時點、FY2027 營收同一時點）；0＝2026 年底", "x", 0.0, 1.0, None, "Assumed", "個股模型原則第 10 節第 26 條：目標價是 12 個月後的價格", "加 FY2027 自由現金流與稅後業外淨額。與理想模型同一做法")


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
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬人民幣、交付量千台、單車營收千元人民幣、股數百萬股、EPS 人民幣元、股價港元"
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
            if isinstance(v, str): v = v.replace("{r}", str(r)).replace("{cash}", str(KR["cash_v"])).replace("{debt}", str(KR["debt_v"]))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); r += 1
    LAST_IN = r - 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f in scn_fams():
        lab = re.sub(r"^情境 A：", "", LABOF[f + "_A"]); lab = re.sub(r"（線 (1b|4) 高）", r"（線 \1）", lab)
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 70

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；US GAAP；百萬人民幣；交付量千台）。公式只引用本頁儲存格（定義名稱 h_*）。損益取公司年度業績新聞稿（未經審核）；折舊與資本支出取資料商；2025-12-31 資產負債表取新聞稿"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    HR = [("h_del", "交付量（千台）", 141.601, "=21.821+30.207+46.533+91.507", 429.445, "Verified", FY23 + "；" + Q1R25 + "（2024 四季相加）；" + FY25),
          ("h_veh", "汽車銷售營收", 28010.857, 35829.402, 68378.920, "Verified", FY23 + "；" + FY25),
          ("h_sv", "服務及其他營收", 2665.210, 5036.907, 8340.822, "Verified", FY23 + "；" + FY25),
          ("h_rev", "營收", 30676.067, 40866.309, 76719.742, "Verified", FY23 + "；" + FY25),
          ("h_cv", "營業成本：汽車銷售", 28457.909, 32866.163, 59598.391, "Verified", FY23 + "；" + FY25),
          ("h_cs", "營業成本：服務及其他", 1767.003, 2154.378, 2648.432, "Verified", FY23 + "；" + FY25),
          ("h_gp", "毛利", 451.155, 5845.768, 14472.919, "Verified", FY23 + "；" + FY25),
          ("h_rd", "研發費用", 5276.574, 6456.734, 9489.979, "Verified", FY23 + "；" + FY25),
          ("h_sga", "銷售及管理費用", 6558.942, 6870.644, 9398.456, "Verified", FY23 + "；" + FY25),
          ("h_oth", "其他營業收益淨額（其他收益＋或有對價衍生負債公允價值變動）", "=465.588+29.339", "=589.227+234.245", "=1761.419-117.305", "Derived", FY23 + "；" + FY25 + "：兩項相加"),
          ("h_op", "營業利益（公司口徑：Loss from operations）", -10889.434, -6658.138, -2771.402, "Verified", FY23 + "；" + FY25),
          ("h_pbt", "稅前利益（含權益法損益）", "=-10393.705+54.74", "=-5830.975-29.069", "=-1156.803+30.928", "Derived", FY23 + "；" + FY25 + "：稅前損失＋權益法損益"),
          ("h_tax", "所得稅費用（利益為負）", 36.810, -69.780, 13.585, "Verified", FY23 + "；" + FY25),
          ("h_ni", "淨利", -10375.775, -5790.264, -1139.460, "Verified", FY23 + "；" + FY25),
          ("h_eps", "每股盈餘（基本及稀釋，人民幣元／普通股）", -5.96, -3.06, -0.60, "Verified", FY23 + "；" + FY25),
          ("h_sh", "加權平均普通股（百萬股）", 1740.921519, 1891.357212, 1903.98931, "Verified", FY23 + "；" + FY25),
          ("h_sbc", "股份支付費用", 550.535, 473.655, 564.327, "Verified", FY23 + "；" + FY25),
          ("h_da", "折舊攤銷", 2107.0, 2360.0, 2815.0, "Interested-party", SACF),
          ("h_cx", "資本支出（含無形資產）", "=2606+215.18", "=2226+201.83", "=3156+191.19", "Interested-party", SACF),
          ("h_ocf", "營業現金流", 956.16, -2012.0, 8259.0, "Interested-party", SACF)]
    for i, (k, lab, a, b, c, tg, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)): H.cell(i, 2 + j, v).font = BLUE
        H.cell(i, 5, tg); H.cell(i, 6, src)
        for j, y in enumerate(("23", "24", "25")): dn(f"{k}_{y}", f"Hist!${'BCD'[j]}${i}")
    i = 3 + len(HR)
    chk = [("檢查：分部合計 − 營收（應為 0）", "=ROUND({c}4+{c}5-{c}6,3)"), ("檢查：營收 − 營業成本 − 毛利（應為 0）", "=ROUND({c}6-{c}7-{c}8-{c}9,3)"),
           ("檢查：毛利 − 研發 − 銷管 ＋ 其他營業收益 − 營業利益（應為 0）", "=ROUND({c}9-{c}10-{c}11+{c}12-{c}13,3)"), ("檢查：稅前 − 所得稅 − 淨利（應為 0）", "=ROUND({c}14-{c}15-{c}16,3)")]
    for j, (l, f) in enumerate(chk):
        H.cell(i + j, 1, l)
        for c in "BCD": H[f"{c}{i + j}"] = f.format(c=c)
    i += len(chk) + 1
    H.cell(i, 1, "2025-12-31 資產負債表（評價與營運資金用）").font = BOLD; i += 1
    BS = [("h_cash_25", "現金部位（現金、受限制現金、短期投資、定期存款九項相加）", "=17329.612+6071.491+3217.293+11388.834+296.277+3020.317+600.472+4263.542+1468.708"),
          ("h_debt_25", "借款（短期 4,282.0＋長期一年內到期 1,838.0＋長期 6,588.9）", "=4282+1837.95+6588.865"),
          ("h_lease_25", "租賃負債（營業 445.9＋4,246.6、融資 55.6＋740.6）", "=445.901+4246.599+55.581+740.576"),
          ("h_inv_25", "存貨", 10380.668), ("h_ar_25", "應收帳款及票據", 1996.917), ("h_ap_25", "應付帳款", 18001.675), ("h_np_25", "應付票據", 19161.724),
          ("h_ppe_25", "物業、廠房及設備淨額", 13527.237), ("h_eq_25", "股東權益", 30368.590)]
    for k, lab, v in BS:
        H.cell(i, 1, lab); H.cell(i, 4, v).font = BLUE; H.cell(i, 5, "Derived" if isinstance(v, str) else "Verified"); H.cell(i, 6, FY25); dn(k, f"Hist!$D${i}"); i += 1
    H.cell(i, 1, "營運資金（存貨＋應收 − 應付帳款 − 應付票據；2025-12-31）"); H.cell(i, 4, "=h_inv_25+h_ar_25-h_ap_25-h_np_25"); H.cell(i, 5, "Derived"); dn("h_nwc_25", f"Hist!$D${i}"); i += 1
    H.cell(i + 1, 1, "註：FY2023 業外另含衍生工具公允價值損失 410.4（一次性）；FY2025 第四季單季淨利約 3.8 億（新聞稿），為上市以來首次單季獲利；分期付款應收款（汽車金融）2025-12-31 合計約 100.5 億，未列入營運資金")
    H.column_dimensions["A"].width = 58

    # ---------------- Q（季度） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益與分部（百萬人民幣；交付量千台）。各季為公司新聞稿原文（Verified）；「2026 前九個月」欄為三季相加（公式）；公司單一營運分部，營收分類為汽車銷售、服務及其他"
    hdr(Q, 2, ["項目", "Q3'25", "Q1'26", "Q2'26", "Q3'26", "2026 前九個月", "標記", "來源", "來源誘因"])
    QV = [("del", "交付量（千台）", 116.007, 62.682, 103.295, 118.390),
          ("vs", "汽車銷售營收", 18053.752, 10999.321, 17046.476, 21629.539),
          ("sv", "服務及其他營收", 2327.198, 2034.460, 2697.117, 2646.509),
          ("rev", "營收", 20380.950, 13033.781, 19743.593, 24276.048),
          ("chk1", "檢查：分部合計 − 營收（應為 0）", None, None, None, None),
          ("cv", "營業成本：汽車銷售", 15686.646, 9669.451, 14987.590, 18805.008),
          ("cs", "營業成本：服務及其他", 590.051, 681.737, 672.521, 870.819),
          ("gp", "毛利", 4104.253, 2682.593, 4083.482, 4600.221),
          ("chk2", "檢查：營收 − 營業成本 − 毛利（應為 0）", None, None, None, None),
          ("rd", "研發費用", 2428.863, 2906.991, 2914.440, 2853.323),
          ("sga", "銷售及管理費用", 2492.897, 1883.438, 2496.484, 2776.037),
          ("oi1", "其他收益淨額", 140.283, 182.249, 137.250, 114.620),
          ("oi2", "或有對價衍生負債公允價值變動", -73.824, 51.113, 47.662, 162.052),
          ("oth", "其他營業收益淨額（上兩列合計）", None, None, None, None),
          ("op", "營業利益（公司口徑）", -751.048, -1874.474, -1142.530, -752.467),
          ("chk3", "檢查：毛利 − 研發 − 銷管 ＋ 其他營業收益 − 營業利益（應為 0）", None, None, None, None),
          ("ii", "利息收入", 300.840, 257.166, 216.746, 245.203),
          ("ie", "利息費用", -99.350, -164.994, -124.473, -119.598),
          ("fv", "衍生工具公允價值損益", 0.0, -0.101, 36.969, 76.522),
          ("inv", "長期投資損益", 131.115, 169.117, -140.377, -197.486),
          ("fx", "匯兌損益", 25.860, -148.728, -125.295, -120.260),
          ("ono", "其他業外淨額", -1.113, -0.959, 12.401, 13.872),
          ("eqm", "權益法損益", 5.715, -11.876, 3.776, 11.260),
          ("nonop", "業外淨額（上七列合計）", None, None, None, None),
          ("tax", "所得稅費用（利益為負）", -7.113, 9.251, 74.281, 25.021),
          ("ni", "淨利", -380.868, -1784.100, -1337.064, -867.975),
          ("chk4", "檢查：營業利益 ＋ 業外 − 所得稅 − 淨利（應為 0）", None, None, None, None),
          ("sbc", "股份支付費用", 155.195, 149.549, 147.403, 142.822),
          ("shq", "加權平均普通股（百萬股）", 1905.381418, 1910.568643, 1912.73438, 1914.466759)]
    QR = {k: 3 + i for i, (k, *_ ) in enumerate(QV)}
    for k, lab, *vals in QV:
        rr = QR[k]; Q.cell(rr, 1, lab)
        for j, c in enumerate("BCDE"):
            f = {"chk1": f"=ROUND({c}{QR['vs']}+{c}{QR['sv']}-{c}{QR['rev']},3)", "chk2": f"=ROUND({c}{QR['rev']}-{c}{QR['cv']}-{c}{QR['cs']}-{c}{QR['gp']},3)",
                 "oth": f"={c}{QR['oi1']}+{c}{QR['oi2']}", "chk3": f"=ROUND({c}{QR['gp']}-{c}{QR['rd']}-{c}{QR['sga']}+{c}{QR['oth']}-{c}{QR['op']},3)",
                 "nonop": f"=SUM({c}{QR['ii']}:{c}{QR['eqm']})", "chk4": f"=ROUND({c}{QR['op']}+{c}{QR['nonop']}-{c}{QR['tax']}-{c}{QR['ni']},3)"}.get(k)
            if f: Q[f"{c}{rr}"] = f
            else: Q[f"{c}{rr}"] = vals[j]; Q[f"{c}{rr}"].font = BLUE
        if k.startswith("chk"): Q[f"F{rr}"] = Q[f"E{rr}"].value.replace("E", "F")
        elif k == "shq": Q[f"F{rr}"] = f"=AVERAGE(C{rr}:E{rr})"
        else: Q[f"F{rr}"] = f"=SUM(C{rr}:E{rr})"
        Q.cell(rr, 7, "Derived" if k in ("oth", "nonop") or k.startswith("chk") else "Verified")
        Q.cell(rr, 8, Q3R + "（Q3'25、Q2'26、Q3'26）；" + Q1R + "（Q1'26）")
    for k in ("del", "vs", "sv", "rev", "cv", "cs", "gp", "rd", "sga", "oth", "op", "nonop", "tax", "ni", "sbc"): dn(f"q9m_{k}", f"Q!$F${QR[k]}")
    e = 3 + len(QV) + 1
    Q.cell(e, 1, "2025 前九個月營收（＝FY2025 − 2025 年第四季 22,250〔新聞稿，取至千萬〕）"); Q.cell(e, 6, "=h_rev_25-22250"); Q.cell(e, 7, "Derived"); Q.cell(e, 8, FY25); dn("q9m_rev_py", f"Q!$F${e}")
    Q.cell(e + 1, 1, "2026-09-30 營運資金（存貨 16,859.5＋應收 2,620.2 − 應付帳款 20,454.4 − 應付票據 15,407.3）"); Q.cell(e + 1, 6, "=16859.516+2620.241-20454.375-15407.349"); Q.cell(e + 1, 7, "Derived"); Q.cell(e + 1, 8, Q3R); dn("q9m_nwc", f"Q!$F${e+1}")
    Q.cell(e + 2, 1, "2026 前九個月營運資金增加（＝上列 − 2025-12-31）"); Q.cell(e + 2, 6, "=q9m_nwc-h_nwc_25"); Q.cell(e + 2, 7, "Derived"); Q.cell(e + 2, 8, Q3R + "；" + FY25)
    Q.cell(e + 3, 1, "車輛毛利率（2026 前九個月）"); Q.cell(e + 3, 6, f"=1-F{QR['cv']}/F{QR['vs']}"); Q.cell(e + 3, 7, "Derived"); Q.cell(e + 3, 8, Q3R); Q[f"F{e+3}"].number_format = "0.0%"
    Q.cell(e + 4, 1, "服務及其他毛利率（2026 前九個月）"); Q.cell(e + 4, 6, f"=1-F{QR['cs']}/F{QR['sv']}"); Q.cell(e + 4, 7, "Derived"); Q.cell(e + 4, 8, Q3R); Q[f"F{e+4}"].number_format = "0.0%"
    Q.cell(e + 6, 1, "註：Q1'26 服務及其他較 2025 年第四季減少 36.1%，公司說明為技術研發服務在前一季里程碑集中認列後下降、且本季無碳權交易收入；Q3'26 服務毛利率下降主因技術研發服務營收較低（" + CNEV + "）。2026-09-30 分期付款應收款合計 11,004.3（汽車金融），未列入營運資金")
    Q.column_dimensions["A"].width = 60

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（中國城市 NOA 新車 × 捕捉率 → 國內交付；海外交付成長路徑；人形 IRON＝全球人形出貨 × 份額）→ 分部營收（汽車銷售、服務及其他）→ 標準損益表（US GAAP）→ 現金流（百萬人民幣；FY2023–FY2025 實績、FY2026 起模型）"
    PR = {}
    rr = 3
    KEYS = ["mkt", "pen", "dom", "ov", "dlv", "asp", "hu", "hpx", "veh", "svx", "hum", "sv", "rev", "chk", "chk2", "gr", "cogs", "gp", "gm", "vmg", "rd", "sga", "oth", "ox", "op", "opm", "oi", "pbt", "tax", "ni", "nm", "nig",
            "sh", "eps", "da", "cx", "dwc", "fcff", "div", "fcfad", "pai"]
    LABS = ["命題模組：中國城市 NOA 新車數（萬台；線 1b 下游取數）", "中國城市 NOA 滲透率（線 1b 下游取數）", "國內交付量（千台）", "海外交付量（千台）", "交付量合計（千台）", "單車營收（千元人民幣／台）",
            "人形機器人 IRON 出貨（台）", "全尺寸人形售價（美元／台；線 4 下游取數）", "汽車銷售營收", "服務及其他：既有業務（子列）", "服務及其他：人形機器人 IRON（命題子列）", "服務及其他營收",
            "營收（合併）", "檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 服務及其他（應為 0）", "營收年增率", "營業成本", "毛利", "毛利率", "車輛毛利率",
            "研發費用", "銷售及管理費用", "其他營業收益淨額（其他收益＋衍生負債公允價值變動）", "營業費用（研發＋銷管 − 其他營業收益淨額）",
            "營業利益（公司口徑）", "營業利益率", "其他收入淨額（業外：利息、投資、匯兌、權益法）",
            "稅前利益", "所得稅", "稅後淨利", "淨利率", "淨利年增率", "加權平均股數（百萬股）", "EPS（基本及稀釋，人民幣元）",
            "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利", "自由現金流扣股利（收支關卡用）", "人形機器人占合併營收比重"]
    PY = {2027: 27, 2028: 28, 2030: 30, 2032: 32}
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
                for k in ("mkt", "pen", "hpx", "dwc", "fcff", "fcfad"): w(k, "未取得")
                for k in ("dom", "ov"): w(k, "未揭露")
                w("dlv", f"=h_del_{yy}"); w("asp", f"={cell('veh')}/{cell('dlv')}"); w("hu", 0); w("hum", 0)
                w("veh", f"=h_veh_{yy}"); w("svx", f"=h_sv_{yy}"); w("sv", f"={cell('svx')}+{cell('hum')}"); w("rev", f"=h_rev_{yy}")
                w("cogs", f"=h_cv_{yy}+h_cs_{yy}"); w("gp", f"=h_gp_{yy}"); w("vmg", f"=1-h_cv_{yy}/h_veh_{yy}")
                w("rd", f"=h_rd_{yy}"); w("sga", f"=h_sga_{yy}"); w("oth", f"=h_oth_{yy}"); w("op", f"=h_op_{yy}")
                w("pbt", f"=h_pbt_{yy}"); w("oi", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{yy}"); w("ni", f"=h_ni_{yy}")
                w("sh", f"=h_sh_{yy}"); w("eps", f"=h_eps_{yy}"); w("da", f"=h_da_{yy}"); w("cx", f"=h_cx_{yy}"); w("div", 0)
                if y >= 2024: w("gr", f"={cell('rev')}/{prev('rev')}-1")
                else: w("gr", "未取得（FY2022 未列）")
                w("nig", "N/M（前一年虧損）")
            else:
                if y == 2026:
                    w("mkt", f"=noa_fy26_{s}"); w("pen", f"=pen_fy26_{s}")
                    w("dlv", f"=q9m_del+del_q4_{s}"); w("ov", "=ov_fy26"); w("dom", f"={cell('dlv')}-{cell('ov')}")
                    w("veh", f"=q9m_vs+rev_q4_{s}-sv_q4"); w("asp", f"={cell('veh')}/{cell('dlv')}")
                    w("svx", "=q9m_sv+sv_q4"); w("hu", 0); w("hpx", "=hum_px_fy26"); w("hum", 0)
                    w("cogs", f"=q9m_cv+q9m_cs+(rev_q4_{s}-sv_q4)*(1-vm_q4)+sv_q4*(1-gm_sv)")
                    w("vmg", f"=1-(q9m_cv+(rev_q4_{s}-sv_q4)*(1-vm_q4))/{cell('veh')}")
                    w("rd", "=q9m_rd+rd_q4"); w("sga", "=q9m_sga+sga_q4"); w("oth", "=q9m_oth+oth_q4"); w("oi", "=q9m_nonop+nonop_q4")
                    w("sh", "=sh_fy26"); w("dwc", "=wc_fy26")
                else:
                    if y in PY: w("pen", f"=pen_fy{PY[y]}_{s}")
                    else: w("pen", f"=SQRT(pen_fy{(y - 1) % 100}_{s}*pen_fy{(y + 1) % 100}_{s})")
                    w("mkt", f"={cell('pen')}*noa_fy26_{s}/pen_fy26_{s}")
                    w("dom", f"={prev('dom')}*(1+capt_{s}*({cell('mkt')}/{prev('mkt')}-1))")
                    w("ov", f"={prev('ov')}*(1+gov_{s}*fade_ov^{y - 2027})"); w("dlv", f"={cell('dom')}+{cell('ov')}")
                    w("asp", f"={prev('asp')}*(1+dasp_{s})"); w("veh", f"={cell('dlv')}*{cell('asp')}")
                    w("svx", f"={prev('svx')}*(1+gsv_{s}*fade_sv^{y - 2027})")
                    ramp = {2027: "*hum_ramp_fy27", 2028: "*hum_ramp_fy28"}.get(y, "")
                    w("hu", f"=hum_ship_fy{yy}_{s}*hum_shr{ramp}")
                    hp = {2027: f"=SQRT(hum_px_fy26*hum_px_fy28_{s})", 2028: f"=hum_px_fy28_{s}", 2029: f"=SQRT(hum_px_fy28_{s}*hum_px_fy30_{s})", 2030: f"=hum_px_fy30_{s}",
                          2031: f"=hum_px_fy30_{s}*(hum_px_fy35_{s}/hum_px_fy30_{s})^(1/5)", 2032: f"=hum_px_fy30_{s}*(hum_px_fy35_{s}/hum_px_fy30_{s})^(2/5)"}[y]
                    w("hpx", hp); w("hum", f"={cell('hu')}*{cell('hpx')}*fx_cn/1000000")
                    w("vmg", f"={prev('vmg')}" + (f"+vmd_{s}" if y <= 2030 else "") + ("+vm_adj" if y == 2027 else ""))
                    w("cogs", f"={cell('veh')}*(1-{cell('vmg')})+{cell('svx')}*(1-gm_sv)+{cell('hum')}*(1-hum_gm)")
                    w("rd", f"={prev('rd')}*(1+e_rd*{cell('gr')})"); w("sga", f"={prev('sga')}*(1+e_sga*{cell('gr')})")
                    w("oth", "=oth_lt"); w("oi", "=nonop_lt"); w("sh", "=sh_v")
                    w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("sv", f"={cell('svx')}+{cell('hum')}"); w("rev", f"={cell('veh')}+{cell('sv')}")
                w("gr", f"={cell('rev')}/{prev('rev')}-1")
                w("gp", f"={cell('rev')}-{cell('cogs')}")
                w("op", f"={cell('gp')}-{cell('ox')}"); w("pbt", f"={cell('op')}+{cell('oi')}")
                w("tax", "=q9m_tax+tax_q4" if y == 2026 else f"=MAX(0,{cell('pbt')})*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("nig", f'=IF({prev("ni")}>0,{cell("ni")}/{prev("ni")}-1,"N/M（前一年虧損）")')
                w("eps", f"={cell('ni')}/{cell('sh')}")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
                w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("div", f"=pay_r*MAX(0,{cell('ni')})"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("chk", f"=ROUND({cell('veh')}+{cell('sv')}-{cell('rev')},3)"); w("chk2", f"=ROUND({cell('svx')}+{cell('hum')}-{cell('sv')},6)")
            w("ox", f"={cell('rd')}+{cell('sga')}-{cell('oth')}")
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nm", f"={cell('ni')}/{cell('rev')}"); w("pai", f"={cell('hum')}/{cell('rev')}")
        P.cell(R["mkt"], 2, "滲透率 × 國內零售（零售＝2026 新車數 ÷ 2026 滲透率，線模型為常數）")
        P.cell(R["pen"], 2, "2026、2027、2028、2030、2032 讀線 1b；2029、2031 取相鄰兩年幾何平均")
        P.cell(R["dom"], 2, "FY2026＝全年交付 − 海外；之後＝前一年 ×(1＋捕捉率 × NOA 新車年增)")
        P.cell(R["ov"], 2, "FY2026＝公司預期約 10 萬台；之後年增 × 衰減^(年−2027)")
        P.cell(R["dlv"], 2, "FY2026＝前九個月實績＋第四季指引")
        P.cell(R["asp"], 2, "汽車銷售營收 ÷ 交付量；FY2027 起 ×(1＋年變化)")
        P.cell(R["hu"], 2, "全球人形出貨（線 4）× 份額 × 爬坡；FY2026 以前為 0")
        P.cell(R["hum"], 2, "出貨 × 售價 × 美元兌人民幣；公司尚未揭露人形營收的列報位置，暫列於服務及其他之下")
        P.cell(R["veh"], 2, "FY2026＝前九個月＋（第四季營收 − 第四季服務及其他）")
        P.cell(R["vmg"], 2, "FY2027–FY2030 每年 ＋vmd；之後持平")
        P.cell(R["rd"], 2, "FY2026＝前九個月＋第四季假設；之後＝前一年 ×(1＋彈性 × 營收年增)")
        P.cell(R["op"], 2, "與公司 Loss from operations 同口徑（含其他收益與衍生負債公允價值變動）")
        P.cell(R["tax"], 2, "FY2026＝前九個月實績＋第四季假設；之後只對正的稅前利益課稅")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率；股份支付不加回")
        P.cell(R["dwc"], 2, "FY2026 為全年假設（前九個月實績 +8,404）；之後＝比率 × 營收增量")
        for k in ("gr", "gm", "vmg", "opm", "nm", "nig", "pen", "pai"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for k in KEYS:
            if k in ("gr", "gm", "vmg", "opm", "nm", "nig", "pen", "pai", "eps", "chk", "chk2"): continue
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "#,##0.0"
        for y in YRS: P[f"{COL[y]}{R['eps']}"].number_format = "0.00"
        PR[s] = R; rr = b + len(LABS) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "veh", "sv", "hum", "fcfad", "dlv"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），人民幣現金流以人民幣 WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；每股價值以現匯換成港元"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬人民幣）"; D["B4"] = "=px*sh_v/hkcny"
    D["A5"] = "負債 D（借款＋融資租賃）"; D["C5"] = "口徑：營業租賃不計入負債——其成本已在營業利益內扣除（FCFF 視為營業成本），WACC 權重與淨現金同此口徑（DCF 標準規格第 2、3 節）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g（上限 3% 與 rf 取小）"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30）＝現金部位 − 借款 − 融資租賃"; D["B10"] = "=cash_v-debt_v-lease_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/hkcny)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/hkcny)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "檢查：淨現金 − 資產負債表重算（應為 0）"; D["B12"] = f"=ROUND(dcf_nc-(In!E{KR['cash_v']}-In!E{KR['debt_v']}-In!E{KR['lease_v']}),6)"
    D["A13"] = "負債權重 D ÷ (D＋E)"; D["B13"] = "=B5/(B4+B5)"; D["B13"].number_format = "0.0%"; dn("dcf_dw", "DCF!$B$13")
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
        wind = f"MIN(0,h_nwc_25+wc_fy26+SUM(PL!G{R['dwc']}:L{R['dwc']}))"
        D.cell(t + 2, 3, f'=IF(G{b}<0,"終端年仍虧損：終值取「永久虧損」與「收攤並付清供應商淨欠款」損失較小者（規格 v1.1 自洽檢查；此情境 DCF 只作下檔參考）","通過：終端年獲利")')
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=IF(OR(B{t+1}>0,tv_wind=0),B{t+1}*(1-g_tv/ronic)/(wacc-g_tv),MAX(B{t+1}*(1-g_tv/ronic)/(wacc-g_tv),{wind}))"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（2026 年第四季＝FY2026 模型 FCFF − 前九個月推導值）", f"=PL!F{R['fcff']}-fcf_9m"),
                 ("股權價值（百萬人民幣）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，人民幣）", f"=MAX(0,B{t+7})/sh_v"),
                 ("每股價值（評價日，港元）", f"=B{t+8}*hkcny"),
                 ("DCF 情境價值推到 12 個月後（港元；×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt*hkcny"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+3}>=0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(G{b+1}>0,B{t+2}/G{b+1},\"N/M\")"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（港元，推到 12 個月後）", f"=MAX(0,(B{t}+IF(OR(G{b+5}>0,tv_wind=0),G{b+5}*(1+g_tv)/(wacc-g_tv),MAX(G{b+5}*(1+g_tv)/(wacc-g_tv),{wind}))/(1+wacc)^6)+B{t+5}+B{t+6})/sh_v*hkcny*(1+ke)^t_tgt-dps_tgt*hkcny")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6, stub=t + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 64

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價（港元）：DCF（權重見 In 頁，基準一半）＋ Comparable（EV ÷ 營收；其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後（港元）", [f"=dcf_{s}" for s in SC], "DCF 頁")
    cf = lambda s, k: f"PL!G{PR[s][k]}"
    roll = lambda s: f"(PL!G{PR[s]['fcff']}+PL!G{PR[s]['oi']}-MAX(0,PL!G{PR[s]['oi']})*tax_w-PL!G{PR[s]['div']})"
    r_cu = vrow("Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2027 營收 ＋ 淨現金（港元）", [f"=MAX(0,ev_med*{cf(s,'rev')}+dcf_nc-lease_op+DCF!B{DR[s]['stub']}+nc_roll*{roll(s)})/sh_v*hkcny" for s in SC],
                "取用年度 FY2027（預設）：目標時點（2027-11）的近四季營收約等於 FY2027；同業倍數為近四季營收口徑，股價隨每週換價更新（各家收盤日見 In 頁 E 區與 G 區列名）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"=MAX(0,ev_med*rel_k*{cf(s,'rev')}+dcf_nc-lease_op+DCF!B{DR[s]['stub']}+nc_roll*{roll(s)})/sh_v*hkcny" for s in SC], "相對倍數係數基準 1.00（未調整）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note="", fmt=None):
        nonlocal vr
        V.cell(vr, 1, lab); c = V.cell(vr, 2, f); V.cell(vr, 6, note)
        if fmt: c.number_format = fmt
        vr += 1; return vr - 1
    r_tp = one("加權目標價（港元）", f"=E{r_tps}", "", "#,##0.00"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權，港元）", f"=E{r_dcf}", "", "#,##0.00")
    r_cmpt = one("Comparable 目標價（EV ÷ 營收，情境加權，進加權，港元）", f"=E{r_ca}", "", "#,##0.00")
    r_cmpu = one("Comparable 目標價（未調整，情境加權，港元）", f"=E{r_cu}", "", "#,##0.00")
    r_px = one("現價（In 頁 px，港元）", "=px", "", "#,##0.00")
    r_up = one("上檔空間", f"=B{r_tp}/px-1", "", "0.0%"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬人民幣；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}", "", "#,##0.0")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    fb = PR["B"]["fcfad"]
    r_lq = one("期間流動性：情境 B 最低年末淨現金（2026-12 至 FY2030，百萬人民幣；不含新增舉債）",
               f"=dcf_nc+DCF!B{DR['B']['stub']}+MIN(0,PL!G{fb},PL!G{fb}+PL!H{fb},PL!G{fb}+PL!H{fb}+PL!I{fb},PL!G{fb}+PL!H{fb}+PL!I{fb}+PL!J{fb})", "第 10 節第 55 條；淨現金＝現金部位 − 借款 − 融資租賃；為正表示期間不需新增淨舉債。口徑與收支關卡不同：起點為 2026-09-30 淨現金（已反映前九個月推導自由現金流 fcf_9m），加第四季 Stub 與 FY2027 起累計自由現金流扣股利的最低點；收支關卡為 FY2026 全年起五年合計，兩者不可互相推算", "#,##0.0")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100", "", "0.0")
    r_bnd = one("翻轉目標價：升一級／降一級（港元）", f'=IF(B{r_up}>0.5,"無（已是最高級）",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"0.00"))&"／"&IF(B{r_up}<-0.5,"無（已是最低級）",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"0.00"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)", "", "+0.0%;-0.0%")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)", "", "+0.0%;-0.0%")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px", "", "+0.0%;-0.0%")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt", "", "0.00")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬", "0.00")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_evs = one("現行 EV ÷ 近四季營收：小鵬汽車", "=ev_self", "分母：近四季營收（2025 年第四季＋2026 前九個月）", "0.00")
    r_evm = one("同業 EV ÷ 近四季營收中位數（4 家）", "=ev_med", "", "0.00")
    r_rel = one("現行相對倍數（小鵬汽車 ÷ 同業中位數）", "=ev_self/ev_med", "無 10 年比值（未取得）；調整後 Comparable 需要的相對重估倍數＝相對倍數係數 ÷ 本列", "0.00")
    r_sg1 = one("對照（不進估值）：理想汽車", "=ev_li", "第 10 節第 18 條", "0.00")
    r_sg2 = one("對照（不進估值）：智慧車敘事中位數（小米、Tesla）", "=MEDIAN(ev_xm,ev_tsla)", "", "0.00")
    r_ipe = one("隱含 EV ÷ FY2027 營收（加權目標價，情境 B 營收）", f"=(B{r_tp}/hkcny*sh_v-(dcf_nc-lease_op))/PL!G{PR['B']['rev']}", "分母：模型情境 B FY2027 營收", "0.00")
    r_pe = one("隱含 P/E：加權目標價 ÷ 情境 B FY2030 EPS（港元換算）", f'=IF(PL!J{PR["B"]["eps"]}>0,B{r_tp}/(PL!J{PR["B"]["eps"]}*hkcny),"N/M（情境 B FY2030 仍虧損）")', "分母：模型情境 B FY2030 EPS × 匯率（FY2027–FY2028 為虧損，P/E 無意義）", "0.0")
    r_cons = one("市場共識目標價（顯示用；賣方平均，港元；2026-09-29，第三季財報前）", "=tp_cons", "只作對照，不進模型；27 位分析師；財報前，只作歷史對照", "#,##0.00")
    r_pai = one("實體 AI 狹義分部（人形機器人）占合併營收：情境 B FY2030", f"=PL!J{PR['B']['pai']}", "智慧車為公司主體（地圖歸線 1b，占營收約 100%）；狹義實體 AI（人形、Robotaxi）FY2026 為 0", "0.0%")
    r_pav = one("人形機器人占加權目標價（近似：情境 B FY2027 人形營收 ÷ 合併營收 × Comparable 權重）", f"=(1-w_dcf)*PL!G{PR['B']['hum']}/PL!G{PR['B']['rev']}", "Comparable 以 FY2027 營收計；DCF 內人形貢獻另計（毛利率與整體相近，不另拆）", "0.00%")
    V.cell(r_up, 2).number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for L in "BCD": V[f"{L}{r_gate}"].number_format = "#,##0.0"
    V.column_dimensions["A"].width = 74; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, gj=r_gj, wk=r_wk, evs=r_evs, evm=r_evm, rel=r_rel, sg1=r_sg1, sg2=r_sg2, ipe=r_ipe, lq=r_lq, px=r_px, vg=r_vg,
              cons=r_cons, pai=r_pai, pav=r_pav)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司指引、實績、市場共識與線模型同口徑對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或對照", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收（模型）vs 賣方共識（2026-09-29，財報前，只作歷史對照）", f"=PL!F{B_['rev']}", "=cs_rev_fy26", "共識在第三季財報與第四季指引之前；模型＝前九個月實績＋第四季指引中點"),
          ("FY2026 每股盈餘（Non-GAAP＝淨利＋股份支付，÷ 股數）vs 賣方共識", f"=(PL!F{B_['ni']}+q9m_sbc/3*4)/sh_fy26", "=cs_eps_fy26", "股份支付全年以前九個月 ×4/3 估；共識口徑為 Non-GAAP、每股或每 ADS 資料商未標明，依量級判讀為每股"),
          ("2026 年第四季營收（模型＝指引中點）vs 第三季實績", "=rev_q4_B", f"=Q!E{QR['rev']}", "指引 304–318 億，年增約 37–43%"),
          ("2026 年第四季營業利益（模型隱含）vs 第三季實績", f"=PL!F{B_['op']}-(q9m_gp-q9m_rd-q9m_sga+q9m_oth)", f"=Q!E{QR['op']}", "模型第四季仍虧損：交付 17 萬台但銷管費用隨量上升；2025 年第四季（交付 11.6 萬台）營業虧損約 0.4 億"),
          ("FY2026 交付量（千台）vs FY2025", f"=PL!F{B_['dlv']}", "=h_del_25", "前九個月 284.4＋第四季指引中點 171.5"),
          ("FY2027 海外交付（千台）vs 公司目標（較 2026 年翻倍以上）", f"=PL!G{B_['ov']}", "=ov_fy26*2", "基準取公司說法的下緣（至少翻倍；Interested-party），差為 0"),
          ("FY2027 交付量年增（模型）vs 第四季指引年化（季 171.5 千台 ×4）相對 FY2026", f"=PL!G{B_['dlv']}/PL!F{B_['dlv']}-1", f"=del_q4_B*4/PL!F{B_['dlv']}-1", "第四季為旺季且有新車型鋪貨，全年化為上界"),
          ("FY2030 小鵬國內交付 ÷ 中國城市 NOA 新車（占比）vs FY2026", f"=PL!J{B_['dom']}/PL!J{B_['mkt']}/10", f"=PL!F{B_['dom']}/PL!F{B_['mkt']}/10", "捕捉率小於 1 → 占比下降（自研差異化被標配化稀釋）；單位：千台 ÷ 萬台 ÷ 10"),
          ("FY2030 人形機器人 IRON 出貨（台）vs 線 4 全球出貨基準", f"=PL!J{B_['hu']}", f"=hum_ship_fy30_B", "份額假設見 In 頁；公司未給出貨目標"),
          ("FY2028 營業利益率（模型）vs 2025 年第四季實績（約 −0.2%）", f"=PL!H{B_['opm']}", -0.002, "公司目標為汽車業務在中短期達到正現金流與獲利（未給時點）；模型基準到 FY2028 仍虧損——低於公司說法，差距來自研發與銷管彈性取 FY2024→FY2026 兩年實績"),
          ("加權目標價（港元）vs 賣方平均目標價（財報前）", f"=Val!B{r_tp}", "=tp_cons", "賣方多以 2027 年轉盈為前提；本模型基準不轉盈，差距主要在此"),
          ("前九個月推導自由現金流 vs 前九個月營運資金增加（取負）", "=fcf_9m", "=-(q9m_nwc-h_nwc_25)", "前九個月現金消耗約八成可由營運資金（備貨、應付票據減少）解釋")]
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
    hdr(SE, 7, ["驅動", "設定", "鍵", "輸入值", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "情境 B 收支合計（百萬人民幣）", "投資建議（套收支關卡）"])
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
            SE.cell(sr, 9, cs["rt"]); SE.cell(sr, 10, cs["gate"]).number_format = "#,##0"; SE.cell(sr, 11, cs["rec"]); sr += 1
        sr += 1
        SE.cell(sr, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（第 10 節第 32 條）。情境專屬驅動以「情境 B 改為敏感度低／高」呈現，情境 A／C 不動。")
        SE.cell(sr + 1, 1, "說明：折舊、資本支出隨營收等比例（第 44 條）；單車營收下降時成本不另外同步（車輛毛利率為獨立輸入）。相對倍數係數基準 1.00，高案為現行相對倍數。tp_cons、cs_rev_fy26、cs_eps_fy26 只作對照，不列案例。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 40

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = f"對帳 — 本模型使用的線層級變數（讀 {LINE_REL} 與 {HUM_REL} 的「下游取數」頁；與線模型不一致的自設值標明理由）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（低／基準／高）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    def lv(k, y): d = LINE[f"{k}|{y}"]; return f"{d['lo']:.3f}／{d['b']:.3f}／{d['hi']:.3f}"
    def hv(k): d = HUM[k]; return f"{d['lo']:,.0f}／{d['b']:,.0f}／{d['hi']:,.0f}" if d["lo"] is not None else f"—／{d['b']:,.0f}／—"
    rec = [(f"中國城市 NOA 滲透率 {y}", "1b 智慧車", lv(PEN, y), "%", "國內乘用車零售口徑", lref(PEN, y, "C") + f"；下游取數!D{LINE[f'{PEN}|{y}']['row']}:E{LINE[f'{PEN}|{y}']['row']}", "Derived", f"In pen_fy{y % 100}_A／B／C → PL 命題模組（NOA 新車數）→ 國內交付", "一致（A＝高、B＝基準、C＝低）") for y in (2026, 2027, 2028, 2030, 2032)]
    rec += [("中國城市 NOA 新車數 2026（萬台）", "1b 智慧車", lv(NOA, 2026), "萬台", "滲透率 × 國內零售", lref(NOA, 2026, "C"), "Derived", "In noa_fy26_A／B／C → PL 各年 NOA 新車數（零售＝本值 ÷ 2026 滲透率）", "一致"),
            ("中國城市 NOA 新車數 2030（萬台，只作對照）", "1b 智慧車", lv(NOA, 2030), "萬台", "同上", lref(NOA, 2030, "C"), "Derived", "不進公式；本模型 2030 NOA 新車＝滲透率 × 零售，應與本列相同", "一致"),
            ("每車智能內容、城市 NOA 每車內容", "1b 智慧車", "未讀", "USD/車", "外購方案的每車內容", LINE_REL + " 下游取數（建議讀者為方案商與零組件）", "—", "無：小鵬為整車廠自研，營收為整車售價，不是每車內容", "不適用"),
            ("中國 L3 滲透率", "1b 智慧車", "未讀", "%", "車廠擔責 L3", LINE_REL + " 下游取數", "—", "無：L3 收費或保險分潤公司未揭露，不建模（列風險登錄）", "不適用")]
    rec += [(f"全球人形機器人出貨 {y}", "4 人形", hv(f"SHIP_{y}"), "台/年", "全球、含小型機", href(f"SHIP_{y}", "C") + f"；下游取數!D{HUM[f'SHIP_{y}']['row']}:E{HUM[f'SHIP_{y}']['row']}", "Derived", f"In hum_ship_fy{y % 100}_A／B／C → PL 人形出貨", "一致（A＝高、B＝基準、C＝低）") for y in range(2027, 2033)]
    rec += [(f"全尺寸人形售價 {y}", "4 人形", hv(f"HUM_PRICE_{y}"), "USD/台", "出廠價；低欄＝低出貨情境（售價較高）", href(f"HUM_PRICE_{y}", "C"), "Derived", f"In hum_px_fy{y % 100}* → PL 人形售價（中間年份幾何內插）", "一致（A 讀高欄、C 讀低欄，與出貨同情境）") for y in (2026, 2028, 2030, 2035)]
    rec += [("全尺寸人形每台製造成本 2026", "4 人形", hv("HUM_MFG_2026"), "USD/台", "BOM ÷ 良率＋人工＋固定分攤", href("HUM_MFG_2026"), "Derived", "In hum_gm（＝1 − 製造成本 ÷ 售價）", "一致（由線模型兩個值推導毛利率）"),
            ("小鵬 IRON 占全球人形出貨份額", "4 人形", "0.5%／2%／5%", "%", "本模型自設", "線模型無廠商份額", "Assumed", "In hum_shr → PL 人形出貨", "線模型未提供；自設並標 Assumed（沒有出貨實績）"),
            ("Robotaxi 滲透率、每英里價格與成本", "1 Robotaxi", "未讀", "—", "線模型為美國叫車市場口徑", "physical_ai/lines/robotaxi/dist/20261226_Robotaxi單位經濟_v0.3.xlsx 下游取數", "—", "無：小鵬 Robotaxi 只取得廣州 L4 示範營運許可，沒有車隊、里程或營收揭露；線模型無中國市場變數", "不適用（未建模，列風險登錄）"),
            ("實體 AI 分部占營收與估值（第四批補充第 5 點）", "—", "見 Val 頁", "%", "智慧車為公司主體，占營收約 100%；狹義實體 AI（人形、Robotaxi）FY2026 為 0", "Val 頁「實體 AI 狹義分部」兩列", "Derived", "評等由汽車銷售分部（交付量、車輛毛利率、費用彈性）決定", "—")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 34; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("中國車市量縮與價格戰（2026 年 1–10 月乘用車零售年減約兩成）", "部分（捕捉率、單車營收、車輛毛利率的情境 C）", "線模型的國內零售為常數，未另設量縮情境", "乘聯會月度零售、小鵬月度交付"),
             ("城市 NOA 標配化使自研差異化消失", "是（捕捉率小於 1）", "基準假設小鵬只吃到 NOA 新車成長的三成半", "小鵬國內交付 ÷ 城市 NOA 新車"),
             ("海外關稅與在地化（歐盟反補貼稅、各國認證）", "部分（海外年增情境與衰減）", "關稅稅率與在地生產成本未取得", "月度海外交付、海外門市數"),
             ("研發投入持續高於營收成長（晶片、人形、Robotaxi、飛行汽車）", "是（研發彈性；Sens 高案為 1.00）", "2026 前三季研發年增約 31%", "季度研發費用"),
             ("人形機器人 IRON 量產與需求", "是（份額、爬坡；規模小）", "沒有出貨實績與售價", "2027 年第二季對外交付與公司揭露的出貨量"),
             ("Robotaxi 與 L3 收費", "否", "只有示範營運許可，沒有營收或車隊揭露；線模型為美國口徑", "廣州營運規模、對外方案合作公告"),
             ("技術研發服務收入的對象與持續性", "否（併入服務及其他成長路徑）", "合作對象與金額新聞稿未揭露；未找到", "年報關聯方與主要客戶附註"),
             ("飛行汽車（匯天）投入與併表範圍", "否", "未取得持股與併表資訊", "年報"),
             ("應付票據與受限制現金（票據保證金）", "是（淨現金已扣受限制現金；Sens 高案為公司口徑）", "應付票據 154 億、受限制現金與存款約 96 億", "季度資產負債表"),
             ("汽車金融分期應收款（約 110 億）信用風險", "否", "逾期與撥備未取得", "年報"),
             ("RSU／選擇權稀釋與或有對價（收購滴滴智慧電動車業務）", "部分（股數高案）", "數量與剩餘或有對價未取得", "年報股份激勵與或有對價附註"),
             ("港股與美股價差（2026-11-20 美股收盤換算低於港股約一成）", "否", "現價依規定取港股收盤", "兩地下一交易日價格")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 54; RK.column_dimensions["C"].width = 60

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([Q3R, Q1R, FY25, FY23, Q1R25, CALL, CNEV, SACF, SAST, YBETA, SAFC, "stockanalysis.com HKG:1211、HKG:2015、HKG:1810 statistics 頁（讀取 2026-11-29）", TSLA_SRC, YCL, CNRF, DAMO,
                            LINE_REL + "（下游取數）", HUM_REL + "（下游取數）", "physical_ai/map/profiles/9868.md（背景）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    Bp = PR["B"]
    RD["A1"] = f'="小鵬汽車 XPeng（9868.HK）個股模型 {VER}｜build_id "&Sens!D2&"｜資料截止日 2026 年 12 月 23 日｜成品日 2026 年 12 月 25 日｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'
    RD["A2"] = '="資料截止日 2026 年 12 月 23 日（財報為 2026 年第三季未經審核業績，11 月 16 日公布）；成品日 2026 年 12 月 25 日；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 港元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：小鵬汽車的股價由「交付量放大後，車輛毛利與費用槓桿能否讓汽車本業轉盈」決定——國內交付＝中國城市 NOA 新車（線 1b）的成長 × 捕捉率（自研智駕被標配化稀釋後，小鵬還能吃到多少），海外交付為成長路徑；人形機器人 IRON（線 4）與 Robotaxi 是選擇權，目前沒有營收"
    RD["A4"] = (f'="在情境 B FY2026 營收 "&TEXT(PL!F{Bp["rev"]},"#,##0")&" 百萬人民幣（前九個月實績＋第四季指引中點）、FY2027 交付 "&TEXT(PL!G{Bp["dlv"]},"0")&" 千台（年增 "&TEXT(PL!G{Bp["dlv"]}/PL!F{Bp["dlv"]}-1,"0%")&"）、車輛毛利率每年 +"&TEXT(vmd_B*100,"0.0")&"pt、研發與銷管彈性 "&TEXT(e_rd,"0.00")&"／"&TEXT(e_sga,"0.00")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 港元（DCF "&TEXT(Val!B{r_dcft},"0.00")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬人民幣）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 港元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"；現行 EV ÷ 營收 "&TEXT(Val!B{r_evs},"0.00")&" 倍、同業中位數 "&TEXT(Val!B{r_evm},"0.00")&" 倍（相對 "&TEXT(Val!B{r_rel},"0.00")&"）"'
    RD["A6"] = "失效條件（可觀察）：季度交付連兩季低於 13 萬台；車輛毛利率連兩季低於 11%；季度研發與銷管合計超過 65 億人民幣而營收未達 300 億；海外年交付 2027 年低於 16 萬台（保守情境）；公司口徑現金部位（含受限制現金，9 月底 454 億）跌破 350 億人民幣"
    RD["A7"] = "範圍：不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。國內與海外交付、單車營收公司未分別揭露（海外只有管理層口頭數字）；技術研發服務的對象與金額未找到；Robotaxi 只有示範營運許可，未建模；飛行汽車未建模；人形機器人沒有出貨實績，以線 4 全球出貨 × 假設份額建子列；季度新聞稿沒有現金流量表，前九個月自由現金流為資產負債表推導值。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = f'="實體 AI 比重：依地圖分組，小鵬整體屬線 1b 智慧車（占營收約 100%）；狹義實體 AI（人形機器人、Robotaxi）FY2026 營收為 0，情境 B FY2030 人形機器人占合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"、占加權目標價約 "&TEXT(Val!B{r_pav},"0.00%")&"。評等由汽車銷售分部決定（交付量、車輛毛利率、費用彈性），不靠人形與 Robotaxi"'
    RD["A9"] = (f'="問：交付量放大能否讓汽車本業轉盈？答：情境 B 營業利益 FY2026 "&TEXT(PL!F{Bp["op"]},"#,##0")&" → FY2028 "&TEXT(PL!H{Bp["op"]},"#,##0")&" → FY2030 "&TEXT(PL!J{Bp["op"]},"#,##0")&" 百萬人民幣（營業利益率 "&TEXT(PL!J{Bp["opm"]},"0.0%")&"）；情境 A FY2028 為 "&TEXT(PL!H{PR["A"]["op"]},"#,##0")&"、情境 C 為 "&TEXT(PL!H{PR["C"]["op"]},"#,##0")&"。問：現金撐得住嗎？答：情境 B FY2026–30 自由現金流合計 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬人民幣，期間最低年末淨現金 "&TEXT(Val!B{r_lq},"#,##0")&" 百萬人民幣（口徑不同：淨現金以 2026-09-30 為起點，已反映前九個月推導自由現金流 "&TEXT(fcf_9m,"#,##0")&"，再加第四季與 FY2027 起累計；收支關卡為 FY2026 全年起五年合計；淨現金為正只表示期間不需新增淨舉債，不表示收支打平）。問：人形機器人有多重要？答：情境 B FY2030 人形營收占合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"，結論不靠它（模型輸出，非獨立證據）。"')
    RD["A10"] = (f'="相對公司說法：公司稱汽車業務中短期要達到正現金流與獲利（未給時點）；模型情境 B FY2027 營業利益為 "&TEXT(PL!G{Bp["op"]},"#,##0")&" 百萬人民幣，"&IF(PL!G{Bp["op"]}<0,"低於","高於或等於")&"損益兩平；賣方平均目標價 "&TEXT(tp_cons,"0.00")&" 港元（財報前），加權目標價"&IF(Val!B{r_tp}<tp_cons,"低於","高於")&"它 "&TEXT(ABS(Val!B{r_tp}/tp_cons-1),"0%")')
    s_last = 7 + len(sens["cases"]) if sens else 8
    RD["A11"] = (f'="收支關卡的穩健性：情境 B 合計 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬人民幣，相當於 FY2026–30 累計營收的 "&TEXT(Val!C{r_gate}/SUM(PL!F{Bp["rev"]}:J{Bp["rev"]}),"+0.0%;-0.0%")&"；敏感度 "&COUNTA(Sens!K8:K{s_last})&" 案中有 "&COUNTIF(Sens!K8:K{s_last},"收支不足")&" 案的投資建議變成「收支不足」（估值評等為買進以上而情境 B 收支合計為負）"')
    wb.save(path)
    return VR, PR, DR, NAMES

# ---------------- 重算與讀值 ----------------
LO = "file://" + os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_xpeng_profile")
def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for attempt in range(2):
        try:
            subprocess.run(["soffice", f"-env:UserInstallation={LO}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + srcs,
                           check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=175)
            break
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", "lo_xpeng_profile"])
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
    """ovs：[(tag, override dict)] → {tag: vals}；分批由 LibreOffice 轉換"""
    d = tempfile.mkdtemp(prefix="xp_"); paths = []; VRs = {}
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

SHORT = {"del_q4_B": "第四季交付量（情境 B）", "rev_q4_B": "第四季營收（情境 B）", "sv_q4": "第四季服務及其他營收", "ov_fy26": "2026 全年海外交付量", "capt_B": "捕捉率（情境 B）", "gov_B": "海外交付年增 FY2027（情境 B）",
         "fade_ov": "海外年增衰減係數", "dasp_B": "單車營收年變化（情境 B）", "gsv_B": "服務及其他年增（情境 B）", "fade_sv": "服務及其他年增衰減係數", "hum_shr": "IRON 占全球人形出貨份額",
         "hum_ramp_fy27": "IRON 爬坡係數 FY2027", "hum_ramp_fy28": "IRON 爬坡係數 FY2028", "hum_gm": "人形機器人毛利率", "vm_q4": "第四季車輛毛利率", "vmd_B": "車輛毛利率每年變化（情境 B）", "vm_adj": "車輛毛利率平移（三情境）",
         "gm_sv": "服務及其他毛利率", "rd_q4": "第四季研發費用", "sga_q4": "第四季銷管費用", "oth_q4": "第四季其他營業收益", "e_rd": "研發費用彈性", "e_sga": "銷管費用彈性", "oth_lt": "FY2027 起其他營業收益",
         "nonop_q4": "第四季業外淨額", "nonop_lt": "FY2027 起業外淨額", "tax_q4": "第四季所得稅", "tax_w": "所得稅率", "sh_v": "評價日股數", "cash_v": "現金部位（高＝計入受限制現金）", "wc_fy26": "FY2026 營運資金增加",
         "erp": "股權風險溢酬", "beta": "β", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC ±1pt", "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "營運資金增加 ÷ 營收增量",
         "w_dcf": "DCF 權重", "ev_med": "同業 EV ÷ 營收倍數", "rel_k": "相對倍數係數", "tv_wind": "終端年虧損的終值改回永久虧損", "nc_roll": "Comparable 淨現金改回 2026 年底"}
PENK = [f"pen_fy{y % 100}_B" for y in (2026, 2027, 2028, 2030, 2032)]
SKIP = set(PENK) | {"tp_cons", "cs_rev_fy26", "cs_eps_fy26"}

def write_readme(path, VR, PR, DR, sens, revs, scan):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    IV = {I.cell(r, 1).value: I.cell(r, 5).value for r in range(4, I.max_row + 1) if I.cell(r, 1).value}
    f2 = lambda x: f"{x:,.2f}"; f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    gate = [g(f"{c}{VR['gate']}") for c in "BCD"]
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['ca'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {f0(gate[i])} |" for i, s in enumerate(SC))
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
    def sc(k): c = sens_by.get(k); return f"{f2(c['tp'])} 港元（上檔 {pc(c['up'])}，{c['rt']}）" if c else "—"
    ends = [sens_by[k]["rt"] for k in ("ev_med_lo", "rel_k_hi", "w_C", "w_A") if k in sens_by]
    base_rt = g(f"B{VR['rt']}")
    robust = (f"端點案例（同業倍數低案、現行相對倍數、只看情境 C、只看情境 A）的估值評等都是{base_rt}（區間穩健性：穩健）。" if all(e == base_rt for e in ends) else
              f"端點案例（同業倍數低案、現行相對倍數、只看情境 C、只看情境 A）的估值評等為{'、'.join(ends)}；基準估值評等{base_rt}只在點值成立（區間穩健性：不穩健）。")
    tpl = lambda k: g(f"B{VR[k]}")
    pev = tpl("pe"); pes = pev if isinstance(pev, str) else format(pev, ".1f") + " 倍"
    pdt = IV["px_date"]; pdt = pdt.strftime("%Y-%m-%d") if hasattr(pdt, "strftime") else "最新收盤"
    FXN = "以最新收盤的 HKD=X 與 CNY=X 換算"
    def sd(w):
        c = next(c for c in sens["cases"] if w in c["drv"]); return f"{f2(c['tp'])} 港元（上檔 {pc(c['up'])}，{c['rt']}）"
    txt = f"""# physical_ai/xpeng — 小鵬汽車 XPeng（9868.HK）個股模型 {VER}

{RD['A2'].value}｜build_id `{sens['build_id']}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

港交所主板與紐交所雙重主要上市（美股 XPEV，每 ADS＝2 股，只作參考）；報表人民幣、US GAAP，股價與目標價港元（{FXN}，1 人民幣＝{IV['hkcny']:.4f} 港元）。本 README 的數字由 `build_xpeng.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** 國內與海外的交付、單車營收、毛利沒有分開建（公司只在法說口頭給海外占比）；技術研發服務的對象與金額未找到，併入「服務及其他」成長路徑；Robotaxi 只有廣州 L4 示範營運許可、沒有營收或車隊揭露，未建模（線 1 Robotaxi 模型為美國口徑，無可讀變數）；飛行汽車未建模；人形機器人 IRON 沒有出貨實績與售價，只以線 4 全球出貨 × 假設份額建一條子列；季度新聞稿沒有現金流量表，前九個月自由現金流由資產負債表兩期差推導；期末流通股數、RSU 與選擇權、或有對價餘額、長期投資公允價值未取得；同業吉利、零跑、蔚來的股價自 12 月 26 日起隨每週收盤更新，淨現金與營收停在資料商頁面日；賣方共識為第三季財報前的資料商頁面。

**{RD['A8'].value}**

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

命題回覆：{RD['A9'].value}

{RD['A11'].value}。

{RD['A10'].value}。

**結論的證據邊界：** 加權目標價靠情境 A 撐住：DCF 三情境為 {f2(g('B'+str(VR['dcfr'])))}／{f2(g('C'+str(VR['dcfr'])))}／{f2(g('D'+str(VR['dcfr'])))} 港元（情境 C 即使改用收攤算法，股權價值仍為負，取 0），情境加權 {f2(dcf)} 港元（{pc(dcf/IV['px']-1)}）；只看 Comparable 為 {f2(cmp_)} 港元（{pc(cmp_/IV['px']-1)}）；只看情境 B：{sc('w_B')}；只看情境 C：{sc('w_C')}；只看情境 A：{sc('w_A')}。Comparable 用中國車廠四家（比亞迪 {IV['ev_byd']:.2f}、吉利 {IV['ev_geely']:.2f}、零跑 {IV['ev_leap']:.2f}、蔚來 {IV['ev_nio']:.2f}）的 EV ÷ 營收中位數 {tpl('evm'):.2f} 倍（Analogy），小鵬現行 {tpl('evs'):.2f} 倍、已高於同業。**方法選擇會改變評等：** 若同業改回 v0.1 的比亞迪、理想、小米、Tesla，{sd('同業改回')}；本版不採用，因為中位數由手機公司小米決定。小鵬維持現在對同業的溢價：{sc('rel_k_hi')}；WACC 加 2 個百分點：{sd('WACC 加 2')}；供應商帳期縮短到 60 天：{sd('供應商帳期')}。{robust}結論主要建立在 Assumed（捕捉率、車輛毛利率路徑、海外成長）與 Analogy（產業 β、同業倍數）輸入上；Verified 的實績只錨定 FY2023–FY2025 與 2026 前三季，Interested-party 的第四季指引錨定 FY2026。

## 估值（評價日 2026-12-31；目標時點約 12 個月；港元）
| 情境 | DCF（推到 12 個月後） | Comparable（EV ÷ 營收 × FY2027 營收） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，百萬人民幣） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 港元**（DCF {f2(dcf)}、Comparable {f2(cmp_)}），現價 {IV['px']:.2f}（{pdt} 收盤），上檔 {pc(up)}，估值評等 **{tpl('rt')}**；收支關卡 {tpl('gj')}（情境 B {f0(gate[1])} 百萬人民幣）→ 投資建議 **{tpl('rec')}**。情境 B 期間最低年末淨現金 {f0(tpl('lq'))} 百萬人民幣（不含新增舉債）；此數與收支關卡口徑不同，不可並列推論「收支沒問題」：淨現金以 2026-09-30 為起點（已反映前九個月推導自由現金流 {f0(IV['fcf_9m'])}），只累計第四季 Stub（{f0(wb['DCF'][f"B{DR['B']['stub']}"].value)}）與 FY2027 起各年，且只取累計低點；收支關卡則是 FY2026 全年起五年合計 {f0(gate[1])}。淨現金為正表示期間不需新增淨舉債，不表示收支打平。賣方平均目標價 {IV['tp_cons']:.2f} 港元（27 位，2026-09-29，第三季財報前，只作歷史對照）。
- 方法：DCF 標準版 FCFF（WACC／ke／g／RONIC＝{tpl('wk')}）50%＋Comparable 50%（中國車廠 4 家〔比亞迪、吉利、零跑、蔚來，與理想模型同一組〕EV ÷ 近四季營收中位數 × 相對倍數係數 1.00〔未調整〕× FY2027 營收＋FY2027 年底淨現金，另扣營業租賃）。Comparable 取用年度 FY2027；小鵬 FY2027 在情境 B 仍虧損，前瞻 P/E 不可用，故用 EV ÷ 營收。小米、Tesla、理想的倍數只作對照。
- 隱含 EV ÷ FY2027 營收（加權目標價）{tpl('ipe'):.2f} 倍；隱含 P/E（÷ 情境 B FY2030 EPS）{pes}。現行相對倍數（小鵬 ÷ 同業中位數）{tpl('rel'):.2f}。

## 營收與標準損益（情境 B，百萬人民幣；FY2023–FY2025 實績、FY2026 起模型；US GAAP）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| 中國城市 NOA 新車（萬台，線 1b） | {yr('B','mkt','{:,.0f}')} |
| 國內交付（千台） | {yr('B','dom')} |
| 海外交付（千台） | {yr('B','ov')} |
| 交付量合計（千台） | {yr('B','dlv')} |
| 單車營收（千元） | {yr('B','asp')} |
| 汽車銷售營收 | {yr('B','veh','{:,.0f}')} |
| 服務及其他營收 | {yr('B','sv','{:,.0f}')} |
| 其中：人形機器人 IRON（命題子列） | {yr('B','hum','{:,.0f}')} |
| 營收（合併） | {yr('B','rev','{:,.0f}')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 車輛毛利率 | {yr('B','vmg','{:.1%}')} |
| 營業利益（公司口徑） | {yr('B','op','{:,.0f}')} |
| 稅後淨利 | {yr('B','ni','{:,.0f}')} |
| EPS（人民幣元） | {yr('B','eps','{:.2f}')} |
| FCFF | {yr('B','fcff','{:,.0f}')} |

- 命題模組：國內交付 FY2027 起＝前一年 ×(1＋捕捉率 × 中國城市 NOA 新車年增〔線 1b 下游取數；A＝高、B＝基準、C＝低〕)；捕捉率 A／B／C＝{IV['capt_A']:.2f}／{IV['capt_B']:.2f}／{IV['capt_C']:.2f}（Assumed）。海外交付 FY2026 約 10 萬台（管理層口頭，Interested-party），FY2027 年增 A／B／C＝{IV['gov_A']:.0%}／{IV['gov_B']:.0%}／{IV['gov_C']:.0%}，之後每年 ×{IV['fade_ov']:.2f} 衰減。
- FY2026＝前九個月實績（Q 頁）＋第四季（交付與營收取公司指引上緣／中點／下緣，車輛毛利率 {IV['vm_q4']:.1%}、研發 {IV['rd_q4']:,.0f}、銷管 {IV['sga_q4']:,.0f} 為假設）。
- 費用：研發與銷管＝前一年 ×(1＋彈性 × 營收年增)，彈性取 FY2024→FY2026 兩年 {IV['e_rd']:.2f}／{IV['e_sga']:.2f}（Derived；FY2026 含第四季假設）。單看 2026 年，研發約 +23%、營收約 +15%，彈性更高（Sens 高案 1.00）。
- 營業利益與公司「Loss from operations」同口徑（含其他收益與或有對價衍生負債公允價值變動）；Hist 與 Q 頁逐期核對為 0。

## 主要驅動與標記
- 捕捉率（`capt_*`）：Assumed（B 區間 0.15–0.55）；NOA 新車數：Derived（線 1b）。
- 車輛毛利率路徑（`vm_q4`、`vmd_*`）：Assumed（B 每年 +0.5pt，區間 0～+1.0pt）。
- 研發與銷管彈性（`e_rd`、`e_sga`）：Derived（FY2024→FY2026 兩年），區間為假設。
- 同業倍數（`ev_med`）與相對倍數係數（`rel_k`）：Analogy／Assumed。
- 結論主要建立在 Assumed 與 Analogy 輸入上。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 捕捉率（國內交付相對 NOA 新車成長） | 月度交付（國內＝合計 − 海外）、城市 NOA 滲透率半年度資料 |
| 海外交付年增 | 月度海外交付；公司目標 2027 年翻倍以上 |
| 車輛毛利率 | 季報車輛毛利率（Q3 2026 為 13.1%） |
| 研發、銷管彈性 | 季報研發與銷管費用相對營收 |
| 第四季與 FY2026 | 2026 年第四季業績（約 2027-03）：交付 169–174 千台、營收 304–318 億 |
| IRON 份額 | 2027 年第二季起對外交付量 |
| Comparable 倍數（Analogy） | 同業 EV ÷ 營收；小鵬自身倍數是否向同業收斂 |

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
- 線 1b（`{LINE_REL}` 下游取數）：中國城市 NOA 滲透率 2026／2027／2028／2030／2032（C、D、E 欄＝低、基準、高 → 情境 C、B、A）與 NOA 新車數 2026 → 命題模組，照取、無不一致。每車智能內容、L3 滲透率未讀（小鵬為整車廠自研，營收是整車售價）。
- 線 4（`{HUM_REL}` 下游取數）：全球人形出貨 2027–2032、全尺寸售價 2026／2028／2030／2035、每台製造成本 2026 → 人形子列，照取。自設值：小鵬占全球出貨份額 {IV['hum_shr']:.1%}（線模型無廠商份額；Assumed，區間 0.5%–5%）。
- 線 1 Robotaxi：未讀（線模型為美國叫車口徑；小鵬 Robotaxi 無營收揭露）。

## 限制、未取得資料與待查
- 未找到／未取得：2025 年海外交付量原始數字、國內外單車營收與毛利、技術研發服務對象與金額、期末流通股數與 RSU、或有對價餘額、長期投資公允價值、2026 年資本支出與折舊（季度新聞稿無現金流量表）、IRON 售價與出貨目標、Robotaxi 車隊與成本、前十大股東、零跑 12 月 23 日的股價（用 12 月 8 日頁面值）、蔚來第三季財報後的淨現金與營收。
- FY2023–FY2025 折舊、資本支出、營業現金流取資料商彙整（Interested-party），未回 20-F 核對。
- 2026-09-30 租賃負債的營業／融資分類與 2025-12-31 差異大（融資租賃 7.96 億 → 47.0 億），可能為新聞稿擷取時的列對應問題；本模型依 DCF 標準規格只把融資租賃（{IV['lease_v']:,.1f}）計入負債與淨現金，營業租賃的成本已在營業利益內扣除、不列負債；若原文分類有誤，淨現金與 WACC 權重會跟著變，分類未二次核對。
- 10 月約 5.02 萬台、11 月 60,041 台（公司公告，CnEVPost 12 月 1 日 https://cnevpost.com/2026/12/01/roundup-nov-2026-deliveries-automakers-china/）；要落在第四季指引內，12 月需 58,722–63,722 台。模型沿用指引，未自行上調。現價用港股收盤，美股 XPEV 只作參考。
- rf、CRP 沿用本專案其他中國模型取值（逾期，跨模型一致）。DCF 為本模型自寫，公式與 `docs/plan/個股DCF標準規格.md` 相同；β 用全球車廠產業 β（Damodaran 2026 年 1 月表，扣除現金後 1.15）依負債占資本 {wb['DCF']['B13'].value:.1%} 重新加槓桿，DCF 對 WACC 敏感。
- 具名儲存格掃描：{scan}。
- 未做：獨立核對（待外層流程）；check_display（無 display_check.json）。

## 檔案
- `build_xpeng.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（2026 年 12 月 25 日）：見下方修正紀錄。
- v0.1（2026 年 11 月 29 日）：初版；評等強力買進、投資建議收支不足。

## 修正紀錄
- v0.2（2026 年 12 月 25 日）：(1) 同業由比亞迪、理想、小米、Tesla 改為中國車廠四家（比亞迪、吉利、零跑、蔚來），中位數由 0.93 倍（11 月 20 日價格；換成 12 月 23 日價格約 0.84 倍）降為約 0.30 倍（吉利、零跑、蔚來的倍數與比亞迪模型 v0.2 同值，分別是 12 月 21 日、12 月 8 日、12 月 23 日；先前採 10–11 月頁面值時為 0.395 倍）；(2) β 由小鵬股票 β 1.02 改為全球車廠產業 β 重新加槓桿；(3) 研發與銷管彈性納入公司自己 2026 年的數字，0.54／0.42 改為 0.70／0.45；(4) 淨現金排除受限制現金 95.7 億；(5) 2027 年海外交付由 +70% 上調到翻倍（公司說法；第四季年化已 16 萬台），之後衰減加快；(6) Comparable 扣營業租賃、淨現金推到 FY2027 年底；(7) 終端年仍虧損時終值改用收攤算法；(8) 人民幣與港元匯率改成和股價一起每週更新（原本停在 11 月 20 日）；(9) 失效條件的海外交付門檻由 13 萬台改為 16 萬台，與保守情境一致，現金門檻註明是公司口徑。理想模型用同樣的做法。
- v0.2（補修，12 月 26 日）：改讀智慧車線 v0.3（線控轉向與線控煞車滲透率下修、城市 NOA 授權費上修）。同一收盤價下目標價 30.97 → 30.53 港元、上檔 −19.3% → −20.4%，評等不變（中立）。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(txt)


def main():
    tmpd = tempfile.mkdtemp(prefix="xp0_"); p0 = os.path.join(tmpd, "b.xlsx"); VR0, _, _, _ = build(p0); o0 = recalc_many([p0], os.path.join(tmpd, "o"))[0]
    wv = openpyxl.load_workbook(o0, data_only=True); rel_now = wv["Val"][f"B{VR0['rel']}"].value
    evmed = wv["Val"][f"B{VR0['evm']}"].value
    INV = {r_[0]: r_ for r_ in wv["In"].iter_rows(values_only=True) if r_[0]}
    shutil.rmtree(tmpd, ignore_errors=True)
    for i, row in enumerate(ROWS):
        if row[0] == "rel_k": ROWS[i] = row[:5] + (round(rel_now, 4),) + row[6:]
    INV["rel_k"] = INV["rel_k"][:5] + (round(rel_now, 4),) + INV["rel_k"][6:]
    base = run_cases([("base", {})])["base"]; px0 = base["tp"] / (1 + base["up"])
    print("基準", base)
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
    for side in ("lo", "hi"):
        ov = {k: in_val(k, side) for k in PENK}
        tag = f"pen_{side}"; jobs.append((tag, ov))
        meta[tag] = dict(drv="中國城市 NOA 滲透率 2026–2032（情境 B，五年同動，線 1b " + ("低" if side == "lo" else "高") + "）" + ("（低）" if side == "lo" else "（高）"),
                         set="線 1b 下游取數 " + ("C" if side == "lo" else "E") + " 欄", key=", ".join(PENK), val=None)
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
        meta[tag] = dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}", val=None)
    old_med = sorted([INV["ev_byd"][4], INV["ev_li"][4], INV["ev_xm"][4], INV["ev_tsla"][4]]); old_med = (old_med[1] + old_med[2]) / 2
    for tag, ov, drv, st, key in (("wacc2", {"wacc_adj": 0.02}, "WACC 加 2 個百分點", "wacc_adj＝+0.02", "wacc_adj"),
                                  ("beta_old", {"beta": 0.67 * 1.025 + 0.33}, "β 改回 v0.1 舊做法（小鵬股票 β）", "beta＝1.017", "beta"),
                                  ("peer_old", {"ev_med": old_med}, "同業改回 v0.1 四家（比亞迪、理想、小米、Tesla）", f"ev_med＝{old_med:.3g}", "ev_med"),
                                  ("supp60", {"cash_v": INV["cash_v"][4] - 15700.0}, "供應商帳期縮短到 60 天：一次付清約 253 億，並釋出受限制現金 96 億", "cash_v 減 157 億", "cash_v")):
        jobs.append((tag, ov)); meta[tag] = dict(drv=drv, set=st, key=key, val=None)
    res = run_cases(jobs)
    cases = []
    for tag, _ in jobs:
        r = res[tag]; cases.append(dict(**meta[tag], tp=r["tp"], dcf=r["dcf"], cmp=r["cmp"], up=r["up"], rt=r["rt"], gate=r["gate"], rec=r["rec"]))
        print(tag, round(r["tp"], 3), r["rt"])
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", val=None, tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"], rec=("收支不足" if base["gate"] < 0 and rating(up_) in ("買進", "強力買進") else rating(up_))))
    tiers = [0.5, 0.25, -0.25, -0.5]; up0 = base["up"]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    targets = [("目標價＝現價（上檔 0%）", 0.0)] + ([(f"升一級邊界（上檔 {upper:+.0%}）", upper)] if upper is not None else []) + ([(f"降一級邊界（上檔 {lower:+.0%}）", lower)] if lower is not None else [])
    SOLVE = [("vm_adj", -0.12, 0.12, "車輛毛利率平移（FY2027 起，三情境同動；其他不變，整本重算）"),
             ("e_rd", 0.0, 2.0, "研發費用對營收成長的彈性（三情境同動）"),
             ("ev_med", 0.0, 4.0, "同業 EV ÷ 營收倍數（Comparable；DCF 不動）")]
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
    tmp = tempfile.mkdtemp(prefix="xpf_"); raw = os.path.join(tmp, NAME)
    VR, PR, DR, NAMES = build(raw, {}, sens, revs); out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(os.path.join(dist, NAME), data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("模型狀態", wbv["Sens"]["D3"].value)
    allnames = list(openpyxl.load_workbook(os.path.join(dist, NAME)).defined_names.keys())
    bad = [n for n in allnames if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    scan = f"成品共 {len(allnames)} 個具名儲存格，以 ^[A-Za-z]{{1,3}}[0-9]+$ 與 ^[RrCc][0-9] 掃描，不合規 {len(bad)} 個" + (f"（{bad}）" if bad else "")
    print(scan); assert not bad
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    write_readme(os.path.join(dist, NAME), VR, PR, DR, sens, revs, scan)
    json.dump(dict(company="小鵬汽車 XPeng", ticker="9868.HK", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=v, unit="RMB m", source=FY25)
                                      for n, l, v in (("汽車銷售（Vehicle sales）", "汽車銷售營收", 68378.920), ("服務及其他（Services and others）", "服務及其他營收", 8340.822))],
                   sublines=[dict(parent="服務及其他（Services and others）", labels=["服務及其他：既有業務（子列）", "服務及其他：人形機器人 IRON（命題子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 服務及其他（應為 0）"],
                   note="公司為單一營運分部，營收分類為汽車銷售、服務及其他（季度與年度業績新聞稿）；PL 頁營收列直接用這兩類，Hist 頁（FY2023–FY2025）與 Q 頁（Q3'25、2026 前三季）另有分部合計核對。人形機器人 IRON 尚無營收，公司未揭露未來列報位置，暫列為服務及其他之下的命題子列（FY2026 以前為 0）"),
              open(os.path.join(HERE, "segments.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

if __name__ == "__main__":
    sys.path.insert(0, HERE)
    main()
