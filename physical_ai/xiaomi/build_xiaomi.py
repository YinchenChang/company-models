# 小米集團 Xiaomi（1810.HK）個股模型 v0.1 — AI實體應用 Project（線 2 智慧車＋線 4 人形；大型集團分部估值）
# 用法：python3 physical_ai/xiaomi/build_xiaomi.py            → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、segments.json、sens.json，並跑核對
#       python3 physical_ai/xiaomi/build_xiaomi.py --raw OUT  → 只寫一本（讀環境變數 XIAOMI_OVERRIDE 的 JSON 覆寫 In 頁基準值）
# 會計年度＝曆年（12 月決算，IFRS，報表幣別人民幣）。金額：百萬人民幣（RMB m）；股數：百萬股；目標價：港元／股。
# 結構：README、In、Hist、Q、PL（三情境：手機×AIoT 四條子列 → 創新業務三條子列〔汽車命題模組讀線 2、人形命題模組讀線 4〕→ 標準損益 → 現金流）、
#       DCF（創新業務分部 DCF＋人形分部 DCF）、Val（分部加總）、Recon、Sens、對帳、Risk、Sources。
# 線層級變數：線 2 智慧車 physical_ai/lines/smart_car/dist/20261202_智慧車單位經濟_v0.2.xlsx（輸入頁 cn_sales26、cn_g）；
#             線 4 人形 physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx（下游取數頁 SHIP_<年>、HUM_PRICE_2026）。
import sys, os, json, subprocess, shutil, hashlib, tempfile
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_小米集團個股模型_{VER}.xlsx"
SCAR_REL = "physical_ai/lines/smart_car/dist/20261202_智慧車單位經濟_v0.2.xlsx"
HUM_REL = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2036)); COL = {y: "CDEFGHIJKLMNO"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … O＝FY2035
FC = [y for y in YRS if y >= 2027]                                                       # 分部 DCF 明確期 FY2027–FY2035

# ---------------- 出處 ----------------
H126 = "公司公告：截至 2026 年 6 月 30 日止六個月中期業績公告（港交所 2026-08-18）https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0818/2026081801014.pdf"
FY25 = "公司公告：截至 2025 年 12 月 31 日止年度業績公告（港交所 2026-03-24）https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0324/2026032400608.pdf"
FY24 = "公司公告：截至 2024 年 12 月 31 日止年度業績公告（港交所 2025-03-18，含 2023 年比較數）https://www.hkexnews.hk/listedco/listconews/sehk/2025/0318/2025031801046_c.pdf"
TNW = "The Next Web 2026-11-24（轉述公司 2026 年第三季業績：營收 1,072 億元、毛利率 20.2%、淨利 39 億元、創新業務經營虧損 34 億元、汽車營收 227 億元、交付 100,975 輛）https://thenextweb.com/news/xiaomi-q3-2026-earnings-profit-falls-memory-costs-ev-ai-loss"
PKD = "Pokde 2026-11（轉述公司第三季業績：手機 456 億元、IoT 272 億元、互聯網服務 95 億元、創新業務 239 億元、手機毛利率 9.2%、IoT 毛利率 21.7%）https://pokde.net/?p=267565"
DPR = "海豚研究 2026-11-24（解讀第三季財報與電話會）https://cn.investing.com/analysis/article-200502696"
CALL = "東方財富轉載時代財經 2026-11-25（第三季電話會）https://finance.eastmoney.com/a/202611253939644613.html"
HUX = "虎嗅 2026-11（第三季財報）https://www.huxiu.com/article/4908690.html"
CPCA = "鳳凰科技（乘聯分會 2026 年 11 月零售、批發均 51,254 輛）https://tech.ifeng.com/c/8ygvGw8MJS1"
SA = "stockanalysis.com 1810.HK 統計頁（資料商；報價日 2026-11-23）https://stockanalysis.com/quote/hkg/1810/statistics/"
SW = "Simply Wall St 1810.HK 頁（資料商；資料日 2026-12-04）https://simplywall.st/stocks/hk/tech/hkg-1810/xiaomi-shares"
SINA = "新浪財經 2026-11-24（轉述公司第三季業績：經營利潤 65.72 億元、期內利潤 38.76 億元、經調整淨利 48.84 億元、創新業務毛利率 19.2%）https://finance.sina.cn/stock/jdts/2026-11-24/detail-inizvuza0040533.d.html"
AR25 = "公司 2025 年年報（港交所 2026-04-28）附註 16 租賃、附註 29 其他非流動負債 https://www.hkexnews.hk/listedco/listconews/sehk/2026/0428/2026042800526.pdf"
SAAPL = "stockanalysis.com AAPL 統計頁（資料商；報價日 2026-12-04：前瞻 P/E 36.72、股數 14.53B、現金與有價證券 136.94B、債務 94.48B、淨現金 42.46B、有效稅率 16.99%）https://stockanalysis.com/stocks/aapl/statistics/"
SALNV = "stockanalysis.com 0992.HK 統計頁（資料商；報價日 2026-11-23：前瞻 P/E 5.18、有效稅率 94.73%）https://stockanalysis.com/quote/hkg/0992/statistics/"
YC4 = "Yahoo Finance 日線（physical_ai/data/closes4_20261109_20261120.csv）"
YCL = "Yahoo Finance 日線（physical_ai/data/closes2_20261109_20261120.csv）"
CNRF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與比亞迪、理想、小鵬等中國模型同一取值，跨模型一致；逾期：與股價基準日相差逾 2 個交易日）"
DAMO = "Damodaran Country Risk Premium（2026-01）：China 0.91%（與其他中國模型同值）"
MD = "媒體轉述公司財報（立場：轉述發行公司）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或演算法）"
SCN_LN = f"線 2 成品 {SCAR_REL}"
HUM_LN = f"線 4 成品 {HUM_REL}"

# ---------------- 讀線模型 ----------------
_SW = openpyxl.load_workbook(os.path.join(ROOT, SCAR_REL), data_only=True)["輸入"]
SCR = {_SW.cell(r, 1).value: r for r in range(1, _SW.max_row + 1) if _SW.cell(r, 1).value}
def scv(k, col="E"):
    r = SCR[k]; return _SW[f"{col}{r}"].value, f"輸入!{col}{r}"
_HW = openpyxl.load_workbook(os.path.join(ROOT, HUM_REL), data_only=True)["下游取數"]
HMR = {_HW.cell(r, 1).value: r for r in range(1, _HW.max_row + 1) if _HW.cell(r, 1).value}
def hmv(k, col="D"):
    r = HMR[k]; return _HW[f"{col}{r}"].value, f"下游取數!{col}{r}"
_SD = openpyxl.load_workbook(os.path.join(ROOT, SCAR_REL), data_only=True)["下游取數"]
def sdv(name, yr, col="D"):
    for r in range(1, _SD.max_row + 1):
        if _SD.cell(r, 1).value == name and _SD.cell(r, 2).value == yr: return _SD[f"{col}{r}"].value, f"下游取數!{col}{r}"
    raise KeyError(name)

# ---------------- 同業（全部 2026-11-20 收盤；分母為本專案已有模型 README 的情境 B FY2027 EPS） ----------------
# 同業 EV／前瞻 NOPAT（第一輪獨立核對後改版）：EV＝市值（2026-11-20 收盤）＋有息負債＋租賃＋少數股東 − 各同業模型淨現金橋的現金類 − 長期投資；
# NOPAT＝各同業模型情境 B FY2027 營業利益（不含已在淨現金計價的利息理財收益）×（1 − 模型稅率）。Apple 用資料商共識（Interested-party）。
_fxh = 6.6665 / 7.8426
def _op27(m):
    """同業現行成品 PL 頁情境 B 的 FY2027 營業利益：同業改版後重建本模型即同步。"""
    import glob
    f = sorted(glob.glob(os.path.join(ROOT, "physical_ai", m, "dist", "*個股模型_v*.xlsx")))[-1]
    ws = openpyxl.load_workbook(f, data_only=True)["PL"]
    b0 = next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value).startswith("情境 B"))
    col = next(c.column for r in range(b0, b0 + 4) for c in ws[r] if c.value == "FY2027")
    row = next(r for r in range(b0, ws.max_row + 1) if ws.cell(r, 1).value == "營業利益")
    return round(ws.cell(row, col).value, 3), os.path.relpath(f, ROOT)
MIDEA_OP, MIDEA_F = _op27("midea"); SUNNY_OP, SUNNY_F = _op27("sunny"); SONY_OP, SONY_F = _op27("sony"); BIDU_OP, BIDU_F = _op27("baidu")
PEERS = [("evn_sunny", "舜宇光學 2382.HK（手機光學零組件）", "=(58.5*1073.4648*fx+5887.87+163.672+697.015-6886.444-13326.538)/((%s-560)*(1-0.115))" % SUNNY_OP,
          (58.5 * 1073.4648 * _fxh + 5887.87 + 163.672 + 697.015 - 6886.444 - 13326.538) / ((SUNNY_OP - 560) * (1 - 0.115)),
          f"舜宇模型（{SUNNY_F}）：股數 1,073.46、借款 5,887.9、租賃 163.7、少數股東 697.0、現金 6,886.4、理財 13,326.5；FY2027 營業利益 {SUNNY_OP:,.1f} 扣利息理財 560、稅率 11.5%", "Derived"),
         ("evn_midea", "美的集團 000333.SZ（家電）", "=(94.82*7493.966/1000+78.114+12.885-0.85*(110.398+19.469+140.256+56.052-16.658-23.69)-7.345)/(%s*(1-0.175))" % MIDEA_OP,
          (94.82 * 7493.966 / 1000 + 78.114 + 12.885 - 0.85 * (110.398 + 19.469 + 140.256 + 56.052 - 16.658 - 23.69) - 7.345) / (MIDEA_OP * (1 - 0.175)),
          f"美的模型（{MIDEA_F}，十億元）：股數 7,494.0 百萬、有息負債與租賃 78.1、少數股東 12.9、現金類（扣受限）× 計入比例 0.85、長期投資 7.3；FY2027 核心營業利益 {MIDEA_OP}、稅率 17.5%", "Derived"),
         ("evn_sony", "Sony 6758.T（消費電子與娛樂）", "=(4312*5839.8/1000+1447.8+639+453.2-2009.3)/(%s*(1-0.27))" % SONY_OP,
          (4312 * 5839.8 / 1000 + 1447.8 + 639 + 453.2 - 2009.3) / (SONY_OP * (1 - 0.27)),
          f"Sony 模型（{SONY_F}，十億日圓）：股數 5,839.8 百萬、借款 1,447.8、租賃 639、少數股東 453.2、現金 2,009.3（該模型不把權益法投資 349 計入估值，EV 也不扣）；FY2027（2028 年 3 月期）營業利益 {SONY_OP:,.1f}、稅率 27%", "Derived"),
         ("evn_apple", "Apple AAPL（手機與服務）", "=(342.559998*14.53+94.48-136.94)/(345.87/36.72*14.53-42.46*0.04*(1-0.17))",
          (342.559998 * 14.53 + 94.48 - 136.94) / (345.87 / 36.72 * 14.53 - 42.46 * 0.04 * (1 - 0.17)),
          "收盤 342.56 美元（" + "closes4 檔" + "）× 股數 14.53B＋債務 94.48B − 現金與有價證券 136.94B；前瞻 NOPAT＝資料商前瞻 EPS（345.87 ÷ 前瞻 P/E 36.72）× 股數 − 淨現金 42.46B × 4% ×（1 − 17%）的稅後利息（Assumed 4%）；Apple FY2027 為 2027 年 9 月期", "Interested-party")]
EVN = {p[0]: p[3] for p in PEERS}
EVN_BIDU = (61.900002 * 2743 / 8 * 6.6665 + 105149 + 9454 + 21922 - 233701 - 43127 * 0.7) / (BIDU_OP * (1 - 0.2))
_v4 = sorted(EVN.values()); _v3 = sorted(v for k, v in EVN.items() if k != "evn_apple")
assert [k for k, v in sorted(EVN.items(), key=lambda kv: kv[1])] == ["evn_sunny", "evn_midea", "evn_sony", "evn_apple"]
Q1_4 = _v4[0] + 0.75 * (_v4[1] - _v4[0]); MED_4 = (_v4[1] + _v4[2]) / 2; Q3_4 = _v4[2] + 0.25 * (_v4[3] - _v4[2])
Q1_3 = _v3[0] + 0.5 * (_v3[1] - _v3[0]); MED_3 = _v3[1]; Q3_3 = _v3[1] + 0.5 * (_v3[2] - _v3[1])
PE_MED = MED_4

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點（上半年公司公告實績＋第三季媒體轉述＋第四季假設）")
inp("ph_q4", "FY2026 第四季手機營收", "RMB m", None, 46000, None, "Assumed", "Q2'26 42,100（" + H126 + "）、Q3'26 45,600（" + PKD + "）", "第四季整體誤差見 g_anc")
inp("iot_q4", "FY2026 第四季 IoT 與生活消費產品營收", "RMB m", None, 24000, None, "Assumed", "Q2'26 31,300、Q3'26 27,200；2025 第四季約 24,500（全年 123,200 − 前三季，Derived）", "")
inp("int_q4", "FY2026 第四季互聯網服務營收", "RMB m", None, 9600, None, "Assumed", "Q2'26 9,000、Q3'26 9,500", "")
inp("oth_q4", "FY2026 第四季其他相關業務營收", "RMB m", None, 1100, None, "Assumed", "Q3'26 約 1,000（營收 − 四分部，Derived）", "")
inp("g_anc", "FY2026 第四季營收相對錨點（各分部同比例）", "%", -0.05, 0.0, 0.05, "Assumed", "基準＝上列第四季假設", "±5%：第四季為唯一未實現的一季")
inp("dlv_q1", "Q1'26 汽車交付", "台", None, 80856, None, "Verified", H126 + "：Q1 2026 交付 80,856", "")
inp("dlv_q2", "Q2'26 汽車交付", "台", None, 104199, None, "Verified", H126 + "：Q2 2026 交付 104,199", "")
inp("dlv_q3", "Q3'26 汽車交付", "台", None, 100975, None, "Interested-party", TNW, "公司財報數字，經媒體轉述（原文公告本輪未取得）", MD)
inp("dlv_q4", "Q4'26 汽車交付", "台", 145000, 152000, 165000, "Assumed", "10 月公司稱逾 5 萬、11 月乘聯分會 51,254 輛（" + CPCA + "）、12 月假設約 5 萬", "全年目標已由 55 萬下調為 45 萬輛（" + DPR + "）；達標要 12 月約 6.3 萬輛，未採用；高案接近達標")
inp("asp_fy26", "FY2026 汽車平均售價（Q2–Q3 汽車營收 ÷ 交付）", "千元/台", None, "=(23900+22700)/(104199+100975)*1000", None, "Derived",
    "Q2 汽車營收 23,900（" + H126 + "，公司揭露 ASP 229,312 元）＋Q3 22,700（" + TNW + "）÷ Q2＋Q3 交付", "Q1 汽車營收未取得")
inp("new_r", "AI 與其他新業務營收 ÷ 汽車營收", "%", 0.03, 0.05, 0.08, "Assumed", "Q2'26（24,900 − 23,900）÷ 23,900＝4.2%；Q3'26（23,900 − 22,700）÷ 22,700＝5.3%（Derived）", "")
inp("gmph_fy26", "FY2026 手機毛利率（上半年實績＋Q3 9.2%）", "%", None, "=(8075.9+45600*0.092)/(86392+45600)", None, "Derived", "H1 手機毛利 8,075.9 ÷ 營收 86,392.0（" + H126 + "）；Q3 9.2%（" + PKD + "）", "FY2025 10.9%")
inp("gmiot_fy26", "FY2026 IoT 毛利率（上半年實績＋Q3 21.7%）", "%", None, "=(12487.9+27200*0.217)/(55959.2+27200)", None, "Derived", "H1 IoT 毛利 12,487.9 ÷ 營收 55,959.2；Q3 21.7%", "FY2025 23.1%")
inp("gmint_fy26", "FY2026 互聯網服務毛利率（上半年實績）", "%", None, "=14148.3/18512", None, "Derived", "H1 毛利 14,148.3 ÷ 營收 18,512.0（" + H126 + "）", "FY2025 76.5%")
inp("gmoth_fy26", "其他相關業務毛利率（上半年實績；預測期沿用）", "%", None, "=-78.9/2439.8", None, "Derived", "H1 毛利 −78.9 ÷ 營收 2,439.8", "FY2025 −31.1%")
inp("gmev_fy26", "FY2026 創新業務毛利率（上半年實績＋Q3 19.2%）", "%", None, "=(8785.9+23900*0.192)/(44760.3+23900)", None, "Derived", "H1 毛利 8,785.9 ÷ 營收 44,760.3；Q3 19.2%（" + SINA + "）（" + H126 + "）；Q2'26 19.2%", "FY2025 24.3%；Q3 分部毛利率未取得")
inp("evop_q1", "Q1'26 創新業務經營損益", "RMB m", -3500, -2500, -1500, "Assumed", "Q1 分部損益本輪未取得（中期公告只列 Q2）", "H1 毛利 − Q2 毛利＝Q1 毛利約 4,005（Derived）")
inp("evop_q2", "Q2'26 創新業務經營損益", "RMB m", None, -2600, None, "Verified", H126 + "：Q2 2026 經營虧損 26 億元（MD&A）", "")
inp("evop_q3", "Q3'26 創新業務經營損益", "RMB m", None, -3400, None, "Interested-party", TNW + "：經營虧損 34 億元，公司稱主要來自 AI 投入", "", MD)
inp("evop_q4", "Q4'26 創新業務經營損益", "RMB m", -3500, -2000, -500, "Assumed", "交付增加（10 月單月逾 5 萬）抵銷部分 AI 投入", "")
inp("aiopx_fy26", "FY2026 手機×AIoT 營業費用率（上半年推算＋第三季 13.8%）", "%", 0.138, "=(18185.7+16925.0+3112.1-(8785.9-(evop_q1+evop_q2))+0.138*(107200-23900))/(163303.0+107200-23900)", 0.149, "Derived",
    "第三季 13.8%（21 世紀經濟報導 2026-11-25 https://m.sfccn.com/2026/11-25/yNMDE0NDlfMjMxNjUyNg.html ，媒體轉述）× 第三季手機×AIoT 營收 83,300（營收 1,072 億 − 創新業務 239 億）＋上半年推算 14.9%：H1 研發＋銷售＋行政 38,222.8 − 創新業務營業費用（H1 毛利 − Q1、Q2 經營損益）÷ 手機×AIoT 營收 163,303.0（" + H126 + "）", "FY2025 13.7%（Derived）；低案＝第三季單季、高案＝上半年；第四季費用通常較高，單季不直接外推")
inp("oth_h1", "FY2026 上半年其他營業項目（投資公允價值變動、其他收入、權益法等）", "RMB m", None, "=16182.8-(43419.0-18185.7-16925.0-3112.1)", None, "Derived",
    "H1 經營利潤 16,182.8 − 核心營業利益（毛利 − 三項費用）（" + H126 + "）", "主要為投資公允價值變動；不進 FCFF")
inp("oth_h2", "FY2026 下半年其他營業項目", "RMB m", 0, 1000, 3000, "Assumed", "公允價值變動不可預測；其他收入（政府補助等）FY2025 2,736.9", "")
inp("fin_h2", "FY2026 下半年財務收入淨額", "RMB m", None, 1100, None, "Assumed", "H1 財務收入 2,566.2 − 財務成本 1,454.9＝1,111.3（" + H126 + "）", "")
inp("tx_fy26", "FY2026 有效稅率（上半年實績）", "%", None, "=3096.1/17294.0", None, "Derived", "H1 所得稅 3,096.1 ÷ 稅前 17,294.0", "FY2025 16.3%")
inp("cx_h2", "FY2026 下半年資本支出", "RMB m", 6000, 8000, 10000, "Assumed", "Q1'26 3,274.1、Q2'26 3,620.5（" + H126 + "）；FY2025 18,157.0", "Q3 資本支出未取得")
inp("cxev_r26", "FY2026 資本支出中創新業務占比", "%", 0.5, 0.65, 0.75, "Assumed", "FY2025 創新業務 12,023.8 ÷ 18,157.0＝66%（" + FY25 + "；Derived）", "2026 分部拆分未取得")
inp("da_fy26", "FY2026 折舊攤銷（上半年 × 2）", "RMB m", None, "=(3156.4+1829.5)*2", None, "Derived", "H1 折舊 3,156.4＋攤銷 1,829.5（" + H126 + "）", "FY2025 8,756.7")
inp("daev_r", "FY2026 折舊攤銷中創新業務占比", "%", 0.3, 0.45, 0.6, "Assumed", "未揭露（未找到）；工廠與汽車資產自 2024 年起累積", "")

sec("B. 命題模組 1：智能電動汽車（交付＝中國乘用車國內零售〔讀線 2〕× 小米市占 ×（1＋海外比例））")
v_cn, r_cn = scv("cn_sales26"); lo_cn, _ = scv("cn_sales26", "D"); hi_cn, _ = scv("cn_sales26", "F")
inp("cnsales_fy26", "中國乘用車國內零售 2026（線 2）", "萬台", None, v_cn, None, "Derived", f"{SCN_LN} {r_cn}（線標 Derived；不在下游取數頁）", f"線低／高 {lo_cn}／{hi_cn}；乘聯會 1–10 月零售年減 22.3%")
v_g, r_g = scv("cn_g"); lo_g, _ = scv("cn_g", "D"); hi_g, _ = scv("cn_g", "F")
inp("cn_g", "中國乘用車國內銷量年增率 2027 起（線 2）", "%/年", lo_g, v_g, hi_g, "Assumed", f"{SCN_LN} {r_g}（線標 Assumed；線只到 2032，FY2033 起沿用）", "低／高讀線 D／F 欄")
inp("shr_fy26", "FY2026 小米中國市占（交付 ÷ 國內零售）", "%", None, "=(dlv_q1+dlv_q2+dlv_q3+dlv_q4)/(cnsales_fy26*10000)", None, "Derived", "四季交付合計 ÷ 線 2 國內零售", "交付含少量出口（海外 2027 年起，德國 2027 年第三季，" + TNW + "）")
for s, v, lo, hi, note in (("A", 0.050, None, None, "樂觀：澎程與 YU7 放量，2027 年約 60 萬輛；調研傳出的 75–80 萬輛目標非公司說法，未採用"), ("B", 0.040, 0.028, 0.050, "基準：10、11 月實際月銷約 5.1 萬輛，年化已相當於 2026 年市場的 3.3%；新車型再加約 0.7 個百分點。舊值 3.3% 等於四年不再成長"),
                           ("C", 0.023, None, None, "保守：低於 2026 年全年份額約 2.4%（價格戰、需求轉弱）")):
    inp(f"sh30_{s}", f"情境 {s}：FY2030 中國市占（FY2026 起線性）", "%", lo, v, hi, "Assumed", note, "可證偽：月度交付 ÷ 乘聯會零售")
for s, v, lo, hi in (("A", 0.25, None, None), ("B", 0.12, 0.04, 0.25), ("C", 0.04, None, None)):
    inp(f"ovs_{s}", f"情境 {s}：FY2030 海外交付 ÷ 國內交付（FY2026＝0 起線性）", "%", lo, v, hi, "Assumed", "公司計畫 2027 年第三季進入德國（" + TNW + "）", "海外售價與毛利未另建模")
for s, v, lo, hi in (("A", 0.05, None, None), ("B", 0.03, 0.0, 0.05), ("C", 0.0, None, None)):
    inp(f"dlt_{s}", f"情境 {s}：FY2031–FY2035 交付年增（市場成長以外）", "%/年", lo, v, hi, "Assumed", "FY2031 起市占與海外比例不再線性上升", "")
for s, v, lo, hi in (("A", -0.01, None, None), ("B", -0.03, -0.05, -0.01), ("C", -0.05, None, None)):
    inp(f"aspg_{s}", f"情境 {s}：汽車平均售價年變動 FY2027–FY2030", "%/年", lo, v, hi, "Assumed", "Q2'26 ASP 229,312 元，年減 9.6%（" + H126 + "）", "昆侖 SUV 售價 20.99–29.99 萬元")
inp("asp_lt", "汽車平均售價年變動 FY2031–FY2035", "%/年", -0.03, -0.01, 0.0, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.24, None, None), ("B", 0.22, 0.18, 0.24), ("C", 0.18, None, None)):
    inp(f"evgm_{s}", f"情境 {s}：FY2030 創新業務毛利率（FY2026 起線性）", "%", lo, v, hi, "Assumed", "公司自己的實績：FY2025 24.3%、第三季 2025 25.5%、2026 年約 19.5%（Derived；" + CALL + "）；基準＝2025 與 2026 的中間值，樂觀＝回到 2025，保守＝再降約 1.5 個百分點", "公司稱下降來自車型結構、核心零件漲價與 AI 業務成本；2027 年汽車記憶體成本壓力不會緩解")
for s, v, lo, hi in (("A", 0.07, None, None), ("B", 0.05, 0.02, 0.09), ("C", 0.03, None, None)):
    inp(f"opg_{s}", f"情境 {s}：創新業務營業費用年增 FY2027–FY2030（含 AI 投入）", "%/年", lo, v, hi, "Assumed", "FY2025 約 24,863、FY2026 推算約 3 萬（年增約兩成）；第三季單季約 80 億、年增 18.6%（" + HUX + "）；2026 年 AI 投入計畫 160 億元不變（" + CALL + "）", "費用隨營收走：樂觀情境交付最多、費用成長也最快；舊版樂觀 0%、保守 5% 方向相反，已更正")
inp("opg_lt", "創新業務營業費用年增 FY2031–FY2035", "%/年", 0.0, 0.02, 0.04, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.09, None, None), ("B", 0.08, 0.06, 0.10), ("C", 0.06, None, None)):
    inp(f"cxev_{s}", f"情境 {s}：創新業務資本支出 ÷ 汽車與新業務營收 FY2027", "%", lo, v, hi, "Assumed", "FY2025 12,023.8 ÷ 106,069.5＝11.3%（Derived）", "FY2028 取與 FY2029 起比率的平均")
inp("cxev_lt", "創新業務資本支出 ÷ 營收 FY2029 起", "%", 0.04, 0.05, 0.07, "Assumed", "產能建成後以維持性為主", "")
inp("ev_prem", "創新業務分部折現率溢酬（加在集團 WACC 上）", "pt", 0.0, 0.027, 0.047, "Assumed", "集團 β 0.77 反映手機與鉅額淨現金，不代表汽車；汽車業 β 1.15（Damodaran 全球汽車業，扣除現金後無槓桿；小鵬、理想模型同一取值）對應約 8.4%–8.6%，換算溢酬約 2.7 個百分點", "高案＝再加 2 個百分點")

sec("C. 命題模組 2：人形機器人（尚無營收；營收＝全球人形出貨〔讀線 4〕× 小米份額 × 每台售價）")
for y in range(2026, 2036):
    v, ref = hmv(f"SHIP_{y}"); lo, _ = hmv(f"SHIP_{y}", "C"); hi, _ = hmv(f"SHIP_{y}", "E")
    inp(f"ship_fy{y % 100}", f"全球人形出貨 {y}（線 4 基準）", "台/年", None, v, None, "Assumed", f"{HUM_LN} {ref}（線標 Assumed）", f"線低／高 {lo:,.0f}／{hi:,.0f}")
v_hp, r_hp = hmv("HUM_PRICE_2026")
inp("hprice", "全尺寸人形每台出廠售價 2026（線 4）", "US$/台", None, v_hp, None, "Derived", f"{HUM_LN} {r_hp}（製造成本 ÷（1 − 毛利率））", "")
inp("hpm", "小米人形售價 ÷ 線 4 全尺寸售價", "x", 0.25, 0.4, 0.6, "Assumed", "線 4 出貨含小型機；小米未公布售價（未找到）", "")
inp("hdecl", "人形售價年降幅", "%/年", 0.04, 0.08, 0.12, "Assumed", "學習曲線；線 4 未提供逐年售價", "")
for s, v, lo, hi, note in (("A", 0.03, None, None, "樂觀：FY2028 起量產，份額 3%"), ("B", 0.01, 0.0, 0.03, "基準：FY2028 起小量，份額 1%"), ("C", 0.0, None, None, "保守：不量產（價值為 0，即下限）")):
    inp(f"hsh_{s}", f"情境 {s}：小米占全球人形出貨（FY2028 起）", "%", lo, v, hi, "Assumed", note, "公司只有原型機（CyberOne），未公布量產計畫（未找到）")
for s, v, lo, hi in (("A", 0.15, None, None), ("B", 0.08, 0.0, 0.15), ("C", 0.0, None, None)):
    inp(f"hm_{s}", f"情境 {s}：人形營業利益率", "%", lo, v, hi, "Assumed", "研發費用已在創新業務營業費用內，本率只計產品貢獻", "")
inp("hcx", "人形每增加 1 元營收所需資本支出", "x", 0.15, 0.3, 0.5, "Assumed", "未揭露（未找到）", "")
inp("h_prem", "人形分部折現率溢酬（加在集團 WACC 上）", "pt", 0.04, 0.06, 0.08, "Assumed", "尚未有營收的新事業", "")

sec("D. 手機×AIoT（手機、IoT 與生活消費產品、互聯網服務、其他相關業務）")
for s, v, lo, hi in (("A", 0.05, None, None), ("B", 0.0, -0.08, 0.05), ("C", -0.08, None, None)):
    inp(f"gph_{s}", f"情境 {s}：手機營收年增 FY2027", "%", lo, v, hi, "Assumed", "Q3'26 年減 0.8%、出貨年減 29.1%、ASP 年增 39.8%（" + TNW + "）", "公司稱 2027 年 DRAM 成本大概率續漲、2028 年上半年前供給不會大增；另有轉述為高價延續到 2027 年第二季")
for s, v, lo, hi in (("A", 0.05, None, None), ("B", 0.02, -0.02, 0.05), ("C", -0.02, None, None)):
    inp(f"gphm_{s}", f"情境 {s}：手機營收年增 FY2028–FY2030", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.03, None, None), ("B", 0.02, 0.0, 0.03), ("C", 0.0, None, None)):
    inp(f"gphl_{s}", f"情境 {s}：手機營收年增 FY2031–FY2035", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.08, None, None), ("B", 0.03, -0.05, 0.08), ("C", -0.05, None, None)):
    inp(f"giot_{s}", f"情境 {s}：IoT 營收年增 FY2027", "%", lo, v, hi, "Assumed", "H1'26 年減 21.2%（55,959 對 71,051，Derived）；中國以舊換新補貼退坡", "")
for s, v, lo, hi in (("A", 0.08, None, None), ("B", 0.05, 0.0, 0.08), ("C", 0.0, None, None)):
    inp(f"giotm_{s}", f"情境 {s}：IoT 營收年增 FY2028–FY2030", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.05, None, None), ("B", 0.03, 0.01, 0.05), ("C", 0.01, None, None)):
    inp(f"giotl_{s}", f"情境 {s}：IoT 營收年增 FY2031–FY2035", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.06, None, None), ("B", 0.04, 0.0, 0.06), ("C", 0.0, None, None)):
    inp(f"gint_{s}", f"情境 {s}：互聯網服務營收年增 FY2027", "%", lo, v, hi, "Assumed", "H1'26 年增 1.9%（18,512 對 18,174，Derived）；海外占 34.1%", "")
for s, v, lo, hi in (("A", 0.06, None, None), ("B", 0.04, 0.01, 0.06), ("C", 0.01, None, None)):
    inp(f"gintm_{s}", f"情境 {s}：互聯網服務營收年增 FY2028–FY2030", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.04, None, None), ("B", 0.03, 0.01, 0.04), ("C", 0.01, None, None)):
    inp(f"gintl_{s}", f"情境 {s}：互聯網服務營收年增 FY2031–FY2035", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.12, None, None), ("B", 0.10, 0.08, 0.12), ("C", 0.08, None, None)):
    inp(f"gmph_{s}", f"情境 {s}：手機毛利率 FY2028 起（FY2026 起線性兩年到位）", "%", lo, v, hi, "Assumed", "FY2024 12.6%、FY2025 10.9%、FY2026 約 9.3%（Derived）", "")
for s, v, lo, hi in (("A", 0.23, None, None), ("B", 0.21, 0.19, 0.23), ("C", 0.19, None, None)):
    inp(f"gmiot_{s}", f"情境 {s}：IoT 毛利率 FY2028 起", "%", lo, v, hi, "Assumed", "FY2024 20.3%、FY2025 23.1%、FY2026 約 22.1%（Derived）", "")
for s, v, lo, hi in (("A", 0.77, None, None), ("B", 0.75, 0.72, 0.77), ("C", 0.72, None, None)):
    inp(f"gmint_{s}", f"情境 {s}：互聯網服務毛利率 FY2028 起", "%", lo, v, hi, "Assumed", "FY2024 76.6%、FY2025 76.5%、H1'26 76.4%（Derived）", "")
inp("oth_r", "其他相關業務營收 ÷（手機＋IoT＋互聯網）", "%", None, "=4136.9/(186439.8+123200.2+37440.3)", None, "Derived", "FY2025（" + FY25 + "）", "")
for s, v, lo, hi in (("A", 0.135, None, None), ("B", 0.145, 0.135, 0.155), ("C", 0.155, None, None)):
    inp(f"aiox_{s}", f"情境 {s}：手機×AIoT 營業費用率 FY2029 起（FY2026 起線性）", "%", lo, v, hi, "Assumed", "FY2025 13.7%、FY2026 上半年推算見 aiopx_fy26（Derived）", "")
inp("cxai", "手機×AIoT 資本支出 ÷ 營收", "%", 0.015, 0.018, 0.025, "Assumed", "FY2025 6,133.2 ÷ 351,217.2＝1.7%、FY2024 1.9%（Derived）", "")

sec("E. 現金流、業外與股東回饋")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", -0.10, 0.0, 0.10, "Assumed", "小米應付帳款大（FY2025 1,106.99 億元），營運資金為負；基準 0", "")
inp("tax_w", "有效稅率（FY2027 起；稅前為正時）", "%", 0.14, 0.17, 0.20, "Assumed", "FY2024 16.2%、FY2025 16.3%、H1'26 17.9%（Derived）", "")
inp("yld", "淨現金收益率（財務收入淨額 ÷ 期初淨現金）", "%", 0.01, 0.015, 0.025, "Assumed", "H1'26 財務收入淨額 1,111.3 × 2 ÷ 淨現金約 1,280 億元 ≈ 1.7%（Derived）", "")
inp("eqo", "其他營業項目（FY2027 起；只進損益，不進 FCFF 與淨現金）", "RMB m/年", 0, 3000, 8000, "Assumed", "FY2025 公允價值變動 13,311.7、其他收入 2,736.9、其他利得 2,719.9、權益法 326.1", "投資另以資產負債表價值計入估值，避免重複")
inp("div_r", "配息率（FY2027 起，歸屬淨利為正時）", "%", 0.0, 0.0, 0.2, "Assumed", "FY2024、FY2025 未派息，2026 年不派中期股息（" + FY25 + "；" + H126 + "）", "以買回回饋股東（2026-01-01 至 08-13 買回 377,465,400 股，116.66 億港元）；買回未建模")
inp("dil_g", "股數年變動（買回與股權報酬淨額）", "%/年", -0.02, 0.0, 0.01, "Assumed", "2026 年買回約 4.3 億股（" + TNW + "）", "買回現金流未建模，股數基準持平")

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-06-30；人民幣）")
inp("px", "股價（2026-11-20 收盤，1810.HK）", "HK$", None, 27.639999, None, "Verified", YCL + "：1810.HK 2026-11-20 收盤 27.64", "當週全球 AI 與半導體股大跌（非資料錯誤）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("fx_hkd", "港元兌美元（2026-11-20）", "HKD/US$", None, 7.8426, None, "Verified", YCL + "：HKD=X 2026-11-20 收盤 7.8426", "")
inp("fx_cny", "人民幣兌美元（2026-11-20）", "RMB/US$", None, 6.6665, None, "Verified", YCL + "：CNY=X 2026-11-20 收盤 6.6665", "")
inp("fx", "人民幣兌港元（＝fx_cny ÷ fx_hkd）", "RMB/HK$", None, "=fx_cny/fx_hkd", None, "Derived", "兩個 Verified 匯率相除", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日股數（H1'26 稀釋加權）", "百萬股", 25748.943, 26451.879, None, "Verified", H126 + "：稀釋加權 26,451,879 千股；基本加權 25,748,943 千股",
    "可轉債（約 1.6 億股，占 0.6%）已列負債；稀釋股數是否也含這些股數未查到，若含則每股最多少算 0.6%。同業市值用各模型股數（舜宇、Apple 為基本股數）。兩者差 2.7%（超過 DCF 標準規格 3a 的 1% 門檻，並列口徑待決定）；基準用稀釋加權（2026-12-04 預設），低案用基本加權；資料商流通股 25,720（" + SA + "）")
inp("ltd_v", "長期定期存款（2026-06-30）", "RMB m", None, 65710.8, None, "Verified", H126 + "：非流動定期存款 65,710.8", "")
inp("ltd_k", "長期定期存款計入淨現金的比例", "x", 0.0, 1.0, None, "Assumed", "基準全數計入（定存到期可收回本金；DCF 標準規格 3a 計入原始到期日超過 90 天的定存）", "低案 0＝不計（第六批補充第 3 節第 1 點要求的敏感度案）")
inp("cash_v", "現金、短期定存、短期投資、長期定存（2026-06-30；不含受限現金）", "RMB m", None, "=37252.4+62465.6+21505.6+500.0+ltd_k*ltd_v", None, "Derived",
    H126 + "：現金 37,252.4、短期定存 62,465.6、短期投資（公允價值）21,505.6、短期投資（攤銷成本）500.0、長期定存 65,710.8；受限現金 4,138.1 不計", "公司口徑現金資源 2,193 億元（含長期投資）")
inp("debt_v", "借款（流動 9,706.4＋非流動 29,570.4，含可轉債 5,078.2；2026-06-30）", "RMB m", None, "=29570.4+9706.4", None, "Derived", H126 + "：借款合計 39,276.8",
    "可轉債初始轉換價 36.74 港元，高於現價（價外），列債務、不計股數（DCF 標準規格 3a）")
inp("lease_v", "租賃負債（流動 2,079.4＋非流動 3,634.9；2025-12-31）", "RMB m", None, "=2079.368+3634.869", None, "Derived", AR25 + "：附註 16 租賃負債 5,714,237 千元",
    "中期公告未單列租賃負債，沿用年報 2025-12-31 值；WACC 負債只計借款與此項")
inp("fund_v", "應付基金投資人款項（2025-12-31；在其他非流動負債內）", "RMB m", None, 12773.216, None, "Verified", AR25 + "：附註 29 Liabilities to investors 12,773,216 千元（湖北基金、北京基金第三方投資人出資）",
    "性質同可贖回少數股東權益：從淨現金扣除")
inp("ipay_v", "購買無形資產應付款（非流動，2025-12-31）", "RMB m", None, 1499.581, None, "Verified", AR25 + "：附註 29 1,499,581 千元", "屬延期支付的資產購置款，判斷為類債務")
inp("ipay_k", "購買無形資產應付款視為類債務的比例", "x", 0, 1, None, "Assumed", "基準全額扣除；低案不扣（視為營運負債）", "遞延收益 2,438.6 不扣（附註 29）")
inp("dlike_v", "其他類債務合計（基金投資人＋無形資產應付款）", "RMB m", None, "=fund_v+ipay_k*ipay_v", None, "Derived", "", "只從淨現金扣，不進 WACC")
inp("ltfv_v", "長期投資（以公允價值計量且其變動計入損益，2026-06-30）", "RMB m", None, 85343.0, None, "Verified", H126 + "：85,343.0（2025-12-31 80,881.3）", "分類 FVTPL；上市與非上市混合，逐檔市值未取得；2026-06-30 公允價值，不是 2026-11-20 市值")
inp("lti_k", "FVTPL 長期投資計入比例", "x", 0.8, 1.0, None, "Assumed", "DCF 標準規格 3a 預設以帳面（公允價值）全額計入；低案 80%（非上市持股可變現價值不確定）", "上市持股 6/30 至 11/20 市值變動未取得")
inp("ltac_v", "長期投資（攤銷成本，2026-06-30）", "RMB m", None, 16008.6, None, "Verified", H126 + "：16,008.6", "債券類，全額計入")
inp("eqm_v", "權益法投資（帳面值，2026-06-30）", "RMB m", None, 6614.9, None, "Verified", H126 + "：6,614.9", "以帳面值計入（逐檔市值未取得）")
inp("mi_v", "少數股東權益（帳面值，2026-06-30）", "RMB m", None, 119.5, None, "Verified", H126 + "：非控制性權益 119.5", "未見可贖回少數股東權益（夾層權益）；基金投資人負債另列 fund_v")
inp("hd", "控股折價（套用於分部價值與投資，不含淨現金）", "%", 0.0, 0.10, 0.20, "Assumed", "大型集團分部加總慣用 10–20%；同股不同權", "基準 10%")
for k, lab, f, v, note, tg in PEERS:
    inp(k, f"同業 EV／前瞻 NOPAT：{lab}", "x", None, f, None, tg, (YC4 if k == "evn_apple" else YCL) + "（2026-11-20 收盤）；" + note + ("；" + SAAPL if k == "evn_apple" else ""),
        "同業分母＝現在的前瞻年度 FY2027；小米用目標時點的前瞻年度 FY2028（mult_w28）；同業口徑皆為 IFRS／GAAP（非 Non-GAAP）", DV if tg == "Interested-party" else "")
inp("evn_bidu", "對照（剔除，不進中位數）：百度 BIDU EV／前瞻 NOPAT", "x", None,
    "=(61.900002*2743/8*6.6665+105149+9454+21922-233701-43127*0.7)/(%s*(1-0.2))" % BIDU_OP, None, "Derived",
    f"百度模型（{BIDU_F}）淨現金橋與情境 B FY2027 營業利益 {BIDU_OP:,.1f} 百萬元、稅率 20%", "剔除理由：百度市值幾乎全由淨現金支撐，倍數（見本列）遠低於其他同業，反映的是市場對其現金與本業的折價，與小米手機×AIoT 業務不可比")
inp("peer_k", "同業是否含 Apple（1＝含，四家；0＝不含，三家）", "x", 0, 1, None, "Assumed",
    "Apple 前瞻 NOPAT 來自資料商共識（Interested-party），倍數明顯高於其他三家；低案＝三家", "聯想 0992.HK：資料商前瞻 P/E 5.18 隱含淨利與公司量級不符、有效稅率 94.7%（" + SALNV + "），前瞻 NOPAT 視為未取得，不納入")
_q = lambda a, b, w: f"{a}+{w}*({b}-{a})"
inp("mult_A", "情境 A：手機×AIoT EV／前瞻 NOPAT（× 目標時點前瞻年度的分部 NOPAT）", "x", None,
    f"=IF(peer_k=1,{_q('evn_sony','evn_apple',0.25)},{_q('evn_midea','evn_sony',0.5)})", None, "Derived", "同業第三四分位（QUARTILE 內插法，依數值排序寫成公式）", "第六批補充第 2 節：其他分部用同業倍數；三情境取 Q3／中位數／Q1")
inp("mult_B", "情境 B：手機×AIoT EV／前瞻 NOPAT（× 目標時點前瞻年度的分部 NOPAT）", "x", round(Q1_4, 4), "=IF(peer_k=1,(evn_midea+evn_sony)/2,evn_midea)", round(Q3_4, 4), "Derived",
    "同業中位數", "敏感度低／高＝四家的第一／第三四分位")
inp("mult_C", "情境 C：手機×AIoT EV／前瞻 NOPAT（× 目標時點前瞻年度的分部 NOPAT）", "x", None,
    f"=IF(peer_k=1,{_q('evn_sunny','evn_midea',0.75)},{_q('evn_sunny','evn_midea',0.5)})", None, "Derived", "同業第一四分位", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺同期歷史倍數）", "第五批補充第 4 節統一口徑")
inp("stub_frac", "Stub 期（2026-06-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,6,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("rf", "無風險利率（人民幣 10 年期國債；現金流為人民幣）", "%", None, 0.0161, None, "Verified", CNRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Interested-party", DAMO, "", "研究者自編表（立場：中立學者，方法自訂）")
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", 0.4689, "=MEDIAN(0.67*0.66+0.33,0.67*0.65+0.33)", 1.0689, "Derived", SA + "：5 年 β 0.66；" + SW + "：β 0.65", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd_sp", "稅前債務成本 − rf", "pt", None, 0.01, None, "Assumed", "rf ＋ 1pt（與比亞迪模型同口徑）", "")
inp("g_cap", "永續成長率上限", "%", 0.01, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)＝1.61%", "人民幣 rf 使 g 受限；高案不改變結果")
inp("ronic_sp", "RONIC − 折現率", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝折現率（新投資價值中性）；高案 +5pt", "")
inp("tv_floor", "分部終值下限 0（1＝設下限、0＝不設）", "x", 0, 1, None, "Assumed", "基準：明確期虧損照計、終值以 0 為下限（虧損事業可停止投入）", "低案＝終值照公式（負值也計入）")
inp("ev_stop", "創新業務停損讀法（1＝分部價值為負時以 0 計）", "x", None, 0, 1, "Assumed", "基準 0：分部價值照 DCF（含明確期虧損）", "高案＝停損下限：情境 B、C 分部價值設 0（假設虧損時停止投入）")
inp("wacc_adj", "WACC 調整（只用於 Sens）", "pt", -0.01, 0.0, 0.02, "Assumed", "只影響創新業務與人形 DCF（手機×AIoT 用倍數）", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 參考資料（只作對照，不進模型）")
inp("cons_tp", "對照：賣方平均目標價（只作對照，不進模型）", "HK$", None, 34.0, None, "Interested-party", SA + "：29 位分析師平均 34.00", "頁面報價日 2026-11-23（股價日之後）", DV)
inp("cons_rev26", "對照：共識 FY2026 營收（只作對照，不進模型）", "RMB m", None, 433100, None, "Interested-party", SW, "口徑：資料商估計", DV)
inp("cons_rev27", "對照：共識 FY2027 營收（只作對照，不進模型）", "RMB m", None, 501700, None, "Interested-party", SW, "", DV)
inp("cons_ni27", "對照：共識 FY2027 盈餘（只作對照，不進模型）", "RMB m", None, 28500, None, "Interested-party", SW, "資料商未載明 IFRS 或經調整口徑", DV)
v_noa, r_noa = sdv("中國城市 NOA 滲透率", 2030)
inp("noa_fy30", "對照：中國城市 NOA 滲透率 2030（線 2；只作對照，不進模型）", "%", None, v_noa, None, "Assumed", f"{SCN_LN} {r_noa}", "小米全系標配高階輔助駕駛，滲透率不影響小米交付推算")

sec("H. 2026-12-25 修正新增（放在最尾，不移動既有輸入的儲存格）")
inp("mult_w28", "手機×AIoT EV／前瞻 NOPAT 倍數取用年度（1＝FY2028、0＝FY2027）", "x", 0.0, 1.0, None, "Derived", "個股模型原則第 26 條：目標價是 12 個月後的價格，前瞻倍數要乘那時的前瞻年度", "目標時點 2027 年底的前瞻十二個月＝FY2028；低案＝舊作法 FY2027")
inp("inv_build", "第三季 2026 備料增加的存貨（占用現金；6 月底資產負債表未反映）", "RMB m", 0.0, 25400.0, None, "Interested-party", HUX + "：第三季經營現金流淨流出 230 億元，主要因存貨增加 254 億元", "第三季帳上現金儲備 1,969 億元（含借款等，淨額未取得）；低案＝不扣", MD)
inp("inv_rec", "上列存貨在 FY2027 年底前變回現金的比例", "x", 0.0, 0.5, 1.0, "Assumed", "公司稱 2027 年 DRAM 成本大概率續漲、2028 年上半年前供給不會大增；另有轉述為高價延續到 2027 年第二季（" + CALL + "）；備料會用掉，但仍需維持較高庫存", "0＝庫存水位不降；1＝全數回收")
inp("ev_exit", "虧損停損：FY2031 起分部仍虧損就不再計入（1＝是；0＝虧到 FY2035）", "x", 0.0, 1.0, None, "Assumed", "終值已假設虧損事業會停止投入；讓它在明確期末段再虧五年，與該假設矛盾。FY2027–FY2030 的虧損仍全額計入", "低案＝舊作法")

inp("gd_beta", "對照用：整家公司現金流折現的 β（下限 1.0；不進目標價）", "x", 0.7689, 1.0, 1.3, "Assumed", "統計 β 0.769 使集團折現率只有約 5.9%；取下限 1.0，與美的同口徑", "低案＝集團統計 β（折現率約 5.9%）；高案 1.3。只用於 GDCF 頁的對照列")

KEYS_ALL = [r[0] for r in ROWS if r[0] != "sec"]


def build(path, ov=None, sens=None, rev=None, bid="（基準檔）"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬人民幣、股數百萬股、目標價港元／股"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    last_in = r
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    FAM = [("sh30", "FY2030 中國市占"), ("ovs", "FY2030 海外 ÷ 國內交付"), ("dlt", "交付年增 FY2031–35（市場以外）"), ("aspg", "汽車售價年變動 FY2027–30"),
           ("evgm", "FY2030 創新業務毛利率"), ("opg", "創新業務營業費用年增 FY2027–30"), ("cxev", "創新業務資本支出 ÷ 營收 FY2027"),
           ("hsh", "人形份額（FY2028 起）"), ("hm", "人形營業利益率"),
           ("gph", "手機營收年增 FY2027"), ("gphm", "手機營收年增 FY2028–30"), ("gphl", "手機營收年增 FY2031–35"),
           ("giot", "IoT 營收年增 FY2027"), ("giotm", "IoT 營收年增 FY2028–30"), ("giotl", "IoT 營收年增 FY2031–35"),
           ("gint", "互聯網服務營收年增 FY2027"), ("gintm", "互聯網服務營收年增 FY2028–30"), ("gintl", "互聯網服務營收年增 FY2031–35"),
           ("gmph", "手機毛利率 FY2028 起"), ("gmiot", "IoT 毛利率 FY2028 起"), ("gmint", "互聯網服務毛利率 FY2028 起"), ("aiox", "手機×AIoT 營業費用率 FY2029 起"),
           ("mult", "手機×AIoT EV／前瞻 NOPAT")]
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 70

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度，IFRS，百萬人民幣）。FY2023–FY2025 與 H1'26 為公司公告原始數字；Q3'26 為媒體轉述公司財報（Interested-party）；定義名稱 h_*"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "H1'26", "Q3'26", "標記", "來源"])
    NA = "未取得"
    SRC = "FY2023：" + FY24 + "；FY2024 與 FY2025：" + FY25 + "；H1'26：" + H126
    HR = [("h_rev", "營收", 270970.1, 365906.4, 457286.7, 208063.2, 107200), ("h_ph", "手機", 157461.3, 191759.3, 186439.8, 86392.0, 45600),
          ("h_iot", "IoT 與生活消費產品", 80107.7, 104103.9, 123200.2, 55959.2, 27200), ("h_int", "互聯網服務", 30107.5, 34115.4, 37440.3, 18512.0, 9500),
          ("h_oth", "其他相關業務", 3293.6, 3174.2, 4136.9, 2439.8, NA), ("h_ev", "智能電動汽車等創新業務", 0, 32753.6, 106069.5, 44760.3, 23900),
          ("h_gp", "毛利", 57476.2, 76560.2, 101805.8, 43419.0, NA), ("h_gpph", "手機毛利", 22980.6, 24253.8, 20266.2, 8075.9, NA),
          ("h_gpiot", "IoT 毛利", 13078.6, 21092.1, 28423.4, 12487.9, NA), ("h_gpint", "互聯網服務毛利", 22334.0, 26146.8, 28640.2, 14148.3, NA),
          ("h_gpoth", "其他相關業務毛利", -917.0, -982.8, -1287.4, -78.9, NA), ("h_gpev", "創新業務毛利", 0, 6050.3, 25763.4, 8785.9, NA),
          ("h_rd", "研發開支", 19097.7, 24050.5, 33132.2, 18185.7, 9200), ("h_sm", "銷售及推廣開支", 19226.5, 25389.6, 33214.3, 16925.0, NA),
          ("h_adm", "行政開支", 5126.8, 5601.2, 6653.0, 3112.1, NA), ("h_op", "經營利潤（IFRS，含投資公允價值變動等）", 20008.7, 24502.9, 47900.9, 16182.8, 6572),
          ("h_pbt", "除所得稅前利潤", 22011.0, 28126.7, 49646.9, 17294.0, NA), ("h_tax", "所得稅", 4536.9, 4548.3, 8080.5, 3096.1, NA),
          ("h_nit", "期間利潤（含少數股東）", 17474.2, 23578.4, 41566.4, 14198.0, 3876), ("h_ni", "本公司擁有人應佔利潤", 17475.2, 23658.1, 41643.4, 14185.5, NA),
          ("h_sh", "稀釋加權股數（百萬股）", 25325.0, 25500.7, 26695.3, 26451.9, NA), ("h_shb", "基本加權股數（百萬股）", 24884.9, 24825.2, 25656.6, 25748.9, NA),
          ("h_adj", "經調整淨利潤（Non-IFRS，只作對照）", 19272.8, 27234.5, 39166.3, 12291.2, 4880), ("h_cx", "資本開支", NA, 10480.2, 18157.0, 6894.6, NA),
          ("h_da", "折舊及攤銷", NA, 6318.3, 8756.7, 4985.9, NA), ("h_ocf", "經營活動現金流量淨額", 41300.5, 39295.5, 34142.4, 2050.2, NA),
          ("h_dlv", "汽車交付（台）", 0, 136854, 411082, 185055, 100975), ("h_evop", "創新業務經營損益", NA, NA, 900, NA, -3400)]
    for i, (k, lab, *vals) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate(vals):
            x = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): x.font = BLUE
        tag = "Interested-party" if isinstance(vals[4], (int, float)) else "Verified"
        H.cell(i, 7, tag)
        src = SRC + ("；Q3'26：" + TNW + "；經營利潤與期內利潤：" + SINA + "（媒體轉述，Interested-party）" if tag != "Verified" else "；Q3'26 未取得")
        if k == "h_dlv": src += "；H1'26＝Q1 80,856＋Q2 104,199"
        if k == "h_evop": src = "FY2025：公司稱分部經營利潤約 9 億元（" + FY25 + " MD&A，十億元四捨五入）；FY2023–24 與 H1 合計未取得（FY2024 經調整淨虧損約 62 億元）；Q3'26：" + TNW
        if k == "h_cx": src += "；H1'26＝Q1 3,274.1＋Q2 3,620.5（MD&A）；FY2023 未取得"
        if k == "h_da": src += "；折舊（物業廠房、使用權資產、投資物業）＋無形資產攤銷"
        H.cell(i, 8, src)
        for y, L in (("23", "B"), ("24", "C"), ("25", "D"), ("h1", "E"), ("q3", "F")): dn(f"{k}_{y}", f"Hist!${L}${i}")
    i = 3 + len(HR)
    H.cell(i, 1, "檢查：分部合計 − 營收（FY2023–H1'26；取整到百萬元，公告各項有 0.1 的捨入尾差）")
    for L in "BCDE": H.cell(i, "BCDE".index(L) + 2, f"=ROUND({L}4+{L}5+{L}6+{L}7+{L}8-{L}3,0)")
    H.cell(i + 1, 1, "檢查：分部毛利合計 − 毛利（FY2023–H1'26；取整到百萬元，公告各項有 0.1 的捨入尾差）")
    for L in "BCDE": H.cell(i + 1, "BCDE".index(L) + 2, f"=ROUND({L}10+{L}11+{L}12+{L}13+{L}14-{L}9,0)")
    H.cell(i + 2, 1, "核心營業利益（毛利 − 研發 − 銷售 − 行政；Derived）")
    for L in "BCDE": H.cell(i + 2, "BCDE".index(L) + 2, f"={L}9-{L}15-{L}16-{L}17")
    H.cell(i + 3, 1, "其他營業項目（經營利潤 − 核心營業利益；Derived）")
    for L in "BCDE": H.cell(i + 3, "BCDE".index(L) + 2, f"={L}18-{L}{i + 2}")
    dn("h_core_25", f"Hist!$D${i + 2}"); dn("h_othop_25", f"Hist!$D${i + 3}")
    H.column_dimensions["A"].width = 44; H.column_dimensions["H"].width = 90

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度分部營收（百萬人民幣；Q2'26 為公司中期公告 MD&A 十億元四捨五入值，Q3'26 為媒體轉述公司財報）"
    hdr(Q, 2, ["單季", "Q2'26", "Q3'26", "標記", "來源", "來源誘因"])
    qd = [("手機", 42100, 45600), ("IoT 與生活消費產品", 31300, 27200), ("互聯網服務", 9000, 9500), ("智能電動汽車等創新業務", 24900, 23900),
          ("其中：智能電動汽車", 23900, 22700), ("營收", 108921.6, 107200), ("汽車交付（台）", 104199, 100975), ("創新業務經營損益", -2600, -3400)]
    for i, row in enumerate(qd, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]): Q.cell(i, 2 + j, v).font = BLUE
        Q.cell(i, 4, "Interested-party"); Q.cell(i, 5, "Q2：" + H126 + "；Q3：" + TNW + "；" + PKD); Q.cell(i, 6, MD)
    Q.cell(11, 1, "其他相關業務（營收 − 四分部；Derived）")
    for j, L in enumerate("BC"): Q.cell(11, 2 + j, f"={L}8-{L}3-{L}4-{L}5-{L}6")
    Q.cell(12, 1, "汽車平均售價（千元；Derived）")
    for j, L in enumerate("BC"): Q.cell(12, 2 + j, f"={L}7/{L}9*1000")
    Q.cell(13, 1, "創新業務經營損益率（Derived）")
    for j, L in enumerate("BC"): Q.cell(13, 2 + j, f"={L}10/{L}6")
    Q.column_dimensions["A"].width = 44

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境（百萬人民幣）：手機×AIoT 四條子列＋創新業務三條子列（汽車＝國內零售〔讀線 2〕× 市占 ×（1＋海外）× 售價；人形＝全球出貨〔讀線 4〕× 份額 × 售價）→ 標準損益表（IFRS）→ 現金流。FY2023–FY2025 實績、FY2026 為上半年實績＋第三季媒體轉述＋第四季假設、FY2027 起模型"
    PR = {}; rr = 3
    KEYS = [("ph", "手機營收"), ("iot", "IoT 與生活消費產品營收"), ("int", "互聯網服務營收"), ("oth", "其他相關業務營收"), ("aiot", "手機×AIoT 營收"),
            ("ev", "智能電動汽車營收（命題模組 1）"), ("newo", "AI 與其他新業務營收"), ("hum", "人形機器人營收（命題模組 2）"), ("evai", "智能電動汽車等創新業務營收"),
            ("rev", "營收"), ("chk1", "檢查：手機×AIoT 子列合計 − 手機×AIoT（應為 0）"), ("chk3", "檢查：創新業務子列合計 − 創新業務（應為 0）"),
            ("chk2", "檢查：分部合計 − 合併營收（應為 0）"), ("gr", "營收年增率"), ("pash", "實體 AI（汽車＋人形）占營收"),
            ("mkt", "中國乘用車國內零售（萬台；讀線 2）"), ("shr", "小米中國市占"), ("ovr", "海外交付 ÷ 國內交付"), ("dlv", "汽車交付（台）"), ("asp", "汽車平均售價（千元）"),
            ("hship", "全球人形出貨（台；讀線 4）"), ("hshr", "小米人形份額"), ("hpx", "人形每台售價（US$）"), ("hunits", "小米人形出貨（台）"),
            ("gpph", "手機毛利"), ("gpiot", "IoT 毛利"), ("gpint", "互聯網服務毛利"), ("gpoth", "其他相關業務毛利"), ("gpai", "手機×AIoT 毛利"),
            ("gmev", "創新業務毛利率（汽車與新業務）"), ("gpev", "創新業務毛利（汽車與新業務）"), ("aiox", "手機×AIoT 營業費用率"), ("opxai", "手機×AIoT 營業費用"),
            ("opxev", "創新業務營業費用（含 AI 投入）"), ("aiop", "手機×AIoT 核心營業利益"), ("evop", "創新業務營業利益（汽車與新業務）"), ("hop", "人形營業利益（模組推算）"),
            ("cogs", "營業成本"), ("gp", "毛利"), ("gm", "毛利率"), ("opex", "營業費用合計（研發、銷售、行政）"), ("core", "核心營業利益（毛利 − 營業費用）"),
            ("othop", "其他營業項目（投資公允價值變動、其他收入、權益法）"), ("op", "營業利益（IFRS 經營利潤）"), ("opm", "營業利益率"),
            ("nonop", "業外收支（財務收入淨額）"), ("pbt", "稅前利益"), ("tax", "所得稅"), ("nit", "淨利（含少數股東）"), ("nci", "少數股東損益"),
            ("ni", "歸屬母公司淨利"), ("nim", "淨利率"), ("nig", "淨利年增率"), ("sh", "稀釋加權股數（百萬股）"), ("eps", "EPS（人民幣）"), ("epsh", "EPS（港元；現價日匯率）"),
            ("nopat", "NOPAT（核心營業利益為正時 ×(1 − 稅率)）"), ("aion", "手機×AIoT NOPAT"), ("cxai", "手機×AIoT 資本支出"), ("cxev", "創新業務資本支出"), ("cxh", "人形資本支出"),
            ("cx", "資本支出"), ("daai", "手機×AIoT 折舊攤銷"), ("daev", "創新業務折舊攤銷"), ("da", "折舊攤銷"), ("dwc", "營運資金增加"),
            ("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）"), ("div", "股利"), ("fcfad", "自由現金流扣股利（收支關卡用）"),
            ("nc", "期末淨現金（現金與定存 − 借款 − 類債務；未計買回）"), ("evf", "創新業務分部 FCFF"), ("hf", "人形分部 FCFF")]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, (k, _) in enumerate(KEYS)}
        for k, l in KEYS: P.cell(R[k], 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k, c=c: f"{c}{R[k]}"; prev = lambda k, p=p: f"{p}{R[k]}"
            def w(k, f, c=c): P[f"{c}{R[k]}"] = f
            if y <= 2025:
                hk = {2023: "23", 2024: "24", 2025: "25"}[y]
                for k, h in (("ph", "ph"), ("iot", "iot"), ("int", "int"), ("oth", "oth"), ("evai", "ev"), ("rev", "rev"), ("gpph", "gpph"), ("gpiot", "gpiot"),
                             ("gpint", "gpint"), ("gpoth", "gpoth"), ("gpev", "gpev"), ("gp", "gp"), ("op", "op"), ("pbt", "pbt"), ("tax", "tax"), ("nit", "nit"),
                             ("ni", "ni"), ("sh", "sh"), ("dlv", "dlv")):
                    w(k, f"=h_{h}_{hk}")
                if y >= 2024:
                    w("cx", f"=h_cx_{hk}"); w("da", f"=h_da_{hk}")
                w("aiot", f"={cell('ph')}+{cell('iot')}+{cell('int')}+{cell('oth')}")
                w("chk1", f"=ROUND({cell('ph')}+{cell('iot')}+{cell('int')}+{cell('oth')}-{cell('aiot')},6)")
                w("chk2", f"=ROUND({cell('aiot')}+{cell('evai')}-{cell('rev')},6)")
                w("gpai", f"={cell('gpph')}+{cell('gpiot')}+{cell('gpint')}+{cell('gpoth')}")
                w("opex", f"=h_rd_{hk}+h_sm_{hk}+h_adm_{hk}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("core", f"={cell('gp')}-{cell('opex')}"); w("othop", f"={cell('op')}-{cell('core')}"); w("nonop", f"={cell('pbt')}-{cell('op')}")
                w("nci", f"={cell('nit')}-{cell('ni')}")
                if y >= 2024: w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"={cell('nit')}/{prev('nit')}-1")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('nit')}/{cell('rev')}")
                w("eps", f"={cell('ni')}/{cell('sh')}"); w("epsh", f"={cell('eps')}/fx")
                if y == 2025:
                    w("evop", "=h_evop_25"); w("opxev", f"={cell('gpev')}-{cell('evop')}"); w("opxai", f"={cell('opex')}-{cell('opxev')}")
                    w("aiop", f"={cell('gpai')}-{cell('opxai')}"); w("aiox", f"={cell('opxai')}/{cell('aiot')}")
                    w("gmev", f"={cell('gpev')}/{cell('evai')}"); w("asp", f"=(h_ev_25*(1-new_r/(1+new_r)))/{cell('dlv')}*1000")
                continue
            n = y - 2026
            if y == 2026:
                w("ph", "=h_ph_h1+h_ph_q3+ph_q4*(1+g_anc)"); w("iot", "=h_iot_h1+h_iot_q3+iot_q4*(1+g_anc)"); w("int", "=h_int_h1+h_int_q3+int_q4*(1+g_anc)")
                w("oth", "=h_oth_h1+(h_rev_q3-h_ph_q3-h_iot_q3-h_int_q3-h_ev_q3)+oth_q4*(1+g_anc)")
                w("mkt", "=cnsales_fy26"); w("dlv", "=dlv_q1+dlv_q2+dlv_q3+dlv_q4"); w("ovr", "=0"); w("shr", f"={cell('dlv')}/({cell('mkt')}*10000)")
                w("evai", "=h_ev_h1+h_ev_q3+dlv_q4*asp_fy26/1000*(1+new_r)*(1+g_anc)")
                w("hum", "=0"); w("newo", f"=({cell('evai')}-{cell('hum')})*new_r/(1+new_r)"); w("ev", f"={cell('evai')}-{cell('newo')}-{cell('hum')}")
                w("asp", f"={cell('ev')}/{cell('dlv')}*1000")
                w("gpph", f"={cell('ph')}*gmph_fy26"); w("gpiot", f"={cell('iot')}*gmiot_fy26"); w("gpint", f"={cell('int')}*gmint_fy26"); w("gpoth", f"={cell('oth')}*gmoth_fy26")
                w("gmev", "=gmev_fy26"); w("evop", "=evop_q1+evop_q2+evop_q3+evop_q4"); w("opxev", f"={cell('gpev')}-{cell('evop')}")
                w("aiox", "=aiopx_fy26")
                w("othop", "=oth_h1+oth_h2"); w("nonop", "=2566.2-1454.9+fin_h2"); w("tax", f"={cell('pbt')}*tx_fy26"); w("nci", "=12.4")
                w("sh", "=sh_v")
                w("cx", "=h_cx_h1+cx_h2"); w("cxev", f"={cell('cx')}*cxev_r26"); w("cxh", "=0"); w("cxai", f"={cell('cx')}-{cell('cxev')}-{cell('cxh')}")
                w("da", "=da_fy26"); w("daev", f"={cell('da')}*daev_r"); w("daai", f"={cell('da')}-{cell('daev')}")
                w("nopat", f"=IF({cell('core')}>0,{cell('core')}*(1-tx_fy26),{cell('core')})")
                w("aion", f"=IF({cell('aiop')}>0,{cell('aiop')}*(1-tx_fy26),{cell('aiop')})")
                w("div", "=0")
                w("nc", f"=cash_v-debt_v-lease_v-dlike_v+{cell('fcff')}*stub_frac+fin_h2*(1-tx_fy26)-{cell('div')}-inv_build")
                w("evf", f"=IF({cell('evop')}>0,{cell('evop')}*(1-tx_fy26),{cell('evop')})+{cell('daev')}-{cell('cxev')}-fc_wc*({cell('ev')}+{cell('newo')}-{prev('evai')})")
                w("hf", "=0"); w("hship", "=ship_fy26"); w("hshr", "=0"); w("hpx", "=hprice*hpm"); w("hunits", "=0"); w("hop", "=0")
            else:
                gp_ = f"gph_{s}" if y == 2027 else (f"gphm_{s}" if y <= 2030 else f"gphl_{s}")
                gi_ = f"giot_{s}" if y == 2027 else (f"giotm_{s}" if y <= 2030 else f"giotl_{s}")
                gn_ = f"gint_{s}" if y == 2027 else (f"gintm_{s}" if y <= 2030 else f"gintl_{s}")
                w("ph", f"={prev('ph')}*(1+{gp_})"); w("iot", f"={prev('iot')}*(1+{gi_})"); w("int", f"={prev('int')}*(1+{gn_})")
                w("oth", f"=oth_r*({cell('ph')}+{cell('iot')}+{cell('int')})")
                w("mkt", f"={prev('mkt')}*(1+cn_g)")
                if y <= 2030:
                    w("shr", f"=$F{R['shr']}+(sh30_{s}-$F{R['shr']})*{n}/4"); w("ovr", f"=ovs_{s}*{n}/4")
                    w("dlv", f"={cell('mkt')}*10000*{cell('shr')}*(1+{cell('ovr')})"); w("asp", f"={prev('asp')}*(1+aspg_{s})")
                    w("gmev", f"=$F{R['gmev']}+(evgm_{s}-$F{R['gmev']})*{n}/4"); w("opxev", f"={prev('opxev')}*(1+opg_{s})")
                else:
                    w("shr", f"={prev('shr')}"); w("ovr", f"={prev('ovr')}")
                    w("dlv", f"={prev('dlv')}*(1+cn_g)*(1+dlt_{s})"); w("asp", f"={prev('asp')}*(1+asp_lt)")
                    w("gmev", f"={prev('gmev')}"); w("opxev", f"={prev('opxev')}*(1+opg_lt)")
                w("ev", f"={cell('dlv')}*{cell('asp')}/1000"); w("newo", f"={cell('ev')}*new_r")
                w("hship", f"=ship_fy{y % 100}"); w("hshr", f"=IF({y}>=2028,hsh_{s},0)"); w("hpx", f"=hprice*hpm*(1-hdecl)^{n}")
                w("hunits", f"={cell('hship')}*{cell('hshr')}"); w("hum", f"={cell('hunits')}*{cell('hpx')}*fx_cny/1000000")
                w("evai", f"={cell('ev')}+{cell('newo')}+{cell('hum')}")
                w("gpph", f"={cell('ph')}*($F{R['gpph']}/$F{R['ph']}+(gmph_{s}-$F{R['gpph']}/$F{R['ph']})*MIN(1,{n}/2))")
                w("gpiot", f"={cell('iot')}*($F{R['gpiot']}/$F{R['iot']}+(gmiot_{s}-$F{R['gpiot']}/$F{R['iot']})*MIN(1,{n}/2))")
                w("gpint", f"={cell('int')}*($F{R['gpint']}/$F{R['int']}+(gmint_{s}-$F{R['gpint']}/$F{R['int']})*MIN(1,{n}/2))")
                w("gpoth", f"={cell('oth')}*gmoth_fy26")
                w("aiox", f"=$F{R['aiox']}+(aiox_{s}-$F{R['aiox']})*MIN(1,{n}/3)")
                w("hop", f"={cell('hum')}*hm_{s}")
                w("othop", "=eqo"); w("nonop", f"=yld*{prev('nc')}"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("nci", "=0")
                w("sh", f"=sh_v*(1+dil_g)^{n}")
                cxr = f"cxev_{s}" if y == 2027 else (f"(cxev_{s}+cxev_lt)/2" if y == 2028 else "cxev_lt")
                w("cxai", f"={cell('aiot')}*cxai"); w("cxev", f"=({cell('ev')}+{cell('newo')})*{cxr}"); w("cxh", f"=hcx*MAX(0,{cell('hum')}-{prev('hum')})")
                w("cx", f"={cell('cxai')}+{cell('cxev')}+{cell('cxh')}")
                w("daai", f"={prev('daai')}+({prev('cxai')}-{prev('daai')})/4"); w("daev", f"={prev('daev')}+({prev('cxev')}-{prev('daev')})/4")
                w("da", f"={cell('daai')}+{cell('daev')}")
                w("nopat", f"=IF({cell('core')}>0,{cell('core')}*(1-tax_w),{cell('core')})")
                w("aion", f"=IF({cell('aiop')}>0,{cell('aiop')}*(1-tax_w),{cell('aiop')})")
                w("div", f"=div_r*MAX(0,{cell('ni')})")
                w("nc", f"={prev('nc')}+{cell('fcff')}+{cell('nonop')}*(1-tax_w)-{cell('div')}" + ("+inv_build*inv_rec" if y == 2027 else ""))
                w("evf", f"=IF({cell('evop')}>0,{cell('evop')}*(1-tax_w),{cell('evop')})+{cell('daev')}-{cell('cxev')}-fc_wc*({cell('ev')}+{cell('newo')}-{prev('ev')}-{prev('newo')})")
                w("hf", f"=IF({cell('hop')}>0,{cell('hop')}*(1-tax_w),{cell('hop')})-{cell('cxh')}-fc_wc*({cell('hum')}-{prev('hum')})")
            # 共通（FY2026 起）
            w("aiot", f"={cell('ph')}+{cell('iot')}+{cell('int')}+{cell('oth')}")
            w("rev", f"={cell('aiot')}+{cell('evai')}")
            w("chk1", f"=ROUND({cell('ph')}+{cell('iot')}+{cell('int')}+{cell('oth')}-{cell('aiot')},6)")
            w("chk3", f"=ROUND({cell('ev')}+{cell('newo')}+{cell('hum')}-{cell('evai')},6)")
            w("chk2", f"=ROUND({cell('aiot')}+{cell('evai')}-{cell('rev')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("pash", f"=({cell('ev')}+{cell('hum')})/{cell('rev')}")
            w("gpai", f"={cell('gpph')}+{cell('gpiot')}+{cell('gpint')}+{cell('gpoth')}")
            w("gpev", f"=({cell('ev')}+{cell('newo')})*{cell('gmev')}")
            w("opxai", f"={cell('aiot')}*{cell('aiox')}"); w("aiop", f"={cell('gpai')}-{cell('opxai')}")
            if y != 2026: w("evop", f"={cell('gpev')}-{cell('opxev')}")
            w("gp", f"={cell('gpai')}+{cell('gpev')}+{cell('hop')}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opex", f"={cell('opxai')}+{cell('opxev')}"); w("core", f"={cell('gp')}-{cell('opex')}")
            w("op", f"={cell('core')}+{cell('othop')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('nonop')}"); w("nit", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('nit')}-{cell('nci')}")
            w("nim", f"={cell('nit')}/{cell('rev')}")
            w("nig", f"=IF({prev('nit')}<0,IF({cell('nit')}<0,\"虧損\",\"轉盈\"),{cell('nit')}/{prev('nit')}-1)")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("epsh", f"={cell('eps')}/fx")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('nopat')}+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
        P.cell(R["dlv"], 2, "FY2026＝四季交付；FY2027–30＝國內零售 × 市占 ×（1＋海外比例）；FY2031 起 ×(1＋市場)(1＋dlt)")
        P.cell(R["mkt"], 2, "線 2 cn_sales26 × (1＋cn_g)^n")
        P.cell(R["evai"], 2, "FY2026＝H1 公告＋Q3 媒體轉述＋Q4 交付 × ASP ×（1＋新業務比例）")
        P.cell(R["hum"], 2, "全球出貨（線 4）× 份額 × 售價 × 匯率；FY2028 起")
        P.cell(R["opex"], 2, "歷史＝研發＋銷售＋行政；預測＝兩分部營業費用")
        P.cell(R["othop"], 2, "歷史＝經營利潤 − 核心營業利益；FY2027 起 eqo（不進 FCFF）")
        P.cell(R["nopat"], 2, "以核心營業利益計（不含投資公允價值變動）；虧損年不計稅盾")
        P.cell(R["nc"], 2, "FY2026＝6 月底 ＋ 下半年 FCFF（stub）− 第三季備料存貨（FY2027 收回一部分）；其後＋FCFF＋稅後財務收入 − 股利")
        P.cell(R["gpph"], 2, "FY2026 毛利率 → 情境值（兩年線性）")
        for k in ("gr", "gm", "opm", "nim", "nig", "pash", "shr", "ovr", "gmev", "aiox", "hshr"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%" if k not in ("pash", "shr", "hshr") else "0.00%"
        PR[s] = R; rr = b + len(KEYS) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 36

    # ---------------- DCF（創新業務＋人形） ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 創新業務（汽車與 AI 等新業務）與人形兩個分部 FCFF，以集團 WACC＋分部溢酬折現，評價日 2026-12-31，明確期 FY2027–FY2035，期中慣例；終值＝MAX(0, NOPAT(FY2036) ×(1 − g ÷ RONIC) ÷ (r − g))（虧損事業可停止投入，終值下限 0）"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（RMB m）"; D["B4"] = "=px*sh_v*fx"
    D["A5"] = "負債 D（有息借款＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=(rf+kd_sp)*(1-tax_w)"
    D["A7"] = "集團 WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "創新業務折現率（集團 WACC＋分部溢酬）"; D["B8"] = "=wacc+ev_prem"; dn("ra_ev", "DCF!$B$8")
    D["A9"] = "人形折現率（集團 WACC＋分部溢酬）"; D["B9"] = "=wacc+h_prem"; dn("ra_h", "DCF!$B$9")
    D["A10"] = "永續成長率 g＝MIN(g_cap, rf)"; D["B10"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$10")
    D["A11"] = "RONIC（創新業務）"; D["B11"] = "=ra_ev+ronic_sp"; dn("ronic_ev", "DCF!$B$11")
    D["A12"] = "RONIC（人形）"; D["B12"] = "=ra_h+ronic_sp"; dn("ronic_h", "DCF!$B$12")
    D["A13"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B13"] = "=ROUND(((px*sh_v*fx)*(rf+beta*(erp+crp))+(debt_v+lease_v)*(rf+kd_sp)*(1-tax_w))/((px*sh_v*fx)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for r_ in range(3, 13): D[f"B{r_}"].number_format = "#,##0" if r_ in (4, 5) else "0.00%"
    DR = {}; rr = 15; NC = len(FC); DCOL = "BCDEFGHIJ"
    for s in SC:
        R = PR[s]; DR[s] = {}
        for seg, segn, opk, fk, ra, ron, cxk, dak, revk in (("ev", "創新業務（汽車與新業務）", "evop", "evf", "ra_ev", "ronic_ev", "cxev", "daev", None),
                                                          ("h", "人形機器人", "hop", "hf", "ra_h", "ronic_h", "cxh", None, "hum")):
            D.cell(rr, 1, f"情境 {s}（{SCN[s]}）：{segn}").font = BOLD
            hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in FC]); b = rr + 2
            rows = [f"{segn}營業利益", "稅後營業利益（虧損年不計稅盾）", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", f"{segn} FCFF", "檢查：各列加總 − FCFF（應為 0）",
                    "折現年數（期中）", "折現因子", "FCFF 現值"]
            for i, l in enumerate(rows): D.cell(b + i, 1, l)
            for j, y in enumerate(FC):
                c = DCOL[j]; pc = COL[y]; ppc = COL[y - 1]
                D[f"{c}{b}"] = f"=PL!{pc}{R[opk]}"; D[f"{c}{b+1}"] = f"=IF({c}{b}>0,{c}{b}*(1-tax_w),{c}{b})"
                D[f"{c}{b+2}"] = f"=PL!{pc}{R[dak]}" if dak else "=0"
                D[f"{c}{b+3}"] = f"=-PL!{pc}{R[cxk]}"
                if seg == "ev": D[f"{c}{b+4}"] = f"=-fc_wc*(PL!{pc}{R['ev']}+PL!{pc}{R['newo']}-PL!{ppc}{R['ev']}-PL!{ppc}{R['newo']})"
                else: D[f"{c}{b+4}"] = f"=-fc_wc*(PL!{pc}{R['hum']}-PL!{ppc}{R['hum']})"
                D[f"{c}{b+5}"] = f"=PL!{pc}{R[fk]}"; D[f"{c}{b+6}"] = f"=ROUND({c}{b+1}+{c}{b+2}+{c}{b+3}+{c}{b+4}-{c}{b+5},6)"
                D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+{ra})^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}" + (f"*IF(AND(ev_exit=1,{c}{b}<0),0,1)" if seg == "ev" and y > 2030 else "")
            t = b + 11; L = DCOL[NC - 1]
            items = [("明確期現值合計", f"=SUM(B{b+9}:{L}{b+9})"),
                     ("NOPAT FY2036＝稅後營業利益 FY2035 ×(1＋g)", f"={L}{b+1}*(1+g_tv)"),
                     ("終值（FY2035 年底；下限 0）", f"=IF(tv_floor=1,MAX(0,B{t+1}*(1-g_tv/{ron})/({ra}-g_tv)),B{t+1}*(1-g_tv/{ron})/({ra}-g_tv))"),
                     ("終值現值", f"=B{t+2}/(1+{ra})^{NC}"),
                     (f"{segn}分部價值（評價日，RMB m）", f"=B{t}+B{t+3}"),
                     (f"{segn}分部價值推到目標時點（×(1＋r)^t − FY2027 FCFF，RMB m）", f"=B{t+4}*(1+{ra})^t_tgt-B{b+5}"),
                     ("每股（港元；目標時點）", f"=B{t+5}/sh_v/fx"),
                     ("終值占分部價值", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                     ("終值替代法：FCFF(FY2035)×(1＋g)÷(r − g)（下限 0）的分部價值（目標時點，RMB m）", f"=(B{t}+MAX(0,{L}{b+5}*(1+g_tv)/({ra}-g_tv))/(1+{ra})^{NC})*(1+{ra})^t_tgt-B{b+5}"),
                     ("終值自洽檢查（DCF 標準規格第 4 節：FY2035 營業利益須為正）",
                      f'=IF({L}{b}<=0,IF(SUM(B{b}:{L}{b})=0,"不適用：本情境無營收（價值 0）","終值假設不自洽：FY2035 營業利益為負；基準處理＝FY2027–FY2030 虧損照計、之後停止投入以 0 計，分部價值仍計入加權；停損讀法（設 0）與終值不設下限見 Sens（ev_stop、tv_floor）"),"自洽")')]
            for i, (l, f) in enumerate(items):
                D.cell(t + i, 1, l); D.cell(t + i, 2, f)
            DR[s][seg] = dict(v0=t + 4, v12=t + 5, ps=t + 6, tvs=t + 7, alt=t + 8, pvx=t, tv=t + 2, flag=t + 9)
            dn(f"dcf{seg}_{s}", f"DCF!$B${t+5}"); dn(f"dcfalt{seg}_{s}", f"DCF!$B${t+8}")
            rr = t + len(items) + 2
    D.column_dimensions["A"].width = 72

    # ---------------- GDCF（整家公司 DCF；只作對照） ----------------
    GD = wb.create_sheet("GDCF")
    GD["A1"] = "GDCF — 整家公司現金流折現（只作對照，不進目標價）：FCFF 取 PL 頁合併數（含創新業務虧損與人形），折現到目標時點（FY2027 年底），明確期 FY2028–FY2035（期中慣例），終值＝MAX(0, NOPAT(FY2036) ×(1 − g ÷ RONIC) ÷ (r − g))、RONIC＝折現率＋ronic_sp；加目標時點淨現金與長期投資、扣少數股東，不扣控股折價"
    GD["A3"] = "β（對照用，下限 1.0）"; GD["B3"] = "=gd_beta"
    GD["A4"] = "股權成本"; GD["B4"] = "=rf+gd_beta*(erp+crp)"
    GD["A5"] = "整家公司折現率"; GD["B5"] = "=(DCF!B4*B4+DCF!B5*DCF!B6)/(DCF!B4+DCF!B5)+wacc_adj"
    GD["A6"] = "永續成長率 g"; GD["B6"] = "=g_tv"
    GD["B3"].number_format = "0.00"
    for r_ in (4, 5, 6): GD[f"B{r_}"].number_format = "0.00%"
    GR = {}; rr = 8; GY = [y for y in FC if y >= 2028]; GL = "BCDEFGHI"
    for s in SC:
        R = PR[s]; GD.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(GD, rr + 1, ["項目"] + [f"FY{y}" for y in GY]); b = rr + 2
        for i, l in enumerate(["FCFF（整家公司，RMB m）", "折現因子（自 FY2027 年底起，期中）", "現值"]): GD.cell(b + i, 1, l)
        for j, y in enumerate(GY):
            c = GL[j]
            GD[f"{c}{b}"] = f"=PL!{COL[y]}{R['fcff']}"; GD[f"{c}{b+1}"] = f"=1/(1+$B$5)^{j + 0.5}"; GD[f"{c}{b+2}"] = f"={c}{b}*{c}{b+1}"
            GD[f"{c}{b}"].number_format = "#,##0"; GD[f"{c}{b+1}"].number_format = "0.000"; GD[f"{c}{b+2}"].number_format = "#,##0"
        t = b + 3
        for i, (l, f) in enumerate([("明確期現值合計", f"=SUM(B{b+2}:I{b+2})"),
                 ("終值現值（下限 0）", f"=MAX(0,PL!O{R['nopat']}*(1+$B$6)*(1-$B$6/($B$5+ronic_sp))/($B$5-$B$6))/(1+$B$5)^{len(GY)}"),
                 ("企業價值（目標時點，RMB m）", f"=B{t}+B{t+1}"),
                 ("＋淨現金與長期投資 − 少數股東（目標時點）", f"=PL!G{R['nc']}+ltfv_v*lti_k+ltac_v+eqm_v-mi_v"),
                 ("每股（港元；目標時點）", f"=MAX(0,B{t+2}+B{t+3})/sh_v/fx")]):
            GD.cell(t + i, 1, l); GD.cell(t + i, 2, f); GD.cell(t + i, 2).number_format = "0.00" if i == 4 else "#,##0"
        GR[s] = t + 4; rr = t + 7
    GD.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 分部加總（大型集團；第五批補充第 2 節、第六批補充第 2 節）：手機×AIoT EV／前瞻 NOPAT × FY2028 分部 NOPAT＋創新業務 DCF＋人形 DCF＋長期投資 − 控股折價＋目標時點淨現金 − 少數股東權益（帳面值）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}"); V.cell(vr, 6, note); vr += 1; return vr - 1
    def cf(s, k, y): return f"PL!{COL[y]}{PR[s][k]}"
    r_ai = vrow("手機×AIoT EV（EV／前瞻 NOPAT × FY2028 分部 NOPAT，RMB m）", [f"=mult_{s}*rel_k*({cf(s,'aion',2027)}+mult_w28*({cf(s,'aion',2028)}-{cf(s,'aion',2027)}))" for s in SC], "情境 A／B／C 用同業倍數高／中／低；同業報價皆為 最新換價日收盤（Derived）")
    r_ev = vrow("實體 AI：創新業務（汽車與 AI 等新業務）分部 DCF（目標時點，RMB m）", [f"=IF(ev_stop=1,MAX(0,dcfev_{s}),dcfev_{s})" for s in SC], "DCF 頁；市場讀線 2；Assumed 市占、售價、毛利率")
    r_h = vrow("實體 AI：人形機器人分部 DCF（目標時點，RMB m）", [f"=dcfh_{s}" for s in SC], "DCF 頁；出貨讀線 4；情境 C 份額 0（價值 0＝下限）")
    r_inv = vrow("長期投資（FVTPL × 計入比例＋攤銷成本＋權益法帳面，RMB m）", ["=ltfv_v*lti_k+ltac_v+eqm_v"] * 3, "2026-06-30 資產負債表；Verified × Assumed")
    r_gross = vrow("分部與投資合計（RMB m）", [f"={L}{r_ai}+{L}{r_ev}+{L}{r_h}+{L}{r_inv}" for L in "BCD"])
    r_hd = vrow("− 控股折價（RMB m）", [f"=-hd*({L}{r_ai}+MAX(0,{L}{r_ev})+{L}{r_h}+{L}{r_inv})" for L in "BCD"], "Assumed；創新業務為負值時不折價")
    r_nct = vrow("＋目標時點淨現金（FY2027 年底，RMB m）", [f"={cf(s,'nc',2027)}" for s in SC], "PL 頁；含 FY2026 下半年與 FY2027 的 FCFF、稅後財務收入與股利，扣第三季備料存貨未收回部分")
    r_nci = vrow("− 少數股東權益（帳面值，RMB m）", ["=-mi_v"] * 3, "Verified")
    r_eq = vrow("股權價值（RMB m）", [f"={L}{r_gross}+{L}{r_hd}+{L}{r_nct}+{L}{r_nci}" for L in "BCD"])
    r_shs = vrow("評價日股數（百萬股）", ["=sh_v"] * 3)
    r_tps = vrow("各情境目標價（分部加總每股，港元）", [f"={L}{r_eq}/{L}{r_shs}/fx" for L in "BCD"], "現價日匯率換算")
    r_apps = vrow("其中：實體 AI 分部（創新業務＋人形）每股（港元）", [f"=({L}{r_ev}*(1-IF({L}{r_ev}>0,hd,0))+{L}{r_h}*(1-hd))/{L}{r_shs}/fx" for L in "BCD"], "扣控股折價後")
    r_cmps = vrow("其中：其他（手機×AIoT、投資、淨現金、少數股東）每股（港元）", [f"={L}{r_tps}-{L}{r_apps}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（港元／股；分部加總）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("實體 AI 分部 DCF 每股（情境加權）", f"=E{r_apps}")
    r_cmpt = one("倍數與資產負債項目每股（情境加權；手機×AIoT 倍數、長期投資、淨現金、少數股東）", f"=E{r_cmps}")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（RMB m；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_gchk = vr; V.cell(vr, 1, "檢查：收支關卡 − PL 頁 FY2026–FY2030 五格相加（應為 0）")
    for j, s in enumerate(SC):
        R = PR[s]['fcfad']; V.cell(vr, 2 + j, f"=ROUND({'BCD'[j]}{r_gate}-(PL!F{R}+PL!G{R}+PL!H{R}+PL!I{R}+PL!J{R}),6)")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}", "權益法投資收到的現金股利未計入（金額未找到）")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"無（已是最高級）",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"0.00"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"0.00")', "升一級：上檔超過該級上緣；降一級：低於該級下緣（港元）")
    vr += 1
    r_sh = vr; V.cell(vr, 1, "分部表（情境 B；占總價值＝÷ 股權價值）").font = BOLD; vr += 1
    hdr(V, vr, ["分部或項目", "價值（RMB m）", "每股（港元）", "占總價值", "方法", "來源標記"]); vr += 1
    seg_rows = [("手機×AIoT（手機、IoT、互聯網服務、其他）", f"=C{r_ai}", "同業 EV／前瞻 NOPAT 中位數 × FY2028 分部 NOPAT（同業 最新換價日收盤）", "Derived"),
                ("實體 AI：創新業務（汽車與 AI 等新業務）", f"=C{r_ev}", "分部 DCF（市場讀線 2；市占、售價、毛利率、營業費用 Assumed）", "Assumed"),
                ("實體 AI：人形機器人", f"=C{r_h}", "分部 DCF（出貨讀線 4；份額與利益率 Assumed）", "Assumed"),
                ("長期投資", f"=C{r_inv}", "FVTPL 公允價值 × 計入比例＋攤銷成本＋權益法帳面", "Verified／Assumed"),
                ("控股折價", f"=C{r_hd}", "分部與投資 × 折價率", "Assumed"),
                ("淨現金（目標時點）", f"=C{r_nct}", "2026-06-30 資產負債表＋FY2026 下半年與 FY2027 現金流 − 第三季備料存貨未收回部分", "Verified／Derived"),
                ("少數股東權益", f"=C{r_nci}", "帳面值", "Verified"),
                ("股權價值合計", f"=C{r_eq}", "", "")]
    r_seg0 = vr
    for lab, f, m, tg in seg_rows:
        V.cell(vr, 1, "分部表：" + lab); V.cell(vr, 2, f); V.cell(vr, 3, f"=B{vr}/C{r_shs}/fx"); V.cell(vr, 4, f"=B{vr}/C{r_eq}"); V.cell(vr, 5, m); V.cell(vr, 6, tg)
        V[f"D{vr}"].number_format = "0.0%"; vr += 1
    r_seg1 = vr - 1
    vr += 1
    r_apsw = one("實體 AI 分部價值從情境 C 到情境 A 的每股變動（港元）", f"=B{r_apps}-D{r_apps}", "其他分部不動時的差額（只換實體 AI 分部情境）")
    r_hsw = one("其中人形：情境 C 到情境 A 的每股變動（港元）", f"=(B{r_h}-D{r_h})*(1-hd)/C{r_shs}/fx")
    r_aprev = one("實體 AI（汽車＋人形）占營收 FY2026", f"=PL!F{PR['B']['pash']}")
    r_aprev30 = one("實體 AI（汽車＋人形）占營收 FY2030（情境 B）", f"=PL!J{PR['B']['pash']}")
    r_apval = one("實體 AI 分部占股權價值（情境 B）", f"=(C{r_ev}+C{r_h})/C{r_eq}")
    r_coreval = one("手機×AIoT 占股權價值（情境 B）", f"=C{r_ai}/C{r_eq}")
    r_ncval = one("淨現金占股權價值（情境 B）", f"=C{r_nct}/C{r_eq}")
    r_evop30 = vr; V.cell(vr, 1, "創新業務營業利益 FY2030（RMB m；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=PL!J{PR[s]['evop']}")
    vr += 1
    r_dlv30 = vr; V.cell(vr, 1, "汽車交付 FY2030（台；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=PL!J{PR[s]['dlv']}")
    vr += 1
    r_hum30 = vr; V.cell(vr, 1, "人形營收 FY2030（RMB m；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=PL!J{PR[s]['hum']}")
    vr += 2
    r_a1 = one("上檔歸因：實體 AI 分部（創新業務＋人形）貢獻", f"=B{r_dcft}/px")
    r_a3 = vr + 1
    r_a2 = one("上檔歸因：手機×AIoT 與其他（未調整倍數）貢獻", f"=B{r_cmpt}/px-1-B{r_a3}")
    r_a3 = one("上檔歸因：相對倍數調整貢獻", f"=(rel_k-1)/rel_k*(1-hd)*(w_A*B{r_ai}+w_B*C{r_ai}+w_C*D{r_ai})/C{r_shs}/fx/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_x = vr; V.cell(vr, 1, "對照：整家公司現金流折現每股（β 下限 1.0；不進目標價；港元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=GDCF!B{GR[s]}")
    V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}"); V.cell(vr, 6, "GDCF 頁；與分部加總共用同一組營運假設，差別在手機×AIoT 用折現而不用同業倍數、不扣控股折價")
    for L in "BCDE": V[f"{L}{vr}"].number_format = "0.00"
    vr += 1
    r_xt = one("對照：整家公司現金流折現每股（情境加權，港元）", f"=E{r_x}")
    r_xu = one("對照：整家公司現金流折現相對現價", f"=B{r_xt}/px-1"); V[f"B{r_xu}"].number_format = "0.0%"
    r_xh = one("對照：分部加總與整家公司現金流折現各半（港元）", f"=0.5*B{r_tp}+0.5*B{r_xt}")
    r_cash = one("現價隱含：每股淨現金（2026-06-30 淨現金 ÷ 股數 ÷ 匯率，港元）", f"=(cash_v-debt_v-lease_v-dlike_v)/C{r_shs}/fx", "現價與每股淨現金的差＝市場給各營運分部與投資的價值")
    r_mkt = one("現價隱含：營運分部與投資的價值（市值 − 淨現金 ＋ 少數股東，RMB m）", f"=px*C{r_shs}*fx-(cash_v-debt_v-lease_v-dlike_v)+mi_v")
    r_impm = one("現價隱含：手機×AIoT EV／NOPAT（假設創新業務、人形、長期投資照情境 B，未扣控股折價）", f"=(B{r_mkt}-C{r_ev}-C{r_h}-C{r_inv})/{cf('B','aion',2027)}", "分母：情境 B FY2027 手機×AIoT NOPAT")
    one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("集團 WACC／ke／創新業務折現率／人形折現率／g", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(ra_ev,"0.00%")&"／"&TEXT(ra_h,"0.00%")&"／"&TEXT(g_tv,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS（港元）", f"=B{r_tp}/{cf('B','epsh',2027)}", "分母：模型情境 B FY2027")
    r_pe0 = one("現行前瞻 P/E：現價 ÷ 情境 B FY2027 EPS（港元）", f"=px/{cf('B','epsh',2027)}", "分母：模型情境 B FY2027（不是共識）")
    for r_ in (r_up, r_a1, r_a2, r_a3, r_aprev, r_aprev30, r_apval, r_coreval, r_ncval): V[f"B{r_}"].number_format = "0.0%"
    for r_ in (r_tps, r_apps, r_cmps):
        for L in "BCDE": V[f"{L}{r_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 80; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, ai=r_ai, ev=r_ev, h=r_h, inv=r_inv, gross=r_gross, hd=r_hd, nct=r_nct, nci=r_nci, eq=r_eq, shs=r_shs, apps=r_apps, cmps=r_cmps,
              pd2=r_pd2, gj=r_gj, vg=r_vg, sh=r_sh, seg0=r_seg0, seg1=r_seg1, apsw=r_apsw, hsw=r_hsw, aprev=r_aprev, aprev30=r_aprev30, apval=r_apval, coreval=r_coreval,
              ncval=r_ncval, evop30=r_evop30, dlv30=r_dlv30, hum30=r_hum30, cash=r_cash, mkt=r_mkt, impm=r_impm, wk=r_wk, pe=r_pe, pe0=r_pe0, gchk=r_gchk, x=r_x, xt=r_xt, xu=r_xu, xh=r_xh)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與資料商共識、賣方目標價、季度實績對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "共識或實績", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 共識（RMB m）", f"=PL!F{B_['rev']}", "=cons_rev26", "資料商估計（Simply Wall St，2026-12-04）"),
          ("FY2027 營收 vs 共識（RMB m）", f"=PL!G{B_['rev']}", "=cons_rev27", "同上"),
          ("FY2027 歸屬淨利 vs 共識盈餘（RMB m）", f"=PL!G{B_['ni']}", "=cons_ni27", "共識口徑未載明（IFRS 或經調整），只看方向"),
          ("FY2026 前三季淨利：模型隱含 vs 上半年公告＋Q3 媒體轉述（RMB m）", f"=PL!F{B_['nit']}*0.75", "=h_nit_h1+h_nit_q3", "模型為全年 × 3/4 的粗略對照，只看量級"),
          ("FY2026 汽車交付：模型 vs 前三季實績（台）", f"=PL!F{B_['dlv']}", "=h_dlv_h1+h_dlv_q3", "差＝第四季假設"),
          ("加權目標價 vs 賣方平均目標價（HK$）", "=tp", "=cons_tp", "賣方 29 位平均（2026-11-23 頁面；Interested-party）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_xiaomi.py 格點＋線性內插後驗證；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, "=mult_B" if item["key"] == "mult_B" else item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_xiaomi.py 以 LibreOffice 重算每一案例）；結果為常數快照。估值評等欄只看上檔空間"
    SE["A2"] = "說明：rel_k 基準即 1.00；WACC 9% 案例把集團 WACC 調到 9%（只影響創新業務與人形 DCF）。參考資料列（G 節）只作對照，不進模型"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "In 頁輸入指紋（敏感度重算時）"; SE["D4"] = sens["fpsum"] if sens else 0
    SE["A5"] = "In 頁輸入指紋（本檔即時）"; SE["D5"] = f"=SUM(In!E4:E{last_in - 1})"
    SE["A6"] = "基準目標價（敏感度重算時）"; SE["D6"] = sens["base"]["tp"] if sens else 0
    SE["A7"] = "模型狀態"; SE["D7"] = f'=IF(AND(ABS(D5-D4)<=1E-6*MAX(1,ABS(D4)),ABS(tp-D6)<1E-6),"CURRENT","STALE")'
    hdr(SE, 9, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "實體 AI 分部每股", "收支關卡（情境 B）", "估值評等", "讀法"])
    sr = 10
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]).number_format = "0.00"; SE.cell(sr, 5, f"=D{sr}/tp-1").number_format = "+0.0%;-0.0%"
            SE.cell(sr, 6, cs["dcf"]).number_format = "0.00"; SE.cell(sr, 7, cs["gate"]).number_format = "#,##0"
            SE.cell(sr, 8, f'=IF(D{sr}/px-1>0.5,"強力買進",IF(D{sr}/px-1>0.25,"買進",IF(D{sr}/px-1>=-0.25,"中立",IF(D{sr}/px-1>=-0.5,"放空","強力放空"))))')
            SE.cell(sr, 9, cs.get("note", "")); sr += 1
    SE.cell(sr + 1, 1, "註：相對基準欄以本檔 Val 頁加權目標價（即時）為分母；模型狀態 STALE 表示 In 頁改過、須重跑 build_xiaomi.py")
    for col, wd in zip("ABCDEFGHI", [50, 40, 24, 12, 10, 14, 14, 10, 50]): SE.column_dimensions[col].width = wd

    # ---------------- 對帳 ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = f"對帳 — 本模型使用的線變數（線 2 {SCAR_REL}；線 4 {HUM_REL}；建置時讀值，不手打）與不一致處；實體 AI 占比摘要在最下方"
    hdr(RE, 2, ["變數", "線 ID 或儲存格", "線基準值", "線低／高", "本模型用法", "一致性", "標記", "影響本模型哪些儲存格"])
    rec = [("中國乘用車國內零售 2026（線 2）", f"cn_sales26（{r_cn}）", v_cn, f"{lo_cn}／{hi_cn}", "汽車交付的市場分母；FY2026 市占＝交付 ÷ 此值", "一致；不在下游取數頁（輸入頁），下游取數頁「中國城市 NOA 新車數 ÷ 滲透率」可還原同值", "Derived", "In cnsales_fy26 → PL 中國乘用車國內零售"),
           ("中國乘用車國內銷量年增率 2027 起（線 2）", f"cn_g（{r_g}）", v_g, f"{lo_g}／{hi_g}", "市場逐年成長；FY2033 起沿用", "一致（低／高讀線 D／F 欄）", "Assumed", "In cn_g → PL 市場、交付"),
           ("中國城市 NOA 滲透率 2030（線 2）", f"下游取數（{r_noa}）", v_noa, "—", "未用：小米全系標配高階輔助駕駛，交付推算不需滲透率", "口徑不同（只作對照）", "Assumed", "In noa_fy30（對照）")]
    for y in range(2026, 2036):
        v, ref = hmv(f"SHIP_{y}"); lo, _ = hmv(f"SHIP_{y}", "C"); hi, _ = hmv(f"SHIP_{y}", "E")
        rec.append((f"全球人形出貨 {y}（線 4）", f"SHIP_{y}（{ref}）", v, f"{lo:,.0f}／{hi:,.0f}", "× 小米份額（情境）→ 小米人形出貨（FY2028 起）", "一致（基準直接讀線）", "Assumed", f"In ship_fy{y % 100} → PL 全球人形出貨"))
    rec.append(("全尺寸人形每台出廠售價 2026（線 4）", f"HUM_PRICE_2026（{r_hp}）", v_hp, "—", "× 售價乘數 hpm（Assumed 0.4）×（1 − 年降幅）^n", "不一致：線為全尺寸 Optimus 類售價；小米以乘數 0.4 調整（線出貨含小型機），理由見 In 頁", "Derived", "In hprice、hpm → PL 人形每台售價"))
    rec.append(("線 4 全球平均每台 BOM、零組件用量", "下游取數 1–2 節", "—", "—", "未用（小米不賣零組件）", "不適用", "—", "—"))
    for i_, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i_, 1 + j, v)
    i_ = 3 + len(rec) + 1
    RE.cell(i_, 1, "實體 AI 占比摘要（第五批補充第 2 節第 3 點）").font = BOLD; i_ += 1
    summ = [("實體 AI（汽車＋人形）占營收 FY2026", f"=Val!B{r_aprev}"), ("實體 AI（汽車＋人形）占營收 FY2030（情境 B）", f"=Val!B{r_aprev30}"),
            ("實體 AI 分部（創新業務＋人形）占股權價值（情境 B）", f"=Val!B{r_apval}"), ("手機×AIoT 占股權價值（情境 B）", f"=Val!B{r_coreval}"),
            ("淨現金占股權價值（情境 B）", f"=Val!B{r_ncval}"), ("實體 AI 分部從情境 C 到 A 的每股變動（港元）", f"=Val!B{r_apsw}"),
            ("其中人形從情境 C 到 A 的每股變動（港元）", f"=Val!B{r_hsw}")]
    for lab, f in summ:
        RE.cell(i_, 1, lab); RE.cell(i_, 3, f); i_ += 1
    RE.cell(i_, 1, "評等主要由手機×AIoT 的倍數與淨現金決定；創新業務（汽車與 AI 投入）在情境 B 要到 FY2030 才接近損益兩平，人形在三個情境都是小數字，評等不反映人形前景。")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["B"].width = 36; RE.column_dimensions["E"].width = 50; RE.column_dimensions["F"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("記憶體漲價壓縮手機毛利（公司稱 2027 年 DRAM 大概率續漲、2028 年上半年前供給不會大增；另有轉述為延續到 2027 年第二季）", "是（gmph 三情境）", "手機×AIoT 價值主驅動", "季度手機毛利率"),
             ("中國車市量縮與價格戰（1–10 月零售年減 22.3%）", "是（cn_g、aspg、evgm）", "創新業務價值主驅動", "乘聯會月報、小米月度交付"),
             ("AI 投入擴大使創新業務虧損加深", "是（opg）", "Q3'26 分部虧損 34 億元", "季度分部經營損益"),
             ("汽車安全事故與召回", "否", "事件型、不可量化", "召回公告、交付"),
             ("投資組合公允價值波動（FY2025 利得 133 億元）", "部分（lti_k；eqo）", "只進損益，估值用資產負債表值 × 比例", "季報公允價值變動"),
             ("同股不同權與控股折價", "是（hd）", "Assumed 10%（0–20%）", "買回政策"),
             ("人形量產時程不明", "是（hsh、hm）", "情境 C 價值 0", "公司產品發表、量產公告")]
    for i_, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i_, 1 + j, v)
    i_ = 3 + len(risks) + 1
    RK.cell(i_, 1, "未找到／未取得清單（「未找到」＝查過沒有公開資料；「未取得」＝有資料但本輪未取得原文）").font = BOLD; i_ += 1
    hdr(RK, i_, ["項目", "狀態", "替代做法", "下次怎麼補"]); i_ += 1
    miss = [("2026 年第三季業績公告原文（資產負債表、股數、分部毛利）", "未取得（港交所原文本輪未能取得）", "資產負債表與股數用 2026-06-30 中期公告；第三季損益用媒體轉述（Interested-party）", "港交所 2026-11-24 公告"),
            ("租賃負債、應付基金投資人款項餘額", "未取得（業績公告未單列；年報附註未取得）", "以其他非流動負債 20,392.8 全額代理（低案 50%）", "2025 年報附註"),
            ("Q1'26 創新業務經營損益、第三季資本支出", "未取得", "Assumed 區間", "2026 年第一季、第三季業績公告"),
            ("純手機同業 2026-11-20 報價（Apple、Samsung、傳音、聯想）與家電同業（海爾）", "報價日未取得（收盤檔沒有）", "不納入中位數；改用收盤檔有報價、且本專案有模型的四家", "把同業加入收盤檔"),
            ("長期投資逐檔市值（上市持股 2026-11-20）", "未取得", "FVTPL 用 6/30 公允價值 × 計入比例 0.8（0.6–1.0）", "年報投資附註"),
            ("權益法投資收到的現金股利", "未找到", "收支關卡未計入", "現金流量表附註"),
            ("人形量產計畫、售價", "未找到（公司只有原型機）", "線 4 出貨 × Assumed 份額", "公司發表會")]
    for row in miss:
        for j, v in enumerate(row): RK.cell(i_, 1 + j, v)
        i_ += 1
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i_, s_ in enumerate([H126, FY25, FY24, AR25, DPR, CALL, HUX, CPCA, TNW, PKD, SINA, SA, SW, SAAPL, SALNV, YCL, YC4, CNRF, DAMO, SCN_LN + "（輸入頁、下游取數頁）", HUM_LN + "（下游取數頁）",
                             "同業 EV 與 NOPAT：physical_ai/midea、sunny、sony（v0.2）、baidu 各自成品 xlsx（情境 B FY2027）"], 1):
        SO.cell(i_, 1, s_)

    # ---------------- README（工作表） ----------------
    RD["A1"] = f"小米集團 Xiaomi（1810.HK）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-25（第三季業績 2026-11-24，原文未取得；資產負債表 2026-06-30）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 港元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：小米的價值主要由手機×AIoT（手機、IoT、互聯網服務）的獲利與鉅額淨現金決定；智能電動汽車已占營收近四分之一，但 2026 年分部因車型結構、零件漲價與 AI 投入轉為虧損；10、11 月月銷已回到五萬輛以上，基準情境要到 FY2030 才回到 2025 年那樣的小幅獲利；人形機器人尚無營收，價值只是小區間（下限 0）"
    RD["A4"] = (f'="在手機×AIoT EV／前瞻 NOPAT "&TEXT(mult_B,"0.0")&" 倍（情境 B，同業中位數，乘 FY2028）、創新業務 FY2030 市占 "&TEXT(sh30_B,"0.0%")&"、毛利率 "&TEXT(evgm_B,"0%")&" 的假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 港元（實體 AI 分部 "&TEXT(Val!B{r_dcft},"0.00")&"、其餘 "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 FCFF 扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級，港元）"&Val!B{r_bnd}&"。上檔歸因：實體 AI 分部 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、手機×AIoT 與其他 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = (f'="實體 AI 占比：汽車＋人形占營收 FY2026 "&TEXT(Val!B{r_aprev},"0.0%")&"、FY2030 "&TEXT(Val!B{r_aprev30},"0.0%")&"；實體 AI 分部占股權價值（情境 B）"&TEXT(Val!B{r_apval},"0.0%")&"；手機×AIoT 占 "&TEXT(Val!B{r_coreval},"0.0%")&"、淨現金占 "&TEXT(Val!B{r_ncval},"0.0%")&"；實體 AI 分部從情境 C 到 A 使每股變動 "&TEXT(Val!B{r_apsw},"0.00")&" 港元（其中人形 "&TEXT(Val!B{r_hsw},"0.00")&"）"')
    RD["A7"] = "失效條件（可觀察）：手機毛利率連兩季低於 8%；IoT 營收連兩季年減超過 15%；創新業務單季經營虧損擴大到 50 億元以上；月度汽車交付連三個月低於 3 萬輛"
    RD["A8"] = "範圍：整家公司損益照常做；估值用分部加總。評等主要由手機×AIoT 與淨現金決定，不反映人形前景。第三季業績公告原文未取得：資產負債表與股數用 2026-06-30 中期公告，第三季損益用媒體轉述（Interested-party）。不讀 Siliconomics／Tokenomics／Wattonomics"
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
LO = "file://" + os.path.join(tempfile.gettempdir(), "lo_xiaomi")
def recalc_many(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(paths), 20):
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={LO}", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir] + paths[i:i + 20],
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=170)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_xiaomi"], stderr=subprocess.DEVNULL)
                if attempt == 1: raise
    return [os.path.join(outdir, os.path.basename(p)) for p in paths]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value, wacc=wb["DCF"]["B7"].value, x=V[f"B{VR['xt']}"].value, xh=V[f"B{VR['xh']}"].value, xs=[V[f"{c}{VR['x']}"].value for c in "BCD"], xr=wb["GDCF"]["B5"].value)
    if DR:
        I = wb["In"]; w = {}; hd = None; fx = None; sh = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "hd": hd = row[4]
            if row[0] == "fx": fx = row[4]
            if row[0] == "sh_v": sh = row[4]
        alt = 0.0
        for i, s in enumerate(SC):
            dv = 0.0
            for seg, vk in (("ev", "ev"), ("h", "h")):
                a_alt = wb["DCF"][f"B{DR[s][seg]['alt']}"].value; a0 = V[f"{'BCD'[i]}{VR[vk]}"].value
                k_ = (lambda x: hd if (x > 0 or seg == "h") else 0)
                dv += (a_alt * (1 - k_(a_alt)) - a0 * (1 - k_(a0))) / sh / fx
            alt += w[s] * (V[f"{'BCD'[i]}{VR['tps']}"].value + dv)
        d["alt_tp"] = alt
    return d

def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="xiaomi_"); paths = []; meta = {}
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p); meta[p] = (tag, VR, DR)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {}
    for p, o in zip(paths, outs):
        tag, VR, DR = meta[p]; res[tag] = read_vals(o, VR, DR if tag == "base" else None)
    shutil.rmtree(d, ignore_errors=True)
    return res

def in_row(k):
    for row in ROWS:
        if row[0] == k: return row
    raise KeyError(k)
def in_val(k, col):
    return in_row(k)[{"lo": 3, "base": 4, "hi": 5}[col]]

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

CASES = [(r[0], r[1]) for r in ROWS if r[0] not in ("sec", "gd_beta") and (r[3] is not None or r[5] is not None)]
BASE_NUM = {"beta": (0.67 * 0.66 + 0.33 + 0.67 * 0.65 + 0.33) / 2, "mult_B": PE_MED}

def name_scan(X):
    import re
    wb = openpyxl.load_workbook(X)
    names = list(wb.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def readme(path, VR, PR, DR, bid, sens, revs, checks, extra):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    IK = {I['A' + str(r)].value: r for r in range(1, I.max_row + 1) if I['A' + str(r)].value}
    inv = lambda k: I['E' + str(IK[k])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted([c for c in sens["cases"]], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    def rvf(r): return r["val"] if isinstance(r["val"], str) else f"{r['val']:.4g}"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvf(r)} | {inv('mult_B') if r['key'] == 'mult_B' else r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=YRS):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else ("—" if v is None else str(v)))
        return " | ".join(out)
    YS = list(range(2023, 2031))
    col = lambda i: chr(66 + i)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(col(i)+str(VR['ai'])))} | {f0(g(col(i)+str(VR['ev'])))} | {f0(g(col(i)+str(VR['h'])))} | {f0(g(col(i)+str(VR['nct'])))} | {f2(g(col(i)+str(VR['apps'])))} | {f2(g(col(i)+str(VR['tps'])))} | {f0(g(col(i)+str(VR['gate'])))} |" for i, s in enumerate(SC))
    segt = "\n".join(f"| {V.cell(r, 1).value.replace('分部表：', '')} | {f0(V.cell(r, 2).value)} | {f2(V.cell(r, 3).value)} | {V.cell(r, 4).value*100:.1f}% | {V.cell(r, 5).value or ''} | {V.cell(r, 6).value or ''} |" for r in range(VR['seg0'], VR['seg1'] + 1))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    unstable = [c for c in sens["cases"] if c["rt"] != g(f"B{VR['rt']}")]
    gneg = [c for c in sens["cases"] if c["gate"] is not None and (c["gate"] < 0) != (g(f"C{VR['gate']}") < 0)]
    chk = "\n".join(f"- `{c[0]}`：{c[1]}" for c in checks)
    w9 = extra["w9"]
    D = wb["DCF"]
    flags = []
    for s in SC:
        for seg, nm in (("ev", "創新業務"), ("h", "人形")):
            fv = D['B' + str(DR[s][seg]['flag'])].value
            fl = "自洽" if fv == "自洽" else ("不適用（無營收，價值 0）" if fv.startswith("不適用") else "終值假設不自洽（FY2035 營業利益為負；FY2027–FY2030 虧損照計、之後停止投入以 0 計，仍計入加權）")
            flags.append(f"情境 {s} {nm}：{fl}")
    _td = inv("tp_date"); import datetime as _dt
    tp_d = f"{_td:%Y-%m-%d}" if hasattr(_td, "strftime") else (_dt.date(1899, 12, 30) + _dt.timedelta(days=int(_td))).isoformat()
    peers = "；".join(f"{lab} {inv(k):.1f} 倍" for k, lab, *_ in PEERS)
    txt = f"""# physical_ai/xiaomi — 小米集團 Xiaomi（1810.HK）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

港交所 1810（同股不同權，B 類股）。財報 IFRS、人民幣；模型金額百萬人民幣，目標價以股價基準日匯率（CNY=X {inv('fx_cny')} ÷ HKD=X {inv('fx_hkd')}，隨每週換價更新）換成港元／股。線 2 智慧車（`{SCAR_REL}`）＋線 4 人形（`{HUM_REL}`）；地圖上小米占兩列（汽車、人形），兩列共用本模型。本 README 的數字由 `build_xiaomi.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 未完成與限制（先讀）
- **第三季業績公告原文仍未取得**：本輪再查港交所標題搜尋（搜尋引擎）、公司 IR 網站（只有簡報，本環境無法下載）、新浪財經、The Next Web、Pokde、科技新報等轉載，都沒有 2026-09-30 資產負債表與期末股數。因此資產負債表、股數仍用 **2026-06-30 中期業績公告**（Verified）；第三季損益用媒體轉述（Interested-party：營收、分部營收、經營利潤 6,572、期內利潤 3,876、經調整淨利 4,884、創新業務毛利率 19.2%、分部經營虧損 3,400）。第三季公告取得後要重建。
- **租賃負債與類債務（第一輪核對後修正）**：2025 年報附註 16 租賃負債 5,714.2（流動 2,079.4＋非流動 3,634.9）全額扣除並計入 WACC 負債；附註 29 其他非流動負債 20,392.8 中，應付基金投資人款項 12,773.2（湖北、北京基金第三方出資，性質同可贖回少數股東權益）與購買無形資產應付款 1,499.6（延期支付的資產購置款，判斷為類債務；低案不扣，`ipay_k`）從淨現金扣除，遞延收益 2,438.6 與其他 46.5 不扣。WACC 負債只計有息借款 39,276.8＋租賃 5,714.2。中期公告未單列租賃，沿用 2025-12-31 值。
- **股數兩數差 2.7%**：H1'26 稀釋加權 26,451.9 百萬股 vs 基本加權 25,748.9（資料商流通股 25,720；期末流通股與庫藏股未取得，2025 年報稱 2025-12-31 無庫藏股）。超過 DCF 標準規格 3a 的 1% 門檻，**口徑待決定**；基準用稀釋加權（回覆前的預設），低案（基本加權）見 Sens `sh_v`。
- **其他營業項目不進估值**：小米 IFRS 經營利潤含投資公允價值變動、其他收入（FY2025 2,736.9 百萬元，含政府補助）與其他利得。本模型只用核心營業利益估值，投資另以資產負債表值計入；其他收入中可能經常性的部分（約每股 0.5–1.5 港元，粗估）因此沒有計入，是偏保守的處理。
- **評等對同業組成極敏感**：手機×AIoT 改用同業 EV／前瞻 NOPAT（第一輪核對後修正）。同業＝舜宇、美的、Sony（取各自模型的淨現金橋與情境 B FY2027 營業利益）＋Apple（資料商共識，Interested-party）；百度幾乎以淨現金定價（EV／NOPAT 約 {inv('evn_bidu'):.1f} 倍），業務不可比，剔除；聯想前瞻 NOPAT 未取得（資料商前瞻 P/E 5.18 與公司獲利量級不符、有效稅率 94.7%，不可用）。不含 Apple 的三家案（`peer_k`＝0）：加權目標價 {extra['peer3']['tp']:.2f} 港元、估值評等 {rating(extra['peer3']['tp']/inv('px')-1)}。
- 獨立核對：12 月 25 日由未參與製作的代理重算並回查來源（結論與最強反證見閱讀頁）；第三季公告原文、第一季創新業務經營虧損、可轉債股數是否已在稀釋股數內仍未查到。
- **只有分部加總進目標價。** 整家公司現金流折現只作對照（GDCF 頁）：β 下限 1.0（折現率 {extra['xr']*100:.1f}%）是 {f2(extra['x'])} 港元（{pc(extra['x']/inv('px')-1)}，{rating(extra['x']/inv('px')-1)}；情境 A／B／C {'／'.join(f2(v) for v in extra['xs'])}）；β 用統計值（{extra['xlo_r']*100:.1f}%）是 {f2(extra['xlo'])} 港元（{pc(extra['xlo']/inv('px')-1)}，{rating(extra['xlo']/inv('px')-1)}）；與分部加總各半是 {f2(extra['xh'])} 港元（{pc(extra['xh']/inv('px')-1)}）。兩法共用同一組營運假設，不算完全獨立的檢查。

## 大型集團：實體 AI 占比與評等由誰決定
- **{RD['A6'].value}**。
- **評等主要由手機×AIoT 與淨現金決定，不反映人形前景。** 手機×AIoT 占情境 B 股權價值 {g(f"B{VR['coreval']}")*100:.1f}%，淨現金占 {g(f"B{VR['ncval']}")*100:.1f}%；實體 AI（創新業務＋人形）占 {g(f"B{VR['apval']}")*100:.1f}%。
- 創新業務（汽車＋AI 等新業務；公司官方分部）2026 年轉為虧損（Q2 −26 億、Q3 −34 億元，公司稱虧損擴大主要來自 AI 投入）。本模型把 AI 投入留在該分部（公司分部口徑），所以該分部 DCF 同時反映汽車經濟與 AI 投入；這是保守的讀法（AI 對手機×AIoT 的貢獻沒有分攤回來）。
- 人形：公司只有原型機，未公布量產（未找到）。價值＝線 4 全球出貨 × 小米份額（情境 A／B／C：{inv('hsh_A'):.0%}／{inv('hsh_B'):.0%}／{inv('hsh_C'):.0%}，FY2028 起）× 售價 × 利益率；情境 C 價值 0（下限）。
- 統一口徑：相對倍數係數 1.00（未調整：缺同期歷史倍數）；少數股東權益以帳面值扣除；WACC 負債只算有息借款與租賃；β 兩來源（stockanalysis 0.66、Simply Wall St 0.65，Blume 調整後中位數 {inv('beta'):.3f}）；收支關卡＝FY2026–FY2030 情境 B FCFF 扣股利（小米不派息，股利 0）。
- **WACC 9% 時的評等：** 集團 WACC 由 {extra['wacc0']*100:.2f}% 調到 9%（只影響創新業務與人形 DCF）→ 加權目標價 {f2(w9['tp'])} 港元、上檔 {pc(w9['tp']/inv('px')-1)}、估值評等 {rating(w9['tp']/inv('px')-1)}。

## 第六批補充第 3 節八項的處理
1. 淨現金：現金＋短期定存＋短期投資＋長期定存（2026-06-30）；受限現金 4,138.1 排除；租賃負債 5,714.2（年報附註 16）、應付基金投資人款項 12,773.2 與購買無形資產應付款 1,499.6（附註 29）扣除；未見其他可贖回少數股東權益；長期定存計入（規格 3a：原始到期日超過 90 天的定存），敏感度案 `ltd_k`＝0：加權目標價 {extra['ltd0']['tp']:.2f} 港元、估值評等 {rating(extra['ltd0']['tp']/inv('px')-1)}。
2. 最新一季原始財報：第三季公告原文再查仍未取得（見上），資產負債表與股數用 2026-06-30 中期公告；股數用公告的稀釋加權（期末流通股未取得，無法列對照）。
3. 持股：長期投資分三列——FVTPL 85,343.0（公允價值 × 計入比例，基準 {inv('lti_k'):.0%}〔規格 3a 預設帳面值〕、低案 80%）、攤銷成本 16,008.6、權益法 6,614.9（帳面）；逐檔市值未取得，收盤檔沒有小米的被投資公司。
4. 收支關卡：權益法投資收到的現金股利金額未找到，**沒有計入**。
5. 同業口徑：舜宇、美的、Sony 用本專案模型成品的情境 B FY2027 營業利益（IFRS／GAAP，舜宇扣除已在淨現金計價的利息理財收益）；Apple 用資料商前瞻 EPS 換算（Interested-party）；無 Non-GAAP。年度不一致：Sony 為 2028 年 3 月期、Apple 為 2027 年 9 月期。
6. 歷史 Verified：FY2023–FY2025 與 H1'26 都是公告原始數字（Hist 頁）；第三季標 Interested-party；FY2026 全年為推算（PL 頁）。
7. Sources 頁與本 README 由同一支程式從成品讀數產生。
8. 終值自洽：{'；'.join(flags)}。FY2027–FY2030 的虧損是公司已在發生的趨勢（2026 年分部虧損約 105 億元），全額計入；FY2031 起若仍虧損視為停止投入，不再計入（舊作法虧到 FY2035，見 Sens `ev_exit`）。兩個替代讀法列在 Sens：停損下限（`ev_stop`＝1，分部價值為負的情境設 0）加權目標價 {extra['stop']['tp']:.2f} 港元、{rating(extra['stop']['tp']/inv('px')-1)}；終值不設下限（`tv_floor`＝0）{extra['notv']['tp']:.2f} 港元、{rating(extra['notv']['tp']/inv('px')-1)}。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**區間穩健性：{'不穩健' if unstable else '穩健'}。** 單一輸入取敏感度低／高值或只看單一情境時，{len(unstable)} 案的估值評等不同於基準（{g(f"B{VR['rt']}")}）：{'；'.join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f2(c['tp'])}）" for c in unstable[:12])}{'……' if len(unstable) > 12 else ''}。評等只在點值成立的部分應視為判斷題。收支關卡（情境 B）在 {len(gneg)} 個案例改變正負號。

## 估值（評價日 2026-12-31；目標時點 {tp_d}；RMB m，每股為港元）
| 情境 | 手機×AIoT 價值 | 創新業務 DCF | 人形 DCF | 目標時點淨現金 | 實體 AI 每股 | 情境目標價 | 收支關卡 FY26–30 |
|---|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 港元**（實體 AI 分部 {f2(dcf)}、手機×AIoT 與其他 {f2(cmp_)}），現價 {f2(inv('px'))}（{inv('px_date'):%Y-%m-%d} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {f0(g(f"C{VR['gate']}"))} 百萬元）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 折現：{g(f"B{VR['wk']}")}（集團 WACC／ke／創新業務折現率／人形折現率／g）。隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；現行 {g(f"B{VR['pe0']}"):.1f} 倍（分母為模型情境 B，不是共識）。
- 現價隱含：每股淨現金 {f2(g(f"B{VR['cash']}"))} 港元（2026-06-30）；營運分部與投資合計 {f0(g(f"B{VR['mkt']}"))} 百萬元；若創新業務、人形、長期投資照情境 B，現價隱含手機×AIoT 前瞻 P/E {g(f"B{VR['impm']}"):.1f} 倍。
- 同業 EV／前瞻 NOPAT（最新換價日收盤）：{peers}；中位數 {inv('mult_B'):.1f} 倍（情境 C／A 用第一／第三四分位 {inv('mult_C'):.1f}／{inv('mult_A'):.1f}）。剔除百度（{inv('evn_bidu'):.1f} 倍，淨現金定價）；聯想未取得；**報價日未取得、不納入：** Samsung、傳音、海爾（收盤檔沒有）。
- **FY2027 淨利與共識差距**：模型情境 B FY2027 歸屬淨利 {P['G'+str(PR['B']['ni'])].value:,.0f} 百萬元，資料商共識 28,500。主因：(1) 共識口徑未載明，可能為經調整淨利（第三季經調整 4,884 對 IFRS 3,876，差約兩成）；(2) 本模型把 AI 投入全留在創新業務，情境 B 該分部 FY2027 仍虧損 {P['G'+str(PR['B']['evop'])].value:,.0f} 百萬元，共識可能預期虧損收斂較快；(3) 其他營業項目（公允價值變動）只放 3,000 百萬元。

### 分部表（情境 B）
| 分部或項目 | 價值（RMB m） | 每股（港元） | 占總價值 | 方法 | 來源標記 |
|---|---|---|---|---|---|
{segt}

## 營收分部與標準損益（情境 B；RMB m）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 手機 | {yr('B','ph','{:,.0f}',YS)} |
| IoT 與生活消費產品 | {yr('B','iot','{:,.0f}',YS)} |
| 互聯網服務 | {yr('B','int','{:,.0f}',YS)} |
| 智能電動汽車（命題模組 1） | {yr('B','ev','{:,.0f}',YS)} |
| 人形機器人（命題模組 2） | {yr('B','hum','{:,.0f}',YS)} |
| 營收 | {yr('B','rev','{:,.0f}',YS)} |
| 汽車交付（台） | {yr('B','dlv','{:,.0f}',YS)} |
| 手機×AIoT 核心營業利益 | {yr('B','aiop','{:,.0f}',YS)} |
| 創新業務營業利益 | {yr('B','evop','{:,.0f}',YS)} |
| 營業利益（IFRS） | {yr('B','op','{:,.0f}',YS)} |
| 歸屬母公司淨利 | {yr('B','ni','{:,.0f}',YS)} |
| EPS（港元） | {yr('B','epsh','{:.2f}',YS)} |
| 資本支出 | {yr('B','cx','{:,.0f}',YS)} |
| FCFF | {yr('B','fcff','{:,.0f}',YS)} |

- FY2023–FY2025 實績；FY2026＝上半年公告＋第三季媒體轉述＋第四季假設；FY2027 起為模型。小米 IFRS「經營利潤」含投資公允價值變動（FY2025 133 億元），本模型把它拆成「核心營業利益」與「其他營業項目」：FCFF 與分部估值只用核心營業利益，投資另以資產負債表值計入，避免重複。
- 命題模組 1：汽車交付＝中國乘用車國內零售（線 2：2026 年 {inv('cnsales_fy26'):,.0f} 萬台，年增 {inv('cn_g'):.0%}）× 小米市占（FY2026 {inv('shr_fy26'):.2%}，線性到 FY2030 情境值）×（1＋海外比例）；營收＝交付 × 平均售價（FY2026 {inv('asp_fy26'):.1f} 千元）×（1＋新業務比例）。
- 命題模組 2：人形營收＝線 4 全球出貨 × 份額 × 全尺寸售價 {inv('hprice'):,.0f} 美元 × {inv('hpm')} ×（1 − {inv('hdecl'):.0%}）^n × 匯率。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 手機×AIoT 倍數（mult、peer_k） | 同業收盤與前瞻 NOPAT（收盤檔加入 Samsung、傳音後重算；聯想取得可靠前瞻值後加入） |
| 手機毛利率（gmph） | 季度手機毛利率（Q3'26 9.2%） |
| 創新業務市占、毛利率、營業費用（sh30、evgm、opg） | 月度交付 ÷ 乘聯會零售；季度分部毛利率與經營損益 |
| 汽車售價（aspg） | 季度汽車營收 ÷ 交付 |
| 人形份額（hsh） | 公司量產公告、出貨 |

失效條件：{RD['A7'].value[len('失效條件（可觀察）：'):]}。重判觸發：第三季業績公告原文取得（資產負債表、股數）；收盤檔加入純手機同業；公司公布人形量產計畫。

**結論主要建立在 Assumed 與 Derived 輸入上：** 手機×AIoT 倍數（同業四家，Derived；業務相近度屬 Analogy）、各業務成長與毛利率、汽車市占與售價、AI 投入、控股折價皆為 Assumed；市場規模讀線 2、人形出貨讀線 4（線本身標 Assumed／Derived）。Verified 的只有歷史財報、2026-06-30 資產負債表、股數、股價與匯率。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 實體 AI 每股 | 收支關卡（B） | 估值評等 |
|---|---|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {f2(c['dcf'])} | {f0(c['gate'])} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算，格點內插後驗證；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線 2、線 4；xlsx「對帳」頁）
讀入：線 2 輸入頁 `cn_sales26`（中國乘用車國內零售 2026）、`cn_g`（2027 起年增率，低／高讀 D／F 欄）——兩者不在下游取數頁；線 4 下游取數頁 `SHIP_2026`–`SHIP_2035`（全球人形出貨）、`HUM_PRICE_2026`（全尺寸售價）。對照未用：線 2 `中國城市 NOA 滲透率`。
不一致處：(1) 線 4 售價是全尺寸類，小米以乘數 {inv('hpm')}（Assumed 0.25–0.6）調整，因線的出貨含小型機；(2) 線 2 只到 2032 年，FY2033 起沿用年增率；(3) 小米 2026 年交付含少量出口，市占以全部交付 ÷ 國內零售計，略為高估國內份額。以上不在本模型靜默修改線值。

## 核對（建置時執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{extra['names_n']} 個名稱，不合規 {extra['names_bad']} 個。
- 收支關卡公式檢查（第四批補充第 7 點）：{extra['gate_txt']}；Val 頁另有逐格相加的核對列（應為 0）。

## 檔案
- `build_xiaomi.py`：建置＋整本重算 Sens／反解＋產生本 README、`segments.json`、`sens.json`，並跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、GDCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 重建：`python3 physical_ai/xiaomi/build_xiaomi.py`（需 LibreOffice；約 10–20 分鐘）。

## 版本紀錄
- v0.2（2026-12-25）：修正假設與估值口徑。修正紀錄：汽車交付、毛利率與費用改用公司自己的最新實績（10、11 月月銷、第三季分部數字）；費用成長方向更正（原本樂觀情境零成長、保守情境最快）；手機×AIoT 倍數改乘目標時點的前瞻年度；汽車分部折現率改以汽車業 β 換算；加計第三季備料占用的現金；虧損分部四年後停損；估值匯率改用股價基準日匯率並隨每週換價更新；手機×AIoT 2026 年費用率納入第三季實績（13.8%）；同業舜宇、美的、Sony 與對照用的百度，分母都改讀各自現行模型的情境 B FY2027 營業利益；新增整家公司現金流折現對照列（不進目標價）。各項單獨影響見閱讀頁附錄。
- v0.1（12 月 7 日）：初版；以 11 月 20 日收盤計，估值評等中立。成品移到 `dist/_待刪除/`。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


def main():
    if "--raw" in sys.argv:
        ov = json.loads(os.environ.get("XIAOMI_OVERRIDE", "{}"))
        build(sys.argv[sys.argv.index("--raw") + 1], ov); return
    ovs = [("base", {})]; meta = {}
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if v is None: continue
            b_ = BASE_NUM.get(k, in_val(k, "base"))
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; ovs.append((tag, {k: v}))
            meta[tag] = dict(drv=drv + ("（低）" if side == "lo" else "（高）"), set=f"{k}＝{v:.4g}", key=k)
    for s in SC:
        tag = f"only_{s}"; ovs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
        meta[tag] = dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}")
    COMBO = [("bear", "偏空合併案：手機毛利率三情境各低 1 個百分點、同業不計 Apple、長期定存只計一半", "gmph−1pt、peer_k＝0、ltd_k＝0.5", "gmph peer_k ltd_k", {"gmph_A": 0.11, "gmph_B": 0.09, "gmph_C": 0.07, "peer_k": 0, "ltd_k": 0.5}),
             ("gm1", "手機毛利率三情境各低 1 個百分點（記憶體漲價拖到 2028 年）", "gmph_A／B／C＝11%／9%／7%", "gmph_A gmph_B gmph_C", {"gmph_A": 0.11, "gmph_B": 0.09, "gmph_C": 0.07})]
    for tag, drv, st, k, ov in COMBO: ovs.append((tag, ov)); meta[tag] = dict(drv=drv, set=st, key=k)
    res = run_cases(ovs); base = res["base"]; print("基準", base)
    px0 = base["tp"] / (1 + base["up"])  # 換價後的現價（in_val 是 2026-11-20 錨點）
    w9a = 0.09 - base["wacc"]
    rx = run_cases([("w9", {"wacc_adj": w9a}), ("xlo", {"gd_beta": in_val("gd_beta", "lo")}), ("xhi", {"gd_beta": in_val("gd_beta", "hi")})]); r9 = rx["w9"]
    cases = []
    for tag, _ in ovs[1:]:
        r = res[tag]; m = meta[tag]
        cases.append(dict(m, tp=r["tp"], dcf=r["dcf"], cmp=r["cmp"], up=r["up"], gate=r["gate"], rt=rating(r["tp"] / px0 - 1), note=""))
    cases.append(dict(drv="集團 WACC＝9%（README 統一口徑）", set=f"wacc_adj＝{w9a:.4f}", key="wacc_adj", tp=r9["tp"], dcf=r9["dcf"], cmp=r9["cmp"], up=r9["up"], gate=r9["gate"], rt=rating(r9["tp"] / px0 - 1), note="只影響創新業務與人形 DCF"))
    for lab_, st_, r_, v_ in ((f"對照：整家公司現金流折現（β 下限 1.0，折現率 {base['xr']:.1%}）", "GDCF 頁", base, base["x"]),
                             (f"對照：整家公司現金流折現（β 用統計值，折現率 {rx['xlo']['xr']:.1%}）", f"gd_beta＝{in_val('gd_beta', 'lo')}", rx["xlo"], rx["xlo"]["x"]),
                             (f"對照：整家公司現金流折現（β 1.3，折現率 {rx['xhi']['xr']:.1%}）", f"gd_beta＝{in_val('gd_beta', 'hi')}", rx["xhi"], rx["xhi"]["x"]),
                             ("對照：分部加總與整家公司現金流折現各半", "50%／50%", base, base["xh"])):
        cases.append(dict(drv=lab_, set=st_, key="gd_beta", tp=v_, dcf=base["dcf"], cmp=base["cmp"], up=v_ / px0 - 1, gate=base["gate"], rt=rating(v_ / px0 - 1), note="對照列：換估值方法，不改模型目標價", x=True))
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（分部終值＝FCFF(FY2035)×(1＋g)÷(r − g)，下限 0）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["dcf"], cmp=base["cmp"], up=up_, gate=base["gate"], rt=rating(up_), note="不改輸入；以 DCF 頁替代法列換算"))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    targets = [("目標價＝現價（上檔 0%）", 0.0)]
    if upper is not None: targets.append((f"升一級邊界（上檔 {upper:+.0%}）", upper))
    if lower is not None: targets.append((f"降一級邊界（上檔 {lower:+.0%}）", lower))
    RV = [("mult_B", round(PE_MED, 3), [4.0 + 2 * i for i in range(15)], "情境 B 手機×AIoT EV／前瞻 NOPAT 倍數（其他不變，整本重算；情境 A／C 不動）"),
          ("gmph_B", 0.10, [0.04 + 0.01 * i for i in range(13)], "情境 B 手機毛利率 FY2028 起（情境 A／C 不動）"),
          ("sh30_B", 0.040, [0.01 + 0.005 * i for i in range(13)], "情境 B FY2030 汽車中國市占（情境 A／C 不動）"),
          ("evgm_B", 0.22, [0.12 + 0.02 * i for i in range(10)], "情境 B FY2030 創新業務毛利率（情境 A／C 不動）")]
    revs = []
    for key, b0, grid, note in RV:
        gr = run_cases([(f"g{i}", {key: x}) for i, x in enumerate(grid)])
        ups = [gr[f"g{i}"]["up"] for i in range(len(grid))]
        sol = {}
        for lab, tgt in targets:
            x = None
            for i in range(len(grid) - 1):
                a, b = ups[i] - tgt, ups[i + 1] - tgt
                if a == 0: x = grid[i]; break
                if a * b < 0: x = grid[i] + (grid[i + 1] - grid[i]) * a / (a - b); break
            sol[lab] = x
        okl = [(j, lab, x) for j, (lab, x) in enumerate(sol.items()) if x is not None]
        ver = run_cases([(f"v{j}", {key: x}) for j, lab, x in okl]) if okl else {}
        vmap = {lab: ver[f"v{j}"] for j, lab, x in okl}
        for lab, tgt in targets:
            x = sol[lab]
            if x is None: revs.append(dict(label=lab, key=key, val=f"區間 {grid[0]:.3f}～{grid[-1]:.3f} 內無解", base=b0, note=note))
            else: revs.append(dict(label=lab, key=key, val=x, base=b0, note=note))
            print("反解", key, lab, x, vmap[lab]["up"] if lab in vmap else "")
    sens = dict(base=base, cases=cases, fp=fingerprint(), fpsum=0)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    bid = f"xiaomi-{VER}-{fingerprint()}"
    tmp = tempfile.mkdtemp(prefix="xiaomif_"); raw = os.path.join(tmp, NAME)
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o0"))[0]
    sens["fpsum"] = openpyxl.load_workbook(out, data_only=True)["Sens"]["D5"].value
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    X = os.path.join(dist, NAME)
    shutil.copy(out, X)
    wbv = openpyxl.load_workbook(X, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("模型狀態", wbv["Sens"]["D7"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    wbf = openpyxl.load_workbook(X)
    gt = []
    for j, s in enumerate(SC):
        f = wbf["Val"][f"{'BCD'[j]}{VR['gate']}"].value; v = wbv["Val"][f"{'BCD'[j]}{VR['gate']}"].value
        rr_ = PR[s]['fcfad']; s5 = sum(wbv["PL"][f"{L}{rr_}"].value for L in "FGHIJ")
        gt.append(f"情境 {s} `{f}`＝{v:,.0f}（PL 五格相加 {s5:,.0f}）")
    nn, bad = name_scan(X)
    extra = dict(peer3=res["peer_k_lo"], stop=res["ev_stop_hi"], notv=res["tv_floor_lo"], ltd0=res["ltd_k_lo"], w9=r9, wacc0=base["wacc"], x=base["x"], xs=base["xs"], xr=base["xr"], xh=base["xh"], xlo=rx["xlo"]["x"], xlo_r=rx["xlo"]["xr"], gate_txt="；".join(gt), names_n=nn, names_bad=len(bad))
    json.dump(dict(build_id=bid, base=base, cases=cases, revs=revs, fp=sens["fp"], fpsum=sens["fpsum"], extra=extra), open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1, default=str)
    json.dump(dict(company="小米集團 Xiaomi", ticker="1810.HK", model_sheet="PL",
                   official_segments=[dict(name="Smartphone × AIoT（手機×AIoT）", label="手機×AIoT 營收", period="FY2025", value=351217.2, unit="RMB m", source=FY25),
                                      dict(name="Smart EV, AI and other new initiatives（智能電動汽車等創新業務）", label="智能電動汽車等創新業務營收", period="FY2025", value=106069.5, unit="RMB m", source=FY25)],
                   sublines=[dict(parent="Smartphone × AIoT（手機×AIoT）", labels=["手機營收", "IoT 與生活消費產品營收", "互聯網服務營收", "其他相關業務營收"]),
                             dict(parent="Smart EV, AI and other new initiatives（智能電動汽車等創新業務）", labels=["智能電動汽車營收（命題模組 1）", "AI 與其他新業務營收", "人形機器人營收（命題模組 2）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：手機×AIoT 子列合計 − 手機×AIoT（應為 0）", "檢查：創新業務子列合計 − 創新業務（應為 0）"],
                   note="手機×AIoT 四條子列為公司揭露口徑（歷史全有）。創新業務子列：汽車與新業務的拆分只有 Q2、Q3'26 揭露，FY2026 起依新業務比例推算；人形為命題子列（尚無營收）。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    CHECKS = [["tools/in_layout/check_in_layout.py", X], ["tools/sens_coverage/check_sens_coverage.py", X, "--require-keycol"],
              ["tools/model_governance/check_governance.py", X], ["tools/model_governance/check_rating_gate.py", X, "--strict"],
              ["tools/model_governance/check_zero_rows.py", X], ["tools/model_governance/check_cached_values.py", X],
              ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", X]]
    results = []
    for cmd in CHECKS:
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        last = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        msg = (("通過" if rp.returncode == 0 else "失敗") + "：" + (last[0] if last else "")).replace(ROOT + "/", "")
        results.append((os.path.basename(cmd[0]), msg[:300])); print(cmd[0], rp.returncode, "\n".join(last[:8]))
    HT = X[:-5] + ".html"
    for cmd in (["physical_ai/xiaomi/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", HT, "--xlsx", X],
                ["tools/model_governance/check_governance.py", X, "--html", HT]):
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        lines = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        if cmd[0].endswith(("gen_html_json.py", "build_company_html.py")):
            print(cmd[0], rp.returncode, lines[-5:] if lines else "")
            if rp.returncode != 0:
                results.append((os.path.basename(cmd[0]), "失敗：" + (lines[-1] if lines else "")[:300])); break
            continue
        head = lines[-1] if cmd[0].endswith("check_company_html.py") else (lines[0] if lines else "")
        nm = os.path.basename(cmd[0]) + ("（--html）" if "--html" in cmd else "")
        results.append((nm, (("通過" if rp.returncode == 0 else "失敗") + "：" + head[:300]).replace(ROOT + "/", ""))); print(cmd[0], rp.returncode, "\n".join(lines[:10]))
    readme(X, VR, PR, DR, bid, sens, revs, results, extra)

if __name__ == "__main__":
    main()
