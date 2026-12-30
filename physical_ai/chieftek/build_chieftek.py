# 直得科技 Chieftek Precision（1597.TW）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：傳動與致動，微型線性滑軌；涉及人形與工業機器人）
# 用法：python3 physical_ai/chieftek/build_chieftek.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑核對程式
# 會計年度＝曆年。IFRS（金管會認可）合併。金額：新台幣百萬元；股數：百萬股；EPS、股價：元。
# 結構：README、In、Hist、Q（季度損益、月營收、產品別營收）、PL（三情境：產品別營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 不讀 Siliconomics／Tokenomics／Wattonomics 協調檔。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
# 本模型適用 docs/plan/高不確定性預估工作原則.md。台股：對外不公開目標價（HTML 不引用任何目標價儲存格）。
# 範本：physical_ai/mirle/build_mirle.py（具名儲存格命名與跨頁範圍公式已合規）；同業口徑參考 physical_ai/hiwin_mikro。
import sys, os, re, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.3"
DATE = "20261230"
NAME = f"{DATE}_直得個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
SAI = "stockanalysis.com Chieftek Precision 年度損益表（資料商轉錄，2026-11-30 查閱）https://stockanalysis.com/quote/tpe/1597/financials/income-statement/"
SAQ = "stockanalysis.com Chieftek Precision 季度損益（資料商轉錄，2026-11-30 查閱）https://stockanalysis.com/quote/tpe/1597/financials/?p=quarterly"
WG = "玩股網 直得損益表（季，千元；資料商轉錄季報，2026-11-30 查閱）https://www.wantgoo.com/stock/1597/financial-statements/income-statement"
WGB = "玩股網 直得資產負債表（季，千元；2026-11-30 查閱；股本 892,619）https://www.wantgoo.com/stock/1597/financial-statements/balance-sheet"
SAB = "stockanalysis.com Chieftek Precision 季度資產負債表（資料商轉錄，2026-11-30 查閱；最新一期 2026-09-30）https://stockanalysis.com/quote/tpe/1597/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com Chieftek Precision 現金流量表（資料商轉錄，2026-11-30 查閱；TTM 至 2026-06-30）https://stockanalysis.com/quote/tpe/1597/financials/cash-flow-statement/"
SAS = "stockanalysis.com Chieftek Precision statistics（資料商，頁面更新 2026-11-28；價 96.50〔2026-11-27〕、5 年 β 0.99、前瞻 P/E 41.24、TTM EPS 2.28、流通股 87.26 百萬股；無賣方目標價）https://stockanalysis.com/quote/tpe/1597/statistics/"
WIN = "Win 投資「直得 2026 年 10 月營收 1.48 億元」（引公司月營收公告；月減 4.4%、年增 42.31%、累計 13.31 億元、年增 46.42%；公司概況：資本額 8.93 億元）https://winvest.tw/News/Detail/98224"
SD = "財報狗 2026-11-11「直得前三季營收年增 47% 線性馬達營收超越去年全年」（法說會整理：產品別營收）https://statementdog.com/news/18039"
FUG = "富果「直得 2026-11-05 法說會」摘要（第三方 AI 摘要；第 3 季毛利率 40.11%、營業利益率 16.77%；產品別數字與財報狗不一致，不採用）https://blog.fugle.tw/post/earnings-call-1597-2026-11-05"
UAN = "優分析 2026-10-07「直得(1597) 訂單大爆發，為何營收還衝不上去？產能、人力卡住成長天花板」https://uanalyze.com.tw/articles/4113356641"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
TWRF = "台灣 10 年期公債殖利率 1.98%（2026-11-04；與本專案上銀、大銀微、盟立模型同一取值，跨模型一致；逾期）"
DAMO = "Damodaran 國家風險溢酬（2026-01-05）：台灣 0.78%（與 physical_ai/hiwin、hiwin_mikro 同值）"
CO = "發行公司（立場：自家業績與前景）"
MED = "財經媒體或第三方整理（立場：轉述公司說法，未必查證）"
L2B = "physical_ai/lines/humanoid/dist/20261226_人形機器人單位經濟_v0.5.xlsx"
FR26 = "公司 2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）"
FR25 = "公司 2025 年度合併財務報告（公開資訊觀測站，114Q4）"
HWX = "physical_ai/hiwin/dist/20261123_上銀個股模型_v0.1.1.xlsx"

# 同業前瞻 P/E：2026-11-20 收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS（同口徑；補充工作單第 4 點）
PEERS = [("pe_hiwin", "上銀 2049（線性滑軌、滾珠螺桿）", 242.5, 12.04, "physical_ai/hiwin 成品 PL 頁情境 B FY2027E EPS 12.04 元（physical_ai/hiwin_mikro In 頁同業列引述同值）"),
         ("pe_mikro", "大銀微系統 4576（線性馬達、定位平台）", 147.5, 7.126, "physical_ai/hiwin_mikro 成品（20261129 v0.1）PL 頁情境 B FY2027 EPS 7.126 元（README 列 7.13）"),
         ("pe_thk", "THK 6481（線性導軌）", 4249.0, 418.489, "physical_ai/thk 成品（20261224 v0.2）PL 頁情境 B 持續營業 EPS FY2027 418.49 日圓"),
         ("pe_nsk", "NSK 6471（滾珠螺桿、軸承）", 892.5, 79.466, "physical_ai/nsk 成品（20261224 v0.2）PL 頁情境 B FY2027（2028 年 3 月期）EPS 79.47 日圓；v0.1 用 92.26，NSK 改版後改革費用照公司計畫"),
         ("pe_yask", "安川電機 6506（伺服、運動控制）", 3180.0, 193.79, "physical_ai/yaskawa 成品 PL 頁情境 B FY2027E 基本 EPS 193.79 日圓（physical_ai/hiwin_mikro 同業列引述同值）"),
         ("pe_inov", "匯川技術 300124（伺服、驅動）", 52.66, 2.255, "physical_ai/inovance/README.md 情境 B EPS FY2027 2.25 元人民幣"),
         ("pe_fanuc", "Fanuc 6954（機器人、CNC）", 5047.0, 287.8, "physical_ai/fanuc/README.md FY2027 情境 B EPS 287.8 日圓"),
         ("pe_smc", "SMC 6273（氣動元件；半導體設備用）", 55300.0, 3828.0, "physical_ai/smc/README.md EPS FY2027 3,828 日圓"),
         ("pe_keyence", "Keyence 6861（感測與量測）", 14025.0, 547.0, "physical_ai/keyence/README.md EPS（分割後）FY2027 547 日圓"),
         ("pe_nab", "Nabtesco 6268（精密減速機）", 3105.0, 220.132, "physical_ai/nabtesco 成品（20261222 v0.1.2）PL 頁情境 B FY2027 EPS 220.13 日圓")]
def _live(sym, anchor):
    """最新收盤（建置時由 tools/physical_px/build_with_px.py 提供合併收盤檔）；沒有時用錨點。只用於區間端點與反解表的基準欄。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if f and os.path.exists(f):
        import csv as _csv
        for r_ in _csv.DictReader(open(f, encoding="utf-8")):
            if r_["symbol"] == sym: return float(r_["close"])
    return anchor

SYM = dict(pe_hiwin="2049.TW", pe_mikro="4576.TW", pe_thk="6481.T", pe_nsk="6471.T", pe_yask="6506.T", pe_inov="300124.SZ", pe_fanuc="6954.T", pe_smc="6273.T", pe_keyence="6861.T", pe_nab="6268.T")
PE_IN = [x for x in PEERS if x[0] != "pe_mikro"]   # 大銀微收盤檔停在 2026-11-20，不是同一天的股價，只列不計
PEV = [_live(SYM[k], p) / e for k, _l, p, e, _s in PE_IN]
PE_MED = statistics.median(PEV)
BETA_RAW1, BETA_RAW2 = 0.99, statistics.median([0.76, 0.53, 1.04, 1.08, 1.06])
BETA_B = statistics.median([0.67 * BETA_RAW1 + 0.33, 0.67 * BETA_RAW2 + 0.33])

# 線 2b 人形出貨（下游取數 C35:E40；低／基準／高 → 情境 C／B／A）
HU = {2027: (59813.9512488488, 95502.4511385826, 139201.35065489), 2028: (89442.7190999916, 165831.23951777, 258360.213655276),
      2029: (133748.060995284, 287950.724532662, 479521.209284006), 2030: (200000, 500000, 890000),
      2031: (275945.932292243, 715484.540552628, 1324630.27448537), 2032: (380730.787743176, 1023836.25553961, 1971511.64503729)}
HUROW = {2027: 35, 2028: 36, 2029: 37, 2030: 38, 2031: 39, 2032: 40}

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEG = [("mic", "微型線性滑軌"), ("lg", "大型線性滑軌"), ("lm", "線性馬達相關")]
sec("A. 產品別營收（財務報告附註的產品別收入；法定財報為單一應報導部門）")
for (k, n), v25, v26 in zip(SEG, (676.031, 377.625, 84.016), (645.629, 389.649, 147.119)):
    inp(f"p25_{k}", f"FY2025 營收：{n}", "百萬元", None, v25, None, "Verified", FR25 + "附註六（十六）",
        "另有其他 0.644 百萬元，合計 1,138.316 等於合併營收；其他以比例併入三項")
    inp(f"ytd_{k}", f"2026 前三季營收：{n}", "百萬元", None, v26, None, "Verified", FR26 + "附註六（十六）",
        "另有其他 0.200 百萬元，合計 1,182.597 等於前三季營收；其他以比例併入三項")

sec("B. FY2026 錨點：前三季實績（Verified）＋ 10、11 月營收（Verified）＋ 12 月假設（Assumed，給區間）")
inp("ytd_rev", "前三季營收（2026-01-01～09-30）", "百萬元", None, "=334.402+423.256+424.939", None, "Derived", WG + "：第 1–3 季 334,402／423,256／424,939 千元", "年增 47%（" + SD + "）")
inp("ytd_gp", "前三季營業毛利", "百萬元", None, "=139.658+178.64+170.438", None, "Derived", WG + "：139,658／178,640／170,438 千元", "毛利率 41.33%（" + SD + "）")
inp("ytd_op", "前三季營業利益", "百萬元", None, "=44.301+76.602+71.278", None, "Derived", WG + "：44,301／76,602／71,278 千元", "營業利益率 16.25%（" + SD + "）")
inp("ytd_pbt", "前三季稅前淨利", "百萬元", None, "=52.088+100.288+70.547", None, "Derived", WG + "：52,088／100,288／70,547 千元", "業外淨額 30.7（第 2 季 23.7，明細未找到）")
inp("ytd_ni", "前三季本期淨利（歸屬母公司；資料商未列非控制權益）", "百萬元", None, "=37.908+75.351+50.161", None, "Derived", WG + "：37,908／75,351／50,161 千元", "與 " + SAQ + " 同值")
inp("ytd_eps", "前三季基本 EPS", "元", None, 1.87, None, "Verified", SD + "：前三季 1.87 元、第 3 季 0.57 元", "第 1、2 季 0.43、0.86 元（" + SAQ + "）")
inp("oct_rev", "2026 年 10 月營收", "百萬元", None, 148.0, None, "Verified", WIN, "1–10 月 13.31 億元 − 前三季 11.83 億元 ＝ 1.48 億元（核對一致）")
inp("qtr4_k", "12 月營收 ÷ 10、11 月平均營收", "x", 0.85, 1.0, 1.15, "Assumed", "基準：12 月等於 10、11 月平均（兩個月都是公司公告實績）。" + UAN + "：在手訂單能見度到 2026 年底、部分到 2027 年第 2 季；主要瓶頸為人力缺口約兩成（招募 50–100 人）",
    "公司稱第 4 季有遞延出貨認列、營收可望為全年高點（MoneyDJ 2026-12-22）；低／高為 ±15%")
inp("qtr4_rev", "第 4 季營收（推算）", "百萬元", None, "=oct_rev+nov_rev+(oct_rev+nov_rev)/2*qtr4_k", None, "Derived", "＝10 月＋11 月實績＋12 月（10、11 月平均 × qtr4_k）", "")
inp("rev_fy26", "FY2026 營收（前三季實績＋第 4 季推算）", "百萬元", None, "=ytd_rev+qtr4_rev", None, "Derived", "＝ytd_rev＋qtr4_rev", "公司未提供財務預測")
inp("qtr4_gm", "第 4 季毛利率", "%", 0.38, 0.401, 0.42, "Assumed", "基準＝第 3 季 40.11%（" + SD + "）；第 1 季 41.76%、第 2 季 42.2%", "公司 2026 年 4 月起調漲售價，7 月起研發中心成本改列研發費用（" + UAN + "）")
inp("gm_fy26", "FY2026 毛利率（推算）", "%", None, "=(ytd_gp+qtr4_rev*qtr4_gm)/rev_fy26", None, "Derived", "＝（前三季毛利＋第 4 季營收 × 第 4 季毛利率）÷ FY2026 營收", "")
inp("qtr4_opex", "第 4 季營業費用 ÷ 營收", "%", 0.21, 0.233, 0.26, "Assumed", "基準＝第 3 季 23.3%（毛利 170.438 − 營業利益 71.278 ＝ 99.16 ÷ 營收 424.939；" + WG + "，Derived）",
    "第 2 季 24.1%、第 1 季 28.5%；年底獎金提列使第 4 季常偏高")
inp("opex_fy26", "FY2026 營業費用（推算）", "百萬元", None, "=(ytd_gp-ytd_op)+qtr4_rev*qtr4_opex", None, "Derived", "＝前三季營業費用（毛利 − 營業利益）＋第 4 季營收 × qtr4_opex", "")
inp("qtr4_nonop", "第 4 季業外淨額", "百萬元", -15, 0.0, 15, "Assumed", "前三季業外淨額 30.7（第 1–3 季 7.8／23.7／−0.7；" + WG + "，Derived）", "匯兌與金融資產評價不預測")
inp("da_fy26", "FY2026 折舊攤銷", "百萬元", None, 94.16, None, "Verified", SAC + "：TTM 折舊攤銷 94.16", "FY2025 86.87")
inp("capex_fy26", "FY2026 資本支出", "百萬元", 60, 90, 200, "Assumed", SAC + "：FY2025 57.85、TTM 66.98；" + UAN + "：樹谷園區二期第 4 季起分批投產、德國已購地建廠",
    "公司未揭露金額：未找到")
inp("div_fy26", "FY2026 發放現金股利（0.70 元 × 87.26 百萬股）", "百萬元", None, "=0.7*87.26", None, "Derived", SAI + "：FY2025 每股股利 0.70 元；" + SAC + "：FY2025 發放 61.08", "")

sec("C. 命題模組：人形機器人微型線性元件（讀線 2b 人形出貨；直得每台價值、份額為假設）")
for y in range(2027, 2033):
    for s, col, j in (("A", "E", 2), ("B", "D", 1), ("C", "C", 0)):
        inp(f"hu_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形機器人出貨 {y}（線 2b；{'高' if s == 'A' else '基準' if s == 'B' else '低'}）", "台", None, HU[y][j], None, "Derived",
            f"{L2B} 下游取數!{col}{HUROW[y]}（SHIP_{y}；全球、含小型機）", "情境 A＝線模型高、B＝基準、C＝低")
inp("huc_fy26", "每台人形的微型線性元件（微型滑軌與小螺桿）價值 2026", "美元/台", 200, 600, 1400, "Assumed",
    HWX + " In 頁 gd_sh：微型滑軌與小螺桿占每台 BOM 2%（1%–4%，Assumed）× BOM 3.5 萬美元＝700；線 2b HUM_BOM_2026 全尺寸基準 53,598 美元 × 2%＝1,072（" + L2B + " 下游取數!D6）",
    "全球平均含小型機，低於全尺寸；基準 600 取兩者之下（Assumed），公開拆分未找到")
inp("huc_dec", "每台價值年降幅（2026 起）", "%/年", 0.08, "=1-(27074.526939417/53598.1549295775)^(1/4)", 0.20, "Derived",
    L2B + " 下游取數!D6、D139：全尺寸 BOM 2026 → 2030 基準 53,598 → 27,075 美元的年降幅（假設微型線性元件與整機 BOM 同速下降）", "低值 8%（元件降幅慢於整機，Assumed）")
inp("hum_sh", "直得在全球人形微型線性元件的份額（穩態）", "%", 0.005, 0.02, 0.06, "Assumed",
    "公司未揭露人形客戶或訂單：未找到。對照：上銀模型假設上銀在非中國供應鏈份額 10%（× 非中國 40%＝全球約 4%；" + HWX + " In 頁 hw_gd、ex_cn）；直得規模較小，取一半",
    "公司自製半導體無塵室人形機器人進入報價、2026 年底推出原型（" + SD + "），屬整機，不在本子列")
inp("ramp_fy27", "份額爬坡 2027（相對穩態）", "x", None, 0.25, None, "Assumed", "與上銀模型同一爬坡（2027 25% → 2030 100%）", "2026＝0")
inp("ramp_fy28", "份額爬坡 2028（相對穩態）", "x", None, 0.5, None, "Assumed", "同上", "")
inp("ramp_fy29", "份額爬坡 2029（相對穩態）", "x", None, 0.75, None, "Assumed", "同上", "2030 起＝1")
inp("fx_usd", "美元兌新台幣（預測期固定；每週換價）", "元", None, 33.026299, None, "Verified", YCL + "：TWD=X 2026-11-20 33.026299", "只用於人形命題子列的換算")
inp("hum_k", "人形命題子列倍數（基準 1；低值 0＝把實體 AI 子列歸零，用來量測占估值比重）", "x", 0.0, 1.0, None, "Assumed", "敏感度專用開關", "低值案例＝實體 AI（人形）子列對加權目標價的貢獻")

sec("D. 產品別營收年增（三情境；FY2027 起）")
GTXT = {
    "gmic_fy27": ("微型線性滑軌（核心）營收年增 FY2027", {
        "A": (0.35, "樂觀：人力補足、樹谷二期投產，在手訂單（半導體檢測、CPO、AI 資料中心設備）全數出貨"),
        "B": (0.20, "基準：" + UAN + "：在手訂單能見度到 2026 年底、部分到 2027 年第 2 季，公司稱 2027 年營收有機會創新高（2021 年 18.57 億元）；10 月營收年增 42%（" + WIN + "）。現行人力下月產能上限約 1.2–1.3 億元（同文），已被 10 月 1.48 億元超過，成長受人力與產能限制"),
        "C": (0.0, "保守：半導體與光通訊設備需求放緩、招募不順")}, (0.0, 0.40)),
    "gmic_fy28": ("微型線性滑軌（核心）營收年增 FY2028", {
        "A": (0.20, "樂觀：CPO 與先進封裝設備擴產延續"), "B": (0.10, "基準：成長趨緩"),
        "C": (-0.10, "保守：設備循環下行（以 2023 年營收 −34%、2024 年 −4% 為類比，幅度 Assumed）")}, (-0.10, 0.25)),
    "gmic_lt": ("微型線性滑軌（核心）營收年增 FY2029–FY2032", {"A": (0.08, ""), "B": (0.05, "基準：精密設備一般成長"), "C": (0.02, "")}, (0.02, 0.09)),
    "glg_fy27": ("大型線性滑軌營收年增 FY2027", {
        "A": (0.25, "樂觀：樹谷二期（大型滑軌與滾珠螺桿）投產順利"),
        "B": (0.12, "基準：" + UAN + "：樹谷園區二期第 4 季起分批投產，生產大型滑軌與滾珠螺桿；前三季已超過 2025 全年（" + SD + "）"),
        "C": (-0.05, "保守：工具機與一般自動化需求疲弱")}, (-0.05, 0.30)),
    "glg_fy28": ("大型線性滑軌營收年增 FY2028", {"A": (0.15, ""), "B": (0.08, "基準：產能爬坡後成長趨緩"), "C": (-0.05, "")}, (-0.05, 0.18)),
    "glg_lt": ("大型線性滑軌營收年增 FY2029–FY2032", {"A": (0.06, ""), "B": (0.04, "長期：名目成長"), "C": (0.01, "")}, (0.01, 0.07)),
    "glm_fy27": ("線性馬達相關營收年增 FY2027", {
        "A": (0.60, "樂觀：CPO 四階段測試與半導體設備訂單放量"),
        "B": (0.35, "基準：前三季 1.47 億元已超過 2025 全年 0.84 億元（" + SD + "）；" + UAN + "：上半年占營收 11.3%、年增 184%；中國 CPO 設備商追加 500 組、德國 CPO 客戶累計 2,800 組、美國半導體設備大廠單批 200 組（Interested-party／媒體）"),
        "C": (0.05, "保守：CPO 設備投資遞延")}, (0.05, 0.80)),
    "glm_fy28": ("線性馬達相關營收年增 FY2028", {"A": (0.30, ""), "B": (0.15, "基準：成長趨緩"), "C": (0.0, "")}, (0.0, 0.35)),
    "glm_lt": ("線性馬達相關營收年增 FY2029–FY2032", {"A": (0.12, ""), "B": (0.08, "長期：高於滑軌的結構成長"), "C": (0.03, "")}, (0.03, 0.14)),
    "gm": ("FY2027 起毛利率", {
        "A": (0.42, "樂觀：漲價與規模效益（FY2022、FY2023 為 43.4%、43.6%）"),
        "B": (0.405, "基準：介於第 3 季 40.11% 與前三季 41.33% 之間；FY2021–FY2025 為 41.7%／43.4%／43.6%／40.9%／41.0%（" + SAI + "，Derived）"),
        "C": (0.37, "保守：新廠折舊與德國廠開辦成本、產品組合轉向大型滑軌")}, (0.37, 0.43)),
}
for f, (lab, d, rng_) in GTXT.items():
    for s in SC:
        v, note = d[s]
        lo, hi = rng_ if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{lab}", "%" if f == "gm" else "%/年", lo, v, hi, "Assumed", note or "A／C 以 B 加減設定", "區間見情境 A／B／C 三列" if s == "B" else "")

sec("E. 損益表結構")
inp("opex_el", "營業費用對營收的彈性（費用增幅 ÷ 營收增幅，相對 FY2026）", "x", 0.25, 0.4, 0.7, "Assumed",
    "2026 年前三季：營業費用 296.6 對去年同期 262.1（毛利 337.0 − 營業利益 75.0；" + SAQ + "）＋13.2% ÷ 營收 +47.0% ＝ 0.28（Derived）", "招募 50–100 人、德國廠開辦與研發中心費用改列會推高彈性（" + UAN + "）")
inp("nonop", "業外淨額（FY2027 起，每年）", "百萬元", -30, 5.0, 30, "Assumed", SAI + "：FY2023–FY2025 業外淨額 25.4／23.0／5.7（利息費用 11.3／24.9／33.9、利息收入 8.1／10.2／10.6、匯兌 19.5／26.8／−0.1）", "匯兌與金融資產評價不預測")
inp("tax_w", "有效稅率（第 4 季與 FY2027 起）", "%", 0.20, 0.25, 0.30, "Assumed", "2026 年前三季 26.7%（稅前 222.9 − 淨利 163.4，Derived）；FY2023–FY2025 為 31.4%／20.5%／28.6%（" + SAI + "）", "台灣營利事業所得稅率 20%；海外子公司與未分配盈餘稅使有效稅率較高")

sec("F. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.045, 0.055, 0.07, "Assumed", "FY2023–FY2025 為 7.4%／7.3%／7.6%（" + SAC + "）；FY2026 推算約 5.8%；營收放大後比率下降，新廠折舊使下限有支撐", "")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.04, 0.07, 0.12, "Assumed", "FY2023–FY2025 為 14.4%／10.3%／5.1%（" + SAC + "）；樹谷二期的金額未找到；德國新廠金額另列（J 節）", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.25, 0.35, 0.50, "Assumed",
    "2026-09-30：應收 402.7＋存貨 618.3 − 應付 175.0 ＝ 846.0 ÷ 年化營收（第 3 季 × 4）1,700 ＝ 49.8%（" + SAB + "，Derived）", "存貨隨營收增加較慢（2025 年底 624.8 → 2026-09-30 618.3），增量比率低於平均水準")
inp("pay", "配息率（當年股利 ÷ 前一年歸屬母公司淨利）", "%", 0.4, 0.6, 0.8, "Assumed", "FY2023–FY2025 每股股利 0.80／0.70／0.70 元 ÷ EPS 1.12／1.08／0.91 ＝ 71%／65%／77%（" + SAI + "，Derived）", "擴廠期間配息率可能下降；用於收支關卡與目標時點前的期間股利")

sec("G. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（2026-11-20 收盤）", "元", None, 85.699997, None, "Verified", YCL + "：1597.TW 2026-11-20 收盤 85.70", "未還原股利。2026-11-18 至 11-20 兩個交易日跌 17.6%，原因未查核")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通在外股數", "百萬股", None, 87.26, 89.2619, "Verified", SAS + "；" + SAB + "：87.26 百萬股",
    "高值 89.26＝股本 892.619 百萬元 ÷ 面額 10 元（" + WGB + "）；兩者差 2.0 百萬股為庫藏股（" + FR26 + "附註六（十三）：2,000 千股，用於轉讓員工）")
inp("sh_v", "評價日股數（稀釋）", "百萬股", None, "=sh_out+sh_dil", None, "Derived", "＝流通在外股數 ＋ 員工酬勞潛在股數", "無可轉債（資產負債表無公司債）")
inp("cash_v", "現金及約當現金＋短期投資（2026-09-30）", "百萬元", None, "=859.38+73.25", None, "Derived", SAB + "：現金 859.38、短期投資 73.25", "資料商統計頁現金 932.63（" + SAS + "）一致")
inp("debt_v", "有息借款（2026-09-30，不含租賃）", "百萬元", None, "=230+179.61+811.09", None, "Derived", SAB + "：短期借款 230、一年內到期長期借款 179.61、長期借款 811.09", "WACC 負債只計有息借款與融資租賃")
inp("lease_v", "租賃負債（2026-09-30）", "百萬元", None, "=4.7+83.25", None, "Derived", SAB + "：一年內 4.70、長期 83.25", "總債務 1,309（借款＋租賃）與資料商一致")
inp("inv_v", "長期投資帳面（2026-09-30）", "百萬元", None, 81.79, None, "Verified", SAB + "：長期投資 81.79", "")
inp("inv_k", "長期投資計入股權價值的比例", "x", 0.5, 1.0, 1.5, "Assumed", "以帳面計；公允價值未取得", "")
inp("mi_v", "非控制權益（帳面值，2026-09-30）", "百萬元", None, 0.0, None, "Derived", SAB + "、" + SAI + "：未列非控制權益，淨利＝歸屬母公司淨利，以 0 計", "本專案口徑：少數股東權益以帳面值扣除；若年報揭露非零則改值")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）占全年比例", "年", None, 0.25, None, "Derived", "資產負債表起點為 2026-09-30，第 4 季自由現金流以 FY2026 FCFF × 0.25 代", "")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", TWRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "台灣國家風險溢酬", "%", None, 0.0078, None, "Verified", DAMO, "")
inp("beta_1", "原始 β 來源一：直得 5 年 β（資料商）", "x", None, BETA_RAW1, None, "Verified", SAS + "：Beta (5Y) 0.99", "資料商計算，未調整")
inp("beta_2", "原始 β 來源二：線性傳動同業 5 年 β 中位數（5 家）", "x", None, "=MEDIAN(0.76,0.53,1.04,1.08,1.06)", None, "Derived",
    "THK 0.76、NSK 0.53、IKO 1.04、上銀 1.08（" + HWX + " Comps 頁 J 欄，經 physical_ai/thk 模型引述）；大銀微 1.06（physical_ai/hiwin_mikro In 頁 beta 列）", "資料日 2026-08～11，逾期，跨模型一致")
inp("beta", "β（兩來源各自 Blume 調整 0.67β＋0.33 後取中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*beta_1+0.33,0.67*beta_2+0.33)", "=E{r}+0.3", "Derived",
    "DCF 標準規格第 2 節：兩個來源的 Blume 調整後中位數", "敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=36.27/((230+285.59+815.94+230+179.61+811.09)/2)", None, "Derived",
    SAI + "：TTM 利息費用 36.27 ÷ 平均有息借款（2025 年底 1,331.5、2026-09-30 1,220.7；" + SAB + "）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens：±1pt 與「WACC 改為 9%」案例）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準為 0，只供敏感度使用", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,12,31))/365", None, "Derived", "2026-12-31 → 目標價時點", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：本專案統一口徑，缺直得與同業同期的歷史前瞻 P/E）", "第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("H. 同業前瞻 P/E（最新收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS，同口徑；Comparable 乘 FY2028 EPS）")
for k, lab, p, e, src in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, f"={p}/{e}", None, "Derived", f"2026-11-20 收盤 {p:,.2f}（{YCL}）÷ 模型情境 B EPS {e:,.3f}（{src}）",
        "分母為本專案模型值，不是賣方共識；會計準則不同（IFRS／日本基準／中國會計準則），只看量級；會計年度月份不同")
inp("pe_med", "同業前瞻 P/E 中位數（9 家；進 Comparable）", "x", round(min(PEV), 2), "=MEDIAN(" + ",".join(p[0] for p in PE_IN) + ")", round(max(PEV), 2), "Derived",
    "9 家中位數（同一收盤日）。未納入：大銀微（收盤檔停在 2026-11-20，不是同一天的股價，只列不計；納入時中位數相近）、哈默納科 6324（約 40 倍）、鳴志、綠的諧波（離群，市場給人形選擇權溢價）；IKO 6480 不在收盤檔（報價日未取得）",
    "低＝NSK、高＝Keyence（Derived）；子群（純展示）：線性傳動 4 家（上銀、大銀微、THK、NSK）見 Val 頁")
inp("fwd_vendor", "資料商前瞻 P/E 隱含 EPS（96.50 ÷ 41.24；2026-11-27 報價）", "元", None, "=96.5/41.24", None, "Derived", SAS, "只作對照，不進模型；年度基準未標示（推定為未來 12 個月）", "")

sec("J. v0.2 補充：11 月營收與德國新廠")
inp("nov_rev", "2026 年 11 月營收", "百萬元", None, 153.0, None, "Verified", "Win 投資「直得 2026 年 11 月營收 1.53 億元」（引公司月營收公告；月增 3.17%、年增 39.76%、累計 14.84 億元）https://winvest.tw/News/Detail/100562", "1–11 月 14.84 億元 − 1–10 月 13.31 億元 ＝ 1.53 億元（核對一致）")
inp("cxde_fy27", "德國新廠資本支出 FY2027（另加在資本支出比率之上）", "百萬元", 50, 100.0, 200, "Assumed", "MoneyDJ 2026-12-22「直得增產線性馬達，機器人關節模組拚測試放量」https://m.moneydj.com/news/techTrends/3a8de08f-222a-494e-83c3-d51184e2e6f5：德國廠 2027 年春季後動工、2028 年第 3 季完工，金額「2 億多元」（媒體轉述公司）", "總額取 2.4 億元（2 億多元的中間值，Assumed），FY2027 約四成、FY2028 約六成")
inp("cxde_fy28", "德國新廠資本支出 FY2028（另加在資本支出比率之上）", "百萬元", 70, 140.0, 200, "Assumed", "同上", "同上")

sec("I. 公司與媒體說法（只作 Recon 對照，不進公式）")
inp("cap_mo", "說法：現行人力下月產能上限（1.2–1.3 億元中值）", "百萬元", None, 125.0, None, "Interested-party", UAN + "：月產能上限約 1.2–1.3 億元", "只作對照，不進模型", MED)
inp("rec_rev", "歷史最高年營收（FY2021；公司稱 2027 年有機會創新高）", "百萬元", None, 1857.0, None, "Interested-party", SAI + "：FY2021 營收 1,857；" + UAN + "：明年營收有機會創新高", "只作對照，不進模型", MED)
inp("lm_h1", "說法：線性馬達占 2026 上半年營收", "%", None, 0.113, None, "Interested-party", UAN + "：上半年占 11.3%（去年同期 5.7%）", "只作對照，不進模型", MED)

sec("I. 第 3 季財務報告補列的評價調整")
inp("sh_dil", "員工酬勞潛在稀釋股數（2026 前三季）", "百萬股", None, 0.156, None, "Verified", FR26 + "附註六（二十四）：156 千股", "")
inp("pen_v", "淨確定福利負債（非流動；2026-09-30）", "百萬元", None, 6.64, None, "Verified", FR26 + "資產負債表：6.640", "DCF 標準規格：退休金缺口視為類債務，帳面全額扣除")


def build(path, ov=None, sens=None, rev=None, bid="{BID}", extra=None):
    ov = ov or {}; extra = extra or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額新台幣百萬元、股數百萬股、EPS 與股價為元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」或「未取得」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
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
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    FAM = [(f, lab) for f, (lab, _d, _r) in GTXT.items()] + [(f"hu_fy{str(y)[2:]}", f"全球人形機器人出貨 {y}（線 2b）") for y in range(2027, 2033)]
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；新台幣百萬元；IFRS 合併）。資料商轉錄年報，公司原文未直接讀取。公式只引用本頁（定義名稱 hist_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    HR = [("rev", "營收", "=B4+B5", "=C4+C5", "=D4+D5", "Derived", "營業成本＋毛利（" + SAI + "；資料商營收列取整為 1,075／1,037／1,138）"),
          ("cogs", "營業成本", 606.11, 612.42, 671.77, "Verified", SAI),
          ("gp", "營業毛利", 468.65, 424.16, 466.55, "Verified", SAI),
          ("opex", "營業費用", "=B5-B7", "=C5-C7", "=D5-D7", "Derived", "毛利 − 營業利益（推銷管理 274.5／253.0／274.4、研發 72.5／75.8／84.9；" + SAI + "）"),
          ("op", "營業利益", 117.58, 94.98, 105.51, "Verified", SAI),
          ("pbt", "稅前淨利", 142.98, 117.96, 111.2, "Verified", SAI),
          ("tax", "所得稅", 44.94, 24.14, 31.78, "Verified", SAI),
          ("nci", "非控制權益損益", 0, 0, 0, "Derived", SAI + "：淨利＝歸屬母公司淨利（未列非控制權益）"),
          ("ni", "歸屬母公司淨利", 98.04, 93.81, 79.42, "Verified", SAI),
          ("sh", "加權平均股數（百萬股）", "=B11/B13", "=C11/C13", "=D11/D13", "Derived", "淨利 ÷ 基本 EPS（資料商股數列取整為 87）"),
          ("eps", "基本 EPS（元）", 1.12, 1.08, 0.91, "Verified", SAI),
          ("da", "折舊攤銷", 79.58, 76.01, 86.87, "Verified", SAC),
          ("cx", "資本支出", 154.35, 107.0, 57.85, "Verified", SAC),
          ("dps", "每股現金股利（元）", 0.8, 0.7, 0.7, "Verified", SAI)]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(f"hist_{k}_fy23", f"Hist!$B${i}"); dn(f"hist_{k}_fy24", f"Hist!$C${i}"); dn(f"hist_{k}_fy25", f"Hist!$D${i}")
    H.column_dimensions["A"].width = 30

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益（新台幣百萬元；資料商轉錄季報）、2026 年月營收與產品別營收（財務報告附註）"
    QH = ["項目", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26", "標記", "來源", "來源誘因"]
    hdr(Q, 2, QH)
    qrows = [("營收", (253.36, 271.63, 279.74, 333.593, 334.402, 423.256, 424.939), "Verified", SAQ + "；" + WG),
             ("營業毛利", (112.56, 114.31, 110.14, 129.544, 139.658, 178.64, 170.438), "Verified", SAQ + "；" + WG),
             ("營業利益", (22.19, 31.76, 21.0, 30.564, 44.301, 76.602, 71.278), "Verified", SAQ + "；" + WG),
             ("稅前淨利", ("未取得", "未取得", "未取得", 43.893, 52.088, 100.288, 70.547), "Verified", WG + "（1Q25–3Q25 稅前淨利該頁未列）"),
             ("歸屬母公司淨利", (13.63, 1.12, 29.31, 35.363, 37.908, 75.351, 50.161), "Verified", SAQ + "；" + WG),
             ("基本 EPS（元）", (0.16, 0.01, 0.34, 0.41, 0.43, 0.86, 0.57), "Verified", SAQ + "；3Q26：" + SD)]
    for i, (lab, vals, tag, src) in enumerate(qrows, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate(vals):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 9, tag); Q.cell(i, 10, src)
    for i, (lab, num, den) in enumerate((("毛利率", 4, 3), ("營業利益率", 5, 3)), 9):
        Q.cell(i, 1, lab)
        for j in range(7):
            L = "BCDEFGH"[j]; Q.cell(i, 2 + j, f"={L}{num}/{L}{den}"); Q[f"{L}{i}"].number_format = "0.0%"
        Q.cell(i, 9, "Derived"); Q.cell(i, 10, "本頁相除")
    Q.cell(11, 1, "業外淨額（稅前淨利 − 營業利益）")
    for j in range(7):
        L = "BCDEFGH"[j]; Q.cell(11, 2 + j, f"={L}6-{L}5" if j >= 3 else "未取得")
    Q.cell(11, 9, "Derived"); Q.cell(11, 10, "本頁相減；業外明細未找到")
    hdr(Q, 13, ["2026 年月營收", "10 月", "1–10 月累計", "", "", "", "", "", "標記", "來源", "來源誘因"])
    Q.cell(14, 1, "營收（百萬元）"); Q.cell(14, 2, 148.0).font = BLUE; Q.cell(14, 3, 1331.0).font = BLUE
    Q.cell(14, 9, "Verified"); Q.cell(14, 10, WIN)
    Q.cell(15, 1, "年增率"); Q.cell(15, 2, 0.4231).font = BLUE; Q.cell(15, 3, 0.4642).font = BLUE
    Q["B15"].number_format = "0.0%"; Q["C15"].number_format = "0.0%"; Q.cell(15, 9, "Verified"); Q.cell(15, 10, "同上")
    Q.cell(16, 1, "檢查：前三季營收＋10 月營收 − 1–10 月累計（應為 0；億元取整差 < 1）"); Q.cell(16, 2, "=ROUND(ytd_rev+oct_rev-C14,0)"); Q.cell(16, 9, "Derived"); Q.cell(16, 10, "累計 13.31 億元為取整值")
    hdr(Q, 18, ["產品別營收（財務報告附註，百萬元）", "FY2025", "2026 前三季", "前三季 ÷ FY2025", "FY2026 占比（本模型）", "2026 第 3 季", "2025 第 3 季", "第 3 季年增率", "標記", "來源", "來源誘因"])
    for i, (k, n) in enumerate(SEG, 19):
        Q.cell(i, 1, n); Q.cell(i, 2, f"=p25_{k}"); Q.cell(i, 3, f"=ytd_{k}"); Q.cell(i, 4, f"=C{i}/B{i}")
        Q.cell(i, 5, f"=ytd_{k}/(ytd_mic+ytd_lg+ytd_lm)"); Q[f"D{i}"].number_format = "0.00"; Q[f"E{i}"].number_format = "0.0%"
        q3_ = {"mic": (222.464, 158.836), "lg": (141.24, 93.762), "lm": (61.185, 26.678)}[k]
        Q.cell(i, 6, q3_[0]).font = BLUE; Q.cell(i, 7, q3_[1]).font = BLUE; Q.cell(i, 8, f"=F{i}/G{i}-1"); Q[f"H{i}"].number_format = "0.0%"
        Q.cell(i, 9, "Verified"); Q.cell(i, 10, FR26 + "、" + FR25 + "附註六（十六）")
    Q.cell(22, 1, "檢查：產品別合計＋其他類 − 營收（應為 0；FY2025、2026 前三季）"); Q.cell(22, 2, "=ROUND(SUM(B19:B21)+0.644-hist_rev_fy25,1)"); Q.cell(22, 3, "=ROUND(SUM(C19:C21)+0.2-ytd_rev,1)")
    Q.cell(22, 9, "Derived"); Q.cell(22, 10, "本頁加總；其他類為 0.644 與 0.200 百萬元")
    Q.cell(23, 1, "註：法定財報為單一應報導部門（精密傳動元件），產品別取自財務報告附註的產品別收入；其他類（FY2025 0.644、2026 前三季 0.200 百萬元）未列。")
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：產品別營收（微型線性滑軌＝核心＋人形命題子列；大型線性滑軌；線性馬達相關）→ 標準損益表（IFRS）→ 現金流（新台幣百萬元；FY2023–FY2025 實績、FY2026＝前三季實績＋第 4 季推算、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["c_mcore", "c_mhum", "c_mic", "chk2", "c_lg", "c_lm", "hu", "huc", "rev", "chk1", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig",
            "da", "cx", "dwc", "fcff", "div", "fcfad", "pai"]
    LAB = ["微型線性滑軌：核心（半導體、光通訊與自動化設備）", "微型線性滑軌：人形機器人（命題子列；線 2b）", "營收：微型線性滑軌", "檢查：微型線性滑軌子列合計 − 分部（應為 0）",
           "營收：大型線性滑軌", "營收：線性馬達相關", "參考：全球人形機器人出貨（千台，線 2b）", "參考：每台人形微型線性元件價值（美元）",
           "營收（合併）", "檢查：產品別合計 − 營收（應為 0）", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用",
           "營業利益", "營業利益率", "業外淨額（稅前淨利 − 營業利益）", "稅前淨利", "所得稅", "稅後淨利（含非控制權益）",
           "非控制權益損益", "稅後淨利（歸屬母公司）", "淨利率", "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率",
           "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "現金股利", "自由現金流扣股利（收支關卡用）", "實體 AI 分部（人形命題子列）占營收"]
    SUMP = "(ytd_mic+ytd_lg+ytd_lm)"; SUM25 = "(p25_mic+p25_lg+p25_lm)"
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            NAS = "未取得"
            if y <= 2025:
                yy = f"fy{str(y)[2:]}"
                for k in ("rev", "cogs", "gp", "opex", "op", "pbt", "tax", "nci", "ni", "sh", "eps", "da", "cx"): w(k, f"=hist_{k}_{yy}")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("fin", f"={cell('pbt')}-{cell('op')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
                w("hu", NAS); w("huc", NAS); w("dwc", NAS); w("fcff", NAS); w("fcfad", NAS); w("div", f"=hist_dps_{yy}*{cell('sh')}")
                if y in (2024, 2025):
                    P24 = {"mic": 590.757, "lg": 360.545, "lm": 84.728}  # 2025 年度財務報告附註六（十六）的 2024 年度欄，百萬元
                    for k, _ in SEG: w(f"c_{k}", f"=hist_rev_fy25*p25_{k}/{SUM25}" if y == 2025 else f"=hist_rev_fy24*{P24[k]}/({P24['mic']}+{P24['lg']}+{P24['lm']})")
                    w("c_mhum", 0); w("c_mcore", f"={cell('c_mic')}-{cell('c_mhum')}")
                    w("chk2", f"=ROUND({cell('c_mcore')}+{cell('c_mhum')}-{cell('c_mic')},6)")
                    w("chk1", f"=ROUND({cell('c_mic')}+{cell('c_lg')}+{cell('c_lm')}-{cell('rev')},6)"); w("pai", f"={cell('c_mhum')}/{cell('rev')}")
                else:
                    for k in ("c_mcore", "c_mhum", "c_mic", "c_lg", "c_lm", "chk1", "chk2", "pai"): w(k, NAS)
                if y == 2023:
                    w("gr", "=hist_rev_fy23/1636-1"); w("nig", "=hist_ni_fy23/346.79-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
                continue
            if y == 2026:
                for k, _ in SEG: w(f"c_{k}", f"=rev_fy26*ytd_{k}/{SUMP}")
                w("c_mhum", 0); w("c_mcore", f"={cell('c_mic')}-{cell('c_mhum')}")
                w("hu", "—"); w("huc", "=huc_fy26")
                w("gp", f"=gm_fy26*{cell('rev')}"); w("opex", "=opex_fy26")
                w("fin", "=(ytd_pbt-ytd_op)+qtr4_nonop")
                w("tax", f"=(ytd_pbt-ytd_ni)+tax_w*({cell('pbt')}-ytd_pbt)"); w("nci", 0)
                w("sh", "=(ytd_ni/ytd_eps*3+sh_v)/4")
                w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("div", "=div_fy26")
            else:
                yy = str(y)[2:]
                fm = "gmic_fy27" if y == 2027 else "gmic_fy28" if y == 2028 else "gmic_lt"
                fl = "glg_fy27" if y == 2027 else "glg_fy28" if y == 2028 else "glg_lt"
                fn = "glm_fy27" if y == 2027 else "glm_fy28" if y == 2028 else "glm_lt"
                ramp = f"ramp_fy{yy}" if y <= 2029 else "1"
                w("hu", f"=hu_fy{yy}_{s}/1000"); w("huc", f"=huc_fy26*(1-huc_dec)^{y - 2026}")
                w("c_mcore", f"={prev('c_mcore')}*(1+{fm}_{s})")
                w("c_mhum", f"={cell('hu')}*1000*{cell('huc')}*hum_sh*{ramp}*hum_k*fx_usd/1000000")
                w("c_mic", f"={cell('c_mcore')}+{cell('c_mhum')}")
                w("c_lg", f"={prev('c_lg')}*(1+{fl}_{s})"); w("c_lm", f"={prev('c_lm')}*(1+{fn}_{s})")
                w("gp", f"=gm_{s}*{cell('rev')}")
                w("opex", f"=$F{R['opex']}*(1+opex_el*({cell('rev')}/$F{R['rev']}-1))")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", 0); w("sh", "=sh_v")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}" + (f"+cxde_fy{yy}" if y <= 2028 else ""))
                w("div", f"=pay*MAX(0,{prev('ni')})")
            w("chk2", f"=ROUND({cell('c_mcore')}+{cell('c_mhum')}-{cell('c_mic')},6)")
            w("rev", f"={cell('c_mic')}+{cell('c_lg')}+{cell('c_lm')}")
            w("chk1", f"=ROUND({cell('c_mic')}+{cell('c_lg')}+{cell('c_lm')}-{cell('rev')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("op", f"={cell('gp')}-{cell('opex')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("eps", f"={cell('ni')}/{cell('sh')}")
            w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("pai", f"={cell('c_mhum')}/{cell('rev')}")
        P.cell(R["c_mcore"], 2, "FY2026＝營收 × 前三季占比；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["c_mhum"], 2, "＝人形出貨 × 每台價值 × 份額 × 爬坡 × 匯率；FY2026＝0")
        P.cell(R["c_lg"], 2, "FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["c_lm"], 2, "FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["rev"], 2, "＝三個產品別合計")
        P.cell(R["gp"], 2, "FY2027 起＝情境毛利率 × 營收")
        P.cell(R["opex"], 2, "FY2027 起＝FY2026 ×(1＋彈性 × 營收相對 FY2026 增幅)")
        P.cell(R["tax"], 2, "FY2026＝前三季實績＋稅率 × 第 4 季稅前")
        P.cell(R["sh"], 2, "FY2026＝（前三季加權 × 3＋評價日股數）÷ 4")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；無股份基礎給付揭露")
        P.cell(R["div"], 2, "FY2027 起＝配息率 × 前一年淨利")
        P.cell(R["dwc"], 2, "＝比率 × 營收增量")
        for k in ("gr", "gm", "opm", "nim", "nig", "pai"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息借款＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與非營業資產＝現金 − 有息借款 − 租賃 − 淨確定福利負債 − 非控制權益（帳面）＋ 長期投資 × 計入比例"; D["B10"] = "=cash_v-debt_v-lease_v-pen_v-mi_v+inv_v*inv_k"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與非營業資產（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 尚待買回金額（無）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-PL!G{R['div']}/sh_v"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-PL!G{R['div']}/sh_v")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（權重見 In 頁「DCF 權重」）＋ Comparable（同業前瞻 P/E 中位數 × 情境 FY2028 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：對外不公開目標價"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 情境 FY2028 EPS", [f"=pe_med*MAX(0,PL!H{PR[s]['eps']})" for s in SC], "同業倍數＝最新收盤股價 ÷ FY2027 每股盈餘（未來 12 個月）；目標價是 12 個月後的價格，所以乘那時的未來 12 個月，也就是 FY2028")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "rel_k＝1.00（未調整：缺同期歷史相對倍數）")
    r_tps = vrow("各情境目標價（w_dcf × DCF ＋ (1 − w_dcf) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元）", f"=E{r_tps}", "對外不公開（台股）"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫一次工作表名
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0.0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 目標價時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 基本 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 基本 EPS")
    r_pe2 = one("現價 ÷ 情境 B FY2027 EPS，相對同業中位數的倍數", f"=B{r_pe1}/pe_med", "分子分母同口徑（皆為本專案模型 FY2027 EPS）；相對重估需要的倍數＝本值")
    r_pea = one("現價 ÷ 情境 A FY2027 EPS", f"=px/PL!G{PR['A']['eps']}", "分母：模型情境 A FY2027 基本 EPS")
    r_pe26 = one("現價 ÷ FY2026 EPS（前三季實績＋第 4 季推算）", f"=px/PL!F{PR['B']['eps']}", "FY2026 三情境相同")
    r_lin = one("線性傳動 4 家前瞻 P/E 中位數（上銀、大銀微、THK、NSK；純展示，不進加權）", "=MEDIAN(pe_hiwin,pe_mikro,pe_thk,pe_nsk)")
    r_pai = one("實體 AI 分部（人形命題子列）占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['pai']}")
    r_pai30 = one("實體 AI 分部（人形命題子列）占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['pai']}")
    r_mic = one("微型線性滑軌占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['c_mic']}/PL!G{PR['B']['rev']}")
    r_lm = one("線性馬達相關占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['c_lm']}/PL!G{PR['B']['rev']}")
    r_paiv = one("實體 AI 分部占加權目標價（人形子列歸零時加權目標價的降幅；建置時整本重算的快照）", extra.get("pai_val", 0), "Sens 頁 hum_k 低值案例")
    r_w9w = one("敏感度：WACC 改為 9% 時（整本重算快照）— WACC", extra.get("w9_wacc", 0), "以 wacc_adj 平移，其他輸入不變；Sens 頁同名案例")
    r_w9u = one("敏感度：WACC 改為 9% 時（整本重算快照）— 上檔空間", extra.get("w9_up", 0), "")
    r_w9r = one("敏感度：WACC 改為 9% 時（整本重算快照）— 估值評等", extra.get("w9_rt", "未計算"), "")
    r_g1 = one("檢查：收支關卡情境 B 合計 − PL 頁 FY2026–FY2030 五格相加（應為 0）", "=ROUND(C{0}-(PL!F{1}+PL!G{1}+PL!H{1}+PL!I{1}+PL!J{1}),6)".format(r_gate, PR["B"]["fcfad"]))
    r_o1 = one("對照（舊年度口徑）：同業前瞻 P/E 中位數 × FY2027 EPS（情境加權）", "=" + "+".join(f"w_{s}*pe_med*MAX(0,PL!G{PR[s]['eps']})" for s in SC), "v0.1 的算法，少算一年；只作對照")
    r_o2 = one("對照（舊年度口徑）：加權目標價的上檔", f"=(w_dcf*B{r_dcft}+(1-w_dcf)*B{r_o1}*rel_k)/px-1", "只作對照"); V[f"B{r_o2}"].number_format = "0.0%"; V[f"B{r_o1}"].number_format = "#,##0.0"
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_pai, r_pai30, r_mic, r_lm, r_paiv, r_w9w, r_w9u): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tp, r_dcft, r_cmpt): V[f"B{rr_}"].number_format = "#,##0.0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd1=r_pd1, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe2=r_pe2, pea=r_pea, pe26=r_pe26, lin=r_lin, gj=r_gj, wk=r_wk,
              pai=r_pai, pai30=r_pai30, mic=r_mic, lm=r_lm, paiv=r_paiv, w9w=r_w9w, w9u=r_w9u, w9r=r_w9r, vg=r_vg, o1=r_o1, o2=r_o2)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司說法、媒體與資料商對照；反解（整本重算）。公司未提供財務預測"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司、媒體或資料商", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 第 4 季營收 vs 第 3 季實績", "=qtr4_rev", "=Q!H3", "10 月 148、11 月 153 為實績，12 月取兩個月平均"),
          ("FY2027 月平均營收 vs 現行人力下月產能上限（媒體轉述）", f"=PL!G{B_['rev']}/12", "=cap_mo", "差為正＝需要招募人力與樹谷二期產能；公司計畫招募 50–100 人（Interested-party）"),
          ("FY2027 營收 vs 歷史最高年營收（FY2021；公司稱 2027 年有機會創新高）", f"=PL!G{B_['rev']}", "=rec_rev", "差為正＝模型情境 B 創新高"),
          ("FY2026 線性馬達占營收 vs 2026 上半年占比（媒體）", f"=PL!F{B_['c_lm']}/PL!F{B_['rev']}", "=lm_h1", "前三季 12.4%（財報狗整理）"),
          ("FY2027 EPS（模型 B）vs 資料商前瞻 P/E 隱含 EPS", f"=PL!G{B_['eps']}", "=fwd_vendor", "資料商值為 2026-11-27 報價 ÷ 前瞻 P/E；年度基準未標示，只作對照"),
          ("FY2026 EPS（模型）vs 資料商 TTM EPS（至 2026-09-30）", f"=PL!F{B_['eps']}", "=2.28", "TTM＝4Q25 0.41＋前三季 1.87"),
          ("FY2027 營業利益率（模型 B）vs 歷史高點 FY2021", f"=PL!G{B_['opm']}", "=483.38/1857", "FY2021 營業利益 483.38 ÷ 營收 1,857（" + SAI.split("（")[0] + "）"),
          ("FY2027 毛利率（模型 B）vs 2026 年第 3 季", f"=PL!G{B_['gm']}", "=Q!H9", "第 3 季 40.11%")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置程式以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "上檔空間"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs["up"])
            for L in "EGI": SE[f"{L}{sr}"].number_format = "0.0%"
            SE[f"D{sr}"].number_format = "#,##0.0"; SE[f"F{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數 rel_k 基準即為 1.00（未調整）。線 2b 人形出貨 hu_fy27～hu_fy32 的 B 列不另設區間（線模型低／高已作情境 C／A）。sh_out 高值、hum_k 低值、ronic_sp 高值為單邊案例。「WACC 改為 9%」案例以 wacc_adj 平移到 9.00%，其他輸入不變。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 2b 人形機器人線模型成品「下游取數」頁；線 6 共用零組件線模型沒有線性滑軌市場變數）；與線模型不一致的自設值標明理由，不靜默改口徑"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = [("全球人形機器人出貨 2027–2032（低／基準／高）", "2b", "2030：20 萬／50 萬／89 萬台", "台", "全球、含小型機", L2B + " 下游取數!C35:E40（SHIP_2027～SHIP_2032）", "Derived", "In hu_fy27_*～hu_fy32_* → PL 人形命題子列", "一致（照取；低／基準／高＝情境 C／B／A）"),
           ("全尺寸人形每台 BOM 2026、2030（基準）", "2b", "53,598 → 27,075 美元（年降 15.7%）", "美元/台", "全尺寸、硬體", L2B + " 下游取數!D6、D139（HUM_BOM_2026、HUM_BOM_2030）", "Derived", "In huc_dec（每台微型線性元件價值年降幅）", "一致（取 BOM 降速；假設元件與整機同速下降）"),
           ("每台人形微型線性元件價值 2026", "2b", "600 美元（200–1,400）", "美元/台", "全球平均（含小型機）", "本模型 In huc_fy26", "Assumed", "PL 人形命題子列", "不一致（自設）：線 2b 沒有微型滑軌單價與用量；以上銀模型的 BOM 占比 2% 推估並取較低值"),
           ("直得在人形微型線性元件的份額", "2b", "2%（0.5%–6%）", "%", "全球", "本模型 In hum_sh", "Assumed", "PL 人形命題子列", "自設：線模型無份額；公司未揭露人形客戶"),
           ("線性滑軌、滾珠螺桿市場（五線歸因）", "6", "未使用", "—", "線 6 只有滾珠絲杠需求量（主要來自 EMB），無線性滑軌市場", "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx 下游取數!B23:D23；份額!F12（未取得）", "—", "未進公式", "未使用：直得營收主要來自半導體與光通訊設備，不在五線歸因口徑"),
           ("半導體與光通訊（CPO）設備需求", "—", "未納入任何線", "—", "線模型不涵蓋", "地圖 positions.csv：實體 AI 營收曝險判為「中」", "—", "PL 三個產品別核心成長（Assumed）", "不一致（自設）：以公司訂單與媒體說法自設成長；結論主要靠此項"),
           ("全球工業機器人裝機（線 2a）", "2a", "只作依據", "台", "IFR 口徑", "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx 下游取數 IR.inst.global.*", "Derived", "未進公式", "未使用：直得未揭露機器人與自動化客戶占比（分不出來）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    n0 = 3 + len(rec) + 1
    RE.cell(n0, 1, "多角化揭露（補充工作單第 5 點）").font = BOLD
    RE.cell(n0 + 1, 1, f'="實體 AI 分部（五線歸因：人形機器人微型線性元件，命題子列）占合併營收：FY2026 0%（公司未揭露人形訂單）、FY2027 情境 B "&TEXT(Val!B{r_pai},"0.0%")&"、FY2030 情境 B "&TEXT(Val!B{r_pai30},"0.0%")&"；不到一半，照建整家模型。"')
    RE.cell(n0 + 2, 1, f'="實體 AI 分部占估值：把人形子列歸零時，加權目標價下降 "&TEXT(Val!B{r_paiv},"0.0%")&"（整本重算快照；費用不隨之調整，為上界）。"')
    RE.cell(n0 + 3, 1, f'="評等主要由半導體、光通訊與自動化設備帶動的微型線性滑軌與線性馬達決定：微型線性滑軌占 FY2027 合併營收 "&TEXT(Val!B{r_mic},"0.0%")&"、線性馬達相關 "&TEXT(Val!B{r_lm},"0.0%")&"（情境 B）；其成長、毛利率與同業倍數是敏感度最大的輸入。"')
    RE.cell(n0 + 4, 1, "公司自製的微型六軸手臂與半導體無塵室人形機器人（整機）：營收未揭露，含在線性馬達相關之內以一般成長處理，不另建命題模組。直得的線性滑軌也用於工業機器人與自動化設備，但客戶別占比未揭露，分不出來。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("半導體與光通訊設備資本支出循環反轉", "是（產品別年增情境 C）", "2023 年營收 −34%（2022 年高點後）為前例", "月營收年增率、主要設備客戶資本支出"),
             ("人力與產能限制，訂單無法轉成營收", "部分（FY2027 年增區間）", "現行人力下月產能上限約 1.2–1.3 億元，10、11 月已 1.48、1.53 億元；新設備 2027 年第 1 季前到位、第 2 季起增產（MoneyDJ 2026-12-22）", "月營收、招募進度、樹谷二期投產"),
             ("新廠（樹谷二期、德國）折舊與開辦成本壓縮毛利率", "是（毛利率情境 C 37%）", "德國廠約 2 億多元（MoneyDJ 2026-12-22）；樹谷二期金額未找到", "季毛利率、資本支出公告"),
             ("營運資金與擴廠吃現金、借款增加", "是（營運資金比率、資本支出比率、收支關卡）", "淨負債 2026-09-30 約 3.8 億元", "營運現金流、借款餘額"),
             ("CPO 與 AI 資料中心設備訂單集中、遞延", "部分（線性馬達年增區間）", "客戶名單未找到；媒體稱已進入大型晶圓代工與雲端業者供應鏈", "線性馬達營收占比、法說會訂單說法"),
             ("人形機器人微型線性元件未獲採用", "是（hum_k 歸零案例）", "公司未揭露人形客戶；命題子列占營收小", "人形整機拆解、公司訂單揭露"),
             ("股價波動（2026-11-18～20 兩日跌 17.6%）", "否", "原因未找到（未查核）", "公告、法人買賣"),
             ("匯率（美元、歐元、人民幣）", "否", "FY2024 匯兌利益 26.8、FY2025 −0.1；未預測", "季報匯兌損益")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAQ, WG, WGB, SAB, SAC, SAS, WIN, SD, FUG, UAN, YCL, TWRF, DAMO, L2B + "（下游取數）", HWX + "（In、Comps 頁）",
                            "physical_ai/hiwin_mikro、thk、nsk、yaskawa、inovance、fanuc、smc、keyence、nabtesco 成品與 README（同業 FY2027 EPS）",
                            "physical_ai/map/profiles/1597.md（公司背景；數字另行查證）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"直得科技 Chieftek Precision（1597.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（第 3 季財報與法說會 2026-11-05、11 月營收公告）；成品日 2026-12-30；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.0")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：直得是台灣的微型線性滑軌與線性馬達廠，營收九成以上來自半導體檢測、先進封裝、光通訊（CPO）與自動化設備用的精密傳動元件，人形機器人微型線性元件尚無營收；股價由這波設備訂單能多快轉成營收（受人力與產能限制）、毛利率能否維持四成決定"
    RD["A4"] = (f'="在 FY2027 微型線性滑軌情境 B 年增 "&TEXT(gmic_fy27_B,"0%")&"、線性馬達年增 "&TEXT(glm_fy27_B,"0%")&"、FY2027 起毛利率 "&TEXT(gm_B,"0.0%")&"、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.0")&" 元（DCF "&TEXT(Val!B{r_dcft},"0.0")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}&"（台股：對外不公開目標價）"')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：月營收年增率連三個月低於兩成；季毛利率跌破 37%；公司稱在手訂單能見度縮短或人力缺口擴大；線性馬達占營收回落到一成以下"
    RD["A7"] = "範圍：IFRS 合併；法定財報為單一應報導部門，產品別取自財務報告附註；不讀 Siliconomics／Tokenomics／Wattonomics（算力線）；自用 AI 讀法等規格條文不適用。HTML 展示層見 dist/ 同名 .html（不放目標價）"
    RD["A8"] = (f'="命題回覆：問：這波設備訂單能否支持現價？答：情境 B 的 FY2027 營收 "&TEXT(PL!G{B_["rev"]},"#,##0")&" 百萬元（年增 "&TEXT(PL!G{B_["gr"]},"0%")&"）、營業利益率 "&TEXT(PL!G{B_["opm"]},"0.0%")&"、EPS "&TEXT(PL!G{B_["eps"]},"0.00")&" 元，現價為其 "&TEXT(Val!B{r_pe1},"0.0")&" 倍，同業中位數 "&TEXT(pe_med,"0.0")&" 倍；即使用情境 A 的 FY2027 EPS，現價仍為其 "&TEXT(Val!B{r_pea},"0.0")&" 倍。上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"。問：人形機器人有多重要？答：人形子列占 FY2030 營收 "&TEXT(Val!B{r_pai30},"0.0%")&"，歸零時加權價值降 "&TEXT(Val!B{r_paiv},"0.0%")&"，結論不靠人形（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="多角化揭露：實體 AI 分部（人形機器人微型線性元件，命題子列）占 FY2026 合併營收 0%（公司未揭露）、FY2030 情境 B "&TEXT(Val!B{r_pai30},"0.0%")&"，占加權目標價約 "&TEXT(Val!B{r_paiv},"0.0%")&"（子列歸零時的降幅）；評等主要由半導體與光通訊設備帶動的微型線性滑軌（占 FY2027 營收 "&TEXT(Val!B{r_mic},"0.0%")&"）與線性馬達決定。"')
    RD["A10"] = (f'="獲利：2026 年前三季 EPS "&TEXT(ytd_eps,"0.00")&" 元（去年同期 0.50 元），第 3 季營業利益率 "&TEXT(Q!H10,"0.0%")&"、毛利率 "&TEXT(Q!H9,"0.0%")&"；FY2026 EPS 推算 "&TEXT(PL!F{B_["eps"]},"0.00")&" 元，現價為其 "&TEXT(Val!B{r_pe26},"0.0")&" 倍。"')
    RD["A11"] = (f'="WACC 改為 9% 時（整本重算，其他輸入不變）：上檔空間 "&TEXT(Val!B{r_w9u},"+0.0%;-0.0%")&"、估值評等 "&Val!B{r_w9r}&"（基準 WACC "&TEXT(wacc,"0.00%")&"）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_chieftek")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 12):
        chunk = srcs[i:i + 12]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_chieftek"]); continue
        else:
            raise RuntimeError("soffice 逾時兩次")
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             wacc=wb["DCF"]["B7"].value, pe=next(r_[4].value for r_ in wb["In"].iter_rows() if r_[0].value == "pe_med"))
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="ck_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

CASES = [  # (鍵, 驅動白話)
    ("qtr4_k", "12 月營收相對 10、11 月平均"), ("qtr4_gm", "第 4 季毛利率"), ("qtr4_opex", "第 4 季營業費用率"), ("qtr4_nonop", "第 4 季業外淨額"), ("capex_fy26", "FY2026 資本支出"),
    ("huc_fy26", "每台人形微型線性元件價值"), ("huc_dec", "每台價值年降幅"), ("hum_sh", "直得人形微型線性元件份額"), ("hum_k", "人形子列歸零（實體 AI 分部占估值）"),
    ("gmic_fy27_B", "微型線性滑軌年增 FY2027（情境 B）"), ("gmic_fy28_B", "微型線性滑軌年增 FY2028（情境 B）"), ("gmic_lt_B", "微型線性滑軌年增 FY2029–32（情境 B）"),
    ("glg_fy27_B", "大型線性滑軌年增 FY2027（情境 B）"), ("glg_fy28_B", "大型線性滑軌年增 FY2028（情境 B）"), ("glg_lt_B", "大型線性滑軌年增 FY2029–32（情境 B）"),
    ("glm_fy27_B", "線性馬達年增 FY2027（情境 B）"), ("glm_fy28_B", "線性馬達年增 FY2028（情境 B）"), ("glm_lt_B", "線性馬達年增 FY2029–32（情境 B）"),
    ("gm_B", "FY2027 起毛利率（情境 B）"), ("opex_el", "營業費用彈性"), ("nonop", "業外淨額（FY2027 起）"), ("tax_w", "有效稅率"),
    ("fc_da", "折舊 ÷ 營收"), ("fc_cx", "資本支出 ÷ 營收"), ("cxde_fy27", "德國新廠資本支出 FY2027"), ("cxde_fy28", "德國新廠資本支出 FY2028"), ("fc_wc", "營運資金 ÷ 營收增量"), ("pay", "配息率"),
    ("sh_out", "股數（股本 ÷ 面額，不扣庫藏股）"), ("inv_k", "長期投資計入比例"),
    ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"), ("pe_med", "同業前瞻 P/E 中位數")]


def solve_batch(key, lo, hi, targets, n1=9, n2=5):
    """格點批次重算 → 對每個目標上檔找相鄰兩點，再以細格點精修一次並線性內插。"""
    xs = [lo + (hi - lo) * i / (n1 - 1) for i in range(n1)]
    res = run_cases([(f"g{i}", {key: x}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = [a + (b_ - a) * i / (n2 - 1) for i in range(n2)]; r2 = run_cases([(f"f{i}", {key: x}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(n2)]
        j = next(i for i in range(n2 - 1) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def scan_formulas(path):
    """交付前掃描：公式不得出現 `:<工作表名>數字`（補充 7 的錯誤寫法）。"""
    wb = openpyxl.load_workbook(path); bad = []
    pat = re.compile(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\b")
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and pat.search(c.value): bad.append(f"{ws.title}!{c.coordinate}")
    return bad


def main():
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    w9adj = 0.09 - base["wacc"]
    r9 = run_cases([("w9", {"wacc_adj": w9adj})])["w9"]; print("WACC 9%", r9)
    px0 = base["tp"] / (1 + base["up"])   # 換價後的現價（v0.1 誤用 2026-11-20 錨點價算替代法上檔）
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    cases.append(dict(drv="WACC 改為 9%（其他輸入不變）", set=f"wacc_adj＝{w9adj:+.4f}（WACC＝9.00%）", key="wacc_adj", **r9))
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), wacc=base["wacc"]))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 1), c["rt"])
    pai_val = 1 - res["hum_k_lo"]["tp"] / base["tp"]
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("gmic_fy27_B", in_val("gmic_fy27_B", "base"), -0.4, 3.6, "情境 B 的 FY2027 微型線性滑軌（核心）營收年增（其他不變，整本重算；情境 A／C 不動；之後年度在此基礎上成長）"),
                                    ("gm_B", in_val("gm_B", "base"), 0.25, 0.73, "情境 B 的 FY2027 起毛利率（情境 A／C 不動）"),
                                    ("pe_med", base["pe"], 0.0, 120.0, "同業前瞻 P/E 中位數（Comparable；三情境同動，DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None or (tgt != 0.0 and tgt is None): continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:g}～{hi_:g} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    bid = f"chieftek-{VER}-{fingerprint()}"
    sens = dict(build_id=bid, base=base, cases=cases, fp=fingerprint(), pai_val=pai_val, w9=dict(wacc=0.09, adj=w9adj, up=r9["up"], rt=r9["rt"]))
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="ckf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    VR, PR, DR = build(raw, {}, sens, revs, bid, dict(pai_val=pai_val, w9_wacc=0.09, w9_up=r9["up"], w9_rt=r9["rt"]))
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    OUT = os.path.join(dist, NAME)
    shutil.copy(out, OUT); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    # 補充 7：收支關卡公式結尾不得是工作表名接數字，且數值＝PL 頁 FY2026–FY2030 五格相加
    wbf = openpyxl.load_workbook(OUT); gate_chk = []
    for j, s in enumerate(SC):
        f = wbf["Val"].cell(VR["gate"], 2 + j).value
        five = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ"); got = wbv["Val"].cell(VR["gate"], 2 + j).value
        ok = bool(re.search(r"PL!F\d+:J\d+\)$", f)) and abs(five - got) < 1e-6
        gate_chk.append((s, f, got, five, ok)); print("收支關卡公式", s, f, round(got, 3), round(five, 3), "符合" if ok else "不符")
    assert all(g[4] for g in gate_chk)
    nn, bad = scan_names(OUT); print("具名儲存格", nn, "不合規", bad); assert not bad
    fbad = scan_formulas(OUT); print("跨頁範圍公式錯誤寫法", fbad); assert not fbad
    json.dump(dict(company="chieftek", ticker="1597.TW", model_sheet="PL",
                   official_segments=[dict(name=n, label=f"營收：{n}", period="FY2025（財務報告附註產品別）", value=v, unit="百萬元", source=FR25 + "附註六（十六）")
                                      for n, v in (("微型線性滑軌", 676.031), ("大型線性滑軌", 377.625), ("線性馬達相關", 84.016))],
                   sublines=[dict(parent="營收：微型線性滑軌", labels=["微型線性滑軌：核心（半導體、光通訊與自動化設備）", "微型線性滑軌：人形機器人（命題子列；線 2b）"])],
                   check_labels=["檢查：產品別合計 − 營收（應為 0）", "檢查：微型線性滑軌子列合計 − 分部（應為 0）"],
                   note="法定財報為單一應報導部門；本檔以財務報告附註的三大產品線（微型線性滑軌、大型線性滑軌、線性馬達相關）當營收分部，FY2025 金額取自年度財務報告（另有其他 0.644 百萬元）。PL 頁有產品別與子列兩條核對列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    checks = []
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE],
                ["physical_ai/chieftek/gen_html_json.py", OUT], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", OUT[:-5] + ".html", "--xlsx", OUT]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, capture_output=True, text=True)
        last = (p.stdout.strip().splitlines() or p.stderr.strip().splitlines() or [""])[-1]
        last = last.replace(ROOT + "/", "")
        if p.returncode and not last: last = (p.stdout + p.stderr).strip()[-300:]
        checks.append((os.path.basename(cmd[0]), p.returncode, last)); print(os.path.basename(cmd[0]), "結束碼", p.returncode, "|", p.stdout.strip()[-600:], p.stderr.strip()[-300:])
    tpleak, tpcoin = html_tp_scan(OUT, VR)
    write_readme(OUT, VR, PR, DR, bid, sens, revs, checks, nn, gate_chk, tpleak, tpcoin)
    if any(c[1] for c in checks) or tpleak: sys.exit(1)


def html_tp_scan(OUT, VR):
    """HTML 不得出現任何目標價數字（加權、DCF、Comparable、各情境）。可見文字以一位與兩位小數格式比對（後接 % 者為百分比，不算）；
    另列 data-v 屬性的巧合相同值（指向的儲存格不是目標價格，gen_html_json.py 的 FORBID 已保證），只報告不判失敗。"""
    html = OUT[:-5] + ".html"
    if not os.path.exists(html): return ["HTML 不存在"], []
    raw = open(html, encoding="utf-8").read()
    txt = re.sub(r"<[^>]+>", " ", raw)
    wb = openpyxl.load_workbook(OUT, data_only=True); V = wb["Val"]
    vals = [V[f"B{VR[k]}"].value for k in ("tp", "dcf", "cmp")] + [V[f"{c}{VR[k]}"].value for k in ("dcfr", "cu", "ca", "tps") for c in "BCDE"]
    hits, coin = [], []
    for v in vals:
        if not isinstance(v, (int, float)) or v == 0: continue
        for s_ in {f"{v:,.1f}", f"{v:.1f}", f"{v:,.2f}", f"{v:.2f}"}:
            if re.search(r"(?<![\d.])" + re.escape(s_) + r"(?![\d%])", txt): hits.append(s_)
            for m in re.finditer(r'data-ref="([^"]+)" data-v="(-?' + re.escape(s_) + r'[^"]*)"', raw):
                coin.append(f"{s_}＝{m.group(1)}（{m.group(2)[:8]}）")
            for m in re.finditer(r'data-ref="([^"]+)"[^>]*>[−-]?' + re.escape(s_) + r'%', raw):
                coin.append(f"{s_}%＝{m.group(1)}")
    print("HTML 目標價數字掃描：可見文字命中", sorted(set(hits)) or "0 筆", "；巧合同值（非目標價格）", sorted(set(coin)))
    return sorted(set(hits)), sorted(set(coin))


def write_readme(path, VR, PR, DR, bid, sens, revs, checks, nn, gate_chk, tpleak, tpcoin):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f1 = lambda x: f"{x:,.1f}"; pc = lambda x: f"{x*100:+.1f}%"; p1 = lambda x: f"{x*100:.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f1(g(chr(66+i)+str(VR['dcfr'])))} | {f1(g(chr(66+i)+str(VR['cu'])))} | {f1(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    nflip = sum(1 for c in sens["cases"] if c["rt"] != sens["base"]["rt"])
    YS = range(2023, 2033)
    rows = "\n".join(f"| {P.cell(PR['B'][k], 1).value} | {yr('B', k)} |" for k in ("c_mcore", "c_mhum", "c_mic", "c_lg", "c_lm"))
    tvs = wb["DCF"][f"B{DR['B']['tvs']}"].value
    chk = "\n".join(f"  - `{n}`：{'通過' if rc == 0 else '未通過（結束碼 ' + str(rc) + '）'}｜{last}" for n, rc, last in checks)
    gt = "；".join(f"情境 {s} {got:,.1f}（五格相加 {five:,.1f}）" for s, f, got, five, ok in gate_chk)
    w9 = sens["w9"]
    txt = f"""# physical_ai/chieftek — 直得科技 Chieftek Precision（1597.TW）個股模型 {VER}

<!-- 本檔由 build_chieftek.py 依成品重算值產生；數字不手寫。 -->

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

> 亞太掛牌（台股）。網站與 HTML 展示層不公開本檔目標價；本 README 與 xlsx 為內部檔。

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：公司未提供財務預測、人形機器人無營收揭露；相關輸入給區間並標 Assumed／Derived，結論只在證據邊界內成立。

**多角化揭露（先看這裡）：** {RD['A9'].value.split('：', 1)[1]} 實體 AI 分部占營收不到一半，仍照建整家模型（補充工作單第 5 點）。直得的滑軌也用在工業機器人與自動化設備，但客戶別占比未揭露，分不出來。

**沒有做與缺口：**
1. **損益與資產負債取自資料商轉錄**：產品別營收、庫藏股、員工酬勞稀釋與淨確定福利負債已改用公司財務報告附註；季度損益仍為資料商轉錄。
2. **資本支出**：德國新廠約 2 億多元、2028 年第 3 季完工（媒體轉述），v0.2 另列 FY2027 {inv('cxde_fy27'):.0f}、FY2028 {inv('cxde_fy28'):.0f} 百萬元；樹谷二期金額未找到，其餘資本支出仍以占營收比率假設（區間 4%–12%）。
3. **人形機器人**：公司未揭露人形客戶、訂單或份額；命題子列（線 2b 出貨 × 每台價值 × 份額）全為 Assumed／Derived。公司自製的無塵室人形機器人（整機）未建模。
4. 股數 87.26 與股本 89.26 百萬股差 2.0 為庫藏股（財務報告附註，用於轉讓員工）；非控制權益資料商未列，以帳面 0 扣除。
5. 賣方共識 EPS、賣方目標價未找到（資料商頁面無）；IKO 不在收盤檔，未納入同業。
6. 未建季度模型與反向 DCF 頁（以整本重算反解代替）。v0.2 由沒有參與 v0.1 的代理檢查。
7. 大銀微（4576）的收盤檔停在 2026-11-20，v0.2 只列不計入同業中位數；共用收盤檔更新後可放回。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{RD['A10'].value}

**讀法：** 現價是模型情境 B 的 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍，為同業中位數（{inv('pe_med'):.1f} 倍）的 {g(f"B{VR['pe2']}"):.2f} 倍；用情境 A 的 EPS 也有 {g(f"B{VR['pea']}"):.1f} 倍。線性傳動 4 家子群中位數 {g(f"B{VR['lin']}"):.1f} 倍（純展示）。情境 B 終值占 EV {tvs:.0%}。結論主要建立在 Assumed 的產品別年增（FY2027、FY2028）、毛利率、營業費用彈性，以及 Derived 的同業 P/E 上；歷史財務與前三季實績為 Verified（資料商轉錄）。線 2b 人形出貨（Derived）只影響人形子列，不是承重項。

**評等穩健性（高不確定性原則第三節第 3 項）：** 單一輸入取區間兩端、只看單一情境、WACC 9% 與終值替代法的 {len(sens['cases'])} 個案例中，有 {nflip} 個改變評等；全部案例出現的評等：{'、'.join(rts)}。

## 估值（評價日 2026-12-31；目標時點＝股價基準日後 12 個月）
| 情境 | DCF（推到目標時點） | Comparable（P/E × FY2028 EPS） | 情境目標價 | 收支關卡（FY2026–FY2030 FCF 扣股利，百萬元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f1(tp)} 元**（DCF {f1(dcf)}、Comparable {f1(cmp_)}），現價 {inv('px'):.1f}（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。賣方目標價未找到。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（同業 9 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境 FY2028 EPS）。相對倍數係數 1.00（本專案統一口徑：缺同期歷史倍數）。WACC 負債只計有息借款與租賃；β 為直得 5 年 β（0.99）與線性傳動同業中位數（1.04）各自 Blume 調整後的中位數 {inv('beta'):.3f}。少數股東權益以帳面值扣除（資料商未列，0）。

| 敏感度：WACC 改為 9% | WACC | 上檔空間 | 估值評等 |
|---|---|---|---|
| 基準 | {g(f"B{VR['wk']}").split('／')[0]} | {pc(up)} | {g(f"B{VR['rt']}")} |
| WACC 改為 9%（整本重算，其他輸入不變） | 9.00% | {pc(w9['up'])} | {w9['rt']} |

- **Comparable 取用年度 FY2028（v0.2 起）。** 同業倍數＝最新收盤股價 ÷ FY2027 每股盈餘（未來 12 個月）；目標價是 12 個月後的價格，所以乘那時的未來 12 個月，也就是 FY2028。改用 v0.1 的 FY2027 口徑，同業比較為 {f1(g(f"B{VR['o1']}"))} 元、加權上檔 {pc(g(f"B{VR['o2']}"))}。同業倍數口徑：最新收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS（上銀 {inv('pe_hiwin'):.1f}、大銀微 {inv('pe_mikro'):.1f}、THK {inv('pe_thk'):.1f}、NSK {inv('pe_nsk'):.1f}、安川 {inv('pe_yask'):.1f}、匯川 {inv('pe_inov'):.1f}、Fanuc {inv('pe_fanuc'):.1f}、SMC {inv('pe_smc'):.1f}、Keyence {inv('pe_keyence'):.1f}、Nabtesco {inv('pe_nab'):.1f}；出處見 In 頁 H 節）。
- 收支關卡三情境公式為 `SUM(PL!F:J)` 單一工作表前綴寫法（補充 7），數值核對：{gt}。情境 B 合計 {g(f"B{VR['vg']}"):,.0f} 百萬元。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績＋第 4 季推算、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
{rows}
| 營收（合併） | {yr('B','rev')} |
| 營收年增率 | {yr('B','gr','{:.1%}')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:.2f}')} |
| FCFF | {yr('B','fcff')} |

- FY2023 產品別未取得。FY2024、FY2025 產品別取自 2025 年度財務報告附註，其他類（0.551、0.644 百萬元）按比例併入三項。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- FY2026：前三季實績＋第 4 季營收＝10 月 {inv('oct_rev'):.0f}＋11 月 {inv('nov_rev'):.0f} 百萬元實績＋12 月（兩個月平均 × {inv('qtr4_k'):.2f}，區間 0.85–1.15）、第 4 季毛利率 {p1(inv('qtr4_gm'))}、費用率 {p1(inv('qtr4_opex'))}；產品別按前三季占比。
- 產品別年增（A／B／C）：微型線性滑軌 FY2027 {inv('gmic_fy27_A'):.0%}／{inv('gmic_fy27_B'):.0%}／{inv('gmic_fy27_C'):.0%}、FY2028 {inv('gmic_fy28_A'):.0%}／{inv('gmic_fy28_B'):.0%}／{inv('gmic_fy28_C'):.0%}、FY2029–32 {inv('gmic_lt_A'):.0%}／{inv('gmic_lt_B'):.0%}／{inv('gmic_lt_C'):.0%}；大型線性滑軌 FY2027 {inv('glg_fy27_A'):.0%}／{inv('glg_fy27_B'):.0%}／{inv('glg_fy27_C'):.0%}；線性馬達 FY2027 {inv('glm_fy27_A'):.0%}／{inv('glm_fy27_B'):.0%}／{inv('glm_fy27_C'):.0%}、FY2028 {inv('glm_fy28_A'):.0%}／{inv('glm_fy28_B'):.0%}／{inv('glm_fy28_C'):.0%}。依據：在手訂單能見度到 2026 年底、部分到 2027 年第 2 季，公司稱 2027 年營收有機會創新高（媒體轉述，Interested-party）；10、11 月營收年增 42%、40%（Verified）；FY2027 情境 B 營收是第 4 季年化的 {P[f"G{PR['B']['rev']}"].value / (4 * inv('qtr4_rev')):.2f} 倍。有效獨立路徑 1 條（公司說法），月營收為方向佐證；人力與產能是認列速度的限制。
- 人形子列：線 2b 出貨（情境 A／B／C＝高／基準／低）× 每台微型線性元件 {inv('huc_fy26'):.0f} 美元（年降 {p1(inv('huc_dec'))}）× 份額 {p1(inv('hum_sh'))} × 爬坡（2027 25% → 2030 100%）。
- 毛利率 FY2027 起 {p1(inv('gm_A'))}／{p1(inv('gm_B'))}／{p1(inv('gm_C'))}；營業費用彈性 {inv('opex_el'):.2f}；業外 {inv('nonop'):.0f}；稅率 {inv('tax_w'):.0%}。
- 現金流：折舊 {p1(inv('fc_da'))}、資本支出 {p1(inv('fc_cx'))}（占營收；另加德國新廠 FY2027–28 共 {inv('cxde_fy27') + inv('cxde_fy28'):.0f} 百萬元）、營運資金 {inv('fc_wc'):.0%} × 營收增量；配息率 {inv('pay'):.0%}。
- 折現：rf 1.98%（逾期）、β {inv('beta'):.3f}、ERP 5%、CRP 0.78%、kd {p1(inv('kd'))}、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):.2f} 百萬股；淨現金與非營業資產 {wb['DCF']['B10'].value:,.0f} 百萬元（現金 {inv('cash_v'):,.0f} − 有息借款 {inv('debt_v'):,.0f} − 租賃 {inv('lease_v'):,.0f} − 淨確定福利負債 {inv('pen_v'):,.0f} − 非控制權益 0 ＋ 長期投資 {inv('inv_v'):,.0f}；2026-09-30）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| FY2027–28 產品別年增（gmic、glg、glm） | 月營收年增率；法說會在手訂單與產能說法；線性馬達占營收 |
| FY2027 起毛利率（gm） | 季毛利率（2026 年第 3 季 40.11%） |
| 營業費用彈性（opex_el） | 季營業費用率（2026 年第 3 季 23.3%） |
| 同業 P/E（pe_med） | 同業前瞻 P/E 換算到同一日期後的中位數（目前 9 家） |
| 資本支出比率（fc_cx） | 樹谷二期與德國廠投資公告 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f1(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁。距最近級距邊界 {g(f"B{VR['dist']}"):.1f} 個百分點；翻轉目標價（升一級／降一級）{g(f"B{VR['bnd']}")} 元。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 2b（人形機器人）：全球人形出貨 2027–2032 低／基準／高（下游取數 C35:E40）→ hu_fy27～hu_fy32 的情境 C／B／A，照取；BOM 2026 → 2030 降速（下游取數 D6、D139）→ 每台價值年降幅，照取。
- 自設（與線模型不一致）：每台微型線性元件價值 {inv('huc_fy26'):.0f} 美元、直得份額 {p1(inv('hum_sh'))}（線模型無對應變數）；線 6 共用零組件沒有線性滑軌市場（只有滾珠絲杠需求量，主要來自 EMB），未使用；半導體與光通訊設備需求不在任何線模型，以公司說法自設成長（Assumed）。線 2a 工業機器人裝機只作依據。

## 限制、「分不出來」與「沒找到」
- **分不出來（資料性質）：** 微型滑軌營收中半導體、光通訊、工業機器人與一般自動化各占多少；在手訂單金額與各產品認列時點；人力補足後 FY2027 能出貨多少（情境 A／C 微型滑軌年增差 35 個百分點）。
- **沒找到（工作未完）：** 見開頭缺口 1–5；另有 9M26 資本支出、業外明細、前十大客戶。
- 同業 P/E 9 家多為日本 FA 元件，台股線性傳動只有上銀一家；區間寬（{min(PEV):.1f}–{max(PEV):.1f} 倍）；分母為本專案模型 EPS，非賣方共識。rf、CRP 沿用 2026-11-04／01-05 取值（逾期，跨模型一致）；同業 β 資料日 2026-08～11。
- 公司檔案（`physical_ai/map/profiles/1597.md`）引用的前瞻 P/E 58.97 倍為 2026-08-24 資料；資料商 2026-11-27 頁面為 41.24 倍（股價 96.5）。
- 股價 2026-11-18 收 104.0、11-20 收 85.7（兩日跌 17.6%），原因未查核。

## 驗證
- LibreOffice 重算後錯誤值 0 格；Sens 模型狀態 CURRENT。
- 具名儲存格掃描（`^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{nn} 個名稱，不合規 0 個。跨頁範圍公式掃描（`:(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\\$?\\d+\\b`）：0 筆。
- HTML 目標價數字掃描（加權、DCF、Comparable、各情境目標價，一位與兩位小數格式）：可見文字 {'0 筆' if not tpleak else '命中 ' + str(tpleak)}；與目標價巧合同值、但指向非目標價儲存格的數字：{'、'.join(tpcoin) if tpcoin else '無'}（html.json 不引用任何目標價儲存格，由 gen_html_json.py 檢查）。
- 核對程式（建置結尾自動執行）：
{chk}
- HTML 由建置結尾依序產生與核對（上列 gen_html_json、build_company_html、check_company_html、check_layout_v13）；單獨重建：`python3 physical_ai/chieftek/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/chieftek`。
- 九支核對程式手動指令（在 repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/chieftek`、`python3 tools/company_html/check_company_html.py physical_ai/chieftek`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 檔案
- `build_chieftek.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋核對＋產生本 README、`segments.json`、`sens.json`。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- {VER}（2026-12-30）：依外部稽核修正，營運假設未改。產品別營收改用財務報告附註（原為法說會第三方整理的取整值）；補計員工酬勞稀釋 0.156 百萬股、補扣淨確定福利負債 6.6 百萬元；美元匯率接上每週換價（原停在 11-20）；人形線模型改讀 v0.5（年降幅相同）。現價 {inv('px'):.1f}（{str(inv('px_date'))[:10]} 收盤）；加權目標價 {f1(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}；同一收盤下前版為 67.8、-45.3%、放空。
- v0.2（2026-12-24）：滾入 11 月營收（1.53 億元）；同業比較改乘 FY2028 每股盈餘，與 DCF 同一時點；NSK 同業盈餘更新到新版、大銀微因股價不同日移出中位數；德國新廠資本支出 2.4 億元另列；修正「終值替代法」案例誤用舊股價算上檔。現價 124.0（2026-12-24 收盤）；加權目標價 67.8、上檔 -45.3%、估值評等 放空。同一收盤下前版為 62.6、-48.7%、放空。
- v0.1（2026-11-29）：初版；現價 85.7（2026-11-20 收盤）；加權目標價 57.8、上檔 -32.5%、估值評等 放空、投資建議 放空。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    main()
