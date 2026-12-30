# 立訊精密 Luxshare Precision（002475.SZ）個股模型 v0.3 — AI實體應用 Project（線 4 人形機器人＋線 2 智慧車：實體 AI 分部＝汽車電子＋人形機器人代工；本業為消費性電子、通訊與資料中心）
# 用法：python3 physical_ai/luxshare/build_luxshare.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
#       python3 physical_ai/luxshare/build_luxshare.py --quick（只建一本、不跑 Sens）；--final（沿用 sens.json、revs.json 重建成品與核對）
# 會計年度：12 月決算，中國企業會計準則；FY2026＝2026 日曆年。
# 金額：十億元人民幣；股數：百萬股；EPS、股價：元。
# 結構：README、In、Hist、Q（官方分部實績）、PL（三情境：命題模組（人形機器人代工、汽車智能化）→ 官方分部與子列 → 標準損益表 → 現金流）、
#       DCF（實體 AI 分部：汽車電子＋人形機器人代工 FCFF）、Val（分部加總）、Recon、Sens、對帳、Risk、Sources。
# 估值：第六批補充第 2 節指定「大型集團分部估值」（第五批補充第 2 節）——實體 AI 分部用自己的 DCF，其他分部用同業倍數，加長期投資、扣淨負債、少數股東權益與控股折價。
# 範本：physical_ai/midea/build_midea.py（第五批已核對的 A 股大型集團）。本模型適用 docs/plan/高不確定性預估工作原則.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.3"
DATE = "20261226"
NAME = f"{DATE}_立訊精密個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
AR25S = "立訊精密 2025 年年度報告摘要（2026-04-15）https://static.cninfo.com.cn/finalpage/2026-04-15/1225104907.PDF"
AR24 = "立訊精密 2024 年年度報告（2025-04-25）https://disc.static.szse.cn/disc/disk03/finalpage/2025-04-25/1bf51964-8a4f-4d31-b1b2-be01899c7c25.PDF"
Q326 = "立訊精密 2026 年第三季度報告（2026-10-29，未經審計）https://static.cninfo.com.cn/finalpage/2026-10-29/1225645638.PDF"
CSJ = "中國證券報 2026-04-15（2025 年報分業務營收：消費性電子 2,642.66 億元、汽車電子 392.55 億元、通訊與資料中心 245.68 億元）https://www.cs.com.cn/ssgs/01/2026/04/15/detail_2026041510004129.html"
GS = "國盛證券 立訊精密 2025 年報點評（2026-04-18；FY2025 損益與現金流項目轉載、2026–2028 預測）https://pdf.dfcfw.com/pdf/H3_AP202604191821320481_1.pdf"
IR11 = "立訊精密 2026-11-02 投資者關係活動紀錄（weeklyonstock 轉載；前三季汽車業務營收 509.70 億元、前一年同期 236.88 億元；機器人實際交付 6,000–7,000 台，未說明是否人形）https://static.weeklyonstock.com/26/1102/AKX26110212095020323.html"
SINA = "新浪財經 2026-11-05（第三季報解讀：2026 年全年歸母淨利預告 190.90–199.20 億元、年增 15%–20%；前三季匯兌損失 28.66 億元）https://cj.sina.com.cn/articles/view/7399555658/1b90c424a02001rtp8"
CB1 = "同花順 2026-10-10（立訊轉債轉股價 55.56 元）https://stock.10jqka.com.cn/20261010/c680546276.shtml"
CB2 = "中財網 立訊轉債 128136 行情頁（轉股價 55.45 元、到期日 2026-11-03、未轉股餘額 29.9926 億元）https://quote.cfi.cn/quote_128136.html"
H126 = "立訊精密 2026 年半年度報告（2026-08-25；長期股權投資附註、應付債券附註、關聯方）https://disc.static.szse.cn/download/disc/disk03/finalpage/2026-08-25/c6fe5206-22f6-4d57-86d0-51e663c5ebef.PDF"
IFH = "鳳凰網財經 2026-10（H 股 2026 年 7 月上市，發行價 63.28 港元、募資總額 242.66 億港元）https://finance.ifeng.com/c/8xjlQOu1JmD"
SA_LX = "stockanalysis.com 立訊精密 002475 statistics（資料商；報價日 2026-10-16、股價 44.67：5 年 β 1.20、前瞻 P/E 13.30、20 位分析師平均目標價 78.63、Current Share Class 7.72B）https://stockanalysis.com/quote/she/002475/statistics/"
SA_LXF = "stockanalysis.com 立訊精密 002475 financials（資料商；營收、毛利、稅前利益率、每股股利）https://stockanalysis.com/quote/she/002475/financials/"
BZ = "physical_ai/bizlink/build_bizlink.py In 頁 β 列（資料商 stockanalysis：Amphenol 1.28、TE 1.14、嘉澤 0.25、信邦 0.53、台達電 1.50；不含立訊）"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
YCL0 = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes_20261109_20261120.csv；2317.TW、2308.TW）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與本專案美的、三花、匯川等中國模型同一取值，跨模型一致；逾期）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與本專案其他中國模型同一取值）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
L4 = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
L2 = "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx"
import glob as _glob


def _cur(pat):
    """同業模型現行成品（檔名含日期與版本，同業升版後檔名會變；取 dist 內最新一份）"""
    c = sorted(_glob.glob(os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), pat)))
    if not c: raise SystemExit("找不到同業模型成品：" + pat)
    return os.path.relpath(c[-1], os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))


PEERM = {"hh": ("鴻海 2317.TW", _cur("foxconn/dist/*_鴻海個股模型_*.xlsx")),
         "dl": ("台達電 2308.TW", _cur("delta/dist/*_台達電個股模型_*.xlsx")),
         "sn": ("舜宇光學 2382.HK", _cur("physical_ai/sunny/dist/*_舜宇光學個股模型_*.xlsx")),
         "lg": ("LG Innotek 011070.KS", _cur("physical_ai/lg_innotek/dist/*_LG Innotek個股模型_*.xlsx")),
         "bz": ("貿聯 3665.TW", _cur("physical_ai/bizlink/dist/*_貿聯個股模型_*.xlsx"))}


# ---------------- 線模型下游取數 ----------------
def line4():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L4), data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and (k.startswith("SHIP_") or k.startswith("HUM_PRICE_")):
            out[k] = (ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 5).value, r)
    return out
def line2():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L2), data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == "中國智能內容市場":
            out[ws.cell(r, 2).value] = (ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 5).value, r)
    return out
LV4 = line4(); LV2 = line2()
LSC = {"A": (2, "高"), "B": (1, "基準"), "C": (0, "低")}
COLL = {0: "C", 1: "D", 2: "E"}


def peer_eps():
    """各同業個股模型 PL 頁情境 B FY2027 EPS：PL 頁第一組三個 EPS 列依情境 A、B、C 排列，取第二個"""
    out = {}
    for k, (nm, rel) in PEERM.items():
        wb = openpyxl.load_workbook(os.path.join(ROOT, rel), data_only=True, read_only=True)
        rows = list(wb["PL"].iter_rows(values_only=True))
        hdr = next(row for row in rows if row and any(isinstance(x, str) and x.startswith("FY2027") for x in row))
        j = next(i for i, x in enumerate(hdr) if isinstance(x, str) and x.startswith("FY2027"))
        eps = [row for row in rows if row and isinstance(row[0], str) and row[0].startswith("EPS") and "延伸" not in row[0] and "稀釋" not in row[0]]
        out[k] = eps[1][j]
    return out
PEPS = peer_eps()


def peer_nopat():
    """各同業個股模型 DCF 頁情境 B FY2027 稅後營業利益（NOPAT）：DCF 頁依情境 A、B、C 有三個逐年 NOPAT 列，取第二個的第一個數字"""
    out = {}
    for k, (nm, rel) in PEERM.items():
        wb = openpyxl.load_workbook(os.path.join(ROOT, rel), data_only=True, read_only=True)
        rows = [row for row in wb["DCF"].iter_rows(values_only=True) if row and isinstance(row[0], str) and (row[0] == "NOPAT" or row[0].startswith("NOPAT＝EBIT"))]
        out[k] = next(x for x in rows[1][1:] if isinstance(x, (int, float)))
    return out
PNOP = peer_nopat()


# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點：2026 年 1–9 月實績（第三季報）＋第四季假設；公司全年淨利預告只作對照")
inp("q9_rev", "2026 年 1–9 月營業總收入", "十億元", None, 285.012, None, "Verified", Q326 + "：285,011,774,242.68 元（前一年同期 220,914,627,539.37）", "")
inp("q9_rev_py", "2025 年 1–9 月營業總收入", "十億元", None, 220.915, None, "Verified", Q326 + "：220,914,627,539.37 元", "")
inp("q9_core", "2026 年 1–9 月核心營業利益（營收 − 營業成本 − 銷售 − 管理 − 研發費用）", "十億元", None, "=285.012-251.074-1.562-8.733-10.550", None, "Derived",
    Q326 + "：營業成本 251,074,040,438.60、銷售 1,561,584,001.03、管理 8,732,665,833.38、研發 10,549,516,992.38 元", "稅金及附加、財務費用（含匯兌損失）、投資收益、公允價值變動、其他收益與減值列業外")
inp("q9_pbt", "2026 年 1–9 月利潤總額", "十億元", None, 15.974, None, "Verified", Q326 + "：15,974,012,520.58 元（前一年同期 14,228,254,029.91）", "含投資收益 6.16、財務費用 3.22（其中匯兌損失約 2.87）")
inp("q9_tax", "2026 年 1–9 月所得稅費用", "十億元", None, 1.749, None, "Verified", Q326 + "：1,748,790,748.78 元", "")
inp("q9_nci", "2026 年 1–9 月少數股東損益", "十億元", None, 1.168, None, "Verified", Q326 + "：1,168,238,852.36 元", "")
inp("q9_ni", "2026 年 1–9 月歸屬母公司淨利", "十億元", None, 13.057, None, "Verified", Q326 + "：13,056,982,919.44 元（+13.36%）", "只作對照，不進模型")
inp("q9_auto", "2026 年 1–9 月汽車業務營收", "十億元", None, 50.970, None, "Interested-party", IR11, "公司口頭揭露（投資者關係紀錄），季報無分部附註", CO)
inp("q9_auto_py", "2025 年 1–9 月汽車業務營收", "十億元", None, 23.688, None, "Interested-party", IR11, "同上", CO)
inp("q4_rev_py", "2025 年第四季營業收入（全年 − 1–9 月）", "十億元", None, "=332.344-220.915", None, "Derived", AR25S + "：分季度營收第四季 111,429,815,604.02 元", "")
inp("q4_auto_py", "2025 年第四季汽車業務營收（全年 − 1–9 月）", "十億元", None, "=39.255-23.688", None, "Derived", CSJ + "；" + IR11, "萊尼（Leoni）併表使 2025 下半年基期墊高")
inp("q4_g", "2026 年第四季營收年增", "%", 0.0, 0.10, 0.20, "Assumed", "第三季單季 +14.62%、1–9 月 +29.0%（" + Q326 + "）", "第四季實績預計 2027-04 年報公布")
inp("q4_m", "2026 年第四季核心營業利益率", "%", 0.038, 0.046, 0.054, "Assumed",
    "2026 年 1–9 月 4.59%（Derived）；2025 年第四季約 4.0%（全年核心營業利益 15.63 − 1–9 月 11.17，÷ 111.43；Derived）", "")
inp("q4_nonop", "2026 年第四季業外（利潤總額 − 核心營業利益）", "十億元", 0.5, 2.0, 3.5, "Assumed",
    "2026 年 1–9 月業外 2.88（投資收益 6.16、匯兌損失約 2.87）；2025 年第四季約 0.86（Derived）", "匯率是主要變數")
inp("q4g_auto", "2026 年第四季汽車業務營收年增", "%", -0.05, 0.05, 0.15, "Assumed", "1–9 月 +115%（萊尼併表）；2025 年第四季已含萊尼，第四季年增回到內生成長", "")
inp("g_fy26_com", "FY2026 通訊與資料中心營收年增", "%", 0.20, 0.35, 0.50, "Assumed", "2025 +33.8%（" + CSJ + "）；224G 銅纜量產、800G／1.6T 光模組量產訂單（" + IR11 + "）", "第三季報未揭露分部營收（未找到）")
inp("g_fy26_oth", "FY2026「其他」營收年增", "%", 0.0, 0.05, 0.10, "Assumed", "2025 +18.8%（Derived）", "消費性電子營收＝全年營收錨點 − 其他分部（殘差，Derived）")
inp("gm_fy26", "FY2026 毛利率", "%", 0.115, 0.119, 0.123, "Assumed", "2026 年 1–9 月 11.91%（(285.012 − 251.074) ÷ 285.012，Derived）；FY2025 11.91%", "只決定毛利與營業費用的拆分，不影響營業利益")
inp("dwc_fy26", "FY2026 營運資金增加", "十億元", 15.0, 25.0, 35.0, "Assumed",
    "1–9 月經營活動現金流 −6.43（前一年同期 +3.48；" + Q326 + "）；存貨增加 23.46、應收帳款增加 20.63", "高案＝第四季不回收")

sec("B. 命題模組一：人形機器人代工（消費性電子子列）＝全球人形出貨（線 4 下游取數）× 立訊份額 × 代工營收占整機售價 × 整機售價（線 4）× 匯率")
for y in range(2026, 2033):
    for s in SC:
        ci, nm = LSC[s]
        v = LV4[f"SHIP_{y}"]
        inp(f"ship_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形出貨 {y}（線 4；{nm}情境）", "台", None, v[ci], None, "Derived",
            f"{L4} 下游取數!{COLL[ci]}{v[3]}（代號 SHIP_{y}）", "全球、含小型機")
pr26 = LV4["HUM_PRICE_2026"]
inp("hpx_fy26", "全尺寸人形每台售價 2026（線 4）", "美元/台", None, pr26[1], None, "Derived", f"{L4} 下游取數!D{pr26[3]}（代號 HUM_PRICE_2026）", "製造成本 ÷（1 − 毛利率）")
for y in (2028, 2030, 2035):
    v = LV4[f"HUM_PRICE_{y}"]
    for s in SC:
        ci, nm = LSC[s]
        inp(f"hpx_fy{str(y)[2:]}_{s}", f"情境 {s}：全尺寸人形每台售價 {y}（線 4；{nm}出貨情境）", "美元/台", None, v[ci], None, "Derived",
            f"{L4} 下游取數!{COLL[ci]}{v[3]}（代號 HUM_PRICE_{y}）", "學習曲線；低出貨情境售價較高。2027、2029 取幾何內插，2031–2032 取 2030→2035 幾何內插")
for s, v, lo, hi, note in (("A", 0.10, None, None, "樂觀：整機廠大量外包組裝，立訊憑消費電子大量製造經驗成為主要代工廠之一"),
                           ("B", 0.05, 0.02, 0.08, "基準：公司 2026 年前三季「機器人」實際交付 6,000–7,000 台（未說明是否人形；" + IR11 + "），線 4 基準 2026 全球人形 5.5 萬台；口徑不明，取保守的 5%"),
                           ("C", 0.01, None, None, "保守：整機廠多自行組裝（產業地位 v0.5 次產業關鍵問題），立訊只做零組件")):
    inp(f"hshr_{s}", f"情境 {s}：立訊占全球人形出貨份額（代工組裝）", "%", lo, v, hi, "Assumed", note, "線 4 不給個別廠商份額；公司未揭露人形機器人營收（未找到）")
for s, v, lo, hi, note in (("A", 0.75, None, None, "樂觀：全包代工（含採購零組件），營收約等於整機製造成本；線 4 製造成本 ÷ 售價 2026 約 0.75（7.89 萬 ÷ 10.52 萬美元，Derived）"),
                           ("B", 0.50, 0.25, 0.75, "基準：部分零組件由品牌客供"),
                           ("C", 0.25, None, None, "保守：只收組裝與測試加工費加少量結構件")):
    inp(f"hcont_{s}", f"情境 {s}：代工營收占整機售價比例", "%", lo, v, hi, "Assumed", note, "")
for s, v, lo, hi, note in (("A", 0.06, None, None, "樂觀：接近消費電子組裝較好的水準"), ("B", 0.04, 0.02, 0.06, "基準：集團核心營業利益率 FY2025 4.7%（Derived）"),
                           ("C", 0.02, None, None, "保守：早期良率與產能利用率低")):
    inp(f"hmrg_{s}", f"情境 {s}：人形機器人代工營業利益率", "%", lo, v, hi, "Assumed", note, "公司未揭露（未找到）")
inp("robx", "人形機器人代工營收水準乘數（三情境同動；反解與敏感度用）", "x", 0.0, 1.0, 3.0, "Assumed", "基準 1.00；低案 0＝沒有人形代工營收（下限可以是 0）", "不是預測")
inp("fx_usd", "美元兌人民幣", "元/美元", None, 6.6665, None, "Verified", YCL + "：CNY=X 2026-11-20 收盤 6.6665", "全期固定")

sec("C. 命題模組二：汽車電子＝線束與連接器等（含萊尼；傳統）＋智能化產品（座艙、域控、智駕；隨線 2 中國智能內容市場成長）")
for y in (2026, 2030, 2032):
    v = LV2[y]
    for s in SC:
        ci, nm = LSC[s]
        inp(f"icm_fy{str(y)[2:]}_{s}", f"情境 {s}：中國智能內容市場 {y}（線 2；{nm}情境）", "十億美元", None, v[ci], None, "Derived",
            f"{L2} 下游取數!{COLL[ci]}{v[3]}（名稱「中國智能內容市場」，年 {y}）", "每車智能內容 × 中國新車；只取年增率（2027–2030 取 2026→2030 年均，2031–2032 取 2030→2032 年均）")
inp("smart_sh", "汽車電子中智能化產品占比（FY2025 起點）", "%", 0.10, 0.20, 0.30, "Assumed",
    "公司未揭露汽車電子細項（未找到）；2025 年營收 392.55 億元以萊尼線束與連接器為主（" + CSJ + "）", "只決定子列拆分；智能化子列隨線 2 成長，傳統子列另設年增")
for s, v, lo, hi, note in (("A", 0.05, None, None, "樂觀：域控與座艙在中國自主品牌取得份額"), ("B", 0.0, -0.05, 0.05, "基準：與市場同步"),
                           ("C", -0.05, None, None, "保守：華為、德賽西威等競爭使份額流失")):
    inp(f"ash_{s}", f"情境 {s}：智能化產品份額年變化（FY2027–FY2032 每年）", "%/年", lo, v, hi, "Assumed", note, "線 2 不給個別廠商份額")
for s, v, lo, hi, note in (("A", 0.06, None, None, "樂觀：萊尼整合後拿下中國自主品牌與海外車廠線束份額"),
                           ("B", 0.03, 0.0, 0.06, "基準：全球輕型車產量約持平，加上高壓線束與連接器內容增加"),
                           ("C", -0.02, None, None, "保守：歐洲車廠減產、萊尼重整")):
    inp(f"g_aul_{s}", f"情境 {s}：汽車線束與連接器等（傳統）營收年增 FY2027–FY2032", "%/年", lo, v, hi, "Assumed", note, "")
inp("m_fy26_auto", "FY2026 汽車電子營業利益率（EBIT）", "%", 0.025, 0.045, 0.065, "Assumed",
    "公司不揭露分部利益（未找到）；FY2025 汽車電子毛利率 15.75%（" + GS + "）減集團營業費用率約 7.2%（Derived）；萊尼併表初期利益率低", "")
for s, v, lo, hi, note in (("A", 0.08, None, None, "樂觀：整合綜效與智能化產品組合提高"), ("B", 0.06, 0.04, 0.08, "基準：毛利率約 15.75% 減營業費用率約 7%，再扣整合成本"),
                           ("C", 0.035, None, None, "保守：萊尼利益率偏低持續")):
    inp(f"mtgt_auto_{s}", f"情境 {s}：汽車電子 FY2032 營業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed", note, "")
inp("auto_da", "實體 AI 分部：折舊攤銷 ÷ 營收", "%", 0.03, 0.04, 0.05, "Assumed", "分部折舊未揭露（未找到）；集團 FY2025 4.1%（13.73 ÷ 332.3；" + GS + "）", "")
inp("auto_cx", "實體 AI 分部：資本支出 ÷ 營收", "%", 0.04, 0.05, 0.065, "Assumed", "分部資本支出未揭露（未找到）；集團 FY2025 5.3%、2026 年 1–9 月 5.2%", "")
inp("auto_wc", "實體 AI 分部：營運資金增加 ÷ 營收增量", "%", 0.05, 0.15, 0.25, "Assumed", "車廠帳期長；未揭露（未找到）", "")
inp("rp_pai", "實體 AI 分部折現率溢酬（加在集團 WACC 上）", "pt", 0.0, 0.02, 0.04, "Assumed", "汽車與人形屬資本財循環與早期業務，風險高於以蘋果訂單為主的集團平均", "")

sec("D. 其他分部營收年增（FY2027–FY2032 每年；情境 A／B／C）")
GTXT = {
    "g_ce": ("消費性電子（不含人形）", (0.15, 0.10, 0.03), (0.03, 0.15), "2024 +13.9%、2025 +13.4%（含電腦；Derived）；FY2026 殘差隱含約 +14%；蘋果手機、穿戴與 AI PC 組裝份額。基準取歷史約三分之二"),
    "g_com": ("通訊與資料中心", (0.45, 0.30, 0.12), (0.12, 0.45), "2024 +26.3%、2025 +33.8%、2026 年上半年 +49.7%；AI 資料中心銅纜、光模組、液冷與電源；六年年均，低於目前增速"),
    "g_oth": ("「其他」", (0.08, 0.05, 0.0), (0.0, 0.08), "2024 +4.1%、2025 +18.8%（Derived）"),
}
for f, (who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 FY2027–FY2032", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 4–15pt 設定", "")

sec("E. 損益結構（中國企業會計準則；核心營業利益＝毛利 − 銷售 − 管理 − 研發；業外＝利潤總額 − 核心營業利益）")
for s, v, lo, hi, note in (("A", 0.058, None, None, "樂觀：通訊與資料中心高毛利產品占比提高"),
                           ("B", 0.053, 0.048, 0.058, "基準＝FY2023 實績 5.3%，由產品組合推導：2026 年上半年毛利率通訊與資料中心 17.29%、消費性電子 10.25%（公司 2026 年半年報分業務（鳳凰網 2026-11-04 https://finance.ifeng.com/c/8xmQxbSmA6c 轉錄）），通訊與資料中心占比到 FY2032 由約 11% 升到約 25%，組合本身加約 1 個百分點，再扣約 0.3 個百分點價格壓力；歷史 FY2024 4.5%、FY2025 4.7%、2026 年 1–9 月 4.6%"),
                           ("C", 0.038, None, None, "保守：蘋果組裝議價壓力、海外新廠（越南、墨西哥）爬坡成本")):
    inp(f"mtgt_core_{s}", f"情境 {s}：實體 AI 以外各分部合計 FY2032 核心營業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed", note, "公司未揭露分部營業利益")
inp("madj", "FY2027 起實體 AI 以外分部核心營業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準 0；±1pt", "")
inp("sga_el", "營業費用對營收的彈性", "x", 0.6, 0.85, 1.0, "Assumed", "銷售＋管理＋研發 FY2024 +9.2%、FY2025 +50.0%（含萊尼）；2026 年 1–9 月 +32.0%", "只決定毛利與費用的拆分，不影響營業利益")
inp("nonop", "業外（FY2027 起；投資收益、利息、匯兌、其他收益、減值、稅金及附加等合計）", "十億元", 2.5, 4.5, 6.5, "Assumed",
    "FY2023 0.65、FY2024 4.08、FY2025 3.92（利潤總額 − 核心營業利益，Derived）；2026 年 1–9 月 2.88（含匯兌損失約 2.87）", "與淨負債、長期投資重疊：分部加總估值以帳面計，不另計業外")
inp("tax_w", "有效稅率（FY2026 第四季起；NOPAT 亦用）", "%", 0.07, 0.10, 0.13, "Assumed", "FY2023 5.0%、FY2024 9.5%、FY2025 7.1%、2026 年 1–9 月 10.9%（Derived）", "高新技術企業優惠與海外低稅地區")
inp("nci_fc", "少數股東損益（每年）", "十億元", 1.2, 1.6, 2.2, "Assumed", "FY2023 1.30、FY2024 1.20（Derived）、FY2025 1.57（" + GS + "）；2026 年 1–9 月 1.17", "")

sec("F. 現金流與股東回饋（集團）")
inp("fc_da", "折舊攤銷 ÷ 營收", "%", 0.036, 0.042, 0.048, "Derived", "FY2024 11.15 ÷ 268.8 ＝ 4.1%（" + AR24 + "）；FY2025 13.73 ÷ 332.3 ＝ 4.1%（" + GS + "）", "")
inp("fc_cx", "資本支出 ÷ 營收", "%", 0.040, 0.050, 0.065, "Assumed", "購建長期資產支付現金 FY2025 17.65（5.3%；" + GS + "）；2026 年 1–9 月 14.84（5.2%；" + Q326 + "）", "越南、墨西哥建廠")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起）", "%", 0.05, 0.10, 0.20, "Assumed", "2026 年 1–9 月存貨＋應收增加 44.1 對營收增量 64.1（約 69%，含備貨）；FY2025 經營現金流 17.3 低於淨利加折舊", "基準 10%：假設 2026 年備貨在之後回收一部分")
inp("pay_r", "配息率（股利 ÷ 歸屬母公司淨利）", "%", 0.06, 0.12, 0.20, "Assumed",
    "2025 年度末期每 10 股 1.4 元、以 7,276,084,264 股為基數（約 10.2 億元，占歸母淨利 6.1%；" + AR25S + "）；資料商列 2025 每股股利 0.299（含期中，未查核）（" + SA_LXF + "）", "只進收支關卡；期中股利未逐筆核對")

sec("G. 估值輸入（評價日 2026-09-30＝最近資產負債表日；目標時點＝股價基準日後 12 個月；分部加總）")
inp("px", "股價（002475.SZ，2026-11-20 收盤）", "元", None, 45.700001, None, "Verified", YCL + "：002475.SZ 2026-11-20 收盤 45.700001", "A 股；H 股（02475.HK）同股同權，以 A 股價格計全部股數；H 股收盤不在收盤檔")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_tot", "總股本（A＋H；2026-09-30）", "百萬股", None, 7737.900009, None, "Verified", Q326 + "：股本 7,737,900,009.00 元（每股面值 1 元；期初 7,284,442,534.00）", "期中發行 H 股（2026 年 7 月；" + IFH + "）使期末股數比加權股數多約 5%：依 DCF 標準規格第 3a 節用期末股數")
inp("sh_trs", "庫藏股股數（2026-09-30）", "百萬股", 13.0, 20.0, 25.0, "Assumed",
    Q326 + "：庫存股 1,000,010,030.59 元，股數未揭露（未找到）；資料商 Current Share Class 7.72B（" + SA_LX + "）隱含約 18，按 40–55 元回購價隱含 18–25", "量小（約 0.3%）")
inp("dil_r", "稀釋比例（潛在稀釋）", "%", None, 0.0, 0.019, "Assumed", Q326 + "：基本 EPS 1.7704、稀釋 1.7374（差約 1.9%，主要來自立訊轉債）；立訊轉債轉股價約 55.5 元（" + CB1 + "；" + CB2 + "），現價 45.70 屬價外，2026-11-03 到期未轉股餘額約 29.99 億元（99.98%）", "依 DCF 標準規格第 3a 節：價外可轉債只列債務、不計股數（基準 0）；高案 1.9%＝潛在稀釋全計。到期後以現金贖回，債務與現金同減，淨負債不變")
inp("sh_v", "評價日股數（總股本 − 庫藏股）×（1＋稀釋比例）", "百萬股", None, "=(sh_tot-sh_trs)*(1+dil_r)", None, "Derived", "DCF 標準規格第 3 節、第 3a 節（期中發行 H 股，用期末股數）", "")
inp("bv_v", "歸屬母公司股東權益（2026-09-30）", "十億元", None, 120.473, None, "Verified", Q326 + "：120,472,662,231.15 元", "只用於現價 ÷ 每股淨資產對照")
inp("cash_v", "貨幣資金（2026-09-30）", "十億元", None, 68.114, None, "Verified", Q326 + "：68,113,521,393.07 元", "")
inp("restr_v", "受限貨幣資金（貨幣資金 − 期末現金及現金等價物）", "十億元", None, "=68.114-67.503", None, "Derived", Q326 + "：期末現金及現金等價物 67,502,921,107.56 元", "依 DCF 標準規格第 3a 節排除受限現金與質押存款")
inp("tfa_v", "交易性金融資產（2026-09-30）", "十億元", None, 12.582, None, "Verified", Q326 + "：12,582,466,247.86 元（期初 2.84）", "H 股募資後增加；組成未逐項核對")
inp("cnca_v", "一年內到期的非流動資產（2026-09-30；可能含大額存單與長期定存）", "十億元", None, 8.173, None, "Verified", Q326 + "：8,172,694,352.95 元", "組成未查證（未找到附註）；是否計入見下一列")
inp("ltd_k", "一年內到期的非流動資產計入淨現金比例（長期定存敏感度）", "x", None, 0.0, 1.0, "Assumed", "基準 0：季報無附註，無法確認是定存還是應收融資租賃款等營運資產；高案 1＝全數視為現金", "第六批補充第 3 節第 1 點：長期定存是否計入要寫理由並做敏感度")
inp("debt_v", "有息負債＋租賃負債（2026-09-30）", "十億元", None, "=101.867+10.447+24.701+6.458+2.339", None, "Derived",
    Q326 + "：短期借款 101,867,201,177.86、一年內到期的非流動負債 10,447,272,003.54、長期借款 24,700,682,248.05、應付債券 6,458,267,698.52、租賃負債 2,338,982,723.38 元",
    "一年內到期的非流動負債含一年內到期的長期借款、租賃負債與立訊轉債（2026-06-30 到期表列約 3.00；2026-11-03 到期以現金贖回）；夾層權益（可贖回少數股東權益）：季報資產負債表未見此科目，未扣")
inp("eqm_bv", "長期股權投資（權益法；2026-09-30 帳面值，只作對照）", "十億元", None, 16.103, None, "Verified", Q326 + "：16,103,388,569.65 元", "只作對照，不進模型")
inp("eqinc_9m", "2026 年 1–9 月權益法投資收益（對聯營企業和合營企業的投資收益）", "十億元", None, 3.945, None, "Verified", Q326 + "：利潤表「其中：對聯營企業和合營企業的投資收益」（獨立核對讀出）；2026 年上半年 2.747（" + H126 + "）", "")
inp("eqinc", "權益法投資收益（年化；收益化計價用）", "十億元", 3.0, "=eqinc_9m/0.75", 6.5, "Derived", "1–9 月 × 4 ÷ 3；被投資公司多為非上市（半年報關聯方名單：珠海景旺柔性電路、立昇汽車科技（廣州）、城堡岩石、CALDIGIT 等；" + H126 + "），市值無法取得（未找到上市者的持股明細）", "低案 3.0（約等於帳面 16.1 ÷ 同業 P/E 中位數再加一成）、高案 6.5")
inp("oth_inv", "其他權益工具投資＋其他非流動金融資產（2026-09-30；帳面值）", "十億元", None, "=1.182+0.069", None, "Derived", Q326 + "：其他權益工具投資 1,182,472,303.60（FVOCI）、其他非流動金融資產 69,046,937.09 元（FVTPL）", "以帳面值計")
inp("mi_v", "少數股東權益（2026-09-30；帳面值）", "十億元", None, 20.986, None, "Verified", Q326 + "：20,985,962,355.39 元", "")
inp("hold_d", "控股折價（× 分部價值與長期投資合計）", "%", 0.0, 0.05, 0.15, "Assumed", "第五批補充第 2 節：控股折價屬 Assumed 給區間；立訊為營運集團而非純控股公司，基準取低值 5%", "")
inp("stub_frac", "Stub 期（2026-09-30 → 2026-12-31）年數", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "只用於折現年數；實體 AI 分部 2026 年第四季現金流不計")
inp("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "")
inp("b_own", "立訊 5 年 β（原始）", "x", None, 1.20, None, "Verified", SA_LX, "資料商計算值（第二來源見下一列）")
inp("b_peer", "連接器與電源同業 5 年 β 中位數（原始；Amphenol 1.28、TE 1.14、嘉澤 0.25、信邦 0.53、台達電 1.50）", "x", None, "=MEDIAN(1.28,1.14,0.25,0.53,1.50)", None, "Derived", BZ, "")
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33)", "=E{r}+0.3", "Derived", "Blume 0.67β＋0.33；兩來源＝本公司、同業中位數", "敏感度 ∓0.3（跨模型慣例）")
inp("debt_op", "有息負債＋租賃負債（2026-01-01 期初）", "十億元", None, "=60.138+13.701+16.442+3.492+2.353", None, "Derived", Q326 + "：期初短期借款 60,137,739,468.49、一年內到期的非流動負債 13,700,930,087.24、長期借款 16,441,982,591.33、應付債券 3,491,837,425.22、租賃負債 2,352,692,973.58 元", "")
inp("int_9m", "2026 年 1–9 月利息費用", "十億元", None, 1.662, None, "Verified", Q326 + "：財務費用附註「其中：利息費用」（獨立核對讀出）", "")
inp("kd", "稅前負債成本（年化利息費用 ÷ 期初期末平均有息負債）", "%", None, "=int_9m/0.75/((debt_op+debt_v)/2)", None, "Derived", "1.662 × 4 ÷ 3 ÷ ((96.13＋145.81) ÷ 2)", "短期借款為主（含美元借款）；匯兌損失不計入")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − 折現率（實體 AI 分部）", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝折現率（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴（只影響實體 AI 分部 DCF）", "")

sec("H. 同業前瞻 P/E（只用於權益法投資收益化計價與股權口徑對照；分子 2026-11-20 收盤；分母＝各同業在本 repo 個股模型的情境 B FY2027 EPS，同為 GAAP／IFRS 口徑、12 月決算）")
PRX = {"hh": (210.0, "TWD", YCL0 + "：2317.TW 210.0"), "dl": (900.0, "TWD", YCL0 + "：2308.TW 900.0"),
       "sn": ("=58.5*6.6665/7.8426", "港元換人民幣", YCL + "：2382.HK 58.5 港元；CNY=X 6.6665、HKD=X 7.8426"),
       "lg": (267500.0, "KRW", YCL + "：011070.KS 267,500"), "bz": (1300.0, "TWD", YCL + "：3665.TW 1,300")}
for k, (nm, rel) in PEERM.items():
    p, cur, src = PRX[k]
    pf = p if isinstance(p, float) else p[1:]
    inp(f"pe_{k}", f"{nm} 前瞻 P/E（2026-11-20 收盤 ÷ 情境 B FY2027 EPS {PEPS[k]:,.4f}）", "x", None, f"={pf}/{PEPS[k]}", None, "Derived",
        src, f"分母：{rel} PL 頁情境 B FY2027 EPS（同口徑）")
inp("pe_q1", "同業前瞻 P/E 第一四分位數", "x", None, "=QUARTILE({pe_rng},1)", None, "Derived", "5 家；少於約 8 家不做迴歸", "")
inp("pe_med", "同業前瞻 P/E 中位數", "x", None, "=MEDIAN({pe_rng})", None, "Derived", "5 家", "")
inp("pe_q3", "同業前瞻 P/E 第三四分位數", "x", None, "=QUARTILE({pe_rng},3)", None, "Derived", "5 家", "")
sec("H2. 同業企業價值 ÷ 稅後營業利益（FY2027 情境 B；企業價值＝與上方前瞻 P/E 同一收盤的市值 − 各同業模型的淨現金與投資（含非控制權益）；稅後營業利益＝各同業模型 DCF 頁情境 B FY2027 NOPAT）")
# 2026-12-24：市值改用「前瞻 P/E × 每股盈餘」＝每週換價後的同一收盤；前版把 11 月 20 日股價寫死在公式裡，每週換價時沒有跟著變。稅後營業利益直接讀各同業模型
EVP = {"hh": ("鴻海", f"=(pe_hh*{PEPS['hh']}*14.074263422+1505.909062+44.687634-1449.939469+699.7-477.331698)/{PNOP['hh']}", "十億新台幣：市值＝同日收盤 × 14.0743 十億股＋債務 1,505.9＋租賃 44.7 − 現金 1,449.9＋少數股權 699.7（2026-11-20 市值口徑，鴻海 README v0.4.9）− 非營業投資 477.3；NOPAT 讀鴻海模型 DCF 頁情境 B"),
       "dl": ("台達電", f"=(pe_dl*{PEPS['dl']}*2.59806708357021+110.626+4.454-213.212+823.5-8.252)/{PNOP['dl']}", "十億新台幣：市值＝同日收盤 × 2.5981＋債務 110.6＋租賃 4.5 − 現金 213.2＋非控制權益 823.5（台達泰國以 2026-11-20 收盤 173.5 泰銖計，台達電模型 mi_v 說明）− 非營業投資 8.3；NOPAT 讀台達電模型 DCF 頁情境 B"),
       "sn": ("舜宇光學", f"=(pe_sn*{PEPS['sn']}*1073.4648-13464.4)/{PNOP['sn']}", "百萬人民幣：市值＝同日收盤（港元換人民幣） × 1,073.46 百萬股 − 淨現金與投資 13,464.4（已扣非支配、含理財資產；舜宇模型 DCF 頁）；NOPAT 讀舜宇模型 DCF 頁情境 B"),
       "lg": ("LG Innotek", f"=(pe_lg*{PEPS['lg']}*23.6645022065289/1000-(-942.5))/{PNOP['lg']}", "十億韓元：市值＝同日收盤 × 23.66 百萬股＋淨負債 942.5（LG Innotek 模型 DCF 頁）；NOPAT 讀 LG Innotek 模型 DCF 頁情境 B"),
       "bz": ("貿聯", f"=(pe_bz*{PEPS['bz']}*200.33-(-17491.2))/{PNOP['bz']}", "百萬新台幣：市值＝同日收盤 × 200.33 百萬股＋淨負債 17,491.2（推算至 2026-09-30，貿聯模型 DCF 頁）；NOPAT 讀貿聯模型 DCF 頁情境 B")}
for k, (nm, f, note) in EVP.items():
    inp(f"evn_{k}", f"{nm} 企業價值 ÷ FY2027 稅後營業利益（同業模型基準情境）", "x", None, f, None, "Derived", note, f"出處：{PEERM[k][1]}（In、DCF 頁；分子股價與上方前瞻 P/E 同一收盤，每週換價）")
inp("evn_q1", "同業企業價值 ÷ 稅後營業利益 第一四分位數", "x", None, "=QUARTILE({evn_rng},1)", None, "Derived", "5 家；少於約 8 家不做迴歸", "")
inp("evn_med", "同業企業價值 ÷ 稅後營業利益 中位數", "x", None, "=MEDIAN({evn_rng})", None, "Derived", "5 家", "")
inp("evn_q3", "同業企業價值 ÷ 稅後營業利益 第三四分位數", "x", None, "=QUARTILE({evn_rng},3)", None, "Derived", "5 家", "")
for s, f, lo, hi, note in (("A", "=evn_q3", None, None, "高：同業第三四分位數"),
                           ("B", "=evn_med", 9.0, 14.0, "中：同業中位數；敏感度 9–14 倍（同業最低約 9 倍）"),
                           ("C", "=evn_q1", None, None, "低：同業第一四分位數")):
    inp(f"evm_{s}", f"情境 {s}：實體 AI 以外分部企業價值倍數（× FY2028 稅後營業利益）", "x", lo, f, hi, "Analogy", note,
        "第五批補充第 2 節：純業務同業倍數（企業價值口徑，與扣淨負債一致）。歌爾 002241、工業富聯 601138、藍思 300433、Amphenol、TE、Jabil 不在收盤檔＝報價日未取得，不納入")
inp("evm_adj", "倍數調整（三情境同動；反解與敏感度用）", "x", -2.0, 0.0, 2.0, "Assumed", "基準 0；±2 倍", "")
inp("q4_fcf", "2026 年第四季自由現金流（營運資金季節性回收；評價日淨負債的調整）", "十億元", 0.0, "=17.3-3.48-5.5", 20.0, "Assumed",
    "公司 2025 年第四季經營現金流約 13.8（全年 17.3 − 1–9 月 3.48）減 2026 年第四季資本支出約 5.5（全年假設 − 1–9 月實績）", "9 月 30 日是備貨高峰，淨負債為季節性高點；低 0＝沒有回收，高 20＝本模型自己的全年營運資金假設完全兌現")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "2026-09-30 → 股價基準日後 12 個月", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺立訊對同業的同期歷史倍數比值）", "第四批補充與第五批補充第 4 節統一口徑")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("I. 對照（只作對照，不進模型）")
inp("ref_pe_lx", "立訊前瞻 P/E（資料商，報價日 2026-10-16，股價 44.67）", "x", None, 13.30, None, "Interested-party", SA_LX, "隱含 NTM EPS 約 3.36 元（44.67 ÷ 13.30，Derived）；只作對照，不進模型", DV)
inp("ref_ni_lo", "公司 2026 全年歸母淨利預告下限", "十億元", None, 19.090, None, "Interested-party", SINA, "只作對照，不進模型", CO)
inp("ref_ni_hi", "公司 2026 全年歸母淨利預告上限", "十億元", None, 19.920, None, "Interested-party", SINA, "只作對照，不進模型", CO)
inp("ref_gs_eps27", "國盛證券 2027E EPS（2026-04-18，H 股發行前）", "元", None, 3.91, None, "Interested-party", GS, "財報前，只作歷史對照；只作對照，不進模型", SELL)
inp("cons_tp", "賣方平均目標價（20 位；資料商 2026-10-16 頁面，第三季報前）", "元", None, 78.63, None, "Interested-party", SA_LX, "財報前，只作歷史對照；只作對照，不進模型", SELL)


def nu(t):
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"ship_fy{str(y)[2:]}", f"全球人形出貨 {y}（線 4；A＝高、B＝基準、C＝低）") for y in range(2026, 2033)] +
       [(f"hpx_fy{y}", f"全尺寸人形售價 20{y}（線 4）") for y in ("28", "30", "35")] +
       [("hshr", "立訊人形代工份額"), ("hcont", "代工營收占整機售價"), ("hmrg", "人形代工營業利益率")] +
       [(f"icm_fy{y}", f"中國智能內容市場 20{y}（線 2）") for y in ("26", "30", "32")] +
       [("ash", "汽車智能化產品份額年變化"), ("g_aul", "汽車線束與連接器等營收年增"), ("mtgt_auto", "汽車電子 FY2032 營業利益率")] +
       [(f, f"{who}營收年增 FY2027–FY2032") for f, (who, _v, _r, _n) in GTXT.items()] +
       [("mtgt_core", "實體 AI 以外分部 FY2032 核心營業利益率"), ("evm", "實體 AI 以外分部倍數")])


def hpx(y, s):
    """全尺寸人形售價（美元）公式：2026 單值；2028、2030、2035 線 4 情境值；其餘幾何內插"""
    if y == 2026: return "hpx_fy26"
    if y == 2027: return f"SQRT(hpx_fy26*hpx_fy28_{s})"
    if y == 2028: return f"hpx_fy28_{s}"
    if y == 2029: return f"SQRT(hpx_fy28_{s}*hpx_fy30_{s})"
    if y == 2030: return f"hpx_fy30_{s}"
    return f"hpx_fy30_{s}*(hpx_fy35_{s}/hpx_fy30_{s})^({y - 2030}/5)"


def icmg(y, s):
    if y <= 2030: return f"(icm_fy30_{s}/icm_fy26_{s})^(1/4)-1"
    return f"(icm_fy32_{s}/icm_fy30_{s})^(1/2)-1"


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額十億元人民幣、股數百萬股、EPS 與股價元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」"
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
            if isinstance(v, str):
                v = v.replace("{r}", str(r))
                if "{pe_rng}" in v: v = v.replace("{pe_rng}", f"$E${KR['pe_hh']}:$E${KR['pe_bz']}")
                if "{evn_rng}" in v: v = v.replace("{evn_rng}", f"$E${KR['evn_hh']}:$E${KR['evn_bz']}")
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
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
    H["A1"] = "Hist — 歷史財務（年度；十億元；12 月決算，中國企業會計準則）。公式只引用本頁（定義名稱 h_*）；核心營業利益＝營業收入 − 營業成本 − 銷售 − 管理 − 研發費用；業外＝利潤總額 − 核心營業利益（含稅金及附加、財務費用、投資收益等）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    NA = "未找到"
    HR = [("h_rev", "營業收入", 231.905, 268.795, 332.344, "Verified", AR25S + "：231,905,459,829.83／268,794,737,612.58／332,344,443,143.39 元"),
          ("h_cogs", "營業成本", "=205.041", "=240.809", 292.756, "Interested-party",
           "FY2023、FY2024＝" + AR24 + " 營業收入構成表各產品營業成本加總（Derived）；FY2025＝" + GS + "（券商轉載，年報全文本輪未取得）"),
          ("h_gp", "毛利", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營業收入 − 營業成本"),
          ("h_opex", "營業費用（銷售＋管理＋研發）", "=0.889+5.543+8.189", "=1.060+6.352+8.556", "=2.334+10.195+11.428", "Interested-party",
           "FY2023、FY2024：銷售 889,024,421.63／1,059,676,776.41、管理 5,542,856,994.26／6,352,284,566.88、研發 8,188,767,532.85／8,555,957,431.46 元（" + AR24 + "）；FY2025 銷售 2,334、管理 10,195、研發 11,428 百萬元（" + GS + "）"),
          ("h_op", "核心營業利益", "=B5-B6", "=C5-C6", "=D5-D6", "Derived", "毛利 − 營業費用"),
          ("h_pbt", "利潤總額", "=0.0556*231.905", "=0.0599*268.795", 19.550, "Interested-party",
           "FY2023、FY2024＝資料商稅前利益率 5.56%、5.99% × 營收（" + SA_LXF + "；Derived）；FY2025＝19,550 百萬元（" + GS + "）；年報原文本輪未取得"),
          ("h_nonop", "業外（利潤總額 − 核心營業利益）", "=B8-B7", "=C8-C7", "=D8-D7", "Derived", "投資收益、財務費用、其他收益、減值、稅金及附加等"),
          ("h_tax", "所得稅費用", 0.642, 1.530, 1.380, "Interested-party", "FY2023 641,829,343.18、FY2024 1,529,694,922.93 元（" + AR24 + "）；FY2025 1,380 百萬元（" + GS + "）"),
          ("h_nci", "少數股東損益", "=B8-B10-B12", "=C8-C10-C12", 1.570, "Interested-party", "FY2023、FY2024＝利潤總額 − 所得稅 − 歸母淨利（Derived）；FY2025＝" + GS),
          ("h_ni", "歸屬母公司淨利", 10.953, 13.366, 16.600, "Verified", AR25S + "：10,952,656,702.16／13,365,651,026.16／16,599,769,785.64 元"),
          ("h_eps", "基本 EPS（元）", 1.54, 1.86, 2.29, "Verified", AR25S),
          ("h_da", "折舊攤銷（現金流量表補充資料）", "=9.620+0.176+0.233+0.467", "=10.330+0.240+0.260+0.318", 13.730, "Interested-party",
           "FY2023、FY2024：固定資產折舊、使用權資產折舊、無形資產攤銷、長期待攤費用攤銷（" + AR24 + "）；FY2025＝" + GS),
          ("h_cx", "購建長期資產支付的現金", NA, NA, 17.650, "Interested-party", "FY2025＝" + GS + "；FY2023、FY2024 未找到（年報現金流量表段落本輪未讀到）"),
          ("h_seg_ce", "消費性電子 營收（2025 年分類：含原電腦互聯）", "=197.183+7.492", "=224.094+9.002", 264.266, "Verified",
           "FY2025 2,642.66 億元（" + CSJ + "）；FY2023、FY2024＝原「消費性電子」＋「電腦互聯產品及精密組件」（" + AR24 + "；以 2025 年增 13.37% 回推一致）"),
          ("h_seg_com", "通訊與資料中心 營收（原通訊互聯產品及精密組件）", 14.538, 18.360, 24.568, "Verified", AR24 + "（FY2023、FY2024）；" + CSJ + "（FY2025）"),
          ("h_seg_auto", "汽車電子 營收（原汽車互聯產品及精密組件）", 9.252, 13.758, 39.255, "Verified", AR24 + "（FY2023、FY2024）；" + CSJ + "（FY2025，含萊尼）"),
          ("h_seg_oth", "其他 營收", 3.439, 3.581, "=332.344-264.266-24.568-39.255", "Derived", AR24 + "（FY2023、FY2024 其他連接器及其他業務）；FY2025＝合併 − 三分部")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方分部實績） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方營收構成（2025 年報分類：消費性電子、通訊與資料中心、汽車電子、其他；FY2023–FY2024 依 2024 年報產品別對應）與分部毛利率（十億元）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "2026 年 1–9 月", "標記", "來源", "來源誘因"])
    QD = [("消費性電子 營收", "=197.183+7.492", "=224.094+9.002", 264.266, "未揭露"), ("通訊與資料中心 營收", 14.538, 18.360, 24.568, "未揭露"),
          ("汽車電子 營收", 9.252, 13.758, 39.255, 50.970), ("其他 營收", 3.439, 3.581, "=332.344-264.266-24.568-39.255", "未揭露"),
          ("營業收入（合併）", 231.905, 268.795, 332.344, 285.012)]
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 6, "Verified"); Q.cell(i, 7, AR24 + "；" + CSJ + "；" + Q326 + "；汽車 1–9 月＝" + IR11)
    q = 3 + len(QD)
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCD": Q[f"{c}{q}"] = f"=ROUND({c}3+{c}4+{c}5+{c}6-{c}7,2)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "四分部 − 合併；FY2025 其他為殘差"); q += 1
    QO = [("分部毛利率：消費性電子（FY2023–FY2024 為原消費性電子，不含電腦）", 0.106, 0.091, 0.106),
          ("分部毛利率：通訊與資料中心", 0.156, 0.164, 0.184), ("分部毛利率：汽車電子", 0.159, 0.161, 0.1575),
          ("汽車電子占合併營收", "=B5/B7", "=C5/C7", "=D5/D7")]
    for row in QO:
        Q.cell(q, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(q, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
            c.number_format = "0.0%"
        if "占合併" in row[0]: Q.cell(q, 6, "Derived"); Q.cell(q, 7, "由營收相除")
        else: Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, "FY2023、FY2024＝" + AR24 + "（部分由營收與成本推算，Derived）；FY2025＝" + GS); Q.cell(q, 8, SELL + "；FY2025 為券商轉載年報數字")
        q += 1
    Q.cell(q, 1, "註：2025 年報把原「電腦互聯產品及精密組件」併入消費性電子（FY2024 224.09＋9.00＝233.10，× 1.1337＝264.27，與 2025 揭露一致）。公司不揭露分部營業利益。人形機器人營收未揭露（未找到），公司稱機器人屬消費性電子下的「物理 AI 硬體」；2026 年前三季機器人實際交付 6,000–7,000 台（未說明是否人形）。FY2023 的分部毛利率由 2024 年報各產品營收與成本推算（Derived）。")
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（人形機器人代工＝線 4 出貨 × 份額 × 代工比例 × 售價；汽車智能化＝線 2 中國智能內容市場年增）→ 官方分部（消費性電子與兩條子列、通訊與資料中心、汽車電子與兩條子列、其他）→ 標準損益表（中國企業會計準則；營業利益＝核心營業利益）→ 現金流（十億元；FY2023–FY2025 實績、FY2026＝1–9 月實績＋第四季假設、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["seg_ce", "s_ceo", "s_hum", "seg_com", "seg_auto", "s_aul", "s_aus", "seg_oth", "rev", "chk1", "chk2", "chk3", "gr", "cogs", "gp", "gm", "opex", "op", "opm",
            "op_pai", "op_auto", "op_hum", "op_core", "mrg_core", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "fcfad_x",
            "shipv", "hpxv", "icmg", "pai_rev", "paish", "paiop", "amrg", "pai_da", "pai_cx", "pai_dwc", "pai_fcff"]
    LAB = ["營收：消費性電子（官方分部）", "營收：消費性電子（不含人形；子列）", "營收：人形機器人代工（消費性電子子列；命題模組）", "營收：通訊與資料中心（官方分部）",
           "營收：汽車電子（官方分部）", "營收：汽車線束與連接器等（汽車電子子列；含萊尼）", "營收：汽車智能化產品（汽車電子子列；命題模組）", "營收：其他（官方分部）",
           "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：消費性電子子列合計 − 分部", "檢查：汽車電子子列合計 − 分部", "營收年增率", "營業成本", "毛利", "毛利率",
           "營業費用（銷售＋管理＋研發）", "營業利益", "營業利益率", "分部營業利益：實體 AI 分部（汽車電子＋人形代工）", "分部營業利益：汽車電子（Assumed 利益率）",
           "分部營業利益：人形機器人代工（Assumed 利益率）", "分部營業利益：實體 AI 以外各分部合計", "實體 AI 以外各分部營業利益率",
           "業外：投資收益、財務費用、其他收益與減值等（其他收入淨額）", "稅前利益（利潤總額）", "所得稅", "稅後淨利（含少數股東）", "少數股東損益",
           "稅後淨利（歸屬母公司）", "淨利率", "股數（百萬股）", "EPS（基本，元）", "淨利年增率", "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）",
           "股利", "自由現金流扣股利（收支關卡用）", "參考：自由現金流扣股利＋稅後業外（不進收支關卡）", "參考：全球人形出貨（線 4，台）", "參考：全尺寸人形每台售價（線 4，美元）",
           "參考：中國智能內容市場年增（線 2）", "參考：實體 AI 分部營收（汽車電子＋人形代工）", "參考：實體 AI 分部占合併營收", "參考：實體 AI 分部占合併營業利益",
           "參考：汽車電子營業利益率", "參考：實體 AI 分部折舊攤銷", "參考：實體 AI 分部資本支出", "參考：實體 AI 分部營運資金增加",
           "參考：實體 AI 分部 FCFF（進實體 AI 分部 DCF）"]
    assert len(KEYS) == len(LAB)
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            yy = str(y)[2:]
            if y <= 2025:
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("fin", "nonop"), ("pbt", "pbt"), ("tax", "tax"),
                              ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx"), ("seg_ce", "seg_ce"), ("seg_com", "seg_com"),
                              ("seg_auto", "seg_auto"), ("seg_oth", "seg_oth")):
                    w(k, f"=h_{hk}_{yy}")
                w("s_hum", 0); w("s_ceo", f"={cell('seg_ce')}-{cell('s_hum')}")
                w("s_aus", f"={cell('seg_auto')}*smart_sh"); w("s_aul", f"={cell('seg_auto')}-{cell('s_aus')}")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}*1000")
                w("chk1", f"=ROUND({cell('seg_ce')}+{cell('seg_com')}+{cell('seg_auto')}+{cell('seg_oth')}-{cell('rev')},2)")
                w("chk2", f"=ROUND({cell('s_ceo')}+{cell('s_hum')}-{cell('seg_ce')},6)"); w("chk3", f"=ROUND({cell('s_aul')}+{cell('s_aus')}-{cell('seg_auto')},6)")
                w("pai_rev", f"={cell('seg_auto')}+{cell('s_hum')}"); w("paish", f"={cell('pai_rev')}/{cell('rev')}")
                if y == 2023:
                    w("gr", "未取得（FY2022 原文未查）"); w("nig", "未取得（FY2022 原文未查）")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
                if y == 2025:
                    w("amrg", "=m_fy26_auto")
                continue
            w("shipv", f"=ship_fy{yy}_{'B' if y == 2026 else s}"); w("hpxv", f"={hpx(y, s)}")
            if y == 2026:
                w("s_hum", f"=ship_fy26_B*hshr_B*hcont_B*hpx_fy26*fx_usd/1E9*robx")
                w("seg_auto", "=q9_auto+q4_auto_py*(1+q4g_auto)")
                w("s_aus", f"={cell('seg_auto')}*smart_sh"); w("s_aul", f"={cell('seg_auto')}-{cell('s_aus')}")
                w("seg_com", "=h_seg_com_25*(1+g_fy26_com)")
                w("seg_oth", "=h_seg_oth_25*(1+g_fy26_oth)")
                w("rev", "=q9_rev+q4_rev_py*(1+q4_g)")
                w("seg_ce", f"={cell('rev')}-{cell('seg_com')}-{cell('seg_auto')}-{cell('seg_oth')}")
                w("s_ceo", f"={cell('seg_ce')}-{cell('s_hum')}")
                w("op", "=q9_core+q4_rev_py*(1+q4_g)*q4_m")
                w("amrg", "=m_fy26_auto")
                w("op_auto", f"={cell('seg_auto')}*{cell('amrg')}"); w("op_hum", f"={cell('s_hum')}*hmrg_B")
                w("op_core", f"={cell('op')}-{cell('op_auto')}-{cell('op_hum')}")
                w("gp", f"=gm_fy26*{cell('rev')}"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("fin", "=q9_pbt-q9_core+q4_nonop")
                w("nci", "=q9_nci+nci_fc/4")
                w("tax", f"=q9_tax+({cell('pbt')}-q9_pbt)*tax_w")
                w("dwc", "=dwc_fy26")
                w("pai_dwc", f"=auto_wc*({cell('pai_rev')}-{prev('pai_rev')})")
            else:
                w("s_hum", f"={cell('shipv')}*hshr_{s}*hcont_{s}*{cell('hpxv')}*fx_usd/1E9*robx")
                w("icmg", f"={icmg(y, s)}")
                w("s_aus", f"={prev('s_aus')}*(1+{cell('icmg')})*(1+ash_{s})")
                w("s_aul", f"={prev('s_aul')}*(1+g_aul_{s})")
                w("seg_auto", f"={cell('s_aul')}+{cell('s_aus')}")
                w("s_ceo", f"={prev('s_ceo')}*(1+g_ce_{s})")
                w("seg_ce", f"={cell('s_ceo')}+{cell('s_hum')}")
                w("seg_com", f"={prev('seg_com')}*(1+g_com_{s})")
                w("seg_oth", f"={prev('seg_oth')}*(1+g_oth_{s})")
                w("rev", f"={cell('seg_ce')}+{cell('seg_com')}+{cell('seg_auto')}+{cell('seg_oth')}")
                w("amrg", f"=m_fy26_auto+(mtgt_auto_{s}-m_fy26_auto)*{y - 2026}/6")
                w("op_auto", f"={cell('seg_auto')}*{cell('amrg')}"); w("op_hum", f"={cell('s_hum')}*hmrg_{s}")
                base = f"$F{R['mrg_core']}"
                w("op_core", f"=({base}+(mtgt_core_{s}-{base})*{y - 2026}/6+madj)*({cell('rev')}-{cell('pai_rev')})")
                w("op", f"={cell('op_core')}+{cell('op_auto')}+{cell('op_hum')}")
                w("opex", f"=$F{R['opex']}*(1+sga_el*({cell('rev')}/$F{R['rev']}-1))"); w("gp", f"={cell('op')}+{cell('opex')}")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_fc")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("pai_dwc", f"=auto_wc*({cell('pai_rev')}-{prev('pai_rev')})")
            w("pai_rev", f"={cell('seg_auto')}+{cell('s_hum')}")
            w("op_pai", f"={cell('op_auto')}+{cell('op_hum')}")
            w("chk1", f"=ROUND({cell('seg_ce')}+{cell('seg_com')}+{cell('seg_auto')}+{cell('seg_oth')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('s_ceo')}+{cell('s_hum')}-{cell('seg_ce')},6)"); w("chk3", f"=ROUND({cell('s_aul')}+{cell('s_aus')}-{cell('seg_auto')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("mrg_core", f"={cell('op_core')}/({cell('rev')}-{cell('pai_rev')})")
            w("opm", f"={cell('op')}/{cell('rev')}")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("div", f"=pay_r*{cell('ni')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("fcfad_x", f"={cell('fcfad')}+{cell('fin')}*(1-tax_w)")
            w("paish", f"={cell('pai_rev')}/{cell('rev')}")
            w("paiop", f"={cell('op_pai')}/{cell('op')}")
            w("pai_da", f"=auto_da*{cell('pai_rev')}"); w("pai_cx", f"=auto_cx*{cell('pai_rev')}")
            w("pai_fcff", f"=MAX(0,{cell('op_pai')})*(1-tax_w)+{cell('pai_da')}-{cell('pai_cx')}-{cell('pai_dwc')}")
        P.cell(R["icmg"], 2, "FY2023–FY2026 不用（FY2026 汽車電子以 1–9 月實績為起點）")
        P.cell(R["seg_ce"], 2, "FY2026＝全年營收錨點 − 其他分部（殘差）；FY2027 起＝子列合計")
        P.cell(R["s_hum"], 2, "命題模組：全球人形出貨（線 4）× 份額 × 代工比例 × 售價（線 4）× 匯率；FY2025 以前未揭露，列 0；FY2026 三情境同用基準值")
        P.cell(R["s_aus"], 2, "命題模組：FY2023–FY2026＝汽車電子 × 智能化占比（Assumed 拆分）；FY2027 起＝前一年 × 線 2 中國智能內容市場年增 ×（1＋份額變化）")
        P.cell(R["seg_auto"], 2, "FY2026＝1–9 月汽車業務營收（公司口頭揭露）＋2025 年第四季 ×(1＋年增)；FY2027 起＝子列合計")
        P.cell(R["rev"], 2, "FY2026＝1–9 月實績 ＋ 2025 年第四季 ×(1＋年增)；FY2027 起＝分部合計")
        P.cell(R["op"], 2, "核心營業利益（不含稅金及附加、財務費用、投資收益、公允價值變動、其他收益與減值）；FY2026＝1–9 月實績 ＋ 第四季營收 × 第四季利益率")
        P.cell(R["op_auto"], 2, "公司不揭露；營收 × Assumed 利益率（FY2026 起點線性收斂到 FY2032）")
        P.cell(R["gp"], 2, "FY2026＝毛利率假設 × 營收；FY2027 起＝營業利益 ＋ 營業費用（拆分用）")
        P.cell(R["fin"], 2, "FY2026＝1–9 月業外 ＋ 第四季假設；FY2027 起＝Assumed")
        P.cell(R["tax"], 2, "FY2026＝1–9 月實績 ＋ 第四季稅前 × 有效稅率；FY2027 起＝稅前 × 有效稅率")
        P.cell(R["sh"], 2, "FY2023–25＝淨利 ÷ EPS；FY2026 起＝評價日股數（期末股數，含 H 股與稀釋）")
        P.cell(R["fcff"], 2, "NOPAT＝核心營業利益 ×(1 − 有效稅率)；不含投資收益與利息（淨負債與長期投資另計）")
        P.cell(R["div"], 2, "配息率 × 歸屬母公司淨利")
        P.cell(R["fcfad_x"], 2, "只作對照：投資收益與利息不在 FCFF 內")
        for k in ("gr", "gm", "opm", "nim", "nig", "icmg", "paish", "paiop", "mrg_core", "amrg"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_pai_{s}", f"PL!$C${PR[s]['pai_rev']}:$L${PR[s]['pai_rev']}")

    # ---------------- DCF（實體 AI 分部） ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 實體 AI 分部（汽車電子＋人形機器人代工）標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），折現率＝集團 WACC＋分部溢酬，評價日 2026-09-30，明確期 FY2027–FY2032（期中慣例），終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (折現率 − g)；企業價值推到目標時點"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億元）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息負債＋租賃）"; D["B5"] = "=debt_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "集團 WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "實體 AI 分部折現率＝集團 WACC＋分部溢酬"; D["B9"] = "=wacc+rp_pai"; dn("wacc_pai", "DCF!$B$9")
    D["A10"] = "RONIC"; D["B10"] = "=wacc_pai+ronic_sp"; dn("ronic", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_w))/((px*sh_v/1000)+debt_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9, 10) else "#,##0.0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（實體 AI 分部營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op_pai']}"; D[f"{c}{b+1}"] = f"=MAX(0,{c}{b})*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['pai_da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['pai_cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['pai_dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['pai_fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc_pai)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc_pai-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc_pai)^(stub_frac+6)"),
                 ("企業價值 EV（評價日，十億元）", f"=B{t}+B{t+3}"),
                 ("企業價值推到目標時點（×(1＋折現率)^t）", f"=B{t+4}*(1+wacc_pai)^t_tgt"),
                 ("每股（目標時點，未扣控股折價，元）", f"=B{t+5}/sh_v*1000"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+7}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(折現率 − g) 的企業價值推到目標時點", f"=(B{t}+G{b+5}*(1+g_tv)/(wacc_pai-g_tv)/(1+wacc_pai)^(stub_frac+6))*(1+wacc_pai)^t_tgt"),
                 ("檢查：終值假設是否自洽（終端年 EBIT 為負時不自洽）", f"=IF(G{b}<0,\"終值假設不自洽，該情境 DCF 不作估值依據\",\"自洽\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(evt=t + 5, ev=t + 4, tvs=t + 7, alt=t + 10, chk=b + 6, ps=t + 6)
        dn(f"pai_ev_{s}", f"DCF!$B${t+5}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val（分部加總） ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 分部加總（第六批補充第 2 節指定、第五批補充第 2 節做法）：實體 AI 分部（汽車電子＋人形機器人代工）DCF ＋ 實體 AI 以外分部倍數 × FY2028 稅後營業利益（目標時點 2027 年 12 月的未來 12 個月） ＋ 長期投資（帳面 × 計價倍數）＋ 淨現金（為負＝淨負債）− 少數股東權益（帳面）− 控股折價；三情境 25／50／25；混用時點：實體 AI 分部 EV 推到目標時點、淨負債與投資為 2026-09-30 帳面、其他分部用 FY2028；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note="", wsum=True):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        if wsum: V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    B_ = PR["B"]
    r_pai = vrow("實體 AI 分部（汽車電子＋人形代工）DCF 企業價值，推到目標時點（十億元）", [f"=pai_ev_{s}" for s in SC], "DCF 頁；折現率＝集團 WACC＋分部溢酬")
    r_m = vrow("實體 AI 以外分部企業價值倍數（× 稅後營業利益）", [f"=(evm_{s}+evm_adj)*rel_k" for s in SC], "同業企業價值 ÷ 稅後營業利益的第三四分位數／中位數／第一四分位數對應情境 A／B／C（Analogy）")
    r_e = vrow("實體 AI 以外分部 FY2028 稅後營業利益（十億元）", [f"=PL!H{PR[s]['op_core']}*(1-tax_w)" for s in SC], "取用年度 FY2028：目標價是 12 個月後的價格，屆時的未來 12 個月約等於 FY2028，與實體 AI 分部 DCF 推到同一時點；同業倍數也是以今日股價 ÷ 未來 12 個月盈餘")
    r_oth = vrow("實體 AI 以外分部企業價值（十億元）", [f"={L}{r_m}*{L}{r_e}" for L in "BCD"])
    r_inv = vrow("長期投資（權益法投資以收益化計價＋其他權益與金融投資帳面；十億元）", [f"=pe_{q}*eqinc+oth_inv" for q in ("q3", "med", "q1")], "權益法：同業 P/E 第三四分位數／中位數／第一四分位數 × 年化權益法收益（被投資公司多非上市，市值無法取得）；帳面 16.10 只作對照")
    r_nc = vrow("淨現金（現金類資產 − 有息負債與租賃；為負＝淨負債；十億元）", ["=cash_v-restr_v+tfa_v+ltd_k*cnca_v-debt_v+q4_fcf"] * 3, "2026-09-30 帳面＋第四季自由現金流（營運資金季節性回收）；現金類＝貨幣資金 − 受限資金＋交易性金融資產（＋一年內到期的非流動資產 × 計入比例）")
    r_mi = vrow("減：少數股東權益（帳面值；十億元）", ["=-mi_v"] * 3)
    r_hd = vrow("減：控股折價（× 分部價值與長期投資合計；十億元）", [f"=-hold_d*({L}{r_pai}+{L}{r_oth}+{L}{r_inv})" for L in "BCD"], "Assumed；基準 5%（0–15%）")
    r_eq = vrow("股權價值合計（十億元）", [f"={L}{r_pai}+{L}{r_oth}+{L}{r_inv}+{L}{r_nc}+{L}{r_mi}+{L}{r_hd}" for L in "BCD"])
    r_tps = vrow("各情境分部加總每股價值（元）", [f"={L}{r_eq}/sh_v*1000" for L in "BCD"], "＝各情境目標價")
    r_pr = vrow("其中：實體 AI 分部每股（扣控股折價，元）", [f"={L}{r_pai}*(1-hold_d)/sh_v*1000" for L in "BCD"])
    r_po = vrow("其中：實體 AI 以外分部每股（扣控股折價，元）", [f"={L}{r_oth}*(1-hold_d)/sh_v*1000" for L in "BCD"])
    r_pc = vrow("其中：淨負債、長期投資與少數股東每股（元）", [f"=({L}{r_nc}+{L}{r_inv}*(1-hold_d)+{L}{r_mi})/sh_v*1000" for L in "BCD"])
    r_ck = vrow("檢查：每股三項合計 − 每股價值（應為 0）", [f"=ROUND({L}{r_pr}+{L}{r_po}+{L}{r_pc}-{L}{r_tps},9)" for L in "BCD"], "", wsum=False)
    r_alt1 = vrow("對照：其他分部改用同業 P/E 當企業價值倍數的代理（舊口徑；每股，元）", [f"={L}{r_tps}+(pe_{q}-{L}{r_m})*{L}{r_e}*(1-hold_d)/sh_v*1000" for L, q in zip("BCD", ("q3", "med", "q1"))], "只作對照，不進目標價：P/E 是股權倍數，用在淨負債大的公司再扣淨負債會偏低")
    r_alt2 = vrow("對照：股權口徑（同業 P/E ×（FY2028 歸母淨利 − 實體 AI 稅後營業利益）＋實體 AI 分部 EV，扣控股折價；每股，元）", [f"=(pe_{q}*(PL!H{PR[s]['ni']}-PL!H{PR[s]['op_pai']}*(1-tax_w))+{L}{r_pai})*(1-hold_d)/sh_v*1000" for L, q, s in zip("BCD", ("q3", "med", "q1"), SC)], "只作對照，不進目標價：淨負債、權益法收益與少數股東已含在歸母淨利（利息、投資收益、少數股東損益），不另加減")
    r_alt3 = vrow("對照：年度口徑改用 FY2027 稅後營業利益（舊口徑；每股，元）", [f"={L}{r_tps}+{L}{r_m}*(PL!G{PR[s]['op_core']}-PL!H{PR[s]['op_core']})*(1-tax_w)*(1-hold_d)/sh_v*1000" for L, s in zip("BCD", SC)], "只作對照，不進目標價")
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元；分部加總每股價值，情境加權）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_pait = one("實體 AI 分部（汽車電子＋人形代工）每股價值（情境加權，元）", f"=E{r_pr}")
    r_otht = one("實體 AI 以外分部（同業倍數）每股價值（情境加權，元）", f"=E{r_po}")
    r_cnt = one("淨負債、長期投資與少數股東每股（情境加權，元）", f"=E{r_pc}")
    r_cons = one("市場共識目標價（賣方 20 位平均；資料商 2026-10-16 頁面）", "=cons_tp", "只作對照（Interested-party；第三季報前）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（集團；十億元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）；權益法投資收到的現金股利未計入（金額未找到）")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{B_['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_gx = one("參考：收支關卡另算（FCFF 扣股利＋稅後業外；情境 B）", f"=SUM(PL!F{B_['fcfad_x']}:J{B_['fcfad_x']})", "不進判定；投資收益與利息不在 FCFF 內")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.00"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0.00"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_pd1 = one("期間：模型折現（評價日 2026-09-30 → 目標時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("集團 WACC／ke／實體 AI 分部折現率／g", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(wacc_pai,"0.00%")&"／"&TEXT(g_tv,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{r_tp}/PL!H{B_['eps']}", "分母：模型情境 B FY2028 EPS（目標時點的未來 12 個月）")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027")
    r_evx = one("現價隱含實體 AI 以外分部倍數（其他項目照情境 B）", f"=(px*sh_v/1000-C{r_nc}-C{r_inv}*(1-hold_d)-C{r_mi}-C{r_pai}*(1-hold_d))/(1-hold_d)/C{r_e}", "閉式換算（只動倍數）；同 Recon 反解")
    r_alt1t = one("對照：舊口徑（P/E 當企業價值代理）加權每股價值", f"=E{r_alt1}")
    r_alt2t = one("對照：股權口徑加權每股價值", f"=E{r_alt2}")
    r_alt2u = one("對照：股權口徑相對現價", f"=B{r_alt2t}/px-1")
    r_alt3t = one("對照：年度口徑改用 FY2027 的加權目標價（舊口徑，不進評等）", f"=E{r_alt3}")
    r_pex = one("對照：同業 P/E 中位數 × 情境 B FY2028 EPS（整家公司 Comparable，不進目標價）", f"=pe_med*PL!H{B_['eps']}", "同業 P/E 直接套在含利息、投資收益與少數股東後的每股盈餘；分部加總把同一倍數當作企業價值 ÷ 稅後營業利益的代理再扣淨負債，淨負債大時較低")
    r_pexu = one("對照：上列相對現價", f"=B{r_pex}/px-1")
    r_pb = one("現價 ÷ 每股淨資產（2026-09-30）", "=px/(bv_v/sh_v*1000)", "只作對照")
    r_tvb = one("實體 AI 分部 DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_tvok = one("實體 AI 分部 DCF 終值假設（情境 C）", f"=DCF!B{DR['C']['tvs'] + 4}", "DCF 標準規格第 4 節")
    r_pai1 = one("實體 AI 分部（汽車電子＋人形代工）占 FY2025 合併營收", f"=PL!E{B_['paish']}", "實績（人形代工 FY2025 未揭露，列 0）")
    r_pai1b = one("實體 AI 分部占 FY2026 合併營收（情境 B）", f"=PL!F{B_['paish']}", "FY2026＝1–9 月實績＋第四季假設")
    r_pai2 = one("實體 AI 分部占估值比重（扣折價後分部價值 ÷ 股權價值合計，情境加權）", f"=E{r_pai}*(1-hold_d)/E{r_eq}")
    r_pai3 = one("實體 AI 分部占營業價值比重（÷ 分部價值合計，情境加權）", f"=E{r_pai}/(E{r_pai}+E{r_oth})")
    r_pai4 = one("實體 AI 分部價值由情境 C 到情境 A 的每股變動（元）", f"=B{r_pr}-D{r_pr}")
    r_pai5 = one("同上，占加權目標價", f"=B{r_pai4}/B{r_tp}")
    r_pai6 = one("實體 AI 分部占情境 B FY2027 合併營業利益", f"=PL!G{B_['paiop']}")
    r_hum7 = one("人形機器人代工占情境 B FY2030 實體 AI 分部營收", f"=PL!J{B_['s_hum']}/PL!J{B_['pai_rev']}", "其餘為汽車電子")
    for rr_ in [r_up, r_pexu, r_alt2u, r_pai1, r_pai1b, r_pai2, r_pai3, r_pai5, r_pai6, r_tvb, r_hum7]: V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_pai, r_e, r_oth, r_inv, r_nc, r_mi, r_hd, r_eq):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tps, r_pr, r_po, r_pc, r_alt1, r_alt2, r_alt3):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_tp, r_pait, r_otht, r_cnt): V[f"B{rr_}"].number_format = "#,##0.00"
    vr += 1
    V.cell(vr, 1, "分部表（情境 B；第五批補充第 2 節）").font = BOLD; vr += 1
    hdr(V, vr, ["分部或項目", "價值（十億元，情境 B）", "占股權價值合計", "方法", "來源標記", "說明"]); r_th = vr; vr += 1
    seg_rows = [("汽車電子＋人形機器人代工（實體 AI 分部）", f"=C{r_pai}", "DCF（FCFF；集團 WACC＋分部溢酬）", "Assumed", "營收讀線 2、線 4（Derived）；利益率 Assumed"),
                ("實體 AI 以外分部（消費性電子、通訊與資料中心、其他）", f"=C{r_oth}", "同業企業價值 ÷ 稅後營業利益中位數 × FY2028 稅後營業利益", "Analogy", "倍數 Analogy（同業 5 家，同日收盤）；營業利益 Derived"),
                ("長期投資", f"=C{r_inv}", "權益法：同業 P/E 中位數 × 年化權益法收益；其他投資帳面", "Analogy", "被投資公司多非上市；帳面 16.10 只作對照"),
                ("淨現金（負值＝淨負債）", f"=C{r_nc}", "帳面現金類 − 有息負債與租賃＋第四季自由現金流", "Derived", "2026-09-30 季報＋第四季回收（假設）；一年內到期的非流動資產基準不計"),
                ("少數股東權益", f"=C{r_mi}", "帳面值", "Verified", ""),
                ("控股折價", f"=C{r_hd}", "分部與投資合計 × 5%", "Assumed", "區間 0–15%"),
                ("股權價值合計", f"=C{r_eq}", "加總", "Derived", "")]
    r_ts = vr
    for lab, f, m, tg, note in seg_rows:
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 3, f"=B{vr}/$B${r_ts + len(seg_rows) - 1}"); V.cell(vr, 4, m); V.cell(vr, 5, tg); V.cell(vr, 6, note)
        V[f"B{vr}"].number_format = "#,##0.0"; V[f"C{vr}"].number_format = "0.0%"; vr += 1
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, pait=r_pait, otht=r_otht, cnt=r_cnt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, tps=r_tps, pai=r_pai, m=r_m, e=r_e, oth=r_oth,
              inv=r_inv, nc=r_nc, mi=r_mi, hd=r_hd, eq=r_eq, pr=r_pr, po=r_po, pc=r_pc, pd1=r_pd1, pd2=r_pd2, pe=r_pe, pe1=r_pe1, evx=r_evx, gj=r_gj, cons=r_cons, wk=r_wk, gx=r_gx,
              pex=r_pex, pexu=r_pexu, alt1=r_alt1t, alt2=r_alt2t, alt3=r_alt3t, alt2u=r_alt2u, pai1=r_pai1, pai1b=r_pai1b, pai2=r_pai2, pai3=r_pai3, pai4=r_pai4, pai5=r_pai5, pai6=r_pai6, hum7=r_hum7, pb=r_pb, tvb=r_tvb, tvok=r_tvok, gchk=r_gchk, th=r_th, ts=r_ts, px=r_px)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與 1–9 月實績、公司預告、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "實績或共識", "差", "說明"])
    rc = [("FY2026 營收 vs 1–9 月實績 ÷ 前一年 1–9 月占全年比例（年化推算）", f"=PL!F{B_['rev']}", "=q9_rev/(q9_rev_py/h_rev_25)", "年化推算＝285.0 ÷ (220.9 ÷ 332.3)；只作量級核對"),
          ("FY2026 歸屬母公司淨利 vs 公司預告下限", f"=PL!F{B_['ni']}", "=ref_ni_lo", "公司預告 190.90–199.20 億元（Interested-party）"),
          ("FY2026 歸屬母公司淨利 vs 公司預告上限", f"=PL!F{B_['ni']}", "=ref_ni_hi", ""),
          ("FY2026 汽車電子營收 vs 1–9 月 × 前一年全年 ÷ 前一年 1–9 月（年化推算）", f"=PL!F{B_['seg_auto']}", "=q9_auto*h_seg_auto_25/q9_auto_py", "2025 年下半年萊尼併表，年化推算偏高，只作量級核對"),
          ("FY2027 EPS（模型 B）vs 國盛證券 2027E（2026-04，H 股發行前）", f"=PL!G{B_['eps']}", "=ref_gs_eps27", "券商股數未含 H 股；財報前，只作歷史對照"),
          ("FY2027 EPS（模型 B）vs 資料商隱含 NTM EPS（2026-10）", f"=PL!G{B_['eps']}", "=44.67/ref_pe_lx", "資料商前瞻 P/E 13.30、股價 44.67（2026-10-16）；第三季報前，只作歷史對照"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 20 位平均（資料商 2026-10-16，第三季報前；只作歷史對照）"),
          ("現價隱含實體 AI 以外分部倍數 vs 情境 B 倍數", f"=Val!B{r_evx}", "=evm_B", "閉式換算；反解見下")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置腳本以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "實體 AI 分部每股", "實體 AI 分部每股相對基準", "估值評等", "收支關卡（情境 B，十億元）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["pai"]); SE.cell(sr, 7, (cs["pai"] / sens["base"]["pai"] - 1) if sens["base"]["pai"] else 0); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0.00"; SE[f"F{sr}"].number_format = "#,##0.00"; SE[f"I{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：毛利率與營業費用彈性的案例對目標價為零（營業利益另行推導，毛利與費用只是拆分）；業外、配息率、FY2026 營運資金、少數股東損益只影響淨利或收支關卡（最右欄），不影響分部加總（淨負債以評價日帳面加第四季自由現金流計）。線 2、線 4 的情境 B 列不另設區間（線模型低／高已作情境 C／A）。WACC 9% 一案：集團 WACC 設為 9%（實體 AI 分部折現率＝9%＋分部溢酬）。同業倍數 evm_A、evm_C 由同業四分位數公式決定，不另設區間（evm_B 與 evm_adj 已涵蓋）。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品「下游取數」頁；與線模型不一致的自設值標明理由）；末段為大型集團說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = []
    for y in range(2026, 2033):
        v = LV4[f"SHIP_{y}"]
        rec.append((f"全球人形出貨 {y}（低／基準／高）", "4", f"{v[0]/1e4:,.1f} 萬／{v[1]/1e4:,.1f} 萬／{v[2]/1e4:,.1f} 萬", "台", "全球、含小型機",
                    f"{L4} 下游取數!C{v[3]}、D{v[3]}、E{v[3]}（代號 SHIP_{y}）", "Derived", f"In ship_fy{str(y)[2:]}_C／_B／_A → PL 人形機器人代工營收", "一致（照取；FY2026 三情境同用基準）"))
    for y in (2026, 2028, 2030, 2035):
        v = LV4[f"HUM_PRICE_{y}"]
        val = f"{v[1]:,.0f}" if y == 2026 else f"{v[0]:,.0f}／{v[1]:,.0f}／{v[2]:,.0f}"
        rec.append((f"全尺寸人形每台售價 {y}（低出貨／基準／高出貨）", "4", val, "美元/台", "學習曲線", f"{L4} 下游取數!C{v[3]}–E{v[3]}（代號 HUM_PRICE_{y}）", "Derived",
                    "In hpx_fy* → PL 人形代工營收（其餘年度幾何內插）", "一致（照取；內插年度為本模型計算）"))
    for y in (2026, 2030, 2032):
        v = LV2[y]
        rec.append((f"中國智能內容市場 {y}（低／基準／高）", "2", f"{v[0]:,.2f}／{v[1]:,.2f}／{v[2]:,.2f}", "十億美元", "每車智能內容 × 中國新車",
                    f"{L2} 下游取數!C{v[3]}、D{v[3]}、E{v[3]}（名稱「中國智能內容市場」）", "Derived", f"In icm_fy{str(y)[2:]}_C／_B／_A → PL 汽車智能化產品年增", "一致（照取；只用年增率）"))
    rec += [("立訊人形代工份額（hshr_A／B／C）", "4", "10%／5%／1%", "%", "自設", "線 4 無個別廠商份額", "Assumed", "PL 人形代工營收", "自設（線模型無對應）"),
            ("代工營收占整機售價（hcont_A／B／C）", "4", "75%／50%／25%", "%", "自設", "線 4 製造成本 ÷ 售價約 0.75 作上限參考（HUM_MFG_2026 ÷ HUM_PRICE_2026）", "Assumed", "PL 人形代工營收", "自設（線模型無代工口徑）"),
            ("汽車智能化產品占汽車電子（smart_sh）", "2", "20%（10%–30%）", "%", "自設", "公司未揭露（未找到）", "Assumed", "PL 汽車電子子列拆分", "自設（線模型無對應）"),
            ("汽車智能化份額年變化（ash_A／B／C）", "2", "+5%／0%／−5%", "%/年", "自設", "線 2 無個別廠商份額", "Assumed", "PL 汽車智能化產品", "自設"),
            ("汽車線束與連接器等年增（g_aul_A／B／C）", "2", "6%／3%／−2%", "%/年", "自設", "線 2 不涵蓋線束與連接器（智能內容口徑只含感測、運算、授權、線控）", "Assumed", "PL 汽車線束與連接器等", "線模型沒有對應變數"),
            ("FY2026 汽車電子營收", "2", "1–9 月 509.70 億元＋第四季假設", "十億元", "公司口頭揭露", IR11, "Interested-party", "PL FY2026 汽車電子", "未讀線模型（以公司實績為起點）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "大型集團說明（第五批補充第 2、3、5 點）").font = BOLD; m += 1
    divs = [("實體 AI 分部（汽車電子＋人形代工）占 FY2025 實績營收", f"=Val!B{r_pai1}", "Derived", "Val 頁", "年報：汽車電子 392.55 ÷ 合併 3,323.44 億元；人形代工未揭露", "0.0%"),
            ("實體 AI 分部占 FY2026 營收（情境 B）", f"=Val!B{r_pai1b}", "Derived", "Val 頁", "汽車 1–9 月 509.70 億元（萊尼全年併表）", "0.0%"),
            ("實體 AI 分部占估值比重（扣折價後分部價值 ÷ 股權價值合計）", f"=Val!B{r_pai2}", "Derived", "Val 頁", "股權價值已扣淨負債，比重以股權價值合計為分母", "0.0%"),
            ("實體 AI 分部占營業價值比重（÷ 分部價值合計，不含淨負債）", f"=Val!B{r_pai3}", "Derived", "Val 頁", "", "0.0%"),
            ("實體 AI 分部價值由情境 C 到情境 A 的每股變動（元）", f"=Val!B{r_pai4}", "Derived", "Val 頁", "其他分部與淨負債不變時", "0.00"),
            ("評等主要由哪個分部決定", f'="實體 AI 以外分部（消費性電子為主；同業倍數 × FY2028 稅後營業利益）與淨負債；實體 AI 分部占營業價值約 "&TEXT(Val!B{r_pai3},"0.0%")', "Derived", "Val 頁", "評等不反映人形機器人前景", "")]
    for lab, f, tg, wh, note, fmt in divs:
        RE.cell(m, 1, lab); RE.cell(m, 3, f); RE.cell(m, 7, tg); RE.cell(m, 8, wh); RE.cell(m, 9, note)
        if fmt: RE[f"C{m}"].number_format = fmt
        m += 1
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("單一大客戶（蘋果）集中：消費性電子約占營收八成", "部分（g_ce、mtgt_core 情境 C）", "客戶占比未揭露（未找到）；未建單一客戶流失的尾端情境", "蘋果手機與穿戴出貨、立訊消費性電子營收年增"),
             ("同業企業價值倍數", "是（evm 區間、evm_adj）", "Analogy；同業 5 家，Recon 列現價隱含倍數", "鴻海、LG Innotek、舜宇、貿聯、台達電同日倍數"),
             ("淨負債擴大與營運資金占用（2026 年前三季經營現金流為負）", "是（dwc_fy26、fc_wc）", "淨負債約占股權價值的兩成以上", "季報短期借款、存貨、應收帳款"),
             ("匯兌損失（2026 年前三季約 28.66 億元）", "部分（q4_nonop、nonop）", "業外不影響分部加總估值", "人民幣兌美元、季度財務費用"),
             ("萊尼整合與歐洲車廠減產", "是（g_aul、mtgt_auto 情境 C）", "情境 C：線束年減 2%、利益率 3.5%", "汽車業務季營收、萊尼重整進度"),
             ("人形整機廠不外包組裝", "是（hshr、hcont 情境 C、robx 低案 0）", "人形代工占估值小", "Tesla、中國整機廠量產與代工公告；立訊機器人交付口徑"),
             ("美國關稅與海外建廠（越南、墨西哥）", "否", "未逐年建模；缺關稅情境證據", "海外廠產能利用率、美國關稅稅率"),
             ("權益法投資的價值與股利（長期股權投資帳面 16.1、年化收益約 5.3）", "是（eqinc 3.0–6.5；三情境用同業 P/E 區間）", "被投資公司多非上市，市值與收到的股利未找到", "年報長期股權投資附註"),
             ("H 股與 A 股價差", "否", "以 A 股價格計全部股數；H 股收盤不在收盤檔（2026-10 約 45.34 港元，未查核）", "02475.HK 收盤")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([AR25S, AR24, Q326, H126, CB1, CB2, CSJ, GS, IR11, SINA, IFH, SA_LX, SA_LXF, YCL, YCL0, S_RF, S_CRP, BZ,
                            L4 + "（下游取數：SHIP_<年>、HUM_PRICE_<年>）", L2 + "（下游取數：中國智能內容市場）"] +
                           [f"{rel}（同業 {nm} 情境 B FY2027 EPS，PL 頁）" for nm, rel in PEERM.values()] +
                           ["physical_ai/map/profiles/002475.md（公司檔案；背景，數字未作依據）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"立訊精密 Luxshare Precision（002475.SZ）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（最新財報：2026 年第三季報 2026-10-29；2025 年年報 2026-04-15）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：立訊是以蘋果消費性電子組裝為主的精密製造集團（消費性電子約占營收八成，另有通訊與資料中心、汽車電子），實體 AI 部分是併入萊尼後的汽車電子與早期的人形機器人代工，合計約占營收一成多、利益率低；股價由消費性電子與資料中心互連的盈餘與倍數決定，人形機器人對每股影響很小"
    RD["A4"] = (f'="在實體 AI 以外分部企業價值倍數 "&TEXT(evm_B,"0.0")&" 倍（情境 B；同業 5 家企業價值 ÷ 稅後營業利益中位數，Analogy）、權益法投資以同業 P/E × 年化收益 "&TEXT(eqinc,"0.00")&" 十億元計價、實體 AI 以外分部 FY2032 核心營業利益率 "&TEXT(mtgt_core_B,"0.0%")&"、汽車電子 FY2032 利益率 "&TEXT(mtgt_auto_B,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 元（其中實體 AI 分部 "&TEXT(Val!B{r_pait},"0.00")&"、實體 AI 以外分部 "&TEXT(Val!B{r_otht},"0.00")&"、淨負債與投資扣少數股東 "&TEXT(Val!B{r_cnt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 FCFF 扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。現價隱含實體 AI 以外分部倍數 "&TEXT(Val!B{r_evx},"0.0")&" 倍（情境 B 其他項目不變）"'
    RD["A6"] = "失效條件（可觀察）：2027-04 年報 FY2026 核心營業利益率低於 4.2% 或消費性電子營收年增轉負；同業（鴻海、LG Innotek、舜宇、貿聯、台達電）同日企業價值 ÷ 稅後營業利益中位數低於 9 倍或高於 14 倍；權益法投資收益年化低於 3.0 十億元；淨負債（有息負債 − 現金類資產）較 2026-09-30 再增加三成以上；汽車業務全年營收年增低於 0%（併表後）"
    RD["A7"] = (f'="大型集團（分部估值併回集團）：實體 AI 分部（汽車電子＋人形機器人代工）占 FY2025 營收 "&TEXT(Val!B{r_pai1},"0.0%")&"、占估值約 "&TEXT(Val!B{r_pai2},"0.0%")&"（占營業價值 "&TEXT(Val!B{r_pai3},"0.0%")&"）；實體 AI 分部價值由情境 C 到情境 A，每股價值變動 "&TEXT(Val!B{r_pai4},"0.00")&" 元（加權目標價的 "&TEXT(Val!B{r_pai5},"0.0%")&"）。評等主要由實體 AI 以外分部（消費性電子為主）的倍數與盈餘及淨負債決定；實體 AI 分部的價值幾乎全來自汽車電子，人形機器人代工影響很小，評等不反映人形機器人前景。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：消費性電子與資料中心互連的盈餘能否支持高於現價的價值？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.00")&" 元，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍；現價隱含實體 AI 以外分部倍數 "&TEXT(Val!B{r_evx},"0.0")&" 倍，對照本模型情境 B 的 "&TEXT(evm_B,"0.0")&" 倍。問：汽車與人形機器人有多重要？答：實體 AI 分部占營業價值約 "&TEXT(Val!B{r_pai3},"0.0%")&"，情境 A 與 C 相差每股 "&TEXT(Val!B{r_pai4},"0.00")&" 元；人形代工占情境 B FY2030 實體 AI 分部營收 "&TEXT(Val!B{r_hum7},"0.0%")&"（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    return "file://" + os.path.join(tempfile.gettempdir(), "lo_luxshare")

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 16):
        chunk = srcs[i:i + 16]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_luxshare"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, pai=V[f"B{VR['pait']}"].value, oth=V[f"B{VR['otht']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value, wacc=wb["DCF"]["B7"].value)
    if DR:
        I = wb["In"]; w = {}; hd = None; sh = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "hold_d": hd = row[4]
            if row[0] == "sh_v": sh = row[4]
        alt = sum(w[s] * (wb["DCF"][f"B{DR[s]['alt']}"].value - wb["DCF"][f"B{DR[s]['evt']}"].value) for s in SC)
        d["alt_tp"] = d["tp"] + alt * (1 - hd) / sh * 1000
        d["alt_pai"] = d["pai"] + alt * (1 - hd) / sh * 1000
    return d

def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="luxshare_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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

DRV = {"q4_g": "2026 第四季營收年增", "q4_m": "2026 第四季核心營業利益率", "q4_nonop": "2026 第四季業外", "q4g_auto": "2026 第四季汽車業務營收年增",
       "g_fy26_com": "FY2026 通訊與資料中心營收年增", "g_fy26_oth": "FY2026「其他」營收年增", "gm_fy26": "FY2026 毛利率", "dwc_fy26": "FY2026 營運資金增加",
       "hshr_B": "人形代工份額（情境 B）", "hcont_B": "代工營收占整機售價（情境 B）", "hmrg_B": "人形代工營業利益率（情境 B）", "robx": "人形代工營收水準乘數",
       "smart_sh": "汽車智能化產品占比", "ash_B": "汽車智能化份額年變化（情境 B）", "g_aul_B": "汽車線束與連接器等年增（情境 B）",
       "m_fy26_auto": "FY2026 汽車電子利益率", "mtgt_auto_B": "汽車電子 FY2032 利益率（情境 B）", "auto_da": "實體 AI 分部折舊 ÷ 營收",
       "auto_cx": "實體 AI 分部資本支出 ÷ 營收", "auto_wc": "實體 AI 分部營運資金 ÷ 營收增量", "rp_pai": "實體 AI 分部折現率溢酬",
       "g_ce_B": "消費性電子營收年增（情境 B）", "g_com_B": "通訊與資料中心營收年增（情境 B）", "g_oth_B": "「其他」營收年增（情境 B）",
       "mtgt_core_B": "實體 AI 以外分部 FY2032 利益率（情境 B）", "madj": "實體 AI 以外分部利益率額外調整", "sga_el": "營業費用彈性",
       "nonop": "業外（FY2027 起）", "tax_w": "有效稅率", "nci_fc": "少數股東損益", "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "營運資金 ÷ 營收增量",
       "pay_r": "配息率", "sh_trs": "庫藏股股數", "ltd_k": "一年內到期的非流動資產計入淨現金（長期定存）", "eqinc": "權益法投資收益（年化）", "dil_r": "潛在稀釋（可轉債全計）", "hold_d": "控股折價",
       "erp": "股權風險溢酬", "beta": "β", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − 折現率",
       "wacc_adj": "WACC 調整", "q4_fcf": "2026 年第四季自由現金流", "evm_B": "實體 AI 以外分部企業價值倍數（情境 B）", "evm_adj": "倍數調整（三情境同動）"}
BETA_B = statistics.median([0.67 * 1.20 + 0.33, 0.67 * statistics.median([1.28, 1.14, 0.25, 0.53, 1.50]) + 0.33])
CASES = [(r[0], DRV[r[0]]) for r in ROWS if r[0] != "sec" and (r[3] is not None or r[5] is not None)]


def solve_batch(key, lo, hi, targets):
    import numpy as np
    xs = list(np.linspace(lo, hi, 13))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 5)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(5)]
        j = next(i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"])
        f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{L}{PR[s]['fcfad']}"].value for L in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)?$", f)) and (not re.search(r":PL\d+", f)) and re.search(r":\$?J\$?\d+\)$", f) is not None and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = BETA_B if k == "beta" else None
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    w9 = 0.09 - base["wacc"]
    r9 = run_cases([("w9", {"wacc_adj": w9})])["w9"]
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    cases.append(dict(drv="WACC 9%（集團 WACC＝9%；實體 AI 分部折現率＝9%＋分部溢酬）", set=f"wacc_adj＝{w9:.4f}", key="wacc_adj", **r9))
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（實體 AI 分部終值＝FCFF(FY2032)×(1＋g)÷(折現率 − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], pai=base["alt_pai"], oth=base["oth"], up=up_, rt=rating(up_), gate=base["gate"], wacc=base["wacc"]))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 2), c["rt"], round(c["gate"], 1))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("evm_adj", 0.0, -10.0, 20.0, "實體 AI 以外分部企業價值倍數調整（三情境同動，其他不變，整本重算）；基準倍數 A／B／C＝同業第三四分位數／中位數／第一四分位數"),
                                    ("madj", 0.0, -0.04, 0.06, "FY2027 起實體 AI 以外分部核心營業利益率額外調整（三情境同動）"),
                                    ("robx", 1.0, 0.0, 40.0, "人形機器人代工營收水準乘數（三情境同動）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), w9=r9)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    json.dump(revs, open(os.path.join(HERE, "revs.json"), "w"), ensure_ascii=False, indent=1)
    finalize(sens, revs)


def finalize(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="luxsharef_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    gc = gate_check(OUT, VR, PR)
    for s, f, v, five, ok in gc: print("收支關卡檢查", s, f, round(v, 3), round(five, 3), "通過" if ok else "不符")
    assert all(g[4] for g in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    json.dump(dict(company="luxshare", ticker="002475.SZ", model_sheet="Q",
                   official_segments=[dict(name=n, label=f"{n} 營收", period="FY2025 實績", value=v, unit="十億元", source=CSJ)
                                      for n, v in (("消費性電子", 264.266), ("通訊與資料中心", 24.568), ("汽車電子", 39.255), ("其他", 4.255))],
                   sublines=[],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）"],
                   note="2025 年報分業務營收三項（消費性電子、汽車電子、通訊與資料中心）加其他（合併 − 三項，Derived）；FY2023–FY2024 依 2024 年報產品別對應（消費性電子＝原消費性電子＋電腦互聯）。PL 頁兩組子列（消費性電子：不含人形／人形機器人代工；汽車電子：線束與連接器等／智能化產品）為命題拆分，拆分比例 Assumed（公司未揭露），三情境各有子列核對列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, up = g(f"B{VR['tp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {g(chr(66+i)+str(VR['pai'])):,.1f} | {g(chr(66+i)+str(VR['m'])):.1f} | {g(chr(66+i)+str(VR['oth'])):,.1f} | {g(chr(66+i)+str(VR['nc'])):,.1f} | {f2(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.1f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f2(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：穩健。** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gtxt = f"收支關卡（情境 B）在 {len(gneg)} 個案例轉為負值" + ("：" + "；".join(f"{c['drv']}（{c['gate']:,.1f}）" for c in gneg) if gneg else "") + "。"
    w9 = next(c for c in sens['cases'] if c['drv'].startswith("WACC 9%"))
    B_ = PR["B"]
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    seg_tab = "\n".join(f"| {V.cell(r, 1).value} | {V.cell(r, 2).value:,.1f} | {V.cell(r, 3).value*100:.1f}% | {V.cell(r, 4).value} | {V.cell(r, 5).value} |" for r in range(VR['ts'], VR['ts'] + 7))
    gate_v = g(f"C{VR['gate']}")
    peers = "、".join(f"{PEERM[k][0]} {inv('pe_' + k):.1f}" for k in PEERM)
    evns = "、".join(f"{PEERM[k][0]} {inv('evn_' + k):.2f}" for k in PEERM)
    eqi = inv('eqinc')
    nc_share = V.cell(VR['ts'] + 3, 3).value
    tvc = g(f"B{VR['tvok']}")
    txt = f"""# physical_ai/luxshare — 立訊精密 Luxshare Precision（002475.SZ）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

深交所主板（2026 年 7 月另於港交所以 02475 掛牌；亞太掛牌）；12 月決算（中國企業會計準則）。所屬線：線 4 人形機器人（`physical_ai/lines/humanoid/`，讀 v0.4）＋線 2 智慧車（`physical_ai/lines/smart_car/`，讀 v0.3）。估值方法：第六批補充第 2 節指定的「大型集團分部估值」（做法依第五批補充第 2 節）。本 README 的數字由 `build_luxshare.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 大型集團說明（先讀）
{RD['A7'].value}

- 實體 AI 分部（汽車電子＋人形機器人代工）占營收：FY2025 實績 {g(f"B{VR['pai1']}")*100:.1f}%（汽車電子 392.55 ÷ 3,323.44 億元；人形代工未揭露，列 0）、FY2026 情境 B {g(f"B{VR['pai1b']}")*100:.1f}%（萊尼全年併表）。
- 實體 AI 分部占估值：約 {g(f"B{VR['pai2']}")*100:.1f}%（扣控股折價後分部價值 ÷ 股權價值合計；股權價值已扣淨負債）；占營業價值（不含淨負債）{g(f"B{VR['pai3']}")*100:.1f}%。汽車電子利益率為 Assumed（公司不揭露分部利益；FY2025 汽車電子毛利率 15.75%）。人形代工占情境 B FY2030 實體 AI 分部營收 {g(f"B{VR['hum7']}")*100:.1f}%，其餘是汽車電子。
- 實體 AI 分部價值由情境 C 到情境 A，每股價值變動 {g(f"B{VR['pai4']}"):.2f} 元（加權目標價的 {g(f"B{VR['pai5']}")*100:.1f}%）。
- **評等主要由實體 AI 以外分部（消費性電子為主）的同業倍數與 FY2028 稅後營業利益，以及淨負債決定；汽車電子是第二大影響（情境 C 到 A 的每股差見上），人形機器人代工影響很小，評等不反映人形機器人前景。**
- **兩種口徑對照（不進目標價）**：(1) 股權口徑＝同業 P/E ×（FY2028 歸母淨利 − 實體 AI 稅後營業利益）＋實體 AI 分部 EV，扣控股折價：加權 {f2(g(f"B{VR['alt2']}"))} 元（相對現價 {pc(g(f"B{VR['alt2u']}"))}）；淨負債、權益法收益與少數股東已含在歸母淨利裡。(2) 原版舊口徑（P/E 當企業價值代理再扣淨負債）：{f2(g(f"B{VR['alt1']}"))} 元。(3) 同業 P/E 中位數直接乘情境 B FY2028 EPS：{f2(g(f"B{VR['pex']}"))} 元。主方法（企業價值口徑分部加總）與股權口徑的差異主要來自：股權口徑把利息成本以 P/E 資本化（借款成本約 2%，遠低於盈餘殖利率），等於低估淨負債的負擔；企業價值口徑則按帳面全額扣淨負債。

## 沒有做的部分與限制（先讀；證據到哪裡判斷到哪裡）
- **2025 年報全文本輪未取得**：FY2025 營業成本、三項費用、利潤總額、所得稅、少數股東損益、折舊與資本支出取自國盛證券報告的轉載（標 Interested-party）；營收、歸母淨利、EPS 取自年報摘要（Verified）。FY2023–FY2024 的利潤總額為資料商稅前利益率 × 營收（Derived），少數股東損益由此倒推；FY2023–FY2024 資本支出未找到。
- **同業倍數口徑（獨立核對後修正）**：實體 AI 以外分部改用 5 家同業的企業價值 ÷ FY2027 稅後營業利益（{evns} 倍；企業價值＝同一收盤的市值 − 各同業模型的淨現金與投資，含非控制權益；稅後營業利益＝各同業模型情境 B FY2027 NOPAT），與扣淨負債的估值橋口徑一致。三情境取第三四分位數／中位數／第一四分位數。舜宇的股價由港元換人民幣，與模型的人民幣 NOPAT 同幣別；鴻海、台達電的非控制權益用 2026-11-20 市值口徑（各模型 README 與說明欄所列）。原版「同業 P/E 當企業價值代理」改列對照。同業 P/E（{peers} 倍）只用於權益法投資收益化計價與股權口徑對照。歌爾、工業富聯、藍思、Amphenol、TE、Jabil 不在收盤檔＝報價日未取得，未納入。相對倍數係數 1.00（未調整：缺同期歷史倍數）。
- **分部利益未揭露（未找到）**：公司只揭露分部營收與毛利率；汽車電子與人形代工的營業利益率是 Assumed，實體 AI 以外分部的利益率為集團核心營業利益扣除前兩者的殘差（Derived）。
- **人形機器人營收未揭露（未找到）**：公司稱 2026 年前三季「機器人」實際交付 6,000–7,000 台，未說明是否人形；人形代工子列完全由線 4 出貨 × 自設份額與代工比例推得（Assumed），FY2025 以前列 0。
- **汽車電子細項未揭露**：智能化產品（座艙、域控、智駕）占汽車電子 20% 是 Assumed（10%–30%），只決定子列拆分。
- **淨負債是承重項**：有息負債與租賃 {inv('debt_v'):.1f} 十億元，扣現金類資產（貨幣資金扣受限 {inv('restr_v'):.2f}、交易性金融資產）並加回第四季自由現金流 {inv('q4_fcf'):.1f}（季節性回收，Assumed 0–20）後，淨負債占股權價值合計約 {abs(nc_share)*100:.0f}%。一年內到期的非流動資產 8.17（可能含長期定存）基準不計，計入時見 Sens `ltd_k`。季報資產負債表沒有可贖回少數股東權益（夾層權益）科目，未扣。
- **權益法投資以收益化計價（第六批補充第 3 節第 3 點）**：長期股權投資帳面 16.10，但 2026 年 1–9 月權益法投資收益 3.945（年化 {eqi:.2f}），帳面明顯低估；半年報關聯方名單中的聯營企業（珠海景旺柔性電路、立昇汽車科技、城堡岩石、CALDIGIT 等）多非上市，持股明細與市值未找到，改用同業 P/E（三情境第三四分位數／中位數／第一四分位數）× 年化權益法收益；其他權益工具投資（FVOCI）與其他非流動金融資產（FVTPL）1.25 以帳面計。Sens `eqinc` 3.0–6.5。
- **收支關卡未含權益法投資收到的現金股利**（金額未找到），也未含業外的投資收益與利息（另列對照）。
- **FY2026 錨點**：1–9 月實績＋第四季假設；公司全年歸母淨利預告 190.90–199.20 億元只作對照（Recon）。2026 年 7 月發行 H 股，期末股數 7,737.9 百萬股比期間加權多約 5%，依 DCF 標準規格第 3a 節用期末股數；庫藏股股數未揭露，以 20 百萬股估（Assumed 13–25）。
- **未找到**：分部營業利益；人形機器人營收與客戶；汽車電子細項；權益法被投資公司市值與股利；庫藏股股數；FY2023–FY2024 資本支出；2025 年報附註的受限資產（以季報現金與現金等價物之差代理）；第三季報後的賣方共識。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。
- 終值檢查（DCF 標準規格第 4 節）：情境 C 終端年實體 AI 分部 EBIT 檢查結果「{tvc}」。
- rf（2026-11-05）、CRP 沿用其他中國模型的取值（跨模型一致，逾期）。資料商的本公司倍數、β、賣方平均目標價（78.63，20 位，2026-10-16，第三季報前）報價日與股價基準日不同，只作對照。公司檔案中的外部數字未經本模型查核，不作依據。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**WACC 9% 時的評等（第五批補充第 4 節）：** 加權目標價 {f2(w9['tp'])} 元（相對基準 {pc(w9['tp']/sens['base']['tp']-1)}；上檔空間 {pc(w9['up'])}），估值評等 {w9['rt']}。WACC 只影響實體 AI 分部的 DCF。

**讀法：** 現價為模型情境 B FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍。**結論主要建立在 Analogy 與 Assumed 輸入上**：實體 AI 以外分部的同業倍數（Analogy）、分部利益率與 FY2032 利益率（Assumed）；歷史營收與淨利、第三季資產負債表與股數為 Verified。人形機器人代工（線 4 出貨 × 份額）不是承重項。

## 估值（評價日 2026-09-30；目標時點＝股價基準日後 12 個月；分部加總）
| 情境 | 實體 AI 分部 DCF（十億元，推到目標時點） | 其他分部倍數（倍） | 其他分部企業價值（十億元） | 淨現金（十億元；負＝淨負債） | 每股價值（元） | 收支關卡（FY2026–30 FCFF 扣股利，十億元） |
|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 元**（實體 AI 分部 {f2(g(f"B{VR['pait']}"))}、實體 AI 以外分部 {f2(g(f"B{VR['otht']}"))}、淨負債與投資扣少數股東 {f2(g(f"B{VR['cnt']}"))}），現價 {inv('px'):.2f}（{inv('px_date').strftime("%Y-%m-%d")} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {gate_v:,.1f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 折現（只用於實體 AI 分部）：{g(f"B{VR['wk']}")}（集團 WACC／ke／分部折現率／g）；情境 B 終值占分部 EV {g(f"B{VR['tvb']}")*100:.0f}%。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2028 EPS）{g(f"B{VR['pe']}"):.1f} 倍。

### 分部表（情境 B）
| 分部或項目 | 價值（十億元） | 占股權價值合計 | 方法 | 來源標記 |
|---|---|---|---|---|
{seg_tab}

## 營收與標準損益（情境 B，十億元；FY2023–25 實績、FY2026＝1–9 月實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in range(2023, 2033))} |
|---|{"---|" * 10}
| 消費性電子（不含人形） | {yr('B','s_ceo')} |
| 人形機器人代工（命題模組） | {yr('B','s_hum')} |
| 通訊與資料中心 | {yr('B','seg_com')} |
| 汽車線束與連接器等 | {yr('B','s_aul')} |
| 汽車智能化產品（命題模組） | {yr('B','s_aus')} |
| 汽車電子 | {yr('B','seg_auto')} |
| 其他 | {yr('B','seg_oth')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益（核心） | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.2f}')} |
| FCFF | {yr('B','fcff')} |
| FCFF 扣股利 | {yr('B','fcfad')} |
| 實體 AI 分部占合併營收 | {yr('B','paish','{:.1%}')} |

- 核心營業利益＝營收 − 營業成本 − 銷售、管理、研發費用；稅金及附加、財務費用（含匯兌）、投資收益、公允價值變動、其他收益與減值列為業外。FY2023–FY2025 汽車電子子列的拆分比例為 Assumed。

## 主要假設（In 頁；Assumed 皆給區間）
- 人形機器人代工（命題模組）：全球人形出貨（線 4，A＝高、B＝基準、C＝低）× 份額 10%／5%／1% × 代工營收占整機售價 75%／50%／25% × 全尺寸售價（線 4）× 匯率 6.6665；營業利益率 6%／4%／2%。
- 汽車電子：FY2026＝1–9 月 509.70 億元＋第四季（年增 5%）；智能化產品（基期占 20%）隨線 2 中國智能內容市場年增 ×（1＋份額 +5%／0%／−5%）；線束與連接器等年增 6%／3%／−2%。利益率由 FY2026 4.5% 線性收斂到 FY2032 8%／6%／3.5%。
- 其他分部年增 FY2027–32（A／B／C）：消費性電子 15%／10%／3%；通訊與資料中心 45%／30%／12%；其他 8%／5%／0%。實體 AI 以外分部核心營業利益率由 FY2026 起點收斂到 FY2032 5.8%／5.3%／3.8%。
- 業外 4.5、稅率 10%、折舊 4.2%、資本支出 5.0%、營運資金 10% × 營收增量（FY2026 另計 25.0）、配息率 12%。
- 分部加總：其他分部倍數＝同業企業價值 ÷ 稅後營業利益的第三四分位數／中位數／第一四分位數（{inv('evm_A'):.1f}／{inv('evm_B'):.1f}／{inv('evm_C'):.1f} 倍）× FY2028 稅後營業利益；長期投資（權益法收益化＋其他投資帳面，情境 B）{g(f"C{VR['inv']}"):,.1f}；淨現金 {g(f"C{VR['nc']}"):,.1f}；少數股東權益帳面 {inv('mi_v'):.1f}；控股折價 {inv('hold_d'):.0%}（0–15%）。股數 {inv('sh_v'):,.1f} 百萬股（期末總股本 − 庫藏股估計；價外可轉債不計股數）。
- 折現（實體 AI 分部）：rf 1.61%（逾期）、β {inv('beta'):.3f}（立訊 1.20 與連接器電源同業中位數 1.14 兩來源 Blume 調整）、ERP 5%、CRP 0.91%、kd {inv('kd')*100:.2f}%（1–9 月利息費用 1.662 年化 ÷ 期初期末平均有息負債）、分部溢酬 2pt、g＝MIN(3%, rf)、RONIC＝折現率。

## 承重 Assumed／Analogy 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 實體 AI 以外分部倍數（evm、evm_adj） | 鴻海、LG Innotek、舜宇、貿聯、台達電同日股價與模型 FY2027 EPS；歌爾、工業富聯取得同日報價後納入 |
| 實體 AI 以外分部利益率（mtgt_core、madj） | 季報毛利率與三項費用率；2027-04 年報分部毛利率 |
| 消費性電子成長（g_ce） | 蘋果手機與穿戴出貨、立訊消費性電子營收年增 |
| 通訊與資料中心成長（g_com） | 公司揭露的銅纜、光模組出貨；資料中心資本支出 |
| 控股折價（hold_d） | 無直接指標（判斷題）；可參考 H 股對 A 股折價 |
| 汽車電子利益率（mtgt_auto、m_fy26_auto） | 年報汽車電子毛利率；萊尼重整進度 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」；{gtxt}

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 4（人形，讀 v0.4）：全球人形出貨 2026–2032 低／基準／高（代號 `SHIP_<年>`）→ In `ship_fy26`–`ship_fy32` 的情境 C／B／A；全尺寸售價 `HUM_PRICE_2026`（單值）、`HUM_PRICE_2028／2030／2035`（低出貨／基準／高出貨）→ In `hpx_fy*`，其餘年度幾何內插。照取。
- 線 2（智慧車，讀 v0.3）：中國智能內容市場 2026、2030、2032 低／基準／高 → In `icm_fy*`，只取年增率，只作用於汽車智能化子列 FY2027 起。照取。
- 與線模型不一致或線模型沒有的自設值：(1) 人形代工份額 `hshr` 與代工比例 `hcont`——線 4 不給廠商份額與代工口徑；(2) 汽車智能化占比 `smart_sh` 與份額變化 `ash`——線 2 不給廠商份額；(3) 線束與連接器 `g_aul`——線 2 智能內容口徑不含線束；(4) FY2026 汽車電子以公司前三季 509.70 億元為起點，未讀線模型。

## 第六批補充第 3 節八項的處理
1. 淨現金：排除受限貨幣資金（{inv('restr_v'):.2f}，以貨幣資金 − 期末現金及現金等價物代理）；租賃負債 2.34（另一年內到期部分含在一年內到期的非流動負債）取自季報；夾層權益季報無此科目；一年內到期的非流動資產（可能含長期定存）基準不計並設 Sens `ltd_k`。
2. 資產負債表與股數全部取自 2026 年第三季報原文；期末股本 7,737.9 百萬股，扣庫藏股（股數未揭露，Assumed 20 百萬股）。立訊轉債轉股價約 55.5 元、現價屬價外，2026-11-03 到期未轉股餘額約 29.99 億元以現金贖回：依規格 3a 只列債務（含在一年內到期的非流動負債）、不計股數；原版 1.9% 稀釋與債務重複，已改為 0（Sens 高案 1.9%）。
3. 持股計價：權益法投資（被投資公司多非上市、市值與持股明細未找到）改用同業 P/E × 年化權益法收益，三情境用 P/E 四分位數，Sens `eqinc`；其他權益工具投資（FVOCI）與其他非流動金融資產（FVTPL）以帳面計，分列不混放。
4. 收支關卡未含權益法投資收到的現金股利（金額未找到），已寫明。
5. 同業 EPS 口徑：5 家都用本 repo 個股模型的情境 B FY2027 EPS（GAAP／IFRS，無 Non-GAAP 調整），會計年度皆 12 月決算。
6. 歷史數字：Verified 只用於年報摘要、2024 年報與第三季報原文數字；券商轉載的 FY2025 項目標 Interested-party，由營收與成本推算者標 Derived。
7. Sources 頁與 README 的說法由同一支建置程式產生，數字由成品讀出。
8. 終值自洽：DCF 頁每個情境有終值自洽檢查列（終端年 EBIT 為負即標示）；本版三情境皆自洽。

## 檔案
- `build_luxshare.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/luxshare`、`python3 tools/company_html/check_company_html.py physical_ai/luxshare`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`、`bash physical_ai/check_excel_names.sh`。

## 版本紀錄
- v0.3（2026-12-26）：上游智慧車線模型（線 1b）升 v0.3，中國智能內容市場 2030 年基準由 116.9 億改為 81.3 億美元，車載分部的市場年增率隨之下修。同一收盤價下目標價 32.48 → 32.18 元、上檔 −31.0% → −31.6%，評等不變（放空）。
- v0.2（2026-12-24）：(1) 同業企業價值的股價改與前瞻 P/E 同一收盤：前版把 2026-11-20 股價寫死在公式裡，每週換價沒有更新，情境 B 倍數 10.1 → {inv('evm_B'):.1f} 倍。(2) 淨負債加回 2026 年第四季自由現金流 {inv('q4_fcf'):.1f} 十億元：9 月 30 日是備貨高峰，前版用季節性高點的淨負債，又完全不計第四季現金流。(3) 同業稅後營業利益改為直接讀各同業模型（鴻海換到新版）。(4) 補上公司半年報的分業務數字：FY2026 通訊與資料中心年增 35% → {inv('g_fy26_com'):.0%}；實體 AI 以外分部 FY2032 利益率 4.8% → {inv('mtgt_core_B'):.1%}（高毛利業務占比上升推導）。(5) 其他分部的稅後營業利益由 FY2027 改為 FY2028：目標價是 2027 年 12 月的價格，屆時的未來 12 個月約等於 FY2028，與實體 AI 分部 DCF 推到同一時點；用 FY2027 時加權目標價是 {f2(g(f"B{VR['alt3']}"))} 元。加權目標價 {f2(tp)}、上檔 {pc(up)}、{g(f"B{VR['rt']}")}。
- v0.1（2026-12-07）：初版；換到 2026-12-23 收盤 47.15 元後，加權目標價 24.79、上檔 −47.4%、放空。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


def run_checks(OUT):
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", OUT]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    HTML = OUT[:-5] + ".html"
    for cmd in ([os.path.join(HERE, "gen_html_json.py"), OUT], [os.path.join(ROOT, "tools/company_html/build_company_html.py"), HERE],
                [os.path.join(ROOT, "tools/company_html/check_company_html.py"), HERE], [os.path.join(ROOT, "tools/company_html/check_layout_v13.py"), HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        print("執行", os.path.basename(cmd[0]), "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--quick":
        d = tempfile.mkdtemp(prefix="luxshareq_", dir=os.environ.get("HOME")); p = os.path.join(d, NAME)
        VR, PR, DR = build(p, {}); o = recalc_many([p], os.path.join(d, "o"))[0]
        wbv = openpyxl.load_workbook(o, data_only=True)
        errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
        print("錯誤", errs[:20]); print(read_vals(o, VR, DR)); print(o)
    elif len(sys.argv) > 1 and sys.argv[1] == "--final":
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        revs = json.load(open(os.path.join(HERE, "revs.json"))) if os.path.exists(os.path.join(HERE, "revs.json")) else []
        OUT = finalize(sens, revs); run_checks(OUT)
    else:
        main()
        run_checks(os.path.join(HERE, "dist", NAME))
