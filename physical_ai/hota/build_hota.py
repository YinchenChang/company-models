# 和大工業 Hota Industrial（1536.TW）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：傳動與致動〔齒輪、減速機〕；讀線 6 諧波減速機市場規模）
# 用法：python3 physical_ai/hota/build_hota.py → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，並跑核對程式
#       python3 physical_ai/hota/build_hota.py --final → 輸入指紋相同時沿用 sens.json 快照，只重建成品
# 會計年度＝曆年；IFRS（台灣）。金額：新台幣百萬元（NT$M）；股數：百萬股；EPS、股價、每股淨值：新台幣元。
# 營收分類：公司法說只揭露「汽車傳動零件約占 85%」（2026 上半年）；本模型分為汽車傳動零件、其他既有業務（機車、農機、電動自行車、航太、半導體設備等）、機器人減速機（命題子列）。
# 公司 FY2024 起虧損：本益比法不適用，Comparable 改用股價淨值比（P/B）與 EV／營收兩法並列加權；DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
# 本模型適用 docs/plan/高不確定性預估工作原則.md：未揭露或來源分歧的輸入給區間並標 Assumed／Derived。
import sys, os, re, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_和大個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
NA = "未取得"
PXN = 29.75

# ---------------- 出處 ----------------
SAI = "stockanalysis.com 和大損益表（資料商，源自 S&P Global；資料更新 2026-08-14，FY2025 為重編前）https://stockanalysis.com/quote/tpe/1536/financials/income-statement/"
SAB = "stockanalysis.com 和大資產負債表（季；資料截至 2026-06-30）https://stockanalysis.com/quote/tpe/1536/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com 和大現金流量表 https://stockanalysis.com/quote/tpe/1536/financials/cash-flow-statement/"
SAS = "stockanalysis.com 和大統計頁（2026-11-01 更新；2026-10-30 報價 42.70、5 年 β 0.36、前瞻 P/E 123.77、流通股數 278.96 百萬、未配息）https://stockanalysis.com/quote/tpe/1536/statistics/"
WGI = "玩股網 和大季損益表（2025Q1–2026Q3；單位千元）https://www.wantgoo.com/stock/1536/financial-statements/income-statement"
WGB = "玩股網 和大季資產負債表（2026Q3 總資產 20,995,539、總負債 13,688,406、淨值 7,307,133 千元）https://www.wantgoo.com/stock/1536/financial-statements/balance-sheet"
SDE = "財報狗 和大季 EPS（2025Q4 −0.66、2026Q1 −0.52、Q2 −0.59、Q3 −0.85）https://statementdog.com/analysis/1536/eps"
RST = "鉅亨網 2026-05-13 和大重編 2025 年財報公告（營收 4,762,746→4,807,719 千元；歸屬母公司淨損 756,487→763,293；EPS −2.71→−2.74；母公司權益 7,749,359→7,678,556）https://news.cnyes.com/news/id/6457786"
YRV = "Yahoo 股市 和大月營收（公開資訊觀測站申報；至 2026-09）https://tw.stock.yahoo.com/quote/1536.TW/revenue"
WIN = "Win 投資 2026-11-11 和大 10 月營收快訊（4.91 億元，月增 46.76%、年增 18.52%；前 10 月 40.81 億元、年增 2.7%）https://winvest.tw/News/Detail/98212"
WIN11 = "Win 投資 2026-12-10 和大 11 月營收（4.67 億元，月減 4.81%、年增 9.19%；前 11 月 45.48 億元、年增 3.33%）https://winvest.tw/News/Detail/100550"
CTEE12 = "工商時報 2026-12-22 和大轉型（產品營收：燃油車 61%、電動車 23%；美洲 73.5%、歐洲 19.5%；機器人與無人載具零組件目標今年底至明年初完成驗證、2027 年下半年開始放量）https://www.ctee.com.tw/news/20261222701012-430201"
FUG = "富果 2026-07-22 和大法說摘要（上半年營收約 23.6 億元；汽車傳動零件約 85%、北美約 69%；全年目標個位數成長 5–10%；人形關節諧波與行星減速機已出貨數家客戶）https://blog.fugle.tw/post/earnings-call-1536-2026-07-22"
CNA6 = "中央社 2025-06-10「和大：拚 9 大專案多元化營收」（2027 年減速齒輪箱 10 億元、美國電動卡車 17.6 億元等專案目標；美元銷售占六成以上）https://www.cna.com.tw/news/afe/202506100084.aspx"
UAN9 = "優分析（轉載鉅亨網）2025-09-09（機器人關節減速機三案：D、K 送樣，T 報價；關稅由客戶吸收）https://uanalyze.com.tw/articles/8971533152"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
RFT = "Trading Economics 台灣 10 年期公債殖利率 2026-11-04 1.98%（與 physical_ai/hiwin、bizlink 同一取值，跨模型一致；逾期）https://tradingeconomics.com/taiwan/government-bond-yield"
DAM = "Damodaran 國家風險溢酬 2026-01-05 版：台灣 0.78%（與 physical_ai/hiwin 同值）https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html"
SAP = "stockanalysis.com 各同業統計頁（資料商；讀取 2026-11-29；各頁資料日不同）"
SHA9 = "Schaeffler 2026 年前九個月中期報告（2026-09-30）：金融負債 6,482＋1,091、租賃負債 362＋125、非控制權益 158、現金 2,277；近四季營收＝FY2025 23,492 − 前九個月去年同期 17,672 ＋ 今年 17,481（與 physical_ai/schaeffler 模型同一取值）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整）"
L6 = "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
L1B = "physical_ai/lines/smart_car/dist/20261202_智慧車單位經濟_v0.2.xlsx"


def line_hmkt():
    """讀線 6「下游取數」頁的諧波減速機市場規模 2026／2030／2032（低／基準／高，百萬美元）。回傳 {年: (低, 基準, 高, 列號)}。"""
    ws = openpyxl.load_workbook(os.path.join(ROOT, L6), data_only=True)["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        m = re.fullmatch(r"諧波減速機市場規模 (20\d\d)", str(ws.cell(r, 1).value or "").strip())
        if m:
            out[int(m.group(1))] = (float(ws.cell(r, 2).value), float(ws.cell(r, 3).value), float(ws.cell(r, 4).value), r)
    assert set(out) == {2026, 2030, 2032}, out
    return out


HMKT = line_hmkt()

ROWS = []
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""):
    assert not re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", k) and not re.match(r"[RrCc][0-9]", k), k
    ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc if (inc or tag != "Interested-party") else CO), __file__))

sec("A. 市場資料與日期")
inp("px", "股價（2026-11-20 收盤）", "元", None, PXN, None, "Verified", YCL + "：1536.TW 2026-11-20 收盤 29.75", "同檔 11-09 38.10、11-13 38.75、11-18 35.05、11-19 32.70；一週跌約 23%，原因未找到（只作背景）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx", "美元兌新台幣（機器人減速機市場換算）", "元／美元", 31.0, 33.026299, 34.5, "Verified", YCL + "：TWD=X 2026-11-20 33.0263", "預測期固定；低／高為 Assumed 區間。公司稱美元銷售占六成以上（" + CNA6 + "），既有業務以新台幣申報值外推，未逐年建匯率")

sec("B. FY2026 錨點（前三季實績＋第 4 季模型）")
inp("oct_rev", "2026 年 10 月合併營收", "NT$M", None, "=334.558*(1+0.4676)", None, "Verified", WIN + "；9 月 334.558 百萬元（" + YRV + "）× (1＋月增 46.76%)＝491.0", "前 10 月 4,081 百萬元（年增 2.7%）")
inp("q4_adj", "第 4 季營收相對「10 月營收 × 3」的偏離", "%", -0.11, -0.08, -0.05, "Derived", "10 月 491.0＋11 月 467.4（" + WIN11 + "）＋12 月假設 397（年增 10%，約為 10、11 月合計年增 13.8% 與前 11 月累計 3.3% 之間）＝1,355，為 10 月 × 3 的 92%", "12 月未公布，低／高＝12 月 353／442；v0.1 的 −8% 是假設，實績出來後不變；公司 2026 全年目標年增 5–10%（" + FUG + "；Interested-party）")
inp("gm_q4", "第 4 季毛利率", "%", 0.0, 0.03, 0.08, "Assumed", "前三季 4.9%、第 3 季 1.5%、2025 年第 4 季 −3.8%（" + WGI + "；Derived）", "虧損原因（稼動、缺工、匯率）公司未量化揭露（未找到）")
inp("opx_q4", "第 4 季營業費用率", "%", 0.17, 0.19, 0.21, "Assumed", "前三季營業費用 692 ÷ 營收 3,588＝19.3%（" + WGI + "；Derived）", "含半導體設備、機器人等新事業研發")
inp("da_est", "FY2026 折舊與攤銷", "NT$M", 750.0, 780.0, 810.0, "Derived", "截至 2026-06 近四季 784.7、FY2025 731.3（" + SAC + "）", "前三季現金流量表未取得")
inp("cx_est", "FY2026 資本支出", "NT$M", 350.0, 450.0, 600.0, "Assumed", "截至 2026-06 近四季 481.5、FY2025 643.4（" + SAC + "）", "公司未給金額指引（未找到）")
inp("mix_auto", "FY2026 汽車傳動零件占合併營收", "%", 0.80, 0.85, 0.90, "Interested-party", FUG + "：2026 上半年約 85%", "2026 年底報導的燃油車 61%＋電動車 23%＝84%，相符（" + CTEE12 + "）；全年占比未找到；以上半年代，區間 ±5pt（Assumed）")

sec("C. 汽車傳動零件與其他既有業務（成長路徑）")
FAM = {
    "autg_fy27": ("汽車傳動零件營收年增 FY2027", "%/年", (-0.05, 0.25),
                  {"A": (0.25, "樂觀：電動車新專案放量（公司 2025-06 稱 2027 年減速齒輪箱 10 億元、美國電動卡車 17.6 億元，" + CNA6 + "；Interested-party；2026 年同類目標未見於實績）"),
                   "B": (0.08, "基準：2026 年 7–11 月營收年增 9.6%、13.7%、−13.8%、18.5%、9.2%（" + YRV + "；" + WIN + "；" + WIN11 + "），公司 2026 全年目標 5–10%（Interested-party）"),
                   "C": (-0.05, "保守：北美電動車需求轉弱、客戶集中（Tesla、Rivian、BorgWarner、Ford，" + FUG + "）")}),
    "autg_fy28": ("汽車傳動零件營收年增 FY2028", "%/年", (0.0, 0.15), {"A": (0.15, ""), "B": (0.06, ""), "C": (0.0, "")}),
    "autg_mid": ("汽車傳動零件營收年增 FY2029–FY2030", "%/年", (0.01, 0.10), {"A": (0.10, ""), "B": (0.05, ""), "C": (0.01, "")}),
    "autg_lt": ("汽車傳動零件營收年增 FY2031–FY2032", "%/年", (0.01, 0.06), {"A": (0.06, ""), "B": (0.03, ""), "C": (0.01, "")}),
    "othg_nr": ("其他既有業務（機車、農機、電動自行車、航太、半導體設備）營收年增 FY2027–FY2028", "%/年", (-0.05, 0.15),
                {"A": (0.15, "樂觀：電動自行車中置驅動與半導體測試分類機放量（公司稱分類機 2026-09 首展，" + FUG + "）"), "B": (0.05, "基準"), "C": (-0.05, "保守：新事業延後")}),
    "othg_mid": ("其他既有業務營收年增 FY2029–FY2030", "%/年", (0.0, 0.08), {"A": (0.08, ""), "B": (0.04, ""), "C": (0.0, "")}),
    "othg_lt": ("其他既有業務營收年增 FY2031–FY2032", "%/年", (0.01, 0.05), {"A": (0.05, ""), "B": (0.03, ""), "C": (0.01, "")}),
}
for f, (lab, u, rng, d) in FAM.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")
inp("aut_adj", "汽車傳動零件 FY2027 年增加減（全部情境；Sens 與反解用，基準 0）", "pt", -0.10, 0.0, 0.10, "Assumed", "Sens：±10pt（三情境同向移動）", "反解用")

sec("D. 命題模組：機器人減速機（諧波與行星；讀線 6 諧波減速機市場規模）")
FAM2 = {
    "rshr": ("和大在全球諧波減速機市場的份額（機器人減速機命題子列）", "%", (0.0, 0.01),
             {"A": (0.01, "樂觀：人形客戶量產（公司稱 2026 年已出貨數家客戶、名稱保密，" + FUG + "）"),
              "B": (0.005, "基準：未取得——公司未揭露機器人營收、出貨量或客戶；2025-09 為送樣與報價階段（" + UAN9 + "）"),
              "C": (0.0, "保守：無量產營收")}),
}
for f, (lab, u, rng, d) in FAM2.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note, "區間見情境 A／B／C 三列" if s == "B" else "")
inp("rbt_on", "機器人減速機命題開關（1＝計入、0＝歸零；Sens 用於量測實體 AI 分部占估值比重）", "x", 0.0, 1.0, None, "Assumed", "基準 1", "0 時機器人減速機營收為零，其餘不變")
for y in (2026, 2030, 2032):
    lo_, b_, hi_, r_ = HMKT[y]
    for s, v, c in (("A", hi_, "D"), ("B", b_, "C"), ("C", lo_, "B")):
        inp(f"hmkt_fy{y % 100}_{s}", f"情境 {s}：全球諧波減速機市場規模 {y}（線 6；{'高' if s == 'A' else '基準' if s == 'B' else '低'}）", "US$M", None, v, None, "Derived",
            f"{L6} 下游取數!{c}{r_}（諧波減速機市場規模 {y}；五線歸因口徑）", "線模型情境：A＝高、B＝基準、C＝低；照取，不另設區間")
for y in (2027, 2028, 2029, 2031):
    for s in SC:
        f_ = (f"=hmkt_fy26_{s}*(hmkt_fy30_{s}/hmkt_fy26_{s})^({y - 2026}/4)" if y < 2030 else f"=SQRT(hmkt_fy30_{s}*hmkt_fy32_{s})")
        inp(f"hmkt_fy{y % 100}_{s}", f"情境 {s}：全球諧波減速機市場規模 {y}（線 6 中間年幾何內插）", "US$M", None, f_, None, "Derived", "線 6 只給 2026、2030、2032 三年；中間年以幾何平均內插（本模型）", "")

sec("E. 損益結構")
for f, lab, rng, d in (("gm_fy27", "FY2027 毛利率", (0.02, 0.10), {"A": (0.10, "樂觀：稼動回升、缺工緩解"), "B": (0.06, "基準：前三季 4.9%、FY2025 2.8%、FY2024 11.8%（" + WGI + "；" + SAI + "）"), "C": (0.02, "保守：維持 2025–2026 低檔")}),
                       ("gm_fy30", "FY2030 毛利率（FY2027 起線性過渡，之後持平）", (0.06, 0.20), {"A": (0.20, "樂觀：回到 FY2022–FY2023 的 17–23%"), "B": (0.14, "基準：回到 FY2024 的 11.8% 與 FY2023 的 17.3% 之間"), "C": (0.06, "保守：折舊重（占營收約 16%）而稼動不足")})):
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", "%", rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note, "區間見情境 A／B／C 三列" if s == "B" else "")
inp("gm_adj", "毛利率加減（全部情境、FY2027 起；Sens 與反解用，基準 0）", "pt", -0.03, 0.0, 0.03, "Assumed", "Sens：±3pt", "")
inp("opx_r", "營業費用率（FY2030 起；FY2027 起由 opx_fy27 線性過渡）", "%", 0.11, 0.13, 0.16, "Assumed", "FY2023 11.0%、FY2024 13.8%、FY2025 13.3%、2026 前三季 19.3%（" + SAI + "；" + WGI + "；Derived）", "基準假設新事業研發費用隨營收成長攤薄")
inp("nonop_x", "業外收支淨額（FY2027 起，每年；利息費用為主）", "NT$M", -350.0, -220.0, -100.0, "Assumed", "FY2025 利息費用 −269、利息收入 26、其他 70、匯兌 −69（" + SAI + "）", "淨負債約 113 億元；匯兌損益不預測")
inp("tax_w", "所得稅率（稅前為正時適用；虧損年度不計所得稅與抵減）", "%", 0.17, 0.20, 0.22, "Assumed", "台灣營利事業所得稅法定稅率 20%", "FY2023 有效稅率 10.5%、FY2024 16.4%；虧損扣抵未建模（偏保守）")
inp("payout", "現金股利發放率（前一年淨利為正時）", "%", 0.40, 0.60, 0.85, "Assumed", "FY2023 每股 1.0 元 ÷ EPS 1.17＝85%；FY2024 0.8 ÷ 0.70＝114%（" + SAI + "）", "FY2025 虧損未配息（" + SAS + "）")

sec("F. 現金流")
inp("da_k", "折舊向資本支出收斂的速度（每年縮小差距的比例）", "x", 0.05, 0.083, 0.125, "Assumed", "折舊(t)＝折舊(t−1)＋(資本支出(t) − 折舊(t−1)) × 本值；基準約 1 ÷ 12 年耐用年限", "")
inp("fc_cx", "資本支出 ÷ 營收（FY2027–FY2029）", "%", 0.07, 0.10, 0.14, "Derived", "FY2025 643 ÷ 4,808＝13.4%；FY2024 9.1%；FY2023 15.2%；截至 2026-06 近四季約 10%（" + SAC + "）", "")
inp("fc_cx_lt", "資本支出 ÷ 營收（FY2030–FY2032）", "%", 0.07, 0.09, 0.12, "Assumed", "維持性水準", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.30, 0.50, 0.85, "Assumed", "（應收＋存貨 − 應付）÷ 營收：2025 年底 85%（" + SAB + "；Derived）", "增量比例低於存量比例（假設存貨不隨營收等比例增加）；高＝存量比例")

sec("G. 估值輸入（評價日 2026-12-31；淨負債為 2026-06-30 加第 3 季推算，2026-09-30 借款明細未取得）")
inp("cash_base", "現金與短期投資（2026-06-30）", "NT$M", None, "=729.65+124.06", None, "Verified", SAB + "：現金 729.65＋短期投資 124.06", "2026-09-30 現金與借款明細未取得")
inp("debt_base", "有息借款含融資租賃（2026-06-30）", "NT$M", None, 12185.0, None, "Verified", SAB + "：短借 3,434＋一年內到期長借 2,368＋長借 6,197＋租賃 186", "WACC 負債只計有息借款與融資租賃（本專案口徑）")
inp("fcf_q3", "2026 年第 3 季自由現金流（假設）", "NT$M", -400.0, -100.0, 200.0, "Assumed", "第 3 季營業損失 −231＋折舊約 195 − 資本支出約 110 ± 營運資金（皆為估計）", "第 3 季現金流量表未取得；2026Q3 流動負債 8,221（Q2 7,037）、長期負債 5,467（Q2 6,518），借款轉列一年內（" + WGB + "）")
inp("nd_v", "淨負債（推算至 2026-09-30）", "NT$M", None, "=debt_base-cash_base-fcf_q3", None, "Derived", "＝6 月底有息借款 − 現金與短期投資 − 第 3 季自由現金流", "")
inp("debt_w", "WACC 權重用有息借款含融資租賃", "NT$M", None, "=debt_base", None, "Derived", "2026-06-30 數字", "")
inp("nci_v", "非控制權益（帳面值，推算至 2026-09-30）", "NT$M", None, "=156.25-(245.393-0.85*278.96)", None, "Derived", SAB + "：2026-06-30 156.25；減第 3 季非控制權益損益（合併淨損 245.4 − 母公司淨損 0.85 元 × 278.96 百萬股；" + WGI + "；" + SDE + "）", "本專案口徑：少數股東權益以帳面值扣除")
inp("eq_q3", "歸屬母公司權益（推算至 2026-09-30）", "NT$M", None, "=7307.133-nci_v", None, "Derived", WGB + "：淨值 7,307.133 百萬元（含非控制權益）− 非控制權益", "")
inp("sh_v", "評價日股數", "百萬股", None, 278.96, None, "Verified", SAB + "；" + SAS + "：流通股數 278.96 百萬（股本 2,789.6 百萬元）", "可轉債、員工認股：未找到")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）占 FY2026 比例", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × 本值")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", RFT, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "國家風險溢酬（台灣）", "%", None, 0.0078, None, "Verified", DAM, "")
BETA_F = "=(0.67*MEDIAN(0.52,0.25,1.85,1.35,1.08,0.8)+0.33)*(1+(1-tax_w)*nd_v/(px*sh_v))"
PBETA = [0.52, 0.25, 1.85, 1.35, 1.08, 0.80]
BETA_B = 0.67 * statistics.median(PBETA) + 0.33   # 未加槓桿前（只供對照）
inp("beta", "β（同業中位數 Blume 調整後，依和大淨負債比重加槓桿）", "x", "=E{r}-0.3", BETA_F, "=E{r}+0.3", "Derived",
    SAS + "：和大 5 年 β 0.36；" + SAP + "：同業 6 家 5 年 β（雙環傳動 0.52、中大力德 0.25、耐世特 1.85、Schaeffler 1.35、上銀 1.08、拓普 0.80）中位數 0.94", "同業淨負債占市值中位數接近 0，當作無槓桿 β；× (1＋(1−稅率)× 和大淨負債 ÷ 市值)。敏感度 ±0.3（Assumed）。v0.1 把和大自己的 β 0.36 與同業取中位數得 0.77，沒有反映負債大於市值，WACC 只有 3.6–3.9%，低於合理水準，不再採用")
inp("kd", "稅前負債成本", "%", 0.018, "=269.31/((12249+12346)/2)", 0.04, "Derived", "FY2025 利息費用 269.31 ÷ 平均有息借款（2025-06-30 12,249、2025-12-31 12,346）＝2.19%（" + SAI + "；" + SAB + "）", "")
inp("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過無風險利率 → g＝MIN(g_cap, rf)＋g_adj", "")
inp("g_adj", "永續成長率加減（只用於 Sens）", "pt", -0.01, 0.0, None, "Assumed", "Sens 低：−1pt；高＝上限（與基準同，不另列）", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt；另有「WACC 改為 9%」案例）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("dps_tgt", "評價日到目標時點之每股股利（FY2026 盈餘，2027 年發放）", "元", None, "=payout*MAX(0,PL!F§EPSB§)", None, "Derived", "發放率 × 情境 B FY2026 EPS（虧損時為 0）", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("w_pb", "Comparable 內 P/B 法的權重（其餘為 EV／營收法）", "x", 0.0, 0.5, 1.0, "Assumed", "公司虧損，本益比法不適用；P/B 法偏高（同業有獲利、和大 ROE 為負），EV／營收法偏低（不看利潤率、受高負債放大）；兩法各半", "低＝只用 EV／營收法、高＝只用 P/B 法")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺和大對同業同期歷史倍數比值）", "本專案統一口徑；第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("H. 同業倍數（資料商統計頁的股價淨值比與 EV／營收，換算至 2026-11-20 收盤；分母為資料商最近一期帳面值與近四季營收）")
# (鍵, 名稱, 資料日報價, 11-20 收盤, P/B, EV, 市值, EV/營收)
PEERS = [("shh", "雙環傳動 002472.SZ（汽車齒輪、RV 減速機）", "2026-10-30", 41.21, 35.450001, 3.13, 37.27, 35.03, 3.82),
         ("zdl", "中大力德 002896.SZ（行星減速機、減速電機）", "2026-10-09", 56.87, 48.360001, 9.46, 11.45, 11.18, 10.33),
         ("nxt", "耐世特 1316.HK（轉向與傳動軸）", "2026-11-13", 4.515, 4.18, 0.65, 7.59, 11.33, 0.21),
         ("hiwin", "上銀 2049.TW（滾珠螺桿、線性滑軌、減速機）", "2026-10-22", 299.0, 242.5, 2.70, 106.18, 105.78, 4.02),
         ("tuopu", "拓普集團 601689.SS（汽車零件、機器人致動器）", "2026-09-30", 46.52, 48.110001, 3.33, 81.02, 80.84, 2.63)]
PBV, EVSV = {}, {}
for k, lab, d0, p0, p1, pb, ev, mc, evs in PEERS:
    inp(f"pb_{k}", f"P/B：{lab}", "x", None, f"={pb}*{p1}/{p0}", None, "Derived", SAP + f"：{d0} 頁面 P/B {pb}（報價 {p0}）× 2026-11-20 收盤 {p1:g} ÷ {p0}（" + YCL + "；帳面值不變）", "資料商口徑", DV)
    inp(f"evs_{k}", f"EV／營收：{lab}", "x", None, f"=({ev}-{mc}+{mc}*{p1}/{p0})/({ev}/{evs})", None, "Derived", SAP + f"：{d0} 頁面 EV {ev}、市值 {mc}（十億，當地幣）、EV／營收 {evs}；市值按 2026-11-20 收盤等比例換算，負債與營收不變", "近四季營收口徑", DV)
    PBV[k] = pb * p1 / p0; EVSV[k] = (ev - mc + mc * p1 / p0) / (ev / evs)
inp("evs_sha", "EV／營收：Schaeffler SHA0.DE（軸承、傳動、致動器）", "x", None, "=(944.88*4.83+6482+1091+362+125+158-2277)/(23492-17672+17481)", None, "Derived", SHA9, "股數 944.88 百萬為資料商值，乘 SHA0.DE 2026-11-20 收盤 4.83；退休金負債未取得、未計入。資料商頁面 EV／營收 0.51（報價日未顯示）只作對照；P/B 頁面無值，未進 P/B 中位數", CO)
EVSV["sha"] = (944.88 * 4.83 + 6482 + 1091 + 362 + 125 + 158 - 2277) / (23492 - 17672 + 17481)
inp("pb_med", "同業 P/B 中位數（5 家；進 Comparable）", "x", "=pb_nxt", "=MEDIAN(pb_shh,pb_zdl,pb_nxt,pb_hiwin,pb_tuopu)", "=pb_shh", "Derived", "5 家中位數；少於約 8 家不做迴歸", "低＝耐世特（純汽車零件）；高＝雙環傳動（汽車齒輪）。同業多含機器人題材定價且有獲利，和大 ROE 為負，本法偏高")
inp("evs_med", "同業 EV／營收中位數（6 家；進 Comparable）", "x", "=evs_nxt", "=MEDIAN(evs_shh,evs_zdl,evs_nxt,evs_hiwin,evs_tuopu,evs_sha)", "=evs_hiwin", "Derived", "6 家中位數", "低＝耐世特；高＝上銀")
PB_MED = statistics.median(PBV.values()); EVS_MED = statistics.median(EVSV.values())
inp("pb_self", "和大現行 P/B（現價 ÷ 2026-09-30 每股淨值）", "x", None, "=px/(eq_q3/sh_v)", None, "Derived", "現價 ÷（推算的 9 月底母公司權益 ÷ 股數）", "只作對照，不進模型")
inp("evs_self", "和大現行 EV／營收（近四季）", "x", None, "=(px*sh_v+nd_v+nci_v)/(1248.557+1193.41+1161.807+1232.985)", None, "Derived", "（市值＋淨負債＋非控制權益）÷ 2025Q4–2026Q3 營收 4,836.8（" + WGI + "）", "只作對照，不進模型")
inp("pe_vendor", "資料商前瞻 P/E（2026-10-30 報價 42.70）", "x", None, 123.77, None, "Interested-party", SAS, "隱含前瞻 EPS 約 0.34 元；分析師家數與年度未顯示。只作對照，不進模型", DV)

sec("I. 12 月 25 日修正新增的輸入")
inp("opx_fy27", "FY2027 營業費用率（之後線性降到 FY2030 的 opx_r）", "%", 0.14, 0.17, 0.19, "Assumed", "2026 前三季 19.3%（營業費用 692 ÷ 營收 3,588；" + WGI + "）；17% × FY2027 營收約 9.2 億元，與 2026 年全年約 9.5 億元相近", "v0.1 由 2026 年 19% 一年內直接掉到 13%（費用金額少四分之一），沒有依據")
inp("opx_opt", "樂觀情境的營業費用率加減（FY2027 起）", "pt", None, -0.02, None, "Assumed", "FY2030 為 11%＝FY2023 實績（營收 66 億元時 11.0%；" + SAI + "）；營收放大後費用攤薄", "v0.1 情境 A 與基準用同一費用率，低估樂觀情境")
inp("rbt_ramp", "機器人減速機 FY2027 出貨期間比例（全部情境）", "x", 0.25, 0.5, 1.0, "Assumed", CTEE12 + "：2027 年下半年開始放量", "只算半年")
inp("ltinv_v", "長期投資與交易目的證券（帳面，2026-06-30）", "NT$M", None, "=456.33+19.77", None, "Verified", SAB + "：長期投資 456.33＋交易目的證券 19.77", "v0.1 漏計；以帳面加回，每股約 1.7 元")
inp("evs_auto", "同業 EV／營收中位數：只取汽車零件 4 家（雙環傳動、拓普、耐世特、Schaeffler）", "x", None, "=MEDIAN(evs_shh,evs_tuopu,evs_nxt,evs_sha)", None, "Derived", "4 家中位數；和大約 84% 營收是汽車傳動零件", "上銀（線性傳動設備）、中大力德（減速機，題材倍數）業務不同，不進基準情境")
inp("pbm_A", "情境 A 套用的 P/B", "x", None, "=pb_med", None, "Derived", "樂觀情境：恢復獲利，市場給同業中位數", "")
inp("pbm_B", "情境 B 套用的 P/B", "x", "=pb_nxt", 1.0, "=pb_self", "Assumed", "基準情境到 FY2032 仍淨損、股東權益報酬率為負，合理價不高於帳面；給 1.0 倍", "低＝耐世特（有小幅獲利的汽車零件廠）；高＝和大現行倍數。v0.1 把有獲利同業的中位數直接套用")
inp("pbm_C", "情境 C 套用的 P/B", "x", None, "=pb_nxt", None, "Derived", "保守情境：同業最低（耐世特）", "")
inp("evsm_A", "情境 A 套用的 EV／營收", "x", None, "=evs_med", None, "Derived", "樂觀情境：市場把機器人題材倍數一併給和大（6 家中位數）", "")
inp("evsm_B", "情境 B 套用的 EV／營收", "x", "=evs_nxt", "=evs_auto", "=evs_med", "Derived", "基準情境：汽車零件 4 家中位數", "高＝6 家中位數（v0.1 做法）")
inp("evsm_C", "情境 C 套用的 EV／營收", "x", None, "=evs_nxt", None, "Derived", "保守情境：同業最低（耐世特）", "")

FAMS = list(FAM.items()) + list(FAM2.items())
FAM_LIST = [(f, v[0]) for f, v in FAMS] + [(f"hmkt_fy{y % 100}", f"全球諧波減速機市場規模 {y}（線 6）") for y in range(2026, 2033)] + [("gm_fy27", "FY2027 毛利率"), ("gm_fy30", "FY2030 毛利率"), ("pbm", "套用的 P/B"), ("evsm", "套用的 EV／營收")]


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref):
        assert not re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", name) and not re.match(r"[RrCc][0-9]", name), name
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額新台幣百萬元、股數百萬股、EPS 與股價新台幣元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」或「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    pend = {}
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
            if isinstance(v, str) and "§" in v: pend[(r, col)] = v
            if col == 5: c.font = BLUE
            c.number_format = "yyyy-mm-dd" if u == "日期" else ("0.0%" if u in ("%", "%/年", "pt") else "#,##0.00")
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM_LIST:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC):
            c = IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
            c.number_format = "#,##0" if f.startswith("hmkt_") else "0.00" if f in ("pbm", "evsm") else "0.0%"
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); KR[f + "_scn"] = r; r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}").number_format = "0%"
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（新台幣百萬元，IFRS；EPS 與每股股利為元）。FY2023–FY2024 取自資料商轉錄的年報；FY2025 為 2026-05-13 重編後數字（營收、淨利、EPS、權益取自重編公告，毛利、營業利益、稅前、所得稅為重編後四季加總）；2026 前三季為季報加總。公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025（重編後）", "2026 前三季", "標記", "來源"])
    HR = [("h_rev", "營收", 6599, 5774, "=4807.719", "=1193.41+1161.807+1232.985", "Verified", SAI + "；FY2025：" + RST + "；前三季：" + WGI),
          ("h_gp", "毛利", 1141.0, 681.74, "=85.475+46.262+48.17-46.927", "=77.806+79.811+18.987", "Verified", SAI + "；FY2025 與前三季為季數加總（" + WGI + "；Derived）"),
          ("h_opex", "營業費用", "=B4-B6", 795.71, "=D4-D6", "=E4-E6", "Verified", SAI + "；FY2023、FY2025 與前三季＝毛利 − 營業利益（Derived；FY2023 資料商列 725.51，與毛利 1,141、營業利益 415.59 有 0.1 的進位差）"),
          ("h_op", "營業利益", 415.59, -113.97, "=-75.062-124.779-78.86-227.737", "=-161.269-123.125-230.998", "Verified", SAI + "；FY2025 與前三季為季數加總（" + WGI + "；Derived）"),
          ("h_pbt", "稅前利益", 362.6, 234.43, "=-62.056-493.3-16.388-190.593", "=-169.711-176.088-250.454", "Verified", "同上"),
          ("h_tax", "所得稅（負值＝所得稅利益）", 37.94, 38.47, "=41.196-61.857+27.99+2.015", "=-21.391-11.167-5.061", "Derived", "稅前 − 合併淨利（" + WGI + "）；FY2023–FY2024：" + SAI),
          ("h_ni", "稅後淨利（歸屬母公司）", 327.21, 195.06, -763.293, "=-1.96*278.96", "Verified", SAI + "；FY2025：" + RST + "；前三季＝季 EPS 合計 −1.96 元 × 278.96 百萬股（" + SDE + "；Derived）"),
          ("h_eps", "基本 EPS（元）", 1.17, 0.70, -2.74, "=-0.52-0.59-0.85", "Verified", SAI + "；" + RST + "；" + SDE),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ 基本 EPS）", "=B9/B10", "=C9/C10", "=D9/D10", "=E9/E10", "Derived", "淨利 ÷ 基本 EPS"),
          ("h_da", "折舊與攤銷（現金流量表）", 715.91, 716.52, 731.25, NA, "Verified", SAC + "（FY2025 為重編前）"),
          ("h_cx", "資本支出", 1004.0, 526.17, 643.39, NA, "Verified", SAC),
          ("h_divp", "發放現金股利", 447.23, 279.52, 225.25, 0, "Verified", SAC + "；2026 年：FY2025 虧損未配息（" + SAS + "；Derived）"),
          ("h_dps", "每股現金股利（元；所屬年度）", 1.0, 0.8, 0, NA, "Verified", SAI + "；FY2025 未配息（" + SAS + "）"),
          ("h_ar", "應收帳款（年底）", NA, NA, 2300.0, NA, "Verified", SAB + "（2025-12-31，重編前）"),
          ("h_inv", "存貨（年底）", NA, NA, 2565.0, NA, "Verified", SAB),
          ("h_ap", "應付帳款（年底）", NA, NA, 770.43, NA, "Verified", SAB),
          ("h_eq", "歸屬母公司權益（年底；前三季欄為 9 月底推算）", NA, NA, 7678.556, "=eq_q3", "Verified", RST + "；9 月底：In 頁 eq_q3（Derived）")]
    for i, (k, lab, a, b, c, d, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            cc.number_format = "0.00" if k in ("h_eps", "h_dps") else "#,##0.0"
        H.cell(i, 6, tag); H.cell(i, 7, src)
        for j, sfx in enumerate(("23", "24", "25", "9m")): dn(f"{k}_{sfx}", f"Hist!${'BCDE'[j]}${i}")
    i = 3 + len(HR)
    H.cell(i, 1, "營運資金 ÷ 營收（應收＋存貨 − 應付；Derived）"); H.cell(i, 4, "=(h_ar_25+h_inv_25-h_ap_25)/h_rev_25"); H[f"D{i}"].number_format = "0.0%"
    H.cell(i + 1, 1, "檢查：毛利 − 營業費用 − 營業利益（應為 0）")
    for j in range(4): H.cell(i + 1, 2 + j, f"=ROUND({'BCDE'[j]}4-{'BCDE'[j]}5-{'BCDE'[j]}6,6)")
    H.cell(i + 2, 1, "毛利率（Derived）")
    for j in range(4): H.cell(i + 2, 2 + j, f"={'BCDE'[j]}4/{'BCDE'[j]}3").number_format = "0.0%"
    H.cell(i + 3, 1, "註：FY2025 重編使營收增加 45、母公司淨損擴大 6.8 百萬元；資料商的 FY2025 毛利 138.9、營業利益 −500.5 為重編前，本頁改用重編後的季數加總（毛利 133.0、營業利益 −506.4）。FY2021–FY2022 營業利益 452、539，營收 6,686、7,339（" + SAI + "），本頁不列")
    H.column_dimensions["A"].width = 46

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益（新台幣百萬元，IFRS；合併淨利含非控制權益）。來源：季損益表（玩股網轉錄）與季 EPS（財報狗）"
    hdr(Q, 2, ["項目", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26", "標記", "來源", "來源誘因"])
    qrows = [("營收", 1193.877, 1248.557, 1193.41, 1161.807, 1232.985, "Verified", WGI),
             ("毛利", 48.17, -46.927, 77.806, 79.811, 18.987, "Verified", WGI),
             ("毛利率", "=B4/B3", "=C4/C3", "=D4/D3", "=E4/E3", "=F4/F3", "Derived", "毛利 ÷ 營收"),
             ("營業利益", -78.86, -227.737, -161.269, -123.125, -230.998, "Verified", WGI),
             ("營業利益率", "=B6/B3", "=C6/C3", "=D6/D3", "=E6/E3", "=F6/F3", "Derived", "營業利益 ÷ 營收"),
             ("稅前利益", -16.388, -190.593, -169.711, -176.088, -250.454, "Verified", WGI),
             ("合併淨利（含非控制權益）", -44.378, -192.608, -148.32, -164.921, -245.393, "Verified", WGI),
             ("基本 EPS（元）", NA, -0.66, -0.52, -0.59, -0.85, "Verified", SDE),
             ("營收年增", NA, NA, NA, NA, "=F3/B3-1", "Derived", "Q3'26 ÷ Q3'25 − 1")]
    for i, (lab, *vals, tag, src) in enumerate(qrows, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate(vals):
            cc = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            cc.number_format = "0.0%" if ("率" in lab or "年增" in lab) else "0.00" if "EPS" in lab else "#,##0.0"
        Q.cell(i, 7, tag); Q.cell(i, 8, src); Q.cell(i, 9, CO if tag == "Interested-party" else "")
    g0 = 3 + len(qrows) + 1
    Q.cell(g0, 1, "營收結構（公司法說，2026 上半年）：汽車傳動零件約 85%、北美約 69%；主要客戶 Tesla、Rivian、BorgWarner、Ford（" + FUG + "；Interested-party）")
    Q.cell(g0 + 1, 1, "月營收：2026 年 7–10 月 439.7、460.1、334.6、491.0 百萬元，年增 9.6%、13.7%、−13.8%、18.5%（" + YRV + "；" + WIN + "）")
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：汽車傳動零件、其他既有業務、機器人減速機（命題子列）→ 標準損益表（IFRS）→ 現金流與權益（新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績加第 4 季模型、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["auto", "oth_core", "robot", "oth", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "mi", "ni", "nim",
            "sh", "eps", "nig", "pai", "da", "cx", "dwc", "fcff", "div", "fcfad", "eq", "bvps", "hmkt"]
    LAB = ["營收：汽車傳動零件", "其他：既有業務（機車、農機、電動自行車、航太、半導體設備等；子列）", "其他：機器人減速機（命題子列，增量）", "營收：其他", "營收（合併）",
           "檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 其他（應為 0）",
           "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業費用率", "營業利益", "營業利益率", "業外收支淨額", "稅前利益", "所得稅", "非控制權益損益", "稅後淨利（歸屬母公司）", "淨利率",
           "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率", "實體 AI 分部（機器人減速機）占合併營收", "折舊與攤銷", "資本支出", "營運資金增加",
           "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "發放現金股利", "自由現金流扣稅後利息與股利（收支關卡用）", "歸屬母公司權益（年底）", "每股淨值（年底，元）",
           "參考：全球諧波減速機市場規模（百萬美元；線 6）"]
    assert len(KEYS) == len(LAB)
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k, c=c, R=R: f"{c}{R[k]}"
            prev = lambda k, p=p, R=R: f"{p}{R[k]}"
            def w(k, f, c=c, R=R): P[f"{c}{R[k]}"] = f
            if y <= 2025:
                yy = str(y)[2:]
                for k in ("auto", "oth_core", "robot", "oth", "chk1", "chk2", "pai", "dwc", "fcff", "fcfad", "hmkt", "bvps"): w(k, NA)
                w("eq", f"=h_eq_{yy}" if y == 2025 else NA)
                if y == 2025: w("bvps", f"={cell('eq')}/h_sh_25")
                w("rev", f"=h_rev_{yy}"); w("gp", f"=h_gp_{yy}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
                w("opex", f"=h_opex_{yy}"); w("opr", f"={cell('opex')}/{cell('rev')}"); w("op", f"=h_op_{yy}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("pbt", f"=h_pbt_{yy}"); w("fin", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{yy}"); w("ni", f"=h_ni_{yy}"); w("mi", f"={cell('pbt')}-{cell('tax')}-{cell('ni')}")
                w("nim", f"={cell('ni')}/{cell('rev')}")
                w("sh", f"=h_sh_{yy}"); w("eps", f"=h_eps_{yy}"); w("da", f"=h_da_{yy}"); w("cx", f"=h_cx_{yy}"); w("div", f"=h_divp_{yy}")
                w("gr", NA if y == 2023 else f"={cell('rev')}/{prev('rev')}-1"); w("nig", NA if y == 2023 else f"={cell('ni')}/{prev('ni')}-1")
                continue
            if y == 2026:
                q4 = "(3*oct_rev*(1+q4_adj))"
                q4p = f"({q4}*(gm_q4-opx_q4)+nonop_x/4)"
                w("rev", f"=h_rev_9m+{q4}")
                w("auto", f"=mix_auto*{cell('rev')}"); w("robot", 0); w("oth_core", f"={cell('rev')}-{cell('auto')}-{cell('robot')}")
                w("gp", f"=h_gp_9m+{q4}*gm_q4"); w("op", f"=h_op_9m+{q4}*(gm_q4-opx_q4)"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("pbt", f"=h_pbt_9m+{q4p}"); w("fin", f"={cell('pbt')}-{cell('op')}")
                w("tax", f"=h_tax_9m+MAX(0,{q4p})*tax_w"); w("ni", f"=h_ni_9m+{q4p}-MAX(0,{q4p})*tax_w")
                w("mi", f"={cell('pbt')}-{cell('tax')}-{cell('ni')}")
                w("sh", "=sh_v"); w("da", "=da_est"); w("cx", "=cx_est"); w("div", "=h_divp_9m")
                w("hmkt", f"=hmkt_fy26_{s}")
                w("eq", f"=eq_q3+{q4p}-MAX(0,{q4p})*tax_w")
            else:
                yy = y % 100
                ga = f"autg_fy27_{s}" if y == 2027 else f"autg_fy28_{s}" if y == 2028 else f"autg_mid_{s}" if y <= 2030 else f"autg_lt_{s}"
                go = f"othg_nr_{s}" if y <= 2028 else f"othg_mid_{s}" if y <= 2030 else f"othg_lt_{s}"
                w("auto", f"={prev('auto')}*(1+{ga}{'+aut_adj' if y == 2027 else ''})")
                w("oth_core", f"={prev('oth_core')}*(1+{go})")
                w("hmkt", f"=hmkt_fy{yy}_{s}"); w("robot", f"={cell('hmkt')}*rshr_{s}*fx*rbt_on{'*rbt_ramp' if y == 2027 else ''}")
                w("rev", f"={cell('auto')}+{cell('oth_core')}+{cell('robot')}")
                gmf = f"gm_fy27_{s}+(gm_fy30_{s}-gm_fy27_{s})*MIN({y}-2027,3)/3+gm_adj"
                w("gp", f"={cell('rev')}*({gmf})"); w("opex", f"=(opx_fy27+(opx_r-opx_fy27)*MIN({y}-2027,3)/3{'+opx_opt' if s == 'A' else ''})*{cell('rev')}"); w("op", f"={cell('gp')}-{cell('opex')}")
                w("fin", "=nonop_x"); w("pbt", f"={cell('op')}+{cell('fin')}"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("mi", 0); w("ni", f"={cell('pbt')}-{cell('tax')}-{cell('mi')}")
                w("sh", "=sh_v"); w("cx", f"={'fc_cx' if y <= 2029 else 'fc_cx_lt'}*{cell('rev')}"); w("da", f"={prev('da')}+({cell('cx')}-{prev('da')})*da_k")
                w("div", f"=payout*MAX(0,{prev('ni')})")
                w("eq", f"={prev('eq')}+{cell('ni')}-{cell('div')}")
            w("oth", f"={cell('oth_core')}+{cell('robot')}")
            w("chk1", f"=ROUND({cell('auto')}+{cell('oth')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('oth_core')}+{cell('robot')}-{cell('oth')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opr", f"={cell('opex')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("pai", f"={cell('robot')}/{cell('rev')}")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"=IF({cell('op')}>0,{cell('op')}*(1-tax_w),{cell('op')})+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}+{cell('fin')}*(1-IF({cell('pbt')}>0,tax_w,0))-{cell('div')}")
            w("bvps", f"={cell('eq')}/{cell('sh')}")
        P.cell(R["auto"], 2, "FY2026＝合併營收 × 汽車占比（上半年 85% 代全年）；FY2027 起＝前一年 ×(1＋年增)；FY2023–FY2025 分類金額未取得")
        P.cell(R["oth_core"], 2, "FY2026＝合併營收 − 汽車 − 機器人；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["robot"], 2, "全球諧波減速機市場（線 6）× 和大份額 × 匯率 × 開關；公司未揭露機器人營收（FY2026 視為 0，含在其他既有業務）")
        P.cell(R["rev"], 2, "FY2026＝前三季實績＋10 月營收 × 3 ×(1＋偏離)")
        P.cell(R["gp"], 2, "FY2026＝前三季毛利＋第 4 季營收 × 第 4 季毛利率；FY2027 起＝營收 × 毛利率路徑（FY2027→FY2030 線性，之後持平）")
        P.cell(R["tax"], 2, "稅前為正時 × 稅率；虧損年度為 0（不認列所得稅利益）")
        P.cell(R["ni"], 2, "FY2026＝前三季實績（季 EPS × 股數）＋第 4 季稅前；FY2027 起非控制權益損益以 0 計")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；營業虧損時不計稅")
        P.cell(R["fcfad"], 2, "＝FCFF ＋ 業外 ×(1 − 稅率；稅前虧損時不計稅) − 股利")
        P.cell(R["eq"], 2, "FY2026＝9 月底推算值＋第 4 季淨利；之後＋淨利 − 股利")
        for k in ("gr", "gm", "opr", "opm", "nim", "nig", "pai"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for k in KEYS:
            if k in ("gr", "gm", "opr", "opm", "nim", "nig", "pai"): continue
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "#,##0.00" if k in ("eps", "sh", "bvps") else "#,##0"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 58; P.column_dimensions["B"].width = 34
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "robot", "auto"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
    for (r_, col), v in pend.items():
        IN.cell(r_, col, v.replace("§EPSB§", str(PR["B"]["eps"])))

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（新台幣百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息借款含融資租賃）"; D["B5"] = "=debt_w"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)＋加減"; D["B8"] = "=MIN(g_cap,rf)+g_adj"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金＋長期投資（負值＝淨負債；推算至 2026-09-30）"; D["B10"] = "=-nd_v+ltinv_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+debt_w*kd*(1-tax_w))/((px*sh_v)+debt_w)+wacc_adj-wacc,9)"
    D["A12"] = "負債 ÷（負債＋股權市值）"; D["B12"] = "=B5/(B4+B5)"
    for rr_ in range(3, 13): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9, 12) else "#,##0.0"
    DR = {}; rr = 14
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT（營業虧損時不計稅）", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"=IF({c}{b}>0,{c}{b}*(1-tax_w),{c}{b})"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},6)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
            for q_ in (0, 1, 2, 3, 4, 5, 9): D[f"{c}{b+q_}"].number_format = "#,##0"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金＋長期投資（負值＝淨負債；推算至 2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 非控制權益（帳面值）", "=-nci_v"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日；股權價值為負時以 0 計）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=MAX(0,B{t+9}*(1+ke)^t_tgt-dps_tgt)"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(G{b+1}>0,B{t+2}/G{b+1},\"N/M\")"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", f"=MAX(0,((B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-dps_tgt)")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
            D.cell(t + i, 2).number_format = "0.0%" if i == 11 else "#,##0.0" if i in (9, 10, 13, 14) else "#,##0"
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6, eqv=t + 8)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 64

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF 與 Comparable 加權；Comparable＝P/B 法（各情境倍數 × FY2027 年底每股淨值）與 EV／營收法（各情境倍數 × FY2027 營收 − 2027 年底淨負債＋長期投資 − 非控制權益）加權（公司虧損，本益比法不適用）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：對外不公開目標價"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁；股權價值為負時以 0 計")
    r_pb = vrow("Comparable P/B 法：各情境 P/B × FY2027 年底每股淨值", [f"=pbm_{s}*PL!G{PR[s]['bvps']}" for s in SC],
                "同業 P/B 分母為最近一期帳面值，目標時點（2027 年底）的最近一期＝FY2027 年底；倍數 A＝同業中位數、B＝1 倍帳面、C＝同業最低")
    r_evs = vrow("Comparable EV／營收法：（各情境 EV／營收 × FY2027 營收 − 2027 年底淨負債＋長期投資 − 非控制權益）÷ 股數", [f"=MAX(0,evsm_{s}*PL!G{PR[s]['rev']}-(nd_v-PL!F{PR[s]['fcfad']}*stub_frac-PL!G{PR[s]['fcfad']})+ltinv_v-nci_v)/sh_v" for s in SC],
                 "同業倍數分母為近四季營收，目標時點的近四季＝FY2027；淨負債推到 2027 年底；股權價值為負時以 0 計")
    r_cu = vrow("Comparable（未調整）：P/B 法 × P/B 權重 ＋ EV／營收法 ×（1 − P/B 權重）", [f"=w_pb*{L}{r_pb}+(1-w_pb)*{L}{r_evs}" for L in "BCD"],
                "公司虧損，不用本益比法（補充工作單第 4 點預設 FY2027 不適用；理由見 README）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺同期歷史倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_px = one("現價（In 頁股價）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣稅後利息與股利合計（新台幣百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})").number_format = "#,##0"
    V.cell(vr, 6, "FY2026 含前三季實績之推算（FY2026 FCFF 以全年模型值計）"); vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-0.5))))),"#,##0.0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pbx = one("現價 ÷ 情境 B FY2026 年底每股淨值（倍）", f"=px/PL!F{PR['B']['bvps']}", "對照同業 P/B 中位數")
    r_pbr = one("和大現行 P/B ÷ 同業 P/B 中位數", "=pb_self/pb_med", "只作對照")
    r_evr = one("和大現行 EV／營收 ÷ 同業 EV／營收中位數", "=evs_self/evs_med", "只作對照")
    r_nde = one("淨負債 ÷ 股權市值（倍）", "=nd_v/(px*sh_v)", "")
    r_e27 = one("情境 B FY2027 EPS（元）", f"=PL!G{PR['B']['eps']}", "")
    r_op30 = one("情境 B FY2030 營業利益率", f"=PL!J{PR['B']['opm']}", "")
    r_pai = one("實體 AI 分部（機器人減速機）占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['pai']}", "公司未揭露機器人營收，FY2026 列 0（下限）")
    r_pai30 = one("實體 AI 分部占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['pai']}", "")
    paiv = None
    if sens:
        paiv = sens.get("paiv")
    r_paiv = one("實體 AI 分部占估值比重（機器人減速機歸零時加權目標價降幅；整本重算，常數）", paiv if paiv is not None else "未計算", "Sens 頁 rbt_on＝0 案例")
    r_aut = one("汽車傳動零件占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['auto']}/PL!G{PR['B']['rev']}", "評等主要由汽車傳動零件的獲利回復與資產負債決定")
    r_tvs = one("終值占企業價值（情境 B）", f"=DCF!B{DR['B']['tvs']}")
    w9 = sens.get("wacc9") if sens else None
    r_w9u = one("WACC 改為 9%：上檔空間（敏感度案例，整本重算，常數）", w9["up"] if w9 else "未計算", "其餘輸入不變；Sens 頁同名案例")
    r_w9r = one("WACC 改為 9%：估值評等", w9["rt"] if w9 else "未計算", "")
    r_w9t = one("WACC 改為 9%：加權目標價（元）", w9["tp"] if w9 else "未計算", "台股：對外不公開")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_pai, r_pai30, r_paiv, r_aut, r_tvs, r_op30, r_w9u): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_pb, r_evs, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_vg, r_w9t): V[f"B{rr_}"].number_format = "#,##0.00"
    V[f"B{r_vg}"].number_format = "#,##0"
    for rr_ in (r_pbx, r_pbr, r_evr, r_nde, r_pd2, r_dist, r_e27): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 76; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3, vg=r_vg,
              tps=r_tps, dcfr=r_dcf, pb=r_pb, evs=r_evs, cu=r_cu, ca=r_ca, pd2=r_pd2, gj=r_gj, wk=r_wk, pbx=r_pbx, pbr=r_pbr, evr=r_evr, nde=r_nde, e27=r_e27, op30=r_op30,
              pai=r_pai, pai30=r_pai30, paiv=r_paiv, aut=r_aut, tvs=r_tvs, px=r_px, w9u=r_w9u, w9r=r_w9r, w9t=r_w9t)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司說法、資料商對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或資料商", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收年增率", f"=PL!F{B_['gr']}", 0.075, "公司全年目標 5–10%（取中點；" + "富果 2026-07-22 法說摘要；Interested-party）；前 11 月實績年增 3.3%"),
          ("FY2026 營收（新台幣百萬元）", f"=PL!F{B_['rev']}", "=4548+361.269", "對照：前 11 月實績 4,548 ＋ 去年 12 月同額（Derived，簡單外推）"),
          ("FY2027 汽車傳動零件營收增量（新台幣百萬元）", f"=PL!G{B_['auto']}-PL!F{B_['auto']}", 2760, "公司 2025-06 稱 2027 年減速齒輪箱 10 億元＋美國電動卡車 17.6 億元（中央社；Interested-party；為專案營收而非增量，2026 年同類目標未見於實績）"),
          ("FY2027 EPS（元）", f"=PL!G{B_['eps']}", "=42.7/pe_vendor", "資料商前瞻 P/E 123.77 隱含 EPS（2026-10-30 報價 42.70 ÷ 123.77；年度與家數未顯示；只看方向）"),
          ("FY2026 第 4 季隱含營業利益率", f"=(PL!F{B_['op']}-h_op_9m)/(PL!F{B_['rev']}-h_rev_9m)", "=Q!F7", "對照第 3 季營業利益率"),
          ("機器人減速機營收 FY2030（新台幣百萬元）", f"=PL!J{B_['robot']}", "未找到", "公司未揭露機器人營收、出貨或客戶")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_)
        RC.cell(i, 4, f"=B{i}-C{i}" if not (isinstance(b_, str) and not b_.startswith("=")) else "未找到"); RC.cell(i, 5, n)
        fmt = "0.0%" if ("率" in l) else "#,##0" if "百萬元" in l else "0.00"
        for L in "BCD": RC[f"{L}{i}"].number_format = fmt
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"])
        for L in "CD": RC[f"{L}{i}"].number_format = "0.000"
        i += 1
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
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "上檔空間"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1 if base_tp else 0)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, (cs["dcf"] / sens["base"]["dcf"] - 1) if sens["base"]["dcf"] else "N/M"); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs["up"])
            for L in "EGI": SE[f"{L}{sr}"].number_format = "0.0%"
            SE[f"D{sr}"].number_format = "#,##0.00"; SE[f"F{sr}"].number_format = "#,##0.00"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整），故「相對倍數係數＝1」案例＝基準。沒有區間的鍵不列案例；線 6 諧波減速機市場的基準列不另設區間（線模型低／高已作情境 C／A）。DCF 基準為零時「DCF 相對基準」記為 N/M。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 30

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品「下游取數」頁；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    h26, h30, h32 = HMKT[2026], HMKT[2030], HMKT[2032]
    rec = [("全球諧波減速機市場規模 2026／2030／2032（低／基準／高）", "6（共用零組件）",
            f"2026：{h26[0]:,.0f}／{h26[1]:,.0f}／{h26[2]:,.0f}；2030：{h30[0]:,.0f}／{h30[1]:,.0f}／{h30[2]:,.0f}；2032：{h32[0]:,.0f}／{h32[1]:,.0f}／{h32[2]:,.0f}", "百萬美元", "五線歸因（工業機器人、人形、AMR、智慧車、Robotaxi 拉動）",
            f"{L6} 下游取數!B{h26[3]}:D{h32[3]}", "Derived", "In 頁 hmkt 各列（情境 C／B／A）→ PL 機器人減速機子列", "一致（照取）；2027–2029、2031 為本模型幾何內插（線模型未給）"),
           ("行星減速機市場規模", "6（共用零組件）", "未取得（線 6 下游取數未列行星減速機）", "—", "—", f"{L6} 下游取數頁", "—", "未進公式",
            "線模型沒有此變數；和大的人形關節減速機含諧波與行星兩類，本模型只用諧波市場作份額基數（偏低或偏高皆可能）"),
           ("和大在諧波減速機的份額", "6（共用零組件）", "未取得（線 6 份額頁未列和大；哈默納科、綠的諧波、來福主導）", "%", "全球", f"{L6} 份額頁", "—", "In 頁 rshr 為 Assumed 0.5%（0–1%）", "一致（線模型亦未取得）"),
           ("全球人形機器人出貨", "4（人形）", "未讀取", "台／年", "—", f"{L4} 下游取數頁", "—", "未進公式", "不讀：本模型以線 6 的減速機市場（已含人形拉動）為基數，避免重複計算"),
           ("汽車傳動零件（燃油車與電動車的齒輪、差速器、馬達軸）", "1b（智慧車）", "不取線 1b 變數", "—", "線 1b 下游取數為自駕電子、線控底盤每車內容與滲透率，沒有傳動齒輪或北美電動車產量變數", f"{L1B} 下游取數頁", "—", "汽車年增為自設（Assumed；依月營收與公司說法）",
            "自設：線模型沒有可對應的變數（傳動齒輪與自駕等級無直接關係）"),
           ("實體 AI 分部占營收", "—", "見 Val 頁（機器人減速機；FY2026 列 0，情境 B FY2030 見 Val）", "%", "只計機器人減速機；汽車傳動零件不計入（不是自駕內容）", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("實體 AI 分部占估值", "—", "見 Val 頁（機器人減速機歸零時加權目標價的降幅）", "%", "整本重算", "Val 頁、Sens 頁 rbt_on 案例", "Derived", "Val 頁占比列", "不適用"),
           ("評等由哪個分部決定", "—", "汽車傳動零件（約 85% 營收）的獲利回復，加上淨負債與每股淨值", "—", "Comparable 的 P/B 法以全公司帳面值計；DCF 由全公司毛利率決定", "Sens 頁", "Derived", "Sens 頁毛利率、P/B、EV／營收各案", "不適用")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 40; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("毛利率無法回復（稼動不足、缺工、折舊占營收約 16%）", "是（情境 C 與毛利率 Sens）", "FY2024 起毛利率由 17% 降到個位數，2025 年第 4 季為負", "季毛利率、月營收"),
             ("高負債與借款到期（淨負債大於股權市值；2026Q3 借款大量轉列一年內）", "部分（淨負債進估值；再融資未建模）", "連續虧損下的再融資條件未知", "季報借款明細、利息費用、銀行授信"),
             ("北美電動車客戶集中（Tesla、Rivian、BorgWarner、Ford）", "部分（汽車年增情境）", "客戶別營收未揭露（未找到）", "客戶交車量、月營收"),
             ("財報品質：2025 年財報重編（收入與成本認列時點）", "否", "重編金額小，但反映內控風險", "2026 年報會計師意見"),
             ("匯率（美元銷售占六成以上）", "部分（業外不預測匯兌）", "新台幣每升值 1 元營收約減 1 千萬元以上（公司 2025-06 說法）", "美元兌新台幣"),
             ("機器人減速機無公開訂單與營收", "是（份額 0–1%）", "客戶名稱保密", "法說是否揭露機器人營收"),
             ("新事業（半導體測試分類機、電動自行車、航太）燒錢", "部分（營業費用率）", "研發費用推高 2026 營業費用率至 19%", "營業費用率"),
             ("同業倍數含機器人題材定價", "是（P/B 與 EV／營收兩法並列、Sens）", "同業多有獲利，和大 ROE 為負", "同業倍數變化")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAB, SAC, SAS, WGI, WGB, SDE, RST, YRV, WIN, WIN11, CTEE12, FUG, CNA6, UAN9, YCL, RFT, DAM, SAP,
                            L6 + "（下游取數、份額）", L4 + "（下游取數；未讀）", L1B + "（下游取數）", "physical_ai/map/profiles/1536.md（背景）", "physical_ai/map/data/positions.csv（分組：共用零組件、精密減速機）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"和大工業 Hota Industrial（1536.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（第 3 季財報、11 月營收 12 月 10 日公告）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：和大的價值取決於本業（約 84% 營收是汽車傳動零件，其中燃油車 61%、電動車 23%）能否把毛利率從個位數拉回、在高負債下撐過虧損期；人形機器人減速機（實體 AI）仍在送樣驗證、公司目標 2027 年下半年放量，未揭露營收，不是承重項"
    RD["A4"] = (f'="在汽車傳動零件 FY2027 年增（情境 B）"&TEXT(autg_fy27_B,"0%")&"、FY2030 毛利率 "&TEXT(gm_fy30_B,"0.0%")&"、營業費用率 "&TEXT(opx_r,"0.0%")&"、基準情境 P/B "&TEXT(pbm_B,"0.00")&" 倍、EV／營收 "&TEXT(evsm_B,"0.00")&" 倍的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.0")&" 元（DCF "&TEXT(Val!B{r_dcft},"0.0")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣利息與股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：推翻看空：單季毛利率連續兩季高於 10%；營業利益單季轉正；處分資產或引資使淨負債明顯下降；公司揭露機器人減速機營收超過合併營收 5%（命題需改寫）。反而加重看空：單季毛利率連續兩季低於 3%；月營收年增率連續三個月為負；利息費用年化超過 3.5 億元，或現金增資"
    RD["A7"] = (f'="範圍與多角化：汽車傳動零件、其他既有業務（機車、農機、電動自行車、航太、半導體設備）、機器人減速機（命題子列）。實體 AI 分部（機器人減速機）占 FY2026 合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"（公司未揭露，列 0 為下限）、情境 B FY2030 占 "&TEXT(Val!B{r_pai30},"0.0%")&"，占估值約 "&IF(ISNUMBER(Val!B{r_paiv}),TEXT(Val!B{r_paiv},"0.0%"),"未計算")&"（歸零時加權目標價降幅）；汽車傳動零件占 FY2027 營收 "&TEXT(Val!B{r_aut},"0%")&"，評等主要由它的獲利回復與資產負債決定"')
    RD["A8"] = (f'="命題回覆：問：本業能否回到獲利、支撐現價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.00")&" 元，FY2030 營業利益率 "&TEXT(Val!B{r_op30},"0.0%")&"；淨負債是股權市值的 "&TEXT(Val!B{r_nde},"0.0")&" 倍，三情境的現金流折現股權價值都不為正。現價是 FY2026 年底每股淨值的 "&TEXT(Val!B{r_pbx},"0.00")&" 倍（同業中位數 "&TEXT(pb_med,"0.00")&" 倍，但同業有獲利）；上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，投資建議 "&Val!B{r_rec}&"。問：實體 AI（機器人減速機）有多重要？答：情境 B FY2030 只占營收 "&TEXT(Val!B{r_pai30},"0.0%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="結論（條件式；台股對外不公開目標價）：在汽車傳動零件 FY2027 年增 "&TEXT(autg_fy27_B,"0%")&"、FY2030 毛利率 "&TEXT(gm_fy30_B,"0.0%")&"、基準情境 P/B "&TEXT(pbm_B,"0.00")&" 倍的基準假設下，上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"（DCF 貢獻 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、Comparable 貢獻 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"），估值評等 "&Val!B{r_rt}&"，收支關卡 "&Val!B{r_gj}&"，投資建議 "&Val!B{r_rec}&"；距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點"')
    RD["A10"] = "限制：2026-09-30 借款與現金明細、前三季現金流量、各產品別年度營收與利潤、客戶別營收、機器人減速機營收與出貨皆未取得；淨負債為 6 月底加第 3 季推算。公司虧損，Comparable 不用本益比；基準情境 P/B 給 1 倍帳面、EV／營收只取汽車零件同業，都是判斷，不是觀察值。三情境的現金流折現股權價值都低於零，以 0 計"
    if sens:
        brt = sens["base"]["rt"]; fl = [c for c in sens["cases"] if c["rt"] != brt]
        RD["A11"] = (f"穩健性：敏感度 {len(sens['cases'])} 案中有 {len(fl)} 案的估值評等與基準（{brt}）不同（" + "、".join(dict.fromkeys(c["rt"] for c in fl)) + "）；"
                     + "只看情境 C 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_C") + "、只看情境 A 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_A")
                     + "、WACC 改為 9% 時為" + sens["wacc9"]["rt"] + "。") if fl else f"穩健性：敏感度 {len(sens['cases'])} 案的估值評等都與基準（{brt}）相同"
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_hota")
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
                subprocess.run(["pkill", "-f", "lo_hota"]); continue
    outs = [os.path.join(outdir, os.path.basename(s)) for s in srcs]
    miss = [o for o in outs if not os.path.exists(o)]
    assert not miss, f"重算失敗：{miss[:3]}"
    return outs

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
        d["wacc"] = wb["DCF"]["B7"].value
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="hota_"); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

FXD = {"kd": 269.31 / ((12249 + 12346) / 2)}
# 敏感度低／高為公式者：以公式字串覆寫（跟著最新收盤走；v0.1 用 11 月 20 日的數字，換價後與基準不同日）
SIDEV = {("pb_med", "lo"): "=pb_nxt", ("pb_med", "hi"): "=pb_shh", ("evs_med", "lo"): "=evs_nxt", ("evs_med", "hi"): "=evs_hiwin",
         ("beta", "lo"): BETA_F + "-0.3", ("beta", "hi"): BETA_F + "+0.3", ("pbm_B", "lo"): "=pb_nxt", ("pbm_B", "hi"): "=pb_self", ("evsm_B", "lo"): "=evs_nxt", ("evsm_B", "hi"): "=evs_med"}
SIDET = {("beta", "lo"): "β＝基準 − 0.3", ("beta", "hi"): "β＝基準 ＋ 0.3"}


def short(lab):
    lab = re.sub(r"^情境 B：", "", lab)
    return re.sub(r"（[^）]*）", "", lab).strip() or lab


def solve_batch(key, lo, hi, targets, n1=9, n2=5):
    import numpy as np
    xs = list(np.linspace(lo, hi, n1))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, n2)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(n2)]
        j = next(i for i in range(n2 - 1) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = float(x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0))
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", n) or re.match(r"[RrCc][0-9]", n)]
    return len(names), bad


def scan_formulas(path):
    """補充 7：跨頁範圍不得寫成「工作表!X1:工作表Y」；回傳違規公式清單。"""
    wb = openpyxl.load_workbook(path)
    pat = re.compile(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\b")
    return [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=") and pat.search(c.value)]


def gate_check(path, VR, PR):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]
    out = []
    for j, s in enumerate(SC):
        v = V.cell(VR["gate"], 2 + j).value
        s5 = sum(P[f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        out.append((s, v, s5, abs(v - s5) < 1e-6))
    wbf = openpyxl.load_workbook(path)
    fs = [wbf["Val"].cell(VR["gate"], 2 + j).value for j in range(3)]
    return out, fs


def finalize(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="hotaf_"); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    OUT = os.path.join(dist, NAME)
    shutil.copy(out, OUT); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    nn, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{nn} 個名稱，不合規 {len(bad)} 個 {bad}"); assert not bad
    badf = scan_formulas(OUT)
    print(f"跨頁範圍公式掃描：違規 {len(badf)} 個 {badf[:3]}"); assert not badf
    gc, gf = gate_check(OUT, VR, PR)
    print("收支關卡核對", gc, gf); assert all(x[3] for x in gc)
    json.dump(dict(company="hota", ticker="1536.TW", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年上半年（占比 × 上半年營收 2,354.6，Derived）", value=round(v * 2355.217, 1), unit="NT$M",
                                           source="公司 2026-07-22 法說（富果研究摘要；汽車傳動零件約 85%，其餘為其他；Interested-party）")
                                      for n, l, v in (("汽車傳動零件", "營收：汽車傳動零件", 0.85), ("其他", "營收：其他", 0.15))],
                   sublines=[{"parent": "其他", "labels": ["其他：既有業務（機車、農機、電動自行車、航太、半導體設備等；子列）", "其他：機器人減速機（命題子列，增量）"]}],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 其他（應為 0）"],
                   note="公司未在財報揭露應報導部門別營收（未找到）；法說只給汽車傳動零件約 85% 的整數占比。FY2023–FY2025 分類金額未取得，PL 頁歷史欄標「未取得」；FY2026 以上半年占比推全年（Derived）。機器人減速機為命題子列（增量），歸屬「其他」為本模型假設。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    write_readme(OUT, VR, PR, DR, bid, sens, revs, nn, gc, gf)
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT)
        print("→", cmd[0], "結束碼", p.returncode)


def main():
    sj = os.path.join(HERE, "sens.json")
    if "--final" in sys.argv and os.path.exists(sj):
        sens = json.load(open(sj))
        if sens.get("fp") == fingerprint() and "revs" in sens:
            print("沿用 sens.json 快照（輸入指紋相同）"); finalize(sens, sens["revs"]); return
        print("輸入指紋不同，重跑敏感度")
    jobs = [("base", {})]; meta = []
    for row in ROWS:
        if row[0] == "sec": continue
        k, lab, u, lo, b, hi = row[:6]
        for side, v in (("lo", lo), ("hi", hi)):
            if v is None: continue
            if (k, side) in SIDEV: v = SIDEV[(k, side)]
            b_ = b if isinstance(b, (int, float)) else FXD.get(k)
            if isinstance(v, str) and (k, side) not in SIDEV: raise ValueError(f"{k} {side} 為公式，需在 SIDEV 指定")
            if not isinstance(v, str) and b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v}))
            meta.append((tag, short(lab) + ("（情境 B）" if k.endswith("_B") else "") + ("（低）" if side == "lo" else "（高）"), SIDET.get((k, side)) or (f"{k}{v}".replace("=", "＝") if isinstance(v, str) else f"{k}＝{v:.4g}"), k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    print("重算案例數", len(jobs))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    w9 = 0.09 - base["wacc"]
    r9 = run_cases([("wacc9", {"wacc_adj": w9})])["wacc9"]
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    cases.append(dict(drv="WACC 改為 9%（其餘輸入照基準）", set=f"wacc_adj＝{w9:.4f}（基準 WACC {base['wacc']:.2%}）", key="wacc_adj", **r9))
    old = run_cases([("oldmult", {"pbm_B": "=pb_med", "pbm_C": "=pb_med", "evsm_B": "=evs_med", "evsm_C": "=evs_med"}), ("w2", {"wacc_adj": 0.02}), ("nodcf", {"w_dcf": 0.0}),
                     ("both", {"pbm_B": "=pb_med", "pbm_C": "=pb_med", "evsm_B": "=evs_med", "evsm_C": "=evs_med", "w_dcf": 0.0}),
                     ("nolev", {"beta": "=MEDIAN(0.67*0.36+0.33,0.67*MEDIAN(0.52,0.25,1.85,1.35,1.08,0.8)+0.33)"}),
                     ("pbself", {"pbm_B": "=pb_self", "pbm_C": "=29.75/(eq_q3/sh_v)"})])
    cases.append(dict(drv="三情境都套同業中位數（舊版倍數做法；時點與淨負債用新版）", set="pbm_B、pbm_C＝pb_med；evsm_B、evsm_C＝evs_med", key="pbm_B", **old["oldmult"]))
    cases.append(dict(drv="WACC 加兩個百分點", set="wacc_adj＝0.02", key="wacc_adj", **old["w2"]))
    cases.append(dict(drv="只看同業比較、不計現金流折現", set="w_dcf＝0", key="w_dcf", **old["nodcf"]))
    cases.append(dict(drv="三情境都套同業中位數，且不計現金流折現（兩項同時改）", set="pbm、evsm 三情境＝同業中位數；w_dcf＝0", key="pbm_B w_dcf", **old["both"]))
    cases.append(dict(drv="β 不依和大負債加槓桿（和大自己與同業兩來源取中，0.77）", set="beta＝兩來源 Blume 調整後取中", key="beta", **old["nolev"]))
    cases.append(dict(drv="P/B 用和大自己的倍數（基準＝現行；保守＝11 月 20 日低點 1.16 倍）", set="pbm_B＝pb_self；pbm_C＝29.75 ÷ 每股淨值", key="pbm_B", **old["pbself"]))
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 2), f"{c['tp']/base['tp']-1:+.1%}", c["rt"])
    rb = res["rbt_on_lo"]
    paiv = 1 - rb["tp"] / base["tp"]
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("gm_adj", 0.0, -0.10, 0.25, "毛利率加減（全部情境、FY2027 起每年；基準 FY2030 毛利率 A／B／C 為 20%／14%／6%）"),
                                    ("w_pb", 0.5, 0.0, 1.0, "Comparable 內 P/B 法的權重（其餘為 EV／營收法；DCF 不受影響）"),
                                    ("pbm_B", 1.0, 0.0, 9.0, "情境 B 套用的 P/B（情境 A、C 不動；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), revs=revs, paiv=paiv, wacc9=dict(up=r9["up"], rt=r9["rt"], tp=r9["tp"], dcf=r9["dcf"], adj=w9))
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    finalize(sens, revs)


def write_readme(path, VR, PR, DR, bid, sens, revs, nn, gc, gf):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; DV = wb["DCF"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"; p1 = lambda x: f"{x*100:.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:12]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.3f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['pb'])))} | {f2(g(chr(66+i)+str(VR['evs'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    flips = [c for c in sens["cases"] if c["rt"] != g(f"B{VR['rt']}")]
    fl = "；".join(f"{c['drv']}→{c['rt']}" for c in flips[:14]) or "無"
    YS = range(2023, 2033)
    abc = lambda f, fmt="{:.0%}": "／".join(fmt.format(inv(f + "_" + x)) for x in SC)
    w9 = sens["wacc9"]
    cs = lambda d: next(c for c in sens["cases"] if c["drv"].startswith(d))
    RELY = (f"只看同業比較、不計現金流折現，上檔 {pc(cs('只看同業比較')['up'])}、{cs('只看同業比較')['rt']}；三情境都套同業中位數，上檔 {pc(cs('三情境都套同業中位數（')['up'])}、{cs('三情境都套同業中位數（')['rt']}；"
            f"兩項同時改，上檔 {pc(cs('三情境都套同業中位數，')['up'])}、{cs('三情境都套同業中位數，')['rt']}，等於假設市場一直用有獲利同業的倍數看虧損公司、又忽略還不起的借款，所以不採。")
    gtxt = "；".join(f"情境 {s} {v:,.1f}＝PL 五格相加 {s5:,.1f}" for s, v, s5, ok in gc)
    txt = f"""# physical_ai/hota — 和大工業 Hota Industrial（1536.TW）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

臺灣證券交易所上市（台股）。網站與 HTML 不公開本檔目標價。本 README 的數字由 `build_hota.py` 從重算後的成品讀出產生，不手寫。
**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：未揭露或來源分歧的輸入給區間並標 Assumed／Derived，結論只在證據邊界內成立。

## 先看：多角化、未完成與限制
- **多角化（補充工作單第 5 點）：** 實體 AI 分部（機器人減速機命題子列）占 FY2026 合併營收 **{p1(g(f"B{VR['pai']}"))}**（公司未揭露，列 0 為下限）、情境 B FY2030 占 {p1(g(f"B{VR['pai30']}"))}；占估值約 **{p1(g(f"B{VR['paiv']}"))}**（機器人減速機歸零時加權目標價的降幅，整本重算）。汽車傳動零件占 FY2027 營收 {p1(g(f"B{VR['aut']}"))}，**評等主要由汽車傳動零件的獲利回復與資產負債（淨負債、每股淨值）決定**。汽車傳動零件是燃油車（占營收 61%）與電動車（23%）的齒輪，不是自駕內容，不計入實體 AI。
- **公司虧損（FY2024 營業虧損、FY2025 起淨損）：** 本益比法不適用，Comparable 用 P/B 法與 EV／營收法各半（`w_pb`）。倍數依情境給：樂觀＝同業中位數（{inv('pbm_A'):.2f} 倍、{inv('evsm_A'):.2f} 倍），基準＝1 倍帳面與汽車零件 4 家的 EV／營收中位數（{inv('evsm_B'):.2f} 倍），保守＝同業最低（{inv('pbm_C'):.2f} 倍、{inv('evsm_C'):.2f} 倍）。乘 FY2027 年底帳面值與 FY2027 營收（目標時點的最近一期）。
- **DCF 股權價值：** 企業價值低於淨負債時每股以 0 計。情境 A／B／C 股權價值 {f0(DV[f"B{DR['A']['eqv']}"].value)}／{f0(DV[f"B{DR['B']['eqv']}"].value)}／{f0(DV[f"B{DR['C']['eqv']}"].value)} 百萬元。負值代表依這些假設，營運現金流還不起現有借款；不代表股票馬上沒有價值，因為公司仍有帳面淨值與再融資能力，這部分由 P/B 法反映。
- **折現率：** 淨負債約為股權市值的 {g(f"B{VR['nde']}"):.1f} 倍。β 用同業中位數依和大的負債比重加槓桿（{inv('beta'):.2f}），WACC {sens['base']['wacc']:.2%}。WACC 改為 9% 時：加權目標價 {f2(w9['tp'])} 元、上檔空間 {pc(w9['up'])}、估值評等 {w9['rt']}。
- **資產負債表為推算：** 2026-09-30 借款與現金明細未取得（資料商只到 2026-06-30；季資產負債表只取得總數）。淨負債 {f0(inv('nd_v'))} 百萬元＝6 月底數字 − 假設的第 3 季自由現金流；非控制權益 {f0(inv('nci_v'))} 百萬元以帳面值扣除。
- **未取得：** 前三季現金流量表；各產品別年度營收與利潤（只有法說「汽車約 85%」）；客戶別營收；機器人減速機營收、出貨、客戶；公司對 2027 年的指引；11 月中旬股價急跌與 12 月回升的原因。
- **財報重編：** FY2025 財報於 2026-05-13 重編（收入與成本認列時點）；本模型 FY2025 用重編後數字，資料商的 FY2025 毛利與營業利益為重編前（差額小）。
- **同業倍數：** 5 家 P/B 與 6 家 EV／營收取自資料商統計頁，按最新收盤等比例換算（帳面值、負債與營收不變）；Schaeffler 改用公司 2026-09-30 負債與近四季營收自行計算，只進 EV／營收。`physical_ai/` 內的同業模型（雙環傳動、上銀、拓普、耐世特、Schaeffler）README 未列每股淨值或 EV／營收，故改用資料商數字（補充工作單第 4 點只規範前瞻 P/E）。
- 歷史財務取自資料商轉錄（玩股網、stockanalysis.com）與重編公告；未讀取公司財務報告原文。目標價的算術已由未參與製作的人獨立重算相符；借款、長期投資、產品占比與前 11 月營收只有一個來源。
- **看空方向可靠，幅度不可靠：** 現金流折現三情境都以 0 計，仍占一半權重，評等是強力放空還是放空就取決於這一點。{RELY}

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**{RD['A11'].value.rstrip('。')}。** 評等變動最可能來自套用的 P/B、同業比較與現金流折現的權重。

## 估值（評價日 2026-12-31；目標時點約 12 個月）
| 情境 | DCF（推到 12 個月後） | Comparable P/B 法 | Comparable EV／營收法 | 情境目標價 | 收支關卡（FY2026–FY2030，百萬元） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 元**（DCF {f2(dcf)}、Comparable {f2(cmp_)}），現價 {f2(inv('px'))}，上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- **WACC 改為 9% 時的目標價與評等：** 加權目標價 {f2(w9['tp'])} 元（DCF {f2(w9['dcf'])}）、上檔空間 {pc(w9['up'])}、估值評等 {w9['rt']}。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC；情境 B 終值占企業價值 {g(f"B{VR['tvs']}") if isinstance(g(f"B{VR['tvs']}"), str) else p1(g(f"B{VR['tvs']}"))}；超過 100% 或 N/M 是因明確期 FCFF 現值為負、企業價值很小）50%＋Comparable 50%（P/B 法：各情境倍數 × FY2027 年底每股淨值；EV／營收法：各情境倍數 × FY2027 營收 − 2027 年底淨負債＋長期投資 − 非控制權益；兩法各半）。相對倍數係數 1.00（未調整）。
- 現價 ÷ FY2026 年底每股淨值 {g(f"B{VR['pbx']}"):.2f} 倍；和大現行 P/B ÷ 同業中位數 {g(f"B{VR['pbr']}"):.2f}；現行 EV／營收 ÷ 同業中位數 {g(f"B{VR['evr']}"):.2f}。
- 收支關卡核對（補充 7）：三情境公式為 `SUM(PL!F…:J…)`，{gtxt}。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績＋第 4 季模型、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 汽車傳動零件 | {yr('B','auto')} |
| 其他既有業務 | {yr('B','oth_core')} |
| 　機器人減速機（命題子列） | {yr('B','robot')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 稅後淨利（歸屬母公司） | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.2f}')} |
| 每股淨值（元） | {yr('B','bvps','{:,.2f}')} |
| 實體 AI 分部占營收 | {yr('B','pai','{:.1%}')} |

FY2027 EPS：情境 A {P[f"G{PR['A']['eps']}"].value:.2f}／B {P[f"G{PR['B']['eps']}"].value:.2f}／C {P[f"G{PR['C']['eps']}"].value:.2f} 元；資料商前瞻 P/E 123.77 倍隱含約 0.34 元（只作對照）。

## 主要假設（In 頁；Assumed 皆給區間；以下數字由 In 頁讀出）
- FY2026：前三季實績＋第 4 季（10、11 月實績與 12 月假設合計，寫成）＝10 月營收 {f0(inv('oct_rev'))} 百萬元 × 3 ×(1 {inv('q4_adj'):+.0%})、毛利率 {p1(inv('gm_q4'))}、營業費用率 {p1(inv('opx_q4'))}。
- 汽車傳動零件年增（A／B／C）：FY2027 {abc('autg_fy27')}，FY2028 {abc('autg_fy28')}，FY2029–30 {abc('autg_mid')}，FY2031–32 {abc('autg_lt')}。其他既有業務 FY2027–28 {abc('othg_nr')}、FY2029–30 {abc('othg_mid')}、FY2031–32 {abc('othg_lt')}。
- 機器人減速機（命題子列）＝線 6 全球諧波減速機市場（高／基準／低）× 和大份額 {abc('rshr', '{:.1%}')} × 匯率 {inv('fx'):.2f}。
- 毛利率 FY2027 {abc('gm_fy27', '{:.0%}')} → FY2030 {abc('gm_fy30', '{:.0%}')}（之後持平）；營業費用率 FY2027 {p1(inv('opx_fy27'))} → FY2030 {p1(inv('opx_r'))}（情境 A 再低 2 個百分點）；業外每年 {inv('nonop_x'):,.0f} 百萬元；稅率 {p1(inv('tax_w'))}（虧損年度不計稅）；股利發放率 {p1(inv('payout'))}（前一年有盈餘時）。
- 資本支出 ÷ 營收 {p1(inv('fc_cx'))}（FY2027–29）、{p1(inv('fc_cx_lt'))}（FY2030 起）；營運資金增加 ÷ 營收增量 {p1(inv('fc_wc'))}。
- 折現：rf {inv('rf'):.2%}（逾期，跨模型一致）、β {inv('beta'):.3f}（同業 6 家中位數 0.94，Blume 調整後依和大淨負債 ÷ 市值加槓桿）、ERP {inv('erp'):.0%}、CRP {inv('crp'):.2%}、g＝MIN(3%, rf)、RONIC＝WACC；稅前負債成本 {inv('kd'):.2%}。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 毛利率回復路徑（FY2027、FY2030） | 季毛利率；稼動與缺工說明 |
| 汽車傳動零件年增 | 月營收年增率、北美電動車客戶交車量 |
| 同業 P/B、EV／營收與兩法權重 | 同一估值日重抓的同業倍數 |
| 淨負債（推算） | 第 3 季與年度財報的借款明細 |
| 機器人減速機份額 | 公司是否揭露機器人營收、客戶 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 12 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。評等與基準不同的案例（{len(flips)} 案）：{fl}。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 6（共用零組件）：全球諧波減速機市場規模 2026／2030／2032 低／基準／高（下游取數）→ 情境 C／B／A，照取；中間年為本模型幾何內插。
- 與線模型不一致或線模型沒有的：線 6 沒有行星減速機市場與和大份額（份額為 Assumed）；不讀線 4 人形出貨（線 6 市場已含人形拉動，避免重複）；汽車傳動零件不接線 1b（線 1b 沒有傳動齒輪或北美電動車產量變數，自設年增）。

## 具名儲存格與公式掃描
全部 {nn} 個名稱以正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]` 掃描，不合規 0 個；全部公式以正則 `:(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\\$?\\d+\\b` 掃描，違規 0 個（建置時斷言）。

## 檔案
- `build_hota.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，結尾跑核對程式。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（12 月 25 日）修正紀錄：(1) β 依負債比重加槓桿，WACC 不再低於 4%；(2) 同業比較改用 FY2027 帳面值與營收、2027 年底淨負債；(3) P/B 與 EV／營收倍數依情境給，不再把有獲利同業的中位數套到虧損情境；(4) 營業費用率由 2026 年的 19% 逐年降到 13%，不再一年降完，樂觀情境降到 11%；(5) 補計長期投資；(6) 機器人減速機 2027 年只算下半年；(7) 11 月月營收核對，第四季假設不變；(8) 更正「本業是電動車齒輪」：燃油車占 61%、電動車 23%；(9) 拓普 11 月 20 日收盤更正為 48.11 元（原寫 41.10 元），並接上每週換價，同業中位數隨之上升；(10) Schaeffler 的 EV／營收改用公司 9 月底負債與近四季營收計算，接上每週換價；(11) 失效條件分成「推翻看空」與「加重看空」兩類，原本混在一起、方向相反；(12) 敏感度新增三案：兩項倍數與權重設定同時改、β 不加槓桿、P/B 用和大自己的倍數。
- v0.2（補修，12 月 25 日）：諧波減速機市場改讀線 6 v0.2（基準 2026 年 734→1,028、2030 年 1,956→2,438、2032 年 4,204→3,951 百萬美元）；對評等無影響。
- v0.1（11 月 29 日）：初版。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if "--raw" in sys.argv:
        build(sys.argv[sys.argv.index("--raw") + 1]); sys.exit(0)
    main()
