# 大立光 Largan Precision（3008.TW）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：感知／光學鏡頭；涉及智慧車與機器人）
# 用法：python3 physical_ai/largan/build_largan.py → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，並跑核對程式
#       python3 physical_ai/largan/build_largan.py --final → 輸入指紋與 sens.json 相同時沿用快照，只重建成品
# 會計年度＝曆年；IFRS（台灣）。金額：新台幣百萬元（NT$M）；股數：百萬股；EPS、股價：新台幣元。
# 公司只揭露合併營收與鏡頭像素別出貨占比（法說），本模型視為單一應報導部門「光學產品」；其下三條子列：手機與既有光學鏡頭、
# CPO 光纖陣列（FA／FAU；命題子列）、機器人與 Robotaxi 相機鏡頭（實體 AI 命題子列）。子列合計＝分部＝合併營收。
# 結構：README、In、Hist、Q、PL（三情境）、DCF、Val、Recon、Sens、對帳、Risk、Sources。DCF 公式同 docs/plan/個股DCF標準規格.md。
# 本模型適用 docs/plan/高不確定性預估工作原則.md：未揭露或來源分歧的輸入給區間並標 Assumed／Derived。
# 範本：physical_ai/bizlink/（台股，具名儲存格與跨頁範圍公式已合規）。
import sys, os, re, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_大立光個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
NA = "未取得"

# ---------------- 出處 ----------------
SAI = "stockanalysis.com 大立光損益表（年度與季度；資料商，源自 S&P Global；讀取 2026-11-30）https://stockanalysis.com/quote/tpe/3008/financials/income-statement/"
SAB = "stockanalysis.com 大立光資產負債表（季；資料截至 2026-09-30）https://stockanalysis.com/quote/tpe/3008/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com 大立光現金流量表（年度；近四季截至 2026-06-30）https://stockanalysis.com/quote/tpe/3008/financials/cash-flow-statement/"
SA3008 = "stockanalysis.com 大立光統計頁（頁面 2026-11-24，價 3,980；5 年 β 1.16、前瞻 P/E 19.90；引自 physical_ai/sunny 模型 In 頁，本模型未另讀取原頁）https://stockanalysis.com/quote/tpe/3008/statistics/"
SA3406 = "stockanalysis.com 玉晶光統計頁（頁面 2026-11-24，價 734；5 年 β 1.04、前瞻 P/E 16.80；引自 physical_ai/sunny 模型 In 頁）https://stockanalysis.com/quote/tpe/3406/statistics/"
SDG = "財報狗 2026-10-12「大立光 Q3 毛利率創 13 年新低」（第 3 季法說整理）https://statementdog.com/news/17860"
OCT = "科技新報 2026-11-05 大立光 10 月營收（公開資訊觀測站月營收申報；公司稱 11 月出貨動能較 10 月下滑）https://finance.technews.tw/2026/11/05/largan-fr-2610/"
NOV = "中央社 2026-12-05「大立光 11 月營收 49.79 億元年月雙減 估 12 月動能下滑」https://www.cna.com.tw/news/afe/202612050040.aspx；科技新報 https://finance.technews.tw/2026/12/05/largan-3008-202611-financial-report/"
GM25 = "科技新報 2025-10-09（2025 年第 3 季毛利率 47.2%）https://finance.technews.tw/2025/10/09/largan-fr-25q3/"
SEP = "科技新報 2026-10-05 大立光 9 月營收 https://finance.technews.tw/2026/10/05/largan-3008-202609-financial-report/"
UDQ1 = "聯合新聞網 2026-04-16 第 1 季法說（CPO 與 FAU 研發優先於機器人與車用專案）https://udn.com/news/story/7240/9446188"
UAD = "優分析 2026-07-27「大立光上半年 EPS 82.35 元將配息 41.5 元」（含合併大陽科技發行新股）https://uanalyze.com.tw/articles/8227752269"
CNA = "中央社 2026-10-08 大立光衝刺 CPO（光纖陣列 FA 通過客戶認證）https://cna.com.tw/news/afe/202610080326.aspx"
FS7 = "鉅亨網 2026-07-14 FactSet 調查（19 位分析師；第 3 季財報前）https://news.cnyes.com/news/id/6534591"
GS10 = "經濟日報 2026-10-11 高盛報告摘要（EPS 預估、FAU 占營收預估）https://money.udn.com/money/amp/story/5607/9808162"
CT19 = "工商時報 2026-11-19 盤中焦點股（11 月出貨動能放緩、外資轉賣）https://www.ctee.com.tw/news/20261119700921-430201"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
RFT = "Trading Economics 台灣 10 年期公債殖利率 2026-11-04 1.98%（與 physical_ai/hiwin、bizlink 同一取值，跨模型一致；逾期）https://tradingeconomics.com/taiwan/government-bond-yield"
DAM = "Damodaran 國家風險溢酬 2026-01-05 版：台灣 0.78%（與 physical_ai/hiwin、bizlink 同值）https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html"
SUNR = "physical_ai/sunny/README.md（舜宇光學個股模型 v0.2：情境 B FY2027 EPS 4.06 人民幣；1 人民幣＝1.1764 港元）"
LGIR = "physical_ai/lg_innotek/README.md（LG Innotek 個股模型：情境 B FY2027 EPS 26,666 韓元）"
SUNB = "physical_ai/sunny/build_sunny.py（舜宇、玉晶光、LG Innotek 5 年 β：1.22、1.04、2.63，資料商統計頁）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
SELL = "賣方研究（有承銷與交易利益），經媒體轉述"
L6 = "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"


def line_cam():
    """讀線 6「計算」頁 CAM 列（機器人與 Robotaxi 相機模組市場，百萬美元）；三個需求情境區塊依序為低、基準、高。回傳 {年: (低, 基準, 高)} 與列號。"""
    ws = openpyxl.load_workbook(os.path.join(ROOT, L6), data_only=True)["計算"]
    sec_ = {}; cur = None
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and a.startswith(("5.1 市場規模", "5.2 市場規模", "5.3 市場規模")): cur = a[:3]
        elif isinstance(a, str) and a[:1].isdigit(): cur = None
        if a == "CAM" and cur: sec_[cur] = r
    rows = [sec_["5.1"], sec_["5.2"], sec_["5.3"]]   # 市場規模：低、基準、高情境
    yrs = {ws.cell(4, c).value: c for c in range(3, 10)}
    out = {y: tuple(float(ws.cell(r, yrs[y]).value) for r in rows) for y in range(2026, 2033)}
    return out, rows


CAM, CAMR = line_cam()
CAMC = {y: "CDEFGHI"[y - 2026] for y in range(2026, 2033)}

ROWS = []
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""):
    assert not re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", k) and not re.match(r"[RrCc][0-9]", k), k
    ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc if (inc or tag != "Interested-party") else CO), __file__))

sec("A. 市場資料與日期")
inp("px", "股價（2026-11-20 收盤）", "元", None, 3670.0, None, "Verified", YCL + "：3008.TW 2026-11-20 收盤 3,670.0", "同檔 11-11 5,325（期間高點）、11-17 4,515、11-19 3,980；兩週跌 31%（只作背景）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx", "美元兌新台幣（實體 AI 子列換算）", "元／美元", 31.0, 33.026299, 34.5, "Verified", YCL + "：TWD=X 2026-11-20 33.0263", "預測期固定；低／高為 Assumed 區間；手機鏡頭以新台幣申報值外推，未逐年建匯率")

sec("B. FY2026 錨點（前三季實績＋第 4 季模型）")
inp("oct_rev", "2026 年 10 月合併營收", "NT$M", None, 5846.0, None, "Verified", OCT + "：58.46 億元（月增 1%、年減 7%）；前 10 月 507.05 億元（年增 1.0%）", "9 月 57.79 億元（" + SEP + "）")
inp("nov_rev", "2026 年 11 月合併營收", "NT$M", None, 4979.0, None, "Verified", NOV + "：49.79 億元（月減 14.8%、年減 6.3%）；前 11 月 557.07 億元（年增 0.3%）", "10、11 月合計年減約 6.7%（Derived）")
inp("dec_adj", "2026 年 12 月營收相對 11 月的變動", "%", -0.15, -0.08, 0.0, "Assumed", "公司估 12 月出貨動能較 11 月下滑（" + NOV + "）", "未給數字；區間下緣取 11 月的月減幅 −15%、上緣持平，基準取中間值")
inp("gm_q4", "第 4 季毛利率", "%", 0.40, 0.42, 0.45, "Assumed", "第 3 季 42.21%（13 年低點；" + SDG + "）；第 1 季 49.4%、上半年 49.41%（" + UAD + "）", "公司稱第 4 季良率逐步改善、綠電成本難避免（" + CNA + "；Interested-party）")
inp("opx_q4", "第 4 季營業費用率", "%", 0.11, 0.12, 0.13, "Derived", "第 3 季營業費用 1,872 ÷ 營收 15,651＝12.0%（毛利 6,607 − 營業利益 4,735；" + SAI + "）", "")
inp("nonop_q4", "第 4 季業外收支淨額（利息為主，含匯兌）", "NT$M", 300.0, 1000.0, 1700.0, "Assumed", "第 1–3 季 1,476／951／1,357（稅前 − 營業利益；Derived，" + SAI + "）", "匯兌損益不可預測；基準只計利息與投資收益約一季 1,000")
inp("da_est", "FY2026 折舊與攤銷", "NT$M", 8000.0, 8400.0, 8800.0, "Assumed", "FY2025 7,511、截至 2026-06 近四季 8,205（" + SAC + "）", "第 3 季現金流量表未取得")
inp("cx_est", "FY2026 資本支出", "NT$M", 9500.0, 11000.0, 13000.0, "Assumed", "FY2025 12,340、截至 2026-06 近四季 10,840（" + SAC + "）；公司稱南屯、西屯購地與廠房已超過 80 億元（" + SDG + "）", "公司未給資本支出金額指引（未找到）")
inp("div_26", "FY2026 發放現金股利（下半年 2025 每股 52 元＋上半年 2026 每股 41.5 元）", "NT$M", None, "=52*sh_old+41.5*sh_base", None, "Derived", "FY2025 每股 80 元（" + SAI + "）− 上半年 2025 每股 28 元（" + UAD + "）＝52 元；上半年 2026 每股 41.5 元、除息 2026-08-13（" + UAD + "）",
    "股數：前者用註銷前 133.47 百萬股、後者用 130.80 百萬股（" + SAB + "）")

sec("C. 命題模組一：手機與既有光學鏡頭（大立光主業；FY2026 起依情境成長）")
FAM = {
    "core_fy27": ("手機與既有光學鏡頭營收年增 FY2027", "%/年", (-0.10, 0.06),
                  {"A": (0.06, "樂觀：高階潛望與可變光圈鏡頭滲透、像素規格升級（FY2021–FY2025 營收年複合成長 6.8%，" + SAI + "）"),
                   "B": (-0.02, "基準：客戶 9 月起下修新機出貨、11 月動能轉弱（" + SDG + "；" + OCT + "）；前 10 月營收年增 1.0%；明年價格已談定、成本轉嫁最快 2028 年（Interested-party）"),
                   "C": (-0.10, "保守：美系客戶份額下降或手機出貨衰退（FY2023 營收 48,842，較 FY2021 年增 4%，期間曾連兩年下滑）")}),
    "core_fy28": ("手機與既有光學鏡頭營收年增 FY2028", "%/年", (-0.05, 0.05), {"A": (0.05, ""), "B": (0.02, "基準：成本轉嫁最快 2028 年"), "C": (-0.05, "")}),
    "core_mid": ("手機與既有光學鏡頭營收年增 FY2029–FY2030", "%/年", (-0.03, 0.04), {"A": (0.04, ""), "B": (0.01, ""), "C": (-0.03, "")}),
    "core_lt": ("手機與既有光學鏡頭營收年增 FY2031–FY2032", "%/年", (-0.03, 0.03), {"A": (0.03, ""), "B": (0.0, ""), "C": (-0.03, "")}),
}
for f, (lab, u, rng, d) in FAM.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")
inp("core_adj", "手機與既有光學鏡頭 FY2027 年增加減（全部情境；Sens 與反解用，基準 0）", "pt", -0.10, 0.0, 0.10, "Assumed", "Sens：±10pt（三情境同向移動，之後年度在此基礎上成長）", "反解用：求現價隱含的手機鏡頭成長")
inp("cust_loss", "主要美系客戶轉單：手機鏡頭 FY2027 起營收減少比例（尾端 Sens，基準 0）", "%", None, 0.0, 0.20, "Assumed", "客戶集中度未找到（年報主要銷貨客戶未取得）；媒體稱美系客戶新機訂單下修（" + SDG + "）", "原則第 10 節第 19 條：單一客戶占營收一成以上的事件風險進 Sens、不進基準")

sec("D. 命題模組二：CPO 光纖陣列（FA／FAU；命題子列，FY2027 起）")
FAM2 = {
    "fau_fy27": ("CPO 光纖陣列營收 FY2027", "NT$M", (0.0, 2500.0),
                 {"A": (2500.0, "樂觀：接近賣方說法（高盛稱 FAU 占 2027 年營收 3%，" + GS10 + "；Interested-party）"),
                  "B": (800.0, "基準：FA 2026-09 通過客戶認證（" + CNA + "）；FAU 送樣認證中，產能最快 2027 年中建置（" + SDG + "），下半年小量"),
                  "C": (0.0, "保守：FAU 認證或量產延後，2027 年無營收")}),
    "fau_fy30": ("CPO 光纖陣列營收 FY2030（FY2028–FY2029 線性內插）", "NT$M", (0.0, 40000.0),
                 {"A": (40000.0, "樂觀：賣方稱 2030 年 FAU 占營收逾五成（" + GS10 + "；Interested-party，未附市場規模與份額）"),
                  "B": (8000.0, "基準：成為主要供應商之一但份額與單價未揭露；約為 FY2025 營收的 13%。交叉核對：本庫網通模型（markets/network v0.2.3）資料中心 scale-out CPO 光學市場 2029 年基準 59 億美元，8,000 百萬元約 2.4 億美元、占該值約 4%（FAU 價值占比與大立光份額皆未取得，不能由下而上推得，仍是假設）"),
                  "C": (0.0, "保守：競爭者先量產或客戶改用其他方案")}),
    "fau_lt": ("CPO 光纖陣列營收年增 FY2031–FY2032", "%/年", (0.0, 0.20), {"A": (0.20, ""), "B": (0.15, ""), "C": (0.0, "")}),
}
for f, (lab, u, rng, d) in FAM2.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")
inp("fau_k", "CPO 光纖陣列營收倍數（全部情境；Sens 與反解用，基準 1）", "x", 0.0, 1.0, 3.0, "Assumed", "Sens：0 倍（CPO 歸零）與 3 倍", "反解用：求現價隱含的 CPO 規模")
inp("fau_gm", "CPO 光纖陣列毛利率", "%", 0.30, 0.45, 0.55, "Assumed", "未揭露；賣方稱 2026–2028 年公司毛利率約 50%（" + GS10 + "；Interested-party）", "量產初期良率與擴產折舊壓低毛利；與手機鏡頭毛利率分開計")

sec("E. 命題模組三（實體 AI）：機器人與 Robotaxi 相機鏡頭＝線 6 相機模組市場 × 鏡頭占模組價值 × 大立光份額 × 匯率")
for y in range(2027, 2033):
    lo_, b_, hi_ = CAM[y]
    for s, v, r_ in (("A", hi_, CAMR[2]), ("B", b_, CAMR[1]), ("C", lo_, CAMR[0])):
        inp(f"cam_fy{y % 100}_{s}", f"情境 {s}：機器人與 Robotaxi 相機模組市場 {y}（線 6；{'高' if s == 'A' else '基準' if s == 'B' else '低'}需求）", "US$M", None, v, None, "Derived",
            f"{L6} 計算!{CAMC[y]}{r_}（CAM 列）", "「下游取數」頁未列相機模組，故讀「計算」頁；線模型情境：A＝高、B＝基準、C＝低，照取")
inp("lens_k", "鏡頭占相機模組價值", "%", 0.10, 0.20, 0.30, "Analogy", "線 6 未拆鏡頭價值（相機模組 25 美元／顆，" + L6 + " 輸入!E150，Assumed）；以手機相機模組中鏡頭約占一至三成類比", "類比未逐一查證；子列極小，結論不靠它")
FAM3 = {"pshr": ("大立光在機器人與 Robotaxi 相機鏡頭的份額", "%", (0.0, 0.10),
                 {"A": (0.10, "樂觀：以手機鏡頭技術切入（無公開訂單，純假設）"), "B": (0.02, "基準：公司稱 CPO 與 FAU 研發優先於機器人與車用專案（" + UDQ1 + "）；無車用或機器人出貨揭露"), "C": (0.0, "保守：不切入")})}
for f, (lab, u, rng, d) in FAM3.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note, "區間見情境 A／B／C 三列" if s == "B" else "")

sec("F. 損益結構")
for f, lab, rng, d in (("gm_fy27", "FY2027 手機與既有光學鏡頭毛利率", (0.40, 0.47), {"A": (0.47, "樂觀：良率改善、規格升級，回到 2026 上半年 49.4% 附近"), "B": (0.43, "基準：第 3 季 42.21% ＋約 1 個百分點。前一輪新機週期的毛利率由 2025 年第 3 季 47.2% 回到 2026 上半年 49.4%（+2.2 個百分點；" + GM25 + "），照搬約 44%；公司稱明年價格已談定、綠電成本轉嫁最快 2028 年（" + SDG + "；Interested-party），故取略低"), "C": (0.40, "保守：新機良率與價格壓力延續")}),
                       ("gm_lt", "FY2032 手機與既有光學鏡頭毛利率（FY2027 起線性過渡）", (0.40, 0.50), {"A": (0.50, "樂觀：回到 FY2025 50.4%"), "B": (0.46, "基準：FY2023 48.7%、FY2024 52.5%、FY2025 50.4%、2026 前三季 46.9%（Derived，" + SAI + "）的下緣"), "C": (0.40, "保守：維持在第 3 季低點附近")})):
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", "%", rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note, "區間見情境 A／B／C 三列" if s == "B" else "")
inp("gm_adj", "毛利率加減（手機鏡頭、全部情境、FY2027 起；Sens 與反解用，基準 0）", "pt", -0.03, 0.0, 0.03, "Assumed", "Sens：±3pt", "")
inp("opx_r", "營業費用率（FY2027 起）", "%", 0.11, 0.12, 0.135, "Derived", "FY2025 11.9%、2026 前三季 11.9%（Derived，" + SAI + "）；研發占營收 FY2025 8.7%", "高值＝CPO 研發與新廠費用增加")
inp("nonop_x", "業外收支淨額（FY2027 起，每年；利息與投資收益）", "NT$M", 2500.0, 4000.0, 5000.0, "Derived", "利息與投資收益 FY2023 4,018、FY2024 4,507、FY2025 4,382（" + SAI + "）", "匯兌損益（FY2024 +3,430、FY2025 −2,314）不預測；DCF 不含業外（淨現金另計）")
inp("tax_w", "有效稅率（FY2026 第 4 季起）", "%", 0.15, 0.17, 0.19, "Derived", "FY2025 16.8%、2026 前三季 17.0%（Derived，" + SAI + "）", "FY2024 18.5%、FY2023 19.0%")
inp("mi_r", "少數股東損益占稅後淨利", "%", 0.005, 0.012, 0.02, "Derived", "FY2025 1.3%、2026 前三季 1.2%（稅前 − 所得稅 − 歸屬母公司淨利；Derived，" + SAI + "）", "主要為持股 49.37% 的大陽科技；合併案（換股基準日暫定 2026-12-04，" + UAD + "）完成後轉為發行新股，見估值說明")
inp("payout", "現金股利發放率", "%", None, "=h_dps_25/h_eps_25", None, "Derived", "FY2025 每股 80 元 ÷ EPS 159.41 元（" + SAI + "）；上半年 2026 發放率 50.39%（" + UAD + "）", "半年配息；模型以「前一年淨利 × 發放率」近似當年發放")

sec("G. 現金流")
inp("fc_da", "折舊與攤銷 ÷ 營收（FY2027 起）", "%", 0.11, 0.13, 0.15, "Derived", "FY2025 7,511 ÷ 61,148＝12.3%；近四季 12.8%；FY2024 10.2%（" + SAC + "）", "")
inp("fc_cx", "資本支出 ÷ 營收（FY2027–FY2029）", "%", 0.14, 0.18, 0.22, "Derived", "FY2025 20.2%、FY2024 18.7%、FY2023 16.9%（" + SAC + "）", "CPO 新廠與無塵室仍需投資（" + SDG + "）")
inp("fc_cx_lt", "資本支出 ÷ 營收（FY2030–FY2032）", "%", 0.10, 0.13, 0.16, "Assumed", "約為折舊率", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.20, 0.26, 0.30, "Derived", "（應收＋存貨 − 應付）÷ 營收：2025 年底 26.9%、2024 年底 25.5%（" + SAB + "）", "")

sec("H. 估值輸入（評價日 2026-12-31；資產負債表為 2026-09-30）")
inp("cash_base", "現金與短期投資（2026-09-30）", "NT$M", None, 125308.0, None, "Verified", SAB + "：現金與約當現金 106,332、短期投資 14,384；資料商合計 125,308", "合計與兩項相加的差額 4,592 為資料商歸入的其他短期金融資產（未逐項核對）")
inp("debt_base", "有息負債含租賃（2026-09-30）", "NT$M", None, 168.91, None, "Verified", SAB + "：租賃負債 168.91；無銀行借款", "")
inp("lti", "長期投資（2026-09-30）", "NT$M", None, 12670.0, None, "Verified", SAB, "內容（債券、權益工具或關聯企業）未逐項核對")
inp("lti_k", "長期投資計入股權價值的比例", "x", 0.0, 1.0, None, "Assumed", "基準全額計入（非營業資產）", "低＝0（若為營運所需或流動性差）")
inp("mi_bv", "少數股東權益帳面值（2026-09-30）", "NT$M", None, 2027.0, None, "Verified", SAB, "本專案統一口徑：少數股東權益以帳面值扣除")
inp("sh_old", "流通股數（2026-03-31，註銷庫藏股前）", "百萬股", None, 133.47, None, "Verified", SAB, "只用於 FY2026 股利")
inp("sh_base", "流通股數（2026-09-30）", "百萬股", None, 130.80, None, "Verified", SAB, "2026 年第 2 季註銷 2.67 百萬股（買回庫藏股）")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_base", None, "Derived", "＝2026-09-30 流通股數",
    "合併大陽科技將發行 0.82 百萬股（" + UAD + "），本模型改以扣除少數股東權益帳面值處理，不另加股數（避免重複）；員工酬勞稀釋（稀釋股數約多 2 百萬股，" + SAI + "）以 0 計")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）占 FY2026 比例", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × 本值")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", RFT, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "國家風險溢酬（台灣）", "%", None, 0.0078, None, "Verified", DAM, "")
PBETA = [1.22, 1.04, 2.63]
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*1.16+0.33,0.67*MEDIAN(1.22,1.04,2.63)+0.33)", "=E{r}+0.3", "Derived",
    SA3008 + "：大立光 5 年 β 1.16；" + SUNB + "：同業中位數 1.22", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本（只有租賃負債，權重極小）", "%", 0.015, 0.025, 0.04, "Assumed", "無銀行借款；租賃負債 169 百萬元", "")
inp("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過無風險利率 → g＝MIN(g_cap, rf)＋g_adj", "")
inp("g_adj", "永續成長率加減（只用於 Sens）", "pt", -0.01, 0.0, None, "Assumed", "Sens 低：−1pt；高＝上限（與基準同，不另列）", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("cash_wacc", "折現率把現金移出權重（0＝DCF 標準規格；1＝移出權重；2＝現金修正 β）", "x", None, 0.0, 1.0, "Assumed", "基準依 DCF 標準規格第 2 節（股權市值與負債加權，現金不進權重）。1＝把現金移出權重：WACC＝（E×ke＋D×稅後 kd − 現金×rf）÷（E＋D − 現金）", "只作敏感度：1＝現金移出權重；2＝改用現金修正 β（見 beta_op）。是否全庫改用現金修正，應以修訂規格處理，並同時套用舜宇、玉晶光等現金占比高的公司")
inp("dps_tgt", "評價日到目標時點之每股股利（FY2026 盈餘，2027 年發放）", "元", None, "=payout*PL!F§EPSB§", None, "Derived", "發放率 × 情境 B FY2026 EPS", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業 EV／NOPAT × FY2028 NOPAT ＋ 淨現金）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺大立光與同業同期的歷史前瞻 P/E）", "本專案統一口徑；第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("I. 同業前瞻 P/E（有本專案個股模型者用該模型 README 的同口徑 FY2027 EPS；其餘為資料商未來 12 個月共識換算到 2026-11-20）")
PEERS = [("pe_sunny", "舜宇光學 2382.HK（手機與車載鏡頭、模組）", "58.5/(4.0631*7.8426/6.6665)", "Derived", SUNR + "；現價 58.50 港元取自 " + YCL, "分母＝舜宇模型情境 B FY2027 EPS（本專案模型，非市場共識）", ""),
         ("pe_lgit", "LG Innotek 011070.KS（相機模組）", "267500/26666", "Derived", LGIR + "；現價 267,500 韓元取自 " + YCL, "分母＝LG Innotek 模型情境 B FY2027 EPS（本專案模型，非市場共識）", ""),
         ("pe_gseo", "玉晶光 3406.TW（手機鏡頭；換算至 2026-11-20）", "16.8*648/734", "Interested-party", SA3406 + "：前瞻 16.80 × 收盤檔 11-20 收盤 648 ÷ 頁面價 734", "資料商未來 12 個月共識；本專案玉晶光模型建置中，未取用", DV)]
PEV = dict(pe_sunny=58.5 / (4.0631 * 7.8426 / 6.6665), pe_lgit=267500 / 26666, pe_gseo=16.8 * 648 / 734)
for k, lab, f, tag, src, note, inc in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, "=" + f, None, tag, src, note + "；股權口徑 P/E，IFRS（香港、韓國、台灣準則）", inc)
inp("pe_med", "同業前瞻 P/E 中位數（3 家；對照，cmp_ev＝0 時才進 Comparable）", "x", None, "=MEDIAN(pe_sunny,pe_lgit,pe_gseo)", None, "Derived",
    "3 家中位數；少於約 8 家不做迴歸", "股權口徑：大立光淨現金約占市值兩成七，利息只占盈餘一成多，P/E 會把現金壓低計價")
EVS = "本專案該公司個股模型成品（情境 B FY2027 營業利益、稅率、淨現金、股數；非市場共識）"
EVP = [("ev_sunny", "舜宇光學 2382.HK", "(58.5/(7.8426/6.6665)*1073.4648-(6886.444+13326.538-5887.87-163.672)+697.015)/((5572.923-560)*(1-0.115))", "百萬人民幣；港元兌人民幣＝HKD=X ÷ CNY=X（隨每週換價更新）；營業利益扣除利息與理財收益 560；淨現金含理財資產"),
       ("ev_lgit", "LG Innotek 011070.KS", "(267500*23.6645/1000+942.544)/(908.775*(1-0.21))", "十億韓元；淨負債 942.5"),
       ("ev_gseo", "玉晶光 3406.TW", "(648*118.27-14535-22.7)/(5533.7*(1-0.255))", "百萬新台幣；淨現金 14,535 為該模型推算")]
EVV = dict(ev_sunny=(58.5 / (7.8426 / 6.6665) * 1073.4648 - (6886.444 + 13326.538 - 5887.87 - 163.672) + 697.015) / ((5572.923 - 560) * (1 - 0.115)),
           ev_lgit=(267500 * 23.6645 / 1000 + 942.544) / (908.775 * (1 - 0.21)), ev_gseo=(648 * 118.27 - 14535 - 22.7) / (5533.7 * (1 - 0.255)))
for k, lab, f, note in EVP:
    inp(k, f"前瞻 EV／NOPAT：{lab}（換算至 2026-11-20）", "x", None, "=" + f, None, "Derived", EVS + "；股價取自 " + YCL, note + "；分子＝市值 − 淨現金（＋少數股東權益），分母＝FY2027 營業利益 ×(1 − 稅率)")
inp("ev_med", "同業前瞻 EV／NOPAT 中位數（3 家；進 Comparable）", "x", "=ev_sunny", "=MEDIAN(ev_sunny,ev_lgit,ev_gseo)", "=ev_gseo", "Derived",
    "3 家中位數，由 LG Innotek 決定", "低＝舜宇、高＝玉晶光（純鏡頭廠，業務最接近）；舜宇與 LG Innotek 以模組為主，毛利率遠低於大立光")
inp("cmp_ev", "同業法倍數口徑（1＝EV／NOPAT 加回淨現金；0＝P/E × FY2028 EPS）", "x", 0.0, 1.0, None, "Derived", "大立光淨現金與長期投資約 1,378 億元；P/E 只把每年約 40 億元利息乘以同業倍數，等於把現金打三折計價", "低＝0：回到 P/E 口徑（Sens）")
inp("pe_self", "大立光現行前瞻 P/E（換算至 2026-11-20）", "x", None, "=19.9*px/3980", None, "Derived", SA3008 + "：前瞻 19.90 × 收盤 3,670 ÷ 頁面價 3,980（分母 EPS 不變）", "只作對照，不進模型", DV)
inp("cons_e26", "賣方 FY2026 EPS 預估（高盛，第 3 季法說前後）", "元", None, 162.6, None, "Interested-party", GS10 + "：2026 年 162.6 元", "只作對照，不進模型；FactSet 2026-07-14 中位數 187.55 元（19 位，" + FS7 + "）已過時", SELL)
inp("cons_e27", "賣方 FY2027 EPS 預估（高盛）", "元", None, 207.41, None, "Interested-party", GS10 + "：2027 年 207.41 元、2028 年 278.57 元", "只作對照，不進模型；FactSet 2026-07-14 中位數 208.75 元（" + FS7 + "）", SELL)

inp("beta_op", "現金修正後的營運 β（只在折現率選項 2 使用）", "x", None, "=MEDIAN(0.67*1.16*px*sh_v/(px*sh_v+debt_base-cash_base-lti*lti_k)+0.33,0.67*MEDIAN(1.22*58.5/(7.8426/6.6665)*1073.4648/(58.5/(7.8426/6.6665)*1073.4648-14161.44+697.015),1.04*648*118.27/(648*118.27-14535-22.7),2.63*267500*23.6645/1000/(267500*23.6645/1000+942.544))+0.33)", None, "Derived", "原始 β × 股權市值 ÷ 企業價值（扣現金），取同業中位數，再做 Blume 調整；順序依 docs/plan/自算產業β_20261105.md。原始 β、淨現金同上列 β 與 EV／NOPAT 各列", "折現率＝無風險利率＋本值 ×（ERP＋CRP）；不進基準，只作敏感度")

FAMS = list(FAM.items()) + list(FAM2.items()) + list(FAM3.items())
FAM_LIST = [(f, v[0]) for f, v in FAMS] + [(f"cam_fy{y % 100}", f"機器人與 Robotaxi 相機模組市場 {y}（線 6）") for y in range(2027, 2033)] + [("gm_fy27", "FY2027 手機鏡頭毛利率"), ("gm_lt", "FY2032 手機鏡頭毛利率")]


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
            c.number_format = "#,##0.0" if f.startswith(("cam_", "fau_fy")) else "0.0%"
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); KR[f + "_scn"] = r; r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}").number_format = "0%"
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（新台幣百萬元，IFRS；EPS 與每股股利為元）。數字取自資料商轉錄的公司財報（源自 S&P Global），2026 前三季為三季相加；營收、毛利率、淨利、EPS 與媒體轉述的公司財報核對一致；公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "2026 前三季", "標記", "來源"])
    HR = [("h_rev", "營收", 48842, 59458, 61148, "=15544+13665+15651", "Verified", SAI + "；前三季 448.6 億元（" + SDG + "）"),
          ("h_gp", "毛利", 23806, 31209, 30837, "=7680+6753+6607", "Verified", SAI + "（季度相加）"),
          ("h_opex", "營業費用", 5998, 7177, 7279, "=E4-E6", "Verified", SAI + "；前三季＝毛利 − 營業利益（Derived）"),
          ("h_op", "營業利益", 17807, 24033, 23558, "=5812+5148+4735", "Verified", SAI + "（季度相加）"),
          ("h_pbt", "稅前利益", 22102, 32174, 25900, "=7288+6099+6092", "Verified", SAI + "（季度相加）"),
          ("h_tax", "所得稅", 4200, 5963, 4340, "=1112+1373+828.43", "Verified", SAI + "（季度相加）"),
          ("h_ni", "稅後淨利（歸屬母公司）", 17902, 25915, 21275, "=6123+4670+5182", "Verified", SAI + "；前三季 159.76 億元（" + SDG + "）"),
          ("h_eps", "基本 EPS（元）", 134.13, 194.17, 159.41, 121.98, "Verified", SAI + "；前三季 121.98 元（" + SDG + "；季度相加為 121.95）"),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ 基本 EPS）", "=B9/B10", "=C9/C10", "=D9/D10", "=E9/E10", "Derived", "淨利 ÷ 基本 EPS"),
          ("h_da", "折舊與攤銷（現金流量表）", 5299, 6038, 7511, NA, "Verified", SAC),
          ("h_cx", "資本支出", 8237, 11133, 12340, NA, "Verified", SAC),
          ("h_divp", "發放現金股利", 9676, 10811, 11412, NA, "Verified", SAC),
          ("h_dps", "每股現金股利（元；所屬年度）", 67.5, 97.5, 80, NA, "Verified", SAI),
          ("h_ar", "應收帳款（年底）", NA, 11307, 11455, NA, "Verified", SAB),
          ("h_inv", "存貨（年底）", NA, 5733, 6713, NA, "Verified", SAB),
          ("h_ap", "應付帳款（年底）", NA, 1857, 1729, NA, "Verified", SAB),
          ("h_rpo", "買回庫藏股（現金流量表）", 0, 0, 1623, NA, "Verified", SAC + "；截至 2026-06 近四季 6,474")]
    for i, (k, lab, a, b, c, d, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 6, tag); H.cell(i, 7, src)
        for j, sfx in enumerate(("23", "24", "25", "9m")): dn(f"{k}_{sfx}", f"Hist!${'BCDE'[j]}${i}")
    i = 3 + len(HR)
    H.cell(i, 1, "營運資金 ÷ 營收（應收＋存貨 − 應付；Derived）"); H.cell(i, 3, "=(h_ar_24+h_inv_24-h_ap_24)/h_rev_24"); H.cell(i, 4, "=(h_ar_25+h_inv_25-h_ap_25)/h_rev_25")
    H.cell(i + 1, 1, "檢查：毛利 − 營業費用 − 營業利益（年度；資料商百萬元四捨五入，差 ≤ 1.5）")
    for j in range(3): H.cell(i + 1, 2 + j, f"={'BCD'[j]}4-{'BCD'[j]}5-{'BCD'[j]}6")
    H.cell(i + 2, 1, "註：少數股東損益＝稅前 − 所得稅 − 歸屬母公司淨利（FY2024 296、FY2025 285、2026 前三季 191；Derived）。業外以利息與投資收益（每年約 40–45 億元）及匯兌損益為主")
    H.column_dimensions["A"].width = 46

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益與鏡頭像素別出貨占比（新台幣百萬元，IFRS）。公司法說固定揭露像素別出貨占比（區間），不揭露產品或應用別營收"
    hdr(Q, 2, ["項目", "Q4'25", "Q1'26", "Q2'26", "Q3'26", "標記", "來源", "來源誘因"])
    qrows = [("合併營收", 17219, 15544, 13665, 15651, "Verified", SAI),
             ("毛利率", "=8260/17219", "=7680/15544", "=6753/13665", "=6607/15651", "Derived", SAI + "（毛利 ÷ 營收）；第 3 季 42.21%、第 1 季 49.4%（" + SDG + "；" + UDQ1 + "）"),
             ("營業利益", 6329, 5812, 5148, 4735, "Verified", SAI),
             ("營業利益率", "=B5/B3", "=C5/C3", "=D5/D3", "=E5/E3", "Derived", "營業利益 ÷ 營收"),
             ("稅後淨利（歸屬母公司）", 6720, 6123, 4670, 5182, "Verified", SAI),
             ("基本 EPS（元）", 50.35, 46.63, 35.70, 39.62, "Verified", SAI + "；" + SDG),
             ("鏡頭出貨占比：1,000 萬畫素級（區間中點）", NA, 0.65, NA, 0.65, "Interested-party", UDQ1 + "（第 1 季 60–70%）；" + SDG + "（第 3 季 60–70%）"),
             ("鏡頭出貨占比：2,000 萬畫素以上（區間中點）", NA, 0.15, NA, 0.15, "Interested-party", "同上（10–20%）"),
             ("鏡頭出貨占比：800 萬畫素以下（上限）", NA, 0.10, NA, 0.10, "Interested-party", "同上（低於 10%）"),
             ("鏡頭出貨占比：其他（區間中點）", NA, 0.15, NA, 0.25, "Interested-party", "同上（第 1 季 10–20%、第 3 季 20–30%）")]
    for i, (lab, a, b, c, d, tag, src) in enumerate(qrows, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            if lab.startswith(("合併營收", "營業利益", "稅後淨利")) and "率" not in lab: cc.number_format = "#,##0"
            elif lab.startswith("基本 EPS"): cc.number_format = "0.00"
            else: cc.number_format = "0.0%"
        Q.cell(i, 6, tag); Q.cell(i, 7, src); Q.cell(i, 8, CO if tag == "Interested-party" else "")
    g0 = 3 + len(qrows) + 1
    Q.cell(g0, 1, "第 3 季法說（" + SDG + "）：客戶 9 月起下修出貨、需求低於預期；明年價格已談定，成本轉嫁最快 2028 年；可變光圈良率「還 OK」；FA 9 月通過客戶認證，FAU 送樣認證中，產能最快 2027 年中；南屯、西屯購地與廠房逾 80 億元")
    Q.cell(g0 + 1, 1, "大陽科技合併：大立光直接持股 49.37%，發行 819,645 股（每股大陽換 0.03 股），換股基準日暫定 2026-12-04（" + UAD + "）")
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：單一應報導部門「光學產品」（手機與既有鏡頭、CPO 光纖陣列、機器人與 Robotaxi 相機鏡頭三條子列）→ 標準損益表（IFRS）→ 現金流（新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績加第 4 季模型、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["core", "fau", "cam", "seg", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "nip", "mi", "ni", "nim",
            "sh", "eps", "nig", "pai", "pfau", "da", "cx", "dwc", "fcff", "div", "fcfad", "camm"]
    LAB = ["光學產品：手機與既有光學鏡頭（子列）", "光學產品：CPO 光纖陣列 FA／FAU（命題子列）", "光學產品：機器人與 Robotaxi 相機鏡頭（實體 AI 命題子列）", "營收：光學產品（單一應報導部門）",
           "營收（合併）", "檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 光學產品分部（應為 0）",
           "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業費用率", "營業利益", "營業利益率", "業外收支淨額", "稅前利益", "所得稅", "本期稅後淨利（合併，含少數股東）", "少數股東損益",
           "稅後淨利（歸屬母公司）", "淨利率", "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率", "實體 AI 子列（機器人與 Robotaxi 相機鏡頭）占合併營收", "CPO 光纖陣列子列占合併營收",
           "折舊與攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "發放現金股利", "自由現金流扣稅後業外與股利（收支關卡用）",
           "參考：機器人與 Robotaxi 相機模組市場（百萬美元；線 6）"]
    assert len(KEYS) == len(LAB)
    PCTK = ("gr", "gm", "opr", "opm", "nim", "nig", "pai", "pfau")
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
                for k in ("core", "fau", "cam", "chk2", "pai", "pfau", "dwc", "fcff", "fcfad", "camm"): w(k, NA)
                w("rev", f"=h_rev_{yy}"); w("seg", f"={cell('rev')}"); w("chk1", f"=ROUND({cell('seg')}-{cell('rev')},6)")
                w("gp", f"=h_gp_{yy}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
                w("opex", f"=h_opex_{yy}"); w("opr", f"={cell('opex')}/{cell('rev')}"); w("op", f"=h_op_{yy}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("pbt", f"=h_pbt_{yy}"); w("fin", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{yy}"); w("nip", f"={cell('pbt')}-{cell('tax')}")
                w("ni", f"=h_ni_{yy}"); w("mi", f"={cell('nip')}-{cell('ni')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
                w("sh", f"=h_sh_{yy}"); w("eps", f"=h_eps_{yy}"); w("da", f"=h_da_{yy}"); w("cx", f"=h_cx_{yy}"); w("div", f"=h_divp_{yy}")
                w("gr", NA if y == 2023 else f"={cell('rev')}/{prev('rev')}-1"); w("nig", NA if y == 2023 else f"={cell('ni')}/{prev('ni')}-1")
                continue
            if y == 2026:
                q4 = "(oct_rev+nov_rev*(2+dec_adj))"
                q4op = f"({q4}*(gm_q4-opx_q4))"
                w("rev", f"=h_rev_9m+{q4}")
                w("fau", 0); w("cam", 0); w("core", f"={cell('rev')}-{cell('fau')}-{cell('cam')}")
                w("gp", f"=h_gp_9m+{q4}*gm_q4"); w("op", f"=h_op_9m+{q4op}"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("fin", "=h_pbt_9m-h_op_9m+nonop_q4"); w("pbt", f"={cell('op')}+{cell('fin')}")
                w("tax", f"=h_tax_9m+({q4op}+nonop_q4)*tax_w"); w("nip", f"={cell('pbt')}-{cell('tax')}")
                w("mi", f"=(h_pbt_9m-h_tax_9m-h_ni_9m)+({q4op}+nonop_q4)*(1-tax_w)*mi_r"); w("ni", f"={cell('nip')}-{cell('mi')}")
                w("sh", "=(3*h_sh_9m+sh_v)/4"); w("da", "=da_est"); w("cx", "=cx_est"); w("div", "=div_26")
                w("camm", NA)
            else:
                yy = y % 100
                gi = f"core_fy27_{s}" if y == 2027 else f"core_fy28_{s}" if y == 2028 else f"core_mid_{s}" if y <= 2030 else f"core_lt_{s}"
                if y == 2027:
                    w("core", f"={prev('core')}*(1+{gi}+core_adj)*(1-cust_loss)")
                    w("fau", f"=fau_fy27_{s}*fau_k")
                elif y <= 2030:
                    w("core", f"={prev('core')}*(1+{gi})")
                    w("fau", f"=(fau_fy27_{s}+(fau_fy30_{s}-fau_fy27_{s})*({y}-2027)/3)*fau_k")
                else:
                    w("core", f"={prev('core')}*(1+{gi})")
                    w("fau", f"={prev('fau')}*(1+fau_lt_{s})")
                w("camm", f"=cam_fy{yy}_{s}"); w("cam", f"={cell('camm')}*lens_k*pshr_{s}*fx")
                w("rev", f"={cell('core')}+{cell('fau')}+{cell('cam')}")
                gmc = f"(gm_fy27_{s}+(gm_lt_{s}-gm_fy27_{s})*({y}-2027)/5+gm_adj)"
                w("gp", f"=({cell('core')}+{cell('cam')})*{gmc}+{cell('fau')}*fau_gm"); w("opex", f"=opx_r*{cell('rev')}"); w("op", f"={cell('gp')}-{cell('opex')}")
                w("fin", "=nonop_x"); w("pbt", f"={cell('op')}+{cell('fin')}"); w("tax", f"={cell('pbt')}*tax_w"); w("nip", f"={cell('pbt')}-{cell('tax')}")
                w("mi", f"={cell('nip')}*mi_r"); w("ni", f"={cell('nip')}-{cell('mi')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'fc_cx' if y <= 2029 else 'fc_cx_lt'}*{cell('rev')}"); w("div", f"=payout*{prev('ni')}")
            w("seg", f"={cell('core')}+{cell('fau')}+{cell('cam')}")
            w("chk1", f"=ROUND({cell('seg')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('core')}+{cell('fau')}+{cell('cam')}-{cell('seg')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opr", f"={cell('opex')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("pai", f"={cell('cam')}/{cell('rev')}"); w("pfau", f"={cell('fau')}/{cell('rev')}")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}+{cell('fin')}*(1-tax_w)-{cell('div')}")
        P.cell(R["core"], 2, "FY2026＝合併營收（CPO 與實體 AI 子列為 0）；FY2027 起＝前一年 ×(1＋年增)；FY2027 另乘 (1 − 客戶轉單)")
        P.cell(R["fau"], 2, "FY2027、FY2030 為情境輸入，FY2028–FY2029 線性內插，FY2031 起依年增；× CPO 營收倍數（基準 1）")
        P.cell(R["cam"], 2, "線 6 相機模組市場 × 鏡頭占模組價值 × 份額 × 匯率；公司未揭露車用或機器人鏡頭營收（FY2026 視為 0）")
        P.cell(R["seg"], 2, "公司只揭露合併營收與像素別出貨占比，本模型視為單一應報導部門（年報部門附註未核對）")
        P.cell(R["rev"], 2, "FY2026＝前三季實績＋10、11 月實績＋12 月假設（11 月 ×(1＋變動)）")
        P.cell(R["gp"], 2, "FY2027 起＝（手機鏡頭＋實體 AI 子列）× 毛利率路徑＋CPO × CPO 毛利率")
        P.cell(R["ni"], 2, "FY2026＝前三季實績＋第 4 季（營業利益＋業外）×(1 − 稅率)×(1 − 少數股東比例)")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；不含業外（淨現金另計）")
        P.cell(R["fcfad"], 2, "＝FCFF ＋ 業外 ×(1 − 稅率) − 股利（不含買回庫藏股）")
        P.cell(R["camm"], 2, "FY2027 起讀 In 頁線 6 值（情境 A＝高、B＝基準、C＝低）")
        for k in PCTK:
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.00%" if k in ("pai",) else "0.0%"
        for k in KEYS:
            if k in PCTK: continue
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "#,##0.00" if k in ("eps", "sh", "cam", "camm") else "#,##0"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 58; P.column_dimensions["B"].width = 34
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "cam", "fau"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
    for (r_, col), v in pend.items():
        IN.cell(r_, col, v.replace("§EPSB§", str(PR["B"]["eps"])))

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（新台幣百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（租賃負債；無銀行借款）"; D["B5"] = "=debt_base"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=IF(cash_wacc=2,rf+beta_op*(erp+crp),(B4*ke+B5*B6-cash_wacc*(cash_base+lti*lti_k)*rf)/(B4+B5-cash_wacc*(cash_base+lti*lti_k)))+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)＋加減"; D["B8"] = "=MIN(g_cap,rf)+g_adj"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（現金與短期投資 − 租賃負債；2026-09-30）"; D["B10"] = "=cash_base-debt_base"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(IF(cash_wacc=2,rf+beta_op*(erp+crp),((px*sh_v)*(rf+beta*(erp+crp))+debt_base*kd*(1-tax_w)-cash_wacc*(cash_base+lti*lti_k)*rf)/((px*sh_v)+debt_base-cash_wacc*(cash_base+lti*lti_k)))+wacc_adj-wacc,9)"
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
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},6)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
            for q_ in (0, 1, 2, 3, 4, 5, 9): D[f"{c}{b+q_}"].number_format = "#,##0"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("＋長期投資 × 計入比例 − 少數股東權益帳面值", "=lti*lti_k-mi_bv"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", f"=((B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-dps_tgt"),
                 ("淨現金與長期投資（扣少數股東權益）占股權價值", f"=(B{t+5}+B{t+7})/B{t+8}")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
            D.cell(t + i, 2).number_format = "0.0%" if i in (11, 15) else "#,##0.0" if i in (9, 10, 13, 14) else "#,##0"
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6, ncs=t + 15)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF 與 Comparable（同業前瞻 EV／NOPAT 中位數 × 各情境 FY2028 NOPAT ＋ 目標時點淨現金）加權；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：對外不公開目標價"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業前瞻 EV／NOPAT 中位數 × 情境 FY2028 NOPAT ＋ 目標時點淨現金（每股）",
                [f"=IF(cmp_ev=1,MAX(0,ev_med*PL!H{PR[s]['op']}*(1-tax_w)+dcf_nc+lti*lti_k-mi_bv+PL!F{PR[s]['fcff']}*stub_frac+PL!G{PR[s]['fcfad']})/sh_v,pe_med*PL!H{PR[s]['eps']})" for s in SC],
                "目標時點（12 個月後）的前瞻 12 個月以 FY2028 代；淨現金＝2026-09-30 淨現金與長期投資 − 少數股東權益 ＋ 2026 年第 4 季 FCFF ＋ FY2027 自由現金流扣股利；整家公司用同一倍數（單一部門）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺同期歷史相對倍數）")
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
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣稅後業外與股利合計（新台幣百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})").number_format = "#,##0"
    V.cell(vr, 6, "不含買回庫藏股（裁量性）"); vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_pea = one("對照：Comparable 改用 P/E × FY2028 EPS（情境加權，不進加權）", f"=pe_med*(w_A*PL!H{PR['A']['eps']}+w_B*PL!H{PR['B']['eps']}+w_C*PL!H{PR['C']['eps']})", "現金只以利息乘倍數計價，偏低")
    r_evs = one("現價隱含 EV／NOPAT（情境 B FY2027；市值扣淨現金與長期投資）", f"=(px*sh_v-dcf_nc-lti*lti_k+mi_bv)/(PL!G{PR['B']['op']}*(1-tax_w))", "對照同業中位數 ev_med")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-0.5))))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{PR['B']['eps']}", "分母：模型情境 B FY2026（前三季實績加第 4 季模型）")
    r_pe2 = one("大立光現行前瞻 P/E（資料商，換算至 2026-11-20）÷ 同業中位數", "=pe_self/pe_med", "只作對照；相對重估需要的倍數＝本值")
    r_pec = one("現價 ÷ 賣方 FY2027 EPS 預估（高盛）", "=px/cons_e27", "只作對照（Interested-party）")
    r_pai = one("實體 AI 子列（機器人與 Robotaxi 相機鏡頭）占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['pai']}", "FY2026 為 0（公司未揭露車用或機器人鏡頭營收）")
    r_paiv = one("實體 AI 子列占估值比重（以 FY2030 營收占比代；情境 B）", f"=PL!J{PR['B']['pai']}", "假設與手機鏡頭同毛利率；FY2026 營收占比為 0")
    r_fau = one("CPO 光纖陣列子列占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['pfau']}", "非實體 AI（資料中心光通訊）")
    r_core = one("手機與既有光學鏡頭占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['core']}/PL!G{PR['B']['rev']}", "評等主要由此子列與其毛利率決定")
    r_tvs = one("終值占企業價值（情境 B）", f"=DCF!B{DR['B']['tvs']}")
    r_ncs = one("淨現金與長期投資（扣少數股東權益）占 DCF 股權價值（情境 B）", f"=DCF!B{DR['B']['ncs']}")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_fau, r_core, r_tvs, r_ncs): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_pai, r_paiv): V[f"B{rr_}"].number_format = "0.000%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_vg, r_pea): V[f"B{rr_}"].number_format = "#,##0"
    for rr_ in (r_evs, r_pe, r_pe1, r_pe0, r_pe2, r_pec, r_pd2, r_dist): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(pea=r_pea, evs=r_evs, tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3, vg=r_vg,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pe2=r_pe2, pec=r_pec, gj=r_gj, wk=r_wk, pai=r_pai, paiv=r_paiv,
              fau=r_fau, core=r_core, tvs=r_tvs, ncs=r_ncs, px=r_px)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與賣方預估、公司說法對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "賣方或公司", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 EPS（元）", f"=PL!F{B_['eps']}", "=cons_e26", "高盛 2026-10-11（Interested-party）；FactSet 7 月中位數 187.55 元已過時"),
          ("FY2027 EPS（元）", f"=PL!G{B_['eps']}", "=cons_e27", "高盛 207.41 元（含 FAU 占營收 3%）；模型基準低於賣方，差距主要在毛利率"),
          ("FY2027 EPS：情境 A（元）", f"=PL!G{PR['A']['eps']}", "=cons_e27", "情境 A（樂觀）對賣方"),
          ("FY2026 營收（新台幣百萬元）", f"=PL!F{B_['rev']}", 67436, "FactSet 2026-07-14 中位數 674.36 億元（第 3 季財報與客戶下修前；Interested-party）；前 11 月實績 55,707"),
          ("FY2026 第 4 季隱含毛利率", f"=(PL!F{B_['gp']}-h_gp_9m)/(PL!F{B_['rev']}-h_rev_9m)", 0.4221, "對照第 3 季毛利率 42.21%"),
          ("FY2027 CPO 光纖陣列占營收", f"=PL!G{B_['pfau']}", 0.03, "高盛稱 FAU 占 2027 年營收 3%、2030 年逾五成（Interested-party）"),
          ("現價 ÷ 模型 FY2027 EPS 對資料商現行前瞻 P/E", f"=Val!B{r_pe1}", "=pe_self", "資料商分母為未來 12 個月共識；只看方向"),
          ("機器人與 Robotaxi 相機鏡頭營收 FY2030（新台幣百萬元）", f"=PL!J{B_['cam']}", "未找到", "公司未揭露車用或機器人鏡頭營收")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_)
        RC.cell(i, 4, f"=B{i}-C{i}" if not (isinstance(b_, str) and not b_.startswith("=")) else "未找到"); RC.cell(i, 5, n)
        fmt = "0.0%" if ("毛利率" in l or "占營收" in l) else "#,##0" if "百萬元" in l else "0.00"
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
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整），故「相對倍數係數＝1」案例＝基準。沒有區間的鍵不列案例；線 6 相機模組市場的基準列不另設區間（線模型低／高已作情境 C／A）。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 30

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（線 6「下游取數」頁未列相機模組，故讀「計算」頁；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    c27, c30, c32 = CAM[2027], CAM[2030], CAM[2032]
    rec = [("機器人與 Robotaxi 相機模組市場 2027–2032（低／基準／高）", "6（共用零組件）", f"2027：{c27[0]:,.1f}／{c27[1]:,.1f}／{c27[2]:,.1f}；2030：{c30[0]:,.1f}／{c30[1]:,.1f}／{c30[2]:,.1f}；2032：{c32[0]:,.1f}／{c32[1]:,.1f}／{c32[2]:,.1f}", "百萬美元",
            "機器人與 Robotaxi（不含既有車用相機）；A＝高、B＝基準、C＝低需求情境", f"{L6} 計算!D{CAMR[0]}:I{CAMR[0]}、D{CAMR[1]}:I{CAMR[1]}、D{CAMR[2]}:I{CAMR[2]}（CAM 列）", "Derived", "In 頁 cam_fy27…cam_fy32（情境 C／B／A）→ PL 實體 AI 子列", "一致（照取；下游取數頁沒有相機模組列）"),
           ("相機模組每台用量（人形／Robotaxi 每車）", "6", "人形 2–8 顆、Robotaxi 每車 8–13 顆", "顆", "線 6 輸入頁（Analogy）", f"{L6} 輸入!F76、F98、F120、L76、L98、L120", "Analogy", "經線 6 市場進子列；本模型不另設用量", "一致（經線 6）"),
           ("相機模組單價", "6", "25（15–40）", "美元／顆", "線 6 假設", f"{L6} 輸入!E150:G150", "Assumed", "經線 6 市場進子列", "一致（經線 6）"),
           ("鏡頭占相機模組價值", "6", "20%（10–30%）", "%", "線 6 未拆", "—", "Analogy", "In 頁 lens_k", "自設：線模型沒有此變數，以手機相機模組類比"),
           ("大立光份額（機器人與 Robotaxi 相機鏡頭）", "6", "未取得（線 6 份額頁相機列只列 Sony、豪威、舜宇）", "%", "全球", f"{L6} 份額!B21", "—", "In 頁 pshr_A／B／C（Assumed 10%／2%／0%）", "一致（線模型亦未取得）"),
           ("全部輕型車相機市場", "6", "不取（既有需求，線 6 不計入實體 AI 合計）", "百萬美元", "既有車用相機", f"{L6} 計算!C158:I158", "—", "未進公式", "自設：公司未揭露車用鏡頭營收，無法連到全車相機市場"),
           ("人形出貨量", "4（人形）", "不直接取用", "台", "線 6 相機市場已含人形出貨 × 每台顆數", f"{L4}（下游取數）", "—", "經線 6", "一致（經線 6）"),
           ("實體 AI 分部占營收", "—", "見 Val 頁（FY2026 為 0；情境 B FY2030 不到千分之一）", "%", "只計機器人與 Robotaxi 相機鏡頭；車用鏡頭營收未揭露、未計入", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("實體 AI 分部占估值", "—", "見 Val 頁（以 FY2030 營收占比代）", "%", "假設與手機鏡頭同毛利率", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("評等由哪個分部決定", "—", "手機與既有光學鏡頭（營收與毛利率），其次為 CPO 光纖陣列子列", "—", "手機鏡頭占 FY2027 營收約九成八；CPO 為命題子列", "Sens 頁", "Derived", "Sens 頁手機鏡頭毛利率、成長與 CPO 各案", "不適用")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 40; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("主要美系手機客戶下修訂單或轉單", "是（情境 C、客戶轉單尾端 Sens）", "客戶集中度未找到；媒體稱美系客戶新機訂單下修", "月營收年增率、法說出貨展望"),
             ("毛利率：新機良率、價格已談定、成本轉嫁最快 2028 年", "是（毛利率情境與 ±3pt Sens）", "第 3 季毛利率 42.21% 為 13 年低點", "季度毛利率"),
             ("CPO 光纖陣列認證、量產與競爭", "是（CPO 情境 0～40,000 百萬元、倍數 Sens）", "FA 通過認證、FAU 送樣中；市場規模與份額未揭露", "FAU 認證結果、2027 年中產能、客戶 CPO 交換器量產時程"),
             ("資本支出擴大（購地、新廠）", "是（資本支出率區間）", "CPO 與新廠投資", "現金流量表資本支出"),
             ("匯率（美元營收為主）", "部分（業外不預測匯兌）", "手機鏡頭以新台幣申報值外推", "美元兌新台幣"),
             ("大陽科技合併與股數", "是（以少數股東權益帳面值扣除代替新增股數）", "發行 0.82 百萬股，約為股本 0.6%", "換股完成公告"),
             ("機器人與車用鏡頭切入", "是（實體 AI 子列份額 0–10%）", "公司稱優先順序在 CPO 之後", "法說是否揭露車用或機器人鏡頭出貨"),
             ("股價波動（兩週跌 31%）", "否", "現價已反映；模型不預測短期價格", "—")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAB, SAC, SA3008, SA3406, SDG, OCT, NOV, GM25, SEP, UDQ1, UAD, CNA, FS7, GS10, CT19, YCL, RFT, DAM, SUNR, LGIR, SUNB,
                            L6 + "（計算、輸入、份額頁）", L4 + "（經線 6，不直接取用）", "physical_ai/map/profiles/3008.md（背景）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"大立光 Largan Precision（3008.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（第 3 季財報與法說 2026-10-08、11 月營收 2026-12-05）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：大立光的股價由手機鏡頭毛利率能否從 13 年低點回升，以及 CPO 光纖陣列（FA／FAU）能否在 2027 年後放量決定；龐大淨現金是價值底部的一大塊；機器人與 Robotaxi 相機鏡頭（實體 AI）沒有營收揭露，不是承重項"
    RD["A4"] = (f'="在手機鏡頭 FY2027 年增（情境 B）"&TEXT(core_fy27_B,"0%")&"、FY2027 毛利率 "&TEXT(gm_fy27_B,"0.0%")&"、CPO 光纖陣列 FY2030 營收 "&TEXT(fau_fy30_B,"#,##0")&" 百萬元、同業前瞻 EV／NOPAT 中位數 "&TEXT(ev_med,"0.0")&" 倍、折現率 "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣業外與股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：單季毛利率回到 47% 以上（偏向情境 A）或跌破 40%（低於情境 C）；FAU 在 2027 年中前通過認證並揭露量產營收（CPO 子列上修），或認證失敗（CPO 歸零）；月營收年增率連續三個月低於負一成（偏向情境 C）；主要客戶轉單"
    RD["A7"] = (f'="範圍與多角化：單一應報導部門（光學產品），其下手機與既有鏡頭、CPO 光纖陣列、機器人與 Robotaxi 相機鏡頭三條子列。實體 AI 子列占 FY2026 營收 0%、情境 B FY2030 占營收 "&TEXT(Val!B{r_pai},"0.000%")&"、占估值約同比例（以營收占比代）；手機與既有鏡頭占 FY2027 營收 "&TEXT(Val!B{r_core},"0.0%")&"，評等主要由它的毛利率與成長決定，其次是 CPO 子列（情境 B FY2030 占營收 "&TEXT(Val!B{r_fau},"0.0%")&"）。CPO 需求不讀算力線；以公司說法與賣方說法為依據"')
    RD["A8"] = (f'="命題回覆：問：手機鏡頭毛利率回升與 CPO 能否支持現價？答：情境 B 的 FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.0")&" 元（高盛 "&TEXT(cons_e27,"0.0")&" 元），現價是它的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍；扣掉淨現金後，現價是 FY2027 稅後營業利益的 "&TEXT(Val!B{r_evs},"0.0")&" 倍，同業中位數 "&TEXT(ev_med,"0.0")&" 倍；淨現金與長期投資約占 DCF 股權價值 "&TEXT(Val!B{r_ncs},"0%")&"；上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，投資建議 "&Val!B{r_rec}&"。問：實體 AI（機器人與 Robotaxi 鏡頭）有多重要？答：公司未揭露營收，情境 B FY2030 只占合併營收 "&TEXT(Val!B{r_pai},"0.000%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="結論（條件式；台股對外不公開目標價）：在手機鏡頭 FY2027 年增 "&TEXT(core_fy27_B,"0%")&"、FY2027 毛利率 "&TEXT(gm_fy27_B,"0.0%")&"、同業前瞻 EV／NOPAT 中位數 "&TEXT(ev_med,"0.0")&" 倍的基準假設下，上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"（DCF 貢獻 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、Comparable 貢獻 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"），估值評等 "&Val!B{r_rt}&"，收支關卡 "&Val!B{r_gj}&"，投資建議 "&Val!B{r_rec}&"；距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點"')
    RD["A10"] = "限制：年報部門附註、客戶集中度、車用與機器人鏡頭營收、CPO 市場規模與份額、第 3 季現金流量表、長期投資內容皆未取得；FY2027 起成長率、毛利率與 CPO 營收為假設。同業只有 3 家，其中兩家為毛利率遠低於大立光的模組廠，倍數分母是本專案模型的預估。現金口徑會影響評等：依 DCF 標準規格折現時為中立；折現率把現金移出權重或改用現金修正 β 時為放空"
    if sens:
        brt = sens["base"]["rt"]; fl = [c for c in sens["cases"] if c["rt"] != brt]
        RD["A11"] = (f"穩健性：敏感度 {len(sens['cases'])} 案中有 {len(fl)} 案的估值評等與基準（{brt}）不同（" + "、".join(dict.fromkeys(c["rt"] for c in fl)) + "）；"
                     + "只看情境 C 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_C") + "、只看情境 A 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_A")
                     + "。評等只在基準點值附近成立，依高不確定性原則標為「不穩健」") if fl else f"穩健性：敏感度 {len(sens['cases'])} 案的估值評等都與基準（{brt}）相同"
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_largan")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 25):
        chunk = srcs[i:i + 25]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=290)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_largan"]); continue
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
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="largan_"); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

BETA_B = statistics.median([0.67 * 1.16 + 0.33, 0.67 * statistics.median(PBETA) + 0.33])
FXD = {"ev_med": statistics.median(EVV.values()), "beta": BETA_B}
SIDEV = {("ev_med", "lo"): "=ev_sunny", ("ev_med", "hi"): "=ev_gseo", ("beta", "lo"): BETA_B - 0.3, ("beta", "hi"): BETA_B + 0.3}
PXN = 3670.0


def short(lab):
    lab = re.sub(r"^情境 B：", "", lab)
    return re.sub(r"（[^）]*）", "", lab).strip() or lab


def solve_batch(key, lo, hi, targets, n1=9, n2=5):
    import numpy as np
    xs = list(np.linspace(lo, hi, n1))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    tg = [t for t in targets if t is not None]
    need = {}
    for tgt in tg:
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        need[tgt] = br
    jobs = []
    for tgt, br in need.items():
        a, b_ = xs[br], xs[br + 1]
        for i, x in enumerate(np.linspace(a, b_, n2)): jobs.append((f"f{tgt:+.3f}_{i}", {key: float(x)}))
    r2 = run_cases(jobs) if jobs else {}
    for tgt, br in need.items():
        a, b_ = xs[br], xs[br + 1]; xs2 = list(np.linspace(a, b_, n2)); y2 = [r2[f"f{tgt:+.3f}_{i}"]["up"] for i in range(n2)]
        j = next(i for i in range(n2 - 1) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = float(x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0))
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", n) or re.match(r"[RrCc][0-9]", n)]
    return len(names), bad


def scan_formulas(path, VR, PR):
    """補充 7：跨頁範圍不得寫成「工作表!X:工作表Y」；收支關卡三情境＝PL 頁 FY2026–FY2030 五格相加。"""
    wb = openpyxl.load_workbook(path); wbv = openpyxl.load_workbook(path, data_only=True)
    pat = re.compile(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\b")
    bad = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=") and pat.search(c.value)]
    gate = []
    for j, s in enumerate(SC):
        f = wb["Val"].cell(VR["gate"], 2 + j).value; v = wbv["Val"].cell(VR["gate"], 2 + j).value
        five = sum(wbv["PL"][f"{COL[y]}{PR[s]['fcfad']}"].value for y in range(2026, 2031))
        gate.append((s, f, v, five, abs(v - five) < 1e-6))
    return bad, gate


def finalize(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="largf_"); raw = os.path.join(tmp, NAME)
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
    fbad, gate = scan_formulas(OUT, VR, PR)
    print(f"跨頁範圍公式掃描：不合規 {len(fbad)} 個 {fbad[:5]}"); assert not fbad
    for g_ in gate: print("收支關卡", g_)
    assert all(g_[4] for g_ in gate)
    json.dump(dict(company="largan", ticker="3008.TW", model_sheet="PL",
                   official_segments=[dict(name="光學產品（單一應報導部門）", label="營收：光學產品（單一應報導部門）", period="FY2025", value=61148, unit="NT$M",
                                           source="公司財報只揭露合併營收（資料商轉錄 S&P Global）；法說只揭露鏡頭像素別出貨占比。年報部門資訊附註未核對，本模型視為單一部門")],
                   sublines=[{"parent": "光學產品（單一應報導部門）", "labels": ["光學產品：手機與既有光學鏡頭（子列）", "光學產品：CPO 光纖陣列 FA／FAU（命題子列）", "光學產品：機器人與 Robotaxi 相機鏡頭（實體 AI 命題子列）"]}],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 光學產品分部（應為 0）"],
                   note="單一應報導部門；FY2023–FY2025 子列金額未揭露，PL 頁歷史欄標「未取得」。CPO 光纖陣列與機器人／Robotaxi 相機鏡頭為命題子列（FY2027 起）。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    write_readme(OUT, VR, PR, DR, bid, sens, revs, nn, gate)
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
            if isinstance(v, str) and (k, side) not in SIDEV: raise ValueError(f"{k} {side} 為公式，需在 SIDEV 指定數值")
            if not isinstance(v, str) and b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v}))
            meta.append((tag, short(lab) + ("（情境 B）" if k.endswith("_B") else "") + ("（低）" if side == "lo" else "（高）"), f"{k} 改用 {v[1:]}" if isinstance(v, str) else f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    jobs.append(("wacc2", {"wacc_adj": 0.02})); meta.append(("wacc2", "WACC 再加 2 個百分點", "wacc_adj＝0.02", "wacc_adj"))
    jobs.append(("betaop", {"cash_wacc": 2.0})); meta.append(("betaop", "折現率改用現金修正 β", "cash_wacc＝2", "cash_wacc"))
    print("重算案例數", len(jobs))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), f"{c['tp']/base['tp']-1:+.1%}", c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("fau_k", 1.0, 0.0, 20.0, "CPO 光纖陣列營收倍數（三情境同乘；基準 1＝情境 B FY2030 營收 8,000 百萬元；情境 C 的 CPO 為 0，倍數不影響情境 C）"),
                                    ("gm_adj", 0.0, -0.10, 0.20, "手機鏡頭毛利率加減（全部情境、FY2027 起每年）"),
                                    ("ev_med", "=ev_med", 2.0, 60.0, "同業前瞻 EV／NOPAT 中位數（Comparable；DCF 不受影響；基準見 In 頁）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), revs=revs)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    finalize(sens, revs)


def write_readme(path, VR, PR, DR, bid, sens, revs, nn, gate):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"; p1 = lambda x: f"{x*100:.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.3f')} | {'見 In 頁' if isinstance(r['base'], str) else format(r['base'], '.4g')} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['cu'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    flips = [c for c in sens["cases"] if c["rt"] != g(f"B{VR['rt']}")]
    fl = "；".join(f"{c['drv']}→{c['rt']}" for c in flips[:14]) or "無"
    YS = range(2023, 2033)
    abc = lambda f, fmt="{:.0%}": "／".join(fmt.format(inv(f + "_" + x)) for x in SC)
    ccase = lambda key, side: next(c for c in sens["cases"] if c["key"] == key and c["drv"].endswith(side))
    fz = ccase("fau_k", "（低）"); f3 = ccase("fau_k", "（高）"); onlyc = next(c for c in sens["cases"] if c["key"] == "w_C"); onlya = next(c for c in sens["cases"] if c["key"] == "w_A")
    peh = ccase("ev_med", "（高）"); cp = next(c for c in sens["cases"] if c["key"] == "cmp_ev" and c["drv"].endswith("（低）")); cw = ccase("cash_wacc", "（高）"); co = next(c for c in sens["cases"] if c["drv"].startswith("折現率改用現金修正")); w1 = ccase("wacc_adj", "（高）"); evl = ccase("ev_med", "（低）"); pxv = inv("px"); u_ = lambda c: pc(c["tp"] / pxv - 1); w2 = next(c for c in sens["cases"] if c["drv"].startswith("WACC 再加")); pdt = inv("px_date").strftime("%Y-%m-%d")
    gl = "；".join(f"情境 {s}：`{f}` ＝ {v:,.1f}，PL 頁 FY2026–FY2030 五格相加 {five:,.1f}（{'相等' if ok else '不等'}）" for s, f, v, five, ok in gate)
    txt = f"""# physical_ai/largan — 大立光 Largan Precision（3008.TW）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

臺灣證券交易所上市（亞太掛牌，台股）。網站與 HTML 不公開本檔目標價。本 README 的數字由 `build_largan.py` 從重算後的成品讀出產生，不手寫。
**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：未揭露或來源分歧的輸入給區間並標 Assumed／Analogy／Derived，結論只在證據邊界內成立。

## 先看：多角化、未完成與限制
- **多角化（補充工作單第 5 點）：** 實體 AI 分部（機器人與 Robotaxi 相機鏡頭命題子列）占 FY2026 合併營收 **0%**（公司未揭露車用或機器人鏡頭營收；第 1 季法說稱 CPO 與 FAU 研發優先於機器人與車用專案）、情境 B FY2030 占營收 **{g(f"B{VR['pai']}")*100:.3f}%**、占估值約同比例（以營收占比代）。手機與既有光學鏡頭占 FY2027 營收 {p1(g(f"B{VR['core']}"))}，**評等主要由它的毛利率與成長決定**；其次是 CPO 光纖陣列命題子列（資料中心光通訊，不屬實體 AI；情境 B FY2030 占營收 {p1(g(f"B{VR['fau']}"))}）。
- **部門：** 公司財報只揭露合併營收、法說只揭露鏡頭像素別出貨占比；年報部門資訊附註未核對，本模型視為單一應報導部門「光學產品」，三條子列由假設推得（FY2023–FY2025 子列金額未揭露）。
- **未取得：** 客戶集中度（年報主要銷貨客戶）、車用與機器人鏡頭營收、CPO 市場規模與大立光份額、FAU 單價與毛利率、第 3 季現金流量表、長期投資內容、公司對資本支出與 2027 年的數字指引、12 月營收（2027 年 1 月上旬公布）。
- **同業倍數：** 3 家（舜宇光學、LG Innotek、玉晶光），用前瞻 EV／NOPAT（{inv('ev_sunny'):.1f}／{inv('ev_lgit'):.1f}／{inv('ev_gseo'):.1f} 倍，中位數 {inv('ev_med'):.1f} 倍），分母取本專案三個模型的情境 B FY2027，不是市場共識。舜宇與 LG Innotek 以模組為主，毛利率遠低於大立光；相對倍數係數為 1.00（缺同期歷史倍數）。**Comparable 取用年度：FY2028**（12 個月後的前瞻 12 個月；原則第 26 條）。
- **現金怎麼計價會影響評等：** 淨現金與長期投資約占市值兩成七。基準的折現率照 DCF 標準規格第 2 節（現金不移出權重），上檔 {pc(up)}、{g(f"B{VR['rt']}")}。股票 β 是含現金整家公司的 β，若把現金移出折現率：移出權重時上檔 {u_(cw)}（{cw['rt']}），改用現金修正 β（先去槓桿扣現金、再 Blume）時 {u_(co)}（{co['rt']}）。兩種都只作敏感度；要改應修訂規格並套用全庫。同業法若回到本益比口徑（P/E × FY2028 EPS），上檔 {u_(cp)}（{cp['rt']}）。
- **離放空界線多近：** 上檔 {pc(up)}，距 −25% 只有 {g(f"B{VR['dist']}"):.1f} 個百分點。折現率加 1 個百分點 {u_(w1)}（{w1['rt']}）；同業倍數只用舜宇 {u_(evl)}（{evl['rt']}）；只用玉晶光 {u_(peh)}（{peh['rt']}）。
- **少數股東權益：** 依本專案統一口徑以帳面值 {f0(inv('mi_bv'))} 百萬元扣除；大陽科技合併（發行 0.82 百萬股，換股基準日暫定 2026-12-04）因此不另加股數。
- 歷史財務取自資料商轉錄（源自 S&P Global），營收、毛利率、淨利、EPS 與媒體轉述的公司財報核對一致；未讀取公司財務報告原文。
- 數字已由未參與製作的代理重算；外部來源多數只核對到標題或搜尋摘要，現金餘額與 β 的來源頁未能重讀。
- **股價日期：** 本檔、舜宇、LG Innotek 與港元、人民幣匯率隨每週換價；玉晶光只有 12 月 18 日收盤（觀察名單，停止換價）。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**{RD['A11'].value}。** CPO 子列歸零時加權目標價 {pc(fz['tp']/sens['base']['tp']-1)}（{fz['rt']}）、放大 3 倍時 {pc(f3['tp']/sens['base']['tp']-1)}（{f3['rt']}）；只看情境 A 為 {onlya['rt']}、只看情境 C 為 {onlyc['rt']}；同業倍數改用玉晶光（純鏡頭廠）時 {pc(peh['tp']/sens['base']['tp']-1)}（{peh['rt']}）；WACC 再加 2 個百分點時 {pc(w2['tp']/sens['base']['tp']-1)}（{w2['rt']}）。

## 估值（評價日 2026-12-31；目標時點約 12 個月）
| 情境 | DCF（推到 12 個月後） | Comparable（EV／NOPAT × FY2028 NOPAT＋淨現金） | 情境目標價 | 收支關卡（FY2026–FY2030，百萬元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(inv('px'))}（{pdt} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC；情境 B 終值占企業價值 {p1(g(f"B{VR['tvs']}"))}；淨現金與長期投資扣少數股東權益占 DCF 股權價值 {p1(g(f"B{VR['ncs']}"))}）50%＋Comparable 50%（同業 3 家前瞻 EV／NOPAT 中位數 {inv('ev_med'):.2f} 倍 × 各情境 FY2028 稅後營業利益，加回目標時點淨現金；改用 P/E {inv('pe_med'):.2f} 倍 × FY2028 EPS 時同業法為 {f0(g(f"B{VR['pea']}"))} 元，不採用）。相對倍數係數 1.00（未調整）。
- 現價 ÷ 情境 B FY2026 EPS {g(f"B{VR['pe0']}"):.1f} 倍、÷ FY2027 EPS {g(f"B{VR['pe1']}"):.1f} 倍；現價 ÷ 高盛 FY2027 EPS {g(f"B{VR['pec']}"):.1f} 倍；資料商現行前瞻 P/E（換算）{inv('pe_self'):.1f} 倍＝同業中位數的 {g(f"B{VR['pe2']}"):.2f} 倍（同期歷史比值未取得，不作調整）。
- 收支關卡＝FCFF＋稅後業外 − 股利，不含買回庫藏股。

### 收支關卡公式檢查（補充 7）
{gl}。公式結尾不是工作表名接數字。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績＋第 4 季模型、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 手機與既有光學鏡頭 | {yr('B','core')} |
| CPO 光纖陣列（命題子列） | {yr('B','fau')} |
| 機器人與 Robotaxi 相機鏡頭（實體 AI 子列） | {yr('B','cam','{:,.2f}')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 稅後淨利（歸屬母公司） | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.1f}')} |

FY2027 EPS：情境 A {P[f"G{PR['A']['eps']}"].value:.1f}／B {P[f"G{PR['B']['eps']}"].value:.1f}／C {P[f"G{PR['C']['eps']}"].value:.1f} 元；高盛 {inv('cons_e27'):.1f} 元（Interested-party）。

## 主要假設（In 頁；Assumed 皆給區間；以下數字由 In 頁讀出）
- FY2026：前三季實績（營收 {f0(P[f"F{PR['B']['rev']}"].value - inv('oct_rev') - inv('nov_rev') * (2 + inv('dec_adj')))} 百萬元）＋第 4 季＝10 月 {f0(inv('oct_rev'))}、11 月 {f0(inv('nov_rev'))} 百萬元實績＋12 月較 11 月 {inv('dec_adj'):+.0%}、毛利率 {p1(inv('gm_q4'))}、營業費用率 {p1(inv('opx_q4'))}。
- 手機與既有光學鏡頭年增（A／B／C）：FY2027 {abc('core_fy27')}，FY2028 {abc('core_fy28')}，FY2029–30 {abc('core_mid')}，FY2031–32 {abc('core_lt')}。
- CPO 光纖陣列營收（A／B／C）：FY2027 {abc('fau_fy27', '{:,.0f}')} 百萬元、FY2030 {abc('fau_fy30', '{:,.0f}')} 百萬元，FY2031–32 年增 {abc('fau_lt')}；毛利率 {p1(inv('fau_gm'))}。
- 實體 AI 子列＝線 6 機器人與 Robotaxi 相機模組市場（高／基準／低）× 鏡頭占模組價值 {p1(inv('lens_k'))} × 大立光份額 {abc('pshr')} × 匯率 {inv('fx'):.2f}。
- 手機鏡頭毛利率 FY2027 {abc('gm_fy27', '{:.1%}')} → FY2032 {abc('gm_lt', '{:.1%}')}；營業費用率 {p1(inv('opx_r'))}；業外每年 {inv('nonop_x'):,.0f} 百萬元；稅率 {p1(inv('tax_w'))}；少數股東 {p1(inv('mi_r'))}；股利發放率 {p1(inv('payout'))}。
- 現金流：折舊 ÷ 營收 {p1(inv('fc_da'))}、資本支出 ÷ 營收 FY2027–29 {p1(inv('fc_cx'))}、FY2030 起 {p1(inv('fc_cx_lt'))}、營運資金 ÷ 營收增量 {p1(inv('fc_wc'))}。
- 折現：rf {inv('rf'):.2%}（逾期，跨模型一致）、β {inv('beta'):.3f}、ERP {inv('erp'):.0%}、CRP {inv('crp'):.2%}、g＝MIN(3%, rf)、RONIC＝WACC；無銀行借款；折現率 {g(f"B{VR['wk']}").split("／")[0]}（DCF 標準規格第 2 節；幾乎無負債，約等於 ke）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 手機鏡頭毛利率（FY2027、FY2032） | 季度毛利率（第 3 季 42.21%）；法說對良率與價格的說法 |
| 手機鏡頭成長（FY2027、FY2028） | 月營收年增率；美系客戶新機出貨 |
| CPO 光纖陣列營收 | FAU 認證結果、2027 年中產能、公司是否揭露 CPO 營收 |
| 同業 EV／NOPAT | 換算到同一估值日後的同業中位數；三家同業模型改版後的營業利益 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。評等與基準不同的案例（{len(flips)} 案）：{fl}。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 6（共用零組件）：機器人與 Robotaxi 相機模組市場 2027–2032 低／基準／高（「計算」頁 CAM 列；「下游取數」頁沒有相機模組列）→ 情境 C／B／A，照取；每台用量與模組單價為線 6 假設，經線 6 市場進子列。
- 與線模型不一致或線模型沒有的：鏡頭占相機模組價值（線 6 未拆，本模型以手機相機模組類比 10–30%）；大立光份額（線 6 份額頁未列大立光，Assumed 0–10%）；全部輕型車相機市場不取（公司未揭露車用鏡頭營收）。

## 具名儲存格與公式掃描
全部 {nn} 個名稱以正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]` 掃描，不合規 0 個（建置時斷言）；全部公式以正則 `:(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\\$?\\d+\\b` 掃描，符合 0 個。

## 檔案
- `build_largan.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，結尾跑核對程式。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（2026-12-25）：修正紀錄：(1) 第 4 季營收改用 10、11 月實績加 12 月假設；(2) 同業法改乘 FY2028（目標時點的前瞻 12 個月），原本乘 FY2027，少算一年；(3) 同業倍數由 P/E 改為 EV／NOPAT 並加回淨現金，原本 P/E 只反映約三成的淨現金與長期投資；(4) 舜宇的港元換算改為隨每週換價。折現率維持 DCF 標準規格，把現金移出折現率的兩種做法放進敏感度，兩種都會變成放空。(2)(3) 使目標價上升，(1) 使目標價小幅下降。現價 {f0(inv('px'))}（{pdt} 收盤）；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}、投資建議 {g(f"B{VR['rec']}")}。
- v0.2（補修，12 月 25 日）：機器人與 Robotaxi 相機市場改讀線 6 v0.2（2032 年高情境 819.9→580.6 百萬美元）；對評等無影響。
- v0.2（補修二，12 月 25 日）：舜宇 FY2027 營業利益改讀舜宇 v0.2 模型（5,800→5,573 百萬人民幣）、每股盈餘 4.24→4.06 人民幣；中位數仍是 LG Innotek，目標價不變，只有「只用舜宇」一案變動。
- v0.1（2026-11-29）：初版。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if "--raw" in sys.argv:
        build(sys.argv[sys.argv.index("--raw") + 1]); sys.exit(0)
    main()
