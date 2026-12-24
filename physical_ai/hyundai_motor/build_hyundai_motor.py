# 現代汽車 Hyundai Motor（005380.KS）個股模型 v0.1 — AI實體應用 Project（線 4 人形：Boston Dynamics；線 1 Robotaxi：Motional）
# 用法：python3 physical_ai/hyundai_motor/build_hyundai_motor.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json、html.json 與 HTML，並跑全部核對
#       python3 physical_ai/hyundai_motor/build_hyundai_motor.py --finish   → 沿用既有 sens.json，只重建成品與展示層
# 會計年度＝曆年（12 月決算，K-IFRS 合併）。金額：十億韓元；股數：百萬股（普通股＋優先股）；EPS 與股價：韓元。
# 官方分部：車輛、金融、其他。大型集團：整家公司 PL 照做；估值為分部加總（第五批補充第 2 節）：
#   本業（車輛＋其他）與關聯企業持股用同業倍數、金融用倍數區間（同業報價日未取得）、實體 AI（Boston Dynamics、Motional）用自己的 DCF（讀線 4、線 1），
#   加淨現金、扣少數股東權益（帳面）與控股折價。DCF 頁另有「本業 FCFF DCF」只作對照，不進加權目標價。
# 結構：README、In、Hist、Q（官方分部）、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources。
import sys, os, csv, json, re, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_現代汽車個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
PYRS = list(range(2026, 2036)); PCOL = {y: "BCDEFGHIJK"[i] for i, y in enumerate(PYRS)}  # DCF 實體 AI 區：B＝2026 … K＝2035

# ---------------- 出處 ----------------
SAI = "stockanalysis.com Hyundai Motor 損益表（資料商轉載 K-IFRS 合併財報；年度 FY2023–25；讀取頁面 2026-09-18 版）https://stockanalysis.com/quote/krx/005380/financials/income-statement/"
SAQ = "stockanalysis.com Hyundai Motor 季度損益表（2026 年第一至第三季；頁面 2026-12-05 版）https://stockanalysis.com/quote/krx/005380/financials/income-statement/?p=quarterly"
SAB = "stockanalysis.com Hyundai Motor 季度資產負債表（2026-09-30；頁面 2026-11-26 版）https://stockanalysis.com/quote/krx/005380/financials/balance-sheet/?p=quarterly"
SAS = "stockanalysis.com Hyundai Motor 統計頁（2026-10-25 更新；股價 289,000 韓元；市值 67.73 兆、股數 261.83 百萬、前瞻 P/E 8.47、β（5 年）1.74、32 家分析師平均目標價 603,941.53）https://stockanalysis.com/quote/krx/005380/statistics/"
HQ3 = "現代汽車新聞稿〔2026-10-29〕2026 年第三季業績：營收 45.110 兆、營業利益 2.677 兆、淨利 1.932 兆；全年營業利益率目標下修為 5.5–6.5%、營收成長目標 1–2% 不變、汽車投資計畫 16 兆；季股利 2,500 韓元 https://www.hyundai.com/worldwide/en/newsroom/detail/0000001298"
QR3 = "Quartr 現代汽車 2026 年第三季摘要（資料商 AI 摘要）：前三季營收 140.264 兆、營業利益 8.043 兆、淨利 7.405 兆；FY2026 自由現金流指引 −1.5～+0.5 兆；2030 年營業利益率 9% 以上目標 https://quartr.com/events/hyundai-motor-company-005380-q3-2026_FLOxZKcX"
NT1 = "IB토마토（newstomato）〔2026-04-28〕2026 年第一季分部：車輛營收 34 兆 5,388 億、金融營收 8 兆 9,910 億、金融營業利益 5,790 億韓元 https://newstomato.com/ReadNews.aspx?no=1299074"
NT3 = "IB토마토（newstomato）〔2026-11-05〕2026 年第三季：汽車部門匯率效果 1 兆 2,830 億、金融以外自由現金流目標最多 5,000 億、投資計畫 17.8 兆降為 16 兆 https://newstomato.com/ReadNews.aspx?no=1319149"
FS4 = "finance-scope〔2026-02-03〕2025 年第四季：車輛部門營收年增 2.4%、營業利益年減 49.7%；金融部門營收年減 9.2%、營業利益年減 2.7%（未列金額）https://www.finance-scope.com/article/view/scp202602030021"
KT7 = "Korea Times〔2026-07-16〕集團買下 SoftBank 持有的 Boston Dynamics 9.65%（約 5,000 億韓元）；買入前持股：HMG Global（現代汽車、起亞、摩比斯合資）56.3%、鄭義宣 22.5%、現代 Glovis 11.25%；券商估 Boston Dynamics 價值最高 100 兆韓元；Atlas 2028 年起在 Metaplant America 做零件分揀、2030 年起做零件組裝 https://www.koreatimes.co.kr/business/companies/20260716/hyundai-motor-to-take-full-ownership-of-boston-dynamics"
AX11 = "Axios〔2026-11-25〕Motional：現代汽車集團 2024 年買下 Aptiv 部分持股後取得多數股權（比例未列）；12 月初在拉斯維加斯透過 Uber 開始全無人駕駛載客，初期車隊規模小 https://axios.com/2026/11/25/motional-robotaxi-uber-hyundai"
RR24 = "The Robot Report〔2024〕現代汽車以 4.48 億美元買下 Aptiv 部分 Motional 持股（標題；內文未讀）https://www.therobotreport.com/hyundai-picks-up-some-aptiv-shares-of-motional-shares-for-448m/"

def _closes():
    """收盤檔（build_with_px.py 以 WEEKLY_PX_FILE 傳入）；沒有時用 2026-11-20 錨點。敏感度與說明文字用同一份，和 In 頁換價一致。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    return {x["symbol"]: (float(x["close"]), x["date"]) for x in csv.DictReader(open(f, encoding="utf-8"))} if f else {}


_PX = _closes()


def cl(sym, anchor):
    return _PX[sym][0] if sym in _PX else anchor


PXD = _PX["005380.KS"][1] if "005380.KS" in _PX else "2026-11-20"
MOB_PX, DEN_PX, OWN_PX, KIA_PX = cl("012330.KS", 323000), cl("6902.T", 1900), cl("005380.KS", 255000), cl("000270.KS", 88200)
PE_MOB = MOB_PX / 42629; PE_DEN = 11.58 * DEN_PX / 1872
PEERS = [PE_MOB, PE_DEN, cl("7203.T", 3312) / 311.58, cl("GM", 78.71) / 13.36, cl("F", 11.17) / 1.84]


def ev_mob(keep):
    return (MOB_PX * 84.5227829 / 1000 - (12380.64 - 2616.872 - 854.648 - 1600) + 48.419 - 45.782023 * OWN_PX / 1000 * keep) / (3664.632 * 0.72)


KIA_OP = 8140 + 1818.3 - 1818.3 / 1.243   # 起亞過去四季營業利益（到 2026 年第三季；十億韓元）
EV_MOB = ev_mob(0.7)
EV_DEN = (DEN_PX * 2511.041091 / 1000 - 429.3678 * 2511.041091 / 1000) / (547.539 * 0.74)
EV_KIA = (KIA_PX * 388.66 / 1000 - 21290) / (KIA_OP * 0.75)
EVS = [EV_MOB, EV_DEN, EV_KIA]
EV_RNG = f"{min(EVS):.1f}–{max(EVS):.1f} 倍"

YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
YC3 = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes3_20261109_20261120.csv；GitHub Actions 補抓）"
ETK = "etfshopping 起亞最大股東頁（FY2025 事業報告書，2025-12-31；2026-07-09 變動申報）：現代汽車持股 35.17%（含關係人 36.99%）、已發行普通股約 3.9 億股 https://etfshopping.com/stock/000270/company"
ETD = "etfshopping 起亞股利頁：每股股利 FY2023 5,600、FY2024 6,500、FY2025 6,800 韓元（FY2025 於 2026-04-20 發放）https://etfshopping.com/stock/000270/dividend"
SFG = "stockanalysis.com GM 預估頁（2026-10-21 更新）：FY2026 調整後 EPS 平均 13.36 美元（17 家）；FY2027 需付費未取得 https://stockanalysis.com/stocks/gm/forecast/"
SFF = "stockanalysis.com 福特預估頁（2026-10-26 更新）：FY2026 調整後 EPS 平均 1.84 美元（9 家）；FY2027 需付費未取得 https://stockanalysis.com/stocks/f/forecast/"
SFT = "stockanalysis.com 豐田（TM）預估頁（分析師資料 2026-05-14 更新）：FY2027（2027-03 決算）EPS 平均 311.58 日圓（18 家；頁面財報幣別 JPY）https://stockanalysis.com/stocks/tm/forecast/"
SAK = "stockanalysis.com 起亞統計頁（2026-10-24 更新，股價 106,900 韓元；流通股數 388.66 百萬、現金 23.55 兆、總借款 2.25 兆、淨現金 21.29 兆、過去四季營業利益 8.14 兆、前瞻本益比 5.58、5 年 β 1.02）https://stockanalysis.com/quote/krx/000270/statistics"
MTN = "Money Today〔2026-12-21〕集團公布機器人計畫（CES 2027、Atlas 用於物流），當日盤中現代汽車 +10.3%、摩比斯 +8.5%、起亞 +6.4% https://www.mt.co.kr/en/stock/2026/12/21/2026122110514330232"
KTB = "Trading Economics 南韓 10 年期公債殖利率頁（2026-11-23 新聞約 3.83%；沿用 physical_ai/lg_innotek、hyundai_mobis 模型同一出處，本模型未重新讀取）https://tradingeconomics.com/south-korea/government-bond-yield"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
SS = "賣方券商（立場：多為買進評等，傾向樂觀）"
OWN = "本專案模型（立場：自建模型，基準情境）"
L4 = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
L1 = "physical_ai/lines/robotaxi/dist/20261206_Robotaxi單位經濟_v0.2.1.xlsx"
MOB = "physical_ai/hyundai_mobis/README.md"; NXB = "physical_ai/nexteer/build_nexteer.py"

# ---------------- 線模型讀值（建置時直接讀成品，寫入 In 頁並註明儲存格） ----------------
def _ds(path):
    ws = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)["下游取數"]
    return ws, {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)}
_l4, _L4R = _ds(L4); _l1, _L1R = _ds(L1)
SCOL = {"A": "E", "B": "D", "C": "C"}     # 線欄位：C＝低、D＝基準、E＝高；本模型 A＝高、C＝低
def l4(code, s): return _l4[f"{SCOL[s]}{_L4R[code]}"].value
def l4ref(code, s): return f"下游取數!{SCOL[s]}{_L4R[code]}"
def l1(code, s): return _l1[f"{SCOL[s]}{_L1R[code]}"].value
def l1ref(code, s): return f"下游取數!{SCOL[s]}{_L1R[code]}"

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEGS = [("veh", "車輛"), ("fin", "金融"), ("oth", "其他")]
SEGN = dict(SEGS)
Q9 = dict(rev=45938.886 + 49215.328 + 45110.247, op=2514.686 + 2850.888 + 2677.232, pbt=3521.511 + 3645.740 + 2906.622,
          tax=936.585 + 757.778 + 974.876, nic=2335.346 + 2520.851 + 1704.370, eqi=534.981 + 784.832 + 553.331)

sec("A. FY2026 前三季實績、2025 年第四季基期與 2026 年第一季分部（十億韓元）")
inp("act_9m_rev", "營收 FY2026 前三季", "十億韓元", None, "=45938.886+49215.328+45110.247", None, "Derived", "三季相加：" + SAQ, "前三季合計 140.264 兆（" + QR3 + "）")
inp("act_9m_op", "營業利益 FY2026 前三季", "十億韓元", None, "=2514.686+2850.888+2677.232", None, "Derived", "三季相加：" + SAQ, "前三季 8.043 兆（" + QR3 + "）；第三季 2.677 兆（" + HQ3 + "）")
inp("act_9m_pbt", "稅前利益 FY2026 前三季", "十億韓元", None, "=3521.511+3645.740+2906.622", None, "Derived", "三季相加：" + SAQ, "")
inp("act_9m_tax", "所得稅 FY2026 前三季", "十億韓元", None, "=936.585+757.778+974.876", None, "Derived", "三季相加：" + SAQ, "")
inp("act_9m_nic", "歸屬母公司淨利 FY2026 前三季", "十億韓元", None, "=2335.346+2520.851+1704.370", None, "Derived", "三季相加：" + SAQ, "稅後淨利（含少數）前三季 7,404.6（" + QR3 + " 所列 7.405 兆相符）")
inp("act_9m_eqi", "權益法損益 FY2026 前三季（只用於業外拆分顯示）", "十億韓元", None, "=534.981+784.832+553.331", None, "Derived", "三季相加：" + SAQ, "不影響稅前利益與目標價")
inp("q4b_rev", "營收 2025 年第四季（基期）", "十億韓元", None, 46838.472, None, "Verified", SAQ, "公司公告 46 兆 8,386 億韓元（" + FS4 + "）")
inp("q1_veh", "2026 年第一季營收：車輛分部", "十億韓元", None, 34538.8, None, "Verified", NT1, "公司業績公告（媒體轉述）")
inp("q1_fin", "2026 年第一季營收：金融分部", "十億韓元", None, 8991.0, None, "Verified", NT1, "公司業績公告（媒體轉述）")
inp("q1_rev", "2026 年第一季合併營收", "十億韓元", None, 45938.886, None, "Verified", SAQ, "公司公告 45 兆 9,389 億（" + NT1 + "）")
inp("q1_finop", "2026 年第一季營業利益：金融分部", "十億韓元", None, 579.0, None, "Verified", NT1, "車輛與其他分部的營業利益未取得")

sec("B. 營收與分部（FY2026 第四季年增；FY2027、FY2028–32 各分部年增；情境 A／B／C；韓元口徑）")
for s, v in zip(SC, (0.03, 0.0, -0.04)):
    inp(f"gq4_{s}", f"情境 {s}：2026 年第四季合併營收年增（對 2025 年第四季）", "%/年", -0.04 if s == "B" else None, v, 0.03 if s == "B" else None, "Assumed",
        "第三季年減 3.4%、批發量年減 11.3%（" + HQ3 + "）；全年營收成長目標 1–2%（Interested-party）對應第四季年增約 +2%～+6%", "情境 B 的敏感度低／高＝情境 C／A 值；第四季延續第三季的國內銷量下滑為保守側")
GRO = {
 "gnx": ("FY2027", {
     "veh": (0.05, 0.02, -0.02, "FY2024 合併 +7.7%、FY2025 +6.3%；2026 年批發量目標由 416 萬台降為 400 萬台（" + HQ3 + "）；2030 年 555 萬台目標（" + QR3 + "；Interested-party）"),
     "fin": (0.08, 0.05, 0.02, "2026 年第一季金融營收年增 21.5%（" + NT1 + "）；2025 年第四季年減 9.2%（" + FS4 + "）；放款資產與匯率決定"),
     "oth": (0.10, 0.06, 0.02, "其他分部含鐵道與國防（現代 Rotem）等；分部營收與成長未取得，以合併殘差推得 2026 年第一季占比約 5%")}),
 "glt": ("FY2028–FY2032 每年", {
     "veh": (0.05, 0.03, 0.005, "2030 年銷量目標 555 萬台對 2026 年 400 萬台為每年約 +8.5%（Interested-party，偏樂觀）；FY2023–25 合併每年約 +7%（含匯率）"),
     "fin": (0.07, 0.05, 0.02, "金融分部跟隨車輛銷售與在用車貸款餘額；歷史分部值未取得"),
     "oth": (0.08, 0.05, 0.02, "國防出口為主要變數；分部歷史值未取得")}),
}
for fam, (yl, d) in GRO.items():
    for k, n in SEGS:
        a, b, c, note = d[k]
        for s, v in zip(SC, (a, b, c)):
            inp(f"{fam}_{k}_{s}", f"情境 {s}：{n}分部營收年增 {yl}", "%/年", c if s == "B" else None, v, a if s == "B" else None, "Assumed",
                note, "情境 B 的敏感度低／高＝情境 C／A 值；無公司分部量化指引" if s == "B" else "A／C 以 B 上下設定")

sec("C. 損益表結構（標準損益表；K-IFRS 合併）")
for s, v in zip(SC, (2700.0, 2300.0, 1700.0)):
    inp(f"q4op_{s}", f"情境 {s}：2026 年第四季營業利益", "十億韓元", 1700.0 if s == "B" else None, v, 2700.0 if s == "B" else None, "Assumed",
        "2025 年第四季 1,694.9、2026 年第三季 2,677.2（" + SAQ + "）；全年營業利益率目標 5.5–6.5%（" + HQ3 + "；Interested-party）對應第四季約 2,250–4,100", "基準取目標下緣附近；第三季的保固準備迴轉不一定重複")
for fam, lab, vals, note in (
    ("indm27", "車輛＋其他分部營業利益率 FY2027", (0.065, 0.053, 0.038),
     "FY2026 推導約 5.3%（合併營業利益 − 金融分部營業利益，除以車輛＋其他營收；Derived）；FY2023 合併 9.3%、FY2024 8.1%、FY2025 6.2%（" + SAI + "）；美國關稅 2025 年現代與起亞合計增加成本 7.2 兆韓元（dealsite 2026-01-30 報導，見 Sources）"),
    ("indm28", "車輛＋其他分部營業利益率 FY2028 起", (0.075, 0.058, 0.040),
     "公司 2030 年合併營業利益率 9% 以上目標（" + QR3 + "；Interested-party，對公司有利）；FY2023 合併 9.3% 為近年高點"),
    ("finm", "金融分部營業利益率 FY2027 起（營業利益 ÷ 金融營收）", (0.070, 0.064, 0.055),
     "2026 年第一季 579.0 ÷ 8,991.0 ＝ 6.4%（" + NT1 + "；Derived）；其他期間分部利益未取得"),
    ("eqi", "權益法損益 FY2027 起（每年；主要為起亞持股）", (2900.0, 2400.0, 1800.0),
     "FY2023 2,470.9、FY2024 3,114.0、FY2025 2,510.1（" + SAI + "）；FY2026 前三季 1,873.1（" + SAQ + "）")):
    for s, v in zip(SC, vals):
        inp(f"{fam}_{s}", f"情境 {s}：{lab}", "十億韓元" if fam == "eqi" else "%", vals[2] if s == "B" else None, v, vals[0] if s == "B" else None, "Assumed", note,
            "情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else "")
inp("opex_r", "營業費用（銷管＋研發）÷ 營收 FY2026 起", "%", None, 0.118, None, "Derived", "FY2023 11.3%、FY2024 12.3%、FY2025 12.2%（" + SAI + "）；FY2026 前三季 11.4%（" + SAQ + "）", "只決定毛利與營業費用的拆分；營業利益由分部利益率推導，對目標價沒有影響，故不設區間")
inp("eqi_q4", "權益法損益 2026 年第四季（只用於業外拆分顯示）", "十億韓元", None, 550.0, None, "Assumed", "前三季平均約 624；2025 年第四季 359.1（" + SAQ + "）", "不影響稅前利益與目標價，故不設區間")
inp("nonop_q4", "2026 年第四季業外收支淨額（權益法損益、利息、匯兌等）", "十億韓元", 0.0, 400.0, 800.0, "Assumed",
    "2026 年各季（稅前 − 營業利益）：第一季 1,006.8、第二季 794.9、第三季 229.4；2025 年第四季 −28.9（Derived，" + SAQ + "）", "第三季匯兌損失 279.5；第四季韓元走勢未知")
inp("oth_run", "其他業外收支淨額 FY2027 起（每年；利息、匯兌、其他；不含權益法損益）", "十億韓元", -500.0, 0.0, 500.0, "Assumed", "稅前 − 營業利益 − 權益法損益：FY2023 20.9、FY2024 427.8、FY2025 −136.1（Derived，" + SAI + "）", "")
inp("tax_w", "有效稅率（2026 年第四季起；同時用於 NOPAT）", "%", 0.23, 0.25, 0.28, "Assumed", "有效稅率 FY2023 30.3%、FY2024 25.6%、FY2025 25.1%（＝1 − 稅後淨利 ÷ 稅前；Derived，" + SAI + "）；FY2026 前三季 26.5%", "韓國法定稅率（含地方稅）26.4%")
inp("mi_r", "少數股東損益 ÷ 稅後淨利（FY2026 第四季起）", "%", 0.08, 0.10, 0.12, "Derived", "FY2025 8.9%（918.8 ÷ 10,364.8）、FY2026 前三季 11.4%（844.1 ÷ 7,404.6）（" + SAI + "；" + SAQ + "）", "")

sec("D. 本業現金流（車輛＋其他；金融分部不計 FCFF：放款資產增加屬金融業營運，由金融子公司自身舉債支應）")
inp("da_fy26", "車輛＋其他分部折舊攤銷 FY2026", "十億韓元", 5500.0, 6000.0, 6500.0, "Assumed", "現金流量表未取得（本輪搜尋額度用完）；以車輛＋其他營收約 4% 設定", "公司以金融以外口徑揭露自由現金流，折舊與資本支出明細未取得")
inp("capex_fy26", "車輛＋其他分部資本支出 FY2026（含開發費資本化）", "十億韓元", 9500.0, 11000.0, 12500.0, "Assumed", "2026 年汽車投資計畫由 17.8 兆降為 16 兆（含研發費用與策略投資；" + NT3 + "；Interested-party）", "基準取投資計畫扣研發費用（FY2025 2.72 兆）與策略投資後約 11 兆；與公司 FY2026 金融以外自由現金流指引 −1.5～+0.5 兆對照見 Recon")
inp("fc_da", "車輛＋其他分部折舊攤銷 ÷ 該分部營收（FY2027 起）", "%", 0.035, 0.040, 0.045, "Assumed", "＝FY2026 基準 6,000 ÷ 車輛＋其他營收約 150 兆（Derived）", "")
inp("cx_near", "車輛＋其他分部資本支出 ÷ 該分部營收 FY2027–FY2028", "%", 0.055, 0.065, 0.075, "Assumed", "FY2026 基準 11,000 ÷ 約 150 兆 ≈ 7.3%（Derived）；投資計畫下修後的延續", "")
inp("cx_long", "車輛＋其他分部資本支出 ÷ 該分部營收 FY2029 起", "%", 0.050, 0.060, 0.070, "Assumed", "長期以高於折舊率約 2 個百分點設定（電動化與美國產能）", "")
inp("fc_wc", "營運資金增加 ÷ 車輛＋其他營收增量", "%", 0.05, 0.10, 0.15, "Assumed", "2026-09-30 應收 13,310.3＋存貨 20,755.7（" + SAB + "）約占年營收 18%（未扣應付，應付帳款未取得）", "")
inp("payout", "現金股利支付率（占前一年歸屬母公司淨利）", "%", 0.25, "=10000*sh_v/1000/h_nic_25", 0.35, "Derived", "FY2025 每股股利 10,000 韓元（每季 2,500）× 評價股數 ÷ FY2025 歸屬母公司淨利 9,446.0（" + SAI + "）；2026 年每季仍 2,500（" + HQ3 + "）",
    "只用於收支關卡與 DCF 對照的期間股利；庫藏股買回未建模。敏感度 25–35%（Assumed）")

sec("E. 實體 AI 分部一：Boston Dynamics（線 4：全球人形出貨 × 份額 × 線 4 全尺寸售價；美元百萬）")
for y in range(2027, 2036):
    for s in SC:
        inp(f"ship_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形出貨 {y}（線 4）", "台/年", None, l4(f"SHIP_{y}", s), None, "Derived",
            f"{L4} {l4ref(f'SHIP_{y}', s)}（SHIP_{y}；A＝高、B＝基準、C＝低）", "全球、含小型機；照取線模型")
for y in (2028, 2030, 2035):
    for s in SC:
        inp(f"hpx_fy{str(y)[2:]}_{s}", f"情境 {s}：全尺寸人形售價 {y}（線 4）", "美元/台", None, l4(f"HUM_PRICE_{y}", s), None, "Derived",
            f"{L4} {l4ref(f'HUM_PRICE_{y}', s)}（HUM_PRICE_{y}；高出貨情境售價較低）", "中間年幾何插值、2027 年由 2028 與 2030 外推（Derived）")
for s, v in zip(SC, (0.06, 0.03, 0.01)):
    inp(f"bdsh_{s}", f"情境 {s}：Boston Dynamics Atlas 占全球人形出貨比例（FY2028 起；FY2027 乘爬坡）", "%", 0.01 if s == "B" else None, v, 0.06 if s == "B" else None, "Assumed",
        "集團規劃美國機器人廠年產 3 萬台、Atlas 2028 年起在集團工廠做零件分揀（" + KT7 + "；公司檔案 physical_ai/map/profiles/005380.md；Interested-party）；線 4 基準 2030 年全球 50 萬台，3% 約 1.5 萬台",
        "情境 B 的敏感度低／高＝情境 C／A 值；線模型份額頁未列 Boston Dynamics" if s == "B" else "", CO if s == "B" else "")
inp("bd_ramp27", "Atlas 出貨爬坡：FY2027 占穩態份額比例（FY2028 起 100%；FY2026 以前為 0）", "%", 0.10, 0.25, 0.50, "Assumed", "Atlas 2028 年起才在集團工廠正式使用（" + KT7 + "）", "")
for s, v in zip(SC, (0.35, 0.25, 0.15)):
    inp(f"bdgm_{s}", f"情境 {s}：Boston Dynamics 毛利率", "%", 0.15 if s == "B" else None, v, 0.35 if s == "B" else None, "Analogy" if s == "B" else "Assumed",
        f"線 4 2026 年全尺寸售價 {_l4['D' + str(_L4R['HUM_PRICE_2026'])].value:,.0f} 與製造成本 {_l4['D' + str(_L4R['HUM_MFG_2026'])].value:,.0f} 美元隱含毛利率約 25%（{L4} 下游取數!D{_L4R['HUM_PRICE_2026']}、D{_L4R['HUM_MFG_2026']}；類比線模型的整機廠）",
        "Boston Dynamics 毛利率未揭露；類比對象＝線 4 的代表性整機廠" if s == "B" else "")
inp("bd_oth26", "Boston Dynamics 其他營收 FY2026（Spot、Stretch 等；美元百萬）", "美元百萬", 100.0, 200.0, 300.0, "Assumed", "營收未揭露（未上市；查過 Korea Times 2026-07-16、公司檔案）", "")
inp("bd_og", "Boston Dynamics 其他營收年增", "%/年", 0.05, 0.15, 0.30, "Assumed", "倉儲搬箱與巡檢機器人市場成長；無公司數字", "")
inp("bd_fx26", "Boston Dynamics 固定營業費用 FY2026（研發＋銷管；美元百萬；之後每年 +5%）", "美元百萬", 450.0, 600.0, 800.0, "Assumed", "虧損與費用未揭露；2020 年集團以約 1 兆韓元（6.74 億美元）買下 80%（" + KT7 + "）", "")
inp("bd_own", "現代汽車對 Boston Dynamics 的穿透持股比例（不含起亞、摩比斯、Glovis、鄭義宣的部分）", "%", 0.20, 0.30, 0.45, "Assumed",
    "HMG Global（現代汽車、起亞、摩比斯合資）持有 56.3%，現代汽車在 HMG Global 的比例未找到；SoftBank 的 9.65% 由集團買下、承接主體未揭露（" + KT7 + "）", "基準 30%≈56.3% × 約 55%；區間 20–45%")

sec("F. 實體 AI 分部二：Motional（線 1：美國 Robotaxi 訂單金額 × Motional 份額；美元百萬）")
for y in (2026, 2030, 2035):
    for s in SC:
        inp(f"rtgb_fy{str(y)[2:]}_{s}", f"情境 {s}：美國 Robotaxi 訂單金額（替代口徑）{y}（線 1）", "美元百萬", None, l1(f"RT_GB_{y}", s), None, "Derived",
            f"{L1} {l1ref(f'RT_GB_{y}', s)}（RT_GB_{y}；A＝高滲透、C＝低滲透）", "中間年幾何插值（Derived）；含誘發的傑文斯口徑不用")
for s, v in zip(SC, (0.04, 0.02, 0.005)):
    inp(f"motsh_{s}", f"情境 {s}：Motional 占美國 Robotaxi 訂單金額比例（FY2027 起）", "%", 0.005 if s == "B" else None, v, 0.04 if s == "B" else None, "Assumed",
        "2026 年 12 月初才在拉斯維加斯開始全無人載客、初期車隊小（" + AX11 + "）；線 1 份額頁只列 Waymo、Tesla", "情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else "")
for s, v in zip(SC, (0.40, 0.30, 0.20)):
    inp(f"motcm_{s}", f"情境 {s}：Motional 營收的邊際貢獻率（營收 − 車輛折舊、營運、平台抽成）", "%", 0.20 if s == "B" else None, v, 0.40 if s == "B" else None, "Analogy" if s == "B" else "Assumed",
        f"線 1 2030 年基準：每付費英里價格 {l1('RT_PRICE_2030', 'B'):.2f} 美元、全美加權單位營運成本 {l1('RT_COST_2030', 'B'):.2f} 美元（{L1} 下游取數!D{_L1R['RT_PRICE_2030']}、D{_L1R['RT_COST_2030']}），扣 Uber 抽成後約三成（類比線 1 的營運商平均）",
        "Motional 單位經濟未揭露" if s == "B" else "")
inp("mot_fx26", "Motional 固定營業費用 FY2026（美元百萬；之後每年 +3%）", "美元百萬", 300.0, 450.0, 650.0, "Assumed", "未揭露；2024 年重組裁員後規模縮小（公司檔案與新聞未列金額）", "")
inp("mot_own", "現代汽車對 Motional 的持股比例（不含起亞、摩比斯的部分）", "%", 0.30, 0.45, 0.60, "Assumed", "集團 2024 年起持有多數股權（" + AX11 + "；" + RR24 + "），現代汽車、起亞、摩比斯各自比例未找到", "")
inp("pai_s2c", "實體 AI 分部營收對投入資本比（每增加 1 美元營收需投入 1 ÷ 此值）", "x", 1.0, 1.5, 2.5, "Assumed", "硬體與車隊業務；類比一般製造業 1–2.5", "")
inp("pai_prem", "實體 AI 分部折現率加碼（相對本業 WACC）", "pt", 0.0, 0.03, 0.06, "Assumed", "未上市、尚在虧損的新事業；創投階段報酬要求高於成熟車廠", "")
inp("fx_usd", "韓元兌美元", "KRW/US$", 1250.0, 1334.79, 1450.0, "Verified", YCL + "：KRW=X 2026-11-20 收盤 1,334.79", "低／高為 Assumed；只用於實體 AI 分部換算；隨每週換價更新")
inp("pai_add", "加回：BD 與 Motional 虧損對本業營業利益的影響（每年；十億韓元）", "十億韓元", None, 0.0, 1000.0, "Assumed",
    "兩家是否併入現代汽車合併報表、虧損金額均未揭露；基準不加回（等於本業倍數已扣到一部分實體 AI 虧損，對實體 AI 偏保守）", "高案 1 兆韓元≈BD＋Motional 合計約 7.5 億美元費用全數在合併報表內")

sec("G. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（普通股，2026-11-20 收盤，韓元）", "韓元", None, 255000.0, None, "Verified", YCL + "：005380.KS 2026-11-20 收盤 255,000", "未還原股利。2026-10-26 為 289,000（" + SAS + "）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價股數（普通股＋優先股；扣庫藏股）", "百萬股", None, 261.83, None, "Verified", SAS + "：Shares Outstanding 261.83M", "資料商季度頁 2026-09-30 列 262.01；稀釋證券未取得（資料商基本與稀釋 EPS 相同）")
inp("sh_c", "其中普通股（扣庫藏股）", "百萬股", None, 202.42, None, "Verified", SAB + "：2026-06-30 普通股 202.42 百萬股（同頁 2026-09-30 列 262.01，含優先股）", "原文（事業報告書）未核對")
inp("sh_p", "其中優先股（現代車優、2優B、3優B 合計）", "百萬股", None, "=sh_v-sh_c", None, "Derived", "＝評價股數 − 普通股", "優先股不在收盤檔：報價日未取得")
inp("pref_k", "股權價值分配權重：優先股每股 ÷ 普通股每股", "x", "=(67730-202.42*289)/(261.83-202.42)/289", 1.0, None, "Assumed",
    "基準 1.00：優先股與普通股同享盈餘（優先股另多每股 100 韓元股利），股權價值按股數平分；低案＝市場比價（Derived：資料商市值 67.73 兆扣普通股市值後除以優先股數，2026-10-25）", "低案使普通股每股價值上升；優先股報價不在收盤檔，市場比價只作敏感度")
inp("nc_ind", "車輛＋其他分部淨現金（不含金融子公司的現金與借款）", "十億韓元", 10000.0, 15000.0, 20000.0, "Assumed",
    "未找到：公司 IR 投影片的自動車部門淨現金未取得（查過 stockanalysis 合併資產負債表、Quartr 第三季摘要、IB토마토 2026-11-05、公司第三季新聞稿、Herald Business 2026-10-29；第三季 IR 投影片未找到）；合併現金與短期投資 79,093、總借款 174,329（多屬金融子公司；" + SAB + "）", "承重輸入：每 1 兆韓元約每股 3,800 韓元")
inp("mi_v", "少數股東權益（帳面；2026-09-30）", "十億韓元", None, 12573.396, None, "Verified", SAB, "含金融子公司與現代 Rotem 等的少數股東；依第五批補充以帳面值扣除")
inp("hold_disc", "控股折價（套用於關聯企業持股與實體 AI 持股價值）", "%", 0.0, 0.30, 0.50, "Assumed", "韓國集團持股常見折價三到五成（一般市場經驗，未找到可引用的統計出處；與 physical_ai/hyundai_mobis 模型同一設定）", "低＝不打折；高＝五成")
inp("kia_px", "起亞 000270.KS 股價（2026-11-20 收盤）", "韓元", None, 88200.0, None, "Verified", YC3 + "：000270.KS 88,200", "")
inp("kia_sh", "現代汽車持有起亞普通股（＝持股 35.17% × 已發行約 3.904 億股）", "百萬股", None, "=0.3517*390.4", None, "Derived", ETK,
    "已發行股數取約 3.904 億（頁面只列約 3.9 億）；DART 原文股數未核對（核對者記憶約 137.3 百萬股）")
inp("kia_dps", "起亞每股現金股利（FY2025 實際值，之後每年沿用）", "韓元", 5000.0, 6800.0, 8000.0, "Verified", ETD, "只用於收支關卡的股利收入；低／高為 Assumed")
inp("rf", "無風險利率（南韓 10 年期公債）", "%", None, 0.0383, None, "Verified", KTB, "2026-11-23 值，距股價日 1 個交易日")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "南韓國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "Damodaran 南韓（Aa2）約 0.5–0.7%（本輪未回原文核對：不作 Verified）", "")
inp("beta", "β（現代汽車與同業 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*1.74+0.33,0.67*MEDIAN(1.36,0.61)+0.33)", "=E{r}+0.3", "Derived",
    SAS + "：β（5 年）1.74；同業：" + NXB + " In 頁所引資料商 5 年 β（2026-11-13）現代摩比斯 1.36、電裝 0.61", "Blume 0.67β＋0.33；兩來源＝自身（1.50）與同業中位數（0.99）；敏感度 ±0.3（Assumed）")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年；DCF 對照用）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("dps_tgt", "12 個月內每股股利（最近一次已發放年度：FY2025 每股 10,000 韓元）", "韓元", None, 10000.0, None, "Verified", SAI + "；每季 2,500（" + HQ3 + "）", "只用於 DCF 對照推到 12 個月後的股利扣除")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec(f"H. 同業倍數（同一估值日 {PXD}；收盤檔報價；已有本專案個股模型者，分母用該模型情境 B 的 FY2027 EPS）")
inp("pe_mob", "前瞻 P/E：現代摩比斯 012330.KS（分母＝摩比斯模型情境 B FY2027 EPS 42,629 韓元）", "x", None, "=323000/42629", None, "Derived",
    MOB + "：情境 B FY2027 EPS 42,629 韓元；" + YCL + "（012330.KS 323,000）", "同集團零件廠；K-IFRS", OWN)
inp("pe_den", "前瞻 P/E：電裝 6902.T（日系 Tier 1；資料商 NTM，換算到 2026-11-20）", "x", None, "=11.58*1900/1872", None, "Derived",
    NXB + " In 頁 pe_denso 列（資料商頁面 2026-10-20：前瞻 11.58、頁面價 1,872 日圓）；" + YCL + "：6902.T 1,900", "本專案電裝模型另有 EPS，此列只作對照未更新；日本 IFRS", DV)
inp("pe_toy", "前瞻 P/E：豐田 7203.T（FY2027＝2027-03 決算；資料商平均 EPS 311.58 日圓）", "x", None, "=3312/311.58", None, "Derived", SFT + "；" + YC3 + "：7203.T 3,312", "EPS 為 2026-05 的舊共識（逾期，未更新）；日本會計準則／IFRS", DV)
inp("pe_gm", "前瞻 P/E：GM（FY2026 調整後 EPS 13.36 美元；FY2027 未取得）", "x", None, "=78.71/13.36", None, "Derived", SFG + "；" + YC3 + "：GM 78.71", "年度為 FY2026（非 FY2027），口徑為調整後 EPS；US GAAP", DV)
inp("pe_ford", "前瞻 P/E：福特 F（FY2026 調整後 EPS 1.84 美元；FY2027 未取得）", "x", None, "=11.17/1.84", None, "Derived", SFF + "；" + YC3 + "：F 11.17", "年度為 FY2026（非 FY2027），口徑為調整後 EPS；US GAAP", DV)
inp("pe_med", "對照：同業前瞻 P/E 中位數（摩比斯、電裝、豐田、GM、福特 5 家；只作對照，不進模型）", "x", None, "=MEDIAN(pe_mob,pe_den,pe_toy,pe_gm,pe_ford)", None, "Derived",
    "v0.1 曾以此 P/E 乘本業稅後營業利益當企業價值，又另加本業淨現金，口徑不一致（v0.1.1 改用 EV／稅後營業利益）；豐田、GM、福特的 P/E 含自家汽車金融，只作對照", "只作對照，不進模型")
inp("ev_mob", "EV／稅後營業利益：現代摩比斯（摩比斯模型 FY2027 情境 B；EV＝市值 − 淨現金＋少數股東權益 − 現代汽車持股（市值 × 70%））", "x", None,
    "=(323000*84.5227829/1000-(12380.64-2616.872-854.648-1600)+48.419-45.782023*255000/1000*(1-0.3))/(3664.632*(1-0.28))", None, "Derived",
    MOB + "；physical_ai/hyundai_mobis/dist 成品 （v0.2）In 頁 px、sh_v（84.52 百萬股）、cash_v、debt_v、lease_v、app_amt（反對分割股東的股份收購請求 1,600，已自淨現金扣除並註銷股數）、mi_v、hmc_sh、hmc_px、hold_disc、tax_w 與 PL 頁情境 B FY2027 營業利益 3,664.6", f"持有的現代汽車股不打折時為 {ev_mob(1.0):.2f} 倍（{PXD} 收盤；只作對照）", OWN)
inp("ev_den", "EV／稅後營業利益：電裝（電裝模型 FY2027 情境 B；EV＝市值 − 淨現金與投資（每股 429.37 日圓））", "x", None,
    "=(1900*2511.041091/1000-429.3678*2511.041091/1000)/(547.539*(1-0.26))", None, "Derived",
    "physical_ai/denso/dist 現行成品：In 頁 px 1,900、sh_v 2,511.04、tax_w 26%；Val 頁淨現金與投資每股 429.37；PL 頁情境 B FY2027 營業利益 547.5（十億日圓）", "", OWN)
inp("evx_med", "本業同業 EV／稅後營業利益中位數（摩比斯、電裝、起亞 3 家）", "x", "=MIN(ev_mob,ev_den,ev_kia)", "=MEDIAN(ev_mob,ev_den,ev_kia)", "=MAX(ev_mob,ev_den,ev_kia)", "Derived",
    f"只有 3 家，證據薄、區間寬（{EV_RNG}）；中位數落在摩比斯，兩家零件廠高於唯一的整車同業起亞；豐田、GM、福特的 EV 需拆汽車金融，未做", "情境 A／B／C 取高／中位數／低")
for s, k in (("A", "MAX"), ("B", "MEDIAN"), ("C", "MIN")):
    inp(f"peauto_{s}", f"情境 {s}：本業採用的 EV／稅後營業利益（倍數區間的{ {'A': '高', 'B': '中', 'C': '低'}[s] }）", "x",
        "=MIN(ev_mob,ev_den,ev_kia)" if s == "B" else None, "=evx_med*rel_k" if s == "B" else f"={k}(ev_mob,ev_den,ev_kia)*rel_k", "=MAX(ev_mob,ev_den,ev_kia)" if s == "B" else None, "Derived",
        "第五批補充第 2 節：三情境用倍數區間的低、中、高；× 相對倍數係數", "情境 B 的敏感度低／高＝情境 C／A 值")
for s, v in zip(SC, (8.0, 6.5, 5.0)):
    inp(f"pefin_{s}", f"情境 {s}：金融分部採用的 P/E（作用於金融分部稅後營業利益）", "x", 5.0 if s == "B" else None, v, 8.0 if s == "B" else None, "Assumed",
        "車廠金融子公司同業（Ally Financial 等）不在收盤檔：報價日未取得；以銀行與消費金融常見 5–8 倍設定", "情境 B 的敏感度低／高＝情境 C／A 值")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "本專案統一口徑：缺同期的自身與同業歷史相對倍數時取 1.00（第五批補充第 4 節）", "1.00（未調整：缺同期歷史倍數）；列為承重輸入")
inp("pe_self", "現代汽車現行前瞻 P/E（資料商 NTM，換算至 2026-11-20）", "x", None, "=8.47*255000/289000", None, "Derived",
    SAS + "：前瞻 8.47、股價 289,000（2026-10-25）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（資料商彙整 32 家；2026-10-25）", "韓元", None, 603941.53, None, "Interested-party", SAS, "只作對照，不進模型", SS)
inp("gd_opm26", "公司目標：FY2026 合併營業利益率（區間中點；5.5–6.5%）", "%", None, 0.06, None, "Interested-party", HQ3, "只作 Recon 對照，不進公式", CO)
inp("gd_fcf26", "公司指引：FY2026 金融以外自由現金流（區間中點；−1.5～+0.5 兆）", "十億韓元", None, -500.0, None, "Interested-party", QR3 + "；" + NT3, "只作 Recon 對照，不進公式", CO)
inp("gd_opm30", "公司目標：2030 年合併營業利益率（9% 以上）", "%", None, 0.09, None, "Interested-party", QR3, "只作 Recon 對照，不進公式", CO)

inp("ev_kia", "EV／稅後營業利益：起亞（EV＝市值 − 淨現金；過去四季營業利益 ×（1 − 稅率））", "x", None, "=(kia_px*388.66/1000-21290)/((8140+1818.3-1818.3/1.243)*(1-tax_w))", None, "Derived", SAK + "；第三季 1.8183 兆、年增 24.3%：Money Today〔2026-10-30〕https://www.mt.co.kr/en/industry/2026/10/30/2026103014204495290",
    "唯一與本公司同樣造整車、同樣受美國關稅影響、且汽車金融不併表的同業（合併借款只有 2.25 兆）。分母是過去四季（統計頁 8.14 兆早於第三季公告，加今年第三季、減去年第三季後約 8.50 兆），所以乘本公司目標時點的過去四季（FY2027）；淨現金 21.29 兆仍是統計頁較早一季的數字；未扣起亞持有的摩比斯等股權，扣掉後倍數更低", DV)
inp("bd_tx", "Boston Dynamics 企業價值：整家的交易隱含價值（集團向 SoftBank 買下 9.65%，約 5,000 億韓元）", "十億韓元", 0.0, "=500/0.0965", 100000.0, "Derived", KT7,
    "公司自己的交易價（Interested-party：買方是集團，且可能是事先約定的賣回權價格，不是公開競價）。低案 0＝v0.1.1 做法；高案 100 兆＝券商估值上限。情境 A、B 取本值與分部 DCF 的較高者，情境 C 不計", CO)

inp("pe_kia", "前瞻 P/E：起亞（資料商 NTM，換算到最新收盤）", "x", None, "=5.58*kia_px/106900", None, "Derived", SAK, "只作對照，不進模型；金融不併表", DV)


def fam_list():
    keys = [r[0] for r in ROWS if r[0] != "sec"]; out = []
    for k in keys:
        if k.endswith("_A") and k[:-2] + "_B" in keys and k[:-2] + "_C" in keys and not k.startswith("w_"):
            lab = next(r[1] for r in ROWS if r[0] == k).split("：", 1)[1]
            out.append((k[:-2], lab))
    return out
FAMS = fam_list()

KEYS = ["c_veh", "c_fin", "c_oth", "rev", "chk", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "op_ind", "op_fin", "indm", "finm", "rev_ind",
        "nonop", "eqi", "oth", "pbt", "tax", "ni", "nim", "mi", "nic", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "kdiv", "div", "fcfad"]
LAB = ["車輛分部營收", "金融分部營收", "其他分部營收", "營收（合併）", "檢查：分部合計 − 合併營收（應為 0）",
       "營收年增率", "營業成本", "毛利", "毛利率", "營業費用（銷管＋研發）", "營業利益", "營業利益率", "其中：車輛＋其他分部營業利益", "其中：金融分部營業利益",
       "參考：車輛＋其他分部營業利益率", "參考：金融分部營業利益率", "參考：車輛＋其他分部營收",
       "業外收支淨額", "其中：權益法損益（主要為起亞持股）", "其中：其他業外收支",
       "稅前利益", "所得稅", "稅後淨利", "淨利率", "其中：少數股東損益", "歸屬母公司淨利", "平均股數（百萬股；普通股＋優先股）", "EPS（基本，韓元；歸屬母公司 ÷ 普通股＋優先股）", "淨利年增率",
       "車輛＋其他：折舊攤銷", "車輛＋其他：資本支出", "車輛＋其他：營運資金增加", "車輛＋其他 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "＋收到起亞現金股利（持股 × 起亞每股股利）", "股利（前一年歸屬母公司淨利 × 支付率；FY2026 為 FY2025 每股股利 × 股數）",
       "自由現金流＋起亞股利 − 股利（收支關卡用）"]

NA = "未取得"
S1 = "資料商損益表（網址見 Sources 頁）"
HR = [("h_rev", "營收", 162663.579, 175231.153, 186254.472, "Verified", S1 + "；公司公告 FY2025 186 兆 2,545 億韓元（媒體轉述）"),
      ("h_cogs", "營業成本", 129179.183, 139481.946, 152037.636, "Verified", S1),
      ("h_gp", "毛利", 33484.396, 35749.207, 34216.836, "Verified", S1),
      ("h_opex", "營業費用（銷管＋研發）", "=16194.050+2163.445", "=19136.134+2373.481", "=20031.176+2717.809", "Verified", S1 + "（銷管與研發相加）"),
      ("h_op", "營業利益", 15126.901, 14239.592, 11467.851, "Verified", S1 + "；公司公告 FY2025 11 兆 4,679 億韓元（媒體轉述）"),
      ("h_eqi", "權益法損益", 2470.933, 3114.032, 2510.127, "Verified", S1),
      ("h_nonop", "業外收支淨額（＝稅前利益 − 營業利益）", "=B{h_pbt}-B{h_op}", "=C{h_pbt}-C{h_op}", "=D{h_pbt}-D{h_op}", "Derived", "含權益法損益、利息、匯兌、資產處分"),
      ("h_pbt", "稅前利益", 17618.662, 17781.436, 13841.903, "Verified", S1),
      ("h_ni", "稅後淨利（含少數股東）", "=11961.717+310.584", "=12526.691+703.217", "=9445.987+918.788", "Derived", S1 + "：歸屬母公司淨利＋少數股東損益"),
      ("h_tax", "所得稅（＝稅前 − 稅後淨利）", "=B{h_pbt}-B{h_ni}", "=C{h_pbt}-C{h_ni}", "=D{h_pbt}-D{h_ni}", "Derived", "資料商所得稅列 FY2023 4,626.6、FY2024 4,232.4 與「稅前 − 稅後」差 719.7、319.1（可能含停業單位或資料商分類），本列取差額使損益表自洽"),
      ("h_mi", "少數股東損益", 310.584, 703.217, 918.788, "Verified", S1),
      ("h_nic", "歸屬母公司淨利", 11961.717, 12526.691, 9445.987, "Verified", S1),
      ("h_eps", "基本 EPS（韓元；資料商以普通股＋優先股計）", 45671.72, 47567.31, 36225.31, "Verified", S1),
      ("h_sh", "加權平均股數（百萬股；＝歸屬母公司淨利 ÷ EPS）", "=B{h_nic}/B{h_eps}*1000", "=C{h_nic}/C{h_eps}*1000", "=D{h_nic}/D{h_eps}*1000", "Derived", "資料商顯示 262、263、261（四捨五入）"),
      ("h_dps", "每股股利（普通股，韓元）", 11400.0, 12000.0, 10000.0, "Verified", S1),
      ("h_s_veh", "分部營收：車輛", NA, NA, NA, "Derived", "未取得：年度分部營收（事業報告書與 IR 投影片）本輪未取得；2025 年第四季只有年增率（車輛 +2.4%、金融 −9.2%；finance-scope 2026-02-03 報導，網址見 Sources 頁）"),
      ("h_s_fin", "分部營收：金融", NA, NA, NA, "Derived", "未取得（同上）"),
      ("h_s_oth", "分部營收：其他", NA, NA, NA, "Derived", "未取得（同上）")]
QNOTE = ("註：官方報告分部為車輛、金融、其他。本輪只取得 2026 年第一季的車輛與金融分部營收與金融分部營業利益（媒體轉述公司公告）；其他分部為合併營收減兩分部的殘差（Derived）。"
         "FY2023–25 與 2026 年第二、三季的分部值未取得（事業報告書、季報與 IR 投影片未查到；券商報告 PDF 無法讀取）。FY2026 起的分部營收以第一季占比分配全年合併營收（Derived），之後依各分部成長率推估")


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額十億韓元、股數百萬股、EPS 與股價韓元；實體 AI 分部以美元百萬計"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」或「未找到」"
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
        s1, s2 = [x.replace("未取得", "未找到") if isinstance(x, str) and "http" in x else x for x in (s1, s2)]   # HTML「未取得」清單只列不含網址的格
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAMS:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；十億韓元；K-IFRS 合併）。主來源為資料商轉載的法定財報；DART 事業報告書原文未逐項核對。公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    HRW = {k: i for i, (k, *_) in enumerate(HR, 3)}
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            if isinstance(v, str) and v.startswith("="): v = v.format(**HRW)
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    H.column_dimensions["A"].width = 52

    # ---------------- Q（官方分部） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（車輛、金融、其他）營收與營業利益（十億韓元）。本輪只取得 2026 年第一季；分部對帳：分部營收合計 − 合併營收（其他分部為殘差，應為 0）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "Q1'26", "標記", "來源", "來源誘因"])
    rows_q = [("車輛分部營收", "=h_s_veh_23", "=h_s_veh_24", "=h_s_veh_25", "=q1_veh", "Verified"),
              ("金融分部營收", "=h_s_fin_23", "=h_s_fin_24", "=h_s_fin_25", "=q1_fin", "Verified"),
              ("其他分部營收（＝合併 − 車輛 − 金融）", "=h_s_oth_23", "=h_s_oth_24", "=h_s_oth_25", "=q1_rev-q1_veh-q1_fin", "Derived")]
    for i, (lab, *vals, tag) in enumerate(rows_q, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate(vals): Q.cell(i, 2 + j, v)
        Q.cell(i, 6, tag); Q.cell(i, 7, "2026 年第一季：公司業績公告（媒體轉述；網址見 Sources 頁）；FY2023–25 未取得"); Q.cell(i, 8, "發行公司（立場：自家財報）")
    Q.cell(6, 1, "分部營收合計")
    Q.cell(7, 1, "合併營收")
    Q.cell(8, 1, "檢查：分部營收合計 − 合併營收（應為 0）")
    for L, hk in zip("BCDE", ("_23", "_24", "_25", None)):
        Q[f"{L}6"] = f'=IF(ISNUMBER({L}3),{L}3+{L}4+{L}5,"未取得")'
        Q[f"{L}7"] = f"=h_rev{hk}" if hk else "=q1_rev"
        Q[f"{L}8"] = f'=IF(ISNUMBER({L}6),ROUND({L}6-{L}7,6),"未取得")'
    Q.cell(7, 6, "Verified"); Q.cell(7, 7, "資料商損益表"); Q.cell(7, 8, "發行公司（立場：自家財報）")
    Q.cell(9, 1, "金融分部營業利益"); Q["B9"] = "未取得"; Q["C9"] = "未取得"; Q["D9"] = "未取得"; Q["E9"] = "=q1_finop"; Q.cell(9, 6, "Verified")
    Q.cell(10, 1, "合併營業利益"); Q["B10"] = "=h_op_23"; Q["C10"] = "=h_op_24"; Q["D10"] = "=h_op_25"; Q["E10"] = 2514.686; Q["E10"].font = BLUE; Q.cell(10, 6, "Verified")
    Q.cell(11, 1, "車輛＋其他分部營業利益（＝合併 − 金融）"); Q["E11"] = "=E10-E9"; Q.cell(11, 6, "Derived")
    Q.cell(12, 1, "金融分部營業利益率"); Q["E12"] = "=E9/E4"
    Q.cell(13, 1, "車輛＋其他分部營業利益率"); Q["E13"] = "=E11/(E3+E5)"
    Q.cell(14, 1, "合併營業利益率"); Q["B14"] = "=B10/B7"; Q["C14"] = "=C10/C7"; Q["D14"] = "=D10/D7"; Q["E14"] = "=E10/E7"
    Q.cell(15, 1, "金融分部占合併營收"); Q["E15"] = "=E4/E7"
    for L in "BCDE":
        for rr_ in range(12, 16): Q[f"{L}{rr_}"].number_format = "0.0%"
    for rr_ in range(12, 16): Q.cell(rr_, 6, "Derived")
    for rr_ in (9, 11, 12, 13, 15):
        for L in "BCD":
            if Q[f"{L}{rr_}"].value is None: Q[f"{L}{rr_}"] = "未取得"
    Q.cell(16, 1, QNOTE)
    Q.column_dimensions["A"].width = 50
    dn("sh_q1_veh", "Q!$E$3"); dn("sh_q1_fin", "Q!$E$4"); dn("sh_q1_oth", "Q!$E$5")

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：三個官方分部營收 → 標準損益表（K-IFRS 合併）→ 車輛＋其他分部現金流（十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）"
    PR = {}
    rr = 3
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("gr", f"={cell('rev')}/{prev('rev')}-1" if y > 2023 else '="未取得"')
            w("nig", f"=IF({prev('nic')}>0,{cell('nic')}/{prev('nic')}-1,\"N/M（前一年為虧損）\")" if y > 2023 else '="未取得"')
            w("oth", f"={cell('nonop')}-{cell('eqi')}")
            if y <= 2025:
                yy = str(y)[2:]
                for k in ("veh", "fin", "oth"): w(f"c_{k}", f"=h_s_{k}_{yy}")
                w("chk", '="未取得"')
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("nonop", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("ni", "ni"),
                              ("sh", "sh"), ("eqi", "eqi"), ("mi", "mi"), ("nic", "nic"), ("eps", "eps")):
                    w(k, f"=h_{hk}_{yy}")
                for k in ("op_ind", "op_fin", "indm", "finm", "rev_ind", "da", "cx", "dwc", "fcff", "kdiv", "div", "fcfad"): w(k, '="未取得"')
                continue
            w("chk", f"=ROUND({cell('c_veh')}+{cell('c_fin')}+{cell('c_oth')}-{cell('rev')},6)")
            w("rev_ind", f"={cell('c_veh')}+{cell('c_oth')}")
            w("indm", f"={cell('op_ind')}/{cell('rev_ind')}"); w("finm", f"={cell('op_fin')}/{cell('c_fin')}")
            w("eps", f"={cell('nic')}/{cell('sh')}*1000"); w("sh", "=sh_v")
            w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
            w("pbt", f"={cell('op')}+{cell('nonop')}")
            if y == 2026:
                w("rev", f"=act_9m_rev+q4b_rev*(1+gq4_{s})")
                for k in ("veh", "fin", "oth"): w(f"c_{k}", f"={cell('rev')}*sh_q1_{k}/q1_rev")
                w("op", f"=act_9m_op+q4op_{s}"); w("op_fin", "=q1_finop*4"); w("op_ind", f"={cell('op')}-{cell('op_fin')}")
                w("nonop", "=act_9m_pbt-act_9m_op+nonop_q4"); w("eqi", "=act_9m_eqi+eqi_q4")
                w("tax", f"=act_9m_tax+({cell('pbt')}-act_9m_pbt)*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("nic", f"=act_9m_nic+({cell('ni')}-(act_9m_pbt-act_9m_tax))*(1-mi_r)"); w("mi", f"={cell('ni')}-{cell('nic')}")
                w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("dwc", f"=fc_wc*({cell('rev_ind')}-(h_rev_25*(1-sh_q1_fin/q1_rev)))")
                w("div", "=h_dps_25*sh_v/1000")
            else:
                gk = "gnx" if y == 2027 else "glt"
                for k in ("veh", "fin", "oth"): w(f"c_{k}", f"={prev('c_' + k)}*(1+{gk}_{k}_{s})")
                w("rev", f"={cell('c_veh')}+{cell('c_fin')}+{cell('c_oth')}")
                im = f"indm27_{s}" if y == 2027 else f"indm28_{s}"
                w("op_ind", f"={cell('rev_ind')}*{im}"); w("op_fin", f"={cell('c_fin')}*finm_{s}"); w("op", f"={cell('op_ind')}+{cell('op_fin')}")
                w("eqi", f"=eqi_{s}"); w("nonop", f"=eqi_{s}+oth_run")
                w("tax", f"={cell('pbt')}*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}"); w("mi", f"={cell('ni')}*mi_r"); w("nic", f"={cell('ni')}-{cell('mi')}")
                w("da", f"=fc_da*{cell('rev_ind')}"); w("cx", f"={'cx_near' if y <= 2028 else 'cx_long'}*{cell('rev_ind')}")
                w("dwc", f"=fc_wc*({cell('rev_ind')}-{prev('rev_ind')})"); w("div", f"=payout*{prev('nic')}")
            w("fcff", f"={cell('op_ind')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("kdiv", "=kia_sh*kia_dps/1000"); w("fcfad", f"={cell('fcff')}+{cell('kdiv')}-{cell('div')}")
        P.cell(R["c_veh"], 2, "FY2023–25 未取得；FY2026＝全年合併營收 × 2026 年第一季分部占比；FY2027 起 ×(1＋分部年增)")
        P.cell(R["op"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起＝車輛＋其他營收 × 利益率＋金融營收 × 利益率")
        P.cell(R["op_fin"], 2, "FY2026＝2026 年第一季金融營業利益 × 4（Derived，只作拆分）")
        P.cell(R["gp"], 2, "FY2026 起＝營業利益＋營業費用（營業費用率 × 營收）；毛利率為推導值，不是輸入")
        P.cell(R["nonop"], 2, "權益法損益、利息、匯兌等；歷史＝稅前利益 − 營業利益；FY2027 起＝權益法損益＋其他業外")
        P.cell(R["eqi"], 2, "主要為起亞持股（約三分之一）；FY2026 第四季為顯示用假設")
        P.cell(R["fcff"], 2, "只算車輛＋其他（金融分部不計 FCFF）；NOPAT＝車輛＋其他營業利益 ×(1 − 稅率)")
        P.cell(R["div"], 2, "只計現金股利；庫藏股買回未建模")
        P.cell(R["kdiv"], 2, "起亞採權益法，股利是集團實收現金；FY2026 為 FY2025 股利 6,800 韓元（2026-04 發放）；金融子公司上繳股利未找到、未計")
        for k in ("gr", "gm", "opm", "nim", "nig", "indm", "finm"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "nic", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = ("DCF — 第一部分：實體 AI 分部（Boston Dynamics、Motional）自己的 DCF（美元百萬；FY2027–FY2035 明確期，線 4 與線 1 有 2035 年錨點，期中慣例；終值＝NOPAT(FY2036) ×(1 − g ÷ RONIC) ÷ (r − g)，各公司企業價值下限 0）。"
               "第二部分：本業（車輛＋其他）FCFF DCF，只作對照，不進加權目標價")
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "本業 WACC（車輛＋其他淨現金，不計負債；＝ke＋調整）"; D["B4"] = "=ke+wacc_adj"; dn("wacc", "DCF!$B$4")
    D["A5"] = "實體 AI 分部折現率 r（本業 WACC＋加碼）"; D["B5"] = "=wacc+pai_prem"; dn("r_pai", "DCF!$B$5")
    D["A6"] = "永續成長率 g＝MIN(永續成長率上限, 無風險利率)"; D["B6"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$6")
    D["A7"] = "RONIC（本業）"; D["B7"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$7")
    D["A8"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B8"] = "=ROUND(rf+beta*(erp+crp)+wacc_adj-wacc,9)"
    for rr_ in range(3, 8): D[f"B{rr_}"].number_format = "0.00%"
    DR = {}; rr = 10
    PLAB = ["全球人形出貨（台）", "Atlas 出貨（台）", "全尺寸人形售價（美元/台）", "BD 營收：Atlas", "BD 營收：其他（Spot、Stretch 等）", "BD 營收合計", "BD 毛利", "BD 固定營業費用",
            "BD EBIT", "BD NOPAT（虧損年度不認列稅盾）", "BD 再投資（營收增量 ÷ 營收對投入資本比）", "BD FCFF",
            "美國 Robotaxi 訂單金額（線 1）", "Motional 營收", "Motional 邊際貢獻", "Motional 固定營業費用", "Motional EBIT", "Motional NOPAT", "Motional 再投資", "Motional FCFF",
            "實體 AI 營收合計（美元百萬）", "實體 AI EBIT 合計", "折現年數（期中）", "折現因子", "BD FCFF 現值", "Motional FCFF 現值"]
    PK = ["ship", "units", "hpx", "bd_atl", "bd_oth", "bd_rev", "bd_gp", "bd_opx", "bd_ebit", "bd_nop", "bd_re", "bd_fcff",
          "gb", "mot_rev", "mot_cm", "mot_opx", "mot_ebit", "mot_nop", "mot_re", "mot_fcff", "pai_rev", "pai_ebit", "dt", "df", "bd_pv", "mot_pv"]
    for s in SC:
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）：實體 AI 分部（美元百萬，另註者除外）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in PYRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(PK)}
        for i, l in enumerate(PLAB): D.cell(b + i, 1, l)
        for y in PYRS:
            c = PCOL[y]; p = PCOL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): D[cell(k)] = f
            yy = str(y)[2:]
            w("ship", f"=ship_fy{yy}_{s}" if y >= 2027 else l4("SHIP_2026", s))
            if y == 2026: D[cell("ship")].font = BLUE
            w("units", 0 if y == 2026 else f"={cell('ship')}*bdsh_{s}*" + ("bd_ramp27" if y == 2027 else "1"))
            hp = {2027: f"=hpx_fy28_{s}^1.5/hpx_fy30_{s}^0.5", 2028: f"=hpx_fy28_{s}", 2029: f"=(hpx_fy28_{s}*hpx_fy30_{s})^0.5", 2030: f"=hpx_fy30_{s}"}
            w("hpx", hp.get(y, f"=hpx_fy30_{s}*(hpx_fy35_{s}/hpx_fy30_{s})^(({y}-2030)/5)") if y >= 2027 else l4("HUM_PRICE_2026", "B"))
            w("bd_atl", f"={cell('units')}*{cell('hpx')}/1000000")
            w("bd_oth", f"=bd_oth26*(1+bd_og)^({y}-2026)")
            w("bd_rev", f"={cell('bd_atl')}+{cell('bd_oth')}")
            w("bd_gp", f"={cell('bd_rev')}*bdgm_{s}"); w("bd_opx", f"=bd_fx26*1.05^({y}-2026)"); w("bd_ebit", f"={cell('bd_gp')}-{cell('bd_opx')}")
            w("bd_nop", f"={cell('bd_ebit')}-MAX(0,{cell('bd_ebit')})*tax_w")
            gbv = {2026: f"=rtgb_fy26_{s}", 2030: f"=rtgb_fy30_{s}", 2035: f"=rtgb_fy35_{s}"}
            if y in gbv: w("gb", gbv[y])
            elif y < 2030: w("gb", f"=rtgb_fy26_{s}*(rtgb_fy30_{s}/rtgb_fy26_{s})^(({y}-2026)/4)")
            else: w("gb", f"=rtgb_fy30_{s}*(rtgb_fy35_{s}/rtgb_fy30_{s})^(({y}-2030)/5)")
            w("mot_rev", 0 if y == 2026 else f"={cell('gb')}*motsh_{s}")
            w("mot_cm", f"={cell('mot_rev')}*motcm_{s}"); w("mot_opx", f"=mot_fx26*1.03^({y}-2026)"); w("mot_ebit", f"={cell('mot_cm')}-{cell('mot_opx')}")
            w("mot_nop", f"={cell('mot_ebit')}-MAX(0,{cell('mot_ebit')})*tax_w")
            w("pai_rev", f"={cell('bd_rev')}+{cell('mot_rev')}"); w("pai_ebit", f"={cell('bd_ebit')}+{cell('mot_ebit')}")
            if y == 2026:
                for k in ("bd_re", "bd_fcff", "mot_re", "mot_fcff", "dt", "df", "bd_pv", "mot_pv"): w(k, '="—"')
                continue
            w("bd_re", f"=MAX(0,{cell('bd_rev')}-{prev('bd_rev')})/pai_s2c"); w("bd_fcff", f"={cell('bd_nop')}-{cell('bd_re')}")
            w("mot_re", f"=MAX(0,{cell('mot_rev')}-{prev('mot_rev')})/pai_s2c"); w("mot_fcff", f"={cell('mot_nop')}-{cell('mot_re')}")
            w("dt", y - 2026 - 0.5); w("df", f"=1/(1+r_pai)^{cell('dt')}")
            w("bd_pv", f"={cell('bd_fcff')}*{cell('df')}"); w("mot_pv", f"={cell('mot_fcff')}*{cell('df')}")
        t = b + len(PK) + 1
        T = {k: t + i for i, k in enumerate(("bd_pvx", "bd_tv", "bd_pvtv", "bd_ev", "mot_pvx", "mot_tv", "mot_pvtv", "mot_ev", "val_usd", "val_krw", "tvs", "chk"))}
        K = PCOL[2035]
        items = [("BD 明確期現值合計", f"=SUM(C{R['bd_pv']}:{K}{R['bd_pv']})"),
                 ("BD 終值（FY2035 年底）＝NOPAT(FY2035)×(1＋g)×(1 − g ÷ r)÷(r − g)", f"={K}{R['bd_nop']}*(1+g_tv)*(1-g_tv/r_pai)/(r_pai-g_tv)"),
                 ("BD 終值現值", f"=B{T['bd_tv']}/(1+r_pai)^9"),
                 ("BD 企業價值（100%；下限 0）", f"=MAX(0,B{T['bd_pvx']}+B{T['bd_pvtv']})"),
                 ("Motional 明確期現值合計", f"=SUM(C{R['mot_pv']}:{K}{R['mot_pv']})"),
                 ("Motional 終值（FY2035 年底）", f"={K}{R['mot_nop']}*(1+g_tv)*(1-g_tv/r_pai)/(r_pai-g_tv)"),
                 ("Motional 終值現值", f"=B{T['mot_tv']}/(1+r_pai)^9"),
                 ("Motional 企業價值（100%；下限 0）", f"=MAX(0,B{T['mot_pvx']}+B{T['mot_pvtv']})"),
                 ("現代汽車持有部分（美元百萬）＝BD × 持股＋Motional × 持股", f"=B{T['bd_ev']}*bd_own+B{T['mot_ev']}*mot_own"),
                 ("現代汽車持有部分（十億韓元；控股折價前）", f"=B{T['val_usd']}*fx_usd/1000"),
                 ("終值占 BD＋Motional 企業價值（下限前）", f"=IF(B{T['bd_pvx']}+B{T['bd_pvtv']}+B{T['mot_pvx']}+B{T['mot_pvtv']}<>0,(B{T['bd_pvtv']}+B{T['mot_pvtv']})/(B{T['bd_pvx']}+B{T['bd_pvtv']}+B{T['mot_pvx']}+B{T['mot_pvtv']}),\"N/M\")"),
                 ("檢查：BD 營收合計 − Atlas − 其他（FY2030，應為 0）", f"=ROUND({PCOL[2030]}{R['bd_rev']}-{PCOL[2030]}{R['bd_atl']}-{PCOL[2030]}{R['bd_oth']},9)")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(R, **{k: v for k, v in T.items()})
        dn(f"paival_{s}", f"DCF!$B${T['val_krw']}")
        rr = t + len(items) + 2
    # 第二部分：本業 FCFF DCF（對照）
    D.cell(rr, 1, "第二部分：本業（車輛＋其他）FCFF DCF（十億韓元；只作對照，不進加權目標價）").font = BOLD; rr += 1
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（車輛＋其他營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op_ind']}"; D[f"{c}{b+1}"] = f"={c}{b}-MAX(0,{c}{b})*tax_w"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        T = {k: t + i for i, k in enumerate(("pvx", "tv", "pvtv", "ev", "oth", "eq", "ps", "v12", "tvs"))}
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("終值（FY2032 年底）＝NOPAT(FY2032)×(1＋g)×(1 − g ÷ RONIC)÷(WACC − g)", f"=G{b+1}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{T['tv']}/(1+wacc)^6"),
                 ("本業企業價值 EV", f"=B{T['pvx']}+B{T['pvtv']}"),
                 ("＋金融、起亞持股、實體 AI、淨現金 − 少數股東權益（取自 Val 頁同情境）", f"=Val!{'BCD'[SC.index(s)]}{{VOTH}}"),
                 ("股權價值", f"=B{T['ev']}+B{T['oth']}"),
                 ("每股價值（評價日，韓元；普通股＋優先股平分）", f"=MAX(0,B{T['eq']})/(sh_c+pref_k*sh_p)*1000"),
                 ("DCF 對照：推到 12 個月後（×(1＋ke)^t − 12 個月內股利）", f"=B{T['ps']}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占本業 EV", f"=IF(B{T['ev']}>0,B{T['pvtv']}/B{T['ev']},\"N/M\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s].update(dcf_ev=T["ev"], dcf_v12=T["v12"], dcf_oth=T["oth"], dcf_tvs=T["tvs"], dcf_chk=b + 6, dcf_ps=T["ps"])
        dn(f"dcfx_{s}", f"DCF!$B${T['v12']}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 64

    # ---------------- Val（分部加總） ----------------
    V = wb.create_sheet("Val")
    V["A1"] = ("Val — 目標價＝分部加總（第五批補充第 2 節）：本業（車輛＋其他）稅後營業利益 × 本業同業 EV／稅後營業利益（得本業企業價值，故另加本業淨現金）；金融分部稅後營業利益 × 金融 P/E；起亞持股＝持股 × " + PXD + " 收盤 ×(1 − 控股折價)；"
               "實體 AI（BD、Motional）＝自己的 DCF 與 Boston Dynamics 交易隱含價值取高 × 現代汽車持股 ×(1 − 控股折價)，情境 C 不計交易價；＋車輛＋其他淨現金 − 少數股東權益（帳面）。本業與金融用 FY2028 盈餘（取到起亞過去四季倍數的情境，本業用 FY2027；目標時點之後 12 個月；同業倍數＝現價對未來 12 個月盈餘，兩邊都是往後一年）。三情境 25／50／25；"
               "評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）")
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note="", wt=True):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        if wt: V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    g28 = lambda s, k: f"PL!H{PR[s][k]}"
    r_ind = vrow("本業（車輛＋其他）價值：（FY2028 營業利益，取到起亞倍數時為 FY2027，＋實體 AI 虧損加回）×(1 − 稅率)× 本業 EV／稅後營業利益", [f"=(IF(ABS(peauto_{s}-ev_kia*rel_k)<0.000001,PL!G{PR[s]['op_ind']},{g28(s, 'op_ind')})+pai_add)*(1-tax_w)*peauto_{s}" for s in SC], "本業企業價值；倍數區間低／中／高對應 C／B／A（起亞、摩比斯、電裝）。摩比斯、電裝是前瞻倍數，乘 FY2028；取到起亞時倍數分母是過去四季，乘 FY2027")
    r_fin = vrow("金融分部價值：FY2028 金融營業利益 ×(1 − 稅率)× 金融 P/E", [f"={g28(s, 'op_fin')}*(1-tax_w)*pefin_{s}" for s in SC], "金融子公司的借款屬營運負債，不另扣")
    r_eq = vrow(f"起亞持股（市值）：持股 × {PXD} 收盤 ×(1 − 控股折價)", ["=kia_sh*kia_px/1000*(1-hold_disc)"] * 3, "三情境同一市值；起亞以外的關聯企業（現代建設、WIA 等）持股與報價未取得，未計入")
    r_pai = vrow("實體 AI（Boston Dynamics、Motional）：DCF 與交易隱含價值取高 × 現代汽車持股 ×(1 − 控股折價)", ["=MAX(paival_A,bd_tx*bd_own)*(1-hold_disc)", "=MAX(paival_B,bd_tx*bd_own)*(1-hold_disc)", "=paival_C*(1-hold_disc)"], "DCF 頁第一部分（企業價值下限 0）；Boston Dynamics 交易價＝In 頁 bd_tx；情境 C 不計交易價")
    r_nc = vrow("＋車輛＋其他淨現金", ["=nc_ind"] * 3, "Assumed（公司揭露值未取得）")
    r_mi = vrow("− 少數股東權益（帳面）", ["=-mi_v"] * 3, "2026-09-30")
    r_eqv = vrow("股權價值（十億韓元）", [f"=SUM({L}{r_ind}:{L}{r_mi})" for L in "BCD"])
    r_tps = vrow("各情境每股價值（分部加總；韓元；普通股＋優先股按優先股價值比分配）", [f"=MAX(0,{L}{r_eqv})/(sh_c+pref_k*sh_p)*1000" for L in "BCD"], "＝股權價值 ÷（普通股＋優先股 × 優先股價值比）")
    VOTH = vrow("對照用：金融＋起亞持股＋實體 AI＋淨現金 − 少數股東權益（DCF 對照引用）", [f"={L}{r_fin}+{L}{r_eq}+{L}{r_pai}+{L}{r_nc}+{L}{r_mi}" for L in "BCD"])
    r_dcfx = vrow("DCF 對照：本業 FCFF DCF＋其他分部（推到 12 個月後；不進加權）", [f"=dcfx_{s}" for s in SC], "DCF 頁第二部分")
    r_yr = vrow("本業盈餘採用的年度（前瞻倍數＝FY2028；起亞過去四季倍數＝FY2027）", [f"=IF(ABS(peauto_{s}-ev_kia*rel_k)<0.000001,2027,2028)" for s in SC], "倍數與盈餘用同一種期間", wt=False)
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    RT = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
    r_tp = one("加權目標價（韓元；分部加總，情境 25／50／25 加權）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_tpa = one("情境 A 目標價（分部加總每股價值）", f"=B{r_tps}")
    r_tpb = one("情境 B 目標價（分部加總每股價值）", f"=C{r_tps}")
    r_tpc = one("情境 C 目標價（分部加總每股價值）", f"=D{r_tps}")
    r_dcft = one("DCF 對照目標價（情境加權；不進加權目標價）", f"=E{r_dcfx}")
    r_cons = one("市場共識目標價（賣方；只作對照）", "=cons_tp", "只作對照（Interested-party）；出處見 In 頁 cons_tp")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", "=" + RT(f"B{r_up}"))
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 車輛＋其他 FCFF＋起亞股利 − 股利合計（十億韓元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")      # 補充 7：跨頁範圍只在開頭寫一次工作表名
    V.cell(vr, 6, "FY2026–FY2030＝PL 頁 F–J 欄五格相加；含起亞股利收入、扣現金股利；金融子公司上繳股利未找到、不計")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    # 分部表（情境 B）
    V.cell(vr, 1, "分部表（情境 B；十億韓元）").font = BOLD; vr += 1
    hdr(V, vr, ["分部", "價值", "占股權價值", "方法", "來源標記", "說明"]); vr += 1
    seg_tab = vr
    tab = [("本業（車輛＋其他）", f"=C{r_ind}", "本業同業 EV／稅後營業利益 × FY2028 稅後營業利益（情境 C 取起亞倍數，用 FY2027）", "Derived（同業倍數，3 家）＋Assumed（利益率）"),
           ("金融", f"=C{r_fin}", "金融 P/E × FY2028 金融稅後營業利益", "Assumed"),
           ("起亞持股（市值）", f"=C{r_eq}", "持股 × 收盤價 ×(1 − 控股折價)", "Verified（股價）＋Derived（股數）"),
           ("實體 AI：Boston Dynamics＋Motional", f"=C{r_pai}", "分部 DCF 與 Boston Dynamics 交易價取高 × 持股 ×(1 − 控股折價)", "Derived（交易價）＋Assumed（持股）"),
           ("車輛＋其他淨現金", f"=C{r_nc}", "資產負債表（公司揭露值未取得）", "Assumed"),
           ("少數股東權益（扣除）", f"=C{r_mi}", "帳面值", "Verified")]
    for lab, f, meth, tag in tab:
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 3, f"=B{vr}/C{r_eqv}"); V.cell(vr, 4, meth); V.cell(vr, 5, tag)
        V[f"B{vr}"].number_format = "#,##0"; V[f"C{vr}"].number_format = "0.0%"; vr += 1
    V.cell(vr, 1, "股權價值合計"); V.cell(vr, 2, f"=SUM(B{seg_tab}:B{vr-1})"); V.cell(vr, 3, f"=B{vr}/C{r_eqv}"); V[f"B{vr}"].number_format = "#,##0"; V[f"C{vr}"].number_format = "0.0%"; r_tabsum = vr; vr += 1
    V.cell(vr, 1, "檢查：分部表合計 − 情境 B 股權價值（應為 0）"); V.cell(vr, 2, f"=ROUND(B{r_tabsum}-C{r_eqv},6)"); vr += 1
    vr += 1
    r_paips = one("實體 AI 每股價值（情境 B；韓元）", f"=C{r_pai}/(sh_c+pref_k*sh_p)*1000")
    r_paish = one("實體 AI 占股權價值（情境 B）", f"=C{r_pai}/C{r_eqv}")
    r_paiw = one("實體 AI 占加權目標價（情境加權）", f"=(w_A*B{r_pai}/(sh_c+pref_k*sh_p)+w_B*C{r_pai}/(sh_c+pref_k*sh_p)+w_C*D{r_pai}/(sh_c+pref_k*sh_p))*1000/B{r_tp}")
    r_pairng = one("實體 AI 價值由情境 C 到情境 A 使每股價值變動（韓元）", f"=(B{r_pai}-D{r_pai})/(sh_c+pref_k*sh_p)*1000")
    r_pairev = one("實體 AI 營收占 FY2030 合併營收（情境 B；BD＋Motional 全額換算韓元）", f"=DCF!{PCOL[2030]}{DR['B']['pai_rev']}*fx_usd/1000/PL!J{PR['B']['rev']}")
    r_indsh = one("本業占股權價值（情境 B）", f"=C{r_ind}/C{r_eqv}")
    r_mul = one("本業採用倍數（情境 B）", "=peauto_B")
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}")
    r_oem = one("對照：整車廠前瞻 P/E 中位數（起亞、豐田、GM、福特）× 情境 B FY2028 EPS（韓元；不進加權）", f"=MEDIAN(pe_kia,pe_toy,pe_gm,pe_ford)*PL!H{PR['B']['eps']}", "豐田、GM、福特的年度與會計口徑不同、含自家汽車金融，只作對照")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{PR['B']['eps']}")
    r_ncps = one("車輛＋其他淨現金每股（韓元）", "=nc_ind/(sh_c+pref_k*sh_p)*1000")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("本業 WACC／ke／實體 AI 折現率／g", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(r_pai,"0.00%")&"／"&TEXT(g_tv,"0.00%")')
    r_ban = one("橫幅：評等邊界與分部說明", f'="本業占分部加總股權價值 "&TEXT(B{r_indsh},"0%")&"（倍數 "&TEXT(B{r_mul},"0.0")&" 倍）；實體 AI 只占 "&TEXT(B{r_paish},"0.0%")&"，每股約 "&TEXT(B{r_paips},"#,##0")&" 韓元。距最近評等邊界 "&TEXT(B{r_dist},"0.0")&" 個百分點。"')
    for rr_ in (r_up, r_paish, r_paiw, r_pairev, r_indsh): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_ind, r_fin, r_eq, r_pai, r_nc, r_mi, r_eqv, r_tps, VOTH, r_dcfx):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_oem, r_tp, r_tpa, r_tpb, r_tpc, r_dcft, r_cons, r_px, r_paips, r_pairng, r_ncps): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    # DCF 對照引用 Val 列（建置後回填列號）
    for ws_row in D.iter_rows():
        for c in ws_row:
            if isinstance(c.value, str) and "{VOTH}" in c.value: c.value = c.value.replace("{VOTH}", str(VOTH))
    VR = dict(oem=r_oem, tp=r_tp, tpa=r_tpa, tpb=r_tpb, tpc=r_tpc, dcf=r_dcft, cons=r_cons, px=r_px, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, vg=r_vg, gj=r_gj, dist=r_dist, bnd=r_bnd,
              ind=r_ind, fin=r_fin, eq=r_eq, pai=r_pai, nc=r_nc, mi=r_mi, eqv=r_eqv, tps=r_tps, dcfx=r_dcfx, seg=seg_tab, paips=r_paips, paish=r_paish, paiw=r_paiw,
              pairng=r_pairng, pairev=r_pairev, indsh=r_indsh, mul=r_mul, pe=r_pe, pe1=r_pe1, pe0=r_pe0, ncps=r_ncps, pd2=r_pd2, wk=r_wk, ban=r_ban, tabsum=r_tabsum)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司目標、資料商與賣方對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或賣方", "差", "說明"])
    B_ = PR["B"]
    rec_rows = RECON(B_)
    for i, (l, a, b_, n) in enumerate(rec_rows, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f'=IF(AND(ISNUMBER(B{i}),ISNUMBER(C{i})),B{i}-C{i},"未找到")'); RC.cell(i, 5, n)
    i = 3 + len(rec_rows) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置腳本以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，韓元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，韓元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 對照目標價", "DCF 對照相對基準", "估值評等", "收支關卡（情境 B；十億韓元）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1 if sens["base"]["dcf"] else 0); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate")); SE[f"I{sr}"].number_format = "#,##0"
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：情境專屬鍵只列情境 B 的低／高（＝情境 C／A 值）；情境 A／C 以「只看情境」案例呈現。線模型照取的鍵（出貨、售價、訂單金額）無區間，不列案例。"
            "終值替代法對實體 AI 與本業 DCF 只影響 DCF 對照（加權目標價不用終值替代法），不另列。")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型最新版成品；與線模型不一致的自設值標明理由），以及實體 AI 分部占營收與占估值的比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（低／基準／高）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    f0 = lambda x: f"{x:,.0f}"
    rec = [(f"全球人形出貨 {y}", "4", "／".join(f0(l4(f"SHIP_{y}", s)) for s in "CBA"), "台/年", "全球、含小型機；A＝高、C＝低", f"{L4} 下游取數!C／D／E{_L4R[f'SHIP_{y}']}", "Derived", f"In ship_fy{str(y)[2:]}_* → DCF 頁 Atlas 出貨", "一致（照取）")
           for y in range(2026, 2036)]
    rec += [(f"全尺寸人形售價 {y}", "4", ("—／" + f0(l4(f"HUM_PRICE_{y}", "B")) + "／—") if y == 2026 else "／".join(f0(l4(f"HUM_PRICE_{y}", s)) for s in "CBA"), "美元/台", "全尺寸出廠價；學習曲線（低出貨情境價格較高）", f"{L4} 下游取數!C／D／E{_L4R[f'HUM_PRICE_{y}']}", "Derived", f"In hpx_fy{str(y)[2:]}_* → DCF 頁 Atlas 營收" if y != 2026 else "DCF 頁 FY2026 欄（顯示）", "一致（照取；中間年幾何插值）")
            for y in (2026, 2028, 2030, 2035)]
    rec += [("全尺寸人形製造成本 2026（基準）", "4", f0(_l4['D' + str(_L4R['HUM_MFG_2026'])].value), "美元/台", "BOM÷良率＋人工＋固定分攤", f"{L4} 下游取數!D{_L4R['HUM_MFG_2026']}", "Derived", "In bdgm_B（毛利率類比）", "一致（以售價與製造成本推得毛利率約 25%）")]
    rec += [(f"美國 Robotaxi 訂單金額（替代口徑）{y}", "1", "／".join(f0(l1(f"RT_GB_{y}", s)) for s in "CBA"), "美元百萬", "替代英里 × 實收價格；不含誘發", f"{L1} 下游取數!C／D／E{_L1R[f'RT_GB_{y}']}", "Derived", f"In rtgb_fy{str(y)[2:]}_* → DCF 頁 Motional 營收", "一致（照取；中間年幾何插值）")
            for y in (2026, 2030, 2035)]
    rec += [("Robotaxi 每付費英里價格 2030（基準）", "1", f"{l1('RT_PRICE_2030', 'B'):.2f}", "美元/英里", "全美營運商平均", f"{L1} 下游取數!D{_L1R['RT_PRICE_2030']}", "Derived", "In motcm_B（邊際貢獻率類比）", "不進公式；只作類比依據"),
            ("Robotaxi 全美加權單位營運成本 2030（基準）", "1", f"{l1('RT_COST_2030', 'B'):.2f}", "美元/英里", "不含研發、平台", f"{L1} 下游取數!D{_L1R['RT_COST_2030']}", "Derived", "In motcm_B（邊際貢獻率類比）", "不進公式；只作類比依據"),
            ("Boston Dynamics 占全球人形出貨", "4", "1%／3%／6%", "%", "Atlas 出貨 ÷ 全球人形出貨", "線 4 份額頁未列 Boston Dynamics", "Assumed", "In bdsh_C／_B／_A", "自設（線模型未取得）"),
            ("Motional 占美國 Robotaxi 訂單金額", "1", "0.5%／2%／4%", "%", "Motional 營收 ÷ 美國替代口徑訂單金額", "線 1 只列 Waymo、Tesla 份額", "Assumed", "In motsh_C／_B／_A", "自設（線模型未取得）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(rec) + 1
    RE.cell(i, 1, "實體 AI 分部比重（大型集團；第五批補充第 2 節第 3 點）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "數值", "說明"]); i += 1
    for lab, f, fmt, note in (("實體 AI（BD＋Motional）營收占 FY2030 合併營收（情境 B）", f"=Val!B{r_pairev}", "0.00%", "BD 與 Motional 全額（不按持股）換算韓元；兩家是否併入合併報表未揭露，模型合併營收不含其營收"),
                              ("實體 AI 占分部加總股權價值（情境 B）", f"=Val!B{r_paish}", "0.0%", "控股折價後"),
                              ("實體 AI 占加權目標價（情境加權）", f"=Val!B{r_paiw}", "0.0%", ""),
                              ("實體 AI 每股價值（情境 B；韓元）", f"=Val!B{r_paips}", "#,##0", ""),
                              ("實體 AI 價值由情境 C 到情境 A 使每股價值變動（韓元）", f"=Val!B{r_pairng}", "#,##0", "只動實體 AI 一個分部時的每股差距"),
                              ("本業（車輛＋其他）占分部加總股權價值（情境 B）", f"=Val!B{r_indsh}", "0.0%", "評等主要由本分部的利益率與倍數決定")):
        RE.cell(i, 1, lab); RE.cell(i, 2, f).number_format = fmt; RE.cell(i, 3, note); i += 1
    RE.cell(i, 1, "結論：實體 AI（Boston Dynamics、Motional）占合併營收與分部加總價值都很小；評等主要由本業（車輛＋其他）的營業利益率、本業同業倍數與淨現金決定，不反映實體 AI 前景。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    for i, row in enumerate(RISKS, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate(SRC_LIST, 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"現代汽車 Hyundai Motor（005380.KS）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="' + ASOF + '；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = ("命題：現代汽車的股價由本業車輛的獲利能力（美國關稅與匯率下的營業利益率能否回到 2030 年 9% 目標的路徑）、市場給韓國車廠與集團持股的倍數與折價，以及淨現金與股東回饋決定；"
                "Boston Dynamics（人形 Atlas）與 Motional（Robotaxi）是持股選擇權：模型以集團自己的交易價計，只占股權價值約 1%；但市場可能給得高很多，近期股價上漲也被歸因於機器人計畫，這是模型無法用公司揭露數字驗證的部分")
    RD["A4"] = (f'="在車輛＋其他營業利益率 FY2027 "&TEXT(indm27_B,"0.0%")&"、FY2028 起 "&TEXT(indm28_B,"0.0%")&"、本業倍數 "&TEXT(peauto_B,"0.0")&" 倍 EV／稅後營業利益（同業 3 家中位數 × 相對倍數係數 "&TEXT(rel_k,"0.00")&"）、金融 P/E "&TEXT(pefin_B,"0.0")&" 倍、車輛＋其他淨現金 "&TEXT(nc_ind,"#,##0")&" 十億韓元、控股折價 "&TEXT(hold_disc,"0%")&" 的基準假設下：分部加總加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（情境 A／B／C "&TEXT(Val!B{r_tpa},"#,##0")&"／"&TEXT(Val!B{r_tpb},"#,##0")&"／"&TEXT(Val!B{r_tpc},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 車輛＋其他 FCFF＋起亞股利 − 股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。DCF 對照（本業 FCFF DCF＋其他分部，不進加權）"&TEXT(Val!B{r_dcft},"#,##0")&" 韓元。"'
    RD["A6"] = FAIL
    RD["A7"] = ("範圍：讀線 4（全球人形出貨 2026–2035、全尺寸人形售價與製造成本）與線 1（美國 Robotaxi 訂單金額、每英里價格與成本）；不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。"
                "大型集團：整家 PL 照做，估值為分部加總（第五批補充第 2 節）。HTML 展示層見 dist/ 同名 .html")
    RD["A8"] = (f'="命題回覆：問：本業與持股能否支持高於現價的目標價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"#,##0")&" 韓元，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍；本業占分部加總股權價值 "&TEXT(Val!B{r_indsh},"0%")&"，加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元，"&Val!B{r_rt}&"。問：實體 AI 有多重要？答：情境 B 實體 AI 占股權價值 "&TEXT(Val!B{r_paish},"0.0%")&"、每股約 "&TEXT(Val!B{r_paips},"#,##0")&" 韓元；由情境 C 到情境 A 使每股價值變動 "&TEXT(Val!B{r_pairng},"#,##0")&" 韓元；FY2030 營收占比 "&TEXT(Val!B{r_pairev},"0.00%")&"（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="實體 AI 比重（大型集團）：BD＋Motional 營收占情境 B FY2030 合併營收 "&TEXT(Val!B{r_pairev},"0.00%")&"、占分部加總股權價值 "&TEXT(Val!B{r_paish},"0.0%")&"（加權 "&TEXT(Val!B{r_paiw},"0.0%")&"）；實體 AI 由情境 C 到情境 A 使每股價值變動 "&TEXT(Val!B{r_pairng},"#,##0")&" 韓元。評等主要由本業（占股權價值 "&TEXT(Val!B{r_indsh},"0%")&"）的營業利益率與倍數決定，不反映實體 AI 前景。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 文字區塊 ----------------
ASOF = "資料截止日 2026-12-24（財報為 2026 年第三季業績，2026-10-29 公告；資產負債表 2026-09-30）"
FAIL = ("失效條件（可觀察）：車輛＋其他分部營業利益率連續兩季低於 4% 或高於 6.5%（基準 FY2027 5.3%、FY2028 5.8%）；本業同業 EV／稅後營業利益中位數低於 " + f"{min(EVS):.1f} 倍或高於 {max(EVS):.1f} 倍（現行同業區間，隨收盤更新）；"
        "公司揭露的自動車部門淨現金與基準 15 兆韓元相差 5 兆以上；起亞獲利大幅下滑使權益法損益年化低於 1.8 兆；美國關稅再提高")
NOT_DONE = ("年度分部營收與分部營業利益（FY2023–25、2026 年第二與第三季）未取得，只取得 2026 年第一季車輛與金融營收及金融營業利益，FY2026 起以第一季占比分配；"
            "現金流量表未取得（本業折舊、資本支出、營運資金皆 Assumed）；車輛＋其他淨現金（公司 IR 揭露值）未找到，以 Assumed 區間代入；起亞以外的關聯企業（現代建設、WIA 等）未計入；起亞持股股數為推導值（DART 原文未核對）；金融子公司上繳股利未找到、收支關卡未計；"
            "本業同業 EV 倍數只有摩比斯、電裝、起亞 3 家（豐田、GM、福特需拆汽車金融，未做；本田等報價日未取得；起亞分母是過去四季）；金融分部同業報價日未取得，倍數為 Assumed；"
            "Boston Dynamics、Motional 的營收、虧損、毛利率與現代汽車本身的持股比例都未揭露（Assumed）；兩家是否併入合併報表未查；DART 事業報告書原文未逐項核對；庫藏股買回未建模；搜尋額度（25 次）用完")
LIMITS = "\n".join("- " + x for x in (
    "分部：只取得 2026 年第一季車輛、金融營收與金融營業利益；其他分部是殘差；年度分部值未取得，FY2026 以第一季占比分配（季節性與匯率會使占比偏差）。",
    "現金流量表未取得：本業折舊、資本支出、營運資金比率都是 Assumed，以公司 2026 年投資計畫 16 兆與金融以外自由現金流指引 −1.5～+0.5 兆作量級對照（Recon）。",
    "車輛＋其他淨現金未找到（公司 IR 投影片通常揭露）；基準 15 兆韓元為 Assumed，每 1 兆約影響每股 3,800 韓元。",
    f"起亞持股以市值計（{PXD} 收盤 {KIA_PX:,.0f} × 推導股數約 137.3 百萬股 ×(1 − 控股折價)）；股數為 35.17% × 約 3.904 億股的推導值，DART 原文未核對；起亞以外的關聯企業未計入。",
    f"本業倍數只有摩比斯、電裝、起亞 3 家 EV／稅後營業利益（{EV_RNG}，區間寬；整車同業只有起亞，且是最低的一家）；豐田、GM、福特的 EV 需拆出汽車金融的負債與資產，未做，其 P/E 只作對照（GM、福特只取得 FY2026 EPS，豐田為 2026-05 舊共識）。",
    "Boston Dynamics、Motional：營收、費用、毛利率、現代汽車本身持股比例都未揭露；以線 4、線 1 的市場量 × 自設份額推導，情境 A、B 另以公司自己的 Boston Dynamics 交易價作下限；12 月 21 日股價大漲起因是集團的機器人計畫，市場給機器人的價格遠高於本模型。",
    "優先股：股權價值按股數平分（優先股價值比 1.00）；市場比價（約 0.54）只作敏感度；優先股不在收盤檔。",
    "無風險利率沿用其他韓國模型所引 2026-11-23 值；國家風險溢酬未回原文核對；同業 β 沿用耐世特模型所引資料商頁面。"))
def RECON(B_):
    return [("FY2026 合併營業利益率 vs 公司目標中點（5.5–6.5%）", f"=PL!F{B_['opm']}", "=gd_opm26", "公司 2026-10-29 下修後的目標（Interested-party）"),
            ("FY2026 合併營收年增 vs 公司目標（1–2%）", f"=PL!F{B_['gr']}", 0.015, "公司目標區間中點（" + "現代汽車 2026-10-29 新聞稿" + "；Interested-party）"),
            ("FY2026 車輛＋其他 FCFF vs 公司金融以外自由現金流指引中點（十億韓元）", f"=PL!F{B_['fcff']}", "=gd_fcf26", "口徑不同：公司數字可能扣利息、稅款時點與策略投資；本模型 FCFF 未扣（Interested-party）"),
            ("FY2030 合併營業利益率 vs 公司 2030 年目標（9% 以上）", f"=PL!J{B_['opm']}", "=gd_opm30", "模型基準遠低於公司目標：關稅與匯率下的本業利益率是主要分歧"),
            ("加權目標價 vs 賣方平均目標價（韓元）", "=tp", "=cons_tp", "資料商彙整 32 家（2026-10-25；Interested-party，只作對照）；賣方目標價可能含 Boston Dynamics 的高估值"),
            ("現價 ÷ 情境 B FY2027 EPS vs 資料商現行前瞻 P/E（倍）", f"=px/PL!G{B_['eps']}", "=pe_self", f"資料商 NTM 換算到 {PXD}；口徑不同（NTM vs FY2027）"),
            ("FY2026 前三季營業利益（三季相加）vs Quartr 所載前三季", "=act_9m_op", 8043.0, "兩者皆轉述公司公告，非獨立；只核對加總")]
RISKS = [("美國關稅（2025 年現代與起亞合計增加成本 7.2 兆韓元）", "部分（車輛＋其他利益率情境區間）", "政策變動無法預測", "美國關稅公告、季度車輛分部利益率"),
         ("韓元匯率：第三季汽車部門匯率效果 1.28 兆韓元", "部分（利益率與第四季營業利益區間）", "未建逐季匯率模型", "美元兌韓元季均值"),
         ("國內銷量下滑（第三季國內批發年減 27.2%）", "部分（分部成長區間）", "工會與內需變數", "月度國內銷量"),
         ("起亞獲利下滑：權益法損益約占稅前利益兩成", "是（權益法損益情境 1,800／2,400／2,900）", "", "起亞季度淨利 × 持股比例"),
         ("金融子公司信用風險（逾期率 2025 年第四季 0.82%）", "否", "放款損失未建模；金融分部只用倍數", "現代 Capital 逾期率與備抵"),
         ("Boston Dynamics 估值重估或上市（傳聞 2028 年）", "部分（實體 AI 分部 DCF 與持股區間）", "上市時點與定價未知；本模型用交易隱含價值約 5.2 兆韓元，券商估值上限 100 兆列敏感度", "上市公告、集團內持股重組"),
         ("Motional 全無人營運安全事件", "否", "實體 AI 分部規模小，影響有限", "拉斯維加斯營運狀況與監管"),
         ("集團治理改組（循環持股、優先股處理）", "部分（控股折價 0–50%、優先股價值比）", "時點與方式無法預測", "集團公告")]
SRC_LIST = [SAK, MTN, SAI, SAQ, SAB, SAS, ETK, ETD, SFT, SFG, SFF, YC3, HQ3, QR3, NT1, NT3, FS4, KT7, AX11, RR24,
            "dealsite〔2026-01-30〕2025 年營收 186.2545 兆、營業利益 11.4679 兆；美國關稅使現代與起亞 2025 年合計增加 7.2 兆韓元成本 https://dealsite.co.kr/articles/155997",
            YCL, "physical_ai/data/closes_20261109_20261120.csv（同日收盤；豐田、GM、福特的納入值以 closes3 檔為準）", KTB,
            L4 + "（下游取數）", L1 + "（下游取數）", MOB + "（情境 B FY2027 EPS）", NXB + "（In 頁同業資料商倍數與 β）", "physical_ai/map/profiles/005380.md（公司檔案；背景）"]


# ---------------- 重算與讀值 ----------------
def lo_profile():
    return "file://" + os.path.join(tempfile.gettempdir(), "lo_hyundai_motor")


def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 20):
        chunk = srcs[i:i + 20]
        for attempt in range(2):      # 單次超過 5 分鐘殺掉重試一次
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_hyundai_motor"])
                if attempt == 1: raise
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]


def read_vals(path, VR):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    return dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
                pai=V[f"C{VR['pai']}"].value, gate=V[f"C{VR['gate']}"].value)


def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="hmc_", dir=os.environ.get("HOME")); paths = []; VR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, _ = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res


def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)


def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS] + [HR], ensure_ascii=False, default=str).encode()).hexdigest()[:10]


def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


BETA_B = statistics.median([0.67 * 1.74 + 0.33, 0.67 * statistics.median([1.36, 0.61]) + 0.33])
KE_B = 0.0383 + BETA_B * (0.05 + 0.006)
PREF_LO = (67730 - 202.42 * 289) / (261.83 - 202.42) / 289
FXB = {"beta": BETA_B, "evx_med": statistics.median(EVS), "pref_k": 1.0}
FXLO = {"beta": BETA_B - 0.3, "evx_med": min(EVS), "pref_k": PREF_LO}
FXHI = {"beta": BETA_B + 0.3, "evx_med": max(EVS)}
SKIP = {"peauto_B"}      # 由 pe_med 案例涵蓋（鍵欄同列）


def case_list():
    out = []
    for row in ROWS:
        if row[0] == "sec": continue
        k, lab = row[0], row[1]
        if k in SKIP: continue
        if row[3] is None and row[5] is None: continue
        out.append((k, re.sub(r"^情境 B：", "", lab) + ("（B）" if k.endswith("_B") else "")))
    return out


def num(k, side):
    if side == "lo" and k in FXLO: return FXLO[k]
    if side == "hi" and k in FXHI: return FXHI[k]
    if side == "base" and k in FXB: return FXB[k]
    return in_val(k, side)


def solve_batch(key, lo, hi, targets, base_ov=None):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 7 點細格點精修一次。"""
    base_ov = base_ov or {}
    xs = [lo + (hi - lo) * i / 12 for i in range(13)]
    res = run_cases([(f"g{i}", dict(base_ov, **{key: x})) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = [a + (b_ - a) * i / 6 for i in range(7)]; r2 = run_cases([(f"f{i}", dict(base_ov, **{key: x})) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(7)]
        j = next(i for i in range(6) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in case_list():
        for side in ("lo", "hi"):
            v = num(k, side)
            if v is None or isinstance(v, str): continue
            b_ = num(k, "base")
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            ov = {k: v}
            tag = f"{k}_{side}"; jobs.append((tag, ov))
            keycol = k + ("、peauto_B" if k == "evx_med" else "")
            meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", keycol))
    jobs.append(("wacc9", {"wacc_adj": 0.09 - KE_B})); meta.append(("wacc9", "本業 WACC 設為 9%（實體 AI 折現率同步為 9%＋加碼）", f"wacc_adj＝{0.09 - KE_B:.4f}", "wacc_adj"))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    jobs.append(("alt_pe", {"peauto_A": max(PEERS), "peauto_B": statistics.median(PEERS), "peauto_C": min(PEERS), "nc_ind": 0.0}))
    kia_ov = {f"peauto_{s}": EV_KIA for s in SC}
    jobs.append(("kia_only", kia_ov)); meta.append(("kia_only", "本業倍數三情境都只用起亞（唯一整車同業）", f"peauto_A／B／C＝{EV_KIA:.3g}", "peauto_A、peauto_B、peauto_C"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base); alt = res["alt_pe"]; print("次佳做法", alt)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("rel_k", 1.0, 0.0, 3.0, "相對倍數係數（同時作用於三情境的本業與關聯企業倍數；1.00＝直接套用同業倍數）"),
                                    ("nc_ind", in_val("nc_ind", "base"), -30000.0, 60000.0, "車輛＋其他淨現金（十億韓元）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), revs=revs, alt=alt)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    finish(sens, revs)


def finish(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="hmcf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"hyundai_motor-{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    X = os.path.join(dist, NAME)
    shutil.copy(out, X); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(X, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    wbf = openpyxl.load_workbook(X)
    names = list(wbf.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    scan = f"具名儲存格 {len(names)} 個，命中「像儲存格位址」或「R／C 接數字開頭」規則 {len(bad)} 個" + (f"：{bad}" if bad else "")
    print(scan)
    gate = []
    for j, s in enumerate(SC):
        L = "BCD"[j]; f = wbf["Val"][f"{L}{VR['gate']}"].value; v = wbv["Val"][f"{L}{VR['gate']}"].value
        five = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        okf = bool(re.fullmatch(r"=SUM\(PL!F(\d+):J\1\)", f)); okv = abs(v - five) < 1e-6
        gate.append(f"情境 {s}：公式 `{f}`（{'寫法正確' if okf else '寫法有誤'}），數值 {v:,.1f}，PL 頁 F–J 五格相加 {five:,.1f}（{'相等' if okv else '不相等'}）")
        assert okf and okv, gate
    gate_txt = "；".join(gate); print("收支關卡檢查", gate_txt)
    xr2 = [(ws.title, c.coordinate, c.value) for ws in wbf for row in ws.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith("=") and re.search(r":(PL|In|Val|DCF|Hist|Q|Sens|Recon)\d", c.value)]
    print("跨頁範圍寫法掃描（結尾為工作表名接數字）", len(xr2), xr2[:5]); assert not xr2
    gate_txt += f"。全本公式掃描：範圍結尾為工作表名接數字者 {len(xr2)} 格。"
    q1 = {"veh": 34538.8, "fin": 8991.0, "oth": 45938.886 - 34538.8 - 8991.0}
    json.dump(dict(company="hyundai_motor", ticker="005380.KS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年第一季", value=round(q1[k], 1), unit="十億韓元",
                                           source=(NT1 if k != "oth" else "合併營收（" + SAQ + "）減車輛、金融（" + NT1 + "）；Derived")) for k, n, l in
                                      (("veh", "Vehicle", "車輛分部營收"), ("fin", "Finance", "金融分部營收"), ("oth", "Others", "其他分部營收"))],
                   sublines=[], check_labels=[LAB[4]],
                   note="官方報告分部為車輛、金融、其他三類。本輪只取得 2026 年第一季的車輛與金融營收（其他為殘差）；FY2023–25 分部營收未取得（PL 與 Q 頁標「未取得」）。FY2026 起各分部＝全年合併營收 × 第一季占比，之後依分部成長率推估，三分部合計等於合併營收。實體 AI（Boston Dynamics、Motional）不是官方分部，也未確認是否併入合併報表，以持股價值另計於 Val 頁分部加總，不列為命題子列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    CHECKS = [["tools/in_layout/check_in_layout.py", X], ["tools/sens_coverage/check_sens_coverage.py", X, "--require-keycol"],
              ["tools/model_governance/check_governance.py", X], ["tools/model_governance/check_rating_gate.py", X, "--strict"],
              ["tools/model_governance/check_zero_rows.py", X], ["tools/model_governance/check_cached_values.py", X],
              ["tools/segment_check/check_segments.py", HERE]]
    results = []
    for cmd in CHECKS:
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        last = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        msg = (("通過" if rp.returncode == 0 else "失敗") + "：" + (last[0] if last else "")).replace(ROOT + "/", "")
        results.append((os.path.basename(cmd[0]), msg[:300])); print(cmd[0], rp.returncode, "\n".join(last[:12]))
    HT = X[:-5] + ".html"
    for cmd in (["physical_ai/hyundai_motor/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", HT, "--xlsx", X],
                ["tools/model_governance/check_governance.py", X, "--html", HT]):
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        lines = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        if cmd[0].endswith(("gen_html_json.py", "build_company_html.py")):
            print(cmd[0], rp.returncode, lines[-3:] if lines else "")
            if rp.returncode != 0: results.append((os.path.basename(cmd[0]), "失敗：" + " ".join(lines[-2:])[:300]))
            continue
        head = lines[-1] if cmd[0].endswith("check_company_html.py") else (lines[0] if lines else "")
        nm = os.path.basename(cmd[0]) + ("（--html）" if "--html" in cmd else "")
        results.append((nm, (("通過" if rp.returncode == 0 else "失敗") + "：" + head[:300]).replace(ROOT + "/", ""))); print(cmd[0], rp.returncode, "\n".join(lines[:14]))
    rp = subprocess.run(["bash", "physical_ai/check_excel_names.sh"], capture_output=True, text=True, cwd=ROOT)
    ll = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip() and "hyundai_motor" in l]
    results.append(("check_excel_names.sh", ("通過" if rp.returncode == 0 else "失敗（全 repo 掃描；見下行）") + "：" + ("；".join(ll[:3]) if ll else "本資料夾無不相容名稱")))
    write_readme(X, VR, PR, DR, bid, sens, revs, results, scan, gate_txt)


def write_readme(path, VR, PR, DR, bid, sens, revs, results, scan, gate_txt):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, up = g(f"B{VR['tp']}"), g(f"B{VR['up']}")
    px = inv("px")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], ',.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(L+str(VR['ind'])))} | {f0(g(L+str(VR['fin'])))} | {f0(g(L+str(VR['eq'])))} | {f0(g(L+str(VR['pai'])))} | {f0(g(L+str(VR['eqv'])))} | {f0(g(L+str(VR['tps'])))} | {f0(g(L+str(VR['dcfx'])))} | {g(L+str(VR['gate'])):,.0f} |"
                    for s, L in zip(SC, "BCD"))
    segt = "\n".join(f"| {V.cell(r, 1).value} | {f0(V.cell(r, 2).value)} | {V.cell(r, 3).value*100:.1f}% | {V.cell(r, 4).value} | {V.cell(r, 5).value} |" for r in range(VR['seg'], VR['tabsum'] + 1) if V.cell(r, 4).value or r == VR['tabsum'])
    rts = sorted(set(c['rt'] for c in sens['cases']))
    base_rt = g(f"B{VR['rt']}")
    diff = [c for c in sens["cases"] if c["rt"] != base_rt]
    difft = "；".join(f"{c['drv']}（{c['rt']}，{f0(c['tp'])}）" for c in diff) if diff else "無"
    case = lambda key, suf: next(c for c in sens['cases'] if c['key'].split("、")[0] == key and (suf is None or c['drv'].endswith(suf)))
    cC = case("w_C", None); cA = case("w_A", None); cw9 = case("wacc_adj", "9%＋加碼）")
    cKo = next(c for c in sens["cases"] if c["drv"].startswith("本業倍數三情境都只用起亞")); cBh = case("bd_tx", "（高）")
    cPk = case("pref_k", "（低）"); fy26_fcff = P[f"F{PR['B']['fcff']}"].value
    cIl = case("indm28_B", "（低）"); cIh = case("indm28_B", "（高）"); cPl = case("evx_med", "（低）"); cPh = case("evx_med", "（高）"); cNl = case("nc_ind", "（低）"); cNh = case("nc_ind", "（高）")
    gpos = [c for c in sens["cases"] if c.get("gate") is not None and (c["gate"] >= 0) != (sens["base"]["gate"] >= 0) and not c["key"].startswith("w_")]
    gflip = "；".join(f"{c['drv']}（{c['gate']:,.0f}）" for c in gpos) if gpos else "無"
    YS = range(2023, 2033)
    chk = "\n".join(f"- `{n}`：{m}" for n, m in results)
    gr = lambda fam: "、".join(f"{SEGN[k]} {in_val(f'{fam}_{k}_A','base'):+.1%}／{in_val(f'{fam}_{k}_B','base'):+.1%}／{in_val(f'{fam}_{k}_C','base'):+.1%}" for k, _ in SEGS)
    txt = f"""# physical_ai/hyundai_motor — 現代汽車 Hyundai Motor（005380.KS）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

韓國交易所上市；報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。本 README 的數字由 `build_hyundai_motor.py` 從重算後的成品讀出產生，不手寫。本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`）。

**大型集團（先看這裡）：** {RD['A9'].value.replace('實體 AI 比重（大型集團）：', '')}

**v0.1.1 修正（估值橋口徑）：** v0.1 以同業前瞻 P/E（股權倍數）乘本業稅後營業利益當作本業價值，又另加本業淨現金 {f0(inv('nc_ind'))} 十億韓元，淨現金被重複計入（P/E 已含同業的淨現金效果）。v0.1.1 改用 EV／稅後營業利益（得本業企業價值，再加淨現金），同業縮為可同口徑重算 EV 的摩比斯、電裝 2 家；豐田、GM、福特（P/E 含自家汽車金融）移為對照列。次佳做法對照：保留 P/E、刪掉本業淨現金時，加權目標價 {f0(sens['alt']['tp'])} 韓元（{pc(sens['alt']['up'])}，{sens['alt']['rt']}）。

**v0.2 修正紀錄（12 月 25 日）：** (1) 同業加入起亞：同樣造整車、同樣受美國關稅影響、汽車金融不併表，先前漏列；中位數由電裝與摩比斯的平均改落在摩比斯。(2) 目標價是 12 個月後的價格，本業與金融改乘 FY2028 盈餘（原為 FY2027，少算一年）。(3) Boston Dynamics 在情境 A、B 改以集團買下 9.65% 的交易價作下限（先前為零，公司自己的交易價沒有用上）；情境 C 仍不計。(4) 起亞倍數的分母是過去四季營業利益，取到它的情境改乘 FY2027 盈餘（前瞻倍數才乘 FY2028）；分母並更新到第三季公告後的約 8.50 兆韓元。(5) 韓元匯率改為每週換價。

**先看：只用起亞當同業會翻成放空。** 三情境都用起亞的 {inv('ev_kia'):.2f} 倍（乘 FY2027 盈餘）時，加權目標價 {f0(cKo['tp'])} 韓元（{pc(cKo['up'])}）、{cKo['rt']}。另用整車廠本益比中位數（起亞、豐田、GM、福特）乘 FY2028 每股盈餘對照，約 {f0(g(f"B{VR['oem']}"))} 韓元（{pc(g(f"B{VR['oem']}")/px-1)}）。以起亞倍數計，現價有很大一塊無法由造車本業解釋；12 月 21 日股價盤中漲約一成，起因是集團公布機器人計畫（Money Today 2026-12-21），所以現價含市場對 Boston Dynamics 的期待，而公司沒有揭露其營收與虧損。Boston Dynamics 若按券商上限 100 兆韓元計，加權目標價 {f0(cBh['tp'])} 韓元（{cBh['rt']}）。

**先看：評等翻轉與口徑** (a) 優先股若按市場比價（約 {PREF_LO:.2f}）分配股權價值，加權目標價 {f0(cPk['tp'])} 韓元、評等 {cPk['rt']}（基準 {base_rt}）。(b) 本業 WACC＝ke：車輛＋其他分部為淨現金（Assumed），合併報表的借款幾乎都屬金融子公司、由其放款資產支應，故本業不計負債權重；WACC 只影響實體 AI 分部與 DCF 對照，分部加總主要用倍數。(c) 收支關卡：模型 FY2026 車輛＋其他 FCFF {fy26_fcff:,.0f} 十億韓元，公司金融以外自由現金流指引中點 −500（Recon 頁）；差異來自口徑——模型 FCFF 未扣利息、稅款時點、策略投資與子公司間資金往來，且資本支出、折舊為 Assumed（現金流量表未取得）。收支關卡另加起亞股利收入（持股 × 每股 {f0(inv('kia_dps'))} 韓元），金融子公司上繳股利未找到、未計。

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** {NOT_DONE}

**優先股：** 評價股數 {inv('sh_v'):,.2f} 百萬股＝普通股 {inv('sh_c'):,.2f}＋優先股 {inv('sh_v')-inv('sh_c'):,.2f}；股權價值按股數平分（優先股價值比 1.00，優先股與普通股同享盈餘、另多每股 100 韓元股利），目標價與現價都是普通股。優先股不在收盤檔（報價日未取得）；若依資料商市值推得的市場比價（約 {in_val('pref_k','lo') if not isinstance(in_val('pref_k','lo'), str) else PREF_LO:.2f}）分配，普通股每股價值上升（Sens 頁 `pref_k` 低案）。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**讀法：** 現價 {f0(px)} 韓元為模型情境 B FY2026 EPS 的 {g(f"B{VR['pe0']}"):.1f} 倍、FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍；加權目標價隱含 FY2027 本益比 {g(f"B{VR['pe']}"):.1f} 倍。結論主要建立在 Assumed 的本業營業利益率、Assumed 的車輛＋其他淨現金，以及只有 3 家、區間寬的本業同業 EV／稅後營業利益上；實體 AI 在情境 B 占股權價值 {g(f"B{VR['paish']}")*100:.1f}%（以交易價計），若改按券商上限計則是影響最大的單一輸入。

**證據邊界：** (1) 本業營業利益率 FY2028 {inv('indm28_B')*100:.1f}% 取 {inv('indm28_C')*100:.1f}%／{inv('indm28_A')*100:.1f}% 時加權目標價 {f0(cIl['tp'])}（{cIl['rt']}）／{f0(cIh['tp'])}（{cIh['rt']}）。(2) 本業同業 EV／稅後營業利益取 3 家最低（起亞）／最高（電裝）時（只動情境 B） {f0(cPl['tp'])}（{cPl['rt']}）／{f0(cPh['tp'])}（{cPh['rt']}）。(3) 車輛＋其他淨現金取 10／20 兆時 {f0(cNl['tp'])}（{cNl['rt']}）／{f0(cNh['tp'])}（{cNh['rt']}）。(4) 只看情境 C：{f0(cC['tp'])} 韓元（{pc(cC['tp']/px-1)}，{cC['rt']}）；只看情境 A：{f0(cA['tp'])} 韓元（{pc(cA['tp']/px-1)}，{cA['rt']}）。(5) **WACC 9% 時**（本業 DCF 對照與實體 AI 折現率同步下調）加權目標價 {f0(cw9['tp'])} 韓元，評等 {cw9['rt']}（分部加總以倍數為主，WACC 只影響實體 AI 分部）。全部 {len(sens['cases'])} 個敏感度案例中，評等與基準（{base_rt}）不同者 {len(diff)} 個：{difft}。(6) 收支關卡（情境 B {sens['base']['gate']:,.0f} 十億韓元）在單一輸入取低／高時正負號與基準不同（判定翻轉）的案例：{gflip}；資本支出、折舊、股利支付率只影響收支關卡與 DCF 對照，不影響分部加總目標價；FY2027 本業利益率只透過取用起亞倍數的情境 C 影響目標價。

## 估值：分部加總（評價日 2026-12-31；十億韓元，每股為韓元）
| 情境 | 本業（車輛＋其他） | 金融 | 關聯企業持股 | 實體 AI（BD＋Motional） | 股權價值 | 每股價值 | DCF 對照（不進加權） | 收支關卡（FY2026–30，十億韓元） |
|---|---|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 韓元**（情境 25／50／25），現價 {f0(px)}（{PXD} 收盤），上檔 {pc(up)}，估值評等 **{base_rt}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"B{VR['vg']}"):,.0f} 十億韓元）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 分部表（情境 B）：

| 分部 | 價值 | 占股權價值 | 方法 | 來源標記 |
|---|---|---|---|---|
{segt}

- 本業倍數（v0.1.1 起）：EV／稅後營業利益，同業 3 家——現代摩比斯 {inv('ev_mob'):.2f} 倍（EV＝市值 − 淨現金＋少數股東權益 − 現代汽車持股 × 70%；持股不打折時 {ev_mob(1.0):.2f} 倍）、電裝 {inv('ev_den'):.2f} 倍（EV＝市值 − 淨現金與投資），前兩家分母為各自模型情境 B FY2027 營業利益 ×(1 − 稅率)、起亞 {inv('ev_kia'):.2f} 倍（EV＝市值 − 淨現金；分母為到第三季的過去四季營業利益約 8.50 兆韓元，Derived；淨現金為資料商 10 月 24 日頁面、較早一季）；中位數 {inv('evx_med'):.2f} 倍 × 相對倍數係數 {inv('rel_k'):.2f}；情境 A／B／C 取 {inv('peauto_A'):.2f}／{inv('peauto_B'):.2f}／{inv('peauto_C'):.2f}。證據薄（Derived、3 家、區間寬）。前瞻 P/E 只作對照：摩比斯 {inv('pe_mob'):.2f}、電裝 {inv('pe_den'):.2f}、豐田 {inv('pe_toy'):.2f}、GM {inv('pe_gm'):.2f}、福特 {inv('pe_ford'):.2f} 倍（豐田、GM、福特含自家汽車金融，報價取自 `physical_ai/data/closes3_20261109_20261120.csv`），中位數 {inv('pe_med'):.2f} 倍，不進模型。**取用年度：前瞻倍數乘 FY2028（目標時點之後 12 個月）；起亞是過去四季倍數，乘 FY2027。**
- 金融分部：P/E 8.0／6.5／5.0 倍（Assumed；車廠金融子公司同業報價日未取得）。起亞持股：{inv('kia_sh'):.1f} 百萬股 × {f0(inv('kia_px'))} 韓元（{PXD} 收盤）×(1 − 控股折價 {inv('hold_disc')*100:.0f}%)，三情境同值；起亞以外的關聯企業未計入。實體 AI：DCF 頁第一部分（本業 WACC＋加碼 {inv('pai_prem')*100:.0f} 個百分點）× 現代汽車持股（BD {inv('bd_own')*100:.0f}%、Motional {inv('mot_own')*100:.0f}%，Assumed）×(1 − 控股折價)。少數股東權益以帳面 {inv('mi_v'):,.0f} 扣除。
- 本業、金融用 FY2028 盈餘（目標時點之後 12 個月）；情境 C 本業取起亞倍數，用 FY2027；起亞持股用現價市值、淨現金用評價日值，未推後一年（偏保守）。DCF 對照＝本業 FCFF DCF（WACC／ke／實體 AI 折現率／g＝{g(f"B{VR['wk']}")}）＋其他分部，推到 12 個月後扣每股股利 {f0(inv('dps_tgt'))} 韓元。

## 營收與標準損益（情境 B，十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 車輛分部 | {yr('B','c_veh')} |
| 金融分部 | {yr('B','c_fin')} |
| 其他分部 | {yr('B','c_oth')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 　其中車輛＋其他 | {yr('B','op_ind')} |
| 　其中金融 | {yr('B','op_fin')} |
| 業外收支淨額 | {yr('B','nonop')} |
| 　其中權益法損益 | {yr('B','eqi')} |
| 歸屬母公司淨利 | {yr('B','nic')} |
| EPS（韓元） | {yr('B','eps','{:,.0f}')} |
| 車輛＋其他 FCFF | {yr('B','fcff')} |
| FCFF 扣股利 | {yr('B','fcfad')} |

- FY2027 起營業利益＝車輛＋其他營收 × 利益率＋金融營收 × 利益率；毛利＝營業利益＋營業費用（營業費用率 × 營收），毛利率是推導值。EPS 以普通股＋優先股計（與資料商口徑一致）。
- FY2023–25 分部營收未取得（PL 與 Q 頁標「未取得」）；FCFF 只算車輛＋其他，金融分部的放款資產增加由金融子公司自身舉債支應，不計入（與公司以「金融以外」口徑揭露自由現金流一致）。收支關卡不計關聯企業股利收入與金融子公司上繳股利，偏保守。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 分部營收年增（情境 A／B／C）：FY2027 {gr('gnx')}；FY2028–32 每年 {gr('glt')}；2026 年第四季合併 {in_val('gq4_A','base'):+.0%}／{in_val('gq4_B','base'):+.0%}／{in_val('gq4_C','base'):+.0%}。
- 利益率（A／B／C）：車輛＋其他 FY2027 {inv('indm27_A')*100:.1f}%／{inv('indm27_B')*100:.1f}%／{inv('indm27_C')*100:.1f}%、FY2028 起 {inv('indm28_A')*100:.1f}%／{inv('indm28_B')*100:.1f}%／{inv('indm28_C')*100:.1f}%；金融 {inv('finm_A')*100:.1f}%／{inv('finm_B')*100:.1f}%／{inv('finm_C')*100:.1f}%；權益法損益每年 {f0(inv('eqi_A'))}／{f0(inv('eqi_B'))}／{f0(inv('eqi_C'))}。
- 實體 AI：Atlas 占全球人形出貨 {inv('bdsh_A')*100:.0f}%／{inv('bdsh_B')*100:.0f}%／{inv('bdsh_C')*100:.0f}%（FY2027 乘爬坡 {inv('bd_ramp27')*100:.0f}%）× 線 4 全尺寸售價；BD 毛利率 {inv('bdgm_A')*100:.0f}%／{inv('bdgm_B')*100:.0f}%／{inv('bdgm_C')*100:.0f}%、固定費用 FY2026 {f0(inv('bd_fx26'))} 百萬美元；Motional 占美國 Robotaxi 訂單金額 {inv('motsh_A')*100:.1f}%／{inv('motsh_B')*100:.1f}%／{inv('motsh_C')*100:.1f}%、邊際貢獻率 {inv('motcm_A')*100:.0f}%／{inv('motcm_B')*100:.0f}%／{inv('motcm_C')*100:.0f}%、固定費用 {f0(inv('mot_fx26'))} 百萬美元。
- 現金流：本業折舊 ÷ 營收 {inv('fc_da')*100:.1f}%、資本支出 ÷ 營收 FY2027–28 {inv('cx_near')*100:.1f}%、FY2029 起 {inv('cx_long')*100:.1f}%、營運資金 ÷ 營收增量 {inv('fc_wc')*100:.0f}%、稅率 {inv('tax_w')*100:.0f}%、股利支付率 {inv('payout')*100:.1f}%（庫藏股買回未建模）。
- 折現：rf {inv('rf')*100:.2f}%、β {inv('beta'):.3f}、ERP 5%、CRP 0.6%、g＝MIN(3%, rf)。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 車輛＋其他營業利益率（indm27、indm28） | 每季合併營業利益扣金融分部；美國關稅與匯率效果 |
| 本業同業 EV／稅後營業利益（evx_med，3 家） | 摩比斯、電裝、起亞的市值、淨現金與 FY2027 營業利益；補整車廠（拆汽車金融後）的 EV 倍數 |
| 車輛＋其他淨現金（nc_ind） | 公司 IR 投影片「自動車部門淨現金」 |
| 權益法損益（eqi） | 起亞季度淨利 × 持股比例 |
| 金融 P/E（pefin） | 車廠金融子公司與消費金融同業倍數 |
| 實體 AI 份額（bdsh、motsh） | Atlas 量產與部署台數、Motional 拉斯維加斯車隊與趟數 |

{RD['A6'].value}。重判觸發：2026 年第四季業績（約 2027-01 下旬）、2026 年事業報告書（分部損益、持股明細、自動車部門淨現金）、Boston Dynamics 上市或持股重組、豐田等整車廠 FY2027 EPS 取得後重算本業倍數。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 4（人形 v0.4）：全球人形出貨 2026–2035 低／基準／高（下游取數 SHIP_*）、全尺寸人形售價 2026／2028／2030／2035（HUM_PRICE_*）、2026 年製造成本（HUM_MFG_2026，作毛利率類比）→ In 頁 ship_*、hpx_*，建置時直接讀線模型成品，照取；中間年幾何插值。
- 線 1（Robotaxi v0.2.1）：美國 Robotaxi 訂單金額（替代口徑）2026／2030／2035（RT_GB_*）→ In 頁 rtgb_*，照取；每英里價格與單位營運成本 2030（RT_PRICE_2030、RT_COST_2030）只作 Motional 邊際貢獻率的類比依據。
- 與線模型不一致（自設）：Boston Dynamics 占全球人形出貨（1%／3%／6%）、Motional 占美國訂單金額（0.5%／2%／4%）——線模型份額頁未列兩家，均為 Assumed。

## 限制與未取得資料
{LIMITS}

## 核對結果（建置時自動執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{scan}
- 收支關卡公式檢查（工作單補充 7）：{gate_txt}

## 檔案
- `build_hyundai_motor.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，並跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（2026-12-25）：同業加入起亞；本業與金融改乘 FY2028 盈餘（起亞的過去四季倍數乘 FY2027）；起亞分母更新到第三季；Boston Dynamics 以交易價作下限（見上方修正紀錄）。評等維持中立。
- v0.2（補修，12 月 25 日）：摩比斯的倍數改讀其 v0.2 模型：股份收購請求 1.6 兆韓元使股數 88.44→84.52 百萬股、淨現金同額減少，每股盈餘 41,131→42,629 韓元（只作對照）。倍數 7.70→{inv('ev_mob'):.2f} 倍（12 月 23 日收盤），加權目標價由 306,183 韓元小幅下降，評等不變。
- v0.1.1（2026-12-07）：估值橋口徑修正——本業倍數由前瞻 P/E 改為 EV／稅後營業利益（摩比斯、電裝 2 家），保留本業淨現金加回；加權目標價 290,658 → 252,014 韓元、上檔 +14.0% → −1.2%、估值評等與投資建議都是中立（2026-11-20 收盤 255,000 當時值）。之後隨每週換價更新，現行值見上方。舊版成品移至 `dist/_待刪除/`。
- v0.1（2026-12-07）：初版（經獨立核對修正起亞持股市值、收支關卡加起亞股利、同業 5 家 P/E 後）：加權目標價 290,658 韓元、上檔 +14.0%、估值評等 中立、投資建議 中立。當時現價 255,000 韓元（2026-11-20 收盤）。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--finish":
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        finish(sens, sens["revs"])
    elif len(sys.argv) > 1 and sys.argv[1] == "--quick":     # 只建一本並重算，印關鍵值（開發用）
        tmp = tempfile.mkdtemp(prefix="hmcq_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, "q.xlsx")
        VR, PR, DR = build(raw); out = recalc_many([raw], os.path.join(tmp, "o"))[0]
        wbv = openpyxl.load_workbook(out, data_only=True)
        errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
        print("errs", len(errs), errs[:15]); V = wbv["Val"]
        for k in ("ind", "fin", "eq", "pai", "nc", "mi", "eqv", "tps", "dcfx", "gate"):
            print(k, [V[f"{L}{VR[k]}"].value for L in "BCDE"])
        for k in ("tp", "up", "rt", "rec", "paish", "pairev", "pairng", "pe1"):
            print(k, V[f"B{VR[k]}"].value)
        Pw = wbv["PL"]
        for k in ("rev", "op", "op_ind", "op_fin", "nic", "eps", "fcff", "fcfad"):
            print(k, [round(Pw[f"{COL[y]}{PR['B'][k]}"].value, 1) if isinstance(Pw[f"{COL[y]}{PR['B'][k]}"].value, (int, float)) else Pw[f"{COL[y]}{PR['B'][k]}"].value for y in YRS])
        Dw = wbv["DCF"]
        for s in SC:
            print(s, "pai_rev", [round(Dw[f"{PCOL[y]}{DR[s]['pai_rev']}"].value) for y in PYRS], "ebit", [round(Dw[f"{PCOL[y]}{DR[s]['pai_ebit']}"].value) for y in PYRS],
                  "bd_ev", Dw[f"B{DR[s]['bd_ev']}"].value, "mot_ev", Dw[f"B{DR[s]['mot_ev']}"].value)
        print(Dw["B3"].value, Dw["B4"].value, Dw["B5"].value)
    else:
        main()
