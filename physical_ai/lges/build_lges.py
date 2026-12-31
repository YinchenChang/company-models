# LG Energy Solution（373220.KS）個股模型 v0.1.1 — AI實體應用 Project（線 6 共用零組件：電池；並涉及人形與智慧車）
# 用法：python3 physical_ai/lges/build_lges.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json、html.json 與 HTML，並跑全部核對
# 會計年度＝曆年（12 月決算，K-IFRS 合併）。金額：十億韓元；股數：百萬股；EPS 與股價：韓元。
# 官方應報導部門：單一（能源解決方案）。其下子列：ESS 電池、電動車與小型電池、人形機器人電池（命題子列）、北美生產補助（2026 年起計入營收）。
# 實體 AI（人形機器人電池）營收占比極低，照建整家模型（多角化公司）。
# 結構：README、In、Hist、Q（官方分部對帳）、PL（三情境：子列營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 不讀 Siliconomics／Tokenomics／Wattonomics（實體 AI 線）。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics, re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.1.2"
DATE = "20261231"
NAME = f"{DATE}_LG Energy Solution個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
SAI = "stockanalysis.com LG Energy Solution 損益表（資料商轉載 K-IFRS 合併財報；年度與季度，季度至 2026-09-30，資料更新 2026-11-13）https://stockanalysis.com/quote/krx/373220/financials/income-statement/"
SAB = "stockanalysis.com LG Energy Solution 資產負債表（資料商；最新一期 2026-09-30）https://stockanalysis.com/quote/krx/373220/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com LG Energy Solution 現金流量表（資料商；年度；TTM 至 2026-06-30）https://stockanalysis.com/quote/krx/373220/financials/cash-flow-statement/"
SAF = "stockanalysis.com LG Energy Solution 預估頁（資料商彙整賣方；頁面日期 2026-09-23，價 350,500 韓元；第三季財報前）https://stockanalysis.com/quote/krx/373220/forecast/"
SAS = "stockanalysis.com LG Energy Solution 統計頁與比率頁（資料商；頁面日期 2026-11-27，價 316,500 韓元）https://stockanalysis.com/quote/krx/373220/statistics/ ；https://stockanalysis.com/quote/krx/373220/financials/ratios/"
PR25 = "公司新聞稿〔2026-01-29〕2025 年第四季與全年業績 https://lg.co.kr/media/release/29812"
PRQ2 = "公司新聞稿〔2026-07-30〕2026 年第二季業績 https://lg.co.kr/media/release/30407"
PRQ3 = "公司新聞稿〔2026-11-03〕2026 年第三季業績 https://lg.co.kr/media/release/30741"
KT = "Korea Times〔2026-11-03〕第三季業績與法說（全年營收成長目標上調至 35–40%、第四季營收約季增 10%、ESS 出貨季增 40%）https://www.koreatimes.co.kr/business/companies/20261103/lg-energy-solution-posts-record-q3-sales-on-rising-ess-shipments"
INW = "inews24〔2026-11-03〕第三季法說綜合（不含補助營業利益 3,391 億韓元；2027 年各事業營收成長；46 系列受注 440GWh 以上）https://www.inews24.com/view/2021986"
ZDN = "ZDNet Korea〔2026-11-03〕第三季法說（淨損 2,969 億韓元；營業利益季增來自電動車客戶補償金，金額未揭露）https://zdnet.co.kr/view?no=20261103115952"
HRD = "Herald 經濟〔2026-10-08〕第三季暫定業績（不含補助營收 9.23 兆、不含補助營業利益 3,391 億；第二季不含補助營業損失 1,277 億；市場共識營業利益 3,264 億）https://mbiz.heraldcorp.com/article/10896464"
DDQ2 = "Digital Daily〔2026-07-30〕第二季法說（上半年 ESS 營收年增 4.6 倍、占全公司營收「20% 後半」；第三季 ESS 出貨季增 50% 以上）https://www.ddaily.co.kr/page/view/2026073013490643775"
SMM = "SMM〔2026-11〕第三季：ESS 受注殘高約 160GWh（9 月底）https://news.metal.com/newscontent/KYWURSWRSMUYLO7SVDKOAR45CAKR3TYM7KYC6WI-lg-energy-solution-q3-operating-profit-rises-257-ess-backlog-about-160-gwh"
TF = "The Fact〔2026-01-29〕2025 年第四季法說（向 6 家主要人形機器人客戶供應圓柱電池；金額未揭露）https://news.tf.co.kr/read/economy/2287360.htm"
CRS = "美國國會研究處 IF12809〔2026-10-20〕Section 45X（電池芯每 kWh 35 美元；2030 年 75%、2031 年 50%、2032 年 25%、2033 年起為 0）https://www.everycrsreport.com/files/2026-10-20_IF12809_05acf96472c224d41401a34fc1832512801ec8bd.html"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
KTB = "Trading Economics 南韓 10 年期公債殖利率頁（2026-11-23 新聞約 3.83%、2026-11-27 約 3.83%；頁面未列 2026-11-20 值）https://tradingeconomics.com/south-korea/government-bond-yield"
PCAT = "stockanalysis.com 寧德時代統計頁（頁面日期 2026-10-23，價 237.60 人民幣）https://stockanalysis.com/quote/she/300750/statistics/"
PSDI = "stockanalysis.com Samsung SDI 統計頁（頁面日期 2026-10-01，價 517,000 韓元）https://stockanalysis.com/quote/krx/006400/statistics/"
PPAN = "stockanalysis.com Panasonic Holdings 統計頁（頁面日期 2026-10-15，價 3,963 日圓）https://stockanalysis.com/quote/tyo/6752/statistics/"
MSC = "MarketScreener 寧德時代估值頁（資料商彙整賣方預估；頁面報價 2026-10-26，表內參考價 237.60 人民幣；FY2027 EBITDA 152,480 百萬人民幣）https://www.marketscreener.com/quote/stock/CATL-CONTEMPORARY-AMPEREX-44486738/valuation/"
MSP = "MarketScreener Panasonic Holdings 估值頁（資料商彙整賣方預估；3 月決算；頁面報價 2026-10-16 3,957 日圓；EBITDA FY2027／3 1,068,086、FY2028／3 1,225,415 百萬日圓）https://www.marketscreener.com/quote/stock/PANASONIC-HOLDINGS-CORPOR-6492473/valuation/"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
L4 = "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx"
L6 = "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx"
L1 = "physical_ai/lines/smart_car/dist/20261116_智慧車單位經濟_v0.1.xlsx"

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))
def fam3(fam, lab, u, vals, tag, s1, s2b="", inc=""):
    for s, v in zip(SC, vals):
        inp(f"{fam}_{s}", f"情境 {s}：{lab}", u, vals[2] if s == "B" else None, v, vals[0] if s == "B" else None, tag, s1,
            (s2b + "；" if s2b else "") + "情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else "A／C 以 B 上下設定", inc)

sec("A. FY2026 前三季實績（十億韓元；公司 2026 年起的口徑：營收含北美生產補助）")
inp("act_9m_rev", "營收 FY2026 前三季（含北美生產補助）", "十億韓元", None, "=6555.0+7560.2+9643.4", None, "Derived", f"三季相加（6,555.0＋7,560.2＋9,643.4）：{PRQ2}；{PRQ3}", "各季為公司公告值；相加為 Derived。資料商三季合計 23,758.6，相符")
inp("q3_rev", "營收 2026 年第三季（第四季的基期）", "十億韓元", None, 9643.4, None, "Verified", PRQ3 + "：9 兆 6,434 億韓元", "")
inp("act_9m_inc", "北美生產補助 FY2026 前三季（計入營收）", "十億韓元", None, "=319.8+241.0+416.9", None, "Derived", f"第一季 319.8＝公司口徑營收 6,555.0 − 資料商不含補助營收 6,235.2；第二季 241.0（{PRQ2}）；第三季 416.9（{PRQ3}）", "第一季補助金額公司新聞稿原文未找到，為推導值")
inp("act_9m_opi", "營業利益 FY2026 前三季", "十億韓元", None, "=-207.8+113.3+756.0", None, "Derived", f"−207.8、113.3、756.0：{PRQ2}；{PRQ3}", "第三季含電動車客戶補償金（一次性，金額未揭露：" + ZDN + "）")
inp("act_9m_gp", "毛利 FY2026 前三季", "十億韓元", None, "=921.590+1865.055+2263.119", None, "Derived", SAI, "資料商季度值相加（第二季含第一季補助的追補）")
inp("act_9m_pbt", "稅前利益 FY2026 前三季", "十億韓元", None, "=-858.602-127.848-231.155", None, "Derived", SAI, "含匯兌、衍生商品、資產處分損失與減損")
inp("act_9m_tax", "所得稅 FY2026 前三季", "十億韓元", None, "=85.432+200.796+65.751", None, "Derived", SAI, "")
inp("act_9m_nci", "歸屬非控制權益淨利 FY2026 前三季", "十億韓元", None, "=-268.054+48.811+184.625", None, "Derived", SAI, "第一季合資公司虧損由少數股東分攤（負值）")
inp("act_9m_da", "折舊攤銷 FY2026 前三季", "十億韓元", None, "=1071.196+1240.251+1211.486", None, "Derived", SAI, "")
inp("h1_rev", "營收 2026 年上半年", "十億韓元", None, 14115.2, None, "Verified", PRQ2 + "：14 兆 1,152 億韓元", "")
inp("ess_h1_shr", "ESS 占 2026 年上半年營收（公司稱「20% 後半」）", "%", 0.25, 0.275, 0.29, "Interested-party", DDQ2 + "；" + PRQ2, "公司只給文字區間，未給金額；分母是否含補助未說明。ESS 金額為推導值", CO)
inp("ess_q2w", "ESS 上半年營收中第二季所占比例（＝1.3 ÷ 2.3）", "%", None, "=1.3/2.3", None, "Derived", PRQ2 + "：第二季 ESS 季增 30% 以上", "以季增 30% 推第一、二季拆分")
inp("ess_q3g", "ESS 營收 2026 年第三季季增", "%", 0.30, 0.50, 0.60, "Interested-party", DDQ2 + "：公司預期第三季 ESS 出貨季增 50% 以上", "出貨量指引，非營收實績；第三季 ESS 營收金額未揭露", CO)

sec("B. 命題模組一：ESS 電池營收（情境 A／B／C；韓元口徑）")
fam3("ess_q4g", "ESS 營收 2026 年第四季季增", "%", (0.45, 0.40, 0.25), "Interested-party", KT + "：公司預期第四季 ESS 出貨季增約 40%", "出貨量指引", CO)
fam3("g_ess_nx", "ESS 營收年增 FY2027", "%/年", (0.65, 0.45, 0.20), "Assumed",
     "北美 ESS 產能 2026 年底 50GWh 以上、2027 年底 70GWh 以上；至 2028 年的計畫產能對應供貨大多已簽訂（" + PRQ3 + "；" + INW + "）；ESS 受注殘高約 160GWh（" + SMM + "）", "基準使 FY2027 約等於 2026 年第四季年化水準的九成多；ESS 每 kWh 售價未揭露")
fam3("g_ess_lt", "ESS 營收年增 FY2028–FY2032 每年", "%/年", (0.15, 0.08, 0.0), "Assumed", "2029 年以後的供貨仍在洽談（" + INW + "）；無公司量化指引", "")

sec("C. 電動車與小型電池營收（情境 A／B／C；韓元口徑）與 2026 年第四季合併營收")
fam3("gq4", "合併營收 2026 年第四季季增（含補助）", "%", (0.13, 0.10, 0.05), "Interested-party", KT + "；" + INW + "：公司預期第四季營收約季增 10%", "", CO)
fam3("g_ev_nx", "電動車與小型電池營收年增 FY2027", "%/年", (0.12, 0.05, -0.05), "Assumed",
     "公司預期 2027 年各事業營收成長（46 系列、策略客戶 2170、中低價軟包；" + INW + "；" + ZDN + "）；美國電動車購車抵減已取消、韓元升值為逆風", "無公司量化指引")
fam3("g_ev_lt", "電動車與小型電池營收年增 FY2028–FY2032 每年", "%/年", (0.08, 0.04, 0.0), "Assumed", "46 系列受注 440GWh 以上（" + INW + "）；FY2023–FY2025 不含補助營收年減 24%、8%", "")

sec("D. 北美生產補助（美國稅法 45X；2026 年起公司計入營收）＝適用出貨 GWh × 每 kWh 抵減 × 匯率 × 法定遞減")
fam3("inc_q4", "北美生產補助 2026 年第四季", "十億韓元", (600.0, 520.0, 450.0), "Assumed", "第三季 416.9；公司預期第四季 ESS 出貨季增約 40%（" + PRQ3 + "；" + KT + "）", "")
fam3("gwh_fy27", "適用補助的北美出貨量 FY2027", "GWh", (62.0, 50.0, 38.0), "Assumed",
     "第三季補助 416.9 ÷ 匯率 ÷ 每 kWh 45 美元 ≈ 6.9GWh（年化約 28GWh，Derived）；北美 ESS 產能 2027 年底 70GWh 以上、圓柱 20GWh 以上（" + PRQ3 + "）", "公司未揭露適用 GWh；非禁止外國實體材料比重要求 2027 年趨嚴（" + INW + "）")
fam3("gwh_g", "適用補助的北美出貨量年增 FY2028–FY2029（FY2030 起持平）", "%/年", (0.15, 0.08, 0.0), "Assumed", "2029 年以後的 ESS 供貨仍在洽談；無公司指引", "")
inp("cred_kwh", "每 kWh 補助（電池芯 35 美元＋模組 10 美元）", "US$/kWh", 35.0, 45.0, None, "Derived", CRS + "（電池芯 35 美元）", "模組 10 美元為法條 45X(b)(1)(L)，本輪未回原文核對；低＝只領電池芯。客戶分享補助的比例未揭露")
inp("ph_fy30", "法定遞減：2030 年適用比例", "%", None, 0.75, None, "Verified", CRS, "")
inp("ph_fy31", "法定遞減：2031 年適用比例", "%", None, 0.50, None, "Verified", CRS, "")
inp("ph_fy32", "法定遞減：2032 年適用比例（2033 年起為 0，終值不含補助）", "%", None, 0.25, None, "Verified", CRS, "")
inp("tail_45x", "尾端事件：補助提前取消或資格不符，FY2028 起補助一次性變動", "%", -0.50, 0.0, None, "Assumed", "修法或非禁止外國實體材料比重不符的風險（" + CRS + "）", "基準 0；低案 −50% 只作尾端敏感度（個股模型原則第 10 節第 19 條）")
inp("fx_usd", "韓元兌美元（補助與人形子列換算用）", "KRW/US$", 1250.0, 1334.79, 1450.0, "Verified", YCL + "：KRW=X 2026-11-20 收盤 1,334.79", "低／高為 Assumed；不用於產品營收（產品營收成長率為韓元口徑，匯率影響併入成長區間）")

sec("E. 命題模組二：人形機器人電池＝線 2b 全球出貨 × 每台 kWh × 每 kWh 價格 × LG Energy Solution 份額 × 匯率（命題子列）")
SHIP = {2027: (59813.9512488488, 95502.4511385826, 139201.35065489), 2028: (89442.7190999916, 165831.23951777, 258360.213655276), 2029: (133748.060995284, 287950.724532662, 479521.209284006),
        2030: (200000.0, 500000.0, 890000.0), 2031: (275945.932292243, 715484.540552628, 1324630.27448537), 2032: (380730.787743176, 1023836.25553961, 1971511.64503729)}
for y, (lo_, b_, hi_) in SHIP.items():
    for s, v, cl in zip(SC, (hi_, b_, lo_), "EDC"):
        inp(f"ship_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形機器人出貨 {y}（線 2b）", "台", None, v, None, "Derived", f"{L4} 下游取數!{cl}{35 + y - 2027}（SHIP_{y}；A＝高、B＝基準、C＝低）", "全球、含小型機")
inp("kwh_bot", "人形機器人每台電池容量", "kWh/台", 2.0, 2.3, 3.0, "Derived", f"{L4} 下游取數!C29:E29（Q_BATTERY_KWH；全尺寸）", "全尺寸口徑套到含小型機的全球出貨，為上緣讀法")
inp("usd_kwh_bot", "人形機器人電池每 kWh 價格", "US$/kWh", 100.0, 130.0, 200.0, "Derived", f"{L4} 下游取數!C24:E24（P_BATTERY_KWH；2026）", "線模型只給 2026 年值；本模型各年沿用，不另設降價")
for s, v, lo, hi in (("A", 0.30, None, None), ("B", 0.15, 0.05, 0.30), ("C", 0.05, None, None)):
    inp(f"shr_{s}", f"情境 {s}：LG Energy Solution 在人形機器人電池的份額", "%", lo, v, hi, "Assumed",
        "公司稱向 6 家主要人形機器人客戶供應圓柱電池、樣品供應中並準備量產，金額與客戶名稱未揭露（" + TF + "；" + PR25 + "）", "份額未找到：區間 5–30% 無獨立證據；子列規模極小（見 Val），結論不靠它")

sec("F. 損益表結構（標準損益表；K-IFRS 合併）")
fam3("q4op", "2026 年第四季營業利益（含補助）", "十億韓元", (650.0, 500.0, 300.0), "Assumed",
     "第三季 756.0（不含補助 339.1，含一次性客戶補償金）；公司稱第四季一次性利益消失、新 ESS 產線初期固定費增加，獲利走弱（" + KT + "；" + ZDN + "）", "")
fam3("xm_near", "不含補助的營業利益率 FY2027（FY2028 取本列與長期值平均）", "%", (0.04, 0.02, 0.0), "Assumed",
     "不含補助營業利益率：FY2023 4.4%、FY2024 −3.5%、FY2025 −1.3%、FY2026 前三季 −1.4%（第一季 −8.5%、第二季 −1.7%、第三季 +3.7% 含一次性；Derived，" + SAI + "；" + HRD + "）；公司目標第四季起 ESS 不靠補助獲利（" + DDQ2 + "）", "")
fam3("xm_long", "不含補助的營業利益率 FY2029 起", "%", (0.08, 0.05, 0.02), "Assumed",
     "FY2021–FY2023 約 4.3%–4.7%（FY2021、FY2022 無補助）為歷來最高（Derived，" + SAI + "）；高案 8% 沒有歷史先例", "承重輸入：2033 年起補助歸零，終值只剩這個利益率")
inp("xm_add", "不含補助的營業利益率加減（三情境同時；FY2029 起）", "pt", -0.02, 0.0, 0.05, "Assumed", "只用於敏感度與反解（三情境同動）", "基準 0")
inp("opex_q4", "2026 年第四季營業費用（銷管、研發與其他營業收支淨額）", "十億韓元", None, 1500.0, None, "Assumed", "前三季各為 1,449.1、1,432.0、1,507.1（毛利 − 營業利益；Derived，" + SAI + "）", "只決定 FY2026 毛利與營業費用的拆分，不影響營業利益與目標價，故不設區間")
inp("opex_r", "營業費用 ÷ 營收 FY2027 起", "%", None, 0.17, None, "Derived", "FY2025 17.9%（含補助口徑）、FY2026 前三季 18.5%（4,388.2 ÷ 23,758.6）（" + SAI + "）", "只決定毛利與營業費用的拆分；營業利益由利益率與補助推導，對目標價沒有影響，故不設區間")
inp("nonop_q4", "2026 年第四季業外收支淨額（利息、匯兌、衍生商品、資產處分與減損）", "十億韓元", -900.0, -350.0, -150.0, "Assumed", "前三季各為 −331.1、−560.9、−987.2（稅前 − 營業利益）；利息支出淨額每季約 −250（" + SAI + "）", "第四季常有資產處分損失與減損（2025 年第四季 −1,668）")
inp("nonop_run", "業外收支淨額 FY2027 起（每年）", "十億韓元", -1500.0, -1000.0, -700.0, "Assumed", "FY2023 −119.8、FY2024 −226.5、FY2025 −932.0；FY2026 前三季利息支出 887.7、利息收入 195.8（年化淨額約 −920）（" + SAI + "）", "公司稱以現金流優先償還借款（" + INW + "）")
inp("tax_w", "有效稅率（2026 年第四季起；稅前為負時所得稅以 0 計）", "%", 0.18, 0.22, 0.26, "Assumed", "FY2023 19.8%、FY2024 2.9%、FY2025 80.5%（虧損子公司未認列遞延所得稅資產）（" + SAI + "）", "北美生產補助在美國免稅，實際稅負可能較低")
inp("nci_r", "歸屬非控制權益淨利 ÷ 北美生產補助（FY2026 第四季起）", "%", 0.10, 0.25, 0.60, "Assumed",
    "FY2023 59%（400.8 ÷ 676.9）、FY2024 92%、FY2025 70%、FY2026 前三季 −4%（Derived，" + SAI + "）", "合資廠（與通用、本田、現代等）領取的補助有一部分歸合作夥伴；ESS 自有產線比重上升使比例下降。合資公司別損益未找到")

sec("G. 現金流與股東回饋")
inp("da_q4", "折舊攤銷 2026 年第四季", "十億韓元", 1180.0, 1230.0, 1280.0, "Assumed", "前三季各為 1,071.2、1,240.3、1,211.5（" + SAI + "）", "")
inp("capex_fy26", "資本支出 FY2026（有形＋無形）", "十億韓元", 5500.0, 6300.0, 6600.0, "Interested-party", PR25 + "：2026 年設備投資較前一年減少 40% 以上（FY2025 10,997.9 × 0.6 ＝ 6,598.7 為上限）；至 2026-06-30 的近四季 8,176.9（" + SAC + "）", "", CO)
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.105, 0.12, 0.135, "Derived", "含補助口徑：FY2023 6.3%、FY2024 10.7%、FY2025 13.7%、FY2026（模型）約 13.8%（" + SAI + "；" + SAC + "）", "營收成長快於折舊，比率下降")
inp("cx_near", "資本支出 ÷ 營收 FY2027–FY2028", "%", 0.10, 0.13, 0.17, "Assumed", "FY2023 29.1%、FY2024 46.2%、FY2025 43.4%、FY2026（模型）約 18%；公司稱主要投資大多已執行、支出遞減（" + INW + "）", "")
inp("cx_long", "資本支出 ÷ 營收 FY2029 起", "%", 0.09, 0.11, 0.14, "Assumed", "長期以略低於折舊率設定（既有產線轉作 ESS，新增投資有限）", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.15, 0.25, 0.42, "Derived", "2025 年底（應收 4,841.5＋存貨 4,350.4 − 應付 2,152.8）÷ 含補助營收 ＝ 27.8%；2026 年前九個月增加 3,833.7 ÷ 年化營收增量約 9,050 ＝ 42%（Derived，" + SAB + "）", "基準取存量比率略下；高案取 2026 年流量比率")
inp("payout", "股利支付率（占前一年歸屬母公司淨利）", "%", None, 0.0, None, "Verified", SAS + "：無股利紀錄", "公司上市以來未配息；只用於收支關卡")

sec("H. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30，資料商）")
inp("px", "股價（2026-11-20 收盤，韓元）", "韓元", None, 299500.0, None, "Verified", YCL + "：373220.KS 2026-11-20 收盤 299,500", "未還原股利（公司無股利）。資料商頁面價：2026-09-23 350,500、2026-11-27 316,500")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通股數", "百萬股", None, 234.0, None, "Verified", SAS + "：234.00 百萬股（2026-09-30 資產負債表頁 233.98）", "庫藏股極少；無可轉債紀錄（未回事業報告書核對）")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_out", None, "Derived", "＝上列", "")
inp("cash_v", "現金及約當現金＋短期金融商品（2026-09-30）", "十億韓元", None, "=4262.381+0.375", None, "Verified", SAB, "")
inp("debt_v", "借款與公司債（短期 3,054.2＋一年內到期 3,656.1＋長期 16,342.7；2026-09-30）", "十億韓元", None, "=3054.175+3656.080+16342.674", None, "Verified", SAB, "")
inp("lease_v", "租賃負債（流動 204.5＋非流動 2,338.4）", "十億韓元", None, "=204.487+2338.352", None, "Verified", SAB, "")
inp("nci_v", "非控制權益帳面值（2026-09-30）", "十億韓元", None, 7121.054, None, "Verified", SAB, "合資公司少數股東權益；DCF 與 Comparable 都以帳面值從企業價值扣除（兩家電池模型統一口徑）")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("rf", "無風險利率（南韓 10 年期公債）", "%", None, 0.0383, None, "Verified", KTB, "2026-11-23 值，距股價日 1 個交易日")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "南韓國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "Damodaran 南韓（Aa2）約 0.5–0.7%（本輪未回原文核對：不作 Verified）", "")
inp("beta", "β（自身與同業 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*0.98+0.33,0.67*MEDIAN(0.47,1.75,0.87)+0.33)", "=E{r}+0.3", "Derived",
    f"資料商 5 年 β：LG Energy Solution 0.98（{SAS}）、寧德時代 0.47、Samsung SDI 1.75、Panasonic 0.87（{PCAT}；{PSDI}；{PPAN}）", "Blume 0.67β＋0.33；兩來源＝自身與同業中位數；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, 0.05, None, "Derived", "FY2026 前三季利息支出 887.7 × 4/3 ÷ 平均有息負債約 24,050 ≈ 4.9%（" + SAI + "；" + SAB + "）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業 EV/EBITDA × 相對倍數係數）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")



# ---------------- 同業：對方模型（只讀其 dist 成品的 In 頁與情境 B FY2027 EBITDA；兩家互為同業，共用同一組倍數證據） ----------------
def _peer_model(folder):
    """讀 physical_ai/<folder>/dist/ 唯一 xlsx 的 In 頁基準值（E 欄）與情境 B FY2027 EBITDA（Val 頁具名 ebitda27_b；舊版以 PL 標籤回推）。"""
    import glob as _g
    fs = sorted(_g.glob(os.path.join(ROOT, "physical_ai", folder, "dist", "*.xlsx")))
    assert len(fs) == 1, fs
    wb_ = openpyxl.load_workbook(fs[0], data_only=True)
    inv_ = {r[0]: r[4] for r in wb_["In"].iter_rows(values_only=True) if isinstance(r[0], str)}
    # 對方模型的成品可能還停在上週收盤（三檔互讀，每週只建一輪）：現價改讀這一輪的收盤檔（2026-12-26）
    if os.environ.get("WEEKLY_PX_FILE"):
        import csv as _c
        _px = {r["symbol"]: float(r["close"]) for r in _c.DictReader(open(os.environ["WEEKLY_PX_FILE"], encoding="utf-8"))}
        inv_["px"] = _px.get({"lges": "373220.KS", "samsung_sdi": "006400.KS"}[folder], inv_["px"])
    eb = None
    P_ = wb_["PL"]; hb = op = da = ebr = rvr = epr = None
    for r in range(1, P_.max_row + 1):
        v = P_.cell(r, 1).value
        if v == "情境 B（基準）": hb = r; continue
        if hb and v == "情境 C（保守）": break
        if hb and isinstance(v, str):
            if v.startswith("EBITDA"): ebr = r
            if v == "營業利益": op = r
            if v == "折舊攤銷": da = r
            if v.startswith("營收（合併") and rvr is None: rvr = r
            if v.startswith("EPS") and v != "EPS 年增率": epr = r
    if "ebitda27_b" in wb_.defined_names:
        sh_, ref = list(wb_.defined_names["ebitda27_b"].destinations)[0]
        eb = wb_[sh_][ref.replace("$", "")].value
    if eb is None:
        eb = P_.cell(ebr, 7).value if ebr else P_.cell(op, 7).value + P_.cell(da, 7).value
    return dict(file=os.path.relpath(fs[0], ROOT), ebitda=float(eb), rev26=float(P_.cell(rvr, 6).value), eps27=float(P_.cell(epr, 7).value), **inv_)

PM = _peer_model("samsung_sdi")     # Samsung SDI 模型（physical_ai/samsung_sdi/）
SDI_EV = PM["px"] * PM["sh_v"] / 1000 - PM["cash_v"] + PM["debt_v"] + PM["lease_v"] + PM["nci_v"] - PM["sdc_sh"] * PM["sdc_px"] / 1000 * (1 - PM["sdc_disc"])
EVM = {"cat": (900.61 - 1110 * (1 - 227.779999 / 237.60)) / 152.48,
       "pan": (9860 - 9250 * (1 - 2687 / 3963)) / (0.25 * 1068.086 + 0.75 * 1225.415),
       "sdi": SDI_EV / PM["ebitda"]}
EV_MED = statistics.median(EVM.values()); EV_HIST = statistics.median([36.02, 25.65, 29.84, 23.94])
sec("I. 同業 EV/EBITDA（兩家電池模型統一口徑：分子＝2026-11-20 收盤的企業價值，分母＝同業 FY2027 前瞻 EBITDA；同業組與 samsung_sdi 模型相同，對方以對方模型 In 頁數字計）")
inp("evm_cat", "EV/EBITDA：寧德時代 300750.SZ（2026-11-20 企業價值 ÷ FY2027 前瞻 EBITDA）", "x", None, "=(900.61-1110*(1-227.779999/237.60))/152.48", None, "Derived",
    PCAT + "：企業價值 900.61、市值 1,110（十億人民幣，頁面價 237.60）；" + YCL + "：227.78；" + MSC,
    "企業價值以市值變動調整到 2026-11-20、淨現金沿用頁面最近一期；分母為資料商彙整的 FY2027 EBITDA 預估（頁面 2026-10-26，未隨股價更新）；中國會計準則；少數股東權益是否計入企業價值未載明", DV)
inp("evm_pan", "EV/EBITDA：Panasonic Holdings 6752.T（2026-11-20 企業價值 ÷ 曆年 2027 前瞻 EBITDA）", "x", None, "=(9860-9250*(1-2687/3963))/(0.25*1068.086+0.75*1225.415)", None, "Derived",
    PPAN + "：企業價值 9.86 兆、市值 9.25 兆日圓（頁面價 3,963）；" + YCL + "：2,687；" + MSP,
    "整家公司口徑（綜合電機，電池只是其中一個事業；Panasonic Energy 分部的倍數未取得）。3 月決算，以 FY2027／3 × 0.25＋FY2028／3 × 0.75 換算為曆年 2027。預估頁面早於 10-16 之後 32% 的股價下跌，EBITDA 預估可能已下修（倍數偏低的風險）", DV)
inp("evm_sdi", "EV/EBITDA：Samsung SDI 006400.KS（samsung_sdi 模型 In 頁同一組數字 ÷ 其情境 B FY2027 EBITDA）", "x", None,
    f"=({PM['px']:.0f}*{PM['sh_v']:.4f}/1000-{PM['cash_v']:.3f}+{PM['debt_v']:.3f}+{PM['lease_v']:.3f}+{PM['nci_v']:.3f}-{PM['sdc_sh']:.6f}*{PM['sdc_px']:.0f}/1000*(1-{PM['sdc_disc']:.4f}))/{PM['ebitda']:.3f}", None, "Derived",
    f"{PM['file']}：In 頁 px {PM['px']:,.0f}、sh_v {PM['sh_v']:,.2f}、cash_v {PM['cash_v']:,.1f}、debt_v {PM['debt_v']:,.1f}、lease_v {PM['lease_v']:,.1f}、nci_v {PM['nci_v']:,.1f}、三星顯示持股（sdc_sh × sdc_px × (1 − sdc_disc)）；Val 頁情境 B FY2027 EBITDA {PM['ebitda']:,.1f}",
    "企業價值＝市值＋借款與公司債＋租賃 − 現金＋非控制權益帳面 − 三星顯示持股（非營業資產，EBITDA 不含其權益法損益）；分母為對方模型的情境 B 預估（不是資料商共識），不另取資料商值。兩家互為同業、共用同一組倍數證據，兩家評等不算兩條獨立證據")
inp("ev_med", "同業 EV/EBITDA 中位數（寧德時代、Panasonic、Samsung SDI 3 家；樣本 3 家、其中 1 家互為同業）", "x", "=MIN(evm_cat,evm_pan,evm_sdi)", "=MEDIAN(evm_cat,evm_pan,evm_sdi)", "=MAX(evm_cat,evm_pan,evm_sdi)", "Derived",
    "3 家中位數；同業數少、不做迴歸（少於約 8 家）", "低＝寧德時代、高＝Samsung SDI（互為同業）；中位數落在 Panasonic 整家公司口徑。SK On（未上市）、億緯鋰能、國軒高科收盤檔沒有：報價日未找到")
inp("ev_hist", "LG Energy Solution 自身年底 EV/EBITDA：FY2022–FY2025 中位數（36.02、25.65、29.84、23.94）", "x", None, "=MEDIAN(36.02,25.65,29.84,23.94)", None, "Derived",
    SAS + "：EV/EBITDA FY2022 36.02、FY2023 25.65、FY2024 29.84、FY2025 23.94；2026-11-27 頁面 21.37", "上市僅四個年度；流通在外比例約兩成（母公司持股近八成）。只進 Val 頁替代倍數顯示列與相對倍數係數的高案", DV)
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, "=ev_hist*ebw27/(ev_med*ebw28)", "Assumed", "1.00（兩家電池模型統一不調整；缺同業歷年 EV/EBITDA，無法計算 LG Energy Solution 對同業的歷史相對倍數）",
    "高＝自身四年中位數 ÷ 同業現行中位數（口徑不對稱）。列為承重輸入（第 10 節第 18、47 條）")
inp("ev_self", "LG Energy Solution 現行 EV/EBITDA（資料商近四季，換算至 2026-11-20）", "x", None, "=(102.52-74.06*(1-299500/316500))*21.47/102.52", None, "Derived",
    SAS + "：企業價值 102.52 兆、市值 74.06 兆、EV/EBITDA 21.47（頁面價 316,500）", "只作對照，不進模型", DV)
inp("pe_peer", "同業前瞻 P/E 中位數（寧德時代 10.19、Panasonic 19.17 各換算至 2026-11-20；Samsung SDI＝samsung_sdi 模型現價 ÷ 其情境 B FY2027 EPS）", "x", None, f"=MEDIAN(10.19*227.779999/237.6,{PM['px']:.0f}/{PM['eps27']:.2f},19.17*2687/3963)", None, "Derived",
    f"{PCAT}；{PM['file']}；{PPAN}", "只作對照，不進模型（本模型 Comparable 用 EV/EBITDA：FY2027 EPS 受非控制權益與利息影響大，本益比不穩定）", DV)
inp("cons_tp", "賣方平均目標價（30 位；資料商頁面 2026-11-27，第三季財報後）", "韓元", None, 480556.67, None, "Interested-party", SAS, "只作對照，不進模型", DV)
inp("cons_rev27", "資料商共識：FY2027 營收（頁面 2026-09-23；財報前，只作歷史對照）", "十億韓元", None, 40230.0, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("cons_eps27", "資料商共識：FY2027 EPS（頁面 2026-09-23；財報前，只作歷史對照）", "韓元", None, 7850.0, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("cons_op26", "資料商共識：FY2026 營業利益（28 位；頁面 2026-09-23；財報前，只作歷史對照）", "十億韓元", None, 996.07, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("gd_g26", "公司指引：FY2026 營收年增（含補助；35%–40% 的中點）", "%", None, 0.375, None, "Interested-party", KT + "：全年營收成長目標由「10% 中段到 20%」上調至 35–40%", "只作對照，不進模型", CO)
inp("gd_cap27", "公司目標：北美 ESS 產能 2027 年底（70GWh 以上）＋圓柱 20GWh 以上", "GWh", None, 90.0, None, "Interested-party", PRQ3, "只作對照，不進模型；產能不等於適用補助的出貨量", CO)
inp("ess_px", "ESS 每 kWh 營收（只用於 Recon 換算隱含出貨量）", "US$/kWh", None, 200.0, None, "Analogy", "類比對象：北美電網級儲能系統含貨櫃與系統整合的報價區間約 150–250 美元（未逐一查證）", "只作對照，不進模型；公司未揭露 ESS 每 kWh 售價", "")

FAMS = [("ess_q4g", "ESS 營收 2026 年第四季季增"), ("g_ess_nx", "ESS 營收年增 FY2027"), ("g_ess_lt", "ESS 營收年增 FY2028–FY2032"),
        ("gq4", "合併營收 2026 年第四季季增"), ("g_ev_nx", "電動車與小型電池營收年增 FY2027"), ("g_ev_lt", "電動車與小型電池營收年增 FY2028–FY2032"),
        ("inc_q4", "北美生產補助 2026 年第四季"), ("gwh_fy27", "適用補助的北美出貨量 FY2027"), ("gwh_g", "適用補助的北美出貨量年增 FY2028–FY2029")] + \
       [(f"ship_fy{str(y)[2:]}", f"全球人形機器人出貨 {y}（線 2b）") for y in SHIP] + \
       [("shr", "LG Energy Solution 人形機器人電池份額"), ("q4op", "2026 年第四季營業利益"), ("xm_near", "不含補助的營業利益率 FY2027"), ("xm_long", "不含補助的營業利益率 FY2029 起")]
FAMFMT = {"inc_q4": "n0", "gwh_fy27": "n0", "q4op": "n0"}

KEYS = ["c_ess", "c_ev", "hum", "c_prod", "c_inc", "c_seg", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "op_x", "xm", "nonop", "pbt", "tax", "nit", "nci", "ni", "nim",
        "sh", "eps", "nig", "da", "ebitda", "cx", "dwc", "fcff", "div", "fcfad", "gwh", "ship"]
LAB = ["產品：ESS 電池（不含補助）", "產品：電動車與小型電池（不含補助；軟包、方形、圓柱）", "產品：人形機器人電池（命題子列；線 2b 出貨 × 每台 kWh × 單價 × 份額）", "產品營收小計（不含北美生產補助）",
       "北美生產補助（美國稅法 45X；2026 年起計入營收）", "能源解決方案營收（單一應報導部門；含北美生產補助）", "營收（合併）",
       "檢查：產品三子列合計 − 產品營收小計（應為 0）", "檢查：分部合計 − 合併營收（應為 0）",
       "營收年增率", "營業成本", "毛利", "毛利率", "營業費用（銷管、研發與其他營業收支淨額）", "營業利益", "營業利益率", "其中：不含補助的營業利益", "參考：不含補助的營業利益率（÷ 產品營收）",
       "業外收支淨額", "稅前利益", "所得稅", "合併淨利（含非控制權益）", "歸屬非控制權益淨利", "稅後淨利（歸屬母公司）", "淨利率", "平均股數（百萬股）", "EPS（基本，韓元）", "淨利年增率",
       "折舊攤銷", "EBITDA（營業利益＋折舊攤銷）", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（前一年歸屬母公司淨利 × 支付率）",
       "自由現金流扣股利（收支關卡用）", "參考：適用補助的北美出貨量（GWh）", "參考：全球人形機器人出貨（台，線 2b）"]
ND = "未揭露"


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額十億韓元、股數百萬股、EPS 與股價韓元"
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
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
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
    H["A1"] = "Hist — 歷史財務（年度；十億韓元；K-IFRS 合併）。主來源為資料商轉載的法定財報（營收與營業利益另與公司新聞稿核對一致）；DART 事業報告書原文未逐項核對。公式只引用本頁（定義名稱 h_*）。營收以公司 2026 年起的口徑重編：原列報營收＋北美生產補助"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    S1 = "資料商損益表（網址見 Sources 頁）"; S2 = "資料商現金流量表（網址見 Sources 頁）"
    HR = [("h_prod", "產品營收（原列報營收，不含北美生產補助）", 33745.470, 25619.585, 23671.759, "Verified", S1 + "；公司新聞稿 2024：25 兆 6,196 億、2025：23 兆 6,718 億韓元"),
          ("h_inc", "北美生產補助（FY2025 以前列其他營業收益）", 676.874, 1480.020, 1646.811, "Verified", S1 + "（「其他營業費用」負值）；2025 年第四季 332.8 與公司新聞稿一致"),
          ("h_rev", "營收（2026 年口徑：含北美生產補助）", "=B3+B4", "=C3+C4", "=D3+D4", "Derived", "公司 2026 年新聞稿的前一年同期數已含補助（2025 年第二季 6,056.2＝5,565.4＋490.8、第三季 6,065.4＝5,699.9＋365.5）"),
          ("h_cogs", "營業成本", 28801.928, 22212.250, 19438.603, "Verified", S1),
          ("h_gp", "毛利（2026 年口徑）", "=B5-B6", "=C5-C6", "=D5-D6", "Derived", "＝含補助營收 − 營業成本"),
          ("h_opex", "營業費用（銷管、研發與其他營業收支淨額；＝毛利 − 營業利益）", "=B7-B9", "=C7-C9", "=D7-D9", "Derived", "銷管＋研發：FY2023 3,174.6、FY2024 3,952.4、FY2025 3,973.9"),
          ("h_op", "營業利益", 2163.234, 575.387, 1346.120, "Verified", S1 + "；公司新聞稿 2024：5,754 億、2025：1 兆 3,461 億韓元"),
          ("h_nonop", "業外收支淨額（＝稅前利益 − 營業利益）", "=B11-B9", "=C11-C9", "=D11-D9", "Derived", "含利息、匯兌、資產處分損失（FY2025 −790.7）與減損"),
          ("h_pbt", "稅前利益", 2043.460, 348.871, 414.124, "Verified", S1),
          ("h_tax", "所得稅", 405.475, 10.269, 333.321, "Verified", S1),
          ("h_nit", "合併淨利（含非控制權益）", 1637.985, 338.602, 80.803, "Verified", S1),
          ("h_nci", "歸屬非控制權益淨利", 400.805, 1357.343, 1153.613, "Verified", S1),
          ("h_ni", "稅後淨利（歸屬母公司）", 1237.180, -1018.741, -1072.810, "Verified", S1),
          ("h_eps", "基本 EPS（韓元）", 5287.09, -4353.59, -4584.66, "Verified", S1),
          ("h_sh", "加權平均股數（百萬股）", 234.0, 234.0, 234.0, "Verified", S1),
          ("h_da", "折舊攤銷", 2171.935, 2887.685, 3457.877, "Verified", S2),
          ("h_cx", "資本支出（有形＋無形資產取得）", "=9923.051+100.812", "=12399.017+110.707", "=10833.917+163.989", "Verified", S2),
          ("h_wc", "營運資金變動（現金流量表：應收＋存貨＋應付＋其他）", "=-224.336+1934.269-926.531-1060.381", "=665.247+984.159-923.897-34.108", "=1110.472+333.248-578.672-1230.041", "Verified", S2 + "（負值＝營運資金增加）")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(k + "_fy23", f"Hist!$B${i}"); dn(k + "_fy24", f"Hist!$C${i}"); dn(k + "_fy25", f"Hist!$D${i}")
    H.cell(22, 1, "註：ESS、電動車、小型電池的產品別營收金額公司未揭露（只在法說給占比文字）；每股股利：無（上市以來未配息）")
    H.column_dimensions["A"].width = 56

    # ---------------- Q（官方分部對帳） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方應報導部門（單一：能源解決方案）營收（十億韓元）。分部對帳：產品營收＋北美生產補助 − 合併營收（季度值來源單位不同，四捨五入到十億韓元後應為 0）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "Q1'26", "Q2'26", "Q3'26", "前三季'26", "標記", "來源", "來源誘因"])
    def qrow(i, lab, vals, tag, src, inc="發行公司（立場：自家財報）", h=None):
        Q.cell(i, 1, lab)
        for L, v in zip("BCDEFG", vals):
            c = Q[f"{L}{i}"]; c.value = v
            if not isinstance(v, str): c.font = BLUE
        Q[f"H{i}"] = h if h else f"=SUM(E{i}:G{i})"
        Q.cell(i, 9, tag); Q.cell(i, 10, src); Q.cell(i, 11, inc)
    qrow(3, "產品營收（不含北美生產補助）", ("=h_prod_fy23", "=h_prod_fy24", "=h_prod_fy25", 6235.186, "=7560.2-241.0", "=9643.433-416.9"), "Verified", "年度：資料商與公司新聞稿；第一季：資料商；第二、三季＝公司營收 − 補助（Herald：第三季不含補助營收 9.23 兆）")
    qrow(4, "北美生產補助", ("=h_inc_fy23", "=h_inc_fy24", "=h_inc_fy25", "=6555.0-6235.186", 241.0, 416.9), "Verified", "公司新聞稿（第二、三季）；第一季＝公司營收 − 資料商不含補助營收（Derived）")
    Q.cell(5, 1, "能源解決方案營收（分部合計）")
    for L in "BCDEFGH": Q[f"{L}5"] = f"=SUM({L}3:{L}4)"
    qrow(6, "合併營收（公司 2026 年口徑）", ("=h_rev_fy23", "=h_rev_fy24", "=h_rev_fy25", 6555.0, 7560.2, 9643.4), "Verified", "公司新聞稿（2026 各季）；年度為重編值（Derived，見 Hist 頁）")
    Q.cell(7, 1, "差額：分部合計 − 合併營收（未四捨五入；來源單位不同）")
    Q.cell(8, 1, "檢查：分部合計 − 合併營收，四捨五入到十億韓元（應為 0）")
    for L in "BCDEFGH":
        Q[f"{L}7"] = f"={L}5-{L}6"; Q[f"{L}8"] = f"=ROUND({L}5-{L}6,0)"
    qrow(9, "合併營業利益", ("=h_op_fy23", "=h_op_fy24", "=h_op_fy25", -207.8, 113.3, 756.0), "Verified", "公司新聞稿", h="=act_9m_opi")
    Q.cell(10, 1, "不含補助的營業利益"); Q.cell(11, 1, "合併營業利益率"); Q.cell(12, 1, "不含補助的營業利益率（÷ 產品營收）"); Q.cell(13, 1, "北美生產補助占合併營收")
    Q.cell(14, 1, "歸屬非控制權益淨利"); Q.cell(15, 1, "歸屬非控制權益淨利 ÷ 北美生產補助")
    for L, v in zip("BCDEFGH", ("=h_nci_fy23", "=h_nci_fy24", "=h_nci_fy25", -268.054, 48.811, 184.625, "=act_9m_nci")): Q[f"{L}14"] = v
    for L in "BCDEFGH":
        Q[f"{L}10"] = f"={L}9-{L}4"; Q[f"{L}11"] = f"={L}9/{L}6"; Q[f"{L}12"] = f"={L}10/{L}3"; Q[f"{L}13"] = f"={L}4/{L}6"; Q[f"{L}15"] = f"={L}14/{L}4"
        for rr_ in (11, 12, 13, 15): Q[f"{L}{rr_}"].number_format = "0.0%"
    for rr_ in (10, 11, 12, 13, 15): Q.cell(rr_, 9, "Derived")
    Q.cell(14, 9, "Verified"); Q.cell(14, 10, "資料商損益表")
    Q.cell(16, 1, "註：公司為單一應報導部門（未回事業報告書原文核對）；ESS、電動車、小型電池的產品別營收金額未揭露，法說只給文字（2026 年上半年 ESS 占營收「20% 後半」）。2026 年起公司把北美生產補助計入營收，前一年同期數同步重編；資料商季度值把補助集中在特定季認列，故季度用公司新聞稿值")
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：單一應報導部門之下的產品子列（ESS、電動車與小型電池、人形機器人電池命題子列）＋北美生產補助 → 標準損益表（K-IFRS 合併）→ 現金流（十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）"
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
            w("chk1", f"=IF(ISNUMBER({cell('c_ess')}),ROUND({cell('c_ess')}+{cell('c_ev')}+{cell('hum')}-{cell('c_prod')},6),0)")
            w("chk2", f"=ROUND({cell('c_seg')}-{cell('rev')},6)")
            w("c_seg", f"={cell('c_prod')}+{cell('c_inc')}"); w("rev", f"={cell('c_seg')}")
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("gr", f"={cell('rev')}/{prev('rev')}-1" if y > 2023 else '="未找到"')
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")" if y > 2023 else '="未找到"')
            w("op_x", f"={cell('op')}-{cell('c_inc')}"); w("xm", f"={cell('op_x')}/{cell('c_prod')}")
            w("eps", f"={cell('ni')}/{cell('sh')}*1000"); w("ebitda", f"={cell('op')}+{cell('da')}")
            if y <= 2025:
                yy = "fy" + str(y)[2:]
                for k, hk in (("c_prod", "prod"), ("c_inc", "inc"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("nonop", "nonop"), ("pbt", "pbt"), ("tax", "tax"),
                              ("nit", "nit"), ("nci", "nci"), ("ni", "ni"), ("sh", "sh"), ("da", "da"), ("cx", "cx")):
                    w(k, f"=h_{hk}_{yy}")
                w("c_ess", ND); w("c_ev", ND); w("hum", 0); w("eps", f"=h_eps_{yy}"); w("dwc", f"=-h_wc_{yy}")
                continue
            if y == 2026:
                w("c_inc", f"=act_9m_inc+inc_q4_{s}")
                w("c_prod", f"=act_9m_rev+q3_rev*(1+gq4_{s})-{cell('c_inc')}")
                w("c_ess", f"=h1_rev*ess_h1_shr*(1+ess_q2w*(1+ess_q3g)*(2+ess_q4g_{s}))")
                w("hum", 0); w("c_ev", f"={cell('c_prod')}-{cell('c_ess')}-{cell('hum')}")
                w("op", f"=act_9m_opi+q4op_{s}")
                w("opex", "=act_9m_gp-act_9m_opi+opex_q4"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("nonop", "=act_9m_pbt-act_9m_opi+nonop_q4"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"=act_9m_tax+MAX(0,{cell('pbt')}-act_9m_pbt)*tax_w"); w("nit", f"={cell('pbt')}-{cell('tax')}")
                w("nci", f"=act_9m_nci+nci_r*inc_q4_{s}"); w("ni", f"={cell('nit')}-{cell('nci')}")
                w("sh", "=sh_v"); w("da", "=act_9m_da+da_q4"); w("cx", "=capex_fy26"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", 0); w("gwh", f"={cell('c_inc')}/cred_kwh/fx_usd*1000")
            else:
                w("c_ess", f"={prev('c_ess')}*(1+{'g_ess_nx' if y == 2027 else 'g_ess_lt'}_{s})")
                w("c_ev", f"={prev('c_ev')}*(1+{'g_ev_nx' if y == 2027 else 'g_ev_lt'}_{s})")
                yy = str(y)[2:]
                w("ship", f"=ship_fy{yy}_{s}"); w("hum", f"={cell('ship')}*kwh_bot*usd_kwh_bot*shr_{s}*fx_usd/1000000000")
                w("c_prod", f"={cell('c_ess')}+{cell('c_ev')}+{cell('hum')}")
                w("gwh", f"=gwh_fy27_{s}" if y == 2027 else (f"={prev('gwh')}*(1+gwh_g_{s})" if y <= 2029 else f"={prev('gwh')}"))
                ph = {2030: "*ph_fy30", 2031: "*ph_fy31", 2032: "*ph_fy32"}.get(y, "")
                w("c_inc", f"={cell('gwh')}*cred_kwh*fx_usd/1000{ph}" + ("*(1+tail_45x)" if y >= 2028 else ""))
                xm = f"xm_near_{s}" if y == 2027 else (f"(xm_near_{s}+xm_long_{s}+xm_add)/2" if y == 2028 else f"(xm_long_{s}+xm_add)")
                w("op", f"={cell('c_prod')}*{xm}+{cell('c_inc')}")
                w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("nonop", "=nonop_run"); w("pbt", f"={cell('op')}+{cell('nonop')}"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("nit", f"={cell('pbt')}-{cell('tax')}")
                w("nci", f"=nci_r*{cell('c_inc')}"); w("ni", f"={cell('nit')}-{cell('nci')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'cx_near' if y <= 2028 else 'cx_long'}*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})"); w("div", f"=payout*MAX(0,{prev('ni')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
        P.cell(R["c_ess"], 2, "FY2023–25 未揭露；FY2026＝上半年營收 × ESS 占比 ×(1＋第二季比例 ×(1＋第三季季增)×(2＋第四季季增))；FY2027 起 ×(1＋年增)")
        P.cell(R["c_ev"], 2, "FY2023–25 未揭露；FY2026＝產品營收 − ESS − 人形（殘差）；FY2027 起 ×(1＋年增)")
        P.cell(R["hum"], 2, "出貨 × 每台 kWh × 每 kWh 價格 × 份額 × 匯率；FY2026 以前已含在實績內，視為 0")
        P.cell(R["c_prod"], 2, "FY2026＝前三季營收＋第三季 ×(1＋第四季季增) − 補助；FY2027 起＝三子列合計")
        P.cell(R["c_inc"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起＝適用 GWh × 每 kWh 補助 × 匯率 × 法定遞減（2030 年 75%、2031 年 50%、2032 年 25%）")
        P.cell(R["op"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起＝產品營收 × 不含補助利益率＋北美生產補助")
        P.cell(R["gp"], 2, "FY2027 起＝營業利益＋營業費用（營業費用率 × 營收）；毛利率為推導值，不是輸入")
        P.cell(R["nonop"], 2, "利息、匯兌、衍生商品、資產處分與減損；歷史＝稅前利益 − 營業利益")
        P.cell(R["nci"], 2, "FY2026＝前三季實績＋第四季補助 × 比例；FY2027 起＝北美生產補助 × 比例")
        P.cell(R["dwc"], 2, "歷史為現金流量表營運資金變動（正值＝增加）；FY2026 起＝比率 × 營收增量")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；股票報酬未找到，不另調")
        P.cell(R["gwh"], 2, "FY2026＝補助 ÷ 每 kWh 補助 ÷ 評價日匯率（隱含值）；FY2027 起為輸入")
        for k in ("gr", "gm", "opm", "nim", "nig", "xm"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "hum", "ebitda"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)，FY2033 的 NOPAT 不含北美生產補助（2033 年起法定為 0）"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億韓元）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（借款與公司債＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(永續成長率上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30；負值＝淨負債）＝現金 − 借款與公司債 − 租賃負債"; D["B10"] = "=cash_v-debt_v-lease_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0"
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
                 ("NOPAT FY2033＝FY2032 不含補助的營業利益 ×(1 − 稅率)×(1＋g)", f"=PL!L{R['op_x']}*(1-tax_w)*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-09-30；負值＝淨負債）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 類債項目：非控制權益（帳面值）", "=nci_v"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}-B{t+7}"),
                 ("每股價值（評價日，韓元；股權價值為負時以 0 計）", f"=MAX(0,B{t+8})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-payout*MAX(0,PL!F{R['eps']})"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+3}>=0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(B{t+1}>0,B{t+2}/B{t+1}*(1+g_tv),\"N/M\")"),
                 ("終值替代法：FCFF(FY2032，扣除補助的稅後貢獻)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）",
                  f"=MAX(0,(B{t}+(G{b+5}-PL!L{R['c_inc']}*(1-tax_w))*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}-B{t+7})/sh_v*1000*(1+ke)^t_tgt-payout*MAX(0,PL!F{R['eps']})"),
                 ("未設下限的每股股權價值（評價日，韓元；可為負）", f"=B{t+8}/sh_v*1000")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6, stub=t + 6, raw=t + 15, eq=t + 8)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（權重見 In 頁，預設一半）＋ Comparable（同業 EV/EBITDA 中位數 × 相對倍數係數 × 情境 FY2028 EBITDA − 淨負債 − 非控制權益，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    CMP = lambda s, m, y="H": f"=MAX(0,{m}*PL!{y}{PR[s]['ebitda']}+dcf_nc-nci_v+DCF!B{DR[s]['stub']}+(PL!G{PR[s]['fcff']}+(1-tax_w)*PL!G{PR[s]['nonop']}-PL!G{PR[s]['div']}))/sh_v*1000"
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁；股權價值為負時以 0 計")
    r_cu = vrow("Comparable（未調整）：（同業 EV/EBITDA 中位數 × 情境 FY2028 EBITDA − 淨負債 − 非控制權益）÷ 股數", [CMP(s, "ev_med") for s in SC],
                "淨現金推到 FY2027 年底：評價日淨現金＋第四季與 FY2027 自由現金流＋稅後業外 − 股利；取用年度 FY2028（目標價時點往後 12 個月；北美生產補助接近高點，對看空偏保守）；同業倍數＝股價基準日企業價值 ÷ FY2027 前瞻 EBITDA，見 In 頁 I 節")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [CMP(s, "ev_med*rel_k") for s in SC], "rel_k＝1.00（兩家電池模型統一不調整）")
    r_ch = vrow("Comparable（改用自身 FY2022–25 年底 EV/EBITDA 中位數；不進加權）", [CMP(s, "ev_hist", "G") for s in SC], "顯示用：市場過去四年給的倍數；年底近四季口徑，所以乘目標時點的近四季＝FY2027")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ Comparable 權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    RT = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
    r_tp = one("加權目標價（韓元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權；相對倍數調整後，進加權）", f"=E{r_ca}")
    r_cmpu = one("Comparable 目標價（情境加權；未調整，同業中位數直接套用）", f"=E{r_cu}", "基準 rel_k＝1.00 時與上列相同")
    r_cmph = one("Comparable 目標價（情境加權；改用自身歷史倍數，不進加權）", f"=E{r_ch}", "顯示用")
    r_cons = one("市場共識目標價（賣方 30 位平均；資料商頁面 2026-11-27）", "=cons_tp", "只作對照（Interested-party）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", "=" + RT(f"B{r_up}"))
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（十億韓元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")      # 補充 7：跨頁範圍不重複寫工作表名
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_gint = vr; V.cell(vr, 1, "參考：收支關卡再扣稅後業外支出（利息為主）合計（十億韓元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"={'BCD'[j]}{r_gate}+SUM(PL!F{PR[s]['nonop']}:J{PR[s]['nonop']})*(1-tax_w)")
    V.cell(vr, 6, "顯示用：FCFF 不含利息；有息負債約 25.6 兆韓元，利息負擔重"); vr += 1
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_na = one("改用自身歷史倍數時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_cmph}")
    r_nau = one("改用自身歷史倍數時的上檔空間", f"=B{r_na}/px-1")
    r_nar = one("改用自身歷史倍數時的估值評等", "=" + RT(f"B{r_nau}"))
    r_flip = one("改用自身歷史倍數是否翻轉評等", f'=IF(B{r_nar}=B{r_rt},"不翻轉","翻轉：由"&B{r_rt}&"變為"&B{r_nar})')
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_mul = one("進加權的 Comparable 倍數（同業中位數 × 相對倍數係數）", "=ev_med*rel_k")
    r_eb = one("情境 B FY2027 EBITDA（十億韓元）", f"=PL!G{PR['B']['ebitda']}", "samsung_sdi 模型以本列計 LG Energy Solution 的同業倍數"); dn("ebitda27_b", f"Val!$B${r_eb}"); V[f"B{r_eb}"].number_format = "#,##0"
    r_iev = one("現價隱含企業價值（市值＋淨負債＋非控制權益）÷ 情境 B FY2027 EBITDA", f"=(px*sh_v/1000-dcf_nc+nci_v)/PL!G{PR['B']['ebitda']}", "分母：模型情境 B FY2027 EBITDA（含北美生產補助）；samsung_sdi 模型列入的 LG Energy Solution 倍數即本列")
    r_tev = one("加權目標價隱含企業價值 ÷ 情境 B FY2027 EBITDA", f"=(B{r_tp}*sh_v/1000-dcf_nc+nci_v)/PL!G{PR['B']['ebitda']}", "分母同上")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=IF(PL!G{PR['B']['eps']}>0,px/PL!G{PR['B']['eps']},\"N/M（EPS 為負）\")", "分母：模型情境 B FY2027 歸屬母公司 EPS")
    r_pe2 = one("現行 EV/EBITDA（資料商近四季，換算至 2026-11-20）÷ 同業中位數（前瞻）", "=ev_self/ev_med", "只作對照；分子為近四季、分母為前瞻，口徑不同")
    r_hum = one("實體 AI：人形機器人電池子列占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['hum']}/PL!J{PR['B']['rev']}")
    r_humop = one("實體 AI：子列占 FY2030 營業利益（情境 B；以不含補助利益率計，作為占估值比重的代理）", f"=PL!J{PR['B']['hum']}*(xm_long_B+xm_add)/PL!J{PR['B']['op']}")
    r_ess = one("ESS 電池占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['c_ess']}/PL!F{PR['B']['rev']}", "推導值：公司只揭露上半年「20% 後半」")
    r_evs = one("電動車與小型電池占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['c_ev']}/PL!F{PR['B']['rev']}", "電動車為智慧車的載體，但電池本身不含自駕內容")
    r_incs = one("北美生產補助占 FY2027 營業利益（情境 B）", f"=PL!G{PR['B']['c_inc']}/PL!G{PR['B']['op']}")
    r_tvs = one("情境 B 終值占 EV", f"=DCF!B{DR['B']['tvs']}")
    r_ban = one("橫幅：評等邊界與倍數說明", f'="只看折現現金流為 "&TEXT(B{r_dcft},"#,##0")&" 韓元；企業價值倍數法按同業中位數計為 "&TEXT(B{r_cmpt},"#,##0")&" 韓元，若改用公司自身過去四年的倍數則加權目標價 "&TEXT(B{r_na},"#,##0")&" 韓元（"&B{r_nar}&"）。距最近評等邊界 "&TEXT(B{r_dist},"0.0")&" 個百分點。"')
    r_y27 = one("年度口徑對照：Comparable 若用 FY2027 EBITDA（情境加權，韓元）", "=(" + "+".join(f"w_{s}*MAX(0,ev_med*rel_k*PL!G{PR[s]['ebitda']}+dcf_nc-nci_v)" for s in SC) + ")/sh_v*1000", "不進加權")
    r_y27t = one("年度口徑對照：用 FY2027 時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_y27}", "不進加權")
    for nm_, col_, lab_ in (("ebw27", "G", "FY2027"), ("ebw28", "H", "FY2028")):
        rw_ = one(f"情境加權 {lab_} EBITDA（十億韓元）", "=" + "+".join(f"w_{s}*PL!{col_}{PR[s]['ebitda']}" for s in SC), "把自身歷史倍數（乘 FY2027）換算成相對倍數係數用"); dn(nm_, f"Val!$B${rw_}"); V[f"B{rw_}"].number_format = "#,##0"
    for rr_ in (r_y27, r_y27t): V[f"B{rr_}"].number_format = "#,##0"
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_ess, r_evs, r_incs, r_nau, r_tvs): V[f"B{rr_}"].number_format = "0.0%"
    V[f"B{r_hum}"].number_format = "0.00%"; V[f"B{r_humop}"].number_format = "0.00%"
    for rr_ in (r_dcf, r_cu, r_ca, r_ch, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_cmph, r_cons, r_px, r_na): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, cmph=r_cmph, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, gint=r_gint, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, ch=r_ch, pd2=r_pd2, pe1=r_pe1, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk, hum=r_hum, humop=r_humop,
              ess=r_ess, evs=r_evs, incs=r_incs, na=r_na, nau=r_nau, nar=r_nar, flip=r_flip, mul=r_mul, ban=r_ban, iev=r_iev, tev=r_tev, tvs=r_tvs, vg=r_vg, y27=r_y27, y27t=r_y27t)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司指引、資料商共識、產能目標對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或賣方", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收年增（含補助同口徑）vs 公司指引 35%–40% 中點", f"=PL!F{B_['rev']}/PL!E{B_['rev']}-1", "=gd_g26", "公司指引（Interested-party）；模型由第四季季增假設推導"),
          ("FY2026 營業利益 vs 資料商共識（財報前）", f"=PL!F{B_['op']}", "=cons_op26", "共識為第三季財報前（2026-09-23 頁面），只作歷史對照；第三季營業利益為當時市場共識的兩倍多"),
          ("FY2027 營收 vs 資料商共識（財報前）", f"=PL!G{B_['rev']}", "=cons_rev27", "共識為財報前且口徑是否含補助不明，只看方向"),
          ("FY2027 EPS（歸屬母公司，韓元）vs 資料商共識（財報前）", f"=PL!G{B_['eps']}", "=cons_eps27", "同上；資料商 EPS 為調整後口徑"),
          ("FY2027 適用補助的北美出貨量（GWh）vs 公司 2027 年底北美產能目標（ESS 70＋圓柱 20）", f"=PL!G{B_['gwh']}", "=gd_cap27", "口徑不同：年底產能不等於全年出貨，且不是全部產能都適用補助；只檢查模型未超過產能"),
          ("FY2027 ESS 營收隱含出貨量（GWh；以每 kWh 200 美元換算）vs 公司 2027 年底北美 ESS 產能 70GWh", f"=PL!G{B_['c_ess']}/fx_usd/ess_px*1000", 70, "每 kWh 營收為 Analogy（未揭露）；ESS 另有中國、波蘭產線，口徑不完全相同"),
          ("同業前瞻 P/E 中位數 × 情境 B FY2027 EPS（韓元）vs 現價", f"=pe_peer*MAX(0,PL!G{B_['eps']})", "=px", "本益比交叉檢查（只作對照，不進目標價）；同業倍數為資料商口徑"),
          ("加權目標價 vs 賣方平均目標價（韓元）", "=tp", "=cons_tp", "賣方 30 位平均（2026-11-27 頁面，只作對照）；差距主要在倍數與長期利益率")]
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
    SE["A2"] = "快照基準值（加權，韓元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，韓元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, (cs["dcf"] / sens["base"]["dcf"] - 1) if sens["base"]["dcf"] else 0); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：情境專屬鍵只列情境 B 的低／高（＝情境 C／A 值）；情境 A／C 以「只看情境」案例呈現。相對倍數係數的高案＝自身四年倍數中位數 ÷ 同業現行中位數。情境的 DCF 股權價值為負時以 0 計，故部分案例對 DCF 目標價的影響被下限截斷。無區間的鍵不列案例。")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = [("全球人形機器人出貨 2027（低／基準／高）", "2b", "59,814／95,502／139,201", "台/年", "全球、含小型機；A＝高、C＝低", L4 + " 下游取數!C35:E35（SHIP_2027）", "Derived", "In ship_fy27_C／_B／_A → PL 命題子列", "一致（照取）"),
           ("全球人形機器人出貨 2028–2032（低／基準／高）", "2b", "2030：200,000／500,000／890,000；2032：380,731／1,023,836／1,971,512", "台/年", "同上；逐年照取", L4 + " 下游取數!C36:E40（SHIP_2028–SHIP_2032）", "Derived", "In ship_fy28_*–ship_fy32_*", "一致"),
           ("每台電池容量", "2b", "2.3（2–3）", "kWh/台", "全尺寸（Optimus 類）", L4 + " 下游取數!C29:E29（Q_BATTERY_KWH）", "Derived", "In kwh_bot", "一致；但全尺寸容量套到含小型機的全球出貨，子列為上緣讀法"),
           ("電池每 kWh 價格", "2b", "130（100–200）", "美元/kWh", "全尺寸，2026 年", L4 + " 下游取數!C24:E24（P_BATTERY_KWH）", "Derived", "In usd_kwh_bot", "一致；線模型未給各年電池降價路徑，本模型各年沿用 2026 年值"),
           ("LG Energy Solution 在人形電池的份額", "2b／6", "未找到", "%", "線 2b、線 6 都沒有電池份額", L6 + " 份額頁（未列電池）", "—", "shr_*（Assumed 5–30%）", "一致（線模型亦未找到）"),
           ("零組件不重複合計", "6", "不含電池", "百萬美元", "線 6 說明頁：不重複合計不含運算、電池、結構件", L6 + " 說明!A13；下游取數（零組件不重複合計 2030 列）", "Derived", "不進本模型", "未取用：線 6 沒有電池市場變數"),
           ("電動車電池需求（每車 kWh、電動車銷量）", "1b", "線模型未建立", "—", "線 1b「下游取數」只有自駕與線控底盤內容", L1 + " 下游取數", "—", "g_ev_nx_*、g_ev_lt_*（Assumed）", "自設：電動車與小型電池營收以公司實績與成長區間建模，理由是線 1b 沒有電池用量或電動車銷量變數"),
           ("ESS 需求與北美生產補助", "—", "不屬於任何實體 AI 線", "—", "資料中心與電網儲能、美國稅法 45X", "公司新聞稿與美國國會研究處（見 Sources）", "—", "g_ess_*、gwh_*、cred_kwh、ph_*", "自設：不在實體 AI 線範圍")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(rec) + 1
    RE.cell(i, 1, "實體 AI 分部比重（多角化公司；第四批補充第 5 點）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "數值", "說明"]); i += 1
    for lab, f, note in (("人形機器人電池子列占 FY2030 合併營收（情境 B）", f"=Val!B{r_hum}", "模型輸出，非獨立證據；公司稱供應 6 家人形客戶但未揭露金額"),
                         ("子列占 FY2030 營業利益（情境 B；占估值比重的代理）", f"=Val!B{r_humop}", "本模型不做分部加總估值；以營業利益占比代理占估值比重"),
                         ("ESS 電池占 FY2026 合併營收（情境 B）", f"=Val!B{r_ess}", "非實體 AI（電網與資料中心儲能）；評等主要由本項的成長與利益率決定"),
                         ("電動車與小型電池占 FY2026 合併營收（情境 B）", f"=Val!B{r_evs}", "電動車是智慧車（線 1b）的載體，但電池本身不含自駕內容；不計入嚴格定義的實體 AI"),
                         ("北美生產補助占 FY2027 營業利益（情境 B）", f"=Val!B{r_incs}", "非實體 AI；2030 年起法定遞減、2033 年歸零")):
        RE.cell(i, 1, lab); RE.cell(i, 2, f).number_format = "0.00%"; RE.cell(i, 3, note); i += 1
    RE.cell(i, 1, "結論：嚴格定義的實體 AI 營收（人形機器人電池）遠低於合併營收的 1%；評等主要由 ESS 電池的成長、不含補助的營業利益率與北美生產補助的存續決定，不由實體 AI 決定。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("北美生產補助提前取消、縮減或因材料來源規定而不符資格", "部分（尾端事件案例：FY2028 起補助減半；法定遞減已進基準）", "修法時點與幅度無法預估", "美國稅法修正、財政部對禁止外國實體材料比重的指引、公司每季補助金額"),
             ("有息負債約 25.6 兆韓元、每季利息支出約 3,300 億韓元", "部分（業外收支淨額區間；Val 頁並列扣稅後業外的收支合計）", "未建逐筆債務到期與再融資模型", "借款餘額、利息支出、信用評等"),
             ("韓元兌美元匯率：營收以美元為主，2026 年 6 月底以來韓元升值約一成多", "部分（補助與人形子列換算；產品營收成長率區間）", "未建逐季匯率模型", "韓元兌美元月均值"),
             ("電動車客戶減產、合資廠停工與一次性補償金（2026 年第三季含補償金，金額未揭露）", "部分（電動車與小型電池成長、不含補助利益率的情境）", "補償金規模與持續性未揭露", "合資廠稼動、客戶補償金揭露"),
             ("ESS 售價下滑與中國同業競爭（美國以外市場）", "部分（ESS 成長與利益率情境）", "ESS 每 kWh 售價未揭露", "ESS 受注殘高、每季 ESS 營收占比"),
             ("母公司持股近八成並計畫分年出售（供給壓力；流通在外比例低使倍數偏高）", "否", "屬股票供需，不影響現金流", "母公司處分公告"),
             ("非控制權益（帳面 7.1 兆韓元）的實際價值", "部分（評價係數 0.7–1.5）", "合資公司別損益未找到", "事業報告書的子公司摘要財務"),
             ("人形機器人電池營收規模與時點", "是（命題子列，份額區間）", "公司未揭露金額；結論不靠它", "機器人電池營收揭露、客戶量產公告")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAB, SAC, SAF, SAS, PR25, PRQ2, PRQ3, KT, INW, ZDN, HRD, DDQ2, SMM, TF, CRS, YCL, KTB, PCAT, PSDI, PPAN, L4 + "（下游取數）", L6 + "（說明、下游取數、份額頁）", L1 + "（下游取數）",
                            "physical_ai/map/profiles/373220.md（公司檔案；背景）"], 1):
        SO.cell(i, 1, s_)
    SO.cell(i + 1, 1, MSC); SO.cell(i + 2, 1, MSP); SO.cell(i + 3, 1, "physical_ai/samsung_sdi/（Samsung SDI 個股模型；同業倍數只讀其 In 頁與情境 B FY2027 EBITDA、EPS）")

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"LG Energy Solution（373220.KS）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-11-29（財報為 2026 年第三季業績，2026-11-03 公告；資產負債表 2026-09-30）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：現價給 LG Energy Solution 的企業價值倍數約為電池同業的兩倍，而企業價值中有相當部分先歸債權人與合資夥伴；股價能否成立，取決於 ESS 電池（電網與資料中心儲能）能否把成長轉成足以支撐這個倍數的獲利。北美生產補助（2030 年起法定遞減、2033 年歸零）會放大落差，但不是評等的決定因素；人形機器人電池（線 2b）規模極小，是選擇權而非承重項"
    RD["A4"] = (f'="在不含補助的營業利益率 FY2027 "&TEXT(xm_near_B,"0.0%")&"（FY2029 起 "&TEXT(xm_long_B,"0.0%")&"）、FY2027 ESS 營收年增 "&TEXT(g_ess_nx_B,"+0%;-0%")&"、FY2027 適用補助的北美出貨 "&TEXT(gwh_fy27_B,"0")&"GWh、Comparable 倍數 "&TEXT(Val!B{r_mul},"0.0")&" 倍（同業 EV/EBITDA 中位數 "&TEXT(ev_med,"0.0")&" 倍 × 相對倍數係數 "&TEXT(rel_k,"0.00")&"）的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。改用公司自身 FY2022–25 年底 EV/EBITDA 中位數（"&TEXT(ev_hist,"0.0")&" 倍）時加權目標價 "&TEXT(Val!B{r_na},"#,##0")&" 韓元（"&TEXT(Val!B{r_nau},"+0.0%;-0.0%")&"，"&Val!B{r_nar}&"）：改用自身歷史倍數"&Val!B{r_flip}'
    RD["A6"] = "失效條件（可觀察）：不含補助的營業利益率連續四季高於 8% 或低於 0%；ESS 營收年增 FY2027 高於 65% 或低於 20%；北美生產補助修法延長或提前取消；公司 EV/EBITDA 相對同業的溢價明顯收斂或擴大"
    RD["A7"] = "範圍：只讀線 2b（人形機器人出貨、每台電池容量與每 kWh 價格）；線 6（共用零組件）不含電池、線 1b（智慧車）沒有電池變數，皆未取用。不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。實體 AI 相關營收占比極低（多角化公司），照建整家模型。HTML 展示層見 dist/ 同名 .html"
    _cs = {c["key"]: c for c in (sens["cases"] if sens else [])}
    NP, NP5 = (('"' + f"{_cs[k]['up']*100:+.1f}%" + '"') if k in _cs else '"（建置中）"' for k in ("ph_all", "ph_all_xm"))
    RD["A8"] = (f'="命題回覆：問：ESS 成長與北美生產補助能否支持高於現價的目標價？答：情境 B FY2027 EBITDA "&TEXT(PL!G{B_["ebitda"]},"#,##0")&" 十億韓元，現價隱含企業價值為其 "&TEXT(Val!B{r_iev},"0.0")&" 倍，同業中位數 "&TEXT(ev_med,"0.0")&" 倍、公司自身四年中位數 "&TEXT(ev_hist,"0.0")&" 倍。"&"評等主要由同業倍數與淨負債決定，不是由補助退場決定：即使補助到 2032 年都不遞減（終值仍不含補助），上檔仍為 "&{NP}&"；再把三情境長期不含補助的營業利益率都加 5 個百分點，上檔仍為 "&{NP5}&"。加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元，"&Val!B{r_rt}&"。問：實體 AI 有多重要？答：情境 B FY2030 人形機器人電池子列只占合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="實體 AI 比重（多角化公司）：人形機器人電池子列占 FY2030 合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"、占營業利益 "&TEXT(Val!B{r_humop},"0.00%")&"（占估值比重的代理）。FY2026 營收組成（情境 B，推導值）：ESS 電池 "&TEXT(Val!B{r_ess},"0%")&"、電動車與小型電池 "&TEXT(Val!B{r_evs},"0%")&"，其餘為北美生產補助。評等主要由同業倍數與淨負債決定；北美生產補助占 FY2027 營業利益 "&TEXT(Val!B{r_incs},"0%")&"，影響獲利品質，但單獨不足以改變評等。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_lges")
    os.makedirs(d, exist_ok=True)
    return "file://" + d


def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 20):
        chunk = srcs[i:i + 20]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_lges"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]


def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value, wacc=wb["DCF"]["B7"].value)
    d.update({"_" + r_[0]: r_[4] for r_ in wb["In"].iter_rows(values_only=True) if r_[0] in ("ev_med", "rel_k")})
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d


def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；一次 LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="lges_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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


BETA_B = statistics.median([0.67 * 0.98 + 0.33, 0.67 * statistics.median([0.47, 1.75, 0.87]) + 0.33])
FXB = {"beta": BETA_B, "ev_med": EV_MED, "rel_k": 1.0}
FXLO = {"beta": BETA_B - 0.3, "ev_med": "=MIN(evm_cat,evm_pan,evm_sdi)"}   # 用公式：同業股價每週更新後，低高案跟著變
FXHI = {"beta": BETA_B + 0.3, "ev_med": "=MAX(evm_cat,evm_pan,evm_sdi)", "rel_k": "=ev_hist*ebw27/(ev_med*ebw28)"}
CASES = [("ess_h1_shr", "ESS 占 2026 年上半年營收"), ("ess_q3g", "ESS 營收 2026 年第三季季增"),
         ("ess_q4g_B", "ESS 營收 2026 年第四季季增（B）"), ("g_ess_nx_B", "ESS 營收年增 FY2027（B）"), ("g_ess_lt_B", "ESS 營收年增 FY2028–32（B）"),
         ("gq4_B", "合併營收 2026 年第四季季增（B）"), ("g_ev_nx_B", "電動車與小型電池營收年增 FY2027（B）"), ("g_ev_lt_B", "電動車與小型電池營收年增 FY2028–32（B）"),
         ("inc_q4_B", "北美生產補助 2026 年第四季（B）"), ("gwh_fy27_B", "適用補助的北美出貨量 FY2027（B）"), ("gwh_g_B", "適用補助的北美出貨量年增 FY2028–29（B）"),
         ("cred_kwh", "每 kWh 補助"), ("tail_45x", "尾端事件：北美生產補助 FY2028 起減半"), ("fx_usd", "韓元兌美元（補助與人形子列換算）"),
         ("kwh_bot", "人形機器人每台電池容量"), ("usd_kwh_bot", "人形機器人電池每 kWh 價格"), ("shr_B", "人形機器人電池份額（B）"),
         ("q4op_B", "2026 年第四季營業利益（B）"), ("xm_near_B", "不含補助的營業利益率 FY2027（B）"), ("xm_long_B", "不含補助的營業利益率 FY2029 起（B）"),
         ("xm_add", "不含補助的營業利益率加減（三情境同時）"),
         ("nonop_q4", "2026 年第四季業外收支"), ("nonop_run", "業外收支淨額 FY2027 起"), ("tax_w", "有效稅率"), ("nci_r", "歸屬非控制權益淨利 ÷ 北美生產補助"),
         ("da_q4", "折舊攤銷 2026 年第四季"), ("capex_fy26", "資本支出 FY2026"), ("fc_da", "折舊 ÷ 營收"), ("cx_near", "資本支出 ÷ 營收 FY2027–28"), ("cx_long", "資本支出 ÷ 營收 FY2029 起"),
         ("fc_wc", "營運資金 ÷ 營收增量"),
         ("crp", "國家風險溢酬"), ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"),
         ("ev_med", "同業 EV/EBITDA 中位數"), ("rel_k", "相對倍數係數")]


def num(k, side):
    v = in_val(k, side)
    if side == "lo" and k in FXLO: return FXLO[k]
    if side == "hi" and k in FXHI: return FXHI[k]
    if side == "base" and k in FXB: return FXB[k]
    return v


def solve_batch(key, lo, hi, targets):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 7 點細格點精修一次。"""
    xs = [lo + (hi - lo) * i / 12 for i in range(13)]
    res = run_cases([(f"g{i}", {key: x}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0 and ys[i] != ys[i + 1]), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = [a + (b_ - a) * i / 6 for i in range(7)]; r2 = run_cases([(f"f{i}", {key: x}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(7)]
        j = next(i for i in range(6) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = num(k, side)
            if v is None: continue
            b_ = num(k, "base")
            if isinstance(b_, (int, float)) and not isinstance(v, str) and abs(v - b_) < 1e-12: continue
            ov = {k: v}
            tag = f"{k}_{side}"; jobs.append((tag, ov)); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝" + ("" if isinstance(v, str) else f"{v:.4g}"), k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    NPH = {"ph_fy30": 1.0, "ph_fy31": 1.0, "ph_fy32": 1.0}
    jobs.append(("ph_all", NPH)); meta.append(("ph_all", "補助到 2032 年都不遞減（終值仍不含補助）", "ph_fy30、ph_fy31、ph_fy32＝1", "ph_all"))
    jobs.append(("ph_all_xm", dict(NPH, xm_add=0.05))); meta.append(("ph_all_xm", "補助不遞減，且三情境長期不含補助的營業利益率都加 5 個百分點", "上列＋xm_add＝+0.05", "ph_all_xm"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=(st if st[-1] != "＝" else st + f"{res[t]['_' + k]:.4g}"), key=k, **{a: b for a, b in res[t].items() if a[0] != "_"}) for t, d, st, k in meta]
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1   # 用換價後的現價
    cases.append(dict(drv="終值替代法（DCF 終值＝不含補助的 FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    w9 = run_cases([("wacc9", {"wacc_adj": 0.09 - base["wacc"]})])["wacc9"]
    assert abs(w9["wacc"] - 0.09) < 1e-9, w9
    cases.append(dict(drv="WACC 改為 9%", set=f"wacc_adj＝{0.09 - base['wacc']:+.4f}（WACC {base['wacc']*100:.2f}% → 9.00%）", key="wacc_adj", **{k: w9[k] for k in ("tp", "dcf", "cmp", "up", "rt")}))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("xm_add", 0.0, -0.05, 0.55, "不含補助的營業利益率加減（三情境同時，FY2029 起；其他不變，整本重算）。情境 B 基準為 5%，反解值加上 5% 即情境 B 所需的長期利益率"),
                                    ("g_ess_lt_B", in_val("g_ess_lt_B", "base"), -0.10, 0.80, "情境 B ESS 營收年增 FY2028–32（其他不變；情境 A／C 不動）"),
                                    ("rel_k", 1.0, 0.0, 6.0, "相對倍數係數（Comparable；DCF 不受影響；1.00＝直接套用同業中位數）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), revs=revs)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    finish(sens, revs)


def finish(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="lgesf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"lges-{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    X = os.path.join(dist, NAME)
    shutil.copy(out, X); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(X, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    # 具名儲存格掃描（Excel 相容）
    wbf = openpyxl.load_workbook(X)
    names = list(wbf.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    scan = f"具名儲存格 {len(names)} 個，命中「像儲存格位址」或「R／C 接數字開頭」規則 {len(bad)} 個" + (f"：{bad}" if bad else "")
    print(scan)
    # 收支關卡公式檢查（補充 7）：公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加
    gchk = []
    for j, s in enumerate(SC):
        f = wbf["Val"][f"{'BCD'[j]}{VR['gate']}"].value
        v = wbv["Val"][f"{'BCD'[j]}{VR['gate']}"].value
        five = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        ok = bool(re.search(r":[A-Z]{1,2}\d+\)$", f)) and not re.search(r":PL\d+\)$", f) and abs(v - five) < 1e-6
        gchk.append(f"情境 {s} {f} ＝ {v:,.1f}（PL 五格相加 {five:,.1f}，{'相符' if ok else '不符'}）")
        assert ok, (f, v, five)
    gate_txt = "；".join(gchk); print(gate_txt)
    segs = [("Energy Solution", "能源解決方案營收（單一應報導部門；含北美生產補助）", 23758.6)]
    json.dump(dict(company="lges", ticker="373220.KS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年前三季", value=v, unit="十億韓元", source="公司各季業績新聞稿：" + PRQ2 + "；" + PRQ3) for n, l, v in segs],
                   sublines=[dict(parent="Energy Solution", labels=[LAB[0], LAB[1], LAB[2], LAB[4]])],
                   check_labels=[LAB[7], LAB[8]],
                   note="公司為單一應報導部門（能源解決方案；未回事業報告書原文核對）。PL 營收列以該部門為主列，其下為產品子列（ESS 電池、電動車與小型電池、人形機器人電池命題子列；產品三子列合計＝產品營收小計）與北美生產補助（2026 年起公司計入營收）；產品營收小計＋北美生產補助＝分部營收＝合併營收。ESS 與電動車的產品別金額公司未揭露：FY2023–FY2025 標「未揭露」，FY2026 以公司法說的占比文字推導（Derived）。"),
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
    for cmd in (["physical_ai/lges/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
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
    write_readme(X, VR, PR, DR, bid, sens, revs, results, scan, gate_txt)


def write_readme(path, VR, PR, DR, bid, sens, revs, results, scan, gate_txt):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]; RC = wb["Recon"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    px = inv("px")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else ("未揭露" if v == ND else "—"))
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(D['B'+str(DR[s]['raw'])].value)} | {f0(g(chr(66+i)+str(VR['ca'])))} | {f0(g(chr(66+i)+str(VR['ch'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} | {g(chr(66+i)+str(VR['gint'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    case = lambda key, suf: next(c for c in sens['cases'] if c['key'] == key and (suf is None or c['drv'].endswith(suf)))
    cC = case("w_C", None); cA = case("w_A", None); cK = case("rel_k", "（高）"); cN = case("xm_add", "（低）"); cNh = case("xm_add", "（高）"); cE = case("ev_med", "（高）"); cEl = case("ev_med", "（低）"); cW9 = next(c for c in sens['cases'] if c['drv'] == 'WACC 改為 9%'); w0 = D["B7"].value
    tvs = D[f"B{DR['B']['tvs']}"].value
    tvs_t = f"{tvs*100:.0f}%" if isinstance(tvs, (int, float)) else str(tvs)
    YS = range(2023, 2033)
    chk = "\n".join(f"- `{n}`：{m}" for n, m in results)
    rcv = lambda i, c: RC[f"{c}{i}"].value
    txt = f"""# physical_ai/lges — LG Energy Solution（373220.KS）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

韓國交易所上市；報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。本 README 的數字由 `build_lges.py` 從重算後的成品讀出產生，不手寫。本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`）。

**多角化公司：** {RD['A9'].value.replace('實體 AI 比重（多角化公司）：', '')}

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** 歷史財務來自資料商轉載的法定財報（營收與營業利益與公司新聞稿一致），DART 事業報告書原文未逐項核對；ESS、電動車、小型電池的產品別營收金額公司未揭露，FY2026 的拆分由法說文字（上半年 ESS 占「20% 後半」、各季出貨季增指引）推導，FY2023–25 標「未揭露」；適用北美生產補助的出貨量、補助與客戶的分享比例、合資公司別損益公司未揭露，用區間；第三季的一次性客戶補償金金額未揭露；沒有出貨量與均價拆分、沒有逐季匯率模型、沒有逐筆債務到期模型；同業 EV/EBITDA 樣本 3 家、其中 1 家互為同業（Samsung SDI），寧德時代與 Panasonic 的 FY2027 EBITDA 為資料商彙整預估（頁面 2026-10，未隨其後股價變動更新），Panasonic 為整家公司口徑（Panasonic Energy 分部倍數未取得）；同業歷年倍數未找到，相對倍數係數以 1.00 計；人形機器人電池的營收金額、客戶與份額未揭露，用區間。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**讀法：** 現價 {f0(px)} 韓元隱含的企業價值（市值＋淨負債＋非控制權益）為模型情境 B FY2027 EBITDA 的 {g(f"B{VR['iev']}"):.1f} 倍；同業 3 家 EV/EBITDA（{str(inv('px_date'))[:10]} 企業價值 ÷ FY2027 前瞻 EBITDA）中位數 {inv('ev_med'):.1f} 倍（寧德時代 {inv('evm_cat'):.1f}、Panasonic {inv('evm_pan'):.1f}、Samsung SDI {inv('evm_sdi'):.1f}），公司自身 FY2022–25 年底中位數 {inv('ev_hist'):.1f} 倍、現行 {inv('ev_self'):.1f} 倍。DCF（WACC／ke／g／RONIC＝{g(f"B{VR['wk']}")}）單獨為 {f0(dcf)} 韓元（{pc(dcf/px-1)}）：淨負債 {-D['B10'].value:,.0f} 與非控制權益 {inv('nci_v'):,.0f}（十億韓元）合計約為情境 B 企業價值的大半，且 2033 年起補助歸零。結論主要建立在 Assumed 的不含補助營業利益率、ESS 成長、適用補助出貨量，以及 Derived 的同業倍數（3 家、其中 1 家互為同業）上。**三星 SDI 與 LG Energy Solution 互為同業、共用同一組倍數證據，兩家評等不算兩條獨立證據。**人形機器人電池子列（情境 B FY2030 占營收 {g(f"B{VR['hum']}")*100:.2f}%）不是承重項。

**證據邊界：** (1) 倍數：改用公司自身四年 EV/EBITDA 中位數時 Comparable 為 {f0(g(f"B{VR['cmph']}"))} 韓元、加權目標價 {f0(g(f"B{VR['na']}"))} 韓元（{pc(g(f"B{VR['nau']}"))}，{g(f"B{VR['nar']}")}）——{g(f"B{VR['flip']}")}；同業中位數取低（寧德時代）／高（Samsung SDI）時加權目標價 {f0(cEl['tp'])}（{cEl['rt']}）／{f0(cE['tp'])}（{cE['rt']}）；賣方 30 位平均目標價 {f0(inv('cons_tp'))} 韓元。市場給這家公司的倍數長期高於同業（流通在外比例約兩成、北美在地產能稀缺），這個溢價會不會維持，現有證據分不出來（不是沒找到，是資料的性質）。(2) 不含補助的營業利益率（三情境同時）：−2pt／+5pt 時加權目標價 {f0(cN['tp'])}（{cN['rt']}）／{f0(cNh['tp'])}（{cNh['rt']}）。(3) 只看情境 C：{f0(cC['tp'])} 韓元（{pc(cC['tp']/px-1)}，{cC['rt']}）；只看情境 A：{f0(cA['tp'])} 韓元（{pc(cA['tp']/px-1)}，{cA['rt']}）。(4) 情境 B 終值占 EV {tvs_t}。(5) WACC 改為 9% 時（敏感度案例，整本重算）：加權目標價 {f0(cW9['tp'])} 韓元（{pc(cW9['tp']/px-1)}），評等 {cW9['rt']}。基準評等在倍數選擇的區間端點會翻轉，屬「不穩健」：以同業倍數與折現現金流看，現價偏高；以公司自身歷史倍數看則否。

## 估值（評價日 2026-12-31；目標時點約 12 個月；韓元）
| 情境 | DCF（推到 12 個月後；負值以 0 計） | DCF 未設下限的每股股權價值（評價日） | Comparable（同業倍數，進加權） | Comparable（自身歷史倍數，不進加權） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，十億韓元） | 再扣稅後業外（十億韓元） |
|---|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 韓元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(px)}（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- WACC 改為 9% 時的目標價與評等（Sens 頁敏感度案例「WACC 改為 9%」，整本重算）：加權目標價 **{f0(cW9['tp'])} 韓元**（DCF {f0(cW9['dcf'])}），上檔 {pc(cW9['tp']/px-1)}，估值評等 **{cW9['rt']}**（基準 WACC {w0*100:.2f}%）。
- 方法：DCF 標準版 FCFF 50%＋Comparable 50%。Comparable＝（同業 3 家 EV/EBITDA 中位數 {inv('ev_med'):.2f} 倍 × 相對倍數係數 {inv('rel_k'):.2f}（兩家電池模型統一不調整）× 各情境 FY2028 EBITDA − 淨負債 − 非控制權益帳面 {inv('nci_v'):,.0f}）÷ 股數；DCF 與 Comparable 都以帳面值扣除非控制權益。**Comparable 取用年度：FY2028**（目標價是 12 個月後（2027-12-23）的價格，前瞻倍數要乘那個時點往後 12 個月的盈餘，約等於 FY2028；第一輪用 FY2027，比 DCF 少算一年；若仍用 FY2027，同業法為 {f0(g(f"B{VR['y27']}"))}、加權目標價 {f0(g(f"B{VR['y27t']}"))} 韓元。FY2028 的北美生產補助接近高點、2030 年起遞減，用這一年對看空是偏保守的算法。自身歷史倍數是年底近四季口徑，仍乘 FY2027）。不用前瞻本益比的理由：FY2027 EPS 受利息與非控制權益影響大、接近損益兩平，本益比不穩定；本益比交叉檢查列在 Recon（同業前瞻 P/E 中位數 {inv('pe_peer'):.1f} 倍 × 情境 B FY2027 EPS ＝ {f0(rcv(9,'B'))} 韓元，只作對照）。
- 同業倍數口徑（與 samsung_sdi 模型統一）：同一種倍數（EV/EBITDA）、同一年度（分子 {str(inv('px_date'))[:10]} 收盤的企業價值，分母 FY2027 前瞻 EBITDA）、同一組同業（寧德時代、Panasonic、對方公司）。寧德時代與 Panasonic 的企業價值以資料商頁面按 {str(inv('px_date'))[:10]} 收盤調整市值，FY2027 EBITDA 取資料商彙整預估（MarketScreener，頁面 2026-10；Panasonic 3 月決算，以 FY2027／3 × 0.25＋FY2028／3 × 0.75 換算為曆年）；Samsung SDI 一律用 samsung_sdi 模型 In 頁的同一組數字（市值、借款、租賃、現金、非控制權益帳面，扣除三星顯示持股）÷ 其情境 B FY2027 EBITDA，不另取資料商值。樣本 3 家、其中 1 家互為同業。**三星 SDI 與 LG Energy Solution 互為同業、共用同一組倍數證據，兩家評等不算兩條獨立證據。** Panasonic 為整家公司口徑：Panasonic Energy 分部倍數未取得，保留整家公司並註明；其預估頁面早於 10 月中之後約 32% 的股價下跌，EBITDA 預估可能已下修。
- 加權目標價隱含企業價值 ÷ 情境 B FY2027 EBITDA＝{g(f"B{VR['tev']}"):.1f} 倍。DCF 以 RONIC＝WACC（新投資無超額報酬）、終值不含補助。情境的 DCF 股權價值為負時以 0 計（第二欄列出未設下限的值）。
- 收支關卡依規格以 FCFF（不含利息）計；有息負債約 {(inv('debt_v')+inv('lease_v'))/1000:.1f} 兆韓元，另列「再扣稅後業外」供參考。

## 營收與標準損益（情境 B，十億韓元；FY2023–25 實績（營收為 2026 年口徑重編）、FY2026＝前三季實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| ESS 電池（不含補助） | {yr('B','c_ess')} |
| 電動車與小型電池（不含補助） | {yr('B','c_ev')} |
| 人形機器人電池（命題子列） | {yr('B','hum')} |
| 北美生產補助 | {yr('B','c_inc')} |
| 營收（合併；單一應報導部門） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 　其中不含補助 | {yr('B','op_x')} |
| EBITDA | {yr('B','ebitda')} |
| 合併淨利 | {yr('B','nit')} |
| 歸屬非控制權益 | {yr('B','nci')} |
| 稅後淨利（歸屬母公司） | {yr('B','ni')} |
| EPS（韓元） | {yr('B','eps','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |

- FY2027 起營業利益＝產品營收 × 不含補助利益率＋北美生產補助；毛利＝營業利益＋營業費用（營業費用率 × 營收），毛利率是推導值。
- 北美生產補助 FY2027 起＝適用出貨 GWh × 每 kWh 45 美元 × 匯率 × 法定遞減（2030 年 75%、2031 年 50%、2032 年 25%、2033 年 0）。FY2023–25 的 FCFF 列為空（歷史現金流見 Hist 頁）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- ESS（A／B／C）：2026 年第四季季增 +45%／+40%／+25%（公司指引約 +40%）；FY2027 年增 +65%／+45%／+20%；FY2028–32 每年 +15%／+8%／0%。FY2026 ESS 金額＝上半年營收 × 27.5%（公司稱「20% 後半」；區間 25%–29%）再以第三季季增 50% 推算，為推導值。
- 電動車與小型電池（A／B／C）：FY2027 +12%／+5%／−5%；FY2028–32 每年 +8%／+4%／0%。2026 年第四季合併營收季增 +13%／+10%／+5%（公司指引約 +10%）。
- 北美生產補助（A／B／C）：2026 年第四季 600／520／450；FY2027 適用出貨 62／50／38GWh；FY2028–29 年增 +15%／+8%／0%，之後持平並依法遞減。
- 利益率（A／B／C）：不含補助的營業利益率 FY2027 4%／2%／0%、FY2029 起 8%／5%／2%（FY2023 4.4%、FY2024 −3.5%、FY2025 −1.3%、2026 前三季 −1.4%）。2026 年第四季營業利益 650／500／300。
- 人形子列：線 2b 全球出貨（C／B／A＝低／基準／高）× 2.3 kWh × 130 美元 × 份額 5%／15%／30% × {inv('fx_usd'):,.2f} 韓元／美元。
- 其他：業外每年 −1,000、稅率 22%、歸屬非控制權益淨利＝補助 × 25%、折舊 ÷ 營收 12%、資本支出 ÷ 營收 FY2027–28 13%、FY2029 起 11%、營運資金 ÷ 營收增量 25%、不配息。
- 折現：rf {inv('rf')*100:.2f}%、β {inv('beta'):.3f}、ERP 5%、CRP 0.6%、g＝MIN(3%, rf)、RONIC＝WACC。股數 {inv('sh_v'):,.2f} 百萬股；淨負債 {-D['B10'].value:,.0f}、非控制權益 {inv('nci_v'):,.0f}（十億韓元，2026-09-30）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 不含補助的營業利益率（xm_near、xm_long） | 每季營業利益 − 北美生產補助（公司新聞稿兩項都揭露）；2026 年第四季業績（約 2027-01 下旬） |
| ESS 營收成長（g_ess_nx、g_ess_lt） | ESS 占營收比重（法說）、ESS 受注殘高、北美 ESS 產能（2026 年底 50GWh、2027 年底 70GWh） |
| 適用補助的北美出貨量（gwh_fy27、gwh_g）與每 kWh 補助 | 每季北美生產補助金額 ÷ 匯率 ÷ 45 美元；美國稅法與財政部指引 |
| 同業倍數與相對倍數係數（ev_med、rel_k） | 寧德時代、Panasonic 的 FY2027 EBITDA 預估修正；Samsung SDI 模型的 FY2027 EBITDA；Panasonic Energy 分部倍數能否取得；母公司持股處分進度 |
| 歸屬非控制權益比例（nci_r） | 每季歸屬非控制權益淨利 ÷ 北美生產補助 |
| 人形機器人電池份額（shr） | 公司是否揭露機器人電池營收；人形客戶量產公告 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。重判觸發：2026 年第四季業績與 2027 年指引、2026 年事業報告書（產品別營收、合資公司損益）、美國稅法修正、同業倍數明顯變動。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對照（Recon 頁；情境 B）
| 項目 | 模型 | 公司或賣方 |
|---|---|---|
| FY2026 營收年增（含補助同口徑）vs 公司指引中點 | {rcv(3,'B')*100:.1f}% | {rcv(3,'C')*100:.1f}%（區間 35%–40%） |
| FY2026 營業利益 vs 資料商共識（財報前） | {rcv(4,'B'):,.0f} | {rcv(4,'C'):,.0f} |
| FY2027 營收 vs 資料商共識（財報前） | {rcv(5,'B'):,.0f} | {rcv(5,'C'):,.0f} |
| FY2027 EPS vs 資料商共識（財報前；韓元） | {rcv(6,'B'):,.0f} | {rcv(6,'C'):,.0f} |
| FY2027 適用補助出貨 vs 2027 年底北美產能目標（GWh） | {rcv(7,'B'):,.0f} | {rcv(7,'C'):,.0f} |
| FY2027 ESS 營收隱含出貨（每 kWh 200 美元）vs 北美 ESS 產能（GWh） | {rcv(8,'B'):,.0f} | {rcv(8,'C'):,.0f} |

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 2b（人形）：全球人形機器人出貨 2027–2032 低／基準／高（下游取數!C35:E40，SHIP_2027–SHIP_2032）→ ship_fy27–ship_fy32 的情境 C／B／A，照取；每台電池容量 2.3 kWh（下游取數!C29:E29，Q_BATTERY_KWH）、每 kWh 130 美元（下游取數!C24:E24，P_BATTERY_KWH），照取。
- 與線模型不一致或自設：(1) 線 2b 的電池容量是全尺寸口徑，本模型套到含小型機的全球出貨，子列為上緣讀法；(2) 線 2b 只給 2026 年每 kWh 價格，本模型各年沿用；(3) 份額線模型未找到，自設 5%–30%；(4) 線 6（共用零組件）不含電池、線 1b（智慧車）沒有電池用量或電動車銷量變數，電動車與小型電池營收以公司實績與成長區間自設；(5) ESS 與北美生產補助不屬於任何實體 AI 線，自設。

## 限制與未找到資料
- 未找到：產品別（ESS、電動車、小型）營收金額、ESS 每 kWh 售價、適用補助的出貨 GWh、補助與客戶分享比例、合資公司別損益、第三季一次性補償金金額、第一季北美生產補助的公司原文數字（以公司營收 − 資料商不含補助營收推得 319.8）、第三季現金流量表、同業歷年 EV/EBITDA、Panasonic Energy 分部 EBITDA 與倍數、寧德時代與 Panasonic 在 10 月中之後更新的 FY2027 EBITDA 預估、人形機器人電池營收與客戶名稱、潛在稀釋、公司 2026 年資本支出金額（只有「減少四成以上」）、第三季財報後的賣方 FY2027 預估（資料商預估頁仍為 2026-09-23 版，屬財報前，只作歷史對照）。
- 北美生產補助的模組 10 美元（法條 45X(b)(1)(L)）本輪未回原文核對；美國國會研究處文件只核到電池芯 35 美元與遞減時程。
- 產品營收成長率為韓元口徑，匯率影響併入成長區間（韓元 2026 年下半年明顯升值，對 2027 年換算為逆風）。
- rf 為 2026-11-23 值；CRP 未回 Damodaran 原文核對（Assumed，給區間）。DCF 為本模型自寫，公式與 `docs/plan/個股DCF標準規格.md` 相同；NOPAT 以單一稅率計（補助在美國免稅，實際稅負可能較低）。
- 資料商季度損益把北美生產補助集中在特定季認列（2025 年以前在第四季、2026 年第一季的補助在第二季追補），本模型季度值改用公司新聞稿；年度與前三季合計不受影響。

## 核對結果（建置時自動執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{scan}
- 收支關卡公式（補充 7）：{gate_txt}

## 檔案
- `build_lges.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，並跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.1.2（2026-12-31）：同業法的淨現金推到目標時點，和所乘營收（或 EBITDA）同一時點（標準規格 v1.1.5）：加第四季與 FY2027 的模型自由現金流與稅後業外、扣股利；原本停在評價日。營運假設與現金流折現未改。
- v0.1.1（2026-12-24）：同業比較法改乘 FY2028 EBITDA（與 DCF 同一時點，不改任何輸入值）。論述更正：原論述把「補助歸零」寫成看空的主因；整本重算顯示補助不遞減時上檔只多約 1 個百分點，主因是同業倍數與淨負債。新增兩個敏感度案例。另修正同業倍數與相對倍數係數的低高案：原本沿用舊股價算的倍數，現在跟著同業當週收盤更新。
- v0.1（2026-11-29；2026-11-30 發布前修正，版本號不變）：與 samsung_sdi 模型統一同業口徑（EV/EBITDA 由近四季倍數 × FY2027 EBITDA 改為同業 2026-11-20 企業價值 ÷ FY2027 前瞻 EBITDA；同業＝寧德時代、Panasonic、Samsung SDI；對方以對方模型 In 頁數字計；相對倍數係數 1.00；非控制權益以帳面值扣除、移除評價係數；新增 WACC 9% 案例）。修正前：加權目標價 109,259 韓元、上檔 −63.5%、強力放空（同業近四季中位數 7.92 倍）。現價 {f0(px)} 韓元（2026-11-20 收盤）；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}、投資建議 {g(f"B{VR['rec']}")}。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--finish":     # 只重建成品與展示層（沿用既有 sens.json 與反解）
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        finish(sens, sens["revs"])
    elif len(sys.argv) > 1 and sys.argv[1] == "--base":     # 只建一本並重算，印出主要數字（開發用）
        res = run_cases([("base", {})]); print(res)
    else:
        main()
