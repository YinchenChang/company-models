# Samsung SDI 三星 SDI（006400.KS）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：電池；並涉及人形與智慧車）
# 用法：python3 physical_ai/samsung_sdi/build_samsung_sdi.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json、html.json 與 HTML，並跑全部核對
# 會計年度＝曆年（12 月決算，K-IFRS 合併）。金額：十億韓元；股數：百萬股；EPS 與股價：韓元。
# 官方分部：電池（Energy Solution）、電子材料。人形機器人電池占營收極小（多角化公司），照建整家模型。
# 結構：README、In、Hist、Q（官方分部對帳）、PL（三情境：分部營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 不讀 Siliconomics／Tokenomics／Wattonomics（實體 AI 線）。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics, re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_Samsung SDI個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
SAI = "stockanalysis.com Samsung SDI 損益表（資料商轉載 K-IFRS 合併財報；年度與季度；最新一季 2026-06-30，頁面更新 2026-08-14）https://stockanalysis.com/quote/krx/006400/financials/income-statement/"
SAB = "stockanalysis.com Samsung SDI 資產負債表（資料商；2026-09-30 欄為速報，部分科目空白）https://stockanalysis.com/quote/krx/006400/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com Samsung SDI 現金流量表（資料商；年度；TTM 至 2026-06-30）https://stockanalysis.com/quote/krx/006400/financials/cash-flow-statement/"
SAF = "stockanalysis.com Samsung SDI 預估頁（資料商彙整賣方；頁面日期 2026-09-15，價 547,000 韓元；第三季財報前）https://stockanalysis.com/quote/krx/006400/forecast/"
SAS = "stockanalysis.com Samsung SDI 統計頁（頁面日期 2026-10-02，價 517,000 韓元；第三季財報前）https://stockanalysis.com/quote/krx/006400/statistics/"
PR25 = "公司新聞稿〔2026-02-02〕2025 年第四季與全年業績 https://news.samsungsdi.com/global/press/view?seq=370"
PR24 = "亞洲經濟〔2025-01-24〕2024 年第四季與全年業績（轉述公司公告；含 2025–2027 三年不配息）https://view.asiae.co.kr/en/article/2025012410534740193"
PQ1L = "公司新聞稿〔2025-04-25〕2025 年第一季業績 https://samsungsdi.com/sdi-now/sdi-news/4344.html"
PQ1 = "公司新聞稿〔2026-04-28〕2026 年第一季業績 https://news.samsungsdi.com/global/press/view?seq=409"
PQ2 = "公司新聞稿〔2026-07-30〕2026 年第二季業績 https://samsungsdi.com/sdi-now/sdi-news/4942.html"
NQ3 = "Money Today〔2026-10-29〕2026 年第三季業績（轉述公司公告）https://www.mt.co.kr/en/industry/2026/10/29/2026102909003267061"
HQ3 = "Herald 經濟〔2026-10-29〕2026 年第三季業績（AMPC 1,225 億韓元、不含 AMPC 營業利益 2,853 億韓元）https://biz.heraldcorp.com/article/10918510"
BW3 = "Bizwatch〔2026-10-29〕2026 年第三季業績與法說（EBITDA、業外、權益法損失、借款、現金、AMPC 2030 年起縮減、人形與航太占小型電池營收目標）https://news.bizwatch.co.kr/article/industry/2026/10/29/0026/"
DS3 = "Dealsite〔2026-10-29〕美國與蔚山 ESS 產線訂單滿載至 2028 年、AMPC 2030 年起分階段縮減 https://dealsite.co.kr/articles/171651"
QT1 = "Quartr Samsung SDI Q1 2026 業績摘要（資料商；含第一季資本支出、2025–2027 年不配息）https://quartr.com/events/samsung-sdi-co-ltd-006400-q1-2026_F9b7ml3h"
QT2 = "Quartr Samsung SDI Q2 2026 業績摘要（資料商；含第二季資本支出、上半年毛利）https://quartr.com/events/samsung-sdi-co-ltd-006400-q2-2026_F9b7mdEu"
QT3 = "Quartr Samsung SDI Q3 2026 業績摘要（資料商；毛利、稅前、淨利、歸屬母公司淨利）https://quartr.com/events/samsung-sdi-co-ltd-006400-q3-2026_F9b7hYCe"
SDC = "亞洲經濟〔2026-08-21〕出售三星顯示持股三分之一（13,088,235 股、每股 340,000 韓元、合計約 4.45 兆韓元，買方為三星顯示自身；持股由 15.22% 降至 10.22%，剩 26,768,419 股；2026-08-27 交割）https://view.asiae.co.kr/en/article/2026082116434127783"
SDJ = "Korea JoongAng Daily〔2026-08-21〕同上交易；另載買回 GM 持有的印第安納廠 49.9% 股權 https://www.koreajoongangdaily.com/business/samsung-sdi-to-sell-32b-stake-in-samsung-display-to-fund-battery-push-for-ai-era/12837386"
MIR = "未來資產證券〔2025-10-29〕研究報告（ESS 相關 AMPC 2026 年 4,390 億、2027 年 1.1 兆韓元；ESS 營收 2027 年 6.5 兆韓元；時間較舊）https://securities.miraeasset.com/newir/view/pc/en/investor/researchReportsView.jsp?messageId=2335397"
SHN = "土曜經濟〔2026-10-14〕新韓投資證券目標價 620,000 → 740,000 韓元（第三季財報前）https://sateconomy.co.kr/news/view/1065573771463416"
BGL = "Börse Global〔2026-11-10〕轉述新韓證券：2027 年儲能約占營業利益 82%（含美國生產稅額抵減）；一次性客戶補償估 3,000–4,000 億韓元（期間未載明）https://www.boerse-global.de/samsung-sdi-aktie-shinhan-setzt-auf-den-speicher-motor/841007"
PLG = "stockanalysis.com LG Energy Solution 統計頁（頁面 2026-11-27，價 316,500 韓元）https://stockanalysis.com/quote/krx/373220/statistics/"
PCA = "stockanalysis.com 寧德時代統計頁（頁面 2026-10-23，價 237.60 人民幣）https://stockanalysis.com/quote/she/300750/statistics/"
PPA = "stockanalysis.com Panasonic 統計頁（頁面 2026-10-15，價 3,963 日圓）https://stockanalysis.com/quote/tyo/6752/statistics/"
MSC = "MarketScreener 寧德時代估值頁（資料商彙整賣方預估；頁面報價 2026-10-26，表內參考價 237.60 人民幣；FY2027 EBITDA 152,480 百萬人民幣）https://www.marketscreener.com/quote/stock/CATL-CONTEMPORARY-AMPEREX-44486738/valuation/"
MSP = "MarketScreener Panasonic Holdings 估值頁（資料商彙整賣方預估；3 月決算；頁面報價 2026-10-16 3,957 日圓；EBITDA FY2027／3 1,068,086、FY2028／3 1,225,415 百萬日圓）https://www.marketscreener.com/quote/stock/PANASONIC-HOLDINGS-CORPOR-6492473/valuation/"
CT3 = "寧德時代第三季報〔2026-10-21〕合併資產負債表 https://static.cninfo.com.cn/finalpage/2026-10-21/1225613175.PDF"
EV3 = "億緯鋰能第三季報〔2026-10-24〕合併資產負債表 https://static.cninfo.com.cn/finalpage/2026-10-24/1225620235.PDF"
SW3 = "東吳證券億緯鋰能三季報點評〔2026-10-24〕 https://pdf.dfcfw.com/pdf/H3_AP202610251830881690_1.pdf"
EVE = "證券公司鋰電雙週報〔2026-12-13〕億緯鋰能 12 月 11 日總市值 894 億人民幣 https://pdf.dfcfw.com/pdf/H3_AP202612131832671115_1.pdf；MarketScreener 億緯鋰能估值頁（10 月 9 日，價 51.32：FY2027 EBITDA 149.26 億、2026 年底淨負債 235 億人民幣） https://es.marketscreener.com/cotizacion/accion/EVE-ENERGY-CO-LTD-6500434/valoracion/"
JUP = "Money Today〔2026-11-16〕與 Jupiter Power 新簽 16 GWh 磷酸鐵鋰儲能供貨（3–4 兆韓元，2029 年起供三年）；美國電網儲能累計接單逾 76 GWh https://www.mt.co.kr/en/industry/2026/11/16/2026111613174278091"
ZD3 = "ZDNet Korea〔2026-10-29〕第三季法說（美國 SPE 與蔚山產線到 2028 年接近滿載；四條線中一條已轉磷酸鐵鋰、另兩條 2027 上半年起轉換）https://zdnet.co.kr/view/?no=20261029125829"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
KTB = "Trading Economics 南韓 10 年期公債殖利率頁（2026-11-23 新聞約 3.83%；本模型沿用 physical_ai/lg_innotek 模型 In 頁 rf 列所引值，本輪未重新讀取）https://tradingeconomics.com/south-korea/government-bond-yield"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
SS = "賣方券商（立場：多為買進評等，傾向樂觀）"
L6 = "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"

# ---------------- 線 4 變數（建置時讀線模型成品，照取） ----------------
def _line4():
    ws = openpyxl.load_workbook(os.path.join(ROOT, L4), data_only=True)["下游取數"]
    row = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)}
    ship = {}
    for y in range(2026, 2033):
        r = row[f"SHIP_{y}"]
        ship[y] = dict(r=r, C=ws.cell(r, 3).value, B=ws.cell(r, 4).value, A=ws.cell(r, 5).value)
    q, p = row["Q_BATTERY_KWH"], row["P_BATTERY_KWH"]
    return ship, (q, ws.cell(q, 3).value, ws.cell(q, 4).value, ws.cell(q, 5).value), (p, ws.cell(p, 3).value, ws.cell(p, 4).value, ws.cell(p, 5).value)
SHIP, QK, PK = _line4()
SCOL = {"A": "E", "B": "D", "C": "C"}   # 線 4 下游取數：C＝低、D＝基準、E＝高

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEGS = [("bt", "電池"), ("em", "電子材料")]
SEGN = dict(SEGS)
sec("A. FY2026 前三季實績與 2025 年第四季基期（十億韓元）")
inp("act_9m_bt", "營收 FY2026 前三季：電池", "十億韓元", None, "=3354.4+3519.0+4409.9", None, "Derived", f"三季相加（3,354.4＋3,519.0＋4,409.9）：{PQ1}；{PQ2}；{NQ3}", "第二季電池＝合併 3,768.8 − 電子材料 249.8（新聞稿寫 3.52 兆）；各季為公司公告值，相加為 Derived")
inp("act_9m_em", "營收 FY2026 前三季：電子材料", "十億韓元", None, "=222.0+249.8+275.7", None, "Derived", f"三季相加（222.0＋249.8＋275.7）：{PQ1}；{PQ2}；{NQ3}", "")
inp("q4b_bt", "營收 2025 年第四季（基期）：電池", "十億韓元", None, "=3858.686-236.7", None, "Derived", PR25 + "；合併 3,858.686（" + SAI + "）− 電子材料 236.7（新聞稿寫電池 3.62 兆）", "")
inp("q4b_em", "營收 2025 年第四季（基期）：電子材料", "十億韓元", None, 236.7, None, "Verified", PR25, "")
inp("act_9m_opi", "營業利益 FY2026 前三季（−155.6＋203.8＋407.8）", "十億韓元", None, "=-155.6+203.8+407.8", None, "Verified", f"{PQ1}；{PQ2}；{NQ3}", "公司口徑營業利益（含 AMPC 與其他營業損益）；資料商的營業利益口徑不同（第二季 96.1），不採用")
inp("act_9m_btop", "電池營業利益 FY2026 前三季（−176.6＋159.3＋361.9）", "十億韓元", None, "=-176.6+159.3+361.9", None, "Verified", f"{PQ1}；{PQ2}；{NQ3}", "")
inp("act_9m_emop", "電子材料營業利益 FY2026 前三季（21.0＋44.5＋45.9）", "十億韓元", None, "=21.0+44.5+45.9", None, "Verified", f"{PQ1}；{PQ2}；{NQ3}", "")
inp("act_q3_ampc", "AMPC（美國先進製造生產稅額抵減）2026 年第三季", "十億韓元", None, 122.5, None, "Verified", HQ3, "第一季、第二季金額未找到；只作對照，不進模型")
inp("act_9m_gp", "毛利 FY2026 前三季（584.8＋937.3＋1,371）", "十億韓元", None, "=584.759+937.298+1371", None, "Verified", SAI + "（第一、二季）；" + QT3 + "（第三季 1,371）", "第三季為資料商摘要值")
inp("act_9m_pbt", "稅前利益 FY2026 前三季（−43.4＋479.2＋262）", "十億韓元", None, "=-43.368+479.187+262", None, "Verified", SAI + "；" + QT3, "")
inp("act_9m_nit", "合併淨利（含非控制權益）FY2026 前三季（56.1＋471.6＋342.2）", "十億韓元", None, "=56.1+471.6+342.2", None, "Verified", f"{PQ1}；{PQ2}；{BW3}", "Quartr 第三季摘要另寫前三季合併淨利 1.176 兆韓元，與三季相加 869.9 不符，未能對上；本模型採三季相加")
inp("act_9m_nci", "非控制權益損益 FY2026 前三季（84.3＋129.4＋47.2）", "十億韓元", None, "=84.251+129.434+(342.2-295)", None, "Derived", SAI + "（第一、二季）；" + QT3 + "（第三季＝合併淨利 342.2 − 歸屬母公司 295）", "主要來自美國合資廠 StarPlus Energy（Stellantis 持股）")
inp("act_9m_eq", "權益法損益 FY2026 前三季（114.6＋401.8 − 35.8）", "十億韓元", None, "=114.578+401.783-35.8", None, "Verified", SAI + "（第一、二季）；" + BW3 + "（第三季權益法損失 358 億韓元）", "主要為三星顯示（2026-08-27 起持股 10.22%）")

sec("B. 命題模組一：兩個官方分部各自成長（2026 年第四季年增、FY2027、FY2028–32 三段；情境 A／B／C；韓元口徑）")
GRO = {
 "gq4": ("2026 年第四季（對 2025 年第四季）", {
     "bt": (0.40, 0.30, 0.20, "第三季年增 55.3%（4,409.9）；公司預期第四季 ESS 與 UPS 出貨季增、歐洲入門車款帶動 EV 出貨明顯增加、既有 EV 專案減少（" + QT3 + "；" + BW3 + "）。基準約季增 7%"),
     "em": (0.18, 0.12, 0.05, "第三季年增 18.9%、第二季 14.5%（" + NQ3 + "；" + PQ2 + "）；第四季有季節性")}),
 "gnx": ("FY2027", {
     "bt": (0.38, 0.25, 0.12, "美國 SPE 方形 LFP 產線 2026 年 10 月量產、另兩條線 2027 上半年起分階段投產，美國與蔚山 ESS 產線訂單滿載至 2028 年（" + DS3 + "）；2026 年美國 ESS 接單逾 60 GWh。資料商共識 FY2027 營收年增 26.6%（財報前，" + SAF + "）。美國 EV 需求偏弱"),
     "em": (0.12, 0.08, 0.03, "半導體圖形化材料與摺疊機顯示膜；無公司量化指引")}),
 "glt": ("FY2028–FY2032 每年", {
     "bt": (0.16, 0.10, 0.04, "Synergy Cells（印第安納）ESS LFP 量產預計 2028 下半年至 2029 年初（" + QT3 + "）；2026-11-16 新簽 Jupiter Power 16 GWh（3–4 兆韓元，2029 年起供三年；"+JUP+"），每年約 1.2 兆韓元，支持 2029 年後不塌陷，但不足以證明年增高於 10%；歷史：FY2023 21.4 兆 → FY2025 13.3 兆（EV 下行），成長並非單向"),
     "em": (0.08, 0.05, 0.02, "無公司量化指引")}),
}
for fam, (yl, d) in GRO.items():
    for k, n in SEGS:
        a, b, c, note = d[k]
        for s, v in zip(SC, (a, b, c)):
            inp(f"{fam}_{k}_{s}", f"情境 {s}：{n}營收年增 {yl}", "%/年", c if s == "B" else None, v, a if s == "B" else None, "Assumed",
                note, "情境 B 的敏感度低／高＝情境 C／A 值；無公司量化指引" if s == "B" else "A／C 以 B 上下設定")
for s, v in zip(SC, (550.0, 400.0, 250.0)):
    inp(f"q4op_{s}", f"情境 {s}：2026 年第四季營業利益", "十億韓元", 250.0 if s == "B" else None, v, 550.0 if s == "B" else None, "Assumed",
        "第三季 407.8（含 AMPC 122.5）；公司預期第四季維持獲利、美國產量增加使 AMPC 增加、既有 EV 專案減少壓低獲利（" + QT3 + "）。財報後券商第四季預估未找到", "一次性客戶補償估 3,000–4,000 億韓元（" + BGL + "）認列期間未載明，故區間取寬")
inp("tail_ev", "尾端事件：美國儲能需求、關稅或補貼政策急變，電池既有營收自 FY2027 起一次性變動", "%", -0.20, 0.0, None, "Assumed",
    "ESS 訂單集中在美國（2026 年逾 60 GWh）；公司未揭露客戶集中度", "基準 0；低案 −20% 只作尾端敏感度（個股模型原則第 10 節第 19 條）")

sec("C. 命題模組二：人形機器人電池＝線 4 全球人形出貨 × 每台電池容量 × 每 kWh 價格 × Samsung SDI 份額 × 爬坡 × 匯率（電池之下的命題子列）")
for y in range(2026, 2033):
    for s in SC:
        inp(f"ship_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形出貨 {y}（線 4）", "台", None, SHIP[y][s], None, "Derived",
            f"{L4} 下游取數!{SCOL[s]}{SHIP[y]['r']}（SHIP_{y}；A＝高、B＝基準、C＝低）", "照取線 4；口徑為全球、含小型機")
inp("hum_kwh", "每台人形電池容量（線 4，全尺寸）", "kWh/台", QK[1], QK[2], QK[3], "Derived", f"{L4} 下游取數!C{QK[0]}:E{QK[0]}（Q_BATTERY_KWH）", "照取線 4 低／基準／高；全尺寸口徑乘上含小型機的出貨量，子列偏高估（上限口徑）")
inp("hum_usd", "人形電池包每 kWh 價格（線 4）", "美元/kWh", PK[1], PK[2], PK[3], "Derived", f"{L4} 下游取數!C{PK[0]}:E{PK[0]}（P_BATTERY_KWH）", "照取線 4；全固態電池單價可能更高，無公開數字")
for s, v, lo, hi in (("A", 0.20, None, None), ("B", 0.08, 0.02, 0.20), ("C", 0.02, None, None)):
    inp(f"shr_{s}", f"情境 {s}：Samsung SDI 在人形機器人電池的份額", "%", lo, v, hi, "Assumed",
        "公司只說圓柱電池取得人形與航太新客戶、全固態電池已向人形客戶送樣、2027 下半年商業化（" + BW3 + "），客戶名與金額沒有揭露", "份額未找到：區間 2–20% 無獨立證據；子列規模極小（見 Val），結論不靠它")
inp("ramp_fy27", "子列爬坡：FY2027 占穩態比例（線性升到 FY2030＝100%）", "%", 0.0, 0.25, 0.5, "Assumed", "公司稱人形與航太電池供應自 2027 年起放量（" + BW3 + "）；比照 physical_ai/lg_innotek、sunny 爬坡設定", "FY2026 以前的人形相關營收已含在電池既有營收實績內，子列自 FY2027 起算")
inp("fx_usd", "韓元兌美元（子列換算用）", "KRW/US$", 1250.0, 1334.79, 1450.0, "Verified", YCL + "：KRW=X 2026-11-20 收盤 1,334.79", "低／高為 Assumed；只用於命題子列換算，不用於分部營收（分部成長率為韓元口徑）")
inp("gd_hum", "公司說法：人形與航太電池 2028 年占小型電池營收逾一成", "%", None, 0.10, None, "Interested-party", BW3, "小型電池營收公司未揭露，無法換算金額；只作對照，不進模型", CO)

sec("D. 損益表結構（標準損益表；K-IFRS 合併）：電池營業利益＝電池營收 × 不含 AMPC 利益率＋AMPC")
for fam, lab, vals, note in (
    ("bm_near", "電池營業利益率（不含 AMPC）FY2027（FY2028 取本列與長期值平均）", (0.075, 0.05, 0.02),
     "2026 年第三季（361.9 − 122.5）÷ 4,409.9 ＝ 5.4%（Derived，" + HQ3 + "）；第一季為虧損；FY2025 全年電池營業損失約 1.85 兆韓元。EV 既有專案減少、歐洲入門車款與 ESS 增加"),
    ("bm_long", "電池營業利益率（不含 AMPC）FY2029 起", (0.09, 0.065, 0.03),
     "合併營業利益率 FY2022 9.0%、FY2023 7.2%（" + SAI + "；當時 AMPC 很小）；公司稱正與客戶議價並提高能量密度與製程效率以因應 AMPC 縮減（" + BW3 + "，Interested-party）"),
    ("ampc_fy27", "AMPC（美國先進製造生產稅額抵減）FY2027", (1100.0, 800.0, 500.0),
     "2026 年第三季 122.5（年化 490）；SPE LFP 產線 2026 年 10 月量產、另兩條線 2027 上半年起投產（" + DS3 + "）；未來資產證券 2025-10 估 2027 年 ESS 相關 AMPC 1.1 兆韓元（Interested-party，" + MIR + "）；800 以每 kWh 45 美元、1,335 韓元換算約 13 GWh 美國產量，低於 2028 年前已接單的年均量（逾 60 GWh ÷ 約 2.25 年，含蔚山產品；" + ZD3 + "）（Derived）"),
    ("ampc_g", "AMPC 年增 FY2028–FY2029（法定縮減前）", (0.25, 0.15, 0.0),
     "Synergy Cells ESS 量產預計 2028 下半年至 2029 年初；美元計價、受匯率影響"),
    ("emm", "電子材料營業利益率 FY2027 起", (0.17, 0.15, 0.12),
     "FY2026 前三季 14.9%（111.4 ÷ 747.5）、2025 年第四季 16.6%、2025 年第一季 9.3%（Derived，各季新聞稿）")):
    for s, v in zip(SC, vals):
        inp(f"{fam}_{s}", f"情境 {s}：{lab}", "十億韓元" if fam == "ampc_fy27" else "%", vals[2] if s == "B" else None, v, vals[0] if s == "B" else None, "Assumed", note,
            "情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else "")
for y, v in ((2030, 0.75), (2031, 0.50), (2032, 0.25)):
    inp(f"ph_fy{str(y)[2:]}", f"AMPC 法定適用比例 {y}（2033 年起為 0）", "%", None, v, None, "Derived", "美國《降低通膨法》第 45X 條的逐年縮減時程；媒體只寫 2030 年起分階段縮減（" + DS3 + "；" + BGL + "），逐年比例本輪未回法條原文核對", "終值年（FY2033）AMPC 以 0 計，只保留下列轉嫁比例")
inp("ampc_keep", "AMPC 縮減後由客戶漲價或成本下降補回的比例（FY2030 起；終值亦同）", "%", None, 0.0, 0.5, "Assumed", "公司稱正與客戶議價以抵銷補貼減少（" + BW3 + "，Interested-party）；沒有已簽訂的價格條款可查", "基準 0（補貼歸零後不補回）；高案 50%")
inp("em_q4m", "電子材料 2026 年第四季營業利益率（只用於 FY2026 分部利益拆分顯示）", "%", None, "=act_9m_emop/act_9m_em", None, "Derived", "＝前三季電子材料營業利益 ÷ 前三季電子材料營收", "不影響合併營業利益與目標價")
inp("opex_q4", "2026 年第四季營業費用淨額（毛利 − 營業利益）", "十億韓元", None, 850.0, None, "Assumed", "2026 年第一季 740.4、第二季 733.5、第三季 963.2（毛利 − 公司口徑營業利益；Derived）", "只決定 FY2026 毛利與營業費用的拆分，不影響營業利益與目標價，故不設區間")
inp("opex_r", "營業費用淨額 ÷ 營收 FY2027 起", "%", None, 0.17, None, "Derived", "FY2023 10.4%、FY2024 16.5%、FY2025 24.0%、FY2026 前三季 20.3%（（毛利 − 營業利益）÷ 營收；" + SAI + "）", "只決定毛利與營業費用的拆分；營業利益由分部利益率與 AMPC 推導，對目標價沒有影響，故不設區間")
inp("eq_q4", "2026 年第四季權益法損益（三星顯示 10.22% 等）", "十億韓元", 0.0, 150.0, 250.0, "Assumed", "2025 年第四季 351.2（持股 15.22%）；2026 年第三季 −35.8（" + BW3 + "；原因未載明）", "只影響 FY2026 淨利與 EPS；不進 Comparable（用核心 EPS）")
inp("eq_run", "權益法損益 FY2027 起（每年；＝FY2022–25 平均 × 10.22 ÷ 15.22）", "十億韓元", 300.0, "=AVERAGE(1039.697,1017.238,801.186,838.221)*10.22/15.22", 800.0, "Derived", SAI + "：FY2022 1,039.7、FY2023 1,017.2、FY2024 801.2、FY2025 838.2（持股 15.22% 時）；" + SDC, "只影響報表淨利與 EPS；估值以持股價值另計（DCF 加回持股、Comparable 用核心 EPS＋持股每股價值），本列不進目標價")
inp("nonop_q4", "2026 年第四季業外收支淨額（不含權益法；利息、匯兌、資產減損等）", "十億韓元", -180.0, -100.0, -50.0, "Assumed", "2026 年第一季 −2.4、第二季 −126.4、第三季 −110.5（稅前 − 營業利益 − 權益法；Derived）", "")
inp("nonop_run", "業外收支淨額 FY2027 起（每年；不含權益法）", "十億韓元", -550.0, -350.0, -200.0, "Assumed", "FY2023 −180.9、FY2024 −637.2、FY2025 −479.8、FY2026 前三季 −239.3（Derived，" + SAI + "）；2026 年第三季借款減少 3.59 兆韓元（" + BW3 + "）", "借款 8.52 兆 × 約 4.5% ≈ 380，另有其他業外收入")
inp("tax_w", "有效稅率（2026 年第四季起；權益法損益不課）", "%", 0.18, 0.22, 0.26, "Assumed", "FY2022 23.1%、FY2023 16.9%、FY2024 1.3%；FY2025 與 2026 前三季為所得稅利益（" + SAI + "）", "AMPC 在美國免稅，本模型不另調（稅負偏保守）")
inp("nci_q4", "2026 年第四季非控制權益損益", "十億韓元", 40.0, 60.0, 130.0, "Assumed", "2026 年第一季 84.3、第二季 129.4、第三季 47.2（" + SAI + "；" + QT3 + "）", "2026 年 8 月買回 GM 持有的印第安納廠股權後，少數股權主要剩 StarPlus Energy")
inp("nci_k", "非控制權益損益 ÷ AMPC（FY2027 起）", "x", 0.25, 0.40, 0.60, "Assumed", "2026 年第三季 47.2 ÷ 122.5 ＝ 0.39（Derived）；AMPC 主要在美國合資廠 StarPlus Energy 產生（Stellantis 持股比例本輪未回原文核對）", "各合資廠損益未揭露；前兩季比值無法計算（AMPC 未找到）")

sec("E. 現金流與股東回饋")
inp("da_fy26", "折舊攤銷 FY2026", "十億韓元", 2300.0, 2340.0, 2380.0, "Assumed", "第一季 583.6、第二季 599.1（" + SAI + "）、第三季 575.6（EBITDA 983.4 − 營業利益 407.8，" + BW3 + "）；FY2025 2,103.0", "第四季以前三季水準估")
inp("capex_fy26", "資本支出 FY2026（有形＋無形）", "十億韓元", 2100.0, 2400.0, 3000.0, "Assumed", "第一季 589.4、第二季 503（" + QT1 + "；" + QT2 + "）；至 2026-06-30 近四季 2,367.5；FY2025 3,123.0、FY2024 6,356.7（" + SAC + "）", "下半年有 LFP 產線轉換、買回印第安納廠股權後的建廠支出；公司未給全年金額")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.11, 0.125, 0.14, "Derived", "FY2023 8.1%、FY2024 11.3%、FY2025 15.9%、FY2026（模型）約 13.8%（Derived，" + SAC + "）", "營收回升後比率下降")
inp("cx_near", "資本支出 ÷ 營收 FY2027–FY2028", "%", 0.12, 0.15, 0.19, "Assumed", "FY2023 18.9%、FY2024 38.3%、FY2025 23.5%、FY2026（模型）約 14%（Derived，" + SAC + "）；出售三星顯示持股所得將投入印第安納廠、匈牙利與韓國設施（" + DS3 + "）", "")
inp("cx_long", "資本支出 ÷ 營收 FY2029 起", "%", 0.09, 0.11, 0.13, "Assumed", "FY2021–22 約 14–17%；長期以略低於折舊率設定（成長放緩）", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.15, 0.25, 0.35, "Derived", "2025 年底（應收 2,405.2＋存貨 2,936.3 − 應付 1,070.9）÷ 營收 ＝ 32%（Derived，" + SAB + "）", "基準取存量比率略下（ESS 有預收款）")
inp("payout", "股利支付率（占前一年歸屬母公司淨利；FY2028 起）", "%", 0.0, 0.10, 0.20, "Assumed", "公司政策：2025–2027 年不配發現金股利，2028 年再檢討（" + QT1 + "；" + PR24 + "）；FY2021–24 每股 1,000 韓元上下", "FY2026–27 股利為 0；只用於收支關卡，不進 DCF")

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30 速報）")
inp("px", "股價（2026-11-20 收盤，韓元）", "韓元", None, 402500.0, None, "Verified", YCL + "：006400.KS 2026-11-20 收盤 402,500", "未還原股利。2026-09-15 資料商頁面價 547,000、2026-10-13 收盤 560,000（" + SHN + "）、2026-11-09 收盤 415,000；第三季財報優於預期後仍下跌，個別原因未查核")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通股數（普通股＋特別股，扣庫藏股）", "百萬股", None, 78.69, None, "Verified", SAB + "；" + SAS + "：78.69 百萬股", "含特別股約 1.4 百萬股（以同價計，略高估市值）；2025 年現金增資後股數；潛在稀釋證券未找到")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_out", None, "Derived", "＝上列", "")
inp("cash_v", "現金及約當現金（2026-09-30）", "十億韓元", None, 2357.3, None, "Verified", BW3 + "：2 兆 3,573 億韓元；" + SAB, "短期金融商品第三季未列（第二季 102.6），不計")
inp("debt_v", "借款與公司債（2026-09-30）", "十億韓元", None, 8521.4, None, "Verified", BW3 + "：8 兆 5,214 億韓元（季減 3 兆 5,895 億，部分以出售三星顯示持股所得償還）；" + SAB, "")
inp("lease_v", "租賃負債（2026-06-30：流動 54.2＋非流動 117.9；第三季未列）", "十億韓元", None, "=54.217+117.858", None, "Verified", SAB, "第二季借款 12,110.9＝資料商總債務 12,283.0 − 租賃 172.1，可知第三季借款 8,521.4 不含租賃")
inp("nci_v", "非控制權益（帳面，2026-06-30；類債項目）", "十億韓元", 1500.0, 2537.387, 3500.0, "Verified", SAB + "：2026-06-30 為 2,537.4；2026-09-30 未列", "低／高為 Assumed：8 月買回 GM 持有的印第安納廠股權後帳面應下降（金額未找到）；若以少數股東應占獲利資本化則更高")
inp("sdc_sh", "三星顯示剩餘持股（百萬股；持股 10.22%）", "百萬股", None, 26.768419, None, "Verified", SDC, "")
inp("sdc_px", "三星顯示每股交易價（2026-08 三星顯示買回價）", "韓元", None, 340000.0, None, "Interested-party", SDC, "關係人之間的買回價，非市場成交；帳面價值未揭露", "買賣雙方同屬三星集團（立場：交易價未必等於公允價）")
inp("sdc_disc", "三星顯示持股折價（未上市、少數股權、變現需買方）", "%", 0.0, 0.20, 0.40, "Assumed", "折價約等於處分利益的稅與變現成本（假設）；沒有可查的折價依據；韓國控股型持股常見折價三到五成（未逐一查證）", "基準 20%；低＝照交易價、高＝四成")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("rf", "無風險利率（南韓 10 年期公債）", "%", None, 0.0383, None, "Verified", KTB, "2026-11-23 值，距股價日 1 個交易日")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "南韓國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "Damodaran 南韓（Aa2）約 0.5–0.7%（本輪未回原文核對：不作 Verified）", "")
inp("beta", "β（Samsung SDI 與同業 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*1.75+0.33,0.67*MEDIAN(0.98,0.47,0.87)+0.33)", "=E{r}+0.3", "Derived",
    SAS + "：Samsung SDI 5 年 β 1.75；" + PLG + " 0.98；" + PCA + " 0.47；" + PPA + " 0.87", "Blume 0.67β＋0.33；兩來源＝自身（1.50）與同業中位數（0.91）；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, 0.045, None, "Assumed", "FY2025 利息支出 313.4 ÷ 年底總債務 11,071.6 ≈ 2.8%（含低利政策性借款）；取無風險利率加約 0.7 個百分點（Derived／Assumed）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業 EV/EBITDA × FY2028 不含 AMPC 的 EBITDA＋AMPC 現值＋淨現金＋三星顯示持股 − 非控制權益帳面）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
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
    P_ = wb_["PL"]; hb = op = da = ebr = rvr = amr = None
    for r in range(1, P_.max_row + 1):
        v = P_.cell(r, 1).value
        if v == "情境 B（基準）": hb = r; continue
        if hb and v == "情境 C（保守）": break
        if hb and isinstance(v, str):
            if v.startswith("EBITDA"): ebr = r
            if v == "營業利益": op = r
            if v.startswith("北美生產補助") and amr is None: amr = r
            if v == "折舊攤銷": da = r
            if v.startswith("營收（合併") and rvr is None: rvr = r
    if "ebitda27_b" in wb_.defined_names:
        sh_, ref = list(wb_.defined_names["ebitda27_b"].destinations)[0]
        eb = wb_[sh_][ref.replace("$", "")].value
    if eb is None:
        eb = P_.cell(ebr, 7).value if ebr else P_.cell(op, 7).value + P_.cell(da, 7).value
    return dict(file=os.path.relpath(fs[0], ROOT), ebitda=float(eb), rev26=float(P_.cell(rvr, 6).value), ampc=[float(P_.cell(amr, c).value) for c in range(7, 13)] if amr else None, **inv_)

PM = _peer_model("lges")     # LG Energy Solution 模型（physical_ai/lges/）
LG_EV = PM["px"] * PM["sh_v"] / 1000 - PM["cash_v"] + PM["debt_v"] + PM["lease_v"] + PM["nci_v"]
EVM_CATL = (1110 * 227.779999 / 237.60 - 241.035 + 36.336 - 72.841) / 152.48
EVM_PANA = (9860 - 9250 * (1 - 2687 / 3963)) / (0.25 * 1068.086 + 0.75 * 1225.415)
EVM_LGES = LG_EV / PM["ebitda"]      # 只供 Python 端反解基準；成品用 In 頁公式（扣 AMPC 現值）
LG_PX0 = 299500      # 公式裡寫 2026-11-20 錨點收盤；最新收盤由每週換價改寫（lges 成品已換到新收盤，照抄其 px 會讓換價找不到錨點）
PEERS_EV = [EVM_CATL, EVM_PANA, EVM_LGES]
sec("G. 同業 EV/EBITDA（兩家電池模型統一口徑：分子＝2026-12-23 收盤的企業價值，分母＝同業 FY2027 前瞻 EBITDA；中位數只取寧德時代、億緯鋰能、LG Energy Solution 三家純電池公司，Panasonic 只作對照）")
inp("evm_catl", "EV/EBITDA：寧德時代 300750.SZ（2026-11-20 市值 − 淨現金＋少數股東權益 − 長期股權投資，÷ FY2027 前瞻 EBITDA）", "x", None, "=(1110*227.779999/237.60-241.035+36.336-72.841)/152.48", None, "Derived",
    PCA + "：市值 1,110（十億人民幣，頁面價 237.60）；" + CT3 + "；" + YCL + "：227.78；" + MSC,
    "v0.2 改用 2026 年第三季底實際值（十億人民幣）：淨現金 241.035＝貨幣資金 369.814＋交易性金融資產 62.780 − 短期借款 39.898 − 一年內到期 16.871 − 長期借款 76.355 − 應付債券 52.738 − 租賃 4.065 − 長期應付 1.632；加少數股東權益 36.336；扣長期股權投資帳面 72.841（這些投資的利益不在 EBITDA 內，與三星 SDI 另加三星顯示持股同口徑）。沒有美國 AMPC，不必調整。分母為資料商彙整的 FY2027 EBITDA 預估（頁面 2026-10-26，未隨股價更新）；市值沿用資料商頁 1,110 按收盤調整", DV)
inp("evm_pana", "EV/EBITDA：Panasonic Holdings 6752.T（2026-11-20 企業價值 ÷ 曆年 2027 前瞻 EBITDA）", "x", None, "=(9860-9250*(1-2687/3963))/(0.25*1068.086+0.75*1225.415)", None, "Derived",
    PPA + "：企業價值 9.86 兆、市值 9.25 兆日圓（頁面價 3,963）；" + YCL + "：2,687；" + MSP,
    "整家公司口徑（綜合電機，電池只是其中一個事業；Panasonic Energy 分部的倍數未取得）。3 月決算，以 FY2027／3 × 0.25＋FY2028／3 × 0.75 換算為曆年 2027。預估頁面早於 10-16 之後 32% 的股價下跌，EBITDA 預估可能已下修（倍數偏低的風險）", DV)
inp("evm_lges", "EV/EBITDA：LG Energy Solution 373220.KS（lges 模型 In 頁同一組數字，扣 AMPC 現值，÷ 其情境 B FY2027 不含 AMPC 的 EBITDA）", "x", None,
    f"=({LG_PX0}*{PM['sh_v']:.4f}/1000-{PM['cash_v']:.3f}+{PM['debt_v']:.3f}+{PM['lease_v']:.3f}+{PM['nci_v']:.3f}-lg_ampc_pv)/({PM['ebitda']:.3f}-{PM['ampc'][0]:.3f})", None, "Derived",
    f"{PM['file']}：In 頁 px {PM['px']:,.0f}、sh_v {PM['sh_v']:,.2f}、cash_v {PM['cash_v']:,.1f}、debt_v {PM['debt_v']:,.1f}、lease_v {PM['lease_v']:,.1f}、nci_v {PM['nci_v']:,.1f}；Val 頁情境 B FY2027 EBITDA {PM['ebitda']:,.1f}、PL 頁北美生產補助 {PM['ampc'][0]:,.1f}",
    "企業價值＝市值＋借款與公司債＋租賃 − 現金＋非控制權益帳面 − AMPC 現值（lg_ampc_pv）；分母不含 AMPC，為對方模型的情境 B 預估（不是資料商共識），不另取資料商值。兩家互為同業、共用同一組倍數證據，兩家評等不算兩條獨立證據。長期投資帳面未取得、未扣（倍數略高估；只影響上緣）")
inp("ev_med", "同業 EV/EBITDA 中位數（不含 AMPC、扣除非併表投資；寧德時代、億緯鋰能、LG Energy Solution 三家純電池公司；其中 1 家互為同業）", "x",
    "=evm_catl", "=MEDIAN(evm_catl,evm_eve,evm_lges)", "=evm_lges", "Derived",
    "v0.2（12 月 25 日）改為三家純電池公司中位數：原中位數恰好落在 Panasonic，但能源事業只占 Panasonic FY2026 營收約 18%、車用電池約 9%（physical_ai/panasonic 模型 README），倍數反映的是家電、空調與零組件，不是電池；改以億緯鋰能（電動車、儲能、消費型電池並重）取代",
    "LG Energy Solution 業務最接近（韓國上市、美國儲能、AMPC、合資廠），但流通在外比例約兩成、倍數含稀缺溢價；寧德時代與億緯鋰能被美國政策排除、倍數含中國市場折價。中位數由億緯鋰能一家決定；三家口徑一致：扣非併表投資、加少數股東權益、不含 AMPC；低＝寧德時代、高＝LG Energy Solution")
inp("rel_k", "相對倍數調整係數（基準 1＝不調整）", "x", 0.75, 1.0, 1.30, "Assumed",
    "兩家電池模型統一以 1.00 為基準；Samsung SDI 自身歷年 EV/EBITDA 與同業歷年倍數未取得，無法計算歷史相對倍數", "低 0.75／高 1.30 無獨立證據，只用於敏感度")
inp("evs_med", "同業 EV／營收中位數（LG Energy Solution＝lges 模型企業價值 ÷ 其情境 B FY2026 營收、寧德時代 1.55、Panasonic 1.29）", "x", None, f"=MEDIAN({LG_EV:.1f}/{PM['rev26']:.1f},1.55,1.29)", None, "Derived", f"{PM['file']}；{PCA}；{PPA}", "只作對照，不進模型；寧德時代與 Panasonic 為資料商歷史營收口徑、頁面日不一", DV)
inp("cons_tp", "賣方平均目標價（32 位；資料商頁面 2026-10-02；第三季財報前）", "韓元", None, 732250.0, None, "Interested-party", SAS, "只作對照，不進模型；財報後的券商目標價未找到", DV)
inp("cons_rev26", "資料商共識：FY2026 營收（28 位；2026-09-15 頁面）", "十億韓元", None, 15900.0, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("cons_rev27", "資料商共識：FY2027 營收", "十億韓元", None, 20160.0, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("cons_eps27", "資料商共識：FY2027 EPS（調整後；財報前、持股 15.22% 時）", "韓元", None, 18460.0, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("cs_ampc27", "未來資產證券（2025-10）：2027 年 ESS 相關 AMPC", "十億韓元", None, 1100.0, None, "Interested-party", MIR, "只作對照，不進模型", SS)

# v0.2 新增（放在 In 頁最尾，既有列位不動）
inp("evm_eve", "EV/EBITDA：億緯鋰能 300014.SZ（2026-11-20 市值＋淨負債＋少數股東權益 − 長期股權投資，÷ FY2027 前瞻 EBITDA）", "x", 5.8, "=(44.4*2.207407+18.59+0.237-11.477)/14.926", 7.25, "Derived", EVE + "；" + EV3 + "；" + SW3,
    "十億人民幣。淨負債 18.59 為第三季底實際值＝短期借款 1.723＋一年內到期 7.731＋長期借款 25.226＋租賃 0.059＋長期應付 0.195 − 貨幣資金 11.765 − 交易性金融資產 4.580；已加少數股東權益 0.237，已扣長期股權投資帳面 11.477（主要是思摩爾國際；利益不在 EBITDA 內）。核對：東吳證券 FY2027 EBITDA 163.05 億含投資收益 16.94 億，扣除後 146.11 億，倍數 6.62，與本列相近。高＝不扣投資；低＝假設。資料商的 EBITDA 是否含投資收益未載明：若含聯營公司利益（年約 11 億），倍數約 7.0；若再剔除其他收益（政府補助等，年約 8.5 億），約 7.4，後者會讓評等回到中立（12 月 23 日收盤）。市值＝收盤 × 2.207407 十億股（12 月 11 日市值 894 億 ÷ 當日收盤 40.5）；分母為 10 月 9 日資料商彙整預估", DV)
inp("lg_ampc_pv", "LG Energy Solution 北美生產補助現值（FY2027–FY2032，十億韓元）", "十億韓元", None, "=" + "+".join(f"{a:.3f}/(1+wacc)^{n + 0.5}" for n, a in enumerate(PM["ampc"])), None, "Derived", f"{PM['file']}：PL 頁情境 B 北美生產補助", "補助依法到 FY2032 遞減完、FY2033 歸零，不可當成永續獲利乘倍數；折現率沿用本模型 WACC，稅前（與三星 SDI 同一處理）")
inp("evm_old", "對照：億緯鋰能 EV/EBITDA 舊口徑（未扣長期股權投資、淨負債用資料商 2026 年底預估 235 億）", "x", None, "=(44.4*2.207407+23.5)/14.926", None, "Derived", EVE, "只作對照：與『補貼當永續獲利』的舊做法一起列在 Val 與 Sens 頁", DV)

FAMS = ([(f"{fam}_{k}", f"{n}營收年增 {GRO[fam][0]}") for fam in GRO for k, n in SEGS] +
        [("q4op", "2026 年第四季營業利益")] + [(f"ship_fy{str(y)[2:]}", f"全球人形出貨 {y}（線 4）") for y in range(2026, 2033)] +
        [("shr", "Samsung SDI 人形機器人電池份額"), ("bm_near", "電池營業利益率（不含 AMPC）FY2027"), ("bm_long", "電池營業利益率（不含 AMPC）FY2029 起"),
         ("ampc_fy27", "AMPC FY2027"), ("ampc_g", "AMPC 年增 FY2028–FY2029"), ("emm", "電子材料營業利益率 FY2027 起")])

KEYS = ["c_btl", "hum", "c_bt", "c_em", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "op_bt", "op_em", "ampc", "btm", "eqi", "nonop", "pbt", "tax", "nci", "ni", "nim",
        "sh", "eps", "nig", "eps_core", "da", "cx", "dwc", "fcff", "div", "fcfad", "ship", "rp", "ampc_full", "op_tv"]
LAB = ["電池：既有產品（電動車、儲能、小型電池）", "電池：人形機器人電池（命題子列；線 4 出貨 × 每台容量 × 每 kWh 價格 × 份額）", "電池營收", "電子材料營收",
       "營收（合併）", "檢查：電池兩子列合計 − 電池營收（應為 0）", "檢查：分部合計 − 合併營收，四捨五入到十億韓元（應為 0）",
       "營收年增率", "營業成本", "毛利", "毛利率", "營業費用淨額（毛利 − 營業利益；銷管＋研發 − 其他營業損益）", "營業利益", "營業利益率", "其中：電池營業利益（含 AMPC）", "其中：電子材料營業利益",
       "其中：AMPC（美國先進製造生產稅額抵減；含在電池營業利益內）", "參考：電池營業利益率（含 AMPC）", "其中：權益法損益（三星顯示等；含在業外）", "業外收支淨額（含權益法損益）", "稅前利益", "所得稅",
       "非控制權益損益（扣除項；歷史含停業部門與特別股調整）", "稅後淨利（歸屬母公司）", "淨利率", "平均股數（百萬股）", "EPS（基本，韓元）", "淨利年增率", "核心 EPS（不含權益法損益，韓元；對照用）",
       "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（前一年淨利 × 支付率；FY2026–27 依公司政策為 0）",
       "自由現金流扣股利（收支關卡用）", "參考：全球人形出貨（台，線 4）", "參考：子列爬坡（占穩態）", "參考：AMPC 法定縮減前金額", "參考：終值用營業利益（扣除法定歸零的 AMPC，只留轉嫁比例）"]
assert len(KEYS) == len(LAB)
NA = "未取得"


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
    H["A1"] = "Hist — 歷史財務（年度；十億韓元；K-IFRS 合併）。主來源為資料商轉載的法定財報；營業利益 FY2024、FY2025 用公司公告口徑（含其他營業損益，與資料商不同）；DART 事業報告書原文未逐項核對。公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    S1 = "資料商損益表（網址見 Sources 頁）"; S2 = "資料商現金流量表（網址見 Sources 頁）"
    HR = [("h_rev", "營收", 21436.788, 16592.249, 13266.731, "Verified", S1 + "；公司公告 FY2024 16 兆 5,922 億、FY2025 13.27 兆韓元。FY2023 為偏光膜事業列為停業部門後的重編數"),
          ("h_cogs", "營業成本", 17654.581, 13498.685, 11804.981, "Verified", S1),
          ("h_gp", "毛利", 3782.207, 3093.564, 1461.749, "Verified", S1),
          ("h_opex", "營業費用淨額（＝毛利 − 營業利益；銷管＋研發 − 其他營業損益）", "=B5-B7", "=C5-C7", "=D5-D7", "Derived", "資料商銷管＋研發：FY2023 2,167.4、FY2024 2,749.4、FY2025 3,365.0；差額為公司口徑的其他營業損益"),
          ("h_op", "營業利益（公司口徑）", 1545.489, 363.3, -1722.4, "Verified", "FY2023 資料商重編數 1,545.5（原公告 1 兆 6,334 億含停業部門）；FY2024 公司公告 3,633 億；FY2025 公司公告營業損失 1.72 兆（四季相加 −1,722.4）。資料商口徑 FY2024 273.4、FY2025 −1,997.5 不採用"),
          ("h_nonop", "業外收支淨額（＝稅前利益 − 營業利益；含權益法損益）", "=B9-B7", "=C9-C7", "=D9-D7", "Derived", "含權益法損益、利息、匯兌、資產減損（FY2024 126.3、FY2025 219.8）"),
          ("h_pbt", "稅前利益", 2381.808, 527.322, -1364.016, "Verified", S1),
          ("h_tax", "所得稅", 403.149, 6.860, -489.175, "Verified", S1),
          ("h_nci", "非控制權益損益等（＝稅前 − 所得稅 − 歸屬母公司淨利；含停業部門損益與特別股調整）", "=B9-B10-B12", "=C9-C10-C12", "=D9-D10-D12", "Derived", "資料商非控制權益：FY2023 56.8、FY2024 −23.8、FY2025 64.6；其餘為停業部門損益"),
          ("h_ni", "稅後淨利（歸屬母公司普通股）", 2009.207, 599.290, -636.807, "Verified", S1),
          ("h_eps", "基本 EPS（韓元）", 30045.28, 8961.66, -8624.65, "Verified", S1),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ EPS）", "=B12/B13*1000", "=C12/C13*1000", "=D12/D13*1000", "Derived", "2025 年現金增資後年底 78.69 百萬股"),
          ("h_eqi", "權益法損益（三星顯示等；持股 15.22% 時）", 1017.238, 801.186, 838.221, "Verified", S1),
          ("h_da", "折舊攤銷", 1727.972, 1874.864, 2102.990, "Verified", S2),
          ("h_cx", "資本支出（有形＋無形資產取得）", "=4048.247+12.459", "=6271.319+85.344", "=3066.851+56.100", "Verified", S2),
          ("h_s_bt", "分部營收：電池", NA, NA, "=D3-D19", "Derived", "FY2025＝合併營收 − 電子材料；FY2023、FY2024 全年分部值本輪未取得"),
          ("h_s_em", "分部營收：電子材料", NA, NA, "=195.9+249.8/1.145+275.7/1.189+236.7", "Derived", "FY2025＝第一季 195.9＋第二、三季由 2026 年同季值 ÷（1＋年增率）回推＋第四季 236.7（各季新聞稿）"),
          ("h_btop", "電池營業利益", NA, NA, "=D7-D21", "Derived", "FY2025＝合併營業利益 − 電子材料（2025 年第一季 −452.4、第四季 −338.5 為公司公告）"),
          ("h_emop", "電子材料營業利益", NA, NA, "=18.3+44.5/1.348+45.9/1.183+39.3", "Derived", "FY2025＝第一季 18.3＋第二、三季由 2026 年同季值回推＋第四季 39.3"),
          ("h_dps", "每股股利（韓元）", 1000.0, 1000.0, 0.0, "Verified", S1 + "；FY2025 起依政策不配息（2025–2027）"),
          ("h_wc", "營運資金變動（現金流量表：應收＋存貨＋應付＋其他營業資產負債）", "=-484.141-134.097-119.589-181.850", "=-271.539+252.002-1277.947-1338.548", "=645.806-46.670+187.330-1073.107", "Verified", S2 + "（負值＝營運資金增加）")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(k + "_fy23", f"Hist!$B${i}"); dn(k + "_fy24", f"Hist!$C${i}"); dn(k + "_fy25", f"Hist!$D${i}")
    assert [h[0] for h in HR].index("h_gp") == 2 and [h[0] for h in HR].index("h_op") == 4 and [h[0] for h in HR].index("h_pbt") == 6 and [h[0] for h in HR].index("h_ni") == 9
    assert [h[0] for h in HR].index("h_s_em") == 16 and [h[0] for h in HR].index("h_emop") == 18
    H.column_dimensions["A"].width = 52

    # ---------------- Q（官方分部對帳） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（電池、電子材料）營收與營業利益（十億韓元）。分部對帳：分部合計 − 合併（公司新聞稿以億韓元揭露，四捨五入到十億韓元後應為 0）"
    hdr(Q, 2, ["項目", "FY2025", "Q1'26", "Q2'26", "Q3'26", "前三季'26", "標記", "來源", "來源誘因"])
    def qrow(i, lab, vals, tag, src, inc="發行公司（立場：自家財報）", total="sum"):
        Q.cell(i, 1, lab)
        for j, v in enumerate(vals):
            c = Q.cell(i, 2 + j, v)
            if not isinstance(v, str): c.font = BLUE
        if total == "sum": Q.cell(i, 6, f"=SUM(C{i}:E{i})")
        elif total is not None: Q.cell(i, 6, total)
        Q.cell(i, 7, tag); Q.cell(i, 8, src); Q.cell(i, 9, inc)
    QS = "公司各季新聞稿與業績報導（網址見 Sources 頁）；FY2025 見 Hist 頁說明"
    qrow(3, "電池營收", ("=h_s_bt_fy25", 3354.4, 3519.0, 4409.9), "Verified", QS)
    qrow(4, "電子材料營收", ("=h_s_em_fy25", 222.0, 249.8, 275.7), "Verified", QS)
    Q.cell(5, 1, "分部營收合計")
    for L in "BCDEF": Q[f"{L}5"] = f"=SUM({L}3:{L}4)"
    qrow(6, "合併營收", ("=h_rev_fy25", 3576.353, 3768.808, 4685.6), "Verified", "資料商損益表；第三季公司公告 4 兆 6,856 億韓元")
    Q.cell(7, 1, "差額：分部營收合計 − 合併營收（未四捨五入；來自億韓元揭露單位）")
    Q.cell(8, 1, "檢查：分部營收合計 − 合併營收，四捨五入到十億韓元（應為 0）")
    for L in "BCDEF":
        Q[f"{L}7"] = f"={L}5-{L}6"; Q[f"{L}8"] = f"=ROUND({L}5-{L}6,0)"
    qrow(9, "合併營業利益（公司口徑）", ("=h_op_fy25", -155.6, 203.8, 407.8), "Verified", QS)
    qrow(10, "電池營業利益（含 AMPC）", ("=h_btop_fy25", -176.6, 159.3, 361.9), "Verified", QS)
    qrow(11, "電子材料營業利益", ("=h_emop_fy25", 21.0, 44.5, 45.9), "Verified", QS)
    Q.cell(12, 1, "檢查：分部營業利益合計 − 合併營業利益，四捨五入到十億韓元（應為 0）")
    for L in "BCDEF": Q[f"{L}12"] = f"=ROUND({L}10+{L}11-{L}9,0)"
    qrow(13, "AMPC（含在電池營業利益內）", (NA, NA, NA, "=act_q3_ampc"), "Verified", "Herald 經濟 2026-10-29（第三季 1,225 億韓元）；其餘各季未找到", total='="未取得"')
    Q.cell(14, 1, "合併營業利益率"); Q.cell(15, 1, "電池營業利益率（含 AMPC）"); Q.cell(16, 1, "電池營業利益率（不含 AMPC）"); Q.cell(17, 1, "電子材料營業利益率"); Q.cell(18, 1, "電子材料占合併營收")
    for L in "BCDEF":
        Q[f"{L}14"] = f"={L}9/{L}6"; Q[f"{L}15"] = f"={L}10/{L}3"
        Q[f"{L}16"] = f'=IF(ISNUMBER({L}13),({L}10-{L}13)/{L}3,"未取得")'
        Q[f"{L}17"] = f"={L}11/{L}4"; Q[f"{L}18"] = f"={L}4/{L}6"
        for rr_ in range(14, 19): Q[f"{L}{rr_}"].number_format = "0.0%"
    for rr_ in range(14, 19): Q.cell(rr_, 7, "Derived")
    Q.cell(19, 1, "註：公司只揭露電池與電子材料兩個分部；電池之下的電動車、儲能（ESS）、小型電池營收金額沒有揭露。FY2023、FY2024 全年分部值本輪未取得；FY2025 由各季公告值與年增率回推（Derived）。")
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：兩個官方分部營收（電池之下含人形機器人電池命題子列）→ 標準損益表（K-IFRS 合併）→ 現金流（十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）"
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
            w("chk1", f'=IF(ISNUMBER({cell("c_bt")}),ROUND({cell("c_btl")}+{cell("hum")}-{cell("c_bt")},6),0)')
            w("chk2", f'=IF(ISNUMBER({cell("c_bt")}),ROUND({cell("c_bt")}+{cell("c_em")}-{cell("rev")},0),0)')
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("gr", f"={cell('rev')}/{prev('rev')}-1" if y > 2023 else '="未取得"')
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")" if y > 2023 else '="未取得"')
            w("btm", f'=IF(ISNUMBER({cell("op_bt")}),{cell("op_bt")}/{cell("c_bt")},"未取得")')
            w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("eps_core", f"=({cell('ni')}-{cell('eqi')})/{cell('sh')}*1000")
            if y <= 2025:
                yy = "fy" + str(y)[2:]
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("nonop", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("ni", "ni"), ("nci", "nci"), ("eqi", "eqi"),
                              ("sh", "sh"), ("da", "da"), ("cx", "cx"), ("c_bt", "s_bt"), ("c_em", "s_em"), ("op_bt", "btop"), ("op_em", "emop")):
                    w(k, f"=h_{hk}_{yy}")
                w("c_btl", f"={cell('c_bt')}"); w("hum", 0); w("rp", 0); w("eps", f"=h_eps_{yy}"); w("ampc", '="未取得"')
                w("dwc", f"=-h_wc_{yy}")
                continue
            if y == 2026:
                w("c_btl", f"=act_9m_bt+q4b_bt*(1+gq4_bt_{s})"); w("hum", 0); w("rp", 0); w("ship", f"=ship_fy26_{s}")
                w("c_em", f"=act_9m_em+q4b_em*(1+gq4_em_{s})")
                w("c_bt", f"={cell('c_btl')}+{cell('hum')}"); w("rev", f"={cell('c_bt')}+{cell('c_em')}")
                w("op", f"=act_9m_opi+q4op_{s}"); w("op_em", f"=act_9m_emop+q4b_em*(1+gq4_em_{s})*em_q4m"); w("op_bt", f"={cell('op')}-{cell('op_em')}")
                w("ampc", '="未取得"')
                w("opex", "=act_9m_gp-act_9m_opi+opex_q4"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("eqi", "=act_9m_eq+eq_q4"); w("nonop", "=act_9m_pbt-act_9m_opi+nonop_q4+eq_q4"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"=act_9m_pbt-act_9m_nit+({cell('pbt')}-act_9m_pbt-eq_q4)*tax_w"); w("nci", "=act_9m_nci+nci_q4")
                w("ni", f"={cell('pbt')}-{cell('tax')}-{cell('nci')}")
                w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", 0)
            else:
                gk = "gnx" if y == 2027 else "glt"
                tail = "*(1+tail_ev)" if y == 2027 else ""
                yy = str(y)[2:]
                w("c_btl", f"={prev('c_btl')}*(1+{gk}_bt_{s}){tail}"); w("c_em", f"={prev('c_em')}*(1+{gk}_em_{s})")
                w("ship", f"=ship_fy{yy}_{s}"); w("rp", f"=MIN(1,ramp_fy27+(1-ramp_fy27)*({y}-2027)/3)")
                w("hum", f"={cell('ship')}*hum_kwh*hum_usd*shr_{s}*{cell('rp')}*fx_usd/1000000000")
                w("c_bt", f"={cell('c_btl')}+{cell('hum')}"); w("rev", f"={cell('c_bt')}+{cell('c_em')}")
                w("ampc_full", f"=ampc_fy27_{s}" if y == 2027 else (f"={prev('ampc_full')}*(1+ampc_g_{s})" if y <= 2029 else f"={prev('ampc_full')}"))
                w("ampc", f"={cell('ampc_full')}" if y <= 2029 else f"={cell('ampc_full')}*(ph_fy{yy}+(1-ph_fy{yy})*ampc_keep)")
                bm = f"bm_near_{s}" if y == 2027 else (f"(bm_near_{s}+bm_long_{s})/2" if y == 2028 else f"bm_long_{s}")
                w("op_bt", f"={cell('c_bt')}*{bm}+{cell('ampc')}"); w("op_em", f"={cell('c_em')}*emm_{s}")
                w("op", f"={cell('op_bt')}+{cell('op_em')}"); w("op_tv", f"={cell('op')}-{cell('ampc')}+{cell('ampc_full')}*ampc_keep")
                w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("eqi", "=eq_run"); w("nonop", "=nonop_run+eq_run"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"=({cell('pbt')}-{cell('eqi')})*tax_w"); w("nci", f"=nci_k*{cell('ampc')}"); w("ni", f"={cell('pbt')}-{cell('tax')}-{cell('nci')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'cx_near' if y <= 2028 else 'cx_long'}*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})"); w("div", f"=payout*MAX(0,{prev('ni')})" if y >= 2028 else 0)
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
        P.cell(R["c_btl"], 2, "FY2026＝前三季實績＋2025 年第四季 ×(1＋第四季年增)；FY2027 ×(1＋年增)×(1＋尾端事件)；FY2028 起 ×(1＋年增)。FY2023–24 分部值未取得")
        P.cell(R["hum"], 2, "出貨 × 每台容量 × 每 kWh 價格 × 份額 × 爬坡 × 匯率 ÷ 十億；FY2026 以前已含在既有產品實績內，視為 0")
        P.cell(R["c_bt"], 2, "＝既有產品＋命題子列")
        P.cell(R["chk1"], 2, "FY2023–24 分部值未取得，該兩年以 0 表示無法核對")
        P.cell(R["op"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起＝電池營收 × 不含 AMPC 利益率＋AMPC＋電子材料營收 × 利益率")
        P.cell(R["gp"], 2, "FY2027 起＝營業利益＋營業費用淨額（比率 × 營收）；毛利率為推導值，不是輸入")
        P.cell(R["ampc"], 2, "FY2030–32 依法定比例縮減（75%、50%、25%），可由轉嫁比例補回；FY2026 以前全年金額未取得（只有第三季）")
        P.cell(R["nonop"], 2, "權益法損益＋利息、匯兌、資產減損等；歷史＝稅前利益 − 營業利益")
        P.cell(R["tax"], 2, "FY2027 起＝（稅前利益 − 權益法損益）× 稅率")
        P.cell(R["nci"], 2, "FY2027 起＝比率 × AMPC（美國合資廠少數股東應占）")
        P.cell(R["dwc"], 2, "歷史為現金流量表營運資金變動（正值＝增加）；FY2026 起＝比率 × 營收增量")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；股票報酬未取得，不另調")
        P.cell(R["op_tv"], 2, "只有 FY2032 用於終值：FY2033 起 AMPC 法定為 0")
        for k in ("gr", "gm", "opm", "nim", "nig", "rp", "btm"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "hum"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033，不含法定歸零的 AMPC) ×(1 − g ÷ RONIC) ÷ (WACC − g)；股權價值另加三星顯示持股、扣非控制權益"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億韓元）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（借款與公司債＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(永續成長率上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30；負值＝淨負債）＝現金 − 借款與公司債 − 租賃負債"; D["B10"] = "=cash_v-debt_v-lease_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "三星顯示持股價值（折價後，十億韓元）＝股數 × 交易價 ×(1 − 折價)"; D["B12"] = "=sdc_sh*sdc_px/1000*(1-sdc_disc)"; dn("sdc_val", "DCF!$B$12")
    D["A13"] = "三星顯示持股每股價值（折價後，韓元）"; D["B13"] = "=sdc_val/sh_v*1000"; dn("sdc_ps", "DCF!$B$13")
    for rr_ in range(3, 14): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0"
    DR = {}; rr = 15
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
                 ("NOPAT FY2033＝FY2032 終值用營業利益 ×(1 − 稅率)×(1＋g)", f"=PL!L{R['op_tv']}*(1-tax_w)*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-09-30；負值＝淨負債）", "=dcf_nc"),
                 ("＋持股：三星顯示剩餘持股（折價後）", "=sdc_val"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 類債項目：非控制權益（帳面）", "=nci_v"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}-B{t+8}"),
                 ("每股價值（評價日，韓元）", f"=MAX(0,B{t+9})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t；期間無股利）", f"=B{t+10}*(1+ke)^t_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+12}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/(PL!L{R['op_tv']}*(1-tax_w))"),
                 ("終值替代法：（FCFF(FY2032) − 法定歸零的 AMPC 稅後）×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）",
                  f"=MAX(0,(B{t}+(G{b+5}-(PL!L{R['op']}-PL!L{R['op_tv']})*(1-tax_w))*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}+B{t+7}-B{t+8})/sh_v*1000*(1+ke)^t_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 11, ps=t + 10, ev=t + 4, tvs=t + 12, alt=t + 15, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+11}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（權重見 In 頁，預設一半）＋ Comparable（（純電池同業 EV/EBITDA 中位數 × 相對倍數係數 × 情境 FY2028 不含 AMPC 的 EBITDA ＋ FY2028–32 AMPC 現值 ＋ 推到 2027 年底的淨現金 ＋ 三星顯示持股 − 非控制權益帳面）÷ 股數，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    EB = lambda s_: f"(PL!H{PR[s_]['op']}+PL!H{PR[s_]['da']})"      # FY2028：12 個月後的前瞻 12 個月（原則第 26 條）
    ROLL = lambda s_: f"(PL!F{PR[s_]['fcff']}*stub_frac+PL!G{PR[s_]['fcff']}+(nonop_q4+nonop_run)*(1-tax_w))"      # 淨現金由 2026-09-30 推到 2027 年底
    AK = lambda s_, c: f"(PL!{c}{PR[s_]['ampc']}-PL!{c}{PR[s_]['ampc_full']}*ampc_keep)"      # 依法會歸零的補貼（補回的部分視為永續，留在 EBITDA）
    APV = lambda s_, cs, y0: "(" + "+".join(f"{AK(s_, c)}/(1+wacc)^{n + 0.5}" for n, c in enumerate(cs)) + ")"
    CMP = lambda s_, m: f"=MAX(0,{m}*({EB(s_)}-{AK(s_, 'H')})+{APV(s_, 'HIJKL', 2028)}+dcf_nc+{ROLL(s_)}+sdc_val-nci_v)/sh_v*1000"
    CMPO = lambda s_, m: f"=MAX(0,{m}*{EB(s_)}+dcf_nc+{ROLL(s_)}+sdc_val-nci_v)/sh_v*1000"      # 舊口徑：補貼當永續獲利
    r_cu = vrow("Comparable（未調整）：（純電池同業 EV/EBITDA 中位數 × 情境 FY2028 不含 AMPC 的 EBITDA ＋ FY2028–32 AMPC 現值 ＋ 2027 年底淨現金 ＋ 三星顯示持股 − 非控制權益帳面）÷ 股數", [CMP(s, "ev_med") for s in SC],
                "取用年度 FY2028：目標價是 12 個月後的價格，同業倍數是前瞻一年（原則第 26 條）；淨現金加第四季與 FY2027 的自由現金流與稅後業外（利息）；EBITDA＝營業利益＋折舊攤銷 − AMPC，不含權益法損益；AMPC 依法到 FY2032 遞減完，另以 WACC 折現、不乘倍數；三星顯示持股另加")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [CMP(s, "ev_med*rel_k") for s in SC], "rel_k 基準＝1.00（不調整），與上列相同")
    r_cl = vrow("Comparable（對照：改用 LG Energy Solution 的 EV/EBITDA）", [CMP(s, "evm_lges") for s in SC], "不進加權；互為同業的上緣讀法")
    r_cc = vrow("Comparable（對照：改用寧德時代的 EV/EBITDA）", [CMP(s, "evm_catl") for s in SC], "不進加權；下緣讀法")
    r_cp = vrow("Comparable（對照：舊做法，三家中位數＝Panasonic 整家公司倍數）", [CMP(s, "MEDIAN(evm_catl,evm_pana,evm_lges)") for s in SC], "不進加權")
    r_co = vrow("Comparable（對照：舊口徑，補貼當永續獲利、億緯鋰能未扣非併表投資）", [CMPO(s, "evm_old") for s in SC], "不進加權")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ Comparable 權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    RT = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
    r_tp = one("加權目標價（韓元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權；相對倍數調整後，進加權）", f"=E{r_ca}")
    r_cmpu = one("Comparable 目標價（情境加權；未調整，同業中位數直接套用）", f"=E{r_cu}", "基準係數為 1，與上列相同")
    r_cons = one("市場共識目標價（資料商彙整賣方 32 位平均；2026-10-02 頁面，第三季財報前）", "=cons_tp", "只作對照（Interested-party）；財報後的券商目標價未找到")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", "=" + RT(f"B{r_up}"))
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（十億韓元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")     # 補充 7：跨頁範圍只在開頭寫一次工作表名
    V.cell(vr, 6, "＝PL 頁 FY2026–FY2030 五格相加")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_na = one("改用 LG Energy Solution 倍數時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*E{r_cl}", "同業倍數差距極大；本列是上緣讀法，不進加權")
    r_nau = one("改用 LG Energy Solution 倍數時的上檔空間", f"=B{r_na}/px-1")
    r_nar = one("改用 LG Energy Solution 倍數時的估值評等", "=" + RT(f"B{r_nau}"))
    r_flip = one("改用 LG Energy Solution 倍數是否翻轉評等", f'=IF(B{r_nar}=B{r_rt},"不翻轉","翻轉：由"&B{r_rt}&"變為"&B{r_nar})')
    r_ta = one("改用寧德時代倍數時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*E{r_cc}", "下緣讀法，不進加權")
    r_tau = one("改用寧德時代倍數時的上檔空間", f"=B{r_ta}/px-1")
    r_tar = one("改用寧德時代倍數時的估值評等", "=" + RT(f"B{r_tau}"))
    r_tq = one("改用三家中位數（舊做法，落在 Panasonic）時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*E{r_cp}", "不進加權")
    r_tqu = one("改用三家中位數時的上檔空間", f"=B{r_tq}/px-1")
    r_tqr = one("改用三家中位數時的估值評等", "=" + RT(f"B{r_tqu}"))
    r_to = one("改用舊口徑（補貼當永續獲利、億緯未扣投資）時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*E{r_co}", "不進加權")
    r_tou = one("改用舊口徑時的上檔空間", f"=B{r_to}/px-1")
    r_tor = one("改用舊口徑時的估值評等", "=" + RT(f"B{r_tou}"))
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    Bp = PR["B"]
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{r_tp}/PL!H{Bp['eps']}", "目標時點的前瞻一年；分母：模型情境 B FY2028 EPS（含權益法損益）")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{Bp['eps']}", "分母：模型情境 B FY2027")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{Bp['eps']}", "分母：模型情境 B FY2026（前三季實績＋第四季假設）")
    r_eb = one("情境 B FY2027 EBITDA（營業利益＋折舊攤銷；十億韓元）", f"=PL!G{Bp['op']}+PL!G{Bp['da']}", "lges 模型以本列計 Samsung SDI 的同業倍數"); dn("ebitda27_b", f"Val!$B${r_eb}")
    r_eb28 = one("情境 B FY2028 EBITDA（進 Comparable；十億韓元）", f"=PL!H{Bp['op']}+PL!H{Bp['da']}")
    r_pec = one("現價隱含企業價值（市值 − 淨現金 ＋ 非控制權益帳面 − 三星顯示持股 − FY2027–32 AMPC 現值）÷ 情境 B FY2027 不含 AMPC 的 EBITDA", f"=(px*sh_v/1000-dcf_nc+nci_v-sdc_val-{APV('B', 'GHIJKL', 2027)})/(B{r_eb}-{AK('B', 'G')})", "與進加權的同業倍數同口徑，可直接比較")
    r_pe2 = one("加權目標價隱含企業價值（扣 FY2028–32 AMPC 現值）÷ 情境 B FY2028 不含 AMPC 的 EBITDA", f"=(B{r_tp}*sh_v/1000-dcf_nc-{ROLL('B')}+nci_v-sdc_val-{APV('B', 'HIJKL', 2028)})/(B{r_eb28}-{AK('B', 'H')})", "分母同上")
    r_mul = one("進加權的 Comparable 倍數（純電池同業中位數 × 相對倍數係數）", "=ev_med*rel_k")
    r_evs = one("對照：同業 EV／營收中位數 × 情境 B FY2027 營收的隱含每股價值（韓元）", f"=MAX(0,evs_med*PL!G{Bp['rev']}+dcf_nc+sdc_val-nci_v)/sh_v*1000", "不進加權；營收倍數法（虧損或獲利剛轉正時的對照），同業倍數為歷史營收口徑")
    r_hum = one("實體 AI：人形機器人電池子列占 FY2030 合併營收（情境 B）", f"=PL!J{Bp['hum']}/PL!J{Bp['rev']}")
    r_humop = one("實體 AI：子列占 FY2030 營業利益（情境 B；以電池不含 AMPC 利益率計，作為占估值比重的代理）", f"=PL!J{Bp['hum']}*bm_long_B/PL!J{Bp['op']}")
    r_bts = one("電池占 FY2026 合併營收（情境 B）", f"=PL!F{Bp['c_bt']}/PL!F{Bp['rev']}", "電動車、儲能、小型電池合計；各用途金額未揭露")
    r_ems = one("電子材料占 FY2026 合併營收（情境 B）", f"=PL!F{Bp['c_em']}/PL!F{Bp['rev']}")
    r_amp = one("AMPC 占 FY2027 營業利益（情境 B）", f"=PL!G{Bp['ampc']}/PL!G{Bp['op']}", "美國補貼；FY2033 起法定為 0")
    r_sdc = one("三星顯示持股每股價值占加權目標價", f"=sdc_ps/B{r_tp}")
    r_ban = one("橫幅：評等邊界與倍數說明", f'="折現現金流單獨為 "&TEXT(B{r_dcft},"#,##0")&" 韓元；企業價值倍數法為 "&TEXT(B{r_cmpt},"#,##0")&" 韓元。評等由同業選擇決定：改用 LG 新能源的倍數為 "&TEXT(B{r_na},"#,##0")&" 韓元（"&B{r_nar}&"）；改用寧德時代為 "&TEXT(B{r_ta},"#,##0")&" 韓元（"&B{r_tar}&"）。距評等邊界 "&TEXT(B{r_dist},"0.0")&" 個百分點。"')
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_hum, r_humop, r_bts, r_ems, r_amp, r_sdc, r_nau, r_tau, r_tqu, r_tou): V[f"B{rr_}"].number_format = "0.0%"
    V[f"B{r_hum}"].number_format = "0.00%"; V[f"B{r_humop}"].number_format = "0.00%"
    for rr_ in (r_dcf, r_cu, r_ca, r_cl, r_cc, r_cp, r_co, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_cons, r_px, r_na, r_ta, r_tq, r_to, r_evs, r_eb, r_eb28): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, cl=r_cl, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pec=r_pec, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk, hum=r_hum, humop=r_humop,
              bts=r_bts, ems=r_ems, amp=r_amp, sdc=r_sdc, evs=r_evs, eb=r_eb, na=r_na, nau=r_nau, nar=r_nar, flip=r_flip, mul=r_mul, ban=r_ban, cc=r_cc, cp=r_cp, ta=r_ta, tau=r_tau, tar=r_tar, tq=r_tq, tqu=r_tqu, tqr=r_tqr, eb28=r_eb28, co=r_co, to=r_to, tou=r_tou, tor=r_tor)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與賣方預估、資料商共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或賣方", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 資料商共識（2026-09-15，財報前）", f"=PL!F{B_['rev']}", "=cons_rev26", "第三季營收 4.69 兆高於當時共識 4.04 兆，模型高於財報前共識屬合理"),
          ("FY2027 營收 vs 資料商共識（財報前）", f"=PL!G{B_['rev']}", "=cons_rev27", "共識為財報前；Interested-party"),
          ("FY2027 EPS（模型 B，韓元）vs 資料商共識（調整後；財報前、持股 15.22% 時）", f"=PL!G{B_['eps']}", "=cons_eps27", "口徑不同（共識為調整後、三星顯示持股尚未出售），只看方向"),
          ("FY2027 AMPC vs 未來資產證券 2025-10 估計（ESS 相關）", f"=PL!G{B_['ampc']}", "=cs_ampc27", "賣方估計較舊（Interested-party）；模型較保守"),
          ("2026 年第四季營業利益（模型 B）vs 第三季實績", "=q4op_B", 407.8, "財報後券商第四季預估未找到；以第三季實績對照"),
          ("FY2026 前三季營業利益：分部相加 vs 合併", "=act_9m_btop+act_9m_emop", "=act_9m_opi", "分部對帳（應相等）"),
          ("加權目標價 vs 資料商賣方平均目標價（韓元）", "=tp", "=cons_tp", "賣方平均為 2026-10-02 頁面（財報前，當時股價 517,000）；只作對照")]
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
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：成長、利益率與 AMPC 的情境專屬鍵只列情境 B 的低／高（＝情境 C／A 值）；情境 A／C 以「只看情境」案例呈現。同業 EV/EBITDA 的低／高＝寧德時代／LG Energy Solution（互為同業），基準為三家純電池公司中位數。「WACC 改為 9%」案以 wacc_adj 把 WACC 設為 9%（兩家電池模型統一列出）。無區間的鍵不列案例。")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    f0 = lambda x: f"{x:,.0f}"
    rec = [(f"全球人形出貨 {y}（低／基準／高）", "4", f"{f0(SHIP[y]['C'])}／{f0(SHIP[y]['B'])}／{f0(SHIP[y]['A'])}", "台", "全球、含小型機；A＝高、C＝低", f"{L4} 下游取數!C{SHIP[y]['r']}:E{SHIP[y]['r']}（SHIP_{y}）", "Derived",
            f"In ship_fy{str(y)[2:]}_C／_B／_A → PL 命題子列", "一致（照取）") for y in range(2026, 2033)]
    rec += [("每台人形電池容量（低／基準／高）", "4", f"{QK[1]}／{QK[2]}／{QK[3]}", "kWh/台", "全尺寸", f"{L4} 下游取數!C{QK[0]}:E{QK[0]}（Q_BATTERY_KWH）", "Derived（線 4）", "In hum_kwh", "一致（照取）"),
            ("人形電池包每 kWh 價格（低／基準／高）", "4", f"{PK[1]}／{PK[2]}／{PK[3]}", "美元/kWh", "全尺寸", f"{L4} 下游取數!C{PK[0]}:E{PK[0]}（P_BATTERY_KWH）", "Derived（線 4）", "In hum_usd", "一致（照取）"),
            ("出貨口徑 × 容量口徑", "4", "全球出貨（含小型機）× 全尺寸容量", "—", "線 4 沒有「全球平均每台電池容量」", L4 + " 下游取數（無此列）", "Assumed", "PL 命題子列", "自設：線 4 的容量為全尺寸口徑、出貨含小型機，兩者相乘偏高估（上限口徑）；子列規模極小，不另折減"),
            ("電池包占人形 BOM", "4", "約 0.5%（299 美元 ÷ 60,798 美元）", "%", "全尺寸，2026", L4 + " 計算!B34、B37", "Derived", "不進公式（對照）", "一致；另 physical_ai/map/data/segments.csv 的 BAT 列寫 3–7%，兩者口徑不一致，本模型採線 4"),
            ("共用零組件不重複合計", "6", "不含電池", "—", "線 6 說明頁第 3 點：合計不含運算、電池、結構件", L6 + " 說明!A14", "—", "無（線 6 沒有電池市場列）", "一致（線 6 未建電池，故讀線 4）"),
            ("Samsung SDI 人形電池份額", "4／6", "未取得", "%", "線模型份額頁未列電池", L6 + " 份額頁", "—", "shr_*（Assumed 2–20%）", "一致（線模型亦未取得）"),
            ("電動車、Robotaxi 電池需求", "1／3", "未取用", "—", "智慧車線與 Robotaxi 線沒有電池容量或電池市場的下游取數", "physical_ai/lines/smart_car、robotaxi（下游取數）", "—", "電池既有營收以公司分部實績與成長區間建模", "自設：公司未揭露電動車電池營收，線模型也沒有對應變數")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(rec) + 1
    RE.cell(i, 1, "實體 AI 分部比重（多角化公司；第四批補充第 5 點）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "數值", "說明"]); i += 1
    for lab, f, note in (("人形機器人電池子列占 FY2030 合併營收（情境 B）", f"=Val!B{r_hum}", "模型輸出，非獨立證據；公司未揭露人形相關營收"),
                         ("子列占 FY2030 營業利益（情境 B；占估值比重的代理）", f"=Val!B{r_humop}", "本模型不做分部加總估值；以營業利益占比代理占估值比重"),
                         ("電池占 FY2026 合併營收（情境 B）", f"=Val!B{r_bts}", "電動車、儲能、小型電池合計；評等主要由本分部決定"),
                         ("電子材料占 FY2026 合併營收（情境 B）", f"=Val!B{r_ems}", "半導體與顯示材料；非實體 AI"),
                         ("AMPC 占 FY2027 營業利益（情境 B）", f"=Val!B{r_amp}", "美國補貼，與儲能產量連動；非實體 AI"),
                         ("三星顯示持股每股價值占加權目標價", f"=Val!B{r_sdc}", "非營業資產；非實體 AI")):
        RE.cell(i, 1, lab); RE.cell(i, 2, f).number_format = "0.00%"; RE.cell(i, 3, note); i += 1
    RE.cell(i, 1, "結論：實體 AI（人形機器人電池）占合併營收與估值都遠低於 1%；電動車電池屬智慧車的上游但金額未揭露。評等主要由電池分部（儲能與電動車）的利益率、美國 AMPC 的金額與存續，以及同業企業價值倍數取法決定，不由實體 AI 決定。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("美國 AMPC（先進製造生產稅額抵減）提前取消、限縮或無法轉嫁", "是（AMPC 金額情境、法定縮減時程、轉嫁比例）", "法定 FY2030 起逐年縮減、FY2033 歸零；政策提前變動未建模", "美國稅法修訂、公司每季揭露的 AMPC 金額"),
             ("儲能訂單集中在美國（AI 資料中心與電網），需求或關稅政策急變", "部分（尾端事件案例：電池既有營收一次性減兩成）", "客戶集中度未揭露", "美國 ESS 新接單（GWh）、SPE 與 Synergy Cells 稼動"),
             ("電動車電池：美國需求偏弱、既有專案減少、客戶補償金為一次性", "部分（電池利益率情境）", "電動車與儲能各自的營收與利益沒有揭露", "各季電池營業利益率、歐洲客戶出貨"),
             ("一次性客戶補償（賣方估 3,000–4,000 億韓元）若已含在第三季營業利益，第四季與 FY2027 的基期偏高", "部分（第四季營業利益區間）", "認列期間未載明", "2026 年第四季業績"),
             ("三星顯示持股的價值與變現（關係人買回價、未上市）", "是（折價區間）", "帳面價值未揭露；權益法損益波動大（第三季為損失）", "三星顯示獲利、是否再出售"),
             ("非控制權益（美國合資廠）對獲利與估值的分配", "部分（比率與帳面區間）", "各合資廠損益未揭露；第三季底帳面未取得", "事業報告書非控制權益附註"),
             ("資本支出與自由現金流：建廠期自由現金流長期為負（FY2023–25 合計約 −10.6 兆韓元）", "是（資本支出比率情境、收支關卡）", "公司未給全年資本支出金額", "各季資本支出、借款餘額"),
             ("實體 AI（人形機器人電池、全固態電池）營收規模與時點", "是（命題子列，份額區間）", "公司未揭露金額；結論不靠它", "人形客戶量產公告、全固態電池 2027 下半年量產進度"),
             ("最大股東為三星電子（約兩成）、集團內交易", "否", "無法量化", "關係人交易附註"),
             ("資產負債表為 2026-09-30 速報（部分科目空白；總權益季減約 1.9 兆韓元的原因未查明）", "否", "可能來自匯率換算與買回合資廠股權；未回原文核對", "第三季報告書")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAB, SAC, SAF, SAS, PR25, PR24, PQ1L, PQ1, PQ2, NQ3, HQ3, BW3, DS3, QT1, QT2, QT3, SDC, SDJ, MIR, SHN, BGL, PLG, PCA, PPA, YCL, KTB,
                            L4 + "（下游取數、計算頁）", L6 + "（說明頁：合計不含電池）", "physical_ai/map/profiles/006400.md（公司檔案；背景）"], 1):
        SO.cell(i, 1, s_)
    SO.cell(i + 1, 1, MSC); SO.cell(i + 2, 1, MSP); SO.cell(i + 6, 1, EVE); SO.cell(i + 7, 1, EV3); SO.cell(i + 8, 1, CT3); SO.cell(i + 9, 1, SW3); SO.cell(i + 4, 1, JUP); SO.cell(i + 5, 1, ZD3); SO.cell(i + 3, 1, "physical_ai/lges/（LG Energy Solution 個股模型；同業倍數只讀其 In 頁與情境 B FY2027 EBITDA）")

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"Samsung SDI 三星 SDI（006400.KS）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026 年 12 月 24 日（財報為 2026 年第三季業績，10 月 29 日公告；資產負債表 9 月 30 日速報）；成品日 2026 年 12 月 25 日；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Samsung SDI 的股價由電池分部能否靠美國儲能（AI 資料中心與電網）與 AMPC 補貼把獲利拉回並守住決定；AMPC 在 FY2030 起法定縮減、FY2033 歸零，補貼退場後的利益率是終值的關鍵。人形機器人電池（線 4）與全固態電池目前規模極小，是選擇權而非承重項"
    RD["A4"] = (f'="在電池不含 AMPC 營業利益率 FY2027 "&TEXT(bm_near_B,"0.0%")&"（FY2029 起 "&TEXT(bm_long_B,"0.0%")&"）、FY2027 AMPC "&TEXT(ampc_fy27_B,"#,##0")&" 十億韓元、FY2027 電池營收年增 "&TEXT(gnx_bt_B,"+0%;-0%")&"、Comparable 倍數 "&TEXT(Val!B{r_mul},"0.0")&" 倍（三家純電池公司 EV/EBITDA 中位數 × FY2028 不含 AMPC 的 EBITDA；AMPC 另外折現；另加三星顯示持股每股 "&TEXT(sdc_ps,"#,##0")&" 韓元）的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。改用 LG Energy Solution 的 EV/EBITDA（"&TEXT(evm_lges,"0.0")&" 倍）時加權目標價 "&TEXT(Val!B{r_na},"#,##0")&" 韓元（"&TEXT(Val!B{r_nau},"+0.0%;-0.0%")&"，"&Val!B{r_nar}&"）："&Val!B{r_flip}&"；改用寧德時代（"&TEXT(evm_catl,"0.0")&" 倍）時 "&TEXT(Val!B{r_ta},"#,##0")&" 韓元（"&TEXT(Val!B{r_tau},"+0.0%;-0.0%")&"，"&Val!B{r_tar}&"）"'
    RD["A6"] = "失效條件（可觀察）：電池營業利益率（不含 AMPC）連續兩季高於 9% 或轉為虧損；單季 AMPC 高於 3,000 億韓元或低於 1,000 億韓元；美國 AMPC 的法定時程被修改；同業 EV/EBITDA 的分布明顯收斂或移動"
    RD["A7"] = "範圍：只讀線 4（人形出貨、每台電池容量、每 kWh 價格）；線 6（共用零組件）不計電池，故無市場列可讀；不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。實體 AI 相關營收占比極低（多角化公司），照建整家模型。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="命題回覆：問：儲能與 AMPC 帶動的獲利回升能否支持現價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"#,##0")&" 韓元、EBITDA "&TEXT(Val!B{r_eb},"#,##0")&" 十億韓元；扣除三星顯示持股後，現價隱含企業價值（扣 AMPC 現值）為 FY2027 不含 AMPC 的 EBITDA 的 "&TEXT(Val!B{r_pec},"0.0")&" 倍，介於寧德時代的 "&TEXT(evm_catl,"0.0")&" 倍與 LG Energy Solution 的 "&TEXT(evm_lges,"0.0")&" 倍之間（三家純電池公司中位數 "&TEXT(ev_med,"0.0")&" 倍）；加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元，"&Val!B{r_rt}&"。問：實體 AI 有多重要？答：情境 B FY2030 人形機器人電池子列只占合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="實體 AI 比重（多角化公司）：人形機器人電池子列占 FY2030 合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"、占營業利益 "&TEXT(Val!B{r_humop},"0.00%")&"（占估值比重的代理）。評等主要由電池分部（占 FY2026 營收 "&TEXT(Val!B{r_bts},"0%")&"；電動車、儲能、小型電池）決定，其中 AMPC 占 FY2027 營業利益 "&TEXT(Val!B{r_amp},"0%")&"；三星顯示持股占加權目標價 "&TEXT(Val!B{r_sdc},"0%")&"。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_samsung_sdi")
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
                subprocess.run(["pkill", "-f", "lo_samsung_sdi"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]


def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value, evm=V[f"B{VR['mul']}"].value, tq=V[f"B{VR['tq']}"].value, to=V[f"B{VR['to']}"].value, wacc=wb["DCF"]["B7"].value)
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
    d = tempfile.mkdtemp(prefix="sdi_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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


BETA_B = statistics.median([0.67 * 1.75 + 0.33, 0.67 * statistics.median([0.98, 0.47, 0.87]) + 0.33])
EV_MED = statistics.median([EVM_CATL, (89.4 + 18.59 + 0.237 - 11.477) / 14.926, EVM_LGES])
EQ_RUN = statistics.mean([1039.697, 1017.238, 801.186, 838.221]) * 10.22 / 15.22
FXB = {"beta": BETA_B, "ev_med": EV_MED, "eq_run": EQ_RUN}
FXLO = {"beta": BETA_B - 0.3}      # ev_med 低／高用 In 頁公式（=evm_catl／=evm_lges），隨最新收盤變動
FXHI = {"beta": BETA_B + 0.3}
SEGW = {"bt": "電池", "em": "電子材料"}
CASES = ([(f"{fam}_{k}_B", f"{SEGW[k]}營收年增 {yl}（B）") for fam, yl in (("gq4", "2026 年第四季"), ("gnx", "FY2027"), ("glt", "FY2028–32")) for k, _ in SEGS] +
         [("q4op_B", "2026 年第四季營業利益（B）"), ("tail_ev", "尾端事件：美國儲能需求或政策急變（電池既有營收）"),
          ("hum_kwh", "每台人形電池容量（線 4）"), ("hum_usd", "人形電池包每 kWh 價格（線 4）"),
          ("shr_B", "人形機器人電池份額（B）"), ("ramp_fy27", "子列爬坡 FY2027"), ("fx_usd", "韓元兌美元（子列換算）"),
          ("bm_near_B", "電池營業利益率（不含 AMPC）FY2027（B）"), ("bm_long_B", "電池營業利益率（不含 AMPC）FY2029 起（B）"),
          ("ampc_fy27_B", "AMPC FY2027（B）"), ("ampc_g_B", "AMPC 年增 FY2028–29（B）"), ("ampc_keep", "AMPC 縮減後補回比例"), ("emm_B", "電子材料營業利益率（B）"),
          ("eq_q4", "2026 年第四季權益法損益"), ("eq_run", "權益法損益 FY2027 起"), ("nonop_q4", "2026 年第四季業外收支"), ("nonop_run", "業外收支淨額 FY2027 起"), ("tax_w", "有效稅率"),
          ("nci_q4", "2026 年第四季非控制權益損益"), ("nci_k", "非控制權益損益 ÷ AMPC"),
          ("da_fy26", "折舊攤銷 FY2026"), ("capex_fy26", "資本支出 FY2026"), ("fc_da", "折舊 ÷ 營收"), ("cx_near", "資本支出 ÷ 營收 FY2027–28"), ("cx_long", "資本支出 ÷ 營收 FY2029 起"),
          ("fc_wc", "營運資金 ÷ 營收增量"), ("payout", "股利支付率（FY2028 起）"), ("nci_v", "非控制權益帳面（類債）"), ("sdc_disc", "三星顯示持股折價"),
          ("crp", "國家風險溢酬"), ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"),
          ("ev_med", "同業 EV/EBITDA 中位數"), ("evm_eve", "億緯鋰能 EV/EBITDA"), ("rel_k", "相對倍數係數")])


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
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = [a + (b_ - a) * i / 6 for i in range(7)]; r2 = run_cases([(f"f{i}", {key: x}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(7)]
        j = next(i for i in range(6) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def main():
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = num(k, side)
            if v is None: continue
            b_ = num(k, "base")
            if isinstance(b_, (int, float)) and isinstance(v, (int, float)) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), (f"{k}＝{v:.4g}" if not isinstance(v, str) else {"=evm_catl": "寧德時代的倍數", "=evm_lges": "LG Energy Solution 的倍數"}[v]), k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base); px0 = base["tp"] / (1 + base["up"])      # 現價＝換價後的最新收盤
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝調整後 FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    w9 = run_cases([("wacc9", {"wacc_adj": 0.09 - base["wacc"]})])["wacc9"]
    assert abs(w9["wacc"] - 0.09) < 1e-9, w9
    cases.append(dict(drv="WACC 改為 9%", set=f"wacc_adj＝{0.09 - base['wacc']:+.4f}（WACC {base['wacc']*100:.2f}% → 9.00%）", key="wacc_adj", **{k: w9[k] for k in ("tp", "dcf", "cmp", "up", "rt")}))
    w2 = run_cases([("wacc2", {"wacc_adj": 0.02})])["wacc2"]
    cases.append(dict(drv="WACC 加 2 個百分點", set=f"wacc_adj＝+0.02（WACC {w2['wacc']*100:.2f}%）", key="wacc_adj", **{k: w2[k] for k in ("tp", "dcf", "cmp", "up", "rt")}))
    uq = base["tq"] / px0 - 1
    cases.append(dict(drv="同業改用三家中位數（舊做法，落在 Panasonic）", set="Val 頁對照列", key="ev_med", tp=base["tq"], dcf=base["dcf"], cmp=2 * base["tq"] - base["dcf"], up=uq, rt=rating(uq)))
    uo = base["to"] / px0 - 1
    cases.append(dict(drv="同業倍數改用舊口徑（補貼當永續獲利、億緯未扣投資）", set="Val 頁對照列", key="ev_med", tp=base["to"], dcf=base["dcf"], cmp=2 * base["to"] - base["dcf"], up=uo, rt=rating(uo)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("bm_long_B", in_val("bm_long_B", "base"), -0.05, 0.43, "情境 B 電池營業利益率（不含 AMPC）FY2029 起（其他不變，整本重算；情境 A／C 不動；只動 DCF）"),
                                    ("ampc_fy27_B", in_val("ampc_fy27_B", "base"), 0.0, 9600.0, "情境 B FY2027 AMPC（十億韓元；其他不變；情境 A／C 不動）"),
                                    ("ev_med", base["evm"], 0.0, 40.0, "同業 EV/EBITDA（Comparable；DCF 不受影響；不含 AMPC 口徑；寧德時代約 4.6 倍、LG Energy Solution 約 16.7 倍）")):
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
    tmp = tempfile.mkdtemp(prefix="sdif_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"samsung_sdi-{VER}-{fingerprint()}"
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
    # 收支關卡公式檢查（第四批補充 7）：公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加
    gate = []
    for j, s in enumerate(SC):
        f = wbf["Val"].cell(VR["gate"], 2 + j).value
        v = wbv["Val"].cell(VR["gate"], 2 + j).value
        ssum = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)$|:PL\d+\)$", f)) and abs(v - ssum) < 1e-6
        gate.append(f"{s} {f} ＝ {v:,.1f}（PL 五格相加 {ssum:,.1f}）{'相符' if ok else '不符'}")
        assert ok, (f, v, ssum)
    gate_txt = "；".join(gate); print("收支關卡公式", gate_txt)
    segs = [("Battery", "電池營收", 11283.3), ("Electronic Materials", "電子材料營收", 747.5)]
    json.dump(dict(company="samsung_sdi", ticker="006400.KS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年前三季", value=v, unit="十億韓元", source="公司各季業績公告：" + PQ1 + "；" + PQ2 + "；" + NQ3) for n, l, v in segs],
                   sublines=[dict(parent="Battery", labels=["電池：既有產品（電動車、儲能、小型電池）", "電池：人形機器人電池（命題子列；線 4 出貨 × 每台容量 × 每 kWh 價格 × 份額）"])],
                   check_labels=["檢查：電池兩子列合計 − 電池營收（應為 0）", "檢查：分部合計 − 合併營收，四捨五入到十億韓元（應為 0）"],
                   note="官方報告分部為電池（Energy Solution）與電子材料兩類。PL 營收列直接用兩分部；電池之下分「既有產品」與「人形機器人電池」命題子列（線 4 出貨 × 每台容量 × 每 kWh 價格 × 份額，FY2026 以前為 0），子列合計等於電池營收。電動車、儲能、小型電池各自的營收公司未揭露。FY2023、FY2024 全年分部值本輪未取得（該兩年核對列以 0 表示無法核對）；分部值以億韓元揭露，分部合計與合併營收的差在四捨五入範圍內（Q 頁列出未四捨五入差額）。"),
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
    for cmd in (["physical_ai/samsung_sdi/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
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
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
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
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['ca'])))} | {f0(g(chr(66+i)+str(VR['cl'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    case = lambda key, suf: next(c for c in sens['cases'] if c['key'] == key and (suf is None or c['drv'].endswith(suf)))
    cC = case("w_C", None); cA = case("w_A", None); cPh = case("ev_med", "（高）"); cPl = case("ev_med", "（低）"); cW9 = next(c for c in sens['cases'] if c['drv'] == 'WACC 改為 9%'); cN = case("bm_long_B", "（低）"); cNh = case("bm_long_B", "（高）")
    cAl = case("ampc_fy27_B", "（低）"); cAh = case("ampc_fy27_B", "（高）"); cK = case("ampc_keep", "（高）"); cS0 = case("sdc_disc", "（低）"); cS1 = case("sdc_disc", "（高）")
    tvs = D[f"B{DR['B']['tvs']}"].value; inv_dcf_wacc = D["B7"].value
    YS = range(2023, 2033)
    chk = "\n".join(f"- `{n}`：{m}" for n, m in results)
    B = PR["B"]; pv = lambda c, k: P[f"{c}{B[k]}"].value
    txt = f"""# physical_ai/samsung_sdi — Samsung SDI 三星 SDI（006400.KS）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

韓國交易所上市；報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。本 README 的數字由 `build_samsung_sdi.py` 從重算後的成品讀出產生，不手寫。本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`）。

**多角化公司：** {RD['A9'].value.replace('實體 AI 比重（多角化公司）：', '')}電子材料占 FY2026 營收 {g(f"B{VR['ems']}")*100:.1f}%。

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** 歷史財務來自資料商轉載的法定財報與公司新聞稿，DART 事業報告書原文未逐項核對；電池之下的電動車、儲能（ESS）、小型電池營收與利益公司未揭露，故電池只做一個分部（成長率與利益率用區間），沒有出貨量（GWh）× 單價的拆分；FY2023、FY2024 全年分部值本輪未取得，FY2025 分部值為回推（Derived）；AMPC 只取得 2026 年第三季單季金額（1,225 億韓元），其餘各季與全年未找到；各合資廠損益與非控制權益第三季底帳面未取得（用第二季帳面與區間）；三星顯示剩餘持股以 2026-08 關係人買回價計並給折價區間（帳面價值未揭露）；資產負債表為 2026-09-30 速報（部分科目空白）；同業 EV/EBITDA 樣本 3 家、其中 1 家互為同業（LG Energy Solution），寧德時代的 FY2027 EBITDA 為資料商彙整預估（10 月頁面，未隨其後股價變動更新）；億緯鋰能的市值自 12 月 26 日起隨每週收盤更新，分母為 10 月資料商預估；財報後的券商目標價與第四季預估未找到；潛在稀釋證券未找到。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**讀法：** 現價 {f0(px)} 韓元為模型情境 B FY2026 EPS 的 {g(f"B{VR['pe0']}"):.1f} 倍、FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍；扣除三星顯示持股（每股 {f0(D['B13'].value)} 韓元）後，現價隱含企業價值（扣 AMPC 現值）為情境 B FY2027 不含 AMPC 的 EBITDA（{g(f"B{VR['eb']}")-pv("G","ampc"):,.0f} 十億韓元）的 {g(f"B{VR['pec']}"):.1f} 倍。同業 EV/EBITDA（企業價值扣非併表投資與 AMPC 現值，÷ FY2027 不含 AMPC 的前瞻 EBITDA；Panasonic 未調整）：LG Energy Solution {inv('evm_lges'):.1f} 倍、Panasonic {inv('evm_pana'):.1f} 倍、寧德時代 {inv('evm_catl'):.1f} 倍、億緯鋰能 {inv('evm_eve'):.1f} 倍；進加權的是三家純電池公司中位數 {inv('ev_med'):.1f} 倍（Panasonic 只作對照）。**三星 SDI 與 LG Energy Solution 互為同業、共用同一組倍數證據，兩家評等不算兩條獨立證據。**DCF（WACC／ke／g／RONIC＝{g(f"B{VR['wk']}")}）單獨為 {f0(dcf)} 韓元（{pc(dcf/px-1)}）。結論主要建立在 Assumed 的電池利益率、AMPC 金額與成長，以及同業倍數（最高是最低的三倍以上）上；人形機器人電池子列（情境 B FY2030 占營收 {g(f"B{VR['hum']}")*100:.2f}%）不是承重項。

**證據邊界：** (1) 同業倍數：改用寧德時代（{inv('evm_catl'):.1f} 倍）／LG Energy Solution（{inv('evm_lges'):.1f} 倍）時加權目標價 {f0(cPl['tp'])}（{cPl['rt']}）／{f0(cPh['tp'])}（{cPh['rt']}）；改用舊做法三家中位數（落在 Panasonic）時 {f0(g(f"B{VR['tq']}"))}（{pc(g(f"B{VR['tqu']}"))}，{g(f"B{VR['tqr']}")}）；改用舊口徑（補貼當永續獲利、億緯鋰能未扣投資，{inv('evm_old'):.1f} 倍）時 {f0(g(f"B{VR['to']}"))}（{pc(g(f"B{VR['tou']}"))}，{g(f"B{VR['tor']}")}）。哪一家最能代表 Samsung SDI，現有證據分不出來（不是沒找到，是資料的性質）；資料商賣方平均目標價 {f0(inv('cons_tp'))} 韓元（財報前）遠高於本模型，差異主要在倍數與 FY2027 之後的獲利。(2) 電池不含 AMPC 營業利益率（FY2029 起）：{inv('bm_long_B')*100:.1f}% 取 {inv('bm_long_C')*100:.1f}%／{inv('bm_long_A')*100:.1f}% 時加權目標價 {f0(cN['tp'])}（{cN['rt']}）／{f0(cNh['tp'])}（{cNh['rt']}）。(3) FY2027 AMPC：{f0(inv('ampc_fy27_B'))} 取 {f0(inv('ampc_fy27_C'))}／{f0(inv('ampc_fy27_A'))} 時 {f0(cAl['tp'])}（{cAl['rt']}）／{f0(cAh['tp'])}（{cAh['rt']}）；AMPC 縮減後補回五成時 {f0(cK['tp'])}（{cK['rt']}）。(4) 三星顯示持股折價 0%／40%：{f0(cS0['tp'])}／{f0(cS1['tp'])}。(5) 只看情境 C：{f0(cC['tp'])} 韓元（{pc(cC['tp']/px-1)}，{cC['rt']}）；只看情境 A：{f0(cA['tp'])} 韓元（{pc(cA['tp']/px-1)}，{cA['rt']}）。(6) 情境 B 終值占 EV {tvs*100:.0f}%。(7) WACC 改為 9% 時（敏感度案例，整本重算）：加權目標價 {f0(cW9['tp'])} 韓元（{pc(cW9['tp']/px-1)}），評等 {cW9['rt']}。評等由同業選擇決定，屬「不穩健」。

## 估值（評價日 2026-12-31；目標時點約 12 個月；韓元）
| 情境 | DCF（推到 12 個月後） | Comparable（進加權；純電池同業 EV/EBITDA 中位數 × FY2028 不含 AMPC 的 EBITDA＋AMPC 現值＋持股） | Comparable（對照：LG Energy Solution 倍數） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，十億韓元） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 韓元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(px)}（{I["E"+str([r for r in range(1,I.max_row+1) if I["A"+str(r)].value=="px_date"][0])].value:%Y-%m-%d} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- WACC 改為 9% 時的目標價與評等（Sens 頁敏感度案例「WACC 改為 9%」，整本重算）：加權目標價 **{f0(cW9['tp'])} 韓元**（DCF {f0(cW9['dcf'])}），上檔 {pc(cW9['tp']/px-1)}，估值評等 **{cW9['rt']}**（基準 WACC {inv_dcf_wacc*100:.2f}%）。
- 方法：DCF 標準版 FCFF 50%＋Comparable 50%。Comparable＝（三家純電池公司 EV/EBITDA 中位數 {inv('ev_med'):.2f} 倍 × 相對倍數係數 {inv('rel_k'):.2f}（兩家電池模型統一不調整）× 各情境 FY2028 不含 AMPC 的 EBITDA（營業利益＋折舊攤銷 − AMPC）＋ FY2028–32 AMPC 以 WACC 折現的現值 ＋ 推到 2027 年底的淨現金 ＋ 三星顯示持股（{D['B12'].value:,.0f}；26.77 百萬股 × 340,000 韓元 × (1 − 折價 {inv('sdc_disc')*100:.0f}%)）− 非控制權益帳面（{inv('nci_v'):,.0f}））÷ 股數。**Comparable 取用年度：FY2028**（目標價是 12 個月後的價格，同業倍數是前瞻一年；原則第 26 條）。
- 同業倍數口徑：分子為最新收盤的企業價值，分母為 FY2027 前瞻 EBITDA。三家口徑一致：企業價值扣除非併表的長期股權投資帳面、加少數股東權益（寧德時代 72.8、億緯鋰能 11.5 十億人民幣；LG Energy Solution 的長期投資未取得、未扣），有 AMPC 的 LG Energy Solution 兩邊都剔除補貼。寧德時代以資料商頁面按收盤調整市值、EBITDA 取 MarketScreener 10 月彙整預估；LG Energy Solution 用 lges 模型 In 頁的同一組數字 ÷ 其情境 B FY2027 EBITDA。**與 lges 模型不同之處（v0.2）：本模型把 Panasonic 移出（電池只占其營收約 18%），換成億緯鋰能，並把補貼與非併表投資剔除；lges 模型仍是舊口徑。** **三星 SDI 與 LG Energy Solution 互為同業、共用同一組倍數證據，兩家評等不算兩條獨立證據。**
- DCF 的股權價值＝EV＋淨現金（−{-D['B10'].value:,.0f}）＋三星顯示持股（{D['B12'].value:,.0f}）＋ Stub − 非控制權益帳面（{inv('nci_v'):,.0f}）；終值年不含法定歸零的 AMPC。DCF 與 Comparable 都以帳面值扣除非控制權益。隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2028 EPS）{g(f"B{VR['pe']}"):.1f} 倍；加權目標價隱含 EV/EBITDA {g(f"B{VR['pe2']}"):.1f} 倍。對照：同業 EV／營收中位數 {inv('evs_med'):.2f} 倍 × FY2027 營收的隱含每股價值 {f0(g(f"B{VR['evs']}"))} 韓元（不進加權）。

## 營收與標準損益（情境 B，十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 電池 | {yr('B','c_bt')} |
| 　其中人形機器人電池（命題子列） | {yr('B','hum')} |
| 電子材料 | {yr('B','c_em')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 　其中 AMPC | {yr('B','ampc')} |
| 　其中電子材料 | {yr('B','op_em')} |
| 業外（含權益法） | {yr('B','nonop')} |
| 非控制權益損益 | {yr('B','nci')} |
| 稅後淨利（歸屬母公司） | {yr('B','ni')} |
| EPS（韓元） | {yr('B','eps','{:,.0f}')} |
| 核心 EPS（不含權益法，韓元） | {yr('B','eps_core','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |

- FY2027 起營業利益＝電池營收 × 不含 AMPC 利益率＋AMPC＋電子材料營收 × 利益率；毛利＝營業利益＋營業費用淨額（比率 × 營收），毛利率是推導值。
- 營業利益為公司口徑（含 AMPC 與其他營業損益）；資料商口徑不同（FY2025 −1,997.5、2026 年第二季 96.1），不採用。FY2023–24 分部值未取得；FY2023–25 的 FCFF 列為空（歷史現金流見 Hist 頁）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 分部營收年增（情境 A／B／C；韓元口徑）：2026 年第四季 電池 +40%／+30%／+20%、電子材料 +18%／+12%／+5%；FY2027 電池 +38%／+25%／+12%、電子材料 +12%／+8%／+3%；FY2028–32 每年 電池 +16%／+10%／+4%、電子材料 +8%／+5%／+2%。全部 Assumed。
- 利益率（A／B／C）：電池不含 AMPC FY2027 7.5%／5%／2%（2026 年第三季 5.4%）、FY2029 起 9%／6.5%／3%；電子材料 17%／15%／12%（2026 前三季 14.9%）。2026 年第四季營業利益 550／400／250（第三季 407.8）。
- AMPC：FY2027 1,100／800／500（十億韓元；2026 年第三季 122.5，年化 490）；FY2028–29 年增 25%／15%／0%；FY2030–32 法定適用 75%／50%／25%，FY2033 起 0；補回比例基準 0（高案 50%）。
- 子列：線 4 全球人形出貨（C／B／A＝低／基準／高）× 每台 {inv('hum_kwh')} kWh × {inv('hum_usd'):.0f} 美元／kWh × 份額 2%／8%／20% × 爬坡 × {inv('fx_usd'):,.2f} 韓元／美元。
- 業外：權益法損益每年 {inv('eq_run'):,.0f}（FY2022–25 平均 × 10.22 ÷ 15.22；不進目標價）、其他業外 −350；稅率 22%（權益法不課）；非控制權益損益＝0.40 × AMPC。
- 現金流：折舊 ÷ 營收 12.5%、資本支出 ÷ 營收 FY2027–28 15%、FY2029 起 11%、營運資金 ÷ 營收增量 25%；FY2026–27 不配息（公司政策），FY2028 起配息率 10%。
- 折現：rf {inv('rf')*100:.2f}%、β {inv('beta'):.3f}、ERP 5%、CRP 0.6%、g＝MIN(3%, rf)、RONIC＝WACC。股數 {inv('sh_v'):,.2f} 百萬股（含特別股）；淨負債 {-D['B10'].value:,.0f} 十億韓元（2026-09-30）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 電池營業利益率（不含 AMPC；bm_near、bm_long） | 每季電池營業利益 − AMPC（公司新聞稿與法說）；2026 年第四季業績（約 2027-01 下旬） |
| AMPC 金額、成長與存續（ampc_fy27、ampc_g、ampc_keep） | 每季 AMPC 金額；美國 SPE 新增兩條 LFP 線 2027 上半年投產、Synergy Cells 2028 下半年量產；美國稅法變動；與客戶的議價結果 |
| 電池營收年增（gq4_bt、gnx_bt、glt_bt） | 各季電池營收；美國 ESS 新接單（2026 年目標 120 GWh 以上，至 11 月 16 日逾 76 GWh） |
| 同業 EV/EBITDA（ev_med，Derived） | 寧德時代的 FY2027 EBITDA 預估修正；LG Energy Solution 模型的 FY2027 EBITDA ；億緯鋰能股價與預估修正 |
| 三星顯示持股折價（sdc_disc） | 是否再出售、買回價；三星顯示獲利 |
| 人形機器人電池份額（shr） | 公司是否揭露人形相關營收；全固態電池 2027 下半年商業化進度 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。重判觸發：2026 年第四季業績、2026 年事業報告書（分部與非控制權益附註）、美國 AMPC 相關修法、同業倍數明顯變動。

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
- 線 4（人形）：全球人形出貨 2026–2032 低／基準／高（下游取數 SHIP_2026–SHIP_2032 的 C／D／E 欄）→ ship_fy26–ship_fy32 的情境 C／B／A；每台電池容量（Q_BATTERY_KWH）與每 kWh 價格（P_BATTERY_KWH）→ hum_kwh、hum_usd。全部照取。
- 與線模型不一致（自設）：線 4 的電池容量是全尺寸口徑、出貨量含小型機，兩者相乘偏高估（上限口徑），因子列極小不另折減；Samsung SDI 份額線模型未取得（Assumed 2–20%）。
- 線 6（共用零組件）不重複合計不含電池，沒有電池市場列可讀；智慧車與 Robotaxi 線沒有電池需求的下游取數，電動車電池以公司分部實績與成長區間建模。地圖資料 segments.csv 寫電池占人形 BOM 3–7%，線 4 計算為約 0.5%，兩者口徑不一致，本模型採線 4。

## 限制與未取得資料
- 未找到：電動車／儲能／小型電池各自營收與利益、FY2023–24 全年分部值、2026 年第一、二季與 FY2025 的 AMPC 金額、全年資本支出指引、第三季底非控制權益與三星顯示持股帳面價值、買回 GM 持有印第安納廠股權的金額、Stellantis 在 StarPlus Energy 的持股比例原文、財報後券商目標價與第四季預估、同業與自身歷年 EV/EBITDA、Panasonic Energy 分部 EBITDA 與倍數、寧德時代與 Panasonic 在 10 月中之後更新的 FY2027 EBITDA 預估、潛在稀釋。
- 數字對不上之處（未解決）：Quartr 第三季摘要寫前三季合併淨利 1.176 兆韓元，但三季公告值相加為 869.9（本模型採後者）；第三季底總權益較第二季底減少約 1.9 兆韓元，原因未查明（可能是匯率換算與買回合資廠股權）；一次性客戶補償（賣方估 3,000–4,000 億韓元）認列在哪一季未載明。
- 資料商預估頁與統計頁為第三季財報前（2026-09-15、2026-10-02），只作對照，不進模型。股價自 2026-10-13 的 560,000 跌到 2026-11-20 的 402,500（−28%），期間第三季營業利益優於預期；收盤檔的 11-10 單日 +9.9% 與媒體報導相符，判斷不是資料錯誤，但下跌的個別原因未查核。
- rf 沿用同批 lg_innotek 模型所引的 2026-11-23 值；CRP 未回 Damodaran 原文核對；AMPC 逐年縮減比例未回法條原文核對。DCF 為本模型自寫，公式與 `docs/plan/個股DCF標準規格.md` 相同（終值年另扣法定歸零的 AMPC）。

## 核對結果（建置時自動執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{scan}
- 收支關卡公式（第四批補充 7）：{gate_txt}

## 檔案
- `build_samsung_sdi.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，並跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（12 月 25 日修正紀錄）：(1) Comparable 由 FY2027 EBITDA 改為 FY2028 EBITDA（目標價是 12 個月後的價格），淨現金同步推到 2027 年底；(2) 同業由三家中位數（恰好落在 Panasonic，電池只占其營收約 18%）改為寧德時代、億緯鋰能、LG Energy Solution 三家純電池公司中位數，舊的三家中位數、單用寧德時代、單用 LG Energy Solution 都列在 Sens 頁；(3) 補 11 月 16 日 Jupiter Power 16 GWh 接單，成長與 AMPC 假設不變；(4) 敏感度低／高案的同業倍數改隨最新收盤變動，新增「WACC 加 2 個百分點」；(5) 補貼（AMPC）不再乘同業倍數，改為另外折現到 FY2032，LG Energy Solution 的倍數同口徑處理；(6) 億緯鋰能與寧德時代的企業價值改用第三季底實際淨負債、扣除非併表的長期股權投資、加少數股東權益，舊口徑列在 Sens 頁。修正前（同以 12 月 23 日收盤計）：加權目標價 296,115 韓元、放空。
- v0.1（11 月 29 日）：初版；同業 EV/EBITDA 中位數 × FY2027 EBITDA；放空。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--finish":     # 只重建成品與展示層（沿用既有 sens.json 與反解）
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        finish(sens, sens["revs"])
    elif len(sys.argv) > 1 and sys.argv[1] == "--probe":    # 只建一本並重算，印出主要數值（不寫成品）
        r = run_cases([("base", {})]); print(r)
    else:
        main()
