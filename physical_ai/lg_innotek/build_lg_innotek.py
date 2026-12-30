# LG Innotek（011070.KS）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：相機模組；並涉及智慧車與人形）
# 用法：python3 physical_ai/lg_innotek/build_lg_innotek.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json、html.json 與 HTML，並跑全部核對
# 會計年度＝曆年（12 月決算，K-IFRS 合併）。金額：十億韓元；股數：百萬股；EPS 與股價：韓元。
# 官方分部：光學解決方案、封裝解決方案（原基板材料）、移動解決方案（原電裝部品）。實體 AI 相關營收占比低，照建整家模型。
# 結構：README、In、Hist、Q（官方分部對帳）、PL（三情境：分部營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 不讀 Siliconomics／Tokenomics／Wattonomics（實體 AI 線）。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_LG Innotek個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
SAI = "stockanalysis.com LG Innotek 損益表（資料商轉載 K-IFRS 合併財報；年度與季度；TTM 至 2026-09-30）https://stockanalysis.com/quote/krx/011070/financials/income-statement/"
SAB = "stockanalysis.com LG Innotek 資產負債表（資料商；最新一期 2026-06-30）https://stockanalysis.com/quote/krx/011070/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com LG Innotek 現金流量表（資料商；年度；TTM 至 2026-06-30）https://stockanalysis.com/quote/krx/011070/financials/cash-flow-statement/"
SAF = "stockanalysis.com LG Innotek 預估頁與統計頁（資料商彙整賣方；頁面日期 2026-09-10，價 557,000 韓元；第三季財報前）https://stockanalysis.com/quote/krx/011070/forecast/"
PR23 = "公司新聞稿〔2024-01-25〕2023 年第四季與全年業績 https://www.lg.co.kr/media/release/27273"
PR24 = "公司新聞稿〔2025-01-22〕2024 年第四季與全年業績 https://www.lg.co.kr/media/release/28597"
N25 = "Digital Today〔2026-01-26〕2025 年第四季與全年業績（轉述公司公告）https://www.digitaltoday.co.kr/en/view/2154/lg-innotek-q4-operating-profit-rises-31-percent-to-324-7-billion-won"
NQ1 = "亞洲經濟〔2026-04-27〕2026 年第一季業績（轉述公司公告）https://view.asiae.co.kr/en/article/2026042713412941783"
NQ2 = "亞洲經濟〔2026-07-27〕2026 年第二季業績（轉述公司公告）https://view.asiae.co.kr/en/article/2026072714463077215"
NQ3 = "Money Today〔2026-10-27〕2026 年第三季業績（轉述公司公告；含市場預估對照）https://www.mt.co.kr/en/industry/2026/10/27/2026102715425815626"
QTR = "Quartr LG Innotek Q3 2026 業績摘要（資料商，2026-11-12）https://quartr.com/events/lg-innotek-011070-q3-2026_FRbtmA4b"
FN = "Financial News〔2026-10-28〕第三季財報後券商看法（大信、DB、Hana 三家）https://www.fnnews.com/news/202610280823228696"
MTP = "Money Today〔2026-11-15〕封裝解決方案事業部前三季營業利益（引用季報）https://www.mt.co.kr/article/2026111316220422794"
DD = "Digital Daily〔2026-06-17〕封裝事業技術說明會（2031 年封裝營業利益 1 兆韓元目標；2025 年封裝營收與營業利益）https://www.ddaily.co.kr/page/view/2026061616150108143"
VUP = "公司新聞稿〔2024-11-22〕企業價值提升計畫（2030 年 ROE 15% 以上、育成事業營收 8 兆韓元以上、配息率 2027 年 15%、2030 年 20%）https://www.lg.co.kr/media/release/28384"
PRN = "公司新聞稿經 Webull／PR Newswire〔2026-09-30〕實體 AI 與載板轉型策略 https://www.webull.com/news/15667210622157824"
INV = "Dealsite〔2026-12-15〕半導體載板投資約 3 兆韓元：FC-BGA 2.2686 兆韓元（國內 1.0492＋越南 1.2194）2029 年底完成，另國內既有產線約 0.7 兆韓元到 2030 年；PC 處理器用載板第三季量產 https://dealsite.co.kr/articles/174723"
MTD = "Money Today〔2026-12-15〕同一投資案；封裝前三季營業利益 1,357 億韓元、利益率 9.6%、平均稼動率 94.4%；引 Ibiden 的 FC-BGA 需求預估（2028 年 1.9 倍、2030 年 5.4 倍，相對 2026 年） https://www.mt.co.kr/en/industry/2026/12/15/2026121516394917525"
TFN = "TrendForce〔2026-12-09〕PC 處理器用 FC-BGA 第三季量產、AI 伺服器用 2027 年目標量產；前三季載板利益率 9.6% 低於三星電機封裝 15.2% https://www.trendforce.com/news/2026/12/09/news-lg-innotek-reportedly-supplies-pc-cpu-fc-bga-substrates-to-a-u-s-tech-giant-targets-ai-servers-in-2027/"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
KTB = "Trading Economics 南韓 10 年期公債殖利率頁（2026-11-23 新聞約 3.83%；頁面未列 2026-11-20 值）https://tradingeconomics.com/south-korea/government-bond-yield"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
SS = "賣方券商（立場：多為買進評等，傾向樂觀）"
L6 = "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
SUN = "physical_ai/sunny/dist/20261224_舜宇光學個股模型_v0.2.xlsx"
OMN = "physical_ai/omnivision/README.md"

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEGS = [("op", "光學解決方案"), ("pk", "封裝解決方案"), ("mb", "移動解決方案")]
SEGN = dict(SEGS)
sec("A. FY2026 前三季實績與 2025 年第四季基期（十億韓元）")
for (k, n), v, f in zip(SEGS, ("=4610.6+4517.9+5404.1", "=437.1+498.4+481.8", "=487.1+510.9+481.1"), ("4,610.6＋4,517.9＋5,404.1", "437.1＋498.4＋481.8", "487.1＋510.9＋481.1")):
    inp(f"act_9m_{k}", f"營收 FY2026 前三季：{n}", "十億韓元", None, v, None, "Derived", f"三季相加（{f}）：{NQ1}；{NQ2}；{NQ3}", "各季為公司公告值（媒體轉述）；相加為 Derived")
for (k, n), v, s in zip(SEGS, ("=7609.756-489.2-474.3", 489.2, 474.3), ("合併營收 7,609.756 − 封裝 − 移動（報導為 6.65 兆，取殘差以使分部合計等於合併）", "報導值 4,892 億韓元", "報導值 4,743 億韓元")):
    inp(f"q4b_{k}", f"營收 2025 年第四季（基期）：{n}", "十億韓元", None, v, None, "Derived" if k == "op" else "Verified", N25 + "；" + s, "")
inp("act_9m_opi", "營業利益 FY2026 前三季", "十億韓元", None, 635.92, None, "Verified", QTR + "：前三季營業利益 635,920 百萬韓元（第三季 94,847）", "第三季營業利益年減 53.4%，公司稱主因韓元急升造成原料採購與出貨的時間差")
inp("act_9m_gp", "毛利 FY2026 前三季", "十億韓元", None, 1480.678, None, "Verified", QTR + "：前三季毛利 1,480,678 百萬韓元", "")
inp("act_9m_pbt", "稅前利益 FY2026 前三季（＝TTM 776.160 − 2025 年第四季 155.649）", "十億韓元", None, "=776.160-155.649", None, "Derived", SAI, "")
inp("act_9m_ni", "稅後淨利 FY2026 前三季", "十億韓元", None, 494.035, None, "Verified", QTR + "：前三季淨利 494,035 百萬韓元（EPS 20,877 韓元）", "")
inp("act_9m_pkop", "封裝解決方案營業利益 FY2026 前三季", "十億韓元", None, 135.7, None, "Verified", MTP + "：前三季 1,357 億韓元（年增 69%，利益率 9.6%）", "光學與移動兩分部的個別營業利益未取得")

sec("B. 命題模組一：三個官方分部各自成長（2026 年第四季年增、FY2027、FY2028–32 三段；情境 A／B／C；韓元口徑）")
GRO = {
 "gq4": ("2026 年第四季（對 2025 年第四季）", {
     "op": (-0.08, -0.14, -0.20, "券商三家預估第四季合併營收約 6.7 兆韓元（年減 11–12%）；韓元兌美元自 6 月底升值約 13%（" + FN + "）"),
     "pk": (0.05, -0.02, -0.08, "第三季年增 10.1%；公司預期第四季顯示器相關季節性走弱（" + QTR + "）；美元計價受韓元升值影響"),
     "mb": (0.07, 0.03, -0.02, "第三季年增 6.8%；公司預期第四季車用通訊與車燈成長（" + QTR + "）")}),
 "gnx": ("FY2027", {
     "op": (0.03, -0.05, -0.12, "營收以美元計價為主：韓元若維持 2026-11-20 的 1,335（6 月底約高 13%），全年換算為逆風；新機規格升級與車用相機為正向。無公司量化指引"),
     "pk": (0.22, 0.14, 0.04, "FC-BGA 擴產與伺服器用產品 2027 年量產（" + DD + "）；前三季年增 15%（1,230.8 → 1,417.4）；產線稼動 94%"),
     "mb": (0.09, 0.04, -0.02, "2025 年底受注殘高 19.2 兆韓元（" + N25 + "）；車用 AP 模組 2026 年第四季起放量；車市需求偏弱")}),
 "glt": ("FY2028–FY2032 每年", {
     "op": (0.04, 0.01, -0.03, "FY2023–25 年增 8%（2023）、3%、3%；單一客戶占比約八成，量成長有限，靠規格升級"),
     "pk": (0.22, 0.15, 0.05, "12 月 15 日宣布約 3 兆韓元載板投資（"+INV+"），前三季稼動率 94.4%，成長受產能限制，擴產後才放量；樂觀案在利益率 20% 下 2031 年封裝營業利益約 1 兆韓元，等於公司目標；"+MTD+"。公司目標 2031 年封裝營業利益 1 兆韓元（Interested-party）；全球 FC-BGA 市場年複合成長約 10.6%（同出處，引用市調）"),
     "mb": (0.09, 0.05, 0.0, "受注殘高約為年營收 10 倍；自駕感測（相機、LiDAR、雷達）為成長項")}),
}
for fam, (yl, d) in GRO.items():
    for k, n in SEGS:
        a, b, c, note = d[k]
        for s, v in zip(SC, (a, b, c)):
            inp(f"{fam}_{k}_{s}", f"情境 {s}：{n}營收年增 {yl}", "%/年", c if s == "B" else None, v, a if s == "B" else None, "Assumed",
                note, "情境 B 的敏感度低／高＝情境 C／A 值；無公司量化指引" if s == "B" else "A／C 以 B 上下設定")
for s, v in zip(SC, (240.0, 190.0, 150.0)):
    inp(f"q4op_{s}", f"情境 {s}：2026 年第四季營業利益", "十億韓元", 150.0 if s == "B" else None, v, 240.0 if s == "B" else None, "Assumed",
        FN + "：第四季營業利益預估 Hana 196.6、大信 198.0、DB 168.0（十億韓元）；DB 引述的市場共識 360 為財報前", "基準取三家附近；高取財報前共識與三家之間", SS if s == "B" else "")
inp("tail_cust", "尾端事件：主要客戶轉單或規格降級，光學既有營收自 FY2027 起一次性變動", "%", -0.20, 0.0, None, "Assumed",
    "公司檔案引 2026 半年報：單一客戶約占合併營收近八成（未經本模型回原文核對）", "基準 0；低案 −20% 只作尾端敏感度（個股模型原則第 10 節第 19 條）")

sec("C. 命題模組二：機器人與 Robotaxi 相機模組＝線 6 市場 × LG Innotek 份額 × 爬坡 × 匯率（光學解決方案之下的命題子列）")
MK = {("A", 2026): 37.3125, ("B", 2026): 16.625, ("C", 2026): 7.05, ("A", 2030): 286.780999448869, ("B", 2030): 82.2918728738806, ("C", 2030): 17.8118783709114,
      ("A", 2032): 580.60624152609, ("B", 2032): 159.624001664921, ("C", 2032): 29.021587497587}
for yy, ci in ((2026, "C"), (2030, "G"), (2032, "I")):
    rown = {"A": 225, "B": 157, "C": 89}
    for s in SC:
        inp(f"mkt_fy{str(yy)[2:]}_{s}", f"情境 {s}：機器人與 Robotaxi 相機模組市場 {yy}（線 6）", "百萬美元", None, MK[(s, yy)], None, "Derived",
            f"{L6} 計算!{ci}{rown[s]}（CAM 列；A＝高、B＝基準、C＝低需求情境）", "「下游取數」頁未列相機模組，故讀「計算」頁；年間以幾何插值（Derived）")
for s, v, lo, hi in (("A", 0.25, None, None), ("B", 0.10, 0.03, 0.25), ("C", 0.03, None, None)):
    inp(f"shr_{s}", f"情境 {s}：LG Innotek 在機器人與 Robotaxi 相機模組的份額", "%", lo, v, hi, "Assumed",
        "公司只說 2026 年起認列機器人零件營收、坡州廠量產人形機器人客戶的相機模組，金額與客戶數沒有揭露（" + PRN + "）", "份額未取得：區間 3–25% 無獨立證據；子列規模小（見 Val），結論不靠它")
inp("ramp_fy27", "子列爬坡：FY2027 占穩態比例（線性升到 FY2030＝100%）", "%", 0.0, 0.25, 0.5, "Assumed", "比照 physical_ai/sunny、thk、hiwin 爬坡設定", "FY2026 的機器人零件營收已含在光學既有營收實績內，子列自 FY2027 起算")
inp("fx_usd", "韓元兌美元（子列換算用）", "KRW/US$", 1250.0, 1334.79, 1450.0, "Verified", YCL + "：KRW=X 2026-11-20 收盤 1,334.79", "低／高為 Assumed；只用於命題子列換算，不用於分部營收（分部成長率為韓元口徑）")

sec("D. 損益表結構（標準損益表；K-IFRS 合併）")
for fam, lab, vals, note in (
    ("pkm_near", "封裝解決方案營業利益率 FY2027（FY2028 取本列與長期值平均）", (0.15, 0.125, 0.09),
     "FY2024 4.8%（70.8 ÷ 1,460）、FY2025 7.5%（128.9 ÷ 1,720）、FY2026 前三季 9.6%（" + MTP + "；" + DD + "）；券商 8 家平均預估封裝營業利益 FY2027 331.3（十億韓元，同出處）"),
    ("pkm_long", "封裝解決方案營業利益率 FY2029 起", (0.20, 0.16, 0.09),
     "公司目標 2031 年封裝營業利益 1 兆韓元（Interested-party，" + DD + "）；對照三星電機封裝前三季 15.2%（"+TFN+"）；高階 FC-BGA 良率與客戶認證無公開數字"),
    ("npm", "光學＋移動解決方案合計營業利益率 FY2027 起（封裝以外）", (0.04, 0.03, 0.02),
     "合併營業利益 − 封裝：FY2024 3.2%（635.2 ÷ 19,740.7）、FY2025 2.7%（536.1 ÷ 20,176.6）、FY2026 前三季 3.1%（500.2 ÷ 16,011.7）（Derived）；第三季受匯率時間差拖累，移動分部利益率接近 0（" + FN + "）")):
    for s, v in zip(SC, vals):
        inp(f"{fam}_{s}", f"情境 {s}：{lab}", "%", vals[2] if s == "B" else None, v, vals[0] if s == "B" else None, "Assumed", note,
            "兩分部個別營業利益未取得，故合併為一個利益率" if fam == "npm" and s == "B" else ("情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else ""))
inp("pk_q4m", "封裝解決方案 2026 年第四季營業利益率（只用於 FY2026 封裝與其他分部的利益拆分顯示）", "%", None, "=act_9m_pkop/act_9m_pk", None, "Derived", "＝前三季封裝營業利益 ÷ 前三季封裝營收", "不影響合併營業利益與目標價")
inp("opex_q4", "2026 年第四季營業費用（銷管＋研發）", "十億韓元", None, 310.0, None, "Assumed", "2025 年第四季 330.3；2026 年第三季 297.4（毛利 392.2 − 營業利益 94.8）（Derived，" + SAI + "；" + QTR + "）", "只決定 FY2026 毛利與營業費用的拆分，不影響營業利益與目標價，故不設區間")
inp("opex_r", "營業費用（銷管＋研發）÷ 營收 FY2027 起", "%", None, 0.049, None, "Derived", "FY2023 5.0%、FY2024 4.9%、FY2025 5.0%、FY2026 前三季 4.8%（844.8 ÷ 17,429.2）（" + SAI + "）", "只決定毛利與營業費用的拆分；營業利益由分部利益率推導，對目標價沒有影響，故不設區間")
inp("nonop_q4", "2026 年第四季業外收支淨額（利息、匯兌、資產減損等）", "十億韓元", -170.0, -60.0, -20.0, "Assumed", "2025 年第四季 −169.1（含資產減損 137.9）、2024 年第四季 −71.5；FY2026 前三季合計 −15.4（Derived，" + SAI + "）", "第四季常有資產減損")
inp("nonop_run", "業外收支淨額 FY2027 起（每年）", "十億韓元", -200.0, -110.0, -60.0, "Assumed", "FY2023 −191.6、FY2024 −117.2、FY2025 −256.4（稅前 − 營業利益；含資產減損 52.4、36.8、157.9）；利息支出淨額約 −50（Derived，" + SAI + "）", "")
inp("tax_w", "有效稅率（2026 年第四季起）", "%", 0.17, 0.21, 0.25, "Assumed", "FY2023 11.6%、FY2024 23.7%、FY2025 16.5%、FY2026 前三季 20.4%（Derived，" + SAI + "）", "")

sec("E. 現金流與股東回饋")
inp("da_fy26", "折舊攤銷 FY2026", "十億韓元", 960.0, 985.0, 1010.0, "Assumed", "上半年 487.1（第一季 239.5＋第二季 247.6）；FY2025 1,150.3、FY2024 1,280.0（" + SAI + "）", "下半年以上半年水準略增")
inp("capex_fy26", "資本支出 FY2026（有形＋無形）", "十億韓元", 800.0, 950.0, 1150.0, "Assumed", "至 2026-06-30 的近四季 764.9（有形 625.2＋無形 139.7）；FY2025 753.3、FY2024 948.6、FY2023 1,882.7（" + SAC + "）", "越南載板新廠第一期約 1 兆韓元、2026 年 6 月動工、2027 年 5 月完工（" + DD + "；" + MTP + "）")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.042, 0.048, 0.054, "Assumed", "FY2023 5.1%、FY2024 6.0%、FY2025 5.3%、FY2026（模型）約 4.1%（Derived，" + SAI + "）", "載板擴產後折舊回升")
inp("cx_near", "資本支出 ÷ 營收 FY2027–FY2028", "%", 0.060, 0.070, 0.085, "Assumed", "FY2023 9.1%、FY2024 4.5%、FY2025 3.4%（Derived，" + SAC + "）；越南廠 2027 年 5 月完工、公司稱另檢討追加投資（" + NQ2 + "）", "")
inp("cx_long", "資本支出 ÷ 營收 FY2029 起", "%", 0.045, 0.055, 0.065, "Assumed", "近三年平均約 5.7%；長期以略高於折舊率設定", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.08, 0.15, 0.38, "Derived", "2025 年底（應收 3,427.8＋存貨 1,788.8 − 應付 2,642.1）÷ 營收 ＝ 11.8%；FY2023–25 三年營運資金變動合計 −884.6 ÷ 營收增量 2,307.2 ＝ 38%（Derived，" + SAC + "；" + SAB + "）", "基準取存量比率略上；高案取三年流量比率")
inp("payout", "股利支付率（占前一年稅後淨利）", "%", 0.10, 0.15, 0.20, "Interested-party", VUP + "；FY2025 每股 1,880 韓元 ÷ EPS 14,421 ＝ 13.0%（" + SAI + "）", "只用於收支關卡與 12 個月後每股價值的股利扣除；不進 DCF", CO)

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-06-30，資料商；第三季底資產負債表未取得）")
inp("px", "股價（2026-11-20 收盤，韓元）", "韓元", None, 267500.0, None, "Verified", YCL + "：011070.KS 2026-11-20 收盤 267,500", "未還原股利。2026-09-10 資料商頁面價 557,000、2026-10-27 收盤 374,500（" + FN + "）；第三季營業利益低於預期與 11 月全球科技股下跌後腰斬，下跌屬實，不是資料錯誤")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通股數（＝FY2025 稅後淨利 341,262 ÷ 基本 EPS 14,420.84）", "百萬股", None, "=341262/14420.84", None, "Derived", SAI + "；資料商統計頁股數 23.66 百萬股", "庫藏股極少；潛在稀釋證券未取得（公司無重大可轉債紀錄，未回事業報告書核對）")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_out", None, "Derived", "＝上列", "")
inp("cash_v", "現金及約當現金＋短期金融商品（2026-06-30）", "十億韓元", None, "=1240.408+1.482", None, "Verified", SAB, "")
inp("debt_v", "借款與公司債（短期 205.5＋一年內到期 710.3＋長期 1,240.8；2026-06-30）", "十億韓元", None, "=205.509+710.259+1240.835", None, "Verified", SAB, "")
inp("lease_v", "租賃負債（流動 13.3＋非流動 14.5）", "十億韓元", None, "=13.287+14.544", None, "Verified", SAB, "")
inp("stub_frac", "Stub 期（2026-06-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,6,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("rf", "無風險利率（南韓 10 年期公債）", "%", None, 0.0383, None, "Verified", KTB, "2026-11-23 值，距股價日 1 個交易日；10 月下旬約 4.0–4.1%")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "南韓國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "Damodaran 南韓（Aa2）約 0.5–0.7%（本輪未回原文核對：不作 Verified）", "")
inp("beta", "β（LG Innotek 與同業 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*2.63+0.33,0.67*MEDIAN(1.22,1.16,1.04)+0.33)", "=E{r}+0.3", "Derived",
    SUN + " In 頁 beta 列所引資料商 5 年 β（頁面 2026-11-24）：LG Innotek 2.63、舜宇 1.22、大立光 1.16、玉晶光 1.04", "Blume 0.67β＋0.33；兩來源＝自身（2.09）與同業中位數（1.11）；敏感度 ±0.3（Assumed）。自身 β 在 2026-09-10 頁面為 2.33")
inp("kd", "稅前負債成本", "%", None, 0.043, None, "Assumed", "FY2025 利息支出 87.9 ÷ 平均有息負債約 2,470 ≈ 3.6%；取無風險利率加約 0.5 個百分點（Derived／Assumed）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E × 相對倍數係數）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（同一估值日 2026-11-20；已有本專案個股模型者，分母用該模型情境 B 的 FY2027 EPS）")
inp("pe_sun", "前瞻 P/E：舜宇光學 2382.HK（相機模組；分母＝舜宇模型情境 B FY2027 EPS 4.06 人民幣）", "x", None, "=58.5/(4.0631*7.8426/6.6665)", None, "Derived",
    "physical_ai/sunny/README.md：情境 B FY2027 EPS 4.06 人民幣、模型 v0.2；11 月 20 日收盤 58.50 港元為其 12.2 倍；" + YCL + "（2382.HK 58.5、HKD=X 7.8426、CNY=X 6.6665）", "會計口徑：香港財務報告準則；股權口徑 P/E 不受租賃處理影響", "本專案模型（立場：自建模型，基準情境）")
inp("pe_lar", "前瞻 P/E：大立光 3008.TW（手機鏡頭；資料商 NTM）", "x", None, "=19.9*3670/3980", None, "Derived",
    SUN + " In 頁 pe_lar 列（資料商頁面 2026-11-24：前瞻 19.90、頁面價 3,980 新台幣）；" + YCL + "：3008.TW 3,670", "本專案已有大立光模型；本列用資料商口徑（沿用舜宇模型所引頁面值，換算到 2026-11-20，EPS 未更新）；台灣 IFRS", DV)
inp("pe_gyc", "前瞻 P/E：玉晶光 3406.TW（手機鏡頭；資料商 NTM）", "x", None, "=16.8*648/734", None, "Derived",
    SUN + " In 頁 pe_gyc 列（資料商頁面 2026-11-24：前瞻 16.80、頁面價 734 新台幣）；" + YCL + "：3406.TW 648", "同上", DV)
inp("pe_omn", "參考：豪威集團 603501.SS（上游 CIS；分母＝豪威模型情境 B FY2027 EPS 2.887 元）", "x", None, "=83.91/2.887", None, "Derived",
    OMN + "：情境 B EPS FY2027 2.887 元；" + YCL + "：603501.SS 83.91", "只作對照，不進模型：上游無晶圓廠晶片設計，毛利率約三成，商業模式與模組組裝不同", "本專案模型（立場：自建模型，基準情境）")
inp("pe_med", "同業前瞻 P/E 中位數（舜宇、大立光、玉晶光 3 家）", "x", None, "=MEDIAN(pe_sun,pe_lar,pe_gyc)", None, "Derived",
    "3 家中位數；同業數少、不做迴歸（少於約 8 家）", "口徑混合：舜宇為本專案模型 FY2027 EPS，大立光與玉晶光為資料商 NTM。三星電機 009150、奧比中光（本專案模型 FY2027 EPS 對應倍數逾 200 倍，離群）不納入；三星電機收盤檔沒有：報價日未取得")
inp("pe_hist", "LG Innotek 自身前瞻 P/E：FY2021–FY2025 各年底中位數（10.78、5.71、6.69、6.17、10.83）", "x", None, "=MEDIAN(10.78,5.71,6.69,6.17,10.83)", None, "Derived",
    SAF + "：Forward PE 欄 FY2021 10.78、FY2022 5.71、FY2023 6.69、FY2024 6.17、FY2025 10.83；FY2026（2026-09-10 頁面）14.30", "只用於相對倍數係數的敏感度低案（rel_k 低）；五年區間 5.71–10.83，2026-09-10 頁面（股價大跌前）14.30", DV)
inp("rel_k", "相對倍數調整係數（基準 1.00；套在分部本益比加總上）", "x", 0.8, 1.0, 1.2, "Assumed",
    "v0.2 起單一客戶與薄利的折價已放在組裝業務倍數（pe_asm），本係數基準不再調整", "低 0.8／高 1.2 無獨立證據，只用於敏感度")
inp("pe_self", "LG Innotek 現行前瞻 P/E（資料商 NTM，換算至 2026-11-20）", "x", None, "=7.75*267500/284500", None, "Derived",
    SUN + " In 頁 pe_lgi 列（資料商頁面 2026-11-24：前瞻 7.75、頁面價 284,500 韓元）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方目標價：第三季財報後三家平均（大信 700,000、DB 550,000、Hana 530,000；2026-10-28）", "韓元", None, "=AVERAGE(700000,550000,530000)", None, "Interested-party",
    FN, "只作對照，不進模型", SS)
inp("cons_old", "賣方平均目標價（26 位；資料商頁面 2026-09-10；財報前，只作歷史對照）", "韓元", None, 1099615.0, None, "Interested-party", SAF, "只作對照，不進模型", DV)
inp("gd_pk31", "公司目標：2031 年封裝解決方案營業利益", "十億韓元", None, 1000.0, None, "Interested-party", DD, "只作 Recon 對照，不進公式", CO)
inp("cs_pk27", "券商 8 家平均：FY2027 封裝解決方案營業利益", "十億韓元", None, 331.3, None, "Interested-party", MTP, "只作 Recon 對照，不進公式", SS)
inp("cs_q4rev", "券商三家：2026 年第四季合併營收約", "十億韓元", None, 6700.0, None, "Interested-party", FN, "只作 Recon 對照，不進公式", SS)
inp("cs_q4op", "券商三家平均：2026 年第四季營業利益", "十億韓元", None, "=AVERAGE(196.6,198,168)", None, "Interested-party", FN, "只作 Recon 對照，不進公式", SS)

# v0.2：Comparable 改為分部本益比（組裝業務＋載板業務）。新列放在 In 頁最尾，既有列位不動
inp("pe_ibi", "前瞻 P/E：Ibiden 4062.T（載板；資料商 NTM EPS 180.9 日圓）", "x", None, "=4672/180.94", None, "Derived", "ibiden 模型 In 頁共識前瞻 EPS 180.9（stockanalysis，10 月 16 日頁面）；" + YCL + "：4,672", "預估沿用頁面值，未隨股價更新", DV)
inp("pe_uni", "前瞻 P/E：欣興 3037.TW（載板；資料商 NTM EPS 25.66 元）", "x", None, "=537/25.66", None, "Derived", "unimicron 模型 In 頁共識前瞻 EPS 25.66（stockanalysis，10 月 22 日頁面）；" + YCL + "：537", "同上", DV)
inp("pe_kin", "前瞻 P/E：景碩 3189.TW（載板；資料商 NTM EPS 22.06 元）", "x", None, "=470/22.06", None, "Derived", "kinsus 模型 README 前瞻 P/E 21.31 倍（11 月 20 日收盤 470）回推；" + YCL, "同上", DV)
inp("pe_nyp", "前瞻 P/E：南電 8046.TW（載板；資料商 NTM EPS 31.14 元）", "x", None, "=629/31.14", None, "Derived", "nanya_pcb 模型 README 前瞻 P/E 20.2 倍（11 月 20 日收盤 629）回推；" + YCL, "同上", DV)
inp("pe_sem", "前瞻 P/E：三星電機 009150.KS（載板＋相機模組＋被動元件；資料商 NTM EPS 32,741 韓元）", "x", None, "=774000/32741", None, "Derived", "ibiden 模型 Val 頁前瞻 P/E 23.64 倍（11 月 20 日收盤 774,000）回推；" + YCL, "業務組合最接近 LG Innotek，但被動元件占比高", DV)
inp("pe_ats", "前瞻 P/E：AT&S ATS.VI（載板；資料商 NTM EPS 9.32 歐元）", "x", None, "=97.5/9.32", None, "Derived", "ibiden 模型前瞻 P/E 10.46 倍（11 月 20 日收盤 97.5）回推；" + YCL, "同上", DV)
inp("pe_pkg", "載板業務採用的前瞻 P/E（六家載板廠中位數）", "x", "=pe_nyp", "=MEDIAN(pe_ibi,pe_uni,pe_kin,pe_nyp,pe_sem,pe_ats)", "=pe_sem", "Derived", "六家中位數；LG Innotek 封裝前三季利益率 9.6%、以射頻與手機處理器載板為主，伺服器用尚未量產", "低＝南電、高＝三星電機")
inp("pe_asm", "手機與車用模組（光學＋移動）採用的前瞻 P/E", "x", "=pe_hist", "=AVERAGE(pe_hist,pe_sun)", "=pe_sun", "Assumed", "上緣＝舜宇光學（業務最接近的模組廠，客戶分散）；下緣＝LG Innotek 自身 2021–25 年底中位數（當時封裝占比低，近似純組裝）。基準取兩者平均，等於對舜宇打折，反映單一客戶占營收近八成與 3% 利益率", "大立光、玉晶光是毛利率高得多的鏡頭廠，不是可比的組裝業，v0.2 起移出加權（只作對照）")

FAMS = ([(f"{fam}_{k}", f"{n}營收年增 {GRO[fam][0]}") for fam in GRO for k, n in SEGS] +
        [("q4op", "2026 年第四季營業利益"), ("mkt_fy26", "機器人與 Robotaxi 相機模組市場 2026（線 6）"), ("mkt_fy30", "機器人與 Robotaxi 相機模組市場 2030（線 6）"),
         ("mkt_fy32", "機器人與 Robotaxi 相機模組市場 2032（線 6）"), ("shr", "LG Innotek 機器人與 Robotaxi 相機模組份額"),
         ("pkm_near", "封裝解決方案營業利益率 FY2027"), ("pkm_long", "封裝解決方案營業利益率 FY2029 起"), ("npm", "光學＋移動解決方案合計營業利益率 FY2027 起")])

KEYS = (["c_opl", "hum", "c_op", "c_pk", "c_mb", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "op_pk", "op_np", "pkm", "nonop", "pbt", "tax", "ni", "nim",
         "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "mkt", "rp"])
LAB = ["光學：既有產品（手機與車用相機模組等）", "光學：機器人與 Robotaxi 相機模組（命題子列；線 6 市場 × 份額）", "光學解決方案營收", "封裝解決方案營收", "移動解決方案營收",
       "營收（合併）", "檢查：光學兩子列合計 − 光學解決方案營收（應為 0）", "檢查：分部合計 − 合併營收，四捨五入到十億韓元（應為 0）",
       "營收年增率", "營業成本", "毛利", "毛利率", "營業費用（銷管＋研發）", "營業利益", "營業利益率", "其中：封裝解決方案營業利益", "其中：光學＋移動解決方案營業利益",
       "參考：封裝解決方案營業利益率", "業外收支淨額", "稅前利益", "所得稅", "稅後淨利", "淨利率", "平均股數（百萬股）", "EPS（基本，韓元）", "淨利年增率",
       "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（前一年淨利 × 支付率；FY2026 為實付）",
       "自由現金流扣股利（收支關卡用）", "參考：機器人與 Robotaxi 相機模組市場（百萬美元，線 6）", "參考：子列爬坡（占穩態）"]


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
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」"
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
    H["A1"] = "Hist — 歷史財務（年度；十億韓元；K-IFRS 合併）。主來源為資料商轉載的法定財報（營收與營業利益另與公司新聞稿核對一致）；DART 事業報告書原文未逐項核對。公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    NA = "未取得"
    S1 = "資料商損益表（網址見 Sources 頁）"; S2 = "資料商現金流量表（網址見 Sources 頁）"
    HR = [("h_rev", "營收", 20605.290, 21200.755, 21896.603, "Verified", S1 + "；公司新聞稿 2023：20 兆 6,053 億、2024：21 兆 2,008 億韓元"),
          ("h_cogs", "營業成本", 18741.974, 19457.084, 20147.018, "Verified", S1),
          ("h_gp", "毛利", 1863.316, 1743.671, 1749.585, "Verified", S1),
          ("h_opex", "營業費用（銷管＋研發）", "=493.191+539.301", "=485.818+551.810", "=507.183+577.395", "Verified", S1 + "（銷管與研發相加）"),
          ("h_op", "營業利益", 830.824, 706.043, 665.007, "Verified", S1 + "；公司新聞稿 2023：8,308 億、2024：7,060 億韓元"),
          ("h_nonop", "業外收支淨額（＝稅前利益 − 營業利益）", "=B9-B7", "=C9-C7", "=D9-D7", "Derived", "含利息、匯兌、資產處分與減損（FY2023 52.4、FY2024 36.8、FY2025 157.9）"),
          ("h_pbt", "稅前利益", 639.252, 588.798, 408.635, "Verified", S1),
          ("h_tax", "所得稅", 74.051, 139.524, 67.373, "Verified", S1),
          ("h_ni", "稅後淨利", 565.201, 449.274, 341.262, "Verified", S1 + "（無非控制權益）"),
          ("h_eps", "基本 EPS（韓元）", 23883.90, 18985.14, 14420.84, "Verified", S1),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ EPS）", "=B11/B12*1000", "=C11/C12*1000", "=D11/D12*1000", "Derived", "資料商只顯示 24（百萬股，四捨五入）"),
          ("h_da", "折舊攤銷", 1046.104, 1280.018, 1150.301, "Verified", S2),
          ("h_cx", "資本支出（有形＋無形資產取得）", "=1799.237+83.427", "=879.043+69.510", "=610.988+142.331", "Verified", S2),
          ("h_s_op", "分部營收：光學解決方案", 17290.0, 17800.1, "=D3-D17-D18", "Verified", "公司新聞稿 2023、2024（億韓元）；FY2025＝合併營收 − 封裝 − 移動（Derived：公司全年分部值未取得）"),
          ("h_s_pk", "分部營收：封裝解決方案（原基板材料）", 1322.1, 1460.0, "=1230.8+489.2", "Verified", "公司新聞稿 2023、2024；FY2025＝前三季 1,230.8＋第四季 489.2（Money Today 2026-11-15、Digital Today 2026-01-26；Digital Daily 記為 1.72 兆）"),
          ("h_s_mb", "分部營收：移動解決方案（原電裝部品；FY2023 為重編口徑）", "=B3-B16-B17", 1940.6, "=487.1/1.042+510.9/1.10+481.1/1.068+474.3", "Derived",
           "FY2023：新聞稿原值 1,567.6，2024 年改編後含原「其他」，以合併營收殘差 1,993.2 代（2024 新聞稿稱年減 2%，相符）；FY2024 新聞稿（Verified）；FY2025＝2026 各季值 ÷（1＋年增率）＋第四季 474.3"),
          ("h_pkop", "封裝解決方案營業利益", NA, 70.8, 128.9, "Verified", "Digital Daily 2026-06-17：2024 年 708 億、2025 年 1,289 億韓元（FY2023 未取得）"),
          ("h_dps", "每股股利（韓元）", NA, NA, 1880.0, "Verified", S1 + "（FY2023、FY2024 資料商未列；現金流量表股利支出 FY2024 61.8、FY2025 49.5）"),
          ("h_wc", "營運資金變動（現金流量表：應收＋存貨＋應付＋其他）", "=-512.289+364.710+543.681-54.890", "=-305.590+8.696-464.529-54.371", "=-678.807-244.266+452.806+60.177", "Verified", S2 + "（負值＝營運資金增加）")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    H.column_dimensions["A"].width = 52

    # ---------------- Q（官方分部對帳） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（光學解決方案、封裝解決方案、移動解決方案）營收（十億韓元）。分部對帳：分部合計 − 合併營收（公司新聞稿以億韓元揭露，四捨五入到十億韓元後應為 0）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "Q1'26", "Q2'26", "Q3'26", "前三季'26", "標記", "來源", "來源誘因"])
    qv = {"光學解決方案營收": ("=h_s_op_23", "=h_s_op_24", "=h_s_op_25", 4610.6, 4517.9, 5404.1),
          "封裝解決方案營收": ("=h_s_pk_23", "=h_s_pk_24", "=h_s_pk_25", 437.1, 498.4, 481.8),
          "移動解決方案營收": ("=h_s_mb_23", "=h_s_mb_24", "=h_s_mb_25", 487.1, 510.9, 481.1)}
    for i, (n, v) in enumerate(qv.items(), 3):
        Q.cell(i, 1, n)
        for j in range(6):
            c = Q.cell(i, 2 + j, v[j])
            if not isinstance(v[j], str): c.font = BLUE
        Q.cell(i, 8, f"=SUM(E{i}:G{i})")
        Q.cell(i, 9, "Verified"); Q.cell(i, 10, "公司新聞稿（2023、2024）與各季業績報導（網址見 Sources 頁）；年度值見 Hist 頁說明"); Q.cell(i, 11, "發行公司（立場：自家財報）")
    Q.cell(6, 1, "分部營收合計")
    for L in "BCDEFGH": Q[f"{L}6"] = f"=SUM({L}3:{L}5)"
    Q.cell(7, 1, "合併營收")
    for L, v in zip("BCDEFG", ("=h_rev_23", "=h_rev_24", "=h_rev_25", 5534.836, 5527.241, 6367.124)):
        c = Q[f"{L}7"]; c.value = v
        if not isinstance(v, str): c.font = BLUE
    Q["H7"] = "=SUM(E7:G7)"
    Q.cell(7, 9, "Verified"); Q.cell(7, 10, "資料商損益表；Quartr 第三季摘要（6,367,124 百萬韓元）"); Q.cell(7, 11, "發行公司（立場：自家財報）")
    Q.cell(8, 1, "差額：分部營收合計 − 合併營收（未四捨五入；來自億韓元揭露單位）")
    Q.cell(9, 1, "檢查：分部營收合計 − 合併營收，四捨五入到十億韓元（應為 0）")
    for L in "BCDEFGH":
        Q[f"{L}8"] = f"={L}6-{L}7"; Q[f"{L}9"] = f"=ROUND({L}6-{L}7,0)"
    Q.cell(10, 1, "合併營業利益")
    for L, v in zip("BCDEFG", ("=h_op_23", "=h_op_24", "=h_op_25", 295.319, 245.754, 94.847)):
        c = Q[f"{L}10"]; c.value = v
        if not isinstance(v, str): c.font = BLUE
    Q["H10"] = "=act_9m_opi"
    Q.cell(10, 9, "Verified"); Q.cell(10, 10, "資料商損益表；Quartr 第三季摘要"); Q.cell(10, 11, "發行公司（立場：自家財報）")
    Q.cell(11, 1, "封裝解決方案營業利益")
    for L, v in zip("BCDEFGH", ("未取得", "=h_pkop_24", "=h_pkop_25", "未取得", "未取得", "未取得", "=act_9m_pkop")): Q[f"{L}11"] = v
    Q.cell(11, 9, "Verified"); Q.cell(11, 10, "Digital Daily 2026-06-17；Money Today 2026-11-15（引用季報）"); Q.cell(11, 11, "發行公司（立場：自家財報）")
    Q.cell(12, 1, "光學＋移動解決方案營業利益（合併 − 封裝）")
    for L in "BCDEFGH": Q[f"{L}12"] = f'=IF(ISNUMBER({L}11),{L}10-{L}11,"未取得")'
    Q.cell(12, 9, "Derived")
    Q.cell(13, 1, "合併營業利益率")
    Q.cell(14, 1, "封裝解決方案營業利益率")
    Q.cell(15, 1, "光學＋移動解決方案營業利益率")
    Q.cell(16, 1, "封裝解決方案占合併營收")
    Q.cell(17, 1, "移動解決方案占合併營收")
    for L in "BCDEFGH":
        Q[f"{L}13"] = f"={L}10/{L}7"
        Q[f"{L}14"] = f'=IF(ISNUMBER({L}11),{L}11/{L}4,"未取得")'
        Q[f"{L}15"] = f'=IF(ISNUMBER({L}12),{L}12/({L}3+{L}5),"未取得")'
        Q[f"{L}16"] = f"={L}4/{L}7"; Q[f"{L}17"] = f"={L}5/{L}7"
        for rr_ in range(13, 18): Q[f"{L}{rr_}"].number_format = "0.0%"
    for rr_ in range(13, 18): Q.cell(rr_, 9, "Derived")
    Q.cell(18, 1, "註：2026 年起公司對外使用「封裝解決方案」「移動解決方案」名稱（原基板材料、電裝部品）；FY2023 移動解決方案為 2024 年改編後口徑（含原「其他」），以合併營收殘差代。光學與移動兩分部的個別營業利益未取得（DART 事業報告書未查）")
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：三個官方分部營收（光學之下含機器人與 Robotaxi 相機模組命題子列）→ 標準損益表（K-IFRS 合併）→ 現金流（十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）"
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
            w("chk1", f"=ROUND({cell('c_opl')}+{cell('hum')}-{cell('c_op')},6)")
            w("chk2", f"=ROUND({cell('c_op')}+{cell('c_pk')}+{cell('c_mb')}-{cell('rev')},0)")
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("gr", f"={cell('rev')}/{prev('rev')}-1" if y > 2023 else '="未取得"')
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")" if y > 2023 else '="未取得"')
            w("pkm", f'=IF(ISNUMBER({cell("op_pk")}),{cell("op_pk")}/{cell("c_pk")},"未取得")')
            w("op_np", f'=IF(ISNUMBER({cell("op_pk")}),{cell("op")}-{cell("op_pk")},"未取得")')
            w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            if y <= 2025:
                yy = str(y)[2:]
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("nonop", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("ni", "ni"),
                              ("sh", "sh"), ("da", "da"), ("cx", "cx"), ("c_op", "s_op"), ("c_pk", "s_pk"), ("c_mb", "s_mb"), ("op_pk", "pkop")):
                    w(k, f"=h_{hk}_{yy}")
                w("c_opl", f"={cell('c_op')}"); w("hum", 0); w("rp", 0); w("eps", f"=h_eps_{yy}")
                w("dwc", f"=-h_wc_{yy}")
                continue
            if y == 2026:
                w("c_opl", f"=act_9m_op+q4b_op*(1+gq4_op_{s})"); w("hum", 0); w("rp", 0); w("mkt", f"=mkt_fy26_{s}")
                w("c_pk", f"=act_9m_pk+q4b_pk*(1+gq4_pk_{s})"); w("c_mb", f"=act_9m_mb+q4b_mb*(1+gq4_mb_{s})")
                w("c_op", f"={cell('c_opl')}+{cell('hum')}"); w("rev", f"={cell('c_op')}+{cell('c_pk')}+{cell('c_mb')}")
                w("op", f"=act_9m_opi+q4op_{s}"); w("op_pk", f"=act_9m_pkop+q4b_pk*(1+gq4_pk_{s})*pk_q4m")
                w("opex", "=act_9m_gp-act_9m_opi+opex_q4"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("nonop", "=act_9m_pbt-act_9m_opi+nonop_q4"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"=act_9m_pbt-act_9m_ni+({cell('pbt')}-act_9m_pbt)*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", "=h_dps_25*sh_v/1000")
            else:
                gk = "gnx" if y == 2027 else "glt"
                tail = "*(1+tail_cust)" if y == 2027 else ""
                w("c_opl", f"={prev('c_opl')}*(1+{gk}_op_{s}){tail}")
                w("c_pk", f"={prev('c_pk')}*(1+{gk}_pk_{s})"); w("c_mb", f"={prev('c_mb')}*(1+{gk}_mb_{s})")
                if y <= 2029: mk = f"=mkt_fy26_{s}*(mkt_fy30_{s}/mkt_fy26_{s})^(({y}-2026)/4)"
                elif y == 2030: mk = f"=mkt_fy30_{s}"
                elif y == 2031: mk = f"=mkt_fy30_{s}*(mkt_fy32_{s}/mkt_fy30_{s})^0.5"
                else: mk = f"=mkt_fy32_{s}"
                w("mkt", mk); w("rp", f"=MIN(1,ramp_fy27+(1-ramp_fy27)*({y}-2027)/3)")
                w("hum", f"={cell('mkt')}*shr_{s}*{cell('rp')}*fx_usd/1000")
                w("c_op", f"={cell('c_opl')}+{cell('hum')}"); w("rev", f"={cell('c_op')}+{cell('c_pk')}+{cell('c_mb')}")
                pm = f"pkm_near_{s}" if y == 2027 else (f"(pkm_near_{s}+pkm_long_{s})/2" if y == 2028 else f"pkm_long_{s}")
                w("op_pk", f"={cell('c_pk')}*{pm}")
                w("op", f"={cell('op_pk')}+({cell('c_op')}+{cell('c_mb')})*npm_{s}")
                w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("nonop", "=nonop_run"); w("pbt", f"={cell('op')}+{cell('nonop')}"); w("tax", f"={cell('pbt')}*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'cx_near' if y <= 2028 else 'cx_long'}*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})"); w("div", f"=payout*{prev('ni')}")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
        P.cell(R["c_opl"], 2, "FY2026＝前三季實績＋2025 年第四季 ×(1＋第四季年增)；FY2027 ×(1＋年增)×(1＋尾端事件)；FY2028 起 ×(1＋年增)")
        P.cell(R["hum"], 2, "市場 × 份額 × 爬坡 × 匯率 ÷ 1,000；FY2026 以前已含在既有產品實績內，視為 0")
        P.cell(R["c_op"], 2, "＝既有產品＋命題子列")
        P.cell(R["op"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起＝封裝營收 × 封裝利益率＋（光學＋移動）營收 × 合計利益率")
        P.cell(R["gp"], 2, "FY2027 起＝營業利益＋營業費用（營業費用率 × 營收）；毛利率為推導值，不是輸入")
        P.cell(R["op_pk"], 2, "FY2023 未取得；FY2026＝前三季實績＋第四季營收 × 前三季利益率（只作拆分顯示）")
        P.cell(R["nonop"], 2, "利息、匯兌、資產處分與減損等；歷史＝稅前利益 − 營業利益")
        P.cell(R["dwc"], 2, "歷史為現金流量表營運資金變動（正值＝增加）；FY2026 起＝比率 × 營收增量")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；股票報酬未取得（韓國公司規模小，不另調）")
        for k in ("gr", "gm", "opm", "nim", "nig", "rp", "pkm"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "hum"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億韓元）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（借款與公司債＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(永續成長率上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-06-30；負值＝淨負債）＝現金 − 借款與公司債 − 租賃負債"; D["B10"] = "=cash_v-debt_v-lease_v"; dn("dcf_nc", "DCF!$B$10")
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
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-06-30；負值＝淨負債）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 類債項目（無）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}-B{t+7}"),
                 ("每股價值（評價日，韓元）", f"=MAX(0,B{t+8})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-payout*PL!F{R['eps']}"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}-B{t+7})/sh_v*1000*(1+ke)^t_tgt-payout*PL!F{R['eps']}")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = ("Val — 目標價：DCF（權重見 In 頁，預設一半）＋ Comparable（分部本益比：組裝倍數 × 光學＋移動每股盈餘＋載板倍數 × 封裝每股盈餘， × 情境 FY2028 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。"
               "每股盈餘取 FY2028：目標價是 12 個月後的價格，同業倍數是前瞻一年（原則第 26 條）。淨利依營業利益占比分到兩塊業務（業外與稅按比例分攤）。全公司直接套鏡頭同業中位數（舊做法）與自身歷史倍數只作對照。")
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整；對照：舊做法）：鏡頭與模組同業前瞻 P/E 中位數 × 情境 FY2028 EPS", [f"=pe_med*PL!H{PR[s]['eps']}" for s in SC],
                "取用年度 FY2028（12 個月後的前瞻一年）；不進加權")
    r_epn = vrow("FY2028 每股盈餘：光學＋移動（依營業利益占比分攤）", [f"=PL!H{PR[s]['eps']}*PL!H{PR[s]['op_np']}/PL!H{PR[s]['op']}" for s in SC])
    r_epk = vrow("FY2028 每股盈餘：封裝載板（依營業利益占比分攤）", [f"=PL!H{PR[s]['eps']}*PL!H{PR[s]['op_pk']}/PL!H{PR[s]['op']}" for s in SC])
    r_ca = vrow("Comparable（× 相對倍數係數，進加權）：組裝倍數 × 光學＋移動每股盈餘＋載板倍數 × 封裝每股盈餘", [f"=(pe_asm*{L}{r_epn}+pe_pkg*{L}{r_epk})*rel_k" for L in "BCD"], "分部本益比；係數基準 1.00")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ Comparable 權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    RT = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
    r_tp = one("加權目標價（韓元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權；× 相對倍數係數，進加權）", f"=E{r_ca}")
    r_cmpu = one("Comparable 目標價（情境加權；未調整，舊做法：全公司套鏡頭同業中位數）", f"=E{r_cu}", "不進加權；與上列的差＝相對倍數調整")
    r_cons = one("市場共識目標價（賣方三家平均；第三季財報後，2026-10-28）", "=cons_tp", "只作對照（Interested-party）；財報前資料商 26 位平均見 In 頁 cons_old")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", "=" + RT(f"B{r_up}"))
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（十億韓元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻（改為分部倍數的影響）", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_nb = one("舊做法（全公司套鏡頭同業中位數）時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_cmpu}", "不進加權")
    r_nbu = one("舊做法時的上檔空間", f"=B{r_nb}/px-1")
    r_nbr = one("舊做法時的估值評等", "=" + RT(f"B{r_nbu}"))
    r_na = one("自身歷史口徑（全公司 × 自身五年前瞻 P/E 中位數）時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_cmpu}*pe_hist/pe_med", "下緣讀法；歷史上封裝占比低，未反映載板")
    r_nau = one("自身歷史口徑時的上檔空間", f"=B{r_na}/px-1")
    r_nar = one("自身歷史口徑時的估值評等", "=" + RT(f"B{r_nau}"))
    r_flip = one("改用自身歷史口徑是否翻轉評等", f'=IF(B{r_nar}=B{r_rt},"不翻轉","翻轉：由"&B{r_rt}&"變為"&B{r_nar})')
    r_ce = one("同業比較改用資料商隱含每股盈餘時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_cmpt}*(px/pe_self)/PL!G{PR['B']['eps']}", "資料商前瞻一年每股盈餘（現價 ÷ pe_self，約 36,710 韓元）÷ 情境 B FY2027 EPS 的比例，套到 FY2028；DCF 不動。頁面日 2026-11-24、預估更新日不明，可能未反映第三季後的下修；不進加權")
    r_ceu = one("同業比較改用資料商隱含每股盈餘時的上檔空間", f"=B{r_ce}/px-1")
    r_cer = one("同業比較改用資料商隱含每股盈餘時的估值評等", "=" + RT(f"B{r_ceu}"))
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{r_tp}/PL!H{PR['B']['eps']}", "目標時點的前瞻一年；分母：模型情境 B FY2028 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{PR['B']['eps']}", "分母：模型情境 B FY2026（前三季實績＋第四季假設）")
    r_pe2 = one("現行前瞻 P/E（資料商 NTM，換算至最新收盤）÷ 同業中位數", "=pe_self/pe_med", "只作對照；資料商 NTM EPS 高於本模型 FY2027 EPS")
    r_mul = one("進加權的 Comparable 倍數（分部加總 ÷ 情境 B FY2028 EPS）", f"=C{r_ca}/PL!H{PR['B']['eps']}")
    r_hum = one("實體 AI：機器人與 Robotaxi 相機模組子列占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['hum']}/PL!J{PR['B']['rev']}")
    r_humop = one("實體 AI：子列占 FY2030 營業利益（情境 B；以光學＋移動合計利益率計，作為占估值比重的代理）", f"=PL!J{PR['B']['hum']}*npm_B/PL!J{PR['B']['op']}")
    r_mbs = one("移動解決方案（車用通訊、車燈、自駕感測）占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['c_mb']}/PL!F{PR['B']['rev']}", "車用全部，含非自駕產品；自駕感測單獨金額未揭露")
    r_ops = one("光學解決方案占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['c_op']}/PL!F{PR['B']['rev']}")
    r_pks = one("封裝解決方案占 FY2027 營業利益（情境 B）", f"=PL!G{PR['B']['op_pk']}/PL!G{PR['B']['op']}")
    r_nps = one("光學＋移動解決方案占 FY2027 營業利益（情境 B）", f"=PL!G{PR['B']['op_np']}/PL!G{PR['B']['op']}")
    r_ban = one("橫幅：評等邊界與相對倍數說明", f'="只看折現現金流為 "&TEXT(B{r_dcft},"#,##0")&" 韓元；分部本益比法為 "&TEXT(B{r_cmpt},"#,##0")&" 韓元；若全公司都用自身五年倍數則加權目標價 "&TEXT(B{r_na},"#,##0")&" 韓元（"&B{r_nar}&"）。距最近評等邊界 "&TEXT(B{r_dist},"0.0")&" 個百分點。"')
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_hum, r_humop, r_mbs, r_ops, r_pks, r_nps, r_nau, r_nbu, r_ceu): V[f"B{rr_}"].number_format = "0.0%"
    V[f"B{r_hum}"].number_format = "0.00%"; V[f"B{r_humop}"].number_format = "0.00%"
    for rr_ in (r_dcf, r_cu, r_epn, r_epk, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_cons, r_px, r_na, r_nb, r_ce): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk, hum=r_hum, humop=r_humop,
              mbs=r_mbs, ops=r_ops, pks=r_pks, nps=r_nps, na=r_na, nau=r_nau, nar=r_nar, flip=r_flip, mul=r_mul, ban=r_ban, nb=r_nb, nbu=r_nbu, nbr=r_nbr, epn=r_epn, epk=r_epk, ce=r_ce, ceu=r_ceu, cer=r_cer)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司目標、賣方預估對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或賣方", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 前三季實績＋券商第四季約 6.7 兆", f"=PL!F{B_['rev']}", "=act_9m_op+act_9m_pk+act_9m_mb+cs_q4rev", "券商三家（Interested-party）；本模型第四季由分部年增假設推導"),
          ("FY2026 營業利益 vs 前三季實績＋券商三家第四季平均", f"=PL!F{B_['op']}", "=act_9m_opi+cs_q4op", "Hana 196.6、大信 198.0、DB 168.0"),
          ("FY2027 封裝解決方案營業利益 vs 券商 8 家平均", f"=PL!G{B_['op_pk']}", "=cs_pk27", "賣方平均 331.3（Interested-party）；模型較保守，差額是封裝營收與利益率假設"),
          ("FY2031 封裝解決方案營業利益 vs 公司 2031 年目標", f"=PL!K{B_['op_pk']}", "=gd_pk31", "公司目標 1 兆韓元（Interested-party）；情境 A 見 PL 頁"),
          ("FY2027 EPS（模型 B，韓元）vs 現價 ÷ 資料商前瞻 P/E 隱含的 NTM EPS", f"=PL!G{B_['eps']}", "=px/pe_self", "資料商 NTM EPS 的更新日不明（頁面 2026-11-24，可能未完全反映財報後下修）；口徑不同，只看方向"),
          ("FY2026 配息率（FY2025 每股股利 ÷ EPS）vs 公司政策下限 10%", "=h_dps_25/h_eps_25", 0.10, "公司政策：配息率 10% 以上，2027 年 15%、2030 年 20%（Interested-party）"),
          ("加權目標價 vs 賣方三家平均目標價（韓元）", "=tp", "=cons_tp", "賣方三家（2026-10-28，只作對照）；賣方以較高倍數評價載板與實體 AI 轉型")]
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
    SE.cell(sr + 1, 1, "說明：成長與利益率的情境專屬鍵只列情境 B 的低／高（＝情境 C／A 值）；情境 A／C 以「只看情境」案例呈現。組裝倍數的低／高＝自身五年中位數／舜宇光學；載板倍數的低／高＝南電／三星電機。無區間的鍵不列案例。")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = [("機器人與 Robotaxi 相機模組市場 2026（低／基準／高）", "6", "7.05／16.63／37.31", "百萬美元", "機器人與 Robotaxi（不含既有車用相機）；A＝高、C＝低需求情境", L6 + " 計算!C89、C157、C225", "Derived", "In mkt_fy26_C／_B／_A → PL 命題子列", "一致（照取）"),
           ("機器人與 Robotaxi 相機模組市場 2030（低／基準／高）", "6", "17.81／82.29／286.78", "百萬美元", "同上", L6 + " 計算!G89、G157、G225", "Derived", "In mkt_fy30_*", "一致"),
           ("機器人與 Robotaxi 相機模組市場 2032（低／基準／高）", "6", "29.02／159.62／580.61", "百萬美元", "同上", L6 + " 計算!I89、I157、I225", "Derived", "In mkt_fy32_*", "一致"),
           ("相機模組每台用量（人形／Robotaxi 每車）", "6", "人形 4 顆；Robotaxi 每車 11 顆（區間 8–13）", "顆", "輸入頁", L6 + " 輸入!F98、L98、L76、L120", "Assumed（線 6）", "經線 6 市場進子列；本模型不另設用量", "一致（經線 6）"),
           ("相機模組單價", "6", "25（15–40）", "美元/顆", "線 6 假設", L6 + " 輸入!E150", "Assumed（線 6）", "經線 6 市場；LG Innotek 機器人相機模組單價未取得", "一致（經線 6）"),
           ("全部輕型車相機市場 2026", "6", "6,750（既有需求，線 6 不計入實體 AI 合計）", "百萬美元", "既有車用相機", L6 + " 計算!C158", "Derived", "不進本模型；車用相機在光學解決方案內、其餘車用在移動解決方案，皆以公司實績與成長區間建模", "自設：不以線 6 全車相機市場推導（LG Innotek 車用相機營收與份額未揭露）"),
           ("LiDAR 市場規模 2030（低／基準／高）", "6", "850／2,141／5,021", "百萬美元", "五線歸因", L6 + " 下游取數（LiDAR 市場規模 2030 列）", "Derived", "不進本模型：公司 LiDAR 營收未揭露，含在移動解決方案成長區間內", "未取用（列出供對照）"),
           ("LG Innotek 份額", "6", "未取得", "%", "線 6 份額頁未列 LG Innotek 的機器人相機份額", L6 + " 份額頁", "—", "shr_*（Assumed 3–25%）", "一致（線模型亦未取得）"),
           ("人形出貨量與滲透", "4", "未直接取用", "台", "線 6 相機市場已含人形出貨 × 每台 4 顆", L4 + "（下游取數）", "Derived", "經線 6", "一致（經線 6）；人形約占線 6 相機市場一半（2030 基準，取自公司檔案引用，未逐格複核）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(rec) + 1
    RE.cell(i, 1, "實體 AI 分部比重（多角化公司；第四批補充第 5 點）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "數值", "說明"]); i += 1
    for lab, f, note in (("機器人與 Robotaxi 相機模組子列占 FY2030 合併營收（情境 B）", f"=Val!B{r_hum}", "模型輸出，非獨立證據；公司 2026 年起認列機器人零件營收但未揭露金額"),
                         ("子列占 FY2030 營業利益（情境 B；占估值比重的代理）", f"=Val!B{r_humop}", "本模型不做分部加總估值；以營業利益占比代理占估值比重"),
                         ("移動解決方案（車用通訊、車燈、自駕感測）占 FY2026 合併營收（情境 B）", f"=Val!B{r_mbs}", "車用全部；其中自駕感測（相機、LiDAR、雷達）金額未揭露，車用相機另列在光學解決方案內"),
                         ("光學解決方案占 FY2026 合併營收（情境 B）", f"=Val!B{r_ops}", "手機相機模組為主；評等主要由本分部（與移動合計）的營業利益率決定"),
                         ("封裝解決方案占 FY2027 營業利益（情境 B）", f"=Val!B{r_pks}", "非實體 AI；利益率最高，是第二個決定評等的分部")):
        RE.cell(i, 1, lab); RE.cell(i, 2, f).number_format = "0.00%"; RE.cell(i, 3, note); i += 1
    RE.cell(i, 1, "結論：實體 AI 相關營收占合併營收不到一成（嚴格定義的機器人與 Robotaxi 相機模組遠低於 1%）；評等主要由光學解決方案（手機相機模組）的營業利益率與封裝解決方案的成長決定，不由實體 AI 決定。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("單一客戶約占合併營收近八成（公司檔案引 2026 半年報；媒體推定為美系手機品牌）", "部分（尾端事件案例：光學既有營收一次性減兩成）", "基準不含轉單；列為尾端敏感度", "事業報告書主要客戶占比、客戶新機相機規格與供應商分配"),
             ("韓元兌美元匯率：營收以美元計價為主，原料採購與出貨有時間差（第三季營業利益因此年減五成）", "部分（分部年增與利益率的情境區間）", "未建逐季匯率模型；匯率對利益率的彈性沒有公開數字", "韓元兌美元月均值、季度毛利率"),
             ("封裝解決方案高階 FC-BGA 良率、客戶認證與越南新廠（約 1 兆韓元）稼動", "是（封裝年增與利益率情境）", "公司目標 2031 年營業利益 1 兆韓元為 Interested-party", "封裝分部營業利益率、稼動率、伺服器用產品量產時點"),
             ("資產減損（FY2025 157.9、FY2024 36.8）反覆發生", "部分（業外收支淨額區間）", "性質與資產別未取得", "第四季減損金額"),
             ("移動解決方案利益率接近 0（記憶體與玻纖布漲價、需求偏弱）", "部分（併入光學＋移動合計利益率）", "分部個別營業利益未取得", "事業報告書分部損益"),
             ("實體 AI（機器人、自駕感測）營收規模與時點", "是（命題子列，份額區間）", "公司未揭露金額；結論不靠它", "機器人零件營收揭露、人形客戶量產公告"),
             ("最大股東持股約四成、集團內交易", "否", "無法量化", "關係人交易附註"),
             ("資產負債表為 2026-06-30（第三季底未取得）", "否", "評價日淨負債可能與 6 月底不同；以下半年自由現金流（Stub）調整", "第三季報告書")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([INV, MTD, TFN, SAI, SAB, SAC, SAF, PR23, PR24, N25, NQ1, NQ2, NQ3, QTR, FN, MTP, DD, VUP, PRN, YCL, KTB, L6 + "（計算、下游取數、份額、輸入頁）", L4 + "（下游取數；經線 6）",
                            SUN + "（In 頁同業資料商倍數與 β）", "physical_ai/sunny/README.md（情境 B FY2027 EPS）", OMN + "（情境 B FY2027 EPS）", "physical_ai/map/profiles/011070.md（公司檔案；背景）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"LG Innotek（011070.KS）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026 年 12 月 24 日（財報為 2026 年第三季業績，10 月 27 日公告；資產負債表 6 月 30 日）；成品日 2026 年 12 月 25 日；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：LG Innotek 的股價由手機相機模組（光學解決方案，占營收八成以上、單一客戶）的薄利能否穩住，以及封裝解決方案（半導體載板）能否成為第二個獲利來源決定；機器人與 Robotaxi 相機模組（線 6）與自駕感測目前規模小，是選擇權而非承重項"
    RD["A4"] = (f'="在光學＋移動合計營業利益率 "&TEXT(npm_B,"0.0%")&"、封裝營業利益率 FY2027 "&TEXT(pkm_near_B,"0.0%")&"（FY2029 起 "&TEXT(pkm_long_B,"0%")&"）、FY2027 光學營收年增 "&TEXT(gnx_op_B,"+0%;-0%")&"、Comparable 倍數 "&TEXT(Val!B{r_mul},"0.0")&" 倍（分部加總：組裝 "&TEXT(pe_asm,"0.0")&" 倍、載板 "&TEXT(pe_pkg,"0.0")&" 倍 × FY2028 每股盈餘）的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。全公司都用自身五年倍數（"&TEXT(pe_hist,"0.0")&" 倍）時加權目標價 "&TEXT(Val!B{r_na},"#,##0")&" 韓元（"&TEXT(Val!B{r_nau},"+0.0%;-0.0%")&"，"&Val!B{r_nar}&"）："&Val!B{r_flip}'
    RD["A6"] = "失效條件（可觀察）：光學＋移動合計營業利益率連續兩季低於 2% 或高於 4%；封裝解決方案營業利益率 FY2027 低於 9% 或高於 15%；單一客戶占比明顯下降或轉單；韓元兌美元回到 1,450 以上（利益率假設偏保守）"
    RD["A7"] = "範圍：只讀線 6（相機模組市場）與線 4（經線 6）；不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。實體 AI 相關營收占比低（多角化公司），照建整家模型。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="命題回覆：問：手機相機模組的薄利與封裝成長能否支持高於現價的目標價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"#,##0")&" 韓元，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍，高於公司自身五年前瞻本益比中位數 "&TEXT(pe_hist,"0.0")&" 倍；分部加總後採用 "&TEXT(Val!B{r_mul},"0.0")&" 倍 FY2028 每股盈餘；加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元，"&Val!B{r_rt}&"。問：實體 AI 有多重要？答：情境 B FY2030 機器人與 Robotaxi 相機模組子列只占合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"；移動解決方案（車用全部）占 FY2026 營收 "&TEXT(Val!B{r_mbs},"0.0%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="實體 AI 比重（多角化公司）：機器人與 Robotaxi 相機模組子列占 FY2030 合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"、占營業利益 "&TEXT(Val!B{r_humop},"0.00%")&"（占估值比重的代理）；移動解決方案（車用通訊、車燈、自駕感測）占 FY2026 營收 "&TEXT(Val!B{r_mbs},"0.0%")&"。評等主要由光學解決方案（占營收 "&TEXT(Val!B{r_ops},"0%")&"）與封裝解決方案（占 FY2027 營業利益 "&TEXT(Val!B{r_pks},"0%")&"）決定。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_lg_innotek")
    os.makedirs(d, exist_ok=True)
    return "file://" + d


def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 20):
        chunk = srcs[i:i + 20]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_lg_innotek"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]


def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value, nb=V[f"B{VR['nb']}"].value, na=V[f"B{VR['na']}"].value, ce=V[f"B{VR['ce']}"].value)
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
    d = tempfile.mkdtemp(prefix="lgi_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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


BETA_B = statistics.median([0.67 * 2.63 + 0.33, 0.67 * statistics.median([1.22, 1.16, 1.04]) + 0.33])
PE_SUN = 58.5 / (4.0631 * 7.8426 / 6.6665); PE_LAR = 19.9 * 3670 / 3980; PE_GYC = 16.8 * 648 / 734
PE_MED = statistics.median([PE_SUN, PE_LAR, PE_GYC]); PE_HIST = statistics.median([10.78, 5.71, 6.69, 6.17, 10.83])
FXB = {"beta": BETA_B, "pe_med": PE_MED, "pe_hist": PE_HIST, "rel_k": 1.0}
FXLO = {"beta": BETA_B - 0.3}      # 倍數的低／高用 In 頁公式，隨最新收盤變動
FXHI = {"beta": BETA_B + 0.3}
FTXT = {"=pe_hist": "自身五年中位數", "=pe_sun": "舜宇光學的倍數", "=pe_nyp": "南電的倍數", "=pe_sem": "三星電機的倍數"}
SEGW = {"op": "光學", "pk": "封裝", "mb": "移動"}
CASES = ([(f"{fam}_{k}_B", f"{SEGW[k]}營收年增 {yl}（B）") for fam, yl in (("gq4", "2026 年第四季"), ("gnx", "FY2027"), ("glt", "FY2028–32")) for k, _ in SEGS] +
         [("q4op_B", "2026 年第四季營業利益（B）"), ("tail_cust", "尾端事件：主要客戶轉單（光學既有營收）"),
          ("shr_B", "機器人與 Robotaxi 相機模組份額（B）"), ("ramp_fy27", "子列爬坡 FY2027"), ("fx_usd", "韓元兌美元（子列換算）"),
          ("pkm_near_B", "封裝營業利益率 FY2027（B）"), ("pkm_long_B", "封裝營業利益率 FY2029 起（B）"), ("npm_B", "光學＋移動合計營業利益率（B）"),
          ("nonop_q4", "2026 年第四季業外收支"), ("nonop_run", "業外收支淨額 FY2027 起"), ("tax_w", "有效稅率"),
          ("da_fy26", "折舊攤銷 FY2026"), ("capex_fy26", "資本支出 FY2026"), ("fc_da", "折舊 ÷ 營收"), ("cx_near", "資本支出 ÷ 營收 FY2027–28"), ("cx_long", "資本支出 ÷ 營收 FY2029 起"),
          ("fc_wc", "營運資金 ÷ 營收增量"), ("payout", "股利支付率"),
          ("crp", "國家風險溢酬"), ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"),
          ("rel_k", "相對倍數係數"), ("pe_pkg", "載板本益比"), ("pe_asm", "組裝本益比（光學＋移動）")])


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
            ov = {k: v}
            if k == "pe_med": ov["rel_k"] = FXB["rel_k"]          # 只動同業中位數，相對倍數係數維持基準值
            if k == "pe_hist": ov = {"pe_hist": v}                 # 自身歷史倍數變動 → 相對倍數係數隨公式變動
            tag = f"{k}_{side}"; jobs.append((tag, ov)); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), (f"{k}＝{v:.4g}" if not isinstance(v, str) else FTXT[v]), k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base); px0 = base["tp"] / (1 + base["up"])      # 現價＝換價後的最新收盤
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    w2 = run_cases([("wacc2", {"wacc_adj": 0.02})])["wacc2"]
    cases.append(dict(drv="WACC 加 2 個百分點", set="wacc_adj＝+0.02", key="wacc_adj", **{k: w2[k] for k in ("tp", "dcf", "cmp", "up", "rt")}))
    for t_, nm in (("nb", "全公司套鏡頭同業中位數（舊做法）"), ("na", "全公司套自身五年倍數"), ("ce", "同業比較改用資料商隱含每股盈餘（約 36,710 韓元）")):
        u_ = base[t_] / px0 - 1
        cases.append(dict(drv=nm, set="Val 頁對照列", key={"nb": "pe_med", "na": "pe_hist", "ce": "pe_self"}[t_], tp=base[t_], dcf=base["dcf"], cmp=2 * base[t_] - base["dcf"], up=u_, rt=rating(u_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("npm_B", in_val("npm_B", "base"), -0.01, 0.11, "情境 B 光學＋移動合計營業利益率 FY2027 起（其他不變，整本重算；情境 A／C 不動）"),
                                    ("pkm_long_B", in_val("pkm_long_B", "base"), 0.0, 0.60, "情境 B 封裝營業利益率 FY2029 起（其他不變；情境 A／C 不動）"),
                                    ("rel_k", FXB["rel_k"], 0.0, 3.0, "相對倍數係數（Comparable；DCF 不受影響；1.00＝分部倍數不調整）")):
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
    tmp = tempfile.mkdtemp(prefix="lgif_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"lg_innotek-{VER}-{fingerprint()}"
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
    import re
    names = list(openpyxl.load_workbook(X).defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    scan = f"具名儲存格 {len(names)} 個，命中「像儲存格位址」或「R／C 接數字開頭」規則 {len(bad)} 個" + (f"：{bad}" if bad else "")
    print(scan)
    segs = [("Optics Solution", "光學解決方案營收", 14532.6), ("Package Solution", "封裝解決方案營收", 1417.3), ("Mobility Solution", "移動解決方案營收", 1479.1)]
    json.dump(dict(company="lg_innotek", ticker="011070.KS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年前三季", value=v, unit="十億韓元", source="公司各季業績公告（媒體轉述）：" + NQ1 + "；" + NQ2 + "；" + NQ3) for n, l, v in segs],
                   sublines=[dict(parent="Optics Solution", labels=["光學：既有產品（手機與車用相機模組等）", "光學：機器人與 Robotaxi 相機模組（命題子列；線 6 市場 × 份額）"])],
                   check_labels=["檢查：光學兩子列合計 − 光學解決方案營收（應為 0）", "檢查：分部合計 − 合併營收，四捨五入到十億韓元（應為 0）"],
                   note="官方報告分部為光學解決方案、封裝解決方案（原基板材料）、移動解決方案（原電裝部品）三類。PL 營收列直接用三分部；光學之下分「既有產品」與「機器人與 Robotaxi 相機模組」命題子列（線 6 市場 × 份額，FY2026 以前為 0），子列合計等於光學解決方案。歷史分部值以億韓元揭露，分部合計與合併營收的差在四捨五入範圍內（Q 頁列出未四捨五入差額）。"),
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
    for cmd in (["physical_ai/lg_innotek/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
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
    write_readme(X, VR, PR, DR, bid, sens, revs, results, scan)


def write_readme(path, VR, PR, DR, bid, sens, revs, results, scan):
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
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['cu'])))} | {f0(g(chr(66+i)+str(VR['ca'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    case = lambda key, suf: next(c for c in sens['cases'] if c['key'] == key and (suf is None or c['drv'].endswith(suf)))
    cC = case("w_C", None); cA = case("w_A", None); cK = case("rel_k", "（低）"); cN = case("npm_B", "（低）"); cNh = case("npm_B", "（高）")
    tvs = D[f"B{DR['B']['tvs']}"].value
    rob_txt = '樂觀與保守情境的評等方向相反，基準評等對光學利益率與載板倍數敏感。'
    YS = range(2023, 2033)
    chk = "\n".join(f"- `{n}`：{m}" for n, m in results)
    txt = f"""# physical_ai/lg_innotek — LG Innotek（011070.KS）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

**Comparable 口徑（v0.2）：** 改為分部本益比：組裝業務（光學＋移動）{inv('pe_asm'):.1f} 倍、載板業務 {inv('pe_pkg'):.1f} 倍，乘 FY2028 每股盈餘。舊做法（全公司套鏡頭同業中位數 {inv('pe_med'):.1f} 倍）加權目標價 {f0(g(f"B{VR['nb']}"))} 韓元（{pc(g(f"B{VR['nbu']}"))}，{g(f"B{VR['nbr']}")}）；全公司套自身五年倍數 {f0(g(f"B{VR['na']}"))} 韓元（{pc(g(f"B{VR['nau']}"))}，{g(f"B{VR['nar']}")}）。

韓國交易所上市；報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。本 README 的數字由 `build_lg_innotek.py` 從重算後的成品讀出產生，不手寫。本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`）。

**多角化公司：** {RD['A9'].value.replace('實體 AI 比重（多角化公司）：', '')}

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** 歷史財務來自資料商轉載的法定財報（營收與營業利益與公司新聞稿一致），DART 事業報告書原文未逐項核對；資產負債表為 2026-06-30（第三季底未取得）；光學與移動兩分部的個別營業利益未取得，故合併為一個利益率；FY2025 光學與移動的全年分部營收為推導值（公司全年分部值未取得）；沒有出貨量與均價拆分、沒有逐季匯率模型（匯率對利益率的彈性沒有公開數字）；機器人零件營收金額、客戶數與份額公司未揭露，用區間；組裝同業只有舜宇一家（高偉電子倍數未取得；丘鈦的資料商前瞻倍數 4.83 倍見舜宇 v0.2 模型 In 頁，規模與毛利率更低、不隨每週換價，未納入，納入會使組裝倍數更低），載板同業的共識每股盈餘為 10 月頁面值；潛在稀釋證券、單一客戶占比原文未核對。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**讀法：** 現價 {f0(px)} 韓元為模型情境 B FY2026 EPS 的 {g(f"B{VR['pe0']}"):.1f} 倍、FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍；公司自身 FY2021–25 年底前瞻 P/E 中位數 {inv('pe_hist'):.1f} 倍（區間 5.7–10.8，2026-09-10 高點附近 14.3 倍），鏡頭與模組同業 3 家中位數 {inv('pe_med'):.1f} 倍（對照）。DCF（WACC／ke／g／RONIC＝{g(f"B{VR['wk']}")}）單獨為 {f0(dcf)} 韓元（{pc(dcf/px-1)}）。結論主要建立在 Assumed 的分部利益率與成長、兩塊業務的倍數（組裝倍數是判斷）上；機器人與 Robotaxi 相機模組子列（情境 B FY2030 占營收 {g(f"B{VR['hum']}")*100:.2f}%）不是承重項。

**證據邊界：** (1) 倍數：全公司套自身五年中位數（{inv('pe_hist'):.2f} 倍）時加權目標價 {f0(g(f"B{VR['na']}"))} 韓元（{pc(g(f"B{VR['nau']}"))}，{g(f"B{VR['nar']}")}）；全公司套鏡頭同業中位數時 {f0(g(f"B{VR['nb']}"))}（{pc(g(f"B{VR['nbu']}"))}，{g(f"B{VR['nbr']}")}）；同業比較改用資料商隱含每股盈餘（約 {f0(px/inv('pe_self'))} 韓元）時 {f0(g(f"B{VR['ce']}"))}（{pc(g(f"B{VR['ceu']}"))}，{g(f"B{VR['cer']}")}），未採用，因為該預估可能還沒反映第三季後的下修；賣方第三季財報後三家平均目標價 {f0(inv('cons_tp'))} 韓元，遠高於本模型，差異主要在倍數（賣方以較高倍數評價載板與實體 AI）與 FY2027 獲利。(2) 光學＋移動合計營業利益率：{inv('npm_B')*100:.1f}% 取 {inv('npm_C')*100:.1f}%／{inv('npm_A')*100:.1f}% 時加權目標價 {f0(cN['tp'])}（{cN['rt']}）／{f0(cNh['tp'])}（{cNh['rt']}）。(3) 只看情境 C：{f0(cC['tp'])} 韓元（{pc(cC['tp']/px-1)}，{cC['rt']}）；只看情境 A：{f0(cA['tp'])} 韓元（{pc(cA['tp']/px-1)}，{cA['rt']}）。(4) 情境 B 終值占 EV {tvs*100:.0f}%。{rob_txt}

## 估值（評價日 2026-12-31；目標時點約 12 個月；韓元）
| 情境 | DCF（推到 12 個月後） | Comparable 對照（舊做法：鏡頭同業 P/E × FY2028 EPS） | Comparable（分部本益比，進加權） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，十億韓元） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 韓元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(px)}（{I["E"+str([r for r in range(1,I.max_row+1) if I["A"+str(r)].value=="px_date"][0])].value:%Y-%m-%d} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF 50%＋Comparable 50%。Comparable＝組裝倍數 {inv('pe_asm'):.2f}（舜宇 {inv('pe_sun'):.2f} 與自身五年中位數 {inv('pe_hist'):.2f} 平均）× 光學＋移動 FY2028 每股盈餘＋載板倍數 {inv('pe_pkg'):.2f}（六家中位數）× 封裝 FY2028 每股盈餘，等於全公司 {g(f"B{VR['mul']}"):.2f} 倍。**Comparable 取用年度：FY2028**（目標價是 12 個月後的價格，同業倍數是前瞻一年；原則第 26 條）。
- 同業倍數口徑：舜宇光學＝最新收盤 ÷ 舜宇模型（`physical_ai/sunny/README.md`）情境 B FY2027 EPS 4.06 人民幣（換算港元）＝{inv('pe_sun'):.1f} 倍；大立光 {inv('pe_lar'):.1f} 倍、玉晶光 {inv('pe_gyc'):.1f} 倍為資料商 NTM（沿用舜宇模型 In 頁所引 2026-11-24 頁面值，換算到最新收盤），v0.2 起只作對照。豪威（{inv('pe_omn'):.1f} 倍，豪威模型 FY2027 EPS）只作對照。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2028 EPS）{g(f"B{VR['pe']}"):.1f} 倍。DCF 以 RONIC＝WACC（新投資無超額報酬）；單一客戶與薄利的折價反映在組裝倍數。

## 營收與標準損益（情境 B，十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 光學解決方案 | {yr('B','c_op')} |
| 　其中機器人與 Robotaxi 相機模組（命題子列） | {yr('B','hum')} |
| 封裝解決方案 | {yr('B','c_pk')} |
| 移動解決方案 | {yr('B','c_mb')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 　其中封裝解決方案 | {yr('B','op_pk')} |
| 稅後淨利 | {yr('B','ni')} |
| EPS（韓元） | {yr('B','eps','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |

- FY2027 起營業利益＝封裝營收 × 封裝利益率＋（光學＋移動）營收 × 合計利益率；毛利＝營業利益＋營業費用（營業費用率 × 營收），毛利率是推導值。
- FY2023 移動解決方案為 2024 年改編後口徑（以合併營收殘差代）；FY2023 封裝營業利益未取得。FY2023–25 的 FCFF 列為空（歷史現金流見 Hist 頁）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 分部營收年增（情境 A／B／C；韓元口徑）：2026 年第四季 光學 −8%／−14%／−20%、封裝 +5%／−2%／−8%、移動 +7%／+3%／−2%；FY2027 光學 +3%／−5%／−12%、封裝 +22%／+14%／+4%、移動 +9%／+4%／−2%；FY2028–32 每年 光學 +4%／+1%／−3%、封裝 +22%／+15%／+5%、移動 +9%／+5%／0%。全部 Assumed。
- 利益率（A／B／C）：光學＋移動合計 4%／3%／2%（FY2024 3.2%、FY2025 2.7%、2026 前三季 3.1%）；封裝 FY2027 15%／12.5%／9%、FY2029 起 20%／16%／9%（FY2025 7.5%、2026 前三季 9.6%）。2026 年第四季營業利益 240／190／150（券商三家 168–198）。
- 子列：線 6 相機模組市場（C／B／A＝低／基準／高）× 份額 3%／10%／25% × 爬坡 × {inv('fx_usd'):,.2f} 韓元／美元。
- 現金流：折舊 ÷ 營收 4.8%、資本支出 ÷ 營收 FY2027–28 7.0%、FY2029 起 5.5%（FY2027–30 合計約 6 兆韓元＝平常約 3 兆＋載板投資約 3 兆）、營運資金 ÷ 營收增量 15%、稅率 21%、業外每年 −110、配息率 15%。
- 折現：rf {inv('rf')*100:.2f}%、β {inv('beta'):.3f}、ERP 5%、CRP 0.6%、g＝MIN(3%, rf)、RONIC＝WACC。股數 {inv('sh_v'):,.2f} 百萬股；淨負債 {-D['B10'].value:,.0f} 十億韓元（2026-06-30）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 光學＋移動合計營業利益率（npm） | 每季合併營業利益 − 封裝營業利益（季報分部損益）；2026 年第四季業績（約 2027-01 下旬） |
| 封裝營收年增與利益率（gnx_pk、glt_pk、pkm_near、pkm_long） | 封裝分部營收、營業利益率、稼動率；越南新廠 2027 年 5 月完工與伺服器用 FC-BGA 量產時點 |
| 光學營收年增（gq4_op、gnx_op） | 2026 年第四季與 2027 年各季光學營收；韓元兌美元月均值 |
| 組裝與載板倍數（pe_asm、pe_pkg） | 舜宇光學、三星電機與台日載板廠前瞻 P/E；LG Innotek 自身前瞻 P/E；單一客戶占比 |
| 機器人與 Robotaxi 相機模組份額（shr） | 公司是否揭露機器人零件營收；人形客戶量產公告 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。重判觸發：2026 年第四季業績、2026 年事業報告書（分部損益、主要客戶占比）、同業倍數明顯變動。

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
- 線 6：機器人與 Robotaxi 相機模組市場 2026／2030／2032 低／基準／高（計算!C/G/I 的 89、157、225 列）→ mkt_fy26／mkt_fy30／mkt_fy32 的情境 C／B／A，照取（「下游取數」頁無相機模組列，故讀「計算」頁）。份額線模型未取得；每台用量與單價為線 6 假設，經線 6 市場進子列，本模型不另設。
- 與線模型不一致（自設）：線 6 的「全部輕型車相機 2026 約 6,750 百萬美元」與 LiDAR 市場不進本模型（LG Innotek 車用相機、LiDAR 營收與份額未揭露），車用相關營收以公司分部實績與成長區間建模。
- 線 4（人形）未直接取用：人形相機需求已含在線 6 相機市場。

## 限制與未取得資料
- 未找到：光學與移動分部個別營業利益、FY2025 全年分部營收原文、第三季底資產負債表與現金流、機器人零件營收金額、車用相機與 LiDAR 營收、主要客戶占比原文、潛在稀釋、同業歷史前瞻 P/E、丘鈦與高偉電子倍數、3 兆韓元投資的逐年支出。
- 資料商統計頁與預估頁在讀取時仍是 2026-09-10 的頁面（價 557,000 韓元、26 位平均目標價 1,099,615 韓元、FY2026 EPS 共識 38,955）：屬第三季財報前，只作歷史對照，不進模型。
- 股價自 2026-09-10 的 557,000 跌到 2026-11-20 的 267,500（−52%）：10-27 第三季營業利益低於市場預估五成（券商下修目標價），加上 11 月全球科技股下跌；收盤檔數字與媒體報導的 10-27 收盤 374,500 走勢相符，判斷不是資料錯誤，但 11 月單月跌幅的個別原因未逐項查核。
- rf 為 2026-11-23 值；CRP 未回 Damodaran 原文核對（Assumed，給區間）。DCF 為本模型自寫，公式與 `docs/plan/個股DCF標準規格.md` 相同。

## 核對結果（建置時自動執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{scan}

## 檔案
- `build_lg_innotek.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，並跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（12 月 25 日修正紀錄）：(1) Comparable 由 FY2027 改為 FY2028 每股盈餘；(2) 由全公司套鏡頭同業中位數改為組裝與載板分部本益比，單一客戶折價放進組裝倍數；(3) 補 12 月 15 日約 3 兆韓元載板投資：資本支出、折舊、封裝 FY2028 起成長一起上調；(4) 敏感度的倍數低／高案改隨最新收盤變動，新增「WACC 加 2 個百分點」；(5) 六家載板同業的股價全部跟著每週換價，更新到 12 月 23 日收盤；(6) 新增「同業比較改用資料商隱含每股盈餘」的對照（會變成買進，未採用）。修正前（同以 12 月 23 日收盤計）：加權目標價 388,155 韓元、中立。
- v0.2（補修，12 月 25 日）：機器人與 Robotaxi 相機市場改讀線 6 v0.2；豪威每股盈餘（只作對照）改讀豪威 v0.2。改讀前的加權目標價 368,222 韓元。
- v0.2（補修二，12 月 25 日）：舜宇每股盈餘改讀舜宇 v0.2 模型（情境 B FY2027 4.24→4.06 人民幣），組裝倍數 9.9→{inv('pe_asm'):.1f} 倍；改讀前的加權目標價 368,171 韓元。
- v0.1（11 月 29 日）：初版；鏡頭與模組同業前瞻 P/E 中位數 × FY2027 每股盈餘；當時收盤 267,500 韓元、買進。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--finish":     # 只重建成品與展示層（沿用既有 sens.json 與反解）
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        finish(sens, sens["revs"])
    else:
        main()
