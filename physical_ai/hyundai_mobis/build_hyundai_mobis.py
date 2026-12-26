# Hyundai Mobis 現代摩比斯（012330.KS）個股模型 v0.2 — AI實體應用 Project（線 1b 智慧車：線控底盤；線 6 共用零組件／線 4 人形：人形致動器）
# 用法：python3 physical_ai/hyundai_mobis/build_hyundai_mobis.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json、html.json 與 HTML，並跑全部核對
#       python3 physical_ai/hyundai_mobis/build_hyundai_mobis.py --finish   → 沿用既有 sens.json，只重建成品與展示層
# 會計年度＝曆年（12 月決算，K-IFRS 合併）。金額：十億韓元；股數：百萬股；EPS 與股價：韓元。
# 官方分部：模組及核心零件、A/S（售後零件）。模組及核心零件之下的三條產品線（電動化、零件製造、模組組裝）本輪未取得分項金額，以單列建模。實體 AI 相關營收占比低，照建整家模型。
# 結構：README、In、Hist、Q（官方分部對帳）、PL（三情境：分部營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 不讀 Siliconomics／Tokenomics／Wattonomics（實體 AI 線）。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, re, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261224"
NAME = f"{DATE}_Hyundai Mobis個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
SAI = "stockanalysis.com Hyundai Mobis 損益表（資料商轉載 K-IFRS 合併財報；年度與季度；TTM 至 2026-06-30；讀取日 2026-11-29）https://stockanalysis.com/quote/krx/012330/financials/income-statement/"
SAB = "stockanalysis.com Hyundai Mobis 資產負債表（資料商；最新一期 2026-06-30）https://stockanalysis.com/quote/krx/012330/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com Hyundai Mobis 現金流量表（資料商；年度；TTM 至 2026-06-30）https://stockanalysis.com/quote/krx/012330/financials/cash-flow-statement/"
SAR = "stockanalysis.com Hyundai Mobis 比率頁（資料商；現行欄為 2026-10-12、收盤 348,500 韓元；第三季財報前）https://stockanalysis.com/quote/krx/012330/financials/ratios/"
BW1 = "BizWatch〔2026-04-24〕2026 年第一季業績與分部（轉述公司公告）https://news.bizwatch.co.kr/article/industry/2026/04/24/0014"
ST1 = "Smart Today〔2026-04-24〕2026 年第一季業績（含稅前利益；轉述公司公告）https://www.smarttoday.co.kr/ko-kr/articles/106904"
NQ2 = "Newsis〔2026-07-24〕2026 年第二季業績（轉述公司公告；A/S 利益率 27.3%、中期股利、庫藏股）https://www.newsis.com/view/NISX20260724_0003721900"
BW3 = "BizWatch〔2026-10-30〕2026 年第三季業績與分部（轉述公司公告；含第二季模組及核心零件營業利益、非集團客戶接單）https://news.bizwatch.co.kr/article/industry/2026/10/30/0016/"
SE3 = "Sateconomy〔2026-10-30〕2026 年第三季業績（含稅前利益與前三季累計；轉述公司公告）https://sateconomy.co.kr/news/view/1065623700626793"
KH3 = "京鄉新聞〔2026-10-30〕2026 年第三季業績（淨利年減原因：現代汽車獲利走弱與韓元升值的匯兌損失）https://khan.co.kr/article/202610301029001"
HE3 = "Herald Business〔2026-10-30〕2026 年第三季業績與機器人致動器計畫（每台 Atlas 31 個致動器、美國廠年產 35 萬個、2028 年供應目標）https://biz.heraldcorp.com/article/10925196"
BP25 = "Business Post〔2026-01-28〕2025 年全年與第四季業績、第四季分部營收（轉述公司公告）https://www.businesspost.co.kr/BP?command=article_view&num=428289"
BL25 = "Bloter〔2026-01-28〕2025 年全年分部營收與營業利益（轉述公司公告）、機器人事業 https://www.bloter.net/news/articleView.html?idxno=652948"
BW25 = "BizWatch〔2026-01-28〕2025 年全年業績、股利與庫藏股註銷（轉述公司公告）https://news.bizwatch.co.kr/article/industry/2026/01/28/0039"
DS24 = "Dealsite〔2025-02-25〕2024 年分部營業利益（模組及核心零件虧損 425 億、A/S 3 兆 1,160 億韓元，年增 31.4%）、2027 年合併營業利益率目標最高 6% https://dealsite.co.kr/articles/137089"
IN24 = "iNews24〔2026-10-10〕FnGuide 平均目標價 706,667 韓元、第三季預估、匯率敏感度（美元兌韓元每 10 韓元影響年營業利益約 320 億韓元）、持有現代汽車 22.36% https://www.inews24.com/view/zp/2013274"
HMS = "現代汽車公司網站股東結構頁（2025-12-31：現代摩比斯持有普通股 45,782,023 股；已發行普通股 204,757,766 股）https://www.hyundai.com/worldwide/en/company/ir/corporate-information/bod/shareholders"
QT1 = "Quartr Hyundai Mobis Q1 2026 業績摘要（資料商；股東回饋政策 TSR 30% 以上）https://quartr.com/events/hyundai-mobis-co-ltd-012330-q1-2026_FRbUe7wH"
SED = "Seoul Economic Daily（2026-12-21）https://en.sedaily.com/business/2026/12/21/hyundai-mobis-pays-16-trillion-won-to-exit-a-600-billion"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
KTB = "Trading Economics 南韓 10 年期公債殖利率頁（2026-11-23 新聞約 3.83%；頁面未列 2026-11-20 值；沿用 physical_ai/lg_innotek 模型同一出處，本模型未重新讀取）https://tradingeconomics.com/south-korea/government-bond-yield"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
SS = "賣方券商（立場：多為買進評等，傾向樂觀）"
OWN = "本專案模型（立場：自建模型，基準情境）"
L1 = "physical_ai/lines/smart_car/dist/20261116_智慧車單位經濟_v0.1.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx"
L6 = "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx"
NXT = "physical_ai/nexteer/README.md"; NXB = "physical_ai/nexteer/build_nexteer.py"
BTH = "physical_ai/bethel/README.md"; TUO = "physical_ai/tuopu/README.md"

# ---------------- 線模型讀值（建置時直接讀成品，寫入 In 頁並註明儲存格） ----------------
_l4 = openpyxl.load_workbook(os.path.join(ROOT, L4), data_only=True)["下游取數"]
_L4R = {_l4.cell(r, 1).value: r for r in range(1, _l4.max_row + 1) if isinstance(_l4.cell(r, 1).value, str)}
SCOL = {"A": "E", "B": "D", "C": "C"}     # 線 4 欄位：C＝低、D＝基準、E＝高；本模型 A＝高出貨、C＝低出貨
def l4(code, s): return _l4[f"{SCOL[s]}{_L4R[code]}"].value
def l4ref(code, s): return f"下游取數!{SCOL[s]}{_L4R[code]}"

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEGS = [("md", "模組及核心零件"), ("as", "A/S")]
SEGN = dict(SEGS)

# ======== 2026 年各季公告值（十億韓元）：Q1、Q2、Q3 ========
QREV = (15560.5, 16324.7, 15723.3)                 # 合併營收
QOP = (802.6, 975.2, 914.1)                        # 合併營業利益
QASOP = (923.9, "=F9-21.8", 880.7)                 # A/S 營業利益；Q2＝合併 − 模組及核心零件 21.8（Q 頁 F9＝第二季合併營業利益）
QSEG = {"md": (12041.5, "=F6-F4", 12273.9),         # 模組及核心零件營收；Q2＝合併 − A/S
        "as": (3519.0, "=F10/0.273", 3449.4)}       # A/S 營收；Q2＝A/S 營業利益 ÷ 公告利益率 27.3%
Q2AS = (975.2 - 21.8) / 0.273; Q2MD = 16324.7 - Q2AS
Q9 = {"md": 12041.5 + Q2MD + 12273.9, "as": 3519.0 + Q2AS + 3449.4}
Q4B = {"md": 12044.4, "as": 3353.6}                # 2025 年第四季分部營收
PBT9 = (1291.8, 16324.696 * 0.083, 920.0)          # 稅前利益 Q1、Q2（＝營收 × 資料商稅前利益率 8.30%）、Q3
NI9 = (883.1, 1060.2, 598.4)                       # 稅後淨利

sec("A. FY2026 前三季實績與 2025 年第四季基期（十億韓元）")
inp("act_9m_md", "營收 FY2026 前三季：模組及核心零件", "十億韓元", None, "=12041.5+(16324.7-(975.2-21.8)/0.273)+12273.9", None, "Derived",
    f"第一季 12,041.5（{BW1}）＋第二季 {Q2MD:,.1f}（合併 16,324.7 − A/S）＋第三季 12,273.9（{BW3}）", "第二季分部營收未直接取得：A/S＝A/S 營業利益（合併 975.2 − 模組及核心零件 21.8）÷ 公告利益率 27.3%，利益率四捨五入使 A/S 營收有約 ±6 的誤差，模組及核心零件為殘差")
inp("act_9m_as", "營收 FY2026 前三季：A/S", "十億韓元", None, "=3519.0+(975.2-21.8)/0.273+3449.4", None, "Derived",
    f"第一季 3,519.0（{BW1}）＋第二季 {Q2AS:,.1f}（推導；{NQ2}）＋第三季 3,449.4（{BW3}）", "同上")
inp("q4b_md", "營收 2025 年第四季（基期）：模組及核心零件", "十億韓元", None, Q4B["md"], None, "Verified", BP25 + "：12 兆 444 億韓元（年增 4.0%）", "")
inp("q4b_as", "營收 2025 年第四季（基期）：A/S", "十億韓元", None, Q4B["as"], None, "Verified", BP25 + "：3 兆 3,536 億韓元（年增 7.2%）", "")
inp("act_9m_opi", "營業利益 FY2026 前三季", "十億韓元", None, "=802.6+975.2+914.1", None, "Derived", f"三季相加：{BW1}；{NQ2}；{BW3}；前三季累計 2 兆 6,919 億韓元（{SE3}）", "各季為公司公告值（媒體轉述）")
inp("act_9m_asop", "A/S 營業利益 FY2026 前三季", "十億韓元", None, "=923.9+(975.2-21.8)+880.7", None, "Derived", f"第一季 923.9（{BW1}）＋第二季 953.4（合併 975.2 − 模組及核心零件 21.8）＋第三季 880.7（{BW3}）", "模組及核心零件前三季營業利益＝−121.3＋21.8＋33.5")
inp("act_9m_pbt", "稅前利益 FY2026 前三季", "十億韓元", None, "=1291.8+16324.696*0.083+920.0", None, "Derived", f"第一季 1,291.8（{ST1}）＋第二季 1,354.9（營收 × 資料商稅前利益率 8.30%；{SAI}）＋第三季 920.0（{SE3}）",
    "第二季另一條路徑：資料商 TTM 稅前利益 4,945.5 − FY2025 5,115.2 ＋ 2025 上半年 ＋ 2026 第一季，得 1,354.6，兩者相符")
inp("act_9m_ni", "稅後淨利 FY2026 前三季", "十億韓元", None, "=883.1+1060.2+598.4", None, "Derived", f"三季相加：{ST1}；{NQ2}；{SE3}", "第三季年減 35.7%：現代汽車獲利走弱與韓元升值的匯兌損失（" + KH3 + "）")

sec("B. 命題模組一：兩個官方分部各自成長（2026 年第四季年增、FY2027、FY2028–32 三段；情境 A／B／C；韓元口徑）")
FXN = "美元兌韓元：2026 年第三季均值 1,418，2026-11-20 為 1,335（升值約 6%）；每 10 韓元影響年營業利益約 320 億韓元（" + IN24 + "）"
GRO = {
 "gq4": ("2026 年第四季（對 2025 年第四季）", {
     "md": (0.05, 0.02, -0.02, "2026 年各季年增：第一季 +4.9%、第二季約 +1.8%（推導）、第三季 +5.1%；第三季主要客戶產量年減 2.3%、電動車產量年增 12.8%（" + BW3 + "）；" + FXN),
     "as": (0.03, -0.01, -0.05, "2026 年各季年增：第一季 +7.4%、第三季 +2.7%；售價調漲與匯率是主要來源（" + BW1 + "；" + BW3 + "）；第四季韓元升值使換算營收減少。" + FXN)}),
 "gnx": ("FY2027", {
     "md": (0.07, 0.03, -0.01, "FY2024 −5.4%、FY2025 +5.9%；非集團客戶核心零件接單前三季只達年度目標的 13%（" + BW3 + "）；歐洲電動化新廠（斯洛伐克、西班牙）2026 年起量產。無公司量化指引"),
     "as": (0.05, 0.01, -0.03, "FY2025 +10.2%；匯率若維持 2026-11-20 水準，全年換算為逆風；美國零件關稅由 25% 降到 15%（" + BW3 + "）。無公司量化指引")}),
 "glt": ("FY2028–FY2032 每年", {
     "md": (0.07, 0.04, 0.01, "FY2023–25 兩年合計約 +0.2%（Derived）；電動化與電子零件比重上升為正向，客戶產量與車廠延後新技術導入為負向"),
     "as": (0.06, 0.04, 0.015, "FY2024 至 FY2025 年增 10.2%（含匯率與漲價）；在用車數量成長為長期支撐")}),
}
for fam, (yl, d) in GRO.items():
    for k, n in SEGS:
        a, b, c, note = d[k]
        for s, v in zip(SC, (a, b, c)):
            inp(f"{fam}_{k}_{s}", f"情境 {s}：{n}營收年增 {yl}", "%/年", c if s == "B" else None, v, a if s == "B" else None, "Assumed",
                note, "情境 B 的敏感度低／高＝情境 C／A 值；無公司量化指引" if s == "B" else "A／C 以 B 上下設定")
for s, v in zip(SC, (960.0, 880.0, 780.0)):
    inp(f"q4op_{s}", f"情境 {s}：2026 年第四季營業利益", "十億韓元", 780.0 if s == "B" else None, v, 960.0 if s == "B" else None, "Assumed",
        "2025 年第四季 930.5、2026 年第三季 914.1（" + BW3 + "）；第四季韓元較第三季均值升值約 6%，依公司匯率敏感度約減每季 65（Derived）。第三季財報後的賣方第四季預估未找到", "基準取第三季水準扣匯率影響後略加季節性；區間 780–960")
inp("tail_hmg", "尾端事件：現代、起亞產量或採購一次性變動，模組及核心零件既有營收自 FY2027 起一次性變動", "%", -0.10, 0.0, None, "Assumed",
    "現代汽車集團（現代、起亞）為模組及核心零件的主要客戶；占比原文未取得（公司檔案標為未找到）", "基準 0；低案 −10% 只作尾端敏感度（個股模型原則第 10 節第 19 條：單一客戶占營收一成以上）")

sec("C. 命題模組二：人形機器人致動器＝線 4 全球人形出貨 × 現代摩比斯供應占比 × 線 4 每台 BOM × 致動器占 BOM × 匯率（模組及核心零件之下的命題子列；FY2028 起）")
for y in range(2028, 2033):
    for s in SC:
        inp(f"ship_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形出貨 {y}（線 4）", "台/年", None, l4(f"SHIP_{y}", s), None, "Derived",
            f"{L4} {l4ref(f'SHIP_{y}', s)}（SHIP_{y}；A＝高、B＝基準、C＝低）", "全球、含小型機；照取線模型")
for y in (2028, 2030, 2035):
    for s in SC:
        inp(f"bom_fy{str(y)[2:]}_{s}", f"情境 {s}：全尺寸人形每台 BOM {y}（線 4）", "美元/台", None, l4(f"HUM_BOM_{y}", s), None, "Derived",
            f"{L4} {l4ref(f'HUM_BOM_{y}', s)}（HUM_BOM_{y}；高出貨情境 BOM 較低）", "中間年以幾何插值（Derived）；FY2031–32 由 2030 與 2035 插值")
inp("act_sh", "致動器占人形 BOM（線 4）", "%", _l4[f"C{_L4R['HUM_ACT_SHARE']}"].value, _l4[f"D{_L4R['HUM_ACT_SHARE']}"].value, _l4[f"E{_L4R['HUM_ACT_SHARE']}"].value, "Derived",
    f"{L4} 下游取數!C/D/E{_L4R['HUM_ACT_SHARE']}（HUM_ACT_SHARE；全尺寸）", "照取線模型低／基準／高；媒體引述致動器約占人形成本四到六成（" + HE3 + "）")
for s, v, lo, hi in (("A", 0.03, None, None), ("B", 0.015, 0.003, 0.03), ("C", 0.003, None, None)):
    inp(f"shr_{s}", f"情境 {s}：現代摩比斯供應致動器的人形占全球人形出貨比例（FY2029 起；FY2028 乘爬坡）", "%", lo, v, hi, "Assumed",
        "公司 2026 年 11 月起在義王研究所試產 Atlas 致動器、目標 2028 年供應；每台 Atlas 31 個致動器，美國廠規劃年產 35 萬個（約 1.1 萬台份，兩班可到 70 萬個）；集團規劃部署 2.5 萬台 Atlas、美國機器人廠年產 3 萬台（" + HE3 + "；Interested-party）；單價與營收目標沒有揭露",
        "區間 0.3–3% 無獨立證據：對線 4 的 2030 年出貨，情境 B 約 7,500 台（低於規劃的單班產能）、情境 A 約 2.7 萬台（接近集團 3 萬台產能規劃）、情境 C 約 600 台。子列規模小（見 Val），結論不靠它", CO if s == "B" else "")
inp("ramp_fy28", "子列爬坡：FY2028 占穩態比例（FY2029 起 100%；FY2027 以前為 0）", "%", 0.25, 0.5, 1.0, "Assumed", "公司目標 2028 年開始供應（" + HE3 + "；另有報導寫 2030 年：" + KH3 + "）", "FY2026–27 的試作致動器營收未揭露，含在模組及核心零件既有營收內")
inp("fx_usd", "韓元兌美元（子列換算用）", "KRW/US$", 1250.0, 1334.79, 1450.0, "Verified", YCL + "：KRW=X 2026-11-20 收盤 1,334.79", "低／高為 Assumed；只用於命題子列換算，不用於分部營收（分部成長率為韓元口徑）")

sec("D. 損益表結構（標準損益表；K-IFRS 合併）")
for fam, lab, vals, note in (
    ("mdm", "模組及核心零件營業利益率 FY2027 起", (0.015, 0.005, -0.003),
     "FY2023 營業損失約 75（Derived）、FY2024 −0.1%（−42.5 ÷ 45,151.7）、FY2025 +0.2%（75.7 ÷ 47,800.1）、FY2026 前三季 −0.2%（第一季 −121.3、第二季 +21.8、第三季 +33.5）（" + DS24 + "；" + BL25 + "；" + BW3 + "）；公司 2024 年 11 月提出 2027 年合併營業利益率最高 6% 的目標（Interested-party）"),
    ("asm", "A/S 營業利益率 FY2027 起", (0.265, 0.245, 0.22),
     "FY2024 25.8%（Derived）、FY2025 24.6%、FY2026 第一季 26.3%、第二季 27.3%、第三季 25.5%（" + BL25 + "；" + BW1 + "；" + NQ2 + "；" + BW3 + "）；2026 年受弱勢韓元與漲價支撐。" + FXN + "：若全數落在 A/S，約減 A/S 利益率 1.9 個百分點（Derived）"),
    ("eqi", "權益法損益 FY2027 起（每年；主要為現代汽車持股）", (1500.0, 1100.0, 700.0),
     "FY2023 1,844.7、FY2024 1,787.7、FY2025 1,400.0、TTM 至 2026-06-30 1,172.5（" + SAI + "）；2026 年第三季因現代汽車獲利走弱，稅前利益年減 27%（" + SE3 + "；" + KH3 + "）")):
    for s, v in zip(SC, vals):
        inp(f"{fam}_{s}", f"情境 {s}：{lab}", "十億韓元" if fam == "eqi" else "%", vals[2] if s == "B" else None, v, vals[0] if s == "B" else None, "Assumed", note,
            "情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else "")
inp("as_q4m", "A/S 2026 年第四季營業利益率（只用於 FY2026 分部利益拆分顯示）", "%", None, "=act_9m_asop/act_9m_as", None, "Derived", "＝前三季 A/S 營業利益 ÷ 前三季 A/S 營收", "不影響合併營業利益與目標價")
inp("opex_r", "營業費用（銷管＋研發）÷ 營收 FY2026 起", "%", None, 0.09, None, "Derived", "FY2023 7.5%、FY2024 8.7%、FY2025 9.0%、TTM 至 2026-06-30 9.0%（" + SAI + "）", "只決定毛利與營業費用的拆分；營業利益由分部利益率推導，對目標價沒有影響，故不設區間")
inp("eqi_fy26", "權益法損益 FY2026（只用於業外拆分顯示）", "十億韓元", None, 850.0, None, "Assumed", "TTM 至 2026-06-30 為 1,172.5；第三季業外收支淨額只剩約 6（稅前 920.0 − 營業利益 914.1）；各季權益法損益未取得", "不影響稅前利益與目標價（FY2026 業外合計＝前三季實績＋第四季假設），故不設區間")
inp("nonop_q4", "2026 年第四季業外收支淨額（權益法損益、利息、匯兌等）", "十億韓元", -100.0, 150.0, 400.0, "Assumed",
    "2026 年各季（稅前 − 營業利益）：第一季 489.2、第二季 379.7、第三季 5.9（Derived）；2025 年第四季約 107（營收 × 稅前利益率 6.74% − 營業利益；Derived，" + SAI + "）", "第四季韓元續升，外幣資產換算損失可能再發生；現代汽車第四季獲利未公布")
inp("oth_run", "其他業外收支淨額 FY2027 起（每年；利息收入、匯兌、其他）", "十億韓元", 150.0, 300.0, 450.0, "Assumed", "稅前利益 − 營業利益 − 權益法損益：FY2023 304.2、FY2024 403.0、FY2025 357.6（Derived，" + SAI + "）；利息與投資收益約 420、利息費用約 −177（FY2025）", "")
inp("tax_w", "有效稅率（2026 年第四季起；同時用於 NOPAT）", "%", 0.24, 0.28, 0.32, "Assumed", "FY2023 23.0%、FY2024 22.9%、FY2025 28.4%、TTM 至 2026-06-30 26.4%（" + SAI + "）；FY2026 前三季 28.7%（Derived）", "韓國法定稅率（含地方稅）26.4%；近兩年有效稅率高於法定，原因未查")
inp("ctl_r", "歸屬母公司淨利 ÷ 稅後淨利", "x", None, "=h_nic_25/h_ni_25", None, "Derived", "FY2025：3,655.8 ÷ 3,664.7（" + SAI + "）", "非控制權益極小")
inp("rd_fy25", "研發費用 FY2025（只用於實體 AI 寬口徑比重的粗估）", "十億韓元", None, 1876.461, None, "Verified", SAI + "；公司稱 2025 年研發投資 1.88 兆韓元（" + BW1 + "）", "只用於顯示實體 AI 寬口徑比重，不影響目標價")
inp("rd_ratio", "研發投入占「電動化＋零件製造」營收的比例（公司說法：約一成）", "%", None, 0.10, None, "Interested-party", BW1 + "：公司約以電動化與零件製造營收的一成投入研發", "只用於顯示實體 AI 寬口徑比重，不影響目標價；用來反推電動化＋零件製造營收的量級（兩條產品線的分項金額未取得）", CO)

sec("E. 現金流與股東回饋")
inp("da_fy26", "折舊攤銷 FY2026", "十億韓元", 1240.0, 1280.0, 1320.0, "Assumed", "FY2023 926.0、FY2024 984.6、FY2025 1,167.9、TTM 至 2026-06-30 1,245.2（" + SAC + "）", "歐洲電動化新廠 2026 年起量產，折舊續增")
inp("capex_fy26", "資本支出 FY2026（有形＋無形）", "十億韓元", 1450.0, 1650.0, 2000.0, "Assumed", "FY2023 1,912.7、FY2024 2,361.4、FY2025 1,510.7、TTM 至 2026-06-30 1,564.9（有形＋無形；" + SAC + "）", "公司 2026 年資本支出計畫未找到；美國致動器廠投資金額未揭露")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.018, 0.020, 0.023, "Derived", "FY2023 1.6%、FY2024 1.7%、FY2025 1.9%、TTM 2.0%（Derived，" + SAC + "）", "")
inp("cx_near", "資本支出 ÷ 營收 FY2027–FY2028", "%", 0.023, 0.028, 0.038, "Assumed", "FY2023 3.2%、FY2024 4.1%、FY2025 2.5%、TTM 2.5%（Derived，" + SAC + "）", "高案接近 FY2023–24 電動化擴產期")
inp("cx_long", "資本支出 ÷ 營收 FY2029 起", "%", 0.022, 0.026, 0.035, "Assumed", "近三年平均約 3.3%；長期以略高於折舊率設定", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.05, 0.15, 0.25, "Derived", "2026-06-30（應收 11,561.1＋存貨 7,501.1 − 應付 8,300.4）÷ TTM 營收 62,315.1 ＝ 17.3%（Derived，" + SAB + "）；FY2023–25 現金流量表營運資金變動合計為流入 218.7（" + SAC + "）", "基準取存量比率略下；歷史流量波動大")
inp("payout", "現金股利支付率（占前一年稅後淨利）", "%", 0.12, 0.16, 0.20, "Interested-party", "FY2025 現金股利總額 579.8 ÷ 稅後淨利 3,664.7 ＝ 15.8%；每股 6,500 韓元（" + BW25 + "；" + SAR + " 支付率 15.96%）；2026 年維持每股 6,500 韓元（" + ST1 + "）",
    "只用於收支關卡與 12 個月後每股價值的股利扣除；不進 DCF。公司股東回饋政策為 TSR 30% 以上，另含庫藏股買回註銷（2026 年約 5,000 億韓元），本模型的收支關卡不扣買回", CO)

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-06-30，資料商；第三季底資產負債表未取得）")
inp("px", "股價（2026-11-20 收盤，韓元）", "韓元", None, 323000.0, None, "Verified", YCL + "：012330.KS 2026-11-20 收盤 323,000", "未還原股利。2026-10-08 收盤 360,500（" + IN24 + "）、2026-10-12 資料商頁面 348,500")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通股數（扣庫藏股；＝資料商市值 30,821,538 百萬韓元 ÷ 348,500 韓元，2026-10-12）", "百萬股", None, "=30821538/348500", None, "Derived", SAR + "；2026-06-30 資料商股數 88.47 百萬股（" + SAB + "）", "2026 年 5–7 月買回約 91 萬股並於 8 月註銷（Newsis 2026-07-24，網址見 Sources 頁）；之後的買回未取得")
inp("sh_v", "評價日股數（扣反對分割股東請求收購、將註銷的股數）", "百萬股", None, "=sh_out-app_amt/app_px*1000", None, "Derived", "＝流通股數 − 收購請求金額 ÷ 每股收購價", "潛在稀釋證券未取得（資料商基本與稀釋 EPS 相同）；未回事業報告書核對")
inp("cash_v", "現金及約當現金＋短期投資（含交易目的金融資產 6,934.9；2026-06-30）", "十億韓元", 6817.0, 12380.640, None, "Verified", SAB, "低＝使淨現金等於韓國投資證券估的 2026 年底約 4.2 兆韓元（付收購款前；賣方估計，Interested-party，https://supple.kr/news/cmxsou8c5b6iusz9urux7xaui）；該估計與財報加總差約 5.6 兆韓元，口徑差異（是否含交易目的金融資產 6.9 兆韓元）未查清")
inp("debt_v", "借款與公司債（短期 1,359.4＋一年內到期 221.7＋長期 1,035.7；2026-06-30）", "十億韓元", None, "=1359.449+221.680+1035.743", None, "Verified", SAB, "")
inp("lease_v", "租賃負債（流動 179.8＋非流動 674.8）", "十億韓元", None, "=179.832+674.816", None, "Verified", SAB, "")
inp("mi_v", "非控制權益（帳面；2026-06-30）", "十億韓元", None, 48.419, None, "Verified", SAB, "")
inp("hmc_sh", "持有現代汽車普通股（2025-12-31）", "百萬股", None, 45.782023, None, "Verified", HMS, "占已發行普通股 204.76 百萬股的 22.36%（" + IN24 + " 所載 2026 年第二季底持股比例相符）")
inp("hmc_px", "現代汽車 005380.KS 股價（2026-11-20 收盤）", "韓元", None, 255000.0, None, "Verified", YCL + "：005380.KS 2026-11-20 收盤 255,000", "")
inp("hold_disc", "持股折價（現代汽車持股以市值打折計入 DCF 股權價值）", "%", 0.0, 0.30, 0.50, "Assumed", "韓國控股型持股常見折價三到五成（一般市場經驗，未找到可引用的統計出處）；持股屬集團循環持股的一環，處分可能性低", "低＝不打折；高＝五成。只影響 DCF 腿；Comparable 已透過權益法損益計入")
inp("stub_frac", "Stub 期（2026-06-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,6,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac；下半年的股利與庫藏股買回未扣（淨現金略高估，量級約每股數千韓元）")
inp("rf", "無風險利率（南韓 10 年期公債）", "%", None, 0.0383, None, "Verified", KTB, "2026-11-23 值，距股價日 1 個交易日")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "南韓國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "Damodaran 南韓（Aa2）約 0.5–0.7%（本輪未回原文核對：不作 Verified）", "")
inp("beta", "β（現代摩比斯與同業 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*1.36+0.33,0.67*MEDIAN(0.61,0.53,0.67,0.80)+0.33)", "=E{r}+0.3", "Derived",
    NXB + " In 頁 beta 列所引資料商 5 年 β（頁面 2026-11-13）：現代摩比斯 1.36、電裝 0.61、NSK 0.53、捷太格特 0.67、拓普 0.80", "Blume 0.67β＋0.33；兩來源＝自身（1.24）與同業中位數（0.76）；敏感度 ±0.3（Assumed）。本模型未重新讀取資料商頁面")
inp("kd", "稅前負債成本", "%", None, 0.043, None, "Assumed", "無風險利率加約 0.5 個百分點；FY2025 利息費用 176.5 ÷ 2026-06-30 有息負債與租賃 3,471.5 ≈ 5.1%（含海外借款；Derived，" + SAI + "）", "負債占資本比重約一成，影響有限，故不設區間")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E × 相對倍數係數）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（同一估值日 2026-11-20；已有本專案個股模型者，分母用該模型情境 B 的 FY2027 EPS）")
inp("pe_nxt", "前瞻 P/E：耐世特 1316.HK（轉向、線控轉向；分母＝耐世特模型情境 B FY2027 EPS 0.0576 美元）", "x", None, "=4.18/7.8426/0.0576", None, "Derived",
    NXT + "：情境 B FY2027 EPS 0.0576 美元；" + YCL + "（1316.HK 4.18、HKD=X 7.8426）", "會計口徑：香港財務報告準則；股權口徑 P/E 不受租賃處理影響", OWN)
inp("pe_bth", "前瞻 P/E：伯特利 603596.SS（線控制動；伯特利模型 README：現價 ÷ 情境 B FY2027 EPS）", "x", None, "=17.66/1.3324", None, "Derived",
    BTH + "：情境 B FY2027 EPS 1.3324 元（可轉債視為負債、未稀釋）；" + YCL + "（603596.SS 17.66）", "中國企業會計準則", OWN)
inp("pe_tuo", "前瞻 P/E：拓普集團 601689.SS（底盤、人形致動器；分母＝拓普模型情境 B FY2027 EPS 1.84 元）", "x", None, "=48.11/1.84", None, "Derived",
    TUO + "：情境 B FY2027 EPS 1.84 元；" + YCL + "（601689.SS 48.11）", "中國企業會計準則", OWN)
inp("pe_den", "前瞻 P/E：電裝 6902.T（日系 Tier 1；資料商 NTM）", "x", None, "=11.58*1900/1872", None, "Derived",
    NXB + " In 頁 pe_denso 列（資料商頁面 2026-10-20：前瞻 11.58、頁面價 1,872 日圓）；" + YCL + "：6902.T 1,900", "本專案無電裝模型，沿用耐世特模型所引資料商值並換算到 2026-11-20（EPS 未更新）；日本 IFRS", DV)
inp("pe_med", "同業前瞻 P/E 中位數（耐世特、伯特利、拓普、電裝、舍弗勒、HL 萬都、BorgWarner、Aptiv、捷太格特 9 家）", "x", "=MIN(pe_nxt,pe_bth,pe_tuo,pe_den,pe_sha,pe_mando,pe_bwa,pe_aptv,pe_jtk)", "=MEDIAN(pe_nxt,pe_bth,pe_tuo,pe_den,pe_sha,pe_mando,pe_bwa,pe_aptv,pe_jtk)", "=MAX(pe_nxt,pe_bth,pe_tuo,pe_den,pe_sha,pe_mando,pe_bwa,pe_aptv,pe_jtk)", "Derived",
    "9 家中位數，不做迴歸。v0.1 只有 4 家、一半是 A 股；v0.2 補入同樣賣給全球車廠的零件廠，含韓國的 HL 萬都", "口徑混合：耐世特、伯特利、拓普為本專案模型 FY2027 EPS，其餘為資料商預估；HL 萬都、BorgWarner、Aptiv、捷太格特停在各自頁面日期（2026-10-27 到 12-18）。現代威亞、Aisin 未取得；Magna 約 8.7 倍但頁面沒有日期，不納入（納入會再拉低）。低＝Aptiv、高＝拓普")
inp("pe_hist", "現代摩比斯自身前瞻 P/E：FY2021–FY2025 各年底中位數（7.37、5.75、5.46、4.92、7.84）", "x", 4.92, "=MEDIAN(7.37,5.75,5.46,4.92,7.84)", 7.84, "Derived",
    SAR + "：Forward PE 欄 FY2021 7.37、FY2022 5.75、FY2023 5.46、FY2024 4.92、FY2025 7.84；現行（2026-10-12）6.81", "低＝五年最低；高＝五年最高", DV)
inp("rel_k", "相對倍數調整係數（本專案統一口徑 1.00＝不調整；低案＝自身歷史倍數法：自身五年前瞻 P/E 中位數 ÷ 同業現行中位數）", "x", "=pe_hist/pe_med", 1.0, None, "Assumed",
    "本專案統一口徑：缺同期的自身與同業歷史相對倍數時取 1.00（獨立核對 2026-11-30：原 0.44＝自身 FY2021–25 中位數 ÷ 同業 2026-11-20 現行，分子分母不同期）", "低案＝自身歷史倍數法（pe_hist ÷ pe_med），只作敏感度；集團內供應為主、循環持股的韓國零件廠長期以低於海外同業的倍數交易，是此法的理由。列為承重輸入（個股模型原則第 10 節第 18 條）")
inp("pe_self", "現代摩比斯現行前瞻 P/E（資料商 NTM，換算至 2026-11-20）", "x", None, "=6.81*323000/348500", None, "Derived",
    SAR + "：現行欄（2026-10-12）前瞻 6.81、收盤 348,500 韓元", "只作對照，不進模型；第三季財報（2026-10-30）前的頁面，逾期", DV)
inp("pe_sha", "前瞻 P/E：舍弗勒 SHA0.DE（軸承、電動化、人形致動器；資料商 NTM）", "x", None, "=9.66*4.83/5.07", None, "Derived",
    "physical_ai/schaeffler 模型 In 頁所引資料商頁面：價格 5.07 歐元時前瞻 P/E 9.66；× Yahoo Finance 日線 2026-11-20 收盤 4.83 ÷ 5.07（EPS 不變）", "IFRS；全球型 Tier 1，也做人形致動器，業務比 A 股同業更接近。不用該模型自己的 FY2027 EPS：內含重組特殊項目，會把倍數墊高", OWN)
inp("pe_mando", "前瞻 P/E：HL 萬都 204320.KS（煞車、轉向、線控底盤；資料商 2027 年 EPS；2026-11-20 收盤）", "x", None, "=31700/4500", None, "Interested-party",
    "2026-11-20 收盤 31700 韓元 ÷ stockanalysis.com 預估頁（2026-12-11；2027 年 EPS 共識 4,500 韓元）https://stockanalysis.com/quote/krx/204320/forecast/", "K-IFRS", DV)
inp("pe_bwa", "前瞻 P/E：BorgWarner BWA（傳動與底盤電動化；資料商 NTM；換算至 2026-11-20）", "x", None, "=9.01*46.95/49.22", None, "Derived",
    "stockanalysis.com 統計頁（2026-12-18 收盤 49.22 美元、Forward PE 9.01）https://stockanalysis.com/stocks/bwa/statistics/ ；× 2026-11-20 收盤 46.95 ÷ 49.22（分母 EPS 不變）", "US GAAP 調整後盈餘", DV)
inp("pe_aptv", "前瞻 P/E：Aptiv APTV（汽車電子、ADAS；資料商 NTM；換算至 2026-11-20）", "x", None, "=7.25*35.33/43.63", None, "Derived",
    "stockanalysis.com 統計頁（2026-10-27 盤中 43.63 美元、Forward PE 7.25）https://stockanalysis.com/stocks/aptv/statistics/ ；× 2026-11-20 收盤 35.33 ÷ 43.63（分母 EPS 不變）", "分母是第三季財報前的預估；US GAAP 調整後盈餘", DV)
inp("pe_jtk", "前瞻 P/E：捷太格特 6473.T（轉向；資料商 NTM；換算至 2026-11-20）", "x", None, "=11.28*1858.5/2088.5", None, "Derived",
    NXB + " In 頁 pe_jtekt 列（資料商頁面 2026-11-13，報價 2,088.5 日圓、11.28 倍）× 2026-11-20 收盤 1858.5 ÷ 2,088.5（分母 EPS 不變）", "分母停在頁面日", DV)
inp("app_amt", "反對燈具事業分割的股東請求收購總額（2026-12-14 截止；公司 12-18 決定照常分割並全數收購）", "十億韓元", 1500.0, 1600.0, 1700.0, "Verified", SED, "收購後列庫藏股、次年註銷：淨現金減少、股數同時減少。約為撤回門檻 2,300 億韓元的 7 倍；低／高為媒體四捨五入的誤差（Assumed）")
inp("app_px", "每股收購價", "韓元", 388000.0, 408394.0, 429000.0, "Verified", "韓國媒體轉述公司公告的每股預定收購價 408,394 韓元、約 392 萬股、占已發行 4.4%，2027-01-13 付款（https://supple.kr/news/cmxsou8c5b6iusz9urux7xaui）；總額與付款日另見 https://biz.heraldcorp.com/article/10973605", "只影響註銷股數；低／高＝±5%（股東若不同意價格可另行協商或聲請裁定；Assumed）")
inp("app_y", "收購用掉的現金原本的收益率（減少的利息收入）", "%", 0.02, 0.03, 0.04, "Assumed", "韓國短期利率量級", "FY2027 起每年少約 480 億韓元稅前利息")
inp("cons_tp", "賣方平均目標價（FnGuide 彙整；2026-10-10；第三季財報前，只作歷史對照）", "韓元", None, 706667.0, None, "Interested-party",
    IN24 + "：平均目標價 706,667 韓元（6 月底 786,800）", "只作對照，不進模型", SS)
inp("gd_opm27", "公司目標：2027 年合併營業利益率（最高）", "%", None, 0.06, None, "Interested-party", DS24 + "（2024 年 11 月 CEO Investor Day；原文未回查）", "只作 Recon 對照，不進公式", CO)
inp("cs_op26", "賣方預估：FY2026 營業利益（2026 年 1 月時點，3.8–3.9 兆韓元的中點）", "十億韓元", None, 3850.0, None, "Interested-party", BL25, "只作 Recon 對照，不進公式；年初預估，逾期", SS)

FAMS = ([(f"{fam}_{k}", f"{n}營收年增 {GRO[fam][0]}") for fam in GRO for k, n in SEGS] +
        [("q4op", "2026 年第四季營業利益")] +
        [(f"ship_fy{str(y)[2:]}", f"全球人形出貨 {y}（線 4）") for y in range(2028, 2033)] +
        [(f"bom_fy{str(y)[2:]}", f"全尺寸人形每台 BOM {y}（線 4）") for y in (2028, 2030, 2035)] +
        [("shr", "現代摩比斯供應致動器的人形占全球出貨比例"), ("mdm", "模組及核心零件營業利益率 FY2027 起"), ("asm", "A/S 營業利益率 FY2027 起"), ("eqi", "權益法損益 FY2027 起")])

KEYS = ["c_mdx", "hum", "c_md", "c_as", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "op_md", "op_as", "mdm", "asm",
        "nonop", "eqi", "oth", "pbt", "tax", "ni", "nim", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "ship", "bom", "rp"]
LAB = ["模組及核心零件：既有產品（電動化、零件製造、模組組裝）", "模組及核心零件：人形機器人致動器（命題子列；線 4 出貨 × 供應占比 × 致動器內容）",
       "模組及核心零件營收", "A/S 營收", "營收（合併）", "檢查：模組及核心零件兩子列合計 − 模組及核心零件營收（應為 0）", "檢查：分部合計 − 合併營收，四捨五入到十億韓元（應為 0）",
       "營收年增率", "營業成本", "毛利", "毛利率", "營業費用（銷管＋研發）", "營業利益", "營業利益率", "其中：模組及核心零件營業利益", "其中：A/S 營業利益",
       "參考：模組及核心零件營業利益率", "參考：A/S 營業利益率", "業外收支淨額", "其中：權益法損益（主要為現代汽車持股）", "其中：其他業外收支",
       "稅前利益", "所得稅", "稅後淨利", "淨利率", "平均股數（百萬股）", "EPS（基本，韓元；歸屬母公司）", "淨利年增率",
       "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（前一年淨利 × 支付率；FY2026 為實付）",
       "自由現金流扣股利（收支關卡用）", "參考：全球人形出貨（台，線 4）", "參考：全尺寸人形每台 BOM（美元，線 4）", "參考：子列爬坡（占穩態）"]

NA = "未取得"
S1 = "資料商損益表（網址見 Sources 頁）"; S2 = "資料商現金流量表（網址見 Sources 頁）"
HR = [("h_rev", "營收", 59254.361, 57236.995, 61118.127, "Verified", S1 + "；公司公告 FY2025 61 兆 1,181 億韓元（媒體轉述）"),
      ("h_cogs", "營業成本", 52492.187, 49174.367, 52288.206, "Verified", S1),
      ("h_gp", "毛利", 6762.174, 8062.628, 8829.921, "Verified", S1),
      ("h_opex", "營業費用（銷管＋研發）", "=2874.407+1592.483", "=3240.605+1748.567", "=3596.004+1876.461", "Verified", S1 + "（銷管與研發相加；FY2023 兩項相加 4,466.9 與資料商營業費用合計 4,466.2 差 0.7，取相加值）"),
      ("h_op", "營業利益", 2295.982, 3073.743, 3357.582, "Verified", S1 + "；公司公告 FY2024 3 兆 735 億、FY2025 3 兆 3,575 億韓元（媒體轉述）"),
      ("h_eqi", "權益法損益", 1844.741, 1787.722, 1400.023, "Verified", S1),
      ("h_nonop", "業外收支淨額（＝稅前利益 − 營業利益）", "=B{h_pbt}-B{h_op}", "=C{h_pbt}-C{h_op}", "=D{h_pbt}-D{h_op}", "Derived", "含權益法損益、利息、匯兌、資產處分與減損"),
      ("h_pbt", "稅前利益", 4444.854, 5264.476, 5115.158, "Verified", S1),
      ("h_tax", "所得稅", 1021.545, 1204.315, 1450.422, "Verified", S1),
      ("h_ni", "稅後淨利", 3423.309, 4060.161, 3664.736, "Verified", S1 + "（含非控制權益；公司公告 FY2025 3 兆 6,647 億韓元）"),
      ("h_nic", "歸屬母公司淨利", 3422.616, 4055.642, 3655.790, "Verified", S1),
      ("h_eps", "基本 EPS（韓元）", 37640.71, 44938.52, 40860.74, "Verified", S1),
      ("h_sh", "加權平均股數（百萬股；＝歸屬母公司淨利 ÷ EPS）", "=B{h_nic}/B{h_eps}*1000", "=C{h_nic}/C{h_eps}*1000", "=D{h_nic}/D{h_eps}*1000", "Derived", "資料商只顯示 91、90、89（百萬股，四捨五入）"),
      ("h_da", "折舊攤銷", 926.047, 984.646, 1167.864, "Verified", S2),
      ("h_cx", "資本支出（有形＋無形資產取得）", "=1801.887+110.853", "=2204.080+157.317", "=1347.770+162.933", "Verified", S2),
      ("h_s_as", "分部營收：A/S", NA, "=13318.0/1.102", 13318.0, "Derived", "FY2025 公司公告 13 兆 3,180 億韓元（年增 10.2%；Verified，媒體轉述）；FY2024＝FY2025 ÷ 1.102（Derived，年增率四捨五入使誤差約 ±6）；FY2023 未取得"),
      ("h_s_md", "分部營收：模組及核心零件", NA, "=C{h_rev}-C{h_s_as}", 47800.1, "Derived", "FY2025 公司公告 47 兆 8,001 億韓元（年增 5.9%；Verified，媒體轉述）；FY2024＝合併營收 − A/S（殘差；以年增率反推為 45,137，差約 15）；FY2023 未取得"),
      ("h_asop", "A/S 營業利益", "=3116.0/1.314", 3116.0, 3281.8, "Verified", "FY2024 3 兆 1,160 億韓元（年增 31.4%）、FY2025 3 兆 2,818 億韓元（公司公告，媒體轉述）；FY2023＝FY2024 ÷ 1.314（Derived）"),
      ("h_mdop", "模組及核心零件營業利益（＝合併 − A/S）", "=B{h_op}-B{h_asop}", "=C{h_op}-C{h_asop}", "=D{h_op}-D{h_asop}", "Derived", "公司公告 FY2024 營業損失 425 億、FY2025 營業利益 757 億韓元（媒體轉述）；本列取殘差使分部合計等於合併，與公告值差在 1 以內"),
      ("h_dps", "每股股利（普通股，韓元）", NA, 6000.0, 6500.0, "Verified", S1 + "（FY2023 資料商未列）"),
      ("h_wc", "營運資金變動（現金流量表：應收＋存貨＋應付＋其他）", "=104.663-171.769-184.765+2000.132", "=334.580-1056.550-254.489+154.629", "=-281.027+39.015-110.576-354.968", "Verified", S2 + "（負值＝營運資金增加）")]
QNOTE = ("註：模組及核心零件之下的三條產品線（電動化、零件製造、模組組裝）公司在業績簡報固定揭露，但本輪取得的媒體轉述沒有分項金額（未取得），故以單列建模。FY2023 分部營收未取得；FY2024 的 A/S 營收由 FY2025 年增率反推、模組及核心零件為殘差。"
         "2026 年第二季的分部營收由 A/S 營業利益與公告利益率 27.3% 推導（誤差約 ±6）。DART 事業報告書未查")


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
    H["A1"] = "Hist — 歷史財務（年度；十億韓元；K-IFRS 合併）。主來源為資料商轉載的法定財報與公司業績公告（媒體轉述）；DART 事業報告書原文未逐項核對。公式只引用本頁（定義名稱 h_*）"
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

    # ---------------- Q（官方分部對帳） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（模組及核心零件、A/S）營收與營業利益（十億韓元；三條產品線分項金額未取得）。分部對帳：分部合計 − 合併營收（公司以億韓元揭露，四捨五入到十億韓元後應為 0）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "Q1'26", "Q2'26", "Q3'26", "前三季'26", "標記", "來源", "來源誘因"])
    QL = {"md": "模組及核心零件營收", "as": "A/S 營收"}
    QN = lambda L, f: f'=IF(ISNUMBER({L}3),{f},"未取得")'       # FY2023 分部營收未取得
    for i, (k, n) in enumerate(SEGS, 3):
        Q.cell(i, 1, QL[k])
        vals = (f"=h_s_{k}_23", f"=h_s_{k}_24", f"=h_s_{k}_25") + tuple(QSEG[k])
        for j in range(6):
            c = Q.cell(i, 2 + j, vals[j])
            if not isinstance(vals[j], str): c.font = BLUE
        Q.cell(i, 8, f"=SUM(E{i}:G{i})")
        Q.cell(i, 9, "Verified" if k == "as" else "Derived"); Q.cell(i, 10, "公司各季與年度業績公告（媒體轉述；網址見 Sources 頁）；FY2024 與 2026 年第二季為推導值，說明見 Hist 頁與 In 頁 act_9m_*"); Q.cell(i, 11, "發行公司（立場：自家財報）")
    Q.cell(5, 1, "分部營收合計")
    for L in "BCDEFGH": Q[f"{L}5"] = QN(L, f"{L}3+{L}4")
    Q.cell(6, 1, "合併營收")
    for L, v in zip("BCDEFG", ("=h_rev_23", "=h_rev_24", "=h_rev_25") + tuple(QREV)):
        c = Q[f"{L}6"]; c.value = v
        if not isinstance(v, str): c.font = BLUE
    Q["H6"] = "=SUM(E6:G6)"
    Q.cell(6, 9, "Verified"); Q.cell(6, 10, "資料商損益表；公司各季業績公告（媒體轉述）"); Q.cell(6, 11, "發行公司（立場：自家財報）")
    Q.cell(7, 1, "差額：分部營收合計 − 合併營收（未四捨五入；來自億韓元揭露單位）")
    Q.cell(8, 1, "檢查：分部營收合計 − 合併營收，四捨五入到十億韓元（應為 0）")
    for L in "BCDEFGH":
        Q[f"{L}7"] = QN(L, f"{L}5-{L}6"); Q[f"{L}8"] = QN(L, f"ROUND({L}5-{L}6,0)")
    Q.cell(9, 1, "合併營業利益")
    for L, v in zip("BCDEFG", ("=h_op_23", "=h_op_24", "=h_op_25") + tuple(QOP)):
        c = Q[f"{L}9"]; c.value = v
        if not isinstance(v, str): c.font = BLUE
    Q["H9"] = "=act_9m_opi"
    Q.cell(9, 9, "Verified"); Q.cell(9, 10, "資料商損益表；公司各季業績公告（媒體轉述）"); Q.cell(9, 11, "發行公司（立場：自家財報）")
    Q.cell(10, 1, "A/S 營業利益")
    for L, v in zip("BCDEFG", ("=h_asop_23", "=h_asop_24", "=h_asop_25") + tuple(QASOP)):
        c = Q[f"{L}10"]; c.value = v
        if not isinstance(v, str): c.font = BLUE
    Q["H10"] = "=act_9m_asop"
    Q.cell(10, 9, "Verified"); Q.cell(10, 10, "公司各季與年度業績公告（媒體轉述）；FY2023 與 2026 年第二季為推導值"); Q.cell(10, 11, "發行公司（立場：自家財報）")
    Q.cell(11, 1, "模組及核心零件營業利益（合併 − A/S）")
    for L in "BCDEFGH": Q[f"{L}11"] = f"={L}9-{L}10"
    Q.cell(11, 9, "Derived")
    Q.cell(12, 1, "合併營業利益率")
    Q.cell(13, 1, "A/S 營業利益率")
    Q.cell(14, 1, "模組及核心零件營業利益率")
    Q.cell(15, 1, "A/S 占合併營收")
    Q.cell(16, 1, "A/S 占合併營業利益")
    for L in "BCDEFGH":
        Q[f"{L}12"] = f"={L}9/{L}6"; Q[f"{L}13"] = QN(L, f"{L}10/{L}4"); Q[f"{L}14"] = QN(L, f"{L}11/{L}3")
        Q[f"{L}15"] = QN(L, f"{L}4/{L}6"); Q[f"{L}16"] = f"={L}10/{L}9"
        for rr_ in range(12, 17): Q[f"{L}{rr_}"].number_format = "0.0%"
    for rr_ in range(12, 17): Q.cell(rr_, 9, "Derived")
    Q.cell(17, 1, QNOTE)
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：兩個官方分部營收（模組及核心零件之下含三條產品線與人形致動器命題子列）→ 標準損益表（K-IFRS 合併）→ 現金流（十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）"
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
            if y == 2023:     # FY2023 分部營收未取得
                w("c_md", '="未取得"'); w("chk1", '="未取得"'); w("chk2", '="未取得"')
            else:
                w("c_md", f"={cell('c_mdx')}+{cell('hum')}")
                w("chk1", f"=ROUND({cell('c_mdx')}+{cell('hum')}-{cell('c_md')},6)")
                w("chk2", f"=ROUND({cell('c_md')}+{cell('c_as')}-{cell('rev')},0)")
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("gr", f"={cell('rev')}/{prev('rev')}-1" if y > 2023 else '="未取得"')
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")" if y > 2023 else '="未取得"')
            w("mdm", f"=IF(ISNUMBER({cell('c_md')}),{cell('op_md')}/{cell('c_md')},\"未取得\")"); w("asm", f"=IF(ISNUMBER({cell('c_as')}),{cell('op_as')}/{cell('c_as')},\"未取得\")")
            w("oth", f"={cell('nonop')}-{cell('eqi')}")
            w("eps", f"={cell('ni')}*ctl_r/{cell('sh')}*1000")
            if y <= 2025:
                yy = str(y)[2:]
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("nonop", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("ni", "ni"),
                              ("sh", "sh"), ("da", "da"), ("cx", "cx"), ("c_mdx", "s_md"), ("c_as", "s_as"), ("op_md", "mdop"), ("op_as", "asop"), ("eqi", "eqi")):
                    w(k, f"=h_{hk}_{yy}")
                w("hum", 0); w("rp", 0); w("eps", f"=h_eps_{yy}")
                w("dwc", f"=-h_wc_{yy}")
                continue
            if y == 2026:
                w("c_mdx", f"=act_9m_md+q4b_md*(1+gq4_md_{s})"); w("c_as", f"=act_9m_as+q4b_as*(1+gq4_as_{s})")
                w("hum", 0); w("rp", 0)
                w("rev", f"={cell('c_md')}+{cell('c_as')}")
                w("op", f"=act_9m_opi+q4op_{s}"); w("op_as", f"=act_9m_asop+q4b_as*(1+gq4_as_{s})*as_q4m"); w("op_md", f"={cell('op')}-{cell('op_as')}")
                w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("nonop", "=act_9m_pbt-act_9m_opi+nonop_q4"); w("eqi", "=eqi_fy26"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"=act_9m_pbt-act_9m_ni+({cell('pbt')}-act_9m_pbt)*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", "=h_dps_25*sh_v/1000")
            else:
                gk = "gnx" if y == 2027 else "glt"
                tail = "*(1+tail_hmg)" if y == 2027 else ""
                w("c_mdx", f"={prev('c_mdx')}*(1+{gk}_md_{s}){tail}")
                w("c_as", f"={prev('c_as')}*(1+{gk}_as_{s})")
                if y >= 2028:
                    yy = str(y)[2:]
                    w("ship", f"=ship_fy{yy}_{s}")
                    if y == 2028: bm = f"=bom_fy28_{s}"
                    elif y == 2029: bm = f"=(bom_fy28_{s}*bom_fy30_{s})^0.5"
                    elif y == 2030: bm = f"=bom_fy30_{s}"
                    else: bm = f"=bom_fy30_{s}*(bom_fy35_{s}/bom_fy30_{s})^(({y}-2030)/5)"
                    w("bom", bm); w("rp", "=ramp_fy28" if y == 2028 else 1)
                    w("hum", f"={cell('ship')}*shr_{s}*{cell('rp')}*{cell('bom')}*act_sh*fx_usd/1000000000")
                else:
                    w("hum", 0); w("rp", 0)
                w("rev", f"={cell('c_md')}+{cell('c_as')}")
                w("op_md", f"={cell('c_md')}*mdm_{s}"); w("op_as", f"={cell('c_as')}*asm_{s}")
                w("op", f"={cell('op_md')}+{cell('op_as')}")
                w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("eqi", f"=eqi_{s}"); w("nonop", f"=eqi_{s}+oth_run-app_amt*app_y"); w("pbt", f"={cell('op')}+{cell('nonop')}"); w("tax", f"={cell('pbt')}*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'cx_near' if y <= 2028 else 'cx_long'}*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})"); w("div", f"=payout*{prev('ni')}")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
        P.cell(R["c_mdx"], 2, "FY2023 未取得；FY2026＝前三季實績＋2025 年第四季 ×(1＋第四季年增)；FY2027 ×(1＋年增)×(1＋尾端事件)；FY2028 起 ×(1＋年增)")
        P.cell(R["hum"], 2, "全球人形出貨 × 供應占比 × 爬坡 × 每台 BOM × 致動器占 BOM × 匯率 ÷ 10 億；FY2027 以前的試作營收含在既有產品內，視為 0")
        P.cell(R["c_md"], 2, "＝既有產品＋命題子列（三條產品線分項金額未取得，以單列建模）")
        P.cell(R["op"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起＝模組及核心零件營收 × 利益率＋A/S 營收 × 利益率")
        P.cell(R["gp"], 2, "FY2026 起＝營業利益＋營業費用（營業費用率 × 營收）；毛利率為推導值，不是輸入")
        P.cell(R["op_as"], 2, "FY2026＝前三季實績＋第四季營收 × 前三季利益率（只作拆分顯示）")
        P.cell(R["nonop"], 2, "權益法損益、利息、匯兌等；歷史＝稅前利益 − 營業利益；FY2027 起＝權益法損益＋其他業外")
        P.cell(R["eqi"], 2, "主要為現代汽車持股；FY2026 為顯示用假設")
        P.cell(R["dwc"], 2, "歷史為現金流量表營運資金變動（正值＝增加）；FY2026 起＝比率 × 營收增量")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；不含權益法損益（現代汽車持股另計入 DCF 股權價值）")
        P.cell(R["div"], 2, "只計現金股利；庫藏股買回未建模")
        for k in ("gr", "gm", "opm", "nim", "nig", "rp", "mdm", "asm"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "hum"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)。現代汽車持股以市值打折後加入股權價值"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億韓元）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（借款與公司債＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(永續成長率上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（資產負債表日；負值＝淨負債）＝現金 − 借款與公司債 − 租賃負債 − 股份收購請求"; D["B10"] = "=cash_v-debt_v-lease_v-app_amt"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "現代汽車持股價值（市值 ×(1 − 持股折價)；十億韓元）"; D["B12"] = "=hmc_sh*hmc_px/1000*(1-hold_disc)"; dn("hmc_val", "DCF!$B$12")
    for rr_ in range(3, 13): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0"
    DR = {}; rr = 14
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
        T = {k: t + i for i, k in enumerate(("pvx", "nop33", "tv", "pvtv", "ev", "nc", "stub", "hmc", "mi", "eq", "ps", "v12", "tvs", "tvchk", "tvmul", "alt"))}
        bridge = f"B{T['ev']}+B{T['nc']}+B{T['stub']}+B{T['hmc']}-B{T['mi']}"
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{T['nop33']}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{T['tv']}/(1+wacc)^6"),
                 ("企業價值 EV（本業）", f"=B{T['pvx']}+B{T['pvtv']}"),
                 ("＋淨現金（資產負債表日；負值＝淨負債）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("＋現代汽車持股（市值打折後）", "=hmc_val"),
                 ("− 類債項目（非控制權益，帳面）", "=mi_v"),
                 ("股權價值", f"={bridge}"),
                 ("每股價值（評價日，韓元）", f"=MAX(0,B{T['eq']})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{T['ps']}*(1+ke)^t_tgt-payout*PL!F{R['eps']}"),
                 ("終值占 EV", f"=IF(B{T['ev']}>0,B{T['pvtv']}/B{T['ev']},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{T['ev']}>0,B{T['tvs']}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{T['tv']}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）",
                  f"=MAX(0,(B{T['pvx']}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{T['nc']}+B{T['stub']}+B{T['hmc']}-B{T['mi']})/sh_v*1000*(1+ke)^t_tgt-payout*PL!F{R['eps']}")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=T["v12"], ps=T["ps"], ev=T["ev"], eq=T["eq"], tvs=T["tvs"], alt=T["alt"], chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${T['v12']}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（權重見 In 頁，預設一半）＋ Comparable（同業前瞻 P/E 中位數 × 相對倍數係數 × 情境 FY2028 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁；含現代汽車持股（市值打折後）")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 情境 FY2028 EPS", [f"=pe_med*PL!H{PR[s]['eps']}" for s in SC],
                "取用年度 FY2028：目標價在 12 個月後，乘那時的未來 12 個月盈餘，與 DCF 同一時點；含權益法損益；同業分母見 In 頁 G 節")
    r_ca = vrow("Comparable（相對倍數調整後，進加權；統一口徑係數 1.00）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "rel_k＝1.00（本專案統一口徑）；自身歷史倍數法見下方對照列與 Sens 頁")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ Comparable 權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    RT = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
    r_tp = one("加權目標價（韓元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權；相對倍數調整後，進加權）", f"=E{r_ca}")
    r_cmpu = one("Comparable 目標價（情境加權；未調整，同業中位數直接套用）", f"=E{r_cu}", "不進加權；與上列的差＝相對倍數調整")
    r_cons = one("市場共識目標價（賣方；只作對照）", "=cons_tp", "只作對照（Interested-party）；出處見 In 頁 cons_tp")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", "=" + RT(f"B{r_up}"))
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（十億韓元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")      # 補充 7：跨頁範圍只在開頭寫一次工作表名
    V.cell(vr, 6, "FY2026–FY2030＝PL 頁 F–J 欄五格相加；只扣現金股利")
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
    r_shk = one("自身歷史倍數法的相對倍數係數（自身五年前瞻 P/E 中位數 ÷ 同業現行中位數）", "=pe_hist/pe_med", "分子為 FY2021–25 歷史、分母為現價日的倍數，不同期；只作敏感度")
    r_na = one("自身歷史倍數法時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_cmpu}*B{r_shk}")
    r_nau = one("自身歷史倍數法時的上檔空間", f"=B{r_na}/px-1")
    r_nar = one("自身歷史倍數法時的估值評等", "=" + RT(f"B{r_nau}"))
    r_flip = one("改用自身歷史倍數法是否翻轉評等", f'=IF(B{r_nar}=B{r_rt},"不翻轉","翻轉：由"&B{r_rt}&"變為"&B{r_nar})')
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{r_tp}/PL!H{PR['B']['eps']}", "分母：模型情境 B FY2028 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_y27 = one("對照：Comparable 改用 FY2027 EPS 時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*rel_k*pe_med*(" + "+".join(f"w_{s}*PL!G{PR[s]['eps']}" for s in SC) + ")", "少算一年的舊口徑；只作對照")
    r_nk = one("對照：同業去掉兩家 A 股（伯特利、拓普）時的加權目標價（韓元）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*rel_k*MEDIAN(pe_nxt,pe_den,pe_sha,pe_mando,pe_bwa,pe_aptv,pe_jtk)*(" + "+".join(f"w_{s}*PL!H{PR[s]['eps']}" for s in SC) + ")", "只作對照；評等見下一列")
    r_nkr = one("對照：同業去掉兩家 A 股時的上檔空間", f"=B{r_nk}/px-1", "+25% 以下為中立")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{PR['B']['eps']}", "分母：模型情境 B FY2026（前三季實績＋第四季假設）")
    r_pe2 = one("現行前瞻 P/E（資料商 NTM，換算至現價日）÷ 同業中位數", "=pe_self/pe_med", "只作對照")
    r_mul = one("進加權的 Comparable 倍數（同業中位數 × 相對倍數係數）", "=pe_med*rel_k")
    r_hps = one("現代汽車持股折價後每股價值（韓元；已含在 DCF）", "=hmc_val/sh_v*1000", "同一底層價值也透過權益法損益進 Comparable（個股模型原則第 10 節第 25 條）")
    r_hsh = one("現代汽車持股折價後價值占加權目標價（只計 DCF 腿）", f"=w_dcf*B{r_hps}/B{r_tp}")
    r_nps = one("淨現金每股（韓元；已含在 DCF）", "=dcf_nc/sh_v*1000")
    r_eqs = one("權益法損益占 FY2027 稅前利益（情境 B）", f"=PL!G{PR['B']['eqi']}/PL!G{PR['B']['pbt']}", "Comparable 腿對現代汽車獲利的依賴程度")
    r_hum = one("實體 AI：人形機器人致動器子列占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['hum']}/PL!J{PR['B']['rev']}")
    r_humop = one("實體 AI：子列占 FY2030 營業利益（情境 B；以模組及核心零件利益率計，作為占估值比重的代理）", f"=PL!J{PR['B']['hum']}*mdm_B/PL!J{PR['B']['op']}")
    r_pms = one("電動化＋零件製造營收量級（FY2025 研發費用 ÷ 公司所稱研發占比一成）占 FY2025 合併營收", "=rd_fy25/rd_ratio/h_rev_25", "實體 AI 相關（線控轉向與煞車、ADAS 感測）的寬口徑上限；兩條產品線分項金額未取得，以公司說法反推的粗估（Interested-party 比例），其中線控底盤與自駕感測的金額未揭露")
    r_ass = one("A/S 占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['c_as']}/PL!F{PR['B']['rev']}")
    r_aso = one("A/S 占 FY2027 營業利益（情境 B）", f"=PL!G{PR['B']['op_as']}/PL!G{PR['B']['op']}")
    r_mdo = one("模組及核心零件占 FY2027 營業利益（情境 B）", f"=PL!G{PR['B']['op_md']}/PL!G{PR['B']['op']}")
    r_ban = one("橫幅：評等邊界與相對倍數說明", f'="只看折現現金流為 "&TEXT(B{r_dcft},"#,##0")&" 韓元（含現代汽車持股打折後每股 "&TEXT(B{r_hps},"#,##0")&"）；本益比法直接套用同業倍數（統一口徑）計為 "&TEXT(B{r_cmpt},"#,##0")&" 韓元；若改用自身歷史倍數法，加權目標價 "&TEXT(B{r_na},"#,##0")&" 韓元，評等為"&B{r_nar}&"。距最近評等邊界 "&TEXT(B{r_dist},"0.0")&" 個百分點。"')
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_hum, r_humop, r_pms, r_ass, r_aso, r_mdo, r_nau, r_hsh, r_eqs): V[f"B{rr_}"].number_format = "0.0%"
    V[f"B{r_hum}"].number_format = "0.00%"; V[f"B{r_humop}"].number_format = "0.00%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_cons, r_px, r_na, r_hps, r_nps): V[f"B{rr_}"].number_format = "#,##0"
    V[f"B{r_shk}"].number_format = "0.000"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(y27=r_y27, nk=r_nk, nkr=r_nkr, tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, vg=r_vg, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk, hum=r_hum, humop=r_humop,
              pms=r_pms, ass=r_ass, aso=r_aso, mdo=r_mdo, na=r_na, shk=r_shk, nau=r_nau, nar=r_nar, flip=r_flip, mul=r_mul, ban=r_ban, hps=r_hps, hsh=r_hsh, nps=r_nps, eqs=r_eqs)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司目標、賣方預估對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或賣方", "差", "說明"])
    B_ = PR["B"]
    for i, (l, a, b_, n) in enumerate(RECON(B_), 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f'=IF(AND(ISNUMBER(B{i}),ISNUMBER(C{i})),B{i}-C{i},"未找到")'); RC.cell(i, 5, n)
    i = 3 + len(RECON(B_)) + 1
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
    SE.cell(sr + 1, 1, "說明：成長、利益率與權益法損益的情境專屬鍵只列情境 B 的低／高（＝情境 C／A 值）；情境 A／C 以「只看情境」案例呈現。相對倍數係數的高案＝1.00（不調整）。無區間的鍵不列案例。")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    f0 = lambda x: f"{x:,.0f}"
    rec = [(f"全球人形出貨 {y}（低／基準／高）", "4", "／".join(f0(l4(f"SHIP_{y}", s)) for s in "CBA"), "台/年", "全球、含小型機；A＝高、C＝低", f"{L4} 下游取數!C／D／E{_L4R[f'SHIP_{y}']}", "Derived", f"In ship_fy{str(y)[2:]}_C／_B／_A → PL 命題子列", "一致（照取）")
           for y in range(2028, 2033)]
    rec += [(f"全尺寸人形每台 BOM {y}（低出貨／基準／高出貨）", "4", "／".join(f0(l4(f"HUM_BOM_{y}", s)) for s in "CBA"), "美元/台", "全尺寸、硬體；學習曲線", f"{L4} 下游取數!C／D／E{_L4R[f'HUM_BOM_{y}']}", "Derived", f"In bom_fy{str(y)[2:]}_*", "一致（照取；中間年幾何插值）")
            for y in (2028, 2030, 2035)]
    rec += [("致動器占人形 BOM（低／基準／高）", "4", "／".join(f"{_l4[c + str(_L4R['HUM_ACT_SHARE'])].value:.1%}" for c in "CDE"), "%", "全尺寸", f"{L4} 下游取數!C／D／E{_L4R['HUM_ACT_SHARE']}", "Derived", "In act_sh（低／基準／高）", "一致（照取）"),
            ("人形每台零組件內容 2030（基準）", "6", "15,020", "美元/台", "不含運算、電池、結構、組裝", L6 + " 下游取數!C26", "Derived", "不進公式：本模型用線 4 的 BOM × 致動器占比（2030 基準約 19,750 美元／台）", "自設：致動器整組（含馬達、減速機、驅動、軸承）口徑較線 6 的零組件清單寬，故讀線 4；兩者差異列出供對照"),
            ("現代摩比斯供應占全球人形出貨比例", "4／6", "0.3%／1.5%／3%", "%", "Boston Dynamics Atlas 出貨占全球 × 現代摩比斯供應比例", "線模型份額頁未列 Boston Dynamics 或現代摩比斯", "Assumed", "In shr_C／_B／_A", "一致（線模型亦未取得）"),
            ("中國線控轉向（SBW）滲透率 2030（低／基準／高）", "1b", "15%／30%／40%", "%", "國內乘用車零售", L1 + " 下游取數!C40、D40、E40", "Derived", "不進公式", "未取用（列出供對照）：線 1b 只建中國市場，現代摩比斯的線控轉向與煞車定點、營收與中國占比未揭露；線控底盤含在零件製造的成長區間內"),
            ("中國 L3 滲透率 2030（低／基準／高）", "1b", "1%／4%／10%", "%", "車廠擔責 L3", L1 + " 下游取數!C35、D35、E35", "Derived", "不進公式", "未取用（同上）"),
            ("中國 SBW 市場 2030（基準）", "1b", "288.2", "億人民幣", "滲透率 × 價值 × 銷量", L1 + " 下游取數!D45", "Derived", "不進公式", "未取用（同上）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(rec) + 1
    RE.cell(i, 1, "實體 AI 分部比重（多角化公司；第四批補充第 5 點）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "數值", "說明"]); i += 1
    for lab, f, note in (("人形機器人致動器子列占 FY2030 合併營收（情境 B）", f"=Val!B{r_hum}", "模型輸出，非獨立證據；公司未揭露致動器營收"),
                         ("子列占 FY2030 營業利益（情境 B；占估值比重的代理）", f"=Val!B{r_humop}", "本模型不做分部加總估值；以營業利益占比代理占估值比重"),
                         ("電動化＋零件製造營收量級占 FY2025 合併營收（實體 AI 相關的寬口徑上限；粗估）", f"=Val!B{r_pms}", "＝FY2025 研發費用 ÷ 公司所稱「研發約占電動化與零件製造營收一成」÷ 合併營收；含電池系統、馬達、底盤、轉向、煞車、安全氣囊、車燈、電子零件全部；其中線控轉向與煞車、ADAS 感測的金額未揭露"),
                         ("A/S 占 FY2026 合併營收（情境 B）", f"=Val!B{r_ass}", "非實體 AI"),
                         ("A/S 占 FY2027 營業利益（情境 B）", f"=Val!B{r_aso}", "非實體 AI；評等主要由本分部的利益率決定"),
                         ("現代汽車持股折價後價值占加權目標價（只計 DCF 腿）", f"=Val!B{r_hsh}", "非實體 AI；第二個決定評等的項目（持股折價為 Assumed）")):
        RE.cell(i, 1, lab); RE.cell(i, 2, f).number_format = "0.00%"; RE.cell(i, 3, note); i += 1
    RE.cell(i, 1, "結論：實體 AI 相關營收占合併營收遠低於一半（嚴格定義的人形致動器子列不到 1%；寬口徑的電動化＋零件製造全部粗估約三成，且其中多數是電池系統與傳統零件）；評等主要由 A/S 的營業利益率、現代汽車持股的折價與相對倍數決定，不由實體 AI 決定。")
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
    RD["A1"] = f"Hyundai Mobis 現代摩比斯（012330.KS）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="' + ASOF + '；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：現代摩比斯的股價由三件事決定——A/S（售後零件）這個占營業利益絕大部分的高毛利業務能否維持利益率、模組及核心零件（電動化、零件製造、模組組裝）能否由接近損益兩平轉為穩定獲利、以及市場對現代汽車持股與集團內供應結構給多少折價；線控底盤與人形機器人致動器（Boston Dynamics Atlas）目前規模小，是選擇權而非承重項"
    RD["A4"] = (f'="在 A/S 營業利益率 "&TEXT(asm_B,"0.0%")&"、模組及核心零件營業利益率 "&TEXT(mdm_B,"0.0%")&"、權益法損益每年 "&TEXT(eqi_B,"#,##0")&" 十億韓元、現代汽車持股折價 "&TEXT(hold_disc,"0%")&"、Comparable 倍數 "&TEXT(Val!B{r_mul},"0.0")&" 倍（同業中位數 "&TEXT(pe_med,"0.0")&" 倍 × 相對倍數係數 "&TEXT(rel_k,"0.00")&"）的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。改用自身歷史倍數法（係數 "&TEXT(Val!B{r_shk},"0.00")&"）時加權目標價 "&TEXT(Val!B{r_na},"#,##0")&" 韓元（"&TEXT(Val!B{r_nau},"+0.0%;-0.0%")&"），評等為"&Val!B{r_nar}&"："&Val!B{r_flip}'
    RD["A6"] = FAIL
    RD["A7"] = "範圍：讀線 4（人形出貨、每台 BOM、致動器占比）；線 1b（中國線控轉向與 L3 滲透率）與線 6（人形每台零組件內容）只列對照、不進公式；不讀 Siliconomics／Tokenomics／Wattonomics（算力線）。實體 AI 相關營收占比低（多角化公司），照建整家模型。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="命題回覆：問：A/S 的高利益率與現代汽車持股能否支持高於現價的目標價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"#,##0")&" 韓元，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍，公司自身歷年前瞻本益比中位數 "&TEXT(pe_hist,"0.0")&" 倍、同業中位數 "&TEXT(pe_med,"0.0")&" 倍；淨現金每股 "&TEXT(Val!B{r_nps},"#,##0")&" 韓元、現代汽車持股打折後每股 "&TEXT(Val!B{r_hps},"#,##0")&" 韓元；加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元，"&Val!B{r_rt}&"。問：實體 AI 有多重要？答：情境 B FY2030 人形致動器子列只占合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"；電動化＋零件製造全部（寬口徑上限，粗估）占 FY2025 營收約 "&TEXT(Val!B{r_pms},"0%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="實體 AI 比重（多角化公司）：人形機器人致動器子列占 FY2030 合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"、占營業利益 "&TEXT(Val!B{r_humop},"0.00%")&"（占估值比重的代理）；寬口徑上限＝電動化＋零件製造全部（含線控底盤、ADAS 感測，金額未揭露；粗估）占 FY2025 營收約 "&TEXT(Val!B{r_pms},"0%")&"。評等主要由 A/S（占營收 "&TEXT(Val!B{r_ass},"0%")&"、占 FY2027 營業利益 "&TEXT(Val!B{r_aso},"0%")&"）、現代汽車持股（折價後占加權目標價 "&TEXT(Val!B{r_hsh},"0%")&"）與相對倍數決定，不由實體 AI 決定。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 文字區塊（Recon、Risk、Sources、README 用） ----------------
ASOF = "資料截止日 2026-11-29（財報為 2026 年第三季業績，2026-10-30 公告）"
FAIL = ("失效條件（可觀察）：A/S 營業利益率連續兩季低於 22% 或高於 27%（基準 24.5%）；模組及核心零件連續兩季營業虧損，或年度營業利益率超過 1.5%（基準 0.5%）；"
        "現代汽車季度歸屬母公司淨利續降，使權益法損益年化低於 7,000 億韓元（基準 1.1 兆）；集團治理改組導致現代汽車持股處分、交換或價值重估")
NOT_DONE = ("歷史財務來自資料商轉載的法定財報與公司業績公告的媒體轉述，DART 事業報告書原文未逐項核對；資產負債表為 2026-06-30（第三季底未取得）；"
            "模組及核心零件之下的三條產品線（電動化、零件製造、模組組裝）分項金額未取得，以單列建模；FY2023 分部營收未取得；2026 年第二季分部營收為推導值（A/S 營業利益 ÷ 公告利益率 27.3%）；"
            "線控轉向與煞車、ADAS 感測的營收與定點未揭露，不另建命題子列（含在既有產品成長區間內）；人形致動器單價與營收目標未揭露，供應占比用 Assumed 區間；"
            "現代汽車以外的持股（Hyundai AutoEver、Hyundai E&C、Boston Dynamics 相關等）未計入；庫藏股買回未建模；主要客戶占比原文未取得；同業 9 家口徑混合、報價日不一，同業歷史倍數未取得；"
            "HL 萬都、BorgWarner、Aptiv、捷太格特以最新收盤換算，分母停在資料商頁面日；現代威亞、Aisin、Magna 沒有可標日期的倍數，未納入")
HIST_NOTE = "FY2023 分部營收未取得（PL 與 Q 頁標「未取得」）；FY2024 A/S 營收由 FY2025 年增率反推、模組及核心零件為殘差。"
LIMITS = "\n".join("- " + x for x in (
    "DART 事業報告書（主要客戶占比、分部損益明細、持股明細、潛在稀釋證券）未查：本輪以資料商與媒體轉述的公司公告為主。",
    "三條產品線（電動化、零件製造、模組組裝）的分項營收未取得；實體 AI 寬口徑比重以「研發約占電動化＋零件製造營收一成」的公司說法反推（Interested-party，粗估）。",
    "資產負債表為 2026-06-30；評價日淨現金以下半年 FCFF（Stub）調整，下半年股利與庫藏股買回未扣（量級約每股數千韓元）。",
    "第三季財報後的賣方第四季與 FY2027 預估未找到；Recon 頁的賣方數字為年初或第三季財報前的舊值，只作歷史對照。",
    "無風險利率沿用 LG Innotek 模型所引 2026-11-23 值（距股價日 1 個交易日）；國家風險溢酬未回原文核對。",
    "β 與電裝前瞻 P/E 沿用耐世特模型所引資料商頁面（2026-10-20、2026-11-13），本模型未重新讀取。",
    "權益法損益（主要為現代汽車持股）同時進 Comparable（透過 EPS）與 DCF（持股市值打折）：兩條腿對同一底層價值的計入方式不同，相對倍數與持股折價的假設會互相抵換，不能分開解讀。",
    "Boston Dynamics Atlas 量產與致動器供應目標為發行公司與集團說法（Interested-party），單價、年度營收目標、客戶外部銷售均未揭露。"))
def RECON(B_):
    return [("FY2026 前三季合併營業利益（三季相加 vs 媒體所載累計值）", "=act_9m_opi", 2691.9, "Sateconomy 2026-10-30：前三季累計 2 兆 6,919 億韓元（兩條路徑皆為公司公告，非獨立；只核對加總）"),
            ("FY2026 合併營業利益 vs 賣方 2026 年 1 月預估（3.8–3.9 兆韓元中點）", f"=PL!F{B_['op']}", "=cs_op26", "賣方（Interested-party；年初預估，逾期，只作對照）"),
            ("FY2027 合併營業利益率 vs 公司 2027 年目標（最高 6%）", f"=PL!G{B_['opm']}", "=gd_opm27", "公司 2024 年 11 月 Investor Day 目標（Interested-party）；模型基準遠低於目標：模組及核心零件目前接近損益兩平"),
            ("FY2026 A/S 營業利益率 vs 前三季實績（A/S 營業利益 ÷ A/S 營收）", f"=PL!F{B_['asm']}", "=act_9m_asop/act_9m_as", "第四季以前三季利益率計，兩者應相等（只作拆分顯示）"),
            ("加權目標價 vs 賣方平均目標價（韓元）", "=tp", "=cons_tp", "FnGuide 彙整 2026-10-10（第三季財報前；Interested-party，只作對照）"),
            ("現價 ÷ 情境 B FY2027 EPS vs 資料商現行前瞻 P/E（倍）", f"=px/PL!G{B_['eps']}", "=pe_self", "資料商 NTM 為第三季財報前頁面（按現價日股價換算）；口徑不同（NTM vs FY2027）")]
RISKS = [("現代、起亞為主要客戶（集團內供應為主；占比原文未取得）", "部分（尾端事件案例：模組及核心零件既有營收 FY2027 起一次性 −10%）", "基準不含；列為尾端敏感度", "事業報告書主要客戶占比、現代與起亞全球產量"),
         ("韓元升值：每 10 韓元影響年營業利益約 320 億韓元（公司敏感度，Interested-party）", "部分（2026 年第四季營業利益與 A/S 利益率的情境區間）", "未建逐季匯率模型", "美元兌韓元季均值、A/S 營業利益率"),
         ("現代汽車獲利下滑：權益法損益占稅前利益約三成", "是（權益法損益情境 700／1,100／1,500）", "第三季淨利年減 35.7% 的主因之一", "現代汽車季度淨利、Mobis 季報權益法損益"),
         ("美國關稅（零件關稅 25% → 15%）與北美 A/S 定價", "部分（A/S 利益率區間）", "關稅政策變動無法預測", "A/S 季度利益率、美國關稅公告"),
         ("集團治理結構改組（循環持股解消、現代汽車持股處分或交換）", "部分（持股折價區間 0–50%）", "時點與方式無法預測，可能雙向影響", "集團公告、公平交易委員會規範"),
         ("電動化需求放緩與歐洲新廠稼動（斯洛伐克、西班牙）", "部分（模組及核心零件成長與利益率區間）", "電動化分項金額未取得", "現代、起亞電動車產量；電動化產品線營收"),
         ("人形致動器量產時點與規模（Boston Dynamics Atlas）", "是（命題子列，供應占比 0.3–3%）", "公司未揭露單價與營收目標；結論不靠它", "Atlas 量產與部署台數、美國致動器廠投資公告"),
         ("資產負債表為 2026-06-30（第三季底未取得）", "否", "評價日淨現金可能與 6 月底不同；以下半年自由現金流（Stub）調整", "第三季報告書")]
SRC_LIST = [SAI, SAB, SAC, SAR, BP25, BL25, BW25, DS24, BW1, ST1, NQ2, BW3, SE3, KH3, HE3, IN24, HMS, QT1, YCL, KTB, L4 + "（下游取數）", L1 + "（下游取數；只列對照）", L6 + "（下游取數；只列對照）",
            NXB + "（In 頁同業資料商倍數與 β）", NXT + "（情境 B FY2027 EPS）", BTH + "（現價 ÷ 情境 B FY2027 EPS）", TUO + "（情境 B FY2027 EPS）", "physical_ai/map/profiles/012330.md（公司檔案；背景）"]


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_hyundai_mobis")
    os.makedirs(d, exist_ok=True)
    return "file://" + d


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
                subprocess.run(["pkill", "-f", "lo_hyundai_mobis"])
                if attempt == 1: raise
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]


def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)
    d["px"] = next(r[4].value for r in wb["In"].iter_rows() if r[0].value == "px")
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
    d = tempfile.mkdtemp(prefix="mob_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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
    return hashlib.sha1(json.dumps([r for r in ROWS] + [HR, QSEG, QREV, QOP, QASOP], ensure_ascii=False, default=str).encode()).hexdigest()[:10]


def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


BETA_B = statistics.median([0.67 * 1.36 + 0.33, 0.67 * statistics.median([0.61, 0.53, 0.67, 0.80]) + 0.33])
PE_HIST = statistics.median([7.37, 5.75, 5.46, 4.92, 7.84])     # 與 In 頁 pe_hist 一致
FXB = {"beta": BETA_B, "pe_hist": PE_HIST, "rel_k": 1.0}
FXLO = {"beta": BETA_B - 0.3}
FXHI = {"beta": BETA_B + 0.3}
CASES = ([(f"{fam}_{k}_B", f"{SEGN[k]}營收年增 {yl}（B）") for fam, yl in (("gq4", "2026 年第四季"), ("gnx", "FY2027"), ("glt", "FY2028–32")) for k, _ in SEGS] +
         [("q4op_B", "2026 年第四季營業利益（B）"), ("tail_hmg", "尾端事件：現代、起亞產量或採購變動（模組及核心零件既有營收）"),
          ("shr_B", "人形致動器供應占全球人形出貨比例（B）"), ("ramp_fy28", "子列爬坡 FY2028"), ("act_sh", "致動器占人形 BOM（線 4）"), ("fx_usd", "韓元兌美元（子列換算）"),
          ("mdm_B", "模組及核心零件營業利益率（B）"), ("asm_B", "A/S 營業利益率（B）"), ("eqi_B", "權益法損益 FY2027 起（B）"),
          ("nonop_q4", "2026 年第四季業外收支"), ("oth_run", "其他業外收支 FY2027 起"), ("tax_w", "有效稅率"),
          ("da_fy26", "折舊攤銷 FY2026"), ("capex_fy26", "資本支出 FY2026"), ("fc_da", "折舊 ÷ 營收"), ("cx_near", "資本支出 ÷ 營收 FY2027–28"), ("cx_long", "資本支出 ÷ 營收 FY2029 起"),
          ("fc_wc", "營運資金 ÷ 營收增量"), ("payout", "現金股利支付率"), ("hold_disc", "現代汽車持股折價"), ("cash_v", "淨現金口徑（低＝賣方估的年底淨現金）"), ("app_amt", "股份收購請求總額"), ("app_px", "每股收購價"), ("app_y", "收購現金原本的收益率"),
          ("crp", "國家風險溢酬"), ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"),
          ("pe_med", "同業前瞻 P/E 中位數"), ("pe_hist", "自身歷史倍數法：自身前瞻 P/E 取五年最低／最高"), ("rel_k", "自身歷史倍數法（相對倍數係數＝自身五年中位數 ÷ 同業中位數）")])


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
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = num(k, side)
            if v is None: continue
            b_ = num(k, "base")
            if isinstance(b_, (int, float)) and isinstance(v, (int, float)) and abs(v - b_) < 1e-12: continue
            ov = {k: v}
            if k == "pe_med": ov["rel_k"] = FXB["rel_k"]          # 只動同業中位數，相對倍數係數維持基準值
            if k == "pe_hist": ov = {"pe_hist": v, "rel_k": "=pe_hist/pe_med"}   # 自身歷史倍數法：係數＝自身歷史 P/E ÷ 同業中位數
            tag = f"{k}_{side}"; jobs.append((tag, ov)); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v}" if isinstance(v, str) else f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] / base["px"] - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("asm_B", in_val("asm_B", "base"), 0.0, 0.48, "情境 B A/S 營業利益率 FY2027 起（其他不變，整本重算；情境 A／C 不動）"),
                                    ("hold_disc", in_val("hold_disc", "base"), -1.0, 1.0, "現代汽車持股折價（只影響 DCF；1.00＝持股價值為零，負值＝溢價）"),
                                    ("rel_k", FXB["rel_k"], 0.0, 3.0, "相對倍數係數（Comparable；DCF 不受影響；1.00＝直接套用同業中位數）")):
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
    tmp = tempfile.mkdtemp(prefix="mobf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"hyundai_mobis-{VER}-{fingerprint()}"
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
    # 補充 7：收支關卡公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加
    gate = []
    for j, s in enumerate(SC):
        L = "BCD"[j]; f = wbf["Val"][f"{L}{VR['gate']}"].value; v = wbv["Val"][f"{L}{VR['gate']}"].value
        five = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        okf = bool(re.fullmatch(r"=SUM\(PL!F(\d+):J\1\)", f)); okv = abs(v - five) < 1e-6
        gate.append(f"情境 {s}：公式 `{f}`（{'寫法正確' if okf else '寫法有誤'}），數值 {v:,.1f}，PL 頁 F–J 五格相加 {five:,.1f}（{'相等' if okv else '不相等'}）")
        assert okf and okv, gate
    gate_txt = "；".join(gate); print("收支關卡檢查", gate_txt)
    xr = [(ws.title, c.coordinate, c.value) for ws in wbf for row in ws.iter_rows() for c in row
          if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"![A-Z]+\d+:[A-Za-z一-龥]+!?\d", c.value)]
    xr2 = [(ws.title, c.coordinate, c.value) for ws in wbf for row in ws.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith("=") and re.search(r":(PL|In|Val|DCF|Hist|Q|Sens|Recon)\d", c.value)]
    print("跨頁範圍寫法掃描（結尾為工作表名接數字）", len(xr2), xr2[:5]); assert not xr2
    gate_txt += f"。全本公式掃描：範圍結尾為工作表名接數字者 {len(xr2)} 格。"
    segs = [("Module and Core Parts", "模組及核心零件營收", Q9["md"]), ("After-sales Service Parts (A/S)", "A/S 營收", Q9["as"])]
    json.dump(dict(company="hyundai_mobis", ticker="012330.KS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年前三季", value=round(v, 1), unit="十億韓元", source="公司各季業績公告（媒體轉述）：" + BW1 + "；" + NQ2 + "；" + BW3 + "；第二季分部營收為推導值（A/S 營業利益 ÷ 公告利益率）") for n, l, v in segs],
                   sublines=[dict(parent="Module and Core Parts", labels=LAB[0:2])],
                   check_labels=[LAB[5], LAB[6]],
                   note="官方報告分部為模組及核心零件、A/S 兩類；公司在業績簡報揭露模組及核心零件之下的三條產品線（電動化、零件製造、模組組裝），但本輪取得的資料沒有分項金額，故以「既有產品」單列建模。PL 營收列用兩分部；模組及核心零件之下分「既有產品」與「人形機器人致動器」命題子列（線 4 出貨 × 供應占比 × 致動器內容，FY2027 以前為 0），兩子列合計等於模組及核心零件。FY2023 分部營收未取得。歷史值以億韓元揭露，分部合計與合併營收的差在四捨五入範圍內（Q 頁列出未四捨五入差額）。"),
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
    for cmd in (["physical_ai/hyundai_mobis/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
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
    _pr = [r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == 'pe_med'][0]; D_lo, D_hi = I[f'D{_pr}'].value, I[f'F{_pr}'].value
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
    base_rt = g(f"B{VR['rt']}")
    diff = [c for c in sens["cases"] if c["rt"] != base_rt]
    difft = "；".join(f"{c['drv']}（{c['rt']}，{f0(c['tp'])}）" for c in diff) if diff else "無"
    case = lambda key, suf: next(c for c in sens['cases'] if c['key'] == key and (suf is None or c['drv'].endswith(suf)))
    cC = case("w_C", None); cA = case("w_A", None); cAl = case("asm_B", "（低）"); cAh = case("asm_B", "（高）"); cHl = case("hold_disc", "（低）"); cHh = case("hold_disc", "（高）"); cPl = case("pe_hist", "（低）"); cPh = case("pe_hist", "（高）")
    tvs = D[f"B{DR['B']['tvs']}"].value
    YS = range(2023, 2033)
    chk = "\n".join(f"- `{n}`：{m}" for n, m in results)
    gr = lambda fam: "、".join(f"{SEGN[k]} {in_val(f'{fam}_{k}_A','base'):+.0%}／{in_val(f'{fam}_{k}_B','base'):+.0%}／{in_val(f'{fam}_{k}_C','base'):+.0%}" for k, _ in SEGS)
    txt = f"""# physical_ai/hyundai_mobis — Hyundai Mobis 現代摩比斯（012330.KS）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

韓國交易所上市；報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。本 README 的數字由 `build_hyundai_mobis.py` 從重算後的成品讀出產生，不手寫。本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`）。

**多角化公司（先看這裡）：** {RD['A9'].value.replace('實體 AI 比重（多角化公司）：', '')}

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** {NOT_DONE}

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**讀法：** 現價 {f0(px)} 韓元為模型情境 B FY2026 EPS 的 {g(f"B{VR['pe0']}"):.1f} 倍、FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍；公司自身歷年前瞻 P/E 中位數 {inv('pe_hist'):.1f} 倍，同業 9 家中位數 {inv('pe_med'):.1f} 倍。DCF（WACC／ke／g／RONIC＝{g(f"B{VR['wk']}")}）單獨為 {f0(dcf)} 韓元（{pc(dcf/px-1)}），其中淨現金每股 {f0(g(f"B{VR['nps']}"))} 韓元、現代汽車持股打折後每股 {f0(g(f"B{VR['hps']}"))} 韓元（占加權目標價 {g(f"B{VR['hsh']}")*100:.0f}%，只計 DCF 腿）；權益法損益占情境 B FY2027 稅前利益 {g(f"B{VR['eqs']}")*100:.0f}%，所以 Comparable 腿同樣依賴現代汽車的獲利。結論主要建立在 Assumed 的分部利益率、權益法損益水準與持股折價，以及同業倍數（相對倍數係數依本專案統一口徑取 1.00）上；人形機器人致動器子列（情境 B FY2030 占營收 {g(f"B{VR['hum']}")*100:.2f}%）不是承重項。

**證據邊界：** (1) 相對倍數：基準依本專案統一口徑直接套用同業中位數（係數 1.00）；改用自身歷史倍數法（係數 {g(f"B{VR['shk']}"):.2f}＝自身五年中位數 {inv('pe_hist'):.2f} 倍 ÷ 同業中位數，分子分母不同期）時加權目標價 {f0(g(f"B{VR['na']}"))} 韓元（{pc(g(f"B{VR['nau']}"))}），評等為{g(f"B{VR['nar']}")}（{g(f"B{VR['flip']}")}）；自身歷史本益比取五年最低 {in_val('pe_hist','lo'):.2f}／最高 {in_val('pe_hist','hi'):.2f} 倍時 {f0(cPl['tp'])}（{cPl['rt']}）／{f0(cPh['tp'])}（{cPh['rt']}）。(2) A/S 營業利益率 {inv('asm_B')*100:.1f}% 取 {inv('asm_C')*100:.1f}%／{inv('asm_A')*100:.1f}% 時加權目標價 {f0(cAl['tp'])}（{cAl['rt']}）／{f0(cAh['tp'])}（{cAh['rt']}）。(3) 現代汽車持股折價 {inv('hold_disc')*100:.0f}% 取 0%／50% 時 {f0(cHl['tp'])}（{cHl['rt']}）／{f0(cHh['tp'])}（{cHh['rt']}）。(4) 只看情境 C：{f0(cC['tp'])} 韓元（{pc(cC['tp']/px-1)}，{cC['rt']}）；只看情境 A：{f0(cA['tp'])} 韓元（{pc(cA['tp']/px-1)}，{cA['rt']}）。(5) 情境 B 終值占本業 EV {tvs*100:.0f}%。全部 {len(sens['cases'])} 個敏感度案例中，評等與基準（{base_rt}）不同者 {len(diff)} 個：{difft}。

## 估值（評價日 2026-12-31；目標時點約 12 個月；韓元）
| 情境 | DCF（推到 12 個月後） | Comparable 未調整（同業 P/E × FY2028 EPS） | Comparable 調整後（進加權） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，十億韓元） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 韓元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(px)}（{str(inv("px_date"))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{base_rt}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"B{VR['vg']}"):,.0f} 十億韓元）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF 50%＋Comparable 50%。DCF 的股權價值＝本業 EV＋淨現金＋Stub 期現金流＋現代汽車持股（{inv('hmc_sh'):.3f} 百萬股 × {f0(inv('hmc_px'))} 韓元 ×（1 − 折價 {inv('hold_disc')*100:.0f}%））− 非控制權益。其他上市與未上市持股（Hyundai AutoEver、Hyundai E&C、HMG Global／Boston Dynamics 等）未計入：持股數與報價未取得。
- Comparable＝同業 9 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍（區間 {D_lo:.1f}–{D_hi:.1f} 倍）× 相對倍數係數 {inv('rel_k'):.2f}（本專案統一口徑；實際以 {g(f"B{VR['mul']}"):.2f} 倍計）× 各情境 FY2028 EPS（含權益法損益）。原做法（係數＝自身 FY2021–25 前瞻 P/E 中位數 {inv('pe_hist'):.2f} ÷ 同業現行中位數＝{g(f"B{VR['shk']}"):.2f}）分子分母不同期，改名「自身歷史倍數法」，只作敏感度。**Comparable 取用年度：FY2028**，與 DCF 推到同一時點；照舊用 FY2027 是 {f0(g(f"B{VR['y27']}"))} 韓元（{pc(g(f"B{VR['y27']}")/px-1)}）。去掉兩家 A 股（伯特利、拓普）則是 {f0(g(f"B{VR['nk']}"))} 韓元（{pc(g(f"B{VR['nkr']}"))}），評等變成中立。
- 同業倍數口徑：耐世特 {inv('pe_nxt'):.1f} 倍（收盤 ÷ 耐世特模型 `physical_ai/nexteer/README.md` 情境 B FY2027 EPS 0.0576 美元）；伯特利 {inv('pe_bth'):.1f} 倍（`physical_ai/bethel/README.md` 所列現價 ÷ 情境 B FY2027 EPS）；拓普 {inv('pe_tuo'):.1f} 倍（收盤 ÷ 拓普模型 `physical_ai/tuopu/README.md` 情境 B FY2027 EPS 1.84 元）；電裝 {inv('pe_den'):.1f} 倍為資料商 NTM（沿用耐世特模型 In 頁所引 2026-10-20 頁面值，換算到 2026-11-20 收盤）。HL 萬都 {inv('pe_mando'):.1f}、BorgWarner {inv('pe_bwa'):.1f}、Aptiv {inv('pe_aptv'):.1f}、捷太格特 {inv('pe_jtk'):.1f} 倍為資料商頁面值以最新收盤換算（分母停在 2026-10-27 到 12-18）。外部對照：第三方彙整稱四家韓國券商給現代摩比斯的目標倍數是 9.4–12 倍（https://alphadistill.com/report/4329.md，2026-11-27）。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2028 EPS）{g(f"B{VR['pe']}"):.1f} 倍。

## 營收與標準損益（情境 B，十億韓元；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 模組及核心零件：既有產品 | {yr('B','c_mdx')} |
| 人形機器人致動器（命題子列） | {yr('B','hum')} |
| 模組及核心零件 | {yr('B','c_md')} |
| A/S | {yr('B','c_as')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 　其中模組及核心零件 | {yr('B','op_md')} |
| 　其中 A/S | {yr('B','op_as')} |
| 業外收支淨額 | {yr('B','nonop')} |
| 　其中權益法損益 | {yr('B','eqi')} |
| 稅後淨利 | {yr('B','ni')} |
| EPS（韓元） | {yr('B','eps','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |

- FY2027 起營業利益＝模組及核心零件營收 × 利益率＋A/S 營收 × 利益率；毛利＝營業利益＋營業費用（營業費用率 × 營收），毛利率是推導值。業外＝權益法損益（情境輸入）＋其他業外。
- FY2023–25 的 FCFF 列為空（歷史現金流見 Hist 頁）。{HIST_NOTE}

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 產品線營收年增（情境 A／B／C；韓元口徑；全部 Assumed）：2026 年第四季 {gr('gq4')}；FY2027 {gr('gnx')}；FY2028–32 每年 {gr('glt')}。
- 利益率（A／B／C）：A/S {inv('asm_A')*100:.1f}%／{inv('asm_B')*100:.1f}%／{inv('asm_C')*100:.1f}%；模組及核心零件 {inv('mdm_A')*100:.1f}%／{inv('mdm_B')*100:.1f}%／{inv('mdm_C')*100:.1f}%；2026 年第四季營業利益 {f0(inv('q4op_A'))}／{f0(inv('q4op_B'))}／{f0(inv('q4op_C'))}。權益法損益 FY2027 起每年 {f0(inv('eqi_A'))}／{f0(inv('eqi_B'))}／{f0(inv('eqi_C'))}。
- 人形致動器子列（FY2028 起）：線 4 全球人形出貨（C／B／A＝低／基準／高）× 供應占比 {inv('shr_C')*100:.1f}%／{inv('shr_B')*100:.1f}%／{inv('shr_A')*100:.1f}% × 線 4 每台 BOM × 致動器占 BOM {inv('act_sh')*100:.1f}% × {inv('fx_usd'):,.2f} 韓元／美元；FY2028 乘爬坡 {inv('ramp_fy28')*100:.0f}%。
- 現金流：折舊 ÷ 營收 {inv('fc_da')*100:.1f}%、資本支出 ÷ 營收 FY2027–28 {inv('cx_near')*100:.1f}%、FY2029 起 {inv('cx_long')*100:.1f}%、營運資金 ÷ 營收增量 {inv('fc_wc')*100:.0f}%、稅率 {inv('tax_w')*100:.1f}%、其他業外每年 {f0(inv('oth_run'))}、現金股利支付率 {inv('payout')*100:.0f}%（每年例行的庫藏股買回未建模；2026-12 的 1.6 兆韓元股份收購請求已計入）。
- 折現：rf {inv('rf')*100:.2f}%、β {inv('beta'):.3f}、ERP 5%、CRP 0.6%、g＝MIN(3%, rf)、RONIC＝WACC。股數 {inv('sh_v'):,.2f} 百萬股；淨現金 {D['B10'].value:,.0f} 十億韓元；現代汽車持股折價後 {D['B12'].value:,.0f} 十億韓元。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| A/S 營業利益率（asm） | 每季業績公告的 A/S 營收與營業利益；美國關稅與匯率對 A/S 售價的影響 |
| 模組及核心零件營業利益率（mdm） | 每季模組及核心零件營業利益（已連續兩季獲利）；電動化營收與現代、起亞電動車產量 |
| 權益法損益（eqi） | 現代汽車每季歸屬母公司淨利 × 持股比例；季報權益法損益 |
| 現代汽車持股折價（hold_disc） | 集團治理結構改組公告、持股處分或交換；現價相對（本業價值＋淨現金）的隱含折價 |
| 相對倍數係數（rel_k，統一口徑 1.00；自身歷史倍數法為敏感度） | 現代摩比斯前瞻 P/E 相對同業的比值 |
| 人形致動器供應占比（shr） | 公司是否揭露機器人零件營收；Atlas 量產與部署台數公告 |

{RD['A6'].value}。重判觸發：2026 年第四季業績（約 2027-01 下旬）、2026 年事業報告書（分部損益、主要客戶占比、持股明細）、集團治理結構改組、同業倍數明顯變動。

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
- 線 4（人形）：全球人形出貨 2028–2032 低／基準／高（下游取數 SHIP_2028–SHIP_2032）、全尺寸每台 BOM 2028／2030／2035（HUM_BOM_*）、致動器占 BOM（HUM_ACT_SHARE）→ In 頁 ship_*、bom_*、act_sh，建置時直接讀線模型成品，照取；中間年 BOM 以幾何插值。
- 與線模型不一致（自設）：(1) 供應占比（現代摩比斯供應致動器的人形占全球出貨）線模型未取得，本模型以 0.3%／1.5%／3% 區間自設（Assumed）；(2) 每台致動器內容用線 4 的 BOM × 致動器占比，不用線 6 的「人形每台零組件內容」（口徑較窄），兩者並列在對帳頁。
- 線 1b（智慧車）：中國線控轉向滲透率、L3 滲透率、中國線控轉向市場只列對照、不進公式——線 1b 只建中國市場，現代摩比斯的線控轉向與煞車定點、營收與中國占比未揭露，線控底盤含在零件製造的成長區間內。

## 限制與未取得資料
{LIMITS}

## 核對結果（建置時自動執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{scan}
- 收支關卡公式檢查（工作單補充 7）：{gate_txt}

## 檔案
- `build_hyundai_mobis.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，並跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.2（2026-12-24）：(1) 接上每週換價，現價與同業倍數換到 {str(inv("px_date"))[:10]}（{f0(px)} 韓元）；(2) 計入反對分割股東的股份收購請求約 1.6 兆韓元（淨現金減少、註銷約 392 萬股、少掉的利息）；(3) 同業由 4 家補到 9 家，中位數由 14.8 降到 {inv('pe_med'):.1f} 倍；(4) 同業比較由 FY2027 改乘 FY2028 每股盈餘。加權目標價 {f0(tp)}、上檔 {pc(up)}、{g(f"B{VR['rec']}")}。
- v0.1（2026-11-29）：初版；現價 323,000 韓元（2026-11-20 收盤）；加權目標價 582,913、上檔 +80.5%、強力買進。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--finish":     # 只重建成品與展示層（沿用既有 sens.json 與反解）
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        finish(sens, sens["revs"])
    else:
        main()
