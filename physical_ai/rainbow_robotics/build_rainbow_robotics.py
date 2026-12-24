# Rainbow Robotics（레인보우로보틱스，277810.KQ）個股模型 v0.2 — AI實體應用 Project（線 2b 人形機器人：輪式雙臂移動機器人；線 2a 工業機器人：協作）
# 用法：python3 physical_ai/rainbow_robotics/build_rainbow_robotics.py
#   → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、sens.json、segments.json、HTML，並跑核對程式
#   --base-only 只算基準並列印；--post 沿用 sens.json 只重跑展示層、核對與 README
# 會計年度＝曆年（12 月決算；K-IFRS 合併）。金額：十億韓元（₩B）；股數：百萬股；EPS、股價與目標價：韓元。
# 結構：README、In、Hist、PL（三情境：命題模組→產品類別營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數：全球人形出貨與全尺寸售價路徑讀 physical_ai/lines/humanoid/dist/ 的「下游取數」頁；全球協作機器人裝機讀
#   physical_ai/lines/industrial_robot/dist/ 的「下游取數」頁（依代號取數，值抄入「對帳」頁並寫明儲存格）。
# 本工作適用《高不確定性預估工作原則》（docs/plan/高不確定性預估工作原則.md）：營收規模小、估值倍數高；超出已揭露實績的出貨占比、
#   毛利率、費用路徑一律標 Assumed 並給區間，結論寫成條件式並反解「現價隱含什麼」。
import sys, os, json, subprocess, shutil, hashlib, tempfile, glob
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261224"
NAME = f"{DATE}_RainbowRobotics個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
TMP = os.path.join(tempfile.gettempdir(), "rbr_build")
LO = ["soffice", "-env:UserInstallation=file://" + os.path.join(tempfile.gettempdir(), "lo_rbr_profile"), "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
LINE_COL = {"A": "E", "B": "D", "C": "C"}   # 對帳頁欄：C 線低、D 線基準、E 線高 → 本模型情境 C／B／A

# ---------------- 出處 ----------------
SA = "stockanalysis.com（資料商；S&P Global 彙整法定財報；讀取 2026-11-29）"
SA_IS = SA + " 損益表頁 https://stockanalysis.com/quote/kosdaq/277810/financials/income-statement/"
SA_BS = SA + " 資產負債表頁（最新欄 2026-06-30）https://stockanalysis.com/quote/kosdaq/277810/financials/balance-sheet/"
SA_CF = SA + " 現金流量表頁 https://stockanalysis.com/quote/kosdaq/277810/financials/cash-flow-statement/"
SA_Q = SA + " 季度損益頁 https://stockanalysis.com/quote/kosdaq/277810/financials/?p=quarterly"
SA_ST = SA + " statistics 頁 https://stockanalysis.com/quote/kosdaq/277810/statistics/"
ZD1 = "ZDNet Korea 2026-11-16（引第 3 季分期報告）：第 3 季營收 139 億韓元（+29.9%）、營業損失 18 億；前三季營收 353 億（+67.3%）、營業損失 54 億；前三季產品占比 移動型人形 29.8%（較前一年全年 −5.2pt）、協作 22.1%（−8.5pt）、其他機器人 41.6%（+13.9pt）；內銷 288 億、外銷 65 億 https://zdnet.co.kr/view?no=20261116183333"
ZD2 = "ZDNet Korea 2026-11-17：第 3 季三星電子相關營收約 61 億韓元（文中占比 37.6%，第 2 季 26.8%）；總費用 157 億（+37.7%）、原材料 87 億、人事費 42 億；RB-Y2 規劃明年年中銷售 https://zdnet.co.kr/view/?no=20261117142241"
ED = "edaily 2026-08-14：第 2 季營收 123.1417 億韓元（+97.9%）、營業損失 20.2769 億；上半年移動型人形營收 86.5289 億（占 40.48%）；三星電子營收 第 1 季 24.1361 億、第 2 季 32.6475 億；移動型人形年產能約 120 台 https://en.edaily.co.kr/news/eda202608145748/"
ST1 = "SmartToday 2026-10-13（轉述 iM 證券 2026-08-19 報告）：目標價 65 萬韓元＝2028 年每股營收 16,167 韓元 × 40 倍；營收預估 2026 年 710 億、2027 年 1,590 億、2028 年 3,140 億韓元，2028 年營業利益 1,310 億（利益率 41.7%）；上半年毛利率 36.3%、有形資產取得約 69 億、營業現金流出約 65 億 https://www.smarttoday.co.kr/ko-kr/articles/112529"
ST2 = "SmartToday 2026-10-01：三星電子持股 35%（2023 年 868 億韓元取得 14.7%，2024 年底行使買權）；上半年三星相關營收約 56.8 億韓元（占 26.6%）https://www.smarttoday.co.kr/ko-kr/articles/112188"
SEG = "世界日報（韓）2024-12-31：三星電子行使買權，持股 14.7% → 35.0%，成為最大股東 https://www.segye.com/newsView/20241231510133"
IM12 = "The Power News 2026-12-10（轉述 iM 證券）：2026 年第 4 季營收估 183.8 億、2027 年營收 1,369.7 億與營業利益 138.4 億、2028 年營收 2,973.9 億韓元、目標價 68 萬 https://www.thepowernews.co.kr/view.php?ud=202612101428478716de3f0aa1be_7"
TOP = "TopStarNews 2025-12-10：RB-Y1 累計銷售逾 130 台；發行股數約 1,940 萬股 https://www.topstarnews.net/news/articleView.html?idxno=15901529"
ASIAE = "亞洲經濟 2025-09-29：RB-Y2 硬體開發完成、軟體與安全認證進行中 https://view.asiae.co.kr/en/article/2025092922404483201"
AD = "alphadistill.com 2026-11-18（AI 分析站，非券商；只作對照）：2027 年營收估 800 億韓元、目標價 47 萬韓元 https://alphadistill.com/report/4245"
SA_DS = "stockanalysis.com 斗山機器人 statistics 頁（2026-09-10）與 forecast 頁（2026-11-06；2 位分析師）https://stockanalysis.com/quote/krx/454910/forecast/"
SBS = "SBS Biz 2026-10-01 債市收盤：韓國國庫債 10 年期 4.436% https://biz.sbs.co.kr/amp/article/20000337916"
CSV = "Yahoo Finance 日線（physical_ai/data/closes2_20261109_20261120.csv）"
LINE_H = "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx"
LINE_I = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"
UBT = "physical_ai/ubtech/dist/20261224_優必選個股模型_v0.2.xlsx"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方，賣方有承銷與交易誘因）"
SELL = "賣方券商（立場：承銷與交易誘因；單一券商，非共識）"
MED = "媒體轉述公司或券商說法（立場：公司宣傳或賣方觀點）"


# ---------------- 線模型與同業模型讀值（建置時依代號取數；值抄入對帳頁）----------------
def _load_line():
    wh = openpyxl.load_workbook(os.path.join(ROOT, LINE_H), data_only=True)["下游取數"]
    hid = {wh.cell(r, 1).value: r for r in range(1, wh.max_row + 1) if isinstance(wh.cell(r, 1).value, str)}
    rows = []   # (代號, 名稱, 低, 基準, 高, 單位, 來源檔, 儲存格, 用途)
    for y in range(2026, 2033):
        r = hid[f"SHIP_{y}"]
        rows.append((f"SHIP_{y}", f"全球人形出貨 {y}", wh.cell(r, 3).value, wh.cell(r, 4).value, wh.cell(r, 5).value, "台/年", LINE_H, f"下游取數!C{r}:E{r}", "ship"))
    r = hid["HUM_PRICE_2026"]
    rows.append(("HUM_PRICE_2026", "全尺寸售價 2026（出廠）", None, wh.cell(r, 4).value, None, "USD/台", LINE_H, f"下游取數!D{r}", "price"))
    for y in (2028, 2030, 2035):
        r = hid[f"HUM_PRICE_{y}"]
        rows.append((f"HUM_PRICE_{y}", f"全尺寸售價 {y}", wh.cell(r, 3).value, wh.cell(r, 4).value, wh.cell(r, 5).value, "USD/台", LINE_H, f"下游取數!C{r}:E{r}", "price"))
    r = hid["HUM_PROD_REQ"]
    rows.append(("HUM_PROD_REQ", "現價下回本＝門檻所需相對生產力", None, wh.cell(r, 4).value, None, "倍", LINE_H, f"下游取數!D{r}", "ref"))
    wi = openpyxl.load_workbook(os.path.join(ROOT, LINE_I), data_only=True)["下游取數"]
    iid = {wi.cell(r, 1).value: r for r in range(1, wi.max_row + 1) if isinstance(wi.cell(r, 1).value, str)}
    r = iid["IR.inst.cobot.2025.base"]
    rows.append(("IR.inst.cobot.2025", "全球協作機器人裝機 2025（實績）", None, wi.cell(r, 5).value, None, "台", LINE_I, f"下游取數!E{r}", "cobot"))
    for y in range(2026, 2033):
        rl, rb, rh = (iid[f"IR.inst.cobot.{y}.{t}"] for t in ("lo", "base", "hi"))
        rows.append((f"IR.inst.cobot.{y}", f"全球協作機器人裝機 {y}", wi.cell(rl, 5).value, wi.cell(rb, 5).value, wi.cell(rh, 5).value, "台", LINE_I, f"下游取數!E{rl}／E{rb}／E{rh}", "cobot"))
    r = iid["IR.payback.cncobot"]
    rows.append(("IR.payback.cncobot", "國產協作回本期（中國一般工業）", None, wi.cell(r, 5).value, None, "年", LINE_I, f"下游取數!E{r}", "ref"))
    return rows


def _load_ubt():
    ws = openpyxl.load_workbook(os.path.join(ROOT, UBT), data_only=True)["PL"]
    start = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "情境 B（基準）")
    rr = next(r for r in range(start, ws.max_row + 1) if ws.cell(r, 1).value == "營收（合併）")
    return ws[f"G{rr}"].value, f"PL!G{rr}"


LINE_ROWS = _load_line()
UBT_REV27, UBT_CELL = _load_ubt()

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. 實績錨點（三星相關營收、產能、累計銷量；只作對照或換算）")
inp("mh_asp", "移動型人形每台營收（RB-Y1；百萬韓元／台）", "₩M／台", 90, 120, 150, "Assumed",
    "錨點：FY2025 移動型人形營收約 119 億韓元、RB-Y1 累計銷售逾 130 台（至 2025-12，含 2024 年數十台；TopStarNews 2025-12-10，網址見 Sources 頁）→ 2025 年約 90–110 台、每台約 1.1–1.3 億韓元",
    "公司售價與年度銷量未找到。只用來把營收換算成台數、對照線模型出貨；FY2027 起每台營收＝本值 × 線模型售價指數。區間 0.9–1.5 億韓元")
inp("cap_mh", "移動型人形年產能（台；只作對照，不進模型）", "台/年", None, 120, None, "Interested-party", ED + "：年產能約 120 台", "世宗新廠（2026-06 落成）產能未找到", MED)
inp("ss_h1", "三星電子相關營收 2026 上半年（只作對照，不進模型）", "₩B", None, 5.68, None, "Interested-party", ST2, "占上半年營收 26.6%", MED)
inp("ss_q3", "三星電子相關營收 2026 第 3 季（只作對照，不進模型）", "₩B", None, 6.1, None, "Interested-party", ZD2, "文中占比 37.6% 與 61 ÷ 139＝43.9% 不一致，原文如此，未能核對", MED)
inp("ss_cut", "尾端：三星相關需求落空時，移動型人形與其他機器人營收自 FY2027 起的扣減比例（基準 0）", "%", None, 0.0, 0.35, "Assumed",
    "三星電子為最大股東兼最大客戶（2026 前三季約占營收三分之一；Derived）", "事件型尾端風險只進 Sens、不進基準（個股模型原則第 10 節第 19 條）；高案 35% ≈ 三星占比")

sec("B. 命題模組一：移動型人形（輪式雙臂 RB-Y1／RB-Y2）＝全球人形出貨（線模型）× Rainbow 占比 × 每台營收（線模型售價指數）")
for s, v, lo, hi, note in (("A", 6.0, None, None, "樂觀：回到上半年平均（每季約 43 億）之上，年底交付集中"),
                           ("B", 3.5, 1.9, 6.0, "基準：介於第 3 季（約 19 億；Derived）與上半年季均（約 43 億）之間"),
                           ("C", 1.9, None, None, "保守：維持第 3 季水準（RB-Y1 轉換到 RB-Y2 前的空窗）")):
    inp(f"mh_q4_{s}", f"情境 {s}：移動型人形營收 2026 第 4 季", "₩B", lo, v, hi, "Assumed", note,
        "第 3 季移動型人形營收＝前三季占比 29.8% × 前三季營收 − 上半年 86.5 億 ≈ 19 億（Derived）" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi, note in (("A", 0.006, None, None, "樂觀：RB-Y2 於 2027 年中量產並在三星工廠擴大部署；約 835 台（線高 13.9 萬台 × 0.6%）"),
                           ("B", 0.003, 0.0015, 0.006, "基準：2026 年隱含占比約 0.2%（約 117 台 ÷ 線模型 5.5 萬台；Derived）；RB-Y2 下半年開始銷售，約 287 台"),
                           ("C", 0.0015, None, None, "保守：RB-Y2 認證或量產延後，占比下滑；約 90 台")):
    inp(f"shr27_{s}", f"情境 {s}：Rainbow 移動型人形占全球人形出貨（台數）FY2027", "%", lo, v, hi, "Assumed", note,
        "全球出貨為線模型口徑（含小型機、以雙足為主）；RB-Y 為輪式雙臂，占比為台數比。現有年產能約 120 台，基準已假設世宗新廠擴產（產能未找到）" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi in (("A", 0.0025, None, None), ("B", 0.001, 0.0, 0.0025), ("C", 0.0, None, None)):
    inp(f"dshr_{s}", f"情境 {s}：占比每年變化（FY2028 起）", "pt/年", lo, v, hi, "Assumed",
        "無公開份額時序；方向依據：三星電子公開的機器人路線（先自動化自家工廠、再進家用；公司轉載 2026-09-30）", "基準 FY2032 占比約 0.8%（約 8,000 台）；高案等於情境 A")

sec("C. 命題模組二：協作機器人（RB 系列）＝前一年 ×(全球協作裝機年增；線模型) ×(1＋份額與價格變化)")
inp("cb_q4", "協作機器人營收 2026 第 4 季", "₩B", 2.2, 2.8, 3.5, "Assumed", "前三季約 78 億韓元（占比 22.1% × 前三季營收；Derived），季均約 26 億", "第 4 季季節性略高")
for s, v, lo, hi in (("A", 0.03, None, None), ("B", -0.03, -0.10, 0.05), ("C", -0.10, None, None)):
    inp(f"dcb_{s}", f"情境 {s}：協作機器人份額與價格年變化（FY2027 起）", "%/年", lo, v, hi, "Assumed",
        "FY2026 協作營收約持平（情境 B +1.5%；Derived），同期線模型全球協作裝機 +14%，隱含份額與價格約 −11%", "中國協作廠（越疆、節卡、遨博）價格競爭；公司資源轉向移動型人形")

sec("D. 其他機器人（四足、系統整合方案等）與其他（零組件、服務）：成長路徑")
for s, v, lo, hi, note in (("A", 9.0, None, None, "樂觀：延續第 3 季動能（軍用四足、系統整合）"), ("B", 7.0, 4.5, 9.0, "基準：前三季約 147 億（Derived），季均約 49 億；第 3 季明顯放大"), ("C", 4.5, None, None, "保守：回到前三季季均以下")):
    inp(f"orb_q4_{s}", f"情境 {s}：其他機器人營收 2026 第 4 季", "₩B", lo, v, hi, "Assumed", note,
        "類別內容（四足機器人、系統整合方案）為媒體推測（" + "ZDNet Korea 2026-11-16），公司未揭露細項（未取得）" if s == "B" else "")
for s, v, lo, hi in (("A", 0.60, None, None), ("B", 0.35, 0.10, 0.60), ("C", 0.10, None, None)):
    inp(f"orb_g27_{s}", f"情境 {s}：其他機器人營收年增 FY2027", "%", lo, v, hi, "Assumed", "FY2026 情境 B 約為 FY2025 的 2.3 倍（Derived）；無公司指引", "三星工廠自動化與系統整合的可見度未取得")
for s, v, lo, hi in (("A", 0.35, None, None), ("B", 0.20, 0.05, 0.35), ("C", 0.05, None, None)):
    inp(f"orb_gl_{s}", f"情境 {s}：其他機器人營收年增 FY2028 起", "%/年", lo, v, hi, "Assumed", "無公司指引", "")
inp("oth_q4", "其他（零組件、服務等）營收 2026 第 4 季", "₩B", 0.5, 0.8, 1.1, "Assumed", "前三季約 23 億韓元（殘差；Derived），季均約 7.6 億", "")
inp("oth_g", "其他營收年增 FY2027 起", "%/年", 0.0, 0.05, 0.10, "Assumed", "無公司指引", "")

sec("E. 毛利率、營業費用與損益表下半段")
inp("gm_fy26", "合併毛利率 FY2026", "%", 0.33, 0.36, 0.39, "Derived", "2026 上半年 36.3%（毛利 77.7 億 ÷ 營收 213.8 億；" + SA_Q + "）；FY2025 34.9%", "公司未揭露分產品毛利率（未取得）；第 3 季毛利未取得")
for s, v, lo, hi in (("A", 0.45, None, None), ("B", 0.38, 0.30, 0.45), ("C", 0.30, None, None)):
    inp(f"gm_lt_{s}", f"情境 {s}：合併毛利率 FY2030 起（FY2027–FY2030 由 FY2026 線性收斂）", "%", lo, v, hi, "Assumed",
        "歷史 FY2022 52%、FY2023 48%、FY2024 33%、FY2025 35%（Derived）；線模型整機定價毛利率 25%（Analogy）", "券商（iM）2028 年預估約 63%，為有利害關係方的預估，不採用；高案 45% 等於情境 A")
inp("opex_fy26", "營業費用 FY2026", "₩B", 23.5, 25.0, 26.5, "Derived",
    "上半年 113.6 億（毛利 77.7 億 − 營業損失 −35.9 億）；第 3 季約 68 億（總費用 157 億 − 以毛利率 36% 推估的營業成本約 89 億）；第 4 季約同第 3 季", "TTM（至 2026-06）181 億；FY2025 144 億")
for s, v, lo, hi in (("A", 0.15, None, None), ("B", 0.10, 0.05, 0.15), ("C", 0.05, None, None)):
    inp(f"gop_{s}", f"情境 {s}：固定營業費用年增 FY2027 起", "%/年", lo, v, hi, "Assumed", "FY2025 +55%、TTM +26%（Derived）；人事費第 3 季為前一年的 4.6 倍（" + "ZDNet Korea 2026-11-17）", "A：擴編與海外擴張；C：收縮")
inp("vopx", "變動營業費用 ÷ 營收增量（FY2027 起）", "%", 0.08, 0.12, 0.20, "Assumed", "無揭露；類比機器人整機廠銷售與服務費用率約一成至兩成", "營收增量為正時才計")
inp("nonop_fy26", "業外淨額 FY2026（利息收入為主）", "₩B", None, 2.5, None, "Assumed", "FY2025 3.20（稅前 0.72 − 營業利益 −2.48）；TTM 2.88（Derived）", "")
inp("nonop", "業外淨額 FY2027 起", "₩B", 0.5, 1.5, 2.5, "Assumed", "現金與短期金融商品 2026-06-30 合計 559 億韓元 × 約 3–4%，隨現金消耗下降", "")
inp("tax_fy26", "所得稅 FY2026（負值＝利益）", "₩B", None, -1.0, None, "Assumed", "FY2025 −0.70、FY2024 −0.78（遞延所得稅利益）；TTM −1.44", "金額小，不設區間")
inp("tax_w", "有效稅率（只對正的稅前利益；虧損不認列稅盾）", "%", 0.209, 0.231, 0.253, "Analogy", "類比：韓國法人稅級距（含地方所得稅）約 20.9%–24.2%；2026 年稅率調整後上緣約 25.3%（未回法條核對）", "虧損結轉未建模（偏保守）")
inp("div_r", "股利 ÷ 淨利", "%", None, 0.0, None, "Assumed", "未配息（派息紀錄未找到）", "只用於收支關卡")

sec("F. 現金流")
inp("da_fy26", "折舊攤銷 FY2026", "₩B", None, 2.0, None, "Assumed", "FY2025 1.07、TTM 1.42；有形資產 2026-06-30 415 億（世宗新廠與總部落成）", "")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.03, 0.04, 0.06, "Derived", "FY2025 3.1%、FY2024 4.7%（" + SA_CF + "）", "新廠轉固後上升，高案 6%")
inp("capex_fy26", "資本支出 FY2026", "₩B", 10.0, 13.0, 17.0, "Assumed", "FY2025 176 億、FY2024 117 億；2026 上半年有形資產取得約 69 億（" + "SmartToday 2026-10-13 轉述 iM 證券）", "世宗新廠 2026-06 落成後回落")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.05, 0.08, 0.12, "Assumed", "FY2025 52%（建廠期）；量產擴線需求未取得", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.30, 0.45, 0.60, "Derived",
    "FY2025：（應收＋存貨 − 應付）由 161 億增至 244 億，增 83 億 ÷ 營收增量 148 億 ＝ 56%（" + SA_BS + "）", "營運資金 ÷ 營收 FY2025 72%；存貨 2026-06-30 再增至 232 億")

sec("G. 估值輸入（評價日 2026-12-31；資產負債表 2026-06-30）")
inp("px", "股價（2026-11-20 收盤，韓元）", "₩", None, 408000.0, None, "Verified", CSV + "：277810.KQ 2026-11-20 收盤 408,000", "同檔 2026-11-09 收盤 302,500（兩週 +34.9%）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx_krw", "韓元兌美元（KRW=X，2026-11-20）", "KRW/USD", None, 1334.790039, None, "Verified", CSV + "：KRW=X 2026-11-20 1,334.79", "只用於與線模型美元售價對照")
inp("fx_hkd", "港元兌美元（HKD=X，2026-11-20）", "HKD/USD", None, 7.8426, None, "Verified", CSV + "：HKD=X 2026-11-20 7.8426", "同業換算用")
inp("fx_cny", "人民幣兌美元（CNY=X，2026-11-20）", "CNY/USD", None, 6.6665, None, "Verified", CSV + "：CNY=X 2026-11-20 6.6665", "同業換算用")
inp("fx_hc", "港元 ÷ 人民幣", "HKD/CNY", None, "=fx_hkd/fx_cny", None, "Derived", "＝HKD=X ÷ CNY=X", "")
inp("sh_v", "評價日股數（已發行股份）", "百萬股", None, 19.40, None, "Verified", SA_BS + "：19.40 百萬股；" + TOP,
    "選擇權／RSU 未行使數量未取得（FY2023 曾認列股份報酬 461 億）→ 不另加；法定原文（事業報告）未能擷取")
inp("cash_v", "現金及約當現金（2026-06-30）", "₩B", None, 15.914, None, "Verified", SA_BS, "2026-09-30 資產負債表未取得")
inp("sti_v", "短期金融商品（2026-06-30）", "₩B", None, 40.0, None, "Verified", SA_BS, "")
inp("debt_v", "有息負債（2026-06-30；只有租賃負債）", "₩B", None, "=0.13843+0.27184", None, "Derived", SA_BS + "：流動租賃 1.38 億＋非流動 2.72 億", "無借款")
inp("stub_frac", "Stub 期（2026-06-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,6,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac（下半年約占一半，粗估）")
inp("rf", "無風險利率（韓國國庫債 10 年期）", "%", None, 0.04436, None, "Verified", SBS, "逾期：取值日 2026-10-01，與股價基準日相差超過 2 個交易日；2026-11-20 值未找到")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "韓國國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "類比 Damodaran 對 Aa2 級主權的國家風險溢酬量級；原表未核對（未取得）", "區間 0.4%–0.9%")
inp("beta_raw", "原始 β（資料商 5 年）", "x", None, 2.07, None, "Verified", SA_ST + "：Beta (5Y) 2.07", "第二來源未取得")
inp("beta", "β（Blume 調整：0.67 × 原始 ＋ 0.33）", "x", 1.2, "=0.67*beta_raw+0.33", 2.07, "Derived", "DCF 標準規格第 2 節：兩來源 Blume 調整後中位數；本模型只取得一個來源", "低 1.2（一般硬體股）；高＝原始值")
inp("kd", "稅前負債成本", "%", None, "=rf+0.02", None, "Assumed", "rf ＋ 2pt；公司無借款，對 WACC 幾無影響", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("tv_alt", "終值替代法開關（0＝標準法；1＝終值改用 FCFF(FY2032) ×(1＋g) ÷ (WACC − g)）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節：敏感度須含終值替代法", "基準 0；高＝1 只用於 Sens")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("dps_tgt", "評價日到目標時點之每股股利", "₩", None, 0.0, None, "Assumed", "未配息", "")
inp("w_dcf", "DCF 權重（其餘為同業 EV／營收法）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 Rainbow 對同業的歷史相對倍數）", "第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("H. 同業 EV／營收（FY2027；股價 2026-11-20 收盤，股數與淨現金取資料商最近一期；Comparable 用）")
inp("pxp_454910", "股價：斗山機器人 Doosan Robotics 454910.KS（協作機器人）", "₩", None, 47500.0, None, "Verified", CSV + "：454910.KS 2026-11-20 收盤", "")
inp("sh_454910", "股數：斗山機器人", "百萬股", None, 64.82, None, "Interested-party", SA_DS, "未回公司原文核對", DV)
inp("nc_454910", "淨現金：斗山機器人", "₩B", None, 168.69, None, "Interested-party", SA_DS, "資產負債表日未標示", DV)
inp("rv_454910", "FY2027 營收共識：斗山機器人", "₩B", None, 90.22, None, "Interested-party", SA_DS + "：2027 年平均 902.2 億韓元（2 位分析師）", "賣方共識", DV)
inp("evs_454910", "EV／營收 FY2027：斗山機器人", "x", None, "=(pxp_454910*sh_454910/1000-nc_454910)/rv_454910", None, "Derived", "＝(股價 × 股數 − 淨現金) ÷ 營收", "K-IFRS；韓國掛牌")
inp("pxp_9880", "股價：優必選 UBTech 9880.HK（人形整機）", "HK$", None, 57.900002, None, "Verified", CSV + "：9880.HK 2026-11-20 收盤", "")
inp("sh_9880", "股數：優必選", "百萬股", None, 503.401373, None, "Verified", UBT + " In 頁 sh_v（港交所 2026 中期業績公告）", "")
inp("nc_9880", "淨現金扣少數股東權益：優必選（人民幣十億）", "¥B", None, "=2.381213+0.270055-(0.383256+0.486655+0.127416)-0.892396", None, "Derived", UBT + " In 頁 cash_v＋fvtpl_v − debt_v − mi_v（2026-06-30）", "")
inp("rv_9880", "FY2027 營收：優必選（本專案個股模型情境 B；人民幣十億）", "¥B", None, UBT_REV27, None, "Derived", UBT + " " + UBT_CELL + "（情境 B FY2027 合併營收）",
    "第四批補充第 4 點：同業已有本專案模型者，分母用該模型同口徑數字；賣方共識 6.05（資料商 2026-09-03）另作 Sens")
inp("evs_9880", "EV／營收 FY2027：優必選", "x", None, "=(pxp_9880*sh_9880/1000/fx_hc-nc_9880)/rv_9880", None, "Derived", "＝(港元市值 ÷ 港元／人民幣 − 淨現金) ÷ 營收", "中國企業會計準則；港股")
inp("pxp_2432", "股價：越疆 Dobot 2432.HK（協作機器人、人形）", "HK$", None, 14.4, None, "Verified", CSV + "：2432.HK 2026-11-20 收盤", "")
inp("sh_2432", "股數：越疆", "百萬股", None, 439.96, None, "Interested-party", "stockanalysis.com statistics 頁（2026-09-21）；與 " + UBT + " In 頁同一取值", "未回公司原文核對", DV)
inp("nc_2432", "淨現金（港元十億）：越疆", "HK$B", None, 2.31, None, "Interested-party", "同上", "", DV)
inp("rv_2432", "FY2027 營收共識（人民幣十億）：越疆", "¥B", None, 1.08, None, "Interested-party", "stockanalysis.com forecast 頁「Revenue Next Year」；與 " + UBT + " In 頁同一取值", "賣方共識", DV)
inp("evs_2432", "EV／營收 FY2027：越疆", "x", None, "=(pxp_2432*sh_2432/1000-nc_2432)/(rv_2432*fx_hc)", None, "Derived", "＝(股價 × 股數 − 淨現金) ÷ (營收 × 港元／人民幣)", "港股")
inp("ms_all", "港股同業 2 家（優必選、越疆）EV／營收中位數（進 Comparable）", "x", None, "=MEDIAN(evs_454910,evs_9880,evs_2432)", None, "Derived", "少於 8 家，不做迴歸（第 10 節第 7 條）；三家差距大（韓國與港股掛牌地差異）",
    "ROBOTIS（108490.KQ）、Neuromeka（348340.KQ）不在收盤檔：報價日未取得，未納入")
inp("ms_kr", "韓國同業（斗山機器人 1 家）EV／營收（只作對照，不進模型）", "x", None, "=evs_454910", None, "Derived", "韓國機器人股的掛牌地溢價", "另作 Sens 案例")
inp("ms_hk", "港股同業（優必選、越疆）EV／營收中位數（只作對照，不進模型）", "x", None, "=MEDIAN(evs_9880,evs_2432)", None, "Derived", "", "另作 Sens 案例")
inp("cons_rev26", "券商預估 FY2026 營收（iM 證券；只作對照，不進模型）", "₩B", None, 53.7, None, "Interested-party", IM12, "由 2027 年 +155.2% 反推；v0.1 用 2026-08 的 710 億，三個月內下修約兩成半；彙整共識未找到", SELL)
inp("cons_rev27", "券商預估 FY2027 營收（iM 證券；只作對照，不進模型）", "₩B", None, 136.97, None, "Interested-party", IM12, "v0.1 用 2026-08 的 1,590 億", SELL)
inp("cons_rev28", "券商預估 FY2028 營收（iM 證券；只作對照，不進模型）", "₩B", None, 297.39, None, "Interested-party", IM12, "v0.1 用 2026-08 的 3,140 億", SELL)
inp("cons_opm28", "券商預估 FY2028 營業利益率（iM 證券；只作對照，不進模型）", "%", None, "=131/314", None, "Interested-party", ST1, "營業利益 1,310 億 ÷ 營收 3,140 億", SELL)
inp("alt_rev27", "AI 分析站預估 FY2027 營收（alphadistill；只作對照，不進模型）", "₩B", None, 80.0, None, "Interested-party", AD, "非券商；2026-11-18（第 3 季財報後）", "付費訂閱分析站（立場：訂閱與流量誘因）")
inp("cons_tp", "券商目標價（iM 證券，1 家；只作對照，不進模型）", "₩", None, 680000.0, None, "Interested-party", IM12, "2028 年每股營收 × 44.4 倍；1 家；彙整共識目標價未找到", SELL)
inp("ev_self", "Rainbow 現行 EV／券商 FY2027 營收預估（只作對照，不進模型）", "x", None, "=(px*sh_v/1000-(cash_v+sti_v-debt_v))/cons_rev27", None, "Derived", "＝(市值 − 淨現金) ÷ iM 證券 FY2027 營收預估", "")


def build(path, ov=None, sens=None, rev=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額 ₩B（十億韓元）、股數百萬股、EPS 與股價韓元"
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
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    LAST_IN = r - 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    FAM = [("mh_q4", "移動型人形營收 2026 第 4 季（十億韓元）"), ("shr27", "Rainbow 占全球人形出貨 FY2027"), ("dshr", "占比每年變化（FY2028 起）"),
           ("dcb", "協作機器人份額與價格年變化"), ("orb_q4", "其他機器人營收 2026 第 4 季（十億韓元）"), ("orb_g27", "其他機器人營收年增 FY2027"),
           ("orb_gl", "其他機器人營收年增 FY2028 起"), ("gm_lt", "合併毛利率 FY2030 起"), ("gop", "固定營業費用年增")]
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
    H["A1"] = "Hist — 歷史財務（K-IFRS 合併；₩B）。FY 為年度；H1'26＝2026 上半年（資產負債表 2026-06-30）；9M'26＝2026 前三季。公式只引用本頁儲存格（定義名稱 h_*）。產品類別營收＝占比 × 營收（占比取自分期報告的媒體轉述，取到 0.1 個百分點）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "H1'26", "9M'26", "標記", "來源"])
    HK = ("23", "24", "25", "h126", "9m26")
    HR = [  # (鍵, 標籤, FY23, FY24, FY25, H1'26, 9M'26, 標記, 來源)
        ("rev", "營收", 15.258, 19.347, 34.123, "=9.063+12.314", "=9.063+12.314+13.9", "Verified", SA_IS + "；季度：" + SA_Q + "（第 2 季與 " + "edaily 2026-08-14 相符）；第 3 季 139 億取自 " + "ZDNet Korea 2026-11-16（億韓元整數）"),
        ("s_mh", "占比：移動型人形機器人", None, None, 0.350, None, 0.298, "Derived", ZD1 + "；FY2025＝29.8%＋5.2pt"),
        ("s_cb", "占比：協作機器人", None, None, 0.306, None, 0.221, "Derived", "同上；FY2025＝22.1%＋8.5pt"),
        ("s_orb", "占比：其他機器人", None, None, 0.277, None, 0.416, "Derived", "同上；FY2025＝41.6% − 13.9pt"),
        ("mh", "移動型人形機器人 營收", None, None, "=D3*D4", 8.65289, "=F3*F4", "Derived", "＝占比 × 營收；H1'26 86.5289 億為 " + "edaily 2026-08-14（Verified）"),
        ("cb", "協作機器人 營收", None, None, "=D3*D5", None, "=F3*F5", "Derived", "＝占比 × 營收"),
        ("orb", "其他機器人 營收", None, None, "=D3*D6", None, "=F3*F6", "Derived", "＝占比 × 營收"),
        ("ot", "其他（零組件、服務等） 營收", None, None, "=D3-D7-D8-D9", None, "=F3-F7-F8-F9", "Derived", "殘差＝營收 − 上三類（FY2025 約 6.7%、9M'26 約 6.5%）"),
        ("cogs", "營業成本", 7.983, 13.032, 22.213, "=5.924+7.686", None, "Verified", SA_IS + "；H1'26＝營收 − 毛利（" + SA_Q + "）"),
        ("op", "營業利益（損失）", -44.590, -2.979, -2.480, "=-1.567-2.028", "=-1.567-2.028-1.8", "Verified", SA_IS + "；第 2 季與 edaily 相符；第 3 季 −18 億取自 ZDNet Korea 2026-11-16"),
        ("sga", "銷售及管理費用（資料商分類；與研發合計不等於營業費用，差額為其他營業費用）", 49.650, 5.585, 6.184, None, None, "Verified", SA_IS + "；FY2023 含股份報酬 460.6 億"),
        ("rd", "研發費用（資料商分類）", 1.507, 2.411, 4.801, None, None, "Verified", SA_IS),
        ("pbt", "稅前利益（損失）", -1.086, 1.360, 0.722, None, None, "Verified", SA_IS + "；FY2023 業外含其他營業外收益 400.6 億（見頁尾註記）"),
        ("tax", "所得稅（負值＝利益）", -0.243, -0.776, -0.700, None, None, "Verified", SA_IS),
        ("ni", "淨利（損失）", -0.895, 2.135, 1.422, "=-0.90265-0.07091", None, "Verified", SA_IS + "；" + SA_Q),
        ("eps", "基本每股盈餘（韓元）", -46.68, 110.07, 73.27, None, None, "Verified", SA_IS),
        ("wsh", "加權平均股數（百萬股；淨利 ÷ EPS）", "=B17/B18*1000", "=C17/C18*1000", "=D17/D18*1000", None, None, "Derived", "＝淨利 ÷ 基本 EPS"),
        ("da", "折舊攤銷", 0.804, 0.910, 1.065, None, None, "Verified", SA_CF),
        ("cx", "資本支出", 3.227, 11.659, 17.609, 6.9, None, "Verified", SA_CF + "；H1'26 約 69 億為 " + "SmartToday 2026-10-13 轉述 iM 證券（Interested-party）"),
        ("ar", "應收帳款（期末）", 6.090, 10.201, 11.435, 10.887, None, "Verified", SA_BS),
        ("inv", "存貨（期末）", 6.177, 7.162, 15.525, 23.184, None, "Verified", SA_BS),
        ("ap", "應付帳款（期末）", 0.181, 1.269, 2.544, 3.665, None, "Verified", SA_BS),
        ("cash", "現金及約當現金（期末）", 90.253, 68.487, 10.110, 15.914, None, "Verified", SA_BS),
        ("sti", "短期金融商品（期末）", 15.000, 11.791, 59.000, 40.000, None, "Verified", SA_BS),
        ("ppe", "有形資產（期末）", 6.801, 19.494, 36.312, 41.535, None, "Verified", SA_BS),
        ("ocf", "營業現金流", -0.468, -1.913, -9.286, -6.5, None, "Verified", SA_CF + "；H1'26 約 −65 億為 SmartToday 2026-10-13（Interested-party）"),
    ]
    HROW = {k: 3 + i for i, (k, *_) in enumerate(HR)}
    assert (HROW["rev"], HROW["s_mh"], HROW["s_cb"], HROW["s_orb"], HROW["mh"], HROW["cb"], HROW["orb"], HROW["ni"], HROW["eps"]) == (3, 4, 5, 6, 7, 8, 9, 17, 18)
    for i, row in enumerate(HR, 3):
        k, lab = row[0], row[1]
        H.cell(i, 1, lab)
        for j, v in enumerate(row[2:7]):
            c = H.cell(i, 2 + j, v if v is not None else "未取得")
            if v is not None and not (isinstance(v, str) and k in ("mh", "cb", "orb", "ot", "wsh")): c.font = BLUE
            dn(f"h_{k}_{HK[j]}", f"Hist!${'BCDEF'[j]}${i}")
        H.cell(i, 7, row[7]); H.cell(i, 8, row[8])
    for rr_ in (4, 5, 6):
        for L in "DF": H[f"{L}{rr_}"].number_format = "0.0%"
    i = 3 + len(HR)
    H.cell(i, 1, "毛利（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['rev']}-{L}{HROW['cogs']}") for j, L in enumerate("BCDE")]
    for j, L in enumerate("BCDE"): dn(f"h_gp_{HK[j]}", f"Hist!${L}${i}")
    HROW["gp"] = i; i += 1
    H.cell(i, 1, "營業費用合計（＝毛利 − 營業利益；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['gp']}-{L}{HROW['op']}") for j, L in enumerate("BCDE")]
    HROW["opx"] = i; i += 1
    H.cell(i, 1, "業外淨額（＝稅前 − 營業利益；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['pbt']}-{L}{HROW['op']}") for j, L in enumerate("BCD")]
    for j, L in enumerate("BCD"): dn(f"h_nop_{HK[j]}", f"Hist!${L}${i}")
    HROW["nop"] = i; i += 1
    H.cell(i, 1, "檢查：產品類別合計 − 營收（FY2025、9M'26；應為 0）")
    for L in "DF": H[f"{L}{i}"] = f"=ROUND(SUM({L}{HROW['mh']}:{L}{HROW['ot']})-{L}{HROW['rev']},6)"
    i += 1
    H.cell(i, 1, "營運資金（應收＋存貨 − 應付；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['ar']}+{L}{HROW['inv']}-{L}{HROW['ap']}") for j, L in enumerate("BCDE")]
    HROW["wc"] = i; i += 1
    H.cell(i, 1, "營運資金 ÷ 年化營收（Derived）")
    for L in "BCD": H[f"{L}{i}"] = f"={L}{HROW['wc']}/{L}{HROW['rev']}"
    H[f"E{i}"] = f"=E{HROW['wc']}/(E{HROW['rev']}*2)"; i += 1
    H.cell(i, 1, "移動型人形營收 2026 第 3 季（＝9M'26 − H1'26；Derived）"); H[f"F{i}"] = f"=F{HROW['mh']}-E{HROW['mh']}"; HROW["mhq3"] = i; i += 1
    H.cell(i + 1, 1, "FY2023、FY2024 產品類別營收：未取得（本輪無法擷取 KIND 事業報告原文）。年度數字取自資料商彙整的法定財報，營收與營業利益另以 edaily、ZDNet Korea 報導核對；其餘科目未回法定原文逐項核對。9M'26 營業成本、稅前、淨利與資產負債表：未取得。FY2023 營業損失 445.9 億主要為股份報酬 460.6 億（一次性）；同年業外的其他營業外收益 400.6 億，性質未取得。")
    H.column_dimensions["A"].width = 56; H.column_dimensions["H"].width = 60

    # ---------------- 對帳（線層級變數）----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型讀取的線層級變數（線 2b 人形、線 2a 工業機器人〔協作〕；值抄自線模型「下游取數」頁，標明來源檔與儲存格；線低／基準／高 → 本模型情境 C／B／A）"
    hdr(RE, 2, ["代號", "名稱", "線低", "線基準", "線高", "單位", "來源檔與儲存格", "本模型用途", "標記"])
    LR = {}
    USE = {"ship": "PL 全球人形出貨列（情境 A 讀高、B 讀基準、C 讀低）", "price": "PL 移動型人形售價指數（÷ 2026 基準；只用斜率，不用絕對售價）",
           "cobot": "PL 全球協作裝機列（年增帶動協作機器人營收）", "ref": "說明與對照，未進公式"}
    for i, (k, lab, lo, b, hi, u, f, cell, use) in enumerate(LINE_ROWS, 3):
        RE.cell(i, 1, k); RE.cell(i, 2, lab)
        for j, v in enumerate((lo, b, hi)):
            if v is not None: RE.cell(i, 3 + j, v).font = BLUE
        RE.cell(i, 6, u); RE.cell(i, 7, f + " " + cell); RE.cell(i, 8, USE[use]); RE.cell(i, 9, "Derived（線模型輸出）"); LR[k] = i
    i = 3 + len(LINE_ROWS) + 1
    RE.cell(i, 1, "本模型情境對應（Derived；PL 引用本區）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "年度", "情境 A（線高）", "情境 B（線基準）", "情境 C（線低）", "說明"]); i += 1
    MAP = {}
    for y in range(2026, 2033):
        RE.cell(i, 1, "全球人形出貨（台）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC): RE.cell(i, 3 + j, f"={LINE_COL[s]}{LR['SHIP_' + str(y)]}")
        RE.cell(i, 6, "直接讀線模型 SHIP 列"); MAP[("ship", y)] = i; i += 1
    p26 = f"$D${LR['HUM_PRICE_2026']}"
    for y in range(2026, 2033):
        RE.cell(i, 1, "全尺寸售價指數（÷ 2026 基準）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC):
            L = LINE_COL[s]; r28, r30, r35 = (f"{L}{LR['HUM_PRICE_' + t]}/{p26}" for t in ("2028", "2030", "2035"))
            f = {2026: "=1", 2027: f"=SQRT({r28})", 2028: f"={r28}", 2029: f"=SQRT({r28}*{r30})", 2030: f"={r30}",
                 2031: f"={r30}*({r35}/({r30}))^(1/5)", 2032: f"={r30}*({r35}/({r30}))^(2/5)"}[y]
            RE.cell(i, 3 + j, f)
        RE.cell(i, 6, "2028、2030、2035 讀線模型；2027、2029 幾何內插；2031–2032 由 2030→2035 幾何內插"); MAP[("pidx", y)] = i; i += 1
    for y in range(2025, 2033):
        RE.cell(i, 1, "全球協作機器人裝機（台）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC):
            RE.cell(i, 3 + j, f"=D{LR['IR.inst.cobot.2025']}" if y == 2025 else f"={LINE_COL[s]}{LR['IR.inst.cobot.' + str(y)]}")
        RE.cell(i, 6, "2025 為實績（三情境相同）；2026 起讀線模型低／基準／高"); MAP[("cobot", y)] = i; i += 1
    i += 1
    RE.cell(i, 1, "一致性對照（Derived）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "本模型", "線模型", "比", "說明"]); i += 1
    RE.cell(i, 1, "移動型人形每台營收（美元）vs 線模型 2026 全尺寸出廠售價"); RE.cell(i, 2, "=mh_asp*1000000/fx_krw"); RE.cell(i, 3, f"=D{LR['HUM_PRICE_2026']}"); RE.cell(i, 4, f"=B{i}/C{i}")
    RE.cell(i, 5, "口徑不同：RB-Y1 為輪式雙臂（無腿部關節）；線模型為全尺寸雙足。只看量級"); RE_ASP = i; i += 1
    RE.cell(i, 1, "Rainbow FY2026 移動型人形銷量占線模型 2026 全球人形出貨（情境 B）"); RE.cell(i, 3, f"=D{LR['SHIP_2026']}"); RE.cell(i, 4, f"=B{i}/C{i}")
    RE.cell(i, 5, "銷量＝營收 ÷ 每台營收（Assumed）；線模型全球出貨含小型機、以雙足為主"); RE_SH = i; i += 1
    RE.cell(i, 1, "Rainbow FY2026 協作機器人營收年增（情境 B）vs 線模型 2026 全球協作裝機年增"); RE.cell(i, 3, f"=D{LR['IR.inst.cobot.2026']}/D{LR['IR.inst.cobot.2025']}-1"); RE.cell(i, 4, f"=B{i}-C{i}")
    RE.cell(i, 5, "「比」欄為兩者差（百分點）：負值＝份額與價格流失"); RE_CB = i; i += 1
    RE_NOTE = i
    RE.cell(i, 1, "與線模型不一致的自設值：(1) 移動型人形每台營收的絕對水準不讀線模型全尺寸售價，改用公司營收與累計銷量推得的區間（Assumed）——輪式雙臂機不含腿部線性關節，BOM 結構不同，線模型未另建輪式機型；只借用線模型售價指數（學習曲線斜率）作類比（Analogy）。(2) 合併毛利率（FY2026 起點與 FY2030 起情境值）不採線模型整機定價毛利率 25%，以公司實績為起點。(3) 協作機器人每台售價、銷量公司未揭露（未取得），以營收增速對應線模型裝機年增，不另設台數。其餘線變數（全球人形出貨、全球協作裝機）直接讀值，無自設值。")
    i += 1
    RE_SCOPE = i
    RE.cell(i, 1, "實體 AI 分部比重（第四批補充第 5 點）：Rainbow Robotics 為純機器人公司，四個產品類別（移動型人形、協作機器人、其他機器人、零組件與服務）全屬實體 AI，占營收與占估值皆為全部，非多角化公司；評等主要由移動型人形（線 2b）的出貨占比假設決定，協作機器人（線 2a）占 FY2026 營收約兩成。")
    RE.column_dimensions["A"].width = 54; RE.column_dimensions["B"].width = 34; RE.column_dimensions["G"].width = 60; RE.column_dimensions["H"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（移動型人形＝全球人形出貨 × 占比 × 每台營收；協作＝隨全球協作裝機）→ 產品類別營收 → 標準損益表 → 現金流（₩B；FY2023–FY2025 實績、FY2026＝前三季實績＋第 4 季假設、FY2027 起模型；K-IFRS）"
    PR = {}; rr = 3
    labs = [("u", "移動型人形：銷量（台）"), ("glob", "移動型人形：全球人形出貨（台；線模型）"), ("shr", "移動型人形：占全球出貨比例"), ("pidx", "移動型人形：售價指數（線模型；2026＝1）"),
            ("asp", "移動型人形：每台營收（百萬韓元）"), ("cbi", "協作：全球協作機器人裝機（台；線模型）"), ("cbg", "協作：全球協作裝機年增"),
            ("mh", "移動型人形機器人 營收"), ("cb", "協作機器人 營收"), ("orb", "其他機器人 營收"), ("ot", "其他（零組件、服務等） 營收"),
            ("rev", "營收（合併）"), ("chk", "檢查：分部合計 − 合併營收"), ("gr", "營收年增率"),
            ("cogs", "營業成本"), ("gp", "毛利"), ("gm", "毛利率"), ("opx", "營業費用"),
            ("op", "營業利益"), ("opm", "營業利益率"), ("nop", "業外淨額（其他收入淨額）"), ("pbt", "稅前利益"), ("tax", "所得稅"),
            ("ni", "稅後淨利"), ("nim", "淨利率"), ("nig", "淨利年增率"),
            ("sh", "平均股數（百萬股）"), ("eps", "EPS（基本＝稀釋，韓元）"),
            ("da", "折舊攤銷"), ("cx", "資本支出"), ("dwc", "營運資金增加"), ("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）"),
            ("div", "股利"), ("fcfad", "自由現金流扣股利（收支關卡用）")]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, (k, _) in enumerate(labs)}
        for k, l in labs: P.cell(R[k], 1, l)
        mc = "CDE"[SC.index(s)]   # 對帳頁情境欄
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            if y >= 2025: w("cbi", f"=對帳!{mc}{MAP[('cobot', y)]}")
            if y >= 2026: w("cbg", f"={cell('cbi')}/{prev('cbi')}-1")
            if y <= 2025:
                t = str(y)[2:]
                w("rev", f"=h_rev_{t}")
                if y == 2025:
                    for k in ("mh", "cb", "orb", "ot"): w(k, f"=h_{k}_25")
                    w("chk", f"=ROUND(SUM({c}{R['mh']}:{c}{R['ot']})-{c}{R['rev']},6)")
                    w("u", f"={cell('mh')}/mh_asp*1000"); w("asp", "=mh_asp")
                w("cogs", f"=h_cogs_{t}"); w("gp", f"={cell('rev')}-{cell('cogs')}"); w("op", f"=h_op_{t}"); w("opx", f"={cell('gp')}-{cell('op')}")
                w("pbt", f"=h_pbt_{t}"); w("nop", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{t}"); w("ni", f"=h_ni_{t}")
                w("sh", f"=h_wsh_{t}"); w("eps", f"=h_eps_{t}"); w("da", f"=h_da_{t}"); w("cx", f"=h_cx_{t}")
                if y >= 2024:
                    pt = str(y - 1)[2:]
                    w("dwc", f"=(h_ar_{t}+h_inv_{t}-h_ap_{t})-(h_ar_{pt}+h_inv_{pt}-h_ap_{pt})")
            elif y == 2026:
                w("mh", f"=h_mh_9m26+mh_q4_{s}"); w("asp", "=mh_asp"); w("u", f"={cell('mh')}/{cell('asp')}*1000")
                w("glob", f"=對帳!{mc}{MAP[('ship', y)]}"); w("shr", f"={cell('u')}/{cell('glob')}"); w("pidx", f"=對帳!{mc}{MAP[('pidx', y)]}")
                w("cb", "=h_cb_9m26+cb_q4"); w("orb", f"=h_orb_9m26+orb_q4_{s}"); w("ot", "=h_ot_9m26+oth_q4")
                w("gm", "=gm_fy26"); w("opx", "=opex_fy26"); w("nop", "=nonop_fy26"); w("tax", "=tax_fy26"); w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26")
            else:
                w("glob", f"=對帳!{mc}{MAP[('ship', y)]}"); w("shr", f"=MAX(0,shr27_{s}+dshr_{s}*({y}-2027))")
                w("u", f"={cell('glob')}*{cell('shr')}*(1-ss_cut)"); w("pidx", f"=對帳!{mc}{MAP[('pidx', y)]}")
                w("asp", f"=mh_asp*{cell('pidx')}"); w("mh", f"={cell('u')}*{cell('asp')}/1000")
                w("cb", f"={prev('cb')}*(1+{cell('cbg')})*(1+dcb_{s})")
                w("orb", f"={prev('orb')}*(1+orb_g27_{s})*(1-ss_cut)" if y == 2027 else f"={prev('orb')}*(1+orb_gl_{s})")
                w("ot", f"={prev('ot')}*(1+oth_g)")
                w("gm", f"=gm_fy26+(gm_lt_{s}-gm_fy26)*MIN(1,({y}-2026)/4)")
                w("opx", f"={prev('opx')}*(1+gop_{s})+vopx*MAX(0,{cell('rev')}-{prev('rev')})")
                w("nop", "=nonop"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
            if y >= 2026:
                w("rev", f"=SUM({c}{R['mh']}:{c}{R['ot']})")
                w("chk", f"=ROUND(SUM({c}{R['mh']}:{c}{R['ot']})-{c}{R['rev']},6)")
                w("cogs", f"={cell('rev')}*(1-{cell('gm')})"); w("gp", f"={cell('rev')}-{cell('cogs')}")
                w("op", f"={cell('gp')}-{cell('opx')}"); w("pbt", f"={cell('op')}+{cell('nop')}"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("eps", f"={cell('ni')}/{cell('sh')}*1000")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("div", f"=MAX(0,{cell('ni')})*div_r"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            else:
                w("gm", f"={cell('gp')}/{cell('rev')}")
            if y >= 2024:
                w("gr", f"={cell('rev')}/{prev('rev')}-1")
                w("nig", f'=IF({prev("ni")}<=0,"N/M（前一年虧損）",{cell("ni")}/{prev("ni")}-1)')
            w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
        P.cell(R["u"], 2, "FY2025–FY2026＝營收 ÷ 每台營收（Assumed）；FY2027 起＝全球出貨 × 占比")
        P.cell(R["asp"], 2, "FY2027 起＝每台營收 × 線模型售價指數（類比全尺寸學習曲線）")
        P.cell(R["cb"], 2, "FY2027 起＝前一年 ×(1＋全球協作裝機年增)×(1＋份額與價格變化)")
        P.cell(R["gm"], 2, "FY2026 為上半年實績推得；FY2030 起為情境值，中間線性")
        P.cell(R["opx"], 2, "FY2027 起＝前一年 ×(1＋固定費用年增)＋變動費用率 × 營收增量")
        P.cell(R["nop"], 2, "實績＝稅前 − 營業利益；FY2023 含一次性營業外收益")
        P.cell(R["tax"], 2, "FY2027 起只對正的稅前利益課稅，虧損不認列稅盾")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率；股份報酬不加回")
        for k in ("shr", "gr", "cbg", "gm", "opm", "nim", "nig"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for y in YRS:
            P[f"{COL[y]}{R['shr']}"].number_format = "0.00%"
            for k in ("u", "glob", "cbi", "eps"): P[f"{COL[y]}{R[k]}"].number_format = "#,##0"
            P[f"{COL[y]}{R['asp']}"].number_format = "#,##0.0"; P[f"{COL[y]}{R['pidx']}"].number_format = "0.000"
        PR[s] = R; rr = b + len(labs) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 36
    RE.cell(RE_SH, 2, f"=PL!F{PR['B']['u']}"); RE.cell(RE_CB, 2, f"=PL!F{PR['B']['cb']}/PL!E{PR['B']['cb']}-1")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；韓元計（₩B，每股為韓元）"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（₩B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（租賃負債）"; D["B5"] = "=debt_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-06-30）＝現金＋短期金融商品 − 租賃負債"; D["B10"] = "=cash_v+sti_v-debt_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_w))/((px*sh_v/1000)+debt_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.00"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}-MAX(0,{c}{b})*tax_w"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=IF(tv_alt=1,G{b+5}*(1+g_tv)/(wacc-g_tv),B{t+1}*(1-g_tv/ronic)/(wacc-g_tv))"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-06-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("股權價值（₩B）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，韓元）", f"=MAX(0,B{t+7})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（韓元；×(1＋ke)^t − 期間股利）", f"=B{t+8}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M（EV≤0）\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(G{b+1}>0,B{t+2}/G{b+1},\"N/M（NOPAT≤0）\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 9, ps=t + 8, ev=t + 4, tvs=t + 10, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+9}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 62

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = '="Val — 目標價（韓元）：DCF（權重 "&TEXT(w_dcf,"0%")&"）＋ 同業 EV／營收法（Comparable，權重 "&TEXT(1-w_dcf,"0%")&"；FY2028 營收 × 同業中位數）；三情境權重 "&TEXT(w_A,"0%")&"／"&TEXT(w_B,"0%")&"／"&TEXT(w_C,"0%")&"；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"'
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}"); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後（韓元）", [f"=dcf_{s}" for s in SC], "DCF 頁")
    cf = lambda s, k, c="G": f"PL!{c}{PR[s][k]}"
    r_ev = vrow("EV（FY2028 營收 × 同業 EV／營收中位數，₩B）", [f"={cf(s,'rev','H')}*ms_all" for s in SC],
                "四個產品類別同屬機器人整機，用同一組同業（斗山機器人、優必選、越疆）；取用年度 FY2028：目標價在 12 個月後，前瞻倍數乘那時的未來 12 個月，與 DCF 同一時點；改用 FY2027 的結果見下方對照列")
    r_nct = vrow("目標時點淨現金（₩B）＝2026-06-30 淨現金 ＋ Stub FCFF ＋ FY2027 FCFF", [f"=dcf_nc+{cf(s,'fcff','F')}*stub_frac+{cf(s,'fcff','G')}" for s in SC], "虧損期現金消耗計入")
    r_cu = vrow("Comparable（未調整）：同業 EV／營收法（韓元／股）", [f"=MAX(0,{L}{r_ev}+{L}{r_nct})/sh_v*1000" for L in "BCD"], "股權價值 ÷ 評價日股數")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（韓元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權；同業 EV／營收法）", f"=E{r_ca}")
    r_px = one("現價（In 頁 px，韓元）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（₩B；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_cov = one("收支缺口 ÷ 2026-06-30 淨現金（情境 B；>1＝現金不足以支應，需再融資）", f"=IF(B{r_vg}<0,-B{r_vg}/dcf_nc,0)", "模型未建融資模組；以現價增資的稀釋極小（市值遠大於缺口）")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級（韓元）", f'=TEXT(px*(1+IF(B{r_up}>0.5,9,IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5))))),"#,##0")&"／"&IF(B{r_up}<-0.5,"無（已為最低級）",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_evs = one("隱含 EV／營收：加權目標價隱含 EV ÷ 情境 B FY2028 營收", f"=(B{r_tp}*sh_v/1000-dcf_nc)/PL!H{PR['B']['rev']}", "分母：模型情境 B FY2028 營收")
    r_pxs = one("現價 EV ÷ 情境 B FY2027 營收（倍）", f"=(px*sh_v/1000-dcf_nc)/PL!G{PR['B']['rev']}", "分母：模型情境 B FY2027 營收")
    r_self = one("現價 EV／營收（情境 B FY2027）÷ 同業中位數", f"=B{r_pxs}/ms_all", "只作對照")
    r_y27 = one("對照：Comparable 改用 FY2027 營收時的加權目標價（韓元）", "=" + "+".join(f"w_{s}*(w_dcf*dcf_{s}+(1-w_dcf)*rel_k*MAX(0,{cf(s,'rev')}*ms_all+{'BCD'[SC.index(s)]}{r_nct})/sh_v*1000)" for s in SC), "少算一年的舊口徑；只作對照")
    r_need = one("支持現價所需 FY2027 營收（以同業中位數倍數，₩B）", "=(px*sh_v/1000-dcf_nc)/ms_all", "反向檢驗：市值 − 淨現金 ＝ 營收 × 同業中位數")
    r_needk = one("支持現價所需 FY2027 營收（以韓國同業斗山機器人倍數，₩B）", "=(px*sh_v/1000-dcf_nc)/ms_kr", "反向檢驗：改用韓國掛牌同業的倍數")
    r_b27 = one("模型情境 B FY2027 營收（₩B）", f"=PL!G{PR['B']['rev']}", "對照上兩列")
    r_a27 = one("模型情境 A FY2027 營收（₩B）", f"=PL!G{PR['A']['rev']}", "對照")
    r_im27 = one("券商（iM 證券）FY2027 營收預估（₩B）", "=cons_rev27", "Interested-party；只作對照")
    for rr_ in (r_up, r_a1, r_a2, r_a3): V[f"B{rr_}"].number_format = "+0.0%;-0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_ev, r_nct):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_px): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 72; V.column_dimensions["F"].width = 60
    VR = dict(y27=r_y27, tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, ev=r_ev, nct=r_nct, pd2=r_pd2, evs=r_evs, gj=r_gj, cov=r_cov, wk=r_wk, self=r_self, px=r_px,
              pxs=r_pxs, need=r_need, needk=r_needk, b27=r_b27, a27=r_a27, im27=r_im27)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與券商預估、公司揭露、線模型對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "券商、公司或線模型", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 券商（iM 證券）預估", f"=PL!F{B_['rev']}", "=cons_rev26", "單一券商（iM 證券 2026-12-10；Interested-party）；彙整共識未找到。券商第 4 季估 184 億韓元，本模型約 141 億"),
          ("FY2027 營收 vs 券商（iM 證券）預估", f"=PL!G{B_['rev']}", "=cons_rev27", "同上"),
          ("FY2028 營收 vs 券商（iM 證券）預估", f"=PL!H{B_['rev']}", "=cons_rev28", "同上"),
          ("FY2028 營業利益率 vs 券商（iM 證券）預估", f"=PL!H{B_['opm']}", "=cons_opm28", "券商假設毛利率約 63%、費用率約 22%；公司歷史毛利率 33%–52%"),
          ("FY2027 營收 vs AI 分析站（alphadistill）預估", f"=PL!G{B_['rev']}", "=alt_rev27", "非券商（2026-11-18，第 3 季財報後）；只作對照"),
          ("FY2026 移動型人形銷量（台）vs 現有年產能", f"=PL!F{B_['u']}", "=cap_mh", "產能約 120 台為媒體轉述（edaily 2026-08-14）；世宗新廠產能未找到；銷量由 Assumed 每台營收換算"),
          ("FY2027 移動型人形銷量（台）vs 現有年產能", f"=PL!G{B_['u']}", "=cap_mh", "基準已假設擴產到現有產能的兩倍以上"),
          ("移動型人形每台營收（美元）vs 線模型 2026 全尺寸出廠售價", f"=對帳!B{RE_ASP}", f"=對帳!C{RE_ASP}", "口徑不同（輪式雙臂 vs 全尺寸雙足）；只看量級"),
          ("加權目標價 vs 券商目標價（韓元）", "=tp", "=cons_tp", "iM 證券 1 家（2026-12-10；2028 年營收 × 44.4 倍）；彙整共識目標價未找到")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本格點掃描＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"])
        fmt = "0.0%" if item["key"].startswith(("shr", "dshr", "gm")) else "0.0"
        for col in (3, 4):
            if isinstance(RC.cell(i, col).value, (int, float)): RC.cell(i, col).number_format = fmt
        i += 1
    sv = [it for it in (rev or []) if it["key"] == "shr27_B" and isinstance(it["val"], (int, float))]
    if sv:
        i += 1
        RC.cell(i, 1, "對照：反解占比對應的情境 B FY2027 移動型人形銷量（台）").font = BOLD; i += 1
        hdr(RC, i, ["項目", "銷量（台）", "現有年產能（台）", "比", "說明"]); i += 1
        for it in sv:
            RC.cell(i, 1, "反解：" + it["label"]); RC.cell(i, 2, f"={it['val']}*對帳!D{MAP[('ship', 2027)]}"); RC.cell(i, 3, "=cap_mh"); RC.cell(i, 4, f"=B{i}/C{i}")
            RC.cell(i, 5, "＝反解占比 × 線模型 2027 全球人形出貨（基準）；現有年產能為媒體轉述（Interested-party）"); i += 1
    RC.column_dimensions["A"].width = 62; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高或指定值），整本重建並以 LibreOffice 重算後讀加權目標價（不是閉式近似）；結果為常數快照"
    SE["A2"] = "build_id"; SE["A3"] = "模型狀態"; SE["A4"] = "In 頁輸入指紋（Sens 計算時）"; SE["A5"] = "In 頁輸入指紋（本檔即時）"
    SE["D5"] = f"=SUMPRODUCT(In!E4:E{LAST_IN},ROW(In!E4:E{LAST_IN}))"
    hdr(SE, 7, ["驅動", "設定", "鍵", "輸入值", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    if sens:
        SE["D2"] = sens["build_id"]; SE["D4"] = sens["fp"]
        SE["D3"] = f'=IF(AND(ABS(D5-D4)<1E-6,ABS(Val!B{r_tp}-{sens["base_tp"]})<0.5),"CURRENT","STALE")'
        sr = 8
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            if cs.get("val") is not None: SE.cell(sr, 4, cs["val"])
            SE.cell(sr, 5, cs["tp"]).number_format = "#,##0"; SE.cell(sr, 6, cs["tp"] / sens["base_tp"] - 1).number_format = "+0.0%;-0.0%"
            SE.cell(sr, 7, cs["dcf"]).number_format = "#,##0"
            SE.cell(sr, 8, (cs["dcf"] / sens["base_dcf"] - 1) if sens["base_dcf"] else 0).number_format = "+0.0%;-0.0%"
            SE.cell(sr, 9, cs["rt"]); sr += 1
        sr += 1
        SE.cell(sr, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（原則第 10 節第 32 條）。情境專屬驅動以「情境 B 改為情境 A／C 值」呈現。基準目標價遠低於現價，相對基準的百分比很大並不代表評等翻轉，評等見最右欄。")
        SE.cell(sr + 1, 1, "說明：折舊、資本支出、營運資金隨營收等比例變動（第 44 條）；移動型人形每台營收隨線模型售價指數下降（毛利率另設）。相對倍數係數基準即為 1.00（未調整），「相對倍數係數＝1」案例＝基準。三星相關需求落空為事件型尾端案例（基準 0）。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 40

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("題材與籌碼推升股價（放空方風險）：三星電子持股 35%、流通股少，股價兩週漲三成以上，與基本面脫鉤可持續很久", "否", "模型只估基本面價值；價格動能與籌碼不在模型內", "三星電子機器人事業公告、融券與借券餘額、外資持股"),
             ("三星電子擴大內部部署或追加持股、併購（上行尾端）", "部分（情境 A 占比、反解）", "部署規模未揭露；情境 A 與反解呈現所需出貨", "三星電子工廠部署台數、關係人交易金額（季報）"),
             ("客戶集中：三星電子相關營收約占三分之一", "是（尾端 Sens，基準 0）", "事件型尾端風險只進 Sens", "季報關係人交易、三星相關營收占比"),
             ("RB-Y2 安全認證與量產時程延後", "部分（情境 C 占比）", "時程為公司說法", "安全認證公告、年中量產與銷售公告"),
             ("輪式雙臂路線被雙足人形取代，或三星改採他廠平台", "否", "無可量化資料", "三星電子人形產品發表、同業（現代汽車 Boston Dynamics）部署"),
             ("協作機器人價格競爭（中國廠商）", "是（份額與價格年變化）", "情境 C 與 Sens", "協作機器人營收占比與毛利率"),
             ("存貨快速累積（2026-06-30 232 億，約為半年營業成本的 1.7 倍）", "部分（營運資金率）", "跌價損失未建模", "存貨周轉、存貨評價損失"),
             ("增資或可轉債稀釋", "否", "收支缺口相對市值極小，以現價增資稀釋有限；未建融資模組", "有償增資、可轉債公告")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 60

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SA_IS, SA_BS, SA_CF, SA_Q, SA_ST, ZD1, ZD2, ED, ST1, ST2, SEG, TOP, ASIAE, AD, SA_DS, SBS, CSV, LINE_H + "「下游取數」頁", LINE_I + "「下游取數」頁", UBT + "（同業優必選的股數、淨現金與情境 B FY2027 營收）",
                            "未能擷取：KIND 事業報告與分期報告原文（kind.krx.co.kr，擷取失敗）；資料商 forecast 頁（彙整共識）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字）----------------
    RD["A1"] = f"Rainbow Robotics（277810.KQ）個股模型 {VER}｜build_id {{BID}}"
    RD["A2"] = '="資料截止日 2026-11-29（第 3 季財報報導、資料商；2026-06-30 資產負債表）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Rainbow Robotics 的股價由輪式雙臂移動型人形（RB-Y1、RB-Y2）能否從研究機構與三星電子內部試用走到工廠規模部署決定——移動型人形營收＝全球人形出貨（線模型）× Rainbow 占比 × 每台營收（借用線模型售價學習曲線）；協作機器人營收隨全球協作裝機（線模型）並扣份額與價格流失；其他機器人與零組件服務以成長路徑建模"
    RD["A4"] = (f'="在 FY2027 Rainbow 占全球人形出貨情境 B "&TEXT(shr27_B,"0.00%")&"（約 "&TEXT(PL!G{B_["u"]},"#,##0")&" 台）、之後每年 "&TEXT(dshr_B*100,"+0.00;-0.00")&" 個百分點、合併毛利率由 "&TEXT(gm_fy26,"0%")&" 收斂到 "&TEXT(gm_lt_B,"0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、同業 EV／營收法 "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：三星電子公告在自家工廠部署移動型人形達每年數千台以上，或公司單季移動型人形營收超過 300 億韓元；合併毛利率連兩季超過 45% 且營業利益轉正；RB-Y2 取得安全認證並公告年產能達萬台級；同業 EV／營收倍數全面重估到韓國同業水準以上"
    RD["A7"] = "範圍：本模型讀線 2b 人形線模型（全球出貨、全尺寸售價指數）與線 2a 工業機器人線模型（全球協作裝機）；不讀 Siliconomics／Tokenomics／Wattonomics（算力線），自用 AI 讀法、對帳中旗標不適用。未建：融資模組、分產品毛利率（未揭露）、季度分部頁、三星部署台數推導（未揭露）。實體 AI 分部占營收與占估值皆為全部（純機器人公司）。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="證據邊界：現價 EV 為情境 B FY2027 營收的 "&TEXT(Val!B{r_pxs},"#,##0")&" 倍（同業中位數 "&TEXT(ms_all,"0.0")&" 倍、韓國同業斗山機器人 "&TEXT(ms_kr,"0.0")&" 倍）。以同業中位數倍數支持現價需要 FY2027 營收 "&TEXT(Val!B{r_need},"#,##0")&" 十億韓元，以韓國同業倍數需要 "&TEXT(Val!B{r_needk},"#,##0")&" 十億韓元；模型情境 B "&TEXT(Val!B{r_b27},"#,##0.0")&"、情境 A "&TEXT(Val!B{r_a27},"#,##0.0")&"、券商預估 "&TEXT(cons_rev27,"#,##0")&"。出貨占比、毛利率、費用路徑都是假設（已揭露的只有前三季營收與產品占比），目標價點值不可靠；可靠的是方向——三個情境與全部敏感度案例的目標價都低於現價的一半。"')
    for i in range(1, 9): RD.cell(i, 1).alignment = Alignment(wrap_text=True)
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return dict(VR=VR, PR=PR, DR=DR, KR=KR, LAST_IN=LAST_IN, MAP=MAP, HROW=HROW, RE=dict(asp=RE_ASP, sh=RE_SH, cb=RE_CB, note=RE_NOTE, scope=RE_SCOPE))


# ---------------- 重算與讀值 ----------------
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for k in range(0, len(paths), 10):
        chunk = paths[k:k + 10]
        for attempt in (1, 2):
            try:
                subprocess.run(LO + ["--outdir", outdir] + chunk, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=175)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_rbr_profile"]); print("soffice 逾時，重試", attempt, flush=True)
                if attempt == 2: raise


def read_vals(path, meta):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; VR = meta["VR"]
    return dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)


def run_cases(cases, sub):
    d = os.path.join(TMP, sub); shutil.rmtree(d, ignore_errors=True); raw = os.path.join(d, "raw"); rc = os.path.join(d, "rc"); os.makedirs(raw)
    paths = []; meta = None
    for i, ov in enumerate(cases):
        p = os.path.join(raw, f"c{i:03d}.xlsx"); meta = build(p, ov); paths.append(p)
    recalc(paths, rc)
    return [read_vals(os.path.join(rc, f"c{i:03d}.xlsx"), meta) for i in range(len(cases))]


def in_values(path, last):
    wb = openpyxl.load_workbook(path, data_only=True); ws = wb["In"]; out = {}
    for r in range(4, last + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and ws.cell(r, 5).value is not None:
            out[k] = (ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value, ws.cell(r, 2).value)
    return out


def scan_names(path):
    """第四批補充第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    import re
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def main():
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True); os.makedirs(TMP)
    base_raw = os.path.join(TMP, "base.xlsx"); meta = build(base_raw)
    recalc([base_raw], os.path.join(TMP, "base_rc")); base_rc = os.path.join(TMP, "base_rc", "base.xlsx")
    base = read_vals(base_rc, meta); print("基準：", base, flush=True)
    iv = in_values(base_rc, meta["LAST_IN"]); ivE = {k: v[1] for k, v in iv.items()}
    fp = openpyxl.load_workbook(base_rc, data_only=True)["Sens"]["D5"].value
    if "--base-only" in sys.argv:
        wbb = openpyxl.load_workbook(base_rc, data_only=True); P = wbb["PL"]; V = wbb["Val"]
        for s in SC:
            R = meta["PR"][s]
            for k in ("u", "shr", "mh", "cb", "orb", "ot", "rev", "gm", "opx", "op", "ni", "fcff"):
                print(s, k, [round(P[f"{COL[y]}{R[k]}"].value, 4) if isinstance(P[f"{COL[y]}{R[k]}"].value, (int, float)) else P[f"{COL[y]}{R[k]}"].value for y in YRS])
        for r in range(1, V.max_row + 1):
            if V.cell(r, 1).value: print(V.cell(r, 1).value[:40], [V.cell(r, c).value for c in range(2, 6)])
        print({k: ivE[k] for k in ("evs_454910", "evs_9880", "evs_2432", "ms_all", "beta", "rv_9880")})
        return
    if "--post" in sys.argv:   # 只重跑展示層、核對與 README（沿用 sens.json 與現有成品）
        sens = json.load(open(os.path.join(HERE, "sens.json"))); revs = sens["revs"]
        meta = build(os.path.join(TMP, "meta.xlsx"), {}, sens, revs); errs = []
        return post(meta, sens, errs)
    specs = []
    for k, (lo, e, hi, lab) in iv.items():
        for side, val in (("敏感度低", lo), ("敏感度高", hi)):
            if isinstance(val, (int, float)) and isinstance(e, (int, float)) and abs(val - e) > 1e-12:
                specs.append(dict(drv=f"{lab}（{side}）", set=f"{k}＝{val:.4g}（基準 {e:.4g}）", key=k, val=val, ov={k: val}))
    for k in ("mh_q4", "shr27", "dshr", "dcb", "orb_q4", "orb_g27", "orb_gl", "gm_lt", "gop"):
        for s in ("A", "C"):
            specs.append(dict(drv=f"情境 B 的「{iv[k + '_B'][3].split('：', 1)[1]}」改為情境 {s} 值", set=f"{k}_B＝{ivE[k + '_' + s]:.4g}", key=f"{k}_B", val=ivE[k + "_" + s], ov={f"{k}_B": ivE[k + "_" + s]}))
    specs.append(dict(drv="同業倍數只用韓國同業（斗山機器人）", set=f"ms_all＝{ivE['ms_kr']:.4g}", key="ms_all", val=ivE["ms_kr"], ov={"ms_all": ivE["ms_kr"]}))
    specs.append(dict(drv="同業倍數只用港股同業（優必選、越疆）中位數", set=f"ms_all＝{ivE['ms_hk']:.4g}", key="ms_all", val=ivE["ms_hk"], ov={"ms_all": ivE["ms_hk"]}))
    specs.append(dict(drv="優必選倍數的分母改用賣方共識 FY2027 營收（人民幣十億）", set="rv_9880＝6.05", key="rv_9880", val=6.05, ov={"rv_9880": 6.05}))
    specs.append(dict(drv="相對倍數係數＝1（基準即為 1）", set="rel_k＝1", key="rel_k", val=1.0, ov={"rel_k": 1.0}))
    specs.append(dict(drv="營收全面採券商（iM 證券）式樂觀路徑的近似：情境 B 改用情境 A 的占比、成長與毛利率", set="情境 B 的占比、成長、毛利率、費用列全改為情境 A 值", key="shr27_B dshr_B orb_g27_B orb_gl_B gm_lt_B gop_B mh_q4_B orb_q4_B dcb_B", val=None,
                      ov={f"{k}_B": ivE[f"{k}_A"] for k in ("mh_q4", "shr27", "dshr", "dcb", "orb_q4", "orb_g27", "orb_gl", "gm_lt", "gop")}))
    for s in SC:
        specs.append(dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}", val=None, ov={f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
    res = run_cases([s["ov"] for s in specs], "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rt=r["rt"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:10.0f} {r['tp'] / base['tp'] - 1:+.1%} {r['rt']}", flush=True)
    worst = max(c["tp"] for c in cases)
    assert max(worst, *[base["tp"]]) < 0.5 * ivE["px"], f"README A8 的敘述（全部案例目標價低於現價一半）不成立：最高 {worst}"
    # 反解：格點掃描（整本重算）＋線性內插
    up0 = base["up"]
    tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None)
    revs = []
    GRID = {"shr27_B": ([0.003, 0.01, 0.02, 0.04, 0.07, 0.10, 0.15, 0.20, 0.30, 0.45], "情境 B 的 FY2027 Rainbow 占全球人形出貨（FY2028 起每年變化不動；情境 A／C 不動）", "{:.1%}"),
            "dshr_B": ([0.001, 0.005, 0.01, 0.02, 0.03, 0.05, 0.08, 0.12], "情境 B 占比每年變化（FY2028 起；FY2027 占比不動；情境 A／C 不動）", "{:.1%}"),
            "ms_all": ([ivE["ms_all"], 15, 30, 50, 80, 120, 180, 260], "同業 EV／營收倍數（三情境同動；只影響 Comparable）", "{:.1f}")}
    for key, (grid, note, gf) in GRID.items():
        rr = run_cases([{key: x} for x in grid], "solve_" + key); ups = [r["up"] for r in rr]
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper)):
            if lab is None: continue
            x = None
            for j in range(len(grid) - 1):
                a, b_ = ups[j] - tgt, ups[j + 1] - tgt
                if a == 0: x = grid[j]; break
                if a * b_ < 0: x = grid[j] + (grid[j + 1] - grid[j]) * (-a) / (b_ - a); break
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"格點 {gf.format(grid[0])}～{gf.format(grid[-1])} 內無解", base=ivE[key], note=note))
            print("反解", key, lab, x, flush=True)
    h = hashlib.sha1(json.dumps([list(map(str, x)) for x in ROWS], ensure_ascii=False).encode() + open(__file__, "rb").read()).hexdigest()[:8]
    bid = f"{VER}+{h}"
    sens = dict(build_id=bid, fp=fp, base_tp=base["tp"], base_dcf=base["dcf"], base=base, cases=cases, revs=revs)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    fin_raw = os.path.join(TMP, "final", NAME); os.makedirs(os.path.dirname(fin_raw), exist_ok=True)
    meta = build(fin_raw, {}, sens, revs)
    wb = openpyxl.load_workbook(fin_raw); wb["README"]["A1"] = wb["README"]["A1"].value.replace("{BID}", bid); wb.save(fin_raw)
    recalc([fin_raw], os.path.join(TMP, "final_rc"))
    for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):
        if f != OUT: print("注意：dist 另有檔案", f)
    shutil.copy(os.path.join(TMP, "final_rc", NAME), OUT)
    fin = read_vals(OUT, meta); print("成品：", OUT, fin, "build_id", bid)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    ERR = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
    errs = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value in ERR or c.value.startswith("Err:"))]
    print("錯誤值：", len(errs), errs[:10])
    return post(meta, sens, errs)


def post(meta, sens, errs):
    wbv = openpyxl.load_workbook(OUT, data_only=True); Hs = wbv["Hist"]; HROW = meta["HROW"]
    seg_src = ZD1 + "（分期報告的產品別占比；金額＝占比 × 營收，Derived）"
    json.dump(dict(company="Rainbow Robotics", ticker="277810.KQ", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=round(Hs[f"D{HROW[k]}"].value, 4), unit="₩B（十億韓元）", source=seg_src)
                                      for n, l, k in (("移動型人形機器人", "移動型人形機器人 營收", "mh"), ("協作機器人", "協作機器人 營收", "cb"),
                                                      ("其他機器人", "其他機器人 營收", "orb"), ("其他（零組件、服務等）", "其他（零組件、服務等） 營收", "ot"))],
                   sublines=[], check_labels=["檢查：分部合計 − 合併營收"],
                   note="公司為單一營運部門（機器人），事業報告與分期報告按產品類別揭露營收占比；本模型以產品類別為營收分部。FY2025 與 2026 前三季的類別金額＝媒體轉述的占比（取到 0.1 個百分點）× 營收，「其他」為殘差，故合計必等於營收；FY2023、FY2024 類別拆分未取得（PL 頁該兩年只有合併營收）。Hist 頁另有 FY2025、9M'26 類別合計 − 營收核對列（皆為 0）。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    nn, bad = scan_names(OUT)
    name_scan = f"具名儲存格 {nn} 個；命中位址樣式或 R／C 接數字開頭 {len(bad)} 個" + (f"：{bad}" if bad else "")
    print(name_scan)
    HTML = OUT[:-5] + ".html"
    for cmd in (["physical_ai/rainbow_robotics/gen_html_json.py"], ["tools/company_html/build_company_html.py", HERE]):
        subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, check=True)
    rc = 1 if (errs or bad) else 0
    checks = [("錯誤值掃描（建置腳本）", f"錯誤值 {len(errs)} 格", 0 if not errs else 1), ("具名儲存格命名掃描（建置腳本；第四批補充第 3 點）", name_scan, 0 if not bad else 1)]
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT, "--html", HTML], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE], ["tools/company_html/check_company_html.py", HERE],
                ["tools/company_html/check_layout_v13.py", HTML, "--xlsx", OUT]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, capture_output=True, text=True)
        out = (p.stdout + p.stderr).strip().replace(ROOT + "/", "")
        print("==>", cmd[0], "結束碼", p.returncode); print(out[-1500:])
        lines = [l for l in out.splitlines() if l.strip()]
        summ = " ".join(lines[-3:]) if lines else ""
        checks.append((os.path.relpath(os.path.join(ROOT, cmd[0]), ROOT) + (" --require-keycol" if "--require-keycol" in cmd else "") + (" --strict" if "--strict" in cmd else ""), summ[:400], p.returncode))
        rc |= p.returncode
    import write_readme_rbr
    write_readme_rbr.write(OUT, meta, sens, checks)
    sys.exit(rc)


if __name__ == "__main__":
    sys.path.insert(0, HERE)
    main()
