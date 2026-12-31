# Doosan Robotics（두산로보틱스，454910.KS）個股模型 v0.2 — AI實體應用 Project（線 2a 工業機器人：協作）
# 用法：python3 physical_ai/doosan_robotics/build_doosan_robotics.py
#   → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、sens.json、segments.json、HTML，並跑核對程式
#   --base-only 只算基準並列印；--post 沿用 sens.json 只重跑展示層、核對與 README
# 會計年度＝曆年（12 月決算；K-IFRS 合併）。金額：十億韓元（₩B）；股數：百萬股；EPS、股價與目標價：韓元。
# 結構：README、In、Hist、PL（三情境：命題模組→分部營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數：全球協作機器人裝機讀 physical_ai/lines/industrial_robot/dist/ 的「下游取數」頁（依代號取數，值抄入「對帳」頁並寫明儲存格）。
# 本工作適用《高不確定性預估工作原則》（docs/plan/高不確定性預估工作原則.md）：公司連年虧損、估值倍數高；超出已揭露實績的分部成長、
#   毛利率、費用路徑一律標 Assumed 並給區間，結論寫成條件式並反解「現價隱含什麼」。
import sys, os, json, subprocess, shutil, hashlib, tempfile, glob
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.3"
DATE = "20261231"
NAME = f"{DATE}_DoosanRobotics個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
TMP = os.path.join(tempfile.gettempdir(), "dsr_build")
LO = ["soffice", "-env:UserInstallation=file://" + os.path.join(tempfile.gettempdir(), "lo_dsr_profile"), "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
LINE_COL = {"A": "E", "B": "D", "C": "C"}   # 對帳頁欄：C 線低、D 線基準、E 線高 → 本模型情境 C／B／A
FAMS = [("sol_q4", "自動化解決方案營收 2026 第 4 季（十億韓元）"), ("sol_g27", "自動化解決方案營收年增 FY2027"), ("sol_gl", "自動化解決方案營收年增 FY2028 起"),
        ("arm_q4", "協作機器人本體營收 2026 第 4 季（十億韓元）"), ("darm", "協作機器人本體份額與價格年變化（FY2027 起）"),
        ("gm_lt", "合併毛利率 FY2030 起"), ("gop", "固定營業費用年增（FY2027 起）")]

# ---------------- 出處 ----------------
SA = "stockanalysis.com（資料商；S&P Global 彙整法定財報；讀取 2026-11-29）"
SA_IS = SA + " 損益表頁（年度至 FY2025；最新欄為近四季，至 2026-09-30）https://stockanalysis.com/quote/krx/454910/financials/income-statement/"
SA_Q = SA + " 季度損益頁（至 2026 第 2 季）https://stockanalysis.com/quote/krx/454910/financials/?p=quarterly"
SA_BS = SA + " 資產負債表頁（年度與季度；最新欄 2026-06-30）https://stockanalysis.com/quote/krx/454910/financials/balance-sheet/"
SA_CF = SA + " 現金流量表頁 https://stockanalysis.com/quote/krx/454910/financials/cash-flow-statement/"
SA_ST = SA + " statistics 頁（頁面日期 2026-09-10）https://stockanalysis.com/quote/krx/454910/statistics/"
SA_FC = SA + " forecast 頁（頁面日期 2026-11-06；營收與 EPS 2 位分析師、目標價 3 位）https://stockanalysis.com/quote/krx/454910/forecast/"
CEO = ("CEO Score Daily 2026-11-11：前三季合併營收 491.44 億韓元（+146%）；季營收 153／177／162 億；前三季營業損失 399 億（−7.3%）；第 3 季營業損失 134 億、淨損 183 億；"
       "北美占前三季營收 55%；ONExia 89.59% 股權約 356 億韓元（2025-09 完成）、2030 年營收目標 8,420 萬美元；2026 年營收指引年增逾 50%（7 月）；"
       "2023 年上市時公司估 2026 年淨利 942 億；工業人形 2031 年商用化 https://m.ceoscoredaily.com/page/view/2026111011000075795")
ZD = ("ZDNet Korea 2026-11-17：第 3 季營收 162 億韓元（+59%）、營業損失 134 億、毛利率 28.5%（+7.5pt）；北美營收 680 萬美元（+27%）；"
      "ONExia 在手訂單由去年底 1,490 萬美元降到 900 萬美元，預估年底逾 1,000 萬美元；7 月遷入費城新廠（面積逾 4 倍）；解決方案單價為手臂的 2–3 倍 https://zdnet.co.kr/view/?no=20261117142241")
DD = ("Digital Daily 2026-07-24：第 2 季營收 176.74 億韓元（約 +290%）、營業損失 144.17 億；上半年北美占營收 53%；"
      "自動化解決方案（產線末端 EOL、機台上下料 CMI）占營收 45% https://www.ddaily.co.kr/page/view/2026072417320505230")
GE = ("綠色經濟新聞 2026-03-19（引金融監督院電子公告）：FY2025 營收 329 億韓元（−29%）；ONExia 併表後自動化解決方案營收約 60 億韓元（占 18.2%）；"
      "ONExia 89.59% 股權約 356 億韓元，其餘股權 3–5 年內以買權取得；前五大客戶占比 29% → 17% https://greened.kr/news/articleView.html?idxno=338232")
QT = ("Quartr 2026-11-16 第 3 季摘要（二手摘要，非公司原文）：第 3 季營收 161.75 億韓元、營業損失 134.04 億、淨損 183.01 億；前三季毛利 139 億、營業成本 352 億、淨損 403 億、"
      "營業現金流出 320 億、研發 97 億；2026-09-30 現金及約當現金 531 億 https://quartr.com/events/doosan-robotics-454910-q3-2026_F119jfd2")
AD = "alphadistill.com 2026-04-27（AI 分析站，非券商；只作對照）：2025 年解決方案約占營收 18%、公司 2026 年目標約 46%；工廠稼動率約 19% https://alphadistill.com/report/925"
HI = "Hi 投資證券 2024-07-26 報告（舊，只作歷史對照）：2024 上半年產品占比 H 系列 38%、M 系列 27%、解決方案與其他 18%、A 系列 11%、E 系列 6% https://file.alphasquare.co.kr/media/pdfs/company-report/_26075049-454910.pdf"
SBS = "SBS Biz 2026-10-01 債市收盤：韓國國庫債 10 年期 4.436% https://biz.sbs.co.kr/amp/article/20000337916"
CSV = "Yahoo Finance 日線（physical_ai/data/closes2_20261109_20261120.csv）"
LINE_I = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"
def _peer_book(folder):
    """同業個股模型的現行成品（dist 只有一份）；不寫死檔名，同業升版後每週換價才不會因找不到舊檔而失敗。"""
    d = os.path.join("physical_ai", folder, "dist")
    x = [f for f in os.listdir(os.path.join(ROOT, d)) if f.endswith(".xlsx") and not f.startswith("~")]
    assert len(x) == 1, (d, x)
    return f"{d}/{x[0]}"


UBT, RBR, TMN, DOB = _peer_book("ubtech"), _peer_book("rainbow_robotics"), _peer_book("techman"), _peer_book("dobot")
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方，賣方有承銷與交易誘因）"
MED = "媒體轉述公司說法（立場：公司宣傳）"


# ---------------- 線模型與同業模型讀值（建置時依代號或標籤取數；值抄入對帳頁或 In 頁）----------------
def _load_line():
    wi = openpyxl.load_workbook(os.path.join(ROOT, LINE_I), data_only=True)["下游取數"]
    iid = {wi.cell(r, 1).value: r for r in range(1, wi.max_row + 1) if isinstance(wi.cell(r, 1).value, str)}
    rows = []   # (代號, 名稱, 低, 基準, 高, 單位, 來源檔, 儲存格, 用途)
    r = iid["IR.inst.cobot.2025.base"]
    rows.append(("IR.inst.cobot.2025", "全球協作機器人裝機 2025（實績）", None, wi.cell(r, 5).value, None, "台", LINE_I, f"下游取數!E{r}", "cobot"))
    for y in range(2026, 2033):
        rl, rb, rh = (iid[f"IR.inst.cobot.{y}.{t}"] for t in ("lo", "base", "hi"))
        rows.append((f"IR.inst.cobot.{y}", f"全球協作機器人裝機 {y}", wi.cell(rl, 5).value, wi.cell(rb, 5).value, wi.cell(rh, 5).value, "台", LINE_I, f"下游取數!E{rl}／E{rb}／E{rh}", "cobot"))
    r = iid["IR.share.cobot.2030.base"]
    rows.append(("IR.share.cobot.2030", "協作占全球工業機器人裝機比 2030（基準）", None, wi.cell(r, 5).value, None, "比例", LINE_I, f"下游取數!E{r}", "ref"))
    r = iid["IR.payback.cncobot"]
    rows.append(("IR.payback.cncobot", "國產協作回本期（中國一般工業）", None, wi.cell(r, 5).value, None, "年", LINE_I, f"下游取數!E{r}", "ref"))
    return rows


def _load_peer(path, col):
    """讀同業個股模型情境 B 的 FY2027 合併營收（PL 頁；依標籤找列）。"""
    ws = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)["PL"]
    start = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "情境 B（基準）")
    hdr = next(r for r in range(start, start + 4) if any(str(ws.cell(r, c).value or "").startswith("FY2027") for c in range(2, 14)))
    c = next(c for c in range(2, 14) if str(ws.cell(hdr, c).value or "").startswith("FY2027"))
    rr = next(r for r in range(start, ws.max_row + 1) if ws.cell(r, 1).value == "營收（合併）")
    v = ws.cell(rr, c).value
    assert isinstance(v, (int, float)) and openpyxl.utils.get_column_letter(c) == col, (path, c, v)
    return v, f"PL!{col}{rr}"


LINE_ROWS = _load_line()
UBT_REV27, UBT_CELL = _load_peer(UBT, "G")
RBR_REV27, RBR_CELL = _load_peer(RBR, "G")
TMN_REV27, TMN_CELL = _load_peer(TMN, "G")
DOB_REV27, DOB_CELL = _load_peer(DOB, "G")
_dw = openpyxl.load_workbook(os.path.join(ROOT, DOB), data_only=True)["In"]
DOB_IN = {_dw.cell(r, 1).value: _dw.cell(r, 5).value for r in range(1, _dw.max_row + 1) if isinstance(_dw.cell(r, 1).value, str)}

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. 公司揭露與說法（只作對照或尾端案例）")
inp("na_shr_9m", "北美占前三季營收（只作對照，不進模型）", "%", None, 0.55, None, "Interested-party", CEO, "上半年 53%（" + "Digital Daily 2026-07-24）；地區別金額未取得", MED)
inp("onx_bklg", "ONExia 在手訂單 2026-09 底（百萬美元；只作對照，不進模型）", "US$M", None, 9.0, None, "Interested-party", ZD, "去年底 14.9；公司預估年底逾 10", MED)
inp("onx_tgt30", "公司目標：ONExia 2030 年營收（百萬美元；只作對照，不進模型）", "US$M", None, 84.2, None, "Interested-party", CEO, "收購時的目標；ONExia 單獨營收未揭露（未取得）", CO)
inp("ipo_ni26", "2023 年上市時公司估計的 2026 年淨利（只作對照，不進模型）", "₩B", None, 94.2, None, "Interested-party", CEO, "用來衡量公司目標的歷史準確度", CO)
inp("guide_g26", "公司指引：2026 年營收年增下限（只作對照，不進模型）", "%", None, 0.50, None, "Interested-party", CEO, "2026-07 提出「年增逾 50%」；前三季已接近", CO)
inp("na_cut", "尾端：北美需求或關稅衝擊時，兩個分部營收自 FY2027 起的扣減比例（基準 0）", "%", None, 0.0, 0.25, "Assumed",
    "北美占前三季營收 55%（單一地區占營收一成以上）", "事件型尾端風險只進 Sens、不進基準（個股模型原則第 10 節第 19 條）；高案 25% 約為北美占比的一半")

sec("B. 命題模組一：自動化解決方案（產線末端包裝與碼垛 EOL、機台上下料 CMI；含美國 ONExia）＝成長路徑（線模型無對應變數）")
inp("sol_shr_q3", "自動化解決方案占 2026 第 3 季營收（只影響分部拆分，不影響合併營收）", "%", None, 0.6179, None, "Verified",
    "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）：分部營收附註推得第 3 季占比 61.79%", "前版假設 45%（上半年實績）")
for s, v, lo, hi, note in (("A", 9.0, None, None, "樂觀：費城新廠產能開出、年底交付集中"),
                           ("B", 7.0, 5.5, 9.0, "基準：沿用前版第 4 季值；第 3 季實績為方案 99.9 億、手臂 61.8 億，若占比延續，第 4 季方案約 96 億、手臂約 59 億，兩分部合計 155 億不變"),
                           ("C", 5.5, None, None, "保守：在手訂單由 1,490 萬美元降到 900 萬美元後的交付空窗")):
    inp(f"sol_q4_{s}", f"情境 {s}：自動化解決方案營收 2026 第 4 季", "₩B", lo, v, hi, "Assumed", note,
        "ONExia 在手訂單 900 萬美元（約 120 億韓元）為 2026-09 底值；公司稱第 4 季恢復接單（Interested-party）" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi, note in (("A", 0.60, None, None, "樂觀：新廠產能四倍、直銷與統包擴大；FY2027 約為 FY2026 的 1.6 倍"),
                           ("B", 0.40, 0.10, 0.60, "基準：新廠產能開出但在手訂單偏低；公司稱方案單價為手臂的 2–3 倍"),
                           ("C", 0.10, None, None, "保守：訂單回補慢、北美資本支出放緩")):
    inp(f"sol_g27_{s}", f"情境 {s}：自動化解決方案營收年增 FY2027", "%", lo, v, hi, "Assumed", note,
        "無公司年度指引。FY2025 約 60 億（併表 4 個月）、2026 上半年約 148 億（Derived）；ONExia 過去營收年均成長約 30% 為公司說法（Interested-party）" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi in (("A", 0.35, None, None), ("B", 0.22, 0.08, 0.35), ("C", 0.08, None, None)):
    inp(f"sol_gl_{s}", f"情境 {s}：自動化解決方案營收年增 FY2028 起", "%/年", lo, v, hi, "Assumed",
        "無公司年度指引；公司目標 ONExia 2030 年營收 8,420 萬美元（Interested-party）約等於情境 A 的 FY2030 水準",
        "公司上市時的 2026 年淨利估計（942 億）與實績（虧損）差距極大，公司目標不直接採用；高案等於情境 A")

sec("C. 命題模組二：協作機器人本體（M／H／A／E／P 系列手臂）＝前一年 ×(1＋全球協作裝機年增；線模型) ×(1＋份額與價格變化)")
for s, v, lo, hi, note in (("A", 10.0, None, None, "樂觀：年底旺季（2025 第 4 季合併營收 130 億、2024 第 4 季 115 億）"),
                           ("B", 8.5, 7.5, 10.0, "基準：沿用前版第 4 季值；第 3 季實績為方案 99.9 億、手臂 61.8 億，若占比延續，第 4 季方案約 96 億、手臂約 59 億，兩分部合計 155 億不變"),
                           ("C", 7.5, None, None, "保守：新一代機種上市前的觀望")):
    inp(f"arm_q4_{s}", f"情境 {s}：協作機器人本體營收 2026 第 4 季", "₩B", lo, v, hi, "Assumed", note, "分部金額公司未按季揭露（未取得）" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi, note in (("A", 0.08, None, None, "樂觀：新一代 5／10／20 公斤機種與 AI 軟體帶動份額回升"),
                           ("B", 0.0, -0.08, 0.08, "基準：隨全球協作裝機成長，份額與價格持平"),
                           ("C", -0.08, None, None, "保守：中國協作廠價格競爭延續")):
    inp(f"darm_{s}", f"情境 {s}：協作機器人本體份額與價格年變化（FY2027 起）", "%/年", lo, v, hi, "Assumed", note,
        "合併營收 FY2023 530 億 → FY2025 330 億（−38%），同期全球協作裝機成長：隱含份額與價格大幅流失（Derived）；2026 年回升。出貨台數與單價未找到，故不拆份額與單價" if s == "B" else "區間見情境 A／B／C 三列")

sec("D. 毛利率、營業費用與損益表下半段")
inp("gm_fy26", "合併毛利率 FY2026", "%", 0.27, 0.2828, 0.295, "Derived",
    "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）：前三季毛利 ÷ 營收＝28.28%，全年沿用",
    "前版用資料商推估的 27.5%。區間 27%–29.5% 為第 4 季毛利率上下約 5 個百分點。分部毛利率公司未揭露")
for s, v, lo, hi in (("A", 0.40, None, None), ("B", 0.34, 0.28, 0.40), ("C", 0.28, None, None)):
    inp(f"gm_lt_{s}", f"情境 {s}：合併毛利率 FY2030 起（FY2027–FY2030 由 FY2026 線性收斂）", "%", lo, v, hi, "Assumed",
        "歷史 FY2021 30.6%、FY2022 31.6%、FY2023 27.4%、FY2024 20.2%、FY2025 12.7%（Derived）；工廠稼動率約 19%（alphadistill 2026-04-27，未查核，不作依據）",
        "基準 34% 略高於歷史高點（規模與方案占比提高）；券商 2024 年曾預估 46%（舊，不採用）；高案 40% 等於情境 A")
inp("opex_fy26", "營業費用 FY2026", "₩B", 70.2, 72.19, 74.2, "Derived",
    "前三季毛利改用財報（28.28%）後，營業費用＝毛利 ＋ 營業損失 398.9 億；第 4 季約 185 億；全年 721.9 億", "FY2025 636 億、FY2024 506 億；前三季研發 97 億（Quartr 2026-11-16）")
for s, v, lo, hi, note in (("A", 0.0, None, None, "樂觀：新任代表理事以獲利為先，費用凍結"), ("B", 0.03, 0.0, 0.06, "基準：遷廠完成、擴編放緩，僅通膨調薪"), ("C", 0.06, None, None, "保守：AI 與人形研發持續擴編")):
    inp(f"gop_{s}", f"情境 {s}：固定營業費用年增 FY2027 起", "%/年", lo, v, hi, "Assumed", note,
        "營業費用 FY2023 337 億 → FY2024 506 億 → FY2025 636 億 → FY2026 約 715 億（Derived）；公司 2026-10 取得兩項國家研發課題，政府補助約 681 億韓元（多年期；CEO Score Daily 2026-11-11），入帳方式未取得" if s == "B" else "區間見情境 A／B／C 三列")
inp("vopx", "變動營業費用 ÷ 營收增量（FY2027 起）", "%", 0.05, 0.08, 0.12, "Assumed", "無揭露；類比機器人整機與系統整合廠的銷售與服務費用率約一成", "營收增量為正時才計")
inp("nonop_fy26", "業外淨額 FY2026", "₩B", None, -0.5, None, "Assumed", "前三季約 −4 億（淨損 403 億 − 營業損失 399 億；Derived）；第 3 季單季約 −49 億（性質未取得）", "FY2025 +39.8 億、FY2024 +46.5 億（利息收入為主）")
inp("nonop", "業外淨額 FY2027 起", "₩B", -3.0, 1.0, 4.0, "Assumed", "現金與短期金融商品 2026-06-30 合計 2,524 億韓元 × 約 3–4% 利息，扣 500 億長期借款與租賃利息；隨現金消耗下降", "區間 −30 億～+40 億")
inp("tax_fy26", "所得稅 FY2026", "₩B", None, 0.0, None, "Assumed", "FY2023–FY2025 幾乎為零（虧損，未認列遞延所得稅資產）", "金額小，不設區間")
inp("tax_w", "有效稅率（只對正的稅前利益；虧損不認列稅盾）", "%", 0.209, 0.231, 0.253, "Analogy", "類比：韓國法人稅級距（含地方所得稅）約 20.9%–24.2%；2026 年稅率調整後上緣約 25.3%（未回法條核對）", "累積虧損結轉未建模（偏保守）")
inp("div_r", "股利 ÷ 淨利", "%", None, 0.0, None, "Assumed", "未配息（派息紀錄未找到）", "只用於收支關卡")

sec("E. 現金流")
inp("da_fy26", "折舊攤銷 FY2026", "₩B", None, 12.0, None, "Derived", "近四季（至 2026-09-30）118.4 億；FY2025 72.2 億（" + SA_IS + "）", "遷廠與 ONExia 併表（無形資產攤銷）後上升")
inp("da_life", "折舊年限（FY2027 起：折舊攤銷＝前一年 ＋（資本支出 − 前一年折舊攤銷）÷ 年限）", "年", 6.0, 8.0, 10.0, "Assumed", "無揭露；類比輕資產組裝廠設備與租賃使用權資產 5–10 年", "年限短＝折舊向資本支出收斂較快")
inp("capex_fy26", "資本支出 FY2026", "₩B", 9.0, 12.0, 15.0, "Assumed", "FY2025 131 億；近四季（至 2026-06-30）135 億（" + SA_CF + "）", "2026 上半年遷廠（美國費城、韓國據點）後回落；公司稱投資負擔減輕（ZDNet Korea 2026-11-17）")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.05, 0.08, 0.12, "Assumed", "FY2023 5.9%、FY2024 7.0%、FY2025 39.8%（遷廠；Derived）", "水原廠稼動率低，擴產需求有限")
inp("dwc_fy26", "營運資金增加 FY2026", "₩B", -2.0, 3.0, 8.0, "Assumed", "上半年（應收＋存貨 − 應付）由 410 億降到 392 億（−18 億；Derived）；下半年隨營收回升", "前三季營業現金流出 320 億（Quartr 2026-11-16）")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起）", "%", 0.20, 0.35, 0.60, "Assumed",
    "營運資金 ÷ 年化營收：2026-06-30 約 59%、FY2025 124%、FY2024 118%（Derived；" + SA_BS + "）", "FY2024 存貨過度累積後去化中，增量比率取低於存量比率；區間 20%–60%")

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（2026-11-20 收盤，韓元）", "₩", None, 47500.0, None, "Verified", CSV + "：454910.KS 2026-11-20 收盤 47,500", "同檔 2026-11-09 收盤 48,800；資料商頁面 2026-09-10 為 71,900")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx_krw", "韓元兌美元（KRW=X，2026-11-20）", "KRW/USD", None, 1334.790039, None, "Verified", CSV + "：KRW=X 2026-11-20 1,334.79", "只用於把公司美元目標換算成韓元對照")
inp("fx_hkd", "港元兌美元（HKD=X，2026-11-20）", "HKD/USD", None, 7.8426, None, "Verified", CSV + "：HKD=X 2026-11-20 7.8426", "同業換算用")
inp("fx_cny", "人民幣兌美元（CNY=X，2026-11-20）", "CNY/USD", None, 6.6665, None, "Verified", CSV + "：CNY=X 2026-11-20 6.6665", "同業換算用")
inp("fx_hc", "港元 ÷ 人民幣", "HKD/CNY", None, "=fx_hkd/fx_cny", None, "Derived", "＝HKD=X ÷ CNY=X", "")
inp("sh_v", "評價日股數（已發行股份）", "百萬股", None, 64.82, None, "Verified", SA_BS + "：64.82 百萬股（FY2023 上市後未變）",
    "選擇權／RSU 未行使數量未取得（股份報酬 FY2025 17.4 億韓元）→ 不另加；法定原文（事業報告）未讀取")
inp("cash_v", "現金及約當現金（2026-09-30）", "₩B", None, 53.063, None, "Verified", "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）", "")
inp("sti_v", "短期金融商品（扣受限 0.378；2026-09-30）", "₩B", None, "=155.320-0.378", None, "Verified", "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）", "另有定期存款 515 億韓元質押給借款銀行；對應借款已列入有息負債扣除，故不再剔除這筆存款，避免重複扣")
inp("debt_v", "有息負債（2026-09-30；借款＋租賃負債）", "₩B", None, 77.185, None, "Verified", "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）：借款與租賃負債合計", "")
inp("mi_v", "類債務：ONExia 少數股權賣權負債 3.735＋淨確定給付負債 2.203（2026-09-30）", "₩B", None, "=3.735+2.203", None, "Verified", "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）",
    "賣權負債＝買回 ONExia 其餘約一成股權的義務；自股權價值扣除")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "Stub FCFF＝FY2026 FCFF × stub_frac（第 4 季約占四分之一，粗估）")
inp("rf", "無風險利率（韓國國庫債 10 年期）", "%", None, 0.04436, None, "Verified", SBS, "逾期：取值日 2026-10-01，與股價基準日相差超過 2 個交易日；2026-11-20 值未找到。與 physical_ai/rainbow_robotics 同一取值（跨模型一致）")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "韓國國家風險溢酬", "%", 0.004, 0.006, 0.009, "Assumed", "類比 Damodaran 對 Aa2 級主權的國家風險溢酬量級；原表未核對（未取得）", "區間 0.4%–0.9%；與 physical_ai/rainbow_robotics 同一取值")
inp("beta_raw", "原始 β（資料商 5 年）", "x", None, 3.51, None, "Verified", SA_ST + "：Beta (5Y) 3.51", "第二來源未取得；上市未滿 5 年，樣本期短")
inp("beta", "β（Blume 調整：0.67 × 原始 ＋ 0.33）", "x", 1.2, "=0.67*beta_raw+0.33", 3.51, "Derived", "DCF 標準規格第 2 節：兩來源 Blume 調整後中位數；本模型只取得一個來源", "低 1.2（一般硬體股）；高＝原始值")
inp("kd", "稅前負債成本", "%", None, "=rf+0.02", None, "Assumed", "rf ＋ 2pt；500 億長期借款的利率未找到", "負債占資本結構不到 3%，對 WACC 影響小")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("tv_alt", "終值替代法開關（0＝標準法；1＝終值改用 FCFF(FY2032) ×(1＋g) ÷ (WACC − g)）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節：敏感度須含終值替代法", "基準 0；高＝1 只用於 Sens")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "敏感度用開關，基準 0", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("dps_tgt", "評價日到目標時點之每股股利", "₩", None, 0.0, None, "Assumed", "未配息", "")
inp("w_dcf", "DCF 權重（其餘為同業 EV／營收法）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 Doosan Robotics 對同業的歷史相對倍數）", "第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業 EV／營收（FY2027；股價 2026-11-20 收盤；已有本專案個股模型者，分母用該模型情境 B 的 FY2027 營收；Comparable 用）")
inp("pxp_277810", "股價：Rainbow Robotics 277810.KQ（韓國；移動型人形、協作）", "₩", None, 408000.0, None, "Verified", CSV + "：277810.KQ 2026-11-20 收盤", "")
inp("sh_277810", "股數：Rainbow Robotics", "百萬股", None, 19.40, None, "Verified", RBR + " In 頁 sh_v（資料商 2026-06-30）", "")
inp("nc_277810", "淨現金：Rainbow Robotics", "₩B", None, "=15.914+40-0.41027", None, "Derived", RBR + " In 頁 cash_v＋sti_v − debt_v（2026-06-30）", "")
inp("rv_277810", "FY2027 營收：Rainbow Robotics（本專案個股模型情境 B）", "₩B", None, RBR_REV27, None, "Derived", RBR + " " + RBR_CELL + "（情境 B FY2027 合併營收）", "第四批補充第 4 點：同業已有本專案模型者，分母用該模型同口徑數字")
inp("evs_277810", "EV／營收 FY2027：Rainbow Robotics", "x", None, "=(pxp_277810*sh_277810/1000-nc_277810)/rv_277810", None, "Derived", "＝(股價 × 股數 − 淨現金) ÷ 營收", "K-IFRS；韓國掛牌。該模型以本公司為韓國同業，兩家互為同業（循環），不單獨作為基準")
inp("pxp_9880", "股價：優必選 UBTech 9880.HK（人形整機）", "HK$", None, 57.900002, None, "Verified", CSV + "：9880.HK 2026-11-20 收盤", "")
inp("sh_9880", "股數：優必選", "百萬股", None, 503.401373, None, "Verified", UBT + " In 頁 sh_v（港交所 2026 中期業績公告）", "")
inp("nc_9880", "淨現金扣少數股東權益：優必選（人民幣十億）", "¥B", None, "=2.381213+0.270055-0.997327-0.892396", None, "Derived", UBT + " In 頁 cash_v＋fvtpl_v − debt_v − mi_v（2026-06-30）", "")
inp("rv_9880", "FY2027 營收：優必選（本專案個股模型情境 B；人民幣十億）", "¥B", None, UBT_REV27, None, "Derived", UBT + " " + UBT_CELL + "（情境 B FY2027 合併營收）", "同上")
inp("evs_9880", "EV／營收 FY2027：優必選", "x", None, "=(pxp_9880*sh_9880/1000/fx_hc-nc_9880)/rv_9880", None, "Derived", "＝(港元市值 ÷ 港元／人民幣 − 淨現金) ÷ 營收", "中國企業會計準則；港股")
inp("pxp_2432", "股價：越疆 Dobot 2432.HK（協作機器人）", "HK$", None, 14.4, None, "Verified", CSV + "：2432.HK 2026-11-20 收盤", "")
inp("sh_2432", "股數：越疆", "百萬股", None, DOB_IN["sh_v"], None, "Verified", DOB + " In 頁 sh_v（公司年度報告）", "")
inp("nc_2432", "淨現金與金融資產（人民幣十億）：越疆", "¥B", None, (DOB_IN["cash_v"] + DOB_IN["sti_v"] + DOB_IN["oth_fin"] - DOB_IN["debt_v"]) / 1000, None, "Derived", DOB + " In 頁 cash_v＋sti_v＋oth_fin − debt_v（2026-06-30）", "")
inp("rv_2432", "FY2027 營收：越疆（本專案個股模型情境 B；人民幣十億）", "¥B", None, DOB_REV27 / 1000, None, "Derived", DOB + " " + DOB_CELL + "（情境 B FY2027 合併營收）", "")
inp("evs_2432", "EV／營收 FY2027：越疆", "x", None, "=(pxp_2432*sh_2432/1000/fx_hc-nc_2432)/rv_2432", None, "Derived", "＝(港元市值 ÷ 港元／人民幣 − 淨現金) ÷ 營收", "港股")
inp("pxp_4585", "股價：達明機器人 Techman 4585.TW（協作機器人；新台幣）", "NT$", None, 171.0, None, "Verified", CSV + "：4585.TW 2026-11-20 收盤", "")
inp("sh_4585", "股數：達明機器人（稀釋）", "百萬股", None, 105.879, None, "Verified", TMN + " In 頁 sh_v（2026-09-30 已發行＋認股待登記＋員工酬勞）", "")
inp("nc_4585", "金融資產：達明機器人（新台幣百萬；無借款）", "NT$M", None, 6809.661, None, "Verified", TMN + " In 頁 fin_v（2026-09-30）、debt_v＝0", "")
inp("rv_4585", "FY2027 營收：達明機器人（本專案個股模型情境 B；新台幣百萬）", "NT$M", None, TMN_REV27, None, "Derived", TMN + " " + TMN_CELL + "（情境 B FY2027 合併營收）", "同上")
inp("evs_4585", "EV／營收 FY2027：達明機器人", "x", None, "=(pxp_4585*sh_4585-nc_4585)/rv_4585", None, "Derived", "＝(股價 × 股數 − 金融資產) ÷ 營收", "IFRS；台股")
inp("ms_all", "非韓國同業 3 家（優必選、越疆、達明）EV／營收中位數（進 Comparable）", "x", None, "=MEDIAN(evs_9880,evs_2432,evs_4585)", None, "Derived", "少於 8 家，不做迴歸（第 10 節第 7 條）；四家差距極大（韓國掛牌 vs 港股、台股）",
    "Universal Robots 為 Teradyne 旗下部門、Neuromeka（348340.KQ）與 ROBOTIS（108490.KQ）不在收盤檔：報價日未取得，未納入")
inp("ms_kr", "韓國同業（Rainbow Robotics 1 家）EV／營收（只作對照，不進模型）", "x", None, "=evs_277810", None, "Derived", "韓國機器人股的掛牌地與題材溢價", "另作 Sens 案例；兩家互為同業，屬循環參照")
inp("ms_exkr", "非韓國同業（優必選、越疆、達明）EV／營收中位數（只作對照，不進模型）", "x", None, "=MEDIAN(evs_9880,evs_2432,evs_4585)", None, "Derived", "＝三家倍數的中位數", "另作 Sens 案例")
inp("ms_cobot", "協作純同業（越疆、達明）EV／營收平均（只作對照，不進模型）", "x", None, "=AVERAGE(evs_2432,evs_4585)", None, "Derived", "依商業模式的子群（第 10 節第 18 條；純展示）", "另作 Sens 案例")
inp("cons_rev26", "賣方共識 FY2026 營收（2 位分析師；只作對照，不進模型）", "₩B", None, 62.92, None, "Interested-party", SA_FC, "高 65.8、低 60.0；頁面日期 2026-11-06，第 3 季財報前後，時點未能確認", DV)
inp("cons_rev27", "賣方共識 FY2027 營收（只作對照，不進模型）", "₩B", None, 90.22, None, "Interested-party", SA_FC, "家數頁面未顯示；同上", DV)
inp("cons_eps26", "賣方共識 FY2026 EPS（韓元；只作對照，不進模型）", "₩", None, -740.84, None, "Interested-party", SA_FC, "2 位分析師；資料商標為調整後口徑", DV)
inp("cons_eps27", "賣方共識 FY2027 EPS（韓元；只作對照，不進模型）", "₩", None, -417.53, None, "Interested-party", SA_FC, "家數頁面未顯示", DV)
inp("cons_tp", "賣方共識目標價平均（3 位分析師；只作對照，不進模型）", "₩", None, 76000.0, None, "Interested-party", SA_FC, "中位數 62,000；低 54,000、高 112,000；頁面日期 2026-11-06（當日股價 50,400），共識評等「持有」。只作對照，不進模型", DV)
inp("ev_self", "Doosan Robotics 現行 EV／賣方共識 FY2027 營收（只作對照，不進模型）", "x", None, "=(px*sh_v/1000-(cash_v+sti_v+invs_v-debt_v))/cons_rev27", None, "Derived", "＝(市值 − 淨現金) ÷ 賣方共識 FY2027 營收", "")
inp("invs_v", "金融投資與關係企業（公司債 35.942＋Pleto 股權 2.400＋關係企業 15.587；2026-09-30）", "₩B", 0.0, "=35.942+2.400+15.587", None, "Verified", "公司 2026 年第三季分期報告書（合併財務報表與附註，2026-09-30）", "DCF 標準規格第 3a 節：非營業投資以帳面值計入；低案 0")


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
    for f, lab in FAMS:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 70

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（K-IFRS 合併；₩B）。FY 為年度；H1'26＝2026 上半年（資產負債表 2026-06-30）；9M'26＝2026 前三季。公式只引用本頁儲存格（定義名稱 h_*）。分部營收＝媒體轉述的占比 × 營收（Derived）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "H1'26", "9M'26", "標記", "來源"])
    HK = ("23", "24", "25", "h126", "9m26")
    # (鍵, 標籤, FY23, FY24, FY25, H1'26, 9M'26, 標記, 來源)；字串中的 {k} 於寫入時換成該鍵所在列號
    HR = [
        ("rev", "營收", 53.038, 46.830, 32.978, "=15.295+17.674", "=15.295+17.674+16.175", "Verified",
         SA_IS + "；季度：" + SA_Q + "；第 3 季 161.75 億＝近四季（至 2026-09-30）621.46 億 − 前三季已知季度，與 " + "Quartr 2026-11-16、CEO Score Daily 2026-11-11（前三季 491.44 億）相符"),
        ("s_sol", "占比：自動化解決方案（EOL、CMI；含 ONExia）", None, None, 0.182, 0.45, None, "Derived", GE + "；H1'26：" + DD + "。FY2023、FY2024 與 9M'26 的占比見 B、C、F 欄（無來源）"),
        ("sol", "自動化解決方案 營收", None, None, "=D{rev}*D{s_sol}", "=E{rev}*E{s_sol}", None, "Derived", "＝占比 × 營收；FY2025 報導金額約 60 億韓元"),
        ("arm", "協作機器人本體 營收", None, None, "=D{rev}-D{sol}", "=E{rev}-E{sol}", None, "Derived", "殘差＝營收 − 自動化解決方案（含軟體、服務與零件，細項未取得）"),
        ("cogs", "營業成本", 38.485, 37.387, 28.805, "=(15.295-4.261)+(17.674-4.638)", "=F{rev}-(4.261+4.638+4.318)", "Verified",
         SA_IS + "；H1'26＝營收 − 毛利（" + SA_Q + "）；9M'26 毛利 132.17 億＝近四季毛利 144.17 億 − 2025 第 4 季 12.00 億（Derived；二手摘要為 139 億，口徑差異未能核對）"),
        ("op", "營業利益（損失）", -19.168, -41.202, -59.472, "=-12.069-14.417", "=-12.069-14.417-13.404", "Verified", SA_IS + "；" + SA_Q + "；第 3 季 −134.04 億（Quartr 2026-11-16；與近四季推得值相符）"),
        ("sga", "銷售及管理費用（資料商分類）", 29.578, 35.957, 44.072, None, None, "Verified", SA_IS + "；與研發合計不等於營業費用，差額為其他營業費用"),
        ("rd", "研發費用（資料商分類；FY2024 起分類改變）", 0.6555, 7.910, 8.545, None, 9.7, "Verified", SA_IS + "；9M'26 97 億為 Quartr 2026-11-16（Interested-party）"),
        ("pbt", "稅前利益（損失）", -15.874, -36.553, -55.495, None, None, "Verified", SA_IS),
        ("tax", "所得稅", 0.0, 0.00835, 0.00001, None, None, "Verified", SA_IS),
        ("ni", "淨利（損失）", -15.874, -36.561, -55.495, "=-9.165-12.792", "=-9.165-12.792-18.301", "Verified", SA_IS + "；" + SA_Q + "；第 3 季 −183.01 億（Quartr 2026-11-16、CEO Score Daily 2026-11-11）"),
        ("eps", "基本每股盈餘（韓元）", -300.18, -564.04, -856.15, None, None, "Verified", SA_IS),
        ("wsh", "加權平均股數（百萬股；淨利 ÷ EPS）", "=B{ni}/B{eps}*1000", "=C{ni}/C{eps}*1000", "=D{ni}/D{eps}*1000", None, None, "Derived", "＝淨利 ÷ 基本 EPS（FY2023 於 10 月上市增資，加權股數較低）"),
        ("da", "折舊攤銷", 4.356, 6.146, 7.223, None, None, "Verified", SA_CF),
        ("cx", "資本支出", 3.124, 3.299, 13.138, None, None, "Verified", SA_CF),
        ("sbc", "股份報酬", 0.42069, 0.94417, 1.741, None, None, "Verified", SA_CF),
        ("acq", "收購支出（ONExia）", None, None, 31.420, None, None, "Verified", SA_CF + "；媒體報導總對價約 356 億（含增資）"),
        ("ar", "應收帳款（期末）", 25.943, 30.334, 26.300, 25.069, None, "Verified", SA_BS),
        ("inv", "存貨（期末）", 14.154, 29.307, 19.010, 19.440, None, "Verified", SA_BS),
        ("ap", "應付帳款（期末）", 5.894, 4.321, 4.333, 5.320, None, "Verified", SA_BS),
        ("cash", "現金及約當現金（期末）", 305.424, 265.536, 156.739, 96.517, 53.1, "Verified", SA_BS + "；9M'26 531 億為 Quartr 2026-11-16（Interested-party）"),
        ("sti", "短期金融商品（期末）", 76.582, 9.680, 40.399, 155.844, None, "Verified", SA_BS),
        ("debt", "有息負債（借款＋租賃負債；期末）", 5.201, 2.689, 16.045, 83.667, None, "Verified", SA_BS + "；H1'26 含 2026 第 2 季新增長期借款 500 億"),
        ("ppe", "有形資產（期末）", 12.997, 13.684, 31.369, 49.640, None, "Verified", SA_BS),
        ("gw", "商譽與其他無形資產（期末）", 2.965, 3.441, "=24.109+23.475", "=25.900+22.554", None, "Verified", SA_BS + "；FY2025 起含 ONExia 商譽"),
        ("eq", "股東權益（期末）", 438.808, 402.501, 348.595, 329.232, None, "Verified", SA_BS),
        ("ocf", "營業現金流", -27.199, -43.770, -17.323, None, -32.0, "Verified", SA_CF + "；9M'26 −320 億為 Quartr 2026-11-16（Interested-party）"),
    ]
    HROW = {k: 3 + i for i, (k, *_) in enumerate(HR)}
    for i, row in enumerate(HR, 3):
        k, lab = row[0], row[1]
        H.cell(i, 1, lab)
        for j, v in enumerate(row[2:7]):
            if isinstance(v, str) and "{" in v: v = v.format(**HROW)
            c = H.cell(i, 2 + j, v if v is not None else "未取得")
            if v is not None and k not in ("sol", "arm", "wsh"): c.font = BLUE
            dn(f"h_{k}_{HK[j]}", f"Hist!${'BCDEF'[j]}${i}")
        H.cell(i, 7, row[7]); H.cell(i, 8, row[8])
    for L in "DE": H[f"{L}{HROW['s_sol']}"].number_format = "0.0%"
    i = 3 + len(HR)
    H.cell(i, 1, "毛利（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['rev']}-{L}{HROW['cogs']}") for j, L in enumerate("BCDEF")]
    for j, L in enumerate("BCDEF"): dn(f"h_gp_{HK[j]}", f"Hist!${L}${i}")
    HROW["gp"] = i; i += 1
    H.cell(i, 1, "毛利率（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['gp']}/{L}{HROW['rev']}") for j, L in enumerate("BCDEF")]
    for L in "BCDEF": H[f"{L}{i}"].number_format = "0.0%"
    HROW["gm"] = i; i += 1
    H.cell(i, 1, "營業費用合計（＝毛利 − 營業利益；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['gp']}-{L}{HROW['op']}") for j, L in enumerate("BCDEF")]
    HROW["opx"] = i; i += 1
    H.cell(i, 1, "業外淨額（＝稅前 − 營業利益；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['pbt']}-{L}{HROW['op']}") for j, L in enumerate("BCD")]
    HROW["nop"] = i; i += 1
    H.cell(i, 1, "檢查：分部合計 − 營收（FY2025、H1'26；應為 0）")
    for L in "DE": H[f"{L}{i}"] = f"=ROUND({L}{HROW['sol']}+{L}{HROW['arm']}-{L}{HROW['rev']},6)"
    i += 1
    H.cell(i, 1, "營運資金（應收＋存貨 − 應付；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['ar']}+{L}{HROW['inv']}-{L}{HROW['ap']}") for j, L in enumerate("BCDE")]
    HROW["wc"] = i; i += 1
    H.cell(i, 1, "營運資金 ÷ 年化營收（Derived）")
    for L in "BCD": H[f"{L}{i}"] = f"={L}{HROW['wc']}/{L}{HROW['rev']}"
    H[f"E{i}"] = f"=E{HROW['wc']}/(E{HROW['rev']}*2)"; i += 1
    H.cell(i, 1, "淨現金（現金＋短期金融商品 − 有息負債；Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['cash']}+{L}{HROW['sti']}-{L}{HROW['debt']}") for j, L in enumerate("BCDE")]
    HROW["nc"] = i; i += 1
    H.cell(i, 1, "2026 第 3 季營收（＝9M'26 − H1'26；Derived）"); H[f"F{i}"] = f"=F{HROW['rev']}-E{HROW['rev']}"; dn("h_rev_q3", f"Hist!$F${i}"); HROW["q3"] = i; i += 1
    H.cell(i, 1, "2026 第 3 季毛利率（Derived；公司說法 28.5%）"); H[f"F{i}"] = f"=(F{HROW['gp']}-E{HROW['gp']})/F{HROW['q3']}"; H[f"F{i}"].number_format = "0.0%"; HROW["q3gm"] = i; i += 1
    H.cell(i + 1, 1, "FY2023、FY2024 的分部營收與 9M'26 的分部占比：未取得（本輪未讀取金融監督院電子公告的事業報告與分期報告原文）。年度數字取自資料商彙整的法定財報；2026 年各季營收、營業損失、淨損另以 CEO Score Daily、ZDNet Korea、Digital Daily 的報導核對。"
           "9M'26 稅前利益與 2026-09-30 完整資產負債表：未取得。2026 第 3 季毛利率三個來源不一致（資料商推得約 26.7%、二手摘要推得約 30.9%、公司說法 28.5%），未能核對。")
    H.column_dimensions["A"].width = 56; H.column_dimensions["H"].width = 60

    # ---------------- 對帳（線層級變數）----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型讀取的線層級變數（線 2a 工業機器人〔協作〕；值抄自線模型「下游取數」頁，標明來源檔與儲存格；線低／基準／高 → 本模型情境 C／B／A）"
    hdr(RE, 2, ["代號", "名稱", "線低", "線基準", "線高", "單位", "來源檔與儲存格", "本模型用途", "標記"])
    LR = {}
    USE = {"cobot": "PL 全球協作裝機列（年增帶動協作機器人本體營收；情境 A 讀高、B 讀基準、C 讀低）", "ref": "說明與對照，未進公式"}
    for i, (k, lab, lo, b, hi, u, f, cell, use) in enumerate(LINE_ROWS, 3):
        RE.cell(i, 1, k); RE.cell(i, 2, lab)
        for j, v in enumerate((lo, b, hi)):
            if v is not None: RE.cell(i, 3 + j, v).font = BLUE
        RE.cell(i, 6, u); RE.cell(i, 7, f + " " + cell); RE.cell(i, 8, USE[use]); RE.cell(i, 9, "Derived（線模型輸出）"); LR[k] = i
    i = 3 + len(LINE_ROWS) + 1
    RE.cell(i, 1, "本模型情境對應（Derived；PL 引用本區）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "年度", "情境 A（線高）", "情境 B（線基準）", "情境 C（線低）", "說明"]); i += 1
    MAP = {}
    for y in range(2025, 2033):
        RE.cell(i, 1, "全球協作機器人裝機（台）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC):
            RE.cell(i, 3 + j, f"=D{LR['IR.inst.cobot.2025']}" if y == 2025 else f"={LINE_COL[s]}{LR['IR.inst.cobot.' + str(y)]}")
        RE.cell(i, 6, "2025 為實績（三情境相同）；2026 起讀線模型低／基準／高"); MAP[("cobot", y)] = i; i += 1
    i += 1
    RE.cell(i, 1, "一致性對照（Derived）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "本模型", "線模型或前一年", "差或比", "說明"]); i += 1
    RE.cell(i, 1, "FY2026 協作機器人本體營收年增（情境 B）vs 線模型 2026 全球協作裝機年增"); RE.cell(i, 3, f"=D{LR['IR.inst.cobot.2026']}/D{LR['IR.inst.cobot.2025']}-1"); RE.cell(i, 4, f"=B{i}-C{i}")
    RE.cell(i, 5, "「差或比」欄為兩者差（百分點）：正值＝2026 年份額與價格回升（2025 年基期低）"); RE_CB = i; i += 1
    RE.cell(i, 1, "協作機器人本體營收 ÷ 全球協作裝機（百萬韓元／台；FY2026 情境 B vs FY2025）"); RE.cell(i, 4, f"=B{i}/C{i}")
    RE.cell(i, 5, "份額 × 單價的乘積（出貨台數與單價未找到，故不拆）；「差或比」欄為 FY2026 ÷ FY2025"); RE_PU = i; i += 1
    RE_NOTE = i
    RE.cell(i, 1, "與線模型不一致的自設值：(1) 自動化解決方案（產線末端包裝與碼垛、機台上下料；含 ONExia）在線模型沒有對應變數（線 2a 只有機器人裝機台數與減速機需求，沒有系統整合市場規模），本模型以成長路徑自設（Assumed，三情境加區間），並與公司的 ONExia 2030 年營收目標對照（Recon 頁）。"
               "(2) 協作機器人本體的出貨台數與單價公司未揭露（未找到），不拆份額與單價，改以營收增速對應線模型全球協作裝機年增，再乘份額與價格年變化（Assumed）。(3) 合併毛利率以公司實績為起點，不採線模型的整機定價毛利率。其餘線變數（全球協作裝機）直接讀值，無自設值。人形機器人：公司目標 2031 年商用化，模型期間內不計營收，未讀線 2b。")
    i += 1
    RE_SCOPE = i
    RE.cell(i, 1, "實體 AI 分部比重（第四批補充第 5 點）：Doosan Robotics 為純機器人公司，兩個分部（協作機器人本體、自動化解決方案）全屬實體 AI，占營收與占估值皆為全部，非多角化公司；評等主要由「營業費用相對毛利的缺口能否在模型期間內補上」決定，兩個分部中以自動化解決方案的成長假設影響較大。")
    RE.column_dimensions["A"].width = 54; RE.column_dimensions["B"].width = 34; RE.column_dimensions["G"].width = 60; RE.column_dimensions["H"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（自動化解決方案＝成長路徑；協作機器人本體＝隨全球協作裝機）→ 分部營收 → 標準損益表 → 現金流（₩B；FY2023–FY2025 實績、FY2026＝前三季實績＋第 4 季假設、FY2027 起模型；K-IFRS）"
    PR = {}; rr = 3
    labs = [("cbi", "協作本體：全球協作機器人裝機（台；線模型）"), ("cbg", "協作本體：全球協作裝機年增"), ("arg", "協作機器人本體 營收年增"), ("solg", "自動化解決方案 營收年增"),
            ("arm", "協作機器人本體 營收"), ("sol", "自動化解決方案 營收"),
            ("rev", "營收（合併）"), ("chk", "檢查：分部合計 − 合併營收"), ("solshr", "自動化解決方案占合併營收"), ("gr", "營收年增率"),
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
                    w("arm", "=h_arm_25"); w("sol", "=h_sol_25")
                    w("chk", f"=ROUND({cell('arm')}+{cell('sol')}-{cell('rev')},6)"); w("solshr", f"={cell('sol')}/{cell('rev')}")
                w("cogs", f"=h_cogs_{t}"); w("gp", f"={cell('rev')}-{cell('cogs')}"); w("op", f"=h_op_{t}"); w("opx", f"={cell('gp')}-{cell('op')}")
                w("pbt", f"=h_pbt_{t}"); w("nop", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{t}"); w("ni", f"=h_ni_{t}")
                w("sh", f"=h_wsh_{t}"); w("eps", f"=h_eps_{t}"); w("da", f"=h_da_{t}"); w("cx", f"=h_cx_{t}")
                if y >= 2024:
                    pt = str(y - 1)[2:]
                    w("dwc", f"=(h_ar_{t}+h_inv_{t}-h_ap_{t})-(h_ar_{pt}+h_inv_{pt}-h_ap_{pt})")
            elif y == 2026:
                w("arm", f"=h_arm_h126+h_rev_q3*(1-sol_shr_q3)+arm_q4_{s}"); w("sol", f"=h_sol_h126+h_rev_q3*sol_shr_q3+sol_q4_{s}")
                w("gm", "=gm_fy26"); w("opx", "=opex_fy26"); w("nop", "=nonop_fy26"); w("tax", "=tax_fy26"); w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26")
                w("dwc", "=dwc_fy26")
            else:
                cut = "*(1-na_cut)" if y == 2027 else ""
                w("arm", f"={prev('arm')}*(1+{cell('cbg')})*(1+darm_{s}){cut}")
                w("sol", f"={prev('sol')}*(1+sol_g27_{s}){cut}" if y == 2027 else f"={prev('sol')}*(1+sol_gl_{s})")
                w("gm", f"=gm_fy26+(gm_lt_{s}-gm_fy26)*MIN(1,({y}-2026)/4)")
                w("opx", f"={prev('opx')}*(1+gop_{s})+vopx*MAX(0,{cell('rev')}-{prev('rev')})")
                w("nop", "=nonop"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("sh", "=sh_v")
                w("cx", f"=fc_cx*{cell('rev')}"); w("da", f"={prev('da')}+({cell('cx')}-{prev('da')})/da_life")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            if y >= 2026:
                w("rev", f"={cell('arm')}+{cell('sol')}")
                w("chk", f"=ROUND({cell('arm')}+{cell('sol')}-{cell('rev')},6)"); w("solshr", f"={cell('sol')}/{cell('rev')}")
                w("arg", f"={cell('arm')}/{prev('arm')}-1"); w("solg", f"={cell('sol')}/{prev('sol')}-1")
                w("cogs", f"={cell('rev')}*(1-{cell('gm')})"); w("gp", f"={cell('rev')}-{cell('cogs')}")
                w("op", f"={cell('gp')}-{cell('opx')}"); w("pbt", f"={cell('op')}+{cell('nop')}"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("eps", f"={cell('ni')}/{cell('sh')}*1000")
                w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("div", f"=MAX(0,{cell('ni')})*div_r"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            else:
                w("gm", f"={cell('gp')}/{cell('rev')}")
            if y >= 2024:
                w("gr", f"={cell('rev')}/{prev('rev')}-1")
                w("nig", f'=IF({prev("ni")}<=0,"N/M（前一年虧損）",{cell("ni")}/{prev("ni")}-1)')
            w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
        P.cell(R["arm"], 2, "FY2026＝上半年＋第 3 季 ×(1 − 方案占比)＋第 4 季假設；FY2027 起＝前一年 ×(1＋全球協作裝機年增)×(1＋份額與價格變化)")
        P.cell(R["sol"], 2, "FY2026＝上半年＋第 3 季 × 方案占比＋第 4 季假設；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["rev"], 2, "FY2023、FY2024 分部拆分未取得，只有合併營收")
        P.cell(R["gm"], 2, "FY2026 為前三季實績推得；FY2030 起為情境值，中間線性")
        P.cell(R["opx"], 2, "FY2027 起＝前一年 ×(1＋固定費用年增)＋變動費用率 × 營收增量")
        P.cell(R["nop"], 2, "實績＝稅前 − 營業利益（利息收入為主）")
        P.cell(R["tax"], 2, "FY2027 起只對正的稅前利益課稅，虧損不認列稅盾")
        P.cell(R["sh"], 2, "未建融資模組，股數不變（非控制權益未取得，淨利全歸母公司）")
        P.cell(R["da"], 2, "FY2027 起＝前一年＋（資本支出 − 前一年）÷ 折舊年限")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率；股份報酬不加回")
        for k in ("gr", "cbg", "arg", "solg", "solshr", "gm", "opm", "nim", "nig"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for y in YRS:
            for k in ("cbi", "eps"): P[f"{COL[y]}{R[k]}"].number_format = "#,##0"
        PR[s] = R; rr = b + len(labs) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 36
    B_ = PR["B"]
    RE.cell(RE_CB, 2, f"=PL!F{B_['arg']}")
    RE.cell(RE_PU, 2, f"=PL!F{B_['arm']}/PL!F{B_['cbi']}*1000"); RE.cell(RE_PU, 3, f"=PL!E{B_['arm']}/PL!E{B_['cbi']}*1000")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；韓元計（₩B，每股為韓元）"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（₩B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（長期借款＋租賃負債）"; D["B5"] = "=debt_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30）＝現金＋短期金融商品＋金融投資 − 有息負債 − 類債務"; D["B10"] = "=cash_v+sti_v+invs_v-debt_v-mi_v"; dn("dcf_nc", "DCF!$B$10")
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
                 ("＋淨現金（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("股權價值（₩B）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，韓元）", f"=MAX(0,B{t+7})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（韓元；×(1＋ke)^t − 期間股利）", f"=B{t+8}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M（EV≤0）\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(G{b+1}>0,B{t+2}/G{b+1},\"N/M（NOPAT≤0）\")"),
                 ("檢查：終值假設是否自洽（終端年 EBIT 為負時不自洽）", f"=IF(G{b}<0,\"終值假設不自洽，該情境 DCF 不作估值依據\",\"自洽\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 9, ps=t + 8, ev=t + 4, eq=t + 7, tvs=t + 10, cons=t + 12, chk=b + 6)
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
    r_dcf = vrow("DCF 情境價值推到 12 個月後（韓元）", [f"=dcf_{s}" for s in SC], "DCF 頁；股權價值為負時依有限責任取零")
    cf = lambda s, k, c="G": f"PL!{c}{PR[s][k]}"
    r_ev = vrow("EV（FY2028 營收 × 同業 EV／營收中位數，₩B）", [f"={cf(s,'rev','H')}*ms_all" for s in SC],
                "兩個分部同屬機器人整機與自動化，用同一組同業（優必選、越疆、達明）；取用年度 FY2028：目標價在 12 個月後，前瞻倍數乘那時的未來 12 個月，與 DCF 同一時點；改用 FY2027 的結果見下方對照列")
    r_nct = vrow("目標時點淨現金（₩B）＝2026-09-30 淨現金 ＋ Stub FCFF ＋ FY2027 FCFF", [f"=dcf_nc+{cf(s,'fcff','F')}*stub_frac+{cf(s,'fcff','G')}" for s in SC], "虧損期現金消耗計入")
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
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 跨頁範圍：第二個端點不重複工作表名（第四批補充 7）
    V.cell(vr, 6, "＝PL 頁各情境 FY2026–FY2030 五格相加"); vr += 1
    r_gchk = vr; V.cell(vr, 1, "檢查：收支關卡 − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, "=ROUND(" + "BCD"[j] + f"{r_gate}-(" + "+".join(f"PL!{c}{PR[s]['fcfad']}" for c in "FGHIJ") + "),6)")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_cov = one("收支缺口 ÷ 2026-09-30 淨現金（情境 B；>1＝現金不足以支應，需再融資）", f"=IF(B{r_vg}<0,-B{r_vg}/dcf_nc,0)", "模型未建融資模組；以現價增資的稀釋見下一列")
    r_dil = one("收支缺口超過淨現金的部分 ÷ 現價市值（情境 B；以現價增資的稀釋量級）", f"=MAX(0,-B{r_vg}-dcf_nc)/(px*sh_v/1000)", "只呈現量級；未來新股不進 DCF 每股價值")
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
    r_evs = one("隱含 EV／營收：加權目標價隱含 EV ÷ 情境 B FY2028 營收", f"=(B{r_tp}*sh_v/1000-dcf_nc)/PL!H{B_['rev']}", "分母：模型情境 B FY2028 營收")
    r_pxs = one("現價 EV ÷ 情境 B FY2027 營收（倍）", f"=(px*sh_v/1000-dcf_nc)/PL!G{B_['rev']}", "分母：模型情境 B FY2027 營收")
    r_self = one("現價 EV／營收（情境 B FY2027）÷ 同業中位數", f"=B{r_pxs}/ms_all", "只作對照")
    r_y27 = one("對照：Comparable 改用 FY2027 營收時的加權目標價（韓元）", "=" + "+".join(f"w_{s}*(w_dcf*dcf_{s}+(1-w_dcf)*rel_k*MAX(0,{cf(s,'rev')}*ms_all+{'BCD'[SC.index(s)]}{r_nct})/sh_v*1000)" for s in SC), "少算一年的舊口徑；只作對照")
    r_need = one("支持現價所需 FY2027 營收（以同業中位數倍數，₩B）", "=(px*sh_v/1000-dcf_nc)/ms_all", "反向檢驗：市值 − 淨現金 ＝ 營收 × 同業中位數")
    r_needk = one("支持現價所需 FY2027 營收（以韓國同業 Rainbow Robotics 倍數，₩B；顯示用）", "=(px*sh_v/1000-dcf_nc)/ms_kr", "反向檢驗：改用韓國掛牌同業的倍數")
    r_b27 = one("模型情境 B FY2027 營收（₩B）", f"=PL!G{B_['rev']}", "對照上兩列")
    r_a27 = one("模型情境 A FY2027 營收（₩B）", f"=PL!G{PR['A']['rev']}", "對照")
    r_cs27 = one("賣方共識 FY2027 營收（₩B；顯示用）", "=cons_rev27", "Interested-party；只作對照")
    def first_pos(R):
        f = '"模型期間內未轉正"'
        for y in range(2032, 2025, -1): f = f'IF(PL!{COL[y]}{R["op"]}>0,"FY{y} 轉正",{f})'
        return "=" + f
    r_be = one("情境 B 營業利益轉正的年度（模型期間 FY2026–FY2032）", first_pos(B_), "只呈現；不進目標價")
    r_bea = one("情境 A 營業利益轉正的年度（模型期間 FY2026–FY2032）", first_pos(PR["A"]), "只呈現；不進目標價")
    r_half = one("三情境目標價相對現價一半的判定", f'=IF(MAX(B{r_tps}:D{r_tps})<0.5*px,"三個情境的目標價都低於現價的一半","最高的情境目標價不低於現價的一半")', "方向字樣由公式依數值決定")
    for rr_ in (r_up, r_a1, r_a2, r_a3): V[f"B{rr_}"].number_format = "+0.0%;-0.0%"
    V[f"B{r_dil}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_ev, r_nct):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_px): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 72; V.column_dimensions["F"].width = 60
    VR = dict(y27=r_y27, tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, gchk=r_gchk, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, ev=r_ev, nct=r_nct, pd2=r_pd2, evs=r_evs, gj=r_gj, cov=r_cov, dil=r_dil, wk=r_wk, self=r_self, px=r_px,
              pxs=r_pxs, need=r_need, needk=r_needk, b27=r_b27, a27=r_a27, cs27=r_cs27, be=r_be, bea=r_bea, half=r_half)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與賣方共識、公司指引與目標、線模型對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "賣方共識或公司說法", "差", "說明"])
    rc = [("FY2026 營收 vs 賣方共識", f"=PL!F{B_['rev']}", "=cons_rev26", "資料商彙整 2 位分析師（頁面日期 2026-11-06，第 3 季財報前後，時點未能確認；Interested-party）。前三季實績 491 億，共識隱含第 4 季約 138 億"),
          ("FY2027 營收 vs 賣方共識", f"=PL!G{B_['rev']}", "=cons_rev27", "同上；模型低於共識的部分主要來自自動化解決方案的成長假設"),
          ("FY2026 EPS（韓元）vs 賣方共識", f"=PL!F{B_['eps']}", "=cons_eps26", "共識為資料商調整後口徑；第 3 季淨損 183 億（含業外損失約 49 億）可能尚未反映"),
          ("FY2027 EPS（韓元）vs 賣方共識", f"=PL!G{B_['eps']}", "=cons_eps27", "共識隱含 FY2027 淨損約 271 億韓元；模型情境 B 的虧損較大，差在毛利率與營業費用路徑（皆為 Assumed）"),
          ("FY2026 營收年增 vs 公司指引下限", f"=PL!F{B_['gr']}", "=guide_g26", "公司 2026-07 指引「年增逾 50%」（Interested-party）；基準高於指引下限，前三季已達 FY2025 全年的 1.49 倍"),
          ("FY2030 自動化解決方案營收 vs 公司的 ONExia 2030 年營收目標（₩B）", f"=PL!J{B_['sol']}", "=onx_tgt30*fx_krw/1000", "口徑不同：模型列含 ONExia 以外的方案營收；公司目標換算韓元用 2026-11-20 匯率。公司目標約等於情境 A 水準"),
          ("FY2026 淨利 vs 2023 年上市時公司估計（₩B）", f"=PL!F{B_['ni']}", "=ipo_ni26", "用來衡量公司目標的歷史準確度：上市時估 2026 年淨利 942 億，實際為虧損"),
          ("加權目標價 vs 賣方共識目標價平均（韓元）", "=tp", "=cons_tp", "3 位分析師平均 76,000、中位數 62,000（頁面日期 2026-11-06；Interested-party，只作對照）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本格點掃描＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"])
        fmt = "0.0%" if item["key"].startswith(("sol", "gm", "gop")) else "0.0"
        for col in (3, 4):
            if isinstance(RC.cell(i, col).value, (int, float)): RC.cell(i, col).number_format = fmt
        i += 1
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
        SE.cell(sr, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（原則第 10 節第 32 條）。情境專屬驅動以「情境 B 改為情境 A／C 值」呈現。基準目標價遠低於現價，相對基準的百分比很大並不代表評等翻轉，評等見最右欄。情境 B、C 的 DCF 每股價值為零（股權價值為負取零），只動情境 B 的案例多半不改變 DCF 目標價。")
        SE.cell(sr + 1, 1, "說明：資本支出、營運資金隨營收等比例變動（第 44 條）；折舊攤銷依折舊年限向資本支出收斂。相對倍數係數基準即為 1.00（未調整），「相對倍數係數＝1」案例＝基準。北美需求或關稅衝擊為事件型尾端案例（基準 0）。「同業倍數只用韓國同業」案例的同業（Rainbow Robotics）在本專案的個股模型以本公司為韓國同業，兩者互為參照（循環），該案例只表示「若市場持續給韓國機器人股現行倍數」的結果，不是獨立證據。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 40

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("題材與籌碼推升股價（放空方風險）：斗山集團持股約半數、韓國機器人股受人形與實體 AI 題材帶動，股價可長期與基本面脫鉤", "否", "模型只估基本面價值；價格動能與籌碼不在模型內", "韓國機器人類股倍數、融券與借券餘額、外資持股"),
             ("人形機器人與代理式機器人作業系統的選擇權（上行尾端）：公司目標 2027 年推出作業系統方案、2031 年工業人形商用化", "否", "模型期間內無營收證據；時程為公司說法", "具名訂單、國家研發課題進度、人形原型發表"),
             ("地區集中：北美占前三季營收 55%，受關稅與美國製造業資本支出循環影響", "是（尾端 Sens，基準 0）", "事件型尾端風險只進 Sens", "北美營收占比、ONExia 在手訂單、美國機器人訂單統計"),
             ("ONExia 在手訂單下滑（1,490 萬 → 900 萬美元）與新廠稼動不足", "部分（情境 C 的方案成長）", "訂單為公司說法", "季報在手訂單、北美營收"),
             ("協作機器人價格競爭（中國廠商）與份額流失", "是（份額與價格年變化）", "情境 C 與 Sens", "協作機器人本體營收、毛利率"),
             ("再融資與稀釋：情境 B 的五年現金缺口超過現有淨現金；2026 第 2 季已新增 500 億韓元長期借款", "部分（收支關卡、稀釋量級列）", "未建融資模組；借款條件未找到", "有償增資、可轉債、借款公告；季末現金"),
             ("集團重組：2024 年曾提出與斗山 Bobcat 的合併／換股方案（後撤回），再度提出時股權價值依換股比例決定", "否", "無可量化資料", "集團公告、金融監督院申報"),
             ("非控制權益與 ONExia 其餘股權買權", "否", "金額未取得；以收購價推算約 41 億韓元，相對市值極小", "事業報告的非控制權益與買權條款"),
             ("政府研發補助的入帳方式（約 681 億韓元，多年期）可能使營業費用低於模型", "否", "入帳方式與年度分配未取得", "季報政府補助與研發費用")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 60

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SA_IS, SA_Q, SA_BS, SA_CF, SA_ST, SA_FC, CEO, ZD, DD, GE, QT, AD, HI, SBS, CSV, LINE_I + "「下游取數」頁",
                            RBR + "（同業 Rainbow Robotics 的股數、淨現金與情境 B FY2027 營收）", UBT + "（同業優必選的股數、淨現金與情境 B FY2027 營收）", TMN + "（同業達明機器人的股數、金融資產與情境 B FY2027 營收）",
                            "未讀取：金融監督院電子公告（DART）與 KIND 的事業報告、分期報告原文；公司 IR 簡報；500 億韓元長期借款的公告"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字）----------------
    RD["A1"] = f"Doosan Robotics（454910.KS）個股模型 {VER}｜build_id {{BID}}"
    RD["A2"] = '="資料截止日 2026-11-29（2026 第 3 季分期報告書與資料商；2026-09-30 資產負債表）；成品日 2026-12-31；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 韓元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Doosan Robotics 的股價由「從協作機器人手臂製造商轉成北美自動化解決方案商」能否讓毛利追上每年七百億韓元以上的營業費用決定——自動化解決方案（產線末端包裝與碼垛、機台上下料；含 ONExia）營收以成長路徑建模；協作機器人本體營收隨全球協作裝機（線模型）並乘份額與價格變化；人形機器人（公司目標 2031 年商用化）在模型期間內不計營收"
    RD["A4"] = (f'="在自動化解決方案營收 FY2027 年增情境 B "&TEXT(sol_g27_B,"0%")&"、之後每年 "&TEXT(sol_gl_B,"0%")&"，協作機器人本體隨全球協作裝機成長（份額與價格年變化 "&TEXT(darm_B,"+0%;-0%;0%")&"），合併毛利率由 "&TEXT(gm_fy26,"0.0%")&" 收斂到 "&TEXT(gm_lt_B,"0%")&"、固定營業費用年增 "&TEXT(gop_B,"0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 韓元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、同業 EV／營收法 "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億韓元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 韓元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：單季營業損失收斂到 50 億韓元以內且毛利率連兩季超過 35%；ONExia 在手訂單回升到 3,000 萬美元以上且北美營收連兩季年增超過五成；協作機器人本體營收年增連兩季高於全球協作裝機年增 10 個百分點以上；公司公告人形或代理式機器人作業系統的具名量產訂單；市場持續以韓國機器人股的現行倍數評價（同業倍數取法改變即翻轉評等，見 Sens）"
    RD["A7"] = "範圍：本模型讀線 2a 工業機器人線模型（全球協作機器人裝機）；不讀線 2b 人形（公司人形目標 2031 年商用化，模型期間內不計營收）、不讀 Siliconomics／Tokenomics／Wattonomics（算力線），自用 AI 讀法、對帳中旗標不適用。未建：融資模組、分部毛利率（未揭露）、地區別模型、季度分部頁、出貨台數與單價（未找到）。實體 AI 分部占營收與占估值皆為全部（純機器人公司）。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="證據邊界：現價 EV 為情境 B FY2027 營收的 "&TEXT(Val!B{r_pxs},"#,##0.0")&" 倍（同業中位數 "&TEXT(ms_all,"0.0")&" 倍、韓國同業 Rainbow Robotics "&TEXT(ms_kr,"0.0")&" 倍；以賣方共識營收計為 "&TEXT(ev_self,"0.0")&" 倍）。以同業中位數倍數支持現價需要 FY2027 營收 "&TEXT(Val!B{r_need},"#,##0")&" 十億韓元；模型情境 B "&TEXT(Val!B{r_b27},"#,##0.0")&"、情境 A "&TEXT(Val!B{r_a27},"#,##0.0")&"、賣方共識 "&TEXT(cons_rev27,"#,##0.0")&"。情境 B 的營業利益："&Val!B{r_be}&"；情境 A："&Val!B{r_bea}&"。FY2027 起的分部成長、毛利率、費用路徑都是假設（已揭露的只有到 2026 第 3 季的營收、損益與上半年的方案占比），目標價點值不可靠；可靠的是方向——"&Val!B{r_half}&"，但評等取決於同業倍數的取法（改用韓國機器人股現行倍數時結果相反，見 Sens）。"')
    for i in range(1, 9): RD.cell(i, 1).alignment = Alignment(wrap_text=True)
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return dict(VR=VR, PR=PR, DR=DR, KR=KR, LAST_IN=LAST_IN, MAP=MAP, HROW=HROW, RE=dict(cb=RE_CB, pu=RE_PU, note=RE_NOTE, scope=RE_SCOPE))


# ---------------- 重算與讀值 ----------------
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for k in range(0, len(paths), 10):
        chunk = paths[k:k + 10]
        for attempt in (1, 2):
            try:
                subprocess.run(LO + ["--outdir", outdir] + chunk, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_dsr_profile"]); print("soffice 逾時，重試", attempt, flush=True)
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


def gate_check(path, meta):
    """第四批補充 7：收支關卡三個情境的公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    import re
    wf = openpyxl.load_workbook(path)["Val"]; wv = openpyxl.load_workbook(path, data_only=True); V, P = wv["Val"], wv["PL"]
    r = meta["VR"]["gate"]; out = []; ok = True
    for j, s in enumerate(SC):
        f = wf.cell(r, 2 + j).value; v = V.cell(r, 2 + j).value
        tot = sum(P[f"{c}{meta['PR'][s]['fcfad']}"].value for c in "FGHIJ")
        good = bool(re.fullmatch(r"=SUM\(PL!F\d+:J\d+\)", f or "")) and abs(v - tot) < 1e-6
        ok &= good; out.append(f"情境 {s} {f}＝{v:.3f}（PL 五格相加 {tot:.3f}）")
    return ok, "；".join(out)


def main():
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True); os.makedirs(TMP)
    base_raw = os.path.join(TMP, "base.xlsx"); meta = build(base_raw)
    recalc([base_raw], os.path.join(TMP, "base_rc")); base_rc = os.path.join(TMP, "base_rc", "base.xlsx")
    base = read_vals(base_rc, meta); print("基準：", base, flush=True)
    iv = in_values(base_rc, meta["LAST_IN"]); ivE = {k: v[1] for k, v in iv.items()}
    fp = openpyxl.load_workbook(base_rc, data_only=True)["Sens"]["D5"].value
    if "--base-only" in sys.argv:
        wbb = openpyxl.load_workbook(base_rc, data_only=True); P = wbb["PL"]; V = wbb["Val"]; Dd = wbb["DCF"]
        for s in SC:
            R = meta["PR"][s]
            for k in ("arm", "sol", "rev", "gm", "opx", "op", "ni", "da", "cx", "dwc", "fcff"):
                print(s, k, [round(P[f"{COL[y]}{R[k]}"].value, 3) if isinstance(P[f"{COL[y]}{R[k]}"].value, (int, float)) else P[f"{COL[y]}{R[k]}"].value for y in YRS])
            print(s, "DCF 股權價值", Dd[f"B{meta['DR'][s]['eq']}"].value, "EV", Dd[f"B{meta['DR'][s]['ev']}"].value)
        for r in range(1, V.max_row + 1):
            if V.cell(r, 1).value: print(V.cell(r, 1).value[:40], [V.cell(r, c).value for c in range(2, 6)])
        print({k: ivE[k] for k in ("evs_277810", "evs_9880", "evs_2432", "evs_4585", "ms_all", "ms_exkr", "ms_cobot", "beta", "ev_self")}, Dd["B7"].value, Dd["B3"].value)
        return
    if "--post" in sys.argv:   # 只重跑展示層、核對與 README（沿用 sens.json 與現有成品）
        sens = json.load(open(os.path.join(HERE, "sens.json"))); revs = sens["revs"]
        meta = build(os.path.join(TMP, "meta.xlsx"), {}, sens, revs); errs = []
        return post(meta, sens, errs)
    specs = []
    for k, (lo, e, hi, lab) in iv.items():
        if "只作對照，不進模型" in (lab or ""): continue
        for side, val in (("敏感度低", lo), ("敏感度高", hi)):
            if isinstance(val, (int, float)) and isinstance(e, (int, float)) and abs(val - e) > 1e-12:
                specs.append(dict(drv=f"{lab}（{side}）", set=f"{k}＝{val:.4g}（基準 {e:.4g}）", key=k, val=val, ov={k: val}))
    for k, _ in FAMS:
        for s in ("A", "C"):
            specs.append(dict(drv=f"情境 B 的「{iv[k + '_B'][3].split('：', 1)[1]}」改為情境 {s} 值", set=f"{k}_B＝{ivE[k + '_' + s]:.4g}", key=f"{k}_B", val=ivE[k + "_" + s], ov={f"{k}_B": ivE[k + "_" + s]}))
    specs.append(dict(drv="同業倍數只用韓國同業（Rainbow Robotics；兩家互為同業，循環參照）", set=f"ms_all＝{ivE['ms_kr']:.4g}", key="ms_all", val=ivE["ms_kr"], ov={"ms_all": ivE["ms_kr"]}))
    specs.append(dict(drv="同業倍數只用非韓國同業（優必選、越疆、達明）中位數", set=f"ms_all＝{ivE['ms_exkr']:.4g}", key="ms_all", val=ivE["ms_exkr"], ov={"ms_all": ivE["ms_exkr"]}))
    specs.append(dict(drv="同業倍數只用協作純同業（越疆、達明）平均", set=f"ms_all＝{ivE['ms_cobot']:.4g}", key="ms_all", val=ivE["ms_cobot"], ov={"ms_all": ivE["ms_cobot"]}))
    specs.append(dict(drv="同業倍數改用本公司現行 EV ÷ 賣方共識 FY2027 營收（等於假設倍數不變）", set=f"ms_all＝{ivE['ev_self']:.4g}", key="ms_all", val=ivE["ev_self"], ov={"ms_all": ivE["ev_self"]}))
    specs.append(dict(drv="相對倍數係數＝1（基準即為 1）", set="rel_k＝1", key="rel_k", val=1.0, ov={"rel_k": 1.0}))
    specs.append(dict(drv="質押定存 515 億韓元也自現金剔除（與已扣的借款重複，偏嚴讀法）", set=f"sti_v＝{ivE['sti_v'] - 51.5:.4g}", key="sti_v", val=ivE["sti_v"] - 51.5, ov={"sti_v": ivE["sti_v"] - 51.5}))
    specs.append(dict(drv="情境 B 全面改用情境 A 的成長、毛利率與費用假設", set="情境 B 的分部成長、毛利率、費用列全改為情境 A 值", key=" ".join(f"{k}_B" for k, _ in FAMS), val=None,
                      ov={f"{k}_B": ivE[f"{k}_A"] for k, _ in FAMS}))
    for s in SC:
        specs.append(dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}", val=None, ov={f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
    res = run_cases([s["ov"] for s in specs], "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rt=r["rt"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:10.0f} {r['tp'] / base['tp'] - 1:+.1%} {r['rt']}", flush=True)
    # 反解：格點掃描（整本重算）＋線性內插
    up0 = base["up"]
    tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None)
    revs = []
    GRID = {"sol_gl_B": ([ivE["sol_gl_B"], 0.4, 0.6, 0.8, 1.0, 1.3, 1.6, 2.0], "情境 B 自動化解決方案營收年增（FY2028 起，連續五年；FY2027 年增不動；情境 A／C 不動）", "{:.0%}"),
            "gm_lt_B": ([ivE["gm_lt_B"], 0.45, 0.55, 0.65, 0.75, 0.85, 0.95], "情境 B 合併毛利率（FY2030 起；情境 A／C 不動）", "{:.0%}"),
            "ms_all": ([ivE["ms_all"], 10, 20, 35, 50, 70, 100, 150], "同業 EV／營收倍數（三情境同動；只影響 Comparable）", "{:.1f}")}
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
            print("反解", key, lab, x, [round(u, 3) for u in ups], flush=True)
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
    seg_src = GE + "（金額＝占比 × 營收，Derived；協作機器人本體為殘差）"
    json.dump(dict(company="Doosan Robotics", ticker="454910.KS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=round(Hs[f"D{HROW[k]}"].value, 4), unit="₩B（十億韓元）", source=seg_src)
                                      for n, l, k in (("協作機器人本體", "協作機器人本體 營收", "arm"), ("自動化解決方案", "自動化解決方案 營收", "sol"))],
                   sublines=[], check_labels=["檢查：分部合計 − 合併營收"],
                   note="公司為單一營運部門（機器人）；本模型以公司與媒體固定使用的兩個業務類別（協作機器人本體、自動化解決方案〔EOL、CMI；含 ONExia〕）為營收分部。FY2025 與 2026 上半年的金額＝媒體轉述的方案占比 × 營收，協作機器人本體為殘差，故合計必等於營收；FY2023、FY2024 的拆分與 2026 第 3 季的占比未取得（PL 頁該兩年只有合併營收；第 3 季占比為 Assumed）。事業報告的產品別營收表本輪未讀取。Hist 頁另有 FY2025、H1'26 分部合計 − 營收核對列（皆為 0）。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    nn, bad = scan_names(OUT)
    name_scan = f"具名儲存格 {nn} 個；命中位址樣式或 R／C 接數字開頭 {len(bad)} 個" + (f"：{bad}" if bad else "")
    print(name_scan)
    gok, gtxt = gate_check(OUT, meta); print("收支關卡公式檢查：", gok, gtxt)
    HTML = OUT[:-5] + ".html"
    for cmd in (["physical_ai/doosan_robotics/gen_html_json.py"], ["tools/company_html/build_company_html.py", HERE]):
        subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, check=True)
    rc = 1 if (errs or bad or not gok) else 0
    checks = [("錯誤值掃描（建置腳本）", f"錯誤值 {len(errs)} 格", 0 if not errs else 1), ("具名儲存格命名掃描（建置腳本；第四批補充第 3 點）", name_scan, 0 if not bad else 1),
              ("收支關卡跨頁範圍公式檢查（建置腳本；第四批補充 7）", gtxt, 0 if gok else 1)]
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
    import write_readme_dsr
    write_readme_dsr.write(OUT, meta, sens, checks)
    sys.exit(rc)


if __name__ == "__main__":
    sys.path.insert(0, HERE)
    main()
