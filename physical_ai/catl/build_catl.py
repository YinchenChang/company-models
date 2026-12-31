# 寧德時代 CATL（300750.SZ）個股模型 v0.3 — AI實體應用 Project（線 6 共用零組件：電池；另讀線 4 人形、線 1 Robotaxi）
# 用法：python3 physical_ai/catl/build_catl.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json、html.json 與 HTML，並跑核對
#       python3 physical_ai/catl/build_catl.py --finish   → 沿用既有 sens.json，只重建成品與展示層
#       python3 physical_ai/catl/build_catl.py --probe    → 只建一本並重算，印出主要數值
# 會計年度＝曆年（12 月決算，中國企業會計準則合併報表）。金額：十億人民幣；股數：百萬股；EPS 與股價：人民幣。
# 官方分部（年報「按產品」營收）：動力電池系統、儲能電池系統、電池材料及回收、電池礦產資源、其他業務。
# 實體 AI（人形機器人電池、Robotaxi 電池）占營收極小：照建整家模型（第五批補充第 3 節）。
# 範本：physical_ai/samsung_sdi/（第五批補充第 5 節「電池」）。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics, re, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.4"
DATE = "20261231"
NAME = f"{DATE}_寧德時代個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
AR25 = "公司 2025 年度業績公告（港交所，2026-03-10；合併利潤表、按產品營收與毛利率、資產負債表、現金流量表附註、股利方案）https://iis.aastocks.com/20260310/12046288-0.PDF"
AR24 = "公司 2024 年年度報告（深交所，2025-03-15；含 2023 年重編比較數、折舊攤銷、按產品營收）https://static.cninfo.com.cn/finalpage/2025-03-15/1222806982.PDF"
R126 = "公司 2026 年半年度報告（深交所，2026-07-28）https://static.cninfo.com.cn/finalpage/2026-07-28/1225444326.PDF"
Q326 = "公司 2026 年第三季度報告（深交所，2026-10-21；未經審計）https://static.cninfo.com.cn/finalpage/2026-10-21/1225613175.PDF"
FN25 = "財華社〔2026-03-10〕2025 年業績摘要（第四季營收、毛利率）https://www.finet.hk/newscenter/print_content/69afc2922308292d8c36350a"
H126 = "騰訊新聞〔2026-07-27〕2026 年半年報摘要（按產品營收、年增、毛利率；中期股利；回購方案；市場共識 2026 淨利）https://news.qq.com/rain/a/20260727A07VEU00"
SAQ = "stockanalysis.com 寧德時代季度損益（資料商；最新一季 2026-06-30）https://stockanalysis.com/quote/she/300750/financials/?p=quarterly"
SAA = "stockanalysis.com 寧德時代年度損益（資料商；每股股利 FY2023、FY2024）https://stockanalysis.com/quote/she/300750/financials/"
MSC = "MarketScreener 寧德時代估值頁（資料商彙整賣方預估；參考價 2026-12-01 220.00 人民幣；營收、EBITDA、淨利、EPS 2026–2028）https://www.marketscreener.com/quote/stock/CATL-CONTEMPORARY-AMPEREX-44486738/valuation/"
PCA = "stockanalysis.com 寧德時代統計頁（頁面 2026-10-23；β 0.47；本模型沿用 physical_ai/samsung_sdi 模型所引值，本輪未重新讀取）https://stockanalysis.com/quote/she/300750/statistics/"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
CNRF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與本專案其他中國模型同一取值，跨模型一致；逾期：與股價基準日相差逾 2 個交易日）"
DAMO = "Damodaran Country Risk Premium（2026-01）：China 0.91%（與本專案其他中國模型同值）"
TAXN = "東方財富〔2026-10-21〕第三季報與電池消費稅（財政部等 2026 年第 20 號公告：2026-09-01 起 2%、2027-09-01 起 4%；第三季稅金及附加 22.14 億元，上年同期 5.97 億元；第三季毛利率 20.69%、第二季 23.15%）https://finance.eastmoney.com/a/202610213902123675.html"
IRQ3 = "東方財富〔2026-10-22〕第三季業績說明會（單位盈利下降來自產品結構與稅制；電池出口退稅率 2026-04-01 起由 9% 降為 6%、2027-01-01 起取消；正與客戶溝通共同分擔；第三季動力與儲能銷量逾 260GWh、儲能約四分之一）https://finance.eastmoney.com/a/202610223904302651.html"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
L6 = "physical_ai/lines/components/dist/20261226_共用零組件單位經濟_v0.3.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261226_人形機器人單位經濟_v0.5.xlsx"
L1 = "physical_ai/lines/robotaxi/dist/20261226_Robotaxi單位經濟_v0.3.xlsx"


# ---------------- 線變數（建置時讀線模型成品，照取） ----------------
def _dl(path):
    ws = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)["下游取數"]
    row = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)}
    return ws, row
_w4, _r4 = _dl(L4)
SHIP = {y: dict(r=_r4[f"SHIP_{y}"], C=_w4.cell(_r4[f"SHIP_{y}"], 3).value, B=_w4.cell(_r4[f"SHIP_{y}"], 4).value, A=_w4.cell(_r4[f"SHIP_{y}"], 5).value) for y in range(2026, 2033)}
QK = tuple([_r4["Q_BATTERY_KWH"]] + [_w4.cell(_r4["Q_BATTERY_KWH"], c).value for c in (3, 4, 5)])
PK = tuple([_r4["P_BATTERY_KWH"]] + [_w4.cell(_r4["P_BATTERY_KWH"], c).value for c in (3, 4, 5)])
_w1, _r1 = _dl(L1)
RTV = {y: dict(r=_r1[f"RT_VEH_ADDS_{y}"], C=_w1.cell(_r1[f"RT_VEH_ADDS_{y}"], 3).value, B=_w1.cell(_r1[f"RT_VEH_ADDS_{y}"], 4).value, A=_w1.cell(_r1[f"RT_VEH_ADDS_{y}"], 5).value) for y in (2027, 2030, 2035)}
SCOL = {"A": "E", "B": "D", "C": "C"}   # 線模型下游取數：C＝低、D＝基準、E＝高

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEGS = [("pw", "動力電池系統"), ("es", "儲能電池系統"), ("mt", "電池材料及回收"), ("mo", "電池礦產資源與其他業務")]
SEGN = dict(SEGS)
sec("A. 2026 年實績與基期（十億人民幣；中國企業會計準則）")
inp("act_h1_pw", "營收 2026 上半年：動力電池系統", "十億人民幣", None, 192.125, None, "Verified", H126, "公司半年報按產品營收 1,921.25 億元（年增 46.02%）；已與公司半年報原文核對")
inp("act_h1_es", "營收 2026 上半年：儲能電池系統", "十億人民幣", None, 53.261, None, "Verified", H126, "532.61 億元（年增 87.54%）")
inp("act_h1_mt", "營收 2026 上半年：電池材料、回收及礦產資源（半年報合併為一列）", "十億人民幣", None, 18.811, None, "Verified", R126, "188.11 億元（年增 67.23%）。半年報把礦產資源併入本列，年報則分開；下半年基期以年報的材料及回收列推得，所以材料與礦產之間的拆分有偏，合計營收不受影響")
inp("act_h1_rev", "營收 2026 上半年：合併", "十億人民幣", None, 276.917, None, "Verified", H126, "2,769.17 億元（年增 54.80%）")
inp("act_h1_mo", "營收 2026 上半年：其他業務（＝合併 − 上列三項；礦產資源已在上列）", "十億人民幣", None, "=act_h1_rev-act_h1_pw-act_h1_es-act_h1_mt", None, "Derived", H126, "以差額推得；下半年起本列對應年報的礦產資源與其他業務合計")
inp("h2b_pw", "營收 2025 下半年（基期）：動力電池系統＝FY2025 − 2025 上半年（2026 上半年 ÷（1＋年增率））", "十億人民幣", None, "=316.506369-192.125/1.4602", None, "Derived", AR25 + "；" + H126, "2025 上半年由 2026 上半年與年增率回推")
inp("h2b_es", "營收 2025 下半年（基期）：儲能電池系統", "十億人民幣", None, "=62.43982-53.261/1.8754", None, "Derived", AR25 + "；" + H126, "同上")
inp("h2b_mt", "營收 2025 下半年（基期）：電池材料及回收", "十億人民幣", None, "=21.860936-18.811/1.6723", None, "Derived", AR25 + "；" + H126, "同上")
inp("h2b_mo", "營收 2025 下半年（基期）：電池礦產資源與其他業務", "十億人民幣", None, "=(5.978096+16.916612)-(276.917/1.548-192.125/1.4602-53.261/1.8754-18.811/1.6723)", None, "Derived", AR25 + "；" + H126, "2025 上半年合併 ＝ 2,769.17 ÷ 1.548；減去三項回推值")
inp("mn_sh", "電池礦產資源占「礦產資源與其他業務」比重（FY2026 起拆分用）", "%", None, "=5.978096/(5.978096+16.916612)", None, "Derived", AR25, "FY2025 實績比重；只決定兩個官方分部之間的拆分，合計不受影響")
inp("act_9m_rev", "營收 2026 前三季（合併）", "十億人民幣", None, 442.137424, None, "Verified", Q326, "")
inp("act_q3_rev", "營收 2026 年第三季（只作對照）", "十億人民幣", None, 165.220844, None, "Verified", Q326, "年增 58.58%")
inp("q4b_rev", "營收 2025 年第四季（＝FY2025 − 2025 前三季；只作對照）", "十億人民幣", None, "=423.701834-283.071987", None, "Derived", AR25 + "；" + Q326, "")
inp("act_9m_gp", "毛利 2026 前三季（營收 − 營業成本）", "十億人民幣", None, "=442.137424-341.695013", None, "Derived", Q326, "毛利率 22.7%")
inp("act_9m_op", "營業利益（核心）2026 前三季＝利潤總額 − 財務收支淨額 − 投資收益 − 公允價值變動 − 營業外收支淨額", "十億人民幣", None,
    "=81.028004-1.446905-9.065705-2.489533-(0.274749-0.179805)", None, "Derived", Q326, "財務費用 −14.47 億元（淨收入）、投資收益 90.66 億元、公允價值變動 24.90 億元、營業外收入 2.75 億、支出 1.80 億元")
inp("act_9m_nonop", "業外收支淨額 2026 前三季", "十億人民幣", None, "=1.446905+9.065705+2.489533+(0.274749-0.179805)", None, "Derived", Q326, "")
inp("act_9m_pbt", "稅前利益（利潤總額）2026 前三季", "十億人民幣", None, 81.028004, None, "Verified", Q326, "")
inp("act_9m_tax", "所得稅 2026 前三季", "十億人民幣", None, 11.529551, None, "Verified", Q326, "")
inp("act_9m_nci", "非控制權益損益 2026 前三季", "十億人民幣", None, 4.968389, None, "Verified", Q326, "")
inp("act_9m_ni", "歸屬母公司淨利 2026 前三季", "十億人民幣", None, 64.530063, None, "Verified", Q326, "年增 31.60%；第三季 212.46 億元（年增 14.54%）")

sec("B. 命題模組一：官方分部各自成長（2026 下半年年增、FY2027、FY2028–32 三段；情境 A／B／C；人民幣口徑）")
GRO = {
 "gh2": ("2026 下半年（對 2025 下半年）", {
     "pw": (0.40, 0.30, 0.20, "2026 上半年年增 46.0%；第三季合併營收年增 58.6%；2025 年第四季基期高（年增 36.6%，" + FN25 + "）"),
     "es": (0.90, 0.70, 0.50, "2026 上半年年增 87.5%（" + H126 + "）；公司稱不參與儲能價格內卷、看好下半年及明年需求（Interested-party）"),
     "mt": (0.60, 0.40, 0.20, "2026 上半年年增 67.2%；隨鋰價波動"),
     "mo": (0.30, 0.20, 0.10, "2026 上半年礦產資源與其他業務合計年增約 66%（Derived）；FY2025 其他業務年減 3%")}),
 "gnx": ("FY2027", {
     "pw": (0.28, 0.18, 0.08, "FY2025 銷量年增 41.9%、營收年增 25.1%（單價下降）；資料商共識 FY2027 合併營收年增 19.6%（" + MSC + "，Interested-party）"),
     "es": (0.55, 0.35, 0.15, "FY2025 儲能銷量年增 29.1%、營收年增 9.0%；2026 上半年營收年增 87.5%；資料中心與電網儲能需求"),
     "mt": (0.30, 0.15, 0.00, "鋰價與回收量；無公司量化指引"),
     "mo": (0.15, 0.08, 0.00, "無公司量化指引")}),
 "glt": ("FY2028–FY2032 每年", {
     "pw": (0.15, 0.10, 0.03, "在建工程 330 億元對應約 764 GWh 規劃產能（" + H126 + "）；全球電動車滲透率上升但單價下行"),
     "es": (0.28, 0.18, 0.06, "儲能為成長最快的分部；價格競爭激烈"),
     "mt": (0.15, 0.08, 0.00, "FY2023 336 億 → FY2025 219 億元，成長並非單向"),
     "mo": (0.10, 0.05, 0.00, "無公司量化指引")}),
}
for fam, (yl, d) in GRO.items():
    for k, n in SEGS:
        a, b, c, note = d[k]
        for s, v in zip(SC, (a, b, c)):
            inp(f"{fam}_{k}_{s}", f"情境 {s}：{n}營收年增 {yl}", "%/年", c if s == "B" else None, v, a if s == "B" else None, "Assumed",
                note, "情境 B 的敏感度低／高＝情境 C／A 值；無公司量化指引" if s == "B" else "A／C 以 B 上下設定")
for s, v in zip(SC, (0.222, 0.207, 0.192)):
    inp(f"q4gm_{s}", f"情境 {s}：2026 年第四季毛利率", "%", 0.192 if s == "B" else None, v, 0.222 if s == "B" else None, "Assumed",
        "取公司第三季實績 20.69%（" + TAXN + "）；第二季 23.15%；2025 年第四季 28.2%（" + FN25 + "）", "情境 B 的敏感度低／高＝情境 C／A 值")
inp("q4ox", "2026 年第四季營業費用淨額 ÷ 營收", "%", 0.07, 0.08, 0.095, "Derived", "2026 前三季（毛利 − 核心營業利益）÷ 營收 ＝ 7.4%；FY2025 9.1%（Derived）", "")
inp("tail_ev", "尾端事件：海外關稅、儲能價格戰或主要客戶流失，動力與儲能既有營收自 FY2027 起一次性變動", "%", -0.15, 0.0, None, "Assumed",
    "海外營收 2026 上半年 871 億元（占 31%，" + H126 + "）；客戶集中度未找到", "基準 0；低案 −15% 只作尾端敏感度（個股模型原則第 10 節第 19 條）")

sec("C. 命題模組二：實體 AI 電池（動力電池系統之下的命題子列）")
for y in range(2026, 2033):
    for s in SC:
        inp(f"ship_fy{str(y)[2:]}_{s}", f"情境 {s}：全球人形出貨 {y}（線 4）", "台", None, SHIP[y][s], None, "Derived",
            f"{L4} 下游取數!{SCOL[s]}{SHIP[y]['r']}（SHIP_{y}；A＝高、B＝基準、C＝低）", "照取線 4；口徑為全球、含小型機")
inp("hum_kwh", "每台人形電池容量（線 4，全尺寸）", "kWh/台", QK[1], QK[2], QK[3], "Derived", f"{L4} 下游取數!C{QK[0]}:E{QK[0]}（Q_BATTERY_KWH）", "照取線 4 低／基準／高；全尺寸口徑乘上含小型機的出貨量，子列偏高估（上限口徑）")
inp("hum_usd", "人形電池包每 kWh 價格（線 4）", "美元/kWh", PK[1], PK[2], PK[3], "Derived", f"{L4} 下游取數!C{PK[0]}:E{PK[0]}（P_BATTERY_KWH）", "照取線 4")
for s, v, lo, hi in (("A", 0.40, None, None), ("B", 0.25, 0.10, 0.40), ("C", 0.10, None, None)):
    inp(f"shr_hum_{s}", f"情境 {s}：寧德時代在人形機器人電池的份額", "%", lo, v, hi, "Assumed",
        "公司未揭露人形機器人電池業務（年報、三季報、半年報摘要均未提及）；全球電動車電池使用量份額 2026 年 1–5 月 40.2%（SNE Research，轉引自 physical_ai/map/profiles/300750.md，Analogy）", "份額未找到：區間 10–40% 無獨立證據；子列規模極小，結論不靠它")
inp("ramp_fy27", "人形子列爬坡：FY2027 占穩態比例（線性升到 FY2030＝100%）", "%", 0.0, 0.25, 0.5, "Assumed", "比照 physical_ai/samsung_sdi 爬坡設定", "FY2026 以前已含在既有營收內，子列自 FY2027 起算")
for y in (2027, 2030, 2035):
    for s in SC:
        inp(f"rt_fy{str(y)[2:]}_{s}", f"情境 {s}：美國 Robotaxi 年新增車輛 {y}（線 1）", "台", None, RTV[y][s], None, "Derived",
            f"{L1} 下游取數!{SCOL[s]}{RTV[y]['r']}（RT_VEH_ADDS_{y}；A＝高、B＝基準、C＝低）", "照取線 1；只含美國（線 1 範圍），中國 Robotaxi 車隊不在線模型內；中間年度以幾何內插")
inp("rt_kwh", "每台 Robotaxi 電池容量", "kWh/台", 60.0, 75.0, 100.0, "Assumed", "線 1 沒有每車電池容量列；以純電休旅與轎車常見容量設定（未逐一查證）", "")
inp("rt_usd", "Robotaxi 電池包每 kWh 價格", "美元/kWh", 70.0, 100.0, 130.0, "Assumed", "線 1 沒有電池價格列；以電動車電池包價格區間設定（未逐一查證）", "")
for s, v, lo, hi in (("A", 0.30, None, None), ("B", 0.15, 0.05, 0.30), ("C", 0.05, None, None)):
    inp(f"shr_rt_{s}", f"情境 {s}：寧德時代在美國 Robotaxi 電池的份額", "%", lo, v, hi, "Assumed", "未找到各營運商車輛的電池供應商資料；美國對中國電池有關稅與政策限制", "區間 5–30% 無獨立證據")
inp("fx_usd", "人民幣兌美元（子列換算用；每週換價）", "CNY/US$", 6.3, 6.6665, 7.2, "Verified", YCL + "：CNY=X 2026-11-20 收盤 6.6665", "低／高為 Assumed；只用於命題子列換算")

sec("D. 損益表結構：分部營收 × 分部毛利率 → 毛利 − 營業費用淨額 → 營業利益（核心）")
GMF = {
 "gmn": ("FY2027（FY2028 取本列與長期值平均）", {
     "pw": (0.21, 0.19, 0.17, "基準＝2026 上半年實績 20.63% 與第三季推算值 17.4% 的中點；第三季推算＝上半年減合併毛利率降幅 3.2 個百分點（公司未揭露第三季分部毛利率；Derived）。FY2024 23.94%、FY2025 23.84%（" + AR25 + "；" + H126 + "；" + TAXN + "）"),
     "es": (0.25, 0.22, 0.18, "2026 上半年實績 23.96% 與第三季推算值 20.7% 的中點 22.3%；FY2024 26.84%、FY2025 26.71%"),
     "mt": (0.25, 0.20, 0.12, "FY2024 10.51%、FY2025 27.27%、2026 上半年 27.04%（隨鋰價大幅波動）"),
     "mo": (0.55, 0.45, 0.30, "FY2024 約 42%、FY2025 約 58%（礦產資源 11.25% 與其他業務的合計；其他業務毛利率公司未列，以合併毛利減各分部推得，Derived）")}),
 "gml": ("FY2029 起", {
     "pw": (0.22, 0.19, 0.155, "基準維持 FY2027 水準（不假設回升）；高＝回到 2026 上半年以上，低＝再降 3.5 個百分點"),
     "es": (0.25, 0.21, 0.16, "儲能價格競爭；海外毛利率較高（2026 上半年海外 29.97%、國內 21.16%）"),
     "mt": (0.22, 0.15, 0.08, "長期取 FY2024–26 區間中段"),
     "mo": (0.55, 0.45, 0.30, "同上")}),
}
for fam, (yl, d) in GMF.items():
    for k, n in SEGS:
        a, b, c, note = d[k]
        for s, v in zip(SC, (a, b, c)):
            inp(f"{fam}_{k}_{s}", f"情境 {s}：{n}毛利率 {yl}", "%", c if s == "B" else None, v, a if s == "B" else None, "Assumed", note,
                "情境 B 的敏感度低／高＝情境 C／A 值" if s == "B" else "")
inp("opex_r", "營業費用淨額 ÷ 營收 FY2027 起（不含電池消費稅，消費稅見 H 節；稅金及附加＋銷售＋管理＋研發 − 其他收益＋減值損失 − 處置利益）", "%", 0.07, 0.075, 0.09, "Derived",
    "FY2023 7.9%（公允價值變動與營業外收支併入）、FY2024 9.2%、FY2025 9.1%、2026 前三季 7.4%（Derived，" + AR25 + "；" + Q326 + "）", "研發 FY2025 221.5 億元（營收 5.2%）")
inp("nonop_q4", "2026 年第四季業外收支淨額（財務收支、投資收益、公允價值變動）", "十億人民幣", 2.0, 4.0, 6.0, "Assumed", "2026 前三季 13.1（季平均 4.4，Derived）", "")
inp("nonop_run", "業外收支淨額 FY2027 起（每年）", "十億人民幣", 8.0, 15.0, 20.0, "Assumed",
    "FY2024 7.9、FY2025 16.9、2026 前三季 13.1（Derived）；利息收入 FY2025 105.9 億元、利息費用 27.3 億元", "淨現金與長期股權投資的收益；DCF 不用本列（另以淨現金與投資帳面值計入股權價值）")
inp("tax_w", "有效稅率", "%", 0.13, 0.15, 0.18, "Derived", "FY2023 13.3%、FY2024 14.5%、FY2025 14.2%、2026 前三季 14.2%（所得稅 ÷ 利潤總額，Derived）", "高新技術企業 15% 優惠稅率；海外子公司稅率不同")
inp("nci_k", "非控制權益損益 ÷ 稅後淨利（2026 年第四季起）", "%", 0.05, 0.07, 0.09, "Derived", "FY2024 6.0%、FY2025 6.0%、2026 前三季 7.1%（Derived）", "")

sec("E. 現金流與股東回饋")
inp("da_fy26", "折舊攤銷 FY2026", "十億人民幣", 26.0, 28.0, 30.0, "Assumed", "FY2025 25.17（固定資產折舊 243.2 億＋使用權資產 3.4 億＋無形資產攤銷 5.1 億，" + AR25 + "）；2026 年中在建工程 330 億元陸續轉固（" + H126 + "）", "三季報未列折舊")
inp("capex_fy26", "資本支出 FY2026（購建固定資產、無形資產和其他長期資產支付的現金）", "十億人民幣", 54.0, 58.0, 66.0, "Assumed", "2026 前三季 42.17（" + Q326 + "）；FY2025 42.34、FY2024 31.18（" + AR25 + "）", "第四季以前三季季平均估；公司未給全年金額")
inp("dwc_fy26", "營運資金增加 FY2026", "十億人民幣", 10.0, 25.0, 35.0, "Assumed", "2026 前三季營業現金流 61.6，低於淨利 69.5 加折舊（推估約 20），顯示營運資金增加約 30（Derived，" + Q326 + "）；FY2025 營運資金減少 33.2", "")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.042, 0.05, 0.06, "Derived", "FY2023 5.4%、FY2024 6.4%、FY2025 5.9%、FY2026（模型）約 4.6%（Derived）", "在建工程轉固使折舊上升")
inp("cx_near", "資本支出 ÷ 營收 FY2027–FY2028", "%", 0.07, 0.09, 0.11, "Assumed", "FY2024 8.6%、FY2025 10.0%、FY2026（模型）約 9.4%（Derived）；在建產能約 764 GWh（" + H126 + "）", "")
inp("cx_long", "資本支出 ÷ 營收 FY2029 起", "%", 0.055, 0.07, 0.085, "Assumed", "成長放緩後略高於折舊率設定", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起）", "%", -0.15, 0.0, 0.15, "Assumed", "FY2024 營運資金減少 15.2（營收減少）、FY2025 減少 33.2（營收增加 61.7，比率 −54%）、2026 前三季增加約 30（Derived，現金流量表附註）", "應付帳款占比高，方向不穩定；基準 0")
inp("div_fy26", "FY2026 發放股利（2025 年末期股利 315.32 億元＋2026 年中期股利 64.93 億元）", "十億人民幣", None, "=31.532+6.493", None, "Derived", AR25 + "（末期股利總額 315.32 億元）；" + H126, "")
inp("payout", "股利支付率（占前一年歸屬母公司淨利；FY2027 起）", "%", 0.40, 0.50, 0.60, "Derived", "FY2025 全年股利（中期 1.007＋末期 6.957 元，含特別股利 4.779 元）÷ EPS 16.14 ＝ 49%；FY2024 每股 4.553 ÷ 11.58 ＝ 39%（" + SAA + "）", "只用於收支關卡；回購（2026 年方案 200–400 億元、註銷）不計入")

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（2026-11-20 收盤，人民幣；深交所 A 股）", "人民幣", None, 227.779999, None, "Verified", YCL + "：300750.SZ 2026-11-20 收盤 227.78", "未還原股利。H 股（3750.HK）不在收盤檔，市值以 A 股價格計全部股數（H 股價差未計）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通股數（期末股本 4,627.25 百萬股 − 回購專戶 39.26 百萬股）", "百萬股", None, "=4627.25-39.264206", None, "Derived", Q326,
    "期中 H 股配售使股本增加 63.45 百萬股；前三季稀釋加權約 4,567 百萬股（淨利 ÷ EPS 14.13，Derived），差 0.5%，在 1% 內，用期末股數（DCF 標準規格 3a）；潛在稀釋證券未找到")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_out", None, "Derived", "＝上列", "2026 年回購方案（200–400 億元、註銷）尚未完成部分不預先扣除")
inp("cash_v", "現金及約當現金（2026-09-30；現金流量表口徑，不含受限資金與三個月以上定存）", "十億人民幣", None, 333.397571, None, "Verified", Q326, "貨幣資金 369.81，差額 36.42 為受限資金、非受限定存與應計利息、銀行透支抵減，見下列")
inp("cash_x", "定期存款與定期存單（非受限；現金及約當現金以外可計入者）", "十億人民幣", 0.0, "=15.921477+2.669332", 29.75, "Derived", R126 + "附註：貨幣資金內的非受限定存與應計利息 15.921、其他非流動資產內的定期存單 2.669（2026-06-30）", "DCF 標準規格 3a：受限資金（9.335）排除、三個月以上定存計入。第三季報告沒有組成，用上半年底值代；高案＝第 3 季底差額 36.416 − 受限資金 9.335 ＋ 定期存單 2.669")
inp("sti_v", "交易性金融資產（2026-09-30；理財與結構性存款等）", "十億人民幣", None, 62.779978, None, "Verified", Q326, "")
inp("debt_v", "有息借款與公司債（2026-09-30）：短期借款 39.90＋一年內到期非流動負債 16.87＋長期借款 76.35＋應付債券 52.74＋融資性長期應付款 1.51", "十億人民幣", None, "=39.897579+16.8711+76.354823+52.737747+1.505756", None, "Derived", Q326 + "；" + R126 + "附註（長期應付款中的應付合作投資款與國開發展款項，2026-06-30，已扣一年內到期部分）",
    "帳面值（本金未揭露）；一年內到期非流動負債可能含一年內到期的租賃負債。應付債券較 2025 年底 3.44 增至 52.74：三季報變動說明為本期新增發行中期票據及公司債券（另有 2026-02 綠色科創債 50 億元、7 月擬發 100 億元），不是可轉換債，以債務計（" + Q326 + "）")
inp("lease_v", "租賃負債（非流動，2026-09-30）", "十億人民幣", None, 4.064886, None, "Verified", Q326, "一年內到期部分含在上列")
inp("adv_v", "客戶預收款（其他非流動負債：預收銷售款；類債項目，2026-09-30）", "十億人民幣", None, 4.172303, None, "Verified", Q326 + "；" + R126 + "附註：此科目全部為預收銷售款", "流動合約負債依規則不扣")
inp("inv_v", "長期股權投資＋其他非流動金融資產＋其他權益工具投資（帳面，2026-09-30）", "十億人民幣", 0.0, "=72.840531+11.824729+13.148849", None, "Verified", Q326, "非上市與聯營企業帳面不等於可變現價值；低案設 0（DCF 標準規格 3a）")
inp("nci_v", "非控制權益（帳面，2026-09-30；類債項目）", "十億人民幣", None, 36.335776, None, "Verified", Q326, "")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "評價日與最近一期資產負債表日的日數差 ÷ 365", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("dps_tgt", "12 個月內股利（每股；最近一次已發放的年度現金股利總額 ÷ 評價用股數）", "人民幣", None, "=(4.568+31.532)/sh_v*1000", None, "Derived", AR25,
    "FY2025 已發放現金股利總額：中期 45.68 億元＋末期 315.32 億元（末期含特別股利 47.79 元／10 股）÷ 評價用股數；DCF 標準規格 3a")
inp("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", CNRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Interested-party", DAMO, "", "研究者自編表（立場：中立學者，方法自訂）")
inp("beta", "β（寧德時代與同業 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*0.47+0.33,0.67*MEDIAN(0.98,1.75,0.87)+0.33)", "=E{r}+0.3", "Derived",
    PCA + "；同業 5 年 β：LG Energy Solution 0.98、Samsung SDI 1.75、Panasonic 0.87（physical_ai/samsung_sdi 模型 In 頁 beta 列所引）", "Blume 0.67β＋0.33；兩來源＝自身（0.645）與同業中位數（0.987）；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, 0.025, None, "Assumed", "FY2025 利息費用 27.3 億 ÷ 平均有息負債約 1,263 億 ≈ 2.2%（Derived，" + AR25 + "）；取略高", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)", "rf 1.61% 時 g＝1.61%，上限的低／高不改變 g")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準為 0，只供敏感度使用", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業 EV/EBITDA × FY2028 EBITDA＋淨現金＋投資 − 非控制權益 − 客戶預收款）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")


# ---------------- 同業：已有個股模型者讀其 dist 成品（第四批補充第 4 條） ----------------
def _peer(folder):
    fs = sorted(glob.glob(os.path.join(ROOT, "physical_ai", folder, "dist", "*.xlsx")))
    assert len(fs) == 1, fs
    wb_ = openpyxl.load_workbook(fs[0], data_only=True)
    inv_ = {r[0]: r[4] for r in wb_["In"].iter_rows(values_only=True) if isinstance(r[0], str)}
    # 對方模型的成品可能還停在上週收盤（三檔互讀，每週只建一輪）：現價改讀這一輪的收盤檔（2026-12-26）
    if os.environ.get("WEEKLY_PX_FILE"):
        import csv as _c
        _px = {r["symbol"]: float(r["close"]) for r in _c.DictReader(open(os.environ["WEEKLY_PX_FILE"], encoding="utf-8"))}
        inv_["px"] = _px.get({"lges": "373220.KS", "samsung_sdi": "006400.KS"}[folder], inv_["px"])
    sh_, ref = list(wb_.defined_names["ebitda27_b"].destinations)[0]
    eb = wb_[sh_][ref.replace("$", "")].value
    return dict(file=os.path.relpath(fs[0], ROOT), ebitda=float(eb), **inv_)

PL_ = _peer("lges"); PS_ = _peer("samsung_sdi")
SDC_V = PS_["sdc_sh"] * PS_["sdc_px"] / 1000 * (1 - PS_["sdc_disc"])
F_LG = f"=({PL_['px']:.0f}*{PL_['sh_v']:.4f}/1000-{PL_['cash_v']:.3f}+{PL_['debt_v']:.3f}+{PL_['lease_v']:.3f}+{PL_['nci_v']:.3f})/{PL_['ebitda']:.3f}"
F_SD = (f"=({PS_['px']:.0f}*{PS_['sh_v']:.4f}/1000-{PS_['cash_v']:.3f}+{PS_['debt_v']:.3f}+{PS_['lease_v']:.3f}+{PS_['nci_v']:.3f}"
        f"-{PS_['sdc_sh']:.6f}*{PS_['sdc_px']:.0f}/1000*(1-{PS_['sdc_disc']:.2f}))/{PS_['ebitda']:.3f}")
F_PA = "=(9860-9250*(1-2687/3963))/(0.25*1068.086+0.75*1225.415)"
EVM = {"lges": eval(F_LG[1:]), "sdi": eval(F_SD[1:]), "pana": (9860 - 9250 * (1 - 2687 / 3963)) / (0.25 * 1068.086 + 0.75 * 1225.415)}
sec("G. 同業 EV/EBITDA（電池模型統一口徑：分子＝2026-11-20 收盤的企業價值，分母＝同業 FY2027 前瞻 EBITDA；已有個股模型者讀其 In 頁與情境 B FY2027 EBITDA）")
inp("evm_lges", "EV/EBITDA：LG Energy Solution 373220.KS（lges 模型 In 頁同一組數字 ÷ 其情境 B FY2027 EBITDA）", "x", None, F_LG, None, "Derived",
    f"{PL_['file']}：In 頁 px {PL_['px']:,.0f}、sh_v {PL_['sh_v']:,.2f}、cash_v {PL_['cash_v']:,.1f}、debt_v {PL_['debt_v']:,.1f}、lease_v {PL_['lease_v']:,.1f}、nci_v {PL_['nci_v']:,.1f}；情境 B FY2027 EBITDA {PL_['ebitda']:,.1f}（十億韓元）",
    "企業價值＝市值＋借款＋租賃 − 現金＋非控制權益帳面；分母為對方模型的情境 B 預估；K-IFRS")
inp("evm_sdi", "EV/EBITDA：Samsung SDI 006400.KS（samsung_sdi 模型 In 頁同一組數字，扣三星顯示持股 ÷ 其情境 B FY2027 EBITDA）", "x", None, F_SD, None, "Derived",
    f"{PS_['file']}：In 頁 px {PS_['px']:,.0f}、sh_v {PS_['sh_v']:,.2f}、cash_v {PS_['cash_v']:,.1f}、debt_v {PS_['debt_v']:,.1f}、lease_v {PS_['lease_v']:,.1f}、nci_v {PS_['nci_v']:,.1f}、三星顯示持股（折價後）{SDC_V:,.1f}；情境 B FY2027 EBITDA {PS_['ebitda']:,.1f}（十億韓元）",
    "與該模型 Val 頁「現價隱含企業價值 ÷ 情境 B FY2027 EBITDA」同口徑；K-IFRS")
inp("evm_pana", "EV/EBITDA：Panasonic Holdings 6752.T（2026-11-20 企業價值 ÷ 曆年 2027 前瞻 EBITDA）", "x", None, F_PA, None, "Derived",
    "沿用 physical_ai/samsung_sdi 與 lges 模型 In 頁同一公式：stockanalysis.com Panasonic 統計頁（頁面 2026-10-15，企業價值 9.86 兆、市值 9.25 兆日圓，頁面價 3,963）按 " + YCL + " 6752.T 收盤 2,687 調整市值；MarketScreener EBITDA FY2027／3 1,068,086、FY2028／3 1,225,415 百萬日圓",
    "整家公司口徑（Panasonic Energy 分部倍數未取得）；3 月決算以 0.25／0.75 換算為曆年 2027；預估頁面早於 10 月中之後的股價下跌，EBITDA 預估可能已下修", DV)
inp("ev_med", "同業 EV/EBITDA 中位數（LG Energy Solution、Samsung SDI、Panasonic 3 家）", "x",
    "=MIN(evm_lges,evm_sdi,evm_pana)", "=MEDIAN(evm_lges,evm_sdi,evm_pana)", "=MAX(evm_lges,evm_sdi,evm_pana)", "Derived",
    "3 家中位數；同業數少、不做迴歸（少於約 8 家）。報價日未取得（收盤檔沒有，不納入中位數）：億緯鋰能 300014.SZ、中創新航 3931.HK、國軒高科 002074.SZ、寧德時代 H 股 3750.HK",
    "比亞迪 1211.HK 在收盤檔內，但電池與整車合併報告，不是純電池同業，不納入（比亞迪個股模型同批建置中）")
inp("rel_k", "相對倍數調整係數（基準 1＝不調整）", "x", 0.75, 1.0, 1.30, "Assumed",
    "1.00（未調整：缺寧德時代與同業同期的歷年 EV/EBITDA）；第五批補充第 4 節統一口徑", "低 0.75／高 1.30 無獨立證據，只用於敏感度")
inp("cons_rev26", "資料商共識：FY2026 營收", "十億人民幣", None, 618.339, None, "Interested-party", MSC, "只作對照，不進模型", DV)
inp("cons_rev27", "資料商共識：FY2027 營收", "十億人民幣", None, 739.273, None, "Interested-party", MSC, "只作對照，不進模型", DV)
inp("cons_eb27", "資料商共識：FY2027 EBITDA", "十億人民幣", None, 149.217, None, "Interested-party", MSC, "只作對照，不進模型", DV)
inp("cons_ni26", "資料商共識：FY2026 歸屬母公司淨利", "十億人民幣", None, 88.301, None, "Interested-party", MSC, "只作對照，不進模型；半年報後市場共識 909–1,030 億元（" + H126 + "）", DV)
inp("cons_ni27", "資料商共識：FY2027 歸屬母公司淨利", "十億人民幣", None, 101.923, None, "Interested-party", MSC, "只作對照，不進模型", DV)
inp("cons_eps27", "資料商共識：FY2027 EPS", "人民幣", None, 22.34, None, "Interested-party", MSC, "只作對照，不進模型", DV)

sec("H. 電池稅制變動（2026-09 起恢復消費稅、2027-01 起取消出口退稅；v0.2 新增）")
inp("ct_27", "電池消費稅平均稅率 FY2027（1–8 月 2%、9–12 月 4%）", "%", None, "=(8*0.02+4*0.04)/12", None, "Verified", TAXN, "稅率為公告值；全年平均為 Derived")
inp("ct_28", "電池消費稅稅率 FY2028 起", "%", None, 0.04, None, "Verified", TAXN, "法定稅率")
inp("ct_sur", "消費稅的附加稅費加成（城市維護建設稅 7%＋教育費附加 3%＋地方教育附加 2%）", "x", 1.0, 1.12, 1.12, "Assumed", "一般稅制常用稅率，公司適用稅率未查證", "")
inp("dom_sh", "電池營收中課徵消費稅的比重（國內銷售占比）", "%", 0.6, "=1-87.1/276.917", 0.8, "Derived", H126 + "：海外營收 2026 上半年 871 億元，占合併營收 31%", "以合併口徑套用到動力與儲能；出口免徵消費稅")
inp("rb_lost", "失去的出口退稅率（FY2027 起，相對 2026 年下半年的 6%）", "%", None, 0.06, None, "Verified", IRQ3, "不退的增值稅進營業成本")
inp("exp_sh", "海外營收中由中國出口的比重", "%", 0.7, 0.85, 1.0, "Assumed", "公司未揭露；德國廠已投產、匈牙利廠爬坡中", "其餘為海外工廠就地生產，不受退稅影響")
for s, v in zip(SC, (0.75, 0.50, 0.25)):
    inp(f"tx_pass_{s}", f"情境 {s}：新增稅負轉嫁給客戶的比例", "%", 0.25 if s == "B" else None, v, 0.75 if s == "B" else None, "Assumed", "公司稱正與客戶溝通共同分擔，被問到比例時回答「現在很難講」（搜狐〔2026-10〕轉述法說會 https://www.sohu.com/a/1090708973_121925623 ；" + IRQ3 + "）", "基準取一半；沒有公司數字可用")

FAMS = ([(f"{fam}_{k}", f"{n}營收年增 {GRO[fam][0]}") for fam in GRO for k, n in SEGS] + [("q4gm", "2026 年第四季毛利率"), ("tx_pass", "新增稅負轉嫁給客戶的比例")] +
        [(f"ship_fy{str(y)[2:]}", f"全球人形出貨 {y}（線 4）") for y in range(2026, 2033)] + [("shr_hum", "人形機器人電池份額")] +
        [(f"rt_fy{str(y)[2:]}", f"美國 Robotaxi 年新增車輛 {y}（線 1）") for y in (2027, 2030, 2035)] + [("shr_rt", "美國 Robotaxi 電池份額")] +
        [(f"{fam}_{k}", f"{n}毛利率 {GMF[fam][0]}") for fam in GMF for k, n in SEGS])

KEYS = ["c_pwl", "hum", "rtx", "c_pw", "c_es", "c_mt", "c_mn", "c_ot", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "txc", "op", "opm",
        "gp_pw", "gp_es", "gp_mt", "gp_mo", "nonop", "pbt", "tax", "nci", "ni", "nim", "sh", "eps", "nig",
        "da", "ebitda", "cx", "dwc", "fcff", "div", "fcfad", "ship", "rp", "rtv"]
LAB = ["動力電池系統：既有產品（電動車等）", "動力電池系統：人形機器人電池（命題子列；線 4 出貨 × 每台容量 × 每 kWh 價格 × 份額）",
       "動力電池系統：Robotaxi 電池（命題子列；線 1 美國新增車輛 × 每車容量 × 每 kWh 價格 × 份額）", "動力電池系統營收", "儲能電池系統營收", "電池材料及回收營收",
       "電池礦產資源營收", "其他業務營收", "營收（合併）", "檢查：動力電池三子列合計 − 動力電池系統營收（應為 0）", "檢查：分部合計 − 合併營收（應為 0）",
       "營收年增率", "營業成本", "毛利", "毛利率", "營業費用淨額（稅金及附加＋銷售＋管理＋研發 − 其他收益＋減值損失 − 處置利益）",
       "電池消費稅與出口退稅取消：公司自負部分（FY2027 起；FY2026 以前已含在毛利與費用內）",
       "營業利益（核心；不含財務收支、投資收益、公允價值變動與營業外收支）", "營業利益率",
       "其中：動力電池系統毛利（含命題子列）", "其中：儲能電池系統毛利", "其中：電池材料及回收毛利", "其中：電池礦產資源與其他業務毛利",
       "業外收支淨額（財務收支淨額＋投資收益＋公允價值變動＋營業外收支）", "稅前利益", "所得稅", "非控制權益損益", "稅後淨利（歸屬母公司）", "淨利率",
       "平均股數（百萬股）", "EPS（基本，人民幣）", "淨利年增率",
       "折舊攤銷", "EBITDA（營業利益＋折舊攤銷）", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）",
       "股利（FY2026＝2025 年末期＋2026 年中期；FY2027 起＝前一年淨利 × 支付率）", "自由現金流扣股利（收支關卡用）",
       "參考：全球人形出貨（台，線 4）", "參考：人形子列爬坡（占穩態）", "參考：美國 Robotaxi 年新增車輛（台，線 1；中間年度幾何內插）"]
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
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額十億人民幣、股數百萬股、EPS 與股價人民幣"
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
    H["A1"] = "Hist — 歷史財務（年度；十億人民幣；中國企業會計準則合併）。主來源為公司年度業績公告與年報（FY2023 為 2024 年報的重編比較數：保證類質量保證費用改列營業成本）。公式只引用本頁（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    S1 = "公司年報與年度業績公告（網址見 Sources 頁）"
    HR = [("h_rev", "營收", 400.917045, 362.012554, 423.701834, "Verified", S1),
          ("h_cogs", "營業成本", 323.98213, 273.518959, 312.383297, "Verified", S1 + "；FY2023 為重編數（原公告 309.07）"),
          ("h_gp", "毛利（＝營收 − 營業成本）", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "毛利率 FY2024 24.44%、FY2025 26.27%（公司公告）"),
          ("h_opex", "營業費用淨額（＝毛利 − 營業利益（核心））", "=B5-B7", "=C5-C7", "=D5-D7", "Derived", "稅金及附加、銷售、管理、研發 − 其他收益＋減值損失 − 處置利益；FY2023 另含公允價值變動、信用減值、處置與營業外收支（未取得）"),
          ("h_op", "營業利益（核心）＝利潤總額 − 財務收支淨額 − 投資收益 − 公允價值變動 − 營業外收支淨額",
           "=B9-4.927697-3.189201", "=C9-4.131918-3.987823-0.664223-(0.135422-1.005182)", "=D9-7.939863-7.970552-0.974079-(D9-89.518636)", "Derived",
           "財務費用 FY2023 −49.28 億、FY2024 −41.32 億、FY2025 −79.40 億元（淨收入）；投資收益 31.89／39.88／79.71 億；公允價值變動 FY2024 6.64、FY2025 9.74 億；營業外收支淨額 FY2024 −8.70 億、FY2025 ＝ 利潤總額 − 營業利潤 895.19 億"),
          ("h_nonop", "業外收支淨額（＝稅前利益 − 營業利益（核心））", "=B9-B7", "=C9-C7", "=D9-D7", "Derived", ""),
          ("h_pbt", "稅前利益（利潤總額）", "=46.761034+7.153019", 63.182039, 89.526545, "Verified", S1 + "；FY2023＝淨利潤 467.61＋所得稅 71.53 億元（Derived）"),
          ("h_tax", "所得稅", 7.153019, 9.175245, 12.740236, "Verified", S1),
          ("h_nci", "非控制權益損益（＝稅前 − 所得稅 − 歸屬母公司淨利）", "=B9-B10-B12", "=C9-C10-C12", "=D9-D10-D12", "Derived", "FY2025 公司公告 45.85 億元"),
          ("h_ni", "稅後淨利（歸屬母公司）", 44.121248, 50.744682, 72.201282, "Verified", S1),
          ("h_eps", "基本 EPS（人民幣）", 10.06, 11.58, 16.14, "Verified", S1),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ EPS）", "=B12/B13*1000", "=C12/C13*1000", "=D12/D13*1000", "Derived", ""),
          ("h_da", "折舊攤銷（固定資產折舊＋使用權資產折舊＋無形資產攤銷）", "=21.098131+0.117593+0.330992", "=22.437872+0.239273+0.470401", "=24.32278+0.337367+0.512", "Verified", S1 + "（現金流量表補充資料）"),
          ("h_cx", "資本支出（購建固定資產、無形資產和其他長期資產支付的現金）", NA, 31.179943, 42.344558, "Verified", S1 + "；FY2023 本輪未取得"),
          ("h_s_pw", "分部營收：動力電池系統", 285.252917, 253.041337, 316.506369, "Verified", S1),
          ("h_s_es", "分部營收：儲能電池系統", 59.900522, 57.29046, 62.43982, "Verified", S1),
          ("h_s_mt", "分部營收：電池材料及回收", 33.602284, 28.699935, 21.860936, "Verified", S1),
          ("h_s_mn", "分部營收：電池礦產資源", 7.734151, 5.493003, 5.978096, "Verified", S1),
          ("h_s_ot", "分部營收：其他業務", 14.427171, 17.487818, 16.916612, "Verified", S1),
          ("h_gm_pw", "毛利率：動力電池系統", NA, 0.2394, 0.2384, "Verified", S1 + "；FY2023 本輪未取得"),
          ("h_gm_es", "毛利率：儲能電池系統", NA, 0.2684, 0.2671, "Verified", S1),
          ("h_gm_mt", "毛利率：電池材料及回收", NA, 0.1051, 0.2727, "Verified", S1),
          ("h_gm_mn", "毛利率：電池礦產資源", NA, 0.0853, 0.1125, "Verified", S1),
          ("h_dps", "每股股利（人民幣；所屬年度）", 5.028, 4.553, "=1.007+6.957", "Verified", SAA + "；FY2025＝中期 1.007＋末期 6.957（含特別 4.779）"),
          ("h_wc", "營運資金變動（現金流量表補充資料：應收＋存貨＋應付；正值＝減少、流入）", NA, "=0.634969-16.606853+31.206935", "=-16.911542-39.837988+89.965735", "Verified", S1 + "；FY2023 本輪未取得")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            if k.startswith("h_gm") and not isinstance(v, str): cc.number_format = "0.00%"
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(k + "_fy23", f"Hist!$B${i}"); dn(k + "_fy24", f"Hist!$C${i}"); dn(k + "_fy25", f"Hist!$D${i}")
    _ix = [h[0] for h in HR]
    assert _ix.index("h_rev") == 0 and _ix.index("h_cogs") == 1 and _ix.index("h_gp") == 2 and _ix.index("h_op") == 4 and _ix.index("h_pbt") == 6 and _ix.index("h_tax") == 7 and _ix.index("h_ni") == 9 and _ix.index("h_eps") == 10
    H.column_dimensions["A"].width = 60

    # ---------------- Q（官方分部對帳） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方分部（按產品營收；十億人民幣）與毛利率。公司只在年報與半年報揭露分部，季報不揭露；2025 上半年由 2026 上半年與年增率回推（Derived）。分部對帳：分部合計 − 合併（四捨五入到十億人民幣後應為 0）"
    hdr(Q, 2, ["項目", "FY2024", "FY2025", "2025 上半年（回推）", "2026 上半年", "2025 下半年（＝FY2025 − 上半年）", "標記", "來源", "來源誘因"])
    def qrow(i, lab, vals, tag, src, inc="發行公司（立場：自家財報）"):
        Q.cell(i, 1, lab)
        for j, v in enumerate(vals):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 7, tag); Q.cell(i, 8, src); Q.cell(i, 9, inc)
    QS = "年報與半年報（網址見 Sources 頁）"
    qrow(3, "動力電池系統營收", ("=h_s_pw_fy24", "=h_s_pw_fy25", "=act_h1_pw/1.4602", "=act_h1_pw", "=C3-D3"), "Verified", QS)
    qrow(4, "儲能電池系統營收", ("=h_s_es_fy24", "=h_s_es_fy25", "=act_h1_es/1.8754", "=act_h1_es", "=C4-D4"), "Verified", QS)
    qrow(5, "電池材料及回收營收", ("=h_s_mt_fy24", "=h_s_mt_fy25", "=act_h1_mt/1.6723", "=act_h1_mt", "=C5-D5"), "Verified", QS)
    qrow(6, "電池礦產資源營收", ("=h_s_mn_fy24", "=h_s_mn_fy25", "未揭露", "未揭露", "未揭露"), "Verified", QS)
    qrow(7, "其他業務營收", ("=h_s_ot_fy24", "=h_s_ot_fy25", "未揭露", "未揭露", "未揭露"), "Verified", QS)
    qrow(8, "電池礦產資源與其他業務合計", ("=B6+B7", "=C6+C7", "=D10-D3-D4-D5", "=act_h1_mo", "=C8-D8"), "Derived", "上半年＝合併 − 三項")
    Q.cell(9, 1, "分部營收合計")
    for L in "BCDEF": Q[f"{L}9"] = f"={L}3+{L}4+{L}5+{L}8"
    qrow(10, "合併營收", ("=h_rev_fy24", "=h_rev_fy25", "=act_h1_rev/1.548", "=act_h1_rev", "=C10-D10"), "Verified", QS)
    Q.cell(11, 1, "檢查：分部營收合計 − 合併營收，四捨五入到十億人民幣（應為 0）")
    for L in "BCDEF": Q[f"{L}11"] = f"=ROUND({L}9-{L}10,0)"
    qrow(12, "毛利率：動力電池系統", ("=h_gm_pw_fy24", "=h_gm_pw_fy25", "未取得", 0.2063, "未取得"), "Verified", QS + "；" + H126)
    qrow(13, "毛利率：儲能電池系統", ("=h_gm_es_fy24", "=h_gm_es_fy25", "未取得", 0.2396, "未取得"), "Verified", QS)
    qrow(14, "毛利率：電池材料及回收", ("=h_gm_mt_fy24", "=h_gm_mt_fy25", "未取得", 0.2704, "未取得"), "Verified", QS)
    qrow(15, "毛利率：電池礦產資源", ("=h_gm_mn_fy24", "=h_gm_mn_fy25", "未取得", "未揭露", "未取得"), "Verified", QS)
    qrow(16, "毛利率：合併", ("=h_gp_fy24/h_rev_fy24", "=h_gp_fy25/h_rev_fy25", "未取得", "未取得", "未取得"), "Derived", QS)
    qrow(17, "毛利率：電池礦產資源與其他業務合計（＝合併毛利 − 其他三分部與礦產資源毛利，Derived）",
         ("=(h_gp_fy24-B3*B12-B4*B13-B5*B14)/B8", "=(h_gp_fy25-C3*C12-C4*C13-C5*C14)/C8", "未取得", "未取得", "未取得"), "Derived", "其他業務毛利率公司未列；本列含礦產資源")
    for rr_ in range(12, 18):
        for L in "BCDEF": Q[f"{L}{rr_}"].number_format = "0.0%"
    Q.cell(18, 1, "註：公司按產品揭露五類營收（動力電池系統、儲能電池系統、電池材料及回收、電池礦產資源、其他業務），季報不揭露分部，分部營業利益不揭露（只揭露分部毛利率）。半年報把礦產資源併入電池材料及回收，其他業務以合併減三項推得，所以上半年這兩列與全年口徑不完全相同，合計不受影響。FY2023 分部毛利率本輪未取得。")
    Q.column_dimensions["A"].width = 56

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：五個官方分部營收（動力電池之下含人形機器人與 Robotaxi 兩條命題子列）× 分部毛利率 → 標準損益表（中國企業會計準則合併）→ 現金流（十億人民幣；FY2023–25 實績、FY2026＝上半年分部實績＋下半年假設、前三季損益實績＋第四季假設、FY2027 起模型）"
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
            w("chk1", f"=ROUND({cell('c_pwl')}+{cell('hum')}+{cell('rtx')}-{cell('c_pw')},6)")
            w("chk2", f"=ROUND({cell('c_pw')}+{cell('c_es')}+{cell('c_mt')}+{cell('c_mn')}+{cell('c_ot')}-{cell('rev')},6)")
            w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("gr", f"={cell('rev')}/{prev('rev')}-1" if y > 2023 else '="未取得"')
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")" if y > 2023 else '="未取得"')
            w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("ebitda", f"={cell('op')}+{cell('da')}")
            if y <= 2025:
                yy = "fy" + str(y)[2:]
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("nonop", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("ni", "ni"), ("nci", "nci"),
                              ("sh", "sh"), ("da", "da"), ("c_pw", "s_pw"), ("c_es", "s_es"), ("c_mt", "s_mt"), ("c_mn", "s_mn"), ("c_ot", "s_ot")):
                    w(k, f"=h_{hk}_{yy}")
                w("cx", f"=h_cx_{yy}")
                w("c_pwl", f"={cell('c_pw')}"); w("hum", 0); w("rtx", 0); w("rp", 0); w("txc", 0); w("eps", f"=h_eps_{yy}")
                w("dwc", f"=-h_wc_{yy}" if y > 2023 else '="未取得"')
                if y == 2023:
                    for k in ("gp_pw", "gp_es", "gp_mt", "gp_mo"): w(k, '="未取得"')
                else:
                    w("gp_pw", f"={cell('c_pw')}*h_gm_pw_{yy}"); w("gp_es", f"={cell('c_es')}*h_gm_es_{yy}"); w("gp_mt", f"={cell('c_mt')}*h_gm_mt_{yy}")
                    w("gp_mo", f"={cell('gp')}-{cell('gp_pw')}-{cell('gp_es')}-{cell('gp_mt')}")
                continue
            if y == 2026:
                w("c_pwl", f"=act_h1_pw+h2b_pw*(1+gh2_pw_{s})"); w("hum", 0); w("rtx", 0); w("rp", 0); w("txc", 0); w("ship", f"=ship_fy26_{s}"); w("rtv", 0)
                w("c_pw", f"={cell('c_pwl')}+{cell('hum')}+{cell('rtx')}")
                w("c_es", f"=act_h1_es+h2b_es*(1+gh2_es_{s})"); w("c_mt", f"=act_h1_mt+h2b_mt*(1+gh2_mt_{s})")
                w("c_mn", f"=(act_h1_mo+h2b_mo*(1+gh2_mo_{s}))*mn_sh"); w("c_ot", f"=(act_h1_mo+h2b_mo*(1+gh2_mo_{s}))*(1-mn_sh)")
                w("rev", f"={cell('c_pw')}+{cell('c_es')}+{cell('c_mt')}+{cell('c_mn')}+{cell('c_ot')}")
                w("gp", f"=act_9m_gp+({cell('rev')}-act_9m_rev)*q4gm_{s}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("opex", f"=act_9m_gp-act_9m_op+({cell('rev')}-act_9m_rev)*q4ox"); w("op", f"={cell('gp')}-{cell('opex')}")
                for k in ("gp_pw", "gp_es", "gp_mt", "gp_mo"): w(k, '="未拆分"')
                w("nonop", "=act_9m_nonop+nonop_q4"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"=act_9m_tax+({cell('pbt')}-act_9m_pbt)*tax_w")
                w("nci", f"=act_9m_nci+({cell('pbt')}-{cell('tax')}-(act_9m_pbt-act_9m_tax))*nci_k")
                w("ni", f"={cell('pbt')}-{cell('tax')}-{cell('nci')}")
                w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("dwc", "=dwc_fy26"); w("div", "=div_fy26")
            else:
                gk = "gnx" if y == 2027 else "glt"
                tail = "*(1+tail_ev)" if y == 2027 else ""
                yy = str(y)[2:]
                w("c_pwl", f"={prev('c_pwl')}*(1+{gk}_pw_{s}){tail}")
                w("ship", f"=ship_fy{yy}_{s}"); w("rp", f"=MIN(1,ramp_fy27+(1-ramp_fy27)*({y}-2027)/3)")
                w("hum", f"={cell('ship')}*hum_kwh*hum_usd*shr_hum_{s}*{cell('rp')}*fx_usd/1000000000")
                rtv = {2027: f"=rt_fy27_{s}", 2028: f"=rt_fy27_{s}*(rt_fy30_{s}/rt_fy27_{s})^(1/3)", 2029: f"=rt_fy27_{s}*(rt_fy30_{s}/rt_fy27_{s})^(2/3)",
                       2030: f"=rt_fy30_{s}", 2031: f"=rt_fy30_{s}*(rt_fy35_{s}/rt_fy30_{s})^(1/5)", 2032: f"=rt_fy30_{s}*(rt_fy35_{s}/rt_fy30_{s})^(2/5)"}[y]
                w("rtv", rtv)
                w("rtx", f"={cell('rtv')}*rt_kwh*rt_usd*shr_rt_{s}*fx_usd/1000000000")
                w("c_pw", f"={cell('c_pwl')}+{cell('hum')}+{cell('rtx')}")
                w("c_es", f"={prev('c_es')}*(1+{gk}_es_{s}){tail}"); w("c_mt", f"={prev('c_mt')}*(1+{gk}_mt_{s})")
                w("c_mn", f"={prev('c_mn')}*(1+{gk}_mo_{s})"); w("c_ot", f"={prev('c_ot')}*(1+{gk}_mo_{s})")
                w("rev", f"={cell('c_pw')}+{cell('c_es')}+{cell('c_mt')}+{cell('c_mn')}+{cell('c_ot')}")
                gmx = lambda k: f"gmn_{k}_{s}" if y == 2027 else (f"(gmn_{k}_{s}+gml_{k}_{s})/2" if y == 2028 else f"gml_{k}_{s}")
                w("gp_pw", f"={cell('c_pw')}*{gmx('pw')}"); w("gp_es", f"={cell('c_es')}*{gmx('es')}"); w("gp_mt", f"={cell('c_mt')}*{gmx('mt')}")
                w("gp_mo", f"=({cell('c_mn')}+{cell('c_ot')})*{gmx('mo')}")
                w("gp", f"={cell('gp_pw')}+{cell('gp_es')}+{cell('gp_mt')}+{cell('gp_mo')}"); w("cogs", f"={cell('rev')}-{cell('gp')}")
                w("opex", f"=opex_r*{cell('rev')}")
                w("txc", f"=({cell('c_pw')}+{cell('c_es')})*({'ct_27' if y == 2027 else 'ct_28'}*ct_sur*dom_sh+rb_lost*(1-dom_sh)*exp_sh)*(1-tx_pass_{s})"); w("op", f"={cell('gp')}-{cell('opex')}-{cell('txc')}")
                w("nonop", "=nonop_run"); w("pbt", f"={cell('op')}+{cell('nonop')}")
                w("tax", f"={cell('pbt')}*tax_w"); w("nci", f"=({cell('pbt')}-{cell('tax')})*nci_k"); w("ni", f"={cell('pbt')}-{cell('tax')}-{cell('nci')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'cx_near' if y <= 2028 else 'cx_long'}*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})"); w("div", f"=payout*MAX(0,{prev('ni')})")
            w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
        P.cell(R["c_pwl"], 2, "FY2026＝上半年實績＋2025 下半年 ×(1＋下半年年增)；FY2027 ×(1＋年增)×(1＋尾端事件)；FY2028 起 ×(1＋年增)")
        P.cell(R["hum"], 2, "出貨 × 每台容量 × 每 kWh 價格 × 份額 × 爬坡 × 匯率 ÷ 十億；FY2026 以前已含在既有產品內，視為 0")
        P.cell(R["rtx"], 2, "美國新增車輛 × 每車容量 × 每 kWh 價格 × 份額 × 匯率 ÷ 十億；只含美國（線 1 範圍）")
        P.cell(R["c_mn"], 2, "FY2026＝（上半年礦產與其他實績＋2025 下半年 ×(1＋年增)）× FY2025 礦產占比；之後兩分部用同一年增")
        P.cell(R["gp"], 2, "FY2026＝前三季實績＋第四季營收（全年 − 前三季）× 第四季毛利率；FY2027 起＝各分部營收 × 分部毛利率")
        P.cell(R["op"], 2, "核心口徑：中國會計準則的營業利潤扣除財務收支、投資收益與公允價值變動；DCF 的 EBIT 用本列")
        P.cell(R["nonop"], 2, "財務收支淨額（利息收入大於利息費用）、投資收益（含權益法）、公允價值變動、營業外收支")
        P.cell(R["dwc"], 2, "歷史為現金流量表補充資料營運資金變動（正值＝增加）；FY2023 未取得；FY2026 為假設；FY2027 起＝比率 × 營收增量")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率；股份支付金額小（FY2025 為迴轉），不另調")
        for k in ("gr", "gm", "opm", "nim", "nig", "rp"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "hum", "rtx"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；股權價值＝EV＋淨現金＋短期投資＋長期投資帳面 − 非控制權益 − 客戶預收款"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億人民幣）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息借款與公司債＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(永續成長率上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30）＝現金及約當現金＋定期存款與存單＋交易性金融資產 − 有息借款 − 租賃負債"; D["B10"] = "=cash_v+cash_x+sti_v-debt_v-lease_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "非營業資產與類債淨額＝長期投資帳面 − 非控制權益帳面 − 客戶預收款"; D["B12"] = "=inv_v-nci_v-adv_v"; dn("bridge_x", "DCF!$B$12")
    for rr_ in range(3, 13): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 15
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益，核心）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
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
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（含交易性金融資產）", "=dcf_nc"),
                 ("＋長期投資帳面 − 非控制權益帳面 − 客戶預收款", "=bridge_x"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × stub_frac）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("（保留列：其他類債項目，本模型為 0）", "=0"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}-B{t+8}"),
                 ("每股價值（評價日，人民幣）", f"=MAX(0,B{t+9})/sh_v*1000"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 12 個月內每股股利）", f"=B{t+10}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+12}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）",
                  f"=MAX(0,B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6+B{t+5}+B{t+6}+B{t+7}-B{t+8})/sh_v*1000*(1+ke)^t_tgt-dps_tgt"),
                 ("終值假設是否自洽（終端年 EBIT 為負或三情境 EV 排序不一致時標示）", None)]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l)
            if f is not None: D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 11, ps=t + 10, ev=t + 4, tvs=t + 12, alt=t + 15, chk=b + 6, stub=t + 7, self=t + 16, ebit_end=f"G{b}")
        dn(f"dcf_{s}", f"DCF!$B${t+11}")
        rr = t + len(items) + 2
    for s in SC:
        D[f"B{DR[s]['self']}"] = (f'=IF(OR({DR[s]["ebit_end"]}<=0,NOT(AND(B{DR["A"]["ev"]}>=B{DR["B"]["ev"]},B{DR["B"]["ev"]}>=B{DR["C"]["ev"]}))),'
                                  f'"終值假設不自洽：該情境 DCF 不作估值依據","自洽")')
    D.column_dimensions["A"].width = 64

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（權重見 In 頁，預設一半）＋ Comparable（（同業 EV/EBITDA 中位數 × 相對倍數係數 × 情境 FY2028 EBITDA ＋ 淨現金 ＋ 長期投資 − 非控制權益 − 客戶預收款）÷ 股數，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    EB = lambda s_: f"PL!H{PR[s_]['ebitda']}"
    CMP = lambda s, m: f"=MAX(0,{m}*{EB(s)}+dcf_nc+bridge_x+DCF!B{DR[s]['stub']}+(PL!G{PR[s]['fcff']}+(1-tax_w)*PL!G{PR[s]['nonop']}-PL!G{PR[s]['div']}))/sh_v*1000"
    r_cu = vrow("Comparable（未調整）：（同業 EV/EBITDA 中位數 × 情境 FY2028 EBITDA ＋ 淨現金 ＋ 長期投資 − 非控制權益 − 客戶預收款）÷ 股數", [CMP(s, "ev_med") for s in SC],
                "取用年度 FY2028（目標價時點是評價日 12 個月後，再往後 12 個月；同業倍數是現在的前瞻倍數）；淨現金推到 FY2027 年底：評價日淨現金＋第四季與 FY2027 自由現金流＋稅後業外 − 股利；EBITDA＝營業利益（核心）＋折舊攤銷，不含投資收益")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [CMP(s, "ev_med*rel_k") for s in SC], "rel_k 基準＝1.00（不調整），與上列相同")
    r_cl = vrow("Comparable（對照：改用 LG Energy Solution 的 EV/EBITDA）", [CMP(s, "evm_lges") for s in SC], "不進加權；同業上緣讀法")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ Comparable 權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    RT = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
    r_tp = one("加權目標價（人民幣）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權；相對倍數調整後，進加權）", f"=E{r_ca}")
    r_cmpu = one("Comparable 目標價（情境加權；未調整，同業中位數直接套用）", f"=E{r_cu}", "基準係數為 1，與上列相同")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", "=" + RT(f"B{r_up}"))
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（十億人民幣；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")     # 補充 7：跨頁範圍只在開頭寫一次工作表名
    V.cell(vr, 6, "＝PL 頁 FY2026–FY2030 五格相加")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.00"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0.00"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_na = one("改用 LG Energy Solution 倍數時的加權目標價（人民幣）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*E{r_cl}", "同業三家倍數差距大；本列是上緣讀法，不進加權")
    r_nau = one("改用 LG Energy Solution 倍數時的上檔空間", f"=B{r_na}/px-1")
    r_nar = one("改用 LG Energy Solution 倍數時的估值評等", "=" + RT(f"B{r_nau}"))
    r_flip = one("改用 LG Energy Solution 倍數是否翻轉評等", f'=IF(B{r_nar}=B{r_rt},"不翻轉","翻轉：由"&B{r_rt}&"變為"&B{r_nar})')
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    Bp = PR["B"]
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{Bp['eps']}", "分母：模型情境 B FY2027 EPS（含業外收支）")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{Bp['eps']}", "分母：模型情境 B FY2027")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{Bp['eps']}", "分母：模型情境 B FY2026（前三季實績＋第四季假設）")
    r_eb = one("情境 B FY2027 EBITDA（營業利益（核心）＋折舊攤銷；十億人民幣）", f"=PL!G{Bp['ebitda']}", "其他電池模型以本列計寧德時代的同業倍數"); dn("ebitda27_b", f"Val!$B${r_eb}")
    r_pec = one("現價隱含企業價值（市值 − 淨現金 − 長期投資 ＋ 非控制權益 ＋ 客戶預收款）÷ 情境 B FY2027 EBITDA", f"=(px*sh_v/1000-dcf_nc-bridge_x)/B{r_eb}", "與同業 EV/EBITDA 同口徑比較")
    r_pe2 = one("加權目標價隱含企業價值 ÷ 情境 B FY2027 EBITDA", f"=(B{r_tp}*sh_v/1000-dcf_nc-bridge_x)/B{r_eb}", "分母同上")
    r_mul = one("進加權的 Comparable 倍數（同業中位數 × 相對倍數係數）", "=ev_med*rel_k")
    r_nc = one("淨現金＋長期投資 − 非控制權益 − 客戶預收款（每股，人民幣）", "=(dcf_nc+bridge_x)/sh_v*1000", "占現價比重見下列")
    r_ncs = one("上列占現價比重", f"=B{r_nc}/px")
    r_hum = one("實體 AI：人形機器人電池子列占 FY2030 合併營收（情境 B）", f"=PL!J{Bp['hum']}/PL!J{Bp['rev']}")
    r_rtx = one("實體 AI：Robotaxi 電池子列（美國）占 FY2030 合併營收（情境 B）", f"=PL!J{Bp['rtx']}/PL!J{Bp['rev']}")
    r_pai = one("實體 AI：兩條子列合計占 FY2030 合併營收（情境 B）", f"=B{r_hum}+B{r_rtx}")
    r_paiop = one("實體 AI：兩條子列占 FY2030 營業利益（情境 B；以動力電池長期毛利率 − 營業費用率計，作為占估值比重的代理）", f"=(PL!J{Bp['hum']}+PL!J{Bp['rtx']})*(gml_pw_B-opex_r)/PL!J{Bp['op']}")
    r_pws = one("動力電池系統占 FY2026 合併營收（情境 B）", f"=PL!F{Bp['c_pw']}/PL!F{Bp['rev']}", "電動車為主；各用途金額未揭露")
    r_ess = one("儲能電池系統占 FY2026 合併營收（情境 B）", f"=PL!F{Bp['c_es']}/PL!F{Bp['rev']}")
    r_ban = one("橫幅：評等邊界與倍數說明", f'="只看折現現金流為 "&TEXT(B{r_dcft},"#,##0.00")&" 元；企業價值倍數法為 "&TEXT(B{r_cmpt},"#,##0.00")&" 元。若改用 LG 新能源的倍數，加權目標價 "&TEXT(B{r_na},"#,##0.00")&" 元（"&B{r_nar}&"）。距最近評等邊界 "&TEXT(B{r_dist},"0.0")&" 個百分點。"')
    r_y27 = one("年度口徑對照：Comparable 若用 FY2027 EBITDA（情境加權，人民幣）", "=(" + "+".join(f"w_{s}*MAX(0,ev_med*rel_k*PL!G{PR[s]['ebitda']}+dcf_nc+bridge_x)" for s in SC) + ")/sh_v*1000", "不進加權")
    r_y27t = one("年度口徑對照：用 FY2027 時的加權目標價（人民幣）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_y27}", "不進加權")
    for rr_ in (r_y27, r_y27t): V[f"B{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_nau, r_ncs, r_pws, r_ess): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_hum, r_rtx, r_pai, r_paiop): V[f"B{rr_}"].number_format = "0.000%"
    for rr_ in (r_dcf, r_cu, r_ca, r_cl, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_px, r_na, r_nc): V[f"B{rr_}"].number_format = "#,##0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, cl=r_cl, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pec=r_pec, pe2=r_pe2, gj=r_gj, wk=r_wk, hum=r_hum, rtx=r_rtx,
              pai=r_pai, paiop=r_paiop, pws=r_pws, ess=r_ess, eb=r_eb, na=r_na, nau=r_nau, nar=r_nar, flip=r_flip, mul=r_mul, ban=r_ban, nc=r_nc, ncs=r_ncs, y27=r_y27, y27t=r_y27t)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與資料商共識（Interested-party）對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "共識或實績", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 資料商共識（MarketScreener，2026-12 頁面）", f"=PL!F{B_['rev']}", "=cons_rev26", "共識為 Interested-party；只看方向"),
          ("FY2027 營收 vs 資料商共識", f"=PL!G{B_['rev']}", "=cons_rev27", ""),
          ("FY2027 EBITDA vs 資料商共識", f"=PL!G{B_['ebitda']}", "=cons_eb27", "共識 EBITDA 口徑未載明（可能含投資收益），只看方向"),
          ("FY2026 歸屬母公司淨利 vs 資料商共識", f"=PL!F{B_['ni']}", "=cons_ni26", "半年報後市場共識區間 909–1,030 億元"),
          ("FY2027 歸屬母公司淨利 vs 資料商共識", f"=PL!G{B_['ni']}", "=cons_ni27", ""),
          ("FY2027 EPS（人民幣）vs 資料商共識", f"=PL!G{B_['eps']}", "=cons_eps27", "共識股數 4,598 百萬股"),
          ("2026 年第四季營收（模型 B，＝全年 − 前三季）vs 2026 年第三季實績", f"=PL!F{B_['rev']}-act_9m_rev", "=act_q3_rev", "第四季營收由各分部下半年年增推得，非直接假設"),
          ("2026 年第四季營收（模型 B）vs 2025 年第四季實績", f"=PL!F{B_['rev']}-act_9m_rev", "=q4b_rev", "2025 年第四季基期高")]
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
    SE["A2"] = "快照基準值（加權，人民幣）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，人民幣）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0.00"; SE[f"F{sr}"].number_format = "#,##0.00"
            sr += 1
    SE.cell(sr + 1, 1, "說明：成長與毛利率的情境專屬鍵只列情境 B 的低／高（＝情境 C／A 值）；情境 A／C 以「只看情境」案例呈現。同業 EV/EBITDA 中位數的低／高＝三家最低／最高。g_cap 不列：rf 1.61% 低於上限的低值 2%，g＝MIN(g_cap, rf) 恆為 rf，結構上不影響目標價。「WACC 改為 9%」案以 wacc_adj 把 WACC 設為 9%。無區間的鍵不列案例。")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型版號最新的成品；與線模型不一致的自設值標明理由），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    f0 = lambda x: f"{x:,.0f}"
    rec = [(f"全球人形出貨 {y}（低／基準／高）", "4", f"{f0(SHIP[y]['C'])}／{f0(SHIP[y]['B'])}／{f0(SHIP[y]['A'])}", "台", "全球、含小型機；A＝高、C＝低", f"{L4} 下游取數!C{SHIP[y]['r']}:E{SHIP[y]['r']}（SHIP_{y}）", "Derived",
            f"In ship_fy{str(y)[2:]}_C／_B／_A → PL 人形子列", "一致（照取）") for y in range(2026, 2033)]
    rec += [("每台人形電池容量（低／基準／高）", "4", f"{QK[1]}／{QK[2]}／{QK[3]}", "kWh/台", "全尺寸", f"{L4} 下游取數!C{QK[0]}:E{QK[0]}（Q_BATTERY_KWH）", "Derived（線 4）", "In hum_kwh", "一致（照取）"),
            ("人形電池包每 kWh 價格（低／基準／高）", "4", f"{PK[1]}／{PK[2]}／{PK[3]}", "美元/kWh", "全尺寸", f"{L4} 下游取數!C{PK[0]}:E{PK[0]}（P_BATTERY_KWH）", "Derived（線 4）", "In hum_usd", "一致（照取）")]
    rec += [(f"美國 Robotaxi 年新增車輛 {y}（低／基準／高）", "1", f"{f0(RTV[y]['C'])}／{f0(RTV[y]['B'])}／{f0(RTV[y]['A'])}", "台", "美國；擴車＋汰換", f"{L1} 下游取數!C{RTV[y]['r']}:E{RTV[y]['r']}（RT_VEH_ADDS_{y}）", "Derived",
             f"In rt_fy{str(y)[2:]}_C／_B／_A → PL Robotaxi 子列（中間年度幾何內插）", "一致（照取）；內插為自設") for y in (2027, 2030, 2035)]
    rec += [("出貨口徑 × 容量口徑（人形）", "4", "全球出貨（含小型機）× 全尺寸容量", "—", "線 4 沒有全球平均每台電池容量", L4 + " 下游取數（無此列）", "Assumed", "PL 人形子列", "自設：兩者相乘偏高估（上限口徑）；子列規模極小，不另折減"),
            ("每台 Robotaxi 電池容量與每 kWh 價格", "1", "75 kWh（60–100）、100 美元（70–130）", "—", "線 1 沒有電池列", L1 + " 下游取數（無此列）", "Assumed", "In rt_kwh、rt_usd", "自設：線模型未建"),
            ("寧德時代在人形與 Robotaxi 電池的份額", "4／1", "人形 10／25／40%、Robotaxi 5／15／30%", "%", "線模型份額頁未列電池", "—", "Assumed", "shr_hum_*、shr_rt_*", "自設：線模型未建；公司未揭露"),
            ("共用零組件不重複合計", "6", "不含電池", "—", "線 6 說明頁第 3 點：合計不含運算、電池、結構件", L6 + " 說明!A14；下游取數!F24", "—", "無（線 6 沒有電池市場列）", "一致（線 6 未建電池，故讀線 4 與線 1）"),
            ("中國 Robotaxi、電動車、儲能電池需求", "1／3", "未取用", "—", "線 1 只含美國；智慧車線沒有電池容量或電池市場的下游取數", "physical_ai/lines/robotaxi、smart_car（下游取數）", "—", "既有營收以公司分部實績與成長區間建模", "自設：線模型沒有對應變數")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(rec) + 1
    RE.cell(i, 1, "實體 AI 分部比重（整家公司模型；第五批補充第 3 節）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "數值", "說明"]); i += 1
    for lab, f, note in (("人形機器人電池子列占 FY2030 合併營收（情境 B）", f"=Val!B{r_hum}", "模型輸出，非獨立證據；公司未揭露人形相關營收"),
                         ("Robotaxi 電池子列（美國）占 FY2030 合併營收（情境 B）", f"=Val!B{r_rtx}", "模型輸出；中國 Robotaxi 車隊不在線 1 範圍"),
                         ("實體 AI 兩條子列合計占 FY2030 合併營收（情境 B）", f"=Val!B{r_pai}", "其他實體 AI 電池需求（無人機、倉儲機器人等）：未揭露"),
                         ("兩條子列占 FY2030 營業利益（情境 B；占估值比重的代理）", f"=Val!B{r_paiop}", "本模型不做分部加總估值；以營業利益占比代理占估值比重"),
                         ("動力電池系統占 FY2026 合併營收（情境 B）", f"=Val!B{r_pws}", "電動車為主；評等主要由本分部與儲能決定"),
                         ("儲能電池系統占 FY2026 合併營收（情境 B）", f"=Val!B{r_ess}", "電網、工商業、資料中心儲能；非實體 AI（第五批補充第 3 節：儲能不計入實體 AI）"),
                         ("淨現金＋長期投資 − 非控制權益 − 客戶預收款占現價", f"=Val!B{r_ncs}", "非營業資產；非實體 AI")):
        RE.cell(i, 1, lab); RE.cell(i, 2, f).number_format = "0.000%"; RE.cell(i, 3, note); i += 1
    RE.cell(i, 1, "結論：實體 AI（人形機器人電池、美國 Robotaxi 電池）占合併營收與估值都遠低於 1%；公司未揭露任何實體 AI 相關營收。評等主要由動力電池與儲能的毛利率、營收成長，以及同業企業價值倍數取法決定，不由實體 AI 決定。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("電池消費稅（2026-09 起 2%、2027-09 起 4%）與出口退稅取消（2027-01 起）", "是（H 節：稅率 × 課稅營收 ×（1 − 轉嫁比例））", "公司未給轉嫁比例；稅基：新浪財經〔2026-09-02〕轉述稅務總局問答，儲能系統屬成套電力設備不課稅，但電芯仍在出廠環節課稅；模型以動力與儲能營收全額計，對儲能系統業務偏保守", "稅金及附加 ÷ 營收、季度毛利率、客戶調價公告"),
             ("動力電池與儲能價格戰，毛利率持續下滑（2026 上半年動力 20.6%，較 FY2025 降 3.2 個百分點）", "是（分部毛利率情境）", "單價與原料成本未揭露", "各季合併毛利率、半年報分部毛利率、碳酸鋰價格"),
             ("海外關稅與政策（美國、歐洲對中國電池的限制）", "部分（尾端事件：既有動力與儲能營收一次性 −15%）", "海外營收占約三成；各國政策時點不可預測", "美國關稅與 FEOC 規則、歐洲反補貼調查、海外工廠進度"),
             ("產能擴張（在建約 764 GWh）後稼動率下降", "部分（資本支出比率與毛利率區間）", "稼動率只在半年報揭露", "半年報產能利用率（2026 上半年 94.9%）"),
             ("應付債券大增（2025 年底 34 億 → 2026-09-30 527 億元）", "是（列入有息債務）", "三季報說明為新發中期票據及公司債券，不是可轉換債", "債券發行公告"),
             ("股東回饋：特別股利與 200–400 億元註銷式回購", "部分（股利支付率；回購不計）", "回購為上限區間，執行量不確定", "回購進度公告"),
             ("長期股權投資帳面（728 億元）與可變現價值差異", "是（低案設 0）", "多為非上市與聯營企業", "年報附註"),
             ("實體 AI（人形機器人、Robotaxi）電池營收規模與時點", "是（兩條命題子列，份額區間）", "公司未揭露；結論不靠它", "人形客戶量產公告、Robotaxi 車隊電池供應商"),
             ("H 股與 A 股價差（市值以 A 股價格計全部股數）", "否", "H 股報價不在收盤檔", "3750.HK 收盤價")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([AR25, AR24, Q326, FN25, H126, SAQ, SAA, MSC, PCA, YCL, CNRF, DAMO,
                            L4 + "（下游取數）", L1 + "（下游取數）", L6 + "（說明頁：合計不含電池）",
                            "physical_ai/lges/、physical_ai/samsung_sdi/（同業個股模型；只讀其 In 頁與情境 B FY2027 EBITDA）",
                            "physical_ai/map/profiles/300750.md（公司檔案；背景）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"寧德時代 CATL（300750.SZ）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-07（財報為 2026 年第三季報告，2026-10-21 公告；資產負債表 2026-09-30）；成品日 2026-12-30；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 人民幣）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：寧德時代的股價由兩件事決定：電池恢復課徵消費稅、出口退稅取消與價格競爭之後還能留下多少利潤，以及儲能（電網與資料中心）能否持續高成長；公司持有大量淨現金。市場擔心前者；模型在毛利率停在第三季水準、一半新稅負由公司吸收的假設下仍高於現價，但「強力」這一級靠人民幣低利率下的低折現率。人形機器人與 Robotaxi 電池（實體 AI）目前規模極小，是選擇權而非承重項"
    RD["A4"] = (f'="在動力電池毛利率 FY2027 "&TEXT(gmn_pw_B,"0.0%")&"（FY2029 起 "&TEXT(gml_pw_B,"0.0%")&"）、儲能毛利率 FY2027 "&TEXT(gmn_es_B,"0.0%")&"、新增稅負轉嫁 "&TEXT(tx_pass_B,"0%")&"、FY2027 動力營收年增 "&TEXT(gnx_pw_B,"+0%;-0%")&"、儲能 "&TEXT(gnx_es_B,"+0%;-0%")&"、Comparable 倍數 "&TEXT(Val!B{r_mul},"0.0")&" 倍（同業 3 家 EV/EBITDA 中位數 × FY2028 EBITDA）、WACC "&TEXT(wacc,"0.00%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0.00")&" 人民幣（DCF "&TEXT(Val!B{r_dcft},"#,##0.00")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億人民幣）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 人民幣。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。改用 LG Energy Solution 的 EV/EBITDA（"&TEXT(evm_lges,"0.0")&" 倍）時加權目標價 "&TEXT(Val!B{r_na},"#,##0.00")&" 人民幣（"&TEXT(Val!B{r_nau},"+0.0%;-0.0%")&"，"&Val!B{r_nar}&"）："&Val!B{r_flip}'
    RD["A6"] = "失效條件（可觀察）：合併毛利率連續兩季低於 19% 或回到 26% 以上；稅金及附加 ÷ 營收連兩季高於 3% 而毛利率沒有回升（代表稅負轉嫁不出去）；儲能營收年增連續兩季低於 15%；海外營收因關稅或政策單季年減；同業 EV/EBITDA 的分布明顯移動"
    RD["A7"] = "範圍：讀線 4（人形出貨、每台電池容量、每 kWh 價格）與線 1（美國 Robotaxi 年新增車輛）；線 6（共用零組件）不計電池，故無市場列可讀；不讀 Siliconomics／Tokenomics／Wattonomics。實體 AI 相關營收占比極低，照建整家模型（第五批補充第 3 節）。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="命題回覆：問：毛利率下滑與擴產能否支持現價？答：毛利率取第三季附近水準、電池消費稅與出口退稅取消由公司自負一半後，情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.00")&" 元、EBITDA "&TEXT(Val!B{r_eb},"#,##0.0")&" 十億人民幣；扣除淨現金與長期投資後，現價隱含企業價值為 FY2027 EBITDA 的 "&TEXT(Val!B{r_pec},"0.0")&" 倍，同業中位數 "&TEXT(ev_med,"0.0")&" 倍；加權目標價 "&TEXT(Val!B{r_tp},"#,##0.00")&" 元，"&Val!B{r_rt}&"。問：實體 AI 有多重要？答：情境 B FY2030 人形與 Robotaxi 電池子列合計只占合併營收 "&TEXT(Val!B{r_pai},"0.000%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="實體 AI 比重（整家公司模型）：人形機器人與 Robotaxi 電池子列合計占 FY2030 合併營收 "&TEXT(Val!B{r_pai},"0.000%")&"、占營業利益 "&TEXT(Val!B{r_paiop},"0.000%")&"（占估值比重的代理）；公司未揭露任何實體 AI 相關營收。評等主要由動力電池（占 FY2026 營收 "&TEXT(Val!B{r_pws},"0%")&"）與儲能（"&TEXT(Val!B{r_ess},"0%")&"）的毛利率與成長決定；淨現金與投資（扣非控制權益）占現價 "&TEXT(Val!B{r_ncs},"0%")&"。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(tempfile.gettempdir(), "lo_catl")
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
                subprocess.run(["pkill", "-f", "lo_catl"]); continue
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
    d = tempfile.mkdtemp(prefix="catl_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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


BETA_B = statistics.median([0.67 * 0.47 + 0.33, 0.67 * statistics.median([0.98, 1.75, 0.87]) + 0.33])
EV_MED = statistics.median(EVM.values())
FXB = {"dom_sh": 1 - 87.1 / 276.917, "beta": BETA_B, "ev_med": EV_MED, "inv_v": 72.840531 + 11.824729 + 13.148849, "cash_x": 15.921477 + 2.669332}
FXLO = {"beta": BETA_B - 0.3, "ev_med": "=MIN(evm_lges,evm_sdi,evm_pana)"}   # 用公式：同業股價每週更新後，低高案跟著變
FXHI = {"beta": BETA_B + 0.3, "ev_med": "=MAX(evm_lges,evm_sdi,evm_pana)"}
CASES = ([(f"{fam}_{k}_B", f"{SEGN[k]}營收年增 {yl}（B）") for fam, yl in (("gh2", "2026 下半年"), ("gnx", "FY2027"), ("glt", "FY2028–32")) for k, _ in SEGS] +
         [(f"{fam}_{k}_B", f"{SEGN[k]}毛利率 {yl}（B）") for fam, yl in (("gmn", "FY2027"), ("gml", "FY2029 起")) for k, _ in SEGS] +
         [("q4gm_B", "2026 年第四季毛利率（B）"), ("tx_pass_B", "新增稅負轉嫁給客戶的比例（B）"), ("ct_sur", "消費稅附加稅費加成"), ("dom_sh", "課徵消費稅的營收比重"), ("exp_sh", "海外營收中由中國出口的比重"), ("q4ox", "2026 年第四季營業費用率"), ("tail_ev", "尾端事件：關稅、價格戰或客戶流失（動力與儲能既有營收）"),
          ("hum_kwh", "每台人形電池容量（線 4）"), ("hum_usd", "人形電池包每 kWh 價格（線 4）"), ("shr_hum_B", "人形機器人電池份額（B）"), ("ramp_fy27", "人形子列爬坡 FY2027"),
          ("rt_kwh", "每台 Robotaxi 電池容量"), ("rt_usd", "Robotaxi 電池每 kWh 價格"), ("shr_rt_B", "美國 Robotaxi 電池份額（B）"), ("fx_usd", "人民幣兌美元（子列換算）"),
          ("opex_r", "營業費用淨額 ÷ 營收"), ("nonop_q4", "2026 年第四季業外收支"), ("nonop_run", "業外收支淨額 FY2027 起"), ("tax_w", "有效稅率"), ("nci_k", "非控制權益損益比率"),
          ("da_fy26", "折舊攤銷 FY2026"), ("capex_fy26", "資本支出 FY2026"), ("dwc_fy26", "營運資金增加 FY2026"), ("fc_da", "折舊 ÷ 營收"), ("cx_near", "資本支出 ÷ 營收 FY2027–28"),
          ("cx_long", "資本支出 ÷ 營收 FY2029 起"), ("fc_wc", "營運資金 ÷ 營收增量"), ("payout", "股利支付率（FY2027 起）"), ("cash_x", "定期存款與定期存單計入"),
          ("inv_v", "長期投資帳面（低＝不計）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"),
          ("ev_med", "同業 EV/EBITDA 中位數"), ("rel_k", "相對倍數係數")])


def num(k, side):
    v = in_val(k, side)
    if side == "lo" and k in FXLO: return FXLO[k]
    if side == "hi" and k in FXHI: return FXHI[k]
    if side == "base" and k in FXB: return FXB[k]
    return v


def solve_batch(key, lo, hi, targets):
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
            if isinstance(b_, (int, float)) and not isinstance(v, str) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝" + ("" if isinstance(v, str) else f"{v:.4g}"), k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=(st if st[-1] != "＝" else st + f"{res[t]['_' + k]:.4g}"), key=k, **{a: b for a, b in res[t].items() if a[0] != "_"}) for t, d, st, k in meta]
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1   # 用換價後的現價
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    w9 = run_cases([("wacc9", {"wacc_adj": 0.09 - base["wacc"]})])["wacc9"]
    assert abs(w9["wacc"] - 0.09) < 1e-9, w9
    cases.append(dict(drv="WACC 改為 9%", set=f"wacc_adj＝{0.09 - base['wacc']:+.4f}（WACC {base['wacc']*100:.2f}% → 9.00%）", key="wacc_adj", **{k: w9[k] for k in ("tp", "dcf", "cmp", "up", "rt")}))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 2), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("gml_pw_B", in_val("gml_pw_B", "base"), 0.0, 0.36, "情境 B 動力電池系統毛利率 FY2029 起（其他不變，整本重算；情境 A／C 不動）"),
                                    ("wacc_adj", 0.0, -0.02, 0.25, "WACC 加減（三情境 DCF 同時改；其他不變，整本重算；基準 WACC 見 DCF 頁）"),
                                    ("ev_med", base["_ev_med"], 0.0, 20.0, "同業 EV/EBITDA 中位數（Comparable；DCF 不受影響）")):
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
    tmp = tempfile.mkdtemp(prefix="catlf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"catl-{VER}-{fingerprint()}"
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
        f = wbf["Val"].cell(VR["gate"], 2 + j).value
        v = wbv["Val"].cell(VR["gate"], 2 + j).value
        ssum = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)$|:PL\d+\)$", f)) and abs(v - ssum) < 1e-6
        gate.append(f"{s} {f} ＝ {v:,.2f}（PL 五格相加 {ssum:,.2f}）{'相符' if ok else '不符'}")
        assert ok, (f, v, ssum)
    gate_txt = "；".join(gate); print("收支關卡公式", gate_txt)
    selfc = [wbv["DCF"][f"B{DR[s]['self']}"].value for s in SC]
    segs = [("Power battery systems", "動力電池系統營收", 316.506369), ("Energy storage battery systems", "儲能電池系統營收", 62.43982),
            ("Battery materials and recycling", "電池材料及回收營收", 21.860936), ("Battery mineral resources", "電池礦產資源營收", 5.978096), ("Others", "其他業務營收", 16.916612)]
    json.dump(dict(company="catl", ticker="300750.SZ", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=v, unit="十億人民幣", source=AR25) for n, l, v in segs],
                   sublines=[dict(parent="Power battery systems", labels=[LAB[0], LAB[1], LAB[2]])],
                   check_labels=[LAB[9], LAB[10]],
                   note="官方分部為年報按產品揭露的五類營收。PL 營收列直接用五個分部；動力電池系統之下分「既有產品」與「人形機器人電池」「Robotaxi 電池」兩條命題子列（FY2026 以前為 0），子列合計等於動力電池系統營收。季報不揭露分部；FY2026 分部值＝上半年實績＋下半年假設，礦產資源與其他業務以 FY2025 比重拆分。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    CHECKS = [["tools/in_layout/check_in_layout.py", X], ["tools/sens_coverage/check_sens_coverage.py", X, "--require-keycol"],
              ["tools/model_governance/check_governance.py", X], ["tools/model_governance/check_rating_gate.py", X, "--strict"],
              ["tools/model_governance/check_zero_rows.py", X], ["tools/model_governance/check_cached_values.py", X],
              ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", X]]
    results = []
    for cmd in CHECKS:
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        last = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        msg = (("通過" if rp.returncode == 0 else "失敗") + "：" + (last[0] if last else "")).replace(ROOT + "/", "")
        results.append((os.path.basename(cmd[0]), msg[:300])); print(cmd[0], rp.returncode, "\n".join(last[:12]))
    HT = X[:-5] + ".html"
    for cmd in (["physical_ai/catl/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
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
    write_readme(X, VR, PR, DR, bid, sens, revs, results, scan, gate_txt, selfc)


def write_readme(path, VR, PR, DR, bid, sens, revs, results, scan, gate_txt, selfc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"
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
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['ca'])))} | {f2(g(chr(66+i)+str(VR['cl'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.1f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    case = lambda key, suf: next(c for c in sens['cases'] if c['key'] == key and (suf is None or c['drv'].endswith(suf)))
    cC = case("w_C", None); cA = case("w_A", None); cPh = case("ev_med", "（高）"); cPl = case("ev_med", "（低）"); cW9 = next(c for c in sens['cases'] if c['drv'] == 'WACC 改為 9%')
    cG = case("gml_pw_B", "（低）"); cGh = case("gml_pw_B", "（高）"); cE = case("gml_es_B", "（低）"); cEh = case("gml_es_B", "（高）")
    cT = case("tail_ev", "（低）"); cI = case("inv_v", "（低）")
    tvs = D[f"B{DR['B']['tvs']}"].value; w0 = D["B7"].value
    YS = range(2023, 2033)
    chk = "\n".join(f"- `{n}`：{m}" for n, m in results)
    rf_ = inv("rf")
    flips = [c for c in sens['cases'] if c['rt'] != g(f"B{VR['rt']}")]
    txt = f"""# physical_ai/catl — 寧德時代 CATL（300750.SZ）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

深交所創業板上市（另有港交所 H 股 3750.HK）；報表與股價皆為人民幣（中國企業會計準則合併；金額十億人民幣）。本 README 的數字由 `build_catl.py` 從重算後的成品讀出產生，不手寫。本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`）。

**估值主要來自 DCF 腿（請先讀）：** 上檔 {pc(up)} 中 DCF 貢獻 {g(f"B{VR['a1']}")*100:+.1f} 個百分點；人民幣無風險利率 {inv('rf')*100:.2f}% 使 WACC 只有 {D['B7'].value*100:.2f}%，DCF 終值占情境 B 企業價值 {D[f"B{DR['B']['tvs']}"].value*100:.0f}%（超過 80%，已標示）。

**整家公司模型（第五批補充第 3 節）：** {RD['A9'].value.replace('實體 AI 比重（整家公司模型）：', '')}

**本版沒有做的部分（證據到哪裡判斷到哪裡）：** 公司未揭露任何機器人、Robotaxi 或其他實體 AI 電池營收（查過：2025 年度業績公告、2024 年年報、2026 年第三季報告、2026 半年報新聞摘要），實體 AI 兩條子列全部由線模型變數與 Assumed 份額推得；季報不揭露分部，FY2026 分部值為上半年實績加下半年假設；分部只揭露毛利率、不揭露營業利益，分部之下沒有出貨量（GWh）× 單價的拆分；上半年分部營收已與公司半年報核對；FY2023 資本支出、營運資金變動與分部毛利率未取得；定期存款取上半年底附註值（第三季報告沒有組成）；半年報把礦產資源併入「材料及回收」188.11 億元，材料與礦產之間的拆分有偏，合計不受影響；同業樣本 3 家（LG Energy Solution、Samsung SDI 為本專案模型的情境 B 預估，Panasonic 為整家公司口徑），中國電池同業（億緯鋰能、中創新航、國軒高科）報價不在收盤檔、未納入；財報後券商目標價未查。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**讀法：** 現價 {f2(px)} 元為模型情境 B FY2026 EPS 的 {g(f"B{VR['pe0']}"):.1f} 倍、FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍；淨現金與長期投資（扣非控制權益與客戶預收款）每股 {f2(g(f"B{VR['nc']}"))} 元，占現價 {g(f"B{VR['ncs']}")*100:.0f}%。扣除後，現價隱含企業價值為情境 B FY2027 EBITDA（{g(f"B{VR['eb']}"):,.1f} 十億人民幣）的 {g(f"B{VR['pec']}"):.1f} 倍。同業 EV/EBITDA（{str(inv('px_date'))[:10]} 企業價值 ÷ FY2027 前瞻 EBITDA）：LG Energy Solution {inv('evm_lges'):.1f} 倍、Samsung SDI {inv('evm_sdi'):.1f} 倍、Panasonic {inv('evm_pana'):.1f} 倍，中位數 {inv('ev_med'):.1f} 倍。DCF（WACC／ke／g／RONIC＝{g(f"B{VR['wk']}")}）單獨為 {f2(dcf)} 元（{pc(dcf/px-1)}）：人民幣無風險利率 {rf_*100:.2f}% 使 WACC 低、永續成長率也被壓到 {rf_*100:.2f}%，終值占情境 B 企業價值 {tvs*100:.0f}%。結論主要建立在 Assumed 的分部毛利率與營收成長、Derived 的同業倍數中位數（三家都不是中國同業）與 Verified 的淨現金上；實體 AI 子列（情境 B FY2030 占營收 {g(f"B{VR['pai']}")*100:.3f}%）不是承重項。

**證據邊界：** (1) 動力電池長期毛利率：{inv('gml_pw_B')*100:.1f}% 取 {inv('gml_pw_C')*100:.1f}%／{inv('gml_pw_A')*100:.1f}% 時加權目標價 {f2(cG['tp'])}（{cG['rt']}）／{f2(cGh['tp'])}（{cGh['rt']}）。(2) 儲能長期毛利率：{inv('gml_es_B')*100:.1f}% 取 {inv('gml_es_C')*100:.1f}%／{inv('gml_es_A')*100:.1f}% 時 {f2(cE['tp'])}（{cE['rt']}）／{f2(cEh['tp'])}（{cEh['rt']}）。(3) 同業倍數：中位數改用最低（{min(EVM.values()):.1f} 倍）／最高（{max(EVM.values()):.1f} 倍）時 {f2(cPl['tp'])}（{cPl['rt']}）／{f2(cPh['tp'])}（{cPh['rt']}）；哪一家最能代表寧德時代，現有證據分不出來（不是沒找到，是資料的性質）。(4) 只看情境 C：{f2(cC['tp'])} 元（{pc(cC['tp']/px-1)}，{cC['rt']}）；只看情境 A：{f2(cA['tp'])} 元（{pc(cA['tp']/px-1)}，{cA['rt']}）。(5) 尾端事件（既有動力與儲能營收 −15%）：{f2(cT['tp'])}（{cT['rt']}）；長期投資帳面不計：{f2(cI['tp'])}（{cI['rt']}）。(6) WACC 改為 9% 時（整本重算）：加權目標價 {f2(cW9['tp'])} 元（{pc(cW9['tp']/px-1)}），評等 {cW9['rt']}。全部 {len(sens['cases'])} 個敏感度案例中有 {len(flips)} 個使評等改變；{"基準評等屬「不穩健」（區間端點會翻轉評等）" if flips else "評等在全部案例中不變"}。DCF 終值自洽檢查：{"／".join(selfc)}。

## 估值（評價日 2026-12-31；目標時點約 12 個月；人民幣）
| 情境 | DCF（推到 12 個月後，扣期間股利） | Comparable（進加權；同業 EV/EBITDA 中位數 × FY2028 EBITDA） | Comparable（對照：LG Energy Solution 倍數） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，十億人民幣） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 元**（DCF {f2(dcf)}、Comparable {f2(cmp_)}），現價 {f2(px)}（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- WACC 改為 9% 時的目標價與評等（Sens 頁敏感度案例「WACC 改為 9%」，整本重算）：加權目標價 **{f2(cW9['tp'])} 元**（DCF {f2(cW9['dcf'])}），上檔 {pc(cW9['tp']/px-1)}，估值評等 **{cW9['rt']}**（基準 WACC {w0*100:.2f}%）。
- 方法：DCF 標準版 FCFF 50%＋Comparable 50%。Comparable＝（同業 3 家 EV/EBITDA 中位數 {inv('ev_med'):.2f} 倍 × 相對倍數係數 {inv('rel_k'):.2f}（未調整：缺同期歷年倍數）× 各情境 FY2028 EBITDA（核心營業利益＋折舊攤銷）＋ 淨現金 ＋ 長期投資帳面 − 非控制權益帳面 − 客戶預收款）÷ 股數。**Comparable 取用年度：FY2028**（目標價是評價日 12 個月後的價格，前瞻倍數要乘那個時點往後 12 個月的盈餘，約等於 FY2028；第一輪用 FY2027，比 DCF 少算一年；若仍用 FY2027，同業法為 {f2(g(f"B{VR['y27']}"))}、加權目標價 {f2(g(f"B{VR['y27t']}"))} 元）。
- 同業口徑（與 lges、samsung_sdi 模型統一）：EV/EBITDA，分子 {str(inv('px_date'))[:10]} 收盤企業價值、分母 FY2027 前瞻 EBITDA。LG Energy Solution、Samsung SDI 一律用該兩個模型 In 頁的同一組數字 ÷ 其情境 B FY2027 EBITDA（Samsung SDI 扣三星顯示持股）；Panasonic 沿用兩個模型的同一公式（資料商企業價值按收盤調整、資料商 EBITDA 預估，整家公司口徑）。報價日未取得（收盤檔沒有，不納入中位數）：億緯鋰能 300014.SZ、中創新航 3931.HK、國軒高科 002074.SZ；比亞迪 1211.HK 有報價但為整車與電池合併，不是純電池同業，不納入。同業都採 K-IFRS 或日本會計口徑，寧德時代為中國會計準則，EBITDA 定義未逐項調整。
- DCF 的股權價值＝EV＋淨現金（{D['B10'].value:,.1f}：現金及約當現金 {inv('cash_v'):,.1f}＋定期存款與存單 {inv('cash_x'):,.1f}＋交易性金融資產 {inv('sti_v'):,.1f} − 有息借款 {inv('debt_v'):,.1f} − 租賃 {inv('lease_v'):,.1f}）＋長期投資帳面 {inv('inv_v'):,.1f} − 非控制權益帳面 {inv('nci_v'):,.1f} − 客戶預收款 {inv('adv_v'):,.1f}＋Stub；每股價值推到 12 個月後再扣期間股利 {inv('dps_tgt'):.2f} 元（FY2025 全年股利，含特別股利）。隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；加權目標價隱含 EV/EBITDA {g(f"B{VR['pe2']}"):.1f} 倍。

## 營收與標準損益（情境 B，十億人民幣；FY2023–25 實績、FY2026＝上半年分部實績與前三季損益實績＋其餘假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 動力電池系統 | {yr('B','c_pw')} |
| 　其中人形機器人電池（命題子列） | {yr('B','hum','{:,.3f}')} |
| 　其中 Robotaxi 電池（命題子列，美國） | {yr('B','rtx','{:,.3f}')} |
| 儲能電池系統 | {yr('B','c_es')} |
| 電池材料及回收 | {yr('B','c_mt')} |
| 電池礦產資源 | {yr('B','c_mn')} |
| 其他業務 | {yr('B','c_ot')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 電池消費稅與出口退稅取消（公司自負） | {yr('B','txc')} |
| 營業利益（核心） | {yr('B','op')} |
| 業外收支淨額 | {yr('B','nonop')} |
| 稅後淨利（歸屬母公司） | {yr('B','ni')} |
| EPS（人民幣） | {yr('B','eps','{:,.2f}')} |
| EBITDA | {yr('B','ebitda')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |

- 營業利益為「核心」口徑：中國會計準則的營業利潤扣除財務收支（淨利息收入）、投資收益與公允價值變動；這些項目放在業外。FY2027 起毛利＝各分部營收 × 分部毛利率，營業利益＝毛利 − 營業費用率 × 營收 − 新增稅負中公司自負的部分。
- FY2023 為 2024 年報重編數（保證類質量保證改列營業成本）；FY2023 的公允價值變動、信用減值與營業外收支未取得，併入營業費用淨額。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 分部營收年增（情境 A／B／C）：2026 下半年 動力 +40%／+30%／+20%、儲能 +90%／+70%／+50%；FY2027 動力 +28%／+18%／+8%、儲能 +55%／+35%／+15%；FY2028–32 每年 動力 +15%／+10%／+3%、儲能 +28%／+18%／+6%；材料、礦產與其他見 In 頁。全部 Assumed。
- 分部毛利率（A／B／C）：動力 FY2027 21%／19%／17%、FY2029 起 22%／19%／15.5%（FY2025 23.84%、2026 上半年 20.63%、第三季推算約 17.4%）；儲能 FY2027 25%／22%／18%、FY2029 起 25%／21%／16%（FY2025 26.71%、2026 上半年 23.96%）。2026 年第四季毛利率 22.2%／20.7%／19.2%（基準＝第三季實績）。
- 電池稅制（v0.2 新增）：消費稅 FY2027 平均 {inv('ct_27')*100:.2f}%、FY2028 起 4%，附加稅費加成 {inv('ct_sur'):.2f} 倍，課稅營收占 {inv('dom_sh')*100:.0f}%；出口退稅再失去 6 個百分點，影響海外營收中由中國出口的 {inv('exp_sh')*100:.0f}%；轉嫁比例 75%／50%／25%（Assumed；公司只說與客戶共同分擔、比例「現在很難講」）。儲能系統不在課稅範圍、電芯仍課稅（新浪財經轉述稅務總局問答 https://finance.sina.com.cn/stock/relnews/cn/2026-09-02/doc-iniqmshu1407332.shtml ），模型以電池營收全額計，偏保守。公司把第三季毛利率下滑的主因歸於低附加價值項目占比提高，不是稅：若第四季產品組合回復，毛利率假設偏低。
- 實體 AI 子列：線 4 全球人形出貨 × 每台 {inv('hum_kwh')} kWh × {inv('hum_usd'):.0f} 美元／kWh × 份額 40%／25%／10% × 爬坡；線 1 美國 Robotaxi 年新增車輛 × 75 kWh × 100 美元／kWh × 份額 30%／15%／5%；匯率 {inv('fx_usd'):.4f}。
- 損益：營業費用淨額 ÷ 營收 {inv('opex_r')*100:.1f}%、業外每年 {inv('nonop_run'):.0f}、稅率 {inv('tax_w')*100:.0f}%、非控制權益 {inv('nci_k')*100:.0f}%。
- 現金流：FY2026 折舊 {inv('da_fy26'):.0f}、資本支出 {inv('capex_fy26'):.0f}、營運資金增加 {inv('dwc_fy26'):.0f}；FY2027 起折舊 ÷ 營收 {inv('fc_da')*100:.1f}%、資本支出 ÷ 營收 FY2027–28 {inv('cx_near')*100:.0f}%、FY2029 起 {inv('cx_long')*100:.0f}%、營運資金 ÷ 營收增量 {inv('fc_wc')*100:.0f}%；股利 FY2026 {inv('div_fy26'):.1f}（已宣告），FY2027 起支付率 {inv('payout')*100:.0f}%；回購不計。
- 折現：rf {rf_*100:.2f}%、β {inv('beta'):.3f}、ERP 5%、CRP {inv('crp')*100:.2f}%、g＝MIN(3%, rf)、RONIC＝WACC。股數 {inv('sh_v'):,.2f} 百萬股（期末股本扣回購專戶）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 動力電池毛利率（gmn_pw、gml_pw） | 半年報與年報分部毛利率；各季合併毛利率；碳酸鋰價格 |
| 儲能毛利率與成長（gmn_es、gml_es、gnx_es、glt_es） | 半年報與年報儲能營收與毛利率；儲能出貨（GWh）；海外儲能訂單 |
| 動力電池成長（gh2_pw、gnx_pw、glt_pw） | 動力電池銷量（GWh）、全球電動車電池使用量份額（SNE Research） |
| 同業 EV/EBITDA 中位數（ev_med，Derived） | LG Energy Solution、Samsung SDI 模型的 FY2027 EBITDA 與股價；Panasonic 預估修正；中國電池同業報價能否取得 |
| 營業費用率（opex_r） | 各季銷售、管理、研發費用與減值損失 |
| 實體 AI 份額（shr_hum、shr_rt） | 公司是否揭露機器人或 Robotaxi 電池客戶與營收 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。重判觸發：2026 年報（約 2027-03，分部毛利率與股利方案）、2027 年第一季報、海外關稅政策變動、同業倍數明顯變動。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。g_cap 不列：rf 低於其低值，g 恆等於 rf。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 4（人形，v0.5）：全球人形出貨 2026–2032 低／基準／高（下游取數 SHIP_2026–SHIP_2032 的 C／D／E 欄）→ ship_fy26–ship_fy32 的情境 C／B／A；每台電池容量（Q_BATTERY_KWH）與每 kWh 價格（P_BATTERY_KWH）→ hum_kwh、hum_usd。全部照取。
- 線 1（Robotaxi，v0.3）：美國 Robotaxi 年新增車輛 RT_VEH_ADDS_2027／2030／2035（C／D／E 欄）→ rt_fy27／30／35 的情境 C／B／A；中間年度幾何內插（自設）。
- 與線模型不一致或線模型沒有的（自設）：人形出貨含小型機 × 全尺寸電池容量（上限口徑）；Robotaxi 每車電池容量與每 kWh 價格、寧德時代在兩條子列的份額（線模型未建，Assumed）；線 1 只含美國，中國 Robotaxi 未計。
- 線 6（共用零組件，v0.3）不重複合計不含電池（說明!A14），沒有電池市場列可讀。

## 限制與未取得資料
- 未找到或未取得：任何實體 AI 相關營收（公司未揭露）；季度分部營收；分部營業利益；FY2023 資本支出、營運資金變動與分部毛利率；2026 年第三季底定期存款組成（用上半年底值；應付債券 527 億元依三季報為新發中期票據與公司債券，不是可轉換債）；有息負債本金（用帳面值）；2025 年末期股利實際發放總額；財報後券商目標價；H 股收盤價；中國電池同業報價。
- 本輪未查（成本考量）：寧德時代 β 第二個獨立來源（以同業中位數作第二來源）；rf 沿用 2026-11-05 跨模型值（逾期）。
- DCF 為本模型自寫，公式與 `docs/plan/個股DCF標準規格.md` 相同；NOPAT 依 v1.1 虧損年度不認列稅盾（本模型各年皆為正）。

## 核對結果（建置時自動執行）
{chk}
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{scan}
- 收支關卡公式（第四批補充 7）：{gate_txt}

## 檔案
- `build_catl.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，並跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.4（2026-12-31）：同業法的淨現金推到目標時點，和所乘營收（或 EBITDA）同一時點（標準規格 v1.1.5）：加第四季與 FY2027 的模型自由現金流與稅後業外、扣股利；原本停在評價日。營運假設與現金流折現未改。
- v0.3（2026-12-30）：依外部稽核修正資產負債項目，營運假設未改。補計非受限定期存款與存單 18.6、其他權益工具投資 13.1；補扣融資性長期應付款 1.5；客戶預收款改用第三季底 4.17（原為 2025 年底 4.48）；人民幣兌美元接上每週換價（原停在 11-20）；上半年分部營收與公司半年報核對；三條線模型引用換到最新版（用到的數值相同）。現價 206.71；加權目標價 413.63、上檔 +100.1%、估值評等 強力買進；同一收盤下前版為 395.89、+91.8%、強力買進。
- v0.2（2026-12-24）：納入電池消費稅與出口退稅取消（v0.1 漏列）；第四季毛利率改用第三季實績 20.7%（原 22.5%）；動力電池毛利率 FY2027 20.5% → 19%、FY2029 起 20% → 19%；營業費用率 8.0% → 7.5%（2026 前三季 7.4%，消費稅另列）；同業比較法改乘 FY2028 EBITDA（與 DCF 同一時點）。加權目標價 395.89、上檔 +91.8%、估值評等 強力買進。
- v0.1（2026-12-07）：初版（以 12 月 23 日收盤 209.72 計：加權目標價 444.97、上檔 +112.2%、強力買進）。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--finish":
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        finish(sens, sens["revs"])
    elif len(sys.argv) > 1 and sys.argv[1] == "--probe":
        r = run_cases([("base", {})]); print(r)
    else:
        main()
