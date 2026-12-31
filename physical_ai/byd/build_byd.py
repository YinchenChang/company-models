# 比亞迪 BYD（1211.HK）個股模型 v0.3 — AI實體應用 Project（線 2 智慧車：智慧車車廠）
# 用法：python3 physical_ai/byd/build_byd.py            → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、segments.json、sens.json
#       python3 physical_ai/byd/build_byd.py --raw OUT  → 只寫一本（讀環境變數 BYD_OVERRIDE 的 JSON 覆寫 In 頁基準值），供重算
#       python3 physical_ai/byd/build_byd.py --readme   → 只依現有成品與 sens.json 重產 README.md（核對結果寫入 checks.txt 後用）
# 會計年度＝曆年（12 月決算；中國企業會計準則，港股與 A 股同一套財報）。金額百萬人民幣；銷量台；每台汽車分部營收萬人民幣；
# 股數百萬股（A 股＋H 股合計）；EPS 人民幣；股價、目標價港元（H 股；以收盤檔 HKD=X ÷ CNY=X 換算）。
# 結構：README、In、Hist、PL（三情境：命題模組 國內零售 × 國內份額＋海外銷量 → 銷量 × 每台汽車分部營收 → 官方分部 → 標準損益表 → 現金流）、
#       DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數（中國乘用車國內零售、城市 NOA 滲透率）於建置時讀線模型 physical_ai/lines/smart_car/dist/ 版號最新一份的「下游取數」頁，寫成 In 頁常數並記錄儲存格。
# DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, re, subprocess, shutil, hashlib, tempfile, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.4"
DATE = "20261231"
NAME = f"{DATE}_比亞迪個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
LINE_REL = "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx"   # 版號最新（第五批補充第 1 節第 3 條）
LINE = os.path.join(ROOT, LINE_REL)
CSV = "physical_ai/data/closes2_20261109_20261120.csv"

# ---------------- 出處 ----------------
Q3 = "公司 2026 年第三季報告（深交所／巨潮資訊，2026-10-30；未經審計）https://static.cninfo.com.cn/finalpage/2026-10-30/1225641442.PDF"
H126 = "公司 2026 年半年度報告（深交所／巨潮資訊，2026-08-29）https://static.cninfo.com.cn/finalpage/2026-08-29/1225531849.PDF"
AR25 = "公司 2025 年年度報告（深交所，2026-03-28）https://disc.static.szse.cn/disc/disk03/finalpage/2026-03-28/f5cdbdbf-b138-4e83-8c6d-5a7eecb9e670.PDF"
FS24 = "公司 2024 年度審計財務報表（巨潮資訊，2025-03-25；收入分解附註含 2023 比較期）https://static.cninfo.com.cn/finalpage/2025-03-25/1222881497.PDF"
SAI = "stockanalysis.com 比亞迪年度與季度損益表（資料商轉 S&P Global；人民幣百萬）https://stockanalysis.com/quote/hkg/1211/financials/income-statement/"
SAC = "stockanalysis.com 比亞迪現金流量表（資料商；人民幣百萬）https://stockanalysis.com/quote/hkg/1211/financials/cash-flow-statement/"
SAS = "stockanalysis.com 比亞迪統計頁（資料商；頁面 2026-12-05）https://stockanalysis.com/quote/hkg/1211/statistics/"
YB = "Yahoo Finance 1211.HK 摘要頁（β 5 年月資料；頁面快照約 2024-04，逾期）https://finance.yahoo.com/q?s=1211.hk"
CEV = "CnEVPost 2026-12-01 比亞迪 11 月銷量（轉述公司產銷快報）https://cnevpost.com/2026/12/01/byd-nev-sales-nov-2026/"
YCL = f"Yahoo Finance 日線 2026-11-20 收盤（{CSV}）"
CNRF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與理想、小鵬、速騰聚創等中國模型同一取值，跨模型一致；逾期：與股價基準日相差逾 2 個交易日）"
DAMO = "Damodaran Country Risk Premium（2026-01）：China 0.91%（與其他中國模型同值）"
LIM = "physical_ai/li_auto/dist/20261129_理想汽車個股模型_v0.1.xlsx"
XPM = "physical_ai/xpeng/dist/20261129_小鵬汽車個股模型_v0.1.xlsx"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
LM = "線模型（本專案；立場：無外部誘因，但輸入多為產業媒體 Interested-party）"


# ---------------- 線模型「下游取數」讀值 ----------------
def read_line():
    wb = openpyxl.load_workbook(LINE, data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(3, ws.max_row + 1):
        a, y = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a is None or not isinstance(y, int): continue
        out[(a, y)] = dict(row=r, lo=ws.cell(r, 3).value, b=ws.cell(r, 4).value, hi=ws.cell(r, 5).value, unit=ws.cell(r, 6).value)
    return out
LN = read_line()
def ln(name, y): return LN[(name, y)]
def lref(name, y, col): return f"下游取數!{col}{ln(name, y)['row']}"
PEN = "中國城市 NOA 滲透率"; CNT = "中國城市 NOA 新車數"
def mkt(y, v): return ln(CNT, y)[v] / ln(PEN, y)[v]

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

VOL9 = "4121914-490168-500170"
sec("A. FY2026 錨點：前三季實績（Hist 頁）＋ 第四季（10、11 月實績銷量＋12 月假設；公司不給營收指引）")
inp("vol_9m26", "2026 年 1–9 月銷量（1–11 月累計 − 10 月 − 11 月）", "台", None, f"={VOL9}", None, "Derived",
    CEV + "：1–11 月 4,121,914、10 月 490,168、11 月 500,170", "第三季 1,323,065（7 月 419,211＋8 月 440,293＋9 月 463,561，同來源）", CO)
inp("vol_q3", "2026 年第三季銷量", "台", None, "=419211+440293+463561", None, "Interested-party", CEV, "公司月度產銷快報", CO)
inp("vol_oct", "2026 年 10 月銷量", "台", None, 490168, None, "Interested-party", CEV, "", CO)
inp("vol_nov", "2026 年 11 月銷量", "台", None, 500170, None, "Interested-party", CEV, "年增 4.2%", CO)
inp("vol_dec", "2026 年 12 月銷量（假設）", "台", 460000, 500000, 540000, "Assumed", "10 月 490,168、11 月 500,170（" + CEV + "）", "基準約等於 11 月；低／高 ±4 萬台")
inp("ovs_11m", "2026 年 1–11 月海外銷量", "台", None, 1685988, None, "Interested-party", CEV + "：1–11 月海外 1,685,988（年增 84.7%）；10 月 170,194、11 月 172,834", "公司口徑「海外」含出口與海外工廠", CO)
inp("ovs_dec", "2026 年 12 月海外銷量（假設）", "台", 150000, 170000, 190000, "Assumed", "10 月 170,194、11 月 172,834", "")
inp("rpv_q4", "第四季每台全公司營收相對第三季的變動", "%", -0.05, 0.0, 0.03, "Assumed",
    "第三季全公司營收 221,488 ÷ 銷量 1,323,065 ＝ 16.7 萬人民幣（Derived；含手機部件）", "海外占比上升拉高每台營收、國內價格競爭壓低；無指引")
inp("gm_q4", "2026 年第四季毛利率（全公司）", "%", 0.165, 0.18, 0.195, "Assumed", Q3 + "；" + SAI + "：第一季 18.8%、第二季 18.9%、第三季 18.0%（Derived）", "公司不給指引")
inp("ox_q4", "2026 年第四季營業費用（銷管＋研發＋其他）相對第三季的變動", "%", 0.0, 0.15, 0.30, "Assumed", SAI + "：第三季毛利 39,887 − 營業利益 14,418 ＝ 25,469；2025 年第四季營業費用（毛利 − 營業利益）31,041 較第三季 24,362 高 27%（Derived）", "第四季費用季節性偏高；基準取去年增幅約一半")
inp("ocf_9m", "2026 年 1–9 月營業現金流", "百萬人民幣", None, 54469.572, None, "Verified", Q3 + "：經營活動產生的現金流量淨額 54,469,572 千元", "")
inp("cx_9m", "2026 年 1–9 月資本支出（購建固定資產、無形資產和其他長期資產支付的現金）", "百萬人民幣", None, 87379.038, None, "Verified", Q3, "2025 年同期 114,933")

sec("B. 命題模組：汽車分部營收＝（中國乘用車國內零售〔線模型〕× 比亞迪國內份額 ＋ 海外銷量）× 每台汽車分部營收；汽車分部毛利率決定損益")
for s, v in (("A", "hi"), ("B", "b"), ("C", "lo")):
    for y, k in ((2026, "mkt_fy26"), (2030, "mkt_fy30")):
        withrng = (s == "B" and y == 2030)
        col = {"hi": "E", "b": "D", "lo": "C"}[v]
        inp(f"{k}_{s}", f"情境 {s}：中國乘用車國內零售 {y}（線模型{'高' if s == 'A' else '基準' if s == 'B' else '低'}值；城市 NOA 新車數 ÷ 滲透率）", "萬台",
            round(mkt(y, "lo"), 4) if withrng else None, f"={ln(CNT, y)[v]}/{ln(PEN, y)[v]}", round(mkt(y, "hi"), 4) if withrng else None, "Derived",
            f"{LINE_REL} {lref(CNT, y, col)} ÷ {lref(PEN, y, col)}（線 2 智慧車 v0.3）",
            "情境 A＝線模型高值、B＝基準、C＝低值；2027–2029 幾何內插，2031–2032 依同一年複合成長率外推（線模型下游取數無 2031–2032 年車數）" if not withrng
            else "敏感度低／高＝線模型低／高值", LM)
for s, v in (("A", 0.165), ("B", 0.145), ("C", 0.115)):
    inp(f"dshr_fy30_{s}", f"情境 {s}：比亞迪國內銷量占中國乘用車國內零售比重 FY2030（FY2027 起線性，FY2031–32 持平）", "%", 0.12 if s == "B" else None, v, 0.165 if s == "B" else None, "Assumed",
        "FY2026 約 15%（國內銷量＝總銷量 − 海外，÷ 線模型零售 1,830 萬台；Derived）", "公司國內銷量是批發口徑、含商用車，與零售口徑不完全一致；吉利、華為鴻蒙智行、小米、零跑在同價位競爭；插混銷量 2026 年 1–11 月年減 13%（" + CEV + "）")
for s, v in (("A", 3600000), ("B", 3000000), ("C", 2200000)):
    inp(f"ovs_fy30_{s}", f"情境 {s}：海外銷量 FY2030（FY2027 起幾何成長到此值，FY2031–32 持平）", "台", 2400000 if s == "B" else None, v, 3600000 if s == "B" else None, "Assumed",
        "FY2025 約 104.6 萬台（月表加總，" + CEV + "）；FY2026 約 186 萬台（1–11 月實績＋12 月假設）", "情境 C 約等於 2026 年水準再加兩成；關稅、海外工廠（匈牙利、土耳其、巴西等）投產進度未建模")
for s, v in (("A", 0.01), ("B", -0.01), ("C", -0.03)):
    inp(f"rpv_g_{s}", f"情境 {s}：每台汽車分部營收年變動 FY2027 起", "%/年", -0.03 if s == "B" else None, v, 0.01 if s == "B" else None, "Assumed",
        "汽車分部營收 ÷ 銷量：FY2023 16.0、FY2024 14.5、FY2025 14.1 萬人民幣（Hist 頁，Derived；分部含電池與其他產品外售）", "海外占比上升（單價較高）與國內價格競爭方向相反")
for s, v in (("A", 0.225), ("B", 0.205), ("C", 0.185)):
    inp(f"agm_{s}", f"情境 {s}：汽車分部毛利率 FY2027 起", "%", 0.185 if s == "B" else None, v, 0.225 if s == "B" else None, "Assumed",
        AR25 + "：FY2025 20.49%；" + FS24 + "：FY2024 22.30%（Derived）", "2026 年第三季推算 20.5%（全公司毛利 398.9 億，扣手機部件約 388 億 × 6.3%，÷ 汽車分部營收約 1,827 億；Derived），與 FY2025 相同，基準取此值；券商估第三季 21.5%、第二季 23.0%（21 世紀經濟報導〔2026-11-03〕引國聯民生 https://finance.eastmoney.com/a/202611033920445648.html）。2026-09 起恢復的電池消費稅（自用電池也課）估約占營收 0.5%，已由其他營業費用取 0%（前三季為 −0.47%）吸收")
inp("vm_sh", "汽車分部毛利率平移（三情境同加；只用於 Sens 與反解）", "pt", -0.02, 0.0, 0.02, "Assumed", "基準 0", "反解「支持現價所需的汽車分部毛利率」用")
for y in (2026, 2027, 2028, 2030, 2032):
    inp(f"noa_pen_fy{y % 100}", f"中國城市 NOA 滲透率 {y}（線模型基準）", "%", None, ln(PEN, y)["b"], None, "Derived",
        f"{LINE_REL} {lref(PEN, y, 'D')}（建議讀者含比亞迪）", f"線模型低／高 {ln(PEN, y)['lo']:.3f}／{ln(PEN, y)['hi']:.3f}；2029、2031 線性內插；三情境同用基準值", LM)
inp("noa_k", "城市 NOA 普及對汽車分部毛利率的壓力係數（毛利率下降 pt ÷ 滲透率上升 pt）", "x", None, 0.0, 0.10, "Assumed",
    "比亞迪「天神之眼」輔助駕駛標配、不單獨收費（公司檔案）；無證據顯示標配成本與毛利率的量化關係；基準 0", "高案 0.10：2030 年滲透率較 2026 年高 33.6pt → 毛利率 −3.4pt")
inp("hgm", "手機部件、組裝及其他產品分部毛利率", "%", 0.05, 0.0629, 0.084, "Derived", AR25 + "：FY2025 6.29%；FY2024 8.35%（" + FS24 + "，Derived）", "低／高 Assumed；子公司比亞迪電子（0285.HK）另有上市")
inp("g_hs26", "手機部件分部營收 FY2026 年增", "%", -0.08, 0.0, 0.08, "Assumed", "FY2025 −2.7%（155,237 對 159,609）", "2026 年分部營收未取得（第三季報告不揭露分部）")
inp("g_hs", "手機部件分部營收年增 FY2027 起", "%/年", -0.03, 0.03, 0.08, "Assumed", "FY2024 +34.6%、FY2025 −2.7%", "")
inp("sga_r", "銷售＋管理費用 ÷ 營收 FY2027 起", "%", 0.055, 0.06, 0.065, "Derived", "FY2025 5.8%、2026 前三季 6.3%（35,575 ÷ 566,303）", "低／高 Assumed")
inp("rd_r", "研發費用 ÷ 營收 FY2027 起", "%", 0.06, 0.066, 0.075, "Derived", "FY2024 6.8%、FY2025 7.2%、2026 前三季 6.4%（36,277 ÷ 566,303；年減 17%）", "低／高 Assumed")
inp("oox_r", "其他營業費用淨額 ÷ 營收 FY2027 起（稅金及附加 − 其他收益〔政府補助等〕＋信用減值）", "%", -0.005, 0.0, 0.005, "Assumed",
    "2026 前三季 −0.47%（稅金及附加 7,302 − 其他收益 10,913 ＋ 信用減值 944）、FY2025 +0.36%（資料商口徑）", "")

sec("C. 損益表下半段與現金流")
inp("nonop_r", "業外淨額 ÷ 營收（財務費用含匯兌、投資收益、資產減值、營業外收支）", "%", -0.01, -0.002, 0.005, "Assumed",
    "稅前利益 − 營業利益（資料商口徑）÷ 營收：FY2023 +0.44%、FY2024 −0.02%、FY2025 +0.74%、2026 前三季 −1.59%（匯兌損失，Derived）", "第四季與 FY2027 起同率")
inp("tax_w", "有效稅率", "%", 0.14, 0.155, 0.18, "Derived", "FY2025 15.1%、2026 前三季 15.6%（4,157 ÷ 26,701）", "高新技術企業 15%；低／高 Assumed")
inp("nci_r", "少數股東損益 ÷ 稅後淨利", "%", 0.01, 0.025, 0.035, "Derived", "FY2024 3.2%、FY2025 3.4%、2026 前三季 0.9%（199 ÷ 22,544）", "低／高 Assumed")
inp("da_fy26", "折舊攤銷 FY2026", "百萬人民幣", 76000.0, 80000.0, 84000.0, "Assumed", AR25 + "現金流量表補充資料：FY2025 80,526；" + SAC + "：近四季（至 2026-06）80,442", "第三季報告不揭露折舊攤銷")
inp("da_r", "折舊攤銷 ÷ 營收 FY2027 起", "%", 0.085, 0.095, 0.105, "Assumed", "FY2024 8.4%、FY2025 9.8%（" + SAC + "，Derived）", "已含在營業成本與費用內，只影響 FCFF 的加回")
inp("cx_fy30", "資本支出 ÷ 營收 FY2030（FY2026 實際比率起線性收斂，其後持平）", "%", 0.09, 0.11, 0.13, "Assumed",
    "FY2023 20.3%、FY2024 12.5%、FY2025 19.5%、2026 前三季 15.4%（" + SAC + "、" + Q3 + "，Derived）", "長期應高於折舊（成長仍需投資）；海外建廠期間偏高")
inp("cx_q4r", "2026 年第四季資本支出相對前三季平均的倍數", "x", 0.8, 1.0, 1.3, "Assumed", "前三季平均 29,126", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量（營運資金＝存貨＋應收帳款＋應收款項融資 − 應付帳款 − 應付票據 − 合同負債）", "%", -0.10, -0.07, 0.0, "Derived",
    "營運資金 ÷ 營收：2025-12-31 −9.9%、2026-09-30 −6.9%（÷ 近四季營收；Hist 頁）", "負值＝營收成長時供應商與客戶預收款帶來現金流入；低／高 Assumed")
inp("wc_reset", "FY2027 一次性營運資金流出（供應商帳期縮短的尾端情境）", "百萬人民幣", None, 0.0, 60000.0, "Assumed",
    "應付帳款＋應付票據 251,568（2026-09-30）約為近四季營業成本的 38%（約 140 天）；應付票據九個月由 22,464 增至 78,863", "基準 0；高案＝帳期縮短約 35 天。事件型尾端風險只進 Sens（原則第 10 節第 19 條）")
inp("po_r", "現金股利 ÷ 前一年歸母淨利（FY2027 起發放）", "%", None, 0.10, 0.30, "Derived",
    AR25 + "：FY2025 每 10 股 3.58 元、合計 3,264（÷ 歸母淨利 32,619 ＝ 10%）", "FY2023、FY2024 約 30%（每 10 股 30.96、39.74 元，送轉前股本；本輪未回原文核對）；高案 30%")

sec("D. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（H 股 2026-11-20 收盤）", "HK$", None, 62.349998, None, "Verified", YCL + "：1211.HK 2026-11-20 收盤 62.35", "A 股（002594.SZ）不在收盤檔；市值以 H 股價 × 總股數近似")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx_hk", "港元兌人民幣（1 人民幣＝幾港元；＝HKD=X ÷ CNY=X）", "HKD/RMB", None, "=7.8426/6.6665", None, "Derived", YCL + "：HKD=X 7.8426、CNY=X 6.6665（2026-11-20）", "模型以人民幣計算，每股價值乘此值轉港元")
inp("sh_v", "評價日股數（總股本 A＋H）", "百萬股", None, 9117.198, None, "Verified",
    Q3 + "：股本 9,117,198 千元（每股面值 1 元）；" + AR25 + "：分紅基數 9,117,197,565 股", "庫存股 3,988 百萬元（員工持股用，股數未取得）未扣；無可轉債、無選擇權揭露（未取得）；2026 前三季稀釋 EPS＝基本 EPS")
inp("cash_v", "現金及現金等價物＋交易性金融資產（2026-09-30；29,781.5＋40,735.4）", "百萬人民幣", None, "=29781.533+40735.441", None, "Derived", Q3,
    "現金取現金流量表期末現金及現金等價物，已排除受限資金等 1,206.5（貨幣資金 30,988.0 − 29,781.5）；2025-12-31 貨幣資金與交易性金融資產為 75,424.7＋54,532.5")
inp("debt_v", "有息借款（2026-09-30；短期 18,670.2＋一年內到期非流動 3,492.9＋長期 59,480.0＋應付債券 14,994.4＋超短期融資券 5,022.2）", "百萬人民幣", None, "=18670.217+3492.85+59480.012+14994.386+5022.189", None, "Derived", Q3,
    "一年內到期非流動負債含一年內到期的租賃負債（拆分未取得），全額列債務；應付債券為帳面值（面額 15,000）；超短期融資券列在其他流動負債，用上半年底附註的帳面值（270 天期，第 3 季底仍未到期）")
inp("lease_v", "租賃負債（非流動；2026-09-30）", "百萬人民幣", None, 8999.736, None, "Verified", Q3, "DCF 標準規格 3a：租賃全額計入（流動部分已含在一年內到期非流動負債）")
inp("inv_v", "非營業權益投資（帳面；長期股權投資 22,885.2＋其他權益工具投資 12,014.0＋其他非流動金融資產 4,241.1）", "百萬人民幣", 0.0, "=22885.172+12013.959+4241.125", None, "Derived", Q3,
    "DCF 標準規格 3a：非營業權益投資以帳面計入；非上市部分帳面不等於可變現價值，Sens 低＝0")
inp("mi_v", "少數股東權益（帳面，2026-09-30）", "百萬人民幣", None, 12745.717, None, "Verified", Q3, "以帳面扣除（第五批補充第 4 節統一口徑）")
inp("rf", "無風險利率（人民幣 10 年期國債；現金流為人民幣）", "%", None, 0.0161, None, "Verified", CNRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Interested-party", DAMO, "", "研究者自編表（立場：中立學者，方法自訂）")
inp("beta", "β（兩個來源的 Blume 調整後中位數）", "x", 0.348, "=MEDIAN(0.67*0.39+0.33,0.67*MEDIAN(0.54,1.07,0.40,0.56,0.92)+0.33)", 0.948, "Derived",
    "stockanalysis.com 比亞迪統計頁（資料商；頁面 2026-12-05）https://stockanalysis.com/quote/hkg/1211/statistics/：5 年 β 0.39；同業 5 年 β：理想 0.54、小鵬 1.07、吉利 0.40、零跑 0.56、蔚來 0.92（同資料商，頁面 2026-09-20 至 11-23；取自理想汽車模型的輸入頁）", "Blume 0.67β＋0.33；兩來源＝自身與同業中位數（原第二來源是 2024 年 4 月的頁面，已過期，v0.2 換掉）；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=rf+0.01", None, "Assumed", "rf ＋ 1pt（借款占資本約兩成）", "財務費用含匯兌，無法直接反推有效利率")
inp("g_cap", "永續成長率上限", "%", 0.01, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)＝1.61%", "人民幣 rf 使 g 受限；高案不改變結果")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt 與「WACC 9%」案）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準為 0，只供敏感度使用", "第五批補充第 4 節：README 列 WACC 9% 時的評等（Sens 另列）")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("dps_tgt", "評價日到目標時點之每股股利（最近一次已發放年度股利）", "人民幣", None, 0.358, None, "Verified", AR25 + "：每 10 股派 3.58 元（含稅）", "DCF 標準規格 3a：取最近一次已發放年度現金股利")
inp("w_dcf", "DCF 權重（其餘為 Comparable：EV ÷ 營收＋淨現金）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數（乘在同業 EV ÷ 營收中位數上）", "x", 0.5, 1.0, None, "Assumed", "1.00（未調整：缺比亞迪對同業的同期歷史相對倍數）",
    "第五批補充第 4 節：相對倍數係數一律 1.00；低案 0.5。第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("E. 同業 EV ÷ 近四季營收（五家同業的股價每週換到最新收盤，營收與淨現金停在各家頁面日；Tesla、小米只作對照，仍為 2026-11-20）")
inp("evs_li", "EV ÷ 營收：理想汽車 2015.HK（2026-11-20）", "x", None, "=(2003.5*43.62/fx_hk-69895.4)/106259.6", None, "Derived",
    LIM + " Val 頁「現行 EV ÷ 近四季營收」同一算式：股數 20.035 億、淨現金扣租賃 698.95 億、近四季營收 1,062.60 億人民幣", "US GAAP；市值約等於淨現金")
inp("evs_xpeng", "EV ÷ 營收：小鵬汽車 9868.HK（2026-11-20）", "x", None, "=(36.62*1914.466759/fx_hk-(45405.368-9569.358-20729.688-4702.552-2291.793))/(22250+57053.422)", None, "Derived", XPM + " In 頁 ev_self 同一算式（股數 19.14 億；淨現金扣受限制現金與租賃；近四季營收 793 億人民幣）", "US GAAP；虧損")
inp("evs_tsla", "參考：Tesla TSLA 的 EV ÷ 營收（只作對照，不進模型）", "x", None, 11.4766761557572, None, "Derived",
    XPM + " In 頁 ev_tsla（Tesla 模型 Hist 頁 2026-09-30 資產負債與近四季營收 × 2026-11-20 收盤）", "US GAAP；倍數反映自駕與機器人期權，與中國車廠差距大")
inp("evs_xm", "參考：小米集團 1810.HK 的 EV ÷ 營收（只作對照，不進模型）", "x", None, 1.22890004207446, None, "Derived",
    XPM + " In 頁 ev_xm（stockanalysis 頁面 2026-11-23 的股數、淨現金、營收 × 2026-11-20 收盤）", "IFRS；手機與 IoT 為主、含汽車")
inp("evs_med", "同業 EV ÷ 近四季營收中位數（5 家中國車廠，進 Comparable）", "x", 0.17, "=MEDIAN(evs_li,evs_xpeng,evs_geely,evs_leap,evs_nio)", 0.54, "Derived",
    "吉利、零跑、蔚來、理想、小鵬 5 家的中位數；同業少於 8 家，不做迴歸（第 10 節第 7 條）", "v0.1 用理想、小鵬、Tesla、小米 4 家：Tesla 的倍數反映自駕與機器人、小米以手機為主，都不是靠賣車賺錢的公司，v0.2 改列對照；與理想汽車模型的同業組一致。Comparable 取用年度 FY2027")
inp("evs_geely", "EV ÷ 營收：吉利汽車 0175.HK（2026-11-20）", "x", None, "=(95.38+13.27*10.787-142.69)/(95.38/0.22)", None, "Derived",
    "企業價值 95.38、市值 142.69（十億港元）與倍數 0.22：stockanalysis 頁面 2026-11-23 https://stockanalysis.com/quote/hkg/0175/statistics/ ；股數 10.787 十億股＝149.292 ÷ 12 月 21 日收盤 13.84 港元（搜狐轉述金融界）https://www.sohu.com/a/1117837590_114984", "淨現金與營收沿用頁面值；營業利益率 4.5%、前瞻 P/E 5.3 倍，是同業中唯一明顯獲利者")
inp("evs_leap", "EV ÷ 營收：零跑汽車 9863.HK（2026-11-20）", "x", None, "=(30.48*1.4218-(37.962-15.851))/(15.851/0.17)", None, "Derived",
    "stockanalysis 頁面（收盤 26.70 港元，2026-12-08）：市值 37.962、企業價值 15.851 十億港元、EV ÷ 營收 0.17、前瞻本益比 9.8 倍 https://stockanalysis.com/quote/hkg/9863/financials/ratios/ ；收盤 × 1.4218 十億股（市值 37.962 ÷ 26.70）− 頁面淨現金 22.111，÷ 頁面隱含營收 93.241", "第一輪用 10 月 20 日的 0.31 倍（股價 35.34 港元），之後股價跌約 24% 且第三季財報更新了淨現金與營收")
inp("evs_nio", "EV ÷ 營收：蔚來 9866.HK（2026-11-20）", "x", None, "=(62.88+21*2.50985-67.37)/131.74", None, "Derived",
    "企業價值 62.88、市值 67.37、營收 131.74（十億港元）：stockanalysis 頁面 2026-10-21 https://stockanalysis.com/quote/hkg/9866/statistics/ ；股數 2.50985 十億股＝53.761 ÷ 12 月 23 日收盤 21.42 港元（金融界）https://finance.jrj.com.cn/2026/12/23170359625042.shtml", "淨現金與營收沿用頁面值（第三季財報前）")
inp("cons_tp", "賣方平均目標價（只作對照，不進模型）", "HK$", None, 103.27, None, "Interested-party", SAS + "：25 位分析師平均 103.27 港元、共識「買進」", "頁面 2026-12-05，晚於股價基準日；只作對照，不進模型", DV)

sec("F. 2027 年海外銷量（v0.2 新增：改用公司月銷量與公司目標設定）")
for s, v in (("A", 2500000), ("B", 2280000), ("C", 2060000)):
    inp(f"ovs_fy27_{s}", f"情境 {s}：海外銷量 FY2027", "台", 2060000 if s == "B" else None, v, 2500000 if s == "B" else None, "Assumed",
        "樂觀＝公司 2027 年目標 250 萬輛；保守＝2026 年 10–11 月海外月銷 17.2 萬台年化 206 萬台；基準＝兩者中點。" + "路透社〔2026-09-08，騰訊新聞轉述〕引德意志銀行與花旗整理的管理層會議：2027 年海外出貨預計超過 250 萬輛、2026 年目標 190–200 萬輛（非公司公告）https://news.qq.com/rain/a/20260909A0CWER00 ；https://www.guandian.cn/m/show/598487",
        "公司目標屬 Interested-party；公司 2026 年目標由 130 萬輛一路上調，實際約 186 萬輛")

sec("G. 淨現金補列項目（v0.3 新增）")
inp("cd_v", "定期存款與大額存單（2026-06-30；一年內到期 9,107.3＋其他非流動資產內 19,308.4 − 保險法定保證金 856.8）", "百萬人民幣", 0.0, "=9107.289+19308.438-856.772", None, "Derived", H126 + "財務報表附註", "第三季報告沒有這一項的明細，用上半年底值代；計入淨現金。Sens 低＝0（全部不計）")
inp("perp_v", "永續債（其他權益工具；2026-09-30）", "百萬人民幣", None, 17080.815, None, "Verified", Q3, "會計上列權益，但順位在普通股之前，從股權價值扣除；不計入 WACC 的負債權重。改列有息負債時每股價值只差約 1 港元")

FAM = [("ovs_fy27", "海外銷量 FY2027（台）"), ("mkt_fy26", "中國乘用車國內零售 2026（萬台；線模型）"), ("mkt_fy30", "中國乘用車國內零售 2030（萬台；線模型）"), ("dshr_fy30", "比亞迪國內份額 FY2030"),
       ("ovs_fy30", "海外銷量 FY2030（台）"), ("rpv_g", "每台汽車分部營收年變動"), ("agm", "汽車分部毛利率 FY2027 起")]

# ---------------- Hist 資料 ----------------
# (鍵, 項目, FY2023, FY2024, FY2025, 4Q25, 1Q26, 2Q26, 3Q26, 標記, 來源)；None＝未取得
HIST = [
    ("h_vol", "汽車銷量（台；新能源汽車，含商用車）", 3024417, 4272145, "=4121914+480522", None, None, None, "=419211+440293+463561", "Interested-party",
     "FY2023、FY2024：公司年度產銷快報（本輪未回原文核對）；FY2025：" + CEV + "（1–11 月 4,121,914 ＋「12 月至少 480,522 才追平去年」推得，Derived）；3Q26：同來源月度相加"),
    ("h_auto", "汽車、汽車相關產品及其他產品（分部營收）", 483262.974, 617381.935, 648645.636, None, None, None, None, "Verified",
     "FY2023：" + FS24 + "（客戶合約收入分解；FY2024 同表為 617,147.6，與 2025 年報比較期 617,381.9 口徑略異，取後者）；FY2024、FY2025：" + AR25 + "；季度分部未揭露"),
    ("h_hs", "手機部件、組裝及其他產品（分部營收）", 118538.732, 159608.576, 155236.528, None, None, None, None, "Verified", "同上"),
    ("h_rev", "營業總收入（合併）", 602315.354, 777102.455, 803964.958, 237699, 150225, 194590, 221488, "Verified",
     "FY：" + AR25 + "、" + FS24 + "；季度：" + SAI + "（1–9 月合計 566,303 與 " + Q3 + " 566,303.7 一致）"),
    ("h_cogs", "營業成本", 492644, 628946, 662927, 197874, 121974, 157853, 181602, "Verified", SAI + "（1–9 月合計 461,429 與第三季報告營業成本 461,428.6 一致）"),
    ("h_sga", "銷售＋管理費用", 28833, 42730, 46385, 12608, 10910, 11979, 12686, "Verified", SAI + "（1–9 月合計＝第三季報告銷售 20,199.3＋管理 15,375.1）"),
    ("h_rd", "研發費用", 39575, 53195, 57978, 14230, 11344, 11964, 12970, "Verified", SAI),
    ("h_op", "營業利益（資料商口徑：毛利 − 銷管 − 研發 − 稅金及附加＋其他收益 − 信用減值）", 34628, 49815, 33765, 8785, 7176, 14097, 14418, "Derived",
     SAI + "（S&P 重編；中國準則「營業利潤」含財務費用、投資收益與資產減值，2026 前三季為 27,011.7）"),
    ("h_pbt", "稅前利益（利潤總額）", 37269, 49681, 39753, 11093, 4746, 9868, 12087, "Verified", SAI + "（1–9 月合計 26,701 與第三季報告利潤總額 26,700.9 一致）"),
    ("h_tax", "所得稅", 5925, 8093, 5992, 1564, 735.46, 1545, 1877, "Verified", SAI),
    ("h_ni", "歸屬母公司股東淨利", 30041, 40254, 32619.022, "=32619.022-23333.173", 4085, 8210, 10050, "Verified",
     SAI + "；FY2025：" + AR25 + "；4Q25＝FY2025 − 2025 前三季 23,333.2（Derived）；1–9 月合計 22,345 與第三季報告 22,345.0 一致"),
    ("h_sh", "加權平均股數（百萬股；已按 2025 年送轉調整）", 8719, 8721, 9026, 8761, 9117, 9053, 9191, "Verified", SAI),
    ("h_da", "折舊攤銷", 43283, 65079, 80525.784, None, None, None, None, "Verified", SAC + "；FY2025：" + AR25 + "現金流量表補充資料（含使用權資產折舊、無形資產與長期待攤費用攤銷）"),
    ("h_ocf", "營業現金流", 169725, 133454, 59135.544, None, None, None, None, "Verified", SAC + "；FY2025：" + AR25),
    ("h_cx", "資本支出", 122094, 97360, 156808, None, None, None, None, "Verified", SAC),
    ("h_div", "現金股利支付（現金流量表）", 3974, 9636, 13687, None, None, None, None, "Verified", SAC),
    ("h_inv", "存貨（期末）", None, None, 138420.58, None, None, None, 221577.509, "Verified", AR25 + "；" + Q3),
    ("h_rec", "應收帳款＋應收款項融資（期末）", None, None, "=37004.685+5484.126", None, None, None, "=56472.621+10678.295", "Verified", Q3),
    ("h_pay", "應付帳款＋應付票據（期末）", None, None, "=186742.375+22463.883", None, None, None, "=172705.053+78863.362", "Verified", Q3),
    ("h_cl", "合同負債（期末）", None, None, 51471.055, None, None, None, 92946.398, "Verified", Q3),
]
HSUF = ["23", "24", "25", "q4_25", "q1_26", "q2_26", "q3_26"]
HL = "BCDEFGH"
def S9(h): return f"({h}_q1_26+{h}_q2_26+{h}_q3_26)"


def build(path, ov=None, sens=None, rev=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬人民幣、銷量台、每台營收萬人民幣、股數百萬股、EPS 人民幣、股價港元（H 股）"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因"])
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
    last_in = r
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（中國企業會計準則；百萬人民幣）。公式只引用本頁儲存格（定義名稱 h_*_23／_24／_25／_q4_25／_q1_26／_q2_26／_q3_26）；「未取得」＝沒有數字"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "4Q25", "1Q26", "2Q26", "3Q26", "標記", "來源"])
    HR = {}
    for i, (k, lab, *vals, tag, src) in enumerate(HIST, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate(vals):
            if v is None:
                H.cell(i, 2 + j, "未取得"); continue
            H.cell(i, 2 + j, v).font = BLUE
            dn(f"{k}_{HSUF[j]}", f"Hist!${HL[j]}${i}")
        H.cell(i, 9, tag); H.cell(i, 10, src); HR[k] = i
    i = 3 + len(HIST)
    hr = lambda k, L: f"{L}{HR[k]}"
    H.cell(i, 1, "差額：營收 − 兩分部（其他、租賃收入與分部表口徑差；Derived，FY2025 公司表列「其他」82.8）")
    for L in "BCD": H.cell(i, HL.index(L) + 2, f"={hr('h_rev', L)}-{hr('h_auto', L)}-{hr('h_hs', L)}")
    H.cell(i + 1, 1, "每台汽車分部營收（萬人民幣；Derived）")
    for L in "BCD": H.cell(i + 1, HL.index(L) + 2, f"={hr('h_auto', L)}/{hr('h_vol', L)}*100")
    H.cell(i + 2, 1, "毛利率（全公司；Derived）")
    for j, L in enumerate(HL): H.cell(i + 2, 2 + j, f"=1-{hr('h_cogs', L)}/{hr('h_rev', L)}"); H.cell(i + 2, 2 + j).number_format = "0.0%"
    H.cell(i + 3, 1, "營運資金 ÷ 營收（存貨＋應收 − 應付 − 合同負債；Derived；3Q26 欄以近四季營收為分母）")
    H.cell(i + 3, 4, f"=(D{HR['h_inv']}+D{HR['h_rec']}-D{HR['h_pay']}-D{HR['h_cl']})/D{HR['h_rev']}")
    H.cell(i + 3, 8, f"=(H{HR['h_inv']}+H{HR['h_rec']}-H{HR['h_pay']}-H{HR['h_cl']})/SUM(E{HR['h_rev']}:H{HR['h_rev']})")
    for L in "DH": H[f"{L}{i + 3}"].number_format = "0.0%"
    H.cell(i + 4, 1, "有效稅率（所得稅 ÷ 稅前利益；Derived）")
    for j, L in enumerate(HL): H.cell(i + 4, 2 + j, f"={hr('h_tax', L)}/{hr('h_pbt', L)}"); H.cell(i + 4, 2 + j).number_format = "0.0%"
    H.cell(i + 5, 1, "汽車分部毛利率：FY2025 20.49%（年報）、FY2024 22.30%（審計報表分部成本推得）；FY2023 與季度未取得。自駕（天神之眼）單獨收費營收：公司未揭露。季度分部營收：未取得")
    H.column_dimensions["A"].width = 50; H.column_dimensions["J"].width = 60

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = ("PL — 三情境：命題模組（中國乘用車國內零售 × 比亞迪國內份額 ＋ 海外銷量 ＝ 銷量；× 每台汽車分部營收）→ 官方分部（汽車、手機部件）→ 標準損益表 → 現金流"
               "（百萬人民幣；FY2023–FY2025 實績、FY2026＝前三季實績＋第四季模型、FY2027 起模型）。營業利益採資料商口徑（財務費用、投資收益、資產減值列在業外）")
    PR = {}
    rr = 3
    keys = ["mkt", "dshr", "dom", "ovs", "vol", "rpv", "auto", "hs", "oth", "rev", "chk1", "chk2", "gr", "noa", "agm",
            "cogs", "gp", "gpm", "sga", "rd", "oox", "opex", "op", "opm", "nonop", "pbt", "tax", "pat", "nci", "ni", "nim", "nig", "sh", "eps", "epshk",
            "da", "cx", "dwc", "fcff", "div", "fcfad", "nc", "q4rev", "q4op", "q4fcff"]
    labs = ["中國乘用車國內零售（線模型；萬台）", "比亞迪國內份額（國內銷量 ÷ 零售）", "國內銷量（台）", "海外銷量（台）", "汽車銷量（台）", "每台汽車分部營收（萬人民幣）",
            "汽車、汽車相關產品及其他產品（分部營收）", "手機部件、組裝及其他產品（分部營收）", "其他（分部表外差額）", "營收（合併）",
            "檢查：銷量 × 每台營收 − 汽車分部（應為 0）", "檢查：分部合計 − 合併營收（應為 0）", "營收年增率", "中國城市 NOA 滲透率（線模型基準）", "汽車分部毛利率",
            "營業成本", "毛利", "毛利率", "銷售＋管理費用", "研發費用", "其他營業費用淨額", "營業費用（銷管＋研發＋其他）", "營業利益", "營業利益率",
            "業外淨額（財務費用含匯兌、投資收益、資產減值、營業外）", "稅前利益", "所得稅", "稅後淨利", "少數股東損益", "歸屬母公司股東淨利", "淨利率（歸屬母公司）", "淨利年增率",
            "股數（百萬股；歷史為加權平均）", "EPS（人民幣）", "EPS（港元，換算）",
            "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（現金支付年）", "自由現金流扣股利（收支關卡用）",
            "淨債務為負的淨現金（年末；現金及交易性金融資產＋定期存款 − 有息借款 − 租賃）", "FY2026 第四季（模型）：營收", "FY2026 第四季（模型）：營業利益", "FY2026 第四季（模型）：FCFF（DCF 的 Stub 期）"]
    assert len(keys) == len(labs)
    NONOP9 = f"({S9('h_pbt')}-{S9('h_op')})"
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(keys)}; R["hdr"] = rr + 1
        for i, l in enumerate(labs): P.cell(b + i, 1, l)
        F = lambda k: f"$F${R[k]}"
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k, c=c: f"{c}{R[k]}"; prev = lambda k, p=p: f"{p}{R[k]}"
            def w(k, f, c=c): P[f"{c}{R[k]}"] = f
            sfx = {2023: "23", 2024: "24", 2025: "25"}.get(y)
            if sfx:
                w("vol", f"=h_vol_{sfx}"); w("auto", f"=h_auto_{sfx}"); w("hs", f"=h_hs_{sfx}"); w("oth", f"=h_rev_{sfx}-h_auto_{sfx}-h_hs_{sfx}")
                w("rpv", f"={cell('auto')}/{cell('vol')}*100")
                w("cogs", f"=h_cogs_{sfx}"); w("sga", f"=h_sga_{sfx}"); w("rd", f"=h_rd_{sfx}")
                w("oox", f"=h_rev_{sfx}-h_cogs_{sfx}-h_sga_{sfx}-h_rd_{sfx}-h_op_{sfx}")
                w("nonop", f"=h_pbt_{sfx}-h_op_{sfx}"); w("tax", f"=h_tax_{sfx}"); w("nci", f"=h_pbt_{sfx}-h_tax_{sfx}-h_ni_{sfx}")
                w("sh", f"=h_sh_{sfx}"); w("da", f"=h_da_{sfx}"); w("cx", f"=h_cx_{sfx}"); w("div", f"=h_div_{sfx}")
                w("fcff", f"=h_ocf_{sfx}-h_cx_{sfx}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            elif y == 2026:
                w("mkt", f"=mkt_fy26_{s}")
                w("vol", "=vol_9m26+vol_oct+vol_nov+vol_dec"); w("ovs", "=ovs_11m+ovs_dec"); w("dom", f"={cell('vol')}-{cell('ovs')}")
                w("dshr", f"={cell('dom')}/({cell('mkt')}*10000)")
                w("q4rev", "=(vol_oct+vol_nov+vol_dec)*h_rev_q3_26/h_vol_q3_26*(1+rpv_q4)")
                w("hs", "=h_hs_25*(1+g_hs26)"); w("oth", 0)
                w("auto", f"={S9('h_rev')}+{cell('q4rev')}-{cell('hs')}"); w("rpv", f"={cell('auto')}/{cell('vol')}*100")
                w("cogs", f"={S9('h_cogs')}+{cell('q4rev')}*(1-gm_q4)")
                w("sga", f"={S9('h_sga')}+h_sga_q3_26*(1+ox_q4)"); w("rd", f"={S9('h_rd')}+h_rd_q3_26*(1+ox_q4)")
                w("oox", f"=({S9('h_rev')}-{S9('h_cogs')}-{S9('h_sga')}-{S9('h_rd')}-{S9('h_op')})+(h_rev_q3_26-h_cogs_q3_26-h_sga_q3_26-h_rd_q3_26-h_op_q3_26)*(1+ox_q4)")
                w("q4op", f"={cell('q4rev')}*gm_q4-(h_rev_q3_26-h_cogs_q3_26-h_op_q3_26)*(1+ox_q4)")
                w("nonop", f"={NONOP9}+nonop_r*{cell('q4rev')}")
                w("tax", f"={S9('h_tax')}+tax_w*({cell('q4op')}+nonop_r*{cell('q4rev')})")
                w("nci", f"={S9('h_pbt')}-{S9('h_tax')}-{S9('h_ni')}+nci_r*(1-tax_w)*({cell('q4op')}+nonop_r*{cell('q4rev')})")
                w("sh", "=sh_v")
                w("da", "=da_fy26"); w("cx", "=cx_9m*(1+cx_q4r/3)")
                w("dwc", "=(h_inv_q3_26+h_rec_q3_26-h_pay_q3_26-h_cl_q3_26)-(h_inv_25+h_rec_25-h_pay_25-h_cl_25)+fc_wc*(" + cell('q4rev') + "-h_rev_q4_25)")
                w("q4fcff", f"={cell('q4op')}*(1-tax_w)+da_fy26/4-cx_9m*cx_q4r/3-fc_wc*({cell('q4rev')}-h_rev_q4_25)")
                w("fcff", f"=ocf_9m-cx_9m+{cell('q4fcff')}")
                w("div", "=dps_tgt*sh_v"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
                w("nc", f"=cash_v+cd_v-debt_v-lease_v+{cell('q4fcff')}+(1-tax_w)*nonop_r*{cell('q4rev')}")
                w("noa", "=noa_pen_fy26")
            else:
                n = y - 2026; m = min(n, 4)
                w("mkt", f"=mkt_fy26_{s}*(mkt_fy30_{s}/mkt_fy26_{s})^({n}/4)")
                w("dshr", f"={F('dshr')}+(dshr_fy30_{s}-{F('dshr')})*{m}/4")
                w("dom", f"={cell('mkt')}*10000*{cell('dshr')}")
                w("ovs", f"=ovs_fy27_{s}*(ovs_fy30_{s}/ovs_fy27_{s})^({m - 1}/3)")
                w("vol", f"={cell('dom')}+{cell('ovs')}")
                w("rpv", f"={prev('rpv')}*(1+rpv_g_{s})")
                w("auto", f"={cell('vol')}*{cell('rpv')}/100"); w("hs", f"={prev('hs')}*(1+g_hs)"); w("oth", 0)
                w("noa", {2027: "=noa_pen_fy27", 2028: "=noa_pen_fy28", 2029: "=(noa_pen_fy28+noa_pen_fy30)/2", 2030: "=noa_pen_fy30",
                          2031: "=(noa_pen_fy30+noa_pen_fy32)/2", 2032: "=noa_pen_fy32"}[y])
                w("agm", f"=agm_{s}+vm_sh-noa_k*({cell('noa')}-{F('noa')})")
                w("cogs", f"={cell('auto')}*(1-{cell('agm')})+{cell('hs')}*(1-hgm)")
                w("sga", f"=sga_r*{cell('rev')}"); w("rd", f"=rd_r*{cell('rev')}"); w("oox", f"=oox_r*{cell('rev')}")
                w("nonop", f"=nonop_r*{cell('rev')}"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", f"={cell('pat')}*nci_r"); w("sh", "=sh_v")
                w("da", f"=da_r*{cell('rev')}")
                w("cx", f"=({F('cx')}/{F('rev')}+(cx_fy30-{F('cx')}/{F('rev')})*{m}/4)*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})" + ("+wc_reset" if y == 2027 else ""))
                w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("div", f"=po_r*{prev('ni')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
                w("nc", f"={prev('nc')}+{cell('fcff')}+(1-tax_w)*{cell('nonop')}-{cell('div')}")
            # 共通
            w("rev", f"={cell('auto')}+{cell('hs')}+{cell('oth')}")
            if y >= 2026:
                w("chk1", f"=ROUND({cell('vol')}*{cell('rpv')}/100-{cell('auto')},6)")
            w("chk2", f"=ROUND({cell('auto')}+{cell('hs')}+{cell('oth')}-{cell('rev')},6)")
            w("gp", f"={cell('rev')}-{cell('cogs')}"); w("opex", f"={cell('sga')}+{cell('rd')}+{cell('oox')}"); w("op", f"={cell('gp')}-{cell('opex')}")
            w("pbt", f"={cell('op')}+{cell('nonop')}"); w("pat", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('pat')}-{cell('nci')}")
            if y > 2023:
                w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=({cell('ni')}-{prev('ni')})/ABS({prev('ni')})")
            w("gpm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("epshk", f"={cell('eps')}*fx_hk")
        for y, sfx in ((2024, "24"), (2025, "25")):
            P[f"{COL[y]}{R['agm']}"] = {2024: 0.223, 2025: 0.2049}[y]
        P.cell(R["mkt"], 2, "FY2026、2030＝線模型下游取數（城市 NOA 新車數 ÷ 滲透率）；其餘年幾何內插與外推；歷史年未取得")
        P.cell(R["dshr"], 2, "FY2026＝國內銷量 ÷ 零售；FY2027–30 線性到情境值，其後持平")
        P.cell(R["ovs"], 2, "FY2026＝1–11 月實績＋12 月假設；FY2027 為情境值（月銷年化到公司目標之間），FY2028–30 幾何成長到 FY2030 情境值，其後持平；歷史年未建")
        P.cell(R["vol"], 2, "FY2026＝前三季＋10、11 月實績＋12 月假設；FY2027 起＝國內＋海外")
        P.cell(R["rpv"], 2, "FY2026＝汽車分部推得值；FY2027 起逐年 ×(1＋年變動)")
        P.cell(R["auto"], 2, "FY2026＝合併營收 − 手機部件（季度分部未揭露）；FY2027 起＝銷量 × 每台營收")
        P.cell(R["oth"], 2, "歷史＝營收 − 兩分部（其他與租賃收入、分部表口徑差）；預測為 0")
        P.cell(R["agm"], 2, "FY2024、FY2025 為公司揭露（輸入常數，只作對照）；FY2027 起＝情境值＋平移 − 壓力係數 ×(滲透率 − 2026 年滲透率)")
        P.cell(R["oox"], 2, "歷史＝毛利 − 銷管 − 研發 − 營業利益（稅金及附加、其他收益、信用減值等，Derived）")
        P.cell(R["nonop"], 2, "歷史＝稅前利益 − 營業利益；FY2026 第四季與 FY2027 起＝業外淨額率 × 營收")
        P.cell(R["nig"], 2, "＝（本年 − 前一年）÷ |前一年|")
        P.cell(R["sh"], 2, "歷史＝加權平均（已按 2025 年送轉調整）；FY2026 起＝評價日股數")
        P.cell(R["fcff"], 2, "歷史與 FY2026 前三季＝營業現金流 − 資本支出（近似；利息未調整）；FY2026 第四季與 FY2027 起＝NOPAT＋折舊 − 資本支出 − 營運資金增加")
        P.cell(R["dwc"], 2, "FY2026＝前三季資產負債表實際變動（只作對照，FCFF 用營業現金流）＋第四季模型")
        P.cell(R["div"], 2, "歷史＝現金流量表股利支付；FY2026＝每 10 股 3.58 元 × 股數；FY2027 起＝發放率 × 前一年歸母淨利")
        P.cell(R["nc"], 2, "FY2026＝2026-09-30 現金及交易性金融資產 − 有息借款 − 租賃＋第四季模型現金流；負值＝淨債務")
        for k in ("dshr", "gr", "noa", "agm", "gpm", "opm", "nim", "nig"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for k in ("eps", "epshk", "rpv"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.00"
        PR[s] = R; rr = b + len(labs) + 2
    P.column_dimensions["A"].width = 46; P.column_dimensions["B"].width = 34
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "vol"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現（人民幣），評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；每股價值 × 港元匯率"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬人民幣；H 股價 × 總股數）"; D["B4"] = "=px/fx_hk*sh_v"
    D["A5"] = "負債 D（有息借款＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(g_cap, rf)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30；DCF 口徑）＝現金及交易性金融資產＋定期存款 − 有息借款 − 租賃＋非營業權益投資 − 少數股東權益 − 永續債"; D["B10"] = "=cash_v+cd_v-debt_v-lease_v+inv_v-mi_v-perp_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px/fx_hk*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px/fx_hk*sh_v)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "檢查：淨現金 − 資產負債表各項（應為 0）"; D["B12"] = "=ROUND(dcf_nc-(cash_v+cd_v-debt_v-lease_v+inv_v-mi_v-perp_v),9)"
    D["A13"] = "淨現金（Comparable 口徑；同 DCF 口徑，中國準則租賃已列負債）"; D["B13"] = "=dcf_nc"; dn("cmp_nc", "DCF!$B$13")
    for rr_ in range(3, 14): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 15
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
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},6)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（DCF 口徑；負值＝淨債務）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 第四季模型值）", f"=PL!F{R['q4fcff']}"),
                 ("股權價值（百萬人民幣）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，人民幣）", f"=MAX(0,B{t+7})/sh_v"),
                 ("每股價值（評價日，港元）", f"=B{t+8}*fx_hk"),
                 ("DCF 情境價值推到 12 個月後（港元；×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt*fx_hk"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(B{t+4}<=0,\"標示：EV≤0（營運價值為負）\",IF(B{t+3}/B{t+4}<0.8,\"通過\",\"標示：超過 80%\"))"),
                 ("EV 占股權價值", f"=B{t+4}/B{t+7}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（港元，推到 12 個月後）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6})/sh_v*fx_hk*(1+ke)^t_tgt-dps_tgt*fx_hk"),
                 ("終值假設是否自洽（終端年 EBIT 為負即不自洽）", f"=IF(G{b}<0,\"終值假設不自洽：該情境 DCF 不作估值依據\",\"自洽\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        D[f"B{t+11}"].number_format = "0.0%"; D[f"B{t+13}"].number_format = "0.0%"
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6, stub=t + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 64

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = ("Val — 目標價（港元）：DCF（權重見 In 頁，基準一半）＋ Comparable（同業 EV ÷ 近四季營收中位數 × FY2027 營收＋淨現金；其餘權重）；三情境 25／50／25；"
               "評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。Comparable 取用年度 FY2027（目標時點 2027-11 的近四季營收以 FY2027 代）")
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後（港元）", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2027 營收＋淨現金（港元）",
                [f"=MAX(0,evs_med*PL!G{PR[s]['rev']}+cmp_nc+DCF!B{DR[s]['stub']}+(PL!G{PR[s]['fcff']}+(1-tax_w)*PL!G{PR[s]['nonop']}-PL!G{PR[s]['div']}))/sh_v*fx_hk" for s in SC], "淨現金推到 FY2027 年底：評價日淨現金＋第四季與 FY2027 自由現金流＋稅後業外 − 股利")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"=MAX(0,evs_med*rel_k*PL!G{PR[s]['rev']}+cmp_nc+DCF!B{DR[s]['stub']}+(PL!G{PR[s]['fcff']}+(1-tax_w)*PL!G{PR[s]['nonop']}-PL!G{PR[s]['div']}))/sh_v*fx_hk" for s in SC], "相對倍數係數 1.00（未調整：缺同期歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（港元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權，港元）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（EV ÷ 營收＋淨現金，情境加權，進加權，港元）", f"=E{r_ca}")
    r_cmpu = one("Comparable 目標價（未調整，港元）", f"=E{r_cu}")
    r_px = one("現價（In 頁股價，港元）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬人民幣；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    V.cell(vr, 6, "自由現金流＝FCFF（FY2026 前三季為營業現金流 − 資本支出）；扣現金股利"); vr += 1
    r_gchk = one("檢查：收支關卡（情境 B）− PL 頁 FY2026–FY2030 五格相加（應為 0）",
                 "=ROUND(C{0}-(PL!F{1}+PL!G{1}+PL!H{1}+PL!I{1}+PL!J{1}),6)".format(r_gate, PR['B']['fcfad']))
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級（港元）", f'=IF(B{r_up}>0.5,"—（已為最高級）",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"0.00"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"0.00")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_ncps = one("每股淨現金（DCF 口徑，港元；負值＝淨債務；顯示用）", "=dcf_nc/sh_v*fx_hk", "現金及交易性金融資產＋定期存款 − 有息借款 − 租賃＋非營業權益投資 − 少數股東權益 − 永續債")
    r_pay = one("應付帳款＋應付票據 ÷ 市值（顯示用）", "=h_pay_q3_26/(px/fx_hk*sh_v)", "供應商帳期是營運資金的一部分，不列淨債務；帳期縮短的影響見 Sens「一次性營運資金流出」")
    r_evs = one("現行 EV ÷ 近四季營收（比亞迪；顯示用）", "=(px/fx_hk*sh_v-cmp_nc)/(h_rev_q4_25+h_rev_q1_26+h_rev_q2_26+h_rev_q3_26)", "EV＝市值（H 股價 × 總股數）− 淨現金")
    r_evm = one("同業 EV ÷ 營收中位數（顯示用）", "=evs_med")
    r_rel = one("現行相對倍數（比亞迪 ÷ 同業中位數；顯示用）", f"=B{r_evs}/evs_med", "相對倍數係數仍用 1.00（統一口徑：缺同期歷史倍數）")
    r_ievs = one("隱含 EV ÷ FY2027 營收（加權目標價；情境 B；顯示用）", f"=(B{r_tp}/fx_hk*sh_v-cmp_nc)/PL!G{PR['B']['rev']}")
    r_pe = one("現價 ÷ 情境 B FY2027 EPS（港元；顯示用）", f"=px/PL!G{PR['B']['epshk']}", "分母：模型情境 B FY2027 EPS（換算港元）")
    r_pe26 = one("現價 ÷ 情境 B FY2026 EPS（港元；顯示用）", f"=px/PL!F{PR['B']['epshk']}", "分母：FY2026 前三季實績＋第四季模型")
    r_tpe = one("加權目標價 ÷ 情境 B FY2027 EPS（港元；顯示用）", f"=B{r_tp}/PL!G{PR['B']['epshk']}")
    r_vsh = one("汽車分部占 FY2025 營收（顯示用）", "=h_auto_25/h_rev_25", "實體 AI（自駕）未單獨收費、未單獨揭露；整車屬線 2 智慧車")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_vsh, r_pay): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "0.00"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_ncps, r_evs, r_evm, r_rel, r_ievs, r_pe, r_pe26, r_tpe): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe26=r_pe26, tpe=r_tpe, gj=r_gj, wk=r_wk, ncps=r_ncps, pay=r_pay, evs=r_evs, evm=r_evm,
              rel=r_rel, ievs=r_ievs, vsh=r_vsh, gchk=r_gchk)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與市場共識、公司揭露對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 銷量（台） vs 1–11 月實績＋12 月假設", f"=PL!F{B_['vol']}", "=4121914+vol_dec", "同一來源，差應為 0；12 月為假設"),
          ("FY2026 前三季營收（模型） vs 第三季報告 566,303.7", f"={S9('h_rev')}", "=566303.672", "資料商季度數字加總與公司報告差在四捨五入"),
          ("FY2026 營收（模型） vs FY2025", f"=PL!F{B_['rev']}", "=h_rev_25", "公司不給全年營收指引；共識未取得"),
          ("FY2026 汽車分部毛利率隱含值（全公司毛利 − 手機部件 × 6.29%）÷ 汽車分部", f"=(PL!F{B_['gp']}-PL!F{B_['hs']}*hgm)/PL!F{B_['auto']}", "=agm_B", "基準 FY2027 起毛利率；2026 隱含值高於基準時表示基準偏保守"),
          ("FY2027 EPS（模型，港元） vs 現價隱含（÷ 資料商前瞻 P/E 10.31）", f"=PL!G{B_['epshk']}", "=54.75/10.31", "資料商前瞻 P/E 10.31（頁面 2026-12-05、股價 54.75；未查核分母年度，不作依據）"),
          ("加權目標價 vs 賣方平均目標價（港元）", "=tp", "=cons_tp", "賣方 25 位平均（頁面 2026-12-05；Interested-party）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_byd.py 格點搜尋；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_byd.py 以 LibreOffice 重算每一案例）；結果為常數快照。估值評等只看上檔空間；另列各案的收支關卡（情境 B）"
    SE["A2"] = ("每案只改一個鍵（或一組同源鍵），其他輸入維持基準。汽車分部毛利率與每台營收是不同來源的假設，未設聯動。"
                "「WACC 9%」案以 WACC 調整把基準 WACC 拉到 9%（第五批補充第 4 節）。業外淨額率只影響 EPS、淨現金滾算與第四季，DCF 與 Comparable 幾乎不受影響")
    SE["A3"] = "build_id"; SE["D3"] = sens["build_id"] if sens else "（基準檔）"
    SE["A4"] = "In 頁輸入指紋（敏感度重算時）"; SE["D4"] = sens["fp_sum"] if sens else 0
    SE["A5"] = "In 頁輸入指紋（本檔即時）"; SE["D5"] = f"=SUM(In!E4:E{last_in - 1})"
    SE["A6"] = "基準目標價（敏感度重算時，港元）"; SE["D6"] = sens["base"]["tp"] if sens else 0
    SE["A7"] = "模型狀態"; SE["D7"] = f'=IF(AND(ABS(D5-D4)<=1E-6*MAX(1,ABS(D4)),ABS(Val!B{r_tp}-D6)<1E-6),"CURRENT","STALE")'
    hdr(SE, 9, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "收支關卡（情境 B，百萬人民幣）"])
    sr = 10
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, f"=D{sr}/Val!$B${r_tp}-1")
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, f"=F{sr}/Val!$B${r_dcft}-1")
            SE.cell(sr, 8, f'=IF(D{sr}/px-1>0.5,"強力買進",IF(D{sr}/px-1>0.25,"買進",IF(D{sr}/px-1>=-0.25,"中立",IF(D{sr}/px-1>=-0.5,"放空","強力放空"))))')
            SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "+0.0%;-0.0%"; SE[f"G{sr}"].number_format = "+0.0%;-0.0%"; SE[f"D{sr}"].number_format = "0.00"; SE[f"F{sr}"].number_format = "0.00"; SE[f"I{sr}"].number_format = "#,##0"
            sr += 1
        SE.cell(sr + 1, 1, "註：相對基準欄以本檔 Val 頁加權目標價（即時）為分母；模型狀態 STALE 表示 In 頁改過、須重跑 build_byd.py")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 36; SE.column_dimensions["C"].width = 20

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = f"對帳 — 本模型使用的線層級變數（線 2 智慧車：{LINE_REL}「下游取數」頁；建置時讀值）；與線模型不一致的自設值寫明理由"
    hdr(RE, 2, ["變數", "線模型儲存格", "線模型低", "線模型基準", "線模型高", "單位", "本模型用法", "一致性"])
    recs = []
    for nm, y, use, cons in ((CNT, 2026, "÷ 滲透率＝中國乘用車國內零售 2026 → In 零售 2026（情境 A＝高、B＝基準、C＝低）", "一致（直接讀值相除）"),
                             (CNT, 2030, "÷ 滲透率＝中國乘用車國內零售 2030 → In 零售 2030；情境 B 敏感度低／高＝線模型低／高", "一致；2031–2032 線模型下游取數無車數，本模型依 2026–2030 年複合成長率外推（自設）"),
                             (PEN, 2026, "In 城市 NOA 滲透率 2026；零售的除數；壓力係數的基期", "一致"),
                             (PEN, 2027, "In 城市 NOA 滲透率 2027", "一致"),
                             (PEN, 2028, "In 城市 NOA 滲透率 2028", "一致"),
                             (PEN, 2030, "In 城市 NOA 滲透率 2030；零售的除數", "一致"),
                             (PEN, 2032, "In 城市 NOA 滲透率 2032", "一致；三情境同用線模型基準值"),
                             ("中國 L3 滲透率", 2030, "未進公式（比亞迪 L3 車型與收費未揭露）", "—")):
        d = ln(nm, y)
        recs.append((f"{nm} {y}", f"下游取數!C{d['row']}:E{d['row']}", d["lo"], d["b"], d["hi"], d["unit"], use, cons))
    recs.append(("比亞迪國內份額", "線模型未建（只有全市場）", None, None, None, "%", "In 國內份額 FY2030（Assumed，情境 A／B／C）", "線模型無對應值（自設）：FY2026 約 15% 為國內銷量 ÷ 線模型零售；公司國內銷量為批發口徑、含商用車"))
    recs.append(("海外銷量", "線模型未建（中國國內零售口徑）", None, None, None, "台", "In 海外銷量 FY2030（Assumed）", "線模型無對應值（自設）"))
    recs.append(("每台汽車分部營收、汽車分部毛利率", "線模型未建（線模型每車智能內容是供應商口徑）", None, None, None, "—", "In 每台營收年變動、汽車分部毛利率（Assumed）", "線模型無對應值（自設）"))
    recs.append(("城市 NOA 普及對比亞迪毛利率的影響", "線模型未建", None, None, None, "x", "In 壓力係數（基準 0；高案 0.10 只進 Sens）", "自設；無量化證據，基準不調整"))
    for i, row in enumerate(recs, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(recs) + 1
    RE.cell(i, 1, "實體 AI 分部比重").font = BOLD
    RE.cell(i + 1, 1, "單獨計價的自駕／軟體營收占營收"); RE.cell(i + 1, 2, "未揭露"); RE.cell(i + 1, 7, "公司營收只分汽車、手機部件兩分部；天神之眼輔助駕駛隨車標配，未單獨列示")
    RE.cell(i + 2, 1, "汽車分部（線 2 智慧車整車）占 FY2025 營收"); RE.cell(i + 2, 4, f"=Val!B{r_vsh}"); RE.cell(i + 2, 6, "%"); RE.cell(i + 2, 7, "整車即智慧車；占估值比重未拆分（本模型整家估值，沒有獨立的自駕模組）")
    RE[f"D{i + 2}"].number_format = "0.0%"
    RE.cell(i + 3, 1, "評等由哪個分部決定"); RE.cell(i + 3, 2, "汽車分部"); RE.cell(i + 3, 7, "汽車分部毛利率、國內份額與海外銷量決定目標價；手機部件分部毛利率約 6%，占營收約兩成、占利潤不到一成")
    RE.column_dimensions["A"].width = 36; RE.column_dimensions["G"].width = 50; RE.column_dimensions["H"].width = 60

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("供應商帳期縮短（應付帳款＋應付票據約 2,516 億人民幣，2026 前三季應付票據增 564 億）", "是（Sens：一次性營運資金流出、營運資金比率）", "事件型尾端風險只進 Sens，不進基準", "應付票據餘額、應付天數；主管機關對車廠帳期的規範"),
             ("中國乘用車市場下滑與價格競爭（插混銷量年減）", "是（情境 C：零售低值、國內份額、每台營收、毛利率）", "情境 C", "乘聯會月度零售、比亞迪月銷量"),
             ("海外擴張受關稅與貿易限制（歐盟反補貼稅、各國關稅）", "部分（海外銷量情境 C 與 Sens）", "政策不可預測", "月度海外銷量、海外工廠投產"),
             ("存貨與應收快速增加（2026 前三季存貨 +60%、應收 +53%）", "部分（營運資金比率 Sens）", "原因公司未細拆（海外業務）", "存貨週轉、應收帳款天數"),
             ("城市 NOA 標配的責任與成本（L3 車廠擔責）", "部分（壓力係數，基準 0；高案進 Sens）", "無量化證據", "中國城市 NOA 滲透率（線模型）、汽車分部毛利率"),
             ("匯兌損失（2026 前三季財務費用 73.7 億，去年同期為收益）", "部分（業外淨額率 Sens）", "匯率不可預測", "人民幣匯率、海外營收占比"),
             ("A／H 股價差：市值以 H 股價 × 總股數近似", "否", "A 股價不在收盤檔", "A／H 溢價")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 40

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([Q3, AR25, FS24, SAI, SAC, SAS, YB, CEV, YCL, CNRF, DAMO, LIM + "（理想現行 EV ÷ 營收）", XPM + "（小鵬、Tesla、小米 EV ÷ 營收）",
                            LINE_REL + "（下游取數）", "physical_ai/map/profiles/1211.md（背景；數字已另行查證）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    bid = sens["build_id"] if sens else "（基準檔）"
    RD["A1"] = f"比亞迪 BYD（1211.HK）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-01（2026 年第三季報告、11 月產銷快報）；成品日 2026-12-30；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（H 股收盤 "&TEXT(px,"0.00")&" 港元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：比亞迪是靠賣車賺錢的智慧車車廠，輔助駕駛（天神之眼）隨車標配、沒有單獨收費的營收；股價由「國內份額守不守得住、海外銷量能長多快、汽車分部毛利率能否維持兩成」決定；上檔只來自低折現率下的現金流折現，同業比較低於現價——汽車分部營收＝（中國乘用車國內零售〔線模型〕× 國內份額＋海外銷量）× 每台營收"
    RD["A4"] = (f'="在汽車分部毛利率 FY2027 起 "&TEXT(agm_B,"0.0%")&"、國內份額 FY2030 "&TEXT(dshr_fy30_B,"0.0%")&"、海外銷量 FY2027 "&TEXT(ovs_fy27_B/10000,"0")&" 萬台、FY2030 "&TEXT(ovs_fy30_B/10000,"0")&" 萬台、同業 EV ÷ 營收中位數 "&TEXT(evs_med,"0.00")&" 倍且不另調整的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 港元（DCF "&TEXT(Val!B{r_dcft},"0.00")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬人民幣）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 港元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。WACC／ke／g／RONIC＝"&Val!B{r_wk}&"；每股淨現金 "&TEXT(Val!B{r_ncps},"0.00")&" 港元；比亞迪現行 EV ÷ 近四季營收 "&TEXT(Val!B{r_evs},"0.00")&" 倍、同業中位數 "&TEXT(evs_med,"0.00")&" 倍；現價 ÷ FY2027 EPS "&TEXT(Val!B{r_pe},"0.0")&" 倍"'
    RD["A6"] = "失效條件（可觀察）：單季全公司毛利率連兩季低於 16%；月度國內銷量（總銷量 − 海外）連三個月年減超過 20%；月度海外銷量連三個月低於 12 萬台；應付票據單季減少超過 300 億人民幣而營收未下滑"
    RD["A7"] = "範圍：不讀 Siliconomics／Tokenomics／Wattonomics（算力線）；車用晶片（含自研晶片）規格與成本不在本模型；手機部件分部（比亞迪電子）只用成長率與毛利率。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = f'="實體 AI 比重：單獨計價的自駕或軟體營收公司未揭露（隨車標配）；汽車分部占 FY2025 營收 "&TEXT(Val!B{r_vsh},"0.0%")&"，整車屬線 2 智慧車；占估值比重未拆分；評等由汽車分部（毛利率、國內份額、海外銷量）決定"'
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
LO = "file://" + os.path.join(tempfile.gettempdir(), "lo_byd")   # LibreOffice 私有設定檔
def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for attempt in range(2):
        try:
            subprocess.run(["soffice", f"-env:UserInstallation={LO}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + srcs,
                           check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
            break
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", "lo_byd"], check=False)
            if attempt: raise
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value, wacc=wb["DCF"]["B7"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs, with_dr=False):
    d = tempfile.mkdtemp(prefix="byd_"); paths = []; VR = DR = None
    for i, ov in enumerate(ovs):
        p = os.path.join(d, f"c{i:03d}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = []
    for j in range(0, len(paths), 12):
        outs += recalc_many(paths[j:j + 12], os.path.join(d, "o"))
    vals = [read_vals(o, VR, DR if with_dr else None) for o in outs]
    shutil.rmtree(d, ignore_errors=True); return vals

def in_row(k):
    for row in ROWS:
        if row[0] == k: return row
    raise KeyError(k)
def in_val(k, col): return in_row(k)[{"lo": 3, "base": 4, "hi": 5}[col]]

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

NUMV = {"beta": {"lo": (0.67 * 0.39 + 0.33 + 0.67 * 0.56 + 0.33) / 2 - 0.3, "hi": (0.67 * 0.39 + 0.33 + 0.67 * 0.56 + 0.33) / 2 + 0.3}}
def rating(u): return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad

def short(lab):
    return re.sub(r"（[^）]*）$", "", lab).replace("情境 B：", "").strip()


def main():
    if "--raw" in sys.argv:
        ov = json.loads(os.environ.get("BYD_OVERRIDE", "{}"))
        build(sys.argv[sys.argv.index("--raw") + 1], ov); return
    px0 = in_val("px", "base")
    specs = []   # (drv, set, key, ov)
    for row in ROWS:
        if row[0] == "sec": continue
        k = row[0]
        if "只作對照，不進模型" in (row[8] or "") or "只作對照，不進模型" in row[1]: continue
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k in NUMV: v = NUMV[k][side]
            if v is None: continue
            b_ = in_val(k, "base")
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            specs.append((short(row[1])[:40] + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k, {k: v}))
    for s in SC:
        specs.append((f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}", {f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
    specs.append(("營運價值以 Comparable 計為零（Comparable 只計淨現金）", "rel_k＝0", "rel_k", {"rel_k": 0.0}))
    specs.append(("只看 DCF", "w_dcf＝1", "w_dcf", {"w_dcf": 1.0}))
    vals = run_cases([{}] + [s[3] for s in specs], with_dr=True)
    base = vals[0]; print("基準", base)
    # WACC 9% 案（第五批補充第 4 節）
    adj9 = 0.09 - base["wacc"]
    v9 = run_cases([{"wacc_adj": adj9}])[0]
    cases = []
    for (drv, st, key, ov), v in zip(specs, vals[1:]):
        for kk in ("alt_dcf", "alt_tp", "wacc"): v.pop(kk, None)
        cases.append(dict(drv=drv, set=st, key=key, **v)); print(drv, round(v["tp"], 3), v["rt"], round(v["gate"]))
    v9.pop("wacc", None)
    cases.append(dict(drv="WACC 9%（基準 WACC 拉到 9%）", set=f"wacc_adj＝{adj9:.4f}", key="wacc_adj", **v9)); print("WACC 9%", v9)
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1   # 用換價後的現價
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    # 反解：格點搜尋（兩輪），找使上檔＝0、升一級、降一級的值
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    targets = [("目標價＝現價（上檔 0%）", 0.0)] + ([(f"升一級邊界（上檔 {upper:+.0%}）", upper)] if upper is not None else []) + ([(f"降一級邊界（上檔 {lower:+.0%}）", lower)] if lower is not None else [])
    revs = []
    NG = 12
    for key, b0, lo_, hi_, note in (("vm_sh", 0.0, -0.15, 0.06, "汽車分部毛利率平移（三情境同加；情境 B 基準 20.5%）"),
                                    ("dshr_fy30_B", 0.145, 0.0, 0.25, "情境 B 國內份額 FY2030（情境 A／C 不動）"),
                                    ("wacc_adj", 0.0, -0.01, 0.10, "WACC 調整（加在基準 WACC 上；DCF 與 Comparable 中只動 DCF）")):
        grid = [lo_ + (hi_ - lo_) * i / NG for i in range(NG + 1)]
        ups = [v["up"] for v in run_cases([{key: x} for x in grid])]
        fine = []
        for lab, tgt in targets:
            br = next((i for i in range(NG) if (ups[i] - tgt) * (ups[i + 1] - tgt) <= 0), None)
            fine.append(br)
        reqs = []
        for br in fine:
            if br is not None: reqs += [grid[br] + (grid[br + 1] - grid[br]) * j / 6 for j in range(7)]
        fv = [v["up"] for v in run_cases([{key: x} for x in reqs])] if reqs else []
        pos = 0
        for (lab, tgt), br in zip(targets, fine):
            if br is None:
                revs.append(dict(label=lab, key=key, val=f"區間 {lo_:g}～{hi_:g} 內無解", base=b0, note=note)); continue
            xs = reqs[pos:pos + 7]; us = fv[pos:pos + 7]; pos += 7
            j = next((j for j in range(6) if (us[j] - tgt) * (us[j + 1] - tgt) <= 0), 0)
            x = xs[j] + (xs[j + 1] - xs[j]) * ((tgt - us[j]) / (us[j + 1] - us[j]) if us[j + 1] != us[j] else 0)
            revs.append(dict(label=lab, key=key, val=x, base=b0, note=note)); print("反解", key, lab, x)
    fp = fingerprint(); bid = f"byd-{VER}-{fp}"
    tmp = tempfile.mkdtemp(prefix="bydf_"); raw = os.path.join(tmp, NAME)
    sens = dict(build_id=bid, fp=fp, fp_sum=0, base=base, cases=cases, wacc9=adj9)
    VR, PR, DR = build(raw, {}, sens, revs)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    wbv = openpyxl.load_workbook(out, data_only=True); sens["fp_sum"] = wbv["Sens"]["D5"].value
    VR, PR, DR = build(raw, {}, sens, revs)
    out = recalc_many([raw], os.path.join(tmp, "o2"))[0]
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    shutil.copy(out, os.path.join(dist, NAME))
    shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(os.path.join(dist, NAME), data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("模型狀態", wbv["Sens"]["D7"].value)
    nn, bad = scan_names(os.path.join(dist, NAME)); print("具名儲存格", nn, "個；不合規", bad); assert not bad, bad
    json.dump(dict(build_id=bid, base=base, cases=cases, rev=revs, names=nn, bad_names=bad, wacc9=adj9), open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    json.dump(dict(company="比亞迪 BYD", ticker="1211.HK", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=v, unit="百萬人民幣", source=AR25 + " 營業收入構成（分行業）")
                                      for n, l, v in (("汽車、汽車相關產品及其他產品", "汽車、汽車相關產品及其他產品（分部營收）", 648645.636),
                                                      ("手機部件、組裝及其他產品", "手機部件、組裝及其他產品（分部營收）", 155236.528))],
                   sublines=[],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：銷量 × 每台營收 − 汽車分部（應為 0）"],
                   note="公司年報分兩個業務分部（汽車、汽車相關產品及其他產品；手機部件、組裝及其他產品），另有「其他」82.8 百萬（FY2025）列在差額列。命題模組（國內零售 × 份額＋海外銷量）驅動汽車分部；自駕沒有單獨揭露的營收，不設子列"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    write_readme(os.path.join(dist, NAME), VR, PR, bid, sens, revs)


def write_readme(path, VR, PR, bid, sens, revs):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"
    IV = {I.cell(r, 1).value: I.cell(r, 5).value for r in range(1, I.max_row + 1) if isinstance(I.cell(r, 1).value, str)}
    inv = lambda k: IV[k]
    base_tp = g(f"B{VR['tp']}"); px = inv("px"); base_rt = g(f"B{VR['rt']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / base_tp - 1))[:12]
    rvv = lambda r: r["val"] if isinstance(r["val"], str) else f"{r['val']:.4f}"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvv(r)} | {r['base']:.4f} | {r['note']} |" for r in revs)
    def yr(s, k, fm="{:,.0f}"):
        return " | ".join(fm.format(P[f'{COL[y]}{PR[s][k]}'].value) if isinstance(P[f'{COL[y]}{PR[s][k]}'].value, (int, float)) else "—" for y in YRS)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['ca'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(rating(c["tp"] / px - 1) for c in sens["cases"]))
    diff = [c for c in sens["cases"] if rating(c["tp"] / px - 1) != base_rt]
    gneg = [c for c in sens["cases"] if c.get("gate") is not None and c["gate"] < 0]
    gate_b = g(f"C{VR['gate']}")
    c9 = next(c for c in sens["cases"] if c["drv"].startswith("WACC 9%"))
    cz = next(c for c in sens["cases"] if c["set"] == "rel_k＝0"); cd = next(c for c in sens["cases"] if c["set"] == "w_dcf＝1")
    cb = next(c for c in sens["cases"] if c["set"] == "w_B＝1，其餘 0")
    def rvf(key, lab):
        r = next((r for r in revs if r["key"] == key and lab in r["label"]), None)
        return None if r is None or isinstance(r["val"], str) else r["val"]
    def rtxt(key, lab, fm):
        v = rvf(key, lab); return "區間內無解" if v is None else fm(v)
    DB = wb["DCF"]
    wacc_b = DB["B7"].value
    tvs = [DB[f"B{find_row(DB, '終值占 EV', s)}"].value for s in SC]
    txt = f"""# physical_ai/byd — 比亞迪 BYD（1211.HK）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

港交所主板（H 股 1211）與深交所（A 股 002594）兩地上市；財報人民幣（中國企業會計準則）、股價與目標價港元（H 股；以收盤檔 {str(inv('px_date'))[:10]} 的 HKD=X 與 CNY=X 換算，1 人民幣＝{inv('fx_hk'):.4f} 港元）。A 股不在收盤檔，市值以 H 股價 × 總股數近似。本 README 的數字由 `build_byd.py` 從重算後的成品讀出產生，不手寫。

**{RD['A8'].value}**

**本版沒有做的部分（高不確定性原則：證據到哪裡判斷到哪裡）：** 沒有車型別（純電、插混、品牌）銷量與毛利拆分；沒有國內與海外的單價與毛利拆分（公司未揭露，海外只有銷量）；沒有自駕或軟體的獨立營收模組（隨車標配、未揭露）；沒有電池外售與儲能的拆分（併在汽車分部）；城市 NOA 標配對毛利率的影響沒有量化證據，基準不調整、只列 Sens；季度分部營收未取得；FY2023、FY2024 銷量本輪未回原文核對。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**證據邊界：** 這個結論主要建立在 Assumed 與 Analogy 輸入上（汽車分部毛利率、國內份額、海外銷量、同業倍數），不是獨立證據。DCF 的 WACC 只有 {wacc_b*100:.2f}%（人民幣 rf {inv('rf')*100:.2f}%、β {inv('beta'):.3f}），終值占企業價值 {tvs[1]*100:.0f}%（情境 B），使 DCF 對折現率極敏感：**WACC 拉到 9% 時加權目標價 {f2(c9['tp'])} 港元（{pc(c9['tp']/px-1)}，{rating(c9['tp']/px-1)}）**。只看情境 B 為 {f2(cb['tp'])} 港元（{pc(cb['tp']/px-1)}）；只看 DCF 為 {f2(cd['tp'])} 港元（{pc(cd['tp']/px-1)}）；Comparable 一腿只計淨現金（本業算零）為 {f2(cz['tp'])} 港元（{pc(cz['tp']/px-1)}）。

## 估值（評價日 2026-12-31；目標時點約 12 個月；港元）
| 情境 | DCF（推到 12 個月後） | Comparable（EV ÷ 營收＋淨現金） | 情境目標價 | 收支關卡（百萬人民幣） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(base_tp)} 港元**（DCF {f2(g(f"B{VR['dcf']}"))}、Comparable {f2(g(f"B{VR['cmp']}"))}），現價 {f2(px)}（{str(inv('px_date'))[:10]} H 股收盤），上檔 {pc(g(f"B{VR['up']}"))}，估值評等 **{base_rt}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B FY2026–30 自由現金流扣股利 {gate_b:,.0f} 百萬人民幣）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 收支關卡口徑：FCFF 扣現金股利；FY2026 前三季用實際營業現金流 − 資本支出（{inv('ocf_9m'):,.0f} − {inv('cx_9m'):,.0f}），第四季起用模型；FY2026 合計 {P[f"F{PR['B']['fcfad']}"].value:,.0f}。關卡公式為 `SUM(PL!F{PR['B']['fcfad']}:J{PR['B']['fcfad']})`，Val 頁另有「收支關卡 − 五格相加」檢查列（應為 0）。Sens {len(sens['cases'])} 案中有 {len(gneg)} 案的關卡為負。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC；人民幣現金流、人民幣 10 年期 rf，g 受 rf 上限）50%＋Comparable 50%（同業 5 家 EV ÷ 近四季營收中位數 {inv('evs_med'):.3f} 倍 × FY2027 營收＋淨現金；**Comparable 取用年度 FY2027**）。相對倍數係數 1.00（未調整：缺同期歷史相對倍數；第五批統一口徑）；Sens 另列 0.5 與 0。
- 同業（5 家中國車廠）：理想 {inv('evs_li'):.2f}、小鵬 {inv('evs_xpeng'):.2f}、蔚來 {inv('evs_nio'):.2f}、吉利 {inv('evs_geely'):.2f}、零跑 {inv('evs_leap'):.2f}（股價都隨每週收盤更新）。第一輪用的零跑 0.31 是 10 月 20 日的舊值，剛好又是中位數；換成同期報價後中位數由 0.31 降到 {inv('evs_med'):.2f}，評等由買進變中立。Tesla 與小米 v0.1 列入中位數、v0.2 改為只作對照。長城、長安、奇瑞未取數。前瞻 P/E 不用：同業多數虧損或接近損益兩平；唯一明顯獲利的吉利約 5.3 倍，也低於比亞迪。
- 淨現金（DCF 與 Comparable 同口徑）：現金及交易性金融資產 {inv('cash_v'):,.0f} ＋ 定期存款 {inv('cd_v'):,.0f}（2026-06-30）− 有息借款 {inv('debt_v'):,.0f} − 租賃 {inv('lease_v'):,.0f} ＋ 非營業權益投資（帳面）{inv('inv_v'):,.0f} − 少數股東權益（帳面）{inv('mi_v'):,.0f} − 永續債 {inv('perp_v'):,.0f} ＝ {DB['B10'].value:,.0f} 百萬人民幣（每股 {f2(g(f"B{VR['ncps']}"))} 港元）。應付帳款＋應付票據為市值的 {g(f"B{VR['pay']}")*100:.0f}%，列營運資金、不列淨債務。
- 比亞迪現行 EV ÷ 近四季營收 {g(f"B{VR['evs']}"):.2f} 倍（相對同業中位數 {g(f"B{VR['rel']}"):.2f}）；加權目標價隱含 EV ÷ FY2027 營收 {g(f"B{VR['ievs']}"):.2f} 倍、÷ 情境 B FY2027 EPS {g(f"B{VR['tpe']}"):.1f} 倍；現價 ÷ FY2026 EPS {g(f"B{VR['pe26']}"):.1f} 倍、÷ FY2027 EPS {g(f"B{VR['pe']}"):.1f} 倍。賣方 25 位平均目標價 {inv('cons_tp'):.2f} 港元（資料商頁面 2026-12-05，晚於股價基準日，只作對照）。
- 期間：評價日 2026-12-31 到目標時點一年；持有期間（股價日到目標時點）{g(f"B{VR['pd2']}"):.2f} 年；上檔空間不是年化報酬。

## 營收分部（官方分部；PL 頁三情境，情境 B，百萬人民幣）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| 國內銷量（台） | {yr('B','dom')} |
| 海外銷量（台） | {yr('B','ovs')} |
| 汽車銷量（台） | {yr('B','vol')} |
| 每台汽車分部營收（萬人民幣） | {yr('B','rpv','{:.2f}')} |
| 汽車、汽車相關產品及其他產品 | {yr('B','auto')} |
| 手機部件、組裝及其他產品 | {yr('B','hs')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 歸屬母公司股東淨利 | {yr('B','ni')} |
| EPS（人民幣） | {yr('B','eps','{:.2f}')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |

- FY2023–FY2025 實績（年報、審計報表、資料商季表）；FY2026＝前三季實績＋第四季模型（10、11 月實績銷量＋12 月假設 {inv('vol_dec'):,.0f} 台；每台營收同第三季）；FY2027 起為模型。歷史年國內／海外未拆（「—」）。
- 命題模組：國內銷量＝中國乘用車國內零售（線模型 v0.3：城市 NOA 新車數 ÷ 滲透率，2026 與 2030 年讀值，其餘年內插外推）× 國內份額（FY2026 {P[f"F{PR['B']['dshr']}"].value*100:.1f}% → FY2030 情境 B {inv('dshr_fy30_B')*100:.1f}%）；海外 FY2026 {P[f"F{PR['B']['ovs']}"].value/10000:,.0f} 萬台 → FY2030 情境 B {inv('ovs_fy30_B')/10000:,.0f} 萬台；每台汽車分部營收 FY2026 {P[f"F{PR['B']['rpv']}"].value:.2f} 萬人民幣起每年 {inv('rpv_g_B')*100:+.0f}%。
- 費用：銷管 {inv('sga_r')*100:.1f}%、研發 {inv('rd_r')*100:.1f}%、其他 {inv('oox_r')*100:.1f}% × 營收；業外 {inv('nonop_r')*100:.1f}% × 營收；稅率 {inv('tax_w')*100:.1f}%；少數股東 {inv('nci_r')*100:.1f}%。
- 現金流：折舊攤銷 {inv('da_r')*100:.1f}% × 營收；資本支出 ÷ 營收由 FY2026 實際比率線性收斂到 FY2030 {inv('cx_fy30')*100:.0f}%；營運資金增加＝{inv('fc_wc')*100:.0f}% × 營收增量；現金股利＝{inv('po_r')*100:.0f}% × 前一年歸母淨利。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 汽車分部毛利率 FY2027 起：情境 A／B／C {inv('agm_A')*100:.1f}%／{inv('agm_B')*100:.1f}%／{inv('agm_C')*100:.1f}%（Assumed；FY2024 22.3%、FY2025 20.5%）。
- 國內份額 FY2030：{inv('dshr_fy30_A')*100:.1f}%／{inv('dshr_fy30_B')*100:.1f}%／{inv('dshr_fy30_C')*100:.1f}%；海外銷量 FY2027：{inv('ovs_fy27_A')/10000:,.0f}／{inv('ovs_fy27_B')/10000:,.0f}／{inv('ovs_fy27_C')/10000:,.0f} 萬台、FY2030：{inv('ovs_fy30_A')/10000:,.0f}／{inv('ovs_fy30_B')/10000:,.0f}／{inv('ovs_fy30_C')/10000:,.0f} 萬台；每台營收年變動 {inv('rpv_g_A')*100:+.0f}%／{inv('rpv_g_B')*100:+.0f}%／{inv('rpv_g_C')*100:+.0f}%（Assumed）。
- 中國乘用車國內零售 2026／2030（萬台，線模型 v0.3）：情境 A {inv('mkt_fy26_A'):,.0f}／{inv('mkt_fy30_A'):,.0f}、B {inv('mkt_fy26_B'):,.0f}／{inv('mkt_fy30_B'):,.0f}、C {inv('mkt_fy26_C'):,.0f}／{inv('mkt_fy30_C'):,.0f}（Derived）。
- 折現：rf {inv('rf')*100:.2f}%（人民幣 10 年期，逾期、跨模型一致）、β {inv('beta'):.3f}（自身 0.39 與 5 家中國車廠中位數 0.56，Blume 調整後中位數）、ERP 5%、中國國家風險 0.91%、kd＝rf＋1pt、g＝MIN(3%, rf)、RONIC＝WACC。
- 評價日股數 {inv('sh_v'):,.1f} 百萬股（總股本；庫存股未扣，股數未取得）；12 個月股利 {inv('dps_tgt'):.3f} 人民幣（FY2025 每 10 股 3.58 元）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 汽車分部毛利率（agm、gm_q4） | 年報、半年報汽車分部毛利率；季度全公司毛利率（2026 第三季 18.0%） |
| 國內份額（dshr_fy30） | 月度（總銷量 − 海外）÷ 乘聯會月零售 |
| 海外銷量（ovs_fy27、ovs_fy30） | 月度海外銷量（2026 年 11 月 172,834） |
| 每台汽車分部營收（rpv_g） | 半年報汽車分部營收 ÷ 銷量 |
| 同業倍數與相對倍數（evs_med、rel_k） | 比亞迪 EV ÷ 近四季營收對同業中位數（現行 {g(f"B{VR['evs']}"):.2f} 對 {inv('evs_med'):.2f}） |
| 資本支出收斂（cx_fy30） | 季報購建長期資產現金支出 ÷ 營收（2026 前三季 15.4%） |
| 營運資金與帳期（fc_wc、wc_reset） | 應付票據、應付帳款、合同負債餘額 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。各 Sens 案例的估值評等出現「{'、'.join(rts)}」。

**區間穩健性：** 基準評等為{base_rt}，距最近級距邊界 {g(f"B{VR['dist']}"):.1f} 個百分點；Sens 共 {len(sens['cases'])} 案中有 {len(diff)} 案的估值評等與基準不同（最低 {min(c['tp'] for c in sens['cases']):.2f} 港元：{min(sens['cases'], key=lambda c: c['tp'])['drv']}；最高 {max(c['tp'] for c in sens['cases']):.2f} 港元：{max(sens['cases'], key=lambda c: c['tp'])['drv']}）。{'評等只在點值成立，**不穩健**。' if diff else '各案評等相同。'}反解：汽車分部毛利率三情境同時平移 {rtxt('vm_sh', '現價', lambda v: f'{v*100:+.1f}pt')} 時目標價等於現價，平移 {rtxt('vm_sh', '降一級', lambda v: f'{v*100:+.1f}pt')} 即降一級；WACC 加 {rtxt('wacc_adj', '降一級', lambda v: f'{v*100:+.1f}pt')} 即降一級、加 {rtxt('wacc_adj', '現價', lambda v: f'{v*100:+.1f}pt')} 時目標價等於現價；情境 B 國內份額 FY2030 降到 {rtxt('dshr_fy30_B', '現價', lambda v: f'{v*100:.1f}%')} 時目標價等於現價。

## 敏感度（整本重算；Sens 頁；影響最大的 12 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 | 收支關卡（情境 B） |
|---|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/base_tp-1)} | {rating(c['tp']/px-1)} | {c['gate']:,.0f} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁。**WACC 9% 時的評等：{rating(c9['tp']/px-1)}**（加權目標價 {f2(c9['tp'])} 港元、DCF {f2(c9['dcf'])} 港元）。

## 反解（整本重算，格點搜尋；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
讀線 2 智慧車模型 `{LINE_REL}`（版號最新）「下游取數」：中國城市 NOA 新車數（2026、2030）÷ 中國城市 NOA 滲透率＝中國乘用車國內零售 → In `mkt_fy26_*`、`mkt_fy30_*`（情境 A＝高、B＝基準、C＝低）；城市 NOA 滲透率 2026／2027／2028／2030／2032 基準值 → In `noa_pen_fy*`（儲存格列在「對帳」頁）。**與線模型不一致或線模型沒有的地方：** (1) 線模型下游取數沒有 2031–2032 年車數，本模型依 2026–2030 年複合成長率外推；(2) 國內份額、海外銷量、每台營收、汽車分部毛利率線模型未建，為本模型自設（Assumed）；(3) 公司國內銷量為批發口徑、含商用車，與線模型零售口徑不同，份額是近似；(4) 城市 NOA 普及壓力係數為自設，基準 0。

## 限制與未取得資料
- 未取得：季度分部營收、汽車分部 2026 年毛利率、國內與海外的單價與毛利、FY2023–FY2024 期末營運資金明細；FY2023、FY2024 銷量與歷年股利本輪未回原文核對。
- 歷史營業利益與費用拆分採資料商（S&P）重編口徑，與中國準則「營業利潤」不同（後者含財務費用、投資收益、資產減值）；稅前利益、所得稅、歸母淨利與公司報告一致。折舊攤銷取自資料商。
- 同業 5 家、少於 8 家，不做迴歸；吉利為 2026-12-21、零跑為 2026-12-08 的報價，蔚來的淨現金與營收仍是第三季財報前的值。
- 2027 年海外目標 250 萬輛來自券商整理的管理層會議（路透社報導的轉述），公司沒有正式公告。
- β 兩來源都偏低，使 WACC 低、DCF 高。README 已列 WACC 9% 時的評等。
- 12 月銷量與第四季毛利率為假設；現價日後的事件（含 12 月初股價下跌）未納入。
- 2026-12-24 已由未參與製作的代理重查：換掉停在 10 月的零跑倍數後，評等由買進改為中立。

## 核對結果（建置後執行；指令見下）
CHECKS_PLACEHOLDER

## 檔案
- `build_byd.py`：建置＋整本重算 Sens／反解＋產生本 README、`segments.json`、`sens.json`。
- `dist/{NAME}`：成品（工作表 README、In、Hist、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 核對指令
```
python3 tools/in_layout/check_in_layout.py physical_ai/byd/dist/{NAME}
python3 tools/sens_coverage/check_sens_coverage.py physical_ai/byd/dist/{NAME} --require-keycol
python3 tools/model_governance/check_governance.py physical_ai/byd/dist/{NAME} --html physical_ai/byd/dist/{NAME[:-5]}.html
python3 tools/model_governance/check_rating_gate.py physical_ai/byd/dist/{NAME} --strict
python3 tools/model_governance/check_zero_rows.py physical_ai/byd/dist/{NAME}
python3 tools/model_governance/check_cached_values.py physical_ai/byd/dist/{NAME}
python3 tools/segment_check/check_segments.py physical_ai/byd
python3 tools/company_html/check_company_html.py physical_ai/byd
python3 tools/company_html/check_layout_v13.py physical_ai/byd/dist/{NAME[:-5]}.html --xlsx physical_ai/byd/dist/{NAME}
python3 tools/model_governance/excel_names.py --check physical_ai/byd/dist/{NAME}
```

## 版本紀錄
- v0.4（2026-12-31）：同業法的淨現金推到目標時點，和所乘營收（或 EBITDA）同一時點（標準規格 v1.1.5）：加第四季與 FY2027 的模型自由現金流與稅後業外、扣股利；原本停在評價日。營運假設與現金流折現未改。
- v0.3（2026-12-30）：依外部稽核修正淨現金，營運假設未改。資產端補計定期存款與大額存單 27,559（2026-06-30）、其他非流動金融資產 4,241，並排除受限資金 1,206；負債端補計超短期融資券 5,022、永續債 17,081。兩端合計淨現金增加 8,491 百萬人民幣。FY2025 折舊攤銷改用年報 80,526（原 78,571）。加權目標價 69.15、上檔 +24.1%、估值評等 中立；同一收盤下前版為 68.06、+19.4%、中立。永續債若改列有息負債，評等不變；若只補資產不補負債，會誤升為買進。
- v0.2（2026-12-24）：同業改為 5 家中國車廠（移除 Tesla、小米），EV ÷ 營收中位數 0.86 → 0.26 倍（報價換到 12 月；第一輪曾用 0.31）；2027 年海外銷量改用月銷年化與公司目標的中點 228 萬台（原約 209 萬台）；β 第二來源由 2024 年的過期頁面改為同業中位數（0.638 → 0.648）。加權目標價 68.06、上檔 +19.4%、估值評等 中立。
- v0.1（2026-12-07）：初版（以 12 月 23 日收盤 56.55 計：加權目標價 100.69、上檔 +78.1%、強力買進）。
"""
    chk_path = os.path.join(HERE, "checks.txt")
    chk = open(chk_path).read().strip() if os.path.exists(chk_path) else "尚未執行（建置後跑下列指令，結果寫入 checks.txt 再重產本檔）。"
    open(os.path.join(HERE, "README.md"), "w").write(txt.replace("CHECKS_PLACEHOLDER", chk))


def find_row(ws, label, s):
    h = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == f"情境 {s}（{SCN[s]}）")
    return next(r for r in range(h, ws.max_row + 1) if ws.cell(r, 1).value == label)


if __name__ == "__main__":
    if "--readme" in sys.argv:
        sj = json.load(open(os.path.join(HERE, "sens.json")))
        VR, PR, DR = build(os.path.join(tempfile.mkdtemp(prefix="bydr_"), "x.xlsx"), {}, dict(build_id=sj["build_id"], fp_sum=0, base=sj["base"], cases=sj["cases"]), sj["rev"])
        write_readme(os.path.join(HERE, "dist", NAME), VR, PR, sj["build_id"], sj, sj["rev"])
    else:
        main()
