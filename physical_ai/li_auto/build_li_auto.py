# 理想汽車 Li Auto（2015.HK）個股模型 v0.2 — AI實體應用 Project（線 1b 智慧車：智慧車車廠）
# 用法：python3 physical_ai/li_auto/build_li_auto.py            → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、segments.json、sens.json
#       python3 physical_ai/li_auto/build_li_auto.py --raw OUT  → 只寫一本（讀環境變數 LIA_OVERRIDE 的 JSON 覆寫 In 頁基準值），供重算
# 會計年度＝曆年（12 月決算，US GAAP）。報表人民幣：金額百萬人民幣；交付量為台；每台收入為萬人民幣；股數百萬股（普通股；1 ADS＝2 股）；
# EPS 人民幣；股價、目標價港元（以收盤檔 HKD=X ÷ CNY=X 換算）。
# 結構：README、In、Hist、PL（三情境：命題模組 中國零售 × 份額 × 每台收入 → 官方營收線 → 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數（中國乘用車國內零售、城市 NOA 滲透率）於建置時讀線模型 physical_ai/lines/smart_car/dist/*.xlsx「下游取數」頁，寫成 In 頁常數並記錄儲存格。
# 不讀 Siliconomics／Tokenomics／Wattonomics 協調檔（實體 AI 線）。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, re, subprocess, shutil, hashlib, tempfile
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_理想汽車個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
LINE_REL = "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx"
LINE = os.path.join(ROOT, LINE_REL)
CSV = "physical_ai/data/closes2_20261109_20261120.csv"

# ---------------- 出處 ----------------
Q3 = "公司 2026 年第三季財報新聞稿（SEC 6-K 附件 99.1，2026-11-25）https://www.sec.gov/Archives/edgar/data/0001791706/000110465926131768/tm2630657d1_ex99-1.htm"
Q2 = "公司 2026 年第二季財報新聞稿（SEC 6-K 附件 99.1，2026-08-26）https://www.sec.gov/Archives/edgar/data/0001791706/000110465926101065/tm2624080d1_ex99-1.htm"
Q1 = "公司 2026 年第一季財報新聞稿（SEC 6-K 附件 99.1，2026-05-28）https://www.sec.gov/Archives/edgar/data/0001791706/000110465926067465/tm2615887d1_ex99-1.htm"
FY25 = "公司 2025 年第四季及全年財報新聞稿（SEC 6-K 附件 99.1，2026-03-12）https://www.sec.gov/Archives/edgar/data/1791706/000110465926026803/tm268559d1_ex99-1.htm"
FY24 = "公司 2024 年第四季及全年財報新聞稿（SEC 6-K 附件 99.1，2025-03-14；含 2023 比較期）https://www.sec.gov/Archives/edgar/data/1791706/000110465925023764/tm259135d1_ex99-1.htm"
MR7 = "港交所月報表 FF301（截至 2026-07-31，2026-08-06 提交）https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0806/2026080601301.pdf"
SAC = "stockanalysis.com 理想汽車現金流量表頁（資料商轉錄公司申報；人民幣百萬）https://stockanalysis.com/stocks/li/financials/cash-flow-statement/"
SAF = "stockanalysis.com 理想汽車 forecast 頁（資料商；報價 2026-11-03、預估更新 2026-10-21）https://stockanalysis.com/quote/hkg/2015/forecast/"
SAS = "stockanalysis.com 統計頁（資料商）"
YCL = f"Yahoo Finance 日線 2026-11-20 收盤（{CSV}）"
CNRF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與速騰聚創、地平線、舜宇模型同一取值，跨模型一致；逾期：與股價基準日相差逾 2 個交易日）"
DAMO = "Damodaran Country Risk Premium（2026-01）：China 0.91%（與其他中國模型同值）"
DAM = "Damodaran 全球產業 β 表（資料截至 2026 年 1 月）https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/BetasGlobal.html：Auto & Truck 165 家，槓桿 β 1.41、無槓桿 β 1.04、扣除現金後無槓桿 β 1.15"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
LM = "線模型（本專案；立場：無外部誘因，但輸入多為產業媒體 Interested-party）"


# ---------------- 線模型「下游取數」讀值 ----------------
def read_line():
    wb = openpyxl.load_workbook(LINE, data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(3, ws.max_row + 1):
        a, y = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a is None: continue
        out[(a, y)] = dict(row=r, lo=ws.cell(r, 3).value, b=ws.cell(r, 4).value, hi=ws.cell(r, 5).value, unit=ws.cell(r, 6).value)
    return out
LN = read_line()
def ln(name, y): return LN[(name, y)]
def lref(name, y, col): return f"下游取數!{col}{ln(name, y)['row']}"
PEN = "中國城市 NOA 滲透率"; CNT = "中國城市 NOA 新車數"

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點：前三季實績（Hist 頁）＋ 第四季公司指引（交付 11.0–11.5 萬台、營收 317–331 億人民幣）")
inp("del_q4", "2026 年第四季交付量（公司指引中點）", "台", 110000, 112500, 115000, "Interested-party",
    Q3 + "：Business Outlook 交付 110,000–115,000 台（年增 0.7%–5.3%）", "低／高＝指引上下緣；10 月實績 29,025 台（同新聞稿）", CO)
inp("rev_q4", "2026 年第四季營收（公司指引中點）", "百萬人民幣", 31700, 32400, 33100, "Interested-party",
    Q3 + "：Business Outlook 營收 317–331 億人民幣（年增 10.1%–15.1%）", "低／高＝指引上下緣；其他銷售及服務假設與第三季相同，其餘為車輛銷售", CO)
inp("vm_q4", "2026 年第四季車輛毛利率", "%", 0.145, 0.16, 0.175, "Assumed",
    Q3 + "：第三季 15.3%（第二季 9.4%、第一季 6.1%）；" + Q2 + "：財務長稱下半年車輛毛利率與毛利率持續擴張（無數字）", "公司未給毛利率指引；以第三季 15.3% 加小幅改善為基準")
inp("ox_q4", "2026 年第四季研發＋銷管費用相對第三季的變動", "%", -0.05, 0.0, 0.10, "Assumed",
    Q3 + "：第三季研發 3,116.7、銷管 2,361.3", "2025 年第四季銷管 2,647.1 高於第三季以外各季；無指引")

sec("B. 命題模組：車輛銷售＝中國乘用車國內零售（線模型）× 理想份額 × 每台車輛銷售收入；車輛毛利率決定損益")
for s, col in (("A", "E"), ("B", "D"), ("C", "C")):
    v = {"A": "hi", "B": "b", "C": "lo"}[s]
    for y, k in ((2026, "mkt_fy26"), (2030, "mkt_fy30")):
        withrng = (s == "B" and y == 2030)
        lo_ = f"={ln(CNT, y)['lo']}/{ln(PEN, y)['lo']}" if withrng else None
        hi_ = f"={ln(CNT, y)['hi']}/{ln(PEN, y)['hi']}" if withrng else None
        inp(f"{k}_{s}", f"情境 {s}：中國乘用車國內零售 {y}（線模型{'高' if s == 'A' else '基準' if s == 'B' else '低'}值；城市 NOA 新車數 ÷ 滲透率）", "萬台", lo_,
            f"={ln(CNT, y)[v]}/{ln(PEN, y)[v]}", hi_, "Derived",
            f"{LINE_REL} {lref(CNT, y, col)} ÷ {lref(PEN, y, col)}（線 1b 智慧車；線模型輸入頁 cn_sales26 與年增率 cn_g 的結果）",
            "情境 A＝線模型高值、B＝基準、C＝低值；2027–2029 幾何內插，2031–2032 依同一年複合成長率外推（線模型下游取數無 2032 年車數）" if not withrng
            else "敏感度低／高＝線模型低／高值", LM)
for s, v in (("A", 0.030), ("B", 0.025), ("C", 0.018)):
    inp(f"shr_fy30_{s}", f"情境 {s}：理想占中國乘用車國內零售比重 FY2030（FY2027 起線性，FY2031–32 持平）", "%", 0.018 if s == "B" else None, v, 0.032 if s == "B" else None, "Assumed",
        "FY2026 約 2.2%（交付約 40.6 萬台 ÷ 線模型零售 1,830 萬台；Derived）；2026 下半年年化約 42.5 萬台（2.3%）；歷年交付 37.6 萬（2023）、50.1 萬（2024）、40.6 萬（2025）",
        "交付含少量海外（公司未揭露拆分，未取得）；新車 i6、i9、新 MEGA 於 2026-09、10 月上市；華為鴻蒙智行、小米、比亞迪在同價位競爭")
for s, v in (("A", 0.0), ("B", -0.02), ("C", -0.04)):
    inp(f"asp_g_{s}", f"情境 {s}：每台車輛銷售收入年變動 FY2027 起", "%/年", -0.04 if s == "B" else None, v, 0.01 if s == "B" else None, "Assumed",
        "每台車輛銷售收入：FY2023 32.0、FY2024 27.7、FY2025 26.3 萬人民幣；2026 第三季 27.1（Hist 頁，Derived）", "年變動 FY2024 −13.5%、FY2025 −5.2%；產品往 20–30 萬元價位延伸（i6 定價 24.98 萬）與價格競爭")
inp("asp_base", "每台車輛銷售收入起點（2026 下半年：第三季實績＋第四季指引推得）", "萬人民幣", None,
    "=(h_veh_q3_26+rev_q4-h_oth_q3_26)/(h_del_q3_26+del_q4)*100", None, "Derived", "（第三季車輛銷售＋第四季營收指引 − 其他銷售）÷（第三季交付＋第四季交付指引）", "FY2027＝本值 ×(1＋年變動)")
for s, v in (("A", 0.185), ("B", 0.165), ("C", 0.14)):
    inp(f"vm_fy_{s}", f"情境 {s}：車輛毛利率 FY2027 起", "%", 0.14 if s == "B" else None, v, 0.19 if s == "B" else None, "Assumed",
        "FY2023 21.5%、FY2024 19.8%、FY2025 17.9%；2026 第一季 6.1%、第二季 9.4%、第三季 15.3%（" + Q3 + "）",
        "基準＝最近一季 15.3% 與 FY2025 17.9% 的中間；情境 A 在 FY2025 與 FY2024 之間；情境 C 低於最近一季 1.3pt。公司稱上半年偏低主因為產品組合，未揭露一次性項目")
inp("vm_sh", "車輛毛利率平移（三情境同加；只用於 Sens 與反解）", "pt", -0.02, 0.0, 0.02, "Assumed", "基準 0", "反解「支持現價所需的車輛毛利率」用")
for y in (2026, 2027, 2028, 2030, 2032):
    inp(f"noa_pen_fy{y % 100}", f"中國城市 NOA 滲透率 {y}（線模型基準）", "%", None, ln(PEN, y)["b"], None, "Derived",
        f"{LINE_REL} {lref(PEN, y, 'D')}（建議讀者含理想）", f"線模型低／高 {ln(PEN, y)['lo']:.3f}／{ln(PEN, y)['hi']:.3f}；2029、2031 線性內插；三情境同用基準值", LM)
inp("noa_k", "城市 NOA 普及對車輛毛利率的壓力係數（毛利率下降 pt ÷ 滲透率上升 pt）", "x", None, 0.0, 0.10, "Assumed",
    "無證據顯示滲透率與理想毛利率的量化關係；基準 0（不調整）", "高案 0.10：2030 年滲透率較 2026 年高 33.6pt → 車輛毛利率 −3.4pt。公司檔案次產業風險：城市 NOA 普及後自研差異化縮小")
inp("g_oth", "其他銷售及服務營收年增 FY2027 起", "%/年", 0.03, 0.10, 0.16, "Assumed", "2026 前三季 4,790.6 對 2025 前三季 4,106.3（＝全年 5,629.4 − 第四季 1,523.1）年增 16.7%（Derived）；FY2025 −4.9%", "隨保有量成長（配件、充電、服務）；公司未揭露細項")
inp("om_r", "其他銷售及服務毛利率", "%", 0.30, "=1-(h_cogo_q4_25+h_cogo_q1_26+h_cogo_q2_26+h_cogo_q3_26)/(h_oth_q4_25+h_oth_q1_26+h_oth_q2_26+h_oth_q3_26)", 0.42, "Derived",
    "近四季（2025 第四季–2026 第三季）；FY2024 37.8%、FY2025 33.6%", "低／高 Assumed")
inp("rd_el", "研發費用對營收的彈性（FY2026 為基期）", "x", 0.1, 0.3, 0.6, "Assumed", "FY2023→24 營收 +16.6%、研發 +4.6%；FY2024→25 營收 −22.3%、研發 +2.2%（Hist 頁）", "研發近三年在 106–113 億之間，幾乎不隨營收變動")
inp("sga_el", "銷管費用對營收的彈性（FY2026 為基期）", "x", 0.4, 0.6, 0.9, "Assumed", "FY2024→25 營收 −22.3%、銷管 −12.8%（彈性約 0.57）；FY2023→24 營收 +16.6%、銷管 +25.2%", "2026 前三季銷管 6,688.5，年減（門市與人力縮減）")
inp("ooi_f", "其他營業收益淨額 FY2027 起", "百萬人民幣", -200.0, 0.0, 400.0, "Assumed", "FY2024 663.7、FY2025 473.6、2026 前三季 −156.4（Hist 頁）", "政府補助與其他；無指引")

sec("C. 損益表下半段與現金流")
inp("nint_y", "業外淨收益 ÷ 年初淨現金（利息及投資收益 − 利息費用＋其他）", "%", 0.010, 0.017, 0.025, "Derived", "2026 前三季業外淨額 1,095.2 ÷ 平均淨現金約 8.3 萬（年化約 1.8%）；FY2025 1,818.2 ÷ 約 10 萬", "人民幣存款利率下行；低／高 Assumed")
inp("tax_w", "有效稅率（損益表虧損年度同率認列所得稅利益；自由現金流的稅後營業利益在虧損年度不認列）", "%", 0.12, 0.15, 0.25, "Assumed", "FY2024 13.6%、FY2025 12.2%；2026 前三季所得稅利益 ÷ 稅前虧損 12.5%（Hist 頁，Derived）", "高新技術企業 15%；高案＝中國法定 25%")
inp("nci_f", "非控股權益損益 FY2027 起（每年）", "百萬人民幣", None, 15.0, None, "Derived", "FY2025 15.0（淨利 1,139.4 − 歸屬普通股股東 1,124.4）；2026 前三季 16.8", "金額小")
inp("da_fy26", "折舊攤銷 FY2026", "百萬人民幣", 5000.0, 5600.0, 6200.0, "Assumed", SAC + "：近四季（至 2026-06）5,632；FY2025 4,635、FY2024 3,058", "季報新聞稿不揭露折舊攤銷；20-F 原文未核對")
inp("da_r", "折舊攤銷 ÷ 營收 FY2027 起", "%", 0.040, 0.048, 0.055, "Assumed", "FY2025 4,635 ÷ 112,312.5 ＝ 4.1%；近四季約 5.3%", "已含在營業成本與費用內，只影響 FCFF 的加回")
inp("fc_cx", "資本支出 ÷ 營收", "%", 0.035, 0.045, 0.060, "Derived", "FY2023 5.3%、FY2024 5.4%、FY2025 3.7%、2026 前三季 5.0%（3,880.4 ÷ 77,484.2）", "基準取近兩年之間；低／高 Assumed")
inp("fc_wc", "營運資金增加 ÷ 營收增量（營運資金＝存貨＋應收 − 應付帳款及票據，為負值）", "%", -0.35, -0.29, -0.15, "Derived",
    "營運資金 ÷ 營收：FY2024 −31.3%、FY2025 −28.2%；2026-09-30 ÷ 近四季營收 −29.1%（Hist 頁）", "負值＝營收成長時應付增加帶來現金流入、營收下滑時流出（FY2025 應付減少 130 億）；高案＝帳期縮短")
inp("wc_reset", "FY2027 一次性營運資金流出（供應商帳期縮短的尾端情境）", "百萬人民幣", None, 0.0, 15000.0, "Assumed",
    "應付帳款及票據 40,720.7（2026-09-30）約為近四季營業成本的 43%（約 158 天）", "基準 0；高案＝帳期縮短約 60 天。事件型尾端風險只進 Sens（原則第 10 節第 19 條）；應付票據占比未取得")
inp("bb_fy26", "2026 年庫藏股買回金額（至 2026-11-25 累計 6.944 億美元 × 6.7045；說明列，不計入收支關卡）", "百萬人民幣", None, "=694.4*6.7045", None, "Derived",
    Q3 + "：10 億美元買回計畫（2026-03-24 公告）累計買回約 1.023 億股 A 類普通股、約 6.944 億美元", "買回股份列為庫藏股（" + MR7 + "）；公司不配息")

sec("D. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30）")
inp("px", "股價（2026-11-20 收盤）", "HK$", None, 43.62, None, "Verified", YCL + "：2015.HK 2026-11-20 收盤 43.62", "未還原股利（公司不配息）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("px_us", "參考：美股 LI 2026-11-20 收盤（美元／ADS；只作對照，不進模型）", "US$", None, 10.39, None, "Verified", YCL + "：LI 2026-11-20 收盤 10.39", "1 ADS＝2 股；美股收盤晚於港股，不用於目標價")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx_hk", "港元兌人民幣（1 人民幣＝幾港元；＝HKD=X ÷ CNY=X）", "HKD/RMB", None, "=7.8426/6.6665", None, "Derived", YCL + "：HKD=X 7.8426、CNY=X 6.6665（2026-11-20）", "模型以人民幣計算，每股價值乘此值轉港元")
inp("sh_v", "評價日股數（估計期末流通股＋選擇權庫藏股法）", "百萬股", "=1951.034868-37.762824/2",
    "=1951.034868-37.762824/2+(25.024116+47.695162)*(1-0.10*7.8426/px)", "=1733.614065+345.199159-(37.762824-20.178916)", "Derived",
    Q3 + "：第三季加權平均普通股 1,951,034,868 股；第三季買回 10,638,200 股（港）＋27,124,624 股（美）；" + MR7 + "：選擇權 25,024,116＋47,695,162 份，行權價 0.10 美元（當月行權 75,900 份收 7,590 美元推得）",
    "期末流通股＝第三季加權平均 − 當季買回的一半（Derived；期末實際股數未取得）。敏感度低＝不計選擇權（原口徑）；高＝港交所月報口徑（7 月底已發行不含庫藏 2,078.8 百萬股，含發行予存託人、預留行權的股份）扣 8–9 月買回。RSU 數量、執行長績效獎酬未取得，不計")
inp("cash_v", "現金部位（現金＋定存及短期投資＋長期定存與金融工具；2026-09-30）", "百萬人民幣", None, "=88200-17.9", None, "Derived",
    Q3 + "：公司稱現金部位 882 億人民幣，扣除受限制現金 17.9 百萬；其中現金 42,860.4＋受限制現金 17.9＋定存及短期投資 43,219.7 ＝ 86,098.0，其餘約 2,102 為列在長期投資內的長期定存與金融工具", "公司口徑取整到億；長期部分為 882 億 − 三項合計（Derived）")
inp("cash_st", "現金及短期投資（2026-09-30；現金及約當現金 42,860.4＋定存及短期投資 43,219.7；不含受限制現金與長期定存；只用於顯示的保守口徑淨現金）", "百萬人民幣", None, "=42860.4+43219.7", None, "Derived", Q3,
    "只進 Val 頁「扣除應付票據及帳款淨額後」三列（顯示用），不進目標價")
inp("debt_v", "借款（2026-09-30；短期 291.0＋長期 10,003.4，含可轉債餘額）", "百萬人民幣", None, "=291.0+10003.4", None, "Derived", Q3, "2028 年可轉債 2026-04 贖回 7.168 億美元後餘 1.457 億美元（" + Q1 + "）；長期借款增加的來源新聞稿未說明")
inp("lease_fin", "融資租賃負債（2026-09-30；流動 14.1＋非流動 428.8）", "百萬人民幣", None, "=14.1+428.8", None, "Derived", Q3, "DCF 與 Comparable 都扣")
inp("lease_op", "營業租賃負債（2026-09-30；流動 1,563.0＋非流動 5,449.1；只用於 Comparable 的淨現金，與同業 EV 口徑一致）", "百萬人民幣", None, "=1563.0+5449.1", None, "Derived", Q3,
    "US GAAP 營業租賃費用已在營業利益內，DCF 不扣；資料商同業 EV 的負債含租賃，故 Comparable 扣")
inp("mi_v", "非控股權益（帳面，2026-09-30）", "百萬人民幣", None, 537.3, None, "Verified", Q3, "以帳面扣除（DCF 標準規格第 3 節）")
inp("rf", "無風險利率（人民幣 10 年期國債；現金流為人民幣）", "%", None, 0.0161, None, "Verified", CNRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Interested-party", DAMO, "", "研究者自編表（立場：中立學者，方法自訂）")
inp("beta", "β（全球車廠產業 β：扣除現金後無槓桿 1.15，依本公司負債 ÷ 市值重新加槓桿）", "x", "=E{r}-0.3", "=1.15*(1+(1-tax_w)*(debt_v+lease_fin)/(px/fx_hk*sh_v))", "=E{r}+0.3", "Analogy",
    DAM, "理想市值約等於淨現金，股票 β（資料商 0.54）被現金稀釋，量到的是「現金＋車廠」的風險，不能拿來折現車廠本業的現金流；同業 β 0.35–1.07 也偏低。小鵬模型用同一個 1.15。敏感度 ±0.3（Assumed）；舊做法 0.70 列在 Sens")
inp("kd", "稅前負債成本", "%", None, "=rf+0.01", None, "Assumed", "rf ＋ 1pt（借款占資本約一成）", "")
inp("g_cap", "永續成長率上限", "%", 0.01, 0.03, 0.04, "Assumed", "DCF 標準規格：3%，且不超過 rf → g＝MIN(g_cap, rf)＝1.61%", "人民幣 rf 使 g 受限；高案不改變結果")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("dps_tgt", "評價日到目標時點之每股股利", "人民幣", None, 0.0, None, "Verified", "公司未配息（各季新聞稿無股利）", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：EV ÷ 營收＋淨現金）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數（乘在同業 EV ÷ 營收中位數上）", "x", 0.5, 1.0, None, "Assumed", "1.00（未調整：缺理想對同業的歷史相對倍數；毛利率與同業相近）",
    "理想現行 EV ÷ 營收接近 0（市值約等於淨現金），低案 0.5；Sens 另列 0（營運價值為零）。第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("E. 同業 EV ÷ 近四季營收（資料商頁面值；比亞迪、小鵬以最新收盤與最新匯率重算市值，吉利、零跑、蔚來與比亞迪模型 v0.2 同值（12 月 21 日、12 月 8 日、12 月 23 日）；會計口徑：比亞迪、吉利、零跑為 IFRS／中國準則，小鵬、蔚來為 US GAAP；資料商 EV 的負債含租賃）")
inp("evs_byd", "EV ÷ 營收：比亞迪 1211.HK（H 股價 × 總股數）", "x", None, "=(9.117198*62.35/fx_hk+96.637465+8.999736-71.723452)/804.001617", None, "Derived",
    "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁（2026-09-30）：總股數 91.17 億、有息借款 966.4 億、租賃 90.0 億、現金與交易性金融資產 717.2 億、近四季營收 8,040.0 億人民幣（2025 年第四季到 2026 年第三季，Hist 頁）；× 收盤價（" + CSV + "）", "A 股價較高，以 H 股價乘總股數為近似；與小鵬模型同一算式。毛利率 17.9%、營業利益率 5.2%")
inp("evs_xpeng", "EV ÷ 營收：小鵬汽車 9868.HK（只作對照，不進中位數）", "x", None, "=(36.62*1914.466759/fx_hk-(45405.368-9569.358-20729.688-4702.552-2291.793))/(22250+57053.422)", None, "Derived",
    "physical_ai/xpeng 模型 In、Q 頁：2026-09-30 現金部位扣受限制現金、借款、租賃；近四季營收 79,303 百萬人民幣；× 收盤價（" + CSV + "）", "理想與小鵬是同時估值的兩檔，互不當對方的同業，兩檔用同一組四家同業")
inp("evs_geely", "EV ÷ 營收：吉利汽車 0175.HK（2026-11-20 收盤）", "x", None, "=(95.38+13.27*10.787-142.69)/(95.38/0.22)", None, "Derived", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁 evs_geely 同一算式：企業價值 95.38、市值 142.69（十億港元）與倍數 0.22 為 stockanalysis 2026 年 11 月 23 日頁面 https://stockanalysis.com/quote/hkg/0175/statistics/ ；股數 10.787 十億股＝149.292 ÷ 12 月 21 日收盤 13.84 港元（搜狐轉述金融界）https://www.sohu.com/a/1117837590_114984", "淨現金與營收沿用頁面值；毛利率 17.7%、營業利益率 4.5%")
inp("evs_leap", "EV ÷ 營收：零跑汽車 9863.HK（2026-11-20 收盤；淨現金與營收為第三季財報後）", "x", None, "=(30.48*1.4218-(37.962-15.851))/(15.851/0.17)", None, "Derived", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁 evs_leap 同值：stockanalysis 頁面（收盤 26.70 港元，2026 年 12 月 8 日）市值 37.962、企業價值 15.851 十億港元、EV ÷ 營收 0.17 https://stockanalysis.com/quote/hkg/9863/financials/ratios/ ；收盤 × 1.4218 十億股（市值 37.962 ÷ 26.70）− 頁面淨現金 22.111，÷ 頁面隱含營收 93.241", "毛利率 13.3%、營業利益率 0.6% 是 10 月頁面值")
inp("evs_nio", "EV ÷ 營收：蔚來 9866.HK（2026-11-20 收盤；淨現金與營收為第三季財報前）", "x", None, "=(62.88+21*2.50985-67.37)/131.74", None, "Derived", "physical_ai/byd/dist/20261224_比亞迪個股模型_v0.2.xlsx In 頁 evs_nio 同一算式：企業價值 62.88、市值 67.37、營收 131.74（十億港元）為 stockanalysis 2026 年 10 月 21 日頁面 https://stockanalysis.com/quote/hkg/9866/statistics/ ；股數 2.50985 十億股＝53.761 ÷ 12 月 23 日收盤 21.42 港元（金融界）https://finance.jrj.com.cn/2026/12/23170359625042.shtml", "毛利率 17.4%、營業利益率 −3.3% 是 10 月頁面值")
inp("evs_med", "同業 EV ÷ 近四季營收中位數（比亞迪、吉利、零跑、蔚來 4 家；與小鵬模型同一組）", "x", "=evs_leap", "=MEDIAN(evs_byd,evs_geely,evs_leap,evs_nio)", "=evs_byd", "Analogy",
    "少於 8 家，不做迴歸（第 10 節第 7 條）；中位數＝吉利與蔚來的平均", "目標時點（2027-11）的近四季營收以 FY2027 代；敏感度低／高＝最低的零跑／最高的比亞迪。四家獲利差很多（營業利益率 −3% 到 5%），倍數與獲利沒有對應關係，只能當參考")
inp("cons_tp", "賣方平均目標價（只作對照，不進模型）", "HK$", None, 57.62, None, "Interested-party", SAF + "：25 位分析師平均 57.62（30.15–80.95）；頁面標「$」，依漲幅對應 44.36 港元報價判讀為港元", "財報前（2026-10-21），只作歷史對照", DV)
inp("cons_rev26", "共識 FY2026 營收（只作對照，不進模型）", "百萬人民幣", None, 112920.0, None, "Interested-party", SAF + "：1,129.2 億（1,061–1,310 億），24 位", "財報前，只作歷史對照", DV)
inp("cons_eps26", "共識 FY2026 EPS（Non-GAAP，人民幣／股；只作對照，不進模型）", "人民幣", None, -1.41, None, "Interested-party", SAF + "：−1.41（−2.05 至 −0.65）", "財報前；每股或每 ADS 口徑頁面未標明", DV)
inp("cons_eps27", "共識 FY2027 EPS（摘要欄；只作對照，不進模型）", "人民幣", None, 1.10, None, "Interested-party", SAF + "：摘要欄 1.10；逐年明細在付費牆後", "未查核，不作依據", DV)

sec("F. 2026-12-25 修正新增：方法開關（1＝採用、0＝v0.1 舊做法；0 只進 Sens）")
inp("tv_wind", "終端年仍虧損時的終值：1＝在「永久虧損」與「收攤並付清供應商淨欠款」中取損失較小者；0＝永久虧損", "x", 0.0, 1.0, None, "Assumed",
    "DCF 標準規格第 4 節（v1.1）：終端年 EBIT 為負即終值假設不自洽", "公司不會永遠虧損下去；收攤要把營運資金負值（應付超過存貨與應收的部分）還給供應商。只影響情境 C")
inp("nc_roll", "Comparable 的淨現金時點：1＝FY2027 年底（與目標時點、FY2027 營收同一時點）；0＝2026 年底", "x", 0.0, 1.0, None, "Assumed",
    "個股模型原則第 10 節第 26 條：目標價是 12 個月後的價格", "加 FY2027 自由現金流與稅後業外收益")

FAM = [("mkt_fy26", "中國乘用車國內零售 2026（萬台；線模型）"), ("mkt_fy30", "中國乘用車國內零售 2030（萬台；線模型）"), ("shr_fy30", "理想占中國零售比重 FY2030"),
       ("asp_g", "每台車輛銷售收入年變動"), ("vm_fy", "車輛毛利率 FY2027 起")]

# ---------------- Hist 資料 ----------------
# (鍵, 項目, FY2023, FY2024, FY2025, 4Q25, 1Q26, 2Q26, 3Q26, 標記, 來源)；None＝未取得
SRC = "FY2023：" + FY24 + "；FY2024、FY2025、4Q25：" + FY25 + "；1Q26：" + Q1 + "；2Q26：" + Q2 + "；3Q26：" + Q3
HIST = [
    ("h_del", "交付量（台）", 376030, 500508, 406343, 109194, 95142, 98330, 99964, "Verified", SRC),
    ("h_veh", "車輛銷售（Vehicle sales）", 120294.7, 138538.1, 106683.1, 27252.3, 21533.2, 24066.5, 27093.9, "Verified", "同上"),
    ("h_oth", "其他銷售及服務（Other sales and services）", 3556.7, 5921.9, 5629.4, 1523.1, 1449.7, 1600.4, 1740.5, "Verified", "同上"),
    ("h_rev", "營收（公司合計）", 123851.3, 144459.9, 112312.5, 28775.4, 22982.9, 25666.9, 28834.4, "Verified", "同上"),
    ("h_cogv", "營業成本：車輛銷售", 94482.3, 111121.0, 87591.5, 22669.3, 20225.9, 21795.4, 22952.2, "Verified", "同上"),
    ("h_cogo", "營業成本：其他銷售及服務", 1872.2, 3682.8, 3736.0, 975.5, 949.0, 1035.4, 1066.2, "Verified", "同上"),
    ("h_gp", "毛利", 27496.8, 29656.1, 20985.1, 5130.6, 1808.0, 2836.1, 4816.0, "Verified", "同上"),
    ("h_rd", "研發費用", 10586.1, 11071.4, 11314.9, 3016.6, 2722.2, 2775.6, 3116.7, "Verified", "同上"),
    ("h_sga", "銷售及管理費用", 9768.0, 12229.3, 10664.9, 2647.1, 2049.2, 2278.0, 2361.3, "Verified", "同上"),
    ("h_ooi", "其他營業收益淨額", 264.2, 663.7, 473.6, 90.4, -35.5, -83.2, -37.7, "Verified", "同上"),
    ("h_op", "營業利益", 7406.9, 7019.1, -521.1, -442.6, -2998.8, -2300.9, -699.6, "Verified", "同上"),
    ("h_intx", "利息費用", 86.3, 187.8, 168.1, 37.4, 40.7, 116.2, 51.0, "Verified", "同上"),
    ("h_inti", "利息及投資收益淨額", 2082.9, 1820.0, 1918.9, 430.7, 394.0, 455.0, 367.5, "Verified", "同上"),
    ("h_othn", "其他業外淨額", 1048.2, 664.3, 67.4, 21.9, 44.2, 13.2, 29.2, "Verified", "同上"),
    ("h_pbt", "稅前利益", 10451.8, 9315.6, 1297.1, -27.3, -2601.2, -1948.9, -353.9, "Verified", "同上"),
    ("h_tax", "所得稅（正數＝費用）", -1357.4, 1270.4, 157.7, -47.6, -325.1, -243.6, -44.2, "Verified", "同上"),
    ("h_pat", "淨利", 11809.1, 8045.3, 1139.4, 20.2, -2276.0, -1705.3, -309.7, "Verified", "同上"),
    ("h_ni", "歸屬普通股股東淨利", 11704.1, 8032.4, 1124.4, 6.5, -2289.5, -1704.2, -314.1, "Verified", "同上"),
    ("h_sbc", "股權報酬費用", 2378.7, 2630.9, 1257.8, 254.2, 168.0, 206.7, 196.8, "Verified", "同上"),
    ("h_shb", "加權平均普通股（基本，百萬股）", 1967.863759, 1993.2, 2015.1, 2021.1, 2027.629006, 2014.197771, 1951.034868, "Verified", "同上"),
    ("h_shd", "加權平均普通股（稀釋，百萬股）", 2115.376392, 2129.3, 2142.7, 2083.9, 2027.629006, 2014.197771, 1951.034868, "Verified", "同上；虧損季稀釋＝基本"),
    ("h_eps", "稀釋 EPS（人民幣／普通股，公司揭露）", 5.55, 3.79, 0.54, 0.00, None, -0.85, -0.16, "Verified", "同上；1Q26 每股值未取（新聞稿摘錄未含）"),
    ("h_ocf", "營業現金流", 50693.5, 15933.2, -8611.4, 3521.4, -6091.0, 15.0, 3229.2, "Verified", "同上"),
    ("h_cx", "資本支出", 6507.2, 7730.0, 4205.5, 1053.8, 1297.3, 1315.8, 1267.3, "Verified", "同上"),
    ("h_da", "折舊攤銷", 1805.0, 3058.0, 4635.0, None, None, None, None, "Verified", SAC + "（二手來源；20-F 原文未核對；近四季至 2026-06 為 5,632）"),
    ("h_inv", "存貨（期末）", 6872.0, 8185.6, 8752.4, None, None, None, 9555.0, "Verified", "FY2023：" + FY24 + "；其餘：" + FY25 + "、" + Q3),
    ("h_rec", "應收帳款（期末）", 143.5, 135.1, 119.8, None, None, None, 249.6, "Verified", "同上"),
    ("h_pay", "應付帳款及票據（期末）", 51870.1, 53596.2, 40579.2, None, None, None, 40720.7, "Verified", "同上"),
]
HSUF = ["23", "24", "25", "q4_25", "q1_26", "q2_26", "q3_26"]
HL = "BCDEFGH"
def S9(h): return f"({h}_q1_26+{h}_q2_26+{h}_q3_26)"
NONOP_Q3 = "(h_inti_q3_26-h_intx_q3_26+h_othn_q3_26)"
NONOP_9M = f"({S9('h_inti')}-{S9('h_intx')}+{S9('h_othn')})"


def build(path, ov=None, sens=None, rev=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬人民幣、交付量台、每台收入萬人民幣、股數百萬股、EPS 人民幣、股價港元"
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
            if isinstance(v, str): v = v.replace("{r}", str(r))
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
    H["A1"] = "Hist — 歷史財務（US GAAP；百萬人民幣）。公式只引用本頁儲存格（定義名稱 h_*_23／_24／_25／_q4_25／_q1_26／_q2_26／_q3_26）；「未取得」＝沒有數字"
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
    chk = [("檢查：車輛銷售＋其他銷售及服務 − 營收（差在 0.25 以內為新聞稿四捨五入，記 0）", lambda L: f"=IF(ABS({hr('h_veh', L)}+{hr('h_oth', L)}-{hr('h_rev', L)})<0.25,0,ROUND({hr('h_veh', L)}+{hr('h_oth', L)}-{hr('h_rev', L)},3))"),
           ("檢查：營收 − 營業成本 − 毛利（差在 0.25 以內為新聞稿四捨五入，記 0）", lambda L: f"=IF(ABS({hr('h_rev', L)}-{hr('h_cogv', L)}-{hr('h_cogo', L)}-{hr('h_gp', L)})<0.25,0,ROUND({hr('h_rev', L)}-{hr('h_cogv', L)}-{hr('h_cogo', L)}-{hr('h_gp', L)},3))"),
           ("檢查：毛利 − 研發 − 銷管＋其他營業收益 − 營業利益（差在 0.25 以內為新聞稿四捨五入，記 0）", lambda L: f"=IF(ABS({hr('h_gp', L)}-{hr('h_rd', L)}-{hr('h_sga', L)}+{hr('h_ooi', L)}-{hr('h_op', L)})<0.25,0,ROUND({hr('h_gp', L)}-{hr('h_rd', L)}-{hr('h_sga', L)}+{hr('h_ooi', L)}-{hr('h_op', L)},3))"),
           ("檢查：營業利益 − 利息費用＋利息及投資收益＋其他 − 稅前利益（差在 0.25 以內為新聞稿四捨五入，記 0）", lambda L: f"=IF(ABS({hr('h_op', L)}-{hr('h_intx', L)}+{hr('h_inti', L)}+{hr('h_othn', L)}-{hr('h_pbt', L)})<0.25,0,ROUND({hr('h_op', L)}-{hr('h_intx', L)}+{hr('h_inti', L)}+{hr('h_othn', L)}-{hr('h_pbt', L)},3))"),
           ("檢查：稅前利益 − 所得稅 − 淨利（差在 0.25 以內為新聞稿四捨五入，記 0）", lambda L: f"=IF(ABS({hr('h_pbt', L)}-{hr('h_tax', L)}-{hr('h_pat', L)})<0.25,0,ROUND({hr('h_pbt', L)}-{hr('h_tax', L)}-{hr('h_pat', L)},3))")]
    for n, (lab, f) in enumerate(chk):
        H.cell(i + n, 1, lab)
        for j, L in enumerate(HL): H.cell(i + n, 2 + j, f(L))
    i += len(chk)
    H.cell(i, 1, "每台車輛銷售收入（萬人民幣；Derived）")
    for j, L in enumerate(HL): H.cell(i, 2 + j, f"={hr('h_veh', L)}/{hr('h_del', L)}*100")
    H.cell(i + 1, 1, "車輛毛利率（Derived）")
    for j, L in enumerate(HL): H.cell(i + 1, 2 + j, f"=1-{hr('h_cogv', L)}/{hr('h_veh', L)}"); H.cell(i + 1, 2 + j).number_format = "0.0%"
    H.cell(i + 2, 1, "營運資金（存貨＋應收 − 應付）÷ 營收（Derived；3Q26 欄以近四季營收為分母）")
    for L in "BCD": H.cell(i + 2, HL.index(L) + 2, f"=({hr('h_inv', L)}+{hr('h_rec', L)}-{hr('h_pay', L)})/{hr('h_rev', L)}")
    H.cell(i + 2, 8, f"=(H{HR['h_inv']}+H{HR['h_rec']}-H{HR['h_pay']})/SUM(E{HR['h_rev']}:H{HR['h_rev']})")
    for L in "BCDH": H[f"{L}{i + 2}"].number_format = "0.0%"
    H.cell(i + 3, 1, "有效稅率（所得稅 ÷ 稅前利益；Derived）")
    for j, L in enumerate(HL): H.cell(i + 3, 2 + j, f"={hr('h_tax', L)}/{hr('h_pbt', L)}"); H.cell(i + 3, 2 + j).number_format = "0.0%"
    H.cell(i + 4, 1, "自駕或軟體單獨收費營收：公司未單獨揭露（新聞稿營收只分車輛銷售、其他銷售及服務兩線）；海外交付量、應付票據占比、期末實際流通股數、RSU 數量：未取得")
    H.column_dimensions["A"].width = 50; H.column_dimensions["J"].width = 60

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = ("PL — 三情境：命題模組（中國乘用車國內零售 × 理想份額 × 每台車輛銷售收入）→ 官方營收線（車輛銷售、其他銷售及服務）→ 標準損益表 → 現金流"
               "（百萬人民幣；FY2023–FY2025 實績、FY2026＝前三季實績＋第四季公司指引、FY2027 起模型）。歷史年的營收、毛利、營業利益由各列相加，與公司揭露合計的四捨五入差在 Hist 頁核對")
    PR = {}
    rr = 3
    keys = ["mkt", "shr", "del", "asp", "veh", "oth", "rev", "chk1", "chk2", "gr", "noa", "vm",
            "cogs", "gp", "gpm", "rd", "sga", "ooi", "opex", "op", "opm", "nonop", "pbt", "tax", "pat", "nci", "ni", "nim", "nig", "sh", "eps", "epshk",
            "da", "cx", "dwc", "fcff", "div", "fcfad", "nc", "bb", "q4op", "q4fcff"]
    labs = ["中國乘用車國內零售（線模型；萬台）", "理想占中國零售比重（交付量 ÷ 零售）", "交付量（台）", "每台車輛銷售收入（萬人民幣）",
            "車輛銷售（Vehicle sales）營收", "其他銷售及服務（Other sales and services）營收", "營收（合併）",
            "檢查：交付量 × 每台收入 − 車輛銷售（應為 0）", "檢查：分部合計 − 合併營收（應為 0）", "營收年增率", "中國城市 NOA 滲透率（線模型基準）", "車輛毛利率",
            "營業成本", "毛利", "毛利率", "研發費用", "銷售及管理費用", "其他營業收益淨額", "營業費用（研發＋銷管 − 其他營業收益）", "營業利益", "營業利益率",
            "業外（利息及投資收益 − 利息費用＋其他）", "稅前利益", "所得稅", "稅後淨利", "非控股權益損益", "歸屬普通股股東淨利", "淨利率（歸屬普通股股東）", "淨利年增率",
            "股數（百萬股；歷史為稀釋加權平均）", "EPS（人民幣，稀釋）", "EPS（港元，換算）",
            "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（現金支付年）", "自由現金流扣股利（收支關卡用）",
            "淨現金（年末；現金部位 − 借款）", "庫藏股買回（說明列；不計入收支關卡）", "FY2026 第四季（模型）：營業利益", "FY2026 第四季（模型）：FCFF（DCF 的 Stub 期）"]
    assert len(keys) == len(labs)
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
                w("del", f"=h_del_{sfx}"); w("veh", f"=h_veh_{sfx}"); w("oth", f"=h_oth_{sfx}")
                w("asp", f"={cell('veh')}/{cell('del')}*100"); w("vm", f"=1-h_cogv_{sfx}/h_veh_{sfx}")
                w("cogs", f"=h_cogv_{sfx}+h_cogo_{sfx}"); w("rd", f"=h_rd_{sfx}"); w("sga", f"=h_sga_{sfx}"); w("ooi", f"=h_ooi_{sfx}")
                w("nonop", f"=h_inti_{sfx}-h_intx_{sfx}+h_othn_{sfx}"); w("tax", f"=h_tax_{sfx}"); w("nci", f"=h_pat_{sfx}-h_ni_{sfx}")
                w("sh", f"=h_shd_{sfx}"); w("da", f"=h_da_{sfx}"); w("cx", f"=h_cx_{sfx}"); w("div", 0)
                if y >= 2024:
                    ps = {2024: "23", 2025: "24"}[y]
                    w("dwc", f"=(h_inv_{sfx}+h_rec_{sfx}-h_pay_{sfx})-(h_inv_{ps}+h_rec_{ps}-h_pay_{ps})")
                    w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            elif y == 2026:
                vq4 = "(rev_q4-h_oth_q3_26)"
                w("mkt", f"=mkt_fy26_{s}"); w("del", f"={S9('h_del')}+del_q4"); w("shr", f"={cell('del')}/({cell('mkt')}*10000)")
                w("veh", f"={S9('h_veh')}+{vq4}"); w("oth", f"={S9('h_oth')}+h_oth_q3_26"); w("asp", f"={cell('veh')}/{cell('del')}*100")
                w("cogs", f"={S9('h_cogv')}+{vq4}*(1-vm_q4)+{S9('h_cogo')}+h_cogo_q3_26")
                w("vm", f"=1-({S9('h_cogv')}+{vq4}*(1-vm_q4))/{cell('veh')}")
                w("rd", f"={S9('h_rd')}+h_rd_q3_26*(1+ox_q4)"); w("sga", f"={S9('h_sga')}+h_sga_q3_26*(1+ox_q4)"); w("ooi", f"={S9('h_ooi')}")
                w("q4op", f"={vq4}*vm_q4+(h_oth_q3_26-h_cogo_q3_26)-(h_rd_q3_26+h_sga_q3_26)*(1+ox_q4)")
                w("nonop", f"={NONOP_9M}+{NONOP_Q3}")
                w("tax", f"={S9('h_tax')}+tax_w*({cell('q4op')}+{NONOP_Q3})")
                w("nci", f"={S9('h_pat')}-{S9('h_ni')}+nci_f/4")
                w("sh", "=(h_shb_q1_26+h_shb_q2_26+2*h_shb_q3_26)/4")
                w("da", "=da_fy26"); w("cx", f"={S9('h_cx')}+fc_cx*rev_q4")
                w("dwc", "=(h_inv_q3_26+h_rec_q3_26-h_pay_q3_26)-(h_inv_25+h_rec_25-h_pay_25)+fc_wc*(rev_q4-h_rev_q4_25)")
                w("q4fcff", f"={cell('q4op')}-MAX(0,{cell('q4op')})*tax_w+da_fy26/4-fc_cx*rev_q4-fc_wc*(rev_q4-h_rev_q4_25)")
                w("fcff", f"={S9('h_ocf')}-{S9('h_cx')}-(1-tax_w)*{NONOP_9M}+{cell('q4fcff')}")
                w("div", 0); w("fcfad", f"={cell('fcff')}-{cell('div')}")
                w("nc", f"=cash_v-debt_v+{cell('q4fcff')}+(1-tax_w)*{NONOP_Q3}"); w("bb", "=bb_fy26")
                w("noa", "=noa_pen_fy26")
            else:
                n = y - 2026
                w("mkt", f"=mkt_fy26_{s}*(mkt_fy30_{s}/mkt_fy26_{s})^({n}/4)")
                w("shr", f"={F('shr')}+(shr_fy30_{s}-{F('shr')})*{n}/4" if y < 2030 else f"=shr_fy30_{s}")
                w("del", f"={cell('mkt')}*10000*{cell('shr')}")
                w("asp", f"=asp_base*(1+asp_g_{s})" if y == 2027 else f"={prev('asp')}*(1+asp_g_{s})")
                w("veh", f"={cell('del')}*{cell('asp')}/100"); w("oth", f"={prev('oth')}*(1+g_oth)")
                w("noa", {2027: "=noa_pen_fy27", 2028: "=noa_pen_fy28", 2029: "=(noa_pen_fy28+noa_pen_fy30)/2", 2030: "=noa_pen_fy30",
                          2031: "=(noa_pen_fy30+noa_pen_fy32)/2", 2032: "=noa_pen_fy32"}[y])
                w("vm", f"=vm_fy_{s}+vm_sh-noa_k*({cell('noa')}-{F('noa')})")
                w("cogs", f"={cell('veh')}*(1-{cell('vm')})+{cell('oth')}*(1-om_r)")
                w("rd", f"={F('rd')}*(1+rd_el*({cell('rev')}/{F('rev')}-1))"); w("sga", f"={F('sga')}*(1+sga_el*({cell('rev')}/{F('rev')}-1))"); w("ooi", "=ooi_f")
                w("nonop", f"=nint_y*{prev('nc')}"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_f"); w("sh", "=sh_v")
                w("da", f"=da_r*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})" + ("+wc_reset" if y == 2027 else ""))
                w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("div", "=dps_tgt*sh_v" if y == 2027 else 0); w("fcfad", f"={cell('fcff')}-{cell('div')}")
                w("nc", f"={prev('nc')}+{cell('fcff')}+(1-tax_w)*{cell('nonop')}-{cell('div')}")
            # 共通
            w("rev", f"={cell('veh')}+{cell('oth')}")
            w("chk1", f"=ROUND({cell('del')}*{cell('asp')}/100-{cell('veh')},6)")
            w("chk2", f"=ROUND({cell('veh')}+{cell('oth')}-{cell('rev')},6)")
            w("gp", f"={cell('rev')}-{cell('cogs')}"); w("opex", f"={cell('rd')}+{cell('sga')}-{cell('ooi')}"); w("op", f"={cell('gp')}-{cell('opex')}")
            w("pbt", f"={cell('op')}+{cell('nonop')}"); w("pat", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('pat')}-{cell('nci')}")
            if y > 2023:
                w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=({cell('ni')}-{prev('ni')})/ABS({prev('ni')})")
            w("gpm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("epshk", f"={cell('eps')}*fx_hk")
        P.cell(R["mkt"], 2, "FY2026、2030＝線模型下游取數（城市 NOA 新車數 ÷ 滲透率）；其餘年幾何內插與外推；歷史年未取得")
        P.cell(R["shr"], 2, "FY2026＝交付量 ÷ 零售；FY2027–30 線性到情境值，其後持平")
        P.cell(R["del"], 2, "FY2026＝前三季實績＋第四季指引中點；FY2027 起＝零售 × 份額")
        P.cell(R["asp"], 2, "FY2027＝2026 下半年水準 ×(1＋年變動)")
        P.cell(R["noa"], 2, "只在壓力係數不為 0 時影響車輛毛利率（基準為 0）")
        P.cell(R["vm"], 2, "FY2027 起＝情境值＋平移 − 壓力係數 ×(滲透率 − 2026 年滲透率)")
        P.cell(R["rd"], 2, "FY2027 起＝FY2026 ×(1＋彈性 × 營收相對 FY2026 的變動)")
        P.cell(R["nonop"], 2, "FY2027 起＝業外淨收益率 × 年初淨現金")
        P.cell(R["nig"], 2, "＝（本年 − 前一年）÷ |前一年|；前一年為負時不代表成長率")
        P.cell(R["sh"], 2, "FY2026＝前三季加權平均（第三季權重加倍代第四季）；FY2027 起＝評價日股數")
        P.cell(R["eps"], 2, "歷史＝歸屬淨利 ÷ 稀釋加權平均；與公司揭露的差異來自可轉債利息加回（Hist 頁列公司揭露值）")
        P.cell(R["dwc"], 2, "FY2026＝前三季資產負債表實際變動＋第四季模型")
        P.cell(R["fcff"], 2, "FY2026＝前三季（營業現金流 − 資本支出 − 稅後業外）實績＋第四季模型；NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率（虧損年度不認列稅盾，DCF 標準規格第 1 節）；股票報酬不加回")
        P.cell(R["div"], 2, "公司不配息")
        P.cell(R["nc"], 2, "FY2026＝2026-09-30 現金部位 − 借款＋第四季模型現金流；未扣第四季買回")
        for k in ("shr", "gr", "noa", "vm", "gpm", "opm", "nim", "nig"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for k in ("eps", "epshk", "asp"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.00"
        PR[s] = R; rr = b + len(labs) + 2
    P.column_dimensions["A"].width = 46; P.column_dimensions["B"].width = 34
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "del"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現（人民幣），評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；每股價值 × 港元匯率"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬人民幣）"; D["B4"] = "=px/fx_hk*sh_v"
    D["A5"] = "負債 D（借款＋融資租賃）"; D["B5"] = "=debt_v+lease_fin"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(g_cap, rf)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-09-30；DCF 口徑）＝現金部位 − 借款 − 融資租賃 − 非控股權益"; D["B10"] = "=cash_v-debt_v-lease_fin-mi_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px/fx_hk*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_fin)*kd*(1-tax_w))/((px/fx_hk*sh_v)+debt_v+lease_fin)+wacc_adj-wacc,9)"
    D["A12"] = "檢查：淨現金 − 資產負債表各項（應為 0）"; D["B12"] = "=ROUND(dcf_nc-(cash_v-debt_v-lease_fin-mi_v),9)"
    D["A13"] = "淨現金（Comparable 口徑；另扣營業租賃，與同業 EV 一致）"; D["B13"] = "=dcf_nc-lease_op"; dn("cmp_nc", "DCF!$B$13")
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
        wind = f"MIN(0,h_inv_q3_26+h_rec_q3_26-h_pay_q3_26+fc_wc*(rev_q4-h_rev_q4_25)+SUM(PL!G{R['dwc']}:L{R['dwc']}))"
        D.cell(t + 2, 3, f'=IF(G{b}<0,"終端年仍虧損：終值取「永久虧損」與「收攤並付清供應商淨欠款」損失較小者（規格 v1.1 自洽檢查；此情境 DCF 只作下檔參考）","通過：終端年獲利")')
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=IF(OR(B{t+1}>0,tv_wind=0),B{t+1}*(1-g_tv/ronic)/(wacc-g_tv),MAX(B{t+1}*(1-g_tv/ronic)/(wacc-g_tv),{wind}))"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（DCF 口徑）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 第四季模型值）", f"=PL!F{R['q4fcff']}"),
                 ("股權價值（百萬人民幣）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，人民幣）", f"=MAX(0,B{t+7})/sh_v"),
                 ("每股價值（評價日，港元）", f"=B{t+8}*fx_hk"),
                 ("DCF 情境價值推到 12 個月後（港元；×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt*fx_hk"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(B{t+4}<=0,\"標示：EV≤0（營運價值為負）\",IF(B{t+3}/B{t+4}<0.8,\"通過\",\"標示：超過 80%\"))"),
                 ("EV 占股權價值", f"=B{t+4}/B{t+7}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（港元，推到 12 個月後）", f"=MAX(0,(B{t}+IF(OR(G{b+5}>0,tv_wind=0),G{b+5}*(1+g_tv)/(wacc-g_tv),MAX(G{b+5}*(1+g_tv)/(wacc-g_tv),{wind}))/(1+wacc)^6)+B{t+5}+B{t+6})/sh_v*fx_hk*(1+ke)^t_tgt-dps_tgt*fx_hk"),
                 ("不設 0 下限的每股價值（港元，推到 12 個月後；揭露用）", f"=B{t+7}/sh_v*fx_hk*(1+ke)^t_tgt-dps_tgt*fx_hk")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        D[f"B{t+13}"].number_format = "0.0%"
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6, stub=t + 6, raw=t + 15)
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
    roll = lambda s: f"(PL!G{PR[s]['fcff']}+(1-tax_w)*PL!G{PR[s]['nonop']}-PL!G{PR[s]['div']})"
    r_cu = vrow("Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2027 營收＋淨現金（港元）",
                [f"=MAX(0,evs_med*PL!G{PR[s]['rev']}+cmp_nc+DCF!B{DR[s]['stub']}+nc_roll*{roll(s)})/sh_v*fx_hk" for s in SC],
                "淨現金為 Comparable 口徑（另扣營業租賃）；加第四季與 FY2027 模型現金流，推到 FY2027 年底")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"=MAX(0,evs_med*rel_k*PL!G{PR[s]['rev']}+cmp_nc+DCF!B{DR[s]['stub']}+nc_roll*{roll(s)})/sh_v*fx_hk" for s in SC], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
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
    V.cell(vr, 6, "自由現金流＝FCFF（不含業外利息收益）；公司不配息；庫藏股買回不計入"); vr += 1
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
    r_ncps = one("每股淨現金（DCF 口徑，港元；顯示用）", "=dcf_nc/sh_v*fx_hk", "現金部位 − 借款 − 融資租賃 − 非控股權益；未扣應付帳款及票據淨額（另一口徑見下方「扣除應付票據及帳款淨額後」三列）")
    r_ncm = one("淨現金 ÷ 市值（DCF 口徑；顯示用）", "=dcf_nc/(px/fx_hk*sh_v)")
    r_ncp = one("每股淨現金再扣營運資金負值後（港元；顯示用）", "=(dcf_nc+h_inv_q3_26+h_rec_q3_26-h_pay_q3_26)/sh_v*fx_hk", "把應付帳款及票據超過存貨與應收的部分視為要還的錢（停止營運的讀法）")
    r_ncw = one("扣除應付票據及帳款淨額後的淨現金（百萬人民幣；顯示用）", "=cash_st-debt_v-(h_pay_q3_26-h_rec_q3_26)",
                "現金及短期投資 − 借款 −（應付帳款及票據 − 應收帳款），2026-09-30；不進目標價")
    r_ncwp = one("扣除應付票據及帳款淨額後的每股淨現金（港元；顯示用）", f"=B{r_ncw}/sh_v*fx_hk",
                 "與上方 DCF 口徑每股淨現金並列。差異：本列把供應商帳期帶來的現金（應付帳款及票據減應收）視為要還的錢，現金只計現金與短期投資（不含受限制現金與長期定存與金融工具），不扣融資租賃與非控股權益；DCF 口徑則把應付款留在營運資金、由 FCFF 處理。估值方法不變，仍用 DCF 口徑")
    r_ncwm = one("扣除應付票據及帳款淨額後的淨現金 ÷ 市值（顯示用）", f"=B{r_ncw}/(px/fx_hk*sh_v)")
    r_evs = one("現行 EV ÷ 近四季營收（理想；顯示用）", "=(px/fx_hk*sh_v-cmp_nc)/(h_rev_q4_25+h_rev_q1_26+h_rev_q2_26+h_rev_q3_26)", "EV＝市值 − 淨現金（Comparable 口徑）；負值＝市值低於淨現金")
    r_rel = one("同業 EV ÷ 營收中位數（顯示用）", "=evs_med", "理想現行倍數接近 0，除以同業中位數的相對倍數沒有意義；調整後 Comparable 等於假設理想回到同業中位數")
    r_ievs = one("隱含 EV ÷ FY2027 營收（加權目標價；情境 B；顯示用）", f"=(B{r_tp}/fx_hk*sh_v-cmp_nc)/PL!G{PR['B']['rev']}")
    r_pe = one("現價 ÷ 情境 B FY2028 EPS（港元；顯示用）", f"=px/PL!H{PR['B']['epshk']}", "分母：模型情境 B FY2028 EPS；獲利接近損益兩平，本益比不作估值依據")
    r_g2 = one("含稅後業外收益、扣庫藏股買回的現金收支 FY2026–FY2030（情境 B；顯示用）",
               f"=SUM(PL!F{PR['B']['fcfad']}:J{PR['B']['fcfad']})+(1-tax_w)*SUM(PL!F{PR['B']['nonop']}:J{PR['B']['nonop']})-PL!F{PR['B']['bb']}", "與收支關卡並列：關卡用 FCFF、不計買回")
    r_vsh = one("車輛銷售占 FY2025 營收（顯示用）", "=h_veh_25/h_rev_25", "實體 AI（自駕）未單獨收費、未單獨揭露；整車屬線 1b 智慧車")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_ncm, r_ncwm, r_vsh): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "0.00"
    V[f"B{r_ncw}"].number_format = "#,##0.0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_cmpu, r_ncps, r_ncp, r_ncwp, r_evs, r_rel, r_ievs): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, cmpu=r_cmpu, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, gj=r_gj, wk=r_wk, ncps=r_ncps, ncm=r_ncm, ncp=r_ncp, ncw=r_ncw, ncwp=r_ncwp, ncwm=r_ncwm, evs=r_evs, ievs=r_ievs, g2=r_g2, vsh=r_vsh)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與市場共識、公司揭露對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收（百萬人民幣）", f"=PL!F{B_['rev']}", "=cons_rev26", "資料商共識 24 位（2026-10-21，財報前，只作歷史對照；Interested-party）"),
          ("FY2026 交付量（台） vs 前三季實績＋10 月實績 29,025＋第四季指引其餘月份", f"=PL!F{B_['del']}", f"={S9('h_del')}+del_q4", "同一來源（指引中點），差應為 0；10、11 月實績 74,275 台（公司 12 月 1 日公告），12 月需 35,725–40,725 台落在指引內"),
          ("FY2026 Non-GAAP EPS 近似（模型：歸屬淨利＋股權報酬，÷ 股數；人民幣） vs 共識", f"=(PL!F{B_['ni']}+{S9('h_sbc')}+h_sbc_q3_26)/PL!F{B_['sh']}", "=cons_eps26", "共識為財報前；每股或每 ADS 口徑頁面未標明，只看方向"),
          ("FY2027 EPS（模型，人民幣） vs 共識摘要欄", f"=PL!G{B_['eps']}", "=cons_eps27", "共識摘要欄未查核，不作依據；Non-GAAP 與 GAAP 口徑不同"),
          ("2026 第四季每台車輛銷售收入（指引推得，萬人民幣） vs 第三季實績", "=(rev_q4-h_oth_q3_26)/del_q4*100", "=h_veh_q3_26/h_del_q3_26*100", "指引中點隱含每台收入與第三季相近"),
          ("FY2027 車輛毛利率（情境 B） vs 2026 第三季實績", f"=PL!G{B_['vm']}", "=1-h_cogv_q3_26/h_veh_q3_26", "基準高於最近一季 1.2pt；公司稱毛利率下半年持續擴張（Interested-party）"),
          ("FY2027 交付量（情境 B，台） vs 2026 下半年年化", f"=PL!G{B_['del']}", "=(h_del_q3_26+del_q4)*2", "下半年為旺季，年化值偏高"),
          ("加權目標價 vs 賣方平均目標價（港元）", "=tp", "=cons_tp", "賣方 25 位平均（財報前；Interested-party）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_li_auto.py 格點搜尋；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_li_auto.py 以 LibreOffice 重算每一案例）；結果為常數快照。估值評等只看上檔空間；另列各案的收支關卡（情境 B）"
    SE["A2"] = "每案只改一個鍵（或一組同源鍵），其他輸入維持基準；情境權重與線模型讀值另列。第四季交付與營收指引同源，同一案同時變動。車輛毛利率與每台收入是不同來源的假設，未設聯動。業外淨收益率只影響 EPS 與淨現金滾算，目標價不變（DCF 用 FCFF、Comparable 用營收）"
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
        SE.cell(sr + 1, 1, "註：相對基準欄以本檔 Val 頁加權目標價（即時）為分母；模型狀態 STALE 表示 In 頁改過、須重跑 build_li_auto.py")
    SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 36; SE.column_dimensions["C"].width = 20

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = f"對帳 — 本模型使用的線層級變數（線 1b 智慧車：{LINE_REL}「下游取數」頁；建置時讀值）；與線模型不一致的自設值寫明理由"
    hdr(RE, 2, ["變數", "線模型儲存格", "線模型低", "線模型基準", "線模型高", "單位", "本模型用法", "一致性"])
    recs = []
    for nm, y, use, cons in ((CNT, 2026, "÷ 滲透率＝中國乘用車國內零售 2026 → In 零售 2026（情境 A＝高、B＝基準、C＝低）", "一致（直接讀值相除）"),
                             (CNT, 2030, "÷ 滲透率＝中國乘用車國內零售 2030 → In 零售 2030；情境 B 敏感度低／高＝線模型低／高", "一致；2031–2032 線模型下游取數無車數，本模型依 2026–2030 年複合成長率外推（自設）"),
                             (PEN, 2026, "In 城市 NOA 滲透率 2026；零售的除數；壓力係數的基期", "一致"),
                             (PEN, 2027, "In 城市 NOA 滲透率 2027", "一致"),
                             (PEN, 2028, "In 城市 NOA 滲透率 2028", "一致"),
                             (PEN, 2030, "In 城市 NOA 滲透率 2030；零售的除數", "一致"),
                             (PEN, 2032, "In 城市 NOA 滲透率 2032", "一致；三情境同用線模型基準值（方向對理想是利多或利空沒有證據）"),
                             ("中國 L3 滲透率", 2030, "未進公式（理想 L3 車型與收費未揭露）", "—")):
        d = ln(nm, y)
        recs.append((f"{nm} {y}", f"下游取數!C{d['row']}:E{d['row']}", d["lo"], d["b"], d["hi"], d["unit"], use, cons))
    recs.append(("理想占中國乘用車國內零售比重", "線模型未建（只有全市場）", None, None, None, "%", "In 理想份額 FY2030（Assumed，情境 A／B／C）", "線模型無對應值（自設）：FY2026 約 2.2% 為交付量 ÷ 線模型零售"))
    recs.append(("每台車輛銷售收入、車輛毛利率", "線模型未建（線模型的每車智能內容是供應商口徑）", None, None, None, "—", "In 每台收入年變動、車輛毛利率（Assumed）", "線模型無對應值（自設）"))
    recs.append(("城市 NOA 普及對理想毛利率的影響", "線模型未建", None, None, None, "x", "In 壓力係數（基準 0；高案 0.10 只進 Sens）", "自設；無量化證據，基準不調整"))
    for i, row in enumerate(recs, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    i = 3 + len(recs) + 1
    RE.cell(i, 1, "實體 AI 分部比重").font = BOLD
    RE.cell(i + 1, 1, "單獨計價的自駕／軟體營收占營收"); RE.cell(i + 1, 2, "未揭露"); RE.cell(i + 1, 7, "公司營收只分車輛銷售、其他銷售及服務；自研輔助駕駛隨車標配或選裝，未單獨列示")
    RE.cell(i + 2, 1, "車輛銷售（線 1b 智慧車整車）占 FY2025 營收"); RE.cell(i + 2, 4, f"=Val!B{r_vsh}"); RE.cell(i + 2, 6, "%"); RE.cell(i + 2, 7, "整車即智慧車；占估值比重未拆分（本模型整家估值，沒有獨立的自駕模組）")
    RE[f"D{i + 2}"].number_format = "0.0%"
    RE.cell(i + 3, 1, "評等由哪個分部決定"); RE.cell(i + 3, 2, "車輛銷售"); RE.cell(i + 3, 7, "車輛毛利率、交付量與淨現金決定目標價；其他銷售及服務占營收約 5%")
    RE.column_dimensions["A"].width = 36; RE.column_dimensions["G"].width = 50; RE.column_dimensions["H"].width = 60

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("供應商帳期縮短（應付帳款及票據約 407 億，占現金部位近半）", "是（Sens：一次性營運資金流出、營運資金比率）", "事件型尾端風險只進 Sens，不進基準", "應付帳款及票據餘額、應付天數；主管機關對車廠帳期的規範"),
             ("中國乘用車市場下滑與價格競爭（2026 年 1–10 月零售年減，線模型追蹤指標）", "是（情境 C：零售低值、份額、每台收入、毛利率）", "情境 C", "乘聯會月度零售、理想月交付量"),
             ("城市 NOA 普及後自研輔助駕駛差異化縮小", "部分（壓力係數，基準 0；高案進 Sens）", "無量化證據", "中國城市 NOA 滲透率（線模型）、理想車輛毛利率"),
             ("純電新車（i 系列）放量不如預期、增程車型被競品侵蝕", "部分（份額情境 C）", "公司未揭露車型別交付與毛利", "月交付量、新車訂單"),
             ("現金被用於虧損、買回或投資而非留存（市值約等於淨現金）", "部分（淨現金逐年滾算；買回列說明列）", "資本配置不可預測", "現金部位、買回進度（計畫餘額約 3.1 億美元）"),
             ("雙重股權結構與創辦人控制；美國存託憑證下市或地緣政治", "否", "不可量化", "監管公告"),
             ("召回與品質事件（2025 第三季 MEGA 召回估計成本）", "否", "金額未單獨揭露", "召回公告、保固準備")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 40

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([Q3, Q2, Q1, FY25, FY24, MR7, SAC, SAF, SAS + "：同業網址見 In 頁 E 節；理想統計頁 https://stockanalysis.com/quote/hkg/2015/statistics/（頁面 2026-09-20）",
                            YCL, CNRF, DAMO, LINE_REL + "（下游取數、輸入頁）", "physical_ai/map/profiles/2015.md（背景；數字已另行查證）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    bid = sens["build_id"] if sens else "（基準檔）"
    RD["A1"] = f"理想汽車 Li Auto（2015.HK）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026 年 12 月 23 日（財報為 2026 年第三季，11 月 25 日公布）；成品日 2026 年 12 月 25 日；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 港元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：理想汽車是靠賣車賺錢的智慧車車廠，自研輔助駕駛隨車提供、沒有單獨收費的營收；股價由「車輛毛利率能否回到讓本業獲利的水準」與「市值約等於淨現金」兩件事決定——車輛銷售＝中國乘用車國內零售（線模型）× 理想份額 × 每台收入"
    RD["A4"] = (f'="在車輛毛利率 FY2027 起 "&TEXT(vm_fy_B,"0.0%")&"（2026 第三季 "&TEXT(1-h_cogv_q3_26/h_veh_q3_26,"0.0%")&"）、理想占中國零售比重 FY2030 "&TEXT(shr_fy30_B,"0.0%")&"、同業 EV ÷ 營收中位數 "&TEXT(evs_med,"0.00")&" 倍且不另調整的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 港元（DCF "&TEXT(Val!B{r_dcft},"0.00")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬人民幣）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 港元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"。每股淨現金 "&TEXT(Val!B{r_ncps},"0.00")&" 港元（淨現金 ÷ 市值 "&TEXT(Val!B{r_ncm},"0%")&"）；扣除應付票據及帳款淨額後（現金及短期投資 − 借款 −〔應付 − 應收〕）淨現金 "&TEXT(Val!B{r_ncw},"#,##0")&" 百萬人民幣、每股 "&TEXT(Val!B{r_ncwp},"0.00")&" 港元（÷ 市值 "&TEXT(Val!B{r_ncwm},"0%")&"），"&IF(Val!B{r_ncwp}<px,"低於","高於")&"現價 "&TEXT(px,"0.00")&"——兩口徑差在是否把供應商帳期帶來的現金視為要還的錢，估值仍用 DCF 口徑；理想現行 EV ÷ 近四季營收 "&TEXT(Val!B{r_evs},"0.00")&" 倍、同業中位數 "&TEXT(evs_med,"0.00")&" 倍"'
    RD["A6"] = "失效條件（可觀察）：車輛毛利率連兩季低於 13%；季交付量連兩季低於 9 萬台；應付帳款及票據單季減少超過 50 億人民幣而營收未下滑；現金部位跌破 700 億人民幣"
    RD["A7"] = "範圍：不讀 Siliconomics／Tokenomics／Wattonomics（算力線）；車用晶片（含自研晶片）規格與成本不在本模型。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = f'="實體 AI 比重：單獨計價的自駕或軟體營收公司未揭露（隨車提供）；車輛銷售占 FY2025 營收 "&TEXT(Val!B{r_vsh},"0.0%")&"，整車屬線 1b 智慧車；占估值比重未拆分；評等由車輛銷售（毛利率、交付量）與淨現金決定"'
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
LO = "file://" + os.path.join(os.path.expanduser("~"), "lo_li_auto_profile")   # 呼叫端以 HOME 隔離 LibreOffice 設定檔
def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for attempt in range(2):
        try:
            subprocess.run(["soffice", f"-env:UserInstallation={LO}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + srcs,
                           check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
            break
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", "lo_li_auto_profile"], check=False)
            if attempt: raise
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value, rel_own=V[f"B{VR['evs']}"].value / next(r[4].value for r in wb["In"].iter_rows() if r[0].value == "evs_med"))
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
            if row[0] == "beta": d["beta"] = row[4]
            if isinstance(row[0], str) and row[0] in ("evs_byd", "evs_leap"): d.setdefault("evs", {})[row[0]] = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
        nf = sum(w[s] * wb["DCF"][f"B{DR[s]['raw']}"].value for s in SC)
        d["nf_dcf"] = nf; d["nf_tp"] = wd * nf + (1 - wd) * d["cmp"]; d["raw_C"] = wb["DCF"][f"B{DR['C']['raw']}"].value
    return d

def run_cases(ovs, with_dr=False):
    d = tempfile.mkdtemp(prefix="lia_"); paths = []; VR = DR = None
    for i, ov in enumerate(ovs):
        p = os.path.join(d, f"c{i:03d}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = []
    for j in range(0, len(paths), 12):
        outs += recalc_many(paths[j:j + 12], os.path.join(d, "o"))
    vals = [read_vals(o, VR, DR if with_dr else None) for o in outs]
    shutil.rmtree(d, ignore_errors=True); return vals

def in_val(k, col):
    for row in ROWS:
        if row[0] == k: return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

CASES = [("vm_q4", "第四季車輛毛利率"), ("ox_q4", "第四季費用相對第三季"),
         ("shr_fy30_B", "理想占中國零售比重 FY2030（情境 B）"), ("asp_g_B", "每台車輛銷售收入年變動（情境 B）"), ("vm_fy_B", "車輛毛利率 FY2027 起（情境 B）"),
         ("vm_sh", "車輛毛利率平移（三情境同動）"), ("noa_k", "城市 NOA 普及壓力係數"), ("g_oth", "其他銷售及服務年增"), ("om_r", "其他銷售及服務毛利率"),
         ("rd_el", "研發費用彈性"), ("sga_el", "銷管費用彈性"), ("ooi_f", "其他營業收益淨額"), ("nint_y", "業外淨收益率"), ("tax_w", "有效稅率"),
         ("da_fy26", "折舊攤銷 FY2026"), ("da_r", "折舊攤銷 ÷ 營收"), ("fc_cx", "資本支出 ÷ 營收"), ("fc_wc", "營運資金 ÷ 營收增量"), ("wc_reset", "FY2027 一次性營運資金流出"),
         ("sh_v", "評價日股數"), ("beta", "β"), ("erp", "ERP"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"),
         ("w_dcf", "DCF 權重"), ("evs_med", "同業 EV ÷ 營收中位數"), ("rel_k", "相對倍數係數"), ("tv_wind", "終端年虧損的終值改回永久虧損"), ("nc_roll", "Comparable 淨現金改回 2026 年底")]
NUMV = {"sh_v": {"lo": 1951.034868 - 37.762824 / 2, "hi": 1733.614065 + 345.199159 - (37.762824 - 20.178916)},
        "om_r": {"lo": 0.30, "hi": 0.42}}

def rating(u): return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def main():
    if "--raw" in sys.argv:
        ov = json.loads(os.environ.get("LIA_OVERRIDE", "{}"))
        build(sys.argv[sys.argv.index("--raw") + 1], ov); return
    b0_ = run_cases([{}], with_dr=True)[0]; px0 = b0_["tp"] / (1 + b0_["up"]); beta_b = b0_["beta"]; EVS = b0_["evs"]
    specs = []   # (drv, set, key, ov)
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = beta_b + (-0.3 if side == "lo" else 0.3)
            if k == "evs_med": v = EVS["evs_leap" if side == "lo" else "evs_byd"]
            if k in NUMV: v = NUMV[k][side]
            if v is None: continue
            b_ = in_val(k, "base")
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            specs.append((drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k, {k: v}))
    lo30 = ln(CNT, 2030)["lo"] / ln(PEN, 2030)["lo"]; hi30 = ln(CNT, 2030)["hi"] / ln(PEN, 2030)["hi"]
    specs.append(("線模型中國零售 2030 取低值（情境 B）（低）", f"mkt_fy30_B＝{lo30:.4g}", "mkt_fy30_B", {"mkt_fy30_B": lo30}))
    specs.append(("線模型中國零售 2030 取高值（情境 B）（高）", f"mkt_fy30_B＝{hi30:.4g}", "mkt_fy30_B", {"mkt_fy30_B": hi30}))
    specs.append(("第四季交付與營收同取指引下緣（低）", "del_q4＝110000、rev_q4＝31700", "del_q4,rev_q4", {"del_q4": 110000, "rev_q4": 31700}))
    specs.append(("第四季交付與營收同取指引上緣（高）", "del_q4＝115000、rev_q4＝33100", "del_q4,rev_q4", {"del_q4": 115000, "rev_q4": 33100}))
    for s in SC:
        specs.append((f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}", {f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
    specs.append(("營運價值為零（Comparable 只計淨現金）", "rel_k＝0", "rel_k", {"rel_k": 0.0}))
    specs.append(("本業倍數維持理想現行水準（不回到同業中位數）", f"rel_k＝{b0_['rel_own']:.3g}", "rel_k", {"rel_k": b0_["rel_own"]}))
    specs.append(("只看 DCF", "w_dcf＝1", "w_dcf", {"w_dcf": 1.0}))
    specs.append(("WACC 加 2 個百分點", "wacc_adj＝+0.02", "wacc_adj", {"wacc_adj": 0.02}))
    specs.append(("β 改回 v0.1 舊做法（理想與同業股票 β）", "beta＝0.6985", "beta", {"beta": 0.6985}))
    specs.append(("供應商帳期縮短：一次付清 60 天以外的欠款（約 257 億）", "wc_reset＝2.565e+04", "wc_reset", {"wc_reset": 25650.0}))
    vals = run_cases([{}] + [s[3] for s in specs], with_dr=True)
    base = vals[0]; print("基準", base)
    cases = []
    for (drv, st, key, ov), v in zip(specs, vals[1:]):
        for kk in ("alt_dcf", "alt_tp", "nf_dcf", "nf_tp", "raw_C", "beta", "evs", "rel_own"): v.pop(kk, None)
        cases.append(dict(drv=drv, set=st, key=key, **v)); print(drv, round(v["tp"], 3), v["rt"], round(v["gate"]))
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    up_ = base["nf_tp"] / px0 - 1
    cases.append(dict(drv="DCF 不設 0 下限（情境 C 股權價值為負時照負值計）", set="DCF 頁不設下限列", key="dcf_floor", tp=base["nf_tp"], dcf=base["nf_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    # 反解：格點搜尋（兩輪），找使上檔＝0、升一級、降一級的值
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    targets = [("目標價＝現價（上檔 0%）", 0.0)] + ([(f"升一級邊界（上檔 {upper:+.0%}）", upper)] if upper is not None else []) + ([(f"降一級邊界（上檔 {lower:+.0%}）", lower)] if lower is not None else [])
    revs = []
    NG = 12
    for key, b0, lo_, hi_, note in (("vm_sh", 0.0, -0.09, 0.09, "車輛毛利率平移（三情境同加；情境 B 基準 16.5%）"),
                                    ("shr_fy30_B", 0.025, 0.0, 0.06, "情境 B 理想占中國零售比重 FY2030（情境 A／C 不動）"),
                                    ("rel_k", 1.0, 0.0, 3.0, "相對倍數係數（乘在同業 EV ÷ 營收中位數上；0＝營運價值為零）")):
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
    fp = fingerprint(); bid = f"li_auto-{VER}-{fp}"
    tmp = tempfile.mkdtemp(prefix="liaf_"); raw = os.path.join(tmp, NAME)
    sens = dict(build_id=bid, fp=fp, fp_sum=0, base=base, cases=cases)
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
    json.dump(dict(build_id=bid, base=base, cases=cases, rev=revs, names=nn, bad_names=bad), open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    json.dump(dict(company="理想汽車 Li Auto", ticker="2015.HK", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=v, unit="百萬人民幣", source=FY25 + " 營收明細")
                                      for n, l, v in (("Vehicle sales", "車輛銷售（Vehicle sales）營收", 106683.1), ("Other sales and services", "其他銷售及服務（Other sales and services）營收", 5629.4))],
                   sublines=[],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：交付量 × 每台收入 − 車輛銷售（應為 0）"],
                   note="公司只有一個營運分部；營收固定揭露兩線（車輛銷售、其他銷售及服務），作為營收分部層。命題模組（中國零售 × 份額 × 每台收入）驅動車輛銷售；自駕或軟體沒有單獨揭露的營收，不設子列"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    write_readme(os.path.join(dist, NAME), VR, PR, bid, sens, revs)


def write_readme(path, VR, PR, bid, sens, revs):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"
    IV = {I.cell(r, 1).value: I.cell(r, 5).value for r in range(1, I.max_row + 1) if isinstance(I.cell(r, 1).value, str)}
    inv = lambda k: IV[k]
    base_tp = g(f"B{VR['tp']}"); px = inv("px"); base_rt = g(f"B{VR['rt']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / base_tp - 1))[:10]
    rvv = lambda r: r["val"] if isinstance(r["val"], str) else f"{r['val']:.4f}"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvv(r)} | {r['base']:.4f} | {r['note']} |" for r in revs)
    def yr(s, k, fm="{:,.0f}"):
        return " | ".join(fm.format(P[f'{COL[y]}{PR[s][k]}'].value) if isinstance(P[f'{COL[y]}{PR[s][k]}'].value, (int, float)) else "—" for y in YRS)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['ca'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} |" for i, s in enumerate(SC))
    rts = sorted(set(rating(c["tp"] / px - 1) for c in sens["cases"]))
    diff = [c for c in sens["cases"] if rating(c["tp"] / px - 1) != base_rt]
    gneg = [c for c in sens["cases"] if c.get("gate") is not None and c["gate"] < 0]
    gate_b = g(f"C{VR['gate']}")
    cz = next(c for c in sens["cases"] if c["set"] == "rel_k＝0"); cd = next(c for c in sens["cases"] if c["set"] == "w_dcf＝1"); cf = next(c for c in sens["cases"] if c["key"] == "dcf_floor")
    def rvf(key, lab):
        r = next((r for r in revs if r["key"] == key and lab in r["label"]), None)
        return None if r is None or isinstance(r["val"], str) else r["val"]
    def rtxt(key, lab, fm):
        v = rvf(key, lab); return "區間內無解" if v is None else fm(v)
    DB = wb["DCF"]; HS = wb["Hist"]
    HROW = {HS.cell(r, 1).value: r for r in range(1, HS.max_row + 1)}
    hv = lambda lab, L: HS[f"{L}{HROW[lab]}"].value
    pdt = inv("px_date"); pdt = pdt.strftime("%Y-%m-%d") if hasattr(pdt, "strftime") else "最新收盤"
    FXN = "以最新收盤的 HKD=X 與 CNY=X 換算"
    c60 = next(c for c in sens["cases"] if c["key"] == "wc_reset" and "60 天" in c["drv"])
    txt = f"""# physical_ai/li_auto — 理想汽車 Li Auto（2015.HK）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

港交所主板上市（另有 Nasdaq：LI，1 ADS＝2 股）；報表人民幣（US GAAP）、股價與目標價港元（{FXN}，1 人民幣＝{inv('fx_hk'):.4f} 港元）。本 README 的數字由 `build_li_auto.py` 從重算後的成品讀出產生，不手寫。

**{RD['A8'].value}**

**本版沒有做的部分（高不確定性原則：證據到哪裡判斷到哪裡）：** 沒有車型別（增程 L 系列、純電 i 系列、MEGA）交付與毛利拆分（公司未揭露）；沒有自駕或軟體的獨立營收模組（公司未單獨收費、未揭露）；沒有海外交付拆分；城市 NOA 滲透率對理想毛利率的影響沒有量化證據，基準不調整、只列 Sens；FY2026 折舊攤銷與期末流通股數為估計值（季報新聞稿未揭露，20-F 與 10 月月報表未核對）。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**一句話：** 理想 FY2025 營收 {hv('營收（公司合計）','D')/1000:,.1f} 十億人民幣、交付 {hv('交付量（台）','D')/10000:.1f} 萬台，營業利益由 FY2024 的 {hv('營業利益','C')/100:+,.0f} 億轉為 2026 前三季的 {sum(hv('營業利益',L) for L in 'FGH')/100:+,.0f} 億人民幣（車輛毛利率第一季 {(1-hv('營業成本：車輛銷售','F')/hv('車輛銷售（Vehicle sales）','F'))*100:.1f}% → 第三季 {(1-hv('營業成本：車輛銷售','H')/hv('車輛銷售（Vehicle sales）','H'))*100:.1f}%）。現價 {f2(px)} 港元對應的市值裡，淨現金占 {g(f"B{VR['ncm']}"):.0%}（每股淨現金 {f2(g(f"B{VR['ncps']}"))} 港元，DCF 口徑），市場給本業的價值很低；但若扣除應付票據及帳款淨額（現金及短期投資 − 借款 −〔應付 − 應收〕），每股淨現金只有 {f2(g(f"B{VR['ncwp']}"))} 港元（淨現金 {g(f"B{VR['ncw']}"):,.0f} 百萬人民幣），{'低於' if g(f"B{VR['ncwp']}") < px else '高於'}現價——「市值約等於淨現金」只在不把供應商帳款視為負債的口徑成立。若供應商帳期縮短到 60 天、一次付清多出的欠款（約 257 億人民幣），目標價變成 {f2(c60['tp'])} 港元（{pc(c60['tp']/px-1)}，{rating(c60['tp']/px-1)}）。上檔 {pc(g(f"B{VR['up']}"))} 中，Comparable 貢獻 {pc(g(f"B{VR['a2']}"))}（把本業用同業 EV ÷ 營收中位數 {inv('evs_med'):.2f} 倍計價，Analogy），DCF 貢獻 {pc(g(f"B{VR['a1']}"))}（情境 B 的 DCF {f2(g(f"C{VR['dcfr']}"))} 港元高於淨現金加一年的股權成本不多；加權值被情境 A 的 {f2(g(f"B{VR['dcfr']}"))} 拉高，情境 C 為 {f2(g(f"D{VR['dcfr']}"))}：終端年仍虧損，終值改用收攤並付清供應商淨欠款）。只看 DCF 為 {f2(cd['tp'])} 港元（{pc(cd['tp']/px-1)}）；營運價值算零為 {f2(cz['tp'])} 港元（{pc(cz['tp']/px-1)}）；DCF 不設 0 下限為 {f2(cf['tp'])} 港元（{pc(cf['tp']/px-1)}，{rating(cf['tp']/px-1)}）。這個結論主要建立在 Analogy／Assumed 輸入上。

## 估值（評價日 2026-12-31；目標時點約 12 個月；港元）
| 情境 | DCF（推到 12 個月後） | Comparable（EV ÷ 營收＋淨現金） | 情境目標價 |
|---|---|---|---|
{scn}

- 加權目標價 **{f2(base_tp)} 港元**（DCF {f2(g(f"B{VR['dcf']}"))}、Comparable {f2(g(f"B{VR['cmp']}"))}），現價 {f2(px)}（{pdt} 收盤），上檔 {pc(g(f"B{VR['up']}"))}，估值評等 **{base_rt}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B FY2026–30 自由現金流扣股利 {gate_b:,.0f} 百萬人民幣；情境 A／C {g(f"B{VR['gate']}"):,.0f}／{g(f"D{VR['gate']}"):,.0f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 收支關卡口徑：自由現金流＝FCFF（不含業外利息收益），公司不配息，庫藏股買回不計入。FY2026 為 {P[f"F{PR['B']['fcff']}"].value:,.0f}（前三季實績＋第四季模型）。若加回稅後業外收益並扣 2026 年買回 {inv('bb_fy26'):,.0f}，FY2026–30 合計為 {g(f"B{VR['g2']}"):,.0f} 百萬人民幣（Val 頁顯示用）。Sens {len(sens['cases'])} 案中有 {len(gneg)} 案的關卡為負。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC；人民幣現金流、人民幣 10 年期 rf，g 受 rf 上限）50%＋Comparable 50%（同業 4 家〔比亞迪、吉利、零跑、蔚來，與小鵬模型同一組〕EV ÷ 近四季營收中位數 {inv('evs_med'):.2f} 倍 × FY2027 營收＋FY2027 年底淨現金；**Comparable 取用年度 FY2027**）。相對倍數係數 1.00（未調整：缺歷史相對倍數）；Sens 另列 0.5 與 0。本益比不適用：獲利接近損益兩平，改用 EV ÷ 營收（工作單補充第 4 點的前瞻 P/E 口徑不適用）。
- 淨現金兩種口徑：DCF 用現金部位 88,182（已扣受限制現金 18）− 借款 10,294 − 融資租賃 443 − 非控股權益 537 ＝ {DB['B10'].value:,.0f} 百萬人民幣（US GAAP 營業租賃費用已在營業利益內，不扣）；Comparable 另扣營業租賃 7,012 ＝ {DB['B13'].value:,.0f}（資料商同業 EV 含租賃）。
- 理想現行 EV ÷ 近四季營收 {g(f"B{VR['evs']}"):.2f} 倍；加權目標價隱含 EV ÷ FY2027 營收 {g(f"B{VR['ievs']}"):.2f} 倍。賣方 25 位平均目標價 {inv('cons_tp'):.2f} 港元（2026-10-21，財報前，只作歷史對照）。DCF 以 RONIC＝WACC 假設新投資不創造超額價值，Comparable 假設本業值同業中位數倍數，兩法對理想競爭力的隱含假設不同。
- 每股淨現金若再扣營運資金負值（應付帳款及票據超過存貨與應收的部分）為 {f2(g(f"B{VR['ncp']}"))} 港元（顯示用；停止營運的讀法）。
- 每股淨現金兩口徑並列：DCF 口徑 {f2(g(f"B{VR['ncps']}"))} 港元（{'高於' if g(f"B{VR['ncps']}") > px else '低於'}現價 {f2(px)}）；扣除應付票據及帳款淨額後（現金及短期投資 {inv('cash_st'):,.1f} − 借款 {inv('debt_v'):,.1f} −〔應付帳款及票據 − 應收帳款〕＝ {g(f"B{VR['ncw']}"):,.1f} 百萬人民幣）{f2(g(f"B{VR['ncwp']}"))} 港元（{'高於' if g(f"B{VR['ncwp']}") > px else '低於'}現價）。差異來自：後者把供應商帳期帶來的現金視為要還的錢、現金不含受限制與長期部分、不扣融資租賃與非控股權益。估值方法不變（DCF 與 Comparable 仍用各自口徑的淨現金，應付款的變動由 FCFF 的營運資金處理）。

## 營收分部（官方營收線；PL 頁三情境，情境 B，百萬人民幣）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| 交付量（台） | {yr('B','del')} |
| 每台車輛銷售收入（萬人民幣） | {yr('B','asp','{:.1f}')} |
| 車輛銷售 | {yr('B','veh')} |
| 其他銷售及服務 | {yr('B','oth')} |
| 營收（合併） | {yr('B','rev')} |
| 車輛毛利率（%） | {" | ".join(f"{P[f'{COL[y]}{PR['B']['vm']}'].value*100:.1f}" for y in YRS)} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 歸屬普通股股東淨利 | {yr('B','ni')} |
| EPS（人民幣） | {yr('B','eps','{:.2f}')} |
| FCFF | {yr('B','fcff')} |

- FY2023–FY2025 實績（公司財報新聞稿）；FY2026＝前三季實績＋第四季公司指引（交付 11.0–11.5 萬台、營收 317–331 億人民幣，取中點）；FY2027 起為模型。
- 命題模組：交付量＝中國乘用車國內零售（線模型：城市 NOA 新車數 ÷ 滲透率，2026 與 2030 年讀值，其餘年內插外推）× 理想份額（FY2026 {P[f"F{PR['B']['shr']}"].value*100:.2f}% → FY2030 情境 B {inv('shr_fy30_B')*100:.1f}%）；每台收入由 2026 下半年 {inv('asp_base'):.1f} 萬人民幣起每年 {inv('asp_g_B')*100:+.0f}%。
- 費用：研發與銷管以 FY2026 為基期，隨營收變動的彈性 {inv('rd_el'):.1f}／{inv('sga_el'):.1f}（Assumed）；業外＝{inv('nint_y')*100:.1f}% × 年初淨現金；稅率 {inv('tax_w')*100:.0f}%（損益表虧損年同率認列利益，自由現金流的 NOPAT 虧損年不認列）。
- 現金流：折舊攤銷 {inv('da_r')*100:.1f}%、資本支出 {inv('fc_cx')*100:.1f}% × 營收；營運資金增加＝{inv('fc_wc')*100:.0f}% × 營收增量（營運資金為負：營收成長帶來現金流入，下滑時流出）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 車輛毛利率 FY2027 起：情境 A／B／C {inv('vm_fy_A')*100:.1f}%／{inv('vm_fy_B')*100:.1f}%／{inv('vm_fy_C')*100:.1f}%（Assumed；FY2023 21.5%、FY2024 19.8%、FY2025 17.9%、2026 第三季 15.3%）。
- 理想占中國零售比重 FY2030：{inv('shr_fy30_A')*100:.1f}%／{inv('shr_fy30_B')*100:.1f}%／{inv('shr_fy30_C')*100:.1f}%；每台收入年變動 {inv('asp_g_A')*100:+.0f}%／{inv('asp_g_B')*100:+.0f}%／{inv('asp_g_C')*100:+.0f}%（Assumed）。
- 中國乘用車國內零售 2026／2030（萬台，線模型）：情境 A {inv('mkt_fy26_A'):,.0f}／{inv('mkt_fy30_A'):,.0f}、B {inv('mkt_fy26_B'):,.0f}／{inv('mkt_fy30_B'):,.0f}、C {inv('mkt_fy26_C'):,.0f}／{inv('mkt_fy30_C'):,.0f}（Derived）。
- 折現：rf {inv('rf')*100:.2f}%（人民幣 10 年期，逾期、跨模型一致）、β {inv('beta'):.3f}（全球車廠產業 β，扣除現金後無槓桿 1.15，依本公司負債比重新加槓桿；Damodaran 2026 年 1 月表。理想自身股票 β 0.54 被大量現金稀釋，不用）、ERP 5%、中國國家風險 0.91%、g＝MIN(3%, rf)、RONIC＝WACC。
- 評價日股數 {inv('sh_v'):,.1f} 百萬股（Derived：第三季加權平均 1,951.0 − 當季買回的一半＋選擇權 72.7 百萬份以庫藏股法；期末實際股數未取得，Sens 列 1,932–2,061）。
- 同業 EV ÷ 近四季營收：比亞迪 {inv('evs_byd'):.2f}（以最新收盤換算）、吉利 {inv('evs_geely'):.2f}、零跑 {inv('evs_leap'):.2f}、蔚來 {inv('evs_nio'):.2f}（三家自 12 月 26 日起也隨每週收盤換算，股數、淨現金與營收同比亞迪模型）；小鵬 {inv('evs_xpeng'):.2f} 只作對照。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 車輛毛利率（vm_fy、vm_q4） | 季報車輛毛利率（2026 第三季 15.3%） |
| 理想份額（shr_fy30） | 月交付量 ÷ 乘聯會月零售 |
| 每台收入年變動（asp_g） | 季車輛銷售 ÷ 季交付量（2026 第三季 27.1 萬人民幣） |
| 相對倍數（rel_k） | 理想 EV ÷ 近四季營收對同業中位數（現行 {g(f"B{VR['evs']}"):.2f} 對 {inv('evs_med'):.2f}） |
| 營運資金比率（fc_wc、wc_reset） | 應付帳款及票據餘額（2026-09-30 407 億人民幣） |

失效條件：{RD['A6'].value.split('：', 1)[1]}。各 Sens 案例的估值評等出現「{'、'.join(rts)}」。

**區間穩健性：** 基準評等為{base_rt}，距最近級距邊界 {g(f"B{VR['dist']}"):.1f} 個百分點；Sens 共 {len(sens['cases'])} 案中有 {len(diff)} 案的估值評等與基準不同（最低 {min(c['tp'] for c in sens['cases']):.2f} 港元：{min(sens['cases'], key=lambda c: c['tp'])['drv']}；最高 {max(c['tp'] for c in sens['cases']):.2f} 港元：{max(sens['cases'], key=lambda c: c['tp'])['drv']}）。{'評等只在點值成立，**不穩健**。' if diff else '各案評等相同。'}反解：車輛毛利率三情境同時平移 {rtxt('vm_sh', '現價', lambda v: f'{v*100:+.1f}pt')} 時目標價等於現價；平移 {rtxt('vm_sh', '降一級', lambda v: f'{v*100:+.1f}pt')} 即降一級；情境 B 份額 FY2030 降到 {rtxt('shr_fy30_B', '降一級', lambda v: f'{v*100:.2f}%')}、或相對倍數係數降到 {rtxt('rel_k', '降一級', lambda v: f'{v:.2f}')}（基準 1.00）即降一級；相對倍數係數與情境 B 份額各自降到 0 時目標價仍高於現價（{rtxt('rel_k', '現價', lambda v: f'{v:.2f}')}），因為 DCF 一腿含全部淨現金。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 | 收支關卡（情境 B） |
|---|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/base_tp-1)} | {rating(c['tp']/px-1)} | {c['gate']:,.0f} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁。

## 反解（整本重算，格點搜尋；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
讀線 1b 智慧車模型 `{LINE_REL}`「下游取數」：中國城市 NOA 新車數（2026、2030；C32:E33）÷ 中國城市 NOA 滲透率（C27:E27、C30:E30）＝中國乘用車國內零售 → In `mkt_fy26_*`、`mkt_fy30_*`（情境 A＝高、B＝基準、C＝低）；城市 NOA 滲透率 2026／2027／2028／2030／2032 基準值（D27:D31）→ In `noa_pen_fy*`。**與線模型不一致或線模型沒有的地方：** (1) 線模型下游取數沒有 2032 年車數，本模型 2031–2032 年零售依 2026–2030 年複合成長率外推；(2) 理想份額、每台收入、車輛毛利率線模型未建，為本模型自設（Assumed）；(3) 城市 NOA 滲透率對理想毛利率的壓力係數為自設，基準 0（不調整），三情境同用線模型基準滲透率。

## 限制與未取得資料
- 未取得：車型別交付與毛利、海外交付量、自駕或軟體單獨收費營收（公司未揭露）；應付票據占應付帳款及票據的比重；期末實際流通股數與 RSU 數量（只取得 2026-07 月報表，10 月月報表未找到）；執行長績效獎酬股份的歸屬條件現況；長期借款由 33 億增至 100 億人民幣的來源（新聞稿未說明）。
- 折舊攤銷歷史值取自資料商（二手來源，20-F 原文未核對）；FY2026 為 Assumed。
- 2026 上半年車輛毛利率偏低（6.1%、9.4%）的原因，公司只稱產品組合，是否含一次性項目未取得；基準車輛毛利率 {inv('vm_fy_B')*100:.1f}% 是判斷值。
- 同業股價都隨每週收盤更新，但淨現金與營收停在頁面日（吉利 11 月 23 日、零跑 12 月 8 日、蔚來 10 月 21 日第三季財報前）；同業 4 家少於 8 家，不做迴歸。資料商數字與本專案其他來源未交叉核對。
- 共識（目標價、FY2026 營收與 EPS）為 2026-10-21，早於第三季財報，只作歷史對照；FY2027 起逐年共識在付費牆後，未取得。
- 10 月 29,025 台、11 月 45,250 台（公司 12 月 1 日公告，CnEVPost 轉載 https://cnevpost.com/2026/12/01/li-auto-deliveries-nov-2026/）合計 74,275 台；要落在第四季指引內，12 月需 35,725–40,725 台，低於 11 月。模型沿用指引中點，未自行上調。11 月 i6 超過 2 萬台、占 44%，售價較低，對第四季毛利率可能是稀釋（未量化）。
- 前三季自由現金流 −67 億人民幣，第三季單季 +20 億；期間「應付關係人款」由 0.3 億增至 23.8 億（公司第三季新聞稿資產負債表），也是帶來現金的項目，未列入營運資金比率。
- 美股 LI 收盤 {inv('px_us'):.2f} 美元／ADS（約合每股 {inv('px_us')/2*7.8426:.2f} 港元），收盤時間較港股晚；本模型只用港股收盤。
- 未做：未參與製作的代理獨立核對（Project 規則第 10 條，待主代理安排）。

## 核對結果（建置後執行；指令見下）
CHECKS_PLACEHOLDER

## 檔案
- `build_li_auto.py`：建置＋整本重算 Sens／反解＋產生本 README、`segments.json`、`sens.json`。
- `dist/{NAME}`：成品（工作表 README、In、Hist、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 核對指令
```
python3 tools/in_layout/check_in_layout.py physical_ai/li_auto/dist/{NAME}
python3 tools/sens_coverage/check_sens_coverage.py physical_ai/li_auto/dist/{NAME} --require-keycol
python3 tools/model_governance/check_governance.py physical_ai/li_auto/dist/{NAME} --html physical_ai/li_auto/dist/{NAME[:-5]}.html
python3 tools/model_governance/check_rating_gate.py physical_ai/li_auto/dist/{NAME} --strict
python3 tools/model_governance/check_zero_rows.py physical_ai/li_auto/dist/{NAME}
python3 tools/model_governance/check_cached_values.py physical_ai/li_auto/dist/{NAME}
python3 tools/segment_check/check_segments.py physical_ai/li_auto
python3 tools/company_html/check_company_html.py physical_ai/li_auto
python3 tools/company_html/check_layout_v13.py physical_ai/li_auto/dist/{NAME[:-5]}.html --xlsx physical_ai/li_auto/dist/{NAME}
```

## 修正紀錄
- v0.2（2026 年 12 月 25 日）：(1) β 由理想與同業股票 β 的中位數 0.70 改為全球車廠產業 β（扣除現金後 1.15，重新加槓桿）；(2) 同業改為比亞迪、吉利、零跑、蔚來 4 家，與小鵬模型同一組，中位數由 0.48 倍降為約 0.30 倍（吉利、零跑、蔚來的倍數與比亞迪模型 v0.2 同值，分別是 12 月 21 日、12 月 8 日、12 月 23 日；先前採 10–11 月頁面值時為 0.395 倍）；(3) 情境 C 終端年仍虧損時，終值不再用「永久虧損」，改用收攤並付清供應商淨欠款；(4) Comparable 的淨現金推到 FY2027 年底；(5) 排除受限制現金；(6) 自由現金流的稅後營業利益在虧損年度不再認列 15% 所得稅利益（DCF 標準規格第 1 節，與小鵬模型一致），影響明確期、2026 年第四季、情境 C 終值與收支關卡；(7) 同業比亞迪的市值換算與選擇權行權價換算改用最新匯率；(8) Sens 新增「本業倍數維持理想現行水準」。小鵬模型用同樣的做法。

## 版本紀錄
- v0.2（2026 年 12 月 25 日）：見上方修正紀錄。
- v0.1（2026 年 11 月 29 日）：初版。
"""
    chk_path = os.path.join(HERE, "checks.txt")
    chk = open(chk_path).read().strip() if os.path.exists(chk_path) else "尚未執行（建置後跑下列指令，結果寫入 checks.txt 再重產本檔）。"
    open(os.path.join(HERE, "README.md"), "w").write(txt.replace("CHECKS_PLACEHOLDER", chk))


if __name__ == "__main__":
    if "--readme" in sys.argv:   # 只依現有成品與 sens.json 重產 README.md（核對結果寫入 checks.txt 後用）
        sj = json.load(open(os.path.join(HERE, "sens.json")))
        VR, PR, DR = build(os.path.join(tempfile.mkdtemp(prefix="liar_"), "x.xlsx"), {}, dict(build_id=sj["build_id"], fp_sum=0, base=sj["base"], cases=sj["cases"]), sj["rev"])
        write_readme(os.path.join(HERE, "dist", NAME), VR, PR, sj["build_id"], sj, sj["rev"])
    else:
        main()
