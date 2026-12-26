# Panasonic Holdings パナソニック（6752.T）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件：電池；線 2 智慧車：Tesla 交付）
# 用法：python3 physical_ai/panasonic/build_panasonic.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對與 HTML
# 會計年度：3 月決算，IFRS。本模型 FY2026＝2026-04-01～2027-03-31（公司稱 FY2027、2027年3月期）；FY2025＝2026年3月期（最新實績）。金額：十億日圓（¥B）；股數：百萬股；EPS、股價：日圓。
# 估值：第五批補充第 2 節＋第六批補充第 2 節「大型集團：分部估值併回集團」——實體 AI 分部＝能源事業的車用電池（含供應 Tesla）用自己的 DCF（Tesla 交付讀線 2；IRA 45X 單列並給區間）；
#       Industry 與能源事業的產業與民生電池（含資料中心儲能）用收盤檔有報價、且本專案有同口徑 EPS 的同業前瞻 P/E；Smart Life、HVAC & CC、Electric Works、Connect 純業務同業不在收盤檔，以永續法 EV/NOPAT 倍數替代（寫明）；
#       加淨現金與權益法投資、扣少數股東權益與控股折價。v0.2 起目標價＝整家 DCF 與分部加總各半。
# 本模型適用 docs/plan/高不確定性預估工作原則.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_Panasonic個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
IRB = "https://holdings.panasonic/content/dam/holdings/global/en/corporate/investors/pdf/"
K2Q = "公司 FY2027（本模型 FY2026）第 2 季決算短信英文版（2026-10-30；上半年分部營收與營業利益、通期預測、2026-09-30 財務狀態表、股數、股利）" + IRB + "2026_2q/6752_2026_2q_news_release_e.pdf"
K2N = "公司 FY2027 第 2 季決算說明資料（附註版，2026-10-30；分部通期預測營收與調整後營業利益、能源事業 IRA 金額、北美車用電池出貨 GWh、資料中心（產業與民生）營收）" + IRB + "2026_2q/6752_2026_2q_financial_results_note_e.pdf"
K2S = "公司 FY2027 第 2 季補充資料（2026-10-30；資本支出、折舊、有息負債、租賃負債、現金總額、匯率假設）" + IRB + "2026_2q/6752_2026_2q_supplemental_financial_data_e.pdf"
K4Q = "公司 FY2026（本模型 FY2025）決算短信英文版（2026-05；FY2026 與 FY2025 損益、分部、現金流、2026-03-31 財務狀態表、股利）" + IRB + "2025_full/6752_2025_4q_news_release_e.pdf"
K4P = "公司 FY2025（本模型 FY2024）決算短信英文版（2025-05；FY2025 與 FY2024 損益、FY2024 現金流）" + IRB + "2024_full/6752_2024_4q_news_release_e.pdf"
PNS = "Panasonic 官網：FY2027 第 2 季重點（2026-10-30；通期預測上修、年度股利 70 日圓、AI 基礎設施營收）https://news.panasonic.com/global/stories/19173"
SAS = "stockanalysis.com Panasonic Holdings statistics（資料商；頁面報價日 2026-10-15，價 3,963；5 年 β 0.87；16 位分析師平均目標價 4,973.69）https://stockanalysis.com/quote/tyo/6752/statistics/"
CRS = "美國國會研究處 IF12809《The Section 45X Advanced Manufacturing Production Credit》（2026-10-20 版；電池芯每 kWh 35 美元；2030 年 75%、2031 年 50%、2032 年 25%、2033 年起歸零；P.L. 119-21 未改電池元件時程，另加外國實體限制）https://www.everycrsreport.com/files/2026-10-20_IF12809_05acf96472c224d41401a34fc1832512801ec8bd.html"
TVB = "TradingView TSE:6752 頁面（資料商；頁面日 2026-10-16，價 3,957；1 年 β 1.64；期間與 5 年 β 不同）https://cn.tradingview.com/symbols/TSE-6752/"
MELCO = "三菱電機 FY2027（2027年3月期）第 2 季決算短信（2026-10-30；通期預測調整後營業利益 710,000、淨利 465,000、EPS 227.20 日圓；2026-09-30 現金 956,448、公司債借款與租賃 338,802、非支配 136,378、已發行 2,113,201,551 股、庫藏股 66,321,482 股，百萬日圓）https://www.mitsubishielectric.com/en/pr/2026/pdf/1030_co1-1.pdf"
CL4N = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes4_20261109_20261120.csv）"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
JGB10 = "日本財務省 國債金利情報 10 年：2026-11-02 2.817%（與本專案 Sony、Nabtesco、Fanuc 等日本模型同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
IRE = "Panasonic Energy 統合報告書 2026（公司年度；第 24 頁表 1：車用〔含 IRA〕與產業民生的營收、調整後營業利益，十億日圓；第 18–19 頁：FY3/29 產業民生超過 1 兆日圓、資料中心 950）https://www.panasonic.com/global/energy/sustainability/report/Integrated_report2026_print_en_S2_srategy.pdf"
JPX = "公司 2026 年 3 月期決算短信（日文，2026-05-12，東證）https://www2.jpx.co.jp/disc/67520/140120260512524367.pdf"
L2 = "physical_ai/lines/smart_car/dist/20261202_智慧車單位經濟_v0.2.xlsx"
L6 = "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx"
CLOSES = "physical_ai/data/closes2_20261109_20261120.csv"


# ---------------- 線 2 讀數（計算頁 Tesla 交付；低＝C23:I23、基準＝C56:I56、高＝C89:I89；欄 C–I＝2026–2032） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L2), data_only=True)
    ws = wb["計算"]; out = {}
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == "Tesla 交付":
            out[r] = {2026 + j: ws.cell(r, 3 + j).value for j in range(7)}
    rows = sorted(out)
    assert len(rows) == 3, rows
    w6 = openpyxl.load_workbook(os.path.join(ROOT, L6), data_only=True)
    a14 = w6["說明"]["A14"].value
    assert "電池" in a14, a14
    return {"低": (rows[0], out[rows[0]]), "基準": (rows[1], out[rows[1]]), "高": (rows[2], out[rows[2]])}, a14
LV, L6A14 = line_vals()
LSC = {"A": "高", "B": "基準", "C": "低"}


def fy_w(series, y):
    """3 月決算 FY(t)＝9/12 × CY(t)＋3/12 × CY(t+1)（原則第 10 節第 49 條）；FY2032 以 CY2031→2032 成長率外推 CY2033。"""
    a = series[y]
    b = series[y + 1] if y + 1 in series else series[2032] * (series[2032] / series[2031])
    return 0.75 * a + 0.25 * b


def closes():
    d = {}
    for line in open(os.path.join(ROOT, CLOSES)):
        p = line.strip().split(",")
        if len(p) == 4 and p[2] == "2026-11-20":
            d[p[0]] = float(p[3])
    return d
CL = closes()
for _l in open(os.path.join(ROOT, "physical_ai/data/closes4_20261109_20261120.csv")):
    _p = _l.strip().split(",")
    if len(_p) == 4 and _p[2] == "2026-11-20": CL.setdefault(_p[0], float(_p[3]))

# 最新收盤：每週換價時由 build_with_px.py 提供；只用在同業倍數的敏感度低／高與說明文字。沒有提供時用 11-20 錨點
NOW = dict(CL)
if os.environ.get("WEEKLY_PX_FILE"):
    import csv as _csv
    NOW.update({r["symbol"]: float(r["close"]) for r in _csv.DictReader(open(os.environ["WEEKLY_PX_FILE"], encoding="utf-8"))})

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

# 官方報告分部：(鍵, 英文名, 中文, FY2026 預測營收, FY2026 預測調整後營業利益, FY2025 營收, FY2025 營業利益, FY2024 營收, FY2024 營業利益, 上半年營收, 上半年營業利益, 前一年上半年營收, 前一年上半年營業利益)
SEG = [("sl", "Smart Life", "生活家電", 1335.0, 75.0, 1374.193, -37.342, 1446.136, 41.561, 643.992, 7.279, 656.578, 15.390),
       ("hvac", "HVAC & CC", "空調與冷鏈", 1500.0, 60.0, 1312.419, 23.149, 1322.427, 23.224, 758.496, 30.751, 664.051, 19.258),
       ("ew", "Electric Works", "電材與住宅設備", 1240.0, 118.0, 1160.597, 57.675, 1114.980, 68.507, 583.410, 57.295, 530.954, 27.152),
       ("con", "Connect", "航空、流程自動化與供應鏈軟體", 1510.0, 115.0, 1380.312, 100.096, 1314.208, 76.675, 721.211, 58.082, 629.992, 28.865),
       ("ind", "Industry", "電子元件與 FA", 1380.0, 190.0, 1167.268, 40.457, 1083.607, 43.235, 683.791, 86.918, 573.531, 46.331),
       ("ene", "Energy", "能源（電池）", 1441.0, 200.0, 984.245, 69.795, 873.244, 120.188, 645.933, 96.509, 446.895, 33.083)]
SEGN = {k: f"{e}（{z}）" for k, e, z, *_ in SEG}
SEGZ = {k: z for k, e, z, *_ in SEG}
SEGE = {k: e for k, e, z, *_ in SEG}
PERP = ("sl", "hvac", "ew", "con")

sec("A. FY2026（2027年3月期；公司稱 FY2027）錨點：公司 10 月通期預測（2026-10-30 上修；Interested-party）")
for k, e, z, rv, op, *_ in SEG:
    inp(f"guid_{k}", f"公司預測：FY2026 {e} 營收（報告分部）", "¥B", None, rv, None, "Interested-party", K2N + f"：{e} FY2026 預測營收 {rv:,.0f}", "六分部合計 8,406；官方表列「Other／Eliminations」−6.0，合計 8,400", CO)
for k, e, z, rv, op, *_ in SEG:
    inp(f"guid_op_{k}", f"公司預測：FY2026 {e} 調整後營業利益", "¥B", None, op, None, "Interested-party", K2N + f"：{e} FY2026 預測調整後營業利益 {op:,.0f}", "", CO)
inp("guid_op_oth", "公司預測：FY2026 其他與消去 調整後營業利益", "¥B", None, 22.0, None, "Interested-party", K2N + "：其他與消去 22（六分部合計 758 ＋ 22 ＝ 780）", "", CO)
inp("guid_rev", "公司預測：FY2026 合併營收", "¥B", None, 8400.0, None, "Interested-party", K2Q + "：8,400（7 月 7,800；5 月 7,600；FY2025 實績 8,048.7）", "", CO)
inp("guid_aop", "公司預測：FY2026 調整後營業利益（營收 − 營業成本 − 銷管費）", "¥B", None, 780.0, None, "Interested-party", K2Q + "：780（7 月 650；5 月 600）", "", CO)
inp("guid_op", "公司預測：FY2026 營業利益（IFRS）", "¥B", None, 710.0, None, "Interested-party", K2Q + "：710（7 月 590；5 月 550）", "與調整後營業利益差 −70＝其他收益費用＋權益法損益", CO)
inp("guid_pbt", "公司預測：FY2026 稅前利益", "¥B", None, 720.0, None, "Interested-party", K2Q + "：720（7 月 590）", "", CO)
inp("guid_ni", "公司預測：FY2026 歸屬母公司淨利", "¥B", None, 540.0, None, "Interested-party", K2Q + "：540（7 月 450；基本 EPS 231.26 日圓）", "", CO)
inp("guid_cx", "公司預測：FY2026 資本支出", "¥B", None, 520.0, None, "Interested-party", K2S + "：520（7 月 500；FY2025 實績 629.1）", "", CO)
inp("guid_da", "公司預測：FY2026 折舊攤銷（有形 260＋無形與使用權資產 160）", "¥B", None, "=260+160", None, "Interested-party", K2S + "：有形固定資產折舊 260、無形資產攤銷與使用權資產折舊 160", "FY2025 實績 229.1＋175.3＝404.4", CO)
inp("divd_fy26", "FY2026 每股股利（中間 27＋期末 43；公司預定）", "¥", None, 70.0, None, "Interested-party", K2Q + "：中間 27（2026-11-30 支付）、期末預定 43、年度 70（FY2025 40）", "", CO)
inp("g_anc", "FY2026 實績相對公司預測（營收、營業利益、淨利同比例）", "%", -0.03, 0.0, 0.03, "Assumed", "基準＝公司 10 月預測；上半年營業利益 363.2（年增 120%）", "年度於 2027-03-31 結束；低／高 ±3%")
inp("gm_fy26", "FY2026 毛利率（毛利 ÷ 營收）", "%", 0.30, 0.32, 0.34, "Assumed", "FY2023 29.4%、FY2024 31.1%、FY2025 31.4%（" + K4Q + "；" + K4P + "；Derived）", "只決定營業成本與銷管費的拆分；營業利益由分部加總，不受本列影響")
inp("oth_rev26", "FY2026 Other（其他）營收", "¥B", 700.0, 776.0, 850.0, "Assumed", "上半年 388.0（前一年上半年 674.6；事業出售後縮小）× 2（" + K2Q + "）", "公司未給 Other 通期預測（未找到）；消去以合併預測倒推")
inp("oth_g", "Other（其他）營收年增（FY2027 起每年）", "%/年", -0.05, 0.0, 0.03, "Assumed", "FY2024 1,404.1、FY2025 1,414.6、FY2026 上半年年減 42%", "持平")
inp("eq_fy26", "權益法投資損益（FY2026 起每年；含在營業利益內）", "¥B", 5.0, 10.0, 25.0, "Assumed", "FY2026 上半年約 5.1（年化約 10；獨立核對者讀自決算短信，本模型未另取原文）；FY2023 4.3、FY2024 20.0、FY2025 26.4（" + K4Q + "；" + K4P + "）", "分部估值不計此列（權益法投資以帳面另加，避免重複）")

sec("B. 命題模組：實體 AI 分部＝能源事業的車用電池（北美圓柱電池，主要客戶 Tesla；公司稱「策略客戶」）")
for y in range(2026, 2033):
    for s in SC:
        r_, ser = LV[LSC[s]]
        v = fy_w(ser, y)
        inp(f"tsla_fy{str(y)[2:]}_{s}", f"情境 {s}：Tesla 交付 FY{y}（線 2；{LSC[s]}情境，會計年度加權）", "百萬輛", None, round(v, 6), None, "Derived",
            f"{L2} 計算!C{r_}:I{r_}（Tesla 交付，{LSC[s]}）；FY{y}＝0.75 × CY{y}＋0.25 × CY{y + 1}" + ("（CY2033 以 CY2031→2032 成長率外推）" if y == 2032 else ""),
            "線 2 輸入頁註明「應以 Tesla 個股模型為準」；本模型照取線 2")
inp("gwh_fy26", "北美車用電池出貨 FY2026（公司預測）", "GWh", 42.0, 46.0, 48.0, "Interested-party", K2N + "：FY2026 預測 46 GWh（未變；FY2025 實績 38.7；第 2 季 11.4，年增 16%）", "低／高為 Assumed", CO)
inp("dc_fy26", "能源事業 DC Power Solutions 事業部（資料中心為主）FY2026 營收（公司預測）", "¥B", None, 550.0, None, "Interested-party",
    K2N + "：第 15 頁「Sales for data centers」FY2025 322、FY2026 預測 550（1.7 倍）；註腳「Sales of DC Power Solutions BU (including some non-data-center businesses)」", "只是產業與民生電池中的一個事業部，不是產業與民生全部", CO)
inp("ic_oth", "產業與民生電池中 DC Power Solutions 以外（民生電池、一次電池等）FY2026 營收", "¥B", 273.0, 273.0, 347.0, "Interested-party",
    IRE + "：公司 5 月預測產業民生 823；823 − 550 ＝ 273", "高案 347＝10 月能源營收上修（1,372 → 1,441，＋69）與四捨五入差全歸產業民生（合計 897）；10 月的拆分未找到", CO)
inp("ic_fy26", "能源事業之產業與民生電池（含資料中心儲能）FY2026 營收（＝DC Power Solutions＋其他）", "¥B", None, "=dc_fy26+ic_oth", None, "Derived",
    "dc_fy26＋ic_oth＝823（公司 5 月預測，" + IRE + "）；車用＝能源分部 10 月預測 1,441 − 本列＝618（Derived；公司 5 月預測車用 544）", "敏感度由 ic_oth 帶動")
inp("ic_m26", "產業與民生電池 FY2026 調整後營業利益率", "%", 0.14, 0.16, 0.17, "Interested-party", IRE + "：公司 5 月預測 132.0 ÷ 823.0 ＝ 16.0%；FY2025 實績 83.7 ÷ 544.2 ＝ 15.4%", "車用扣 IRA 前利益＝能源預測 200 − 132 ＝ 68（含 45X 133，扣除後 −65、−10.5%）；低／高為 Assumed", CO)
inp("ira_fy26", "IRA 45X（先進製造生產抵減）計入能源事業調整後營業利益 FY2026（公司預測）", "¥B", None, 133.0, None, "Interested-party",
    K2N + "：FY2026 預測 133（較前次 +14；淨利口徑 166）；第 2 季 33.2。第 26 頁「Half of total tax credit amount recorded in adjusted OP, assuming effective use of credit with customers」：133 已是與客戶分享約半數後的金額", "第 26 頁「IRA tax credit is a non-taxable income」：本模型對此列不課稅（PL、DCF 一致）", CO)
inp("ira_cap", "IRA 45X 實拿比例（相對 FY2026 每 GWh 抵減金額）", "x", 0.6, 1.0, 1.1, "Assumed",
    "法定電池芯 35 美元／kWh（" + CRS + "）；FY2026 公司預測 133 ÷ 46 GWh ＝ 每 GWh 2.89（約 18.7 美元／kWh，以公司 FY2026 匯率 155 換算，Derived）", "133 已是與客戶分享後的金額；低案 0.6：外國實體限制（P.L. 119-21）或分享比例上升；高案 1.1")
for y, ph in ((2026, 1.0), (2027, 1.0), (2028, 1.0), (2029, 0.9375), (2030, 0.6875), (2031, 0.4375), (2032, 0.1875)):
    inp(f"ira_ph_fy{str(y)[2:]}", f"IRA 45X 法定比例 FY{y}（曆年 2030 75%、2031 50%、2032 25%、2033 歸零；會計年度加權）", "%", None, ph, None, "Derived",
        CRS + f"；FY{y}＝0.75 × CY{y} 比例＋0.25 × CY{y + 1} 比例", "法定時程；2033 年起歸零，終值不含 45X")
for s, v, note in (("A", 0.0, "樂觀：維持 Tesla 圓柱電池份額"), ("B", -0.03, "基準：Tesla 自製 4680 與 LG、寧德時代分食，加上堪薩斯部分產線轉資料中心"), ("C", -0.08, "保守：份額明顯流失")):
    inp(f"shr_d_{s}", f"情境 {s}：Panasonic 在 Tesla 電池用量的份額年變動（FY2027 起，複利）", "%/年", (-0.08 if s == "B" else None), v, (0.0 if s == "B" else None), "Assumed", note, "線 2 沒有電池變數；Tesla 每車電池容量與份額本專案未建（自設）")
inp("asp_dec", "車用電池每 GWh 營收年降幅（FY2027 起）", "%/年", 0.0, 0.02, 0.04, "Assumed", "FY2025 每 GWh 約 11.2（434.1 ÷ 38.7）、FY2026 約 13.4（618 ÷ 46）（Derived）；含日本產車用電池與金屬價格轉嫁", "線 6 沒有電池單價（說明!A14：不重複合計不含電池）")
for s, v in (("A", 0.08), ("B", 0.04), ("C", 0.01)):
    inp(f"mtgt_pai_{s}", f"情境 {s}：車用電池扣 IRA 後營業利益率 FY2032（FY2026 起點線性收斂）", "%", (0.01 if s == "B" else None), v, (0.08 if s == "B" else None), "Assumed",
        "FY2026 起點＝(能源預測 200 − 產業與民生 823 × 16% − IRA 133) ÷ 車用營收 618（Derived，約 −10.5%）" if s == "B" else "A／C 以 B ± 設定", "45X 歸零後的自立利益率；終值只用此利益率")
inp("pai_s2c", "車用電池銷售對投入資本比（再投資＝營收增量 ÷ 本比）", "x", 0.7, 1.0, 1.5, "Assumed", "電池廠資本密集；FY2025 集團資本支出 629.1 中能源占比未揭露（未找到）", "營收下降時不釋出資本（電池廠設備難以轉作他用；轉資料中心產線的部分已在產業與民生電池）")
inp("pai_prem", "車用電池折現率加碼（相對集團 WACC）", "pt", 0.0, 0.01, 0.03, "Assumed", "單一客戶集中與政策風險", "")
inp("paix", "車用電池營收水準乘數（FY2027 起，三情境同動；反解與敏感度用）", "x", 0.5, 1.0, 1.5, "Assumed", "基準 1.00", "不是預測，只用於顯示結論對實體 AI 的依賴程度；IRA 同比例變動")

sec("C. 各分部營收年增（FY2027 與 FY2028–FY2032 兩段）")
GTXT = {
    "sln": ("FY2027", "sl", (0.02, 0.0, -0.04), (-0.04, 0.02), "FY2026 預測 −2.9%（1,374.2 → 1,335）；上半年 −1.9%"),
    "sll": ("FY2028–FY2032", "sl", (0.02, 0.0, -0.02), (-0.02, 0.02), "國內家電成熟；FY2025 營業利益 −37.3（結構改革）"),
    "hvacn": ("FY2027", "hvac", (0.07, 0.04, 0.0), (0.0, 0.07), "FY2026 預測 +14.3%；上半年 +14.2%（含資料中心冷卻）"),
    "hvacl": ("FY2028–FY2032", "hvac", (0.05, 0.03, 0.01), (0.01, 0.05), "熱泵與冷鏈；無公司中期數字（未找到）"),
    "ewn": ("FY2027", "ew", (0.05, 0.03, 0.0), (0.0, 0.05), "FY2026 預測 +6.8%；上半年 +9.9%"),
    "ewl": ("FY2028–FY2032", "ew", (0.04, 0.025, 0.0), (0.0, 0.04), "電材與住宅設備；無公司中期數字（未找到）"),
    "conn": ("FY2027", "con", (0.08, 0.05, 0.0), (0.0, 0.08), "FY2026 預測 +9.4%；上半年 +14.5%（航空娛樂系統、Blue Yonder）"),
    "conl": ("FY2028–FY2032", "con", (0.06, 0.04, 0.01), (0.01, 0.06), "無公司中期數字（未找到）"),
    "indn": ("FY2027", "ind", (0.15, 0.08, -0.03), (-0.03, 0.15), "FY2026 預測 +18.2%；上半年 +19.2%（AI 伺服器用電容與多層基板材料，第 2 季 AI 相關營收 1.6 倍）"),
    "indl": ("FY2028–FY2032", "ind", (0.10, 0.06, 0.01), (0.01, 0.10), "公司 AI 基礎設施營收目標 FY3/29 1.6 兆日圓（全集團，" + PNS + "；Interested-party）"),
    "icn": ("FY2027", "ic", (0.32, 0.20, 0.06), (0.06, 0.32), "產業與民生電池：DC Power Solutions FY2026 預測 1.7 倍（550），其他部分大致持平；混合成長低於事業部；堪薩斯資料中心產線 FY3/29 量產；公司目標：產業民生 FY3/29 超過 1 兆日圓（" + IRE + "；Interested-party）"),
    "icl": ("FY2028–FY2032", "ic", (0.13, 0.09, 0.03), (0.03, 0.13), "資料中心需求；無公司分項中期數字（未找到）"),
}
GW = {k: SEGZ[k] for k in SEGZ}; GW["ic"] = "產業與民生電池（含資料中心儲能）"
for f, (yl, who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{GW[who]}營收年增 {yl}", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 2–15pt 設定", "")
inp("elim_r", "消去與調整營收 ÷（六分部＋其他）營收（FY2027 起，負向）", "%", 0.075, 0.085, 0.095, "Derived",
    "FY2024 −905.5 ÷ 9,363.6 ＝ 9.7%、FY2025 −744.9 ÷ 8,793.7 ＝ 8.5%（" + K4Q + "）；FY2026 上半年 −332.3 ÷ 4,424.8 ＝ 7.5%（" + K2Q + "）", "")

sec("D. 損益結構（IFRS；分部調整後營業利益 → 調整後營業利益 → 營業利益）")
MT = {"sl": ((0.07, 0.05, 0.02), (0.02, 0.07), "FY2024 2.9%、FY2025 −2.7%（IFRS 分部營業利益）、FY2026 預測 5.6%（調整後）"),
      "hvac": ((0.08, 0.06, 0.03), (0.03, 0.08), "FY2024 1.8%、FY2025 1.8%、FY2026 預測 4.0%"),
      "ew": ((0.12, 0.10, 0.07), (0.07, 0.12), "FY2024 6.1%、FY2025 5.0%、FY2026 預測 9.5%"),
      "con": ((0.11, 0.09, 0.06), (0.06, 0.11), "FY2024 5.8%、FY2025 7.3%、FY2026 預測 7.6%"),
      "ind": ((0.17, 0.14, 0.09), (0.09, 0.17), "FY2024 4.0%、FY2025 3.5%、FY2026 預測 13.8%（AI 伺服器相關）"),
      "ic": ((0.15, 0.12, 0.07), (0.07, 0.15), "產業與民生電池；FY2025 實績 15.4%、FY2026 公司預測 16.0%")}
for k, (vs, rng, note) in MT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"mtgt_{k}_{s}", f"情境 {s}：{GW[k]} FY2032 調整後營業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed",
            (note + "（分部營業利益 ÷ 分部營收，Derived；" + K4Q + "；" + K2N + "）") if s == "B" else "A／C 以歷史區間上下緣設定", "")
inp("oth_op", "其他與消去 調整後營業利益（FY2027 起每年）", "¥B", 0.0, 20.0, 40.0, "Assumed", "FY2026 預測 22（" + K2N + "）；FY2025 IFRS 口徑 其他 50.9、消去 −68.3", "")
inp("nonrec", "其他收益費用淨額（不含權益法；FY2027 起每年；營業利益 − 調整後營業利益 − 權益法損益）", "¥B", -100.0, -70.0, -20.0, "Assumed",
    "FY2023 −33.3、FY2024 −60.7、FY2025 −237.5（結構改革）；FY2026 預測隱含 −80（710 − 780 − 權益法 10，Derived）；基準取四年中位數 −70.3，四捨五入為 −70", "Panasonic 每年都有結構改革與減損費用；修正前 −50 比四年中的三年樂觀")
inp("madj", "FY2027 起各分部營業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed", "合併調整後營業利益率 FY2023 4.6%、FY2024 5.5%、FY2025 5.6%、FY2026 預測 9.3%", "基準 0；±1pt；不含車用電池")
inp("gm_fc", "毛利率（FY2027 起；只決定拆分）", "%", 0.30, 0.32, 0.34, "Assumed", "同 FY2026", "營業利益由分部加總，不受本列影響")
inp("nonop", "業外：金融收益與費用淨額（FY2027 起；稅前利益 − 營業利益）", "¥B", -10.0, 10.0, 30.0, "Assumed",
    "FY2023 +64.3、FY2024 +59.8、FY2025 +26.7（金融收益 − 金融費用，" + K4Q + "）；FY2026 預測 +10（720 − 710）", "")
inp("tax_w", "有效稅率（扣除免稅 IRA 45X 後；FY2027 起；NOPAT 亦用）", "%", 0.25, "=(720-540-20)/(720-133)", 0.30, "Derived", "FY2026 公司預測隱含：所得稅 (720 − 540 − 20) ÷ (稅前 720 − IRA 133) ＝ 27.3%；含 IRA 的帳面有效稅率 22.2%", "FY2024 21.0%、FY2025 20.6%（含 IRA）；日本法定實效約 30.6%。IRA 45X 不課稅，只對非 IRA 利益套用本稅率")
inp("nci_fc", "非支配股東損益（FY2026 起每年）", "¥B", 15.0, 20.0, 25.0, "Assumed", "FY2023 21.4、FY2024 18.2、FY2025 19.4（" + K4Q + "；" + K4P + "）", "公司未給預測")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.045, 0.05, 0.055, "Derived", "FY2025 404.4 ÷ 8,048.7 ＝ 5.0%；FY2026 預測 420 ÷ 8,400 ＝ 5.0%（" + K2S + "）", "含無形資產攤銷與使用權資產折舊；對應的投資另列 fc_int、fc_rou")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.045, 0.055, 0.07, "Assumed", "FY2023 547.5（6.4%）、FY2024 772.3（9.1%）、FY2025 623.0（7.7%）（購置不動產廠房設備，Verified）；FY2026 預測 520（6.2%）", "堪薩斯廠完工後下降")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2026 起）", "x", 0.05, 0.15, 0.25, "Assumed", "營運資金逐年明細未建（未找到）", "")
inp("pay_r", "配息率（FY2027 起；股利＝MAX(前一年股利, 配息率 × 歸屬母公司淨利)）", "%", 0.25, 0.30, 0.35, "Assumed", "FY2026 預定 70 ÷ 公司預測 EPS 231.26 ＝ 30%（Derived）", "只進收支關卡，不進估值；庫藏股買回未建模")

sec("F. 估值輸入（評價日 2026-09-30＝最近一季財務狀態表日；目標時點＝股價日＋12 個月）")
inp("px", "股價（2026-11-20 收盤）", "¥", None, CL["6752.T"], None, "Verified", YCL + f"：6752.T 2026-11-20 收盤 {CL['6752.T']:,.0f}",
    "未還原股利。2026-11-16 至 11-20 全球 AI 與半導體股大跌（日經 225 當週約 −7.7%），屬實；11-20 單日 −10.9%（3,015 → 2,687）；資料商頁面 2026-10-15 報價 3,963")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日流通股數（2026-09-30：已發行 − 庫藏股）", "百萬股", None, "=2454.737697-119.636583", None, "Verified", K2Q + "：已發行 2,454,737,697 股、庫藏股 119,636,583 股",
    "第二條路徑：上半年平均流通股數 2,334.86 百萬股；稀釋 EPS 118.60 與基本 118.62 幾乎相同（稀釋 < 0.1%），故不另加 RSU")
inp("bv_v", "歸屬母公司權益（2026-09-30）", "¥B", None, 5366.823, None, "Verified", K2Q + "：5,366,823 百萬日圓", "只用於現價 ÷ 每股淨資產對照")
inp("cash_v", "現金及約當現金（2026-09-30）", "¥B", None, 761.453, None, "Verified", K2Q + "：761,453 百萬日圓", "財報未單列受限現金或質押存款（決算短信與補充資料皆未列）")
inp("tdep_v", "三個月以上定存（2026-09-30；現金總額 − 現金及約當現金）", "¥B", 0.0, "=848.0-761.453", None, "Derived", K2S + "：現金總額 848.0；" + K2Q + "：現金及約當現金 761.5",
    "原始到期日超過 90 天的定存屬短期投資，計入（DCF 標準規格第 3a 節）；敏感度低案＝0（不計）")
inp("debt_v", "有息借款（短期含一年內到期＋長期；2026-09-30）", "¥B", None, "=199.578+1147.823", None, "Verified", K2Q + "：短期 199,578、長期 1,147,823（百萬日圓）",
    "第二條路徑：補充資料有息負債 1,591.4 ＝ 借款 1,347.4 ＋ 租賃負債 244.0（已調和，" + K2S + "）；面額未單列，用帳面值")
inp("lease_v", "租賃負債（流動＋非流動；2026-09-30）", "¥B", None, "=58.813+185.223", None, "Verified", K2Q + "：流動 58,813、非流動 185,223（百萬日圓）", "WACC 的負債只算有息借款與融資租賃（第五批補充第 4 節）；本模型租賃全額列入")
inp("inv_v", "權益法投資（帳面；2026-09-30）", "¥B", 125.0, 523.731, 728.231, "Verified", K2Q + "：523,731 百萬日圓（2026-03-31 為 567,487）",
    "組成未逐項查核（未找到持股明細）；收盤檔內沒有對應上市標的。帳面約為年化權益法損益（約 10）的 50 倍：低案 125＝年化 10 ÷ ke 約 8%（盈餘資本化，Derived）；高案＝帳面＋非流動其他金融資產 204.5（可能含 FVOCI 權益工具，組成未找到，基準不計）")
inp("mi_v", "非支配股東權益（帳面；2026-09-30）", "¥B", None, 161.336, None, "Verified", K2Q + "：161,336 百萬日圓", "以帳面值扣除（第五批補充第 4 節）；財報未列可贖回非支配權益（夾層權益）")
inp("stub_k", "Stub 期（2026-10 至 2027-03）自由現金流占 FY2026 FCFF 的比例", "x", 0.35, 0.5, 0.65, "Derived", "六個月 ÷ 十二個月；下期現金流季節性未建模", "用於整家 DCF 與淨現金推算")
inp("rf", "無風險利率（日本 10 年期國債）", "%", None, 0.02817, None, "Verified", JGB10, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "日本國家風險溢酬", "%", None, 0.0091, None, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：日本 0.91%（與本專案日本個股同值）", "")
JPB = (("nidec", 1.1005), ("fanuc", 0.9799), ("khi", 0.9464), ("denso", 0.991625), ("sony", 0.8794))
BETA_B = statistics.median([0.67 * 0.87 + 0.33, statistics.median(v for _c, v in JPB)])
BETA_HI = 0.67 * 1.64 + 0.33
inp("beta", "β（兩個來源的 Blume 調整後中位數：Panasonic 自身 5 年 β；日本同業模型 β 中位數）", "x", round(BETA_B - 0.3, 6),
    "=MEDIAN(0.67*0.87+0.33,MEDIAN(" + ",".join(str(v) for _c, v in JPB) + "))", round(BETA_HI, 6), "Derived",
    SAS + "：Panasonic 5 年 β 0.87（Blume 0.913）；第二來源（Analogy）：本專案日本同業模型 In 頁 β（皆已 Blume 調整）中位數 " + f"{statistics.median(v for _c, v in JPB):.4f}" + "（" + "、".join(f"{c} {v}" for c, v in JPB) + "；physical_ai/<公司>/dist 成品具名儲存格 beta）",
    "docs/plan/自算產業β_20261105.md 沒有電機或電子零組件組（只有 JP 電子材料／載板、JP 半導體設備等，不適用），依核對指示改用日本同業模型 β 中位數；兩來源依 DCF 標準規格第 2 節取中位數（兩個值即平均）。低案 −0.3（Assumed）；高案＝" + TVB + " 的 Blume 值 1.429")
inp("kd", "稅前負債成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt（未查核 Panasonic 公司債利率）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC（整家 DCF 與車用電池 DCF）", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt；另有 WACC＝9% 案）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴", "")
inp("dps_tgt", "評價日到目標時點之每股股利（最近一次已發放的年度股利：FY2025 中間 20＋期末 20）", "¥", None, 40.0, None, "Verified", K4Q + "：FY2025（2026年3月期）年度 40 日圓", "DCF 標準規格第 3a 節：用最近一次已發放年度股利；用於整家 DCF 與淨現金推算")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "2026-09-30 → 目標價時點", "")
inp("hold_disc", "控股折價（套用於分部價值合計）", "%", 0.0, 0.10, 0.30, "Assumed", "沒有找到可引用的折價統計；基準 10% 為假設，區間 0–30%（高端涵蓋 Val 頁的現價隱含折價；約 17% 評等就翻回中立）", "Panasonic 為控股公司架構（2022 起），事業公司全資持有")
inp("rel_k", "相對倍數調整係數（套用於同業倍數）", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 Panasonic 各分部對同業的同期歷史倍數；第五批補充第 4 節統一口徑）", "第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 分部倍數：Industry＝FA 同業 EV/NOPAT；產業與民生電池＝電池同業 EV/NOPAT（最新收盤的企業價值 ÷ 該同業本專案模型情境 B FY2027 NOPAT）；Electric Works、Connect＝電機與資訊服務同業；Smart Life、HVAC & CC＝永續法 EV/NOPAT（缺同口徑的同業倍數）")
# 同業 EV/NOPAT（FY2027 情境 B）：EV＝2026-11-20 收盤 × 股數 − 現金與非營業投資 ＋ 有息負債 ＋ 租賃 ＋ 非控制權益；NOPAT＝情境 B 營業利益 ×(1 − 該模型稅率)。各項取自該同業模型成品的具名儲存格與 README
PEERS_IND = [("evx_nidec", "Nidec 6594.T（馬達）", f"({CL['6594.T']}*1146.307/1000-778.181+1028.631)/(223.2285*(1-0.30))",
              "physical_ai/nidec v0.3 成品（2026-09-30 資產負債表）：sh_v 1,146.307 百萬股、cash_v 778.181、debt_v 1,028.631（十億日圓）；PL 頁營業利益「FY2028」223.23（該模型 FY2028＝2028年3月期，與本模型 FY2027 同期）；tax_w 30%"),
             ("evx_keyence", "Keyence 6861.T（FA 感測）", f"({CL['6861.T']}*1212.6246/1000-1502.125-1691.841)/(916.1*(1-0.30))",
              "physical_ai/keyence 成品：sh_v 1,212.62 百萬股（分割後）、cash_v 1,502.1、投資有價證券 inv_v 1,691.8、無有息負債；README FY2027 營業利益 916.1；tax_r 30%"),
             ("evx_smc", "SMC 6273.T（FA 氣動元件）", f"({CL['6273.T']}*61.5657/1000-689.169-46.678-76.636+0.242)/(317.595*(1-0.28))",
              "physical_ai/smc v0.2 成品：sh_v 61.5657 百萬股、cash_v 689.2、sec_v 46.7、inv_v 76.6、mi_v 0.24、無有息負債；PL 頁 FY2027 營業利益 317.595；tax_w 28%")]
PEERS_BAT = [("evx_catl", "寧德時代 300750.SZ（電池）", f"({CL['300750.SZ']}*4587.9858/1000-333.3976-62.8+185.8612+4.0649-84.6653+36.3358)/(85.79*(1-0.15))",
              "physical_ai/catl v0.2 成品：sh_v 4,588 百萬股、cash_v 333.4、交易性金融資產 62.8（README）、debt_v 185.9、lease_v 4.1、inv_v 84.7、nci_v 36.3（十億人民幣）；PL 頁情境 B FY2027 核心營業利益 85.79（v0.1 為 101.8；第三季單位毛利與價格下修）；tax_w 15%（12 月決算）"),
             ("evx_sdi", "Samsung SDI 006400.KS（電池）", f"({CL['006400.KS']}*78.69/1000-2357.3+8521.4+172.075-7281.01+2537.387)/(1963.6*(1-0.22))",
              "physical_ai/samsung_sdi 成品：sh_v 78.69 百萬股、cash_v 2,357.3、debt_v 8,521.4、lease_v 172.1、三星顯示持股 sdc_val 7,281.0（市值 × 80%）、nci_v 2,537.4（十億韓元）；README FY2027 營業利益 1,963.6；tax_w 22%（12 月決算）"),
             ("evx_lges", "LG Energy Solution 373220.KS（電池）", f"({CL['373220.KS']}*234/1000-4262.756+23052.929+2542.839+7121.054)/(3787.9*(1-0.22))",
              "physical_ai/lges v0.1.1 成品：sh_v 234 百萬股、cash_v 4,262.8、debt_v 23,052.9、lease_v 2,542.8、nci_v 7,121.1（十億韓元）；README FY2027 營業利益 3,787.9；tax_w 22%（12 月決算；獲利低基期）")]
for grp in (PEERS_IND, PEERS_BAT):
    for k, lab, f, src in grp:
        inp(k, f"同業 EV/NOPAT（FY2027 情境 B）：{lab}", "x", None, "=" + f, None, "Derived", f"分子 2026-11-20 收盤（{YCL}）× 股數，扣現金與非營業投資、加有息負債、租賃與非控制權益；{src}",
            "股權價值以外的口徑一致：分部價值＝NOPAT × EV/NOPAT，淨負債在集團層級另扣（核對修正：原用 P/E 與 EV 口徑不一致）；同業 EPS／利益為法定財報口徑、非 Non-GAAP", OWN)
def _now(f):
    """公式裡的 11-20 錨點收盤換成最新收盤（只供敏感度低／高；In 頁的值由換價掛鉤改寫）。"""
    for s_ in ("6594.T", "6861.T", "6273.T", "300750.SZ", "006400.KS", "373220.KS"): f = f.replace(f"({CL[s_]}*", f"({NOW[s_]}*")
    return f
PEV_I = sorted(eval(_now(f)) for _k, _l, f, _s in PEERS_IND); PEV_B = sorted(eval(_now(f)) for _k, _l, f, _s in PEERS_BAT)
PE_MED_I = statistics.median(PEV_I); PE_MED_B = statistics.median(PEV_B)
inp("evx_med_ind", "FA 同業 EV/NOPAT 中位數（3 家；Industry 情境 B 用）", "x", round(min(PEV_I), 4), "=MEDIAN(" + ",".join(k for k, *_ in PEERS_IND) + ")", round(max(PEV_I), 4), "Derived",
    "3 家中位數；Panasonic Industry 以電容、繼電器、電子材料與 FA 馬達為主，同業只有 FA 類（電子零組件同業 Murata、TDK、Omron 收盤檔無報價：報價日未取得）",
    "低＝同業最低；高＝同業最高。未納入：Yaskawa 6506.T（收盤檔有報價，但本專案模型 README 無同口徑利益）")
inp("evx_q1_ind", "FA 同業 EV/NOPAT 第一四分位（Industry 情境 C 用）", "x", None, "=QUARTILE({PEER_IND},1)", None, "Derived", "三情境用倍數區間的低、中、高（第五批補充第 2 節）", "")
inp("evx_q3_ind", "FA 同業 EV/NOPAT 第三四分位（Industry 情境 A 用）", "x", None, "=QUARTILE({PEER_IND},3)", None, "Derived", "同上", "")
inp("evx_med_bat", "電池同業 EV/NOPAT 中位數（3 家；產業與民生電池情境 B 用）", "x", round(min(PEV_B), 4), "=MEDIAN(" + ",".join(k for k, *_ in PEERS_BAT) + ")", round(max(PEV_B), 4), "Derived",
    "3 家中位數；三家都以電動車電池為主、儲能為成長項，與 Panasonic 產業與民生電池（資料中心備援）業務組合不同", "LG Energy Solution 為低基期高倍數；年度為 2027 曆年（與本模型 FY2027 差一季）")
inp("evx_q1_bat", "電池同業 EV/NOPAT 第一四分位（情境 C 用）", "x", None, "=QUARTILE({PEER_BAT},1)", None, "Derived", "同上", "")
inp("evx_q3_bat", "電池同業 EV/NOPAT 第三四分位（情境 A 用）", "x", None, "=QUARTILE({PEER_BAT},3)", None, "Derived", "同上", "")
inp("px_melco", "對照：三菱電機 6503.T EV/NOPAT（FY2026＝2027年3月期公司預測；v0.2 起納入電機同業）", "x", None,
    f"=({CL['6503.T']}*(2113.201551-66.321482)/1000-956.448+338.802+136.378)/(710*(1-0.28))", None, "Derived",
    f"{CL4N}：6503.T 收盤 {CL['6503.T']:,.0f}；" + MELCO + "；稅率 28%（Assumed）",
    f"同口徑 P/E＝{NOW['6503.T']:,.0f}（最新收盤）÷ 227.20＝{NOW['6503.T']/227.20:.1f} 倍（公司預測 EPS，Interested-party；比本模型 FY2027 早一年）；權益法投資未扣。日立 6501.T 收盤 {CL['6501.T']:,.0f}（{CL4N}）：同口徑利益未取得，只列報價", CO)
inp("px_midea", "對照：美的集團 000333.SZ 前瞻 P/E（家電同業；單一同業，不進模型）", "x", None, f"={CL['000333.SZ']}/6.04", None, "Derived",
    f"2026-11-20 收盤 {CL['000333.SZ']:.2f} ÷ physical_ai/midea/README.md 情境 B FY2027 EPS 6.04 元", "只作 Smart Life、HVAC & CC 永續法倍數的對照", OWN)
PG = {"sl": ((0.01, 0.005, 0.0), 0.08, (0.06, 0.12), "國內家電成熟、利益率低"),
      "hvac": ((0.025, 0.02, 0.01), 0.10, (0.08, 0.15), "熱泵與資料中心冷卻"),
      "ew": ((0.02, 0.015, 0.005), 0.12, (0.08, 0.18), "電材與住宅設備，國內市占高"),
      "con": ((0.03, 0.025, 0.015), 0.12, (0.08, 0.18), "航空娛樂系統、供應鏈軟體（Blue Yonder）")}
for k, (gs, rn, rr, note) in PG.items():
    for s, v in zip(SC, gs):
        inp(f"pg_{k}_{s}", f"情境 {s}：{SEGZ[k]}永續成長率（永續法 EV/NOPAT 用）", "%", (gs[2] if s == "B" else None), v, (gs[0] if s == "B" else None), "Assumed",
            f"缺同口徑的同業倍數，以永續法 EV/NOPAT＝(1 − g ÷ RONIC) ÷ (WACC − g) 代替同業倍數；{note}", "三情境＝倍數區間的高、中、低")
    inp(f"ronic_{k}", f"{SEGZ[k]}新投資報酬率（RONIC；永續法 EV/NOPAT 用）", "%", rr[0], rn, rr[1], "Assumed", f"{note}；未查核分部投入資本", "")
inp("prem_sl", "Smart Life 永續法折現率加碼（相對集團 WACC）", "pt", 0.0, 0.02, 0.03, "Assumed", "FY2025 營業虧損 −37.3、FY2026 預測利益率 5.6%，盈餘波動高於集團；無加碼時零成長倍數＝1 ÷ WACC 約 14 倍，高於核對者判斷", "對照：三菱電機 EV/NOPAT 約 16 倍、美的 P/E 15.7 倍，但兩者利益率與成長高於 Smart Life")
inp("prem_hvac", "HVAC & CC 永續法折現率加碼（相對集團 WACC）", "pt", 0.0, 0.01, 0.02, "Assumed", "FY2024–25 利益率 1.8%，FY2026 預測 4.0%", "")
inp("pe_self", "Panasonic 現行前瞻 P/E（現價 ÷ FY2026 公司預測淨利 ÷ 評價日股數）", "x", None, "=px/(guid_ni/sh_v*1000)", None, "Derived", "資料商 2026-10-15 頁面前瞻 P/E 19.17（價 3,963；" + SAS + "）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（17 位；11 月 27 日頁面，第 2 季決算後）", "¥", None, 4968.18, None, "Interested-party", "MarketScreener Panasonic 共識頁（資料截至 2026-11-27；17 位分析師）https://www.marketscreener.com/quote/stock/PANASONIC-HOLDINGS-CORPOR-6492473/consensus/：平均目標價 4,968.18", "只作對照，不進模型；先前用的是決算前 4,973.69（16 位）", SELL)
# v0.2（12 月 25 日）共用估值列：與另一檔日本多角化模型同一套處理
inp("f12_w", "目標時點往後 12 個月中，落在 FY2027 的比例（其餘為 FY2028）", "x", None, "=(DATE(2028,3,31)-tp_date)/365", None, "Derived", "個股模型原則第 26 條：目標價看 12 個月後，倍數應乘當時的未來 12 個月利益；3 月決算＝FY2027 尾段＋FY2028", "設 1＝修正前口徑（只用 FY2027）")
inp("roll_k", "分部加總的淨現金推到目標時點的比例", "x", 0.0, 1.0, 1.0, "Derived", "1＝加計評價日到目標時點的自由現金流、扣股利（整家 DCF 本來就有算）；0＝修正前口徑（停在 2026-09-30）", "期間利息略過；實體 AI 部分自己的自由現金流已在它的 DCF 內，扣除以免重複")
inp("w_dcf", "整家 DCF 在目標價中的權重（其餘為分部加總）", "x", 0.0, 0.5, 1.0, "Assumed", "個股模型原則第 4 節預設兩法各半；低＝只用分部加總，高＝只用整家 DCF", "修正前＝0（只用分部加總，而其中多數分部是永續法，等於只有一種方法）")
# 電機與資訊服務同業（Electric Works、Connect 用；倍數分母＝2028 年 3 月期或 2027 年 NOPAT）
EP = [("evw_abb", "ABB ABBN.SW（電氣化與自動化）", "=(65.339996/0.8441*1.814-2.335)/6.417", "ABBN.SW 2026-11-20 收盤 65.34 瑞郎 ÷ 同日匯率 0.8441（CHF=X）× 18.14 億股 − 淨現金與投資 2.3，÷ 情境 B 2027 年 NOPAT 6.417（十億美元；abb/dist/20261221_ABB個股模型_v0.1.5.xlsx）", "股價與瑞郎匯率都接每週換價"),
      ("evw_mel", "三菱電機 6503.T（電機）", "=px_melco*529/646", "上方對照列（2027 年 3 月期公司預測口徑）× 賣方共識淨利 529 ÷ 646（2027、2028 年 3 月期，十億日圓），換成 2028 年 3 月期；MarketScreener 2026-11-27 頁面 https://uk.marketscreener.com/quote/stock/MITSUBISHI-ELECTRIC-CORPO-6491287/", "假設稅後營業利益與淨利同幅成長；4 家最低"),
      ("evw_fuj", "富士通（資訊服務）", "=(3332*1726.618/1000-413.389+126.537-0.8*(87.949+164.88)+19.84)/277.52", "6702.T 2026-11-20 收盤 3332 × 17.27 億股 − 現金 413.4 ＋ 債務與租賃 126.5 − 非營運投資八成 202.3 ＋ 非控制權益 19.8，÷ 情境 B 2028 年 3 月期 NOPAT 277.5（十億日圓；software_ai/fujitsu/dist/20261203_Fujitsu個股模型_v0.3.xlsx、software_ai/data/px/closes_20261223.csv）", "股價自 2026-12-26 起接每週換價"),
      ("evw_nec", "NEC（資訊服務）", "=(4225*1326.344/1000+229.7)/349.145", "6701.T 2026-11-20 收盤 4225 × 13.26 億股＋淨負債 229.7，÷ 情境 B 2028 年 3 月期 NOPAT 349.1（十億日圓；software_ai/nec/dist/20261203_NEC個股模型_v0.2.xlsx）", "同上")]
for k, lab, f, s1, s2 in EP: inp(k, f"電機與資訊服務同業 EV/NOPAT：{lab}", "x", None, f, None, "Derived", s1, s2, OWN)
MEL0 = (NOW['6503.T']*(2113.201551-66.321482)/1000-956.448+338.802+136.378)/(710*(1-0.28))
EPV = sorted(eval(f[1:].replace("3332*1726.618", f"{NOW.get('6702.T', 3332)}*1726.618").replace("4225*1326.344", f"{NOW.get('6701.T', 4225)}*1326.344").replace("px_melco", "MEL0").replace("65.339996/0.8441", f"{NOW.get('ABBN.SW', 65.339996)}/{NOW.get('CHF=X', 0.8441)}")) for _k, _l, f, *_ in EP); EP_MED = statistics.median(EPV)
inp("evw_med", "電機與資訊服務同業 EV/NOPAT 中位數（4 家；Electric Works 與 Connect 情境 B 用）", "x", round(min(EPV), 4), "=MEDIAN(evw_abb,evw_mel,evw_fuj,evw_nec)", round(max(EPV), 4), "Derived", "4 家中位數；Electric Works 對 ABB、三菱電機，Connect 對富士通、NEC；兩邊各只有兩家，合併取中位數", "日立沒有取得同口徑利益，未納入；低＝最低、高＝最高")
inp("evw_q1", "電機與資訊服務同業 EV/NOPAT 第一四分位（情境 C 用）", "x", None, "=QUARTILE({EP_RNG},1)", None, "Derived", "4 家第一四分位", "")
inp("evw_q3", "電機與資訊服務同業 EV/NOPAT 第三四分位（情境 A 用）", "x", None, "=QUARTILE({EP_RNG},3)", None, "Derived", "4 家第三四分位", "")
inp("w_peer", "Electric Works 與 Connect 採市場同業倍數的權重（其餘為永續法）", "x", 0.0, 1.0, 1.0, "Assumed", "有兩家以上真正同業的分部用市場倍數；Smart Life、HVAC & CC 保留永續法（美的集團本益比可對照）", "0＝修正前口徑")

sec("H. 能源事業拆分實績與現金流口徑（12 月 25 日新增；放最尾，不動前面的列位）")
inp("ic_fy25", "產業與民生電池 FY2025 營收（實績）", "¥B", None, 544.2, None, "Verified", IRE + "：公司 FY2026（本模型 FY2025）Industrial and Consumer 544.2", "公司自行揭露，未經審計單列")
inp("pai_fy25", "車用電池 FY2025 營收（實績）", "¥B", None, 434.1, None, "Verified", IRE + "：In-vehicle（incl. IRA）434.1", "與能源分部 984.2 的差 5.9 為分部內消去與其他")
inp("ico_fy25", "產業與民生電池 FY2025 調整後營業利益（實績）", "¥B", None, 83.7, None, "Verified", IRE + "：83.7（15.4%）", "只作對照")
inp("paio_fy25", "車用電池 FY2025 調整後營業利益（含 IRA；實績）", "¥B", None, -11.9, None, "Verified", IRE + "：−11.9（含 IRA）", "只作對照")
inp("fc_int", "無形資產投資 ÷ 營收（FY2026 起）", "%", 0.005, 0.012, 0.019, "Assumed", "加回的折舊攤銷含無形資產攤銷，投資也要扣：無形與使用權折舊 160 − 一年內到期租賃 58.8 ≈ 101，約營收 1.2%", "取得無形資產的實績未找到：決算短信（" + JPX + "）只列有形資產取得、無形併在其他；有價證券報告書讀得到的部分不含附註。商譽與無形資產 FY2025 由 2,003.5 增為 2,057.0，投資不低於攤銷")
inp("fc_rou", "新增租賃（使用權資產）÷ 營收（FY2026 起）", "%", 0.0, 0.007, 0.010, "Derived", "一年內到期租賃負債 58.8 ÷ FY2026 預測營收 8,400 ＝ 0.7%", "租賃負債已全額自淨現金扣除、使用權折舊又加回，新簽的租賃要當投資扣，兩邊才一致；低案 0＝修正前口徑")


def nu(t):
    """含「未找到」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"tsla_fy{str(y)[2:]}", f"Tesla 交付 FY{y}（線 2；A＝高、B＝基準、C＝低；百萬輛）") for y in range(2026, 2033)] +
       [("shr_d", "Panasonic 在 Tesla 電池份額年變動（自設）"), ("mtgt_pai", "車用電池扣 IRA 後營業利益率 FY2032")] +
       [(f, f"{GW[who]}營收年增 {yl}") for f, (yl, who, _v, _r, _n) in GTXT.items()] +
       [(f"mtgt_{k}", f"{GW[k]} FY2032 調整後營業利益率") for k in MT] +
       [(f"pg_{k}", f"{SEGZ[k]}永續成長率") for k in PG])


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額 ¥B、股數百萬股、EPS 與股價日圓"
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
            if isinstance(v, str) and "{PEER_IND}" in v: v = v.replace("{PEER_IND}", f"In!$E${KR['evx_nidec']}:$E${KR['evx_smc']}")
            if isinstance(v, str) and "{EP_RNG}" in v: v = v.replace("{EP_RNG}", f"In!$E${KR['evw_abb']}:$E${KR['evw_nec']}")
            if isinstance(v, str) and "{PEER_BAT}" in v: v = v.replace("{PEER_BAT}", f"In!$E${KR['evx_catl']}:$E${KR['evx_lges']}")
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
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
    H["A1"] = "Hist — 歷史財務（年度；¥B；3 月期，IFRS）。FY2023＝2024年3月期、FY2024＝2025年3月期、FY2025＝2026年3月期（公司稱 FY2024／FY2025／FY2026）。藍字為公司決算短信原始數字；分部為 2026-01 組織調整後的重編口徑（FY2023 的新口徑分部未找到）"
    hdr(H, 2, ["項目", "FY2023（2024年3月期）", "FY2024（2025年3月期）", "FY2025（2026年3月期）", "標記", "來源"])
    NA = "未找到"
    HR = [("h_rev", "營收", 8496.420, 8458.185, 8048.722, "Verified", K4P + "（FY2023、FY2024）；" + K4Q + "（FY2025）"),
          ("h_gp", "毛利", 2494.355, 2628.616, 2526.868, "Verified", "同上"),
          ("h_cogs", "營業成本", 6002.065, 5829.569, 5521.854, "Verified", "同上"),
          ("h_sga", "銷售及一般管理費用", 2104.356, 2161.393, 2079.425, "Verified", "同上"),
          ("h_eq", "權益法投資損益", 4.295, 19.956, 26.444, "Verified", "同上"),
          ("h_oie", "其他收益（費用）淨額", -33.332, -60.689, -237.480, "Verified", "同上"),
          ("h_op", "營業利益", 360.962, 426.490, 236.407, "Verified", "同上"),
          ("h_pbt", "稅前利益", 425.239, 486.289, 263.109, "Verified", "同上"),
          ("h_tax", "所得稅費用（FY2023 為稅務利益，以負值表示）", -40.204, 101.893, 54.134, "Verified", "同上"),
          ("h_ni", "歸屬母公司淨利", 443.994, 366.205, 189.540, "Verified", "同上"),
          ("h_nci", "非支配股東損益", 21.449, 18.191, 19.435, "Verified", "同上"),
          ("h_eps", "稀釋 EPS（日圓）", 190.15, 156.83, 81.17, "Verified", "同上"),
          ("h_da", "折舊攤銷（有形折舊＋無形與使用權資產）", NA, 405.729, "=229.1+175.3", "Derived", K2S + "：FY2025 有形 229.1、無形與使用權 175.3；FY2024 405.729：" + JPX + "；FY2023 未找到"),
          ("h_cx", "資本支出（購置不動產廠房設備，現金流量表）", 547.470, 772.332, 622.955, "Verified", K4P + "；" + K4Q),
          ("h_ocf", "營業活動現金流", 866.898, 796.083, 624.289, "Verified", K4P + "；" + K4Q)] + \
         [(f"h_seg_{k}", f"{e} 營收", NA, r24, r25, "Verified", K4Q) for k, e, z, _g, _o, r25, o25, r24, o24, *_ in SEG] + \
         [("h_seg_auto", "Automotive 營收（FY2024 底出售，FY2025 起不再是報告分部）", NA, 804.970, 0.0, "Verified", K4Q),
          ("h_seg_oth", "Other（其他）營收", NA, 1404.072, 1414.633, "Verified", K4Q),
          ("h_seg_corp", "消去與調整 營收", NA, -905.459, -744.945, "Verified", K4Q)] + \
         [(f"h_op_{k}", f"{e} 營業利益", NA, o24, o25, "Verified", K4Q) for k, e, z, _g, _o, r25, o25, r24, o24, *_ in SEG] + \
         [("h_op_auto", "Automotive 營業利益", NA, 30.115, 0.0, "Verified", K4Q),
          ("h_op_oth", "Other（其他）營業利益", NA, 77.721, 50.857, "Verified", K4Q),
          ("h_op_corp", "消去與調整 營業利益", NA, -54.736, -68.280, "Verified", K4Q)]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hr = 3 + len(HR)
    H.cell(hr, 1, "檢查：分部合計 − 營收（FY2024、FY2025；應為 0）")
    for j, L in enumerate("CD"):
        H.cell(hr, 3 + j, f"=ROUND(" + "+".join(f"{L}{18 + t}" for t in range(9)) + f"-{L}3,6)")
    H.cell(hr, 5, "Derived")
    H.cell(hr + 1, 1, "檢查：分部營業利益合計 − 營業利益（FY2024、FY2025；應為 0）")
    for j, L in enumerate("CD"):
        H.cell(hr + 1, 3 + j, f"=ROUND(" + "+".join(f"{L}{27 + t}" for t in range(9)) + f"-{L}9,6)")
    H.cell(hr + 1, 5, "Derived")
    assert H["A18"].value.startswith("Smart Life") and H["A27"].value.startswith("Smart Life") and H["A26"].value.startswith("消去") and H["A35"].value.startswith("消去"), (H["A18"].value, H["A27"].value)
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方分部：實績與公司預測） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（六個加其他）：FY2025 實績（IFRS 分部營業利益）、上半年 FY2025 與 FY2026、FY2026 公司 10 月預測（營業利益欄為調整後營業利益）（¥B；公司決算短信與說明資料）。能源事業內車用與產業民生的 FY2025 實績與 5 月預測取自 Panasonic Energy 統合報告書"
    hdr(Q, 2, ["項目", "FY2025 實績", "上半年 FY2025", "上半年 FY2026", "FY2026 公司預測（10 月）", "標記", "來源", "來源誘因"])
    QD = [(f"{SEGN[k]} 營收", r25, h0, h1, rv) for k, e, z, rv, op, r25, o25, r24, o24, h1, o1, h0, o0 in SEG] + \
         [("Other（其他）營收", 1414.633, 674.591, 387.967, "未揭露（與消去併列）"),
          ("消去與調整營收（預測欄含其他）", -744.945, -356.116, -332.280, "=8400-(" + "+".join(f"E{3 + i}" for i in range(6)) + ")"),
          ("合併營收", 8048.722, 3820.476, 4092.520, 8400.0)]
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 6, "Interested-party"); Q.cell(i, 7, K2Q + "；" + K4Q + "；預測欄：" + K2N); Q.cell(i, 8, CO)
    Q.cell(10, 6, "Derived"); Q.cell(10, 7, "FY2026 預測欄＝合併預測 8,400 − 六分部預測（其他與消去合計；公司未分列）")
    q = 3 + len(QD)
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCDE": Q[f"{c}{q}"] = f"=ROUND(" + "+".join(f"{c}{3 + i}" for i in range(6)) + f"+N({c}9)+{c}10-{c}11,2)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "六分部＋其他＋消去 − 合併"); q += 1
    QO = [(f"{SEGN[k]} 營業利益", o25, o0, o1, op) for k, e, z, rv, op, r25, o25, r24, o24, h1, o1, h0, o0 in SEG] + \
         [("其他與消去 營業利益", "=50.857-68.280", "=22.870-27.953", "=37.286-10.891", 22.0), ("合併營業利益（預測欄為調整後營業利益）", 236.407, 164.996, 363.229, 780.0),
          ("子列：實體 AI（車用電池）營收", 434.1, "未找到", "未找到", "=1441-823"), ("子列：產業與民生電池（含資料中心儲能）營收", 544.2, "未找到", "未找到", 823.0),
          ("子列：能源分部內消去與其他 營收", "=984.245-434.1-544.2", "未找到", "未找到", 0.0),
          ("子列：實體 AI（車用電池）調整後營業利益（含 IRA）", -11.9, "未找到", "未找到", "=200-132"), ("子列：產業與民生電池 調整後營業利益", 83.7, "未找到", "未找到", 132.0)]
    for row in QO:
        Q.cell(q, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(q, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        if row[0].startswith("子列："):
            Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, IRE.split("http")[0] + "（網址見 Sources 頁）；預測欄：產業民生為公司 5 月預測（營收 823、利益 132；同月車用預測 544、41），車用＝10 月能源預測 1,441／200 − 產業民生（Derived）；公司沒有公布 10 月上修後的拆分"); Q.cell(q, 8, CO)
        else:
            Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, K2Q + "；預測欄：" + K2N); Q.cell(q, 8, CO)
        q += 1
    Q.cell(q, 1, "註：FY2026 公司預測 5 月 營收 7,600／調整後營業利益 600 → 7 月 7,800／650 → 10 月 8,400／780。能源事業 IRA 45X 計入調整後營業利益 FY2026 預測 133（第 2 季 33.2）；北美車用電池出貨 FY2025 38.7 GWh、FY2026 預測 46 GWh；堪薩斯廠 FY2026 第 1 季起增產，資料中心產線 FY3/29 量產。公司說明資料只稱「策略客戶」，未點名 Tesla。上半年 FY2025 分部為重編口徑")
    Q.column_dimensions["A"].width = 58

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（車用電池＝北美出貨 GWh〔FY2026 公司預測 × 線 2 Tesla 交付成長 × 份額變動〕× 每 GWh 營收；IRA 45X 單列）→ 六個官方分部（能源拆兩條子列）→ 標準損益表（IFRS）→ 現金流（¥B；FY2023–FY2025 實績（3 月期）、FY2026 公司預測 ×(1＋實績偏離)、FY2027 起模型）"
    PR = {}
    rr = 3
    SEGK = ["seg_sl", "seg_hvac", "seg_ew", "seg_con", "seg_ind", "seg_ene", "seg_auto", "seg_oth", "seg_corp"]
    KEYS = (["seg_sl", "seg_hvac", "seg_ew", "seg_con", "seg_ind", "s_pai", "s_ic", "seg_ene", "seg_auto", "seg_oth", "seg_corp",
             "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "aop", "op_sl", "op_hvac", "op_ew", "op_con", "op_ind", "op_pai", "op_ic", "op_ene", "op_auto", "op_oth",
             "eq", "oie", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig", "da", "cx", "cxi", "dwc", "fcff", "div", "fcfad",
             "u_tsla", "u_gwh", "r_pg", "ira", "pai_x", "paish", "paiop"])
    LAB = [f"營收：{SEGN['sl']}（報告分部）", f"營收：{SEGN['hvac']}（報告分部）", f"營收：{SEGN['ew']}（報告分部）", f"營收：{SEGN['con']}（報告分部）", f"營收：{SEGN['ind']}（報告分部）",
           "營收：實體 AI 分部（車用電池；能源子列；命題模組）", "營收：產業與民生電池（含資料中心儲能；能源子列）", f"營收：{SEGN['ene']}（報告分部）",
           "營收：Automotive（FY2024 底出售）", "營收：Other（其他）", "營收：消去與調整",
           "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：能源子列合計 − 能源分部（FY2025 另加分部內消去與其他 5.9）", "營收年增率", "營業成本", "毛利", "毛利率",
           "營業費用（＝毛利 − 營業利益；含銷管、其他收益費用與權益法損益）", "調整後營業利益（營收 − 營業成本 − 銷管費；FY2026 起＝分部合計）"] + \
          [f"分部利益：{SEGN[k]}" for k in ("sl", "hvac", "ew", "con", "ind")] + [
           "分部利益：實體 AI 分部（車用電池，含 IRA 45X）", "分部利益：產業與民生電池", f"分部利益：{SEGN['ene']}", "分部利益：Automotive", "分部利益：其他與消去",
           "權益法投資損益（FY2026 起；FY2025 前實績含在分部利益內）", "其他收益費用淨額（不含權益法；FY2026 起；FY2025 前實績含在分部利益內）",
           "營業利益", "營業利益率",
           "業外：金融收益與費用淨額（稅前利益 − 營業利益）", "稅前利益", "所得稅", "稅後淨利（含非支配）", "非支配股東損益", "稅後淨利（歸屬母公司）", "淨利率",
           "股數（百萬股）", "EPS（日圓；FY2023–25 為稀釋）", "淨利年增率", "折舊攤銷", "資本支出", "無形資產投資與新增租賃（FY2026 起）", "營運資金增加", "FCFF（不含權益法的 NOPAT＋折舊 − 資本支出 − 無形與租賃投資 − 營運資金增加）", "股利",
           "自由現金流扣股利（收支關卡用）", "參考：Tesla 交付（百萬輛；線 2）", "參考：北美車用電池出貨（GWh）", "參考：車用電池每 GWh 營收（¥B）",
           "參考：IRA 45X（計入車用電池利益）", "參考：車用電池扣 IRA 後營業利益率", "參考：實體 AI 分部占合併營收", "參考：實體 AI 分部占合併營業利益"]
    assert len(KEYS) == len(LAB), (len(KEYS), len(LAB))
    SEGOP = ["op_sl", "op_hvac", "op_ew", "op_con", "op_ind", "op_ene", "op_oth"]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            segsum = "+".join(cell(k) for k in SEGK)
            yy = str(y)[2:]
            if y <= 2025:
                IE = lambda f: f'=IFERROR({f},"未找到")'
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("op", "op"), ("pbt", "pbt"), ("tax", "tax"), ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx"),
                              ("eq", "eq"), ("oie", "oie")) \
                        + tuple((f"seg_{k}", f"seg_{k}") for k, *_ in SEG) + (("seg_auto", "seg_auto"), ("seg_oth", "seg_oth"), ("seg_corp", "seg_corp")) \
                        + tuple((f"op_{k}", f"op_{k}") for k, *_ in SEG) + (("op_auto", "op_auto"),):
                    w(k, f"=h_{hk}_{yy}")
                w("op_oth", IE(f"h_op_oth_{yy}+h_op_corp_{yy}"))
                w("aop", f"=h_gp_{yy}-h_sga_{yy}")
                for k in ("s_pai", "s_ic", "op_pai", "op_ic", "u_tsla", "u_gwh", "r_pg", "ira", "pai_x", "paish", "paiop", "dwc", "cxi", "fcff", "div", "fcfad"):
                    w(k, "未揭露" if k in ("s_pai", "op_pai", "op_ic", "ira", "pai_x", "paish", "paiop") or (k in ("s_ic",) and y < 2025) else "—")
                if y == 2025:
                    w("s_ic", "=ic_fy25"); w("u_gwh", "=38.7"); w("s_pai", "=pai_fy25"); w("op_ic", "=ico_fy25"); w("op_pai", "=paio_fy25"); w("r_pg", f"={cell('s_pai')}/{cell('u_gwh')}")
                    w("paish", f"={cell('s_pai')}/{cell('rev')}")
                w("gm", IE(f"{cell('gp')}/{cell('rev')}")); w("opex", IE(f"{cell('gp')}-{cell('op')}")); w("opm", IE(f"{cell('op')}/{cell('rev')}"))
                w("fin", IE(f"{cell('pbt')}-{cell('op')}"))
                w("cont", IE(f"{cell('pbt')}-{cell('tax')}")); w("nim", IE(f"{cell('ni')}/{cell('rev')}")); w("sh", IE(f"{cell('ni')}/{cell('eps')}*1000"))
                w("chk1", "未找到" if y == 2023 else f"=ROUND({segsum}-{cell('rev')},6)")
                w("chk2", f"=ROUND({cell('s_pai')}+{cell('s_ic')}+(h_seg_ene_25-pai_fy25-ic_fy25)-{cell('seg_ene')},6)" if y == 2025 else "未揭露")
                if y == 2023:
                    w("gr", "未找到"); w("nig", "未找到")
                else:
                    w("gr", IE(f"{cell('rev')}/{prev('rev')}-1")); w("nig", IE(f"{cell('ni')}/{prev('ni')}-1"))
                continue
            n = y - 2026
            # 命題模組：車用電池（FY2026 起）
            w("u_tsla", f"=tsla_fy{yy}_{s}")
            if y == 2026:
                w("u_gwh", "=gwh_fy26")
                w("s_ic", "=ic_fy26")
                w("seg_ene", "=guid_ene*(1+g_anc)")
                w("s_pai", f"={cell('seg_ene')}-{cell('s_ic')}")
                w("r_pg", f"={cell('s_pai')}/{cell('u_gwh')}")
                w("ira", "=ira_fy26*ira_cap")
                w("op_ic", f"={cell('s_ic')}*ic_m26")
                w("op_ene", "=guid_op_ene*(1+g_anc)-ira_fy26*(1-ira_cap)")
                w("op_pai", f"={cell('op_ene')}-{cell('op_ic')}")
                w("pai_x", f"=({cell('op_pai')}-{cell('ira')})/{cell('s_pai')}")
                for k in ("sl", "hvac", "ew", "con", "ind"):
                    w(f"seg_{k}", f"=guid_{k}*(1+g_anc)"); w(f"op_{k}", f"=guid_op_{k}*(1+g_anc)")
                w("seg_auto", "=0"); w("op_auto", "=0")
                w("seg_oth", "=oth_rev26")
                w("seg_corp", f"=guid_rev*(1+g_anc)-({'+'.join(cell(k) for k in SEGK[:7])}+{cell('seg_oth')})")
                w("op_oth", "=guid_op_oth*(1+g_anc)")
                w("eq", "=eq_fy26"); w("oie", f"=(guid_op-guid_aop)*(1+g_anc)-eq_fy26")
                w("gp", f"=gm_fy26*{cell('rev')}")
                w("fin", "=(guid_pbt-guid_op)*(1+g_anc)"); w("nci", "=nci_fc")
                w("tax", f"={cell('pbt')}-(guid_ni*(1+g_anc)+nci_fc)")
                w("da", "=guid_da"); w("cx", "=guid_cx"); w("cxi", f"=(fc_int+fc_rou)*{cell('rev')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", f"=divd_fy26*{cell('sh')}/1000")
            else:
                per = "n" if y == 2027 else "l"
                w("u_gwh", f"=gwh_fy26*{cell('u_tsla')}/tsla_fy26_{s}*(1+shr_d_{s})^{n}")
                w("r_pg", f"={prev('r_pg')}*(1-asp_dec)")
                w("s_pai", f"={cell('u_gwh')}*{cell('r_pg')}*paix")
                w("ira", f"={cell('u_gwh')}*ira_fy26/gwh_fy26*ira_ph_fy{yy}*ira_cap*paix")
                base = f"$F{R['pai_x']}"
                w("pai_x", f"={base}+(mtgt_pai_{s}-{base})*{n}/6")
                w("op_pai", f"={cell('s_pai')}*{cell('pai_x')}+{cell('ira')}")
                w("s_ic", f"={prev('s_ic')}*(1+ic{per}_{s})")
                bic = f"($F{R['op_ic']}/$F{R['s_ic']})"
                w("op_ic", f"=({bic}+(mtgt_ic_{s}-{bic})*{n}/6+madj)*{cell('s_ic')}")
                w("seg_ene", f"={cell('s_pai')}+{cell('s_ic')}")
                w("op_ene", f"={cell('op_pai')}+{cell('op_ic')}")
                for k in ("sl", "hvac", "ew", "con", "ind"):
                    w(f"seg_{k}", f"={prev('seg_' + k)}*(1+{k}{per}_{s})")
                    bk = f"($F{R['op_' + k]}/$F{R['seg_' + k]})"
                    w(f"op_{k}", f"=({bk}+(mtgt_{k}_{s}-{bk})*{n}/6+madj)*{cell('seg_' + k)}")
                w("seg_auto", "=0"); w("op_auto", "=0")
                w("seg_oth", f"={prev('seg_oth')}*(1+oth_g)")
                w("seg_corp", f"=-elim_r*({'+'.join(cell(k) for k in SEGK[:7])}+{cell('seg_oth')})")
                w("op_oth", "=oth_op")
                w("eq", "=eq_fy26"); w("oie", "=nonrec")
                w("gp", f"=gm_fc*{cell('rev')}")
                w("fin", "=nonop"); w("tax", f"=({cell('pbt')}-{cell('ira')})*tax_w"); w("nci", "=nci_fc")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}"); w("cxi", f"=(fc_int+fc_rou)*{cell('rev')}"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", f"=MAX({prev('div')},pay_r*{cell('ni')})")
            w("rev", f"={segsum}")
            w("chk1", f"=ROUND({segsum}-{cell('rev')},6)"); w("chk2", f"=ROUND({cell('s_pai')}+{cell('s_ic')}-{cell('seg_ene')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("aop", "=" + "+".join(cell(k) for k in SEGOP) + f"+{cell('op_auto')}")
            w("op", f"={cell('aop')}+{cell('eq')}+{cell('oie')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('gp')}-{cell('op')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
            w("fcff", f"=({cell('op')}-{cell('eq')}-{cell('ira')})*(1-tax_w)+{cell('ira')}+{cell('da')}-{cell('cx')}-{cell('cxi')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("paish", f"={cell('s_pai')}/{cell('rev')}"); w("paiop", f"={cell('op_pai')}/{cell('op')}")
        P.cell(R["s_pai"], 2, "FY2025＝公司實績；FY2026＝能源分部 − 產業與民生（Derived）；FY2027 起＝北美出貨 GWh × 每 GWh 營收 × 水準乘數")
        P.cell(R["s_ic"], 2, "FY2025＝公司實績 544.2、FY2026＝550＋其他 273（公司 5 月預測 823）；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["seg_sl"], 2, "FY2026＝公司預測；FY2027 起＝前一年 ×(1＋該分部成長率)")
        P.cell(R["seg_corp"], 2, "FY2026＝合併預測 − 六分部 − 其他；FY2027 起＝−消去比率 ×（六分部＋其他）")
        P.cell(R["op_sl"], 2, "FY2025 前＝IFRS 分部營業利益；FY2026 起＝調整後營業利益（公司預測，再線性收斂到 FY2032 目標利益率＋調整）")
        P.cell(R["op_pai"], 2, "營收 × 扣 IRA 利益率（FY2026 起點 Derived，收斂到 FY2032 目標）＋ IRA 45X")
        P.cell(R["ira"], 2, "GWh × FY2026 每 GWh 抵減 × 法定比例 × 實拿比例（2033 年起歸零）")
        P.cell(R["u_gwh"], 2, "FY2026 公司預測 × Tesla 交付相對 FY2026 × (1＋份額年變動)^年數")
        P.cell(R["oie"], 2, "FY2026＝(預測營業利益 − 預測調整後營業利益) − 權益法；FY2027 起 Assumed")
        P.cell(R["gp"], 2, "FY2026 起＝毛利率假設 × 營收（拆分用）")
        P.cell(R["tax"], 2, "FY2026＝稅前 −（預測淨利＋非支配）（Derived）；FY2027 起＝(稅前 − IRA 45X) × 稅率（45X 免稅）")
        P.cell(R["sh"], 2, "FY2023–25＝淨利 ÷ 稀釋 EPS；FY2026 起＝評價日股數（庫藏股買回未建模）")
        P.cell(R["fcff"], 2, "NOPAT＝(營業利益 − 權益法損益 − IRA) ×(1 − 稅率)＋ IRA（45X 免稅）；權益法另以帳面計入，不重複；FY2026 資本支出與折舊為公司預測")
        P.cell(R["div"], 2, "FY2026＝每股 70 × 股數；FY2027 起＝MAX(前一年, 配息率 × 淨利)")
        for k in ("gr", "gm", "opm", "nim", "nig", "paish", "paiop", "pai_x"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "s_pai"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — (1) 實體 AI 分部（車用電池）DCF（進分部加總）：FCFF＝扣 IRA 營業利益 ×(1 − 稅率)＋ IRA 45X（免稅）− 營收增量 ÷ 銷售資本比，折現率＝集團 WACC＋加碼；終值只用扣 IRA 的 NOPAT（45X 於 2033 年起歸零）；(2) 整家公司標準版 FCFF（占目標價一半）。評價日 2026-09-30，明確期 FY2027–FY2032（期中慣例），終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (折現率 − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（¥B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息借款＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC（整家）"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-09-30）＝現金＋三個月以上定存 − 有息借款 − 租賃負債 − 非支配 ＋ 權益法投資"
    D["B10"] = "=cash_v+tdep_v-debt_v-lease_v-mi_v+inv_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "實體 AI 分部折現率（WACC＋加碼）"; D["B12"] = "=wacc+pai_prem"; dn("pai_r", "DCF!$B$12")
    D["A13"] = "Stub 期年數（2026-09-30 → 2027-03-31）"; D["B13"] = "=(DATE(2027,3,31)-DATE(2026,9,30))/365"; dn("stub_frac", "DCF!$B$13")
    for rr_ in range(3, 14): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9, 12) else "#,##0.0"
    DR = {}; rr = 15
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"實體 AI 分部（車用電池）DCF：情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["車用電池營收", "扣 IRA 營業利益", "IRA 45X（免稅）", "NOPAT（扣 IRA 營業利益 ×(1 − 稅率)＋ IRA）", "− 再投資（營收增量 ÷ 銷售資本比；營收減少時不釋出資本；FY2027 的基期同乘水準乘數）", "FCFF", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]; ppc = COL[y - 1]
            D[f"{c}{b}"] = f"=PL!{pc}{R['s_pai']}"; D[f"{c}{b+1}"] = f"=PL!{pc}{R['op_pai']}-PL!{pc}{R['ira']}"; D[f"{c}{b+2}"] = f"=PL!{pc}{R['ira']}"
            D[f"{c}{b+3}"] = f"={c}{b+1}*(1-tax_w)+{c}{b+2}"
            D[f"{c}{b+4}"] = f"=-MAX(0,PL!{pc}{R['s_pai']}-PL!{ppc}{R['s_pai']}" + ("*paix" if y == 2027 else "") + ")/pai_s2c"; D[f"{c}{b+5}"] = f"={c}{b+3}+{c}{b+4}"
            D[f"{c}{b+6}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+7}"] = f"=1/(1+pai_r)^{c}{b+6}"; D[f"{c}{b+8}"] = f"={c}{b+5}*{c}{b+7}"
        t = b + 10
        items = [("明確期現值合計", f"=SUM(B{b+8}:G{b+8})"),
                 ("NOPAT FY2033＝扣 IRA 營業利益 FY2032 ×(1 − 稅率) ×(1＋g)（45X 已歸零）", f"=G{b+1}*(1-tax_w)*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/(pai_r+ronic_sp))/(pai_r-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+pai_r)^(stub_frac+6)"),
                 ("實體 AI 分部企業價值（評價日）", f"=B{t}+B{t+3}"),
                 ("實體 AI 分部價值推到目標時點（×(1＋折現率)^t）", f"=B{t+4}*(1+pai_r)^t_tgt"),
                 ("終值占企業價值", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值假設是否自洽（終端年扣 IRA 營業利益 ≥ 0）", f"=IF(G{b+1}<0,\"終值假設不自洽，該情境 DCF 不作估值依據\",\"自洽\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        dn(f"pai_v_{s}", f"DCF!$B${t+5}")
        DR["pai_" + s] = dict(fc27=b + 5, ev=t + 4, tgt=t + 5, tvs=t + 6, ok=t + 7)
        rr = t + len(items) + 2
    D.cell(rr, 1, "檢查：三情境車用電池企業價值排序（A ≥ B ≥ C）"); D.cell(rr, 2, f"=IF(AND(B{DR['pai_A']['ev']}>=B{DR['pai_B']['ev']},B{DR['pai_B']['ev']}>=B{DR['pai_C']['ev']}),\"自洽\",\"終值假設不自洽：排序與情境好壞不一致\")")
    DR["order"] = rr; rr += 2
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"整家公司 DCF（占目標價一半）：情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益，不含權益法損益）", "NOPAT（(EBIT − IRA) ×(1 − 稅率)＋ IRA）", "＋折舊攤銷", "− 資本支出（含無形資產投資與新增租賃）", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}-PL!{pc}{R['eq']}"; D[f"{c}{b+1}"] = f"=({c}{b}-PL!{pc}{R['ira']})*(1-tax_w)+PL!{pc}{R['ira']}"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}-PL!{pc}{R['cxi']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝(不含權益法的營業利益 FY2032 − IRA 45X FY2032) ×(1 − 稅率) ×(1＋g)", f"=(G{b}-PL!L{R['ira']})*(1-tax_w)*(1+g_tv)"),
                 ("終值（FY2032 年底，2033-03-31）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期自由現金流（2026-10 至 2027-03＝FY2026 FCFF × 比例）", f"=stub_k*PL!F{R['fcff']}"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+7})/sh_v*1000"),
                 ("整家 DCF 每股價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+8}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+10}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("檢查：終值假設是否自洽（終端年 EBIT ≥ 0）", f"=IF(G{b}<0,\"終值假設不自洽，該情境 DCF 不作估值依據\",\"自洽\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 9, ps=t + 8, ev=t + 4, tvs=t + 10, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+9}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 66

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價＝整家 DCF 與分部加總各半（v0.2）。分部加總：Industry 用 FA 同業、產業與民生電池用電池同業、Electric Works 與 Connect 用電機與資訊服務同業的 EV/NOPAT（情境 A／B／C＝第三四分位／中位數／第一四分位）；Smart Life、HVAC & CC 缺同口徑同業，用永續法 EV/NOPAT；實體 AI 分部（車用電池）用自己的 DCF；其他與消去、其他收益費用以 1 ÷ WACC 資本化。都乘目標時點往後 12 個月的 NOPAT；扣控股折價，加推到目標時點的淨現金與權益法投資、扣少數股東權益。三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note="", wsum=True):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        if wsum: V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    G = lambda s, k: f"(f12_w*PL!G{PR[s][k]}+(1-f12_w)*PL!H{PR[s][k]})"   # 目標時點往後 12 個月
    mult = {}
    PREM = {"sl": "+prem_sl", "hvac": "+prem_hvac"}
    for k in PERP:
        mult[k] = vrow(f"永續法 EV/NOPAT：{SEGZ[k]}（(1 − g ÷ RONIC) ÷ (WACC − g)）", [f"=(1-pg_{k}_{s}/ronic_{k})/(wacc{PREM.get(k, '')}-pg_{k}_{s})" for s in SC], "缺同口徑的同業倍數的替代；Derived（g、RONIC、Smart Life 與 HVAC 的折現率加碼為 Assumed）", wsum=False)
    mult["peer"] = vrow("市場同業 EV/NOPAT（ABB、三菱電機、富士通、NEC）：電材、航空與供應鏈軟體", ["=evw_q3*rel_k", "=evw_med*rel_k", "=evw_q1*rel_k"], "情境 A＝第三四分位、B＝中位數、C＝第一四分位", wsum=False)
    for k in ("ew", "con"):
        mult[k + "_perp"] = mult[k]
        mult[k] = vrow(f"採用倍數：{SEGZ[k]}（同業倍數 × 權重＋永續法 ×（1 − 權重））", [f"=w_peer*{L}{mult['peer']}+(1-w_peer)*{L}{mult[k + '_perp']}" for L in "BCD"], "", wsum=False)
    mult["ind"] = vrow("同業 EV/NOPAT（FA，× 相對倍數係數）：Industry", ["=evx_q3_ind*rel_k", "=evx_med_ind*rel_k", "=evx_q1_ind*rel_k"], "情境 A＝第三四分位、B＝中位數、C＝第一四分位；企業價值口徑，淨負債在集團層級扣", wsum=False)
    mult["ic"] = vrow("同業 EV/NOPAT（電池，× 相對倍數係數）：產業與民生電池", ["=evx_q3_bat*rel_k", "=evx_med_bat*rel_k", "=evx_q1_bat*rel_k"], "同上", wsum=False)
    mult["oth"] = vrow("資本化倍數：其他與消去、其他收益費用（1 ÷ WACC）", ["=1/wacc"] * 3, "不假設成長", wsum=False)
    segv = {}
    for k in PERP:
        segv[k] = vrow(f"分部價值：{SEGN[k]}", [f"={G(s, 'op_' + k)}*(1-tax_w)*{L}{mult[k]}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT × " + ("採用倍數（同業）" if k in ("ew", "con") else "永續法 EV/NOPAT（Assumed）"))
    segv["ind"] = vrow(f"分部價值：{SEGN['ind']}", [f"={G(s, 'op_ind')}*(1-tax_w)*{L}{mult['ind']}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT × 同業 EV/NOPAT（Derived）")
    segv["ic"] = vrow("分部價值：產業與民生電池（含資料中心儲能；能源子列）", [f"={G(s, 'op_ic')}*(1-tax_w)*{L}{mult['ic']}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT × 電池同業 EV/NOPAT（Derived）")
    segv["pai"] = vrow("分部價值（DCF）：實體 AI 分部（車用電池，含 IRA 45X；DCF）", [f"=pai_v_{s}" for s in SC], "DCF 頁車用電池 DCF，推到目標時點（Assumed 利益率與份額；IRA 依法定時程）")
    segv["oth"] = vrow("分部價值：其他與消去、其他收益費用（不含權益法）", [f"=({G(s, 'op_oth')}+{G(s, 'oie')})*(1-tax_w)*{L}{mult['oth']}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT ÷ WACC（負值）；權益法損益不計（權益法投資以帳面另加）")
    SV = list(PERP) + ["ind", "ic", "pai", "oth"]
    r_sum = vrow("分部價值合計", [f"=SUM({L}{segv['sl']}:{L}{segv['oth']})" for L in "BCD"], "")
    r_disc = vrow("− 控股折價", [f"=-hold_disc*MAX(0,{L}{r_sum})" for L in "BCD"], "Assumed；基準 10%（區間 0–30%）")
    r_nc = vrow("＋淨現金（現金＋三個月以上定存 − 有息借款 − 租賃負債；2026-09-30）", ["=cash_v+tdep_v-debt_v-lease_v"] * 3, "Verified（公司決算短信與補充資料）；定存為 Derived")
    r_inv = vrow("＋權益法投資（帳面）", ["=inv_v"] * 3, "帳面值（收盤檔無對應上市標的）；低案 125＝盈餘資本化；非流動其他金融資產不計（高案計入）")
    r_mi = vrow("− 非支配股東權益（帳面）", ["=-mi_v"] * 3, "帳面值")
    r_roll = vrow("＋評價日到目標時點的現金累積（自由現金流 − 股利；不含實體 AI 部分）", [f"=roll_k*(stub_k*PL!F{PR[s]['fcff']}+(t_tgt-stub_frac)*(PL!G{PR[s]['fcff']}-DCF!B{DR['pai_' + s]['fc27']})-dps_tgt*sh_v/1000)" for s in SC], "目標價是 12 個月後的價值，淨現金也要推到同一天；利息略過")
    r_eq = vrow("股權價值（¥B）", [f"=SUM({L}{r_sum}:{L}{r_roll})" for L in "BCD"], "")
    r_sotp = vrow("分部加總每股價值（目標時點，日圓）", [f"=MAX(0,{L}{r_eq})/sh_v*1000" for L in "BCD"], "評價日股數")
    r_dcfs = vrow("DCF 情境目標價（整家公司，目標時點，日圓）", [f"=dcf_{s}" for s in SC], "DCF 頁；不套控股折價（公司費用已在現金流內）")
    r_tps = vrow("各情境目標價（整家 DCF 與分部加總加權，日圓）", [f"=w_dcf*{L}{r_dcfs}+(1-w_dcf)*{L}{r_sotp}" for L in "BCD"], "權重見 In 頁 w_dcf（各半）")
    r_chk = vrow("檢查：分部加總 − 各列相加（應為 0）", [f"=ROUND({L}{r_eq}-({'+'.join(f'{L}{segv[k]}' for k in SV)}+{L}{r_disc}+{L}{r_nc}+{L}{r_inv}+{L}{r_mi}+{L}{r_roll}),9)" for L in "BCD"], "", wsum=False)
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（日圓）", f"=E{r_tps}", "整家 DCF 與分部加總各半，再依情境加權"); dn("tp", f"Val!$B${r_tp}")
    r_pai_ps = one("實體 AI 分部每股價值（情境加權，日圓；已扣控股折價）", f"=E{segv['pai']}*(1-hold_disc)/sh_v*1000", "")
    r_ira_ps = one("其中 IRA 45X 現值每股（情境 B，日圓；已扣控股折價）", f"=SUMPRODUCT(DCF!B{DR['pai_B']['ev'] - 12}:G{DR['pai_B']['ev'] - 12},DCF!B{DR['pai_B']['ev'] - 7}:G{DR['pai_B']['ev'] - 7})*(1+pai_r)^t_tgt*(1-hold_disc)/sh_v*1000", "IRA 列 × 折現因子，推到目標時點")
    r_dcft = one("DCF 目標價（情境加權；整家公司，占一半）", "=w_A*dcf_A+w_B*dcf_B+w_C*dcf_C", "標準版 FCFF")
    r_sotw = one("分部加總目標價（情境加權；市場同業倍數與永續法並用，占一半）", f"=E{r_sotp}", "")
    r_impd = one("現價隱含的控股折價（情境 B 分部加總回推）", f"=1-((px*(1+ke)^((tp_date-px_date)/365)-dps_tgt)*sh_v/1000-C{r_eq}+C{r_sum}+C{r_disc})/C{r_sum}", "把現價加計持有期間的股東要求報酬、扣股利後代回目標時點的分部加總（同一天比較）；高於本模型採用的折價＝市場更保守")
    r_cons = one("市場共識目標價（賣方 17 位平均；11 月 27 日頁面）", "=cons_tp", "只作對照（Interested-party；第 2 季決算後）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（¥B；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）；權益法投資收到的現金股利未計入（財報未單列，未找到）")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{PR['B']['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    one("期間：模型折現（評價日 2026-09-30 → 目標時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／實體 AI 折現率", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(pai_r,"0.00%")')
    B_ = PR["B"]
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027")
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{B_['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pb = one("現價 ÷ 每股淨資產（2026-09-30 歸屬母公司權益 ÷ 股數）", "=px/(bv_v/sh_v*1000)", "只作對照")
    r_pai1 = one("實體 AI 分部占 FY2026 合併營收（情境 B）", f"=PL!F{B_['paish']}", "Derived：能源分部 10 月預測 − 產業與民生 5 月預測")
    r_pai3 = one("實體 AI 分部占 FY2030 合併營收（情境 B）", f"=PL!J{B_['paish']}", "")
    r_pai2 = one("實體 AI 分部占估值（情境 B 分部價值合計）", f"=C{segv['pai']}/C{r_sum}", "")
    r_paiw = one("實體 AI 分部價值由情境 C 到情境 A 使每股價值變動（日圓，已扣控股折價）", f"=(B{segv['pai']}-D{segv['pai']})*(1-hold_disc)/sh_v*1000", "")
    r_tvb = one("實體 AI 分部 DCF 終值占企業價值（情境 B）", f"=DCF!B{DR['pai_B']['tvs']}", "")
    r_tvok = one("實體 AI 分部 DCF 終值假設（情境 A／B／C）", f"=DCF!B{DR['pai_A']['ok']}&\"／\"&DCF!B{DR['pai_B']['ok']}&\"／\"&DCF!B{DR['pai_C']['ok']}&\"；排序 \"&DCF!B{DR['order']}", "DCF 標準規格第 4 節")
    # 分部表（情境 B）
    vr += 1
    V.cell(vr, 1, "分部表（情境 B）").font = BOLD; vr += 1
    hdr(V, vr, ["分部", "分部價值（¥B）", "占分部價值合計", "方法", "倍數或折現率", "來源標記"]); r_tab0 = vr; vr += 1
    meth = {"sl": ("永續法 EV/NOPAT（缺同口徑同業）", "Assumed"), "hvac": ("永續法 EV/NOPAT（缺同口徑同業）", "Assumed"), "ew": ("電機與資訊服務同業 EV/NOPAT 中位數 × 未來 12 個月 NOPAT", "Derived"),
            "con": ("電機與資訊服務同業 EV/NOPAT 中位數 × 未來 12 個月 NOPAT", "Derived"), "ind": ("FA 同業 EV/NOPAT 中位數 × 未來 12 個月 NOPAT", "Derived"), "ic": ("電池同業 EV/NOPAT 中位數 × 未來 12 個月 NOPAT", "Derived"),
            "pai": ("DCF（線 2 Tesla 交付推導 GWh；IRA 45X 法定時程）", "Assumed"), "oth": ("未來 12 個月 NOPAT ÷ WACC", "Derived")}
    nm = {k: SEGN[k] for k in SEGN}; nm.update({"ic": "產業與民生電池（含資料中心儲能）", "pai": "實體 AI 分部（車用電池，含 IRA 45X）", "oth": "其他與消去、其他收益費用"})
    r_tab = {}
    for k in SV:
        V.cell(vr, 1, nm[k]); V.cell(vr, 2, f"=C{segv[k]}"); V.cell(vr, 3, f"=C{segv[k]}/C{r_sum}"); V.cell(vr, 4, meth[k][0])
        V.cell(vr, 5, "=pai_r" if k == "pai" else f"=C{mult[k]}"); V.cell(vr, 6, meth[k][1]); V[f"C{vr}"].number_format = "0.0%"
        V[f"E{vr}"].number_format = "0.00%" if k == "pai" else "0.0"
        r_tab[k] = vr; vr += 1
    for rr_ in [r_up, r_pai1, r_pai2, r_pai3, r_tvb]: V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in list(segv.values()) + [r_sum, r_disc, r_nc, r_inv, r_mi, r_eq]:
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for L in "BCDE":
        for rr_ in (r_tps, r_sotp, r_dcfs, r_roll): V[f"{L}{rr_}"].number_format = "#,##0"
    V[f"B{r_impd}"].number_format = "0.0%"; V[f"B{r_sotw}"].number_format = "#,##0"
    for rr_ in mult.values():
        for L in "BCD": V[f"{L}{rr_}"].number_format = "0.0"
    for rr_ in (r_tp, r_dcft, r_cons, r_pai_ps, r_paiw, r_ira_ps): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, tps=r_tps, pd2=r_pd2, pe=r_pe, pe1=r_pe1, gj=r_gj, cons=r_cons, wk=r_wk,
              pai1=r_pai1, pai2=r_pai2, pai3=r_pai3, paiw=r_paiw, pai_ps=r_pai_ps, ira_ps=r_ira_ps, pb=r_pb, tvb=r_tvb, tvok=r_tvok, gchk=r_gchk, sum=r_sum, disc=r_disc, nc=r_nc, inv=r_inv, mi=r_mi, eq=r_eq, sotw=r_sotw, sotp=r_sotp, dcfs=r_dcfs, roll=r_roll, impd=r_impd,
              tab0=r_tab0, **{"seg_" + k: v for k, v in segv.items()}, **{"mult_" + k: v for k, v in mult.items()}, **{"tab_" + k: v for k, v in r_tab.items()})

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司預測、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    rc = [("FY2026 營收", f"=PL!F{B_['rev']}", "=guid_rev", "公司 10 月預測（Interested-party）；分部合計")] + \
         [(f"FY2026 {SEGE[k]} 營收", f"=PL!F{B_['seg_' + k]}", f"=guid_{k}", "公司預測") for k, *_ in SEG] + \
         [("FY2026 調整後營業利益", f"=PL!F{B_['aop']}", "=guid_aop", "公司預測"),
          ("FY2026 營業利益", f"=PL!F{B_['op']}", "=guid_op", "公司預測"),
          ("FY2026 稅前利益", f"=PL!F{B_['pbt']}", "=guid_pbt", "公司預測"),
          ("FY2026 歸屬母公司淨利", f"=PL!F{B_['ni']}", "=guid_ni", "公司預測"),
          ("FY2026 車用電池每 GWh 營收（模型 Derived）vs FY2025", f"=PL!F{B_['r_pg']}", f"=PL!E{B_['r_pg']}", "FY2025＝434.1 ÷ 38.7（公司實績）；差反映匯率（151 → 155）、堪薩斯量產與產品組合；第二條獨立路徑：電池芯 90–130 美元／kWh × 匯率（Analogy）"),
          ("FY2026 IRA 45X（模型）vs 公司預測", f"=PL!F{B_['ira']}", "=ira_fy26", "相等（實拿比例 1.00）"),
          ("FY2027 EPS（模型 B）vs 賣方共識", f"=PL!G{B_['eps']}", "未找到", "賣方逐年共識 EPS 未找到；資料商前瞻 P/E 19.17（2026-10-15，價 3,963）只作對照"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 17 位平均（11 月 27 日頁面）"),
          ("整家 DCF vs 分部加總（情境 B 每股，日圓）", f"=Val!C{r_dcfs}", f"=Val!C{r_sotp}", "兩法差距；下面兩列拆開"),
          ("差距來源一：控股折價（情境 B 每股，日圓）", f"=-Val!C{r_disc}/sh_v*1000", "=0", "只有分部加總扣控股折價"),
          ("差距來源二：其餘，倍數與 DCF 明確期的假設不同（情境 B 每股，日圓）", f"=Val!C{r_dcfs}-Val!C{r_sotp}+Val!C{r_disc}/sh_v*1000", "=0", "正值＝DCF 對 FY2028 以後的利益改善給得比倍數多；負值＝相反"),
          ("現價隱含控股折價 vs 本模型採用（%）", f"=Val!B{r_impd}*100", "=hold_disc*100", "差距＝市場比分部加總多打的折扣")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置程式以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，日圓）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，日圓）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "實體 AI 分部每股價值", "實體 AI 相對基準", "估值評等", "收支關卡（情境 B，¥B）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["pai"]); SE.cell(sr, 7, (cs["pai"] / sens["base"]["pai"] - 1) if sens["base"]["pai"] else 0); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"; SE[f"I{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：毛利率、配息率、Stub 比例、營運資金的案例對目標價為零或很小：營業利益由分部加總決定，毛利只是拆分；配息率只進收支關卡（見最右欄）；Stub 影響整家 DCF 與淨現金推算。線 2 讀數的情境 B 列不另設區間（線模型低／高已作情境 C／A）。WACC＝9% 案依第五批補充第 4 節列出；三個月以上定存低案＝不計（第六批補充第 3 節第 1 點）。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數＋多角化） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 2 智慧車 v0.2「計算」頁 Tesla 交付；線 6 共用零組件 v0.2 不含電池，只讀說明頁確認）；與線模型不一致或線模型沒有的自設值標明理由；末段為多角化說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    def rng3(y):
        return "／".join(f"{LV[l][1][y]:,.3f}" for l in ("低", "基準", "高"))
    rows3 = "、".join(f"C{LV[l][0]}:I{LV[l][0]}" for l in ("低", "基準", "高"))
    rec = [("Tesla 交付 CY2026／CY2030／CY2032（低／基準／高）", "2", f"{rng3(2026)}；{rng3(2030)}；{rng3(2032)}", "百萬輛", "Tesla 全球交付（線 2 註明應以 Tesla 個股模型為準）",
            f"{L2} 計算!{rows3}", "Derived", "In tsla_fy26–fy32 → PL 北美車用電池出貨 GWh → 車用電池營收與 IRA", "一致（照取；會計年度以 9／3 月數加權；CY2033 以 CY2031→2032 成長率外推）"),
           ("電池市場、電池單價", "6", "未使用（線模型沒有）", "—", "不重複合計不含電池", f"{L6} 說明!A14：「{L6A14}」", "—", "無", "線模型無電池列（本模型自設單價與份額）"),
           ("Panasonic 在 Tesla 電池用量的份額年變動（shr_d A／B／C）", "2", "0%／−3%／−8%", "%/年", "自設", "線 2 沒有電池變數", "Assumed", "PL 北美出貨 GWh", "線模型無值（自設）：Tesla 自製 4680 與多家供應"),
           ("車用電池每 GWh 營收與年降幅", "6", "FY2026 約 13.4（Derived）；年降 2%（0–4%）", "¥B/GWh", "含日本產車用電池", "公司說明資料推得", "Derived／Assumed", "PL 車用電池營收", "線模型無值（自設）"),
           ("IRA 45X 每 GWh 抵減與法定時程", "—", "133 ÷ 46 ＝ 2.89；2030 75%、2031 50%、2032 25%、2033 起 0", "¥B/GWh", "法定（美國國會研究處）", "公司說明資料；CRS IF12809", "Interested-party／Verified", "PL IRA 列、DCF", "線模型無此變數"),
           ("人形機器人每台電池（線 4）", "4", "未使用", "—", "—", "Optimus 電芯供應商本專案未確認（公司檔案）", "—", "無", "未讀：沒有 Panasonic 供應證據，量也很小（公司檔案：每台電池包約 299 美元）"),
           ("Robotaxi 專用車（線 1）", "1", "未使用", "—", "—", "Cybercab 電池來源未確認", "—", "無", "未讀：線 2 已註明 Robotaxi 專用車另計於線 1；Panasonic 是否供應未確認")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化說明（第五批補充第 2 節第 3 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 分部占 FY2026 合併營收（情境 B）"); RE.cell(m, 3, f"=Val!B{r_pai1}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "能源分部 10 月預測 1,441 − 產業與民生 823（公司 5 月預測；DC Power Solutions 550＋其他 273）"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部占 FY2030 合併營收（情境 B）"); RE.cell(m, 3, f"=Val!B{r_pai3}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "線 2 Tesla 交付 × 份額變動 × 每 GWh 營收"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部占估值（情境 B 分部價值合計）"); RE.cell(m, 3, f"=Val!B{r_pai2}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "車用電池 DCF ÷ 分部價值合計"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部由情境 C 到情境 A 使每股價值變動（日圓）"); RE.cell(m, 3, f"=Val!B{r_paiw}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "已扣控股折價"); RE[f"C{m}"].number_format = "#,##0"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定")
    RE.cell(m, 3, '="' + "、".join(f'{nm[k].split("（")[0]} "&TEXT(Val!C{r_tab[k]},"0%")&"' for k in ("ind", "con", "ew", "ic", "hvac", "sl")) + '（占情境 B 分部價值合計；實體 AI 分部約 "&TEXT(Val!B' + str(r_pai2) + ',"0.0%")&"）"')
    RE.cell(m, 9, "評等由 Industry、Connect、Electric Works 等本業的利益與倍數、控股折價決定；車用電池是次要承重項")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("IRA 45X 被修法縮減或外國實體限制擋下（FY2026 占能源調整後營業利益約三分之二）", "是（ira_cap 低案 0.6；法定 2030 起遞減、2033 歸零）", "45X 是車用電池獲利的主體", "美國財政部外國實體指引、公司每季 IRA 金額"),
             ("Tesla 銷量與電池供應份額（公司稱「策略客戶」）", "是（線 2 Tesla 交付情境、shr_d）", "情境 C：份額年減 8%", "Tesla 季交付、Panasonic 北美出貨 GWh"),
             ("AI 伺服器需求回落（Industry 與資料中心電池上修的來源）", "是（indn、indl、icn、icl 的情境）", "情境 C：Industry FY2027 −3%、資料中心電池 +8%", "Industry 季營收、AI 基礎設施營收"),
             ("結構改革與減損（FY2025 其他費用 −237.5）", "是（nonrec）", "每年 −70（−100～−20）", "公司結構改革費用揭露"),
             ("匯率（FY2026 假設 155 日圓／美元；1 日圓升值影響調整後營業利益約 −3.0）", "否", "未逐年建模", "USDJPY"),
             ("權益法投資帳面與可變現價值差異（帳面約為年化損益 50 倍）", "部分（inv_v 低案 125、高案 728）", "組成未查核", "持股明細"),
             ("控股折價與永續法倍數（Smart Life、HVAC & CC）", "是（hold_disc、pg_*、ronic_*）", "承重 Assumed；Sens 與反解", "日立、大金等同口徑利益（取得後替換）")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([K2Q, K2N, K2S, K4Q, K4P, IRE, JPX, PNS, SAS, TVB, CRS, MELCO, YCL, CL4N, JGB10,
                            L2 + "（計算頁 Tesla 交付 C23:I23、C56:I56、C89:I89）", L6 + "（說明頁 A14：不重複合計不含電池）",
                            "physical_ai/map/profiles/6752.md（公司檔案；背景，數字未作依據）",
                            "同業 EV/NOPAT：physical_ai/nidec、keyence、smc、catl、samsung_sdi、lges 各成品具名儲存格與 README（情境 B FY2027 營業利益）；美的 README（情境 B EPS，對照）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"Panasonic Holdings パナソニック（6752.T）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-07（FY2026〔公司稱 FY2027〕第 2 季決算 2026-10-30；財務狀態表 2026-09-30 公司決算短信）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 日圓）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Panasonic 是生活家電、空調、電材、航空與供應鏈軟體、電子元件與電池的綜合集團；能源事業的車用電池（主要供應 Tesla）是實體 AI 曝險，但它的獲利大部分來自美國 IRA 45X 抵減，且 2030 年起法定遞減、2033 年歸零；股價由 AI 伺服器相關的 Industry 與資料中心電池、各本業的利益率與集團折價決定，車用電池是次要承重項"
    RD["A4"] = (f'="在各分部利益率由 FY2026 公司預測線性收斂到 FY2032 假設值、Industry 以 FA 同業 EV/NOPAT 中位數 "&TEXT(evx_med_ind,"0.0")&" 倍、產業與民生電池以電池同業 EV/NOPAT 中位數 "&TEXT(evx_med_bat,"0.0")&" 倍、電材與 Connect 以同業 EV/NOPAT（情境 B Connect "&TEXT(Val!C{mult["con"]},"0.0")&" 倍、Electric Works "&TEXT(Val!C{mult["ew"]},"0.0")&" 倍）、控股折價 "&TEXT(hold_disc,"0%")&"、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價（整家 DCF 與分部加總各半）"&TEXT(Val!B{r_tp},"#,##0")&" 日圓，上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億日圓）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 日圓。整家 DCF "&TEXT(Val!B{r_dcft},"#,##0")&" 日圓"'
    RD["A6"] = "失效條件（可觀察）：2027-05 公布的 FY2026 實績調整後營業利益低於公司預測 780（十億日圓）；Industry 季營收連續兩季年減；北美車用電池出貨 FY2027 低於 40 GWh；美國財政部或國會使 Panasonic 的 45X 抵減在 2029 年前減半；資料中心電池 FY2027 營收低於 FY2026 的 550"
    RD["A7"] = (f'="多角化：實體 AI 分部（能源事業的車用電池，Derived）占 FY2026 合併營收 "&TEXT(Val!B{r_pai1},"0.0%")&"、FY2030 "&TEXT(Val!B{r_pai3},"0.0%")&"，占估值 "&TEXT(Val!B{r_pai2},"0.0%")&"（其中 IRA 45X 現值每股約 "&TEXT(Val!B{r_ira_ps},"#,##0")&" 日圓）；情境 C 到情境 A 使每股價值變動 "&TEXT(Val!B{r_paiw},"#,##0")&" 日圓。評等主要由 Industry（占情境 B 分部價值 "&TEXT(Val!C{r_tab["ind"]},"0%")&"）、Connect（"&TEXT(Val!C{r_tab["con"]},"0%")&"）、Electric Works（"&TEXT(Val!C{r_tab["ew"]},"0%")&"）與產業與民生電池（"&TEXT(Val!C{r_tab["ic"]},"0%")&"）決定，不反映實體 AI 前景。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：集團各分部的利益能否支持高於現價的價值？答：情境 B "&TEXT(Val!C{r_tps},"#,##0")&" 日圓（整家 DCF "&TEXT(Val!C{r_dcfs},"#,##0")&"、分部加總 "&TEXT(Val!C{r_sotp},"#,##0")&"）、加權 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓，對現價 "&TEXT(px,"#,##0")&" 日圓上檔 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"；現價為情境 B FY2027 EPS 的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍。問：實體 AI 有多重要？答：車用電池占估值 "&TEXT(Val!B{r_pai2},"0.0%")&"，每股約 "&TEXT(Val!B{r_pai_ps},"#,##0")&" 日圓，其中大部分是 IRA 45X（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(tempfile.gettempdir(), "lo_panasonic")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 16):
        chunk = srcs[i:i + 16]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_panasonic"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    return dict(tp=V[f"B{VR['tp']}"].value, pai=V[f"B{VR['pai_ps']}"].value, dcf=V[f"B{VR['dcf']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
                gate=V[f"C{VR['gate']}"].value, sotp=V[f"B{VR['sotw']}"].value, scen=[V[f"{c}{VR['tps']}"].value for c in "BCD"], impd=V[f"B{VR['impd']}"].value, wacc=wb["DCF"]["B7"].value)

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="pana_"); paths = []; VR = None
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
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

DRV = {"g_anc": "FY2026 實績相對公司預測", "gm_fy26": "FY2026 毛利率", "oth_rev26": "FY2026 Other 營收", "oth_g": "Other 營收年增", "eq_fy26": "權益法損益",
       "gwh_fy26": "北美車用電池出貨 FY2026", "ic_oth": "產業與民生電池中 DC Power 以外營收（車用拆分）", "ic_m26": "產業與民生電池 FY2026 利益率", "ira_cap": "IRA 45X 實拿比例",
       "shr_d_B": "Tesla 電池份額年變動（情境 B）", "asp_dec": "車用電池每 GWh 營收年降幅", "mtgt_pai_B": "車用電池扣 IRA 利益率 FY2032（情境 B）",
       "pai_s2c": "車用電池銷售資本比", "pai_prem": "車用電池折現率加碼", "paix": "車用電池營收水準乘數",
       "sln_B": "Smart Life 營收年增 FY2027（情境 B）", "sll_B": "Smart Life 營收年增 FY2028–32（情境 B）", "hvacn_B": "HVAC 營收年增 FY2027（情境 B）", "hvacl_B": "HVAC 營收年增 FY2028–32（情境 B）",
       "ewn_B": "Electric Works 營收年增 FY2027（情境 B）", "ewl_B": "Electric Works 營收年增 FY2028–32（情境 B）", "conn_B": "Connect 營收年增 FY2027（情境 B）", "conl_B": "Connect 營收年增 FY2028–32（情境 B）",
       "indn_B": "Industry 營收年增 FY2027（情境 B）", "indl_B": "Industry 營收年增 FY2028–32（情境 B）", "icn_B": "產業與民生電池營收年增 FY2027（情境 B）", "icl_B": "產業與民生電池營收年增 FY2028–32（情境 B）",
       "elim_r": "消去比率",
       "mtgt_sl_B": "Smart Life FY2032 利益率（情境 B）", "mtgt_hvac_B": "HVAC FY2032 利益率（情境 B）", "mtgt_ew_B": "Electric Works FY2032 利益率（情境 B）", "mtgt_con_B": "Connect FY2032 利益率（情境 B）",
       "mtgt_ind_B": "Industry FY2032 利益率（情境 B）", "mtgt_ic_B": "產業與民生電池 FY2032 利益率（情境 B）", "oth_op": "其他與消去調整後營業利益", "nonrec": "其他收益費用淨額",
       "madj": "各分部利益率額外調整", "gm_fc": "毛利率（FY2027 起）", "nonop": "業外淨額", "tax_w": "有效稅率",
       "nci_fc": "非支配股東損益", "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_int": "無形資產投資 ÷ 營收", "fc_rou": "新增租賃 ÷ 營收（低＝不扣）", "fc_wc": "營運資金 ÷ 營收增量", "pay_r": "配息率", "tdep_v": "淨現金中的三個月以上定存（低＝不計）", "inv_v": "權益法投資帳面",
       "stub_k": "淨現金推算用的 Stub 期比例", "erp": "股權風險溢酬", "beta": "β", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC 調整", "hold_disc": "控股折價",
       "evx_med_ind": "FA 同業 EV/NOPAT 中位數", "evx_med_bat": "電池同業 EV/NOPAT 中位數", "prem_sl": "Smart Life 折現率加碼", "prem_hvac": "HVAC 折現率加碼",
       "pg_sl_B": "Smart Life 永續成長率（情境 B）", "pg_hvac_B": "HVAC 永續成長率（情境 B）", "pg_ew_B": "Electric Works 永續成長率（情境 B）", "pg_con_B": "Connect 永續成長率（情境 B）",
       "ronic_sl": "Smart Life RONIC", "ronic_hvac": "HVAC RONIC", "ronic_ew": "Electric Works RONIC", "ronic_con": "Connect RONIC"}
DRV.update({"evw_med": "電機與資訊服務同業 EV/NOPAT 中位數","roll_k": "淨現金推到目標時點", "w_dcf": "整家 DCF 權重（低＝只用分部加總、高＝只用 DCF）", "w_peer": "同業倍數權重（低＝改回永續法）"})
FXD = {"evx_med_ind": PE_MED_I, "evw_med": EP_MED, "evx_med_bat": PE_MED_B, "beta": BETA_B, "tdep_v": 848.0 - 761.453, "tax_w": 160 / 587}
CASES = [(r[0], DRV[r[0]]) for r in ROWS if r[0] != "sec" and (r[3] is not None or r[5] is not None)]


def solve_batch(key, lo, hi, targets):
    """格點批次重算（9 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 4 點細格點精修一次。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 9))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 4)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(4)]
        j = next(i for i in range(3) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    """補充工作單第 7 點：收支關卡公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"])
        f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{L}{PR[s]['fcfad']}"].value for L in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)?$", f)) and (not re.search(r":PL\d+", f)) and re.search(r":\$?J\$?\d+\)$", f) is not None and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main():
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    w9 = run_cases([("w9", {"wacc_adj": 0.09 - base["wacc"]})])["w9"]
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    cases.append(dict(drv="WACC＝9%（第五批補充第 4 節）", set=f"wacc_adj＝{0.09 - base['wacc']:+.4f}", key="wacc_adj", **w9))
    np_ = run_cases([("np", {"prem_sl": 0.0, "prem_hvac": 0.0})])["np"]
    cases.append(dict(drv="Smart Life 與 HVAC 折現率加碼皆為 0", set="prem_sl＝0、prem_hvac＝0", key="prem_sl", **np_))
    EX = [("hd20", "控股折價 20%", "hold_disc＝0.2", "hold_disc", {"hold_disc": 0.20}), ("hd25", "控股折價 25%", "hold_disc＝0.25", "hold_disc", {"hold_disc": 0.25}),
          ("hd20n", "控股折價 20% 且其他費用 −100", "hold_disc＝0.2、nonrec＝-100", "hold_disc,nonrec", {"hold_disc": 0.20, "nonrec": -100.0}),
          ("split", "10 月能源上修全歸產業民生（營收 897、利益 145；車用 544、55）", "ic_oth＝347、ic_m26＝145÷897", "ic_oth,ic_m26", {"ic_oth": 347.0, "ic_m26": 145 / 897}),
          ("bat2", "電池同業只用寧德時代與 Samsung SDI", "三情境倍數改取兩家", "evx_med_bat", {"evx_q1_bat": "=0.75*evx_catl+0.25*evx_sdi", "evx_med_bat": "=(evx_catl+evx_sdi)/2", "evx_q3_bat": "=0.25*evx_catl+0.75*evx_sdi"}),
          ("mel", "Electric Works 與 Connect 只用三菱電機倍數", "evw 三情境＝evw_mel", "evw_med", {"evw_q1": "=evw_mel", "evw_med": "=evw_mel", "evw_q3": "=evw_mel"}),
          ("sperp", "只用分部加總且電材與 Connect 改回永續法", "w_dcf＝0、w_peer＝0", "w_dcf,w_peer", {"w_dcf": 0.0, "w_peer": 0.0}),
          ("div97", "期間股利改用公司預定發放（27＋43＋27）", "dps_tgt＝97", "dps_tgt", {"dps_tgt": 97.0})]
    exr = run_cases([(t_, o_) for t_, _d, _s, _k, o_ in EX])
    cases += [dict(drv=d_, set=s_, key=k_, **exr[t_]) for t_, d_, s_, k_, _o in EX]
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"], round(c["gate"], 1))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("hold_disc", 0.10, -0.40, 0.60, "控股折價（負值＝溢價；其他不變，整本重算）"),
                                    ("madj", 0.0, -0.08, 0.08, "FY2027 起各分部營業利益率額外調整（三情境同動；不含車用電池）"),
                                    ("wacc_adj", 0.0, -0.035, 0.06, "WACC 調整（三情境同動；影響整家 DCF、永續法倍數與車用電池 DCF）"),
                                    ("ira_cap", 1.0, 0.0, 3.0, "IRA 45X 實拿比例（三情境同動）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.3f}～{hi_:+.3f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="panaf_"); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    gc = gate_check(OUT, VR, PR)
    for s, f, v, five, ok in gc: print("收支關卡檢查", s, f, round(v, 3), round(five, 3), "通過" if ok else "不符")
    assert all(g[4] for g in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    json.dump(dict(company="panasonic", ticker="6752.T", model_sheet="Q",
                   official_segments=[dict(name=e, label=f"{SEGN[k]} 營收", period="FY2025（2026年3月期）實績", value=r25, unit="¥B", source=K4Q)
                                      for k, e, z, _g, _o, r25, *_ in SEG] +
                                     [dict(name="Other", label="Other（其他）營收", period="FY2025（2026年3月期）實績", value=1414.633, unit="¥B", source=K4Q)],
                   sublines=[dict(parent="Energy", labels=["子列：實體 AI（車用電池）營收", "子列：產業與民生電池（含資料中心儲能）營收", "子列：能源分部內消去與其他 營收"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）"],
                   note="官方報告分部六個（Smart Life、HVAC & CC、Electric Works、Connect、Industry、Energy）加 Other；Automotive 於 FY2024 底出售，FY2025 起不再是報告分部。Energy 之下的實體 AI 分部（車用電池）與產業與民生電池為命題拆分：FY2025 產業與民生 544.2、車用 434.1 為公司統合報告書實績；FY2026 產業與民生 823 為公司 5 月預測，車用＝Energy 10 月預測 − 產業與民生；PL 頁三情境另有「檢查：能源子列合計 − 能源分部」核對列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    _d = lambda v: v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v)
    tp, up = g(f"B{VR['tp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['sum'])))} | {f0(g(chr(66+i)+str(VR['seg_pai'])))} | {f0(g(chr(66+i)+str(VR['dcfs'])))} | {f0(g(chr(66+i)+str(VR['sotp'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    segtab = "\n".join(f"| {V[f'A{VR['tab_' + k]}'].value} | {V[f'B{VR['tab_' + k]}'].value:,.0f} | {V[f'C{VR['tab_' + k]}'].value*100:.1f}% | {V[f'D{VR['tab_' + k]}'].value} | "
                       + (f"{V[f'E{VR['tab_' + k]}'].value*100:.2f}%" if k == "pai" else f"{V[f'E{VR['tab_' + k]}'].value:.1f} 倍") + f" | {V[f'F{VR['tab_' + k]}'].value} |"
                       for k in ("sl", "hvac", "ew", "con", "ind", "ic", "pai", "oth"))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f0(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gate_txt = ("收支關卡（情境 B）在下列 " + str(len(gneg)) + " 個單一輸入案例轉為負值：" + "；".join(f"{c['drv']}（{c['gate']:,.0f}）" for c in gneg) + "。") if gneg else "全部單一輸入案例的收支關卡（情境 B）都為正。"
    w9 = [c for c in sens['cases'] if c['drv'].startswith("WACC＝9%")][0]
    npc = [c for c in sens['cases'] if c['drv'].startswith("Smart Life 與 HVAC 折現率加碼皆為 0")][0]
    YS = range(2023, 2033)
    pi = "、".join(f"{lab.split('（')[0]} {inv(k):.1f}" for k, lab, _f, _s in PEERS_IND)
    pb_ = "、".join(f"{lab.split('（')[0]} {inv(k):.1f}" for k, lab, _f, _s in PEERS_BAT)
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    mults = "、".join(SEGZ[k] + " " + format(V["C" + str(VR["mult_" + k])].value, ".1f") for k in PERP)
    tvok = g(f"B{VR['tvok']}")
    txt = f"""# physical_ai/panasonic — Panasonic Holdings パナソニック（6752.T）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

東證 Prime 上市（亞太掛牌）；3 月決算（IFRS）。**年度標籤：本模型 FY2026＝2027年3月期（2026-04-01～2027-03-31），公司自稱 FY2027**；FY2025＝2026年3月期（最新實績）。所屬線：線 6 共用零組件（電池；`physical_ai/lines/components/`）與線 2 智慧車（Tesla 交付；`physical_ai/lines/smart_car/`）。本 README 的數字由 `build_panasonic.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 多角化與評等由誰決定（先讀）
{RD['A7'].value}

- 實體 AI 分部＝能源事業的車用電池（北美圓柱電池，公司說明資料只稱「策略客戶」，媒體報導為 Tesla）。公司每年在 Panasonic Energy 統合報告書揭露車用與產業民生的營收和調整後營業利益：FY2025 實績車用 434.1、−11.9（含 IRA），產業民生 544.2、83.7。FY2026 產業民生用公司 5 月預測 823、132；車用＝10 月能源預測 1,441、200 減去它，為 618、68（Derived；10 月上修後的拆分未找到）。550（FY2025 322）是產業民生裡 DC Power Solutions 事業部（資料中心為主）的營收。
- 車用電池的獲利大部分是 IRA 45X：FY2026 公司預測能源調整後營業利益 200 中 133 是 45X（Interested-party），扣掉 45X 與產業與民生利益後，車用電池本身約 −10.5% 利益率（Derived）。**不要把本評等讀成實體 AI 前景的判斷**。

## IRA 45X 的處理（第六批補充第 2 節）
- 金額：FY2026 以公司預測 133（十億日圓）為錨，換算每 GWh 2.89；FY2027 起＝北美出貨 GWh × 每 GWh 抵減 × 法定比例 × 實拿比例。
- 法定時程（美國國會研究處 IF12809，2026-10-20 版；Verified）：電池芯 35 美元／kWh；2030 年 75%、2031 年 50%、2032 年 25%、2033 年起歸零；P.L. 119-21（2025）未改電池元件時程，但新增外國實體限制。會計年度以 9／3 月數加權（FY2029 93.75%、FY2030 68.75%、FY2031 43.75%、FY2032 18.75%）。
- 133 已是與客戶分享後的金額：說明資料第 26 頁「Half of total tax credit amount recorded in adjusted OP, assuming effective use of credit with customers」。
- 區間：實拿比例 `ira_cap` 基準 1.00、低 0.60（外國實體限制或分享比例上升）、高 1.10；情境不另分。45X 不課稅：第 26 頁「IRA tax credit is a non-taxable income」；PL（所得稅、FCFF）與 DCF 頁都只對扣 IRA 的利益課稅，稅率用扣 IRA 後的隱含稅率 27.3%（160 ÷ (720 − 133)）。**終值不含 45X**（DCF 頁終值只用扣 IRA 的營業利益）。情境 B 中 IRA 現值每股約 {g(f"B{VR['ira_ps']}"):,.0f} 日圓（已扣控股折價）。

## 分部表（情境 B；Val 頁）
| 分部 | 分部價值（十億日圓） | 占分部價值合計 | 方法 | 倍數或折現率 | 標記 |
|---|---|---|---|---|---|
{segtab}

分部價值合計 {g(f"C{VR['sum']}"):,.0f}；控股折價 {g(f"C{VR['disc']}"):,.0f}（{inv('hold_disc'):.0%}，Assumed，區間 0–30%）；淨現金（現金＋三個月以上定存 − 有息借款 − 租賃負債）{g(f"C{VR['nc']}"):,.0f}；權益法投資（帳面）{g(f"C{VR['inv']}"):,.0f}；少數股東權益（帳面）{g(f"C{VR['mi']}"):,.0f}；股權價值 {g(f"C{VR['eq']}"):,.0f}（十億日圓）。

## 修正紀錄（12 月 25 日，v0.2）
- 目標價由「只用分部加總、其中四個分部用永續法」改為整家 DCF 與分部加總各半。永續法是現金流折現的變形，不是獨立的第二種方法。
- Electric Works 與 Connect 改用 ABB、三菱電機、富士通、NEC 的企業價值對稅後營業利益倍數；Smart Life、HVAC & CC 沒有合用的同業，仍用永續法。
- 分部利益改乘目標時點往後 12 個月（原本只用 FY2027）；淨現金推到目標時點（整家 DCF 本來就有算，分部加總漏掉）。
- 整家 DCF 與分部加總原本差距很大，主因是控股折價、淨現金沒有推到同一天、只用 FY2027 利益，以及永續法倍數沒有反映 FY2028 以後的利益改善；拆解見 Recon 頁。
- 控股折價 10% 沒有找到可引用的統計，標為假設，區間放寬到 0–30%；**折價約 {next((r['val'] for r in revs if r['key'] == 'hold_disc' and '+25%' in r['label'] and not isinstance(r['val'], str)), float('nan')):.0%} 評等就翻回中立**。IRA 45X 假設複查後不變。
- 能源事業拆分改用公司揭露的實績與 5 月預測：產業民生 FY2026 營收 700 → 823、利益率 12% → 16%；車用扣 45X 後的虧損由 −2% 改為 −10.5%。
- 整家 DCF 扣掉無形資產投資（營收 1.2%，0.5–1.9%，Assumed）與新增租賃（0.7%，Derived）：折舊攤銷含這兩項，原本只扣有形資本支出。
- 整家 DCF 的營業利益剔除權益法損益（權益法投資已以帳面另加，原本重複計算）。
- 其他收益費用每年 −50 → −70（近四年中位數）。
- 電池同業寧德時代改讀其 v0.2 模型（FY2027 核心營業利益 1,018→858 億人民幣，倍數上升）；LG Energy Solution v0.1.1 數值不變。
- β 第二來源與同業 SMC、Nidec 改讀各模型現行版；ABB、富士通、NEC 換到 12 月 23 日收盤，ABB 的瑞郎匯率接每週換價。
- 現價隱含控股折價改在同一天比較（現價加計一年股東要求報酬、扣股利）。

## 未找到與限制（先讀）
- **Electric Works 與 Connect**：ABB、三菱電機、富士通、NEC 四家 EV/NOPAT，中位數 {inv('evw_med'):.1f} 倍；四家股價都隨每週收盤更新，三菱電機以賣方共識淨利換成同一年度。日立沒有取得同口徑利益。
- **仍用永續法的分部**：Smart Life、HVAC & CC。永續法 EV/NOPAT＝(1 − g ÷ RONIC) ÷ (WACC＋加碼 − g)（g、RONIC、加碼為 Assumed）；兩個永續法分部與兩個同業倍數分部的採用倍數（情境 B）：{mults} 倍。無加碼時零成長倍數＝1 ÷ WACC 約 14 倍，對 FY2025 虧損的 Smart Life 偏高，故 Smart Life 加碼 2pt、HVAC & CC 加碼 1pt（新增的 Assumed；Sens 頁各有加碼 0 的低案）。**兩者都不加碼時加權目標價 {f0(npc['tp'])} 日圓（{pc(npc['tp'] / inv('px') - 1)}），估值評等 {npc['rt']}。**同業對照：三菱電機 6503.T（{_d(inv('px_date'))} 收盤 {NOW['6503.T']:,.0f}）EV/NOPAT {inv('px_melco'):.1f} 倍（公司 2027年3月期預測調整後營業利益 710 × (1 − 28%)；同口徑 P/E {NOW['6503.T']/227.20:.1f} 倍，EPS 227.20 為公司預測）（已納入上面四家）；美的集團 P/E {inv('px_midea'):.1f} 倍。
- **估值口徑（v0.1 核對後更正）**：分部價值一律為企業價值（NOPAT × EV/NOPAT 或 DCF），淨負債在集團層級扣一次。初稿 Industry 與產業與民生電池用股權口徑 P/E 再扣淨負債，口徑不一致，已改為同業 EV/NOPAT。
- **Industry 同業**（EV/NOPAT，FY2027 情境 B；企業價值以 {_d(inv('px_date'))} 收盤計，扣現金與非營業投資、加有息負債與非控制權益，數字取自各同業模型成品）：FA 類 3 家（{pi}），中位數 {inv('evx_med_ind'):.2f} 倍；電子零組件同業 Murata、TDK、Omron 收盤檔無報價（報價日未取得），Yaskawa 有報價但本專案模型無同口徑利益，皆不納入。Panasonic Industry 以電容、電子材料為主，同業代表性有限。
- **電池同業**（產業與民生電池用，EV/NOPAT）：{pb_}（Samsung SDI 扣三星顯示持股市值 80%、加回非控制權益），中位數 {inv('evx_med_bat'):.2f} 倍；三家為 12 月決算（2027 曆年，與本模型 FY2027 差一季）、以電動車電池為主；LG Energy Solution 為獲利低基期。同業利益皆為法定財報口徑（非 Non-GAAP），相對倍數係數 1.00。
- **未找到**：10 月上修後能源事業的車用／產業民生拆分；取得無形資產的金額；FY2023（2024年3月期）的新口徑分部；FY2023 折舊攤銷；Panasonic 第二個 5 年 β 來源（改用日本同業模型 β 中位數作 Analogy 第二來源；TradingView 1 年 β 1.64 只作敏感度高案）；權益法損益的上半年原文（核對者讀值 5.1）；權益法投資的持股明細；權益法投資收到的現金股利（收支關卡未計入）；賣方逐年共識 EPS；Tesla 的 Panasonic 電池份額。
- **資料口徑**：歷史損益、分部、現金流與 2026-09-30 財務狀態表、股數皆為公司決算短信原文數字；分部通期預測與 IRA、GWh 來自說明資料（六分部預測營收合計 8,406，官方表另列 Other／Eliminations −6.0，合計 8,400）。有息借款 1,347.4 為帳面值（面額未單列）；補充資料有息負債 1,591.4＝借款＋租賃 244.0（已調和）。受限現金財報未單列。
- **折舊與資本支出**：FY2026 為公司預測（折舊 420、資本支出 520）；FY2027 起為比率假設。{gate_txt}
- **終值假設**（DCF 標準規格第 4 節）：車用電池 DCF {tvok}。
- **WACC 9% 時的評等**（第五批補充第 4 節）：加權目標價 {f0(w9['tp'])} 日圓（{pc(w9['tp'] / inv('px') - 1)}），估值評等 {w9['rt']}。
- rf、CRP 沿用較早取值（跨模型一致，逾期）。賣方平均目標價 {f0(inv('cons_tp'))}（17 位，11 月 27 日頁面，當時股價 2,895.5）只作對照。股價 2026-11-20 單日 −10.9%（全球 AI 與半導體股大跌當週，屬實）。公司檔案中的外部數字未經本模型查核，不作依據。
- **Comparable 取用年度**：同業倍數分子為 {_d(inv('px_date'))} 收盤的企業價值，分母為 2028 年 3 月期（12 月決算者 2027 年）NOPAT；乘 Panasonic 目標時點 {_d(inv('tp_date'))} 往後 12 個月的 NOPAT（FY2027 占 {inv('f12_w'):.0%}，其餘 FY2028）。Nidec 模型的年度標籤為 FY2028。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。

## 第六批補充第 3 節八項的處理
1. 淨現金：現金及約當現金 761.5（財報未單列受限現金）＋三個月以上定存 86.5（現金總額 848.0 − 現金及約當現金，Derived；敏感度低案＝不計）；租賃負債 244.0（流動 58.8＋非流動 185.2，決算短信原文）全額扣除；財報未列可贖回非支配權益；其他金融資產組成不明，不計。
2. 資產負債表與股數用 2026-09-30 公司決算短信原文；股數＝已發行 2,454.74 − 庫藏股 119.64＝2,335.10 百萬股。
3. 持股：權益法投資 523.7 以帳面計（收盤檔沒有對應上市標的；明細未找到）；帳面約為年化權益法損益 10 的 50 倍，敏感度低案 125（盈餘資本化）；非流動其他金融資產 204.5 可能含 FVOCI 權益工具（明細未找到），基準不計、高案計入；權益法損益改為每年 10（5–25）。
4. 權益法投資收到的現金股利：上半年現金流量表未單列（未找到），收支關卡未計入。
5. 同業 EPS 口徑：全部取本專案模型情境 B（法定財報口徑），沒有 Non-GAAP 同業；年度不一致（12 月決算電池同業）已寫明。
6. 歷史 Verified 數字為決算短信原文（營收、成本、毛利、營業利益、稅前、所得稅、淨利、非支配、EPS、資本支出、營業現金流）；FY2025 折舊為補充資料兩列相加，標 Derived；年度對照：FY2025＝2026年3月期（公司稱 FY2026）。
7. Sources 頁與 README 由建置程式依最終數字產生。
8. 終值自洽：車用電池 DCF 與整家 DCF 各情境都有檢查列；45X 於終值歸零，終值只用扣 IRA 的營業利益。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價為模型 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍；公司 FY2026 調整後營業利益預測已上修兩次（600 → 650 → 780），上修來自 Industry（AI 伺服器）、能源（資料中心電池與 45X）。**結論主要建立在 Assumed 與 Derived 輸入上**：電機與資訊服務同業倍數未調整差異、Smart Life 與 HVAC 的永續成長率與 RONIC、控股折價、各分部 FY2032 利益率與 FY2027 起的成長率；公司預測本身是 Interested-party。

## 估值（評價日 2026-09-30；目標時點 {_d(inv('tp_date'))}）
| 情境 | 分部價值合計（十億日圓） | 其中車用電池 | 整家 DCF（日圓） | 分部加總（日圓） | 情境目標價（日圓） | 收支關卡（FY2026–30 FCF 扣股利，¥B） |
|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 日圓**（整家 DCF {g(f"B{VR['dcf']}"):,.0f} 與分部加總 {g(f"B{VR['sotw']}"):,.0f} 各半），現價 {inv('px'):,.0f}，上檔 {pc(up)}，估值評等 **{rt0}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.0f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 折現：{g(f"B{VR['wk']}")}（WACC／ke／g／車用電池折現率）；整家 DCF（標準版 FCFF，占目標價一半）{g(f"B{VR['dcf']}"):,.0f} 日圓。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；現行前瞻 P/E（現價 ÷ FY2026 公司預測淨利每股）{inv('pe_self'):.2f} 倍。

## 營收與標準損益（情境 B，¥B；FY2023–25 實績、FY2026 公司預測、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| Smart Life | {yr('B','seg_sl')} |
| HVAC & CC | {yr('B','seg_hvac')} |
| Electric Works | {yr('B','seg_ew')} |
| Connect | {yr('B','seg_con')} |
| Industry | {yr('B','seg_ind')} |
| 車用電池（實體 AI，命題模組） | {yr('B','s_pai')} |
| 產業與民生電池 | {yr('B','s_ic')} |
| Energy | {yr('B','seg_ene')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 調整後營業利益 | {yr('B','aop')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| IRA 45X | {yr('B','ira')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（日圓） | {yr('B','eps','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |
| 車用電池占合併營收 | {yr('B','paish','{:.1%}')} |

- FY2023 分部為舊口徑（未找到新口徑）；FY2024 含 Automotive（年底出售）；FY2025 車用與產業民生為公司實績，另有分部內消去與其他 5.9。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 永續法倍數的 g 與 RONIC（pg_*、ronic_*）、控股折價（hold_disc） | ABB、三菱電機、富士通、NEC 倍數、日立與大金同口徑利益；分部投入資本揭露 |
| Industry 成長與利益率（indn、indl、mtgt_ind） | Industry 季營收、AI 伺服器用電容與基板材料營收 |
| 產業與民生電池（ic_oth、icn、icl、mtgt_ic、ic_m26） | DC Power Solutions 營收（公司每季說明資料）、產業與民生全部營收（每年統合報告書）、堪薩斯資料中心產線進度 |
| 車用電池（shr_d、mtgt_pai、ira_cap、asp_dec） | 北美出貨 GWh、每季 IRA 金額、Tesla 交付與電池供應商組合 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 2 智慧車 v0.2（`{L2}`）：讀「計算」頁 Tesla 交付三列（低／基準／高 → 情境 C／B／A），會計年度以 9／3 月數加權，驅動北美車用電池出貨 GWh 與 45X。線 2 自己註明 Tesla 交付「應以 Tesla 個股模型為準」，本模型照取線 2。
- 線 6 共用零組件 v0.2（`{L6}`）：說明!A14 寫明不重複合計不含電池，沒有電池市場或單價列可讀；電池單價、份額為本模型自設。
- 與線模型不一致或線模型沒有的自設值：(1) `shr_d`（Panasonic 在 Tesla 電池用量的份額年變動 0%／−3%／−8%）；(2) 車用電池每 GWh 營收與年降幅；(3) IRA 45X 每 GWh 金額與實拿比例。線 4（人形）、線 1（Robotaxi）沒有 Panasonic 供應證據，未讀。
- 多角化比重（實體 AI 分部占營收與占估值、評等由哪個分部決定）列在「對帳」頁末段。

## 檔案
- `build_panasonic.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/panasonic`、`python3 tools/company_html/check_company_html.py physical_ai/panasonic`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`、`bash physical_ai/check_excel_names.sh`。

## 版本紀錄
- v0.2（2026-12-25）：估值方法重做、能源拆分改用公司揭露值，見「修正紀錄」；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {rt0}。
- v0.1.1（2026-12-19）：同業 Nidec 的股數、現金、有息負債與 FY2028 營業利益改讀 Nidec v0.2（FY2027 中間期滾入）；其他輸入不變。
- v0.1（2026-12-07）：初版。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", OUT]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    HTML = OUT[:-5] + ".html"
    for cmd in ([os.path.join(HERE, "gen_html_json.py"), OUT], [os.path.join(ROOT, "tools/company_html/build_company_html.py"), HERE],
                [os.path.join(ROOT, "tools/company_html/check_company_html.py"), HERE], [os.path.join(ROOT, "tools/company_html/check_layout_v13.py"), HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        print("執行", os.path.basename(cmd[0]), "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
