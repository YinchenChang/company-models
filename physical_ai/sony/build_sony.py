# Sony Group 索尼（6758.T）個股模型 v0.2 — AI實體應用 Project（線 6 共用零組件，6B 影像感測；集團主體為遊戲、音樂、電影、娛樂科技）
# 用法：python3 physical_ai/sony/build_sony.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對與 HTML
# 會計年度：3 月決算，IFRS；FY2026＝2026-04-01～2027-03-31（公司稱 FY2026）。金額：十億日圓（¥B）；股數：百萬股；EPS、股價：日圓（2024-10 一拆五之後的口徑）。
# 金融（Sony Financial Group）已於 2025-10-01 部分分拆，自 FY2025 起列停業單位；本模型全部為繼續營業口徑。
# 估值：第五批補充第 2 節「大型集團：分部估值併回集團」——實體 AI 分部（I&SS 之下的車用與工業用影像感測）用自己的 DCF；
#       其他分部用純業務同業倍數（收盤檔有報價者），收盤檔沒有同業者以永續法 EV/NOPAT 倍數替代（寫明）；加淨現金與長期投資、扣少數股東權益與控股折價。
#       v0.2：目標價＝整家 DCF 與分部加總各半（原則第 4 節）。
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
NAME = f"{DATE}_Sony個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
K2Q = "公司 Form 6-K：FY2026 第 2 季決算（2026-11-05；分部營收與營業利益、FY2026 通期預測 7 月與 11 月）https://www.sec.gov/Archives/edgar/data/0000313838/000110465926122964/tm2628525d5_6k.htm"
K4Q = "公司 Form 6-K：FY2025 決算說明資料（2026-05；繼續營業口徑 FY2024／FY2025、FY2026 期初預測、Adjusted OIBDA、Sony（不含金融）資產負債）https://www.sec.gov/Archives/edgar/data/0000313838/000110465926057456/tm2613222d2_6k.htm"
SAI = "stockanalysis.com Sony Group 年度損益摘要（資料商；頁面 2026-11-27；營收、毛利為繼續營業口徑，淨利含停業單位）https://stockanalysis.com/quote/tyo/6758/financials/"
SAB = "stockanalysis.com Sony Group 資產負債表（資料商轉錄 2026-06-30 季報；法定申報原文未直接讀取）https://stockanalysis.com/quote/tyo/6758/financials/balance-sheet/"
SAS = "stockanalysis.com Sony Group statistics（資料商；頁面報價日 2026-10-20，價 3,937）https://stockanalysis.com/quote/tyo/6758/statistics/"
YHO = "Yahoo Finance 6758.T 統計頁（頁面報價日不明，為一拆五前價格，較舊）https://finance.yahoo.com/q?s=6758.T"
EET = "EE Times Japan：ソニー半導体 FY2026 第 2 季（2026-11-05）https://eetimes.itmedia.co.jp/ee/spv/2611/05/news085_2.html"
MYN = "マイナビ TECH+：I&SS 事業說明會（2025-06-16；車載影像感測器份額 FY2024 37%、FY2026 目標 43%）https://news.mynavi.jp/techplus/article/20250616-3353314/"
K2B = "公司 Form 6-K：FY2026 第 2 季（2026-11；2026-09-30 連結財務狀態表、股數、權益法投資、其他非流動金融資產）https://www.sec.gov/Archives/edgar/data/0000313838/000110465926122935/tm2628525d4_6k.htm"
SFGQ = "stockanalysis.com Sony Financial Group 8729 statistics（資料商；頁面報價日 2026-10-26，143 日圓、6.71 億股；另有 2026-09-25 收盤 162.3 日圓；8729 不在收盤檔，報價日與現價日不同）https://stockanalysis.com/quote/tyo/8729/statistics"
SFGJ = "SFG 適時開示（2026-06-25；主要股東異動，基準日 2026-03-31）https://www2.jpx.co.jp/disc/87290/140120260625579412.pdf"
PNB = "panabee：Sony 完成金融事業部分分拆（2025-10；保留 SFGI 普通股 16.40%，改採權益法）https://www.panabee.com/news/sony-completes-financial-services-spin-off-deconsolidation-triggers-1-4-trillion-yen-acc"
PANA = "Panasonic 官網：FY2027 第 2 季重點（2026-10-30；FY2027 淨利預測 5,400 億日圓）https://news.panasonic.com/global/stories/19173"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
JGB10 = "日本財務省 國債金利情報 10 年：2026-11-02 2.817%（與本專案 Nabtesco、Fanuc、川崎重工等日本模型同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
L6 = "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx"
CLOSES = "physical_ai/data/closes2_20261109_20261120.csv"


# ---------------- 線 6 讀數（情境頁；以鍵與情境欄取數） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L6), data_only=True)
    ws = wb["情境"]; out = {}
    for r in range(1, ws.max_row + 1):
        k, lab = ws.cell(r, 1).value, ws.cell(r, 3).value
        if k in ("CAM", "CAMV", "FAS") and lab in ("低", "基準", "高"):
            sect = "mkt" if r < 66 else "qty"
            out[(k, sect, lab)] = (r, {2026 + j: ws.cell(r, 4 + j).value for j in range(7)})
    wi = wb["輸入"]; dec = None
    for r in range(1, wi.max_row + 1):
        if wi.cell(r, 1).value == "CAMV" and wi.cell(r, 3).value == "美元/顆":
            dec = (r, wi.cell(r, 7).value, wi.cell(r, 8).value, wi.cell(r, 9).value)
    return out, dec
LV, LDEC = line_vals()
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

def live(sym, anchor):
    """敏感度低／高用的最新收盤（由 build_with_px.py 提供；沒有就用錨點）。只影響低／高，基準值由換價掛鉤更新。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if not f or not os.path.exists(f): return anchor
    import csv
    return next((float(x["close"]) for x in csv.DictReader(open(f, encoding="utf-8")) if x["symbol"] == sym), anchor)

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

# 官方報告分部：(鍵, 英文名, 中文, FY2026 11 月預測營收, FY2026 11 月預測營業利益, FY2025 營收, FY2025 營業利益, FY2024 營收, FY2024 營業利益)
SEG = [("gns", "Game & Network Services", "遊戲與網路服務", 4830.0, 700.0, 4685.7, 463.3, 4670.0, 414.8),
       ("mus", "Music", "音樂", 2300.0, 445.0, 2120.1, 447.0, 1842.6, 357.3),
       ("pic", "Pictures", "電影", 1760.0, 200.0, 1499.3, 104.9, 1505.9, 117.3),
       ("ets", "Entertainment, Technology & Services", "娛樂科技與服務", 2250.0, 150.0, 2260.5, 158.6, 2409.3, 190.9),
       ("iss", "Imaging & Sensing Solutions", "影像與感測解決方案", 2120.0, 450.0, 2151.5, 357.3, 1799.0, 261.1)]
SEGN = {k: f"{e}（{z}）" for k, e, z, *_ in SEG}
SEGZ = {k: z for k, e, z, *_ in SEG}
SEGE = {k: e for k, e, z, *_ in SEG}

sec("A. FY2026（2027年3月期）錨點：公司 11 月通期預測（2026-11-05 上修；Interested-party）")
for k, e, z, rv, op, *_ in SEG:
    inp(f"guid_{k}", f"公司預測：FY2026 {e} 營收（報告分部）", "¥B", None, rv, None, "Interested-party", K2Q + f"：{e} FY2026 11 月預測營收 {rv:,.0f}", "7 月預測與 FY2025 實績見 Q 頁", CO)
for k, e, z, rv, op, *_ in SEG:
    inp(f"guid_op_{k}", f"公司預測：FY2026 {e} 營業利益", "¥B", None, op, None, "Interested-party", K2Q + f"：{e} FY2026 11 月預測營業利益 {op:,.0f}", "", CO)
inp("guid_op_oth", "公司預測：FY2026 全部其他與公司費用（含消去）營業利益", "¥B", None, -75.0, None, "Interested-party", K2Q + "：All Other, Corporate and elimination −75（7 月 −80）", "", CO)
inp("guid_rev", "公司預測：FY2026 合併營收", "¥B", None, 13000.0, None, "Interested-party", K2Q + "：13,000（7 月 12,500；FY2025 實績 12,479.6）", "", CO)
inp("guid_op", "公司預測：FY2026 合併營業利益", "¥B", None, 1870.0, None, "Interested-party", K2Q + "：1,870（7 月 1,720；5 月期初 1,600）", "", CO)
inp("guid_pbt", "公司預測：FY2026 稅前利益", "¥B", None, 1860.0, None, "Interested-party", K2Q + "：1,860（7 月 1,710）", "", CO)
inp("guid_ni", "公司預測：FY2026 歸屬母公司淨利", "¥B", None, 1330.0, None, "Interested-party", K2Q + "：1,330（7 月 1,210）", "", CO)
inp("guid_ocf", "公司預測：FY2026 營業活動現金流", "¥B", None, 1600.0, None, "Interested-party", K2Q + "：營業活動現金流 1,600（5 月 1,500）", "FY2025 實績 1,966.3、FY2024 1,971.3（" + K4Q + "）", CO)
inp("divd_fy26", "FY2026 每股股利（中間 17.5＋期末 17.5；公司預定）", "¥", None, 35.0, None, "Interested-party", K2Q + "：年間 35 日圓（FY2025 25 日圓）", "", CO)
inp("g_anc", "FY2026 實績相對公司預測（營收、營業利益、淨利同比例）", "%", -0.03, 0.0, 0.03, "Assumed", "基準＝公司 11 月預測；第 2 季營業利益 622.3（年增 45%）", "年度於 2027-03-31 結束；低／高 ±3%")
inp("gm_fy26", "FY2026 毛利率（毛利 ÷ 營收）", "%", 0.30, 0.315, 0.33, "Assumed", "FY2024 29.3%、FY2025 31.2%（資料商毛利 ÷ 公司營收；" + SAI + "）", "只決定營業成本與營業費用的拆分；營業利益由分部加總，不受本列影響")
inp("oth_g", "全部其他（All Other）營收年增（FY2026 起每年）", "%/年", -0.05, 0.0, 0.05, "Assumed", "FY2024 96.3、FY2025 89.1（" + K4Q + "）", "規模小，持平")

sec("B. 命題模組：實體 AI 子列＝車用影像感測器＋機器人與 Robotaxi 影像感測器＋工業與社會基礎設施感測器（I&SS 之下；公司不揭露金額）")
for nm, key, row_k, sect, unit, note in (("全部輕型車車用相機需求（萬顆）", "camv", "CAMV", "qty", "萬顆", "線 6 情境頁 B 段 CAMV（每車 2–5 顆的全部輕型車相機）"),
                                         ("機器人與 Robotaxi 相機需求（萬顆）", "cam", "CAM", "qty", "萬顆", "線 6 情境頁 B 段 CAM（人形、AMR、Robotaxi）"),
                                         ("工業感測與機器視覺市場（百萬美元）", "fas", "FAS", "mkt", "百萬美元", "線 6 情境頁 A 段 FAS（五線歸因：工業機器人、人形等拉動的感測與視覺內容）")):
    for y in range(2026, 2033):
        for s in SC:
            r_, ser = LV[(row_k, sect, LSC[s])]
            v = fy_w(ser, y)
            inp(f"{key}_fy{str(y)[2:]}_{s}", f"情境 {s}：{nm} FY{y}（線 6；{LSC[s]}情境，會計年度加權）", unit, None, round(v, 6), None, "Derived",
                f"{L6} 情境!D{r_}:J{r_}（鍵 {row_k}，{LSC[s]}）；FY{y}＝0.75 × CY{y}＋0.25 × CY{y + 1}" + ("（CY2033 以 CY2031→2032 成長率外推）" if y == 2032 else ""), note)
inp("asp_dec", "影像感測器單價年降幅（讀線 6 車用相機單價年降幅，基準）", "%/年", LDEC[1], LDEC[2], LDEC[3], "Derived", f"{L6} 輸入!G{LDEC[0]}:I{LDEC[0]}（CAMV 年降幅低／基準／高）", "線模型是相機模組單價；本模型假設感測器單價同幅下降")
inp("asp_auto", "車用影像感測器單價 FY2026（美元／顆）", "美元", 4.0, 6.0, 9.0, "Assumed", "未找到公開單價；車用相機模組單價線 6 為 25 美元（Assumed），感測器約占模組兩到三成", "區間寬；決定實體 AI 子列規模，不影響 I&SS 分部合計（FY2026 由公司預測錨定）")
for s, v, lo, hi, note in (("A", 0.43, None, None, "樂觀：達到公司 FY2026 目標 43%（" + MYN + "；Interested-party）"),
                           ("B", 0.38, 0.33, 0.43, "基準：FY2024 37%（公司說法）略升；豪威（OmniVision）、onsemi 為主要對手"),
                           ("C", 0.33, None, None, "保守：份額流失到豪威與中國廠")):
    inp(f"shr_auto_{s}", f"情境 {s}：Sony 車用影像感測器金額份額（FY2026 起）", "%", lo, v, hi, "Assumed", note, "公司說法為 FY2024 37%、FY2026 目標 43%（" + MYN + "）")
for s, v, lo, hi in (("A", 0.06, None, None), ("B", 0.03, 0.0, 0.06), ("C", 0.0, None, None)):
    inp(f"cam_up_{s}", f"情境 {s}：每車相機數年增（FY2027 起，ADAS 升級；本模型自設）", "%/年", lo, v, hi, "Assumed",
        "線 6 車用相機需求假設每車用量固定（2／3／5 顆），只隨輕型車銷量變動", "自設值，與線模型不一致：ADAS 與自駕使每車相機數上升（見對帳頁）")
inp("asp_rbt", "機器人與 Robotaxi 用影像感測器單價 FY2026（美元／顆）", "美元", 6.0, 10.0, 15.0, "Assumed", "未找到；Robotaxi 長距與高解析感測，線 6 相機模組價格乘數 Robotaxi 1.5（Assumed）", "")
inp("shr_rbt", "Sony 在機器人與 Robotaxi 影像感測器的份額", "%", 0.25, 0.40, 0.55, "Assumed", "未找到；線 6 份額頁 Sony 份額「未取得」", "")
inp("ind_fy26", "工業與社會基礎設施感測器營收 FY2026（I&SS 之下；公司不揭露）", "¥B", 60.0, 100.0, 150.0, "Assumed", "未找到：公司不揭露 I&SS 用途別金額；以 I&SS 營收約 3–7% 設定", "FY2027 起依線 6 工業感測與機器視覺市場（FAS）情境成長率")
inp("fx_usd", "美元兌日圓（換算實體 AI 子列）", "¥/US$", 140.0, 159.707, 170.0, "Verified", YCL + "：JPY=X 2026-11-20 收盤 159.707", "公司 FY2026 假設約 150（期初）；只影響實體 AI 子列與其他 I&SS 的拆分")
for s, v, lo, hi, note in (("A", 0.18, None, None, "樂觀：接近 I&SS 分部利益率（FY2026 預測 21%）"),
                           ("B", 0.12, 0.06, 0.18, "基準：車用感測器規模較小、認證成本高，低於分部平均"),
                           ("C", 0.06, None, None, "保守：價格競爭")):
    inp(f"pai_m_{s}", f"情境 {s}：實體 AI 子列營業利益率", "%", lo, v, hi, "Assumed", note, "公司不揭露用途別利益（未找到）")
inp("pai_s2c", "實體 AI 子列銷售對投入資本比（再投資＝營收增量 ÷ 本比）", "x", 0.8, 1.2, 2.0, "Assumed", "影像感測器屬資本密集（I&SS FY2025 Adjusted OIBDA 658.8 − 營業利益 357.3 ＝ 折舊攤銷約 301.5，Derived）", "")
inp("pai_prem", "實體 AI 子列折現率加碼（相對集團 WACC）", "pt", 0.0, 0.01, 0.03, "Assumed", "車用與機器人需求的不確定性高於集團平均", "")
inp("paix", "實體 AI 子列營收水準乘數（FY2027 起，三情境同動；反解與敏感度用）", "x", 0.5, 1.0, 2.0, "Assumed", "基準 1.00", "不是預測，只用於顯示結論對實體 AI 的依賴程度")

sec("C. 各分部營收年增（FY2027 與 FY2028–FY2032 兩段）")
GTXT = {
    "gnsn": ("FY2027", "gns", (0.06, 0.02, -0.05), (-0.03, 0.06), "FY2026 預測 +3.1%（4,685.7 → 4,830）；第 2 季營收 +9%、營業利益 +83%；PlayStation 9 月月活躍帳號 1.27 億（+7%）"),
    "gnsl": ("FY2028–FY2032", "gns", (0.05, 0.03, 0.0), (0.0, 0.05), "主機世代循環與網路服務；無公司中期數字（未找到）"),
    "musn": ("FY2027", "mus", (0.08, 0.05, 0.01), (0.01, 0.08), "FY2026 預測 +8.5%；FY2025 +15.1%"),
    "musl": ("FY2028–FY2032", "mus", (0.07, 0.05, 0.02), (0.02, 0.07), "串流訂閱與版權；無公司中期數字（未找到）"),
    "picn": ("FY2027", "pic", (0.03, -0.03, -0.10), (-0.10, 0.03), "FY2026 預測 +17.4%（第 2 季 +48%，片單集中）；高基期"),
    "picl": ("FY2028–FY2032", "pic", (0.04, 0.025, 0.0), (0.0, 0.04), "片單循環；無公司中期數字（未找到）"),
    "etsn": ("FY2027", "ets", (0.01, -0.02, -0.06), (-0.06, 0.01), "FY2026 預測 −0.5%；FY2025 −6.2%（電視、相機、手機）"),
    "etsl": ("FY2028–FY2032", "ets", (0.01, -0.01, -0.04), (-0.04, 0.01), "硬體成熟；無公司中期數字（未找到）"),
    "issn": ("FY2027", "isso", (0.10, 0.04, -0.06), (-0.06, 0.10), "其他 I&SS（手機、相機用影像感測器等）：FY2026 I&SS 預測 −1.5%；第 2 季 −6%（手機感測器數量減少，智慧手機市場約兩成衰退）"),
    "issl": ("FY2028–FY2032", "isso", (0.07, 0.04, 0.0), (0.0, 0.07), "大尺寸化與與台積電合資的次世代感測器（2029 年量產，" + EET + "）"),
}
GW = {"gns": SEGZ["gns"], "mus": SEGZ["mus"], "pic": SEGZ["pic"], "ets": SEGZ["ets"], "isso": "其他 I&SS（實體 AI 以外）"}
for f, (yl, who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{GW[who]}營收年增 {yl}", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 3–8pt 設定", "")
inp("elim_r", "公司與消去營收 ÷（五分部＋全部其他）營收（FY2027 起，負向）", "%", 0.023, 0.026, 0.029, "Derived",
    "FY2024 −288.3 ÷ 12,323 ＝ 2.3%、FY2025 −326.6 ÷ 12,806 ＝ 2.6%、FY2026 預測隱含 −349 ÷ 13,349 ＝ 2.6%（" + K4Q + "；" + K2Q + "）", "")

sec("D. 損益結構（IFRS；分部營業利益 → 合併營業利益）")
MT = {"gns": ((0.17, 0.145, 0.11), (0.11, 0.17), "FY2024 8.9%、FY2025 9.9%、FY2026 預測 14.5%"),
      "mus": ((0.21, 0.195, 0.17), (0.17, 0.21), "FY2024 19.4%、FY2025 21.1%、FY2026 預測 19.3%"),
      "pic": ((0.12, 0.09, 0.06), (0.06, 0.12), "FY2024 7.8%、FY2025 7.0%、FY2026 預測 11.4%"),
      "ets": ((0.075, 0.065, 0.04), (0.04, 0.075), "FY2024 7.9%、FY2025 7.0%、FY2026 預測 6.7%"),
      "iss": ((0.24, 0.21, 0.15), (0.15, 0.24), "其他 I&SS 利益率；I&SS 分部 FY2024 14.5%、FY2025 16.6%、FY2026 預測 21.2%")}
for k, (vs, rng, note) in MT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        nm = "其他 I&SS（實體 AI 以外）" if k == "iss" else SEGZ[k]
        inp(f"mtgt_{k}_{s}", f"情境 {s}：{nm} FY2032 營業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed",
            (note + "（分部營業利益 ÷ 分部營收，Derived；" + K4Q + "；" + K2Q + "）") if s == "B" else "A／C 以歷史區間上下緣設定", "")
inp("corp_op", "全部其他與公司費用（含消去）營業利益（FY2027 起每年）", "¥B", -120.0, -80.0, -50.0, "Assumed", "FY2024 −64.8、FY2025 −83.5、FY2026 預測 −75（" + K4Q + "；" + K2Q + "）", "含 Sony Honda Mobility 等新事業費用")
inp("madj", "FY2027 起各分部營業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed", "合併營業利益率 FY2024 10.6%、FY2025 11.6%、FY2026 預測 14.4%", "基準 0；±1pt")
inp("gm_fc", "毛利率（FY2027 起；只決定拆分）", "%", 0.30, 0.315, 0.33, "Assumed", "同 FY2026", "營業利益由分部加總，不受本列影響")
inp("nonop", "業外：金融損益與其他淨額（FY2027 起；稅前利益 − 營業利益）", "¥B", -40.0, -10.0, 20.0, "Assumed",
    "FY2024 +66.6、FY2025 −25.1（稅前 − 營業利益，Derived）、FY2026 預測 −10（1,860 − 1,870）", "")
inp("tax_w", "有效稅率（FY2027 起；NOPAT 亦用）", "%", 0.24, 0.27, 0.30, "Assumed", "FY2024 19%、FY2025 26%（公司揭露，" + K4Q + "）；FY2026 預測隱含約 27%（(1,860 − 1,330 − 20) ÷ 1,860，Derived）", "日本法定實效約 30.6%")
inp("nci_fc", "非支配股東損益（FY2026 起每年）", "¥B", 10.0, 20.0, 35.0, "Assumed", "FY2024 約 20.6、FY2025 約 21.7（稅前 − 稅率 × 稅前 − 淨利，Derived；稅率為公司四捨五入值，誤差約 ±7）", "公司未給預測")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2026 起）", "%", 0.05, 0.06, 0.07, "Derived", "FY2025 分部 Adjusted OIBDA 合計 2,333.6 − 分部營業利益 1,531.1 ＝ 802.5（6.4%）；FY2026 期初預測隱含 630（5.1%）（" + K4Q + "）", "Adjusted OIBDA 為公司非 IFRS 指標，口徑可能與現金流量表折舊不同")
inp("fc_cx", "資本支出 ÷ 營收（FY2026 起）", "%", 0.05, 0.06, 0.075, "Assumed", "資本支出未找到；FY2025 投資活動現金流 −784.2（營收 6.3%；含併購與投資，" + K4Q + "）", "影像感測器（熊本新廠、與台積電合資）為主要支出")
inp("fc_wc", "內容製作與營運資金淨投資 ÷ 營收（FY2027 起）", "%", 0.0, 0.02, 0.045, "Assumed",
    "FY2025 隱含約 −0.7%（營業現金流 1,966.3 − 稅後營業利益 1,071 − 折舊 802.5）；FY2026 公司營業現金流預測 1,600 隱含約 4%（Derived）", "電影與遊戲內容投資列在營業現金流；區間寬")
inp("pay_r", "配息率（FY2027 起；股利＝MAX(前一年股利, 配息率 × 歸屬母公司淨利)）", "%", 0.12, 0.16, 0.25, "Assumed", "FY2025 每股 25 日圓 ÷ EPS 171.44 ＝ 15%；FY2026 預定 35 ÷ 公司預測 EPS 約 226 ＝ 15%（Derived）", "只進收支關卡，不進估值；庫藏股買回未建模")

sec("F. 估值輸入（評價日 2026-09-30＝最近取得的資產負債表日；目標時點＝最新收盤日加 12 個月，見 tp_date）")
inp("px", "股價（2026-11-20 收盤）", "¥", None, CL["6758.T"], None, "Verified", YCL + f"：6758.T 2026-11-20 收盤 {CL['6758.T']:,.0f}",
    "未還原股利。2026-11-16 至 11-20 全球 AI 與半導體股大跌（日經 225 當週約 −7.7%），屬實；資料商頁面 2026-10-20 報價 3,937")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日流通股數（2026-09-30：已發行 − 庫藏股）", "百萬股", None, "=5965.3-125.5", None, "Verified", K2B + "：已發行 5,965.3、庫藏股 125.5（百萬股）",
    "第二條路徑：第 2 季歸屬母公司淨利 449.6 ÷ 稀釋 EPS 76.49 ＝ 5,878 百萬股（" + K2Q + "；Derived）；選擇權與 RSU 稀釋未單列（未找到）")
inp("bv_v", "歸屬母公司權益（2026-06-30；資料商）", "¥B", None, 8369.259, None, "Verified", SAB + "：total common equity 8,369,259 百萬日圓", "只用於現價 ÷ 每股淨資產對照（2026-09-30 數字未取用）")
inp("cash_v", "現金及約當現金（2026-09-30）", "¥B", None, 2009.3, None, "Verified", K2B + "：2,009.3", "2026-03-31 為 2,208.9（" + K4Q + "）；7 月音樂事業收購付款")
inp("debt_v", "有息借款（短期＋一年內到期長期＋長期；2026-09-30）", "¥B", None, "=45.9+165.9+1236.0", None, "Verified", K2B + "：短期 45.9、一年內到期 165.9、長期 1,236.0",
    "含 2026-07-15 音樂事業收購承接的有擔保借款 308.7；2026-03-31 公司口徑合計 1,669.7＝借款 1,042.0＋租賃 627.7（已調和，" + K4Q + "）")
inp("lease_v", "租賃負債（流動＋非流動；2026-09-30）", "¥B", None, "=98.0+541.0", None, "Verified", K2B + "：流動 98.0、非流動 541.0", "WACC 的負債只算有息借款與融資租賃（第五批補充第 4 節）")
inp("inv_v", "權益法投資（帳面；2026-09-30；只作對照，不進模型）", "¥B", None, 349.0, None, "Verified", K2B + "：權益法投資 349.0",
    "不含 SFG：2026-06-25 起 Sony 對 SFGI 已無重大影響力，持股改列 FVOCI 權益工具（在其他非流動金融資產 1,341.4 內）；這 1,341.4 還含其他策略持股與非股權項目，明細未取得，模型沒有計入；扣掉 SFG 後全數計入的上限約使上檔加 5 個百分點，評等不變")
CL3 = {}
for _l in open(os.path.join(ROOT, "physical_ai/data/closes3_20261109_20261120.csv")):
    _p = _l.strip().split(",")
    if len(_p) == 4 and _p[2] == "2026-11-20": CL3[_p[0]] = float(_p[3])
YCL3 = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes3_20261109_20261120.csv）"
SFG_PX = CL3["8729.T"]
SFG_SH = 1172.219784   # 百萬股
SFG_NOW = live("8729.T", SFG_PX)
inp("sfg_v", "Sony Financial Group 持股市值（1,172.22 百萬股 × 2026-11-20 收盤；東證 8729）", "¥B", round(SFG_SH * 0.15 / 0.174 * SFG_NOW / 1000, 4), f"={SFG_SH}*{SFG_PX}/1000", round(SFG_SH * 162.3 / 1000, 4), "Verified",
    YCL3 + f"：8729.T 2026-11-20 收盤 {SFG_PX:.2f}；持股 1,172,219,784 股、表決權 17.40%（" + SFGJ + "）",
    "FVOCI 權益工具；分拆時的 16.40% 是對當時已發行股數的比率，買回後表決權升為 17.40%，所以用持股數、不用比率乘最新股數；敏感度低＝處分到表決權 15%，高＝2026-09-25 收盤 162.3 日圓；之後若處分需更新")
inp("px_ntd", "對照：Nintendo 7974.T 2026-11-20 收盤（遊戲同業；倍數見下方遊戲同業列）", "¥", None, CL3["7974.T"], None, "Verified", YCL3, "本列只列股價；倍數計算見遊戲同業列")
inp("px_umg", "對照：Universal Music Group UMG.AS 2026-11-20 收盤（音樂同業；同口徑前瞻 EPS 未取得）", "€", None, CL3["UMG.AS"], None, "Verified", YCL3, "EPS 未取得，未建倍數；只作對照，不進模型")
inp("mi_v", "非支配股東權益（帳面；2026-09-30）", "¥B", None, 453.2, None, "Verified", K2B + "：453.2", "以帳面值扣除（第五批補充第 4 節）")
inp("stub_k", "Stub 期（2026-10 至 2027-03）自由現金流占 FY2026 FCFF 的比例", "x", 0.35, 0.5, 0.65, "Derived", "六個月 ÷ 十二個月；下期現金流季節性未建模", "用於整家 DCF 與淨現金推算")
inp("rf", "無風險利率（日本 10 年期國債）", "%", None, 0.02817, None, "Verified", JGB10, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "日本國家風險溢酬", "%", None, 0.0091, None, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：日本 0.91%（與本專案日本個股同值）", "")
BETA_RAW = (0.81, 0.83)
BETA_B = statistics.median([0.67 * b + 0.33 for b in BETA_RAW])
inp("beta", "β（兩個來源 5 年 β 的 Blume 調整後中位數）", "x", round(BETA_B - 0.3, 6), "=MEDIAN(0.67*0.81+0.33,0.67*0.83+0.33)", round(BETA_B + 0.3, 6), "Derived",
    SAS + "：5 年 β 0.81；" + YHO + "：5 年月β 0.83", "Blume 0.67β＋0.33；第二來源頁面較舊；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt（未查核 Sony 公司債利率）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC（整家 DCF 與實體 AI DCF）", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt；另有 WACC＝9% 案）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴", "")
inp("dps_tgt", "評價日到目標時點之每股股利（最近一次已發放的年度股利：FY2025 25 日圓）", "¥", None, 25.0, None, "Verified", "公司 Form 6-K：FY2025 全年決算每股年度股利 25 日圓", "DCF 標準規格第 3a 節：用最近一次已發放年度股利")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "2026-09-30 → 目標價時點（tp_date）", "")
inp("hold_disc", "控股折價（套用於分部價值合計）", "%", 0.0, 0.10, 0.30, "Assumed", "沒有找到可引用的折價統計；基準 10% 為假設，區間 0–30%", "Sony 為事業子公司由集團直接經營，非純控股；區間取寬")
inp("rel_k", "相對倍數調整係數（套用於 I&SS 同業倍數）", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 Sony I&SS 對同業的同期歷史倍數；第五批補充第 4 節統一口徑）", "第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 分部倍數：其他 I&SS＝影像感測與相機同業 EV/NOPAT（企業價值＝2026-11-20 收盤市值 − 該同業模型淨現金（含長期投資與少數股東權益的處理，依各模型 DCF 頁定義）；÷ 該同業模型情境 B FY2027 NOPAT）；遊戲、音樂、電影、娛樂科技＝永續法 EV/NOPAT（v0.2 起遊戲改用同業倍數）")
# (鍵, 名稱, 收盤, 股數, 換算係數（股價幣別→報表幣別）, 淨現金（報表幣別）, FY2027 NOPAT（報表幣別）, 出處)
PEERS = [("evn_omni", "豪威 OmniVision 603501.SS（影像感測器）", CL["603501.SS"], 1258.78, "1", "=15494+0.5*6535-13444+19.38", 4045.60365189958,
          "physical_ai/omnivision/dist/20261225_豪威集團個股模型_v0.2.xlsx：In 股數 1,258.78、現金 15,494、長期投資 6,535 × 計入 0.5、有息負債 13,444、少數股東權益 −19.38（不含 Stub FCFF）；PL!G33 情境 B FY2027 NOPAT（百萬元人民幣）"),
         ("evn_sunny", "舜宇光學 2382.HK（相機模組）", CL["2382.HK"], 1073.4648, f"{CL['CNY=X']}/{CL['HKD=X']}", "=13464.425", 4436.4366062395,
          f"physical_ai/sunny/dist/20261224_舜宇光學個股模型_v0.2.xlsx：In 股數 1,073.4648；DCF!B10 淨現金與投資 13,464.4（已扣非支配）；DCF!B46 情境 B FY2027 NOPAT 4,436.4（百萬元人民幣；港元 × 美元兌人民幣 ÷ 美元兌港元，兩個匯率接每週換價）"),
         ("evn_largan", "大立光 3008.TW（鏡頭）", CL["3008.TW"], 130.8, "1", "=125139.09+12670-2027", 15416.1264,
          "physical_ai/largan/dist/20261225_大立光個股模型_v0.2.xlsx：In 股數 130.8；DCF!B10 淨現金 125,139.1＋長期投資 12,670 − 少數股東權益 2,027；DCF!B47 情境 B FY2027 NOPAT（百萬元新台幣）"),
         ("evn_lgi", "LG Innotek 011070.KS（相機模組）", CL["011070.KS"], 23.6645022065289, "1/1000", "=-942.544", 717.932375602604,
          "physical_ai/lg_innotek/dist/20261225_LG Innotek個股模型_v0.2.xlsx：In 股數 23.6645（百萬股）；DCF!B10 淨現金 −942.5；DCF!B46 情境 B FY2027 NOPAT（十億韓元）")]
def _nc(x): return eval(x[1:])
PSYM = {"evn_omni": "603501.SS", "evn_sunny": "2382.HK", "evn_largan": "3008.TW", "evn_lgi": "011070.KS"}
def _fx(k): return live("CNY=X", CL["CNY=X"]) / live("HKD=X", CL["HKD=X"]) if k == "evn_sunny" else 1 / 1000 if k == "evn_lgi" else 1.0
PEVK = {k: (live(PSYM[k], p) * sh * _fx(k) - _nc(nc)) / nop for k, _l, p, sh, fx, nc, nop, _s in PEERS}; PEV = sorted(PEVK.values())
for k, lab, p, sh, fx, nc, nop, src in PEERS:
    inp(k, f"EV/NOPAT：{lab}", "x", None, f"=({p}*{sh}*{fx}-({nc[1:]}))/{nop}", None, "Derived", f"2026-11-20 收盤 {p:,.2f}（{YCL}）× 股數 − 淨現金，÷ FY2027 情境 B NOPAT（{src}）",
        "分母口徑：本專案模型情境 B NOPAT（同口徑；不是賣方共識）；Comparable 取用年度 FY2027；淨現金依各同業模型自身定義", OWN)
EV_MED = statistics.median(PEV)
inp("evn_med", "影像感測與相機同業 EV/NOPAT 中位數（4 家；情境 B 用）", "x", round(min(PEV), 4), "=MEDIAN(" + ",".join(k for k, *_ in PEERS) + ")", round(max(PEV), 4), "Derived",
    "4 家中位數；只有豪威是純影像感測器同業，其餘為光學模組與鏡頭，中位數代表性有限", "低＝同業最低（舜宇）；高＝同業最高（大立光）；少於約 8 家不做迴歸。未納入（報價日未取得）：Samsung 005930、onsemi（收盤檔無）")
inp("evn_q1", "同業 EV/NOPAT 第一四分位（情境 C 用）", "x", None, "=QUARTILE({PEER_RNG},1)", None, "Derived", "三情境用倍數區間的低、中、高（第五批補充第 2 節）；4 家第一四分位", "")
inp("evn_q3", "同業 EV/NOPAT 第三四分位（情境 A 用）", "x", None, "=QUARTILE({PEER_RNG},3)", None, "Derived", "4 家第三四分位", "")
PG = {"gns": ((0.025, 0.02, 0.01), 0.15, (0.10, 0.25), "主機平台與網路服務；FY2026 預測營業利益率 14.5%"),
      "mus": ((0.03, 0.025, 0.015), 0.25, (0.15, 0.40), "版權資產、輕資本"),
      "pic": ((0.02, 0.015, 0.005), 0.10, (0.08, 0.15), "片單投資需持續投入"),
      "ets": ((0.005, -0.005, -0.02), 0.10, (0.08, 0.15), "成熟硬體，營收長期下滑")}
for k, (gs, rn, rr, note) in PG.items():
    for s, v in zip(SC, gs):
        inp(f"pg_{k}_{s}", f"情境 {s}：{SEGZ[k]}永續成長率（永續法 EV/NOPAT 用）", "%", (gs[2] if s == "B" else None), v, (gs[0] if s == "B" else None), "Assumed",
            f"缺同口徑的同業倍數，以永續法 EV/NOPAT＝(1 − g ÷ RONIC) ÷ (WACC − g) 代替同業倍數；{note}", "三情境＝倍數區間的高、中、低")
    inp(f"ronic_{k}", f"{SEGZ[k]}新投資報酬率（RONIC；永續法 EV/NOPAT 用）", "%", rr[0], rn, rr[1], "Assumed", f"{note}；未查核分部投入資本", "")
inp("pe_self", "Sony 現行前瞻 P/E（現價 ÷ FY2026 公司預測淨利 ÷ 評價日股數）", "x", None, "=px/(guid_ni/sh_v*1000)", None, "Derived", "資料商 2026-10-20 頁面前瞻 P/E 18.55（價 3,937，賣方 NTM；" + SAS + "）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（22 位；12 月 9 日頁面，第 2 季決算後）", "¥", None, 5087.27, None, "Interested-party", "MarketScreener Sony 共識頁（資料截至 2026-12-09）：平均目標價 5,087.27（22 位）", "只作對照，不進模型", SELL)

# v0.2（12 月 25 日）共用估值列：與另一檔日本多角化模型同一套處理
inp("f12_w", "目標時點往後 12 個月中，落在 FY2027 的比例（其餘為 FY2028）", "x", None, "=(DATE(2028,3,31)-tp_date)/365", None, "Derived", "個股模型原則第 26 條：目標價看 12 個月後，倍數應乘當時的未來 12 個月利益；3 月決算＝FY2027 尾段＋FY2028", "設 1＝修正前口徑（只用 FY2027）")
inp("roll_k", "分部加總的淨現金推到目標時點的比例", "x", 0.0, 1.0, 1.0, "Derived", "1＝加計評價日到目標時點的自由現金流、扣股利（整家 DCF 本來就有算）；0＝修正前口徑（停在 2026-09-30）", "期間利息略過；實體 AI 部分自己的自由現金流已在它的 DCF 內，扣除以免重複")
inp("w_dcf", "整家 DCF 在目標價中的權重（其餘為分部加總）", "x", 0.0, 0.5, 1.0, "Assumed", "個股模型原則第 4 節預設兩法各半；低＝只用分部加總，高＝只用整家 DCF", "修正前＝0（只用分部加總，而其中多數分部是永續法，等於只有一種方法）")
# 遊戲同業（倍數分母＝2028 年 3 月期或 2027 年 NOPAT，是現在往後 12 個月上下）
GP = [("evg_ntd", "任天堂 7974.T（主機平台）", f"=({CL3['7974.T']:.1f}*1152.919/1000-(1553.865+510.023-7.512-87.622))/(431.721*(1-0.26))",
       f"7974.T 2026-11-20 收盤 {CL3['7974.T']:,.1f} × 1,152.919 百萬股 − 淨現金與投資 1,968.8（software_ai/nintendo/dist/20261207_任天堂個股模型_v0.1.xlsx）；分母＝2028 年 3 月期共識營業利益 431.7（27 位；MarketScreener 2026-12-21 頁面）×（1 − 26%）", "用本專案模型的 NOPAT 會是約 36 倍，取較低的共識口徑；只影響第三四分位，不影響中位數"),
      ("evg_cap", "Capcom（遊戲發行）", "=(4424*418.342/1000-(151.634-5.097-9.622))/73.311", "9697.T 2026-11-20 收盤 4424（software_ai/capcom 現行成品 Val 頁）× 418.342 百萬股 − 淨現金 136.9，÷ 本專案模型情境 B 2028 年 3 月期 NOPAT 73.3（software_ai/capcom/dist/20261223_Capcom個股模型_v0.2.1.xlsx）", "股價自 2026-12-26 起接每週換價"),
      ("evg_ban", "萬代南夢宮（遊戲與玩具）", "=(7068*641.546/1000-579.3)/163.047", "7832.T 2026-11-20 收盤 7068（software_ai/bandainamco 現行成品 Val 頁）× 641.546 百萬股 − 淨現金 579.3，÷ 情境 B 2028 年 3 月期 NOPAT 163.0（software_ai/bandainamco/dist/20261223_萬代南夢宮個股模型_v0.1.1.xlsx）", "同上"),
      ("evg_nex", "Nexon（線上遊戲）", "=(3097*781.2/1000-524.3)/89.66", "3659.T 2026-11-20 收盤 3097（software_ai/nexon 現行成品 Val 頁）× 流通股 781.2 百萬股 − 淨現金 524.3，÷ 情境 B 2027 年 NOPAT 89.7（software_ai/nexon/dist/20261207_Nexon個股模型_v0.1.xlsx）", "同上")]
for k, lab, f, s1, s2 in GP: inp(k, f"遊戲同業 EV/NOPAT：{lab}", "x", None, f, None, "Derived", s1, s2, OWN)
GPV = sorted(eval(f[1:].replace("4424*418.342", f"{live('9697.T', 4424)}*418.342").replace("7068*641.546", f"{live('7832.T', 7068)}*641.546").replace("3097*781.2", f"{live('3659.T', 3097)}*781.2").replace(f"{CL3['7974.T']:.1f}", str(live("7974.T", CL3["7974.T"])))) for _k, _l, f, *_ in GP); GP_MED = statistics.median(GPV)
inp("evg_med", "遊戲同業 EV/NOPAT 中位數（4 家；情境 B 用）", "x", round(min(GPV), 4), "=MEDIAN(evg_ntd,evg_cap,evg_ban,evg_nex)", round(max(GPV), 4), "Derived", "4 家中位數；只有任天堂也經營主機平台", "Sony 遊戲利益率（約 14.5%）低於這幾家（約 25–40%），未調整是偏高的一邊；低＝最低、高＝最高")
inp("evg_q1", "遊戲同業 EV/NOPAT 第一四分位（情境 C 用）", "x", None, "=QUARTILE({GP_RNG},1)", None, "Derived", "4 家第一四分位", "")
inp("evg_q3", "遊戲同業 EV/NOPAT 第三四分位（情境 A 用）", "x", None, "=QUARTILE({GP_RNG},3)", None, "Derived", "4 家第三四分位", "")
inp("w_peer", "遊戲分部採市場同業倍數的權重（其餘為永續法）", "x", 0.0, 1.0, 1.0, "Assumed", "有兩家以上真正同業的分部用市場倍數；沒有的（音樂、電影、娛樂科技）保留永續法", "0＝修正前口徑")
TCL = "Sony 新聞稿 2026-03-31（https://www.sony.co.jp/en/news-release/202603/26-0331E/）"
inp("tv_rev", "電視事業移轉後不再合併的年營收（FY2027 起自娛樂科技扣除）", "¥B", 300.0, 500.0, 650.0, "Assumed", TCL + "：電視、商用顯示、投影機、家庭音響移入新公司，TCL 51%、Sony 49%，預定 2027 年 4 月營運，Sony 改以權益法認列。移轉營收未找到公司數字；賣方共識 FY2027 營收 12,980 低於 FY2026 的 13,273，若其他業務成長 1.5%，隱含移出約 490，取 500", "需主管機關核准；設 0＝修正前口徑")
inp("tv_op", "電視事業移轉後減少的年營業利益", "¥B", -10.0, 0.0, 20.0, "Assumed", "移轉事業的損益未找到公司數字；假設接近損平（交易企業價值只有約 1,028 億日圓）", "")
inp("tv_cash", "電視事業移轉對價（FY2027 收現）", "¥B", 0.0, 75.4, 125.8, "Interested-party", TCL + "：TCL 支付約 754 億日圓（企業價值約 1,028 億）；低＝交易未成，高＝再加 49% 持股價值 1,028 × 49%", "稅與價格調整略過；49% 持股價值未計入基準", CO)
MSC = "MarketScreener Sony 共識頁（資料截至 2026-12-09；22 位分析師）https://in.marketscreener.com/quote/stock/SONY-GROUP-CORPORATION-6492482/finances/"
inp("cons_rev27", "賣方共識：FY2027 營收", "¥B", None, 12979.526, None, "Interested-party", MSC + "：2028 年 3 月期 12,979.5；2027 年 3 月期 13,272.8", "只作對照，不進模型", SELL)
inp("cons_op27", "賣方共識：FY2027 營業利益", "¥B", None, 1917.012, None, "Interested-party", MSC + "：2028 年 3 月期 1,917.0；2027 年 3 月期 1,936.0", "只作對照，不進模型", SELL)
inp("cons_eps27", "賣方共識：FY2027 EPS", "¥", None, 244.4, None, "Interested-party", MSC + "：2028 年 3 月期 244.4；2027 年 3 月期 237.7", "只作對照，不進模型", SELL)


def nu(t):
    """含「未找到」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"camv_fy{str(y)[2:]}", f"全部輕型車車用相機需求 FY{y}（線 6；A＝高、B＝基準、C＝低）") for y in range(2026, 2033)] +
       [(f"cam_fy{str(y)[2:]}", f"機器人與 Robotaxi 相機需求 FY{y}（線 6）") for y in range(2026, 2033)] +
       [(f"fas_fy{str(y)[2:]}", f"工業感測與機器視覺市場 FY{y}（線 6）") for y in range(2026, 2033)] +
       [("shr_auto", "Sony 車用影像感測器份額"), ("cam_up", "每車相機數年增（自設）"), ("pai_m", "實體 AI 子列營業利益率")] +
       [(f, f"{GW[who]}營收年增 {yl}") for f, (yl, who, _v, _r, _n) in GTXT.items()] +
       [(f"mtgt_{k}", f"{'其他 I&SS' if k == 'iss' else SEGZ[k]} FY2032 營業利益率") for k in MT] +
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
            if isinstance(v, str) and "{PEER_RNG}" in v: v = v.replace("{PEER_RNG}", f"In!$E${KR['evn_omni']}:$E${KR['evn_lgi']}")
            if isinstance(v, str) and "{GP_RNG}" in v: v = v.replace("{GP_RNG}", f"In!$E${KR['evg_ntd']}:$E${KR['evg_nex']}")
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
    H["A1"] = "Hist — 歷史財務（年度；¥B；3 月期，IFRS，繼續營業口徑：金融事業自 FY2025 起列停業單位，FY2024 已重編）。FY2023＝2024年3月期。公式只引用本頁（定義名稱 h_*）；FY2023 只取得資料商的繼續營業營收與毛利，其餘未找到"
    hdr(H, 2, ["項目", "FY2023（2024年3月期）", "FY2024（2025年3月期）", "FY2025（2026年3月期）", "標記", "來源"])
    NA = "未找到"
    S2 = K4Q
    HR = [("h_rev", "營收", 11260.037, 12034.9, 12479.6, "Verified", "FY2024、FY2025：" + S2 + "；FY2023：" + SAI + "（資料商轉錄，繼續營業口徑）"),
          ("h_gp", "毛利", 3170.720, 3530.107, 3899.145, "Verified", SAI + "（資料商；營業成本＝營收 − 毛利）"),
          ("h_cogs", "營業成本", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營收 − 毛利"),
          ("h_op", "營業利益", NA, 1276.6, 1447.5, "Verified", S2),
          ("h_pbt", "稅前利益", NA, 1343.2, 1422.4, "Verified", S2),
          ("h_taxr", "有效稅率（公司揭露，整數百分比）", NA, 0.19, 0.26, "Verified", S2),
          ("h_tax", "所得稅（稅前 × 有效稅率）", "=IFERROR(B7*B8,\"未找到\")", "=C7*C8", "=D7*D8", "Derived", "公司揭露稅率為整數百分比，所得稅誤差約 ±7"),
          ("h_ni", "歸屬母公司淨利（繼續營業）", NA, 1067.4, 1030.9, "Verified", S2 + "；FY2025 含停業單位的合計淨利為 −326.9（分拆的評價損失約 1.4 兆日圓，非現金；" + SAI + "）"),
          ("h_nci", "非支配股東損益（稅前 − 所得稅 − 淨利）", "=IFERROR(B7-B9-B10,\"未找到\")", "=C7-C9-C10", "=D7-D9-D10", "Derived", "倒推值"),
          ("h_eps", "稀釋 EPS（繼續營業，日圓）", NA, 175.71, 171.44, "Verified", S2),
          ("h_da", "折舊攤銷（分部 Adjusted OIBDA − 分部營業利益）", NA, NA, "=(719.8+507.8+185.5+261.7+658.8)-(463.3+447.0+104.9+158.6+357.3)", "Derived", S2 + "：FY2025 Adjusted OIBDA；FY2024 未找到"),
          ("h_cx", "資本支出", NA, NA, NA, "—", "未找到（公司資本支出金額未取得）"),
          ("h_ocf", "營業活動現金流", NA, 1971.3, 1966.3, "Verified", S2)] + \
         [(f"h_seg_{k}", f"{e} 營收", NA, r24, r25, "Verified", S2) for k, e, z, _g, _o, r25, o25, r24, o24 in SEG] + \
         [("h_seg_oth", "All Other（全部其他）營收", NA, 96.3, 89.1, "Verified", S2),
          ("h_seg_corp", "Corporate and elimination（公司與消去）營收", NA, "=C3-(" + "+".join(f"C{16 + i}" for i in range(6)) + ")", "=D3-(" + "+".join(f"D{16 + i}" for i in range(6)) + ")", "Derived",
           "以合併營收倒推；公司揭露 FY2024 −288.3、FY2025 −326.6（捨入差 0.1 在此列吸收）")] + \
         [(f"h_op_{k}", f"{e} 營業利益", NA, o24, o25, "Verified", S2) for k, e, z, _g, _o, r25, o25, r24, o24 in SEG] + \
         [("h_op_oth", "All Other 營業利益", NA, -18.0, -74.6, "Verified", S2),
          ("h_op_corp", "Corporate and elimination 營業利益", NA, "=C6-(" + "+".join(f"C{23 + i}" for i in range(6)) + ")", "=D6-(" + "+".join(f"D{23 + i}" for i in range(6)) + ")", "Derived",
           "以合併營業利益倒推；公司揭露 FY2024 −46.8、FY2025 −8.9")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    assert H["A16"].value.startswith("Game") and H["A23"].value.startswith("Game") and H["A21"].value.startswith("All") and H["A28"].value.startswith("All"), (H["A16"].value, H["A23"].value)
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方分部：實績與公司預測） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（五個加全部其他）：FY2025 實績、第 2 季（7–9 月）FY2025 與 FY2026、FY2026 公司 11 月預測（¥B；公司 Form 6-K）。實體 AI 子列（車用與工業用影像感測）公司不揭露"
    hdr(Q, 2, ["項目", "FY2025 實績", "第 2 季 FY2025", "第 2 季 FY2026", "FY2026 公司預測（11 月）", "標記", "來源", "來源誘因"])
    QD = [(f"{SEGN['gns']} 營收", 4685.7, 1113.2, 1208.5, 4830.0), (f"{SEGN['mus']} 營收", 2120.1, 542.4, 598.4, 2300.0), (f"{SEGN['pic']} 營收", 1499.3, 346.0, 513.7, 1760.0),
          (f"{SEGN['ets']} 營收", 2260.5, 575.7, 567.8, 2250.0), (f"{SEGN['iss']} 營收", 2151.5, 614.6, 577.6, 2120.0),
          ("All Other（全部其他）營收", 89.1, "未揭露（與公司併列）", "未揭露（與公司併列）", "未揭露（與公司併列）"),
          ("公司與消去營收（第 2 季與預測欄含全部其他）", -326.6, -84.0, -36.6, "=13000-(F3+F4+F5+F6+F7)".replace("F", "E")),
          ("合併營收", 12479.6, 3107.9, 3429.4, 13000.0)]
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 6, "Interested-party"); Q.cell(i, 7, K2Q + "（實績欄為公司財報數字，預測欄為公司預測）"); Q.cell(i, 8, CO)
    Q.cell(9, 6, "Derived"); Q.cell(9, 7, "FY2026 預測欄＝合併預測 13,000 − 五分部預測（全部其他與公司費用合計；公司未分列）")
    q = 3 + len(QD)
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCDE": Q[f"{c}{q}"] = f"=ROUND({c}3+{c}4+{c}5+{c}6+{c}7+N({c}8)+{c}9-{c}10,2)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "五分部＋全部其他＋公司與消去 − 合併"); q += 1
    QO = [(f"{SEGN['gns']} 營業利益", 463.3, 120.4, 220.1, 700.0), (f"{SEGN['mus']} 營業利益", 447.0, 115.4, 122.8, 445.0), (f"{SEGN['pic']} 營業利益", 104.9, 13.9, 92.6, 200.0),
          (f"{SEGN['ets']} 營業利益", 158.6, 61.0, 64.1, 150.0), (f"{SEGN['iss']} 營業利益", 357.3, 138.3, 154.6, 450.0),
          ("全部其他與公司費用（含消去）營業利益", "=-74.6-8.9", -19.8, -31.8, -75.0), ("合併營業利益", 1447.5, 429.0, 622.3, 1870.0),
          ("稅前利益", 1422.4, 441.8, 623.2, 1860.0), ("歸屬母公司淨利（繼續營業）", 1030.9, 311.4, 449.6, 1330.0),
          ("子列：實體 AI（車用與工業用影像感測）營收", "未揭露", "未揭露", "未揭露", "未揭露"), ("子列：其他 I&SS（手機、相機等）營收", "未揭露", "未揭露", "未揭露", "未揭露")]
    for row in QO:
        Q.cell(q, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(q, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        if row[0].startswith("子列"):
            Q.cell(q, 6, "—"); Q.cell(q, 7, "公司不揭露 I&SS 用途別金額（未找到）；模型推估見 PL 頁命題模組")
        else:
            Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, K2Q); Q.cell(q, 8, CO)
        q += 1
    Q.cell(q, 1, "註：FY2026 公司預測 5 月期初 營收 12,300／營業利益 1,600 → 7 月 12,500／1,720 → 11 月 13,000／1,870。第 2 季 I&SS 營收 −6%（手機影像感測器數量減少；智慧手機市場約兩成衰退）、營業利益 +12%（匯率助益）；2026-07 熊本地震影響年約 160 億日圓。Sony 與台積電 2026-08 簽訂次世代影像感測器合資最終協議（EE Times Japan 2026-11-05 報導；網址見 Sources 頁）。金融事業 2025-10-01 部分分拆，保留 SFGI 16.40%；2026-06-25 起改列 FVOCI，持股 1,172.2 百萬股）")
    Q.column_dimensions["A"].width = 58

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（實體 AI 子列＝線 6 車用與機器人相機需求 × 單價 × Sony 份額＋工業感測器隨線 6 工業感測市場成長）→ 五個官方分部與 I&SS 兩條子列 → 標準損益表（IFRS）→ 現金流（¥B；FY2023–FY2025 實績（3 月期，繼續營業）、FY2026 公司預測 ×(1＋實績偏離)、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = (["seg_gns", "seg_mus", "seg_pic", "seg_ets", "s_pai", "s_isso", "seg_iss", "seg_oth", "seg_corp",
             "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "op", "opm"] + [f"op_{k}" for k, *_ in SEG] + ["op_pai", "op_isso", "op_oth",
             "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad",
             "u_camv", "r_auto", "u_cam", "r_rbt", "r_ind", "paish", "paiop"])
    LAB = [f"營收：{SEGN['gns']}（報告分部）", f"營收：{SEGN['mus']}（報告分部）", f"營收：{SEGN['pic']}（報告分部）", f"營收：{SEGN['ets']}（報告分部）",
           "營收：實體 AI 子列（車用與工業用影像感測；I&SS 子列；命題模組）", "營收：其他 I&SS（手機、相機等；I&SS 子列）", f"營收：{SEGN['iss']}（報告分部）",
           "營收：All Other（全部其他）", "營收：公司與消去",
           "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：I&SS 子列合計 − I&SS 分部", "營收年增率", "營業成本", "毛利", "毛利率",
           "營業費用（＝毛利 − 營業利益；含銷管、其他營業損益與權益法損益）", "營業利益", "營業利益率"] + [f"分部營業利益：{SEGN[k]}" for k, *_ in SEG] + [
           "分部營業利益：實體 AI 子列", "分部營業利益：其他 I&SS", "分部營業利益：全部其他與公司費用（含消去）",
           "業外：金融損益與其他淨額（其他收入淨額；稅前利益 − 營業利益）", "稅前利益", "所得稅", "稅後淨利（含非支配）", "非支配股東損益", "稅後淨利（歸屬母公司）", "淨利率",
           "股數（百萬股）", "EPS（日圓；FY2024–25 為稀釋、繼續營業）", "淨利年增率", "折舊攤銷", "資本支出", "內容製作與營運資金淨投資", "FCFF（NOPAT＋折舊 − 資本支出 − 內容與營運資金投資）", "股利",
           "自由現金流扣股利（收支關卡用）", "參考：車用相機需求（萬顆；線 6 × 每車相機數年增）", "參考：車用影像感測器營收", "參考：機器人與 Robotaxi 相機需求（萬顆；線 6）",
           "參考：機器人與 Robotaxi 影像感測器營收", "參考：工業與社會基礎設施感測器營收", "參考：實體 AI 子列占合併營收", "參考：實體 AI 子列占合併營業利益"]
    assert len(KEYS) == len(LAB)
    SEGK = ["seg_gns", "seg_mus", "seg_pic", "seg_ets", "seg_iss", "seg_oth", "seg_corp"]
    OPK = [f"op_{k}" for k, *_ in SEG] + ["op_oth"]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            segsum = "+".join(cell(k) for k in SEGK)
            opsum = "+".join(cell(k) for k in OPK)
            yy = str(y)[2:]
            if y <= 2025:
                IE = lambda f: f'=IFERROR({f},"未找到")'
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("op", "op"), ("pbt", "pbt"), ("tax", "tax"), ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx")) \
                        + tuple((f"seg_{k}", f"seg_{k}") for k, *_ in SEG) + (("seg_oth", "seg_oth"), ("seg_corp", "seg_corp")) + tuple((f"op_{k}", f"op_{k}") for k, *_ in SEG):
                    w(k, f"=h_{hk}_{yy}")
                w("op_oth", IE(f"h_op_oth_{yy}+h_op_corp_{yy}"))
                for k in ("s_pai", "s_isso", "op_pai", "op_isso", "u_camv", "r_auto", "u_cam", "r_rbt", "r_ind", "paish", "paiop", "dwc", "fcff", "div", "fcfad"):
                    w(k, "未揭露" if k in ("s_pai", "s_isso", "op_pai", "op_isso", "r_auto", "r_rbt", "r_ind", "paish", "paiop") else "—")
                w("gm", IE(f"{cell('gp')}/{cell('rev')}")); w("opex", IE(f"{cell('gp')}-{cell('op')}")); w("opm", IE(f"{cell('op')}/{cell('rev')}"))
                w("fin", IE(f"{cell('pbt')}-{cell('op')}"))
                w("cont", IE(f"{cell('pbt')}-{cell('tax')}")); w("nim", IE(f"{cell('ni')}/{cell('rev')}")); w("sh", IE(f"{cell('ni')}/{cell('eps')}*1000"))
                w("chk1", IE(f"ROUND({segsum}-{cell('rev')},6)")); w("chk2", "未揭露")
                if y == 2023:
                    w("gr", "未找到"); w("nig", "未找到")
                else:
                    w("gr", IE(f"{cell('rev')}/{prev('rev')}-1")); w("nig", IE(f"{cell('ni')}/{prev('ni')}-1"))
                continue
            # 命題模組：實體 AI 子列（FY2026 起）
            n = y - 2026
            w("u_camv", f"=camv_fy{yy}_{s}*(1+cam_up_{s})^{n}")
            w("r_auto", f"={cell('u_camv')}*10000*asp_auto*(1-asp_dec)^{n}*shr_auto_{s}*fx_usd/1E9")
            w("u_cam", f"=cam_fy{yy}_{s}")
            w("r_rbt", f"={cell('u_cam')}*10000*asp_rbt*(1-asp_dec)^{n}*shr_rbt*fx_usd/1E9")
            w("r_ind", f"=ind_fy26*fas_fy{yy}_{s}/fas_fy26_{s}")
            w("s_pai", f"=({cell('r_auto')}+{cell('r_rbt')}+{cell('r_ind')})" + ("*paix" if y >= 2027 else ""))
            w("op_pai", f"={cell('s_pai')}*pai_m_{s}")
            if y == 2026:
                for k, *_ in SEG: w(f"seg_{k}", f"=guid_{k}*(1+g_anc)")
                w("s_isso", f"={cell('seg_iss')}-{cell('s_pai')}")
                w("seg_oth", f"=h_seg_oth_25*(1+oth_g)")
                w("seg_corp", f"=guid_rev*(1+g_anc)-({'+'.join(cell(k) for k in SEGK[:6])})")
                for k, *_ in SEG: w(f"op_{k}", f"=guid_op_{k}*(1+g_anc)")
                w("op_isso", f"={cell('op_iss')}-{cell('op_pai')}")
                w("op_oth", "=guid_op_oth*(1+g_anc)")
                w("gp", f"=gm_fy26*{cell('rev')}")
                w("fin", "=guid_pbt-guid_op"); w("nci", "=nci_fc")
                w("tax", f"={cell('pbt')}-(guid_ni*(1+g_anc)+nci_fc)")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
                w("dwc", f"={cell('op')}*(1-tax_w)+{cell('da')}-guid_ocf*(1+g_anc)")
                w("div", f"=divd_fy26*{cell('sh')}/1000")
            else:
                per = "n" if y == 2027 else "l"
                for k in ("gns", "mus", "pic", "ets"):
                    w(f"seg_{k}", f"={prev('seg_' + k)}*(1+{k}{per}_{s})" + ("-tv_rev" if k == "ets" and y == 2027 else ""))
                w("s_isso", f"={prev('s_isso')}*(1+iss{per}_{s})")
                w("seg_iss", f"={cell('s_isso')}+{cell('s_pai')}")
                w("seg_oth", f"={prev('seg_oth')}*(1+oth_g)")
                w("seg_corp", f"=-elim_r*({'+'.join(cell(k) for k in SEGK[:6])})")
                for k in ("gns", "mus", "pic", "ets"):
                    base = f"($F{R['op_' + k]}/$F{R['seg_' + k]})"
                    w(f"op_{k}", f"=({base}+(mtgt_{k}_{s}-{base})*{n}/6+madj)*" + (f"({cell('seg_ets')}+tv_rev)-tv_op" if k == "ets" else cell('seg_' + k)))
                base = f"($F{R['op_isso']}/$F{R['s_isso']})"
                w("op_isso", f"=({base}+(mtgt_iss_{s}-{base})*{n}/6+madj)*{cell('s_isso')}")
                w("op_iss", f"={cell('op_isso')}+{cell('op_pai')}")
                w("op_oth", "=corp_op")
                w("gp", f"=gm_fc*{cell('rev')}")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_fc")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}"); w("dwc", f"=fc_wc*{cell('rev')}")
                w("div", f"=MAX({prev('div')},pay_r*{cell('ni')})")
            if y == 2026:
                w("seg_iss", f"=guid_iss*(1+g_anc)")
            w("rev", f"={segsum}")
            w("chk1", f"=ROUND({segsum}-{cell('rev')},6)"); w("chk2", f"=ROUND({cell('s_pai')}+{cell('s_isso')}-{cell('seg_iss')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("op", f"={opsum}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('gp')}-{cell('op')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("paish", f"={cell('s_pai')}/{cell('rev')}"); w("paiop", f"={cell('op_pai')}/{cell('op')}")
        P.cell(R["s_pai"], 2, "命題模組：車用（線 6 車用相機需求 × 每車相機數年增 × 單價 × 份額）＋機器人與 Robotaxi（線 6 相機需求 × 單價 × 份額）＋工業（FY2026 假設 × 線 6 工業感測市場成長）")
        P.cell(R["s_isso"], 2, "FY2026＝I&SS 公司預測 − 實體 AI 子列；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["seg_gns"], 2, "FY2026＝公司預測；FY2027 起＝前一年 ×(1＋該分部成長率)")
        P.cell(R["seg_corp"], 2, "FY2026＝合併預測 − 五分部 − 全部其他；FY2027 起＝−消去比率 ×（五分部＋全部其他）")
        P.cell(R["op_gns"], 2, "FY2027 起＝分部營收 ×（FY2026 預測利益率線性收斂到 FY2032 目標利益率 ＋ 調整）")
        P.cell(R["op_pai"], 2, "實體 AI 子列營收 × 子列營業利益率（Assumed）")
        P.cell(R["op_isso"], 2, "FY2026＝I&SS 預測 − 實體 AI；FY2027 起由其他 I&SS 利益率收斂")
        P.cell(R["gp"], 2, "FY2026 起＝毛利率假設 × 營收（拆分用）")
        P.cell(R["tax"], 2, "FY2026＝稅前 −（預測淨利＋非支配）（Derived）；FY2027 起＝稅前 × 有效稅率")
        P.cell(R["sh"], 2, "FY2024–25＝淨利 ÷ 稀釋 EPS；FY2026 起＝評價日股數（庫藏股買回未建模）")
        P.cell(R["dwc"], 2, "FY2026＝使 NOPAT＋折舊 − 本列＝公司營業現金流預測（Derived）；FY2027 起＝比率 × 營收")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 有效稅率)")
        P.cell(R["div"], 2, "FY2026＝每股 35 × 股數；FY2027 起＝MAX(前一年, 配息率 × 淨利)")
        for k in ("gr", "gm", "opm", "nim", "nig", "paish", "paiop"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "s_pai"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — (1) 實體 AI 子列 DCF（進分部加總）：FCFF＝NOPAT − 營收增量 ÷ 銷售資本比，折現率＝集團 WACC＋加碼；(2) 整家公司標準版 FCFF（占目標價一半）。評價日 2026-09-30，明確期 FY2027–FY2032（期中慣例），終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (折現率 − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（¥B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息借款＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC（整家）"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-09-30）＝現金 − 有息借款 − 租賃負債 − 非支配 ＋ SFG 持股市值（權益法投資不另加：權益法損益已在營業利益內）"
    D["B10"] = "=cash_v-debt_v-lease_v-mi_v+sfg_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    D["A12"] = "實體 AI 子列折現率（WACC＋加碼）"; D["B12"] = "=wacc+pai_prem"; dn("pai_r", "DCF!$B$12")
    D["A13"] = "Stub 期年數（2026-09-30 → 2027-03-31）"; D["B13"] = "=(DATE(2027,3,31)-DATE(2026,9,30))/365"; dn("stub_frac", "DCF!$B$13")
    for rr_ in range(3, 14): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9, 12) else "#,##0.0"
    DR = {}; rr = 15
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"實體 AI 子列 DCF：情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["實體 AI 子列營收", "營業利益", "NOPAT", "− 再投資（營收增量 ÷ 銷售資本比；FY2027 的基期同乘水準乘數）", "FCFF", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]; ppc = COL[y - 1]
            D[f"{c}{b}"] = f"=PL!{pc}{R['s_pai']}"; D[f"{c}{b+1}"] = f"=PL!{pc}{R['op_pai']}"; D[f"{c}{b+2}"] = f"={c}{b+1}*(1-tax_w)"
            D[f"{c}{b+3}"] = f"=-(PL!{pc}{R['s_pai']}-PL!{ppc}{R['s_pai']}" + ("*paix" if y == 2027 else "") + ")/pai_s2c"; D[f"{c}{b+4}"] = f"={c}{b+2}+{c}{b+3}"
            D[f"{c}{b+5}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+6}"] = f"=1/(1+pai_r)^{c}{b+5}"; D[f"{c}{b+7}"] = f"={c}{b+4}*{c}{b+6}"
        t = b + 9
        items = [("明確期現值合計", f"=SUM(B{b+7}:G{b+7})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+2}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/(pai_r+ronic_sp))/(pai_r-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+pai_r)^(stub_frac+6)"),
                 ("實體 AI 子列企業價值（評價日）", f"=B{t}+B{t+3}"),
                 ("實體 AI 子列價值推到目標時點（×(1＋折現率)^t）", f"=B{t+4}*(1+pai_r)^t_tgt"),
                 ("終值占企業價值", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        dn(f"pai_v_{s}", f"DCF!$B${t+5}")
        DR["pai_" + s] = dict(fc27=b + 4, ev=t + 4, tgt=t + 5, tvs=t + 6)
        rr = t + len(items) + 2
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"整家公司 DCF（占目標價一半）：情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 內容與營運資金投資", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底，2033-03-31）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期自由現金流（2026-10 至 2027-03＝FY2026 FCFF × 比例）", f"=stub_k*PL!F{R['fcff']}"),
                 ("股權價值（含電視事業移轉對價，折現到評價日）", f"=B{t+4}+B{t+5}+B{t+6}+tv_cash/(1+wacc)^stub_frac"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+7})/sh_v*1000"),
                 ("整家 DCF 每股價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+8}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+10}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 9, ps=t + 8, ev=t + 4, tvs=t + 10, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+9}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 66

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價＝整家 DCF 與分部加總各半（v0.2）。分部加總：遊戲用遊戲同業 EV/NOPAT、其他 I&SS 用影像感測與相機同業 EV/NOPAT（情境 A／B／C＝第三四分位／中位數／第一四分位）；音樂、電影、娛樂科技缺同口徑同業，用永續法 EV/NOPAT；實體 AI 子列用自己的 DCF；全部其他與公司費用以 1 ÷ WACC 資本化。都乘目標時點往後 12 個月的 NOPAT；扣控股折價，加推到目標時點的淨現金與長期投資、扣少數股東權益。三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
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
    for k in ("gns", "mus", "pic", "ets"):
        mult[k] = vrow(f"永續法 EV/NOPAT：{SEGZ[k]}（(1 − g ÷ RONIC) ÷ (WACC − g)）", [f"=(1-pg_{k}_{s}/ronic_{k})/(wacc-pg_{k}_{s})" for s in SC], "缺同口徑的同業倍數的替代；Derived（g、RONIC 為 Assumed）", wsum=False)
    mult["gns_perp"] = mult["gns"]
    mult["gns_peer"] = vrow("市場同業 EV/NOPAT（任天堂、Capcom、萬代南夢宮、Nexon）：遊戲", ["=evg_q3*rel_k", "=evg_med*rel_k", "=evg_q1*rel_k"], "情境 A＝第三四分位、B＝中位數、C＝第一四分位", wsum=False)
    mult["gns"] = vrow("採用倍數：遊戲（同業倍數 × 權重＋永續法 ×（1 − 權重））", [f"=w_peer*{L}{mult['gns_peer']}+(1-w_peer)*{L}{mult['gns_perp']}" for L in "BCD"], "", wsum=False)
    mult["isso"] = vrow("同業 EV/NOPAT（影像感測與相機，× 相對倍數係數）：其他 I&SS", ["=evn_q3*rel_k", "=evn_med*rel_k", "=evn_q1*rel_k"], "情境 A＝第三四分位、B＝中位數、C＝第一四分位", wsum=False)
    mult["oth"] = vrow("資本化倍數：全部其他與公司費用（1 ÷ WACC）", ["=1/wacc"] * 3, "不假設成長", wsum=False)
    segv = {}
    for k in ("gns", "mus", "pic", "ets"):
        segv[k] = vrow(f"分部價值：{SEGN[k]}", [f"={G(s, 'op_' + k)}*(1-tax_w)*{L}{mult[k]}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT × " + ("採用倍數（同業）" if k == "gns" else "永續法 EV/NOPAT（Assumed）"))
    segv["isso"] = vrow("分部價值：其他 I&SS（手機、相機等影像感測器）", [f"={G(s, 'op_isso')}*(1-tax_w)*{L}{mult['isso']}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT × 同業 EV/NOPAT（Derived）")
    segv["pai"] = vrow("分部價值（DCF）：實體 AI 子列（車用與工業用影像感測；DCF）", [f"=pai_v_{s}" for s in SC], "DCF 頁實體 AI 子列 DCF，推到目標時點（Assumed 利益率與份額）")
    segv["oth"] = vrow("分部價值：全部其他與公司費用（含消去）", [f"={G(s, 'op_oth')}*(1-tax_w)*{L}{mult['oth']}" for s, L in zip(SC, "BCD")], "未來 12 個月 NOPAT ÷ WACC（負值）")
    SV = ["gns", "mus", "pic", "ets", "isso", "pai", "oth"]
    r_sum = vrow("分部價值合計", [f"=SUM({L}{segv['gns']}:{L}{segv['oth']})" for L in "BCD"], "")
    r_disc = vrow("− 控股折價", [f"=-hold_disc*MAX(0,{L}{r_sum})" for L in "BCD"], "Assumed；基準 10%（區間 0–30%）")
    r_nc = vrow("＋淨現金（現金 − 有息借款 − 租賃負債；2026-09-30）", ["=cash_v-debt_v-lease_v"] * 3, "Verified（公司 6-K）")
    r_inv = vrow("＋ SFG 持股市值（1,172.2 百萬股；FVOCI）", ["=sfg_v"] * 3, "權益法投資帳面 349 不另加（權益法損益已含在分部營業利益、已被倍數資本化，避免重複）；SFG 以 8729 最新收盤計（Verified）；其他策略持股不計（與 SFG 合計的帳上上限 1,341.4 十億日圓）")
    r_mi = vrow("− 非支配股東權益（帳面）", ["=-mi_v"] * 3, "帳面值")
    r_roll = vrow("＋評價日到目標時點的現金累積（自由現金流 − 股利；不含實體 AI 部分）", [f"=roll_k*(stub_k*PL!F{PR[s]['fcff']}+(t_tgt-stub_frac)*(PL!G{PR[s]['fcff']}-DCF!B{DR['pai_' + s]['fc27']})-dps_tgt*sh_v/1000)+tv_cash" for s in SC], "目標價是 12 個月後的價值，淨現金也要推到同一天；利息略過")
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
    r_pai_ps = one("實體 AI 子列每股價值（情境加權，日圓；已扣控股折價）", f"=E{segv['pai']}*(1-hold_disc)/sh_v*1000", "")
    r_dcft = one("DCF 目標價（情境加權；整家公司，占一半）", "=w_A*dcf_A+w_B*dcf_B+w_C*dcf_C", "標準版 FCFF")
    r_sotw = one("分部加總目標價（情境加權；市場同業倍數與永續法並用，占一半）", f"=E{r_sotp}", "")
    r_impd = one("現價隱含的控股折價（情境 B 分部加總回推）", f"=1-(px*sh_v/1000-C{r_eq}+C{r_sum}+C{r_disc})/C{r_sum}", "把現價代回分部加總，看市場給了多少折價；高於本模型採用的折價＝市場更保守")
    r_cons = one("市場共識目標價（賣方 22 位平均；12 月 9 日頁面）", "=cons_tp", "只作對照（Interested-party；第 2 季決算後）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（¥B；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{PR['B']['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    one("期間：模型折現（評價日 2026-09-30 → 目標價時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／實體 AI 折現率", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(pai_r,"0.00%")')
    B_ = PR["B"]
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027")
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{B_['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pb = one("現價 ÷ 每股淨資產（2026-06-30 歸屬母公司權益（資料商）÷ 股數）", "=px/(bv_v/sh_v*1000)", "只作對照")
    r_pai1 = one("實體 AI 子列占 FY2026 合併營收（情境 B）", f"=PL!F{B_['paish']}", "Assumed 推估：公司不揭露")
    r_pai3 = one("實體 AI 子列占 FY2030 合併營收（情境 B）", f"=PL!J{B_['paish']}", "")
    r_pai2 = one("實體 AI 子列占估值（情境 B 分部價值合計）", f"=C{segv['pai']}/C{r_sum}", "")
    r_paiw = one("實體 AI 子列價值由情境 C 到情境 A 使每股價值變動（日圓，已扣控股折價）", f"=(B{segv['pai']}-D{segv['pai']})*(1-hold_disc)/sh_v*1000", "")
    r_tvb = one("實體 AI 子列 DCF 終值占企業價值（情境 B）", f"=DCF!B{DR['pai_B']['tvs']}", "")
    # 分部表（情境 B）
    vr += 1
    V.cell(vr, 1, "分部表（情境 B）").font = BOLD; vr += 1
    hdr(V, vr, ["分部", "分部價值（¥B）", "占分部價值合計", "方法", "倍數或折現率", "來源標記"]); r_tab0 = vr; vr += 1
    meth = {"gns": ("遊戲同業 EV/NOPAT 中位數 × 未來 12 個月 NOPAT", "Derived"), "mus": ("永續法 EV/NOPAT（缺同口徑同業）", "Assumed"), "pic": ("永續法 EV/NOPAT（缺同口徑同業）", "Assumed"),
            "ets": ("永續法 EV/NOPAT（缺同口徑同業）", "Assumed"), "isso": ("同業 EV/NOPAT 中位數 × 未來 12 個月 NOPAT", "Derived"), "pai": ("DCF（線 6 推導營收）", "Assumed"),
            "oth": ("未來 12 個月 NOPAT ÷ WACC", "Derived")}
    nm = {"gns": SEGN["gns"], "mus": SEGN["mus"], "pic": SEGN["pic"], "ets": SEGN["ets"], "isso": "其他 I&SS（手機、相機等）", "pai": "實體 AI 子列（車用與工業用影像感測）", "oth": "全部其他與公司費用"}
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
    for rr_ in (r_tp, r_dcft, r_cons, r_pai_ps, r_paiw): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, tps=r_tps, pd2=r_pd2, pe=r_pe, pe1=r_pe1, gj=r_gj, cons=r_cons, wk=r_wk,
              pai1=r_pai1, pai2=r_pai2, pai3=r_pai3, paiw=r_paiw, pai_ps=r_pai_ps, pb=r_pb, tvb=r_tvb, gchk=r_gchk, sum=r_sum, disc=r_disc, nc=r_nc, inv=r_inv, mi=r_mi, eq=r_eq, sotw=r_sotw, sotp=r_sotp, dcfs=r_dcfs, roll=r_roll, impd=r_impd,
              tab0=r_tab0, **{"seg_" + k: v for k, v in segv.items()}, **{"mult_" + k: v for k, v in mult.items()}, **{"tab_" + k: v for k, v in r_tab.items()})

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司預測、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    rc = [("FY2026 營收", f"=PL!F{B_['rev']}", "=guid_rev", "公司 11 月預測（Interested-party）；分部合計")] + \
         [(f"FY2026 {SEGE[k]} 營收", f"=PL!F{B_['seg_' + k]}", f"=guid_{k}", "公司預測") for k, *_ in SEG] + \
         [("FY2026 營業利益", f"=PL!F{B_['op']}", "=guid_op", "公司預測"),
          ("FY2026 稅前利益", f"=PL!F{B_['pbt']}", "=guid_pbt", "公司預測"),
          ("FY2026 歸屬母公司淨利", f"=PL!F{B_['ni']}", "=guid_ni", "公司預測"),
          ("FY2026 FCFF＋資本支出（模型）vs 公司營業現金流預測", f"=PL!F{B_['fcff']}+PL!F{B_['cx']}", "=guid_ocf", "FY2026 內容與營運資金投資由公司營業現金流預測倒推（Derived），故相等"),
          ("FY2026 實體 AI 子列營收（模型推估）vs I&SS 預測", f"=PL!F{B_['s_pai']}", "=guid_iss", "公司不揭露用途別；差＝其他 I&SS（未找到可對照的公司數字）"),
          ("FY2027 EPS（模型 B，日圓）vs 賣方共識", f"=PL!G{B_['eps']}", "=cons_eps27", "賣方 22 位（12 月 9 日頁面）"),
          ("FY2027 營業利益（模型 B）vs 賣方共識", f"=PL!G{B_['op']}", "=cons_op27", "同上"),
          ("FY2027 營收（模型 B）vs 賣方共識", f"=PL!G{B_['rev']}", "=cons_rev27", "同上；共識也預期 FY2027 營收低於 FY2026，與電視事業移出一致"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 22 位平均（12 月 9 日頁面）"),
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
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "實體 AI 子列每股價值", "實體 AI 相對基準", "估值評等", "收支關卡（情境 B，¥B）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["pai"]); SE.cell(sr, 7, (cs["pai"] / sens["base"]["pai"] - 1) if sens["base"]["pai"] else 0); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"; SE[f"I{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：毛利率、配息率、Stub 比例、股利的案例對目標價為零：營業利益由分部加總決定，毛利只是拆分；配息率只進收支關卡（見最右欄）；Stub 影響整家 DCF 與淨現金推算。線 6 讀數的情境 B 列不另設區間（線模型低／高已作情境 C／A）。WACC＝9% 案依第五批補充第 4 節列出。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數＋多角化） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 6 共用零組件 v0.2 成品「情境」與「輸入」頁；線模型的下游取數頁沒有相機與工業感測列，故讀情境頁）；與線模型不一致的自設值標明理由；末段為多角化說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    def rng3(k, sect, y):
        return "／".join(f"{LV[(k, sect, l)][1][y]:,.1f}" for l in ("低", "基準", "高"))
    rows3 = lambda k, sect: "、".join(f"D{LV[(k, sect, l)][0]}:J{LV[(k, sect, l)][0]}" for l in ("低", "基準", "高"))
    rec = [(f"全部輕型車車用相機需求 CY2026／CY2030（低／基準／高）", "6", f"{rng3('CAMV', 'qty', 2026)}；{rng3('CAMV', 'qty', 2030)}", "萬顆", "每車 2／3／5 顆 × 輕型車銷量",
            f"{L6} 情境!{rows3('CAMV', 'qty')}", "Derived", "In camv_fy26–fy32 → PL 車用影像感測器營收", "一致（照取；會計年度以 9／3 月數加權）"),
           (f"機器人與 Robotaxi 相機需求 CY2026／CY2030（低／基準／高）", "6", f"{rng3('CAM', 'qty', 2026)}；{rng3('CAM', 'qty', 2030)}", "萬顆", "人形、AMR、Robotaxi",
            f"{L6} 情境!{rows3('CAM', 'qty')}", "Derived", "In cam_fy26–fy32 → PL 機器人與 Robotaxi 影像感測器營收", "一致（照取）"),
           (f"工業感測與機器視覺市場 CY2026／CY2030（低／基準／高）", "6", f"{rng3('FAS', 'mkt', 2026)}；{rng3('FAS', 'mkt', 2030)}", "百萬美元", "五線歸因（工業機器人、人形等）",
            f"{L6} 情境!{rows3('FAS', 'mkt')}", "Derived", "In fas_fy26–fy32 → PL 工業感測器營收（只取成長率）", "一致（只用成長率；金額起點為本模型 Assumed）"),
           ("相機單價年降幅（低／基準／高）", "6", f"{LDEC[1]:.0%}／{LDEC[2]:.0%}／{LDEC[3]:.0%}", "%/年", "車用相機模組", f"{L6} 輸入!G{LDEC[0]}:I{LDEC[0]}", "Derived", "In asp_dec → PL 車用與機器人感測器單價", "一致（套用到感測器單價；線模型是模組）"),
           ("每車相機數年增（cam_up A／B／C）", "6", "+6%／+3%／0%", "%/年", "自設", "線 6 每車用量固定，無年增變數", "Assumed", "PL 車用相機需求", "不一致（自設）：ADAS 與自駕使每車相機數上升；線模型只隨輕型車銷量變動"),
           ("Sony 車用影像感測器份額（shr_auto A／B／C）", "6", "43%／38%／33%", "%", "金額份額", "線 6 份額頁 Sony 份額「未取得」", "Assumed", "PL 車用影像感測器營收", "線模型無值（自設；公司說法 FY2024 37%、FY2026 目標 43%）"),
           ("影像感測器單價（車用、機器人）", "6", "6／10 美元", "美元", "感測器", "線 6 只有相機模組單價（25 美元）", "Assumed", "PL 實體 AI 子列", "線模型無值（自設）"),
           ("工業與社會基礎設施感測器 FY2026 營收水準", "6", "100（60–150）", "¥B", "I&SS 子列", "公司不揭露", "Assumed", "PL 實體 AI 子列", "線模型無對應金額（自設）"),
           ("人形出貨、工業機器人裝機等其他線變數", "2a／2b", "未直接使用", "—", "—", "已含在線 6 相機與工業感測需求內", "—", "無", "未直接讀（避免重複）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化說明（第五批補充第 2 節第 3 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 子列占 FY2026 合併營收（情境 B，推估）"); RE.cell(m, 3, f"=Val!B{r_pai1}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司不揭露 I&SS 用途別；由線 6 需求 × 單價 × 份額推估"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 子列占 FY2030 合併營收（情境 B，推估）"); RE.cell(m, 3, f"=Val!B{r_pai3}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "同上"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 子列占估值（情境 B 分部價值合計）"); RE.cell(m, 3, f"=Val!B{r_pai2}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "實體 AI 子列 DCF ÷ 分部價值合計"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 子列由情境 C 到情境 A 使每股價值變動（日圓）"); RE.cell(m, 3, f"=Val!B{r_paiw}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "已扣控股折價"); RE[f"C{m}"].number_format = "#,##0"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定")
    RE.cell(m, 3, '="' + "、".join(f'{nm[k].split("（")[0]} "&TEXT(Val!C{r_tab[k]},"0%")&"' for k in ("gns", "mus", "isso", "pic", "ets")) + '（占情境 B 分部價值合計；實體 AI 子列約 "&TEXT(Val!B' + str(r_pai2) + ',"0.0%")&"）"')
    RE.cell(m, 9, "評等由遊戲、音樂與其他 I&SS 的利益與倍數、控股折價決定；實體 AI 子列不是評等的決定因素")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("記憶體漲價與主機世代末期（硬體成本上升、新機銷量續減、次世代主機開發費）", "否（只在 gnsn、mtgt_gns 的區間內）",
              "公司說 FY2026 硬體損益約與前一年相同、FY2027 起以不出現大額虧損為原則管理，新機銷量明年續減，次世代主機的部分開發費也會落在明年；三項都沒有單獨建模。遊戲營業利益每年少 100 十億日圓時，上檔約少 5.5 個百分點、評等仍是中立", "記憶體合約價、PS5 出貨、G&NS 季營業利益率"),
             ("主機世代交替與遊戲大作時點（G&NS 占分部價值最大）", "是（gnsn、gnsl、mtgt_gns 的情境）", "情境 C：FY2027 營收 −5%、利益率收斂到 11%", "PlayStation 月活躍帳號、硬體出貨、網路服務營收"),
             ("手機影像感測器需求（中國高階手機分化、智慧手機市場約兩成衰退）", "是（issn、issl、mtgt_iss）", "情境 C：FY2027 −6%", "I&SS 季營收、主要客戶新機規格"),
             ("電影片單集中（FY2026 第 2 季營收 +48%）", "是（picn 的情境）", "高基期，FY2027 基準 −3%", "片單與票房"),
             ("匯率（第 2 季 I&SS 增益含匯率助益）", "否", "未逐年建模；實體 AI 子列以美元換算（fx_usd 有 Sens）", "USDJPY"),
             ("Sony Financial Group 持股價值（1,172.2 百萬股，表決權 17.40%，FVOCI）", "是（sfg_v 低／高）", "以 8729 最新收盤計", "SFG 8729 股價、Sony 處分計畫"),
             ("熊本地震影響（年約 160 億日圓）與新廠投資（與台積電合資）", "否", "已在公司 FY2026 預測內；資本支出 Assumed", "I&SS 季利益、合資出資額"),
             ("Sony Honda Mobility 等新事業虧損（FY2025 449 億、FY2026 約 300 億日圓）", "部分（corp_op）", "含在全部其他與公司費用", "公司說明資料"),
             ("控股折價與永續法倍數（音樂、電影、娛樂科技）", "是（hold_disc、pg_*、ronic_*）", "承重 Assumed；Sens 與反解", "環球音樂等同業同口徑利益（取得後替換）"),
             ("實體 AI 子列規模（公司不揭露用途別）", "是（asp_auto、shr_auto、ind_fy26、paix）", "占估值小", "公司事業說明會用途別營收、車用份額")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([K2Q, K2B, SFGJ, SFGQ, K4Q, SAI, SAB, SAS, YHO, EET, MYN, PNB, PANA, YCL, YCL3, JGB10,
                            L6 + "（情境頁 CAMV、CAM、FAS；輸入頁 CAMV 單價年降幅）", "physical_ai/map/profiles/6758.md（公司檔案；背景，數字未作依據）",
                            "gamebiz：Sony FY2026 第 2 季法說（硬體損益、記憶體成本、次世代主機費用）https://gamebiz.jp/news/435119",
                            "同業 EPS：physical_ai/omnivision、sunny、largan、lg_innotek 各 README.md（情境 B FY2027 EPS）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"Sony Group 索尼（6758.T）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-07（FY2026 第 2 季決算 2026-11-05；資產負債表 2026-09-30 公司 6-K）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 日圓）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Sony 是遊戲、音樂、電影、娛樂科技與影像感測器的綜合集團；影像感測器是車用、機器人與 Robotaxi 相機的核心零件，但車用與工業用只占營收一小部分；股價由遊戲與音樂的利益、手機影像感測器的循環與集團估值折價決定，實體 AI 是小型選擇權"
    RD["A4"] = (f'="在各分部利益率由 FY2026 公司預測線性收斂到 FY2032 假設值、遊戲以同業 EV/NOPAT（情境 B "&TEXT(Val!C{mult["gns"]},"0.0")&" 倍、音樂 "&TEXT(Val!C{mult["mus"]},"0.0")&" 倍）、其他 I&SS 以同業 EV/NOPAT 中位數 "&TEXT(evn_med,"0.0")&" 倍、控股折價 "&TEXT(hold_disc,"0%")&"、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價（整家 DCF 與分部加總各半）"&TEXT(Val!B{r_tp},"#,##0")&" 日圓，上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 十億日圓）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 日圓。整家 DCF "&TEXT(Val!B{r_dcft},"#,##0")&" 日圓"'
    RD["A6"] = "失效條件（可觀察）：2027-05 公布的 FY2026 實績營業利益低於公司預測 1,870（十億日圓）或 FY2027 公司預測營業利益率低於 FY2026；G&NS 營業利益率回落到 11% 以下；I&SS 季營收連續兩季年減且利益率低於 15%；四家遊戲同業的倍數中位數跌破 20 倍稅後營業利益"
    RD["A7"] = (f'="多角化：實體 AI 子列（I&SS 之下的車用與工業用影像感測，推估）占 FY2026 合併營收 "&TEXT(Val!B{r_pai1},"0.0%")&"、FY2030 "&TEXT(Val!B{r_pai3},"0.0%")&"，占估值 "&TEXT(Val!B{r_pai2},"0.0%")&"；情境 C 到情境 A 只使每股價值變動 "&TEXT(Val!B{r_paiw},"#,##0")&" 日圓。評等主要由遊戲與網路服務（占情境 B 分部價值 "&TEXT(Val!C{r_tab["gns"]},"0%")&"）、音樂（"&TEXT(Val!C{r_tab["mus"]},"0%")&"）與其他 I&SS（"&TEXT(Val!C{r_tab["isso"]},"0%")&"）決定，不反映實體 AI 前景。金融事業已於 2025-10-01 部分分拆（保留約 11.7 億股，改列 FVOCI，以 8729 收盤計）。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：集團各分部的利益能否支持高於現價的價值？答：情境 B "&TEXT(Val!C{r_tps},"#,##0")&" 日圓（整家 DCF "&TEXT(Val!C{r_dcfs},"#,##0")&"、分部加總 "&TEXT(Val!C{r_sotp},"#,##0")&"）、加權 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓，對現價 "&TEXT(px,"#,##0")&" 日圓上檔 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"；現價為情境 B FY2027 EPS 的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍。問：實體 AI 有多重要？答：實體 AI 子列占估值 "&TEXT(Val!B{r_pai2},"0.0%")&"，每股約 "&TEXT(Val!B{r_pai_ps},"#,##0")&" 日圓，結論不靠它（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(tempfile.gettempdir(), "lo_sony")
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
                subprocess.run(["pkill", "-f", "lo_sony"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    return dict(tp=V[f"B{VR['tp']}"].value, pai=V[f"B{VR['pai_ps']}"].value, dcf=V[f"B{VR['dcf']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
                gate=V[f"C{VR['gate']}"].value, sotp=V[f"B{VR['sotw']}"].value, scen=[V[f"{c}{VR['tps']}"].value for c in "BCD"], impd=V[f"B{VR['impd']}"].value, wacc=wb["DCF"]["B7"].value)

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="sony_"); paths = []; VR = None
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

DRV = {"g_anc": "FY2026 實績相對公司預測", "gm_fy26": "FY2026 毛利率", "oth_g": "全部其他營收年增", "asp_dec": "感測器單價年降幅（線 6）", "asp_auto": "車用影像感測器單價",
       "shr_auto_B": "車用影像感測器份額（情境 B）", "cam_up_B": "每車相機數年增（情境 B）", "asp_rbt": "機器人用影像感測器單價", "shr_rbt": "機器人用影像感測器份額",
       "ind_fy26": "工業感測器 FY2026 營收", "fx_usd": "美元兌日圓", "pai_m_B": "實體 AI 子列利益率（情境 B）", "pai_s2c": "實體 AI 銷售資本比", "pai_prem": "實體 AI 折現率加碼",
       "paix": "實體 AI 子列營收水準乘數",
       "gnsn_B": "遊戲營收年增 FY2027（情境 B）", "gnsl_B": "遊戲營收年增 FY2028–32（情境 B）", "musn_B": "音樂營收年增 FY2027（情境 B）", "musl_B": "音樂營收年增 FY2028–32（情境 B）",
       "picn_B": "電影營收年增 FY2027（情境 B）", "picl_B": "電影營收年增 FY2028–32（情境 B）", "etsn_B": "娛樂科技營收年增 FY2027（情境 B）", "etsl_B": "娛樂科技營收年增 FY2028–32（情境 B）",
       "issn_B": "其他 I&SS 營收年增 FY2027（情境 B）", "issl_B": "其他 I&SS 營收年增 FY2028–32（情境 B）", "elim_r": "公司與消去比率",
       "mtgt_gns_B": "遊戲 FY2032 利益率（情境 B）", "mtgt_mus_B": "音樂 FY2032 利益率（情境 B）", "mtgt_pic_B": "電影 FY2032 利益率（情境 B）", "mtgt_ets_B": "娛樂科技 FY2032 利益率（情境 B）",
       "mtgt_iss_B": "其他 I&SS FY2032 利益率（情境 B）", "corp_op": "全部其他與公司費用", "madj": "各分部利益率額外調整", "gm_fc": "毛利率（FY2027 起）", "nonop": "業外淨額", "tax_w": "有效稅率",
       "nci_fc": "非支配股東損益", "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "內容與營運資金投資 ÷ 營收", "pay_r": "配息率", "sfg_v": "SFG 持股市值",
       "stub_k": "淨現金推算用的半年現金流比例（FY2026 下半年 ÷ 全年）", "erp": "股權風險溢酬", "beta": "β", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC 調整", "hold_disc": "控股折價",
       "evn_med": "影像感測同業 EV/NOPAT 中位數", "pg_gns_B": "遊戲永續成長率（情境 B）", "pg_mus_B": "音樂永續成長率（情境 B）", "pg_pic_B": "電影永續成長率（情境 B）",
       "pg_ets_B": "娛樂科技永續成長率（情境 B）", "ronic_gns": "遊戲 RONIC", "ronic_mus": "音樂 RONIC", "ronic_pic": "電影 RONIC", "ronic_ets": "娛樂科技 RONIC"}
DRV.update({"evg_med": "遊戲同業 EV/NOPAT 中位數", "tv_rev": "電視事業移出營收", "tv_op": "電視事業移出營業利益", "tv_cash": "電視事業移轉對價","roll_k": "淨現金推到目標時點", "w_dcf": "整家 DCF 權重（低＝只用分部加總、高＝只用 DCF）", "w_peer": "同業倍數權重（低＝改回永續法）"})
FXD = {"evn_med": EV_MED, "evg_med": GP_MED, "beta": BETA_B, "sfg_v": SFG_SH * SFG_NOW / 1000}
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
    px0 = in_val("px", "base")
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
    # WACC＝9% 案（第五批補充第 4 節）
    w9 = run_cases([("w9", {"wacc_adj": 0.09 - base["wacc"]})])["w9"]
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    cases.append(dict(drv="WACC＝9%（第五批補充第 4 節）", set=f"wacc_adj＝{0.09 - base['wacc']:+.4f}", key="wacc_adj", **w9))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"], round(c["gate"], 1))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("hold_disc", 0.10, -0.40, 0.60, "控股折價（負值＝溢價；其他不變，整本重算）"),
                                    ("madj", 0.0, -0.08, 0.08, "FY2027 起各分部營業利益率額外調整（三情境同動）"),
                                    ("wacc_adj", 0.0, -0.035, 0.06, "WACC 調整（三情境同動；影響整家 DCF、永續法倍數與實體 AI DCF）"),
                                    ("paix", 1.0, 0.0, 40.0, "實體 AI 子列營收水準乘數（FY2027 起，三情境同動）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.3f}～{hi_:+.3f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="sonyf_"); raw = os.path.join(tmp, NAME)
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
    json.dump(dict(company="sony", ticker="6758.T", model_sheet="Q",
                   official_segments=[dict(name=e, label=f"{SEGN[k]} 營收", period="FY2025（2026年3月期）實績", value=r25, unit="¥B", source=K4Q)
                                      for k, e, z, _g, _o, r25, o25, r24, o24 in SEG] +
                                     [dict(name="All Other", label="All Other（全部其他）營收", period="FY2025（2026年3月期）實績", value=89.1, unit="¥B", source=K4Q)],
                   sublines=[dict(parent="Imaging & Sensing Solutions", labels=["子列：實體 AI（車用與工業用影像感測）營收", "子列：其他 I&SS（手機、相機等）營收"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）"],
                   note="官方報告分部五個（G&NS、Music、Pictures、ET&S、I&SS）加 All Other；Financial Services 自 FY2025 起列停業單位（2025-10-01 部分分拆）。I&SS 之下的實體 AI 子列（車用與工業用影像感測）與其他 I&SS 為命題拆分，公司不揭露金額（Q 頁標「未揭露」）；PL 頁三情境另有「檢查：I&SS 子列合計 − I&SS 分部」核對列。Q 頁第 2 季與預測欄的全部其他與公司費用合併列示（公司口徑）。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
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
                       for k in ("gns", "mus", "pic", "ets", "isso", "pai", "oth"))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f0(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gate_txt = ("收支關卡（情境 B）在下列 " + str(len(gneg)) + " 個單一輸入案例轉為負值：" + "；".join(f"{c['drv']}（{c['gate']:,.0f}）" for c in gneg) + "。") if gneg else "全部單一輸入案例的收支關卡（情境 B）都為正。"
    w9 = [c for c in sens['cases'] if c['drv'].startswith("WACC＝9%")][0]
    YS = range(2023, 2033)
    B_ = PR["B"]
    peers = "、".join(f"{lab.split('（')[0]} {inv(_k):.1f}" for _k, lab, *_ in PEERS)
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    mults = "、".join(SEGZ[k] + " " + format(V["C" + str(VR["mult_" + k])].value, ".1f") for k in ("gns", "mus", "pic", "ets"))
    dist_ = g(f"B{VR['dist']}")
    bnd_ = g("B" + str(VR["bnd"]))
    bnote = (f"加權目標價 {f0(tp)} 日圓、上檔 {pc(up)}，距最近級距邊界只剩 {dist_:.1f} 個百分點（升一級／降一級目標價 {bnd_} 日圓；降一級＝放空）。" if dist_ < 5 else f"距最近級距邊界 {dist_:.1f} 個百分點（升一級／降一級目標價 {bnd_} 日圓）。")
    txt = f"""# physical_ai/sony — Sony Group 索尼（6758.T）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

東證 Prime 上市（亞太掛牌；另有 NYSE ADR）；3 月決算（IFRS）。FY2026＝2027年3月期（2026-04-01～2027-03-31）。所屬線：線 6 共用零組件，6B 影像感測（`physical_ai/lines/components/`）。本 README 的數字由 `build_sony.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

**評等與邊界的距離：** {bnote}

## 多角化與評等由誰決定（先讀）
{RD['A7'].value}

- 實體 AI 子列＝I&SS 之下的車用影像感測器（線 6 全部輕型車相機需求 × 每車相機數年增 × 單價 × Sony 份額）＋機器人與 Robotaxi 影像感測器（線 6 相機需求 × 單價 × 份額）＋工業與社會基礎設施感測器（FY2026 水準 Assumed × 線 6 工業感測市場成長）。公司不揭露 I&SS 用途別金額，**整個子列是推估（Assumed）**，不是公司數字。
- 實體 AI 子列每股價值約 {g(f"B{VR['pai_ps']}"):,.0f} 日圓（現價 {inv('px'):,.0f} 日圓）；評等由遊戲、音樂、其他 I&SS 的利益與倍數、控股折價決定，**不要把本評等讀成實體 AI 前景的判斷**。

## 分部表（情境 B；Val 頁）
| 分部 | 分部價值（十億日圓） | 占分部價值合計 | 方法 | 倍數或折現率 | 標記 |
|---|---|---|---|---|---|
{segtab}

分部價值合計 {g(f"C{VR['sum']}"):,.0f}；控股折價 {g(f"C{VR['disc']}"):,.0f}（{inv('hold_disc'):.0%}，Assumed，區間 0–30%）；淨現金（現金 − 有息借款 − 租賃負債）{g(f"C{VR['nc']}"):,.0f}；Sony Financial Group 持股市值（1,172.2 百萬股，FVOCI，以 8729 最新收盤計）{g(f"C{VR['inv']}"):,.0f}；少數股東權益（帳面）{g(f"C{VR['mi']}"):,.0f}；股權價值 {g(f"C{VR['eq']}"):,.0f}（十億日圓）。**權益法投資（帳面 349）不另加**：權益法損益已含在分部營業利益，分部 NOPAT × 倍數已把它資本化，再加帳面會重複計算（v0.1.1 選擇刪除 inv_v 的估值引用；另一選項是把權益法損益移出分部營業利益後保留帳面，但公司未揭露各分部權益法損益，無法拆）。

## 修正紀錄（12 月 25 日，v0.2）
- 目標價由「只用分部加總、其中多數分部用永續法」改為整家 DCF 與分部加總各半。永續法是現金流折現的變形，原本等於只有一種方法。
- 遊戲改用任天堂、Capcom、萬代南夢宮、Nexon 的企業價值對稅後營業利益倍數；音樂（環球音樂）沒有取得同口徑利益，仍用永續法。
- 分部利益改乘目標時點往後 12 個月（原本只用 FY2027）；淨現金推到目標時點；期間股利改用最近一次已發放的 25 日圓。
- 補上電視事業移轉給 TCL 主導的新公司（原模型漏掉）：FY2027 起扣除營收（金額為假設），加計移轉對價。
- 控股折價 10% 沒有找到可引用的統計，標為假設，區間放寬到 0–30%。
- Sony Financial Group 持股改用公司揭露的持股數 1,172.2 百萬股（原本用分拆時的比率 16.40% 乘買回後的股數，少算約 72 百萬股）。
- 遊戲同業 Capcom、萬代南夢宮、Nexon 改用 12 月 23 日收盤（原為 12 月 18 日，和任天堂、Sony 不同天），Nexon 股數改 781.2 百萬股、稅後營業利益改用現行模型值。
- 舜宇光學換算用的港元、人民幣匯率接上每週換價。
- 影像感測同業中豪威、大立光的股數與稅後營業利益改讀兩家現行 v0.2 模型（原為 v0.1）。
- 補修（12 月 25 日）：舜宇光學的 FY2027 稅後營業利益也改讀現行 v0.2 模型（4,637.4→4,436.4 百萬元人民幣；倍數中位數不變，只影響保守情境用的第一四分位）。

## 未找到與限制（先讀）
- **遊戲同業**：任天堂、Capcom、萬代南夢宮、Nexon 四家 EV/NOPAT，中位數 {inv('evg_med'):.1f} 倍；四家股價都隨每週收盤更新。Sony 遊戲利益率低於這幾家，未調整，是偏高的一邊。
- **沒有單獨建模**：記憶體漲價推高主機成本、新機銷量續減、次世代主機開發費（公司說 FY2027 起以不出現大額虧損為原則管理；見 Risk 頁）。
- **沒有計入的資產**：帳上其他非流動金融資產 1,341.4 十億日圓扣掉 SFG 後，還有其他策略持股與非股權項目，明細未取得；全數計入的上限約使上檔加 5 個百分點。
- **仍用永續法的分部**：音樂、電影、娛樂科技。永續法 EV/NOPAT＝(1 − g ÷ RONIC) ÷ (WACC − g)（g、RONIC 為 Assumed）；四個分部採用倍數（情境 B）：{mults} 倍。環球音樂有股價但沒有取得同口徑利益。
- **其他 I&SS 的同業**：本專案已有模型的 4 家影像感測與相機同業（{peers}），中位數 {inv('evn_med'):.2f} 倍，情境 A／C 用第三／第一四分位；只有豪威是純影像感測器同業。相對倍數係數 1.00（未調整）。Samsung、onsemi 收盤檔無報價（報價日未取得）。
- **未找到**：I&SS 用途別營收（車用、工業）與利益；Sony 車用份額只有公司 FY2024 說法 37% 與 FY2026 目標 43%；資本支出金額；FY2023 繼續營業口徑的營業利益與淨利（只取得資料商的營收與毛利）；環球音樂同口徑利益；電視事業營收與損益。
- **資料口徑**：歷史營收、營業利益、稅前、淨利、EPS 為公司 6-K（繼續營業口徑）；資產負債（現金、借款、租賃、權益法投資、少數股東權益）與股數為公司 2026-09-30 財務狀態表（6-K）；毛利與歸屬母公司權益（只作對照）為資料商轉錄。公司口徑 2026-03-31 借款合計 1,669.7＝借款 1,042.0＋租賃 627.7（已調和）；2026-09-30 借款含 7/15 音樂事業收購承接的有擔保借款 308.7。SFG 持股自 2026-06-25 起改列 FVOCI 權益工具（在其他非流動金融資產 1,341.4 內），本模型只計 SFG 一項，其他策略持股不計。
- **代表性與方法限制（核對建議）**：其他 I&SS 的 4 家同業只有豪威是純影像感測器同業，中位數代表性有限。
- **折舊與資本支出**：折舊以分部 Adjusted OIBDA − 營業利益推得（非 IFRS）；資本支出 6% 為 Assumed；FY2026 內容與營運資金投資由公司營業現金流預測 1,600 倒推。{gate_txt}
- **WACC 9% 時的評等**（第五批補充第 4 節）：加權目標價 {f0(w9['tp'])} 日圓（{pc(w9['tp'] / inv('px') - 1)}），估值評等 {w9['rt']}。
- rf、CRP 沿用較早取值（跨模型一致，逾期）。賣方平均目標價 {f0(inv('cons_tp'))}（22 位，12 月 9 日頁面）只作對照。公司檔案中的外部數字未經本模型查核，不作依據。
- **Comparable 取用年度**：分部倍數乘目標時點往後 12 個月的利益（FY2027 占 {inv('f12_w'):.0%}、FY2028 占 {1 - inv('f12_w'):.0%}）。其他 I&SS 同業倍數為 EV/NOPAT：分子＝最新收盤市值 − 各同業模型的淨現金（含長期投資與少數股東權益的處理，依各模型 DCF 頁定義），分母＝各同業模型情境 B FY2027 NOPAT（往後 12 個月上下；不是賣方共識）。v0.1 誤用 P/E × NOPAT，v0.1.1 更正。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價為模型 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍；公司 FY2026 營業利益預測已上修兩次（1,600 → 1,720 → 1,870），上修主要來自遊戲與電影。**結論主要建立在 Assumed 與 Derived 輸入上**：遊戲同業倍數未調整差異、音樂等分部的永續成長率與 RONIC、控股折價、各分部 FY2032 利益率與 FY2027 起的成長率；公司預測本身是 Interested-party。實體 AI 子列（線 6 推導）不是承重項。

## 估值（評價日 2026-09-30；目標時點 {RD['A2'].value.split('目標價時點 ')[-1]}）
| 情境 | 分部價值合計（十億日圓） | 其中實體 AI 子列 | 整家 DCF（日圓） | 分部加總（日圓） | 情境目標價（日圓） | 收支關卡（FY2026–30 FCF 扣股利，¥B） |
|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 日圓**（整家 DCF {g(f"B{VR['dcf']}"):,.0f} 與分部加總 {g(f"B{VR['sotw']}"):,.0f} 各半），現價 {inv('px'):,.0f}，上檔 {pc(up)}，估值評等 **{rt0}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.0f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 折現：{g(f"B{VR['wk']}")}（WACC／ke／g／實體 AI 折現率）；整家 DCF（標準版 FCFF，占目標價一半）{g(f"B{VR['dcf']}"):,.0f} 日圓。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；現行前瞻 P/E（現價 ÷ FY2026 公司預測淨利每股）{inv('pe_self'):.2f} 倍。

## 營收與標準損益（情境 B，¥B；FY2023–25 實績、FY2026 公司預測、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 遊戲與網路服務 | {yr('B','seg_gns')} |
| 音樂 | {yr('B','seg_mus')} |
| 電影 | {yr('B','seg_pic')} |
| 娛樂科技與服務 | {yr('B','seg_ets')} |
| 實體 AI 子列（命題模組） | {yr('B','s_pai')} |
| 其他 I&SS | {yr('B','s_isso')} |
| 影像與感測解決方案 | {yr('B','seg_iss')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（日圓） | {yr('B','eps','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |
| 實體 AI 子列占合併營收 | {yr('B','paish','{:.1%}')} |

- FY2023 只取得營收與毛利（其餘「—」）；FY2023–25 的實體 AI 子列公司不揭露。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 永續法倍數的 g 與 RONIC（pg_*、ronic_*）、控股折價（hold_disc） | 環球音樂、華納音樂同日倍數；Sony 分部投入資本揭露 |
| 遊戲與音樂利益率（mtgt_gns、mtgt_mus）與成長（gnsn、musn） | 公司季度分部營業利益、PlayStation 月活躍帳號、串流訂閱營收 |
| 其他 I&SS 成長與利益率（issn、issl、mtgt_iss） | I&SS 季營收、手機出貨、主要客戶新機感測器規格 |
| 實體 AI 子列（asp_auto、shr_auto、cam_up、ind_fy26、pai_m） | 公司事業說明會的車用份額與用途別營收、車用相機每車顆數 |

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
- 線 6 共用零組件 v0.2（`{L6}`）：線模型的「下游取數」頁沒有相機與工業感測列，本模型讀「情境」頁 CAMV（全部輕型車車用相機需求）、CAM（機器人與 Robotaxi 相機需求）、FAS（工業感測與機器視覺市場）的低／基準／高列（作情境 C／B／A），會計年度以 9／3 月數加權；單價年降幅讀「輸入」頁 CAMV 列。
- 與線模型不一致或線模型沒有的自設值：(1) `cam_up`（每車相機數年增 +6%／+3%／0%）——線 6 每車用量固定；(2) Sony 份額、感測器單價、工業感測器金額水準——線模型無值。
- 多角化比重（實體 AI 子列占營收與占估值、評等由哪個分部決定）列在「對帳」頁末段。

## 檔案
- `build_sony.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對與 HTML。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/sony`、`python3 tools/company_html/check_company_html.py physical_ai/sony`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`、`python3 tools/model_governance/excel_names.py --check <xlsx>`。

## 版本紀錄
- v0.2（2026-12-25）：估值方法重做，見「修正紀錄」；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {rt0}。
- v0.1（2026-12-07）：初版；加權目標價 3,491 日圓、上檔 −19.0%、估值評等中立（凍結文字）。
- v0.1.1（2026-12-07）：其他 I&SS 改用同業 EV/NOPAT（v0.1 誤用 P/E）；刪除權益法投資帳面的重複計入。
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
