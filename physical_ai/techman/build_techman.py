# 達明機器人 Techman Robot（4585.TW）個股模型 v0.2 建置腳本 — AI實體應用 Project（線 2a 工業機器人：協作）
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md
# 用法：python3 physical_ai/techman/build_techman.py
#   1. 讀線模型「下游取數」（線 2a 協作裝機、線 2b 人形出貨與售價）→ 建基準檔（公式）→ LibreOffice 重算
#   2. 敏感度與反解：複製基準檔、改 In 頁 E 欄輸入、整本重算（快照寫回 Sens／Recon）
#   3. 建成品 → 重算 → 錯誤值掃描 → 核對程式 → 產生 README.md、segments.json、sens.json
# 金額單位：新台幣百萬元（NT$M）；EPS、股價：新台幣元；股數：百萬股。會計年度＝曆年（IFRS）
import datetime, hashlib, json, os, re, shutil, signal, subprocess, sys, tempfile
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
DIST = os.path.join(HERE, "dist")
TMP = os.path.join(tempfile.gettempdir(), "techman_build")
VER = "0.2"
OUT = f"20261225_達明機器人個股模型_v{VER}.xlsx"
BOLD = Font(bold=True); BLUE = Font(color="0000FF")
HDR = PatternFill("solid", fgColor="DDEBF7"); SUB = PatternFill("solid", fgColor="EDEDED")
WRAP = Alignment(wrap_text=True, vertical="top")
SC = "BAC"; SCN = {"A": "樂觀", "B": "基準", "C": "保守"}; LSC = {"A": "hi", "B": "base", "C": "lo"}
VCOL = {"A": "C", "B": "D", "C": "E"}

# ---------------- 來源 ----------------
FF = "https://financialfilings.com/filings/tri-4585/"
S_Q3 = f"達明機器人 115 年第 3 季合併財務報告（202603_4585_AI1.pdf，2026-11-12 公告）；經 {FF}interim-quarterly-report/2026/76167895/ 擷取"
S_AR = f"達明機器人 115 年刊行年報（FY2025；2025_4585_20260527FE4.pdf，2026-05）；經 {FF}annual-report/2026/47980116/ 擷取"
S_SA = "stockanalysis.com 財報頁（S&P Global Market Intelligence 轉錄；https://stockanalysis.com/quote/tpe/4585/financials/ 之損益表、資產負債表、現金流量表；2026-11-29 讀取）"
S_SAS = "stockanalysis.com 統計頁（https://stockanalysis.com/quote/tpe/4585/statistics/；頁面資料日 2026-10-15）"
S_MR = "公開資訊觀測站月營收申報，經 https://histock.tw/stock/4585/每月營收 與 https://winvest.tw/News/Detail/97985（2026-11-10）轉錄"
S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
S_L2A = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"
S_L2B = "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx"
S_UDN0730 = "經濟日報 2026-07-30 達明第 2 季財報（https://money.udn.com/money/story/5607/9659020）"
S_UDN0428 = "經濟日報 2026-04-28 達明第 1 季財報（https://udn.com/news/story/7253/9469883）"
S_UA0824 = "優分析（轉載鉅亨網）2026-08-24 達明自動化展（https://uanalyze.com.tw/articles/2652553899）"
S_UAQ2 = "優分析 達明 2026 年第 2 季法說整理（https://uanalyze.com.tw/articles/6366256342）"
S_SD0324 = "財報狗 2026-03-24 達明人形機器人時程（https://statementdog.com/news/16023）"
S_UAIPO = "優分析 達明上市首日報導（2025-09 底；https://uanalyze.com.tw/articles/9377132956）"
S_CTEE0108 = "工商時報 2026-01-08 達明 2025 年 12 月營收（https://www.ctee.com.tw/news/20260108700244-430502）"
S_RF = "Trading Economics「Taiwan 10Y Bond Yield」2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield）；與 physical_ai/hiwin 及其他台股模型同值（跨模型共用取值）"
S_DAMO = "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 版：Taiwan 0.78%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html）；與 physical_ai/hiwin 同值"
S_DOBOT = "stockanalysis.com 統計頁（https://stockanalysis.com/quote/hkg/2432/statistics/；頁面資料日 2026-09-21）：股數 439.96 百萬股、淨現金 23.1 億港元、近四季營收 7.5669 億港元"
S_DOOSAN = "stockanalysis.com 統計頁（https://stockanalysis.com/quote/krx/454910/statistics/；頁面資料日 2026-09-10）：股數 64.82 百萬股、淨現金 1,686.9 億韓元、近四季營收 561.4 億韓元"
CO = "發行公司（對自家前景的說法偏樂觀）"
MEDIA = "媒體轉述公司或法人說法（二手；公司對自家前景偏樂觀、法人有交易利益）"
VENDOR = "資料商轉錄（中立，但非公司原文；分母為本專案模型值或資料商統計）"

N = None
# ---------------- 歷史（Hist 頁；新台幣百萬元） ----------------
S_MR11 = "Win 投資 2026-12-09 達明 11 月營收（2.01 億元，月增 29.27%、年增 42.67%；前 11 月 18.52 億元、年增 14.1%）https://winvest.tw/News/Detail/99846"
S_THALES = "money-link 2026-12-10（漲停；11 月營收；與法國 Thales 簽全球策略合作，未揭露金額或台數）https://ww2.money-link.com.tw/realtimenews/NewsContent.aspx?PU=0014&SN=76130900"
HP = ["FY2023", "FY2024", "FY2025", "9M25", "9M26", "3Q26"]   # C..H；I＝4Q25（FY2025 − 9M25）
HIST = [  # 鍵, 項目, 值（依 HP）, 標記, 來源, 說明
    ("rev", "營業收入", [1260.02, 1481.037, 1822.095, 1346.741, 1495.166, 499.549], "Verified", f"FY2024、FY2025：{S_AR}（財務狀況與績效檢討）；9M、3Q：{S_Q3}；FY2023：{S_SA}", "FY2023 為資料商轉錄（公司原文未直接讀取）：營收＝營業成本＋毛利"),
    ("cogs", "營業成本", [676.21, 719.814, 893.097, 658.387, 720.212, 233.492], "Verified", "同上", ""),
    ("gp", "營業毛利", [583.81, 761.223, 928.998, 688.354, 774.954, 266.057], "Verified", "同上", ""),
    ("opex", "營業費用合計（推銷＋管理＋研發）", [624.22, 739.578, 817.873, 604.646, 682.710, 240.659], "Verified", "同上", "9M26：推銷 274.198、管理 72.405、研發 336.107"),
    ("rd", "　其中：研究發展費用", [285.65, 346.58, 384.5, 282.544, 336.107, 121.788], "Verified", f"FY：{S_SA}；年報：2025 年研發 384,500 千元；9M、3Q：{S_Q3}", ""),
    ("op", "營業利益", [-40.41, 21.645, 111.125, 83.708, 92.244, 25.398], "Verified", "同營業收入列", ""),
    ("nonop", "營業外收入及支出合計", [51.81, 85.090, 41.463, -1.551, 220.030, 72.193], "Verified", "同營業收入列；FY2023＝稅前 − 營業利益（Derived）", "9M26：利息收入 139.668、其他收入 12.053、其他利益及損失 71.724、財務成本 −3.415"),
    ("int", "　其中：利息收入", [N, N, 35.009, 19.700, 139.668, 56.924], "Verified", f"FY2025：{S_AR}（風險事項）；9M、3Q：{S_Q3}", "FY2023、FY2024 利息收入單列：未找到（資料商併入「利息與投資收益」）"),
    ("pt", "稅前淨利", [11.40, 106.735, 152.588, 82.157, 312.274, 97.591], "Verified", "同營業收入列", ""),
    ("tax", "所得稅費用", [0.22, 12.960, 16.218, 8.953, 35.602, 12.150], "Verified", "同營業收入列；FY2024、FY2025＝稅前 − 本期淨利（與資料商 12.96、16.22 相符）", ""),
    ("ni", "本期淨利（無非控制權益）", [11.18, 93.775, 136.370, 73.204, 276.672, 85.441], "Verified", "同營業收入列", ""),
    ("eps", "基本每股盈餘（元）", [0.12, 1.04, 1.46, 0.81, 2.64, 0.81], "Verified", f"FY：{S_SA}；9M、3Q：{S_Q3}", "9M26 稀釋 2.63；FY2025 稀釋 1.44"),
    ("arm", "商品銷售（機器人手臂）", [N, 1402.207, 1528.246, 1152.139, 1281.050, 473.856], "Verified", f"FY：{S_AR}（主要產品及營業比重：機械手臂及相關零組件）；9M、3Q：{S_Q3} 附註六(二十二) 客戶合約收入細分", "FY2023 產品別：未找到"),
    ("sol", "自動化整合方案", [N, 66.998, 280.539, 189.058, 196.484, 24.209], "Verified", "同上（年報名稱：自動化整合解決方案）", ""),
    ("oth", "其他", [N, 11.832, 13.310, 5.544, 17.632, 1.484], "Verified", "同上", ""),
    ("da", "折舊＋攤銷（含使用權資產折舊）", [74.17, 75.15, 77.47, 57.655, 58.684, N], "Verified", f"FY：{S_SA}（折舊攤銷＋其他攤銷）；9M：{S_Q3}（折舊 50.014＋攤銷 8.670）", ""),
    ("lease", "租賃本金償還", [32.33, 34.36, 40.61, 30.224, 32.670, N], "Verified", f"FY：{S_SA}；9M：{S_Q3}", "本模型把租賃視為營業成本：折舊攤銷加回時扣除本列，淨現金不扣租賃負債"),
    ("cx", "取得不動產、廠房及設備", [31.22, 22.49, 22.69, 12.470, 19.260, N], "Verified", f"FY：{S_SA}；9M：{S_Q3}", ""),
    ("cxi", "取得無形資產", [7.02, 12.46, 12.80, 8.752, 8.265, N], "Verified", "同上", ""),
    ("div", "發放現金股利", [N, N, N, N, 104.609, N], "Verified", S_Q3 + "：114 年度盈餘每股 1.00 元、總額 104,609 千元，115 年發放", "上市前年度未配發（資料商無股利紀錄）"),
]
BS = [  # 鍵, 項目, 2025-12-31, 2026-09-30
    ("cash", "現金及約當現金", 343.042, 403.382),
    ("fvtpl", "透過損益按公允價值衡量之金融資產－流動（貨幣市場基金為主）", 3783.065, 827.648),
    ("fvoci", "透過其他綜合損益按公允價值衡量之金融資產－流動（特別股）", 222.397, 280.670),
    ("amc", "按攤銷後成本衡量之金融資產－非流動（公司債 4,784.193＋特別股 458.876）", 1623.016, 5243.069),
    ("ofa", "其他金融資產－流動（三個月以上定存等）", 734.822, 54.892),
    ("ar", "應收帳款淨額", 159.525, 207.502),
    ("arr", "應收帳款－關係人淨額", 109.067, 151.159),
    ("inv", "存貨", 466.575, 641.443),
    ("ap", "應付帳款", 245.115, 337.250),
    ("cl", "合約負債－流動", 182.246, 269.810),
    ("std", "短期借款", 50.417, 0.0),
    ("lse", "租賃負債（流動＋非流動）", 57.799, 33.849),
    ("eq", "權益總計", 6871.195, 7145.303),
    ("ta", "資產總計", 7749.336, 8178.199),
]

YRS = list(range(2023, 2033)); YC = {y: CL(3 + i) for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
TY = list(range(2025, 2033)); TC = {y: CL(3 + i) for i, y in enumerate(TY)}       # Thesis：C＝2025 … J＝2032
FY = list(range(2027, 2033))

# ---------------- 讀線模型「下游取數」 ----------------
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def read_lines():
    d = {"cobot": {}, "hum": {}, "price": {}}
    wb = openpyxl.load_workbook(os.path.join(ROOT, S_L2A), data_only=True); ws = wb["下游取數"]
    rows = {ws.cell(r, 1).value: (r, ws.cell(r, 5).value) for r in range(5, ws.max_row + 1) if ws.cell(r, 1).value}
    for s in ("lo", "base", "hi"):
        for y in TY:
            k = "IR.inst.cobot.2025.base" if y == 2025 else f"IR.inst.cobot.{y}.{s}"
            r, v = rows[k]; d["cobot"][(s, y)] = (float(v), f"下游取數!E{r}（{k}）")
    for k in ("IR.inst.global.2025.base", "IR.inst.global.2030.base", "IR.share.cobot.2025.base", "IR.share.cobot.2030.base", "IR.payback.cncobot", "IR.share.china_domestic.2025"):
        r, v = rows[k]; d[k] = (float(v), f"下游取數!E{r}（{k}）")
    wi = wb["輸入"]; d["cn_cobot_px"] = (wi["E37"].value, f"輸入!E37（{wi['B37'].value or wi['A37'].value}）")
    wb = openpyxl.load_workbook(os.path.join(ROOT, S_L2B), data_only=True); ws = wb["下游取數"]
    rows = {ws.cell(r, 1).value: r for r in range(5, ws.max_row + 1) if ws.cell(r, 1).value}
    for y in range(2026, 2033):
        r = rows[f"SHIP_{y}"]
        for s, c in (("lo", "C"), ("base", "D"), ("hi", "E")):
            d["hum"][(s, y)] = (float(ws[f"{c}{r}"].value), f"下游取數!{c}{r}（SHIP_{y}）")
    r = rows["HUM_PRICE_2026"]; d["price"]["p26"] = (float(ws[f"D{r}"].value), f"下游取數!D{r}（HUM_PRICE_2026）")
    r = rows["HUM_PRICE_2030"]
    for s, c in (("lo", "C"), ("base", "D"), ("hi", "E")):   # 低出貨情境 BOM 較高（售價較高）
        d["price"][s] = (float(ws[f"{c}{r}"].value), f"下游取數!{c}{r}（HUM_PRICE_2030）")
    return d


# ---------------- In 列 ----------------
def in_rows(L):
    R = []
    def sec(t): R.append(("sec", t))
    def inp(key, item, unit, lo, base, hi, tag, src, inc="", note="", nm=None):
        R.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, inc, note, nm or item), __file__, has_src2=False))
    sec("M0. 市場資料、日期與股數")
    inp("px", "現價（收盤）", "元", N, 171.0, N, "Verified", S_PX + "：4585.TW 171.0", "", "與地圖其他模型同一日；不取較新價格")
    inp("px_date", "股價基準日（as_of）", "日期", N, "=DATE(2026,11,20)", N, "Verified", S_PX, "", "基本面資料截止日 12 月 24 日（第 3 季財報 11 月 12 日公告、11 月營收 12 月 9 日前公告）")
    inp("tp_date", "目標時點（＝EDATE(px_date,12)）", "日期", N, "=EDATE(px_date,12)", N, "Derived", "原則第 10 節第 26 條", "", "")
    inp("val_yrs", "折現期間：評價日 2026-12-31 → 目標時點（年）", "年", N, "=(tp_date-DATE(2026,12,31))/365", N, "Derived", "評價日 2026-12-31（同 repo 慣例）", "", "上檔空間不是年化報酬")
    inp("hold_yrs", "持有期間：股價基準日 → 目標時點（年）", "年", N, "=(tp_date-px_date)/365", N, "Derived", "原則第 10 節第 5 條", "", "")
    inp("fx_usd", "匯率 USD/TWD（線 2b 美元售價 → 新台幣；預測期固定）", "NT$/US$", N, 33.026299, N, "Verified", "Yahoo Finance 日線 2026-11-20 收盤 TWD=X（physical_ai/data/closes2_20261109_20261120.csv）", "", "基準假設匯率固定")
    inp("sh_issued", "已發行股數（2026-09-30）", "百萬股", N, 104.609, N, "Verified", S_Q3 + "：104,609 千股", "", "")
    inp("sh_esop", "員工認股權已認購、待變更登記股數（增資基準日 2026-10-27）", "百萬股", N, 1.173, N, "Verified", S_Q3 + " 期後事項：1,173 千股、每股 57 元，預收股本 66,861 千元已入帳", "", "員工認股權期末流通在外 0 單位（已全數執行或失效）")
    inp("sh_dil", "稀釋：員工酬勞可能發股", "百萬股", N, 0.097, N, "Verified", S_Q3 + "：9M26 稀釋 EPS 計算之員工股票酬勞 97 千股", "", "無限制員工權利新股（年報：無）")
    inp("sh_v", "評價與 EPS 用稀釋股數", "百萬股", N, "=sh_issued+sh_esop+sh_dil", N, "Derived", "＝已發行＋已認購待登記＋稀釋", "", "DCF 標準規格第 3 節；庫藏股：未找到（以 0 計）")

    sec("M1. FY2026 錨點（9M26 實績＋4Q26 模型）")
    inp("grow_q4", "4Q26 營收年增（相對 4Q25；各產品線依 9M26 比重）", "%", 0.169, 0.228, 0.286, "Assumed", S_MR11 + "；" + S_MR + "：10 月 155.658；11 月＝155.658 × 1.2927＝201.2；12 月假設 226.7（年增 14%，與前 11 月累計相同）",
        "", "＝（155.658＋201.2＋198.863×1.14）÷ 475.354 − 1；低＝12 月與去年同額、高＝12 月年增 28%（10、11 月合計年增）；4Q25 基期含 12 月單月新高 198.863", "第四季營收年增")
    inp("opexq_adj", "4Q26 營業費用相對 3Q26 的增減", "%", 0.0, 0.068, 0.10, "Assumed", S_Q3 + "：3Q26 營業費用 240.659（研發 121.788 為單季新高）；4Q25 營業費用 213.227（Hist 頁）", "", "＝213.227 ×（1＋彈性 0.9 × 第四季營收年增 22.8%）÷ 240.659 − 1；第四季營收上修，費用照同一彈性跟著上修；低＝第三季水準", "第四季營業費用增減")

    sec("M2. 命題模組一：協作手臂（既有產品）＝全球協作機器人裝機（線 2a）× 每台全球裝機對應的達明手臂營收")
    for s, v, lo, hi, nt in (("A", 0.05, N, N, "樂觀：直銷與系統整合占比上升、北美與半導體放量，份額與產品組合同時改善"),
                             ("B", 0.0, -0.05, 0.05, "基準：FY2025→FY2026E 該值約持平（Thesis 頁 Derived，約 +1.9%）；份額提升與單價下滑互抵"),
                             ("C", -0.05, N, N, "保守：中國協作本體低價競爭（線 2a：國產協作本體價基準約 8 萬人民幣）壓縮份額與單價")):
        inp(f"dk_{s}", f"情境 {s}：每台全球協作裝機對應的達明手臂營收 年變化（份額 × 單價，FY2027 起每年）", "%/年", lo, v, hi, "Assumed", nt, "",
            "達明年出貨台數與平均單價：未找到（公司未揭露），故不拆份額與單價，只用兩者乘積（Derived）。可證偽指標：年度手臂營收 ÷ IFR 協作裝機", "份額乘單價年變化（情境 B）")
    inp("omron_sh", "OMRON 集團占營收比重（9M26）", "%", N, "=({omc})/Hist!G{rev}", N, "Derived", S_Q3 + " 附註七：對 ORT 202.306＋OMC 76.419 銷貨 ÷ 9M26 營收", "", "FY2024 36.42%、FY2025 22.38%（年報）；只用於尾端敏感度")
    inp("omron_loss", "尾端風險：OMRON 通路營收流失比例（FY2027 起；基準 0）", "%", N, 0.0, 0.5, "Assumed", "原則第 10 節第 19 條：單一客戶占營收一成以上建尾端敏感度（OMRON 為持股 9.46% 的法人董事）", "", "高案 50%；不進基準", "歐姆龍通路流失（尾端）")

    sec("M3. 命題模組二：雙臂與輪式人形新品（TM45S、TM Xplore）＝全球人形出貨（線 2b）× 達明台數份額 × 每台售價（線 2b）")
    for s, v, lo, hi, nt in (("A", 0.001, N, N, "樂觀：廣達集團與半導體客戶產線採用"), ("B", 0.0005, 0.0, 0.001, "基準：小量導入"), ("C", 0.0, N, N, "保守：停留在概念驗證")):
        inp(f"hshare_{s}", f"情境 {s}：達明占全球人形出貨的台數份額（穩態，FY2030 起）", "%", lo, v, hi, "Assumed",
            nt + "；" + S_UA0824 + "：TM45S 2026 年底發售、2027 年起出貨；" + S_UAQ2 + "：TM Xplore 2027 年上半年完成技能訓練後交客戶概念驗證", "",
            "無訂單、無售價、無出貨揭露：純假設，區間 0–0.1%。可證偽指標：公司法說揭露的雙臂與人形出貨台數或營收", "人形與雙臂新品台數份額（情境 B）")
    inp("hramp_fy27", "新品份額爬坡 FY2027（相對穩態）", "x", N, 0.1, N, "Assumed", "TM45S 2027 年起出貨（媒體轉述公司）", "", "FY2026＝0")
    inp("hramp_fy28", "新品份額爬坡 FY2028（相對穩態）", "x", N, 0.4, N, "Assumed", "—", "", "")
    inp("hramp_fy29", "新品份額爬坡 FY2029（相對穩態）", "x", N, 0.7, N, "Assumed", "—", "", "FY2030 起＝1")

    sec("M4. 其他產品線")
    for s, v, lo, hi, nt in (("A", 0.25, N, N, "樂觀：半導體與 AI 伺服器組裝方案放量"), ("B", 0.12, 0.0, 0.25, "基準：隨手臂成長"), ("C", 0.0, N, N, "保守：專案型營收不成長")):
        inp(f"gsol_{s}", f"情境 {s}：自動化整合方案 營收年增（FY2027 起每年）", "%/年", lo, v, hi, "Assumed",
            nt + "；FY2024 67.0 → FY2025 280.5（+319%），9M26 196.5（年增 3.9%），3Q26 單季僅 24.2（專案認列不均；Hist 頁）", "", "區間 0%–25%", "自動化整合方案年增（情境 B）")
    inp("goth", "其他 營收年增（FY2027 起每年）", "%/年", 0.0, 0.05, 0.10, "Assumed", "其他占 9M26 營收 1.2%", "", "", "其他營收年增")

    sec("M5. 損益（標準損益表）")
    inp("gm_base", "毛利率（基準＝9M26 實績）", "%", 0.48, "=Hist!G{gp}/Hist!G{rev}", 0.54, "Derived", "9M26 營業毛利 ÷ 營業收入（Hist 頁）", "",
        "FY2023 46.3%、FY2024 51.4%、FY2025 51.0%、9M26 51.8%；低／高 48%／54%（Assumed）", "毛利率")
    for s, v, nt in (("A", 0.01, "樂觀：直銷與系統整合比重上升改善結構（公司說法，Interested-party）"), ("B", 0.0, "基準：持平"), ("C", -0.03, "保守：中國同業價格戰")):
        inp(f"gmadj_{s}", f"情境 {s}：FY2027 起毛利率加減", "pt", N, v, N, "Assumed", nt, "", "")
    for s, v, lo, hi, nt in (("A", 0.7, N, N, "樂觀：費用增幅低於營收"), ("B", 0.9, 0.6, 1.1, "基準：近三期觀察值平均"), ("C", 1.0, N, N, "保守：人形與新品研發持續墊高費用")):
        inp(f"elas_{s}", f"情境 {s}：營業費用彈性（營業費用年增 ÷ 營收年增；營收衰退時費用不減）", "x", lo, v, hi, "Assumed",
            nt + "；觀察值：FY2024 1.06（費用 +18.5%／營收 +17.5%）、FY2025 0.46（+10.6%／+23.0%）、9M26 1.17（+12.9%／+11.0%）；FY2021–FY2025 四年複合 1.1（" + S_SA + "）", "",
            "區間 0.6–1.1。本模型最承重的假設之一：決定營業利益率能否由 6% 往上。可證偽指標：季報營業費用年增 ÷ 營收年增", "營業費用彈性（情境 B）")
    inp("int_yield", "金融資產收益率（利息收入 ÷ 期初金融資產）", "%", 0.02, "=Hist!G{int}/0.75/((Hist!C{fin}+Hist!D{fin})/2)", 0.035, "Derived", "9M26 利息收入年化 ÷ 平均金融資產（Hist 頁）；" + S_Q3 + "：富邦人壽公司債 3.70%、台積電全球公司債有效利率 4.03%–4.35%、台新金特別股 1.665%", "",
        "低／高 2%／3.5%（Assumed）；只影響淨利、EPS 與收支關卡，不進 FCFF", "金融資產收益率")
    inp("oth_nonop", "其他業外淨額（其他收入＋其他利益及損失 − 財務成本）FY2027 起", "NT$M", -30.0, 0.0, 30.0, "Assumed", "9M26 為 +80.4（含基金評價與匯兌利益）、FY2025 匯兌損失 21.6、FY2024 匯兌利益 31.2（年報）", "", "匯兌與評價損益不可預測，基準 0", "其他業外淨額")
    inp("tax_r", "有效稅率（FY2026–FY2027；9M26 實績）", "%", N, "=Hist!G{tax}/Hist!G{pt}", N, "Derived", "9M26 所得稅 ÷ 稅前（Hist 頁）", "", "FY2024 12.1%、FY2025 10.6%")
    inp("tax_lt", "長期有效稅率（FY2032；FY2027 起線性收斂）", "%", 0.12, 0.17, 0.20, "Assumed", "台灣營利事業所得稅率 20%；研發投資抵減使實際稅率較低（近三年 10.6%–12.1%）", "", "區間 12%–20%；終值用本值", "長期有效稅率")
    inp("payout", "現金股利發放率", "%", N, "=Hist!G{div}/Hist!E{ni}", N, "Derived", "FY2025 盈餘配發現金 104.609 ÷ FY2025 淨利 136.370", "", "只有一年紀錄（上市後首次配息）")

    sec("M6. 折現率與自由現金流（標準版 FCFF；評價日 2026-12-31；資產負債表日 2026-09-30）")
    inp("rf", "無風險利率（台灣 10 年期公債殖利率）", "%", N, 0.0198, N, "Verified", S_RF, "", "2026-11-04 值，距股價日逾 2 個交易日：逾期（跨模型共用，下次全面改版更新）")
    inp("erp", "股權風險溢酬 ERP", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格：5%（敏感度 4–6%）", "", "", "股權風險溢酬")
    inp("crp", "國家風險溢酬 CRP（台灣）", "%", N, 0.0078, N, "Verified", S_DAMO, "", "")
    inp("blume_a", "Blume 調整係數", "x", N, 0.67, N, "Derived", "Blume（1971）；同 repo 其他模型", "", "")
    inp("beta_own", "原始 β：達明（資料商）", "x", N, 0.97, N, "Verified", S_SAS + "：Beta (5Y) 0.97", "", "2025-09-26 上市，實際樣本約 1 年，統計意義有限")
    inp("beta_peer", "原始 β：工業機器人同業中位數（Fanuc 0.98、安川 1.24、上銀 1.08）", "x", N, "=MEDIAN(0.98,1.24,1.08)", N, "Derived", "physical_ai/hiwin 成品 Comps 頁 β（5Y）欄（資料商 stockanalysis.com）", "", "")
    inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=MEDIAN(blume_a*beta_own+1-blume_a,blume_a*beta_peer+1-blume_a)-0.3", "=MEDIAN(blume_a*beta_own+1-blume_a,blume_a*beta_peer+1-blume_a)",
        "=MEDIAN(blume_a*beta_own+1-blume_a,blume_a*beta_peer+1-blume_a)+0.3", "Derived", "＝MEDIAN(各來源 blume_a × 原始 β ＋ 1 − blume_a)", "", "Sens：±0.3（Assumed）", "β")
    inp("kd", "稅前債務成本 kd", "%", N, "=rf+0.01", N, "Assumed", "rf＋1pt；2026-09-30 無銀行借款，WACC 權重為 0", "", "")
    inp("wacc_adj", "WACC 調整（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.01, "Assumed", "Sens：±1pt", "", "", "折現率加減一個百分點")
    inp("g_cap", "永續成長率上限", "%", N, 0.03, N, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", "")
    inp("g_tv", "永續成長率 g（上限與無風險利率取小者）", "%", 0.0098, "=MIN(g_cap,rf)", N, "Derived", "DCF 標準規格", "", "Sens 低：−1pt；高＝上限 rf（與基準同，不另列）", "永續成長率")
    inp("ronic_sp", "RONIC 相對 WACC 的差", "pt", N, 0.0, 0.05, "Assumed", "DCF 標準規格：RONIC＝WACC", "", "Sens：WACC＋5pt", "新投資報酬率高於折現率五個百分點")
    inp("fin_v", "金融資產合計（2026-09-30：現金＋基金＋特別股＋公司債＋定存）", "NT$M", N, "=Hist!D{fin}", N, "Derived", S_Q3 + "：現金 403.382＋FVTPL 827.648＋FVOCI 280.670＋攤銷後成本 5,243.069＋其他金融資產（流動）54.892", "",
        "2025-09 上市現金增資約 49.5 億元後轉投資固定收益商品；其他金融資產－非流動 38.767 未計入")
    inp("fin_k", "金融資產計入比例", "x", 0.9, 1.0, N, "Assumed", "帳面全額計入", "", "低案 90%：公司債與特別股以攤銷後成本入帳，未依市價評價；另有 1 億美元海外投資公司計畫（年報）", "金融資產計入比例")
    inp("debt_v", "銀行借款本金（2026-09-30）", "NT$M", N, "=Hist!D{std}", N, "Verified", S_Q3 + "：短期借款 0", "", "租賃負債 33.849 不扣（租賃本金視為營業成本，見 fc_da）")
    inp("fc_da", "折舊攤銷（扣除租賃本金償還）÷ 營收", "%", N, "=(Hist!G{da}-Hist!G{lease})/Hist!G{rev}", N, "Derived", "9M26（折舊＋攤銷 58.684 − 租賃本金償還 32.670）÷ 營收（Hist 頁）", "",
        "口徑：租賃視為營業成本，使用權資產折舊不加回、租賃負債不列債務")
    inp("fc_cx", "資本支出（含無形資產）÷ 營收", "%", 0.012, "=(Hist!G{cx}+Hist!G{cxi})/Hist!G{rev}", 0.04, "Derived", "9M26（不動產廠房設備 19.260＋無形資產 8.265）÷ 營收（Hist 頁）", "",
        "FY2023–FY2025 為 1.9%–3.0%；低／高 1.2%／4%（Assumed：高案含人形與產能擴充）；資本支出計畫：未找到", "資本支出占營收")
    inp("fc_wc", "營運資金 ÷ 營收（營運資金增加＝本值 × 營收增量）", "%", 0.15, "=Hist!D{wc}/(Hist!G{rev}+Hist!I{rev})", 0.30, "Derived", "2026-09-30（應收＋存貨 − 應付 − 合約負債）÷ 最近四季營收（Hist 頁）", "",
        "2025-12-31 比率 16.9%；低／高 15%／30%（Assumed）", "營運資金占營收")
    inp("t_tgt", "目標時點距評價日（年）", "年", N, 1.0, N, "Derived", "評價日 2026-12-31 → 2027-12-31", "", "")
    inp("dps_tgt", "評價日到目標時點的每股股利（FY2026 盈餘，2027 年發放）", "元", N, "=payout*PL!F§EPSB§", N, "Derived", "發放率 × FY2026 EPS（情境 B）", "", "")

    sec("M7. Comparable（核心業務：有獲利工業機器人同業前瞻本益比 與 協作純同業 EV ÷ 營收 兩法；另加金融資產帳面）")
    for k, nm, px, eps, src in (("pe_fanuc", "Fanuc 6954.T", 5047.0, 287.83, "physical_ai/fanuc 成品 PL 頁情境 B FY2027 EPS 287.83 日圓（README：FY2027 情境 B EPS 287.8）"),
                                ("pe_yask", "安川電機 6506.T", 3180.0, 210.84, "physical_ai/yaskawa v0.2 成品 PL 頁「基本 EPS（円）」FY2027E 210.84 日圓（v0.1 為 193.79）"),
                                ("pe_hiwin", "上銀 2049.TW", 242.5, 14.375, "physical_ai/hiwin v0.2 成品 PL 頁情境 B FY2027E EPS 14.375 元（v0.1 為 12.04）"),
                                ("pe_inov", "匯川技術 300124.SZ", 52.66, 2.221, "physical_ai/inovance v0.2 成品：情境 B FY2027 EPS 2.221 元（v0.1 為 2.255）"),
                                ("pe_estun", "埃斯頓 002747.SZ", 24.25, 0.1982, "physical_ai/estun v0.3 成品：情境 B FY2027 EPS 0.1982 元（v0.1 為 0.19）")):
        inp(k, f"前瞻本益比：{nm}（2026-11-20 收盤 ÷ 本專案模型 FY2027 EPS）", "x", N, f"={px}/{eps}", N, "Derived", f"收盤 {px:g}（{S_PX}）÷ {src}", VENDOR,
            "分母為本專案各模型情境 B 的 FY2027 EPS（非市場共識；日本公司會計年度月份不同）。會計口徑：日本 IFRS／日本基準、中國會計準則、台灣 IFRS；P/E 為股權口徑")
    inp("pe_peer", "有獲利工業機器人同業前瞻本益比中位數（5 家）", "x", "=MIN(pe_fanuc,pe_yask,pe_hiwin,pe_inov,pe_estun)", "=MEDIAN(pe_fanuc,pe_yask,pe_hiwin,pe_inov,pe_estun)", "=32.04*88.82/86.6", "Derived", "5 家中位數；少於 8 家不做迴歸", "",
        "低＝5 家最低；高＝恒立液壓（601100.SS，上銀模型的線性傳動同業）前瞻本益比，換算到最新收盤（資料商頁面 32.04 倍、頁面股價 86.6 元人民幣）。匯川現在就是中位數，當高案沒有作用；埃斯頓因獲利基期低為離群值，不作高案", "工業機器人同業本益比")
    inp("evs_dobot", "前瞻 EV ÷ 營收：越疆 2432.HK（2026-11-20 收盤 ÷ 本專案模型 FY2027 營收）", "x", N, "=(14.4*439.96-2310)/7.8426*6.6665/1002.71", N, "Derived", "收盤 14.4 港元（" + S_PX + "）× 股數 − 淨現金，÷ 每美元 7.8426 港元 × 每美元 6.6665 人民幣（11 月 20 日收盤錨點，隨每週換價更新），÷ physical_ai/dobot v0.1 成品情境 B FY2027 營收 1,002.71 百萬元人民幣；" + S_DOBOT, VENDOR,
        "虧損（近四季營業利益率 −12.9%）；股數、淨現金為 2026-09-21 頁面值（逾期）。v0.1 用近四季營收 756.69 百萬港元（倍數約高五成）：越疆 2026 年上半年六軸年增 110%、達明前 11 月年增 14%，近四季倍數把越疆的高成長也套給達明；改用前瞻營收，與本益比法同口徑")
    inp("evs_doosan", "EV ÷ 近四季營收：Doosan Robotics 454910.KS（2026-11-20 收盤；只作敏感度高案）", "x", N, "=(47500*64.82-168690)/56140", N, "Derived", "收盤 47,500 韓元（" + S_PX + "）× 股數 − 淨現金，÷ 近四季營收；" + S_DOOSAN, VENDOR,
        "虧損（近四季營業利益率 −104%）、營收規模小，倍數為離群值；不進基準")
    inp("evs_peer", "協作純同業 前瞻 EV ÷ 營收（基準＝越疆；乘 FY2028 營收）", "x", "=evs_dobot*0.5", "=evs_dobot", "=SQRT(evs_dobot*evs_doosan)", "Derived", "協作純同業只有 2 家且相差約 10 倍：基準取越疆（規模與獲利狀況較接近），高＝兩家幾何平均，低＝越疆的一半（Assumed）", "",
        "承重輸入。Universal Robots 為 Teradyne 部門、無獨立報價；Rainbow Robotics（277810.KQ）營收極小，未納入。前瞻營收共識未找到，分母用本專案越疆模型；倍數為未來 12 個月，乘 12 個月後的未來 12 個月（FY2028）", "協作同業企業價值對營收倍數")
    inp("w_evs", "核心業務估值中「EV ÷ 營收法」的權重（其餘為本益比法）", "x", 0.0, 0.5, 1.0, "Assumed", "達明有獲利但營業利益率僅約 6%：本益比法反映現有獲利，EV ÷ 營收法反映市場對協作純同業的定價；各半", "",
        "承重輸入；Sens 低＝只用本益比法、高＝只用 EV ÷ 營收法", "營收倍數法權重")
    inp("rel_k", "相對倍數調整係數", "x", N, 1.0, N, "Assumed", "1.00（未調整：上市僅約 14 個月，缺達明對同業的相對倍數歷史）", "", "承重輸入")
    inp("dcf_w", "DCF 權重（其餘為 Comparable）", "x", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設 DCF 50%＋Comparable 50%", "", "", "現金流折現法權重")
    for s, v in (("A", 0.25), ("B", 0.5), ("C", 0.25)):
        inp(f"w_{s}", f"情境權重 {s}", "x", N, v, N, "Assumed", "DCF 標準規格：預設 25／50／25", "", "")
    inp("evs_ttm", "越疆 EV ÷ 近四季營收（只用於 Sens 對照：前版口徑）", "x", N, "=(14.4*439.96-2310)/756.69", N, "Derived", S_DOBOT, VENDOR, "近四季營收 756.69 百萬港元；不進基準")
    inp("evs_fy", "營收倍數乘哪一個年度的營收（2028＝目標時點的未來 12 個月；2027＝前版口徑，只用於 Sens）", "年", N, 2028, N, "Derived", "同業倍數為未來 12 個月 → 乘 FY2028；近四季倍數 → 乘 FY2027", "", "")
    return R


def hdr(ws, r, labels, c0=1):
    for j, h in enumerate(labels, c0):
        if h in ("", None): continue
        c = ws.cell(r, j, h); c.font = BOLD; c.fill = HDR; c.alignment = WRAP


NAMES = []
def defname(wb, name, ref):
    assert not re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", name) and not re.match(r"[RrCc][0-9]", name), name
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
    if name not in NAMES: NAMES.append(name)


def build(path, L, sens=None):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    RD = wb.create_sheet("README"); IN = wb.create_sheet("In"); H = wb.create_sheet("Hist"); TH = wb.create_sheet("Thesis"); PL = wb.create_sheet("PL")
    D = wb.create_sheet("DCF"); V = wb.create_sheet("Val"); SE = wb.create_sheet("Sens"); RC = wb.create_sheet("Recon"); DZ = wb.create_sheet("對帳"); SO = wb.create_sheet("Sources")
    cells = {}
    # ================= Hist =================
    H["A1"] = "Hist — 歷史財務（新台幣百萬元；EPS 元）。藍字＝原文或資料商轉錄；黑字＝相加減（Derived）。公司僅有單一應報導部門（機器人手臂之製造、銷售及保固維修）；產品線為財報附註「客戶合約收入之細分」"
    hdr(H, 3, ["鍵", "項目"] + HP + ["4Q25（FY2025 − 9M25）", "標記", "來源", "來源誘因", "說明"])
    hr = {}; r = 4
    for key, item, vals, tag, src, note in HIST:
        H.cell(r, 1, key); H.cell(r, 2, item)
        for j, v in enumerate(vals):
            if v is not None:
                c = H.cell(r, 3 + j, v); c.font = BLUE; c.number_format = "0.00" if key == "eps" else "#,##0.000"
        if key in ("rev", "cogs", "gp", "opex", "rd", "op", "nonop", "int", "pt", "tax", "ni", "arm", "sol", "oth"):
            H[f"I{r}"] = f"=E{r}-F{r}"; H[f"I{r}"].number_format = "#,##0.000"
        H.cell(r, 10, tag); H.cell(r, 11, src); H.cell(r, 13, note or None); hr[key] = r; r += 1
    r += 1
    H.cell(r, 1, "核對列（應為 0）").font = BOLD; r += 1
    for lab, f in (("檢查：毛利 −（營收 − 營業成本）（應為 0）", "{c}{gp}-({c}{rev}-{c}{cogs})"), ("檢查：營業利益 −（毛利 − 營業費用）（應為 0）", "{c}{op}-({c}{gp}-{c}{opex})"),
                   ("檢查：稅前 −（營業利益＋業外）（應為 0）", "{c}{pt}-({c}{op}+{c}{nonop})"), ("檢查：本期淨利 −（稅前 − 所得稅）（應為 0）", "{c}{ni}-({c}{pt}-{c}{tax})"),
                   ("檢查：產品線合計 − 營業收入（應為 0；FY2023 產品別未找到）", "{c}{arm}+{c}{sol}+{c}{oth}-{c}{rev}")):
        H.cell(r, 1, lab)
        for c in "CDEFGHI":
            if "產品線" in lab and c == "C": continue
            H[f"{c}{r}"] = "=ROUND(" + f.format(c=c, **hr) + ",6)"
        r += 1
    r += 1
    H.cell(r, 1, "資產負債表科目").font = BOLD; r += 1
    hdr(H, r, ["鍵", "項目", "2025-12-31", "2026-09-30", "", "", "", "", "", "標記", "來源"]); r += 1
    b = {}
    for key, item, v1, v2 in BS:
        H.cell(r, 1, "b_" + key); H.cell(r, 2, item)
        for c, v in (("C", v1), ("D", v2)):
            H[f"{c}{r}"] = v; H[f"{c}{r}"].font = BLUE; H[f"{c}{r}"].number_format = "#,##0.000"
        H.cell(r, 10, "Verified"); H.cell(r, 11, S_Q3 + "（2025-12-31 為比較欄）"); b[key] = r; r += 1
    H.cell(r, 1, "b_fin"); H.cell(r, 2, "金融資產合計（現金＋FVTPL＋FVOCI＋攤銷後成本＋其他金融資產－流動）")
    for c in "CD": H[f"{c}{r}"] = "=" + "+".join(f"{c}{b[k]}" for k in ("cash", "fvtpl", "fvoci", "amc", "ofa")); H[f"{c}{r}"].number_format = "#,##0.000"
    H.cell(r, 10, "Derived"); H.cell(r, 11, "加總"); b["fin"] = r; r += 1
    H.cell(r, 1, "b_wc"); H.cell(r, 2, "營運資金（應收帳款含關係人＋存貨 − 應付帳款 − 合約負債）")
    for c in "CD": H[f"{c}{r}"] = f"={c}{b['ar']}+{c}{b['arr']}+{c}{b['inv']}-{c}{b['ap']}-{c}{b['cl']}"; H[f"{c}{r}"].number_format = "#,##0.000"
    H.cell(r, 10, "Derived"); H.cell(r, 11, "加減"); b["wc"] = r; r += 2
    H.cell(r, 1, "其他揭露").font = BOLD; r += 1
    hdr(H, r, ["鍵", "項目", "值", "", "", "", "", "", "", "標記", "來源", "來源誘因"]); r += 1
    o = {}
    OTH = [("ort", "9M26 對 Omron Robotics and Safety Technologies 銷貨", 202.306, "Verified", S_Q3 + " 附註七", ""),
           ("omc", "9M26 對 Omron Corporation 銷貨", 76.419, "Verified", S_Q3 + " 附註七", ""),
           ("rp", "9M26 關係人銷貨合計（含廣達電腦 72.692、聯屬公司 83.877）", 467.784, "Verified", S_Q3 + " 附註七", ""),
           ("om24", "OMRON 占營收 FY2024", 0.3642, "Verified", S_AR, ""), ("om25", "OMRON 占營收 FY2025", 0.2238, "Verified", S_AR + "；另客戶 A 占 11.03%", ""),
           ("oct", "2026 年 10 月營收", 155.658, "Verified", S_MR, ""), ("nov", "2026 年 11 月營收", 201.2, "Verified", S_MR11, ""), ("dec25", "2025 年 12 月營收", 198.863, "Verified", S_CTEE0108, ""), ("on_yoy", "2026 年 10、11 月合計營收年增（4Q25 − 2025 年 12 月 為基期）", "=0", "Derived", "本頁相除", ""), ("ytd_yoy", "2026 年 1–11 月累計營收年增", 0.141, "Verified", S_MR11, ""),
           ("cum", "2017 年以來累計出貨（台；截至上市時）", 18000, "Interested-party", S_UAIPO + "：累計出貨約 1.8 萬台、市占約 4–10%、全球前三大", MEDIA),
           ("gd26", "公司對 2026 年營收成長的說法（下緣）", 0.20, "Interested-party", S_UAIPO + "：2026 年估至少 2–3 成成長空間", CO + "；上市時說法"),
           ("gm_cons", "法人預期毛利率", 0.50, "Interested-party", S_SD0324 + "：法人預期毛利率可維持 50% 高檔", MEDIA),
           ("cagr_pr", "研調機構：全球協作機器人市場 2025–2034 年複合成長率", 0.327, "Interested-party", S_UDN0428 + " 引 Precedence Research", "研調機構（銷售報告，傾向高估成長）"),
           ("emp", "員工人數（2026-03-31）", 472, "Verified", S_AR + "：直接 54、間接 418", ""),
           ("tw25", "地區別 FY2025：台灣／中國／日本／歐洲／其他", "18.7%／28.9%／11.2%／15.5%／25.7%", "Verified", S_AR, ""),
           ("tw26", "地區別 9M26：台灣／中國／日本／歐洲／其他", "25.5%／25.9%／9.7%／16.3%／22.6%", "Derived", S_Q3 + " 附註六(二十二)：381.824／386.624／145.214／243.903／337.601", ""),
           ("hold", "主要股東：廣明光電 66.68%、台灣歐姆龍 9.46%", "—", "Verified", S_AR + "（董事持股）", "")]
    for key, item, v, tag, src, inc in OTH:
        H.cell(r, 1, key); H.cell(r, 2, item); H[f"C{r}"] = v; H[f"C{r}"].font = BLUE
        H.cell(r, 10, tag); H.cell(r, 11, src); H.cell(r, 12, inc or None); o[key] = r; r += 1
    H[f"C{o['on_yoy']}"] = f"=(C{o['oct']}+C{o['nov']})/(I{hr['rev']}-C{o['dec25']})-1"; H[f"C{o['on_yoy']}"].font = Font(); H[f"C{o['on_yoy']}"].number_format = "0.0%"
    r += 1
    H.cell(r, 1, "FY2026 錨點（9M26 實績＋4Q26 模型）").font = BOLD; r += 1
    hdr(H, r, ["鍵", "項目", "9M26", "4Q26E", "FY2026E", "", "", "", "", "標記", "來源"]); r += 1
    a = {}
    def arow(k, lab, f9, f4, note):
        nonlocal r
        H.cell(r, 1, "a26_" + k); H.cell(r, 2, lab); H[f"C{r}"] = f9; H[f"D{r}"] = f4; H[f"E{r}"] = f"=C{r}+D{r}"
        for c in "CDE": H[f"{c}{r}"].number_format = "#,##0.000"
        H.cell(r, 10, "Derived"); H.cell(r, 11, note); a[k] = r; r += 1
    arow("rev", "營業收入", f"=G{hr['rev']}", f"=I{hr['rev']}*(1+grow_q4)", "4Q26＝4Q25 ×（1＋grow_q4）")
    for k, lab in (("arm", "商品銷售（機器人手臂）"), ("sol", "自動化整合方案"), ("oth", "其他")):
        arow(k, lab, f"=G{hr[k]}", f"=D{a['rev']}*G{hr[k]}/G{hr['rev']}", "4Q26 依 9M26 產品線比重（Assumed）")
    arow("cogs", "營業成本", f"=G{hr['cogs']}", f"=D{a['rev']}*(1-gm_base)", "4Q26 毛利率＝gm_base（9M26）")
    arow("opex", "營業費用", f"=G{hr['opex']}", f"=H{hr['opex']}*(1+opexq_adj)", "4Q26＝3Q26 ×（1＋opexq_adj）")
    arow("op", "營業利益", f"=G{hr['op']}", f"=D{a['rev']}-D{a['cogs']}-D{a['opex']}", "")
    arow("int", "利息收入", f"=G{hr['int']}", f"=H{hr['int']}", "4Q26＝3Q26")
    arow("nonop", "營業外收入及支出", f"=G{hr['nonop']}", f"=D{a['int']}", "4Q26 只計利息收入（其他損益以 0 計）")
    arow("pt", "稅前淨利", f"=G{hr['pt']}", f"=D{a['op']}+D{a['nonop']}", "")
    arow("tax", "所得稅", f"=G{hr['tax']}", f"=D{a['pt']}*tax_r", "")
    arow("ni", "本期淨利", f"=G{hr['ni']}", f"=D{a['pt']}-D{a['tax']}", "")
    H.cell(r, 1, "檢查：FY2026E 產品線合計 − 營業收入（應為 0）"); H[f"E{r}"] = f"=ROUND(E{a['arm']}+E{a['sol']}+E{a['oth']}-E{a['rev']},6)"; r += 1
    for col, w in zip("ABCDEFGHIJKLM", [10, 46, 12, 12, 12, 12, 12, 12, 14, 10, 70, 24, 50]): H.column_dimensions[col].width = w
    H.freeze_panes = "C4"
    fm = dict(hr); fm.update(fin=b["fin"], wc=b["wc"], std=b["std"], omc=f"Hist!C{o['ort']}+Hist!C{o['omc']}")

    # ================= In =================
    IN["A1"] = ("In — 輸入（藍字＝輸入；黑字＝公式）。基準欄 E 進主模型；D／F「敏感度低／高」只用於 Sens 頁（一次動一個參數），不進目標價。"
                "情境 A（樂觀）／B（基準）／C（保守）的專屬輸入另列（鍵尾 _A／_B／_C），最後一節「情境驅動對照」並排展示。新台幣百萬元，股價與 EPS 為元，股數百萬股")
    IN["A2"] = "標記：Verified（附出處）、Interested-party（寫明誰與誘因）、Analogy（寫明類比對象）、Assumed、Derived；Analogy／Assumed 以 D／F 給區間。查不到寫「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因", "說明", "白話標籤"])
    r = 4; inrow = {}
    for row in in_rows(L):
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        key, item, unit, lo, base, hi, tag, src, inc, note, nm = row
        if sens and sens.get("override", {}).get(key) is not None: base = sens["override"][key]
        IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
        for j, v in ((4, lo), (5, base), (6, hi)):
            if v is None: continue
            if isinstance(v, str) and "{" in v: v = v.format(**fm)
            c = IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
            c.number_format = "0.00%" if unit in ("%", "pt", "%/年") else ("yyyy-mm-dd" if unit == "日期" else "#,##0.000")
        IN.cell(r, 7, tag); IN.cell(r, 8, src); IN.cell(r, 9, inc or None); IN.cell(r, 10, note or None); IN.cell(r, 11, nm)
        defname(wb, key, f"In!$E${r}"); inrow[key] = r; r += 1
    last_in = r
    r += 1
    IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    FAM = [("dk", "每台全球協作裝機對應的達明手臂營收 年變化", "%/年", "命題模組一"), ("hshare", "達明占全球人形出貨的台數份額（穩態）", "%", "命題模組二"),
           ("gsol", "自動化整合方案 營收年增", "%/年", "其他產品線"), ("gmadj", "FY2027 起毛利率加減", "pt", "損益"), ("elas", "營業費用彈性", "x", "損益")]
    for k, item, unit, note in FAM:
        IN.cell(r, 1, k + "_scn"); IN.cell(r, 2, item); IN.cell(r, 3, unit)
        for j, s in zip((4, 5, 6), "ABC"):
            IN.cell(r, j, f"=E{inrow[f'{k}_{s}']}").number_format = "0.00%" if unit != "x" else "0.00"
        IN.cell(r, 8, f"引用 In 頁 {k}_A／{k}_B／{k}_C；{note}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重"); IN.cell(r, 3, "x")
    for j, s in zip((4, 5, 6), "ABC"): IN.cell(r, j, f"=E{inrow[f'w_{s}']}").number_format = "0%"
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); scn_w_row = r; r += 1
    IN.cell(r + 1, 1, "註：線模型的情境值不是 In 頁輸入：情境 A 讀線模型「高」、情境 B 讀「基準」、情境 C 讀「低」（Thesis 頁，附來源儲存格）；其他輸入情境不分化，其不確定以 Sens 呈現")
    for col, w in zip("ABCDEFGHIJK", [12, 56, 9, 11, 12, 11, 15, 80, 28, 50, 26]): IN.column_dimensions[col].width = w
    IN.freeze_panes = "D4"
    cells.update(in_last=last_in, inrow=inrow, hr=hr, a=a, o=o, b=b, scn_row=scn_w_row)

    # ================= Thesis（線模型取數＋命題模組的線層級輸入） =================
    TH["A1"] = "Thesis — 命題模組的線層級輸入：全部讀線模型成品「下游取數」頁（藍字＝建置時讀入的值，附來源檔與儲存格）；情境 A 讀「高」、情境 B 讀「基準」、情境 C 讀「低」"
    TH["A2"] = "式：協作手臂營收＝全球協作裝機 × 每台全球裝機對應的達明手臂營收（＝份額 × 單價，Derived）；新品營收＝全球人形出貨 × 達明台數份額 × 每台售價 × 匯率"
    hdr(TH, 3, ["項目", "單位"] + [f"CY{y}" for y in TY] + ["標記", "來源檔", "來源儲存格（CY2026；其餘年同一 ID 樣式）"])
    tr = {}; r = 4
    for s, nm in (("lo", "低"), ("base", "基準"), ("hi", "高")):
        TH.cell(r, 1, f"全球協作機器人裝機（線 2a，{nm}）"); TH.cell(r, 2, "台")
        for y in TY: TH[f"{TC[y]}{r}"] = L["cobot"][(s, y)][0]; TH[f"{TC[y]}{r}"].font = BLUE; TH[f"{TC[y]}{r}"].number_format = "#,##0"
        TH.cell(r, 11, "Verified" if s == "base" else "Derived"); TH.cell(r, 12, S_L2A); TH.cell(r, 13, L["cobot"][(s, 2026)][1] + "；CY2025 為 IFR 實績（三情境相同）"); tr[("cobot", s)] = r; r += 1
    for s, nm in (("lo", "低"), ("base", "基準"), ("hi", "高")):
        TH.cell(r, 1, f"全球人形機器人出貨（線 2b，{nm}）"); TH.cell(r, 2, "台")
        for y in TY[1:]: TH[f"{TC[y]}{r}"] = L["hum"][(s, y)][0]; TH[f"{TC[y]}{r}"].font = BLUE; TH[f"{TC[y]}{r}"].number_format = "#,##0"
        TH.cell(r, 11, "Derived"); TH.cell(r, 12, S_L2B); TH.cell(r, 13, L["hum"][(s, 2026)][1] + "；口徑：全球、含小型機"); tr[("hum", s)] = r; r += 1
    TH.cell(r, 1, "人形每台售價 2026（線 2b，基準；美元）"); TH.cell(r, 2, "US$"); TH[f"D{r}"] = L["price"]["p26"][0]; TH[f"D{r}"].font = BLUE
    TH.cell(r, 11, "Derived"); TH.cell(r, 12, S_L2B); TH.cell(r, 13, L["price"]["p26"][1] + "；全尺寸出廠價＝製造成本 ÷（1 − 毛利率）"); tr["p26"] = r; r += 1
    for s, nm in (("lo", "低出貨情境"), ("base", "基準"), ("hi", "高出貨情境")):
        TH.cell(r, 1, f"人形全尺寸售價 2030（線 2b，{nm}；美元）"); TH.cell(r, 2, "US$"); TH[f"H{r}"] = L["price"][s][0]; TH[f"H{r}"].font = BLUE
        TH.cell(r, 11, "Derived"); TH.cell(r, 12, S_L2B); TH.cell(r, 13, L["price"][s][1]); tr[("p30", s)] = r; r += 1
    for s, nm in (("lo", "低出貨情境"), ("base", "基準"), ("hi", "高出貨情境")):
        TH.cell(r, 1, f"人形每台售價路徑（{nm}；2026→2030 幾何內插，2031 起持平）"); TH.cell(r, 2, "US$")
        for y in TY[1:]:
            TH[f"{TC[y]}{r}"] = (f"=$D${tr['p26']}*($H${tr[('p30', s)]}/$D${tr['p26']})^(({y}-2026)/4)" if y <= 2030 else f"=H{r}")
            TH[f"{TC[y]}{r}"].number_format = "#,##0"
        TH.cell(r, 11, "Derived"); TH.cell(r, 12, "本頁"); TH.cell(r, 13, "線 2b 只給 2026、2030 兩點：內插與 2031 起持平為本模型自設（與線模型不一致處，見「對帳」頁）"); tr[("pp", s)] = r; r += 1
    r += 1
    TH.cell(r, 1, "達明手臂營收 ÷ 全球協作裝機（元／台；Derived）").font = BOLD; r += 1
    TH.cell(r, 1, "FY2025 實績：商品銷售（機器人手臂）÷ 全球協作裝機"); TH.cell(r, 2, "元／台"); TH[f"C{r}"] = f"=Hist!E{hr['arm']}*1000000/C{tr[('cobot', 'base')]}"; TH[f"C{r}"].number_format = "#,##0"
    TH.cell(r, 11, "Derived"); tr["k25"] = r; r += 1
    TH.cell(r, 1, "FY2026E：錨點手臂營收 ÷ 線 2a 基準裝機"); TH.cell(r, 2, "元／台"); TH[f"D{r}"] = f"=Hist!E{a['arm']}*1000000/D{tr[('cobot', 'base')]}"; TH[f"D{r}"].number_format = "#,##0"
    TH.cell(r, 11, "Derived"); tr["k26"] = r; r += 1
    TH.cell(r, 1, "FY2025→FY2026E 變化"); TH[f"D{r}"] = f"=D{tr['k26']}/C{tr['k25']}-1"; TH[f"D{r}"].number_format = "0.0%"; TH.cell(r, 11, "Derived"); tr["dk26"] = r; r += 1
    TH.cell(r, 1, "線 2a 基準：全球協作裝機 2026–2032 年複合成長"); TH[f"D{r}"] = f"=(J{tr[('cobot', 'base')]}/D{tr[('cobot', 'base')]})^(1/6)-1"; TH[f"D{r}"].number_format = "0.0%"; TH.cell(r, 11, "Derived"); tr["cagr"] = r; r += 1
    for col, w in zip("ABCDEFGHIJKLM", [58, 8, 11, 11, 11, 11, 11, 11, 11, 11, 10, 60, 70]): TH.column_dimensions[col].width = w

    # ================= PL =================
    PL["A1"] = ("PL — 命題模組 → 產品線營收 → 標準損益表 → 現金流（新台幣百萬元；IFRS 法定財報口徑，即 GAAP）。FY2023–FY2025＝實績；FY2026＝9M26 實績＋4Q26 模型；"
                "FY2027–FY2032＝模型。情境 B 在最上方（主列），其下為情境 A、C。單一應報導部門；產品線＝財報附註收入細分")
    PR = {}; pr0 = 3
    P = lambda y: YC[y - 1]
    for s in SC:
        p = {}; r = pr0; ls = LSC[s]
        PL.cell(r, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        for j in range(1, 13): PL.cell(r, j).fill = SUB
        r += 1
        hdr(PL, r, ["項目", "說明"] + [f"FY{y}{'A' if y <= 2025 else 'E'}" for y in YRS]); p["hdr"] = r; r += 1
        def prow(k, lab, f, fmt="#,##0.0", note=""):
            nonlocal r
            PL.cell(r, 1, lab); PL.cell(r, 2, note or None); p[k] = r
            for y in YRS:
                v = f(y)
                if v is not None: PL[f"{YC[y]}{r}"] = v; PL[f"{YC[y]}{r}"].number_format = fmt
            r += 1
        hc = {2023: "C", 2024: "D", 2025: "E"}
        hist = lambda k, y: f"=Hist!{hc[y]}{hr[k]}"
        c_ = lambda k, y: f"{YC[y]}{p[k]}"
        prow("inst", "全球協作機器人裝機（線 2a；台）", lambda y: None if y < 2025 else f"=Thesis!{TC[y]}{tr[('cobot', ls)]}", "#,##0", f"線模型「{ {'hi': '高', 'base': '基準', 'lo': '低'}[ls] }」情境")
        prow("k", "每台全球協作裝機對應的達明手臂營收（元／台）", lambda y: None if y < 2025 else (f"=Hist!E{hr['arm']}*1000000/{c_('inst', y)}" if y == 2025 else
             f"=Hist!E{a['arm']}*1000000/{c_('inst', y)}" if y == 2026 else f"={P(y)}{r}*(1+dk_{s})"), "#,##0", "份額 × 單價（Derived）；FY2027 起每年 ×（1＋年變化）")
        prow("armc", "商品銷售：協作手臂（既有產品，命題）", lambda y: None if y < 2026 else (f"=Hist!E{a['arm']}" if y == 2026 else f"={c_('inst', y)}*{c_('k', y)}/1000000*(1-omron_sh*omron_loss)"),
             note="FY2026＝錨點；之後＝裝機 × 每台對應營收")
        prow("hship", "全球人形機器人出貨（線 2b；台）", lambda y: None if y < 2026 else f"=Thesis!{TC[y]}{tr[('hum', ls)]}", "#,##0")
        prow("hpx", "人形每台售價（線 2b；美元）", lambda y: None if y < 2026 else f"=Thesis!{TC[y]}{tr[('pp', ls)]}", "#,##0")
        prow("hsh", "達明占全球人形出貨的台數份額", lambda y: None if y < 2026 else (0 if y == 2026 else f"=hshare_{s}*hramp_fy{y % 100}" if y <= 2029 else f"=hshare_{s}"), "0.000%")
        prow("newp", "商品銷售：雙臂與輪式人形新品（命題）", lambda y: None if y < 2026 else f"={c_('hship', y)}*{c_('hsh', y)}*{c_('hpx', y)}*fx_usd/1000000", note="出貨 × 份額 × 售價 × 匯率")
        prow("arm", "商品銷售（機器人手臂） 營收", lambda y: (None if y == 2023 else hist("arm", y)) if y <= 2025 else f"={c_('armc', y)}+{c_('newp', y)}", note="產品線（FY2023 產品別未找到）")
        prow("sol", "自動化整合方案 營收", lambda y: (None if y == 2023 else hist("sol", y)) if y <= 2025 else (f"=Hist!E{a['sol']}" if y == 2026 else f"={P(y)}{r}*(1+gsol_{s})"), note="產品線")
        prow("oth", "其他 營收", lambda y: (None if y == 2023 else hist("oth", y)) if y <= 2025 else (f"=Hist!E{a['oth']}" if y == 2026 else f"={P(y)}{r}*(1+goth)"), note="產品線")
        prow("rev", "營收（合併）", lambda y: hist("rev", y) if y <= 2025 else f"={c_('arm', y)}+{c_('sol', y)}+{c_('oth', y)}", note="FY2026 起＝產品線加總")
        prow("chk1", "檢查：產品線合計 − 合併營收（應為 0）", lambda y: None if y == 2023 else f"=ROUND({c_('arm', y)}+{c_('sol', y)}+{c_('oth', y)}-{c_('rev', y)},6)", "0.000")
        prow("chk2", "檢查：子列合計 − 商品銷售（應為 0）", lambda y: None if y < 2026 else f"=ROUND({c_('armc', y)}+{c_('newp', y)}-{c_('arm', y)},6)", "0.000")
        prow("yoy", "營收年增率", lambda y: None if y == 2023 else f"={c_('rev', y)}/{P(y)}{p['rev']}-1", "0.0%")
        prow("cogs", "營業成本", lambda y: hist("cogs", y) if y <= 2025 else (f"=Hist!E{a['cogs']}" if y == 2026 else f"={c_('rev', y)}*(1-(gm_base+gmadj_{s}))"))
        prow("gp", "毛利", lambda y: f"={c_('rev', y)}-{c_('cogs', y)}")
        prow("gm", "毛利率", lambda y: f"={c_('gp', y)}/{c_('rev', y)}", "0.0%")
        prow("opex", "營業費用（推銷＋管理＋研發）", lambda y: hist("opex", y) if y <= 2025 else (f"=Hist!E{a['opex']}" if y == 2026 else f"={P(y)}{r}*(1+elas_{s}*MAX(0,{c_('yoy', y)}))"),
             note="FY2027 起＝前一年 ×（1＋彈性 × 營收年增）")
        prow("opexr", "營業費用率", lambda y: f"={c_('opex', y)}/{c_('rev', y)}", "0.0%")
        prow("op", "營業利益", lambda y: f"={c_('gp', y)}-{c_('opex', y)}")
        prow("opm", "營業利益率", lambda y: f"={c_('op', y)}/{c_('rev', y)}", "0.0%")
        p["fin"] = r + 16   # 期末金融資產列（下方固定位置；建完後 assert）
        prow("int", "　其中：利息收入", lambda y: (None if y <= 2024 else hist("int", y)) if y <= 2025 else (f"=Hist!E{a['int']}" if y == 2026 else f"=int_yield*{P(y)}{p['fin']}"),
             note="FY2027 起＝收益率 × 期初金融資產；FY2023–FY2024 單列未找到")
        prow("nonop", "業外收支淨額（其他收入）", lambda y: hist("nonop", y) if y <= 2025 else (f"=Hist!E{a['nonop']}" if y == 2026 else f"={c_('int', y)}+oth_nonop"))
        prow("pt", "稅前利益", lambda y: f"={c_('op', y)}+{c_('nonop', y)}")
        prow("taxr", "有效稅率", lambda y: f"={YC[y]}{r + 1}/{c_('pt', y)}" if y <= 2026 else f"=tax_r+(tax_lt-tax_r)*({y}-2027)/5", "0.0%", "FY2027 起由 tax_r 線性收斂到 tax_lt")
        prow("tax", "所得稅", lambda y: hist("tax", y) if y <= 2025 else (f"=Hist!E{a['tax']}" if y == 2026 else f"={c_('pt', y)}*{c_('taxr', y)}"))
        prow("ni", "稅後淨利", lambda y: f"={c_('pt', y)}-{c_('tax', y)}", note="無非控制權益")
        prow("nim", "淨利率", lambda y: f"={c_('ni', y)}/{c_('rev', y)}", "0.0%")
        prow("niy", "淨利年增率", lambda y: None if y == 2023 else f"={c_('ni', y)}/{P(y)}{p['ni']}-1", "0.0%")
        prow("eps", "EPS（元；FY2026 起為稀釋股數）", lambda y: hist("eps", y) if y <= 2025 else (f"=Hist!G{hr['eps']}+Hist!D{a['ni']}/sh_v" if y == 2026 else f"={c_('ni', y)}/sh_v"), "0.00",
             "FY2023–FY2025 為申報基本 EPS；FY2026＝9M26 申報＋4Q26 模型淨利 ÷ 評價股數")
        prow("da", "折舊攤銷（扣除租賃本金償還）", lambda y: f"=Hist!{hc[y]}{hr['da']}-Hist!{hc[y]}{hr['lease']}" if y <= 2025 else (f"=(Hist!G{hr['da']}-Hist!G{hr['lease']})*4/3" if y == 2026 else f"=fc_da*{c_('rev', y)}"),
             note="租賃視為營業成本")
        prow("cx", "資本支出（含無形資產）", lambda y: f"=Hist!{hc[y]}{hr['cx']}+Hist!{hc[y]}{hr['cxi']}" if y <= 2025 else (f"=(Hist!G{hr['cx']}+Hist!G{hr['cxi']})*4/3" if y == 2026 else f"=fc_cx*{c_('rev', y)}"))
        prow("dwc", "營運資金增加", lambda y: None if y <= 2025 else (f"=(Hist!D{b['wc']}-Hist!C{b['wc']})+fc_wc*(Hist!D{a['rev']}-Hist!I{hr['rev']})" if y == 2026 else f"=fc_wc*({c_('rev', y)}-{P(y)}{p['rev']})"),
             note="FY2026＝前三季實際變動＋第四季模型")
        prow("nopat", "NOPAT（＝營業利益 ×（1 − 有效稅率））", lambda y: None if y <= 2025 else f"={c_('op', y)}-MAX(0,{c_('op', y)})*{c_('taxr', y)}")
        prow("fcff", "FCFF（＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", lambda y: None if y <= 2025 else f"={c_('nopat', y)}+{c_('da', y)}-{c_('cx', y)}-{c_('dwc', y)}")
        prow("div", "現金股利發放", lambda y: None if y <= 2025 else (f"=Hist!G{hr['div']}" if y == 2026 else f"=payout*{P(y)}{p['ni']}"), note="FY2026＝實付；之後＝發放率 × 上年淨利")
        prow("fcfe", "股東自由現金流扣股利（＝稅後淨利＋折舊攤銷 − 資本支出 − 營運資金增加 − 股利）", lambda y: None if y <= 2025 else f"={c_('ni', y)}+{c_('da', y)}-{c_('cx', y)}-{c_('dwc', y)}-{c_('div', y)}")
        assert r == p["fin"], (r, p["fin"])
        prow("fin", "期末金融資產", lambda y: None if y <= 2025 else (f"=fin_v+Hist!D{a['ni']}+({c_('da', y)}-{c_('cx', y)})/4-fc_wc*(Hist!D{a['rev']}-Hist!I{hr['rev']})" if y == 2026 else f"={P(y)}{r}+{c_('fcfe', y)}"),
             note="FY2026＝2026-09-30 帳面＋第四季模型現金流")
        prow("newsh", "新品（命題二）營收 ÷ 合併營收", lambda y: None if y <= 2025 else f"={c_('newp', y)}/{c_('rev', y)}", "0.0%")
        PR[s] = p; pr0 = r + 1
    for col, w in zip("ABCDEFGHIJKL", [54, 34] + [11] * 10): PL.column_dimensions[col].width = w
    PL.freeze_panes = "C3"
    _c = IN.cell(inrow["dps_tgt"], 5); _c.value = _c.value.replace("§EPSB§", str(PR["B"]["eps"]))
    cells["PR"] = PR; cells["tr"] = tr

    # ================= DCF =================
    D["A1"] = ("DCF — 標準版 FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032 期中慣例；"
               "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），為負時以 0 計（虧損業務不假設永續經營）。口徑：租賃視為營業成本（折舊攤銷扣除租賃本金、租賃負債不列債務）；金融資產以帳面另加，利息收入不進 FCFF")
    dk = {}
    for i, (k, lab, f, fmt) in enumerate((("ke", "股權成本 ke＝rf＋β ×（ERP＋CRP）", "=rf+beta*(erp+crp)", "0.00%"), ("E", "股權市值 E（現價 × 評價股數）", "=px*sh_v", "#,##0"),
                                          ("Dd", "負債 D（銀行借款本金）", "=debt_v", "#,##0"), ("kdat", "稅後債務成本", "=kd*(1-tax_lt)", "0.00%"),
                                          ("wacc", "WACC", "=(B4*B3+B5*B6)/(B4+B5)+wacc_adj", "0.00%"), ("g", "永續成長率 g", "=g_tv", "0.00%"), ("ronic", "RONIC（＝WACC＋ronic_sp）", "=B7+ronic_sp", "0.00%"),
                                          ("fin", "＋金融資產 × 計入比例（2026-09-30）", "=fin_v*fin_k", "#,##0.0"),
                                          ("stub", "＋Stub 期（4Q26）：營業 FCFF＋稅後利息收入", f"=Hist!D{a['op']}*(1-tax_r)+(PL!F{PR['B']['da']}-PL!F{PR['B']['cx']})/4-fc_wc*(Hist!D{a['rev']}-Hist!I{hr['rev']})+Hist!D{a['nonop']}*(1-tax_r)", "#,##0.0")), 3):
        D.cell(i, 1, lab); D.cell(i, 2, f).number_format = fmt; dk[k] = i
    for nm_, k in (("ke", "ke"), ("wacc", "wacc"), ("ronic", "ronic"), ("dcf_stub", "stub")): defname(wb, nm_, f"DCF!$B${dk[k]}")
    DR = {}; r = 13
    for s in SC:
        p = PR[s]
        D.cell(r, 1, f"情境 {s}（{SCN[s]}）").font = BOLD; r += 1
        hdr(D, r, ["項目"] + [f"FY{y}E" for y in FY]); bb = r + 1
        labs = ["營業利益（EBIT）", "有效稅率", "NOPAT", "＋折舊攤銷（扣除租賃本金）", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(labs): D.cell(bb + i, 1, l)
        for j, y in enumerate(FY):
            c = CL(2 + j); pc = YC[y]
            D[f"{c}{bb}"] = f"=PL!{pc}{p['op']}"; D[f"{c}{bb + 1}"] = f"=PL!{pc}{p['taxr']}"; D[f"{c}{bb + 2}"] = f"={c}{bb}-MAX(0,{c}{bb})*{c}{bb + 1}"
            D[f"{c}{bb + 3}"] = f"=PL!{pc}{p['da']}"; D[f"{c}{bb + 4}"] = f"=-PL!{pc}{p['cx']}"; D[f"{c}{bb + 5}"] = f"=-PL!{pc}{p['dwc']}"
            D[f"{c}{bb + 6}"] = f"=PL!{pc}{p['fcff']}"; D[f"{c}{bb + 7}"] = f"=ROUND(SUM({c}{bb + 2}:{c}{bb + 5})-{c}{bb + 6},6)"
            D[f"{c}{bb + 8}"] = j + 0.5; D[f"{c}{bb + 9}"] = f"=1/(1+wacc)^{c}{bb + 8}"; D[f"{c}{bb + 10}"] = f"={c}{bb + 6}*{c}{bb + 9}"
            D[f"{c}{bb + 1}"].number_format = "0.0%"
            for i in (0, 2, 3, 4, 5, 6, 10): D[f"{c}{bb + i}"].number_format = "#,##0.0"
        t = bb + 12
        items = [("pv", "明確期 FCFF 現值合計", f"=SUM(B{bb + 10}:G{bb + 10})", "#,##0"),
                 ("n33", "NOPAT FY2033＝NOPAT FY2032 ×（1＋g）", f"=G{bb + 2}*(1+g_tv)", "#,##0"),
                 ("tv", "終值（FY2032 年底；為負時以 0 計）", f"=MAX(0,B{t + 1}*(1-g_tv/ronic)/(wacc-g_tv))", "#,##0"),
                 ("pvtv", "終值現值", f"=B{t + 2}/(1+wacc)^6", "#,##0"),
                 ("ev", "企業價值 EV（核心業務）", f"=B{t}+B{t + 3}", "#,##0"),
                 ("fin", "＋金融資產 × 計入比例", f"=B{dk['fin']}", "#,##0"),
                 ("debt", "− 銀行借款", "=-debt_v", "#,##0"),
                 ("stub", "＋Stub 期（4Q26）", "=dcf_stub", "#,##0"),
                 ("eq", "股權價值", f"=SUM(B{t + 4}:B{t + 7})", "#,##0"),
                 ("ps", "每股價值（評價日）", f"=MAX(0,B{t + 8})/sh_v", "#,##0.00"),
                 ("v12", "DCF 情境價值推到 12 個月後（×（1＋ke）^t − 期間股利）", f"=MAX(0,B{t + 9}*(1+ke)^t_tgt-dps_tgt)", "#,##0.00"),
                 ("tvsh", "終值現值占 EV", f"=IF(B{t + 4}>0,B{t + 3}/B{t + 4},\"N/M\")", "0.0%"),
                 ("flag", "標示：EV 為正且終值占比低於八成", f"=IF(B{t + 4}<=0,\"標示：EV 不為正\",IF(B{t + 11}<0.8,\"通過\",\"標示：終值占比超過八成\"))", "@"),
                 ("finsh", "金融資產占股權價值", f"=IF(B{t + 8}>0,B{t + 5}/B{t + 8},\"N/M\")", "0.0%"),
                 ("alt", "終值替代法：FCFF(FY2032) ×（1＋g）÷（WACC − g）的每股價值（推到 12 個月後）",
                  f"=MAX(0,(B{t}+MAX(0,G{bb + 6})*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6+B{t + 5}+B{t + 6}+B{t + 7})/sh_v*(1+ke)^t_tgt-dps_tgt)", "#,##0.00")]
        dr = {"hdr": bb - 1, "ebit": bb, "fcff": bb + 6}
        for i, (k, l, f, fmt) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f).number_format = fmt; dr[k] = t + i
        DR[s] = dr; r = t + len(items) + 1
    D.column_dimensions["A"].width = 64
    for c in "BCDEFG": D.column_dimensions[c].width = 13
    cells["DR"] = DR; cells["dk"] = dk

    # ================= Val =================
    V["A1"] = "Val — 估值（DCF 50%＋Comparable 50%；三情境 25／50／25）。Comparable＝核心業務（本益比法與 EV ÷ 營收法加權）＋金融資產帳面。網站不公開本檔目標價（台股）"
    vr = {}; r = 3
    def vrow(k, lab, f, fmt="#,##0.00", note=""):
        nonlocal r
        V.cell(r, 1, lab); V.cell(r, 2, note or None)
        if isinstance(f, str):
            V[f"C{r}"] = f; V[f"C{r}"].number_format = fmt
        else:
            for s in "ABC":
                v = f(s)
                if v is not None: V[f"{VCOL[s]}{r}"] = v; V[f"{VCOL[s]}{r}"].number_format = fmt
        vr[k] = r; r += 1
    vc = lambda s, k: f"{VCOL[s]}{vr[k]}"
    wavg = lambda k: f"=SUMPRODUCT(C{vr[k]}:E{vr[k]},C{vr['w']}:E{vr['w']})"
    V.cell(r, 1, "0. 日期與期間").font = BOLD; r += 1
    vrow("px", "現價（元）", "=px", note="Yahoo Finance 日線收盤")
    vrow("pxd", "股價基準日", "=px_date", "yyyy-mm-dd")
    vrow("tpd", "目標時點（＝EDATE(股價基準日,12)）", "=tp_date", "yyyy-mm-dd")
    vrow("valy", "模型折現期間：評價日 2026-12-31 → 目標時點（年）", "=val_yrs", "0.00")
    vrow("holdy", "持有期間：股價基準日 → 目標時點（年）", "=hold_yrs", "0.00", "上檔空間以此期間計，不是年化報酬")
    r += 1; V.cell(r, 1, "1. 折現率").font = BOLD; r += 1
    vrow("ke", "股權成本", "=ke", "0.00%"); vrow("kdat", "稅後債務成本", f"=DCF!B{dk['kdat']}", "0.00%"); vrow("wacc", "加權平均資金成本（WACC）", "=wacc", "0.00%")
    vrow("ronic", "新投資報酬率（RONIC）", "=ronic", "0.00%"); vrow("g", "永續成長率", "=g_tv", "0.00%")
    r += 1; V.cell(r, 1, "2. DCF（DCF 頁；新台幣百萬元，每股為元）").font = BOLD; r += 1
    hdr(V, r, ["項目", "說明", "情境 A", "情境 B", "情境 C", "加權"]); r += 1
    vrow("w", "情境權重", lambda s: f"=w_{s}", "0%"); V[f"F{vr['w']}"] = f"=SUM(C{vr['w']}:E{vr['w']})"
    for k, lab, fmt in (("pv", "明確期 FCFF 現值合計", "#,##0"), ("pvtv", "終值現值", "#,##0"), ("ev", "企業價值 EV（核心業務）", "#,##0"), ("fin", "＋金融資產 × 計入比例", "#,##0"), ("stub", "＋Stub 期（4Q26）", "#,##0"),
                        ("eq", "股權價值", "#,##0"), ("ps", "每股價值（評價日）", "#,##0.00"), ("v12", "DCF 情境價值推到 12 個月後", "#,##0.00"), ("tvsh", "終值現值占 EV", "0.0%"),
                        ("flag", "標示：EV 為正且終值占比低於八成", "@"), ("finsh", "金融資產占股權價值", "0.0%"), ("alt", "終值替代法的每股價值（推到 12 個月後）", "#,##0.00")):
        vrow("d_" + k, lab, lambda s, k=k: f"=DCF!B{DR[s][k]}", fmt)
    V[f"F{vr['d_v12']}"] = wavg("d_v12"); V[f"F{vr['d_alt']}"] = wavg("d_alt")
    vrow("dcf", "DCF 目標價（情境加權）", f"=F{vr['d_v12']}")
    r += 1; V.cell(r, 1, "3. Comparable（FY2028＝目標時點的未來 12 個月；核心業務兩法加權＋金融資產帳面；新台幣百萬元）").font = BOLD; r += 1
    hdr(V, r, ["項目", "說明", "情境 A", "情境 B", "情境 C", "加權"]); r += 1
    vrow("c_ni", "核心稅後營業利益 FY2028（營業利益 ×（1 − 有效稅率））", lambda s: f"=PL!H{PR[s]['nopat']}", "#,##0.0")
    vrow("c_pe", "核心價值：本益比法（× 工業機器人同業前瞻本益比中位數）", lambda s: f"=MAX(0,{vc(s, 'c_ni')})*pe_peer", "#,##0", "營業虧損時以 0 計")
    vrow("c_rev", "營收 FY2028（evs_fy＝2027 時改取 FY2027）", lambda s: f"=IF(evs_fy=2027,PL!G{PR[s]['rev']},PL!H{PR[s]['rev']})", "#,##0.0")
    vrow("c_evs", "核心價值：EV ÷ 營收法（× 協作純同業倍數）", lambda s: f"={vc(s, 'c_rev')}*evs_peer", "#,##0")
    vrow("c_core", "核心價值（兩法加權）", lambda s: f"=(1-w_evs)*{vc(s, 'c_pe')}+w_evs*{vc(s, 'c_evs')}", "#,##0")
    vrow("c_fin", "＋金融資產 × 計入比例 − 銀行借款", lambda s: "=fin_v*fin_k-debt_v", "#,##0")
    vrow("c_eq", "Comparable 股權價值", lambda s: f"={vc(s, 'c_core')}+{vc(s, 'c_fin')}", "#,##0")
    vrow("cu", "Comparable（未調整，每股）", lambda s: f"={vc(s, 'c_eq')}/sh_v"); V[f"F{vr['cu']}"] = wavg("cu")
    vrow("ca", "Comparable（相對倍數調整後，每股；核心價值 × rel_k）", lambda s: f"=({vc(s, 'c_core')}*rel_k+{vc(s, 'c_fin')})/sh_v"); V[f"F{vr['ca']}"] = wavg("ca")
    vrow("comp", "Comparable 目標價（情境加權，進加權；本益比法與 EV ÷ 營收法混合＋金融資產）", f"=F{vr['ca']}")
    vrow("c_pe_ps", "顯示用：只用本益比法的 Comparable（情境加權，每股）", f"=SUMPRODUCT(C{vr['c_pe']}:E{vr['c_pe']}+C{vr['c_fin']}:E{vr['c_fin']},C{vr['w']}:E{vr['w']})/sh_v")
    vrow("c_evs_ps", "顯示用：只用 EV ÷ 營收法的 Comparable（情境加權，每股）", f"=SUMPRODUCT(C{vr['c_evs']}:E{vr['c_evs']}+C{vr['c_fin']}:E{vr['c_fin']},C{vr['w']}:E{vr['w']})/sh_v")
    r += 1; V.cell(r, 1, "4. 加權目標價與評等").font = BOLD; r += 1
    hdr(V, r, ["項目", "說明", "情境 A", "情境 B", "情境 C", "加權"]); r += 1
    vrow("tps", "情境目標價（DCF × dcf_w ＋ Comparable ×（1 − dcf_w））", lambda s: f"=dcf_w*{vc(s, 'd_v12')}+(1-dcf_w)*{vc(s, 'ca')}"); V[f"F{vr['tps']}"] = wavg("tps")
    vrow("tp", "加權目標價（元）", f"=F{vr['tps']}", note="網站不公開目標價（台股）")
    vrow("tpchk", "檢查：加權 −（dcf_w × DCF ＋（1 − dcf_w）× Comparable）（應為 0）", f"=ROUND(C{vr['tp']}-(dcf_w*C{vr['dcf']}+(1-dcf_w)*C{vr['comp']}),6)", "0.000")
    vrow("alt_tp", "終值替代法下的加權目標價（Sens 用）", f"=dcf_w*F{vr['d_alt']}+(1-dcf_w)*C{vr['comp']}")
    vrow("up", "上檔空間（加權目標價 ÷ 現價 − 1；持有期間）", f"=C{vr['tp']}/px-1", "0.0%")
    tier = lambda u: f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
    vrow("rate", "估值評等（只看上檔空間）", "=" + tier(f"C{vr['up']}"), "@")
    V[f"G{vr['rate']}"] = "級距：＞＋50% 強力買進、＞＋25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空（同 tools/target_summary）"
    vrow("gate", "收支關卡（FY2026–FY2030 股東自由現金流扣股利合計；A／B／C）", lambda s: f"=SUM(PL!F{PR[s]['fcfe']}:J{PR[s]['fcfe']})", "#,##0.0")
    vrow("gateB", "入不敷出判定用（情境 B 合計）", f"=D{vr['gate']}", "#,##0.0")
    vrow("gatej", "入不敷出判定", f'=IF(C{vr["gateB"]}<0,"不通過（入不敷出）","通過")', "@")
    vrow("rec", "投資建議", f'=IF(AND(C{vr["gateB"]}<0,OR(C{vr["rate"]}="買進",C{vr["rate"]}="強力買進")),"收支不足",C{vr["rate"]})', "@")
    V[f"G{vr['rec']}"] = "原則第 10 節第 63 條：收支關卡不通過且估值評等為買進以上時為「收支不足」"
    vrow("dist", "距最近級距邊界（百分點）", f"=MIN(ABS(C{vr['up']}-0.5),ABS(C{vr['up']}-0.25),ABS(C{vr['up']}+0.25),ABS(C{vr['up']}+0.5))*100", "0.0")
    u = f"C{vr['up']}"
    vrow("flipup", "目標價達此值即升一級", f"=px*(1+IF({u}>0.5,99,IF({u}>0.25,0.5,IF({u}>=-0.25,0.25,IF({u}>=-0.5,-0.25,-0.5)))))")
    vrow("flipdn", "目標價低於此值即降一級", f"=px*(1+IF({u}>0.5,0.5,IF({u}>0.25,0.25,IF({u}>=-0.25,-0.25,IF({u}>=-0.5,-0.5,-99)))))")
    vrow("a_dcf", "上檔空間歸因：DCF 貢獻", f"=dcf_w*(C{vr['dcf']}/px-1)", "0.0%")
    vrow("a_cu", "上檔空間歸因：未調整 Comparable 貢獻", f"=(1-dcf_w)*(F{vr['cu']}/px-1)", "0.0%")
    vrow("a_rel", "上檔空間歸因：相對倍數調整貢獻", f"=(1-dcf_w)*(F{vr['ca']}-F{vr['cu']})/px", "0.0%")
    vrow("a_chk", "檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(C{vr['a_dcf']}+C{vr['a_cu']}+C{vr['a_rel']}-C{vr['up']},9)", "0.0000")
    r += 1; V.cell(r, 1, "5. 現價隱含的倍數與結構（顯示用）").font = BOLD; r += 1
    vrow("finps", "每股金融資產（帳面 × 計入比例 ÷ 評價股數）", "=fin_v*fin_k/sh_v")
    vrow("finpx", "金融資產 ÷ 市值", f"=C{vr['finps']}/px", "0.0%")
    vrow("ev_now", "現價隱含核心 EV（市值 − 金融資產＋借款）", "=px*sh_v-fin_v*fin_k+debt_v", "#,##0")
    vrow("evs_now", "現價隱含核心 EV ÷ FY2027 營收（情境 B）", f"=C{vr['ev_now']}/PL!G{PR['B']['rev']}", "0.00")
    vrow("evs_rel", "現價隱含倍數 ÷ 越疆倍數", f"=C{vr['evs_now']}/evs_dobot", "0.00")
    vrow("pe_now", "現價 ÷ FY2027 EPS（情境 B）", f"=px/PL!G{PR['B']['eps']}", "0.0")
    vrow("pe_core", "現價隱含核心 EV ÷ FY2027 核心稅後營業利益（情境 B）", f"=C{vr['ev_now']}/PL!G{PR['B']['nopat']}", "0.0")
    vrow("pai", "實體 AI 相關營收占比（協作機器人為唯一應報導部門）", "=1", "0%", "單一部門：機器人手臂製造、銷售及保固維修")
    vrow("newsh30", "新品（命題二）占 FY2030 營收（情境 A／B／C）", lambda s: f"=PL!J{PR[s]['newsh']}", "0.0%")
    vrow("om32", "FY2032 營業利益率（情境 A／B／C）", lambda s: f"=PL!L{PR[s]['opm']}", "0.0%")
    vrow("cagr", "營收年複合成長 FY2026–FY2032（情境 A／B／C）", lambda s: f"=(PL!L{PR[s]['rev']}/PL!F{PR[s]['rev']})^(1/6)-1", "0.0%")
    V.column_dimensions["A"].width = 66; V.column_dimensions["B"].width = 44
    for c in "CDEF": V.column_dimensions[c].width = 13
    defname(wb, "tp_w", f"Val!$C${vr['tp']}")
    cells["vr"] = vr

    # ================= Sens =================
    SE["A1"] = ("Sens — 敏感度（整本重算快照：複製本檔、改 In 頁 E 欄一個鍵或一組鍵、LibreOffice 重算後讀 Val；build_techman.py 產生）。一次動一個參數；情境與權重不變。估值評等欄只看上檔空間")
    SE["A2"] = "hramp_fy27、hramp_fy28、hramp_fy29 不列：只影響新品份額到達穩態的時點、已由台數份額案例涵蓋；無區間的鍵不列"
    SE["A3"] = "build_id"; SE["D3"] = sens["build_id"] if sens else "（基準檔）"
    SE["A4"] = "In 頁輸入指紋（敏感度重算時）"; SE["D4"] = sens["fp"] if sens else 0
    SE["A5"] = "In 頁輸入指紋（本檔即時）"; SE["D5"] = f"=SUM(In!E4:E{last_in - 1})"
    SE["A6"] = "基準目標價（敏感度重算時）"; SE["D6"] = sens["tp0"] if sens else 0
    SE["A7"] = "模型狀態"; SE["D7"] = f'=IF(AND(ABS(D5-D4)<=1E-6*MAX(1,ABS(D4)),ABS(Val!C{vr["tp"]}-D6)<1E-6),"CURRENT","STALE")'
    hdr(SE, 9, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "讀法"])
    if sens:
        rr = 10
        for case in sens["cases"]:
            SE.cell(rr, 1, case["name"]); SE.cell(rr, 2, case["set"]); SE.cell(rr, 3, case["keys"])
            SE.cell(rr, 4, case["tp"]).number_format = "#,##0.00"
            SE.cell(rr, 5, f"=D{rr}/Val!$C${vr['tp']}-1").number_format = "+0.0%;-0.0%"
            SE.cell(rr, 6, case["dcf"]).number_format = "#,##0.00"
            SE.cell(rr, 7, f"=IF(Val!$C${vr['dcf']}>0,F{rr}/Val!$C${vr['dcf']}-1,0)").number_format = "+0.0%;-0.0%"
            SE.cell(rr, 8, "=" + tier(f"(D{rr}/px-1)"))
            SE.cell(rr, 9, case.get("note", "")); rr += 1
        SE.cell(rr + 1, 1, "註：相對基準欄以本檔 Val 頁加權目標價（即時）為分母；模型狀態 STALE 表示 In 頁改過、須重跑 build_techman.py")
    for col, w in zip("ABCDEFGHI", [40, 40, 26, 12, 10, 12, 10, 10, 50]): SE.column_dimensions[col].width = w

    # ================= Recon =================
    RC["A1"] = "Recon — 對照公司說法、媒體轉述與市場（Interested-party 只作參照，不當參數）；反解為整本重算快照"
    hdr(RC, 3, ["項目", "模型值", "對照值", "差", "標記", "來源", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收年增（情境 B）", f"=PL!F{B_['yoy']}", f"=Hist!C{o['gd26']}", "Interested-party", S_UAIPO, "公司上市時稱 2026 年至少成長 2–3 成（對照值取下緣）；1–11 月實績年增 14.1%，模型採實績"),
          ("4Q26 營收年增（假設）", "=grow_q4", f"=Hist!C{o['on_yoy']}", "Derived", S_MR + "；" + S_MR11, "對照值＝10、11 月合計實績年增；模型另假設 12 月年增 14%"),
          ("毛利率（基準）", "=gm_base", f"=Hist!C{o['gm_cons']}", "Interested-party", S_SD0324, "法人預期維持 50% 高檔"),
          ("全球協作裝機 2026–2032 年複合成長（線 2a 基準）", f"=Thesis!D{tr['cagr']}", f"=Hist!C{o['cagr_pr']}", "Interested-party", S_UDN0428, "對照值為研調機構的市場金額成長率（口徑不同：金額對台數；研調傾向高估）"),
          ("營收年複合成長 FY2026–FY2032（情境 B）", f"=Val!D{vr['cagr']}", f"=Thesis!D{tr['cagr']}", "Derived", "本模型", "對照值＝線 2a 基準協作裝機成長；差來自整合方案與新品"),
          ("OMRON 集團占營收（9M26）", "=omron_sh", f"=Hist!C{o['om25']}", "Verified", S_Q3, "對照值＝FY2025 22.38%（FY2024 36.42%）：對單一通路依賴下降"),
          ("現價隱含核心 EV ÷ FY2027 營收（情境 B）", f"=Val!C{vr['evs_now']}", "=evs_dobot", "Derived", S_DOBOT, "對照值＝越疆（2432.HK）同口徑倍數"),
          ("FY2025→FY2026E 每台全球裝機對應手臂營收變化", f"=Thesis!D{tr['dk26']}", "=dk_B", "Derived", "Thesis 頁", "對照值＝情境 B 的年變化假設（0）")]
    for i, (a_, b__, c__, e_, f_, g_) in enumerate(rc):
        rr = 4 + i
        RC.cell(rr, 1, a_); RC.cell(rr, 2, b__); RC.cell(rr, 3, c__); RC.cell(rr, 4, f"=B{rr}-C{rr}"); RC.cell(rr, 5, e_); RC.cell(rr, 6, f_); RC.cell(rr, 7, g_)
        for c in "BCD": RC[f"{c}{rr}"].number_format = "0.00" if "EV" in a_ else "0.0%"
    rr = 4 + len(rc)
    for lab in ("市場共識目標價與共識 EPS：未找到（資料商統計頁無分析師目標價與前瞻本益比；查過 stockanalysis.com、MarketScreener）", "達明年出貨台數、平均單價、產能：未找到（年報營運概況未能讀取產銷量值表）"):
        RC.cell(rr, 1, lab); rr += 1
    rr += 1
    RC.cell(rr, 1, "反解（整本重算；原則第 10 節第 4 條）：一次只動情境 B 的一個主導變數，其他不變").font = BOLD; rr += 1
    hdr(RC, rr, ["主導變數", "基準值", "支持現價所需值", "升一級所需值", "降一級所需值", "說明"]); cells["rev_hdr"] = rr; rr += 1
    if sens:
        for item in sens["rev"]:
            RC.cell(rr, 1, item["name"])
            for j, k in ((2, "base"), (3, "px"), (4, "up"), (5, "dn")):
                v = item.get(k)
                RC.cell(rr, j, v if v is not None else "搜尋範圍內無解")
                if isinstance(v, (int, float)): RC.cell(rr, j).number_format = item.get("fmt", "0.0%")
            RC.cell(rr, 6, item.get("note", "")); rr += 1
    for col, w in zip("ABCDEFG", [56, 14, 16, 16, 16, 60, 60]): RC.column_dimensions[col].width = w

    # ================= 對帳 =================
    DZ["A1"] = "對帳 — 本模型使用的線層級變數（讀 physical_ai/lines/ 成品「下游取數」；藍字值在 Thesis 頁）與不一致處"
    hdr(DZ, 3, ["變數名", "所屬線", "本模型使用值", "單位", "口徑", "來源檔與儲存格", "標記", "影響本模型哪些儲存格"])
    cb = tr[("cobot", "base")]
    dz = [("全球協作機器人裝機 2025（實績）", "2a", f'=TEXT(Thesis!C{cb},"#,##0")', "台", "IFR 協作口徑", S_L2A + " " + L["cobot"][("base", 2025)][1], "Verified", "Thesis → PL 各情境「全球協作機器人裝機」列"),
          ("全球協作機器人裝機 2026／2030／2032（低｜基準｜高）", "2a", "=" + "&\"｜\"&".join(f'TEXT(Thesis!D{tr[("cobot", s)]},"#,##0")&"／"&TEXT(Thesis!H{tr[("cobot", s)]},"#,##0")&"／"&TEXT(Thesis!J{tr[("cobot", s)]},"#,##0")' for s in ("lo", "base", "hi")), "台", "IFR 協作口徑；線模型情境",
           S_L2A + " 下游取數 IR.inst.cobot.<年>.<lo/base/hi>", "Derived", "情境 C 讀低、B 讀基準、A 讀高"),
          ("協作占全球裝機比 2025／2030（基準）", "2a", f'="{L["IR.share.cobot.2025.base"][0]:.1%}／{L["IR.share.cobot.2030.base"][0]:.1%}"', "%", "台數比", S_L2A + " " + L["IR.share.cobot.2025.base"][1], "Derived", "未直接進公式（已含在協作裝機）"),
          ("國產協作回本期（中國一般工業，基準）", "2a", f'="{L["IR.payback.cncobot"][0]:.2f}"', "年", "系統投資 ÷ 年淨節省", S_L2A + " " + L["IR.payback.cncobot"][1], "Derived", "情境 C 份額乘單價年變化的依據（不進公式）"),
          ("中國國產協作本體價（基準）", "2a", f'="{L["cn_cobot_px"][0]:,.0f}"', "人民幣", "線模型輸入", S_L2A + " " + L["cn_cobot_px"][1], "Assumed", "情境 C 依據（不進公式）"),
          ("全球人形機器人出貨 2027／2030／2032（低｜基準｜高）", "2b", "=" + "&\"｜\"&".join(f'TEXT(Thesis!E{tr[("hum", s)]},"#,##0")&"／"&TEXT(Thesis!H{tr[("hum", s)]},"#,##0")&"／"&TEXT(Thesis!J{tr[("hum", s)]},"#,##0")' for s in ("lo", "base", "hi")), "台", "全球、含小型機",
           S_L2B + " 下游取數 SHIP_<年>（C／D／E 欄）", "Derived", "Thesis → PL「全球人形機器人出貨」列"),
          ("人形每台售價 2026／2030（基準）", "2b", f'=TEXT(Thesis!D{tr["p26"]},"#,##0")&"／"&TEXT(Thesis!H{tr[("p30", "base")]},"#,##0")', "US$", "全尺寸出廠價", S_L2B + " " + L["price"]["p26"][1] + "、" + L["price"]["base"][1], "Derived", "Thesis 售價路徑 → PL「人形每台售價」列"),
          ("不一致 1：情境對應", "2a／2b", "情境 A＝線模型高、B＝基準、C＝低", "—", "線模型為獨立三情境，本模型把高／低與公司層假設同向配對", "本模型自設", "Assumed", "PL 各情境區塊"),
          ("不一致 2：人形售價 2027–2029 內插、2031 起持平", "2b", "線 2b 下游取數只給 2026 與 2030", "US$", "幾何內插；2031–2032 沿用 2030", "本模型自設", "Assumed", "Thesis 售價路徑列"),
          ("不一致 3：輪式雙臂機型套用全尺寸人形售價", "2b", "達明新品為輪式上半身雙臂與重負載雙臂，售價未揭露", "US$", "以線 2b 全尺寸售價代（可能高估或低估）", "未找到公司售價", "Analogy", "PL「人形每台售價」列"),
          ("不一致 4：品牌份額與單價", "2a", "線 2a 無品牌份額與達明單價", "—", "本模型以「手臂營收 ÷ 全球協作裝機」合成量代替（Derived），年變化為情境假設", "本模型自設", "Assumed", "In dk_A／dk_B／dk_C"),
          ("實體 AI 分部占營收", "—", f'=TEXT(Val!C{vr["pai"]},"0%")', "%", "單一應報導部門（機器人手臂）；整家公司即實體 AI 曝險", S_Q3 + " 附註十四", "Verified", "評等由協作手臂業務與金融資產決定"),
          ("實體 AI 分部占估值（情境 B；核心 EV ÷ 股權價值）", "—", f'=TEXT(1-Val!D{vr["d_finsh"]},"0%")', "%", "DCF 口徑：其餘為金融資產帳面", "DCF 頁", "Derived", "Val 頁")]
    for i, row in enumerate(dz):
        for j, v in enumerate(row, 1): DZ.cell(4 + i, j, v)
    for col, w in zip("ABCDEFGH", [44, 8, 60, 8, 44, 70, 12, 46]): DZ.column_dimensions[col].width = w

    # ================= Sources =================
    SO["A1"] = "Sources（公司原文經 financialfilings.com 擷取與網頁擷取工具讀取，未直接開啟 PDF；表格以加總核對，見 Hist 核對列）"
    for i, s_ in enumerate([S_Q3, S_AR, S_SA, S_SAS, S_MR, S_PX, S_L2A, S_L2B, S_UDN0730, S_UDN0428, S_UA0824, S_UAQ2, S_SD0324, S_UAIPO, S_CTEE0108, S_RF, S_DAMO, S_DOBOT, S_DOOSAN,
                            S_MR11, S_THALES, "同業 FY2027 EPS：physical_ai/fanuc、yaskawa、hiwin、inovance、estun 各模型成品與 README"], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 200

    # ================= README（工作表；文字由公式組字） =================
    bid = sens["build_id"] if sens else "（基準檔）"
    T = lambda ref, f="#,##0": f'TEXT({ref},"{f}")'
    VC = lambda k, c="C": f"Val!{c}{vr[k]}"
    RD["A1"] = f'="達明機器人 Techman Robot（4585.TW）個股模型 v{VER}｜build_id {bid}｜基本面資料截止日 2026-12-24｜成品日 2026-12-25｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 元）"'
    lines = [
        # 2
        '="結論（條件式）：在 協作手臂營收隨全球協作裝機（線 2a 基準）成長、份額乘單價每年 "&TEXT(dk_B,"+0%;-0%")&"、營業費用彈性 "&TEXT(elas_B,"0.0")&"、核心業務以同業本益比與協作同業營收倍數各半評價 的基準假設下，加權目標價 "&'
        + T(VC("tp")) + '&" 元，上檔空間 "&' + T(VC("up"), "+0.0%;-0.0%") + '&"，估值評等「"&' + VC("rate") + '&"」，投資建議「"&' + VC("rec") + '&"」（網站不公開目標價）"',
        # 3
        '="估值拆解：DCF "&' + T(VC("dcf")) + '&" 元（WACC "&TEXT(wacc,"0.0%")&"、g "&TEXT(g_tv,"0.00%")&"、情境 B 終值占核心 EV "&' + T(VC("d_tvsh", "D"), "0%") + '&"、金融資產占股權價值 "&' + T(VC("d_finsh", "D"), "0%")
        + '&"）；Comparable "&' + T(VC("comp")) + '&" 元（只用本益比法 "&' + T(VC("c_pe_ps")) + '&" 元、只用營收倍數法 "&' + T(VC("c_evs_ps")) + '&" 元；FY2028）；情境 A／B／C "&'
        + T(VC("tps", "C")) + '&"／"&' + T(VC("tps", "D")) + '&"／"&' + T(VC("tps", "E")) + '&" 元"',
        # 4
        '="上檔空間歸因：DCF "&' + T(VC("a_dcf"), "+0.0%;-0.0%") + '&"＋未調整 Comparable "&' + T(VC("a_cu"), "+0.0%;-0.0%") + '&"＋相對倍數調整 "&' + T(VC("a_rel"), "+0.0%;-0.0%")
        + '&"；評等距最近級距邊界 "&' + T(VC("dist"), "0.0") + '&" 個百分點，加權目標價達 "&' + T(VC("flipup")) + '&" 元升一級、低於 "&' + T(VC("flipdn")) + '&" 元降一級"',
        # 5
        '="收支關卡：情境 B FY2026–FY2030 股東自由現金流扣股利合計 "&' + T(VC("gateB")) + '&" 百萬元，"&' + VC("gatej") + '&"；期間：折現 "&' + T(VC("valy"), "0.00") + '&" 年、持有 "&' + T(VC("holdy"), "0.00") + '&" 年"',
        # 6 命題摘要
        "命題：達明是全球前三大協作機器人品牌、廣達集團旗下的單一業務公司；市場定價的核心問題是 (1) 協作手臂能否維持高於產業的成長並把約 6% 的營業利益率拉高，(2) 雙臂與輪式人形新品能否成為第二條營收，(3) 2025 年上市募得的資金（現為金融資產）占市值多少",
        # 7
        '="命題一（協作手臂）：商品銷售（機器人手臂）占 9M26 營收 "&TEXT(Hist!G' + str(hr["arm"]) + '/Hist!G' + str(hr["rev"]) + ',"0%")&"；以「全球協作裝機 × 每台全球裝機對應的達明手臂營收」推導，FY2025 該值 "&TEXT(Thesis!C' + str(tr["k25"])
        + ',"#,##0")&" 元／台、FY2026E "&TEXT(Thesis!D' + str(tr["k26"]) + ',"#,##0")&" 元／台（變化 "&TEXT(Thesis!D' + str(tr["dk26"]) + ',"+0.0%;-0.0%")&"）；線 2a 基準協作裝機 2026–2032 年複合成長 "&TEXT(Thesis!D' + str(tr["cagr"]) + ',"0.0%")',
        # 8
        '="命題二（雙臂與輪式人形新品）：無訂單、售價與出貨揭露，以全球人形出貨（線 2b）× 台數份額（情境 A／B／C "&TEXT(hshare_A,"0.00%")&"／"&TEXT(hshare_B,"0.00%")&"／"&TEXT(hshare_C,"0.00%")&"）× 線 2b 售價估算；FY2030 占營收 "&'
        + T(VC("newsh30", "C"), "0.0%") + '&"／"&' + T(VC("newsh30", "D"), "0.0%") + '&"／"&' + T(VC("newsh30", "E"), "0.0%") + '&"（模型輸出，非獨立證據）"',
        # 9
        '="命題三（金融資產）：2026-09-30 金融資產 "&TEXT(fin_v,"#,##0")&" 百萬元，每股 "&' + T(VC("finps"), "0.0") + '&" 元，占市值 "&' + T(VC("finpx"), "0%") + '&"；現價隱含核心業務 EV "&' + T(VC("ev_now"))
        + '&" 百萬元，為 FY2027 營收的 "&' + T(VC("evs_now"), "0.0") + '&" 倍（越疆同口徑 "&TEXT(evs_dobot,"0.0")&" 倍）、FY2027 核心稅後營業利益的 "&' + T(VC("pe_core"), "0") + '&" 倍"',
        # 10 命題回覆
        '="協作手臂能否把利益率拉高？答：情境 B 營收 FY2026–FY2032 年複合成長 "&' + T(VC("cagr", "D"), "0.0%") + '&"，FY2032 營業利益率 "&' + T(VC("om32", "D"), "0.0%") + '&"（情境 A "&' + T(VC("om32", "C"), "0.0%") + '&"、情境 C "&'
        + T(VC("om32", "E"), "0.0%") + '&"）；關鍵是營業費用彈性，近三期觀察值 0.46–1.17，尚無利益率持續擴張的實績"',
        # 11
        '="新品能否成為第二條營收？答：情境 B 的新品 FY2030 占營收 "&' + T(VC("newsh30", "D"), "0.0%") + '&"；份額為純假設，反解見 Recon 頁（支持現價所需的份額與份額乘單價年變化）"',
        # 12
        '="現價是否合理？答：投資建議「"&' + VC("rec") + '&"」，上檔空間 "&' + T(VC("up"), "+0.0%;-0.0%") + '&"；現價隱含的營收倍數為越疆的 "&' + T(VC("evs_rel"), "0.00") + '&" 倍，本益比法與營收倍數法對核心業務的評價相差數倍，結論對兩法權重敏感"',
        # 13 失效條件
        "失效條件（可觀察）：(1) 季報營業費用年增連兩季低於營收年增的六成（利益率擴張成立，偏向情境 A）；(2) 月營收年增連三個月轉負，或手臂營收 ÷ IFR 協作裝機年減逾 5%（偏向情境 C）；(3) 公司揭露雙臂或人形量產訂單與出貨台數（新品份額由假設變成實績）；(4) 越疆等協作純同業的營收倍數大幅重估",
        # 14 承重假設
        "承重 Assumed 的可證偽指標：份額乘單價年變化＝年度手臂營收 ÷ IFR 協作裝機；營業費用彈性＝季報營業費用年增 ÷ 營收年增；新品台數份額＝法說揭露的雙臂與人形出貨；營收倍數法權重與協作同業倍數＝越疆、Doosan Robotics 的市值與營收",
        # 15 風險
        "風險登錄（第 10 條）：OMRON 通路流失 — 已建尾端敏感度（基準 0）；中國協作低價競爭 — 情境 C；匯率（外銷逾八成、美元計價）— 未建模，觀察 USD/TWD；金融資產以攤銷後成本入帳的公司債與特別股市價波動 — 以計入比例 90% 低案代；1 億美元海外投資公司的資金用途 — 未建模，觀察董事會公告；關稅與北美設廠 — 未建模",
        # 16 範圍
        "範圍與未做：上市僅約 15 個月、公司未提供財測，本版縮小為「產品線營收推導＋標準損益表＋區間估值」：未建季度模型、未建地區別與通路別、未拆台數與單價（未揭露）、未建反向 DCF 頁（以整本重算反解代替）；不讀 Siliconomics／Tokenomics／Wattonomics 協調檔，自用 AI 讀法與收支融資模組不適用（淨現金、無借款）",
        # 17 資料
        "資料狀態：財報至 2026 年第 3 季（2026-11-12 公告）、月營收至 2026 年 11 月（12 月 9 日前公告；Win 投資 12 月 9 日已刊出）；現價與同業收盤見股價基準日；無風險利率與國家風險溢酬沿用其他台股模型取值（逾期）；越疆收盤停在 12 月 18 日（觀察名單）；越疆與 Doosan Robotics 的股數、淨現金、營收為 2026-09 頁面值（逾期）；FY2023 財務為資料商轉錄",
        # 18 版本
        "版本沿革：v0.1（11 月 29 日）首版；v0.2（12 月 25 日）：第四季營收改用 10、11 月實績；同業前瞻倍數改乘 FY2028；越疆倍數由近四季改為前瞻營收；同業 EPS 更新",
    ]
    for i, l in enumerate(lines, 2): RD.cell(i, 1, l)
    RD.column_dimensions["A"].width = 220
    for ws in wb.worksheets: ws.sheet_view.zoomScale = 90
    wb.save(path)
    return cells


# ---------------- 重算與讀值 ----------------
def recalc(paths, outdir):
    """LibreOffice 重算（每批 12 檔；單批逾 3 分鐘即終止並重試一次）"""
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(paths), 12):
        cmd = ["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir] + paths[i:i + 12]
        for attempt in (1, 2):
            pr = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)
            try:
                pr.wait(timeout=180)
                if pr.returncode == 0 and all(os.path.exists(os.path.join(outdir, os.path.basename(x))) for x in paths[i:i + 12]): break
            except subprocess.TimeoutExpired:
                os.killpg(pr.pid, signal.SIGKILL); pr.wait()
            if attempt == 2: raise RuntimeError("LibreOffice 重算失敗或逾時")
    return [os.path.join(outdir, os.path.basename(p)) for p in paths]


def readv(path, cells):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; vr = cells["vr"]
    return dict(evs_now=V[f"C{vr['evs_now']}"].value, tp=V[f"C{vr['tp']}"].value, dcf=V[f"C{vr['dcf']}"].value, up=V[f"C{vr['up']}"].value, alt_tp=V[f"C{vr['alt_tp']}"].value, alt_dcf=V[f"F{vr['d_alt']}"].value)


def errscan(path):
    wb = openpyxl.load_workbook(path, data_only=True); bad = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value[:4] in ("#DIV", "#VAL", "#REF", "#NAM", "#N/A", "#NUM", "#NUL", "Err:"): bad.append(f"{ws.title}!{c.coordinate}={c.value}")
    return bad


def variant(base, out, cells, over):
    wb = openpyxl.load_workbook(base); IN = wb["In"]
    for k, v in over.items(): IN.cell(cells["inrow"][k], 5).value = v
    wb.save(out)


def interp(xs, ys, target):
    for (x0, y0), (x1, y1) in zip(zip(xs, ys), zip(xs[1:], ys[1:])):
        if (y0 - target) * (y1 - target) <= 0 and y0 != y1: return x0 + (target - y0) * (x1 - x0) / (y1 - y0)
    return None


def main():
    L = read_lines()
    shutil.rmtree(TMP, ignore_errors=True); os.makedirs(TMP)
    base = os.path.join(TMP, "base.xlsx")
    cells = build(base, L)
    rb = recalc([base], os.path.join(TMP, "rc"))[0]
    bad = errscan(rb)
    if bad: print("基準檔錯誤值：", bad[:20]); sys.exit(1)
    b0 = readv(rb, cells); print("基準：", b0)
    INv = openpyxl.load_workbook(rb, data_only=True)["In"]
    val = lambda k, col=5: INv.cell(cells["inrow"][k], col).value
    def _num(v):
        if isinstance(v, datetime.datetime): return (v - datetime.datetime(1899, 12, 30)).days
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
    fp = sum(_num(INv.cell(r, 5).value) for r in range(4, cells["in_last"]))
    C = []
    def case(name, setting, keys, over, note=""): C.append(dict(name=name, set=setting, keys=keys, over=over, note=note))
    for k, r in cells["inrow"].items():
        nm = INv.cell(r, 11).value
        for tag, col in (("低", 4), ("高", 6)):
            v = INv.cell(r, col).value
            if not isinstance(v, (int, float)) or abs(v - val(k)) < 1e-12: continue
            case(f"{nm}（{tag}）", f"{k}＝{v:.4g}", k, {k: v}, "尾端風險，不進基準" if k == "omron_loss" else "只影響淨利、EPS 與收支關卡，不進估值" if k in ("int_yield", "oth_nonop") else "")
    case("新品命題歸零", "hshare_A＝0、hshare_B＝0、hshare_C＝0", "hshare_A hshare_B hshare_C", {"hshare_A": 0, "hshare_B": 0, "hshare_C": 0}, "只剩既有協作手臂、整合方案與金融資產的價值")
    case("情境 A 權重全給", "w_A＝1、w_B＝0、w_C＝0", "w_A w_B w_C", {"w_A": 1, "w_B": 0, "w_C": 0})
    case("情境 C 權重全給", "w_A＝0、w_B＝0、w_C＝1", "w_A w_B w_C", {"w_A": 0, "w_B": 0, "w_C": 1})
    case("相對倍數係數等於一", "rel_k＝1（同基準）", "rel_k", {"rel_k": 1.0}, "原則第 47 條：一律列此案")
    case("越疆近四季倍數乘 FY2027 營收（前版口徑）", f"evs_peer＝evs_ttm＝{val('evs_ttm'):.2f}、evs_fy＝2027", "evs_peer evs_fy", {"evs_peer": val("evs_ttm"), "evs_fy": 2027}, "前版做法：把越疆的高成長也套給達明")
    case("營收倍數用現價自己隱含的倍數", f"evs_peer＝{b0['evs_now']:.2f}", "evs_peer", {"evs_peer": b0["evs_now"]}, "連市場現在給的倍數（核心 EV ÷ FY2027 營收）都套上去")
    case("份額乘單價、費用彈性、營收倍數三項都樂觀", f"dk_B＝0.10、elas_B＝0.6、evs_peer＝{b0['evs_now']:.2f}", "dk_B elas_B evs_peer", {"dk_B": 0.10, "elas_B": 0.6, "evs_peer": b0["evs_now"]}, "三項要同時成立")
    case("折現率加兩個百分點", "wacc_adj＝0.02", "wacc_adj", {"wacc_adj": 0.02})
    jobs = []
    for i, c in enumerate(C):
        p = os.path.join(TMP, f"case{i:02d}.xlsx"); variant(base, p, cells, c["over"]); jobs.append(p)
    GRID = {"dk_B": [-0.10, -0.05, 0.0, 0.05, 0.10, 0.20, 0.30, 0.45], "hshare_B": [0.0, 0.0005, 0.002, 0.005, 0.01, 0.02, 0.04], "elas_B": [0.0, 0.3, 0.6, 0.9, 1.1, 1.3, 1.6]}
    for k, xs in GRID.items():
        for x in xs:
            p = os.path.join(TMP, f"rv_{k}_{x}.xlsx"); variant(base, p, cells, {k: x}); jobs.append(p)
    print(f"重算 {len(jobs)} 檔…")
    res = {os.path.basename(o_): readv(o_, cells) for o_ in recalc(jobs, os.path.join(TMP, "rc"))}
    for i, c in enumerate(C): c["tp"] = res[f"case{i:02d}.xlsx"]["tp"]; c["dcf"] = res[f"case{i:02d}.xlsx"]["dcf"]
    C.append(dict(name="終值改用自由現金流永續法", set="DCF 頁終值替代法列", keys="—", tp=b0["alt_tp"], dcf=b0["alt_dcf"], note="DCF 標準規格：替代法敏感度；讀基準檔 Val 頁"))
    px = val("px"); up0 = b0["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    targets = dict(px=px, up=px * (1 + upper) if upper is not None else None, dn=px * (1 + lower) if lower is not None else None)
    sol = {}; vjobs = []
    for k, xs in GRID.items():
        ys = [res[f"rv_{k}_{x}.xlsx"]["tp"] for x in xs]
        for nm, tg in targets.items():
            x = interp(xs, ys, tg) if tg is not None else None
            sol[(k, nm)] = x
            if x is not None:
                p = os.path.join(TMP, f"sv_{k}_{nm}.xlsx"); variant(base, p, cells, {k: x}); vjobs.append(p)
    vres = {os.path.basename(o_): readv(o_, cells)["tp"] for o_ in recalc(vjobs, os.path.join(TMP, "rc2"))} if vjobs else {}
    rev = []
    for k, nm_, fmt, note in (("dk_B", "情境 B：份額乘單價年變化（每台全球協作裝機對應的達明手臂營收）", "+0.0%;-0.0%", "FY2027–FY2032 每年；搜尋 −10%～+45%"),
                              ("hshare_B", "情境 B：每一萬台全球人形出貨中達明的台數（穩態）", "0.0", "台數份額 × 10,000；搜尋 0～400 台；情境 B 的 2030 年全球人形出貨取線 2b 基準"),
                              ("elas_B", "情境 B：營業費用彈性", "0.00", "搜尋 0～1.6；數值越低利益率擴張越快")):
        item = dict(name=nm_, base=val(k), fmt=fmt); chk = []
        for nm in ("px", "up", "dn"):
            item[nm] = sol[(k, nm)]
            if sol[(k, nm)] is not None: chk.append(f"{ {'px': '現價', 'up': '升一級', 'dn': '降一級'}[nm] }：重算 {vres[f'sv_{k}_{nm}.xlsx']:.1f} 對 目標 {targets[nm]:.1f}")
        item["note"] = note + ("；格點內插後整本重算驗證（" + "；".join(chk) + "）" if chk else "；格點範圍內加權目標價到不了任何目標") + "。情境 A、C 不動"
        if k == "hshare_B":   # 份額太小，百分比顯示會四捨五入成 0.1%，改以每一萬台幾台表示
            for x_ in ("base", "px", "up", "dn"):
                if item[x_] is not None: item[x_] *= 1e4
        rev.append(item)
    h = hashlib.sha1(json.dumps([[INv.cell(r, c).value for c in range(1, 7)] for r in range(4, cells["in_last"])], default=str, ensure_ascii=False).encode()).hexdigest()[:8]
    build_id = f"techman-v{VER}-{h}"
    C.insert(0, dict(name="基準（本檔）", set="—", keys="—", tp=b0["tp"], dcf=b0["dcf"]))
    sens = dict(build_id=build_id, fp=fp, tp0=b0["tp"], cases=C, rev=rev, px=px)
    os.makedirs(DIST, exist_ok=True)
    fin = os.path.join(TMP, OUT)
    cells = build(fin, L, sens)
    outp = recalc([fin], DIST)[0]
    bad = errscan(outp); print("錯誤值：", len(bad), bad[:10])
    if bad: sys.exit(1)
    json.dump(dict(build_id=build_id, base=b0, cases=[{k: c.get(k) for k in ("name", "keys", "tp", "dcf")} for c in C], rev=rev,
                   grid={k: dict(x=xs, tp=[res[f"rv_{k}_{x}.xlsx"]["tp"] for x in xs]) for k, xs in GRID.items()}),
              open(os.path.join(HERE, "sens.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    hrr = cells["hr"]
    Hs = openpyxl.load_workbook(outp, data_only=True)["Hist"]
    json.dump({"company": "達明機器人 Techman Robot", "ticker": "4585.TW", "model_sheet": "PL",
               "official_segments": [{"name": n, "label": l, "period": "9M26", "value": Hs[f"G{hrr[k]}"].value, "unit": "NT$M", "source": "115 年第 3 季合併財務報告 附註六(二十二) 客戶合約收入之細分（2026-11-12）"}
                                     for n, l, k in (("商品銷售（機器人手臂）", "商品銷售（機器人手臂） 營收", "arm"), ("自動化整合方案", "自動化整合方案 營收", "sol"), ("其他", "其他 營收", "oth"))],
               "sublines": [{"parent": "商品銷售（機器人手臂）", "labels": ["商品銷售：協作手臂（既有產品，命題）", "商品銷售：雙臂與輪式人形新品（命題）"]}],
               "check_labels": ["檢查：產品線合計 − 合併營收（應為 0）", "檢查：子列合計 − 商品銷售（應為 0）"],
               "note": "公司僅有單一應報導部門（附註十四：機器人手臂之製造、銷售及保固維修）；本檔以財報附註的產品線收入細分作為營收列。FY2023 產品別未找到（PL 頁該欄空白）"},
              open(os.path.join(HERE, "segments.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return outp, cells


CHECKS = [["tools/in_layout/check_in_layout.py", "{x}"], ["tools/sens_coverage/check_sens_coverage.py", "{x}", "--require-keycol"],
          ["tools/model_governance/check_governance.py", "{x}"], ["tools/model_governance/check_rating_gate.py", "{x}", "--strict"],
          ["tools/model_governance/check_zero_rows.py", "{x}"], ["tools/model_governance/check_cached_values.py", "{x}"],
          ["tools/segment_check/check_segments.py", HERE]]


def run_checks(x):
    out, ok = [], True
    for c in CHECKS:
        rp = subprocess.run([sys.executable, os.path.join(ROOT, c[0])] + [a_.format(x=x) for a_ in c[1:]], capture_output=True, text=True, cwd=ROOT)
        lines = rp.stdout.strip().splitlines() or [rp.stderr.strip()[-200:]]
        line = lines[0] if "zero_rows" not in c[0] and "cached" not in c[0] else lines[-1]
        out.append(f"{os.path.basename(c[0])}：{line.replace(HERE, 'physical_ai/techman').replace(ROOT + '/', '')}" + ("" if rp.returncode == 0 else "（未通過）"))
        ok &= rp.returncode == 0
        if rp.returncode: print(rp.stdout[-1500:], rp.stderr[-500:])
    return ok, out


def scan_names(x):
    wb = openpyxl.load_workbook(x); names = list(wb.defined_names.keys())
    bad = [n for n in names if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", n) or re.match(r"[RrCc][0-9]", n)]
    return len(names), bad


def write_readme(x, chk, cells):
    wb = openpyxl.load_workbook(x, data_only=True)
    V, IN, RD, SE, RC, PL = wb["Val"], wb["In"], wb["README"], wb["Sens"], wb["Recon"], wb["PL"]
    vr = cells["vr"]; PR = cells["PR"]["B"]
    g = lambda k, c="C": V[f"{c}{vr[k]}"].value
    iv = lambda k: IN.cell(cells["inrow"][k], 5).value
    f = lambda v, fm: (format(v, fm) if isinstance(v, (int, float)) else str(v))
    cases = [(SE.cell(r, 1).value, SE.cell(r, 4).value, SE.cell(r, 6).value, SE.cell(r, 8).value, SE.cell(r, 3).value) for r in range(11, SE.max_row + 1) if isinstance(SE.cell(r, 4).value, (int, float))]
    tp0 = g("tp"); top = sorted(cases, key=lambda c: -abs(c[1] / tp0 - 1))[:10]
    rts = sorted(set(c[3] for c in cases))
    rv0 = cells["rev_hdr"]; rv = [[RC.cell(r, c).value for c in range(1, 7)] for r in range(rv0 + 1, rv0 + 4)]
    yrs = lambda k, fm, c0="E": " | ".join(f(PL[f"{YC[y]}{PR[k]}"].value, fm) if PL[f"{YC[y]}{PR[k]}"].value is not None else "—" for y in YRS if YC[y] >= c0)
    nn, badn = scan_names(x)
    L = []; A = L.append
    A(f"# physical_ai/techman/ — 達明機器人 Techman Robot（4585.TW）個股模型 v{VER}"); A("")
    A(RD["A1"].value); A("")
    A("> 亞太掛牌（台股）。網站不公開本檔目標價。本 README 的數字由 `build_techman.py` 從重算後的成品儲存格產生，不手寫。"); A("")
    A("**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）。**沒有做與缺口（先讀）：**")
    A("1. 達明 2025-09-26 上市，公司未提供財測；本版縮小為「產品線營收推導＋標準損益表＋區間估值」。未建季度模型、地區別與通路別模型、反向 DCF 頁（以整本重算反解代替）。")
    A("2. **年出貨台數、平均單價、產能：未找到**（公司未揭露；年報產銷量值表未能讀取）。因此不拆份額與單價，改用兩者的乘積「手臂營收 ÷ 全球協作裝機」（Derived），其年變化為情境假設。")
    A("3. **雙臂與輪式人形新品的訂單、售價、出貨：未找到**（只有媒體轉述的時程）。台數份額為純假設（區間 0–0.1%），售價借用線 2b 全尺寸人形售價。")
    A("4. **市場共識目標價與共識 EPS：未找到**。協作純同業只有 2 家有報價（越疆、Doosan Robotics），EV ÷ 營收相差約 10 倍：基準取越疆，另一家只作敏感度高案。")
    A("5. FY2023 財務為資料商轉錄（公司原文未直接讀取）；FY2023 產品別營收未找到。公司財報經 financialfilings.com 擷取，未直接開啟 PDF。"); A("")
    A("**實體 AI 分部占營收：100%**（單一應報導部門：機器人手臂之製造、銷售及保固維修）。評等由協作手臂核心業務的評價與金融資產決定；"
      f"金融資產占情境 B DCF 股權價值 {f(g('d_finsh', 'D'), '.0%')}、占現價市值 {f(g('finpx'), '.0%')}。"); A("")
    A("## 結論（條件式）")
    for r in range(2, 6): A(f"- {RD.cell(r, 1).value}")
    A("")
    A("| 項目 | 情境 A（樂觀） | 情境 B（基準） | 情境 C（保守） | 加權 |"); A("|---|---|---|---|---|")
    for k, lab in (("d_v12", "DCF 情境價值推到 12 個月後"), ("ca", "Comparable"), ("tps", "情境目標價")):
        A(f"| {lab} | {f(g(k, 'C'), ',.0f')} | {f(g(k, 'D'), ',.0f')} | {f(g(k, 'E'), ',.0f')} | {f(g(k, 'F'), ',.0f')} |")
    A(f"| 收支關卡（FY2026–FY2030 股東 FCF 扣股利，NT$M） | {f(g('gate', 'C'), ',.0f')} | {f(g('gate', 'D'), ',.0f')} | {f(g('gate', 'E'), ',.0f')} | — |")
    A(f"| 營收年複合成長 FY2026–FY2032 | {f(g('cagr', 'C'), '.1%')} | {f(g('cagr', 'D'), '.1%')} | {f(g('cagr', 'E'), '.1%')} | — |")
    A(f"| FY2032 營業利益率 | {f(g('om32', 'C'), '.1%')} | {f(g('om32', 'D'), '.1%')} | {f(g('om32', 'E'), '.1%')} | — |"); A("")
    A(f"現價 {f(iv('px'), '.2f')} 元（Yahoo Finance 日線，股價基準日見標頭）；加權目標價 {f(tp0, ',.0f')} 元（DCF {f(g('dcf'), ',.0f')}、Comparable {f(g('comp'), ',.0f')}）；上檔空間 {f(g('up'), '+.1%')}；"
      f"估值評等 {g('rate')}；投資建議 {g('rec')}。WACC {f(g('wacc'), '.2%')}、ke {f(g('ke'), '.2%')}、β {f(iv('beta'), '.2f')}、g {f(iv('g_tv'), '.2%')}。"); A("")
    A("**結論的證據邊界：** 現價與歷史財務為 Verified；但目標價主要建立在 Assumed 與 Derived 輸入上（份額乘單價年變化、營業費用彈性、新品台數份額、本益比法與營收倍數法的權重）。"
      f"Sens 各案例的估值評等出現「{'、'.join(rts)}」；只用本益比法的 Comparable 為 {f(g('c_pe_ps'), ',.0f')} 元、只用營收倍數法為 {f(g('c_evs_ps'), ',.0f')} 元，兩法差距本身就是結論（分不出來，不是沒找到）。"); A("")
    nflip = sum(1 for c in cases if c[3] != g('rate'))
    A(f"**評等穩健性：** 基準上檔空間距最近級距邊界 {f(g('dist'), '.1f')} 個百分點；{len(cases)} 個敏感度案例中有 {nflip} 個的估值評等與基準不同"
      f"（{'、'.join(c[0] for c in cases if c[3] != g('rate'))}）。會翻轉評等的都是極端設定；但兩種同業比較法差距仍大，幅度的把握低於方向。重判條件見失效條件。"); A("")
    A("## 命題")
    for r in range(6, 13): A(f"- {RD.cell(r, 1).value}")
    A("")
    A("## 損益摘要（情境 B；NT$M；FY2025 實績、FY2026 為前三季實績＋第四季模型）")
    A("| 列 | " + " | ".join(f"FY{y}" for y in YRS if y >= 2025) + " |"); A("|---|" + "---|" * 8)
    for k, lab, fm in (("armc", "協作手臂（既有產品）", ",.0f"), ("newp", "雙臂與輪式人形新品", ",.0f"), ("arm", "商品銷售（機器人手臂）", ",.0f"), ("sol", "自動化整合方案", ",.0f"), ("oth", "其他", ",.0f"), ("rev", "營收", ",.0f"),
                       ("gm", "毛利率", ".1%"), ("opexr", "營業費用率", ".1%"), ("op", "營業利益", ",.0f"), ("opm", "營業利益率", ".1%"), ("nonop", "業外（主要為利息收入）", ",.0f"), ("ni", "稅後淨利", ",.0f"), ("eps", "EPS（元）", ".2f"), ("fcff", "FCFF", ",.0f")):
        A(f"| {lab} | {yrs(k, fm)} |")
    A("")
    A("## 反解（整本重算；只動情境 B 的一個變數）")
    A("| 主導變數 | 基準 | 支持現價所需 | 升一級所需 | 降一級所需 |"); A("|---|---|---|---|---|")
    for rw, fm in zip(rv, ("+.1%", ".1f", ".2f")): A(f"| {rw[0]} | {f(rw[1], fm)} | {f(rw[2], fm)} | {f(rw[3], fm)} | {f(rw[4], fm)} |")
    A("")
    A("反解值是「加權目標價等於該門檻」的點；情境 A、C 不動，所以單動情境 B 能移動的範圍有限。"); A("")
    A("## 敏感度前十大（加權目標價相對基準；整本重算）")
    A("| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |"); A("|---|---|---|---|---|---|")
    for c in top: A(f"| {c[0]} | `{c[4]}` | {f(c[1], ',.0f')} | {f(c[1] / tp0 - 1, '+.1%')} | {f(c[2], ',.0f')} | {c[3]} |")
    A(""); A(f"全部 {len(cases)} 案見 xlsx Sens 頁。"); A("")
    A("## 產品線（官方揭露）與口徑")
    A("- 公司僅有單一應報導部門。營收列用財報附註「客戶合約收入之細分」的產品線：商品銷售（機器人手臂）、自動化整合方案、其他；年報名稱為機械手臂及相關零組件、自動化整合解決方案、其他。")
    A("- 命題子列掛在「商品銷售（機器人手臂）」之下：協作手臂（既有產品）＋雙臂與輪式人形新品，子列合計＝產品線（核對列為 0）。")
    A("- 會計口徑：IFRS（台灣上市公司法定財報，即 GAAP）；無非控制權益。Comparable 取用年度：FY2028（目標時點的未來 12 個月；同業倍數也是未來 12 個月）。"); A("")
    A("## 主要假設（In 頁；藍字可改）")
    A(f"- FY2026 錨點：前三季實績＋第四季（營收年增 {f(iv('grow_q4'), '.0%')}，10 月年增 14.9%、11 月年增 42.7%，12 月假設年增 14%；毛利率＝前三季 {f(iv('gm_base'), '.1%')}；營業費用＝第三季 ×（1＋{f(iv('opexq_adj'), '.1%')}）；業外只計利息收入）。")
    A(f"- 協作手臂：全球協作裝機讀線 2a（情境 A／B／C＝高／基準／低）× 每台全球裝機對應的達明手臂營收；該值年變化 A／B／C＝{f(iv('dk_A'), '+.0%')}／{f(iv('dk_B'), '+.0%')}／{f(iv('dk_C'), '+.0%')}。")
    A(f"- 新品：全球人形出貨與售價讀線 2b；達明台數份額（穩態，FY2030 起）A／B／C＝{f(iv('hshare_A'), '.2%')}／{f(iv('hshare_B'), '.2%')}／{f(iv('hshare_C'), '.2%')}，FY2027–FY2029 爬坡 10%／40%／70%。")
    A(f"- 自動化整合方案年增 A／B／C＝{f(iv('gsol_A'), '.0%')}／{f(iv('gsol_B'), '.0%')}／{f(iv('gsol_C'), '.0%')}；毛利率加減 {f(iv('gmadj_A'), '+.0%')}／{f(iv('gmadj_B'), '+.0%')}／{f(iv('gmadj_C'), '+.0%')}；營業費用彈性 {f(iv('elas_A'), '.1f')}／{f(iv('elas_B'), '.1f')}／{f(iv('elas_C'), '.1f')}（營收衰退時費用不減）。")
    A(f"- 業外：利息收入＝金融資產收益率 {f(iv('int_yield'), '.2%')} × 期初金融資產；其他業外基準 0。有效稅率 {f(iv('tax_r'), '.1%')} → 長期 {f(iv('tax_lt'), '.0%')}。")
    A(f"- DCF：rf {f(iv('rf'), '.2%')}、ERP {f(iv('erp'), '.0%')}＋CRP {f(iv('crp'), '.2%')}、β {f(iv('beta'), '.2f')}（達明與同業各自 Blume 調整後中位數；達明上市僅約 1 年，β 統計意義有限）、g＝MIN(3%, rf)、RONIC＝WACC。租賃視為營業成本（折舊攤銷扣除租賃本金、租賃負債不列債務）；金融資產以帳面另加、利息不進 FCFF。")
    A(f"- Comparable（FY2028）：核心業務＝（1 − {f(iv('w_evs'), '.0%')}）× 核心稅後營業利益 × 同業前瞻本益比中位數 {f(iv('pe_peer'), '.1f')} 倍 ＋ {f(iv('w_evs'), '.0%')} × 營收 × 協作同業 EV ÷ 營收 {f(iv('evs_peer'), '.2f')} 倍；再加金融資產帳面。相對倍數係數 1.00（未調整：缺歷史）。")
    A(f"  - 同業前瞻本益比（最新收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS，同口徑）：Fanuc {f(iv('pe_fanuc'), '.1f')}（`physical_ai/fanuc` EPS 287.83 日圓）、安川 {f(iv('pe_yask'), '.1f')}（`physical_ai/yaskawa` 210.84 日圓）、上銀 {f(iv('pe_hiwin'), '.1f')}（`physical_ai/hiwin` 14.375 元）、"
      f"匯川 {f(iv('pe_inov'), '.1f')}（`physical_ai/inovance` 2.221 元）、埃斯頓 {f(iv('pe_estun'), '.1f')}（`physical_ai/estun` 0.1982 元，離群）。")
    A(f"  - 協作純同業：越疆前瞻 EV ÷ 營收 {f(iv('evs_dobot'), '.2f')} 倍（分母為本專案越疆模型情境 B 的 FY2027 營收）；Doosan Robotics 近四季 {f(iv('evs_doosan'), '.1f')} 倍只作高案。股數、淨現金為 2026-09 資料商頁面值。"); A("")
    A("## 對帳（線層級變數；xlsx「對帳」頁與 Thesis 頁）")
    A("- 讀線 2a `physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx` 下游取數：`IR.inst.cobot.<年>.<lo/base/hi>`（2025–2032 全球協作裝機）、`IR.share.cobot.*`、`IR.payback.cncobot`、輸入頁中國國產協作本體價（後三者只作依據）。")
    A("- 讀線 2b `physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx` 下游取數：`SHIP_2026`–`SHIP_2032`（低／基準／高）、`HUM_PRICE_2026`、`HUM_PRICE_2030`。")
    A("- **與線模型不一致處：** (1) 情境 A／B／C 分別讀線模型高／基準／低（本模型自設配對）；(2) 人形售價 2027–2029 幾何內插、2031 起持平（線 2b 只給 2026 與 2030）；(3) 達明新品為輪式上半身雙臂與重負載雙臂，套用全尺寸人形售價是類比；(4) 線 2a 無品牌份額與達明單價，本模型以「手臂營收 ÷ 全球協作裝機」合成量代替。"); A("")
    A("## 限制")
    for r in (16, 17): A(f"- {RD.cell(r, 1).value}")
    A("- 同業本益比的分母是本專案模型值，不是市場共識；日本公司會計年度月份不同；同業只有 5 家，不做迴歸。")
    A("- Comparable 兩法同口徑：同業未來 12 個月倍數（FY2027）× 達明目標時點的未來 12 個月（FY2028）。同業本益比含同業自身的業外與現金，達明則把金融資產分開計。協作純同業只有越疆一家進基準，且仍虧損、成長高於達明。")
    A("- 情境 C 的終值為負時以 0 計（虧損業務不假設永續經營）；情境 A、B 終值占核心 EV 超過八成（Val 頁標示）。")
    A("- 金融資產中 52.4 億元為以攤銷後成本入帳的公司債與特別股，未依市價評價；年報另載 1 億美元海外投資公司計畫，資金用途可能改變。")
    A("- 同業 EPS 的分母都是本專案模型（含上銀），不是市場共識；同業本益比整組拉高到 50 倍，評等仍是放空。\n- display_check.json 未建。已由未參與製作的代理以獨立程式重算三情境 DCF、同業比較與加權目標價，並回查主要來源；指出的對照案、敏感度高案與過期說明已修正。"); A("")
    A("## 修正紀錄")
    A("- v0.2（12 月 25 日）：(1) 第四季營收改用 10、11 月月營收實績，營業費用照彈性同步上修；(2) 同業前瞻倍數原乘 FY2027，少算一年成長，改乘 FY2028；(3) 越疆倍數由近四季營收改為前瞻營收，不再把越疆的高成長套給達明；(4) 安川、上銀、匯川、埃斯頓的 EPS 換成新版模型；(5) 越疆倍數裡的港元、人民幣匯率改為跟著每週換價，原停在 11 月 20 日；(6) 同業本益比的敏感度高案由匯川改為恒立液壓（匯川現在就是中位數，沒有作用）；(7) 前版口徑的對照案改為近四季倍數乘 FY2027 營收，原誤乘 FY2028；(8) 對照公司說法與第四季的實績更新到 11 月。(5) 只有很小的影響，(6)(7)(8) 不影響目標價。"); A("")
    A("## 驗證")
    A("- LibreOffice 重算後錯誤值 0 格。核對程式：")
    for c in chk: A(f"  - {c}")
    A(f"- 具名儲存格掃描：共 {nn} 個；符合 `^[A-Za-z]{{1,3}}[0-9]+$` 或 `^[RrCc][0-9]` 者 {len(badn)} 個{('：' + '、'.join(badn)) if badn else ''}。"); A("")
    A("## 檔案")
    A("- `build_techman.py`：讀線模型、建置、整本重算敏感度與反解、核對、產生本 README、`sens.json`、`segments.json`。")
    A(f"- 成品：`dist/{OUT}`；HTML 展示層：`dist/{OUT[:-5]}.html`（`gen_html_json.py` 產生 `html.json`，再由 `tools/company_html/build_company_html.py` 產生；不引用任何目標價儲存格）。")
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")


if __name__ == "__main__":
    outp, cells = main()
    ok, chk = run_checks(outp)
    for c in chk: print(c)
    write_readme(outp, chk, cells)
    print("具名儲存格掃描：", scan_names(outp))
    print("成品：", outp, "核對", "全部通過" if ok else "有失敗")
    sys.exit(0 if ok else 1)
