#!/usr/bin/env python3
"""LY Corporation（4689）個股模型 v0.4：命題（原型 A 按廣告計價的單位經濟）＋官方營收分部 → 損益 → DCF／分部加總 → 目標價。

用法：
  python3 software_ai/lycorp/build_lycorp.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_lycorp.py 逐案整本重算用）
本版未做先驗（工作單 G 節）。金額＝十億日圓，除非另註。FY＝4 月制（FY2026＝2026-04～2027-03）。
所有歷史數字取自 data/facts_lycorp.csv 的事實列（Q 頁複寫），來源與標記逐列寫在 Q 頁。
"""
import datetime, hashlib, importlib.util, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
VER = "0.4"
BUILDDATE = datetime.date(2026, 12, 24)
FYE = datetime.date(2027, 3, 31)

# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價與匯率、rf（software_ai/data/tools/px.py）、
# 同業現價 P/S、歷史相對倍數（方法 v2）。下列「MKT」區塊是建置程式唯一讀市場輸入之處。
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
# ---- MKT 區塊開始 ----
PXC, RFC, FXC = PX.close("LYCORP"), PX.rf("JP"), PX.fx("USDJPY")
PXDATE = datetime.date.fromisoformat(PXC["date"])
RFDATE = datetime.date.fromisoformat(RFC["date"])
PPF = "peer_ps_%s_lycorp.json" % PX.DATE
# ---- MKT 區塊結束 ----
PXF = "closes_%s.csv" % PX.DATE
VALDATE = PXDATE
DATADATE = PXDATE          # 財報事實截止＝FY2026 Q2（2026-11-05 發布）；2026-12-02 查證 IR 公告無新季度實績（見 README）
TGT = datetime.date(PXDATE.year + 1, PXDATE.month, PXDATE.day)

args = sys.argv[1:]
OUT = args[0]
SENS = json.load(open(args[args.index("--sens") + 1], encoding="utf-8")) if "--sens" in args else None
OVR = {}
for i, a in enumerate(args):
    if a == "--set":
        k, v = args[i + 1].split("=", 1)
        OVR[k] = float(v)

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAP = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKV = SNAP["source"]["version"]
tk_luna = SNAP["items"]["IF_PriceRef_Luna"]["values"]
tk_sol = SNAP["items"]["IF_PriceRef_Sol"]["values"]
tk_astra = SNAP["items"]["IF_PriceRef_Astra"]["values"]
tk_fc_luna = SNAP["items"]["IF_FullCost_Luna"]["values"]["VR200 NVL72"]["基準"]
tk_taskmult = SNAP["items"]["IF_TaskTokMult"]["values"]

RMJ = json.load(open(os.path.join(DATA, "relmult_hist", "out", "lycorp.json"), encoding="utf-8"))
RM_METHOD = RMJ["method_version"].split("（")[0]
RMG = RMJ["groups"]
RMSEG = {"Media": RMG["Media"], "Commerce": RMG["Commerce"], "Strategic": RMG["Strategic"]}

# 規格第 5 節第 3 條：係數夾在自身近 20 季相對 P/S 的最低到最高
REL_CLIP = {g_: min(max(RMSEG[g_]["geo_base"], RMSEG[g_]["ps_stats"]["min"]), RMSEG[g_]["ps_stats"]["max"]) for g_ in RMSEG}
import csv as _csv
PSNAMES = {"Media": [("CYBERAGENT", "CyberAgent"), ("RECRUIT", "Recruit Holdings"), ("NAVER", "NAVER"), ("META", "Meta Platforms")],
           "Commerce": [("RAKUTEN", "Rakuten Group"), ("ZOZO", "ZOZO"), ("MERCARI", "Mercari"), ("MONOTARO", "MonotaRO")],
           "Strategic": [("RAKUTEN", "Rakuten Group"), ("PYPL", "PayPal"), ("XYZ", "Block")]}
_PSF = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PSJ = _PSF["companies"]["lycorp"]["groups"]
PS_ASOF = datetime.date.fromisoformat(_PSF["as_of"])
PSROWS = []   # (分部, 代號, 公司, P/S, 價格日, 幣別)
_cur = {"CYBERAGENT": "JPY", "RECRUIT": "JPY", "NAVER": "KRW", "META": "USD", "RAKUTEN": "JPY", "ZOZO": "JPY", "MERCARI": "JPY", "MONOTARO": "JPY", "PYPL": "USD", "XYZ": "USD"}
for g_, lst_ in PSNAMES.items():
    _stale = {x.split("(")[0]: datetime.date.fromisoformat(x.split("(")[1].rstrip(")")) for x in PSJ[g_]["stale"]}
    for tk_, nm_ in lst_:
        PSROWS.append((g_, tk_, nm_, float(PSJ[g_]["peers"][tk_]), _stale.get(tk_, PS_ASOF), _cur[tk_]))
PSDB = {g_: PSJ[g_]["db_last_quarter"]["median"] for g_ in PSNAMES}


def _q(v, q):
    v = sorted(v); n = len(v); pos = (n - 1) * q; lo = int(pos); fr = pos - lo
    return v[lo] + (v[min(lo + 1, n - 1)] - v[lo]) * fr


PSQ = {g_: (round(_q([x[3] for x in PSROWS if x[0] == g_], 0.25), 3), round(_q([x[3] for x in PSROWS if x[0] == g_], 0.5), 3), round(_q([x[3] for x in PSROWS if x[0] == g_], 0.75), 3)) for g_ in PSNAMES}

# 同業倍數（stockanalysis.com 統計頁，EV／EBITDA TTM；資料日與擷取日 2026-11-16）
PEERS = [  # (分部, 公司, 代號, 會計準則, 租賃處理, EV 十億本幣, TTM EBITDA 十億本幣, 倍數, 資料日, 幣別, 來源路徑)
    ("Media", "CyberAgent", "4751", "未取得", "未取得", 645.62, 98.28, 6.59, datetime.date(2026, 10, 22), "JPY", "tyo/4751"),
    ("Media", "Recruit Holdings", "6098", "IFRS（公開常識，未於資料頁核對）", "未取得", 25870.0, 800.86, 31.19, datetime.date(2026, 10, 23), "JPY", "tyo/6098"),
    ("Media", "NAVER", "035420", "K-IFRS（公開常識，未於資料頁核對）", "未取得", 24150.0, 3020.0, 7.05, datetime.date(2026, 10, 23), "KRW", "krx/035420"),
    ("Media", "Meta Platforms", "META", "US GAAP（公開常識，未於資料頁核對）", "未取得", 1670.0, 116.19, 14.40, datetime.date(2026, 11, 13), "USD", "stocks/meta"),
    ("Commerce", "Rakuten Group", "4755", "IFRS（公開常識，未於資料頁核對）", "未取得", 1900.0, 451.70, 4.24, datetime.date(2026, 9, 11), "JPY", "tyo/4755"),
    ("Commerce", "ZOZO", "3092", "未取得", "未取得", 1010.0, 79.92, 12.62, datetime.date(2026, 11, 13), "JPY", "tyo/3092"),
    ("Commerce", "Mercari", "4385", "未取得", "未取得", 853.83, 46.78, 18.25, datetime.date(2026, 8, 28), "JPY", "tyo/4385"),
    ("Commerce", "MonotaRO", "3064", "未取得", "未取得", 1160.0, 57.92, 20.07, datetime.date(2026, 10, 16), "JPY", "tyo/3064"),
    ("Strategic", "Rakuten Group", "4755", "IFRS（公開常識，未於資料頁核對）", "未取得", 1900.0, 451.70, 4.24, datetime.date(2026, 9, 11), "JPY", "tyo/4755"),
    ("Strategic", "PayPal", "PYPL", "US GAAP（公開常識，未於資料頁核對）", "未取得", 53.21, 6.52, 8.16, datetime.date(2026, 11, 13), "USD", "stocks/pypl"),
    ("Strategic", "Block", "XYZ", "US GAAP（公開常識，未於資料頁核對）", "未取得", 45.50, 1.55, 29.39, datetime.date(2026, 10, 26), "USD", "stocks/xyz"),
]


def _quart(v, q):
    v = sorted(v); n = len(v); pos = (n - 1) * q; lo = int(pos); fr = pos - lo
    return v[lo] + (v[min(lo + 1, n - 1)] - v[lo]) * fr


RELR = {g_: (RMSEG[g_]["geo_base"], RMSEG[g_]["sens"]["low"], RMSEG[g_]["sens"]["high"]) for g_ in RMSEG}
MQ = {}
for g_ in ("Media", "Commerce", "Strategic"):
    v_ = [x[7] for x in PEERS if x[0] == g_]
    MQ[g_] = (round(_quart(v_, 0.25) * RELR[g_][0], 2), round(_quart(v_, 0.75) * RELR[g_][0], 2))

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "PL", "DCF", "Val", "Peers", "RevDCF", "Recon", "Sens", "Sources"]}

YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
C0 = 3  # 欄 C＝FY2023
CL = [L(C0 + i) for i in range(10)]  # C..L
ACT = CL[:3]
FC = CL[3:]


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}   # key -> row
IN_ROWS = []  # (key,label,unit,lo,base,hi,tag,src,note)
SEC = []


def sec(title):
    IN_ROWS.append(("#", title))


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


F25 = "https://data.swcms.net/file/lycorp-ir/dam/jcr:977c1536-eca8-4f95-b8ed-5b6df7c8e884/140120260507518939.pdf"
T2Q = "https://www.lycorp.co.jp/en/ir/news/manual_20261105153006/main/0/link/pdfFile.pdf"
S2Q = "https://www.lycorp.co.jp/en/ir/library/presentations/main/017/teaserItems2/01/linkList/04/link/en2026q2_presentation.pdf"
A2Q = "https://www.lycorp.co.jp/en/ir/library/presentations/main/017/teaserItems2/01/linkList/05/link/en2026q2_presentation_app.pdf"
SNAPSRC = "data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6，import_tokenomics.py --check 通過）"
UE = "v0.2 改讀 unit_economics（該模型 v0.1 完成前於此自建）"

sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝FY2026 Q2，2026-11-05 發布；截止日起無新季度實績）", "日期", None, DATADATE, None, "Derived", "財報事實取自 facts_lycorp.csv（FY2026 Q2 決算短信，2026-11-05）；2026-12-02 查 LY IR 公告：其後只有 2026-11-09 半期報告書與 Q2 質疑應答要旨，FY2026 Q3 預定 2027-02-04")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/{PXF}（Yahoo Finance 日線收盤，經 data/tools/px.py 讀取）")
inp("rf_date", "無風險利率基準日", "日期", None, RFDATE, None, RFC["tag"], f"software_ai/data/market_params_{PX.DATE}.json（px.rf(\"JP\")）")
inp("cons_date", "共識目標價基準日", "日期", None, datetime.date(2026, 9, 8), None, "Verified", "kabuyoho.jp 頁面日期")
inp("val_date", "評價日", "日期", None, VALDATE, None, "Derived", "同股價基準日（資產負債表為 2026-09-30，見下）")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(E6,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye", "FY2026 會計年度結束日", "日期", None, FYE, None, "Verified", "公司 4 月制")
inp("px", f"現價（{PXDATE.isoformat()} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/{PXF} 代號 LYCORP（4689.T；Yahoo Finance 日線收盤，未還原股利；單一來源）", "G14 全批統一換價，現價與匯率來自同一份共用收盤檔")
inp("sh_out", "發行股數（含庫藏，法定申報封面，2026-09-30）", "百萬股", None, 6888.742311, None, "Verified", T2Q + " 封面（第一來源）", "與 Yahoo!ファイナンス 2026-10-26 的 6,888,742,311 股一致")
inp("sh_tsy", "庫藏股（2026-09-30，封面；含下列三個股權交付信託持股）", "百萬股", None, 25.505766, None, "Verified", T2Q + " 封面", "")
inp("sh_trust", "其中：股票交付信託持股（J-ESOP、董事激勵計畫、Stock Delivery ESOP；視同待交付的 RSU 類，計入稀釋）", "百萬股", None, 20.089266, None, "Verified", T2Q + " 封面", "封面註記三信託合計 20,089,266 股")
inp("rsu_forf", "信託股預期沒收率", "%", None, 0.0, 0.2, "Assumed", "未取得：公司未揭露沒收率；基準 0（全數交付，偏保守）", "", "0%")
inp("opt_n", "選擇權、可轉債、ASR 稀釋股數（庫藏股法）", "百萬股", 0.0, 9.252734, 29.342, "Derived", "FY2025 決算短信（2026-05-08）附註 10 每股盈餘 p.33：完全稀釋增加股數 29.342 百萬股 − 本表信託股 20.089266 百萬股", "公司把三個信託持股當庫藏股扣除，29.342 可能已含信託股，故扣掉避免重複；公司未拆分信託股與選擇權，低＝0（全為信託股）、高＝29.342（全為選擇權）；FY2025 全年加權口徑")
inp("sh_dil", "評價日稀釋股數＝發行 − 庫藏 ＋ 信託股 ×（1 − 沒收率）＋ 選擇權庫藏股法", "百萬股", None, "=@@sh_out@@-@@sh_tsy@@+@@sh_trust@@*(1-@@rsu_forf@@)+@@opt_n@@", None, "Derived", "DCF 與 Comparable 規格第 3 節", "", "#,##0.000")
inp("debt0", "有息負債（不含金融事業，2026-09-30）", "十億日圓", None, 1384.7, None, "Verified", A2Q + " p.11", "口徑：債務本金＋租賃負債 201.7 十億日圓（同附錄 p.11；IFRS 16，營業與融資租賃不分，全數計入），與 FCFF 的資本支出含使用權資產取得、折舊含使用權資產折舊一致；PayPay 銀行存款與放款不在內")
inp("nd0", "淨有息負債（不含金融事業，2026-09-30）", "十億日圓", None, 777.1, None, "Verified", A2Q + " p.11", "公司圖表；現金為 debt0 − nd0（Derived）")
inp("nci0", "非控制權益（帳面，2026-09-30）", "十億日圓", None, 715.636, None, "Derived", T2Q + " p.9：權益 3,763,781 − 母公司持分 3,048,145（百萬日圓）", "帳面值；DCF 腿改用市值口徑（見 nci_mv、nci_mult），P/S 主腿依 G8 只扣帳面一次")
inp("nci_mv", "上市與有估值子公司的非控制權益市值（2026-09-30）", "十億日圓", None, "=519.7/0.31*(1-0.31)+507.4/0.528*(1-0.528)+51.7/0.469*(1-0.469)+28/0.539*(1-0.539)+50.3/0.579*(1-0.579)", None, "Derived", A2Q + " p.8（公司持分公允價值與持股比率）：PayPay 519.7／31.0%、ZOZO 507.4／52.8%、ASKUL 51.7／46.9%、Kurashiru 28.0／53.9%、LINE Pay Taiwan 50.3／57.9%；少數股權市值＝持分市值 ÷ 持股比率 ×（1 − 持股比率）", "只含公司列示公允價值的五家合併子公司；其他子公司的少數股權未計，偏低估", "#,##0.0")
inp("nci_mult", "非控制權益估值倍數（市值 ÷ 帳面；帳面＝1）", "倍", 1.0, "=@@nci_mv@@/@@nci0@@", 3.05, "Derived", "nci_mv ÷ nci0。v0.3 為判斷值 1.5 倍，依據的 PayPay 持分 712.6 十億日圓是 2026-03-31 值", "低＝帳面；高＝以 2026-03-31 公允價值（FY2025 Q4 附錄 p.8：PayPay 712.6／31.0%、ZOZO 511.4／51.8%、ASKUL 46.8／46.9%、Kurashiru 21.8／54.5%、LINE Pay Taiwan 60.4／58.1%）除以現行帳面", "0.00")
inp("eqm0", "權益法投資（帳面，2026-09-30；股權價值加項）", "十億日圓", 59.7, 220.82, 220.82, "Verified", T2Q + " p.8 資產負債表", "個股DCF標準規格第 3a 節：非營運權益投資按最近帳面計入；FCFF 不含其損益。低＝只計公司有列公允價值的 Demae-can 6.4 與 WEBTOON Entertainment 53.3（附錄 p.8）合計 59.7。其他金融資產 882.019 十億日圓未計入：多屬 PayPay 等金融事業的營運資產，且資產負債表未拆出可動用的非營運部分", "#,##0.0")

sec("B. 營收：Media 搜尋廣告（命題模組：查詢 × 每查詢收益）")
inp("q0", "Yahoo! JAPAN 搜尋查詢量基期（FY2025，十億次／年）", "十億次", 40, 70, 120, "Assumed", "公司未揭露查詢量（未找到）；以每查詢收益換算，只影響推論成本，不影響營收基準", UE)
inp("qg26", "搜尋基礎成長：FY2026（無 AI 影響的有機查詢×價格）", "%", -0.06, -0.02, 0.02, "Assumed", "FY2026 上半年搜尋廣告 YoY＝Q1 −6.8%、Q2 −1.7%（簡報；Derived 上半年約 −4.3%），含部分 AI 影響", "", "0.0%")
inp("qg32", "搜尋基礎成長：FY2032（線性收斂）", "%", -0.03, 0.0, 0.03, "Assumed", "無證據，收斂到零成長", "", "0.0%")
inp("div_A", "情境 A：FY2032 搜尋查詢分流到聊天介面的占比", "%", 0.05, 0.10, 0.2, "Assumed", "無證據；A＝分流小（LINE／Yahoo! 留住查詢）", "", "0%")
inp("div_B", "情境 B：FY2032 搜尋查詢分流占比", "%", 0.1, 0.20, 0.35, "Assumed", "無證據；基準", "", "0%")
inp("div_C", "情境 C：FY2032 搜尋查詢分流占比", "%", 0.2, 0.35, 0.5, "Assumed", "無證據；C＝聊天介面（含 ChatGPT Apps）大量接走查詢", "", "0%")
inp("lift_A", "情境 A：FY2032 AI 轉換率提升帶動的每次點擊價格提升", "%", 0.08, 0.15, 0.25, "Assumed", "公司自揭 AI 功能使用者購前轉換 1.7 倍（非隨機對照，Interested-party）只作方向", "", "0%")
inp("lift_B", "情境 B：FY2032 每次點擊價格提升", "%", 0.02, 0.08, 0.15, "Assumed", "同上", "", "0%")
inp("lift_C", "情境 C：FY2032 每次點擊價格提升", "%", 0.0, 0.02, 0.08, "Assumed", "同上", "", "0%")

sec("C. 營收：Media 其餘線、Commerce、Strategic")
inp("ag26", "帳號廣告基礎成長：FY2026", "%", 0.06, 0.12, 0.16, "Assumed", "FY2026 上半年帳號廣告 +12.5%（決算短信 FY2026 Q2 p.5）", "", "0.0%")
inp("ag32", "帳號廣告基礎成長：FY2032", "%", 0.0, 0.04, 0.08, "Assumed", "線性收斂；無證據", "", "0.0%")
inp("aim_A", "情境 A：FY2032 LINE 官方帳號 AI Mode／Agent i BIZ 帶動帳號廣告增量", "%", 0.06, 0.12, 0.2, "Assumed", "公司預告 AI Mode 2026 年內上線（未量化）", "", "0%")
inp("aim_B", "情境 B：同上", "%", 0.0, 0.06, 0.12, "Assumed", "同上", "", "0%")
inp("aim_C", "情境 C：同上", "%", -0.02, 0.0, 0.06, "Assumed", "同上", "", "0%")
inp("dg26", "展示廣告成長：FY2026", "%", -0.09, -0.05, 0.0, "Assumed", "FY2026 上半年展示約 −5.4%（Derived：Q1 −2.5%、Q2 −8.2%）", "", "0.0%")
inp("dg32", "展示廣告成長：FY2032", "%", -0.03, 0.0, 0.03, "Assumed", "線性收斂", "", "0.0%")
inp("og26", "Media 其他（含用戶付費）成長：FY2026", "%", 0.04, 0.10, 0.14, "Assumed", "用戶付費等 H1 +13.0%、LYP Premium 直接訂閱 6.37→10.90 百萬", "", "0.0%")
inp("og32", "Media 其他成長：FY2032", "%", 0.0, 0.03, 0.06, "Assumed", "線性收斂", "", "0.0%")
inp("cg26", "Commerce 成長：FY2026", "%", 0.08, 0.14, 0.20, "Assumed", "H1 +11.8%（ASKUL 網路攻擊使 FY2025 下半年基期偏低）；公司指引 +20.1% 只在 Recon 對照", "", "0.0%")
inp("cg32", "Commerce 成長：FY2032", "%", 0.0, 0.02, 0.05, "Assumed", "線性收斂", "", "0.0%")
inp("sg26", "Strategic 成長：FY2026", "%", 0.20, 0.28, 0.34, "Assumed", "H1 +31.4%；PayPay 營收 H1 YoY 約 +27%", "", "0.0%")
inp("sg32", "Strategic 成長：FY2032", "%", 0.0, 0.02, 0.06, "Assumed", "線性收斂", "", "0.0%")
inp("oth0", "Other 分部（FY2026 起每年，十億日圓）", "十億日圓", 5, 9.9, 12, "Derived", "FY2025 實績 9.861（決算短信 p.32）；H1 FY2026 3.8", "", "0.0")
inp("adj0", "Adjustments（分部間消除，每年）", "十億日圓", -14, -12.1, -10, "Derived", "FY2025 實績 −12.086", "", "0.0")

sec("D. AI 新營收：Agent i（使用者 × 付費占比 × 月費；使用者 × 廣告 ARPU）")
inp("ag_u0", "Agent i「日活」基期（2026-06，跨服務累計加總；百萬）", "百萬人", 8, 12.0, 14, "Interested-party", "https://www.lycorp.co.jp/en/ir/library/presentations/main/017/teaserItems2/00/linkList/04/link/en2026q1_presentation.pdf p.7", "公司定義寬鬆（累計加總）；來源誘因：管理層向市場展示 AI 採用率")
inp("ag_ug", "Agent i 使用者年增（FY2027 起）", "%", 0.0, 0.20, 0.40, "Assumed", "無證據", "", "0%")
inp("agp_A", "情境 A：FY2032 付費占 Agent i 使用者比例", "%", 0.03, 0.06, 0.1, "Assumed", "公司計畫高 token 用量者付費方案（價格未公布）", "", "0%")
inp("agp_B", "情境 B：同上", "%", 0.01, 0.03, 0.06, "Assumed", "同上", "", "0%")
inp("agp_C", "情境 C：同上", "%", 0.0, 0.01, 0.03, "Assumed", "同上", "", "0%")
inp("ag_price", "Agent i 付費方案月費（日圓／月）", "日圓", 500, 800, 1500, "Assumed", "價格未公布（LYP Premium 650、Lite 290 為對照）", "", "0")
inp("ag_adarpu", "Agent i 廣告 ARPU：FY2032 年化（日圓／使用者／年）", "日圓", 200, 500, 1000, "Assumed", "Agent i 展示廣告 2026-07 起部分計費，無金額揭露", "", "0")

sec("E. 推論成本（只讀 Tokenomics 快照；不自行估 token 價格）")
inp("tok_chat", "一般聊天每次互動 token 數", "token", 1000, 2000, 4000, "Assumed", "未取得：公司未揭露 token 量或代理任務量（Agent i 只揭露「日活」與購前轉換倍數），無法由揭露校準每任務 token；此為 Assumed，不是揭露值", "", "0")
inp("tok_mult", "任務倍數（IF_TaskTokMult 第 2 個任務類別）", "倍", 1.0, tk_taskmult[1], 9.2, "Assumed", f"Tokenomics {TKV} IF_TaskTokMult＝{[round(x,2) for x in tk_taskmult]}；對應哪個任務類別待 AI供應鏈 確認，低＝一般聊天、高＝第 3 類", "", "0.00")
inp("ptok", "向模型商購買的市場價（US$／百萬 token，參考請求混合）", "US$/M", tk_fc_luna, tk_luna, tk_sol, "Analogy", f"Tokenomics {TKV}：基準＝IF_PriceRef_Luna {tk_luna:.4f}；高＝IF_PriceRef_Sol {tk_sol:.3f}；低＝IF_FullCost_Luna（VR200 基準）{tk_fc_luna:.4f} 為模型商自己做的全成本下限，不是市場價；採用哪一級模型為 Assumed", "待 AI供應鏈 登錄軟體公司採購價名稱", "0.0000")
inp("route_cheap", "路由到便宜模型（IF_PriceRef_Luna 級）的 token 占比；只在 ptok 高於 Luna 時有效", "%", None, 0.0, 0.7, "Assumed", "模型組合假設：Agent i 以任務路由降低成本；無公司揭露", "", "0%")
inp("ptok_eff", "有效 token 價格＝ptok ×（1 − 路由占比）＋ Luna 價 × 路由占比", "US$/M", None, f"=@@ptok@@*(1-@@route_cheap@@)+{tk_luna}*@@route_cheap@@", None, "Derived", f"Tokenomics {TKV} IF_PriceRef_Luna", "", "0.0000")
inp("fx", f"日圓兌美元（{FXC['date']} 收盤）", "日圓/US$", 140, FXC["rate"], 170, "Verified", f"software_ai/data/px/{PXF} 代號 FX_USDJPY（Yahoo Finance 日線收盤）；低／高 140／170 為敏感度區間（Assumed）", "僅換算推論成本；v0.2.3 為 Assumed 155", "0.00")
inp("ai_inter", "Agent i 每使用者每月互動次數", "次", 15, 30, 60, "Assumed", "無公司揭露", "", "0")
inp("ai_share", "FY2032 LINE／Yahoo! 自家搜尋由 AI 回答的比例", "%", 0.1, 0.35, 0.6, "Assumed", "公司未揭露；Agent i 併入 Yahoo! 搜尋框", "", "0%")

sec("F. 損益與現金流")
inp("ttm_oi", "最近四季營業利益（FY2025 Q3＋Q4＋FY2026 Q1＋Q2，IFRS）", "十億日圓", None, 325.658, None, "Derived", "FY2025 341.322 ＋ H1 FY2026 198.862 − H1 FY2025 214.526（T2Q26 p.11、T25 p.17）", "H1 FY2025 含 FY2025 一次性利益 61.4 十億日圓，TTM 已不含")
inp("ttm_rev", "最近四季營收", "十億日圓", None, 2158.667, None, "Derived", "FY2025 2,036.366 ＋ H1 FY2026 1,117.668 − H1 FY2025 995.367", "")
inp("ttm_cogs", "最近四季營業成本", "十億日圓", None, 564.099, None, "Derived", "FY2025 530.095 ＋ 305.372 − 271.368（T2Q26 p.11）", "")
inp("h1_oi", "H1 FY2026 營業利益（2026-04～09，IFRS）", "十億日圓", None, 198.862, None, "Verified", T2Q + " p.11", "v0.4 起進入 FY2026 營業利益率推算")
inp("h1_rev", "H1 FY2026 營收", "十億日圓", None, 1117.668, None, "Verified", T2Q + " p.11", "同上")
inp("h1p_oi", "H1 FY2025 營業利益（扣一次性利益）", "十億日圓", None, "=214.526-61.445", None, "Derived", T2Q + " p.11：214.526 減一次性利益 61.445", "")
inp("h1p_rev", "H1 FY2025 營收", "十億日圓", None, 995.367, None, "Verified", T2Q + " p.11", "")
inp("h2p_oi", "H2 FY2025 營業利益", "十億日圓", None, "=341.322-214.526", None, "Derived", "FY2025 決算短信 p.17 減 H1 FY2025", "")
inp("h2p_rev", "H2 FY2025 營收", "十億日圓", None, "=2036.366-995.367", None, "Derived", "同上", "")
inp("rev_gd", "FY2026 營收指引", "十億日圓", None, 2330.0, None, "Interested-party", "FY2026 Q2 簡報 slide 7（2026-11-05 上修）", "只用來決定上下半年權重")
inp("opm26", "營業利益率（無 AI 營收基礎）：FY2026（上半年實績＋下半年＝去年下半年加上半年的同期改善）", "%", 0.151, "=(@@h1_oi@@+(@@rev_gd@@-@@h1_rev@@)*(@@h2p_oi@@/@@h2p_rev@@+@@h1_oi@@/@@h1_rev@@-@@h1p_oi@@/@@h1p_rev@@))/@@rev_gd@@", 0.173, "Derived", "上半年營業利益率 17.8%，較去年同期扣一次性的 15.4% 改善 2.4 個百分點；去年下半年 12.2%，假設下半年有相同改善", "低＝v0.3.1 的最近四季持平（15.1%）；高＝由公司調整後 EBITDA 指引換算（Interested-party）。最近四季持平會漏掉已經發生的上半年同期改善", "0.0%")
inp("opm32", "營業利益率（無 AI 營收基礎）：FY2032（基準＝持平於 FY2026）", "%", 0.13, "=@@opm26@@", 0.19, "Derived", "持平於 FY2026：營業費用率 FY2023 至最近四季在 56% 到 60% 之間來回，無單調規模經濟證據，不再延伸改善；低／高只放 Sens", "", "0.0%")
inp("m_inc", "AI 增量營收的流入營業利益比（邊際）", "%", 0.50, 0.75, 0.90, "Assumed", "廣告增量邊際利益高；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（損失營收）的流出營業利益比（邊際）", "%", 0.70, 0.85, 0.95, "Assumed", "損失的搜尋廣告固定成本不減；無揭露", "", "0%")
inp("cogs_pct", "營業成本占營收（不含推論成本；基準＝最近四季）", "%", 0.24, "=@@ttm_cogs@@/@@ttm_rev@@", 0.28, "Derived", "最近四季營業成本 ÷ 營收；基準持平（G2 第 3 條）", "", "0.0%")
inp("nonop", "營業外淨額（稅前利益 − 營業利益，每年）", "十億日圓", -50, -40, -25, "Derived", "FY2024 −40.2、FY2025 −47.1（含減損 19.6、出售益 10.8）", "", "0.0")
inp("tax", "稅率", "%", 0.25, 0.28, 0.31, "Assumed", "FY2023 23.4%、FY2024 26.4%、FY2025 3.8%（一次性）；法定約 30%", "", "0%")
inp("nci_sh", "非控制權益占稅後淨利比例", "%", 0.22, 0.30, 0.36, "Derived", "FY2023 18.6%、FY2024 24.2%、FY2025 31.6%（PayPay 少數股權）", "", "0%")
inp("da_pct", "折舊攤銷占營收", "%", 0.07, 0.087, 0.10, "Derived", "FY2025 176.4／2,036.4＝8.7%", "", "0.0%")
inp("cx_pct", "資本支出占營收（含使用權資產取得）", "%", 0.07, 0.087, 0.10, "Derived", "FY2025 177.6（P&E／無形 125.9＋使用權 51.7）／2,036.4＝8.7%（簡報 FY2025 Q4 附錄 p.10）", "", "0.0%")
inp("wc_k", "營運資金增加占營收增量", "%", 0.0, 0.05, 0.10, "Assumed", "G3 第 2 條：正值＝營運資金增加（現金流出），FCFF 以減項計入；LY 非訂閱制，歷史「營運資金增加 ÷ 營收增量」未取得（資產負債表含金融事業，未逐年拆）；PayPay 銀行資產負債不在 FCFF", "", "0%")
inp("sbc_pct", "股票薪酬占營收（只用於 SBC 加回對照 DCF；不進目標價）", "%", 0.0003, 0.0005, 0.002, "Assumed", "LY 不揭露股票薪酬費用；以權益變動表「股份基礎給付交易」代理：9M FY2025 1.683、H1 FY2026 0.590 十億日圓，年化約 1.2 十億日圓 ÷ FY2026E 營收約 0.05%", "代理值，非費用；金額極小，加回對估值影響小", "0.00%")
inp("dps_tgt", "12 個月持有期股利（日圓／股）＝FY2026 年度股利（2027 年 6 月支付）", "日圓", 7.3, 12.0, None, "Interested-party", T2Q + " p.1（公司指引，2026-11-05 上修）", "持有期為現價日起 12 個月，涵蓋的是 2027 年 6 月支付的這一次；低＝v0.3.1 採用的 FY2025 股利 7.3（2026 年 6 月已付完，不在持有期內）", "0.0")
inp("dps0", "每股股利 FY2026（日圓；只用於收支關卡）", "日圓", None, 12.0, None, "Interested-party", T2Q + " p.1（公司指引）", "來源誘因：管理層指引")
inp("dps_g", "每股股利年增（FY2027 起）", "%", 0.0, 0.05, 0.10, "Assumed", "公司股利政策改為與獲利連動（FY2025 Q4 簡報 slide 31-33）", "", "0%")

sec("G. 折現率與估值規則")
inp("rf", f"無風險利率（日本 10 年期國債，{RFDATE.isoformat()}；同批模型統一取數）", "%", None, RFC["value"], None, RFC["tag"], f"software_ai/data/market_params_{PX.DATE}.json：{RFC['source']}", RFC["note"] + "；全批統一（G14），不自行改日", "0.00%")
inp("beta_raw", "原始 β：StockAnalysis（5 年）", "倍", None, 0.62, None, "Analogy", "https://stockanalysis.com/quote/tyo/4689/statistics/（頁面價格日 2026-10-13）", "兩來源之一", "0.00")
inp("beta_raw2", "原始 β：Investing.com", "倍", None, 0.65, None, "Analogy", "https://ng.investing.com/equities/yahoo-japan-corp.?cid=44195（2026-12-24 頁面）", "兩來源之二", "0.00")
inp("beta", "β（兩來源平均後 Blume 調整＝0.67 × 平均 ＋ 0.33）", "倍", 0.70, "=0.67*AVERAGE(@@beta_raw@@,@@beta_raw2@@)+0.33", 1.1, "Derived", "由 beta_raw、beta_raw2 計算；v0.3.1 為無來源的假設 0.9", "兩來源相近但都偏低；低／高為判斷，取 0.9 以上時結論會變，見 Sens", "0.00")
inp("nci_wacc", "WACC 的資本結構是否計入非控制權益市值（0＝不計，全批共用做法；1＝計入，只作對照）", "旗標", None, 0, 1, "Derived", "本模型：nci_mv；企業價值由股東、債權人與少數股東共分，計入後債權權重降低、WACC 上升", "非控制權益的報酬率以股權成本計；只供 Sens", "0")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", "0.0%")
inp("kd_sp", "公司債對日本公債利差", "%", 0.003, 0.006, 0.015, "Assumed", "未逐檔查證公司債利率；日本投資級公司債利差量級的判斷", "", "0.0%")
inp("kd", "稅前負債成本＝無風險利率＋利差", "%", None, "=@@rf@@+@@kd_sp@@", None, "Derived", "上列兩項相加；v0.3.1 的 1.8% 低於同日的日本 10 年公債殖利率，不合理", "", "0.00%")
inp("g_tv", "永續成長率", "%", 0.01, 0.02, 0.03, "Assumed", "標準規格預設 3%；日本名目成長與 JGB 10 年 " + f"{RFC['value']:.2%}" + " 下改用 2%（偏離標準，見 README）", "", "0.0%")
EBQ = {g_: tuple(round(_q([x[7] for x in PEERS if x[0] == g_], q_), 2) for q_ in (0.25, 0.75)) for g_ in PSNAMES}   # 對照列倍數區間＝同業第 1／第 3 四分位
RB_ = lambda g_: f"software_ai/data/relmult_hist/out/lycorp.json groups.{g_}（方法 {RM_METHOD}；base_source：{RMSEG[g_]['base_source']}；有效點 P/S {RMSEG[g_]['valid_points']['ps']}、PSG {RMSEG[g_]['valid_points']['psg']}）"
inp("rel_media", "Media 相對倍數 rel_mult＝P/S 與 PSG 歷史相對讀數的幾何平均", "倍", RMSEG["Media"]["sens"]["low"], REL_CLIP["Media"], RMSEG["Media"]["sens"]["high"], "Derived", RB_("Media"), "低／高＝JSON sens.low／sens.high；ps_only、psg_only 見 Sens 組合案例。G6：套用於 P/S 主腿（同口徑），不再套 EV／EBITDA", "0.000")
inp("rel_com", "Commerce 相對倍數 rel_mult（P/S、PSG 幾何平均）", "倍", RMSEG["Commerce"]["sens"]["low"], REL_CLIP["Commerce"], RMSEG["Commerce"]["sens"]["high"], "Derived", RB_("Commerce"), "同上", "0.000")
inp("rel_str", "Strategic 相對倍數 rel_mult（P/S、PSG 幾何平均）", "倍", RMSEG["Strategic"]["sens"]["low"], REL_CLIP["Strategic"], RMSEG["Strategic"]["sens"]["high"], "Derived", RB_("Strategic"), "兩讀數分歧大於 30%（P/S 與 PSG 差一倍以上），原因見 README：本公司 TTM 營收成長高於 Strategic 同業，PSG 讀數隨成長比放大", "0.000")
inp("psm_media", f"Media 同業中位 P/S（{PS_ASOF.isoformat()} 現價；Comparable 主腿）", "倍", PSQ["Media"][0], "=Peers!$C$44", PSQ["Media"][2], "Analogy", f"software_ai/data/relmult_hist/out/{PPF}（{PS_ASOF.isoformat()} 現價 P/S；非該日者逐家標逾期，見 Peers 頁；股數與 TTM 營收見 data/px/peer_fundamentals_{PX.DATE}.csv）；低／高＝同業第 1／第 3 四分位", "P/S＝市值÷TTM 營收", "0.00")
inp("psm_com", f"Commerce 同業中位 P/S（{PS_ASOF.isoformat()} 現價）", "倍", PSQ["Commerce"][0], "=Peers!$C$45", PSQ["Commerce"][2], "Analogy", "同上", "", "0.00")
inp("psm_str", f"Strategic 同業中位 P/S（{PS_ASOF.isoformat()} 現價）", "倍", PSQ["Strategic"][0], "=Peers!$C$46", PSQ["Strategic"][2], "Analogy", "同上", "同業只有 3 家", "0.00")
inp("ps_nci_flag", "P/S 主腿的非控制權益（0＝不扣；1＝v0.3.1 扣帳面一次，只作對照）", "旗標", None, 0, 1, "Derived", "software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 2 條：市值型 P/S 乘合併營收得到的已是母公司股東的市值", "兩種扣法的目標價與評等並列於 Val 頁末", "0")
inp("ttm_shift", "目標時點 TTM 營收的年度對應（0＝依 G8：目標時點 TTM＝FY2026E 與 FY2027E 依日數加權；1＝v0.2.3 的口徑：錯移一年，用 FY2027E 與 FY2028E；只作 Sens 對照）", "旗標", None, 0, None, "Derived", "G8 第 2 條；目標時點 2027-12-02 的 TTM 涵蓋 2026-12-02 至 2027-12-02，落在 FY2026（至 2027-03-31）與 FY2027", "對照案「TTM 營收用 v0.2.3 錯移口徑」在 Sens 聯動案例", "0")
inp("m_media", "對照列：Media EV／TTM EBITDA 倍數（同業原始中位數，rel_mult＝1.00；不進加權）", "倍", EBQ["Media"][0], "=Peers!$H$17", EBQ["Media"][1], "Analogy", "Peers 頁 4 家；G6：盈餘型倍數只作對照", "", "0.0")
inp("m_com", "對照列：Commerce EV／TTM EBITDA 倍數（同業原始中位數；不進加權）", "倍", EBQ["Commerce"][0], "=Peers!$H$18", EBQ["Commerce"][1], "Analogy", "Peers 頁 4 家；ASKUL 因 TTM EBITDA 為負排除", "", "0.0")
inp("m_str", "對照列：Strategic EV／TTM EBITDA 倍數（同業原始中位數；不進加權）", "倍", EBQ["Strategic"][0], "=Peers!$H$19", EBQ["Strategic"][1], "Analogy", "Peers 頁 3 家", "", "0.0")
inp("em_media", "分部調整後 EBITDA 率：Media（FY2025）", "%", None, 0.382, None, "Interested-party", "簡報 FY2025 Q4 slide 8：280.6／735.1", "公司 non-IFRS；來源誘因：管理層自訂口徑", "0.0%")
inp("em_com", "分部調整後 EBITDA 率：Commerce（FY2025）", "%", None, 0.152, None, "Interested-party", "129.9／857.6", "同上", "0.0%")
inp("em_str", "分部調整後 EBITDA 率：Strategic（FY2025）", "%", None, 0.211, None, "Interested-party", "93.9／445.7", "同上", "0.0%")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋分部加總 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（日圓）", "日圓", None, 583, None, "Interested-party", "https://kabuyoho.jp/sp/reportTarget?bcode=4689（10 家，2026-09-08，已過期：早於 Q2 上修）", "來源誘因：賣方預估", "0")

inp("ly_ebitda", "本公司 TTM EBITDA（資料商口徑＝營業利益＋折舊攤銷，與同業倍數同源）", "十億日圓", 440.0, 485.95, 530.0, "Analogy", "stockanalysis.com/quote/tyo/4689/statistics（TTM EBITDA 485.95，資料日見下列 ly_eb_date）", "非公司調整後 EBITDA；僅用於現行倍數對照")
inp("ly_eb_date", "本公司 TTM EBITDA 資料日", "日期", None, datetime.date(2026, 10, 13), None, "Analogy", "同上（頁面顯示價格日 2026-10-13）")

# 敏感度分組（HTML 驅動頁用）
NAMES_SCN = {"div_A", "div_B", "div_C", "lift_A", "lift_B", "lift_C", "aim_A", "aim_B", "aim_C", "agp_A", "agp_B", "agp_C", "tpw_A", "tpw_B", "tpw_C"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未做先驗。", BOLD)
put(IN, "A2", "事實來源：data/facts_lycorp.csv、data/research_lycorp.md；推論成本只讀 data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6）。金額十億日圓，EPS 與股價日圓。FY＝4 月制，FY2026＝2026-04～2027-03。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        put(IN, f"A{r}", row[1], BOLD)
        r += 1
        continue
    key, label, unit, lo, base, hi, tag, src, note, *fm = row
    fmt = fm[0] if fm else None
    INR[key] = r
    put(IN, f"A{r}", key)
    put(IN, f"B{r}", label)
    put(IN, f"C{r}", unit)
    if key in OVR:
        base = OVR[key]
    for col, v in (("D", lo), ("E", base), ("F", hi)):
        if v is None: continue
        c = put(IN, f"{col}{r}", v, BLUE if col == "E" and not (isinstance(v, str) and v.startswith("=")) else None, YEL if tag == "Assumed" and col == "E" else None)
        if isinstance(v, (datetime.date,)): c.number_format = "yyyy-mm-dd"
        elif fmt: c.number_format = fmt
    if key == "tp_date":
        IN[f"E{r}"].value = f"=EDATE(E{INR['px_date']},12)"
        IN[f"E{r}"].number_format = "yyyy-mm-dd"
    put(IN, f"G{r}", tag)
    put(IN, f"H{r}", src)
    put(IN, f"I{r}", note)
    r += 1
IN_LAST = r - 1
for _rw in range(4, IN_LAST + 1):
    for _col in "DEF":
        _v = IN[f"{_col}{_rw}"].value
        if isinstance(_v, str) and "@@" in _v:
            IN[f"{_col}{_rw}"].value = re.sub(r"@@(\w+)@@", lambda m_: f"E{INR[m_.group(1)]}", _v)
r += 1
put(IN, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", BOLD)
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]):
    put(IN, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SCN_ROWS = {}
for k, lab, unit, kA, kB, kC in (("scn_div", "FY2032 搜尋查詢分流到聊天介面占比", "%", "div_A", "div_B", "div_C"),
                                 ("scn_lift", "FY2032 AI 轉換率提升帶動的每次點擊價格提升", "%", "lift_A", "lift_B", "lift_C"),
                                 ("scn_aim", "FY2032 官方帳號 AI Mode 帶動帳號廣告增量", "%", "aim_A", "aim_B", "aim_C"),
                                 ("scn_agp", "FY2032 Agent i 付費占使用者比例", "%", "agp_A", "agp_B", "agp_C"),
                                 ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k)
    put(IN, f"B{r}", lab)
    put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, "0%")
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在此四個 AI 驅動分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14
IN.column_dimensions["B"].width = 58
IN.column_dimensions["H"].width = 60
IN.column_dimensions["I"].width = 50


def I(key, absolute=True):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：事實總帳（歷史數字；PL 實績欄引用）
# =====================================================================================
Q = S["Q"]
QR = {}
put(Q, "A1", "Q — 歷史事實（決算短信、簡報；逐列來源。十億日圓＝百萬日圓 ÷ 1000；FY2021–FY2022 另見 data/facts_lycorp.csv）", BOLD)
put(Q, "A2", "分部口徑：FY2023 取 FY2024 決算短信重編口徑、FY2024 取 FY2025 決算短信重編口徑，FY2023 與 FY2024 間 Media／Commerce 因 2025-04／10 重編不完全可比（見研究包）。", None)
for j, h in enumerate(["鍵", "指標", "單位", "FY2023A", "FY2024A", "FY2025A", "標記", "來源", "來源誘因"]):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
FACTS = [
    ("seg_media", "Media 營收", [702.145, 732.180, 735.197], "Verified", "決算短信 FY2024 Note 3（FY2023）、FY2025 p.32（FY2024、FY2025）"),
    ("seg_com", "Commerce 營收", [827.085, 848.485, 857.622], "Verified", "同上"),
    ("seg_str", "Strategic 營收", [289.989, 341.201, 445.772], "Verified", "同上"),
    ("seg_oth", "Other 營收", [8.052, 7.828, 9.861], "Verified", "同上"),
    ("seg_adj", "Adjustments（分部間消除）", [-12.609, -12.216, -12.086], "Verified", "同上"),
    ("rev", "合併營收", [1814.663, 1917.478, 2036.366], "Verified", "決算短信 FY2024 p.17、FY2025 p.17"),
    ("cogs", "營業成本", [520.449, 529.522, 530.095], "Verified", "決算短信 FY2024 p.17、FY2025 p.17"),
    ("oi", "營業利益（IFRS）", [208.191, 315.033, 341.322], "Verified", "同上"),
    ("pbt", "稅前利益", [181.621, 274.882, 294.231], "Verified", "決算短信 FY2023 p.17、FY2025 p.17"),
    ("ptot", "當期利益（含非控制權益）", [139.073, 202.403, 283.090], "Verified", "同上"),
    ("nio", "歸屬母公司淨利", [113.199, 153.465, 193.692], "Verified", "同上"),
    ("eps", "基本 EPS（日圓）", [15.10, 21.00, 27.97], "Verified", "同上"),
    ("da", "折舊攤銷", [None, 159.874, 176.445], "Verified", "決算短信 FY2025 p.21（FY2023 未取）"),
    ("srch", "搜尋廣告（Media）", [None, None, 179.0], "Interested-party", "簡報 FY2025 Q4 slide 9-10；公司分類，十億日圓一位小數"),
    ("acct", "帳號廣告（Media）", [None, None, 145.7], "Interested-party", "同上"),
    ("disp", "展示廣告（Media）", [None, None, 254.2], "Interested-party", "同上"),
    ("moth", "其他（Media，含用戶付費）", [None, None, 156.2], "Interested-party", "同上"),
    ("adrev", "廣告營收合併合計（Media＋Commerce 廣告）", [606.4, 638.0, 657.6], "Interested-party", "簡報 FY2025 Q4 附錄 p.15"),
    ("emp", "員工數（合併，期末，人）", [28196, 27003, 29863], "Verified", "有價證券報告書（第二來源整理頁 the-shashi.com）；FY2023 欄為 2024-03 值"),
]
r = 4
for key, lab, vals, tag, src in FACTS:
    QR[key] = r
    put(Q, f"A{r}", key); put(Q, f"B{r}", lab); put(Q, f"C{r}", "人" if key == "emp" else ("日圓" if key == "eps" else "十億日圓"))
    for j, v in enumerate(vals):
        if v is not None:
            put(Q, f"{L(4+j)}{r}", v, BLUE)
    put(Q, f"G{r}", tag); put(Q, f"H{r}", src + "（全文逐列見 data/facts_lycorp.csv）")
    if tag == "Interested-party":
        put(Q, f"I{r}", "公司自訂分類與非 IFRS 揭露；來源誘因：管理層對市場說明口徑")
    r += 1
Q.column_dimensions["B"].width = 44; Q.column_dimensions["H"].width = 80


def QQ(key, i):  # i: 0,1,2 -> D,E,F
    return f"Q!${L(4+i)}${QR[key]}"


# =====================================================================================
# PL 頁：三情境分部營收與損益；標準損益表（情境 B）
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（十億日圓；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（原型 A，按廣告計價）：搜尋廣告＝基礎 ×（1 − 分流）×（1 + 價格提升）；AI 淨效果＝營收增量 − 營收侵蝕 − 推論成本。變數名稱與 unit_economics 對齊，該模型 v0.1 完成前在 In 頁自建（v0.2 改讀）。", None)
HR = 4
put(PL, f"A{HR}", "項目", BOLD, HDR); put(PL, f"B{HR}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HR}", y, BOLD, HDR)
TR = 5
put(PL, f"A{TR}", "年度序號 t（FY2025＝0）"); put(PL, f"B{TR}", "序號")
RR = 6
put(PL, f"A{RR}", "AI 效果爬升比例 t／7（FY2032＝1）"); put(PL, f"B{RR}", "比例")
SR = 7
put(PL, f"A{SR}", "線性收斂比例（FY2026＝0，FY2032＝1）"); put(PL, f"B{SR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 2)
    put(PL, f"{CL[j]}{RR}", f"=MAX(0,{CL[j]}{TR})/7", None, None, "0.000")
    put(PL, f"{CL[j]}{SR}", f"=MAX(0,{CL[j]}{TR}-1)/6", None, None, "0.000")


def path(a, b, col):  # 線性收斂值：FY2026=a，FY2032=b
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${SR})"


PR = {}  # scenario -> dict of rows
BLOCK_ROWS = ["s_base", "s_ero", "s_inc", "srch", "a_base", "a_inc", "acct", "disp", "moth", "ag_sub", "ag_ad", "media", "com", "str", "oth", "adj", "rev",
              "chk_media", "chk_seg", "rev_noai", "ai_inc", "ai_ero", "q_bn", "ai_q", "inf_ag", "inf_s", "inf", "ai_net", "ai_oi", "opm0", "oi", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "nci", "nio", "eps", "om", "ag_users"]
LABEL = {
    "s_base": ("搜尋廣告基礎營收（無 AI 影響）", "十億日圓"), "s_ero": ("AI 侵蝕：查詢分流到聊天介面的搜尋廣告損失", "十億日圓"),
    "s_inc": ("AI 增量：轉換率提升（反映於每次點擊價格）", "十億日圓"), "srch": ("搜尋廣告", "十億日圓"),
    "a_base": ("帳號廣告基礎營收", "十億日圓"), "a_inc": ("AI 增量：官方帳號 AI Mode", "十億日圓"), "acct": ("帳號廣告（LINE 官方帳號等）", "十億日圓"),
    "disp": ("展示廣告", "十億日圓"), "moth": ("其他（含用戶付費）", "十億日圓"),
    "ag_sub": ("AI 增量：Agent i 付費訂閱營收", "十億日圓"), "ag_ad": ("AI 增量：Agent i 廣告營收", "十億日圓"),
    "media": ("Media", "十億日圓"), "com": ("Commerce", "十億日圓"), "str": ("Strategic", "十億日圓"), "oth": ("Other", "十億日圓"), "adj": ("Adjustments", "十億日圓"),
    "rev": ("合併營收", "十億日圓"),
    "chk_media": ("檢查：Media 子線合計 − Media", "十億日圓"), "chk_seg": ("檢查：分部合計 − 合併營收", "十億日圓"),
    "rev_noai": ("無 AI 影響的合併營收", "十億日圓"), "ai_inc": ("AI 營收增量合計", "十億日圓"), "ai_ero": ("AI 營收侵蝕合計（負值）", "十億日圓"),
    "q_bn": ("自家搜尋查詢量（分流後）", "十億次"), "ai_q": ("其中由 AI 回答的查詢量", "十億次"),
    "inf_ag": ("推論成本：Agent i", "十億日圓"), "inf_s": ("推論成本：搜尋 AI 回答", "十億日圓"), "inf": ("推論成本合計（向模型商購買）", "十億日圓"),
    "ai_net": ("AI 淨效果（營收：增量 − 侵蝕 − 推論成本）", "十億日圓"), "ai_oi": ("AI 淨效果（營業利益：增量×邊際 − 侵蝕×邊際 − 推論成本）", "十億日圓"),
    "opm0": ("營業利益率（無 AI 營收基礎）", "%"), "oi": ("營業利益", "十億日圓"), "cogs": ("營業成本（含推論成本）", "十億日圓"), "gp": ("毛利", "十億日圓"),
    "opx": ("營業費用（殘差＝毛利 − 營業利益）", "十億日圓"), "nonop": ("營業外淨額", "十億日圓"), "pbt": ("稅前利益", "十億日圓"), "tax": ("所得稅", "十億日圓"),
    "ni": ("稅後淨利（含非控制權益）", "十億日圓"), "nci": ("非控制權益", "十億日圓"), "nio": ("歸屬母公司淨利", "十億日圓"), "eps": ("EPS（完全稀釋，日圓）", "日圓"),
    "om": ("營業利益率", "%"), "ag_users": ("Agent i 使用者", "百萬人"),
}
PCT = {"opm0", "om"}
row = 9
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}（{'樂觀' if s=='A' else '基準' if s=='B' else '保守'}）", BOLD, HDR)
    row += 1
    rows = {}
    for k in BLOCK_ROWS:
        rows[k] = row
        put(PL, f"A{row}", LABEL[k][0]); put(PL, f"B{row}", LABEL[k][1])
        row += 1
    PR[s] = rows
    row += 1
STD0 = row

scn = lambda s, key: f"In!$E${INR[key + '_' + s]}"  # div_A 等
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]
        p = CL[j - 1] if j > 0 else None
        act = j < 3
        f = {}
        if act:
            qi = j  # Q 頁欄 D/E/F
            f["media"] = f"={QQ('seg_media', qi)}"
            f["com"] = f"={QQ('seg_com', qi)}"
            f["str"] = f"={QQ('seg_str', qi)}"
            f["oth"] = f"={QQ('seg_oth', qi)}"
            f["adj"] = f"={QQ('seg_adj', qi)}"
            f["rev"] = f"={QQ('rev', qi)}"
            if j == 2:
                f["srch"] = f"={QQ('srch', 2)}"; f["acct"] = f"={QQ('acct', 2)}"; f["disp"] = f"={QQ('disp', 2)}"; f["moth"] = f"={QQ('moth', 2)}"
                f["s_base"] = f"={c}{R['srch']}"; f["a_base"] = f"={c}{R['acct']}"
                f["chk_media"] = f"=IF({c}{R['srch']}=\"\",0,{c}{R['srch']}+{c}{R['acct']}+{c}{R['disp']}+{c}{R['moth']}-{c}{R['media']})"
                f["ag_users"] = 0
                f["q_bn"] = f"={I('q0')}"
            else:
                f["chk_media"] = 0
            f["chk_seg"] = f"={c}{R['media']}+{c}{R['com']}+{c}{R['str']}+{c}{R['oth']}+{c}{R['adj']}-{c}{R['rev']}"
            f["cogs"] = f"={QQ('cogs', qi)}"
            f["oi"] = f"={QQ('oi', qi)}"
            f["pbt"] = f"={QQ('pbt', qi)}"
            f["ni"] = f"={QQ('ptot', qi)}"
            f["tax"] = f"={c}{R['pbt']}-{c}{R['ni']}"
            f["nio"] = f"={QQ('nio', qi)}"
            f["nci"] = f"={c}{R['ni']}-{c}{R['nio']}"
            f["eps"] = f"={QQ('eps', qi)}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"
            f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["nonop"] = f"={c}{R['pbt']}-{c}{R['oi']}"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        else:
            t = f"{c}${TR}"
            rr_ = f"{c}${RR}"
            f["s_base"] = f"={p}{R['s_base']}*(1+{path('qg26','qg32',c)})" if j > 3 else f"={p}{R['s_base']}*(1+{I('qg26')})"
            f["s_ero"] = f"=-{c}{R['s_base']}*{scn(s,'div')}*{rr_}"
            f["s_inc"] = f"={c}{R['s_base']}*(1-{scn(s,'div')}*{rr_})*{scn(s,'lift')}*{rr_}"
            f["srch"] = f"={c}{R['s_base']}+{c}{R['s_ero']}+{c}{R['s_inc']}"
            f["a_base"] = f"={p}{R['a_base']}*(1+{path('ag26','ag32',c)})" if j > 3 else f"={p}{R['a_base']}*(1+{I('ag26')})"
            f["a_inc"] = f"={c}{R['a_base']}*{scn(s,'aim')}*{rr_}"
            f["acct"] = f"={c}{R['a_base']}+{c}{R['a_inc']}"
            f["disp"] = f"={p}{R['disp']}*(1+{path('dg26','dg32',c)})" if j > 3 else f"={p}{R['disp']}*(1+{I('dg26')})"
            f["moth"] = f"={p}{R['moth']}*(1+{path('og26','og32',c)})" if j > 3 else f"={p}{R['moth']}*(1+{I('og26')})"
            f["ag_users"] = f"={I('ag_u0')}*(1+{I('ag_ug')})^MAX(0,{t}-1)"
            f["ag_sub"] = f"={c}{R['ag_users']}*{scn(s,'agp')}*{rr_}*{I('ag_price')}*12/1000"
            f["ag_ad"] = f"={c}{R['ag_users']}*{I('ag_adarpu')}*{rr_}/1000"
            f["media"] = f"={c}{R['srch']}+{c}{R['acct']}+{c}{R['disp']}+{c}{R['moth']}+{c}{R['ag_sub']}+{c}{R['ag_ad']}"
            f["com"] = f"={p}{R['com']}*(1+{path('cg26','cg32',c)})" if j > 3 else f"={p}{R['com']}*(1+{I('cg26')})"
            f["str"] = f"={p}{R['str']}*(1+{path('sg26','sg32',c)})" if j > 3 else f"={p}{R['str']}*(1+{I('sg26')})"
            f["oth"] = f"={I('oth0')}"
            f["adj"] = f"={I('adj0')}"
            f["ai_inc"] = f"={c}{R['s_inc']}+{c}{R['a_inc']}+{c}{R['ag_sub']}+{c}{R['ag_ad']}"
            f["ai_ero"] = f"={c}{R['s_ero']}"
            f["rev_noai"] = f"={c}{R['s_base']}+{c}{R['a_base']}+{c}{R['disp']}+{c}{R['moth']}+{c}{R['com']}+{c}{R['str']}+{c}{R['oth']}+{c}{R['adj']}"
            f["rev"] = f"={c}{R['rev_noai']}+{c}{R['ai_inc']}+{c}{R['ai_ero']}"
            f["chk_media"] = f"={c}{R['srch']}+{c}{R['acct']}+{c}{R['disp']}+{c}{R['moth']}+{c}{R['ag_sub']}+{c}{R['ag_ad']}-{c}{R['media']}"
            f["chk_seg"] = f"={c}{R['media']}+{c}{R['com']}+{c}{R['str']}+{c}{R['oth']}+{c}{R['adj']}-{c}{R['rev']}"
            f["q_bn"] = f"={I('q0')}*({c}{R['s_base']}/${CL[2]}{R['s_base']})*(1-{scn(s,'div')}*{rr_})"
            f["ai_q"] = f"={c}{R['q_bn']}*{I('ai_share')}*{rr_}"
            tokq = f"{I('tok_chat')}*{I('tok_mult')}"
            f["inf_ag"] = f"={c}{R['ag_users']}*{I('ai_inter')}*12*{tokq}*{I('ptok_eff')}*{I('fx')}/1000000000"
            f["inf_s"] = f"={c}{R['ai_q']}*{tokq}*{I('ptok_eff')}*{I('fx')}/1000000"
            f["inf"] = f"={c}{R['inf_ag']}+{c}{R['inf_s']}"
            f["ai_net"] = f"={c}{R['ai_inc']}+{c}{R['ai_ero']}-{c}{R['inf']}"
            f["ai_oi"] = f"={c}{R['ai_inc']}*{I('m_inc')}+{c}{R['ai_ero']}*{I('m_lost')}-{c}{R['inf']}"
            f["opm0"] = f"={path('opm26','opm32',c)}"
            f["oi"] = f"={c}{R['rev_noai']}*{c}{R['opm0']}+{c}{R['ai_oi']}"
            f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['inf']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"
            f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["nonop"] = f"={I('nonop')}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
            f["tax"] = f"={c}{R['pbt']}*{I('tax')}"
            f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["nci"] = f"={c}{R['ni']}*{I('nci_sh')}"
            f["nio"] = f"={c}{R['ni']}-{c}{R['nci']}"
            f["eps"] = f"={c}{R['nio']}*1000/({I('sh_dil')})"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.00" if k in ("eps",) else "#,##0.0")

# 標準損益表（情境 B；GAAP＝IFRS）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；IFRS 合併，十億日圓，EPS 日圓）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [
    ("rev", "營收", "十億日圓", lambda c, j: f"={c}{RB['rev']}"),
    ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
    ("cogs", "營業成本（COGS）", "十億日圓", lambda c, j: f"={c}{RB['cogs']}"),
    ("gp", "毛利", "十億日圓", lambda c, j: f"={c}{RB['gp']}"),
    ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
    ("opx", "營業費用", "十億日圓", lambda c, j: f"={c}{RB['opx']}"),
    ("oi", "營業利益", "十億日圓", lambda c, j: f"={c}{RB['oi']}"),
    ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
    ("oth", "其他收入（淨額）", "十億日圓", lambda c, j: f"={c}{RB['nonop']}"),
    ("pti", "稅前利益", "十億日圓", lambda c, j: f"={c}{RB['pbt']}"),
    ("tax", "所得稅", "十億日圓", lambda c, j: f"={c}{RB['tax']}"),
    ("ni", "稅後淨利（含非控制權益）", "十億日圓", lambda c, j: f"={c}{RB['ni']}"),
    ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
    ("eps", "EPS（完全稀釋；歸屬母公司，日圓）", "日圓", lambda c, j: f"={c}{RB['eps']}"),
]
for k, lab, unit, fn in std_def:
    IX[k] = row
    row += 1
for k, lab, unit, fn in std_def:
    rr_ = IX[k]
    put(PL, f"A{rr_}", lab); put(PL, f"B{rr_}", unit)
    for j in range(10):
        c = CL[j]
        v = fn(c, j)
        if v is None: continue
        v = v.format(**IX)
        cell = put(PL, f"{c}{rr_}", v)
        cell.number_format = "0.0%" if unit == "%" else ("0.00" if k == "eps" else "#,##0.0")
put(PL, f"A{row}", "比率（表尾）", BOLD)
row += 1
RAT = row
RID = {}
for k, lab in (("r_rev", "營收年增率"), ("r_gm", "毛利率"), ("r_opm", "營業利益率"), ("r_nm", "淨利率"), ("r_niy", "淨利年增率")):
    RID[k] = row
    put(PL, f"A{row}", lab); put(PL, f"B{row}", "%")
    for j in range(10):
        c = CL[j]
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": f"={c}{IX['gm']}", "r_opm": f"={c}{IX['opm']}", "r_nm": f"={c}{IX['nm']}",
             "r_niy": (f"={c}{IX['ni']}/{CL[j-1]}{IX['ni']}-1" if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：IFRS（公司法定口徑；公司另揭露非 IFRS 的調整後 EBITDA／EPS，見 Recon）。預測期營業成本＝營業成本率 × 營收＋推論成本；營業費用為殘差（營業利益由「無 AI 營收 × 營業利益率＋AI 淨效果」決定），營業利益以下取自上方情境 B 區塊。FY2023A 毛利與營業費用口徑取自 FY2024 決算短信（FY2023 SG&A 在兩份決算短信略有不同：1,091,094 與 1,095,832 百萬日圓，本表以營業成本與營業利益導出，不直接引用 SG&A）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，單位十億日圓，FY2021–FY2023 來源四捨五入 ±0.002）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：Media 子線合計 − Media（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_media']})" for c in CL) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 62

# =====================================================================================
# DCF 頁：每情境 FCFF
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬不加回；LY 不揭露 SBC 費用）", BOLD)
put(DC, "A2", "金額十億日圓。期中折現；FY2026 只計評價日之後的剩餘期間（stub）。WACC 與稅率見 Val 頁。PayPay 銀行之存款、放款不在 FCFF（營運資金僅以營收增量比率估計）。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2026＝評價日至 3/31 的比例）")
put(DC, "A6", "折現期間（年，期中）")
put(DC, "A7", "折現因子（WACC）")
for j in range(3, 10):
    c = CL[j]
    if j == 3:
        put(DC, f"{c}5", f"=MAX(0,({I('fye')}-{I('val_date')}))/365", None, None, "0.000")
        put(DC, f"{c}6", f"={c}5/2", None, None, "0.000")
    else:
        put(DC, f"{c}5", 1, None, None, "0.000")
        put(DC, f"{c}6", f"=${CL[3]}5+{j-4}+0.5", None, None, "0.000")
    put(DC, f"{c}7", f"=1/(1+Val!$B$WACCROW)^{c}6", None, None, "0.0000")
DR = {}
row = 9
for s in "ABC":
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR)
    row += 1
    rows = {}
    for k, lab in (("oi", "營業利益（EBIT）"), ("nopat", "NOPAT＝EBIT ×（1 − 稅率）"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"), ("pv", "FCFF 現值（含 stub 占比）"),
                   ("int", "稅後淨利息（有息負債 × 稅前負債成本 ×（1 − 稅率））"), ("div", "股利（每股股利 × 股數）"), ("gate", "現金收支：FCFF − 稅後利息 − 股利")):
        rows[k] = row
        put(DC, f"A{row}", lab)
        row += 1
    DR[s] = rows
    R = PR[s]
    for j in range(3, 10):
        c = CL[j]; p = CL[j - 1]
        put(DC, f"{c}{rows['oi']}", f"=PL!{c}{R['oi']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['rev']}*{I('da_pct')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['rev']}*{I('cx_pct')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$5*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*{I('kd')}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}*(1+{I('dps_g')})^{j-3}*{I('sh_dil')}/1000", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gate']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
row += 1
put(DC, f"A{row}", "股票薪酬加回對照（G5 第 3 條；只作對照，不進目標價）：EBIT 加回股票薪酬（營收 × sbc_pct）後重算 NOPAT 與 FCFF", BOLD, HDR)
row += 1
SBR = {}
for s_ in "ABC":
    SBR[s_] = {"f": row, "pv": row + 1}
    put(DC, f"A{row}", f"情境 {s_}：FCFF（股票薪酬加回）")
    put(DC, f"A{row + 1}", f"情境 {s_}：現值（含 stub 占比）")
    for j in range(3, 10):
        c = CL[j]
        put(DC, f"{c}{row}", f"={c}{DR[s_]['fcff']}+PL!{c}{PR[s_]['rev']}*{I('sbc_pct')}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{row + 1}", f"={c}{row}*{c}$5*{c}$7", None, None, "#,##0.0")
    row += 2
DC.column_dimensions["A"].width = 58

# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月）＝DCF（情境加權）× 權重 ＋ 分部加總（情境加權）× 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格）；Comparable 主腿為同業中位 P/S × rel_mult × 目標時點 TTM 分部營收（FY2026E 與 FY2027E 依日數加權），不再扣非控制權益；分部 EV／EBITDA 加總只作對照。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD)
r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tpeb1", "tpeb2", "tier", "valrate", "gate_chk", "gate_in", "rec"):
    VR[k] = r
    r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率（基準日與現價基準日差距見下列逾期核對）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本"), ("kdat", "稅後負債成本"),
               ("emkt", "股權市值（十億日圓）"), ("dmkt", "有息負債（十億日圓）"), ("we", "股權權重"), ("wacc", "WACC"), ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝FY2032 NOPAT ×（1 + g）"), ("tv", "永續價值＝NOPAT(FY2033)×(1 − g／RONIC)／(WACC − g)"),
               ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"), ("tvsh", "永續價值占 EV"), ("nd", "− 淨有息負債（不含金融事業）"), ("nci", "− 非控制權益（帳面 × 倍數＝市值口徑）"), ("eqm", "＋ 權益法投資（帳面）"),
               ("eqv", "股權價值"), ("shv", "每股價值（日圓，評價日）"), ("dcf12", "DCF 情境價值推到 12 個月後（× (1+ke) − 股利）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.1a 終值折現年數核對（G14 第 3 條：永續價值視為最後一個預測年度年底的價值）", BOLD); r += 1
for k, lab in (("tvyr_m", "終值折現年數（模型）＝FY2032 期中折現年數 ＋ 0.5"), ("tvyr_c", "評價日到 FY2032 年度年底（EDATE(FY2026 年底, 72)）的年數（日曆日 ÷ 365）"),
               ("tvyr_d", "差（年）：模型 − 日曆（只因 2028、2032 兩個閏日；模型用整年加 stub 的 365 日慣例，與 tools/fcff_dcf.py 同；未修改）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿（G6）：分部 P/S 加總＝Σ（同業中位 P/S × rel_mult × 目標時點 TTM 分部營收）（P/S 為股權口徑，不扣淨債務與非控制權益），÷ 基本股數", BOLD); r += 1
VR["pm_h"] = r
for j_, h_ in enumerate(["分部", "情境 A", "情境 B", "情境 C", "同業中位 P/S × rel_mult", "rel_mult"]):
    put(V, f"{L(j_+1)}{r}", h_, BOLD, HDR)
r += 1
for k_, lab_ in (("pm_media", "Media（目標時點 TTM 營收，十億日圓）"), ("pm_com", "Commerce（TTM 營收）"), ("pm_str", "Strategic（TTM 營收）"), ("pm_ev", "分部 P/S 加總（股權口徑市值）"),
                 ("pm_nd", "淨有息負債（P/S 為市值口徑，已含負債，不再扣）"), ("pm_nci", "− 非控制權益（基準不扣；對照旗標為 1 時扣帳面一次）"), ("pm_eq", "股權價值"), ("pm_ps", "每股價值（日圓，目標時點；Comparable 主腿）")):
    VR[k_] = r
    put(V, f"A{r}", lab_)
    r += 1
r += 1
put(V, f"A{r}", "0.0a 對照列：分部 EV／EBITDA 加總（目標時點 TTM 分部 EBITDA＝FY2026E 與 FY2027E 依日數加權 × 公司 FY2025 調整後 EBITDA 率 × 同業 TTM 倍數中位數；rel_mult＝1.00；不進加權目標價，G6 第 2 條）", BOLD); r += 1
VR["sh"] = r
for j, h in enumerate(["分部", "情境 A", "情境 B", "情境 C", "倍數（分母＝TTM EBITDA）", "EBITDA 率"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("s_media", "Media（EBITDA，十億日圓）"), ("s_com", "Commerce（EBITDA）"), ("s_str", "Strategic（EBITDA）"), ("s_ev", "分部加總 EV"), ("s_nd", "− 淨有息負債"), ("s_nci", "− 非控制權益"), ("s_eqm", "＋ 權益法投資（帳面）"),
               ("s_eq", "股權價值"), ("s_ps", "每股價值（日圓，目標時點）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（歸屬母公司 EPS；分母＝情境 B 模型）"),
               ("fcf_gate", "收支關卡（基準情境 B：FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，十億日圓）"), ("gate_A", "情境 A 現金收支合計（FY2026–FY2030，十億日圓）"), ("gate_C", "情境 C 現金收支合計（FY2026–FY2030，十億日圓）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
VR["ai_B"] = r
put(V, f"A{r}", "AI 淨效果（營業利益）FY2032E：A／B／C（十億日圓）")
r += 1
VR["ai_tp"] = r
put(V, f"A{r}", "AI 淨效果對 DCF 價值的影響：情境價值 − 無 AI 對照（只在 FY2032E 營業利益層，十億日圓）")
r += 2
put(V, f"A{r}", "0.4 DCF 與 Comparable 落差分解（情境 B，每股日圓；兩法皆在目標時點）", BOLD); r += 1
for k, lab in (("g_tot", "落差＝Comparable 每股 − DCF 每股"), ("g_mult", "其中：倍數（P/S 主腿加總 ÷ 基本股數 − DCF 隱含目標時點 EV ÷ 稀釋股數）"),
               ("g_lev", "其中：槓桿（P/S 主腿為股權口徑不扣淨債務，DCF 由 EV 扣；兩法扣除差；含 DCF 腿的非控制權益市值；含 DCF 腿的權益法投資）"), ("g_time", "其中：時點（兩法同在目標時點）"),
               ("g_sbc", "其中：股票薪酬（LY 不揭露；DCF 不加回，公司調整後 EBITDA 口徑未拆）"), ("g_chk", "檢查：分解合計 − 落差（應為零）"),
               ("g_evd", "DCF 隱含目標時點 EV（十億日圓）"), ("g_imp", "DCF 隱含股權價值／目標時點 TTM 分部營收合計（P/S，倍）"), ("g_sum", "P/S 主腿使用的加權 P/S（倍，含 rel_mult）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.5 本公司現行倍數與同業（第 47 條）", BOLD); r += 1
for k, lab in (("c_ev", "本公司現行 EV（現價 × 稀釋股數 ＋ 淨債務 ＋ 非控制權益帳面 × 倍數 − 權益法投資，十億日圓）"), ("c_eb", "本公司 TTM EBITDA（資料商口徑，與同業同源；資料日見 In 頁）"),
               ("c_mult", "本公司現行 EV／TTM EBITDA（倍）"), ("c_peer", "同業原始中位 EV／EBITDA 依分部 EBITDA 加權（倍，未乘 rel_mult；對照列）"), ("c_ratio_eb", "本公司現行 EV／EBITDA ÷ 同業原始加權中位數（對照讀數 2 的相對值）"), ("c_ps", "本公司現行 P/S（現價 × 基本股數 ÷ 最近四季營收）"), ("c_psp", "同業原始中位 P/S 依分部目標時點營收加權（倍，未乘 rel_mult）"), ("c_ratio", "本公司現行 P/S ÷ 同業原始加權中位 P/S"), ("c_rel", "歷史相對倍數 rel_mult 依分部營收加權（P/S／PSG 幾何平均）"), ("c_rr", "隱含重估（主腿採用 P/S ÷ 現行 P/S − 1）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.7 合理性關卡（G3 第 3 條；任一觸發須先診斷再發布）", BOLD); r += 1
for k, lab in (("z_dcf", "DCF 目標價 ÷ 現價（< 0.25 或 > 4 觸發）"), ("z_ev", "三情境 EV 最小值（< 0 觸發，十億日圓）"), ("z_rec", "投資建議為強力放空或強力買進（觸發）"),
               ("z_rev", "FY2026E 模型營收 ÷ 公司指引 − 1（絕對值 > 10% 觸發）"), ("z_ebt", "FY2026E 模型 EBITDA（營業利益＋折舊攤銷）÷ 公司調整後 EBITDA 指引 − 1（絕對值 > 10% 觸發；口徑不同）"), ("z_any", "是否有任一觸發")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.8 DCF（股票薪酬加回）對照讀數（G5 第 3 條；只作對照，不進加權目標價）", BOLD); r += 1
for k, lab in (("sb_pvx", "明確期 FCFF 現值（SBC 加回）"), ("sb_ev", "企業價值 EV（SBC 加回）"), ("sb_shv", "每股價值（日圓，評價日；SBC 加回）"), ("sb_d12", "推到 12 個月後（× (1+ke) − 股利）"),
               ("sb_tpd", "DCF 目標價（SBC 加回；三情境加權）"), ("sb_tp", "加權目標價（若用 SBC 加回的 DCF；對照）"), ("sb_dif", "SBC 加回 DCF 目標價 − 標準 DCF 目標價（日圓）")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "0.6 逾期核對（第 15 條；與現價基準日相差超過 2 個交易日標逾期）", BOLD); r += 1
for k, lab in (("o_rf", "無風險利率基準日"), ("o_peer", "同業倍數資料日"), ("o_cons", "共識目標價基準日"), ("o_ly", "本公司 TTM EBITDA 資料日")):
    VR[k] = r
    put(V, f"A{r}", lab)
    r += 1
r += 1
put(V, f"A{r}", "兩種扣法並列（規格第 5 節第 2 條）：同業 P/S 法若照前版再扣一次非控制權益帳面值", BOLD); r += 1
for k, lab in (("alt_c", "並列對照：扣非控制權益的同業法每股（日圓）"), ("alt_tp", "並列對照：扣非控制權益的兩法平均（日圓）"), ("alt_up", "並列對照：扣非控制權益的上檔"), ("alt_rt", "並列對照：扣非控制權益的評等"), ("buy_px", "並列對照：評等仍為買進的最高股價（日圓）"), ("alt_buy", "並列對照：扣非控制權益時，評等仍為買進的最高股價（日圓）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1

b = lambda k: f"B{VR[k]}"
put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"={I('kd')}", None, None, "0.00%")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}*{I('sh_dil')}/1000", None, None, "#,##0")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=(B{VR['emkt']}+{I('nci_wacc')}*{I('nci_mv')})/(B{VR['emkt']}+{I('nci_wacc')}*{I('nci_mv')}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in range(3, 10):
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))

SC = {"A": "B", "B": "C", "C": "D"}
SHB = f"({I('sh_out')}-{I('sh_tsy')})"   # 基本股數＝發行 − 庫藏；同業 P/S 的市值用流通股，故 P/S 腿除基本股數


def ttm_t(R_, seg_):
    """目標時點（In tp_date）TTM 營收（G8 第 2 條）：涵蓋 tp_date 前 365 天，落在 FY2026（至 fye）與 FY2027，依日數加權：
    FY2026E ×（1 − x）＋ FY2027E × x，x＝(tp_date − fye)/365。ttm_shift＝1 時回到 v0.2.3 的錯移口徑（FY2027E／FY2028E），只作 Sens 對照。"""
    x_ = f"(({I('tp_date')}-{I('fye')})/365)"
    new_ = f"PL!{CL[3]}{R_[seg_]}*(1-{x_})+PL!{CL[4]}{R_[seg_]}*{x_}"
    old_ = f"PL!{CL[4]}{R_[seg_]}*(1-{x_})+PL!{CL[5]}{R_[seg_]}*{x_}"
    return f"IF({I('ttm_shift')}=1,{old_},{new_})"


for s in "ABC":
    c = SC[s]
    D_ = DR[s]
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=DCF!{CL[9]}{D_['nopat']}*(1+$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")  # 終值在 FY2032 年底：期中因子 × (1+WACC)^0.5
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f"={c}{VR['pvtv']}/{c}{VR['ev']}", None, None, "0.0%")
    put(V, f"{c}{VR['nd']}", f"=-{I('nd0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci0')}*{I('nci_mult')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqm']}", f"={I('eqm0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['nd']}+{c}{VR['nci']}+{c}{VR['eqm']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}*1000/({I('sh_dil')})", None, None, "#,##0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shv']}*(1+$B${VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)-{I('dps_tgt')}*(({I('tp_date')}-{I('val_date')})/365)", None, None, "#,##0.00")
    # 分部加總
    R = PR[s]
    put(V, f"{c}{VR['s_media']}", f"=({ttm_t(R, 'media')})*{I('em_media')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_com']}", f"=({ttm_t(R, 'com')})*{I('em_com')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_str']}", f"=({ttm_t(R, 'str')})*{I('em_str')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_ev']}", f"={c}{VR['s_media']}*$E${VR['s_media']}+{c}{VR['s_com']}*$E${VR['s_com']}+{c}{VR['s_str']}*$E${VR['s_str']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_nd']}", f"=-{I('nd0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_nci']}", f"=-{I('nci0')}*{I('nci_mult')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_eqm']}", f"={I('eqm0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_eq']}", f"={c}{VR['s_ev']}+{c}{VR['s_nd']}+{c}{VR['s_nci']}+{c}{VR['s_eqm']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['s_ps']}", f"={c}{VR['s_eq']}*1000/({I('sh_dil')})", None, None, "#,##0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['pm_ps']}", None, None, "#,##0.00")
    put(V, f"B{VR['gate_' + s] if s != 'B' else VR['fcf_gate']}", f"=SUM(DCF!{CL[3]}{D_['gate']}:{CL[7]}{D_['gate']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
for k, col, ik in (("s_media", "E", "m_media"), ("s_com", "E", "m_com"), ("s_str", "E", "m_str")):
    put(V, f"E{VR[k]}", f"={I(ik)}", None, None, "0.0")
for k, ik in (("s_media", "em_media"), ("s_com", "em_com"), ("s_str", "em_str")):
    put(V, f"F{VR[k]}", f"={I(ik)}", None, None, "0.0%")
put(V, f"B{VR['tvyr_m']}", f"=DCF!{CL[9]}6+0.5", None, None, "0.0000")
put(V, f"B{VR['tvyr_c']}", f"=(EDATE({I('fye')},72)-{I('val_date')})/365", None, None, "0.0000")
put(V, f"B{VR['tvyr_d']}", f"=B{VR['tvyr_m']}-B{VR['tvyr_c']}", None, None, "0.0000")
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=B{VR['tp']}/PL!{CL[4]}{PR['B']['eps']}", None, None, "0.0")
put(V, f"B{VR['tpdcf']}", f"={I('tpw_A')}*B{VR['dcf12']}+{I('tpw_B')}*C{VR['dcf12']}+{I('tpw_C')}*D{VR['dcf12']}", None, None, "#,##0.00")
for s_ in "ABC":
    c = SC[s_]
    R = PR[s_]
    for k_, seg_ in (("pm_media", "media"), ("pm_com", "com"), ("pm_str", "str")):
        put(V, f"{c}{VR[k_]}", f"={ttm_t(R, seg_)}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_ev']}", f"={c}{VR['pm_media']}*$E${VR['pm_media']}+{c}{VR['pm_com']}*$E${VR['pm_com']}+{c}{VR['pm_str']}*$E${VR['pm_str']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_nd']}", 0, None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_nci']}", f"=-{I('nci0')}*{I('ps_nci_flag')}", None, None, "#,##0.0")   # 市值型 P/S 乘合併營收已是母公司股東市值，不再扣；旗標 1 只作對照
    put(V, f"{c}{VR['pm_eq']}", f"={c}{VR['pm_ev']}+{c}{VR['pm_nd']}+{c}{VR['pm_nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_ps']}", f"={c}{VR['pm_eq']}*1000/{SHB}", None, None, "#,##0.00")
for k_, ik_, rk_ in (("pm_media", "psm_media", "rel_media"), ("pm_com", "psm_com", "rel_com"), ("pm_str", "psm_str", "rel_str")):
    put(V, f"E{VR[k_]}", f"={I(ik_)}*{I(rk_)}", None, None, "0.00")
    put(V, f"F{VR[k_]}", f"={I(rk_)}", None, None, "0.000")
put(V, f"B{VR['tpcomp']}", f"={I('tpw_A')}*B{VR['pm_ps']}+{I('tpw_B')}*C{VR['pm_ps']}+{I('tpw_C')}*D{VR['pm_ps']}", None, None, "#,##0.00")
put(V, f"B{VR['tpeb1']}", f"={I('tpw_A')}*B{VR['s_ps']}+{I('tpw_B')}*C{VR['s_ps']}+{I('tpw_C')}*D{VR['s_ps']}", None, None, "#,##0.00")
put(V, f"B{VR['tpeb2']}", f"=((B{VR['s_ev']}*{I('tpw_A')}+C{VR['s_ev']}*{I('tpw_B')}+D{VR['s_ev']}*{I('tpw_C')})*B{VR['c_ratio_eb']}+C{VR['s_nd']}+C{VR['s_nci']}+C{VR['s_eqm']})*1000/{I('sh_dil')}", None, None, "#,##0.00")
put(V, f"B{VR['tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0.00")
put(V, f"B{VR['px']}", f"={I('px')}", None, None, "#,##0.00")
put(V, f"B{VR['alt_c']}", f"=B{VR['tpcomp']}-(1-{I('ps_nci_flag')})*{I('nci0')}*1000/{SHB}", None, None, "#,##0.00")
put(V, f"B{VR['alt_tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['alt_c']}", None, None, "#,##0.00")
put(V, f"B{VR['alt_up']}", f"=B{VR['alt_tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['alt_rt']}", f'=IF(B{VR["alt_up"]}>0.5,"強力買進",IF(B{VR["alt_up"]}>0.25,"買進",IF(B{VR["alt_up"]}>=-0.25,"中立",IF(B{VR["alt_up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['buy_px']}", f"=B{VR['tp']}/1.25", None, None, "#,##0.0")
put(V, f"B{VR['alt_buy']}", f"=B{VR['alt_tp']}/1.25", None, None, "#,##0.0")
put(V, f"B{VR['cons']}", f"={I('cons_tp')}", None, None, "#,##0")
put(V, f"B{VR['up']}", f"=B{VR['tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['upc']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['tier']}", f'=IF(B{VR["up"]}>0.5,"> +50%",IF(B{VR["up"]}>0.25,"+25% 至 +50%",IF(B{VR["up"]}>=-0.25,"−25% 至 +25%",IF(B{VR["up"]}>=-0.5,"−50% 至 −25%","< −50%"))))')
put(V, f"B{VR['valrate']}", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['gate_in']}", f"=B{VR['fcf_gate']}", None, None, "#,##0.0")
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["fcf_gate"]}>=0,"通過（FY2026–FY2030 自由現金流扣利息與股利合計為正）","不通過（資金缺口，不得買進）")')
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_in"]}<0,OR(B{VR["valrate"]}="強力買進",B{VR["valrate"]}="買進")),"收支不足",B{VR["valrate"]})')
# 分解與現行倍數、逾期
sh = I('sh_dil')
put(V, f"B{VR['g_tot']}", f"=C{VR['pm_ps']}-C{VR['dcf12']}", None, None, "#,##0.00")
put(V, f"B{VR['g_evd']}", f"=C{VR['dcf12']}*{sh}/1000-C{VR['nd']}-C{VR['nci']}-C{VR['eqm']}", None, None, "#,##0")
put(V, f"B{VR['g_mult']}", f"=C{VR['pm_ev']}*1000/{SHB}-B{VR['g_evd']}*1000/{sh}", None, None, "#,##0.00")
put(V, f"B{VR['g_lev']}", f"=(C{VR['pm_nd']}+C{VR['pm_nci']})*1000/{SHB}-(C{VR['nd']}+C{VR['nci']}+C{VR['eqm']})*1000/{sh}", None, None, "#,##0.00")
put(V, f"B{VR['g_time']}", 0, None, None, "#,##0.00")
put(V, f"B{VR['g_sbc']}", "未取得")
put(V, f"B{VR['g_chk']}", f"=B{VR['g_mult']}+B{VR['g_lev']}+B{VR['g_time']}-B{VR['g_tot']}", None, None, "#,##0.000")
put(V, f"B{VR['g_imp']}", f"=(B{VR['g_evd']}+C{VR['nd']}+C{VR['nci']}+C{VR['eqm']})/(C{VR['pm_media']}+C{VR['pm_com']}+C{VR['pm_str']})", None, None, "0.00")
put(V, f"B{VR['g_sum']}", f"=C{VR['pm_ev']}/(C{VR['pm_media']}+C{VR['pm_com']}+C{VR['pm_str']})", None, None, "0.00")
put(V, f"B{VR['c_ev']}", f"={I('px')}*{sh}/1000+{I('nd0')}+{I('nci0')}*{I('nci_mult')}-{I('eqm0')}", None, None, "#,##0")
put(V, f"B{VR['c_eb']}", f"={I('ly_ebitda')}", None, None, "#,##0.0")
put(V, f"B{VR['c_mult']}", f"=B{VR['c_ev']}/B{VR['c_eb']}", None, None, "0.0")
put(V, f"B{VR['c_peer']}", f"=(C{VR['s_media']}*Peers!H17+C{VR['s_com']}*Peers!H18+C{VR['s_str']}*Peers!H19)/(C{VR['s_media']}+C{VR['s_com']}+C{VR['s_str']})", None, None, "0.0")
put(V, f"B{VR['c_rel']}", f"=(C{VR['pm_media']}*{I('rel_media')}+C{VR['pm_com']}*{I('rel_com')}+C{VR['pm_str']}*{I('rel_str')})/(C{VR['pm_media']}+C{VR['pm_com']}+C{VR['pm_str']})", None, None, "0.000")
put(V, f"B{VR['c_ratio_eb']}", f"=B{VR['c_mult']}/B{VR['c_peer']}", None, None, "0.00")
put(V, f"B{VR['c_ps']}", f"={I('px')}*{SHB}/1000/{I('ttm_rev')}", None, None, "0.00")
put(V, f"B{VR['c_psp']}", f"=(C{VR['pm_media']}*{I('psm_media')}+C{VR['pm_com']}*{I('psm_com')}+C{VR['pm_str']}*{I('psm_str')})/(C{VR['pm_media']}+C{VR['pm_com']}+C{VR['pm_str']})", None, None, "0.00")
put(V, f"B{VR['c_ratio']}", f"=B{VR['c_ps']}/B{VR['c_psp']}", None, None, "0.00")
put(V, f"B{VR['c_rr']}", f"=B{VR['g_sum']}/B{VR['c_ps']}-1", None, None, "0.0%")
for k, dref in (("o_rf", I('rf_date')), ("o_cons", I('cons_date')), ("o_ly", I('ly_eb_date'))):
    put(V, f"B{VR[k]}", f"={dref}", None, None, "yyyy-mm-dd")
    put(V, f"C{VR[k]}", f'=IF(NETWORKDAYS(B{VR[k]},{I("px_date")})-1>2,"逾期","正常")')
put(V, f"B{VR['o_peer']}", "=MIN(Peers!$I$4:$I$14)", None, None, "yyyy-mm-dd")
put(V, f"C{VR['o_peer']}", '=COUNTIF(Peers!$J$4:$J$14,"逾期")&" 列逾期（共 11 列）；最舊資料日見 B"')
for k, lab, note in (("tpdcf", "DCF 目標價（情境加權）", "三情境 DCF 推到 12 個月後（扣期間股利）依權重 25／50／25 加權"),
                     ("tpcomp", "Comparable 目標價（P/S 主腿，情境加權）", f"同業中位 P/S（{PS_ASOF.isoformat()} 現價，Analogy）× rel_mult（P/S／PSG 幾何平均，Derived）× 目標時點 TTM 分部營收，不扣非控制權益（P/S 為股權口徑）"),
                     ("tpeb1", "對照：分部 EV／EBITDA 加總目標價（rel_mult＝1.00；不進加權）", "G6 第 2 條：盈餘型倍數只作對照"), ("tpeb2", "對照：分部 EV／EBITDA 加總目標價（乘本公司現行相對值；不進加權）", "現行 EV／EBITDA ÷ 同業原始加權中位數"),
                     ("tp", "目標價（DCF 與 Comparable 加權）", "DCF 與分部加總依 In 頁權重加權"),
                     ("px", f"現價（{PXDATE.isoformat()} 收盤）", f"{PXF}（Yahoo Finance 日線收盤，單一來源）"),
                     ("cons", "市場共識目標價", "kabuyoho.jp 10 家，2026-09-08，已早於 Q2 財報（2026-11-05）上修；只作對照"),
                     ("up", "上檔空間：加權目標價", ""), ("upc", "上檔空間：Comparable 目標價", ""), ("tier", "上檔空間級距", "五級固定規則；> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空"), ("valrate", "估值評等（依加權目標價上檔空間，不含收支關卡）", "五級之一"), ("gate_in", "入不敷出判定用：基準情境 B 收支關卡合計（十億日圓）", "供 check_rating_gate 核對；負值時買進以上改判收支不足"),
                     ("gate_chk", "收支關卡判定", "先看收支再看估值（個股模型原則第 10 節第 63 條）"), ("rec", "投資建議", "估值評等；收支關卡不通過且評等為買進以上時改為收支不足")):
    put(V, f"A{VR[k]}", lab)
    put(V, f"E{VR[k]}", note)
# 三情境 AI 營業利益 FY2032（ai_B 列 B/C/D）
put(V, f"A{VR['ai_tp']}", "AI 淨效果 FY2032E 營業利益：情境 A − 情境 C（十億日圓）")
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 64; V.column_dimensions["E"].width = 70

# =====================================================================================
# Peers 頁：同業 EV／EBITDA（TTM）
# =====================================================================================
PE = S["Peers"]
put(PE, "A1", "Peers — 同業 EV／EBITDA 倍數（分母期間＝TTM EBITDA；資料商標準化口徑；標記 Analogy）", BOLD)
put(PE, "A2", "來源：stockanalysis.com 各公司 statistics 頁（2026-11-16 擷取，頁面顯示的價格日即資料日；v0.3 未更新：共用資料檔沒有 EV／EBITDA 現價，此倍數只作對照列、不進加權目標價，逾期列依公式標示）。EV 與 EBITDA 單位為各公司本幣十億。會計準則與租賃處理多數頁面未載，寫「未取得」；資料商 EV 以總債務計算，是否含營業租賃未載。LY（IFRS 16，租賃負債已入淨債務、EBITDA 不扣租金）與 US GAAP／J-GAAP 同業的 EBITDA 口徑不完全相同，未調整。逾期＝資料日與現價基準日相差超過 2 個交易日（第 15 條）。", None)
for j, h in enumerate(["公司", "代號", "對應分部", "會計準則", "租賃處理", "EV（本幣十億）", "TTM EBITDA（本幣十億）", "EV／EBITDA（分母＝TTM EBITDA）", "資料日", "逾期", "來源", "標記"]):
    put(PE, f"{L(j+1)}3", h, BOLD, HDR)
for i_, (seg, nm, tk, std, ls, ev, eb, mu, dt, cur, path_) in enumerate(PEERS):
    rr_ = 4 + i_
    put(PE, f"A{rr_}", nm); put(PE, f"B{rr_}", tk); put(PE, f"C{rr_}", seg); put(PE, f"D{rr_}", std); put(PE, f"E{rr_}", ls)
    put(PE, f"F{rr_}", ev, BLUE, None, "#,##0.00"); put(PE, f"G{rr_}", eb, BLUE, None, "#,##0.00"); put(PE, f"H{rr_}", mu, BLUE, None, "0.00")
    put(PE, f"I{rr_}", dt, None, None, "yyyy-mm-dd")
    put(PE, f"J{rr_}", f'=IF(NETWORKDAYS(I{rr_},{I("px_date")})-1>2,"逾期","正常")')
    put(PE, f"K{rr_}", f"https://stockanalysis.com/quote/{path_}/statistics/（{cur}）" if "/" in path_ and not path_.startswith("stocks") else f"https://stockanalysis.com/{path_}/statistics/（{cur}）")
    put(PE, f"L{rr_}", "Analogy")
put(PE, "A15", "排除：ASKUL（2678）TTM EBITDA 為負（−12.02 十億日圓），倍數不適用。")
put(PE, "A16", "同業中位數", BOLD)
for rr_, nm, a_, b_ in ((17, "Media 中位數", 4, 7), (18, "Commerce 中位數", 8, 11), (19, "Strategic 中位數", 12, 14)):
    put(PE, f"A{rr_}", nm)
    put(PE, f"H{rr_}", f"=MEDIAN(H{a_}:H{b_})", None, None, "0.00")
    put(PE, f"I{rr_}", f"=MIN(H{a_}:H{b_})", None, None, "0.00"); put(PE, f"J{rr_}", f"=MAX(H{a_}:H{b_})", None, None, "0.00")
put(PE, "I16", "最小"); put(PE, "J16", "最大")
put(PE, "A21", "分部倍數：同業中位數為基準，第 1／第 3 四分位為 Sens 低／高；同業在成長與利益率上不同於 LY 各分部，未做調整（無證據可據以折溢價）。", None)
put(PE, "A23", "歷史相對倍數 rel_mult（G5 第 1 條）：讀 software_ai/data/relmult_hist/out/lycorp.json 的分組讀數（P/S 與 PSG 兩條序列；標 Derived）。不再自算年度相對倍數。", BOLD)
RMH = ["分部", "P/S 讀數", "PSG 讀數", "幾何平均（基準）", "PSG／P/S 差異", "差異大於 30%", "成長比（本公司 ÷ 同業 TTM 營收成長）", "本公司 TTM 營收成長", "同業 TTM 營收成長中位", "只用 P/S", "只用 PSG", "sens.low", "sens.high", "有效點 P/S", "有效點 PSG", "基準來源"]
for j, h in enumerate(RMH):
    put(PE, f"{L(j+1)}24", h, BOLD, HDR)
for rr_, g_ in ((25, "Media"), (26, "Commerce"), (27, "Strategic")):
    d_ = RMSEG[g_]
    vals_ = [g_, d_["ps_reading"], d_["psg_reading"], d_["geo_base"], d_["divergence"], "是" if d_["divergence_gt_30pct"] else "否", d_["growth_ratio"]["value"], d_["growth_ratio"]["company_g"], d_["growth_ratio"]["peer_median_g"],
             d_["sens"]["ps_only"], d_["sens"]["psg_only"], d_["sens"]["low"], d_["sens"]["high"], d_["valid_points"]["ps"], d_["valid_points"]["psg"], d_["base_source"]]
    fm_ = [None, "0.000", "0.000", "0.000", "0.0%", None, "0.000", "0.0%", "0.0%", "0.000", "0.000", "0.000", "0.000", "0", "0", None]
    for j, (v_, f_) in enumerate(zip(vals_, fm_)):
        put(PE, f"{L(j+1)}{rr_}", v_, BLUE if j and j < 15 and not isinstance(v_, str) else None, None, f_)
put(PE, "A29", "成長比基礎：TTM（NTM 未取得）。PSG 讀數＝PSG 歷史相對中位數 × 成長比；基準＝P/S 讀數與 PSG 讀數的幾何平均。各欄的 P/S／PSG 相對序列逐季明細見 JSON。Comparable 主腿為 P/S（G6），與 P/S／PSG 相對值同口徑。", None)
put(PE, "A31", f"Comparable 主腿：同業 P/S（G7／G14：{PPF}，市值 ÷ 最新 TTM 營收，價格日目標 {PS_ASOF.isoformat()}；標 Analogy）", BOLD)
for j, h in enumerate(["公司", "分部", "P/S", "價格日", "逾期", "幣別", "代號"]):
    put(PE, f"{L(j+1)}32", h, BOLD, HDR)
for i_, (g_, tk_, nm_, ps_, dt_, cu_) in enumerate(PSROWS):
    rr_ = 33 + i_
    put(PE, f"A{rr_}", nm_); put(PE, f"B{rr_}", g_); put(PE, f"C{rr_}", ps_, BLUE, None, "0.00"); put(PE, f"D{rr_}", dt_, None, None, "yyyy-mm-dd")
    put(PE, f"E{rr_}", f'=IF(NETWORKDAYS(D{rr_},{I("px_date")})-1>2,"逾期","正常")'); put(PE, f"F{rr_}", cu_); put(PE, f"G{rr_}", tk_)
put(PE, "A43", "同業中位 P/S", BOLD)
for rr_, g_, a_, b_ in ((44, "Media", 33, 36), (45, "Commerce", 37, 40), (46, "Strategic", 41, 43)):
    put(PE, f"A{rr_}", f"{g_} 中位 P/S"); put(PE, f"C{rr_}", f"=MEDIAN(C{a_}:C{b_})", None, None, "0.00")
PE.column_dimensions["A"].width = 22; PE.column_dimensions["D"].width = 34; PE.column_dimensions["K"].width = 60

# =====================================================================================
# RevDCF：現價隱含（封閉解：FY2028–FY2032 統一營業利益率 m*；情境 B 路徑）
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一營業利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 營業利益率為線性，故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 營業利益率線性變動。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（日圓）"), ("eqt", "現價隱含股權價值（十億日圓，評價日；以 ke 倒推 12 個月前＝現價）"), ("evr", "現價隱含企業價值 EV（十億日圓）"),
               ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"), ("m1", "現價隱含 FY2028–FY2032 營業利益率"), ("m0", "模型情境 B FY2028–FY2032 平均營業利益率"),
               ("sps", "P/S 主腿：現價 ÷ 模型每股價值（現價／Comparable）"), ("smul", "P/S 主腿：現價隱含股權價值／目標時點 TTM 分部營收合計（倍）"), ("smod", "P/S 主腿：模型加總／同一營收（倍，含 rel_mult）"),
               ("rv0", "模型情境 B FY2028 營收（十億日圓）"), ("w0", "模型 WACC")):
    RVR[k] = r
    put(RV, f"A{r}", lab)
    r += 1
RB = PR["B"]
DB = DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "#,##0.00")
put(RV, f"B{RVR['eqt']}", f"=B{RVR['px']}*{I('sh_dil')}/1000", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}+{I('nd0')}+{I('nci0')}*{I('nci_mult')}-{I('eqm0')}", None, None, "#,##0")
# EV(m)：FY2026–FY2027 以情境 B 模型現值；FY2028–FY2032 FCFF(m)=m*rev*(1-t)+(da-cx)*rev-wc；終值 NOPAT33=m*rev32*(1-t)*(1+g)


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RB['rev']}*(1-{I('tax')})+PL!{c}{RB['rev']}*({I('da_pct')}-{I('cx_pct')})-DCF!{c}{DB['wc']})*DCF!{c}$7")
    tv = f"({m})*PL!{CL[9]}{RB['rev']}*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)"
    parts.append(tv)
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RB['om']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['pm_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"=B{RVR['px']}*{SHB}/1000/(Val!C{VR['pm_media']}+Val!C{VR['pm_com']}+Val!C{VR['pm_str']})", None, None, "0.0")
put(RV, f"B{RVR['smod']}", f"=Val!C{VR['pm_ev']}/(Val!C{VR['pm_media']}+Val!C{VR['pm_com']}+Val!C{VR['pm_str']})", None, None, "0.0")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RB['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 營業利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含 EV "&TEXT(B{RVR["evr"]},"#,##0")&" 十億日圓；現價隱含 P/S "&TEXT(B{RVR["smul"]},"0.00")&" 倍，P/S 主腿模型 "&TEXT(B{RVR["smod"]},"0.00")&" 倍。"')
RV.column_dimensions["A"].width = 80

# =====================================================================================
# Recon：公司指引、共識與模型
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "指引來源：FY2026 Q2 簡報 slide 7（2026-11-05 上修後；2026-12-02 查 IR 公告無新指引）。共識：FY2026／FY2027 營收與 EPS 共識未找到；平均目標價 583 日圓為 2026-09-08（Q2 上修前）。口徑：公司調整後 EBITDA／EPS 為非 IFRS，與本模型 IFRS 營業利益／EPS 不同口徑，不逐項相比。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "公司指引", "差距（模型 ÷ 指引 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
GUIDE = [("rev", "合併營收", PR["B"]["rev"], 2330.0, "公司 2026-11-05 上修：2.33 兆（+14.8%）"),
         ("media", "Media 營收", PR["B"]["media"], 740.0, "上修後 740.0（+0.7%）"),
         ("com", "Commerce 營收", PR["B"]["com"], 1030.0, "上修後 1,030（+20.1%）；ASKUL、LINE MAN 表現優於預期"),
         ("str", "Strategic 營收", PR["B"]["str"], 570.0, "上修後 570（+27.9%）；PayPay 合併")]
for k, lab, prow, g, note in GUIDE:
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E")
    put(RC, f"C{r}", f"=PL!{CL[3]}{prow}", None, None, "#,##0.0")
    put(RC, f"D{r}", g, BLUE, None, "#,##0.0")
    put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC, f"F{r}", note)
    r += 1
RCR["ebitda"] = r
put(RC, f"A{r}", "調整後 EBITDA（公司非 IFRS）vs 模型 EBITDA＝營業利益＋折舊攤銷（差異含公司調整項，口徑不同）"); put(RC, f"B{r}", "FY2026E")
put(RC, f"C{r}", f"=PL!{CL[3]}{PR['B']['oi']}+PL!{CL[3]}{PR['B']['rev']}*{I('da_pct')}", None, None, "#,##0.0")
put(RC, f"D{r}", 640.0, BLUE, None, "#,##0.0")
put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
put(RC, f"F{r}", "公司指引 640.0bn（+28.9%）；公司定義加回一次性與股票薪酬等，本欄只作量級對照")
r += 1
RCR["eps"] = r
put(RC, f"A{r}", "EPS：模型 IFRS 歸屬母公司 EPS vs 公司調整後 EPS 指引（口徑不同）"); put(RC, f"B{r}", "FY2026E")
put(RC, f"C{r}", f"=PL!{CL[3]}{PR['B']['eps']}", None, None, "#,##0.00")
put(RC, f"D{r}", 35.0, BLUE, None, "#,##0.00")
put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
put(RC, f"F{r}", "公司調整後 EPS 指引 35.0 日圓；H1 FY2026 IFRS 基本 EPS 13.54、調整後 17.29，口徑差由收購攤提與一次性項目造成")
r += 2
RCR["h1"] = r
put(RC, f"A{r}", "上半年 FY2026 實績對模型（營收）", BOLD); r += 1
put(RC, f"A{r}", "H1 FY2026 營收（實績，十億日圓）"); put(RC, f"C{r}", 1117.668, BLUE, None, "#,##0.0"); put(RC, f"F{r}", "決算短信 FY2026 Q2 p.11（Verified）")
RCR["h1v"] = r; r += 1
put(RC, f"A{r}", "H1 占模型 FY2026E 營收比例"); put(RC, f"C{r}", f"=C{RCR['h1v']}/C{RCR['rev']}", None, None, "0.0%"); put(RC, f"F{r}", "上半年通常低於全年（Q3 年末檔期、ZOZO 等）；比例過高代表模型偏低")
r += 2
RCR["cons"] = r
put(RC, f"A{r}", "市場共識（未找到：FY2026、FY2027 營收與 EPS；平均目標價 583 日圓為 2026-09-08）", BOLD); r += 1
put(RC, f"A{r}", "共識目標價 vs 加權目標價"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"={I('cons_tp')}", None, None, "#,##0"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
put(RC, f"F{r}", "共識過期（Q2 上修前）；來源誘因：賣方預估")
RCR["tpc"] = r; r += 2
RCR["sbc"] = r
put(RC, f"A{r}", "DCF（股票薪酬加回）每股價值與目標價（只作對照，不進加權目標價）", BOLD); r += 1
put(RC, f"A{r}", "標準 DCF 目標價 vs SBC 加回 DCF 目標價（日圓）"); put(RC, f"C{r}", f"=Val!B{VR['tpdcf']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"=Val!B{VR['sb_tpd']}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=D{r}/C{r}-1", None, None, "0.00%")
put(RC, f"F{r}", "SBC 以權益變動表代理（占營收約萬分之五），LY 不揭露費用；加回影響極小")
RCR["sbc_d"] = r; r += 1
put(RC, f"A{r}", "情境 B 每股價值（評價日）：標準 vs SBC 加回"); put(RC, f"C{r}", f"=Val!C{VR['shv']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"=Val!C{VR['sb_shv']}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=D{r}/C{r}-1", None, None, "0.00%")
RCR["sbc_s"] = r; r += 2
RCR["rev_solve"] = r
RVS = (SENS or {}).get("reverse") or {}
put(RC, f"A{r}", "反解（第 4 條）：主導變數整本重算，使加權目標價等於現價所需的值", BOLD); r += 1
put(RC, f"A{r}", "主導變數：無 AI 基礎營業利益率（FY2026–FY2032 同值；Sens 中承重最大的 Assumed 輸入之一）"); put(RC, f"C{r}", f"={I('opm26')}", None, None, "0.00%"); put(RC, f"F{r}", "模型基準＝上半年實績加下半年推算，全期持平")
RCR["sv_base"] = r; r += 1
put(RC, f"A{r}", "支持現價所需的營業利益率（整本重算，二次割線法）"); put(RC, f"C{r}", RVS.get("x"), None, None, "0.00%"); put(RC, f"F{r}", "sens_lycorp.py 逐次整本以 LibreOffice 重算；Derived")
RCR["sv_x"] = r; r += 1
put(RC, f"A{r}", "所需值 − 基準（百分點）"); put(RC, f"C{r}", f"=IF(C{r-1}=\"\",\"\",(C{r-1}-C{r-2})*100)", None, None, "0.00")
RCR["sv_d"] = r; r += 1
put(RC, f"A{r}", "代入所需值後的加權目標價（整本重算，日圓）與現價"); put(RC, f"C{r}", RVS.get("tp"), None, None, "#,##0.00"); put(RC, f"D{r}", f"={I('px')}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=IF(C{r}=\"\",\"\",C{r}/D{r}-1)", None, None, "0.00%"); put(RC, f"F{r}", "差距應接近零")
RCR["sv_tp"] = r; r += 2
put(RC, f"A{r}", "未找到：β、查詢量、ARPU、AI 營收、AI 推論成本金額、SBC、最近四季分部 EBITDA 率（見研究包第 9 節）；選擇權／可轉債／ASR 稀釋股數已由決算短信附註 10 推得 9.25 百萬股；同業會計準則與租賃處理多數未取得（Peers 頁）。", None)
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# SBC 加回 DCF 讀數
for s_ in "ABC":
    c = SC[s_]
    put(V, f"{c}{VR['sb_pvx']}", f"=SUM(DCF!{CL[3]}{SBR[s_]['pv']}:{CL[9]}{SBR[s_]['pv']})", None, None, "#,##0.0")
    nop = f"(DCF!{CL[9]}{DR[s_]['nopat']}+PL!{CL[9]}{PR[s_]['rev']}*{I('sbc_pct')}*(1-{I('tax')}))*(1+$B${VR['g']})"
    tv = f"{nop}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)"
    put(V, f"{c}{VR['sb_ev']}", f"={c}{VR['sb_pvx']}+{tv}", None, None, "#,##0.0")
    put(V, f"{c}{VR['sb_shv']}", f"=({c}{VR['sb_ev']}+{c}{VR['nd']}+{c}{VR['nci']}+{c}{VR['eqm']})*1000/{I('sh_dil')}", None, None, "#,##0.00")
    put(V, f"{c}{VR['sb_d12']}", f"={c}{VR['sb_shv']}*(1+$B${VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)-{I('dps_tgt')}*(({I('tp_date')}-{I('val_date')})/365)", None, None, "#,##0.00")
put(V, f"B{VR['sb_tpd']}", f"={I('tpw_A')}*B{VR['sb_d12']}+{I('tpw_B')}*C{VR['sb_d12']}+{I('tpw_C')}*D{VR['sb_d12']}", None, None, "#,##0.00")
put(V, f"B{VR['sb_tp']}", f"={I('w_dcf')}*B{VR['sb_tpd']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0.00")
put(V, f"B{VR['sb_dif']}", f"=B{VR['sb_tpd']}-B{VR['tpdcf']}", None, None, "#,##0.00")

# 合理性關卡（G3 第 3 條）：Recon 已建，補寫 Val 公式
put(V, f"B{VR['z_dcf']}", f"=B{VR['tpdcf']}/B{VR['px']}", None, None, "0.00")
put(V, f"C{VR['z_dcf']}", f'=IF(OR(B{VR["z_dcf"]}<0.25,B{VR["z_dcf"]}>4),"觸發","正常")')
put(V, f"B{VR['z_ev']}", f"=MIN(B{VR['ev']}:D{VR['ev']})", None, None, "#,##0")
put(V, f"C{VR['z_ev']}", f'=IF(B{VR["z_ev"]}<0,"觸發","正常")')
put(V, f"B{VR['z_rec']}", f"=B{VR['rec']}")
put(V, f"C{VR['z_rec']}", f'=IF(OR(B{VR["rec"]}="強力放空",B{VR["rec"]}="強力買進"),"觸發","正常")')
put(V, f"B{VR['z_rev']}", f"=Recon!E{RCR['rev']}", None, None, "0.0%")
put(V, f"C{VR['z_rev']}", f'=IF(ABS(B{VR["z_rev"]})>0.1,"觸發","正常")')
put(V, f"B{VR['z_ebt']}", f"=Recon!E{RCR['ebitda']}", None, None, "0.0%")
put(V, f"C{VR['z_ebt']}", f'=IF(ABS(B{VR["z_ebt"]})>0.1,"觸發","正常")')
put(V, f"B{VR['z_any']}", f'=IF(COUNTIF(C{VR["z_dcf"]}:C{VR["z_ebt"]},"觸發")>0,"有觸發：見 README 診斷結論","無觸發")')

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。各案例鍵與 In 頁鍵相同；本頁值為重算值（sens_lycorp.py），In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，十億日圓）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_KEYS = [k for k in INR if k not in ("data_date", "px_date", "val_date", "tp_date", "fye", "px", "sh_out", "dil", "debt0", "nd0", "nci_mv", "em_media", "em_com", "em_str", "dps0", "cons_tp", "rf", "beta_raw", "beta_raw2")]
# 有 D 或 F 的鍵
SENS_DEF = []
for k in SENS_KEYS:
    row_ = [x for x in IN_ROWS if x[0] == k][0]
    lo, base, hi = row_[3], row_[4], row_[5]
    if lo is not None and lo != base: SENS_DEF.append((k, "低", lo, row_[1]))
    if hi is not None and hi != base: SENS_DEF.append((k, "高", hi, row_[1]))
def _cb(key_):
    return ";".join(f"rel_{k}={RMSEG[g]['sens'][key_]}" for k, g in (("media", "Media"), ("com", "Commerce"), ("str", "Strategic")))


COMBO = {"@ps_db": ("psm_media、psm_com、psm_str", ";".join(f"psm_{k}={PSDB[g]}" for k, g in (("media", "Media"), ("com", "Commerce"), ("str", "Strategic"))), "同業 P/S＝資料庫最近一季（2026-06-30）中位（即 v0.2／v0.2.1 的值）；其餘不變"),
         "@rel_ps_only": ("rel_media、rel_com、rel_str", _cb("ps_only"), "相對倍數只用 P/S 讀數（三分部同時，G5 第 1 條 ps_only）"),
         "@rel_psg_only": ("rel_media、rel_com、rel_str", _cb("psg_only"), "相對倍數只用 PSG 讀數（三分部同時，psg_only）"),
         "@rel_low": ("rel_media、rel_com、rel_str", _cb("low"), "相對倍數 sens.low（三分部同時）"),
         "@rel_high": ("rel_media、rel_com、rel_str", _cb("high"), "相對倍數 sens.high（三分部同時）"),
         "@beta_prev": ("beta", "beta=0.9", "β 回到前版的 0.9；其餘不變"),
         "@nci_low": ("ps_nci_flag、beta", "ps_nci_flag=1;beta=0.9", "同業 P/S 法仍扣非控制權益帳面，且 β 回到前版的 0.9；其餘不變"),
         "@beta_inv": ("beta", "beta=0.7655", "β 只用 Investing.com 的 0.65（調整後 0.77）；其餘不變"),
         "@nci_only": ("ps_nci_flag、beta", "ps_nci_flag=1;beta=0.7655", "同業 P/S 法仍扣非控制權益帳面，且 β 只用 Investing.com 的 0.65；其餘不變"),
         "@prev_set": ("opm26、beta、kd_sp、ps_nci_flag、dps_tgt", "opm26=0.15086;beta=0.9;kd=0.018;ps_nci_flag=1;dps_tgt=7.3", "全部回到 v0.3.1 的輸入（只保留 P/S 腿除基本股數）"),
         "@nci_v03": ("nci_mult", "nci_mult=1.5", "DCF 腿非控制權益用 v0.3 的判斷值 1.5 倍；其餘不變"),
         "@ttm_prev": ("ttm_shift", "ttm_shift=1", "目標時點 TTM 營收與分部 EBITDA 用 v0.2.3 的錯移口徑（FY2027E／FY2028E，而非 G8 的 FY2026E／FY2027E）；其餘不變。對照 G8 修正的影響"),
         "@ptok_price": ("ptok、ag_price", "ptok=1.568;ag_price=1500", "價格與成本聯動：token 價格取 Sol 級（高案），同時 Agent i 月費取高案 1,500 日圓（成本轉嫁）"),
         "@ptok_route": ("ptok、route_cheap", "ptok=1.568;route_cheap=0.7", "模型組合：token 價格取 Sol 級，但 70% token 路由到 Luna 級便宜模型")}
for ck, (kt, vv_, lab_) in COMBO.items():
    SENS_DEF.append((ck, "聯動", vv_, lab_))
r = 4
SE_ROWS = []
sj = (SENS or {}).get("cases", {})
for k, side, v, lab in SENS_DEF:
    put(SE, f"A{r}", f"{lab}" if k.startswith("@") else (f"{lab}：{side}（上界：只動成本一邊，未連動價格與路由）" if (k == "ptok" and side == "高") else f"{lab}：{side}"))
    put(SE, f"B{r}", f"基準 → {v}")
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "#,##0.00")
        put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0")
        put(SE, f"I{r}", cs["dcf"], None, None, "#,##0.00")
        put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f"=IF(D{r}=\"\",\"\",D{r}/$D$BASEROW-1)", None, None, "0.0%")
    put(SE, f"F{r}", COMBO[k][0] if k.startswith("@") else k)
    put(SE, f"G{r}", ("重算值（sens_lycorp.py；聯動案例）" if k.startswith("@") else "重算值（sens_lycorp.py）") if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（日圓）")
put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "#,##0.00")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（日圓）")
put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "#,##0.00")
r += 1
# 輸入指紋
num_inputs = [(k, [x for x in IN_ROWS if x[0] == k][0]) for k in INR]
SE_FP = r
put(SE, f"A{r}", "In 頁輸入指紋（現值：基準欄 E 數值型輸入的加權和）")
fp_terms = []
for i_, (k, row_) in enumerate(num_inputs):
    if isinstance(row_[4], (int, float)):
        fp_terms.append(f"{(i_ % 7) + 1}*In!E{INR[k]}")
fp_terms += [f"{(i_ % 5) + 1}*Peers!H{4 + i_}" for i_ in range(len(PEERS))]
fp_terms += [f"{(i_ % 4) + 1}*Peers!C{33 + i_}" for i_ in range(len(PSROWS))]
put(SE, f"D{r}", "=" + "+".join(fp_terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）")
put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_lycorp.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)))
fp_val += sum(((i_ % 5) + 1) * PEERS[i_][7] for i_ in range(len(PEERS)))
fp_val += sum(((i_ % 4) + 1) * PSROWS[i_][3] for i_ in range(len(PSROWS)))
BUILD_ID = "lycorp-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）")
put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。", None)
SE.column_dimensions["A"].width = 60

# =====================================================================================
# README（含 hero 與重點觀察：公式組字）
# =====================================================================================
RD = S["README"]
Vb = lambda k, col="B": f"Val!{col}{VR[k]}"
put(RD, "A1", f'="LY Corporation（4689）個股模型 v{VER}｜build_id "&Sens!D{SE_BID}&"｜資料截止日 "&TEXT({I("data_date")},"yyyy-mm-dd")&"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜評價日 "&TEXT({I("val_date")},"yyyy-mm-dd")&"｜目標時點 "&TEXT({I("tp_date")},"yyyy-mm-dd")&"（本版未做先驗；v0.1.1：Tokenomics 快照 {TKV}；單位經濟模組在 In 頁自建，v0.2 改讀 unit_economics）"')
put(RD, "A2", "v0.4（2026 年 12 月 24 日）：(1) 同業 P/S 法不再扣非控制權益，每股改除基本股數，兩種扣法並列於 Val 頁末；(2) FY2026 營業利益率由最近四季持平的 15.1% 改為上半年實績加下半年推算的 16.1%，之後持平；(3) β 由無來源的 0.9 改為兩個資料商 0.62 與 0.65 平均後 Blume 調整的 0.76；(4) 稅前負債成本改為日本公債加 0.6 個百分點，原值 1.8% 低於公債殖利率；(5) 持有期股利改為 2027 年 6 月支付的 12.0 日圓；(6) Kakaku.com 收購案更新：董事會 2026-12-11 轉為建議股東應募 EQT 側，LY 參與的一方很可能不成交，仍不入模型。各版沿革與逐項影響見資料夾 README。")
put(RD, "A3", "命題：AI 進入日本最大的 LINE／Yahoo! 廣告平台後，每單位廣告營收的變化＝AI 帶來的營收增量（轉換率與每次點擊價格提升、官方帳號 AI Mode、Agent i 訂閱與廣告）減去營收侵蝕（搜尋查詢分流到聊天介面）減去向模型商購買的推論成本；本模型以三情境檢驗淨效果的正負與大小。")
put(RD, "A4", f'="核心問題：FY2032E 的 AI 淨效果（營業利益）在情境 A／B／C 分別為 "&TEXT(Val!B{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!C{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!D{VR["ai_B"]},"#,##0.0")&" 十億日圓；基準下 AI 是否足以抵銷傳統搜尋與展示廣告的衰退。"')
put(RD, "A5", f'="投資建議："&Val!B{VR["rec"]}&"——在三情境權重 "&TEXT({I("tpw_A")},"0%")&"／"&TEXT({I("tpw_B")},"0%")&"／"&TEXT({I("tpw_C")},"0%")&"、同業中位 P/S × rel_mult（Comparable 主腿）的基準假設下；加權目標價 "&TEXT(Val!B{VR["tp"]},"#,##0.0")&" 日圓，上檔空間 "&TEXT(Val!B{VR["up"]},"+0.0%;-0.0%")&"（現價 "&TEXT({I("px")},"#,##0.0")&"，"&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤，Yahoo Finance 日線，單一來源）；收支關卡："&Val!B{VR["gate_chk"]}&"。"')
put(RD, "A6", f'="重點觀察 1：加權目標價 "&TEXT(Val!B{VR["tp"]},"#,##0.0")&"＝DCF "&TEXT(Val!B{VR["tpdcf"]},"#,##0.0")&" × "&TEXT({I("w_dcf")},"0%")&"＋Comparable（P/S 主腿）"&TEXT(Val!B{VR["tpcomp"]},"#,##0.0")&" × "&TEXT(1-{I("w_dcf")},"0%")&"；情境 A／B／C 為 "&TEXT(Val!B{VR["t_A"]},"#,##0.0")&"／"&TEXT(Val!B{VR["t_B"]},"#,##0.0")&"／"&TEXT(Val!B{VR["t_C"]},"#,##0.0")&"。同業 P/S 為 Analogy，rel_mult 為 Derived，β 為兩來源平均的 Derived。若 P/S 主腿照前版扣非控制權益帳面，目標價為 "&TEXT(Val!B{VR["alt_tp"]},"#,##0.0")&"（"&TEXT(Val!B{VR["alt_up"]},"+0.0%;-0.0%")&"，"&Val!B{VR["alt_rt"]}&"）。"')
put(RD, "A7", f'="重點觀察 2：現價隱含 FY2028–FY2032 營業利益率 "&TEXT(RevDCF!B{RVR["m1"]},"0.0%")&"，模型情境 B 為 "&TEXT(RevDCF!B{RVR["m0"]},"0.0%")&"；DCF 的永續價值占 EV "&TEXT(Val!C{VR["tvsh"]},"0%")&"。"')
put(RD, "A8", f'="重點觀察 3：FY2032E AI 淨效果（營業利益）A／B／C＝"&TEXT(Val!B{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!C{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!D{VR["ai_B"]},"#,##0.0")&" 十億日圓；情境 B 推論成本 FY2032E "&TEXT(PL!{CL[9]}{PR["B"]["inf"]},"0.0")&" 十億日圓（占營收 "&TEXT(PL!{CL[9]}{PR["B"]["inf"]}/PL!{CL[9]}{PR["B"]["rev"]},"0.00%")&"）。"')
put(RD, "A9", f'="重點觀察 4：FY2026E 模型營收 "&TEXT(Recon!C{RCR["rev"]},"#,##0")&" 十億日圓，對公司上修後指引 "&TEXT(Recon!D{RCR["rev"]},"#,##0")&" 為 "&TEXT(Recon!E{RCR["rev"]},"+0.0%;-0.0%")&"；Commerce 差距 "&TEXT(Recon!E{RCR["com"]},"+0.0%;-0.0%")&"（模型 Commerce 成長為 Assumed）。"')
put(RD, "A10", f'="重點觀察 5：收支關卡（FY2026–FY2030 FCFF 扣稅後利息與股利）A／B／C＝"&TEXT(Val!B{VR["gate_A"]},"#,##0")&"／"&TEXT(Val!B{VR["fcf_gate"]},"#,##0")&"／"&TEXT(Val!B{VR["gate_C"]},"#,##0")&" 十億日圓；WACC "&TEXT(Val!B{VR["wacc"]},"0.00%")&"，永續成長率 "&TEXT(Val!B{VR["g"]},"0.0%")&"（標準規格預設 3%，本模型改 2%，見下）。"')
put(RD, "A11", f'="橫幅："&Val!B{VR["rec"]}&"；加權目標價 "&TEXT(Val!B{VR["tp"]},"#,##0")&" 日圓（上檔空間 "&TEXT(Val!B{VR["up"]},"+0.0%;-0.0%")&"，現價 "&TEXT({I("px")},"#,##0.0")&"）。三情境 AI 淨效果分化（分流、價格提升、AI Mode、Agent i 付費）；β 為兩來源平均但偏低，查詢量與 token 用量為 Assumed。市場共識目標價 "&TEXT({I("cons_tp")},"0")&"（"&TEXT({I("cons_date")},"yyyy-mm-dd")&"，已過期）。"')
put(RD, "A13", f'="情境分化依據：A／B／C 只在四個 AI 驅動分化——搜尋查詢分流占比（A "&TEXT({I("div_A")},"0%")&"／B "&TEXT({I("div_B")},"0%")&"／C "&TEXT({I("div_C")},"0%")&"，Assumed）、AI 轉換率帶動的價格提升（"&TEXT({I("lift_A")},"0%")&"／"&TEXT({I("lift_B")},"0%")&"／"&TEXT({I("lift_C")},"0%")&"）、官方帳號 AI Mode 增量（"&TEXT({I("aim_A")},"0%")&"／"&TEXT({I("aim_B")},"0%")&"／"&TEXT({I("aim_C")},"0%")&"）、Agent i 付費占比（"&TEXT({I("agp_A")},"0%")&"／"&TEXT({I("agp_B")},"0%")&"／"&TEXT({I("agp_C")},"0%")&"）。依據：公司只揭露 AI 功能使用者購前轉換 1.7 倍（非隨機對照）與 Agent i 計費起點，無量化 AI 營收，也無 token 量或代理任務量揭露；分化幅度為判斷，不是觀測值。其他分部成長三情境相同。"')
put(RD, "A14", f'="與標準規格的偏離：(1) 永續成長率用 "&TEXT({I("g_tv")},"0.0%")&"（標準預設 3%），因日本名目成長與 JGB 10 年期 "&TEXT({I("rf")},"0.00%")&" 下 3% 偏高；(2) β "&TEXT({I("beta")},"0.00")&" 為 StockAnalysis 0.62 與 Investing.com 0.65 平均後的 Blume 調整值，兩者相近但偏低；(3) 資產負債表取 2026-09-30，現價取 "&TEXT({I("px_date")},"yyyy-mm-dd")&"；(4) 非控制權益：DCF 腿以帳面 × "&TEXT({I("nci_mult")},"0.00")&" 倍（＝五家子公司少數股權市值 ÷ 帳面，Derived），P/S 主腿不扣；(5) 同業倍數為 Analogy：Comparable 主腿的同業現價 P/S 逾期 0 列，EV／EBITDA 對照列 11 列逾期（v0.3 未更新）、會計準則與租賃處理多未取得；相對倍數 rel_mult 取自 relmult_hist JSON（方法 v2）的 P/S／PSG 幾何平均（Derived），Comparable 主腿為 P/S（同口徑，G6）；(6) 現金流含 PayPay 銀行，只以營收增量比率估計營運資金，未模擬存放款；(7) 股數：封面發行股數 − 庫藏 ＋ 股票交付信託股（視同 RSU，沒收率 Assumed）＋ 選擇權等稀釋（FY2025 完全稀釋增加股數扣掉信託股，Derived）；(8) 淨債務含全部 IFRS 16 租賃負債（與 FCFF 資本支出含使用權資產一致），租賃負債 201.7 十億日圓；(9) 分部 EBITDA 率取 FY2025 公司調整後口徑（Interested-party），未取得最近四季分部值；(10) 上層持股：A Holdings 於 2026-03-31 持有 4,291.6 百萬股（62.39%），由 SoftBank 與 NAVER 各出資一半，NAVER 換算約 2,145.8 百萬股（31.2%）；NAVER 個股模型以同一股數計算這筆持股。"')
put(RD, "A15", "不適用：Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照（LY 不自建算力，只向模型商購買推論，推論成本讀 Tokenomics 快照的市場價名稱）；三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋；對帳中兩讀數目標價：不適用。")
put(RD, "A16", "已知限制：搜尋查詢量、ARPU、AI 營收、AI 推論成本金額、token 量與代理任務量、SBC、β、選擇權與信託股的拆分、最近四季分部 EBITDA 率、同業會計準則與租賃處理（多數）、FY2026–FY2027 營收與 EPS 共識均未找到（見 data/research_lycorp.md 第 9 節）；FY2023–FY2024 的搜尋、帳號、展示拆分絕對金額未找到，歷史拆分只有 FY2025；分部口徑跨年有重編斷點。")
put(RD, "A17", "共通必修 G2 十條落實：(1) 每任務 token 無公司揭露可校準，維持 Assumed 並標明；token 價格層級標 Analogy。(2) ptok 高案標上界，另列價格與成本聯動、模型路由兩個組合案例。(3) 營業利益率基準＝FY2026 推算值後持平，營業成本率持平於最近四季。(4) 股數以封面為主來源，含信託股與選擇權庫藏股法欄位。(5) 淨債務口徑明寫。(6) Comparable 倍數為同業 TTM 倍數 × 目標日 TTM 分部 EBITDA，列同業準則與逾期，並揭露現行倍數 ÷ 中位數。(7) Val 頁有估值評等、入不敷出判定用、投資建議三列。(8) 日期、指引、落差歸因由公式組字。(9) 反解寫在 Recon。(10) 逾期標示在 Peers 與 Val。")
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "搜尋基礎成長、分流占比、價格提升", "搜尋廣告（基礎＋侵蝕＋增量）", "分流↑→搜尋營收↓；價格提升↑→營收↑"),
       ("In→PL", "帳號廣告成長、AI Mode 增量", "帳號廣告", "AI Mode↑→帳號廣告↑"),
       ("In→PL", "Agent i 使用者、付費占比、月費、廣告 ARPU", "Agent i 訂閱與廣告營收", "使用者×付費占比×月費"),
       ("In→PL", "Agent i 互動次數、任務倍數、token 價格（Tokenomics）、匯率", "推論成本（Agent i、搜尋 AI 回答）", "用量↑或單價↑→成本↑，計入營業成本"),
       ("PL→DCF", "營業利益、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、分部倍數", "DCF 目標價、分部加總目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A28", "市場資料日期、失效條件與風險登錄", BOLD)
put(RD, "A29", f'="市場資料日期：現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤（{PXF}，Yahoo Finance 日線，單一來源）；JGB 10 年 "&TEXT({I("rf")},"0.00%")&"（財務省 jgbcme.csv，"&TEXT({I("rf_date")},"yyyy-mm-dd")&"，"&Val!C{VR["o_rf"]}&"）；共識目標價 "&TEXT({I("cons_date")},"yyyy-mm-dd")&"（"&Val!C{VR["o_cons"]}&"）；同業現價 P/S 價格日 "&TEXT(MIN(Peers!$D$33:$D$43),"yyyy-mm-dd")&"（逾期 "&COUNTIF(Peers!$E$33:$E$43,"逾期")&" 列）；同業 EV／EBITDA（對照列，v0.3 未更新）資料日 "&TEXT(MIN(Peers!$I$4:$I$14),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Peers!$I$4:$I$14),"yyyy-mm-dd")&"（"&Val!C{VR["o_peer"]}&"）；本公司 TTM EBITDA 資料日 "&TEXT({I("ly_eb_date")},"yyyy-mm-dd")&"（"&Val!C{VR["o_ly"]}&"）。"')
put(RD, "A30", "主要失效條件", BOLD)
put(RD, "A31", f'="(1) 搜尋廣告 YoY 再度明顯低於 −5%（Q2 為 −1.7%）而 AI 計費營收仍無揭露：情境 C 的分流假設需上調。(2) Agent i 付費方案價格與付費人數公布後與 Assumed 區間（"&TEXT(In!D{INR["ag_price"]},"#,##0")&"–"&TEXT(In!F{INR["ag_price"]},"#,##0")&" 日圓／月）顯著不同。(3) PayPay 與 ASKUL 利益率偏離指引。(4) 同業倍數逾期列更新後，分部加總重算。"')
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("AI 代理繞過 LY 平台（ChatGPT Apps、Gemini）", "是（情境分流）", "Yahoo!購物已對應 Apps in ChatGPT（2026-05-21）", "搜尋廣告 YoY、帳號廣告成長"),
         ("推論成本上升", "是", "讀 Tokenomics 市場價；高案 Sol 級", "Agent i 使用者與互動次數"),
         ("ASKUL 網路攻擊後遺與 Kakaku.com 收購", "否（未入模型）", "Kakaku.com 公開收購未入模型：買付人為 Bain 側的 BCPE Blitz Cayman, L.P.，其公開買付截至 2026-11-12 尚未開始；LY 為上層持股公司的出資人（經濟持分 49.9%、表決權 0%），出資金額與會計處理公司未揭露，未交割故不入模；原稿「約 690bn、與 Bain 各約 50%」已更正（690.0bn 是 2026-07-29 價位的買付總對價，不是 LY 出資額）。ASKUL 以 Commerce 成長帶過", "EQT 側公開買付結果（董事會 2026-12-11 已改為建議應募 EQT 側）、LY 出資額與會計處理揭露、ASKUL 調整後 EBITDA、淨槓桿 1.94 倍"),
         ("PayPay 銀行與信用成本", "否", "FCFF 不含銀行存放款", "PayPay 銀行放款餘額、PayPay 調整後 EBITDA"),
         ("匯率", "只影響推論成本", "收入皆日圓", "USD／JPY")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A42", f'="合理性關卡診斷（G3 第 3 條）：DCF 目標價 ÷ 現價 "&TEXT(Val!B{VR["z_dcf"]},"0.00")&"、三情境最小 EV "&TEXT(Val!B{VR["z_ev"]},"#,##0")&" 十億日圓、投資建議 "&Val!B{VR["rec"]}&"、FY2026E 營收對指引差距 "&TEXT(Val!B{VR["z_rev"]},"+0.0%;-0.0%")&"，均未觸發。觸發項：FY2026E EBITDA 對公司調整後 EBITDA 指引差距 "&TEXT(Val!B{VR["z_ebt"]},"+0.0%;-0.0%")&"（模型 "&TEXT(Recon!C{RCR["ebitda"]},"#,##0")&"、指引 "&TEXT(Recon!D{RCR["ebitda"]},"#,##0")&" 十億日圓）。診斷：(a) 基準營業利益率 "&TEXT({I("opm26")},"0.0%")&" 低於 H1 FY2026 實績 "&TEXT({I("h1_oi")}/{I("h1_rev")},"0.0%")&"，因為下半年照去年的季節性計；(b) 公司調整後 EBITDA 加回一次性項目與股票薪酬等，與營業利益加折舊攤銷口徑不同；(c) 營收差距小，不是主因。結論：差距來自下半年季節性假設與口徑差異，是經濟判斷而非建模錯誤（公式、單位與分部合計已核對）；營業利益率的影響見 Sens 與 Recon 反解，EPS 差距同源並含 IFRS 與調整後口徑。"')
put(RD, "A43", f'="相對倍數（G5 第 1 條）：Media "&TEXT({I("rel_media")},"0.00")&"、Commerce "&TEXT({I("rel_com")},"0.00")&"、Strategic "&TEXT({I("rel_str")},"0.00")&"（P/S 與 PSG 讀數幾何平均；Media 兩讀數 "&TEXT(Peers!B25,"0.00")&"／"&TEXT(Peers!C25,"0.00")&"，Commerce "&TEXT(Peers!B26,"0.00")&"／"&TEXT(Peers!C26,"0.00")&"，Strategic "&TEXT(Peers!B27,"0.00")&"／"&TEXT(Peers!C27,"0.00")&"）。本公司 Comparable 主腿為 P/S，與 P/S／PSG 相對值同口徑（G6）。"&IF(Peers!F27="是","Strategic 兩讀數差異 "&TEXT(Peers!E27,"0%")&" 大於 30%：原因是本公司 TTM 營收成長 "&TEXT(Peers!H27,"0.0%")&" 對 Strategic 同業中位 "&TEXT(Peers!I27,"0.0%")&"，成長比 "&TEXT(Peers!G27,"0.00")&" 使 PSG 讀數（"&TEXT(Peers!C27,"0.00")&"）遠高於 P/S 讀數（"&TEXT(Peers!B27,"0.00")&"）；Strategic 同業只有 3 家（Rakuten、PayPal、Block），結論偏不穩，已在 Sens 列 ps_only 與 psg_only。","")&IF(Peers!F25="是","Media 兩讀數差異大於 30%。","")&IF(Peers!F26="是","Commerce 兩讀數差異大於 30%。","")')
put(RD, "A40", f"工作表：README／In／Q／PL／DCF／Val／Peers／RevDCF／Recon／Sens／Sources。成品 dist/<日期>_LY個股模型_v{VER}.xlsx 與 .html。")
put(RD, "A41", f'="DCF 與 Comparable 落差歸因（情境 B）：Comparable（P/S 主腿）"&TEXT(Val!C{VR["pm_ps"]},"#,##0.0")&" − DCF "&TEXT(Val!C{VR["dcf12"]},"#,##0.0")&" ＝ "&TEXT(Val!B{VR["g_tot"]},"+#,##0.0;-#,##0.0")&" 日圓／股：倍數 "&TEXT(Val!B{VR["g_mult"]},"+#,##0.0;-#,##0.0")&"、槓桿 "&TEXT(Val!B{VR["g_lev"]},"+#,##0.0;-#,##0.0")&"、時點 "&TEXT(Val!B{VR["g_time"]},"+#,##0.0;-#,##0.0")&"、股票薪酬 未取得（LY 不揭露 SBC）。P/S 主腿使用加權 P/S "&TEXT(Val!B{VR["g_sum"]},"0.00")&" 倍（含 rel_mult），DCF 隱含 "&TEXT(Val!B{VR["g_imp"]},"0.00")&" 倍；本公司現行 P/S "&TEXT(Val!B{VR["c_ps"]},"0.00")&" 倍 ÷ 同業原始加權中位 "&TEXT(Val!B{VR["c_psp"]},"0.00")&" 倍＝"&TEXT(Val!B{VR["c_ratio"]},"0.00")&"，主腿採用 P/S 對現行的隱含重估 "&TEXT(Val!B{VR["c_rr"]},"+0%;-0%")&"。"')
put(RD, "A44", f'="Comparable 口徑（G6）：主腿改為 P/S，是為了與 P/S／PSG 相對值（已含利潤率差）同口徑；EV／EBITDA 加總降為對照列，不進加權：rel_mult＝1.00 讀數 "&TEXT(Val!B{VR["tpeb1"]},"#,##0.0")&"、乘本公司現行相對值（"&TEXT(Val!B{VR["c_ratio_eb"]},"0.00")&"）讀數 "&TEXT(Val!B{VR["tpeb2"]},"#,##0.0")&" 日圓，對照主腿 "&TEXT(Val!B{VR["tpcomp"]},"#,##0.0")&" 日圓。P/S 以市值為分子，主腿結果已是母公司股東的價值，不扣淨債務，也不扣非控制權益。同業 P/S 取 "&TEXT(DATE({PS_ASOF.year},{PS_ASOF.month},{PS_ASOF.day}),"yyyy-mm-dd")&" 現價（非該日者標逾期，最舊價格日 "&TEXT(MIN(Peers!$D$33:$D$43),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Peers!$E$33:$E$43,"逾期")&" 列）。分部營收只含 Media、Commerce、Strategic，Other 與 Adjustments 淨額小，未計。"')
put(RD, "A45", "Kakaku.com 公開收購：未入模型。最新進展：Kakaku.com 董事會於 2026-12-11 改為建議股東應募 EQT 側（每股 3,750 日圓），並終止對 Bain 與 LY 方案的檢討（sbbit.jp 2026-12 報導，第二來源，網址見資料夾 README；EQT 側買付期間據非官方整理延到 2026-12-28，未取得公司公告原文），LY 參與的方案很可能不成。以下為先前紀錄（2026-11-24 重查，公司公告為主來源；細節與等級見 data/research_lycorp.md 第 5、8、9 節與 data/facts_lycorp.csv）。事實：公開買付人是 Bain 側的 BCPE Blitz Cayman, L.P.（LY 不是買付人）；LY 於買付成立後、決済前對其上層 BCPE Blitz Intermediate Holdings Cayman, L.P. 出資，經濟持分 Bain Capital 50.1%／LY 49.9%，表決權 100%／0%（LY 持無表決權股，附轉換請求權）；Bain 側價格 2026-07-29 為 3,520 日圓（KDDI 不應募契約成立為 3,640）、2026-09-16 為 3,597（3,720）、2026-10-26 為 3,700（3,720）；2026-11-12 的 3,700 日圓是對手 Kamgras 1（EQT 側）由 3,683 調升，不是 Bain 側調價；Bain 側公開買付截至 2026-11-12 尚未開始，Kamgras 1 的公開買付期間至 2026-11-26。LY 出資金額與連結或持分法處理公司未揭露（未找到）；公告只列買付資金含銀行融資上限 2,700 億日圓（SPV 層）與 3 年後買權／賣權（公司估價款最大約 6,000 億日圓，Interested-party）。舊稿「約 690bn、與 Bain 各約 50%」已更正：690.0bn 是 2026-07-29 價位的公開買付總對價（LY 簡報），不是 LY 出資額；各約 50% 是經濟持分，不是出資比例。未入模型理由：未交割、買付尚未開始、LY 出資額與會計處理未揭露，證據邊界外不給點值。若交割，方向（不給點值）：淨債務上升（出資現金流出；若併入報表則 SPV 借款併入，賣權若認列為負債亦增加）；非控制權益：若連結則新增（Bain 持分），若持分法則無；合併營收：若連結則增加 Kakaku.com 營收，若持分法則不變、改列持分損益。重判觸發：Bain 側公開買付開始或成立、LY 揭露出資額或會計處理、Kamgras 1 結果公布。")
# 評等與方向由公式依現價算，不寫死（2026-12-24：換價後評等已是買進，舊句仍寫「維持中立」）
_RT = 'IF(Val!B%d>0.5,"強力買進",IF(Val!B%d>0.25,"買進",IF(Val!B%d>=-0.25,"中立",IF(Val!B%d>=-0.5,"放空","強力放空"))))' % ((VR["up"],) * 4)
_BUY = f'(Val!B{VR["up"]}>0.25)'
put(RD, "A46", f'="評等邊界（G14）：加權目標價上檔空間 "&TEXT(Val!B{VR["up"]},"+0.0%;-0.0%")&"，評等"&{_RT}&"；買進門檻是目標價 "&TEXT({I("px")}*1.25,"#,##0.0")&" 日圓（現 "&TEXT(Val!B{VR["tp"]},"#,##0.0")&"），"&IF({_BUY},"目標價比門檻高 ","目標價比門檻低 ")&TEXT(ABS(Val!B{VR["tp"]}/({I("px")}*1.25)-1),"0.0%")&"。Sens 單一案例中評等與基準不同者 "&(COUNTA(Sens!$J$4:$J${SE_END})-COUNTIF(Sens!$J$4:$J${SE_END},{_RT}))&" 個（β、ERP、營業利益率、rel_mult、同業 P/S 等輸入單獨取高低值）。"&IF({_BUY},"評等會變回中立的條件：目標價跌破上列門檻，例如同業 P/S 或 rel_mult 下移、營業利益率低於假設，或股價先漲。","評等會變成買進的條件：目標價升到上列門檻以上，例如同業 P/S 或 rel_mult 上移，或營業利益率高於假設。")&"重判觸發點：FY2026 Q3 決算（2027-02-04）、同業現價 P/S 換價。"')
for rr_ in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 29, 31, 41, 42, 43, 44, 46):
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

# Sources
SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "data/facts_lycorp.csv（304 列）、data/research_lycorp.md"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.6.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方報告", "LY Corporation 決算短信（FY2021–FY2026 Q2）與簡報；URL 見 facts_lycorp.csv 出處欄"), ("現價、匯率、JGB", f"software_ai/data/px/{PXF}（Yahoo Finance 日線收盤）、software_ai/data/market_params_{PX.DATE}.json（財務省 JGB 10 年）"), ("同業 P/S 與相對倍數", f"software_ai/data/relmult_hist/out/{PPF}、software_ai/data/relmult_hist/out/lycorp.json（方法 {RM_METHOD}）"), ("同業 EV／EBITDA（對照列）", "stockanalysis.com 各公司 statistics 頁（Peers 頁逐列資料日；v0.3 未更新）"),
                              ("共識", "kabuyoho.jp（2026-09-08，過期）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

# 輔助：匯出列號供 HTML 產生器使用
ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS,
          "SE_BID": SE_BID, "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HR, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "PEERS_N": len(PEERS),
          "SENS_DEF": [(k, s_, str(v)) for k, s_, v, _ in SENS_DEF], "IN_LAST": IN_LAST}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def _split_literals(v, n=200):
    """G11-8：公式內字串常值不得超過 255 字元：超過者拆成多段，以 "&" 串接（每段 ≤ n）。"""
    def f(m):
        t = m.group(1)
        if len(t) <= 250: return m.group(0)
        parts = [t[i:i + n] for i in range(0, len(t), n)]
        return '"' + '"&"'.join(parts) + '"'
    return re.sub(r'"((?:[^"]|"")*)"', f, v)


for _ws in wb:
    for _row in _ws.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and _c.value.startswith("=") and len(_c.value) > 250:
                _c.value = _split_literals(_c.value)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
