#!/usr/bin/env python3
"""美團（港交所 3690）個股模型 v0.1：命題（補貼戰後核心本地商業利益率恢復路徑＋AI 代理分流與自用 AI）＋官方分部（核心本地商業、新業務）→ 損益 → DCF／P/S 主腿 → 目標價（港元）。

用法：
  python3 software_ai/meituan/build_meituan.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_meituan.py 逐案整本重算用）
本版未預設投資觀點（工作單 G 節）。金額＝百萬人民幣（IFRS，會計年度＝曆年），每股值先以人民幣算、再以 In 頁港元兌人民幣轉為港元；除非另註。
歷史數字取自 facts_meituan.py（同一份資料寫出 data/facts_meituan.csv）。寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。
樣板：software_ai/kuaishou/（中國網路平台、港股、人民幣），參照 software_ai/tencent/；與樣板的差異見 README.md。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_meituan as FN  # noqa: E402

VER = "0.2"
VDATE = os.environ.get("VDATE", "20261224")
PXDATE = FN.PXDATE            # 現價日＝data/px/closes_<日期>.csv 的價格日（G14：不寫死）
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 19)   # 財報實績：最新季度為 3Q26（2026-11-27 公布）；截至 2026-12-19 無新季度實績
BUILDDATE = datetime.date(2026, 12, 19)
FYE26 = datetime.date(2026, 12, 31)
OUTNAME = f"{VDATE}_美團個股模型_v{VER}"

args = sys.argv[1:]
OUT = args[0]
SENS = json.load(open(args[args.index("--sens") + 1], encoding="utf-8")) if "--sens" in args else None
OVR = {}
for i, a in enumerate(args):
    if a == "--set":
        k, v = args[i + 1].split("=", 1)
        try:
            OVR[k] = float(v)
        except ValueError:
            OVR[k] = datetime.date.fromisoformat(v)

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAP = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json"), encoding="utf-8"))
TKV = SNAP["source"]["version"]
TKI = SNAP["items"]
RMG = FN.RMG     # software_ai/data/relmult_hist/out/meituan.json（方法 v2）groups.all，建置時直接讀
PSP = FN.PSP     # software_ai/data/relmult_hist/out/peer_ps_<現價日>_meituan.json
RF = FN.PXRF
RFHK = FN.PXRF_HK
tk_p1 = TKI["IF_FullCostDefault_Luna"]["values"]["GB300 NVL72"]["基準"]
tk_p2 = TKI["IF_FullCostDefault_Terra"]["values"]["GB300 NVL72"]["基準"]
_tf, _tc, _td = (TKI[k]["values"][0] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"))
tk_tok = _tf + _tc + _td
tk_p3 = (TKI["IF_PriceFresh_Terra"]["values"] * _tf + TKI["IF_PriceCached_Terra"]["values"] * _tc + TKI["IF_PriceOut_Terra"]["values"] * _td) / tk_tok
tk_mult2 = TKI["IF_TaskTokMult"]["values"][1]

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "Hist", "PL", "DCF", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
C0 = 3
CL = [L(C0 + i) for i in range(10)]  # C..L；j=0..9 ＝ FY2023..FY2032；j=3 ＝ FY2026E


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


# ---- 事實序列與衍生常數（Python 端只用來設敏感度低／高值與說明，不進主模型公式）----
QD = FN.QDATA
def qsum(k, a, b): return sum(QD[k][a:b])
TTM = lambda k: qsum(k, 3, 7)                 # 4Q25–3Q26
YOY3 = {k: QD[k][6] / QD[k][2] - 1 for k in ("clc_rev", "ni_rev")}
M3 = {"clc": QD["clc_oi"][6] / QD["clc_rev"][6], "ni": QD["ni_oi"][6] / QD["ni_rev"][6]}
UNAX_TTM = (TTM("una_oi") - TTM("ogain")) / TTM("rev")
COGS_PCT = TTM("cogs") / TTM("rev")
FIN_NET = TTM("fin_inc") + TTM("fin_cost") + TTM("eqm")
SBC_PCT = TTM("sbc") / TTM("rev")
MK_FY25 = FN.YDATA["y_mkt"][1][2] / FN.YDATA["y_clc"][1][2]

# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    if tag == "Interested-party" and not note: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):  # 單點事實（facts_meituan.SINGLE）
    return FN.SINGLE[key]


SNAPSRC = "data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0，import_tokenomics.py --check 通過）"
D3, D2, DFY = FN.DOC["3Q26"], FN.DOC["2Q26"], FN.DOC["FY25"]
# Q 頁列號（先於 In 頁決定，In 公式引用）
QKEYS_ORDER = ["rev", "clc_rev", "ni_rev", "clc_oi", "ni_oi", "una_oi", "ogain", "una_x", "ebit_x", "oi", "clc_m", "ni_m", "cogs", "sm", "rd", "ga",
               "fin_inc", "fin_cost", "eqm", "fin", "pbt", "tax", "ni", "sbc", "dep", "amort", "da", "adj_ebitda", "r_deliv", "r_merch", "r_prod", "r_oth"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW
# Q 頁欄：D..J＝1Q25..3Q26；K＝FY2025；L＝9M26；M＝近四季；N＝Q4 26E；O＝FY2026E
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}
cQ = [L(4 + i) for i in range(7)]   # D E F G H I J
q1_25, q2_25, q3_25, q4_25, q1_26, q2_26, q3_26 = cQ

sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝3Q26，2026-11-27 公布；截至 2026-12-19 無新季度實績）", "日期", None, DATADATE, None, "Derived", "最新季度實績 3Q26 業績公告（HKEX 2026-11-27）；2026-12-19 前查無新季度實績")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", "Yahoo Finance（GitHub Actions）日線收盤的價格日")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "3Q26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "曆年制")
inp("px", f"現價（{PXD} 收盤，港元）", "港元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源；建置時讀資料檔、不寫死", "0.00")
inp("fxh", f"港元兌人民幣（1 人民幣折合港元；{FN.PXUSDHKD['date']} 收盤交叉）", "港元/人民幣", 1.14, sg("fxh")[1], 1.20, "Derived", sg("fxh")[4] + "；" + sg("fxh")[5], "目標價由人民幣換算港元：只影響港元表示。低／高＝約 ±2.5%", "0.0000")
inp("fxu", f"人民幣兌美元（1 美元折合人民幣；{FN.PXUSDCNY['date']} 收盤）", "人民幣/US$", 6.4, sg("fxu")[1], 7.2, "Verified", sg("fxu")[5], "只換算 Tokenomics 美元計價的推論成本", "0.0000")
inp("sh_b", "已發行 B 類股份（2026-11 月底，HKEX 月報表）", "百萬股", None, 5596.360975, None, "Verified", sg("sh_b")[5] + "；" + sg("sh_b")[4], "", "#,##0.000")
inp("sh_a", "A 類股份（2025 年報最後實際可行日期；只會轉為 B 類，總數不變）", "百萬股", None, 579.152986, None, "Verified", sg("sh_a")[5] + "；" + sg("sh_a")[4], "", "#,##0.000")
inp("bb_pend", "回購待註銷 B 類股份（2026-06 回購）", "百萬股", None, 2.9248, None, "Verified", sg("bb_pend")[5] + "；" + sg("bb_pend")[4], "月報表列為已發行；待註銷，故扣除", "#,##0.000")
inp("dil", "稀釋係數（最近一個獲利期攤薄調整股數 ÷ 加權基本股數；公司庫藏股法結果）", "%", 0.010, 0.016, 0.025, "Derived",
    "FY2024 攤薄 6,225.689 − 基本 6,125.058＝100.6（1.64%，" + DFY + "）；1H25 93.6 ÷ 6,061.0＝1.54%（" + D2 + "）；1H26 與 FY2025 為虧損期、攤薄＝基本，不可用。低＝1.0%、高＝2.5%",
    "DCF 規格 3a：RSU 與購股權明細未取得（未找到）→ 以最近獲利期稀釋比例套用到期末股數（Derived）；可轉債轉換價 431.24 港元遠高於現價，不計股數", "0.00%")
inp("sh_out", "流通股數（B 類＋A 類 − 回購待註銷）", "百萬股", None, "=@sh_b@+@sh_a@-@bb_pend@", None, "Derived", "上列三項；StockAnalysis 統計頁 6.17B 一致", "", "#,##0.000")
inp("sh_ps", "同業比較用股數（基本流通股）", "百萬股", None, "=@sh_out@", None, "Derived", "同業 P/S 與歷史相對倍數的市值都用基本流通股，反推本公司每股也要除以同一種股數（2026-12-24 改；原本除以稀釋股數，低估約 1.6%）", "", "#,##0.000")
inp("sh_val", "評價日完全稀釋股數", "百萬股", None, "=@sh_out@*(1+@dil@)", None, "Derived", "流通股 x（1＋稀釋係數）", "", "#,##0.000")
inp("cash_c", "現金及現金等價物（2026-09-30）", "百萬人民幣", None, 104143.179, None, "Verified", D3 + "；簡明合併財務狀況表", "", "#,##0")
inp("st_inv", "短期理財投資", "百萬人民幣", None, 53384.193, None, "Verified", D3, "", "#,##0")
inp("lt_inv", "長期理財投資", "百萬人民幣", None, 76.995, None, "Verified", D3, "", "#,##0")
inp("cash_like", "類現金合計（現金＋短期與長期理財投資；不含受限制現金 27,156）", "百萬人民幣", None, "=@cash_c@+@st_inv@+@lt_inv@", None, "Derived", "上列三項相加；受限制現金（多為支付業務客戶備付金）依 DCF 規格 3a 排除", "", "#,##0")
inp("fvtpl", "其他金融投資（以公允價值計量且變動計入損益，非流動）", "百萬人民幣", None, 28306.102, None, "Verified", D3, "", "#,##0")
inp("fvoci", "其他金融投資（以公允價值計量且變動計入其他綜合收益）", "百萬人民幣", None, 24991.866, None, "Verified", D3, "3Q26 智譜（Z.AI）與宇樹公允價值變動使其他綜合收益減 12.2 十億（公告）", "#,##0")
inp("eqinv", "按權益法入賬之投資（帳面）", "百萬人民幣", None, 14543.557, None, "Verified", D3, "帳面不等於可變現價值", "#,##0")
inp("inv_v", "非營業投資合計（上列三項）", "百萬人民幣", None, "=@fvtpl@+@fvoci@+@eqinv@", None, "Derived", "DCF 規格 3a：非營業權益投資計入；組成見上列", "", "#,##0")
inp("fv_hc", "非營業投資估值係數（相對帳面）", "倍", 0.6, 0.8, 1.0, "Assumed", "上市部分以公允價值、非上市為第三層與權益法帳面；變現折價無揭露", "低案 0.6、高案＝帳面", "0.00")
inp("bor", "借款（非流動 25,091.1＋流動 8,660.6）", "百萬人民幣", None, 33751.650, None, "Verified", D3, "帳面值；本金未逐筆查（未找到），帳面近似本金", "#,##0")
inp("notes", "應付票據（非流動 45,544.9＋流動 584.0）", "百萬人民幣", None, 46128.921, None, "Verified", D3 + "；" + sg("notes")[4], "帳面值；2027、2028 可轉債期末餘額未讀到（年報稱已部分贖回），若仍在外應含在本列", "#,##0")
inp("debt0", "有息負債（借款＋應付票據）", "百萬人民幣", None, "=@bor@+@notes@", None, "Derived", "上列兩項", "", "#,##0")
inp("lease", "租賃負債（IFRS 16，流動＋非流動）", "百萬人民幣", None, 8086.964, None, "Verified", D3, "DCF 規格 3a：租賃全額；IFRS 下使用權資產折舊在經營利潤內、租賃利息在財務成本，故列債務與 FCFF 口徑一致", "#,##0")
inp("lease_in", "租賃負債是否列入淨債務（0＝否；1＝是）", "旗標", 0, 1, None, "Assumed", "DCF 規格 3a 預設全額計入；低案＝不計", "", "0")
inp("nci_v", "非控制性權益（帳面，2026-09-30；負值）", "百萬人民幣", None, -57.314, None, "Verified", D3, "只在 DCF 股權橋扣一次；P/S 主腿是市值口徑、已不含非控制性權益，不再扣（2026-12-24 改）", "#,##0.0")

inp("rcash", "受限制現金（2026-09-30；不計入類現金）", "百萬人民幣", None, sg("rcash")[1], None, "Verified", D3, "多為支付業務客戶備付金", "#,##0")
inp("pay_m", "應付商家款項（2026-09-30）", "百萬人民幣", None, sg("pay_m")[1], None, "Verified", D3, "", "#,##0")
inp("adv_u", "交易用戶預付款（2026-09-30）", "百萬人民幣", None, sg("adv_u")[1], None, "Verified", D3, "", "#,##0")
inp("flt_in", "商家與用戶款項扣減旗標（1＝應付商家款＋交易用戶預付款 − 受限制現金 自類現金扣除；0＝視為營運負債）", "旗標", 0, 1, None, "Assumed", "DCF 標準規格 3a（客戶預付款屬類債務，自現金扣除）；與拼多多 v0.2 同口徑", "v0.2 起；低案＝不扣", "0")

sec("B. 營收：核心本地商業（外賣、閃購、到店酒旅）與新業務（小象超市、Keeta 海外等）")
inp("g_q4clc", "核心本地商業 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["clc_rev"] - 0.05, f"=Q!{q3_26}{Qr['clc_rev']}/Q!{q3_25}{Qr['clc_rev']}-1", YOY3["clc_rev"] + 0.03, "Derived",
    "3Q26 核心本地商業營收 78,282 對 3Q25 67,021（Q 頁）；4Q25 基期 64,835 受補貼壓低（用戶激勵自營收扣除）", "低／高＝−5／+3 個百分點", "0.0%")
inp("clc_g27", "核心本地商業營收年增：FY2027", "%", 0.06, 0.10, 0.14, "Assumed", "FY2024 +20.9%、FY2025 +4.2%（補貼自營收扣除）、9M26 +9.1%、3Q26 +16.8%（Q 頁、Hist 頁）；共識 FY2027 合併營收 472.45 十億（Interested-party，只作參照）", "", "0.0%")
inp("clc_g32", "核心本地商業營收年增：FY2032（FY2027 起線性）", "%", 0.03, 0.06, 0.08, "Assumed", "無證據；中國名目消費成長約中個位數", "", "0.0%")
inp("g_q4ni", "新業務 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["ni_rev"] - 0.08, f"=Q!{q3_26}{Qr['ni_rev']}/Q!{q3_25}{Qr['ni_rev']}-1", YOY3["ni_rev"] + 0.05, "Derived", "3Q26 新業務 37,273 對 3Q25 28,041（商品銷售年增 48.6%）", "", "0.0%")
inp("ni_g27", "新業務營收年增：FY2027", "%", 0.12, 0.20, 0.28, "Assumed", "FY2024 +25.1%、FY2025 +19.1%、3Q26 +32.9%（小象超市擴到 85 城、Keeta 沙烏地與巴西）", "", "0.0%")
inp("ni_g32", "新業務營收年增：FY2032（FY2027 起線性）", "%", 0.04, 0.08, 0.12, "Assumed", "無證據", "", "0.0%")

sec("C. 首要承重：補貼戰後核心本地商業經營利潤率路徑（情境；FY2027 → FY2029 起持平）")
inp("m_q4clc", "核心本地商業 Q4 26E 經營利潤率", "%", 0.05, f"=Q!{q3_26}{Qr['clc_oi']}/Q!{q3_26}{Qr['clc_rev']}", 0.09, "Derived",
    "3Q26 7.3%、2Q26 7.9%、1Q26 −3.2%（Q 頁）；管理層：配送成本冬季與年底仍有季節性壓力，外賣單位經濟 4Q 較 2Q、3Q 明顯改善（Interested-party，無數值）；基準＝3Q26 實績持平（v0.2 改；v0.1 為 5%，低於上季實績又與管理層說法相反，沒有依據）；低案 5%、高案 9%", "4Q25 為 −15.5%（補貼高峰）", "0.0%")
inp("mc27_A", "情境 A：核心本地商業經營利潤率 FY2027", "%", None, 0.12, None, "Assumed", "無證據；A＝競爭者補貼持續退坡（阿里 9 月季銷售及市場費用年減 37.8%、京東新業務虧損 9.6 十億 vs 上年 15.7 十億），利潤率快速回升", "", "0.0%")
inp("mc27_B", "情境 B：同上", "%", None, 0.09, None, "Assumed", "同上；基準＝較 2Q26／3Q26（7.9%／7.3%）溫和回升", "", "0.0%")
inp("mc27_C", "情境 C：同上", "%", None, 0.06, None, "Assumed", "同上；C＝補貼戰再起或騎手社保成本未轉嫁", "", "0.0%")
inp("mcT_A", "情境 A：核心本地商業經營利潤率 FY2029 起（長期）", "%", None, 0.18, None, "Assumed", "補貼戰前 FY2023 18.7%、FY2024 20.9%（Hist 頁）；A＝回到戰前約 9 成（騎手社保與職業傷害保險為永久成本，金額未揭露）", "", "0.0%")
inp("mcT_B", "情境 B：同上", "%", None, 0.14, None, "Assumed", "同上；基準＝戰前約 2/3：阿里目標 FY2029（2028-04 至 2029-03）即時零售轉盈、明年虧損減半（Interested-party）→ 競爭不歸零", "華興證券估 3Q26 外賣每單經營利潤約 0.11 元、管理層長期目標每單 1 元（Interested-party）", "0.0%")
inp("mcT_C", "情境 C：同上", "%", None, 0.09, None, "Assumed", "同上；C＝三強長期分食、利潤率停在 2Q26／3Q26 水準略上", "", "0.0%")
inp("mc_adj", "核心本地商業長期利潤率平移（三情境 FY2027 起同加；敏感度與反解用）", "pt", -0.03, 0.0, 0.03, "Assumed", "首要承重變數的單一參數敏感度；基準 0", "", "0.0%")
inp("m_q4ni", "新業務 Q4 26E 經營利潤率（＝3Q26 持平）", "%", -0.06, f"=Q!{q3_26}{Qr['ni_oi']}/Q!{q3_26}{Qr['ni_rev']}", -0.02, "Derived", "3Q26 −3.5%、2Q26 −5.3%、4Q25 −17.1%（Q 頁）", "", "0.0%")
inp("mn27_A", "情境 A：新業務經營利潤率 FY2027", "%", None, 0.0, None, "Assumed", "無證據；沙烏地 Keeta 3Q26 全季獲利（Interested-party）", "", "0.0%")
inp("mn27_B", "情境 B：同上", "%", None, -0.02, None, "Assumed", "同上；基準", "", "0.0%")
inp("mn27_C", "情境 C：同上", "%", None, -0.05, None, "Assumed", "同上；C＝巴西與新市場投入擴大", "", "0.0%")
inp("mnT_A", "情境 A：新業務經營利潤率 FY2030 起", "%", None, 0.06, None, "Assumed", "無證據；FY2023 −28.9%、FY2024 −8.3%、FY2025 −9.7%（Hist 頁）", "", "0.0%")
inp("mnT_B", "情境 B：同上", "%", None, 0.03, None, "Assumed", "同上；基準", "", "0.0%")
inp("mnT_C", "情境 C：同上", "%", None, -0.01, None, "Assumed", "同上", "", "0.0%")
inp("u_pct", "未分配項目（不含其他利得）占營收（近四季；含股票薪酬與收購無形資產攤銷）", "%", UNAX_TTM * 1.2, f"=Q!M{Qr['una_x']}/Q!M{Qr['rev']}", UNAX_TTM * 0.8, "Derived", "近四季（未分配項目 − 其他利得）÷ 營收（Q 頁）；FY2024 −3.5%", "負值＝費用", "0.00%")

sec("D. 次承重：AI 代理分流（侵蝕）與自用 AI（增量、降本）；推論成本只讀 Tokenomics 快照")
inp("mk", "在線營銷收入占核心本地商業營收（FY2025）", "%", None, MK_FY25, None, "Derived", "FY2025 在線營銷服務 51,920 ÷ 核心本地商業 260,826（Hist 頁；2026 起公告改併入商家服務、不再單列）", "在線營銷大部分屬核心本地商業（假設全數）", "0.0%")
inp("s26", "FY2026 經 AI 商家工具（CatPaw／妙手、小團）帶動的營銷消耗占比", "%", 0.05, 0.10, 0.20, "Assumed", "AI 商家經營工作台服務逾 200 萬商家（3Q26 電話會議，Interested-party）；消耗金額未揭露（未找到）", "只作 FY2026 校準年的分解，不改變 FY2026 營收", "0.0%")
inp("sai_A", "情境 A：FY2032 AI 工具帶動營銷消耗占比", "%", None, 0.50, None, "Assumed", "無證據", "", "0%")
inp("sai_B", "情境 B：同上", "%", None, 0.40, None, "Assumed", "同上；基準", "", "0%")
inp("sai_C", "情境 C：同上", "%", None, 0.30, None, "Assumed", "同上", "", "0%")
inp("rai_A", "情境 A：AI 帶動消耗的單位營收相對值 R（相對非 AI）", "倍", None, 1.10, None, "Assumed", "無證據；R＞1＝AI 投放與素材提高商家出價（增量）", "", "0.00")
inp("rai_B", "情境 B：同上", "倍", None, 1.04, None, "Assumed", "同上；基準近 1", "", "0.00")
inp("rai_C", "情境 C：同上", "倍", None, 1.00, None, "Assumed", "同上；C＝AI 只是改變買量方式、不增加預算", "", "0.00")
inp("lam_A", "情境 A：FY2032 經第三方 AI 代理下單的核心本地商業訂單占比", "%", None, 0.02, None, "Assumed", "無證據；美團自有小團代理與商家供給為護城河", "第三方代理（如阿里千問、通用聊天代理）下單：訂單仍走美團履約，但繞過 App 內廣告版位並壓抽成", "0%")
inp("lam_B", "情境 B：同上", "%", None, 0.06, None, "Assumed", "同上；基準", "", "0%")
inp("lam_C", "情境 C：同上", "%", None, 0.15, None, "Assumed", "同上；C＝阿里把千問與淘寶閃購打通、代理成主要入口", "", "0%")
inp("kl", "代理下單訂單的營收流失比（相對經 App 下單）", "%", 0.15, 0.30, 0.50, "Assumed", "在線營銷約占核心本地商業營收 20%（mk）＋代理平台分成或抽成讓步；無證據", "", "0%")
inp("sav_A", "情境 A：FY2032 自用 AI 與無人配送降低的成本占核心本地商業營收", "%", None, 0.015, None, "Assumed", "無人機累計訂單逾 100 萬單（2026-06，Interested-party）相對全年訂單量仍極小；調度與客服 AI 節省未揭露", "", "0.0%")
inp("sav_B", "情境 B：同上", "%", None, 0.008, None, "Assumed", "同上；基準", "", "0.0%")
inp("sav_C", "情境 C：同上", "%", None, 0.002, None, "Assumed", "同上", "", "0.0%")
inp("ses_A", "情境 A：FY2032 美團自有 AI 代理（小團等）年對話次數", "十億次", None, 30.0, None, "Assumed", "公司未揭露呼叫量（未找到）；小團十一假期使用者較五一增逾 60%（Interested-party，無基數）", "", "0.0")
inp("ses_B", "情境 B：同上", "十億次", None, 20.0, None, "Assumed", "同上", "", "0.0")
inp("ses_C", "情境 C：同上", "十億次", None, 10.0, None, "Assumed", "同上；C＝自有代理不普及（第三方代理分流高）", "", "0.0")
inp("tok_base", "每次對話 token 數（一般聊天總 token＝新鮮輸入＋快取輸入＋decode）", "token", None, tk_tok, None, "Analogy", f"Tokenomics {TKV} IF_TaskTokFresh／IF_TaskTokCached／IF_TaskTokDec 第 1 項（{SNAPSRC}）", "美團未揭露 token 量；類比聊天基數", "#,##0")
inp("tok_mult", "代理任務倍數（IF_TaskTokMult 第 1／2 項）", "倍", 1.0, tk_mult2, tk_mult2 * 2, "Analogy", f"Tokenomics {TKV} IF_TaskTokMult 第 2 項 {tk_mult2:.2f}（多步驟代理下單）", "高案＝2 倍", "0.00")
inp("p1", "token 單價級距 1：全成本（IF_FullCostDefault_Luna，GB300 基準）", "US$/M", None, tk_p1, None, "Analogy", f"Tokenomics {TKV}；Luna 級（輕量模型）對應美團自研 LongCat 小模型為類比", "自營全成本口徑，非市場價", "0.0000")
inp("p2", "token 單價級距 2：全成本（IF_FullCostDefault_Terra，GB300 基準）", "US$/M", None, tk_p2, None, "Analogy", f"Tokenomics {TKV}；同上", "", "0.0000")
inp("p3", "token 單價級距 3：市場價（IF_Price*_Terra 依聊天 token 結構加權）", "US$/M", None, tk_p3, None, "Analogy", f"Tokenomics {TKV} IF_PriceFresh／IF_PriceCached／IF_PriceOut_Terra 依 IF_TaskTok 結構加權", "對外購買時的價格；上界", "0.0000")
inp("ptok_idx", "採用的單價級距（1／2／3）", "級", 1, 2, 3, "Analogy", "選擇哪一層 token 價格屬類比（G2 第 1 條）", "高案（3）為只動成本一邊的上界", "0")
inp("m_inc", "AI 增量營收的流入經營利潤比（邊際）", "%", 0.50, 0.75, 0.90, "Assumed", "廣告增量邊際利益高；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（流失營收）的流出經營利潤比（邊際）", "%", 0.60, 0.80, 0.95, "Assumed", "流失的廣告與抽成收入，履約成本不減；無揭露", "", "0%")

sec("E. 損益與現金流（比率參數基準＝近四季實績或 Assumed，逐列寫明）")
inp("cogs_pct", "營業成本率（近四季）", "%", COGS_PCT - 0.03, f"=Q!M{Qr['cogs']}/Q!M{Qr['rev']}", COGS_PCT + 0.03, "Derived", "營業成本 ÷ 營收，近四季（Q 頁）", "只影響毛利與營業費用的拆分，不影響經營利潤", "0.0%")
inp("og_f", "其他利得淨額（年，FY2027 起；只進損益表、不進 DCF）", "百萬人民幣", None, 0.0, 3000.0, "Assumed", "近四季 6,256（含 2Q26 3,494 一次性投資利得）；公允價值變動不可預測，基準 0", "金融資產已在股權橋；本列只影響 EPS", "#,##0")
inp("fin_net", "財務收支淨額與權益法損益（年，近四季）", "百萬人民幣", FIN_NET * 1.5, FIN_NET, 0.0, "Derived", "財務收入、財務成本與權益法損益近四季合計（Q 頁）", "只影響 EPS 與損益表", "#,##0")
inp("tax", "稅率（NOPAT 與預測期損益）", "%", 0.06, 0.15, 0.25, "Assumed", "中國法定 25%、高新技術企業 15%；FY2024 有效稅率 5.7%（2,177 ÷ 37,985）；近四季為虧損與抵免，不可用", "低＝FY2024 有效稅率約 6%、高＝法定 25%", "0.0%")
inp("da_g_q4", "Q4 26E 折舊攤銷相對 3Q26 季增", "%", 0.0, 0.03, 0.08, "Assumed", "1Q26 2,856、2Q26 3,011、3Q26 3,188（Q 頁）", "", "0%")
inp("capex_9m", "資本開支 9M26（推估＝物業廠房設備帳面增加＋9M26 折舊）", "百萬人民幣", None, f"={sg('ppe')[1]}-{sg('ppe25')[1]}+Q!L{Qr['dep']}", None, "Derived",
    "物業、廠房及設備 45,040（2026-09-30）− 38,705（2025-12-31）＋ 9M26 折舊（Q 頁）；季報未列購買物業、廠房及設備（未找到），含使用權資產新增時偏高", "", "#,##0")
inp("capex_q4", "資本開支 Q4 26E（DCF stub 用）", "百萬人民幣", 4000, 5500, 7500, "Assumed", "9M26 推估約 15.2 十億（季均約 5.1）；管理層稱明年 AI 相關資本開支低於今年（Interested-party，無金額）", "", "#,##0")
inp("capex26", "資本開支 FY2026E（＝9M26 推估＋Q4 26E）", "百萬人民幣", None, "=@capex_9m@+@capex_q4@", None, "Derived", "公式；區間由 capex_q4 帶動", "", "#,##0")
inp("capex_pct", "資本開支占營收（FY2027 起，持平）", "%", 0.035, 0.05, 0.065, "Assumed", "FY2025 19.19 十億（占營收 5.3%；賣方轉引現金流量表，Interested-party）；FY2026E 約 4.9%", "", "0.0%")
inp("capex25", "資本開支 FY2025", "百萬人民幣", None, 19190.0, None, "Interested-party", sg("capex25")[5] + "；" + sg("capex25")[4], "賣方研究轉引；年報現金流量表本次未讀到", "#,##0")
inp("life", "折舊年限（伺服器、騎手設備、無人配送與門店）", "年", 3, 4, 6, "Assumed", "公司未揭露加權年限（未找到）；FY2025 折舊 9.9 十億 ÷ 期初物業廠房設備帳面約 4 年", "", "0")
inp("wc_k", "營運資金增加占營收增量", "%", -0.05, 0.0, 0.03, "Assumed", "平台代收代付為負營運資金（應付商家款項 28,927、交易用戶預付款 12,647）；歷史比率未計算", "", "0%")
inp("dps0", "每股股利（港元；未派息）", "港元", None, 0.0, None, "Verified", DFY + "：2024、2025 年度均未派付或宣派股息", "", "0.00")
inp("dps_g", "每股股利年增", "%", None, 0.0, None, "Assumed", "無股利政策", "", "0%")
inp("sbc_pct", "股票薪酬占營收（近四季；DCF 加回對照用，不進主模型）", "%", None, SBC_PCT, None, "Derived", "近四季股票薪酬 ÷ 營收（Q 頁）", "主模型已把股票薪酬計為費用（在未分配項目內）；Recon 並列加回讀數（G4 第 2 條）", "0.00%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（中國 10 年期國債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）；現金流為人民幣，照樣板快手用 CN（G11 第 5 條）；香港 10 年期 " + f"{RFHK['value']:.2%}" + " 列 Sens 對照", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta", "β（港股同業快手、騰訊 Blume β 的中位數；資料商對美國大盤的美團 β 0.24 不用）", "倍", 0.80, "=(0.67*1.27+0.33+0.67*0.75+0.33)/2", 1.30, "Analogy", "software_ai/kuaishou/data/inputs/in.csv beta 列（StockAnalysis 1.27，Blume 1.18）；software_ai/tencent/data/inputs/in.csv beta 列（StockAnalysis 0.75，Blume 0.83）；兩家中位數＝平均（2026-12-19 依獨立核對，專案預設）", "低＝0.80、高＝1.30（專案預設區間）；美團自身資料商 β 0.24（StockAnalysis 統計頁與 Yahoo Finance，同一路徑）為對美國大盤的 5 年月資料，量錯市場，不用；對恒生指數迴歸的美團 β 未找到", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.008, 0.015, 0.03, "Assumed", "2025-11 發行 2.55% 人民幣 2030、3.10% 人民幣 2035 與 4.5%–5.125% 美元票據（2025 年報）；人民幣票息減 CN 利率約 1.0%，美元票據利差另計，混合取 1.5%（Derived＋判斷）", "", "0.0%")
inp("g_tv", "永續成長率（人民幣名目）", "%", 0.015, 0.02, 0.025, "Assumed", "2026-12-19 依獨立核對，專案預設：人民幣名目永續成長不宜高於人民幣長期無風險利率（中國 10 年期約 1.6%）太多，基準 2.0%、區間 1.5%–2.5%；DCF 標準規格預設 3% 為美元口徑；RONIC＝WACC 時 g 只經 (1+g) 影響", "", "0.0%")
REL_LO, REL_HI = RMG["ps_stats"]["min"], RMG["ps_stats"]["max"]          # 自身近 20 季相對 P/S 的最低、最高
REL_CAP = min(max(RMG["geo_base"], REL_LO), REL_HI)                       # 相對倍數不得超出自身近 20 季範圍（2026-12-24）
REL_CLIPPED = abs(REL_CAP - RMG["geo_base"]) > 1e-9
inp("rel_adj", "同業倍數相對調整：相對倍數（本公司 ÷ 同業；歷史 PS 與 PSG 兩讀數幾何平均）", "倍", (None if REL_CAP <= REL_LO + 1e-9 else max(RMG["sens"]["low"], REL_LO)), REL_CAP, min(RMG["sens"]["high"], REL_HI), "Derived", "software_ai/data/relmult_hist/out/meituan.json：geo_base；" + RMG["base_source"] + "；規格 docs/plan/歷史相對倍數_PS與PSG.md", "G5 第 1 條：基準與低／高都限制在自身近 20 季相對 P/S 的最低與最高之間；Sens 另列只用 PS、只用 PSG 兩案", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取歷史資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；比照快手", "只影響 EV 小於 0 的情境", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（3Q26 財報前，港元；已過時）", "港元", None, 110.45, None, "Interested-party", sg("cons_tp")[5] + "；" + sg("cons_tp")[4], "來源誘因：賣方預估；資料日 2026-09-07，只作對照，不進模型", "0.00")

NAMES_SCN = {f"{p}_{s}" for p in ("mc27", "mcT", "mn27", "mnT", "sai", "rai", "lam", "sav", "ses", "tpw") for s in "ABC"}
SENS_SKIP = set()
SENS_NOMODEL = {"sbc_pct"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_meituan.py（寫出 data/facts_meituan.csv）、research_meituan.md；寫死的輸入由 data/inputs/in.csv 擁有；推論成本只讀 data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0）。金額百萬人民幣，每股值先以人民幣算、再轉港元；曆年制。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        r += 1
        continue
    INR[row[0]] = r
    r += 1


def rsub(v):
    return re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v) if isinstance(v, str) else v


r = 4
IN_LAST = 0
for row in IN_ROWS:
    if row[0] == "#":
        put(IN, f"A{r}", row[1], BOLD)
        r += 1
        continue
    key, label, unit, lo, base, hi, tag, src, note, fmt = row
    put(IN, f"A{r}", key); put(IN, f"B{r}", label); put(IN, f"C{r}", unit)
    base, lo, hi = rsub(base), rsub(lo), rsub(hi)
    if key in OVR:
        base = OVR[key]
    for col, v in (("D", lo), ("E", base), ("F", hi)):
        if v is None: continue
        isf = isinstance(v, str) and v.startswith("=")
        c = put(IN, f"{col}{r}", v, BLUE if col == "E" and not isf else None, YEL if tag == "Assumed" and col == "E" else None)
        if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
        elif fmt: c.number_format = fmt
    if key == "tp_date": IN[f"E{r}"].number_format = "yyyy-mm-dd"
    put(IN, f"G{r}", tag); put(IN, f"H{r}", src); put(IN, f"I{r}", note)
    IN_LAST = r
    r += 1
r += 1
put(IN, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", BOLD)
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]):
    put(IN, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SCN_ROWS = {}
for k, lab, unit, pre, fm in (("scn_mc27", "核心本地商業經營利潤率 FY2027", "%", "mc27", "0.0%"), ("scn_mcT", "核心本地商業經營利潤率 FY2029 起", "%", "mcT", "0.0%"),
                              ("scn_mn27", "新業務經營利潤率 FY2027", "%", "mn27", "0.0%"), ("scn_mnT", "新業務經營利潤率 FY2030 起", "%", "mnT", "0.0%"),
                              ("scn_lam", "FY2032 第三方 AI 代理下單占比", "%", "lam", "0%"), ("scn_sai", "FY2032 AI 工具帶動營銷消耗占比", "%", "sai", "0%"),
                              ("scn_rai", "AI 帶動消耗的單位營收相對值 R", "倍", "rai", "0.00"), ("scn_sav", "FY2032 自用 AI 降本占核心本地商業營收", "%", "sav", "0.0%"),
                              ("scn_ses", "FY2032 自有 AI 代理對話次數（十億次）", "十億次", "ses", "0.0"), ("scn_w", "情境權重", "%", "tpw", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, s in zip("DEF", "ABC"):
        put(IN, f"{col}{r}", f"=E{INR[pre + '_' + s]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {pre}_A／{pre}_B／{pre}_C；三情境在補貼戰後利潤率路徑（首要）與 AI 驅動（次要）分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14
IN.column_dimensions["B"].width = 60
IN.column_dimensions["H"].width = 60
IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（美團業績公告；逐列來源。百萬人民幣，公告千元 ÷ 1,000）", BOLD)
put(Q, "A2", "K＝FY2025（1Q25–4Q25 加總）、L＝9M26 實績、M＝近四季（4Q25–3Q26）、N＝Q4 26E（In 頁成長率與利潤率）、O＝FY2026E（L＋N）。1Q25、4Q25、1Q26 由上半年或全年減其他季推得（Derived）。全文逐列見 data/facts_meituan.csv。", None)
QH = ["鍵", "指標", "單位"] + FN.QS + ["FY2025", "9M26A", "近四季", "Q4 26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
FLOWQ = [k for k in QKEYS_ORDER if k not in ("clc_m", "ni_m")]
DERIVQ = {"una_x": "={c}{una_oi}-{c}{ogain}", "ebit_x": "={c}{clc_oi}+{c}{ni_oi}+{c}{una_x}", "clc_m": "={c}{clc_oi}/{c}{clc_rev}", "ni_m": "={c}{ni_oi}/{c}{ni_rev}",
          "fin": "={c}{fin_inc}+{c}{fin_cost}", "pbt": "={c}{oi}+{c}{fin}+{c}{eqm}", "da": "={c}{dep}+{c}{amort}"}
QLAB2 = {"una_x": "未分配項目（不含其他利得；Derived）", "ebit_x": "經營利潤（不含其他利得淨額；分部合計＋未分配，Derived；DCF 用）", "clc_m": "核心本地商業經營利潤率（Derived）",
         "ni_m": "新業務經營利潤率（Derived）", "fin": "財務收支淨額（Derived）", "pbt": "除稅前利潤（Derived）", "da": "折舊攤銷（物業廠房設備折舊＋無形資產攤銷；Derived）"}
PCTQ = {"clc_m", "ni_m"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k)
    put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k))
    put(Q, f"C{rr}", "%" if k in PCTQ else FN.QUNIT.get(k, "百萬人民幣"))
    fm = "0.0%" if k in PCTQ else "#,##0.0"
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            if v is not None:
                put(Q, f"{QC[q]}{rr}", v, BLUE, None, fm)
    if k in DERIVQ:
        for c in cQ + ["K", "L", "M", "N", "O"]:
            put(Q, f"{c}{rr}", DERIVQ[k].format(c=c, **QROW), None, None, fm)
    if k in FLOWQ and k not in DERIVQ:
        if all(v is not None for v in FN.QDATA.get(k, [0])[0:4]):
            put(Q, f"K{rr}", f"=SUM({q1_25}{rr}:{q4_25}{rr})", None, None, fm)
        put(Q, f"L{rr}", f"=SUM({q1_26}{rr}:{q3_26}{rr})", None, None, fm)
        if FN.QDATA.get(k, [0] * 7)[3] is not None:
            put(Q, f"M{rr}", f"=SUM({q4_25}{rr}:{q3_26}{rr})", None, None, fm)
        put(Q, f"O{rr}", f"=L{rr}+N{rr}", None, None, fm)
    tag = "Derived" if k in DERIVQ else "Verified"
    put(Q, f"P{rr}", tag)
    put(Q, f"Q{rr}", "由上列 Derived" if tag == "Derived" else "美團業績公告（3Q26：" + D3 + "；中期：" + D2 + "；年度：" + DFY + "）；" + FN.QBASIS.get(k, "公告單季值，1Q25、4Q25、1Q26 由合計減其他季推得"))
    if k == "adj_ebitda": put(Q, f"R{rr}", "公司自訂非 IFRS 口徑")
R_ = QROW
O_ = lambda k: f"N{R_[k]}"
put(Q, O_("clc_rev"), f"={q4_25}{R_['clc_rev']}*(1+{I('g_q4clc')})", None, None, "#,##0.0")
put(Q, O_("ni_rev"), f"={q4_25}{R_['ni_rev']}*(1+{I('g_q4ni')})", None, None, "#,##0.0")
put(Q, O_("rev"), f"={O_('clc_rev')}+{O_('ni_rev')}", None, None, "#,##0.0")
put(Q, O_("clc_oi"), f"={O_('clc_rev')}*{I('m_q4clc')}", None, None, "#,##0.0")
put(Q, O_("ni_oi"), f"={O_('ni_rev')}*{I('m_q4ni')}", None, None, "#,##0.0")
put(Q, O_("ogain"), "=0", None, None, "#,##0.0")
put(Q, O_("una_oi"), f"={O_('rev')}*{I('u_pct')}+{O_('ogain')}", None, None, "#,##0.0")
put(Q, O_("oi"), f"={O_('ebit_x')}+{O_('ogain')}", None, None, "#,##0.0")
put(Q, O_("cogs"), f"={I('cogs_pct')}*{O_('rev')}", None, None, "#,##0.0")
put(Q, O_("fin_inc"), f"={I('fin_net')}/4", None, None, "#,##0.0")
put(Q, O_("fin_cost"), "=0", None, None, "#,##0.0")
put(Q, O_("eqm"), "=0", None, None, "#,##0.0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0.0")
put(Q, O_("dep"), f"={q3_26}{R_['dep']}*(1+{I('da_g_q4')})", None, None, "#,##0.0")
put(Q, O_("amort"), f"={q3_26}{R_['amort']}", None, None, "#,##0.0")
for k in ("sm", "rd", "ga", "sbc", "adj_ebitda", "r_deliv", "r_merch", "r_prod", "r_oth"):
    Q[f"N{R_[k]}"].value = None; Q[f"O{R_[k]}"].value = None
for k in ("r_merch", "r_prod", "r_oth"):
    Q[f"K{R_[k]}"].value = None; Q[f"M{R_[k]}"].value = None
QSR = QROW["r_oth"] + 3
put(Q, f"A{QSR}", "單點事實（facts_meituan.py 的 SINGLE；數值＝D 欄）", BOLD)
for j, h in enumerate(["鍵", "指標", "單位", "數值", "期間／日期", "口徑", "標記", "出處", "來源誘因"]):
    put(Q, f"{L(j+1)}{QSR+1}", h, BOLD, HDR)
QS1 = {}
rr = QSR + 2
for k, (m, v, u, p, b, s_, t, inc) in FN.SINGLE.items():
    QS1[k] = rr
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", m); put(Q, f"C{rr}", u); put(Q, f"D{rr}", v, BLUE); put(Q, f"E{rr}", p); put(Q, f"F{rr}", b); put(Q, f"G{rr}", t); put(Q, f"H{rr}", s_); put(Q, f"I{rr}", inc)
    rr += 1
put(Q, f"A{rr+1}", "未找到清單（不估計）", BOLD)
for i_, nf in enumerate(FN.NOTFOUND):
    put(Q, f"A{rr+2+i_}", f"未找到：{nf}")
Q.column_dimensions["B"].width = 50

# =====================================================================================
# Hist 頁：年度歷史（FY2023–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；百萬人民幣）。FY2023 取 2024 年度業績公告比較欄，FY2024、FY2025 取 2025 年度業績公告", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for j, v in enumerate(vals):
        if v is not None: put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "美團 2024 年度業績公告（FY2023 比較欄）、2025 年度業績公告（" + DFY + "）")
    rr += 1
for k, (lab, d) in FN.YOPX.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for y, v in d.items():
        put(HS, f"{L(3+FN.YYR.index(y))}{rr}", round(v, 3), BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "美團 2025 年度業績公告（" + DFY + "）")
    rr += 1
HCHK = rr
put(HS, f"A{rr}", "檢查：分部營收合計 − 合併營收")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_clc']}+{c}{HR_['y_ni']}-{c}{HR_['y_rev']}", None, None, "0.000")
rr += 1
put(HS, f"A{rr}", "檢查：分部經營利潤合計＋未分配 − 經營利潤")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_clc_oi']}+{c}{HR_['y_ni_oi']}+{c}{HR_['y_una']}-{c}{HR_['y_oi']}", None, None, "0.000")
rr += 1
put(HS, f"A{rr}", "檢查：按類型營收合計 − 合併營收（舊分類）")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_deliv']}+{c}{HR_['y_comm']}+{c}{HR_['y_mkt']}+{c}{HR_['y_oth']}-{c}{HR_['y_rev']}", None, None, "0.000")
rr += 1
HMRG = rr
put(HS, f"A{rr}", "核心本地商業經營利潤率（補貼戰前後；Derived）")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_clc_oi']}/{c}{HR_['y_clc']}", None, None, "0.0%")
rr += 1
put(HS, f"A{rr}", "新業務經營利潤率（Derived）")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_ni_oi']}/{c}{HR_['y_ni']}", None, None, "0.0%")
HS.column_dimensions["A"].width = 52

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 分部推導與損益（百萬人民幣；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E＝9M26 實績＋Q4 預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（電商與本地服務平台：抽成＋廣告 × 代理購物）：核心本地商業經營利潤＝補貼戰後利潤率路徑 m(t) x（核心本地商業營收 − AI 增量 − AI 侵蝕）＋ AI 經營利潤層淨效果。"
    "核心本地商業營收＝基礎營收 x（1 − 代理下單占比 λ x 營收流失比 k）＋ 營銷收入 x（1 − λ）x AI 工具占比 s x（R − 1）。AI 經營利潤層＝增量 x 邊際 ＋ 侵蝕 x 邊際 ＋ 自用 AI 降本 − 推論成本（自有代理對話次數 x token x 單價 x 匯率；讀 Tokenomics）。"
    "新業務經營利潤＝新業務營收 x 利潤率路徑；未分配項目＝營收 x 近四季比率（含股票薪酬）。經營利潤（DCF 用）不含其他利得淨額；其他利得與財務收支只進損益表。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, SR_, CR, MR, NR = 5, 6, 7, 8, 9
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{SR_}", "AI 爬升比例（FY2026＝0，FY2032＝1）"); put(PL, f"B{SR_}", "比例")
put(PL, f"A{CR}", "成長率收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
put(PL, f"A{MR}", "核心本地商業利潤率路徑比例（FY2027＝0，FY2029 起＝1）"); put(PL, f"B{MR}", "比例")
put(PL, f"A{NR}", "新業務利潤率路徑比例（FY2027＝0，FY2030 起＝1）"); put(PL, f"B{NR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 3)
    put(PL, f"{CL[j]}{SR_}", f"=MAX(0,{CL[j]}{TR})/6", None, None, "0.000")
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")
    put(PL, f"{CL[j]}{MR}", f"=MIN(1,MAX(0,{CL[j]}{TR}-1)/2)", None, None, "0.000")
    put(PL, f"{CL[j]}{NR}", f"=MIN(1,MAX(0,{CL[j]}{TR}-1)/3)", None, None, "0.000")


def path(a, b, col, row=CR):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${row})"


BLOCK = ["clc_base", "lam", "ero", "mkt", "sh", "reff", "inc", "clc", "chk_id", "ni_r", "rev", "chk_seg",
         "mclc", "dinc", "clc_core", "sav", "ses", "inf", "dinf", "ai_net", "ai_oi", "clc_oi", "clc_m", "mni", "ni_oi", "una", "ebit", "chk_oi",
         "ogain", "oi", "om", "da", "capex", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"clc_base": ("命題模組：核心本地商業基礎營收（未計 AI 增量與侵蝕）", "百萬人民幣"), "lam": ("第三方 AI 代理下單占比 λ", "%"),
         "ero": ("命題模組：AI 侵蝕＝代理下單流失營收 −λ・k・基礎營收", "百萬人民幣"), "mkt": ("在線營銷收入（基礎營收 x 營銷占比）", "百萬人民幣"),
         "sh": ("AI 工具帶動營銷消耗占比 s", "%"), "reff": ("AI 帶動消耗的單位營收係數 R（相對非 AI）", "倍"), "inc": ("AI 增量：(1−λ)・營銷收入・s・(R−1)", "百萬人民幣"),
         "clc": ("核心本地商業營收（分部）", "百萬人民幣"), "chk_id": ("檢查：核心本地商業營收 − [基礎 x (1−λk) ＋ 增量]", "百萬人民幣"),
         "ni_r": ("新業務營收（分部）", "百萬人民幣"), "rev": ("合併營收", "百萬人民幣"), "chk_seg": ("檢查：分部合計 − 合併營收", "百萬人民幣"),
         "mclc": ("補貼戰後核心本地商業經營利潤率路徑 m（不含 AI 淨效果）", "%"), "dinc": ("AI 增量相對 FY2026 校準年", "百萬人民幣"),
         "clc_core": ("核心本地商業經營利潤：利潤率路徑 x（營收 − 增量變動 − 侵蝕）", "百萬人民幣"), "sav": ("自用 AI 與無人配送降本", "百萬人民幣"),
         "ses": ("自有 AI 代理對話次數", "十億次"), "inf": ("自有 AI 代理推論成本（讀 Tokenomics 全成本，類比）", "百萬人民幣"), "dinf": ("推論成本相對 FY2026 校準年", "百萬人民幣"),
         "ai_net": ("AI 淨效果（營收與成本層：增量 + 侵蝕 + 降本 − 推論成本）", "百萬人民幣"),
         "ai_oi": ("AI 淨效果（經營利潤層，相對 FY2026：增量 x 邊際 + 侵蝕 x 邊際 + 降本 − 推論成本）", "百萬人民幣"),
         "clc_oi": ("核心本地商業經營利潤（分部）", "百萬人民幣"), "clc_m": ("核心本地商業經營利潤率（含 AI）", "%"), "mni": ("新業務經營利潤率路徑", "%"),
         "ni_oi": ("新業務經營利潤（分部）", "百萬人民幣"), "una": ("未分配項目（不含其他利得；含股票薪酬）", "百萬人民幣"),
         "ebit": ("經營利潤（不含其他利得淨額；分部合計＋未分配；DCF 用）", "百萬人民幣"), "chk_oi": ("檢查：分部經營利潤＋未分配 − 經營利潤（DCF 用）", "百萬人民幣"),
         "ogain": ("其他利得淨額", "百萬人民幣"), "oi": ("經營利潤（IFRS 口徑，含其他利得淨額）", "百萬人民幣"), "om": ("經營利潤率", "%"),
         "da": ("折舊攤銷（物業廠房設備折舊＋無形資產攤銷）", "百萬人民幣"), "capex": ("資本開支", "百萬人民幣"),
         "cogs": ("營業成本", "百萬人民幣"), "gp": ("毛利", "百萬人民幣"), "opx": ("營業費用（淨，殘差＝毛利 − 經營利潤）", "百萬人民幣"), "nonop": ("營業外淨額（財務收支與權益法損益）", "百萬人民幣"),
         "pbt": ("除稅前利潤", "百萬人民幣"), "tax": ("所得稅", "百萬人民幣"), "ni": ("期間利潤（合計）", "百萬人民幣"), "eps": ("EPS（合計淨利 ÷ 完全稀釋股數，人民幣）", "人民幣")}
PCT = {"lam", "sh", "om", "mclc", "clc_m", "mni"}
PR = {}
row = 11
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}（{'樂觀' if s=='A' else '基準' if s=='B' else '保守'}）", BOLD, HDR)
    row += 1
    rows = {}
    for k in BLOCK:
        rows[k] = row
        put(PL, f"A{row}", LABEL[k][0]); put(PL, f"B{row}", LABEL[k][1])
        row += 1
    PR[s] = rows
    row += 1
STD0 = row
scn = lambda s, key: f"In!$E${INR[key + '_' + s]}"
QO = lambda k: f"Q!$O${QROW[k]}"
QK = lambda k: f"Q!$K${QROW[k]}"
tokx = f"({I('tok_base')}*{I('tok_mult')})"
pidx = f"MIN(3,MAX(1,{I('ptok_idx')}))"
pbase = f"CHOOSE({pidx},{I('p1')},{I('p2')},{I('p3')})"
HC = {0: "C", 1: "D", 2: "E"}
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 3:
            hc = HC[j]
            f["clc"] = f"=Hist!{hc}{HR_['y_clc']}"; f["ni_r"] = f"=Hist!{hc}{HR_['y_ni']}"; f["rev"] = f"=Hist!{hc}{HR_['y_rev']}"
            f["chk_seg"] = f"={c}{R['clc']}+{c}{R['ni_r']}-{c}{R['rev']}"
            f["clc_oi"] = f"=Hist!{hc}{HR_['y_clc_oi']}"; f["ni_oi"] = f"=Hist!{hc}{HR_['y_ni_oi']}"
            f["clc_m"] = f"={c}{R['clc_oi']}/{c}{R['clc']}"
            f["oi"] = f"=Hist!{hc}{HR_['y_oi']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["ni"] = f"=Hist!{hc}{HR_['y_np']}"
            f["da"] = f"=Hist!{hc}{HR_['y_dep']}+Hist!{hc}{HR_['y_amort']}"
            if j >= 1:
                f["ogain"] = f"=Hist!{hc}{HR_['y_ogain']}"
                f["una"] = f"=Hist!{hc}{HR_['y_una']}-{c}{R['ogain']}"
                f["ebit"] = f"={c}{R['clc_oi']}+{c}{R['ni_oi']}+{c}{R['una']}"
                f["chk_oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}-{c}{R['oi']}"
                f["cogs"] = f"=Hist!{hc}{HR_['y_cogs']}"; f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
                f["nonop"] = f"=Hist!{hc}{HR_['y_fin']}+Hist!{hc}{HR_['y_eqm']}"; f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["tax"] = f"=Hist!{hc}{HR_['y_tax']}"
            if j == 2:
                f["capex"] = f"={I('capex25')}"
        else:
            first = j == 3
            f["lam"] = 0 if first else f"={scn(s,'lam')}*{c}${SR_}"
            f["sh"] = f"={I('s26')}+({scn(s,'sai')}-{I('s26')})*{c}${SR_}"
            f["reff"] = f"={scn(s,'rai')}"
            if first:
                f["clc"] = f"={QO('clc_rev')}"
                f["clc_base"] = f"={c}{R['clc']}/(1+{I('mk')}*{c}{R['sh']}*({c}{R['reff']}-1))"
                f["ni_r"] = f"={QO('ni_rev')}"
                f["rev"] = f"={QO('rev')}"
                f["dinc"] = 0; f["dinf"] = 0
                f["mclc"] = f"={QO('clc_oi')}/{QO('clc_rev')}"
                f["clc_oi"] = f"={QO('clc_oi')}"
                f["mni"] = f"={QO('ni_oi')}/{QO('ni_rev')}"
                f["ni_oi"] = f"={QO('ni_oi')}"
                f["una"] = f"={QO('una_x')}"
                f["ogain"] = f"={QO('ogain')}"; f["cogs"] = f"={QO('cogs')}"; f["nonop"] = f"={QO('fin')}+{QO('eqm')}"; f["tax"] = f"={QO('tax')}"
                f["da"] = f"={QO('da')}"; f["capex"] = f"={I('capex26')}"
                f["clc_core"] = f"={c}{R['clc_oi']}"
                f["sav"] = 0
            else:
                g = I("clc_g27") if j == 4 else path("clc_g27", "clc_g32", c)
                gn = I("ni_g27") if j == 4 else path("ni_g27", "ni_g32", c)
                f["clc_base"] = f"={p}{R['clc_base']}*(1+{g})"
                f["clc"] = f"={c}{R['clc_base']}+{c}{R['ero']}+{c}{R['inc']}"
                f["ni_r"] = f"={p}{R['ni_r']}*(1+{gn})"
                f["rev"] = f"={c}{R['clc']}+{c}{R['ni_r']}"
                f["dinc"] = f"={c}{R['inc']}-$F{R['inc']}"; f["dinf"] = f"={c}{R['inf']}-$F{R['inf']}"
                f["mclc"] = f"={scn(s,'mc27')}+({scn(s,'mcT')}-{scn(s,'mc27')})*{c}${MR}+{I('mc_adj')}"
                f["clc_core"] = f"={c}{R['mclc']}*({c}{R['clc']}-{c}{R['dinc']}-{c}{R['ero']})"
                f["sav"] = f"={scn(s,'sav')}*{c}${SR_}*{c}{R['clc']}"
                f["clc_oi"] = f"={c}{R['clc_core']}+{c}{R['ai_oi']}"
                f["mni"] = f"={scn(s,'mn27')}+({scn(s,'mnT')}-{scn(s,'mn27')})*{c}${NR}"
                f["ni_oi"] = f"={c}{R['mni']}*{c}{R['ni_r']}"
                f["una"] = f"={I('u_pct')}*{c}{R['rev']}"
                f["ogain"] = f"={I('og_f')}"
                f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['dinf']}"
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
                f["capex"] = f"={c}{R['rev']}*{I('capex_pct')}"
                f["da"] = f"={p}{R['da']}+({p}{R['capex']}-{p}{R['da']})/{I('life')}"
            f["ero"] = f"=-{c}{R['lam']}*{I('kl')}*{c}{R['clc_base']}"
            f["mkt"] = f"={I('mk')}*{c}{R['clc_base']}"
            f["inc"] = f"=(1-{c}{R['lam']})*{c}{R['mkt']}*{c}{R['sh']}*({c}{R['reff']}-1)"
            f["chk_id"] = f"={c}{R['clc']}-({c}{R['clc_base']}*(1-{c}{R['lam']}*{I('kl')})+{c}{R['inc']})"
            f["chk_seg"] = f"={c}{R['clc']}+{c}{R['ni_r']}-{c}{R['rev']}"
            f["ses"] = f"={scn(s,'ses')}*{c}${SR_}"
            f["inf"] = f"={c}{R['ses']}*{tokx}*{pbase}*{I('fxu')}/1000"
            f["ai_net"] = f"={c}{R['inc']}+{c}{R['ero']}+{c}{R['sav']}-{c}{R['inf']}"
            f["ai_oi"] = f"={I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}+{c}{R['sav']}-{c}{R['dinf']}"
            f["clc_m"] = f"={c}{R['clc_oi']}/{c}{R['clc']}"
            f["ebit"] = f"={c}{R['clc_oi']}+{c}{R['ni_oi']}+{c}{R['una']}"
            f["chk_oi"] = (f"={c}{R['ebit']}-{QO('ebit_x')}" if first else f"={c}{R['clc_oi']}+{c}{R['ni_oi']}+{c}{R['una']}-{c}{R['ebit']}")
            f["oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.000" if k == "reff" else ("0.00" if k in ("eps", "ses") else "#,##0.0"))

# 標準損益表（情境 B）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；IFRS 合併，百萬人民幣，EPS 人民幣）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [("rev", "營收", "百萬人民幣", lambda c, j: f"={c}{RB['rev']}"), ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
           ("cogs", "營業成本（COGS）", "百萬人民幣", lambda c, j: (f"={c}{RB['cogs']}" if j else None)), ("gp", "毛利", "百萬人民幣", lambda c, j: (f"={c}{RB['gp']}" if j else None)),
           ("gm", "毛利率", "%", lambda c, j: (f"={c}{{gp}}/{c}{{rev}}" if j else None)),
           ("opx", "營業費用（淨，含其他利得）", "百萬人民幣", lambda c, j: (f"={c}{RB['opx']}" if j else None)), ("oi", "營業利益", "百萬人民幣", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "百萬人民幣", lambda c, j: (f"={c}{RB['nonop']}" if j else None)), ("pti", "稅前利益", "百萬人民幣", lambda c, j: (f"={c}{RB['pbt']}" if j else None)),
           ("tax", "所得稅", "百萬人民幣", lambda c, j: (f"={c}{RB['tax']}" if j else None)),
           ("ni", "稅後淨利（合計）", "百萬人民幣", lambda c, j: f"={c}{RB['ni']}"), ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（合計淨利 ÷ 完全稀釋股數，人民幣；FY2023A–FY2025A 見公告）", "人民幣", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
        cell = put(PL, f"{c}{rr_}", v.format(**IX))
        cell.number_format = "0.0%" if unit == "%" else ("0.00" if k == "eps" else "#,##0.0")
put(PL, f"A{row}", "比率（表尾）", BOLD)
row += 1
RID = {}
for k, lab in (("r_rev", "營收年增率"), ("r_gm", "毛利率"), ("r_opm", "營業利益率"), ("r_nm", "淨利率"), ("r_niy", "淨利年增率")):
    RID[k] = row
    put(PL, f"A{row}", lab); put(PL, f"B{row}", "%")
    for j in range(10):
        c = CL[j]
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": (f"={c}{IX['gm']}" if j else None), "r_opm": f"={c}{IX['opm']}", "r_nm": f"={c}{IX['nm']}",
             "r_niy": (f'=IF({CL[j-1]}{IX["ni"]}<=0,"N/M",{c}{IX["ni"]}/{CL[j-1]}{IX["ni"]}-1)' if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：IFRS 合併（非經調整）；營業利益＝公司『經營利潤』，含其他利得淨額（預測期其他利得基準 0）。營業費用為殘差（毛利 − 營業利益）。FY2023A 只有營收、經營利潤與淨利（營業成本與其他利得未取得）。FY2026E＝9M26 實績＋Q4 預測。EPS 以合計淨利計；預測期稅率 15%（Assumed）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，百萬人民幣）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：AI 恆等式（核心本地商業營收）差額（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_id']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部經營利潤＋未分配＋其他利得 − 經營利潤（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_oi']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬已計為費用、不加回）", BOLD)
put(DC, "A2", "金額百萬人民幣。期中折現；FY2026 只計評價日（2026-09-30）之後的 Q4 stub（以 Q 頁 Q4 26E 的經營利潤、折舊與 In 頁 Q4 資本開支直接算）。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（虧損年度不認列稅盾，DCF 規格 v1.1）。折舊攤銷隨前期資本開支滾動（PL 頁）。EBIT 不含其他利得淨額，金融資產已在股權橋。收支關卡取全年 FCFF。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2026＝評價日至年底；其餘 1；FY2026 PV 用 stub 現金流，不乘此比例）")
put(DC, "A6", "折現期間（年，期中）")
put(DC, "A7", "折現因子（WACC）")
for j in range(3, 10):
    c = CL[j]
    if j == 3:
        put(DC, f"{c}5", f"=({I('fye26')}-{I('val_date')})/365", None, None, "0.000")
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
    for k, lab in (("oi", "營業利益（EBIT；不含其他利得淨額與權益法損益）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) x 稅率"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 Q4 stub FCFF（Q4 26E EBIT x (1−稅率) ＋ 折舊 − Q4 資本開支）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算有息負債 x 稅前負債成本 x (1 − 稅率)；未計類現金利息收入，故偏保守）"),
                   ("div", "股利（每股股利 ÷ 港元兌人民幣 x 流通股數；目前未派息）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
        rows[k] = row
        put(DC, f"A{row}", lab)
        row += 1
    DR[s] = rows
    R = PR[s]
    put(DC, f"{CL[2]}{rows['da']}", f"=PL!{CL[2]}{R['da']}", None, None, "#,##0.0")
    put(DC, f"{CL[2]}{rows['cx']}", f"=PL!{CL[2]}{R['capex']}", None, None, "#,##0.0")
    for j in range(3, 10):
        c = CL[j]; p = CL[j - 1]
        put(DC, f"{c}{rows['oi']}", f"=PL!{c}{R['ebit']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}-MAX(0,{c}{rows['oi']})*{I('tax')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['da']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == 3:
            put(DC, f"{c}{rows['stub']}", f"=Q!N{QROW['ebit_x']}-MAX(0,Q!N{QROW['ebit_x']})*{I('tax')}+Q!N{QROW['da']}-{I('capex_q4')}", None, None, "#,##0.0")
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['stub']}*{c}$7", None, None, "#,##0.0")
        else:
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}/{I('fxh')}*(1+{I('dps_g')})^{j-2}*{I('sh_out')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

# =====================================================================================
# CF 頁：收支關卡
# =====================================================================================
CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2026–FY2030 五年 FCFF − 稅後利息 − 股利 合計；三情境並排，B 為基準", BOLD)
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub）；股利目前為 0（未派息）。稅後淨利息只算有息負債利息，未計類現金（約 1,576 億人民幣）的利息收入，收支關卡因此偏保守；利息收入未納入的理由是 FCFF 與股權橋已把類現金當作可分配資產。")
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(CF, f"{L(j+1)}4", h, BOLD, HDR)
CFR = {}
rr = 5
for k, lab in (("fcff", "FY2026–FY2030 FCFF 合計"), ("int", "FY2026–FY2030 稅後利息 合計"), ("div", "FY2026–FY2030 股利 合計")):
    CFR[k] = rr
    put(CF, f"A{rr}", lab)
    for s, c in zip("ABC", "BCD"):
        put(CF, f"{c}{rr}", f"=SUM(DCF!{CL[3]}{DR[s][k]}:{CL[7]}{DR[s][k]})", None, None, "#,##0.0")
    rr += 1
CFR["gate"] = rr
put(CF, f"A{rr}", "收支關卡 A／B／C（FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，百萬人民幣）", BOLD)
for s, c in zip("ABC", "BCD"):
    put(CF, f"{c}{rr}", f"={c}{CFR['fcff']}-{c}{CFR['int']}-{c}{CFR['div']}", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70

# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；港元）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點；人民幣估值以 In 頁港元兌人民幣轉為港元。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以基本流通股數（同業市值口徑一致；市值型倍數不再扣非控制性權益）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD); r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "val_rating", "gate_val", "gate_chk", "rec"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率（中國 10 年期國債，人民幣現金流）"), ("rf_flag", "無風險利率基準日 vs 現價基準日（相差超過 2 個交易日標逾期）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本（無風險利率＋利差）"),
               ("kdat", "稅後負債成本"), ("emkt", "股權市值（百萬人民幣，現價 ÷ 港元兌人民幣 x 完全稀釋股數）"), ("dmkt", "有息負債加租賃負債（百萬人民幣；租賃依旗標）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋類現金（現金、短期與長期理財投資；2026-09-30）"), ("fvnc", "＋非營業投資（金融投資與權益法投資帳面 x 估值係數）"), ("debt", "− 有息負債（借款＋應付票據）"),
               ("lease", "− 租賃負債（旗標 lease_in＝1 時）"), ("nci", "− 非控制性權益"), ("eqv", "股權價值"), ("shr", "每股價值（人民幣，評價日）"), ("shv", "每股價值（港元，評價日）"), ("shvf", "加權用每股價值（港元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（港元；類現金、非營業投資 − 有息負債 − 租賃 − 非控制性權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（港元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvchk", "終值自洽檢查（DCF 規格 v1.1 第 4 節：終端年 EBIT 為負或三情境 EV 排序與情境好壞不一致時標示）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 與 PSG 幾何平均）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（歷史 PS 與 PSG 幾何平均，Derived）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬人民幣）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬人民幣；市值口徑，不再扣非控制性權益）"), ("ps_ps", "主腿每股價值（港元，目標時點）＝主腿股權價值 ÷ 基本流通股數")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", f"同業逐家：P/S（主腿；TTM 營收口徑，{PXD} 現價，資料日逐家標示）", BOLD); r += 1
VR["peh"] = r
for j, h in enumerate(["同業", "P/S（TTM）", "P/S 資料日", "會計準則與計價", "逾期", "群組", "TTM 營收季末"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
VR["peers"] = {}
for tk_, d_ in PSP["peers"].items():
    VR["peers"][tk_] = r
    put(V, f"A{r}", d_["name"]); put(V, f"B{r}", d_["ps"], BLUE, None, "0.00"); put(V, f"C{r}", datetime.date.fromisoformat(d_["d"]), None, None, "yyyy-mm-dd")
    put(V, f"D{r}", d_["acct"])
    put(V, f"E{r}", f'=IF(C{r}<{I("px_date")},"逾期（資料日早於現價日）","")'); put(V, f"F{r}", d_["grp"]); put(V, f"G{r}", d_["q"])
    r += 1
VR["peer_end"] = r - 1
r += 1
put(V, f"A{r}", "本公司現行倍數 vs 同業（G2 第 6 條，第 47 條）", BOLD); r += 1
for k, lab in (("own_ps", "本公司現行 P/S（現價 x 基本流通股數 ÷ 近四季營收；與同業 P/S、歷史相對倍數同口徑）"), ("own_ratio", "本公司現行倍數 ÷ 同業中位數"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("own_pe", "本公司現行本益比（現價 ÷ 情境 B FY2027E EPS）"),
               ("rm_geo", "歷史相對倍數基準 相對倍數（PS 與 PSG 兩讀數幾何平均；Derived，歷史相對倍數資料庫）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x 成長比）"),
               ("rm_g", f"　成長比（本公司 ÷ 同業中位的 TTM 營收年增；取 {RMG['growth_ratio']['quarter']} 季，同業 {RMG['growth_ratio']['n_peers']} 家：{'、'.join(RMG['growth_ratio']['peers_used'])}）"), ("rm_cg", f"　本公司 TTM 營收年增（{RMG['growth_ratio']['quarter']}；人民幣報表幣別口徑）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，港元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（DCF 含非營運淨資產、P/S 主腿不加淨現金；每股，取負號）"),
               ("gp_rerate", "其中相對倍數重估（相對倍數由現行本公司÷同業中位回到 rel_mult 的主腿每股差）"),
               ("gp_mult", "其中倍數與口徑（現行 P/S 乘目標時點 TTM 營收 − 加回版 DCF 企業價值，每股）"),
               ("gp_time", "其中時點（DCF 由評價日推到目標時點並扣股利的差；P/S 主腿直接在目標時點）"), ("gp_chk", "檢查：分項合計 − 落差"),
               ("gp_dcfmult", "DCF 隱含 P/S（DCF 目標時點股權價值 ÷ TTM 營收）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（分母＝情境 B 模型，港元換算）"),
               ("gate_A", "收支合計 A（百萬人民幣，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（經營利潤層，相對 FY2026）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收與成本層，增量 + 侵蝕 + 降本 − 推論成本）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E 經營利潤層：情境 A − 情境 C（百萬人民幣）"); r += 1
VR["ero_B"] = r; put(V, f"A{r}", "AI 侵蝕（第三方代理分流）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["mc28"] = r; put(V, f"A{r}", "核心本地商業經營利潤率 FY2028E（含 AI）：A／B／C"); r += 1
VR["clc32"] = r; put(V, f"A{r}", "核心本地商業經營利潤 FY2032E：A／B／C（百萬人民幣）"); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期（取值日 {RF["date"]}；共用利率檔 CN 未隨收盤更新）","未逾期")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}+{I('lease')}*{I('lease_in')}", None, None, "#,##0")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}/{I('fxh')}*{I('sh_val')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in range(3, 10):
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))
    for s in "ABC":
        c_ = DC[f"{CL[j]}{DR[s]['int']}"]
        c_.value = c_.value.replace("KDROW", str(VR["kd"]))
SCOL = {"A": "B", "B": "C", "C": "D"}
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
put(V, f"B{VR['rel']}", f"={I('rel_adj')}", None, None, "0.00")
put(V, f"B{VR['ps_med']}", f"={I('ps_med_in')}", None, None, "0.00")
put(V, f"C{VR['ps_med']}", f"=MEDIAN(B{VR['peers'][list(PSP['peers'])[0]]}:B{VR['peer_end']})", None, None, "0.00")
put(V, f"D{VR['ps_med']}", f'=IF(ABS(C{VR["ps_med"]}-B{VR["ps_med"]})<0.005,"核對：與同業表中位一致","核對：不一致（高案覆寫或表內更動）")')
put(V, f"B{VR['ps_x']}", f"=B{VR['ps_med']}*B{VR['rel']}", None, None, "0.000")
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-DATE(2026,12,31))/365", None, None, "0.000")
for s in "ABC":
    c = SCOL[s]; D_ = DR[s]; R = PR[s]
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=MAX(0,DCF!{CL[9]}{D_['nopat']}*(1+$B${VR['g']}))", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f'=IF({c}{VR["ev"]}<=0,"N/M",{c}{VR["pvtv"]}/{c}{VR["ev"]})', None, None, "0.0%")
    put(V, f"{c}{VR['evf']}", f"=IF({I('ev_floor')}=1,MAX(0,{c}{VR['ev']}),{c}{VR['ev']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ncash']}", f"={I('cash_like')}-{I('flt_in')}*({I('pay_m')}+{I('adv_u')}-{I('rcash')})", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvnc']}", f"={I('inv_v')}*{I('fv_hc')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['lease']}", f"=-{I('lease')}*{I('lease_in')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci_v')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']}+{c}{VR['nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shr']}", f"={c}{VR['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['shr']}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']}+{c}{VR['nci']})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']}+{c}{VR['nci']})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['tvchk']}", f'=IF(OR(DCF!{CL[9]}{D_["oi"]}<0,$B${VR["ev"]}<$C${VR["ev"]},$C${VR["ev"]}<$D${VR["ev"]}),"終值假設不自洽：該情境 DCF 不作估值依據","自洽")')
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_ps')}*{I('fxh')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ero_B']}", f"=PL!{CL[9]}{R['ero']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['mc28']}", f"=PL!{CL[5]}{R['clc_m']}", None, None, "0.0%")
    put(V, f"{c}{VR['clc32']}", f"=PL!{CL[9]}{R['clc_oi']}", None, None, "#,##0.0")
put(V, f"B{VR['own_ps']}", f"={I('px')}/{I('fxh')}*{I('sh_ps')}/Q!M{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"E{VR['own_ps']}", f"基本流通股數口徑；同業檔 own_ps {PSP['own_ps']:.3f}")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/(PL!{CL[4]}{PR['B']['eps']}*{I('fxh')}))", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", RMG["growth_ratio"]["value"], "0.000"),
                   ("rm_cg", RMG["growth_ratio"]["company_g"], "0.0%"), ("rm_pg", RMG["growth_ratio"]["peer_median_g"], "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_, BLUE, None, f_)
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['tp']}/(PL!{CL[4]}{PR['B']['eps']}*{I('fxh')}))", None, None, "0.0")
put(V, f"B{VR['tpdcf']}", f"={I('tpw_A')}*B{VR['dcf12']}+{I('tpw_B')}*C{VR['dcf12']}+{I('tpw_C')}*D{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['tpcomp']}", f"={I('tpw_A')}*B{VR['ps_ps']}+{I('tpw_B')}*C{VR['ps_ps']}+{I('tpw_C')}*D{VR['ps_ps']}", None, None, "0.00")
put(V, f"B{VR['tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "0.00")
put(V, f"B{VR['px']}", f"={I('px')}", None, None, "0.00")
put(V, f"B{VR['cons']}", f"={I('cons_tp')}", None, None, "0.00")
put(V, f"B{VR['up']}", f"=B{VR['tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['upc']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['tier']}", f'=IF(B{VR["up"]}>0.5,"> +50%",IF(B{VR["up"]}>0.25,"+25% 至 +50%",IF(B{VR["up"]}>=-0.25,"−25% 至 +25%",IF(B{VR["up"]}>=-0.5,"−50% 至 −25%","< −50%"))))')
put(V, f"B{VR['val_rating']}", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['gate_val']}", f"=B{VR['gate_B']}", None, None, "#,##0.0")
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["gate_val"]}<0,"不通過","通過")')
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_val"]}<0,OR(B{VR["val_rating"]}="買進",B{VR["val_rating"]}="強力買進")),"收支不足",B{VR["val_rating"]})')
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權；人民幣估值以港元兌人民幣換算", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本流通股數（同業市值也用基本股數）；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"{PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis 38 位分析師，資料日 2026-09-07（3Q26 財報前）；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（財報前，對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（百萬人民幣，FY2026–FY2030）", "gate_chk": "入不敷出判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一利潤率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 利潤率為線性（以 EBIT x (1 − 稅率) 計，隱含解不套用虧損年度無稅盾），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。兩種讀法：(1) 合併經營利潤率（不含其他利得）；(2) 只把核心本地商業利潤率路徑換成統一值、新業務與未分配照情境 B——直接回答「市場定價隱含什麼補貼戰後利潤率」。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（港元）"), ("eqt", "現價隱含股權價值（百萬人民幣）"), ("evr", "現價隱含企業價值 EV（扣類現金與非營業投資，加有息負債、非控制性權益；租賃依旗標）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率（不含其他利得）"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"),
               ("cev0", "EV(核心本地商業利潤率＝0)"), ("cev1", "EV(核心本地商業利潤率＝1)"),
               ("mc1", "現價隱含 FY2028–FY2032 核心本地商業利潤率路徑（新業務與未分配照情境 B）"), ("mc0", "模型情境 B FY2028–FY2032 平均核心本地商業利潤率路徑"),
               ("mcpre", "對照：補貼戰前核心本地商業經營利潤率 FY2024A"),
               ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬人民幣）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-Val!C{VR['ncash']}-{I('inv_v')}*{I('fv_hc')}+{I('debt0')}+{I('lease')}*{I('lease_in')}+{I('nci_v')}", None, None, "#,##0")


def ev_expr(ebit):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({ebit(c)})*(1-{I('tax')})+DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"({ebit(CL[9])})*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr(lambda c: f"0*PL!{c}{RBd['rev']}"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr(lambda c: f"1*PL!{c}{RBd['rev']}"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['ebit']}/PL!{c}{RBd['rev']}" for c in yrs_c) + ")", None, None, "0.0%")
_cb = lambda c, m: f"(PL!{c}{RBd['ebit']}+({m}-PL!{c}{RBd['mclc']})*(PL!{c}{RBd['clc']}-PL!{c}{RBd['dinc']}-PL!{c}{RBd['ero']}))"
put(RV, f"B{RVR['cev0']}", "=" + ev_expr(lambda c: _cb(c, "0")), None, None, "#,##0")
put(RV, f"B{RVR['cev1']}", "=" + ev_expr(lambda c: _cb(c, "1")), None, None, "#,##0")
put(RV, f"B{RVR['mc1']}", f"=(B{RVR['evr']}-B{RVR['cev0']})/(B{RVR['cev1']}-B{RVR['cev0']})", None, None, "0.0%")
put(RV, f"B{RVR['mc0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['mclc']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['mcpre']}", f"=Hist!D{HMRG}", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"={I('px')}/{I('fxh')}*{I('sh_ps')}/Val!C{VR['ttm_t']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 核心本地商業利潤率約 "&TEXT(B{RVR["mc1"]},"0.0%")&"（模型情境 B "&TEXT(B{RVR["mc0"]},"0.0%")&"、補貼戰前 FY2024 "&TEXT(B{RVR["mcpre"]},"0.0%")&"）；合併 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"（模型 "&TEXT(B{RVR["m0"]},"0.0%")&"）；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬人民幣，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "公司指引：只有定性（3Q26 電話會議：外賣單位經濟 4Q 較 2Q、3Q 明顯改善，配送成本冬季仍有季節性壓力；無數值）。共識：StockAnalysis 預測頁資料日 2026-09-07（3Q26 財報前）；華興證券 2026-08-31 報告的核心本地商業經營利潤預估。本頁只作對照。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識／賣方", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, cons, note, fm in (("rev26", "合併營收", f"=PL!{CL[3]}{RBd['rev']}", sg("cons_rev26")[1], "共識：StockAnalysis（2026-09-07 資料，38 位分析師）", "#,##0.0"),
                                    ("oi26", "經營利潤（含其他利得淨額）", f"=PL!{CL[3]}{RBd['oi']}", None, "共識：未找到", "#,##0.0"),
                                    ("eps26", "EPS（人民幣）", f"=PL!{CL[3]}{RBd['eps']}", None, "共識為經調整 EPS 0.38（口徑不同，不比）", "0.00"),
                                    ("rev27", "合併營收", f"=PL!{CL[4]}{RBd['rev']}", sg("cons_rev27")[1], "共識：StockAnalysis 摘要卡", "#,##0.0"),
                                    ("clc27", "核心本地商業經營利潤", f"=PL!{CL[4]}{RBd['clc_oi']}", sg("hx_clc27")[1], "華興證券 2026-08-31（調整後經營利潤，口徑略寬）", "#,##0.0"),
                                    ("oi27", "經營利潤（含其他利得淨額）", f"=PL!{CL[4]}{RBd['oi']}", None, "共識：未找到", "#,##0.0"), ("eps27", "EPS（人民幣）", f"=PL!{CL[4]}{RBd['eps']}", None, "共識為經調整 EPS 4.05（口徑不同，不比）", "0.00"),
                                    ("cx26", "資本開支", f"={I('capex26')}", None, "共識：未找到", "#,##0"), ("cx27", "資本開支", f"=PL!{CL[4]}{RBd['rev']}*{I('capex_pct')}", None, "共識：未找到", "#,##0")):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E" if k.endswith("26") else "FY2027E")
    put(RC, f"C{r}", mod, None, None, fm)
    if cons is None:
        put(RC, f"D{r}", "未找到"); put(RC, f"E{r}", "—")
    else:
        put(RC, f"D{r}", cons, BLUE, None, fm); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC, f"F{r}", note)
    r += 1
r += 1
RCR["gd"] = r
put(RC, f"A{r}", "公司指引：只有定性，無數值（Interested-party，只作對照）", BOLD)
r += 2
RCR["q4"] = r
put(RC, f"A{r}", "Q4 26E 年增（模型）vs 3Q26 年增（實績）：核心本地商業、新業務、合併", BOLD); r += 1
for k_, lab in (("clc_rev", "核心本地商業"), ("ni_rev", "新業務"), ("rev", "合併營收"), ("clc_m", "核心本地商業經營利潤率（模型 Q4 vs 3Q26 實績）")):
    put(RC, f"A{r}", lab)
    if k_ == "clc_m":
        put(RC, f"C{r}", f"=Q!N{QROW[k_]}", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!{q3_26}{QROW[k_]}", None, None, "0.0%"); put(RC, f"F{r}", "C＝模型 Q4 26E；D＝3Q26 實績（Q 頁）")
    else:
        put(RC, f"C{r}", f"=Q!N{QROW[k_]}/Q!{q4_25}{QROW[k_]}-1", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!{q3_26}{QROW[k_]}/Q!{q3_25}{QROW[k_]}-1", None, None, "0.0%"); put(RC, f"F{r}", "C＝模型 Q4 26E 年增；D＝3Q26 實績年增（Q 頁）")
    r += 1
r += 1
RCR["h1"] = r
put(RC, f"A{r}", "9M26 實績占模型 FY2026E", BOLD); r += 1
RCR["h1v"] = r
put(RC, f"A{r}", "9M26 營收實績（百萬人民幣）"); put(RC, f"C{r}", f"=Q!L{QROW['rev']}", None, None, "#,##0.0"); put(RC, f"F{r}", "Q 頁（Verified）")
r += 1
put(RC, f"A{r}", "9M26 占模型 FY2026E 營收比例"); put(RC, f"C{r}", f"=C{RCR['h1v']}/C{RCR['rev26']}", None, None, "0.0%"); put(RC, f"F{r}", "9M 占比約 74% 至 76% 為合理；過高代表 Q4 預測偏低")
r += 2
RCR["tpc"] = r
put(RC, f"A{r}", "目標價對照（Interested-party，賣方預估；財報前、已過時）", BOLD); r += 1
put(RC, f"A{r}", "共識平均目標價（2026-09-07 資料，港元）"); put(RC, f"D{r}", sg("cons_tp")[1], BLUE, None, "0.00"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "StockAnalysis 預測頁（網址見 facts_meituan.csv）；華興證券 2026-08-31 目標價 102 港元")
r += 2
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_meituan.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
_nosol = bool(SOL) and not SOL.get("converged", True)
put(RC, f"A{r}", "反解值（整本以 LibreOffice 重算，割線法）"); put(RC, f"C{r}", "無解" if _nosol else (SOL["x"] if SOL else None), None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"E{r}", "=IF(D{0}=\"\",\"\",IF(D{0}=0,C{0},C{0}/D{0}-1))".format(r), None, None, "0.0%"); put(RC, f"F{r}", ("無解：利潤率再低，加權目標價也停在反解後下限（下一列），因為 Comparable 主腿以營收計、不隨利潤率變動，DCF 企業價值又以 0 為下限；現價低於這個下限，單一營運輸入推不到現價，差額來自 Comparable 主腿的相對倍數假設（見 Sens「相對倍數＝本公司現行相對值」案）與折現率。割線法最後一步的值只作紀錄：" + f"{SOL['x']:.4f}") if _nosol else "C＝反解值、D＝基準、E＝相對基準（基準為 0 時顯示反解值本身）")
r += 1
RCR["solve_chk"] = r
put(RC, f"A{r}", "反解後加權目標價（核對：應等於現價；無解時為下限）"); put(RC, f"C{r}", SOL["tp"] if SOL else None, None, None, "0.00"); put(RC, f"D{r}", f"=Val!B{VR['px']}", None, None, "0.00"); put(RC, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
r += 2
RCR["sbc"] = r
put(RC, f"A{r}", "DCF（股票薪酬加回）讀數（G4 第 2 條；只作對照，不進加權目標價；股票薪酬占營收取近四季 Derived）", BOLD); r += 1
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C", "說明"]):
    put(RC, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SB = {}
for k, lab in (("pv", "股票薪酬加回的明確期現值"), ("tv", "股票薪酬加回的永續價值現值"), ("eqv", "股權價值（加回後；EV 下限依 ev_floor）"), ("shv", "每股價值（港元，評價日）"), ("d12", "推到目標時點（港元）")):
    SB[k] = r; put(RC, f"A{r}", lab); r += 1
for s_, c_ in zip("ABC", "BCD"):
    Rr, Dd = PR[s_], DR[s_]
    put(RC, f"{c_}{SB['pv']}", "=" + "+".join(f"{I('sbc_pct')}*PL!{CL[j]}{Rr['rev']}*DCF!{CL[j]}$5*DCF!{CL[j]}$7" for j in range(3, 10)), None, None, "#,##0.0")
    put(RC, f"{c_}{SB['tv']}", f"={I('sbc_pct')}*PL!{CL[9]}{Rr['rev']}*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(RC, f"{c_}{SB['eqv']}", f"=Val!{c_}{VR['eqv']}-Val!{c_}{VR['ev']}+IF({I('ev_floor')}=1,MAX(0,Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']}),Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']})", None, None, "#,##0.0")
    put(RC, f"{c_}{SB['shv']}", f"={c_}{SB['eqv']}/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(RC, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
put(RC, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2026 取 Q4 約四分之一年）；永續價值同比例")
RCR["sbc_tp"] = r
put(RC, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "0.00"); put(RC, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "0.00"); put(RC, f"E{r}", "只作對照"); r += 2
_ttm = f"C{VR['ttm_t']}"
_fx = I('fxh'); _sh = I('sh_val')
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{I('sh_ps')}*{_fx}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{I('sh_ps')}*{_fx}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=(C{VR['dcf12']}/{_fx})*{_sh}/{_ttm}", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝−情境 B 非營運資產每股（DCF 含、P/S 主腿不加）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點並扣股利"}[_k])
put(RC, f"A{r}", "未找到：交易用戶與訂單量、外賣每單利潤（只有賣方估計）、季度資本開支、RSU 與購股權明細、可轉債期末餘額、騎手社保成本、競爭者即時零售單獨虧損、AI 推論成本與呼叫量、對恒生指數迴歸的美團 β、財報後共識目標價、官方中國 10 年期國債收盤（見研究包第 9 節）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：情境 B 利潤率路徑改用情境 A 或 C、無風險利率改用香港 10 年期、β＝0.49（舊口徑對照）、同業只用直接競爭者（阿里、京東，對照）、終值替代法（g＝0 等同 FCFF 型）。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，百萬人民幣）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        ex = "（上界：只動成本一邊）" if k == "ptok_idx" and side == "高" else ""
        SENS_DEF.append((k, side, {k: v}, lab + ex, f"基準 → {v}"))
SENS_DEF.append(("rel_adj,ps_only", "低", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
SENS_DEF.append(("rel_adj,psg_only", "高", {"rel_adj": RMG["sens"]["psg_only"]}, "相對倍數只用 PSG 讀數", f"rel_adj＝{RMG['sens']['psg_only']:.3f}"))
SENS_DEF.append(("rel_adj,one", "低", {"rel_adj": 1.0}, "相對倍數＝1.00（與同業中位同倍數）", "rel_adj＝1.00"))
_own_rel = PSP["own_ps"] / PSP["peer_median_ps"]
SENS_DEF.append(("rel_adj,own", "低", {"rel_adj": round(_own_rel, 4)}, "相對倍數＝本公司現行相對值（市場不重估）", f"rel_adj＝{_own_rel:.3f}"))
SENS_DEF.append(("mc27_B,mcT_B,mn27_B,mnT_B", "低", {"mc27_B": 0.06, "mcT_B": 0.09, "mn27_B": -0.05, "mnT_B": -0.01}, "情境 B 利潤率路徑改用情境 C（補貼戰長期化）", "mc27_B＝6%；mcT_B＝9%；mn27_B＝−5%；mnT_B＝−1%"))
SENS_DEF.append(("mc27_B,mcT_B,mn27_B,mnT_B", "高", {"mc27_B": 0.12, "mcT_B": 0.18, "mn27_B": 0.0, "mnT_B": 0.06}, "情境 B 利潤率路徑改用情境 A（補貼戰快速退坡）", "mc27_B＝12%；mcT_B＝18%；mn27_B＝0%；mnT_B＝6%"))
SENS_DEF.append(("lam_A,lam_B,lam_C", "低", {"lam_A": 0.15, "lam_B": 0.15, "lam_C": 0.15}, "三情境第三方 AI 代理下單占比皆為 15%（代理分流成為主流）", "lam_A＝lam_B＝lam_C＝15%"))
SENS_DEF.append(("rel_adj,margin", "低", {"rel_adj": round(RMG["geo_base"] * 0.14 / 0.209, 4)}, "相對倍數按長期利潤率打折（歷史值 × 情境 B 長期 14% ÷ 戰前 FY2024 20.9%；兩法假設對齊）", f"rel_adj＝{RMG['geo_base'] * 0.14 / 0.209:.3f}"))
SENS_DEF.append(("rel_adj,mc_adj", "低", {"rel_adj": round(_own_rel, 4), "mc_adj": -0.03}, "市場不重估且核心利潤率三情境同降 3 個百分點（兩個承重假設同時不利）", f"rel_adj＝{_own_rel:.3f}；mc_adj＝−3%"))
SENS_DEF.append(("rf,kd_sp", "低", {"rf": RFHK["value"]}, f"無風險利率改用香港 10 年期政府債 {RFHK['value']:.2%}（港元投資人口徑；利差不變）", f"rf＝{RFHK['value']:.4f}"))
SENS_DEF.append(("beta,old", "低", {"beta": 0.4908}, "β＝0.49（舊口徑：資料商對美國大盤 0.24 的 Blume 值，只作對照）", "beta＝0.4908"))
_dc = sorted(PSP["peers"][t]["ps"] for t in ("BABA", "JD"))
_dcm = sum(_dc) / len(_dc)
SENS_DEF.append(("ps_med_in,direct", "低", {"ps_med_in": round(_dcm, 5)}, f"同業 P/S 只用直接競爭者（阿里 {PSP['peers']['BABA']['ps']:.2f}、京東 {PSP['peers']['JD']['ps']:.2f}）中位 {_dcm:.3f}（只作對照；相對倍數仍對全體同業）", f"ps_med_in＝{_dcm:.4f}"))
SENS_DEF.append(("g_tv,alt", "低", {"g_tv": 0.0}, "終值替代法：g＝0（永續價值＝NOPAT ÷ WACC，等同不成長的 FCFF 型）；RONIC＝WACC 時 NOPAT 型與 FCFF x (1＋g) 型差在 (1＋g)", "g_tv＝0"))
r = 4
SE_ROWS = []
sj = (SENS or {}).get("cases", {})
for k, side, ov, lab, st in SENS_DEF:
    put(SE, f"A{r}", f"{lab}：{side}")
    put(SE, f"B{r}", st)
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "0.00"); put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0"); put(SE, f"I{r}", cs["dcf"], None, None, "0.00"); put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f'=IF(D{r}="","",D{r}/$D$BASEROW-1)', None, None, "0.0%")
    put(SE, f"F{r}", k)
    put(SE, f"G{r}", "重算值（sens_meituan.py）" if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（港元）"); put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "0.00")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（港元）"); put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "0.00")
r += 1
num_inputs = [(row_[0], row_) for row_ in IN_ROWS if row_[0] != "#"]
SE_FP = r
put(SE, f"A{r}", "In 頁輸入指紋（現值：基準欄 E 數值型輸入的加權和）")
terms = [f"{(i_ % 7) + 1}*In!E{INR[k]}" for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR]
put(SE, f"D{r}", "=" + "+".join(terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_meituan.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR)
BUILD_ID = "meituan-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）"); put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。情境專屬鍵（mc27_／mcT_／mn27_／mnT_／lam_／sai_／rai_／sav_／ses_／tpw_）不另列單一參數案：理由：三情境並排已涵蓋，另以組合案與 mc_adj 平移案表達。", None)
SE.column_dimensions["A"].width = 70

# =====================================================================================
# README
# =====================================================================================
RD = S["README"]
Vv = lambda k, col="B": f"Val!{col}{VR[k]}"


def FX(*parts):
    """組公式：字串＝文字常值（每段 ≤ 200 字元，超過自動拆段以 & 串接，G11 第 8 條）；('e', 運算式)＝運算式。"""
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(p[1])
        else:
            t = p.replace('"', '""')
            for i in range(0, len(t), 200):
                out.append('"' + t[i:i + 200] + '"')
    return "=" + "&".join(out)


def e(x): return ("e", x)


T0 = lambda ref, f: e(f'TEXT({ref},"{f}")')
_GR = RMG["growth_ratio"]


def _tier(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


_so = (SENS or {}).get("cases", {}).get("rel_adj,ps_only|低")
DIR_UNDET = False
if _so and SENS:
    _px = sg("px")[1]
    _tb, _tp_ = SENS["base_tp"], _so["tp"]
    _ub, _up_ = _tb / _px - 1, _tp_ / _px - 1
    DIR_UNDET = _tier(_ub) != _tier(_up_)
    PSO_TXT = f"只用 PS 讀數時（Sens ps_only 案，rel_adj＝{RMG['sens']['ps_only']:.3f}）：加權目標價 {_tp_:.2f} 港元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}（基準 {_tier(_ub)}）"
else:
    PSO_TXT = "只用 PS 讀數的加權目標價待 SENS=1 重跑"
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + PSO_TXT + "。判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
put(RD, "A1", FX("美團（3690）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), f"（本版未預設投資觀點；Tokenomics 快照 {TKV}）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + "v0.2（2026-12-24）：第四季核心利潤率改用第三季實績 7.3%（原 5% 沒有依據）；現金扣除屬於商家與用戶的 14,418 百萬人民幣；加兩個組合案；同業比較的股數改用基本流通股（同業市值也是用基本股數算的）、不再另扣非控制性權益；相對倍數限制在自身近 20 季的最低與最高之間（美團的 1.08 倍本來就在範圍內）。前一版：v0.1（2026-12-19，首版）。" f"命題與結構：電商與本地服務平台（ECM，抽成＋廣告 × 代理購物）；地圖歸類「分歧」。官方分部＝核心本地商業（外賣、閃購、到店酒旅）與新業務（小象超市、Keeta 海外等），見 segments.json。營運面首要變數＝補貼戰（阿里淘寶閃購、京東外賣）後核心本地商業經營利潤率的恢復時間與幅度；目標價另有一半來自同業比較，而同業比較不隨利潤率變動，承重的是相對倍數回到歷史；AI 為次要：第三方 AI 代理下單繞過美團 App（侵蝕）vs 美團自用 AI（商家工具增量、配送與營運降本、無人配送）。"
    f"DCF（標準 FCFF，v1.1.4）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。市場輸入建置時讀全批資料檔：現價與匯率 {PXD} 收盤（Yahoo Finance）、中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業 P/S {PXD} 現價口徑（{len(PSP['peers'])} 家）。貨幣：模型以人民幣計算，目標價以港元兌人民幣換算。不適用：算力與 Wattonomics、三層協調（非 Siliconomics 覆蓋）。")
put(RD, "A3", "命題：2025 年阿里（淘寶閃購）與京東以補貼搶外賣與即時零售，美團核心本地商業經營利潤率由 FY2024 20.9% 跌到 FY2025 −2.6%，2026 年回到 2Q26 7.9%、3Q26 7.3%。市場以 0.9 倍 P/S（同業中位約 1.6 倍）定價，等於假設利潤率長期停在補貼戰後的低水準；本模型把利潤率恢復路徑寫成三情境（A 18%／B 14%／C 9%，FY2029 起），並把 AI 拆成第三方代理分流（侵蝕）、商家 AI 工具（增量）與自用 AI 降本三個可觀察量，檢驗哪一個才承重。")
put(RD, "A4", FX("核心問題：補貼戰退坡後，核心本地商業利潤率能回到哪裡？現價隱含 FY2028–FY2032 核心本地商業利潤率 ", T0(f"RevDCF!B{RVR['mc1']}", "0.0%"), "（模型情境 B ", T0(f"RevDCF!B{RVR['mc0']}", "0.0%"), "、戰前 FY2024 ",
                 T0(f"RevDCF!B{RVR['mcpre']}", "0.0%"), "）。AI 次之：FY2032E AI 淨效果（經營利潤層）A／B／C＝", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬人民幣，其中第三方代理分流的營收侵蝕 ", T0(Vv("ero_B"), "#,##0"), "／", T0(Vv("ero_B", "C"), "#,##0"), "／", T0(Vv("ero_B", "D"), "#,##0"), "；對照 FY2032E 核心本地商業經營利潤 ",
                 T0(Vv("clc32"), "#,##0"), "／", T0(Vv("clc32", "C"), "#,##0"), "／", T0(Vv("clc32", "D"), "#,##0"), "。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 港元（",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤，單一來源）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（港元）。WACC ", T0(Vv("wacc"), "0.00%"), "（β ", T0(Vv("beta"), "0.00"), "、中國 10 年期 ", T0(Vv("rf"), "0.00%"), "）。"))
put(RD, "A7", FX("觀察二：補貼戰的可觀察量——3Q26 核心本地商業經營利潤率 ", T0(f"Q!{q3_26}{QROW['clc_m']}", "0.0%"), "（2Q26 ", T0(f"Q!{q2_26}{QROW['clc_m']}", "0.0%"), "、4Q25 ", T0(f"Q!{q4_25}{QROW['clc_m']}", "0.0%"),
                 "）；銷售及營銷開支 3Q26 年減 20.1%；競爭者：阿里 9 月季銷售及市場費用年減 37.8%、目標 FY2029 即時零售轉盈，京東 3Q26 新業務虧損 9.6 十億（上年 15.7 十億）。模型 Q4 26E 利潤率 ", T0(I("m_q4clc"), "0.0%"), "（3Q26 實績持平；管理層稱第四季外賣單位經濟優於第二、三季）。"))
put(RD, "A8", FX("觀察三：AI 不是承重項——FY2032E 情境 B 自有 AI 代理推論成本 ", T0(f"PL!{CL[9]}{PR['B']['inf']}", "#,##0"), " 百萬人民幣（讀 Tokenomics，占合併營收 ", T0(f"PL!{CL[9]}{PR['B']['inf']}/PL!{CL[9]}{PR['B']['rev']}", "0.00%"),
                 "）；第三方代理分流侵蝕 ", T0(Vv("ero_B", "C"), "#,##0"), " 對自用降本 ", T0(f"PL!{CL[9]}{PR['B']['sav']}", "#,##0"), "，兩者同量級、互相抵銷大半；現金流折現那一半由補貼戰後利潤率決定（情境 A／C 的 FY2028E 核心利潤率 ", T0(Vv("mc28"), "0.0%"), "／", T0(Vv("mc28", "D"), "0.0%"), "）。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 港元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "（G12 第 3 條，合計核對 ", T0(Vv("gp_chk"), "0.000"), "）。"))
put(RD, "A10", FX("觀察五：FY2026E 營收 ", T0(f"Recon!C{RCR['rev26']}", "#,##0"), " 百萬人民幣（共識 417,000，Interested-party），9M26 實績占 ", T0(f"Recon!C{RCR['h1v'] + 1}", "0.0%"), "；FY2027E 核心本地商業經營利潤 ", T0(f"Recon!C{RCR['clc27']}", "#,##0"),
                  "（華興證券 35,842，差 ", T0(f"Recon!E{RCR['clc27']}", "+0.0%;-0.0%"), "）。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）。承重在補貼戰後核心本地商業利潤率路徑 [Assumed] 與相對倍數回到歷史；AI 代理分流與自用 AI 為次要。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，港元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含非營運淨資產每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "，P/S 主腿不加淨現金）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"),
                  "）；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍。"))
put(RD, "A13", "情境分化依據：A／B／C 在兩組驅動分化。首要（補貼戰）：核心本地商業經營利潤率 FY2027 12%／9%／6%、FY2029 起 18%／14%／9%；新業務經營利潤率 FY2027 0%／−2%／−5%、FY2030 起 6%／3%／−1%。次要（AI）：FY2032 第三方 AI 代理下單占比 2%／6%／15%、AI 工具帶動營銷占比 50%／40%／30% 與相對值 R 1.10／1.04／1.00、自用 AI 降本占核心營收 1.5%／0.8%／0.2%、自有代理對話 30／20／10 十億次。"
    "依據：補貼戰前 FY2023 18.7%、FY2024 20.9%，戰中 FY2025 −2.6%、3Q26 7.3%（Verified）；阿里目標即時零售明年虧損減半、FY2029 轉盈，京東新業務虧損仍 9.6 十億／季（競爭者說法為 Interested-party）；騎手社保為永久成本但金額未揭露；AI 各項公司未揭露金額（Interested-party 的 KPI 只有方向）。分化幅度為判斷，不是觀測值。營收成長三情境相同（只差 AI 侵蝕與增量）。權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格的偏離：(1) 營收按官方分部（核心本地商業、新業務）推導；2026 年起公告改用配送服務、商家服務、商品銷售、其他四類，Q 頁並列、不入推導；(2) 其他利得淨額（近四季 6,256，含 2Q26 一次性投資利得）不入經營利潤（DCF 用），預測期基準 0，金融投資在股權橋；"
    "(3) 經營利潤由分部利潤率路徑推得（不經 EBITDA 利益率），折舊攤銷只用於 FCFF；(4) 稅率 15% 為 Assumed（法定 25%、高新 15%、FY2024 有效 5.7%；近四季虧損不可用）；(5) 資本開支 9M26 以帳面變動加折舊推估（季報未列，Derived），若含使用權資產新增則偏高、與租賃負債重複一部分；"
    "(6) 應付商家款項與交易用戶預付款扣掉受限制現金後的 14,418 百萬自類現金扣除（v0.2 起；規格第 3a 節）；(7) 同業只有 6 家，不足 8 家不做迴歸；(8) 股價與港元兌人民幣皆為單一來源；(9) β 取港股同業（快手、騰訊）Blume β 中位（Analogy）：美團自身資料商 β 0.24 對美國大盤，口徑不符；(10) 永續成長 2.0%（人民幣名目，低於規格預設 3%）。")
put(RD, "A15", "不適用：算力與 Wattonomics、Tokenomics 自用 AI 讀法 2（美團自研 LongCat 模型，推論成本在命題模組，只讀 Tokenomics 全成本，標類比）；三層協調（Coord 頁、C0、兩個讀數）：非 Siliconomics 覆蓋；新次產業樣板節（G11 第 10 條）：ECM 樣板未指定，本模型為 ECM 首家，原型寫在 README.md「本次產業的單位經濟原型」；G13（股票薪酬占營收 1.6%，低於 15%）不適用。")
put(RD, "A16", "已知限制：交易用戶、訂單量與 GTV 公司不揭露（只有賣方估計）；外賣每單利潤只有賣方估計；季度資本開支未揭露；RSU／購股權明細、可轉債期末餘額、騎手社保成本、競爭者即時零售單獨虧損、AI 推論成本與呼叫量均未找到（見 research_meituan.md 第 9 節）；中國 10 年期國債為共用利率檔 2026-12-02 讀數（逾期）。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家（Val 同業表逐家標示）。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "補貼戰後核心本地商業利潤率路徑（FY2027、FY2029 起）、Q4 26E 利潤率", "核心本地商業經營利潤", "利潤率↑→經營利潤↑；首要承重"),
       ("In→PL", "第三方 AI 代理下單占比、營收流失比", "AI 侵蝕（核心本地商業營收）", "代理分流↑→營收↓（高邊際流出）"),
       ("In→PL", "AI 工具帶動營銷占比、R、自用 AI 降本、自有代理對話次數、token 與單價（Tokenomics）", "AI 增量、降本、推論成本", "R＞1 且占比↑→營收↑；降本↑→利潤↑；對話↑→成本↑"),
       ("In→PL", "核心本地商業與新業務營收成長、新業務利潤率路徑", "分部營收與新業務經營利潤", "FY2027 起線性收斂"),
       ("In→PL", "未分配比率、資本開支占營收、折舊年限", "經營利潤（DCF 用）、折舊攤銷", "資本開支↑→FCFF↓"),
       ("PL→DCF", "EBIT、折舊、資本開支、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（Yahoo Finance（GitHub Actions）日線，單一來源）；港元兌人民幣 {FN.FXH:.4f}（美元兌港元 {FN.PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}，{FN.PXUSDHKD['date']} 收盤）；中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，Trading Economics，非官方收盤、單一來源）；同業 P/S（阿里、拼多多、京東、攜程、騰訊、快手）{PXD} 現價口徑，資料日逾期 {PSP['n_stale']} 家；β 為 2026-10 頁面；共識目標價為 2026-09-07 資料（已過時）；最新財報 3Q26（2026-11-27）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 港元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF(MIN({Vv("ev","B")},{Vv("ev","C")},{Vv("ev","D")})<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'),
                  "）；FY2027 營收對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "（10% 界線：", e(f'IF(ABS(Recon!E{RCR["rev27"]})>0.1,"觸發","未觸發")'), "）；終值自洽：", e(f'IF(COUNTIF(Val!B{VR["tvchk"]}:D{VR["tvchk"]},"自洽")=3,"三情境皆自洽",IF({Vv("tvchk","B")}="自洽","","情境 A 不自洽 ")&IF({Vv("tvchk","C")}="自洽","","情境 B 不自洽 ")&IF({Vv("tvchk","D")}="自洽","","情境 C 不自洽（終端年虧損，NOPAT 下限 0）"))'),
                  "。折現率：WACC ", T0(Vv("wacc"), "0.00%"), "＝人民幣無風險利率 ", T0(Vv("rf"), "0.00%"), "、β ", T0(Vv("beta"), "0.00"), "（港股同業快手、騰訊 Blume β 中位；2026-12-19 依獨立核對改，舊口徑資料商對美國大盤 0.24 的 Blume 值 0.49 使 WACC 只有 3.7%）、永續成長 ", T0(Vv("g"), "0.0%"),
                  "；RONIC＝WACC 下永續價值約為 FY2033 NOPAT 的 1 ÷ WACC 倍，永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0%"), "；β 舊口徑與香港 10 年期無風險利率見 Sens 組合案。情境 C（補貼戰延長、利潤率長期停在低檔）明確期自由現金流現值為負、終端年經營利潤為負，企業價值為負，加權用企業價值取下限 0（G9 第 1 條），這是情境設定的經濟結果，不是公式錯誤。"
                  "Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）假設 P/S 回到歷史相對水準，本身就隱含利潤率恢復；現行相對值 ", T0(Vv("own_ratio"), "0.00"), " 見 Sens「市場不重估」案。恆等式（分部合計、AI 恆等式、分部利潤＋未分配＝經營利潤、落差分解）皆為零，評等差異來自經濟判斷而非公式錯誤。"))
put(RD, "A31", "重判觸發點：(1) 4Q26 業績（約 2027-03 下旬）：核心本地商業經營利潤率低於 7%（模型 Q4 假設＝3Q26 實績 7.3%）或銷售及營銷開支占營收回升；(2) 阿里 12 月季（約 2027-02）即時零售虧損是否續減、京東新業務虧損；(3) 第三方 AI 代理（阿里千問、通用聊天代理）開放外賣與閃購下單的實際占比被揭露；(4) 騎手社保與職業傷害保險成本被揭露；(5) 股價與匯率第二來源核對後與本版差超過 2%。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("補貼戰再起或長期化", "是（利潤率路徑，情境 C 9%）", "阿里目標 FY2029 才轉盈，期間仍會投入；京東新業務季虧 9.6 十億", "核心本地商業利潤率、銷售及營銷開支占營收、競爭者財報"),
         ("騎手社保與職業傷害保險成本", "部分（長期利潤率低於戰前）", "全國推行，金額未揭露", "公司揭露、監管文件"),
         ("第三方 AI 代理繞過美團 App", "是（λ 與流失比 k）", "目前無揭露占比；阿里把千問與淘寶閃購打通的可能性", "代理下單占比、在線營銷收入年增"),
         ("新業務（Keeta、小象超市）持續虧損", "是（新業務利潤率路徑）", "3Q26 虧損收窄到 −3.5%；巴西剛起步", "新業務經營利潤率"),
         ("監管（反不正當競爭調查、平台費率）", "否", "2026-09 市場監管調查美團與阿里相關單位（媒體報導，未讀原文）", "監管公告"),
         ("非營業投資估值（智譜、宇樹等）", "部分（估值係數 0.8）", "3Q26 公允價值變動使其他綜合收益減 12.2 十億", "投資組合帳面與上市價格")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{OUTNAME}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：相對倍數基準＝兩讀數幾何平均 ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "），Comparable 主腿為 P/S 口徑（G6）。兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  f"。原因：成長比 {_GR['value']:.3f}＝本公司 TTM 營收年增 {_GR['company_g']:.1%}（報表人民幣口徑，FX_CONV 已列入）÷ 同業中位 {_GR['peer_median_g']:.1%}"
                  f"（取 {_GR['quarter']} 季同業 {_GR['n_peers']} 家：{'、'.join(_GR['peers_used'])}）：美團營收因補貼退坡（用戶激勵自營收扣除）回升，同業多為低成長，PSG 讀數因此高於 PS 讀數。"
                  "幣別：共用工具的換匯表（FX_CONV）已列 MEITUAN、BABA、PDD、JD、TCOM，年增為報表幣別口徑。", PSO_TXT, "。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 港元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 港元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 港元；股票薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived），主模型已計為費用，加回讀數只作對照，不進加權目標價。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以基本流通股數（同業與歷史倍數的市值都用基本股數；不扣非控制性權益），再以港元兌人民幣換算。敏感度：只用 PS、只用 PSG、低案、高案、相對倍數＝1.00、相對倍數＝本公司現行相對值，另加「同業 P/S＝資料庫最近一季中位」案（G7，即 ps_med_in 高案）。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者於 Val 同業表標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。同業 6 家 P/S 由 0.18（京東）到 3.27（騰訊），離散大；中位落在阿里 1.31 與拼多多 1.85 之間。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：美團現金流為人民幣，照樣板快手讀 software_ai/data/market_params_" + FN.PX.DATE + ".json 的 CN＝" + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}：Trading Economics 讀數，單一來源，非中債官方收盤）；理由：折現率幣別與現金流一致（人民幣），港元掛牌只影響換算。香港 10 年期 {RFHK['value']:.2%} 列 Sens。ERP 5%（DCF 標準規格；樣板快手、騰訊對中國同用 5%）；β＝港股同業快手（Blume 1.18）、騰訊（Blume 0.83）的中位數 1.01（Analogy，區間 0.80–1.30）；美團自身資料商 β 0.24 為對美國大盤的口徑，不用；永續成長 2.0%（人民幣名目，區間 1.5%–2.5%）。以上 2026-12-19 依獨立核對，專案預設。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：美團公開的 AI 需求端證據——AI 商家經營工作台服務逾 200 萬商家、小團假期使用者季增逾 60%、無人機累計訂單逾 100 萬單、管理層稱明年 AI 相關資本開支低於今年（均為 Interested-party，無金額）；待依共用規則經交流送出。")
put(RD, "A48", "未找到／未查（缺哪個數字）：交易用戶數、活躍商家數、訂單量與 GTV；外賣每單利潤（公司未揭露）；季度資本開支；RSU 與購股權明細；可轉債期末餘額；騎手社保成本；阿里即時零售與京東外賣單獨虧損；AI 推論成本與呼叫量；對恒生指數迴歸的美團 β；財報後共識；中債官方 10 年期收盤。其餘事實與來源逐列見 facts_meituan.csv。")
put(RD, "A49", "量測到的事實（Verified，來源逐列見 Q 頁與 facts_meituan.csv）：季度與年度分部營收與經營利潤、損益、資產負債表、股數（月報表）、借款與票據；Derived：近四季比率、9M26 資本開支推估、稀釋係數；Interested-party：FY2025 資本開支（賣方轉引）、共識、華興證券每單利潤與單量、競爭者管理層說法、美團 AI KPI；"
    "自訂假設（Assumed，區間見 In 頁）：三情境核心本地商業與新業務利潤率路徑、Q4 26E 利潤率、營收成長、AI 代理分流占比與流失比、AI 工具占比與 R、自用 AI 降本、自有代理對話次數、稅率、資本開支占營收、折舊年限、營運資金、ERP、永續成長率、情境權重；Analogy：Tokenomics token 與單價級距。")
put(RD, "A50", "（v0.1 紀錄）首版：3Q26 實績已滾入（2026-11-27 公告）；同業與歷史倍數為本版新建（raw：MEITUAN、BABA、PDD、JD、TCOM，StockAnalysis 季度比率頁）。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 44, 45, 46, 47, 48, 49, 50, 51]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_meituan.py → data/facts_meituan.csv、research_meituan.md"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.0.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方資料", "美團業績公告（3Q26、2026 中期、2025 年度、2024 年度）、2025 年報、HKEX 證券變動月報表；網址見 facts_meituan.csv 出處欄"), ("現價與匯率", f"Yahoo Finance（GitHub Actions）日線，{PXD}"),
                              ("利率與 β", f"software_ai/data/market_params_{FN.PX.DATE}.json（CN、HK）、StockAnalysis 統計頁、Yahoo Finance"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/meituan.csv、out/meituan.json）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB, "OUTNAME": OUTNAME}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
