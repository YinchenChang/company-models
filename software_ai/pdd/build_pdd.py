#!/usr/bin/env python3
"""拼多多（PDD Holdings，Nasdaq PDD，含 Temu）個股模型 v0.1：命題（國內主站廣告變現與商家扶持下的利潤率路徑＋Temu 關稅與小額豁免取消後的獲利＋AI 代理購物分流）
＋推估分部（國內主站＝線上行銷服務＋交易服務的國內部分；Temu＝交易服務的跨境部分）→ 損益 → DCF／P/S 主腿 → 目標價（美元／ADS）。

用法：
  python3 software_ai/pdd/build_pdd.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_pdd.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬人民幣（US GAAP，會計年度＝曆年）；股數以 ADS 計（1 ADS＝4 股普通股），每 ADS 價值先以人民幣算、再以 In 頁「1 人民幣折合美元」換成美元。
公司只有單一營運分部，國內主站與 Temu 的拆分是推估（In 頁 temu_sh、m_temuH，Assumed）。
歷史數字取自 facts_pdd.py（同一份資料寫出 data/facts_pdd.csv）。寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。
樣板：software_ai/meituan/（中國平台、人民幣、利潤率路徑、AI 三量模組）；與樣板的差異見 README.md。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_pdd as FN  # noqa: E402

VER = "0.3"
VDATE = os.environ.get("VDATE", "20261229")
PXDATE = FN.PXDATE
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 21)   # 最新季度 3Q26（2026-11-19 公布）；截至 2026-12-21 無新季度實績
BUILDDATE = datetime.date(2026, 12, 29)
FYE26 = datetime.date(2026, 12, 31)
OUTNAME = f"{VDATE}_拼多多個股模型_v{VER}"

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
RMG = FN.RMG
PSP = FN.PSP
RF = FN.PXRF
RFUS = FN.PXRF_US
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
YOY3 = {k: QD[k][6] / QD[k][2] - 1 for k in ("oms", "ts")}
COGS_PCT = TTM("cogs") / TTM("rev")
FIN_NET = TTM("fin_inc")
SBC_PCT = TTM("sbc") / TTM("rev")
UNAX_TTM = -SBC_PCT

IN = S["In"]
INR = {}
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    if tag == "Interested-party" and not note: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):
    return FN.SINGLE[key]


SNAPSRC = "data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0，import_tokenomics.py --check 通過）"
D3, D4, DF = FN.DOC["3Q26"], FN.DOC["4Q25"], FN.DOC["F20"]
QKEYS_ORDER = ["rev", "oms", "ts", "clc_rev", "ni_rev", "clc_oi", "ni_oi", "una_oi", "ogain", "una_x", "ebit_x", "oi", "clc_m", "ni_m", "cogs", "sm", "rd", "ga",
               "fin_inc", "fin_cost", "eqm", "fin", "pbt", "tax", "ni", "sbc", "ocf"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}
cQ = [L(4 + i) for i in range(7)]   # D E F G H I J
q1_25, q2_25, q3_25, q4_25, q1_26, q2_26, q3_26 = cQ

HKEYS = list(FN.YDATA) + ["y_clc", "y_ni", "y_una", "y_ni_oi", "y_clc_oi"]
HROW = {k: 4 + i for i, k in enumerate(HKEYS)}

sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝3Q26，2026-11-19 公布；截至 2026-12-21 無新季度實績）", "日期", None, DATADATE, None, "Derived", "最新季度實績 3Q26 業績公告（SEC 6-K 2026-11-19）；2026-12-21 前查無新季度實績")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", "Yahoo Finance（GitHub Actions）日線收盤的價格日")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "3Q26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "曆年制")
inp("px", f"現價（{PXD} 收盤，美元／ADS）", "美元", None, sg("px")[1], None, "Verified", sg("px")[5] + "；" + sg("px")[4], "Yahoo Finance 日線收盤（未還原股利）；單一來源；建置時讀資料檔、不寫死", "0.00")
inp("fxu", f"美元兌人民幣（1 美元折合人民幣；{FN.PXUSDCNY['date']} 收盤）", "人民幣/US$", None, sg("fxu")[1], None, "Verified", sg("fxu")[5], "換算 Tokenomics 美元計價的推論成本與目標價（目標價經下一列倒數）；匯率敏感度放在下一列", "0.0000")
inp("fxh", "1 人民幣折合美元（＝1 ÷ 美元兌人民幣）", "美元/人民幣", 0.142, "=1/@fxu@", 0.152, "Derived", "上一列的倒數；人民幣估值換成美元目標價", "低／高＝約 ±3%（人民幣兌美元走弱／走強）", "0.00000")
inp("ads_r", "每 ADS 代表的普通股數", "股", None, 4, None, "Verified", DF + "：one American depositary share representing four Class A ordinary shares", "", "0")
inp("sh_b", "加權平均普通股（基本，3Q26）", "百萬股", None, 5631, None, "Verified", D3 + "；" + sg("sh_b")[4], "20-F 封面已發行 5,693.6 百萬股（2025-12-31）；股東會總表決權約 5,692 百萬（2026-11-24）。本模型以 EPS 口徑的基本股數為流通股", "#,##0")
inp("sh_iss", "已發行普通股（20-F 封面，2025-12-31；2026-11-24 股東會總表決權約 5,692 百萬，一致）", "百萬股", None, sg("sh_20f")[1], None, "Verified", FN.DOC["F20"], "", "#,##0.0")
inp("sh_tr", "存託銀行保管、未流通的普通股（2025-12-31）", "百萬股", None, 78.477696, None, "Verified", DF + "：附註 17，78,477,696 股發給存託銀行、供日後員工行權用，不算流通在外", "已發行 5,693.6 含這一筆", "#,##0.0")
inp("opt_n", "未行使選擇權（2025-12-31）", "百萬股", None, 355.1891, None, "Verified", DF + "：附註 14，355,189,100 股，其中 291,003,700 股已可行使", "2026 年的新授予、行權與失效未取得", "#,##0.0")
inp("opt_k", "選擇權加權平均履約價（每普通股）", "美元", None, 0.0065, None, "Verified", DF + "：附註 14，US$0.0065", "接近零，經濟上等同 RSU", "0.0000")
inp("rsu_n", "未歸屬 RSU（2025-12-31）", "百萬股", None, 55.599296, None, "Verified", DF + "：附註 14，55,599,296 股", "規格第 3a 節：RSU 全額計入", "#,##0.0")
inp("dil", "稀釋係數（全部未行使選擇權與未歸屬 RSU 計入後的股數 ÷ 3Q26 基本加權股數 − 1）", "%", 0.0472, "=(@sh_iss@-@sh_tr@+@rsu_n@+@opt_n@*MAX(0,1-@opt_k@*@ads_r@/@px@))/@sh_b@-1", 0.075, "Derived", "（已發行 − 存託銀行保管未流通 ＋ RSU ＋ 選擇權庫藏股法）÷ 基本股數", "低＝公司 3Q26 每股盈餘的稀釋股數（5,897 ÷ 5,631），它把尚未認列的股票薪酬當成可買回股票的錢，所以偏低；高＝加計 2026 年新授予（未取得，Assumed）", "0.00%")
inp("sh_out", "流通 ADS 等值（基本股數 ÷ 每 ADS 股數）", "百萬 ADS", None, "=@sh_b@/@ads_r@", None, "Derived", "上列兩項", "", "#,##0.0")
inp("sh_ps", "同業比較用股數（已發行 − 存託銀行保管；基本口徑）", "百萬 ADS", None, "=(@sh_iss@-@sh_tr@)/@ads_r@", None, "Derived", "扣掉存託銀行保管未流通的 78.5 百萬股。同業 P/S 與歷史相對倍數的市值都用基本流通股，反推本公司每股也要除以同一種股數（2026-12-24 改；原本除以稀釋股數，低估約 3.5%）", "與同業檔、歷史相對倍數的市值口徑相同；DCF 仍用完全稀釋股數", "#,##0.0")
inp("sh_val", "評價日完全稀釋 ADS 等值", "百萬 ADS", None, "=@sh_out@*(1+@dil@)", None, "Derived", "流通 ADS x（1＋稀釋係數）", "", "#,##0.0")
inp("cash_c", "現金及約當現金（2026-09-30）", "百萬人民幣", None, 125518, None, "Verified", D3 + "；簡明合併資產負債表", "", "#,##0")
inp("st_inv", "短期投資", "百萬人民幣", None, 329862, None, "Verified", D3, "", "#,##0")
inp("cash_like", "類現金合計（現金＋短期投資；不含受限制現金 82,197）", "百萬人民幣", None, "=@cash_c@+@st_inv@", None, "Derived", "上列兩項相加；受限制現金依 DCF 規格 3a 排除", "", "#,##0")
inp("rcash", "受限制現金（不計入類現金）", "百萬人民幣", None, 82197, None, "Verified", D3, "", "#,##0")
inp("pay_m", "應付商家款", "百萬人民幣", None, 111966, None, "Verified", D3, "營運負債（結算浮存）", "#,##0")
inp("m_dep", "商家保證金", "百萬人民幣", None, 18895, None, "Verified", D3, "營運負債", "#,##0")
inp("flt_in", "商家浮存扣減旗標（1＝應付商家款＋商家保證金 − 受限制現金 視為類債，自類現金扣除；0＝視為營運負債）", "旗標", 0, 1, None, "Assumed", "DCF 標準規格 3a（客戶預付款與保證金屬類債務，自現金扣除）；現金與短期投資裡有 48,664 百萬是商家的錢（應付商家款 111,966＋商家保證金 18,895 − 已另列、未計入的受限制現金 82,197）", "v0.2 改（v0.1 為 0）；低案＝視為營運負債、不扣", "0")
inp("cmp_ev", "同業比較是否改用企業價值口徑（0＝P/S 股權口徑，規則預設；1＝同業中位 EV/S x 相對倍數 x 營收，再加自己的淨現金）", "旗標", None, 0, 1, "Assumed", "全類規則是 P/S 不加淨現金；拼多多的淨現金比 P/S 主腿算出的整個股權價值還大，股權口徑失真，所以並列企業價值口徑", "只作對照，不改規則；相對倍數沿用 P/S 序列算出的值，套到 EV/S 是近似", "0")
inp("ncr_baba", "淨現金 ÷ 近四季營收：阿里", "倍", None, (487929 - 269786.965) / (159320 * FN.PXUSDCNY["rate"]), None, "Derived", "software_ai/alibaba/data/inputs/in.csv：現金及其他流動投資 487,929 − 有息債務 269,787（百萬人民幣，2026-09-30）；營收＝同業檔 159,320 百萬美元 x 匯率", "不含股權投資", "0.00")
inp("ncr_mt", "淨現金 ÷ 近四季營收：美團", "倍", None, (157604.367 - 14418 - 79880.571 - 8086.964) / 411600, None, "Derived", "software_ai/meituan 模型股權橋（類現金 157,604 − 商家與用戶款 14,418 − 有息負債 79,881 − 租賃 8,087；2026-09-30）÷ 近四季營收", "", "0.00")
inp("ncr_ks", "淨現金 ÷ 近四季營收：快手", "倍", None, (100084 - 27311 - 15359 - 12060) / 145000, None, "Derived", "software_ai/kuaishou 模型（類現金 100,084 − 借款 27,311 − 可靈贖回負債 15,359 − 租賃 12,060；2026-09-30）÷ 近四季營收", "", "0.00")
inp("ncr_na", "淨現金 ÷ 近四季營收：京東、Sea、MercadoLibre（以 0 代入）", "倍", None, 0, None, "Assumed", "三家的淨現金這次沒有取得。對中位數幾乎沒有影響：京東本來就是最低、MercadoLibre 最高；Sea 要淨現金超過營收四成才會改變中位", "未取得，不是沒有", "0.00")
inp("cash_hc", "類現金計入比例（現金不分配折價：公司未派息、未回購，資金留在集團）", "%", 0.5, 1.0, 1.0, "Assumed", "DCF 規格 3a 預設全額（高案＝全額 100%，為上限、與基準同，不另列敏感度案）；公司 2023–2025 年未派息、未回購（20-F），市場可能不給全額價值；無折價實證", "低案＝只計半數", "0%")
inp("inv_v", "其他非流動資產（主要為長期定存、持有至到期與可供出售債券、權益法投資）", "百萬人民幣", None, 115747, None, "Verified", D3 + "；" + sg("oth_nca")[4], "", "#,##0")
inp("fv_hc", "其他非流動資產估值係數（相對帳面）", "倍", 0.85, 0.95, 1.0, "Assumed", "2025-12-31 其他非流動資產 104,723 百萬：定存與持有至到期債券 70,296、可供出售公債 32,150、權益法投資 1,870（20-F 附註 8）；98% 是定存與債券，帳面接近可變現價值", "", "0.00")
inp("debt0", "有息負債（可轉債已於 2025 年償還，無借款）", "百萬人民幣", None, 0, None, "Verified", D3 + "；" + sg("cb")[4], "", "#,##0")
inp("lease", "租賃負債（流動 2,365＋非流動 2,415）", "百萬人民幣", None, 4780, None, "Verified", D3, "DCF 規格 3a：租賃全額", "#,##0")
inp("lease_in", "租賃負債是否列入淨債務（0＝否；1＝是）", "旗標", 0, 1, None, "Assumed", "DCF 規格 3a 預設全額計入；低案＝不計", "", "0")
inp("nci_v", "非控制性權益（2026-09-30）", "百萬人民幣", None, 0, None, "Verified", D3 + "：資產負債表無非控制性權益列；淨利全數歸屬普通股股東", "", "#,##0")

sec("B. 營收：國內主站（線上行銷服務＋國內交易服務）與 Temu（跨境交易服務）；拆分為推估")
inp("temu_sh", "交易服務中 Temu 的占比（FY2025–FY2026 實績拆分用）", "%", 0.55, 0.65, 0.75, "Assumed",
    "公司只有單一分部、不揭露 Temu 營收（20-F）。依據：交易服務 FY2023 94.1→FY2024 195.9 十億（Temu 擴張期，+108%）；華泰證券 Temu 2026E GMV 593.7 十億（Interested-party），以 25% 左右抽成約 150 十億，相當交易服務的 6–7 成；其餘為多多買菜與國內佣金", "影響 FY2026 校準年的分部營收與利潤（合併數不變），進而影響預測期", "0%")
inp("g_q4oms", "線上行銷服務 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["oms"] - 0.05, f"=Q!{q3_26}{Qr['oms']}/Q!{q3_25}{Qr['oms']}-1", YOY3["oms"] + 0.03, "Derived", "3Q26 59,819 對 3Q25 53,348（Q 頁）", "低／高＝−5／+3 個百分點", "0.0%")
inp("g_q4ts", "交易服務 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["ts"] - 0.10, f"=Q!{q3_26}{Qr['ts']}/Q!{q3_25}{Qr['ts']}-1", YOY3["ts"] + 0.10, "Derived", "3Q26 48,522 對 3Q25 54,929（−11.7%）；1Q26 +19.9%、2Q26 +13.3%（Q 頁）；管理層稱跨境業務面對新的貿易與監管挑戰（Interested-party）", "低／高＝±10 個百分點", "0.0%")
inp("clc_g27", "國內主站營收年增：FY2027", "%", 0.02, 0.06, 0.10, "Assumed", "線上行銷服務 FY2024 +28.9%、FY2025 +10.0%、9M26 +6.1%、3Q26 +12.1%（Hist、Q 頁）；共識 FY2026 營收 466 十億（Interested-party，只作參照）", "", "0.0%")
inp("clc_g32", "國內主站營收年增：FY2032（FY2027 起線性）", "%", 0.015, 0.03, 0.05, "Assumed", "無證據；中國名目消費成長約中個位數、電商滲透已高", "", "0.0%")
inp("ni_g27", "Temu 營收年增：FY2027", "%", -0.10, 0.03, 0.15, "Assumed", "交易服務 3Q26 −11.7%（美國小額豁免取消、歐盟自 2026-07-01 每件 3 歐元關稅，背景資料見 README）；9M26 +6.2%", "", "0.0%")
inp("ni_g32", "Temu 營收年增：FY2032（FY2027 起線性）", "%", 0.0, 0.06, 0.10, "Assumed", "無證據", "", "0.0%")

sec("C. 首要承重：國內主站利潤率路徑（商家扶持與競爭下）與 Temu 利潤率路徑（情境；不含股票薪酬）")
inp("m_temuH", "Temu 經營利潤率（FY2025–FY2026 實績拆分與 Q4 26E 用；不含股票薪酬）", "%", -0.06, 0.0, 0.06, "Assumed",
    "公司未揭露；依據只有方向：全託管轉半託管與本地倉、美國小額豁免取消後投入（電話會議「strategic investment phase」，Interested-party）", "國內主站利潤率＝合併經營利潤（不含股票薪酬）扣 Temu 後的餘額（Derived）", "0.0%")
inp("m_q4clc", "國內主站 Q4 26E 經營利潤率（不含股票薪酬）", "%", 0.32, 0.36, 0.40, "Assumed",
    "推估實績（Q 頁，Temu 利潤率 0% 下）：4Q25 35.8%、1Q26 約 30%、2Q26 約 38%、3Q26 約 42%；第四季有雙 11、雙 12 行銷費用", "", "0.0%")
inp("mc27_A", "情境 A：國內主站經營利潤率 FY2027", "%", None, 0.38, None, "Assumed", "無證據；A＝商家扶持投入持平、廣告變現隨 AI 投放工具改善", "", "0.0%")
inp("mc27_B", "情境 B：同上", "%", None, 0.35, None, "Assumed", "同上；基準＝略低於 9M26 推估 37%：管理層稱仍在投資期、百億扶持延伸到研發生產與履約（Interested-party）", "", "0.0%")
inp("mc27_C", "情境 C：同上", "%", None, 0.30, None, "Assumed", "同上；C＝抖音、淘寶加碼補貼，「no platform is pulling back」（3Q26 電話會議，Interested-party）", "", "0.0%")
inp("mcT_A", "情境 A：國內主站經營利潤率 FY2029 起（長期）", "%", None, 0.38, None, "Assumed", "推估 FY2025 35.0%、9M26 37.1%（Hist、Q 頁，Temu 利潤率 0% 下）", "", "0.0%")
inp("mcT_B", "情境 B：同上", "%", None, 0.33, None, "Assumed", "同上；基準＝長期競爭與商家讓利使利潤率較 9M26 低約 4 個百分點", "", "0.0%")
inp("mcT_C", "情境 C：同上", "%", None, 0.25, None, "Assumed", "同上；C＝長期讓利戰（監管要求降低商家負擔、競爭補貼）", "", "0.0%")
inp("mc_adj", "國內主站長期利潤率平移（三情境 FY2027 起同加；敏感度與反解用）", "pt", -0.05, 0.0, 0.05, "Assumed", "首要承重變數的單一參數敏感度；基準 0", "", "0.0%")
inp("mn27_A", "情境 A：Temu 經營利潤率 FY2027", "%", None, 0.04, None, "Assumed", "無證據；A＝半託管與本地倉降低關稅影響、歐美以外市場擴張", "", "0.0%")
inp("mn27_B", "情境 B：同上", "%", None, 0.0, None, "Assumed", "同上；基準＝損益兩平", "", "0.0%")
inp("mn27_C", "情境 C：同上", "%", None, -0.06, None, "Assumed", "同上；C＝歐盟與美國再加徵、合規成本上升", "", "0.0%")
inp("mnT_A", "情境 A：Temu 經營利潤率 FY2030 起", "%", None, 0.08, None, "Assumed", "無證據；對照：跨境平台 Sea、MercadoLibre 的經營利潤率約一成上下（未逐家核對）", "", "0.0%")
inp("mnT_B", "情境 B：同上", "%", None, 0.03, None, "Assumed", "同上；基準", "", "0.0%")
inp("mnT_C", "情境 C：同上", "%", None, -0.04, None, "Assumed", "同上；C＝主要市場長期受限、持續虧損", "", "0.0%")
inp("u_pct", "未分配項目占營收（＝股票薪酬，近四季）", "%", UNAX_TTM * 1.3, f"=-Q!M{Qr['sbc']}/Q!M{Qr['rev']}", UNAX_TTM * 0.7, "Derived", "近四季股票薪酬 ÷ 營收（Q 頁）；分部利潤率不含股票薪酬，故另列", "負值＝費用", "0.00%")

sec("D. 次承重：AI 代理購物分流（侵蝕）與自用 AI（增量、降本）；推論成本只讀 Tokenomics 快照")
inp("mk", "線上行銷服務占國內主站營收（FY2025）", "%", None, f"=Hist!E{HROW['y_oms']}/Hist!E{HROW['y_clc']}", None, "Derived", "FY2025 線上行銷服務 217,783 ÷ 推估國內主站營收（Hist 頁）", "線上行銷服務全數屬國內主站（Temu 廣告收入未揭露，假設很小）", "0.0%")
inp("s26", "FY2026 經 AI 投放工具帶動的廣告消耗占比", "%", 0.05, 0.15, 0.30, "Assumed", "公司未揭露 AI 投放工具的消耗（未找到）", "只作 FY2026 校準年的分解，不改變 FY2026 營收", "0.0%")
inp("sai_A", "情境 A：FY2032 AI 工具帶動廣告消耗占比", "%", None, 0.50, None, "Assumed", "無證據", "", "0%")
inp("sai_B", "情境 B：同上", "%", None, 0.40, None, "Assumed", "同上；基準", "", "0%")
inp("sai_C", "情境 C：同上", "%", None, 0.30, None, "Assumed", "同上", "", "0%")
inp("rai_A", "情境 A：AI 帶動消耗的單位營收相對值 R（相對非 AI）", "倍", None, 1.08, None, "Assumed", "無證據；R＞1＝AI 推薦與投放提高商家出價（增量）", "", "0.00")
inp("rai_B", "情境 B：同上", "倍", None, 1.03, None, "Assumed", "同上；基準近 1", "", "0.00")
inp("rai_C", "情境 C：同上", "倍", None, 1.00, None, "Assumed", "同上；C＝AI 只改變買量方式、不增加預算", "", "0.00")
inp("lam_A", "情境 A：FY2032 經第三方 AI 代理下單的國內主站交易占比", "%", None, 0.03, None, "Assumed", "無證據；拼多多以推薦流量為主、搜尋占比較低", "第三方代理（通用聊天代理、競爭平台的購物代理）比價下單：交易仍在拼多多，但繞過廣告位", "0%")
inp("lam_B", "情境 B：同上", "%", None, 0.08, None, "Assumed", "同上；基準", "", "0%")
inp("lam_C", "情境 C：同上", "%", None, 0.18, None, "Assumed", "同上；C＝代理比價成為主要入口，壓縮廣告位", "", "0%")
inp("kl", "代理下單交易的營收流失比（相對經 App 下單）", "%", 0.2, 0.4, 0.6, "Assumed", "線上行銷服務約占國內主站營收 74%（mk）：代理下單不經廣告位，流失比高於樣板美團的 0.30；無證據", "", "0%")
inp("sav_A", "情境 A：FY2032 自用 AI 降低的成本占國內主站營收", "%", None, 0.010, None, "Assumed", "客服、審核與商家工具 AI 化的節省未揭露", "", "0.0%")
inp("sav_B", "情境 B：同上", "%", None, 0.005, None, "Assumed", "同上；基準", "", "0.0%")
inp("sav_C", "情境 C：同上", "%", None, 0.001, None, "Assumed", "同上", "", "0.0%")
inp("ses_A", "情境 A：FY2032 拼多多自有 AI 購物助理年對話次數", "十億次", None, 6.0, None, "Assumed", "公司未揭露自有 AI 助理與呼叫量（未找到）", "", "0.0")
inp("ses_B", "情境 B：同上", "十億次", None, 4.0, None, "Assumed", "同上", "", "0.0")
inp("ses_C", "情境 C：同上", "十億次", None, 2.0, None, "Assumed", "同上；C＝自有助理不普及（第三方代理分流高）", "", "0.0")
inp("tok_base", "每次對話 token 數（一般聊天總 token＝新鮮輸入＋快取輸入＋decode）", "token", None, tk_tok, None, "Analogy", f"Tokenomics {TKV} IF_TaskTokFresh／IF_TaskTokCached／IF_TaskTokDec 第 1 項（{SNAPSRC}）", "拼多多未揭露 token 量；類比聊天基數", "#,##0")
inp("tok_mult", "代理任務倍數（IF_TaskTokMult 第 1／2 項）", "倍", 1.0, tk_mult2, tk_mult2 * 2, "Analogy", f"Tokenomics {TKV} IF_TaskTokMult 第 2 項 {tk_mult2:.2f}（多步驟比價與下單）", "高案＝2 倍", "0.00")
inp("p1", "token 單價級距 1：全成本（IF_FullCostDefault_Luna，GB300 基準）", "US$/M", None, tk_p1, None, "Analogy", f"Tokenomics {TKV}；Luna 級（輕量模型）", "自營全成本口徑，非市場價", "0.0000")
inp("p2", "token 單價級距 2：全成本（IF_FullCostDefault_Terra，GB300 基準）", "US$/M", None, tk_p2, None, "Analogy", f"Tokenomics {TKV}；同上", "", "0.0000")
inp("p3", "token 單價級距 3：市場價（IF_Price*_Terra 依聊天 token 結構加權）", "US$/M", None, tk_p3, None, "Analogy", f"Tokenomics {TKV} IF_PriceFresh／IF_PriceCached／IF_PriceOut_Terra 依 IF_TaskTok 結構加權", "對外購買時的價格；上界", "0.0000")
inp("ptok_idx", "採用的單價級距（1／2／3）", "級", 1, 2, 3, "Analogy", "選擇哪一層 token 價格屬類比（G2 第 1 條）", "高案（3）為只動成本一邊的上界", "0")
inp("m_inc", "AI 增量營收的流入經營利潤比（邊際）", "%", 0.50, 0.75, 0.90, "Assumed", "廣告增量邊際利益高；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（流失營收）的流出經營利潤比（邊際）", "%", 0.60, 0.80, 0.95, "Assumed", "流失的廣告收入，平台成本不減；無揭露", "", "0%")

sec("E. 損益與現金流（比率參數基準＝近四季實績或 Assumed，逐列寫明）")
inp("cogs_pct", "營業成本率（近四季）", "%", COGS_PCT - 0.03, f"=Q!M{Qr['cogs']}/Q!M{Qr['rev']}", COGS_PCT + 0.03, "Derived", "營業成本 ÷ 營收，近四季（Q 頁）", "只影響毛利與營業費用的拆分，不影響經營利潤", "0.0%")
inp("og_f", "其他收益（損失）與匯兌淨額（年，FY2027 起；營業外，只進損益表、不進 DCF）", "百萬人民幣", None, 0.0, 3000.0, "Assumed", "近四季 −11,876（含 2Q26 其他損失 −7,399，公告未說明）；不可預測，基準 0", "", "#,##0")
inp("fin_net", "利息及投資收益淨額（年，近四季）", "百萬人民幣", FIN_NET * 0.6, f"=Q!M{Qr['fin_inc']}", FIN_NET * 1.2, "Derived", "近四季利息及投資收益（Q 頁）；類現金約 4,550 億人民幣的收益", "只影響 EPS 與損益表；類現金已在股權橋", "#,##0")
inp("tax", "稅率（NOPAT 與預測期損益）", "%", 0.15, 0.18, 0.25, "Assumed", "FY2025 有效稅率 18.0%、9M26 19.5%（含不可扣除的投資損失）；高新技術企業 15% 優惠至 2026 年、法定 25%（20-F）", "低＝15%、高＝法定 25%（優惠到期未續）", "0.0%")
inp("da26", "折舊攤銷 FY2026E", "百萬人民幣", 700, 1000, 1600, "Assumed", "FY2025 601.5、FY2024 708.8（20-F 現金流量表）；物業設備帳面 1,306 → 6,352（2026-09-30）使折舊上升；季報未列折舊（未找到）", "", "#,##0")
inp("capex_9m", "資本支出 9M26（推估＝物業設備帳面增加＋9M26 折舊）", "百萬人民幣", None, f"={sg('ppe')[1]}-{sg('ppe25')[1]}+0.75*@da26@", None, "Derived",
    "物業、設備及軟體 6,352（2026-09-30）− 1,306（2025-12-31）＋ 0.75 x FY2026E 折舊；季報未列購置支出（未找到）", "", "#,##0")
inp("capex_q4", "資本支出 Q4 26E（DCF stub 用）", "百萬人民幣", 1000, 2500, 4000, "Assumed", "9M26 推估約 5.8 十億（季均約 1.9）；管理層稱持續投資供應鏈（Interested-party，無金額）", "", "#,##0")
inp("capex26", "資本支出 FY2026E（＝9M26 推估＋Q4 26E）", "百萬人民幣", None, "=@capex_9m@+@capex_q4@", None, "Derived", "公式；區間由 capex_q4 帶動", "", "#,##0")
inp("capex_pct", "資本支出占營收（FY2027 起，持平）", "%", 0.005, 0.012, 0.025, "Assumed", "FY2025 1,145（0.27%）、FY2026E 約 1.8%（供應鏈與倉儲投資）", "", "0.0%")
inp("capex25", "資本支出 FY2025", "百萬人民幣", None, 1145.1, None, "Verified", DF + "：Our capital expenditures were RMB583.9 million in 2023, RMB967.1 million in 2024, and RMB1,145.1 million in 2025", "", "#,##0")
inp("life", "折舊年限（伺服器、倉儲與設備）", "年", 3, 4, 6, "Assumed", "公司未揭露加權年限；FY2025 折舊攤銷 601.5（20-F 現金流量表，與 da26 列同口徑）÷ 期初帳面 879 推不出年限（期初帳面小）", "", "0")
inp("wc_k", "營運資金增加占營收增量", "%", -0.10, 0.0, 0.03, "Assumed", "平台代收代付為負營運資金（應付商家款 111,966、商家保證金 18,895）；歷史比率未計算", "", "0%")
inp("dps0", "每 ADS 股利（美元；未派息）", "美元", None, 0.0, None, "Verified", DF + "：公司自上市以來未宣派或支付股利", "", "0.00")
inp("dps_g", "每 ADS 股利年增", "%", None, 0.0, None, "Assumed", "無股利政策", "", "0%")
inp("sbc_pct", "股票薪酬占營收（近四季；DCF 加回對照用，不進主模型）", "%", None, SBC_PCT, None, "Derived", "近四季股票薪酬 ÷ 營收（Q 頁）", "主模型已把股票薪酬計為費用（未分配項目）；Recon 並列加回讀數（G4 第 2 條）", "0.00%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（中國 10 年期國債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）；現金流為人民幣，照樣板美團用 CN（G11 第 5 條）；美國 10 年期 " + f"{RFUS['value']:.2%}" + " 列 Sens 對照", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta", "β（中國網路平台同業快手、騰訊 Blume β 的中位數；資料商 PDD β −0.11 不用）", "倍", 0.80, "=(0.67*1.27+0.33+0.67*0.75+0.33)/2", 1.30, "Analogy", "software_ai/kuaishou/data/inputs/in.csv beta 列（StockAnalysis 1.27，Blume 1.18）；software_ai/tencent/data/inputs/in.csv beta 列（StockAnalysis 0.75，Blume 0.83）；兩家中位數＝平均；與樣板美團同口徑", "低＝0.80、高＝1.30（與美團同區間）；PDD 自身 StockAnalysis 5 年 β −0.11（2026-12-11 頁面），負值不可用", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%；與樣板美團相同", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.008, 0.015, 0.03, "Assumed", "無有息負債，只影響租賃部分；與樣板相同", "", "0.0%")
inp("g_tv", "永續成長率（人民幣名目）", "%", 0.015, 0.02, 0.025, "Assumed", "與樣板美團同：人民幣名目永續成長不宜高於人民幣長期無風險利率太多；RONIC＝WACC 時 g 只經 (1+g) 影響", "", "0.0%")
REL_LO, REL_HI = RMG["ps_stats"]["min"], RMG["ps_stats"]["max"]          # 自身近 20 季相對 P/S 的最低、最高
REL_CAP = min(max(RMG["geo_base"], REL_LO), REL_HI)                       # 相對倍數不得超出自身近 20 季範圍（2026-12-24）
REL_CLIPPED = abs(REL_CAP - RMG["geo_base"]) > 1e-9
inp("rel_adj", "同業倍數相對調整：相對倍數（本公司 ÷ 同業；歷史 PS 與 PSG 兩讀數幾何平均）", "倍", (None if REL_CAP <= REL_LO + 1e-9 else max(RMG["sens"]["low"], REL_LO)), REL_CAP, min(RMG["sens"]["high"], REL_HI), "Derived", "software_ai/data/relmult_hist/out/pdd.json：geo_base；" + RMG["base_source"] + "；規格 docs/plan/歷史相對倍數_PS與PSG.md", "G5 第 1 條：基準與低／高都限制在自身近 20 季相對 P/S 的最低與最高之間；Sens 另列只用 PS、只用 PSG 兩案", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取歷史資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；比照樣板", "只影響 EV 小於 0 的情境", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（3Q26 財報前，美元；已過時）", "美元", None, 114.92, None, "Interested-party", sg("cons_tp")[5] + "；" + sg("cons_tp")[4], "來源誘因：賣方預估；資料日 2026-09-10，只作對照，不進模型", "0.00")

NAMES_SCN = {f"{p}_{s}" for p in ("mc27", "mcT", "mn27", "mnT", "sai", "rai", "lam", "sav", "ses", "tpw") for s in "ABC"}
SENS_SKIP = set()
SENS_NOMODEL = {"sbc_pct"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_pdd.py（寫出 data/facts_pdd.csv）、research_pdd.md；寫死的輸入由 data/inputs/in.csv 擁有；推論成本只讀 data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0）。金額百萬人民幣，每 ADS 值先以人民幣算、再轉美元；曆年制；US GAAP。", None)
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
for k, lab, unit, pre, fm in (("scn_mc27", "國內主站經營利潤率 FY2027", "%", "mc27", "0.0%"), ("scn_mcT", "國內主站經營利潤率 FY2029 起", "%", "mcT", "0.0%"),
                              ("scn_mn27", "Temu 經營利潤率 FY2027", "%", "mn27", "0.0%"), ("scn_mnT", "Temu 經營利潤率 FY2030 起", "%", "mnT", "0.0%"),
                              ("scn_lam", "FY2032 第三方 AI 代理下單占比", "%", "lam", "0%"), ("scn_sai", "FY2032 AI 工具帶動廣告消耗占比", "%", "sai", "0%"),
                              ("scn_rai", "AI 帶動消耗的單位營收相對值 R", "倍", "rai", "0.00"), ("scn_sav", "FY2032 自用 AI 降本占國內主站營收", "%", "sav", "0.0%"),
                              ("scn_ses", "FY2032 自有 AI 購物助理對話次數（十億次）", "十億次", "ses", "0.0"), ("scn_w", "情境權重", "%", "tpw", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, s in zip("DEF", "ABC"):
        put(IN, f"{col}{r}", f"=E{INR[pre + '_' + s]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {pre}_A／{pre}_B／{pre}_C；三情境在國內主站與 Temu 利潤率路徑（首要）與 AI 驅動（次要）分化（見 README『情境分化依據』）")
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
put(Q, "A1", "Q — 歷史事實（PDD 6-K 業績公告；逐列來源。百萬人民幣；2025 各季公告千元 ÷ 1,000）", BOLD)
put(Q, "A2", "K＝FY2025（1Q25–4Q25 加總）、L＝9M26 實績、M＝近四季（4Q25–3Q26）、N＝Q4 26E（In 頁成長率與利潤率）、O＝FY2026E（L＋N）。國內主站與 Temu 的營收與經營利潤為推估（Derived，依 In 頁 temu_sh、m_temuH）；公司只有單一分部。全文逐列見 data/facts_pdd.csv。", None)
QH = ["鍵", "指標", "單位"] + FN.QS + ["FY2025", "9M26A", "近四季", "Q4 26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
TH, MT = I("temu_sh"), I("m_temuH")
DERIVQ = {"clc_rev": "={c}{oms}+{c}{ts}*(1-" + TH + ")", "ni_rev": "={c}{ts}*" + TH, "una_oi": "=-{c}{sbc}", "ogain": "=0",
          "una_x": "={c}{una_oi}-{c}{ogain}", "ebit_x": "={c}{oi}-{c}{ogain}", "ni_oi": "={c}{ni_rev}*" + MT, "clc_oi": "={c}{ebit_x}-{c}{ni_oi}-{c}{una_x}",
          "clc_m": "={c}{clc_oi}/{c}{clc_rev}", "ni_m": "={c}{ni_oi}/{c}{ni_rev}", "fin": "={c}{fin_inc}+{c}{fin_cost}", "pbt": "={c}{oi}+{c}{fin}+{c}{eqm}"}
LINQ = {"clc_rev", "ni_rev", "una_oi", "ogain", "una_x", "ebit_x", "ni_oi", "clc_oi", "fin", "pbt"}
QLAB2 = {"clc_rev": "國內主站營收（推估：線上行銷服務＋交易服務 x (1 − Temu 占比)；Derived）", "ni_rev": "Temu 營收（推估：交易服務 x Temu 占比；Derived）",
         "clc_oi": "國內主站經營利潤（不含股票薪酬；＝合併 − Temu − 未分配；Derived）", "ni_oi": "Temu 經營利潤（推估：Temu 營收 x In 頁 m_temuH；Derived）",
         "una_oi": "未分配項目（＝ −股票薪酬；Derived）", "ogain": "其他利得（PDD 經營利潤不含其他收益；恆為 0）", "una_x": "未分配項目（不含其他利得；Derived）",
         "ebit_x": "經營利潤（DCF 用；＝US GAAP 經營利潤，Derived）", "clc_m": "國內主站經營利潤率（推估；Derived）", "ni_m": "Temu 經營利潤率（推估；Derived）",
         "fin": "營業外淨額（利息及投資收益＋匯兌＋其他；Derived）", "pbt": "稅前利潤（含權益法；Derived）"}
PCTQ = {"clc_m", "ni_m"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k)
    put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k))
    put(Q, f"C{rr}", "%" if k in PCTQ else FN.QUNIT.get(k, "百萬人民幣"))
    fm = "0.0%" if k in PCTQ else "#,##0.0"
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            put(Q, f"{QC[q]}{rr}", v, BLUE, None, fm)
        put(Q, f"K{rr}", f"=SUM({q1_25}{rr}:{q4_25}{rr})", None, None, fm)
        put(Q, f"L{rr}", f"=SUM({q1_26}{rr}:{q3_26}{rr})", None, None, fm)
        put(Q, f"M{rr}", f"=SUM({q4_25}{rr}:{q3_26}{rr})", None, None, fm)
        put(Q, f"O{rr}", f"=L{rr}+N{rr}", None, None, fm)
    if k in DERIVQ:
        for c in cQ + ["K", "L", "M", "N", "O"]:
            put(Q, f"{c}{rr}", DERIVQ[k].format(c=c, **QROW), None, None, fm)
        if k in LINQ:
            put(Q, f"O{rr}", f"=L{rr}+N{rr}", None, None, fm)
    tag = "Derived" if k in DERIVQ else "Verified"
    put(Q, f"P{rr}", tag)
    put(Q, f"Q{rr}", ("由上列 Derived；推估拆分見 In 頁 temu_sh、m_temuH" if k in ("clc_rev", "ni_rev", "clc_oi", "ni_oi", "clc_m", "ni_m") else "由上列 Derived") if tag == "Derived" else
        "PDD 6-K 業績公告（3Q26：" + D3 + "；各季網址見 facts_pdd.csv）；" + FN.QBASIS.get(k, "公告單季值"))
R_ = QROW
O_ = lambda k: f"N{R_[k]}"
put(Q, O_("oms"), f"={q4_25}{R_['oms']}*(1+{I('g_q4oms')})", None, None, "#,##0.0")
put(Q, O_("ts"), f"={q4_25}{R_['ts']}*(1+{I('g_q4ts')})", None, None, "#,##0.0")
put(Q, O_("rev"), f"={O_('oms')}+{O_('ts')}", None, None, "#,##0.0")
put(Q, O_("clc_oi"), f"={O_('clc_rev')}*{I('m_q4clc')}", None, None, "#,##0.0")
put(Q, O_("una_oi"), f"={O_('rev')}*{I('u_pct')}", None, None, "#,##0.0")
put(Q, O_("ebit_x"), f"={O_('clc_oi')}+{O_('ni_oi')}+{O_('una_x')}", None, None, "#,##0.0")
put(Q, O_("oi"), f"={O_('ebit_x')}+{O_('ogain')}", None, None, "#,##0.0")
put(Q, O_("cogs"), f"={I('cogs_pct')}*{O_('rev')}", None, None, "#,##0.0")
put(Q, O_("fin_inc"), f"={I('fin_net')}/4", None, None, "#,##0.0")
put(Q, O_("fin_cost"), "=0", None, None, "#,##0.0")
put(Q, O_("eqm"), "=0", None, None, "#,##0.0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0.0")
put(Q, O_("sbc"), f"=-{O_('una_oi')}", None, None, "#,##0.0")
for k in ("sm", "rd", "ga", "ocf"):
    Q[f"N{R_[k]}"].value = None; Q[f"O{R_[k]}"].value = None
QSR = QROW["ocf"] + 3
put(Q, f"A{QSR}", "單點事實（facts_pdd.py 的 SINGLE；數值＝D 欄）", BOLD)
for j, h in enumerate(["鍵", "指標", "單位", "數值", "期間／日期", "口徑", "標記", "出處", "來源誘因"]):
    put(Q, f"{L(j+1)}{QSR+1}", h, BOLD, HDR)
QS1 = {}
rr = QSR + 2
for k, (m, v, u, p, b, s_, t, inc) in FN.SINGLE.items():
    QS1[k] = rr
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", m); put(Q, f"C{rr}", u); put(Q, f"D{rr}", v, BLUE); put(Q, f"E{rr}", p); put(Q, f"F{rr}", b); put(Q, f"G{rr}", t); put(Q, f"H{rr}", s_); put(Q, f"I{rr}", inc)
    rr += 1
QS1["fxh"] = rr   # 閱讀頁換算每 ADS 盈餘用（人民幣 → 美元）；與 In 頁 fxh 同式
put(Q, f"A{rr}", "fxh"); put(Q, f"B{rr}", "1 人民幣折合美元（＝1 ÷ 上一列 fxu）"); put(Q, f"C{rr}", "美元/人民幣"); put(Q, f"D{rr}", f"=1/D{QS1['fxu']}", None, None, "0.0000"); put(Q, f"E{rr}", FN.SINGLE["fxu"][3]); put(Q, f"G{rr}", "Derived")
rr += 1
put(Q, f"A{rr+1}", "未找到清單（不估計）", BOLD)
for i_, nf in enumerate(FN.NOTFOUND):
    put(Q, f"A{rr+2+i_}", f"未找到：{nf}")
Q.column_dimensions["B"].width = 50

# =====================================================================================
# Hist 頁：年度歷史（FY2023–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；百萬人民幣，US GAAP）。FY2023 取 4Q24 業績公告比較欄，FY2024 取 4Q25 業績公告、FY2025 取經查核的 20-F；資本支出與折舊取 20-F。分部拆分只做 FY2025（推估）", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = HROW
for k, (lab, vals) in FN.YDATA.items():
    rr = HR_[k]
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for j, v in enumerate(vals):
        if v is not None: put(HS, f"{L(3+j)}{rr}", round(v, 3), BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "PDD 第四季業績公告（FY2023 比較欄：" + FN.DOC["4Q24"] + "；FY2024、FY2025：" + D4 + "）；資本支出與折舊：" + DF)
HD = {"y_clc": ("國內主站營收（推估，FY2025）", "=E{y_oms}+E{y_ts}*(1-" + TH + ")"), "y_ni": ("Temu 營收（推估，FY2025）", "=E{y_ts}*" + TH),
      "y_una": ("未分配項目（＝ −股票薪酬）", None), "y_ni_oi": ("Temu 經營利潤（推估，FY2025）", "=E{y_ni}*" + MT),
      "y_clc_oi": ("國內主站經營利潤（推估，FY2025；不含股票薪酬）", "=E{y_oi}-E{y_ni_oi}-E{y_una}")}
for k, (lab, f) in HD.items():
    rr = HR_[k]
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    if k == "y_una":
        for j in range(3):
            c = L(3 + j); put(HS, f"{c}{rr}", f"=-{c}{HR_['y_sbc']}", None, None, "#,##0.0")
    else:
        put(HS, f"E{rr}", f.format(**HR_), None, None, "#,##0.0")
    put(HS, f"F{rr}", "Derived"); put(HS, f"G{rr}", "由上列與 In 頁 temu_sh、m_temuH 推得（Assumed 拆分）")
rr = HR_["y_clc_oi"] + 1
HCHK = rr
put(HS, f"A{rr}", "檢查：線上行銷服務＋交易服務 − 營收")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_oms']}+{c}{HR_['y_ts']}-{c}{HR_['y_rev']}", None, None, "0.000")
rr += 1
put(HS, f"A{rr}", "檢查：分部營收合計 − 營收（FY2025）")
put(HS, f"E{rr}", f"=E{HR_['y_clc']}+E{HR_['y_ni']}-E{HR_['y_rev']}", None, None, "0.000")
rr += 1
put(HS, f"A{rr}", "檢查：分部經營利潤合計＋未分配 − 經營利潤（FY2025）")
put(HS, f"E{rr}", f"=E{HR_['y_clc_oi']}+E{HR_['y_ni_oi']}+E{HR_['y_una']}-E{HR_['y_oi']}", None, None, "0.000")
rr += 1
HNG = rr
put(HS, f"A{rr}", "經營利潤率（不含股票薪酬＝公司非 GAAP 口徑；Derived）")
for j in range(3):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"=({c}{HR_['y_oi']}+{c}{HR_['y_sbc']})/{c}{HR_['y_rev']}", None, None, "0.0%")
rr += 1
HMRG = rr
put(HS, f"A{rr}", "國內主站經營利潤率（推估，FY2025；Derived）")
put(HS, f"E{rr}", f"=E{HR_['y_clc_oi']}/E{HR_['y_clc']}", None, None, "0.0%")
rr += 1
put(HS, f"A{rr}", "交易服務年增（Temu 擴張與關稅影響的可觀察量；Derived）")
for j in (1, 2):
    c, p = L(3 + j), L(2 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_ts']}/{p}{HR_['y_ts']}-1", None, None, "0.0%")
HS.column_dimensions["A"].width = 52

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 推估分部與損益（百萬人民幣；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E＝9M26 實績＋Q4 預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（電商平台：廣告＋交易抽成 × 代理購物）：國內主站經營利潤＝利潤率路徑 m(t) x（國內主站營收 − AI 增量變動 − AI 侵蝕）＋ AI 淨效果。"
    "國內主站營收＝基礎營收 x（1 − 代理下單占比 λ x 營收流失比 k）＋ 廣告收入 x（1 − λ）x AI 工具占比 s x（R − 1）。AI 經營利潤層＝增量 x 邊際 ＋ 侵蝕 x 邊際 ＋ 自用 AI 降本 − 推論成本（自有助理對話次數 x token x 單價 x 匯率；讀 Tokenomics）。"
    "Temu 經營利潤＝Temu 營收 x 利潤率路徑；未分配項目＝營收 x 近四季股票薪酬比率。分部利潤率不含股票薪酬。營業外（利息及投資收益）只進損益表；DCF 用經營利潤。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, SR_, CR, MR, NR = 5, 6, 7, 8, 9
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{SR_}", "AI 爬升比例（FY2026＝0，FY2032＝1）"); put(PL, f"B{SR_}", "比例")
put(PL, f"A{CR}", "成長率收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
put(PL, f"A{MR}", "國內主站利潤率路徑比例（FY2027＝0，FY2029 起＝1）"); put(PL, f"B{MR}", "比例")
put(PL, f"A{NR}", "Temu 利潤率路徑比例（FY2027＝0，FY2030 起＝1）"); put(PL, f"B{NR}", "比例")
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
LABEL = {"clc_base": ("命題模組：國內主站基礎營收（未計 AI 增量與侵蝕）", "百萬人民幣"), "lam": ("第三方 AI 代理下單占比 λ", "%"),
         "ero": ("命題模組：AI 侵蝕＝代理下單流失營收 −λ・k・基礎營收", "百萬人民幣"), "mkt": ("廣告收入（基礎營收 x 線上行銷占比）", "百萬人民幣"),
         "sh": ("AI 工具帶動廣告消耗占比 s", "%"), "reff": ("AI 帶動消耗的單位營收係數 R（相對非 AI）", "倍"), "inc": ("AI 增量：(1−λ)・廣告收入・s・(R−1)", "百萬人民幣"),
         "clc": ("國內主站營收（推估分部）", "百萬人民幣"), "chk_id": ("檢查：國內主站營收 − [基礎 x (1−λk) ＋ 增量]", "百萬人民幣"),
         "ni_r": ("Temu 營收（推估分部）", "百萬人民幣"), "rev": ("合併營收", "百萬人民幣"), "chk_seg": ("檢查：分部合計 − 合併營收", "百萬人民幣"),
         "mclc": ("國內主站經營利潤率路徑 m（不含 AI 淨效果、不含股票薪酬）", "%"), "dinc": ("AI 增量相對 FY2026 校準年", "百萬人民幣"),
         "clc_core": ("國內主站經營利潤：利潤率路徑 x（營收 − 增量變動 − 侵蝕）", "百萬人民幣"), "sav": ("自用 AI 降本", "百萬人民幣"),
         "ses": ("自有 AI 購物助理對話次數", "十億次"), "inf": ("自有 AI 助理推論成本（讀 Tokenomics 全成本，類比）", "百萬人民幣"), "dinf": ("推論成本相對 FY2026 校準年", "百萬人民幣"),
         "ai_net": ("AI 淨效果（營收與成本層：增量 + 侵蝕 + 降本 − 推論成本）", "百萬人民幣"),
         "ai_oi": ("AI 淨效果（經營利潤層，相對 FY2026：增量 x 邊際 + 侵蝕 x 邊際 + 降本 − 推論成本）", "百萬人民幣"),
         "clc_oi": ("國內主站經營利潤（推估分部，不含股票薪酬）", "百萬人民幣"), "clc_m": ("國內主站經營利潤率（含 AI）", "%"), "mni": ("Temu 利潤率路徑", "%"),
         "ni_oi": ("Temu 經營利潤（推估分部）", "百萬人民幣"), "una": ("未分配項目（＝ −股票薪酬）", "百萬人民幣"),
         "ebit": ("經營利潤（分部合計＋未分配；DCF 用）", "百萬人民幣"), "chk_oi": ("檢查：分部經營利潤＋未分配 − 經營利潤（DCF 用）", "百萬人民幣"),
         "ogain": ("其他利得（PDD 經營利潤不含；恆為 0）", "百萬人民幣"), "oi": ("經營利潤（US GAAP）", "百萬人民幣"), "om": ("經營利潤率", "%"),
         "da": ("折舊攤銷", "百萬人民幣"), "capex": ("資本支出", "百萬人民幣"),
         "cogs": ("營業成本", "百萬人民幣"), "gp": ("毛利", "百萬人民幣"), "opx": ("營業費用（淨，殘差＝毛利 − 經營利潤）", "百萬人民幣"), "nonop": ("營業外淨額（利息及投資收益、匯兌、其他、權益法）", "百萬人民幣"),
         "pbt": ("稅前利潤", "百萬人民幣"), "tax": ("所得稅", "百萬人民幣"), "ni": ("淨利", "百萬人民幣"), "eps": ("EPS（每 ADS 盈餘＝淨利 ÷ 完全稀釋 ADS，人民幣）", "人民幣")}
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
            f["rev"] = f"=Hist!{hc}{HR_['y_rev']}"
            f["oi"] = f"=Hist!{hc}{HR_['y_oi']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["ni"] = f"=Hist!{hc}{HR_['y_np']}"
            f["da"] = f"=Hist!{hc}{HR_['y_da']}"
            f["capex"] = f"=Hist!{hc}{HR_['y_capex']}"
            f["ogain"] = 0
            f["una"] = f"=Hist!{hc}{HR_['y_una']}"
            f["cogs"] = f"=Hist!{hc}{HR_['y_cogs']}"; f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["nonop"] = f"=Hist!{hc}{HR_['y_fin']}+Hist!{hc}{HR_['y_eqm']}"; f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["tax"] = f"=Hist!{hc}{HR_['y_tax']}"
            if j == 2:
                f["clc"] = f"=Hist!{hc}{HR_['y_clc']}"; f["ni_r"] = f"=Hist!{hc}{HR_['y_ni']}"
                f["chk_seg"] = f"={c}{R['clc']}+{c}{R['ni_r']}-{c}{R['rev']}"
                f["clc_oi"] = f"=Hist!{hc}{HR_['y_clc_oi']}"; f["ni_oi"] = f"=Hist!{hc}{HR_['y_ni_oi']}"
                f["clc_m"] = f"={c}{R['clc_oi']}/{c}{R['clc']}"
                f["ebit"] = f"={c}{R['clc_oi']}+{c}{R['ni_oi']}+{c}{R['una']}"
                f["chk_oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}-{c}{R['oi']}"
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
                f["da"] = f"={I('da26')}"; f["capex"] = f"={I('capex26')}"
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
                f["ogain"] = 0
                f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['dinf']}"
                f["nonop"] = f"={I('fin_net')}+{I('og_f')}"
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
put(PL, f"A{row}", "標準損益表（情境 B；US GAAP 合併，百萬人民幣，每 ADS 盈餘人民幣）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [("rev", "營收", "百萬人民幣", lambda c, j: f"={c}{RB['rev']}"), ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
           ("cogs", "營業成本（COGS）", "百萬人民幣", lambda c, j: f"={c}{RB['cogs']}"), ("gp", "毛利", "百萬人民幣", lambda c, j: f"={c}{RB['gp']}"),
           ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用（淨）", "百萬人民幣", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬人民幣", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "百萬人民幣", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬人民幣", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬人民幣", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利", "百萬人民幣", lambda c, j: f"={c}{RB['ni']}"), ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（每 ADS 盈餘＝淨利 ÷ 完全稀釋 ADS，人民幣；FY2023A–FY2025A 見公告）", "人民幣", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": f"={c}{IX['gm']}", "r_opm": f"={c}{IX['opm']}", "r_nm": f"={c}{IX['nm']}",
             "r_niy": (f'=IF({CL[j-1]}{IX["ni"]}<=0,"N/M",{c}{IX["ni"]}/{CL[j-1]}{IX["ni"]}-1)' if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：US GAAP 合併（非經調整，股票薪酬計為費用）；營業利益＝公司 Operating profit。營業費用為殘差（毛利 − 營業利益）。營業外＝利息及投資收益、匯兌、其他收益與權益法損益（預測期只計利息及投資收益）。FY2026E＝9M26 實績＋Q4 預測。每 ADS 盈餘＝淨利 ÷ 完全稀釋 ADS；預測期稅率 18%（Assumed）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，百萬人民幣）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[2:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：AI 恆等式（國內主站營收）差額（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_id']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部經營利潤＋未分配＋其他利得 − 經營利潤（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_oi']})" for c in CL[2:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬已計為費用、不加回）", BOLD)
put(DC, "A2", "金額百萬人民幣。期中折現；FY2026 只計評價日（2026-09-30）之後的 Q4 stub（以 Q 頁 Q4 26E 經營利潤、In 頁 FY2026E 折舊的四分之一與 Q4 資本支出直接算）。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（虧損年度不認列稅盾，DCF 規格 v1.1）。折舊攤銷隨前期資本支出滾動（PL 頁）。EBIT 不含利息及投資收益，類現金已在股權橋。收支關卡取全年 FCFF。", None)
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
    for k, lab in (("oi", "營業利益（EBIT；不含利息及投資收益與權益法損益）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) x 稅率"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 Q4 stub FCFF（Q4 26E EBIT x (1−稅率) ＋ 折舊 ÷ 4 − Q4 資本支出）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算有息負債 x 稅前負債成本 x (1 − 稅率)；未計類現金利息收入，故偏保守）"),
                   ("div", "股利（每 ADS 股利 ÷ 1 人民幣折合美元 x 流通 ADS；目前未派息）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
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
            put(DC, f"{c}{rows['stub']}", f"=Q!N{QROW['ebit_x']}-MAX(0,Q!N{QROW['ebit_x']})*{I('tax')}+{I('da26')}/4-{I('capex_q4')}", None, None, "#,##0.0")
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
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub）；股利為 0（未派息）。公司無有息負債，稅後利息為 0；類現金（約 4,554 億人民幣）的利息收入未納入，收支關卡因此偏保守；理由是 FCFF 與股權橋已把類現金當作可分配資產。")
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
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；美元／ADS）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點；人民幣估值以 In 頁「1 人民幣折合美元」轉為美元；股數以 ADS 等值計（1 ADS＝4 股）。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以基本流通股數（同業市值口徑一致；市值型倍數不再扣非控制性權益）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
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
               ("kdat", "稅後負債成本"), ("emkt", "股權市值（百萬人民幣，現價 ÷ 1 人民幣折合美元 x 完全稀釋 ADS）"), ("dmkt", "有息負債加租賃負債（百萬人民幣；租賃依旗標）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋類現金（現金＋短期投資，2026-09-30；x 計入比例 − 商家浮存旗標 x 淨浮存）"), ("fvnc", "＋其他非流動資產（定存與債券為主；帳面 x 估值係數 x 計入比例）"), ("debt", "− 有息負債（無）"),
               ("lease", "− 租賃負債（旗標 lease_in＝1 時）"), ("nci", "− 非控制性權益"), ("eqv", "股權價值"), ("shr", "每 ADS 價值（人民幣，評價日）"), ("shv", "每 ADS 價值（美元，評價日）"), ("shvf", "加權用每 ADS 價值（美元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每 ADS（美元；類現金、其他非流動資產 − 有息負債 − 租賃 − 非控制性權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（美元；加權用每 ADS 價值 x (1+ke) − 股利）"),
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
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬人民幣）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬人民幣；市值口徑，不再扣非控制性權益）"), ("ps_ps", "主腿每 ADS 價值（美元，目標時點）＝主腿股權價值 ÷ 基本流通股數")):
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
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每 ADS，美元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（DCF 含非營運淨資產、P/S 主腿不加淨現金；每股，取負號）"),
               ("gp_rerate", "其中相對倍數重估（相對倍數由現行本公司÷同業中位回到 rel_mult 的主腿每股差）"),
               ("gp_mult", "其中倍數與口徑（現行 P/S 乘目標時點 TTM 營收 − 加回版 DCF 企業價值，每股）"),
               ("gp_time", "其中時點（DCF 由評價日推到目標時點並扣股利的差；P/S 主腿直接在目標時點）"), ("gp_chk", "檢查：分項合計 − 落差"),
               ("gp_dcfmult", "DCF 隱含 P/S（DCF 目標時點股權價值 ÷ TTM 營收）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（分母＝情境 B 模型，美元換算）"),
               ("gate_A", "收支合計 A（百萬人民幣，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（經營利潤層，相對 FY2026）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收與成本層，增量 + 侵蝕 + 降本 − 推論成本）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E 經營利潤層：情境 A − 情境 C（百萬人民幣）"); r += 1
VR["ero_B"] = r; put(V, f"A{r}", "AI 侵蝕（第三方代理分流）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["mc28"] = r; put(V, f"A{r}", "國內主站經營利潤率 FY2028E（含 AI）：A／B／C"); r += 1
VR["clc32"] = r; put(V, f"A{r}", "國內主站經營利潤 FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["temu32"] = r; put(V, f"A{r}", "Temu 經營利潤 FY2032E：A／B／C（百萬人民幣）"); r += 1

for k_, lab_ in (("evs_med", "對照（不進加權）：同業中位 EV/S（P/S − 淨現金 ÷ 近四季營收）"), ("ev_cmp", "對照（不進加權）：企業價值口徑的同業比較目標價（情境加權；美元／ADS）"), ("ev_tp", "對照（不進加權）：同業比較改用企業價值口徑時的加權目標價（美元／ADS）"), ("ev_up", "對照（不進加權）：上列相對現價的上檔空間")):
    VR[k_] = r; put(V, f"A{r}", lab_); r += 1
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
EVMED = "MEDIAN(" + ",".join(f"$B${VR['peers'][t_]}-{I(k_)}" for t_, k_ in (("BABA", "ncr_baba"), ("JD", "ncr_na"), ("MEITUAN", "ncr_mt"), ("KUAISHOU", "ncr_ks"), ("SE", "ncr_na"), ("MELI", "ncr_na"))) + ")"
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
    put(V, f"{c}{VR['ncash']}", f"={I('cash_like')}*{I('cash_hc')}-{I('flt_in')}*({I('pay_m')}+{I('m_dep')}-{I('rcash')})", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvnc']}", f"={I('inv_v')}*{I('fv_hc')}*{I('cash_hc')}", None, None, "#,##0.0")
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
    put(V, f"{c}{VR['ps_eq']}", f"=IF({I('cmp_ev')}=1,{EVMED}*$B${VR['rel']}*{c}{VR['ttm_t']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']},$B${VR['ps_x']}*{c}{VR['ttm_t']})", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_ps')}*{I('fxh')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ero_B']}", f"=PL!{CL[9]}{R['ero']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['mc28']}", f"=PL!{CL[5]}{R['clc_m']}", None, None, "0.0%")
    put(V, f"{c}{VR['clc32']}", f"=PL!{CL[9]}{R['clc_oi']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['temu32']}", f"=PL!{CL[9]}{R['ni_oi']}", None, None, "#,##0.0")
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
put(V, f"B{VR['evs_med']}", "=" + EVMED, None, None, "0.00")
put(V, f"B{VR['ev_cmp']}", "=(" + "+".join(f"{I('tpw_' + s_)}*({EVMED}*$B${VR['rel']}*{c_}{VR['ttm_t']}+{c_}{VR['ncash']}+{c_}{VR['fvnc']}+{c_}{VR['debt']}+{c_}{VR['lease']})" for s_, c_ in zip("ABC", "BCD")) + f")/{I('sh_ps')}*{I('fxh')}", None, None, "0.00")
put(V, f"B{VR['ev_tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['ev_cmp']}", None, None, "0.00")
put(V, f"B{VR['ev_up']}", f"=B{VR['ev_tp']}/B{VR['px']}-1", None, None, "0.0%")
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權；人民幣估值以 1 人民幣折合美元換算", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本流通股數（同業市值也用基本股數）；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"{PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis 36 位分析師，資料日 2026-09-10（3Q26 財報前）；只作對照",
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
put(RV, "A2", "FCFF 對 FY2028–FY2032 利潤率為線性（以 EBIT x (1 − 稅率) 計，隱含解不套用虧損年度無稅盾），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。兩種讀法：(1) 合併經營利潤率；(2) 只把國內主站利潤率路徑換成統一值、Temu 與未分配照情境 B——直接回答「市場定價隱含什麼國內主站利潤率」。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（美元／ADS）"), ("eqt", "現價隱含股權價值（百萬人民幣）"), ("evr", "現價隱含企業價值 EV（扣類現金與其他非流動資產（依 Val 頁股權橋口徑），加有息負債、非控制性權益；租賃依旗標）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率（不含其他利得）"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"),
               ("cev0", "EV(國內主站利潤率＝0)"), ("cev1", "EV(國內主站利潤率＝1)"),
               ("mc1", "現價隱含 FY2028–FY2032 國內主站利潤率路徑（Temu 與未分配照情境 B）"), ("mc0", "模型情境 B FY2028–FY2032 平均國內主站利潤率路徑"),
               ("mcpre", "對照：FY2025A 國內主站推估經營利潤率（不含股票薪酬）"),
               ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬人民幣）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-Val!C{VR['ncash']}-Val!C{VR['fvnc']}+{I('debt0')}+{I('lease')}*{I('lease_in')}+{I('nci_v')}", None, None, "#,##0")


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
put(RV, f"B{RVR['mcpre']}", f"=Hist!E{HMRG}", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"={I('px')}/{I('fxh')}*{I('sh_ps')}/Val!C{VR['ttm_t']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 國內主站利潤率約 "&TEXT(B{RVR["mc1"]},"0.0%")&"（模型情境 B "&TEXT(B{RVR["mc0"]},"0.0%")&"、FY2025 推估 "&TEXT(B{RVR["mcpre"]},"0.0%")&"）；合併 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"（模型 "&TEXT(B{RVR["m0"]},"0.0%")&"）；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬人民幣，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "公司指引：PDD 不給數值指引；3Q26 電話會議只有定性（仍在策略投資期、國內「no platform is pulling back」、跨境業務面對新的貿易與監管挑戰）。共識：StockAnalysis 預測頁資料日 2026-09-10（3Q26 財報前）；FY2027 取華泰證券 2026-05-29 報告（單一券商，Interested-party）。本頁只作對照。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識／賣方", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, cons, note, fm in (("rev26", "合併營收", f"=PL!{CL[3]}{RBd['rev']}", sg("cons_rev26")[1], "共識：StockAnalysis（2026-09-10 資料，32 位分析師）", "#,##0.0"),
                                    ("oi26", "經營利潤（US GAAP）", f"=PL!{CL[3]}{RBd['oi']}", None, "共識：未找到", "#,##0.0"),
                                    ("eps26", "每 ADS 盈餘（人民幣）", f"=PL!{CL[3]}{RBd['eps']}", None, "共識為非 GAAP 每 ADS 盈餘 68.57（不含股票薪酬，口徑不同，不比）", "0.00"),
                                    ("rev27", "合併營收", f"=PL!{CL[4]}{RBd['rev']}", sg("ht_rev27")[1], "華泰證券 2026-05-29（單一券商；StockAnalysis FY2027 共識需付費，未取得）", "#,##0.0"),
                                    ("clc27", "淨利（US GAAP）", f"=PL!{CL[4]}{RBd['ni']}", sg("ht_ni27")[1], "華泰證券 2026-05-29 GAAP 淨利（含利息收入；單一券商）", "#,##0.0"),
                                    ("oi27", "經營利潤（US GAAP）", f"=PL!{CL[4]}{RBd['oi']}", None, "共識：未找到", "#,##0.0"), ("eps27", "每 ADS 盈餘（人民幣）", f"=PL!{CL[4]}{RBd['eps']}", None, "共識：未找到（需付費）", "0.00"),
                                    ("cx26", "資本支出", f"={I('capex26')}", None, "共識：未找到", "#,##0"), ("cx27", "資本支出", f"=PL!{CL[4]}{RBd['rev']}*{I('capex_pct')}", None, "共識：未找到", "#,##0")):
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
put(RC, f"A{r}", "Q4 26E 年增（模型）vs 3Q26 年增（實績）：線上行銷服務、交易服務、合併", BOLD); r += 1
for k_, lab in (("oms", "線上行銷服務年增"), ("ts", "交易服務年增"), ("rev", "合併營收年增"), ("clc_m", "國內主站經營利潤率（推估；模型 Q4 vs 3Q26）")):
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
put(RC, f"A{r}", "共識平均目標價（2026-09-10 資料，美元）"); put(RC, f"D{r}", sg("cons_tp")[1], BLUE, None, "0.00"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "StockAnalysis 預測頁（網址見 facts_pdd.csv）；華泰證券 2026-05-29 目標價 131.20 美元、國投證券國際 2026-04-01 目標價 117 美元")
r += 2
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_pdd.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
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
for k, lab in (("pv", "股票薪酬加回的明確期現值"), ("tv", "股票薪酬加回的永續價值現值"), ("eqv", "股權價值（加回後；EV 下限依 ev_floor）"), ("shv", "每 ADS 價值（美元，評價日）"), ("d12", "推到目標時點（美元）")):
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
put(RC, f"A{r}", "未找到：國內主站與 Temu 的營收與利潤拆分、Temu GMV 與抽成率、季度折舊與資本支出、RSU 明細、可用的自身 β、財報後共識目標價、FY2027 起的共識（需付費）、AI 代理下單占比與 AI 投放工具消耗、官方中國 10 年期國債收盤（見 research_pdd.md）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：情境 B 利潤率路徑改用情境 A 或 C、三情境 Temu 長期虧損、AI 代理分流成主流、無風險利率改用美國 10 年期、股權風險溢酬 8%（中國與 VIE 結構溢酬對照）、同業只用中國直接競爭者（阿里、京東，對照）、終值替代法（g＝0）。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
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
SENS_DEF.append(("rel_adj,uncapped", "低", {"rel_adj": round(RMG["geo_base"], 4)}, "相對倍數不設範圍（兩讀數幾何平均原值，低於自身 20 季最低；前版口徑）", f"rel_adj＝{RMG['geo_base']:.3f}"))
SENS_DEF.append(("rel_adj,one", "低", {"rel_adj": 1.0}, "相對倍數＝1.00（與同業中位同倍數）", "rel_adj＝1.00"))
_own_rel = PSP["own_ps"] / PSP["peer_median_ps"]
SENS_DEF.append(("rel_adj,own", "低", {"rel_adj": round(_own_rel, 4)}, "相對倍數＝本公司現行相對值（市場不重估）", f"rel_adj＝{_own_rel:.3f}"))
SENS_DEF.append(("mc27_B,mcT_B,mn27_B,mnT_B", "低", {"mc27_B": 0.30, "mcT_B": 0.25, "mn27_B": -0.06, "mnT_B": -0.04}, "情境 B 利潤率路徑改用情境 C（國內讓利戰長期化、Temu 長期虧損）", "mc27_B＝30%；mcT_B＝25%；mn27_B＝−6%；mnT_B＝−4%"))
SENS_DEF.append(("mc27_B,mcT_B,mn27_B,mnT_B", "高", {"mc27_B": 0.38, "mcT_B": 0.38, "mn27_B": 0.04, "mnT_B": 0.08}, "情境 B 利潤率路徑改用情境 A", "mc27_B＝38%；mcT_B＝38%；mn27_B＝4%；mnT_B＝8%"))
SENS_DEF.append(("mnT_A,mnT_B,mnT_C", "低", {"mnT_A": -0.04, "mnT_B": -0.04, "mnT_C": -0.04, "mn27_A": -0.06, "mn27_B": -0.06, "mn27_C": -0.06}, "三情境 Temu 長期虧損（FY2027 −6%、FY2030 起 −4%；主要市場關稅與合規長期化）", "mn27_*＝−6%；mnT_*＝−4%"))
SENS_DEF.append(("lam_A,lam_B,lam_C", "低", {"lam_A": 0.18, "lam_B": 0.18, "lam_C": 0.18}, "三情境第三方 AI 代理下單占比皆為 18%（代理比價成為主流）", "lam_A＝lam_B＝lam_C＝18%"))
SENS_DEF.append(("rf,kd_sp", "低", {"rf": RFUS["value"]}, f"無風險利率改用美國 10 年期公債 {RFUS['value']:.2%}（美元投資人口徑；利差不變）", f"rf＝{RFUS['value']:.4f}"))
SENS_DEF.append(("erp,cn", "低", {"erp": 0.08}, "股權風險溢酬 8%（中國與 VIE 結構的額外溢酬，對照；規格預設 5%）", "erp＝8%"))
_dc = sorted(PSP["peers"][t]["ps"] for t in ("BABA", "JD"))
_dcm = sum(_dc) / len(_dc)
SENS_DEF.append(("ps_med_in,direct", "低", {"ps_med_in": round(_dcm, 5)}, f"同業 P/S 只用中國直接競爭者（阿里 {PSP['peers']['BABA']['ps']:.2f}、京東 {PSP['peers']['JD']['ps']:.2f}）中位 {_dcm:.3f}（只作對照；相對倍數仍對全體同業）", f"ps_med_in＝{_dcm:.4f}"))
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
    put(SE, f"G{r}", "重算值（sens_pdd.py）" if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（美元）"); put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "0.00")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（美元）"); put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "0.00")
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
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_pdd.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR)
BUILD_ID = "pdd-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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
    PSO_TXT = f"只用 PS 讀數時（Sens ps_only 案，rel_adj＝{RMG['sens']['ps_only']:.3f}）：加權目標價 {_tp_:.2f} 美元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}（基準 {_tier(_ub)}）"
else:
    PSO_TXT = "只用 PS 讀數的加權目標價待 SENS=1 重跑"
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + PSO_TXT + "。判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
put(RD, "A1", FX("拼多多（PDD）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), f"（本版未預設投資觀點；Tokenomics 快照 {TKV}）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + "v0.3（2026-12-29，Gemini 稽核第 31 批）：(1) 完全稀釋股數改計全部選擇權與 RSU（20-F 附註 14，合計 410.8 百萬股、履約價接近零），由 1,474.3 改為 1,506.4 百萬 ADS；舊版用每股盈餘的稀釋股數，少算約 2.2%。(2) 同業比較的股數扣掉存託銀行保管未流通的 78.5 百萬股。(3) FY2025 改用經查核的 20-F：管理費用 8,157.7，比 3 月業績公告多 1,521.9 百萬人民幣，差額放在 4Q25。前一版：v0.2（2026-12-24）：現金裡屬於商家的 48,664 百萬人民幣（應付商家款＋保證金 − 受限制現金）改為扣除，照標準規格第 3a 節；同業比較的股數改用基本流通股（同業市值也是用基本股數算的）、不再另扣非控制性權益；相對倍數限制在自身近 20 季的最低與最高之間（原 0.776 低於自身最低 0.936，改用 0.936）；同業比較另列企業價值口徑的對照（不進加權）。前一版：v0.1（2026-12-21，首版）。" f"命題與結構：電商平台（廣告＋交易抽成 × 代理購物）；軟體地圖「電商平台」次產業，AI 方向「分歧」。公司只有單一營運分部；本模型把營收拆成國內主站（線上行銷服務＋國內交易服務）與 Temu（跨境交易服務），拆分比例與 Temu 利潤率為 Assumed（見 segments.json）。首要承重＝國內主站在商家扶持與競爭下的利潤率路徑；第二承重＝Temu 在美國小額豁免取消、歐盟加徵後的成長與利潤率；AI 為次要：第三方 AI 代理比價下單繞過廣告位（侵蝕）vs AI 投放工具（增量）與自用 AI 降本。"
    f"DCF（標準 FCFF，v1.1.4）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。市場輸入建置時讀全批資料檔：現價與匯率 {PXD} 收盤（Yahoo Finance）、中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業 P/S {PXD} 現價口徑（{len(PSP['peers'])} 家）。貨幣：模型以人民幣計算，目標價以美元／ADS 表示。不適用：算力與 Wattonomics、三層協調（非 Siliconomics 覆蓋）。")
put(RD, "A3", FX("命題：(1) 投資主軸——拼多多是電商平台次產業的代表，AI 方向「分歧」：代理式購物可能繞過平台的推薦與廣告位，也可能讓推薦與廣告更有效；另有兩個非 AI 承重項：國內商家扶持與競爭（百億扶持、抖音與淘寶「no platform is pulling back」）與 Temu 的關稅與小額豁免取消。核心問題：國內主站廣告變現與 Temu 獲利能否維持。"
                 "(2) 市場定價：現價市值約 ", T0(f"Val!B{VR['emkt']}/1000", "#,##0"), " 十億人民幣，其中類現金與其他非流動資產約 ", T0(f"(Val!C{VR['ncash']}+Val!C{VR['fvnc']})/1000", "#,##0"), " 十億，營運價值只剩約 ", T0(f"RevDCF!B{RVR['evr']}/1000", "#,##0"),
                 " 十億，約為近四季經營利潤的 ", T0(f"RevDCF!B{RVR['evr']}/Q!M{QROW['oi']}", "0.0"), " 倍；以 WACC ", T0(Vv("wacc"), "0.0%"), " 反解，現價隱含 FY2028–FY2032 國內主站利潤率約 ", T0(f"RevDCF!B{RVR['mc1']}", "0.0%"), "（FY2025 推估 ",
                 T0(f"RevDCF!B{RVR['mcpre']}", "0.0%"), "、模型情境 B ", T0(f"RevDCF!B{RVR['mc0']}", "0.0%"), "），等於假設國內利潤大幅讓利或現金不計全額。模型的營運現實：9M26 合併非 GAAP 經營利潤率仍約 25%、營業活動現金流 85.1 十億（Verified），交易服務 3Q26 年減 11.7% 顯示 Temu 受壓 [Assumed]，但利潤仍由國內主站撐住 [Assumed]（兩句皆基於 Temu 占交易服務 65% 的拆分假設）；情境 B 假設國內利潤率由約 37% 降到 33% [Assumed]、Temu 長期 3% [Assumed]。"
                 "(3) 上檔空間：加權目標價 ", T0(Vv("tp"), "0.00"), " 美元，上檔 ", T0(Vv("up"), "+0.0%;-0.0%"), "（DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"), "）。"))
put(RD, "A4", FX("核心問題：國內主站廣告變現與 Temu 獲利能否維持？現價隱含 FY2028–FY2032 國內主站利潤率 ", T0(f"RevDCF!B{RVR['mc1']}", "0.0%"), "（模型情境 B ", T0(f"RevDCF!B{RVR['mc0']}", "0.0%"), "）。FY2032E 經營利潤 A／B／C：國內主站 ",
                 T0(Vv("clc32"), "#,##0"), "／", T0(Vv("clc32", "C"), "#,##0"), "／", T0(Vv("clc32", "D"), "#,##0"), "、Temu ", T0(Vv("temu32"), "#,##0"), "／", T0(Vv("temu32", "C"), "#,##0"), "／", T0(Vv("temu32", "D"), "#,##0"),
                 " 百萬人民幣。AI 次之：FY2032E AI 淨效果（經營利潤層）A／B／C＝", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"), "，其中第三方代理分流的營收侵蝕 ", T0(Vv("ero_B"), "#,##0"), "／", T0(Vv("ero_B", "C"), "#,##0"), "／", T0(Vv("ero_B", "D"), "#,##0"), "。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元／ADS，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 美元（",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤，單一來源）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（美元）。WACC ", T0(Vv("wacc"), "0.00%"), "（β ", T0(Vv("beta"), "0.00"), "、中國 10 年期 ", T0(Vv("rf"), "0.00%"), "）。兩法方向相反：DCF 看利潤與現金，P/S 主腿只看營收。"))
put(RD, "A7", FX("觀察二：國內主站的可觀察量——線上行銷服務 3Q26 年增 ", T0(f"Q!{q3_26}{QROW['oms']}/Q!{q3_25}{QROW['oms']}-1", "+0.0%;-0.0%"), "、9M26 年增 ", T0(f"Q!L{QROW['oms']}/SUM(Q!{q1_25}{QROW['oms']}:{q3_25}{QROW['oms']})-1", "+0.0%;-0.0%"),
                 "；推估國內主站經營利潤率 3Q26 ", T0(f"Q!{q3_26}{QROW['clc_m']}", "0.0%"), "、9M26 ", T0(f"Q!L{QROW['clc_m']}", "0.0%"), "（Temu 利潤率 ", T0(I("m_temuH"), "0%"), " 的假設下）；銷售及行銷費用 3Q26 年減 16.6%。管理層稱國內「no platform is pulling back」、仍在投資期（Interested-party）。"))
put(RD, "A8", FX("觀察三：Temu 的可觀察量——交易服務 3Q26 年增 ", T0(f"Q!{q3_26}{QROW['ts']}/Q!{q3_25}{QROW['ts']}-1", "+0.0%;-0.0%"), "（1Q26 ", T0(f"Q!{q1_26}{QROW['ts']}/Q!{q1_25}{QROW['ts']}-1", "+0.0%;-0.0%"), "、2Q26 ", T0(f"Q!{q2_26}{QROW['ts']}/Q!{q2_25}{QROW['ts']}-1", "+0.0%;-0.0%"),
                 "）；公司不揭露 Temu 營收與利潤，管理層只稱跨境業務面對新的貿易與監管挑戰。Temu 營收占比 ", T0(I("temu_sh"), "0%"), "（交易服務中）與利潤率為 Assumed；FY2032E 情境 B Temu 經營利潤 ", T0(Vv("temu32", "C"), "#,##0"), " 百萬人民幣，對照國內主站 ", T0(Vv("clc32", "C"), "#,##0"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 美元（情境 B、每 ADS）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿（淨現金）", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "（G12 第 3 條，合計核對 ", T0(Vv("gp_chk"), "0.000"), "）。P/S 主腿不含淨現金，且不反映拼多多利潤率遠高於同業。"))
put(RD, "A10", FX("觀察五：FY2026E 營收 ", T0(f"Recon!C{RCR['rev26']}", "#,##0"), " 百萬人民幣（共識 466,000，財報前，Interested-party；差 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "），9M26 實績占 ", T0(f"Recon!C{RCR['h1v'] + 1}", "0.0%"), "；FY2027E 淨利 ", T0(f"Recon!C{RCR['clc27']}", "#,##0"),
                  "（華泰證券 127,720，差 ", T0(f"Recon!E{RCR['clc27']}", "+0.0%;-0.0%"), "）。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）", e(f'IF(ABS(Val!B{VR["up"]}-0.5)<=0.05,"，距強力買進與買進的界線（+50%）只有 "&TEXT(ABS(Val!B{VR["up"]}-0.5)*100,"0.0")&" 個百分點，評等不穩","")'), "。承重在國內主站利潤率路徑 [Assumed]、類現金計入比例 [Assumed] 與 P/S 相對倍數；Temu 與 AI 代理分流為次要。"))
put(RD, "A12", FX("落差歸因（情境 B，每 ADS，美元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含非營運淨資產每 ADS ", T0(Vv("nonop_ps", "C"), "0.00"), "，P/S 主腿不加淨現金）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"),
                  "）；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍。"))
put(RD, "A13", "情境分化依據：A／B／C 在兩組驅動分化。首要：國內主站經營利潤率（不含股票薪酬）FY2027 38%／35%／30%、FY2029 起 38%／33%／25%；Temu 經營利潤率 FY2027 4%／0%／−6%、FY2030 起 8%／3%／−4%。次要（AI）：FY2032 第三方 AI 代理下單占比 3%／8%／18%、AI 工具帶動廣告占比 50%／40%／30% 與相對值 R 1.08／1.03／1.00、自用 AI 降本占國內營收 1.0%／0.5%／0.1%、自有助理對話 6／4／2 十億次。"
    "依據：推估國內主站利潤率 FY2025 約 35%、9M26 約 37%（合併數 Verified，拆分 Assumed）；管理層稱仍在投資期、國內競爭無人退讓（Interested-party）；交易服務 3Q26 年減 11.7%（Verified）；Temu 利潤公司未揭露。分化幅度為判斷，不是觀測值。營收成長三情境相同（只差 AI 侵蝕與增量）。權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格的偏離：(1) 公司只有單一營運分部；國內主站與 Temu 拆分為推估（交易服務的 Temu 占比 65%、Temu 實績利潤率 0%，Assumed），合併數不受影響、只影響預測期的起點；(2) 分部利潤率不含股票薪酬，股票薪酬列未分配項目；(3) 營業外（利息及投資收益約 24.6 十億／近四季）只進損益表，類現金在股權橋；"
    "(4) 稅率 18% 為 Assumed（FY2025 有效 18.0%；高新技術企業 15% 優惠至 2026 年）；(5) 季度折舊與資本支出未揭露：9M26 資本支出以物業設備帳面變動加折舊推估（Derived），FY2026E 折舊為 Assumed；"
    "(6) 應付商家款與商家保證金扣掉受限制現金後的淨浮存 48,664 百萬自類現金扣除（v0.2 起；規格第 3a 節），Sens 另列不扣的案例；(7) 同業只有 6 家，不足 8 家不做迴歸；(8) 股價與匯率皆為單一來源；(9) β 取中國網路平台同業（快手、騰訊）Blume β 中位（Analogy）：PDD 自身資料商 β −0.11 不可用；(10) 永續成長 2.0%（人民幣名目）；(11) 類現金計入比例另設輸入（基準 100%），反映公司不分配現金的可能折價。")
put(RD, "A15", "不適用：算力與 Wattonomics、Tokenomics 自用 AI 讀法 2（PDD 未揭露自研模型；推論成本在命題模組，只讀 Tokenomics 全成本，標類比）；三層協調（Coord 頁、C0、兩個讀數）：非 Siliconomics 覆蓋；G13（股票薪酬占營收 1.4%，低於 15%）不適用。")
put(RD, "A16", "已知限制：國內主站與 Temu 拆分、Temu GMV 與抽成率公司不揭露（賣方只給 Temu GMV 估計）；季度折舊與資本支出未揭露；2026 年的 RSU 與選擇權變動未取得（用 2025-12-31 餘額）；可用的自身 β 未取得；FY2027 起的共識需付費；中國 10 年期國債不是中債官方收盤。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家（Val 同業表逐家標示）。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "國內主站利潤率路徑（FY2027、FY2029 起）、Q4 26E 利潤率、交易服務的 Temu 占比", "國內主站經營利潤", "利潤率↑→經營利潤↑；首要承重"),
       ("In→PL", "第三方 AI 代理下單占比、營收流失比", "AI 侵蝕（國內主站營收）", "代理分流↑→營收↓（高邊際流出）"),
       ("In→PL", "AI 工具帶動廣告占比、R、自用 AI 降本、自有助理對話次數、token 與單價（Tokenomics）", "AI 增量、降本、推論成本", "R＞1 且占比↑→營收↑；降本↑→利潤↑；對話↑→成本↑"),
       ("In→PL", "國內主站與 Temu 營收成長、Temu 利潤率路徑", "分部營收與 Temu 經營利潤", "FY2027 起線性收斂"),
       ("In→PL", "股票薪酬比率、資本支出占營收、折舊年限", "經營利潤（DCF 用）、折舊攤銷", "資本支出↑→FCFF↓"),
       ("PL→DCF", "EBIT、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、類現金計入比例、同業中位 P/S、相對倍數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（Yahoo Finance（GitHub Actions）日線，單一來源）；美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}（{FN.PXUSDCNY['date']} 收盤）；中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，Trading Economics 1.52% 與新華財經活躍券 1.502% 兩來源互核，非中債官方收盤；本模型 In 頁自有讀數，取代共用利率檔 2026-12-02 的 1.56%）；同業 P/S（阿里、京東、美團、快手、Sea、MercadoLibre）{PXD} 現價口徑，資料日逾期 {PSP['n_stale']} 家；共識目標價為 2026-09-10 資料（已過時）；最新財報 3Q26（2026-11-19）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 美元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF(MIN({Vv("ev","B")},{Vv("ev","C")},{Vv("ev","D")})<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'),
                  "）；FY2027 營收對華泰證券 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "（10% 界線：", e(f'IF(ABS(Recon!E{RCR["rev27"]})>0.1,"觸發","未觸發")'), "）；終值自洽：", e(f'IF(COUNTIF(Val!B{VR["tvchk"]}:D{VR["tvchk"]},"自洽")=3,"三情境皆自洽",IF({Vv("tvchk","B")}="自洽","","情境 A 不自洽 ")&IF({Vv("tvchk","C")}="自洽","","情境 B 不自洽 ")&IF({Vv("tvchk","D")}="自洽","","情境 C 不自洽"))'),
                  "。折現率：WACC ", T0(Vv("wacc"), "0.00%"), "＝人民幣無風險利率 ", T0(Vv("rf"), "0.00%"), "、β ", T0(Vv("beta"), "0.00"), "（中國網路平台同業快手、騰訊 Blume β 中位；與美團同口徑）、ERP ", T0(Vv("erp"), "0.0%"), "、永續成長 ", T0(Vv("g"), "0.0%"),
                  "；公司無有息負債，WACC 約等於 ke；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0%"), "；美國 10 年期無風險利率與 ERP 8% 見 Sens 組合案。"
                  "Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）低於本公司現行 ", T0(Vv("own_ps"), "0.00"), " 倍：相對倍數基準 0.776 被成長比拉低（兩讀數差見 A41），已改用自身近 20 季最低值；P/S 也不反映利潤率差與淨現金。", "主腿股權價值 ", T0(f"Val!C{VR['ps_eq']}/1000", "#,##0"), " 十億人民幣，低於公司自己的非營運淨資產 ", T0(f"(Val!C{VR['ncash']}+Val!C{VR['fvnc']}+Val!C{VR['debt']}+Val!C{VR['lease']})/1000", "#,##0"), " 十億，等於假設本業價值為負；這是 P/S 口徑對現金多、利潤率高的公司失真，不是本業的估值，因此並列企業價值口徑（同業中位 EV/S 乘營收，再加淨現金；Val 頁尾）：同業比較 ", T0(Vv("ev_cmp"), "0.00"), " 美元、加權 ", T0(Vv("ev_tp"), "0.00"), " 美元（", T0(Vv("ev_up"), "+0.0%;-0.0%"), "），只作對照，規則不改。恆等式（分部合計、AI 恆等式、分部利潤＋未分配＝經營利潤、落差分解）皆為零，評等差異來自經濟判斷而非公式錯誤。"))
put(RD, "A31", "重判觸發點：(1) 4Q26 業績（約 2027-03）：交易服務年減是否擴大、線上行銷服務年增是否低於 5%、合併非 GAAP 經營利潤率是否低於 20%；(2) 公司揭露 Temu 營收或利潤、或賣方給出可核對的拆分；(3) 美國、歐盟對小額包裹與平台的新措施；(4) 公司宣布回購或股利（類現金計入比例的依據改變）；(5) 第三方 AI 代理開放拼多多下單的實際占比被揭露；(6) 股價與匯率第二來源核對後與本版差超過 2%。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("國內讓利與競爭（商家扶持、抖音與淘寶補貼）", "是（國內利潤率路徑，情境 C 25%）", "管理層稱無人退讓、百億扶持延伸；監管要求降低商家負擔", "線上行銷服務年增、銷售及行銷費用占營收"),
         ("Temu 關稅、小額豁免取消與歐盟監管", "是（Temu 成長與利潤率路徑；Sens 三情境長期虧損案）", "美國取消小額豁免、歐盟 2026-07-01 起每件 3 歐元；歐盟 DSA 調查", "交易服務年增、各地監管公告"),
         ("第三方 AI 代理比價下單繞過廣告位", "是（λ 與流失比 k）", "目前無揭露占比；拼多多以推薦流量為主", "代理下單占比、線上行銷服務年增"),
         ("現金不分配、資金留在中國境內", "是（類現金計入比例，Sens 50% 案）", "公司上市以來未派息、未回購；VIE 結構與外匯管制（20-F 風險因素）", "回購或股利公告"),
         ("拆分推估錯誤（Temu 占比與利潤率）", "部分（temu_sh、m_temuH 有區間）", "公司不揭露分部", "公司或賣方揭露"),
         ("監管與地緣政治（美國上市地位、PFIC、資料隱私訴訟）", "否", "20-F 風險因素列出，無法量化", "SEC 與美國政策公告")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{OUTNAME}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：相對倍數基準＝兩讀數幾何平均 ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "），Comparable 主腿為 P/S 口徑（G6）。兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  f"。原因：成長比 {_GR['value']:.3f}＝本公司 TTM 營收年增 {_GR['company_g']:.1%}（報表人民幣口徑，FX_CONV 已列入）÷ 同業中位 {_GR['peer_median_g']:.1%}"
                  f"（取 {_GR['quarter']} 季同業 {_GR['n_peers']} 家：{'、'.join(_GR['peers_used'])}）：拼多多營收成長因交易服務轉負而放慢，PSG 讀數因此遠低於 PS 讀數（拼多多歷史上 P/S 約為同業中位的 1.45 倍）。", PSO_TXT, "。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每 ADS 價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 美元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 美元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 美元；股票薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived），主模型已計為費用，加回讀數只作對照，不進加權目標價。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以基本流通股數（同業與歷史倍數的市值都用基本股數；不扣非控制性權益），再以 1 人民幣折合美元換算。敏感度：只用 PS、只用 PSG、低案、高案、相對倍數＝1.00、相對倍數＝本公司現行相對值，另加「同業只用中國直接競爭者」對照案。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者於 Val 同業表標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。同業 6 家 P/S 由 0.18（京東）到 1.92（MercadoLibre）；6 家取第 3、4 位的平均。同業名單在看估值結果前定好：阿里、京東（國內直接競爭）、美團、快手（國內電商與直播電商）、Sea、MercadoLibre（跨境與新興市場電商，Temu 的競爭者）；Amazon 不列（估值由雲端主導），Shein、抖音未上市。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：拼多多現金流以人民幣為主（Temu 收入為外幣，未揭露比例），照樣板美團用中國 10 年期；取值為本模型 data/inputs/in.csv 的 rf 列＝" + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}：Trading Economics 1.52%，新華財經活躍券 1.502% 互核，非中債官方收盤；共用利率檔 market_params_" + FN.PX.DATE + ".json 的 CN 仍為 2026-12-02 的 1.56%，不改共用檔）；理由：折現率幣別與報表現金流一致，美元掛牌只影響換算。" + f"美國 10 年期 {RFUS['value']:.2%} 列 Sens 對照。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：拼多多公開的 AI 需求端證據很少——20-F 與 3Q26 電話會議未給 AI 資本支出、GPU 或呼叫量；研發費用 9M26 14,044 百萬（年增 22%）只能當上限參考。無待送事項。")
put(RD, "A48", "未找到／未查（缺哪個數字）：國內主站與 Temu 拆分；Temu GMV、抽成率與各地區營收；季度折舊與資本支出；RSU 明細；可用的自身 β；財報後共識目標價與 FY2027 共識；AI 代理下單占比與 AI 投放工具消耗；中國 10 年期國債官方收盤。")
put(RD, "A49", "量測到的事實（Verified，來源逐列見 Q 頁與 facts_pdd.csv）：季度與年度營收（線上行銷服務、交易服務）、損益、股票薪酬、營業現金流、資產負債表、加權股數、20-F 股數與資本支出；Derived：近四季比率、9M26 資本支出推估、稀釋係數、國內主站與 Temu 拆分（由 Assumed 比例推得）；Interested-party：共識、華泰與國投證券國際預估、管理層說法；"
    "自訂假設（Assumed，區間見 In 頁）：Temu 占比與實績利潤率、三情境國內主站與 Temu 利潤率路徑、Q4 26E 利潤率、營收成長、AI 代理分流占比與流失比、AI 工具占比與 R、自用 AI 降本、自有助理對話次數、稅率、折舊、資本支出占營收、折舊年限、營運資金、類現金計入比例、ERP、永續成長率、情境權重；Analogy：β、Tokenomics token 與單價級距。")
put(RD, "A50", "（v0.1 紀錄）首版：3Q26 實績已滾入（2026-11-19 公告）；同業與歷史倍數為本版新建（raw：SE、MELI，StockAnalysis 季度比率頁；其餘沿用美團模型建立的 raw）。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 44, 45, 46, 47, 48, 49, 50, 51]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_pdd.py → data/facts_pdd.csv、research_pdd.md"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.0.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方資料", "PDD 6-K 業績公告（1Q25–3Q26、4Q24）、2025 年 20-F、2026 股東會結果 6-K（SEC EDGAR）；網址見 facts_pdd.csv 出處欄"), ("現價與匯率", f"Yahoo Finance（GitHub Actions）日線，{PXD}"),
                              ("利率與 β", f"software_ai/data/market_params_{FN.PX.DATE}.json（CN、US）、StockAnalysis 統計頁；β 類比取 software_ai/kuaishou、software_ai/tencent"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/pdd.csv、out/pdd.json）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)


ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB, "OUTNAME": OUTNAME}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
