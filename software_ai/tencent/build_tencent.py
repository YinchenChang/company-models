#!/usr/bin/env python3
"""騰訊控股（港交所 0700）個股模型 v0.1：命題（原型 A，營銷服務按廣告計價）＋營收分部（增值服務〔本土遊戲、國際遊戲、社交網絡〕、營銷服務、金融科技及企業服務、其他）
＋四個 AI 模組（營銷 AI 增量、企業服務中的 AI 雲端增量、新 AI 產品虧損、資本支出與折舊爬升）→ 損益 → DCF／P/S 主腿 → 目標價（港元）。

用法：
  python3 software_ai/tencent/build_tencent.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_tencent.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬人民幣（IFRS，會計年度＝曆年），每股值先以人民幣算、再以 In 頁港元兌人民幣轉為港元；除非另註。
歷史數字取自 facts_tencent.py（同一份資料寫出 data/facts_tencent.csv）。樣板：software_ai/kuaishou/（同為港股、人民幣 IFRS、曆年制、原型 A）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_tencent as FN  # noqa: E402

VER = "0.2"
PXDATE = FN.PXDATE            # 現價日＝data/px/closes_<日期>.csv 的價格日（G14：不寫死）
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 15)  # 財報實績：最新季度為 3Q26（2026-11-18 發布）；截至 2026-12-15 無新季度實績
BUILDDATE = datetime.date(2026, 12, 24)
FYE26 = datetime.date(2026, 12, 31)
VDATE = os.environ.get("VDATE", "20261224")

args = sys.argv[1:]
OUT = args[0]
SENS = json.load(open(args[args.index("--sens") + 1], encoding="utf-8")) if "--sens" in args else None
OVR = {}
for i, a in enumerate(args):
    if a == "--set":
        k, v = args[i + 1].split("=", 1)
        try:
            OVR[k] = v if v.startswith("=") else float(v)
        except ValueError:
            OVR[k] = datetime.date.fromisoformat(v)

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAPF = "tokenomics_snapshot_v22.5.json"
SNAP = json.load(open(os.path.join(HERE, "data", SNAPF), encoding="utf-8"))
TKV = SNAP["source"]["version"]
TKI = SNAP["items"]
RMG = FN.RMG     # software_ai/data/relmult_hist/out/tencent.json（方法 v2）groups.all，建置時直接讀
PSP = FN.PSP     # software_ai/data/relmult_hist/out/peer_ps_<現價日>_tencent.json
RF = FN.PXRF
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
QD = dict(FN.QDATA)
QD["soc"] = [v - a - b for v, a, b in zip(QD["vas"], QD["gdom"], QD["gint"])]
QD["nai"] = [(x - n) if x is not None else None for x, n in zip(QD["exai"], QD["nioi"])]
def qsum(k, a, b): return sum(v for v in QD[k][a:b] if v is not None)
TTM = lambda k: qsum(k, 4, 8)                 # 4Q25–3Q26
FY25 = lambda k: qsum(k, 1, 5)                # 1Q25–4Q25
NAI_DA0 = 0.3
def core_m(a, b): return (qsum("ebitda_x", a, b) + qsum("nai", a, b) * (1 - NAI_DA0)) / qsum("rev", a, b)
M_9M, M_Q3, M_H1 = core_m(5, 8), core_m(7, 8), core_m(5, 7)
SUBK = ("gdom", "gint", "soc", "mkt", "fbs", "oth")
YOY3 = {k: QD[k][7] / QD[k][3] - 1 for k in SUBK}
def hold_g(k, gq4):
    """FY2027 以 3Q26 水準持平（3Q26 × FY2025 ÷ 3Q25）相對 FY2026E 的增減。"""
    fy26 = QD[k][5] + QD[k][6] + QD[k][7] + QD[k][4] * (1 + gq4)
    return QD[k][7] * FY25(k) / QD[k][3] / fy26 - 1
HG = {k: hold_g(k, YOY3[k]) for k in SUBK}
TAX_TTM = TTM("tax") / TTM("pbt")
SG = FN.SINGLE
CASHLIKE = SG["netcash"][1] + SG["debt_nc"][1] + SG["debt_c"][1] + SG["notes"][1]
OGBASE = CASHLIKE + SG["inv_l"][1] + SG["inv_u"][1]
OG_Y = TTM("ogain") / OGBASE
FIN_NET = TTM("int") + TTM("fin") + TTM("eqm")
SBC_PCT = TTM("sbc") / TTM("rev")
COGS_PCT = TTM("cogs") / TTM("rev")
NAI_Q3 = QD["nai"][7]
SH_BASIC = SG["ni_att_q3"][1] / SG["eps_b"][1]
SH_DIL = SH_BASIC * SG["eps_b"][1] / SG["eps_d"][1]
CONT_Q3 = SG["cont_q3"][1] / QD["rev"][7]

# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


# 寫死的輸入由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):  # 單點事實（facts_tencent.SINGLE）
    return FN.SINGLE[key]


SNAPSRC = f"data/{SNAPF}（Tokenomics {TKV}，import_tokenomics.py --check 重現）"
SQ3 = FN.SRC["3Q26"]
QKEYS_ORDER = ["rev", "vas", "gdom", "gint", "soc", "mkt", "fbs", "oth", "cogs", "sm", "ga", "ogain", "oi", "ebit_x", "da", "ebitda_x",
               "invg", "int", "fin", "eqm", "nonop", "pbt", "tax", "ni", "nioi", "exai", "nai", "sbc", "capex"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW

sec("A. 日期、現價、股數與資產負債（DCF 規格 v1.1.4 第 3a 節取數規則）")
inp("data_date", "資料截止日（最新財報＝3Q26，2026-11-18 發布；截至 2026-12-15 無新季度實績）", "日期", None, DATADATE, None, "Derived", "最新季度實績 3Q26；2026-12-15 前查無新季度實績（G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/closes_{FN.PX.DATE}.csv 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "3Q26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "曆年制")
inp("px", f"現價（{PXD} 收盤，港元）", "港元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源；建置時讀資料檔、不寫死", "0.00")
inp("fxh", f"港元兌人民幣（1 人民幣折合港元；{FN.PXUSDHKD['date']} 收盤交叉）", "港元/人民幣", 1.15, sg("fxh")[1], 1.20, "Derived", sg("fxh")[4] + "；" + sg("fxh")[5], "目標價由人民幣換算港元：只影響港元表示。低／高＝約 ±2%（同快手樣板）", "0.0000")
inp("fxu", f"人民幣兌美元（1 美元折合人民幣；{FN.PXUSDCNY['date']} 收盤）", "人民幣/US$", 6.4, sg("fxu")[1], 7.0, "Verified", sg("fxu")[5], "只換算 Tokenomics 美元計價的推論成本；低／高 6.4／7.0 同快手樣板", "0.0000")
inp("sh_iss", "已發行股份總數（2026-10-31，約數；媒體轉述股份變動月報表 9.09 十億股）", "百萬股", None, sg("sh_iss")[1], None, "Interested-party", sg("sh_iss")[5], "二手轉述、三位有效數字；HKEX 月報表原文未讀到（未找到）；另有約 3.76 百萬股已回購待註銷未扣", "#,##0")
inp("sh_basic", "3Q26 加權平均基本股數（應佔盈利 ÷ 每股基本盈利）", "百萬股", None, round(SH_BASIC, 1), None, "Derived", f"3Q26 本公司權益持有人應佔盈利 63,612 ÷ 每股基本盈利 7.059 人民幣（{SQ3}）", "季度加權值；回購使期末股數低於期間加權", "#,##0.0")
inp("sh_val", "評價日股數（基準＝3Q26 稀釋加權股數代理值；低＝已發行股份約數；高＝代理值 +1%）", "百萬股", 9090, round(SH_DIL, 1), round(SH_DIL * 1.01, 1), "Derived",
    "DCF 規格 v1.1.4 第 3a 節：股份獎勵明細取不到、且兩種股數差距＜1% 時用稀釋加權股數。代理值＝3Q26 應佔盈利 63,612 ÷ 每股攤薄盈利 6.947（推得，Derived）；攤薄盈利的分子另含聯營公司攤薄影響，故此值偏高，是上界",
    "低案＝已發行約 9,090（媒體轉述，Interested-party）；高案＝代理值 +1%（規格第 3a 節差距門檻，Assumed）；3Q26 加權基本 9,011 見上列", "#,##0")
inp("sh_out", "流通股數（股利與同業比較用，＝已發行股份約數，基本股數）", "百萬股", None, "=@sh_iss@", None, "Derived", "同上", "", "#,##0")
inp("cash_c", "現金及現金等價物（2026-09-30）", "百萬人民幣", None, sg("cash")[1], None, "Verified", sg("cash")[5], "受限現金是否含在內：新聞稿未列（DCF 規格第 3a 節：受限現金排除；未查完整中期報告）", "#,##0")
inp("td_c", "定期存款（流動）", "百萬人民幣", None, sg("td_c")[1], None, "Verified", sg("td_c")[5], "原始到期日超過 90 天的定存屬短期投資，計入", "#,##0")
inp("td_nc", "定期存款（非流動）", "百萬人民幣", None, sg("td_nc")[1], None, "Verified", sg("td_nc")[5], "", "#,##0")
inp("netcash", "淨現金（債務）（公司定義：現金＋定存＋其他流動性投資 − 借款 − 應付票據）", "百萬人民幣", None, sg("netcash")[1], None, "Interested-party", sg("netcash")[5], "公司自訂口徑；只用來推得『其他流動性投資』", "#,##0")
inp("debt_c", "借款（流動）", "百萬人民幣", None, sg("debt_c")[1], None, "Verified", sg("debt_c")[5], "帳面值；面額未查（DCF 規格第 3a 節要求本金，新聞稿未列面額）", "#,##0")
inp("debt_nc", "借款（非流動）", "百萬人民幣", None, sg("debt_nc")[1], None, "Verified", sg("debt_nc")[5], "同上", "#,##0")
inp("notes", "應付票據（非流動；流動為 0）", "百萬人民幣", None, sg("notes")[1], None, "Verified", sg("notes")[5], "帳面值；面額未查", "#,##0")
inp("debt0", "有息債務合計（借款＋應付票據）", "百萬人民幣", None, "=@debt_c@+@debt_nc@+@notes@", None, "Derived", "上列三項相加", "", "#,##0")
inp("liq_o", "其他流動性投資（由公司淨現金定義推得）", "百萬人民幣", None, "=@netcash@+@debt0@-@cash_c@-@td_c@-@td_nc@", None, "Derived", "淨現金 ＋ 債務 − 現金 − 定存", "公司稱總現金約 525.7 十億（Interested-party），與本列加總一致", "#,##0")
inp("cash_like", "類現金合計（現金＋定存＋其他流動性投資）", "百萬人民幣", None, "=@cash_c@+@td_c@+@td_nc@+@liq_o@", None, "Derived", "上列四項相加", "", "#,##0")
inp("inv_l", "上市投資（聯營及其他，按公允價值；不含附屬公司）", "百萬人民幣", None, sg("inv_l")[1], None, "Interested-party", sg("inv_l")[5], "公司揭露 505.4 十億（2026-06-30 為 487.2 十億）；股價基準日市值未逐檔更新", "#,##0")
inp("hc_l", "上市投資估值係數（相對揭露公允價值；含處分稅負與大額持股折價）", "倍", 0.75, 0.9, 1.0, "Assumed", "無揭露；大額持股處分折價與資本利得稅未揭露", "非營業權益投資計入（DCF 規格第 3a 節）；投資收益與權益法損益不進 FCFF", "0.00")
inp("inv_u", "非上市投資（帳面值）", "百萬人民幣", None, sg("inv_u")[1], None, "Interested-party", sg("inv_u")[5], "帳面值非可變現價值", "#,##0")
inp("hc_u", "非上市投資估值係數（相對帳面）", "倍", 0.5, 0.8, 1.0, "Assumed", "帳面為管理層估計；變現折價無揭露", "DCF 規格第 3a 節：非上市帳面不等於可變現價值，Sens 另列設 0 案", "0.00")
inp("prepay", "算力預付款（2Q26＋3Q26，由公司兩個自由現金流口徑推得）", "百萬人民幣", None, sg("pre_q2")[1] + sg("pre_q3")[1], None, "Derived", f"2Q26 51,400＋3Q26 86,000（不含預付款自由現金流 − 自由現金流；{SQ3}）", "1Q26 以前的預付款未揭露（未找到）；評價日前已付現、可抵用未來資本支出或算力租用", "#,##0")
inp("pp_k", "算力預付款抵用係數（預付款可抵未來資本支出的比例）", "倍", 0.0, 0.8, 1.0, "Assumed", "預付款是評價日前已付的現金（在經營現金流中扣掉）；算力交付時才進應計資本開支，並在預測 FCFF 中再扣一次，所以股權橋加回預付款餘額，避免重複扣減；交付時程與可退還性未揭露", "低案 0＝預付算力部分取消、減值或未交付（管理層提到合約取消時可能沖回）；高案 1＝全數交付", "0.00")
inp("nci_v", "非控制性權益（帳面，2026-09-30）", "百萬人民幣", None, sg("nci")[1], None, "Verified", sg("nci")[5], "只在 DCF 股權橋扣一次；P/S 主腿為市值口徑，v0.2 起不扣", "#,##0")
inp("lease", "租賃負債（IFRS 16，流動＋非流動）", "百萬人民幣", None, sg("lease")[1], None, "Verified", sg("lease")[5], "本模型把租賃付款放進資本支出當量（cont_pct），故基準不計入淨債務（同快手樣板）", "#,##0")
inp("lease_r", "租賃負債利率（IFRS 16 租賃利息）", "%", 0.0, 0.04, 0.05, "Assumed", "公司未單列；參考借款利率水準", "使用權資產折舊已在 EBIT 內，租賃利息在財務費用，v0.2 起在預測期與永續價值的 NOPAT 扣除。低案 0＝利息已含在租賃付款（cont_pct）裡；lease_in＝1 時改列債務、不再扣利息", "0.0%")
inp("lease_in", "租賃負債是否列入淨債務（0＝否；1＝是）", "旗標", 0, 0, 1, "Assumed", "口徑選擇；高案＝租賃負債列為債務（與資本支出當量中的租賃付款重複，為上界）", "", "0")

sec("B. 營收：營銷服務（命題模組：用戶月 x 每用戶月營收＝廣告負載 x CTR x CPC）")
inp("mau0", "微信及 WeChat 合併月活躍賬戶（2026-09-30）", "百萬", None, sg("mau_q3")[1], None, "Interested-party", sg("mau_q3")[5], "公司自揭 KPI；年增 2%", "#,##0")
inp("gq", "用戶月年增（FY2027 起，＝合併月活年增）", "%", -0.01, 0.01, 0.025, "Assumed", "合併月活 2025-09 1,414 → 2026-09 1,449 百萬（年增 2.5%），季增 0.7%；滲透已高", "", "0.0%")
inp("al0", "每用戶月廣告曝光數（FY2026，分解用）", "個", None, 30.0, None, "Assumed", "公司未揭露；僅作四因子分解，CPC 由校準反推（Derived）", "只作分解，校準年營收固定，不進敏感度", "0.00")
inp("ctr0", "廣告點擊率（FY2026，分解用）", "%", None, 0.02, None, "Assumed", "公司未揭露；同上", "", "0.0%")
inp("al_g", "每用戶月廣告曝光數年增", "%", -0.01, 0.0, 0.03, "Assumed", "無證據；公司稱廣告負載仍低於同業（Interested-party，無數值）", "", "0.0%")
inp("ctr_g", "點擊率年增", "%", -0.01, 0.0, 0.02, "Assumed", "無證據", "", "0.0%")
inp("g_q4mkt", "營銷服務 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["mkt"] - 0.05, f"=Q!K{Qr['mkt']}/Q!G{Qr['mkt']}-1", YOY3["mkt"] + 0.05, "Derived", "3Q26 年增 18.8%（Q 頁）；低／高＝±5 個百分點", "", "0.0%")
inp("cpc_g27", "FY2027 每次點擊價格年增（3Q26 廣告年增約六成；全年營銷營收年增大致相同）", "%", 0.067, 0.11, 0.188, "Assumed", "營銷服務 3Q26 年增 18.8%，2027 年衰減到約 11%；高＝維持 18.8%，低＝衰減到約三分之一；3Q26 業績（https://longbridge.com/news/305980928 ）", "v0.2 由『維持 3Q26 水準』改為年增衰減：舊設定等於假設 2027 年零成長，和最近一季實績不符；沒有查到 2027 年共識", "0.0%")
inp("cpc_g", "每次點擊價格年增（FY2028 起）", "%", 0.0, 0.04, 0.08, "Assumed", "無證據；歷史 CPC 無揭露；FY2023–FY2025 營銷營收年增 19.6%、19.4%（Hist 頁）", "", "0.0%")
inp("s26", "FY2026 由 AI（廣告推薦模型、AI 素材與投放工具）帶動的營銷營收占比", "%", 0.15, 0.30, 0.50, "Assumed", "公司稱營銷服務成長主要來自 AI 驅動的廣告定向與轉化提升（Interested-party，無占比數值；未找到）", "占比口徑為本模型自訂", "0.0%")
inp("sai_A", "情境 A：FY2032 AI 帶動營銷營收占比", "%", None, 0.70, None, "Assumed", "無證據；A＝AI 推薦與投放成為主要買量方式且變現順暢", "", "0%")
inp("sai_B", "情境 B：同上", "%", None, 0.60, None, "Assumed", "同上；基準", "", "0%")
inp("sai_C", "情境 C：同上", "%", None, 0.60, None, "Assumed", "同上；C＝占比相同但單位價值低", "", "0%")
inp("rai_A", "情境 A：AI 帶動營收的每用戶月營收相對值 R（相對非 AI 帶動）", "倍", None, 1.10, None, "Assumed", "無證據；R＞1＝AI 定向與轉化使單位曝光出價更高（增量）", "公司未給無 AI 對照，R 不可由揭露反推", "0.00")
inp("rai_B", "情境 B：同上", "倍", None, 1.03, None, "Assumed", "同上；基準近於 1：AI 帶動多為既有預算轉入", "", "0.00")
inp("rai_C", "情境 C：同上", "倍", None, 0.92, None, "Assumed", "同上；C＝AI 降低創意與投放成本、單位價格被壓低（侵蝕）", "", "0.00")
inp("lam_A", "情境 A：FY2032 被其他 AI 入口分流的用戶月占比", "%", None, 0.0, None, "Assumed", "無證據；合併月活近兩年仍成長", "", "0%")
inp("lam_B", "情境 B：同上", "%", None, 0.02, None, "Assumed", "同上", "", "0%")
inp("lam_C", "情境 C：同上", "%", None, 0.06, None, "Assumed", "同上；C＝AI 助手與代理分走搜尋、資訊流與小程序入口", "", "0%")

sec("C. 營收：增值服務（本土遊戲、國際遊戲、社交網絡）、金融科技及企業服務（含 AI 雲端增量）、其他；新 AI 產品虧損")
inp("g_q4gd", "本土市場遊戲 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["gdom"] - 0.05, f"=Q!K{Qr['gdom']}/Q!G{Qr['gdom']}-1", YOY3["gdom"] + 0.05, "Derived", "3Q26 年增 11.2%（Q 頁；新聞稿以十億元一位小數揭露）", "", "0.0%")
inp("gd27_g", "FY2027 本土遊戲年增（3Q26 年增約一半）", "%", 0.045, 0.06, 0.112, "Assumed", "本土遊戲 3Q26 年增 11.2%；管理層稱遊戲明年恢復正常節奏；3Q26 業績（https://longbridge.com/news/305980928 ）", "v0.2 由『維持 3Q26 水準』改為年增衰減：舊設定等於假設 2027 年零成長，和最近一季實績不符；沒有查到 2027 年共識", "0.0%")
inp("gd28", "本土遊戲年增：FY2028", "%", 0.0, 0.03, 0.06, "Assumed", "無證據；FY2025 本土遊戲 164.2 十億（Hist 頁），常青遊戲為主", "", "0.0%")
inp("gd32", "本土遊戲年增：FY2032（FY2028 起線性）", "%", -0.01, 0.02, 0.05, "Assumed", "無證據", "", "0.0%")
inp("g_q4gi", "國際市場遊戲 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["gint"] - 0.05, f"=Q!K{Qr['gint']}/Q!G{Qr['gint']}-1", YOY3["gint"] + 0.05, "Derived", "3Q26 年增 −9.1%（Q 頁）", "", "0.0%")
inp("gi27_g", "FY2027 國際遊戲年增", "%", -0.09, 0.0, 0.03, "Assumed", "國際遊戲 3Q26 年減 9.1%，2027 年假設止跌持平；低＝維持 3Q26 跌幅；3Q26 業績（https://longbridge.com/news/305980928 ）", "v0.2 由『維持 3Q26 水準』改為年增衰減：舊設定等於假設 2027 年零成長，和最近一季實績不符；沒有查到 2027 年共識", "0.0%")
inp("gi28", "國際遊戲年增：FY2028", "%", 0.0, 0.05, 0.10, "Assumed", "無證據；FY2025 國際遊戲 77.4 十億", "", "0.0%")
inp("gi32", "國際遊戲年增：FY2032（FY2028 起線性）", "%", 0.0, 0.04, 0.08, "Assumed", "無證據", "", "0.0%")
inp("g_q4so", "社交網絡 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["soc"] - 0.05, f"=Q!K{Qr['soc']}/Q!G{Qr['soc']}-1", YOY3["soc"] + 0.05, "Derived", "社交網絡＝增值服務 − 本土遊戲 − 國際遊戲（Derived；遊戲以十億元揭露故含捨入）", "", "0.0%")
inp("so27_g", "FY2027 社交網絡年增", "%", -0.013, -0.01, 0.0, "Assumed", "社交網絡 3Q26 年減約 1%；3Q26 業績（https://longbridge.com/news/305980928 ）", "v0.2 由『維持 3Q26 水準』改為年增衰減：舊設定等於假設 2027 年零成長，和最近一季實績不符；沒有查到 2027 年共識", "0.0%")
inp("so28", "社交網絡年增：FY2028", "%", -0.02, 0.01, 0.04, "Assumed", "無證據；會員訂閱與小遊戲、直播為主", "", "0.0%")
inp("so32", "社交網絡年增：FY2032（FY2028 起線性）", "%", -0.02, 0.01, 0.03, "Assumed", "無證據", "", "0.0%")
inp("g_q4fb", "金融科技及企業服務 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["fbs"] - 0.05, f"=Q!K{Qr['fbs']}/Q!G{Qr['fbs']}-1", YOY3["fbs"] + 0.05, "Derived", "3Q26 年增 9.4%（Q 頁）；公司稱雲端服務收入年增 35%（Interested-party，金額未揭露）", "", "0.0%")
inp("fb27_g", "FY2027 金融科技及企業服務（不含 AI 雲端增量）年增（3Q26 年增約四分之三）", "%", 0.045, 0.07, 0.094, "Assumed", "金融科技及企業服務 3Q26 年增 9.4%；3Q26 業績（https://longbridge.com/news/305980928 ）", "v0.2 由『維持 3Q26 水準』改為年增衰減：舊設定等於假設 2027 年零成長，和最近一季實績不符；沒有查到 2027 年共識", "0.0%")
inp("fb28", "金融科技及企業服務（不含 AI 雲端增量）年增：FY2028", "%", 0.03, 0.07, 0.11, "Assumed", "無證據；FY2024、FY2025 年增 4.0%、8.2%（Hist 頁）", "", "0.0%")
inp("fb32", "金融科技及企業服務（不含 AI 雲端增量）年增：FY2032（FY2028 起線性）", "%", 0.02, 0.05, 0.08, "Assumed", "無證據", "", "0.0%")
inp("g_q4ot", "其他營收 Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["oth"] - 0.10, f"=Q!K{Qr['oth']}/Q!G{Qr['oth']}-1", YOY3["oth"] + 0.10, "Derived", "其他營收占營收約 1%", "", "0.0%")
inp("ot_g", "其他營收年增（FY2027 起）", "%", -0.10, 0.0, 0.10, "Assumed", "無證據", "", "0.0%")
inp("fa_A", "情境 A：FY2032 AI 雲端增量占金融科技及企業服務（不含增量）比", "%", None, 0.06, None, "Assumed", "無證據；公司稱 3Q26 雲端服務收入年增 35%、AI 帶動 GPU 租用與模型 API 需求（Interested-party），雲端營收金額未揭露（未找到）", "增量相對『最新季持平』的金融科技及企業服務路徑", "0.0%")
inp("fa_B", "情境 B：同上", "%", None, 0.03, None, "Assumed", "同上；基準", "", "0.0%")
inp("fa_C", "情境 C：同上", "%", None, 0.0, None, "Assumed", "同上；C＝AI 雲端需求被價格戰與自用算力排擠", "", "0.0%")
inp("m_cloud", "AI 雲端增量的流入 EBITDA 比（邊際）", "%", 0.15, 0.30, 0.45, "Assumed", "GPU 租用毛利低於廣告；無揭露", "", "0%")
inp("nai_q4", "新 AI 產品 Q4 26E 經營虧損（＝3Q26 推得值持平）", "百萬人民幣", 12000, f"=Q!K{Qr['nai']}", 19000, "Derived",
    "新 AI 產品虧損＝非 IFRS 經營盈利（不含新 AI 產品）− 非 IFRS 經營盈利（Q 頁；前者以十億元一位小數揭露，故 ±50 百萬）；1Q26 8,773、2Q26 10,464、3Q26 15,227", "新 AI 產品＝公司定義（元寶、混元、CodeBuddy、WorkBuddy 等）；虧損為非 IFRS 口徑（不含股票薪酬）", "#,##0")
inp("nl27_A", "情境 A：FY2027 新 AI 產品經營虧損", "百萬人民幣", None, 45000, None, "Assumed", "無證據；FY2026E 約 49.7 十億（9M 實績推得 34,464＋Q4 假設）；A＝變現（訂閱、API、企業代理）抵掉部分推論成本", "正值＝虧損；負值＝獲利", "#,##0")
inp("nl27_B", "情境 B：同上", "百萬人民幣", None, 55000, None, "Assumed", "同上；基準＝虧損隨用量再擴大", "", "#,##0")
inp("nl27_C", "情境 C：同上", "百萬人民幣", None, 70000, None, "Assumed", "同上；C＝用量快速成長、變現落後", "", "#,##0")
inp("nl32_A", "情境 A：FY2032 新 AI 產品經營虧損（FY2027 至 FY2032 線性）", "百萬人民幣", None, -20000, None, "Assumed", "無證據；A＝轉為獲利 20 十億", "", "#,##0")
inp("nl32_B", "情境 B：同上", "百萬人民幣", None, 15000, None, "Assumed", "同上；B＝仍虧損但收斂", "", "#,##0")
inp("nl32_C", "情境 C：同上", "百萬人民幣", None, 60000, None, "Assumed", "同上；C＝長期補貼", "", "#,##0")
inp("nai_da", "新 AI 產品虧損中的折舊攤銷占比（非現金，不進 EBITDA 扣減）", "%", 0.0, NAI_DA0, 0.6, "Assumed", "公司未揭露新 AI 產品的成本結構（未找到）；推論算力多為自有 GPU 折舊或雲端租用", "影響 EBITDA 與核心利益率校準；折舊攤銷另由資本支出滾動", "0%")
inp("wb_tok", "WorkBuddy 每日 token 消耗（下限；新 AI 產品推論成本參照用）", "token／日", None, sg("wb_tok")[1], None, "Interested-party", sg("wb_tok")[5], "管理層說法『逾 100 兆』；只用於參照列，不進主模型", "0.00E+00")

sec(f"D. 推論成本（讀 Tokenomics {TKV} 快照的 IF_ 名稱；不自行估 token 價格）")
inp("calls", "每個 AI 帶動用戶月的模型呼叫數（廣告推薦、素材生成）", "次", 3, 10, 30, "Assumed", "公司未揭露廣告系統的大模型呼叫量（未找到）", "用戶月 x 占比 x 呼叫數 x token x 單價", "0.0")
inp("tok_base", "每次呼叫 token 數（一般聊天總 token＝新鮮輸入＋快取輸入＋decode）", "token", None, tk_tok, None, "Analogy", f"Tokenomics {TKV} IF_TaskTokFresh／IF_TaskTokCached／IF_TaskTokDec 第 1 項（{SNAPSRC}）", "G2 第 1 條不適用：騰訊未揭露廣告端 token 量；類比聊天基數", "#,##0")
inp("tok_mult", "任務倍數（IF_TaskTokMult 第 1／2 項）", "倍", 1.0, 1.0, tk_mult2, "Analogy", f"Tokenomics {TKV} IF_TaskTokMult 第 2 項 {tk_mult2:.2f}", "對應哪個任務類別待 AI供應鏈 確認", "0.00")
inp("p1", "token 單價級距 1：全成本（IF_FullCostDefault_Luna，GB300 基準）", "US$/M", None, tk_p1, None, "Analogy", f"Tokenomics {TKV}；Luna 級（輕量模型）對應騰訊自用模型為類比", "自營全成本口徑，非市場價", "0.0000")
inp("p2", "token 單價級距 2：全成本（IF_FullCostDefault_Terra，GB300 基準）", "US$/M", None, tk_p2, None, "Analogy", f"Tokenomics {TKV}；同上", "", "0.0000")
inp("p3", "token 單價級距 3：市場價（IF_Price*_Terra 依聊天 token 結構加權）", "US$/M", None, tk_p3, None, "Analogy",
    f"Tokenomics {TKV} IF_PriceFresh／IF_PriceCached／IF_PriceOut_Terra 依 IF_TaskTok 結構加權＝({TKI['IF_PriceFresh_Terra']['values']}x{_tf}+{TKI['IF_PriceCached_Terra']['values']}x{_tc}+{TKI['IF_PriceOut_Terra']['values']}x{_td})÷{tk_tok}", "對外購買時的價格；上界", "0.0000")
inp("ptok_idx", "採用的單價級距（1／2／3）", "級", 1, 2, 3, "Analogy", "選擇哪一層 token 價格屬類比（G2 第 1 條）", "高案（3）為只動成本一邊的上界，不含聯動", "0")
inp("r_link", "價格與成本聯動：單價級距每高於 2 一級，R 上調量", "倍", 0.0, 0.0, 0.08, "Assumed", "高價模型品質較佳換得較高變現（G2 第 2 條聯動案）；無證據", "只與單價級距 3 同時改才有效果，見 Sens 聯動案", "0.00")
inp("route", "模型組合：改走低價模型（級距 1）的呼叫比例", "%", 0.0, 0.0, 0.5, "Assumed", "路由到便宜模型（G2 第 2 條模型組合案）", "", "0%")
inp("route_pen", "路由到低價模型的品質代價：R 下修量（全數改走時）", "倍", 0.05, 0.10, 0.20, "Assumed", "無證據", "只與路由比例同時改才有效果，見 Sens 組合案", "0.00")

sec("E. 損益與現金流（比率參數基準＝持平於最近實績；收斂只放敏感度，G2 第 3 條）")
inp("m_core", "核心 EBITDA 利益率（不含新 AI 產品虧損的現金部分、不含其他收益淨額；3Q26 單季）", "%", 0.42, f"=(Q!K{Qr['ebitda_x']}+Q!K{Qr['nai']}*(1-@nai_da@))/Q!K{Qr['rev']}", M_9M, "Derived", "（公司定義 EBITDA ＋ 新 AI 產品虧損 x (1 − 折舊占比)）÷ 營收，3Q26（Q 頁）；高案＝9M26", "v0.2 由 9M26 的 44.9% 改為 3Q26 單季 43.5%：管理層說消費偏弱與記憶體漲價的壓力會持續數季（https://longbridge.com/news/305980928 ）。低案 42% 為再降約 1.5 個百分點；新 AI 產品虧損另列（C 節）", "0.0%")
inp("m_q4", "Q4 26E 核心 EBITDA 利益率（＝3Q26 單季）", "%", 0.42, "=@m_core@", M_9M, "Derived", "同 m_core", "", "0.0%")
inp("m_inc", "營銷 AI 增量營收的流入 EBITDA 比（邊際）", "%", 0.45, 0.65, 0.85, "Assumed", "3Q26 營銷服務毛利率 52%（Interested-party，電話會議）；廣告增量邊際利益高於平均；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（損失營收）的流出 EBITDA 比（邊際）", "%", 0.45, 0.60, 0.80, "Assumed", "損失的廣告收入固定成本不減；無揭露", "", "0%")
inp("cogs_pct", "營業成本率（近四季）", "%", COGS_PCT - 0.03, f"=Q!N{Qr['cogs']}/Q!N{Qr['rev']}", COGS_PCT + 0.03, "Derived", "營業成本 ÷ 營收，近四季（Q 頁；4Q25 為 FY2025 − 9M25 推得）", "只影響毛利與營業費用的拆分，不影響營業利益", "0.0%")
inp("og_y", "其他收益淨額占（類現金＋上市與非上市投資帳面）比", "%", -0.002, OG_Y, 0.004, "Derived", f"近四季其他收益淨額 {TTM('ogain'):,.0f} ÷ 類現金與投資 {OGBASE:,.0f}（Q 頁、本頁）", "其他收益含公允價值變動、減值與補助，不進 EBITDA 與 DCF；資產已在股權橋", "0.000%")
inp("fin_net", "淨財務收益與權益法損益（年，近四季；利息收入＋財務成本＋分佔聯營及合營公司盈利）", "百萬人民幣", FIN_NET * 0.5, FIN_NET, FIN_NET * 1.5, "Derived", "近四季合計（Q 頁）；投資收益淨額不預測（波動、已在股權橋）", "只進損益與 EPS，不進 FCFF（DCF 只用 EBIT）", "#,##0")
inp("tax", "稅率（近四季；分母為不含投資收益與權益法損益的盈利）", "%", 0.15, f"=Q!N{Qr['tax']}/(Q!N{Qr['pbt']}-Q!N{Qr['eqm']}-Q!N{Qr['invg']})", 0.25, "Derived", "近四季所得稅 ÷（除稅前盈利 − 權益法損益 − 投資收益）（Q 頁）；FY2023–FY2025 帳面有效稅率為 26.8%、18.6%、17.1%（Hist 頁）；中國法定 25%、高新技術企業 15%", "v0.2 更正分母：稅率是套在不含投資收益的 EBIT 上，分母也要扣掉這兩項（多為已稅或免稅），否則稅率偏低", "0.0%")
inp("da_g_q4", "Q4 26E 折舊攤銷相對 3Q26 季增", "%", 0.03, 0.08, 0.15, "Assumed", "折舊攤銷（推得）1Q26 18,045、2Q26 18,020、3Q26 19,749（Q 頁）；3Q26 資本開支 81,433", "", "0%")
inp("capex_q4", "資本開支 Q4 26E（DCF stub 用；FY2026E＝9M26 實績＋本列；公司 EBITDA 表口徑）", "百萬人民幣", 55000, 75000, 90000, "Assumed",
    "公司未給數值指引；管理層稱現金資本開支處於高峰、2026 年餘下時間至 2027 年在此水準上下（Interested-party）；3Q26 應計口徑 81,433、現金口徑 65,100", "", "#,##0")
inp("capex26", "資本開支 FY2026E（＝9M26 實績＋Q4 26E 假設；公式）", "百萬人民幣", None, f"=Q!M{Qr['capex']}+@capex_q4@", None, "Derived", "9M26 實績 166,153（Verified）＋Q4 26E 假設（Assumed）", "FY2027 折舊攤銷由 FY2026 資本支出滾動", "#,##0")
inp("capex27", "資本開支 FY2027E（應計口徑，同 Q 頁公司 EBITDA 表）", "百萬人民幣", 260000, 325700, 345000, "Assumed", "3Q26 應計資本開支 81,433 x 4（把一季實績延伸到全年是假設）；管理層稱 2026 年餘下時間到 2027 年在高峰附近波動、2028 年後明顯下降（Interested-party，https://longbridge.com/news/305980928 ）", "v0.2 由 260,000 改為 325,700：260,000 是現金口徑（65.1 十億 x 4），但模型的折舊與算力預付款加回都用應計口徑，兩者不配。低案＝現金口徑；高案＝再高約 6%", "#,##0")
inp("capex_pct", "資本開支占營收（FY2028 起，持平）", "%", 0.10, 0.15, 0.22, "Assumed", "FY2024 11.6%、FY2025 10.5%（Hist 頁）；FY2026E 約 30%；管理層稱 2028 年資本開支會明顯下降（Interested-party）", "", "0.0%")
inp("cont_pct", "媒體內容付款＋租賃付款占營收（資本支出當量，全部預測年）", "%", 0.025, CONT_Q3, 0.04, "Derived", f"3Q26 媒體內容付款 4.6＋租賃付款 2.0 十億 ÷ 3Q26 營收（{SQ3}；公司自由現金流定義中扣除）", "折舊攤銷含內容攤銷與使用權資產折舊，故現金付款併入資本支出當量並進折舊滾動", "0.0%")
inp("dep_sl", "折舊滾動法（1＝直線，每年資本支出自次年起按年限平均攤提；0＝舊版餘額遞減滾動）", "0／1", 0, 1, None, "Derived", "計算方式；PL 頁折舊攤銷", "v0.2 新增：舊式五年後仍有約三分之一沒攤完，與折舊年限不符", "0")
inp("life", "折舊年限（伺服器、GPU、內容與使用權資產混合）", "年", 4, 5, 7, "Assumed", "公司未揭露年限（未找到）；D&A 隨前期資本支出滾動", "", "0")
inp("wc_k", "營運資金增加占營收增量", "%", 0.03, 0.0, -0.03, "Assumed", "歷史比率未計算；平台與支付業務通常為負營運資金", "", "0%")
inp("dps0", "每股股利（FY2025 末期股息，港元；最近一次已發放）", "港元", None, sg("dps_final")[1], None, "Interested-party", sg("dps_final")[5], "DCF 規格第 3a 節 dps_tgt：最近一次已發放年度股利；FY2024 為 4.50 港元", "0.00")
inp("nci_pl", "非控制性權益占期內盈利比（EPS 用）", "%", 0.015, 0.0216, 0.03, "Derived", "FY2025：（期內盈利 229,801 − 應佔 224,842）÷ 229,801＝2.16%（騰訊 FY2025 業績新聞稿）；3Q26 為 2.34%", "只影響 EPS 與本益比，不影響 DCF 與 P/S 主腿", "0.00%")
inp("dps_g", "每股股利年增", "%", 0.0, 0.10, 0.18, "Assumed", "FY2025 年增 17.8%；無揭露政策", "", "0%")
inp("sbc_pct", "股票薪酬占營收（近四季；DCF 加回對照用，不進主模型）", "%", None, SBC_PCT, None, "Derived", "近四季以股份為基礎的薪酬（非 IFRS 調節項）÷ 營收（Q 頁）", "主模型已把股票薪酬計為費用；Recon 並列加回讀數（G4 第 2 條）；低於 15%，G13 延伸期收斂不適用", "0.00%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（中國 10 年期國債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）；Trading Economics 非官方收盤、單一來源；現金流為人民幣，故用 CN（G11 第 5 條）", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta", "β（StockAnalysis 0.75，Blume 調整）", "倍", 0.7, "=0.67*0.75+0.33", 1.2, "Derived", sg("beta_ss")[5] + "（頁面更新日 2026-11-14；第二來源未取得）", "低 β 使 ke 只有約 5.7%；高案 1.2 對應全球大型網路股常見水準（Assumed）", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.005, 0.01, 0.02, "Assumed", "公司為投資級發行人；票據殖利率未逐檔查證（未找到）", "", "0.0%")
inp("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格預設 3%；RONIC＝WACC 時永續價值＝FY2032 NOPAT x (1+g) ÷ WACC（新投資價值中性），g 只經 (1+g) 一項影響，敏感度小", "", "0.0%")
# 成長比改兩邊同為未來四季（規格第 5 節第 4 條；2026-12-24）。分子＝本模型情境 B 的 FY2027 年增，和 DCF 用同一條營收路徑；
# 分母＝九家同業的 2027 年年增中位。名單就是共用庫的同業名單，沒有增減；取到值的九家中，低於 2% 的（微博、快手）依共用工具同一條規則不列入。
for _k, _lab, _v, _tag, _src, _nt in (
        ("gn_goog", "Alphabet", 631.203 / 502.873 - 1, "Derived", "本庫模型 alphabet/dist/20261206_Alphabet個股模型_v0.3.13.xlsx PL!H83 ÷ G83 − 1（情境 B，FY2027 ÷ FY2026）", ""),
        ("gn_meta", "Meta", 316.833 / 258.050 - 1, "Derived", "本庫模型 meta/dist/20261206_Meta個股模型_v0.2.4.xlsx PL!H63 ÷ G63 − 1（情境 B）", ""),
        ("gn_naver", "Naver", 15502.418 / 13593.984 - 1, "Derived", "本庫模型 software_ai/naver PL!G85 ÷ F85 − 1（情境 B）", "含 2027 年起的 AI Factory 營收"),
        ("gn_kakao", "Kakao", 8942.278 / 8301.323 - 1, "Derived", "本庫模型 software_ai/kakao PL!G77 ÷ F77 − 1（情境 B）", ""),
        ("gn_nexon", "Nexon", 553.406 / 524.993 - 1, "Derived", "本庫模型 software_ai/nexon PL!G96 ÷ F96 − 1（情境 B）", ""),
        ("gn_bidu", "百度", 0.0553, "Interested-party", "賣方共識 2027 年 133.74 對 2026 年 126.73 十億人民幣，31 位：https://finance.yahoo.com/quote/bidu/analysis（2026-12-24 擷取）", "賣方預估"),
        ("gn_ttwo", "Take-Two", 0.25 * 0.3644 + 0.75 * 0.005, "Interested-party", "賣方共識，依與 2027 年重疊月數加權：3／12 x FY2027E 36.4%＋9／12 x FY2028E 0.5%：https://stockanalysis.com/stocks/ttwo/forecast/（頁面 2026-11-23）", "與本庫 Netflix 模型用同一個數字；FY2027 含 GTA VI 上市的一次性跳升，Sens 另列剔除案"),
        ("gn_wb", "微博", 0.0075, "Interested-party", "賣方共識 2027 年 1.76 對 2026 年 1.75 十億美元，17 位：https://finance.yahoo.com/quote/WB/analysis/（2026-11-11 頁面）", "低於 2%，不列入中位"),
        ("gn_ks", "快手", 128827.621 / 136057.343 - 1, "Derived", "本庫模型 software_ai/kuaishou PL!G73 ÷ F73 − 1（情境 B）", "負成長，不列入中位")):
    inp(_k, f"同業 2027 年營收年增：{_lab}", "%", None, _v, None, _tag, _src, _nt, "0.0%")
inp("gn_peer", "同業 2027 年營收年增中位（剔除一次性跳升與低於 2% 者，九家取六家）", "%", None, "=MEDIAN(@gn_goog@,@gn_meta@,@gn_naver@,@gn_kakao@,@gn_nexon@,@gn_bidu@)", None, "Derived", "上列九家去掉 Take-Two、微博、快手", "規格第 5 節第 4 條；九家都取得，過半數", "0.0%")
inp("gn_co", "本公司 2027 年營收年增（情境 B；與 DCF 同一條營收路徑）", "%", None, "=PL!G81/PL!F81-1", None, "Derived", "PL 頁情境 B 合併營收 FY2027 ÷ FY2026 − 1", "股價基準日起 12 個月約為曆年 2027", "0.0%")
inp("rm_psgm", "歷史相對 PSG 中位（未乘成長比）", "倍", None, RMG["psg_stats"]["median"], None, "Derived", "software_ai/data/relmult_hist/out/tencent.json：psg_stats.median", "", "0.000")
inp("rm_psi", "PS 讀數（歷史相對 P/S 中位）", "倍", None, RMG["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/tencent.json：ps_reading", "", "0.000")
_PL, _PH = RMG["ps_stats"]["min"], RMG["ps_stats"]["max"]
inp("rel_adj", "同業倍數相對調整：相對倍數（本公司 ÷ 同業；歷史 PS 與 PSG 兩讀數幾何平均）", "倍", RMG["sens"]["low"], f"=MIN({_PH!r},MAX({_PL!r},IF(MIN(@gn_co@,@gn_peer@)<0.02,@rm_psi@,SQRT(@rm_psi@*@rm_psgm@*@gn_co@/@gn_peer@))))", RMG["sens"]["high"], "Derived",
    "PS 讀數與前瞻 PSG 讀數（歷史相對 PSG 中位 x 未來四季成長比）的幾何平均，夾在自身近 20 季相對 P/S 的最低到最高；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 5 節", "過去四季口徑是 " + f"{RMG['geo_base']:.3f}（Sens 並列）。低／高＝共用庫 sens.low／sens.high；Sens 另列只用 PS、只用 PSG、相對倍數＝1.00 三案。G6：Comparable 主腿為 P/S 口徑", "0.000")
# 最近一季同業中位直接由歷史相對倍數檔取（2026-12-24 起 peer_ps 檔的 db_last_quarter 也已含 Naver、Kakao，兩處同值 2.18；補季之前的 3.80 不再有效）
_dbq = [x for x in RMG["ps_series"] if x["peer_median"]][-1]
_dbm = _dbq["peer_median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取歷史資料庫最近一季中位 {_dbm:.2f}（季末日 {_dbq['q']}，{_dbq['n_peers']} 家）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, 1, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；預設、可撤回", "本公司三情境企業價值皆為正時不影響數值", "0")
inp("comp_nci", "同業比較是否扣非控制權益（0＝不扣；1＝舊版做法）", "0／1", None, 0, 1, "Derived", "市值 ÷ 營收得到的已是母公司股東的市值，同業市值本來就不含少數股權", "v0.2 新增；DCF 股權橋照常扣除", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識目標價（財報後，港元）", "港元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5], "來源誘因：賣方預估；只作對照，不進模型", "0.00")
inp("cons_rev26", "市場共識 FY2026 營收（財報後）", "百萬人民幣", None, sg("cons_rev26")[1], None, "Interested-party", sg("cons_rev26")[5], "來源誘因：賣方預估；只作對照", "#,##0")
inp("cons_eps26", "市場共識 FY2026 EPS（人民幣；口徑未說明，可能為非 IFRS）", "人民幣", None, sg("cons_eps26")[1], None, "Interested-party", sg("cons_eps26")[5], "來源誘因：賣方預估；只作對照", "0.00")

NAMES_SCN = {"sai_A", "sai_B", "sai_C", "rai_A", "rai_B", "rai_C", "lam_A", "lam_B", "lam_C", "tpw_A", "tpw_B", "tpw_C", "fa_A", "fa_B", "fa_C",
             "nl27_A", "nl27_B", "nl27_C", "nl32_A", "nl32_B", "nl32_C"}
SENS_SKIP = {"r_link", "route_pen"}
SENS_NOMODEL = {"sbc_pct", "cons_tp", "cons_rev26", "cons_eps26", "wb_tok"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", f"事實來源：facts_tencent.py（寫出 data/facts_tencent.csv）、data/research_tencent.md；推論成本只讀 data/{SNAPF}（Tokenomics {TKV}）。金額百萬人民幣，每股值先以人民幣算、再轉港元；曆年制，FY2026＝2026-01～2026-12。", None)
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
    """把 @鍵@ 換成 E 欄儲存格位址。"""
    return re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v) if isinstance(v, str) else v


r = 4
IN_LAST = 0
for row in IN_ROWS:
    if row[0] == "#":
        put(IN, f"A{r}", row[1], BOLD)
        r += 1
        continue
    key, label, unit, lo, base, hi, tag, src, note, fmt = row
    put(IN, f"A{r}", key)
    put(IN, f"B{r}", label)
    put(IN, f"C{r}", unit)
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
    put(IN, f"G{r}", tag)
    put(IN, f"H{r}", src)
    put(IN, f"I{r}", note)
    IN_LAST = r
    r += 1
r += 1
put(IN, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", BOLD)
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]):
    put(IN, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SCN_ROWS = {}
for k, lab, unit, kA, kB, kC, fm in (("scn_sai", "FY2032 AI 帶動營銷營收占比", "%", "sai_A", "sai_B", "sai_C", "0%"),
                                      ("scn_rai", "AI 帶動營收的每用戶月營收相對值 R", "倍", "rai_A", "rai_B", "rai_C", "0.00"),
                                      ("scn_lam", "FY2032 被分流用戶月占比", "%", "lam_A", "lam_B", "lam_C", "0%"),
                                      ("scn_fa", "FY2032 AI 雲端增量占金融科技及企業服務比", "%", "fa_A", "fa_B", "fa_C", "0.0%"),
                                      ("scn_nl27", "FY2027 新 AI 產品經營虧損（百萬人民幣）", "百萬人民幣", "nl27_A", "nl27_B", "nl27_C", "#,##0"),
                                      ("scn_nl32", "FY2032 新 AI 產品經營虧損（百萬人民幣；負＝獲利）", "百萬人民幣", "nl32_A", "nl32_B", "nl32_C", "#,##0"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k)
    put(IN, f"B{r}", lab)
    put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在 AI 驅動（AI 帶動占比、R、分流、AI 雲端增量、新 AI 產品虧損）分化（見 README『情境分化依據』）")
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
put(Q, "A1", "Q — 歷史事實（騰訊業績新聞稿；逐列來源。百萬人民幣）", BOLD)
put(Q, "A2", "L＝FY2025（1Q25–4Q25 加總）、M＝9M26 實績、N＝近四季（4Q25–3Q26）、O＝Q4 26E（In 頁成長率與利益率）、P＝FY2026E（M＋O）。4Q25 的費用科目＝FY2025 − 9M25（Derived）。折舊攤銷＝公司定義 EBITDA − 營業利益 ＋ 其他收益淨額（Derived）；新 AI 產品虧損＝非 IFRS 經營盈利（不含新 AI 產品）− 非 IFRS 經營盈利（Derived，2026 年起揭露）。全文逐列見 data/facts_tencent.csv。", None)
QH = ["鍵", "指標", "單位"] + FN.QS + ["FY2025", "9M26A", "近四季", "Q4 26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
DERIVQ = {"soc": "={c}{vas}-{c}{gdom}-{c}{gint}", "ebit_x": "={c}{oi}-{c}{ogain}", "da": "={c}{ebitda_x}-{c}{ebit_x}",
          "nonop": "={c}{invg}+{c}{int}+{c}{fin}+{c}{eqm}", "nai": "={c}{exai}-{c}{nioi}"}
QLAB2 = {"soc": "社交網絡營收（＝增值服務 − 本土遊戲 − 國際遊戲；Derived）", "ebit_x": "營業利益（不含其他收益淨額；Derived）",
         "da": "折舊攤銷（＝公司定義 EBITDA − 不含其他收益的營業利益；Derived）", "nonop": "營業外淨額（投資收益＋利息收入＋財務成本＋權益法損益；Derived）",
         "nai": "新 AI 產品經營虧損（非 IFRS；＝不含新 AI 產品的非 IFRS 經營盈利 − 非 IFRS 經營盈利；Derived）"}
NEED = {"ebit_x": ("ogain",), "da": ("ogain",), "nonop": ("invg",), "nai": ("exai",), "soc": ()}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k)
    put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k))
    put(Q, f"C{rr}", FN.QUNIT.get(k, "百萬人民幣"))
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            if v is not None:
                put(Q, f"{QC[q]}{rr}", v, BLUE, None, "#,##0")
    if k in DERIVQ:
        for i_, q in enumerate(FN.QS):
            if any(FN.QDATA[n][i_] is None for n in NEED[k]): continue
            c = QC[q]
            put(Q, f"{c}{rr}", DERIVQ[k].format(c=c, **QROW), None, None, "#,##0")
    if k == "nai":
        put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "#,##0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0")
    else:
        put(Q, f"L{rr}", f"=SUM({cE}{rr}:{cH}{rr})", None, None, "#,##0")
        put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "#,##0")
        put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "#,##0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0")
    tag = "Derived" if k in DERIVQ else ("Interested-party" if k in ("exai", "nioi") else "Verified")
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else FN.SRC_Q["3Q26"] + "（各季取該季新聞稿或次年同季比較欄；4Q25 費用科目為 FY2025 − 9M25）")
    if k == "exai": put(Q, f"S{rr}", "公司自訂口徑；以十億元一位小數揭露")
    if k == "nioi": put(Q, f"S{rr}", "非 IFRS 指標（公司定義，剔除股票薪酬、攤銷等）；公司有呈現較佳獲利的誘因")
R_ = QROW
O_ = lambda k: f"O{R_[k]}"
for k, g in (("gdom", "g_q4gd"), ("gint", "g_q4gi"), ("soc", "g_q4so"), ("mkt", "g_q4mkt"), ("fbs", "g_q4fb"), ("oth", "g_q4ot")):
    put(Q, O_(k), f"={cH}{R_[k]}*(1+{I(g)})", None, None, "#,##0")
put(Q, O_("vas"), f"={O_('gdom')}+{O_('gint')}+{O_('soc')}", None, None, "#,##0")
put(Q, O_("rev"), f"={O_('vas')}+{O_('mkt')}+{O_('fbs')}+{O_('oth')}", None, None, "#,##0")
put(Q, O_("da"), f"={cK}{R_['da']}*(1+{I('da_g_q4')})", None, None, "#,##0")
put(Q, O_("nai"), f"={I('nai_q4')}", None, None, "#,##0")
put(Q, O_("ebitda_x"), f"={I('m_q4')}*{O_('rev')}-{O_('nai')}*(1-{I('nai_da')})", None, None, "#,##0")
put(Q, O_("ebit_x"), f"={O_('ebitda_x')}-{O_('da')}", None, None, "#,##0")
OGB = f"({I('cash_like')}+{I('inv_l')}+{I('inv_u')})"
put(Q, O_("ogain"), f"={I('og_y')}*{OGB}/4", None, None, "#,##0")
put(Q, O_("oi"), f"={O_('ebit_x')}+{O_('ogain')}", None, None, "#,##0")
put(Q, O_("cogs"), f"={I('cogs_pct')}*{O_('rev')}", None, None, "#,##0")
put(Q, O_("nonop"), f"={I('fin_net')}/4", None, None, "#,##0")
put(Q, O_("pbt"), f"={O_('oi')}+{O_('nonop')}", None, None, "#,##0")
put(Q, O_("tax"), f"={O_('pbt')}*{I('tax')}", None, None, "#,##0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0")
put(Q, O_("capex"), f"={I('capex_q4')}", None, None, "#,##0")
for k in ("sm", "ga", "invg", "int", "fin", "eqm", "nioi", "exai", "sbc"):
    Q[f"O{R_[k]}"].value = None; Q[f"P{R_[k]}"].value = None
QSR = QROW["capex"] + 3
put(Q, f"A{QSR}", "單點事實（facts_tencent.py 的 SINGLE；數值＝D 欄）", BOLD)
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
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；百萬人民幣）。取自騰訊 FY2024、FY2025 業績新聞稿；FY2023、FY2024 增值服務子分部未取得（留空）。遊戲子分部本頁取 FY2025 全年新聞稿（164,200／77,400）；PL 頁 FY2025 取 Q 頁四季加總（164,300／77,300），差 100 為各季以十億元一位小數揭露的捨入", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for j, v in enumerate(vals):
        if v is not None: put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "騰訊 FY2024 業績新聞稿（FY2023、FY2024）、FY2025 業績新聞稿（FY2025）")
    rr += 1
for k, (lab, d) in FN.YSUB.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for y, v in d.items():
        put(HS, f"{L(3+FN.YYR.index(y))}{rr}", v, BLUE, None, "#,##0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "騰訊 FY2025 業績新聞稿（以十億元一位小數揭露）")
    rr += 1
HR_["y_soc"] = rr
put(HS, f"A{rr}", "社交網絡營收（＝增值服務 − 本土遊戲 − 國際遊戲；Derived）"); put(HS, f"B{rr}", "百萬人民幣")
put(HS, f"E{rr}", f"=E{HR_['y_vas']}-E{HR_['y_gdom']}-E{HR_['y_gint']}", None, None, "#,##0"); put(HS, f"F{rr}", "Derived")
rr += 1
HR_["y_da"] = rr
put(HS, f"A{rr}", "折舊攤銷（＝公司定義 EBITDA − 營業利益 ＋ 其他收益淨額；Derived）"); put(HS, f"B{rr}", "百萬人民幣")
for c in "DE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_ebitda']}-{c}{HR_['y_oi']}+{c}{HR_['y_ogain']}", None, None, "#,##0")
put(HS, f"F{rr}", "Derived")
rr += 1
put(HS, f"A{rr}", "檢查：分部營收合計 − 合併營收（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_vas']}+{c}{HR_['y_mkt']}+{c}{HR_['y_fbs']}+{c}{HR_['y_oth']}-{c}{HR_['y_rev']}", None, None, "0.0")
rr += 1
put(HS, f"A{rr}", "檢查：毛利 − 銷售 − 一般及行政 ＋ 其他收益 − 經營盈利（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_gp']}-{c}{HR_['y_sm']}-{c}{HR_['y_ga']}+{c}{HR_['y_ogain']}-{c}{HR_['y_oi']}", None, None, "0.0")
HS.column_dimensions["A"].width = 56

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（百萬人民幣；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E＝9M26 實績＋Q4 預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（原型 A，營銷服務按廣告計價）：營銷服務＝用戶月 Q x（1 − 分流 λ）x 每用戶月營收 u x（1 + 占比 s x（R − 1）），u＝廣告負載 x 點擊率 x 每次點擊價格（CPC 由 FY2026 校準反推）。"
             "AI 淨效果（營收層）＝營銷增量（Q・s・(R−1)・u）＋ 侵蝕（−λ・Q・u）＋ AI 雲端增量 − 廣告端推論成本（Q・s・呼叫數・token・單價・匯率；讀 Tokenomics）− 新 AI 產品經營虧損。損益平衡 R*＝1 + 推論成本 ÷ 單位營收。"
             "EBITDA＝核心利益率 x（營收扣 AI 增減）＋ 各 AI 項的邊際流入 − 新 AI 產品虧損的現金部分；營業利益＝EBITDA − 折舊攤銷（隨資本支出滾動）＋ 其他收益淨額（＝毛利 − 銷售 − 一般及行政 ＋ 其他收益，公司口徑）。"
             "投資收益與權益法損益不進營業利益與 FCFF（投資已在股權橋）。FY2027E 各子線以 3Q26 年增衰減設定（Assumed；v0.2）。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, SR_, CR, CR2 = 5, 6, 7, 8
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{SR_}", "AI 爬升比例（FY2026＝0，FY2032＝1）"); put(PL, f"B{SR_}", "比例")
put(PL, f"A{CR}", "成長率收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
put(PL, f"A{CR2}", "成長率收斂比例（FY2028＝0，FY2032＝1）"); put(PL, f"B{CR2}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 3)
    put(PL, f"{CL[j]}{SR_}", f"=MAX(0,{CL[j]}{TR})/6", None, None, "0.000")
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")
    put(PL, f"{CL[j]}{CR2}", f"=MAX(0,{CL[j]}{TR}-2)/4", None, None, "0.000")


def path(a, b, col, row=CR):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${row})"


BLOCK = ["q", "lam", "sh", "reff", "al", "ctr", "cpc", "u", "base", "ero", "inc", "mkt", "chk_id", "gdom", "gint", "soc", "vas", "fbs0", "fai", "fbs", "oth", "rev", "chk_seg", "chk_sub",
         "inf", "nai", "ai_net", "rstar", "dinc", "dinf", "dnai", "ai_oi", "ebitda", "da", "capex", "ebit", "ogain", "oi", "om", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"q": ("用戶月 Q（總，未扣分流；合併月活 x 12 ÷ 1000）", "十億用戶月"), "lam": ("分流占比 λ（被其他 AI 入口分走的用戶月）", "%"), "sh": ("AI 帶動營銷營收占比 s", "%"),
         "reff": ("AI 帶動營收的每用戶月營收相對值 R（含聯動與路由）", "倍"), "al": ("每用戶月廣告曝光數（廣告負載）", "個"), "ctr": ("廣告點擊率 CTR", "%"), "cpc": ("每次點擊價格 CPC（校準年由營收反推；隨 u 的每千用戶月口徑）", "人民幣／每千次點擊"),
         "u": ("每用戶月營收 u＝廣告負載 x CTR x CPC（營銷營收百萬人民幣 ÷ 十億用戶月）", "人民幣／每千用戶月"), "base": ("基礎營收 Q・u（無 AI 差異、無侵蝕）", "百萬人民幣"), "ero": ("AI 侵蝕：分流損失 −λ・Q・u", "百萬人民幣"),
         "inc": ("AI 增量：(1−λ)・Q・u・s・(R−1)", "百萬人民幣"), "mkt": ("營銷服務", "百萬人民幣"), "chk_id": ("檢查：營銷服務 − Q(1−λ)u(1+s(R−1))", "百萬人民幣"),
         "gdom": ("本土市場遊戲", "百萬人民幣"), "gint": ("國際市場遊戲", "百萬人民幣"), "soc": ("社交網絡", "百萬人民幣"), "vas": ("增值服務", "百萬人民幣"),
         "fbs0": ("金融科技及企業服務（不含 AI 雲端增量）", "百萬人民幣"), "fai": ("AI 雲端增量（AI 模組二）", "百萬人民幣"), "fbs": ("金融科技及企業服務", "百萬人民幣"), "oth": ("其他", "百萬人民幣"),
         "rev": ("合併營收", "百萬人民幣"), "chk_seg": ("檢查：分部合計 − 合併營收", "百萬人民幣"), "chk_sub": ("檢查：子線合計 − 分部（增值服務三子線；金融科技及企業服務兩子線）", "百萬人民幣"),
         "inf": ("廣告端推論成本（讀 Tokenomics 全成本，類比）", "百萬人民幣"), "nai": ("新 AI 產品經營虧損（AI 模組三；正＝虧損）", "百萬人民幣"),
         "ai_net": ("AI 淨效果（營收層：營銷增量 + 侵蝕 + AI 雲端增量 − 廣告端推論 − 新 AI 產品虧損）", "百萬人民幣"), "rstar": ("損益平衡 R*（增量剛好抵廣告端推論成本）", "倍"),
         "dinc": ("營銷 AI 增量相對 FY2026 校準年", "百萬人民幣"), "dinf": ("廣告端推論成本相對 FY2026 校準年", "百萬人民幣"), "dnai": ("新 AI 產品虧損相對 FY2026", "百萬人民幣"),
         "ai_oi": ("AI 淨效果（EBITDA 層，相對 FY2026：增量 x 邊際 + 侵蝕 x 邊際 + 雲端增量 x 邊際 − 推論增量 − 新 AI 虧損增量的現金部分）", "百萬人民幣"),
         "ebitda": ("EBITDA（公司定義：不含其他收益淨額）", "百萬人民幣"), "da": ("折舊攤銷（含內容攤銷與使用權資產折舊；AI 模組四）", "百萬人民幣"), "capex": ("資本支出當量（資本開支＋媒體內容與租賃付款；AI 模組四）", "百萬人民幣"),
         "ebit": ("營業利益（不含其他收益淨額；DCF 用）", "百萬人民幣"), "ogain": ("其他收益淨額", "百萬人民幣"), "oi": ("營業利益（IFRS 口徑，含其他收益淨額）", "百萬人民幣"), "om": ("營業利益率", "%"),
         "cogs": ("營業成本（含推論成本增量）", "百萬人民幣"), "gp": ("毛利", "百萬人民幣"), "opx": ("營業費用（淨，殘差＝毛利 − 營業利益）", "百萬人民幣"),
         "nonop": ("營業外淨額（利息收入、財務成本、權益法損益；實績年含投資收益）", "百萬人民幣"),
         "pbt": ("稅前利益", "百萬人民幣"), "tax": ("所得稅", "百萬人民幣"), "ni": ("稅後淨利（合計，含非控制性權益）", "百萬人民幣"), "eps": ("EPS（應佔淨利＝合計淨利 x（1 − 非控制性權益占比）÷ 評價日股數，人民幣）", "人民幣")}
PCT = {"lam", "sh", "ctr", "om"}
PR = {}
row = 10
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
QP = lambda k: f"Q!$P${QROW[k]}"
QLc = lambda k: f"Q!$L${QROW[k]}"
tokx = f"({I('tok_base')}*{I('tok_mult')})"
pidx = f"MIN(3,MAX(1,{I('ptok_idx')}))"
pbase = f"CHOOSE({pidx},{I('p1')},{I('p2')},{I('p3')})"
peff = f"((1-{I('route')})*{pbase}+{I('route')}*{I('p1')})"
SEGS = ("vas", "mkt", "fbs", "oth")
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        seg_chk = f"={c}{R['vas']}+{c}{R['mkt']}+{c}{R['fbs']}+{c}{R['oth']}-{c}{R['rev']}"
        sub_chk = f"={c}{R['gdom']}+{c}{R['gint']}+{c}{R['soc']}-{c}{R['vas']}+{c}{R['fbs0']}+{c}{R['fai']}-{c}{R['fbs']}"
        if j < 3:
            hc = "CDE"[j]
            if j < 2:
                f["rev"] = f"=Hist!{hc}{HR_['y_rev']}"
                for k_, hk in (("vas", "y_vas"), ("mkt", "y_mkt"), ("fbs", "y_fbs"), ("oth", "y_oth"), ("oi", "y_oi"), ("ogain", "y_ogain"), ("cogs", "y_cogs"), ("tax", "y_tax")):
                    f[k_] = f"=Hist!{hc}{HR_[hk]}"
                f["nonop"] = f"=Hist!{hc}{HR_['y_pbt']}-Hist!{hc}{HR_['y_oi']}"
                if j == 1:
                    f["da"] = f"=Hist!{hc}{HR_['y_da']}"; f["capex"] = f"=Hist!{hc}{HR_['y_capex']}"
            else:
                for k_ in ("rev", "vas", "gdom", "gint", "soc", "mkt", "fbs", "oth", "cogs", "oi", "ogain", "nonop", "tax", "da", "capex"):
                    f[k_] = f"={QLc(k_)}"
                f["fbs0"] = f"={c}{R['fbs']}"; f["fai"] = 0
                f["chk_sub"] = sub_chk
            f["chk_seg"] = seg_chk
            f["ebit"] = f"={c}{R['oi']}-{c}{R['ogain']}"
            if j > 0: f["ebitda"] = f"={c}{R['ebit']}+{c}{R['da']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        else:
            first = j == 3
            f["q"] = f"={I('mau0')}*12/1000" if first else f"={p}{R['q']}*(1+{I('gq')})"
            f["lam"] = 0 if first else f"={scn(s,'lam')}*{c}${SR_}"
            f["sh"] = f"={I('s26')}+({scn(s,'sai')}-{I('s26')})*{c}${SR_}"
            f["reff"] = f"={scn(s,'rai')}+{I('r_link')}*MAX(0,{pidx}-2)-{I('route_pen')}*{I('route')}"
            if first:
                f["mkt"] = f"={QP('mkt')}"
                f["u"] = f"={c}{R['mkt']}/({c}{R['q']}*(1+{c}{R['sh']}*({c}{R['reff']}-1)))"
                f["al"] = f"={I('al0')}"; f["ctr"] = f"={I('ctr0')}"; f["cpc"] = f"={c}{R['u']}/({c}{R['al']}*{c}{R['ctr']})"
                for k_ in ("gdom", "gint", "soc", "oth"):
                    f[k_] = f"={QP(k_)}"
                f["fbs0"] = f"={QP('fbs')}"; f["fai"] = 0
                f["nai"] = f"={QP('nai')}"
                f["dinc"] = 0; f["dinf"] = 0; f["dnai"] = 0
                f["capex"] = f"={I('capex26')}+{I('cont_pct')}*{c}{R['rev']}"; f["da"] = f"={QP('da')}"
                f["ebitda"] = f"={QP('ebitda_x')}"; f["ogain"] = f"={QP('ogain')}"
                f["cogs"] = f"={QP('cogs')}"; f["nonop"] = f"={QP('nonop')}"; f["tax"] = f"={QP('tax')}"
            else:
                cg = I("cpc_g27") if j == 4 else I("cpc_g")
                f["al"] = f"={p}{R['al']}*(1+{I('al_g')})"; f["ctr"] = f"={p}{R['ctr']}*(1+{I('ctr_g')})"
                f["cpc"] = f"={p}{R['cpc']}*(1+{cg})"
                f["u"] = f"={c}{R['al']}*{c}{R['ctr']}*{c}{R['cpc']}"
                f["mkt"] = f"={c}{R['base']}+{c}{R['ero']}+{c}{R['inc']}"
                for k_, g27, g28, g32 in (("gdom", "gd27_g", "gd28", "gd32"), ("gint", "gi27_g", "gi28", "gi32"), ("soc", "so27_g", "so28", "so32"), ("fbs0", "fb27_g", "fb28", "fb32")):
                    f[k_] = f"={p}{R[k_]}*(1+{I(g27)})" if j == 4 else f"={p}{R[k_]}*(1+{path(g28, g32, c, CR2)})"
                f["oth"] = f"={p}{R['oth']}*(1+{I('ot_g')})"
                f["fai"] = f"={c}{R['fbs0']}*{scn(s,'fa')}*{c}${SR_}"
                f["nai"] = f"={scn(s,'nl27')}+({scn(s,'nl32')}-{scn(s,'nl27')})*{c}${CR}"
                f["dinc"] = f"={c}{R['inc']}-$F{R['inc']}"; f["dinf"] = f"={c}{R['inf']}-$F{R['inf']}"; f["dnai"] = f"={c}{R['nai']}-$F{R['nai']}"
                f["capex"] = (f"={I('capex27')}+{I('cont_pct')}*{c}{R['rev']}" if j == 4 else f"={c}{R['rev']}*({I('capex_pct')}+{I('cont_pct')})")
                # 折舊（v0.2）：直線法。FY2026E 既有折舊逐年遞減到 0，之後每年資本支出當量自次年起按年限平均攤提；第一年與舊式相同。
                _k = j - 3
                _sl = f"$F{R['da']}*MAX(0,1-{_k}/{I('life')})" + "".join(f"+{CL[j - _i]}{R['capex']}/{I('life')}*MAX(0,MIN(1,{I('life')}-{_i - 1}))" for _i in range(1, _k + 1))
                f["da"] = f"=IF({I('dep_sl')}=1,{_sl},{p}{R['da']}+({p}{R['capex']}-{p}{R['da']})/{I('life')})"
                f["ebitda"] = (f"={I('m_core')}*({c}{R['rev']}-{c}{R['dinc']}-{c}{R['ero']}-{c}{R['fai']})+{I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}"
                               f"+{I('m_cloud')}*{c}{R['fai']}-{c}{R['dinf']}-{c}{R['nai']}*(1-{I('nai_da')})")
                f["ogain"] = f"={I('og_y')}*{OGB}"
                f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['dinf']}"
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
            f["base"] = f"={c}{R['q']}*{c}{R['u']}"
            f["ero"] = f"=-{c}{R['lam']}*{c}{R['base']}"
            f["inc"] = f"=(1-{c}{R['lam']})*{c}{R['base']}*{c}{R['sh']}*({c}{R['reff']}-1)"
            f["chk_id"] = f"={c}{R['mkt']}-{c}{R['q']}*(1-{c}{R['lam']})*{c}{R['u']}*(1+{c}{R['sh']}*({c}{R['reff']}-1))"
            f["vas"] = f"={c}{R['gdom']}+{c}{R['gint']}+{c}{R['soc']}"
            f["fbs"] = f"={c}{R['fbs0']}+{c}{R['fai']}"
            f["rev"] = f"={c}{R['vas']}+{c}{R['mkt']}+{c}{R['fbs']}+{c}{R['oth']}"
            f["chk_seg"] = seg_chk
            f["chk_sub"] = sub_chk
            f["inf"] = f"={c}{R['q']}*(1-{c}{R['lam']})*{c}{R['sh']}*{I('calls')}*{tokx}*{peff}*{I('fxu')}/1000"
            f["ai_net"] = f"={c}{R['inc']}+{c}{R['ero']}+{c}{R['fai']}-{c}{R['inf']}-{c}{R['nai']}"
            f["rstar"] = f"=IF({c}{R['sh']}*{c}{R['base']}*(1-{c}{R['lam']})=0,0,1+{c}{R['inf']}/({c}{R['sh']}*{c}{R['base']}*(1-{c}{R['lam']})))"
            f["ai_oi"] = f"={I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}+{I('m_cloud')}*{c}{R['fai']}-{c}{R['dinf']}-{c}{R['dnai']}*(1-{I('nai_da')})"
            f["ebit"] = f"={c}{R['ebitda']}-{c}{R['da']}"
            f["oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}*(1-{I('nci_pl')})/{I('sh_val')}"
        if j == 3:
            f["rev"] = f"={QP('rev')}"
            f["vas"] = f"={QP('vas')}"
            f["fbs"] = f"={c}{R['fbs0']}+{c}{R['fai']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.000" if k in ("reff", "rstar", "al") else ("0.00" if k in ("u", "cpc", "eps") else "#,##0.0"))
        if j == 3:
            put(PL, f"{c}{R['ebit']}", f"={QP('ebit_x')}", None, None, "#,##0.0")
            put(PL, f"{c}{R['oi']}", f"={QP('oi')}", None, None, "#,##0.0")
            put(PL, f"{c}{R['ebitda']}", f"={QP('ebitda_x')}", None, None, "#,##0.0")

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
           ("cogs", "營業成本（COGS）", "百萬人民幣", lambda c, j: f"={c}{RB['cogs']}"), ("gp", "毛利", "百萬人民幣", lambda c, j: f"={c}{RB['gp']}"), ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用（淨，含其他收益）", "百萬人民幣", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬人民幣", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "百萬人民幣", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬人民幣", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬人民幣", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（合計）", "百萬人民幣", lambda c, j: f"={c}{RB['ni']}"), ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（應佔淨利 ÷ 評價日股數，人民幣；FY2023A–FY2025A 未列，見 Q 頁每股盈利）", "人民幣", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
             "r_niy": (f"={c}{IX['ni']}/{CL[j-1]}{IX['ni']}-1" if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：IFRS 合併（非 IFRS 調整前）；營業利益含其他收益淨額，與公司揭露一致（預測期其他收益淨額＝類現金與投資帳面 x 近四季比率）。營業費用為殘差（毛利 − 營業利益）。FY2023A 折舊攤銷與資本支出未列（EBITDA 未取得）。FY2026E＝9M26 實績＋Q4 預測；實績年營業外淨額含投資收益，預測年不預測投資收益。淨利為合計（含非控制性權益），EPS＝合計淨利 x（1 − 非控制權益占比 In 頁 nci_pl）÷ 評價日股數（稀釋加權代理值），近於公司每股盈利（應佔盈利 ÷ 加權股數）口徑。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，百萬人民幣）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：AI 恆等式（營銷服務）差額（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_id']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：子線合計 − 分部（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_sub']})" for c in CL[2:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出當量 − 營運資金增加；股票薪酬已計為費用、不加回；虧損年度不認列稅盾）", BOLD)
put(DC, "A2", "金額百萬人民幣。期中折現；FY2026 只計評價日（2026-09-30）之後的 Q4 stub（以 Q 頁 Q4 26E 的 EBIT、折舊與 In 頁 Q4 資本開支、內容與租賃付款直接算）。資本支出當量＝資本開支＋媒體內容付款＋租賃付款（In 頁 cont_pct）。折舊攤銷為直線法：每年資本支出當量自次年起按折舊年限平均攤提，FY2026 既有折舊逐年遞減（PL 頁；v0.2）。EBIT 不含其他收益淨額、投資收益與權益法損益，投資已在股權橋。NOPAT＝EBIT − MAX(0, EBIT) x 稅率，另扣租賃稅後利息（v0.2）。收支關卡取全年 FCFF。", None)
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
LINT = f"{I('lease')}*{I('lease_r')}*(1-{I('lease_in')})*(1-{I('tax')})"   # IFRS 16 租賃稅後利息（年）；使用權資產折舊已在 EBIT。租賃改列債務時不再扣
row = 9
for s in "ABC":
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR)
    row += 1
    rows = {}
    for k, lab in (("oi", "營業利益（EBIT；不含其他收益淨額、投資收益與權益法損益）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) × 稅率 − 租賃稅後利息（虧損年度不認列稅盾）"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出當量（資本開支＋內容與租賃付款）"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 Q4 stub FCFF（Q4 26E EBIT 稅後 ＋ 折舊 − Q4 資本開支 − Q4 內容與租賃付款）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算有息債務利息 x 稅前負債成本 x (1 − 稅率)；未計類現金利息收入，故偏保守）"),
                   ("div", "股利（每股股利 ÷ 港元兌人民幣 x 流通股數）"), ("gap", "收支差：FCFF − 稅後利息 − 股利"), ("da33", "永續年折舊攤銷（穩態：FY2033 資本支出當量 x 穩態折舊比 (1−(1+g)^−n)÷(g x n)；不含 FY2027 資本開支高峰的折舊）")):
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
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}-MAX(0,{c}{rows['oi']})*{I('tax')}-{LINT}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['da']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == 3:
            put(DC, f"{c}{rows['stub']}", f"=Q!O{QROW['ebit_x']}-MAX(0,Q!O{QROW['ebit_x']})*{I('tax')}-{LINT}*{c}$5+Q!O{QROW['da']}-{I('capex_q4')}-{I('cont_pct')}*Q!O{QROW['rev']}", None, None, "#,##0.0")
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['stub']}*{c}$7", None, None, "#,##0.0")
        else:
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}/{I('fxh')}*(1+{I('dps_g')})^{j-3}*{I('sh_out')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    # 永續年折舊（v0.2）：FY2032 折舊仍含 FY2027 一次性高峰，直接乘 (1+g) 進永續價值等於把高峰折舊永久化。
    # 改用穩態折舊：資本支出當量每年成長 g、直線 n 年攤提時，折舊 ÷ 當年資本支出＝(1−(1+g)^−n)÷(g×n)。
    # 不用攤提表往後一年（FY2033）：年限超過 5 年時該年仍含高峰，會變成「年限越長、目標價越低」的算法假象。
    put(DC, f"{CL[9]}{rows['da33']}", f"=PL!{CL[9]}{R['capex']}*(1+{I('g_tv')})*IF({I('g_tv')}=0,1,(1-(1+{I('g_tv')})^(-{I('life')}))/({I('g_tv')}*{I('life')}))", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

# =====================================================================================
# CF 頁：收支關卡
# =====================================================================================
CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2026–FY2030 五年 FCFF − 稅後利息 − 股利 合計；三情境並排，B 為基準", BOLD)
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub）；股利＝每股股利（港元）÷ 港元兌人民幣 x 流通股數；回購（FY2025 約 80 十億港元）屬可裁量，不計入。稅後淨利息只算有息債務利息，未計類現金（約 5,257 億人民幣）的利息收入，收支關卡因此偏保守；未納入的理由是股權橋已把類現金當作可分配資產，若加回會重複計價。")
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
rr += 2
CFR["alt"] = rr
put(CF, f"A{rr}", "對照 A／B／C：只計評價日之後（FY2026 取第四季）並加計類現金的稅後收益（類現金 x In 頁 og_y；不滾動；不作判定）")
for s, c in zip("ABC", "BCD"):
    _r = DR[s]; _g = lambda k: f"SUM(DCF!{CL[4]}{_r[k]}:{CL[7]}{_r[k]})"
    put(CF, f"{c}{rr}", f"=DCF!{CL[3]}{_r['stub']}+{_g('fcff')}-DCF!{CL[4]}{_r['int']}*(4+DCF!{CL[3]}5)-{_g('div')}+{I('cash_like')}*{I('og_y')}*(1-{I('tax')})*(4+DCF!{CL[3]}5)", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70

# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；港元）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點；人民幣估值以 In 頁港元兌人民幣轉為港元。股權橋＝EV＋類現金＋上市投資（公允價值 x 係數）＋非上市投資（帳面 x 係數）＋算力預付款（x 抵用係數）− 有息債務 − 非控制性權益（租賃依旗標）。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），不扣非控制性權益、除以已發行股數（市值口徑；v0.2）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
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
               ("kdat", "稅後負債成本（有息債務）"), ("emkt", "股權市值（百萬人民幣，現價 ÷ 港元兌人民幣 x 評價日股數）"), ("dmkt", "有息債務（借款＋應付票據，百萬人民幣）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g) ＋ 稅後折舊調整）（折舊改用穩態折舊；持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋類現金（現金、定存、其他流動性投資；2026-09-30）"),
               ("fvnc", "＋上市投資（公允價值 x 估值係數）"), ("fvu", "＋非上市投資（帳面 x 估值係數）"), ("kl", "＋算力預付款（2Q26–3Q26 推得 x 抵用係數）"), ("debt", "− 有息債務（借款＋應付票據）"),
               ("lease", "− 租賃負債（僅旗標 lease_in＝1 時）"), ("nci", "− 非控制權益"), ("eqv", "股權價值"), ("shr", "每股價值（人民幣，評價日）"), ("shv", "每股價值（港元，評價日）"), ("shvf", "加權用每股價值（港元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（港元；類現金、投資、預付款 − 債務 − 租賃 − 非控制權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（港元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2032）EBIT 為正且情境企業價值排序 A≥B≥C")):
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
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬人民幣）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬人民幣；市值口徑，不扣非控制權益）"), ("ps_ps", "主腿每股價值（港元，目標時點）＝Comparable 主腿")):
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
for k, lab in (("own_ps", "本公司現行 P/S（股權市值 ÷ 近四季營收）"), ("own_ratio", "本公司現行倍數 ÷ 同業中位數"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("own_pe", "本公司現行本益比（現價 ÷ 情境 B FY2027E EPS）"),
               ("rm_geo", "歷史相對倍數基準 相對倍數（PS 與 PSG 兩讀數幾何平均；Derived，歷史相對倍數資料庫）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x 成長比）"),
               ("rm_g", "　成長比（本公司 ÷ 同業中位，兩邊都是 2027 年營收年增；同業逐家見 In 頁）"), ("rm_cg", "　本公司 2027 年營收年增（情境 B，與 DCF 相同）"), ("rm_pg", "　同業中位 2027 年營收年增（七家）"), ("rm_div", "　兩讀數差異（相對）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，港元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（DCF 含非營運淨資產，P/S 主腿不加淨現金與投資；每股）"),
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
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（EBITDA 層，相對 FY2026）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收層，營銷增量 + 侵蝕 + AI 雲端增量 − 推論成本 − 新 AI 產品虧損）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E EBITDA 層：情境 A − 情境 C（百萬人民幣）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "新 AI 產品經營虧損 FY2032E：A／B／C（百萬人民幣；正＝虧損）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "AI 雲端增量營收 FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_ref"] = r; put(V, f"A{r}", "新 AI 產品推論成本參照（WorkBuddy 每日 token x 365 x Tokenomics 單價 x 匯率，年化；B＝參照值、C＝FY2026E 新 AI 產品虧損、D＝比值）"); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期（取值日 '+RF['date']+'）","未逾期（取值日 '+RF['date']+'，現金流人民幣用 CN）")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}", None, None, "#,##0")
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
NONOP_KEYS = ("ncash", "fvnc", "fvu", "kl", "debt", "lease", "nci")
for s in "ABC":
    c = SCOL[s]; D_ = DR[s]; R = PR[s]
    nsum = "+".join(f"{c}{VR[k]}" for k in NONOP_KEYS)
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=MAX(0,DCF!{CL[9]}{D_['nopat']}*(1+$B${VR['g']})+{I('dep_sl')}*(DCF!{CL[9]}{D_['da']}*(1+$B${VR['g']})-DCF!{CL[9]}{D_['da33']})*(1-{I('tax')}))", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f'=IF({c}{VR["ev"]}<=0,"N/M",{c}{VR["pvtv"]}/{c}{VR["ev"]})', None, None, "0.0%")
    put(V, f"{c}{VR['evf']}", f"=IF({I('ev_floor')}=1,MAX(0,{c}{VR['ev']}),{c}{VR['ev']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ncash']}", f"={I('cash_like')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvnc']}", f"={I('inv_l')}*{I('hc_l')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvu']}", f"={I('inv_u')}*{I('hc_u')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl']}", f"={I('prepay')}*{I('pp_k')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['lease']}", f"=-{I('lease')}*{I('lease_in')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci_v')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{nsum}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shr']}", f"={c}{VR['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['shr']}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{nsum})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({nsum})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}-{I('comp_nci')}*{I('nci_v')}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_out')}*{I('fxh')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['nai']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[9]}{R['fai']}", None, None, "#,##0.0")
_ebt = [f"PL!{CL[9]}{PR[s]['ebit']}" for s in "ABC"]
put(V, f"B{VR['tvck']}", f'=IF(AND({_ebt[0]}>0,{_ebt[1]}>0,{_ebt[2]}>0,B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")')
put(V, f"B{VR['ai_ref']}", f"={I('wb_tok')}*365*{peff}*{I('fxu')}/1E12", None, None, "#,##0")
put(V, f"C{VR['ai_ref']}", f"=PL!{CL[3]}{PR['B']['nai']}", None, None, "#,##0")
put(V, f"D{VR['ai_ref']}", f"=B{VR['ai_ref']}/C{VR['ai_ref']}", None, None, "0.00")
put(V, f"B{VR['own_ps']}", f"={I('px')}/{I('fxh')}*{I('sh_out')}/Q!N{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/(PL!{CL[4]}{PR['B']['eps']}*{I('fxh')}))", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", f"={I('rel_adj')}", "0.000"), ("rm_ps", f"={I('rm_psi')}", "0.000"), ("rm_psg", f"={I('rm_psgm')}*B{VR['rm_g']}", "0.000"), ("rm_g", f"={I('gn_co')}/{I('gn_peer')}", "0.000"),
                   ("rm_cg", f"={I('gn_co')}", "0.0%"), ("rm_pg", f"={I('gn_peer')}", "0.0%"), ("rm_div", f"=ABS(B{VR['rm_psg']}/B{VR['rm_ps']}-1)", "0.0%")):
    put(V, f"B{VR[k_]}", v_, None, None, f_)
assert PR["B"]["rev"] == 81 and CL[4] == "G"      # In!gn_co 引用 PL!G81／F81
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權；人民幣估值以港元兌人民幣換算", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 − 非控制權益 ÷ 評價日股數；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"{PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "長橋週報 2026-12-12：45 家機構共識（財報後）；StockAnalysis 2026-11-20 為 42 位分析師平均 608.71；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利；稅後利息只算有息債務利息，未計類現金利息收入）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（財報後，對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（百萬人民幣，FY2026–FY2030）", "gate_chk": "入不敷出判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一 EBIT 利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 EBIT 利益率（不含其他收益）為線性（EBIT 為正時），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 利益率線性變動。現價隱含 EV＝現價市值扣類現金、投資（含係數）與預付款，加有息債務與非控制權益。另列 Comparable 的隱含倍數與現價的對照。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（港元）"), ("eqt", "現價隱含股權價值（百萬人民幣）"), ("evr", "現價隱含企業價值 EV（扣類現金、投資與預付款，加有息債務、非控制權益；租賃依旗標）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率（不含其他收益）"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬人民幣）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('cash_like')}-{I('inv_l')}*{I('hc_l')}-{I('inv_u')}*{I('hc_u')}-{I('prepay')}*{I('pp_k')}+{I('debt0')}+{I('lease')}*{I('lease_in')}+{I('nci_v')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RBd['rev']}*(1-{I('tax')})-{LINT}+DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"((({m})*PL!{CL[9]}{RBd['rev']}*(1-{I('tax')})-{LINT})*(1+Val!$B${VR['g']})+{I('dep_sl')}*(DCF!{CL[9]}{DB['da']}*(1+Val!$B${VR['g']})-DCF!{CL[9]}{DB['da33']})*(1-{I('tax')}))*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['ebit']}/PL!{c}{RBd['rev']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"=B{RVR['eqt']}/Val!C{VR['ttm_t']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬人民幣，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "公司指引：只有定性（3Q26 電話會議：現金資本開支處於高峰、2026 年餘下時間至 2027 年在此水準上下、之後下降；無營收或利潤數值指引）。財報後共識：FY2026 營收 818.3 十億、EPS 28.33 人民幣（StockAnalysis 2026-11-20，口徑未說明）、目標價 566.13 港元（長橋 2026-12-12）；FY2027 共識未取得（付費頁，未找到）。本頁以模型自身的 Q4 年增與 3Q26 年增對照，檢驗「持平於最新季」的假設。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識（財報後）", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, cons, note, fm in (("rev26", "合併營收", f"=PL!{CL[3]}{RBd['rev']}", f"={I('cons_rev26')}", "共識：StockAnalysis 平均（低 811.5、高 825.4 十億）", "#,##0.0"),
                                    ("oi26", "營業利益（含其他收益淨額）", f"=PL!{CL[3]}{RBd['oi']}", None, "共識：未找到（IFRS 營業利益）", "#,##0.0"),
                                    ("eps26", "EPS（人民幣）", f"=PL!{CL[3]}{RBd['eps']}", f"={I('cons_eps26')}", "共識口徑未說明（可能為非 IFRS 每股盈利）；模型為應佔淨利 ÷ 評價日股數（IFRS），口徑不同", "0.00"),
                                    ("rev27", "合併營收", f"=PL!{CL[4]}{RBd['rev']}", None, "共識：未找到；模型為 3Q26 年增衰減", "#,##0.0"),
                                    ("oi27", "營業利益（含其他收益淨額）", f"=PL!{CL[4]}{RBd['oi']}", None, "共識：未找到", "#,##0.0"), ("eps27", "EPS（人民幣）", f"=PL!{CL[4]}{RBd['eps']}", None, "共識：未找到", "0.00"),
                                    ("cx26", "資本支出當量（資本開支＋內容與租賃付款）", f"=PL!{CL[3]}{RBd['capex']}", None, "共識：未找到；9M26 資本開支實績 166.2 十億", "#,##0"),
                                    ("cx27", "資本支出當量", f"=PL!{CL[4]}{RBd['capex']}", None, "共識：未找到", "#,##0")):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E" if k.endswith("26") else "FY2027E")
    put(RC, f"C{r}", mod, None, None, fm)
    if cons:
        put(RC, f"D{r}", cons, None, None, fm); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    else:
        put(RC, f"D{r}", "未找到"); put(RC, f"E{r}", "—")
    put(RC, f"F{r}", note)
    r += 1
r += 1
RCR["gd"] = r
put(RC, f"A{r}", "公司指引：只有定性，無數值（3Q26：資本開支高峰持續至 2027 年後下降；Interested-party，只作對照）", BOLD)
r += 2
RCR["q4"] = r
put(RC, f"A{r}", "Q4 26E 年增（模型）vs 3Q26 年增（實績）：增值服務、營銷服務、金融科技及企業服務", BOLD); r += 1
for k_, lab in (("vas", "增值服務"), ("mkt", "營銷服務"), ("fbs", "金融科技及企業服務"), ("rev", "合併營收")):
    put(RC, f"A{r}", lab); put(RC, f"C{r}", f"=Q!O{QROW[k_]}/Q!H{QROW[k_]}-1", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!K{QROW[k_]}/Q!G{QROW[k_]}-1", None, None, "0.0%"); put(RC, f"F{r}", "C＝模型 Q4 26E 年增；D＝3Q26 實績年增（Q 頁）")
    r += 1
r += 1
RCR["h1"] = r
put(RC, f"A{r}", "9M26 實績占模型 FY2026E", BOLD); r += 1
RCR["h1v"] = r
put(RC, f"A{r}", "9M26 營收實績（百萬人民幣）"); put(RC, f"C{r}", f"=Q!M{QROW['rev']}", None, None, "#,##0.0"); put(RC, f"F{r}", "Q 頁（Verified）")
r += 1
put(RC, f"A{r}", "9M26 占模型 FY2026E 營收比例"); put(RC, f"C{r}", f"=C{RCR['h1v']}/C{RCR['rev26']}", None, None, "0.0%"); put(RC, f"F{r}", "9M 占比約 74% 至 76% 為合理；過高代表 Q4 預測偏低")
r += 2
RCR["tpc"] = r
put(RC, f"A{r}", "目標價對照（Interested-party，賣方預估）", BOLD); r += 1
put(RC, f"A{r}", "共識平均目標價（財報後，長橋 2026-12-12，港元）"); put(RC, f"D{r}", sg("cons_tp")[1], BLUE, None, "0.00"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "長橋週報（網址見 facts_tencent.csv）；45 家機構")
r += 2
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_tencent.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
put(RC, f"A{r}", "反解值（整本重算，割線法）"); put(RC, f"C{r}", SOL["x"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"E{r}", "=IF(D{0}=\"\",\"\",C{0}/D{0}-1)".format(r), None, None, "0.0%"); put(RC, f"F{r}", "C＝反解值、D＝基準、E＝相對基準")
r += 1
RCR["solve_chk"] = r
put(RC, f"A{r}", "反解後加權目標價（核對：應等於現價）"); put(RC, f"C{r}", SOL["tp"] if SOL else None, None, None, "0.00"); put(RC, f"D{r}", f"=Val!B{VR['px']}", None, None, "0.00"); put(RC, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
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
# ---- Val 頁 DCF↔Comparable 落差分解（G12 第 3 條；全部公式，須在 Recon 的 SB 列號定案後寫入）----
_ttm = f"C{VR['ttm_t']}"
_fx = I('fxh'); _sh = I('sh_val'); _sb = I('sh_out')   # P/S 主腿除以已發行（基本）股數，DCF 除以評價日股數
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-{I('comp_nci')}*{I('nci_v')}/{_sb}*{_fx}-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{_sb}*{_fx}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{_sb}*{_fx}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=(C{VR['dcf12']}/{_fx})*{_sh}/{_ttm}", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝− 情境 B 非營運資產每股（DCF 含、P/S 主腿不加；P/S 主腿 v0.2 起不扣非控制權益）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點並扣股利"}[_k])
put(RC, f"A{r}", "未找到：FY2027 共識（付費頁；只找到單一券商，華興證券 2026-11-24 營收 897.0 十億人民幣、非 IFRS 每股盈餘 24.32，2028 年 985.0、27.01，研究報告 H3_AP202611241831997046_1，Interested-party，只作對照）、新 AI 產品營收與成本結構、雲端服務營收金額、折舊年限、精確已發行股數與股份獎勵明細、借款與票據面額、第二個股價來源、官方中國 10 年期國債收盤值（見研究包第 9 節）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。聯動與組合案（G2 第 2 條）：單一成本側的高價案是上界，價格與成本聯動案、模型組合案另列。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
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
SENS_DEF.append(("rel_adj,ps_only", "高", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
_psgov = f'={I("rm_psgm")}*{I("gn_co")}/{I("gn_peer")}'
SENS_DEF.append(("rel_adj,psg_only", "低", {"rel_adj": _psgov}, "相對倍數只用 PSG 讀數（未來四季成長比）", "rel_adj＝前瞻 PSG 讀數"))
SENS_DEF.append(("rel_adj,one", "低", {"rel_adj": 1.0}, "相對倍數＝1.00（G16 第 3 節第 5 條診斷案）", "rel_adj＝1.000"))
SENS_DEF.append(("rel_adj,ttm", "高", {"rel_adj": RMG["geo_base"]}, "成長比兩邊改用過去四季（原做法）", f"rel_adj＝{RMG['geo_base']:.3f}"))
SENS_DEF.append(("gn_peer,no_gta", "高", {"gn_peer": f'=MEDIAN({I("gn_goog")},{I("gn_meta")},{I("gn_naver")},{I("gn_kakao")},{I("gn_nexon")},{I("gn_bidu")},{I("gn_ttwo")})'}, "同業成長中位納入 Take-Two（含 GTA VI 一次性跳升）", "七家中位"))
SENS_DEF.append(("gn_peer,all9", "高", {"gn_peer": f'=MEDIAN(E{INR["gn_goog"]}:E{INR["gn_ks"]})'}, "同業成長中位納入微博與快手（九家全算）", "九家中位"))
SENS_DEF.append(("m_core,9m", "高", {"m_core": M_9M, "m_q4": M_9M}, "核心 EBITDA 利益率（含第四季）改用 2026 年前三季", f"m_core＝m_q4＝{M_9M:.3f}"))
SENS_DEF.append(("g27,hold", "低", {"cpc_g27": HG["mkt"], "gd27_g": HG["gdom"], "gi27_g": HG["gint"], "so27_g": HG["soc"], "fb27_g": HG["fbs"]}, "FY2027 五條業務線都維持 3Q26 水準（v0.1 做法，幾乎零成長）", "五條年增＝3Q26 水準反推"))
SENS_DEF.append(("hc_u,zero", "低", {"hc_u": 0.0}, "非上市投資估值係數＝0（DCF 規格第 3a 節：非上市投資設 0 案）", "hc_u＝0"))
SENS_DEF.append(("ptok_idx,r_link", "高", {"ptok_idx": 3, "r_link": 0.08}, "價格與成本聯動：token 單價取市場價級距，同時 R 上調 0.08（高價模型換得較高變現）", "ptok_idx＝3；r_link＝0.08"))
SENS_DEF.append(("route", "高", {"route": 0.5}, "模型組合：50% 呼叫路由到低價模型（品質代價 R 下修依 In 頁基準）", "route＝0.5"))
SENS_DEF.append(("route,route_pen", "高", {"route": 0.5, "route_pen": 0.20}, "模型組合：50% 路由到低價模型，品質代價加重（R 全數下修 0.20）", "route＝0.5；route_pen＝0.20"))
SENS_DEF.append(("route,route_pen", "低", {"route": 0.5, "route_pen": 0.05}, "模型組合：50% 路由到低價模型，品質代價輕微（R 全數下修 0.05）", "route＝0.5；route_pen＝0.05"))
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
    put(SE, f"G{r}", "重算值（sens_tencent.py）" if cs else "未重算")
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
_fpk = [(i_, k) for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR and k not in ("px", "fxh", "fxu", "rf", "wb_tok")]
terms = [f"{(i_ % 7) + 1}*In!E{INR[k]}" for i_, k in _fpk]
put(SE, f"D{r}", "=" + "+".join(terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_tencent.py；現價、匯率與 rf 不入指紋，每週換價不觸發 STALE）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
_nd = dict(num_inputs)
fp_val = sum(((i_ % 7) + 1) * _nd[k][4] for i_, k in _fpk)
BUILD_ID = "tencent-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）"); put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。", None)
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
_so = (SENS or {}).get("cases", {}).get("rel_adj,ps_only|高")


def _tier(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


if _so:
    _upo = _so["tp"] / sg("px")[1] - 1
    PSO_TXT = f"只用 PS 讀數時（Sens ps_only 案，rel_adj＝{RMG['sens']['ps_only']:.3f}）：加權目標價 {_so['tp']:.2f} 港元、上檔空間 {_upo:+.1%}、評等 {_tier(_upo)}、DCF 目標價 {_so['dcf']:.2f} 港元（DCF 不受相對倍數影響）、投資建議 {_so['rec']}"
else:
    PSO_TXT = "只用 PS 讀數的加權目標價待 SENS=1 重跑"
# ---- 兩讀數評等跨級判準（先寫判準再看結果；同快手樣板 G14 第 7 節）----
DIR_UNDET = False
DIR_TXT = "（基準與只用 PS 讀數的評等比較待 SENS=1 重跑）"
DIR_COND = ""
if _so and SENS:
    _px = sg("px")[1]
    _tb, _tp_ = SENS["base_tp"], _so["tp"]
    _ub, _up_ = _tb / _px - 1, _tp_ / _px - 1
    _rb, _rp = SENS["base_rel"], RMG["sens"]["ps_only"]
    DIR_UNDET = _tier(_ub) != _tier(_up_)
    DIR_TXT = (f"基準（PS 與 PSG 幾何平均，相對倍數 {_rb:.3f}）加權目標價 {_tb:.2f} 港元、上檔空間 {_ub:+.1%}、評等 {_tier(_ub)}；只用 PS 讀數（相對倍數 {_rp:.3f}）加權目標價 {_tp_:.2f} 港元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}、投資建議 {_so['rec']}。")
    if DIR_UNDET:
        _slope = (_tp_ - _tb) / (_rp - _rb)
        def _rel_at(u): return _rb + (_px * (1 + u) - _tb) / _slope
        def _gr_at(u): return (_rel_at(u) / _rp) ** 2
        _pg, _cg = SENS["base_pg"], SENS["base_cg"]
        _nb = 0.25 if _ub < 0.25 else 0.5
        DIR_COND = (f"成立條件：兩讀數的差來自成長比 {_cg / _pg:.3f}（本公司 2027 年營收年增 {_cg:.1%} ÷ 同業中位 {_pg:.1%}）。"
                    f"成長比升到 {_gr_at(_nb):.2f}（以同業中位 {_pg:.1%} 計，本公司年增約 {_gr_at(_nb) * _pg:.1%}）時基準評等跨過 {_nb:+.0%} 界線。"
                    f"只用 PS 讀數成立須歷史相對 P/S 中位（{_rp:.3f}，{RMG['valid_points']['ps']} 季）不因成長落差折價。重判觸發點：4Q26 業績公布（約 2027-03）後本公司與同業中位未來四季營收年增的新值。")
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + DIR_TXT + DIR_COND + " 判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
put(RD, "A1", FX("騰訊控股（0700）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), f"（本版未預設投資觀點；Tokenomics 快照 {TKV}）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列與成立條件見 A51）。" if DIR_UNDET else "") + f"v{VER}（{BUILDDATE.isoformat()}）改十處：(1) FY2027 五條業務線由零成長改為 3Q26 年增衰減；(2) 核心 EBITDA 利益率改用 3Q26 單季 43.5%；(3) FY2027 資本開支改用應計口徑 325.7 十億；(4) 稅率分母扣除投資收益與權益法損益；(5) 同業比較不再扣非控制權益；(6) 同業比較每股除以已發行股數；(7) 折舊改直線法，永續價值用穩態折舊（資本支出每年成長 g、直線攤提），不把 FY2027 資本開支高峰的折舊外推到永久；(8) NOPAT 扣租賃利息；(9) 歷史相對倍數補上 Naver、Kakao 2026-09-30 一季，成長比改用同一組同業（原本漏掉兩家）；(10) 成長比兩邊改為未來四季，本公司與 DCF 用同一個 2027 年營收年增，同業九家逐家列在 In 頁。逐項影響見 README.md。v0.1 要點（首版，2026-12-15）：樣板＝快手（港股、人民幣 IFRS、曆年制、原型 A），依 G16 規則與 DCF 標準規格 v1.1.4（虧損年度不認列稅盾、終值自洽檢查列、第 3a 節淨現金橋與股數規則）。"
              f"市場輸入建置時讀資料檔：現價與匯率 {PXD} 收盤（Yahoo Finance 日線）、中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}，Trading Economics 非官方收盤）、同業中位 P/S 取 {PXD} 現價口徑（{len(PSP['peers'])} 家，逾期 {PSP['n_stale']} 家）、歷史相對倍數方法 v2（過去四季口徑 {RMG['geo_base']:.3f}；採用值見 A41）。"
              "命題與結構：營銷服務為原型 A（按廣告計價）的單位經濟：用戶月、廣告負載、點擊率、每次點擊價格；營收分部＝公司報告分部：增值服務（本土遊戲、國際遊戲、社交網絡）、營銷服務、金融科技及企業服務、其他（segments.json）。四個 AI 模組：(1) 營銷 AI 增量（s、R、λ）；(2) 金融科技及企業服務中的 AI 雲端增量；(3) 新 AI 產品經營虧損（三情境；推論成本參照讀 Tokenomics IF_ 名稱）；(4) 資本開支與折舊爬升。"
              "DCF（標準 FCFF）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%，三情境只在 AI 驅動分化。貨幣：模型以人民幣計算，目標價以 In 頁港元兌人民幣轉為港元。")
put(RD, "A3", FX("命題：騰訊的廣告與遊戲仍在成長，但 AI 投資讓獲利先降後升。3Q26 營收年增 7.5%，其中營銷服務年增 18.8%、本土遊戲年增 11.2%；同一季資本開支 81.4 十億人民幣，新 AI 產品虧損擴大到 15.2 十億（推得），核心 EBITDA 利益率由前三季的 44.9% 降到單季 ", T0(I("m_core"), "0.0%"), "。",
                 "模型假設 FY2027 營收年增 ", T0(f"PL!{CL[4]}{PR['B']['rev']}/PL!{CL[3]}{PR['B']['rev']}-1", "0.0%"), "（3Q26 年增衰減，Assumed）、資本開支維持第三季水準，折舊由 FY2026E ", T0(f"PL!{CL[3]}{PR['B']['da']}/1000", "0"), " 升到 FY2028E ", T0(f"PL!{CL[5]}{PR['B']['da']}/1000", "0"), " 十億人民幣，EPS 由 ", T0(f"PL!{CL[3]}{PR['B']['eps']}", "0.0"), " 降到 ", T0(f"PL!{CL[5]}{PR['B']['eps']}", "0.0"), " 人民幣後才回升。",
                 "市場的看法：現價隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 平均 ", T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；市場把 AI 支出看成會長期壓低利益率，我們認為資本開支在 2028 年後會依公司說法下降（Interested-party）。",
                 "但同業比較給的方向相反：同業中位 P/S 只有 ", T0(Vv("ps_med"), "0.00"), " 倍，騰訊現行 ", T0(Vv("own_ps"), "0.00"), " 倍。兩法合併後目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔 ", T0(Vv("up"), "+0.0%;-0.0%"), "，投資建議為", e(Vv("rec")), "；這個評等來自兩個相反結果的平均，信心低。"))
put(RD, "A4", FX("核心問題：FY2032E 的 AI 淨效果（營收層）三情境為 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), " 百萬人民幣（A／B／C），其中新 AI 產品經營虧損 ",
                 T0(Vv("kl_B"), "#,##0"), "／", T0(Vv("kl_B", "C"), "#,##0"), "／", T0(Vv("kl_B", "D"), "#,##0"), "、AI 雲端增量營收 ",
                 T0(Vv("kn_B"), "#,##0"), "／", T0(Vv("kn_B", "C"), "#,##0"), "／", T0(Vv("kn_B", "D"), "#,##0"), "；廣告端損益平衡 R* 基準 ", T0(f"PL!{CL[9]}{PR['B']['rstar']}", "0.000"), "。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 港元（",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤，單一來源）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（港元）；市場共識目標價 ", T0(Vv("cons"), "0.00"), " 港元（Interested-party，對照）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬人民幣，隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；WACC ", T0(Vv("wacc"), "0.00%"), "（CN 無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"), "），永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三：FY2032E 廣告端推論成本情境 B ", T0(f"PL!{CL[9]}{PR['B']['inf']}", "#,##0"), " 百萬人民幣，占營銷服務 ", T0(f"PL!{CL[9]}{PR['B']['inf']}/PL!{CL[9]}{PR['B']['mkt']}", "0.00%"),
                 "；新 AI 產品推論成本參照（WorkBuddy 每日逾 100 兆 token x Tokenomics 單價）年化約 ", T0(Vv("ai_ref"), "#,##0"), " 百萬人民幣，為 FY2026E 新 AI 產品虧損的 ", T0(Vv("ai_ref", "D"), "0.00"), " 倍（類比，只作量級對照）。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 港元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "（G12 第 3 條，合計核對 ", T0(Vv("gp_chk"), "0.000"), "）。"))
put(RD, "A10", FX("觀察五：FY2026E 營收 ", T0(f"Recon!C{RCR['rev26']}", "#,##0"), " 百萬人民幣，對共識 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "；9M26 實績占 ", T0(f"Recon!C{RCR['h1v'] + 1}", "0.0%"), "；模型 Q4 年增（營銷 ", T0(f"Recon!C{RCR['q4']+2}", "0.0%"), "、增值服務 ", T0(f"Recon!C{RCR['q4']+1}", "0.0%"),
                  "）設為持平於 3Q26 年增；FY2027E 營收年增 ", T0(f"PL!{CL[4]}{PR['B']['rev']}/PL!{CL[3]}{PR['B']['rev']}-1", "+0.0%;-0.0%"), "（3Q26 年增衰減，Assumed）。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）；DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"), " 港元，兩法差距大，見落差分解。"
                  + (f"基準讀數 {_tb:.2f} 港元（{_ub:+.1%}，{_tier(_ub)}）與只用 P/S 讀數 {_tp_:.2f} 港元（{_up_:+.1%}，{_tier(_up_)}）評等落在不同級距。" if DIR_UNDET else "") + "AI 驅動、資本開支路徑與永續成長率為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，港元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "（加回版 DCF − 標準 DCF）＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含非營運淨資產每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "：類現金、上市與非上市投資、預付款扣債務與非控制權益；P/S 主腿不加）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"),
                  "）；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍。"))
put(RD, "A13", "情境分化依據：A／B／C 只在 AI 驅動分化——FY2032 AI 帶動營銷營收占比（A 70%／B 60%／C 60%）、其每用戶月營收相對值 R（1.10／1.03／0.92）、被分流用戶月占比（0%／2%／6%）、AI 雲端增量占金融科技及企業服務（6%／3%／0%）、新 AI 產品經營虧損 FY2027（45／55／70 十億）與 FY2032（−20〔獲利〕／15／60 十億）。"
              "依據：公司只揭露營銷服務成長來自 AI 廣告定向與轉化、雲端服務收入 3Q26 年增 35%、新 AI 產品的『不含新 AI 產品』非 IFRS 經營盈利（虧損 1Q26 至 3Q26 為 8.8、10.5、15.2 十億，推得）、WorkBuddy 每日逾 100 兆 token（均為 Interested-party，無對照組、無成本結構）；分化幅度為判斷，不是觀測值。遊戲、社交網絡、金融科技及企業服務（不含 AI 增量）的成長三情境相同。權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格與樣板的偏離：(1) 營收分部採公司報告分部（增值服務、營銷服務、金融科技及企業服務、其他），增值服務下以本土遊戲、國際遊戲、社交網絡（殘差）三子線推導，金融科技及企業服務下分不含 AI 增量與 AI 雲端增量兩子線；(2) 其他收益淨額不含在 EBITDA 與 DCF 現金流，另以類現金與投資帳面比率預測，投資收益與權益法損益只進損益與 EPS、不進 FCFF（投資已在股權橋）；"
              "(3) 比率參數（核心 EBITDA 利益率、營業成本率、稅率）基準取最近實績（利益率為 3Q26 單季），收斂與回升只放敏感度（G2 第 3 條；G3 第 1 條：非 IFRS 經營利益率 FY2023 至 FY2025 上升，但 2026 年起新 AI 產品虧損擴大，無穩定趨勢可延伸）；(4) FY2027 子線營收由 3Q26 年增衰減設定（廣告 11%、本土遊戲 6%、國際遊戲 0%、社交 −1%、金融科技及企業服務 7%，Assumed），不用快手樣板的『3Q26 水準持平』，因為騰訊最近一季仍有 7.5% 年增；"
              "(5) 資本支出當量含媒體內容與租賃付款（公司自由現金流定義），故租賃負債不另列債務，NOPAT 另扣租賃稅後利息 lease_r（租賃付款若已含利息會小幅重複，低案取 0）（lease_in 旗標列敏感度；DCF 規格第 3a 節『租賃全額計入』與本口徑的重複計價屬規格未決事項）；(6) 算力預付款 137.4 十億（Derived）是已付現金，交付後才進應計資本開支並在 FCFF 再扣一次，故以抵用係數加回股權橋（係數 0＝部分取消或減值）；資本開支全用應計口徑（公司 EBITDA 表），不是 DCF 規格第 1 節的現金口徑，理由同上；(7) 借款與應付票據為帳面值（面額未查）；(8) 股價與港元兌人民幣皆為單一來源。")
put(RD, "A15", "路線歸屬（規則 19）：19(b) 要求有 Wattonomics 算力需求列的公司歸到算力路線；Wattonomics 只列『中國合計』，未把騰訊單列，故依 19(a) 放在 AI軟體應用（software_ai），以應用端命題建模；騰訊資本開支在本模型為 AI 模組四（資本開支與折舊爬升），只作現金流項，不推算 GPU 或電力。不適用：三層協調（Coord 頁、C0、兩個讀數）——非 Siliconomics 覆蓋；Tokenomics 自用 AI 讀法 2 不適用（推論成本只讀全成本與市場價級距，標類比）；新次產業樣板節（G11 第 10 條）不適用。")
put(RD, "A16", "已知限制：新 AI 產品的營收、成本結構與折舊占比、雲端服務營收金額、AI 帶動營銷營收占比、廣告系統的大模型呼叫量、FY2023–FY2024 增值服務子分部、折舊年限、精確已發行股數與股份獎勵明細、借款與票據面額、受限現金均未找到；FY2027 只找到單一券商預測（華興證券 2026-11-24：營收 897.0 十億人民幣、非 IFRS 每股盈餘 24.32；見 research_tencent.md 第 9 節）；財報原文因網路設定無法讀公司網站，改讀 PR Newswire 新聞稿的逐字轉載頁；新 AI 產品虧損由兩個非 IFRS 數相減推得，其中一個以十億元一位小數揭露（±50 百萬）。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家（Val 同業表逐家標示）。逾期值仍列入，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "用戶月、廣告負載、點擊率、每次點擊價格、AI 帶動占比、R、分流", "營銷服務（基礎＋侵蝕＋增量）", "分流↑→營收↓；R 高於 1 且占比↑→營收↑"),
       ("In→PL", "AI 帶動占比、呼叫數、token 數、單價級距（Tokenomics）、匯率、路由比例", "廣告端推論成本", "用量或單價↑→成本↑，計入營業成本"),
       ("In→PL", "新 AI 產品 Q4 虧損、FY2027／FY2032 虧損（情境）、折舊占比", "新 AI 產品經營虧損（現金部分扣 EBITDA）", "虧損↑→EBITDA↓；轉為獲利時→EBITDA↑"),
       ("In→PL", "遊戲、社交網絡、金融科技及企業服務的 FY2027 年增（3Q26 年增衰減）與 FY2028 起成長；AI 雲端增量占比", "增值服務、金融科技及企業服務營收", "FY2027 為衰減假設；之後線性收斂；AI 雲端增量隨爬升比例"),
       ("In→PL", "核心 EBITDA 利益率、AI 邊際流入流出、資本開支（FY2026–FY2027 絕對值、FY2028 起占營收）、內容與租賃付款、折舊年限", "EBITDA、折舊攤銷、營業利益", "利益率持平；資本支出↑→折舊↑→EBIT↓"),
       ("PL→DCF", "EBIT、折舊、資本支出當量、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數、投資與預付款係數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（Yahoo Finance 日線，資料檔 closes_{FN.PX.DATE}.csv，單一來源）；港元兌人民幣 {FN.FXH:.4f}（美元兌港元 {FN.PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}，{FN.PXUSDHKD['date']} 收盤）；中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，Trading Economics，非官方收盤、單一來源）；同業 P/S（{'、'.join(PSP['peers'])}）{PXD} 現價口徑，資料日逾期 {PSP['n_stale']} 家；β 為 2026-11-14 頁面；共識目標價 2026-12-12；最新財報 3Q26（2026-11-18 發布），截至 {DATADATE.isoformat()} 無新季度實績。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 港元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF({Vv("ev","C")}<0,"是","否")'), "；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'), "）；終值自洽檢查：", e(Vv("tvck")), "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"),
                  e(f'IF({Vv("tvsh","C")}>0.8,"（超過 80%，標示）","")'), "。FY2027 營收與營業利益對公司指引：公司無數值指引，不適用 10% 界線；對共識：FY2026E 營收 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "。",
                  "診斷：DCF 與 Comparable 相差很大（落差分解見 A12）。DCF 高的原因：(1) WACC ", T0(Vv("wacc"), "0.00%"), "（CN 無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"),
                  "）很低；RONIC＝WACC 下永續價值＝FY2033 NOPAT ÷ WACC（FY2033 NOPAT＝FY2032 x (1+g)，折舊改用穩態折舊；永續成長率影響很小，見 Sens 的 g_tv 案），約為 NOPAT 的 ", e(f'TEXT(1/{Vv("wacc")},"0.0")'), " 倍；β 與 ERP 兩案可見其幅度；(2) 股權橋加入類現金、上市與非上市投資（含係數）及預付款合計 ",
                  e(f'TEXT(({Vv("ncash","C")}+{Vv("fvnc","C")}+{Vv("fvu","C")}+{Vv("kl","C")})/1000,"#,##0")'), " 十億人民幣，扣債務與非控制權益後每股 ", T0(Vv("nonop_ps", "C"), "0.00"), " 港元。"
                  "Comparable 低的原因：同業中位 P/S 只有 ", T0(Vv("ps_med"), "0.00"), " 倍（同業含低倍數的中國與韓國網路平台），且成長比把 PSG 讀數壓低（A41）。兩者都不是建模錯誤（恆等式與分部對帳為零），而是估值框架對低利率人民幣現金流與同業組成的反應；不為得到某評等而換方法。"))
put(RD, "A31", "(1) 4Q26 營銷服務或本土遊戲年增顯著低於 3Q26（18.8%、11.2%），或核心 EBITDA 利益率低於 3Q26 單季：持平於最新季的基準失效。(2) 公司揭露新 AI 產品營收、成本或虧損指引，與 Assumed 路徑顯著不同。(3) FY2027 資本開支指引或折舊年限公布後與 Assumed 顯著不同。(4) 上市投資市值較 2026-09-30 的 505.4 十億變動超過 10%。(5) 港元兌人民幣與股價第二來源核對後與本版差超過 2%。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("營銷預算被 AI 原生入口分流", "是（情境分流 λ）", "合併月活仍年增 2%，但 AI 助手與代理可能分走資訊流與搜尋入口", "營銷服務年增、合併月活"),
         ("AI 降低單位廣告價值", "是（R 與占比，情境 C）", "公司只稱 AI 提升定向與轉化，無對照組", "營銷服務毛利率（3Q26 52%）"),
         ("新 AI 產品長期補貼", "是（新 AI 產品虧損三情境）", "1Q26 至 3Q26 虧損由 8.8 擴大到 15.2 十億（推得）；變現方式未揭露", "不含新 AI 產品的非 IFRS 經營盈利與非 IFRS 經營盈利之差"),
         ("資本開支與折舊上升壓縮利益率", "是（資本開支、內容付款與折舊年限）", "3Q26 資本開支 81.4 十億（年增逾五倍），自由現金流轉負", "資本開支、折舊攤銷、自由現金流"),
         ("遊戲週期與監管", "部分（成長率區間）", "本土遊戲 3Q26 年增 11.2%、國際遊戲年減 9.1%；版號與未成年人規則未建模", "遊戲營收年增"),
         ("投資組合市值波動", "是（上市與非上市投資係數）", "上市投資 505.4 十億、非上市 397.2 十億（Interested-party），合計約股權市值的三成", "上市投資市值、減值")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{VDATE}_騰訊個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：相對倍數基準＝兩讀數幾何平均（超出自身歷史範圍時取邊界） ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "），Comparable 主腿為 P/S 口徑（G6）。兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  "。原因：成長比 ", T0(Vv("rm_g"), "0.000"), "＝本公司 2027 年營收年增 ", T0(Vv("rm_cg"), "0.0%"), "（情境 B，與 DCF 相同）÷ 同業中位 ", T0(Vv("rm_pg"), "0.0%"), "。",
                  "同業九家都有 2027 年數字：Alphabet、Meta、Naver、Kakao、Nexon、快手取本庫模型基準情境，百度、Take-Two、微博取賣方共識；微博與快手低於 2%，依共用規則不列入，Take-Two 的數字含 GTA VI 上市的一次性跳升，依規格第 5 節第 4 條剔除；中位取其餘六家。",
                  f"原做法兩邊用過去四季：本公司 {_GR['company_g']:.1%}、同業中位 {_GR['peer_median_g']:.1%}、成長比 {_GR['value']:.3f}、相對倍數 {RMG['geo_base']:.3f}，和 DCF 的 2027 年成長不一致，改列敏感度。",
                  "Sens 另列納入 Take-Two 與九家全算兩案，兩案都會變成買進。", PSO_TXT, "。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 港元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 港元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 港元；股票薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived；明確期最後一年同比例，低於 15%，G13 延伸期收斂不適用），主模型已計為費用，加回讀數只作對照，不進加權目標價。"))
put(RD, "A43", FX("股數（DCF 規格第 3a 節）：股份獎勵明細取不到、且差距＜1%，基準取 3Q26 稀釋加權股數代理值 ", T0(I("sh_val"), "#,##0"), " 百萬股（應佔盈利 ÷ 每股攤薄盈利，Derived；分子另含聯營公司攤薄影響，為上界）；已發行約 ", T0(I("sh_iss"), "#,##0"), " 百萬股（媒體轉述，Interested-party）列 Sens 低案，3Q26 加權基本 ", T0(I("sh_basic"), "#,##0"), " 百萬股只作對照。同業 P/S 檔中本公司股數 8,990 百萬股（StockAnalysis）只用於計算本公司現行 P/S，不用於估值。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑，資料日早於現價日者標逾期）乘相對倍數乘目標日 TTM 營收，除以已發行股數，再以港元兌人民幣換算。敏感度案（只用 PS、只用 PSG、相對倍數＝1.00、低案、高案）套用在 P/S 主腿，另加「同業 P/S＝資料庫最近一季中位」案（G7，即 ps_med_in 高案）。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % _dbm, "）；資料日早於現價日者於 Val 同業表標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。敏感度加一案：同業 P/S＝資料庫最近一季中位。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：騰訊現金流為人民幣，讀 software_ai/data/market_params_" + FN.PX.DATE + ".json 的 CN＝" + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}：Trading Economics 讀數，單一來源，非中債官方收盤）；ERP 5%，β＝0.67 x 0.75 ＋ 0.33（Blume）；稅後負債成本＝（CN 無風險利率＋利差 1%）x（1 − 稅率）。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：(1) 騰訊公開的 AI 需求端證據：WorkBuddy 每日逾 100 兆 token、逾 10 百萬日活、近 7 日年化總營收逾 5 億美元；新 AI 產品經營虧損 1Q26 至 3Q26 為 8.8、10.5、15.2 十億人民幣（推得）；3Q26 資本開支 81.4 十億、算力預付款 2Q26 51.4、3Q26 86.0 十億（推得）（均為 Interested-party 或 Derived）；(2) 中國雲端 GPU 租用的單位價格與成本（Tokenomics 無中國區名稱）。待依共用規則第 13 條經交流送出；送出前只作敏感度並標『待 AI供應鏈 登錄』。")
put(RD, "A48", "未找到／未查（缺哪個數字）：新 AI 產品營收與成本結構；雲端服務營收金額；AI 帶動營銷營收占比；FY2023–FY2024 增值服務子分部；折舊年限；精確已發行股數與 RSU／購股權明細；借款與票據面額；受限現金；FY2027 共識；第二個股價來源；中債官方 10 年期收盤；1Q26 算力預付款；票據殖利率。其餘事實與來源逐列見 facts_tencent.csv。")
put(RD, "A49", "量測到的事實（Verified，來源逐列見 Q 頁與 facts_tencent.csv）：季度與年度 IFRS 財報科目、分部營收、遊戲子分部（以十億元揭露）、資產負債表、資本開支（應計口徑）；Interested-party：非 IFRS 經營盈利（含不含新 AI 產品兩數）、新聞稿文字揭露的自由現金流與現金資本開支、股利（媒體轉述）、已發行股數約數、上市與非上市投資金額、合併月活、雲端年增、WorkBuddy 用量、共識；β 為 Derived（StockAnalysis 原始值經 Blume 調整）；"
              "Derived：新 AI 產品虧損、折舊攤銷、社交網絡、算力預付款、類現金、近四季比率與反推值；自訂假設（Assumed，區間見 In 頁）：用戶月成長、廣告分解因子、情境 R／占比／分流、AI 雲端增量、新 AI 產品虧損路徑、各子線 FY2028 起成長、資本開支路徑、折舊年限、投資與預付款係數、營運資金、ERP、永續成長率、情境權重；Analogy：Tokenomics token 與單價級距。")
put(RD, "A50", "DCF 標準規格 v1.1.4 套用：(1) NOPAT＝EBIT − MAX(0, EBIT) x 稅率；(2) Val 頁『終值假設是否自洽』檢查列（終端年三情境 EBIT 為正且 EV 排序 A≥B≥C）；(3) 第 3a 節：非營業權益投資計入（上市以公允價值、非上市以帳面，各乘 Assumed 係數，Sens 含非上市設 0 案）、受限現金排除（新聞稿未列，未查完整中期報告）、債務用本金（新聞稿只有帳面，面額未查）、股數取稀釋加權代理值 9,156.8（3Q26 應佔盈利 ÷ 每股攤薄盈利，為上界；與已發行 9,090 差 0.73%＜1%，已發行列 Sens）、dps_tgt 取最近一次已發放的 FY2025 末期股息 5.30 港元。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_tencent.py → data/facts_tencent.csv、data/research_tencent.md"), ("Tokenomics 快照", f"data/{SNAPF}（{TKV}；import_tokenomics.py --check 重現）"),
                              ("官方資料", "騰訊業績新聞稿（4Q24–3Q26；PR Newswire 發布之逐字轉載頁，公司網站因網路設定無法讀取）、3Q26 電話會議自動轉錄；URL 見 facts_tencent.csv 出處欄"), ("現價與匯率", f"software_ai/data/px/closes_{FN.PX.DATE}.csv（Yahoo Finance 日線，{PXD}）"),
                              ("利率與 β", f"software_ai/data/market_params_{FN.PX.DATE}.json（CN）、StockAnalysis 統計頁"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/tencent.csv、out/tencent.json）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
